using Microsoft.Data.Sqlite;
using System.Security.Cryptography;
using System.Text.Json;
using System.Globalization;
namespace Mmf.Core;

public enum SpecialHistoryKind { Internal, External, Annual, Ordinary }
public record SpecialHistoryRef(Guid Id,SpecialHistoryKind Kind);
public record SpecialAnnualLink(int Version,string CustomerCode,SpecialHistoryRef Previous,SpecialHistoryRef Next,SpecialGeneralAnnualPlan Plan);
public record SavedSpecialAnnual(Guid Id,string CustomerCode,string SavedAt,string End);
public record SpecialAnnualOption(SpecialHistoryRef Reference,string Label,bool CanBePrevious,bool CanBeNext);
public record SpecialAnnualPair(SpecialHistoryRef Previous,SpecialHistoryRef Next);
public record SpecialAnnualBatchItem(SpecialAnnualPair Pair,string Code,string Security,string Currency,SpecialGeneralAnnualPlan Plan)
{
    public decimal Quantity=>Plan.Comparison.Quantity;
    public decimal YenCost=>Plan.Comparison.YenCost;
    public decimal? Unit=>Plan.Comparison.ClosingUnit;
    public int Quote=>Plan.Comparison.Rule.Quote;
}

public sealed partial class WorkStore
{
    record SpecialSource(string Code,ExternalHistoryResult History,SpecialGeneralComparison? Comparison,InternalSnapshot? Internal,ExternalSnapshot? External,OrdinaryAnnualBridge? Ordinary=null);
    static void ValidateSpecialRef(SpecialHistoryRef reference,bool allowAnnual)
    {
        if(reference==null||reference.Id==Guid.Empty||!Enum.IsDefined(reference.Kind)||(!allowAnnual&&reference.Kind==SpecialHistoryKind.Annual))
            throw new InvalidDataException("年度引継ぎの履歴識別が不正です。");
    }
    SpecialSource ReadSpecialSource(SpecialHistoryRef reference,string customer)
    {
        ValidateSpecialRef(reference,false);
        if(reference.Kind==SpecialHistoryKind.Internal)
        {
            var s=LoadInternal(reference.Id,customer);
            return new(s.Code,s.Replay().History,s.GeneralComparison,s,null);
        }
        if(reference.Kind==SpecialHistoryKind.Ordinary)
        {
            var bridge=OrdinaryAnnualBridge.Read(Load(reference.Id,customer));
            return new(bridge.Code,bridge.History,bridge.Comparison,null,null,bridge);
        }
        var e=LoadExternal(reference.Id,customer);
        return new(e.Code,e.Replay(),e.GeneralComparison,null,e);
    }
    SpecialGeneralAnnualPlan BuildSpecialAnnual(string customer,SpecialSource prior,SpecialSource next)
    {
        var comparison=prior.Comparison??throw new InvalidDataException("前年の一般口座商品別比較が保存されていません。");
        if(next.Ordinary!=null)return SpecialGeneralContinuation.PrepareLinked(customer,prior.Code,prior.History,comparison,next.Ordinary);
        return next.Internal!=null
            ?SpecialGeneralContinuation.PrepareLinked(customer,prior.Code,prior.History,comparison,next.Internal)
            :SpecialGeneralContinuation.PrepareLinked(customer,prior.Code,prior.History,comparison,next.External!);
    }
    static void VerifySpecialAnnualPlan(SpecialGeneralAnnualPlan stored,SpecialGeneralAnnualPlan rebuilt)
    {
        if(stored==null||stored.Comparison==null||stored.Boundary!=rebuilt.Boundary||
            stored.GeneralReference!=rebuilt.GeneralReference||stored.SpecificReference!=rebuilt.SpecificReference||
            stored.GeneralComparisonOpeningYen!=rebuilt.GeneralComparisonOpeningYen)
            throw new InvalidDataException("年度引継ぎ期首と保存結果が一致しません。");
        SpecialGeneralBasis.Verify(stored.Comparison,rebuilt.Comparison);
    }
    public SpecialGeneralAnnualPlan PrepareSpecialAnnual(string customer,SpecialHistoryRef previous,SpecialHistoryRef next)
    {
        customer=WorkSnapshot.Customer(customer);
        ValidateSpecialRef(previous,true);ValidateSpecialRef(next,false);
        var prior=previous.Kind==SpecialHistoryKind.Annual
            ?ReadAnnualSource(LoadSpecialAnnual(previous.Id,customer,99),customer)
            :ReadSpecialSource(previous,customer);
        return BuildSpecialAnnual(customer,prior,ReadSpecialSource(next,customer));
    }
    public SavedSpecialAnnual SaveSpecialAnnual(string customer,SpecialHistoryRef previous,SpecialHistoryRef next)
    {
        customer=WorkSnapshot.Customer(customer);
        ValidateSpecialRef(previous,true);ValidateSpecialRef(next,false);
        using var db=Open();var revision=WorkDataVersion(db);
        var plan=PrepareSpecialAnnual(customer,previous,next);
        using var tx=db.BeginTransaction(deferred:false);
        RequireUnchangedWorkDataVersion(db,tx,revision);
        var item=InsertSpecialAnnual(db,tx,customer,previous,next,plan);
        tx.Commit();return item;
    }
    static SavedSpecialAnnual InsertSpecialAnnual(SqliteConnection db,SqliteTransaction tx,string customer,SpecialHistoryRef previous,SpecialHistoryRef next,SpecialGeneralAnnualPlan plan)
    {
        var link=new SpecialAnnualLink(1,customer,previous,next,plan);
        var payload=JsonSerializer.SerializeToUtf8Bytes(link);
        if(payload.Length>MaxPayload)throw new InvalidDataException("保存容量上限を超えています。");
        var end=plan.Comparison.Checkpoints[^1].AsOf.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
        var item=new SavedSpecialAnnual(Guid.NewGuid(),customer,DateTimeOffset.UtcNow.ToString("O",CultureInfo.InvariantCulture),end);
        using var cmd=db.CreateCommand();cmd.Transaction=tx;
        cmd.CommandText="INSERT INTO special_annual(id,customer,saved_at,end_day,payload,digest) VALUES($id,$customer,$saved,$end,$data,$digest)";
        cmd.Parameters.AddWithValue("$id",item.Id.ToString("D"));cmd.Parameters.AddWithValue("$customer",customer);cmd.Parameters.AddWithValue("$saved",item.SavedAt);
        cmd.Parameters.AddWithValue("$end",end);cmd.Parameters.Add("$data",SqliteType.Blob).Value=payload;
        cmd.Parameters.AddWithValue("$digest",Convert.ToHexString(SHA256.HashData(payload)));cmd.ExecuteNonQuery();
        return item;
    }
    public SpecialAnnualBatchItem[] PrepareSpecialAnnualBatch(string customer,IEnumerable<SpecialAnnualPair> pairs)
    {
        customer=WorkSnapshot.Customer(customer);
        return PrepareSpecialAnnualBatchCore(customer,ValidateSpecialAnnualPairs(pairs));
    }
    static SpecialAnnualPair[] ValidateSpecialAnnualPairs(IEnumerable<SpecialAnnualPair> pairs)
    {
        var input=pairs.Take(101).ToArray();
        if(input.Length is <1 or >100||input.Any(x=>x==null)||
            input.Select(x=>x.Previous).Distinct().Count()!=input.Length||input.Select(x=>x.Next).Distinct().Count()!=input.Length)
            throw new InvalidDataException("1～100銘柄の重複しない前年・翌年履歴を選択してください。");
        foreach(var pair in input)
        {ValidateSpecialRef(pair.Previous,true);ValidateSpecialRef(pair.Next,false);}
        return input;
    }
    SpecialAnnualBatchItem[] PrepareSpecialAnnualBatchCore(string customer,SpecialAnnualPair[] input)
    {
        var items=new List<SpecialAnnualBatchItem>();var codes=new HashSet<string>(StringComparer.Ordinal);
        foreach(var pair in input)
        {
            ValidateSpecialRef(pair.Previous,true);ValidateSpecialRef(pair.Next,false);
            var prior=pair.Previous.Kind==SpecialHistoryKind.Annual
                ?ReadAnnualSource(LoadSpecialAnnual(pair.Previous.Id,customer,99),customer)
                :ReadSpecialSource(pair.Previous,customer);
            var next=ReadSpecialSource(pair.Next,customer);
            var plan=BuildSpecialAnnual(customer,prior,next);
            if(!codes.Add(next.Code)||(items.Count>0&&items[0].Plan.Boundary!=plan.Boundary))
                throw new InvalidDataException("同一銘柄の重複または異なる年度の混在があります。");
            items.Add(new(pair,next.Code,next.History.Key.Name,next.History.Key.Currency,plan));
        }
        return items.ToArray();
    }
    public SavedSpecialAnnual[] SaveSpecialAnnualBatch(string customer,IEnumerable<SpecialAnnualPair> pairs,bool confirmed)
    {
        if(!confirmed)throw new InvalidDataException("全銘柄の引継根拠を確認してください。");
        customer=WorkSnapshot.Customer(customer);
        var input=ValidateSpecialAnnualPairs(pairs);
        using var db=Open();var revision=WorkDataVersion(db);
        var items=PrepareSpecialAnnualBatchCore(customer,input);
        // All replay validation precedes the transaction. Take the write lock
        // before comparing the SAME connection revision; no partial batch
        // is written when any reviewed source changed during replay.
        using var tx=db.BeginTransaction(deferred:false);
        RequireUnchangedWorkDataVersion(db,tx,revision);
        var saved=items.Select(x=>InsertSpecialAnnual(db,tx,customer,x.Pair.Previous,x.Pair.Next,x.Plan)).ToArray();
        tx.Commit();return saved;
    }
    SpecialSource ReadAnnualSource(SpecialAnnualLink link,string customer)
        =>ReadSpecialSource(link.Next,customer) with {Comparison=link.Plan.Comparison};
    public IReadOnlyList<SavedSpecialAnnual> ListSpecialAnnual()
    {
        using var db=Open();var encoding=HeaderEncoding(db);using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT "+ListPrefix+","+StoredListBytes("end_day",20)+" FROM special_annual ORDER BY 3 DESC,1";
        using var reader=cmd.ExecuteReader();var list=new List<SavedSpecialAnnual>();
        while(reader.Read())
        {
            var h=ReadListPrefix(reader,encoding);
            list.Add(new(h.Id,h.Customer,h.SavedAt,ReadListDay(reader,3,encoding)));
        }
        return list;
    }
    public SpecialAnnualLink LoadSpecialAnnual(Guid id,string customer)=>LoadSpecialAnnual(id,customer,100);
    SpecialAnnualLink LoadSpecialAnnual(Guid id,string customer,int maximum)
    {
        customer=WorkSnapshot.Customer(customer);
        var seen=new HashSet<Guid>();var chain=new List<SpecialAnnualLink>();
        for(var current=id;;)
        {
            if(!seen.Add(current)||seen.Count>maximum)throw new InvalidDataException("年度引継ぎ履歴が循環または上限超過です。");
            var link=ReadSpecialAnnualOne(current,customer);chain.Add(link);
            if(link.Previous.Kind!=SpecialHistoryKind.Annual)break;
            current=link.Previous.Id;
        }
        var prior=ReadSpecialSource(chain[^1].Previous,customer);
        for(int i=chain.Count-1;i>=0;i--)
        {
            var link=chain[i];var next=ReadSpecialSource(link.Next,customer);
            var rebuilt=BuildSpecialAnnual(customer,prior,next);
            VerifySpecialAnnualPlan(link.Plan,rebuilt);
            prior=next with {Comparison=rebuilt.Comparison};
        }
        return chain[0];
    }
    public IReadOnlyList<SpecialAnnualOption> SpecialAnnualOptions(string customer)
    {
        customer=WorkSnapshot.Customer(customer);
        var result=new List<SpecialAnnualOption>();
        foreach(var entry in History().Where(x=>x.CustomerCode==customer))
        {
            var reference=new SpecialHistoryRef(entry.Id,entry.Special?(entry.Internal?SpecialHistoryKind.Internal:SpecialHistoryKind.External):SpecialHistoryKind.Ordinary);
            SpecialSource source;
            if(reference.Kind==SpecialHistoryKind.Ordinary)
            {
                // Keep ordinary histories outside the supported native, single-security
                // scope in their existing ordinary history screen.
                var snapshot=Load(reference.Id,customer);
                if(snapshot.Preview.NativeEvidence?.Identities.Length!=1||snapshot.Keys.Length!=1||snapshot.Preview.Bond!=null)continue;
                try{var bridge=OrdinaryAnnualBridge.Read(snapshot);source=new(bridge.Code,bridge.History,bridge.Comparison,null,null,bridge);}
                catch(InvalidDataException){continue;}
            }
            else source=ReadSpecialSource(reference,customer);
            result.Add(new(reference,source.History.Key.Name+" / "+source.History.Key.Currency+" / "+source.History.Start+" ～ "+source.History.End+" / "+entry.Category+" / "+entry.SavedAt,
                source.Comparison!=null,true));
        }
        foreach(var entry in ListSpecialAnnual().Where(x=>x.CustomerCode==customer))
        {
            var link=LoadSpecialAnnual(entry.Id,customer);
            var source=ReadAnnualSource(link,customer);
            result.Add(new(new(entry.Id,SpecialHistoryKind.Annual),source.History.Key.Name+" / "+source.History.Key.Currency+" / "+entry.End+" / 年度引継ぎ済 / "+entry.SavedAt,true,false));
        }
        return result;
    }
    public ReportBook BuildSpecialAnnualReport(Guid id,string customer)
    {
        var link=LoadSpecialAnnual(id,customer);
        var next=ReadSpecialSource(link.Next,customer);
        return ReferenceReports.BuildSpecialAnnual(link,next.History);
    }
    SpecialAnnualLink ReadSpecialAnnualOne(Guid id,string customer)
    {
        using var db=Open();using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT end_day,payload,digest FROM special_annual WHERE id=$id AND customer=$customer AND length(payload)<=$max";
        cmd.Parameters.AddWithValue("$id",id.ToString("D"));cmd.Parameters.AddWithValue("$customer",customer);cmd.Parameters.AddWithValue("$max",MaxPayload);
        using var reader=cmd.ExecuteReader();
        if(!reader.Read())throw new InvalidDataException("指定された顧客・年度引継ぎ履歴がありません。");
        var bytes=(byte[])reader.GetValue(1);
        if(Convert.ToHexString(SHA256.HashData(bytes))!=reader.GetString(2))throw new InvalidDataException("年度引継ぎ履歴が破損しています。");
        SpecialAnnualLink link;
        try{link=JsonSerializer.Deserialize<SpecialAnnualLink>(bytes,StoredJsonOptions)??throw new InvalidDataException("年度引継ぎ履歴がありません。");}
        catch(JsonException ex){throw new InvalidDataException("年度引継ぎ履歴を復元できません。",ex);}
        if(link.Version!=1||link.CustomerCode!=customer||link.Plan?.Comparison?.Checkpoints is not {Length:>0} checkpoints||
            checkpoints[^1].AsOf.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=reader.GetString(0))
            throw new InvalidDataException("年度引継ぎ履歴の情報が一致しません。");
        ValidateSpecialRef(link.Previous,true);ValidateSpecialRef(link.Next,false);
        return link;
    }
}
