using Microsoft.Data.Sqlite;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
namespace Mmf.Core;

public record ExternalAuditRow(DateOnly Date,int Sequence,Opening General,Opening Specific,decimal? SaleCost,decimal? Gain);
public record ExternalSnapshot(int Version,string CustomerCode,NativePreview Preview,string Code,Opening General,Opening Specific,
    ExternalBasis[] Bases,ExternalAuditRow[] Audit)
{
    public FxQuote[] Quotes {get;init;}=[];
    public FxResolution[] Rates {get;init;}=[];
    public ExternalRateOverride[] Overrides {get;init;}=[];
    public SpecialGeneralComparison? GeneralComparison {get;init;}
    public ExternalSnapshot WithGeneralComparison(BasisRule rule)
    {
        var result=SpecialGeneralBasis.Calculate(this,rule);
        // Legacy JPY histories must pass current full checkpoint checks before upgrading.
        var basis=Version==1?CaptureWithFx(CustomerCode,Preview,Code,General,Specific,Bases,Quotes,true,Overrides):this;
        var snapshot=basis with {Version=4,GeneralComparison=result};
        _=snapshot.Replay();return snapshot;
    }
    static ExternalAuditRow[] AuditOf(ExternalHistoryResult r)=>r.Result.Details.Select(x=>new ExternalAuditRow(x.Event.Date,x.Event.Sequence,x.General,x.Specific,x.SaleCost,x.Gain)).ToArray();
    public static ExternalSnapshot Capture(string customer,NativePreview p,string code,Opening general,Opening specific,ExternalBasis[] bases,bool confirmed)
    {
        var result=ExternalHistory.Run(p,code,general,specific,bases,confirmed);
        return new(1,WorkSnapshot.Customer(customer),p,code,general,specific,bases.ToArray(),AuditOf(result));
    }
    public static ExternalSnapshot CaptureWithFx(string customer,NativePreview p,string code,Opening general,Opening specific,ExternalBasis[] bases,IEnumerable<FxQuote> quotes,bool confirmed,IEnumerable<ExternalRateOverride>? overrides=null)
    {
        var all=quotes.ToArray();var choices=(overrides??[]).ToArray();
        var result=ExternalHistory.RunWithFx(p,code,general,specific,bases,confirmed,new FxTable(all),choices);
        var needed=result.Rates.Where(x=>x.Rate.HasValue&&x.Trade.Currency!="JPY"&&!choices.Any(o=>o.Row==x.Trade.Row&&o.Specified.HasValue)).Select(x=>(x.Trade.Date,x.Trade.Currency)).ToHashSet();
        var selected=all.Where(q=>needed.Contains((q.Date,q.Currency))).Distinct().ToArray();
        var snapshot=new ExternalSnapshot(choices.Length==0?2:3,WorkSnapshot.Customer(customer),p,code,general,specific,bases.ToArray(),AuditOf(result.History)){Quotes=selected,Rates=result.Rates.ToArray(),Overrides=choices};
        _=snapshot.Replay();return snapshot;
    }
    public ExternalHistoryResult Replay()
    {
        if(Version is not (1 or 2 or 3 or 4)||(Version==4)!=(GeneralComparison!=null)||Quotes==null||Rates==null||Overrides==null||(Version<3&&Overrides.Length!=0)||(Version==3&&Overrides.Length==0)||(Version==1&&(Quotes.Length!=0||Rates.Length!=0||Bases.Any(x=>x.ForeignCost!=null)))||CustomerCode!=WorkSnapshot.Customer(CustomerCode))throw new InvalidDataException("未対応の特殊取引保存規格です。");
        ExternalHistoryResult result;
        if(Version==1)result=ExternalHistory.Run(Preview,Code,General,Specific,Bases,true);
        else
        {
            var fx=ExternalHistory.RunWithFx(Preview,Code,General,Specific,Bases,true,new FxTable(Quotes),Overrides);
            if(!Rates.SequenceEqual(fx.Rates))throw new InvalidDataException("外部入出庫の為替証跡が再計算と一致しません。");
            result=fx.History;
        }
        if(!Audit.SequenceEqual(AuditOf(result)))throw new InvalidDataException("特殊取引の保存結果と再計算が一致しません。");
        if(GeneralComparison!=null)SpecialGeneralBasis.Verify(GeneralComparison,SpecialGeneralBasis.CalculateVerified(this,result,GeneralComparison.Rule));
        return result;
    }
}
public record SavedExternal(Guid Id,string CustomerCode,string Security,string SavedAt,string Start,string End,int Trades);
public sealed partial class WorkStore
{
    public SavedExternal SaveExternal(ExternalSnapshot snapshot)
    {
        if(WorkSnapshot.Customer(snapshot.CustomerCode)!=snapshot.CustomerCode)
            throw new InvalidDataException("保存する顧客識別コードが一致しません。");
        var (payload,captured)=CapturePayload(snapshot,"保存容量上限を超えています。");
        snapshot=captured;
        var result=snapshot.Replay();
        var item=new SavedExternal(Guid.NewGuid(),snapshot.CustomerCode,result.Key.Name,DateTimeOffset.UtcNow.ToString("O",CultureInfo.InvariantCulture),
            result.Start.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),result.End.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),result.Result.Details.Count);
        using var db=Open();using var tx=db.BeginTransaction();using var cmd=db.CreateCommand();cmd.Transaction=tx;
        cmd.CommandText="INSERT INTO external_work(id,customer,security,saved_at,start_day,end_day,trade_count,payload,digest) VALUES($id,$customer,$security,$saved,$start,$end,$count,$data,$digest)";
        cmd.Parameters.AddWithValue("$id",item.Id.ToString("D"));cmd.Parameters.AddWithValue("$customer",item.CustomerCode);cmd.Parameters.AddWithValue("$security",item.Security);
        cmd.Parameters.AddWithValue("$saved",item.SavedAt);cmd.Parameters.AddWithValue("$start",item.Start);cmd.Parameters.AddWithValue("$end",item.End);cmd.Parameters.AddWithValue("$count",item.Trades);
        cmd.Parameters.Add("$data",SqliteType.Blob).Value=payload;cmd.Parameters.AddWithValue("$digest",Convert.ToHexString(SHA256.HashData(payload)));
        cmd.ExecuteNonQuery();tx.Commit();return item;
    }
    public IReadOnlyList<SavedExternal> ListExternal()
    {
        using var db=Open();var encoding=HeaderEncoding(db);using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT "+WorkListProjection+","+StoredListBytes("security",2*MaxPayload)+" FROM external_work ORDER BY 3 DESC,1";
        using var reader=cmd.ExecuteReader();var items=new List<SavedExternal>();
        while(reader.Read())
        {
            var h=ReadListWork(reader,encoding);var security=ListedUnicode(reader,6,encoding);
            if(security.Contains('\0'))throw InvalidHeader();
            items.Add(new(h.Id,h.CustomerCode,security,h.SavedAt,h.Start,h.End,h.Trades));
        }
        return items;
    }
    public ExternalSnapshot LoadExternal(Guid id,string customer)
    {
        using var db=Open();using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT security,start_day,end_day,"+StoredTradeCountSql+",payload,digest FROM external_work WHERE id=$id AND customer=$customer AND length(payload)<=$max";
        cmd.Parameters.AddWithValue("$id",id.ToString("D"));cmd.Parameters.AddWithValue("$customer",WorkSnapshot.Customer(customer));cmd.Parameters.AddWithValue("$max",MaxPayload);
        using var reader=cmd.ExecuteReader();
        if(!reader.Read())throw new InvalidDataException("指定された特殊取引履歴が見つかりません。");
        var bytes=(byte[])reader.GetValue(4);
        if(Convert.ToHexString(SHA256.HashData(bytes))!=reader.GetString(5))throw new InvalidDataException("特殊取引保存データが破損しています。");
        ExternalSnapshot snapshot;
        try{snapshot=JsonSerializer.Deserialize<ExternalSnapshot>(bytes,StoredJsonOptions)??throw new InvalidDataException("保存データがありません。");}
        catch(JsonException ex){throw new InvalidDataException("保存データを復元できません。",ex);}
        var result=snapshot.Replay();
        if(snapshot.CustomerCode!=WorkSnapshot.Customer(customer) || result.Key.Name!=reader.GetString(0) ||
            result.Start.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=reader.GetString(1) || result.End.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=reader.GetString(2) ||
            result.Result.Details.Count!=ReadStoredTradeCount(reader,3))throw new InvalidDataException("特殊取引履歴情報が一致しません。");
        return snapshot;
    }
}

public record HistoryEntry(Guid Id,string CustomerCode,bool Special,string Security,string SavedAt,string Start,string End,int Trades)
{
    public bool Internal {get;init;}
    public string Category=>Internal?"内部移管":Special?"外部入出庫":"通常・債券";
}
public sealed partial class WorkStore
{
    public IReadOnlyList<HistoryEntry> History()
        =>List().Select(x=>new HistoryEntry(x.Id,x.CustomerCode,false,"複数銘柄可",x.SavedAt,x.Start,x.End,x.Trades))
        .Concat(ListExternal().Select(x=>new HistoryEntry(x.Id,x.CustomerCode,true,x.Security,x.SavedAt,x.Start,x.End,x.Trades)))
        .Concat(ListInternal().Select(x=>new HistoryEntry(x.Id,x.CustomerCode,true,"単一銘柄",x.SavedAt,x.Start,x.End,x.Trades){Internal=true}))
        .OrderByDescending(x=>x.SavedAt,StringComparer.Ordinal).ThenBy(x=>x.Id).ToArray();
}
