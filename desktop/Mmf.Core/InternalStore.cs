using Microsoft.Data.Sqlite;
using System.Security.Cryptography;
using System.Text.Json;
using System.Globalization;
namespace Mmf.Core;

public record InternalStoredRow(DateOnly Date,int Sequence,string Evidence,Opening General,Opening Specific,decimal? SaleCost,decimal? Gain);
public record InternalSnapshot(int Version,string CustomerCode,NativePreview Preview,string Code,Opening General,Opening Specific,
    InternalBasis[] Bases,FxQuote[] Quotes,InternalStoredRow[] Details,FxResolution[] Rates,Opening ClosingGeneral,Opening ClosingSpecific)
{
    public InternalRateOverride[] Overrides {get;init;}=[];
    public SpecialGeneralComparison? GeneralComparison {get;init;}
    public InternalSnapshot WithGeneralComparison(BasisRule rule)
    {
        var result=SpecialGeneralBasis.Calculate(this,rule);
        var snapshot=this with {Version=CorporateActions.Length>0?7:5,GeneralComparison=result};
        _=snapshot.Replay();return snapshot;
    }
    public InternalGroupBasis[] GroupBases {get;init;}=[];
    public ExternalBasis[] ExternalBases {get;init;}=[];
    public CorporateActionBasis[] CorporateActions {get;init;}=[];
    static InternalStoredRow[] Rows(InternalFxResult x)=>x.History.Result.Details.Select(d=>new InternalStoredRow(d.Event.Date,d.Event.Sequence,d.Event.Evidence,d.General,d.Specific,d.SaleCost,d.Gain)).ToArray();
    public static InternalSnapshot Capture(string customer,NativePreview p,string code,Opening general,Opening specific,
        IEnumerable<InternalBasis> bases,IEnumerable<FxQuote> quotes,bool confirmed,IEnumerable<InternalRateOverride>? overrides=null,IEnumerable<InternalGroupBasis>? groups=null,IEnumerable<ExternalBasis>? external=null,IEnumerable<CorporateActionBasis>? corporateActions=null)
    {
        customer=WorkSnapshot.Customer(customer);
        // Preserve the original preview including checkpoint dates; select only applied FX quotes.
        var input=bases.ToArray();var all=quotes.ToArray();var choices=(overrides??[]).ToArray();var selectedGroups=(groups??[]).ToArray();var externalInputs=(external??[]).ToArray();var corporate=(corporateActions??[]).ToArray();
        var result=InternalHistory.RunWithFx(p,code,general,specific,input,confirmed,new FxTable(all),choices,selectedGroups,externalInputs,corporate);
        var needed=result.Rates.Where(x=>x.Rate.HasValue&&x.Trade.Currency!="JPY"&&!choices.Any(o=>o.Row==x.Trade.Row&&o.Specified.HasValue)).Select(x=>(x.Trade.Date,x.Trade.Currency)).ToHashSet();
        var selected=all.Where(x=>needed.Contains((x.Date,x.Currency))).Distinct().ToArray();
        var snapshot=new InternalSnapshot(corporate.Length>0?6:externalInputs.Length>0?4:selectedGroups.Length>0?3:choices.Length==0?1:2,customer,p,code,general,specific,input,selected,Rows(result),result.Rates.ToArray(),result.History.Result.General,result.History.Result.Specific){Overrides=choices,GroupBases=selectedGroups,ExternalBases=externalInputs,CorporateActions=corporate};
        _=snapshot.Replay();return snapshot;
    }
    public InternalFxResult Replay()
    {
        if(Version is not (1 or 2 or 3 or 4 or 5 or 6 or 7)||((Version is 5 or 7)!=(GeneralComparison!=null))||CorporateActions==null||((Version>=6)!=(CorporateActions.Length>0))||Overrides==null||GroupBases==null||ExternalBases==null||(Version<4&&ExternalBases.Length!=0)||(Version==4&&ExternalBases.Length==0)||(Version==1&&Overrides.Length!=0)||(Version<3&&GroupBases.Length!=0)||(Version==3&&GroupBases.Length==0)||WorkSnapshot.Customer(CustomerCode)!=CustomerCode)throw new InvalidDataException("内部移管保存規格が不正です。");
        var x=InternalHistory.RunWithFx(Preview,Code,General,Specific,Bases,true,new FxTable(Quotes),Overrides,GroupBases,ExternalBases,CorporateActions);
        if(!Rows(x).SequenceEqual(Details)||!x.Rates.SequenceEqual(Rates)||x.History.Result.General!=ClosingGeneral||x.History.Result.Specific!=ClosingSpecific)
            throw new InvalidDataException("内部移管保存結果と再計算が一致しません。");
        if(GeneralComparison!=null)SpecialGeneralBasis.Verify(GeneralComparison,SpecialGeneralBasis.CalculateVerified(this,x,GeneralComparison.Rule));
        return x;
    }
}
public sealed partial class WorkStore
{
    public SavedWork SaveInternal(InternalSnapshot snapshot)
    {
        if(WorkSnapshot.Customer(snapshot.CustomerCode)!=snapshot.CustomerCode)
            throw new InvalidDataException("保存する顧客識別コードが一致しません。");
        var (payload,captured)=CapturePayload(snapshot,"保存データが容量上限を超えています。");
        snapshot=captured;
        var result=snapshot.Replay().History;
        var item=new SavedWork(Guid.NewGuid(),snapshot.CustomerCode,DateTimeOffset.UtcNow.ToString("O",CultureInfo.InvariantCulture),result.Start.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),result.End.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),snapshot.Details.Length);
        using var db=Open();using var tx=db.BeginTransaction();using var cmd=db.CreateCommand();cmd.Transaction=tx;
        cmd.CommandText="INSERT INTO internal_work(id,customer,saved_at,start_day,end_day,trade_count,payload,digest) VALUES($id,$customer,$saved,$start,$end,$count,$data,$digest)";
        cmd.Parameters.AddWithValue("$id",item.Id.ToString("D"));cmd.Parameters.AddWithValue("$customer",item.CustomerCode);cmd.Parameters.AddWithValue("$saved",item.SavedAt);
        cmd.Parameters.AddWithValue("$start",item.Start);cmd.Parameters.AddWithValue("$end",item.End);cmd.Parameters.AddWithValue("$count",item.Trades);
        cmd.Parameters.Add("$data",SqliteType.Blob).Value=payload;cmd.Parameters.AddWithValue("$digest",Convert.ToHexString(SHA256.HashData(payload)));
        cmd.ExecuteNonQuery();tx.Commit();return item;
    }
    public IReadOnlyList<SavedWork> ListInternal()
    {
        using var db=Open();var encoding=HeaderEncoding(db);using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT "+WorkListProjection+" FROM internal_work ORDER BY 3 DESC,1";
        using var reader=cmd.ExecuteReader();var items=new List<SavedWork>();
        while(reader.Read())items.Add(ReadListWork(reader,encoding));
        return items;
    }
    public InternalSnapshot LoadInternal(Guid id,string customer)
    {
        using var db=Open();using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT customer,start_day,end_day,"+StoredTradeCountSql+",payload,digest FROM internal_work WHERE id=$id AND customer=$customer AND length(payload)<=$max";
        cmd.Parameters.AddWithValue("$id",id.ToString("D"));cmd.Parameters.AddWithValue("$customer",WorkSnapshot.Customer(customer));cmd.Parameters.AddWithValue("$max",MaxPayload);
        using var reader=cmd.ExecuteReader();
        if(!reader.Read())throw new InvalidDataException("指定された顧客・内部移管履歴が見つかりません。");
        var bytes=(byte[])reader.GetValue(4);
        if(Convert.ToHexString(SHA256.HashData(bytes))!=reader.GetString(5))throw new InvalidDataException("保存データのハッシュが一致しません。");
        InternalSnapshot snapshot;
        try{snapshot=JsonSerializer.Deserialize<InternalSnapshot>(bytes,StoredJsonOptions)??throw new InvalidDataException("保存データがありません。");}
        catch(JsonException ex){throw new InvalidDataException("保存データを復元できません。",ex);}
        var x=snapshot.Replay().History;
        if(snapshot.CustomerCode!=reader.GetString(0)||x.Start.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=reader.GetString(1)||
            x.End.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=reader.GetString(2)||snapshot.Details.Length!=ReadStoredTradeCount(reader,3))
            throw new InvalidDataException("保存履歴の情報が一致しません。");
        return snapshot;
    }
}
