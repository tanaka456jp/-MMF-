using Mmf.Core;
using Microsoft.Data.Sqlite;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;

// Synthetic no-trade year histories. The seed uses the existing v1 schema
// and valid replayable snapshots to avoid thousands of setup connections.
internal static class WorkStoreAnnualBoundTests
{
    const string Customer="synthetic-annual-bound";
    static WorkSnapshot Year(int year,Guid? previous)
    {
        var key=new SecurityKey("synthetic annual bound","JPY");
        var preview=new Preview([],[]){References=[new QuantityReference(key,new(year,12,31),0){NoTradeYear=year,ExplicitOpeningQuantity=true}]};
        var selection=Scope.Select(preview,new(year,1,1),new(year,12,31),[key]);
        var openings=new Dictionary<AccountKey,Opening>{
            [new(key,Account.General)]=new(0,0,0),[new(key,Account.Specific)]=new(0,0,0)};
        return WorkSnapshot.Capture(Customer,preview,selection,openings,[],new Dictionary<(string Source,int Row),FxOverride>())
            with {PreviousWorkId=previous};
    }
    public static void Run(Action<bool,string> check)
    {
        var dir=Path.Combine(Path.GetTempPath(),"mmf-annual-bound-"+Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(dir);
        try
        {
            var path=Path.Combine(dir,"synthetic.sqlite");
            var store=new WorkStore(path);
            var first=store.Save(Year(1900,null));
            var cursor=first.Id;
            using(var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Pooling=false}.ToString()))
            {
                db.Open();using var tx=db.BeginTransaction();
                for(int year=1901;year<=1998;year++)
                {
                    var snapshot=Year(year,cursor);_=snapshot.Replay();
                    var payload=JsonSerializer.SerializeToUtf8Bytes(snapshot);var id=Guid.NewGuid();
                    using var cmd=db.CreateCommand();cmd.Transaction=tx;
                    cmd.CommandText="INSERT INTO work(id,customer,saved_at,start_day,end_day,trade_count,payload,digest) VALUES($id,$c,$saved,$start,$end,$count,$payload,$digest)";
                    cmd.Parameters.AddWithValue("$id",id.ToString("D"));cmd.Parameters.AddWithValue("$c",Customer);
                    cmd.Parameters.AddWithValue("$saved",new DateTimeOffset(year,12,31,0,0,0,TimeSpan.Zero).ToString("O",CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("$start",snapshot.Start.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("$end",snapshot.End.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture));
                    cmd.Parameters.AddWithValue("$count",snapshot.Result.Details.Count);
                    cmd.Parameters.Add("$payload",SqliteType.Blob).Value=payload;
                    cmd.Parameters.AddWithValue("$digest",Convert.ToHexString(SHA256.HashData(payload)));
                    cmd.ExecuteNonQuery();cursor=id;
                }
                tx.Commit();
            }
            check(store.List().Count==99,"annual-bound synthetic 99 rows");
            check(store.Load(cursor,Customer).End==new DateOnly(1998,12,31),"annual-bound valid 99 parent chain");
            var hundred=store.Save(Year(1999,cursor));
            check(store.List().Count==100&&store.Load(hundred.Id,Customer).PreviousWorkId==cursor,"annual-bound 100 child persists and replays");
            var before=store.List().ToArray();
            bool rejected=false;
            try{_=store.Save(Year(2000,hundred.Id));}
            catch(InvalidDataException){rejected=true;}
            check(rejected,"annual-bound 101st child rejected before insert");
            check(store.List().SequenceEqual(before)&&store.Load(hundred.Id,Customer).End==new DateOnly(1999,12,31),
                "annual-bound rejected save leaves original chain readable");
        }
        finally{if(Directory.Exists(dir))Directory.Delete(dir,true);}
    }
}
