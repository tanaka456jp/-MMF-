using System.Text;
using Microsoft.Data.Sqlite;
using Mmf.Core;

// Real provider fixture confined to synthetic local temp DBs. Every HOLD must
// preserve exact bytes. It makes no actual original/customer or tax assumptions.
internal static class FxReviewScopeAliasFixture
{
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        var dir=Directory.CreateTempSubdirectory("mmf-synthetic-fx-scope-");
        const string owner="合成所有者",code="FX-SYN-口",title="Synthetic USD MMF";
        var begin=new DateOnly(2025,1,31);var end=new DateOnly(2025,2,28);var day=begin.AddDays(10);
        var original=new NativePreview([new(code,title,code,0,100,100)],[],
            [new(begin,code,title,100,"","","","synthetic holdings","1"),new(end,code,title,100,"","","","synthetic holdings","2")])
            {CheckComplete=true,Checks=[new(end,code,100,0,100,100,0,100)]};
        const ManualForeignCostOrigin origin=ManualForeignCostOrigin.DirectDocumentedAcquisitionCost;
        const ManualForeignQuantityUnit unit=ManualForeignQuantityUnit.FundUnits;
        const string broker="SYN-BROKER";
        var evidence=new ManualTransferEvidence(
            new(begin,0,100,"synthetic cutoff A"),new(end,40,60,"synthetic cutoff B"),
            new("synthetic debit",owner,code,"USD",Account.Specific,day,100,60,12000,7200)
            {ForeignProof=new(100,60,origin,unit){CustodianKey=broker}},
            new("synthetic credit",owner,code,"USD",Account.General,day,0,40,0,4800)
            {ForeignProof=new(0,40,origin,unit){CustodianKey=broker}},
            new("synthetic basis",owner,code,"USD",Account.Specific,Account.General,day,40,4800)
            {ForeignProof=new(40,origin,unit){CustodianKey=broker,ContinuitySource="synthetic continuity",
                NoFeesOrAdjustments=true,TaxableInternalTransfer=true,HistoricalCarryConfirmed=true}});
        var forms=new Encoding?[]{null,Encoding.UTF8,Encoding.Unicode,Encoding.BigEndianUnicode};
        object Storage(string txt,Encoding? enc)=>enc==null?(object)txt:enc.GetBytes(txt);
        int sequence=0;
        try{
            foreach(var dbEncoding in new[]{"UTF-8","UTF-16le","UTF-16be"})
            {
                var path=Path.Combine(dir.FullName,"fixture-"+(++sequence)+".sqlite");
                var cs=new SqliteConnectionStringBuilder{DataSource=path,Pooling=false}.ToString();
                void Exec(string sql,params (string,object)[] args)
                {
                    using var db=new SqliteConnection(cs);db.Open();using var cmd=db.CreateCommand();cmd.CommandText=sql;
                    foreach(var (name,value) in args)cmd.Parameters.AddWithValue(name,value);cmd.ExecuteNonQuery();
                }
                // Initialize an empty schema header before closing this connection.
                Exec("PRAGMA encoding='"+dbEncoding+"'; CREATE TABLE synthetic_encoding_seed(n INTEGER); DROP TABLE synthetic_encoding_seed;");
                var work=new WorkStore(path);_=work.List();
                // SQLite permits an empty DB to select encoding; verify it was not ignored.
                using(var db=new SqliteConnection(cs))
                {
                    db.Open();using var cmd=db.CreateCommand();cmd.CommandText="PRAGMA encoding";
                    check((string?)cmd.ExecuteScalar()==dbEncoding,"FX scope fixture encoding established");
                }
                var initial=new FxReviewRequest(Guid.NewGuid(),Guid.NewGuid(),FxReviewCursor.Empty,FxReviewChange.Register,evidence,"synthetic source");
                FxReviewReceipt Append(FxReviewRequest r)=>work.AppendFxReview(owner,code,original,r,true,true);
                var receipt=Append(initial);
                var prior=work.RestoreFxReview(owner,code,original,true,receipt.Current);
                check(prior.Active[initial.TransferId]==evidence,"FX scope valid text pair restores");
                byte[] Bytes()=>File.ReadAllBytes(path);

                foreach(var table in new[]{"fx_review_head_v1","fx_review_log_v1"})
                foreach(var oe in forms)foreach(var ce in forms)
                {
                    if(oe==null&&ce==null)continue;
                    var u=Storage(owner,oe);var c=Storage(code,ce);
                    var peerOp=Guid.NewGuid().ToString("D");
                    // Keep valid history and insert an alternate byte-encoded key.
                    // The bogus peer body is synthetic, cannot be reinterpreted.
                    if(table=="fx_review_head_v1")
                        Exec("INSERT INTO fx_review_head_v1 VALUES($u,$c,'synthetic',1,'synthetic')",("$u",u),("$c",c));
                    else Exec("INSERT INTO fx_review_log_v1 VALUES($u,$c,1,$o,X'00','synthetic')",("$u",u),("$c",c),("$o",peerOp));
                    var before=Bytes();
                    reject(()=>work.RestoreFxReview(owner,code,original,true,receipt.Current),"FX alternate-encoding scope blocks restore");
                    reject(()=>Append(initial),"FX alternate-encoding scope blocks idempotent replay");
                    check(Bytes().AsSpan().SequenceEqual(before),"FX alternate-encoding scope HOLD leaves DB bytes unchanged");
                    Exec("DELETE FROM "+table+" WHERE customer=$u AND code=$c",("$u",u),("$c",c));
                }
                // Both rows of an existing completed scope can be physically
                // keyed by BLOBs. A fresh registration cannot create a second
                // parallel text-key journal even on a different encoding DB.
                foreach(var oe in forms.Skip(1))foreach(var ce in forms.Skip(1))
                {
                    var u=Storage(owner,oe);var c=Storage(code,ce);
                    void SetKeys(object newOwner,object newCode,object oldOwner,object oldCode)
                    {
                        Exec("UPDATE fx_review_head_v1 SET customer=$u,code=$c WHERE customer=$ou AND code=$oc;"+
                             "UPDATE fx_review_log_v1 SET customer=$u,code=$c WHERE customer=$ou AND code=$oc;",
                            ("$u",newOwner),("$c",newCode),("$ou",oldOwner),("$oc",oldCode));
                    }
                    SetKeys(u,c,owner,code);
                    var before=Bytes();
                    reject(()=>Append(initial with {OperationId=Guid.NewGuid(),TransferId=Guid.NewGuid()}),
                        "FX hidden byte-key completed scope blocks fresh registration");
                    check(Bytes().AsSpan().SequenceEqual(before),"FX hidden scope HOLD preserves the historical chain");
                    SetKeys(owner,code,u,c);
                    check(work.RestoreFxReview(owner,code,original,true,receipt.Current).Active[initial.TransferId]==evidence,
                        "FX text-key control restores the same initial evidence");
                }
                foreach(var pe in forms.Skip(1))
                {
                    var peer=Storage("無関係所有者",pe);var c=Storage(code,pe);
                    Exec("INSERT INTO fx_review_head_v1 VALUES($u,$c,'synthetic',1,'synthetic')",("$u",peer),("$c",c));
                    check(work.RestoreFxReview(owner,code,original,true,receipt.Current).Head==receipt.Current,
                        "FX unrelated owner bytes do not affect exact subject");
                    Exec("DELETE FROM fx_review_head_v1 WHERE customer=$u AND code=$c",("$u",peer),("$c",c));
                }
                check(Append(initial).AlreadyRecorded,"FX ordinary text-key replay remains idempotent");
            }
        }finally{dir.Delete(recursive:true);}
    }
}
