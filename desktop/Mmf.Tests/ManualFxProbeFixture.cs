using System.Security.Cryptography;
using Microsoft.Data.Sqlite;
using Mmf.Core;

internal static class ManualFxProbeFixture
{
    // Deterministic synthetic caller list: a second serialization sees B.
    // No real original/document or concurrent workstation mutation is used.
    sealed class RecaptureList<T>(IReadOnlyList<T> first,IReadOnlyList<T> second):IReadOnlyList<T>
    {
        int enumerations;
        public int Count=>first.Count;
        public int Enumerations=>enumerations;
        public T this[int index]=> (enumerations>1?second:first)[index];
        public IEnumerator<T> GetEnumerator()=> (++enumerations==1?first:second).GetEnumerator();
        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator()=>GetEnumerator();
    }
    // Use only generated, disposable files and the established synthetic USD/MMF proof fixture.
    public static void Run(NativePreview original,ManualTransferEvidence evidence,Action<bool,string> check)
    {
        var tmp=Directory.CreateTempSubdirectory("mmf-fx-probe-fixture-");
        var path=Path.Combine(tmp.FullName,"fixture.sqlite");var store=new WorkStore(path);
        var owner=evidence.Basis.OwnerKey;var code=evidence.Basis.Code;
        FxReviewProbeResult P(FxReviewCursor? h=null)=>store.ProbeFxReview(owner,code,original,true,h);
        static bool Blank(FxReviewProbeResult x,FxReviewProbeStatus status)=>x.Status==status&&x.Head==null&&x.ActiveCount==null;
        string[] Files()=>Directory.GetFileSystemEntries(tmp.FullName).Select(Path.GetFileName).Select(n=>n!).Order().ToArray();
        static string D(string p)=>Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(p)));
        try
        {
            check(Blank(P(),FxReviewProbeStatus.Uninitialized)&&Files().Length==0,"FX probe missing DB not created");
            check(Blank(new WorkStore(Path.Combine(tmp.FullName,"missing","file.db")).ProbeFxReview(owner,code,original,true),FxReviewProbeStatus.Uninitialized)&&Files().Length==0,
                "FX probe missing folder not created");
            var pinned=new FxReviewCursor(1,new string('A',64));
            check(Blank(P(pinned),FxReviewProbeStatus.Invalid)&&Blank(P(FxReviewCursor.Empty),FxReviewProbeStatus.Invalid),"FX probe missing or invalid external receipt never empty");
            check(Blank(store.ProbeFxReview(owner,code,original,false),FxReviewProbeStatus.Invalid)&&Files().Length==0,"FX probe missing source attestation reveals nothing");
            check(Blank(store.ProbeFxReview(owner,"unrelated",original,true),FxReviewProbeStatus.Invalid)
                &&Blank(store.ProbeFxReview("bad\u200Bowner",code,original,true),FxReviewProbeStatus.Invalid),
                "FX probe wrong security or invisible identity refused before discovery");
            File.WriteAllBytes(path,[]);
            check(Blank(P(),FxReviewProbeStatus.Invalid)&&new FileInfo(path).Length==0,"FX probe zero-byte existing file is INVALID not uninitialized");
            File.Delete(path);_=store.List(); // initialize ONLY the disposable fixture using the original product path
            string start=D(path);var names=Files();
            check(Blank(P(),FxReviewProbeStatus.MissingScope)&&Blank(P(pinned),FxReviewProbeStatus.Invalid)&&D(path)==start&&Files().SequenceEqual(names),
                "FX probe recognized legacy DB without extension requires explicit register");
            void Change(string sql)
            {
                using var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString());
                db.Open();using var cmd=db.CreateCommand();cmd.CommandText=sql;cmd.ExecuteNonQuery();
            }
            Change("CREATE TABLE fx_review_log_v1(fake);");string partial=D(path);
            check(Blank(P(),FxReviewProbeStatus.Invalid)&&D(path)==partial,"FX probe partial extension not treated as empty or repaired");
            Change("DROP TABLE fx_review_log_v1;");
            Guid id=Guid.NewGuid();var request=new FxReviewRequest(Guid.NewGuid(),id,FxReviewCursor.Empty,FxReviewChange.Register,evidence,"synthetic verified sources");
            var predicted=WorkStore.PreviewFxReviewCursor(owner,code,original,request,true);
            check(Blank(P(),FxReviewProbeStatus.MissingScope),"FX preview receipt does not store or authorize an operation");
            bool blocked=false;try{_=store.AppendFxReview(owner,code,original,request,true,true,pinned);}catch(InvalidDataException){blocked=true;}
            check(blocked&&Blank(P(),FxReviewProbeStatus.MissingScope),"FX changed proposed cursor refused before DB write");
            var added=store.AppendFxReview(owner,code,original,request,true,true,predicted);
            check(predicted==added.Operation,"FX expected receipt matches exact committed operation");
            string first=D(path);names=Files();var active=P(added.Current);
            check(active.Status==FxReviewProbeStatus.ValidActive&&active.ActiveCount==1&&active.Head==added.Current&&D(path)==first&&Files().SequenceEqual(names),
                "FX probe exact original/head yields one active; file bytes and directory names unchanged");
            check(Blank(P(),FxReviewProbeStatus.ValidActive),"FX discovery alone supplies no authoritative receipt or count");
            if(OperatingSystem.IsWindows())
            {
                var inspect=store.InspectFxReviewForEdit(owner,code,original,true,added.Current,out var scoped,out var held);
                using(held){
                    check(inspect.Head==added.Current&&scoped?.Active[id]==evidence&&held!=null,"FX Windows pinned read supplies scoped rows in one guarded read");
                    bool blockedRename=false;string moved=Path.Combine(tmp.FullName,"moved.sqlite");
                    try{File.Move(path,moved);File.Move(moved,path);}catch(IOException){blockedRename=true;}
                    check(blockedRename,"FX Windows edit lease protects exact file against replacement");
                    var dup=new FxReviewRequest(Guid.NewGuid(),Guid.NewGuid(),added.Current,FxReviewChange.Register,evidence,"duplicate request");
                    var beforeHead=WorkStore.PreviewFxReviewCursor(owner,code,original,dup,true);
                    check(store.AppendPinnedFxReview(held,owner,code,original,dup,beforeHead,true,true).RejectedBeforeCommit&&P(added.Current).Head==added.Current,
                        "FX definite semantic rejection not misreported as uncertain commit");
                }
                // A valid but no-longer-pinned request must reject before COMMIT,
                // including a repeat disposal after the dialog has closed.
                var closeRequest=new FxReviewRequest(Guid.NewGuid(),id,added.Current,FxReviewChange.Cancel,null,"synthetic disposed edit lease");
                var closeHead=WorkStore.PreviewFxReviewCursor(owner,code,original,closeRequest,true);
                held!.Dispose();
                var closed=store.AppendPinnedFxReview(held,owner,code,original,closeRequest,closeHead,true,true);
                check(closed.RejectedBeforeCommit&&closed.Receipt==null&&P(added.Current).Head==added.Current,
                    "FX disposed edit lease cannot commit or change pinned history");
                var noPin=store.InspectFxReviewForEdit(owner,code,original,true,null,out var noData,out var noLease);
                check(noPin.Status==FxReviewProbeStatus.ValidActive&&noData==null&&noLease==null,"FX discovery alone cannot retrieve rows or an edit lease");
                // An empty scoped DB has no prior ledger hash to catch a
                // second capture. An expected receipt for B must never be
                // accepted by a lease pinned to A.
                var captureDir=Directory.CreateDirectory(Path.Combine(tmp.FullName,"capture"));
                var capturePath=Path.Combine(captureDir.FullName,"fixture.sqlite");
                var captureStore=new WorkStore(capturePath);_=captureStore.List();
                var altered=original with {Securities=original.Securities.Select((security,i)=>
                    i==0?security with {Sheet=security.Sheet+"-synthetic-B"}:security).ToArray()};
                var create=new FxReviewRequest(Guid.NewGuid(),Guid.NewGuid(),FxReviewCursor.Empty,FxReviewChange.Register,evidence,"synthetic single capture");
                var expectedA=WorkStore.PreviewFxReviewCursor(owner,code,original,create,true);
                var expectedB=WorkStore.PreviewFxReviewCursor(owner,code,altered,create,true);
                var verifyList=new RecaptureList<NativeSecurity>(original.Securities,altered.Securities);
                var verifyOriginal=original with {Securities=verifyList};
                check(expectedA!=expectedB&&WorkStore.PreviewFxReviewCursor(owner,code,verifyOriginal,create,true)==expectedA&&
                    WorkStore.PreviewFxReviewCursor(owner,code,verifyOriginal,create,true)==expectedB,
                    "FX synthetic list yields A then B on two real serializer calls");
                var captureProbe=captureStore.InspectFxReviewForEdit(owner,code,original,true,null,out _,out var capture);
                using(capture){
                    check(captureProbe.Status==FxReviewProbeStatus.MissingScope&&capture!=null,"FX empty scope pinned to A");
                    var changing=new RecaptureList<NativeSecurity>(original.Securities,altered.Securities);
                    string unchanged=D(capturePath);
                    var result=captureStore.AppendPinnedFxReview(capture,owner,code,original with {Securities=changing},create,expectedB,true,true);
                    check(result.RejectedBeforeCommit&&result.Receipt==null&&changing.Enumerations==1&&D(capturePath)==unchanged,
                        "FX pinned append captures once and rejects B receipt before DB mutation");
                    check(captureStore.ProbeFxReview(owner,code,original,true).Status==FxReviewProbeStatus.MissingScope,
                        "FX mismatched recapture left no scoped review journal");
                    var correct=captureStore.AppendPinnedFxReview(capture,owner,code,original,create,expectedA,true,true);
                    check(!correct.RejectedBeforeCommit&&correct.Receipt?.Operation==expectedA,"FX matching capture/receipt still commits");
                }
                captureDir.Delete(recursive:true);
            }
            check(Blank(store.ProbeFxReview("wrong owner",code,original,true,added.Current),FxReviewProbeStatus.Invalid),
                "FX probe known receipt for another owner discloses no count/head");
            check(Blank(store.ProbeFxReview(owner,code,original with {Holdings=original.Holdings.Select((h,i)=>i==0?h with {Page="other"}:h).ToArray()},true),
                FxReviewProbeStatus.Invalid),"FX probe changed source is INVALID not new work");
            foreach(var suffix in new[]{"-journal","-wal","-shm"})
            {
                var side=path+suffix;File.WriteAllText(side,"synthetic unrelated recovery sentinel");string sentinel=D(side);
                check(Blank(P(),FxReviewProbeStatus.Invalid)&&D(path)==first&&D(side)==sentinel,"FX probe does not touch "+suffix);
                File.Delete(side);
            }
            var cancelled=store.AppendFxReview(owner,code,original,new(Guid.NewGuid(),id,added.Current,FxReviewChange.Cancel,null,"synthetic cancellation"),true,true);
            string empty=D(path);var zero=P(cancelled.Current);
            check(zero.Status==FxReviewProbeStatus.ValidEmpty&&zero.ActiveCount==0&&zero.Head==cancelled.Current&&D(path)==empty,
                "FX probe valid cancellation is distinct from missing scope");
            check(Blank(P(added.Current),FxReviewProbeStatus.Invalid)&&D(path)==empty,"FX probe stale pinned receipt refused");
            Change("UPDATE fx_review_head_v1 SET revision=2.1; UPDATE fx_review_log_v1 SET revision=2.1 WHERE revision=2;");
            check(Blank(P(),FxReviewProbeStatus.Invalid),"FX probe rejects REAL revision 2.1 even if provider converts it to 2");
            Change("UPDATE fx_review_head_v1 SET revision=2; UPDATE fx_review_log_v1 SET revision=2 WHERE revision=2.1;");
            Change("UPDATE fx_review_head_v1 SET customer=CAST(customer AS BLOB); UPDATE fx_review_log_v1 SET customer=CAST(customer AS BLOB);");
            check(Blank(P(),FxReviewProbeStatus.Invalid),"FX probe damaged scope storage class not mistaken for new owner");
            Change("UPDATE fx_review_head_v1 SET customer=CAST(customer AS TEXT); UPDATE fx_review_log_v1 SET customer=CAST(customer AS TEXT);");
            // Test an orphan log without reusing a default/user DB.
            string orphan=Path.Combine(tmp.FullName,"orphan.sqlite");File.Copy(path,orphan);
            using(var odb=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=orphan,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString())){
                odb.Open();using var cmd=odb.CreateCommand();cmd.CommandText="DELETE FROM fx_review_head_v1";cmd.ExecuteNonQuery();
            }
            check(Blank(new WorkStore(orphan).ProbeFxReview(owner,code,original,true),FxReviewProbeStatus.Invalid),
                "FX probe missing head with orphan log INVALID even on first discovery");
            Change("PRAGMA journal_mode=WAL;");
            // A clean WAL-mode DB can have no sidecars before the probe.
            string wal=D(path);names=Files();
            check(Blank(P(),FxReviewProbeStatus.Invalid)&&D(path)==wal&&Files().SequenceEqual(names),"FX probe clean-closed WAL mode never opens SQLite or creates WAL/SHM");
            Change("PRAGMA journal_mode=DELETE; UPDATE fx_review_log_v1 SET digest='broken' WHERE revision=1;");
            string broken=D(path);
            check(Blank(P(),FxReviewProbeStatus.Invalid)&&D(path)==broken,"FX probe chain corruption never appears empty or reveals private detail");
        }
        finally{tmp.Delete(recursive:true);}
    }
}
