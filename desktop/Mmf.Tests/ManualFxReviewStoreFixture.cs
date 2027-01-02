using Microsoft.Data.Sqlite;
using Mmf.Core;

// Dedicated synthetic database only. No default work DB, user originals or
// workflows are touched. Fixture derives from the already-validated FX documents.
internal static class ManualFxReviewStoreFixture
{
    public static void Run(NativePreview original,ManualTransferEvidence valid,Action<bool,string> check,Action<Action,string> reject)
    {
        var directory=Directory.CreateTempSubdirectory("mmf-synthetic-fx-");
        var path=Path.Combine(directory.FullName,"fixture.sqlite");
        try{
            var store=new WorkStore(path);_=store.List(); // initialize only this synthetic v1 file
            // Legal unrelated names that the old LIKE wildcard prefix falsely
            // treated as FX-owned. No object is attached to an FX table.
            using(var unrelated=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString()))
            {
                unrelated.Open();using var setup=unrelated.CreateCommand();
                setup.CommandText="CREATE TABLE fxXreviewYnotes(note TEXT); INSERT INTO fxXreviewYnotes VALUES('synthetic peer'); CREATE INDEX fx_reviewXindex ON fxXreviewYnotes(note); CREATE VIEW fxXreview_view AS SELECT note FROM fxXreviewYnotes;";
                setup.ExecuteNonQuery();
            }
            var owner=valid.Basis.OwnerKey;var code=valid.Basis.Code;
            var id=Guid.NewGuid();var op=Guid.NewGuid();
            var create=new FxReviewRequest(op,id,FxReviewCursor.Empty,FxReviewChange.Register,valid,"synthetic checked originals");
            FxReviewReceipt Append(FxReviewRequest r)=>store.AppendFxReview(owner,code,original,r,true,true);
            FxReviewState Read(FxReviewCursor? h=null)=>new WorkStore(path).RestoreFxReview(owner,code,original,true,h);
            reject(()=>Read(),"FX store absent is not confirmed empty history");
            reject(()=>store.AppendFxReview(owner,code,original,create,false,true),"FX store unconfirmed originals not persisted");
            reject(()=>store.AppendFxReview(owner,code,original,create,true,false),"FX store unexplained movement not persisted");
            reject(()=>store.AppendFxReview("another owner",code,original,create,true,true),"FX store customer scope mismatch rejected");
            var first=Append(create);
            check(!first.AlreadyRecorded&&first.Current.Revision==1&&first.Current.Digest.Length==64&&first.Operation==first.Current,
                "FX store initial receipt pins revision one");
            var restored=Read(first.Current);
            check(restored.Active.Count==1&&restored.Active[id]==valid&&restored.Head==first.Current,
                "FX store reopened all local source and decimal fields exactly; no filing value");
            var again=Append(create);
            check(again.AlreadyRecorded&&again.Operation==first.Operation&&again.Current==first.Current,"FX store exact request replay no duplicate");
            reject(()=>Append(create with {Reason="different operation"}),"FX store changed idempotent request refused");
            reject(()=>Append(create with {OperationId=Guid.NewGuid(),TransferId=Guid.NewGuid()}),"FX store stale parent refused");
            reject(()=>Append(create with {OperationId=Guid.NewGuid(),TransferId=Guid.NewGuid(),Previous=first.Current}),"FX store double entry under a second identity refused");
            reject(()=>new WorkStore(path).RestoreFxReview(owner,code,original,false),"FX store restore requires local source review");
            reject(()=>new WorkStore(path).RestoreFxReview("another owner",code,original,true),"FX store foreign owner refused");
            var altered=original with {Holdings=original.Holdings.Select((x,i)=>i==0?x with {Page=x.Page+" revised"}:x).ToArray()};
            reject(()=>new WorkStore(path).RestoreFxReview(owner,code,altered,true),"FX store changed source refused even if quantity still agrees");
            var corrected=valid with {Basis=valid.Basis with {Source=valid.Basis.Source+" corrected locator"}};
            var edit=new FxReviewRequest(Guid.NewGuid(),id,first.Current,FxReviewChange.Correct,corrected,"synthetic source correction");
            var otherBroker=valid with {
                Debit=valid.Debit with {ForeignProof=valid.Debit.ForeignProof! with {CustodianKey="SYN-OTHER"}},
                Credit=valid.Credit with {ForeignProof=valid.Credit.ForeignProof! with {CustodianKey="SYN-OTHER"}},
                Basis=valid.Basis with {ForeignProof=valid.Basis.ForeignProof! with {CustodianKey="SYN-OTHER"}}};
            var otherUnit=valid with {
                Debit=valid.Debit with {ForeignProof=valid.Debit.ForeignProof! with {Unit=ManualForeignQuantityUnit.EquityShares}},
                Credit=valid.Credit with {ForeignProof=valid.Credit.ForeignProof! with {Unit=ManualForeignQuantityUnit.EquityShares}},
                Basis=valid.Basis with {ForeignProof=valid.Basis.ForeignProof! with {Unit=ManualForeignQuantityUnit.EquityShares}}};
            reject(()=>Append(edit with {Evidence=otherBroker}),"FX store correction cannot replace sole active custodian");
            reject(()=>Append(edit with {Evidence=otherUnit}),"FX store correction cannot replace sole active unit");
            reject(()=>Append(edit with {Evidence=corrected with {Basis=corrected.Basis with {Yen=corrected.Basis.Yen+1}}}),"FX store failed correction is atomic");
            check(Read(first.Current).Active[id]==valid,"FX store failed revisions preserve prior source");
            reject(()=>Append(edit with {Reason="\u200B"}),"FX correction invisible-only reason rejected");
            // A distinct synthetic peer has no relation to this customer's ledger.
            // Its malformed operation metadata must nevertheless not duplicate this
            // exact canonical operation ID or make a replay receipt look unambiguous.
            void PeerOperation(byte[] key,bool insert)
            {
                using var peer=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString());
                peer.Open();using var c=peer.CreateCommand();
                c.CommandText=insert?"INSERT INTO fx_review_log_v1(customer,code,revision,operation,body,digest) VALUES($u,$c,1,$k,X'00','synthetic')":
                    "DELETE FROM fx_review_log_v1 WHERE customer=$u AND code=$c AND operation=$k";
                c.Parameters.AddWithValue("$u","SYN-PEER");c.Parameters.AddWithValue("$c","SYN-PEER-CODE");c.Parameters.AddWithValue("$k",key);
                if(c.ExecuteNonQuery()!=1)throw new InvalidDataException("Synthetic peer fixture lost.");
            }
            FxReviewProbeResult Probe(FxReviewCursor? head=null)=>new WorkStore(path).ProbeFxReview(owner,code,original,true,head);
            static bool Held(FxReviewProbeResult r)=>r.Status==FxReviewProbeStatus.Invalid&&r.Head==null&&r.ActiveCount==null;
            static string FileDigest(string p)=>Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(p)));
            check(Probe(first.Current).Head==first.Current,"FX unambiguous original receipt verified before alias");
            foreach(var enc in new[]{System.Text.Encoding.UTF8,System.Text.Encoding.Unicode,System.Text.Encoding.BigEndianUnicode})
            foreach(var q in new[]{edit,create})
            {
                var key=enc.GetBytes(q.OperationId.ToString("D"));PeerOperation(key,true);
                try{
                    string before=FileDigest(path);
                    reject(()=>Append(q),"FX exact byte-operation alias in peer blocks append or replay");
                    // The explicitly local read-only projection remains
                    // visible; the receipt and editing paths are distinct.
                    check(Read(first.Current).Active[id]==valid,"FX alias refusal preserves local active evidence and pin");
                    if(q.OperationId==create.OperationId){
                        check(Held(Probe())&&Held(Probe(first.Current)),"FX historical alias blocks discovery and known-receipt verification");
                        reject(()=>Append(edit),"FX historical alias blocks a different operation with current parent");
                        if(OperatingSystem.IsWindows()){
                            var result=store.InspectFxReviewForEdit(owner,code,original,true,first.Current,out var state,out var lease);
                            using(lease)check(Held(result)&&state==null&&lease==null,"FX historical alias grants no edit lease or scoped rows");
                        }
                    }else{
                        check(Probe(first.Current).Head==first.Current,"FX not-yet-recorded alias does not invalidate another receipt");
                    }
                    check(FileDigest(path)==before,"FX rejected operation alias checks do not alter database");
                }finally{PeerOperation(key,false);}
                check(Probe(first.Current).Head==first.Current,"FX removed synthetic alias leaves original receipt unchanged");
            }
            var unrelated=System.Text.Encoding.UTF8.GetBytes(Guid.NewGuid().ToString("D"));
            PeerOperation(unrelated,true);
            FxReviewReceipt second;
            try{second=Append(edit);}finally{PeerOperation(unrelated,false);}
            check(Read(second.Current).Active[id]==corrected&&second.Current.Revision==2,"FX store correction appends a revision and replaces only active projection");
            var late=Append(create);check(late.AlreadyRecorded&&late.Operation==first.Current&&late.Current==second.Current,
                "FX store replay of pre-correction command returns prior receipt without restoring stale state");
            reject(()=>Read(first.Current),"FX store stale review head is not latest");
            var cancel=new FxReviewRequest(Guid.NewGuid(),id,second.Current,FxReviewChange.Cancel,null,"synthetic cancellation");
            reject(()=>Append(cancel with {Reason="document\u202E reason"}),"FX cancellation directional-format reason rejected");
            var third=Append(cancel);
            check(third.Current.Revision==3&&Read(third.Current).Active.Count==0,"FX store cancellation removes active evidence, preserves receipt");
            check(Append(cancel).AlreadyRecorded,"FX store identical cancellation idempotent");
            var archivedAlias=System.Text.Encoding.Unicode.GetBytes(create.OperationId.ToString("D"));
            PeerOperation(archivedAlias,true);
            try{
                string before=FileDigest(path);
                check(Held(Probe(third.Current))&&Read(third.Current).Active.Count==0,
                    "FX historical alias blocks empty receipt without inventing active evidence");
                reject(()=>Append(cancel),"FX historical alias blocks replay of another prior confirmed operation");
                check(FileDigest(path)==before,"FX archived alias verification on cancelled journal is read-only");
            }finally{PeerOperation(archivedAlias,false);}
            check(Probe(third.Current).Head==third.Current,"FX cancelled receipt restored only after synthetic alias removal");
            reject(()=>Append(create with {OperationId=Guid.NewGuid(),Previous=third.Current}),"FX store cannot resurrect retired identity");
            reject(()=>Append(create with {OperationId=Guid.NewGuid(),TransferId=Guid.NewGuid(),Previous=third.Current}),
                "FX store cannot resurrect same cancelled source period under another identity");
            reject(()=>Append(create with {OperationId=Guid.NewGuid(),TransferId=Guid.NewGuid(),Previous=third.Current,Evidence=otherUnit}),
                "FX store cannot rebind archived scope to new unit");
            reject(()=>Append(create with {OperationId=Guid.NewGuid(),TransferId=Guid.NewGuid(),Previous=third.Current,Evidence=otherBroker}),
                "FX store cannot rebind archived scope to new custodian");
            // Release the independent writer handle before Probe's
            // Windows file-share guard checks the selected file.
            void ChangeSchema(string sql)
            {
                using var schemaDb=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString());
                schemaDb.Open();using var schemaCmd=schemaDb.CreateCommand();
                schemaCmd.CommandText=sql;schemaCmd.ExecuteNonQuery();
            }
            // SQLite stores the spelling used by CREATE TRIGGER in
            // sqlite_schema.tbl_name even though table identifiers compare
            // case-insensitively. These are harmless synthetic no-op triggers.
            foreach(var table in new[]{"fx_review_log_v1","FX_REVIEW_LOG_V1","Fx_Review_Log_V1",
                        "fx_review_head_v1","FX_REVIEW_HEAD_V1","Fx_Review_Head_V1"})
            {
                ChangeSchema($"CREATE TRIGGER synthetic_extra BEFORE INSERT ON {table} BEGIN SELECT 1; END;");
                try
                {
                    var before=FileDigest(path);
                    check(Held(Probe(third.Current))&&Held(Probe()),
                        "FX attached unknown trigger cannot yield receipt/discovery by table spelling");
                    reject(()=>Read(third.Current),"FX attached unknown trigger refuses local read");
                    reject(()=>Append(cancel),"FX attached unknown trigger refuses idempotent replay");
                    check(FileDigest(path)==before,"FX unknown trigger refusal preserves existing file");
                }
                finally{ChangeSchema("DROP TRIGGER synthetic_extra;");}
                check(Probe(third.Current).Head==third.Current&&Read(third.Current).Active.Count==0,
                    "FX valid original receipt resumes only after synthetic trigger is removed");
            }
            // Actual reserved names, including ASCII-case variants, remain
            // unsupported; this is not a general schema-authentication change.
            foreach(var name in new[]{"fx_review_extra","FX_REVIEW_EXTRA"})
            {
                ChangeSchema($"CREATE TABLE {name}(note TEXT);");
                try
                {
                    var before=FileDigest(path);
                    check(Held(Probe(third.Current))&&Held(Probe()),"FX actual reserved prefix remains held irrespective of case");
                    reject(()=>Read(third.Current),"FX unknown reserved schema refuses restore");
                    reject(()=>Append(cancel),"FX unknown reserved schema refuses replay");
                    check(FileDigest(path)==before,"FX reserved-prefix refusal leaves existing file unchanged");
                }
                finally{ChangeSchema($"DROP TABLE {name};");}
            }
            check(Probe(third.Current).Head==third.Current&&Read(third.Current).Active.Count==0,
                "FX unrelated literal-prefix lookalikes do not prevent valid receipt");
            ChangeSchema("CREATE TRIGGER synthetic_extra BEFORE INSERT ON work BEGIN SELECT 1; END;");
            try
            {
                check(Probe(third.Current).Head==third.Current&&Read(third.Current).Active.Count==0,
                    "FX prior unrelated-table no-op attachment scope unchanged");
            }
            finally{ChangeSchema("DROP TRIGGER synthetic_extra;");}
            using var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString());
            db.Open();using var cmd=db.CreateCommand();
            long Query(string sql){cmd.CommandText=sql;return Convert.ToInt64(cmd.ExecuteScalar());}
            void Execute(string sql){cmd.CommandText=sql;cmd.ExecuteNonQuery();}
            check(Query("SELECT count(*) FROM fxXreview_view WHERE note='synthetic peer'")==1&&
                Query("SELECT count(*) FROM sqlite_schema WHERE name='fx_reviewXindex'")==1,
                "FX review operations retain unrelated table, row, view and index");
            check(Query("PRAGMA user_version")==1&&Query("SELECT count(*) FROM fx_review_log_v1")==3&&
                Query("SELECT count(*) FROM work")+Query("SELECT count(*) FROM internal_work")+Query("SELECT count(*) FROM external_work")+Query("SELECT count(*) FROM special_annual")==0,
                "FX store no changes to legacy saved work/calculation results");
            Execute("CREATE TRIGGER fx_fixture_trigger BEFORE INSERT ON fx_review_log_v1 BEGIN SELECT 1; END;");
            reject(()=>Read(third.Current),"FX store unknown schema extension refused");
            Execute("DROP TRIGGER fx_fixture_trigger; UPDATE fx_review_log_v1 SET digest='wrong' WHERE revision=1;");
            reject(()=>Read(third.Current),"FX store superseded historical corruption refuses restore");
            Execute("DELETE FROM fx_review_log_v1 WHERE revision=1;");
            reject(()=>Read(third.Current),"FX store noncontiguous chain refuses restore");
        }finally{directory.Delete(recursive:true);}
    }
}
