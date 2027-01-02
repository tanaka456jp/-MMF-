using Microsoft.Data.Sqlite;
using System.Text.Json;
using Mmf.Core;
internal static class ManualFxReferenceReplayTests
{
    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        GeneralUnitDateFixture.Run(check,reject);
        FxProductPeriodTests.Run(check,reject);
        // Hand-specified independent endpoint observations. No investor data or unapproved market requests.
        const string owner="SYN-OWNER",code="FX-M",name="Synthetic USD MMF",custodian="SYN-CUST";
        var origin=ManualForeignCostOrigin.DirectDocumentedAcquisitionCost;
        var unit=ManualForeignQuantityUnit.FundUnits;var scope=new ManualFxReferenceScope(owner,code,"USD",custodian,unit);
        var zero=new DateOnly(2025,1,1);DateOnly D(int d)=>zero.AddDays(d);
        var day=new[]{0,4,8,12};decimal[] totals=[12,12,14,14];
        NativeTrade buy=new(code,name,"特定口座","USD",D(5),D(6),"買付",2,null,null,30,4800,"","","SYN-BUY","1",9);
        NativePreview ledger=new([new(code,name,"SYN",1,12,14)],[buy],
            day.Select((d,j)=>new NativeHolding(D(d),code,name,totals[j],"units",name,"","SYN-H","p"+j)).ToArray())
            {CheckComplete=true,Checks=Enumerable.Range(1,3).Select(j=>new NativeCheck(D(day[j]),code,totals[j-1],totals[j]-totals[j-1],totals[j],totals[j-1],totals[j]-totals[j-1],totals[j])).ToArray()};
        ManualFxReferenceCut Cut(int index,Opening general,Opening specific)=>new(scope,new(D(day[index]),general.Quantity,specific.Quantity,"cut "+index),
            general,specific,"cutG "+index,"cutS "+index);
        var cuts=new[]{Cut(0,new(4,42,6300),new(8,88,10560)),Cut(1,new(6,64,8940),new(6,66,7920)),
            Cut(2,new(6,64,8940),new(8,96,12720)),Cut(3,new(7,76,10530),new(7,84,11130))};
        ManualTransferEvidence Ev(int index,int eventDay,decimal q,decimal fx,decimal yen)
        {
            var left=cuts[index];var right=cuts[index+1];
            ManualForeignSideProof Side(decimal b,decimal a)=>new(b,a,origin,unit){CustodianKey=custodian};
            return new(left.Cut,right.Cut,
                new("debit "+index,owner,code,"USD",Account.Specific,D(eventDay),left.Specific.Quantity,right.Specific.Quantity,left.Specific.YenCost,right.Specific.YenCost)
                    {ForeignProof=Side(left.Specific.ForeignCost,right.Specific.ForeignCost)},
                new("credit "+index,owner,code,"USD",Account.General,D(eventDay),left.General.Quantity,right.General.Quantity,left.General.YenCost,right.General.YenCost)
                    {ForeignProof=Side(left.General.ForeignCost,right.General.ForeignCost)},
                new("carry "+index,owner,code,"USD",Account.Specific,Account.General,D(eventDay),q,yen)
                    {ForeignProof=new(fx,origin,unit){CustodianKey=custodian,ContinuitySource="terms "+index,NoFeesOrAdjustments=true,TaxableInternalTransfer=true,HistoricalCarryConfirmed=true}});
        }
        var e1=Ev(0,2,2,22,2640);var e2=Ev(2,10,1,12,1590);
        string[] transferAliases=["SYN-BUY / p.1 / row 9",NativeLedger.Integrated+" / SYN-BUY / p.1 / row 9",
            "ＳＹＮ－ＢＵＹ　／　ｐ．１　／　ｒｏｗ　９","SYN-BUY / p.1","SYN-BUY","1",
            NativeLedger.Integrated+" / SYN-BUY / p.1","SYN-BUY / 1 / 9"];
        ManualTransferEvidence Role(ManualTransferEvidence e,int role,string source)=>role switch
        {
            0=>e with {Basis=e.Basis with {Source=source}},
            1=>e with {Debit=e.Debit with {Source=source}},
            2=>e with {Credit=e.Credit with {Source=source}},
            3=>e with {Basis=e.Basis with {ForeignProof=e.Basis.ForeignProof! with {ContinuitySource=source}}},
            _=>throw new ArgumentOutOfRangeException(nameof(role))
        };
        ManualTransferEvidence CutRole(ManualTransferEvidence e,int role,string source)=>role switch
        {
            0=>e with {Begin=e.Begin with {Evidence=source}},
            1=>e with {End=e.End with {Evidence=source}},
            _=>throw new ArgumentOutOfRangeException(nameof(role))
        };
        ManualFxReferenceCut[] MatchingCutInputs(ManualTransferEvidence e)=>cuts.Select(c=>
            c.Cut.Date==e.Begin.Date?c with {Cut=e.Begin}:c.Cut.Date==e.End.Date?c with {Cut=e.End}:c).ToArray();
        // Seed only synthetic, format-compatible historical records whose original write
        // predates the checked role. This fixture is not a production migration/writer.
        FxReviewCursor SeedLegacy(string dbPath,NativePreview original,FxReviewRequest request)
        {
            var next=WorkStore.PreviewFxReviewCursor(owner,code,original,request,true);
            using var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=dbPath,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString());
            db.Open();using var tx=db.BeginTransaction();using var c=db.CreateCommand();c.Transaction=tx;
            c.Parameters.AddWithValue("$u",owner);c.Parameters.AddWithValue("$c",code);
            c.CommandText="SELECT ledger FROM fx_review_head_v1 WHERE customer=$u AND code=$c";
            var ledgerKey=(string)c.ExecuteScalar()!;
            var body=JsonSerializer.SerializeToUtf8Bytes(new{Version=1,Owner=owner,Code=code,Ledger=ledgerKey,Request=request});
            c.Parameters.AddWithValue("$r",next.Revision);c.Parameters.AddWithValue("$d",next.Digest);
            c.Parameters.AddWithValue("$o",request.OperationId.ToString("D"));c.Parameters.AddWithValue("$b",body);
            c.CommandText="INSERT INTO fx_review_log_v1(customer,code,revision,operation,body,digest) VALUES($u,$c,$r,$o,$b,$d)";
            check(c.ExecuteNonQuery()==1,"synthetic historical transfer revision seeded");
            c.CommandText="UPDATE fx_review_head_v1 SET revision=$r,digest=$d WHERE customer=$u AND code=$c AND revision=$pr AND digest=$pd";
            c.Parameters.AddWithValue("$pr",request.Previous.Revision);c.Parameters.AddWithValue("$pd",request.Previous.Digest);
            check(c.ExecuteNonQuery()==1,"synthetic historical head advanced only from expected parent");
            tx.Commit();return next;
        }
        foreach(bool reverseOrder in new[]{false,true})
        {
        var directory=Directory.CreateTempSubdirectory("MMF-replay-test-");var file=Path.Combine(directory.FullName,"synthetic.sqlite");
        try
        {
            var store=new WorkStore(file);_=store.List();
            var id1=Guid.NewGuid();var id2=Guid.NewGuid();
            FxReviewCursor Write(FxReviewCursor prev,Guid id,FxReviewChange change,ManualTransferEvidence? e)=>
                store.AppendFxReview(owner,code,ledger,new(Guid.NewGuid(),id,prev,change,e,"synthetic source recheck"),true,true).Current;

            foreach(int role in Enumerable.Range(0,4))foreach(var alias in transferAliases)
            {
                reject(()=>Write(FxReviewCursor.Empty,id1,FxReviewChange.Register,Role(e1,role,alias)),
                    "copied transfer document rejected at register itself");
            }
            foreach(int role in Enumerable.Range(0,2))foreach(var alias in transferAliases)
            {
                reject(()=>Write(FxReviewCursor.Empty,id1,FxReviewChange.Register,CutRole(e1,role,alias)),
                    "copied cutoff document rejected at register itself");
            }
            // The first rejected operation must not create even a partial extension schema.
            using(var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=file,Mode=SqliteOpenMode.ReadOnly,Pooling=false}.ToString()))
            {
                db.Open();using var q=db.CreateCommand();
                q.CommandText="SELECT count(*) FROM sqlite_schema WHERE name IN ('fx_review_head_v1','fx_review_log_v1')";
                check(Convert.ToInt32(q.ExecuteScalar())==0,"rejected copied transfer registers did not initialize the journal");
            }
            var h1=Write(FxReviewCursor.Empty,reverseOrder?id2:id1,FxReviewChange.Register,reverseOrder?e2:e1);
            check(h1.Revision==1,"ordinary first register after copied transfer refusals remains revision one");
            var h2=Write(h1,reverseOrder?id1:id2,FxReviewChange.Register,reverseOrder?e1:e2);
            ManualFxReferenceResult Go(FxReviewCursor h,ManualFxReferenceCut[] inputs,ManualFxReferenceScope? s=null,bool confirmed=true)=>
                ManualFxReferenceReplay.ReplayCurrent(new WorkStore(file),ledger,s??scope,h,inputs,confirmed);
            var x=Go(h2,cuts);
            check(x.Head==h2&&x.Through==D(12)&&x.General==new Opening(7,76,10530)&&x.Specific==new Opening(7,84,11130)&&
                x.ReferenceYenPerSingleUnit==10530m/7m&&x.OriginalTrades==1&&x.ConfirmedTransfers==2,"reopened multi-transfer plus post-return specific buy (unrounded MMF reference only)");
            // A historical operation has one TEXT row in the selected scope.
            // An exact peer BLOB can coexist under SQLite UNIQUE. Local
            // display remains readable, but reference calculation must HOLD.
            using(var aliasDb=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=file,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString()))
            {
                aliasDb.Open();using var a=aliasDb.CreateCommand();
                a.CommandText="SELECT operation FROM fx_review_log_v1 WHERE customer=$u AND code=$c AND revision=1";
                a.Parameters.AddWithValue("$u",owner);a.Parameters.AddWithValue("$c",code);
                var historical=(string)a.ExecuteScalar()!;
                a.Parameters.Clear();
                a.CommandText="INSERT INTO fx_review_log_v1(customer,code,revision,operation,body,digest) VALUES($u,$c,1,$op,X'00','synthetic')";
                a.Parameters.AddWithValue("$u","SYN-PEER-ALIAS");a.Parameters.AddWithValue("$c","SYN-PEER-CODE");
                a.Parameters.AddWithValue("$op",System.Text.Encoding.UTF8.GetBytes(historical));
                check(a.ExecuteNonQuery()==1,"synthetic historical alias exists");
                try
                {
                    string digest=Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(file)));
                    check(store.RestoreFxReview(owner,code,ledger,true,h2).Active.Count==2,
                        "local read-only evidence remains available during related alias");
                    reject(()=>Go(h2,cuts),"historical operation alias blocks public MMF reference replay");
                    check(Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(File.ReadAllBytes(file)))==digest,
                        "held reference alias does not change saved bytes");
                }
                finally
                {
                    a.CommandText="DELETE FROM fx_review_log_v1 WHERE customer=$u AND code=$c AND operation=$op";
                    check(a.ExecuteNonQuery()==1,"synthetic historical alias removed");
                }
            }
            check(Go(h2,cuts)==x,"reference replay unchanged after removing synthetic alias");
            reject(()=>Go(h1,cuts),"old SQLite head cannot replay a stale active manifest");
            reject(()=>Go(h2,cuts,falseScope()),"different institution cannot reuse an existing scope");
            ManualFxReferenceScope falseScope()=>scope with {CustodianKey="SYN-OTHER"};
            foreach(var other in new[]{ManualForeignQuantityUnit.EquityShares,ManualForeignQuantityUnit.BondFaceCurrencyUnits})
                reject(()=>Go(h2,cuts,scope with {Unit=other}),"no stock or bond unit projection through a fund");
            reject(()=>Go(h2,cuts,confirmed:false),"missing whole-original/coverage attestation");
            reject(()=>Go(h2,[cuts[0],cuts[1],cuts[3]]),"cannot skip non-transfer middle cutoff with post-return buy");
            reject(()=>Go(h2,[cuts[0],cuts[1],cuts[1],cuts[3]]),"repeated cutoff cannot replace later observation");
            reject(()=>Go(h2,[cuts[0] with {General=cuts[0].General with {YenCost=6301},Specific=cuts[0].Specific with {YenCost=10559}},..cuts.Skip(1)]),
                "same combined opening yen but swapped account yen blocks before transfer");
            reject(()=>Go(h2,[..cuts.Take(3),cuts[3] with {General=cuts[3].General with {ForeignCost=75},Specific=cuts[3].Specific with {ForeignCost=85}}]),
                "same combined foreign basis but wrong account balances at closing blocks");
            reject(()=>Go(h2,[..cuts.Take(2),cuts[2] with {SpecificCostSource="cutG 0"},cuts[3]]),"reused earlier basis locator for another account");
            foreach(string alias in new[]{"SYN-BUY / p.1 / row 9",NativeLedger.Integrated+" / SYN-BUY / p.1 / row 9","ＳＹＮ-ＢＵＹ / ｐ.１ / ｒｏｗ ９","SYN-BUY","SYN-BUY / p.1","1","SYN-BUY / 1 / 9"})
                reject(()=>Go(h2,[cuts[0] with {GeneralCostSource=alias},..cuts.Skip(1)]),"ordinary row cannot serve as an independent cutoff original");
            foreach(var bad in new[]{"\u200B","cut\u200BG 0","cutG\uFE0F 0","cut\u2800G 0"})
                reject(()=>Go(h2,[cuts[0] with {GeneralCostSource=bad},..cuts.Skip(1)]),"invisible-only or inserted invisible citation");
            // Both a correction against a populated head and an entirely new
            // admission are independently tested before calling Replay.
            foreach(int role in Enumerable.Range(0,4))foreach(var alias in transferAliases)
            {
                reject(()=>Write(h2,id1,FxReviewChange.Correct,Role(e1,role,alias)),
                    "copied transfer document rejected at correct itself");
                var kept=store.RestoreFxReview(owner,code,ledger,true,h2);
                check(kept.Active.Count==2&&kept.Active[id1]==e1&&kept.Active[id2]==e2,
                    "copied transfer correction leaves fixed records and head unchanged");
            }
            var h4=h2;
            foreach(int role in Enumerable.Range(0,4))
            {
                // Similar-looking but distinct original citation still needs all
                // other validation, and is not rejected solely by a shared prefix.
                var distinct=Role(e1,role,"SYN-BUY / p.1 / row 90 / signed original");
                var accepted=Write(h4,id1,FxReviewChange.Correct,distinct);
                check(Go(accepted,cuts).General==x.General&&Go(accepted,cuts).Specific==x.Specific,
                    "a distinct citation preserves reconciled totals");
                h4=Write(accepted,id1,FxReviewChange.Correct,e1);
                var badTransfer=new FxReviewRequest(Guid.NewGuid(),id1,h4,FxReviewChange.Correct,Role(e1,role,transferAliases[1]),
                    "synthetic historical transfer citation");
                var historical=SeedLegacy(file,ledger,badTransfer);
                var replayed=store.AppendFxReview(owner,code,ledger,badTransfer,true,true);
                check(replayed.AlreadyRecorded&&replayed.Operation==historical&&replayed.Current==historical,
                    "re-delivery of historical copied transfer records is not a new approval");
                reject(()=>Go(historical,cuts),"historical copied transfer evidence still cannot replay");
                h4=Write(historical,id1,FxReviewChange.Correct,e1);
                var repairedTransfer=Go(h4,cuts);
                check(repairedTransfer.General==x.General&&repairedTransfer.Specific==x.Specific,
                    "explicit repair of each historical role restores both account balances");
            }
            foreach(int role in Enumerable.Range(0,2))foreach(var alias in transferAliases)
            {
                reject(()=>Write(h4,id1,FxReviewChange.Correct,CutRole(e1,role,alias)),
                    "copied cutoff document rejected at correct itself");
                var kept=store.RestoreFxReview(owner,code,ledger,true,h4);
                check(kept.Active.Count==2&&kept.Active[id1]==e1&&kept.Active[id2]==e2,
                    "copied cutoff correction leaves fixed records and head unchanged");
            }
            foreach(int role in Enumerable.Range(0,2))
            {
                var distinct=CutRole(e1,role,"SYN-BUY / p.1 / row 91 / independently signed cutoff");
                var accepted=Write(h4,id1,FxReviewChange.Correct,distinct);
                reject(()=>Go(accepted,cuts),"distinct cutoff evidence cannot be substituted by the former source even at identical dates and balances");
                var distinctResult=Go(accepted,MatchingCutInputs(distinct));
                check(distinctResult.General==x.General&&distinctResult.Specific==x.Specific,
                    "distinct cutoff source with its exact independent inputs preserves the reconciled totals");
                h4=Write(accepted,id1,FxReviewChange.Correct,e1);
                var badCut=CutRole(e1,role,transferAliases[1]);
                var badRequest=new FxReviewRequest(Guid.NewGuid(),id1,h4,FxReviewChange.Correct,badCut,"synthetic old cutoff");
                var historicalCut=SeedLegacy(file,ledger,badRequest);
                var repeated=store.AppendFxReview(owner,code,ledger,badRequest,true,true);
                check(repeated.AlreadyRecorded&&repeated.Operation==historicalCut&&repeated.Current==historicalCut,
                    "historical copied cutoff re-delivery is not a new approval");
                reject(()=>Go(historicalCut,MatchingCutInputs(badCut)),
                    "even exactly matching historical copied cutoff cannot be a replay original");
                h4=Write(historicalCut,id1,FxReviewChange.Correct,e1);
                var repairedCut=Go(h4,cuts);
                check(repairedCut.General==x.General&&repairedCut.Specific==x.Specific,
                    "explicit cutoff repair restores both account balances");
            }
            // Same actual buys/transfers, adjacent transfer windows. The buy has its own independent source.
            var adjacentCuts=new[]{cuts[0],cuts[2],cuts[3]};
            var adjacentLedger=ledger with {Holdings=ledger.Holdings.Where(h=>h.Date!=D(4)).ToArray(),
                Checks=[new(D(8),code,12,2,14,12,2,14),new(D(12),code,14,0,14,14,0,14)]};
            var a=e1 with {End=cuts[2].Cut};
            var purchase=new ManualForeignPurchaseProof("synthetic independent broker purchase receipt",buy.Source,buy.Page,buy.Row,owner,custodian,code,"USD",
                D(5),D(6),2,30,4800,true);
            ManualTransferEvidence Join(ManualForeignPurchaseProof receipt)=>e2 with {Basis=e2.Basis with {
                ForeignProof=e2.Basis.ForeignProof! with {PriorSpecificPurchase=receipt}}};
            var b=Join(purchase);var store2=new WorkStore(Path.Combine(directory.FullName,"adjacent.sqlite"));_=store2.List();
            FxReviewCursor Put(FxReviewCursor previous,Guid id,FxReviewChange change,ManualTransferEvidence entry)=>
                store2.AppendFxReview(owner,code,adjacentLedger,new(Guid.NewGuid(),id,previous,change,entry,"synthetic link"),true,true).Current;
            if(reverseOrder)
                reject(()=>Put(FxReviewCursor.Empty,id2,FxReviewChange.Register,b),"adjacent purchase proof without its preceding active transfer must not be recorded");
            var k1=Put(FxReviewCursor.Empty,id1,FxReviewChange.Register,a);
            check(k1.Revision==1&&store2.RestoreFxReview(owner,code,adjacentLedger,true,k1).Active.Count==1,"rejected orphan cannot mutate the account journal");
            reject(()=>ManualFxReferenceReplay.ReplayCurrent(store2,adjacentLedger,scope,k1,adjacentCuts,true),
                "partial journal cannot explain the later transfer cutoff");
            string[] aliases=["SYN-BUY / p.1 / row 9",NativeLedger.Integrated+" / SYN-BUY / p.1 / row 9",
                "ＳＹＮ－ＢＵＹ　／　ｐ．１　／　ｒｏｗ　９","SYN-BUY / p.1","SYN-BUY","1",
                NativeLedger.Integrated+" / SYN-BUY / p.1","SYN-BUY / 1 / 9"];
            foreach(var alias in aliases)
            {
                reject(()=>Put(k1,id2,FxReviewChange.Register,Join(purchase with {Source=alias})),
                    "copied purchase locator rejected by register itself, without calling replay");
                check(store2.RestoreFxReview(owner,code,adjacentLedger,true,k1).Active.Count==1,
                    "failed register preserves the prior pinned revision and active set");
            }
            var k2=Put(k1,id2,FxReviewChange.Register,b);
            var actual=ManualFxReferenceReplay.ReplayCurrent(store2,adjacentLedger,scope,k2,adjacentCuts,true);
            check(actual.General==x.General&&actual.Specific==x.Specific&&actual.OriginalTrades==1&&actual.ConfirmedTransfers==2,
                "adjacent transfers plus separately proven specific repurchase: chronological write after any rejected orphan, no doubled payment");
            foreach(var alias in aliases)
            {
                reject(()=>Put(k2,id2,FxReviewChange.Correct,Join(purchase with {Source=alias})),
                    "copied purchase locator rejected by correct itself, without calling replay");
                var saved=store2.RestoreFxReview(owner,code,adjacentLedger,true,k2);
                check(saved.Active.Count==2&&saved.Active[id2]==b,"failed correction keeps the independent receipt and head");
            }
            // Model a historical committed revision in this isolated synthetic DB. The old
            // format must remain readable for explicit repair, never promoted to calculation.
            var legacy=new FxReviewRequest(Guid.NewGuid(),id2,k2,FxReviewChange.Correct,
                Join(purchase with {Source=aliases[0]}),"synthetic historical receipt");
            var k3=WorkStore.PreviewFxReviewCursor(owner,code,adjacentLedger,legacy,true);
            using(var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=Path.Combine(directory.FullName,"adjacent.sqlite"),Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString()))
            {
                db.Open();using var tx=db.BeginTransaction();using var c=db.CreateCommand();c.Transaction=tx;
                c.Parameters.AddWithValue("$u",owner);c.Parameters.AddWithValue("$c",code);
                c.CommandText="SELECT ledger FROM fx_review_head_v1 WHERE customer=$u AND code=$c";
                var ledgerKey=(string)c.ExecuteScalar()!;
                var body=JsonSerializer.SerializeToUtf8Bytes(new{Version=1,Owner=owner,Code=code,Ledger=ledgerKey,Request=legacy});
                c.Parameters.AddWithValue("$r",k3.Revision);c.Parameters.AddWithValue("$d",k3.Digest);
                c.Parameters.AddWithValue("$o",legacy.OperationId.ToString("D"));c.Parameters.AddWithValue("$b",body);
                c.CommandText="INSERT INTO fx_review_log_v1(customer,code,revision,operation,body,digest) VALUES($u,$c,$r,$o,$b,$d)";
                check(c.ExecuteNonQuery()==1,"one synthetic legacy revision seeded");
                c.CommandText="UPDATE fx_review_head_v1 SET revision=$r,digest=$d WHERE customer=$u AND code=$c AND revision=$pr AND digest=$pd";
                c.Parameters.AddWithValue("$pr",k2.Revision);c.Parameters.AddWithValue("$pd",k2.Digest);
                check(c.ExecuteNonQuery()==1,"only the expected historical head advanced");tx.Commit();
            }
            var retry=store2.AppendFxReview(owner,code,adjacentLedger,legacy,true,true);
            check(retry.AlreadyRecorded&&retry.Operation==k3&&retry.Current==k3,"retry of an existing revision is not a new purchase approval");
            reject(()=>ManualFxReferenceReplay.ReplayCurrent(store2,adjacentLedger,scope,k3,adjacentCuts,true),
                "legacy copied locator remains ineligible for calculation");
            if(reverseOrder)
            {
                var cancelled=store2.AppendFxReview(owner,code,adjacentLedger,new(Guid.NewGuid(),id2,k3,FxReviewChange.Cancel,null,"withdraw unsupported purchase"),true,true).Current;
                check(store2.RestoreFxReview(owner,code,adjacentLedger,true,cancelled).Active.Count==1,"legacy correction can be explicitly canceled");
            }
            else
            {
                var repaired=Put(k3,id2,FxReviewChange.Correct,Join(purchase with {Source="SYN-BUY independent signed receipt / item 9"}));
                var recovered=ManualFxReferenceReplay.ReplayCurrent(store2,adjacentLedger,scope,repaired,adjacentCuts,true);
                check(recovered.General==actual.General&&recovered.Specific==actual.Specific,"explicit repair restores both independently bound account balances");
            }
            var withdrawnTransfer=new FxReviewRequest(Guid.NewGuid(),id1,h4,FxReviewChange.Correct,
                Role(e1,reverseOrder?2:3,transferAliases[0]),"synthetic unsupported transfer citation");
            var withdrawalHead=SeedLegacy(file,ledger,withdrawnTransfer);
            reject(()=>Go(withdrawalHead,cuts),"historical unsupported role remains blocked before cancellation");
            var h5=Write(withdrawalHead,id1,FxReviewChange.Cancel,null);
            check(store.RestoreFxReview(owner,code,ledger,true,h5).Active.Keys.SequenceEqual(new[]{id2}),
                "historical copied transfer evidence may be explicitly canceled, even while replay is blocked");
            reject(()=>Go(h5,cuts),"canceled transfer still required by account movement blocks output");
            reject(()=>Go(h4,cuts),"stale returned journal head never restores canceled result");
            var h6=Write(h5,id2,FxReviewChange.Cancel,null);
            reject(()=>Go(h6,cuts),"all canceled means no current reference");
            var isolatedCutPath=Path.Combine(directory.FullName,"cut-withdrawal.sqlite");
            var isolatedCutStore=new WorkStore(isolatedCutPath);_=isolatedCutStore.List();
            var firstCut=isolatedCutStore.AppendFxReview(owner,code,ledger,new(Guid.NewGuid(),id1,FxReviewCursor.Empty,FxReviewChange.Register,e1,"signed first cutoff"),true,true).Current;
            var copiedCut=CutRole(e1,reverseOrder?1:0,transferAliases[1]);
            var oldCopiedCut=SeedLegacy(isolatedCutPath,ledger,new(Guid.NewGuid(),id1,firstCut,FxReviewChange.Correct,copiedCut,"synthetic unsupported old cutoff"));
            var noCut=isolatedCutStore.AppendFxReview(owner,code,ledger,new(Guid.NewGuid(),id1,oldCopiedCut,FxReviewChange.Cancel,null,"withdraw unsupported cutoff"),true,true).Current;
            var noActive=isolatedCutStore.RestoreFxReview(owner,code,ledger,true,noCut);
            check(noActive.Active.Count==0&&noActive.Head==noCut,"historical copied cutoff may be withdrawn without promoting it to replay");
        }
        finally{foreach(string owned in new[]{file,Path.Combine(directory.FullName,"adjacent.sqlite"),Path.Combine(directory.FullName,"cut-withdrawal.sqlite")})if(File.Exists(owned))File.Delete(owned);directory.Delete();}
        }
    }
}
