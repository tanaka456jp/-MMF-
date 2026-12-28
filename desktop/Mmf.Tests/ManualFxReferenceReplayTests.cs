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
        foreach(bool reverseOrder in new[]{false,true})
        {
        var directory=Directory.CreateTempSubdirectory("MMF-replay-test-");var file=Path.Combine(directory.FullName,"synthetic.sqlite");
        try
        {
            var store=new WorkStore(file);_=store.List();
            var id1=Guid.NewGuid();var id2=Guid.NewGuid();
            FxReviewCursor Write(FxReviewCursor prev,Guid id,FxReviewChange change,ManualTransferEvidence? e)=>
                store.AppendFxReview(owner,code,ledger,new(Guid.NewGuid(),id,prev,change,e,"synthetic source recheck"),true,true).Current;
            var h1=Write(FxReviewCursor.Empty,reverseOrder?id2:id1,FxReviewChange.Register,reverseOrder?e2:e1);
            var h2=Write(h1,reverseOrder?id1:id2,FxReviewChange.Register,reverseOrder?e1:e2);
            ManualFxReferenceResult Go(FxReviewCursor h,ManualFxReferenceCut[] inputs,ManualFxReferenceScope? s=null,bool confirmed=true)=>
                ManualFxReferenceReplay.ReplayCurrent(new WorkStore(file),ledger,s??scope,h,inputs,confirmed);
            var x=Go(h2,cuts);
            check(x.Head==h2&&x.Through==D(12)&&x.General==new Opening(7,76,10530)&&x.Specific==new Opening(7,84,11130)&&
                x.ReferenceYenPerSingleUnit==10530m/7m&&x.OriginalTrades==1&&x.ConfirmedTransfers==2,"reopened multi-transfer plus post-return specific buy (unrounded MMF reference only)");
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
            var badE=e1 with {Debit=e1.Debit with {Source=NativeLedger.Integrated+" / SYN-BUY / p.1 / row 9"}};
            FxReviewCursor? h3=null;
            reject(()=>{h3=Write(h2,id1,FxReviewChange.Correct,badE);_=Go(h3,cuts);},"ordinary row cannot supply the separate evidence for a transfer leg");
            var h4=h3==null?h2:Write(h3,id1,FxReviewChange.Correct,e1);
            check(Go(h4,cuts).General==x.General,"restored evidence recalculates exactly from originals");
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
            var h5=Write(h4,id1,FxReviewChange.Cancel,null);
            reject(()=>Go(h5,cuts),"canceled transfer still required by account movement blocks output");
            reject(()=>Go(h4,cuts),"stale returned journal head never restores canceled result");
            var h6=Write(h5,id2,FxReviewChange.Cancel,null);
            reject(()=>Go(h6,cuts),"all canceled means no current reference");
        }
        finally{foreach(string owned in new[]{file,Path.Combine(directory.FullName,"adjacent.sqlite")})if(File.Exists(owned))File.Delete(owned);directory.Delete();}
        }
    }
}
