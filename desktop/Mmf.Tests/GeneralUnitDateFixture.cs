using Mmf.Core;
using System.Globalization;

// Ordinary domestic saved reference snapshots, both profiles without required
// receipt dates. Exercises product entry and report, not a standalone date mock.
internal static class GeneralUnitDateFixture
{
    internal static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        CheckInventoryCurrency(check);
        var day0=new DateOnly(2025,12,30);
        DateOnly D(int day)=>day0.AddDays(day);
        DateOnly? RD(int? day)=>day.HasValue?D(day.Value):null;
        foreach(var profile in new[]{BasisProfile.GeneralShares,BasisProfile.GeneralFund10000})
        {
            int quote=profile==BasisProfile.GeneralShares?1:10000;
            var key=new SecurityKey("SYN domestic "+profile,"JPY");
            var general=new AccountKey(key,Account.General);var specific=new AccountKey(key,Account.Specific);
            var rule=new BasisRule(profile,quote,0);
            Trade TradeRow(int index,int tradeDay,int? receipt,Account account=Account.General)=>new(key.Name,key.Currency,account,D(tradeDay),Kind.Buy,
                quote,100,null,null,"synthetic dated source",index+1){Receipt=RD(receipt)};
            WorkSnapshot Snapshot(Trade[] rows,Opening? generalOpening=null,bool basis=true)
            {
                var g=generalOpening??new Opening(0,0,0);
                var p=new Preview(rows,[]){References=[new(key,D(10),g.Quantity)]};
                var selection=Scope.Select(p,rows.Min(r=>r.Date),rows.Max(r=>r.Date),[key]);
                var opening=new Dictionary<AccountKey,Opening>{{general,g},{specific,new(0,0,0)}};
                var saved=WorkSnapshot.Capture("SYN-RECEIPT-DATE",p,selection,opening,[],new Dictionary<(string,int),FxOverride>());
                return basis?saved.WithBasis(general,rule,true):saved;
            }
            void Case(string name,int[] td,int?[] receipts,int asOf,string dateLabel,bool settlementValid,bool reverseInput=false)
            {
                var rows=td.Select((tradeDay,i)=>TradeRow(i,tradeDay,receipts[i])).ToArray();
                var saved=Snapshot(reverseInput?rows.Reverse().ToArray():rows);
                var basis=saved.BasisComparisons.Single();
                // Prove domestic rule and actual reference replay accepted these raw
                // receipts; never sanitize them just to make a display test pass.
                check(!basis.Rule.NeedsReceipt&&basis.Rows.Select(r=>r.Receipt).SequenceEqual(receipts.Select(RD))&&
                    saved.Replay().Accounts.Single(a=>a.Key==general).Quantity==rows.Length*quote,
                    name+" saved raw domestic comparison "+profile);
                var observed=GeneralUnitList.Build(saved).Single();
                check(observed.AsOf==D(asOf)&&observed.Status==dateLabel+" / 比較条件 / 整数円のみ",
                    name+" date/status "+profile);
                check(observed.Quantity==rows.Length*quote&&observed.YenCost==100*rows.Length&&observed.Unit==100&&
                    observed.Quote==quote&&observed.Decimals==0&&basis.YenCost==observed.YenCost&&basis.Quantity==observed.Quantity,
                    name+" unchanged quantity, cost and quote "+profile);
                if(settlementValid)
                    check(BasisYears.Summarize(basis,new(0,0,0),true)[^1].AsOf==observed.AsOf,name+" existing year grouping agrees");
                else reject(()=>BasisYears.Summarize(basis,new(0,0,0),true),name+" existing year grouping already rejected receipt ordering/missing");
                var rendered=ReferenceReports.BuildGeneralUnits(saved).Pages.Single().Rows.Single();
                check(rendered[1].StartsWith(D(asOf).ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)+"\n",StringComparison.Ordinal)&&rendered[3]==observed.Status,
                    name+" report preserves date warning");
            }
            Case("valid monotone across year boundary",[0,1],[3,5],5,"最終受渡日",true);
            Case("valid shared final settlement",[0,1],[3,3],3,"最終受渡日",true);
            Case("valid receipt equals trade",[0,1],[0,1],1,"最終受渡日",true);
            Case("reference replay orders source by trade and row",[0,1],[3,5],5,"最終受渡日",true,true);
            Case("receipt precedes trade",[0,1],[-1,3],1,"最終約定日（参考・受渡日不整合）",false);
            Case("reversed settlement chronology",[0,1],[4,3],1,"最終約定日（参考・受渡日不整合）",false);
            Case("same trade day reversed row settlements",[0,0],[4,3],0,"最終約定日（参考・受渡日不整合）",false,true);
            Case("missing first settlement",[0,1],[null,3],1,"最終約定日（参考・受渡未確認）",false);
            Case("missing last settlement",[0,1],[3,null],1,"最終約定日（参考・受渡未確認）",false);
            Case("all settlements missing",[0,1],[null,null],1,"最終約定日（参考・受渡未確認）",false);
            Case("missing with intervening reversed settlements",[0,1,2],[5,null,4],2,"最終約定日（参考・受渡未確認・受渡日不整合）",false);
            Case("missing with earlier-than-trade settlement",[0,1],[null,0],1,"最終約定日（参考・受渡未確認・受渡日不整合）",false);
            // Other-account activity cannot manufacture a general-account receipt.
            var empty=Snapshot([TradeRow(0,0,7,Account.Specific)],new Opening(quote,100,100));
            var emptyRow=GeneralUnitList.Build(empty).Single();
            check(empty.BasisComparisons.Single().Rows.Length==0&&emptyRow.AsOf==empty.End&&emptyRow.Status.StartsWith("無取引・対象終了日",StringComparison.Ordinal)&&
                emptyRow.Quantity==quote&&emptyRow.YenCost==100&&emptyRow.Unit==100,"empty general rows unchanged "+profile);
            var unsaved=GeneralUnitList.Build(Snapshot([TradeRow(0,0,2)],basis:false)).Single();
            check(unsaved.AsOf==null&&unsaved.Unit==null&&unsaved.YenCost==null&&unsaved.Status=="商品別規則未保存","missing basis never substituted "+profile);
        }
    }

    // A matching code, indexed name and account quantity do not establish the
    // denomination of an independently selected historical cost comparison.
    static void CheckInventoryCurrency(Action<bool,string> check)
    {
        var start=new DateOnly(2026,1,1);var asOf=start.AddDays(2);var later=asOf.AddDays(3);
        const string code="SYN-XQ",name="Synthetic listed security";
        NativePreview Source(string? currency,string? laterCurrency=null,string selectedCode=code)
        {
            var rows=new List<NativeTrade>();var holdings=new List<NativeHolding>();var checks=new List<NativeCheck>();
            decimal balance=9;var first=new NativeHolding(start,selectedCode,name,balance,"9 株",name,"","SYN ledger","1");holdings.Add(first);
            void Period(DateOnly end,string? cc,int n)
            {
                decimal prior=balance;
                if(cc!=null)
                {
                    rows.Add(new(selectedCode,name,"特定口座",cc,end.AddDays(-1),end,"買付",1,10,null,10,1000,"","","SYN fill",n.ToString(),n));
                    balance+=1;
                }
                holdings.Add(first with {Date=end,Quantity=balance,OriginalQuantity=balance.ToString(CultureInfo.InvariantCulture)+" 株",Page=n.ToString()});
                checks.Add(new(end,selectedCode,prior,balance-prior,balance,prior,balance-prior,balance));
            }
            Period(asOf,currency,2);if(laterCurrency!=null)Period(later,laterCurrency,3);
            return new([new(selectedCode,name,"SYN",rows.Count,9,balance)],rows,holdings){CheckComplete=true,Checks=checks};
        }
        CustomerUnitRow Selected(string cc,DateOnly day,decimal qty)=>new(new(new(Guid.Parse("53994dd3-447f-42ec-b612-4e57940b199c"),SpecialHistoryKind.Ordinary),
            new(name+" ["+code+"]",cc),code,"SYN",day,true),qty,100m*qty,1,0,qty==0m?null:100m,"SYN");
        // The renderer is deliberately internal: product callers must use WorkStore's
        // evidence-bound report route. Bind only this exact signature for this fixture.
        var renderMethod=typeof(ReferenceReports).GetMethod("BuildCustomerGeneralUnits",
            System.Reflection.BindingFlags.Static|System.Reflection.BindingFlags.NonPublic,
            binder:null,types:[typeof(string),typeof(DateOnly),typeof(CustomerUnitRow[]),typeof(CustomerUnitInventoryRow[])],modifiers:null)
            ??throw new MissingMethodException(typeof(ReferenceReports).FullName,"BuildCustomerGeneralUnits");
        var render=renderMethod.CreateDelegate<Func<string,DateOnly,CustomerUnitRow[],CustomerUnitInventoryRow[],ReportBook>>();
        void Case(string tag,NativePreview[] originals,string cc,DateOnly day,decimal qty,string expected)
        {
            var row=Selected(cc,day,qty);
            var observed=WorkStore.AuditCustomerUnitInventory(originals,day,[row]).Single(x=>x.Code==code);
            check(observed.Status==expected,tag+" inventory currency");
            if(qty>0)
            {
                var report=render("SYN",day,[row],[observed]);
                var counts=expected.Contains("要確認",StringComparison.Ordinal)?"範囲確認0件・要確認1件":"範囲確認1件・要確認0件";
                check(report.Pages.All(p=>p.Scope.Contains(counts,StringComparison.Ordinal)),tag+" reference report coverage");
            }
        }
        const string ok="選択済・全口座数量範囲内",mismatch="選択履歴・取引通貨要確認";
        Case("USD trade vs EUR selection",[Source("USD")],"EUR",asOf,5,mismatch);
        Case("positive original even when selected zero",[Source("USD")],"EUR",asOf,0,mismatch);
        Case("same currency",[Source("USD")],"USD",asOf,5,ok);
        Case("rowless source does not infer a currency",[Source(null)],"EUR",asOf,5,ok);
        Case("separate histories disagree",[Source("USD"),Source("EUR")],"USD",asOf,5,mismatch);
        Case("same source observed changing currency",[Source("USD","EUR")],"EUR",later,5,mismatch);
        Case("unrecognized original currency",[Source("???")],"USD",asOf,5,mismatch);
        Case("future trade cannot supply earlier denomination",[Source(null,"EUR")],"USD",asOf,5,ok);
        Case("unrelated code does not contaminate selected code",[Source("USD"),Source("EUR",selectedCode:"OTHER")],"USD",asOf,5,ok);
    }
}
