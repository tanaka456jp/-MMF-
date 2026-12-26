using Mmf.Core;
using System.Globalization;

// Ordinary domestic saved reference snapshots, both profiles without required
// receipt dates. Exercises product entry and report, not a standalone date mock.
internal static class GeneralUnitDateFixture
{
    internal static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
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
}
