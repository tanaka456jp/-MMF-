using Mmf.Core;
using ClosedXML.Excel;

internal static class OrdinaryReportBindingFixture
{
    internal static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        var start=new DateOnly(2025,1,6);var end=start.AddDays(1);
        var key=new SecurityKey("synthetic report","USD");
        var rows=new Trade[]{
            new(key.Name,key.Currency,Account.General,start,Kind.Buy,100,100,null,null,"synthetic",1){Receipt=start.AddDays(2)},
            new(key.Name,key.Currency,Account.General,end,Kind.Sell,40,40,null,null,"synthetic",2){Receipt=end.AddDays(2)}
        };
        var preview=new Preview(rows,[]){References=[Scope.Reconcile(key,rows,[new(key,end.AddDays(24),80,20,100,40)])]};
        var opening=new Dictionary<AccountKey,Opening>{{new(key,Account.General),new(0,0,0)},
            {new(key,Account.Specific),new(20,20,2800)}};
        var selection=Scope.Select(preview,start,end,[key]);
        var rates=new FxTable([new(start,"USD",150,148,149),new(end,"USD",152,150,151)]);
        var result=ReferenceCalculation.Run(preview,selection,opening,rates,new Dictionary<(string,int),FxOverride>());
        var list=result.Details.ToArray();
        var accounts=result.Accounts.ToArray();
        void CheckRejected(ReferenceResult bad,string label)=>reject(
            ()=>ReferenceReports.Build("synthetic",start,end,bad),"ordinary report "+label);
        ReferenceResult Change(CalculatedTrade x)=>result with {Details=[x,list[1]]};
        var one=list[0];
        reject(()=>ReferenceReports.Build("synthetic",start.AddDays(1),end,result),"ordinary report stale opening interval");
        reject(()=>ReferenceReports.Build("synthetic",start,end.AddDays(-1),result),"ordinary report stale ending interval");
        // Exchange a balance from another legitimate source row, preserving
        // its numeric values. Its date, kind and evidence are not interchangeable.
        CheckRejected(Change(one with {Balance=list[1].Balance}),"wrong balance row");
        CheckRejected(Change(one with {Fx=one.Fx with {Yen=one.Fx.Yen+1m}}),"FX amount vs converted trade");
        CheckRejected(Change(one with {Fx=one.Fx with {Trade=one.Fx.Trade with {Receipt=start.AddDays(3)}}}),"source settlement mismatch");
        CheckRejected(Change(one with {Balance=one.Balance with {Trade=one.Balance.Trade with {Account=Account.Specific}}}),"other account balance");
        CheckRejected(Change(one with {Balance=one.Balance with {Trade=one.Balance.Trade with {Currency="EUR"}}}),"other currency balance");
        CheckRejected(Change(one with {Balance=one.Balance with {Trade=one.Balance.Trade with {Source="unrelated"}}}),"other source");
        CheckRejected(Change(one with {Fx=one.Fx with {Issue="synthetic hold"}}),"unresolved FX");
        CheckRejected(result with {Details=[one,list[1],one]},"duplicate original row");
        CheckRejected(result with {Details=[list[1],one]},"date order");
        CheckRejected(result with {Details=[one]},"stale closing summary with missing last trade");
        var general=accounts.Single(x=>x.Key.Account==Account.General);
        var specific=accounts.Single(x=>x.Key.Account==Account.Specific);
        CheckRejected(result with {Accounts=[general,general,specific]},"duplicate account");
        CheckRejected(result with {Accounts=[specific]},"orphan account detail");
        CheckRejected(result with {Accounts=[general with {ForeignCost=general.ForeignCost+1},specific]},"foreign closing mismatch");
        CheckRejected(result with {Accounts=[general with {YenCost=general.YenCost+1},specific]},"yen closing mismatch");
        CheckRejected(result with {Accounts=[general with {SaleCost=general.SaleCost+1},specific]},"sales subtotal mismatch");
        CheckRejected(result with {Accounts=[general,specific with {YenCost=specific.YenCost+1}]},"no-trade account changed");
        var unrelated=one.Fx.Trade with {Security="unrelated"};
        var changedFx=one with {Fx=one.Fx with {Trade=unrelated}};
        var converted=unrelated with {Yen=one.Fx.Yen,Rate=one.Fx.Rate};
        var changedBalance=one with {Balance=one.Balance with {Trade=converted}};
        reject(()=>ReferenceReports.Build("synthetic",start,end,Change(changedFx),key),
            "selected report cannot hide first row by changing its FX security");
        reject(()=>ReferenceReports.Build("synthetic",start,end,Change(changedBalance),key),
            "selected report cannot hide first row by changing its balance security");
        var other=changedFx with {Balance=changedBalance.Balance};
        var withOther=result with {Details=[..result.Details,other]};
        reject(()=>ReferenceReports.Build("synthetic",start,end,withOther),
            "all-account report cannot omit orphan detail");
        var validSelected=ReferenceReports.Build("synthetic",start,end,withOther,key);
        check(validSelected.Pages.SelectMany(p=>p.Rows).SelectMany(row=>row)
            .SequenceEqual(ReferenceReports.Build("synthetic",start,end,result,key).Pages.SelectMany(p=>p.Rows).SelectMany(row=>row)),
            "selected report retains valid rows when both identities are outside selection");
        var valid=ReferenceReports.Build("synthetic",start,end,result,key);
        var summary=valid.Pages[0];
        var body=valid.Pages.Single(p=>p.Heading=="取引明細");
        check(summary.Rows[3][1]=="(60)\n9,000"&&summary.Rows[3][2]=="(20)\n2,800"
            &&body.Rows[1][1]=="(40)\n6,000"&&body.Rows[1][2]=="(60)\n9,000",
            "ordinary report preserves exact account foreign and yen pairs");
        check(summary.Rows[4][1]=="150"&&summary.Rows[4][2]=="140"&&
            body.Rows.All(r=>r[3].Split('\n').Contains("参考単価 150"))&&valid.Period=="2025-01-06 ～ 2025-01-07",
            "ordinary report keeps separate units and requested date interval");
        using var stream=new MemoryStream();ReferenceReports.WriteExcel(valid,stream);stream.Position=0;
        using var wb=new XLWorkbook(stream);
        var summaryCell=wb.Worksheet("P001").Cell(9,2).GetString();
        var bodyCell=wb.Worksheet("P002").Cell(7,3).GetString();
        check(summary.Amounts![(3,1)].MatchesExcelText(summaryCell)&&body.Amounts![(1,2)].MatchesExcelText(bodyCell),
            "ordinary report export retains exact paired cell text");
    }
}
