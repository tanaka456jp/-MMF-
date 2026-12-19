namespace Mmf.Core;

// A single-security ordinary native history may participate in the same
// annual chain as a special history. Never infer a boundary from trade dates.
internal sealed record OrdinaryAnnualBridge(WorkSnapshot Snapshot,NativeProvenance Native,string Code,
    ExternalHistoryResult History,Opening General,Opening Specific,SpecialGeneralComparison? Comparison)
{
    public static OrdinaryAnnualBridge Read(WorkSnapshot snapshot)
    {
        void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
        var result=snapshot.Replay();
        if(snapshot.Preview.NativeEvidence is not NativeProvenance native||snapshot.Preview.Bond!=null||
            native.Identities.Length!=1||snapshot.Keys.Length!=1||native.Identities[0].Key!=snapshot.Keys[0])
            throw new InvalidDataException("通常・移管間の引継ぎは単一銘柄の全銘柄原本履歴が必要です。");
        var identity=native.Identities[0];var key=identity.Key;var p=native.Source;
        var security=p.Securities.Single(x=>x.Code==identity.Code);
        var dates=p.Holdings.Select(x=>x.Date).Distinct().Order().ToArray();
        var checks=p.Checks.Where(x=>x.Code==identity.Code).OrderBy(x=>x.Date).ToArray();
        var raw=p.Rows.Where(x=>x.Code==identity.Code).ToArray();
        Need(p.CheckComplete&&p.CheckIssues.Count==0&&p.Checks.All(x=>x.Matches)&&dates.Length>=2&&
            checks.Select(x=>x.Date).SequenceEqual(dates.Skip(1))&&
            raw.Select(x=>x.Row).Distinct().Count()==raw.Length&&
            raw.Length==security.TradeCount&&snapshot.Selection().Trades.SequenceEqual(snapshot.Preview.Trades),
            "通常履歴の全明細・基準日照合が必要です。");
        var g=result.Accounts.Single(x=>x.Key==new AccountKey(key,Account.General));
        var s=result.Accounts.Single(x=>x.Key==new AccountKey(key,Account.Specific));
        decimal prior=g.Opening.Quantity+s.Opening.Quantity;
        Need(security.Opening==prior&&raw.All(x=>x.TradeDate>dates[0]&&x.SettlementDate>=x.TradeDate&&x.SettlementDate<=dates[^1])&&
            result.Details.Count==raw.Length,"期首残高・約定受渡期間を確認してください。");
        var from=dates[0];
        foreach(var cp in checks)
        {
            var delta=raw.Where(x=>x.SettlementDate>from&&x.SettlementDate<=cp.Date).Sum(x=>(x.Buy??0)-(x.Sell??0));
            Need(cp.Prior==prior&&cp.Delta==delta&&cp.Closing==prior+delta,"原本受渡日基準の数量が一致しません。");
            prior=cp.Closing;from=cp.Date;
        }
        Need(prior==security.Closing&&prior==g.Quantity+s.Quantity,"期末数量が一致しません。");
        // Require explicit checkpoint holdings at both boundaries, including zero.
        foreach(var (day,quantity) in new[]{(dates[0],g.Opening.Quantity+s.Opening.Quantity),(dates[^1],prior)})
        {
            var h=p.Holdings.Where(x=>x.Code==identity.Code&&x.Date==day).ToArray();
            Need(h.Length==1&&h[0].Quantity==quantity&&!string.IsNullOrWhiteSpace(h[0].Source)&&!string.IsNullOrWhiteSpace(h[0].Page),
                "原本期首・期末の明示残高資料を確認してください。");
        }
        var events=result.Details.OrderBy(x=>x.Date).ThenBy(x=>x.Fx.Trade.Row).Select(x=>{
            var t=x.Fx.Trade;
            return new OrdinaryEvent(t.Date,t.Row,t.Source+" / row "+t.Row,t with {Yen=x.Fx.Yen,Rate=null});
        }).ToArray();
        var rebuilt=SpecialCalculation.Run(key,g.Opening,s.Opening,events);
        Need(rebuilt.General==new Opening(g.Quantity,g.ForeignCost,g.YenCost)&&rebuilt.Specific==new Opening(s.Quantity,s.ForeignCost,s.YenCost),
            "通常履歴と移管共通計算の口座別残高が一致しません。");
        foreach(var d in rebuilt.Details)
        {
            var o=(OrdinaryEvent)d.Event;var old=result.Details.Single(x=>x.Fx.Trade.Row==o.Trade.Row);
            var balance=o.Trade.Account==Account.General?d.General:d.Specific;
            Need(balance==new Opening(old.Balance.Quantity,old.Balance.ForeignCost,old.Balance.YenCost)&&d.SaleCost==old.SaleCost&&d.Gain==old.Gain,
                "通常履歴の明細別再計算が一致しません。");
        }
        var history=new ExternalHistoryResult(key,dates[0],dates[^1],rebuilt);
        var saved=snapshot.BasisComparisons.SingleOrDefault(x=>x.Key==g.Key);
        SpecialGeneralComparison? comparison=null;
        if(saved!=null)
        {
            var carry=snapshot.BasisCarryOpenings.SingleOrDefault(x=>x.Key==g.Key);
            comparison=SpecialGeneralBasis.CalculateOrdinary(snapshot,native,identity.Code,history,g.Opening,s.Opening,saved.Rule,carry?.YenCost);
            var generalRows=comparison.Rows.Where(x=>events.Single(e=>e.Sequence==x.Sequence).Trade.Account==Account.General).ToArray();
            Need(comparison.Quantity==saved.Quantity&&comparison.YenCost==saved.YenCost&&comparison.ClosingUnit==saved.ClosingUnit&&generalRows.Length==saved.Rows.Length&&
                generalRows.Zip(saved.Rows).All(x=>x.First.Sequence==x.Second.Trade.Row&&x.First.Quantity==x.Second.Quantity&&x.First.YenCost==x.Second.YenCost&&x.First.SaleCost==x.Second.SaleCost&&x.First.Gain==x.Second.Gain),
                "通常履歴の商品別保存値が一致しません。");
        }
        return new(snapshot,native,identity.Code,history,g.Opening,s.Opening,comparison);
    }
    public SpecialGeneralComparison Calculate(BasisRule rule,decimal carry)
        =>SpecialGeneralBasis.CalculateOrdinary(Snapshot,Native,Code,History,General,Specific,rule,carry);
}
