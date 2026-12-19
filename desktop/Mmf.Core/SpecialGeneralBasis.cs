namespace Mmf.Core;

// Separate, explicitly selected VBA-style general-account comparison.
// Confirmed transfer basis is carried verbatim, not inferred from rounded units.
// This is not a tax determination or a replacement for the unrounded history.
public record SpecialGeneralRow(DateOnly Date,DateOnly Receipt,int Sequence,string Kind,decimal Quantity,decimal YenCost,decimal? Unit,decimal? SaleCost,decimal? Gain);
public record SpecialGeneralYear(DateOnly AsOf,decimal Quantity,decimal YenCost,decimal? Unit,decimal SaleCost,decimal Gain);
public record SpecialGeneralComparison(BasisRule Rule,decimal Quantity,decimal YenCost,decimal? ClosingUnit,SpecialGeneralRow[] Rows,SpecialGeneralYear[] Checkpoints);
public static class SpecialGeneralBasis
{
    public static SpecialGeneralComparison Calculate(InternalSnapshot snapshot,BasisRule rule)
    {
        return CalculateVerified(snapshot,snapshot.Replay(),rule);
    }
    internal static SpecialGeneralComparison CalculateVerified(InternalSnapshot snapshot,InternalFxResult result,BasisRule rule,decimal? carriedYen=null)
    {
        var choices=snapshot.Overrides.ToDictionary(x=>x.Row,x=>new FxOverride(x.Type,x.Specified));
        return Run(snapshot.Preview,snapshot.Code,snapshot.General,snapshot.Specific,result.History,result.Rates,snapshot.Quotes,choices,rule,carriedYen);
    }
    public static SpecialGeneralComparison Calculate(ExternalSnapshot snapshot,BasisRule rule)
    {
        return CalculateVerified(snapshot,snapshot.Replay(),rule);
    }
    internal static SpecialGeneralComparison CalculateVerified(ExternalSnapshot snapshot,ExternalHistoryResult result,BasisRule rule,decimal? carriedYen=null)
    {
        var choices=snapshot.Overrides.ToDictionary(x=>x.Row,x=>new FxOverride(x.Type,x.Specified));
        return Run(snapshot.Preview,snapshot.Code,snapshot.General,snapshot.Specific,result,snapshot.Rates,snapshot.Quotes,choices,rule,carriedYen);
    }
    internal static SpecialGeneralComparison CalculateOrdinary(WorkSnapshot snapshot,NativeProvenance native,string code,ExternalHistoryResult history,
        Opening general,Opening specific,BasisRule rule,decimal? carriedYen=null)
    {
        var rates=snapshot.Result.Details.Select(x=>x.Fx).ToArray();
        var choices=snapshot.Overrides.ToDictionary(x=>x.Row,x=>x.Value);
        return Run(native.Source,code,general,specific,history,rates,snapshot.Quotes,choices,rule,carriedYen);
    }
    internal static void Verify(SpecialGeneralComparison stored,SpecialGeneralComparison rebuilt)
    {
        if(stored.Rule!=rebuilt.Rule||stored.Quantity!=rebuilt.Quantity||stored.YenCost!=rebuilt.YenCost||stored.ClosingUnit!=rebuilt.ClosingUnit||
            stored.Rows==null||stored.Checkpoints==null||!stored.Rows.SequenceEqual(rebuilt.Rows)||!stored.Checkpoints.SequenceEqual(rebuilt.Checkpoints))
            throw new InvalidDataException("一般口座の商品別保存値と再計算が一致しません。");
    }
    static SpecialGeneralComparison Run(NativePreview p,string code,Opening opening,Opening specific,ExternalHistoryResult history,
        IReadOnlyList<FxResolution> rates,IEnumerable<FxQuote> quotes,IReadOnlyDictionary<int,FxOverride> choices,BasisRule rule,decimal? carriedYen=null)
    {
        void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
        var key=new AccountKey(history.Key,Account.General);
        if(carriedYen.HasValue)opening=opening with {YenCost=carriedYen.Value};
        _=VbaBasis.Run(key,opening,rule,[]);
        decimal q=opening.Quantity,y=opening.YenCost;
        var raw=p.Rows.Where(x=>x.Code==code).ToDictionary(x=>x.Row);
        var fxTable=new FxTable(quotes);
        var rows=new List<SpecialGeneralRow>();
        var totals=new List<decimal>();
        DateOnly priorReceipt=history.Start;
        foreach(var d in history.Result.Details)
        {
            var e=d.Event;DateOnly receipt=e.Date;decimal? sale=null,gain=null;
            string kind;
            if(e is OrdinaryEvent o)
            {
                var original=raw[o.Trade.Row];
                receipt=original.SettlementDate??throw new InvalidDataException("商品別比較には原本受渡日が必要です。");
                Need(receipt>=e.Date,"原本受渡日を確認してください。");
                kind=o.Trade.KindName+" / "+o.Trade.AccountName;
                if(o.Trade.Account==Account.General)
                {
                    // Re-resolve the exact saved choice; do not parse or trust a display label.
                    var saved=rates.SingleOrDefault(x=>x.Trade.Row==o.Trade.Row&&x.Trade.Source==o.Trade.Source);
                    var trade=(saved?.Trade??o.Trade) with {Receipt=receipt};
                    var choice=choices.GetValueOrDefault(o.Trade.Row);
                    var resolved=fxTable.Resolve(trade,choice?.Type,choice?.Specified);
                    Need(resolved.Issue==null&&resolved.Yen==o.Trade.Yen&&
                        (saved==null||resolved.Rate==saved.Rate&&resolved.Type==saved.Type),"保存為替の再照合に失敗しました。");
                    var result=VbaBasis.Run(key,new Opening(q,0,y),rule,[resolved]);
                    var row=result.Rows.Single();q=result.Quantity;y=result.YenCost;sale=row.SaleCost;gain=row.Gain;
                }
            }
            else if(e is TransferEvent t)
            {
                kind=t.From==Account.General?"一般→特定":"特定→一般";
                var sign=t.From==Account.General?-1:1;
                q+=sign*t.Quantity;y+=sign*t.YenCost;
            }
            else if(e is ExternalTransferEvent tExternal)
            {
                kind=(tExternal.Incoming?"外部入庫":"外部出庫")+" / "+(tExternal.Account==Account.General?"一般口座":"特定口座");
                if(tExternal.Account==Account.General)
                {var sign=tExternal.Incoming?1:-1;q+=sign*tExternal.Quantity;y+=sign*tExternal.YenCost;}
            }
            else if(e is SplitEvent split)
            {
                kind=split.Numerator>split.Denominator?"株式分割":"株式併合";
                // Preserve the separate rounded comparison cost, not the reference engine cost.
                Need(history.Key.Currency=="JPY"&&q*split.Numerator==split.GeneralAfter*split.Denominator,"一般口座の分割・併合比率が一致しません。");
                q=split.GeneralAfter;
            }
            else throw new InvalidDataException("商品別比較の未対応イベントです。");
            Need(receipt>=priorReceipt&&receipt<=history.End,"約定・受渡順が交錯しています。年度比較を確定できません。");
            priorReceipt=receipt;
            Need(q==d.General.Quantity,"一般口座の商品別数量が一致しません。");
            // Reject a transfer if the confirmed carried basis cannot be applied
            // to the rounded comparison balance. Never invent a balancing amount.
            var unit=VbaBasis.ClosingUnit(q,y,rule);
            rows.Add(new(e.Date,receipt,e.Sequence,kind,q,y,unit,sale,gain));
            totals.Add(d.General.Quantity+d.Specific.Quantity);
        }
        var dates=p.Holdings.Select(x=>x.Date).Distinct().Order().ToArray();
        var checks=p.Checks.Where(x=>x.Code==code).OrderBy(x=>x.Date).ToArray();
        Need(dates.Length>=2&&dates[0]==history.Start&&dates[^1]==history.End&&checks.Select(x=>x.Date).SequenceEqual(dates.Skip(1))&&checks.All(x=>x.Matches),"原本残高基準日が不足しています。");
        var years=new List<SpecialGeneralYear>();int index=0;decimal cq=opening.Quantity,cy=opening.YenCost,total=opening.Quantity+specific.Quantity;
        foreach(var cp in checks)
        {
            decimal sale=0,gain=0;
            while(index<rows.Count&&rows[index].Receipt<=cp.Date)
            {
                var row=rows[index];cq=row.Quantity;cy=row.YenCost;total=totals[index];
                sale+=row.SaleCost??0;gain+=row.Gain??0;index++;
            }
            Need(total==cp.Closing,"受渡日基準の原本数量が一致しません。");
            years.Add(new(cp.Date,cq,cy,VbaBasis.ClosingUnit(cq,cy,rule),sale,gain));
        }
        Need(index==rows.Count&&cq==q&&cy==y,"商品別比較の未集計明細があります。");
        return new(rule,q,y,VbaBasis.ClosingUnit(q,y,rule),rows.ToArray(),years.ToArray());
    }
}
