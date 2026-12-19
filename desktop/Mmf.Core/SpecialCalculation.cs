namespace Mmf.Core;

// Explicitly confirmed facts, not inferred from a deposit/withdrawal label.
// This engine is an unrounded accounting reference, not a tax basis determination.
public abstract record SecurityEvent(DateOnly Date,int Sequence,string Evidence);
public sealed record OrdinaryEvent(DateOnly Date,int Sequence,string Evidence,Trade Trade)
    :SecurityEvent(Date,Sequence,Evidence);
public sealed record TransferEvent(DateOnly Date,int Sequence,string Evidence,Account From,Account To,
    decimal Quantity,decimal ForeignCost,decimal YenCost,string OutEvidence,string InEvidence)
    :SecurityEvent(Date,Sequence,Evidence);
public sealed record ExternalTransferEvent(DateOnly Date,int Sequence,string Evidence,Account Account,bool Incoming,
    decimal Quantity,decimal ForeignCost,decimal YenCost,string LegEvidence,string CounterpartyEvidence)
    :SecurityEvent(Date,Sequence,Evidence);
public sealed record SplitEvent(DateOnly Date,int Sequence,string Evidence,decimal Numerator,decimal Denominator,
    decimal GeneralAfter,decimal SpecificAfter):SecurityEvent(Date,Sequence,Evidence);
public sealed record RedemptionEvent(DateOnly Date,int Sequence,string Evidence,Account Account,
    decimal Quantity,decimal ForeignProceeds,decimal YenProceeds):SecurityEvent(Date,Sequence,Evidence);
public record EventBalance(SecurityEvent Event,Opening General,Opening Specific,decimal? SaleCost,decimal? Gain);
public record EventResult(Opening General,Opening Specific,IReadOnlyList<EventBalance> Details);
public static class SpecialCalculation
{
    static void Need(bool condition,string message){if(!condition)throw new InvalidDataException(message);}
    static void Validate(Opening value,string currency)
    {
        _=Calculator.Calculate(value,[]);
        Need(currency!="JPY" || value.ForeignCost==value.YenCost,"日本円の簿価が一致しません。");
    }
    public static EventResult Run(SecurityKey key,Opening general,Opening specific,IEnumerable<SecurityEvent> events)
    {
        Need(!string.IsNullOrWhiteSpace(key.Name) && (key.Currency=="JPY" || MurcAnnual.SupportedCurrencies.Contains(key.Currency)),"銘柄・通貨が不正です。");
        Validate(general,key.Currency);Validate(specific,key.Currency);
        var holdings=new Dictionary<Account,Opening>{{Account.General,general},{Account.Specific,specific}};
        var rows=new List<EventBalance>();var evidence=new HashSet<string>(StringComparer.Ordinal);
        var tradeIds=new HashSet<(string,int)>();
        DateOnly? date=null;int sequence=0;
        foreach(var entry in events)
        {
            Need(entry.Sequence>0 && (!date.HasValue || entry.Date>date.Value || (entry.Date==date.Value && entry.Sequence>sequence)),
                "取引の日付・同日順序が未確定または重複しています。");
            date=entry.Date;sequence=entry.Sequence;
            void Evidence(string source)
            {
                Need(!string.IsNullOrWhiteSpace(source) && source==source.Trim() && evidence.Add(source),"原本証跡が空または重複しています。");
            }
            Evidence(entry.Evidence);
            decimal? saleCost=null,gain=null;
            void Apply(Trade trade)
            {
                Need(trade.Security==key.Name && trade.Currency==key.Currency && trade.Date==entry.Date &&
                    Enum.IsDefined(trade.Account) && trade.Yen is >0 && trade.Rate==null &&
                    !string.IsNullOrWhiteSpace(trade.Source) && trade.Row>0 && tradeIds.Add((trade.Source,trade.Row)),
                    "銘柄・口座・日付・確定円貨額・取引証跡を確認してください。");
                Need(key.Currency!="JPY" || trade.ForeignAmount==trade.Yen,"日本円取引の金額が一致しません。");
                var result=Calculator.Calculate(holdings[trade.Account],[trade]).Single();
                holdings[trade.Account]=new(result.Quantity,result.ForeignCost,result.YenCost);
                saleCost=result.SaleCost;gain=result.Gain;
            }
            switch(entry)
            {
                case OrdinaryEvent ordinary:
                    Apply(ordinary.Trade);
                    break;
                case TransferEvent transfer:
                {
                    Need(Enum.IsDefined(transfer.From) && Enum.IsDefined(transfer.To) && transfer.From!=transfer.To,
                        "移管元と移管先の口座を確認してください。");
                    Evidence(transfer.OutEvidence);Evidence(transfer.InEvidence);
                    var from=holdings[transfer.From];var to=holdings[transfer.To];
                    Need(transfer.Quantity>0 && transfer.Quantity<=from.Quantity && transfer.ForeignCost>0 && transfer.YenCost>0 &&
                        transfer.ForeignCost<=from.ForeignCost && transfer.YenCost<=from.YenCost,"移管数量・確認済み引継簿価が不正です。");
                    var outAfter=new Opening(from.Quantity-transfer.Quantity,from.ForeignCost-transfer.ForeignCost,from.YenCost-transfer.YenCost);
                    var inAfter=new Opening(to.Quantity+transfer.Quantity,to.ForeignCost+transfer.ForeignCost,to.YenCost+transfer.YenCost);
                    Validate(outAfter,key.Currency);Validate(inAfter,key.Currency);
                    Need(outAfter.Quantity+inAfter.Quantity==from.Quantity+to.Quantity &&
                         outAfter.ForeignCost+inAfter.ForeignCost==from.ForeignCost+to.ForeignCost &&
                         outAfter.YenCost+inAfter.YenCost==from.YenCost+to.YenCost,"移管後の数量・簿価が保存されていません。");
                    holdings[transfer.From]=outAfter;holdings[transfer.To]=inAfter;
                    break;
                }
                case ExternalTransferEvent external:
                {
                    Need(Enum.IsDefined(external.Account) && external.Quantity>0 && external.ForeignCost>0 && external.YenCost>0 &&
                        (key.Currency!="JPY" || external.ForeignCost==external.YenCost),"外部入出庫の数量・確認済み簿価が不正です。");
                    Evidence(external.LegEvidence);Evidence(external.CounterpartyEvidence);
                    var before=holdings[external.Account];
                    decimal sign=external.Incoming?1:-1;
                    var after=new Opening(before.Quantity+sign*external.Quantity,before.ForeignCost+sign*external.ForeignCost,before.YenCost+sign*external.YenCost);
                    Validate(after,key.Currency);
                    holdings[external.Account]=after;
                    break;
                }
                case SplitEvent split:
                {
                    Need(split.Numerator>0 && split.Denominator>0 && split.Numerator!=split.Denominator &&
                        decimal.Truncate(split.Numerator)==split.Numerator && decimal.Truncate(split.Denominator)==split.Denominator,
                        "分割・併合比率を確認してください。");
                    foreach(var (account,after) in new[]{(Account.General,split.GeneralAfter),(Account.Specific,split.SpecificAfter)})
                    {
                        var before=holdings[account];
                        Need(after>=0 && before.Quantity*split.Numerator==after*split.Denominator,
                            "分割後の原本数量が一致しません。端数精算は未対応です。");
                        var updated=before with {Quantity=after};
                        Validate(updated,key.Currency);holdings[account]=updated;
                    }
                    break;
                }
                case RedemptionEvent redemption:
                    // Only after explicit confirmation that this is a disposal with actual proceeds.
                    Apply(new Trade(key.Name,key.Currency,redemption.Account,entry.Date,Kind.Sell,
                        redemption.Quantity,redemption.ForeignProceeds,redemption.YenProceeds,null,entry.Evidence,entry.Sequence));
                    break;
                default:throw new InvalidDataException("未対応の特殊取引です。");
            }
            Validate(holdings[Account.General],key.Currency);Validate(holdings[Account.Specific],key.Currency);
            rows.Add(new(entry,holdings[Account.General],holdings[Account.Specific],saleCost,gain));
        }
        return new(holdings[Account.General],holdings[Account.Specific],rows);
    }
}
