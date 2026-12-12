namespace Mmf.Core;

// Suggestions only: even a unique pair is not evidence of tax-free transfer.
public record TransferPair(NativeTrade Out,NativeTrade In)
{
    public string Code=>Out.Code;
    public DateOnly? Settlement=>Out.SettlementDate;
    public decimal Quantity=>Out.Sell!.Value;
    public string From=>Out.Account;
    public string To=>In.Account;
    public int OutRow=>Out.Row;
    public int InRow=>In.Row;
    public string Status=>"要原本・簿価確認";
}
public record TransferReviewRow(NativeTrade Trade,string Status)
{
    public string Code=>Trade.Code;
    public int Row=>Trade.Row;
    public string Kind=>Trade.Kind;
    public string Account=>Trade.Account;
    public DateOnly? Settlement=>Trade.SettlementDate;
    public decimal? Quantity=>Trade.Kind=="お預り"?Trade.Buy:Trade.Sell;
    public string Source=>Trade.Source;
    public string Page=>Trade.Page;
}
public record TransferReview(IReadOnlyList<TransferPair> Pairs,IReadOnlyList<TransferReviewRow> Legs);
public static class TransferReviewService
{
    static Account? ParseAccount(string a)=>a switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>null};
    static bool IsLeg(NativeTrade t)=>t.Kind is "お預り" or "お引出し";
    static decimal? Quantity(NativeTrade t)=>t.Kind=="お預り"?t.Buy:t.Sell;
    static bool Valid(NativeTrade t)=>IsLeg(t) && !string.IsNullOrWhiteSpace(t.Code) && t.Row>0 &&
        ParseAccount(t.Account)!=null && t.SettlementDate.HasValue &&
        (t.Currency=="JPY" || MurcAnnual.SupportedCurrencies.Contains(t.Currency)) &&
        Quantity(t)>0 && (t.Kind=="お預り"?(t.Sell??0)==0:(t.Buy??0)==0) &&
        t.ForeignAmount==null && t.YenAmount==null &&
        !string.IsNullOrWhiteSpace(t.Source) && !string.IsNullOrWhiteSpace(t.Page);
    public static TransferReview Assess(NativePreview p)
    {
        var legs=p.Rows.Where(IsLeg).ToArray();
        var duplicateRows=p.Rows.GroupBy(t=>t.Row).Where(g=>g.Count()>1).Select(g=>g.Key).ToHashSet();
        var valid=legs.Where(t=>Valid(t)&&!duplicateRows.Contains(t.Row)).ToArray();
        var groups=valid.GroupBy(t=>(t.Code,t.Currency,t.SettlementDate,Quantity(t))).ToArray();
        var pairs=new List<TransferPair>();
        var statuses=new Dictionary<int,string>();
        foreach(var group in groups)
        {
            var outRows=group.Where(t=>t.Kind=="お引出し").ToArray();
            var inRows=group.Where(t=>t.Kind=="お預り").ToArray();
            if(outRows.Length==1 && inRows.Length==1 && outRows[0].Account!=inRows[0].Account)
            {
                pairs.Add(new(outRows[0],inRows[0]));
                statuses[outRows[0].Row]="候補あり・未確定";
                statuses[inRows[0].Row]="候補あり・未確定";
            }
            else foreach(var t in group)
                statuses[t.Row]=outRows.Length>1 || inRows.Length>1?"複数候補・要確認":"反対口座の対応明細なし";
        }
        return new(pairs,legs.Select(t=>new TransferReviewRow(t,duplicateRows.Contains(t.Row)?"行識別重複":!Valid(t)?"数量・口座・日付・金額・出典を確認":statuses.GetValueOrDefault(t.Row,"未照合"))).ToArray());
    }
    public static ExternalTransferEvent ConfirmExternal(NativePreview p,int row,DateOnly confirmedDate,int sequence,
        decimal foreignCost,decimal yenCost,string basisEvidence,string counterpartyEvidence,bool confirmed)
    {
        if(!confirmed || !p.CheckComplete || p.CheckIssues.Count!=0 || p.Checks.Any(x=>!x.Matches))
            throw new InvalidDataException("原本残高・同一所有者の外部移管根拠を確認してください。");
        var all=p.Rows.Where(t=>t.Row==row).ToArray();
        if(all.Length!=1 || !Valid(all[0]))throw new InvalidDataException("入出庫明細が一意でないか未対応です。");
        var t=all[0];
        var status=Assess(p).Legs.Single(x=>x.Row==row).Status;
        if(status!="反対口座の対応明細なし")throw new InvalidDataException("内部移管候補・複数候補を先に確認してください。");
        if(confirmedDate!=t.SettlementDate || (t.TradeDate!=null && t.TradeDate!=confirmedDate) ||
            sequence<=0 || foreignCost<=0 || yenCost<=0 || (t.Currency=="JPY"&&foreignCost!=yenCost) ||
            string.IsNullOrWhiteSpace(basisEvidence) || string.IsNullOrWhiteSpace(counterpartyEvidence) ||
            basisEvidence!=basisEvidence.Trim() || counterpartyEvidence!=counterpartyEvidence.Trim())
            throw new InvalidDataException("移管日・順序・引継簿価・相手側資料を確認してください。");
        string leg=$"{NativeLedger.Integrated} / {t.Source} / p.{t.Page} / row {t.Row}";
        if(new[]{leg,basisEvidence,counterpartyEvidence}.Distinct(StringComparer.Ordinal).Count()!=3)
            throw new InvalidDataException("入出庫・取得費・相手側の証跡を区別してください。");
        return new(confirmedDate,sequence,basisEvidence,ParseAccount(t.Account)!.Value,t.Kind=="お預り",Quantity(t)!.Value,foreignCost,yenCost,leg,counterpartyEvidence);
    }
    // Only explicitly confirmed internal pairs; no inferred tax basis or event date.
    public static TransferEvent Confirm(NativePreview p,int outRow,int inRow,DateOnly confirmedDate,int sequence,
        decimal foreignCost,decimal yenCost,string basisEvidence,bool confirmed)
    {
        if(!confirmed || !p.CheckComplete || p.CheckIssues.Count!=0 || p.Checks.Any(x=>!x.Matches))
            throw new InvalidDataException("原本残高・移管根拠を確認してください。");
        var pair=Assess(p).Pairs.SingleOrDefault(x=>x.OutRow==outRow && x.InRow==inRow)
            ??throw new InvalidDataException("一意の移管候補ではありません。");
        if(confirmedDate!=pair.Settlement || sequence<=0 || foreignCost<=0 || yenCost<=0 ||
            (pair.Out.Currency=="JPY"&&foreignCost!=yenCost) || string.IsNullOrWhiteSpace(basisEvidence) || basisEvidence!=basisEvidence.Trim())
            throw new InvalidDataException("移管日・順序・取得費・根拠資料を確認してください。");
        string Evidence(NativeTrade t)=>$"{NativeLedger.Integrated} / {t.Source} / p.{t.Page} / row {t.Row}";
        return new(confirmedDate,sequence,basisEvidence,ParseAccount(pair.Out.Account)!.Value,ParseAccount(pair.In.Account)!.Value,
            pair.Quantity,foreignCost,yenCost,Evidence(pair.Out),Evidence(pair.In));
    }
}
