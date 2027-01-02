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
public record TransferGroup(NativeTrade[] Out,NativeTrade[] In)
{
    public string Code=>Out[0].Code;
    public string Currency=>Out[0].Currency;
    public DateOnly? Settlement=>Out[0].SettlementDate;
    public decimal Quantity=>Out.Sum(x=>x.Sell!.Value);
    public string From=>Out[0].Account;
    public string To=>In[0].Account;
    public string OutRows=>string.Join(", ",Out.Select(x=>x.Row));
    public string InRows=>string.Join(", ",In.Select(x=>x.Row));
    public string Status=>"数量一致候補・未確定";
}
public record TransferReview(IReadOnlyList<TransferPair> Pairs,IReadOnlyList<TransferReviewRow> Legs)
{
    public IReadOnlyList<TransferGroup> Groups {get;init;}=[];
    public bool GroupSearchLimited {get;init;}
}
public static class TransferReviewService
{
    static Account? ParseAccount(string a)=>a switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>null};
    static bool IsLeg(NativeTrade t)=>t.Kind is "お預り" or "お引出し";
    static decimal? Quantity(NativeTrade t)=>t.Kind=="お預り"?t.Buy:t.Sell;
    // Corporate actions are quantity changes, not evidence of a custody transfer.
    static bool CorporateAction(NativeTrade t)=>new[]{"分割","併合"}.Any(word=>t.Note.Contains(word,StringComparison.Ordinal)||t.OriginalAmount.Contains(word,StringComparison.Ordinal));
    static bool Valid(NativeTrade t)=>IsLeg(t) && !CorporateAction(t) && !string.IsNullOrWhiteSpace(t.Code) && t.Row>0 &&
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
        // Keep the legacy exact-pair semantics, but independently enumerate
        // alternatives for review. Never convert grouped suggestions into events.
        const int maxSide=12,maxCandidates=256,maxOperations=100000;
        var suggestions=new List<TransferGroup>();bool limited=false;
        int operations=0;
        foreach(var bucket in valid.GroupBy(t=>(t.Code,t.Currency,t.SettlementDate)).OrderBy(g=>g.Key.Code,StringComparer.Ordinal).ThenBy(g=>g.Key.Currency,StringComparer.Ordinal).ThenBy(g=>g.Key.SettlementDate))
        {
            foreach(var from in new[]{"一般口座","特定口座"})
            {
                var outs=bucket.Where(t=>t.Kind=="お引出し"&&t.Account==from).OrderBy(t=>t.Row).ToArray();
                var ins=bucket.Where(t=>t.Kind=="お預り"&&t.Account!=from).OrderBy(t=>t.Row).ToArray();
                if(outs.Length==0||ins.Length==0)continue;
                if(outs.Length>maxSide||ins.Length>maxSide){limited=true;continue;}
                if(limited&&operations>=maxOperations)break;
                // Enumerate only 1:N / N:1. A one-to-one alternative is included
                // when the original strict matcher did not identify that pair.
                void Match(NativeTrade one,NativeTrade[] many,bool outSingle)
                {
                    if(operations>=maxOperations||suggestions.Count>=maxCandidates){limited=true;return;}
                    var target=Quantity(one)!.Value;
                    for(int mask=1;mask<(1<<many.Length);mask++)
                    {
                        if(++operations>maxOperations||suggestions.Count>=maxCandidates){limited=true;return;}
                        var selected=many.Where((_,i)=>(mask&(1<<i))!=0).ToArray();
                        // Avoid decimal overflow by subtracting each positive quantity from target.
                        decimal remaining=target;
                        foreach(var t in selected){var q=Quantity(t)!.Value;if(q>remaining){remaining=-1;break;}remaining-=q;}
                        if(remaining!=0)continue;
                        if(selected.Length==1)
                        {
                            if(!outSingle||pairs.Any(p=>p.OutRow==one.Row&&p.InRow==selected[0].Row))continue;
                        }
                        suggestions.Add(outSingle?new TransferGroup([one],selected):new TransferGroup(selected,[one]));
                    }
                }
                foreach(var o in outs)Match(o,ins,true);
                foreach(var i in ins)Match(i,outs,false);
            }
        }
        var alternativeRows=suggestions.SelectMany(g=>g.Out.Concat(g.In)).Select(t=>t.Row).ToHashSet();
        // Competing grouped alternatives also block strict pair / external
        // confirmation. Only an isolated exact pair retains its old status.
        var safePairs=pairs.Where(x=>!alternativeRows.Contains(x.OutRow)&&!alternativeRows.Contains(x.InRow)&&!limited).ToArray();
        foreach(var pair in pairs.Except(safePairs))
        {
            alternativeRows.Add(pair.OutRow);alternativeRows.Add(pair.InRow);
            if(!suggestions.Any(g=>g.OutRows==pair.OutRow.ToString()&&g.InRows==pair.InRow.ToString())&&suggestions.Count<maxCandidates)
                suggestions.Add(new([pair.Out],[pair.In]));
        }
        foreach(var row in alternativeRows)statuses[row]="複数明細・要確認";
        // An unmatched row is not safely external when an opposite-account,
        // opposite-direction leg exists on the same day, even if no 1:N match
        // was found. This also protects unresolved N:M and malformed legs.
        // Already isolated pairs and their distinct status remain unchanged.
        var opposite=legs.Where(t=>ParseAccount(t.Account)!=null&&t.SettlementDate.HasValue)
            .Select(t=>(t.Code,t.Currency,t.SettlementDate,t.Account,t.Kind)).ToHashSet();
        foreach(var t in valid.Where(t=>statuses.GetValueOrDefault(t.Row)=="反対口座の対応明細なし"))
        {
            var account=t.Account=="一般口座"?"特定口座":"一般口座";
            var kind=t.Kind=="お預り"?"お引出し":"お預り";
            if(opposite.Contains((t.Code,t.Currency,t.SettlementDate,account,kind)))
                statuses[t.Row]="反対口座明細あり・要確認";
        }
        // An unresolved opposite-direction leg may be recorded on a different
        // day. Do not classify it as external merely because dates disagree.
        // Isolated exact pairs retain their existing candidate status; they
        // must still be explicitly confirmed and consumed in mixed history.
        var pairedRows=safePairs.SelectMany(x=>new[]{x.OutRow,x.InRow}).ToHashSet();
        var unresolvedOpposite=legs.Where(t=>ParseAccount(t.Account)!=null&&!pairedRows.Contains(t.Row))
            .Select(t=>(t.Code,t.Currency,t.Account,t.Kind)).ToHashSet();
        var allOpposite=legs.Where(t=>ParseAccount(t.Account)!=null)
            .Select(t=>(t.Code,t.Currency,t.Account,t.Kind)).ToHashSet();
        foreach(var t in valid)
        {
            var account=t.Account=="一般口座"?"特定口座":"一般口座";
            var kind=t.Kind=="お預り"?"お引出し":"お預り";
            var key=(t.Code,t.Currency,account,kind);
            var status=statuses.GetValueOrDefault(t.Row);
            if(status=="反対口座の対応明細なし"&&unresolvedOpposite.Contains(key))
                statuses[t.Row]="反対口座明細あり・要確認";
            else if(status=="複数候補・要確認"&&!allOpposite.Contains(key))
                statuses[t.Row]="外部候補・複数明細要確認";
        }
        if(limited)foreach(var t in valid)statuses[t.Row]="候補探索上限・要確認";
        return new(safePairs,legs.Select(t=>new TransferReviewRow(t,duplicateRows.Contains(t.Row)?"行識別重複":CorporateAction(t)?"分割・併合の数量異動・移管対象外":!Valid(t)?"数量・口座・日付・金額・出典を確認":statuses.GetValueOrDefault(t.Row,"未照合"))).ToArray())
            {Groups=suggestions.ToArray(),GroupSearchLimited=limited};
    }
    public static bool ExternalEligible(TransferReviewRow row)=>row.Status is "反対口座の対応明細なし" or "外部候補・複数明細要確認";
    public static ExternalTransferEvent ConfirmExternal(NativePreview p,int row,DateOnly confirmedDate,int sequence,
        decimal foreignCost,decimal yenCost,string basisEvidence,string counterpartyEvidence,bool confirmed)
    {
        if(!confirmed || !p.CheckComplete || p.CheckIssues.Count!=0 || p.Checks.Any(x=>!x.Matches))
            throw new InvalidDataException("原本残高・同一所有者の外部移管根拠を確認してください。");
        var all=p.Rows.Where(t=>t.Row==row).ToArray();
        if(all.Length!=1 || !Valid(all[0]))throw new InvalidDataException("入出庫明細が一意でないか未対応です。");
        var t=all[0];
        var reviewed=Assess(p).Legs.Single(x=>x.Row==row);
        if(!ExternalEligible(reviewed))throw new InvalidDataException("内部移管候補・複数候補を先に確認してください。");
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
    // Explicit manual grouping. A suggestion is not a prerequisite:
    // original row identity, same date, accounts and exact totals are mandatory.
    public static TransferEvent ConfirmGroup(NativePreview p,IEnumerable<int> outRows,IEnumerable<int> inRows,
        DateOnly date,decimal foreignCost,decimal yenCost,string evidence,bool confirmed)
    {
        if(!confirmed||!p.CheckComplete||p.CheckIssues.Count!=0||p.Checks.Any(x=>!x.Matches))
            throw new InvalidDataException("原本残高・同一所有者・取得費引継ぎの根拠を確認してください。");
        var outs=outRows.ToArray();var ins=inRows.ToArray();var ids=outs.Concat(ins).ToArray();
        if(outs.Length==0||ins.Length==0||ids.Any(x=>x<=0)||ids.Distinct().Count()!=ids.Length)
            throw new InvalidDataException("出庫行・入庫行を重複なく選択してください。");
        var byRow=p.Rows.Where(t=>ids.Contains(t.Row)).GroupBy(t=>t.Row).ToDictionary(g=>g.Key,g=>g.ToArray());
        if(ids.Any(id=>!byRow.TryGetValue(id,out var rows)||rows.Length!=1||!Valid(rows[0])))
            throw new InvalidDataException("選択した原本行が一意でないか、移管明細として未対応です。");
        var o=outs.Select(id=>byRow[id][0]).OrderBy(t=>t.Row).ToArray();
        var i=ins.Select(id=>byRow[id][0]).OrderBy(t=>t.Row).ToArray();
        var first=o[0];var last=i[0];
        if(o.Any(t=>t.Kind!="お引出し"||t.Account!=first.Account)||i.Any(t=>t.Kind!="お預り"||t.Account!=last.Account)||
            first.Account==last.Account||o.Concat(i).Any(t=>t.Code!=first.Code||t.Currency!=first.Currency||t.SettlementDate!=date||
                (t.TradeDate!=null&&t.TradeDate!=date)))
            throw new InvalidDataException("同一銘柄・通貨・移管日・反対口座の明細を選択してください。");
        var quantity=o.Sum(t=>t.Sell!.Value);
        if(quantity!=i.Sum(t=>t.Buy!.Value)||foreignCost<=0||yenCost<=0||
            (first.Currency=="JPY"&&foreignCost!=yenCost)||string.IsNullOrWhiteSpace(evidence)||evidence!=evidence.Trim()||evidence.Length>500)
            throw new InvalidDataException("出入庫合計数量・確認済み取得費・根拠資料を確認してください。");
        string Sources(NativeTrade[] rows)=>string.Join("\n",rows.Select(t=>$"{NativeLedger.Integrated} / {t.Source} / p.{t.Page} / row {t.Row}"));
        return new(date,ids.Min(),evidence,ParseAccount(first.Account)!.Value,ParseAccount(last.Account)!.Value,
            quantity,foreignCost,yenCost,Sources(o),Sources(i));
    }
    // Only explicitly confirmed internal pairs; no inferred tax basis or event date.
    public static TransferEvent Confirm(NativePreview p,int outRow,int inRow,DateOnly confirmedDate,int sequence,
        decimal foreignCost,decimal yenCost,string basisEvidence,bool confirmed)
    {
        if(!confirmed || !p.CheckComplete || p.CheckIssues.Count!=0 || p.Checks.Any(x=>!x.Matches))
            throw new InvalidDataException("原本残高・移管根拠を確認してください。");
        var pair=Assess(p).Pairs.SingleOrDefault(x=>x.OutRow==outRow && x.InRow==inRow)
            ??throw new InvalidDataException("一意の移管候補ではありません。");
        if(confirmedDate!=pair.Settlement || (pair.Out.TradeDate.HasValue&&pair.Out.TradeDate!=confirmedDate) ||
            (pair.In.TradeDate.HasValue&&pair.In.TradeDate!=confirmedDate) || sequence<=0 || foreignCost<=0 || yenCost<=0 ||
            (pair.Out.Currency=="JPY"&&foreignCost!=yenCost) || string.IsNullOrWhiteSpace(basisEvidence) || basisEvidence!=basisEvidence.Trim())
            throw new InvalidDataException("移管日・順序・取得費・根拠資料を確認してください。");
        string Evidence(NativeTrade t)=>$"{NativeLedger.Integrated} / {t.Source} / p.{t.Page} / row {t.Row}";
        return new(confirmedDate,sequence,basisEvidence,ParseAccount(pair.Out.Account)!.Value,ParseAccount(pair.In.Account)!.Value,
            pair.Quantity,foreignCost,yenCost,Evidence(pair.Out),Evidence(pair.In));
    }
}
