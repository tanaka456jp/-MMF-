namespace Mmf.Core;

// Only a reference calculation, with user confirmation of units and actual consideration.
// No inference of tax categories, fees, NISA acquisition costs, or transfer basis.
public record NativeCandidate(string Code,string Name,int Count,string? Issue)
{
    public bool Eligible=>Issue==null;
    public string Status=>Issue??"通常売買・参考計算候補";
}
public record NativeIdentity(string Code,SecurityKey Key);
public record NativeProvenance(NativePreview Source,NativeIdentity[] Identities)
{
    public bool StandaloneNoTrade {get;init;}
    public DateOnly Start=>Source.Holdings.Min(h=>h.Date);
    public DateOnly End=>Source.Holdings.Max(h=>h.Date);
}
public static class NativeCalculation
{
    public static IReadOnlyList<NativeCandidate> Assess(NativePreview p)
    {
        return p.Securities.Select(s=>{
            try { _=ConvertSecurity(p,s);return new NativeCandidate(s.Code,s.Name,s.TradeCount,null); }
            catch(InvalidDataException ex){return new NativeCandidate(s.Code,s.Name,s.TradeCount,ex.Message);}
        }).ToArray();
    }
    public static Preview Prepare(NativePreview p,IEnumerable<string> codes,bool amountsConfirmed)
    {
        if(!amountsConfirmed)throw new InvalidDataException("原本の数量単位・実際の支払/受取金額・手数料の反映状況を確認してください。");
        var requested=codes.ToHashSet(StringComparer.Ordinal);
        if(requested.Count==0 || requested.Any(c=>p.Securities.Count(s=>s.Code==c)!=1))
            throw new InvalidDataException("計算対象銘柄を選択してください。");
        var rows=new List<Trade>();var references=new List<QuantityReference>();
        foreach(var s in p.Securities.Where(s=>requested.Contains(s.Code)))
        {
            var (trades,reference)=ConvertSecurity(p,s);
            rows.AddRange(trades);references.Add(reference);
        }
        var identities=p.Securities.Where(s=>requested.Contains(s.Code)).Select(s=>new NativeIdentity(s.Code,
            references.Single(r=>r.Key.Name==s.Name+" ["+s.Code+"]").Key)).ToArray();
        return new Preview(rows,[]){References=references,IsNativeSubset=true,NativeEvidence=new(p,identities)};
    }
    // A zero-trade currency is never guessed from the name: it comes from the
    // confirmed prior-year identity, with explicit current boundary holdings.
    public static Preview PrepareNext(WorkSnapshot previous,NativePreview next,bool confirmed)
    {
        if(!confirmed||previous.Preview.NativeEvidence is not NativeProvenance prior)
            throw new InvalidDataException("前年の全銘柄原本情報と翌年の数量・金額・手数料を確認してください。");
        return PrepareIdentities(next,prior.Identities);
    }
    // Initial holding only: currency is explicitly confirmed, not inferred from a name.
    public static Preview PrepareHolding(NativePreview p,string code,string currency,bool confirmed)
    {
        return PrepareHoldings(p,[code],currency,confirmed);
    }
    public static Preview PrepareHoldings(NativePreview p,IEnumerable<string> codes,string currency,bool confirmed)
    {
        var requested=codes.ToArray();
        var securities=p.Securities.Where(s=>requested.Contains(s.Code,StringComparer.Ordinal)).ToArray();
        if(!confirmed||requested.Length==0||requested.Distinct(StringComparer.Ordinal).Count()!=requested.Length||securities.Length!=requested.Length||requested.Any(c=>securities.Count(s=>s.Code==c)!=1)||securities.Any(s=>s.TradeCount!=0)||currency!="JPY")
            throw new InvalidDataException("無取引の円建て銘柄・通貨を根拠資料で確認してください。");
        return PrepareIdentities(p,securities.Select(s=>new NativeIdentity(s.Code,new(s.Name+" ["+s.Code+"]",currency))).ToArray(),true);
    }
    static Preview PrepareIdentities(NativePreview p,NativeIdentity[] ids,bool standalone=false)
    {
        if((standalone&&ids.Any(i=>i.Key.Currency!="JPY"))||ids.Length==0||ids.Select(i=>i.Code).Distinct(StringComparer.Ordinal).Count()!=ids.Length||
            ids.Select(i=>i.Key).Distinct().Count()!=ids.Length)
            throw new InvalidDataException("銘柄コードが重複または未確認です。");
        var rows=new List<Trade>();var refs=new List<QuantityReference>();
        foreach(var id in ids)
        {
            var matches=p.Securities.Where(s=>s.Code==id.Code).ToArray();
            if(matches.Length!=1)throw new InvalidDataException("前年銘柄コードが翌年台帳にありません。");
            var s=matches[0];
            if(id.Key.Name!=s.Name+" ["+s.Code+"]")throw new InvalidDataException("銘柄コードの名称変更を確認してください。");
            if(standalone&&s.TradeCount!=0)throw new InvalidDataException("無取引銘柄ではありません。");
            if(s.TradeCount==0)
            {
                var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
                if(!p.CheckComplete||p.CheckIssues.Count!=0||p.Checks.Any(c=>!c.Matches)||dates.Length<2||
                    (!standalone&&(dates[0].Year>=9999||dates[0]!=new DateOnly(dates[0].Year,12,31)||dates[^1]!=new DateOnly(dates[0].Year+1,12,31)))||
                    p.Rows.Any(t=>t.Code==s.Code)||s.Opening is null or <0||s.Closing!=s.Opening||
                    (id.Key.Currency!="JPY"&&(!MurcAnnual.SupportedCurrencies.Contains(id.Key.Currency)||!s.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase))))
                    throw new InvalidDataException("無取引銘柄の年末・期首残高または通貨が未確認です。");
                foreach(var day in dates)
                {
                    var holdings=p.Holdings.Where(h=>h.Code==s.Code&&h.Date==day).ToArray();
                    if(holdings.Length!=1||holdings[0].Quantity!=s.Opening)
                        throw new InvalidDataException("無取引銘柄の各基準日残高を明示してください。");
                }
                foreach(var day in dates.Skip(1))
                {
                    var checks=p.Checks.Where(c=>c.Code==s.Code&&c.Date==day).ToArray();
                    if(checks.Length!=1||checks[0].Prior!=s.Opening||checks[0].Closing!=s.Closing||checks[0].Delta!=0)
                        throw new InvalidDataException("無取引銘柄の増減ゼロ照合が不足しています。");
                }
                refs.Add(new(id.Key,dates[^1],s.Opening.Value){NoTradeYear=standalone?null:dates[^1].Year,ExplicitOpeningQuantity=true});
            }
            else
            {
                var (converted,reference)=ConvertSecurity(p,s);
                if(reference.Key!=id.Key)throw new InvalidDataException("前年銘柄の通貨変更を確認してください。");
                rows.AddRange(converted);refs.Add(reference);
            }
        }
        return new Preview(rows,[]){References=refs,IsNativeSubset=true,NativeEvidence=new(p,ids.ToArray()){StandaloneNoTrade=standalone}};
    }
    public static void Verify(Preview preview)
    {
        if(preview.NativeEvidence is not NativeProvenance evidence)return;
        var rebuilt=PrepareIdentities(evidence.Source,evidence.Identities,evidence.StandaloneNoTrade);
        if(!preview.IsNativeSubset||preview.Bond!=null||
            !rebuilt.Trades.SequenceEqual(preview.Trades)||!rebuilt.References.SequenceEqual(preview.References))
            throw new InvalidDataException("全銘柄原本からの変換結果が一致しません。");
    }
    static (Trade[] Trades,QuantityReference Reference) ConvertSecurity(NativePreview p,NativeSecurity s)
    {
        try {
            if(!p.CheckComplete || p.CheckIssues.Count>0 || p.Checks.Any(x=>!x.Matches))
                throw new InvalidDataException("原本数量照合が未完了");
        } catch(OverflowException e) { throw new InvalidDataException("原本照合の数量が範囲外です。",e); }
        var rows=p.Rows.Where(t=>t.Code==s.Code).ToArray();
        if(rows.Length==0 || rows.Length!=s.TradeCount)
            throw new InvalidDataException("取引なし・件数不一致");
        if(s.Opening is null or <0 || s.Closing is null or <0)
            throw new InvalidDataException("期首・期末数量が不明");
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        if(dates.Length<2)throw new InvalidDataException("原本の残高期間が不明");
        // Reader row numbers belong to a single integrated worksheet. A second security
        // may not claim a selected physical row, even using a different PDF/page label.
        var selectedRowNumbers=rows.Select(t=>t.Row).ToHashSet();
        var holdings=p.Holdings.Where(h=>h.Code==s.Code).ToArray();
        if(string.IsNullOrWhiteSpace(s.Code)||string.IsNullOrWhiteSpace(s.Name)||
            rows.Any(t=>t.Row<=0||string.IsNullOrWhiteSpace(t.Source)||string.IsNullOrWhiteSpace(t.Page))||
            selectedRowNumbers.Count!=rows.Length||p.Rows.Any(t=>t.Code!=s.Code&&selectedRowNumbers.Contains(t.Row))||
            holdings.Any(h=>string.IsNullOrWhiteSpace(h.Source)||string.IsNullOrWhiteSpace(h.Page))||
            !WorkStore.InventoryChain(p.Securities.Where(x=>x.Code==s.Code).ToArray(),rows,holdings,
                p.Checks.Where(c=>c.Code==s.Code).ToArray(),dates))
            throw new InvalidDataException("対象銘柄の原本行、基準日別残高、受渡増減または照合票が一致しません。");
        var currencies=rows.Select(t=>t.Currency).Distinct().ToArray();
        if(currencies.Length!=1)throw new InvalidDataException("同一銘柄の通貨が複数");
        var currency=currencies[0];
        if(currency!="JPY" && (!MurcAnnual.SupportedCurrencies.Contains(currency) ||
            !s.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase) ||
            rows.Any(t=>!t.Name.Contains("MMF",StringComparison.OrdinalIgnoreCase))))
            throw new InvalidDataException("外貨MMF以外の外貨商品は未対応");
        var key=new SecurityKey(s.Name+" ["+s.Code+"]",currency);
        var trades=new List<Trade>();
        foreach(var t in rows)
        {
            InvalidDataException Error(string issue)=>new($"{t.Row}行：{issue}");
            if(t.TradeDate is not DateOnly day || t.SettlementDate is not DateOnly settlement ||
                day<=dates[0] || day>dates[^1] || settlement<day || settlement>dates[^1])
                throw Error("日付・原本期間を確認");
            var account=t.Account switch {"一般口座"=>Account.General,"特定口座"=>Account.Specific,_=>throw Error("NISA等の未対応口座")};
            var kind=t.Kind switch
            {
                "買" or "買付" or "自動買付" or "定期買付"=>Kind.Buy,
                "再投資" or "累投"=>Kind.Reinvest,
                "売" or "売付" or "売却" or "自動解約"=>Kind.Sell,
                _=>throw Error("特殊取引："+t.Kind)
            };
            var note=t.Note.Replace("利金・分配金等からの振替","",StringComparison.Ordinal);
            if(new[]{"移管","振替","分割","併合","交換","現物","出庫","入庫","訂正","取消","資本払戻","元本払戻"}.Any(note.Contains))
                throw Error("特殊取引の備考");
            var buy=t.Buy??0;var sell=t.Sell??0;
            if(kind==Kind.Sell?(sell<=0||buy!=0):(buy<=0||sell!=0))throw Error("数量不一致");
            decimal? amount=currency=="JPY"?t.YenAmount:t.ForeignAmount;
            if(amount is null or <=0 || t.YenAmount is <=0 ||
                (currency=="JPY" && t.ForeignAmount!=null && t.ForeignAmount!=amount))
                throw Error("約定金額不明・不一致");
            trades.Add(new(key.Name,currency,account,day,kind,kind==Kind.Sell?sell:buy,amount.Value,t.YenAmount,null,
                NativeLedger.Integrated+" / "+t.Source+" / p."+t.Page,t.Row){Receipt=t.SettlementDate});
        }
        if(trades.Select(t=>(t.Source,t.Row)).Distinct().Count()!=trades.Count)
            throw new InvalidDataException("取引位置の重複");
        var delta=trades.Sum(t=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity);
        if(s.Opening.Value+delta!=s.Closing.Value)throw new InvalidDataException("原本期首・期末と数量増減が不一致");
        // All trade and settlement dates lie strictly after the first checkpoint and at/before the last.
        // For an interim trade-date scope, the reference is a trade-date projection, not a settlement holding.
        return (trades.ToArray(),new(key,dates[^1],s.Opening.Value){ExplicitOpeningQuantity=p.Holdings.Any(h=>h.Code==s.Code&&h.Date==dates[0]&&h.Quantity==s.Opening)});
    }
}
