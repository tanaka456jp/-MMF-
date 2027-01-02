namespace Mmf.Core;

public record CustomerUnitChoice(SpecialHistoryRef Reference,SecurityKey Key,string Code,string Label,DateOnly? AsOf,bool Ready);
public record CustomerUnitRow(CustomerUnitChoice Choice,decimal Quantity,decimal? YenCost,int? Quote,int? Decimals,decimal? Unit,string Status)
{
    public string Security=>Choice.Key.Name;
    public string Currency=>Choice.Key.Currency;
    public DateOnly? AsOf=>Choice.AsOf;
}
public record CustomerUnitInventoryRow(string Code,string Security,decimal? TotalQuantity,string Status);
public sealed partial class WorkStore
{
    // All-account holdings are only a coverage reference; they never supply general-account cost.
    public CustomerUnitInventoryRow[] CustomerGeneralUnitInventory(string customer,DateOnly asOf,IEnumerable<CustomerUnitRow> verified)
    {
        customer=WorkSnapshot.Customer(customer);
        // Special histories preserve the full native source too. A customer
        // with only transfer histories must not lose the other original holdings.
        var sources=History().Where(x=>x.CustomerCode==customer)
            .Select(x=>x.Special
                ?(x.Internal?LoadInternal(x.Id,customer).Preview:LoadExternal(x.Id,customer).Preview)
                :Load(x.Id,customer).Preview.NativeEvidence?.Source).OfType<NativePreview>();
        return AuditCustomerUnitInventory(sources,asOf,verified);
    }
    // Independently bind a displayed all-account quantity to the actual
    // per-code source holdings, trades and reconciliation rows. CheckComplete
    // is a reported source flag, not a substitute for the quantity chain.
    internal static bool InventoryChain(NativeSecurity[] securities,NativeTrade[] trades,NativeHolding[] holdings,NativeCheck[] checks,DateOnly[] dates)
    {
        try
        {
            if(securities.Length!=1||dates.Length is <2 or >400||
                securities[0].TradeCount!=trades.Length||
                holdings.Select(x=>x.Date).Distinct().Count()!=holdings.Length||
                holdings.Any(x=>x.Quantity<0)||
                checks.Select(x=>x.Date).Distinct().Count()!=checks.Length||
                checks.Any(x=>!x.Matches||!dates.Skip(1).Contains(x.Date)))
                return false;
            var source=securities[0];
            var quantities=holdings.ToDictionary(x=>x.Date,x=>x.Quantity);
            var byDate=checks.ToDictionary(x=>x.Date);
            var deltas=new Dictionary<DateOnly,decimal>();
            foreach(var t in trades)
            {
                if(t.SettlementDate is not DateOnly day||day<=dates[0]||day>dates[^1]||
                    t.Buy is <0||t.Sell is <0||(t.Buy==null&&t.Sell==null))return false;
                int i=Array.BinarySearch(dates,day);
                if(i<0)i=~i;
                var key=dates[i];
                deltas[key]=deltas.GetValueOrDefault(key)+(t.Buy??0)-(t.Sell??0);
            }
            decimal prior=quantities.GetValueOrDefault(dates[0]);
            if(source.Opening!=prior)return false;
            foreach(var day in dates.Skip(1))
            {
                var closing=quantities.GetValueOrDefault(day);
                var delta=deltas.GetValueOrDefault(day);
                if(prior+delta!=closing)return false;
                if(byDate.TryGetValue(day,out var c))
                {
                    if(c.Prior!=prior||c.Delta!=delta||c.Closing!=closing)return false;
                }
                else if(prior!=0||closing!=0||deltas.ContainsKey(day))return false;
                prior=closing;
            }
            return source.Closing==prior;
        }
        catch(OverflowException){return false;}
    }
    static IEnumerable<(NativeHolding Holding,bool Checked,string? IdentityName,string? ObservedCurrency,bool AmbiguousCurrency)> InventoryObservations(NativePreview p,DateOnly asOf)
    {
        bool valid;
        try{valid=p.CheckComplete&&p.CheckIssues.Count==0&&p.Checks.Count!=0&&p.Checks.All(c=>c.Matches);}
        catch(OverflowException){valid=false;}
        var dates=p.Holdings.Select(h=>h.Date).Distinct().Order().ToArray();
        var securities=p.Securities.ToLookup(s=>s.Code,StringComparer.Ordinal);
        var trades=p.Rows.ToLookup(t=>t.Code,StringComparer.Ordinal);
        var holdings=p.Holdings.ToLookup(h=>h.Code,StringComparer.Ordinal);
        var checks=p.Checks.ToLookup(c=>c.Code,StringComparer.Ordinal);
        foreach(var group in p.Holdings.Where(h=>h.Date==asOf).GroupBy(h=>h.Code,StringComparer.Ordinal))
        {
            var code=group.Key;
            var indexed=securities[code].ToArray();
            var raw=trades[code].ToArray();
            bool ok=valid&&InventoryChain(indexed,raw,
                holdings[code].ToArray(),checks[code].ToArray(),dates);
            // NativeCalculation and Internal/ExternalHistory use index final
            // name plus [code] for SecurityKey. A historical holding name is
            // raw display text, not that compound calculation identity.
            string? identity=indexed.Length==1?indexed[0].Name+" ["+code+"]":null;
            // Only contemporaneous settled rows can contradict the selected history's
            // currency. A rowless holding supplies no currency and remains range-only.
            var observed=raw.Where(t=>t.SettlementDate is DateOnly day&&day<=asOf)
                .Select(t=>t.Currency).Distinct(StringComparer.Ordinal).Take(2).ToArray();
            bool ambiguous=observed.Length>1||(observed.Length==1&&observed[0]!="JPY"&&
                !MurcAnnual.SupportedCurrencies.Contains(observed[0]));
            foreach(var holding in group)yield return (holding,ok,identity,observed.FirstOrDefault(),ambiguous);
        }
    }
    public static CustomerUnitInventoryRow[] AuditCustomerUnitInventory(IEnumerable<NativePreview> sources,DateOnly asOf,IEnumerable<CustomerUnitRow> verified)
    {
        var readyRows=verified.Where(x=>x.AsOf==asOf&&x.Choice.Ready).ToArray();
        var selected=readyRows.Where(x=>!string.IsNullOrEmpty(x.Choice.Code)).ToArray();
        var holdings=sources.SelectMany(p=>InventoryObservations(p,asOf)).ToArray();
        var inventory=holdings.GroupBy(x=>x.Holding.Code,StringComparer.Ordinal)
            .Where(g=>g.Any(x=>x.Holding.Quantity!=0)||selected.Any(x=>x.Choice.Code==g.Key&&x.Quantity!=0))
            .OrderBy(g=>g.Key,StringComparer.Ordinal).Select(g=>{
                var quantities=g.Select(x=>x.Holding.Quantity).Distinct().ToArray();
                var names=g.Select(x=>x.Holding.Name).Distinct(StringComparer.Ordinal).ToArray();
                var identities=g.Select(x=>x.IdentityName).Distinct(StringComparer.Ordinal).ToArray();
                var rows=selected.Where(x=>x.Choice.Code==g.Key).ToArray();
                decimal? total=quantities.Length==1?quantities[0]:null;
                string status;
                if(total==null||names.Length!=1||identities.Length!=1||identities[0]==null||total<0||g.Any(x=>!x.Checked))status="原本残高・照合要確認";
                else if(rows.Length==0)status="未照合（未計算・未選択を含む）";
                else if(rows.Length!=1||rows[0].Quantity<0||rows[0].Quantity>total)status="選択履歴・数量要確認";
                else if(!string.Equals(rows[0].Security,identities[0],StringComparison.Ordinal))status="選択履歴・銘柄名要確認";
                else if(g.Any(x=>x.AmbiguousCurrency||(x.ObservedCurrency!=null&&
                    !string.Equals(x.ObservedCurrency,rows[0].Currency,StringComparison.Ordinal))))status="選択履歴・取引通貨要確認";
                else status=rows[0].Quantity==0?"一般口座数量ゼロ・選択済":"選択済・全口座数量範囲内";
                return new CustomerUnitInventoryRow(g.Key,names[0],total,status);
            }).ToList();
        // Positive selected holdings must not disappear when the dated source is absent.
        // A code-less history cannot be linked safely by security name alone.
        foreach(var row in readyRows.Where(x=>x.Quantity!=0))
        {
            if(string.IsNullOrEmpty(row.Choice.Code)||!holdings.Any(x=>x.Holding.Code==row.Choice.Code))
                inventory.Add(new(row.Choice.Code,row.Security,null,"同一基準日の原本残高なし・別途確認"));
        }
        return inventory.ToArray();
    }
    static bool NativeUnitCheckpoint(WorkSnapshot snapshot,AccountSummary general,NativeIdentity identity,DateOnly end)
    {
        var p=snapshot.Preview.NativeEvidence!.Source;
        var s=p.Securities.Single(x=>x.Code==identity.Code);
        var specific=snapshot.Result.Accounts.Single(x=>x.Key==new AccountKey(identity.Key,Account.Specific));
        var dates=p.Holdings.Select(x=>x.Date).Distinct().Order().ToArray();
        if(dates.Length<2||dates[^1]!=end||!p.CheckComplete||p.CheckIssues.Count!=0||p.Checks.Any(x=>!x.Matches))return false;
        var raw=p.Rows.Where(x=>x.Code==identity.Code).ToArray();
        var checks=p.Checks.Where(x=>x.Code==identity.Code).ToArray();
        var holdings=p.Holdings.Where(x=>x.Code==identity.Code).ToArray();
        if(checks.Select(x=>x.Date).Distinct().Count()!=checks.Length||checks.Any(x=>!dates.Skip(1).Contains(x.Date))||
            holdings.Select(x=>x.Date).Distinct().Count()!=holdings.Length||holdings.Any(x=>x.Quantity<0)||
            raw.Any(x=>x.SettlementDate is not DateOnly day||day<=dates[0]||day>end||x.Buy is <0||x.Sell is <0||(x.Buy==null&&x.Sell==null)))return false;
        var byDate=checks.ToDictionary(x=>x.Date);
        var quantities=holdings.ToDictionary(x=>x.Date,x=>x.Quantity);
        // NativeLedger's sparse format permits absent holdings to represent zero;
        // a missing check is allowed ONLY for a zero-to-zero interval with no trades.
        // Revalidate actual source holdings, not just a self-consistent check chain.
        decimal prior=general.Opening.Quantity+specific.Opening.Quantity;
        if(s.Opening!=prior||s.TradeCount!=raw.Length||quantities.GetValueOrDefault(dates[0])!=prior)return false;
        for(int i=1;i<dates.Length;i++)
        {
            var from=dates[i-1];var day=dates[i];
            var period=raw.Where(x=>x.SettlementDate>from&&x.SettlementDate<=day).ToArray();
            var delta=period.Sum(x=>(x.Buy??0)-(x.Sell??0));
            var closing=quantities.GetValueOrDefault(day);
            if(prior+delta!=closing)return false;
            if(byDate.TryGetValue(day,out var cp))
            {
                if(cp.Prior!=prior||cp.Delta!=delta||cp.Closing!=closing)return false;
            }
            else if(prior!=0||closing!=0||period.Length!=0)return false;
            prior=closing;
        }
        return prior==s.Closing&&prior==general.Quantity+specific.Quantity;
    }
    // Explicit history selection. No automatic latest-version preference and no
    // aggregation of quantities or unit prices across securities or currencies.
    CustomerUnitRow[] ReadCustomerUnitRows(string customer,SpecialHistoryRef reference,string label)
    {
        ValidateSpecialRef(reference,true);
        if(reference.Kind==SpecialHistoryKind.Ordinary)
        {
            var snapshot=Load(reference.Id,customer);
            var result=snapshot.Replay();
            return result.Accounts.Where(a=>a.Key.Account==Account.General).Select(a=>{
                var key=a.Key.Security;var basis=snapshot.BasisComparisons.SingleOrDefault(b=>b.Key==a.Key);
                var identity=snapshot.Preview.NativeEvidence?.Identities.SingleOrDefault(x=>x.Key==key);
                var checkpoint=snapshot.Preview.References.SingleOrDefault(x=>x.Key==key);
                var original=snapshot.Preview.Trades.Where(t=>t.Security==key.Name&&t.Currency==key.Currency).ToArray();
                var selected=snapshot.Selection().Trades.Where(t=>t.Security==key.Name&&t.Currency==key.Currency).ToArray();
                // A full, reconciled history can use the original final checkpoint,
                // not merely the date of its last purchase/sale. No period projection.
                bool full=checkpoint!=null&&original.SequenceEqual(selected)&&
                    original.All(t=>t.Receipt.HasValue&&t.Receipt>=t.Date&&t.Receipt<=checkpoint.LastCheckpoint)&&
                    (original.Length>0||checkpoint.NoTradeYear==checkpoint.LastCheckpoint.Year||
                    (snapshot.Preview.NativeEvidence is {StandaloneNoTrade:true} noTrade&&snapshot.Start==noTrade.Start.AddDays(1)&&snapshot.End==noTrade.End));
                if(full)
                {
                    var specific=result.Accounts.Single(x=>x.Key==new AccountKey(key,Account.Specific));
                    var delta=original.Sum(t=>t.Kind==Kind.Sell?-t.Quantity:t.Quantity);
                    full=a.Opening.Quantity+specific.Opening.Quantity==checkpoint!.BeforeFirstTrade&&
                        a.Quantity+specific.Quantity==checkpoint.BeforeFirstTrade+delta&&
                        (original.Length>0||checkpoint.ExplicitOpeningQuantity)&&
                        (identity==null||NativeUnitCheckpoint(snapshot,a,identity,checkpoint.LastCheckpoint));
                }
                DateOnly? asOf=full?checkpoint!.LastCheckpoint:null;
                bool ready=full&&basis!=null;
                return new CustomerUnitRow(new(reference,key,identity?.Code??"",label,asOf,ready),a.Quantity,
                    ready?basis!.YenCost:null,ready?basis!.Rule.Quote:null,ready?basis!.Rule.Decimals:null,ready?basis!.ClosingUnit:null,
                    !full?"原本基準日・全明細の確認が必要":basis==null?"商品別規則未保存":ReferenceReports.ProfileLabel(basis.Rule.Profile)+" / "+basis.Rule.ConversionLabel);
            }).ToArray();
        }
        var source=reference.Kind==SpecialHistoryKind.Annual?ReadAnnualSource(LoadSpecialAnnual(reference.Id,customer),customer):ReadSpecialSource(reference,customer);
        var b=source.Comparison;var h=source.History;
        bool ok=b!=null&&b.Checkpoints.Length>0&&b.Checkpoints[^1].AsOf==h.End;
        return [new(new(reference,h.Key,source.Code,label,h.End,ok),h.Result.General.Quantity,ok?b!.YenCost:null,ok?b!.Rule.Quote:null,ok?b!.Rule.Decimals:null,ok?b!.ClosingUnit:null,
            ok?ReferenceReports.ProfileLabel(b!.Rule.Profile)+" / "+b.Rule.ConversionLabel:"商品別比較未保存")];
    }
    public CustomerUnitRow[] CustomerGeneralUnitOptions(string customer)
    {
        customer=WorkSnapshot.Customer(customer);
        var rows=new List<CustomerUnitRow>();
        foreach(var entry in History().Where(x=>x.CustomerCode==customer))
        {
            var reference=new SpecialHistoryRef(entry.Id,entry.Special?(entry.Internal?SpecialHistoryKind.Internal:SpecialHistoryKind.External):SpecialHistoryKind.Ordinary);
            rows.AddRange(ReadCustomerUnitRows(customer,reference,entry.Category+" / "+entry.Start+" ～ "+entry.End+" / "+entry.SavedAt));
        }
        foreach(var entry in ListSpecialAnnual().Where(x=>x.CustomerCode==customer))
            rows.AddRange(ReadCustomerUnitRows(customer,new(entry.Id,SpecialHistoryKind.Annual),"年度引継ぎ / "+entry.End+" / "+entry.SavedAt));
        return rows.ToArray();
    }
    public static CustomerUnitChoice[] UniqueCustomerUnitChoices(IEnumerable<CustomerUnitRow> rows,DateOnly asOf)
    {
        // Do not prefer the ready history over another history for that same
        // security and date, even when the other history lacks a product rule.
        var candidates=rows.Where(x=>x.AsOf==asOf||x.AsOf==null).ToArray();
        return candidates.GroupBy(x=>x.Choice.Key).Where(g=>g.Count()==1)
            .Select(g=>g.Single()).Where(x=>x.Choice.Ready&&x.AsOf==asOf&&
                (x.Choice.Code==""||candidates.Count(y=>y.Choice.Code==x.Choice.Code)==1))
            .Select(x=>x.Choice).ToArray();
    }
    public CustomerUnitRow[] PrepareCustomerGeneralUnits(string customer,DateOnly asOf,IEnumerable<CustomerUnitChoice> choices)
    {
        customer=WorkSnapshot.Customer(customer);
        var selected=choices.Take(101).ToArray();
        if(selected.Length is <1 or >100||selected.Any(x=>x==null)||selected.Select(x=>x.Key).Distinct().Count()!=selected.Length)
            throw new InvalidDataException("重複しない1～100銘柄を選択してください。");
        var rows=new List<CustomerUnitRow>();var codes=new HashSet<string>(StringComparer.Ordinal);
        foreach(var group in selected.GroupBy(x=>x.Reference))
        {
            var found=ReadCustomerUnitRows(customer,group.Key,group.First().Label);
            foreach(var choice in group)
            {
                var row=found.SingleOrDefault(x=>x.Choice.Key==choice.Key)??throw new InvalidDataException("選択銘柄が保存履歴にありません。");
                if(row.Choice.Code!=choice.Code||row.AsOf!=asOf||!row.Choice.Ready||(!string.IsNullOrEmpty(row.Choice.Code)&&!codes.Add(row.Choice.Code)))
                    throw new InvalidDataException("同一基準日の確認済み一般口座比較を重複なく選択してください。");
                rows.Add(row);
            }
        }
        return rows.OrderBy(x=>x.Security,StringComparer.Ordinal).ThenBy(x=>x.Currency,StringComparer.Ordinal).ToArray();
    }
    public ReportBook BuildCustomerGeneralUnitReport(string customer,DateOnly asOf,IEnumerable<CustomerUnitChoice> choices)
    {
        var rows=PrepareCustomerGeneralUnits(customer,asOf,choices);
        return ReferenceReports.BuildCustomerGeneralUnits(customer,asOf,rows,CustomerGeneralUnitInventory(customer,asOf,rows));
    }
    // A user-confirmed reference report must reflect the exact displayed rows
    // and inventory findings, not just the same history IDs. Another process
    // may append a valid original holding after the review. Re-check, and use
    // only the checked arrays for output; do not fetch again after equality.
    public ReportBook BuildReviewedCustomerGeneralUnitReport(string customer,DateOnly asOf,
        IEnumerable<CustomerUnitRow> reviewedRows,IEnumerable<CustomerUnitInventoryRow> reviewedInventory)
    {
        ArgumentNullException.ThrowIfNull(reviewedRows);
        ArgumentNullException.ThrowIfNull(reviewedInventory);
        var expectedRows=reviewedRows.Take(101).ToArray();
        var expectedInventory=reviewedInventory.ToArray();
        if(expectedRows.Length is <1 or >100||expectedRows.Any(x=>x==null||x.Choice==null))
            throw new InvalidDataException("取得単価の照合結果を再確認してください。");
        var rows=PrepareCustomerGeneralUnits(customer,asOf,expectedRows.Select(x=>x.Choice));
        var inventory=CustomerGeneralUnitInventory(customer,asOf,rows);
        if(!expectedRows.SequenceEqual(rows)||!expectedInventory.SequenceEqual(inventory))
            throw new InvalidDataException("照合後に取得単価または原本残高の照合結果が変わりました。再照合して確認してください。");
        return ReferenceReports.BuildCustomerGeneralUnits(customer,asOf,rows,inventory);
    }
}
