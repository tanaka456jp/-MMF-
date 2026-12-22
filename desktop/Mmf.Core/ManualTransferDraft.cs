namespace Mmf.Core;

// All figures and document locators below are independently entered observations.
// They are not fabricated NativeTrade rows, SecuritiesEvents, or inputs to filing.
public sealed record ManualStockSide(string Source,string OwnerKey,string Code,string Currency,Account Account,DateOnly Date,
    decimal BeforeUnits,decimal AfterUnits,decimal BeforeYen,decimal AfterYen);
public sealed record ManualCarryBasis(string Source,string OwnerKey,string Code,string Currency,Account From,Account To,DateOnly Date,
    decimal Units,decimal Yen);
public sealed record ManualTransferEvidence(AccountCut Begin,AccountCut End,ManualStockSide Debit,ManualStockSide Credit,ManualCarryBasis Basis);
// Only these display fields leave the in-memory book for its local read-only table.
public sealed record ManualDraftReviewRow(DateOnly Start,DateOnly End,DateOnly Date,string Code,string From,string To,decimal Quantity,decimal Yen);
public enum ManualDraftResult { RegisteredForReviewOnly, AlreadyRecordedForReviewOnly }

// One local review dialog; never stored in work history or transmitted. Closing it discards drafts.
public sealed class ManualTransferDraftBook(NativePreview ledger,string code)
{
    readonly List<ManualTransferEvidence> drafts=[];
    public int Count=>drafts.Count;
    public ManualDraftReviewRow[] ReviewRows()=>drafts.OrderBy(e=>e.Begin.Date).ThenBy(e=>e.End.Date).Select(e=>
        new ManualDraftReviewRow(e.Begin.Date,e.End.Date,e.Basis.Date,e.Basis.Code,
            e.Basis.From==Account.Specific?"特定口座":"一般口座",e.Basis.To==Account.Specific?"特定口座":"一般口座",
            e.Basis.Units,e.Basis.Yen)).ToArray();

    // No ledger rows is not proof of JPY: Register still requires three explicit JPY sources.
    public string? CurrencyEntryHoldReason=>ledger.Rows.Any(t=>t.Code==code&&t.Currency!="JPY")
        ?"台帳の対象銘柄の通貨が円建てに限定されていないため、このJPY専用の仮登録はできません。":null;
    // A preview does not register anything. Even an openable form must still pass Register in full.
    public (BalanceMovementReview Review,string? HoldReason) InspectEntry(AccountCut start,AccountCut end,bool verified)
    {
        var review=TransferBalanceEvidence.Assess(ledger,code,start,end,verified);
        if(review.From is null||review.To is null||review.From==review.To||review.NetQuantity<=0)
            return (review,"通常売買控除後に方向と正の純移動数量がないため、手動仮登録はできません。往復移管がなかったことを示すものではありません。");
        if(CurrencyEntryHoldReason is string currencyReason)return (review,currencyReason);
        if(!TryLocatorKey(start.Evidence,out var startKey)||!TryLocatorKey(end.Evidence,out var endKey)||startKey==endKey)
            return (review,"前後の残高の資料／頁／欄は、互いに区別できる原本の箇所にしてください。");
        return (review,null);
    }

    static bool TryLocatorKey(string? value,out string key)
    {
        key="";
        if(!Clean(value))return false;
        var s=value!;
        for(int i=0;i<s.Length;i++)
            if(char.IsSurrogate(s[i])){if(!char.IsSurrogatePair(s,i))return false;i++;}
        try{key=Norm(s);return true;}catch(ArgumentException){return false;}
    }
    public string[] ReviewSummaries()=>drafts.Select(e=>
        FormattableString.Invariant($"{e.Basis.Date:yyyy-MM-dd} | {e.Basis.Code} | ")+
        (e.Basis.From==Account.Specific?"特定→一般":"一般→特定")+
        FormattableString.Invariant($" | 資料記載数量 {e.Basis.Units:#,0.############} | 記載簿価 {e.Basis.Yen:#,0.############} 円（参照専用・申告未採用）")).ToArray();
    static void Need(bool ok,string reason){if(!ok)throw new InvalidDataException(reason);}
    static bool Clean(string? s)=>!string.IsNullOrWhiteSpace(s)&&s==s.Trim()&&s.Length<=500&&!s.Any(char.IsControl);
    static string Norm(string s)=>s.Normalize(System.Text.NormalizationForm.FormKC).Trim().ToUpperInvariant();
    static string[] Sources(ManualTransferEvidence item)=>[item.Begin.Evidence,item.End.Evidence,item.Debit.Source,item.Credit.Source,item.Basis.Source];
    static bool Number(decimal n)=>n>=0&&n<=1000000000000m&&n==decimal.Round(n,12);

    public ManualDraftResult Register(ManualTransferEvidence e,bool originalChecked,bool noOtherUnexplainedMovement)
    {
        Need(originalChecked&&noOtherUnexplainedMovement,"全口座の原本、同一所有者・銘柄・単位、金額・手数料、期間中の他の異動の有無を照合してください。");
        if(e is null||e.Begin is null||e.End is null||e.Debit is null||e.Credit is null||e.Basis is null)
            throw new InvalidDataException("必要な口座残高・出入庫・簿価の根拠が不足しています。");
        var o=e.Debit;var i=e.Credit;var c=e.Basis;
        var refs=Sources(e);
        Need(refs.All(Clean)&&refs.Select(Norm).Distinct(StringComparer.Ordinal).Count()==refs.Length,
            "前後残高・出庫側・入庫側・引継簿価は、それぞれ区別できる資料／頁／欄を記入してください。");
        Need(Clean(o.OwnerKey)&&o.OwnerKey==i.OwnerKey&&o.OwnerKey==c.OwnerKey&&code==o.Code&&code==i.Code&&code==c.Code&&Clean(code),
            "3資料に記載された同一所有者の照合符号と銘柄コードが一致する必要があります。");
        Need(o.Currency=="JPY"&&i.Currency=="JPY"&&c.Currency=="JPY"&&ledger.Rows.Where(t=>t.Code==code).All(t=>t.Currency=="JPY"),
            "この仮登録は3資料すべてで円建てを確認できる銘柄のみ対象です。");
        Need(Enum.IsDefined(o.Account)&&Enum.IsDefined(i.Account)&&o.Account!=i.Account&&o.Account==c.From&&i.Account==c.To&&
            o.Date==i.Date&&i.Date==c.Date&&c.Date>e.Begin.Date&&c.Date<=e.End.Date,
            "出入の方向・資料上の移管日が一致し、候補期間内であることを確認してください。");
        Need(new[]{o.BeforeUnits,o.AfterUnits,o.BeforeYen,o.AfterYen,i.BeforeUnits,i.AfterUnits,i.BeforeYen,i.AfterYen,c.Units,c.Yen}.All(Number)&&c.Units>0&&c.Yen>0,
            "数量・簿価の証明値が空欄、不正、または照合可能な精度・範囲外です。");
        Need(o.BeforeUnits-o.AfterUnits==c.Units&&i.AfterUnits-i.BeforeUnits==c.Units&&o.BeforeYen-o.AfterYen==c.Yen&&i.AfterYen-i.BeforeYen==c.Yen,
            "移管直前直後の両口座の数量差・簿価差と、独立した引継資料記載値が一致していません。");
        Need(new[]{(o.BeforeUnits,o.BeforeYen),(o.AfterUnits,o.AfterYen),(i.BeforeUnits,i.BeforeYen),(i.AfterUnits,i.AfterYen)}
            .All(x=>x.Item1!=0||x.Item2==0),"数量ゼロの口座に未解消の簿価があります。");

        var review=TransferBalanceEvidence.Assess(ledger,code,e.Begin,e.End,originalChecked);
        Need(review.From==o.Account&&review.To==i.Account&&review.NetQuantity==c.Units,
            "口座別期間残高と通常売買を照合した純差が資料上の数量・方向と一致しません。");
        var rows=ledger.Rows.Where(t=>t.Code==code).ToArray();
        Need(!rows.Any(t=>t.TradeDate is DateOnly trade&&t.SettlementDate is DateOnly settled&&trade<=c.Date&&c.Date<=settled),
            "移管日と同日の売買・受渡、または未受渡取引があります。前後の順序を推定しません。");
        decimal Replay(Account account,decimal opening,DateOnly leftExclusive,DateOnly rightInclusive)
        {
            decimal units=opening;
            string name=account==Account.General?"一般口座":"特定口座";
            foreach(var grouping in rows.Where(t=>t.Account==name&&t.SettlementDate>leftExclusive&&t.SettlementDate<=rightInclusive)
                .GroupBy(t=>t.SettlementDate).OrderBy(g=>g.Key))
            {
                decimal delta=0;
                foreach(var t in grouping){delta+=(t.Buy??0)-(t.Sell??0);Need(Math.Abs(delta)<=1000000000000m,"処理可能範囲を超えた数量増減です。");}
                units+=delta;Need(Number(units),"期間内の口座残高が負または範囲外です。");
            }
            return units;
        }
        var generalBefore=Replay(Account.General,e.Begin.General,e.Begin.Date,c.Date);var specificBefore=Replay(Account.Specific,e.Begin.Specific,e.Begin.Date,c.Date);
        Need((o.Account==Account.General?generalBefore:specificBefore)==o.BeforeUnits&&(i.Account==Account.General?generalBefore:specificBefore)==i.BeforeUnits,
            "口座別期首から移管直前までの通常取引と、出入庫両側資料の直前数量が一致しません。");
        Need(Replay(o.Account,o.AfterUnits,c.Date,e.End.Date)==(o.Account==Account.General?e.End.General:e.End.Specific)&&
            Replay(i.Account,i.AfterUnits,c.Date,e.End.Date)==(i.Account==Account.General?e.End.General:e.End.Specific),
            "資料上の移管直後数量から期末までの通常売買が、各口座の期末残高に一致しません。");
        // This local book is limited to a single explicitly checked owner, security and currency.
        // A rejected attempt must not create or change the owner scope.
        Need(drafts.Count==0||drafts[0].Basis.OwnerKey==c.OwnerKey,"この照合画面では所有者の照合符号を混在させません。");
        foreach(var old in drafts)
        {
            if(old==e)return ManualDraftResult.AlreadyRecordedForReviewOnly;
            Need(e.Begin.Date>=old.End.Date||old.Begin.Date>=e.End.Date,"同じ対象期間の別内容が既にあります。二重・上書き登録はしません。");
            if(old.End.Date==e.Begin.Date||e.End.Date==old.Begin.Date)
            {
                var earlier=old.End.Date==e.Begin.Date?old:e;var later=old.End.Date==e.Begin.Date?e:old;
                foreach(var account in new[]{Account.General,Account.Specific})
                {
                    var firstSide=earlier.Debit.Account==account?earlier.Debit:earlier.Credit;
                    var nextSide=later.Debit.Account==account?later.Debit:later.Credit;
                    var name=account==Account.General?"一般口座":"特定口座";
                    Need(!rows.Any(t=>t.Account==name&&t.SettlementDate>earlier.Basis.Date&&t.SettlementDate<later.Basis.Date),
                        "隣接する2移管の間に通常取引があります。その口座の簿価を連続照合する根拠が未対応のため保留します。");
                    Need(firstSide.AfterYen==nextSide.BeforeYen,"中間取引のない口座の移管直後簿価と次の移管直前簿価が一致しません。");
                }
            }
            var oldCuts=new[]{old.Begin,old.End};var newCuts=new[]{e.Begin,e.End};
            var oldRefs=Sources(old);
            for(int prev=0;prev<oldRefs.Length;prev++)for(int next=0;next<refs.Length;next++)
            {
                bool sharedDay=prev<2&&next<2&&oldCuts[prev].Date==newCuts[next].Date;
                bool sharedLocator=Norm(oldRefs[prev])==Norm(refs[next]);
                if(sharedDay)
                    Need(sharedLocator&&oldCuts[prev].General==newCuts[next].General&&oldCuts[prev].Specific==newCuts[next].Specific,
                        "共有する残高基準日の両口座数量または資料・頁・欄が既存の仮登録と一致しません。");
                else Need(!sharedLocator,"異なる日・異なる資料の役割に既存の同じ証跡箇所を再使用できません。");
            }
        }
        Need(drafts.Count<64,"この画面で同時に保持できる仮登録上限です。");drafts.Add(e);
        return ManualDraftResult.RegisteredForReviewOnly;
    }
}
