using System.Text;

namespace Mmf.Core;

// All figures and document locators below are independently entered observations.
// They are not fabricated NativeTrade rows, SecuritiesEvents, or inputs to filing.
// No price or exchange-rate field is accepted here. Unknown is the deserialization default.
public enum ManualForeignCostOrigin { Unknown, DirectDocumentedAcquisitionCost, MarketValue, ConvertedAtTransferRate }
public enum ManualForeignQuantityUnit { Unknown, FundUnits, EquityShares, BondFaceCurrencyUnits }
public sealed record ManualForeignSideProof(decimal? Before,decimal? After,ManualForeignCostOrigin Origin,ManualForeignQuantityUnit Unit)
{
    public string? CustodianKey {get;init;}
}
public sealed record ManualForeignPurchaseProof(string Source,string LedgerSource,string LedgerPage,int LedgerRow,string OwnerKey,
    string CustodianKey,string Code,string Currency,DateOnly TradeDate,DateOnly SettlementDate,decimal Units,decimal ForeignPaid,decimal YenPaid,
    bool AcquisitionCostsVerified);
public sealed record ManualForeignCarryProof(decimal? Carried,ManualForeignCostOrigin Origin,ManualForeignQuantityUnit Unit)
{
    public string? CustodianKey {get;init;}
    public string? ContinuitySource {get;init;}
    public ManualForeignPurchaseProof? PriorSpecificPurchase {get;init;}
    public bool NoFeesOrAdjustments {get;init;}
    public bool TaxableInternalTransfer {get;init;}
    public bool HistoricalCarryConfirmed {get;init;}
}
public sealed record ManualStockSide(string Source,string OwnerKey,string Code,string Currency,Account Account,DateOnly Date,
    decimal BeforeUnits,decimal AfterUnits,decimal BeforeYen,decimal AfterYen)
{
    public ManualForeignSideProof? ForeignProof {get;init;}
}
public sealed record ManualCarryBasis(string Source,string OwnerKey,string Code,string Currency,Account From,Account To,DateOnly Date,
    decimal Units,decimal Yen)
{
    public ManualForeignCarryProof? ForeignProof {get;init;}
}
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
    // A document identity cannot consist of hidden text, or gain a new identity by inserting
    // formatting controls into an existing citation. Reject such input; never "repair" it.
    internal static bool VisibleForeignId(string? s)
    {
        if(!TryLocatorKey(s,out var normalized))return false;
        static bool Safe(string value)
        {
            foreach(var rune in value.EnumerateRunes())
            {
                var n=rune.Value;
                if(Rune.GetUnicodeCategory(rune) is System.Globalization.UnicodeCategory.Format or
                    System.Globalization.UnicodeCategory.LineSeparator or System.Globalization.UnicodeCategory.ParagraphSeparator||
                    n is 0x034F or 0x115F or 0x1160 or 0x17B4 or 0x17B5 or 0x180F or 0x2800 or 0x3164 or 0xFFA0||
                    n is >=0x180B and <=0x180D or >=0xFE00 and <=0xFE0F or >=0xE0100 and <=0xE01EF)
                    return false;
            }
            foreach(var rune in value.EnumerateRunes())if(Rune.IsLetterOrDigit(rune))return true;
            return false;
        }
        return Safe(s!)&&Safe(normalized);
    }
    internal static bool TryForeignIdentityKey(string? value,out string key)
    {
        key="";
        if(!VisibleForeignId(value))return false;
        key=string.Join(" ",Norm(value!).Split((char[]?)null,StringSplitOptions.RemoveEmptyEntries));
        return true;
    }
    static string Norm(string s)=>s.Normalize(System.Text.NormalizationForm.FormKC).Trim().ToUpperInvariant();
    static string[] Sources(ManualTransferEvidence item)=>item.Basis.ForeignProof is {} proof
        ?proof.PriorSpecificPurchase is {} buy
            ?[item.Begin.Evidence,item.End.Evidence,item.Debit.Source,item.Credit.Source,item.Basis.Source,proof.ContinuitySource??"",buy.Source]
            :[item.Begin.Evidence,item.End.Evidence,item.Debit.Source,item.Credit.Source,item.Basis.Source,proof.ContinuitySource??""]
        :[item.Begin.Evidence,item.End.Evidence,item.Debit.Source,item.Credit.Source,item.Basis.Source];
    static bool Number(decimal n)=>n>=0&&n<=1000000000000m&&n==decimal.Round(n,12);

    // Existing yen-only callers cannot accidentally opt into the foreign path.
    public ManualDraftResult Register(ManualTransferEvidence e,bool originalChecked,bool noOtherUnexplainedMovement)
        =>RegisterCore(e,originalChecked,noOtherUnexplainedMovement,false);
    // Evidence admission only; not an authorization to emit a TransferEvent or compute filing values.
    public ManualDraftResult RegisterForeign(ManualTransferEvidence e,bool originalChecked,bool noOtherUnexplainedMovement)
        =>RegisterCore(e,originalChecked,noOtherUnexplainedMovement,true);

    static void CheckForeign(ManualStockSide o,ManualStockSide i,ManualCarryBasis c,NativeTrade[] rows)
    {
        if(o.ForeignProof is not {} a||i.ForeignProof is not {} b||c.ForeignProof is not {} k)
            throw new InvalidDataException("両口座・引継原本の外貨／円貨取得簿価の証明が必要です。");
        Need(o.Currency==c.Currency&&i.Currency==c.Currency&&MurcAnnual.SupportedCurrencies.Contains(c.Currency)&&
            rows.All(t=>t.Currency==c.Currency),"対象通貨は全原本・台帳で同一の対応外貨である必要があります。");
        Need(k.Origin==ManualForeignCostOrigin.DirectDocumentedAcquisitionCost&&a.Origin==k.Origin&&b.Origin==k.Origin,
            "外貨・円貨とも取得簿価の原本記載額に限定します。時価・移管日換算額は代用できません。");
        Need(Enum.IsDefined(k.Unit)&&k.Unit!=ManualForeignQuantityUnit.Unknown&&a.Unit==k.Unit&&b.Unit==k.Unit&&
            (rows.Length==0||k.Unit==ManualForeignQuantityUnit.FundUnits),
            "3資料の数量単位が一致し、通常売買を含む場合は既存の外貨MMF照合経路が必要です。");
        Need(Clean(k.CustodianKey)&&a.CustodianKey==k.CustodianKey&&b.CustodianKey==k.CustodianKey&&
            o.Account==Account.Specific&&i.Account==Account.General&&k.NoFeesOrAdjustments&&k.TaxableInternalTransfer&&k.HistoricalCarryConfirmed,
            "同一金融機関の課税口座で特定→一般、費用・調整なし、従前簿価の継承が資料上確認できる場合のみ対象です。");
        if(k.PriorSpecificPurchase is {} buy)
        {
            var matches=rows.Where(t=>t.Row==buy.LedgerRow).ToArray();
            Need(k.Unit==ManualForeignQuantityUnit.FundUnits&&buy.AcquisitionCostsVerified&&
                buy.LedgerRow>0&&buy.OwnerKey==c.OwnerKey&&buy.CustodianKey==k.CustodianKey&&buy.Code==c.Code&&buy.Currency==c.Currency&&
                VisibleForeignId(buy.LedgerSource)&&VisibleForeignId(buy.LedgerPage)&&
                new[]{buy.Units,buy.ForeignPaid,buy.YenPaid}.All(n=>Number(n)&&n>0)&&
                buy.TradeDate<=buy.SettlementDate&&buy.SettlementDate<c.Date&&matches.Length==1,
                "介在買付は費用反映済みの実支払額・受渡日・原本行・名義・金融機関を個別確認してください。");
            Need(TryForeignIdentityKey(buy.Source,out var receiptKey)&&
                !new[]{buy.LedgerSource,buy.LedgerPage,
                    NativeLedger.Integrated+" / "+buy.LedgerSource+" / p."+buy.LedgerPage,
                    FormattableString.Invariant($"{buy.LedgerSource} / {buy.LedgerPage} / {buy.LedgerRow}")}
                .Any(id=>TryForeignIdentityKey(id,out var nativeKey)&&nativeKey==receiptKey),
                "買付の照合資料欄には、原本台帳位置をコピーせず独立した確認箇所を記入してください。");
            var row=matches[0];
            Need(row.Source==buy.LedgerSource&&row.Page==buy.LedgerPage&&row.Currency==c.Currency&&row.Account=="特定口座"&&
                row.Kind is ("買" or "買付" or "自動買付" or "定期買付")&&row.TradeDate==buy.TradeDate&&row.SettlementDate==buy.SettlementDate&&
                row.Buy==buy.Units&&(row.Sell??0)==0&&row.ForeignAmount==buy.ForeignPaid&&row.YenAmount==buy.YenPaid,
                "介在買付資料と特定口座の原本明細の実支払2通貨・数量・日付・出典が一致しません。");
        }
        if(a.Before is not decimal ab||a.After is not decimal aa||b.Before is not decimal bb||b.After is not decimal ba||k.Carried is not decimal carried)
            throw new InvalidDataException("外貨簿価が未入力です。空欄をゼロとは扱いません。");
        Need(new[]{ab,aa,bb,ba,carried}.All(Number)&&carried>0&&ab-aa==carried&&ba-bb==carried,
            "両口座の外貨簿価差と、独立した引継資料の外貨簿価が一致していません。");
        Need(new[]{(o.BeforeUnits,ab,o.BeforeYen),(o.AfterUnits,aa,o.AfterYen),(i.BeforeUnits,bb,i.BeforeYen),(i.AfterUnits,ba,i.AfterYen)}
            .All(x=>x.Item1==0 ? x.Item2==0&&x.Item3==0 : x.Item2>0&&x.Item3>0),
            "数量と外貨・円貨簿価の対応が証明できません。ゼロ数量に簿価を残したり、未確認の取得費をゼロにはできません。");
    }
    ManualDraftResult RegisterCore(ManualTransferEvidence e,bool originalChecked,bool noOtherUnexplainedMovement,bool foreign)
    {
        Need(originalChecked&&noOtherUnexplainedMovement,"全口座の原本、同一所有者・銘柄・単位、金額・手数料、期間中の他の異動の有無を照合してください。");
        if(e is null||e.Begin is null||e.End is null||e.Debit is null||e.Credit is null||e.Basis is null)
            throw new InvalidDataException("必要な口座残高・出入庫・簿価の根拠が不足しています。");
        var o=e.Debit;var i=e.Credit;var c=e.Basis;
        var refs=Sources(e);
        string Key(string s)=>foreign?(TryForeignIdentityKey(s,out var key)?key:""):Norm(s);
        Need(refs.All(s=>TryLocatorKey(s,out _))&&refs.Select(Key).Distinct(StringComparer.Ordinal).Count()==refs.Length,
            "前後残高・出庫側・入庫側・引継簿価は、それぞれ区別できる資料／頁／欄を記入してください。");
        Need(Clean(o.OwnerKey)&&o.OwnerKey==i.OwnerKey&&o.OwnerKey==c.OwnerKey&&code==o.Code&&code==i.Code&&code==c.Code&&Clean(code),
            "3資料に記載された同一所有者の照合符号と銘柄コードが一致する必要があります。");
        var rows=ledger.Rows.Where(t=>t.Code==code).ToArray();
        if(foreign)
        {
            Need(refs.All(VisibleForeignId)&&VisibleForeignId(c.OwnerKey)&&VisibleForeignId(c.Code)&&
                VisibleForeignId(c.ForeignProof?.CustodianKey),
                "資料・名義・銘柄・金融機関の識別子が空欄、不可視文字、または識別不能な記号のみです。");
            CheckForeign(o,i,c,rows);
        }
        else Need(o.ForeignProof is null&&i.ForeignProof is null&&c.ForeignProof is null&&
            o.Currency=="JPY"&&i.Currency=="JPY"&&c.Currency=="JPY"&&rows.All(t=>t.Currency=="JPY"),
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
        if(c.ForeignProof?.PriorSpecificPurchase!=null)
            Need(drafts.Any(old=>old.End.Date==e.Begin.Date&&old.Basis.OwnerKey==c.OwnerKey&&old.Basis.Currency==c.Currency&&
                old.Basis.ForeignProof?.CustodianKey==c.ForeignProof.CustodianKey&&old.Basis.ForeignProof?.Unit==c.ForeignProof.Unit),
                "買付を挟む後続移管は、同じ照合範囲の直前の移管を先に登録してください。孤立した買付は使用しません。");
        foreach(var old in drafts)
        {
            Need(old.Basis.Currency==c.Currency&&old.Basis.ForeignProof?.CustodianKey==c.ForeignProof?.CustodianKey&&
                old.Basis.ForeignProof?.Unit==c.ForeignProof?.Unit,"1つの帳簿に異なる通貨・金融機関・数量単位は混在できません。");
            if(old==e)return ManualDraftResult.AlreadyRecordedForReviewOnly;
            if(old.Basis.ForeignProof?.PriorSpecificPurchase is {} oldBuy&&c.ForeignProof?.PriorSpecificPurchase is {} newBuy)
                Need(oldBuy.LedgerRow!=newBuy.LedgerRow,"別移管の確認に同じ買付原本行は再使用できません。");
            Need(e.Begin.Date>=old.End.Date||old.Begin.Date>=e.End.Date,"同じ対象期間の別内容が既にあります。二重・上書き登録はしません。");
            if(old.End.Date==e.Begin.Date||e.End.Date==old.Begin.Date)
            {
                var earlier=old.End.Date==e.Begin.Date?old:e;var later=old.End.Date==e.Begin.Date?e:old;
                foreach(var account in new[]{Account.General,Account.Specific})
                {
                    var firstSide=earlier.Debit.Account==account?earlier.Debit:earlier.Credit;
                    var nextSide=later.Debit.Account==account?later.Debit:later.Credit;
                    var name=account==Account.General?"一般口座":"特定口座";
                    var between=rows.Where(t=>t.Account==name&&t.SettlementDate>earlier.Basis.Date&&t.SettlementDate<later.Basis.Date).ToArray();
                    var bridge=account==Account.Specific?later.Basis.ForeignProof?.PriorSpecificPurchase:null;
                    if(bridge!=null)
                    {
                        // Scope: one source-matched MMF purchase with directly observed paid amounts.
                        // Unknown yen, fees, ordering, sale/reinvestment, multiple rows or undisclosed FX must HOLD.
                        Need(foreign&&between.Length==1&&between[0].Row==bridge.LedgerRow&&
                            bridge.TradeDate>earlier.Basis.Date&&bridge.SettlementDate<later.Basis.Date,
                            "2移管間の特定口座の通常買付が個別資料と一意に一致しません。");
                        Need(firstSide.AfterUnits+bridge.Units==nextSide.BeforeUnits&&
                            firstSide.ForeignProof?.After+bridge.ForeignPaid==nextSide.ForeignProof?.Before&&
                            firstSide.AfterYen+bridge.YenPaid==nextSide.BeforeYen,
                            "特定口座の介在買付後の数量・外貨簿価・円簿価が次の移管直前の3つの記載値と一致しません。");
                    }
                    else
                    {
                        Need(between.Length==0,"隣接する2移管の間に照合していない通常取引があります。簿価を推定しません。");
                        Need(firstSide.ForeignProof?.After==nextSide.ForeignProof?.Before,"中間取引のない口座の外貨簿価が次の移管直前の外貨簿価と一致しません。");
                        Need(firstSide.AfterYen==nextSide.BeforeYen&&(!foreign||firstSide.AfterUnits==nextSide.BeforeUnits),
                            "中間取引のない口座の移管直後残高と次の移管直前残高が一致しません。");
                    }
                }
            }
            var oldCuts=new[]{old.Begin,old.End};var newCuts=new[]{e.Begin,e.End};
            var oldRefs=Sources(old);
            for(int prev=0;prev<oldRefs.Length;prev++)for(int next=0;next<refs.Length;next++)
            {
                bool sharedDay=prev<2&&next<2&&oldCuts[prev].Date==newCuts[next].Date;
                bool sharedLocator=Key(oldRefs[prev])==Key(refs[next]);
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
