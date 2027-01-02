using System.Globalization;
using Mmf.Core;

// Integrated in both synthetic stock and bond sequences. No customer source or market access.
internal static class FxSequentialConfirmationPageTests
{
    const string Reason="約定確認票が残高資料と同じ頁、または別の頁として識別できません。独立した確認箇所を指定してください。";
    public static void Run(NativePreview prior,NativePreview next,DocumentedFxFill[] originals,
        Func<DocumentedFxFill[],FxProductPeriodReference> replay,FxProductPeriodReference expected,Action<bool,string> check)
    {
        var pages=prior.Holdings.Concat(next.Holdings).Distinct().ToArray();
        DocumentedFxFill[] Bind(int row,string role)=>originals.Select((x,i)=>i==row?x with {ConfirmationSource=role}:x).ToArray();
        foreach(var h in pages)
        foreach(var role in new[]{h.Source,h.Source+" / "+h.Page,h.Source+"/p."+h.Page,
            NativeLedger.Holdings+" / "+h.Source+" / P.0"+h.Page,
            NativeLedger.Holdings+"／"+h.Source.ToUpperInvariant()+"／ｐ．"+h.Page,
            h.Source+" / p."+h.Page+" / row 9",h.Source+" / folio unknown"})
        foreach(var row in Enumerable.Range(0,originals.Length))
        {
            bool correct=false;
            try{_=replay(Bind(row,role));}
            catch(InvalidDataException e) when(e.Message==Reason){correct=true;}
            check(correct,"sequential settlement confirmation cannot reuse or ambiguously name a cutoff page");
        }
        // Each synthetic stock/bond sequence has at least two independent fill
        // receipts. Changing only their citations cannot prove independent
        // confirmation when the same physical page is spelled differently.
        {
            const string conflict="異なる約定確認票に同じ原本資料・数値頁が使われています。頁の表記だけで区別せず、独立した照合箇所を指定してください。";
            DocumentedFxFill[] Pair(string first,string second)=>originals.Select((x,i)=>i switch
                {0=>x with {ConfirmationSource=first},1=>x with {ConfirmationSource=second},_=>x}).ToArray();
            const string receipt="fiction receipt document";
            foreach(var pair in new[]{("9","p.09"),("p9","P.009"),("P. 9","0009"),
                ("p.9","Ｐ．００９"),("12","p00012")})
            foreach(bool swap in new[]{false,true})
            {
                var first=receipt+" / "+pair.Item1;var second=receipt.ToUpperInvariant()+"／"+pair.Item2;
                bool held=false;
                try{_=replay(swap?Pair(second,first):Pair(first,second));}
                catch(InvalidDataException e) when(e.Message==conflict){held=true;}
                check(held,"distinct row confirmations cannot recycle an explicit identical physical page");
            }
            foreach(var pair in new[]{(receipt+" / p.9",receipt+" / p.10"),
                (receipt+" / p.9",receipt+"-other / p.9"),
                (receipt+" / p.9 / row 1",receipt+" / p.9 / row 2"),
                ("fiction separate voucher A","fiction separate voucher B")})
                check(replay(Pair(pair.Item1,pair.Item2))==expected,
                    "distinct document/page or expressly distinct row citations preserve quantity, currencies, and revision");
        }
        var sameDoc=pages[0].Source;
        var unused=(pages.Max(x=>int.Parse(x.Page,CultureInfo.InvariantCulture))+1).ToString(CultureInfo.InvariantCulture);
        foreach(var role in new[]{sameDoc+" / p."+unused,"separate-custody-receipt / p."+pages[0].Page,
            sameDoc+"-different-statement / p."+pages[0].Page})
            check(replay(Bind(0,role))==expected,"distinct source or documented different page preserves all reported values and revision");
    }
}
