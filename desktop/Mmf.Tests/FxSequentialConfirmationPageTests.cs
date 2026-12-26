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
        var sameDoc=pages[0].Source;
        var unused=(pages.Max(x=>int.Parse(x.Page,CultureInfo.InvariantCulture))+1).ToString(CultureInfo.InvariantCulture);
        foreach(var role in new[]{sameDoc+" / p."+unused,"separate-custody-receipt / p."+pages[0].Page,
            sameDoc+"-different-statement / p."+pages[0].Page})
            check(replay(Bind(0,role))==expected,"distinct source or documented different page preserves all reported values and revision");
    }
}
