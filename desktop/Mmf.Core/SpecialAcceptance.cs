namespace Mmf.Core;

// Independent values from a separate statement/calculation. Never include values,
// customer names or source paths in shareable diagnostics.
public record ExpectedSpecialGeneral(DateOnly Start,DateOnly End,DateOnly AsOf,int Quote,int Decimals,
    decimal Quantity,decimal YenCost,decimal? Unit,decimal SaleCost,decimal Gain);
public record SpecialExpectedContext(string Security,string Currency,DateOnly Start,DateOnly End,int Quote,int Decimals);
public sealed partial class WorkStore
{
    public SpecialExpectedContext SpecialExpectedInfo(string customer,SpecialHistoryRef reference)
    {
        customer=WorkSnapshot.Customer(customer);ValidateSpecialRef(reference,true);
        var source=reference.Kind==SpecialHistoryKind.Annual
            ?ReadAnnualSource(LoadSpecialAnnual(reference.Id,customer),customer)
            :ReadSpecialSource(reference,customer);
        var basis=source.Comparison??throw new InvalidDataException("一般口座の商品別比較を保存してください。");
        return new(source.History.Key.Name,source.History.Key.Currency,source.History.Start,source.History.End,basis.Rule.Quote,basis.Rule.Decimals);
    }
    public AcceptanceResult CompareSpecialExpected(string customer,SpecialHistoryRef reference,ExpectedSpecialGeneral expected,bool confirmed)
    {
        var steps=new List<AcceptanceStep>();
        void Add(string name,bool ok)=>steps.Add(new(name,ok?"PASS":"BLOCKED"));
        try
        {
            customer=WorkSnapshot.Customer(customer);ValidateSpecialRef(reference,true);
            var source=reference.Kind==SpecialHistoryKind.Annual
                ?ReadAnnualSource(LoadSpecialAnnual(reference.Id,customer),customer)
                :ReadSpecialSource(reference,customer);
            Add("SAVED_REPLAY",true);
            var comparison=source.Comparison;
            Add("PRODUCT_BASIS_REPLAY",comparison!=null);
            var valid=confirmed&&comparison!=null&&expected.Start==source.History.Start&&expected.End==source.History.End&&
                expected.Quote==comparison.Rule.Quote&&expected.Decimals==comparison.Rule.Decimals&&expected.Quantity>=0&&
                expected.YenCost>=0&&expected.SaleCost>=0&&(expected.Quantity==0?expected.YenCost==0&&expected.Unit==null:expected.YenCost>0&&expected.Unit is >0);
            Add("INDEPENDENT_INPUT_CONTEXT",valid);
            if(valid)
            {
                // Compare the explicitly selected full history period and its final
                // original checkpoint, not a partial interval or assumed year end.
                var b=comparison!;
                var date=b.Checkpoints.Length>0&&expected.AsOf==source.History.End&&b.Checkpoints[^1].AsOf==expected.AsOf;
                Add("AS_OF_DATE",date);
                if(date)
                {
                    Add("EXPECTED_QUANTITY",b.Quantity==expected.Quantity);
                    Add("EXPECTED_YEN_COST",b.YenCost==expected.YenCost);
                    Add("EXPECTED_UNIT",b.ClosingUnit==expected.Unit);
                    Add("EXPECTED_SALE_COST",b.Rows.Sum(x=>x.SaleCost??0)==expected.SaleCost);
                    Add("EXPECTED_GAIN",b.Rows.Sum(x=>x.Gain??0)==expected.Gain);
                    Add("INDEPENDENT_VALUES_MATCH",steps.All(x=>x.Status=="PASS"));
                }
            }
        }
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException or InvalidOperationException or OverflowException or NotSupportedException or Microsoft.Data.Sqlite.SqliteException or System.Text.Json.JsonException)
        {steps.Add(new("EXPECTED_PIPELINE","BLOCKED"));}
        steps.Add(new("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN"));
        steps.Add(new("TAX_ACCEPTANCE","NOT_RUN"));
        steps.Add(new("PRINT_VISUAL","NOT_RUN"));
        return new(steps);
    }
}
