using ClosedXML.Excel;
namespace Mmf.Core;

// Public quotations + entirely synthetic transactions, never a customer ledger.
// Tests exact-day FX, both accounts, explicit VBA comparison rounding, memory
// SQLite and reports together. No inference about an actual opening cost.
public static class PublicFxIntegration
{
    public static bool Verify(int year,string currency,IReadOnlyList<FxQuote> annual)
    {
        var rates=annual.Where(q=>q.Date.Year==year&&q.Currency==currency&&q.Tts is >0&&q.Ttb is >0&&q.Ttm is >0)
            .OrderBy(q=>q.Date).ToArray();
        if(rates.Length<3||rates.Select(q=>q.Date).Distinct().Count()!=rates.Length)return false;
        var first=rates[0];var middle=rates[rates.Length/2];var last=rates[^1];
        var key=new SecurityKey("SYNTHETIC PUBLIC FX "+currency,currency);
        var general=new AccountKey(key,Account.General);var specific=new AccountKey(key,Account.Specific);
        decimal Round(decimal n)=>decimal.Round(n,0,MidpointRounding.AwayFromZero);
        Trade Row(Account account,FxQuote quote,Kind kind,decimal quantity,decimal amount,int row,decimal? yen=null)=>
            new Trade(key.Name,currency,account,quote.Date,kind,quantity,amount,yen,null,"synthetic-public-fx",row){Receipt=quote.Date};
        // The specific-account original yen amounts are deliberately synthetic
        // confirmed values; they exercise precedence and the strict evidence rule.
        decimal specBuy=Round(80.11m*first.Tts!.Value)+1m;
        decimal specSell=Round(20.37m*last.Ttb!.Value)+1m;
        var trades=new[]{
            Row(Account.General,first,Kind.Buy,100,100.25m,1),
            Row(Account.Specific,first,Kind.Buy,80,80.11m,2,specBuy),
            Row(Account.General,middle,Kind.Reinvest,50,50.35m,3),
            Row(Account.General,last,Kind.Sell,50,50.12m,4),
            Row(Account.Specific,last,Kind.Sell,20,20.37m,5,specSell)};
        var reference=Scope.Reconcile(key,trades,[new Checkpoint(key,last.Date,160,0,230,70)]);
        var preview=new Preview(trades,[]){References=[reference]};
        var selection=Scope.Select(preview,first.Date,last.Date,[key]);
        var openings=Scope.Requirements(preview,selection).ToDictionary(q=>q.Key,_=>new Opening(0,0,0));
        var table=new FxTable(annual);
        var snapshot=WorkSnapshot.Capture("SYNTHETIC-PUBLIC-FX",preview,selection,openings,annual,new Dictionary<(string,int),FxOverride>());
        decimal Expected(Trade row)=>row.Row switch{
            1=>100.25m*first.Tts!.Value,2=>specBuy,3=>50.35m*middle.Tts!.Value,
            4=>50.12m*last.Ttb!.Value,5=>specSell,_=>throw new InvalidDataException("Synthetic row.")};
        if(!IndependentAverageAudit.Matches(trades,openings,snapshot.Result,t=>Expected(t)))return false;
        foreach(var detail in snapshot.Result.Details)
        {
            var row=detail.Fx.Trade;
            if(detail.Yen!=Expected(row))return false;
            if(row.Account==Account.General)
            {
                var rate=row.Row==1?first.Tts:row.Row==3?middle.Tts:last.Ttb;
                if(detail.Rate!=rate||detail.Fx.Type!=(row.Kind==Kind.Sell?FxType.TTB:FxType.TTS)||detail.Fx.Source!="MURC年次公表値")return false;
            }
            else if(detail.Rate!=null||detail.Fx.Source!="原本円貨額")return false;
        }
        var generalRule=new BasisRule(BasisProfile.GeneralMmf,100,2){RequireVbaEvidence=true,ConversionRounding=YenRounding.NearestAwayFromZero};
        var specificRule=new BasisRule(BasisProfile.NomuraSpecificMmf,100,2){RequireVbaEvidence=true};
        snapshot=snapshot.WithBasis(general,generalRule,true).WithBasis(specific,specificRule,true);
        // Independent expected formula, using Ceiling rather than VbaBasis.Unit.
        decimal Unit(decimal q,decimal yen)=>decimal.Ceiling(yen*10000m/q)/100m;
        var gu=Unit(150,Round(Expected(trades[0]))+Round(Expected(trades[2])));
        var su=Unit(80,specBuy);
        bool ExpectedBasisMatches(AccountKey k,decimal qty,decimal u,decimal sold,decimal received)
        {
            var expected=new ExpectedBasis(k,first.Date,last.Date,last.Date,true,100,2,qty,u*qty/100m,u,sold,received-sold);
            return LocalAcceptance.CompareExpected(snapshot,expected,true).Steps.Any(s=>s.Check=="INDEPENDENT_VALUES_MATCH"&&s.Status=="PASS");
        }
        if(!ExpectedBasisMatches(general,100,gu,gu*50m/100m,Round(Expected(trades[3])))||
           !ExpectedBasisMatches(specific,60,su,su*20m/100m,specSell))return false;
        // Check strict specific evidence rejects a conversion in place of an
        // original yen amount even if a valid public rate is available.
        var missing=trades[1] with {Yen=null};
        try{_=VbaBasis.Run(specific,new Opening(0,0,0),specificRule,[table.Resolve(missing)]);return false;}
        catch(InvalidDataException){}
        if(!WorkStore.VerifyMemoryRoundTrip(snapshot))return false;
        bool Workbook(ReportBook book)
        {
            using var stream=new MemoryStream();
            ReferenceReports.WriteExcel(book,stream);stream.Position=0;
            using var wb=new XLWorkbook(stream);
            if(wb.Worksheets.Count!=book.Pages.Count)return false;
            for(int i=0;i<book.Pages.Count;i++)
            {
                var page=book.Pages[i];var sheet=wb.Worksheet(i+1);
                if(sheet.PageSetup.PaperSize!=XLPaperSize.A4Paper||sheet.PageSetup.PageOrientation!=XLPageOrientation.Portrait)return false;
                for(int row=0;row<page.Rows.Length;row++)
                    for(int col=0;col<page.Headers.Length;col++)
                        {
                            var cell=sheet.Cell(row+6,col+1);
                            var expected=page.Rows[row][col];
                            var actual=cell.GetString();
                            if(cell.HasFormula)return false;
                            if(page.Amounts is not null && page.Amounts.TryGetValue((row,col),out var amount))
                            {
                                if(amount.Text!=expected||!amount.MatchesExcelText(actual))return false;
                            }
                            else if(actual!=expected)return false;
                        }
            }
            return true;
        }
        return Workbook(ReferenceReports.Build(snapshot.CustomerCode,snapshot.Start,snapshot.End,snapshot.Result))&&
            snapshot.BasisComparisons.All(b=>Workbook(ReferenceReports.BuildComparison(snapshot.CustomerCode,snapshot.Start,snapshot.End,
                snapshot.Result.Accounts.Single(a=>a.Key==b.Key),b.Result())))&&
            Workbook(ReferenceReports.BuildGeneralUnits(snapshot));
    }
}
