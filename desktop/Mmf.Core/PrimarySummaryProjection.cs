namespace Mmf.Core;

// Ordinary verified history only. Transfer histories require their own adapter.
// Cutoff is supplied by the caller from verified coverage, not inferred from trades.
public static class PrimarySummaryProjection
{
    public static ReportPage Build(AccountSummary general,AccountSummary specific,ReferenceResult result,DateOnly start,DateOnly confirmedEnd)
    {
        var key=general.Key.Security;
        if(specific.Key.Security!=key||general.Key.Account!=Account.General||specific.Key.Account!=Account.Specific||confirmedEnd<start)
            throw new System.IO.InvalidDataException("口座・対象期間不一致");
        var g=general.Opening;var s=specific.Opening;
        var rows=new List<string[]>();
        string Day(DateOnly d)=>d.ToString("yyyy/MM/dd",System.Globalization.CultureInfo.InvariantCulture);
        string N(decimal? n)=>ReferenceReports.N(n);
        void Add(DateOnly from,DateOnly? to,string label,decimal gd,decimal sd)
        {
            rows.Add([Day(from),to.HasValue?Day(to.Value):"",label,N(sd),N(gd),
                ReferenceReports.PerQuantityYen(g),N(g.Quantity+s.Quantity),
                key.Currency=="JPY"?"—":N(g.ForeignCost+s.ForeignCost)]);
        }
        Add(start,null,"期首残高",g.Quantity,s.Quantity);
        var events=result.Details.Where(x=>x.Security==key.Name&&x.Currency==key.Currency).ToArray();
        if(events.Any(x=>x.Date<start||x.Date>confirmedEnd))
            throw new System.IO.InvalidDataException("確認期間外の取引");
        // ReferenceCalculation emits account blocks, not a global chronology.
        // Validate each account's existing calculation order before stable merging.
        foreach(var accountEvents in events.GroupBy(x=>x.Fx.Trade.Account))
        {
            DateOnly? last=null;
            foreach(var item in accountEvents)
            {
                if(last.HasValue&&item.Date<last.Value)
                    throw new System.IO.InvalidDataException("口座内取引順序不一致");
                last=item.Date;
            }
        }
        events=events.OrderBy(x=>x.Date).ToArray();
        DateOnly? previous=null;
        DateOnly? firstBuy=null,lastBuy=null;
        decimal buyG=0,buyS=0;
        void FlushBuy()
        {
            if(firstBuy is null)return;
            Add(firstBuy.Value,lastBuy,"買付・再投資（年次集計）",buyG,buyS);
            firstBuy=lastBuy=null;buyG=buyS=0;
        }
        int year=start.Year;
        void AdvanceYear(int target)
        {
            while(year<target)
            {
                FlushBuy();
                Add(new DateOnly(year,12,31),null,"年末現在（確認期間内）",g.Quantity,s.Quantity);
                year++;
            }
        }
        foreach(var x in events)
        {
            if(previous.HasValue&&x.Date<previous.Value)
                throw new System.IO.InvalidDataException("取引順序不一致");
            AdvanceYear(x.Date.Year);
            previous=x.Date;
            bool buy=x.KindName is "買" or "買付" or "再投資" or "累投";
            if(!buy)FlushBuy();
            decimal gd=0,sd=0;
            var next=new Opening(x.Quantity,x.Balance.ForeignCost,x.YenCost);
            if(x.Fx.Trade.Account==Account.General){gd=next.Quantity-g.Quantity;g=next;}
            else if(x.Fx.Trade.Account==Account.Specific){sd=next.Quantity-s.Quantity;s=next;}
            else throw new System.IO.InvalidDataException("口座不明");
            if(buy)
            {
                firstBuy??=x.Date;lastBuy=x.Date;buyG+=gd;buyS+=sd;
            }
            else Add(x.Date,x.Date,x.KindName,gd,sd);
        }
        if(g.Quantity!=general.Quantity||g.ForeignCost!=general.ForeignCost||g.YenCost!=general.YenCost||
           s.Quantity!=specific.Quantity||s.ForeignCost!=specific.ForeignCost||s.YenCost!=specific.YenCost)
            throw new System.IO.InvalidDataException("期末残高不一致");
        AdvanceYear(confirmedEnd.Year);
        FlushBuy();
        Add(confirmedEnd,null,confirmedEnd.Month==12&&confirmedEnd.Day==31?"年末現在（確認期間内）":"確認基準日現在",g.Quantity,s.Quantity);
        return new ReportPage("口座別保有・取得費まとめ表",key.Name,key.Currency,
            "取引行は増減・残高行は保有数量。一般口座参考円単価のみ。",
            PrimaryReportLayout.SummaryHeaders(),rows.ToArray()){PrimaryLayout=true,Landscape=true};
    }
}
