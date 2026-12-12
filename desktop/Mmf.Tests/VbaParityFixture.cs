using Mmf.Core;
using System.Globalization;
internal static class VbaParityFixture
{
    public static void Write()
    {
        var day=new DateOnly(2025,1,6);
        void Run(string id,BasisProfile profile,Account account,string currency,int quote,int digits,Opening opening,
            params (int Offset,Kind Kind,decimal Qty,decimal Yen)[] input)
        {
            var key=new AccountKey(new("synthetic",currency),account);
            var rows=input.Select((x,i)=>new Trade("synthetic",currency,account,day.AddDays(x.Offset),x.Kind,x.Qty,x.Yen,x.Yen,null,"synthetic",12+i)
                {Receipt=day.AddDays(x.Offset+2)}).Select(t=>new FxTable([]).Resolve(t)).ToArray();
            var result=VbaBasis.Run(key,opening,new BasisRule(profile,quote,digits){RequireVbaEvidence=true},rows);
            string N(decimal? n)=>n?.ToString("0.############################",CultureInfo.InvariantCulture)??"-";
            for(int i=0;i<result.Rows.Count;i++)
            {
                var row=result.Rows[i];
                Console.WriteLine(string.Join("|",id,(i+1).ToString(CultureInfo.InvariantCulture),N(row.YenAmount),N(row.SaleUnit),N(row.SaleCost),N(row.Gain),N(row.Quantity),N(row.YenCost)));
            }
        }
        Run("shares",BasisProfile.GeneralShares,Account.General,"JPY",1,0,new(0,0,0),(0,Kind.Buy,7000,5700000),(1,Kind.Sell,3000,2700000),(2,Kind.Buy,5000,4350000),(3,Kind.Sell,6000,5700000),(4,Kind.Sell,3000,2000000));
        Run("fund",BasisProfile.GeneralFund10000,Account.General,"JPY",10000,0,new(0,0,0),(0,Kind.Buy,10003,10000),(1,Kind.Sell,3,4));
        Run("general_mmf",BasisProfile.GeneralMmf,Account.General,"USD",100,2,new(0,0,0),(0,Kind.Buy,300,400),(1,Kind.Sell,100,150));
        Run("nomura_shares",BasisProfile.NomuraSpecificShares,Account.Specific,"JPY",1,0,new(100,1000,1000),(0,Kind.Sell,50,1200),(0,Kind.Buy,100,3000));
        Run("nomura_mmf",BasisProfile.NomuraSpecificMmf,Account.Specific,"USD",100,2,new(300,3,400),(0,Kind.Buy,200,331),(0,Kind.Sell,100,150));
        Run("sbi_mmf",BasisProfile.SbiSpecificMmf,Account.Specific,"USD",1,4,new(0,0,0),(0,Kind.Buy,9999,15000),(1,Kind.Sell,5000,7600),(2,Kind.Sell,4999,8000));
        // Direct comparison of decimal rounding to Excel ROUND, separate from VBA's already-confirmed integer input.
        foreach(var (amount,rate) in new (decimal,decimal)[]{(1.01m,150m),(100.03m,150.25m),(0.1m,145m),(99.99m,150.01m)})
            Console.WriteLine("fx|"+N(amount)+"|"+N(rate)+"|"+N(decimal.Round(amount*rate,0,MidpointRounding.AwayFromZero)));
    }
}
