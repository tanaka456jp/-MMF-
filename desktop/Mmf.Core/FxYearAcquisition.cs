namespace Mmf.Core;

// Shared selected-year acquisition policy. A result contains only successful
// requested years. A failed refresh never silently uses an older cached year.
public static class FxYearAcquisition
{
    public static IReadOnlyDictionary<int,IReadOnlyList<FxQuote>> Load(IEnumerable<int> years,
        IReadOnlyDictionary<int,IReadOnlyList<FxQuote>> cached,
        Func<int,CancellationToken,IReadOnlyList<FxQuote>> loader,CancellationToken cancel,bool online)
    {
        using var total=CancellationTokenSource.CreateLinkedTokenSource(cancel);
        if(online)total.CancelAfter(TimeSpan.FromSeconds(25));
        var result=new Dictionary<int,IReadOnlyList<FxQuote>>();
        foreach(var year in years.Distinct().Order())
        {
            if(total.IsCancellationRequested)break;
            try
            {
                using var single=CancellationTokenSource.CreateLinkedTokenSource(total.Token);
                if(online)single.CancelAfter(TimeSpan.FromSeconds(8));
                var rates=cached.TryGetValue(year,out var old)?old:loader(year,single.Token);
                single.Token.ThrowIfCancellationRequested();
                if(rates.Count==0||rates.Any(q=>q.Date.Year!=year)||rates.Select(q=>(q.Date,q.Currency)).Distinct().Count()!=rates.Count)
                    throw new InvalidDataException("年次為替の年または重複を確認してください。");
                _=new FxTable(rates);
                result.Add(year,rates.ToArray());
            }
            catch(OperationCanceledException){if(online||total.IsCancellationRequested)break;}
            catch(HttpRequestException){if(online)break;}
            catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or ArgumentException or InvalidDataException or FormatException or OverflowException or NotSupportedException or InvalidOperationException){}
        }
        return result;
    }
}
