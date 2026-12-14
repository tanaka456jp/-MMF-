namespace Mmf.Core;

// Local-only preparation checklist; quantities are from the ledger and must
// never be included in the anonymous acceptance result. No tax approval,
// FX request, guessed opening cost or modification of the source.
public record ReadinessItem(string Security,string Currency,string Account,int Trades,
    decimal? OpeningMinimum,decimal? OpeningMaximum,string OpeningEvidence,
    int? PublicFxRequired,int? SpecificYenMissing,string NextAction,bool Ordinary);
public static class AcceptanceReadiness
{
    public static IReadOnlyList<ReadinessItem> Read(string path,string? requestZip=null)=>
        Build(LedgerReader.Read(path,requestZip==null?null:RequestReference.Read(requestZip)));
    public static IReadOnlyList<ReadinessItem> Build(Preview source)
    {
        if(source.Issues.Count!=0||(source.RequestId!=null&&!source.RequestVerified))
            throw new InvalidDataException("台帳の取込・依頼照合の要確認事項を解消してください。");
        var items=new List<ReadinessItem>();
        void Ordinary(Preview p)
        {
            foreach(var key in Scope.Keys(p))
            {
                var rows=p.Trades.Where(t=>t.Security==key.Name&&t.Currency==key.Currency).ToArray();
                var reference=p.References.SingleOrDefault(r=>r.Key==key);
                var range=rows.Length>0?(rows.Min(t=>t.Date),rows.Max(t=>t.Date)):Scope.DateRange(p);
                var selection=Scope.Select(p,range.Item1,range.Item2,[key]);
                var ranges=Scope.OpeningRanges(Scope.Requirements(p,selection));
                foreach(var opening in ranges)
                {
                    var account=opening.Key.Account;
                    var trades=rows.Where(t=>t.Account==account).ToArray();
                    int fx=trades.Count(t=>t.Currency!="JPY"&&t.Yen==null&&t.Rate==null);
                    int strict=account==Mmf.Core.Account.Specific?trades.Count(t=>t.Currency!="JPY"&&t.Yen==null):0;
                    string evidence=reference==null?"期首合計の原本照合なし":
                        reference.ExplicitOpeningQuantity?"原本の期首合計明示あり":"期首合計は参考・明示残高なし";
                    var needs=new List<string>();
                    if(opening.Impossible)needs.Add("取引順・数量・移管を再照合");
                    else if(opening.Maximum==null)needs.Add("原本期首合計・口座別数量・取得費を確認");
                    else
                    {
                        if(opening.UniqueQuantity==null)needs.Add("一般・特定の期首数量配分を確認");
                        else needs.Add("一意の期首数量を確認");
                        if(opening.Maximum>0)needs.Add(key.Currency=="JPY"?"期首取得費（円）を準備":"期首取得費（外貨・円）を準備");
                        else needs.Add("期首ゼロを原本で確認");
                    }
                    if(reference?.ExplicitOpeningQuantity!=true)needs.Add("期首合計の根拠資料を確認");
                    if(fx>0)needs.Add("当日公表為替を取得・照合");
                    if(strict>0)needs.Add("厳格VBA特定口座方式用の確認済み円貨額を準備");
                    if(trades.Length>0)needs.Add("取引額・数量単位・手数料を確認");
                    items.Add(new(key.Name,key.Currency,account==Mmf.Core.Account.General?"一般口座":"特定口座",
                        trades.Length,opening.Minimum,opening.Maximum,evidence,fx,strict,string.Join("／",needs),true));
                }
            }
        }
        if(source.Native is NativePreview native)
        {
            foreach(var candidate in NativeCalculation.Assess(native))
            {
                if(candidate.Eligible)Ordinary(NativeCalculation.Prepare(native,[candidate.Code],true));
                else items.Add(new(candidate.Name+" ["+candidate.Code+"]","—","—",candidate.Count,null,null,
                    "通常計算候補外",null,null,candidate.Status,false));
            }
        }
        else Ordinary(source);
        return items;
    }
    // Explicitly requested private local workbook; not a calculation or approved evidence.
    // Never overwrite an existing file, including the original ledger.
    public static void ExportLocal(string sourcePath,string outputPath,string? requestZip=null)
    {
        if(!string.Equals(Path.GetExtension(outputPath),".xlsx",StringComparison.OrdinalIgnoreCase))
            throw new InvalidDataException("確認資料の保存先はxlsxを指定してください。");
        if(File.Exists(outputPath))throw new InvalidDataException("既存ファイルを上書きしません。");
        byte[] Hash(){using var f=File.OpenRead(sourcePath);return System.Security.Cryptography.SHA256.HashData(f);}
        var before=Hash();
        var items=Read(sourcePath,requestZip);
        using var wb=new ClosedXML.Excel.XLWorkbook();
        var sheet=wb.AddWorksheet("期首資料確認");
        sheet.Cell(1,1).Value="顧客情報を含むローカル確認用・申告用ではありません。外部送信禁止。";
        sheet.Cell(2,1).Value="空欄は未確認。期首数量の範囲は参考値であり、取得費・口座配分を確定しません。";
        string[] headings=["銘柄","通貨","口座","取引件数","期首数量下限","期首数量上限","期首根拠","公表為替対象件数","厳格特定円貨額不足件数","確認事項","確認済期首数量","確認済期首取得費（外貨）","確認済期首取得費（円）","資料名・備考"];
        for(int col=0;col<headings.Length;col++)sheet.Cell(4,col+1).Value=headings[col];
        string Num(decimal? n)=>n?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"";
        for(int i=0;i<items.Count;i++)
        {
            var x=items[i];
            string[] cells=[x.Security,x.Currency,x.Account,Num(x.Trades),Num(x.OpeningMinimum),Num(x.OpeningMaximum),x.OpeningEvidence,Num(x.PublicFxRequired),Num(x.SpecificYenMissing),x.NextAction];
            for(int col=0;col<cells.Length;col++)sheet.Cell(i+5,col+1).Value=cells[col];
        }
        sheet.Range(4,1,4,headings.Length).Style.Font.Bold=true;
        sheet.SheetView.FreezeRows(4);
        sheet.Columns(1,headings.Length).Width=20;
        sheet.Column(1).Width=40;sheet.Column(7).Width=38;sheet.Column(10).Width=65;
        sheet.Column(10).Style.Alignment.WrapText=true;
        using var bytes=new MemoryStream();wb.SaveAs(bytes);
        if(!before.SequenceEqual(Hash()))throw new InvalidDataException("原本が変更されたため確認表を保存しません。");
        bool created=false;
        try
        {
            using var output=new FileStream(outputPath,FileMode.CreateNew,FileAccess.Write,FileShare.None);
            created=true;bytes.Position=0;bytes.CopyTo(output);
        }
        catch{if(created)File.Delete(outputPath);throw;}
    }
    // Only fixed labels; no names, quantities, amounts, dates, or counts.
    public static AcceptanceResult Anonymous(IReadOnlyList<ReadinessItem> items)
    {
        var ordinary=items.Where(x=>x.Ordinary).ToArray();
        string Flag(bool condition)=>condition?"PASS":"NOT_RUN";
        return new([
            new("READINESS_LIST",items.Count>0?"PASS":"BLOCKED"),
            new("READINESS_ORDINARY_CANDIDATES",Flag(ordinary.Length>0)),
            new("READINESS_OPENING_RANGES",ordinary.Any(x=>x.OpeningMaximum.HasValue&&x.OpeningMaximum<x.OpeningMinimum)?"BLOCKED":Flag(ordinary.Length>0&&ordinary.All(x=>x.OpeningMaximum.HasValue))),
            new("READINESS_ALL_OPENING_QUANTITIES_UNIQUE",Flag(ordinary.Length>0&&ordinary.All(x=>x.OpeningMaximum.HasValue&&x.OpeningMinimum==x.OpeningMaximum))),
            new("READINESS_ALL_OPENING_UPPER_BOUNDS_ZERO",Flag(ordinary.Length>0&&ordinary.All(x=>x.OpeningMaximum==0))),
            new("READINESS_NO_PUBLIC_FX_REQUIRED",Flag(ordinary.Length>0&&ordinary.All(x=>x.PublicFxRequired==0))),
            new("READINESS_NO_STRICT_SPECIFIC_YEN_GAP",Flag(ordinary.Length>0&&ordinary.All(x=>x.SpecificYenMissing==0))),
            new("OPENING_AND_AMOUNT_EVIDENCE","NOT_RUN"),new("TAX_ACCEPTANCE","NOT_RUN")
        ]);
    }
}
