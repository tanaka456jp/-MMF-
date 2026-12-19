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
        var source=LedgerReader.Read(sourcePath,requestZip==null?null:RequestReference.Read(requestZip));
        var items=Build(source);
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
        if(source.Native is NativePreview native)
        {
            AddOpeningReferenceSheet(wb,native);
            AddTransferSheets(wb,native);
            AddCorporateActionSheet(wb,native);
        }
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
    // Reference only: preserve source wording and provenance without inferring account splits or basis.
    static void AddOpeningReferenceSheet(ClosedXML.Excel.XLWorkbook wb,NativePreview native)
    {
        var ws=wb.AddWorksheet("原本期首残高参考");
        ws.Cell(1,1).Value="顧客情報を含むローカル確認用・外部送信禁止・申告不可";
        ws.Cell(2,1).Value="原本記載の参考転記です。口座別数量・取得費は自動確定しません。資料名・頁から根拠を確認してください。";
        string[] headings=["銘柄コード","銘柄","原本基準日","取引件数","原本期首合計数量","原本数量記載","原本参考記載","出典PDF","頁","確認状態"];
        for(int i=0;i<headings.Length;i++)ws.Cell(4,i+1).Value=headings[i];
        var first=native.Holdings.Select(x=>(DateOnly?)x.Date).Min();
        var holdings=native.Holdings.Where(x=>x.Date==first).ToDictionary(x=>x.Code,StringComparer.Ordinal);
        string Num(decimal? n)=>n?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"";
        int row=5;
        foreach(var s in native.Securities.OrderBy(x=>x.Code,StringComparer.Ordinal))
        {
            holdings.TryGetValue(s.Code,out var h);
            string[] values=[s.Code,s.Name,first?.ToString("yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture)??"",Num(s.TradeCount),Num(s.Opening),h?.OriginalQuantity??"",h?.Note??"",h?.Source??"",h?.Page??"",h==null?"原本残高行なし・要確認":"原本記載あり・口座配分と取得費は未確定"];
            for(int i=0;i<values.Length;i++)ws.Cell(row,i+1).Value=values[i];
            row++;
        }
        ws.Range(4,1,4,headings.Length).Style.Font.Bold=true;
        ws.Columns(1,headings.Length).Width=22;
        ws.Column(2).Width=42;ws.Column(7).Width=65;ws.Column(7).Style.Alignment.WrapText=true;ws.Column(8).Width=45;ws.Column(10).Width=42;
        ws.SheetView.FreezeRows(4);
    }
    static void AddCorporateActionSheet(ClosedXML.Excel.XLWorkbook wb,NativePreview native)
    {
        var rows=TransferReviewService.Assess(native).Legs.Where(x=>x.Status=="分割・併合の数量異動・移管対象外").ToArray();
        if(rows.Length==0)return;
        var ws=wb.AddWorksheet("分割併合資料確認");
        ws.Cell(1,1).Value="顧客情報を含むローカル確認用・外部送信禁止・申告不可";
        ws.Cell(2,1).Value="銘柄・受渡日別の参考集約。効力日・比率・異動後口座別数量・端数精算の有無は根拠資料で確認してください。";
        string[] headings=["銘柄コード","銘柄","受渡日候補","原本行一覧","一般口座増減","特定口座増減","出典・頁","判定","確認済効力日","新株数比率","旧株数比率","一般異動後数量","特定異動後数量","比率・効力日根拠","端数精算・備考"];
        for(int i=0;i<headings.Length;i++)ws.Cell(4,i+1).Value=headings[i];
        string Delta(TransferReviewRow[] group,string account)
        {
            var selected=group.Where(x=>x.Account==account).ToArray();
            if(selected.Any(x=>x.Quantity is null or <=0))return "";
            return selected.Sum(x=>x.Kind=="お預り"?x.Quantity!.Value:-x.Quantity!.Value).ToString(System.Globalization.CultureInfo.InvariantCulture);
        }
        int row=5;
        foreach(var g in rows.GroupBy(x=>(x.Code,x.Settlement)).OrderBy(g=>g.Key.Code,StringComparer.Ordinal).ThenBy(g=>g.Key.Settlement))
        {
            var items=g.OrderBy(x=>x.Row).ToArray();
            string[] values=[g.Key.Code,items[0].Trade.Name,g.Key.Settlement?.ToString("yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture)??"",
                string.Join(", ",items.Select(x=>x.Row)),Delta(items,"一般口座"),Delta(items,"特定口座"),
                string.Join("\n",items.Select(x=>x.Source+" / p."+x.Page).Distinct(StringComparer.Ordinal)),
                "未確定・資料確認"];
            for(int i=0;i<values.Length;i++)ws.Cell(row,i+1).Value=values[i];
            row++;
        }
        ws.Range(4,1,4,headings.Length).Style.Font.Bold=true;
        ws.Columns(1,headings.Length).Width=22;
        ws.Column(2).Width=42;ws.Column(4).Width=36;ws.Column(7).Width=55;ws.Column(14).Width=42;
        ws.Column(4).Style.Alignment.WrapText=true;ws.Column(7).Style.Alignment.WrapText=true;
        ws.SheetView.FreezeRows(4);
    }
    static void AddTransferSheets(ClosedXML.Excel.XLWorkbook wb,NativePreview native)
    {
        var review=TransferReviewService.Assess(native);
        if(review.Legs.Count==0)return;
        void Heading(ClosedXML.Excel.IXLWorksheet ws,string[] columns)
        {
            ws.Cell(1,1).Value="顧客情報を含むローカル確認用・外部送信禁止・申告不可";
            ws.Cell(2,1).Value="候補は未確定です。空欄の取得費・資料・確認欄を推測で埋めないでください。";
            for(int i=0;i<columns.Length;i++)ws.Cell(4,i+1).Value=columns[i];
            ws.Range(4,1,4,columns.Length).Style.Font.Bold=true;
            ws.Columns(1,columns.Length).Width=20;ws.Column(2).Width=40;ws.SheetView.FreezeRows(4);
        }
        string Num(decimal? n)=>n?.ToString(System.Globalization.CultureInfo.InvariantCulture)??"";
        string Day(DateOnly? d)=>d?.ToString("yyyy-MM-dd",System.Globalization.CultureInfo.InvariantCulture)??"";
        void Write(ClosedXML.Excel.IXLWorksheet ws,int row,string[] values)
        {for(int i=0;i<values.Length;i++)ws.Cell(row,i+1).Value=values[i];}
        var pairs=wb.AddWorksheet("内部移管候補");
        Heading(pairs,["銘柄コード","銘柄","通貨","受渡日候補","数量","移管元","移管先","出庫行","入庫行","出庫資料","出庫頁","入庫資料","入庫頁","判定","確認済移管日","確認済外貨取得費","確認済円貨取得費","取得費根拠資料","同一所有者・引継適否確認"]);
        int row=5;
        foreach(var p in review.Pairs.OrderBy(x=>x.Code).ThenBy(x=>x.Settlement).ThenBy(x=>x.OutRow))
            Write(pairs,row++,[p.Code,p.Out.Name,p.Out.Currency,Day(p.Settlement),Num(p.Quantity),p.From,p.To,p.OutRow.ToString(),p.InRow.ToString(),p.Out.Source,p.Out.Page,p.In.Source,p.In.Page,p.Status]);
        if(review.Groups.Count>0||review.GroupSearchLimited)
        {
            var groups=wb.AddWorksheet("複数明細移管候補");
            Heading(groups,["銘柄コード","銘柄","通貨","受渡日候補","一致数量","移管元","移管先","出庫行一覧","入庫行一覧","判定","確認済取得費（外貨）","確認済取得費（円）","根拠資料","確認"]);
            if(review.GroupSearchLimited)groups.Cell(3,1).Value="候補探索上限に達しました。候補一覧は網羅的ではありません。";
            row=5;
            foreach(var g in review.Groups)
                Write(groups,row++,[g.Code,g.Out[0].Name,g.Currency,Day(g.Settlement),Num(g.Quantity),g.From,g.To,g.OutRows,g.InRows,g.Status]);
        }
        var legs=wb.AddWorksheet("全入出庫明細");
        Heading(legs,["銘柄コード","銘柄","通貨","原本行","口座","取引区分","約定日","受渡日","数量","原本外貨額","原本円貨額","原本資料","頁","照合状態","相手口座・保管先資料","確認済取得費（外貨）","確認済取得費（円）","確認事項"]);
        row=5;
        foreach(var l in review.Legs.OrderBy(x=>x.Code).ThenBy(x=>x.Settlement).ThenBy(x=>x.Row))
            Write(legs,row++,[l.Code,l.Trade.Name,l.Trade.Currency,l.Row.ToString(),l.Account,l.Kind,Day(l.Trade.TradeDate),Day(l.Settlement),Num(l.Quantity),Num(l.Trade.ForeignAmount),Num(l.Trade.YenAmount),l.Source,l.Page,l.Status]);
        var openings=wb.AddWorksheet("移管銘柄期首確認");
        Heading(openings,["銘柄コード","銘柄","通貨","原本期首合計数量","原本期末合計数量","口座","確認済期首数量","確認済外貨取得費","確認済円貨取得費","根拠資料"]);
        row=5;
        foreach(var code in review.Legs.Select(x=>x.Code).Distinct().Order())
        {
            var security=native.Securities.SingleOrDefault(x=>x.Code==code);
            var currency=string.Join(" / ",native.Rows.Where(x=>x.Code==code).Select(x=>x.Currency).Distinct());
            foreach(var account in new[]{"一般口座","特定口座"})
                Write(openings,row++,[code,security?.Name??"",currency,Num(security?.Opening),Num(security?.Closing),account]);
        }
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
