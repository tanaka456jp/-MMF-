using ClosedXML.Excel;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
namespace Mmf.Core;

// A local, selection-bound entry form. The digest identifies the loaded facts,
// not the authenticity of the user's evidence. No source data is sent anywhere.
public record OpeningEvidenceEntry(AccountKey Key,Opening Value,string Evidence);
public static class OpeningEvidenceSheet
{
    const string Sheet="選択期間の期首資料";
    const string Warning="顧客情報を含むローカル確認用・外部送信禁止・申告不可";
    static readonly string[] Headers=["銘柄","通貨","口座","原本参考合計","数量下限","数量上限","確認済数量","確認済外貨取得費","確認済円貨取得費","根拠資料"];
    static string N(decimal? n)=>n?.ToString("0.############################",CultureInfo.InvariantCulture)??"";
    static string Day(DateOnly d)=>d.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
    static (string Digest,OpeningRequirement[] Requirements,string[][] Facts) Context(Preview preview,Selection selection)
    {
        if(preview.Issues.Count!=0||(preview.RequestId!=null&&!preview.RequestVerified)||preview.Bond!=null)
            throw new InvalidDataException("通常売買の確認済み取込台帳を選択してください。");
        NativeCalculation.Verify(preview);
        var rebuilt=Scope.Select(preview,selection.Start,selection.End,selection.Keys);
        if(!rebuilt.Trades.SequenceEqual(selection.Trades)||!rebuilt.Keys.SequenceEqual(selection.Keys))
            throw new InvalidDataException("選択期間・銘柄が一致しません。");
        var requirements=Scope.Requirements(preview,rebuilt).ToArray();
        var ranges=Scope.OpeningRanges(requirements).ToDictionary(x=>x.Key);
        if(requirements.Length==0||ranges.Values.Any(x=>x.Impossible))
            throw new InvalidDataException("数量不一致を先に解消してください。");
        var facts=requirements.Select(x=>new[]{x.Key.Security.Name,x.Key.Security.Currency,x.Key.Account==Account.General?"一般口座":"特定口座",N(x.ReferenceTotal),N(ranges[x.Key].Minimum),N(ranges[x.Key].Maximum)}).ToArray();
        var data=JsonSerializer.SerializeToUtf8Bytes(new {Schema=1,Preview=preview,selection.Start,selection.End,Keys=selection.Keys});
        string digest;
        try{digest=Convert.ToHexString(SHA256.HashData(data));}
        finally{CryptographicOperations.ZeroMemory(data);}
        return (digest,requirements,facts);
    }
    public static void Export(Preview preview,Selection selection,string path)
    {
        if(!string.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase)||File.Exists(path))
            throw new InvalidDataException("未使用のxlsxファイル名を指定してください。");
        var context=Context(preview,selection);
        using var wb=new XLWorkbook();var ws=wb.AddWorksheet(Sheet);
        ws.Cell(1,1).Value=Warning;
        ws.Cell(2,1).Value="MMF-OPENING-V1";ws.Cell(2,2).Value=context.Digest;
        ws.Cell(3,1).Value=Day(selection.Start);ws.Cell(3,2).Value=Day(selection.End);
        ws.Cell(3,3).Value="対象開始日直前の資料を確認。G～J列を文字列で入力。円建ての外貨欄は円貨欄と同額。";
        for(int i=0;i<Headers.Length;i++)ws.Cell(4,i+1).Value=Headers[i];
        for(int i=0;i<context.Facts.Length;i++)
            for(int j=0;j<context.Facts[i].Length;j++)ws.Cell(i+5,j+1).Value=context.Facts[i][j];
        ws.Range(5,7,context.Facts.Length+4,10).Style.NumberFormat.Format="@";
        ws.Range(4,1,4,10).Style.Font.Bold=true;
        ws.Columns(1,10).Width=22;ws.Column(1).Width=42;ws.Column(10).Width=55;ws.SheetView.FreezeRows(4);
        using var bytes=new MemoryStream();wb.SaveAs(bytes);bool created=false;
        try{using var output=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None);created=true;bytes.Position=0;bytes.CopyTo(output);}
        catch{if(created)File.Delete(path);throw;}
    }
    public static OpeningEvidenceEntry[] Read(Preview preview,Selection selection,string path)
    {
        var context=Context(preview,selection);
        using var stream=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        if(!string.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase)||stream.Length>10_000_000)
            throw new InvalidDataException("期首確認表は10MB以内のxlsxを選択してください。");
        using var wb=new XLWorkbook(stream);
        if(wb.Worksheets.Count!=1||!wb.TryGetWorksheet(Sheet,out var ws)||ws.LastRowUsed()?.RowNumber()!=context.Facts.Length+4||
            ws.LastColumnUsed()?.ColumnNumber()!=10||ws.CellsUsed().Any(x=>x.HasFormula))
            throw new InvalidDataException("期首確認表の形式・数式・行列を確認してください。");
        string Text(int row,int col)
        {
            var cell=ws.Cell(row,col);
            if(cell.IsEmpty())return "";
            if(cell.DataType!=XLDataType.Text)throw new InvalidDataException("確認表は文字列入力で記入してください。");
            return cell.GetString();
        }
        if(Text(1,1)!=Warning||Text(2,1)!="MMF-OPENING-V1"||Text(2,2)!=context.Digest||
            Text(3,1)!=Day(selection.Start)||Text(3,2)!=Day(selection.End)||
            Headers.Where((h,i)=>Text(4,i+1)!=h).Any())
            throw new InvalidDataException("現在の取込台帳・対象銘柄・対象期間の確認表ではありません。");
        var entries=new List<OpeningEvidenceEntry>();
        for(int i=0;i<context.Facts.Length;i++)
        {
            int row=i+5;
            if(context.Facts[i].Where((x,j)=>Text(row,j+1)!=x).Any())
                throw new InvalidDataException("期首確認表の銘柄・口座・数量範囲が変更されています。");
            var q=AcceptancePresentation.ParseExact(Text(row,7));
            var fx=AcceptancePresentation.ParseExact(Text(row,8));
            var yen=AcceptancePresentation.ParseExact(Text(row,9));
            var evidence=Text(row,10).Trim();
            if(evidence.Length is <1 or >500||evidence.Any(char.IsControl))
                throw new InvalidDataException("全口座について資料名・頁等の根拠を記入してください。");
            entries.Add(new(context.Requirements[i].Key,new(q,fx,yen),evidence));
        }
        Scope.ValidateOpenings(context.Requirements,entries.ToDictionary(x=>x.Key,x=>x.Value));
        return entries.ToArray();
    }
}
