using ClosedXML.Excel;
using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
namespace Mmf.Core;

public record TransferEvidenceTarget(string Kind,int[] OutRows,int[] InRows,DateOnly Date);
public record TransferEvidenceEntry(TransferEvidenceTarget Target,decimal ForeignCost,decimal YenCost,string BasisEvidence,string CounterpartyEvidence);
public static class TransferEvidenceSheet
{
    const string Sheet="選択銘柄の移管資料";
    const string Warning="顧客情報を含むローカル確認用・外部送信禁止・申告不可";
    static readonly string[] Headers=["区分","銘柄コード","通貨","受渡日","出庫行","入庫行","数量","原本資料・頁","確認済外貨取得費","確認済円貨取得費","取得費根拠","相手側根拠（外部のみ）"];
    static string Day(DateOnly d)=>d.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture);
    static string N(decimal n)=>n.ToString("0.############################",CultureInfo.InvariantCulture);
    static string Ids(int[] rows)=>string.Join(", ",rows);
    static void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
    static void VerifyEntry(NativePreview p,TransferEvidenceEntry e)
    {
        var t=e.Target;
        Need(e.BasisEvidence.Length is >0 and <=500&&e.CounterpartyEvidence.Length<=500&&
            !e.BasisEvidence.Any(char.IsControl)&&!e.CounterpartyEvidence.Any(char.IsControl),"根拠資料を確認してください。");
        switch(t.Kind)
        {
            case "内部":
                Need(t.OutRows.Length==1&&t.InRows.Length==1&&e.CounterpartyEvidence=="","内部移管の組合せを確認してください。");
                _=TransferReviewService.Confirm(p,t.OutRows[0],t.InRows[0],t.Date,t.OutRows.Concat(t.InRows).Min(),e.ForeignCost,e.YenCost,e.BasisEvidence,true);
                break;
            case "手動":
                Need(e.CounterpartyEvidence=="","手動内部移管の相手側欄は空欄にしてください。");
                _=TransferReviewService.ConfirmGroup(p,t.OutRows,t.InRows,t.Date,e.ForeignCost,e.YenCost,e.BasisEvidence,true);
                break;
            case "外部":
                var rows=t.OutRows.Concat(t.InRows).ToArray();
                Need(rows.Length==1&&e.CounterpartyEvidence.Length>0,"外部移管の明細と相手側根拠を確認してください。");
                _=TransferReviewService.ConfirmExternal(p,rows[0],t.Date,rows[0],e.ForeignCost,e.YenCost,e.BasisEvidence,e.CounterpartyEvidence,true);
                break;
            default:throw new InvalidDataException("移管区分が不正です。");
        }
    }
    static (string Digest,string[][] Facts) Context(NativePreview p,string code,TransferEvidenceTarget[] targets)
    {
        Need(p.CheckComplete&&p.CheckIssues.Count==0&&p.Checks.All(x=>x.Matches)&&p.Securities.Count(x=>x.Code==code)==1,"原本残高と銘柄を確認してください。");
        var legs=TransferReviewService.Assess(p).Legs.Where(x=>x.Code==code).ToArray();
        var ids=targets.SelectMany(t=>t.OutRows.Concat(t.InRows)).ToArray();
        Need(targets.Length>0&&ids.Distinct().Count()==ids.Length&&ids.Order().SequenceEqual(legs.Select(x=>x.Row).Order()),"すべての入出庫を重複なく組み合わせてください。");
        var facts=new List<string[]>();
        foreach(var t in targets)
        {
            var rows=t.OutRows.Concat(t.InRows).Select(id=>legs.Single(x=>x.Row==id)).ToArray();
            Need(t.OutRows.All(id=>rows.Single(x=>x.Row==id).Kind=="お引出し")&&t.InRows.All(id=>rows.Single(x=>x.Row==id).Kind=="お預り"),"出入庫区分が一致しません。");
            // Structural validation only. These placeholder costs are never exported or used for calculation.
            VerifyEntry(p,new(t,1,1,"構造確認用（取得費未確認）",t.Kind=="外部"?"構造確認用（相手側未確認）":""));
            var quantity=t.OutRows.Length>0?rows.Where(x=>x.Kind=="お引出し").Sum(x=>x.Quantity!.Value):rows.Sum(x=>x.Quantity!.Value);
            facts.Add([t.Kind,code,rows[0].Trade.Currency,Day(t.Date),Ids(t.OutRows),Ids(t.InRows),N(quantity),string.Join(" / ",rows.Select(x=>x.Row+": "+x.Source+" p."+x.Page))]);
        }
        var bytes=JsonSerializer.SerializeToUtf8Bytes(new {Schema=1,Preview=p,Code=code,Targets=targets});
        try{return (Convert.ToHexString(SHA256.HashData(bytes)),facts.ToArray());}
        finally{CryptographicOperations.ZeroMemory(bytes);}
    }
    public static void Export(NativePreview p,string code,TransferEvidenceTarget[] targets,string path)
    {
        Need(string.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase)&&!File.Exists(path),"未使用のxlsxファイル名を指定してください。");
        var context=Context(p,code,targets);
        using var wb=new XLWorkbook();var ws=wb.AddWorksheet(Sheet);
        ws.Cell(1,1).Value=Warning;ws.Cell(2,1).Value="MMF-TRANSFER-V1";ws.Cell(2,2).Value=context.Digest;
        ws.Cell(3,1).Value="I～L列に文字列で記入。円建ては外貨・円貨同額。内部移管の相手側欄は空欄。";
        for(int i=0;i<Headers.Length;i++)ws.Cell(4,i+1).Value=Headers[i];
        for(int i=0;i<context.Facts.Length;i++)for(int j=0;j<8;j++)ws.Cell(i+5,j+1).Value=context.Facts[i][j];
        ws.Range(5,9,context.Facts.Length+4,12).Style.NumberFormat.Format="@";
        ws.Range(4,1,4,12).Style.Font.Bold=true;ws.Columns(1,12).Width=22;ws.Column(8).Width=55;ws.Columns(11,12).Width=55;ws.SheetView.FreezeRows(4);
        using var bytes=new MemoryStream();wb.SaveAs(bytes);bool created=false;
        try{using var output=new FileStream(path,FileMode.CreateNew,FileAccess.Write,FileShare.None);created=true;bytes.Position=0;bytes.CopyTo(output);}
        catch{if(created)File.Delete(path);throw;}
    }
    public static TransferEvidenceEntry[] Read(NativePreview p,string code,TransferEvidenceTarget[] targets,string path)
    {
        var context=Context(p,code,targets);
        using var stream=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        Need(string.Equals(Path.GetExtension(path),".xlsx",StringComparison.OrdinalIgnoreCase)&&stream.Length<=10_000_000,"10MB以内のxlsxを選択してください。");
        using var wb=new XLWorkbook(stream);
        if(wb.Worksheets.Count!=1||!wb.TryGetWorksheet(Sheet,out var ws)||ws.LastRowUsed()?.RowNumber()!=targets.Length+4||
            ws.LastColumnUsed()?.ColumnNumber()!=12||ws.CellsUsed().Any(x=>x.HasFormula))throw new InvalidDataException("確認表の形式・数式・行列を確認してください。");
        string Text(int row,int col)
        {
            var cell=ws.Cell(row,col);if(cell.IsEmpty())return "";
            Need(cell.DataType==XLDataType.Text,"確認表は文字列で入力してください。");return cell.GetString();
        }
        Need(Text(1,1)==Warning&&Text(2,1)=="MMF-TRANSFER-V1"&&Text(2,2)==context.Digest&&Headers.Where((h,i)=>Text(4,i+1)!=h).Count()==0,"台帳・銘柄・移管組合せが一致しません。");
        var entries=new List<TransferEvidenceEntry>();
        for(int i=0;i<targets.Length;i++)
        {
            int row=i+5;
            Need(context.Facts[i].Where((x,j)=>Text(row,j+1)!=x).Count()==0,"原本明細情報が変更されています。");
            var e=new TransferEvidenceEntry(targets[i],AcceptancePresentation.ParseExact(Text(row,9)),AcceptancePresentation.ParseExact(Text(row,10)),Text(row,11).Trim(),Text(row,12).Trim());
            VerifyEntry(p,e);entries.Add(e);
        }
        return entries.ToArray();
    }
}
