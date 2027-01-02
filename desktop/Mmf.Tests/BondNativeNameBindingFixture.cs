using ClosedXML.Excel;
using Mmf.Core;

// Actual synthetic XLSX SaveAs/reopen -> native parser -> selected bond
// reference. Normalized names and optional verbatim historical names are
// independent source fields; principal-only input is not re-estimated here.
internal static class BondNativeNameBindingFixture
{
    const string Name="Synthetic foreign bond",Other="Synthetic unrelated bond";
    const string Reason="債券の銘柄一覧・取引一覧・残高明細の銘柄名が一致しません。";

    public static void Run(Action<bool,string> check,Action<Action,string> reject)
    {
        foreach(var account in new[]{"一般口座","特定口座"})
        {
            NativePreview Read(Action<XLWorkbook>? edit=null)
            {
                using var target=new MemoryStream();
                using var book=new XLWorkbook();
                void Row(IXLWorksheet sheet,int row,params string[] cells)
                {for(int i=0;i<cells.Length;i++)sheet.Cell(row,i+1).Value=cells[i];}
                var index=book.AddWorksheet(NativeLedger.Index);
                Row(index,1,"銘柄コード","銘柄名（最終確認名）","台帳シート名","取引件数",
                    "期首数量（2025/1/1）","期末数量（2025/12/31）");
                Row(index,2,"B",Name,"B","2","0","0");
                Row(index,3,"X",Other,"X","1","1","2");
                var tx=book.AddWorksheet(NativeLedger.Integrated);
                Row(tx,1,"約定日","取引区分","買付数量","買付単価","売付数量","外貨約定額","円貨約定額","受渡日",
                    "原本の金額欄","備考","出典PDF","PDF頁","銘柄コード","銘柄名","口座区分","通貨");
                Row(tx,2,"2025-01-06","募集","1000","98","","985","","2025-01-08","","","synthetic-bond.pdf","1","B",Name,account,"USD");
                Row(tx,3,"","償還","","","1000","1000","","2025-12-15","","","synthetic-bond.pdf","2","B",Name,account,"USD");
                Row(tx,4,"2025-06-01","買付","1","100","","100","","2025-06-02","","","synthetic-peer.pdf","1","X",Other,account,"USD");
                var h=book.AddWorksheet(NativeLedger.Holdings);
                Row(h,1,"基準日","銘柄コード","銘柄名","保有数量","原本数量","原本銘柄名","原本記載（参考）","出典PDF","PDF頁");
                Row(h,2,"2025-01-01","B",Name,"0","0","Old documented issue label","","synthetic-bond.pdf","3");
                Row(h,3,"2025-12-31","B",Name,"0","0",Name,"","synthetic-bond.pdf","4");
                Row(h,4,"2025-01-01","X",Other,"1","1",Other,"","synthetic-peer.pdf","2");
                Row(h,5,"2025-12-31","X",Other,"2","2",Other,"","synthetic-peer.pdf","3");
                var c=book.AddWorksheet(NativeLedger.CheckSheet);
                Row(c,1,"基準日","銘柄コード","前期残高","増減数量","原本期末残高");
                Row(c,2,"2025-12-31","B","0","0","0");
                Row(c,3,"2025-12-31","X","1","1","2");
                edit?.Invoke(book);
                book.SaveAs(target);
                using var source=new MemoryStream(target.ToArray(),writable:false);
                using var reopened=new XLWorkbook(source);
                var parsed=NativeLedger.Read(reopened);
                check(parsed.Native?.CheckComplete==true&&parsed.Issues.Count==0&&parsed.Native.Checks.All(x=>x.Matches),
                    "native serialized numeric reconciliation remains independent of normalized name");
                return parsed.Native!;
            }
            var amounts=new BondAmount[] {
                new(2,new(2025,1,6),980m,null,"documented principal without separately identified cost"),
                new(3,new(2025,12,15),1000m,null,"documented redemption")};
            Preview Prepare(NativePreview p)=>BondPreparation.Prepare(p,"B",amounts,true);
            var source=Read();var ok=Prepare(source);BondPreparation.Verify(ok);
            check(ok.Trades.Count==2&&ok.Trades[0].ForeignAmount==980m&&ok.Bond!.Source.Rows.First(x=>x.Code=="B").ForeignAmount==985m&&
                ok.Trades[0].Quantity==1000m&&ok.Trades[0].Security==Name+" [B]"&&
                ok.Trades[0].Account==(account=="一般口座"?Account.General:Account.Specific)&&
                source.Holdings.First(x=>x.Code=="B").OriginalName=="Old documented issue label",
                "documented principal/nominal, account, redemption and original historical name retained");

            // Quantity, code, amount, tax scope and all date/source fields stay
            // exactly the same. Only one normalized source name is edited.
            foreach(var (sheet,r,c) in new[]{
                (NativeLedger.Index,2,2),(NativeLedger.Integrated,2,14),(NativeLedger.Integrated,3,14),
                (NativeLedger.Holdings,2,3),(NativeLedger.Holdings,3,3)})
            foreach(string different in new[]{Other,Name.ToUpperInvariant(),"Synthetic  foreign bond",
                "Ｓynthetic foreign bond",Name+" series 2",Name+"（名称未照合）"})
            {
                var bad=Read(w=>w.Worksheet(sheet).Cell(r,c).Value=different);
                void MustHold(Action action)
                {
                    bool held=false;try{action();}
                    catch(InvalidDataException ex) when(ex.Message.StartsWith(Reason,StringComparison.Ordinal)){held=true;}
                    check(held,"selected normalized bond identity cannot be replaced by code-only reconciliation");
                }
                MustHold(()=>{_=Prepare(bad);});
                MustHold(()=>BondPreparation.Verify(ok with {Bond=ok.Bond! with {Source=bad}}));
            }
            // The old verbatim name is not the normalized name. Do not
            // prohibit a documented historical issue label or inferred blank
            // zero checkpoint supported by NativeLedger.
            var controls=new Action<XLWorkbook>[]{
                w=>w.Worksheet(NativeLedger.Holdings).Cell(2,6).Value="another historical issue label",
                w=>w.Worksheet(NativeLedger.Integrated).Cell(2,14).Value="  "+Name+"  ",
                w=>w.Worksheet(NativeLedger.Integrated).Cell(4,14).Value="unrelated conflicting peer name",
                w=>w.Worksheet(NativeLedger.Holdings).Cell(4,3).Value="unrelated conflicting balance name",
                w=>w.Worksheet(NativeLedger.Holdings).Range("A2:I3").Clear(XLClearOptions.Contents),
            };
            foreach(var control in controls)
            {
                var p=Prepare(Read(control));BondPreparation.Verify(p);
                check(p.Trades.SequenceEqual(ok.Trades)&&p.References.SequenceEqual(ok.References),
                    "unrelated name or verbatim historical name or absent zero balance does not change selected bond result");
            }
            const string renamed="Synthetic consistently documented renamed issue";
            var consistent=Read(w=>{
                w.Worksheet(NativeLedger.Index).Cell(2,2).Value=renamed;
                w.Worksheet(NativeLedger.Integrated).Cell(2,14).Value=renamed;
                w.Worksheet(NativeLedger.Integrated).Cell(3,14).Value=renamed;
                w.Worksheet(NativeLedger.Holdings).Cell(2,3).Value=renamed;
                w.Worksheet(NativeLedger.Holdings).Cell(3,3).Value=renamed;
            });
            var renamedResult=Prepare(consistent);BondPreparation.Verify(renamedResult);
            check(renamedResult.Trades.All(t=>t.Security==renamed+" [B]")&&renamedResult.Trades[0].ForeignAmount==980m,
                "consistent normalized name retained, no original-name alias inferred");
            // A stored/reconstructed preview might bypass live Required()'s
            // trimmed nonempty name check. Re-application still fails closed.
            RejectBlank(source with {Securities=source.Securities.Select(x=>x.Code=="B"?x with {Name=""}:x).ToArray()});
            RejectBlank(source with {Rows=source.Rows.Select((x,i)=>i==0?x with {Name=null!}:x).ToArray()});
            RejectBlank(source with {Holdings=source.Holdings.Select((x,i)=>i==0?x with {Name=null!}:x).ToArray()});
            void RejectBlank(NativePreview p)=>reject(()=>Prepare(p),"missing normalized bond identity in stored source");
        }
    }
}
