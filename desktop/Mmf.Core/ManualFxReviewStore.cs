using System.Security.Cryptography;
using System.Text.Json;
using System.Text;
using System.Text.Json.Serialization;
using Microsoft.Data.Sqlite;

namespace Mmf.Core;

// This is an evidence review ledger, NOT a filing result or an InternalSnapshot.
// Its revisions are immutable. Only the active entries of the revalidated
// projection may be displayed; no SecuritiesEvent or price conversion is emitted.
public enum FxReviewChange { Register=1, Correct=2, Cancel=3 }
public sealed record FxReviewCursor(int Revision,string Digest)
{
    public static FxReviewCursor Empty {get;}=new(0,"");
}
public sealed record FxReviewRequest(Guid OperationId,Guid TransferId,FxReviewCursor Previous,
    FxReviewChange Change,ManualTransferEvidence? Evidence,string Reason);
public sealed record FxReviewState(FxReviewCursor Head,IReadOnlyDictionary<Guid,ManualTransferEvidence> Active);
public sealed record FxReviewReceipt(FxReviewCursor Operation,FxReviewCursor Current,bool AlreadyRecorded);

public sealed partial class WorkStore
{
    const string FxHead="fx_review_head_v1", FxLog="fx_review_log_v1";
    // Additive extension to an ALREADY initialized work-v1 DB. The original
    // work/snapshot tables, database version, workflows and calculation never change.
    const string FxHeadSql="CREATE TABLE fx_review_head_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, ledger TEXT NOT NULL, revision INTEGER NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code)) WITHOUT ROWID";
    const string FxLogSql="CREATE TABLE fx_review_log_v1 (customer TEXT NOT NULL, code TEXT NOT NULL, revision INTEGER NOT NULL, operation TEXT NOT NULL UNIQUE, body BLOB NOT NULL, digest TEXT NOT NULL, PRIMARY KEY(customer,code,revision)) WITHOUT ROWID";
    const int FxLimit=128, FxMaxBody=64*1024;
    sealed record FxFrame(int Version,string Owner,string Code,string Ledger,FxReviewRequest Request);
    sealed record FxStored(FxReviewRequest Request,FxReviewCursor Cursor);
    static readonly JsonSerializerOptions FxOptions=new(){UnmappedMemberHandling=JsonUnmappedMemberHandling.Disallow};
    static void FxNeed(bool yes,string why){if(!yes)throw new InvalidDataException(why);}
    static bool FxText(string? text,int limit)=>!string.IsNullOrWhiteSpace(text)&&text==text.Trim()&&text.Length<=limit&&!text.Any(char.IsControl)&&IsValidUnicode(text);
    static bool FxReason(string? reason)
    {
        if(!FxText(reason,300))return false;
        bool hasWord=false;
        foreach(var r in reason!.EnumerateRunes())
        {
            if(Rune.GetUnicodeCategory(r)==System.Globalization.UnicodeCategory.Format)return false;
            hasWord|=Rune.IsLetterOrDigit(r)&&r.Value is not (0x115F or 0x1160 or 0x3164 or 0xFFA0);
        }
        return hasWord;
    }
    static bool IsValidUnicode(string s)
    {
        for(int i=0;i<s.Length;i++)if(char.IsSurrogate(s[i])){if(!char.IsSurrogatePair(s,i))return false;i++;}
        return true;
    }
    static string FxHash(byte[] b)=>Convert.ToHexString(SHA256.HashData(b));
    static byte[] FxEncode<T>(T value)=>JsonSerializer.SerializeToUtf8Bytes(value,FxOptions);
    static T FxDecode<T>(byte[] bytes) where T:class
    {
        try{return JsonSerializer.Deserialize<T>(bytes,FxOptions)??throw new InvalidDataException("空の移管履歴です。");}
        catch(JsonException ex){throw new InvalidDataException("移管履歴の内容または規格が不正です。",ex);}
    }
    // Do not open/create/upgrade an unrelated database, nor allow normal Open()
    // to eagerly initialize missing core tables when we are only restoring evidence.
    SqliteConnection FxOpen(bool write)
    {
        var cs=memoryConnectionString??new SqliteConnectionStringBuilder{DataSource=path,
            Mode=write?SqliteOpenMode.ReadWrite:SqliteOpenMode.ReadOnly,Pooling=false}.ToString();
        var db=new SqliteConnection(cs);
        try{db.Open();return db;}catch{db.Dispose();throw;}
    }
    static SqliteCommand FxCmd(SqliteConnection db,SqliteTransaction tx,string sql,params (string,object)[] args)
    {
        var c=db.CreateCommand();c.Transaction=tx;c.CommandText=sql;
        foreach(var (k,v) in args)c.Parameters.AddWithValue(k,v);return c;
    }
    static void FxSchema(SqliteConnection db,SqliteTransaction tx,bool mayInitialize)
    {
        using var ver=FxCmd(db,tx,"PRAGMA user_version");
        FxNeed(Convert.ToInt32(ver.ExecuteScalar())==1,"既存作業DBの規格が一致しません。");
        const string workCols="(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)";
        const string extCols="(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, security TEXT NOT NULL, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)";
        const string annualCols="(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, end_day TEXT NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)";
        var expected=new Dictionary<string,string>{{"work",workCols},{"internal_work",workCols},{"external_work",extCols},{"special_annual",annualCols}};
        using var baseTable=FxCmd(db,tx,"SELECT name,sql FROM sqlite_schema WHERE type='table' AND name IN ('work','internal_work','external_work','special_annual')");
        using(var r=baseTable.ExecuteReader())while(r.Read()){
            string n=r.GetString(0);FxNeed(expected.Remove(n,out var ddl)&&r.GetString(1)=="CREATE TABLE "+n+ddl,
                "未知の作業DB構造を変更しません。");
        }
        FxNeed(expected.Count==0,"既存作業DBの基礎テーブルが欠落しています。");
        using var schema=FxCmd(db,tx,"SELECT type,name,sql FROM sqlite_schema WHERE (name LIKE 'fx_review_%' OR tbl_name IN ($h,$l)) AND name NOT GLOB 'sqlite_autoindex_*'",("$h",FxHead),("$l",FxLog));
        var seen=new HashSet<string>(StringComparer.Ordinal);
        using(var r=schema.ExecuteReader())while(r.Read()){
            var n=r.GetString(1);FxNeed(r.GetString(0)=="table"&&(n==FxHead||n==FxLog)&&!r.IsDBNull(2)&&
                r.GetString(2)==(n==FxHead?FxHeadSql:FxLogSql)&&seen.Add(n),"未対応の移管履歴スキーマです。既存のDBは変更しません。");
        }
        if(seen.Count==0&&mayInitialize){
            using var create=FxCmd(db,tx,FxHeadSql+";"+FxLogSql);create.ExecuteNonQuery();return;
        }
        FxNeed(seen.Count==2,"移管根拠履歴は存在しないか不完全です。");
    }
    static string FxLedger(string owner,string code,NativePreview original,bool reviewed,out NativePreview copy)
    {
        FxNeed(reviewed&&FxText(owner,80)&&FxText(code,80)&&original!=null,"所有者・銘柄・照合原本が必要です。");
        var bytes=FxEncode(original);FxNeed(bytes.Length<=MaxPayload,"原本台帳の検証可能な上限を超えました。");
        // Immutable capture prevents caller changes between digest and replay.
        // Do not deserialize derived display properties as independent source facts.
        copy=FxDecode<NativePreview>(bytes);return FxHash(bytes);
    }
    static void FxChange(Dictionary<Guid,ManualTransferEvidence> live,HashSet<Guid> used,Dictionary<(DateOnly,DateOnly),Guid> windows,ManualCarryBasis? first,FxReviewRequest r,string owner,string code)
    {
        FxNeed(r.OperationId!=Guid.Empty&&r.TransferId!=Guid.Empty&&r.Previous!=null&&FxReason(r.Reason),"操作ID・訂正履歴・理由が必要です。");
        if(r.Change==FxReviewChange.Cancel){
            FxNeed(r.Evidence==null&&live.Remove(r.TransferId),"有効な移管のみ取消できます。");return;
        }
        FxNeed(r.Change==FxReviewChange.Register||r.Change==FxReviewChange.Correct,"未知の移管履歴操作です。");
        var e=r.Evidence;
        FxNeed(e?.Basis!=null&&e.Basis.OwnerKey==owner&&e.Basis.Code==code&&e.Basis.From==Account.Specific&&e.Basis.To==Account.General,"所有者・銘柄・方向・根拠資料が一致しません。");
        FxNeed(e!.Begin!=null&&e.End!=null,"前後の根拠資料を確認してください。");
        var basis=e.Basis;
        FxNeed(basis.ForeignProof!=null&&(first==null||first.Currency==basis.Currency&&first.ForeignProof?.Unit==basis.ForeignProof.Unit&&
            first.ForeignProof?.CustodianKey==basis.ForeignProof.CustodianKey),"訂正・取消の後も、同じ台帳で通貨・金融機関・数量単位を差し替えられません。");
        var window=(e.Begin.Date,e.End.Date);
        FxNeed(!windows.TryGetValue(window,out var reserved)||reserved==r.TransferId,"既存／取消済み移管の同一期間を別IDで再登録できません。");
        windows[window]=r.TransferId;
        if(r.Change==FxReviewChange.Register)FxNeed(used.Add(r.TransferId),"既存／取消済みの移管IDは再利用できません。");
        else FxNeed(live.TryGetValue(r.TransferId,out var old)&&old!=e&&old.Basis.Currency==e!.Basis.Currency,
            "同一通貨の有効な移管の変更に限ります。");
        live[r.TransferId]=e!;
    }
    static void FxValidateActive(Dictionary<Guid,ManualTransferEvidence> live,NativePreview ledger,string code)
    {
        var book=new ManualTransferDraftBook(ledger,code);
        foreach(var e in live.Values.OrderBy(x=>x.Basis.Date).ThenBy(x=>x.Basis.Source,StringComparer.Ordinal))
            FxNeed(book.RegisterForeign(e,true,true)==ManualDraftResult.RegisteredForReviewOnly,"別IDに同一の移管根拠があります。");
    }
    static (List<FxStored> Rows,Dictionary<Guid,ManualTransferEvidence> Live,HashSet<Guid> Used,Dictionary<(DateOnly,DateOnly),Guid> Windows,FxReviewCursor Head)
    FxScan(SqliteConnection db,SqliteTransaction tx,string owner,string code,string ledger,NativePreview original)
    {
        var head=FxReviewCursor.Empty;bool hasHead=false;
        using(var c=FxCmd(db,tx,"SELECT ledger,revision,digest FROM fx_review_head_v1 WHERE customer=$u AND code=$c",("$u",owner),("$c",code)))
        using(var r=c.ExecuteReader())if(r.Read()){
            FxNeed(r.GetString(0)==ledger,"保存時と原本台帳が異なります。変更を自動適用しません。");
            head=new(r.GetInt32(1),r.GetString(2));hasHead=true;
            FxNeed(head.Revision is >=1 and <=FxLimit,"履歴の件数が不正です。");
        }
        var list=new List<FxStored>();var live=new Dictionary<Guid,ManualTransferEvidence>();var used=new HashSet<Guid>();var windows=new Dictionary<(DateOnly,DateOnly),Guid>();
        var cursor=FxReviewCursor.Empty;
        using var rows=FxCmd(db,tx,"SELECT revision,operation,length(body),digest,CASE WHEN length(body)<=$n THEN body ELSE NULL END FROM fx_review_log_v1 WHERE customer=$u AND code=$c ORDER BY revision LIMIT $max",("$n",FxMaxBody),("$u",owner),("$c",code),("$max",FxLimit+1));
        using(var r=rows.ExecuteReader())while(r.Read()){
            FxNeed(hasHead&&list.Count<FxLimit&&r.GetInt32(0)==cursor.Revision+1&&!r.IsDBNull(4),"連番の欠落・過大な移管履歴です。");
            var bytes=(byte[])r.GetValue(4);string digest=FxHash(bytes);var f=FxDecode<FxFrame>(bytes);
            FxNeed(f.Version==1&&f.Owner==owner&&f.Code==code&&f.Ledger==ledger&&f.Request!=null&&f.Request.Previous==cursor&&
                f.Request.OperationId.ToString("D")==r.GetString(1)&&r.GetString(3)==digest&&FxEncode(f).AsSpan().SequenceEqual(bytes),
                "移管根拠の所有者・連鎖・形式・内容が一致しません。");
            FxChange(live,used,windows,list.FirstOrDefault()?.Request.Evidence?.Basis,f.Request!,owner,code);
            cursor=new(cursor.Revision+1,digest);list.Add(new(f.Request!,cursor));
        }
        FxNeed(cursor==head,"移管履歴の末尾が台帳と一致しません。");
        // Historical documents remain immutable; only active originals are re-
        // adjudicated as a set. Superseded evidence must never be used for filing.
        FxValidateActive(live,original,code);
        return(list,live,used,windows,cursor);
    }
    public FxReviewState RestoreFxReview(string owner,string code,NativePreview original,bool sourceRechecked,FxReviewCursor? knownHead=null)
    {
        var hash=FxLedger(owner,code,original,sourceRechecked,out var copy);
        using var db=FxOpen(false);using var tx=db.BeginTransaction(deferred:true);FxSchema(db,tx,false);
        var s=FxScan(db,tx,owner,code,hash,copy);
        FxNeed(s.Head!=FxReviewCursor.Empty&&(knownHead==null||s.Head==knownHead),"対象の移管履歴が見つからないか、指定した固定履歴と異なります。");
        tx.Commit();return new(s.Head,new System.Collections.ObjectModel.ReadOnlyDictionary<Guid,ManualTransferEvidence>(s.Live));
    }
    public FxReviewReceipt AppendFxReview(string owner,string code,NativePreview original,FxReviewRequest request,bool originalChecked,bool noOtherUnexplainedMovement)
    {
        var hash=FxLedger(owner,code,original,originalChecked&&noOtherUnexplainedMovement,out var copy);
        FxNeed(request!=null&&request.Previous!=null,"操作内容と既知の末尾履歴が必要です。");
        var bytes=FxEncode(new FxFrame(1,owner,code,hash,request!));FxNeed(bytes.Length<=FxMaxBody,"移管の根拠情報が上限を超えています。");
        var digest=FxHash(bytes);var op=request!.OperationId.ToString("D");
        using var db=FxOpen(true);using var tx=db.BeginTransaction(deferred:false);FxSchema(db,tx,request.Previous==FxReviewCursor.Empty);
        var s=FxScan(db,tx,owner,code,hash,copy);
        var prior=s.Rows.FirstOrDefault(x=>x.Request.OperationId==request.OperationId);
        if(prior!=null){
            FxNeed(prior.Cursor.Digest==digest,"同じ操作IDで別内容を上書きできません。");
            tx.Commit();return new(prior.Cursor,s.Head,true);
        }
        using var duplicate=FxCmd(db,tx,"SELECT count(*) FROM fx_review_log_v1 WHERE operation=$o",("$o",op));
        FxNeed(Convert.ToInt32(duplicate.ExecuteScalar())==0,"同じ操作IDが別の台帳ですでに使用されています。");
        FxNeed(request.Previous==s.Head&&s.Head.Revision<FxLimit,"最新の履歴を再読込してください。");
        FxChange(s.Live,s.Used,s.Windows,s.Rows.FirstOrDefault()?.Request.Evidence?.Basis,request,owner,code);FxValidateActive(s.Live,copy,code);
        var next=new FxReviewCursor(s.Head.Revision+1,digest);
        using var row=FxCmd(db,tx,"INSERT INTO fx_review_log_v1(customer,code,revision,operation,body,digest) VALUES($u,$c,$r,$o,$b,$d)",("$u",owner),("$c",code),("$r",next.Revision),("$o",op),("$b",bytes),("$d",digest));
        row.ExecuteNonQuery();
        using var head=FxCmd(db,tx,
            "INSERT INTO fx_review_head_v1(customer,code,ledger,revision,digest) VALUES($u,$c,$l,$r,$d) ON CONFLICT(customer,code) DO UPDATE SET revision=excluded.revision,digest=excluded.digest WHERE fx_review_head_v1.ledger=$l AND fx_review_head_v1.revision=$pr AND fx_review_head_v1.digest=$pd",
            ("$u",owner),("$c",code),("$l",hash),("$r",next.Revision),("$d",digest),("$pr",s.Head.Revision),("$pd",s.Head.Digest));
        FxNeed(head.ExecuteNonQuery()==1,"他の操作が先に保存されました。");
        tx.Commit();return new(next,next,false);
    }
}
