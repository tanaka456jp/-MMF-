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

// Discovery results carry no certificate of authority and no ownership/evidence values.
public enum FxReviewProbeStatus { Invalid=0, Uninitialized, MissingScope, ValidActive, ValidEmpty }
public sealed record FxReviewProbeResult(FxReviewProbeStatus Status,FxReviewCursor? Head=null,int? ActiveCount=null);

// While an explicitly opened Windows edit session is live, pin this actual local
// file against replacement. Read/write sharing still allows normal DB writers.
public sealed class FxReviewEditLease:IDisposable
{
    internal readonly WorkStore Store;
    internal readonly string Owner,Code,Source;
    internal readonly FxReviewCursor Previous;
    FileStream? handle;
    internal readonly object SyncRoot=new();
    internal FxReviewEditLease(WorkStore store,string owner,string code,string source,FxReviewCursor previous,FileStream file)
    {Store=store;Owner=owner;Code=code;Source=source;Previous=previous;handle=file;}
    // The caller holds SyncRoot from the open check through AppendFxCore.
    // Dispose cannot release the file-share protection during that interval.
    internal bool Open=>handle!=null;
    public void Dispose()
    {
        lock(SyncRoot)
        {
            var held=handle;handle=null;
            held?.Dispose();
        }
    }
}
public sealed record FxReviewWriteResult(bool RejectedBeforeCommit,FxReviewReceipt? Receipt);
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
    static bool FxSchema(SqliteConnection db,SqliteTransaction tx,bool mayInitialize,bool allowNoJournal=false)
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
        // SQLite identifiers are ASCII-case-insensitive, but a trigger's
        // sqlite_schema.tbl_name can retain the spelling used in CREATE TRIGGER.
        // Match attached objects irrespective of that spelling; keep canonical
        // table name/DDL checks below exact and do not read peer journal rows.
        // The reserved prefix contains literal underscores, not SQL LIKE
        // single-character wildcards. Unrelated objects outside that exact
        // namespace are not evidence of an unsupported FX history schema.
        using var schema=FxCmd(db,tx,"SELECT type,name,sql FROM sqlite_schema WHERE (substr(name,1,10) COLLATE NOCASE='fx_review_' OR tbl_name COLLATE NOCASE IN ($h,$l)) AND name NOT GLOB 'sqlite_autoindex_*'",("$h",FxHead),("$l",FxLog));
        var seen=new HashSet<string>(StringComparer.Ordinal);
        using(var r=schema.ExecuteReader())while(r.Read()){
            var n=r.GetString(1);FxNeed(r.GetString(0)=="table"&&(n==FxHead||n==FxLog)&&!r.IsDBNull(2)&&
                r.GetString(2)==(n==FxHead?FxHeadSql:FxLogSql)&&seen.Add(n),"未対応の移管履歴スキーマです。既存のDBは変更しません。");
        }
        if(seen.Count==0&&mayInitialize){
            using var create=FxCmd(db,tx,FxHeadSql+";"+FxLogSql);create.ExecuteNonQuery();return true;
        }
        if(allowNoJournal&&seen.Count==0)return false;
        FxNeed(seen.Count==2,"移管根拠履歴は存在しないか不完全です。");return true;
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
    // A new independent transfer/purchase document cannot be a recognized locator of
    // an ordinary row. Replay already excludes these exact roles from its proof set.
    // Check incoming revisions only. Retroactive validation here would make an already
    // persisted, replay-ineligible revision impossible to correct or cancel.
    static void FxCheckNewEvidenceLocators(ManualTransferEvidence? evidence,NativePreview original,string code)
    {
        if(evidence==null)return;
        var refs=new HashSet<string>(StringComparer.Ordinal);
        void Add(string? source)
        {
            FxNeed(ManualTransferDraftBook.TryForeignIdentityKey(source,out var key),"移管・介在買付の独立資料が必要です。");
            refs.Add(key);
        }
        // A successfully replayed manual Begin/End must equal the independent
        // AccountCut (including Evidence); Replay reserves each cut in its proof.
        // HashSet membership here is solely about ordinary-row aliases. It does
        // not prohibit two adjacent transfers sharing one legitimate cutoff.
        Add(evidence.Begin?.Evidence);Add(evidence.End?.Evidence);
        Add(evidence.Basis?.Source);Add(evidence.Debit?.Source);Add(evidence.Credit?.Source);
        Add(evidence.Basis?.ForeignProof?.ContinuitySource);
        if(evidence.Basis?.ForeignProof?.PriorSpecificPurchase is {} buy)Add(buy.Source);
        foreach(var row in original.Rows.Where(r=>r.Code==code))
        {
            var loc=ManualFxReferenceReplay.NativeEvidenceLocators(row);
            foreach(var locator in new[]{row.Source,row.Page,loc.Page,loc.FullPage,loc.RelativeRow,loc.FullRow,loc.CompactRow})
                FxNeed(!ManualTransferDraftBook.TryForeignIdentityKey(locator,out var key)||!refs.Contains(key),
                    "移管・介在買付の独立資料に原本台帳の出典・頁・行を転用できません。履歴は更新していません。");
        }
    }
    static void FxValidateActive(Dictionary<Guid,ManualTransferEvidence> live,NativePreview ledger,string code)
    {
        var book=new ManualTransferDraftBook(ledger,code);
        foreach(var e in live.Values.OrderBy(x=>x.Basis.Date).ThenBy(x=>x.Basis.Source,StringComparer.Ordinal))
            FxNeed(book.RegisterForeign(e,true,true)==ManualDraftResult.RegisteredForReviewOnly,"別IDに同一の移管根拠があります。");
    }
    // Count only the exact selected operation and its existing three byte
    // aliases in the global UNIQUE operation index. Never retrieve peer rows.
    static int FxOperationMultiplicity(SqliteConnection db,SqliteTransaction tx,string operation)
    {
        using var c=FxCmd(db,tx,"SELECT count(*) FROM fx_review_log_v1 WHERE operation IN ($o,$u8,$le,$be)",
            ("$o",operation),("$u8",Encoding.UTF8.GetBytes(operation)),("$le",Encoding.Unicode.GetBytes(operation)),
            ("$be",Encoding.BigEndianUnicode.GetBytes(operation)));
        return Convert.ToInt32(c.ExecuteScalar());
    }
    static (List<FxStored> Rows,Dictionary<Guid,ManualTransferEvidence> Live,HashSet<Guid> Used,Dictionary<(DateOnly,DateOnly),Guid> Windows,FxReviewCursor Head)
    FxScan(SqliteConnection db,SqliteTransaction tx,string owner,string code,string ledger,NativePreview original,bool requireUniqueOperations)
    {
        // SQLite's non-STRICT v1 tables can contain REAL 2.1 in an INTEGER column.
        // Read the DB storage classes before any GetInt32/provider conversion. Include
        // BLOB aliases of the exact caller keys, without listing other owners or codes.
        // CAST(... AS BLOB) reflects the DB encoding; a malformed byte key may
        // have been imported in another encoding. It must not hide a scope from
        // inspection, create-only registration or idempotent replay. Bind both
        // original strings and their three exact, BOM-free byte representations.
        const string scope="customer IN ($u,CAST($u AS BLOB),$u8,$ule,$ube) AND code IN ($c,CAST($c AS BLOB),$c8,$cle,$cbe)";
        const string common="typeof(customer)<>'text' OR typeof(code)<>'text' OR typeof(revision)<>'integer' OR revision NOT BETWEEN 1 AND 128 OR typeof(digest)<>'text'";
        using var types=FxCmd(db,tx,"SELECT EXISTS(SELECT 1 FROM fx_review_head_v1 WHERE "+scope+" AND ("+common+" OR typeof(ledger)<>'text')) OR EXISTS(SELECT 1 FROM fx_review_log_v1 WHERE "+scope+" AND ("+common+" OR typeof(operation)<>'text' OR typeof(body)<>'blob'))",("$u",owner),("$c",code),
            ("$u8",Encoding.UTF8.GetBytes(owner)),("$ule",Encoding.Unicode.GetBytes(owner)),("$ube",Encoding.BigEndianUnicode.GetBytes(owner)),
            ("$c8",Encoding.UTF8.GetBytes(code)),("$cle",Encoding.Unicode.GetBytes(code)),("$cbe",Encoding.BigEndianUnicode.GetBytes(code)));
        FxNeed(Convert.ToInt32(types.ExecuteScalar())==0,"移管履歴の保存型または連番が不正です。");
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
        // A foreign BLOB alias can coexist with a historical TEXT operation
        // under the SQLite UNIQUE constraint. Before issuing a receipt/edit
        // pin or a new append, check all selected operations, even cancelled.
        // The scoped data reader is closed; every lookup uses this snapshot.
        if(requireUniqueOperations)
            foreach(var stored in list)
                FxNeed(FxOperationMultiplicity(db,tx,stored.Request.OperationId.ToString("D"))==1,
                    "保存済みの操作IDが別の台帳または保存型と重複しています。履歴確認・更新を保留します。");
        // Historical documents remain immutable; only active originals are re-
        // adjudicated as a set. Superseded evidence must never be used for filing.
        FxValidateActive(live,original,code);
        return(list,live,used,windows,cursor);
    }
    // Unlike File.Exists, permission or sharing failures must never mean "safe to create".
    static bool FxTryAttributes(string file,out FileAttributes attributes)
    {
        try{attributes=File.GetAttributes(file);return true;}
        catch(FileNotFoundException){attributes=default;return false;}
        catch(DirectoryNotFoundException){attributes=default;return false;}
    }
    // No implicit WorkStore.List/Open, schema creation, global customer list,
    // WAL recovery, read of another customer's journal, or grant to edit.
    public FxReviewProbeResult ProbeFxReview(string owner,string code,NativePreview original,bool sourceRechecked,FxReviewCursor? knownHead=null)=>
        FxProbe(owner,code,original,sourceRechecked,knownHead,false,out _,out _);
    public FxReviewProbeResult InspectFxReviewForEdit(string owner,string code,NativePreview original,bool sourceRechecked,FxReviewCursor? knownHead,
        out FxReviewState? state,out FxReviewEditLease? lease)=>
        FxProbe(owner,code,original,sourceRechecked,knownHead,true,out state,out lease);
    FxReviewProbeResult FxProbe(string owner,string code,NativePreview original,bool sourceRechecked,FxReviewCursor? knownHead,bool forEdit,
        out FxReviewState? state,out FxReviewEditLease? lease)
    {
        state=null;lease=null;FileStream? retained=null;
        static FxReviewProbeResult Invalid()=>new(FxReviewProbeStatus.Invalid);
        FxReviewProbeResult Missing(FxReviewProbeStatus status)=>knownHead==null?new(status):Invalid();
        try
        {
            if(forEdit&&!OperatingSystem.IsWindows()||memoryConnectionString!=null||!sourceRechecked||!FxText(owner,80)||!FxText(code,80)||
                !ManualTransferDraftBook.VisibleForeignId(owner)||!ManualTransferDraftBook.VisibleForeignId(code)||original==null||
                knownHead!=null&&(knownHead.Revision is <1 or >FxLimit||knownHead.Digest?.Length!=64||
                !knownHead.Digest.All(ch=>ch is >= '0' and <= '9' or >= 'A' and <= 'F')))return Invalid();
            // NativePreview does not prove the customer's identity. The caller must
            // verify the local original's owner; when a journal exists its stored
            // first/revision frames independently bind owner+code+ledger fingerprint.
            var fingerprint=FxLedger(owner,code,original,true,out var copy);
            var sec=copy.Securities.Where(s=>s.Code==code).Take(2).ToArray();
            if(!copy.CheckComplete||copy.CheckIssues.Count!=0||sec.Length!=1||!copy.Checks.Any(s=>s.Code==code)||
                copy.Checks.Any(x=>!x.Matches)||copy.Rows.Count(r=>r.Code==code)!=sec[0].TradeCount||
                copy.Holdings.Where(h=>h.Code==code).Select(h=>h.Date).Distinct().Take(2).Count()!=2)return Invalid();
            // No network/reparse destinations. A file lock, an unreadable item or a
            // potential journal is an indeterminate state, never a new empty store.
            if(OperatingSystem.IsWindows()&&(path.StartsWith(@"\\",StringComparison.Ordinal)||
                new DriveInfo(Path.GetPathRoot(path)!).DriveType!=DriveType.Fixed))return Invalid();
            var parents=new Stack<DirectoryInfo>();
            for(var d=new FileInfo(path).Directory;d!=null;d=d.Parent)parents.Push(d);
            foreach(var d in parents)
            {
                if(!FxTryAttributes(d.FullName,out var at))return d.Parent==null?Invalid():Missing(FxReviewProbeStatus.Uninitialized);
                if((at&FileAttributes.ReparsePoint)!=0||(at&FileAttributes.Directory)==0)return Invalid();
            }
            foreach(var tail in new[]{"-wal","-shm","-journal"})
                if(FxTryAttributes(path+tail,out _))return Invalid();
            if(!FxTryAttributes(path,out var attr))return Missing(FxReviewProbeStatus.Uninitialized);
            if((attr&(FileAttributes.Directory|FileAttributes.ReparsePoint))!=0)return Invalid();
            // Refuse WAL and hot rollback journals rather than opening or recovering
            // them. On Windows this file handle denies concurrent write/delete handles.
            using var guard=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.Read,128);
            Span<byte> header=stackalloc byte[100];guard.ReadExactly(header);
            if(!header[..16].SequenceEqual("SQLite format 3\0"u8)||header[18]!=1||header[19]!=1)return Invalid();
            foreach(var tail in new[]{"-wal","-shm","-journal"})if(FxTryAttributes(path+tail,out _))return Invalid();
            if(forEdit)retained=new FileStream(path,FileMode.Open,FileAccess.Read,FileShare.ReadWrite,128);
            using var db=FxOpen(false);using var tx=db.BeginTransaction(deferred:true);
            bool schema=FxSchema(db,tx,false,allowNoJournal:true);
            var s=schema?FxScan(db,tx,owner,code,fingerprint,copy,requireUniqueOperations:true):default;
            if(!schema||s.Head==FxReviewCursor.Empty)
            {
                if(knownHead!=null)return Invalid();
                tx.Commit();
                if(forEdit){lease=new(this,owner,code,fingerprint,FxReviewCursor.Empty,retained!);retained=null;}
                return new(FxReviewProbeStatus.MissingScope);
            }
            if(knownHead!=null&&s.Head!=knownHead)return Invalid();
            tx.Commit();
            var status=s.Live.Count==0?FxReviewProbeStatus.ValidEmpty:FxReviewProbeStatus.ValidActive;
            if(knownHead==null)return new(status); // a discovered DB cannot supply its own approval pin
            if(forEdit)
            {
                state=new(s.Head,new System.Collections.ObjectModel.ReadOnlyDictionary<Guid,ManualTransferEvidence>(s.Live));
                lease=new(this,owner,code,fingerprint,s.Head,retained!);retained=null;
            }
            return new(status,s.Head,s.Live.Count);
        }
        // An unrecognized/malformed or locked store is never presented as missing.
        // Do not put file names, material, amounts, source IDs or provider messages in UI/logs.
        catch(Exception ex) when(ex is IOException or UnauthorizedAccessException or System.Security.SecurityException or
            InvalidDataException or SqliteException or JsonException or ArgumentException or InvalidOperationException or
            FormatException or InvalidCastException or OverflowException or NotSupportedException or NullReferenceException)
        {
            // No authority/data may escape even if transaction/connection disposal
            // faults after assigning the provisional out values.
            lease?.Dispose();lease=null;state=null;return Invalid();
        }
        finally{retained?.Dispose();}
    }
    // Explicit local observation retained for compatibility. The projection
    // is not independently verified receipt, calculation or edit authority.
    public FxReviewState RestoreFxReview(string owner,string code,NativePreview original,bool sourceRechecked,FxReviewCursor? knownHead=null)=>
        RestoreFxCore(owner,code,original,sourceRechecked,knownHead,requireUniqueOperations:false);

    // Calculation entry points use the same historical operation uniqueness
    // boundary as Probe and Append, with an externally supplied fixed head.
    internal FxReviewState RestoreFxReviewForReference(string owner,string code,NativePreview original,bool sourceRechecked,FxReviewCursor knownHead)
    {
        FxNeed(knownHead!=null&&knownHead.Revision>0,"外部確認済みの履歴版が必要です。");
        return RestoreFxCore(owner,code,original,sourceRechecked,knownHead,requireUniqueOperations:true);
    }
    FxReviewState RestoreFxCore(string owner,string code,NativePreview original,bool sourceRechecked,FxReviewCursor? knownHead,bool requireUniqueOperations)
    {
        var hash=FxLedger(owner,code,original,sourceRechecked,out var copy);
        using var db=FxOpen(false);using var tx=db.BeginTransaction(deferred:true);FxSchema(db,tx,false);
        var s=FxScan(db,tx,owner,code,hash,copy,requireUniqueOperations);
        FxNeed(s.Head!=FxReviewCursor.Empty&&(knownHead==null||s.Head==knownHead),"対象の移管履歴が見つからないか、指定した固定履歴と異なります。");
        tx.Commit();return new(s.Head,new System.Collections.ObjectModel.ReadOnlyDictionary<Guid,ManualTransferEvidence>(s.Live));
    }
    // Produces an *expected*, uncommitted recovery cursor for an explicit user
    // operation. It never reads/writes the DB and cannot say the request was accepted.
    public static FxReviewCursor PreviewFxReviewCursor(string owner,string code,NativePreview original,FxReviewRequest request,bool sourceRechecked)
    {
        var ledger=FxLedger(owner,code,original,sourceRechecked,out _);
        FxNeed(request!=null&&request.OperationId!=Guid.Empty&&request.TransferId!=Guid.Empty&&
            request.Previous!=null&&request.Previous.Revision is >=0 and <FxLimit&&FxReason(request.Reason),"照合可能な操作情報が必要です。");
        var body=FxEncode(new FxFrame(1,owner,code,ledger,request!));
        FxNeed(body.Length<=FxMaxBody,"移管の根拠情報が上限を超えています。");
        return new(request!.Previous.Revision+1,FxHash(body));
    }
    public FxReviewReceipt AppendFxReview(string owner,string code,NativePreview original,FxReviewRequest request,bool originalChecked,bool noOtherUnexplainedMovement)=>
        AppendFxReview(owner,code,original,request,originalChecked,noOtherUnexplainedMovement,null);
    public FxReviewReceipt AppendFxReview(string owner,string code,NativePreview original,FxReviewRequest request,bool originalChecked,bool noOtherUnexplainedMovement,FxReviewCursor? expectedOperation)
    {
        bool commitEntered=false;
        var hash=FxLedger(owner,code,original,originalChecked&&noOtherUnexplainedMovement,out var copy);
        return AppendFxCore(owner,code,hash,copy,request,expectedOperation,ref commitEntered);
    }
    // Only product validation failures known to precede COMMIT are classified
    // as definite rejection. Provider/IO/commit/reopen ambiguity propagates.
    public FxReviewWriteResult AppendPinnedFxReview(FxReviewEditLease? lease,string owner,string code,NativePreview original,
        FxReviewRequest request,FxReviewCursor expectedOperation,bool sourceChecked,bool noOtherMovement)
    {
        bool entered=false;
        try{
            FxNeed(lease!=null&&request!=null,"固定した操作対象と一致しません。");
            lock(lease!.SyncRoot)
            {
                // Pin the same immutable capture used for both verification
                // and replay. The caller's IReadOnlyList backing storage may
                // change between serializations even within the lease monitor.
                var fingerprint=FxLedger(owner,code,original,sourceChecked&&noOtherMovement,out var copy);
                FxNeed(lease.Open&&ReferenceEquals(lease.Store,this)&&lease.Owner==owner&&lease.Code==code&&
                    lease.Source==fingerprint&&lease.Previous==request!.Previous&&expectedOperation!=null,"固定した操作対象と一致しません。");
                return new(false,AppendFxCore(owner,code,fingerprint,copy,request!,expectedOperation,ref entered));
            }
        }
        catch(InvalidDataException) when(!entered){return new(true,null);}
    }
    FxReviewReceipt AppendFxCore(string owner,string code,string hash,NativePreview copy,FxReviewRequest request,
        FxReviewCursor? expectedOperation,ref bool commitEntered)
    {
        // Both hash and replay data come from the single FxLedger capture in
        // the corresponding public entry point, never the caller's live list.
        FxNeed(request!=null&&request.Previous!=null,"操作内容と既知の末尾履歴が必要です。");
        var bytes=FxEncode(new FxFrame(1,owner,code,hash,request!));FxNeed(bytes.Length<=FxMaxBody,"移管の根拠情報が上限を超えています。");
        var digest=FxHash(bytes);var op=request!.OperationId.ToString("D");
        FxNeed(expectedOperation==null||expectedOperation.Digest==digest&&expectedOperation.Revision==request.Previous.Revision+1,
            "確認時と原本・内容・予定固定版が異なります。書込みを開始しません。");
        using var db=FxOpen(true);using var tx=db.BeginTransaction(deferred:false);FxSchema(db,tx,request.Previous==FxReviewCursor.Empty);
        var s=FxScan(db,tx,owner,code,hash,copy,requireUniqueOperations:true);
        var prior=s.Rows.FirstOrDefault(x=>x.Request.OperationId==request.OperationId);
        // TEXT and BLOB are distinct even under a UNIQUE constraint in SQLite.
        // Refuse the exact persisted D-format operation ID also when a peer scope
        // retained its bytes (UTF-8/UTF-16 without BOM). Probe only the UNIQUE
        // operation index: no other customer's body, amounts or sources are read.
        // Perform this check even on a replay; two physical aliases cannot yield
        // an unambiguous receipt. Do not rewrite or normalize any previous row.
        FxNeed(FxOperationMultiplicity(db,tx,op)==(prior==null?0:1),"同じ操作IDが別の台帳または保存型ですでに使用されています。");
        if(prior!=null){
            FxNeed(prior.Cursor.Digest==digest,"同じ操作IDで別内容を上書きできません。");
            commitEntered=true;tx.Commit();return new(prior.Cursor,s.Head,true);
        }
        FxNeed(request.Previous==s.Head&&s.Head.Revision<FxLimit,"最新の履歴を再読込してください。");
        FxCheckNewEvidenceLocators(request.Evidence,copy,code);
        FxChange(s.Live,s.Used,s.Windows,s.Rows.FirstOrDefault()?.Request.Evidence?.Basis,request,owner,code);FxValidateActive(s.Live,copy,code);
        var next=new FxReviewCursor(s.Head.Revision+1,digest);
        using var row=FxCmd(db,tx,"INSERT INTO fx_review_log_v1(customer,code,revision,operation,body,digest) VALUES($u,$c,$r,$o,$b,$d)",("$u",owner),("$c",code),("$r",next.Revision),("$o",op),("$b",bytes),("$d",digest));
        row.ExecuteNonQuery();
        using var head=FxCmd(db,tx,
            "INSERT INTO fx_review_head_v1(customer,code,ledger,revision,digest) VALUES($u,$c,$l,$r,$d) ON CONFLICT(customer,code) DO UPDATE SET revision=excluded.revision,digest=excluded.digest WHERE fx_review_head_v1.ledger=$l AND fx_review_head_v1.revision=$pr AND fx_review_head_v1.digest=$pd",
            ("$u",owner),("$c",code),("$l",hash),("$r",next.Revision),("$d",digest),("$pr",s.Head.Revision),("$pd",s.Head.Digest));
        FxNeed(head.ExecuteNonQuery()==1,"他の操作が先に保存されました。");
        commitEntered=true;tx.Commit();return new(next,next,false);
    }
}
