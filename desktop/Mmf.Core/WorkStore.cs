using Microsoft.Data.Sqlite;
using System.Security.Cryptography;
using System.Text.Json;
using System.Globalization;
using System.Text;
namespace Mmf.Core;

public record StoredOpening(AccountKey Key,Opening Value);
public record StoredOverride(string Source,int Row,FxOverride Value);
public record WorkSnapshot(int Version,string CustomerCode,Preview Preview,DateOnly Start,DateOnly End,
    SecurityKey[] Keys,StoredOpening[] Openings,FxQuote[] Quotes,StoredOverride[] Overrides,ReferenceResult Result)
{
    public const int CurrentVersion=1;
    public Guid? PreviousWorkId {get;init;}
    public StoredBasis[] BasisComparisons {get;init;}=[];
    public BasisCarry[] BasisCarryOpenings {get;init;}=[];
    public OpeningEvidenceEntry[] OpeningEvidence {get;init;}=[];
    public WorkSnapshot WithOpeningEvidence(IEnumerable<OpeningEvidenceEntry> entries)
    {
        var snapshot=this with {OpeningEvidence=entries.ToArray()};
        _=snapshot.Replay();return snapshot;
    }
    void VerifyOpeningEvidence()
    {
        if(OpeningEvidence==null)throw new InvalidDataException("期首資料の保存規格が不正です。");
        if(OpeningEvidence.Length==0)return;
        var map=OpeningMap();
        if(OpeningEvidence.Length!=map.Count||OpeningEvidence.Select(x=>x.Key).Distinct().Count()!=map.Count||
            OpeningEvidence.Any(x=>!map.TryGetValue(x.Key,out var value)||value!=x.Value||
            string.IsNullOrWhiteSpace(x.Evidence)||x.Evidence!=x.Evidence.Trim()||x.Evidence.Length>500||x.Evidence.Any(char.IsControl)))
            throw new InvalidDataException("期首資料の保存値と計算期首が一致しません。");
    }
    public WorkSnapshot WithCarry(Guid parent,BasisCarry[] carries)
    {
        if(PreviousWorkId!=null||BasisComparisons.Length!=0||BasisCarryOpenings.Length!=0)throw new InvalidDataException("既存履歴の引継ぎ情報は変更できません。");
        var source=Replay();
        var computed=carries.Select(c=>StoredBasis.Calculate(source,c.Key,c.Rule,c.YenCost)).ToArray();
        return this with {PreviousWorkId=parent,BasisCarryOpenings=carries.ToArray(),BasisComparisons=computed};
    }
    public bool CanSetBasis(AccountKey key)=>Result.Accounts.Any(a=>a.Key==key)&&
        (PreviousWorkId==null||(!BasisCarryOpenings.Any(c=>c.Key==key)&&Result.Accounts.Any(a=>a.Key==key&&a.Opening==new Opening(0,0,0))));
    public WorkSnapshot WithBasis(AccountKey key,BasisRule rule,bool confirmed)
    {
        if(!confirmed||Preview.Bond!=null||!CanSetBasis(key))throw new InvalidDataException("商品・口座・単位を確認してください。引継ぎ済み規則や非ゼロ期首の未設定口座は変更できません。");
        var source=Replay();var basis=StoredBasis.Calculate(source,key,rule);
        return this with {BasisComparisons=BasisComparisons.Where(x=>x.Key!=key).Append(basis).ToArray()};
    }
    public static WorkSnapshot Capture(string customer,Preview preview,Selection selection,IReadOnlyDictionary<AccountKey,Opening> openings,
        IEnumerable<FxQuote> quotes,IReadOnlyDictionary<(string Source,int Row),FxOverride> overrides)
    {
        customer=Customer(customer);
        var needed=selection.Trades.Select(t=>(t.Date,t.Currency)).ToHashSet();
        var selectedQuotes=quotes.Where(q=>needed.Contains((q.Date,q.Currency))).Distinct().ToArray();
        var selectedIds=selection.Trades.Select(t=>(t.Source,t.Row)).ToHashSet();
        var selectedOverrides=overrides.Where(x=>selectedIds.Contains(x.Key)).ToDictionary(x=>x.Key,x=>x.Value);
        var result=ReferenceCalculation.Run(preview,selection,openings,new FxTable(selectedQuotes),selectedOverrides);
        return new(CurrentVersion,customer,preview,selection.Start,selection.End,selection.Keys.ToArray(),
            openings.Select(x=>new StoredOpening(x.Key,x.Value)).ToArray(),selectedQuotes,
            selectedOverrides.Select(x=>new StoredOverride(x.Key.Source,x.Key.Row,x.Value)).ToArray(),result);
    }
    public static string Customer(string value)
    {
        if(value==null)throw new InvalidDataException("顧客識別コードを1～80文字で入力してください。");
        var code=value.Trim();
        if(code.Length is <1 or >80 || code.Any(char.IsControl))throw new InvalidDataException("顧客識別コードを1～80文字で入力してください。");
        // UTF-16 strings with unpaired surrogates can be replaced during
        // JSON/SQLite conversion. Do not silently save a different code.
        for(int i=0;i<code.Length;i++)
        {
            if(!char.IsSurrogate(code[i]))continue;
            if(!char.IsHighSurrogate(code[i])||i+1>=code.Length||!char.IsLowSurrogate(code[i+1]))
                throw new InvalidDataException("顧客識別コードの文字形式を確認してください。");
            i++;
        }
        return code;
    }
    public Selection Selection()=>Scope.Select(Preview,Start,End,Keys);
    public Dictionary<AccountKey,Opening> OpeningMap()=>Openings.ToDictionary(x=>x.Key,x=>x.Value);
    public Dictionary<(string Source,int Row),FxOverride> OverrideMap()=>Overrides.ToDictionary(x=>(x.Source,x.Row),x=>x.Value);
    public ReferenceResult Replay()
    {
        if(Version!=CurrentVersion || Customer(CustomerCode)!=CustomerCode)
            throw new InvalidDataException("未対応の保存データ規格です。");
        VerifyOpeningEvidence();
        var computed=ReferenceCalculation.Run(Preview,Selection(),OpeningMap(),new FxTable(Quotes),OverrideMap());
        if(!computed.Accounts.SequenceEqual(Result.Accounts) || !computed.Details.SequenceEqual(Result.Details))
            throw new InvalidDataException("保存結果と再計算結果が一致しません。");
        if(BasisComparisons.Length>0 && (Preview.Bond!=null || BasisComparisons.Select(x=>x.Key).Distinct().Count()!=BasisComparisons.Length))
            throw new InvalidDataException("商品別比較履歴の対象または重複を確認してください。");
        if(BasisCarryOpenings.Select(c=>c.Key).Distinct().Count()!=BasisCarryOpenings.Length ||
            (PreviousWorkId==null&&BasisCarryOpenings.Length!=0) ||
            (PreviousWorkId!=null&&!BasisCarryOpenings.Select(c=>c.Key).ToHashSet().IsSubsetOf(BasisComparisons.Select(b=>b.Key))))
            throw new InvalidDataException("商品別引継ぎ情報が不一致です。");
        foreach(var basis in BasisComparisons)
        {
            var carry=BasisCarryOpenings.SingleOrDefault(c=>c.Key==basis.Key);
            if(carry!=null&&(carry.Rule!=basis.Rule||carry.Quantity!=computed.Accounts.Single(a=>a.Key==basis.Key).Opening.Quantity))
                throw new InvalidDataException("商品別引継ぎ数量・規則が不一致です。");
            if(PreviousWorkId!=null&&carry==null&&!computed.Accounts.Any(a=>a.Key==basis.Key&&a.Opening==new Opening(0,0,0)))
                throw new InvalidDataException("新規商品別計算には期首取得費ゼロが必要です。");
            basis.Verify(computed,carry?.YenCost);
        }
        return computed;
    }
}
public record SavedWork(Guid Id,string CustomerCode,string SavedAt,string Start,string End,int Trades);
public sealed partial class WorkStore
{
    // V1 databases are non-STRICT. GetInt32 alone would accept, e.g., a REAL
    // value of 2.75 as 2. Return NULL for malformed headers, never filter out
    // a damaged row or copy arbitrary TEXT/BLOB metadata into managed memory.
    const string StoredTradeCountSql="CASE WHEN typeof(trade_count)='integer' AND trade_count BETWEEN 0 AND 2147483647 THEN trade_count END AS trade_count";
    static int ReadStoredTradeCount(SqliteDataReader reader,int ordinal)
    {
        if(reader.IsDBNull(ordinal))throw new InvalidDataException("保存履歴の取引件数が正しい非負整数ではありません。原本は変更していません。");
        return reader.GetInt32(ordinal);
    }
    // A matching transport digest does not resolve duplicate mapped JSON assignments.
    static readonly JsonSerializerOptions StoredJsonOptions=new(){AllowDuplicateProperties=false};
    const int MaxPayload=40_000_000;
    readonly string path;
    readonly string? memoryConnectionString;
    public WorkStore(string path){this.path=Path.GetFullPath(path);}
    private WorkStore(string name,string memoryConnectionString)
    {
        path=name;this.memoryConnectionString=memoryConnectionString;
    }
    // Exercise the same schema, transactions, digest, payload limits, list,
    // customer filter and replay as the regular file store. The named shared
    // memory database exists only while the nonpooled anchor remains open.
    public static bool VerifyMemoryRoundTrip(WorkSnapshot snapshot)
    {
        if(snapshot.PreviousWorkId!=null)throw new InvalidDataException("単独履歴のメモリ検証です。");
        var name="mmf-audit-"+Guid.NewGuid().ToString("N");
        var cs=new SqliteConnectionStringBuilder{DataSource=name,Mode=SqliteOpenMode.Memory,Cache=SqliteCacheMode.Shared,Pooling=false}.ToString();
        using var anchor=new SqliteConnection(cs);anchor.Open();
        var store=new WorkStore(name,cs);
        if(store.List().Count!=0)return false;
        var saved=store.Save(snapshot);
        var listed=store.List();
        if(listed.Count!=1||listed[0]!=saved)return false;
        var restored=store.Load(saved.Id,snapshot.CustomerCode);
        var replayed=restored.Replay();
        if(restored.CustomerCode!=snapshot.CustomerCode||restored.Start!=snapshot.Start||restored.End!=snapshot.End||
            !restored.Openings.SequenceEqual(snapshot.Openings)||!restored.Quotes.SequenceEqual(snapshot.Quotes)||
            !restored.Overrides.SequenceEqual(snapshot.Overrides)||
            !replayed.Accounts.SequenceEqual(snapshot.Result.Accounts)||!replayed.Details.SequenceEqual(snapshot.Result.Details))return false;
        var wrong=snapshot.CustomerCode=="LOCAL-AUDIT-OTHER"?"LOCAL-AUDIT-OTHER-2":"LOCAL-AUDIT-OTHER";
        try{_=store.Load(saved.Id,wrong);return false;}
        catch(InvalidDataException){return true;}
    }
    public static string DefaultPath=>Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),"MmfDesktop","work-v1.sqlite");
    // A version number is not evidence of a WorkStore database. Before
    // initializing missing optional tables, recognize the same canonical
    // base DDL used by the existing Manual FX evidence store. Older genuine
    // v1 databases may have only work; present optional tables must be valid.
    static void RequireExistingWorkSchema(SqliteConnection db,SqliteTransaction tx)
    {
        const string root="(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)";
        const string external="(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, security TEXT NOT NULL, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)";
        const string annual="(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, end_day TEXT NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL)";
        var expected=new Dictionary<string,string>(StringComparer.Ordinal)
            {{"work",root},{"internal_work",root},{"external_work",external},{"special_annual",annual}};
        using var cmd=db.CreateCommand();cmd.Transaction=tx;
        cmd.CommandText="SELECT type,name,sql FROM sqlite_schema WHERE name COLLATE NOCASE IN ('work','internal_work','external_work','special_annual')";
        using var r=cmd.ExecuteReader();
        while(r.Read())
        {
            var name=r.GetString(1);
            if(r.GetString(0)!="table"||!expected.Remove(name,out var ddl)||r.IsDBNull(2)||
                r.GetString(2)!="CREATE TABLE "+name+ddl)
                throw new InvalidDataException("既存作業DBの保存構造が一致しません。変更していません。");
        }
        if(expected.ContainsKey("work"))throw new InvalidDataException("既存作業DBの基礎テーブルがありません。変更していません。");
        r.Close();
        // These four index names belong to WorkStore. A lookalike or
        // wrong owner can silently satisfy CREATE INDEX IF NOT EXISTS.
        // WorkStore itself defines no triggers on its four data tables.
        // Inspect schema metadata only, before any migration or row write.
        var indexes=new Dictionary<string,string>(StringComparer.Ordinal)
            {{"work_customer","work"},{"internal_work_customer","internal_work"},{"external_work_customer","external_work"},{"special_annual_customer","special_annual"}};
        cmd.CommandText="SELECT type,name,tbl_name,sql FROM sqlite_schema WHERE name COLLATE NOCASE IN ('work_customer','internal_work_customer','external_work_customer','special_annual_customer') OR (type='trigger' AND tbl_name COLLATE NOCASE IN ('work','internal_work','external_work','special_annual'))";
        using var objects=cmd.ExecuteReader();
        while(objects.Read())
        {
            var name=objects.GetString(1);
            if(objects.GetString(0)!="index"||!indexes.Remove(name,out var owner)||
                objects.GetString(2)!=owner||objects.IsDBNull(3)||
                objects.GetString(3)!="CREATE INDEX "+name+" ON "+owner+"(customer,saved_at)")
                throw new InvalidDataException("既存作業DBの索引または関連トリガーを確認できません。変更していません。");
        }
        objects.Close();
        // A differently named UNIQUE index is also a persistence contract:
        // it can prohibit otherwise valid new histories (e.g. a second save
        // for the same customer). The canonical v1 tables only require a
        // primary key on id. Inspect actual index metadata before migration.
        foreach(var table in new[]{"work","internal_work","external_work","special_annual"})
        {
            cmd.CommandText="PRAGMA main.index_list("+table+")"; // fixed table names
            using var indexRows=cmd.ExecuteReader();
            while(indexRows.Read())
                if(indexRows.GetInt32(2)!=0 && indexRows.GetString(3)!="pk")
                    throw new InvalidDataException("既存作業DBに未対応の一意制約があります。変更していません。");
        }
        // Missing named indexes retain the historical migration behavior.
        // Differently named non-unique indexes and unrelated schema objects
        // remain outside this gate; no general schema authentication is claimed.
    }
    SqliteConnection Open()
    {
        if(memoryConnectionString==null)Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var connection=new SqliteConnection(memoryConnectionString??new SqliteConnectionStringBuilder{DataSource=path,Mode=SqliteOpenMode.ReadWriteCreate,Pooling=false}.ToString());
        try
        {
            connection.Open();
            if(memoryConnectionString!=null)
            {
                using var temp=connection.CreateCommand();temp.CommandText="PRAGMA temp_store=MEMORY";temp.ExecuteNonQuery();
            }
            using var transaction=connection.BeginTransaction();
            using var cmd=connection.CreateCommand();cmd.Transaction=transaction;
            cmd.CommandText="PRAGMA user_version";
            var version=Convert.ToInt32(cmd.ExecuteScalar(),CultureInfo.InvariantCulture);
            if(version==0)
            {
                cmd.CommandText="SELECT count(*) FROM sqlite_master WHERE substr(name,1,7) COLLATE NOCASE<>'sqlite_'";
                if(Convert.ToInt64(cmd.ExecuteScalar(),CultureInfo.InvariantCulture)!=0)throw new InvalidDataException("既存の未知のデータベースを変更しません。");
                cmd.CommandText="CREATE TABLE work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL); CREATE INDEX work_customer ON work(customer,saved_at); PRAGMA user_version=1;";
                cmd.ExecuteNonQuery();
            }
            else if(version!=1)throw new InvalidDataException("未対応の保存データベース規格です。");
            else RequireExistingWorkSchema(connection,transaction);
            cmd.CommandText="CREATE TABLE IF NOT EXISTS external_work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, security TEXT NOT NULL, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL); CREATE INDEX IF NOT EXISTS external_work_customer ON external_work(customer,saved_at);";
            cmd.ExecuteNonQuery();
            cmd.CommandText="CREATE TABLE IF NOT EXISTS internal_work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL); CREATE INDEX IF NOT EXISTS internal_work_customer ON internal_work(customer,saved_at);";
            cmd.ExecuteNonQuery();
            cmd.CommandText="CREATE TABLE IF NOT EXISTS special_annual(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, end_day TEXT NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL); CREATE INDEX IF NOT EXISTS special_annual_customer ON special_annual(customer,saved_at);";
            cmd.ExecuteNonQuery();
            transaction.Commit();
            return connection;
        }
        catch {connection.Dispose();throw;}
    }
    // Capture the caller once; every subsequent validation, persisted metadata and
    // digest must describe the deserialized form of these exact bytes. Callers may
    // own mutable collections even in records. This does not authenticate the
    // original or synchronize multiple writers while the serialization is occurring.
    static (byte[] Payload,T Snapshot) CapturePayload<T>(T value,string capacityMessage) where T:class
    {
        var payload=JsonSerializer.SerializeToUtf8Bytes(value);
        if(payload.Length>MaxPayload)throw new InvalidDataException(capacityMessage);
        try
        {
            var captured=JsonSerializer.Deserialize<T>(payload,StoredJsonOptions)??throw new InvalidDataException("保存データがありません。");
            return (payload,captured);
        }
        catch(JsonException ex){throw new InvalidDataException("保存データを復元できません。",ex);}
    }
    // Compare on the SAME open connection, before and after replay on other
    // connections. data_version is not a persisted revision or a file identity.
    static long WorkDataVersion(SqliteConnection db,SqliteTransaction? tx=null)
    {
        using var cmd=db.CreateCommand();cmd.Transaction=tx;
        cmd.CommandText="PRAGMA data_version";
        return Convert.ToInt64(cmd.ExecuteScalar(),CultureInfo.InvariantCulture);
    }
    static void RequireUnchangedWorkDataVersion(SqliteConnection db,SqliteTransaction tx,long expected)
    {
        if(WorkDataVersion(db,tx)!=expected)
            throw new InvalidDataException("年度引継ぎの確認中に保存DBが変更されました。再読込して確認してください。");
    }
    public SavedWork Save(WorkSnapshot snapshot)
    {
        if(WorkSnapshot.Customer(snapshot.CustomerCode)!=snapshot.CustomerCode)
            throw new InvalidDataException("保存する顧客識別コードが一致しません。");
        var (payload,captured)=CapturePayload(snapshot,"保存データが容量上限を超えています。");
        snapshot=captured;
        _=snapshot.Replay();
        using var db=Open();long? parentRevision=null;
        if(snapshot.PreviousWorkId is Guid parent)
        {
            parentRevision=WorkDataVersion(db);
            AnnualContinuation.Verify(LoadChain(parent,snapshot.CustomerCode,MaxAnnualChain-1),snapshot);
        }
        var item=new SavedWork(Guid.NewGuid(),snapshot.CustomerCode,DateTimeOffset.UtcNow.ToString("O",CultureInfo.InvariantCulture),
            snapshot.Start.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),snapshot.End.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture),snapshot.Result.Details.Count);
        // A concurrent writer could otherwise replace/remove a verified parent
        // between replay and INSERT. Take the write lock first; keep it through
        // the version check and commit. Do not run nested loads under that lock.
        using var tx=db.BeginTransaction(deferred:false);
        if(parentRevision is long revision)RequireUnchangedWorkDataVersion(db,tx,revision);
        using var cmd=db.CreateCommand();cmd.Transaction=tx;
        cmd.CommandText="INSERT INTO work(id,customer,saved_at,start_day,end_day,trade_count,payload,digest) VALUES($id,$customer,$saved,$start,$end,$count,$data,$digest)";
        cmd.Parameters.AddWithValue("$id",item.Id.ToString("D"));
        cmd.Parameters.AddWithValue("$customer",item.CustomerCode);cmd.Parameters.AddWithValue("$saved",item.SavedAt);
        cmd.Parameters.AddWithValue("$start",item.Start);cmd.Parameters.AddWithValue("$end",item.End);cmd.Parameters.AddWithValue("$count",item.Trades);
        cmd.Parameters.Add("$data",SqliteType.Blob).Value=payload;cmd.Parameters.AddWithValue("$digest",Convert.ToHexString(SHA256.HashData(payload)));
        cmd.ExecuteNonQuery();tx.Commit();return item;
    }
    // Non-STRICT V1: return NULL, not an omitted row, on invalid storage. Use
    // ordinal sort keys so SQLite does not sort on an unbounded original value.
    // Customer codes are <=80 UTF-16 code units (<=240 UTF-8 bytes). Security
    // names have no separate V1 character limit: the JSON payload ceiling bounds
    // their UTF-8 bytes, or at most twice that in a UTF-16 database.
    static string StoredListBytes(string column,int maxBytes)=>
        $"CASE WHEN typeof({column})='text' AND octet_length({column})<={maxBytes} THEN CAST({column} AS BLOB) END";
    static string ListPrefix=>StoredListBytes("id",72)+","+StoredListBytes("customer",240)+","+StoredListBytes("saved_at",66);
    static string WorkListProjection=>ListPrefix+","+StoredListBytes("start_day",20)+","+StoredListBytes("end_day",20)+","+StoredTradeCountSql;
    static Encoding HeaderEncoding(SqliteConnection db)
    {
        using var cmd=db.CreateCommand();cmd.CommandText="PRAGMA encoding";
        return (cmd.ExecuteScalar() as string) switch
        {
            "UTF-8"=>new UTF8Encoding(false,true),
            "UTF-16le"=>new UnicodeEncoding(false,false,true),
            "UTF-16be"=>new UnicodeEncoding(true,false,true),
            _=>throw InvalidHeader()
        };
    }
    static InvalidDataException InvalidHeader()=>new("保存履歴一覧の項目形式が不正です。元の保存履歴を確認してください。");
    static string ListedUnicode(SqliteDataReader r,int column,Encoding encoding)
    {
        if(r.IsDBNull(column))throw InvalidHeader();
        try{return encoding.GetString((byte[])r.GetValue(column));}
        catch(DecoderFallbackException ex){throw new InvalidDataException("保存履歴一覧の文字コードが不正です。",ex);}
    }
    static (Guid Id,string Customer,string SavedAt) ReadListPrefix(SqliteDataReader r,Encoding encoding)
    {
        var raw=ListedUnicode(r,0,encoding);var code=ListedUnicode(r,1,encoding);var saved=ListedUnicode(r,2,encoding);
        if(!Guid.TryParseExact(raw,"D",out var id)||id==Guid.Empty||id.ToString("D")!=raw||
            WorkSnapshot.Customer(code)!=code||
            !DateTimeOffset.TryParseExact(saved,"O",CultureInfo.InvariantCulture,DateTimeStyles.None,out var timestamp)||
            timestamp.Offset!=TimeSpan.Zero||timestamp.ToString("O",CultureInfo.InvariantCulture)!=saved)throw InvalidHeader();
        return(id,code,saved);
    }
    static string ReadListDay(SqliteDataReader r,int column,Encoding encoding)
    {
        var raw=ListedUnicode(r,column,encoding);
        if(!DateOnly.TryParseExact(raw,"yyyy-MM-dd",CultureInfo.InvariantCulture,DateTimeStyles.None,out var day)||
            day.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=raw)throw InvalidHeader();
        return raw;
    }
    static SavedWork ReadListWork(SqliteDataReader r,Encoding encoding)
    {
        var h=ReadListPrefix(r,encoding);var start=ReadListDay(r,3,encoding);var end=ReadListDay(r,4,encoding);
        if(string.CompareOrdinal(start,end)>0)throw InvalidHeader();
        return new(h.Id,h.Customer,h.SavedAt,start,end,ReadStoredTradeCount(r,5));
    }
    public IReadOnlyList<SavedWork> List()
    {
        using var db=Open();var encoding=HeaderEncoding(db);using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT "+WorkListProjection+" FROM work ORDER BY 3 DESC,1";
        using var reader=cmd.ExecuteReader();var items=new List<SavedWork>();
        while(reader.Read())items.Add(ReadListWork(reader,encoding));
        return items;
    }
    const int MaxAnnualChain=100;
    public WorkSnapshot Load(Guid id,string customer)=>LoadChain(id,customer,MaxAnnualChain);
    WorkSnapshot LoadChain(Guid id,string customer,int maximum)
    {
        var current=LoadOne(id,customer);var result=current;var seen=new HashSet<Guid>{id};
        while(current.PreviousWorkId is Guid parent)
        {
            if(!seen.Add(parent)||seen.Count>maximum)throw new InvalidDataException("年度引継ぎ履歴が循環または上限超過です。");
            var prior=LoadOne(parent,customer);AnnualContinuation.Verify(prior,current);current=prior;
        }
        return result;
    }
    // SQLite v1 stores non-STRICT columns. Use octet bounds before reading text
    // into managed memory; allow both UTF-8 and UTF-16 DB encodings for the
    // canonical ASCII date/digest text. Reject embedded NUL rather than accepting
    // a prefix through a text API. These checks do not authenticate the DB.
    static string StoredAsciiText(string column,int length)=>
        $"CASE WHEN typeof({column})='text' AND octet_length({column}) BETWEEN {length} AND {length*2} AND length({column})={length} AND instr({column},char(0))=0 THEN {column} END";
    WorkSnapshot LoadOne(Guid id,string customer)
    {
        using var db=Open();using var cmd=db.CreateCommand();
        cmd.CommandText="SELECT customer,"+StoredListBytes("start_day",20)+","+StoredListBytes("end_day",20)+","+StoredTradeCountSql+
            ",CASE WHEN typeof(payload)='blob' AND length(payload) BETWEEN 1 AND $max THEN payload END,"+StoredAsciiText("digest",64)+
            " FROM work WHERE id=$id AND customer=$customer";
        cmd.Parameters.AddWithValue("$id",id.ToString("D"));cmd.Parameters.AddWithValue("$customer",WorkSnapshot.Customer(customer));cmd.Parameters.AddWithValue("$max",MaxPayload);
        using var reader=cmd.ExecuteReader();
        if(!reader.Read())throw new InvalidDataException("指定された顧客・保存履歴が見つかりません。");
        if(reader.IsDBNull(1)||reader.IsDBNull(2)||reader.IsDBNull(4)||reader.IsDBNull(5))
            throw new InvalidDataException("保存履歴の項目形式または容量が不正です。");
        var count=ReadStoredTradeCount(reader,3);
        var bytes=(byte[])reader.GetValue(4);
        if(Convert.ToHexString(SHA256.HashData(bytes))!=reader.GetString(5))throw new InvalidDataException("保存データのハッシュが一致しません。");
        WorkSnapshot snapshot;
        try{snapshot=JsonSerializer.Deserialize<WorkSnapshot>(bytes,StoredJsonOptions)??throw new InvalidDataException("保存データがありません。");}
        catch(JsonException ex){throw new InvalidDataException("保存データを復元できません。",ex);}
        if(snapshot.CustomerCode!=reader.GetString(0) || snapshot.Start.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=reader.GetString(1) ||
            snapshot.End.ToString("yyyy-MM-dd",CultureInfo.InvariantCulture)!=reader.GetString(2) || snapshot.Result.Details.Count!=count)
            throw new InvalidDataException("保存履歴の情報が一致しません。");
        _=snapshot.Replay();return snapshot;
    }
}
