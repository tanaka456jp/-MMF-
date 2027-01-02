using Mmf.Core;
using Microsoft.Data.Sqlite;
using System.Collections;
using System.Diagnostics;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text.Json;

// Adversarial synthetic IReadOnlyList: an input owner may supply a different
// enumeration to Replay and to JSON. The mechanism is deterministic fault
// injection (not a race or claim about application ownership/concurrency).
static class WorkStoreCaptureFixture
{
    sealed class SplitView<T>(IReadOnlyList<T> replay,IReadOnlyList<T> capture,Action? captureAction=null):IReadOnlyList<T>
    {
        public int LiveReads {get; private set;}
        public int CaptureReads {get; private set;}
        [MethodImpl(MethodImplOptions.NoInlining)]
        IReadOnlyList<T> View()
        {
            if(new StackTrace().GetFrames().Any(f=>f.GetMethod()?.DeclaringType?.Assembly==typeof(JsonSerializer).Assembly))
            {CaptureReads++;captureAction?.Invoke();return capture;}
            LiveReads++;return replay;
        }
        public int Count=>View().Count;
        public T this[int i]=>View()[i];
        public IEnumerator<T> GetEnumerator()=>View().GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator()=>GetEnumerator();
        public void Reset()=> (LiveReads,CaptureReads)=(0,0);
    }
    static void Check(bool value,string name)
    {if(!value)throw new Exception(name);Console.WriteLine("PASS "+name);}
    static void Reject(Action save,string path,string kind)
    {
        try{save();throw new Exception(kind+": unexpectedly accepted a corrupt captured payload");}
        catch(InvalidDataException){}
        Check(!File.Exists(path),kind+" rejects captured mismatch before creating SQLite");
    }
    static void VerifyBytes(string path,string table,Guid id,byte[] expected,string name)
    {
        // Only constants supplied by these synthetic fixtures select the table.
        using var db=new SqliteConnection(new SqliteConnectionStringBuilder
            {DataSource=path,Mode=SqliteOpenMode.ReadOnly,Pooling=false}.ToString());
        db.Open();using var cmd=db.CreateCommand();
        cmd.CommandText=$"SELECT payload,digest FROM {table} WHERE id=$id";
        cmd.Parameters.AddWithValue("$id",id.ToString("D"));
        using var read=cmd.ExecuteReader();
        Check(read.Read()&&((byte[])read.GetValue(0)).SequenceEqual(expected)&&
            read.GetString(1)==Convert.ToHexString(SHA256.HashData(expected)),name+" persisted exact captured bytes and digest");
    }
    static void WithStore(Action<string> exercise)
    {
        var dir=Path.Combine(Path.GetTempPath(),"mmf-capture-"+Guid.NewGuid());
        try{exercise(Path.Combine(dir,"fixture.sqlite"));}
        finally{if(Directory.Exists(dir))Directory.Delete(dir,true);}
    }
    static readonly string[] InvalidCustomerCodes=["A\uD800","\uDC00A","\uD800\uD800",
        "\uDC00\uD800","A\uDC00B","\uD800","\uDC00"];
    static void CustomerSyntax()
    {
        foreach(var code in InvalidCustomerCodes)
        {
            try{_=WorkSnapshot.Customer(code);throw new Exception("unpaired surrogate accepted");}
            catch(InvalidDataException){}
        }
        foreach(var code in new[]{"合成顧客","A\U0001F600B","\uFFFD","e\u0301","Ａ"})
            Check(WorkSnapshot.Customer(code)==code,"valid Unicode customer code preserves exact spelling");
        Check(WorkSnapshot.Customer("  合成  ")=="合成","existing customer trim retained");
    }
    // A literal reserved sqlite_ prefix is not the SQL LIKE '_' wildcard.
    // These are legal unrelated v0 databases; listing must not initialize them.
    static void UnknownDatabaseNames(string path)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        var cases=new[]{
            "CREATE TABLE sqliteX(value TEXT); INSERT INTO sqliteX VALUES('synthetic');",
            "CREATE TABLE SQLITE9_storage(value TEXT);",
            "CREATE VIEW \"sqlite-legacy\" AS SELECT 1;",
            "CREATE TABLE \"sqliteあ_notes\"(value TEXT);",
            "CREATE TABLE sqliteX(value TEXT); CREATE INDEX sqliteY ON sqliteX(value);",
            "CREATE TABLE sqliteX(value TEXT); CREATE TRIGGER sqliteY AFTER INSERT ON sqliteX BEGIN SELECT 1; END;"
        };
        for(int i=0;i<cases.Length;i++)
        {
            var fixture=Path.Combine(Path.GetDirectoryName(path)!,i+".sqlite");
            using(var db=new SqliteConnection(new SqliteConnectionStringBuilder
                {DataSource=fixture,Pooling=false}.ToString()))
            {
                db.Open();using var cmd=db.CreateCommand();cmd.CommandText=cases[i];cmd.ExecuteNonQuery();
            }
            var before=File.ReadAllBytes(fixture);
            try{_=new WorkStore(fixture).List();throw new Exception("unknown SQLite database accepted");}
            catch(InvalidDataException){}
            Check(File.ReadAllBytes(fixture).SequenceEqual(before),"literal SQLite prefix rejects unknown v0 without changing bytes");
            using var verify=new SqliteConnection(new SqliteConnectionStringBuilder
                {DataSource=fixture,Mode=SqliteOpenMode.ReadOnly,Pooling=false}.ToString());
            verify.Open();using var check=verify.CreateCommand();check.CommandText="PRAGMA user_version";
            Check(Convert.ToInt64(check.ExecuteScalar())==0,"unknown database retains version zero");
        }
        // Actual SQLite internal catalog entries remain compatible with the
        // previous behavior after a scratch AUTOINCREMENT table was dropped.
        using(var db=new SqliteConnection(new SqliteConnectionStringBuilder
            {DataSource=path,Pooling=false}.ToString()))
        {
            db.Open();using var cmd=db.CreateCommand();
            cmd.CommandText="CREATE TABLE scratch(id INTEGER PRIMARY KEY AUTOINCREMENT); DROP TABLE scratch;";
            cmd.ExecuteNonQuery();
        }
        Check(new WorkStore(path).List().Count==0,"SQLite-owned sqlite_sequence only remains compatible");
    }
    static void VersionOneUnknownDatabase(string path)
    {
        Directory.CreateDirectory(Path.GetDirectoryName(path)!);
        const string root="CREATE TABLE work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL); CREATE INDEX work_customer ON work(customer,saved_at);";
        const string external="CREATE TABLE external_work(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, security TEXT NOT NULL, saved_at TEXT NOT NULL, start_day TEXT NOT NULL, end_day TEXT NOT NULL, trade_count INTEGER NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL);";
        var internalDdl=root[..root.IndexOf(" CREATE INDEX",StringComparison.Ordinal)].Replace("CREATE TABLE work(","CREATE TABLE internal_work(",StringComparison.Ordinal);
        const string annual="CREATE TABLE special_annual(id TEXT PRIMARY KEY, customer TEXT NOT NULL COLLATE BINARY, saved_at TEXT NOT NULL, end_day TEXT NOT NULL, payload BLOB NOT NULL, digest TEXT NOT NULL);";
        var bad=new[]{
            "",
            "CREATE TABLE unrelated(value TEXT); INSERT INTO unrelated VALUES('synthetic');",
            external,
            "CREATE TABLE work(customer TEXT,saved_at TEXT);",
            "CREATE VIEW work AS SELECT 1 AS customer;",
            root+"CREATE TABLE external_work(customer TEXT,saved_at TEXT);",
            root+"CREATE TABLE internal_work(customer TEXT,saved_at TEXT);",
            root+"CREATE TABLE special_annual(customer TEXT,saved_at TEXT);",
            root+"CREATE TABLE EXTERNAL_WORK(customer TEXT,saved_at TEXT);",
            root.Replace("ON work(customer,saved_at)","ON work(saved_at,customer)",StringComparison.Ordinal),
            root+"CREATE TABLE unrelated(x TEXT);CREATE INDEX external_work_customer ON unrelated(x);",
            root+external+"CREATE INDEX EXTERNAL_WORK_CUSTOMER ON external_work(customer,saved_at);",
            root+"CREATE TRIGGER inert_work AFTER INSERT ON work BEGIN SELECT 1; END;",
            root+external+"CREATE TRIGGER inert_external AFTER UPDATE ON external_work BEGIN SELECT 1; END;",
            root+"CREATE UNIQUE INDEX extra_customer ON work(customer);",
            root+"CREATE UNIQUE INDEX extra_partial ON work(customer) WHERE customer IS NOT NULL;",
            root+"CREATE UNIQUE INDEX extra_expression ON work(lower(customer));",
            root+external+"CREATE UNIQUE INDEX extra_external ON external_work(customer);",
            root+internalDdl+"CREATE UNIQUE INDEX extra_internal ON internal_work(customer);",
            root+annual+"CREATE UNIQUE INDEX extra_annual ON special_annual(customer,end_day);"
        };
        for(int i=0;i<bad.Length;i++)
        {
            var fixture=Path.Combine(Path.GetDirectoryName(path)!,"unknown-v1-"+i+".sqlite");
            using(var db=new SqliteConnection(new SqliteConnectionStringBuilder
                {DataSource=fixture,Pooling=false}.ToString()))
            {
                db.Open();using var cmd=db.CreateCommand();cmd.CommandText="PRAGMA user_version=1;"+bad[i];cmd.ExecuteNonQuery();
            }
            var before=File.ReadAllBytes(fixture);
            try{_=new WorkStore(fixture).List();throw new Exception("unknown v1 SQLite shape accepted");}
            catch(InvalidDataException){}
            Check(File.ReadAllBytes(fixture).SequenceEqual(before),"unknown v1 database is refused before optional table creation");
        }
        // A genuine root-only historical file and a root with a canonical
        // optional table still receive the same extension migration.
        for(int i=0;i<4;i++)
        {
            var fixture=Path.Combine(Path.GetDirectoryName(path)!,"legacy-v1-"+i+".sqlite");
            using(var db=new SqliteConnection(new SqliteConnectionStringBuilder
                {DataSource=fixture,Pooling=false}.ToString()))
            {
                db.Open();using var cmd=db.CreateCommand();cmd.CommandText=root+(i==1?external:i==2?external+"CREATE INDEX external_work_customer ON external_work(customer,saved_at);CREATE TABLE unrelated(x TEXT);CREATE TRIGGER inert_unrelated AFTER INSERT ON unrelated BEGIN SELECT 1; END;":i==3?"CREATE INDEX custom_read ON work(saved_at) WHERE customer IS NOT NULL;CREATE TABLE unrelated(x TEXT);CREATE UNIQUE INDEX unrelated_unique ON unrelated(x);":"")+"PRAGMA user_version=1;";cmd.ExecuteNonQuery();
            }
            var store=new WorkStore(fixture);
            Check(store.List().Count==0&&store.ListExternal().Count==0&&store.ListInternal().Count==0&&
                store.ListSpecialAnnual().Count==0,"canonical historical v1 remains migratable");
        }
    }
    static void SpecialAnnualPreflight()
    {
        WithStore(path=>
        {
            var store=new WorkStore(path);
            var previous=new SpecialHistoryRef(Guid.NewGuid(),SpecialHistoryKind.Internal);
            var next=new SpecialHistoryRef(Guid.NewGuid(),SpecialHistoryKind.External);
            var invalid=new SpecialHistoryRef(Guid.Empty,SpecialHistoryKind.External);
            var pair=new SpecialAnnualPair(previous,next);
            Reject(()=>store.SaveSpecialAnnual("synthetic",invalid,next),path,"special annual invalid previous");
            Reject(()=>store.SaveSpecialAnnualBatch("synthetic",new[]{pair},false),path,"special annual unconfirmed batch");
            Reject(()=>store.SaveSpecialAnnualBatch("synthetic",new[]{pair,pair},true),path,"special annual duplicate batch");
            Reject(()=>store.SaveSpecialAnnualBatch("synthetic",new[]{pair,
                new SpecialAnnualPair(new SpecialHistoryRef(Guid.NewGuid(),SpecialHistoryKind.Internal),invalid)},true),
                path,"special annual late invalid reference preflight");
        });
    }
    public static void Ordinary(WorkSnapshot original)
    {
        SpecialAnnualPreflight();
        CustomerSyntax();
        WithStore(UnknownDatabaseNames);
        WithStore(VersionOneUnknownDatabase);
        WithStore(path=>
        {
            var store=new WorkStore(path);
            var first=store.Save(original);var second=store.Save(original);
            Check(first.Id!=second.Id&&store.List().Select(x=>x.Id).ToHashSet().SetEquals(new[]{first.Id,second.Id}),
                "ordinary repeated valid saves for the same customer remain independent histories");
        });
        foreach(var code in InvalidCustomerCodes)
            WithStore(path=>Reject(()=>new WorkStore(path).Save(original with {CustomerCode=code}),path,"ordinary malformed customer"));
        WithStore(ListHeaderFixture.Run);
        ReadStorageClasses(original);
        // Old Replay validates the live rows, then captures an empty ledger;
        // its INSERT produces a digest-good record that Load cannot replay.
        var valid=original.Preview.Trades.ToArray();
        var split=new SplitView<Trade>(valid,[]);
        var draft=original with {Preview=original.Preview with {Trades=split}};
        var probe=JsonSerializer.Deserialize<WorkSnapshot>(JsonSerializer.SerializeToUtf8Bytes(draft))!;
        Check(probe.Preview.Trades.Count==0&&split.CaptureReads>0,"ordinary capture mismatch injection reached JSON");
        _=draft.Replay();Check(split.LiveReads>0,"ordinary live Replay sees validated rows");split.Reset();
        WithStore(path=>Reject(()=>new WorkStore(path).Save(draft),path,"ordinary Save"));
        Check(split.CaptureReads>0&&split.LiveReads==0,"ordinary Save never re-reads caller after capture");

        // Inverse split: the captured state is valid even though the live view
        // is no longer usable. The API must persist the validated capture only.
        var reverse=new SplitView<Trade>([],valid);
        var capturedDraft=original with {Preview=original.Preview with {Trades=reverse}};
        var bytes=JsonSerializer.SerializeToUtf8Bytes(original);
        reverse.Reset();
        WithStore(path=>
        {
            var store=new WorkStore(path);
            var item=store.Save(capturedDraft);
            Check(reverse.CaptureReads>0&&reverse.LiveReads==0,"ordinary valid capture uses no live reads");
            Check(store.List().Single()==item&&store.Load(item.Id,original.CustomerCode).Result.Details.SequenceEqual(original.Result.Details),"ordinary captured metadata and replay");
            VerifyBytes(path,"work",item.Id,bytes,"ordinary Save");
        });
    }
    static void ReadStorageClasses(WorkSnapshot original)
    {
        WithStore(path=>
        {
            var store=new WorkStore(path);
            var item=store.Save(original);
            var payload=JsonSerializer.SerializeToUtf8Bytes(original);
            // Read-path validation must retain a damaged row and distinguish it
            // from a genuinely absent/customer-mismatched record without loading
            // an invalid unbounded value into the managed reader.
            using var db=new SqliteConnection(new SqliteConnectionStringBuilder
                {DataSource=path,Pooling=false}.ToString());db.Open();
            var cases=new (string Field,object Invalid,object Restore)[]{
                ("payload","fake\0suffix",payload),
                ("payload","合成",payload),
                ("payload",Array.Empty<byte>(),payload),
                ("payload",new byte[40_000_001],payload),
                ("digest",System.Text.Encoding.ASCII.GetBytes(Convert.ToHexString(SHA256.HashData(payload))),Convert.ToHexString(SHA256.HashData(payload))),
                ("digest",new string('A',4096),Convert.ToHexString(SHA256.HashData(payload))),
                ("digest",new string('A',64)+"\0x",Convert.ToHexString(SHA256.HashData(payload))),
                ("start_day",System.Text.Encoding.ASCII.GetBytes(item.Start),item.Start),
                ("end_day",item.End+"\0x",item.End),
                ("end_day",new string('X',4096),item.End)
            };
            void Update(string field,object value)
            {
                // The tuple's fixed field names are not user-provided SQL.
                using var update=db.CreateCommand();update.CommandText=$"UPDATE work SET {field}=$data WHERE id=$id";
                update.Parameters.AddWithValue("$data",value);update.Parameters.AddWithValue("$id",item.Id.ToString("D"));
                Check(update.ExecuteNonQuery()==1,"mutated one synthetic stored field");
            }
            foreach(var (field,invalid,restore) in cases)
            {
                Update(field,invalid);
                bool held=false;
                try{_=store.Load(item.Id,original.CustomerCode);}
                catch(InvalidDataException ex) when(ex.Message.Contains("項目形式または容量",StringComparison.Ordinal)){held=true;}
                Check(held,"ordinary bounded malformed stored "+field+" explicitly held");
                Update(field,restore);
                Check(store.Load(item.Id,original.CustomerCode).Result.Details.SequenceEqual(original.Result.Details),"ordinary valid restored bytes remain readable");
            }
            Check(store.List().Single()==item,"ordinary malformed read did not delete or replace history");
            try{_=store.Load(Guid.NewGuid(),original.CustomerCode);throw new Exception("unknown history accepted");}
            catch(InvalidDataException ex) when(ex.Message.Contains("見つかりません",StringComparison.Ordinal)){}
        });
    }
    // Provider-level deterministic fixture for the exact private same-
    // connection version gate. No timing-dependent application race or
    // new production test hook is required; Save's existing parent
    // roundtrip below separately exercises the actual call path.
    static void ParentWriteRevision(string path,WorkSnapshot prior)
    {
        var store=new WorkStore(path);var parent=store.Save(prior);
        using var anchor=new SqliteConnection(new SqliteConnectionStringBuilder
            {DataSource=path,Pooling=false}.ToString());anchor.Open();
        var flags=System.Reflection.BindingFlags.Static|System.Reflection.BindingFlags.NonPublic;
        var read=typeof(WorkStore).GetMethod("WorkDataVersion",flags)!;
        var guard=typeof(WorkStore).GetMethod("RequireUnchangedWorkDataVersion",flags)!;
        long Read()=> (long)read.Invoke(null,new object?[]{anchor,null})!;
        long stable=Read();
        Check(store.List().Single()==parent,"ordinary parent inspection uses existing store");
        using(var transaction=anchor.BeginTransaction(deferred:false))
        {
            guard.Invoke(null,new object?[]{anchor,transaction,stable});
            transaction.Rollback();
        }
        long before=Read();
        const string changed="2027-01-01T00:00:00.1234567+00:00";
        using(var peer=new SqliteConnection(new SqliteConnectionStringBuilder
            {DataSource=path,Pooling=false}.ToString()))
        {
            peer.Open();using var edit=peer.CreateCommand();
            edit.CommandText="UPDATE work SET saved_at=$saved WHERE id=$id";
            edit.Parameters.AddWithValue("$id",parent.Id.ToString("D"));
            edit.Parameters.AddWithValue("$saved",changed);
            Check(edit.ExecuteNonQuery()==1,"one synthetic parent changed by independent connection");
        }
        bool held=false;
        using(var transaction=anchor.BeginTransaction(deferred:false))
        {
            try{guard.Invoke(null,new object?[]{anchor,transaction,before});}
            catch(System.Reflection.TargetInvocationException ex) when(ex.InnerException is InvalidDataException)
            {held=true;}
            transaction.Rollback();
        }
        var rows=store.List();
        Check(held&&rows.Count==1&&rows[0].Id==parent.Id&&rows[0].SavedAt==changed,
            "ordinary parent version race gate holds without replacing the peer change or inserting a child");
    }
    public static void Parent(WorkSnapshot prior,WorkSnapshot valid,WorkSnapshot altered)
    {
        WithStore(path=>ParentWriteRevision(path,prior));
        WithStore(path=>
        {
            var store=new WorkStore(path);
            var parent=store.Save(prior);
            // Valid live child; serialization captures an individually replayable
            // child with changed opening basis and matching recomputed results.
            // The parent-boundary check, not Replay alone, must catch this.
            WorkSnapshot Draft()
            {
                var openings=valid.Openings.ToArray();
                var trades=new SplitView<Trade>(valid.Preview.Trades,valid.Preview.Trades,
                    ()=>Array.Copy(altered.Openings,openings,openings.Length));
                return valid with {PreviousWorkId=parent.Id,Openings=openings,
                    Preview=valid.Preview with {Trades=trades},
                    Result=new ReferenceResult(
                        new SplitView<AccountSummary>(valid.Result.Accounts,altered.Result.Accounts),
                        new SplitView<CalculatedTrade>(valid.Result.Details,altered.Result.Details))};
            }
            var probe=Draft();
            _=probe.Replay();AnnualContinuation.Verify(prior,probe);
            var captured=JsonSerializer.Deserialize<WorkSnapshot>(JsonSerializer.SerializeToUtf8Bytes(probe))!;
            _=captured.Replay();
            Check(captured.Openings.SequenceEqual(altered.Openings),"annual capture is independently replayable with altered opening basis");
            try{AnnualContinuation.Verify(prior,captured);throw new Exception("annual altered capture passed parent verification");}
            catch(InvalidDataException){}
            try{_=store.Save(Draft());throw new Exception("annual Save accepted captured opening basis inconsistent with parent");}
            catch(InvalidDataException){}
            Check(store.List().Single()==parent&&store.Load(parent.Id,prior.CustomerCode).Result.Details.SequenceEqual(prior.Result.Details),"annual captured parent mismatch does not change existing history");
            var saved=store.Save(valid with {PreviousWorkId=parent.Id});
            Check(store.Load(saved.Id,prior.CustomerCode).PreviousWorkId==parent.Id&&store.List().Count==2,"annual valid parent and child still roundtrip");
        });
    }
    public static void External(ExternalSnapshot original)
    {
        foreach(var code in InvalidCustomerCodes)
            WithStore(path=>Reject(()=>new WorkStore(path).SaveExternal(original with {CustomerCode=code}),path,"external malformed customer"));
        var valid=original.Preview.Rows.ToArray();
        var split=new SplitView<NativeTrade>(valid,[]);
        var draft=original with {Preview=original.Preview with {Rows=split}};
        var probe=JsonSerializer.Deserialize<ExternalSnapshot>(JsonSerializer.SerializeToUtf8Bytes(draft))!;
        Check(probe.Preview.Rows.Count==0&&split.CaptureReads>0,"external capture mismatch injection reached JSON");
        _=draft.Replay();Check(split.LiveReads>0,"external live Replay sees validated rows");split.Reset();
        WithStore(path=>Reject(()=>new WorkStore(path).SaveExternal(draft),path,"external Save"));
        Check(split.CaptureReads>0&&split.LiveReads==0,"external Save never re-reads caller after capture");

        var reverse=new SplitView<NativeTrade>([],valid);
        var capturedDraft=original with {Preview=original.Preview with {Rows=reverse}};
        var bytes=JsonSerializer.SerializeToUtf8Bytes(original);
        reverse.Reset();
        WithStore(path=>
        {
            var store=new WorkStore(path);
            var item=store.SaveExternal(capturedDraft);
            Check(reverse.CaptureReads>0&&reverse.LiveReads==0,"external valid capture uses no live reads");
            Check(store.ListExternal().Single()==item&&store.LoadExternal(item.Id,original.CustomerCode).Audit.SequenceEqual(original.Audit),"external captured metadata and replay");
            VerifyBytes(path,"external_work",item.Id,bytes,"external Save");
        });
    }
    public static void Internal(InternalSnapshot original)
    {
        foreach(var code in InvalidCustomerCodes)
            WithStore(path=>Reject(()=>new WorkStore(path).SaveInternal(original with {CustomerCode=code}),path,"internal malformed customer"));
        var valid=original.Preview.Rows.ToArray();
        var split=new SplitView<NativeTrade>(valid,[]);
        var draft=original with {Preview=original.Preview with {Rows=split}};
        var probe=JsonSerializer.Deserialize<InternalSnapshot>(JsonSerializer.SerializeToUtf8Bytes(draft))!;
        Check(probe.Preview.Rows.Count==0&&split.CaptureReads>0,"internal capture mismatch injection reached JSON");
        _=draft.Replay();Check(split.LiveReads>0,"internal live Replay sees validated rows");split.Reset();
        WithStore(path=>Reject(()=>new WorkStore(path).SaveInternal(draft),path,"internal Save"));
        Check(split.CaptureReads>0&&split.LiveReads==0,"internal Save never re-reads caller after capture");

        var reverse=new SplitView<NativeTrade>([],valid);
        var capturedDraft=original with {Preview=original.Preview with {Rows=reverse}};
        var bytes=JsonSerializer.SerializeToUtf8Bytes(original);
        reverse.Reset();
        WithStore(path=>
        {
            var store=new WorkStore(path);
            var item=store.SaveInternal(capturedDraft);
            Check(reverse.CaptureReads>0&&reverse.LiveReads==0,"internal valid capture uses no live reads");
            Check(store.ListInternal().Single()==item&&store.LoadInternal(item.Id,original.CustomerCode).Details.SequenceEqual(original.Details),"internal captured metadata and replay");
            VerifyBytes(path,"internal_work",item.Id,bytes,"internal Save");
        });
    }
}
