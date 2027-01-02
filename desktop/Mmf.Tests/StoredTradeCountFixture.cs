using System.Globalization;
using System.Text;
using Microsoft.Data.Sqlite;
using Mmf.Core;

// For the native test harness only. Pass its existing synthetic ordinary,
// external and internal snapshots. No production path, customer or input.
static class StoredTradeCountFixture
{
    public static void Ordinary(WorkSnapshot snap)=>Check("work",snap.CustomerCode,
        s=>{var v=s.Save(snap);return(v.Id,v.Trades);},
        (s,id)=>s.Load(id,snap.CustomerCode),s=>s.List().Single().Trades);
    public static void External(ExternalSnapshot snap)=>Check("external_work",snap.CustomerCode,
        s=>{var v=s.SaveExternal(snap);return(v.Id,v.Trades);},
        (s,id)=>s.LoadExternal(id,snap.CustomerCode),s=>s.ListExternal().Single().Trades);
    public static void Internal(InternalSnapshot snap)=>Check("internal_work",snap.CustomerCode,
        s=>{var v=s.SaveInternal(snap);return(v.Id,v.Trades);},
        (s,id)=>s.LoadInternal(id,snap.CustomerCode),s=>s.ListInternal().Single().Trades);
    static void Hold(Action action)
    {
        try{action();}catch(InvalidDataException e) when(e.Message.Contains("取引件数",StringComparison.Ordinal)){return;}
        throw new Exception("Damaged count must produce a count-specific HOLD; no missing history or coercion.");
    }
    static void Check(string table,string customer,Func<WorkStore,(Guid Id,int Trades)> save,Action<WorkStore,Guid> load,Func<WorkStore,int> list)
    {
        string dir=Path.Combine(Path.GetTempPath(),"mmf-count-"+Guid.NewGuid().ToString("N"));
        string file=Path.Combine(dir,"synthetic.sqlite");
        try
        {
            var s=new WorkStore(file);var (id,n)=save(s);string str=n.ToString(CultureInfo.InvariantCulture);
            if(list(s)!=n)throw new Exception("Initial count");load(s,id);
            void Replace(object v)
            {
                using var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=file,Mode=SqliteOpenMode.ReadWrite,Pooling=false}.ToString());
                db.Open();using var c=db.CreateCommand();
                c.CommandText=$"UPDATE {table} SET trade_count=$v WHERE id=$id AND customer=$u";
                c.Parameters.AddWithValue("$v",v);c.Parameters.AddWithValue("$id",id.ToString("D"));c.Parameters.AddWithValue("$u",customer);
                if(c.ExecuteNonQuery()!=1)throw new Exception("Wrong synthetic row");
            }
            foreach(object bad in new object[]{n+0.5,str+" records",Encoding.ASCII.GetBytes(str),-1L,2147483648L})
            {
                Replace(bad);Hold(()=>{_ =list(s);});Hold(()=>load(s,id));
                Replace(n);if(list(s)!=n)throw new Exception("Valid count was not recovered");load(s,id);
            }
        }
        finally{if(Directory.Exists(dir))Directory.Delete(dir,true);}
    }
}
