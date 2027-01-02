using Microsoft.Data.Sqlite;
using Mmf.Core;

// Native acceptance fixture; rows are synthetic metadata, not customer records.
static class ListHeaderFixture
{
    public static void Run(string path)
    {
        var store=new WorkStore(path);_=store.List();
        using var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Pooling=false}.ToString());
        db.Open();
        void Sql(string sql)
        {
            using var q=db.CreateCommand();q.CommandText=sql;q.ExecuteNonQuery();
        }
        const string id="'720b8874-4103-46c7-9a5d-bfe222cd890e'";
        const string customer="'試験🙂'";
        const string ts="'2024-02-29T12:13:14.1234567+00:00'";
        const string end="'2024-02-29'";
        foreach(var table in new[]{"work","internal_work","external_work","special_annual"})
        {
            bool period=table!="special_annual",external=table=="external_work";
            var cols="id,customer,saved_at,end_day,payload,digest"+(period?",start_day,trade_count":"")+(external?",security":"");
            var vals=id+","+customer+","+ts+","+end+",x'00','fixture'"+(period?",'2024-01-01',5":"")+(external?",'合成債券'":"");
            Sql($"INSERT INTO {table}({cols}) VALUES({vals})");
            int Count()=>table switch{"work"=>store.List().Count,"internal_work"=>store.ListInternal().Count,
                "external_work"=>store.ListExternal().Count,_=>store.ListSpecialAnnual().Count};
            if(Count()!=1)throw new Exception("valid list header rejected: "+table);
            var cases=new List<(string Field,string Invalid,string Original)>{
                ("id","upper("+id+")",id),("id","'00000000-0000-0000-0000-000000000000'",id),
                ("customer","zeroblob(262144)",customer),("customer","'合成'||char(0)||'hidden'",customer),
                ("customer","' padded '",customer),("id","CAST(x'C0B7323062383837342d343130332d343663372d396135642d626665323232636438393065' AS TEXT)",id),
                ("saved_at","CAST(x'FF' AS TEXT)",ts),("saved_at","'2024-02-30T12:13:14.1234567+00:00'",ts),
                ("end_day","'2024-02-30'",end)};
            if(period)cases.Add(("start_day","'2025-01-01'","'2024-01-01'"));
            if(external)cases.Add(("security","x'4142'","'合成債券'"));
            foreach(var c in cases)
            {
                Sql($"UPDATE {table} SET {c.Field}={c.Invalid}");
                try{_=Count();throw new Exception("malformed header accepted: "+table+"."+c.Field);}
                catch(InvalidDataException){}
                using var v=db.CreateCommand();
                v.CommandText=$"SELECT count(*) FROM {table} WHERE {c.Field} IS ({c.Invalid})";
                if(Convert.ToInt32(v.ExecuteScalar())!=1)throw new Exception("list mutated data");
                Sql($"UPDATE {table} SET {c.Field}={c.Original}");
                if(Count()!=1)throw new Exception("valid restored header rejected");
            }
        }
    }
}
