using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Microsoft.Data.Sqlite;

static class StoredPayloadDuplicateFixture
{
    // Only called against the existing synthetic fixture database paths.
    public static void Run(string path,string table,Guid id,string nestedProperty,string nestedMember,Func<object> load)
    {
        if(table is not ("work" or "external_work" or "internal_work" or "special_annual"))
            throw new ArgumentException(nameof(table));
        using var db=new SqliteConnection(new SqliteConnectionStringBuilder{DataSource=path,Pooling=false}.ToString());
        db.Open();
        using var read=db.CreateCommand();
        read.CommandText=$"SELECT payload,digest FROM {table} WHERE id=$id";
        read.Parameters.AddWithValue("$id",id.ToString("D"));
        byte[] original;string digest;
        using(var reader=read.ExecuteReader())
        {
            if(!reader.Read())throw new Exception("fixture payload missing");
            original=(byte[])reader.GetValue(0);digest=reader.GetString(1);
        }
        if(Convert.ToHexString(SHA256.HashData(original))!=digest)
            throw new Exception("fixture digest invalid");
        var text=Encoding.UTF8.GetString(original);
        using var doc=JsonDocument.Parse(original);
        var node=doc.RootElement.GetProperty(nestedProperty);
        var member=node.GetProperty(nestedMember);
        var nodeText=node.GetRawText();
        var nestedDuplicate="{"+JsonSerializer.Serialize(nestedMember)+":"+member.GetRawText()+","+nodeText[1..];
        int at=text.IndexOf(nodeText,StringComparison.Ordinal);
        if(at<0||text.IndexOf(nodeText,at+nodeText.Length,StringComparison.Ordinal)>=0)throw new Exception("nested fixture not unique");
        var nested=text[..at]+nestedDuplicate+text[(at+nodeText.Length)..];
        var cases=new[]{
            "{\"Version\":-999,"+text[1..],
            "{\"\\u0056ersion\":-999,"+text[1..],
            nested
        };
        void Write(byte[] data,string hash)
        {
            using var cmd=db.CreateCommand();
            cmd.CommandText=$"UPDATE {table} SET payload=$data,digest=$digest WHERE id=$id";
            cmd.Parameters.Add("$data",SqliteType.Blob).Value=data;
            cmd.Parameters.AddWithValue("$digest",hash);cmd.Parameters.AddWithValue("$id",id.ToString("D"));
            if(cmd.ExecuteNonQuery()!=1)throw new Exception("fixture update count");
        }
        _=load();
        try
        {
            foreach(var variant in cases)
            {
                var bytes=Encoding.UTF8.GetBytes(variant);
                Write(bytes,Convert.ToHexString(SHA256.HashData(bytes)));
                bool rejected=false;
                try{_=load();}catch(InvalidDataException ex) when(ex.InnerException is JsonException){rejected=true;}
                if(!rejected)throw new Exception("duplicate mapped value was not rejected during JSON deserialization");
            }
        }
        finally{Write(original,digest);}
        _=load();
        Console.WriteLine("PASS stored "+table+" duplicate root, escaped root and nested mapped properties; valid original restored");
    }
}
