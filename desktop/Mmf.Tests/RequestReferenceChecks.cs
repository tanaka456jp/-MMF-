using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using Mmf.Core;

internal static class RequestReferenceChecks
{
    internal static void Run(Action<bool,string> check)
    {
        CheckPackageSourceSelection(check);
        var id=Guid.NewGuid();
        const string source="synthetic source only";
        string hash=Convert.ToHexString(SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(source)));
        string prefix=$"{{\"schema_id\":{JsonSerializer.Serialize(LedgerExchange.SchemaId)},\"schema_version\":{JsonSerializer.Serialize(LedgerExchange.Version)},";
        string row=$"{{\"archive_path\":\"sources/0001.csv\",\"original_name\":\"synthetic.csv\",\"sha256\":\"{hash}\",\"bytes\":{source.Length}}}";
        string Normal(string r)=>prefix+$"\"request_id\":\"{id:D}\",\"sources\":[{r}]}}";
        // Use owned random file paths; every package contains only synthetic bytes.
        void WithZip(string manifest,string name,string? second,Action<string> run)
        {
            string p=Path.Combine(Path.GetTempPath(),Guid.NewGuid()+".zip");
            bool owned=false;
            try
            {
                using(var f=new FileStream(p,FileMode.CreateNew,FileAccess.Write,FileShare.None))
                {
                    owned=true;
                    using var z=new ZipArchive(f,ZipArchiveMode.Create);
                    void Write(string n,string text){using var s=z.CreateEntry(n).Open();using var w=new StreamWriter(s,new System.Text.UTF8Encoding(false));w.Write(text);}
                    Write("request.json",manifest);Write(name,source);
                    if(second!=null)Write(second,source);
                }
                run(p);
            }
            finally{if(owned)File.Delete(p);}
        }
        WithZip(Normal(row),"sources/0001.csv",null,p=>{
            var r=RequestReference.Read(p);
            check(r.Id==id&&r.SourcePaths.SetEquals(["sources/0001.csv"]),"request manifest valid exact source");
            check(r.SourcePaths is not HashSet<string>,"request source paths immutable");
        });
        WithZip("\uFEFF"+Normal(row),"sources/0001.csv",null,p=>check(RequestReference.Read(p).Id==id,"request manifest UTF-8 BOM compatibility"));
        void Reject(string manifest,string tag,string name="sources/0001.csv",string? second=null)
        {
            WithZip(manifest,name,second,p=>{
                try{_ = RequestReference.Read(p);}
                catch(InvalidDataException){check(true,tag);return;}
                throw new Exception(tag);
            });
        }
        Reject(prefix+$"\"request_id\":\"{Guid.NewGuid():D}\",\"request_id\":\"{id:D}\",\"sources\":[{row}]}}","duplicate request id");
        Reject(prefix+$"\"REQUEST_ID\":\"{Guid.NewGuid():D}\",\"request_id\":\"{id:D}\",\"sources\":[{row}]}}","case alias request id");
        Reject(Normal(row.Replace("\"archive_path\":","\"archive_path\":\"sources/9999.csv\",\"archive_path\":")),"duplicate archive path");
        Reject(Normal(row.Replace("\"sha256\":","\"sha256\":\""+new string('A',64)+"\",\"sha256\":")),"duplicate source hash");
        Reject(Normal(row),"case alias ZIP member",second:"SOURCES/0001.CSV");
        Reject(Normal(row),"unlisted case alias source",second:"SOURCES/0002.csv");
        Reject(Normal(row).Replace(id.ToString("D"),Guid.Empty.ToString("D")),"empty request identity");
        Reject(Normal(row).Replace(id.ToString("D"),id.ToString("D")+"\\n"),"request id trailing newline");
        Reject(Normal(row).Replace(id.ToString("D")," "+id.ToString("D")),"request id leading space");
        Reject(Normal(row.Replace("0001.csv","0001.csv\\n")),"noncanonical source name","sources/0001.csv\n");
    }
    static void CheckPackageSourceSelection(Action<bool,string> check)
    {
        var root=Directory.CreateTempSubdirectory("mmf-source-selection-");
        try
        {
            string FileAt(string name)=>Path.Combine(root.FullName,name);
            string a=FileAt("source.csv"),alias=FileAt("SOURCE.csv"),other=FileAt("second.csv");
            File.WriteAllText(a,"synthetic original A");
            File.WriteAllText(other,"synthetic original B");
            // On case-sensitive volumes, ensure these are actually different contents.
            if(!File.Exists(alias)) File.WriteAllText(alias,"synthetic separate upper-case original");
            foreach(var selected in new[]{new[]{a,alias},new[]{alias,a}})
            {
                string output=FileAt(Guid.NewGuid()+".zip");
                bool held=false;
                try{LedgerExchange.CreatePackage(output,selected);}
                catch(InvalidDataException ex) when(ex.Message.Contains("大文字・小文字",StringComparison.Ordinal)){held=true;}
                check(held&&!File.Exists(output),"ambiguous source casing held before ZIP publication");
            }
            string normal=FileAt("valid.zip");
            Guid id=LedgerExchange.CreatePackage(normal,[a,a,other]);
            var verified=RequestReference.Read(normal);
            check(verified.Id==id&&verified.SourcePaths.SetEquals(["sources/0001.csv","sources/0002.csv"]),"exact repeat once and second source retained");
            using var zip=ZipFile.OpenRead(normal);
            string Body(string key){using var r=new StreamReader(zip.GetEntry(key)!.Open());return r.ReadToEnd();}
            check(Body("sources/0001.csv")=="synthetic original A"&&Body("sources/0002.csv")=="synthetic original B","both original payloads preserved in order");
        }
        finally{root.Delete(true);}
    }
}
