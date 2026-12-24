using System.Collections.Frozen;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
namespace Mmf.Core;

// A saved local request ZIP is the reference, not data asserted by the AI.
public sealed class RequestReference
{
    public Guid Id { get; }
    public IReadOnlySet<string> SourcePaths { get; }
    RequestReference(Guid id,HashSet<string> paths){Id=id;SourcePaths=paths.ToFrozenSet(StringComparer.Ordinal);}
    public static RequestReference Read(string path)
    {
        static void Need(bool ok,string message){if(!ok)throw new InvalidDataException(message);}
        using var file=File.Open(path,FileMode.Open,FileAccess.Read,FileShare.Read);
        Need(file.Length>0 && file.Length<=220_000_000,"依頼ZIPのサイズが不正です。");
        using var zip=new ZipArchive(file,ZipArchiveMode.Read);
        Need(zip.Entries.Count<=110 && zip.Entries.Select(x=>x.FullName).Distinct(StringComparer.OrdinalIgnoreCase).Count()==zip.Entries.Count,"依頼ZIPの項目が重複または上限超過です。");
        var manifest=zip.GetEntry("request.json");
        Need(manifest!=null && manifest.Length>0 && manifest.Length<=2_000_000,"依頼情報がありません。");
        using var stream=manifest!.Open();
        // Read only the declared, bounded manifest length. Never let malformed
        // compressed content grow an unbounded JSON buffer.
        var json=new byte[(int)manifest.Length];int offset=0;
        while(offset<json.Length)
        {
            int got=stream.Read(json,offset,json.Length-offset);
            Need(got>0,"依頼情報の展開サイズが不正です。");offset+=got;
        }
        Need(stream.ReadByte()==-1,"依頼情報の展開サイズが不正です。");
        // Keep the original stream parser behavior (including optional UTF-8 BOM).
        using var bounded=new MemoryStream(json,writable:false);
        using var doc=JsonDocument.Parse(bounded);
        var root=doc.RootElement;
        static void UniqueObject(JsonElement value)
        {
            var names=new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Need(value.ValueKind==JsonValueKind.Object && value.EnumerateObject().All(x=>names.Add(x.Name)),
                "依頼情報の項目が重複または不正です。");
        }
        UniqueObject(root);
        Need(root.GetProperty("schema_id").GetString()==LedgerExchange.SchemaId && root.GetProperty("schema_version").GetString()==LedgerExchange.Version,"依頼規格が一致しません。");
        string? requestId=root.GetProperty("request_id").GetString();
        // TryParseExact itself permits whitespace around a GUID. Require
        // all 36 original characters, then parse without normalization.
        Need(requestId?.Length==36,"依頼IDが不正です。");
        Need(Guid.TryParseExact(requestId,"D",out var id) && id!=Guid.Empty,"依頼IDが不正です。");
        var entries=root.GetProperty("sources");
        Need(entries.ValueKind==JsonValueKind.Array && entries.GetArrayLength() is >0 and <=100,"依頼原本件数が不正です。");
        var paths=new HashSet<string>(StringComparer.Ordinal);long total=0;
        foreach(var row in entries.EnumerateArray())
        {
            UniqueObject(row);
            var name=row.GetProperty("archive_path").GetString()??"";
            var hash=row.GetProperty("sha256").GetString()??"";
            var size=row.GetProperty("bytes").GetInt64();
            Need(Regex.IsMatch(name,@"\Asources/[0-9]{4}\.(pdf|xlsx|xls|csv|png|jpg|jpeg)\z") && paths.Add(name),"依頼原本の識別情報が不正です。");
            Need(size>0 && size<=100_000_000 && total+size<=200_000_000 && Regex.IsMatch(hash,@"\A[A-F0-9]{64}\z"),"依頼原本の容量・ハッシュが不正です。");
            total+=size;
            var item=zip.GetEntry(name);
            Need(item!=null && item.Length==size,"依頼ZIP内の原本が不足または改変されています。");
            using var src=item!.Open();
            using var digest=IncrementalHash.CreateHash(HashAlgorithmName.SHA256);
            var buffer=new byte[8192]; long count=0; int n;
            while((n=src.Read(buffer,0,buffer.Length))>0)
            {
                count+=n; Need(count<=size,"依頼原本の展開サイズが不正です。");
                digest.AppendData(buffer,0,n);
            }
            Need(count==size && Convert.ToHexString(digest.GetHashAndReset())==hash,"依頼ZIP内の原本ハッシュが一致しません。");
        }
        Need(zip.Entries.Where(x=>x.FullName.StartsWith("sources/",StringComparison.OrdinalIgnoreCase)).Select(x=>x.FullName).ToHashSet(StringComparer.Ordinal).SetEquals(paths),"依頼ZIPに未登録の原本があります。");
        return new(id,paths);
    }
}
