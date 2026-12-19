using Microsoft.Data.Sqlite;
using System.Globalization;
namespace Mmf.Core;

public static class SqliteRuntime
{
    public static readonly Version MinimumVersion=new(3,53,3);
    public static bool IsSupported(string? text)=>Version.TryParse(text,out var actual)&&actual>=MinimumVersion;
    // An in-memory connection only. Never accesses a customer database.
    public static string Verify()
    {
        using var connection=new SqliteConnection("Data Source=:memory:;Pooling=False");
        connection.Open();
        using var cmd=connection.CreateCommand();
        cmd.CommandText="SELECT sqlite_version()";
        var value=Convert.ToString(cmd.ExecuteScalar(),CultureInfo.InvariantCulture);
        if(!IsSupported(value))throw new InvalidDataException("安全なSQLiteバージョンが必要です。");
        return value!;
    }
}
