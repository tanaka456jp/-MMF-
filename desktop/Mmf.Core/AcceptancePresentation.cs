using System.Globalization;
namespace Mmf.Core;

// Human-readable diagnostic view. The shareable JSON remains unchanged.
public static class AcceptancePresentation
{
    static readonly Dictionary<string,string> Labels=new()
    {
        ["IMPORT"]="台帳取込",["SOURCE_CHECK"]="原本・依頼規格照合",["QUANTITY_CHECK"]="残高数量照合",
        ["ORDINARY_CANDIDATES"]="通常計算候補の有無",["OPENING_QUANTITY_FEASIBILITY"]="口座別期首数量の成立性",
        ["ALL_ACCOUNT_SPLITS_UNIQUE"]="計算候補の口座別期首数量がすべて一意",
        ["JPY_ZERO_OPENING_DRY_RUN"]="円建て・明示期首ゼロの仮計算",["JPY_CATALOG_ZERO_DRY_RUN"]="円建て・銘柄一覧期首ゼロの限定仮計算",
        ["ALL_ORDINARY_CALCULATED"]="全通常取引の計算",["JPY_INDEPENDENT_AVERAGE_ROWS"]="円建て・別計算式による明細検算",
        ["JPY_SNAPSHOT_MEMORY_REPLAY"]="円建て・保存用データ復元",["JPY_REAL_VALUE_EXCEL_MEMORY"]="円建て・実額Excel帳票のメモリ内検証",
        ["JPY_SQLITE_MEMORY_ROUND_TRIP"]="円建て・SQLiteメモリ内保存復元",["REAL_SQLITE_SAVE"]="実ディスクへの顧客DB保存",
        ["ORIGINAL_UNCHANGED"]="原本ファイル不変",["OPENING_AND_AMOUNT_EVIDENCE"]="期首取得費・取引金額の根拠確認",
        ["INDEPENDENT_VALUES_MATCH"]="別資料の取得費・損益との一致",["TAX_ACCEPTANCE"]="税務上の受入",["PRINT_VISUAL"]="実印刷の目視確認",
        ["FX_LEDGER_IMPORT"]="外貨取引候補の取込",["FX_DOWNLOAD_COMPLETED"]="公表為替取得完了",
        ["FX_ANNUAL_FILES"]="必要な年次為替ファイルの読込",["FX_PUBLIC_COVERAGE"]="通常外貨取引の当日公表値充足",
        ["FX_EXACT_DAY_DIRECTION_AMOUNT"]="日付・為替区分・円換算額照合",
        ["FX_EXPLICIT_ZERO_OPENING_DRY_RUN"]="外貨・明示期首ゼロの仮計算",["FX_CATALOG_ZERO_DRY_RUN"]="外貨・銘柄一覧期首ゼロの限定仮計算",["FX_INDEPENDENT_AVERAGE_ROWS"]="外貨・別計算式による明細検算",
        ["FX_SQLITE_MEMORY_ROUND_TRIP"]="外貨・SQLiteメモリ内保存復元",
        ["FX_REAL_VALUE_EXCEL_MEMORY"]="外貨・実額Excel帳票のメモリ内検証",
        ["FX_REAL_SQLITE_SAVE"]="外貨・実ディスクへの顧客DB保存",
        ["ORIGINAL_IMPORT"]="原本の再取込",["SAVED_REPLAY"]="保存計算の復元・再計算",
        ["SOURCE_FACTS_MATCH"]="保存時と現在の原本内容一致",["REFERENCE_CALCULATION"]="参考取得費計算",
        ["PRODUCT_BASIS_REPLAY"]="商品別取得費規則の再計算",["REPORT_MODEL"]="帳票構造",
        ["SYNTHETIC_EXCEL"]="合成Excel帳票の検証",["INDEPENDENT_INPUT_CONTEXT"]="別資料の期間・口座・単位確認",
        ["AS_OF_DATE"]="別資料の基準日一致",["EXPECTED_QUANTITY"]="残高数量",["EXPECTED_YEN_COST"]="円貨取得費",
        ["EXPECTED_UNIT"]="取得単価",["EXPECTED_SALE_COST"]="譲渡取得費",["EXPECTED_GAIN"]="譲渡損益",
        ["IMPORT_PIPELINE"]="取込処理",["OFFLINE_PIPELINE"]="原本検証処理",["FX_OFFLINE_PIPELINE"]="外貨検証処理",
        ["ORIGINAL_PIPELINE"]="原本再照合処理",["SAVED_PIPELINE"]="保存検証処理",["EXPECTED_PIPELINE"]="独立資料照合処理"
    };
    public static string Japanese(AcceptanceResult result)
    {
        var blocked=result.Steps.Any(x=>!Labels.ContainsKey(x.Check)||x.Status is not ("PASS" or "NOT_RUN"));
        var passed=result.Steps.Count(x=>Labels.ContainsKey(x.Check)&&x.Status=="PASS");
        var notRun=result.Steps.Count(x=>Labels.ContainsKey(x.Check)&&x.Status=="NOT_RUN");
        var summary=blocked?"要確認：不合格または未分類の項目があります。":
            passed==0?"未実施：合否を判定できる検証結果がありません。":
            "実施した検証項目に不合格はありません。未実施・対象外の項目は別途確認してください。";
        var lines=new List<string>{summary,$"合格 {passed}件 ／ 要確認 {result.Steps.Count-passed-notRun}件 ／ 未実施・対象外 {notRun}件",
            "※ 検証結果は正式申告の承認ではありません。",""};
        foreach(var step in result.Steps)
        {
            // Unknown strings must not be echoed into a diagnostic presentation.
            var label=Labels.GetValueOrDefault(step.Check,"未分類の検証項目");
            var status=!Labels.ContainsKey(step.Check)?"要確認":step.Status switch
                {"PASS"=>"合格","NOT_RUN"=>"未実施・対象外",_=>"要確認"};
            lines.Add(status+"　"+label);
        }
        return string.Join(Environment.NewLine,lines);
    }
    // Manual screen fields allow correctly grouped decimal input, but must
    // not silently round excessive precision or accept mismatched separators.
    public static bool TryParseUiDecimal(string text,out decimal value,bool allowGrouping=true)
    {
        value=0;
        var trimmed=text.Trim();
        if(trimmed.Length>67)return false;
        // The FX-rate field previously used AllowDecimalPoint only.
        if(!allowGrouping&&(text!=trimmed||trimmed.StartsWith("+",StringComparison.Ordinal)||trimmed.StartsWith("-",StringComparison.Ordinal)))return false;
        if(trimmed.Contains(','))
        {
            if(!allowGrouping||!System.Text.RegularExpressions.Regex.IsMatch(trimmed,
                @"^[+-]?[0-9]{1,3}(?:,[0-9]{3})+(?:\.[0-9]+)?$"))return false;
            trimmed=trimmed.Replace(",","",StringComparison.Ordinal);
        }
        try{value=ParseExact(trimmed);return true;}
        catch(InvalidDataException){return false;}
    }
    // Decimal.TryParse alone may round a value with too many significant digits.
    // Canonicalize only redundant zeroes and require exact decimal representation.
    public static decimal ParseExact(string text)
    {
        var s=text.Trim();
        if(s.Length==0||s.Length>50)throw new InvalidDataException("数値を確認してください。");
        var negative=s.StartsWith("-",StringComparison.Ordinal);
        if(negative||s.StartsWith("+",StringComparison.Ordinal))s=s[1..];
        var parts=s.Split('.');
        if(parts.Length>2||!parts.All(p=>p.All(c=>c is >= '0' and <= '9'))||parts.Sum(p=>p.Length)==0||
            !decimal.TryParse(text.Trim(),NumberStyles.AllowLeadingSign|NumberStyles.AllowDecimalPoint,CultureInfo.InvariantCulture,out var value))
            throw new InvalidDataException("数値は半角で、桁区切りなしで入力してください。");
        var whole=parts[0].TrimStart('0');if(whole.Length==0)whole="0";
        var fraction=parts.Length==2?parts[1].TrimEnd('0'):"";
        var canonical=(negative&&(whole!="0"||fraction.Length>0)?"-":"")+whole+(fraction.Length>0?"."+fraction:"");
        if(canonical!=value.ToString("0.############################",CultureInfo.InvariantCulture))
            throw new InvalidDataException("入力値の桁数が大きすぎます。丸めずに入力できる数値を指定してください。");
        return value;
    }
}
