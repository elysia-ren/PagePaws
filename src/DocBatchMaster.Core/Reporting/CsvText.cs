namespace DocBatchMaster.Core.Reporting;

/// <summary>CSV 字段转义：处理引号/逗号/换行，并防止 Excel 公式注入（= + - @ 等开头）。</summary>
public static class CsvText
{
    public static string Field(string? value)
    {
        value ??= string.Empty;
        var trimmedStart = value.TrimStart();
        if (trimmedStart.Length > 0 && trimmedStart[0] is '=' or '+' or '-' or '@' or '\t' or '\r')
            value = "'" + value;
        if (value.IndexOfAny([',', '"', '\r', '\n']) < 0) return value;
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }
}
