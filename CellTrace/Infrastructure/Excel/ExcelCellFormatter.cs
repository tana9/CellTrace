using System.Globalization;
using ClosedXML.Excel;
using ExcelNumberFormat;

namespace CellTrace.Infrastructure.Excel;

internal sealed class ExcelCellFormatter(CultureInfo culture, bool use1904DateSystem)
{
    private readonly Dictionary<string, NumberFormat> _formats = [with(StringComparer.Ordinal)];

    public string? Format(XLCellValue value, string code, int formatId)
    {
        if (value.IsBlank) return null;
        var raw = value.ToString(culture);
        if (value.IsBoolean || value.IsError) return raw;

        code = Code(code, formatId);
        if (code.Length == 0 || string.Equals(code, "General", StringComparison.OrdinalIgnoreCase))
            return raw;
        try
        {
            if (!_formats.TryGetValue(code, out var format))
                _formats[code] = format = new NumberFormat(code);
            if (!format.IsValid) return raw;
            object input = value.Type switch
            {
                XLDataType.Number => value.GetNumber(),
                XLDataType.DateTime => format.IsDateTimeFormat ? value.GetDateTime() : value.GetUnifiedNumber(),
                XLDataType.TimeSpan => format.IsTimeSpanFormat ? value.GetTimeSpan() : value.GetUnifiedNumber(),
                _ => raw
            };
            return format.Format(input, culture, use1904DateSystem);
        }
        catch (Exception ex) when (ex is FormatException or ArgumentException or OverflowException or InvalidCastException)
        {
            return raw;
        }
    }

    /// <summary>The cell's format code: its own, or the built-in format's code for its id.</summary>
    public static string Code(string code, int formatId) => string.IsNullOrEmpty(code) ? BuiltInCode(formatId) : code;

    // Built-in ids are not generally stored as custom format strings in the workbook.
    private static string BuiltInCode(int id) => id switch
    {
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "[$¥]#,##0;([$¥]#,##0)",
        6 => "[$¥]#,##0;[Red]([$¥]#,##0)",
        7 => "[$¥]#,##0.00;([$¥]#,##0.00)",
        8 => "[$¥]#,##0.00;[Red]([$¥]#,##0.00)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "yyyy/m/d",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "yyyy/m/d h:mm",
        37 => "#,##0;(#,##0)",
        38 => "#,##0;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mm:ss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => ""
    };
}
