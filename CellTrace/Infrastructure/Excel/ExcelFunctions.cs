namespace CellTrace.Infrastructure.Excel;

/// <summary>What the formula analysis needs to know about Excel's functions.</summary>
internal static class ExcelFunctions
{
    private static readonly HashSet<string> DynamicFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "INDIRECT", "OFFSET", "INDEX", "CHOOSE", "LET", "LAMBDA"
    ];
    private static readonly HashSet<string> ConditionalFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "IF", "IFS", "IFERROR", "IFNA", "SWITCH"
    ];
    // Functions that only use their arguments' values, so a cell can be shown as its value without changing
    // the meaning. Left out on purpose: functions that use the reference itself (ROW, COLUMN, OFFSET, INDEX,
    // CELL) or want a range where a single cell is written (COUNTIF, SUMIF, VLOOKUP, MATCH...).
    private static readonly HashSet<string> ValueFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        // Math and statistics
        "SUM", "AVERAGE", "MIN", "MAX", "MEDIAN", "PRODUCT", "SUMSQ", "ABS", "SIGN",
        "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC", "MROUND", "EVEN", "ODD",
        "CEILING", "CEILING.MATH", "CEILING.PRECISE", "FLOOR", "FLOOR.MATH", "FLOOR.PRECISE",
        "MOD", "QUOTIENT", "POWER", "SQRT", "EXP", "LN", "LOG", "LOG10", "FACT", "GCD", "LCM",
        "COMBIN", "PERMUT", "PI", "RADIANS", "DEGREES", "SIN", "COS", "TAN", "ASIN", "ACOS", "ATAN", "ATAN2",
        // Dates and times
        "DATE", "TIME", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "EDATE", "EOMONTH",
        "DAYS", "DATEDIF", "YEARFRAC",
        // Logical, conditional and checks
        "IF", "IFS", "IFERROR", "IFNA", "SWITCH", "AND", "OR", "NOT", "XOR",
        "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISLOGICAL", "ISERROR", "ISERR", "ISNA", "ISEVEN", "ISODD",
        // Text
        "LEFT", "RIGHT", "MID", "LEN", "TEXT", "VALUE", "NUMBERVALUE", "CONCAT", "CONCATENATE", "TRIM",
        "UPPER", "LOWER", "PROPER", "REPT", "SUBSTITUTE", "REPLACE", "FIND", "SEARCH", "EXACT", "FIXED",
        "ASC", "JIS"
    ];
    // Functions whose arguments are read as text, so a text or TRUE/FALSE value is shown there as well.
    private static readonly HashSet<string> TextFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "LEFT", "RIGHT", "MID", "LEN", "TEXT", "VALUE", "NUMBERVALUE", "CONCAT", "CONCATENATE", "TRIM",
        "UPPER", "LOWER", "PROPER", "REPT", "SUBSTITUTE", "REPLACE", "FIND", "SEARCH", "EXACT", "FIXED",
        "ASC", "JIS", "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISLOGICAL", "ISERROR", "ISERR", "ISNA",
        "AND", "OR", "NOT", "XOR"
    ];

    /// <summary>
    /// The name without the file's prefixes for newer functions (_xlfn._xlws.SORT → SORT). Dots that belong
    /// to the name itself stay: CEILING.MATH.
    /// </summary>
    public static string ShortName(string name)
    {
        while (name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase) && name.IndexOf('.') is > 0 and var dot)
            name = name[(dot + 1)..];
        return name;
    }

    /// <summary>The function decides at calculation time which cells it reads.</summary>
    public static bool IsDynamic(string shortName) => DynamicFunctions.Contains(shortName);

    /// <summary>Some of the function's arguments are used only on some branches.</summary>
    public static bool IsConditional(string shortName) => ConditionalFunctions.Contains(shortName);

    /// <summary>The function only uses its arguments' values, so a cell argument can be shown as its value.</summary>
    public static bool UsesOnlyValues(string shortName) => ValueFunctions.Contains(shortName);

    /// <summary>The function reads its arguments as text, so a text or TRUE/FALSE value can be shown there.</summary>
    public static bool ReadsArgumentsAsText(string shortName) => TextFunctions.Contains(shortName);
}
