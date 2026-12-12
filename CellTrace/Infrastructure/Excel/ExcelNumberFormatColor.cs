using System.Globalization;
using System.Text;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The text colour a number format gives a value, such as <c>#,##0;[Red]-#,##0</c> showing negative numbers in red.
/// The section that formats the value decides it, as in Excel: by sign, or by a condition such as <c>[&gt;=100]</c>.
/// </summary>
internal static class ExcelNumberFormatColor
{
    private static readonly Dictionary<string, (int R, int G, int B)> Named = new(StringComparer.OrdinalIgnoreCase)
    {
        ["Black"] = (0, 0, 0),
        ["黒"] = (0, 0, 0),
        ["Blue"] = (0, 0, 255),
        ["青"] = (0, 0, 255),
        ["Cyan"] = (0, 255, 255),
        ["水"] = (0, 255, 255),
        ["Green"] = (0, 255, 0),
        ["緑"] = (0, 255, 0),
        ["Magenta"] = (255, 0, 255),
        ["紫"] = (255, 0, 255),
        ["Red"] = (255, 0, 0),
        ["赤"] = (255, 0, 0),
        ["White"] = (255, 255, 255),
        ["白"] = (255, 255, 255),
        ["Yellow"] = (255, 255, 0),
        ["黄"] = (255, 255, 0),
    };

    /// <summary>The colour the format's section for the value names; none when it names no colour.</summary>
    public static (int R, int G, int B)? For(string code, XLCellValue value)
    {
        if (code.IndexOf('[') < 0)
            return null;
        var sections = Sections(code);
        var section = value.Type switch
        {
            XLDataType.Number or XLDataType.DateTime or XLDataType.TimeSpan => NumberSection(sections, value.GetUnifiedNumber()),
            XLDataType.Text => sections.Count >= 4 ? sections[3] : sections.Count == 1 && sections[0].Contains('@') ? sections[0] : null,
            _ => null,
        };
        return section is null ? null : SectionColor(section);
    }

    /// <summary>
    /// The section that formats a number. Without conditions: one section for all, two for not negative and
    /// negative, three for positive, negative and zero. A section with a condition takes the numbers it matches.
    /// </summary>
    private static string NumberSection(List<string> sections, double number)
    {
        var first = Condition(sections[0]);
        var second = sections.Count > 1 ? Condition(sections[1]) : null;
        if (first is not null || second is not null)
        {
            if (first is not null && first(number)) return sections[0];
            if (sections.Count > 1 && (second is null || second(number))) return first is null ? sections[0] : sections[1];
            return sections.Count > 2 ? sections[2] : sections[^1];
        }
        return sections.Count switch
        {
            1 => sections[0],
            2 => number < 0 ? sections[1] : sections[0],
            _ => number > 0 ? sections[0] : number < 0 ? sections[1] : sections[2],
        };
    }

    /// <summary>The section's condition, such as [&lt;0] or [&gt;=1000]; none when it has none.</summary>
    private static Func<double, bool>? Condition(string section)
    {
        foreach (var tag in Tags(section))
        {
            var op = tag.StartsWith("<=", StringComparison.Ordinal) || tag.StartsWith(">=", StringComparison.Ordinal)
                || tag.StartsWith("<>", StringComparison.Ordinal) ? tag[..2]
                : tag.Length > 0 && tag[0] is '<' or '>' or '=' ? tag[..1] : null;
            if (op is null || !double.TryParse(tag[op.Length..], NumberStyles.Float, CultureInfo.InvariantCulture, out var limit))
                continue;
            return op switch
            {
                "<" => n => n < limit,
                "<=" => n => n <= limit,
                ">" => n => n > limit,
                ">=" => n => n >= limit,
                "<>" => n => n != limit,
                _ => n => n == limit,
            };
        }
        return null;
    }

    private static (int R, int G, int B)? SectionColor(string section)
    {
        foreach (var tag in Tags(section))
        {
            if (Named.TryGetValue(tag, out var named))
                return named;
            // [Color1] to [Color56] name Excel's palette, which follows its first eight indexed colours.
            if (tag.StartsWith("Color", StringComparison.OrdinalIgnoreCase)
                && int.TryParse(tag.AsSpan(5), NumberStyles.None, CultureInfo.InvariantCulture, out var n) && n is >= 1 and <= 56
                && XLColor.IndexedColors.TryGetValue(n + 7, out var indexed))
                return (indexed.Color.R, indexed.Color.G, indexed.Color.B);
        }
        return null;
    }

    /// <summary>The bracketed tags of a section, such as Red, &gt;=100 or $-411.</summary>
    private static IEnumerable<string> Tags(string section)
    {
        for (var i = 0; i < section.Length; i++)
        {
            switch (section[i])
            {
                case '"':
                    i = section.IndexOf('"', i + 1) is var close and >= 0 ? close : section.Length;
                    break;
                case '\\':
                    i++;
                    break;
                case '[':
                    var end = section.IndexOf(']', i + 1);
                    if (end < 0) yield break;
                    yield return section[(i + 1)..end];
                    i = end;
                    break;
            }
        }
    }

    /// <summary>The format's sections, split at the semicolons outside quotes, escapes and brackets.</summary>
    private static List<string> Sections(string code)
    {
        var sections = new List<string>();
        var current = new StringBuilder();
        for (var i = 0; i < code.Length; i++)
        {
            var c = code[i];
            if (c == ';')
            {
                sections.Add(current.ToString());
                current.Clear();
                continue;
            }
            current.Append(c);
            var close = c switch { '"' => '"', '[' => ']', _ => '\0' };
            if (c == '\\' && i + 1 < code.Length)
                current.Append(code[++i]);
            else if (close != '\0')
            {
                var end = code.IndexOf(close, i + 1);
                end = end < 0 ? code.Length - 1 : end;
                current.Append(code, i + 1, end - i);
                i = end;
            }
        }
        sections.Add(current.ToString());
        return sections;
    }
}
