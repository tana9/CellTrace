using System.Globalization;
using CellTrace.Domain.Workbooks;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Reads one cell's saved value, its display text and its formula's references.</summary>
internal sealed class ExcelCellReader(FormulaReferenceAnalyzer analyzer, ExcelCellFormatter formatter)
{
    public CellSnapshot Read(IXLCell cell, string sheet, FormulaShapes shapes)
    {
        var formula = cell.HasFormula ? "=" + cell.FormulaA1 : null;
        // Never use Value for a formula; it can evaluate instead of returning the saved cache.
        var value = formula is null ? cell.Value : cell.CachedValue;
        var state = formula is null ? CellValueState.Input : value.IsBlank ? CellValueState.MissingCache : CellValueState.Cached;
        var style = cell.Style.NumberFormat;
        var raw = value.IsBlank ? null : value.ToString(CultureInfo.InvariantCulture);
        var formatted = formatter.Format(value, style.Format, style.NumberFormatId);
        var address = cell.Address.ToString()!;
        return new CellSnapshot(address, formula,
            raw,
            ValueTypeOf(value.Type), state, style.Format, style.NumberFormatId,
            formatted == raw ? null : formatted,
            formula is null ? null : analyzer.Analyze(formula, sheet, address),
            FormulaShape: shapes.Of(cell));
    }

    private static CellValueType ValueTypeOf(XLDataType type) => type switch
    {
        XLDataType.Blank => CellValueType.Blank,
        XLDataType.Boolean => CellValueType.Boolean,
        XLDataType.Number => CellValueType.Number,
        XLDataType.Text => CellValueType.Text,
        XLDataType.Error => CellValueType.Error,
        XLDataType.DateTime => CellValueType.DateTime,
        XLDataType.TimeSpan => CellValueType.TimeSpan,
        _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
    };
}
