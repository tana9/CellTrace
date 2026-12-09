using System.IO;
using CellTrace.Application.Workbooks;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Reads a workbook file into memory once, within the size limit, and refuses files that are not an Open XML package.
/// </summary>
internal static class WorkbookFileContent
{
    // An encrypted workbook and a legacy .xls are both OLE compound files, not the ZIP package .xlsx/.xlsm use.
    private static ReadOnlySpan<byte> CompoundFileSignature => [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    public static byte[] Read(Func<Stream> openStream, CancellationToken cancellationToken)
    {
        byte[] content;
        using (var source = openStream())
            content = ReadWithinLimit(source, cancellationToken);

        if (content.AsSpan().StartsWith(CompoundFileSignature))
            throw new WorkbookNotSupportedException(
                "パスワードで保護されたブック、または旧形式（.xls）のファイルは開けません。Excelで保護を解除して .xlsx として保存してから開いてください。");
        return content;
    }

    // The whole file is held in memory, so refuse oversized input before and while copying it.
    private static byte[] ReadWithinLimit(Stream source, CancellationToken cancellationToken)
    {
        if (source.CanSeek && source.Length > WorkbookLimits.MaximumFileBytes)
            throw WorkbookLimits.FileTooLarge();

        using var buffer = new MemoryStream();
        var chunk = new byte[81_920];
        int read;
        while ((read = source.Read(chunk)) > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (buffer.Length + read > WorkbookLimits.MaximumFileBytes)
                throw WorkbookLimits.FileTooLarge();
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }
}
