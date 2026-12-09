using System.Text.Json.Serialization;

namespace CellTrace.Domain.Workbooks;

internal sealed record CellAnnotation(AnnotationKind Kind, string? Author, string Text, bool IsReply = false);

// The JSON names are part of the viewer contract (workbook-types.d.ts), so they are fixed here
// instead of depending on each serializer's naming policy.
[JsonConverter(typeof(JsonStringEnumConverter<AnnotationKind>))]
internal enum AnnotationKind
{
    /// <summary>A legacy note.</summary>
    [JsonStringEnumMemberName("note")] Note,
    /// <summary>A threaded comment or reply.</summary>
    [JsonStringEnumMemberName("comment")] Comment
}
