namespace CellTrace.Application.Desktop;

/// <summary>Records unexpected failures so they can be investigated later.</summary>
internal interface IErrorLog
{
    /// <summary>The file the entries are written to.</summary>
    string Path { get; }

    /// <summary>Writes the error with its context. Never throws: logging must not become a second failure.</summary>
    void Write(string context, Exception error);
}
