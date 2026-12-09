using System.Diagnostics;
using System.IO;
using System.IO.Pipes;
using System.Security.Cryptography;
using System.Text;

namespace CellTrace.Infrastructure.Desktop;

/// <summary>
/// Keeps one CellTrace window per user session. A later launch hands its workbook path to the
/// running window over a pipe that only the same user can open, then exits.
/// </summary>
internal sealed class SingleInstance : IDisposable
{
    private const int MaximumMessageLength = 32_768;
    private readonly Mutex mutex;
    private readonly string pipeName;
    private readonly CancellationTokenSource stop = new();

    private SingleInstance(Mutex mutex, bool isPrimary, string pipeName)
    {
        this.mutex = mutex;
        IsPrimary = isPrimary;
        this.pipeName = pipeName;
    }

    public bool IsPrimary { get; }

    public static SingleInstance Start(string? scope = null)
    {
        // Session and user both go into the name: pipe names are machine-wide, mutexes under Local\ are per session.
        var key = scope ?? $"{Environment.UserDomainName}\\{Environment.UserName}\\{Process.GetCurrentProcess().SessionId}";
        var id = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(key)))[..16];
        // Only the existence of the named object matters, so no thread has to own it.
        var mutex = new Mutex(initiallyOwned: false, @"Local\CellTrace-" + id, out var created);
        return new SingleInstance(mutex, created, "CellTrace-" + id);
    }

    /// <summary>Sends a path (or an empty string to just bring the window forward). Returns false if no window answered.</summary>
    public bool TrySendToPrimary(string path, TimeSpan? timeout = null)
    {
        try
        {
            using var pipe = new NamedPipeClientStream(".", pipeName, PipeDirection.Out, PipeOptions.CurrentUserOnly);
            pipe.Connect(timeout ?? TimeSpan.FromSeconds(3));
            using var writer = new StreamWriter(pipe, new UTF8Encoding(false));
            writer.Write(path);
            return true;
        }
        catch (Exception ex) when (ex is IOException or TimeoutException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    /// <summary>Receives paths from later launches until disposed. <paramref name="received"/> runs on a background thread.</summary>
    public void Listen(Action<string> received)
    {
        if (!IsPrimary)
            throw new InvalidOperationException("Only the first instance listens.");
        _ = Task.Run(() => ListenAsync(received, stop.Token));
    }

    private async Task ListenAsync(Action<string> received, CancellationToken cancellationToken)
    {
        while (!cancellationToken.IsCancellationRequested)
        {
            try
            {
                await using var pipe = new NamedPipeServerStream(pipeName, PipeDirection.In, 1,
                    PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
                await pipe.WaitForConnectionAsync(cancellationToken);
                using var reader = new StreamReader(pipe, Encoding.UTF8);
                var buffer = new char[MaximumMessageLength];
                var length = await reader.ReadBlockAsync(buffer, cancellationToken);
                received(new string(buffer, 0, length).Trim());
            }
            catch (OperationCanceledException)
            {
                return;
            }
            catch (IOException)
            {
                // A launch that disconnected early; wait for the next one.
            }
        }
    }

    public void Dispose()
    {
        stop.Cancel();
        mutex.Dispose();
    }
}
