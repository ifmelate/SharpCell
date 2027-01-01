using System.Diagnostics;
using System.Text.Json;

namespace SharpCell.Mcp;

internal sealed record Models(string Book, string? Cases, string? Baseline)
{
    internal static Models? Parse(string[] args)
    {
        if (args.Length is not (1 or 3 or 5)) return null;
        string? cases = null, baseline = null;
        try
        {
            for (int i = 1; i < args.Length; i += 2)
            {
                if (args[i] == "--cases" && cases == null) cases = Path.GetFullPath(args[i + 1]);
                else if (args[i] == "--baseline" && baseline == null) baseline = Path.GetFullPath(args[i + 1]);
                else return null;
            }
            var models = new Models(Path.GetFullPath(args[0]), cases, baseline);
            return models.Valid() ? models : null;
        }
        catch (Exception ex) when (ex is IOException or ArgumentException or UnauthorizedAccessException or NotSupportedException)
        {
            return null;
        }
    }

    internal bool Valid() => Allowed(Book, ".xlsx", 32 << 20) &&
        (Cases == null || Allowed(Cases, ".cases.json", 256 << 10)) &&
        (Baseline == null || Allowed(Baseline, ".xlsx", 32 << 20));

    private static bool Allowed(string path, string suffix, long max)
    {
        if (!path.EndsWith(suffix, StringComparison.OrdinalIgnoreCase) || path.StartsWith(@"\\", StringComparison.Ordinal)) return false;
        var file = new FileInfo(path);
        if (!file.Exists || file.Length <= 0 || file.Length > max || file.Attributes.HasFlag(FileAttributes.ReparsePoint)) return false;
        for (var dir = file.Directory; dir != null; dir = dir.Parent)
            if (dir.Attributes.HasFlag(FileAttributes.ReparsePoint)) return false;
        return true;
    }
}

internal sealed class Worker(string[] args) : IDisposable
{
    private readonly SemaphoreSlim slot = new(1, 1);
    private Process? process;
    private const int MaxResponse = 65536;

    private Process Start()
    {
        var start = new ProcessStartInfo(Environment.ProcessPath!)
        {
            UseShellExecute = false, RedirectStandardOutput = true, RedirectStandardInput = true,
            RedirectStandardError = true, CreateNoWindow = true
        };
        if (Path.GetFileNameWithoutExtension(start.FileName).Equals("dotnet", StringComparison.OrdinalIgnoreCase))
            start.ArgumentList.Add(Path.Combine(AppContext.BaseDirectory, "SharpCell.Mcp.dll"));
        start.ArgumentList.Add("--session");
        foreach (var arg in args) start.ArgumentList.Add(arg);
        start.Environment["DOTNET_GCHeapHardLimit"] = "10000000"; // Hex, 256 MiB managed heap.
        var child = Process.Start(start)!;
        child.BeginErrorReadLine();
        return child;
    }

    private void Reset()
    {
        var child = Interlocked.Exchange(ref process, null);
        if (child == null) return;
        using (child)
        {
            if (!child.HasExited) child.Kill(entireProcessTree: true);
        }
    }

    public void Dispose() => Reset();

    internal async Task<JsonElement?> Execute(Models files, string command, string? payload, CancellationToken token)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(token);
        timeout.CancelAfter(TimeSpan.FromSeconds(15));
        await slot.WaitAsync(timeout.Token);
        try
        {
            if (!files.Valid()) { Reset(); return null; }
            if (process?.HasExited == true) Reset();
            process ??= Start();
            var message = JsonSerializer.Serialize(new[] { command, payload });
            await process.StandardInput.WriteLineAsync(message.AsMemory(), timeout.Token);
            var stream = process.StandardOutput.BaseStream;
            var header = new byte[4];
            await stream.ReadExactlyAsync(header, timeout.Token);
            int length = System.Buffers.Binary.BinaryPrimitives.ReadInt32LittleEndian(header);
            if (length == 0) return null;
            if (length is < 0 or > MaxResponse) throw new IOException();
            var buffer = new byte[length];
            await stream.ReadExactlyAsync(buffer, timeout.Token);
            using var doc = JsonDocument.Parse(buffer);
            return doc.RootElement.Clone();
        }
        catch
        {
            Reset(); // Never consume a cancelled request's reply on the next call.
            throw;
        }
        finally { slot.Release(); }
    }

    internal static int Serve(Models files)
    {
        using var output = new BinaryWriter(Console.OpenStandardOutput());
        byte[]? snapshot = null;
        Workbook? template = null;
        while (Console.ReadLine() is { } line)
        {
            byte[] result;
            try
            {
                if (!files.Valid()) throw new IOException();
                var request = JsonSerializer.Deserialize<string[]>(line)!;
                var command = request[0];
                string text;
                if (command is "test" or "diff" or "review")
                {
                    using var writer = new StringWriter();
                    string[] options = command switch
                    {
                        "test" => ["test", files.Book, files.Cases!, "--json", "-"],
                        "review" => ["review", files.Baseline!, files.Book, files.Cases!, "--json", "-"],
                        _ => ["diff", files.Baseline!, files.Book, "--json", "-"]
                    };
                    if (Cli.Command.Run(options, writer) is not (0 or 1)) throw new InvalidOperationException();
                    text = writer.ToString();
                }
                else
                {
                    // Parse the exact bytes compared, including same-size edits with identical timestamps.
                    using var file = File.OpenRead(files.Book);
                    if (file.Length is <= 0 or > (32 << 20)) throw new IOException();
                    var bytes = new byte[file.Length];
                    file.ReadExactly(bytes);
                    if (template == null || !bytes.AsSpan().SequenceEqual(snapshot))
                    {
                        using var stream = new MemoryStream(bytes, writable: false);
                        template = Xlsx.XlsxReader.Load(stream, new Xlsx.XlsxLoadOptions());
                        template.Recalculate();
                        snapshot = bytes;
                    }
                    text = Queries.Execute(template, command, request[1]);
                }
                result = System.Text.Encoding.UTF8.GetBytes(text);
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                template = null;
                snapshot = null;
                result = [];
            }
            if (result.Length > MaxResponse) return 2;
            output.Write(result.Length);
            output.Write(result);
            output.Flush();
        }
        return 0;
    }
}
