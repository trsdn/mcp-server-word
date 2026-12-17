using System.Diagnostics;
using System.Text;
using System.Text.Json;
using WordMcp.Service;

namespace WordMcp.CLI.Native;

internal static class Program
{
    private static readonly TimeSpan RequestTimeout = TimeSpan.FromHours(2);

    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        try
        {
            var filtered = args.Where(a => !a.Equals("-q", StringComparison.OrdinalIgnoreCase)
                && !a.Equals("--quiet", StringComparison.OrdinalIgnoreCase)).ToArray();
            var exitCode = TryRunAsync(filtered).GetAwaiter().GetResult();
            if (exitCode is not null)
            {
                return exitCode.Value;
            }

            Trace("managed");
            var start = new ProcessStartInfo(Path.Combine(AppContext.BaseDirectory, "wordcli.exe"))
            {
                UseShellExecute = false
            };
            foreach (var arg in args)
            {
                start.ArgumentList.Add(arg);
            }

            using var process = Process.Start(start) ?? throw new InvalidOperationException("Could not start wordcli.");
            process.WaitForExit();
            return process.ExitCode;
        }
        catch (Exception ex) when (ex is CliUsageException or ArgumentException or JsonException or NotSupportedException)
        {
            return Error(ex.Message, null);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException
            or System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            return Error(ex.Message, ex.GetType().Name);
        }
    }

    // null means the managed CLI can still take over, with stdin intact and no command attempted.
    private static async Task<int?> TryRunAsync(string[] args)
    {
        if (args.Length == 0 || args.Any(a => a.ToLowerInvariant() is "--" or "--help" or "-h" or "/h"
            or "-?" or "/?" or "--output" or "-o" || a.StartsWith("--output=", StringComparison.OrdinalIgnoreCase)))
        {
            return null;
        }

        var batch = args[0].Equals("batch", StringComparison.OrdinalIgnoreCase)
            ? BatchRunner.ParseOptions(args[1..]) : null;
        var request = batch is null && args.Length >= 2 ? BuildRequest(args) : null;
        if (batch is null && request is null)
        {
            return null;
        }

        var name = !string.IsNullOrWhiteSpace(batch?.PipeName) ? batch.PipeName
            : Environment.GetEnvironmentVariable("WORDMCP_CLI_PIPE") ?? ServiceSecurity.GetServicePipeName();
        using var connection = new ServiceConnection(name);
        try
        {
            await connection.ConnectAsync(TimeSpan.FromMilliseconds(50), CancellationToken.None).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is TimeoutException or IOException)
        {
            return null;
        }

        using var timeout = new CancellationTokenSource(RequestTimeout);
        if (request?.Command == ServiceProtocol.CliTool)
        {
            var capability = await connection.ExchangeAsync(
                new ServiceRequest { Command = ServiceProtocol.CliCapabilities, Source = "cli" }, timeout.Token).ConfigureAwait(false);
            if (!capability.Success || capability.Result != $"\"{ServiceProtocol.CliTool}\"")
            {
                return null;
            }
        }
        else if (batch is not null || request?.Command == ServiceProtocol.CliDecision)
        {
            // Check the daemon's decision settings before reading a batch that might contain decisions.
            var probe = batch is null ? ServiceProtocol.CliDecisionEnvironment : ServiceProtocol.CliBatchEnvironment;
            var environment = await connection.ExchangeAsync(
                new ServiceRequest { Command = probe, Source = "cli" }, timeout.Token).ConfigureAwait(false);
            if (!environment.Success || environment.Result is null)
            {
                return null;
            }

            using var document = JsonDocument.Parse(environment.Result);
            if (document.RootElement.ValueKind != JsonValueKind.String
                || document.RootElement.GetString() != DecisionEnvironment.Fingerprint())
            {
                return null;
            }
        }

        Trace("native");
        if (batch is not null)
        {
            return await RunBatchAsync(connection, batch, timeout.Token).ConfigureAwait(false);
        }

        var response = await connection.ExchangeAsync(request!, timeout.Token).ConfigureAwait(false);
        if (!response.Success)
        {
            return Error(response.ErrorMessage ?? "The command failed.", response.ErrorType);
        }

        Console.WriteLine(response.Result ?? """{"success":true}""");
        return IsUnsuccessfulChoose(args, response.Result) ? 1 : 0;
    }

    private static async Task<int> RunBatchAsync(
        ServiceConnection connection, BatchRunner.Options options, CancellationToken cancellationToken)
    {
        string content;
        try
        {
            content = await BatchRunner.ReadInputAsync(options.InputFile).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return Error(ex.Message, null);
        }

        var prepared = await connection.ExchangeAsync(new ServiceRequest
        {
            Command = ServiceProtocol.CliBatchPrepare,
            Args = content,
            Source = "cli"
        }, cancellationToken).ConfigureAwait(false);
        if (!prepared.Success)
        {
            return Error(prepared.ErrorMessage ?? "Batch preflight failed.", prepared.ErrorType);
        }

        var steps = JsonSerializer.Deserialize(prepared.Result ?? "null", CliJson.Default.BatchStepArray);
        if (steps is not { Length: > 0 } || steps.Any(step => string.IsNullOrWhiteSpace(step?.Command)))
        {
            return Error("Invalid batch preflight response.", null);
        }

        return await BatchRunner.ExecuteAsync(connection, options, steps, RequestTimeout).ConfigureAwait(false);
    }

    private static ServiceRequest? BuildRequest(string[] args)
    {
        return args[0].ToLowerInvariant() switch
        {
            "session" or "file" when args.Length == 2 && args[1].Equals("list", StringComparison.OrdinalIgnoreCase)
                => new ServiceRequest { Command = "session.list", Source = "cli" },
            "session" or "file" when args.Length >= 3 && args[1].ToLowerInvariant() is "open" or "create"
                => CliArguments.OpenSession(args[1].ToLowerInvariant(), args[2..]),
            "session" or "file" when args[1].Equals("close", StringComparison.OrdinalIgnoreCase)
                => CliArguments.CloseSession(args[2..]),
            "choose" or "run" or "verify" when !args.Any(a => a.StartsWith("--steps-json", StringComparison.OrdinalIgnoreCase))
                => DecisionRequest(args),
            "decision" when args.Length == 2 && args[1].Equals("status", StringComparison.OrdinalIgnoreCase)
                => DecisionRequest(args),
            "session" or "file" or "service" or "schema" or "list-actions" or "batch" or "choose" or "run" or "verify"
                or "decision" => null,
            _ => new ServiceRequest
            {
                Command = ServiceProtocol.CliTool,
                Args = JsonSerializer.Serialize(args, WireJson.Default.StringArray),
                Source = "cli"
            }
        };
    }

    // The daemon builds the same request the managed CLI would, so the output matches it byte for byte.
    private static ServiceRequest DecisionRequest(string[] args)
        => new()
        {
            Command = ServiceProtocol.CliDecision,
            Args = JsonSerializer.Serialize(args, WireJson.Default.StringArray),
            Source = "cli"
        };

    private static bool IsUnsuccessfulChoose(string[] args, string? result)
    {
        if (result is null || !args[0].Equals("choose", StringComparison.OrdinalIgnoreCase))
        {
            return false;
        }

        try
        {
            using var document = JsonDocument.Parse(result);
            return document.RootElement.ValueKind == JsonValueKind.Object
                && document.RootElement.TryGetProperty("success", out var success)
                && success.ValueKind == JsonValueKind.False;
        }
        catch (JsonException)
        {
            return false;
        }
    }

    private static int Error(string message, string? type)
    {
        using var buffer = new MemoryStream();
        using (var writer = new Utf8JsonWriter(buffer))
        {
            writer.WriteStartObject();
            writer.WriteBoolean("success", false);
            writer.WriteString("error", message);
            if (type is not null)
            {
                writer.WriteString("errorType", type);
            }

            writer.WriteEndObject();
        }

        Console.WriteLine(Encoding.UTF8.GetString(buffer.ToArray()));
        return 1;
    }

    private static void Trace(string route)
    {
        if (Environment.GetEnvironmentVariable("WORDMCP_CLI_TRACE") == "1")
        {
            Console.Error.WriteLine($"wordcli-fast: {route}");
        }
    }
}
