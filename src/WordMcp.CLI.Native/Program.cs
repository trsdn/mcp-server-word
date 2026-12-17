using System.Diagnostics;
using System.Text;
using System.Text.Json;
using WordMcp.Service;

namespace WordMcp.CLI.Native;

internal static class Program
{
    private static int Main(string[] args)
    {
        Console.OutputEncoding = Encoding.UTF8;
        try
        {
            var filtered = args.Where(a => !a.Equals("-q", StringComparison.OrdinalIgnoreCase)
                && !a.Equals("--quiet", StringComparison.OrdinalIgnoreCase)).ToArray();
            var request = BuildRequest(filtered);
            if (request is not null)
            {
                var response = SendAsync(request).GetAwaiter().GetResult();
                if (response is not null)
                {
                    Trace("native");
                    if (!response.Success)
                    {
                        return Error(response.ErrorMessage ?? "The command failed.", response.ErrorType);
                    }

                    Console.WriteLine(response.Result ?? """{"success":true}""");
                    return IsUnsuccessfulChoose(filtered, response.Result) ? 1 : 0;
                }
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
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or OperationCanceledException
            or System.ComponentModel.Win32Exception or InvalidOperationException)
        {
            return Error(ex.Message, ex.GetType().Name);
        }
    }

    private static ServiceRequest? BuildRequest(string[] args)
    {
        if (args.Length < 2 || args.Any(a => a.ToLowerInvariant() is "--" or "--help" or "-h" or "/h"
            or "-?" or "/?" or "--output" or "-o" || a.StartsWith("--output=", StringComparison.OrdinalIgnoreCase)))
        {
            return null;
        }

        return args[0].ToLowerInvariant() switch
        {
            "session" or "file" when args.Length == 2 && args[1].Equals("list", StringComparison.OrdinalIgnoreCase)
                => new ServiceRequest { Command = "session.list", Source = "cli" },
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

    private static async Task<ServiceResponse?> SendAsync(ServiceRequest request)
    {
        var name = Environment.GetEnvironmentVariable("WORDMCP_CLI_PIPE") ?? ServiceSecurity.GetServicePipeName();
        using var connection = new ServiceConnection(name);
        try
        {
            await connection.ConnectAsync(TimeSpan.FromMilliseconds(50), CancellationToken.None).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is TimeoutException or IOException)
        {
            return null;
        }

        using var timeout = new CancellationTokenSource(TimeSpan.FromHours(2));
        if (request.Command == ServiceProtocol.CliTool)
        {
            var capability = await connection.ExchangeAsync(
                new ServiceRequest { Command = ServiceProtocol.CliCapabilities, Source = "cli" }, timeout.Token).ConfigureAwait(false);
            if (!capability.Success || capability.Result != $"\"{ServiceProtocol.CliTool}\"")
            {
                return null;
            }
        }
        else if (request.Command == ServiceProtocol.CliDecision)
        {
            // The daemon checks decision settings with its own environment; only forward when it matches ours.
            var environment = await connection.ExchangeAsync(
                new ServiceRequest { Command = ServiceProtocol.CliDecisionEnvironment, Source = "cli" }, timeout.Token).ConfigureAwait(false);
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

        return await connection.ExchangeAsync(request, timeout.Token).ConfigureAwait(false);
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
