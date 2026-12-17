using System.Text.Json;
using System.Text.Json.Serialization;
using WordMcp.Service;

namespace WordMcp.CLI;

internal static partial class BatchRunner
{
    internal sealed record Options(string? InputFile, string? DefaultSessionId, string? PipeName, bool StopOnError);

    internal sealed record BatchStep([property: JsonRequired] string Command, string? SessionId, string? Args);

    internal static Options ParseOptions(string[] args)
    {
        string? inputFile = null;
        string? defaultSessionId = null;
        string? pipeName = null;
        var stopOnError = false;

        for (var i = 0; i < args.Length; i++)
        {
            var token = args[i];
            if (token is "--input" or "-i")
            {
                inputFile = CliArguments.ReadNextValue(args, ref i, token);
            }
            else if (token.StartsWith("--input=", StringComparison.OrdinalIgnoreCase))
            {
                inputFile = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token is "--session" or "-s")
            {
                defaultSessionId = CliArguments.ReadNextValue(args, ref i, token);
            }
            else if (token.StartsWith("--session=", StringComparison.OrdinalIgnoreCase))
            {
                defaultSessionId = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token is "--pipe-name" or "--pipe")
            {
                pipeName = CliArguments.ReadNextValue(args, ref i, token);
            }
            else if (token.StartsWith("--pipe-name=", StringComparison.OrdinalIgnoreCase)
                     || token.StartsWith("--pipe=", StringComparison.OrdinalIgnoreCase))
            {
                pipeName = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token.Equals("--stop-on-error", StringComparison.OrdinalIgnoreCase))
            {
                stopOnError = CliArguments.ReadFlag(args, ref i);
            }
            else if (token.StartsWith("--stop-on-error=", StringComparison.OrdinalIgnoreCase))
            {
                var raw = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
                if (!bool.TryParse(raw, out stopOnError))
                {
                    throw new CliUsageException($"'{raw}' is not a boolean for --stop-on-error.");
                }
            }
            else
            {
                throw new CliUsageException(
                    $"Unknown batch option '{token}'. Run 'wordcli batch --help' for usage.");
            }
        }

        return new Options(inputFile, defaultSessionId, pipeName, stopOnError);
    }

    internal static async Task<int> ExecuteAsync(
        ServiceConnection connection,
        Options options,
        IReadOnlyList<BatchStep> entries,
        TimeSpan requestTimeout)
    {
        var activeSession = options.DefaultSessionId;
        var hasErrors = false;

        for (var i = 0; i < entries.Count; i++)
        {
            var entry = entries[i];
            var command = NormalizeCommandName(entry.Command);
            var sessionId = entry.SessionId ?? activeSession;

            using var timeout = new CancellationTokenSource(requestTimeout);
            ServiceResponse response;
            try
            {
                response = await connection.ExchangeAsync(new ServiceRequest
                {
                    Command = command,
                    SessionId = sessionId,
                    Args = entry.Args,
                    Source = "cli-batch"
                }, timeout.Token).ConfigureAwait(false);
            }
            catch (OperationCanceledException) when (timeout.IsCancellationRequested)
            {
                response = ServiceResponse.Fail("Word batch request timed out. Command outcome unknown.", nameof(TimeoutException));
            }

            if (response.Success
                && activeSession is null
                && (command.Equals("session.open", StringComparison.OrdinalIgnoreCase)
                    || command.Equals("session.create", StringComparison.OrdinalIgnoreCase)))
            {
                activeSession = TryExtractSessionId(response.Result);
            }

            if (response.Success
                && command.Equals("session.close", StringComparison.OrdinalIgnoreCase)
                && string.Equals(sessionId, activeSession, StringComparison.OrdinalIgnoreCase))
            {
                activeSession = null;
            }

            var line = new BatchResult
            {
                Index = i,
                Command = entry.Command,
                Success = response.Success,
                Result = response.Success ? TryCloneJson(response.Result) : null,
                Error = response.ErrorMessage,
                ErrorType = response.ErrorType
            };

            Console.WriteLine(JsonSerializer.Serialize(line, CliJson.Default.BatchResult));

            if (!response.Success)
            {
                hasErrors = true;
                if (options.StopOnError || connection.IsBroken)
                {
                    break;
                }
            }
        }

        return hasErrors ? 1 : 0;
    }

    internal static string NormalizeCommandName(string command)
        => command.StartsWith("file.", StringComparison.OrdinalIgnoreCase)
            ? "session." + command[5..]
            : command;

    internal static async Task<string> ReadInputAsync(string? inputFile)
    {
        if (string.IsNullOrWhiteSpace(inputFile) || inputFile == "-")
        {
            if (inputFile is null && !Console.IsInputRedirected)
            {
                throw new CliUsageException(
                    "Provide --input <FILE> or pipe JSON/NDJSON to stdin. Run 'wordcli batch --help' for examples.");
            }

            return await Console.In.ReadToEndAsync().ConfigureAwait(false);
        }

        var fullPath = Path.GetFullPath(inputFile);
        if (!File.Exists(fullPath))
        {
            throw new CliUsageException($"Batch input file not found: '{fullPath}'.");
        }

        return await File.ReadAllTextAsync(fullPath).ConfigureAwait(false);
    }

    private static string? TryExtractSessionId(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return null;
        }

        try
        {
            using var document = JsonDocument.Parse(json);
            return document.RootElement.TryGetProperty("sessionId", out var property)
                && property.ValueKind == JsonValueKind.String
                ? property.GetString()
                : null;
        }
        catch (JsonException)
        {
            return null;
        }
    }

    private static JsonElement? TryCloneJson(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return null;
        }

        try
        {
            using var document = JsonDocument.Parse(json);
            return document.RootElement.Clone();
        }
        catch (JsonException)
        {
            return null;
        }
    }

    private static void WriteHelp()
        => Console.WriteLine("""
            Execute multiple Word commands from a JSON array file or NDJSON stdin in one launch.

            Usage:
              wordcli batch [--input <FILE>] [--session <ID>] [--stop-on-error]

            Options:
              --input, -i <FILE>     JSON array or NDJSON file ('-' or omitted reads from stdin)
              --session, -s <ID>     Default session id (auto-captured from session.open/create if omitted)
              --stop-on-error        Stop on the first failed command

            Example (PowerShell):
              @'
              {"command":"session.create","args":{"filePath":"C:\\Temp\\demo.docx"}}
              {"command":"paragraph.add","args":{"text":"Heading","style":"Heading 1"}}
              {"command":"session.close","args":{"save":true}}
              '@ | wordcli batch --stop-on-error
            """);

    internal sealed class BatchResult
    {
        [JsonPropertyName("index")]
        public int Index { get; init; }

        [JsonPropertyName("command")]
        public string Command { get; init; } = string.Empty;

        [JsonPropertyName("success")]
        public bool Success { get; init; }

        [JsonPropertyName("result")]
        public JsonElement? Result { get; init; }

        [JsonPropertyName("error")]
        public string? Error { get; init; }

        [JsonPropertyName("errorType")]
        public string? ErrorType { get; init; }
    }
}
