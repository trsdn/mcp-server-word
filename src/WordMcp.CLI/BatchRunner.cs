using System.Text.Json;
using System.Text.Json.Serialization;
using WordMcp.Service;

namespace WordMcp.CLI;

internal static class BatchRunner
{
    private static readonly JsonSerializerOptions BatchJsonOptions = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    public static async Task<int> RunAsync(
        string[] args,
        IReadOnlyList<CliCategory> categories,
        Func<string, bool> isHelp)
    {
        if (args.Any(isHelp))
        {
            WriteHelp();
            return 0;
        }

        string? inputFile = null;
        string? defaultSessionId = null;
        string? pipeName = null;
        var stopOnError = false;

        for (var i = 0; i < args.Length; i++)
        {
            var token = args[i];
            if (token is "--input" or "-i")
            {
                inputFile = ReadOptionValue(args, ref i, token);
            }
            else if (token.StartsWith("--input=", StringComparison.OrdinalIgnoreCase))
            {
                inputFile = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token is "--session" or "-s")
            {
                defaultSessionId = ReadOptionValue(args, ref i, token);
            }
            else if (token.StartsWith("--session=", StringComparison.OrdinalIgnoreCase))
            {
                defaultSessionId = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token is "--pipe-name" or "--pipe")
            {
                pipeName = ReadOptionValue(args, ref i, token);
            }
            else if (token.StartsWith("--pipe-name=", StringComparison.OrdinalIgnoreCase)
                     || token.StartsWith("--pipe=", StringComparison.OrdinalIgnoreCase))
            {
                pipeName = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token.Equals("--stop-on-error", StringComparison.OrdinalIgnoreCase))
            {
                if (i + 1 < args.Length && bool.TryParse(args[i + 1], out var flag))
                {
                    stopOnError = flag;
                    i++;
                }
                else
                {
                    stopOnError = true;
                }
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

        var content = await ReadInputAsync(inputFile).ConfigureAwait(false);
        var entries = ParseCommands(content);
        if (entries.Count == 0)
        {
            throw new CliUsageException("No commands provided to 'wordcli batch'.");
        }

        for (var i = 0; i < entries.Count; i++)
        {
            if (string.IsNullOrWhiteSpace(entries[i].Command))
            {
                throw new CliUsageException($"Batch entry at index {i} is missing 'command'.");
            }
            if (entries[i].Command is "decision.choose" or "decision.run" or "decision.verify")
            {
                var options = entries[i].Args is { ValueKind: JsonValueKind.Object } value ? value : default;
                using (LocalDecisions.LocalDecision.Override(
                    ReadDecisionString(options, "model"),
                    ReadDecisionString(options, "account"),
                    ReadDecisionString(options, "escalate")))
                {
                    LocalDecisions.LocalDecision.EnsureEnabled(options.ValueKind == JsonValueKind.Object
                        && options.TryGetProperty("allowCloud", out var consent) && consent.ValueKind == JsonValueKind.True);
                }
            }
        }

        using var connection = await new CliServiceClient(pipeName).ConnectBatchAsync().ConfigureAwait(false);
        var requestTimeout = new ServiceClientOptions().RequestTimeout;
        var activeSession = defaultSessionId;
        var hasErrors = false;

        for (var i = 0; i < entries.Count; i++)
        {
            var entry = entries[i];
            var command = NormalizeCommandName(entry.Command);
            var sessionId = entry.SessionId ?? activeSession;
            var normalizedArgs = NormalizeArgs(command, entry.Args, categories);

            using var timeout = new CancellationTokenSource(requestTimeout);
            ServiceResponse response;
            try
            {
                response = await connection.ExchangeAsync(new ServiceRequest
                {
                    Command = command,
                    SessionId = sessionId,
                    Args = normalizedArgs,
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

            Console.WriteLine(JsonSerializer.Serialize(line, BatchJsonOptions));

            if (!response.Success)
            {
                hasErrors = true;
                if (stopOnError || connection.IsBroken)
                {
                    break;
                }
            }
        }

        return hasErrors ? 1 : 0;
    }

    internal static IReadOnlyList<BatchEntry> ParseCommands(string content)
    {
        var trimmed = content.Trim();
        if (trimmed.Length == 0)
        {
            return [];
        }

        try
        {
            if (trimmed[0] == '[')
            {
                return JsonSerializer.Deserialize<List<BatchEntry>>(trimmed, BatchJsonOptions) ?? [];
            }

            var entries = new List<BatchEntry>();
            foreach (var rawLine in trimmed.Split('\n', StringSplitOptions.RemoveEmptyEntries))
            {
                var line = rawLine.Trim();
                if (line.Length == 0)
                {
                    continue;
                }

                var entry = JsonSerializer.Deserialize<BatchEntry>(line, BatchJsonOptions);
                if (entry is not null)
                {
                    entries.Add(entry);
                }
            }

            return entries;
        }
        catch (JsonException ex)
        {
            throw new CliUsageException($"Invalid batch JSON: {ex.Message}", ex);
        }
    }

    internal static string NormalizeCommandName(string command)
        => command.StartsWith("file.", StringComparison.OrdinalIgnoreCase)
            ? "session." + command[5..]
            : command;

    internal static string? NormalizeArgs(
        string command,
        JsonElement? args,
        IReadOnlyList<CliCategory> categories)
    {
        if (args is null || args.Value.ValueKind is JsonValueKind.Undefined or JsonValueKind.Null)
        {
            return null;
        }

        if (args.Value.ValueKind != JsonValueKind.Object)
        {
            return args.Value.GetRawText();
        }

        var dot = command.IndexOf('.', StringComparison.Ordinal);
        if (dot <= 0)
        {
            return args.Value.GetRawText();
        }

        var categoryName = command[..dot];
        var actionName = command[(dot + 1)..];
        var category = categories.FirstOrDefault(c =>
            c.Name.Equals(categoryName, StringComparison.OrdinalIgnoreCase));
        var action = category?.FindAction(actionName);
        if (action is null)
        {
            return args.Value.GetRawText();
        }

        var mapped = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
        foreach (var property in args.Value.EnumerateObject())
        {
            var parameter = action.FindParameterByAnyName(property.Name);
            var key = parameter?.WireName ?? property.Name;
            mapped[key] = property.Value;
        }

        return JsonSerializer.Serialize(mapped, BatchJsonOptions);
    }

    private static async Task<string> ReadInputAsync(string? inputFile)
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

    private static string ReadOptionValue(string[] args, ref int index, string option)
    {
        if (index + 1 >= args.Length)
        {
            throw new CliUsageException($"Option '{option}' requires a value.");
        }

        index++;
        return args[index];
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

    private static string? ReadDecisionString(JsonElement options, string name)
        => options.ValueKind == JsonValueKind.Object
            && options.TryGetProperty(name, out var value)
            && value.ValueKind == JsonValueKind.String
                ? value.GetString()
                : null;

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

    internal sealed class BatchEntry
    {
        [JsonPropertyName("command")]
        public string Command { get; init; } = string.Empty;

        [JsonPropertyName("sessionId")]
        public string? SessionId { get; init; }

        [JsonPropertyName("args")]
        public JsonElement? Args { get; init; }
    }

    private sealed class BatchResult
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
