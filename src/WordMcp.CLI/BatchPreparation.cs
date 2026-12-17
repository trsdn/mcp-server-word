using System.Text.Json;
using System.Text.Json.Serialization;
using WordMcp.Service;

namespace WordMcp.CLI;

internal static partial class BatchRunner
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

        var options = ParseOptions(args);
        var content = await ReadInputAsync(options.InputFile).ConfigureAwait(false);
        var steps = Prepare(content, categories);
        using var connection = await new CliServiceClient(options.PipeName).ConnectBatchAsync().ConfigureAwait(false);
        return await ExecuteAsync(connection, options, steps, new ServiceClientOptions().RequestTimeout).ConfigureAwait(false);
    }

    // Only validate and normalize here. Each operation still needs its own acknowledged exchange.
    internal static ServiceResponse PrepareNativeBatch(string content, IReadOnlyList<CliCategory> categories)
    {
        try
        {
            return ServiceResponse.Ok(Prepare(content, categories));
        }
#pragma warning disable CA1031 // Match the managed CLI's preflight error boundary.
        catch (Exception ex)
        {
            return ServiceResponse.Fail(ex.Message);
        }
#pragma warning restore CA1031
    }

    private static BatchStep[] Prepare(string content, IReadOnlyList<CliCategory> categories)
    {
        var entries = ParseCommands(content);
        if (entries.Count == 0)
        {
            throw new CliUsageException("No commands provided to 'wordcli batch'.");
        }

        var steps = new BatchStep[entries.Count];
        for (var i = 0; i < entries.Count; i++)
        {
            var entry = entries[i];
            if (string.IsNullOrWhiteSpace(entry?.Command))
            {
                throw new CliUsageException($"Batch entry at index {i} is missing 'command'.");
            }
            if (entry.Command is "decision.choose" or "decision.run" or "decision.verify")
            {
                var options = entry.Args is { ValueKind: JsonValueKind.Object } value ? value : default;
                using (LocalDecisions.LocalDecision.Override(
                    ReadDecisionString(options, "model"),
                    ReadDecisionString(options, "account"),
                    ReadDecisionString(options, "escalate")))
                {
                    LocalDecisions.LocalDecision.EnsureEnabled(options.ValueKind == JsonValueKind.Object
                        && options.TryGetProperty("allowCloud", out var consent) && consent.ValueKind == JsonValueKind.True);
                }
            }

            steps[i] = new BatchStep(entry.Command, entry.SessionId,
                NormalizeArgs(NormalizeCommandName(entry.Command), entry.Args, categories));
        }

        return steps;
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

    private static string? ReadDecisionString(JsonElement options, string name)
        => options.ValueKind == JsonValueKind.Object
            && options.TryGetProperty(name, out var value)
            && value.ValueKind == JsonValueKind.String
                ? value.GetString()
                : null;

    internal sealed class BatchEntry
    {
        [JsonPropertyName("command")]
        public string Command { get; init; } = string.Empty;

        [JsonPropertyName("sessionId")]
        public string? SessionId { get; init; }

        [JsonPropertyName("args")]
        public JsonElement? Args { get; init; }
    }
}
