using System.Text.Json;

namespace WordMcp.CLI;

internal sealed record ParsedAction(
    string SessionId,
    string? OutputPath,
    string Command,
    string? Args);

internal static class CliParser
{
    public static ParsedAction Parse(
        CliCategory category,
        CliAction action,
        IReadOnlyList<string> arguments)
    {
        string? sessionId = null;
        string? outputPath = null;
        var values = new Dictionary<string, object?>(StringComparer.Ordinal);

        for (var i = 0; i < arguments.Count; i++)
        {
            var token = arguments[i];
            if (token is "--session" or "-s")
            {
                sessionId = ReadValue(arguments, ref i, token);
                continue;
            }

            if (token.StartsWith("--session=", StringComparison.OrdinalIgnoreCase))
            {
                sessionId = token[(token.IndexOf('=') + 1)..];
                continue;
            }

            if (token is "--output" or "-o")
            {
                outputPath = ReadValue(arguments, ref i, token);
                continue;
            }

            if (token.StartsWith("--output=", StringComparison.OrdinalIgnoreCase))
            {
                outputPath = token[(token.IndexOf('=') + 1)..];
                continue;
            }

            if (!token.StartsWith("--", StringComparison.Ordinal))
            {
                throw new CliUsageException(
                    $"Unexpected argument '{token}'. Use 'wordcli {category.Name} {action.Name} --help' for options.");
            }

            var (optionName, inlineValue) = SplitOption(token);
            var parameter = action.FindParameter(optionName)
                ?? throw new CliUsageException(
                    $"Unknown option '--{optionName}' for '{category.Name} {action.Name}'. "
                    + $"Accepted options: {FormatOptions(action)}");

            string raw;
            if (inlineValue is not null)
            {
                raw = inlineValue;
            }
            else if (UnderlyingType(parameter.Type) == typeof(bool)
                     && (i + 1 >= arguments.Count || IsOptionToken(arguments[i + 1])))
            {
                raw = "true";
            }
            else
            {
                raw = ReadValue(arguments, ref i, token);
            }

            values[parameter.WireName] = CliCatalog.ConvertValue(raw, parameter.Type);
        }

        if (string.IsNullOrWhiteSpace(sessionId))
        {
            throw new CliUsageException(
                "A session id is required. Use --session <id> or -s <id>; create one with 'wordcli session open' or 'wordcli session create'.");
        }

        var missing = action.Parameters
            .Where(parameter => parameter.IsRequired && !values.ContainsKey(parameter.WireName))
            .Select(parameter => $"--{parameter.CliName}")
            .ToArray();

        if (missing.Length > 0)
        {
            throw new CliUsageException(
                $"Missing required option{(missing.Length == 1 ? string.Empty : "s")}: {string.Join(", ", missing)}.");
        }

        return new ParsedAction(
            sessionId,
            outputPath,
            $"{category.Name}.{action.Name}",
            values.Count == 0 ? null : JsonSerializer.Serialize(values, ServiceJson.Options));
    }

    public static (string Name, string? Value) SplitOption(string token)
    {
        var text = token[2..];
        var equals = text.IndexOf('=');
        return equals < 0
            ? (text, null)
            : (text[..equals], text[(equals + 1)..]);
    }

    private static string ReadValue(IReadOnlyList<string> arguments, ref int index, string option)
    {
        if (index + 1 >= arguments.Count)
        {
            throw new CliUsageException($"Option '{option}' requires a value.");
        }

        index++;
        return arguments[index];
    }

    private static Type UnderlyingType(Type type)
        => Nullable.GetUnderlyingType(type) ?? type;

    private static bool IsOptionToken(string token)
        => token.StartsWith("--", StringComparison.Ordinal)
           || token is "-s" or "-o" or "-q" or "-h" or "-?" or "/?" or "/h";

    private static string FormatOptions(CliAction action)
    {
        var options = action.Parameters
            .Select(parameter => $"--{parameter.CliName}")
            .Concat(["--session", "--output"])
            .OrderBy(option => option, StringComparer.Ordinal);
        return string.Join(", ", options);
    }
}
