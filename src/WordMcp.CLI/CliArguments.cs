using System.Globalization;
using System.Text.Json;
using System.Text.Json.Serialization;
using WordMcp.Service;

namespace WordMcp.CLI;

internal static class CliArguments
{
    public static ServiceRequest OpenSession(string command, string[] args)
    {
        string? filePath = null;
        var visible = false;
        int? timeoutSeconds = null;

        for (var i = 0; i < args.Length; i++)
        {
            var token = args[i];
            if (token is "--file" or "-f")
            {
                filePath = ReadNextValue(args, ref i, token);
            }
            else if (token.StartsWith("--file=", StringComparison.OrdinalIgnoreCase))
            {
                filePath = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token is "--visible" or "--show")
            {
                visible = ReadFlag(args, ref i);
            }
            else if (token.StartsWith("--visible=", StringComparison.OrdinalIgnoreCase)
                     || token.StartsWith("--show=", StringComparison.OrdinalIgnoreCase))
            {
                var raw = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
                if (!bool.TryParse(raw, out visible))
                {
                    throw new CliUsageException($"'{raw}' is not a boolean.");
                }
            }
            else if (token is "--timeout-seconds" or "--timeout"
                     || token.StartsWith("--timeout-seconds=", StringComparison.OrdinalIgnoreCase)
                     || token.StartsWith("--timeout=", StringComparison.OrdinalIgnoreCase))
            {
                var raw = token.Contains('=') ? token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..]
                    : ReadNextValue(args, ref i, token);
                if (!int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var timeout)
                    || timeout <= 0)
                {
                    throw new CliUsageException($"'{raw}' is not a positive timeout in seconds.");
                }

                timeoutSeconds = timeout;
            }
            else if (!token.StartsWith('-') && filePath is null)
            {
                filePath = token;
            }
            else
            {
                throw new CliUsageException($"Unknown option '{token}'.");
            }
        }

        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new CliUsageException($"session {command} requires a file path.");
        }

        return new ServiceRequest
        {
            Command = $"session.{command}",
            Args = JsonSerializer.Serialize(new OpenArgs(filePath, visible, timeoutSeconds), CliJson.Default.OpenArgs),
            Source = "cli"
        };
    }

    public static ServiceRequest CloseSession(string[] args)
    {
        string? sessionId = null;
        var save = false;

        for (var i = 0; i < args.Length; i++)
        {
            var token = args[i];
            if (token is "--session" or "-s")
            {
                sessionId = ReadNextValue(args, ref i, token);
            }
            else if (token.StartsWith("--session=", StringComparison.OrdinalIgnoreCase))
            {
                sessionId = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else if (token.Equals("--save", StringComparison.OrdinalIgnoreCase))
            {
                save = ReadFlag(args, ref i);
            }
            else if (token.StartsWith("--save=", StringComparison.OrdinalIgnoreCase))
            {
                var raw = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
                if (!bool.TryParse(raw, out save))
                {
                    throw new CliUsageException($"'{raw}' is not a boolean for --save.");
                }
            }
            else if (!token.StartsWith('-') && sessionId is null)
            {
                sessionId = token;
            }
            else
            {
                throw new CliUsageException($"Unknown option '{token}'.");
            }
        }

        if (string.IsNullOrWhiteSpace(sessionId))
        {
            throw new CliUsageException("session close requires a session id.");
        }

        return new ServiceRequest
        {
            Command = "session.close",
            SessionId = sessionId,
            Args = JsonSerializer.Serialize(new CloseArgs(save), CliJson.Default.CloseArgs),
            Source = "cli"
        };
    }

    public static string ReadNextValue(string[] args, ref int index, string option)
    {
        if (index + 1 >= args.Length)
        {
            throw new CliUsageException($"Option '{option}' requires a value.");
        }

        index++;
        return args[index];
    }

    public static bool ReadFlag(string[] args, ref int index)
    {
        if (index + 1 < args.Length && bool.TryParse(args[index + 1], out var flag))
        {
            index++;
            return flag;
        }

        return true;
    }

    internal sealed record OpenArgs(string FilePath, bool Visible, int? TimeoutSeconds);
    internal sealed record CloseArgs(bool Save);
}

internal sealed class CliUsageException : Exception
{
    public CliUsageException(string message)
        : base(message)
    {
    }

    public CliUsageException(string message, Exception innerException)
        : base(message, innerException)
    {
    }
}

[JsonSourceGenerationOptions(PropertyNamingPolicy = JsonKnownNamingPolicy.CamelCase,
    DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull)]
[JsonSerializable(typeof(CliArguments.OpenArgs))]
[JsonSerializable(typeof(CliArguments.CloseArgs))]
[JsonSerializable(typeof(BatchRunner.BatchStep[]))]
[JsonSerializable(typeof(BatchRunner.BatchResult))]
internal sealed partial class CliJson : JsonSerializerContext;
