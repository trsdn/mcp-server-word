using System.Globalization;
using System.Reflection;
using System.Text.Json;
using WordMcp.Service;

namespace WordMcp.CLI;

internal static class Program
{
    private static readonly string[] HelpFlags = ["-h", "--help", "-?", "/?", "/h"];
    private static readonly string[] VersionFlags = ["-v", "--version"];
    private static readonly string[] QuietFlags = ["-q", "--quiet"];

    public static async Task<int> Main(string[] args)
    {
        ArgumentNullException.ThrowIfNull(args);
        Console.OutputEncoding = System.Text.Encoding.UTF8;
        RegisterOfficeAssemblyResolver();

        var filteredArgs = StripQuietFlags(args);

        if (filteredArgs.Length >= 2
            && filteredArgs[0].Equals("service", StringComparison.OrdinalIgnoreCase)
            && filteredArgs[1].Equals("run", StringComparison.OrdinalIgnoreCase))
        {
            return await RunServiceAsync(filteredArgs.Skip(2).ToArray()).ConfigureAwait(false);
        }

        if (filteredArgs.Length == 0 || (filteredArgs.Length == 1 && IsHelp(filteredArgs[0])))
        {
            WriteHelp(CliCatalog.Load());
            return 0;
        }

        if (filteredArgs.Length == 1 && IsVersion(filteredArgs[0]))
        {
            Console.WriteLine($"WordMcp CLI v{Version}");
            return 0;
        }

        try
        {
            return filteredArgs[0].ToLowerInvariant() switch
            {
                "service" => await RunServiceCommandAsync(filteredArgs.Skip(1).ToArray()).ConfigureAwait(false),
                "session" or "file" => await RunSessionCommandAsync(filteredArgs.Skip(1).ToArray()).ConfigureAwait(false),
                "list-actions" => RunListActions(filteredArgs.Skip(1).ToArray()),
                "schema" => RunSchema(filteredArgs.Skip(1).ToArray()),
                "batch" => await BatchRunner.RunAsync(
                    filteredArgs.Skip(1).ToArray(),
                    CliCatalog.Load(),
                    IsHelp).ConfigureAwait(false),
                _ => await RunToolCommandAsync(filteredArgs).ConfigureAwait(false)
            };
        }
        catch (CliUsageException ex)
        {
            return WriteError(ex.Message);
        }
#pragma warning disable CA1031 // CLI boundary converts unexpected failures into a stable result.
        catch (Exception ex)
        {
            return WriteError(ex.Message);
        }
#pragma warning restore CA1031
    }

    internal static string[] StripQuietFlags(IReadOnlyList<string> args)
    {
        var result = new List<string>(args.Count);
        var passthrough = false;
        foreach (var arg in args)
        {
            if (arg == "--")
            {
                passthrough = true;
                result.Add(arg);
                continue;
            }

            if (!passthrough && QuietFlags.Contains(arg, StringComparer.OrdinalIgnoreCase))
            {
                continue;
            }

            result.Add(arg);
        }

        return result.ToArray();
    }

    private static string Version
    {
        get
        {
            var assembly = typeof(Program).Assembly;
            var informational = assembly
                .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?
                .InformationalVersion;
            return informational?.Split('+')[0] ?? assembly.GetName().Version?.ToString() ?? "0.1.0";
        }
    }

    private static async Task<int> RunToolCommandAsync(string[] args)
    {
        var categories = CliCatalog.Load();
        var categoryName = args[0].ToLowerInvariant();
        var category = categories.FirstOrDefault(item =>
            item.Name.Equals(categoryName, StringComparison.OrdinalIgnoreCase));

        if (category is null)
        {
            throw new CliUsageException(
                $"Unknown command '{args[0]}'. Run 'wordcli --help' for available commands.");
        }

        if (args.Length < 2 || IsHelp(args[1]))
        {
            WriteCategoryHelp(category);
            return 0;
        }

        var action = category.FindAction(args[1])
            ?? throw new CliUsageException(
                $"Unknown action '{args[1]}' for '{category.Name}'. Valid actions: "
                + string.Join(", ", category.Actions.Select(item => item.Name)));

        if (args.Skip(2).Any(IsHelp))
        {
            WriteActionHelp(action);
            return 0;
        }

        var parsed = CliParser.Parse(category, action, args.Skip(2).ToArray());
        var response = await new CliServiceClient().SendAsync(new ServiceRequest
        {
            Command = parsed.Command,
            SessionId = parsed.SessionId,
            Args = parsed.Args,
            Source = "cli"
        }).ConfigureAwait(false);

        return WriteResponse(response, parsed.OutputPath);
    }

    private static async Task<int> RunSessionCommandAsync(string[] args)
    {
        if (args.Length == 0 || IsHelp(args[0]))
        {
            WriteSessionHelp();
            return 0;
        }

        var command = args[0].ToLowerInvariant();
        var options = args.Skip(1).ToArray();

        return command switch
        {
            "open" or "create" => await OpenSessionAsync(command, options).ConfigureAwait(false),
            "close" => await CloseSessionAsync(options).ConfigureAwait(false),
            "save" => await SaveSessionAsync(options).ConfigureAwait(false),
            "list" when options.Length == 0 => await ListSessionsAsync().ConfigureAwait(false),
            "list" => throw new CliUsageException("session list does not accept options."),
            "test" => await TestSessionAsync(options).ConfigureAwait(false),
            _ => throw new CliUsageException($"Unknown session command '{args[0]}'.")
        };
    }

    private static int RunListActions(string[] args)
    {
        if (args.Any(IsHelp))
        {
            Console.WriteLine("""
                Usage:
                  wordcli list-actions [CATEGORY]

                Prints the available categories and actions as JSON.
                """);
            return 0;
        }

        if (args.Length > 1)
        {
            throw new CliUsageException("Usage: wordcli list-actions [CATEGORY]");
        }

        var categories = CliCatalog.Load();
        var allCommands = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase)
        {
            ["session"] = ["close", "create", "list", "open", "save", "test"],
            ["service"] = ["start", "status", "stop"]
        };

        foreach (var category in categories)
        {
            allCommands[category.Name] = category.Actions.Select(a => a.Name).ToArray();
        }

        if (args.Length == 1)
        {
            var requested = args[0].Trim().ToLowerInvariant();
            if (!allCommands.TryGetValue(requested, out var actions))
            {
                return WriteError($"Unknown command '{requested}'.");
            }

            var category = categories.FirstOrDefault(c =>
                c.Name.Equals(requested, StringComparison.OrdinalIgnoreCase));

            if (category is not null)
            {
                Console.WriteLine(JsonSerializer.Serialize(new
                {
                    success = true,
                    command = category.Name,
                    actions,
                    options = category.Actions.ToDictionary(
                        a => a.Name,
                        a => new
                        {
                            summary = a.Summary,
                            required = a.Parameters.Where(p => p.IsRequired).Select(p => $"--{p.CliName}").ToArray(),
                            optional = a.Parameters.Where(p => !p.IsRequired).Select(p => $"--{p.CliName}").ToArray()
                        },
                        StringComparer.Ordinal)
                }, ServiceJson.Options));
                return 0;
            }

            Console.WriteLine(JsonSerializer.Serialize(new
            {
                success = true,
                command = requested,
                actions
            }, ServiceJson.Options));
            return 0;
        }

        Console.WriteLine(JsonSerializer.Serialize(new
        {
            success = true,
            workflow = "1) wordcli session open/create <file> -> sessionId, 2) wordcli <category> <action> -s <sessionId>, 3) wordcli session close -s <sessionId> --save",
            commands = allCommands
        }, ServiceJson.Options));
        return 0;
    }

    private static int RunSchema(string[] args)
    {
        if (args.Any(IsHelp))
        {
            Console.WriteLine("""
                Usage:
                  wordcli schema [CATEGORY [ACTION]]

                Prints machine-readable parameter schemas (names, types, defaults, descriptions) as JSON.
                """);
            return 0;
        }

        if (args.Length > 2)
        {
            throw new CliUsageException("Usage: wordcli schema [CATEGORY [ACTION]]");
        }

        var categories = CliCatalog.Load();
        if (args.Length == 0)
        {
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                success = true,
                categories = categories.Select(c => new
                {
                    name = c.Name,
                    title = c.Title,
                    actionCount = c.Actions.Count,
                    actions = c.Actions.Select(a => a.Name).ToArray()
                }).ToArray()
            }, ServiceJson.Options));
            return 0;
        }

        var category = categories.FirstOrDefault(c =>
            c.Name.Equals(args[0].Trim(), StringComparison.OrdinalIgnoreCase))
            ?? throw new CliUsageException($"Unknown category '{args[0]}'.");

        if (args.Length == 1)
        {
            Console.WriteLine(JsonSerializer.Serialize(new
            {
                success = true,
                category = category.Name,
                title = category.Title,
                actions = category.Actions.Select(BuildActionSchema).ToArray()
            }, ServiceJson.Options));
            return 0;
        }

        var action = category.FindAction(args[1].Trim())
            ?? throw new CliUsageException($"Unknown action '{args[1]}' for '{category.Name}'.");

        Console.WriteLine(JsonSerializer.Serialize(new
        {
            success = true,
            category = category.Name,
            action = BuildActionSchema(action)
        }, ServiceJson.Options));
        return 0;
    }

    private static object BuildActionSchema(CliAction action) => new
    {
        name = action.Name,
        command = $"{action.CategoryName}.{action.Name}",
        summary = action.Summary,
        parameters = action.Parameters.Select(p => new
        {
            cliFlag = $"--{p.CliName}",
            wireName = p.WireName,
            camelName = p.Name,
            type = p.DisplayType,
            required = p.IsRequired,
            nullable = p.IsNullable,
            hasDefault = p.HasDefaultValue,
            defaultValue = p.HasDefaultValue ? p.DefaultValue : null,
            description = p.Description
        }).ToArray()
    };

    private static async Task<int> OpenSessionAsync(string command, string[] args)
    {
        if (args.Length == 0 || args.Any(IsHelp))
        {
            Console.WriteLine($"""
                Usage:
                  wordcli session {command} <FILE_PATH> [--visible|--show] [--timeout-seconds|--timeout N]
                """);
            return 0;
        }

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
                if (i + 1 < args.Length && bool.TryParse(args[i + 1], out var flag))
                {
                    visible = flag;
                    i++;
                }
                else
                {
                    visible = true;
                }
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
            else if (token is "--timeout-seconds" or "--timeout")
            {
                var raw = ReadNextValue(args, ref i, token);
                if (!int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out var timeout)
                    || timeout <= 0)
                {
                    throw new CliUsageException($"'{raw}' is not a positive timeout in seconds.");
                }

                timeoutSeconds = timeout;
            }
            else if (token.StartsWith("--timeout-seconds=", StringComparison.OrdinalIgnoreCase)
                     || token.StartsWith("--timeout=", StringComparison.OrdinalIgnoreCase))
            {
                var raw = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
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

        return await SendSimpleAsync(
            $"session.{command}",
            null,
            JsonSerializer.Serialize(new { filePath, visible, timeoutSeconds }, ServiceJson.Options))
            .ConfigureAwait(false);
    }

    private static async Task<int> CloseSessionAsync(string[] args)
    {
        if (args.Any(IsHelp))
        {
            Console.WriteLine("""
                Usage:
                  wordcli session close <SESSION_ID> [--save [true|false]]
                  wordcli session close --session <SESSION_ID> [--save [true|false]]
                """);
            return 0;
        }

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
                if (i + 1 < args.Length && bool.TryParse(args[i + 1], out var flag))
                {
                    save = flag;
                    i++;
                }
                else
                {
                    save = true;
                }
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

        return await SendSimpleAsync(
            "session.close",
            sessionId,
            JsonSerializer.Serialize(new { save }, ServiceJson.Options)).ConfigureAwait(false);
    }

    private static async Task<int> SaveSessionAsync(string[] args)
    {
        if (args.Any(IsHelp))
        {
            Console.WriteLine("""
                Usage:
                  wordcli session save <SESSION_ID>
                  wordcli session save --session <SESSION_ID>
                """);
            return 0;
        }

        string? sessionId = null;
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
            else if (!token.StartsWith('-') && sessionId is null)
            {
                sessionId = token;
            }
            else
            {
                throw new CliUsageException("Usage: wordcli session save <SESSION_ID>");
            }
        }

        if (string.IsNullOrWhiteSpace(sessionId))
        {
            throw new CliUsageException("Usage: wordcli session save <SESSION_ID>");
        }

        return await SendSimpleAsync("session.save", sessionId, null).ConfigureAwait(false);
    }

    private static async Task<int> ListSessionsAsync()
    {
        var client = new CliServiceClient();
        if (!await client.PingAsync().ConfigureAwait(false))
        {
            Console.WriteLine(JsonSerializer.Serialize(
                new { success = true, count = 0, sessions = Array.Empty<object>() },
                ServiceJson.Options));
            return 0;
        }

        return await SendSimpleAsync("session.list", null, null, autoStart: false)
            .ConfigureAwait(false);
    }

    private static async Task<int> TestSessionAsync(string[] args)
    {
        if (args.Any(IsHelp))
        {
            Console.WriteLine("""
                Usage:
                  wordcli session test <FILE_PATH>
                """);
            return 0;
        }

        string? filePath = null;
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
            else if (!token.StartsWith('-') && filePath is null)
            {
                filePath = token;
            }
            else
            {
                throw new CliUsageException("Usage: wordcli session test <FILE_PATH>");
            }
        }

        if (string.IsNullOrWhiteSpace(filePath))
        {
            throw new CliUsageException("Usage: wordcli session test <FILE_PATH>");
        }

        // File preflight does not touch Word; run in-process without starting a daemon.
        using var local = new WordMcpService();
        var response = await local.ProcessAsync(new ServiceRequest
        {
            Command = "session.test",
            Args = JsonSerializer.Serialize(new { filePath }, ServiceJson.Options),
            Source = "cli"
        }).ConfigureAwait(false);

        return WriteResponse(response);
    }

    private static string ReadNextValue(string[] args, ref int index, string option)
    {
        if (index + 1 >= args.Length)
        {
            throw new CliUsageException($"Option '{option}' requires a value.");
        }

        index++;
        return args[index];
    }

    private static Task<int> SendSimpleAsync(string command, string? sessionId, string? args)
        => SendSimpleAsync(command, sessionId, args, autoStart: true);

    private static async Task<int> SendSimpleAsync(
        string command,
        string? sessionId,
        string? args,
        bool autoStart,
        string? pipeName = null)
    {
        var response = await new CliServiceClient(pipeName).SendAsync(new ServiceRequest
        {
            Command = command,
            SessionId = sessionId,
            Args = args,
            Source = "cli"
        }, autoStart).ConfigureAwait(false);

        return WriteResponse(response);
    }

    private static async Task<int> RunServiceCommandAsync(string[] args)
    {
        if (args.Length == 0 || args.Any(IsHelp))
        {
            WriteServiceHelp();
            return 0;
        }

        var action = args[0].ToLowerInvariant();
        string? pipeName = null;
        for (var i = 1; i < args.Length; i++)
        {
            var token = args[i];
            if (token is "--pipe-name" or "--pipe")
            {
                pipeName = ReadNextValue(args, ref i, token);
            }
            else if (token.StartsWith("--pipe-name=", StringComparison.OrdinalIgnoreCase)
                     || token.StartsWith("--pipe=", StringComparison.OrdinalIgnoreCase))
            {
                pipeName = token[(token.IndexOf('=', StringComparison.Ordinal) + 1)..];
            }
            else
            {
                throw new CliUsageException($"Unknown service option '{token}'.");
            }
        }

        var client = new CliServiceClient(pipeName);
        switch (action)
        {
            case "start":
                return await WriteServiceStatusAsync(client, autoStart: true).ConfigureAwait(false);
            case "status":
                if (!await client.PingAsync().ConfigureAwait(false))
                {
                    var held = CliServiceClient.IsDaemonMutexHeld(client.PipeName);
                    Console.WriteLine(JsonSerializer.Serialize(new
                    {
                        success = true,
                        state = held ? "unresponsive" : "stopped",
                        running = held,
                        responsive = false
                    }, ServiceJson.Options));
                    return 0;
                }

                return await WriteServiceStatusAsync(client, autoStart: false).ConfigureAwait(false);
            case "stop":
                if (!await client.PingAsync().ConfigureAwait(false))
                {
                    Console.WriteLine(JsonSerializer.Serialize(
                        new { success = true, running = false, message = "Service is not running." },
                        ServiceJson.Options));
                    return 0;
                }

                return await SendSimpleAsync("service.shutdown", null, null, autoStart: false, pipeName)
                    .ConfigureAwait(false);
            default:
                throw new CliUsageException($"Unknown service command '{args[0]}'.");
        }
    }

    private static async Task<int> WriteServiceStatusAsync(CliServiceClient client, bool autoStart)
    {
        var response = await client.SendAsync(new ServiceRequest
        {
            Command = "service.status",
            Source = "cli"
        }, autoStart).ConfigureAwait(false);

        if (!response.Success)
        {
            return WriteError(response.ErrorMessage ?? "Could not query service status.", response.ErrorType);
        }

        var status = response.Result is null
            ? null
            : ServiceProtocol.Deserialize<ServiceStatus>(response.Result);

        if (status is null)
        {
            return WriteResponse(response);
        }

        Console.WriteLine(JsonSerializer.Serialize(new
        {
            success = true,
            state = "running",
            running = true,
            responsive = true,
            processId = status.ProcessId,
            sessionCount = status.SessionCount,
            startedAt = status.StartedAt,
            lastActivityAt = status.LastActivityAt,
            idleTimeout = status.IdleTimeout,
            version = status.Version
        }, ServiceJson.Options));
        return 0;
    }

    private static async Task<int> RunServiceAsync(string[] args)
    {
        string? pipeName = null;
        var idleTimeout = WordMcpService.DefaultIdleTimeout;
        for (var i = 0; i < args.Length; i++)
        {
            switch (args[i])
            {
                case "--pipe-name" when i + 1 < args.Length:
                    pipeName = args[++i];
                    break;
                case "--idle-minutes" when i + 1 < args.Length
                    && int.TryParse(
                        args[++i],
                        NumberStyles.Integer,
                        CultureInfo.InvariantCulture,
                        out var minutes)
                    && minutes >= 0:
                    idleTimeout = TimeSpan.FromMinutes(minutes);
                    break;
                default:
                    return WriteError($"Unknown service option '{args[i]}'.");
            }
        }

        using var service = new WordMcpService(idleTimeout: idleTimeout);
        using var host = ServiceHost.TryCreate(
            service,
            pipeName ?? ServiceSecurity.GetServicePipeName());

        if (host is null)
        {
            return 0;
        }

        using var stopping = new CancellationTokenSource();
        Console.CancelKeyPress += (_, e) =>
        {
            e.Cancel = true;
            stopping.Cancel();
        };

        try
        {
            await host.RunAsync(stopping.Token).ConfigureAwait(false);
            return 0;
        }
        catch (OperationCanceledException)
        {
            return 0;
        }
    }

    private static int WriteResponse(ServiceResponse response, string? outputPath = null)
    {
        if (!response.Success)
        {
            return WriteError(response.ErrorMessage ?? "The command failed.", response.ErrorType);
        }

        var result = response.Result ?? """{"success":true}""";
        if (string.IsNullOrWhiteSpace(outputPath))
        {
            Console.WriteLine(result);
            return 0;
        }

        try
        {
            using var document = JsonDocument.Parse(result);
            if (document.RootElement.TryGetProperty("imageBase64", out var image)
                && image.ValueKind == JsonValueKind.String)
            {
                var bytes = Convert.FromBase64String(image.GetString()!);
                File.WriteAllBytes(outputPath, bytes);
                Console.WriteLine(JsonSerializer.Serialize(new
                {
                    success = true,
                    outputPath,
                    sizeBytes = bytes.Length
                }, ServiceJson.Options));
            }
            else
            {
                File.WriteAllText(outputPath, result);
                Console.WriteLine(JsonSerializer.Serialize(
                    new { success = true, outputPath },
                    ServiceJson.Options));
            }

            return 0;
        }
#pragma warning disable CA1031 // A CLI file write must be reported as command output.
        catch (Exception ex)
        {
            return WriteError($"Failed to write '{outputPath}': {ex.Message}");
        }
#pragma warning restore CA1031
    }

    private static int WriteError(string message, string? errorType = null)
    {
        Console.WriteLine(JsonSerializer.Serialize(
            new { success = false, error = message, errorType },
            ServiceJson.Options));
        return 1;
    }

    private static void WriteHelp(IReadOnlyList<CliCategory> categories)
        => Console.WriteLine($"""
            WordMcp CLI v{Version}

            Command-line Microsoft Word automation using the same session service as the MCP server.

            Usage:
              wordcli session open <FILE_PATH>
              wordcli <CATEGORY> <ACTION> --session <ID> [OPTIONS]
              wordcli session close <ID> --save
              wordcli batch --input commands.json
              wordcli list-actions [CATEGORY]

            Global options:
              -h, --help       Show help
              -v, --version    Show version
              -q, --quiet      Quiet flag (accepted for scripting compatibility)

            Meta & lifecycle commands:
              session          create, open, save, close, list, test
              service          start, status, stop
              batch            Execute multiple JSON/NDJSON commands in one launch
              list-actions     Print available commands and actions as JSON
              schema           Print JSON parameter schemas for categories/actions

            Document commands:
            {string.Join(Environment.NewLine, categories.Select(category => $"  {category.Name,-18} {category.Title}"))}

            Run 'wordcli <command> --help' or 'wordcli <category> <action> --help' for details.
            """);

    private static void WriteCategoryHelp(CliCategory category)
    {
        var lines = category.Actions.Select(action =>
        {
            var required = string.Join(
                " ",
                action.Parameters
                    .Where(parameter => parameter.IsRequired)
                    .Select(parameter => $"--{parameter.CliName} <VALUE>"));

            var suffix = string.IsNullOrWhiteSpace(action.Summary)
                ? required
                : string.IsNullOrWhiteSpace(required)
                    ? action.Summary
                    : $"{required}  — {action.Summary}";

            return $"  {action.Name,-24} {suffix}".TrimEnd();
        });

        Console.WriteLine($"""
            {category.Title}

            Usage:
              wordcli {category.Name} <ACTION> --session <ID> [OPTIONS]

            Actions:
            {string.Join(Environment.NewLine, lines)}

            Run 'wordcli {category.Name} <ACTION> --help' for full option details.
            """);
    }

    private static void WriteActionHelp(CliAction action)
    {
        var header = string.IsNullOrWhiteSpace(action.Summary)
            ? string.Empty
            : $"{action.Summary}{Environment.NewLine}{Environment.NewLine}";

        var options = action.Parameters.Select(parameter =>
        {
            var requirement = parameter.IsRequired ? "required" : FormatDefault(parameter);
            var flagAndType = $"--{parameter.CliName} <{parameter.DisplayType}>";
            var detail = string.IsNullOrWhiteSpace(parameter.Description)
                ? $"({requirement})"
                : $"{parameter.Description} ({requirement})";
            return $"  {flagAndType,-30} {detail}";
        });

        var optionsBlock = action.Parameters.Count == 0
            ? string.Empty
            : Environment.NewLine + string.Join(Environment.NewLine, options);

        Console.WriteLine($"""
            {header}Usage:
              wordcli {action.CategoryName} {action.Name} --session <ID> [OPTIONS]

            Options:
              {"--session, -s <ID>",-30} Session id (required)
              {"--output, -o <PATH>",-30} Write JSON or decoded image output to a file{optionsBlock}
            """);
    }

    private static string FormatDefault(CliParameter parameter)
    {
        if (!parameter.HasDefaultValue)
        {
            return "optional";
        }

        if (parameter.DefaultValue is null)
        {
            return "default: null";
        }

        if (parameter.DefaultValue is bool flag)
        {
            return $"default: {(flag ? "true" : "false")}";
        }

        if (parameter.DefaultValue is IFormattable formattable)
        {
            return $"default: {formattable.ToString(null, CultureInfo.InvariantCulture)}";
        }

        return $"default: \"{parameter.DefaultValue}\"";
    }

    private static void WriteSessionHelp()
        => Console.WriteLine("""
            Session commands:
              wordcli session open <FILE_PATH> [--visible|--show] [--timeout-seconds|--timeout N]
              wordcli session create <FILE_PATH> [--visible|--show] [--timeout-seconds|--timeout N]
              wordcli session test <FILE_PATH>
              wordcli session save <SESSION_ID> (or -s <SESSION_ID>)
              wordcli session close <SESSION_ID> (or -s <SESSION_ID>) [--save [true|false]]
              wordcli session list
            """);

    private static void WriteServiceHelp()
        => Console.WriteLine("""
            Service commands:
              wordcli service start [--pipe-name <NAME>]
              wordcli service status [--pipe-name <NAME>]
              wordcli service stop [--pipe-name <NAME>]

            The service starts automatically on the first document command and stays alive until
            it is stopped or reaches the idle timeout with no open sessions.
            """);

    private static bool IsHelp(string value)
        => HelpFlags.Contains(value, StringComparer.OrdinalIgnoreCase);

    private static bool IsVersion(string value)
        => VersionFlags.Contains(value, StringComparer.OrdinalIgnoreCase);

    private static void RegisterOfficeAssemblyResolver()
    {
        AppDomain.CurrentDomain.AssemblyResolve += (_, args) =>
        {
            var name = new AssemblyName(args.Name);
            return string.Equals(name.Name, "office", StringComparison.OrdinalIgnoreCase)
                ? ResolveOfficeDll()
                : null;
        };
    }

    private static Assembly? ResolveOfficeDll()
    {
        var localPath = Path.Combine(AppContext.BaseDirectory, "office.dll");
        if (File.Exists(localPath))
        {
            return Assembly.LoadFrom(localPath);
        }

        string[] gacPaths =
        [
            @"C:\Windows\assembly\GAC_MSIL\office\16.0.0.0__71e9bce111e9429c\OFFICE.DLL",
            @"C:\Windows\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL",
        ];
        foreach (var gacPath in gacPaths)
        {
            if (File.Exists(gacPath))
            {
                return Assembly.LoadFrom(gacPath);
            }
        }

        string[] officeDirectories =
        [
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                @"Microsoft Office\root\Office16"),
            Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                @"Microsoft Office\root\Office16"),
        ];
        foreach (var directory in officeDirectories)
        {
            var officePath = Path.Combine(directory, "OFFICE.dll");
            if (File.Exists(officePath))
            {
                return Assembly.LoadFrom(officePath);
            }
        }

        return null;
    }
}
