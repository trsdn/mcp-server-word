using System.Diagnostics;
using System.Text;
using System.Text.Json;
using WordMcp.Service;
using Xunit;

namespace WordMcp.CLI.Tests;

public class CliCommandAndDaemonTests
{
    [Theory]
    [InlineData("0")]
    [InlineData("0.49")]
    [InlineData("1.01")]
    [InlineData("NaN")]
    public void ChooseRejectsThresholdsOutsideDecisionRange(string value)
        => Assert.Throws<CliUsageException>(() => Program.ParseChooseThreshold(value));

    [Theory]
    [InlineData("0.5", 0.5)]
    [InlineData("1", 1)]
    public void ChooseAcceptsThresholdBoundaries(string value, double expected)
        => Assert.Equal(expected, Program.ParseChooseThreshold(value));

    [Fact]
    public void ChooseParsesStepArray()
        => Assert.Equal(
            ["Make the title a heading", "Align the summary center"],
            Program.ParseChooseSteps("""["Make the title a heading","Align the summary center"]"""));

    [Fact]
    public void ChooseParsesPlanStepObjectsWithArguments()
    {
        var steps = Program.ParseChoosePlanSteps(
            """[{"text":"Make the title a heading","args":{"style":"Heading 1"}},{"text":"Align the summary","args":{"alignment":"center"}}]""");

        Assert.Equal("Make the title a heading", steps[0].GetProperty("text").GetString());
        Assert.Equal("Heading 1", steps[0].GetProperty("args").GetProperty("style").GetString());
        Assert.Equal("center", steps[1].GetProperty("args").GetProperty("alignment").GetString());
    }

    [Fact]
    public void ChooseRejectsUnknownStepArgumentNames()
        => Assert.Throws<CliUsageException>(() =>
            Program.ParseChoosePlanSteps("""[{"text":"Format title","args":{"mystery":"value"}}]"""));

    [Theory]
    [InlineData("not json")]
    [InlineData("{}")]
    [InlineData("[]")]
    [InlineData("[1]")]
    [InlineData("[\"\"]")]
    [InlineData("[\"   \"]")]
    public void ChooseRejectsInvalidStepArrays(string value)
        => Assert.Throws<CliUsageException>(() => Program.ParseChooseSteps(value));

    [Fact]
    public void ChooseRejectsMoreThanTenSteps()
        => Assert.Throws<CliUsageException>(() =>
            Program.ParseChooseSteps(JsonSerializer.Serialize(Enumerable.Repeat("step", 11))));

    [Fact]
    public void ChooseRejectsStepsLongerThanTwoHundredCharacters()
        => Assert.Throws<CliUsageException>(() =>
            Program.ParseChooseSteps(JsonSerializer.Serialize(new[] { new string('x', 201) })));

    [Fact]
    public async Task DecisionCommandPersistsEnableDisableAndReportsStatus()
    {
        var cliExe = Path.Combine(AppContext.BaseDirectory, "wordcli.exe");
        var configPath = Path.Combine(AppContext.BaseDirectory, $"decision-config-{Guid.NewGuid():N}.json");
        var environment = new Dictionary<string, string?>
        {
            ["WORDMCP_DECISION_CONFIG"] = configPath,
            ["WORDMCP_DECISIONS"] = null,
            ["WORDMCP_DECISION_ENDPOINT"] = null,
            ["WORDMCP_DECISION_FORMAT"] = null,
            ["WORDMCP_DECISION_MODEL"] = null,
            ["WORDMCP_DECISION_AUTH"] = null,
            ["WORDMCP_DECISION_ESCALATE"] = null
        };

        try
        {
            var (enableCode, enableOutput) = await RunCliWithCapturedStdoutAsync(
                cliExe, ["decision", "enable"], environment: environment);
            Assert.Equal(0, enableCode);
            using (var enabled = JsonDocument.Parse(enableOutput))
            {
                Assert.True(enabled.RootElement.GetProperty("enabled").GetBoolean());
                Assert.Equal("config", enabled.RootElement.GetProperty("enabledSource").GetString());
            }

            const string endpoint = "http://127.0.0.1:12345/decisions";
            var (setCode, setOutput) = await RunCliWithCapturedStdoutAsync(
                cliExe,
                ["decision", "set", "--endpoint", endpoint, "--format", "decisions", "--model", "test-model", "--auth", "none", "--escalate", "none"],
                environment: environment);
            Assert.Equal(0, setCode);
            using (var configured = JsonDocument.Parse(setOutput))
            {
                Assert.Equal(endpoint, configured.RootElement.GetProperty("endpoint").GetString());
                Assert.Equal("decisions", configured.RootElement.GetProperty("format").GetString());
                Assert.Equal("test-model", configured.RootElement.GetProperty("model").GetString());
                Assert.False(configured.RootElement.GetProperty("requiresAllowCloud").GetBoolean());
            }

            var (statusCode, statusOutput) = await RunCliWithCapturedStdoutAsync(
                cliExe, ["decision", "status"], environment: environment);
            Assert.Equal(0, statusCode);
            using (var status = JsonDocument.Parse(statusOutput))
            {
                Assert.True(status.RootElement.GetProperty("enabled").GetBoolean());
                Assert.Equal(configPath, status.RootElement.GetProperty("configPath").GetString());
            }

            var (disableCode, disableOutput) = await RunCliWithCapturedStdoutAsync(
                cliExe, ["decision", "disable"], environment: environment);
            Assert.Equal(0, disableCode);
            using (var disabled = JsonDocument.Parse(disableOutput))
            {
                Assert.False(disabled.RootElement.GetProperty("enabled").GetBoolean());
            }

            var (offCode, offOutput) = await RunCliWithCapturedStdoutAsync(
                cliExe, ["decision", "status"], environment: environment);
            Assert.Equal(0, offCode);
            using var off = JsonDocument.Parse(offOutput);
            Assert.False(off.RootElement.GetProperty("enabled").GetBoolean());
        }
        finally
        {
            if (File.Exists(configPath))
            {
                File.Delete(configPath);
            }
        }
    }

    [Fact]
    public void StripQuietFlagsRemovesQuietOnlyBeforeOptionTerminator()
    {
        var stripped = Program.StripQuietFlags(
            ["-q", "paragraph", "add", "--quiet", "--", "-q", "--quiet"]);

        Assert.Equal(["paragraph", "add", "--", "-q", "--quiet"], stripped);
    }

    [Fact]
    public void SessionRequestsPreservePathsOptionsAndCloseDefaults()
    {
        var open = CliArguments.OpenSession("open", [@"C:\My Docs\draft.docx", "--show", "--timeout=90"]);
        Assert.Equal("session.open", open.Command);
        Assert.Equal("""{"filePath":"C:\\My Docs\\draft.docx","visible":true,"timeoutSeconds":90}""", open.Args);
        var create = CliArguments.OpenSession("create", ["--file=relative.docx", "--visible=false"]);
        Assert.Equal("session.create", create.Command);
        Assert.Equal("""{"filePath":"relative.docx","visible":false}""", create.Args);
        Assert.Equal("""{"save":false}""", CliArguments.CloseSession(["s1"]).Args);
        var close = CliArguments.CloseSession(["-s", "s2", "--save"]);
        Assert.Equal("s2", close.SessionId);
        Assert.Equal("""{"save":true}""", close.Args);
        Assert.Throws<CliUsageException>(() => CliArguments.OpenSession("open", ["test.docx", "--timeout", "0"]));
        Assert.Throws<CliUsageException>(() => CliArguments.CloseSession(["s1", "--save=maybe"]));
    }

    [Fact]
    public void BatchNormalizeArgsMapsCamelAndKebabKeysToSnakeCase()
    {
        var categories = CliCatalog.Load();
        using var doc = JsonDocument.Parse(
            """{"searchText":"draft","replace-text":"final","matchCase":true}""");

        var normalized = BatchRunner.NormalizeArgs(
            "text.replace",
            doc.RootElement,
            categories);

        using var parsed = JsonDocument.Parse(Assert.IsType<string>(normalized));
        Assert.Equal("draft", parsed.RootElement.GetProperty("search_text").GetString());
        Assert.Equal("final", parsed.RootElement.GetProperty("replace_text").GetString());
        Assert.True(parsed.RootElement.GetProperty("match_case").GetBoolean());
    }

    [Fact]
    public void BatchParseCommandsSupportsJsonArrayAndNdjson()
    {
        var fromArray = BatchRunner.ParseCommands(
            """[{"command":"session.list"},{"command":"document.get-info","sessionId":"s1"}]""");
        var fromNdjson = BatchRunner.ParseCommands(
            """
            {"command":"session.list"}
            {"command":"document.get-info","sessionId":"s1"}
            """);

        Assert.Equal(2, fromArray.Count);
        Assert.Equal(2, fromNdjson.Count);
        Assert.Equal("document.get-info", fromNdjson[1].Command);
        Assert.Equal("s1", fromNdjson[1].SessionId);
    }

    [Theory]
    [InlineData("continue", 3)]
    [InlineData("stop", 2)]
    [InlineData("disconnect", 2)]
    [InlineData("malformed", 2)]
    public async Task BatchUsesOnePipeWithoutPingsAndStopsOnLostReplies(string mode, int expectedResults)
    {
        var pipeName = ServiceSecurity.GetPrivatePipeName(Guid.NewGuid().ToString("N"));
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        await using var server = ServiceSecurity.CreateSecureServer(pipeName);
        var args = new List<string> { "-q", "batch", "--pipe-name", pipeName };
        if (mode == "stop")
        {
            args.Add("--stop-on-error");
        }

        var run = RunCliWithCapturedStdoutAsync(
            Path.Combine(AppContext.BaseDirectory, "wordcli.exe"), args,
            """
            {"command":"file.create"}
            {"command":"paragraph.add","args":{"text":"test"}}
            {"command":"session.close"}
            """);
        await server.WaitForConnectionAsync(timeout.Token);
        using var reader = new StreamReader(server, Encoding.UTF8, false, 4096, leaveOpen: true);
        async Task<ServiceRequest> ReadAsync()
        {
            var line = await reader.ReadLineAsync(timeout.Token);
            return Assert.IsType<ServiceRequest>(ServiceProtocol.Deserialize<ServiceRequest>(Assert.IsType<string>(line)));
        }

        async Task ReplyAsync(string line)
            => await server.WriteAsync(Encoding.UTF8.GetBytes(line + "\n"), timeout.Token);

        Assert.Equal("session.create", (await ReadAsync()).Command);
        await ReplyAsync(ServiceProtocol.Serialize(ServiceResponse.Ok(new { sessionId = "test-session" })));
        var second = await ReadAsync();
        Assert.Equal("paragraph.add", second.Command);
        Assert.Equal("test-session", second.SessionId);
        if (mode == "disconnect")
        {
            server.Disconnect();
        }
        else
        {
            await ReplyAsync(mode == "malformed" ? "{}" : ServiceProtocol.Serialize(ServiceResponse.Fail("rejected")));
            if (mode == "continue")
            {
                Assert.Equal("session.close", (await ReadAsync()).Command);
                await ReplyAsync(ServiceProtocol.Serialize(ServiceResponse.Ok(new { closed = true })));
            }

            Assert.Null(await reader.ReadLineAsync(timeout.Token));
        }

        var (code, stdout) = await run;
        Assert.Equal(1, code);
        var lines = stdout.Split('\n');
        Assert.Equal(expectedResults, lines.Length);
        using var failed = JsonDocument.Parse(lines[1]);
        Assert.Equal(1, failed.RootElement.GetProperty("index").GetInt32());
        Assert.False(failed.RootElement.GetProperty("success").GetBoolean());
        var error = failed.RootElement.GetProperty("error").GetString();
        Assert.Contains(mode is "disconnect" or "malformed" ? "outcome unknown" : "rejected", error, StringComparison.Ordinal);
    }

    [Fact]
    public void NativeToolUsesManagedArgumentValidationAndDoesNotWriteFilesInDaemon()
    {
        static ServiceRequest Translate(params string[] args) => Program.TranslateNativeRequest(new ServiceRequest
        {
            Command = "cli.tool.v1",
            Args = JsonSerializer.Serialize(args)
        });

        var request = Translate("text", "replace", "-s", "s1", "--search-text", "old", "--replace-text", "new");
        Assert.Equal("text.replace", request.Command);
        Assert.Equal("s1", request.SessionId);
        using var parsed = JsonDocument.Parse(Assert.IsType<string>(request.Args));
        Assert.Equal("new", parsed.RootElement.GetProperty("replace_text").GetString());
        Assert.Throws<ArgumentException>(() => Translate("text", "replace", "-s", "s1"));
        Assert.Throws<ArgumentException>(() => Translate("document", "get-info", "-s", "s1", "-o", "out.json"));
        Assert.Throws<ArgumentException>(() => Translate("service", "stop"));
    }

    [Fact]
    public async Task AutoStartDoesNotHoldRedirectedStandardOutputOpen()
    {
        var pipeName = $"WordMcp-cli-test-{Guid.NewGuid():N}";
        var cliExe = Path.Combine(AppContext.BaseDirectory, "wordcli.exe");
        Assert.True(File.Exists(cliExe), $"Expected CLI executable at '{cliExe}'.");

        try
        {
            var (startExit, startStdout) = await RunCliWithCapturedStdoutAsync(
                cliExe,
                ["-q", "service", "start", "--pipe-name", pipeName]);

            Assert.Equal(0, startExit);
            using var startJson = JsonDocument.Parse(startStdout);
            Assert.True(startJson.RootElement.GetProperty("success").GetBoolean());
            Assert.True(startJson.RootElement.GetProperty("running").GetBoolean());
            Assert.Equal("running", startJson.RootElement.GetProperty("state").GetString());

            var (listExit, listStdout) = await RunCliWithCapturedStdoutAsync(
                cliExe,
                ["list-actions", "text"]);

            Assert.Equal(0, listExit);
            using var listJson = JsonDocument.Parse(listStdout);
            Assert.True(listJson.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal("text", listJson.RootElement.GetProperty("command").GetString());

            var (schemaExit, schemaStdout) = await RunCliWithCapturedStdoutAsync(
                cliExe,
                ["schema", "table", "format-cell"]);

            Assert.Equal(0, schemaExit);
            using var schemaJson = JsonDocument.Parse(schemaStdout);
            Assert.True(schemaJson.RootElement.GetProperty("success").GetBoolean());
            Assert.Equal("table", schemaJson.RootElement.GetProperty("category").GetString());
            Assert.Equal("table.format-cell", schemaJson.RootElement.GetProperty("action").GetProperty("command").GetString());
        }
        finally
        {
            _ = await RunCliWithCapturedStdoutAsync(
                cliExe,
                ["service", "stop", "--pipe-name", pipeName]);
        }
    }

    private static async Task<(int ExitCode, string Stdout)> RunCliWithCapturedStdoutAsync(
        string executable,
        IReadOnlyList<string> args,
        string? stdin = null,
        IReadOnlyDictionary<string, string?>? environment = null)
    {
        var startInfo = new ProcessStartInfo(executable)
        {
            UseShellExecute = false,
            RedirectStandardInput = stdin is not null,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true
        };

        foreach (var arg in args)
        {
            startInfo.ArgumentList.Add(arg);
        }

        if (environment is not null)
        {
            foreach (var (name, value) in environment)
            {
                if (value is null)
                {
                    startInfo.Environment.Remove(name);
                }
                else
                {
                    startInfo.Environment[name] = value;
                }
            }
        }

        using var process = Process.Start(startInfo)
            ?? throw new InvalidOperationException("Failed to start wordcli process.");

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var stdoutTask = process.StandardOutput.ReadToEndAsync(timeout.Token);
        var stderrTask = process.StandardError.ReadToEndAsync(timeout.Token);
        if (stdin is not null)
        {
            await process.StandardInput.WriteAsync(stdin.AsMemory(), timeout.Token);
            process.StandardInput.Close();
        }
        await process.WaitForExitAsync(timeout.Token);

        var stdout = await stdoutTask;
        _ = await stderrTask;
        return (process.ExitCode, stdout.Trim());
    }
}
