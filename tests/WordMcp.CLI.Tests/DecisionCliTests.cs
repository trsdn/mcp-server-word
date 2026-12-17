using System.Diagnostics;
using System.Text.Json;
using WordMcp.Service;
using Xunit;

namespace WordMcp.CLI.Tests;

[CollectionDefinition("CliDecisionEnvironment", DisableParallelization = true)]
public sealed class CliDecisionEnvironmentDefinition;

[Collection("CliDecisionEnvironment")]
public sealed class DecisionCliTests
{
    [Fact]
    public void ChooseRequestKeepsTheExistingWireFormatWithoutOverrides()
    {
        using var environment = LoopbackDecisions();

        var request = Program.BuildChooseRequest(["-s", "s1", "--goal", "Which paragraph is the title?"]);

        Assert.Equal("decision.choose", request.Command);
        Assert.Equal("s1", request.SessionId);
        Assert.Equal("cli", request.Source);
        Assert.Equal("""{"goal":"Which paragraph is the title?","allowCloud":false,"threshold":0.75}""", request.Args);
    }

    [Fact]
    public void ChooseRequestCarriesPerCallOverrides()
    {
        using var environment = LoopbackDecisions();

        var request = Program.BuildChooseRequest(
            ["--session=s1", "--goal", "g", "--model", "custom-model", "--escalate=none", "--threshold", "0.9"]);

        Assert.Equal(
            """{"goal":"g","allowCloud":false,"threshold":0.9,"model":"custom-model","escalate":"none"}""",
            request.Args);
    }

    [Fact]
    public void ChoosePreCheckAppliesTheOverridesBeforeContactingTheService()
    {
        using var environment = LoopbackDecisions();

        var account = Assert.Throws<ArgumentException>(() =>
            Program.BuildChooseRequest(["-s", "s1", "--goal", "g", "--account", "octo-cat"]));
        Assert.Contains("only applies to gh authentication", account.Message, StringComparison.Ordinal);

        var cloud = Assert.Throws<InvalidOperationException>(() =>
            Program.BuildChooseRequest(["-s", "s1", "--goal", "g", "--model", "luna"]));
        Assert.Contains("cloud consent", cloud.Message, StringComparison.Ordinal);

        var request = Program.BuildChooseRequest(["-s", "s1", "--goal", "g", "--model", "luna", "--allow-cloud"]);
        Assert.Contains("\"model\":\"luna\"", request.Args, StringComparison.Ordinal);
    }

    [Fact]
    public void AllowedOperationsUseAnExclusiveRunModeOnBothClients()
    {
        using var environment = LoopbackDecisions();
        const string approved = """[{"label":"Read title","action":"shape.read","args":{"name":"Title"}}]""";
        string[] args = ["-s", "s1", "--goal", "Review", "--allowed", approved];
        var request = Program.BuildRunRequest(args, TextReader.Null);
        Assert.Equal(request.Args, TranslateDecision(["run", .. args]).Args);
        using var data = JsonDocument.Parse(request.Args!);
        Assert.False(data.RootElement.TryGetProperty("steps", out _));
        Assert.Equal(approved, data.RootElement.GetProperty("allowed").GetRawText());
        Assert.Throws<CliUsageException>(() =>
            Program.BuildRunRequest([.. args, "--steps", """["do something else"]"""], TextReader.Null));
    }

    [Fact]
    public void RunRequestCombinesStepsAndStepsJson()
    {
        using var environment = LoopbackDecisions();

        var request = Program.BuildRunRequest(
            ["-s", "s1", "--goal", "Format the report", "--steps", """[{"text":"Make the title a heading","args":{"style":"Heading 1"}}]""", "--steps-json", "-"],
            new StringReader("""[{"text":"Center the summary","args":{"alignment":"center"}}]"""));

        Assert.Equal("decision.run", request.Command);
        Assert.Equal("s1", request.SessionId);
        Assert.Equal(
            """{"goal":"Format the report","allowCloud":false,"threshold":0.75,"steps":[{"text":"Make the title a heading","args":{"style":"Heading 1"}},{"text":"Center the summary","args":{"alignment":"center"}}]}""",
            request.Args);
    }

    [Theory]
    [InlineData("""["Make the title a heading"]""")]
    [InlineData("""[{"text":"Make the title a heading"}]""")]
    [InlineData("""[{"text":"Make the title a heading","args":{}}]""")]
    public void RunRequestRejectsStepsWithoutArgs(string steps)
    {
        using var environment = LoopbackDecisions();

        var exception = Assert.Throws<CliUsageException>(
            () => Program.BuildRunRequest(["-s", "s1", "--goal", "g", "--steps", steps], TextReader.Null));
        Assert.StartsWith("steps[0].args is required", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ChooseExecuteRejectsStepsWithoutArgsButASuggestionDoesNot()
    {
        using var environment = LoopbackDecisions();
        string[] choose = ["-s", "s1", "--goal", "g", "--steps", """["Make the title a heading"]"""];

        Assert.Equal("decision.choose", Program.BuildChooseRequest(choose).Command);
        var exception = Assert.Throws<CliUsageException>(() => Program.BuildChooseRequest([.. choose, "--execute"]));
        Assert.StartsWith("steps[0].args is required", exception.Message, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0)]
    [InlineData(21)]
    public void RunRequestRequiresOneToTwentySteps(int count)
    {
        using var environment = LoopbackDecisions();
        var args = new List<string> { "-s", "s1", "--goal", "g" };
        for (var i = 0; i < count; i++)
        {
            args.AddRange(["--steps", $$$"""[{"text":"step {{{i}}}","args":{"alignment":"center"}}]"""]);
        }

        var exception = Assert.Throws<CliUsageException>(() => Program.BuildRunRequest([.. args], TextReader.Null));
        Assert.Equal("run needs 1-20 steps. Use --steps '<JSON array>' or --steps-json <FILE|->.", exception.Message);
    }

    [Fact]
    public void RunRequestRejectsUnknownStepArguments()
    {
        using var environment = LoopbackDecisions();

        var exception = Assert.Throws<CliUsageException>(() => Program.BuildRunRequest(
            ["-s", "s1", "--goal", "g", "--steps-json", "-"],
            new StringReader("""[{"text":"Format","args":{"mystery":1}}]""")));
        Assert.Equal("Unknown argument 'mystery' in --steps-json[0].args.", exception.Message);
    }

    [Fact]
    public void VerifyRequestRequiresAnExpectation()
    {
        using var environment = LoopbackDecisions();

        Assert.Equal(
            "An expectation is required. Use --expect <TEXT>.",
            Assert.Throws<CliUsageException>(() => Program.BuildVerifyRequest(["-s", "s1"])).Message);

        var request = Program.BuildVerifyRequest(["-s", "s1", "--expect", "The title is a heading", "--threshold=0.8"]);
        Assert.Equal("decision.verify", request.Command);
        Assert.Equal("""{"expectation":"The title is a heading","allowCloud":false,"threshold":0.8}""", request.Args);
    }

    [Fact]
    public void NativeBatchPreflightAppliesConsentAndOverridesBeforeAnyStep()
    {
        using var environment = LoopbackDecisions();
        const string batch = """
            {"command":"paragraph.add","args":{"text":"not executed"}}
            {"command":"decision.verify","args":{"model":"luna","allowCloud":false}}
            """;

        var denied = BatchRunner.PrepareNativeBatch(batch, []);
        Assert.False(denied.Success);
        Assert.Contains("cloud consent", denied.ErrorMessage, StringComparison.Ordinal);
        Assert.Null(denied.Result);
        Assert.True(BatchRunner.PrepareNativeBatch(batch.Replace("false", "true", StringComparison.Ordinal), []).Success);

        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "off");
        Assert.Contains("Decisions are off", BatchRunner.PrepareNativeBatch(batch, []).ErrorMessage, StringComparison.Ordinal);
    }

    [Fact]
    public void NativeDecisionRequestsMatchTheManagedRequests()
    {
        using var environment = LoopbackDecisions();

        string[] choose = ["-s", "s1", "--goal", "g", "--steps", """["Make the title a heading"]"""];
        AssertSame(Program.BuildChooseRequest(choose), TranslateDecision(["choose", .. choose]));
        string[] run = ["-s", "s1", "--goal", "g", "--steps", """[{"text":"Make the title a heading","args":{"style":"Heading 1"}}]"""];
        AssertSame(Program.BuildRunRequest(run, TextReader.Null), TranslateDecision(["run", .. run]));
        string[] verify = ["-s", "s1", "--expect", "The title is a heading"];
        AssertSame(Program.BuildVerifyRequest(verify), TranslateDecision(["verify", .. verify]));
        Assert.Equal("decision.status", TranslateDecision("decision", "status").Command);

        Assert.Equal(
            "A goal is required. Use --goal <TEXT>.",
            Assert.Throws<ArgumentException>(() => TranslateDecision("choose", "-s", "s1")).Message);
        Assert.Throws<ArgumentException>(() => TranslateDecision("run", "-s", "s1", "--goal", "g", "--steps-json", "steps.json"));
        Assert.Throws<ArgumentException>(() => TranslateDecision("decision", "enable"));

        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "off");
        Assert.Contains(
            "Decisions are off",
            Assert.Throws<ArgumentException>(() => TranslateDecision(["verify", .. verify])).Message,
            StringComparison.Ordinal);

        static void AssertSame(ServiceRequest expected, ServiceRequest actual)
        {
            Assert.Equal(expected.Command, actual.Command);
            Assert.Equal(expected.SessionId, actual.SessionId);
            Assert.Equal(expected.Args, actual.Args);
            Assert.Equal(expected.Source, actual.Source);
        }
    }

    [Fact]
    public async Task DecisionSetWithoutOptionsShowsHelpAndSavesNothing()
    {
        var configPath = Path.Combine(AppContext.BaseDirectory, $"decision-config-{Guid.NewGuid():N}.json");
        var environment = new Dictionary<string, string?>
        {
            ["WORDMCP_DECISION_CONFIG"] = configPath,
            ["WORDMCP_DECISIONS"] = null,
            ["WORDMCP_DECISION_ENDPOINT"] = null,
            ["WORDMCP_DECISION_FORMAT"] = null,
            ["WORDMCP_DECISION_MODEL"] = null,
            ["WORDMCP_DECISION_AUTH"] = null,
            ["WORDMCP_DECISION_ACCOUNT"] = null,
            ["WORDMCP_DECISION_ESCALATE"] = null
        };

        try
        {
            var (emptyCode, emptyOutput) = await RunCliAsync(["decision", "set"], environment);
            Assert.Equal(1, emptyCode);
            Assert.Contains("--preset ms11|luna", emptyOutput, StringComparison.Ordinal);
            Assert.False(File.Exists(configPath));

            var (helpCode, helpOutput) = await RunCliAsync(["decision", "set", "--help"], environment);
            Assert.Equal(0, helpCode);
            Assert.Contains("--account <gh login>", helpOutput, StringComparison.Ordinal);
            Assert.False(File.Exists(configPath));

            var (setCode, setOutput) = await RunCliAsync(
                ["decision", "set", "--preset", "luna", "--account", "octo-cat"], environment);
            Assert.Equal(0, setCode);
            using var status = JsonDocument.Parse(setOutput);
            Assert.Equal("gpt-6-luna-decisions", status.RootElement.GetProperty("model").GetString());
            Assert.Equal("octo-cat", status.RootElement.GetProperty("account").GetString());
            Assert.True(File.Exists(configPath));
        }
        finally
        {
            File.Delete(configPath);
        }
    }

    private static ServiceRequest TranslateDecision(params string[] args)
        => Program.TranslateNativeRequest(new ServiceRequest
        {
            Command = "cli.decision.v1",
            Args = JsonSerializer.Serialize(args)
        });

    private static EnvironmentScope LoopbackDecisions()
        => new(new Dictionary<string, string?>
        {
            ["WORDMCP_DECISIONS"] = "on",
            ["WORDMCP_DECISION_ENDPOINT"] = "http://127.0.0.1:9/",
            ["WORDMCP_DECISION_FORMAT"] = "systemone",
            ["WORDMCP_DECISION_MODEL"] = "localhost-fixture",
            ["WORDMCP_DECISION_AUTH"] = "none",
            ["WORDMCP_DECISION_ACCOUNT"] = null,
            ["WORDMCP_DECISION_ESCALATE"] = "none",
            ["WORDMCP_DECISION_CONFIG"] = Path.Combine(AppContext.BaseDirectory, $"missing-decision-{Guid.NewGuid():N}.json")
        });

    private static async Task<(int ExitCode, string Stdout)> RunCliAsync(
        IReadOnlyList<string> args,
        IReadOnlyDictionary<string, string?> environment)
    {
        var startInfo = new ProcessStartInfo(Path.Combine(AppContext.BaseDirectory, "wordcli.exe"))
        {
            UseShellExecute = false,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true
        };

        foreach (var arg in args)
        {
            startInfo.ArgumentList.Add(arg);
        }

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

        using var process = Process.Start(startInfo)
            ?? throw new InvalidOperationException("Failed to start wordcli process.");
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var stdout = process.StandardOutput.ReadToEndAsync(timeout.Token);
        var stderr = process.StandardError.ReadToEndAsync(timeout.Token);
        await process.WaitForExitAsync(timeout.Token);
        _ = await stderr;
        return (process.ExitCode, (await stdout).Trim());
    }

    private sealed class EnvironmentScope : IDisposable
    {
        private readonly Dictionary<string, string?> prior;

        public EnvironmentScope(Dictionary<string, string?> values)
        {
            prior = values.Keys.ToDictionary(name => name, Environment.GetEnvironmentVariable, StringComparer.Ordinal);
            foreach (var (name, value) in values)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }

        public void Dispose()
        {
            foreach (var (name, value) in prior)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }
}
