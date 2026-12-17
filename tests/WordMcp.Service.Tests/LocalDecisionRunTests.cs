using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using LocalDecisions;
using Xunit;

namespace WordMcp.Service.Tests;

[Collection("DecisionEnvironment")]
public sealed class LocalDecisionRunTests
{
    private static readonly string[] Actions = ["sheet.rename", "sheet.delete"];

    private const string Allowed = """
        [
          {"label":"Set the total","action":"table.set-cell","args":{"index":1,"row":2,"column":1,"text":"private-value"}},
          {"label":"Read the introduction","action":"bookmark.get-text","args":{"name":"private-bookmark"}}
        ]
        """;

    [Fact]
    public async Task AllowedRunOrdersWholeOperationsAndSharesNoSelectorsValuesOrResults()
    {
        using var server = new FixtureServer(
            """{"answers":{"q0":{"choice":"c1","confidence":0.95,"args":{"name":"other"}}}}""",
            """{"answers":{"q0":{"choice":"c0","confidence":0.99}}}""");
        var dispatched = new List<AllowedAction>();
        var result = await LocalDecision.RunAllowedAsync("Read the introduction before updating the total", Allowed,
            WordMcpService.ValidateAllowed, (operation, _) =>
            {
                dispatched.Add(operation);
                return Task.FromResult<object?>("private-result");
            });

        Assert.Equal("completed", result.Outcome);
        Assert.Equal(2, result.CompletedSteps);
        Assert.Equal(["bookmark.get-text", "table.set-cell"], dispatched.Select(a => a.Action));
        Assert.Equal("private-bookmark", dispatched[0].Args.GetProperty("name").GetString());
        Assert.Equal("private-value", dispatched[1].Args.GetProperty("text").GetString());
        Assert.All(server.Requests, body => Assert.DoesNotContain("private-", body, StringComparison.Ordinal));
        using var second = JsonDocument.Parse(server.Requests[1]);
        var options = second.RootElement.GetProperty("questions").GetProperty("q0").GetProperty("criteria");
        Assert.False(options.TryGetProperty("c1", out _));
        Assert.Contains("Read the introduction", second.RootElement.GetProperty("state").GetString(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("c2", 0.99)]
    [InlineData("c0", 0.30)]
    public async Task AllowedRunCannotFinishOrActOnAnUncertainFirstChoice(string choice, double confidence)
    {
        using var server = new FixtureServer(
            JsonSerializer.Serialize(new { answers = new { q0 = new { choice, confidence } } }));
        var result = await LocalDecision.RunAllowedAsync("Set the total", Allowed, WordMcpService.ValidateAllowed,
            (_, _) => throw new InvalidOperationException("Unexpected execution"));
        Assert.Equal("abstained", result.Outcome);
        Assert.Equal(0, result.CompletedSteps);
    }

    [Fact]
    public async Task AllowedRunRetainsCompletedWorkWhenTheNextObjectDisappears()
    {
        using var server = new FixtureServer(
            """{"answers":{"q0":{"choice":"c0","confidence":0.95}}}""",
            """{"answers":{"q0":{"choice":"c1","confidence":0.99}}}""");
        var result = await LocalDecision.RunAllowedAsync("Set the total then read", Allowed, WordMcpService.ValidateAllowed,
            (operation, _) => operation.Action == "table.set-cell"
                ? Task.FromResult<object?>("saved")
                : throw new KeyNotFoundException("Bookmark gone"));
        Assert.Equal("stale", result.Outcome);
        Assert.Equal(1, result.CompletedSteps);
        Assert.Equal("saved", result.Steps[0].Result);
        Assert.Equal("Bookmark gone", result.Steps[1].Error);
    }

    [Theory]
    [InlineData("c0", "abstained")]
    [InlineData("c2", "completed")]
    [InlineData("c999", "abstained")]
    [InlineData("none", "abstained")]
    public async Task AllowedRunCannotReuseOrInventAChoice(string next, string expected)
    {
        using var server = new FixtureServer(
            """{"answers":{"q0":{"choice":"c0","confidence":0.95}}}""",
            JsonSerializer.Serialize(new { answers = new { q0 = new { choice = next, confidence = 0.95 } } }));
        var calls = 0;
        var result = await LocalDecision.RunAllowedAsync("Set the total", Allowed, WordMcpService.ValidateAllowed,
            (_, _) => Task.FromResult<object?>(++calls));
        Assert.Equal(expected, result.Outcome);
        Assert.Equal(1, calls);
        Assert.Equal(1, result.CompletedSteps);
    }

    [Theory]
    [InlineData("""{"label":"Extra","action":"session.close","args":{}}""")]
    [InlineData("""{"label":"Extra","action":"content-control.set-text","args":{"tag":"all","text":"x"}}""")]
    [InlineData("""{"label":"Extra","action":"shape.read","args":{"name":"Title","session":"other"}}""")]
    [InlineData("""{"label":"Extra","action":"table.read","args":{"index":0}}""")]
    [InlineData("""{"label":"Extra","action":"table.read","args":{"index":1,"index":2}}""")]
    [InlineData("""{"label":"set the TOTAL","action":"table.read","args":{"index":1}}""")]
    [InlineData("""{"label":"Extra","action":"bookmark.get-text","args":{"name":"private-bookmark"}}""")]
    public async Task AllowedRunPreflightsTheEntireListBeforeInference(string invalid)
    {
        using var server = new FixtureServer();
        await Assert.ThrowsAsync<ArgumentException>(() => LocalDecision.RunAllowedAsync("Fill in the form",
            Allowed.TrimEnd()[..^1] + "," + invalid + "]", WordMcpService.ValidateAllowed,
            (_, _) => throw new InvalidOperationException("Unexpected execution")));
        Assert.Empty(server.Requests);
    }

    [Fact]
    public async Task RunResolvesEachStepAgainstTheStateTheStepBeforeLeft()
    {
        using var server = new FixtureServer(
            """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c0","confidence":0.9}}}""",
            """{"answers":{"q0":{"choice":"c1","confidence":0.95},"q1":{"choice":"c1","confidence":0.9}}}""");
        var targets = new Dictionary<string, string> { ["s1"] = "Sheet1", ["s2"] = "Draft" };
        var acted = new List<string>();

        var result = await LocalDecision.RunAsync("tidy the workbook", "sheet",
            [new RunStepInput("Rename Sheet1 to Summary"), new RunStepInput("Delete the draft sheet")],
            _ => Task.FromResult(new RunObservation(new Dictionary<string, string>(targets), Actions, string.Join("|", targets.Values))),
            (step, target, action, _) =>
            {
                acted.Add($"{target}:{action}");
                if (action == "sheet.rename") targets[target] = "Summary";
                return Task.FromResult<object?>(new { ok = true });
            });

        Assert.Equal("completed", result.Outcome);
        Assert.Equal(2, result.CompletedSteps);
        Assert.Equal(["s1:sheet.rename", "s2:sheet.delete"], acted);
        var secondRequest = server.Requests[1];
        Assert.Contains("\"c0\":\"Summary\"", secondRequest, StringComparison.Ordinal);
        Assert.DoesNotContain("\"c0\":\"Sheet1\"", secondRequest, StringComparison.Ordinal);
        Assert.Contains("Rename Sheet1 to Summary", secondRequest, StringComparison.Ordinal);
        Assert.True(result.TimingsMs.ContainsKey("observe") && result.TimingsMs.ContainsKey("act"));
    }

    [Fact]
    public async Task RunStopsAsStuckWhenTheSameActionRepeatsOnAnUnchangedState()
    {
        const string same = """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c0","confidence":0.9}}}""";
        using var server = new FixtureServer(same, same);
        var acted = 0;

        var result = await LocalDecision.RunAsync("rename", "sheet",
            [new RunStepInput("Rename the first sheet"), new RunStepInput("Rename the first sheet again")],
            _ => Task.FromResult(new RunObservation(new Dictionary<string, string> { ["s1"] = "Sheet1" }, Actions, "unchanged")),
            (_, _, _, _) =>
            {
                acted++;
                return Task.FromResult<object?>(null);
            });

        Assert.Equal("stuck", result.Outcome);
        Assert.Equal(1, acted);
        Assert.Equal("stuck", result.Steps[1].Outcome);
    }

    [Fact]
    public async Task RunReobservesOnceWhenTheTargetVanishedAndThenReportsStale()
    {
        const string first = """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c1","confidence":0.9}}}""";
        using var server = new FixtureServer(first, first);
        var observed = 0;

        var result = await LocalDecision.RunAsync("delete", "sheet", [new RunStepInput("Delete Sheet1")],
            _ =>
            {
                observed++;
                return Task.FromResult(new RunObservation(new Dictionary<string, string> { ["s1"] = "Sheet1" }, Actions));
            },
            (_, _, _, _) => throw new StaleTargetException("Sheet1 is gone."));

        Assert.Equal("stale", result.Outcome);
        Assert.Equal(2, observed);
        Assert.Equal("Sheet1 is gone.", result.Steps[0].Error);
    }

    [Fact]
    public async Task RunReportsTheFailingStepAndKeepsCompletedOnes()
    {
        const string answer = """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c0","confidence":0.9}}}""";
        using var server = new FixtureServer(answer, answer);
        var signature = 0;

        var result = await LocalDecision.RunAsync("rename", "sheet",
            [new RunStepInput("Rename it"), new RunStepInput("Rename it to a taken name")],
            _ => Task.FromResult(new RunObservation(new Dictionary<string, string> { ["s1"] = "Sheet1" }, Actions, (signature++).ToString(System.Globalization.CultureInfo.InvariantCulture))),
            (step, _, _, _) => step.Text.Contains("taken", StringComparison.Ordinal)
                ? throw new InvalidOperationException("Name already exists.")
                : Task.FromResult<object?>(null));

        Assert.Equal("failed", result.Outcome);
        Assert.Equal(1, result.CompletedSteps);
        Assert.Equal("Name already exists.", result.Steps[1].Error);
    }

    [Fact]
    public async Task RunKeepsCompletedStepsWhenReadingTheStateFails()
    {
        const string answer = """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c0","confidence":0.9}}}""";
        using var server = new FixtureServer(answer);
        var observations = 0;

        var result = await LocalDecision.RunAsync("rename", "sheet",
            [new RunStepInput("Rename it"), new RunStepInput("Rename it again")],
            _ => observations++ == 0
                ? Task.FromResult(new RunObservation(new Dictionary<string, string> { ["s1"] = "Sheet1" }, Actions, "a"))
                : throw new InvalidOperationException("The workbook was closed."),
            (_, _, _, _) => Task.FromResult<object?>(null));

        Assert.Equal("failed", result.Outcome);
        Assert.Equal(1, result.CompletedSteps);
        Assert.Equal(2, result.Steps.Count);
        Assert.Contains("The workbook was closed.", result.Steps[1].Error, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(0.9, "verified")]
    [InlineData(0.1, "not-verified")]
    [InlineData(0.5, "uncertain")]
    public async Task VerifyClassifiesTheProbabilityAgainstTheThreshold(double probability, string expected)
    {
        using var server = new FixtureServer(
            "{\"answers\":{\"verified\":{\"noul\":" + probability.ToString(System.Globalization.CultureInfo.InvariantCulture) + "}}}");

        var result = await LocalDecision.VerifyAsync("Sheet1 is renamed", "workbook", """{"sheets":["Summary"]}""");

        Assert.Equal(expected, result.Outcome);
        Assert.Equal(probability, result.Probability);
        Assert.Contains("\"noul\"", server.Requests[0], StringComparison.Ordinal);
    }

    [Fact]
    public async Task PerCallModelOverrideAppliesOnlyInsideItsScope()
    {
        const string answer = """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c0","confidence":0.9}}}""";
        using var server = new FixtureServer(answer, answer);
        var targets = new Dictionary<string, string> { ["s1"] = "Sheet1" };

        using (LocalDecision.Override(model: "override-model"))
        {
            await LocalDecision.ChooseAsync("rename", "sheet", targets, Actions);
        }

        await LocalDecision.ChooseAsync("rename", "sheet", targets, Actions);

        Assert.Contains("\"override-model\"", server.Requests[0], StringComparison.Ordinal);
        Assert.Contains("\"localhost-fixture\"", server.Requests[1], StringComparison.Ordinal);
    }

    [Fact]
    public void ConfigureRequiresAValueAndPresetsSetTheWholeEndpoint()
    {
        var path = Path.Combine(Path.GetTempPath(), $"decision-{Guid.NewGuid():N}.json");
        var prior = Environment.GetEnvironmentVariable("WORDMCP_DECISION_CONFIG");
        Environment.SetEnvironmentVariable("WORDMCP_DECISION_CONFIG", path);
        try
        {
            Assert.Throws<ArgumentException>(() => LocalDecision.Configure());
            Assert.False(File.Exists(path));
            Assert.Throws<ArgumentException>(() => LocalDecision.Configure(account: "--evil"));
            Assert.False(File.Exists(path));

            var status = JsonSerializer.SerializeToElement(LocalDecision.Configure(preset: "luna", account: "octo-cat_1"));

            Assert.Equal("decisions", status.GetProperty("format").GetString());
            Assert.Equal("gpt-6-luna-decisions", status.GetProperty("model").GetString());
            Assert.Equal("octo-cat_1", status.GetProperty("account").GetString());
            Assert.Equal(JsonValueKind.Null, status.GetProperty("escalation").ValueKind);

            status = JsonSerializer.SerializeToElement(LocalDecision.Configure(preset: "ms11"));

            Assert.Equal("microsoft-decision-1-1", status.GetProperty("model").GetString());
            Assert.Equal("octo-cat_1", status.GetProperty("account").GetString());
            Assert.Equal("gpt-6-luna-decisions", status.GetProperty("escalation").GetString());
        }
        finally
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_CONFIG", prior);
            File.Delete(path);
        }
    }

    /// <summary>Answers one decision request per response body over loopback and records each request.</summary>
    private sealed class FixtureServer : IDisposable
    {
        private readonly TcpListener listener = new(IPAddress.Loopback, 0);
        private readonly CancellationTokenSource timeout = new(TimeSpan.FromSeconds(20));
        private readonly Dictionary<string, string?> prior;
        private readonly Task serving;

        public FixtureServer(params string[] bodies)
        {
            listener.Start();
            var values = new Dictionary<string, string?>
            {
                ["WORDMCP_DECISIONS"] = "on",
                ["WORDMCP_DECISION_ENDPOINT"] = $"http://127.0.0.1:{((IPEndPoint)listener.LocalEndpoint).Port}/",
                ["WORDMCP_DECISION_MODEL"] = "localhost-fixture",
                ["WORDMCP_DECISION_FORMAT"] = "systemone",
                ["WORDMCP_DECISION_AUTH"] = "none",
                ["WORDMCP_DECISION_ESCALATE"] = "none"
            };
            prior = values.Keys.ToDictionary(name => name, Environment.GetEnvironmentVariable, StringComparer.Ordinal);
            foreach (var (name, value) in values) Environment.SetEnvironmentVariable(name, value);
            serving = Task.Run(() => ServeAsync(bodies));
        }

        public List<string> Requests { get; } = [];

        private async Task ServeAsync(string[] bodies)
        {
            foreach (var body in bodies)
            {
                using var client = await listener.AcceptTcpClientAsync(timeout.Token);
                await using var stream = client.GetStream();
                Requests.Add(await ReadRequestAsync(stream));
                var bytes = Encoding.UTF8.GetBytes(body);
                var headers = Encoding.ASCII.GetBytes(
                    $"HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {bytes.Length}\r\nConnection: close\r\n\r\n");
                await stream.WriteAsync(headers, timeout.Token);
                await stream.WriteAsync(bytes, timeout.Token);
            }
        }

        private async Task<string> ReadRequestAsync(NetworkStream stream)
        {
            var buffer = new List<byte>();
            var chunk = new byte[8192];
            int headerEnd;
            while ((headerEnd = IndexOfHeaderEnd(buffer)) < 0)
            {
                var read = await stream.ReadAsync(chunk, timeout.Token);
                if (read == 0) break;
                buffer.AddRange(chunk.AsSpan(0, read).ToArray());
            }

            var headers = Encoding.ASCII.GetString(buffer.ToArray(), 0, Math.Max(headerEnd, 0));
            var length = headers.Split("\r\n").Select(line => line.Split(':', 2))
                .Where(parts => parts.Length == 2 && parts[0].Trim().Equals("Content-Length", StringComparison.OrdinalIgnoreCase))
                .Select(parts => int.Parse(parts[1].Trim(), System.Globalization.CultureInfo.InvariantCulture)).FirstOrDefault();
            while (buffer.Count < headerEnd + 4 + length)
            {
                var read = await stream.ReadAsync(chunk, timeout.Token);
                if (read == 0) break;
                buffer.AddRange(chunk.AsSpan(0, read).ToArray());
            }

            return Encoding.UTF8.GetString(buffer.ToArray(), headerEnd + 4, buffer.Count - headerEnd - 4);
        }

        private static int IndexOfHeaderEnd(List<byte> buffer)
        {
            for (var i = 0; i + 3 < buffer.Count; i++)
            {
                if (buffer[i] == '\r' && buffer[i + 1] == '\n' && buffer[i + 2] == '\r' && buffer[i + 3] == '\n') return i;
            }

            return -1;
        }

        public void Dispose()
        {
            foreach (var (name, value) in prior) Environment.SetEnvironmentVariable(name, value);
            timeout.Cancel();
            listener.Stop();
            try
            {
                serving.Wait(TimeSpan.FromSeconds(1));
            }
            catch (AggregateException)
            {
            }

            timeout.Dispose();
        }
    }
}
