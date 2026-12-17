using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using LocalDecisions;
using WordMcp.Core.Models;
using Xunit;

namespace WordMcp.Service.Tests;

[Collection("DecisionEnvironment")]
public sealed class DecisionRunVerifyTests
{
    private const string StyleOnFirst =
        """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c0","confidence":0.9}}}""";
    private const string AlignmentOnSecond =
        """{"answers":{"q0":{"choice":"c1","confidence":0.95},"q1":{"choice":"c1","confidence":0.9}}}""";
    private const string FormatOnFirst =
        """{"answers":{"q0":{"choice":"c0","confidence":0.95},"q1":{"choice":"c2","confidence":0.9}}}""";

    [Fact]
    public async Task RunAppliesEachStepWithItsArgsAgainstFreshParagraphs()
    {
        using var server = new FixtureServer(StyleOnFirst, AlignmentOnSecond);
        var paragraphs = new List<ParagraphInfo>
        {
            new() { Index = 1, Text = "Quarterly report", Style = "Normal", Alignment = "left", OutlineLevel = 10 },
            new() { Index = 2, Text = "Summary of results", Style = "Normal", Alignment = "left", OutlineLevel = 10 }
        };
        var invoked = new List<ServiceRequest>();
        var steps = Steps(
            """{"text":"Make the title a heading","args":{"Style":"Heading 1"}}""",
            """{"text":"Center the summary","args":{"alignment":"center"}}""");

        var result = await WordMcpService.RunParagraphStepsAsync(
            "format the report",
            steps,
            () => List(paragraphs),
            request =>
            {
                invoked.Add(request);
                using var args = JsonDocument.Parse(request.Args!);
                var paragraph = paragraphs[args.RootElement.GetProperty("index").GetInt32() - 1];
                if (args.RootElement.TryGetProperty("style", out var style))
                {
                    paragraph.Style = style.GetString()!;
                }

                return ServiceResponse.Ok(new { success = true });
            },
            "session-1",
            allowCloud: false,
            threshold: 0.75,
            CancellationToken.None);

        Assert.Equal("completed", result.Outcome);
        Assert.Equal(2, result.CompletedSteps);
        Assert.Equal(["paragraph.set-style", "paragraph.set-alignment"], invoked.Select(r => r.Command));
        Assert.All(invoked, r => Assert.Equal("session-1", r.SessionId));
        Assert.Equal("""{"index":1,"style":"Heading 1"}""", invoked[0].Args);
        Assert.Equal("""{"index":2,"alignment":"center"}""", invoked[1].Args);
        Assert.Contains("Style: Normal; alignment: left; outline level: 10; text: Quarterly report", server.Requests[0], StringComparison.Ordinal);
        Assert.Contains("Style: Heading 1; alignment: left; outline level: 10; text: Quarterly report", server.Requests[1], StringComparison.Ordinal);
    }

    [Fact]
    public async Task RunDoesNotReportDifferentFormatStepsOnOneParagraphAsStuck()
    {
        using var server = new FixtureServer(FormatOnFirst, FormatOnFirst);
        var paragraphs = new List<ParagraphInfo>
        {
            new() { Index = 1, Text = "Title", Style = "Title", Alignment = "center", OutlineLevel = 10 }
        };
        var invoked = 0;

        var result = await WordMcpService.RunParagraphStepsAsync(
            "space the title",
            Steps(
                """{"text":"Add space before the title","args":{"space_before":12}}""",
                """{"text":"Add space after the title","args":{"space-after":6}}"""),
            () => List(paragraphs),
            _ =>
            {
                invoked++;
                return ServiceResponse.Ok(new { success = true });
            },
            "session-1",
            allowCloud: false,
            threshold: 0.75,
            CancellationToken.None);

        Assert.Equal("completed", result.Outcome);
        Assert.Equal(2, invoked);
    }

    [Fact]
    public async Task RunReportsStaleWhenTheChosenParagraphNoLongerExists()
    {
        using var server = new FixtureServer(StyleOnFirst, StyleOnFirst);
        var paragraphs = new List<ParagraphInfo>
        {
            new() { Index = 1, Text = "Title", Style = "Normal", Alignment = "left", OutlineLevel = 10 }
        };

        var result = await WordMcpService.RunParagraphStepsAsync(
            "format",
            Steps("""{"text":"Make the title a heading","args":{"style":"Heading 1"}}"""),
            () => List(paragraphs),
            _ => throw new ArgumentOutOfRangeException("index", "Paragraph 1 does not exist."),
            "session-1",
            allowCloud: false,
            threshold: 0.75,
            CancellationToken.None);

        Assert.Equal("stale", result.Outcome);
        Assert.Equal(2, server.Requests.Count);
    }

    [Fact]
    public async Task RunReportsAStepWithoutTheArgsItsActionNeedsAsFailed()
    {
        using var server = new FixtureServer(StyleOnFirst);
        var invoked = 0;

        var result = await WordMcpService.RunParagraphStepsAsync(
            "format",
            Steps("\"Make the title a heading\""),
            () => List([new() { Index = 1, Text = "Title", Style = "Normal", Alignment = "left", OutlineLevel = 10 }]),
            _ =>
            {
                invoked++;
                return ServiceResponse.Ok(new { success = true });
            },
            "session-1",
            allowCloud: false,
            threshold: 0.75,
            CancellationToken.None);

        Assert.Equal("failed", result.Outcome);
        Assert.Equal(0, invoked);
        Assert.Contains("args.style is required", result.Steps[0].Error, StringComparison.Ordinal);
    }

    [Fact]
    public void WithTimingsKeepsTheResultFieldsAndAddsTimings()
    {
        var node = WordMcpService.WithTimings(new { success = true, outcome = "selected" }, 3, 40, null, 45);

        Assert.Equal(
            """{"success":true,"outcome":"selected","timingsMs":{"collect":3,"decide":40,"total":45}}""",
            node.ToJsonString());
        Assert.Equal(7, WordMcpService.WithTimings(new { success = true }, 1, 2, 7, 10)["timingsMs"]!["execute"]!.GetValue<long>());
    }

    [Fact]
    public void VerifyStateContainsTheParagraphLabelsChooseReads()
    {
        var targets = WordMcpService.BuildDecisionTargets(List(
            [new() { Index = 1, Text = "Café's \"plan\"", Style = "Title", Alignment = "center", OutlineLevel = 10 }]));

        var state = WordMcpService.BuildVerifyState(targets);

        using var parsed = JsonDocument.Parse(state);
        Assert.Equal(targets["paragraph:1"], parsed.RootElement.GetProperty("paragraphs").GetProperty("paragraph:1").GetString());
        Assert.Contains("Café's", state, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("decision.run", """{"goal":"format","steps":[{"text":"Make the title a heading","args":{"style":"Heading 1"}}]}""")]
    [InlineData("decision.verify", """{"expectation":"The title is a heading"}""")]
    public async Task DisabledDecisionsAreRejectedBeforeResolvingAWordSession(string command, string args)
    {
        var previous = Environment.GetEnvironmentVariable("WORDMCP_DECISIONS");
        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "off");
        try
        {
            using var service = new WordMcpService();
            var response = await service.ProcessAsync(new ServiceRequest { Command = command, Args = args });

            Assert.False(response.Success);
            Assert.Contains("Decisions are off", response.ErrorMessage, StringComparison.Ordinal);
        }
        finally
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", previous);
        }
    }

    [Theory]
    [InlineData("decision.run", """{"goal":"format","allowed":[],"steps":["x"]}""", "Use allowed instead of steps")]
    [InlineData("decision.run", """{"goal":"format"}""", "steps must contain 1-20")]
    [InlineData("decision.run", """{"goal":"format","steps":["Make the title a heading"]}""", "steps[0].args is required")]
    [InlineData("decision.choose", """{"goal":"format","execute":true,"steps":[{"text":"Make the title a heading"}]}""", "steps[0].args is required")]
    [InlineData("decision.verify", """{"threshold":0.75}""", "expectation is required")]
    public async Task RunAndVerifyRejectMissingInputsBeforeResolvingASession(string command, string args, string expected)
    {
        using var server = new FixtureServer(StyleOnFirst);
        using var service = new WordMcpService();
        var response = await service.ProcessAsync(new ServiceRequest { Command = command, Args = args });

        Assert.False(response.Success);
        Assert.Contains(expected, response.ErrorMessage, StringComparison.Ordinal);
        Assert.Empty(server.Requests);
    }

    [Fact]
    public async Task DecisionStatusIsServedByTheService()
    {
        using var service = new WordMcpService();
        var response = await service.ProcessAsync(new ServiceRequest { Command = "decision.status" });

        Assert.True(response.Success);
        Assert.Equal(JsonSerializer.Serialize(LocalDecision.Status(), ServiceProtocol.JsonOptions), response.Result);
    }

    [Fact]
    public void DecisionEnvironmentResolvesTheSameConfigPathAndTracksSettings()
    {
        var previous = Environment.GetEnvironmentVariable("WORDMCP_DECISION_MODEL");
        try
        {
            Assert.Equal(LocalDecision.ConfigPath, DecisionEnvironment.ConfigPath);
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_MODEL", "first");
            var first = DecisionEnvironment.Fingerprint();
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_MODEL", "second");

            Assert.NotEqual(first, DecisionEnvironment.Fingerprint());
        }
        finally
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_MODEL", previous);
        }
    }

    private static List<WordMcpService.ParsedDecisionStep> Steps(params string[] steps)
        => WordMcpService.ParseDecisionSteps($$"""{"steps":[{{string.Join(',', steps)}}]}""", LocalDecision.MaxRunSteps)!;

    private static ParagraphListResult List(List<ParagraphInfo> paragraphs)
        => new()
        {
            TotalCount = paragraphs.Count,
            Paragraphs = paragraphs
                .Select(p => new ParagraphInfo
                {
                    Index = p.Index,
                    Text = p.Text,
                    Style = p.Style,
                    Alignment = p.Alignment,
                    OutlineLevel = p.OutlineLevel
                })
                .ToList()
        };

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
                ["WORDMCP_DECISION_ACCOUNT"] = null,
                ["WORDMCP_DECISION_ESCALATE"] = "none",
                ["WORDMCP_DECISION_CONFIG"] = Path.Combine(AppContext.BaseDirectory, $"missing-decision-{Guid.NewGuid():N}.json")
            };
            prior = values.Keys.ToDictionary(name => name, Environment.GetEnvironmentVariable, StringComparer.Ordinal);
            foreach (var (name, value) in values)
            {
                Environment.SetEnvironmentVariable(name, value);
            }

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
                if (read == 0)
                {
                    break;
                }

                buffer.AddRange(chunk.AsSpan(0, read).ToArray());
            }

            var headers = Encoding.ASCII.GetString(buffer.ToArray(), 0, Math.Max(headerEnd, 0));
            var length = headers.Split("\r\n").Select(line => line.Split(':', 2))
                .Where(parts => parts.Length == 2 && parts[0].Trim().Equals("Content-Length", StringComparison.OrdinalIgnoreCase))
                .Select(parts => int.Parse(parts[1].Trim(), System.Globalization.CultureInfo.InvariantCulture)).FirstOrDefault();
            while (buffer.Count < headerEnd + 4 + length)
            {
                var read = await stream.ReadAsync(chunk, timeout.Token);
                if (read == 0)
                {
                    break;
                }

                buffer.AddRange(chunk.AsSpan(0, read).ToArray());
            }

            return Encoding.UTF8.GetString(buffer.ToArray(), headerEnd + 4, buffer.Count - headerEnd - 4);
        }

        private static int IndexOfHeaderEnd(List<byte> buffer)
        {
            for (var i = 0; i + 3 < buffer.Count; i++)
            {
                if (buffer[i] == '\r' && buffer[i + 1] == '\n' && buffer[i + 2] == '\r' && buffer[i + 3] == '\n')
                {
                    return i;
                }
            }

            return -1;
        }

        public void Dispose()
        {
            foreach (var (name, value) in prior)
            {
                Environment.SetEnvironmentVariable(name, value);
            }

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
