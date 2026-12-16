using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using LocalDecisions;
using WordMcp.Core.Models;
using Xunit;

namespace WordMcp.Service.Tests;

[Collection("DecisionEnvironment")]
public sealed class LocalDecisionTests
{
    [Fact]
    public void DecisionLabelsStayWithinTransportLimitForLongParagraphs()
    {
        var label = WordMcpService.BuildDecisionTargetLabel(new ParagraphInfo
        {
            Index = 1,
            Text = new string('x', 2_000),
            Style = "Normal",
            Alignment = "left",
            OutlineLevel = 10
        });

        Assert.Equal(256, label.Length);
        Assert.StartsWith("Style: Normal; alignment: left; outline level: 10; text: ", label, StringComparison.Ordinal);
        Assert.EndsWith(new string('x', 198), label, StringComparison.Ordinal);
    }

    [Fact]
    public void DecisionScopeRejectsOversizeDocumentsInsteadOfSelectingAPartialSet()
    {
        WordMcpService.EnsureDecisionScope(50);

        var exception = Assert.Throws<InvalidOperationException>(
            () => WordMcpService.EnsureDecisionScope(51));

        Assert.Contains("No partial decision was made", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task DisabledDecisionsAreRejectedBeforeResolvingAWordSession()
    {
        var previous = Environment.GetEnvironmentVariable("WORDMCP_DECISIONS");
        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "off");

        try
        {
            using var service = new WordMcpService();
            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = "decision.choose",
                Args = ServiceProtocol.Serialize(new { goal = "select a paragraph" })
            });

            Assert.False(response.Success);
            Assert.DoesNotContain("session_id is required", response.ErrorMessage, StringComparison.OrdinalIgnoreCase);
        }
        finally
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", previous);
        }
    }

    [Fact]
    public async Task ServiceRejectsThresholdsBelowDecisionMinimumBeforeResolvingASession()
    {
        using var service = new WordMcpService();
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "decision.choose",
            Args = ServiceProtocol.Serialize(new { goal = "select a paragraph", threshold = 0.49 })
        });

        Assert.False(response.Success);
        Assert.Contains("0.5 and 1", response.ErrorMessage, StringComparison.Ordinal);
    }

    [Fact]
    public async Task ChooseAsyncSendsOnlyToTheConfiguredLocalEndpoint()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        var endpoint = (IPEndPoint)listener.LocalEndpoint;
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var requestReceived = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);

        var server = Task.Run(async () =>
        {
            using var client = await listener.AcceptTcpClientAsync(timeout.Token);
            await using var stream = client.GetStream();
            var request = new byte[4096];
            _ = await stream.ReadAsync(request, timeout.Token);
            var response = Encoding.ASCII.GetBytes(
                "HTTP/1.1 503 Service Unavailable\r\nContent-Length: 0\r\nConnection: close\r\n\r\n");
            await stream.WriteAsync(response, timeout.Token);
            requestReceived.TrySetResult();
        }, timeout.Token);

        var names = new[]
        {
            "WORDMCP_DECISIONS",
            "WORDMCP_DECISION_ENDPOINT",
            "WORDMCP_DECISION_MODEL",
            "WORDMCP_DECISION_FORMAT",
            "WORDMCP_DECISION_AUTH"
        };
        var prior = names.ToDictionary(name => name, Environment.GetEnvironmentVariable, StringComparer.Ordinal);

        try
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "on");
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_ENDPOINT", $"http://127.0.0.1:{endpoint.Port}/");
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_MODEL", "localhost-fixture");
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_FORMAT", "systemone");
            Environment.SetEnvironmentVariable("WORDMCP_DECISION_AUTH", "none");

            await Assert.ThrowsAnyAsync<HttpRequestException>(() =>
                LocalDecision.ChooseAsync(
                    "select a paragraph",
                    "paragraph",
                    new Dictionary<string, string> { ["paragraph:1"] = "Example paragraph" },
                    ["paragraph.set-style"]));

            await requestReceived.Task.WaitAsync(timeout.Token);
            await server;
        }
        finally
        {
            foreach (var (name, value) in prior)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }

    [Fact]
    public async Task ChoosePlanAsyncMapsEveryPlanStepInOneDecisionResponse()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        using var environment = new DecisionEnvironment((IPEndPoint)listener.LocalEndpoint);
        var server = RespondWithDecisionAsync(listener,
            """{"answers":{"q0":{"choice":"c1","confidence":0.95},"q1":{"choice":"c0","confidence":0.9},"q2":{"choice":"c0","confidence":0.88},"q3":{"choice":"c1","confidence":0.92}}}""",
            timeout.Token);

        var result = await LocalDecision.ChoosePlanAsync(
            "format the title and align the summary",
            "paragraph",
            new Dictionary<string, string>
            {
                ["paragraph:1"] = "Title",
                ["paragraph:2"] = "Summary"
            },
            ["paragraph.set-style", "paragraph.set-alignment"],
            ["Make the summary a heading", "Align the title center"],
            threshold: 0.75,
            cancellationToken: timeout.Token);

        await server;

        Assert.Equal("selected", result.Outcome);
        Assert.Collection(result.Steps,
            step =>
            {
                Assert.Equal(1, step.Step);
                Assert.Equal("Make the summary a heading", step.Text);
                Assert.Equal("selected", step.Outcome);
                Assert.Equal("paragraph:2", step.Target);
                Assert.Equal("paragraph.set-style", step.Action);
            },
            step =>
            {
                Assert.Equal(2, step.Step);
                Assert.Equal("Align the title center", step.Text);
                Assert.Equal("selected", step.Outcome);
                Assert.Equal("paragraph:1", step.Target);
                Assert.Equal("paragraph.set-alignment", step.Action);
            });
        Assert.Equal("localhost-fixture", result.Model);
    }

    [Fact]
    public async Task ChoosePlanAsyncReturnsPartialWhenOneStepIsBelowThreshold()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        using var environment = new DecisionEnvironment((IPEndPoint)listener.LocalEndpoint);
        var server = RespondWithDecisionAsync(listener,
            """{"answers":{"q0":{"choice":"c1","confidence":0.6},"q1":{"choice":"c0","confidence":0.9},"q2":{"choice":"c0","confidence":0.9},"q3":{"choice":"c0","confidence":0.9}}}""",
            timeout.Token);

        var result = await LocalDecision.ChoosePlanAsync(
            "format two paragraphs",
            "paragraph",
            new Dictionary<string, string>
            {
                ["paragraph:1"] = "First",
                ["paragraph:2"] = "Second"
            },
            ["paragraph.set-style"],
            ["Format the second paragraph", "Format the first paragraph"],
            threshold: 0.75,
            cancellationToken: timeout.Token);

        await server;

        Assert.Equal("partial", result.Outcome);
        Assert.Equal("abstained", result.Steps[0].Outcome);
        Assert.Null(result.Steps[0].Target);
        Assert.Null(result.Steps[0].Action);
        Assert.Equal("selected", result.Steps[1].Outcome);
        Assert.Equal("paragraph:1", result.Steps[1].Target);
    }

    [Fact]
    public async Task ChoosePlanAsyncRejectsInvalidStepsBeforeSendingARequest()
    {
        using var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        using var timeout = new CancellationTokenSource();
        using var environment = new DecisionEnvironment((IPEndPoint)listener.LocalEndpoint);
        var accept = listener.AcceptTcpClientAsync(timeout.Token).AsTask();

        var exception = await Assert.ThrowsAsync<ArgumentException>(() =>
            LocalDecision.ChoosePlanAsync(
                "format paragraphs",
                "paragraph",
                new Dictionary<string, string> { ["paragraph:1"] = "Example" },
                ["paragraph.set-style"],
                Enumerable.Repeat("step", LocalDecision.MaxPlanSteps + 1).ToArray()));

        Assert.Contains($"1-{LocalDecision.MaxPlanSteps}", exception.Message, StringComparison.Ordinal);
        Assert.False(accept.IsCompleted);
        timeout.Cancel();
        await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => { await accept; });
    }

    [Fact]
    public void ExecutePlanPrevalidatesEverySelectedStepBeforeRunningAnyCommand()
    {
        var plan = new PlanResult("partial",
        [
            new PlanStep(1, "Format title", "selected", "paragraph:1", "paragraph.set-style", 0.9, 0.9),
            new PlanStep(2, "Align summary", "selected", "paragraph:2", "paragraph.set-alignment", 0.9, 0.9)
        ], "test-model", 10);
        var executed = new List<int>();
        var validated = new List<int>();

        var result = WordMcpService.ExecutePlan(
            plan,
            step =>
            {
                validated.Add(step.Step);
                return step.Step == 2 ? "alignment must be valid" : null;
            },
            step =>
            {
                executed.Add(step.Step);
                return ServiceResponse.Ok(new { step = step.Step });
            });

        Assert.False(result.Success);
        Assert.Equal([1, 2], validated);
        Assert.Empty(executed);
        Assert.Equal("alignment must be valid", result.Error);
        Assert.False(result.Steps[0].Executed);
        Assert.Equal("alignment must be valid", result.Steps[1].Error);
    }

    [Fact]
    public void ExecutePlanRefusesToRunAnyStepWhenThePlanContainsAnAbstention()
    {
        var plan = new PlanResult("partial",
        [
            new PlanStep(1, "Format title", "selected", "paragraph:1", "paragraph.set-style", 0.9, 0.9),
            new PlanStep(2, "Unclear change", "abstained", null, null, 0.4, 0.3),
            new PlanStep(3, "Align summary", "selected", "paragraph:2", "paragraph.set-alignment", 0.9, 0.9)
        ], "test-model", 10);
        var executed = new List<int>();

        var result = WordMcpService.ExecutePlan(
            plan,
            _ => null,
            step =>
            {
                executed.Add(step.Step);
                return ServiceResponse.Ok(new { step = step.Step });
            });

        Assert.False(result.Success);
        Assert.Empty(executed);
        Assert.Equal("Plan execution needs every step resolved; step 2 abstained.", result.Error);
        Assert.False(result.Steps[0].Executed);
        Assert.Equal(result.Error, result.Steps[1].Error);
        Assert.False(result.Steps[2].Executed);
    }

    [Fact]
    public void ExecutePlanStopsAfterTheFirstFailedAction()
    {
        var plan = new PlanResult("selected",
        [
            new PlanStep(1, "Format title", "selected", "paragraph:1", "paragraph.set-style", 0.9, 0.9),
            new PlanStep(2, "Align summary", "selected", "paragraph:2", "paragraph.set-alignment", 0.9, 0.9)
        ], "test-model", 10);
        var executed = new List<int>();

        var result = WordMcpService.ExecutePlan(plan, _ => null, step =>
        {
            executed.Add(step.Step);
            return ServiceResponse.Fail("Expected failure");
        });

        Assert.Equal([1], executed);
        Assert.False(result.Success);
        Assert.Equal("Expected failure", result.Steps[0].Error);
        Assert.Equal("Not executed because an earlier step failed.", result.Steps[1].Error);
    }

    [Fact]
    public async Task ChooseRejectsUnknownStepArgumentsBeforeResolvingAWordSession()
    {
        using var service = new WordMcpService();
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = "decision.choose",
            Args = """
                {"goal":"format the title","steps":[{"text":"Make it a heading","args":{"mystery":"value"}}]}
                """
        });

        Assert.False(response.Success);
        Assert.Contains("Unknown argument 'mystery'", response.ErrorMessage, StringComparison.Ordinal);
    }

    private static Task RespondWithDecisionAsync(TcpListener listener, string body, CancellationToken cancellationToken)
        => Task.Run(async () =>
        {
            using var client = await listener.AcceptTcpClientAsync(cancellationToken);
            await using var stream = client.GetStream();
            var request = new byte[4096];
            _ = await stream.ReadAsync(request, cancellationToken);

            var responseBody = Encoding.UTF8.GetBytes(body);
            var headers = Encoding.ASCII.GetBytes(
                $"HTTP/1.1 200 OK\r\nContent-Type: application/json\r\nContent-Length: {responseBody.Length}\r\nConnection: close\r\n\r\n");
            await stream.WriteAsync(headers, cancellationToken);
            await stream.WriteAsync(responseBody, cancellationToken);
        }, cancellationToken);

    private sealed class DecisionEnvironment : IDisposable
    {
        private readonly Dictionary<string, string?> _priorValues;

        public DecisionEnvironment(IPEndPoint endpoint)
        {
            var values = new Dictionary<string, string?>
            {
                ["WORDMCP_DECISIONS"] = "on",
                ["WORDMCP_DECISION_ENDPOINT"] = $"http://127.0.0.1:{endpoint.Port}/",
                ["WORDMCP_DECISION_MODEL"] = "localhost-fixture",
                ["WORDMCP_DECISION_FORMAT"] = "systemone",
                ["WORDMCP_DECISION_AUTH"] = "none"
            };
            _priorValues = values.Keys.ToDictionary(name => name, Environment.GetEnvironmentVariable, StringComparer.Ordinal);
            foreach (var (name, value) in values)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }

        public void Dispose()
        {
            foreach (var (name, value) in _priorValues)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }
}
