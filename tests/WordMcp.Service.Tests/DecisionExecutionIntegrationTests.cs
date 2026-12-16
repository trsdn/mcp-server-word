using System.Net;
using System.Net.Sockets;
using System.Text;
using System.Text.Json;
using LocalDecisions;
using Xunit;

namespace WordMcp.Service.Tests;

[Collection("DecisionEnvironment")]
[Trait("Category", "RequiresWord")]
public sealed class DecisionExecutionIntegrationTests
{
    [RequiresWordFact]
    public async Task ChooseExecuteAppliesSelectedParagraphFormattingSteps()
    {
        var directory = Directory.CreateDirectory(
            Path.Combine(AppContext.BaseDirectory, $"decision-word-{Guid.NewGuid():N}")).FullName;
        var filePath = Path.Combine(directory, "decision.docx");
        var configPath = Path.Combine(directory, "decision.json");
        string? sessionId = null;
        using var service = new WordMcpService();
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(90));
        using var listener = new HttpListener();
        var port = GetFreePort();
        var prefix = $"http://127.0.0.1:{port}/decision/";
        listener.Prefixes.Add(prefix);
        listener.Start();
        using var environment = new DecisionEnvironment(configPath, prefix);
        var server = RespondWithPlanAsync(listener, timeout.Token);

        try
        {
            sessionId = (await RunAsync(service, "session.create", new { filePath }))
                .GetProperty("sessionId").GetString();
            await RunAsync(service, "paragraph.add", new { text = "Decision Title" }, sessionId);
            await RunAsync(service, "paragraph.add", new { text = "Decision Summary" }, sessionId);

            var response = await service.ProcessAsync(new ServiceRequest
            {
                Command = "decision.choose",
                SessionId = sessionId,
                Args = ServiceProtocol.Serialize(new
                {
                    goal = "Format the title and summary",
                    execute = true,
                    steps = new object[]
                    {
                        new { text = "Make the decision title a heading", args = new { style = "Heading 1" } },
                        new { text = "Justify the decision summary", args = new { alignment = "justify" } }
                    }
                })
            }, timeout.Token);

            Assert.True(response.Success, response.ErrorMessage);
            using var result = JsonDocument.Parse(response.Result!);
            var plan = result.RootElement.GetProperty("plan");
            Assert.Equal("selected", plan.GetProperty("outcome").GetString());
            Assert.Equal(0, plan.GetProperty("escalations").GetInt32());
            Assert.Equal(17, plan.GetProperty("inputTokens").GetInt32());
            Assert.Equal(5, plan.GetProperty("outputTokens").GetInt32());
            Assert.Equal("test-decision-model", plan.GetProperty("steps")[0].GetProperty("model").GetString());
            Assert.Equal("test-decision-model", plan.GetProperty("steps")[1].GetProperty("model").GetString());
            Assert.All(result.RootElement.GetProperty("steps").EnumerateArray(),
                step => Assert.True(step.GetProperty("executed").GetBoolean()));

            var body = await server;
            using var modelRequest = JsonDocument.Parse(body);
            Assert.DoesNotContain("\"args\"", modelRequest.RootElement.GetProperty("state").GetString(), StringComparison.Ordinal);
            Assert.DoesNotContain("\"style\":\"Heading 1\"", body, StringComparison.Ordinal);
            Assert.DoesNotContain("\"alignment\":\"justify\"", body, StringComparison.Ordinal);

            var paragraphs = await RunAsync(
                service,
                "paragraph.list",
                new { includeEmpty = false },
                sessionId);
            var entries = paragraphs.GetProperty("paragraphs").EnumerateArray().ToArray();
            var title = Assert.Single(entries, item => item.GetProperty("text").GetString() == "Decision Title");
            var summary = Assert.Single(entries, item => item.GetProperty("text").GetString() == "Decision Summary");
            Assert.Equal(1, title.GetProperty("outlineLevel").GetInt32());
            Assert.Equal("justify", summary.GetProperty("alignment").GetString());
        }
        finally
        {
            if (sessionId is not null)
            {
                _ = await service.ProcessAsync(new ServiceRequest
                {
                    Command = "session.close",
                    SessionId = sessionId,
                    Args = ServiceProtocol.Serialize(new { save = true })
                });
            }

            service.Dispose();
            timeout.Cancel();
            listener.Close();
            try
            {
                Directory.Delete(directory, recursive: true);
            }
            catch (IOException)
            {
                // Word may briefly retain a lock after closing the document.
            }
        }
    }

    private static async Task<JsonElement> RunAsync(
        WordMcpService service,
        string command,
        object args,
        string? sessionId = null)
    {
        var response = await service.ProcessAsync(new ServiceRequest
        {
            Command = command,
            SessionId = sessionId,
            Args = ServiceProtocol.Serialize(args)
        });
        Assert.True(response.Success, response.ErrorMessage);
        return JsonDocument.Parse(response.Result!).RootElement.Clone();
    }

    private static int GetFreePort()
    {
        using var socket = new TcpListener(IPAddress.Loopback, 0);
        socket.Start();
        return ((IPEndPoint)socket.LocalEndpoint).Port;
    }

    private static async Task<string> RespondWithPlanAsync(HttpListener listener, CancellationToken cancellationToken)
    {
        var context = await listener.GetContextAsync().WaitAsync(cancellationToken);
        using var reader = new StreamReader(context.Request.InputStream, context.Request.ContentEncoding);
        var body = await reader.ReadToEndAsync(cancellationToken);
        using var request = JsonDocument.Parse(body);
        var questions = request.RootElement.GetProperty("questions");
        static string FindChoice(JsonElement question, Func<string, bool> predicate)
            => question.GetProperty("criteria").EnumerateObject()
                .First(property => predicate(property.Value.GetString()!)).Name;

        var titleTarget = FindChoice(questions.GetProperty("q0"), label => label.Contains("Decision Title", StringComparison.Ordinal));
        var summaryTarget = FindChoice(questions.GetProperty("q0"), label => label.Contains("Decision Summary", StringComparison.Ordinal));
        var styleAction = FindChoice(questions.GetProperty("q1"), label => label.StartsWith("paragraph.set-style:", StringComparison.Ordinal));
        var alignmentAction = FindChoice(questions.GetProperty("q3"), label => label.StartsWith("paragraph.set-alignment:", StringComparison.Ordinal));
        var responseBody = Encoding.UTF8.GetBytes(JsonSerializer.Serialize(new
        {
            answers = new Dictionary<string, object>
            {
                ["q0"] = new { choice = titleTarget, confidence = 0.99 },
                ["q1"] = new { choice = styleAction, confidence = 0.99 },
                ["q2"] = new { choice = summaryTarget, confidence = 0.99 },
                ["q3"] = new { choice = alignmentAction, confidence = 0.99 }
            },
            usage = new { input_tokens = 17, output_tokens = 5 }
        }));
        context.Response.StatusCode = (int)HttpStatusCode.OK;
        context.Response.ContentType = "application/json";
        context.Response.ContentLength64 = responseBody.Length;
        await context.Response.OutputStream.WriteAsync(responseBody, cancellationToken);
        context.Response.Close();
        return body;
    }

    private sealed class DecisionEnvironment : IDisposable
    {
        private readonly Dictionary<string, string?> _priorValues;

        public DecisionEnvironment(string configPath, string endpoint)
        {
            Values = new Dictionary<string, string?>
            {
                ["WORDMCP_DECISION_CONFIG"] = configPath,
                ["WORDMCP_DECISION_ENDPOINT"] = endpoint,
                ["WORDMCP_DECISION_AUTH"] = "none",
                ["WORDMCP_DECISION_FORMAT"] = "systemone",
                ["WORDMCP_DECISION_MODEL"] = "test-decision-model",
                ["WORDMCP_DECISION_ESCALATE"] = "none",
                ["WORDMCP_DECISIONS"] = "on"
            };
            _priorValues = Values.Keys.ToDictionary(
                name => name,
                Environment.GetEnvironmentVariable,
                StringComparer.Ordinal);
            foreach (var (name, value) in Values)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }

        public Dictionary<string, string?> Values { get; }

        public void Dispose()
        {
            foreach (var (name, value) in _priorValues)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }
}

[CollectionDefinition("DecisionEnvironment", DisableParallelization = true)]
public sealed class DecisionEnvCollectionDefinition
{
}

public sealed class RequiresWordFactAttribute : FactAttribute
{
    public RequiresWordFactAttribute()
    {
        if (!OperatingSystem.IsWindows() || Type.GetTypeFromProgID("Word.Application", throwOnError: false) is null)
        {
            Skip = "Microsoft Word is not installed.";
        }
    }
}
