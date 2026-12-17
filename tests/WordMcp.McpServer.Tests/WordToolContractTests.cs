using System.Reflection;
using System.Text.Json;
using System.Text.Json.Serialization;
using WordMcp.McpServer.Tools;
using Xunit;

namespace WordMcp.McpServer.Tests;

/// <summary>
/// Contract tests for the tool layer that need no Word installation.
/// </summary>
public class WordToolContractTests
{
    public static TheoryData<Type> ActionEnums =>
    [
        typeof(WordImageAction),
        typeof(WordFieldAction),
        typeof(WordSectionAction),
        typeof(WordHeaderFooterAction)
    ];

    [Theory]
    [MemberData(nameof(ActionEnums))]
    public void ActionEnums_ExposeKebabCaseNamesToClients(Type enumType)
    {
        foreach (var member in enumType.GetFields(BindingFlags.Public | BindingFlags.Static))
        {
            var attribute = member.GetCustomAttribute<JsonStringEnumMemberNameAttribute>();

            Assert.True(attribute is not null, $"{enumType.Name}.{member.Name} has no wire name.");
            Assert.Equal(attribute!.Name, attribute.Name.ToLowerInvariant());
            Assert.DoesNotContain(" ", attribute.Name, StringComparison.Ordinal);
            Assert.DoesNotContain("_", attribute.Name, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void Image_ReportsUnknownSessionAsStructuredError()
    {
        var json = WordImageTool.Image(WordImageAction.List, "word-does-not-exist");

        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        Assert.False(root.GetProperty("success").GetBoolean());
        Assert.Equal("image", root.GetProperty("tool").GetString());
        Assert.Equal("List", root.GetProperty("action").GetString());
    }

    [Fact]
    public void Field_ReportsUnknownSessionAsStructuredError()
    {
        var json = WordFieldTool.Field(WordFieldAction.List, "word-does-not-exist");

        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;

        Assert.False(root.GetProperty("success").GetBoolean());
        Assert.Equal("field", root.GetProperty("tool").GetString());
    }

    [Fact]
    public void Field_ValidatesArgumentsBeforeTouchingTheSession()
    {
        // A bad position must be reported as such, not swallowed by the missing session.
        var json = WordFieldTool.Field(
            WordFieldAction.InsertToc, "word-does-not-exist", upper_heading_level: 5, lower_heading_level: 1);

        using var doc = JsonDocument.Parse(json);
        Assert.False(doc.RootElement.GetProperty("success").GetBoolean());
    }

    [Fact]
    public void DecisionToolAcceptsStepObjectsAndExecuteOption()
    {
        var previous = Environment.GetEnvironmentVariable("WORDMCP_DECISIONS");
        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "off");
        using var stepDocument = JsonDocument.Parse(
            """{"text":"Make the title a heading","args":{"style":"Heading 1"}}""");

        try
        {
            var json = WordDecisionTool.Choose(
                "format the title",
                "word-test-session",
                steps: [stepDocument.RootElement.Clone()],
                execute: true);

            using var result = JsonDocument.Parse(json);
            Assert.False(result.RootElement.GetProperty("success").GetBoolean());
            Assert.Contains("Decisions are off", result.RootElement.GetProperty("errorMessage").GetString(),
                StringComparison.Ordinal);
        }
        finally
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", previous);
        }
    }

    [Fact]
    public void DecisionToolRequiresStepsWhenExecuteIsRequested()
    {
        var json = WordDecisionTool.Choose("format the title", "word-test-session", execute: true);

        using var result = JsonDocument.Parse(json);
        Assert.False(result.RootElement.GetProperty("success").GetBoolean());
        Assert.Contains("execute requires a steps array", result.RootElement.GetProperty("errorMessage").GetString(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void DecisionToolRejectsUnknownStepArgumentsBeforeCheckingTheDecisionSwitch()
    {
        using var stepDocument = JsonDocument.Parse(
            """{"text":"Format the title","args":{"mystery":"value"}}""");

        var json = WordDecisionTool.Choose(
            "format the title",
            "word-test-session",
            steps: [stepDocument.RootElement.Clone()]);

        using var result = JsonDocument.Parse(json);
        Assert.False(result.RootElement.GetProperty("success").GetBoolean());
        Assert.Contains("Unknown argument 'mystery'", result.RootElement.GetProperty("errorMessage").GetString(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void DecisionRunToolRejectsStepsWithoutArgs()
    {
        using var stepDocument = JsonDocument.Parse("\"Make the title a heading\"");

        var json = WordDecisionTool.Run("format the title", "word-test-session", [stepDocument.RootElement.Clone()]);

        using var result = JsonDocument.Parse(json);
        Assert.False(result.RootElement.GetProperty("success").GetBoolean());
        Assert.Contains("steps[0].args is required", result.RootElement.GetProperty("errorMessage").GetString(),
            StringComparison.Ordinal);
    }

    [Fact]
    public void DecisionRunAndVerifyToolsRespectTheDecisionSwitch()
    {
        var previous = Environment.GetEnvironmentVariable("WORDMCP_DECISIONS");
        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "off");
        using var stepDocument = JsonDocument.Parse(
            """{"text":"Make the title a heading","args":{"style":"Heading 1"}}""");

        try
        {
            foreach (var json in new[]
            {
                WordDecisionTool.Run("format the title", "word-test-session", [stepDocument.RootElement.Clone()]),
                WordDecisionTool.Run("Read the summary", "word-test-session", allowed:
                    [JsonSerializer.SerializeToElement(new { label = "Summary", action = "table.read", args = new { index = 1 } })]),
                WordDecisionTool.Verify("The title is a heading", "word-test-session")
            })
            {
                using var result = JsonDocument.Parse(json);
                Assert.False(result.RootElement.GetProperty("success").GetBoolean());
                Assert.Contains("Decisions are off", result.RootElement.GetProperty("errorMessage").GetString(),
                    StringComparison.Ordinal);
            }
        }
        finally
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", previous);
        }
    }

    [Fact]
    public void DecisionRunToolAcceptsTwentyStepsButNotMore()
    {
        var previous = Environment.GetEnvironmentVariable("WORDMCP_DECISIONS");
        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "off");
        try
        {
            static string Error(int count)
            {
                var steps = Enumerable.Range(0, count)
                    .Select(i => JsonSerializer.SerializeToElement(new { text = $"step {i}", args = new { alignment = "center" } }))
                    .ToArray();
                using var result = JsonDocument.Parse(WordDecisionTool.Run("format", "word-test-session", steps));
                return result.RootElement.GetProperty("errorMessage").GetString()!;
            }

            Assert.Contains("Decisions are off", Error(20), StringComparison.Ordinal);
            Assert.Contains("steps must contain 1-20", Error(21), StringComparison.Ordinal);
        }
        finally
        {
            Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", previous);
        }
    }

    [Fact]
    public void DecisionToolOverridesApplyToTheSwitchCheck()
    {
        var names = new[]
        {
            "WORDMCP_DECISIONS", "WORDMCP_DECISION_ENDPOINT", "WORDMCP_DECISION_AUTH", "WORDMCP_DECISION_ACCOUNT",
            "WORDMCP_DECISION_FORMAT", "WORDMCP_DECISION_ESCALATE", "WORDMCP_DECISION_CONFIG"
        };
        var previous = names.ToDictionary(name => name, Environment.GetEnvironmentVariable);
        Environment.SetEnvironmentVariable("WORDMCP_DECISIONS", "on");
        Environment.SetEnvironmentVariable(
            "WORDMCP_DECISION_CONFIG", Path.Combine(AppContext.BaseDirectory, $"missing-decision-{Guid.NewGuid():N}.json"));
        Environment.SetEnvironmentVariable("WORDMCP_DECISION_ENDPOINT", "http://127.0.0.1:9/");
        Environment.SetEnvironmentVariable("WORDMCP_DECISION_AUTH", "none");
        Environment.SetEnvironmentVariable("WORDMCP_DECISION_ACCOUNT", null);
        Environment.SetEnvironmentVariable("WORDMCP_DECISION_FORMAT", "systemone");
        Environment.SetEnvironmentVariable("WORDMCP_DECISION_ESCALATE", "none");
        try
        {
            using var account = JsonDocument.Parse(WordDecisionTool.Verify(
                "The title is a heading", "word-test-session", account: "octo-cat"));
            Assert.Contains("only applies to gh authentication",
                account.RootElement.GetProperty("errorMessage").GetString(), StringComparison.Ordinal);

            using var cloud = JsonDocument.Parse(WordDecisionTool.Choose(
                "format the title", "word-test-session", model: "luna"));
            Assert.Contains("cloud consent", cloud.RootElement.GetProperty("errorMessage").GetString(),
                StringComparison.Ordinal);
        }
        finally
        {
            foreach (var (name, value) in previous)
            {
                Environment.SetEnvironmentVariable(name, value);
            }
        }
    }
}
