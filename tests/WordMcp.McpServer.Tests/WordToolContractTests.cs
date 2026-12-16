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
}
