using System.Text.Json;
using Xunit;

namespace WordMcp.CLI.Tests;

public class CliParserTests
{
    [Fact]
    public void ParsesTypedOptionsToTheServiceWireFormat()
    {
        var (category, action) = Find("text", "replace");

        var parsed = CliParser.Parse(
            category,
            action,
            [
                "-s", "session-1",
                "--search-text", "old",
                "--replace-text", "new",
                "--match-case",
                "--replace-all=false",
                "-o", @"C:\temp\result.json",
            ]);

        Assert.Equal("session-1", parsed.SessionId);
        Assert.Equal(@"C:\temp\result.json", parsed.OutputPath);
        Assert.Equal("text.replace", parsed.Command);

        using var args = JsonDocument.Parse(Assert.IsType<string>(parsed.Args));
        Assert.Equal("old", args.RootElement.GetProperty("search_text").GetString());
        Assert.Equal("new", args.RootElement.GetProperty("replace_text").GetString());
        Assert.True(args.RootElement.GetProperty("match_case").GetBoolean());
        Assert.False(args.RootElement.GetProperty("replace_all").GetBoolean());
    }

    [Fact]
    public void OmittedBooleanUsesTheServiceDefault()
    {
        var (category, action) = Find("text", "replace");

        var parsed = CliParser.Parse(
            category,
            action,
            ["--session=session-1", "--search-text=old", "--replace-text=new"]);

        using var args = JsonDocument.Parse(Assert.IsType<string>(parsed.Args));
        Assert.False(args.RootElement.TryGetProperty("match_case", out _));
    }

    [Fact]
    public void RejectsMissingRequiredOptions()
    {
        var (category, action) = Find("text", "replace");

        var error = Assert.Throws<CliUsageException>(
            () => CliParser.Parse(
                category,
                action,
                ["--session", "session-1", "--search-text", "old"]));

        Assert.Contains("--replace-text", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void RejectsUnknownOptions()
    {
        var (category, action) = Find("document", "get-info");

        var error = Assert.Throws<CliUsageException>(
            () => CliParser.Parse(
                category,
                action,
                ["--session", "session-1", "--unknown", "value"]));

        Assert.Contains("--unknown", error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ParsesJsonArrayOptions()
    {
        var (category, action) = Find("table", "add-row");

        var parsed = CliParser.Parse(
            category,
            action,
            ["--session", "session-1", "--index", "1", "--values", "[\"A\",\"B\"]"]);

        using var args = JsonDocument.Parse(Assert.IsType<string>(parsed.Args));
        Assert.Equal(
            ["A", "B"],
            args.RootElement.GetProperty("values")
                .EnumerateArray()
                .Select(value => value.GetString()!)
                .ToArray());
    }

    [Fact]
    public void BooleanFlagBeforeShortOptionDoesNotConsumeIt()
    {
        var (category, action) = Find("text", "replace");

        var parsed = CliParser.Parse(
            category,
            action,
            [
                "--match-case",
                "-s", "session-1",
                "--search-text", "old",
                "--replace-text", "new",
            ]);

        Assert.Equal("session-1", parsed.SessionId);
        using var args = JsonDocument.Parse(Assert.IsType<string>(parsed.Args));
        Assert.True(args.RootElement.GetProperty("match_case").GetBoolean());
    }

    private static (CliCategory Category, CliAction Action) Find(
        string categoryName,
        string actionName)
    {
        var category = Assert.Single(
            CliCatalog.Load(),
            item => item.Name == categoryName);
        var action = Assert.Single(
            category.Actions,
            item => item.Name == actionName);
        return (category, action);
    }
}
