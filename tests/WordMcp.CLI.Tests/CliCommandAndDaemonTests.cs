using System.Diagnostics;
using System.Text.Json;
using Xunit;

namespace WordMcp.CLI.Tests;

public class CliCommandAndDaemonTests
{
    [Fact]
    public void StripQuietFlagsRemovesQuietOnlyBeforeOptionTerminator()
    {
        var stripped = Program.StripQuietFlags(
            ["-q", "paragraph", "add", "--quiet", "--", "-q", "--quiet"]);

        Assert.Equal(["paragraph", "add", "--", "-q", "--quiet"], stripped);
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
        IReadOnlyList<string> args)
    {
        var startInfo = new ProcessStartInfo(executable)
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

        using var process = Process.Start(startInfo)
            ?? throw new InvalidOperationException("Failed to start wordcli process.");

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var stdoutTask = process.StandardOutput.ReadToEndAsync(timeout.Token);
        var stderrTask = process.StandardError.ReadToEndAsync(timeout.Token);
        await process.WaitForExitAsync(timeout.Token);

        var stdout = await stdoutTask;
        _ = await stderrTask;
        return (process.ExitCode, stdout.Trim());
    }
}
