using System.Diagnostics;
using System.Text;
using WordMcp.Service;
using Xunit;
using Xunit.Abstractions;

namespace WordMcp.CLI.Tests;

// The solution uses .NET 9; opt in by publishing the .NET 10 companion beside the test CLI.
public sealed class NativeFactAttribute : FactAttribute
{
    public NativeFactAttribute()
    {
        if (!File.Exists(Path.Combine(AppContext.BaseDirectory, "wordcli-fast.exe")))
        {
            Skip = "Publish wordcli-fast.exe beside the test CLI to exercise the NativeAOT transport.";
        }
    }
}

[Collection("CliDecisionEnvironment")]
public sealed class NativeTransportTests(ITestOutputHelper output)
{
    private const string Workflow = """
        {"command":"file.create","args":{"filePath":"fixture.docx"}}
        {"command":"paragraph.add","args":{"text":"Title"}}
        {"command":"text.replace","args":{"searchText":"Title","replace-text":"Report"}}
        {"command":"document.get-info"}
        {"command":"session.close","args":{"save":true}}
        """;

    private static readonly Lazy<IReadOnlyList<CliCategory>> Categories = new(CliCatalog.Load);

    [NativeFact]
    public async Task SessionRoutesUseOneDirectRequestAndDoNotReplayLostReplies()
    {
        var open = await InvokeAsync(true, ["-q", "file", "open", "-f", @"C:\My Docs\fixture.docx", "--show"]);
        Assert.Equal(0, open.ExitCode);
        Assert.Equal("session.open", Assert.Single(open.Requests).Command);
        Assert.Equal("""{"filePath":"C:\\My Docs\\fixture.docx","visible":true}""", open.Requests[0].Args);
        var create = await InvokeAsync(true, ["session", "create", "fixture.docx"], mode: "lost");
        Assert.Equal(1, create.ExitCode);
        Assert.Equal("session.create", Assert.Single(create.Requests).Command);
        Assert.Contains("outcome unknown", create.Stdout, StringComparison.Ordinal);
        var close = await InvokeAsync(true, ["session", "close", "--session=id", "--save=false"]);
        Assert.Equal("session.close", Assert.Single(close.Requests).Command);
        Assert.Equal("id", close.Requests[0].SessionId);
        Assert.Equal("""{"save":false}""", close.Requests[0].Args);
    }

    [NativeFact]
    public async Task BatchFallbackPreservesStdinAndPreflightPreventsPartialWrites()
    {
        const string invalid = """
            {"command":"session.create"}
            {"args":{"text":"missing command"}}
            """;
        var managed = await InvokeAsync(false, ["batch"], invalid, "cold");
        Assert.Equal(1, managed.ExitCode);
        Assert.Contains("index 1", managed.Stdout, StringComparison.Ordinal);
        foreach (var mode in new[] { "cold", "incompatible", "differentEnvironment", "ok" })
        {
            var run = await InvokeAsync(true, ["batch"], invalid, mode);
            Assert.Equal(managed.ExitCode, run.ExitCode);
            Assert.Equal(managed.Stdout, run.Stdout);
            Assert.Empty(run.Requests);
        }
    }

    [NativeFact]
    public async Task BatchInputFileHonorsStopOnErrorAndLostRepliesAlwaysStop()
    {
        var file = $"batch {Guid.NewGuid():N}.ndjson";
        var path = Path.Combine(AppContext.BaseDirectory, file);
        try
        {
            await File.WriteAllTextAsync(path, Workflow);
            var stopped = await InvokeAsync(true, ["batch", "--input", file, "--stop-on-error"], mode: "reject");
            var continued = await InvokeAsync(true, ["batch", "-i", file, "--stop-on-error=false"], mode: "reject");
            var lost = await InvokeAsync(true, ["batch", $"--input={file}"], mode: "lost");
            Assert.Equal(1, stopped.ExitCode);
            Assert.Equal(1, continued.ExitCode);
            Assert.Equal(1, lost.ExitCode);
            Assert.Equal(2, stopped.Requests.Count);
            Assert.Equal(5, continued.Requests.Count);
            Assert.Equal(2, lost.Requests.Count);
            Assert.Contains("outcome unknown", lost.Stdout, StringComparison.Ordinal);
        }
        finally
        {
            File.Delete(path);
        }
    }

    [NativeFact]
    public async Task FiveStepBatchMatchesManagedOnOnePipe()
    {
        string[] args = ["-q", "batch", "--stop-on-error"];
        var baseline = await InvokeAsync(false, args, Workflow);
        Assert.Equal(0, baseline.ExitCode);
        Assert.Equal(5, baseline.Requests.Count);
        Assert.Equal("session.create", baseline.Requests[0].Command);
        Assert.All(baseline.Requests.Skip(1), request => Assert.Equal("test-session", request.SessionId));
        Assert.Equal("""{"search_text":"Title","replace_text":"Report"}""", baseline.Requests[2].Args);

        async Task<double> MeasureAsync(bool native)
        {
            var run = await InvokeAsync(native, args, Workflow);
            Assert.Equal(0, run.ExitCode);
            Assert.Equal(baseline.Stdout, run.Stdout);
            Assert.Equal(ServiceProtocol.Serialize(baseline.Requests), ServiceProtocol.Serialize(run.Requests));
            return run.ElapsedMs;
        }

        // The baseline and this parity check are the excluded warm-up pair.
        _ = await MeasureAsync(true);
        var managed = new double[24];
        var fast = new double[24];
        for (var i = 0; i < managed.Length; i++)
        {
            if (i % 2 == 0)
            {
                managed[i] = await MeasureAsync(false);
                fast[i] = await MeasureAsync(true);
            }
            else
            {
                fast[i] = await MeasureAsync(true);
                managed[i] = await MeasureAsync(false);
            }
        }

        foreach (var (name, samples) in new[] { ("managed", managed), ("native", fast) })
        {
            Array.Sort(samples);
            output.WriteLine($"{name}: median {(samples[11] + samples[12]) / 2:F2} ms, p95 {samples[22]:F2} ms");
        }
    }

    private sealed record Invocation(int ExitCode, string Stdout, List<ServiceRequest> Requests, double ElapsedMs);

    private static async Task<Invocation> InvokeAsync(bool native, string[] args, string? input = null, string mode = "ok")
    {
        var name = ServiceSecurity.GetPrivatePipeName(Guid.NewGuid().ToString("N"));
        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15));
        var token = timeout.Token;
        await using var server = mode == "cold" ? null : ServiceSecurity.CreateSecureServer(name);
        var start = new ProcessStartInfo(Path.Combine(AppContext.BaseDirectory, native ? "wordcli-fast.exe" : "wordcli.exe"))
        {
            WorkingDirectory = AppContext.BaseDirectory,
            UseShellExecute = false,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            CreateNoWindow = true
        };
        start.Environment["WORDMCP_CLI_PIPE"] = name;
        start.Environment["WORDMCP_CLI_TRACE"] = "1";
        foreach (var arg in args)
        {
            start.ArgumentList.Add(arg);
        }

        var requests = new List<ServiceRequest>();
        var clock = Stopwatch.StartNew();
        using var process = Process.Start(start)!;
        var stdout = process.StandardOutput.ReadToEndAsync(token);
        var stderr = process.StandardError.ReadToEndAsync(token);
        await process.StandardInput.WriteAsync(input.AsMemory(), token);
        process.StandardInput.Close();
        if (server is not null)
        {
            await server.WaitForConnectionAsync(token);
            using var reader = new StreamReader(server, Encoding.UTF8, false, 4096, leaveOpen: true);
            while (await reader.ReadLineAsync(token) is { } line)
            {
                var request = ServiceProtocol.Deserialize<ServiceRequest>(line)!;
                ServiceResponse response;
                if (request.Command == ServiceProtocol.CliBatchEnvironment)
                {
                    response = mode switch
                    {
                        "incompatible" => ServiceResponse.Fail("old daemon"),
                        "differentEnvironment" => ServiceResponse.Ok("other"),
                        _ => ServiceResponse.Ok(DecisionEnvironment.Fingerprint())
                    };
                }
                else if (request.Command == ServiceProtocol.CliBatchPrepare)
                {
                    response = BatchRunner.PrepareNativeBatch(request.Args!, Categories.Value);
                }
                else
                {
                    requests.Add(request);
                    if (mode == "lost" && (request.Source == "cli" || requests.Count == 2))
                    {
                        server.Disconnect();
                        break;
                    }

                    response = mode == "reject" && requests.Count == 2
                        ? ServiceResponse.Fail("rejected")
                        : request.Command is "session.open" or "session.create"
                            ? ServiceResponse.Ok(new { sessionId = "test-session" })
                            : ServiceResponse.Ok(new { success = true });
                }

                await server.WriteAsync(Encoding.UTF8.GetBytes(ServiceProtocol.Serialize(response) + "\n"), token);
            }
        }

        await process.WaitForExitAsync(token);
        clock.Stop();
        var route = mode is "cold" or "incompatible" or "differentEnvironment" ? "managed" : "native";
        Assert.Equal(native ? $"wordcli-fast: {route}" : string.Empty, (await stderr).Trim());
        return new Invocation(process.ExitCode, await stdout, requests, clock.Elapsed.TotalMilliseconds);
    }
}
