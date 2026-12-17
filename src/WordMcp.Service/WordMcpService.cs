using System.Diagnostics;
using System.Globalization;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Extensions.Logging;
using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Commands.Paragraph;
using WordMcp.Core.Commands.Shape;
using WordMcp.Core.Models;
using WordMcp.Service.Generated;
using LocalDecisions;

namespace WordMcp.Service;

/// <summary>
/// Holds the Word sessions and executes the commands that operate on them.
/// </summary>
/// <remarks>
/// <para>This is the piece that makes a session outlive a single client. It owns the
/// <see cref="SessionManager"/> and exposes it only through <see cref="ProcessAsync"/>, whose
/// request and response types are plain data. Nothing in the contract carries a COM object or a
/// delegate, so the same service can be called in-process or across a named pipe without the
/// callers noticing which one they got.</para>
/// <para>The class is deliberately transport agnostic: it neither opens a pipe nor reads a
/// console. A host does that and calls in here.</para>
/// </remarks>
public sealed class WordMcpService : IDisposable
{
    private const int MaxDecisionParagraphs = 50;
    private const int MaxDecisionLabelLength = 256;
    private static readonly string[] ParagraphAlignments = ["left", "center", "right", "justify"];
    private static readonly string[] ParagraphLineSpacingRules = ["single", "1.5", "double", "at-least", "exactly", "multiple"];
    private static readonly JsonSerializerOptions VerifyStateJson = new()
    {
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
    };

    /// <summary>
    /// The idle period used when the caller does not specify one.
    /// </summary>
    public static readonly TimeSpan DefaultIdleTimeout = TimeSpan.FromMinutes(30);

    private readonly SemaphoreSlim _openGate = new(1, 1);
    private readonly OrphanWordCleanup _cleanup;
    private readonly SessionManager _sessions;
    private readonly TimeProvider _clock;
    private readonly ILogger? _logger;
    private long _lastActivityTicks;
    private int _disposed;

    /// <summary>
    /// Creates a service instance.
    /// </summary>
    /// <param name="logger">Optional logger handed to every session.</param>
    /// <param name="idleTimeout">Idle period after which <see cref="IsIdle"/> reports <c>true</c>.</param>
    /// <param name="clock">Time source; injected by tests so idle behaviour can be checked without waiting.</param>
    public WordMcpService(
        ILogger? logger = null,
        TimeSpan? idleTimeout = null,
        TimeProvider? clock = null)
    {
        _logger = logger;
        _clock = clock ?? TimeProvider.System;
        _cleanup = new OrphanWordCleanup(logger);
        _sessions = new SessionManager(logger);
        IdleTimeout = idleTimeout ?? DefaultIdleTimeout;
        StartedAt = _clock.GetUtcNow();
        _lastActivityTicks = StartedAt.UtcTicks;
    }

    /// <summary>
    /// Gets the UTC time the service was created.
    /// </summary>
    public DateTimeOffset StartedAt { get; }

    /// <summary>
    /// Gets the idle period after which the service may shut itself down.
    /// </summary>
    public TimeSpan IdleTimeout { get; }

    /// <summary>
    /// Gets the UTC time of the most recent request.
    /// </summary>
    public DateTimeOffset LastActivityAt
        => new(Interlocked.Read(ref _lastActivityTicks), TimeSpan.Zero);

    /// <summary>
    /// Gets a value indicating whether a client asked the service to stop.
    /// </summary>
    public bool ShutdownRequested { get; private set; }

    /// <summary>
    /// Gets the number of open sessions.
    /// </summary>
    public int SessionCount => _sessions.List().Count;

    /// <summary>
    /// Gets a value indicating whether the service has been idle long enough to exit.
    /// </summary>
    /// <remarks>
    /// An open session always counts as active, however long ago it was last touched. Closing
    /// Word underneath a client that still holds a session id would turn a dormant workflow into
    /// a broken one, which is worse than a process sitting idle.
    /// </remarks>
    public bool IsIdle
        => SessionCount == 0 && _clock.GetUtcNow() - LastActivityAt >= IdleTimeout;

    /// <summary>
    /// Resolves the batch behind a session id.
    /// </summary>
    /// <param name="sessionId">The session identifier.</param>
    /// <returns>The batch for that session.</returns>
    /// <exception cref="KeyNotFoundException">No session with this id exists.</exception>
    public IWordBatch GetBatch(string? sessionId)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            throw new ArgumentException(
                "session_id is required. Call file(action:'open', path:'C:\\\\...\\\\document.docx') first.",
                nameof(sessionId));
        }

        return _sessions.GetBatch(sessionId);
    }

    /// <summary>
    /// Runs a single command.
    /// </summary>
    /// <param name="request">The command and its arguments.</param>
    /// <param name="cancellationToken">Token that cancels the command.</param>
    /// <returns>The result, with any failure reported as an unsuccessful response rather than an exception.</returns>
    public async Task<ServiceResponse> ProcessAsync(
        ServiceRequest request,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        ObjectDisposedException.ThrowIf(Volatile.Read(ref _disposed) == 1, this);

        Interlocked.Exchange(ref _lastActivityTicks, _clock.GetUtcNow().UtcTicks);

        try
        {
            return await DispatchAsync(request, cancellationToken).ConfigureAwait(false);
        }
#pragma warning disable CA1031 // Service boundary: a failed command must not take the service down
        catch (Exception ex)
        {
            _logger?.LogWarning(ex, "Command {Command} failed", request.Command);
            return ServiceResponse.Fail(Describe(ex), ex.GetType().Name);
        }
#pragma warning restore CA1031
        finally
        {
            Interlocked.Exchange(ref _lastActivityTicks, _clock.GetUtcNow().UtcTicks);
        }
    }

    /// <summary>
    /// Saves and closes every session, then terminates any Word process left behind.
    /// </summary>
    public void Dispose()
    {
        if (Interlocked.CompareExchange(ref _disposed, 1, 0) != 0)
        {
            return;
        }

        // Order matters: the session manager saves and closes documents cleanly, and only what
        // survives that is genuinely orphaned.
        _sessions.Dispose();
        _cleanup.CleanUp();
        _openGate.Dispose();
    }

    private async Task<ServiceResponse> DispatchAsync(ServiceRequest request, CancellationToken cancellationToken)
        => request.Command switch
        {
            "service.ping" => ServiceResponse.Ok(new { pong = true, processId = Environment.ProcessId }),
            "service.status" => ServiceResponse.Ok(BuildStatus()),
            "service.shutdown" => Shutdown(),
            "session.open" => await OpenAsync(request, create: false, cancellationToken).ConfigureAwait(false),
            "session.create" => await OpenAsync(request, create: true, cancellationToken).ConfigureAwait(false),
            "session.save" => Save(request.SessionId),
            "session.close" => Close(request.SessionId, Args(request).Save ?? true),
            "session.list" => List(),
            "session.test" => Test(Args(request).FilePath),
            "decision.choose" => await ChooseAsync(request, cancellationToken).ConfigureAwait(false),
            "decision.run" => await RunDecisionAsync(request, cancellationToken).ConfigureAwait(false),
            "decision.verify" => await VerifyDecisionAsync(request, cancellationToken).ConfigureAwait(false),
            "decision.status" => ServiceResponse.Ok(LocalDecision.Status()),
            _ => InvokeTool(request)
        };

    private static readonly string[] DecisionActions = ["paragraph.set-style", "paragraph.set-alignment", "paragraph.format"];
    private static readonly Dictionary<string, string> DecisionArgumentActions = new(StringComparer.Ordinal)
    {
        ["style"] = "paragraph.set-style",
        ["alignment"] = "paragraph.set-alignment",
        ["space_before"] = "paragraph.format",
        ["space_after"] = "paragraph.format",
        ["line_spacing"] = "paragraph.format",
        ["line_spacing_rule"] = "paragraph.format",
        ["left_indent"] = "paragraph.format",
        ["right_indent"] = "paragraph.format",
        ["first_line_indent"] = "paragraph.format",
        ["keep_with_next"] = "paragraph.format",
        ["keep_together"] = "paragraph.format",
        ["page_break_before"] = "paragraph.format"
    };

    private static readonly Dictionary<string, string> DecisionActionDescriptions = new(StringComparer.Ordinal)
    {
        ["paragraph.set-style"] = "apply a style, e.g. turn text into a heading (Heading 1, Title) or back to Normal",
        ["paragraph.set-alignment"] = "align a paragraph left, centered, right or justified",
        ["paragraph.format"] = "change spacing, indents, line spacing or page-break rules"
    };

    private async Task<ServiceResponse> ChooseAsync(ServiceRequest request, CancellationToken cancellationToken)
    {
        var total = Stopwatch.StartNew();
        var args = ReadDecisionArgs(request);
        var steps = ParseDecisionSteps(request.Args, LocalDecision.MaxPlanSteps);
        ArgumentException.ThrowIfNullOrWhiteSpace(args.Goal);
        ValidateDecisionThreshold(args.Threshold);

        if (args.Execute && steps is null)
        {
            throw new ArgumentException("execute requires a steps array.");
        }

        if (args.Execute)
        {
            RequireDecisionStepArgs(steps!);
        }

        using var overrides = LocalDecision.Override(args.Model, args.Account, args.Escalate);
        LocalDecision.EnsureEnabled(args.AllowCloud, prefetch: true);

        var timer = Stopwatch.StartNew();
        var targets = CollectDecisionTargets(request.SessionId, "word_choose");
        var collectMs = timer.ElapsedMilliseconds;

        if (steps is not null)
        {
            timer.Restart();
            var plan = await LocalDecision.ChoosePlanAsync(
                args.Goal,
                "paragraph",
                targets,
                DecisionActions,
                steps.Select(step => step.Text).ToArray(),
                args.AllowCloud,
                args.Threshold,
                DecisionActionDescriptions,
                cancellationToken).ConfigureAwait(false);
            var planMs = timer.ElapsedMilliseconds;

            if (args.Execute)
            {
                timer.Restart();
                var preparedArgs = new Dictionary<int, Dictionary<string, JsonElement>>();
                var execution = ExecutePlan(
                    plan,
                    step =>
                    {
                        try
                        {
                            preparedArgs.Add(
                                step.Step,
                                BuildDecisionActionArgs(step.Target, step.Action, steps[step.Step - 1].Args));
                            return null;
                        }
                        catch (Exception ex) when (ex is ArgumentException or InvalidOperationException)
                        {
                            return ex.Message;
                        }
                    },
                    step => InvokeTool(new ServiceRequest
                    {
                        Command = step.Action!,
                        SessionId = request.SessionId,
                        Args = JsonSerializer.Serialize(preparedArgs[step.Step]),
                        Source = "decision.execute"
                    }));
                return ServiceResponse.Ok(WithTimings(
                    execution, collectMs, planMs, timer.ElapsedMilliseconds, total.ElapsedMilliseconds));
            }

            return ServiceResponse.Ok(WithTimings(plan, collectMs, planMs, null, total.ElapsedMilliseconds));
        }

        timer.Restart();
        var result = await LocalDecision.ChooseAsync(
            args.Goal,
            "paragraph",
            targets,
            DecisionActions,
            args.AllowCloud,
            args.Threshold,
            DecisionActionDescriptions,
            cancellationToken).ConfigureAwait(false);

        return ServiceResponse.Ok(WithTimings(
            result, collectMs, timer.ElapsedMilliseconds, null, total.ElapsedMilliseconds));
    }

    private async Task<ServiceResponse> RunDecisionAsync(ServiceRequest request, CancellationToken cancellationToken)
    {
        var args = ReadDecisionArgs(request);
        var steps = ParseDecisionSteps(request.Args, LocalDecision.MaxRunSteps);
        if (args.Allowed is null)
        {
            if (steps is null)
                throw new ArgumentException($"steps must contain 1-{LocalDecision.MaxRunSteps} strings or objects.");
            RequireDecisionStepArgs(steps);
        }
        else if (steps is not null)
        {
            throw new ArgumentException("Use allowed instead of steps, not both.");
        }
        ArgumentException.ThrowIfNullOrWhiteSpace(args.Goal);
        ValidateDecisionThreshold(args.Threshold);

        using var overrides = LocalDecision.Override(args.Model, args.Account, args.Escalate);
        LocalDecision.EnsureEnabled(args.AllowCloud, prefetch: true);

        var sessionId = request.SessionId;
        if (args.Allowed is { } allowed)
        {
            var batch = GetBatch(sessionId);
            return ServiceResponse.Ok(await LocalDecision.RunAllowedAsync(args.Goal, allowed.GetRawText(),
                ValidateAllowed, (operation, token) =>
                {
                    token.ThrowIfCancellationRequested();
                    if (operation.Action == "shape.read")
                    {
                        var name = operation.Args.GetProperty("name").GetString();
                        var shape = new ShapeCommands().List(batch).Shapes
                            .SingleOrDefault(s => string.Equals(s.Name, name, StringComparison.Ordinal))
                            ?? throw new StaleTargetException("The approved shape no longer exists.");
                        return Task.FromResult<object?>(shape);
                    }
                    if (!GeneratedToolDispatch.TryInvoke(operation.Action, () => batch, operation.Args, out var value))
                        throw new InvalidOperationException($"Unknown Word action '{operation.Action}'.");
                    if (value is ResultBase { Success: false } failure)
                        throw new InvalidOperationException(failure.Message ?? $"Word action '{operation.Action}' failed.");
                    return Task.FromResult(value);
                }, args.AllowCloud, args.Threshold, cancellationToken).ConfigureAwait(false));
        }
        var result = await RunParagraphStepsAsync(
            args.Goal,
            steps!,
            () => new ParagraphCommands().List(GetBatch(sessionId), take: MaxDecisionParagraphs + 1),
            InvokeTool,
            sessionId,
            args.AllowCloud,
            args.Threshold,
            cancellationToken).ConfigureAwait(false);
        return ServiceResponse.Ok(result);
    }

    internal static void ValidateAllowed(AllowedAction operation)
    {
        switch (operation.Action)
        {
            case "table.read":
                operation.RequireArguments("index");
                break;
            case "table.set-cell":
                operation.RequireArguments("index", "row", "column", "text");
                break;
            case "table.set-style":
                operation.RequireArguments("index", "style");
                break;
            case "content-control.set-text":
                operation.RequireArguments("id", "text");
                break;
            case "bookmark.get-text":
            case "shape.read":
                operation.RequireArguments("name");
                break;
            default:
                throw new ArgumentException($"Unsupported allowed Word action '{operation.Action}'.");
        }

        foreach (var argument in operation.Args.EnumerateObject())
        {
            if (argument.Name is "index" or "row" or "column")
            {
                if (argument.Value.ValueKind != JsonValueKind.Number || !argument.Value.TryGetInt32(out var n) || n < 1)
                    throw new ArgumentException($"{argument.Name} must be a positive integer.");
            }
            else if (argument.Value.ValueKind != JsonValueKind.String ||
                argument.Value.GetString()!.Contains('\0') ||
                (argument.Name != "text" && string.IsNullOrWhiteSpace(argument.Value.GetString())))
            {
                throw new ArgumentException($"Invalid {operation.Action} argument '{argument.Name}'.");
            }
        }
    }

    private async Task<ServiceResponse> VerifyDecisionAsync(ServiceRequest request, CancellationToken cancellationToken)
    {
        var total = Stopwatch.StartNew();
        var args = ReadDecisionArgs(request);
        if (string.IsNullOrWhiteSpace(args.Expectation))
        {
            throw new ArgumentException("expectation is required.");
        }

        ValidateDecisionThreshold(args.Threshold);

        using var overrides = LocalDecision.Override(args.Model, args.Account, args.Escalate);
        LocalDecision.EnsureEnabled(args.AllowCloud, prefetch: true);

        var timer = Stopwatch.StartNew();
        var state = BuildVerifyState(CollectDecisionTargets(request.SessionId, "word_verify"));
        var collectMs = timer.ElapsedMilliseconds;
        timer.Restart();
        var result = await LocalDecision.VerifyAsync(
            args.Expectation,
            "document",
            state,
            args.AllowCloud,
            args.Threshold,
            cancellationToken).ConfigureAwait(false);

        return ServiceResponse.Ok(WithTimings(
            result, collectMs, timer.ElapsedMilliseconds, null, total.ElapsedMilliseconds));
    }

    /// <summary>
    /// Runs caller-written paragraph steps one at a time. Each step observes the same paragraph
    /// candidates <c>decision.choose</c> collects and executes the chosen action exactly like
    /// <c>decision.choose</c> with <c>execute</c> does, using that step's args.
    /// </summary>
    internal static Task<RunResult> RunParagraphStepsAsync(
        string goal,
        IReadOnlyList<ParsedDecisionStep> steps,
        Func<ParagraphListResult> listParagraphs,
        Func<ServiceRequest, ServiceResponse> invoke,
        string? sessionId,
        bool allowCloud,
        double threshold,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(steps);
        ArgumentNullException.ThrowIfNull(listParagraphs);
        ArgumentNullException.ThrowIfNull(invoke);

        var inputs = new RunStepInput[steps.Count];
        var stepArgs = new Dictionary<RunStepInput, IReadOnlyDictionary<string, JsonElement>>(ReferenceEqualityComparer.Instance);
        for (var index = 0; index < steps.Count; index++)
        {
            inputs[index] = new RunStepInput(steps[index].Text);
            stepArgs.Add(inputs[index], steps[index].Args);
        }

        // Paragraph labels omit spacing and indents, so the args a step applied are part of the
        // signature; otherwise two different format steps on one paragraph would look stuck.
        var applied = new SortedDictionary<string, SortedDictionary<string, string>>(StringComparer.Ordinal);

        Task<RunObservation> Observe(CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var paragraphs = listParagraphs();
            EnsureDecisionScope(paragraphs.TotalCount, "word_run");
            var targets = BuildDecisionTargets(paragraphs);
            return Task.FromResult(new RunObservation(targets, DecisionActions, BuildRunSignature(targets, applied)));
        }

        Task<object?> Act(RunStepInput step, string target, string action, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var actionArgs = BuildDecisionActionArgs(target, action, stepArgs[step]);
            ServiceResponse response;
            try
            {
                response = invoke(new ServiceRequest
                {
                    Command = action,
                    SessionId = sessionId,
                    Args = JsonSerializer.Serialize(actionArgs),
                    Source = "decision.run"
                });
            }
            catch (ArgumentOutOfRangeException ex) when (ex.ParamName == "index")
            {
                throw new StaleTargetException(ex.Message, ex);
            }

            if (!response.Success)
            {
                throw new InvalidOperationException(response.ErrorMessage ?? "The paragraph command failed.");
            }

            if (!applied.TryGetValue(target, out var record))
            {
                record = new SortedDictionary<string, string>(StringComparer.Ordinal);
                applied.Add(target, record);
            }

            foreach (var (name, value) in actionArgs)
            {
                if (name != "index")
                {
                    record[name] = value.GetRawText();
                }
            }

            using var document = JsonDocument.Parse(response.Result ?? "null");
            return Task.FromResult<object?>(document.RootElement.Clone());
        }

        return LocalDecision.RunAsync(
            goal,
            "paragraph",
            inputs,
            Observe,
            Act,
            allowCloud,
            threshold,
            DecisionActionDescriptions,
            cancellationToken);
    }

    private static string BuildRunSignature(
        IReadOnlyDictionary<string, string> targets,
        SortedDictionary<string, SortedDictionary<string, string>> applied)
    {
        var builder = new StringBuilder();
        foreach (var (target, label) in targets)
        {
            builder.Append(target).Append('=').Append(label).Append('\n');
        }

        foreach (var (target, record) in applied)
        {
            builder.Append(target).Append(':');
            foreach (var (name, value) in record)
            {
                builder.Append(name).Append('=').Append(value).Append(';');
            }

            builder.Append('\n');
        }

        return builder.ToString();
    }

    private Dictionary<string, string> CollectDecisionTargets(string? sessionId, string command)
    {
        var paragraphList = new ParagraphCommands().List(GetBatch(sessionId), take: MaxDecisionParagraphs + 1);
        EnsureDecisionScope(paragraphList.TotalCount, command);
        return BuildDecisionTargets(paragraphList);
    }

    internal static Dictionary<string, string> BuildDecisionTargets(ParagraphListResult paragraphs)
    {
        ArgumentNullException.ThrowIfNull(paragraphs);
        return paragraphs.Paragraphs.ToDictionary(
            paragraph => $"paragraph:{paragraph.Index}",
            BuildDecisionTargetLabel,
            StringComparer.Ordinal);
    }

    /// <summary>The compact JSON state <c>decision.verify</c> checks: the same labels choose collects.</summary>
    internal static string BuildVerifyState(IReadOnlyDictionary<string, string> targets)
        => JsonSerializer.Serialize(new { paragraphs = targets }, VerifyStateJson);

    /// <summary>
    /// Adds <c>timingsMs</c> (collect, decide, execute when executed, total) to a decision result
    /// without changing any of its existing fields.
    /// </summary>
    internal static JsonObject WithTimings(object result, long collectMs, long decideMs, long? executeMs, long totalMs)
    {
        var node = JsonSerializer.SerializeToNode(result, ServiceProtocol.JsonOptions)?.AsObject()
            ?? throw new InvalidOperationException("The decision result is empty.");
        var timings = new JsonObject
        {
            ["collect"] = collectMs,
            ["decide"] = decideMs
        };
        if (executeMs is { } execute)
        {
            timings["execute"] = execute;
        }

        timings["total"] = totalMs;
        node["timingsMs"] = timings;
        return node;
    }

    private static DecisionArgs ReadDecisionArgs(ServiceRequest request)
        => request.Args is null
            ? new DecisionArgs()
            : ServiceProtocol.Deserialize<DecisionArgs>(request.Args) ?? new DecisionArgs();

    private static void ValidateDecisionThreshold(double threshold)
    {
        if (!double.IsFinite(threshold) || threshold is < 0.5 or > 1)
        {
            throw new ArgumentException("threshold must be between 0.5 and 1.");
        }
    }

    internal static List<ParsedDecisionStep>? ParseDecisionSteps(string? argsJson, int maxSteps)
    {
        if (string.IsNullOrWhiteSpace(argsJson))
        {
            return null;
        }

        using var document = JsonDocument.Parse(argsJson);
        if (document.RootElement.ValueKind != JsonValueKind.Object
            || !document.RootElement.TryGetProperty("steps", out var stepsElement))
        {
            return null;
        }

        if (stepsElement.ValueKind != JsonValueKind.Array)
        {
            throw new ArgumentException("steps must be a JSON array of strings or objects with text and optional args.");
        }

        var elements = stepsElement.EnumerateArray().ToArray();
        if (elements.Length < 1 || elements.Length > maxSteps)
        {
            throw new ArgumentException($"steps must contain 1-{maxSteps} strings or objects.");
        }

        var steps = new List<ParsedDecisionStep>(elements.Length);
        for (var index = 0; index < elements.Length; index++)
        {
            var step = elements[index];
            if (step.ValueKind == JsonValueKind.String)
            {
                var text = step.GetString()!;
                ValidateDecisionStepText(text, index);
                steps.Add(new ParsedDecisionStep(text, new Dictionary<string, JsonElement>(StringComparer.Ordinal)));
                continue;
            }

            if (step.ValueKind != JsonValueKind.Object)
            {
                throw new ArgumentException("Each step must be a string or an object with text and optional args.");
            }

            var properties = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
            foreach (var property in step.EnumerateObject())
            {
                if (!properties.TryAdd(property.Name, property.Value))
                {
                    throw new ArgumentException($"steps[{index}] contains duplicate property '{property.Name}'.");
                }
            }

            if (properties.Keys.Any(key => key is not ("text" or "args")))
            {
                throw new ArgumentException($"steps[{index}] accepts only 'text' and 'args' properties.");
            }

            if (!properties.TryGetValue("text", out var textElement) || textElement.ValueKind != JsonValueKind.String)
            {
                throw new ArgumentException($"steps[{index}].text must contain 1-200 non-whitespace characters.");
            }

            var stepText = textElement.GetString()!;
            ValidateDecisionStepText(stepText, index);
            var stepArgs = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
            if (properties.TryGetValue("args", out var argsElement))
            {
                if (argsElement.ValueKind != JsonValueKind.Object)
                {
                    throw new ArgumentException($"steps[{index}].args must be a JSON object.");
                }

                foreach (var property in argsElement.EnumerateObject())
                {
                    var name = NormalizeDecisionArgumentName(property.Name);
                    if (!DecisionArgumentActions.ContainsKey(name))
                    {
                        throw new ArgumentException(
                            $"Unknown argument '{property.Name}' in steps[{index}].args.");
                    }

                    if (!stepArgs.TryAdd(name, property.Value.Clone()))
                    {
                        throw new ArgumentException(
                            $"steps[{index}].args contains duplicate aliases for '{name}'.");
                    }

                    ValidateDecisionArgument(name, property.Value, index);
                }
            }

            if (stepArgs.Keys.Select(key => DecisionArgumentActions[key]).Distinct(StringComparer.Ordinal).Count() > 1)
            {
                throw new ArgumentException($"steps[{index}].args cannot mix arguments for different paragraph actions.");
            }

            steps.Add(new ParsedDecisionStep(stepText, stepArgs));
        }

        return steps;
    }

    private static void ValidateDecisionStepText(string text, int index)
    {
        if (string.IsNullOrWhiteSpace(text) || text.Length > 200)
        {
            throw new ArgumentException($"steps[{index}] must contain 1-200 non-whitespace characters.");
        }
    }

    // Every executable Word action needs a value, so a step without args could only fail after its decision call.
    internal static void RequireDecisionStepArgs(IReadOnlyList<ParsedDecisionStep> steps)
    {
        for (var index = 0; index < steps.Count; index++)
        {
            if (steps[index].Args.Count == 0)
            {
                throw new ArgumentException(
                    $"steps[{index}].args is required to change the document: give the value to apply (style, alignment, "
                    + "or a paragraph format setting), e.g. {\"text\":\"Center the summary\",\"args\":{\"alignment\":\"center\"}}.");
            }
        }
    }

    private static string NormalizeDecisionArgumentName(string name)
    {
        var normalized = name.Replace("-", string.Empty, StringComparison.Ordinal)
            .Replace("_", string.Empty, StringComparison.Ordinal);
        foreach (var canonical in DecisionArgumentActions.Keys)
        {
            if (canonical.Replace("_", string.Empty, StringComparison.Ordinal)
                .Equals(normalized, StringComparison.OrdinalIgnoreCase))
            {
                return canonical;
            }
        }

        return string.Empty;
    }

    private static void ValidateDecisionArgument(string name, JsonElement value, int stepIndex)
    {
        if (value.ValueKind == JsonValueKind.Null)
        {
            throw new ArgumentException($"steps[{stepIndex}].args.{name} cannot be null.");
        }

        if (name is "style" or "alignment" or "line_spacing_rule")
        {
            if (value.ValueKind != JsonValueKind.String || string.IsNullOrWhiteSpace(value.GetString()))
            {
                throw new ArgumentException($"steps[{stepIndex}].args.{name} must be a non-empty string.");
            }

            if (name == "alignment"
                && !ParagraphAlignments.Contains(value.GetString(), StringComparer.OrdinalIgnoreCase))
            {
                throw new ArgumentException("alignment must be left, center, right or justify.");
            }

            if (name == "line_spacing_rule"
                && !ParagraphLineSpacingRules.Contains(value.GetString(), StringComparer.OrdinalIgnoreCase))
            {
                throw new ArgumentException(
                    "line-spacing-rule must be single, 1.5, double, at-least, exactly or multiple.");
            }

            return;
        }

        if (name is "space_before" or "space_after" or "line_spacing" or "left_indent" or "right_indent" or "first_line_indent")
        {
            if (value.ValueKind != JsonValueKind.Number || !value.TryGetDouble(out var number) || !double.IsFinite(number))
            {
                throw new ArgumentException($"steps[{stepIndex}].args.{name} must be a finite number.");
            }

            if ((name is "space_before" or "space_after") && number < 0)
            {
                throw new ArgumentException($"{name.Replace('_', '-')} cannot be negative.");
            }

            if (name == "line_spacing" && number <= 0)
            {
                throw new ArgumentException("line-spacing must be greater than 0.");
            }

            return;
        }

        if (value.ValueKind is not (JsonValueKind.True or JsonValueKind.False))
        {
            throw new ArgumentException($"steps[{stepIndex}].args.{name} must be a boolean.");
        }
    }

    internal static DecisionExecutionResult ExecutePlan(
        PlanResult plan,
        Func<PlanStep, string?> validateSelected,
        Func<PlanStep, ServiceResponse> executeSelected)
    {
        ArgumentNullException.ThrowIfNull(plan);
        ArgumentNullException.ThrowIfNull(validateSelected);
        ArgumentNullException.ThrowIfNull(executeSelected);

        var unresolved = plan.Steps.FirstOrDefault(step => step.Outcome != "selected");
        if (unresolved is not null)
        {
            var message = unresolved.Outcome == "abstained"
                ? $"Plan execution needs every step resolved; step {unresolved.Step} abstained."
                : $"Plan execution needs every step resolved; step {unresolved.Step} was not selected.";
            return new DecisionExecutionResult(
                false,
                plan,
                plan.Steps.Select(step => ExecutionStep(step, false,
                    step.Step == unresolved.Step ? message : null, null)).ToArray(),
                message);
        }

        foreach (var step in plan.Steps)
        {
            string? error;
            try
            {
                error = validateSelected(step);
            }
            catch (Exception ex) when (ex is ArgumentException or InvalidOperationException)
            {
                error = ex.Message;
            }

            if (!string.IsNullOrWhiteSpace(error))
            {
                return new DecisionExecutionResult(
                    false,
                    plan,
                    plan.Steps.Select(item => ExecutionStep(item, false,
                        item.Step == step.Step ? error : null, null)).ToArray(),
                    error);
            }
        }

        var results = new List<DecisionExecutionStep>(plan.Steps.Count);
        for (var index = 0; index < plan.Steps.Count; index++)
        {
            var step = plan.Steps[index];
            try
            {
                var response = executeSelected(step);
                if (!response.Success)
                {
                    var message = response.ErrorMessage ?? "The paragraph command failed.";
                    results.Add(ExecutionStep(step, false, message, null));
                    results.AddRange(plan.Steps.Skip(index + 1)
                        .Select(item => ExecutionStep(item, false, "Not executed because an earlier step failed.", null)));
                    return new DecisionExecutionResult(false, plan, results, message);
                }

                using var resultDocument = JsonDocument.Parse(response.Result ?? "null");
                results.Add(ExecutionStep(step, true, null, resultDocument.RootElement.Clone()));
            }
#pragma warning disable CA1031 // A failed per-step command is returned in that step's result.
            catch (Exception ex)
#pragma warning restore CA1031
            {
                results.Add(ExecutionStep(step, false, ex.Message, null));
                results.AddRange(plan.Steps.Skip(index + 1)
                    .Select(item => ExecutionStep(item, false, "Not executed because an earlier step failed.", null)));
                return new DecisionExecutionResult(false, plan, results, ex.Message);
            }
        }

        return new DecisionExecutionResult(true, plan, results, null);
    }

    private static DecisionExecutionStep ExecutionStep(
        PlanStep step,
        bool executed,
        string? error,
        object? result)
        => new(step.Step, step.Text, step.Outcome, step.Target, step.Action, step.Model, executed, result, error);

    internal static Dictionary<string, JsonElement> BuildDecisionActionArgs(
        string? target,
        string? action,
        IReadOnlyDictionary<string, JsonElement> stepArgs)
    {
        ArgumentNullException.ThrowIfNull(stepArgs);
        if (action is not ("paragraph.set-style" or "paragraph.set-alignment" or "paragraph.format"))
        {
            throw new InvalidOperationException($"Cannot execute unsupported action '{action}'.");
        }

        if (target is null
            || !target.StartsWith("paragraph:", StringComparison.Ordinal)
            || !int.TryParse(target.AsSpan("paragraph:".Length), NumberStyles.None, CultureInfo.InvariantCulture, out var index)
            || index < 1)
        {
            throw new InvalidOperationException($"Cannot execute invalid paragraph target '{target}'.");
        }

        if (stepArgs.Keys.Any(name => !DecisionArgumentActions[name].Equals(action, StringComparison.Ordinal)))
        {
            throw new ArgumentException($"The supplied args do not match selected action '{action}'.");
        }

        var required = action switch
        {
            "paragraph.set-style" => "style",
            "paragraph.set-alignment" => "alignment",
            "paragraph.format" => null,
            _ => throw new InvalidOperationException($"Cannot execute unsupported action '{action}'.")
        };
        if (required is not null && !stepArgs.ContainsKey(required))
        {
            throw new ArgumentException($"args.{required.Replace('_', '-')} is required to execute '{action}'.");
        }

        if (action == "paragraph.format" && stepArgs.Count == 0)
        {
            throw new ArgumentException("At least one paragraph format argument is required to execute paragraph.format.");
        }

        using var indexDocument = JsonDocument.Parse(index.ToString(CultureInfo.InvariantCulture));
        var actionArgs = new Dictionary<string, JsonElement>(StringComparer.Ordinal)
        {
            ["index"] = indexDocument.RootElement.Clone()
        };
        foreach (var (name, value) in stepArgs)
        {
            actionArgs.Add(name, value);
        }

        return actionArgs;
    }

    internal static void EnsureDecisionScope(int paragraphCount, string command = "word_choose")
    {
        if (paragraphCount > MaxDecisionParagraphs)
        {
            throw new InvalidOperationException(
                $"{command} supports documents with at most {MaxDecisionParagraphs} paragraphs; "
                + $"this document has {paragraphCount}. No partial decision was made.");
        }
    }

    internal static string BuildDecisionTargetLabel(ParagraphInfo paragraph)
    {
        ArgumentNullException.ThrowIfNull(paragraph);
        var style = Compact(paragraph.Style);
        var alignment = Compact(paragraph.Alignment);
        var text = Compact(paragraph.Text);
        var prefix = FormattableString.Invariant($"Style: {Truncate(style, 48)}; alignment: {Truncate(alignment, 16)}; outline level: {paragraph.OutlineLevel}; text: ");
        var textLength = Math.Max(0, MaxDecisionLabelLength - prefix.Length);
        return Truncate(prefix + Truncate(text, textLength), MaxDecisionLabelLength);
    }

    private static string Compact(string? value)
        => string.IsNullOrWhiteSpace(value)
            ? string.Empty
            : string.Join(' ', value.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    private static string Truncate(string value, int maxLength)
    {
        if (value.Length <= maxLength)
        {
            return value;
        }

        var length = maxLength;
        if (length > 0 && char.IsHighSurrogate(value[length - 1]))
        {
            length--;
        }

        return value[..length];
    }

    /// <summary>
    /// Runs a generated tool command against an open session.
    /// </summary>
    /// <remarks>
    /// Everything the service does not handle itself is a tool command. The session is resolved
    /// lazily, so a misspelled command is reported as unknown instead of complaining about a
    /// session the caller never needed to supply.
    /// </remarks>
    private ServiceResponse InvokeTool(ServiceRequest request)
    {
        using var document = string.IsNullOrWhiteSpace(request.Args)
            ? JsonDocument.Parse("{}")
            : JsonDocument.Parse(request.Args!);

        return GeneratedToolDispatch.TryInvoke(
            request.Command,
            () => GetBatch(request.SessionId),
            document.RootElement,
            out var result)
            ? ServiceResponse.Ok(result ?? new { success = true })
            : ServiceResponse.Fail(
                $"Unknown command '{request.Command}'.", nameof(NotSupportedException));
    }

    private static SessionArgs Args(ServiceRequest request)
        => (request.Args is null ? null : ServiceProtocol.Deserialize<SessionArgs>(request.Args)) ?? new SessionArgs();

    private ServiceStatus BuildStatus() => new()
    {
        ProcessId = Environment.ProcessId,
        SessionCount = SessionCount,
        StartedAt = StartedAt,
        LastActivityAt = LastActivityAt,
        IdleTimeout = IdleTimeout,
        Version = typeof(WordMcpService).Assembly.GetName().Version?.ToString() ?? "0.1.0"
    };

    private ServiceResponse Shutdown()
    {
        ShutdownRequested = true;
        return ServiceResponse.Ok(new { success = true, message = "Service is shutting down." });
    }

    private async Task<ServiceResponse> OpenAsync(ServiceRequest request, bool create, CancellationToken cancellationToken)
    {
        var args = Args(request);
        var fullPath = NormalizePath(args.FilePath);
        var visible = args.Visible ?? false;
        var timeout = args.TimeoutSeconds ?? 300;

        // Two clients racing on the same document would otherwise open Word twice and the second
        // would fail on the file lock, so opening is serialized across the whole service.
        await _openGate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            if (!create)
            {
                if (!File.Exists(fullPath))
                {
                    throw new FileNotFoundException(
                        $"Word document not found: {fullPath}. Use 'session.create' to create it.", fullPath);
                }

                var existing = _sessions.FindByPath(fullPath);
                if (existing != null)
                {
                    return ServiceResponse.Ok(new
                    {
                        success = true,
                        sessionId = existing.SessionId,
                        filePath = existing.FilePath,
                        visible = existing.Visible,
                        reused = true,
                        message = "Document is already open; reusing the existing session."
                    });
                }
            }
            else if (File.Exists(fullPath))
            {
                throw new IOException(
                    $"File already exists: {fullPath}. Use 'session.open' instead, or choose a different path.");
            }

            var info = create
                ? _sessions.Create(fullPath, visible, timeout)
                : _sessions.Open(fullPath, visible, timeout);

            _cleanup.Track(_sessions.GetBatch(info.SessionId).WordProcessId);

            return ServiceResponse.Ok(new
            {
                success = true,
                sessionId = info.SessionId,
                filePath = info.FilePath,
                visible = info.Visible,
                reused = false,
                message = create
                    ? "Document created and session opened."
                    : "Session opened. Pass session_id to the other tools."
            });
        }
        finally
        {
            _openGate.Release();
        }
    }

    private ServiceResponse Save(string? sessionId)
    {
        GetBatch(sessionId).Save();
        return ServiceResponse.Ok(new { success = true, sessionId, message = "Document saved." });
    }

    private ServiceResponse Close(string? sessionId, bool save)
    {
        if (string.IsNullOrWhiteSpace(sessionId))
        {
            throw new ArgumentException("session_id is required for 'session.close'.", nameof(sessionId));
        }

        // Read the process id before closing; afterwards the batch is gone.
        int? wordProcessId = null;
        try
        {
            wordProcessId = _sessions.GetBatch(sessionId).WordProcessId;
        }
        catch (KeyNotFoundException)
        {
            // Reported through the result below.
        }

        var closed = _sessions.Close(sessionId, save);
        _cleanup.Forget(wordProcessId);

        return ServiceResponse.Ok(new
        {
            success = closed,
            sessionId,
            saved = save && closed,
            message = closed
                ? save ? "Document saved and session closed." : "Session closed without saving."
                : $"No open session with id '{sessionId}'."
        });
    }

    private ServiceResponse List()
    {
        var sessions = _sessions.List()
            .Select(s => new
            {
                sessionId = s.SessionId,
                filePath = s.FilePath,
                visible = s.Visible,
                openedAt = s.OpenedAt
            })
            .ToArray();

        return ServiceResponse.Ok(new { success = true, count = sessions.Length, sessions });
    }

    private static ServiceResponse Test(string? filePath)
    {
        var fullPath = NormalizePath(filePath);
        var extension = Path.GetExtension(fullPath);
        var exists = File.Exists(fullPath);
        var problems = new List<string>();

        if (!exists)
        {
            problems.Add("File does not exist.");
        }

        if (!ComInteropConstants.SupportedExtensions.Contains(extension, StringComparer.OrdinalIgnoreCase))
        {
            problems.Add(string.Create(CultureInfo.InvariantCulture, $"Unsupported extension '{extension}'."));
        }

        if (exists)
        {
            try
            {
                FileAccessValidator.ValidateFileNotLocked(fullPath);
            }
            catch (InvalidOperationException ex)
            {
                problems.Add(ex.Message);
            }

            if (FileAccessValidator.IsIrmProtected(fullPath))
            {
                problems.Add("File appears to be IRM/RMS protected and cannot be automated.");
            }
        }

        return ServiceResponse.Ok(new
        {
            success = problems.Count == 0,
            filePath = fullPath,
            exists,
            extension,
            canOpen = problems.Count == 0,
            problems,
            message = problems.Count == 0 ? "File can be opened." : string.Join(" ", problems)
        });
    }

    private static string NormalizePath(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
        {
            throw new ArgumentException("filePath is required for this command.", nameof(path));
        }

        if (!Path.IsPathFullyQualified(path))
        {
            throw new ArgumentException(
                $"filePath must be absolute, for example C:\\Users\\me\\Documents\\report.docx (got '{path}').",
                nameof(path));
        }

        return Path.GetFullPath(path);
    }

    private static string Describe(Exception ex) => ex switch
    {
        TimeoutException => $"{ex.Message} Word may be showing a dialog; close it and retry.",
        System.Runtime.InteropServices.COMException com =>
            $"Word rejected the operation (HRESULT 0x{com.HResult:X8}): {com.Message}",
        _ => ex.Message
    };

    /// <summary>
    /// Arguments accepted by the <c>session.*</c> commands.
    /// </summary>
    private sealed class SessionArgs
    {
        public string? FilePath { get; init; }

        public bool? Visible { get; init; }

        public bool? Save { get; init; }

        public int? TimeoutSeconds { get; init; }
    }

    private sealed class DecisionArgs
    {
        public JsonElement? Allowed { get; init; }

        public string Goal { get; init; } = string.Empty;

        public bool AllowCloud { get; init; }

        public double Threshold { get; init; } = 0.75;

        public bool Execute { get; init; }

        public string? Model { get; init; }

        public string? Account { get; init; }

        public string? Escalate { get; init; }

        public string? Expectation { get; init; }
    }

    internal sealed record ParsedDecisionStep(string Text, IReadOnlyDictionary<string, JsonElement> Args);

    internal sealed record DecisionExecutionResult(
        bool Success,
        PlanResult Plan,
        IReadOnlyList<DecisionExecutionStep> Steps,
        string? Error);

    internal sealed record DecisionExecutionStep(
        int Step,
        string Text,
        string Outcome,
        string? Target,
        string? Action,
        string? Model,
        bool Executed,
        object? Result,
        string? Error);
}
