using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace WordMcp.McpServer.Tools;

/// <summary>
/// Suggests paragraph targets and actions using the configured local decision model, and may
/// execute selected formatting steps when explicitly requested.
/// </summary>
[McpServerToolType]
public static class WordDecisionTool
{
    private static readonly string[] StepArgumentNames =
    [
        "style", "alignment", "spacebefore", "spaceafter", "linespacing", "linespacingrule",
        "leftindent", "rightindent", "firstlineindent", "keepwithnext", "keeptogether", "pagebreakbefore"
    ];

    /// <summary>
    /// Chooses a paragraph and supported action for the supplied goal, or resolves an optional
    /// plan. Selected formatting steps are applied only when execute is true.
    /// </summary>
    /// <param name="goal">What the decision should accomplish.</param>
    /// <param name="session_id">The open Word session to inspect.</param>
    /// <param name="allow_cloud">Whether cloud processing is explicitly permitted for this request.</param>
    /// <param name="threshold">Minimum confidence required to select a target and action (0.5 to 1).</param>
    /// <param name="steps">Optional caller-written plan of 1-10 strings or objects with text and optional action args.</param>
    /// <param name="execute">Whether to execute the fully resolved, pre-validated plan in order.</param>
    /// <param name="model">Optional model for this request only: ms11, luna, or a model ID.</param>
    /// <param name="account">Optional GitHub login whose gh token is used for this request only.</param>
    /// <param name="escalate">Optional escalation for this request only: auto, luna, ms11, none, or a model ID.</param>
    /// <returns>A selected, partial or abstained decision with target and action identifiers.</returns>
    [McpServerTool(Name = "word_choose", Title = "Choose Word Target", Destructive = true)]
    [Description("Uses the configured local decision model to suggest a paragraph target and action for the goal. "
        + "An optional steps array resolves a whole plan in one decision call. Plan targets reflect the document "
        + "before any edits run. Executable paragraph formatting actions do not shift indexes. "
        + "By default returns only a suggestion. Set execute=true with steps to apply selected formatting actions; "
        + "execution is refused without changes if any step is unresolved or validation fails, and stops on runtime failure. "
        + "Supports full documents with at most 50 paragraphs "
        + "and labels up to 256 characters; larger documents are rejected, not partially assessed. Thresholds are 0.5 to 1. "
        + "model/account/escalate override the saved settings for this call only. The result includes timingsMs. "
        + "Enable decisions with `wordcli decision enable` or WORDMCP_DECISIONS=on. Cloud processing also requires allow_cloud=true.")]
    public static string Choose(
        string goal,
        string session_id,
        [DefaultValue(false)] bool allow_cloud = false,
        [DefaultValue(0.75)] double threshold = 0.75,
        JsonElement[]? steps = null,
        [DefaultValue(false)] bool execute = false,
        string? model = null,
        string? account = null,
        string? escalate = null)
        => WordToolsBase.Execute("word_choose", "choose", () =>
        {
            ValidateSteps(steps, LocalDecisions.LocalDecision.MaxPlanSteps, requireArgs: execute);
            if (execute && steps is null)
            {
                throw new ArgumentException("execute requires a steps array.");
            }

            EnsureEnabled(allow_cloud, model, account, escalate);
            object args = steps is null
                ? new
                {
                    goal,
                    allowCloud = allow_cloud,
                    threshold,
                    model,
                    account,
                    escalate
                }
                : new
                {
                    goal,
                    allowCloud = allow_cloud,
                    threshold,
                    steps,
                    execute,
                    model,
                    account,
                    escalate
                };
            return ServiceBridge.Invoke("decision.choose", session_id, args);
        });

    /// <summary>
    /// Executes caller-written paragraph steps one at a time; each step re-reads the paragraphs,
    /// asks the decision model for the target and action, and applies it with the step's args.
    /// </summary>
    /// <param name="goal">What the steps should accomplish together.</param>
    /// <param name="session_id">The open Word session to change.</param>
    /// <param name="steps">1-20 objects with text and the args to apply; steps without args are rejected.</param>
    /// <param name="allowed">Instead of steps: 1-20 approved {label, action, args} operations. Selectors and values stay local.</param>
    /// <param name="allow_cloud">Whether cloud processing is explicitly permitted for this request.</param>
    /// <param name="threshold">Minimum confidence required to act on a step (0.5 to 1).</param>
    /// <param name="model">Optional model for this request only: ms11, luna, or a model ID.</param>
    /// <param name="account">Optional GitHub login whose gh token is used for this request only.</param>
    /// <param name="escalate">Optional escalation for this request only: auto, luna, ms11, none, or a model ID.</param>
    /// <returns>The run outcome with per-step results and timings.</returns>
    [McpServerTool(Name = "word_run", Title = "Run Word Steps", Destructive = true)]
    [Description("Pass either steps or allowed. allowed lets the model order approved {label,action,args} operations, each at most once: "
        + "table.read, table.set-cell, table.set-style, content-control.set-text by id, bookmark.get-text and shape.read by name. "
        + "Only goal, labels and action names go to the model, not args or results. "
        + "steps executes 1-20 caller-written paragraph steps one at a time. Each step reads the current paragraphs "
        + "(at most 50), lets the configured decision model pick the paragraph and action "
        + "(paragraph.set-style, paragraph.set-alignment, paragraph.format), and applies it with that step's args, "
        + "so later steps see earlier changes. Steps use the word_choose steps shape, for example "
        + "{\"text\":\"Make the title a heading\",\"args\":{\"style\":\"Heading 1\"}}; every step needs args, steps without args are rejected. "
        + "Stops at the first abstained, stuck, stale or failed step. Outcome: completed, abstained, stuck, stale or failed. "
        + "model/account/escalate override the saved settings for this call only. "
        + "Enable decisions with `wordcli decision enable` or WORDMCP_DECISIONS=on. Cloud processing also requires allow_cloud=true.")]
    public static string Run(
        string goal,
        string session_id,
        JsonElement[]? steps = null,
        [DefaultValue(false)] bool allow_cloud = false,
        [DefaultValue(0.75)] double threshold = 0.75,
        string? model = null,
        string? account = null,
        string? escalate = null,
        JsonElement[]? allowed = null)
        => WordToolsBase.Execute("word_run", "run", () =>
        {
            if (steps is null && allowed is null)
            {
                throw new ArgumentException(
                    $"steps must contain 1-{LocalDecisions.LocalDecision.MaxRunSteps} strings or objects.");
            }

            if (allowed is not null && (steps is not null || allowed.Length is < 1 or > LocalDecisions.LocalDecision.MaxRunSteps))
                throw new ArgumentException("Use 1-20 allowed operations instead of steps.");
            if (steps is not null)
                ValidateSteps(steps, LocalDecisions.LocalDecision.MaxRunSteps, requireArgs: true);
            EnsureEnabled(allow_cloud, model, account, escalate);
            return ServiceBridge.Invoke("decision.run", session_id, new
            {
                goal,
                allowCloud = allow_cloud,
                threshold,
                steps,
                allowed,
                model,
                account,
                escalate
            });
        });

    /// <summary>
    /// Checks whether an expectation holds for the current paragraphs of the document.
    /// </summary>
    /// <param name="expectation">The state the document should be in.</param>
    /// <param name="session_id">The open Word session to inspect.</param>
    /// <param name="allow_cloud">Whether cloud processing is explicitly permitted for this request.</param>
    /// <param name="threshold">Minimum confidence required for a verified or not-verified verdict (0.5 to 1).</param>
    /// <param name="model">Optional model for this request only: ms11, luna, or a model ID.</param>
    /// <param name="account">Optional GitHub login whose gh token is used for this request only.</param>
    /// <param name="escalate">Optional escalation for this request only: auto, luna, ms11, none, or a model ID.</param>
    /// <returns>The verification outcome with timings.</returns>
    [McpServerTool(Name = "word_verify", Title = "Verify Word State", Destructive = false, ReadOnly = true)]
    [Description("Asks the configured decision model whether the expectation holds for the current paragraphs "
        + "(the same labels word_choose reads; at most 50 paragraphs). Outcome: verified, not-verified or uncertain. "
        + "Does not change the document. model/account/escalate override the saved settings for this call only. "
        + "Enable decisions with `wordcli decision enable` or WORDMCP_DECISIONS=on. Cloud processing also requires allow_cloud=true.")]
    public static string Verify(
        string expectation,
        string session_id,
        [DefaultValue(false)] bool allow_cloud = false,
        [DefaultValue(0.75)] double threshold = 0.75,
        string? model = null,
        string? account = null,
        string? escalate = null)
        => WordToolsBase.Execute("word_verify", "verify", () =>
        {
            if (string.IsNullOrWhiteSpace(expectation) || expectation.Length > 500)
            {
                throw new ArgumentException("expectation must contain 1-500 non-whitespace characters.");
            }

            EnsureEnabled(allow_cloud, model, account, escalate);
            return ServiceBridge.Invoke("decision.verify", session_id, new
            {
                expectation,
                allowCloud = allow_cloud,
                threshold,
                model,
                account,
                escalate
            });
        });

    private static void EnsureEnabled(bool allowCloud, string? model, string? account, string? escalate)
    {
        using (LocalDecisions.LocalDecision.Override(model, account, escalate))
        {
            LocalDecisions.LocalDecision.EnsureEnabled(allowCloud);
        }
    }

    private static void ValidateSteps(JsonElement[]? steps, int maxSteps, bool requireArgs)
    {
        if (steps is null)
        {
            return;
        }

        if (steps.Length < 1 || steps.Length > maxSteps)
        {
            throw new ArgumentException($"steps must contain 1-{maxSteps} strings or objects.");
        }

        for (var i = 0; i < steps.Length; i++)
        {
            var step = steps[i];
            var validText = step.ValueKind == JsonValueKind.String
                ? step.GetString()
                : step.ValueKind == JsonValueKind.Object
                    && step.TryGetProperty("text", out var text) && text.ValueKind == JsonValueKind.String
                        ? text.GetString()
                        : null;
            if (string.IsNullOrWhiteSpace(validText) || validText.Length > 200)
            {
                throw new ArgumentException($"steps[{i}] must be a string or an object with text of 1-200 non-whitespace characters.");
            }

            if (step.ValueKind == JsonValueKind.Object
                && step.TryGetProperty("args", out var stepArgs)
                && stepArgs.ValueKind != JsonValueKind.Object)
            {
                throw new ArgumentException($"steps[{i}].args must be an object.");
            }

            if (step.ValueKind == JsonValueKind.Object
                && step.TryGetProperty("args", out stepArgs)
                && stepArgs.ValueKind == JsonValueKind.Object)
            {
                var seen = new HashSet<string>(StringComparer.Ordinal);
                foreach (var property in stepArgs.EnumerateObject())
                {
                    var name = NormalizeArgumentName(property.Name);
                    if (!StepArgumentNames.Contains(name, StringComparer.Ordinal))
                    {
                        throw new ArgumentException($"Unknown argument '{property.Name}' in steps[{i}].args.");
                    }

                    if (!seen.Add(name))
                    {
                        throw new ArgumentException($"steps[{i}].args contains duplicate aliases for '{name}'.");
                    }
                }
            }

            if (step.ValueKind is not (JsonValueKind.String or JsonValueKind.Object))
            {
                throw new ArgumentException($"steps[{i}] must be a string or an object with text.");
            }

            if (requireArgs
                && !(step.ValueKind == JsonValueKind.Object
                    && step.TryGetProperty("args", out var required)
                    && required.ValueKind == JsonValueKind.Object
                    && required.EnumerateObject().Any()))
            {
                throw new ArgumentException(
                    $"steps[{i}].args is required to change the document: give the value to apply (style, alignment, "
                    + "or a paragraph format setting), e.g. {\"text\":\"Center the summary\",\"args\":{\"alignment\":\"center\"}}.");
            }
        }
    }

    private static string NormalizeArgumentName(string name)
        => name.Replace("-", string.Empty, StringComparison.Ordinal)
            .Replace("_", string.Empty, StringComparison.Ordinal)
            .ToLowerInvariant();
}
