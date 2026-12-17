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
    /// <returns>A selected, partial or abstained decision with target and action identifiers.</returns>
    [McpServerTool(Name = "word_choose", Title = "Choose Word Target", Destructive = true)]
    [Description("Uses the configured local decision model to suggest a paragraph target and action for the goal. "
        + "An optional steps array resolves a whole plan in one decision call. Plan targets reflect the document "
        + "before any edits run. Executable paragraph formatting actions do not shift indexes. "
        + "By default returns only a suggestion. Set execute=true with steps to apply selected formatting actions; "
        + "execution is refused without changes if any step is unresolved or validation fails, and stops on runtime failure. "
        + "Supports full documents with at most 50 paragraphs "
        + "and labels up to 256 characters; larger documents are rejected, not partially assessed. Thresholds are 0.5 to 1. "
        + "Enable decisions with `wordcli decision enable` or WORDMCP_DECISIONS=on. Cloud processing also requires allow_cloud=true.")]
    public static string Choose(
        string goal,
        string session_id,
        [DefaultValue(false)] bool allow_cloud = false,
        [DefaultValue(0.75)] double threshold = 0.75,
        JsonElement[]? steps = null,
        [DefaultValue(false)] bool execute = false)
        => WordToolsBase.Execute("word_choose", "choose", () =>
        {
            ValidateSteps(steps);
            if (execute && steps is null)
            {
                throw new ArgumentException("execute requires a steps array.");
            }

            LocalDecisions.LocalDecision.EnsureEnabled(allow_cloud);
            object args = steps is null
                ? new
                {
                    goal,
                    allowCloud = allow_cloud,
                    threshold
                }
                : new
                {
                    goal,
                    allowCloud = allow_cloud,
                    threshold,
                    steps,
                    execute
                };
            return ServiceBridge.Invoke("decision.choose", session_id, args);
        });

    private static void ValidateSteps(JsonElement[]? steps)
    {
        if (steps is null)
        {
            return;
        }

        if (steps.Length is < 1 or > LocalDecisions.LocalDecision.MaxPlanSteps)
        {
            throw new ArgumentException(
                $"steps must contain 1-{LocalDecisions.LocalDecision.MaxPlanSteps} strings or objects.");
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
        }

    }

    private static string NormalizeArgumentName(string name)
        => name.Replace("-", string.Empty, StringComparison.Ordinal)
            .Replace("_", string.Empty, StringComparison.Ordinal)
            .ToLowerInvariant();
}
