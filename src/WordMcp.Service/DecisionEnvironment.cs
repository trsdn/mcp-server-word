using System.Globalization;
using System.Text;

namespace WordMcp.Service;

/// <summary>
/// Describes the environment that decides how a decision command behaves: the
/// <c>WORDMCP_DECISION*</c> variables and the resolved configuration path.
/// </summary>
/// <remarks>
/// The native launcher forwards <c>choose</c>, <c>run</c>, <c>verify</c> and <c>decision status</c>
/// to the daemon only when the daemon reports the same fingerprint, so the daemon-side checks
/// read the same settings the managed CLI would read in the caller's process. The file is linked
/// into the NativeAOT launcher and must stay reflection free.
/// </remarks>
internal static class DecisionEnvironment
{
    private const string Prefix = "WORDMCP_";

    private static readonly string[] Variables =
    [
        "DECISIONS",
        "DECISION_ENDPOINT",
        "DECISION_FORMAT",
        "DECISION_MODEL",
        "DECISION_AUTH",
        "DECISION_ACCOUNT",
        "DECISION_ESCALATE",
        "DECISION_CONFIG"
    ];

    /// <summary>
    /// Gets the decision configuration path, resolved like <c>LocalDecision.ConfigPath</c>.
    /// </summary>
    internal static string ConfigPath =>
        Environment.GetEnvironmentVariable(Prefix + "DECISION_CONFIG") is { Length: > 0 } path
            ? Path.GetFullPath(path)
            : Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                Prefix.TrimEnd('_').ToLowerInvariant(),
                "decision.json");

    /// <summary>
    /// Returns a string that differs whenever a decision setting read from the environment differs.
    /// </summary>
    /// <returns>The length-prefixed raw variable values followed by the resolved configuration path.</returns>
    internal static string Fingerprint()
    {
        var builder = new StringBuilder();
        foreach (var name in Variables)
        {
            var value = Environment.GetEnvironmentVariable(Prefix + name);
            builder.Append(name)
                .Append('=')
                .Append((value?.Length ?? -1).ToString(CultureInfo.InvariantCulture))
                .Append(':')
                .Append(value)
                .Append('\n');
        }

        return builder.Append("config=").Append(ConfigPath).ToString();
    }
}
