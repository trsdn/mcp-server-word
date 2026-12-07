namespace WordMcp.Core.Models;

/// <summary>
/// Document protection status.
/// </summary>
public sealed class ProtectionResult : ResultBase
{
    /// <summary>Gets or sets the protection type: none, read-only, comments, forms or revisions.</summary>
    public string ProtectionType { get; set; } = string.Empty;

    /// <summary>Gets or sets whether the document is currently protected.</summary>
    public bool IsProtected { get; set; }
}

/// <summary>
/// Summary of document inspection findings and optional cleanup.
/// </summary>
public sealed class InspectResult : ResultBase
{
    /// <summary>Gets or sets the number of comments found before removal.</summary>
    public int CommentCount { get; set; }

    /// <summary>Gets or sets the number of tracked revisions found before removal.</summary>
    public int RevisionCount { get; set; }

    /// <summary>Gets or sets whether document properties (author/title/etc.) were present.</summary>
    public bool HasProperties { get; set; }

    /// <summary>Gets or sets the list of categories removed during this call.</summary>
    public IReadOnlyList<string> RemovedTypes { get; set; } = [];
}

/// <summary>
/// A spelling or grammar issue reported by Word's proofing engine.
/// </summary>
public sealed class ProofingErrorInfo
{
    /// <summary>Gets or sets the kind: spelling or grammar.</summary>
    public string Kind { get; set; } = string.Empty;

    /// <summary>Gets or sets the flagged word or phrase.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>Gets or sets the 0-based start character offset.</summary>
    public int Start { get; set; }

    /// <summary>Gets or sets the exclusive end character offset.</summary>
    public int End { get; set; }

    /// <summary>Gets or sets suggested corrections, when available.</summary>
    public IReadOnlyList<string> Suggestions { get; set; } = [];
}

/// <summary>
/// Result of a spelling and grammar check.
/// </summary>
public sealed class ProofingResult : ResultBase
{
    /// <summary>Gets or sets the total number of spelling errors.</summary>
    public int SpellingErrorCount { get; set; }

    /// <summary>Gets or sets the total number of grammatical errors.</summary>
    public int GrammarErrorCount { get; set; }

    /// <summary>Gets or sets the returned proofing errors.</summary>
    public IReadOnlyList<ProofingErrorInfo> Errors { get; set; } = [];
}
