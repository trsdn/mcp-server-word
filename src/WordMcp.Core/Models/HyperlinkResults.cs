namespace WordMcp.Core.Models;

/// <summary>
/// Metadata for a hyperlink in the document.
/// </summary>
public sealed class HyperlinkInfo
{
    /// <summary>Gets or sets the 1-based hyperlink index.</summary>
    public int Index { get; set; }

    /// <summary>Gets or sets the visible display text.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>Gets or sets the target URL or file address.</summary>
    public string Address { get; set; } = string.Empty;

    /// <summary>Gets or sets the optional internal bookmark/sub-address.</summary>
    public string SubAddress { get; set; } = string.Empty;

    /// <summary>Gets or sets the optional hover tooltip text.</summary>
    public string Tooltip { get; set; } = string.Empty;
}

/// <summary>
/// All hyperlinks in the document.
/// </summary>
public sealed class HyperlinkListResult : ResultBase
{
    /// <summary>Gets or sets the total number of hyperlinks.</summary>
    public int TotalCount { get; set; }

    /// <summary>Gets or sets the hyperlinks.</summary>
    public IReadOnlyList<HyperlinkInfo> Hyperlinks { get; set; } = [];
}

/// <summary>
/// Result of an operation that creates or removes a hyperlink.
/// </summary>
public sealed class HyperlinkResult : ResultBase
{
    /// <summary>Gets or sets the affected hyperlink, when applicable.</summary>
    public HyperlinkInfo? Hyperlink { get; set; }

    /// <summary>Gets or sets the total number of hyperlinks after the operation.</summary>
    public int TotalCount { get; set; }
}
