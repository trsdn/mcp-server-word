namespace WordMcp.Core.Models;

/// <summary>
/// Information about the document's attached template (.dotx/.dotm).
/// </summary>
public sealed class TemplateInfoResult : ResultBase
{
    /// <summary>Gets or sets the template file name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Gets or sets the full template path.</summary>
    public string FullPath { get; set; } = string.Empty;

    /// <summary>Gets or sets whether styles are updated automatically on open.</summary>
    public bool UpdateStylesOnOpen { get; set; }
}

/// <summary>
/// Metadata for a Word Building Block entry.
/// </summary>
public sealed class BuildingBlockInfo
{
    /// <summary>Gets or sets the building block name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Gets or sets the gallery name.</summary>
    public string Gallery { get; set; } = string.Empty;

    /// <summary>Gets or sets the category name.</summary>
    public string Category { get; set; } = string.Empty;

    /// <summary>Gets or sets the description, if any.</summary>
    public string Description { get; set; } = string.Empty;
}

/// <summary>
/// List of available Building Block entries.
/// </summary>
public sealed class BuildingBlockListResult : ResultBase
{
    /// <summary>Gets or sets the total number of matching building blocks.</summary>
    public int TotalCount { get; set; }

    /// <summary>Gets or sets the building blocks.</summary>
    public IReadOnlyList<BuildingBlockInfo> BuildingBlocks { get; set; } = [];
}
