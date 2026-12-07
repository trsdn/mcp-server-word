namespace WordMcp.Core.Models;

/// <summary>
/// Metadata for a floating shape, text box, SmartArt or chart in the document.
/// </summary>
public sealed class ShapeInfo
{
    /// <summary>Gets or sets the 1-based shape index.</summary>
    public int Index { get; set; }

    /// <summary>Gets or sets the shape name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Gets or sets the Office shape type code.</summary>
    public int Type { get; set; }

    /// <summary>Gets or sets the left position in points.</summary>
    public double Left { get; set; }

    /// <summary>Gets or sets the top position in points.</summary>
    public double Top { get; set; }

    /// <summary>Gets or sets the width in points.</summary>
    public double Width { get; set; }

    /// <summary>Gets or sets the height in points.</summary>
    public double Height { get; set; }

    /// <summary>Gets or sets the text contained in the shape, if any.</summary>
    public string Text { get; set; } = string.Empty;

    /// <summary>Gets or sets whether the shape holds a chart.</summary>
    public bool HasChart { get; set; }

    /// <summary>Gets or sets whether the shape holds a SmartArt diagram.</summary>
    public bool HasSmartArt { get; set; }
}

/// <summary>
/// All floating shapes in the document.
/// </summary>
public sealed class ShapeListResult : ResultBase
{
    /// <summary>Gets or sets the total number of shapes.</summary>
    public int TotalCount { get; set; }

    /// <summary>Gets or sets the shapes.</summary>
    public IReadOnlyList<ShapeInfo> Shapes { get; set; } = [];
}

/// <summary>
/// Result of an operation that creates or modifies a shape, text box, SmartArt or chart.
/// </summary>
public sealed class ShapeResult : ResultBase
{
    /// <summary>Gets or sets the affected shape, when applicable.</summary>
    public ShapeInfo? Shape { get; set; }

    /// <summary>Gets or sets the total number of shapes after the operation.</summary>
    public int TotalCount { get; set; }
}
