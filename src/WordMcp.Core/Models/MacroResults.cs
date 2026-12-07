namespace WordMcp.Core.Models;

/// <summary>
/// Metadata for a VBA module inside a macro-enabled document.
/// </summary>
public sealed class VbaModuleInfo
{
    /// <summary>Gets or sets the module name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Gets or sets the module type: standard, class, form or document.</summary>
    public string ModuleType { get; set; } = string.Empty;

    /// <summary>Gets or sets the number of code lines in the module.</summary>
    public int LineCount { get; set; }
}

/// <summary>
/// List of VBA modules in the document.
/// </summary>
public sealed class VbaModuleListResult : ResultBase
{
    /// <summary>Gets or sets the total number of VBA modules.</summary>
    public int TotalCount { get; set; }

    /// <summary>Gets or sets the modules.</summary>
    public IReadOnlyList<VbaModuleInfo> Modules { get; set; } = [];
}

/// <summary>
/// Source code of a single VBA module.
/// </summary>
public sealed class VbaModuleCodeResult : ResultBase
{
    /// <summary>Gets or sets the module name.</summary>
    public string Name { get; set; } = string.Empty;

    /// <summary>Gets or sets the module type.</summary>
    public string ModuleType { get; set; } = string.Empty;

    /// <summary>Gets or sets the VBA source code.</summary>
    public string Code { get; set; } = string.Empty;
}

/// <summary>
/// Metadata for a Word COM Add-in.
/// </summary>
public sealed class ComAddInInfo
{
    /// <summary>Gets or sets the COM Add-in ProgId.</summary>
    public string ProgId { get; set; } = string.Empty;

    /// <summary>Gets or sets the human-readable description.</summary>
    public string Description { get; set; } = string.Empty;

    /// <summary>Gets or sets whether the COM Add-in is currently connected/active.</summary>
    public bool Connected { get; set; }
}

/// <summary>
/// List of COM Add-ins registered in Word.
/// </summary>
public sealed class ComAddInListResult : ResultBase
{
    /// <summary>Gets or sets the total number of COM Add-ins.</summary>
    public int TotalCount { get; set; }

    /// <summary>Gets or sets the COM Add-ins.</summary>
    public IReadOnlyList<ComAddInInfo> AddIns { get; set; } = [];
}
