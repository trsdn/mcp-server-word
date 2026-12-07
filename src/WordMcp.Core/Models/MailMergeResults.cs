namespace WordMcp.Core.Models;

/// <summary>
/// Mail Merge configuration and data source status.
/// </summary>
public sealed class MailMergeInfoResult : ResultBase
{
    /// <summary>Gets or sets the Word mail merge state code.</summary>
    public int State { get; set; }

    /// <summary>Gets or sets the path of the attached data source, if any.</summary>
    public string DataSourceName { get; set; } = string.Empty;

    /// <summary>Gets or sets the number of records in the data source, when known.</summary>
    public int RecordCount { get; set; }

    /// <summary>Gets or sets the field names exposed by the data source.</summary>
    public IReadOnlyList<string> FieldNames { get; set; } = [];
}
