using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.MailMerge;

/// <summary>
/// Mail Merge (Seriendruck) operations: data source, merge fields and execution.
/// </summary>
[ServiceCategory("mailMerge", "MailMerge")]
[McpTool("mail-merge",
    Title = "Mail Merge Operations",
    Description = "Mail Merge (Seriendruck) operations on an open document. "
        + "mail-merge(get-info, session_id) reports the attached data source, record count and field names. "
        + "mail-merge(set-data-source, session_id, data_source_path='C:\\\\...\\\\contacts.csv') attaches a CSV/Excel/Word data source. "
        + "mail-merge(insert-field, session_id, field_name='FirstName') inserts a MERGEFIELD. "
        + "mail-merge(execute, session_id, output_path='C:\\\\...\\\\merged.docx') runs the merge and saves the merged result.")]
public interface IMailMergeCommands
{
    /// <summary>Reads the current Mail Merge state, data source and available field names.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The mail merge status.</returns>
    [ServiceAction("get-info")]
    MailMergeInfoResult GetInfo(IWordBatch batch);

    /// <summary>Attaches a data source (.csv, .xlsx, .docx, .txt) to the document's Mail Merge.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="dataSourcePath">Absolute path to the data source file.</param>
    /// <param name="query">Optional SQL statement for Excel/ODBC data sources, for example <c>SELECT * FROM `Sheet1$`</c>.</param>
    /// <returns>The updated mail merge info with discovered field names.</returns>
    [ServiceAction("set-data-source")]
    MailMergeInfoResult SetDataSource(IWordBatch batch, string dataSourcePath, string? query = null);

    /// <summary>Inserts a MERGEFIELD at the end of the document or a specific paragraph.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="fieldName">Field name from the data source.</param>
    /// <param name="paragraphIndex">Optional 1-based paragraph index to append to.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-field")]
    OperationResult InsertField(IWordBatch batch, string fieldName, int? paragraphIndex = null);

    /// <summary>Executes the Mail Merge and saves the resulting merged document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="outputPath">Absolute path for the merged output document (.docx, .pdf, etc.).</param>
    /// <param name="firstRecord">Optional 1-based first record to merge.</param>
    /// <param name="lastRecord">Optional 1-based last record to merge.</param>
    /// <returns>The produced output file metadata.</returns>
    [ServiceAction("execute")]
    ExportResult Execute(IWordBatch batch, string outputPath, int? firstRecord = null, int? lastRecord = null);
}
