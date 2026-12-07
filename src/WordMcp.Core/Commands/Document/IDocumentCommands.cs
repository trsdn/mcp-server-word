using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Document;

/// <summary>
/// Document-level operations: statistics, built-in properties and export.
/// </summary>
[ServiceCategory("document", "Document")]
[McpTool("document",
    Title = "Document Operations",
    Description = "Document-level operations. "
        + "document(get-info, session_id) returns word/page/paragraph/table counts. "
        + "document(get-properties|set-properties, session_id, title=..., author=...) reads or writes metadata. "
        + "document(export-pdf, session_id, output_path='C:\\\\...\\\\report.pdf') writes a PDF without changing the document. "
        + "document(save-as, session_id, output_path='C:\\\\...\\\\copy.rtf') saves a copy; the format follows the extension "
        + "(.docx, .docm, .doc, .pdf, .rtf, .txt, .html) and the open document is saved as part of the operation.")]
public interface IDocumentCommands
{
    /// <summary>
    /// Reads statistics and state of the open document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>Document statistics.</returns>
    [ServiceAction("get-info")]
    DocumentInfoResult GetInfo(IWordBatch batch);

    /// <summary>
    /// Reads the built-in document properties.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The document properties.</returns>
    [ServiceAction("get-properties")]
    DocumentPropertiesResult GetProperties(IWordBatch batch);

    /// <summary>
    /// Updates built-in document properties. Only non-null values are written.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="title">New title, or <c>null</c> to keep the current value.</param>
    /// <param name="author">New author, or <c>null</c> to keep the current value.</param>
    /// <param name="subject">New subject, or <c>null</c> to keep the current value.</param>
    /// <param name="keywords">New keywords, or <c>null</c> to keep the current value.</param>
    /// <param name="comments">New comments, or <c>null</c> to keep the current value.</param>
    /// <param name="company">New company, or <c>null</c> to keep the current value.</param>
    /// <returns>The properties after the update.</returns>
    [ServiceAction("set-properties")]
    DocumentPropertiesResult SetProperties(
        IWordBatch batch,
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        string? comments = null,
        string? company = null);

    /// <summary>
    /// Exports the document to PDF.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="outputPath">Target path ending in <c>.pdf</c>.</param>
    /// <returns>Details of the produced file.</returns>
    [ServiceAction("export-pdf")]
    ExportResult ExportPdf(IWordBatch batch, string outputPath);

    /// <summary>
    /// Saves a copy of the document in the format implied by the target extension.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="outputPath">Target path; the extension selects the format.</param>
    /// <returns>Details of the produced file.</returns>
    /// <remarks>
    /// For non-PDF targets this also persists the open document to its original path, because
    /// Word's object model offers no format-changing "save a copy" operation.
    /// </remarks>
    [ServiceAction("save-as")]
    ExportResult SaveAs(IWordBatch batch, string outputPath);

    /// <summary>
    /// Reads the current window view type, zoom percentage and formatting marks state.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The current view settings.</returns>
    [ServiceAction("get-view")]
    DocumentViewResult GetView(IWordBatch batch);

    /// <summary>
    /// Changes the document view layout, zoom percentage or formatting marks visibility.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="viewType">Optional view layout: <c>print</c>, <c>web</c>, <c>outline</c>, <c>draft</c> or <c>read</c>.</param>
    /// <param name="zoomPercent">Optional zoom percentage between 10 and 500.</param>
    /// <param name="showFormattingMarks">Optional toggle for showing hidden formatting marks.</param>
    /// <returns>The view settings after the update.</returns>
    [ServiceAction("set-view")]
    DocumentViewResult SetView(
        IWordBatch batch,
        string? viewType = null,
        int? zoomPercent = null,
        bool? showFormattingMarks = null);

    /// <summary>Lists all user-defined custom document properties.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The custom properties.</returns>
    [ServiceAction("list-custom-properties")]
    CustomPropertiesResult ListCustomProperties(IWordBatch batch);

    /// <summary>Creates or updates a user-defined custom document property.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="name">Custom property name.</param>
    /// <param name="value">Property string value.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("set-custom-property")]
    OperationResult SetCustomProperty(IWordBatch batch, string name, string value);

    /// <summary>Deletes a user-defined custom document property.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="name">Custom property name to delete.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("delete-custom-property")]
    OperationResult DeleteCustomProperty(IWordBatch batch, string name);
}
