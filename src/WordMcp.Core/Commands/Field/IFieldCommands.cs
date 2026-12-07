using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Field;

/// <summary>
/// Field operations: table of contents, page numbers and field updates.
/// </summary>
/// <remarks>
/// Fields hold a code and a cached result. The result is only recalculated on update, so a freshly
/// inserted table of contents stays empty until <c>update-toc</c> or <c>update-all</c> runs — the
/// insert actions therefore update right away.
/// </remarks>
[ServiceCategory("field", "Field")]
[McpTool("field",
    Title = "Field Operations",
    Description = "Field operations on an open document. "
        + "field(insert-toc, session_id, lower_heading_level=3) inserts a table of contents at the top "
        + "and fills it immediately. It stays EMPTY unless paragraphs use heading styles, so apply "
        + "'Heading 1'/'Heading 2' via paragraph(add, style=...) first; the result reports entry_count. "
        + "field(insert-page-number, session_id, position='footer', alignment='center', include_total_pages=true) "
        + "adds page numbers to every section. "
        + "field(update-toc, session_id) refreshes the table of contents after content changed. "
        + "field(update-all, session_id) refreshes every field including headers and footers. "
        + "field(list, session_id) returns type, code and current result of each field.")]
public interface IFieldCommands
{
    /// <summary>
    /// Lists all fields of the main document text.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The fields of the document.</returns>
    [ServiceAction("list")]
    FieldListResult List(IWordBatch batch);

    /// <summary>
    /// Inserts a table of contents and updates it immediately.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="paragraphIndex">
    /// 1-based paragraph to insert before. When omitted the table of contents goes to the top.
    /// </param>
    /// <param name="upperHeadingLevel">Highest heading level to include. Defaults to 1.</param>
    /// <param name="lowerHeadingLevel">Lowest heading level to include. Defaults to 3.</param>
    /// <param name="includePageNumbers">Whether to show page numbers. Defaults to <c>true</c>.</param>
    /// <param name="useHyperlinks">Whether entries link to their heading. Defaults to <c>true</c>.</param>
    /// <returns>
    /// The result, including the number of entries. An entry count of zero means the document has
    /// no paragraphs with heading styles.
    /// </returns>
    [ServiceAction("insert-toc")]
    FieldResult InsertTableOfContents(
        IWordBatch batch,
        int? paragraphIndex = null,
        int upperHeadingLevel = 1,
        int lowerHeadingLevel = 3,
        bool includePageNumbers = true,
        bool useHyperlinks = true);

    /// <summary>
    /// Updates every table of contents in the document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The number of tables of contents updated.</returns>
    [ServiceAction("update-toc")]
    FieldResult UpdateTableOfContents(IWordBatch batch);

    /// <summary>
    /// Updates all fields in the main text, headers and footers.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The number of fields updated.</returns>
    [ServiceAction("update-all")]
    FieldResult UpdateAll(IWordBatch batch);

    /// <summary>
    /// Inserts a page number field into the header or footer of every section.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="position">Either <c>footer</c> (default) or <c>header</c>.</param>
    /// <param name="alignment">One of <c>left</c>, <c>center</c> (default) or <c>right</c>.</param>
    /// <param name="includeTotalPages">
    /// Whether to render "Page X of Y" instead of just the page number.
    /// </param>
    /// <returns>The number of page number fields inserted.</returns>
    [ServiceAction("insert-page-number")]
    FieldResult InsertPageNumber(
        IWordBatch batch,
        string position = "footer",
        string alignment = "center",
        bool includeTotalPages = false);

    /// <summary>
    /// Inserts a cross-reference to a heading, bookmark, footnote, endnote or numbered item.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="referenceType">Target type: <c>heading</c>, <c>bookmark</c>, <c>footnote</c>, <c>endnote</c> or <c>numbered-item</c>.</param>
    /// <param name="referenceItem">1-based item index (for heading/footnote/endnote/numbered-item) or bookmark name (for bookmark).</param>
    /// <param name="referenceKind">What to display: <c>text</c>, <c>page-number</c>, <c>number</c>, <c>caption</c> or <c>above-below</c>.</param>
    /// <param name="paragraphIndex">Optional 1-based paragraph to insert into; appends at the end when omitted.</param>
    /// <param name="insertAsHyperlink">Whether the cross-reference is clickable. Defaults to <c>true</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-cross-reference")]
    FieldResult InsertCrossReference(
        IWordBatch batch,
        string referenceType,
        string referenceItem,
        string referenceKind = "text",
        int? paragraphIndex = null,
        bool insertAsHyperlink = true);

    /// <summary>
    /// Inserts a table of figures (Abbildungsverzeichnis) based on captions.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="captionLabel">Caption label such as <c>Figure</c>, <c>Table</c>, <c>Abbildung</c> or <c>Tabelle</c>.</param>
    /// <param name="paragraphIndex">Optional 1-based paragraph to insert before; defaults to the top of the document.</param>
    /// <param name="includeLabelAndNumber">Whether to include the caption label and number.</param>
    /// <param name="includePageNumbers">Whether to show page numbers.</param>
    /// <param name="useHyperlinks">Whether entries link to their captions.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-table-of-figures")]
    FieldResult InsertTableOfFigures(
        IWordBatch batch,
        string captionLabel = "Figure",
        int? paragraphIndex = null,
        bool includeLabelAndNumber = true,
        bool includePageNumbers = true,
        bool useHyperlinks = true);

    /// <summary>
    /// Inserts a bibliography field (Literaturverzeichnis) at the given paragraph or end of the document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="paragraphIndex">Optional 1-based paragraph to insert before; appends at the end when omitted.</param>
    /// <param name="style">Optional bibliography style name, for example <c>APA</c> or <c>IEEE</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-bibliography")]
    FieldResult InsertBibliography(IWordBatch batch, int? paragraphIndex = null, string? style = null);

    /// <summary>
    /// Marks a word or phrase for inclusion in the document index (XE field).
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="text">Text in the document to mark.</param>
    /// <param name="entry">Index entry label.</param>
    /// <param name="subEntry">Optional sub-entry label.</param>
    /// <param name="markAll">Whether to mark every occurrence in the document.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("mark-index-entry")]
    FieldResult MarkIndexEntry(
        IWordBatch batch,
        string text,
        string entry,
        string? subEntry = null,
        bool markAll = false);

    /// <summary>
    /// Inserts a compiled index (Stichwortverzeichnis) from marked index entries.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="paragraphIndex">Optional 1-based paragraph to insert before; appends at the end when omitted.</param>
    /// <param name="columns">Number of index columns. Defaults to 2.</param>
    /// <param name="headingSeparator">Group separator: <c>none</c>, <c>blank-line</c> or <c>letter</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-index")]
    FieldResult InsertIndex(
        IWordBatch batch,
        int? paragraphIndex = null,
        int columns = 2,
        string headingSeparator = "letter");
}
