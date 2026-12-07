using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Paragraph;

/// <summary>
/// Paragraph-level operations: listing, adding, deleting, styling and alignment.
/// </summary>
[ServiceCategory("paragraph", "Paragraph")]
[McpTool("paragraph",
    Title = "Paragraph Operations",
    Description = "Paragraph operations on an open document. "
        + "paragraph(list, session_id, skip=0, take=200) returns index, text, style, alignment and outline level. "
        + "paragraph(add, session_id, text='...', style='Heading 1') appends a paragraph. "
        + "paragraph(insert, session_id, index=3, text='...') inserts before paragraph 3. "
        + "paragraph(delete|set-style|set-alignment, session_id, index=3, ...) edits an existing paragraph. "
        + "Indexes are 1-based and shift after add, insert or delete — re-run list before further edits.")]
public interface IParagraphCommands
{
    /// <summary>
    /// Lists paragraphs of the document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="skip">Number of paragraphs to skip.</param>
    /// <param name="take">Maximum number of paragraphs to return.</param>
    /// <param name="includeEmpty">Whether empty paragraphs are included.</param>
    /// <returns>The requested paragraphs.</returns>
    [ServiceAction("list")]
    ParagraphListResult List(IWordBatch batch, int skip = 0, int take = 200, bool includeEmpty = true);

    /// <summary>
    /// Appends a paragraph at the end of the document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="text">The paragraph text.</param>
    /// <param name="style">Optional style name, for example <c>Heading 1</c>.</param>
    /// <param name="alignment">Optional alignment: left, center, right or justify.</param>
    /// <returns>The created paragraph.</returns>
    [ServiceAction("add")]
    ParagraphResult Add(IWordBatch batch, string text, string? style = null, string? alignment = null);

    /// <summary>
    /// Inserts a paragraph before an existing paragraph.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based index of the paragraph to insert before.</param>
    /// <param name="text">The paragraph text.</param>
    /// <param name="style">Optional style name.</param>
    /// <param name="alignment">Optional alignment: left, center, right or justify.</param>
    /// <returns>The created paragraph.</returns>
    [ServiceAction("insert")]
    ParagraphResult Insert(IWordBatch batch, int index, string text, string? style = null, string? alignment = null);

    /// <summary>
    /// Deletes a paragraph.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based index of the paragraph to delete.</param>
    /// <returns>The result of the delete operation.</returns>
    [ServiceAction("delete")]
    ParagraphResult Delete(IWordBatch batch, int index);

    /// <summary>
    /// Applies a style to a paragraph.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based paragraph index.</param>
    /// <param name="style">Style name, for example <c>Heading 2</c> or <c>Normal</c>.</param>
    /// <returns>The updated paragraph.</returns>
    [ServiceAction("set-style")]
    ParagraphResult SetStyle(IWordBatch batch, int index, string style);

    /// <summary>
    /// Sets the alignment of a paragraph.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based paragraph index.</param>
    /// <param name="alignment">Alignment: left, center, right or justify.</param>
    /// <returns>The updated paragraph.</returns>
    [ServiceAction("set-alignment")]
    ParagraphResult SetAlignment(IWordBatch batch, int index, string alignment);

    /// <summary>
    /// Configures paragraph spacing, indents, line spacing and pagination rules.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based paragraph index.</param>
    /// <param name="spaceBefore">Space before the paragraph in points.</param>
    /// <param name="spaceAfter">Space after the paragraph in points.</param>
    /// <param name="lineSpacing">Line spacing value in points (for <c>at-least</c>/<c>exactly</c>) or lines (for <c>multiple</c>).</param>
    /// <param name="lineSpacingRule">Line spacing rule: <c>single</c>, <c>1.5</c>, <c>double</c>, <c>at-least</c>, <c>exactly</c> or <c>multiple</c>.</param>
    /// <param name="leftIndent">Left indent in points.</param>
    /// <param name="rightIndent">Right indent in points.</param>
    /// <param name="firstLineIndent">First-line indent in points (negative for hanging indent).</param>
    /// <param name="keepWithNext">Keep this paragraph on the same page as the next paragraph.</param>
    /// <param name="keepTogether">Keep all lines of this paragraph together on one page.</param>
    /// <param name="pageBreakBefore">Start this paragraph on a new page.</param>
    /// <returns>The updated paragraph.</returns>
    [ServiceAction("format")]
    ParagraphResult Format(
        IWordBatch batch,
        int index,
        double? spaceBefore = null,
        double? spaceAfter = null,
        double? lineSpacing = null,
        string? lineSpacingRule = null,
        double? leftIndent = null,
        double? rightIndent = null,
        double? firstLineIndent = null,
        bool? keepWithNext = null,
        bool? keepTogether = null,
        bool? pageBreakBefore = null);

    /// <summary>
    /// Sets custom tab stops on a paragraph.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based paragraph index.</param>
    /// <param name="positions">Tab stop positions in points (72 pt = 1 inch).</param>
    /// <param name="alignment">Tab alignment: <c>left</c>, <c>center</c>, <c>right</c>, <c>decimal</c> or <c>bar</c>.</param>
    /// <param name="leader">Tab leader: <c>none</c>, <c>dots</c>, <c>dashes</c> or <c>lines</c>.</param>
    /// <param name="clearExisting">Whether to clear existing custom tab stops first.</param>
    /// <returns>The updated paragraph.</returns>
    [ServiceAction("set-tabs")]
    ParagraphResult SetTabs(
        IWordBatch batch,
        int index,
        IReadOnlyList<double> positions,
        string alignment = "left",
        string leader = "none",
        bool clearExisting = false);

    /// <summary>
    /// Inserts a page, column or line break after a paragraph (or at the end of the document).
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">Optional 1-based paragraph index to insert after; defaults to the end of the document.</param>
    /// <param name="breakType">Break type: <c>page</c> (default), <c>column</c> or <c>line</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-break")]
    OperationResult InsertBreak(IWordBatch batch, int? index = null, string breakType = "page");
}
