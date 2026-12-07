using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Section;

/// <summary>
/// Section operations: listing sections, adding section breaks and changing the page setup.
/// </summary>
/// <remarks>
/// A section owns the page setup and the headers and footers. A document always has at least one
/// section, so <c>list</c> never returns an empty result. All measurements are in points
/// (72 pt = 1 inch), which is the unit Word uses internally.
/// </remarks>
[ServiceCategory("section", "Section")]
[McpTool("section",
    Title = "Section Operations",
    Description = "Section operations on an open document. A section owns the page setup and the "
        + "headers and footers, so changing margins or orientation for part of a document means "
        + "adding a section first. "
        + "section(list, session_id) returns index, start type, margins, page size and orientation. "
        + "section(add, session_id, start_type='next-page', paragraph_index=...) inserts a section "
        + "break after that paragraph, or at the end when omitted. "
        + "section(page-setup, session_id, section_index=2, orientation='landscape', top_margin=72) "
        + "changes one section; without section_index it changes the whole document. "
        + "ALL MEASUREMENTS ARE IN POINTS: 72 pt = 1 inch = 2.54 cm.")]
public interface ISectionCommands
{
    /// <summary>
    /// Lists all sections with their page setup.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The sections of the document.</returns>
    [ServiceAction("list")]
    SectionListResult List(IWordBatch batch);

    /// <summary>
    /// Inserts a section break, which creates a new section.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="startType">
    /// How the new section starts: <c>next-page</c>, <c>continuous</c>, <c>even-page</c> or
    /// <c>odd-page</c>. Defaults to <c>next-page</c>.
    /// </param>
    /// <param name="paragraphIndex">
    /// 1-based paragraph to insert the break after. When omitted the break goes to the end of the
    /// document.
    /// </param>
    /// <returns>The new section.</returns>
    [ServiceAction("add")]
    SectionResult Add(IWordBatch batch, string startType = "next-page", int? paragraphIndex = null);

    /// <summary>
    /// Changes margins, orientation and paper size.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="sectionIndex">
    /// 1-based section to change. When omitted the change applies to the whole document.
    /// </param>
    /// <param name="topMargin">Top margin in points.</param>
    /// <param name="bottomMargin">Bottom margin in points.</param>
    /// <param name="leftMargin">Left margin in points.</param>
    /// <param name="rightMargin">Right margin in points.</param>
    /// <param name="orientation">Either <c>portrait</c> or <c>landscape</c>.</param>
    /// <param name="paperSize">A name such as <c>a4</c>, <c>letter</c> or <c>legal</c>.</param>
    /// <returns>The page setup after the change.</returns>
    [ServiceAction("page-setup")]
    SectionResult PageSetup(
        IWordBatch batch,
        int? sectionIndex = null,
        double? topMargin = null,
        double? bottomMargin = null,
        double? leftMargin = null,
        double? rightMargin = null,
        string? orientation = null,
        string? paperSize = null);

    /// <summary>
    /// Configures multi-column layout, line numbering and automatic hyphenation.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="sectionIndex">Optional 1-based section index; applies to all sections when omitted.</param>
    /// <param name="columns">Optional number of text columns (1 or more).</param>
    /// <param name="columnSpacing">Optional spacing between columns in points.</param>
    /// <param name="columnLineBetween">Optional vertical line between columns.</param>
    /// <param name="lineNumbering">Optional toggle for line numbers in the margin.</param>
    /// <param name="lineNumberStart">Optional starting line number (default 1).</param>
    /// <param name="lineNumberStep">Optional increment between displayed line numbers (default 1).</param>
    /// <param name="lineNumberRestart">Optional restart rule: <c>continuous</c>, <c>section</c> or <c>page</c>.</param>
    /// <param name="autoHyphenation">Optional document-wide automatic hyphenation toggle.</param>
    /// <returns>The affected section info.</returns>
    [ServiceAction("set-layout")]
    SectionResult SetLayout(
        IWordBatch batch,
        int? sectionIndex = null,
        int? columns = null,
        double? columnSpacing = null,
        bool? columnLineBetween = null,
        bool? lineNumbering = null,
        int? lineNumberStart = null,
        int? lineNumberStep = null,
        string? lineNumberRestart = null,
        bool? autoHyphenation = null);
}
