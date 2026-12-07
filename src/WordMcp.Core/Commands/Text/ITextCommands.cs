using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Text;

/// <summary>
/// Text-level operations: reading, appending, searching, replacing and formatting.
/// </summary>
[ServiceCategory("text", "Text")]
[McpTool("text",
    Title = "Text Operations",
    Description = "Text operations on an open document. "
        + "text(get, session_id) returns the full text; add start/end to read a character range. "
        + "text(append, session_id, text='...') appends a paragraph at the end. "
        + "text(find, session_id, text='term') returns match positions and context. "
        + "text(replace, session_id, text='old', replace_text='new') replaces occurrences. "
        + "text(format, session_id, start=0, end=20, bold=true, color='#0078D4') formats a character range. "
        + "Positions are Word character offsets as reported by get and find.")]
public interface ITextCommands
{
    /// <summary>
    /// Reads the text of the document or of a character range.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="start">Optional 0-based start character position.</param>
    /// <param name="end">Optional exclusive end character position.</param>
    /// <param name="maxLength">Maximum number of characters to return.</param>
    /// <returns>The requested text.</returns>
    [ServiceAction("get")]
    TextResult Get(IWordBatch batch, int? start = null, int? end = null, int maxLength = 100_000);

    /// <summary>
    /// Appends text at the end of the document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="text">The text to append.</param>
    /// <param name="newParagraph">Whether to start a new paragraph before appending.</param>
    /// <returns>The appended text and its position.</returns>
    [ServiceAction("append")]
    TextResult Append(IWordBatch batch, string text, bool newParagraph = true);

    /// <summary>
    /// Finds occurrences of a search term, optionally using Word wildcards or formatting filters.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="searchText">The term or wildcard pattern to search for (may be empty when filtering by format).</param>
    /// <param name="matchCase">Whether the search is case sensitive.</param>
    /// <param name="matchWholeWord">Whether only whole words match.</param>
    /// <param name="maxResults">Maximum number of matches to return.</param>
    /// <param name="matchWildcards">Whether to interpret <paramref name="searchText"/> as a Word wildcard pattern.</param>
    /// <param name="findStyle">Optional style name that matches must have.</param>
    /// <param name="findBold">Optional bold formatting filter.</param>
    /// <param name="findItalic">Optional italic formatting filter.</param>
    /// <param name="findFontName">Optional font family filter.</param>
    /// <param name="findColor">Optional hex colour filter, for example <c>#FF0000</c>.</param>
    /// <returns>The matches found.</returns>
    [ServiceAction("find")]
    FindResult Find(
        IWordBatch batch,
        string searchText,
        bool matchCase = false,
        bool matchWholeWord = false,
        int maxResults = 100,
        bool matchWildcards = false,
        string? findStyle = null,
        bool? findBold = null,
        bool? findItalic = null,
        string? findFontName = null,
        string? findColor = null);

    /// <summary>
    /// Replaces occurrences of a search term, optionally using Word wildcards and formatting on search and replacement.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="searchText">The term or wildcard pattern to search for.</param>
    /// <param name="replaceText">The replacement text.</param>
    /// <param name="matchCase">Whether the search is case sensitive.</param>
    /// <param name="matchWholeWord">Whether only whole words match.</param>
    /// <param name="replaceAll">Whether to replace all occurrences or only the first.</param>
    /// <param name="matchWildcards">Whether to interpret <paramref name="searchText"/> as a Word wildcard pattern.</param>
    /// <param name="findStyle">Optional style filter for matched text.</param>
    /// <param name="findBold">Optional bold filter for matched text.</param>
    /// <param name="findItalic">Optional italic filter for matched text.</param>
    /// <param name="findFontName">Optional font filter for matched text.</param>
    /// <param name="findColor">Optional hex colour filter for matched text.</param>
    /// <param name="replaceStyle">Optional style to apply to the replacement.</param>
    /// <param name="replaceBold">Optional bold setting for the replacement.</param>
    /// <param name="replaceItalic">Optional italic setting for the replacement.</param>
    /// <param name="replaceFontName">Optional font family for the replacement.</param>
    /// <param name="replaceColor">Optional hex colour for the replacement.</param>
    /// <returns>The number of replacements performed.</returns>
    [ServiceAction("replace")]
    ReplaceResult Replace(
        IWordBatch batch,
        string searchText,
        string replaceText,
        bool matchCase = false,
        bool matchWholeWord = false,
        bool replaceAll = true,
        bool matchWildcards = false,
        string? findStyle = null,
        bool? findBold = null,
        bool? findItalic = null,
        string? findFontName = null,
        string? findColor = null,
        string? replaceStyle = null,
        bool? replaceBold = null,
        bool? replaceItalic = null,
        string? replaceFontName = null,
        string? replaceColor = null);

    /// <summary>
    /// Applies character formatting to a character range.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="start">0-based start character position.</param>
    /// <param name="end">Exclusive end character position.</param>
    /// <param name="bold">Whether to set or clear bold.</param>
    /// <param name="italic">Whether to set or clear italic.</param>
    /// <param name="underline">Whether to set or clear underline.</param>
    /// <param name="fontName">Font family name to apply.</param>
    /// <param name="fontSize">Font size in points to apply.</param>
    /// <param name="color">Font colour in hex notation, for example <c>#0078D4</c>.</param>
    /// <returns>The result of the formatting operation.</returns>
    [ServiceAction("format")]
    OperationResult Format(
        IWordBatch batch,
        int start,
        int end,
        bool? bold = null,
        bool? italic = null,
        bool? underline = null,
        string? fontName = null,
        double? fontSize = null,
        string? color = null);
}
