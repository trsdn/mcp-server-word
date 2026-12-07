using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Hyperlink;

/// <summary>
/// Hyperlink operations: listing, adding and removing hyperlinks.
/// </summary>
[ServiceCategory("hyperlink", "Hyperlink")]
[McpTool("hyperlink",
    Title = "Hyperlink Operations",
    Description = "Hyperlink operations on an open document. "
        + "hyperlink(list, session_id) returns index, text, address, sub-address and tooltip of every hyperlink. "
        + "hyperlink(add, session_id, address='https://example.com', text='Example') inserts a hyperlink at a paragraph or at the end. "
        + "hyperlink(delete, session_id, index=1) removes the hyperlink (optionally keeping its display text).")]
public interface IHyperlinkCommands
{
    /// <summary>Lists all hyperlinks in the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The hyperlinks in the document.</returns>
    [ServiceAction("list")]
    HyperlinkListResult List(IWordBatch batch);

    /// <summary>Inserts a hyperlink at the end of the document or a specific paragraph.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="address">Target URL or file path, for example <c>https://example.com</c>.</param>
    /// <param name="text">Optional display text; defaults to <paramref name="address"/>.</param>
    /// <param name="paragraphIndex">Optional 1-based paragraph index to append to.</param>
    /// <param name="subAddress">Optional internal bookmark or anchor name.</param>
    /// <param name="tooltip">Optional screen tip shown on hover.</param>
    /// <returns>The created hyperlink.</returns>
    [ServiceAction("add")]
    HyperlinkResult Add(
        IWordBatch batch,
        string address,
        string? text = null,
        int? paragraphIndex = null,
        string? subAddress = null,
        string? tooltip = null);

    /// <summary>Deletes a hyperlink by 1-based index.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based hyperlink index.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("delete")]
    HyperlinkResult Delete(IWordBatch batch, int index);
}
