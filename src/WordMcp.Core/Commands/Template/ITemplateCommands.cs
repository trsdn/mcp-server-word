using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Template;

/// <summary>
/// Document templates (.dotx/.dotm) and Building Blocks.
/// </summary>
[ServiceCategory("template", "Template")]
[McpTool("template",
    Title = "Template and Building Block Operations",
    Description = "Document template and Building Block operations. "
        + "template(get, session_id) returns the currently attached template. "
        + "template(apply, session_id, template_path='C:\\\\...\\\\corp.dotx', update_styles=true) attaches a new template and optionally copies its styles. "
        + "template(list-building-blocks, session_id, gallery='cover-page') lists available Building Blocks. "
        + "template(insert-building-block, session_id, name='...', gallery='quick-parts') inserts a Building Block.")]
public interface ITemplateCommands
{
    /// <summary>Reads the currently attached document template.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The attached template metadata.</returns>
    [ServiceAction("get")]
    TemplateInfoResult Get(IWordBatch batch);

    /// <summary>Attaches a .dotx/.dotm template to the document and optionally updates styles.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="templatePath">Absolute path to a .dotx or .dotm template file.</param>
    /// <param name="updateStyles">Whether to copy and update styles from the template immediately. Defaults to <c>true</c>.</param>
    /// <returns>The updated template metadata.</returns>
    [ServiceAction("apply")]
    TemplateInfoResult Apply(IWordBatch batch, string templatePath, bool updateStyles = true);

    /// <summary>Lists available Building Blocks from loaded templates.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="gallery">Optional gallery filter: <c>quick-parts</c>, <c>cover-page</c>, <c>headers</c>, <c>footers</c>, <c>auto-text</c>, <c>watermarks</c>, <c>text-box</c> or <c>tables</c>.</param>
    /// <param name="category">Optional category name substring filter.</param>
    /// <param name="maxResults">Maximum number of entries to return. Defaults to 100.</param>
    /// <returns>The matching building blocks.</returns>
    [ServiceAction("list-building-blocks")]
    BuildingBlockListResult ListBuildingBlocks(
        IWordBatch batch,
        string? gallery = null,
        string? category = null,
        int maxResults = 100);

    /// <summary>Inserts a Building Block entry into the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="name">Building Block name (exact or substring match).</param>
    /// <param name="gallery">Optional gallery filter.</param>
    /// <param name="category">Optional category filter.</param>
    /// <param name="paragraphIndex">Optional 1-based paragraph index to insert at; appends at the end when omitted.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-building-block")]
    OperationResult InsertBuildingBlock(
        IWordBatch batch,
        string name,
        string? gallery = null,
        string? category = null,
        int? paragraphIndex = null);
}
