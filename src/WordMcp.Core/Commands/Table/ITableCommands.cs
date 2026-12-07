using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Table;

/// <summary>
/// Table operations: listing, creating, reading and editing tables.
/// </summary>
[ServiceCategory("table", "Table")]
[McpTool("table",
    Title = "Table Operations",
    Description = "Table operations on an open document. "
        + "table(list, session_id) returns index, size and style of every table. "
        + "table(create, session_id, rows=3, columns=4, style='Table Grid') appends a table. "
        + "table(read, session_id, index=1) returns all cell values as rows. "
        + "table(set-cell, session_id, index=1, row=1, column=2, text='Total') writes one cell. "
        + "table(add-row, session_id, index=1, values=['a','b']) appends a filled row. "
        + "table(delete-row|set-style, session_id, index=1, ...) edits an existing table. "
        + "All indexes are 1-based.")]
public interface ITableCommands
{
    /// <summary>
    /// Lists all tables of the document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The tables of the document.</returns>
    [ServiceAction("list")]
    TableListResult List(IWordBatch batch);

    /// <summary>
    /// Appends a new table at the end of the document.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="rows">Number of rows.</param>
    /// <param name="columns">Number of columns.</param>
    /// <param name="style">Optional table style name, for example <c>Table Grid</c>.</param>
    /// <returns>The created table.</returns>
    [ServiceAction("create")]
    TableResult Create(IWordBatch batch, int rows, int columns, string? style = null);

    /// <summary>
    /// Reads the cell contents of a table.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <returns>The table contents.</returns>
    [ServiceAction("read")]
    TableReadResult Read(IWordBatch batch, int index);

    /// <summary>
    /// Writes the text of a single cell.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="row">1-based row number.</param>
    /// <param name="column">1-based column number.</param>
    /// <param name="text">The cell text.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("set-cell")]
    OperationResult SetCell(IWordBatch batch, int index, int row, int column, string text = "");

    /// <summary>
    /// Appends a row to a table, optionally filling it with values.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="values">Optional cell values, applied left to right.</param>
    /// <returns>The updated table.</returns>
    [ServiceAction("add-row")]
    TableResult AddRow(IWordBatch batch, int index, IReadOnlyList<string>? values = null);

    /// <summary>
    /// Deletes a row from a table.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="row">1-based row number.</param>
    /// <returns>The updated table.</returns>
    [ServiceAction("delete-row")]
    TableResult DeleteRow(IWordBatch batch, int index, int row);

    /// <summary>
    /// Applies a table style.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="style">Table style name, for example <c>Table Grid</c>.</param>
    /// <returns>The updated table.</returns>
    [ServiceAction("set-style")]
    TableResult SetStyle(IWordBatch batch, int index, string style);

    /// <summary>
    /// Merges a rectangular range of cells into a single cell.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="startRow">1-based start row.</param>
    /// <param name="startColumn">1-based start column.</param>
    /// <param name="endRow">1-based end row.</param>
    /// <param name="endColumn">1-based end column.</param>
    /// <returns>The updated table.</returns>
    [ServiceAction("merge-cells")]
    TableResult MergeCells(IWordBatch batch, int index, int startRow, int startColumn, int endRow, int endColumn);

    /// <summary>
    /// Splits a single cell into multiple rows and/or columns.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="row">1-based row number.</param>
    /// <param name="column">1-based column number.</param>
    /// <param name="rows">Number of rows to split into. Defaults to 1.</param>
    /// <param name="columns">Number of columns to split into. Defaults to 2.</param>
    /// <returns>The updated table.</returns>
    [ServiceAction("split-cell")]
    TableResult SplitCell(IWordBatch batch, int index, int row, int column, int rows = 1, int columns = 2);

    /// <summary>
    /// Sets the preferred width of a column in points.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="column">1-based column number.</param>
    /// <param name="width">Column width in points (72 pt = 1 inch).</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("set-column-width")]
    OperationResult SetColumnWidth(IWordBatch batch, int index, int column, double width);

    /// <summary>
    /// Applies shading, borders or vertical alignment to one cell or a rectangular cell range.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="row">1-based start row.</param>
    /// <param name="column">1-based start column.</param>
    /// <param name="endRow">Optional 1-based end row; defaults to <paramref name="row"/>.</param>
    /// <param name="endColumn">Optional 1-based end column; defaults to <paramref name="column"/>.</param>
    /// <param name="shadingColor">Optional background shading colour in hex, for example <c>#E8F1FA</c>.</param>
    /// <param name="borderStyle">Optional border style: <c>none</c>, <c>single</c>, <c>dot</c>, <c>dash</c> or <c>double</c>.</param>
    /// <param name="borderColor">Optional border colour in hex, for example <c>#0078D4</c>.</param>
    /// <param name="verticalAlignment">Optional vertical alignment: <c>top</c>, <c>center</c> or <c>bottom</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("format-cell")]
    OperationResult FormatCell(
        IWordBatch batch,
        int index,
        int row,
        int column,
        int? endRow = null,
        int? endColumn = null,
        string? shadingColor = null,
        string? borderStyle = null,
        string? borderColor = null,
        string? verticalAlignment = null);

    /// <summary>
    /// Marks or unmarks a row as a repeating table header row across page breaks.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="row">1-based row number. Defaults to 1.</param>
    /// <param name="repeat">Whether to repeat this row at the top of each page. Defaults to <c>true</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("set-header-row")]
    OperationResult SetHeaderRow(IWordBatch batch, int index, int row = 1, bool repeat = true);

    /// <summary>
    /// Sorts the rows of a table by a column.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="index">1-based table index.</param>
    /// <param name="column">1-based column number to sort by. Defaults to 1.</param>
    /// <param name="ascending">Whether to sort ascending (<c>true</c>) or descending (<c>false</c>).</param>
    /// <param name="excludeHeader">Whether to keep the first row fixed as a header. Defaults to <c>true</c>.</param>
    /// <param name="sortType">Sort comparison type: <c>text</c>, <c>number</c> or <c>date</c>.</param>
    /// <returns>The updated table.</returns>
    [ServiceAction("sort")]
    TableResult Sort(
        IWordBatch batch,
        int index,
        int column = 1,
        bool ascending = true,
        bool excludeHeader = true,
        string sortType = "text");

    /// <summary>
    /// Converts a contiguous range of paragraphs into a table.
    /// </summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="startParagraph">1-based first paragraph index.</param>
    /// <param name="endParagraph">1-based last paragraph index.</param>
    /// <param name="separator">Field separator: <c>tab</c>, <c>comma</c>, <c>paragraph</c> or a single character such as <c>;</c>.</param>
    /// <param name="style">Optional table style name, for example <c>Table Grid</c>.</param>
    /// <returns>The created table.</returns>
    [ServiceAction("convert-from-text")]
    TableResult ConvertFromText(
        IWordBatch batch,
        int startParagraph,
        int endParagraph,
        string separator = "tab",
        string? style = null);
}
