using WordMcp.ComInterop.Session;
using WordMcp.Core.Attributes;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Shape;

/// <summary>
/// Floating shapes, text boxes, watermarks, cover pages, SmartArt and charts.
/// </summary>
[ServiceCategory("shape", "Shape")]
[McpTool("shape",
    Title = "Shape, Watermark, SmartArt and Chart Operations",
    Description = "Document structure and visual objects: floating shapes, text boxes, watermarks, "
        + "cover pages, SmartArt diagrams and embedded charts. "
        + "shape(list, session_id) lists all shapes. "
        + "shape(set-watermark|remove-watermark, session_id, text='CONFIDENTIAL') manages text watermarks across sections. "
        + "shape(add-textbox|add-shape|delete, session_id, ...) inserts or removes floating text boxes and AutoShapes. "
        + "shape(add-smartart, session_id, layout='basic-process', items=['Step 1','Step 2']) inserts SmartArt. "
        + "shape(add-chart, session_id, chart_type='column', categories=['Q1','Q2'], series_names=['Sales'], values_json='[[10,20]]') inserts a chart. "
        + "shape(insert-cover-page, session_id, name='Facet') inserts a built-in cover page. "
        + "All coordinates and sizes are in points (72 pt = 1 inch).")]
public interface IShapeCommands
{
    /// <summary>Lists all floating shapes, text boxes, SmartArt and charts in the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The shapes in the document.</returns>
    [ServiceAction("list")]
    ShapeListResult List(IWordBatch batch);

    /// <summary>Adds a diagonal or horizontal text watermark to every section header.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="text">Watermark text, for example <c>CONFIDENTIAL</c> or <c>ENTWURF</c>.</param>
    /// <param name="fontName">Font family name. Defaults to <c>Calibri</c>.</param>
    /// <param name="fontSize">Font size in points. Defaults to 48.</param>
    /// <param name="color">Watermark colour in hex. Defaults to <c>#C0C0C0</c>.</param>
    /// <param name="diagonal">Whether to rotate the watermark diagonally (-45 deg). Defaults to <c>true</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("set-watermark")]
    OperationResult SetWatermark(
        IWordBatch batch,
        string text,
        string fontName = "Calibri",
        double fontSize = 48,
        string color = "#C0C0C0",
        bool diagonal = true);

    /// <summary>Removes watermarks from all section headers.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("remove-watermark")]
    OperationResult RemoveWatermark(IWordBatch batch);

    /// <summary>Inserts a floating text box at the specified coordinates.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="text">Text inside the text box.</param>
    /// <param name="left">Left offset in points.</param>
    /// <param name="top">Top offset in points.</param>
    /// <param name="width">Width in points.</param>
    /// <param name="height">Height in points.</param>
    /// <param name="fillColor">Optional background fill colour in hex.</param>
    /// <param name="borderColor">Optional border line colour in hex.</param>
    /// <returns>The created text box shape.</returns>
    [ServiceAction("add-textbox")]
    ShapeResult AddTextBox(
        IWordBatch batch,
        string text,
        double left,
        double top,
        double width,
        double height,
        string? fillColor = null,
        string? borderColor = null);

    /// <summary>Inserts an AutoShape (rectangle, oval, arrow, callout, etc.).</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="shapeType">Shape type: <c>rectangle</c>, <c>rounded-rectangle</c>, <c>oval</c>, <c>diamond</c>, <c>arrow-right</c>, <c>arrow-left</c>, <c>arrow-up</c>, <c>arrow-down</c> or <c>callout</c>.</param>
    /// <param name="left">Left offset in points.</param>
    /// <param name="top">Top offset in points.</param>
    /// <param name="width">Width in points.</param>
    /// <param name="height">Height in points.</param>
    /// <param name="text">Optional text inside the shape.</param>
    /// <param name="fillColor">Optional fill colour in hex.</param>
    /// <param name="borderColor">Optional border colour in hex.</param>
    /// <returns>The created shape.</returns>
    [ServiceAction("add-shape")]
    ShapeResult AddShape(
        IWordBatch batch,
        string shapeType,
        double left,
        double top,
        double width,
        double height,
        string? text = null,
        string? fillColor = null,
        string? borderColor = null);

    /// <summary>Deletes a shape by 1-based index or exact name.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="nameOrIndex">1-based shape index or exact shape name.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("delete")]
    ShapeResult Delete(IWordBatch batch, string nameOrIndex);

    /// <summary>Inserts a SmartArt diagram populated with top-level node texts.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="layout">SmartArt layout name or keyword, for example <c>Basic Process</c>, <c>Basic Block List</c>, <c>Hierarchy</c> or <c>Basic Cycle</c>.</param>
    /// <param name="items">Texts for the SmartArt nodes.</param>
    /// <param name="left">Left offset in points. Defaults to 72.</param>
    /// <param name="top">Top offset in points. Defaults to 72.</param>
    /// <param name="width">Width in points. Defaults to 420.</param>
    /// <param name="height">Height in points. Defaults to 240.</param>
    /// <returns>The created SmartArt shape.</returns>
    [ServiceAction("add-smartart")]
    ShapeResult AddSmartArt(
        IWordBatch batch,
        string layout,
        IReadOnlyList<string> items,
        double left = 72,
        double top = 72,
        double width = 420,
        double height = 240);

    /// <summary>Inserts an embedded chart populated with categories and numeric series.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="chartType">Chart type: <c>column</c>, <c>bar</c>, <c>line</c>, <c>pie</c>, <c>area</c> or <c>scatter</c>.</param>
    /// <param name="categories">Category labels (X-axis / slices).</param>
    /// <param name="seriesNames">Series names.</param>
    /// <param name="valuesJson">JSON 2D numeric array (one inner array per series, matching <paramref name="categories"/> length), for example <c>[[10,20,30]]</c>.</param>
    /// <param name="title">Optional chart title.</param>
    /// <param name="left">Left offset in points. Defaults to 72.</param>
    /// <param name="top">Top offset in points. Defaults to 72.</param>
    /// <param name="width">Width in points. Defaults to 420.</param>
    /// <param name="height">Height in points. Defaults to 260.</param>
    /// <returns>The created chart shape.</returns>
    [ServiceAction("add-chart")]
    ShapeResult AddChart(
        IWordBatch batch,
        string chartType,
        IReadOnlyList<string> categories,
        IReadOnlyList<string> seriesNames,
        string valuesJson,
        string? title = null,
        double left = 72,
        double top = 72,
        double width = 420,
        double height = 260);

    /// <summary>Inserts a cover page from Word's built-in Cover Pages gallery at the start of the document.</summary>
    /// <param name="batch">The Word batch to operate on.</param>
    /// <param name="name">Cover page name (exact or substring match), for example <c>Facet</c>, <c>Integral</c> or <c>Austin</c>.</param>
    /// <returns>The result of the operation.</returns>
    [ServiceAction("insert-cover-page")]
    OperationResult InsertCoverPage(IWordBatch batch, string name = "Facet");
}
