using System.Globalization;
using System.Text.Json;
using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Shape;

/// <summary>
/// Word COM implementation of <see cref="IShapeCommands"/>.
/// </summary>
public sealed class ShapeCommands : IShapeCommands
{
    private const string WatermarkPrefix = "WordMcpWatermark_";

    /// <inheritdoc />
    public ShapeListResult List(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic shapes = ctx.Document.Shapes;
            int total = (int)shapes.Count;
            var list = new List<ShapeInfo>(total);

            for (int i = 1; i <= total; i++)
            {
                ct.ThrowIfCancellationRequested();
                list.Add(Describe(shapes[i], i));
            }

            return new ShapeListResult
            {
                TotalCount = total,
                Shapes = list
            };
        });
    }

    /// <inheritdoc />
    public OperationResult SetWatermark(
        IWordBatch batch,
        string text,
        string fontName = "Calibri",
        double fontSize = 48,
        string color = "#C0C0C0",
        bool diagonal = true)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(text);
        ArgumentException.ThrowIfNullOrWhiteSpace(fontName);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(fontSize);

        int wdColor = WordConversions.ToWdColor(color);

        batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int sectionIndex = 0;

            foreach (dynamic section in doc.Sections)
            {
                ct.ThrowIfCancellationRequested();
                sectionIndex++;
                dynamic header = section.Headers[ComInteropConstants.WdHeaderFooterPrimary];
                RemoveWatermarkShapes(header.Shapes);

                // msoPresetTextEffect1 = 0
                dynamic watermark = header.Shapes.AddTextEffect(
                    0,
                    text,
                    fontName,
                    (float)fontSize,
                    ComInteropConstants.MsoFalse,
                    ComInteropConstants.MsoFalse,
                    0f,
                    0f);

                watermark.Name = $"{WatermarkPrefix}{sectionIndex}";
                watermark.Fill.Visible = ComInteropConstants.MsoTrue;
                watermark.Fill.Solid();
                watermark.Fill.ForeColor.RGB = wdColor;
                watermark.Fill.Transparency = 0.5f;
                watermark.Line.Visible = ComInteropConstants.MsoFalse;
                watermark.Rotation = diagonal ? 315f : 0f;

                // wdShapeCenter = -999995
                watermark.RelativeHorizontalPosition = 0;
                watermark.RelativeVerticalPosition = 0;
                watermark.Left = -999995f;
                watermark.Top = -999995f;
                watermark.WrapFormat.AllowOverlap = ComInteropConstants.MsoTrue;
                watermark.WrapFormat.Type = 3; // wdWrapNone
            }
        });

        return OperationResult.Ok($"Watermark '{text}' applied to all sections.");
    }

    /// <inheritdoc />
    public OperationResult RemoveWatermark(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        int removed = batch.Execute((ctx, ct) =>
        {
            int count = 0;
            foreach (dynamic section in ctx.Document.Sections)
            {
                ct.ThrowIfCancellationRequested();
                foreach (int headerIndex in new[]
                {
                    ComInteropConstants.WdHeaderFooterPrimary,
                    ComInteropConstants.WdHeaderFooterFirstPage,
                    ComInteropConstants.WdHeaderFooterEvenPages
                })
                {
                    count += RemoveWatermarkShapes(section.Headers[headerIndex].Shapes);
                }
            }

            return count;
        });

        return OperationResult.Ok($"Removed {removed} watermark shape(s).");
    }

    /// <inheritdoc />
    public ShapeResult AddTextBox(
        IWordBatch batch,
        string text,
        double left,
        double top,
        double width,
        double height,
        string? fillColor = null,
        string? borderColor = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentNullException.ThrowIfNull(text);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);

        int? wdFill = fillColor is null ? null : WordConversions.ToWdColor(fillColor);
        int? wdBorder = borderColor is null ? null : WordConversions.ToWdColor(borderColor);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic shape = doc.Shapes.AddTextbox(
                ComInteropConstants.MsoTextOrientationHorizontal,
                (float)left,
                (float)top,
                (float)width,
                (float)height);

            shape.TextFrame.TextRange.Text = text;
            ApplyColors(shape, wdFill, wdBorder);

            int total = (int)doc.Shapes.Count;
            return new ShapeResult
            {
                Shape = Describe(shape, total),
                TotalCount = total,
                Message = $"Text box '{(string)shape.Name}' added."
            };
        });
    }

    /// <inheritdoc />
    public ShapeResult AddShape(
        IWordBatch batch,
        string shapeType,
        double left,
        double top,
        double width,
        double height,
        string? text = null,
        string? fillColor = null,
        string? borderColor = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);

        int msoType = WordConversions.ToMsoAutoShapeType(shapeType);
        int? wdFill = fillColor is null ? null : WordConversions.ToWdColor(fillColor);
        int? wdBorder = borderColor is null ? null : WordConversions.ToWdColor(borderColor);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic shape = doc.Shapes.AddShape(
                msoType,
                (float)left,
                (float)top,
                (float)width,
                (float)height);

            if (!string.IsNullOrEmpty(text))
            {
                shape.TextFrame.TextRange.Text = text;
            }

            ApplyColors(shape, wdFill, wdBorder);

            int total = (int)doc.Shapes.Count;
            return new ShapeResult
            {
                Shape = Describe(shape, total),
                TotalCount = total,
                Message = $"Shape '{(string)shape.Name}' ({shapeType}) added."
            };
        });
    }

    /// <inheritdoc />
    public ShapeResult Delete(IWordBatch batch, string nameOrIndex)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(nameOrIndex);

        return batch.Execute((ctx, ct) =>
        {
            dynamic shapes = ctx.Document.Shapes;
            int total = (int)shapes.Count;

            if (int.TryParse(nameOrIndex, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index))
            {
                if (index < 1 || index > total)
                {
                    throw new ArgumentOutOfRangeException(
                        nameof(nameOrIndex),
                        $"Shape {index} does not exist. The document has {total} shape(s).");
                }

                string name = (string)shapes[index].Name;
                shapes[index].Delete();
                return new ShapeResult
                {
                    TotalCount = (int)shapes.Count,
                    Message = $"Deleted shape {index} ('{name}')."
                };
            }

            for (int i = 1; i <= total; i++)
            {
                if (string.Equals((string)shapes[i].Name, nameOrIndex, StringComparison.OrdinalIgnoreCase))
                {
                    shapes[i].Delete();
                    return new ShapeResult
                    {
                        TotalCount = (int)shapes.Count,
                        Message = $"Deleted shape '{nameOrIndex}'."
                    };
                }
            }

            throw new KeyNotFoundException($"Shape '{nameOrIndex}' was not found.");
        });
    }

    /// <inheritdoc />
    public ShapeResult AddSmartArt(
        IWordBatch batch,
        string layout,
        IReadOnlyList<string> items,
        double left = 72,
        double top = 72,
        double width = 420,
        double height = 240)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(layout);
        ArgumentNullException.ThrowIfNull(items);
        if (items.Count == 0)
        {
            throw new ArgumentException("Provide at least one item for the SmartArt diagram.", nameof(items));
        }

        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);

        return batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            dynamic doc = ctx.Document;
            dynamic matchedLayout = FindSmartArtLayout(app, layout);

            dynamic shape = doc.Shapes.AddSmartArt(
                matchedLayout,
                (float)left,
                (float)top,
                (float)width,
                (float)height);

            dynamic nodes = shape.SmartArt.AllNodes;
            while ((int)nodes.Count > items.Count && (int)nodes.Count > 1)
            {
                nodes[(int)nodes.Count].Delete();
            }

            while ((int)nodes.Count < items.Count)
            {
                nodes.Add();
            }

            for (int i = 0; i < items.Count; i++)
            {
                nodes[i + 1].TextFrame2.TextRange.Text = items[i];
            }

            int total = (int)doc.Shapes.Count;
            return new ShapeResult
            {
                Shape = Describe(shape, total),
                TotalCount = total,
                Message = $"SmartArt '{(string)matchedLayout.Name}' added with {items.Count} item(s)."
            };
        });
    }

    /// <inheritdoc />
    public ShapeResult AddChart(
        IWordBatch batch,
        string chartType,
        IReadOnlyList<string> categories,
        IReadOnlyList<string> seriesNames,
        string valuesJson,
        string? title = null,
        double left = 72,
        double top = 72,
        double width = 420,
        double height = 260)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentNullException.ThrowIfNull(categories);
        ArgumentNullException.ThrowIfNull(seriesNames);
        ArgumentException.ThrowIfNullOrWhiteSpace(valuesJson);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(height);

        if (categories.Count == 0)
        {
            throw new ArgumentException("Provide at least one category.", nameof(categories));
        }

        if (seriesNames.Count == 0)
        {
            throw new ArgumentException("Provide at least one series name.", nameof(seriesNames));
        }

        int xlChartType = WordConversions.ToXlChartType(chartType);
        double[][] seriesValues;
        try
        {
            seriesValues = JsonSerializer.Deserialize<double[][]>(valuesJson)
                ?? throw new ArgumentException("valuesJson must be a JSON 2D numeric array.", nameof(valuesJson));
        }
        catch (JsonException ex)
        {
            throw new ArgumentException($"Invalid valuesJson: {ex.Message}", nameof(valuesJson), ex);
        }

        if (seriesValues.Length != seriesNames.Count)
        {
            throw new ArgumentException(
                $"valuesJson has {seriesValues.Length} series row(s), but seriesNames has {seriesNames.Count}.",
                nameof(valuesJson));
        }

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic shape = doc.Shapes.AddChart2(
                -1,
                xlChartType,
                (float)left,
                (float)top,
                (float)width,
                (float)height);

            dynamic chart = shape.Chart;
            dynamic chartData = chart.ChartData;
            chartData.Activate();
            dynamic workbook = chartData.Workbook;
            try
            {
                dynamic sheet = workbook.Worksheets[1];
                sheet.Cells.Clear();

                for (int c = 0; c < categories.Count; c++)
                {
                    sheet.Cells[c + 2, 1].Value = categories[c];
                }

                for (int s = 0; s < seriesNames.Count; s++)
                {
                    sheet.Cells[1, s + 2].Value = seriesNames[s];
                    double[] rowVals = seriesValues[s];
                    for (int c = 0; c < Math.Min(categories.Count, rowVals.Length); c++)
                    {
                        sheet.Cells[c + 2, s + 2].Value = rowVals[c];
                    }
                }

                string lastCol = GetExcelColumnName(seriesNames.Count + 1);
                string sourceRange = $"=Sheet1!$A$1:${lastCol}${categories.Count + 1}";
                chart.SetSourceData(sourceRange);
            }
            finally
            {
                workbook.Close(false);
            }

            if (!string.IsNullOrWhiteSpace(title))
            {
                chart.HasTitle = true;
                chart.ChartTitle.Text = title;
            }

            int total = (int)doc.Shapes.Count;
            return new ShapeResult
            {
                Shape = Describe(shape, total),
                TotalCount = total,
                Message = $"Chart ({chartType}) added with {seriesNames.Count} series and {categories.Count} categories."
            };
        });
    }

    /// <inheritdoc />
    public OperationResult InsertCoverPage(IWordBatch batch, string name = "Facet")
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        return batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            dynamic doc = ctx.Document;
            app.Templates.LoadBuildingBlocks();

            dynamic? matched = null;
            foreach (dynamic template in app.Templates)
            {
                ct.ThrowIfCancellationRequested();
                dynamic entries = template.BuildingBlockEntries;
                int count = (int)entries.Count;
                for (int i = 1; i <= count; i++)
                {
                    dynamic entry = entries.Item(i);
                    if ((int)entry.Type.Index != ComInteropConstants.WdTypeCoverPage)
                    {
                        continue;
                    }

                    string entryName = (string)entry.Name;
                    if (string.Equals(entryName, name, StringComparison.OrdinalIgnoreCase))
                    {
                        matched = entry;
                        break;
                    }

                    if (matched is null && entryName.Contains(name, StringComparison.OrdinalIgnoreCase))
                    {
                        matched = entry;
                    }
                }

                if (matched is not null)
                {
                    break;
                }
            }

            if (matched is null)
            {
                throw new KeyNotFoundException(
                    $"Cover page '{name}' was not found in Word's Building Blocks. " +
                    "Use template(list-building-blocks, gallery='cover-page') to list available names.");
            }

            dynamic start = doc.Range(0, 0);
            matched.Insert(start, true);
            return OperationResult.Ok($"Cover page '{(string)matched.Name}' inserted.");
        });
    }

    private static int RemoveWatermarkShapes(dynamic shapes)
    {
        int removed = 0;
        for (int i = (int)shapes.Count; i >= 1; i--)
        {
            string name = (string)shapes[i].Name;
            if (name.StartsWith(WatermarkPrefix, StringComparison.OrdinalIgnoreCase)
                || name.Contains("PowerPlusWaterMarkObject", StringComparison.OrdinalIgnoreCase)
                || name.Contains("WordPictureWatermark", StringComparison.OrdinalIgnoreCase))
            {
                shapes[i].Delete();
                removed++;
            }
        }

        return removed;
    }

    private static dynamic FindSmartArtLayout(dynamic app, string layout)
    {
        string normalized = layout.Trim().Replace('-', ' ');
        dynamic layouts = app.SmartArtLayouts;
        int count = (int)layouts.Count;
        dynamic? partial = null;

        for (int i = 1; i <= count; i++)
        {
            dynamic candidate = layouts[i];
            string name = (string)candidate.Name;
            if (string.Equals(name, normalized, StringComparison.OrdinalIgnoreCase)
                || string.Equals(name, layout, StringComparison.OrdinalIgnoreCase))
            {
                return candidate;
            }

            if (partial is null && name.Contains(normalized, StringComparison.OrdinalIgnoreCase))
            {
                partial = candidate;
            }
        }

        return partial ?? throw new ArgumentException(
            $"SmartArt layout '{layout}' was not found. Try a name such as 'Basic Process', 'Basic Block List', 'Hierarchy' or 'Basic Cycle'.",
            nameof(layout));
    }

    private static void ApplyColors(dynamic shape, int? wdFill, int? wdBorder)
    {
        if (wdFill is int fill)
        {
            shape.Fill.Visible = ComInteropConstants.MsoTrue;
            shape.Fill.Solid();
            shape.Fill.ForeColor.RGB = fill;
        }

        if (wdBorder is int border)
        {
            shape.Line.Visible = ComInteropConstants.MsoTrue;
            shape.Line.ForeColor.RGB = border;
        }
    }

    private static string GetExcelColumnName(int columnNumber)
    {
        string name = string.Empty;
        while (columnNumber > 0)
        {
            int modulo = (columnNumber - 1) % 26;
            name = (char)('A' + modulo) + name;
            columnNumber = (columnNumber - modulo) / 26;
        }

        return name;
    }

    private static ShapeInfo Describe(dynamic shape, int index)
    {
        string text = string.Empty;
        try
        {
            if ((int)shape.TextFrame.HasText != 0)
            {
                text = WordConversions.CleanRangeText((string?)shape.TextFrame.TextRange.Text);
            }
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or NotImplementedException)
        {
        }

        bool hasChart = false;
        try
        {
            hasChart = (int)shape.HasChart != 0;
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or NotImplementedException)
        {
        }

        bool hasSmartArt = false;
        try
        {
            hasSmartArt = (int)shape.HasSmartArt != 0;
        }
        catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException or NotImplementedException)
        {
        }

        return new ShapeInfo
        {
            Index = index,
            Name = (string)shape.Name,
            Type = (int)shape.Type,
            Left = Math.Round((double)(float)shape.Left, 2),
            Top = Math.Round((double)(float)shape.Top, 2),
            Width = Math.Round((double)(float)shape.Width, 2),
            Height = Math.Round((double)(float)shape.Height, 2),
            Text = text,
            HasChart = hasChart,
            HasSmartArt = hasSmartArt
        };
    }
}
