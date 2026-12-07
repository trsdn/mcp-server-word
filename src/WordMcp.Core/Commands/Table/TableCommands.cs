using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Table;

/// <summary>
/// Word COM implementation of <see cref="ITableCommands"/>.
/// </summary>
public sealed class TableCommands : ITableCommands
{
    /// <inheritdoc />
    public TableListResult List(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic tables = ctx.Document.Tables;
            int total = (int)tables.Count;

            var list = new List<TableInfo>(total);
            for (int i = 1; i <= total; i++)
            {
                ct.ThrowIfCancellationRequested();
                list.Add(Describe(tables[i], i));
            }

            return new TableListResult
            {
                TotalCount = total,
                Tables = list
            };
        });
    }

    /// <inheritdoc />
    public TableResult Create(IWordBatch batch, int rows, int columns, string? style = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(rows, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(columns, 1);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic range = doc.Content;
            range.Collapse(ComInteropConstants.WdCollapseEnd);
            range.InsertParagraphAfter();

            dynamic target = doc.Content;
            target.Collapse(ComInteropConstants.WdCollapseEnd);

            dynamic table = doc.Tables.Add(target, rows, columns);
            ApplyStyle(table, style ?? "Table Grid");

            int index = (int)doc.Tables.Count;

            return new TableResult
            {
                Table = Describe(table, index),
                Message = $"Table {index} created with {rows} row(s) and {columns} column(s)."
            };
        });
    }

    /// <inheritdoc />
    public TableReadResult Read(IWordBatch batch, int index)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        return batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);

            int rowCount = (int)table.Rows.Count;
            int columnCount = (int)table.Columns.Count;

            var rows = new List<IReadOnlyList<string>>(rowCount);
            for (int r = 1; r <= rowCount; r++)
            {
                ct.ThrowIfCancellationRequested();

                var cells = new List<string>(columnCount);
                for (int c = 1; c <= columnCount; c++)
                {
                    cells.Add(ReadCell(table, r, c));
                }

                rows.Add(cells);
            }

            return new TableReadResult
            {
                Table = Describe(table, index),
                Rows = rows
            };
        });
    }

    /// <inheritdoc />
    public OperationResult SetCell(IWordBatch batch, int index, int row, int column, string text)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentNullException.ThrowIfNull(text);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(row, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);

        batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            table.Cell(row, column).Range.Text = text;
        });

        return OperationResult.Ok($"Cell ({row}, {column}) of table {index} updated.");
    }

    /// <inheritdoc />
    public TableResult AddRow(IWordBatch batch, int index, IReadOnlyList<string>? values = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        return batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            table.Rows.Add();

            int rowNumber = (int)table.Rows.Count;

            if (values is { Count: > 0 })
            {
                int columnCount = (int)table.Columns.Count;
                for (int c = 1; c <= Math.Min(columnCount, values.Count); c++)
                {
                    table.Cell(rowNumber, c).Range.Text = values[c - 1];
                }
            }

            return new TableResult
            {
                Table = Describe(table, index),
                Message = $"Row {rowNumber} added to table {index}."
            };
        });
    }

    /// <inheritdoc />
    public TableResult DeleteRow(IWordBatch batch, int index, int row)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(row, 1);

        return batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);

            int rowCount = (int)table.Rows.Count;
            if (row > rowCount)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(row), $"Row {row} does not exist. Table {index} has {rowCount} row(s).");
            }

            table.Rows[row].Delete();

            return new TableResult
            {
                Table = Describe(table, index),
                Message = $"Row {row} deleted from table {index}."
            };
        });
    }

    /// <inheritdoc />
    public TableResult SetStyle(IWordBatch batch, int index, string style)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(style);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        return batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            ApplyStyle(table, style);

            return new TableResult
            {
                Table = Describe(table, index),
                Message = $"Style '{style}' applied to table {index}."
            };
        });
    }

    /// <inheritdoc />
    public TableResult MergeCells(
        IWordBatch batch,
        int index,
        int startRow,
        int startColumn,
        int endRow,
        int endColumn)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(startRow, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(startColumn, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(endRow, startRow);
        ArgumentOutOfRangeException.ThrowIfLessThan(endColumn, startColumn);

        if (startRow == endRow && startColumn == endColumn)
        {
            throw new ArgumentException("Specify at least two distinct cells to merge.", nameof(endColumn));
        }

        return batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            dynamic first = table.Cell(startRow, startColumn);
            dynamic last = table.Cell(endRow, endColumn);
            first.Merge(last);

            return new TableResult
            {
                Table = Describe(table, index),
                Message = $"Merged cells ({startRow},{startColumn})..({endRow},{endColumn}) in table {index}."
            };
        });
    }

    /// <inheritdoc />
    public TableResult SplitCell(
        IWordBatch batch,
        int index,
        int row,
        int column,
        int rows = 1,
        int columns = 2)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(row, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(rows, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(columns, 1);

        if (rows == 1 && columns == 1)
        {
            throw new ArgumentException("Specify rows > 1 or columns > 1 to split a cell.", nameof(columns));
        }

        return batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            table.Cell(row, column).Split(rows, columns);

            return new TableResult
            {
                Table = Describe(table, index),
                Message = $"Split cell ({row},{column}) in table {index} into {rows}x{columns}."
            };
        });
    }

    /// <inheritdoc />
    public OperationResult SetColumnWidth(IWordBatch batch, int index, int column, double width)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(width);

        batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            int columnCount = (int)table.Columns.Count;
            if (column > columnCount)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(column), $"Column {column} does not exist. Table {index} has {columnCount} column(s).");
            }

            table.Columns[column].Width = (float)width;
        });

        return OperationResult.Ok($"Column {column} of table {index} set to {width} pt.");
    }

    /// <inheritdoc />
    public OperationResult FormatCell(
        IWordBatch batch,
        int index,
        int row,
        int column,
        int? endRow = null,
        int? endColumn = null,
        string? shadingColor = null,
        string? borderStyle = null,
        string? borderColor = null,
        string? verticalAlignment = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(row, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);

        int lastRow = endRow ?? row;
        int lastColumn = endColumn ?? column;
        ArgumentOutOfRangeException.ThrowIfLessThan(lastRow, row);
        ArgumentOutOfRangeException.ThrowIfLessThan(lastColumn, column);

        if (shadingColor is null && borderStyle is null && borderColor is null && verticalAlignment is null)
        {
            throw new ArgumentException(
                "Specify at least one of shadingColor, borderStyle, borderColor or verticalAlignment.",
                nameof(shadingColor));
        }

        int? wdShading = shadingColor is null ? null : WordConversions.ToWdColor(shadingColor);
        int? wdBorderStyle = borderStyle is null ? null : WordConversions.ToWdBorderStyle(borderStyle);
        int? wdBorderColor = borderColor is null ? null : WordConversions.ToWdColor(borderColor);
        int? wdVertical = verticalAlignment is null ? null : WordConversions.ToWdCellVerticalAlignment(verticalAlignment);

        batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            for (int r = row; r <= lastRow; r++)
            {
                for (int c = column; c <= lastColumn; c++)
                {
                    ct.ThrowIfCancellationRequested();
                    dynamic cell = table.Cell(r, c);

                    if (wdShading is int bg)
                    {
                        cell.Shading.BackgroundPatternColor = bg;
                    }

                    if (wdVertical is int align)
                    {
                        cell.VerticalAlignment = align;
                    }

                    if (wdBorderStyle is not null || wdBorderColor is not null)
                    {
                        // WdBorderType: -1=Top, -2=Left, -3=Bottom, -4=Right.
                        int[] edges = [-1, -2, -3, -4];
                        foreach (int edge in edges)
                        {
                            dynamic border = cell.Borders[edge];
                            if (wdBorderStyle is int styleVal)
                            {
                                border.LineStyle = styleVal;
                            }

                            if (wdBorderColor is int colorVal && (wdBorderStyle ?? 1) != ComInteropConstants.WdLineStyleNone)
                            {
                                border.Color = colorVal;
                            }
                        }
                    }
                }
            }
        });

        return OperationResult.Ok(
            $"Formatted cell range ({row},{column})..({lastRow},{lastColumn}) in table {index}.");
    }

    /// <inheritdoc />
    public OperationResult SetHeaderRow(IWordBatch batch, int index, int row = 1, bool repeat = true)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(row, 1);

        batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            int rowCount = (int)table.Rows.Count;
            if (row > rowCount)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(row), $"Row {row} does not exist. Table {index} has {rowCount} row(s).");
            }

            table.Rows[row].HeadingFormat = repeat ? ComInteropConstants.MsoTrue : ComInteropConstants.MsoFalse;
        });

        return OperationResult.Ok(
            $"Row {row} of table {index} {(repeat ? "marked" : "unmarked")} as repeating header.");
    }

    /// <inheritdoc />
    public TableResult Sort(
        IWordBatch batch,
        int index,
        int column = 1,
        bool ascending = true,
        bool excludeHeader = true,
        string sortType = "text")
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(column, 1);

        int wdSortType = WordConversions.ToWdSortFieldType(sortType);
        int wdOrder = ascending
            ? ComInteropConstants.WdSortOrderAscending
            : ComInteropConstants.WdSortOrderDescending;

        return batch.Execute((ctx, ct) =>
        {
            dynamic table = GetTable(ctx.Document, index);
            int columnCount = (int)table.Columns.Count;
            if (column > columnCount)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(column), $"Column {column} does not exist. Table {index} has {columnCount} column(s).");
            }

            table.Sort(
                ExcludeHeader: excludeHeader,
                FieldNumber: column,
                SortFieldType: wdSortType,
                SortOrder: wdOrder);

            return new TableResult
            {
                Table = Describe(table, index),
                Message = $"Table {index} sorted by column {column} ({(ascending ? "ascending" : "descending")})."
            };
        });
    }

    /// <inheritdoc />
    public TableResult ConvertFromText(
        IWordBatch batch,
        int startParagraph,
        int endParagraph,
        string separator = "tab",
        string? style = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(startParagraph, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(endParagraph, startParagraph);
        ArgumentException.ThrowIfNullOrWhiteSpace(separator);

        object wdSeparator = ParseSeparator(separator);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int totalParagraphs = (int)doc.Paragraphs.Count;
            if (endParagraph > totalParagraphs)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(endParagraph),
                    $"Paragraph {endParagraph} does not exist. The document has {totalParagraphs} paragraph(s).");
            }

            int start = (int)doc.Paragraphs[startParagraph].Range.Start;
            int end = (int)doc.Paragraphs[endParagraph].Range.End;
            dynamic range = doc.Range(start, end);

            dynamic table = range.ConvertToTable(Separator: wdSeparator);
            ApplyStyle(table, style ?? "Table Grid");

            int tableIndex = (int)doc.Tables.Count;
            return new TableResult
            {
                Table = Describe(table, tableIndex),
                Message = $"Converted paragraphs {startParagraph}-{endParagraph} into table {tableIndex}."
            };
        });
    }

    private static object ParseSeparator(string separator)
    {
        var normalized = separator.Trim().ToLowerInvariant();
        return normalized switch
        {
            "tab" or "tabs" => ComInteropConstants.WdSeparateByTabs,
            "comma" or "commas" => ComInteropConstants.WdSeparateByCommas,
            "paragraph" or "paragraphs" => ComInteropConstants.WdSeparateByParagraphs,
            _ when separator.Length == 1 => separator,
            _ => throw new ArgumentException(
                $"Unknown separator '{separator}'. Use tab, comma, paragraph, or a single character such as ';'.",
                nameof(separator))
        };
    }

    private static dynamic GetTable(dynamic document, int index)
    {
        int total = (int)document.Tables.Count;
        if (index > total)
        {
            throw new ArgumentOutOfRangeException(
                nameof(index), $"Table {index} does not exist. The document has {total} table(s).");
        }

        return document.Tables[index];
    }

    private static string ReadCell(dynamic table, int row, int column)
    {
        try
        {
            return WordConversions.CleanRangeText((string?)table.Cell(row, column).Range.Text);
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Merged cells raise "the requested member of the collection does not exist".
            return string.Empty;
        }
    }

    private static void ApplyStyle(dynamic table, string? style)
    {
        if (string.IsNullOrWhiteSpace(style))
            return;

        try
        {
            table.Style = WordStyles.Resolve(style);
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            throw new ArgumentException(
                $"Table style '{style}' does not exist in this document.", nameof(style), ex);
        }
    }

    private static TableInfo Describe(dynamic table, int index)
    {
        string styleName;
        try
        {
            dynamic style = table.Style;
            styleName = (string)style.NameLocal;
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            styleName = string.Empty;
        }

        return new TableInfo
        {
            Index = index,
            RowCount = (int)table.Rows.Count,
            ColumnCount = (int)table.Columns.Count,
            Style = styleName
        };
    }
}
