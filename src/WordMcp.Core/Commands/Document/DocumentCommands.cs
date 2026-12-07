using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Document;

/// <summary>
/// Word COM implementation of <see cref="IDocumentCommands"/>.
/// </summary>
public sealed class DocumentCommands : IDocumentCommands
{
    /// <inheritdoc />
    public DocumentInfoResult GetInfo(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;

            return new DocumentInfoResult
            {
                FilePath = ctx.DocumentPath,
                FileName = Path.GetFileName(ctx.DocumentPath),
                WordCount = (int)doc.ComputeStatistics(ComInteropConstants.WdStatisticWords),
                CharacterCount = (int)doc.ComputeStatistics(ComInteropConstants.WdStatisticCharacters),
                ParagraphCount = (int)doc.Paragraphs.Count,
                PageCount = (int)doc.ComputeStatistics(ComInteropConstants.WdStatisticPages),
                TableCount = (int)doc.Tables.Count,
                InlineShapeCount = (int)doc.InlineShapes.Count,
                SectionCount = (int)doc.Sections.Count,
                HasUnsavedChanges = !(bool)doc.Saved,
                IsReadOnly = (bool)doc.ReadOnly
            };
        });
    }

    /// <inheritdoc />
    public DocumentPropertiesResult GetProperties(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic properties = ctx.Document.BuiltInDocumentProperties;

            return new DocumentPropertiesResult
            {
                Title = ReadProperty(properties, "Title"),
                Author = ReadProperty(properties, "Author"),
                Subject = ReadProperty(properties, "Subject"),
                Keywords = ReadProperty(properties, "Keywords"),
                Comments = ReadProperty(properties, "Comments"),
                Company = ReadProperty(properties, "Company"),
                LastAuthor = ReadProperty(properties, "Last author")
            };
        });
    }

    /// <inheritdoc />
    public DocumentPropertiesResult SetProperties(
        IWordBatch batch,
        string? title = null,
        string? author = null,
        string? subject = null,
        string? keywords = null,
        string? comments = null,
        string? company = null)
    {
        ArgumentNullException.ThrowIfNull(batch);

        batch.Execute((ctx, ct) =>
        {
            dynamic properties = ctx.Document.BuiltInDocumentProperties;

            WriteProperty(properties, "Title", title);
            WriteProperty(properties, "Author", author);
            WriteProperty(properties, "Subject", subject);
            WriteProperty(properties, "Keywords", keywords);
            WriteProperty(properties, "Comments", comments);
            WriteProperty(properties, "Company", company);
        });

        var result = GetProperties(batch);
        result.Message = "Document properties updated.";
        return result;
    }

    /// <inheritdoc />
    public ExportResult ExportPdf(IWordBatch batch, string outputPath)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        var fullPath = Path.GetFullPath(outputPath);
        if (!string.Equals(Path.GetExtension(fullPath), ".pdf", StringComparison.OrdinalIgnoreCase))
        {
            throw new ArgumentException("The output path for export-pdf must end in .pdf.", nameof(outputPath));
        }

        return SaveCopy(batch, fullPath, ComInteropConstants.WdFormatPdf);
    }

    /// <inheritdoc />
    public ExportResult SaveAs(IWordBatch batch, string outputPath)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        var fullPath = Path.GetFullPath(outputPath);
        return SaveCopy(batch, fullPath, WordConversions.ToWdSaveFormat(fullPath));
    }

    /// <inheritdoc />
    public DocumentViewResult GetView(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic view = ctx.Document.ActiveWindow.View;
            return new DocumentViewResult
            {
                ViewType = WordConversions.FromWdViewType((int)view.Type),
                ZoomPercent = (int)view.Zoom.Percentage,
                ShowFormattingMarks = (bool)view.ShowAll
            };
        });
    }

    /// <inheritdoc />
    public DocumentViewResult SetView(
        IWordBatch batch,
        string? viewType = null,
        int? zoomPercent = null,
        bool? showFormattingMarks = null)
    {
        ArgumentNullException.ThrowIfNull(batch);

        if (viewType is null && zoomPercent is null && showFormattingMarks is null)
        {
            throw new ArgumentException(
                "Specify at least one of viewType, zoomPercent or showFormattingMarks.",
                nameof(viewType));
        }

        if (zoomPercent is int z && (z < 10 || z > 500))
        {
            throw new ArgumentOutOfRangeException(
                nameof(zoomPercent), z, "zoomPercent must be between 10 and 500.");
        }

        int? wdView = viewType is null ? null : WordConversions.ToWdViewType(viewType);

        return batch.Execute((ctx, ct) =>
        {
            dynamic view = ctx.Document.ActiveWindow.View;
            if (wdView is int vt)
            {
                view.Type = vt;
            }

            if (zoomPercent is int zoom)
            {
                view.Zoom.Percentage = zoom;
            }

            if (showFormattingMarks is bool marks)
            {
                view.ShowAll = marks;
            }

            return new DocumentViewResult
            {
                ViewType = WordConversions.FromWdViewType((int)view.Type),
                ZoomPercent = (int)view.Zoom.Percentage,
                ShowFormattingMarks = (bool)view.ShowAll,
                Message = "Document view updated."
            };
        });
    }

    /// <inheritdoc />
    public CustomPropertiesResult ListCustomProperties(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic props = ctx.Document.CustomDocumentProperties;
            int total = (int)props.Count;
            var list = new List<CustomPropertyInfo>(total);

            for (int i = 1; i <= total; i++)
            {
                ct.ThrowIfCancellationRequested();
                dynamic item = props[i];
                list.Add(new CustomPropertyInfo
                {
                    Name = (string)item.Name,
                    Value = item.Value?.ToString() ?? string.Empty
                });
            }

            return new CustomPropertiesResult
            {
                TotalCount = total,
                Properties = list
            };
        });
    }

    /// <inheritdoc />
    public OperationResult SetCustomProperty(IWordBatch batch, string name, string value)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(value);

        batch.Execute((ctx, ct) =>
        {
            dynamic props = ctx.Document.CustomDocumentProperties;
            int total = (int)props.Count;
            for (int i = 1; i <= total; i++)
            {
                if (string.Equals((string)props[i].Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    props[i].Value = value;
                    return;
                }
            }

            // msoPropertyTypeString = 4
            props.Add(name, false, 4, value);
        });

        return OperationResult.Ok($"Custom property '{name}' set.");
    }

    /// <inheritdoc />
    public OperationResult DeleteCustomProperty(IWordBatch batch, string name)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        batch.Execute((ctx, ct) =>
        {
            dynamic props = ctx.Document.CustomDocumentProperties;
            int total = (int)props.Count;
            for (int i = 1; i <= total; i++)
            {
                if (string.Equals((string)props[i].Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    props[i].Delete();
                    return;
                }
            }

            throw new KeyNotFoundException($"Custom property '{name}' was not found.");
        });

        return OperationResult.Ok($"Custom property '{name}' deleted.");
    }

    private static ExportResult SaveCopy(IWordBatch batch, string fullPath, int wdFormat)
    {
        var directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
        {
            Directory.CreateDirectory(directory);
        }

        batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;

            if (wdFormat == ComInteropConstants.WdFormatPdf)
            {
                // wdExportFormatPDF = 17, OpenAfterExport = false. Leaves the open document untouched.
                doc.ExportAsFixedFormat(fullPath, 17, false);
            }
            else
            {
                // Word has no "save a copy in another format" API: SaveAs2 always re-points the open
                // document at the new file. Saving back to the original path restores the session so
                // later operations keep writing to the document the caller opened. Side effect: the
                // original document is persisted as part of save-as.
                string originalPath = ctx.DocumentPath;
                doc.SaveAs2(fullPath, wdFormat);
                doc.SaveAs2(originalPath, WordConversions.ToWdSaveFormat(originalPath));
            }
        });

        var info = new FileInfo(fullPath);
        return new ExportResult
        {
            OutputPath = fullPath,
            FileSizeBytes = info.Exists ? info.Length : 0,
            Message = $"Exported to {fullPath}"
        };
    }

    private static string? ReadProperty(dynamic properties, string name)
    {
        try
        {
            var value = properties[name].Value;
            return value?.ToString();
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // Property not present in this document.
            return null;
        }
        catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
        {
            return null;
        }
    }

    private static void WriteProperty(dynamic properties, string name, string? value)
    {
        if (value == null)
            return;

        properties[name].Value = value;
    }
}
