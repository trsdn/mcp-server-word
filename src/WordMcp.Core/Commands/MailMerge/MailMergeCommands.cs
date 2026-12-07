using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.MailMerge;

/// <summary>
/// Word COM implementation of <see cref="IMailMergeCommands"/>.
/// </summary>
public sealed class MailMergeCommands : IMailMergeCommands
{
    /// <inheritdoc />
    public MailMergeInfoResult GetInfo(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) => ReadInfo(ctx.Document.MailMerge));
    }

    /// <inheritdoc />
    public MailMergeInfoResult SetDataSource(IWordBatch batch, string dataSourcePath, string? query = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(dataSourcePath);

        string fullPath = Path.GetFullPath(dataSourcePath);
        if (!File.Exists(fullPath))
        {
            throw new FileNotFoundException($"Data source file not found: '{fullPath}'.", fullPath);
        }

        return batch.Execute((ctx, ct) =>
        {
            dynamic mm = ctx.Document.MailMerge;
            // wdFormLetters = 0
            mm.MainDocumentType = 0;

            if (string.IsNullOrWhiteSpace(query))
            {
                mm.OpenDataSource(Name: fullPath, ConfirmConversions: false, ReadOnly: true);
            }
            else
            {
                mm.OpenDataSource(Name: fullPath, ConfirmConversions: false, ReadOnly: true, SQLStatement: query);
            }

            var info = ReadInfo(mm);
            info.Message = $"Attached data source '{Path.GetFileName(fullPath)}' ({info.RecordCount} record(s)).";
            return info;
        });
    }

    /// <inheritdoc />
    public OperationResult InsertField(IWordBatch batch, string fieldName, int? paragraphIndex = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(fieldName);
        if (paragraphIndex is int p)
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(p, 1);
        }

        batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic range;
            if (paragraphIndex is int idx)
            {
                int total = (int)doc.Paragraphs.Count;
                if (idx > total)
                {
                    throw new ArgumentOutOfRangeException(
                        nameof(paragraphIndex),
                        $"Paragraph {idx} does not exist. The document has {total} paragraph(s).");
                }

                range = doc.Paragraphs[idx].Range;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
            }
            else
            {
                range = doc.Content;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
            }

            doc.MailMerge.Fields.Add(range, fieldName);
        });

        return OperationResult.Ok($"Inserted merge field '{fieldName}'.");
    }

    /// <inheritdoc />
    public ExportResult Execute(IWordBatch batch, string outputPath, int? firstRecord = null, int? lastRecord = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        if (firstRecord is int f)
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(f, 1);
        }

        if (lastRecord is int l)
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(l, firstRecord ?? 1);
        }

        string fullPath = Path.GetFullPath(outputPath);
        int wdFormat = WordConversions.ToWdSaveFormat(fullPath);
        string? directory = Path.GetDirectoryName(fullPath);
        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
        {
            Directory.CreateDirectory(directory);
        }

        batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            dynamic doc = ctx.Document;
            dynamic mm = doc.MailMerge;

            mm.Destination = ComInteropConstants.WdSendToNewDocument;
            if (firstRecord is int first)
            {
                mm.DataSource.FirstRecord = first;
            }

            if (lastRecord is int last)
            {
                mm.DataSource.LastRecord = last;
            }

            mm.Execute(Pause: false);

            dynamic mergedDoc = app.ActiveDocument;
            try
            {
                if (wdFormat == ComInteropConstants.WdFormatPdf)
                {
                    mergedDoc.ExportAsFixedFormat(fullPath, ComInteropConstants.WdExportFormatPdf, false);
                }
                else
                {
                    mergedDoc.SaveAs2(fullPath, wdFormat);
                }
            }
            finally
            {
                mergedDoc.Close(false);
            }
        });

        var info = new FileInfo(fullPath);
        return new ExportResult
        {
            OutputPath = fullPath,
            FileSizeBytes = info.Exists ? info.Length : 0,
            Message = $"Mail merge executed and saved to {fullPath}."
        };
    }

    private static MailMergeInfoResult ReadInfo(dynamic mm)
    {
        int state = (int)mm.State;
        string sourceName = string.Empty;
        int recordCount = 0;
        var fields = new List<string>();

        try
        {
            dynamic ds = mm.DataSource;
            sourceName = (string?)ds.Name ?? string.Empty;
            recordCount = Math.Max(0, (int)ds.RecordCount);
            dynamic dataFields = ds.DataFields;
            int count = (int)dataFields.Count;
            for (int i = 1; i <= count; i++)
            {
                fields.Add((string)dataFields[i].Name);
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            // No data source attached yet.
        }

        return new MailMergeInfoResult
        {
            State = state,
            DataSourceName = sourceName,
            RecordCount = recordCount,
            FieldNames = fields
        };
    }
}
