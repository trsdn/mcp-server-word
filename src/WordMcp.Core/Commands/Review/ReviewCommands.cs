using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Review;

/// <summary>
/// Word COM implementation of <see cref="IReviewCommands"/>.
/// </summary>
public sealed class ReviewCommands : IReviewCommands
{
    /// <inheritdoc />
    public ProtectionResult GetProtection(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            int raw = (int)ctx.Document.ProtectionType;
            return new ProtectionResult
            {
                ProtectionType = WordConversions.FromWdProtectionType(raw),
                IsProtected = raw != ComInteropConstants.WdNoProtection
            };
        });
    }

    /// <inheritdoc />
    public ProtectionResult Protect(IWordBatch batch, string protectionType, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(batch);

        int wdProtection = WordConversions.ToWdProtectionType(protectionType);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            if ((int)doc.ProtectionType != ComInteropConstants.WdNoProtection)
            {
                throw new InvalidOperationException(
                    "Document is already protected. Call review(unprotect) first.");
            }

            if (string.IsNullOrEmpty(password))
            {
                doc.Protect(wdProtection, false);
            }
            else
            {
                doc.Protect(wdProtection, false, password);
            }

            int after = (int)doc.ProtectionType;
            return new ProtectionResult
            {
                ProtectionType = WordConversions.FromWdProtectionType(after),
                IsProtected = after != ComInteropConstants.WdNoProtection,
                Message = $"Document protected ({WordConversions.FromWdProtectionType(after)})."
            };
        });
    }

    /// <inheritdoc />
    public ProtectionResult Unprotect(IWordBatch batch, string? password = null)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            if ((int)doc.ProtectionType != ComInteropConstants.WdNoProtection)
            {
                if (string.IsNullOrEmpty(password))
                {
                    doc.Unprotect();
                }
                else
                {
                    doc.Unprotect(password);
                }
            }

            int after = (int)doc.ProtectionType;
            return new ProtectionResult
            {
                ProtectionType = WordConversions.FromWdProtectionType(after),
                IsProtected = after != ComInteropConstants.WdNoProtection,
                Message = "Document protection removed."
            };
        });
    }

    /// <inheritdoc />
    public InspectResult Inspect(IWordBatch batch, IReadOnlyList<string>? removeTypes = null)
    {
        ArgumentNullException.ThrowIfNull(batch);

        var parsedTypes = new List<(string Label, int WdType)>();
        if (removeTypes is { Count: > 0 })
        {
            foreach (var item in removeTypes)
            {
                parsedTypes.Add((item, WordConversions.ToWdRemoveDocInfoType(item)));
            }
        }

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int commentCount = (int)doc.Comments.Count;
            int revisionCount = (int)doc.Revisions.Count;
            bool hasProps = HasAnyBuiltInProperty(doc.BuiltInDocumentProperties);

            var removed = new List<string>();
            foreach (var (label, wdType) in parsedTypes)
            {
                ct.ThrowIfCancellationRequested();
                doc.RemoveDocumentInformation(wdType);
                removed.Add(label);
            }

            return new InspectResult
            {
                CommentCount = commentCount,
                RevisionCount = revisionCount,
                HasProperties = hasProps,
                RemovedTypes = removed,
                Message = removed.Count == 0
                    ? $"Inspection complete: {commentCount} comment(s), {revisionCount} revision(s)."
                    : $"Removed document info: {string.Join(", ", removed)}."
            };
        });
    }

    /// <inheritdoc />
    public ProofingResult CheckSpelling(IWordBatch batch, int maxErrors = 100, bool includeGrammar = true)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxErrors);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic spelling = doc.SpellingErrors;
            int spellingCount = (int)spelling.Count;
            var errors = new List<ProofingErrorInfo>();

            for (int i = 1; i <= spellingCount && errors.Count < maxErrors; i++)
            {
                ct.ThrowIfCancellationRequested();
                dynamic range = spelling[i];
                string text = WordConversions.CleanRangeText((string?)range.Text);
                var suggestions = ReadSuggestions(ctx.App, text);

                errors.Add(new ProofingErrorInfo
                {
                    Kind = "spelling",
                    Text = text,
                    Start = (int)range.Start,
                    End = (int)range.End,
                    Suggestions = suggestions
                });
            }

            int grammarCount = 0;
            if (includeGrammar)
            {
                dynamic grammar = doc.GrammaticalErrors;
                grammarCount = (int)grammar.Count;
                for (int i = 1; i <= grammarCount && errors.Count < maxErrors; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    dynamic range = grammar[i];
                    errors.Add(new ProofingErrorInfo
                    {
                        Kind = "grammar",
                        Text = WordConversions.CleanRangeText((string?)range.Text),
                        Start = (int)range.Start,
                        End = (int)range.End
                    });
                }
            }

            return new ProofingResult
            {
                SpellingErrorCount = spellingCount,
                GrammarErrorCount = grammarCount,
                Errors = errors,
                Message = $"Found {spellingCount} spelling error(s) and {grammarCount} grammar error(s)."
            };
        });
    }

    /// <inheritdoc />
    public OperationResult SetLanguage(
        IWordBatch batch,
        string language,
        int? start = null,
        int? end = null,
        bool? noProofing = null)
    {
        ArgumentNullException.ThrowIfNull(batch);

        if (start is int s)
        {
            ArgumentOutOfRangeException.ThrowIfNegative(s);
        }

        if (start is int st && end is int en && en <= st)
        {
            throw new ArgumentOutOfRangeException(nameof(end), "end must be greater than start.");
        }

        int lcid = WordConversions.ToWdLanguageId(language);

        batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int docEnd = (int)doc.Content.End;
            int rangeStart = Math.Clamp(start ?? 0, 0, docEnd);
            int rangeEnd = Math.Clamp(end ?? docEnd, rangeStart, docEnd);

            dynamic range = doc.Range(rangeStart, rangeEnd);
            range.LanguageID = lcid;
            if (noProofing is bool np)
            {
                range.NoProofing = np ? ComInteropConstants.MsoTrue : ComInteropConstants.MsoFalse;
            }
        });

        return OperationResult.Ok($"Language set to '{language}' (LCID {lcid}).");
    }

    /// <inheritdoc />
    public ExportResult Compare(IWordBatch batch, string revisedPath, string outputPath, string? author = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(revisedPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(outputPath);

        string fullRevised = Path.GetFullPath(revisedPath);
        if (!File.Exists(fullRevised))
        {
            throw new FileNotFoundException($"Revised document not found: '{fullRevised}'.", fullRevised);
        }

        string fullOutput = Path.GetFullPath(outputPath);
        int wdFormat = WordConversions.ToWdSaveFormat(fullOutput);
        string? dir = Path.GetDirectoryName(fullOutput);
        if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
        {
            Directory.CreateDirectory(dir);
        }

        batch.Execute((ctx, ct) =>
        {
            dynamic app = ctx.App;
            dynamic original = ctx.Document;
            dynamic revised = app.Documents.Open(fullRevised, ReadOnly: true, Visible: false);
            dynamic? compared = null;
            try
            {
                // wdCompareDestinationNew = 2
                compared = app.CompareDocuments(
                    OriginalDocument: original,
                    RevisedDocument: revised,
                    Destination: 2,
                    RevisedAuthor: author ?? "Reviewer",
                    CompareFormatting: true,
                    CompareCaseChanges: true,
                    CompareWhitespace: true,
                    CompareTables: true,
                    CompareHeaders: true,
                    CompareFootnotes: true,
                    CompareTextboxes: true,
                    CompareFields: true,
                    CompareComments: true);

                if (wdFormat == ComInteropConstants.WdFormatPdf)
                {
                    compared.ExportAsFixedFormat(fullOutput, ComInteropConstants.WdExportFormatPdf, false);
                }
                else
                {
                    compared.SaveAs2(fullOutput, wdFormat);
                }
            }
            finally
            {
                if (compared is not null)
                {
                    compared.Close(false);
                }

                revised.Close(false);
            }
        });

        var info = new FileInfo(fullOutput);
        return new ExportResult
        {
            OutputPath = fullOutput,
            FileSizeBytes = info.Exists ? info.Length : 0,
            Message = $"Comparison saved to {fullOutput}."
        };
    }

    /// <inheritdoc />
    public OperationResult Merge(IWordBatch batch, string revisedPath, string? outputPath = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(revisedPath);

        string fullRevised = Path.GetFullPath(revisedPath);
        if (!File.Exists(fullRevised))
        {
            throw new FileNotFoundException($"Document to merge not found: '{fullRevised}'.", fullRevised);
        }

        string? fullOutput = outputPath is null ? null : Path.GetFullPath(outputPath);
        int? wdFormat = fullOutput is null ? null : WordConversions.ToWdSaveFormat(fullOutput);

        if (fullOutput is not null)
        {
            string? dir = Path.GetDirectoryName(fullOutput);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }
        }

        batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            // wdMergeTargetCurrent = 1
            doc.Merge(FileName: fullRevised, MergeTarget: 1, DetectFormatChanges: true);

            if (fullOutput is not null && wdFormat is int fmt)
            {
                if (fmt == ComInteropConstants.WdFormatPdf)
                {
                    doc.ExportAsFixedFormat(fullOutput, ComInteropConstants.WdExportFormatPdf, false);
                }
                else
                {
                    string originalPath = ctx.DocumentPath;
                    doc.SaveAs2(fullOutput, fmt);
                    doc.SaveAs2(originalPath, WordConversions.ToWdSaveFormat(originalPath));
                }
            }
        });

        return OperationResult.Ok(fullOutput is null
            ? $"Merged '{Path.GetFileName(fullRevised)}' into the open document."
            : $"Merged '{Path.GetFileName(fullRevised)}' and saved to {fullOutput}.");
    }

    private static bool HasAnyBuiltInProperty(dynamic props)
    {
        foreach (var name in new[] { "Title", "Author", "Subject", "Company", "Comments" })
        {
            try
            {
                var value = props[name].Value?.ToString();
                if (!string.IsNullOrWhiteSpace(value))
                {
                    return true;
                }
            }
            catch (System.Runtime.InteropServices.COMException)
            {
            }
        }

        return false;
    }

    private static List<string> ReadSuggestions(dynamic app, string word)
    {
        var list = new List<string>();
        try
        {
            dynamic suggestions = app.GetSpellingSuggestions(word);
            int count = Math.Min(5, (int)suggestions.Count);
            for (int i = 1; i <= count; i++)
            {
                list.Add((string)suggestions[i].Name);
            }
        }
        catch (System.Runtime.InteropServices.COMException)
        {
        }

        return list;
    }
}
