using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Paragraph;

/// <summary>
/// Word COM implementation of <see cref="IParagraphCommands"/>.
/// </summary>
public sealed class ParagraphCommands : IParagraphCommands
{
    /// <inheritdoc />
    public ParagraphListResult List(IWordBatch batch, int skip = 0, int take = 200, bool includeEmpty = true)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfNegative(skip);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(take);

        return batch.Execute((ctx, ct) =>
        {
            dynamic paragraphs = ctx.Document.Paragraphs;
            int total = (int)paragraphs.Count;

            var list = new List<ParagraphInfo>();
            int emitted = 0;
            int matched = 0;

            for (int i = 1; i <= total && emitted < take; i++)
            {
                ct.ThrowIfCancellationRequested();

                dynamic paragraph = paragraphs[i];
                string text = WordConversions.CleanRangeText((string?)paragraph.Range.Text);

                if (!includeEmpty && string.IsNullOrWhiteSpace(text))
                    continue;

                matched++;
                if (matched <= skip)
                    continue;

                list.Add(Describe(paragraph, i, text));
                emitted++;
            }

            return new ParagraphListResult
            {
                TotalCount = total,
                Paragraphs = list
            };
        });
    }

    /// <inheritdoc />
    public ParagraphResult Add(IWordBatch batch, string text, string? style = null, string? alignment = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentNullException.ThrowIfNull(text);

        int? wdAlignment = alignment is null ? null : WordConversions.ToWdAlignment(alignment);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            // A new document already has one empty paragraph; fill it instead of leaving it above the text.
            if (!WordDocuments.IsBlank(doc))
            {
                dynamic range = doc.Content;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
                range.InsertParagraphAfter();
            }

            int index = (int)doc.Paragraphs.Count;
            dynamic paragraph = doc.Paragraphs[index];
            paragraph.Range.Text = text;

            ApplyStyle(paragraph, style);
            ApplyAlignment(paragraph, wdAlignment);

            return new ParagraphResult
            {
                Paragraph = Describe(paragraph, index, text),
                TotalCount = (int)doc.Paragraphs.Count,
                Message = $"Paragraph added at index {index}."
            };
        });
    }

    /// <inheritdoc />
    public ParagraphResult Insert(IWordBatch batch, int index, string text, string? style = null, string? alignment = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentNullException.ThrowIfNull(text);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        int? wdAlignment = alignment is null ? null : WordConversions.ToWdAlignment(alignment);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int total = (int)doc.Paragraphs.Count;
            if (index > total)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(index), $"Paragraph {index} does not exist. The document has {total} paragraph(s).");
            }

            dynamic range = doc.Paragraphs[index].Range;
            range.Collapse(ComInteropConstants.WdCollapseStart);
            range.InsertParagraphBefore();

            dynamic inserted = doc.Paragraphs[index];
            inserted.Range.Text = text;

            ApplyStyle(inserted, style);
            ApplyAlignment(inserted, wdAlignment);

            return new ParagraphResult
            {
                Paragraph = Describe(inserted, index, text),
                TotalCount = (int)doc.Paragraphs.Count,
                Message = $"Paragraph inserted at index {index}."
            };
        });
    }

    /// <inheritdoc />
    public ParagraphResult Delete(IWordBatch batch, int index)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int total = (int)doc.Paragraphs.Count;
            if (index > total)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(index), $"Paragraph {index} does not exist. The document has {total} paragraph(s).");
            }

            doc.Paragraphs[index].Range.Delete();

            return new ParagraphResult
            {
                TotalCount = (int)doc.Paragraphs.Count,
                Message = $"Paragraph {index} deleted."
            };
        });
    }

    /// <inheritdoc />
    public ParagraphResult SetStyle(IWordBatch batch, int index, string style)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(style);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        return Update(batch, index, paragraph => ApplyStyle(paragraph, style), $"Style '{style}' applied.");
    }

    /// <inheritdoc />
    public ParagraphResult SetAlignment(IWordBatch batch, int index, string alignment)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(alignment);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        int wdAlignment = WordConversions.ToWdAlignment(alignment);
        return Update(batch, index, paragraph => ApplyAlignment(paragraph, wdAlignment), $"Alignment set to {alignment}.");
    }

    /// <inheritdoc />
    public ParagraphResult Format(
        IWordBatch batch,
        int index,
        double? spaceBefore = null,
        double? spaceAfter = null,
        double? lineSpacing = null,
        string? lineSpacingRule = null,
        double? leftIndent = null,
        double? rightIndent = null,
        double? firstLineIndent = null,
        bool? keepWithNext = null,
        bool? keepTogether = null,
        bool? pageBreakBefore = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        if (spaceBefore is double sb && sb < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(spaceBefore), sb, "spaceBefore cannot be negative.");
        }

        if (spaceAfter is double sa && sa < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(spaceAfter), sa, "spaceAfter cannot be negative.");
        }

        if (lineSpacing is double ls && ls <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(lineSpacing), ls, "lineSpacing must be greater than 0.");
        }

        if (spaceBefore is null && spaceAfter is null && lineSpacing is null && lineSpacingRule is null
            && leftIndent is null && rightIndent is null && firstLineIndent is null
            && keepWithNext is null && keepTogether is null && pageBreakBefore is null)
        {
            throw new ArgumentException("Specify at least one paragraph formatting property.", nameof(index));
        }

        int? wdRule = lineSpacingRule is null ? null : WordConversions.ToWdLineSpacingRule(lineSpacingRule);

        return Update(batch, index, paragraph =>
        {
            dynamic fmt = paragraph.Format;
            if (spaceBefore is double before)
                fmt.SpaceBefore = (float)before;
            if (spaceAfter is double after)
                fmt.SpaceAfter = (float)after;
            if (wdRule is int rule)
                fmt.LineSpacingRule = rule;
            if (lineSpacing is double spacing)
            {
                if (wdRule is null)
                    fmt.LineSpacingRule = ComInteropConstants.WdLineSpaceExactly;
                fmt.LineSpacing = wdRule == ComInteropConstants.WdLineSpaceMultiple
                    ? (float)(spacing * 12.0)
                    : (float)spacing;
            }

            if (leftIndent is double left)
                fmt.LeftIndent = (float)left;
            if (rightIndent is double right)
                fmt.RightIndent = (float)right;
            if (firstLineIndent is double first)
                fmt.FirstLineIndent = (float)first;
            if (keepWithNext is bool kwn)
                fmt.KeepWithNext = kwn ? ComInteropConstants.MsoTrue : ComInteropConstants.MsoFalse;
            if (keepTogether is bool kt)
                fmt.KeepTogether = kt ? ComInteropConstants.MsoTrue : ComInteropConstants.MsoFalse;
            if (pageBreakBefore is bool pbb)
                fmt.PageBreakBefore = pbb ? ComInteropConstants.MsoTrue : ComInteropConstants.MsoFalse;
        }, $"Formatting applied to paragraph {index}.");
    }

    /// <inheritdoc />
    public ParagraphResult SetTabs(
        IWordBatch batch,
        int index,
        IReadOnlyList<double> positions,
        string alignment = "left",
        string leader = "none",
        bool clearExisting = false)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);
        ArgumentNullException.ThrowIfNull(positions);

        if (positions.Count == 0 && !clearExisting)
        {
            throw new ArgumentException("Provide at least one tab position or set clearExisting=true.", nameof(positions));
        }

        foreach (var pos in positions)
        {
            if (pos < 0)
            {
                throw new ArgumentOutOfRangeException(nameof(positions), pos, "Tab positions cannot be negative.");
            }
        }

        int wdTabAlign = WordConversions.ToWdTabAlignment(alignment);
        int wdTabLeader = WordConversions.ToWdTabLeader(leader);

        return Update(batch, index, paragraph =>
        {
            dynamic tabs = paragraph.TabStops;
            if (clearExisting)
            {
                tabs.ClearAll();
            }

            foreach (var pos in positions)
            {
                tabs.Add((float)pos, wdTabAlign, wdTabLeader);
            }
        }, $"Set {positions.Count} tab stop(s) on paragraph {index}.");
    }

    /// <inheritdoc />
    public OperationResult InsertBreak(IWordBatch batch, int? index = null, string breakType = "page")
    {
        ArgumentNullException.ThrowIfNull(batch);
        if (index is int p)
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(p, 1);
        }

        int wdBreak = WordConversions.ToWdBreakType(breakType);

        batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic range;
            if (index is int targetIndex)
            {
                int total = (int)doc.Paragraphs.Count;
                if (targetIndex > total)
                {
                    throw new ArgumentOutOfRangeException(
                        nameof(index), $"Paragraph {targetIndex} does not exist. The document has {total} paragraph(s).");
                }

                range = doc.Paragraphs[targetIndex].Range;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
            }
            else
            {
                range = doc.Content;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
            }

            range.InsertBreak(wdBreak);
        });

        return OperationResult.Ok($"Inserted {breakType} break.");
    }

    private static ParagraphResult Update(IWordBatch batch, int index, Action<dynamic> mutate, string message)
        => batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int total = (int)doc.Paragraphs.Count;
            if (index > total)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(index), $"Paragraph {index} does not exist. The document has {total} paragraph(s).");
            }

            dynamic paragraph = doc.Paragraphs[index];
            mutate(paragraph);

            string text = WordConversions.CleanRangeText((string?)paragraph.Range.Text);

            return new ParagraphResult
            {
                Paragraph = Describe(paragraph, index, text),
                TotalCount = total,
                Message = message
            };
        });

    private static void ApplyStyle(dynamic paragraph, string? style)
    {
        if (string.IsNullOrWhiteSpace(style))
            return;

        try
        {
            paragraph.Range.Style = WordStyles.Resolve(style);
        }
        catch (System.Runtime.InteropServices.COMException ex)
        {
            throw new ArgumentException(
                $"Style '{style}' does not exist in this document.", nameof(style), ex);
        }
    }

    private static void ApplyAlignment(dynamic paragraph, int? wdAlignment)
    {
        if (wdAlignment.HasValue)
        {
            paragraph.Alignment = wdAlignment.Value;
        }
    }

    private static ParagraphInfo Describe(dynamic paragraph, int index, string text)
    {
        string styleName;
        try
        {
            dynamic style = paragraph.Range.Style;
            styleName = (string)style.NameLocal;
        }
        catch (System.Runtime.InteropServices.COMException)
        {
            styleName = string.Empty;
        }

        return new ParagraphInfo
        {
            Index = index,
            Text = text,
            Style = styleName,
            Alignment = WordConversions.FromWdAlignment((int)paragraph.Alignment),
            OutlineLevel = (int)paragraph.OutlineLevel
        };
    }
}
