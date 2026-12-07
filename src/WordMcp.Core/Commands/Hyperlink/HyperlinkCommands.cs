using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;

namespace WordMcp.Core.Commands.Hyperlink;

/// <summary>
/// Word COM implementation of <see cref="IHyperlinkCommands"/>.
/// </summary>
public sealed class HyperlinkCommands : IHyperlinkCommands
{
    /// <inheritdoc />
    public HyperlinkListResult List(IWordBatch batch)
    {
        ArgumentNullException.ThrowIfNull(batch);

        return batch.Execute((ctx, ct) =>
        {
            dynamic links = ctx.Document.Hyperlinks;
            int total = (int)links.Count;
            var list = new List<HyperlinkInfo>(total);

            for (int i = 1; i <= total; i++)
            {
                ct.ThrowIfCancellationRequested();
                list.Add(Describe(links[i], i));
            }

            return new HyperlinkListResult
            {
                TotalCount = total,
                Hyperlinks = list
            };
        });
    }

    /// <inheritdoc />
    public HyperlinkResult Add(
        IWordBatch batch,
        string address,
        string? text = null,
        int? paragraphIndex = null,
        string? subAddress = null,
        string? tooltip = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentException.ThrowIfNullOrWhiteSpace(address);
        if (paragraphIndex is int p)
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(p, 1);
        }

        string displayText = string.IsNullOrWhiteSpace(text) ? address : text;

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic anchor;
            if (paragraphIndex is int idx)
            {
                int total = (int)doc.Paragraphs.Count;
                if (idx > total)
                {
                    throw new ArgumentOutOfRangeException(
                        nameof(paragraphIndex),
                        $"Paragraph {idx} does not exist. The document has {total} paragraph(s).");
                }

                anchor = doc.Paragraphs[idx].Range;
                anchor.Collapse(ComInteropConstants.WdCollapseEnd);
            }
            else
            {
                anchor = doc.Content;
                anchor.Collapse(ComInteropConstants.WdCollapseEnd);
            }

            dynamic link = doc.Hyperlinks.Add(
                Anchor: anchor,
                Address: address,
                SubAddress: subAddress ?? string.Empty,
                ScreenTip: tooltip ?? string.Empty,
                TextToDisplay: displayText);

            int count = (int)doc.Hyperlinks.Count;
            return new HyperlinkResult
            {
                Hyperlink = Describe(link, count),
                TotalCount = count,
                Message = $"Hyperlink '{displayText}' added."
            };
        });
    }

    /// <inheritdoc />
    public HyperlinkResult Delete(IWordBatch batch, int index)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfLessThan(index, 1);

        return batch.Execute((ctx, ct) =>
        {
            dynamic links = ctx.Document.Hyperlinks;
            int total = (int)links.Count;
            if (index > total)
            {
                throw new ArgumentOutOfRangeException(
                    nameof(index), $"Hyperlink {index} does not exist. The document has {total} hyperlink(s).");
            }

            links[index].Delete();
            return new HyperlinkResult
            {
                TotalCount = (int)links.Count,
                Message = $"Hyperlink {index} removed."
            };
        });
    }

    private static HyperlinkInfo Describe(dynamic link, int index) => new()
    {
        Index = index,
        Text = (string?)link.TextToDisplay ?? string.Empty,
        Address = (string?)link.Address ?? string.Empty,
        SubAddress = (string?)link.SubAddress ?? string.Empty,
        Tooltip = (string?)link.ScreenTip ?? string.Empty
    };
}
