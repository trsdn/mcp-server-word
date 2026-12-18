using WordMcp.ComInterop;
using WordMcp.ComInterop.Session;
using WordMcp.Core.Models;
using WordMcp.Core.Utilities;

namespace WordMcp.Core.Commands.Text;

/// <summary>
/// Word COM implementation of <see cref="ITextCommands"/>.
/// </summary>
public sealed class TextCommands : ITextCommands
{
    private const int ContextRadius = 40;

    /// <inheritdoc />
    public TextResult Get(IWordBatch batch, int? start = null, int? end = null, int maxLength = 100_000)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxLength);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int docEnd = (int)doc.Content.End;

            int rangeStart = Math.Clamp(start ?? 0, 0, docEnd);
            int rangeEnd = Math.Clamp(end ?? docEnd, rangeStart, docEnd);

            dynamic range = doc.Range(rangeStart, rangeEnd);
            string text = WordConversions.CleanRangeText((string?)range.Text);

            bool truncated = text.Length > maxLength;
            if (truncated)
            {
                text = text[..maxLength];
            }

            return new TextResult
            {
                Text = text,
                Start = rangeStart,
                End = rangeEnd,
                Truncated = truncated
            };
        });
    }

    /// <inheritdoc />
    public TextResult Append(IWordBatch batch, string text, bool newParagraph = true)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentNullException.ThrowIfNull(text);

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            dynamic range = doc.Content;
            range.Collapse(ComInteropConstants.WdCollapseEnd);

            if (newParagraph && !WordDocuments.IsBlank(doc))
            {
                range.InsertParagraphAfter();
                range = doc.Content;
                range.Collapse(ComInteropConstants.WdCollapseEnd);
            }

            int insertStart = (int)range.Start;
            range.InsertAfter(text);

            return new TextResult
            {
                Text = text,
                Start = insertStart,
                End = (int)doc.Content.End,
                Message = "Text appended."
            };
        });
    }

    /// <inheritdoc />
    public FindResult Find(
        IWordBatch batch,
        string searchText,
        bool matchCase = false,
        bool matchWholeWord = false,
        int maxResults = 100,
        bool matchWildcards = false,
        string? findStyle = null,
        bool? findBold = null,
        bool? findItalic = null,
        string? findFontName = null,
        string? findColor = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxResults);

        bool hasFindFormat = findStyle is not null || findBold.HasValue || findItalic.HasValue
            || !string.IsNullOrWhiteSpace(findFontName) || findColor is not null;

        if (!hasFindFormat)
        {
            ArgumentException.ThrowIfNullOrEmpty(searchText);
        }
        else
        {
            ArgumentNullException.ThrowIfNull(searchText);
        }

        int? wdFindColor = findColor is null ? null : WordConversions.ToWdColor(findColor);

        if (!matchWildcards && !hasFindFormat)
        {
            return FindPlainText(batch, searchText, matchCase, matchWholeWord, maxResults);
        }

        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            string fullText = WordConversions.CleanRangeText((string?)doc.Content.Text);
            int contentStart = (int)doc.Content.Start;

            dynamic range = doc.Content.Duplicate;
            dynamic find = range.Find;
            find.ClearFormatting();
            ApplyFindFormat(find, findStyle, findBold, findItalic, findFontName, wdFindColor);

            var matches = new List<TextMatch>();
            int total = 0;

            while (true)
            {
                ct.ThrowIfCancellationRequested();
                bool found = (bool)find.Execute(
                    searchText,
                    matchCase,
                    matchWholeWord,
                    matchWildcards,
                    false,
                    false,
                    true,
                    ComInteropConstants.WdFindStop,
                    hasFindFormat);

                if (!found)
                {
                    break;
                }

                total++;
                int matchStart = (int)range.Start;
                int matchEnd = (int)range.End;

                if (matches.Count < maxResults)
                {
                    int relStart = Math.Clamp(matchStart - contentStart, 0, fullText.Length);
                    int relEnd = Math.Clamp(matchEnd - contentStart, relStart, fullText.Length);
                    int ctxStart = Math.Max(0, relStart - ContextRadius);
                    int ctxEnd = Math.Min(fullText.Length, relEnd + ContextRadius);

                    matches.Add(new TextMatch
                    {
                        Start = matchStart,
                        End = matchEnd,
                        Context = fullText[ctxStart..ctxEnd].Replace('\r', ' ')
                    });
                }

                if (matchEnd <= matchStart)
                {
                    break;
                }

                range.Start = matchEnd;
                range.End = (int)doc.Content.End;
            }

            return new FindResult
            {
                SearchText = searchText,
                MatchCount = total,
                Matches = matches,
                Message = total > matches.Count
                    ? $"{total} matches found, first {matches.Count} returned."
                    : $"{total} matches found."
            };
        });
    }

    private static FindResult FindPlainText(
        IWordBatch batch,
        string searchText,
        bool matchCase,
        bool matchWholeWord,
        int maxResults)
    {
        return batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            string content = WordConversions.CleanRangeText((string?)doc.Content.Text);
            int contentStart = (int)doc.Content.Start;

            var comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            var matches = new List<TextMatch>();
            int total = 0;
            int index = 0;

            while (index <= content.Length - searchText.Length)
            {
                int hit = content.IndexOf(searchText, index, comparison);
                if (hit < 0)
                    break;

                index = hit + searchText.Length;

                if (matchWholeWord && !IsWholeWord(content, hit, searchText.Length))
                    continue;

                total++;
                if (matches.Count < maxResults)
                {
                    int ctxStart = Math.Max(0, hit - ContextRadius);
                    int ctxEnd = Math.Min(content.Length, hit + searchText.Length + ContextRadius);

                    matches.Add(new TextMatch
                    {
                        Start = contentStart + hit,
                        End = contentStart + hit + searchText.Length,
                        Context = content[ctxStart..ctxEnd].Replace('\r', ' ')
                    });
                }
            }

            return new FindResult
            {
                SearchText = searchText,
                MatchCount = total,
                Matches = matches,
                Message = total > matches.Count
                    ? $"{total} matches found, first {matches.Count} returned."
                    : $"{total} matches found."
            };
        });
    }

    /// <inheritdoc />
    public ReplaceResult Replace(
        IWordBatch batch,
        string searchText,
        string replaceText,
        bool matchCase = false,
        bool matchWholeWord = false,
        bool replaceAll = true,
        bool matchWildcards = false,
        string? findStyle = null,
        bool? findBold = null,
        bool? findItalic = null,
        string? findFontName = null,
        string? findColor = null,
        string? replaceStyle = null,
        bool? replaceBold = null,
        bool? replaceItalic = null,
        string? replaceFontName = null,
        string? replaceColor = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentNullException.ThrowIfNull(replaceText);

        bool hasFindFormat = findStyle is not null || findBold.HasValue || findItalic.HasValue
            || !string.IsNullOrWhiteSpace(findFontName) || findColor is not null;
        bool hasReplaceFormat = replaceStyle is not null || replaceBold.HasValue || replaceItalic.HasValue
            || !string.IsNullOrWhiteSpace(replaceFontName) || replaceColor is not null;

        if (!hasFindFormat)
        {
            ArgumentException.ThrowIfNullOrEmpty(searchText);
        }
        else
        {
            ArgumentNullException.ThrowIfNull(searchText);
        }

        int? wdFindColor = findColor is null ? null : WordConversions.ToWdColor(findColor);
        int? wdReplaceColor = replaceColor is null ? null : WordConversions.ToWdColor(replaceColor);

        var before = Find(
            batch,
            searchText,
            matchCase,
            matchWholeWord,
            int.MaxValue,
            matchWildcards,
            findStyle,
            findBold,
            findItalic,
            findFontName,
            findColor);
        int expected = replaceAll ? before.MatchCount : Math.Min(1, before.MatchCount);

        batch.Execute((ctx, ct) =>
        {
            dynamic find = ctx.Document.Content.Find;
            find.ClearFormatting();
            find.Replacement.ClearFormatting();

            if (hasFindFormat)
            {
                ApplyFindFormat(find, findStyle, findBold, findItalic, findFontName, wdFindColor);
            }

            if (hasReplaceFormat)
            {
                ApplyFindFormat(find.Replacement, replaceStyle, replaceBold, replaceItalic, replaceFontName, wdReplaceColor);
            }

            // Positional arguments: FindText, MatchCase, MatchWholeWord, MatchWildcards,
            // MatchSoundsLike, MatchAllWordForms, Forward, Wrap, Format, ReplaceWith, Replace.
            find.Execute(
                searchText,
                matchCase,
                matchWholeWord,
                matchWildcards,
                false,
                false,
                true,
                ComInteropConstants.WdFindStop,
                hasFindFormat || hasReplaceFormat,
                replaceText,
                replaceAll ? ComInteropConstants.WdReplaceAll : ComInteropConstants.WdReplaceOne);
        });

        return new ReplaceResult
        {
            SearchText = searchText,
            ReplaceText = replaceText,
            ReplacementCount = expected,
            Message = $"{expected} occurrence(s) replaced."
        };
    }

    private static void ApplyFindFormat(
        dynamic target,
        string? style,
        bool? bold,
        bool? italic,
        string? fontName,
        int? wdColor)
    {
        if (!string.IsNullOrWhiteSpace(style))
        {
            target.Style = WordStyles.Resolve(style);
        }

        if (bold.HasValue)
            target.Font.Bold = bold.Value ? 1 : 0;
        if (italic.HasValue)
            target.Font.Italic = italic.Value ? 1 : 0;
        if (!string.IsNullOrWhiteSpace(fontName))
            target.Font.Name = fontName;
        if (wdColor.HasValue)
            target.Font.Color = wdColor.Value;
    }

    /// <inheritdoc />
    public OperationResult Format(
        IWordBatch batch,
        int start,
        int end,
        bool? bold = null,
        bool? italic = null,
        bool? underline = null,
        string? fontName = null,
        double? fontSize = null,
        string? color = null)
    {
        ArgumentNullException.ThrowIfNull(batch);
        ArgumentOutOfRangeException.ThrowIfNegative(start);

        if (end <= start)
        {
            throw new ArgumentOutOfRangeException(nameof(end), "The end position must be greater than the start position.");
        }

        int? wdColor = color is null ? null : WordConversions.ToWdColor(color);

        batch.Execute((ctx, ct) =>
        {
            dynamic doc = ctx.Document;
            int docEnd = (int)doc.Content.End;

            int rangeStart = Math.Clamp(start, 0, docEnd);
            int rangeEnd = Math.Clamp(end, rangeStart, docEnd);

            dynamic font = doc.Range(rangeStart, rangeEnd).Font;

            if (bold.HasValue)
                font.Bold = bold.Value ? 1 : 0;
            if (italic.HasValue)
                font.Italic = italic.Value ? 1 : 0;
            if (underline.HasValue)
                font.Underline = underline.Value ? 1 : 0;
            if (!string.IsNullOrWhiteSpace(fontName))
                font.Name = fontName;
            if (fontSize.HasValue)
                font.Size = (float)fontSize.Value;
            if (wdColor.HasValue)
                font.Color = wdColor.Value;
        });

        return OperationResult.Ok($"Formatting applied to characters {start}-{end}.");
    }

    private static bool IsWholeWord(string content, int index, int length)
    {
        bool leftOk = index == 0 || !char.IsLetterOrDigit(content[index - 1]);
        int after = index + length;
        bool rightOk = after >= content.Length || !char.IsLetterOrDigit(content[after]);
        return leftOk && rightOk;
    }
}
