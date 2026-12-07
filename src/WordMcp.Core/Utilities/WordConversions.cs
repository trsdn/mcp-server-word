using WordMcp.ComInterop;

namespace WordMcp.Core.Utilities;

/// <summary>
/// Conversions between the friendly string values used by MCP tools and Word COM enumerations.
/// </summary>
public static class WordConversions
{
    /// <summary>
    /// Converts an alignment name to the matching <c>WdParagraphAlignment</c> value.
    /// </summary>
    /// <param name="alignment">One of <c>left</c>, <c>center</c>, <c>right</c>, <c>justify</c>.</param>
    /// <returns>The Word alignment constant.</returns>
    /// <exception cref="ArgumentException">The alignment name is unknown.</exception>
    public static int ToWdAlignment(string alignment)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(alignment);

        return alignment.Trim().ToLowerInvariant() switch
        {
            "left" => ComInteropConstants.WdAlignParagraphLeft,
            "center" or "centre" or "centered" => ComInteropConstants.WdAlignParagraphCenter,
            "right" => ComInteropConstants.WdAlignParagraphRight,
            "justify" or "justified" => ComInteropConstants.WdAlignParagraphJustify,
            _ => throw new ArgumentException(
                $"Unknown alignment '{alignment}'. Use one of: left, center, right, justify.", nameof(alignment))
        };
    }

    /// <summary>
    /// Converts a <c>WdParagraphAlignment</c> value to its friendly name.
    /// </summary>
    /// <param name="wdAlignment">The Word alignment constant.</param>
    /// <returns>The friendly alignment name.</returns>
    public static string FromWdAlignment(int wdAlignment) => wdAlignment switch
    {
        ComInteropConstants.WdAlignParagraphLeft => "left",
        ComInteropConstants.WdAlignParagraphCenter => "center",
        ComInteropConstants.WdAlignParagraphRight => "right",
        ComInteropConstants.WdAlignParagraphJustify => "justify",
        _ => "other"
    };

    /// <summary>
    /// Maps a file extension to the matching <c>WdSaveFormat</c> value.
    /// </summary>
    /// <param name="path">Target file path; only its extension is inspected.</param>
    /// <returns>The Word save format constant.</returns>
    /// <exception cref="ArgumentException">The extension has no supported save format.</exception>
    public static int ToWdSaveFormat(string path)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        return Path.GetExtension(path).ToLowerInvariant() switch
        {
            ".docx" => ComInteropConstants.WdFormatXmlDocument,
            ".docm" => ComInteropConstants.WdFormatXmlDocumentMacroEnabled,
            ".doc" => ComInteropConstants.WdFormatDocument97,
            ".pdf" => ComInteropConstants.WdFormatPdf,
            ".rtf" => ComInteropConstants.WdFormatRtf,
            ".txt" => ComInteropConstants.WdFormatText,
            ".html" or ".htm" => ComInteropConstants.WdFormatFilteredHtml,
            ".xps" => ComInteropConstants.WdFormatXps,
            ".xml" => ComInteropConstants.WdFormatFlatXml,
            ".odt" => ComInteropConstants.WdFormatOpenDocumentText,
            var ext => throw new ArgumentException(
                $"Unsupported target format '{ext}'. Use .docx, .docm, .doc, .pdf, .rtf, .txt, .html, .xps, .xml or .odt.",
                nameof(path))
        };
    }

    /// <summary>
    /// Removes the control characters Word appends to range text.
    /// </summary>
    /// <param name="rangeText">Raw text read from a Word range.</param>
    /// <returns>The cleaned text.</returns>
    /// <remarks>
    /// Paragraph ranges end with a carriage return and table cell ranges end with the
    /// end-of-cell marker. Both are artefacts of the object model, not content.
    /// </remarks>
    public static string CleanRangeText(string? rangeText)
        => rangeText?.TrimEnd('\r', '\a', '\u0007') ?? string.Empty;

    /// <summary>
    /// Parses a hex colour such as <c>#0078D4</c> into the BGR integer Word expects.
    /// </summary>
    /// <param name="hexColor">Colour in <c>#RRGGBB</c> or <c>RRGGBB</c> notation.</param>
    /// <returns>The Word colour value.</returns>
    /// <exception cref="ArgumentException">The value is not a six-digit hex colour.</exception>
    public static int ToWdColor(string hexColor)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(hexColor);

        var value = hexColor.TrimStart('#');
        if (value.Length != 6 || !int.TryParse(value, System.Globalization.NumberStyles.HexNumber,
                System.Globalization.CultureInfo.InvariantCulture, out int rgb))
        {
            throw new ArgumentException(
                $"Invalid colour '{hexColor}'. Use hex notation such as #0078D4.", nameof(hexColor));
        }

        int r = (rgb >> 16) & 0xFF;
        int g = (rgb >> 8) & 0xFF;
        int b = rgb & 0xFF;

        // Word stores colours as BGR, not RGB.
        return (b << 16) | (g << 8) | r;
    }

    /// <summary>
    /// Converts an orientation name to the matching <c>WdOrientation</c> value.
    /// </summary>
    /// <param name="orientation">Either <c>portrait</c> or <c>landscape</c>.</param>
    /// <returns>The Word orientation constant.</returns>
    /// <exception cref="ArgumentException">The orientation name is unknown.</exception>
    public static int ToWdOrientation(string orientation)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(orientation);

        return orientation.Trim().ToLowerInvariant() switch
        {
            "portrait" or "vertical" => ComInteropConstants.WdOrientPortrait,
            "landscape" or "horizontal" => ComInteropConstants.WdOrientLandscape,
            _ => throw new ArgumentException(
                $"Unknown orientation '{orientation}'. Use portrait or landscape.", nameof(orientation))
        };
    }

    /// <summary>
    /// Converts a <c>WdOrientation</c> value to its friendly name.
    /// </summary>
    /// <param name="wdOrientation">The Word orientation constant.</param>
    /// <returns>The friendly orientation name.</returns>
    public static string FromWdOrientation(int wdOrientation) => wdOrientation switch
    {
        ComInteropConstants.WdOrientPortrait => "portrait",
        ComInteropConstants.WdOrientLandscape => "landscape",
        _ => "other"
    };

    /// <summary>
    /// Converts a paper size name to the matching <c>WdPaperSize</c> value.
    /// </summary>
    /// <param name="paperSize">A name such as <c>a4</c>, <c>letter</c> or <c>legal</c>.</param>
    /// <returns>The Word paper size constant.</returns>
    /// <exception cref="ArgumentException">The paper size name is unknown.</exception>
    public static int ToWdPaperSize(string paperSize)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(paperSize);

        return paperSize.Trim().ToLowerInvariant().Replace(" ", string.Empty, StringComparison.Ordinal) switch
        {
            "a3" => ComInteropConstants.WdPaperA3,
            "a4" => ComInteropConstants.WdPaperA4,
            "a5" => ComInteropConstants.WdPaperA5,
            "letter" => ComInteropConstants.WdPaperLetter,
            "legal" => ComInteropConstants.WdPaperLegal,
            "tabloid" => ComInteropConstants.WdPaperTabloid,
            _ => throw new ArgumentException(
                $"Unknown paper size '{paperSize}'. Use one of: a3, a4, a5, letter, legal, tabloid.",
                nameof(paperSize))
        };
    }

    /// <summary>
    /// Converts a section start name to the matching <c>WdSectionStart</c> value.
    /// </summary>
    /// <param name="startType">
    /// One of <c>next-page</c>, <c>continuous</c>, <c>even-page</c>, <c>odd-page</c> or
    /// <c>new-column</c>.
    /// </param>
    /// <returns>The Word section start constant.</returns>
    /// <exception cref="ArgumentException">The section start name is unknown.</exception>
    public static int ToWdSectionStart(string startType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(startType);

        return NormalizeName(startType) switch
        {
            "next-page" or "nextpage" or "page" => ComInteropConstants.WdSectionNewPage,
            "continuous" => ComInteropConstants.WdSectionContinuous,
            "even-page" or "evenpage" => ComInteropConstants.WdSectionEvenPage,
            "odd-page" or "oddpage" => ComInteropConstants.WdSectionOddPage,
            "new-column" or "newcolumn" or "column" => ComInteropConstants.WdSectionNewColumn,
            _ => throw new ArgumentException(
                $"Unknown section start '{startType}'. Use one of: next-page, continuous, even-page, "
                + "odd-page, new-column.",
                nameof(startType))
        };
    }

    /// <summary>
    /// Converts a <c>WdSectionStart</c> value to its friendly name.
    /// </summary>
    /// <param name="wdSectionStart">The Word section start constant.</param>
    /// <returns>The friendly section start name.</returns>
    public static string FromWdSectionStart(int wdSectionStart) => wdSectionStart switch
    {
        ComInteropConstants.WdSectionContinuous => "continuous",
        ComInteropConstants.WdSectionNewColumn => "new-column",
        ComInteropConstants.WdSectionNewPage => "next-page",
        ComInteropConstants.WdSectionEvenPage => "even-page",
        ComInteropConstants.WdSectionOddPage => "odd-page",
        _ => "other"
    };

    /// <summary>
    /// Converts a section start name to the <c>WdBreakType</c> used when inserting the break.
    /// </summary>
    /// <param name="startType">Same values as <see cref="ToWdSectionStart"/>, except new-column.</param>
    /// <returns>The Word break type constant.</returns>
    /// <exception cref="ArgumentException">The section start name is unknown here.</exception>
    public static int ToWdSectionBreak(string startType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(startType);

        return NormalizeName(startType) switch
        {
            "next-page" or "nextpage" or "page" => ComInteropConstants.WdSectionBreakNextPage,
            "continuous" => ComInteropConstants.WdSectionBreakContinuous,
            "even-page" or "evenpage" => ComInteropConstants.WdSectionBreakEvenPage,
            "odd-page" or "oddpage" => ComInteropConstants.WdSectionBreakOddPage,
            _ => throw new ArgumentException(
                $"Unknown section break '{startType}'. Use one of: next-page, continuous, even-page, odd-page.",
                nameof(startType))
        };
    }

    /// <summary>
    /// Converts a header or footer type name to the matching <c>WdHeaderFooterIndex</c> value.
    /// </summary>
    /// <param name="type">One of <c>primary</c>, <c>first-page</c> or <c>even-pages</c>.</param>
    /// <returns>The Word header/footer index constant.</returns>
    /// <exception cref="ArgumentException">The type name is unknown.</exception>
    public static int ToWdHeaderFooterIndex(string type)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(type);

        return NormalizeName(type) switch
        {
            "primary" or "default" or "main" => ComInteropConstants.WdHeaderFooterPrimary,
            "first-page" or "firstpage" or "first" => ComInteropConstants.WdHeaderFooterFirstPage,
            "even-pages" or "evenpages" or "even" => ComInteropConstants.WdHeaderFooterEvenPages,
            _ => throw new ArgumentException(
                $"Unknown header/footer type '{type}'. Use one of: primary, first-page, even-pages.",
                nameof(type))
        };
    }

    /// <summary>
    /// Converts a <c>WdHeaderFooterIndex</c> value to its friendly name.
    /// </summary>
    /// <param name="wdHeaderFooterIndex">The Word header/footer index constant.</param>
    /// <returns>The friendly type name.</returns>
    public static string FromWdHeaderFooterIndex(int wdHeaderFooterIndex) => wdHeaderFooterIndex switch
    {
        ComInteropConstants.WdHeaderFooterPrimary => "primary",
        ComInteropConstants.WdHeaderFooterFirstPage => "first-page",
        ComInteropConstants.WdHeaderFooterEvenPages => "even-pages",
        _ => "other"
    };

    /// <summary>
    /// Converts a style kind name to the matching <c>WdStyleType</c> value.
    /// </summary>
    /// <param name="styleType">One of <c>paragraph</c>, <c>character</c>, <c>table</c> or <c>list</c>.</param>
    /// <returns>The Word style type constant.</returns>
    /// <exception cref="ArgumentException">The style kind is unknown.</exception>
    public static int ToWdStyleType(string styleType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(styleType);

        return NormalizeName(styleType) switch
        {
            "paragraph" => ComInteropConstants.WdStyleTypeParagraph,
            "character" => ComInteropConstants.WdStyleTypeCharacter,
            "table" => ComInteropConstants.WdStyleTypeTable,
            "list" => ComInteropConstants.WdStyleTypeList,
            _ => throw new ArgumentException(
                $"Unknown style type '{styleType}'. Use one of: paragraph, character, table, list.",
                nameof(styleType))
        };
    }

    /// <summary>
    /// Converts a <c>WdStyleType</c> value to its friendly name.
    /// </summary>
    /// <param name="wdStyleType">The Word style type constant.</param>
    /// <returns>The friendly style kind name.</returns>
    public static string FromWdStyleType(int wdStyleType) => wdStyleType switch
    {
        ComInteropConstants.WdStyleTypeParagraph => "paragraph",
        ComInteropConstants.WdStyleTypeCharacter => "character",
        ComInteropConstants.WdStyleTypeTable => "table",
        ComInteropConstants.WdStyleTypeList => "list",
        _ => "other"
    };

    /// <summary>
    /// Converts a friendly list kind into the <c>WdListGalleryType</c> constant.
    /// </summary>
    /// <param name="listType">The list kind: bullet, number or outline-number.</param>
    /// <returns>The Word list gallery constant.</returns>
    /// <exception cref="ArgumentException">The kind is unknown.</exception>
    public static int ToWdListGallery(string listType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(listType);

        return NormalizeName(listType) switch
        {
            "bullet" or "bullets" => ComInteropConstants.WdBulletGallery,
            "number" or "numbered" or "numbering" => ComInteropConstants.WdNumberGallery,
            "outline-number" or "outline" => ComInteropConstants.WdOutlineNumberGallery,
            _ => throw new ArgumentException(
                $"Unknown list type '{listType}'. Use one of: bullet, number, outline-number.",
                nameof(listType))
        };
    }

    /// <summary>
    /// Converts a <c>WdListType</c> value to its friendly name.
    /// </summary>
    /// <param name="wdListType">The Word list type constant.</param>
    /// <returns>The friendly list kind name.</returns>
    public static string FromWdListType(int wdListType) => wdListType switch
    {
        ComInteropConstants.WdListNoNumbering => "none",
        ComInteropConstants.WdListBullet => "bullet",
        ComInteropConstants.WdListListNumOnly or ComInteropConstants.WdListSimpleNumbering => "number",
        ComInteropConstants.WdListOutlineNumbering or ComInteropConstants.WdListMixedNumbering => "outline-number",
        _ => "other"
    };

    /// <summary>
    /// Converts a <c>WdRevisionType</c> value to its friendly name.
    /// </summary>
    /// <param name="wdRevisionType">The Word revision type constant.</param>
    /// <returns>The friendly change kind name.</returns>
    public static string FromWdRevisionType(int wdRevisionType) => wdRevisionType switch
    {
        ComInteropConstants.WdNoRevision => "none",
        ComInteropConstants.WdRevisionInsert => "insert",
        ComInteropConstants.WdRevisionDelete => "delete",
        ComInteropConstants.WdRevisionReplace => "replace",
        ComInteropConstants.WdRevisionMovedFrom => "moved-from",
        ComInteropConstants.WdRevisionMovedTo => "moved-to",
        ComInteropConstants.WdRevisionProperty
            or ComInteropConstants.WdRevisionStyle
            or ComInteropConstants.WdRevisionParagraphProperty
            or ComInteropConstants.WdRevisionTableProperty
            or ComInteropConstants.WdRevisionSectionProperty
            or ComInteropConstants.WdRevisionStyleDefinition => "format",
        _ => "other"
    };

    /// <summary>
    /// Converts a <c>WdContentControlType</c> value to its friendly name.
    /// </summary>
    /// <param name="wdContentControlType">The Word content control type constant.</param>
    /// <returns>The friendly content control type name.</returns>
    public static string FromWdContentControlType(int wdContentControlType) => wdContentControlType switch
    {
        ComInteropConstants.WdContentControlRichText => "rich-text",
        ComInteropConstants.WdContentControlText => "text",
        ComInteropConstants.WdContentControlPicture => "picture",
        ComInteropConstants.WdContentControlComboBox => "combo-box",
        ComInteropConstants.WdContentControlDropdownList => "dropdown-list",
        ComInteropConstants.WdContentControlBuildingBlockGallery => "building-block-gallery",
        ComInteropConstants.WdContentControlDate => "date",
        ComInteropConstants.WdContentControlGroup => "group",
        ComInteropConstants.WdContentControlCheckBox => "checkbox",
        ComInteropConstants.WdContentControlRepeatingSection => "repeating-section",
        _ => "other"
    };

    /// <summary>
    /// Converts a content control type name to the matching <c>WdContentControlType</c> value.
    /// </summary>
    /// <param name="contentControlType">One of the names returned by <see cref="FromWdContentControlType"/>.</param>
    /// <returns>The Word content control type constant.</returns>
    /// <exception cref="ArgumentException">The type name is unknown.</exception>
    public static int ToWdContentControlType(string contentControlType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(contentControlType);

        return NormalizeName(contentControlType) switch
        {
            "rich-text" or "richtext" => ComInteropConstants.WdContentControlRichText,
            "text" or "plain-text" or "plaintext" => ComInteropConstants.WdContentControlText,
            "picture" or "image" => ComInteropConstants.WdContentControlPicture,
            "combo-box" or "combobox" => ComInteropConstants.WdContentControlComboBox,
            "dropdown-list" or "dropdownlist" or "dropdown" => ComInteropConstants.WdContentControlDropdownList,
            "building-block-gallery" or "buildingblockgallery" => ComInteropConstants.WdContentControlBuildingBlockGallery,
            "date" => ComInteropConstants.WdContentControlDate,
            "group" => ComInteropConstants.WdContentControlGroup,
            "checkbox" or "check-box" => ComInteropConstants.WdContentControlCheckBox,
            "repeating-section" or "repeatingsection" => ComInteropConstants.WdContentControlRepeatingSection,
            _ => throw new ArgumentException(
                $"Unknown content control type '{contentControlType}'. Use one of: rich-text, text, "
                + "picture, combo-box, dropdown-list, building-block-gallery, date, group, checkbox, "
                + "repeating-section.",
                nameof(contentControlType))
        };
    }

    /// <summary>Converts a break type name to <c>WdBreakType</c>.</summary>
    /// <param name="breakType">One of <c>page</c>, <c>column</c> or <c>line</c>.</param>
    /// <returns>The Word break constant.</returns>
    public static int ToWdBreakType(string breakType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(breakType);

        return NormalizeName(breakType) switch
        {
            "page" => ComInteropConstants.WdPageBreak,
            "column" => ComInteropConstants.WdColumnBreak,
            "line" => ComInteropConstants.WdLineBreak,
            _ => throw new ArgumentException(
                $"Unknown break type '{breakType}'. Use one of: page, column, line.", nameof(breakType))
        };
    }

    /// <summary>Converts a line spacing rule name to <c>WdLineSpacing</c>.</summary>
    /// <param name="rule">One of <c>single</c>, <c>1.5</c>, <c>double</c>, <c>at-least</c>, <c>exactly</c> or <c>multiple</c>.</param>
    /// <returns>The Word line spacing rule constant.</returns>
    public static int ToWdLineSpacingRule(string rule)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(rule);

        return NormalizeName(rule) switch
        {
            "single" => ComInteropConstants.WdLineSpaceSingle,
            "1.5" or "1pt5" or "one-and-half" => ComInteropConstants.WdLineSpace1pt5,
            "double" => ComInteropConstants.WdLineSpaceDouble,
            "at-least" or "atleast" => ComInteropConstants.WdLineSpaceAtLeast,
            "exactly" or "exact" => ComInteropConstants.WdLineSpaceExactly,
            "multiple" => ComInteropConstants.WdLineSpaceMultiple,
            _ => throw new ArgumentException(
                $"Unknown line spacing rule '{rule}'. Use one of: single, 1.5, double, at-least, exactly, multiple.",
                nameof(rule))
        };
    }

    /// <summary>Converts a tab alignment name to <c>WdTabAlignment</c>.</summary>
    /// <param name="alignment">One of <c>left</c>, <c>center</c>, <c>right</c>, <c>decimal</c> or <c>bar</c>.</param>
    /// <returns>The Word tab alignment constant.</returns>
    public static int ToWdTabAlignment(string alignment)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(alignment);

        return NormalizeName(alignment) switch
        {
            "left" => ComInteropConstants.WdAlignTabLeft,
            "center" or "centre" => ComInteropConstants.WdAlignTabCenter,
            "right" => ComInteropConstants.WdAlignTabRight,
            "decimal" => ComInteropConstants.WdAlignTabDecimal,
            "bar" => ComInteropConstants.WdAlignTabBar,
            _ => throw new ArgumentException(
                $"Unknown tab alignment '{alignment}'. Use one of: left, center, right, decimal, bar.",
                nameof(alignment))
        };
    }

    /// <summary>Converts a tab leader name to <c>WdTabLeader</c>.</summary>
    /// <param name="leader">One of <c>none</c>, <c>dots</c>, <c>dashes</c> or <c>lines</c>.</param>
    /// <returns>The Word tab leader constant.</returns>
    public static int ToWdTabLeader(string leader)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(leader);

        return NormalizeName(leader) switch
        {
            "none" or "spaces" => ComInteropConstants.WdTabLeaderSpaces,
            "dots" or "dot" => ComInteropConstants.WdTabLeaderDots,
            "dashes" or "dash" => ComInteropConstants.WdTabLeaderDashes,
            "lines" or "line" or "underscore" => ComInteropConstants.WdTabLeaderLines,
            _ => throw new ArgumentException(
                $"Unknown tab leader '{leader}'. Use one of: none, dots, dashes, lines.",
                nameof(leader))
        };
    }

    /// <summary>Converts a border style name to <c>WdLineStyle</c>.</summary>
    /// <param name="style">One of <c>none</c>, <c>single</c>, <c>dot</c>, <c>dash</c> or <c>double</c>.</param>
    /// <returns>The Word line style constant.</returns>
    public static int ToWdBorderStyle(string style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(style);

        return NormalizeName(style) switch
        {
            "none" => ComInteropConstants.WdLineStyleNone,
            "single" or "solid" => ComInteropConstants.WdLineStyleSingle,
            "dot" or "dotted" => ComInteropConstants.WdLineStyleDot,
            "dash" or "dashed" => ComInteropConstants.WdLineStyleDashSmallGap,
            "double" => ComInteropConstants.WdLineStyleDouble,
            _ => throw new ArgumentException(
                $"Unknown border style '{style}'. Use one of: none, single, dot, dash, double.",
                nameof(style))
        };
    }

    /// <summary>Converts a vertical cell alignment name to <c>WdCellVerticalAlignment</c>.</summary>
    /// <param name="alignment">One of <c>top</c>, <c>center</c> or <c>bottom</c>.</param>
    /// <returns>The Word vertical alignment constant.</returns>
    public static int ToWdCellVerticalAlignment(string alignment)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(alignment);

        return NormalizeName(alignment) switch
        {
            "top" => ComInteropConstants.WdCellAlignVerticalTop,
            "center" or "centre" or "middle" => ComInteropConstants.WdCellAlignVerticalCenter,
            "bottom" => ComInteropConstants.WdCellAlignVerticalBottom,
            _ => throw new ArgumentException(
                $"Unknown vertical alignment '{alignment}'. Use one of: top, center, bottom.",
                nameof(alignment))
        };
    }

    /// <summary>Converts a sort type name to <c>WdSortFieldType</c>.</summary>
    /// <param name="sortType">One of <c>text</c>, <c>number</c> or <c>date</c>.</param>
    /// <returns>The Word sort field type constant.</returns>
    public static int ToWdSortFieldType(string sortType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sortType);

        return NormalizeName(sortType) switch
        {
            "text" or "alphanumeric" => ComInteropConstants.WdSortFieldAlphanumeric,
            "number" or "numeric" => ComInteropConstants.WdSortFieldNumeric,
            "date" => ComInteropConstants.WdSortFieldDate,
            _ => throw new ArgumentException(
                $"Unknown sort type '{sortType}'. Use one of: text, number, date.",
                nameof(sortType))
        };
    }

    /// <summary>Converts a line numbering restart rule to <c>WdNumberingRule</c>.</summary>
    /// <param name="restart">One of <c>continuous</c>, <c>section</c> or <c>page</c>.</param>
    /// <returns>The Word numbering rule constant.</returns>
    public static int ToWdNumberingRule(string restart)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(restart);

        return NormalizeName(restart) switch
        {
            "continuous" => ComInteropConstants.WdRestartContinuous,
            "section" => ComInteropConstants.WdRestartSection,
            "page" => ComInteropConstants.WdRestartPage,
            _ => throw new ArgumentException(
                $"Unknown line numbering restart mode '{restart}'. Use one of: continuous, section, page.",
                nameof(restart))
        };
    }

    /// <summary>Converts a view type name to <c>WdViewType</c>.</summary>
    /// <param name="viewType">One of <c>print</c>, <c>web</c>, <c>outline</c>, <c>draft</c> or <c>read</c>.</param>
    /// <returns>The Word view type constant.</returns>
    public static int ToWdViewType(string viewType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(viewType);

        return NormalizeName(viewType) switch
        {
            "print" or "print-layout" => ComInteropConstants.WdPrintView,
            "web" or "web-layout" => ComInteropConstants.WdWebView,
            "outline" => ComInteropConstants.WdOutlineView,
            "draft" or "normal" => ComInteropConstants.WdNormalView,
            "read" or "reading" => ComInteropConstants.WdReadView,
            _ => throw new ArgumentException(
                $"Unknown view type '{viewType}'. Use one of: print, web, outline, draft, read.",
                nameof(viewType))
        };
    }

    /// <summary>Converts a <c>WdViewType</c> constant to its friendly name.</summary>
    /// <param name="wdViewType">The Word view type constant.</param>
    /// <returns>The friendly view type name.</returns>
    public static string FromWdViewType(int wdViewType) => wdViewType switch
    {
        ComInteropConstants.WdPrintView => "print",
        ComInteropConstants.WdWebView => "web",
        ComInteropConstants.WdOutlineView => "outline",
        ComInteropConstants.WdNormalView => "draft",
        ComInteropConstants.WdReadView => "read",
        _ => "other"
    };

    /// <summary>Converts a protection type name to <c>WdProtectionType</c>.</summary>
    /// <param name="protectionType">One of <c>read-only</c>, <c>comments</c>, <c>forms</c> or <c>revisions</c>.</param>
    /// <returns>The Word protection constant.</returns>
    public static int ToWdProtectionType(string protectionType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(protectionType);

        return NormalizeName(protectionType) switch
        {
            "read-only" or "readonly" or "reading" => ComInteropConstants.WdAllowOnlyReading,
            "comments" => ComInteropConstants.WdAllowOnlyComments,
            "forms" or "form-fields" => ComInteropConstants.WdAllowOnlyFormFields,
            "revisions" or "tracked-changes" => ComInteropConstants.WdAllowOnlyRevisions,
            _ => throw new ArgumentException(
                $"Unknown protection type '{protectionType}'. Use one of: read-only, comments, forms, revisions.",
                nameof(protectionType))
        };
    }

    /// <summary>Converts a <c>WdProtectionType</c> constant to its friendly name.</summary>
    /// <param name="wdProtectionType">The Word protection constant.</param>
    /// <returns>The friendly protection name.</returns>
    public static string FromWdProtectionType(int wdProtectionType) => wdProtectionType switch
    {
        ComInteropConstants.WdNoProtection => "none",
        ComInteropConstants.WdAllowOnlyReading => "read-only",
        ComInteropConstants.WdAllowOnlyComments => "comments",
        ComInteropConstants.WdAllowOnlyFormFields => "forms",
        ComInteropConstants.WdAllowOnlyRevisions => "revisions",
        _ => "other"
    };

    /// <summary>Converts a document inspection removal type name to <c>WdRemoveDocInfoType</c>.</summary>
    /// <param name="infoType">One of <c>comments</c>, <c>revisions</c>, <c>personal-info</c>, <c>properties</c>, <c>ink</c> or <c>all</c>.</param>
    /// <returns>The Word remove-document-info constant.</returns>
    public static int ToWdRemoveDocInfoType(string infoType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(infoType);

        return NormalizeName(infoType) switch
        {
            "comments" => ComInteropConstants.WdRdiComments,
            "revisions" => ComInteropConstants.WdRdiRevisions,
            "personal-info" or "personalinfo" => ComInteropConstants.WdRdiPersonalInfo,
            "properties" or "document-properties" => ComInteropConstants.WdRdiDocumentProperties,
            "ink" or "ink-annotations" => ComInteropConstants.WdRdiInkAnnotations,
            "all" => ComInteropConstants.WdRdiAll,
            _ => throw new ArgumentException(
                $"Unknown inspection removal type '{infoType}'. Use one of: comments, revisions, personal-info, properties, ink, all.",
                nameof(infoType))
        };
    }

    /// <summary>Converts a BCP-47 language tag or name to a Word <c>WdLanguageID</c>.</summary>
    /// <param name="language">Language tag such as <c>de-DE</c>, <c>en-US</c>, <c>en-GB</c>, <c>fr-FR</c> or numeric LCID.</param>
    /// <returns>The Word language identifier.</returns>
    public static int ToWdLanguageId(string language)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(language);

        if (int.TryParse(language.Trim(), System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int numeric) && numeric > 0)
        {
            return numeric;
        }

        return NormalizeName(language) switch
        {
            "de" or "de-de" or "german" => 1031,
            "de-at" => 3079,
            "de-ch" => 2055,
            "en" or "en-us" or "english" => 1033,
            "en-gb" or "en-uk" => 2057,
            "fr" or "fr-fr" or "french" => 1036,
            "es" or "es-es" or "spanish" => 3082,
            "it" or "it-it" or "italian" => 1040,
            "nl" or "nl-nl" or "dutch" => 1043,
            "pt" or "pt-pt" or "portuguese" => 2070,
            "pt-br" => 1046,
            "ja" or "ja-jp" or "japanese" => 1041,
            "zh-cn" or "chinese" => 2052,
            _ => System.Globalization.CultureInfo.GetCultureInfo(language.Trim()).LCID
        };
    }

    /// <summary>Converts a cross-reference type name to <c>WdReferenceType</c>.</summary>
    /// <param name="referenceType">One of <c>heading</c>, <c>bookmark</c>, <c>footnote</c>, <c>endnote</c> or <c>numbered-item</c>.</param>
    /// <returns>The Word reference type constant.</returns>
    public static int ToWdReferenceType(string referenceType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(referenceType);

        return NormalizeName(referenceType) switch
        {
            "numbered-item" or "numbered" => ComInteropConstants.WdRefTypeNumberedItem,
            "heading" => ComInteropConstants.WdRefTypeHeading,
            "bookmark" => ComInteropConstants.WdRefTypeBookmark,
            "footnote" => ComInteropConstants.WdRefTypeFootnote,
            "endnote" => ComInteropConstants.WdRefTypeEndnote,
            _ => throw new ArgumentException(
                $"Unknown reference type '{referenceType}'. Use one of: heading, bookmark, footnote, endnote, numbered-item.",
                nameof(referenceType))
        };
    }

    /// <summary>Converts a cross-reference kind name to <c>WdReferenceKind</c>.</summary>
    /// <param name="referenceKind">One of <c>text</c>, <c>page-number</c>, <c>number</c>, <c>caption</c> or <c>above-below</c>.</param>
    /// <returns>The Word reference kind constant.</returns>
    public static int ToWdReferenceKind(string referenceKind)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(referenceKind);

        return NormalizeName(referenceKind) switch
        {
            "text" or "content" => ComInteropConstants.WdRefKindContentText,
            "page-number" or "page" => ComInteropConstants.WdRefKindPageNumber,
            "number" or "full-number" => ComInteropConstants.WdRefKindNumberFullContext,
            "caption" => ComInteropConstants.WdRefKindEntireCaption,
            "above-below" or "position" => ComInteropConstants.WdRefKindPosition,
            _ => throw new ArgumentException(
                $"Unknown reference kind '{referenceKind}'. Use one of: text, page-number, number, caption, above-below.",
                nameof(referenceKind))
        };
    }

    /// <summary>Converts an index heading separator name to <c>WdHeadingSeparator</c>.</summary>
    /// <param name="separator">One of <c>none</c>, <c>blank-line</c> or <c>letter</c>.</param>
    /// <returns>The Word heading separator constant.</returns>
    public static int ToWdHeadingSeparator(string separator)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(separator);

        return NormalizeName(separator) switch
        {
            "none" => ComInteropConstants.WdHeadingSeparatorNone,
            "blank-line" or "blankline" => ComInteropConstants.WdHeadingSeparatorBlankLine,
            "letter" => ComInteropConstants.WdHeadingSeparatorLetter,
            _ => throw new ArgumentException(
                $"Unknown heading separator '{separator}'. Use one of: none, blank-line, letter.",
                nameof(separator))
        };
    }

    /// <summary>Converts a shape type name to <c>MsoAutoShapeType</c>.</summary>
    /// <param name="shapeType">One of <c>rectangle</c>, <c>rounded-rectangle</c>, <c>oval</c>, <c>diamond</c>, <c>arrow-right</c>, <c>arrow-left</c>, <c>arrow-up</c>, <c>arrow-down</c> or <c>callout</c>.</param>
    /// <returns>The Office AutoShape constant.</returns>
    public static int ToMsoAutoShapeType(string shapeType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(shapeType);

        return NormalizeName(shapeType) switch
        {
            "rectangle" or "rect" => ComInteropConstants.MsoShapeRectangle,
            "rounded-rectangle" or "rounded" => ComInteropConstants.MsoShapeRoundedRectangle,
            "oval" or "circle" or "ellipse" => ComInteropConstants.MsoShapeOval,
            "diamond" => ComInteropConstants.MsoShapeDiamond,
            "arrow-right" or "right-arrow" => ComInteropConstants.MsoShapeRightArrow,
            "arrow-left" or "left-arrow" => ComInteropConstants.MsoShapeLeftArrow,
            "arrow-up" or "up-arrow" => ComInteropConstants.MsoShapeUpArrow,
            "arrow-down" or "down-arrow" => ComInteropConstants.MsoShapeDownArrow,
            "callout" => ComInteropConstants.MsoShapeRectangularCallout,
            _ => throw new ArgumentException(
                $"Unknown shape type '{shapeType}'. Use one of: rectangle, rounded-rectangle, oval, diamond, arrow-right, arrow-left, arrow-up, arrow-down, callout.",
                nameof(shapeType))
        };
    }

    /// <summary>Converts a chart type name to <c>XlChartType</c>.</summary>
    /// <param name="chartType">One of <c>column</c>, <c>bar</c>, <c>line</c>, <c>pie</c>, <c>area</c> or <c>scatter</c>.</param>
    /// <returns>The Office chart type constant.</returns>
    public static int ToXlChartType(string chartType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(chartType);

        return NormalizeName(chartType) switch
        {
            "column" => ComInteropConstants.XlChartColumnClustered,
            "bar" => ComInteropConstants.XlChartBarClustered,
            "line" => ComInteropConstants.XlChartLine,
            "pie" => ComInteropConstants.XlChartPie,
            "area" => ComInteropConstants.XlChartArea,
            "scatter" => ComInteropConstants.XlChartScatter,
            _ => throw new ArgumentException(
                $"Unknown chart type '{chartType}'. Use one of: column, bar, line, pie, area, scatter.",
                nameof(chartType))
        };
    }

    /// <summary>Converts a building block gallery name to <c>WdBuildingBlockTypes</c>.</summary>
    /// <param name="gallery">One of <c>quick-parts</c>, <c>cover-page</c>, <c>headers</c>, <c>footers</c>, <c>auto-text</c>, <c>watermarks</c>, <c>text-box</c> or <c>tables</c>.</param>
    /// <returns>The Word building block gallery constant.</returns>
    public static int ToWdBuildingBlockType(string gallery)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(gallery);

        return NormalizeName(gallery) switch
        {
            "quick-parts" or "quickparts" => ComInteropConstants.WdTypeQuickParts,
            "cover-page" or "coverpage" or "cover-pages" => ComInteropConstants.WdTypeCoverPage,
            "headers" or "header" => ComInteropConstants.WdTypeHeaders,
            "footers" or "footer" => ComInteropConstants.WdTypeFooters,
            "auto-text" or "autotext" => ComInteropConstants.WdTypeAutoText,
            "watermarks" or "watermark" => ComInteropConstants.WdTypeWatermarks,
            "text-box" or "textbox" or "text-boxes" => ComInteropConstants.WdTypeTextBox,
            "tables" or "table" => ComInteropConstants.WdTypeTables,
            _ => throw new ArgumentException(
                $"Unknown building block gallery '{gallery}'. Use one of: quick-parts, cover-page, headers, footers, auto-text, watermarks, text-box, tables.",
                nameof(gallery))
        };
    }

    /// <summary>Converts a VBA module type name to <c>vbext_ComponentType</c>.</summary>
    /// <param name="moduleType">Either <c>standard</c> or <c>class</c>.</param>
    /// <returns>The VBA component type constant.</returns>
    public static int ToVbaModuleType(string moduleType)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(moduleType);

        return NormalizeName(moduleType) switch
        {
            "standard" or "module" => ComInteropConstants.VbextStdModule,
            "class" or "class-module" => ComInteropConstants.VbextClassModule,
            _ => throw new ArgumentException(
                $"Unknown VBA module type '{moduleType}'. Use standard or class.",
                nameof(moduleType))
        };
    }

    private static string NormalizeName(string value)
        => value.Trim().ToLowerInvariant().Replace('_', '-').Replace(" ", string.Empty, StringComparison.Ordinal);
}
