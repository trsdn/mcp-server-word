using WordMcp.Core.Commands.Document;
using WordMcp.Core.Commands.Field;
using WordMcp.Core.Commands.Macro;
using WordMcp.Core.Commands.MailMerge;
using WordMcp.Core.Commands.Paragraph;
using WordMcp.Core.Commands.Review;
using WordMcp.Core.Commands.Section;
using WordMcp.Core.Commands.Shape;
using WordMcp.Core.Commands.Table;
using WordMcp.Core.Commands.Template;
using WordMcp.Core.Commands.Text;
using Xunit;

namespace WordMcp.Core.Tests;

public class ExtendedCommandsValidationTests
{
    private static readonly ThrowingBatch _batch = new();

    [Fact]
    public void Table_MergeCells_ValidatesBoundsAndReachesBatch()
    {
        var sut = new TableCommands();
        Assert.Throws<ArgumentException>(() => sut.MergeCells(_batch, 1, 1, 1, 1, 1));
        Assert.Throws<ArgumentOutOfRangeException>(() => sut.MergeCells(_batch, 1, 2, 1, 1, 2));
        Assert.Throws<NotSupportedException>(() => sut.MergeCells(_batch, 1, 1, 1, 1, 2));
    }

    [Fact]
    public void Table_FormatCell_RequiresAtLeastOnePropertyAndValidHexColor()
    {
        var sut = new TableCommands();
        Assert.Throws<ArgumentException>(() => sut.FormatCell(_batch, 1, 1, 1));
        Assert.Throws<ArgumentException>(() => sut.FormatCell(_batch, 1, 1, 1, shadingColor: "not-hex"));
        Assert.Throws<NotSupportedException>(() =>
            sut.FormatCell(_batch, 1, 1, 1, endColumn: 3, shadingColor: "#E8F1FA", borderStyle: "single"));
    }

    [Fact]
    public void Paragraph_FormatAndTabs_ValidateBeforeBatch()
    {
        var sut = new ParagraphCommands();
        Assert.Throws<ArgumentException>(() => sut.Format(_batch, 1));
        Assert.Throws<ArgumentOutOfRangeException>(() => sut.Format(_batch, 1, spaceBefore: -1));
        Assert.Throws<NotSupportedException>(() => sut.Format(_batch, 1, spaceAfter: 6, keepWithNext: true));

        Assert.Throws<ArgumentException>(() => sut.SetTabs(_batch, 1, []));
        Assert.Throws<ArgumentOutOfRangeException>(() => sut.SetTabs(_batch, 1, [-10]));
        Assert.Throws<NotSupportedException>(() => sut.SetTabs(_batch, 1, [72, 144], "right", "dots"));

        Assert.Throws<ArgumentException>(() => sut.InsertBreak(_batch, breakType: "bogus"));
        Assert.Throws<NotSupportedException>(() => sut.InsertBreak(_batch, 1, "page"));
    }

    [Fact]
    public void Section_SetLayout_ValidatesBeforeBatch()
    {
        var sut = new SectionCommands();
        Assert.Throws<ArgumentException>(() => sut.SetLayout(_batch));
        Assert.Throws<ArgumentOutOfRangeException>(() => sut.SetLayout(_batch, columns: 0));
        Assert.Throws<ArgumentException>(() => sut.SetLayout(_batch, lineNumberRestart: "invalid"));
        Assert.Throws<NotSupportedException>(() =>
            sut.SetLayout(_batch, columns: 2, lineNumbering: true, autoHyphenation: true));
    }

    [Fact]
    public void Text_FindAndReplace_AllowEmptySearchTextWhenFormatFilterIsGiven()
    {
        var sut = new TextCommands();
        Assert.Throws<ArgumentException>(() => sut.Find(_batch, ""));
        Assert.Throws<NotSupportedException>(() => sut.Find(_batch, "", findBold: true));
        Assert.Throws<NotSupportedException>(() =>
            sut.Replace(_batch, "[0-9]{4}", "YEAR", matchWildcards: true, replaceBold: true));
    }

    [Fact]
    public void Field_References_ValidateBeforeBatch()
    {
        var sut = new FieldCommands();
        Assert.Throws<ArgumentException>(() => sut.InsertCrossReference(_batch, "heading", "not-a-number"));
        Assert.Throws<NotSupportedException>(() => sut.InsertCrossReference(_batch, "bookmark", "MyMark", "page-number"));
        Assert.Throws<NotSupportedException>(() => sut.InsertTableOfFigures(_batch, "Figure"));
        Assert.Throws<NotSupportedException>(() => sut.InsertBibliography(_batch, style: "APA"));
        Assert.Throws<NotSupportedException>(() => sut.InsertIndex(_batch, columns: 2, headingSeparator: "letter"));
    }

    [Fact]
    public void Document_View_ValidatesZoomAndViewType()
    {
        var sut = new DocumentCommands();
        Assert.Throws<ArgumentException>(() => sut.SetView(_batch));
        Assert.Throws<ArgumentOutOfRangeException>(() => sut.SetView(_batch, zoomPercent: 5));
        Assert.Throws<ArgumentException>(() => sut.SetView(_batch, viewType: "invalid"));
        Assert.Throws<NotSupportedException>(() => sut.SetView(_batch, viewType: "print", zoomPercent: 120));
    }

    [Fact]
    public void Shape_ValidatesDimensionsChartJsonAndWatermark()
    {
        var sut = new ShapeCommands();
        Assert.Throws<ArgumentException>(() => sut.SetWatermark(_batch, "DRAFT", color: "bad"));
        Assert.Throws<NotSupportedException>(() => sut.SetWatermark(_batch, "DRAFT"));
        Assert.Throws<ArgumentOutOfRangeException>(() => sut.AddTextBox(_batch, "hi", 10, 10, 0, 50));
        Assert.Throws<ArgumentException>(() => sut.AddChart(_batch, "column", ["Q1"], ["S1"], "not-json"));
        Assert.Throws<ArgumentException>(() => sut.AddChart(_batch, "column", ["Q1"], ["S1", "S2"], "[[1]]"));
        Assert.Throws<NotSupportedException>(() => sut.AddChart(_batch, "column", ["Q1"], ["S1"], "[[10]]", "Sales"));
    }

    [Fact]
    public void Template_MailMerge_Review_Macro_ValidateBeforeBatch()
    {
        var tpl = new TemplateCommands();
        Assert.Throws<FileNotFoundException>(() => tpl.Apply(_batch, @"C:\nonexistent-template-xyz.dotx"));
        Assert.Throws<ArgumentException>(() => tpl.ListBuildingBlocks(_batch, gallery: "unknown"));
        Assert.Throws<NotSupportedException>(() => tpl.ListBuildingBlocks(_batch, gallery: "cover-page"));

        var mm = new MailMergeCommands();
        Assert.Throws<FileNotFoundException>(() => mm.SetDataSource(_batch, @"C:\nonexistent-data-xyz.csv"));
        Assert.Throws<NotSupportedException>(() => mm.InsertField(_batch, "FirstName"));

        var rev = new ReviewCommands();
        Assert.Throws<ArgumentException>(() => rev.Protect(_batch, "unknown"));
        Assert.Throws<NotSupportedException>(() => rev.Protect(_batch, "read-only"));
        Assert.Throws<ArgumentException>(() => rev.Inspect(_batch, ["unknown"]));
        Assert.Throws<NotSupportedException>(() => rev.Inspect(_batch, ["comments", "personal-info"]));
        Assert.Throws<NotSupportedException>(() => rev.SetLanguage(_batch, "de-DE"));

        var mac = new MacroCommands();
        Assert.Throws<ArgumentException>(() => mac.ImportModule(_batch, "M1", "Sub Test()\nEnd Sub", "bogus"));
        Assert.Throws<NotSupportedException>(() => mac.ImportModule(_batch, "M1", "Sub Test()\nEnd Sub", "standard"));
        Assert.Throws<NotSupportedException>(() => mac.ListAddIns(_batch));
    }
}
