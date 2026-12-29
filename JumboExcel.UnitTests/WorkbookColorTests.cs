using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using JumboExcel.Reading;
using JumboExcel.Structure;
using NUnit.Framework;
using A = DocumentFormat.OpenXml.Drawing;
using S = DocumentFormat.OpenXml.Spreadsheet;

namespace JumboExcel;

/// <summary>Checks color resolution for the font and solid fill supported by the writer.</summary>
/// <remarks>README, Cell colors. Expected values are independent of the writer's palette.</remarks>
public class WorkbookColorTests
{
    /// <summary>Checks palette boundaries, repeated entries and reserved system indices.</summary>
    [TestCase(0, "FF000000")]
    [TestCase(9, "FFFFFFFF")]
    [TestCase(22, "FFC0C0C0")]
    [TestCase(42, "FFCCFFCC")]
    [TestCase(47, "FFFFCC99")]
    [TestCase(63, "FF333333")]
    [TestCase(64, "FF000000")]
    [TestCase(65, "FFFFFFFF")]
    public void StandardPaletteResolvesByIndex(int index, string expected)
    {
        var colors = new WorkbookColors(null, null);
        var color = colors.Resolve(new S.ForegroundColor { Indexed = (uint)index });
        Assert.AreEqual(expected, OpenXmlBuilder.ToHexColor(color.Value));
    }

    /// <summary>Checks a custom palette entry on the first font and a solid fill without a foreground.</summary>
    [Test]
    public void CustomPaletteOverridesDefaultWithoutCreatingAMissingFill()
    {
        var styles = new S.Stylesheet(
            new S.Fonts(new S.Font(new S.Color { Indexed = 0 })),
            new S.Fills(new S.Fill(new S.PatternFill { PatternType = S.PatternValues.Solid })),
            new S.CellFormats(new S.CellFormat()),
            new S.Colors(new S.IndexedColors(new S.RgbColor { Rgb = "80123456" })));
        var style = new StyleTable(styles)[0].Text.cellStyle;
        Assert.AreEqual("80123456", OpenXmlBuilder.ToHexColor(style.Font.Color));
        Assert.IsNull(style.FillColor);
    }

    /// <summary>Checks HLS lightness for saturated and achromatic colors without changing alpha.</summary>
    [TestCase("804F81BD", 0.39997558519241921, "8095B3D7")]
    [TestCase("804F81BD", -0.249977111117893, "80376092")]
    [TestCase("00FFFFFF", -0.25, "00BFBFBF")]
    [TestCase("000000", 0.5, "FF808080")]
    [TestCase("123456", 1, "FFFFFFFF")]
    [TestCase("123456", -1, "FF000000")]
    public void TintChangesLuminance(string rgb, double tint, string expected)
    {
        var colors = new WorkbookColors(null, null);
        var actual = colors.Resolve(new S.Color { Rgb = rgb, Tint = tint });
        Assert.AreEqual(expected, OpenXmlBuilder.ToHexColor(actual.Value));
    }

    /// <summary>Copies a workbook with nonstandard theme slots through the public streaming API.</summary>
    /// <remarks>README, Cell colors. XML order is dark then light, spreadsheet indices start with light.</remarks>
    [Test]
    public void ThemeFontAndFillBecomeExplicitColorsInTheCopy()
    {
        using var input = new MemoryStream();
        OpenXmlBuilder.Write(input, new[] { new Worksheet("Theme", null, new Row(new InlineString("Text"))) });
        using (var document = SpreadsheetDocument.Open(input, true))
        {
            var workbook = document.WorkbookPart;
            var theme = workbook.AddNewPart<ThemePart>();
            theme.Theme = new A.Theme(new A.ThemeElements(new A.ColorScheme(
                new A.Dark1Color(new A.SystemColor { LastColor = "102030" }),
                new A.Light1Color(new A.RgbColorModelHex { Val = "EEDDCC" }),
                new A.Accent1Color(new A.RgbColorModelHex { Val = "4F81BD" }))));
            var styles = workbook.WorkbookStylesPart.Stylesheet;
            styles.Fonts = new S.Fonts(new S.Font(new S.Color { Theme = 1 }));
            styles.Fills = new S.Fills(new S.Fill(new S.PatternFill(
                new S.ForegroundColor { Theme = 4, Tint = 0.39997558519241921 }) { PatternType = S.PatternValues.Solid }));
            var colors = new WorkbookColors(null, theme);
            Assert.AreEqual("FFEEDDCC", OpenXmlBuilder.ToHexColor(colors.Resolve(new S.Color { Theme = 0 }).Value));
        }
        input.Position = 0;
        using var output = new MemoryStream();
        OpenXmlBuilder.Write(output, OpenXmlParser.Read(input));
        using var copy = SpreadsheetDocument.Open(output, false);
        var result = copy.WorkbookPart.WorkbookStylesPart.Stylesheet;
        Assert.AreEqual("FF102030", result.Fonts.Elements<S.Font>().Last().Color.Rgb.Value);
        Assert.AreEqual("FF95B3D7", result.Fills.Elements<S.Fill>().Last().PatternFill.ForegroundColor.Rgb.Value);
    }

    /// <summary>Rejects invalid references and malformed colors instead of silently substituting black.</summary>
    /// <remarks>README, Cell colors. A missing theme has no concrete value to copy.</remarks>
    [Test]
    public void InvalidOrUnknownColorsAreDiagnosed()
    {
        var colors = new WorkbookColors(null, null);
        Assert.Throws<InvalidDataException>(() => colors.Resolve(new S.ForegroundColor { Rgb = "FED+" }));
        Assert.Throws<InvalidDataException>(() => colors.Resolve(new S.Color { Indexed = 66 }));
        Assert.Throws<InvalidDataException>(() => colors.Resolve(new S.Color { Theme = 12 }));
        Assert.Throws<InvalidDataException>(() => colors.Resolve(new S.Color
            { Indexed = new DocumentFormat.OpenXml.UInt32Value { InnerText = "-1" } }));
        Assert.Throws<InvalidDataException>(() => colors.Resolve(new S.Color
            { Auto = true, Tint = new DocumentFormat.OpenXml.DoubleValue { InnerText = "invalid" } }));
        Assert.Throws<InvalidDataException>(() => colors.Resolve(new S.Color { Auto = true, Tint = -1.1 }));
        Assert.Throws<NotSupportedException>(() => colors.Resolve(new S.Color { Theme = 4 }));
    }
}
