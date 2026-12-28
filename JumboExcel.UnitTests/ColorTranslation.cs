using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using JumboExcel.Structure;
using JumboExcel.Styling;
using NUnit.Framework;
using Font = JumboExcel.Styling.Font;

namespace JumboExcel;

public class ColorTranslation
{
    /// <summary>Checks channel order and leading zeroes in opaque ARGB colors.</summary>
    [TestCase(0, 0, 0, "FF000000")]
    [TestCase(0, 0, 1, "FF000001")]
    [TestCase(0, 0, 255, "FF0000FF")]
    [TestCase(0, 1, 0, "FF000100")]
    [TestCase(0, 255, 0, "FF00FF00")]
    [TestCase(1, 0, 0, "FF010000")]
    [TestCase(255, 0, 0, "FFFF0000")]
    [TestCase(15, 15, 15, "FF0F0F0F")]
    [TestCase(255, 255, 255, "FFFFFFFF")]
    public void RgbToHex(int r, int g, int b, string expected)
    {
        Assert.AreEqual(expected, OpenXmlBuilder.ToHexColor(Color.FromArgb(255, r, g, b)));
    }

    /// <summary>Checks the four-byte ST_UnsignedIntHex representation in the actual stylesheet.</summary>
    [Test]
    public void FontAndFillColorsKeepAllFourBytesWhenCopied()
    {
        var font = new Font("Calibri", 11, Color.FromArgb(128, 1, 2, 3), FontSlope.NORMAL, FontWeight.NORMAL);
        var style = new StringStyle(font, fillColor: Color.FromArgb(0, 4, 5, 6));
        using var input = new MemoryStream();
        using var copy = new MemoryStream();
        OpenXmlBuilder.Write(input, new[] { new Worksheet("Colors", null, new Row(new SharedString("A", style))) });
        OpenXmlBuilder.Write(copy, OpenXmlParser.Read(input));
        foreach (var book in new[] { input, copy })
        {
            using var archive = new ZipArchive(book, ZipArchiveMode.Read);
            using var stream = archive.GetEntry("xl/styles.xml").Open();
            var colors = XDocument.Load(stream).Descendants().Attributes("rgb").Select(a => a.Value);
            CollectionAssert.AreEqual(new[] { "FF000000", "80010203", "00040506" }, colors);
        }
    }

    /// <summary>Legacy RGB output remains readable and acquires an opaque alpha channel.</summary>
    [Test]
    public void LegacyRgbColorsRemainOpaque()
    {
        var styles = new DocumentFormat.OpenXml.Spreadsheet.Stylesheet(
            new DocumentFormat.OpenXml.Spreadsheet.Fonts(new DocumentFormat.OpenXml.Spreadsheet.Font(),
                new DocumentFormat.OpenXml.Spreadsheet.Font(new DocumentFormat.OpenXml.Spreadsheet.Color { Rgb = "123456" })),
            new DocumentFormat.OpenXml.Spreadsheet.CellFormats(new DocumentFormat.OpenXml.Spreadsheet.CellFormat { FontId = 1 }));
        var table = new Reading.StyleTable(styles);
        Assert.AreEqual(Color.FromArgb(255, 0x12, 0x34, 0x56), table[0].Text.cellStyle.Font.Color);
    }
}
