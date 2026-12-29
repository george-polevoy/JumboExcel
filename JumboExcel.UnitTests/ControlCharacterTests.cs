using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using JumboExcel.Structure;
using NUnit.Framework;

namespace JumboExcel;

/// <summary>Verifies SpreadsheetML escaping of characters which XML 1.0 cannot represent.</summary>
/// <remarks>ECMA-376, Part 1, 22.9.2.19 (ST_Xstring). Inspects serialized XML independently of the reader.</remarks>
public class ControlCharacterTests
{
    /// <summary>Spreadsheet namespace for cell and text inspection.</summary>
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

    /// <summary>Builds an in-memory workbook with a single string cell.</summary>
    private static MemoryStream Write(string text, bool shared)
    {
        var cell = shared ? (CellElement)new SharedString(text) : new InlineString(text);
        var data = new MemoryStream();
        OpenXmlBuilder.Write(data, new[] { new Worksheet("Control", null, new Row(cell)) });
        data.Position = 0;
        return data;
    }

    /// <summary>Builds a workbook over a hand-authored worksheet body.</summary>
    private static MemoryStream WithXml(string rows)
    {
        var data = new MemoryStream();
        OpenXmlBuilder.Write(data, new[] { new Worksheet("Control", null, new Row()) });
        using (var zip = new ZipArchive(data, ZipArchiveMode.Update, true))
        {
            const string path = "xl/worksheets/sheet1.xml";
            zip.GetEntry(path).Delete();
            using (var writer = new StreamWriter(zip.CreateEntry(path).Open()))
                writer.Write($"<worksheet xmlns='{Main}'><sheetData>{rows}</sheetData></worksheet>");
        }
        data.Position = 0;
        return data;
    }

    /// <summary>Reads back the only cell's text.</summary>
    private static string ReadBack(Stream data)
    {
        var cell = OpenXmlParser.Read(data).SelectMany(sheet => sheet.RowsLevelElements.Cast<Row>())
            .SelectMany(row => row.Cells).Single();
        return cell is SharedString shared ? shared.Value : ((InlineString)cell).Value;
    }

    /// <summary>Returns the single text element of a part as XML sees it.</summary>
    private static string StoredText(Stream data, string path)
    {
        using var archive = new ZipArchive(data, ZipArchiveMode.Read, true);
        using var xml = archive.GetEntry(path).Open();
        return XDocument.Load(xml).Descendants(Main + "t").Single().Value;
    }

    /// <summary>XML 1.0 forbids most control characters, so both string kinds must survive them.</summary>
    [TestCase("\u0000", false)]
    [TestCase("\u000B", false)]
    [TestCase("\u001F", false)]
    [TestCase("A\u0000B\u000BC\u001FD", false)]
    [TestCase(" \u0000 ", false)]
    [TestCase("\u0000", true)]
    [TestCase("\u000B", true)]
    [TestCase("\u001F", true)]
    [TestCase("A\u0000B\u000BC\u001FD", true)]
    [TestCase(" \u0000 ", true)]
    public void ControlCharactersRoundTrip(string text, bool shared)
    {
        using var data = Write(text, shared);
        Assert.AreEqual(text, ReadBack(data));
    }

    /// <summary>Requires the standard escape rather than raw characters, deletion or substitution.</summary>
    [Test]
    public void InvalidCharactersAreStoredAsStandardEscapes()
    {
        var data = new MemoryStream();
        OpenXmlBuilder.Write(data, new[]
        {
            new Worksheet("Control", null, new Row(new InlineString("\u0000"), new SharedString("\u001F")))
        });
        data.Position = 0;
        Assert.AreEqual("_x0000_", StoredText(data, "xl/worksheets/sheet1.xml"));
        Assert.AreEqual("_x001F_", StoredText(data, "xl/sharedStrings.xml"));
    }

    /// <summary>Text which merely looks like an escape stays literal through a write and read cycle.</summary>
    [TestCase("_x0041_", false)]
    [TestCase("_x0000_", false)]
    [TestCase("_x005F_", false)]
    [TestCase("_x005F_x0041_", false)]
    [TestCase("plain _x0041_ text", false)]
    [TestCase("_x0041_", true)]
    [TestCase("_x0000_", true)]
    [TestCase("_x005F_", true)]
    [TestCase("_x005F_x0041_", true)]
    [TestCase("plain _x0041_ text", true)]
    public void LiteralEscapeSequencesRoundTrip(string text, bool shared)
    {
        using var data = Write(text, shared);
        Assert.AreEqual(text, ReadBack(data));
    }

    /// <summary>Protects the leading underscore of a literal sequence with the standard HTML-ish escape.</summary>
    [Test]
    public void LiteralEscapeSequenceIsStoredEscaped()
    {
        using var data = Write("_x0041_", false);
        Assert.AreEqual("_x005F_x0041_", StoredText(data, "xl/worksheets/sheet1.xml"));
    }

    /// <summary>Decodes the standard escapes found in files produced by other spreadsheet tools.</summary>
    [Test]
    public void ExternalEscapeSequencesAreDecoded()
    {
        using var data = WithXml("<row><c t='inlineStr'><is><t>_x000B__x0041_</t></is></c></row>");
        Assert.AreEqual("\u000BA", ReadBack(data));
    }
}
