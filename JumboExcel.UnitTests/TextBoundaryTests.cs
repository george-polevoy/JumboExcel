using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using JumboExcel.Structure;
using NUnit.Framework;

namespace JumboExcel;

/// <summary>Verifies text boundaries in both SpreadsheetML string representations.</summary>
/// <remarks>README, Text boundaries. Inspect serialized XML independently of the reader.</remarks>
public class TextBoundaryTests
{
    /// <summary>Checks wrapping spaces, XML control whitespace and ordinary interior spaces.</summary>
    /// <remarks>Alternating values also check that the reusable inline text element never leaks attributes.</remarks>
    [TestCase("xl/sharedStrings.xml", true)]
    [TestCase("xl/worksheets/sheet1.xml", false)]
    public void OnlyBoundaryWhitespaceRequestsPreservation(string path, bool shared)
    {
        var values = new[] { " left", "middle space", "right ", "plain", "\t", "\nnext", "last\r", " ", "", "\u00a0" };
        var cells = values.Select(text => shared ? (CellElement)new SharedString(text) : new InlineString(text));
        using var stream = new MemoryStream();
        OpenXmlBuilder.Write(stream, new[] { new Worksheet("Text", null, new Row(cells)) });
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        using var xml = archive.GetEntry(path).Open();
        var root = XDocument.Load(xml, LoadOptions.PreserveWhitespace);
        var textElements = root.Descendants().Where(x => x.Name.LocalName == "t").ToList();
        var flags = textElements.Select(t => (string)t.Attribute(XNamespace.Xml + "space"));
        CollectionAssert.AreEqual(new[] { "preserve", null, "preserve", null, "preserve",
            "preserve", "preserve", "preserve", null, null }, flags);
        Assert.AreEqual(6, root.Descendants().Attributes(XNamespace.Xml + "space").Count());
        Assert.AreEqual(" left", textElements.First().Value);
        Assert.AreEqual("right ", textElements[2].Value);
    }
}
