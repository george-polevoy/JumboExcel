using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using NUnit.Framework;

namespace JumboExcel
{
    /// <summary>Checks the reader and writer together using the real demo workbook without launching Excel.</summary>
    public class WorkbookCopyTests
    {
        /// <summary>Compares sheet order, values, formatting, outlines, merges and string tables through raw XML.</summary>
        [Test]
        public void CopyPreservesTheContentsOfAllStyleExamples()
        {
            using var source = new MemoryStream();
            using var copy = new MemoryStream();
            OpenXmlBuilder.Write(source, new StyleTests().CreateStyleExamples());
            OpenXmlBuilder.Write(copy, OpenXmlParser.Read(source));

            using var expected = new ZipArchive(source, ZipArchiveMode.Read);
            using var actual = new ZipArchive(copy, ZipArchiveMode.Read);
            var paths = expected.Entries.Select(e => e.FullName).Where(p => p.StartsWith("xl/") && p.EndsWith(".xml"));
            CollectionAssert.AreEquivalent(paths, actual.Entries.Select(e => e.FullName)
                .Where(p => p.StartsWith("xl/") && p.EndsWith(".xml")));
            foreach (var path in paths)
            {
                var original = ReadPart(expected, path);
                var cloned = ReadPart(actual, path);
                Assert.IsTrue(XNode.DeepEquals(original, cloned), path);
            }
        }

        /// <summary>Ignores generated relationship IDs. Sheet order, names and numeric IDs remain significant.</summary>
        private static XElement ReadPart(ZipArchive book, string path)
        {
            using var stream = book.GetEntry(path).Open();
            var root = XElement.Load(stream, LoadOptions.PreserveWhitespace);
            XNamespace rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            root.Descendants().Attributes(rel + "id").Remove();
            return root;
        }
    }
}
