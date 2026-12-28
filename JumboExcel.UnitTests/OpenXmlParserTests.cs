using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Xml.Linq;
using JumboExcel.Formatting;
using JumboExcel.Structure;
using JumboExcel.Styling;
using NUnit.Framework;

namespace JumboExcel
{
    /// <summary>Exercises the public streaming contract against writer output and independent sheet XML.</summary>
    [TestFixture]
    public class OpenXmlParserTests
    {
        /// <summary>Spreadsheet namespace for hand-authored cells and inspection of copied files.</summary>
        private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        /// <summary>Builds an in-memory XLSX without relying on the reader for expectations.</summary>
        private static MemoryStream Write(params Worksheet[] sheets)
        {
            var data = new MemoryStream();
            OpenXmlBuilder.Write(data, sheets);
            data.Position = 0;
            return data;
        }

        /// <summary>Replaces just the sheet so cases can use syntax the writer cannot produce.</summary>
        private static MemoryStream WithXml(string rows, string tail = "")
        {
            var data = Write(new Worksheet("Sheet", null, new Row()));
            using (var zip = new ZipArchive(data, ZipArchiveMode.Update, true))
            {
                const string path = "xl/worksheets/sheet1.xml";
                zip.GetEntry(path).Delete();
                using (var writer = new StreamWriter(zip.CreateEntry(path).Open()))
                    writer.Write($"<worksheet xmlns='{Main}'><sheetData>{rows}</sheetData>{tail}</worksheet>");
            }
            data.Position = 0;
            return data;
        }

        /// <summary>Consumes all nested sequences while their parent enumerators are alive.</summary>
        private static IEnumerable<CellElement> Cells(Stream data)
        {
            return OpenXmlParser.Read(data).SelectMany(sheet => sheet.RowsLevelElements.Cast<Row>())
                .SelectMany(row => row.Cells);
        }

        /// <summary>Tests the exact numeric value independently of the lexical form and current culture.</summary>
        [TestCase("42.00", true, "42")]
        [TestCase("-0.000", true, "0")]
        [TestCase("1E+3", true, "1000")]
        [TestCase("2.50e-1", false, "0.25")]
        [TestCase("9223372036854775807", true, "9223372036854775807")]
        [TestCase("-9223372036854775808.0", true, "-9223372036854775808")]
        [TestCase("9223372036854775808", false, "9223372036854775808")]
        [TestCase("-9223372036854775809", false, "-9223372036854775809")]
        [TestCase("90071992547409.93", false, "90071992547409.93")]
        [TestCase("79228162514264337593543950335", false, "79228162514264337593543950335")]
        [TestCase("1e-28", false, "0.0000000000000000000000000001")]
        [TestCase("0.1234567890123456789012345678000", false, "0.1234567890123456789012345678")]
        [TestCase("7.9228162514264337593543950335E+28", false, "79228162514264337593543950335")]
        [SetCulture("ru-RU")]
        public void NumbersUseTheSmallestExactType(string xml, bool integral, string expected)
        {
            using var data = WithXml($"<row><c><v>{xml}</v></c></row>");
            var cell = Cells(data).Single();
            if (integral)
                Assert.AreEqual(long.Parse(expected, CultureInfo.InvariantCulture), ((IntegerCell)cell).Value);
            else
                Assert.AreEqual(decimal.Parse(expected, CultureInfo.InvariantCulture), ((DecimalCell)cell).Value);
        }

        /// <summary>Requires an explicit failure instead of truncation, rounding or a stale cached formula.</summary>
        [TestCase("<c><v>1E-29</v></c>", typeof(InvalidDataException))]
        [TestCase("<c><v>0.12345678901234567890123456789</v></c>", typeof(InvalidDataException))]
        [TestCase("<c><v>79228162514264337593543950336</v></c>", typeof(InvalidDataException))]
        [TestCase("<c><v>9999999999999999999999999999.9</v></c>", typeof(InvalidDataException))]
        [TestCase("<c s='999'><v>1</v></c>", typeof(InvalidDataException))]
        [TestCase("<c t='s'><v>1</v></c>", typeof(InvalidDataException))]
        [TestCase("<c t='e'><v>#VALUE!</v></c>", typeof(NotSupportedException))]
        [TestCase("<c><f>1+1</f><v>2</v></c>", typeof(NotSupportedException))]
        public void InvalidValuesIdentifyTheCell(string xml, Type error)
        {
            using var data = WithXml($"<row><c/>{xml}</row>");
            var failure = Assert.Throws(error, () => Cells(data).Count());
            StringAssert.Contains("Sheet!B1", failure.Message);
            Assert.IsTrue(data.CanRead);
        }

        /// <summary>Verifies typed blanks, exact text and shared-string identity across sheets.</summary>
        [Test]
        public void CellsRetainTheirNativeRepresentation()
        {
            const string text = "  <&> Caf\u00E9 \U0001F680\n  ";
            using var data = Write(
                new Worksheet("First", null, new Row(new SharedString(text), new InlineString("  "),
                    new BooleanCell(false), new BooleanCell(true), new BooleanCell(null), EmptyCell.Instance)),
                new Worksheet("Next", null, new Row(new SharedString(text), new DecimalCell(null),
                    new DateTimeCell(null), new SharedString(null), new InlineString(""))));
            var cells = Cells(data).ToList();
            Assert.AreEqual(11, cells.Count);
            Assert.AreEqual(text, ((SharedString)cells[0]).Value);
            Assert.AreEqual("  ", ((InlineString)cells[1]).Value);
            Assert.IsFalse(((BooleanCell)cells[2]).Value);
            Assert.IsTrue(((BooleanCell)cells[3]).Value);
            Assert.IsNull(((BooleanCell)cells[4]).Value);
            Assert.AreSame(EmptyCell.Instance, cells[5]);
            Assert.AreSame(cells[0], cells[6]);
            Assert.IsNull(((DecimalCell)cells[7]).Value);
            Assert.IsNull(((DateTimeCell)cells[8]).Value);
            Assert.IsNull(((SharedString)cells[9]).Value);
            Assert.AreEqual("", ((InlineString)cells[10]).Value);
        }

        /// <summary>Checks date precedence, custom formats and reuse of styles on consecutive cells.</summary>
        [Test]
        public void FormatsDistinguishDatesFromQuotedNumberSuffixes()
        {
            var date = new DateTime(2024, 2, 29, 0, 0, 0);
            var custom = new DateStyle(new DateTimeFormat("dd.MM.yyyy"), null);
            var amount = new NumberStyle(NumberFormat.FromFormatString("[Red]0.00\" days\""));
            using var data = Write(new Worksheet("Dates", null, new Row(
                new DateTimeCell(date), new DateTimeCell(date, custom),
                new DateTimeCell(date.AddMilliseconds(125), custom), new DecimalCell(42.00m, amount),
                new DateTimeCell(DateTime.FromOADate(1.5), new DateStyle(new DateTimeFormat("[h]:mm"), null)))));
            var cells = Cells(data).ToList();
            Assert.AreEqual(date, ((DateTimeCell)cells[0]).Value);
            Assert.AreEqual(date, ((DateTimeCell)cells[1]).Value);
            Assert.AreEqual(date.AddMilliseconds(125), ((DateTimeCell)cells[2]).Value);
            Assert.AreSame(((DateTimeCell)cells[1]).Style.cellStyle, ((DateTimeCell)cells[2]).Style.cellStyle);
            Assert.AreEqual(42L, ((IntegerCell)cells[3]).Value);
            Assert.AreEqual(amount.cellStyle, ((IntegerCell)cells[3]).Style.cellStyle);
            Assert.AreEqual(DateTime.FromOADate(1.5), ((DateTimeCell)cells[4]).Value);
        }

        /// <summary>Verifies actual, implicit and trailing merge endpoints independent of declaration order.</summary>
        [Test]
        public void SparseMergesPreserveCoordinatesAndInnerValues()
        {
            using var data = WithXml("<row><c r='B1'><v>10</v></c><c r='D1'><v>12</v></c></row>" +
                "<row r='3'><c r='B3'><v>20</v></c></row>",
                "<mergeCells><mergeCell ref='B3:AA4'/><mergeCell ref='B1:D1'/><mergeCell ref='A2:C2'/></mergeCells>");
            var rows = OpenXmlParser.Read(data).SelectMany(sheet => sheet.RowsLevelElements.Cast<Row>()
                .Select(row => row.Cells.ToList())).ToList();
            CollectionAssert.AreEqual(new[] { 4, 3, 2, 27 }, rows.Select(r => r.Count));
            Assert.AreSame(EmptyCell.Instance, rows[0][0]);
            Assert.AreEqual(10L, ((IntegerCell)rows[0][1]).Value);
            Assert.AreEqual(12L, ((IntegerCell)((AbsoluteCellMerger)rows[0][3]).InnerElement).Value);
            Assert.AreSame(EmptyCell.Instance, ((AbsoluteCellMerger)rows[1][2]).InnerElement);
            var last = (AbsoluteCellMerger)rows[3][26];
            Assert.AreEqual(2, last.GetAnchorRow(3));
            Assert.AreEqual(1, last.GetAnchorColumn(26));
            using var output = new MemoryStream();
            OpenXmlBuilder.Write(output, OpenXmlParser.Read(data));
            using var zip = new ZipArchive(output, ZipArchiveMode.Read);
            using var xml = zip.GetEntry("xl/worksheets/sheet1.xml").Open();
            var sheet = XDocument.Load(xml);
            CollectionAssert.AreEqual(new[] { "B1:D1", "A2:C2", "B3:AA4" },
                sheet.Descendants(Main + "mergeCell").Select(e => (string)e.Attribute("ref")));
        }

        /// <summary>Checks that skipped children never consume cells from the following row.</summary>
        [Test]
        public void SkippingPartialRowsAndGroupsKeepsTheCursorAligned()
        {
            using var data = Write(new Worksheet("Sheet", null,
                new Row(new IntegerCell(1), new IntegerCell(2)), new Row(new IntegerCell(3)),
                new RowGroup(new[] { new Row(new IntegerCell(4)) }, true), new Row(),
                new Row(new IntegerCell(5))));
            using var sheets = OpenXmlParser.Read(data).GetEnumerator();
            Assert.IsTrue(sheets.MoveNext());
            using var rows = sheets.Current.RowsLevelElements.GetEnumerator();
            Assert.IsTrue(rows.MoveNext());
            var first = (Row)rows.Current;
            Assert.AreEqual(1L, ((IntegerCell)first.Cells.First()).Value);
            Assert.Throws<InvalidOperationException>(() => first.Cells.First());
            Assert.IsTrue(rows.MoveNext());
            var skipped = (Row)rows.Current;
            Assert.IsTrue(rows.MoveNext());
            Assert.IsTrue(((RowGroup)rows.Current).Collapse);
            Assert.Throws<InvalidOperationException>(() => skipped.Cells.First());
            Assert.IsTrue(rows.MoveNext());
            Assert.IsEmpty(((Row)rows.Current).Cells);
            Assert.IsTrue(rows.MoveNext());
            Assert.AreEqual(5L, ((IntegerCell)((Row)rows.Current).Cells.Single()).Value);
            Assert.IsFalse(rows.MoveNext());
        }

        /// <summary>Confirms that early termination leaves the source usable and closes the child cursor.</summary>
        [Test]
        public void EarlyExitLeavesInputOpenAndLaterValuesUnparsed()
        {
            using var data = WithXml("<row><c><v>1</v></c><c><f>1+1</f></c></row>");
            Assert.AreEqual(1L, ((IntegerCell)Cells(data).First()).Value);
            Assert.IsTrue(data.CanRead);
            var expired = OpenXmlParser.Read(data).First();
            Assert.Throws<InvalidOperationException>(() => expired.RowsLevelElements.First());
            Assert.Throws<NotSupportedException>(() => Cells(data).Count());
        }

        /// <summary>Verifies a frozen column with no frozen rows across an entire copy.</summary>
        [Test]
        public void FrozenColumnsSurviveCloning()
        {
            using var data = Write(new Worksheet("Frozen",
                new WorksheetParametersElement(false, true, null, new PaneFreezer(0, 3)), new Row()));
            using var output = new MemoryStream();
            OpenXmlBuilder.Write(output, OpenXmlParser.Read(data));
            var pane = OpenXmlParser.Read(output).Single().Parameters.PaneFreezer;
            Assert.AreEqual(0, pane.RowIndex);
            Assert.AreEqual(3, pane.ColumnIndex);
        }

        /// <summary>Exercises partial consumption of nested groups and invalidation after skipping their parent.</summary>
        [Test]
        public void AnAbandonedGroupCannotReadFromItsSuccessor()
        {
            var children = new RowGroup(new RowLevelElement[]
            {
                new Row(new IntegerCell(2)), new RowGroup(new[] { new Row(new IntegerCell(3)) })
            });
            using var data = Write(new Worksheet("Groups", null, new Row(), children, new Row(), children));
            using var sheets = OpenXmlParser.Read(data).GetEnumerator();
            Assert.IsTrue(sheets.MoveNext());
            using var rows = sheets.Current.RowsLevelElements.GetEnumerator();
            Assert.IsTrue(rows.MoveNext());
            Assert.IsTrue(rows.MoveNext());
            var group = ((RowGroup)rows.Current).RowElements;
            using var first = group.GetEnumerator();
            Assert.IsTrue(first.MoveNext());
            Assert.Throws<InvalidOperationException>(() => group.First());
            Assert.IsTrue(first.MoveNext());
            Assert.IsTrue(rows.MoveNext());
            Assert.IsTrue(rows.MoveNext());
            using var second = ((RowGroup)rows.Current).RowElements.GetEnumerator();
            Assert.IsTrue(second.MoveNext());
            Assert.Throws<InvalidOperationException>(() => first.MoveNext());
            Assert.AreEqual(2, ((IntegerCell)((Row)second.Current).Cells.Single()).Value);
            Assert.IsTrue(second.MoveNext());
            var last = ((RowGroup)second.Current).RowElements.Cast<Row>().SelectMany(r => r.Cells).Single();
            Assert.AreEqual(3, ((IntegerCell)last).Value);
            Assert.IsFalse(rows.MoveNext());
        }

        /// <summary>Verifies that the reader accepts the progressive writer's output.</summary>
        [Test]
        public void ReadsProgressiveWorksheets()
        {
            using var data = new MemoryStream();
            var sheet = new ProgressingWorksheet<int>("Progress", null, GenerateRows);
            CollectionAssert.AreEqual(new[] { 1, 2 }, OpenXmlBuilder.WriteWithProgress(data, new[] { sheet }));
            CollectionAssert.AreEqual(new long?[] { 1, 2 }, Cells(data).Cast<IntegerCell>().Select(c => c.Value));
        }

        /// <summary>Produces independent batches for a progressive worksheet.</summary>
        private static IEnumerable<int> GenerateRows(Action<IEnumerable<RowLevelElement>> write)
        {
            for (int i = 1; i <= 2; i++)
            {
                write(new[] { new Row(new IntegerCell(i)) });
                yield return i;
            }
        }

        /// <summary>Rejects addresses which would shift or overwrite values when replayed.</summary>
        [TestCase("<row r='0'/>", "")]
        [TestCase("<row><c r='B1'/><c r='A1'/></row>", "")]
        [TestCase("<row><c r='A2'/></row>", "")]
        [TestCase("<row/>", "<mergeCells><mergeCell ref='C3:B2'/></mergeCells>")]
        [TestCase("<row/>", "<mergeCells><mergeCell ref='A1:C2'/><mergeCell ref='B1:C2'/></mergeCells>")]
        public void InvalidCoordinatesAreRejected(string rows, string tail)
        {
            using var data = WithXml(rows, tail);
            Assert.Throws<InvalidDataException>(() => Cells(data).Count());
        }

        /// <summary>Checks argument validation before the first attempt to open a package.</summary>
        [Test]
        public void RequiresReadableSeekableInput()
        {
            Assert.Throws<ArgumentNullException>(() => OpenXmlParser.Read(null));
            using var stream = new MemoryStream();
            using var forwardOnly = new DeflateStream(stream, CompressionMode.Decompress);
            Assert.Throws<ArgumentException>(() => OpenXmlParser.Read(forwardOnly));
        }
    }
}
