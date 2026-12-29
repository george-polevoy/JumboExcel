using System;
using System.Collections.Generic;
using System.IO;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using JumboExcel.Reading;
using Worksheet = JumboExcel.Structure.Worksheet;

namespace JumboExcel
{
    /// <summary>Reads XLSX workbooks as the elements consumed by <see cref="OpenXmlBuilder"/>.</summary>
    /// <remarks>Independent streams may be read concurrently.</remarks>
    public static class OpenXmlParser
    {
        /// <summary>Enumerates the worksheets of a readable, seekable XLSX stream in workbook order.</summary>
        /// <param name="input">The caller owns the stream and keeps it open throughout enumeration.</param>
        /// <returns>Worksheets with forward-only groups, rows and cells.</returns>
        /// <remarks>
        /// Consume each child sequence once before advancing its parent. Advancing skips unread children.
        /// Disposing the outer enumerator releases all readers. Each sheet is scanned once for its layout
        /// and again for its contents. Only features representable by the writer are supported.
        /// </remarks>
        /// <exception cref="ArgumentNullException">The input is null.</exception>
        /// <exception cref="ArgumentException">The input cannot be read or repositioned.</exception>
        /// <exception cref="InvalidDataException">A reference, value or style color is invalid.</exception>
        /// <exception cref="NotSupportedException">A cell uses an unsupported value or a theme color with no RGB fallback.</exception>
        public static IEnumerable<Worksheet> Read(Stream input)
        {
            if (input == null) throw new ArgumentNullException(nameof(input));
            if (!input.CanRead || !input.CanSeek)
                throw new ArgumentException("The XLSX stream must be readable and seekable.", nameof(input));
            return ReadWorkbook(input);
        }

        /// <summary>Keeps the package and the current worksheet reader alive for nested enumeration.</summary>
        private static IEnumerable<Worksheet> ReadWorkbook(Stream input)
        {
            using (var document = SpreadsheetDocument.Open(input, false))
            {
                var part = document.WorkbookPart ?? throw new InvalidDataException("Missing workbook.");
                var workbook = part.Workbook;
                var sheets = workbook.Sheets ?? throw new InvalidDataException("Missing worksheets.");
                var cells = new CellReader(part, workbook.WorkbookProperties?.Date1904?.Value == true);
                foreach (var sheet in sheets.Elements<Sheet>())
                {
                    string id = sheet.Id?.Value;
                    if (id == null || !part.TryGetPartById(id, out var child) || !(child is WorksheetPart worksheet))
                        throw new InvalidDataException("Invalid worksheet relationship for " + sheet.Name);
                    var layout = SheetLayout.Read(worksheet);
                    using (var xml = SpreadsheetXml.Open(worksheet))
                    {
                        var rows = new SheetRows(xml, layout, cells, sheet.Name);
                        yield return new Worksheet(sheet.Name, layout.Parameters, rows.Read());
                    }
                }
            }
        }
    }
}
