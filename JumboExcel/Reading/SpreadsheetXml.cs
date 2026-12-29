using System;
using System.Globalization;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;

namespace JumboExcel.Reading
{
    /// <summary>Shared XML primitives for spreadsheet parts. The caller owns the returned reader.</summary>
    internal static class SpreadsheetXml
    {
        /// <summary>SpreadsheetML namespace used regardless of the XML prefix.</summary>
        internal const string Namespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        /// <summary>Opens a fresh decompression stream without loading the part's DOM.</summary>
        internal static XmlReader Open(OpenXmlPart part)
        {
            var settings = new XmlReaderSettings { CloseInput = true, DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
            var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            try { return XmlReader.Create(stream, settings); }
            catch { stream.Dispose(); throw; }
        }

        /// <summary>Parses an unsigned attribute or table index, rejecting missing and overflowing values.</summary>
        internal static int Index(string text)
        {
            if (int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out int index)) return index;
            throw new InvalidDataException("Invalid spreadsheet index: " + text);
        }

        /// <summary>Converts a one-based row number to a bounded zero-based index.</summary>
        internal static int RowIndex(string text)
        {
            int row = Index(text);
            if (row < 1 || row > 1048576) throw new InvalidDataException("Invalid row number: " + text);
            return row - 1;
        }

        /// <summary>Parses an A1 address without allocating substrings for each cell.</summary>
        internal static int ColumnIndex(string address, out int row)
        {
            int pos = 0, column = 0, number = 0;
            while (pos < address.Length && address[pos] >= 'A' && address[pos] <= 'Z' && column <= 16384)
                column = column * 26 + address[pos++] - 'A' + 1;
            while (pos < address.Length && address[pos] >= '0' && address[pos] <= '9' && number <= 1048576)
                number = number * 10 + address[pos++] - '0';
            if (pos != address.Length || column < 1 || column > 16384 || number < 1 || number > 1048576)
                throw new InvalidDataException("Invalid cell reference: " + address);
            row = number - 1;
            return column - 1;
        }

        /// <summary>Reads an optional XML boolean with its schema default.</summary>
        internal static bool Flag(string value, bool fallback = false)
        {
            return value == null ? fallback : XmlConvert.ToBoolean(value);
        }

        /// <summary>Consumes a plain inline or shared string, including whitespace inside its text element.</summary>
        internal static string ReadText(XmlReader xml)
        {
            if (xml.IsEmptyElement) { xml.Read(); return string.Empty; }
            xml.Read();
            xml.MoveToContent();
            string text = string.Empty;
            if (xml.IsStartElement("t", Namespace))
            {
                if (xml.IsEmptyElement) { text = null; xml.Read(); }
                else text = xml.ReadElementContentAsString();
            }
            if (xml.MoveToContent() != XmlNodeType.EndElement)
                throw new NotSupportedException("Only plain text is supported in shared and inline strings.");
            xml.ReadEndElement();
            return SpreadsheetText.Decode(text);
        }
    }
}
