using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml;
using DocumentFormat.OpenXml.Packaging;
using JumboExcel.Structure;
using static JumboExcel.Reading.SpreadsheetXml;

namespace JumboExcel.Reading
{
    /// <summary>Decodes cells against the shared strings, styles and calendar of one workbook.</summary>
    internal sealed class CellReader
    {
        /// <summary>Each shared string retains just its most recently used immutable cell.</summary>
        private readonly List<SharedString> strings = new List<SharedString>();
        /// <summary>Precomputed styles shared by all sheets.</summary>
        private readonly StyleTable styles;
        /// <summary>Offset for the alternate workbook calendar.</summary>
        private readonly int dateOffset;

        /// <summary>Reads shared strings sequentially, retaining no OpenXML string nodes.</summary>
        internal CellReader(WorkbookPart part, bool date1904)
        {
            dateOffset = date1904 ? 1462 : 0;
            styles = new StyleTable(part.WorkbookStylesPart?.Stylesheet, part.ThemePart);
            var table = part.SharedStringTablePart;
            if (table == null) return;
            using (var xml = Open(table))
            {
                while (!xml.EOF)
                {
                    if (xml.IsStartElement("si", Namespace)) strings.Add(new SharedString(ReadText(xml) ?? string.Empty));
                    else xml.Read();
                }
            }
        }

        /// <summary>Consumes one complete cell, leaving the reader on the node immediately following it.</summary>
        internal CellElement Read(XmlReader xml)
        {
            string type = xml.GetAttribute("t");
            string style = xml.GetAttribute("s");
            var format = styles[style == null ? 0 : Index(style)];
            string value = null;
            if (xml.IsEmptyElement) xml.Read();
            else
            {
                xml.Read();
                if (xml.MoveToContent() == XmlNodeType.Element)
                {
                    if (xml.IsStartElement("f", Namespace)) throw new NotSupportedException("Formula cell.");
                    if (type == "inlineStr" && xml.IsStartElement("is", Namespace)) value = ReadText(xml);
                    else if (type != "inlineStr" && xml.IsStartElement("v", Namespace)) value = xml.ReadElementContentAsString();
                    else throw new NotSupportedException("Unsupported cell content: " + xml.LocalName);
                }
                if (xml.MoveToContent() != XmlNodeType.EndElement)
                    throw new NotSupportedException("Multiple cell values.");
                xml.ReadEndElement();
            }

            bool empty = string.IsNullOrEmpty(value);
            switch (type)
            {
                case "inlineStr": return new InlineString(value, format.Text);
                case "s":
                    if (empty) return new SharedString(null, format.Text);
                    int index = Index(value);
                    if (index >= strings.Count) throw new InvalidDataException("Invalid shared string index: " + index);
                    var shared = strings[index];
                    if (shared.Style.cellStyle == format.Text.cellStyle) return shared;
                    return strings[index] = new SharedString(shared.Value, format.Text);
                case "b": return new BooleanCell(empty ? (bool?)null : XmlConvert.ToBoolean(value), format.Boolean);
                case null:
                    if (empty && style == null) return EmptyCell.Instance;
                    goto case "n";
                case "n":
                    if (format.IsDate)
                    {
                        DateTime? date = empty ? (DateTime?)null : DateTime.FromOADate(XmlConvert.ToDouble(value) + dateOffset);
                        return new DateTimeCell(date, format.Date);
                    }
                    return empty ? new DecimalCell(null, format.Number) : ReadNumber(value, format);
                default: throw new NotSupportedException("Unsupported cell type: " + type);
            }
        }

        /// <summary>Chooses the CLR type by exact value, including fractional and scientific notation.</summary>
        private static CellElement ReadNumber(string text, StyleTable.Entry format)
        {
            if (long.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out long integer))
                return new IntegerCell(integer, format.Number);
            if (!decimal.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out decimal number) ||
                ((text.Length > 28 || text.IndexOf('e') >= 0 || text.IndexOf('E') >= 0) && !FitsDecimal(text)))
                throw new InvalidDataException("Number cannot be represented exactly: " + text);
            if (number >= long.MinValue && number <= long.MaxValue && decimal.Truncate(number) == number)
                return new IntegerCell((long)number, format.Number);
            return new DecimalCell(number, format.Number);
        }

        /// <summary>Detects precision loss and underflow that Decimal.TryParse accepts by rounding.</summary>
        /// <remarks>Called only for long mantissas or exponents. TryParse already checked syntax and magnitude.</remarks>
        private static bool FitsDecimal(string text)
        {
            const string max = "79228162514264337593543950335";
            int digits = 0, significant = 0, fraction = 0, comparison = 0;
            bool afterPoint = false;
            int pos = 0;
            for (; pos < text.Length; pos++)
            {
                char c = text[pos];
                if (c == 'e' || c == 'E') break;
                if (c == '.') { afterPoint = true; continue; }
                if (c < '0' || c > '9') continue;
                if (afterPoint) fraction++;
                if (digits == 0 && c == '0') continue;
                if (comparison == 0 && digits < max.Length) comparison = c - max[digits];
                digits++;
                if (c != '0') significant = digits;
            }
            if (significant == 0) return true;
            int exponent = 0;
            if (pos < text.Length && !int.TryParse(text.Substring(pos + 1), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out exponent)) return false;
            long scale = fraction - (long)exponent - (digits - significant);
            return scale <= 28 && (significant < max.Length || (significant == max.Length && comparison <= 0));
        }
    }
}
