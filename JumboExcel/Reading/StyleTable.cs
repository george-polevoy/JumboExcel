using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Spreadsheet;
using JumboExcel.Formatting;
using JumboExcel.Styling;
using Alignment = JumboExcel.Styling.Alignment;
using Border = JumboExcel.Styling.Border;
using Color = System.Drawing.Color;
using Font = JumboExcel.Styling.Font;

namespace JumboExcel.Reading
{
    /// <summary>Decodes each cell format once per workbook, regardless of the number of cells using it.</summary>
    internal sealed class StyleTable
    {
        /// <summary>Typed style handles for a single index in cellXfs.</summary>
        internal sealed class Entry
        {
            /// <summary>Indicates a date or time stored as a serial number.</summary>
            internal readonly bool IsDate;
            /// <summary>Style for integer and decimal values.</summary>
            internal readonly NumberStyle Number;
            /// <summary>Style for calendar and time values.</summary>
            internal readonly DateStyle Date;
            /// <summary>Style for both forms of plain text.</summary>
            internal readonly StringStyle Text;
            /// <summary>Style for logical values.</summary>
            internal readonly BooleanStyle Boolean;

            /// <summary>Builds reusable styles while retaining default handles for unformatted cells.</summary>
            internal Entry(string code = "", Font font = null, Border border = Border.NONE,
                Color? fill = null, Alignment alignment = null, bool explicitFormat = false)
            {
                bool decorated = font != null || border != Border.NONE || fill.HasValue;
                if (decorated) Boolean = new BooleanStyle(font, border, fill);
                if (decorated || alignment != null) Text = new StringStyle(font, border, fill, alignment);
                IsDate = IsDateFormat(code);
                if (IsDate)
                    Date = new DateStyle(new DateTimeFormat(code), font, border, fill, alignment);
                else if (explicitFormat || code.Length != 0 || decorated || alignment != null)
                    Number = new NumberStyle(NumberFormat.FromFormatString(code), font, border, fill, alignment);
            }
        }

        /// <summary>Formats indexed in the order declared in the workbook.</summary>
        private readonly List<Entry> entries = new List<Entry>();

        /// <summary>Resolves the built-in and custom formats and their referenced decorations.</summary>
        internal StyleTable(Stylesheet styles)
        {
            if (styles?.CellFormats == null)
            {
                entries.Add(new Entry());
                return;
            }
            var codes = CommonValueFormat.GetFormats().ToDictionary(f => (uint)f.Id, f => f.FormatCode);
            if (styles.NumberingFormats != null)
                foreach (var format in styles.NumberingFormats.Elements<NumberingFormat>())
                    codes[format.NumberFormatId.Value] = format.FormatCode.Value;

            var fonts = styles.Fonts?.Elements<DocumentFormat.OpenXml.Spreadsheet.Font>().ToList();
            var fills = styles.Fills?.Elements<Fill>().ToList();
            var borders = styles.Borders?.Elements<DocumentFormat.OpenXml.Spreadsheet.Border>().ToList();
            foreach (var xf in styles.CellFormats.Elements<CellFormat>())
            {
                uint id = xf.NumberFormatId?.Value ?? 0;
                if (!codes.TryGetValue(id, out string code))
                    throw new InvalidDataException("Unknown number format: " + id);
                var font = Component(fonts, xf.FontId?.Value ?? 0);
                var fill = Component(fills, xf.FillId?.Value ?? 0)?.PatternFill;
                var border = Component(borders, xf.BorderId?.Value ?? 0);
                Color? color = fill?.PatternType?.Value == PatternValues.Solid
                    ? ReadColor(fill.ForegroundColor?.Rgb?.Value) : (Color?)null;
                entries.Add(new Entry(code, ReadFont(font), ReadBorder(border), color, ReadAlignment(xf.Alignment),
                    xf.NumberFormatId != null));
            }
        }

        /// <summary>Resolves a cell style, using index zero for an omitted style attribute.</summary>
        internal Entry this[int index] => index >= 0 && index < entries.Count ? entries[index]
            : throw new InvalidDataException("Invalid style index: " + index);

        /// <summary>Zero refers to the default decoration written by JumboExcel.</summary>
        private static T Component<T>(List<T> items, uint index) where T : class
        {
            if (index == 0) return null;
            if (items == null || index >= items.Count) throw new InvalidDataException("Invalid style component: " + index);
            return items[(int)index];
        }

        /// <summary>Preserves ARGB colors and treats legacy six-digit RGB values as opaque.</summary>
        private static Color ReadColor(string rgb)
        {
            if (rgb == null || (rgb.Length != 6 && rgb.Length != 8) ||
                !int.TryParse(rgb, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int value))
                throw new NotSupportedException("Expected an RGB color.");
            return Color.FromArgb(rgb.Length == 6 ? value | unchecked((int)0xff000000) : value);
        }

        /// <summary>Translates font decorations supported by the writer.</summary>
        private static Font ReadFont(DocumentFormat.OpenXml.Spreadsheet.Font font)
        {
            if (font == null) return null;
            var color = font.Color?.Rgb?.Value;
            return new Font(font.FontName?.Val?.Value, (decimal)(font.FontSize?.Val?.Value ?? 11),
                color == null ? Color.Black : ReadColor(color),
                font.Italic != null && (font.Italic.Val?.Value ?? true) ? FontSlope.ITALIC : FontSlope.NORMAL,
                font.Bold != null && (font.Bold.Val?.Value ?? true) ? FontWeight.BOLD : FontWeight.NORMAL);
        }

        /// <summary>Collects the four visible border edges.</summary>
        private static Border ReadBorder(DocumentFormat.OpenXml.Spreadsheet.Border border)
        {
            if (border == null) return Border.NONE;
            Border value = Border.NONE;
            if ((border.LeftBorder?.Style?.Value ?? BorderStyleValues.None) != BorderStyleValues.None) value |= Border.LEFT;
            if ((border.RightBorder?.Style?.Value ?? BorderStyleValues.None) != BorderStyleValues.None) value |= Border.RIGHT;
            if ((border.TopBorder?.Style?.Value ?? BorderStyleValues.None) != BorderStyleValues.None) value |= Border.TOP;
            if ((border.BottomBorder?.Style?.Value ?? BorderStyleValues.None) != BorderStyleValues.None) value |= Border.BOTTOM;
            return value;
        }

        /// <summary>Reverses the writer's alignment enum mapping.</summary>
        private static Alignment ReadAlignment(DocumentFormat.OpenXml.Spreadsheet.Alignment value)
        {
            if (value == null) return null;
            return new Alignment((HorizontalAlignment)(value.Horizontal?.Value ?? HorizontalAlignmentValues.General),
                (VerticalAlignment)(value.Vertical?.Value ?? VerticalAlignmentValues.Bottom),
                (int)(value.TextRotation?.Value ?? 0), value.WrapText?.Value ?? false);
        }

        /// <summary>Recognizes date tokens and elapsed time while skipping quoted text, escapes and color directives.</summary>
        private static bool IsDateFormat(string code)
        {
            bool quoted = false;
            for (int i = 0; i < code.Length; i++)
            {
                char c = code[i];
                if (c == '"') { quoted = !quoted; continue; }
                if (quoted) continue;
                if (c == '\\' || c == '*' || c == '_') { i++; continue; }
                if (c == '[')
                {
                    int end = code.IndexOf(']', i + 1);
                    if (end < 0) return false;
                    string token = code.Substring(i + 1, end - i - 1).ToLowerInvariant();
                    if (token == "h" || token == "hh" || token == "m" || token == "mm" || token == "s" || token == "ss")
                        return true;
                    i = end;
                    continue;
                }
                if ("dDmMyYhHsS".IndexOf(c) >= 0) return true;
            }
            return false;
        }
    }
}
