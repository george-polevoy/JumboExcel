using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;
using Drawing = DocumentFormat.OpenXml.Drawing;

namespace JumboExcel.Reading
{
    /// <summary>Resolves SpreadsheetML style colors to the ARGB values supported by the writer.</summary>
    /// <remarks>README, Cell colors. References are scoped to a single workbook.</remarks>
    internal sealed class WorkbookColors
    {
        /// <summary>Default indexed RGB palette from ECMA-376 Part 1, 18.8.27.</summary>
        private static readonly int[] DefaultPalette =
        {
            0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
            0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF,
            0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
            0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF,
            0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF, 0x800080, 0x800000, 0x008080, 0x0000FF,
            0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99,
            0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696,
            0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333
        };

        /// <summary>Optional replacement entries in index order.</summary>
        private readonly S.RgbColor[] palette;

        /// <summary>The SDK loads theme XML only if a style references it.</summary>
        private readonly ThemePart theme;

        /// <summary>Captures the two color sources while the workbook is open.</summary>
        internal WorkbookColors(S.IndexedColors indexed, ThemePart theme)
        {
            palette = indexed?.Elements<S.RgbColor>().ToArray();
            this.theme = theme;
        }

        /// <summary>Resolves a foreground and applies its tint after looking up the base color.</summary>
        /// <remarks>README, Cell colors. An unspecified foreground leaves the caller's default in effect.</remarks>
        internal Color? Resolve(S.ColorType source)
        {
            if (source == null) return null;
            try
            {
                Color color;
                if (source.Rgb != null) color = ParseRgb(source.Rgb.Value);
                else if (source.Indexed != null) color = IndexedColor(source.Indexed.Value);
                else if (source.Theme != null) color = ThemeColor(source.Theme.Value);
                else if (source.Auto?.Value == true) color = Color.Black;
                else return null;
                return source.Tint == null ? color : ApplyTint(color, source.Tint.Value);
            }
            catch (Exception error) when (error is FormatException || error is OverflowException)
            {
                throw new InvalidDataException("Malformed spreadsheet color attribute.", error);
            }
        }

        /// <summary>Parses four-byte ARGB and legacy opaque RGB without accepting spaces or signs.</summary>
        /// <remarks>README, Cell colors. A malformed explicit color cannot be copied faithfully.</remarks>
        private static Color ParseRgb(string rgb)
        {
            if (rgb == null || (rgb.Length != 6 && rgb.Length != 8) ||
                !int.TryParse(rgb, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out int value))
                throw new InvalidDataException("Invalid RGB color: " + rgb);
            return Color.FromArgb(rgb.Length == 6 ? value | unchecked((int)0xff000000) : value);
        }

        /// <summary>Resolves palette entries and the system foreground and background indices.</summary>
        /// <remarks>README, Cell colors. Reject out-of-range references instead of wrapping the index.</remarks>
        private Color IndexedColor(uint index)
        {
            if (index == 64) return Color.Black;
            if (index == 65) return Color.White;
            if (index >= DefaultPalette.Length) throw new InvalidDataException("Invalid color index: " + index);
            if (palette != null && index < palette.Length) return ParseRgb(palette[index].Rgb?.Value);
            return Color.FromArgb(DefaultPalette[index] | unchecked((int)0xff000000));
        }

        /// <summary>Reads either an sRGB theme value or the saved color of a system-dependent slot.</summary>
        /// <remarks>README, Cell colors. The SpreadsheetML indices put light before dark in each pair.</remarks>
        private Color ThemeColor(uint index)
        {
            var scheme = theme?.Theme?.ThemeElements?.ColorScheme;
            OpenXmlElement slot;
            switch (index)
            {
                case 0: slot = scheme?.Light1Color; break;
                case 1: slot = scheme?.Dark1Color; break;
                case 2: slot = scheme?.Light2Color; break;
                case 3: slot = scheme?.Dark2Color; break;
                case 4: slot = scheme?.Accent1Color; break;
                case 5: slot = scheme?.Accent2Color; break;
                case 6: slot = scheme?.Accent3Color; break;
                case 7: slot = scheme?.Accent4Color; break;
                case 8: slot = scheme?.Accent5Color; break;
                case 9: slot = scheme?.Accent6Color; break;
                case 10: slot = scheme?.Hyperlink; break;
                case 11: slot = scheme?.FollowedHyperlinkColor; break;
                default: throw new InvalidDataException("Invalid theme color index: " + index);
            }
            var rgb = slot?.GetFirstChild<Drawing.RgbColorModelHex>()?.Val?.Value
                ?? slot?.GetFirstChild<Drawing.SystemColor>()?.LastColor?.Value;
            if (rgb == null) throw new NotSupportedException("No RGB value for theme color " + index);
            return ParseRgb(rgb);
        }

        /// <summary>Adjusts HLS luminance while preserving hue, saturation and alpha.</summary>
        /// <remarks>
        /// ECMA-376 Part 1, 18.8.3 (tint). Each channel's distance from luminance scales
        /// with the available chroma. Black and white are achromatic at either endpoint.
        /// </remarks>
        private static Color ApplyTint(Color color, double tint)
        {
            if (double.IsNaN(tint) || tint < -1 || tint > 1)
                throw new InvalidDataException("Invalid color tint: " + tint.ToString(CultureInfo.InvariantCulture));
            if (tint == 0) return color;
            int min = Math.Min(color.R, Math.Min(color.G, color.B));
            int max = Math.Max(color.R, Math.Max(color.G, color.B));
            double light = (min + max) / 2.0;
            double adjusted = tint < 0 ? light * (1 + tint) : light + (255 - light) * tint;
            double scale = min == max ? 0 : Math.Min(adjusted, 255 - adjusted) / Math.Min(light, 255 - light);
            return Color.FromArgb(color.A, Channel(color.R, light, adjusted, scale),
                Channel(color.G, light, adjusted, scale), Channel(color.B, light, adjusted, scale));
        }

        /// <summary>Rounds a transformed color channel once, at the final byte boundary.</summary>
        private static int Channel(byte channel, double light, double adjusted, double scale)
        {
            return (int)Math.Round(adjusted + (channel - light) * scale, MidpointRounding.AwayFromZero);
        }
    }
}
