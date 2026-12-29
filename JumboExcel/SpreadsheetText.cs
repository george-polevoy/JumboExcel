using System.Globalization;
using System.Text;

namespace JumboExcel
{
    /// <summary>Encodes and decodes SpreadsheetML text escapes (ST_Xstring).</summary>
    /// <remarks>
    /// ECMA-376, Part 1, 22.9.2.19. XML 1.0 cannot represent most control characters, so they are
    /// stored as <c>_xHHHH_</c>, and the underscore of a literal <c>_xHHHH_</c> is stored as <c>_x005F_</c>.
    /// </remarks>
    internal static class SpreadsheetText
    {
        /// <summary>Escapes characters which XML 1.0 cannot represent, including literal escape sequences.</summary>
        internal static string Encode(string text)
        {
            if (string.IsNullOrEmpty(text)) return text;
            StringBuilder builder = null;
            int copied = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (char.IsHighSurrogate(c) && i + 1 < text.Length && char.IsLowSurrogate(text[i + 1]))
                {
                    i++;
                    continue;
                }
                bool escape;
                if (char.IsSurrogate(c)) escape = true;
                else if (c < ' ') escape = c != '\t' && c != '\n' && c != '\r';
                else if (c == '\uFFFE' || c == '\uFFFF') escape = true;
                else escape = c == '_' && StartsEscape(text, i);
                if (!escape) continue;
                if (builder == null) builder = new StringBuilder(text.Length + 16);
                builder.Append(text, copied, i - copied);
                AppendEscape(builder, c);
                copied = i + 1;
            }
            if (builder == null) return text;
            builder.Append(text, copied, text.Length - copied);
            return builder.ToString();
        }

        /// <summary>Decodes <c>_xHHHH_</c> sequences produced by this or other SpreadsheetML writers.</summary>
        internal static string Decode(string text)
        {
            if (string.IsNullOrEmpty(text)) return text;
            StringBuilder builder = null;
            int copied = 0;
            int i = 0;
            while (i <= text.Length - 7)
            {
                if (text[i] != '_' || text[i + 1] != 'x' || text[i + 6] != '_' || !TryHex(text, i + 2, out int code))
                {
                    i++;
                    continue;
                }
                if (builder == null) builder = new StringBuilder(text.Length);
                builder.Append(text, copied, i - copied);
                builder.Append((char)code);
                i += 7;
                copied = i;
            }
            if (builder == null) return text;
            builder.Append(text, copied, text.Length - copied);
            return builder.ToString();
        }

        /// <summary>Detects a literal <c>_xHHHH_</c> sequence starting at the provided underscore.</summary>
        private static bool StartsEscape(string text, int index)
        {
            return index <= text.Length - 7 && text[index + 1] == 'x' && text[index + 6] == '_' && TryHex(text, index + 2, out _);
        }

        /// <summary>Parses exactly four hexadecimal digits without throwing on malformed text.</summary>
        private static bool TryHex(string text, int index, out int value)
        {
            value = 0;
            for (int i = 0; i < 4; i++)
            {
                int digit = HexDigit(text[index + i]);
                if (digit < 0) return false;
                value = (value << 4) | digit;
            }
            return true;
        }

        private static int HexDigit(char c)
        {
            if (c >= '0' && c <= '9') return c - '0';
            if (c >= 'A' && c <= 'F') return c - 'A' + 10;
            if (c >= 'a' && c <= 'f') return c - 'a' + 10;
            return -1;
        }

        private static void AppendEscape(StringBuilder builder, char c)
        {
            builder.Append("_x");
            builder.Append(((int)c).ToString("X4", CultureInfo.InvariantCulture));
            builder.Append('_');
        }
    }
}
