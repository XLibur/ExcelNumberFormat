using System;
using System.Buffers;

namespace ExcelNumberFormat
{
    internal static class Token
    {
        /// <summary>
        /// Excel prints these characters as they are, without quotes or an escape. The letters B, D, E, G, H, M, N, S and Y are not here because they are codes.
        /// The letter A is one only in a run of three or more, which the tokenizer reads first.
        /// </summary>
        public static readonly SearchValues<char> BareLiterals = SearchValues.Create("'<=>]^`|~ACFIJKLOPQRTUVWXZacfijklopqrtuvwxz");

        /// <summary>
        /// True for the ".0", ".00" and ".000" sub-second tokens.
        /// </summary>
        public static bool IsSubSecond(string token)
        {
            return token.Length > 1 && token[0] == '.' && token[1] == '0';
        }

        /// <summary>
        /// The exponent of a number. The "e" of "e+" is the year, and the sign after it is a literal. Excel takes an upper case E and the characters that <see cref="NonAsciiCodes.GetSymbol"/> has for it, also a lower case é.
        /// </summary>
        public static bool IsExponent(string token)
        {
            return token.Length == 2 && token[1] is '+' or '-' && (token[0] == 'E' || NonAsciiCodes.GetSymbol(token[0]) == 'E');
        }

        /// <summary>
        /// A % that scales the number. Excel prints another character that it takes for a % as it is.
        /// </summary>
        public static bool IsPercent(string token)
        {
            return token.Length == 1 && (token[0] == '%' || NonAsciiCodes.GetSymbol(token[0]) == '%');
        }

        public static bool IsLiteral(string token)
        {
            if (token.Length == 0)
                return false;

            // Escapes, quoted text, fill and padding start a longer token
            switch (token[0])
            {
                case '_':
                case '\\':
                case '"':
                case '*':
                    return true;
            }

            if (token.Length != 1)
                return false;

            switch (token[0])
            {
                case ',':
                case '!':
                case '&':
                case '+':
                case '-':
                case '$':
                case '€':
                case '£':
                case '1':
                case '2':
                case '3':
                case '4':
                case '5':
                case '6':
                case '7':
                case '8':
                case '9':
                case '{':
                case '}':
                case '(':
                case ')':
                case ' ':
                    return true;
                default:
                    return IsPercent(token) || IsBareLiteral(token) || IsNonAsciiLiteral(token[0]);
            }
        }

        /// <summary>
        /// Excel prints most characters outside ASCII without quotes, such as ° and 中.
        /// </summary>
        public static bool IsNonAsciiLiteral(char c)
        {
            return c >= 128 && !NonAsciiCodes.Contains(c);
        }

        /// <summary>
        /// The code letter of a date or time, in lower case, or '\0' if the character is not one. It takes -1 for the end of the format.
        /// </summary>
        public static char GetDateCode(int c)
        {
            switch (c)
            {
                case 'y' or 'Y':
                    return 'y';
                case 'm' or 'M':
                    return 'm';
                case 'd' or 'D':
                    return 'd';
                case 'h' or 'H':
                    return 'h';
                case 's' or 'S':
                    return 's';
                case 'g' or 'G':
                    return 'g';
                case 'b' or 'B':
                    return 'b';
                default:
                    return c < 128 ? '\0' : NonAsciiCodes.GetDateCode((char)c);
            }
        }

        public static bool IsBareLiteral(string token)
        {
            return token.Length == 1 && BareLiterals.Contains(token[0]);
        }

        public static bool IsNumberLiteral(string token)
        {
            return
                IsPlaceholder(token) ||
                IsLiteral(token) ||
                token == ".";
        }

        /// <summary>
        /// Excel takes an unquoted digit 1 to 9 as a placeholder when it decides what a comma does.
        /// </summary>
        public static bool IsPlaceholderOrDigit(string token)
        {
            return IsPlaceholder(token) || IsDigit19(token);
        }

        /// <summary>
        /// A placeholder, an unquoted digit 1 to 9 or a decimal point. Excel lays out a number for each of these, and takes a comma right after one as part of the number.
        /// </summary>
        public static bool IsNumberPart(string token)
        {
            return IsPlaceholderOrDigit(token) || token == ".";
        }

        public static bool IsPlaceholder(string token)
        {
            return token == "0" || token == "#" || token == "?";
        }

        public static bool IsGeneral(string token)
        {
            return string.Compare(token, "general", StringComparison.OrdinalIgnoreCase) == 0;
        }

        public static bool IsDatePart(string token)
        {
            if (token.Length == 0)
                return false;

            switch (char.ToLowerInvariant(token[0]))
            {
                case 'y':
                case 'm':
                case 'd':
                case 's':
                case 'h':
                case 'b':
                    return true;
                case 'e':
                    // Era year. An upper case E is not a date code
                    return token[0] == 'e';
                case 'g':
                    return !IsGeneral(token);
                case 'a':
                    return IsAmPm(token) || IsWeekday(token);
                case '[':
                    return IsDurationPart(token);
                default:
                    return false;
            }
        }

        public static bool IsAmPm(string token)
        {
            return string.Equals(token, "am/pm", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(token, "a/p", StringComparison.OrdinalIgnoreCase);
        }

        /// <summary>
        /// The weekday, as in "aaa" or "AAAA". The tokenizer reads fewer than three A as literals.
        /// </summary>
        public static bool IsWeekday(string token)
        {
            return token.Length >= 3 && (token[0] == 'a' || token[0] == 'A') && token[1] == token[0];
        }

        public static bool IsDurationPart(string token)
        {
            if (token.Length < 3 || token[0] != '[')
                return false;

            // One letter repeated, as in [hh]. [Magenta] is a color.
            for (var i = 2; i < token.Length - 1; i++)
            {
                if (char.ToLowerInvariant(token[i]) != char.ToLowerInvariant(token[1]))
                    return false;
            }

            switch (char.ToLowerInvariant(token[1]))
            {
                case 'h':
                case 'm':
                case 's':
                    return true;
                default:
                    return false;
            }
        }

        public static bool IsDigit09(string token)
        {
            return token == "0" || IsDigit19(token);
        }

        public static bool IsDigit19(string token)
        {
            switch (token)
            {
                case "1":
                case "2":
                case "3":
                case "4":
                case "5":
                case "6":
                case "7":
                case "8":
                case "9":
                    return true;
                default:
                    return false;
            }
        }
    }
}
