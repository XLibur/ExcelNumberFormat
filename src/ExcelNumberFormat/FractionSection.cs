using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace ExcelNumberFormat
{
    internal class FractionSection
    {
        public List<string> IntegerPart { get; set; }

        /// <summary>
        /// The literals between the integer part and the numerator, such as the space in "# ?/?".
        /// </summary>
        public List<string> IntegerSuffix { get; set; }

        /// <summary>
        /// A comma between placeholders of the integer part groups its digits. A trailing comma changes <see cref="Scale"/> instead.
        /// </summary>
        public bool ThousandSeparator { get; set; }

        public List<string> Numerator { get; set; }

        public List<string> DenominatorPrefix { get; set; }

        public List<string> Denominator { get; set; }

        /// <summary>
        /// The constant denominator as written, or 0 if the denominator has placeholders.
        /// </summary>
        public int DenominatorConstant { get; set; }

        /// <summary>
        /// The number Excel divides by for a constant denominator. A later number in the section replaces the constant.
        /// </summary>
        public uint DenominatorValue { get; set; }

        public List<string> DenominatorSuffix { get; set; }

        public List<string> FractionSuffix { get; set; }

        /// <summary>
        /// The value is multiplied by this before it is split into a fraction.
        /// </summary>
        public double Scale { get; set; }

        static public bool TryParse(List<string> tokens, out FractionSection format)
        {
            List<string> numeratorParts = null;
            List<string> denominatorParts = null;

            for (var i = 0; i < tokens.Count; i++)
            {
                var part = tokens[i];
                if (part == "/")
                {
                    numeratorParts = tokens.GetRange(0, i);
                    i++;
                    denominatorParts = tokens.GetRange(i, tokens.Count - i);
                    break;
                }
            }

            if (numeratorParts == null)
            {
                format = null;
                return false;
            }

            PrintCommasAfterLiterals(numeratorParts, "");
            PrintCommasAfterLiterals(denominatorParts, "/");

            GetNumerator(numeratorParts, out var integerPart, out var integerSuffix, out var numeratorPart);

            if (!TryGetDenominator(denominatorParts, out var denominatorPrefix, out var denominatorPart, out var denominatorConstant, out var denominatorValue, out var denominatorSuffix, out var fractionSuffix))
            {
                format = null;
                return false;
            }

            format = new FractionSection()
            {
                IntegerPart = integerPart,
                IntegerSuffix = integerSuffix,
                ThousandSeparator = integerPart != null && Parser.HasThousandSeparator(integerPart),
                Numerator = numeratorPart,
                DenominatorPrefix = denominatorPrefix,
                Denominator = denominatorPart,
                DenominatorConstant = denominatorConstant,
                DenominatorValue = denominatorValue,
                DenominatorSuffix = denominatorSuffix,
                FractionSuffix = fractionSuffix,
                Scale = GetScale(tokens)
            };

            return true;
        }

        /// <summary>
        /// Whether Excel accepts a section with a /, other than a date. Excel's rules, found by testing Excel 16:
        /// the section has one fraction and no exponent, with a digit, placeholder or decimal point before the slash, and a digit or placeholder after it.
        /// The numerator and the integer part have no placeholder after a decimal point, and the denominator has no decimal point.
        /// The denominator is either placeholders or a constant of up to 5 digits.
        /// </summary>
        public static bool IsValid(List<string> tokens)
        {
            // Everything from a colon on is literal text, unless a digit or an exponent follows
            var colon = tokens.IndexOf(":");
            if (colon >= 0)
            {
                if (tokens.FindIndex(colon, token => Token.IsPlaceholderOrDigit(token) || Token.IsExponent(token)) >= 0)
                    return false;

                tokens = tokens.GetRange(0, colon);
            }

            var slash = tokens.IndexOf("/");
            if (slash < 0)
                return true;

            if (tokens.LastIndexOf("/") != slash || tokens.Exists(Token.IsExponent))
                return false;

            var before = tokens.GetRange(0, slash);
            var numeratorEnd = before.FindLastIndex(Token.IsNumberPart) + 1;
            if (numeratorEnd == 0)
                return false;

            var numeratorStart = before.FindLastIndex(numeratorEnd - 1, token => !Token.IsNumberPart(token) && token != ",") + 1;
            var integerPart = before.GetRange(0, numeratorStart);
            var numerator = before.GetRange(numeratorStart, numeratorEnd - numeratorStart);
            if (HasPlaceholderAfterPoint(integerPart) || HasPlaceholderAfterPoint(numerator) || HasThousandSeparator(numerator, integerPart.Contains(".")))
                return false;

            var denominatorStart = tokens.FindIndex(slash, Token.IsNumberPart);
            if (denominatorStart < 0)
                return false;

            var denominator = tokens.Skip(denominatorStart).TakeWhile(token => Token.IsNumberPart(token) || token == ",").ToList();
            if (denominator.Contains(".") || HasThousandSeparator(denominator, before.Contains(".")))
                return false;

            denominator.RemoveAll(token => token == ",");
            return denominator.TrueForAll(Token.IsPlaceholder) || (denominator.TrueForAll(Token.IsDigit09) && denominator.Count <= 5);
        }

        static bool HasPlaceholderAfterPoint(List<string> tokens)
        {
            var point = tokens.IndexOf(".");
            return point >= 0 && tokens.FindIndex(point, Token.IsPlaceholder) >= 0;
        }

        /// <summary>
        /// Excel rejects a comma between the digits next to the slash, as in "#,##0/##". After a decimal point a comma does not separate thousands, and is allowed.
        /// </summary>
        static bool HasThousandSeparator(List<string> tokens, bool afterPoint)
        {
            var hasDigit = false;
            var hasComma = false;
            foreach (var token in tokens)
            {
                if (token == ".")
                    return false;

                if (token == ",")
                {
                    hasComma = hasDigit;
                }
                else
                {
                    if (hasComma && !afterPoint)
                        return true;
                    hasDigit = true;
                }
            }

            return false;
        }

        /// <summary>
        /// Each % multiplies the value by 100, and each comma between a placeholder and the decimal point, or after the last placeholder, divides it by 1000.
        /// Excel, found by testing Excel 16, keeps the power of ten in 8 unsigned bits here, so a lone comma multiplies by 10^253. "?/?,%%" is 10^1.
        /// </summary>
        static double GetScale(List<string> tokens)
        {
            var decimalPoint = tokens.IndexOf(".", tokens.IndexOf("/"));
            var last = tokens.FindLastIndex(Token.IsPlaceholderOrDigit);
            var commas = 0;
            if (last > decimalPoint)
            {
                for (var i = last + 1; i < tokens.Count && tokens[i] == ","; i++)
                    commas++;
            }

            if (decimalPoint >= 0)
            {
                var beforePoint = tokens.FindLastIndex(decimalPoint - 1, token => token != ",");
                if (Token.IsPlaceholderOrDigit(tokens[beforePoint]))
                    commas += decimalPoint - 1 - beforePoint;
            }

            var power = 2 * tokens.FindAll(token => token == "%").Count - 3 * commas;
            return Math.Pow(10, power & 0xFF);
        }

        /// <summary>
        /// A comma after a placeholder, a digit or another comma prints nothing. Excel prints any other comma, so make it a literal.
        /// </summary>
        static void PrintCommasAfterLiterals(List<string> tokens, string previous)
        {
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == "," && previous != "," && previous != "." && !Token.IsPlaceholderOrDigit(previous))
                    tokens[i] = "\",\"";

                previous = token;
            }
        }

        static void GetNumerator(List<string> tokens, out List<string> integerPart, out List<string> integerSuffix, out List<string> numeratorPart)
        {
            var hasPlaceholder = false;
            var hasSpace = false;
            var hasIntegerPart = false;
            var numeratorIndex = -1;
            var integerEndIndex = -1;
            var index = tokens.Count - 1;
            while (index >= 0)
            {
                var token = tokens[index];
                if (Token.IsPlaceholder(token))
                {
                    hasPlaceholder = true;

                    if (hasSpace)
                    {
                        hasIntegerPart = true;
                        integerEndIndex = index + 1;
                        break;
                    }
                }
                else
                {
                    if (hasPlaceholder && !hasSpace)
                    {
                        // First time we get here marks the end of the integer part
                        hasSpace = true;
                        numeratorIndex = index + 1;
                    }
                }
                index--;
            }

            if (hasIntegerPart)
            {
                integerPart = tokens.GetRange(0, integerEndIndex);
                integerSuffix = tokens.GetRange(integerEndIndex, numeratorIndex - integerEndIndex);
                numeratorPart = tokens.GetRange(numeratorIndex, tokens.Count - numeratorIndex);
            }
            else
            {
                integerPart = null;
                integerSuffix = null;
                numeratorPart = tokens;
            }
        }

        static bool TryGetDenominator(List<string> tokens, out List<string> denominatorPrefix, out List<string> denominatorPart, out int denominatorConstant, out uint denominatorValue, out List<string> denominatorSuffix, out List<string> fractionSuffix)
        {
            var index = 0;
            var hasPlaceholder = false;
            var hasConstant = false;

            var constant = new StringBuilder();
            denominatorValue = 0;

            // A comma between two digits, as in "#./#,#", is not part of the denominator
            for (var i = tokens.Count - 2; i > 0; i--)
            {
                if (tokens[i] == "," && Token.IsPlaceholderOrDigit(tokens[i + 1]) && (tokens[i - 1] == "," || Token.IsPlaceholderOrDigit(tokens[i - 1])))
                    tokens.RemoveAt(i);
            }

            // Read literals until the first number placeholder or digit
            while (index < tokens.Count)
            {
                var token = tokens[index];

                // Zeros directly before another digit belong to the constant: "?/012" divides by 12, but "?/0 12" has a placeholder
                var firstNonZero = tokens.FindIndex(index, t => t != "0");
                if (firstNonZero >= 0 && Token.IsDigit19(tokens[firstNonZero]))
                {
                    hasConstant = true;
                    break;
                }
                else
                if (Token.IsPlaceholder(token))
                {
                    hasPlaceholder = true;
                    break;
                }
                index++;
            }

            if (!hasPlaceholder && !hasConstant)
            {
                denominatorPrefix = null;
                denominatorPart = null;
                denominatorConstant = 0;
                denominatorSuffix = null;
                fractionSuffix = null;
                return false;
            }

            // The denominator starts here, keep the index
            var denominatorIndex = index;

            // Read placeholders or digits in sequence
            while (index < tokens.Count)
            {
                var token = tokens[index];
                if (hasPlaceholder && Token.IsPlaceholder(token))
                {
                    ; // OK
                }
                else
                if (hasConstant && (Token.IsDigit09(token)))
                {
                    constant.Append(token);
                }
                else
                {
                    break;
                }
                index++;
            }

            // 'index' is now at the first token after the denominator placeholders.
            // The remaining, if anything, is to be treated in one or two parts:
            // Any ultimately terminating literals are considered the "Fraction suffix".
            // Anything between the denominator and the fraction suffix is the "Denominator suffix".
            // Placeholders in the denominator suffix are treated as insignificant zeros.

            // Scan backwards to determine the fraction suffix
            int fractionSuffixIndex = tokens.Count;
            while (fractionSuffixIndex > index)
            {
                var token = tokens[fractionSuffixIndex - 1];
                if (Token.IsPlaceholder(token))
                {
                    break;
                }

                fractionSuffixIndex--;
            }

            // Finally extract the detected token ranges

            denominatorConstant = hasConstant ? int.Parse(constant.ToString(), NumberStyles.None, CultureInfo.InvariantCulture) : 0;

            if (denominatorIndex > 0)
                denominatorPrefix = tokens.GetRange(0, denominatorIndex);
            else
                denominatorPrefix = null;

            denominatorPart = tokens.GetRange(denominatorIndex, index - denominatorIndex);

            if (hasConstant)
                denominatorValue = GetDenominatorValue(tokens, denominatorIndex);

            if (index < fractionSuffixIndex)
                denominatorSuffix = tokens.GetRange(index, fractionSuffixIndex - index);
            else
                denominatorSuffix = null;

            if (fractionSuffixIndex < tokens.Count)
                fractionSuffix = tokens.GetRange(fractionSuffixIndex, tokens.Count - fractionSuffixIndex);
            else
                fractionSuffix = null;

            return true;
        }

        /// <summary>
        /// Excel's rule, found by testing Excel 16: the last run of digits and placeholders gives the value. Only a literal ends a run.
        /// 0.3 with "?/12 34" is 10/12 34, because 0.3 * 34 is 10. A run without digits, as in "?/12 ?", gives 0.
        /// After a decimal point each digit adds to the value, up to the first placeholder.
        /// </summary>
        static uint GetDenominatorValue(List<string> tokens, int startIndex)
        {
            ulong value = 0;
            var inRun = false;
            var afterPoint = false;
            var closed = false;

            for (var i = startIndex; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == ",")
                    continue;

                if (!Token.IsDigit09(token) && !Token.IsPlaceholder(token) && token != ".")
                {
                    inRun = false;
                    continue;
                }

                if (!inRun)
                {
                    value = 0;
                    inRun = true;
                    afterPoint = false;
                    closed = false;
                }

                if (token == ".")
                    afterPoint = true;
                else if (afterPoint && Token.IsPlaceholder(token))
                    closed = true;
                else if (Token.IsDigit09(token) && !closed)
                    value = Math.Min(value * (afterPoint ? 1u : 10u) + (ulong)(token[0] - '0'), uint.MaxValue);
            }

            return (uint)value;
        }
    }
}