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
        /// A comma between placeholders of the integer part groups its digits. A fraction has no trailing comma scaling.
        /// </summary>
        public bool ThousandSeparator { get; set; }

        public List<string> Numerator { get; set; }

        public List<string> DenominatorPrefix { get; set; }

        public List<string> Denominator { get; set; }

        public int DenominatorConstant { get; set; }

        public List<string> DenominatorSuffix { get; set; }

        public List<string> FractionSuffix { get; set; }

        /// <summary>
        /// Each % anywhere in the section multiplies the value by 100.
        /// </summary>
        public double PercentMultiplier { get; set; }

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

            if (numeratorParts == null || HasThousandSeparator(Enumerable.Reverse(numeratorParts)) || HasThousandSeparator(denominatorParts))
            {
                format = null;
                return false;
            }

            GetNumerator(numeratorParts, out var integerPart, out var integerSuffix, out var numeratorPart);

            if (!TryGetDenominator(denominatorParts, out var denominatorPrefix, out var denominatorPart, out var denominatorConstant, out var denominatorSuffix, out var fractionSuffix))
            {
                format = null;
                return false;
            }

            format = new FractionSection()
            {
                IntegerPart = integerPart,
                IntegerSuffix = integerSuffix,
                ThousandSeparator = integerPart != null && integerPart.IndexOf(",", integerPart.FindIndex(Token.IsPlaceholder)) >= 0,
                Numerator = numeratorPart,
                DenominatorPrefix = denominatorPrefix,
                Denominator = denominatorPart,
                DenominatorConstant = denominatorConstant,
                DenominatorSuffix = denominatorSuffix,
                FractionSuffix = fractionSuffix,
                PercentMultiplier = Math.Pow(100, tokens.FindAll(token => token == "%").Count)
            };

            return true;
        }

        /// <summary>
        /// Excel rejects a comma between the digits next to the slash, as in "#,##0/##". A trailing comma, or one after a literal, is allowed.
        /// </summary>
        /// <param name="tokens">The tokens on one side of the slash, from the slash outwards.</param>
        static bool HasThousandSeparator(IEnumerable<string> tokens)
        {
            var hasDigit = false;
            var hasComma = false;
            foreach (var token in tokens)
            {
                if (Token.IsPlaceholder(token) || Token.IsDigit19(token))
                {
                    if (hasComma)
                        return true;
                    hasDigit = true;
                }
                else if (hasDigit)
                {
                    if (token != ",")
                        return false;
                    hasComma = true;
                }
            }

            return false;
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

        static bool TryGetDenominator(List<string> tokens, out List<string> denominatorPrefix, out List<string> denominatorPart, out int denominatorConstant, out List<string> denominatorSuffix, out List<string> fractionSuffix)
        {
            var index = 0;
            var hasPlaceholder = false;
            var hasConstant = false;

            var constant = new StringBuilder();

            // Read literals until the first number placeholder or digit
            while (index < tokens.Count)
            {
                var token = tokens[index];
                if (Token.IsPlaceholder(token))
                {
                    hasPlaceholder = true;
                    break;
                }
                else
                if (Token.IsDigit19(token))
                {
                    hasConstant = true;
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

            // Excel rejects a constant of more than 5 digits
            denominatorConstant = 0;
            if (hasConstant && (constant.Length > 5 || !int.TryParse(constant.ToString(), NumberStyles.None, CultureInfo.InvariantCulture, out denominatorConstant)))
            {
                denominatorPrefix = null;
                denominatorPart = null;
                denominatorSuffix = null;
                fractionSuffix = null;
                return false;
            }

            if (denominatorIndex > 0)
                denominatorPrefix = tokens.GetRange(0, denominatorIndex);
            else
                denominatorPrefix = null;

            denominatorPart = tokens.GetRange(denominatorIndex, index - denominatorIndex);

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
    }
}