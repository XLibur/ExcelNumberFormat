using System.Collections.Generic;
using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Prints the tokens after a denominator, such as the " 0" in "?/12 0" or in "?/? 0".
    /// Excel's rule, found by testing Excel 16: the digits of the denominator that a constant had no room for go to the placeholders here.
    /// Without such digits, a placeholder from the first 0 or # on prints a zero.
    /// A thousands separator in the integer part also separates what a 0 or # prints here: the digits in groups of three, and then the 1st, 4th, 7th zero has one after it.
    /// Excel cannot show the text if a 0 or # comes after the placeholders have run out of digits, unless it continues a run of the same placeholder.
    /// </summary>
    internal class DenominatorSuffixWriter
    {
        private string digits;
        private int nextDigit;

        // Constant digits, or ? of the denominator, that the denominator did not use. Each one gives a zero to a placeholder, before anything else is printed.
        private int unused;

        // The digits still to print, less the placeholders that had none. A ? prints a zero below 0, and a space when this equals the unused digits.
        private int balance;

        // The digits the next 0 or # prints before its own zero, even if some of them were printed already
        private int flushLength;

        private bool afterPoint;

        private readonly bool hasPointBeforeSlash;

        // With a decimal point before the slash, the zeros that a 0 printed without a digit to show. Each one makes a later # or ? print a zero.
        // With the point after the slash instead, Excel makes up for at most one, which the balance tracks.
        private int extraZeros;

        // The thousands separator of the integer part, or null if it has none or there is a decimal point before the slash
        private readonly string groupSeparator;

        // A decimal point ends the thousands separators
        private bool IsGrouped => groupSeparator != null && !afterPoint;

        /// <summary>
        /// Whether Excel cannot show the text, and gives ##### instead.
        /// </summary>
        public bool IsUnprintable { get; private set; }

        /// <param name="digits">The digits of the denominator that a constant had no room for</param>
        /// <param name="unused">The number of constant digits, or of ?, that the denominator did not use</param>
        /// <param name="zeros">The number of ? in the denominator that printed a zero</param>
        /// <param name="afterPoint">Whether there is a decimal point before the slash</param>
        /// <param name="groupSeparator">The thousands separator, if the integer part has one</param>
        public DenominatorSuffixWriter(string digits, int unused, int zeros, bool afterPoint, string groupSeparator = null)
        {
            this.groupSeparator = afterPoint ? null : groupSeparator;
            this.afterPoint = afterPoint;
            hasPointBeforeSlash = afterPoint;
            this.digits = digits;
            this.unused = unused;
            balance = digits.Length + zeros;
            flushLength = digits.Length;
        }

        /// <summary>
        /// Prints the tokens, and returns where the text ends that belongs to the fraction, so that a hidden fraction hides it too: up to the last 0 or # before the first ?,
        /// or up to the denominator digits printed before a decimal point. It is the start of the text if there is neither.
        /// </summary>
        public int Format(List<string> tokens, NumeralSystem numerals, StringBuilder result)
        {
            var fractionEnd = result.Length;
            var firstQuestionMark = tokens.IndexOf("?");
            var hiddenTokens = firstQuestionMark < 0 ? tokens.Count : firstQuestionMark;

            // Once a ? prints a space, the ? directly after it do too. After the decimal point a # is a ? that leaves out the space.
            string blankToken = null;
            string previous = null;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == ",")
                    continue;

                var tokenStart = result.Length;
                var startsRun = token != previous;
                previous = token;

                if (token == "?" || (token == "#" && afterPoint))
                {
                    if (balance == unused && extraZeros == 0)
                        blankToken = token;
                    else if (blankToken != token)
                        blankToken = null;

                    FormatOptionalDigit(blankToken != null, token == "?" ? " " : string.Empty, result);
                    numerals?.ReplaceDigits(result, tokenStart);
                    if (i < hiddenTokens)
                        fractionEnd = result.Length;
                    continue;
                }

                blankToken = null;
                if (Token.IsPlaceholder(token))
                {
                    FormatZero(token, startsRun, result);
                    numerals?.ReplaceDigits(result, tokenStart);
                    if (i < hiddenTokens)
                        fractionEnd = result.Length;
                    continue;
                }

                if (token == ".")
                {
                    if (balance > 0)
                    {
                        if (nextDigit < digits.Length)
                        {
                            FlushDigits(digits.Length - nextDigit, result);
                            numerals?.ReplaceDigits(result, tokenStart);
                            fractionEnd = result.Length;
                        }

                        balance = 0;
                    }

                    afterPoint = true;
                }

                result.Append(Formatter.GetLiteral(token));
            }

            return fractionEnd;
        }

        private void FormatOptionalDigit(bool blank, string blankText, StringBuilder result)
        {
            if (blank)
            {
                balance--;
                result.Append(blankText);
            }
            else if (unused > 0)
            {
                unused--;
                result.Append('0');
            }
            else if (balance > 0)
            {
                balance--;
                result.Append(digits[nextDigit++]);
            }
            else if (extraZeros > 0)
            {
                extraZeros--;
                result.Append('0');
            }
            else
            {
                balance++;
                flushLength++;
                result.Append('0');
            }
        }

        private void FormatZero(string token, bool startsRun, StringBuilder result)
        {
            if (unused > 0)
            {
                // A zero for an unused digit has no separator after it
                if (IsGrouped && balance <= 0)
                    IsUnprintable = true;

                unused--;
                if (!afterPoint)
                    balance--;

                if (token == "0")
                    result.Append('0');
                return;
            }

            if (hasPointBeforeSlash && balance == 0)
            {
                extraZeros++;
            }
            else if (afterPoint)
            {
                balance += balance < 0 ? 1 : -1;
                if (nextDigit < digits.Length)
                {
                    result.Append(digits[nextDigit++]);
                    return;
                }
            }
            else
            {
                if (IsGrouped && startsRun && balance < 0)
                    IsUnprintable = true;

                FlushDigits(flushLength, result);
                AppendSeparatedZero(result);
                return;
            }

            result.Append('0');
        }

        /// <summary>
        /// Prints the digits that are left, and then zeros up to the length. Each character takes one from the balance.
        /// </summary>
        private void FlushDigits(int length, StringBuilder result)
        {
            var count = digits.Length - nextDigit;
            for (var left = count - 1; left >= 0; left--)
            {
                result.Append(digits[digits.Length - 1 - left]);
                balance--;
                if (IsGrouped && left > 0 && left % 3 == 0)
                    result.Append(groupSeparator);
            }

            for (var i = count; i < length; i++)
                AppendSeparatedZero(result);

            digits = string.Empty;
            nextDigit = 0;
            flushLength = 0;
        }

        /// <summary>
        /// Prints a zero past the digits. The balance is 0 for the first one, and Excel puts a separator after every third from there.
        /// </summary>
        private void AppendSeparatedZero(StringBuilder result)
        {
            result.Append('0');
            if (IsGrouped && balance % 3 == 0)
                result.Append(groupSeparator);

            balance--;
        }
    }
}
