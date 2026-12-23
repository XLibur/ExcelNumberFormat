using System.Collections.Generic;
using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Prints the tokens after a denominator, such as the " 0" in "?/12 0" or in "?/? 0".
    /// Excel's rule, found by testing Excel 16: the digits of the denominator that a constant had no room for go to the placeholders here.
    /// Without such digits, a placeholder from the first 0 or # on prints a zero.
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

        /// <param name="digits">The digits of the denominator that a constant had no room for</param>
        /// <param name="unused">The number of constant digits, or of ?, that the denominator did not use</param>
        /// <param name="zeros">The number of ? in the denominator that printed a zero</param>
        /// <param name="afterPoint">Whether there is a decimal point before the slash</param>
        public DenominatorSuffixWriter(string digits, int unused, int zeros, bool afterPoint)
        {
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
        public int Format(List<string> tokens, StringBuilder result)
        {
            var fractionEnd = result.Length;
            var firstQuestionMark = tokens.IndexOf("?");
            var hiddenTokens = firstQuestionMark < 0 ? tokens.Count : firstQuestionMark;

            // Once a ? prints a space, the ? directly after it do too. After the decimal point a # is a ? that leaves out the space.
            string blankToken = null;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == ",")
                    continue;

                if (token == "?" || (token == "#" && afterPoint))
                {
                    if (balance == unused && extraZeros == 0)
                        blankToken = token;
                    else if (blankToken != token)
                        blankToken = null;

                    FormatOptionalDigit(blankToken != null, token == "?" ? " " : string.Empty, result);
                    if (i < hiddenTokens)
                        fractionEnd = result.Length;
                    continue;
                }

                blankToken = null;
                if (Token.IsPlaceholder(token))
                {
                    FormatZero(token, result);
                    if (i < hiddenTokens)
                        fractionEnd = result.Length;
                    continue;
                }

                if (token == ".")
                {
                    if (balance > 0)
                    {
                        balance = 0;
                        if (nextDigit < digits.Length)
                        {
                            FlushDigits(digits.Length - nextDigit, result);
                            fractionEnd = result.Length;
                        }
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

        private void FormatZero(string token, StringBuilder result)
        {
            var hidden = token == "#" && unused > 0;
            if (unused > 0)
            {
                unused--;
                if (!afterPoint)
                    balance--;
            }
            else if (hasPointBeforeSlash && balance == 0)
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
                balance -= flushLength + 1;
                FlushDigits(flushLength, result);
            }

            if (!hidden)
                result.Append('0');
        }

        private void FlushDigits(int length, StringBuilder result)
        {
            var count = digits.Length - nextDigit;
            result.Append(digits, nextDigit, count).Append('0', length - count);
            digits = string.Empty;
            nextDigit = 0;
            flushLength = 0;
        }
    }
}
