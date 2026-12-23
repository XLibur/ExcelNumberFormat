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

        /// <param name="digits">The digits of the denominator that a constant had no room for</param>
        /// <param name="unused">The number of constant digits, or of ?, that the denominator did not use</param>
        /// <param name="zeros">The number of ? in the denominator that printed a zero</param>
        /// <param name="afterPoint">Whether there is a decimal point before the slash</param>
        public DenominatorSuffixWriter(string digits, int unused, int zeros, bool afterPoint)
        {
            this.afterPoint = afterPoint;
            this.digits = digits;
            this.unused = unused;
            balance = digits.Length + zeros;
            flushLength = digits.Length;
        }

        /// <summary>
        /// Where the text ends that a hidden fraction blanks in the last formatted tokens: up to the denominator digits printed before a decimal point. It is 0 if there are none.
        /// </summary>
        public int HiddenEnd { get; private set; }

        public void Format(List<string> tokens, StringBuilder result)
        {
            HiddenEnd = 0;

            // Once a ? prints a space, the ? directly after it do too. After the decimal point a # is a ? that leaves out the space.
            string blankToken = null;
            foreach (var token in tokens)
            {
                if (token == ",")
                    continue;

                if (token == "?" || (token == "#" && afterPoint))
                {
                    if (balance == unused)
                        blankToken = token;
                    else if (blankToken != token)
                        blankToken = null;

                    FormatOptionalDigit(blankToken != null, token == "?" ? " " : string.Empty, result);
                    continue;
                }

                blankToken = null;
                if (Token.IsPlaceholder(token))
                {
                    FormatZero(token, result);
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
                            HiddenEnd = result.Length;
                        }
                    }

                    afterPoint = true;
                }

                result.Append(Formatter.GetLiteral(token));
            }
        }

        /// <summary>
        /// The length that a hidden fraction drops from the suffix when no other ? pads it: up to the last 0 or # before the first ?.
        /// </summary>
        public static int GetDroppedLength(List<string> tokens)
        {
            var firstQuestionMark = tokens.IndexOf("?");
            var end = tokens.GetRange(0, firstQuestionMark < 0 ? tokens.Count : firstQuestionMark).FindLastIndex(Token.IsPlaceholder) + 1;
            var dropped = new StringBuilder();
            new DenominatorSuffixWriter(string.Empty, 0, 0, false).Format(tokens.GetRange(0, end), dropped);
            return dropped.Length;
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
