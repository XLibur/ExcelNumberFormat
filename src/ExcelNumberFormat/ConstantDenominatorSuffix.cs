using System.Collections.Generic;
using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Prints the tokens after a constant denominator, such as the " 0" in "?/12 0".
    /// Excel's rule, found by testing Excel 16: the digits of the denominator that the constant had no room for go to the placeholders here.
    /// </summary>
    internal class ConstantDenominatorSuffix
    {
        private string digits;
        private int nextDigit;

        // Constant digits that the denominator did not use. Each one gives a zero to a placeholder, before anything else is printed.
        private int unused;

        // The digits still to print, less the placeholders that had none. A ? prints a zero below 0, and a space at 0.
        private int balance;

        // The digits the next 0 or # prints before its own zero, even if some of them were printed already
        private int flushLength;

        private bool afterPoint;

        // A comma that continues a number, or another comma, is not printed. After any other literal it is a literal too.
        private bool afterNumber = true;

        public ConstantDenominatorSuffix(string digits, int unused)
        {
            this.digits = digits;
            this.unused = unused;
            balance = digits.Length;
            flushLength = digits.Length;
        }

        public void Format(List<string> tokens, StringBuilder result)
        {
            // Once a ? prints a space, the ? directly after it do too. After the decimal point a # is a ? that leaves out the space.
            string blankToken = null;
            foreach (var token in tokens)
            {
                if (token == "," && afterNumber)
                    continue;

                afterNumber = Token.IsDigit09(token) || Token.IsPlaceholder(token) || token == "." || token == ",";

                if (token == "?" || (token == "#" && afterPoint))
                {
                    if (unused == 0 && balance == 0)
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
                        FlushDigits(digits.Length - nextDigit, result);
                    }

                    afterPoint = true;
                }

                result.Append(token == "," ? token : Formatter.GetLiteral(token));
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
            new ConstantDenominatorSuffix(string.Empty, 0).Format(tokens.GetRange(0, end), dropped);
            return dropped.Length;
        }

        private void FormatOptionalDigit(bool blank, string blankText, StringBuilder result)
        {
            if (unused > 0)
            {
                unused--;
                result.Append('0');
            }
            else if (blank)
            {
                balance--;
                result.Append(blankText);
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
