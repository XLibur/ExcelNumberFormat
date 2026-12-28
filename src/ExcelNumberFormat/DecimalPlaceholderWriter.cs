using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Prints the placeholders in or after a denominator that also come after a decimal point. Each one takes a digit while there are any.
    /// Excel's rule for the placeholders without a digit, found by testing Excel 16: a 0 prints a zero, a ? a space and a # nothing, and Excel counts them.
    /// A placeholder after a different one, or after a literal, instead makes up for one that was counted, and prints a zero.
    /// So "00#" prints 000 and "0-0#" prints 0-0: the second 0 makes up for the first, and leaves nothing for the #.
    /// </summary>
    internal class DecimalPlaceholderWriter
    {
        private readonly string digits;
        private int nextDigit;

        // The placeholder that Excel counts now, or null if the next one makes up for one that was counted
        private string countedToken;

        /// <summary>
        /// The number of placeholders without a digit that nothing made up for yet.
        /// </summary>
        public int Unmatched { get; private set; }

        public DecimalPlaceholderWriter(string digits, int unmatched)
        {
            this.digits = digits;
            Unmatched = unmatched;
        }

        public void Append(string token, StringBuilder result)
        {
            if (nextDigit < digits.Length)
            {
                result.Append(digits[nextDigit++]);
                return;
            }

            if (Unmatched == 0)
                countedToken = token;
            else if (countedToken != token)
                countedToken = null;

            if (countedToken == null)
            {
                Unmatched--;
                result.Append('0');
                return;
            }

            Unmatched++;
            if (token != "#")
                result.Append(token == "0" ? '0' : ' ');
        }

        /// <summary>
        /// Prints the digits that are left, which another decimal point does.
        /// </summary>
        public void Flush(StringBuilder result)
        {
            result.Append(digits, nextDigit, digits.Length - nextDigit);
            nextDigit = digits.Length;
        }

        /// <summary>
        /// A literal ends a run of the same placeholder.
        /// </summary>
        public void EndRun()
        {
            countedToken = null;
        }
    }
}
