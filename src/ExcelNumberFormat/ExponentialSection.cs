using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class ExponentialSection
    {
        public List<string> BeforeDecimal { get; set; }

        public bool DecimalSeparator { get; set; }

        public List<string> AfterDecimal { get; set; }

        /// <summary>
        /// A thousands separator in the mantissa makes room for at least 4 digits before the decimal point, and also groups the digits of the exponent.
        /// </summary>
        public bool ThousandSeparator { get; set; }

        public string ExponentialToken { get; set; }

        /// <summary>
        /// The literals between the E and the sign of the exponent. Excel puts the sign right before the first digit.
        /// </summary>
        public List<string> PowerPrefix { get; set; }

        /// <summary>
        /// The digits of the exponent. Without a placeholder, as in "0E+1", the exponent is not shown.
        /// </summary>
        public List<string> Power { get; set; }

        /// <summary>
        /// What follows a decimal point in the exponent, or null if it has none. The exponent is a whole number, so its placeholders have no digits to show.
        /// </summary>
        public List<string> PowerAfterDecimal { get; set; }

        public static bool TryParse(List<string> tokens, out ExponentialSection format)
        {
            format = null;

            string exponentialToken;

            int partCount = Parser.ParseNumberTokens(tokens, 0, out var beforeDecimal, out var decimalSeparator, out var afterDecimal);

            // Excel rejects a mantissa of only literals
            if (partCount == 0 || !tokens.GetRange(0, partCount).Exists(Token.IsNumberPart))
                return false;

            int position = partCount;
            if (position < tokens.Count && Token.IsExponent(tokens[position]))
            {
                exponentialToken = tokens[position];
                position++;
            }
            else
            {
                return false;
            }

            var power = tokens.GetRange(position, tokens.Count - position);

            // Excel rejects a second E
            if (power.Exists(Token.IsExponent))
                return false;

            List<string> powerAfterDecimal = null;
            var decimalPoint = power.IndexOf(".");
            if (decimalPoint >= 0)
            {
                powerAfterDecimal = power.GetRange(decimalPoint + 1, power.Count - decimalPoint - 1);
                power = Parser.AddImpliedPlaceholder(power.GetRange(0, decimalPoint));
            }

            // Excel rejects an exponent without digits. It also rejects one with a thousands separator,
            // but after a decimal point in the mantissa a comma does not separate thousands: 0E+0,0 is invalid, 0.0E+0,0 is not.
            var firstDigit = power.FindIndex(Token.IsPlaceholderOrDigit);
            if (firstDigit < 0 || (!decimalSeparator && Parser.HasThousandSeparator(power)))
                return false;

            format = new ExponentialSection()
            {
                BeforeDecimal = beforeDecimal,
                DecimalSeparator = decimalSeparator,
                AfterDecimal = afterDecimal,
                ThousandSeparator = beforeDecimal != null && Parser.HasThousandSeparator(beforeDecimal),
                ExponentialToken = exponentialToken,
                PowerPrefix = power.GetRange(0, firstDigit),
                Power = power.GetRange(firstDigit, power.Count - firstDigit),
                PowerAfterDecimal = powerAfterDecimal
            };

            return true;
        }
    }
}