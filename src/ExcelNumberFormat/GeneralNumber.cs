using System;
using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// A number as Excel's General shows it: rounded to fit 11 characters, in fixed or scientific notation.
    /// </summary>
    internal static class GeneralNumber
    {
        private const int Width = 11;

        public static string Format(double value, CultureInfo culture)
        {
            if (double.IsNaN(value) || double.IsInfinity(value))
                return value.ToString("G15", culture);

            if (value == 0)
                return "0";

            var info = NumberFormatInfo.GetInstance(culture);

            // The sign does not count toward the 11 characters
            var sign = value < 0 ? info.NegativeSign : "";

            var s = Math.Abs(value).ToString("E14", CultureInfo.InvariantCulture);
            var digits = (s.Substring(0, 1) + s.Substring(2, 14)).TrimEnd('0');
            var exponent = int.Parse(s.Substring(17), CultureInfo.InvariantCulture);

            var fixedDigits = exponent >= 0
                ? (exponent + 1 > Width ? 0 : exponent + 1 == Width ? Width : Width - 1)
                : Width - 1 + exponent;

            // Excel keeps 5 digits, not 6, once the exponent has three digits, even for -99 and 99
            var scientificDigits = Math.Abs(exponent) >= 99 ? 5 : 6;

            if (fixedDigits > 0 && (digits.Length <= fixedDigits || fixedDigits >= scientificDigits))
            {
                var (d, e) = Round(digits, exponent, fixedDigits);
                var text = Fixed(d, e);
                if (text.Length <= Width)
                    return sign + text.Replace(".", info.NumberDecimalSeparator);
            }

            var (sd, se) = Round(digits, exponent, scientificDigits);
            return sign + Scientific(Fixed(sd, 0), se, info);
        }

        /// <summary>
        /// A number as General shows it with a numeral shape such as [DBNum1]: 15 significant digits, with an exponent only if the text gets too long without one.
        /// </summary>
        public static string FormatLong(double value, CultureInfo culture)
        {
            if (double.IsNaN(value) || double.IsInfinity(value))
                return Format(value, culture);

            var info = NumberFormatInfo.GetInstance(culture);
            var number = SignificantDigits.FromDouble(value);
            var text = number.ToShortest();
            if (text.Length > Formatter.MaxTextLength)
                text = Scientific(number.Scale(-number.Exponent).ToShortest(), number.Exponent, info);
            else
                text = text.Replace(".", info.NumberDecimalSeparator);

            return value < 0 ? info.NegativeSign + text : text;
        }

        private static string Scientific(string mantissa, int exponent, NumberFormatInfo info)
        {
            var sign = exponent < 0 ? info.NegativeSign : info.PositiveSign;
            return mantissa.Replace(".", info.NumberDecimalSeparator) + "E" + sign + Math.Abs(exponent).ToString("00", CultureInfo.InvariantCulture);
        }

        /// <summary>
        /// Rounds the significant digits half up to at most <paramref name="keep"/> digits, with trailing zeros trimmed.
        /// </summary>
        private static (string Digits, int Exponent) Round(string digits, int exponent, int keep)
        {
            if (digits.Length <= keep)
                return (digits, exponent);

            var kept = digits.Substring(0, keep).ToCharArray();
            if (digits[keep] >= '5')
            {
                var i = keep - 1;
                while (i >= 0 && kept[i] == '9')
                {
                    kept[i] = '0';
                    i--;
                }

                if (i < 0)
                    return ("1", exponent + 1);

                kept[i]++;
            }

            return (new string(kept).TrimEnd('0'), exponent);
        }

        private static string Fixed(string digits, int exponent)
        {
            if (exponent < 0)
                return "0." + new string('0', -exponent - 1) + digits;

            var integerDigits = exponent + 1;
            if (digits.Length <= integerDigits)
                return digits.PadRight(integerDigits, '0');

            return digits.Substring(0, integerDigits) + "." + digits.Substring(integerDigits);
        }
    }
}
