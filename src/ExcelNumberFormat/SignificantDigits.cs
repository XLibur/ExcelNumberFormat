using System;
using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The magnitude of a number as Excel shows it: 15 significant decimal digits, with only zeros after them.
    /// A power of ten moves the decimal point, so scaling by % or a comma does not round the number again.
    /// </summary>
    internal readonly struct SignificantDigits
    {
        public const int Count = 15;

        private const int MinTieExponent = 5;

        /// <summary>The top 64 bits of 10^-6 to 10^-17, rounded.</summary>
        private static readonly ulong[] NegativePowersOfTen =
        {
            0x8637BD05AF6C69B6, 0xD6BF94D5E57A42BC, 0xABCC77118461CEFD, 0x89705F4136B4A597,
            0xDBE6FECEBDEDD5BF, 0xAFEBFF0BCB24AAFF, 0x8CBCCC096F5088CC, 0xE12E13424BB40E13,
            0xB424DC35095CD80F, 0x901D7CF73AB0ACD9, 0xE69594BEC44DE15B, 0xB877AA3236A4B449,
        };

        private readonly string digits;

        private SignificantDigits(string digits, int exponent)
        {
            this.digits = digits;
            Exponent = exponent;
        }

        /// <summary>The power of ten of the first digit. It is 0 for zero.</summary>
        public int Exponent { get; }

        /// <summary>
        /// Rounds to 15 digits. Excel drops nearly every exact half here, so 123456789012345.5 is 123456789012345.
        /// </summary>
        public static SignificantDigits FromDouble(double value)
        {
            value = Math.Abs(value);

            var text = value.ToString("E15", CultureInfo.InvariantCulture);
            var last = text[Count + 1];
            var rest = last < '5' ? -1 : 1;
            if (last == '5')
            {
                // The 16th digit is itself rounded here. 60 digits are enough to tell a half from its neighbours.
                text = value.ToString("E60", CultureInfo.InvariantCulture);
                rest = string.CompareOrdinal(text, Count + 1, "5" + new string('0', 60 - Count), 0, 61 - Count);
            }

            var digits = string.Concat(text.AsSpan(0, 1), text.AsSpan(2, Count - 1));
            var exponent = int.Parse(text.AsSpan(text.IndexOf('E') + 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture);
            if (rest > 0 || (rest == 0 && RoundsHalfUp(value, exponent, digits)))
            {
                digits = Increment(digits);
                if (digits.Length > Count)
                    exponent++;
            }

            return new SignificantDigits(digits, exponent);
        }

        public SignificantDigits Scale(int powerOfTen) => new SignificantDigits(digits, Exponent + powerOfTen);

        /// <summary>
        /// Prints a fixed number of decimals, rounding half up.
        /// </summary>
        public string ToFixed(int decimals)
        {
            var kept = Take(Exponent + 1 + decimals, out var roundUp);
            if (roundUp)
                kept = Increment(kept);

            kept = kept.PadLeft(decimals + 1, '0');
            return decimals == 0 ? kept : kept.Insert(kept.Length - decimals, ".");
        }

        /// <summary>
        /// Prints all digits up to the last one that is not 0, without an exponent.
        /// </summary>
        public string ToShortest()
        {
            return ToFixed(Math.Max(0, digits.AsSpan().TrimEnd('0').Length - 1 - Exponent));
        }

        /// <summary>
        /// Prints the part before the decimal point, without rounding.
        /// </summary>
        public string ToWhole()
        {
            var kept = Take(Exponent + 1, out _);
            return kept.Length == 0 ? "0" : kept;
        }

        /// <summary>
        /// Whether Excel rounds up a value that is exactly half way between two numbers of 15 digits, which it does for about 1 in 100.
        /// Excel scales the value to 0.1-1 by a 64 bit power of ten, adds half a unit as a 64 bit fraction, 9223 / 2^64 where 9223.37 is exact, and cuts off the rest.
        /// So the half is lost, unless the scaling rounds up by more than the missing part. The steps below give the same result as Excel 16 for 46,000 recorded values.
        /// </summary>
        private static bool RoundsHalfUp(double value, int exponent, string digits)
        {
            // Excel rounded up no half under 100000. From 10^17 up a double cannot be exactly half way.
            var power = exponent - MinTieExponent;
            if (power < 0 || power >= NegativePowersOfTen.Length)
                return false;

            // Nor did it if the next power of two is above the next power of ten
            var binaryExponent = Math.ILogB(value);
            if (Math.ScaleB(1, binaryExponent + 1) > Math.Pow(10, exponent + 1))
                return false;

            var mantissa = (ulong)Math.ScaleB(value, 63 - binaryExponent);
            var scaled = Math.BigMul(mantissa, NegativePowersOfTen[power], out var low);
            var scaledExponent = binaryExponent + Math.ILogB(Math.Pow(10, -exponent - 1)) + 1;
            if (scaled >> 63 == 0)
            {
                scaled = scaled << 1 | low >> 63;
                low <<= 1;
                scaledExponent--;
            }

            if (low >> 63 == 1)
                scaled++;

            var rounded = (UInt128)(scaled >> (-1 - scaledExponent)) + 9223;
            var next = ulong.Parse(digits, CultureInfo.InvariantCulture) + 1;
            return rounded * 1000000000000000UL >= (UInt128)next << 64;
        }

        private string Take(int count, out bool roundUp)
        {
            roundUp = count >= 0 && count < digits.Length && digits[count] >= '5';

            // Zero has no digits before the decimal point, however far it is scaled
            if (count <= 0 || digits[0] == '0')
                return string.Empty;

            return count < digits.Length ? digits.Substring(0, count) : digits.PadRight(count, '0');
        }

        private static string Increment(string digits)
        {
            var end = digits.AsSpan().TrimEnd('9').Length;
            if (end == 0)
                return "1" + new string('0', digits.Length);

            return digits.Substring(0, end - 1) + (char)(digits[end - 1] + 1) + new string('0', digits.Length - end);
        }
    }
}
