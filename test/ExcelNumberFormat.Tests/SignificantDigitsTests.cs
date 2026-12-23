using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    public class SignificantDigitsTests
    {
        // Recorded with Excel 16, which keeps 15 digits before it rounds and drops an exact half there
        [Test]
        [Arguments(123456789012345.5, "0", "123456789012345")]
        [Arguments(123456789012344.5, "0", "123456789012344")]
        [Arguments(999999999999999.5, "0", "999999999999999")]
        [Arguments(1234567890123455D, "0", "1234567890123450")]
        [Arguments(12345678901234550D, "0", "12345678901234500")]
        [Arguments(1234567890123.125, "0", "1234567890123")]
        [Arguments(123456789012345.5, "0%", "12345678901234500%")]
        [Arguments(123456789012345.5, "0.0", "123456789012345.0")]
        [Arguments(123456789012345.5, "#,##0", "123,456,789,012,345")]
        [Arguments(123456789012345.5, "# ?/1", "123456789012345    ")]
        [Arguments(123456789012345.5, "0.00000000000000E+00", "1.23456789012345E+14")]
        [Arguments(123456789012345.62, "0", "123456789012346")]
        [Arguments(-123456789012345.5, "0", "-123456789012345")]
        public async Task HalfAfterFifteenDigitsIsDropped(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16. Its arithmetic rounds a few exact halves up.
        [Test]
        [Arguments(545262077059301.5, "0", "545262077059302")]
        [Arguments(-545262077059301.5, "0", "-545262077059302")]
        [Arguments(545262077059301.5, "0 5%", "54526207705930200 5%")]
        [Arguments(514524345447036.5, "0", "514524345447037")]
        [Arguments(506853377873.5625, "0.0000000000000000", "506853377873.5630000000000000")]
        [Arguments(54226562134.40625, "0.0000000000000000", "54226562134.4063000000000000")]
        [Arguments(6666590475.109375, "0.0000000000000000", "6666590475.1093800000000000")]
        [Arguments(64395291.90234375, "0.0000000000000000", "64395291.9023438000000000")]
        [Arguments(486560.4482421875, "0.0000000000000000", "486560.4482421880000000")]
        [Arguments(5705205806569.875, "0.0000000000000000", "5705205806569.8800000000000000")]
        public async Task HalfAfterFifteenDigitsIsRoundedUp(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(1.5E+28, "0%", "1500000000000000000000000000000%")]
        [Arguments(1.5E+30, "0", "1500000000000000000000000000000")]
        [Arguments(8E+28, "0", "80000000000000000000000000000")]
        [Arguments(1.5E+30, "0%", "150000000000000000000000000000000%")]
        [Arguments(1.2345678901234568E+17, "0", "123456789012346000")]
        [Arguments(1E-300, "0.0E+0", "1.0E-300")]
        [Arguments(1.7E-300, "0.00000000000000000E+00", "1.70000000000000000E-300")]
        public async Task DigitsAfterTheFifteenthAreZeros(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(0, "0.0000000000000000%", "0.0000000000000000%")]
        [Arguments(0, "#.################%", ".%")]
        [Arguments(0, "0%%%%%%%%", "0%%%%%%%%")]
        [Arguments(0.5, "0%%%%%%%%", "5000000000000000%%%%%%%%")]
        public async Task ScaledZeroHasOneDigit(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16. The whole part is that of the value rounded to 15 digits, the fraction is that of the value as it is.
        [Test]
        [Arguments(123456789012345.6, "# ?/?", "123456789012346 3/5")]
        [Arguments(1234567890123456.5, "# ?/2", "1234567890123460 1/2")]
        [Arguments(1234567890123455D, "# ?/2", "1234567890123450    ")]
        [Arguments(12345678901234.96, "# ??/??", "12345678901235 49/51")]
        [Arguments(12345678901234.96, "# ?/2", "12345678901235    ")]
        [Arguments(12345678901234.94, "# ?/2%", "1234567890123490    %")]
        [Arguments(1234567890123456.5, "#,##0 ?/2", "1,234,567,890,123,460 1/2")]
        [Arguments(999999999999999.6, "# ?/8", "1000000000000000 5/8")]
        [Arguments(1234567890123455D, "0 0/1", "1234567890123450 0/1")]
        [Arguments(99.99999999999999, "# ?/2", "100    ")]
        public async Task WholePartOfAFractionHasFifteenDigits(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
