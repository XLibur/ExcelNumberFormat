using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// The expected values were recorded with Excel 16.

namespace ExcelNumberFormat.Tests
{
    public class DateCodeTests
    {
        private const double Morning = 408.4912697209919;

        [Test]
        [Arguments(0.5, "AM/PMAM/PM", "PM")]
        [Arguments(0.5, "AM/PMAM/PMAM/PM", "PM")]
        [Arguments(0.5, "A/PAM/PM", "PM")]
        [Arguments(0.5, "a/pA/P", "PM")]
        [Arguments(0.5, "AM/PMAM/PM%", "PM%")]
        [Arguments(0.5, "AAA/PAM/PM", "AAPM")]
        [Arguments(Morning, "0AM/PMAM/PM", "408AM")]
        [Arguments(0.5, "AM/PM AM/PM", "PM PM")]
        [Arguments(0.5, "AM/PM\"\"AM/PM", "PMPM")]
        [Arguments(0.5, "AM/PM[Red]AM/PM", "PMPM")]
        public async Task RunOfAmPmPrintsOnce(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(0.5, "A/p", "p")]
        [Arguments(1.0, "A/p", "A")]
        [Arguments(0.5, "a/P", "P")]
        [Arguments(1.0, "a/P", "a")]
        [Arguments(1234.5678, "AAA/p", "AAp")]
        [Arguments(0.5, "[$-411]A/p", "午後")]
        public async Task EachLetterOfShortAmPmKeepsItsCase(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments("abc", "@AM/PM", "abcAM")]
        [Arguments("abc", "AM/PM@", "AMabc")]
        [Arguments("abc", "@A/p", "abcA")]
        [Arguments("abc", "@a/P", "abca")]
        [Arguments("abc", "@am/pma/p", "abcAM")]
        [Arguments("abc", "[$-411]@AM/PM", "abcAM")]
        [Arguments("abc", "@AM/PM/", "abcAM/")]
        [Arguments("abc", "AM/PM.@", "AM.abc")]
        [Arguments("abc", "0;@AM/PM x", "abcAM x")]
        [Arguments("abc", "0;0;0;AM/PM@", "AMabc")]
        public async Task AmPmNextToTextPlaceholder(string value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(0.5, "@AM/PM", "0.5")]
        [Arguments(408.4912697209919, "AM/PM@", "408.4912697")]
        [Arguments(-1.5, "@A/P", "-1.5")]
        [Arguments(0.5, "0;0;0;@AM/PM", "1")]
        public async Task NumberIgnoresTextPlaceholderWithAmPm(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments("h@AM/PM")]
        [Arguments("@AM/PM%")]
        [Arguments("@AM/PM0")]
        [Arguments("@.AM/PM")]
        [Arguments("@/AM/PM")]
        [Arguments("@AM/PM;0")]
        public async Task RejectsTextPlaceholderMix(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }
    }
}
