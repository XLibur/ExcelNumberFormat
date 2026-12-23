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
    }
}
