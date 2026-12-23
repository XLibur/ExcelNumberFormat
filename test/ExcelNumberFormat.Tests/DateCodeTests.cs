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

        [Test]
        [Arguments(Morning, ":.0", ":.7")]
        [Arguments(Morning, ":.00", ":.70")]
        [Arguments(Morning, ":.000", ":.704")]
        [Arguments(1234.5678, "x:.0", "x:.9")]
        [Arguments(Morning, ": .0", ": .7")]
        [Arguments(Morning, ":..0", ":..7")]
        [Arguments(Morning, ":/.0", ":/.7")]
        [Arguments(Morning, ":.0:.0", ":.7:.7")]
        [Arguments(Morning, ":.0;-:.0", ":.7")]
        [Arguments(-1.5, ":.0", "-1.5")]
        [Arguments(2958466.0, ":.0", "2958466")]
        [Arguments(Morning, ":.", ":.")]
        public async Task SubSecondAfterColonIsADate(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(Morning, "s.0 x", "25.7 x")]
        [Arguments(Morning, "mm:ss.0 x", "47:25.7 x")]
        [Arguments(Morning, "x s.0", "x 25.7")]
        [Arguments(Morning, "[h]:mm:ss.0 f", "9803:47:25.7 f")]
        [Arguments(Morning, "s.0 <", "25.7 <")]
        public async Task LettersPrintNextToSubSeconds(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(":.0000")]
        [Arguments("0:.0")]
        [Arguments(":0")]
        [Arguments(":.#")]
        [Arguments(":.-0")]
        [Arguments(":%.0")]
        [Arguments(":.0%")]
        [Arguments(":.0@")]
        [Arguments(":.0E+0")]
        [Arguments(".:.0")]
        [Arguments("/:.0")]
        [Arguments(".0 x s")]
        [Arguments("s.0 x0")]
        public async Task RejectsSubSecondsWithoutAColonOrDate(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Excel shows an m as the minute when it is the first one after an hour or a second, or the last code before a second
        [Test]
        [Arguments(Morning, "h d m", "11 11 47")]
        [Arguments(Morning, "h aaa m", "11 Mon 47")]
        [Arguments(Morning, "s m", "26 47")]
        [Arguments(Morning, "ss yyyy-mm", "26 1901-47")]
        [Arguments(Morning, "m .0", "47 .7")]
        [Arguments(Morning, "d.0 m", "11.7 47")]
        [Arguments(Morning, "m AM/PM s", "47 AM 26")]
        [Arguments(Morning, "m d s", "2 11 26")]
        [Arguments(Morning, "h:mm:ss d/m/yyyy", "11:47:26 11/2/1901")]
        [Arguments(Morning, "h m s m", "11 47 26 2")]
        [Arguments(Morning, "h m m s", "11 47 47 26")]
        [Arguments(Morning, "h m m", "11 47 2")]
        [Arguments(Morning, "m m:ss", "2 47:26")]
        [Arguments(Morning, "h m h m", "11 47 11 47")]
        [Arguments(Morning, "h mmm m", "11 Feb 47")]
        public async Task MinuteOrMonth(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(Morning, "[$-411]ddd", "月")]
        [Arguments(Morning, "[$-411]dddd", "月曜日")]
        [Arguments(Morning, "[$-407]ddd", "Mo")]
        [Arguments(Morning, "[$-407]dddd", "Montag")]
        [Arguments(Morning, "[$-804]ddd", "周一")]
        [Arguments(Morning, "[$-409]ddd", "Mon")]
        [Arguments(Morning, "[$-411]ddd;@", "月")]
        [Arguments(1.0, "[$-411]ddd", "日")]
        [Arguments(Morning, "ddddd", "Monday")]
        public async Task WeekdayFollowsLocaleCode(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel used the long date of English (Australia)
        [Test]
        [Arguments(0.0, "[$-F800]aaa", "Saturday, 0 January 1900")]
        [Arguments(1.0, "[$-F800]aaa", "Sunday, 1 January 1900")]
        [Arguments(59.0, "[$-F800]yyyy", "Tuesday, 28 February 1900")]
        [Arguments(60.0, "[$-F800]yyyy", "Wednesday, 29 February 1900")]
        [Arguments(61.0, "[$-F800]yyyy", "Thursday, 1 March 1900")]
        [Arguments(Morning, "[$-F800]aaa", "Monday, 11 February 1901")]
        public async Task SystemLongDateInEarly1900(double value, string format, string expected)
        {
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.DateTimeFormat.LongDatePattern = "dddd, d MMMM yyyy";
            await Assert.That(Format(value, format, culture)).IsEqualTo(expected);
        }

        [Test]
        public async Task SystemLongDateKeepsThePatternOfTheCulture()
        {
            var culture = (CultureInfo)CultureInfo.InvariantCulture.Clone();
            culture.DateTimeFormat.LongDatePattern = "ddd'day' dd 'd' \\d d.M.yyyy";
            await Assert.That(Format(60.0, "[$-F800]yyyy", culture)).IsEqualTo("Wedday 29 d d 29.2.1900");
        }

        [Test]
        public async Task SystemLongDateRoundsToTheSecond()
        {
            await Test(2958465.999995, "[$-F800]yyyy.0", "2958465.999995");
        }

        [Test]
        [Arguments(Morning, "ý", "01")]
        [Arguments(45001.70833, "Ý", "23")]
        [Arguments(Morning, "ýýýý", "1901")]
        [Arguments(Morning, "ýy", "01")]
        [Arguments(Morning, "ĥĥ:ḿḿ:şş", "11:47:26")]
        [Arguments(Morning, "đđđ", "Mon")]
        [Arguments(Morning, "ḿḿḿ", "Feb")]
        [Arguments(Morning, "[ĥ]:mm", "9803:47")]
        [Arguments(Morning, "š.00 x", "25.70 x")]
        [Arguments(Morning, "aaaý", "Mon01")]
        [Arguments(Morning, "[$-411]ĝe", "M34")]
        [Arguments(Morning, "\"ý\"\\ý", "ýý")]
        [Arguments(Morning, "ĥ AM/PM", "11 AM")]
        public async Task LettersThatExcelTakesForDateCodes(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(Morning, "yY", "01")]
        [Arguments(Morning, "Yyyy", "1901")]
        [Arguments(Morning, "dD", "11")]
        [Arguments(Morning, "mmM", "Feb")]
        [Arguments(Morning, "hH", "11")]
        public async Task RunOfDateCodeInAnyCaseIsOne(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments("ý0")]
        [Arguments("0ý")]
        [Arguments("ý%")]
        [Arguments("/ý")]
        [Arguments("ý@")]
        [Arguments("0é")]
        [Arguments("ñ")]
        public async Task RejectsLettersThatExcelTakesForDateCodes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        [Test]
        [Arguments(Morning, "baaa", "44Mon")]
        [Arguments(Morning, "b", "44")]
        [Arguments(Morning, "bb", "44")]
        [Arguments(Morning, "bbb", "2444")]
        [Arguments(Morning, "bbbb", "2444")]
        [Arguments(45001.70833, "bbbb", "2566")]
        [Arguments(2958465.9, "bbbb", "10542")]
        [Arguments(2958465.9, "bb", "54")]
        [Arguments(Morning, "Bbb", "2444")]
        [Arguments(Morning, "B d", "44 11")]
        [Arguments(Morning, "d/m/bb", "11/2/44")]
        [Arguments(Morning, "bs", "4426")]
        [Arguments(Morning, "b-m", "44-2")]
        [Arguments(Morning, "B;0", "44")]
        [Arguments(Morning, "ƀƀ", "44")]
        [Arguments(Morning, "[$-409]b", "01")]
        [Arguments(Morning, "[$-411]bbbb", "1901")]
        [Arguments(-1.5, "b", "-1.5")]
        [Arguments(2958466.0, "b", "2958466")]
        public async Task YearOfTheThaiCalendar(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments("B")]
        [Arguments("bB")]
        [Arguments("dB")]
        [Arguments("B B")]
        [Arguments("0b")]
        [Arguments("b0")]
        [Arguments("b1")]
        [Arguments("B2yyyy")]
        [Arguments("0 lb")]
        [Arguments("b%")]
        [Arguments("b@")]
        [Arguments("/b")]
        [Arguments("ƀ")]
        public async Task RejectsBWhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }
    }
}
