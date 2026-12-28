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

        // Excel looks past an e or a g for the second that makes an m the minute. Recorded with Excel 16, where 1234.5 is noon in May 1903
        [Test]
        [Arguments(1234.5, "mes.0", "019030.0")]
        [Arguments(1234.5, "m/e.s", "0/1903.0")]
        [Arguments(1234.5, "me.0", "01903.0")]
        [Arguments(1234.5, "m e.0", "0 1903.0")]
        [Arguments(1234.5, "m:e:s", "0:1903:0")]
        [Arguments(1234.5, "mm ee ss", "00 1903 00")]
        [Arguments(1234.5, "mgs.0", "00.0")]
        [Arguments(1234.5, "m ggg s", "0  0")]
        [Arguments(1234.5, "mgges", "019030")]
        [Arguments(1234.5, "m e am/pm s", "0 1903 PM 0")]
        [Arguments(1234.5, "me s e", "01903 0 1903")]
        [Arguments(1234.5, "mes m", "019030 5")]
        [Arguments(1234.5, "me", "51903")]
        [Arguments(1234.5, "m e d s", "5 1903 18 0")]
        [Arguments(1234.5, "mys.0", "5030.0")]
        [Arguments(1234.5, "mbs.0", "5460.0")]
        [Arguments(1234.5, "m e m s", "5 1903 0 0")]
        [Arguments(1234.5, "m e [s]", "5 1903 43200")]
        public async Task MinuteBeforeAnEraAndASecond(double value, string format, string expected)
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
        [Arguments(0.0, "0 января 1900")]
        [Arguments(59.0, "28 февраля 1900")]
        [Arguments(60.0, "29 февраля 1900")]
        public async Task SystemLongDateKeepsTheFormOfTheMonthName(double value, string expected)
        {
            var culture = (CultureInfo)CultureInfo.GetCultureInfo("ru-RU").Clone();
            culture.DateTimeFormat.LongDatePattern = "d MMMM yyyy";
            await Assert.That(Format(value, "[$-F800]yyyy", culture)).IsEqualTo(expected);
        }

        [Test]
        [Arguments("1.02:59:59.5", "[h]:mm:ss", "27:00:00")]
        [Arguments("00:00:59.5", "[m]:ss", "1:00")]
        [Arguments("1.02:59:59.95", "[h]:mm:ss.0", "27:00:00.0")]
        [Arguments("1.02:59:59.9995", "[h]:mm:ss.000", "27:00:00.000")]
        public async Task ElapsedTimeOfATimeSpanCarriesAHalfSecond(string value, string format, string expected)
        {
            await Test(System.TimeSpan.Parse(value, CultureInfo.InvariantCulture), format, expected);
        }

        [Test]
        [Arguments("mm:[ss]", "02:2264016")]
        [Arguments("d m [s]", "11 2 2264016")]
        [Arguments("m:[s] m", "2:26 37733")]
        public async Task MonthBeforeAnElapsedSecond(string format, string expected)
        {
            await Test(Morning, format, expected);
        }

        /// <summary>
        /// After an elapsed time, an m before a second is a month unless it is the first m after an hour. Recorded with Excel 16.
        /// </summary>
        [Test]
        [Arguments("[h]\"|\"m\"|\"m\"|\"s", "1080018|14|3|24")]
        [Arguments("[h]\"|\"m\"|\"s\"|\"m\"|\"s", "1080018|14|24|3|24")]
        [Arguments("[h]\"|\"d\"|\"m\"|\"m\"|\"s", "1080018|15|14|3|24")]
        [Arguments("[h]\"|\"s\"|\"m\"|\"m\"|\"s", "1080018|24|14|3|24")]
        [Arguments("[s]\"|\"m\"|\"m\"|\"s", "24|35280|3|24")]
        [Arguments("[s]\"|\"m\"|\"m\"|\"s\"|\"h", "24|14|3|24|588")]
        [Arguments("[s]\"|\"d\"|\"m\"|\"m\"|\"s", "24|15|35280|3|24")]
        [Arguments("[h]\"|\"m\"|\"s", "1080018|14|24")]
        [Arguments("[s]\"|\"d\"|\"m\"|\"s", "24|15|35280|24")]
        public async Task MonthBeforeASecondAfterAnElapsedTime(string format, string expected)
        {
            await Test(45000.76, format, expected);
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
        [Arguments("0 lb")]
        [Arguments("b%")]
        [Arguments("b@")]
        [Arguments("/b")]
        [Arguments("ƀ")]
        public async Task RejectsBWhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // A locale code changes the year of the y and b after it, not of those before it. The era and the names of a locale code apply to the whole section. Recorded with Excel 16
        [Test]
        [Arguments(1234.5, "b[$-409]", "46")]
        [Arguments(1234.5, "b d[$€]", "46 18€")]
        [Arguments(1234.5, "bbbb[$-409]", "2446")]
        [Arguments(1234.5, "b[$-409]b", "4603")]
        [Arguments(1234.5, "b[$-0]b", "4603")]
        [Arguments(1234.5, "b[$-30411]b", "4603")]
        [Arguments(1234.5, "b yyyy[$-409] b", "46 1903 03")]
        [Arguments(1234.5, "bbbb[$-407]mmmm bbbb", "2446Mai 1903")]
        [Arguments(1234.5, "bbbb[$-50412]bbbb", "24461903")]
        [Arguments(1234.5, "b[$-7041E]b", "4646")]
        [Arguments(1234.5, "[$€]b", "€03")]
        [Arguments(1234.5, "b;[$-409]b", "46")]
        [Arguments(1234.5, "yyyy[$-7041E]", "1903")]
        [Arguments(1234.5, "yy[$-107041E]yy", "0346")]
        [Arguments(1234.5, "yyyy d[$-7041E] yyyy", "1903 18 2446")]
        [Arguments(1234.5, "yyyy[$-50412]", "1903")]
        [Arguments(1234.5, "yyyy[$-50412]yyyy", "19034236")]
        [Arguments(1234.5, "yyyy[$-30411]", "36")]
        [Arguments(1234.5, "yyyy[$-30411]e", "3636")]
        [Arguments(1234.5, "ggg e[$-30411]", "明治 36")]
        [Arguments(1234.5, "mmmm[$-7041E]mmmm", "พฤษภาคมพฤษภาคม")]
        public async Task LocaleCodeChangesTheYearsAfterIt(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // B1 selects the usual calendar. At the start of a section it prints nothing, and the section then takes no digits of a number. Recorded with Excel 16
        [Test]
        [Arguments(Morning, "B1yyyy", "1901")]
        [Arguments(Morning, "b1yyyy", "1901")]
        [Arguments(Morning, "B1B1yyyy", "1901")]
        [Arguments(Morning, "[Red]B1yyyy", "1901")]
        [Arguments(Morning, "B1[$-409]yyyy", "1901")]
        [Arguments(Morning, "[$€-409]B1yyyy", "€1901")]
        [Arguments(1234.5, "[Red]B1[$-409]d", "18")]
        [Arguments(1234.5, "[Red][$-409]B1d", "18")]
        [Arguments(1234.5, "[$-409]B1B1d", "18")]
        [Arguments(1234.5, "B1[$-409][Red]d", "18")]
        [Arguments(1234.5, "B1[Red]b", "46")]
        [Arguments(1234.5, "B1[Red]d b", "18 46")]
        [Arguments(Morning, "0;B1yyyy", "408")]
        [Arguments(Morning, "B1bbbb", "2444")]
        [Arguments(Morning, "B1Byyyy", "441901")]
        [Arguments(Morning, "B1mmmm d, yyyy", "February 11, 1901")]
        [Arguments(Morning, "B1h:mm AM/PM", "11:47 AM")]
        [Arguments(Morning, "B1[s]", "35293646")]
        [Arguments(Morning, "B1.0", ".7")]
        [Arguments(Morning, "B1.000", ".704")]
        [Arguments(Morning, "B1.0yyyy", ".71901")]
        [Arguments(Morning, "B1d/m", "11/2")]
        [Arguments(Morning, "B1", "")]
        [Arguments(-1.5, "B1", "-")]
        [Arguments(-1.5, "yyyy;B1", "")]
        [Arguments(Morning, "B1.", ".")]
        [Arguments(Morning, "B1.,[Red],.", ".,,.")]
        [Arguments(Morning, "B1.,[Red],", ".,,")]
        [Arguments(Morning, "B1.,,[Red],,/.", ".,,/.")]
        [Arguments(-1.5, "B1//", "-//")]
        [Arguments(-1.5, "B1%", "-%")]
        [Arguments(Morning, "B1x", "x")]
        [Arguments(-1.5, "B1\"x\"General", "-x1.5")]
        [Arguments(Morning, "B1General\"x\"", "408.4912697x")]
        [Arguments(Morning, "B1@", "408.4912697")]
        [Arguments(-1.5, "B1d", "-1.5")]
        public async Task B1PrintsNothing(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments("B1 0")]
        [Arguments("B1#")]
        [Arguments("B1?/?")]
        [Arguments("B1E+0")]
        [Arguments("B10.0")]
        [Arguments("B1\"x\"0")]
        [Arguments("B1.#")]
        [Arguments("B1.0000")]
        [Arguments("B1.0%")]
        [Arguments("B1d%")]
        [Arguments("B1yyyy@")]
        [Arguments("\"x\"B1yyyy")]
        [Arguments(" B1yyyy")]
        [Arguments("bB1yyyy")]
        [Arguments("B1 b1")]
        [Arguments("B1B")]
        [Arguments("B11")]
        [Arguments("0b1")]
        [Arguments("[h]B1")]
        [Arguments("[s]B1.0")]
        [Arguments("[Red][h]B1")]
        [Arguments("B1[h]B1")]
        [Arguments("B1[$-409]B1d")]
        [Arguments("B1[Red]B1+")]
        [Arguments("B1[Red]B1")]
        [Arguments("B1[Red]b1")]
        [Arguments("B1[>5]B1d")]
        [Arguments("B1[DBNum1]B1d")]
        [Arguments("[Red]B1[$-409]B1d")]
        [Arguments("B10 AM/PM")]
        [Arguments("B1 0 AM/PM")]
        [Arguments("B1# A/P")]
        public async Task RejectsB1WhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // B2 at the start of a section selects the Hijri calendar for the year, the number of the month and the day. Recorded with Excel 16, which shows ##### for 60
        [Test]
        [Arguments(0.0, "B2d/m/yyyy", "29/8/1317")]
        [Arguments(0.5, "B2d/m/yyyy", "29/8/1317")]
        [Arguments(1.0, "B2d/m/yyyy", "29/8/1317")]
        [Arguments(59.9, "B2d/m/yyyy", "28/10/1317")]
        [Arguments(60.0, "B2d/m/yyyy", "60")]
        [Arguments(60.5, "B2d/m/yyyy", "60.5")]
        [Arguments(61.0, "B2d/m/yyyy", "29/10/1317")]
        [Arguments(998.0, "B2d/m/yyyy", "21/6/1320")]
        [Arguments(3989.0, "B2d/m/yyyy", "30/11/1328")]
        [Arguments(8974.0, "B2d/m/yyyy", "24/12/1342")]
        [Arguments(1234.5, "B2d/m/yyyy", "21/2/1321")]
        [Arguments(43831.3, "B2d/m/yyyy", "6/5/1441")]
        [Arguments(2958465.5, "B2d/m/yyyy", "3/4/9666")]
        [Arguments(-1.0, "B2d/m/yyyy", "-1")]
        [Arguments(43831.3, "b2 yyyy", " 1441")]
        [Arguments(43831.3, "B2B2yyyy", "1441")]
        [Arguments(43831.3, "[Red]B2yyyy", "1441")]
        [Arguments(43831.3, "B2[Red]yyyy", "1441")]
        [Arguments(43831.3, "B2dd/mm/yy hh:mm", "06/05/41 07:12")]
        [Arguments(43831.3, "B2yy\"|\"e\"|\"b\"|\"dd\"|\"mm", "41|1441|84|06|05")]
        [Arguments(43831.3, "B2bbbb", "1984")]
        [Arguments(2958465.5, "B2bbb", "10209")]
        [Arguments(2958465.5, "B2bb", "20")]
        [Arguments(43831.3, "B2ee", "1441")]
        [Arguments(43831.3, "B2ggg e", " 1441")]
        [Arguments(43831.3, "B2[$-411]ggge", "1441")]
        [Arguments(43831.3, "B2yyyy;B1yyyy", "1441")]
        [Arguments(1234.5, "[<100]B2d;B1d/m/yyyy", "18/5/1903")]
        [Arguments(59.0, "[<100]B2d;B1d/m/yyyy", "28")]
        [Arguments(1234.5, "B2.0yyyy", ".01321")]
        [Arguments(60.0, "B2s", "60")]
        [Arguments(60.0, "B2h:mm", "60")]
        [Arguments(60.5, "B2[h]", "1452")]
        [Arguments(60.0, "B2General", "60")]
        [Arguments(60.0, "B2\"x\"", "x")]
        [Arguments(60.0, "B2", "")]
        [Arguments(-1.0, "B2%", "-%")]
        [Arguments(1234.5, "B2h m s", "12 0 0")]
        public async Task B2SelectsTheHijriCalendar(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // With B2, Excel shows ##### for the name of a weekday from the Hijri year 9000 on, which starts on the day 2722366. Recorded with Excel 16
        [Test]
        [Arguments(2722366.5, "B2ddd", "2722366.5")]
        [Arguments(2722366.5, "B2dddd\" \"d/m/yyyy", "2722366.5")]
        [Arguments(2722366.5, "B2aaaa", "2722366.5")]
        [Arguments(2958465.0, "B2aaa", "2958465")]
        [Arguments(2722366.0, "B2aaa\" \"d/m/yyyy", "2722366")]
        [Arguments(2722365.5, "B2d", "30")]
        [Arguments(2722366.5, "B2d", "1")]
        [Arguments(2722366.5, "B2yyyy", "9000")]
        public async Task B2HasNoWeekdayNameFromTheYear9000(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A locale code before B2 keeps the usual calendar. One after it changes the calendar only with a calendar of its own, and then b has no Thai year. Recorded with Excel 16
        [Test]
        [Arguments(43831.3, "[$-409]B2yyyy", "2020")]
        [Arguments(43831.3, "[$€]B2yyyy", "€2020")]
        [Arguments(43831.3, "[$-ar-SA]B2yyyy", "2020")]
        [Arguments(43831.3, "B2[$-409]yyyy", "1441")]
        [Arguments(43831.3, "B2[$€-409]yyyy", "€1441")]
        [Arguments(43831.3, "B2[$-ar-SA]yyyy", "1441")]
        [Arguments(43831.3, "B2[$-0]yyyy", "1441")]
        [Arguments(43831.3, "B2[$-1000000]yyyy", "1441")]
        [Arguments(43831.3, "B2[$-800000]d/m/yyyy", "6/5/1441")]
        [Arguments(43831.3, "B2[$-409]d/m/yyyy b", "6/5/1441 41")]
        [Arguments(43831.3, "B2yyyy[$-409]yyyy", "14411441")]
        [Arguments(43831.3, "B2[$-1010000]yyyy", "2020")]
        [Arguments(43831.3, "B2yyyy[$-1010000]yyyy", "20202020")]
        [Arguments(60.0, "B2[$-10409]d/m/yyyy", "29/2/1900")]
        [Arguments(43831.3, "B2[$-60000]d/m/yyyy", "6/5/1441")]
        [Arguments(43831.3, "B2[$-170000]d/m/yyyy", "6/5/1441")]
        public async Task B2WithALocaleCode(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16 in the 1904 date system, where 60 has a date
        [Test]
        [Arguments(0.0, "B2d/m/yyyy", "13/10/1321")]
        [Arguments(1.0, "B2d/m/yyyy", "14/10/1321")]
        [Arguments(60.0, "B2d/m/yyyy", "14/12/1321")]
        [Arguments(43831.3, "B2d\"|\"m\"|\"yy\"|\"b", "21|6|45|88")]
        [Arguments(-1.0, "B2d/m/yyyy", "-14/10/1321")]
        public async Task B2SelectsTheHijriCalendarIn1904(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: true);
        }

        [Test]
        [Arguments("B1B2d")]
        [Arguments("B2B1d")]
        [Arguments("B2[Red]B2d")]
        [Arguments("[Red]B2[$-409]B2d")]
        [Arguments("B2 0")]
        [Arguments("B20")]
        [Arguments("B2yyyy\"x\"0")]
        [Arguments("[h]B2")]
        [Arguments("B2[h]B2")]
        [Arguments("B2B")]
        [Arguments("B22")]
        [Arguments("B21")]
        [Arguments("yyyy B2")]
        [Arguments("B2 0.0 A/P")]
        [Arguments("B2# AM/PM")]
        [Arguments("B2[$-409]0 AM/PM")]
        public async Task RejectsB2WhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Before any other date code, the elapsed time is that of the whole number
        [Test]
        [Arguments(Morning, "[h] ddd", "9803 Mon")]
        [Arguments(Morning, "[h] y", "9803 01")]
        [Arguments(Morning, "[h] d/m/yyyy", "9803 11/47/1901")]
        [Arguments(Morning, "[h] mmm", "9803 Feb")]
        [Arguments(Morning, "[h] e", "9803 1901")]
        [Arguments(Morning, "[h] b", "9803 44")]
        [Arguments(Morning, "[m] d", "588227 11")]
        [Arguments(Morning, "[s] dd", "35293646 11")]
        [Arguments(60.0, "[h] d", "1440 29")]
        public async Task ElapsedTimeBeforeADate(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // After another date code, Excel takes the seconds that are left of the minute, plus the half it rounds with, for a number of days
        [Test]
        [Arguments(0.5, "y[h]", "0012")]
        [Arguments(Morning, "d [h]", "11 628")]
        [Arguments(Morning, "aaa [h]", "Mon 628")]
        [Arguments(1234.5678, "d [h]", "18 922")]
        [Arguments(Morning, "d [m]", "11 37733")]
        [Arguments(Morning, "d [s]", "11 2264016")]
        [Arguments(Morning, "AM/PM [h]", "AM 628")]
        [Arguments(Morning, "d [h]:mm:ss", "11 628:47:26")]
        [Arguments(Morning, "d [h]:mm:ss.0", "11 180:47:25.7")]
        [Arguments(Morning, "ddd [m]:ss.00", "Mon 102080:25.70")]
        [Arguments(Morning, "d [hhhhh]", "11 00628")]
        [Arguments(2958465.9, "d [s]", "31 43201")]
        public async Task ElapsedTimeAfterADate(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(0.5, "[h]h", "1212")]
        [Arguments(Morning, "[h] hh", "9803 9803")]
        [Arguments(Morning, "[h] h d h", "9803 9803 11 628")]
        [Arguments(Morning, "[m] h", "47 628")]
        [Arguments(Morning, "[s] h", "26 628")]
        [Arguments(Morning, "[s] m", "26 37733")]
        [Arguments(Morning, "[s] s", "35293646 35293646")]
        [Arguments(Morning, "[s] d s", "35293646 11 2264016")]
        [Arguments(1000000000000000.0, "[h]h", "2400000000000000024000000000000000")]
        public async Task LargestTimeUnitIsElapsed(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(2958466.0, "[h]:mm:ss", "2958466")]
        [Arguments(2958465.9, "[h]:mm:ss", "71003181:36:00")]
        [Arguments(2958465.999995, "[h]:mm", "2958465.999995")]
        [Arguments(2958465.999995, "[h]:mm:ss.0", "71003183:59:59.6")]
        [Arguments(2958466.0, "[h] ddd", "2958466")]
        [Arguments(2958466.0, "[h]h", "7100318471003184")]
        [Arguments(-1.5, "d [h]", "-1.5")]
        public async Task ElapsedTimeWithAnotherCodeEndsWithTheLastDate(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(Morning, "d [h]", "12 628")]
        [Arguments(Morning, "[h] ddd", "9803 Sun")]
        [Arguments(-1.5, "d [h]", "-2 12")]
        [Arguments(-1.5, "[h]h", "-3636")]
        [Arguments(2957003.9, "[h]:mm", "70968093:36")]
        [Arguments(2957004.0, "[h]:mm", "2957004")]
        [Arguments(-2957004.0, "[h]:mm", "-2957004")]
        [Arguments(2957004.0, "[h]", "70968096")]
        public async Task ElapsedTimeWithADateIn1904(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: true);
        }

        // With a date code, General shows the seconds that are left of the minute, plus the half that Excel rounds with
        [Test]
        [Arguments(0.5, "hGeneral", "120.5")]
        [Arguments(Morning, "aaa General", "Mon 26.2038937")]
        [Arguments(1234.5678, "aaa General", "Mon 38.42")]
        [Arguments(Morning, "General h", "26.2038937 11")]
        [Arguments(Morning, "h:mm:ssGeneral", "11:47:2626.2038937")]
        [Arguments(Morning, "s.0General", "25.77.538936998")]
        [Arguments(Morning, "s.00 General", "25.70 70.88936993")]
        [Arguments(Morning, "s.000 General", "25.704 704.3937027")]
        [Arguments(2958465.9, "hGeneral", "210.500009358")]
        [Arguments(0.5, "General AM/PM", "0.5 PM")]
        [Arguments(0.5, "AM/PMGeneral%", "PM0.5%")]
        [Arguments(Morning, ":.0General", ":.77.538936998")]
        [Arguments(Morning, "General:.0", "7.538936998:.7")]
        [Arguments(Morning, "h/General", "11/26.2038937")]
        [Arguments(Morning, "d [h] General", "11 628 26.2038937")]
        [Arguments(Morning, "General [h] d", "26.2038937 9803 11")]
        [Arguments(5.0, "Generalyyyy", "0.51900")]
        [Arguments(43600.0, "Generalyyyy", "0.4999998032019")]
        [Arguments(5.0, "yyyyGeneral", "19000.5")]
        [Arguments(-1.5, "hGeneral", "-1.5")]
        [Arguments(2958466.0, "hGeneral", "2958466")]
        public async Task GeneralWithADate(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(Morning, "[h] General", "9803 408.4912697")]
        [Arguments(Morning, "General[h]", "408.49126979803")]
        [Arguments(2958466.0, "[h]General", "710031842958466")]
        [Arguments(-1.5, "[h]General", "-361.5")]
        public async Task GeneralWithOnlyAnElapsedTime(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(Morning, "hGeneral", "1126.2038937")]
        [Arguments(-1.5, "hGeneral", "-120.5")]
        public async Task GeneralWithADateIn1904(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: true);
        }

        [Test]
        [Arguments("GeneralGeneral")]
        [Arguments("General General")]
        [Arguments("hGeneralGeneral")]
        [Arguments("General AM/PM General")]
        [Arguments("General/h")]
        [Arguments("General.0")]
        [Arguments("hGeneral0")]
        [Arguments("hGeneral%")]
        [Arguments("aaa General%")]
        [Arguments("h%General")]
        [Arguments("h@General")]
        [Arguments("@General")]
        public async Task RejectsGeneralWhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        [Test]
        public async Task GeneralWithADateOfADateTime()
        {
            await Test(new System.DateTime(2024, 7, 25, 13, 45, 30), "h:mm General", "13:45 30.5");
        }

        // The 1900 date system has no negative dates. Excel shows ##### and the library the plain number. Only an elapsed time without another code shows one. Recorded with Excel 16
        [Test]
        [Arguments(-1.0, "yyyy-mm-dd", "-1")]
        [Arguments(-0.25, "yyyy-mm-dd hh:mm", "-0.25")]
        [Arguments(-0.5, "h:mm", "-0.5")]
        [Arguments(-1e-06, "h", "-1E-06")]
        [Arguments(-0.5, "[h]:mm", "-0.5")]
        [Arguments(-0.5, "[m]:ss.0", "-0.5")]
        [Arguments(-0.5, "0;AM/PM", "-0.5")]
        [Arguments(-1.0, "0;yyyy", "-1")]
        [Arguments(-0.5, "h:mm;@", "-0.5")]
        [Arguments(-0.5, "[h]", "-12")]
        [Arguments(-0.5, "[s]", "-43200")]
        [Arguments(-0.5, "[h];[h]", "12")]
        [Arguments(-0.5, "[h]General", "-120.5")]
        [Arguments(-0.5, "0 AM/PM", "-0.5")]
        [Arguments(-0.5, "h;-0", "-1")]
        [Arguments(-0.5, "h;;", "")]
        public async Task NegativeNumberHasNoDateIn1900(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A longer run than a code has forms prints its longest form. Recorded with Excel 16
        [Test]
        [Arguments(0.0, "hhh", "00")]
        [Arguments(408.4912697209919, "hhh", "11")]
        [Arguments(0.0001, "ssss", "09")]
        [Arguments(408.4912697209919, "hhhh:mm:sss", "11:47:26")]
        [Arguments(408.4912697209919, "ssss.0", "25.7")]
        [Arguments(1.0423, "hhh AM/PM", "01 AM")]
        [Arguments(408.4912697209919, "yyyyy", "1901")]
        [Arguments(408.4912697209919, "yyyyyyyyyy", "1901")]
        [Arguments(408.4912697209919, "mmmmmm", "February")]
        [Arguments(408.4912697209919, "mmmmm", "F")]
        [Arguments(408.4912697209919, "h:mmmmmmmmm", "11:February")]
        [Arguments(0.0, "[h]hhh", "000")]
        [Arguments(0.0, "[hh]hhh", "0000")]
        [Arguments(0.0, "[hhh]", "000")]
        [Arguments(0.0, "[h]:mm:sss", "0:00:00")]
        [Arguments(0.0001, "[s]sss", "909")]
        public async Task LongRunOfOneCode(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // [$-F800] and [$-x-sysdate] show the long date and [$-F400] and [$-x-systime] the long time for any format without @, but only in the first section. Recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "[$-F800]0", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F800]General", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F800]", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F800]\"x\"", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F800][h]", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F800]# ?/?", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F800]0E+0", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F800]0 AM/PM", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "0[$-F800]", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-80F800]d", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-x-sysdate]dddd", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-X-SysDate]0", "Monday, 11 February 1901")]
        [Arguments(408.4912697209919, "[$-F400]0", "11:47:26 AM")]
        [Arguments(0.0, "[$-F400]aaa", "12:00:00 AM")]
        [Arguments(408.4912697209919, "[$-F400][m]:ss.0", "11:47:26 AM")]
        [Arguments(408.4912697209919, "[$-x-systime]h", "11:47:26 AM")]
        [Arguments(1234.5, "[$-409-x-sysdate]d", "Monday, 18 May 1903")]
        [Arguments(1234.5, "[$-10409-x-sysdate]d", "Monday, 18 May 1903")]
        [Arguments(1234.5, "[$-xx-x-sysdate]d mmmm", "Monday, 18 May 1903")]
        [Arguments(1234.5, "[$-409-y-x-sysdate]d mmmm", "Monday, 18 May 1903")]
        [Arguments(1234.5, "[$-409-x-sysdate,x]d mmmm", "Monday, 18 May 1903")]
        [Arguments(45000.75, "[$-409-x-sysdate,xy]d", "Wednesday, 15 March 2023")]
        [Arguments(1234.5, "[$-407-x-systime]d", "12:00:00 PM")]
        [Arguments(45000.75, "[$-409-x-sysdat]d", "15")]
        [Arguments(45000.75, "[$-409x-sysdate]d mmmm", "15 March")]
        [Arguments(408.4912697209919, "[$-F800]@", "408.4912697")]
        [Arguments(408.4912697209919, "[$-x-sysdat]0", "408")]
        [Arguments(-1.5, "[$-F800]0", "-1.5")]
        [Arguments(2958466.0, "[$-F800]0", "2958466")]
        [Arguments(-1.5, "[$-F800]0;0", "2")]
        [Arguments(-1.5, "0;[$-F800]0", "2")]
        [Arguments(3.25, "[>5]0;[$-F800]d", "3")]
        [Arguments(0.0, "0;0;[$-F800]yyyy", "1900")]
        public async Task SystemFormatReplacesTheFirstSection(double value, string format, string expected)
        {
            var culture = new CultureInfo("");
            culture.DateTimeFormat.LongDatePattern = "dddd, d MMMM yyyy";
            culture.DateTimeFormat.LongTimePattern = "h:mm:ss tt";
            await Assert.That(Format(value, format, culture)).IsEqualTo(expected);
        }

        // Excel lays out the fraction that a system format replaces, and shows ##### if it cannot: a numerator over a constant denominator has to fit in 16 bits. Recorded with Excel 16
        [Test]
        [Arguments(32767.49, "[$-F800]0/1", "Saturday, 16 September 1989")]
        [Arguments(32767.5, "[$-F800]0/1", "32767.5")]
        [Arguments(16383.74, "[$-F800]?/2", "Tuesday, 7 November 1944")]
        [Arguments(16383.75, "[$-F800]?/2", "16383.75")]
        [Arguments(10922.33, "[$-F800]?/3", "Monday, 25 November 1929")]
        [Arguments(10922.5, "[$-F800]?/3", "10922.5")]
        [Arguments(100.0, "[$-F800]?/2%", "Monday, 9 April 1900")]
        [Arguments(2047.9, "[$-F800]?/2%", "2047.9")]
        [Arguments(100.0, "[$-F800]?/70000", "100")]
        [Arguments(32767.5, "[$-F800]?/?", "Saturday, 16 September 1989")]
        [Arguments(2958465.0, "[$-F800]# ?/2", "Friday, 31 December 9999")]
        [Arguments(16383.74, "[$-F400]?/2", "5:45:36 PM")]
        [Arguments(16383.75, "[$-F400]?/2", "16383.75")]
        [Arguments(99999.0, "[>5][$-F800]?/2;[$-F800]0", "99999")]
        [Arguments(99999.0, "[>5][$-F800]0;[$-F800]?/2", "Wednesday, 13 October 2173")]
        public async Task SystemFormatInPlaceOfFraction(double value, string format, string expected)
        {
            var culture = new CultureInfo("");
            culture.DateTimeFormat.LongDatePattern = "dddd, d MMMM yyyy";
            culture.DateTimeFormat.LongTimePattern = "h:mm:ss tt";
            await Assert.That(Format(value, format, culture)).IsEqualTo(expected);
        }

        // Excel has its own names of months and weekdays and its own AM and PM for each locale it knows. Recorded with Excel 16
        [Test]
        [Arguments(408.49, "[$-419]aaa", "Пн")]
        [Arguments(408.49, "[$-419]aaaa", "понедельник")]
        [Arguments(408.49, "[$-419]d mmmm", "11 Февраль")]
        [Arguments(408.6, "[$-419]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "фев|Февраль|Пн|понедельник|2 PM")]
        [Arguments(408.6, "[$-42B]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Փտվ|Փետրվար|Երկ|Երկուշաբթի|2 PM")]
        [Arguments(408.6, "[$-1809]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Feb|February|Mon|Monday|2 pm")]
        [Arguments(408.6, "[$-F801]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "فبراير|فبراير|الإثنين|الإثنين|2 م")]
        [Arguments(408.6, "[$-804]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "2月|二月|周一|星期一|2 下午")]
        [Arguments(408.6, "[$-404]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "二月|二月|週一|星期一|2 下午")]
        [Arguments(408.6, "[$-40A]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "feb.|febrero|lu.|lunes|2 PM")]
        [Arguments(408.6, "[$-45D]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "ᕖᕝᕗ|ᕖᕝᕗᐊᕆ|ᓇᒡᒐ|ᓇᒡᒐᔾᔭᐅ|2 PM")]
        [Arguments(408.6, "[$-46C]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Feb|Feberware|Moš|Musopologo|2 PM")]
        [Arguments(408.6, "[$-476]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Feb|Februarius|Lun|dies Lunae|2 p.m.")]
        [Arguments(408.6, "[$-47C]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Feb|Enniska|Mon|Awentataón'ke|2 PM")]
        [Arguments(408.6, "[$-860]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "फ़रवरी|फ़रवरी|Mon|चंदिरवार|2 PM")]
        [Arguments(408.6, "[$-422]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Лют|лютий|Пн|понеділок|2 PM")]
        [Arguments(408.6, "[$-405]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "II|únor|po|pondělí|2 odp.")]
        [Arguments(408.6, "[$-415]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "lut|luty|pon.|poniedziałek|2 PM")]
        [Arguments(408.6, "[$-408]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Φεβ|Φεβρουάριος|Δευ|Δευτέρα|2 μμ")]
        [Arguments(408.6, "[$-40D]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "פבר|פברואר|יום ב|יום שני|2 PM")]
        [Arguments(408.6, "[$-41E]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "ก.พ.|กุมภาพันธ์|จ.|จันทร์|2 PM")]
        [Arguments(408.6, "[$-412]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "2|2월|월|월요일|2 오후")]
        [Arguments(408.6, "[$-439]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "फरवरी|फरवरी|सोम.|सोमवार|2 अपराह्न")]
        [Arguments(408.6, "[$-45E]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "ፌብሩ|ፌብሩወሪ|ሰኞ|ሰኞ|2 ከሰዓት")]
        [Arguments(408.6, "[$-6B]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Hat|Hatun puquy|kil|killachaw|2 p.m.")]
        [Arguments(408.6, "[$-5FE]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "2|2月|月|月曜日|2 午後")]
        [Arguments(408.6, "[$-425]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "veebr|veebruar|E|esmaspäev|2 PM")]
        [Arguments(408.6, "[$-427]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "vas.|vasaris|pr|pirmadienis|2 popiet")]
        [Arguments(408.6, "[$-41F]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "Şub|Şubat|Pzt|Pazartesi|2 ÖS")]
        [Arguments(408.6, "[$-429]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "فوريه|فوريه|دوشنبه|دوشنبه|2 ب.ظ")]
        [Arguments(408.6, "[$-420]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "فروری|فروری|پير|پير|2 PM")]
        [Arguments(408.6, "[$-437]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "თებ|თებერვალი|ორშ.|ორშაბათი|2 PM")]
        [Arguments(408.6, "[$-402]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "фев|февруари|пон|понеделник|2 PM")]
        [Arguments(408.6, "[$-41A]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "vlj|veljača|pon|ponedjeljak|2 PM")]
        [Arguments(408.6, "[$-424]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "feb.|februar|pon.|ponedeljek|2 pop.")]
        public async Task LocaleCodeShowsTheNamesOfExcel(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The third byte of a locale code selects a calendar, which has its own years and names. Recorded with Excel 16
        [Test]
        [Arguments(4595.0, "[$-0]yyyy\"|\"yy\"|\"y\"|\"e\"|\"ee\"|\"g\"|\"gg\"|\"ggg\"|\"b\"|\"bbbb\"|\"mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "1912|12|12|1912|1912||||12|1912|Jul|July|Tue|Tuesday|12 AM")]
        [Arguments(43586.0, "[$-070409]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2562|62|2019||||2562|62|พฤษภาคม|พ.ค.|5|1|พุธ")]
        [Arguments(2958465.0, "[$-070409]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "10542|42|9999||||10542|54|ธันวาคม|ธ.ค.|12|31|ศุกร์")]
        [Arguments(43586.0, "[$-0107041E]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2562|62|2019||||2562|62|พฤษภาคม|พ.ค.|5|1|พุธ")]
        [Arguments(43586.0, "[$-070000]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2562|62|2019||||2562|62|พฤษภาคม|พ.ค.|5|1|พุธ")]
        [Arguments(43586.3, "[$-070401]h AM/PM", "7 ص")]
        [Arguments(408.4912697209919, "[$-030409]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "34|34|34|M|明|明治|1901|01|February|Feb|2|11|Monday")]
        [Arguments(43586.0, "[$-03041E]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "01|01|1|R|令|令和|2019|19|May|May|5|1|Wednesday")]
        [Arguments(2958465.0, "[$-030409]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "7981|7981|7981|R|令|令和|9999|99|December|Dec|12|31|Friday")]
        [Arguments(4595.0, "[$-30411]yyyy\"|\"yy\"|\"y\"|\"e\"|\"ee\"|\"g\"|\"gg\"|\"ggg\"|\"b\"|\"bbbb\"|\"mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "01|01|01|1|01|T|大|大正|12|1912|7|7月|火|火曜日|12 午前")]
        [Arguments(4595.0, "[$-830411]yyyy\"|\"yy\"|\"y\"|\"e\"|\"ee\"|\"g\"|\"gg\"|\"ggg\"|\"b\"|\"bbbb\"|\"mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"h AM/PM", "01|01|01|1|01|T|大|大正|12|1912|7|7月|火|火曜日|12 午前")]
        [Arguments(43586.0, "[$-010411]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2019|19|2019||||2019|19|5月|5|5|1|水曜日")]
        [Arguments(43586.0, "[$-020411]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2019|19|2019||||2019|19|May|May|5|1|Wednesday")]
        [Arguments(43586.0, "[$-050409]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "4352|52|2019||||2019|19|May|May|5|1|Wednesday")]
        [Arguments(2958465.0, "[$-050412]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "12332|32|9999||||9999|99|12월|12|12|31|금요일")]
        [Arguments(43586.0, "[$-0D0411]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2019|19|2019||||2019|19|May|May|5|1|Wednesday")]
        [Arguments(43586.0, "[$-150411]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2019|19|2019||||2019|19|May|May|5|1|Wednesday")]
        [Arguments(43586.0, "[$-180411]yyyy\"|\"yy\"|\"e\"|\"g\"|\"gg\"|\"ggg\"|\"bbbb\"|\"bb\"|\"mmmm\"|\"mmm\"|\"m\"|\"d\"|\"dddd", "2019|19|2019||||2019|19|5月|5|5|1|水曜日")]
        public async Task LocaleCodeSelectsCalendar(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The calendars 04, 09, 0A, 0B, 0C and 14 have names of their own for any language, and 04 shows four digits for yy. Recorded with Excel 16
        [Test]
        [Arguments(43831.0, "[$-040409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|2020|2020|20|2020|1|1|一月|一月|一|週三|星期三|週三|")]
        [Arguments(0.5, "[$-040409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|1900|1900|00|1900|1|0|一月|一月|一|週六|星期六|週六|")]
        [Arguments(2958465.0, "[$-040409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "9999|9999|9999|99|9999|12|31|十二月|十二月|十|週五|星期五|週五|")]
        [Arguments(44167.0, "[$-040401]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|2020|2020|20|2020|12|2|十二月|十二月|十|週三|星期三|週三|")]
        [Arguments(43831.0, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|1|1|janv.|janvier|j|mer.|mercredi|mer.|")]
        [Arguments(44055.0, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|8|12|août|août|a|mer.|mercredi|mer.|")]
        [Arguments(44083.0, "[$-090401]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|9|9|sept.|septembre|s|mer.|mercredi|mer.|")]
        [Arguments(43831.0, "[$-0A0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|1|1|كانون الثاني|كانون الثاني|ك|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(44139.0, "[$-0A0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|11|4|تشرين الثاني|تشرين الثاني|ت|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(43999.0, "[$-0A0401]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|6|17|حزيران|حزيران|ح|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(43831.0, "[$-0B0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|1|1|يناير|يناير|ي|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(44027.0, "[$-0B0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|7|15|يوليو|يوليو|ي|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(43831.0, "[$-0C0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|1|1|يناير|يناير|ي|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(44111.0, "[$-0C0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|10|7|أكتوبر|أكتوبر|أ|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(43887.0, "[$-0C0401]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|2|26|فبراير|فبراير|ف|الأربعاء|الأربعاء|الأربعاء|")]
        [Arguments(43831.0, "[$-140409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|1|1|정월|정월|정|수|수요일|수|")]
        [Arguments(0.5, "[$-140409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|0|정월|정월|정|토|토요일|토|")]
        [Arguments(60.0, "[$-140409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|2|29|이월|이월|이|수|수요일|수|")]
        [Arguments(44139.0, "[$-140409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|11|4|동짓달|동짓달|동|수|수요일|수|")]
        [Arguments(44167.0, "[$-140409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|12|2|섣달|섣달|섣|수|수요일|수|")]
        [Arguments(44195.0, "[$-140409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|12|30|섣달|섣달|섣|수|수요일|수|")]
        [Arguments(43999.0, "[$-140401]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "2020|20|2020|20|2020|6|17|유월|유월|유|수|수요일|수|")]
        [Arguments(43831.0, "[$-040C00]yy\"|\"mmm\"|\"dddd", "2020|一月|星期三")]
        [Arguments(43831.0, "[$-040FF0]yy\"|\"mmm\"|\"dddd", "2020|Jan|Wednesday")]
        [Arguments(43831.0, "[$-040000]yy\"|\"mmm\"|\"dddd", "2020|Jan|Wednesday")]
        [Arguments(43831.0, "[$-140800]yy\"|\"mmm\"|\"dddd", "20|정월|수요일")]
        [Arguments(43831.0, "[$-141000]yy\"|\"mmm\"|\"dddd", "20|Jan|Wednesday")]
        [Arguments(1234.5, "yy[$-40404]yy", "19031903")]
        public async Task LocaleCodeSelectsCalendarNames(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A comma ends the language tag of a locale code, and the text after it is a number that selects the calendar, as the digits before a locale id do. Recorded with Excel 16
        [Test]
        [Arguments(45000.75, "[$-ru,RU]d mmmm", "15 Март")]
        [Arguments(45000.75, "[$-ru,RU]dddd", "среда")]
        [Arguments(45000.75, "[$-ru,,]d mmmm", "15 Март")]
        [Arguments(45000.75, "[$-de,DE]d mmmm", "15 März")]
        [Arguments(45000.75, "[$-de-DE,x]d mmmm", "15 März")]
        [Arguments(45000.75, "[$-de,x-sysdate]d mmmm", "15 März")]
        [Arguments(45000.75, "[$-fr,0]mmmm", "mars")]
        [Arguments(45000.75, "[$-fr,FR]mmmm", "مارس")]
        [Arguments(45000.75, "[$-de,a]d mmmm", "15 آذار")]
        [Arguments(45000.75, "[$-de,1]ddd d mmmm yyyy", "Mi 15 März 2023")]
        [Arguments(45000.75, "[$-de,2]ddd d mmmm yyyy", "Wed 15 March 2023")]
        [Arguments(45000.75, "[$-de,3]ddd d mmmm yyyy", "Wed 15 March 05")]
        [Arguments(45000.75, "[$-ja-JP,3]ddd d mmmm yyyy", "水 15 3月 05")]
        [Arguments(45000.75, "[$-de,4]ddd d mmmm yyyy", "週三 15 三月 2023")]
        [Arguments(45000.75, "[$-de,5]ddd d mmmm yyyy", "Wed 15 March 4356")]
        [Arguments(45000.75, "[$-de,7]ddd d mmmm yyyy", "พ. 15 มีนาคม 2566")]
        [Arguments(45000.75, "[$-de,9]ddd d mmmm yyyy", "mer. 15 mars 2023")]
        [Arguments(45000.75, "[$-ja-JP,b]ddd d mmmm yyyy", "الأربعاء 15 مارس 2023")]
        [Arguments(45000.75, "[$-de,14]ddd d mmmm yyyy", "수 15 삼월 2023")]
        [Arguments(45000.75, "[$-ja-JP,15]ddd d mmmm yyyy", "Wed 15 March 2023")]
        [Arguments(45000.75, "[$-ja,3]ddd d mmmm yyyy", "水 15 3月 05")]
        [Arguments(45000.75, "[$-30011]ddd d mmmm yyyy", "水 15 3月 05")]
        [Arguments(45000.75, "[$-ko,5]ddd d mmmm yyyy", "수 15 3월 4356")]
        [Arguments(45000.75, "[$-50012]ddd d mmmm yyyy", "수 15 3월 4356")]
        [Arguments(45000.75, "[$-ja,5]ddd d mmmm yyyy", "Wed 15 March 4356")]
        [Arguments(45000.75, "[$-ko,3]ddd d mmmm yyyy", "Wed 15 March 05")]
        [Arguments(45000.75, "[$-zz,3]ddd d mmmm yyyy", "Wed 15 March 05")]
        [Arguments(45000.75, "[$-zz,9]ddd d mmmm yyyy", "mer. 15 mars 2023")]
        [Arguments(45000.75, "[$-40C,0]mmmm", "March")]
        [Arguments(45000.75, "[$-40C,,]mmmm", "March")]
        [Arguments(45000.75, "[$-409-x-abcdefgh,x]d", "15")]
        [Arguments(45000.75, "[$-ja,3]ggge", "令和5")]
        [Arguments(45000.75, "[$-de,3]ggge", "令和5")]
        [Arguments(45000.75, "[$-ja,JP]ggge", "2023")]
        [Arguments(45000.75, "[$-th,7]yyyy", "2566")]
        public async Task CommaEndsTheLanguageTagOfALocaleCode(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel shows real dates for the calendars 08 to 0C, 0E to 13 and 16: 1 January for the day 0 of January 1900, and ##### for 60, which is 29 February 1900. Recorded with Excel 16
        [Test]
        [Arguments(0.0, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|1|janv.|janvier|j|sam.|samedi|sam.|")]
        [Arguments(0.5, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|1|janv.|janvier|j|sam.|samedi|sam.|")]
        [Arguments(1.0, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|1|janv.|janvier|j|dim.|dimanche|dim.|")]
        [Arguments(59.0, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|2|28|févr.|février|f|mar.|mardi|mar.|")]
        [Arguments(60.0, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(61.0, "[$-090409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|3|1|mars|mars|m|jeu.|jeudi|jeu.|")]
        [Arguments(0.5, "[$-0A0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|1|كانون الثاني|كانون الثاني|ك|السبت|السبت|السبت|")]
        [Arguments(60.0, "[$-0A0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(0.5, "[$-0B0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|1|يناير|يناير|ي|السبت|السبت|السبت|")]
        [Arguments(60.0, "[$-0B0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(0.5, "[$-0C0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|1|يناير|يناير|ي|السبت|السبت|السبت|")]
        [Arguments(60.0, "[$-0C0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-080409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-0E0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-0F0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-100409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-110409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-120409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-130409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-160409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "60")]
        [Arguments(60.0, "[$-0D0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|2|29|Feb|February|F|Wed|Wednesday|Wed|")]
        [Arguments(0.5, "[$-0D0409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|1|0|Jan|January|J|Sat|Saturday|Sat|")]
        [Arguments(60.0, "[$-150409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|2|29|Feb|February|F|Wed|Wednesday|Wed|")]
        [Arguments(60.0, "[$-180409]yyyy\"|\"yy\"|\"e\"|\"b\"|\"bbbb\"|\"m\"|\"d\"|\"mmm\"|\"mmmm\"|\"mmmmm\"|\"ddd\"|\"dddd\"|\"aaa\"|\"g", "1900|00|1900|00|1900|2|29|Feb|February|F|Wed|Wednesday|Wed|")]
        public async Task LocaleCodeSelectsCalendarWithRealDates(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A number with AM/PM is ##### for 29 February 1900 too, in a calendar with real dates and in the Hijri calendar. Recorded with Excel 16
        [Test]
        [Arguments(60.0, "[$-90409]0 AM/PM", "60")]
        [Arguments(60.75, "0 AM/PM[$-90409]", "60.75")]
        [Arguments(60.75, "[$-90409]0.0 A/P", "60.75")]
        [Arguments(60.0, "[$-60000]0 AM/PM", "60")]
        [Arguments(59.75, "[$-90409]0 AM/PM", "60 PM")]
        [Arguments(61.25, "[$-90409]0 AM/PM", "61 AM")]
        [Arguments(61.25, "[$-60000]0 AM/PM", "61 AM")]
        [Arguments(60.75, "0 AM/PM", "61 PM")]
        public async Task NumberWithAmPmHasNoDateOn29February1900(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The locale code selects the names of the months too. Recorded with Excel 16
        [Test]
        [Arguments(408.6, "[$-407]mmmm", "Februar")]
        [Arguments(408.6, "d. [$-407]mmmm", "11. Februar")]
        [Arguments(408.6, "[$-7]mmmm", "Februar")]
        [Arguments(408.6, "[$-407]mmm", "Feb")]
        [Arguments(408.6, "[$-40C]mmmm", "février")]
        [Arguments(408.6, "[$-40C]mmmmm", "f")]
        [Arguments(408.6, "[$-41E]mmmm", "กุมภาพันธ์")]
        [Arguments(408.6, "[$-401]mmmm", "فبراير")]
        [Arguments(408.6, "[$-429]dddd", "دوشنبه")]
        [Arguments(44082.0, "[$-809]mmm", "Sep")]
        [Arguments(44082.0, "[$-C09]mmm", "Sep")]
        [Arguments(408.6, "[$-466]mmmm", "February")]
        [Arguments(408.6, "[$-466]dddd", "Monday")]
        public async Task LocaleCodeSelectsMonthNames(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // [$-1], [$-2] and, past the first section, [$-F800] and [$-F400] select no language: Excel shows the same text as without a code
        [Test]
        [Arguments(408.6, "[$-1]dddd", "Monday", "Montag")]
        [Arguments(408.6, "[$-1]mmmm", "February", "Februar")]
        [Arguments(408.6, "[$-2]dddd", "Monday", "Montag")]
        [Arguments(408.6, "[$-10001]dddd", "Monday", "Montag")]
        [Arguments(408.6, "[$-1]h A/P", "2 P", "2 P")]
        [Arguments(408.6, "[$-1]h AM/PM", "2 PM", "2 PM")]
        [Arguments(0.6, "[>5]0;[$-F800]h A/P", "2 P", "2 P")]
        public async Task LocaleCodeWithoutALanguage(double value, string format, string expected, string german)
        {
            await Test(value, format, expected);
            await Assert.That(Format(value, format, new CultureInfo("de-DE"))).IsEqualTo(german);
        }

        // Once the first section shows the system date or time, a later section with either code shows the same. Recorded with Excel 16
        [Test]
        [Arguments(3.25, "[>5][$-F800]0;[$-F800]0", "Tuesday, 3 January 1900")]
        [Arguments(3.25, "[>5][$-F800]0;[$-F400]h", "Tuesday, 3 January 1900")]
        [Arguments(3.25, "[>5][$-F400]0;[$-F800]0", "6:00:00 AM")]
        [Arguments(3.25, "[>5][$-F800]0;[<2]0;[$-F800]?/2", "Tuesday, 3 January 1900")]
        [Arguments(0.0, "[$-F800]d;d;[$-F800]d", "Saturday, 0 January 1900")]
        [Arguments(3.25, "[>5][$-F800]0;0", "3")]
        [Arguments(3.25, "[>5][$-F800]0;[$-F800]@", "3.25")]
        public async Task SystemFormatInLaterSections(double value, string format, string expected)
        {
            var culture = new CultureInfo("");
            culture.DateTimeFormat.LongDatePattern = "dddd, d MMMM yyyy";
            culture.DateTimeFormat.LongTimePattern = "h:mm:ss tt";
            await Assert.That(Format(value, format, culture)).IsEqualTo(expected);
        }

        // Excel ignores a locale code with a space after it, but not with one before it
        [Test]
        [Arguments(408.6, "[$-F800 ]0", "409")]
        [Arguments(408.6, "[$-407 ]dddd", "Monday")]
        [Arguments(408.6, "[$- 407]dddd", "Montag")]
        public async Task LocaleCodeWithATrailingSpaceIsIgnored(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel adds half a unit and takes the hours, minutes and seconds off one after the other, with the rounding errors of each step. Recorded with Excel 16
        [Test]
        [Arguments(740234.1492908391, "s.000", "58.729")]
        [Arguments(740234.1492908391, "y[s].000", "2662985652.729")]
        [Arguments(2386371.434042263, "s.000", "1.251")]
        [Arguments(2908957.097312911, "s.000", "7.835")]
        [Arguments(45.108172743055555, "s.00", "46.13")]
        [Arguments(0.7115914351851852, "h:mm:ss", "17:04:41")]
        [Arguments(0.17174189814814814, "h:mm:ss", "4:07:19")]
        [Arguments(740234.9308043981, "[h]:mm:ss", "17765638:20:21")]
        [Arguments(1.3816072337962964, "[m]:ss.00", "1989:30.86")]
        [Arguments(0.54390625, "[s]", "46994")]
        [Arguments(0.54390625, "[h]:mm:ss", "13:03:13")]
        public async Task SecondsRoundLikeExcel(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A locale code can be a language tag. Excel knows the tags of Windows, in any case, and takes the longest tag it knows that the text starts with.
        // A text that it does not know is a number or nothing, and the names are then those of the culture. Recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "[$-JA-JP]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|11 午前|1901|明治34")]
        [Arguments(408.4912697209919, "[$-ja-jp]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|11 午前|1901|明治34")]
        [Arguments(408.4912697209919, "[$-ja-XX]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|11 午前|1901|明治34")]
        [Arguments(408.4912697209919, "[$-ja-]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|11 午前|1901|明治34")]
        [Arguments(408.4912697209919, "[$-ja]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|2|11 午前|1901|明治34")]
        [Arguments(408.4912697209919, "[$-ru]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понедельник|Пн|Февраль|фев|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-fr]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "lundi|lun.|février|févr.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-de]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Montag|Mo|Februar|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ff]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "aaɓnde|aaɓ|colte|col|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-be]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "панядзелак|пн|люты|лют|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-aa]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Etleeni|Etl|Kudo|Nah|11 saaku|1901|1901")]
        [Arguments(408.4912697209919, "[$-zh-Hans]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "星期一|週一|二月|2月|11 上午|1901|1901")]
        [Arguments(408.4912697209919, "[$-zh-CHT]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "星期一|週一|二月|二月|11 上午|1901|1901")]
        [Arguments(408.4912697209919, "[$-sr-Cyrl-CS]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понедељак|пон.|фебруар|феб.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-iw]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "יום שני|יום ב|פברואר|פבר|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-es-ES_tradnl]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "lunes|lu.|febrero|feb.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-zh-CN_stroke]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "星期一|周一|二月|2月|11 上午|1901|1901")]
        [Arguments(408.4912697209919, "[$-ru-UA]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понедельник|пн|февраль|февр.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ru-UA-XX]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понедельник|пн|февраль|февр.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ru-XX-UA]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понедельник|Пн|Февраль|фев|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-sr-Cyrl-XX]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понедељак|пон.|фебруар|феб.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ru-x-abc]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понедельник|Пн|Февраль|фев|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ja-JP-x-gengo]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|11 午前|1901|明治34")]
        [Arguments(408.4912697209919, "[$-ar-SA]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "الإثنين|الإثنين|فبراير|فبراير|11 ص|1901|1901")]
        [Arguments(408.4912697209919, "[$-ar]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "الإثنين|الإثنين|فبراير|فبراير|ف|11 ص|1901|1901")]
        [Arguments(408.4912697209919, "[$-bg]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "понеделник|пон|февруари|фев|ф|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-zz]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ru_RU]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ru ]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$- ru]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ja -JP]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-x-ru]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-419-ru]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-ab]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-11]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|11 午前|1901|明治34")]
        [Arguments(408.4912697209919, "[$-10011]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "月曜日|月|2月|2|11 午前|1901|1901")]
        [Arguments(408.4912697209919, "[$-811]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-7C92]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "دووشەممە|دووشەممە|شوبات|شوبات|11 پ.ن|1901|1901")]
        [Arguments(408.4912697209919, "[$-C6B]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Lunes|Lun|Hatun puquy|Hat|11 a.m.|1901|1901")]
        [Arguments(408.4912697209919, "[$-ku-Arab]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "دووشەممە|دووشەممە|شوبات|شوبات|11 پ.ن|1901|1901")]
        [Arguments(408.4912697209919, "[$-quz-PE]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Lunes|Lun|Hatun puquy|Hat|11 a.m.|1901|1901")]
        [Arguments(408.4912697209919, "[$€-ja-JP]dddd ggge", "€月曜日 明治34")]
        [Arguments(43831.75, "[$¥-ja]dddd ggge", "¥水曜日 令和2")]
        [Arguments(408.4912697209919, "[$-ja-JP]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$-aa]h A/P", "11 saaku")]
        [Arguments(43831.75, "[$-aa]h A/P", "6 carra")]
        [Arguments(408.4912697209919, "[$-en-US]h A/P", "11 AM")]
        [Arguments(43831.75, "[$-ar]h A/P", "6 م")]
        [Arguments(408.4912697209919, "[$-ja-JP]0 AM/PM", "408 午前")]
        [Arguments(43831.75, "[$-ja]gggee", "令和02")]
        [Arguments(43831.75, "[$-11]gggee", "令和02")]
        [Arguments(408.4912697209919, "[$-ja-JP]yy", "01")]
        [Arguments(408.4912697209919, "[$-ccp]mmmmm", "")]
        [Arguments(408.4912697209919, "[$-ja-JP]dddd;[$-ru]dddd", "月曜日")]
        [Arguments(408.4912697209919, "0;[$-ja-JP]dddd", "408")]
        public async Task LanguageTagInLocaleCode(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel reads a locale that is no language tag as a hexadecimal number, and it takes any text for one. A letter after F is a digit too, so G is 16 and X is 33,
        // and any other character is its distance from the digit 0, so a space is -16 and a dash is -3. With any [$...] code, b is the year of the usual calendar. Recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "[$-G]dddd mmmm", "lunedì febbraio")]
        [Arguments(408.4912697209919, "[$-40G]dddd mmmm", "lunedì febbraio")]
        [Arguments(408.4912697209919, "[$-x]dddd mmmm", "Senin Februari")]
        [Arguments(408.4912697209919, "[$-4G9]dddd mmmm", "Monday February")]
        [Arguments(408.4912697209919, "[$-0x409]dddd mmmm", "Monday February")]
        [Arguments(408.4912697209919, "[$-g]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "lunedì|lun|febbraio|feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-4 09]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 am|1901|1901")]
        [Arguments(408.4912697209919, "[$-4-0-9]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|34|明治34")]
        [Arguments(408.4912697209919, "[$-409 ]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$- 409]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-C]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "lundi|lun.|février|févr.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-c]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "lundi|lun.|février|févr.|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-4~9]dddd\"|\"ddd\"|\"mmmm\"|\"mmm\"|\"h AM/PM\"|\"yyyy\"|\"ggge", "Monday|Mon|February|Feb|11 AM|1901|1901")]
        [Arguments(408.4912697209919, "[$-zz]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$-ru_RU]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$-]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$-407 ]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$- 407]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$-x-abc]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$-G]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$€]bbbb", "€1901")]
        [Arguments(408.4912697209919, "[$]bbbb", "1901")]
        [Arguments(408.4912697209919, "[$€-]bbbb", "€1901")]
        [Arguments(408.4912697209919, "[$-7041E]bbbb", "2444")]
        [Arguments(408.4912697209919, "[$-]dddd", "Monday")]
        [Arguments(408.4912697209919, "[$- 411]ggge", "1901")]
        public async Task LocaleCodeIsANumberOfAnyText(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // An elapsed time without any other date code adds half a second to the days and multiplies them by 60 for the seconds, by 60 for the minutes and by 24, with the rounding errors of each step. Recorded with Excel 16
        [Test]
        [Arguments(0.01171875, "[s]", "1012")]
        [Arguments(0.00921875, "[s]", "796")]
        [Arguments(0.0338136574074074, "[s]", "2922")]
        [Arguments(0.1284548611111111, "[s]", "11099")]
        [Arguments(673.07234375, "[s]", "58153450")]
        [Arguments(-0.06178819444444444, "[s]", "-5339")]
        [Arguments(0.1256886574074074, "[mm]", "181")]
        [Arguments(0.1256886574074074, "[m]", "181")]
        [Arguments(0.5742997685185185, "[m]", "826")]
        [Arguments(0.1666608796296296, "[hh]", "04")]
        [Arguments(0.1666608796296296, "[h]", "4")]
        [Arguments(0.2916608796296296, "[h]", "6")]
        [Arguments(1.0833275462962961, "[h]", "26")]
        public async Task ElapsedTimeAloneRoundsLikeExcel(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel shows Sept, am and pm for nine English locales, and Sep, AM and PM for the others. It knows no language for 5009. Recorded with Excel 16
        [Test]
        [Arguments(44082.75, "[$-1409]mmm h AM/PM", "Sept 6 pm")]
        [Arguments(44082.75, "[$-4809]mmm h AM/PM", "Sept 6 pm")]
        [Arguments(44082.75, "[$-809]mmm h AM/PM", "Sep 6 PM")]
        [Arguments(44082.75, "[$-1009]mmm h AM/PM", "Sep 6 PM")]
        [Arguments(44082.75, "[$-4009]mmm h AM/PM", "Sep 6 PM")]
        [Arguments(44082.75, "[$-5009]h A/P", "6 P")]
        public async Task EnglishLocaleCodes(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // After an AM/PM, Excel misreads the code after [h] if the section has no other hour. d then shows the minute and dd the second. Recorded with Excel 16
        [Test]
        [Arguments("AM/PM[h]d", "PM58814")]
        [Arguments("AM/PM[h]yyyy-d", "PM588-15")]
        [Arguments("AM/PM[h]dd", "PM58824")]
        [Arguments("AM/PM[h]ddd", "PM58824")]
        [Arguments("AM/PM[h]dddd", "PM58819")]
        [Arguments("AM/PM[h]mm", "PM588")]
        [Arguments("AM/PM[h]s", "PM588/")]
        [Arguments("AM/PM[h]ss", "PM588:")]
        [Arguments("AM/PM[h]e", "PM588๑๕")]
        [Arguments("AM/PM[h]ee", "PM588พ.")]
        [Arguments("AM/PM[h]g", "PM588")]
        [Arguments("AM/PM[h]ggg", "PM588๑๕")]
        [Arguments("AM/PM[h]mmmmm", "PM588๕")]
        [Arguments("AM/PM[h]aaa", "PM588")]
        [Arguments("AM/PM[h]bb", "PM588")]
        [Arguments("AM/PM[h]General", "PM588")]
        [Arguments("A/P[hh]d", "P58814")]
        [Arguments("AM/PM[hhhh]d", "PM058814")]
        [Arguments("dAM/PM.0\"x\"[h]d", "15PM.0x1114")]
        [Arguments("AM/PM[h]d:mm:ss", "PM58814:14:24")]
        [Arguments("AM/PM[h][Red]d", "PM58814")]
        [Arguments("[$-409]AM/PM[h]e", "PM58815")]
        [Arguments("[$-409]AM/PM[h]ee", "PM588Wed")]
        [Arguments("[$-411]AM/PM[h]ee", "午後588水")]
        [Arguments("[$-411]AM/PM[h]ggg", "午後58815")]
        [Arguments("[$-0]AM/PM[h]ee", "PM588Wednesday")]
        [Arguments("[$-400]AM/PM[h]ee", "PM588Wed")]
        [Arguments("[$€]AM/PM[h]e", "€PM58815")]
        [Arguments("[$€]AM/PM[h]ee", "€PM588Wednesday")]
        [Arguments("[$-60409]AM/PM[h]mmmmm", "PM5889")]
        [Arguments("[$-7041E]AM/PM[h]dddd", "PM58862")]
        [Arguments("AM/PM[h]dddd[$-7041E]", "PM58819")]
        [Arguments("AM/PM[h]e[$-7041E]", "PM588๑๕")]
        [Arguments("B2AM/PM[h]e", "PM588๑๑")]
        [Arguments("B2[$-409]AM/PM[h]ee", "PM588AlArbia'a")]
        [Arguments("AM/PM[h]h", "PM588588")]
        [Arguments("AM/PM[h]hd", "PM58858815")]
        [Arguments("A/P[hhh]d|h|m", "P58815|588|14")]
        [Arguments("AM/PM[m]d", "PM3528015")]
        [Arguments("AM/PM[m]hd", "PM1458815")]
        [Arguments("[h]d", "104641815")]
        public async Task CodeAfterElapsedHoursAndAmPm(string format, string expected)
        {
            await Test(43600.76, format, expected);
        }

        // Excel rounds the value once to the most digits of a fraction of a second in the section. A fraction with fewer digits drops the others. Recorded with Excel 16
        [Test]
        [Arguments(43600.0, "ss.00General.0", "00.000.500022434.0")]
        [Arguments(12345.678912, "ss.00General.0", "38.000.180001534.0")]
        [Arguments(45000.123456789, "ss.00General.0", "46.6767.15697153.6")]
        [Arguments(43600.0, "ss.0General.00", "00.00.500022434.00")]
        [Arguments(12345.678912, "ss.0General.00", "38.00.180001534.00")]
        [Arguments(45000.123456789, "ss.0General.00", "46.667.15697153.67")]
        [Arguments(43600.0, "ss.000General.00", "00.0000.499770977.00")]
        [Arguments(12345.678912, "ss.000General.00", "37.997997.2998763.99")]
        [Arguments(45000.123456789, "ss.000General.00", "46.667667.0692619.66")]
        [Arguments(43600.0, "ss.000\"|\"General\"|\"ss.0", "00.000|0.499770977|00.0")]
        [Arguments(12345.678912, "ss.000\"|\"General\"|\"ss.0", "37.997|997.2998763|37.9")]
        [Arguments(45000.123456789, "ss.000\"|\"General\"|\"ss.0", "46.667|667.0692619|46.6")]
        [Arguments(43600.0, "ss.00\"|\"ss.0\"|\"General", "00.00|00.0|0.500022434")]
        [Arguments(12345.678912, "ss.00\"|\"ss.0\"|\"General", "38.00|38.0|0.180001534")]
        [Arguments(45000.123456789, "ss.00\"|\"ss.0\"|\"General", "46.67|46.6|67.15697153")]
        [Arguments(43600.0, "ss.0\"|\"ss.00\"|\"General", "00.0|00.00|0.500022434")]
        [Arguments(12345.678912, "ss.0\"|\"ss.00\"|\"General", "38.0|38.00|0.180001534")]
        [Arguments(45000.123456789, "ss.0\"|\"ss.00\"|\"General", "46.6|46.67|67.15697153")]
        [Arguments(43600.0, "d.00\"|\"General.0", "15.00|0.500022434.0")]
        [Arguments(12345.678912, "d.00\"|\"General.0", "18.00|0.180001534.0")]
        [Arguments(45000.123456789, "d.00\"|\"General.0", "15.67|67.15697153.6")]
        [Arguments(43600.0, "ss.000\"|\"ss.0\"|\"General\"|\"ss", "00.000|00.0|0.499770977|00")]
        [Arguments(12345.678912, "ss.000\"|\"ss.0\"|\"General\"|\"ss", "37.997|37.9|997.2998763|37")]
        [Arguments(45000.123456789, "ss.000\"|\"ss.0\"|\"General\"|\"ss", "46.667|46.6|667.0692619|46")]
        [Arguments(12345.678912, "[mm]:ss.000\"|\"ss.0", "17777777:37.997|37.9")]
        [Arguments(12345.678912, "ss.00\"|\"[h]\"|\"ss.0", "38.00|4|38.0")]
        [Arguments(12345.678912, "[s].000\"|\".0\"|\"General", "1066666657.997|.9|997.2998763")]
        public async Task SecondsRoundToTheMostDigitsOfTheSection(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
