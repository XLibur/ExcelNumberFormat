using System;
using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// Much of the test data was adapted from the SheetJS/ssf project.
// Copyright (C) 2013-present  SheetJS. 
// Licensed under the Apache License, Version 2.0

namespace ExcelNumberFormat.Tests
{
    public class DateTests
    {
        [Test]
        public async Task TestIsDateFormatString()
        {
            await Assert.That(IsDateFormatString("dd/mm/yyyy")).IsTrue();
            await Assert.That(IsDateFormatString("dd-mmm-yy")).IsTrue();
            await Assert.That(IsDateFormatString("dd-mmmm")).IsTrue();
            await Assert.That(IsDateFormatString("mmm-yy")).IsTrue();
            await Assert.That(IsDateFormatString("h:mm AM/PM")).IsTrue();
            await Assert.That(IsDateFormatString("h:mm:ss AM/PM")).IsTrue();
            await Assert.That(IsDateFormatString("hh:mm")).IsTrue();
            await Assert.That(IsDateFormatString("hh:mm:ss")).IsTrue();
            await Assert.That(IsDateFormatString("dd/mm/yyyy hh:mm")).IsTrue();
            await Assert.That(IsDateFormatString("mm:ss")).IsTrue();
            await Assert.That(IsDateFormatString("mm:ss.0")).IsTrue();
            await Assert.That(IsDateFormatString("[$-809]dd mmmm yyyy")).IsTrue();
            await Assert.That(IsDateFormatString("#,##0;[Red]-#,##0")).IsFalse();
            await Assert.That(IsDateFormatString("0_);[Red](0)")).IsFalse();
            await Assert.That(IsDateFormatString(@"0\h")).IsFalse();
            await Assert.That(IsDateFormatString("0\"h\"")).IsFalse();
            await Assert.That(IsDateFormatString("0%")).IsFalse();
            await Assert.That(IsDateFormatString("General")).IsFalse();
            await Assert.That(IsDateFormatString(@"_-* #,##0\ _P_t_s_-;\-* #,##0\ _P_t_s_-;_-* "" - ""??\ _P_t_s_-;_-@_- ")).IsFalse();
        }

        [Test]
        public async Task TestDate()
        {
            await Test(new DateTime(2000, 1, 1), "d-mmm-yy", "1-Jan-00");
            await Test(new DateTime(2000, 1, 1, 12, 34, 56), "m/d/yyyy\\ h:mm:ss;@", "1/1/2000 12:34:56");
            await Test(new DateTime(2010, 9, 26), "yyyy-MMM-dd", "2010-Sep-26");
            await Test(new DateTime(2010, 9, 26), "yyyy-MM-dd", "2010-09-26");
            await Test(new DateTime(2010, 9, 26), "mm/dd/yyyy", "09/26/2010");
            await Test(new DateTime(2010, 9, 26), "m/d/yy", "9/26/10");
            await Test(new DateTime(2010, 9, 26, 12, 34, 56, 123), "m/d/yy hh:mm:ss.000", "9/26/10 12:34:56.123");
            await Test(new DateTime(2010, 9, 26, 12, 34, 56, 123), "YYYY-MM-DD HH:MM:SS", "2010-09-26 12:34:56");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ h:mm:ss AM/PM;@", "1/1/2020 2:35:55 PM");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ h:mm:ss aM/Pm;@", "1/1/2020 2:35:55 PM");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ h:mm:ss am/PM;@", "1/1/2020 2:35:55 PM");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ h:mm:ss A/P;@", "1/1/2020 2:35:55 P");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ h:mm:ss a/P;@", "1/1/2020 2:35:55 P");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ h:mm:ss A/p;@", "1/1/2020 2:35:55 p");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ h:mm:ss;@", "1/1/2020 14:35:55");
            await Test(new DateTime(2020, 1, 1, 14, 35, 55), "m/d/yyyy\\ hh:mm:ss AM/PM;@", "1/1/2020 02:35:55 PM");
            await Test(new DateTime(2020, 1, 1, 16, 5, 6), "m/d/yyyy\\ h:m:s AM/PM;@", "1/1/2020 4:5:6 PM");
            await Test(new DateTime(2017, 10, 16, 0, 0, 0), "dddd, MMMM d, yyyy", "Monday, October 16, 2017");
            await Test(new DateTime(2017, 10, 16, 0, 0, 0), "dddd,,, MMMM d,, yyyy,,,,", "Monday, October 16, 2017,");
            await Test(new DateTime(2020, 1, 1, 0, 35, 55), "m/d/yyyy\\ hh:mm:ss AM/PM;@", "1/1/2020 12:35:55 AM");
            await Test(new DateTime(2020, 1, 1, 12, 35, 55), "m/d/yyyy\\ hh:mm:ss AM/PM;@", "1/1/2020 12:35:55 PM");
        }

        [Test]
        public async Task TestNumericDate1900()
        {
            await Test("0", "dd/mm/yyyy", "0");
            await Test(0, "dd/mm/yyyy", "00/01/1900");
            await Test(0d, "dd/mm/yyyy", "00/01/1900");
            await Test((short)0, "dd/mm/yyyy", "00/01/1900");
            await Test(1, "dd/mm/yyyy", "01/01/1900");
            await Test(60, "dd/mm/yyyy", "29/02/1900");
            await Test(61, "dd/mm/yyyy", "01/03/1900");
            await Test(43648, "[$-409]d\\-mmm\\-yyyy;@", "2-Jul-2019");
        }

        [Test]
        public async Task TestNumericDate1904()
        {
            await Test(0, "dd/mm/yyyy", "01/01/1904", true);
            await Test(0d, "dd/mm/yyyy", "01/01/1904", true);
            await Test((short)0, "dd/mm/yyyy", "01/01/1904", true);
            await Test(1, "dd/mm/yyyy", "02/01/1904", true);
            await Test(60, "dd/mm/yyyy", "01/03/1904", true);
            await Test(61, "dd/mm/yyyy", "02/03/1904", true);
        }

        [Test]
        public async Task TestNumericDuration()
        {
            await Test(0, "[hh]:mm", "00:00");
            await Test(1, "[hh]:mm", "24:00");
            await Test(1.5, "[hh]:mm", "36:00");
        }

        [Test]
        public async Task TestTimeSpan()
        {
            await Test(TimeSpan.FromHours(100), "[hh]:mm:ss", "100:00:00");
            await Test(TimeSpan.FromHours(100), "[mm]:ss", "6000:00");
            await Test(TimeSpan.FromMilliseconds(100 * 60 * 60 * 1000 + 123), "[mm]:ss.000", "6000:00.123");

            await Test(new TimeSpan(1, 2, 31, 45), "[hh]:mm:ss", "26:31:45");
            await Test(new TimeSpan(1, 2, 31, 44, 500), "[hh]:mm:ss", "26:31:45");
            await Test(new TimeSpan(1, 2, 31, 44, 500), "[hh]:mm:ss.000", "26:31:44.500");

            await Test(new TimeSpan(-1, -2, -31, -45), "[hh]:mm:ss", "-26:31:45");
            await Test(new TimeSpan(0, -2, -31, -45), "[hh]:mm:ss", "-02:31:45");
            await Test(new TimeSpan(0, -2, -31, -44, -500), "[hh]:mm:ss", "-02:31:45");
            await Test(new TimeSpan(0, -2, -31, -44, -500), "[hh]:mm:ss.000", "-02:31:44.500");

            // A literal or empty section needs no magnitude, which TimeSpan.MinValue does not have
            await Test(TimeSpan.MinValue, "0;\"neg\"", "neg");
            await Test(TimeSpan.MinValue, "0;", "");
        }

        [Test]
        public async Task TestFractionalSeconds()
        {
            // Expected values were checked against Excel 16, which shows as many digits as there are zeros and rounds them
            await Test(12.34 / 86400, "mm:ss.0", "00:12.3");
            await Test(12.34 / 86400, "mm:ss.00", "00:12.34");
            await Test(12.345 / 86400, "mm:ss.00", "00:12.35");
            await Test(12.35 / 86400, "mm:ss.0", "00:12.4");
            await Test(588.34 / 86400, "mm:ss.0", "09:48.3");
            await Test(12.3456 / 86400, "mm:ss.000", "00:12.346");
            await Test(0.5 / 86400, "mm:ss.0", "00:00.5");

            // Stored just below .25, so Excel rounds down
            await Test(3661.25 / 86400, "h:mm:ss.0", "1:01:01.2");
            await Test(3661.26 / 86400, "h:mm:ss.0", "1:01:01.3");
            await Test(3661.26 / 86400, "h:mm:ss.00", "1:01:01.26");

            // Rounding carries into seconds, minutes and hours
            await Test(59.96 / 86400, "mm:ss.0", "01:00.0");
            await Test(59.996 / 86400, "mm:ss.00", "01:00.00");
            await Test(59.96 / 86400, "ss.0", "00.0");
            await Test(3599.96 / 86400, "mm:ss.0", "00:00.0");

            await Test(45498.123456, "mm:ss.00", "57:46.60");
            await Test(45498.123456, "yyyy-mm-dd hh:mm:ss.0", "2024-07-25 02:57:46.6");
            await Test(new DateTime(2024, 7, 25, 2, 57, 46, 598), "hh:mm:ss.0", "02:57:46.6");
            await Test(new DateTime(2024, 7, 25, 2, 57, 59, 960), "hh:mm:ss.0", "02:58:00.0");
        }

        [Test]
        public async Task TestRoundsToTheNearestSecond()
        {
            // Excel 16 rounds a time to the second when the format shows no fractions of a second.
            // 0.7601 is 18:14:32.64.
            await Test(0.7601, "hh:mm:ss", "18:14:33");
            await Test(0.7601, "mm:ss", "14:33");
            await Test(0.7601, "ss", "33");
            await Test(0.7601, "h:mm", "18:14");
            await Test(0.7601, "yyyy-mm-dd hh:mm:ss", "1900-01-00 18:14:33");
            await Test(0.7601, "[h]:mm:ss", "18:14:33");
            await Test(0.7601, "[mm]:ss", "1094:33");
            await Test(0.7601, "[ss]", "65673");
            await Test(1E-5, "hh:mm:ss", "00:00:01");
            await Test(2.5 / 86400, "[ss]", "03");
            await Test(1 + 2.5 / 86400, "[ss]", "86403");
            await Test(16831.058039430554, "[s]", "1454203415");
            await Test(1442096.9350058436, "[s]", "124597175185");

            // The carry reaches the minutes, the hours and the day
            await Test(3599.5 / 86400, "hh:mm:ss", "01:00:00");
            await Test(3599.5 / 86400, "[mm]:ss", "60:00");
            await Test(0.999995, "hh:mm:ss", "00:00:00");
            await Test(0.999995, "hh:mm AM/PM", "12:00 AM");
            await Test(0.999995, "yyyy-mm-dd", "1900-01-01");
            await Test(0.999995, "[h]:mm:ss", "24:00:00");
            await Test(0.999995, "[h]", "24");
            await Test(0.999995, "[m]", "1440");
            await Test(42369.999995, "yyyy-mm-dd hh:mm:ss", "2016-01-01 00:00:00");

            await Test(new DateTime(2024, 7, 25, 2, 57, 59, 600), "hh:mm:ss", "02:58:00");
            await Test(new TimeSpan(0, 0, 59, 59, 500), "[h]:mm:ss", "1:00:00");
        }

        [Test]
        public async Task TestNegativeDateAndTimeShowTheSignAsANumberDoes()
        {
            // Excel 16 with the 1904 date system: the magnitude, with a minus sign only where a number would get one
            await Test(-1, "yyyy-mm-dd", "-1904-01-02", isDate1904: true);
            await Test(-1, "0;yyyy-mm-dd", "1904-01-02", isDate1904: true);
            await Test(-1, "General;yyyy-mm-dd", "1904-01-02", isDate1904: true);
            await Test(-1, "[<0]yyyy-mm-dd;0", "1904-01-02", isDate1904: true);
            await Test(-1, "[>0]0;[<-5]0;yyyy-mm-dd", "-1904-01-02", isDate1904: true);
            await Test(-1, "yyyy-mm-dd;0", "1", isDate1904: true);
            await Test(-1.5, "h:mm", "-12:00", isDate1904: true);
            await Test(-1.5, "[h]:mm", "-36:00", isDate1904: true);
            await Test(-1.5, "0;[h]:mm", "36:00", isDate1904: true);
            await Test(-1.5, "[h]:mm;[h]:mm", "36:00", isDate1904: true);
            await Test(-0.7601, "hh:mm:ss", "-18:14:33", isDate1904: true);
            await Test(-0.7601, "[h]:mm:ss;-[h]:mm:ss", "-18:14:33", isDate1904: true);
            await Test(-0.7601, "mm:ss.0", "-14:32.6", isDate1904: true);
            await Test(-2.5 / 86400, "[ss]", "-03", isDate1904: true);

            // A text section is not a section for negative numbers
            await Test(-1, "yyyy-mm-dd;@", "-1904-01-02", isDate1904: true);
            await Test(-1.5, "[h]:mm;@", "-36:00", isDate1904: true);

            await Test(new TimeSpan(-1, -12, 0, 0), "[h]:mm;[h]:mm", "36:00");
        }

        [Test]
        public async Task TestNegativeDateIn1900DateSystem()
        {
            // Excel shows ##### in the cell and TEXT gives #VALUE!. The library shows the plain number.
            await Test(-1, "yyyy-mm-dd", "-1");
            await Test(-1, "0;yyyy-mm-dd", "-1");
            await Test(-0.25, "yyyy-mm-dd hh:mm", "-0.25");

            // A number section still applies, as in Excel
            await Test(-1, "yyyy-mm-dd;0", "1");
        }

        [Test]
        public async Task TestFractionalSecondsDuration()
        {
            await Test(1.96 / 86400, "[ss].0", "02.0");
            await Test(125.76 / 86400, "[mm]:ss.0", "02:05.8");
            await Test(125.76 / 86400, "[h]:mm:ss.0", "0:02:05.8");
            await Test(new TimeSpan(0, 0, 2, 5, 760), "[mm]:ss.00", "02:05.76");
            await Test(new TimeSpan(0, 0, 2, 5, 760), "[mm]:ss.0", "02:05.8");
            await Test(new TimeSpan(0, 0, 0, 59, 960), "[mm]:ss.0", "01:00.0");
            await Test(TimeSpan.FromSeconds(5.5), "[s]", "6");
        }

        [Test]
        public async Task TestSystemLongDateTime()
        {
            var date = 45498.0; // 2024-07-25
            var dateTime = 45498.5;
            var fr = new CultureInfo("fr-FR");
            var us = new CultureInfo("en-US");

            await Assert.That(Format(date, @"[$-F800]dddd\,\ mmmm\ dd\,\ yyyy", fr)).IsEqualTo(new DateTime(2024, 7, 25).ToString(fr.DateTimeFormat.LongDatePattern, fr));
            await Assert.That(Format(date, @"[$-F800]dddd\,\ mmmm\ dd\,\ yyyy", us)).IsEqualTo("Thursday, July 25, 2024");
            await Assert.That(Format(dateTime, "[$-F400]h:mm:ss AM/PM", fr)).IsEqualTo(new DateTime(2024, 7, 25, 12, 0, 0).ToString(fr.DateTimeFormat.LongTimePattern, fr));
            await Assert.That(Format(dateTime, "[$-F400]h:mm:ss AM/PM", us)).IsEqualTo(new DateTime(2024, 7, 25, 12, 0, 0).ToString(us.DateTimeFormat.LongTimePattern, us));

            // Other locale ids still use the tokens that follow
            await Assert.That(Format(date, "[$-409]yyyy-mm-dd", fr)).IsEqualTo("2024-07-25");
        }

        [Test]
        public async Task TestDateOnlyAndTimeOnly()
        {
            await Test(new DateOnly(2024, 7, 25), "yyyy-mm-dd", "2024-07-25");
            await Test(new TimeOnly(13, 45, 30), "hh:mm:ss", "13:45:30");
            await Test(new TimeOnly(13, 45, 30), "h:mm AM/PM", "1:45 PM");
        }

        [Test]
        [Arguments("da-DK", "17.08.1978")]
        [Arguments("en-US", "17/08/1978")]
        [Arguments("bg-BG", "17.08.1978")]
        [Arguments("nb-NO", "17.08.1978")]
        public async Task TestDateSeparatorCulture(string cultureName, string expected)
        {
            var actual = Format(new DateTime(1978, 8, 17), "DD/MM/YYYY", new CultureInfo(cultureName));
            await Assert.That(actual).IsEqualTo(expected);
        }

        [Test]
        public async Task TestOutOfRangeDateSerials()
        {
            // No date for these, so the value is shown as it is rather than throwing
            await Test(1e12, "yyyy-mm-dd", "1000000000000");
            await Test(double.NaN, "yyyy-mm-dd", "NaN");
            await Test(double.PositiveInfinity, "yyyy-mm-dd hh:mm", "Infinity");
            await Test(-1e12, "yyyy-mm-dd", "-1000000000000");
        }

        [Test]
        public async Task TestLargeDurations()
        {
            // More than 2^31 seconds does not wrap around
            await Test(new TimeSpan(30000, 0, 0, 0), "[s]", "2592000000");
            await Test(30000.5, "[s]", "2592043200");
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "aaa", "Mon")]
        [Arguments(408.4912697209919, "aaaa", "Monday")]
        [Arguments(408.4912697209919, "aaaaaaaa", "Monday")]
        [Arguments(45001.7, "AAA", "Thu")]
        [Arguments(45001.7, "AAAA", "Thursday")]
        [Arguments(0, "aaa", "Sat")]
        [Arguments(1, "aaa", "Sun")]
        [Arguments(7.5, "aaaa", "Saturday")]
        [Arguments(408.4912697209919, "aaaA", "MonA")]
        [Arguments(408.4912697209919, "aaaAA", "MonAA")]
        [Arguments(408.4912697209919, "aaaAAA", "Monday")]
        [Arguments(408.4912697209919, "aaaaAAA", "Monday")]
        [Arguments(408.4912697209919, "aaa\"\"aaa", "MonMon")]
        [Arguments(408.4912697209919, "aa", "aa")]
        [Arguments(408.4912697209919, "aAa", "aAa")]
        [Arguments(1234.5678, "aaam/pm", "aaPM")]
        [Arguments(1234.5678, "aaaam/pm", "MonPM")]
        [Arguments(1234.5678, "aaa/p", "aap")]
        [Arguments(1234.5678, "aaaa/p", "Monp")]
        [Arguments(1234.5678, "aaaA/P", "MonP")]
        [Arguments(1234.5678, "aaaaAM/PM", "MondayPM")]
        [Arguments(45001.7, "yyyy/m/d(aaa)", "2023/3/16(Thu)")]
        [Arguments(408.4912697209919, "xaaa", "xMon")]
        [Arguments(408.4912697209919, "aaax", "Monx")]
        [Arguments(408.4912697209919, "aaa,,d", "Mon,11")]
        [Arguments(408.4912697209919, "ss.0 aaa", "25.7 Mon")]
        [Arguments(408.4912697209919, "aaa.00", "Mon.70")]
        [Arguments(45001.7, "m aaa s", "3 Thu 0")]
        [Arguments(408.4912697209919, "[$-411]aaa", "月")]
        [Arguments(45001.7, "[$-411]aaaa", "木曜日")]
        [Arguments(45001.7, "[$-407]aaaa", "Donnerstag")]
        [Arguments(45001.7, "[$-412]aaa", "목")]
        public async Task WeekdayOfA(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "[h]:mm aaa", "9803:47 Mon")]
        [Arguments(0, "[h] aaaa", "0 Saturday")]
        [Arguments(60, "[h] aaaa", "1440 Wednesday")]
        [Arguments(45001.7, "[mm] aaa", "64802448 Thu")]
        [Arguments(7, "[s] aaa", "604800 Sat")]
        [Arguments(408.4912697209919, "[$-411][h] aaaa", "9803 月曜日")]
        public async Task WeekdayOfAInDuration(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16, in a workbook with the 1904 date system
        [Test]
        [Arguments(0, "yyyy aaa", "1904 Fri")]
        [Arguments(0, "[h] aaa", "0 Fri")]
        [Arguments(1.5, "[h] aaaa", "36 Saturday")]
        [Arguments(408.25, "aaaa", "Sunday")]
        [Arguments(408.25, "[h]:mm aaa", "9798:00 Sun")]
        public async Task WeekdayOfAIn1904(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: true);
        }

        // Recorded with Excel 16. An elapsed time alone has no upper limit, and shows 15 significant digits.
        [Test]
        [Arguments(12345678.0, "[h]\\%", "296296272%")]
        [Arguments(12345678.0, "[h]", "296296272")]
        [Arguments(12345678.0, "[m]", "17777776320")]
        [Arguments(12345678.0, "[ss]", "1066666579200")]
        [Arguments(-12345678.0, "[h]", "-296296272")]
        [Arguments(12345678.0, "[hhhhhhhhhhhhhhhhhhhhh]", "000000000000296296272")]
        [Arguments(12345678.999999998, "[h]", "296296296")]
        [Arguments(12345678.0000057, "[s]", "1066666579200")]
        [Arguments(12345678.0000058, "[s]", "1066666579201")]
        [Arguments(9007199254740.99, "[h]", "216172782113783")]
        [Arguments(98765432109876.5, "[h]", "2370370370637040")]
        [Arguments(1234567890123456.0, "[m]", "1777777761777780000")]
        [Arguments(1.23456789012345E+22, "[s]", "1066666657066660000000000000")]
        [Arguments(1E+300, "[h]", "1E+300")]
        [Arguments(double.NaN, "[h]", "NaN")]
        [Arguments(double.NegativeInfinity, "[h]", "-Infinity")]
        [Arguments(12345678.0, "[h]:mm", "12345678")]
        public async Task ElapsedTimeWithoutLimit(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
