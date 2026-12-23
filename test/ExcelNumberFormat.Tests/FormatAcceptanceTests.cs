using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    public class FormatAcceptanceTests
    {
        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "0'0?/#", "408'01/2")]
        [Arguments(0.3, "?/12 a", "4/12 a")]
        [Arguments(0.3, "?/12=0", "3/12=0")]
        [Arguments(0.5, "?/12=0", "1/1 =0")]
        [Arguments(0.5, "?/012 x", "6/01  x")]
        [Arguments(0.3, "?/12^", "4/12^")]
        [Arguments(0.3, "?/12'", "4/12'")]
        [Arguments(0.3, "?/12<", "4/12<")]
        [Arguments(0.3, "?/12>", "4/12>")]
        [Arguments(0.3, "?/12~", "4/12~")]
        [Arguments(0.3, "?/12x", "4/12x")]
        [Arguments(0.3, "?/12`", "4/12`")]
        [Arguments(0.3, "?/12|", "4/12|")]
        [Arguments(0.3, "?/12]", "4/12]")]
        [Arguments(-1.3, "X?/12", "-X16/12")]
        [Arguments(-1.3, "# ?/8 tax", "-1 2/8 tax")]
        [Arguments(408.4912697209919, "# ?=?/8", "40 8=4/8")]
        [Arguments(408.4912697209919, "#=# #/#", "40=8 1/2")]
        [Arguments(408.4912697209919, "aa#/8", "aa3268/8")]
        [Arguments(408.4912697209919, "0 ft", "408 ft")]
        [Arguments(408.4912697209919, "0.0 kW", "408.5 kW")]
        [Arguments(408.4912697209919, "0~0", "40~8")]
        [Arguments(-1.3, "0;x0", "x1")]
        [Arguments(408.4912697209919, "0aAa", "408aAa")]
        [Arguments(408.4912697209919, "x0E+0", "x4E+2")]
        [Arguments(408.4912697209919, "General x", "408.4912697 x")]
        [Arguments(-1.3, "~x", "-~x")]
        [Arguments(408.4912697209919, "h=mm", "11=47")]
        [Arguments(408.4912697209919, "yyyy|mm", "1901|02")]
        [Arguments(408.4912697209919, "h af", "11 af")]
        [Arguments(408.4912697209919, "ha/p", "11a")]
        [Arguments(408.4912697209919, "[h] c", "9803 c")]
        public async Task BareLiterals(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The letters B, E and N mean something else to Excel, and so do three or more A in one case (the weekday).
        // In "pcs" the s is a date code, which cannot be next to a number.
        [Test]
        [Arguments("0 b")]
        [Arguments("0 B")]
        [Arguments("0 E")]
        [Arguments("0 n")]
        [Arguments("0 N")]
        [Arguments("0 aaa")]
        [Arguments("0 AAAA")]
        [Arguments("0[")]
        [Arguments("0 pcs")]
        [Arguments("5 pcs")]
        [Arguments("pm 0")]
        [Arguments("0E+x")]
        [Arguments("xE+0")]
        [Arguments("0E+x0E-0")]
        public async Task CharactersThatAreNotLiterals(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "#./#,#", "23284./57")]
        [Arguments(408.4912697209919, "#./#,,#", "23284./57")]
        [Arguments(-2.71, "# ?./?,?", "-2 22./31")]
        [Arguments(-2.71, "#./?,?,?", "-271./100")]
        [Arguments(0.3, "#./1,2", "4./12")]
        [Arguments(1.3, "# ?./1,0,0 \"x\"", "1 30./100 x")]
        [Arguments(0.3, "#./0,8", "2./0")]
        [Arguments(1.3, "# 0.8/#,#", "1 3.8/10")]
        public async Task CommaInDenominatorAfterDecimalPoint(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("[Red][Red]0", false)]
        [Arguments("[Red]0[Blue]", false)]
        [Arguments("[Red][Blue]h", false)]
        [Arguments("[Red]0;[Red][Green]-0", false)]
        [Arguments("[Red]0;[Red]-0", true)]
        [Arguments("[Red][>5]0", true)]
        public async Task OneColorPerSection(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("#.#/#")]
        [Arguments("0.0/8")]
        [Arguments(".#/#")]
        [Arguments(".8#/#")]
        [Arguments("# .#/#")]
        [Arguments("0.0 #/#")]
        [Arguments(". # #/#")]
        [Arguments(",/#")]
        [Arguments(" /#")]
        [Arguments("\"a\"/#")]
        [Arguments("/8")]
        [Arguments("#/")]
        [Arguments("#/ ")]
        [Arguments("#/x")]
        [Arguments("#/#8")]
        [Arguments("?/?3")]
        [Arguments("0/0?12")]
        [Arguments("#/8.")]
        [Arguments("?/0.5")]
        [Arguments("?/#.")]
        [Arguments("?/.#")]
        [Arguments("?/12.0")]
        [Arguments("#/ .8")]
        [Arguments("?/0,12")]
        [Arguments("?/12,0")]
        [Arguments("#/#,8")]
        [Arguments("8,0/#")]
        [Arguments("#/#/#")]
        [Arguments("?/12/0")]
        [Arguments("?/12/")]
        [Arguments("#/#x/")]
        [Arguments("w/x")]
        [Arguments("/")]
        [Arguments("@/")]
        [Arguments("?/12:0")]
        [Arguments("?/0:#")]
        [Arguments("#:/#")]
        [Arguments("1:/8")]
        [Arguments("0E+0 #/#")]
        [Arguments("#/#E+0")]
        [Arguments("?/123 0E+0")]
        [Arguments("0/8E-0")]
        [Arguments("#/#:E+")]
        [Arguments("?/000001")]
        [Arguments("?/12345,6")]
        public async Task FractionsThatExcelRejects(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("#./#")]
        [Arguments("../#")]
        [Arguments(".8/#")]
        [Arguments("#.8/#")]
        [Arguments(". #/#")]
        [Arguments("# ./8")]
        [Arguments("8./#,#")]
        [Arguments("#,.8/#")]
        [Arguments("#,# #/#")]
        [Arguments("#,/#")]
        [Arguments("#/#,")]
        [Arguments("?/12,")]
        [Arguments("#/# .")]
        [Arguments("#/8 .0")]
        [Arguments("?/12 .#")]
        [Arguments("#/x #")]
        [Arguments("#/# 8")]
        [Arguments("#/8 #")]
        [Arguments("#/,8")]
        [Arguments("?/00000")]
        [Arguments("?/000000000")]
        [Arguments("?/00012")]
        [Arguments("?/12:")]
        [Arguments("0/0:x")]
        [Arguments("#/#:/")]
        [Arguments("#/#\\/")]
        [Arguments("#/#\"/\"")]
        [Arguments("0?/#[$/]")]
        [Arguments("1/8")]
        [Arguments("8,/1")]
        [Arguments("8 8/8")]
        [Arguments("./8")]
        [Arguments(":/")]
        [Arguments("x:/,")]
        public async Task FractionsThatExcelAccepts(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsTrue();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("[$-409][$-409]0")]
        [Arguments("[$-409]0[$-809]")]
        [Arguments("[$a]0[$b]")]
        [Arguments("[$a]@[$b]")]
        [Arguments("[$-409]yyyy[$-411]")]
        [Arguments("0;[$a][$b]0")]
        [Arguments("[=1][=2]0")]
        [Arguments("[=1]0[=2]")]
        [Arguments("[DBNum1][DBNum2]0")]
        [Arguments("[DBNum5]0")]
        [Arguments("[DBNum]0")]
        [Arguments("[]0")]
        [Arguments("[]")]
        [Arguments("yyyy[]")]
        [Arguments("[ ]0")]
        [Arguments("[1]0")]
        [Arguments("[x]0")]
        [Arguments("[ Red]0")]
        [Arguments("[ >1]0")]
        [Arguments("[hm]")]
        [Arguments("[hhm]")]
        [Arguments("[h h]")]
        [Arguments("[y]")]
        [Arguments("[ss.0]")]
        [Arguments("[Colour0]0")]
        [Arguments("[Colour57]0")]
        [Arguments("[Colour]0")]
        [Arguments("[Colour5][Red]0")]
        public async Task BracketsThatExcelRejects(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Recorded with Excel 16, except for [Color5] and the languages, which it accepts only in some locales
        [Test]
        [Arguments(0.5, "[$-409]0;[$-409]-0", "1")]
        [Arguments(0.5, "[$-409][Red][>0]0", "1")]
        [Arguments(0.5, "[$]0", "1")]
        [Arguments(0.5, "[DBNum10]0", "1")]
        [Arguments(0.5, "[Redish]0", "1")]
        [Arguments(0.5, "[Colour5]0", "1")]
        [Arguments(0.5, "[Colour 56]0", "1")]
        [Arguments(0.5, "[Color5]0", "1")]
        [Arguments(0.5, "[ENG][$-409]0", "1")]
        [Arguments(0.5, "[ h ]", "12")]
        [Arguments(0.5, "[hh ]", "12")]
        [Arguments(0.5, "[m ]", "720")]
        public async Task BracketsThatExcelAccepts(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("@;0")]
        [Arguments("@;")]
        [Arguments("@;[Red]")]
        [Arguments("0;0;0;\"a\";[Red]")]
        [Arguments("@;@")]
        [Arguments("\"a\"@;\"b\"")]
        [Arguments("0;@;0")]
        [Arguments("0;@;")]
        [Arguments("0;0;@;0")]
        [Arguments("0;0;@;@")]
        [Arguments("0;0;0;0")]
        [Arguments("0;0;0;0/0")]
        [Arguments("0;0;0;0E+0")]
        [Arguments("0;0;0;.")]
        [Arguments("0;0;0;%")]
        [Arguments("0;0;0;1/8")]
        [Arguments("0;0;0;General%")]
        [Arguments("0;0;0;h")]
        [Arguments("0;0;0;[h]")]
        [Arguments("0;0;0;AM/PM%")]
        [Arguments("0;0;0;AM/PM.0")]
        [Arguments("0;0;0;[=1]\"a\"")]
        [Arguments("0;0;0;;")]
        [Arguments("0;0;0;@;")]
        [Arguments("0;0;0;@;@")]
        [Arguments("0;0;[=3]0")]
        [Arguments("0;0;[=3]")]
        [Arguments("0;[=3]0;[=4]0")]
        [Arguments("[>5]@")]
        [Arguments("[>5]@;0")]
        [Arguments("0;[=1]@")]
        public async Task SectionsThatExcelRejects(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("@")]
        [Arguments("0;@")]
        [Arguments("0;0;@")]
        [Arguments("0;0;0;@")]
        [Arguments("0;0;0;\"a\"@")]
        [Arguments("0;0;0;[Red]@")]
        [Arguments("0;0;0;\"a\"")]
        [Arguments("0;0;0;General")]
        [Arguments("0;0;0;AM/PM")]
        [Arguments("0;0;0;[Red]")]
        [Arguments("0;[Red]")]
        [Arguments("0;0;0;,")]
        [Arguments("0;0;0;:")]
        [Arguments("0;0;0;")]
        [Arguments(";;;")]
        [Arguments("[=1]0;[=2]0;0")]
        [Arguments("0;[=3]0;0;@")]
        public async Task SectionsThatExcelAccepts(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsTrue();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(1234.5678, "0:", "1235:")]
        [Arguments(-1234.5678, "0:", "-1235:")]
        [Arguments(1234.5678, "0.0:", "1234.6:")]
        [Arguments(1234.5678, "#,##0:", "1,235:")]
        [Arguments(1234.5678, "0,:", "1:")]
        [Arguments(1234.5678, "0:,", "1235:,")]
        [Arguments(1234.5678, "0:.,", "1235:.,")]
        [Arguments(0.5, "0:%", "50:%")]
        [Arguments(0.5, "0%:%", "5000%:%")]
        [Arguments(0.5, "0:/", "1:/")]
        [Arguments(0.5, "0:\"a\"", "1:a")]
        [Arguments(0.5, "0:x", "1:x")]
        [Arguments(0.5, ".:", "1.:")]
        [Arguments(0.5, "0E+0:", "5E-1:")]
        [Arguments(0.5, "# ?/?:/", " 1/2:/")]
        [Arguments(0.5, "0::", "1:")]
        [Arguments(0.5, "::", ":")]
        [Arguments(0.5, "x:[Red]:", "x::")]
        [Arguments(0.5, "h::", "12:")]
        [Arguments(0.5, ":.,", ":.,")]
        [Arguments(0.5, "\"a\":/", "a:/")]
        [Arguments(0.5, "General:.", "0.5:.")]
        [Arguments(0.5, "General:/", "0.5:/")]
        [Arguments(1234.5678, "0;0;0:", "1235")]
        [Arguments(0.0, "0;0;0:", "0:")]
        public async Task ColonAfterNumber(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(":0")]
        [Arguments("0:0")]
        [Arguments("0:#")]
        [Arguments("0::0")]
        [Arguments("0:.0")]
        [Arguments("0:1")]
        [Arguments("\"a\":0")]
        [Arguments("0E+:0")]
        [Arguments("0E+0:0")]
        [Arguments("0:0E+0")]
        [Arguments("0:E+")]
        [Arguments("0:/0")]
        [Arguments("General/")]
        [Arguments("@/")]
        [Arguments("\"a\"/")]
        [Arguments("/:")]
        [Arguments("/0")]
        [Arguments("%/0")]
        [Arguments("0E+0/0")]
        public async Task NumbersWithColonOrSlashThatExcelRejects(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(0.5, "0AM/PM", "1PM")]
        [Arguments(0.0, "0AM/PM", "0AM")]
        [Arguments(1234.25, "0AM/PM", "1234AM")]
        [Arguments(0.4999999, "0AM/PM", "0PM")]
        [Arguments(0.49999, "0AM/PM", "0AM")]
        [Arguments(1234.25, "#,##0.0 AM/PM", "1,234.3 AM")]
        [Arguments(1234.25, "0,AM/PM", "1AM")]
        [Arguments(1234.25, "0AM/PM.,", "1234AM.,")]
        [Arguments(0.5, "0%AM/PM.%", "5000%PM.%")]
        [Arguments(0.5, ".AM/PM", "1.PM")]
        [Arguments(0.5, "1AM/PM", "1PM")]
        [Arguments(0.5, "0a/p", "1p")]
        [Arguments(0.5, "0AM/PM-AM/PM", "1PM-PM")]
        [Arguments(0.5, "0:AM/PM", "1:PM")]
        [Arguments(0.5, "0AM/PM:", "1PM:")]
        [Arguments(0.5, "0E+0AM/PM", "5E-1PM")]
        [Arguments(0.5, "# ?/?AM/PM/", " 1/2PM/")]
        [Arguments(1.0, "# ?/?AM/PM", "1    AM")]
        [Arguments(0.5, "1/8AM/PM", "1/8PM")]
        [Arguments(0.5, "[$-411]0AM/PM", "1午後")]
        // A negative number that rounds to zero
        [Arguments(-0.3, "0AM/PM", "0AM")]
        [Arguments(-0.75, "0,AM/PM", "0PM")]
        // Excel cannot show these: the cell is #####
        [Arguments(-0.75, "0AM/PM", "-0.75")]
        [Arguments(-0.3, "0;0AM/PM", "-0.3")]
        [Arguments(-0.75, "0;0AM/PM", "-0.75")]
        [Arguments(2958466.0, "0AM/PM", "2958466")]
        [Arguments(12345678.0, "0AM/PM", "12345678")]
        public async Task AmPmAfterNumber(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16 in a workbook with the 1904 date system
        [Test]
        [Arguments(-0.3, "0AM/PM", "0AM")]
        [Arguments(-0.75, "0AM/PM", "-1PM")]
        [Arguments(-1.25, "0;0AM/PM", "1AM")]
        [Arguments(-0.5, "# ?/?AM/PM", "- 1/2PM")]
        [Arguments(-0.75, "1/8AM/PM", "-1/8PM")]
        [Arguments(2957003.5, "0AM/PM", "2957004PM")]
        public async Task AmPmAfterNumberInDate1904(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: true);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("0AM/PM0")]
        [Arguments("0AM/PM.0")]
        [Arguments("0AM/PM/0")]
        [Arguments("0AM/PME+")]
        [Arguments("#/AM/PM")]
        [Arguments("0E+AM/PM")]
        [Arguments("0AM/PM@")]
        public async Task NumbersWithAmPmThatExcelRejects(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(".yyyy")]
        [Arguments("/yyyy")]
        [Arguments(".h")]
        [Arguments("/[h]")]
        [Arguments("\"a\".s")]
        [Arguments(".s.0")]
        [Arguments("/AM/PM")]
        [Arguments("s.0000")]
        [Arguments("h.0000")]
        [Arguments("[s].0000")]
        [Arguments("s.00000")]
        [Arguments("AM/PM0")]
        [Arguments("AM/PM#")]
        [Arguments("AM/PM1")]
        [Arguments("a/p 0")]
        [Arguments("AM/PM.0000")]
        [Arguments("[h][m]")]
        [Arguments("[h],[m]")]
        [Arguments("[h]:[m]")]
        [Arguments("[h][h]")]
        [Arguments("h[h]")]
        [Arguments("h:[m]")]
        [Arguments("HH[MM]")]
        [Arguments("HH[M]")]
        [Arguments("AM/PM.0%")]
        [Arguments("h:[s]")]
        [Arguments("s[s]")]
        [Arguments("ms[m]")]
        [Arguments("sm[m]")]
        [Arguments("[h]AM/PM")]
        [Arguments("[h]:mm AM/PM")]
        public async Task DatesThatExcelRejects(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("yyyy.")]
        [Arguments("yyyy/")]
        [Arguments("yyyy.h")]
        [Arguments(":yyyy")]
        [Arguments(":.yyyy")]
        [Arguments(":/h")]
        [Arguments(",yyyy")]
        [Arguments("-yyyy")]
        [Arguments("s.000")]
        [Arguments("s.0.0")]
        [Arguments("s.00.00")]
        [Arguments("s.0s.0")]
        [Arguments("[s].000")]
        [Arguments("AM/PM.0")]
        [Arguments("AM/PM.")]
        [Arguments("AM/PM/")]
        [Arguments("AM/PMh.0")]
        [Arguments(":.0.0/AM/PM")]
        [Arguments("y[h]")]
        [Arguments("m[h]")]
        [Arguments("s[m]")]
        [Arguments("m[s]")]
        [Arguments("AM/PM[h]")]
        [Arguments("[h];[m]")]
        [Arguments("[h]:mm:ss.000")]
        public async Task DatesThatExcelAccepts(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsTrue();
        }
    }
}
