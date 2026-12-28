using System.Linq;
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
        [Arguments("#/#*", false)]
        [Arguments("0*", false)]
        [Arguments("0_", false)]
        [Arguments("0\\", false)]
        [Arguments("*", false)]
        [Arguments("\"a\"*", false)]
        [Arguments("@*", false)]
        [Arguments("h*", false)]
        [Arguments("General*", false)]
        [Arguments("0E+0*", false)]
        [Arguments("0;0_", false)]
        [Arguments("[Red]*", false)]
        [Arguments("0**", true)]
        [Arguments("0\\\\", true)]
        [Arguments("0*_", true)]
        [Arguments("#/#*;", true)]
        [Arguments("0*;0", true)]
        public async Task EscapeWithoutCharacter(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        // Recorded with an Australian Excel 16, which spells these as [Colour5]. A file always has [Color5]
        [Test]
        [Arguments("[Color5][Color6]0", false)]
        [Arguments("[Color5][Red]0", false)]
        [Arguments("[Red][Color5]0", false)]
        [Arguments("[Color5][Color6]h", false)]
        [Arguments("0[Color5]0[Color6]", false)]
        [Arguments("[Color0]0", false)]
        [Arguments("[Color57]0", false)]
        [Arguments("[Color100]0", false)]
        [Arguments("[Color 99999999999]0", false)]
        [Arguments("[Color]0", false)]
        [Arguments("[Color-1]0", false)]
        [Arguments("[Color57]h", false)]
        [Arguments("[Color5]0", true)]
        [Arguments("[color5]0", true)]
        [Arguments("[Color 5]0", true)]
        [Arguments("[Color01]0", true)]
        [Arguments("[Color56]0", true)]
        [Arguments("[Color5x]0", true)]
        [Arguments("[Color5]0;[Color6]-0", true)]
        [Arguments("[Color5][>5]0", true)]
        public async Task NumberedColors(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "0°", "408°")]
        [Arguments(-1.3, "0.0°C", "-1.3°C")]
        [Arguments(408.4912697209919, "#/#中", "817/2中")]
        [Arguments(408.4912697209919, "0E+0°", "4E+2°")]
        [Arguments(408.4912697209919, "0E+°0", "4E°+2")]
        [Arguments(408.4912697209919, "0.0°0", "408.4°9")]
        [Arguments(408.4912697209919, "#,##0°,", "408°,")]
        [Arguments(-1.3, "°", "-°")]
        [Arguments(-1.3, "General°", "-1.3°")]
        [Arguments(408.4912697209919, "h°mm", "11°47")]
        [Arguments(408.4912697209919, "mm:ss.0秒", "47:25.7秒")]
        [Arguments(408.4912697209919, "[h]時mm分", "9803時47分")]
        [Arguments(408.4912697209919, "yyyy年m月d日", "1901年2月11日")]
        [Arguments(408.4912697209919, "AM/PM°", "AM°")]
        [Arguments(408.4912697209919, "0ß", "408ß")]
        [Arguments(408.4912697209919, "0å", "408å")]
        [Arguments(408.4912697209919, "0😀", "408😀")]
        [Arguments(408.4912697209919, "0１", "408１")]
        [Arguments(408.4912697209919, "0Ｄ", "408Ｄ")]
        [Arguments(408.4912697209919, "0．0", "40．8")]
        [Arguments(408.4912697209919, "0％", "408％")]
        [Arguments(408.4912697209919, "￥0", "￥408")]
        [Arguments(408.4912697209919, "0ſ", "408ſ")]
        [Arguments(408.4912697209919, "hſ", "11ſ")]
        [Arguments(408.4912697209919, "0ﬁ", "408ﬁ")]
        [Arguments(408.4912697209919, "#°#/8", "408°4/8")]
        [Arguments(408.4912697209919, "#/8°0", "2150944277/8265582°0")]
        [Arguments(408.4912697209919, "# ?/12°5", "408 2/1 °5")]
        [Arguments(-1.3, "中;文", "文")]
        public async Task NonAsciiLiterals(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel takes these for a code letter, a digit or a separator. Recorded with Excel 16
        [Test]
        [Arguments("0é", false)]
        [Arguments("é", false)]
        [Arguments("È", false)]
        [Arguments("ñ", false)]
        [Arguments("Ñ", false)]
        [Arguments("ℕ", false)]
        [Arguments("ⓔ", false)]
        [Arguments("ḇ", false)]
        [Arguments("ɘ", false)]
        [Arguments("yyyy年0", false)]
        [Arguments("0\\é", true)]
        [Arguments("0\"é\"", true)]
        [Arguments("\"é\"0", true)]
        public async Task NonAsciiCodes(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        // Excel takes some characters for a digit, another placeholder, a separator, a point, a % or the E of an exponent. Recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "٠", "408")]
        [Arguments(408.4912697209919, "٠٠٠٠", "0408")]
        [Arguments(408.4912697209919, "०", "408")]
        [Arguments(408.4912697209919, "〇〇〇〇", "0408")]
        [Arguments(408.4912697209919, "⓿", "408")]
        [Arguments(408.4912697209919, "꯰", "408")]
        [Arguments(408.4912697209919, "؞", "408")]
        [Arguments(408.4912697209919, "⁗⁗⁗⁗", "408")]
        [Arguments(408.4912697209919, "⁇⁇⁇⁇", " 408")]
        [Arguments(408.4912697209919, "꘏꘏꘏꘏", " 408")]
        [Arguments(408.4912697209919, "\u2024\u2024", "408..")]
        [Arguments(408.4912697209919, "⁒⁒", "$$")]
        [Arguments(408.4912697209919, "⁒#,##٠.٠٠", "$408.49")]
        [Arguments(408.4912697209919, "⁏⁏", "⁏⁏")]
        [Arguments(408.4912697209919, "٠⁏;-٠⁏;⁒", "40849⁏")]
        [Arguments(408.4912697209919, "#⁏ ?/?", "40849⁏ 1/8")]
        [Arguments(408.4912697209919, "0⁏/0", "326793⁏/8")]
        [Arguments(408.4912697209919, "h;⁏", "11")]
        [Arguments(408.4912697209919, "# ⁇/⁇⁇", "408 28/57")]
        [Arguments(408.4912697209919, "٠/٠٠٠", "350894/859")]
        [Arguments(408.4912697209919, "٠.٠,", "0.4")]
        [Arguments(408.4912697209919, "[<5]٠\u037E[>9]٠⁏;General", "40849⁏")]
        [Arguments(408.4912697209919, "٠1", "4081")]
        [Arguments(408.4912697209919, "0É+0", "4É+2")]
        [Arguments(408.4912697209919, "0.0é-0", "4.1é2")]
        [Arguments(408.4912697209919, "0É-0", "4É2")]
        [Arguments(408.4912697209919, "0,É+0", "4É+2")]
        [Arguments(408.4912697209919, "#,##٠É+0", "408É+0")]
        [Arguments(408.4912697209919, "[Red]٠;[Blue]؞", "408")]
        [Arguments(408.4912697209919, "h\u2024s", "11\u202426")]
        [Arguments(408.4912697209919, "h.\u2024.0", "11.\u2024.7")]
        [Arguments(408.4912697209919, "0:.\u2024", "408:.\u2024")]
        [Arguments(408.4912697209919, "0:⳹x\u2024", "408:⳹x\u2024")]
        [Arguments(408.4912697209919, "0AM/PM\u2024.⳹", "408AM\u2024.⳹")]
        [Arguments(408.4912697209919, "B1\u2024", "\u2024")]
        [Arguments(408.4912697209919, "0\u20240\u2024", "408.5.")]
        [Arguments(408.4912697209919, "ss.٠٠٠", "25.704")]
        [Arguments(408.4912697209919, "h:mm:ss.٠٠", "11:47:25.70")]
        [Arguments(408.4912697209919, "mm:ss⳹〇", "47:25.7")]
        [Arguments(408.4912697209919, ":.٠", ":.7")]
        [Arguments(408.4912697209919, "B1h.٠", "11.7")]
        [Arguments(408.4912697209919, "ƀ1", "")]
        [Arguments(408.4912697209919, "ƀ1d", "11")]
        [Arguments(408.4912697209919, "Ḃ2yyyy", "1318")]
        [Arguments(408.4912697209919, "ḃ1B1d", "11")]
        [Arguments(408.4912697209919, "[Red]ⓑ1h", "11")]
        public async Task NonAsciiSymbols(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The zeros of a second are one character, with no brackets between them. A symbol does not count in brackets. Recorded with Excel 16
        [Test]
        [Arguments("0;0;0;⁏@")]
        [Arguments("٠h")]
        [Arguments("٠General")]
        [Arguments("General٠")]
        [Arguments("٠@")]
        [Arguments("[$-4٠9]d")]
        [Arguments("ss.٠0")]
        [Arguments("ss.0٠")]
        [Arguments("ss.٠↉꯰")]
        [Arguments("ss.0[Red]0")]
        [Arguments("ss.0[$-409]0")]
        [Arguments("ss.٠[Red]٠")]
        [Arguments("B1٠")]
        [Arguments("ƀ1 0")]
        [Arguments("hÉ+")]
        [Arguments("É")]
        [Arguments("xÉ+0")]
        [Arguments("0É+0É+0")]
        [Arguments("\u02C9")]
        public async Task NonAsciiSymbolsThatAreInvalid(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("aaa0", false)]
        [Arguments("aaa%", false)]
        [Arguments("aaa @", false)]
        [Arguments("aaa:0", false)]
        [Arguments("aaaE", false)]
        [Arguments("aaa", true)]
        public async Task WeekdayNextToNumber(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(":0", false)]
        [Arguments(":0/", false)]
        [Arguments(":/:0", false)]
        [Arguments("0:E+/", false)]
        [Arguments("0/:", false)]
        [Arguments("0:/@", false)]
        [Arguments("0:/h", false)]
        [Arguments("0:General", false)]
        [Arguments("0:/", true)]
        [Arguments("0:/;@", true)]
        public async Task NumberAfterColon(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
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

        // A fraction of a second makes an m next to it the minute, and Excel rejects an [s] after a minute. Recorded with Excel 16
        [Test]
        [Arguments("dAM/PMm.0AM/PM[s]", false)]
        [Arguments("m.0[s]", false)]
        [Arguments("mm.0[ss]", false)]
        [Arguments("m.0\"x\"[s]", false)]
        [Arguments(".0m[s]", false)]
        [Arguments("d.0mAM/PM[s]", false)]
        [Arguments("mGeneral.00[s]", false)]
        [Arguments("m.0[s]mmm", false)]
        [Arguments("mmm.0[s]", true)]
        [Arguments("AM/PMd.0[s]", true)]
        [Arguments("mAM/PM[s]", true)]
        [Arguments("m[s].0", true)]
        [Arguments("[s]m.0", true)]
        [Arguments("m.0[h]", true)]
        public async Task ElapsedSecondsAfterAMinute(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        /// <summary>
        /// Excel rejects a locale code where nothing follows its first comma, and a language tag that Excel knows with the private part of the system date or time. Recorded with Excel 16.
        /// </summary>
        [Test]
        [Arguments("[$-ru,]d mmmm", false)]
        [Arguments("[$-ru-RU,]d mmmm", false)]
        [Arguments("[$-409,]d mmmm", false)]
        [Arguments("[$-,]d mmmm", false)]
        [Arguments("[$x-ru,]d mmmm", false)]
        [Arguments("[$-de,]\"x\"", false)]
        [Arguments("[$€-de,]0", false)]
        [Arguments("[$-409-x-sysdate,]d mmmm", false)]
        [Arguments("[$-ru,,]d mmmm", true)]
        [Arguments("[$-ru,RU,]d mmmm", true)]
        [Arguments("[$-,,]mmmm", true)]
        [Arguments("[$-40C,,]mmmm", true)]
        [Arguments("[$€,]0", true)]
        [Arguments("[$-409-x-abcdefghi,x]d", false)]
        [Arguments("[$-409-x-abcdefgh,x]d", true)]
        [Arguments("[$-de,x-abcdefghi]d mmmm", true)]
        [Arguments("[$-409,x-abcdefghi]d mmmm", true)]
        [Arguments("[$-de-x-sysdate]d mmmm", false)]
        [Arguments("[$-de-x-systime]d mmmm", false)]
        [Arguments("[$-en-US-x-sysdate]d mmmm", false)]
        [Arguments("[$-de-DE-X-SYSDATE]d mmmm", false)]
        [Arguments("[$-ja-JP-x-sysdate]d", false)]
        [Arguments("[$-zh-Hans-x-sysdate]d", false)]
        [Arguments("[$-de-DE-y-x-sysdate]d mmmm", false)]
        [Arguments("[$-de-DE-x-sysdat]d mmmm", true)]
        [Arguments("[$-de-DE-x-sysdatx]d mmmm", true)]
        [Arguments("[$-de,x-sysdate]d mmmm", true)]
        [Arguments("[$-xx-x-sysdate]d mmmm", true)]
        public async Task CommaAndSystemDateInALocaleCode(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        /// <summary>
        /// A locale code can be a language tag, where an x starts a private part, as in [$-x-sysdate]. Excel takes up to 8 characters after "x-". Recorded with Excel 16.
        /// </summary>
        [Test]
        [Arguments("[$-x-sysdatex]0", true)]
        [Arguments("[$-x-sysdatexx]0", false)]
        [Arguments("[$-x-sysdate-]0", true)]
        [Arguments("[$-x-sysdate-x]0", false)]
        [Arguments("[$-X-sysdatexx]0", false)]
        [Arguments("[$-x-systimexx]dddd", false)]
        [Arguments("[$-x-abc-d]0", true)]
        [Arguments("[$-x-a--]0", true)]
        [Arguments("[$-x-12345678]0", true)]
        [Arguments("[$-x-123456789]0", false)]
        [Arguments("[$-x-sysdate x]0", false)]
        [Arguments("[$-x- sysdatexx]0", false)]
        [Arguments("[$-x -sysdatexx]0", true)]
        [Arguments("[$- x-sysdatexx]0", true)]
        [Arguments("[$-ja-x-abcdefgh]0", true)]
        [Arguments("[$-ja-x-abcdefghi]0", false)]
        [Arguments("[$-en-US-x-ab-cd]0", true)]
        [Arguments("[$-en-US-x-abcdefghi]0", false)]
        [Arguments("[$-409-x-abcdefghi]0", false)]
        [Arguments("[$-x-abcdefghi-409]0", false)]
        [Arguments("[$-xx-abcdefghij]0", true)]
        [Arguments("[$-y-abcdefghij]0", true)]
        [Arguments("[$-abcdefghijk]0", true)]
        [Arguments("[$-xsysdatexx]0", true)]
        [Arguments("[$x-sysdatexx]0", true)]
        [Arguments("[$x-x-abcdefghi]0", false)]
        [Arguments("[$x-x-a-b]0", true)]
        [Arguments("[$€-x-sysdatexx]0", false)]
        [Arguments("0;[$-x-a-b]0", true)]
        [Arguments("0;[$-x-abcdefghi]0", false)]
        [Arguments("[$-x-abcdefghi]General", false)]
        public async Task PrivatePartOfLocaleCode(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        /// <summary>
        /// A section takes at most 127 digit placeholders after its first decimal point. The digits of an exponent or of a fraction do not count. Recorded with Excel 16.
        /// </summary>
        [Test]
        [Arguments("0.", 127, "", true)]
        [Arguments("0.", 128, "", false)]
        [Arguments(".", 127, "", true)]
        [Arguments(".", 128, "", false)]
        [Arguments("0.", 127, "E+0", true)]
        [Arguments("0.", 128, "E+0", false)]
        [Arguments("0.", 125, "E+000", true)]
        [Arguments("0.", 127, "%", true)]
        [Arguments("0.", 128, "%", false)]
        [Arguments("0.0;0.", 127, "", true)]
        [Arguments("0.0;0.", 128, "", false)]
        [Arguments("0;0;0.", 128, "", false)]
        [Arguments("0.0000000000000000000000000000000000000000000000000000000000000000\" \"", 63, "", true)]
        [Arguments("0.0000000000000000000000000000000000000000000000000000000000000000\" \"", 64, "", false)]
        [Arguments("0.0000000000000000000000000000000000000000000000000000000000000000\\a", 64, "", false)]
        [Arguments("0.0000000000000000000000000000000000000000000000000000000000000000,", 64, "", false)]
        [Arguments("0.000000000000000000000000000000000000000000000000000000000000%", 67, "", true)]
        [Arguments("0.000000000000000000000000000000000000000000000000000000000000%", 68, "", false)]
        [Arguments("0.", 125, "#?", true)]
        [Arguments("0.", 126, "#?", false)]
        [Arguments("0.", 126, " 0", true)]
        [Arguments("0.", 127, " 0", false)]
        [Arguments("[Red]0.", 128, "", false)]
        [Arguments("[$-409]0.", 127, "", true)]
        [Arguments("[$-409]0.", 128, "", false)]
        [Arguments("#,##0.", 128, "", false)]
        [Arguments("0.", 128, ",", false)]
        [Arguments("0 0/", 128, "", true)]
        [Arguments("0 ", 128, "/0", true)]
        [Arguments("0. 0/", 128, "", true)]
        [Arguments("0. ", 128, "/0", true)]
        [Arguments(". 0/", 128, "", true)]
        [Arguments("0. ", 127, "", true)]
        [Arguments("0. ", 128, "", false)]
        public async Task DecimalPlacesHaveALimit(string before, int zeros, string after, bool isValid)
        {
            var format = before + new string('0', zeros) + after;
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        /// <summary>
        /// Excel compiles a section into 255 bytes and starts no part of it after byte 246. It then stores all sections of a format in 255 bytes.
        /// Each row is the longest format that Excel 16 takes, or one more than that.
        /// </summary>
        [Test]
        [Arguments("", "\\a", 83, "", true)]
        [Arguments("", "\\a", 84, "", false)]
        [Arguments("", "\"\"", 124, "", true)]
        [Arguments("", "\"\"", 125, "", false)]
        [Arguments("\"", "a", 125, "\"", true)]
        [Arguments("\"", "a", 126, "\"", false)]
        [Arguments("", "\"a\"", 62, "", true)]
        [Arguments("", "\"a\"", 63, "", false)]
        [Arguments("0", "\\a", 82, "", true)]
        [Arguments("0", "\\a", 83, "", false)]
        [Arguments("*a", "\\a", 82, "", true)]
        [Arguments("*a", "\\a", 83, "", false)]
        [Arguments("€", "\\a", 82, "", true)]
        [Arguments("€", "\\a", 83, "", false)]
        [Arguments("😀", "\\a", 81, "", true)]
        [Arguments("😀", "\\a", 82, "", false)]
        [Arguments("$$", "\\a", 82, "", true)]
        [Arguments("$$", "\\a", 83, "", false)]
        [Arguments("", "\"\"", 121, "😀", true)]
        [Arguments("", "\"\"", 122, "😀", false)]
        [Arguments("0", "\"\"", 123, "", true)]
        [Arguments("0", "\"\"", 124, "", false)]
        [Arguments("0#", "\"\"", 122, "", true)]
        [Arguments("0#", "\"\"", 123, "", false)]
        [Arguments("0.0", "\\a", 81, "", true)]
        [Arguments("0.0", "\\a", 82, "", false)]
        [Arguments("#,##0", "\\a", 81, "", true)]
        [Arguments("#,##0", "\\a", 82, "", false)]
        [Arguments("0,0", "\\a", 81, "", true)]
        [Arguments("0,0", "\\a", 82, "", false)]
        [Arguments("0,", "\\a", 82, "", true)]
        [Arguments("0,", "\\a", 83, "", false)]
        [Arguments("#,##0E+0", "\\a", 78, "", true)]
        [Arguments("#,##0E+0", "\\a", 79, "", false)]
        [Arguments("0E+0", "\\a", 80, "", true)]
        [Arguments("0E+0", "\\a", 81, "", false)]
        [Arguments("0/0", "\\a", 80, "", true)]
        [Arguments("0/0", "\\a", 81, "", false)]
        [Arguments("0/05", "\\a", 79, "", true)]
        [Arguments("0/05", "\\a", 80, "", false)]
        [Arguments("# ?/?", "\\a", 79, "", true)]
        [Arguments("# ?/?", "\\a", 80, "", false)]
        [Arguments("5", "\"\"", 122, "", true)]
        [Arguments("5", "\"\"", 123, "", false)]
        [Arguments("y", "\\a", 82, "", true)]
        [Arguments("y", "\\a", 83, "", false)]
        [Arguments("y:", "\\a", 81, "", true)]
        [Arguments("y:", "\\a", 82, "", false)]
        [Arguments(":y", "\\a", 81, "", true)]
        [Arguments(":y", "\\a", 82, "", false)]
        [Arguments("::", "\\a", 82, "", true)]
        [Arguments("::", "\\a", 83, "", false)]
        [Arguments("s.00", "\\a", 82, "", true)]
        [Arguments("s.00", "\\a", 83, "", false)]
        [Arguments("AM/PM", "\\a", 79, "", true)]
        [Arguments("AM/PM", "\\a", 80, "", false)]
        [Arguments("A/P", "\\a", 80, "", true)]
        [Arguments("A/P", "\\a", 81, "", false)]
        [Arguments("B1", "\\a", 82, "", true)]
        [Arguments("B1", "\\a", 83, "", false)]
        [Arguments("General", "\\a", 82, "", true)]
        [Arguments("General", "\\a", 83, "", false)]
        [Arguments("@", "\\a", 82, "", true)]
        [Arguments("@", "\\a", 83, "", false)]
        [Arguments("[h]", "\\a", 83, "", true)]
        [Arguments("[h]", "\\a", 84, "", false)]
        [Arguments("[h]h", "\\a", 82, "", true)]
        [Arguments("[h]h", "\\a", 83, "", false)]
        [Arguments("[m]h", "\\a", 82, "", true)]
        [Arguments("[m]h", "\\a", 83, "", false)]
        [Arguments("[h]:mm:ss", "\\a", 80, "", true)]
        [Arguments("[h]:mm:ss", "\\a", 81, "", false)]
        [Arguments("[h]:mm:ss.0", "\\a", 79, "", true)]
        [Arguments("[h]:mm:ss.0", "\\a", 80, "", false)]
        [Arguments("[h]:mm:ss\"", "a", 122, "\"", true)]
        [Arguments("[h]:mm:ss\"", "a", 123, "\"", false)]
        [Arguments("[Red]", "\\a", 83, "", true)]
        [Arguments("[Red]", "\\a", 84, "", false)]
        [Arguments("[>5]", "\\a", 81, "", true)]
        [Arguments("[>5]", "\\a", 82, "", false)]
        [Arguments("[Red][>5]", "\\a", 80, "", true)]
        [Arguments("[Red][>5]", "\\a", 81, "", false)]
        [Arguments("[DBNum1]0", "\\a", 81, "", true)]
        [Arguments("[DBNum1]0", "\\a", 82, "", false)]
        [Arguments("[$]", "\\a", 79, "", true)]
        [Arguments("[$]", "\\a", 80, "", false)]
        [Arguments("[$x]", "\\a", 78, "", true)]
        [Arguments("[$x]", "\\a", 79, "", false)]
        [Arguments("[$-409]", "\\a", 79, "", true)]
        [Arguments("[$-409]", "\\a", 80, "", false)]
        [Arguments("0[$-409]", "\\a", 78, "", true)]
        [Arguments("0[$-409]", "\\a", 79, "", false)]
        [Arguments("", "\"\"", 118, "[$-409]", true)]
        [Arguments("", "\"\"", 119, "[$-409]", false)]
        [Arguments("", "\"\"", 121, "[>5]", true)]
        [Arguments("", "\"\"", 122, "[>5]", false)]
        [Arguments(";", "\\a", 83, "", true)]
        [Arguments(";", "\\a", 84, "", false)]
        [Arguments(";;;", "\\a", 83, "", true)]
        [Arguments(";;;", "\\a", 84, "", false)]
        [Arguments("0;@", "\\a", 82, "", true)]
        [Arguments("0;@", "\\a", 83, "", false)]
        [Arguments("0;0;", "\\a", 80, "", true)]
        [Arguments("0;0;", "\\a", 81, "", false)]
        [Arguments("0;0;@", "\\a", 80, "", true)]
        [Arguments("0;0;@", "\\a", 81, "", false)]
        [Arguments("0;0;0;", "\\a", 79, "", true)]
        [Arguments("0;0;0;", "\\a", 80, "", false)]
        [Arguments("yyyy-mm-dd;dddd-yyyy-mm-dd;", "\\a", 77, "", true)]
        [Arguments("yyyy-mm-dd;dddd-yyyy-mm-dd;", "\\a", 78, "", false)]
        [Arguments(";;\"", "a", 125, "\"", true)]
        [Arguments(";;\"", "a", 126, "\"", false)]
        public async Task FormatFitsInTheBytesOfExcel(string before, string repeated, int count, string after, bool isValid)
        {
            var format = before + string.Concat(Enumerable.Repeat(repeated, count)) + after;
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        /// <summary>
        /// A section takes at most 32 items: a run of digits, a run of literals, or any other token such as a % or a date code. Recorded with Excel 16.
        /// </summary>
        [Test]
        // Percent
        [Arguments("", "%", 32, "", true)]
        [Arguments("", "%", 33, "", false)]
        [Arguments("0", "%", 31, "", true)]
        [Arguments("0", "%", 32, "", false)]
        [Arguments("", "0%", 16, "", true)]
        [Arguments("", "0%", 17, "", false)]
        [Arguments("0.0", "%", 31, "", true)]
        [Arguments("0.0", "%", 32, "", false)]
        [Arguments("#,##0.00", "%", 31, "", true)]
        [Arguments("#,##0.00", "%", 32, "", false)]
        [Arguments("0", ",%", 16, "", true)]
        [Arguments("0", "%,", 15, "", true)]
        [Arguments("0", "%,", 16, "", false)]
        // Runs of digits and of literals
        [Arguments("", "0", 255, "", true)]
        [Arguments("0", "\\a", 82, "", true)]
        [Arguments("", "0\\a", 16, "", true)]
        [Arguments("", "0\\a", 17, "", false)]
        [Arguments("", "0\"\"", 16, "", true)]
        [Arguments("", "0\"\"", 17, "", false)]
        [Arguments("0", "\"a\"_b %", 15, "", true)]
        [Arguments("0", "\"a\"_b %", 16, "", false)]
        [Arguments("0,[Red],0", "%", 31, "", true)]
        [Arguments("0,[Red],0", "%", 32, "", false)]
        // Fraction, exponent and General
        [Arguments("0/0", "%", 29, "", true)]
        [Arguments("0/0", "%", 30, "", false)]
        [Arguments("0 0/0", "%", 27, "", true)]
        [Arguments("0 0/0", "%", 28, "", false)]
        [Arguments("0E+0", "%", 29, "", true)]
        [Arguments("0E+0", "%", 30, "", false)]
        [Arguments("General", "%", 31, "", true)]
        [Arguments("General", "%", 32, "", false)]
        // Brackets
        [Arguments("[Red][>5]", "%", 32, "", true)]
        [Arguments("[Red][>5]", "%", 33, "", false)]
        [Arguments("[DBNum1]0", "%", 31, "", true)]
        [Arguments("[$-409]0", "%", 30, "", true)]
        [Arguments("[$-409]0", "%", 31, "", false)]
        [Arguments("+[$€]+", "%", 31, "", true)]
        [Arguments("+[$€]+", "%", 32, "", false)]
        // After a colon or AM/PM
        [Arguments("0:..", "%", 28, "", true)]
        [Arguments("0:..", "%", 29, "", false)]
        [Arguments("0AM/PM", "%", 30, "", true)]
        [Arguments("0AM/PM", "%", 31, "", false)]
        // Each section on its own
        [Arguments("0%0%0%0%;", "0%", 16, "", true)]
        [Arguments("0%0%0%0%;", "0%", 17, "", false)]
        [Arguments("", "%", 32, ";0", true)]
        // Text
        [Arguments("", "@", 32, "", true)]
        [Arguments("", "@", 33, "", false)]
        [Arguments("0;0;0;", "@+", 16, "", true)]
        [Arguments("0;0;0;", "@+", 17, "", false)]
        // Dates
        [Arguments("", "d ", 16, "", true)]
        [Arguments("", "d ", 17, "", false)]
        [Arguments("", "dmyh", 8, "", true)]
        [Arguments("", "dmyh", 9, "", false)]
        [Arguments("", "h:m", 10, "", true)]
        [Arguments("", "h:m", 11, "", false)]
        [Arguments("", "s.0", 16, "", true)]
        [Arguments("", "s.0", 17, "", false)]
        [Arguments("d", ".", 30, "h", true)]
        [Arguments("d", ".", 31, "h", false)]
        [Arguments("", "e+", 15, "d", true)]
        [Arguments("", "e+", 16, "d", false)]
        [Arguments("B1", "d+", 15, "", true)]
        [Arguments("B1", "d+", 16, "", false)]
        [Arguments("[$-409]B1", "%", 30, "", true)]
        [Arguments("[$-409]B1+", "%", 29, "", true)]
        [Arguments("[$-409]B1+", "%", 30, "", false)]
        [Arguments("B1..", "%", 29, "", true)]
        [Arguments("B1..", "%", 30, "", false)]
        public async Task ItemsOfASectionHaveALimit(string before, string unit, int count, string after, bool isValid)
        {
            var format = before + string.Concat(Enumerable.Repeat(unit, count)) + after;
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }
        /// <summary>
        /// The locale of a locale code cannot start with a dash, and it takes only ASCII characters. Recorded with Excel 16.
        /// </summary>
        [Test]
        [Arguments("[$--409]0", false)]
        [Arguments("[$--409]dddd mmmm", false)]
        [Arguments("[$--F800]0", false)]
        [Arguments("[$--]0", false)]
        [Arguments("[$---]0", false)]
        [Arguments("[$--x]0", false)]
        [Arguments("[$-409-]0", true)]
        [Arguments("[$-409--]0", true)]
        [Arguments("[$-a--b]0", true)]
        [Arguments("[$-é]0", false)]
        [Arguments("[$-é]dddd mmmm", false)]
        [Arguments("[$-1é]0", false)]
        [Arguments("[$-é9]0", false)]
        [Arguments("[$-x-é]0", false)]
        [Arguments("[$-ru-é]0", false)]
        [Arguments("[$-漢]0", false)]
        [Arguments("[$-４０９]0", false)]
        [Arguments("[$-4\u00a09]0", false)]
        [Arguments("[$-4\u00809]0", false)]
        [Arguments("[$-4\u007f9]0", true)]
        [Arguments("[$-4~9]0", true)]
        [Arguments("[$€-409]0", true)]
        public async Task LocaleOfLocaleCode(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        // Recorded with Excel 16. A lowercase e is the year, but an uppercase E with a sign is an exponent.
        [Test]
        [Arguments("E+y", false)]
        [Arguments("hE+", false)]
        [Arguments("E+aaa", false)]
        [Arguments("AAAx:E+", false)]
        [Arguments("aaa e+", true)]
        public async Task ExponentInDate(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }

        /// <summary>
        /// Excel takes some private parts only after a language tag that it knows, such as x-gannen, and others only without one, such as x-euro1. A locale id is no tag. The last "x-" starts the part. Recorded with Excel 16.
        /// </summary>
        [Test]
        [Arguments("[$-x-gannen]ggge", false)]
        [Arguments("[$-411-x-gannen]ggge", false)]
        [Arguments("[$-409-x-Gannen]ggge", false)]
        [Arguments("[$-zz-ZZ-x-gannen]ggge", false)]
        [Arguments("[$-ja_JP-x-gannen]ggge", false)]
        [Arguments("[$-x-y-x-gannen]ggge", false)]
        [Arguments("[$-ja -x-gannen]ggge", false)]
        [Arguments("[$-x-gannen,3]ggge", false)]
        [Arguments("[$-411-x-gannen,3]ggge", false)]
        [Arguments("[$-ja-JP-x-gannen-foo]ggge", false)]
        [Arguments("[$-ja-JP-x-gannen]ggge", true)]
        [Arguments("[$-en-US-x-gannen]ggge", true)]
        [Arguments("[$-ko-KR-x-gannen]ggge", true)]
        [Arguments("[$-x-gannenx]ggge", true)]
        [Arguments("[$-x-genlower]ggge", false)]
        [Arguments("[$-411-x-genupper]ggge", false)]
        [Arguments("[$-zz-x-genlower]ggge", false)]
        [Arguments("[$-x-nomlower]d mmmm ggge", false)]
        [Arguments("[$-de-x-genlower]ggge", true)]
        [Arguments("[$-x-nomupper]d mmmm ggge", true)]
        [Arguments("[$-ja-JP-x-nomupper]d mmmm ggge", true)]
        [Arguments("[$-x-euro1]d mmmm ggge", true)]
        [Arguments("[$-411-x-euro2]d mmmm ggge", true)]
        [Arguments("[$-ja-JP-x-euro1]d mmmm ggge", false)]
        [Arguments("[$-ru-x-EUro2]d mmmm ggge", false)]
        [Arguments("[$-x-euro3]d mmmm ggge", true)]
        [Arguments("[$-ja-JP-x-euro3]d mmmm ggge", true)]
        [Arguments("[$-x-a-x-b-x-abcdefghi]ggge", false)]
        [Arguments("[$-x-abcdefghi-x-a]ggge", true)]
        [Arguments("[$-x-gannen-x-a]ggge", true)]
        [Arguments("[$-ja-JP-x-abcdefghi-x-foo]ggge", true)]
        [Arguments("[$x-x-gannen]0", false)]
        [Arguments("[$¥-x-gannen]ggge", false)]
        [Arguments("[$-x-gannen]0", false)]
        [Arguments("[$-411-x-gannen]\"x\"", false)]
        [Arguments("[$€-de-x-euro2]0", false)]
        [Arguments("[$€-x-euro2]0", true)]
        public async Task PrivatePartThatNeedsALanguageOrNone(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }
    }
}
