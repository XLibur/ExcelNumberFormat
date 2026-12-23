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
    }
}
