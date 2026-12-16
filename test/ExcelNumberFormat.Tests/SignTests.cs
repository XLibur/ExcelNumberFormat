using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    /// <summary>
    /// Whether a negative number shows its minus sign. Every expected value is the cell text in Excel 16.0, 1904 date system,
    /// which agrees with TEXT() in every row.
    /// </summary>
    public class SignTests
    {
        // A section with a condition hides the sign only when no number of 0 or more can meet the condition
        [Test]
        [Arguments(-0.25, "[<0]0.00", "0.25")]
        [Arguments(-0.25, "[<-0.1]0.00", "0.25")]
        [Arguments(-0.25, "[<=-0.1]0.00", "0.25")]
        [Arguments(-0.25, "[=-0.25]0.00", "0.25")]
        [Arguments(-0.25, "[<=0]0.00", "-0.25")]
        [Arguments(-0.25, "[<1]0.00", "-0.25")]
        [Arguments(-0.25, "[>-0.5]0.00", "-0.25")]
        [Arguments(-0.25, "[>=-1]0.00", "-0.25")]
        [Arguments(-0.25, "[<>0]0.00", "-0.25")]
        [Arguments(-0.25, "[<=0]h:mm", "-6:00")]
        [Arguments(-0.25, "[>-0.5][h]:mm", "-6:00")]
        [Arguments(-0.25, "[>0]0;[<=0]0.00", "-0.25")]
        [Arguments(-2.0, "[>5]0;[<-1]0.00", "2.00")]
        [Arguments(-2.0, "[>5]0;[<1]0.00", "-2.00")]
        [Arguments(-2.0, "[>5]0;[=-2]0.00", "2.00")]
        [Arguments(-2.0, "[>5]0;[<>0]0.00", "-2.00")]
        public async Task ConditionDecidesTheSign(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // A second section without a condition, after a first section with one. With two number sections it hides the sign
        // when the first condition is not "=" and its operand is 0 or less. With three it always hides the sign.
        [Test]
        [Arguments(-2.0, "[>0]0.00;0.00", "2.00")]
        [Arguments(-2.0, "[>=0]0.00;0.00", "2.00")]
        [Arguments(-2.0, "[>-2]0.00;0.00", "2.00")]
        [Arguments(-2.0, "[<-3]0.00;0.00", "2.00")]
        [Arguments(-2.0, "[<>-2]0.00;0.00", "2.00")]
        [Arguments(-2.0, "[>-0.0001]0.00;0.00", "2.00")]
        [Arguments(-2.0, "[>0.0001]0.00;0.00", "-2.00")]
        [Arguments(-2.0, "[>5]0.00;0.00", "-2.00")]
        [Arguments(-2.0, "[>=1]0.00;0.00", "-2.00")]
        [Arguments(-2.0, "[=0]0.00;0.00", "-2.00")]
        [Arguments(-2.0, "[=5]0.00;0.00", "-2.00")]
        [Arguments(-2.0, "[=-0.25]0.00;0.00", "-2.00")]
        [Arguments(-10.0, "[=-2]0.00;0.00", "-10.00")]
        [Arguments(-2.0, "[>5]0;0.00;0.000", "2.00")]
        [Arguments(-2.0, "[=5]0;0.00;0.000", "2.00")]
        [Arguments(-2.0, "[>5]0;General", "-2")]
        [Arguments(-2.0, "[>0]0;General", "2")]
        [Arguments(-2.0, "0;General", "2")]
        [Arguments(-2.0, "General;General", "2")]
        public async Task SecondSectionAfterAConditionalFirst(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // A trailing text section does not count: the sections before it decide the sign
        [Test]
        [Arguments(-3.0, "[<0]0;@", "-3")]
        [Arguments(-3.0, "[<0]0.00;@", "-3.00")]
        [Arguments(-3.0, "[=-3]0;@", "-3")]
        [Arguments(-3.0, "[<0]0;0;@", "3")]
        [Arguments(-3.0, "[>5]0;0.0;@", "-3.0")]
        [Arguments(-3.0, "[>0]0;0.0;@", "3.0")]
        [Arguments(-3.0, "[>-1]0;0.0;@", "3.0")]
        [Arguments(-3.0, "0;0.0;@", "3.0")]
        [Arguments(-3.0, "0;@", "-3")]
        public async Task TrailingTextSection(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // A one-section format whose condition the value does not meet shows the value as General,
        // and hides the sign by the same rule as a second section
        [Test]
        [Arguments(-0.25, "[<-0.5]0.00", "0.25")]
        [Arguments(-1.0, "[>-0.5]0.00", "1")]
        [Arguments(-1.0, "[>-0.5]h:mm", "1")]
        [Arguments(-3.0, "[<>-3]0.00", "3")]
        [Arguments(-12345.678, "[>0]0.00", "12345.678")]
        [Arguments(-0.25, "[=5]0.00", "-0.25")]
        [Arguments(-3.0, "[>5]0.00", "-3")]
        [Arguments(-3.0, "[>5]h:mm", "-3")]
        public async Task UnmetLoneConditionShowsGeneral(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // A General first section with a condition hides the sign by the same rule as any other first section
        [Test]
        [Arguments(-2.0, "[<0]General", "-2")]
        [Arguments(-2.0, "[<1]General", "-2")]
        [Arguments(-2.0, "[<0]General;0", "2")]
        [Arguments(-2.0, "[<-1]General;0", "2")]
        [Arguments(-2.0, "[<0]General;0;0", "2")]
        [Arguments(-2.0, "[<0]General;[>5]0", "2")]
        [Arguments(-2.0, "[<1]General;0", "-2")]
        [Arguments(-2.0, "[<0]General;@", "-2")]
        [Arguments(-2.0, "[<=0]General;0", "-2")]
        [Arguments(-2.0, "[<0]0;General", "2")]
        [Arguments(-5.0, "[<0]\"a\"General;0", "a5")]
        public async Task ConditionalGeneral(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // A lone conditional General section with a literal acts as if it ended with ";General", as a number section does.
        // A bare General section, with only a color or a condition, does not
        [Test]
        [Arguments(-2.0, "[<0]\"a\"General", "a2")]
        [Arguments(-2.0, "[<0]General\"a\"", "2a")]
        [Arguments(-2.0, "[<0]\\aGeneral", "a2")]
        [Arguments(-2.0, "[<0]\" \"General", " 2")]
        [Arguments(-2.0, "[<0]General ", "2 ")]
        [Arguments(-2.0, "[<0][$€-x-euro2]General", "€2")]
        [Arguments(-2.0, "[<0][$-409]General", "2")]
        [Arguments(-2.0, "[<0]\"\"General", "2")]
        [Arguments(-2.0, "[<-1]\"a\"General", "a2")]
        [Arguments(-2.0, "[=-2]\"a\"General", "a2")]
        [Arguments(-2.0, "[<0]\"a\"General\"b\"", "a2b")]
        [Arguments(-2.0, "[<=0]\"a\"General", "-a2")]
        [Arguments(-2.0, "[<1]\"a\"General", "-a2")]
        [Arguments(-2.0, "[<0][Red]General", "-2")]
        [Arguments(-2.0, "[<-1]General", "-2")]
        [Arguments(2.0, "[<0]\"a\"General", "2")]
        [Arguments(2.0, "[<0][$-409]General", "2")]
        [Arguments(-0.5, "[<-1]\"a\"General", "0.5")]
        [Arguments(-0.5, "[=-2]\"a\"General", "-0.5")]
        public async Task LoneConditionalGeneralWithLiteral(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // The minus sign goes before the whole General section, its literals included
        [Test]
        [Arguments(-5.0, "\"a\"General", "-a5")]
        [Arguments(-5.0, "General\"a\"", "-5a")]
        [Arguments(-5.0, "\"a\"General\"b\"", "-a5b")]
        [Arguments(-5.0, "[Red]\"a\"General", "-a5")]
        [Arguments(-5.0, "\"a\" General", "-a 5")]
        [Arguments(-5.0, "\\aGeneral", "-a5")]
        [Arguments(-5.0, "[$€-x-euro2]General", "-€5")]
        [Arguments(-0.002368494, "\"a\"General", "-a0.002368494")]
        [Arguments(-123456789012.0, "\"a\"General", "-a1.23457E+11")]
        [Arguments(-5.0, "\"a\"General;\"b\"General", "b5")]
        [Arguments(-5.0, "0;\"a\"General", "a5")]
        public async Task SignBeforeGeneralLiterals(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // A section of only literal text, or an empty one, shows a minus sign where a number section would
        [Test]
        [Arguments(-2.0, "\"lit\"", "-lit")]
        [Arguments(-0.0001, "\"lit\"", "-lit")]
        [Arguments(-2.0, "\"lit\";@", "-lit")]
        [Arguments(-2.0, "\\a", "-a")]
        [Arguments(-2.0, "\"lit\";\"neg\"", "neg")]
        [Arguments(-2.0, "[>5]\"x\";\"y\"", "-y")]
        [Arguments(-2.0, "[>0]\"x\";\"y\"", "y")]
        [Arguments(-2.0, "[<-1]\"x\"", "x")]
        [Arguments(-2.0, "[<=0]\"lit\"", "-lit")]
        [Arguments(-2.0, "[>0]\"lit\"", "2")]
        [Arguments(-2.0, "[>5]0;", "-")]
        [Arguments(-2.0, "[>5]0;[<-5]0;\"z\"", "-z")]
        [Arguments(-2.0, "0;;0", "")]
        public async Task LiteralSection(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        // A number that rounds to zero has no minus sign, but a fraction and a time keep it
        [Test]
        [Arguments(-0.25, "0", "0")]
        [Arguments(-1E-9, "0.00", "0.00")]
        [Arguments(-0.25, "0;@", "0")]
        [Arguments(-0.04, "0.0", "0.0")]
        [Arguments(-0.25, "#,##0", "0")]
        [Arguments(-0.25, "00", "00")]
        [Arguments(-0.25, "#", "")]
        [Arguments(-0.25, "0 \"x\"", "0 x")]
        [Arguments(-0.001, "0%", "0%")]
        [Arguments(-0.0004, "0.0%", "0.0%")]
        [Arguments(-250.0, "#,##0,", "0")]
        [Arguments(-0.05, "0.0", "-0.1")]
        [Arguments(-0.25, "#.#", "-.3")]
        [Arguments(-0.01, "# ?/?", "-0    ")]
        [Arguments(-0.01, "?/8", "0/8")]
        [Arguments(-0.0001, "0/8", "0/8")]
        [Arguments(-0.01, "??/16", " 0/16")]
        [Arguments(-0.07, "?/?", "0/1")]
        [Arguments(-1E-10, "??/??", " 0/1 ")]
        [Arguments(-0.06, "\"a\"?/8", "a0/8")]
        [Arguments(-0.06, "?/8 \"x\"", "0/8 x")]
        [Arguments(-0.07, "?/8", "-1/8")]
        [Arguments(-1.01, "?/8", "-8/8")]
        [Arguments(-0.01, "# ?/8", "-0    ")]
        [Arguments(-1E-9, "hh:mm:ss", "-00:00:00")]
        public async Task RoundedToZero(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }
    }
}
