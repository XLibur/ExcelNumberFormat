using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    public class NumberLayoutTests
    {
        // Recorded with Excel 16. A comma that does not come right after a placeholder, a digit or the decimal point is printed, once for a run of them.
        [Test]
        [Arguments(100, "0%,", "10000%,")]
        [Arguments(1234.5678, "0\"a\",", "1235a,")]
        [Arguments(1234.5678, "0\"a\",,", "1235a,")]
        [Arguments(1234567, "#\"a\",##0", "1234a,567")]
        [Arguments(5, "?\"a\",???", " a,  5")]
        [Arguments(1234.5678, "?\"a\",?\"b\",???", " a,1b,235")]
        [Arguments(5, "?,\"a\",???", " a,  5")]
        [Arguments(1234.5678, ",???", ",1235")]
        [Arguments(1234.5678, ",,0", ",1235")]
        [Arguments(1234567, ",#,##0", ",1,234,567")]
        [Arguments(-1234567.891, ",0", "-,1234568")]
        [Arguments(1234.5678, ",\"a\"0", ",a1235")]
        [Arguments(1234.5678, "0-,.0", "1234-,.6")]
        [Arguments(1234.5678, "?[$-409],???", "1,235")]
        [Arguments(5, "?[$-409],???", " ,  5")]
        [Arguments(1234.5678, "0[$€-409],", "1235€,")]
        [Arguments(1234567, "0.0\"a\",0", "1234567.0a,0")]
        [Arguments(1234.5678, "1\"a\",0", "1a,1235")]
        [Arguments(5, ",", ",")]
        [Arguments(-12, "\"a\",,", "-a,")]
        [Arguments(1234.5678, "\"a\",\"b\"", "a,b")]
        [Arguments(1234.5678, "General,", "1234.5678,")]
        [Arguments(-0.3, "General,\"a\"", "-0.3,a")]
        [Arguments(1234.5678, "\"a\",General", "a,1234.5678")]
        [Arguments(1234.5678, "[h],", "29629,")]
        [Arguments(9.96, "[h]\"a\",", "239a,")]
        [Arguments(0.5, "[ss].,", "43200.,")]
        [Arguments(0.5, "[ss].0,,", "43200.0,")]
        [Arguments(1234.5678, "#,##0_),", "1,235 ,")]
        [Arguments(-0.3, "#,##0_);(#,##0),", "(0),")]
        public async Task CommaAfterALiteralIsPrinted(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16. A comma scales right before the decimal point, unless a literal and more digits follow, and after the last digit or decimal point.
        [Test]
        [Arguments(1234.5678, "????,.0", "   1.2")]
        [Arguments(1234567, "0,.0", "1234.6")]
        [Arguments(1234567, "#,##0,.0", "1,234.6")]
        [Arguments(1234567, "0,,.0", "1.2")]
        [Arguments(1234567, "0,.0,", "1.2")]
        [Arguments(1234.5678, ".,", "1.")]
        [Arguments(1234567, "0.,,", "1.")]
        [Arguments(1234.5678, "0\"a\".,", "1a.")]
        [Arguments(1234.5678, "0,.\"a\"", "1.a")]
        [Arguments(1234.5678, "0,.0,0", "1.23")]
        [Arguments(1234.5678, "0.0,.0", "1.2.3")]
        [Arguments(1234.5678, "0,\"a\".", "1235a.")]
        [Arguments(1234.5678, "0,\"a\".0", "1234a.6")]
        [Arguments(1234.5678, "0,.0\"a\"0", "1234.5a7")]
        [Arguments(1234.5678, "0,.%0", "123456.%8")]
        [Arguments(1234.5678, "0,.\"a\"0", "1234.a6")]
        [Arguments(1234.5678, "0,,.0\"a\"0,", "1.2a3")]
        [Arguments(1234.5678, "0.,0", "1234.6")]
        [Arguments(1234.5678, "0.0,0", "1234.57")]
        [Arguments(1234567, "0,\"a\"0", "123456a7")]
        public async Task CommaScales(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16, which keeps the power of ten that commas and percents scale by, plus the number of decimals, in a signed byte.
        [Test]
        [Arguments(1E+130, "0", ',', 42, "", "10000")]
        [Arguments(5, "0", ',', 42, "", "0")]
        [Arguments(5, "0", ',', 84, "", "50000")]
        [Arguments(5, "0", ',', 85, "", "50")]
        [Arguments(5, "0", ',', 86, "", "0")]
        [Arguments(-1234567.891, "0", ',', 86, "", "-12346")]
        [Arguments(5, "0", ',', 171, "", "1")]
        [Arguments(5, "0", ',', 254, "", "5000000")]
        [Arguments(1234567.891, "#,##0", ',', 84, "", "12,345,678,910")]
        [Arguments(1234567.891, "0", ',', 84, "%", "1234567891000%")]
        [Arguments(1234567.891, "0", ',', 84, ".0", "12345678910.0")]
        [Arguments(1234567.891, "0.000", ',', 84, "", "12345678910.000")]
        [Arguments(5, "0.0", ',', 43, "", "0.0")]
        [Arguments(5, "0", ',', 43, "%", "0%")]
        [Arguments(1234567.891, "0", ',', 86, "E+0", "1E+6")]
        [Arguments(5, "0,,.0", ',', 84, "", "0.1")]
        public async Task ScaleOverflowsAtManyCommas(double value, string before, char repeated, int count, string after, string expected)
        {
            await Test(value, before + new string(repeated, count) + after, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments("0", 43, "", "5", 127, "")]
        [Arguments("0.0", 44, "", "5", 124, ".0")]
        [Arguments("0", 150, "", "5", 62, "")]
        public async Task ScaleOverflowShowsManyZeros(string before, int commas, string after, string first, int zeros, string last)
        {
            await Test(5, before + new string(',', commas) + after, first + new string('0', zeros) + last);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(125, "%", "500.")]
        [Arguments(126, "%", "0.")]
        [Arguments(127, "%", "0.")]
        [Arguments(123, "%%", "50000.")]
        [Arguments(124, "%%", "0.")]
        [Arguments(127, "", "5.")]
        public async Task ScaleOverflowsAtManyDecimals(int decimals, string percents, string whole)
        {
            var zeros = new string('0', decimals);
            await Test(5, "0." + zeros + percents, whole + zeros + percents);
        }
        // Recorded with Excel 16. The digits of a whole part without placeholders go right before the decimal point.
        [Test]
        [Arguments(0.5, ".%", "50.%")]
        [Arguments(5, ".", "5.")]
        [Arguments(0, ".", ".")]
        [Arguments(0.05, ".", ".")]
        [Arguments(-1234567.891, ".", "-1234568.")]
        [Arguments(0.05, ".0", ".1")]
        [Arguments(0, ".0", ".0")]
        [Arguments(0, ".#", ".")]
        [Arguments(0, ".?", ". ")]
        [Arguments(1234.5678, ".0#", "1234.57")]
        [Arguments(5, "\"a\".", "a5.")]
        [Arguments(0.5, "\"a\".0", "a.5")]
        [Arguments(0, "%.0", "%.0")]
        [Arguments(5, "1.", "15.")]
        [Arguments(0.5, "1.0", "1.5")]
        [Arguments(5, ".1", "5.1")]
        [Arguments(1234.5678, "1,.0", "11.2")]
        [Arguments(1234.5678, "..", "1235..")]
        public async Task LeadingDecimalPoint(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16. A format with digits 1 to 9 but no placeholder is a number too, so one that rounds to zero has no sign.
        [Test]
        [Arguments(1234.5678, "1", "1")]
        [Arguments(-0.3, "1", "1")]
        [Arguments(-0.3, "1%", "-1%")]
        [Arguments(-12, "1", "-1")]
        [Arguments(-12, "1,", "1")]
        [Arguments(-0.3, "\"a\"", "-a")]
        [Arguments(0.5, "1/2", "1/2")]
        public async Task DigitsWithoutPlaceholder(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(0, "##0.0E+0", "000.0E+0")]
        [Arguments(0, "???.0E+0", "000.0E+0")]
        [Arguments(0, "#E+0", "0E+0")]
        [Arguments(0, "##\"a\"0.0E+0", "00a0.0E+0")]
        [Arguments(0, "?,???E+00", "0,000E+00")]
        [Arguments(5, "?,???E+00", "    5E+00")]
        [Arguments(0.5, "?,???E+00", "5,000E-04")]
        [Arguments(1234.5678, "#,##0.0E+0", "1,234.6E+0")]
        [Arguments(0.5, "0,0E+0", "5,000E-4")]
        [Arguments(0, "0,0E+0", "0,000E+0")]
        [Arguments(1234567.891, "0000,000E+0", "1,234,568E+0")]
        [Arguments(5, "0\"a\",000E+0", "0a,005E+0")]
        [Arguments(1234.5678, "0\"a\",E+0", "1a,E+3")]
        [Arguments(5, ",0E+0", ",5E+0")]
        [Arguments(1234.5678, ".0E+0", ".1E+4")]
        [Arguments(0, ".0E+0", ".0E+0")]
        [Arguments(0.0099996, ".0E+0", ".1E-1")]
        [Arguments(0.0099996, ".00E+0", ".10E-1")]
        [Arguments(1234.5678, ".E+0", ".E+1")]
        [Arguments(0.5, ".E+0", ".E+1")]
        [Arguments(0, ".E+0", ".E+0")]
        [Arguments(9.96, ".E+0", ".E+2")]
        [Arguments(0.00098, ".E+00", ".E-02")]
        [Arguments(1234.5678, "1.0E+0", "1.1E+4")]
        [Arguments(1234.5678, "12E+0", "12E+1")]
        [Arguments(9.96, "0.0E+0\"a\"", "1.0E+1a")]
        public async Task ExponentialMantissa(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16. The sign of the exponent goes right before its first digit, and the exponent has no decimals.
        [Test]
        [Arguments(1234.5678, "0E+\"a\"0", "1Ea+3")]
        [Arguments(0.5, "0.0E+%0", "5.0E%-1")]
        [Arguments(0.5, "0E+%0", "5E%-1")]
        [Arguments(1234.5678, "0E+(0)", "1E(+3)")]
        [Arguments(1234.5678, "0E+-0", "1E-+3")]
        [Arguments(0.5, "0E-\"a\"0", "5Ea-1")]
        [Arguments(1234.5678, "0E-\"a\"0", "1Ea3")]
        [Arguments(1234.5678, "0E+\"a\"0\"b\"0", "1Ea+0b3")]
        [Arguments(0, "0E+??", "0E+ 0")]
        [Arguments(0, "0E+##", "0E+0")]
        [Arguments(5, "0.0E+?", "5.0E+0")]
        [Arguments(1234.5678, "0E+1", "1E+1")]
        [Arguments(0.5, "0E+12", "5E-12")]
        [Arguments(1234.5678, "0E+\"a\"1", "1Ea+1")]
        [Arguments(0, "0E+#1", "0E+01")]
        [Arguments(1234.5678, "0.0E+0.0", "1.2E+3.0")]
        [Arguments(0.5, "0E+0.00", "5E-1.00")]
        [Arguments(1234.5678, "0E+?.?", "1E+3. ")]
        [Arguments(1234.5678, "0E+.", "1E+3.")]
        [Arguments(1234.5678, "0E+1.", "1E+13.")]
        [Arguments(1234.5678, "0E+0\"a\",", "1E+3a,")]
        [Arguments(1234.5678, "0E+0\"a\",0", "1E+0a,3")]
        [Arguments(1234.5678, "0E+,0", "1E,+3")]
        [Arguments(1234.5678, "0E+0,\"a\"0", "1E+0a3")]
        [Arguments(1234.5678, "0,0E+0\"a\"000", "1,235E+0,a000")]
        [Arguments(1234.5678, "0.0E+00,0", "1.2E+003")]
        public async Task ExponentialPower(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The exponent has its digits before a decimal point, also without a placeholder. Recorded with Excel 16
        [Test]
        [Arguments(-1.3, "1xE+,,.中", "-1xE,+1.中")]
        [Arguments(408.4912697209919, "1xE+,,.中", "1xE,+1.中")]
        [Arguments(0, "1xE+,,.中", "1xE,+0.中")]
        [Arguments(408.4912697209919, "1xE-,,.中", "1xE,1.中")]
        [Arguments(408.4912697209919, "0E+.x", "4E+2.x")]
        [Arguments(0.00123, "0E+x.", "1Ex-3.")]
        [Arguments(-1.3, "0.0E+.x", "-1.3E+0.x")]
        [Arguments(408.4912697209919, "0xE+%.", "4xE%+2.")]
        public async Task ExponentWithOnlyADecimalPoint(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "0:/", "408:/")]
        [Arguments(-1.3, "0:/", "-1:/")]
        [Arguments(408.4912697209919, "0:", "408:")]
        [Arguments(408.4912697209919, "0::/", "408:/")]
        [Arguments(408.4912697209919, "0::x::", "408:x:")]
        [Arguments(408.4912697209919, "0:/:", "408:/:")]
        [Arguments(408.4912697209919, "0:x/x", "408:x/x")]
        [Arguments(408.4912697209919, "0:%/", "40849:%/")]
        [Arguments(1234.5678, "0,:/", "1:/")]
        [Arguments(408.4912697209919, "0:./", "408:./")]
        [Arguments(408.4912697209919, "0:..", "408:..")]
        [Arguments(408.4912697209919, "0:,,/", "408:,/")]
        [Arguments(408.4912697209919, "0:,.,", "408:,.,")]
        [Arguments(408.4912697209919, "0:.,", "408:.,")]
        [Arguments(1234.5678, "0.0:/", "1234.6:/")]
        [Arguments(1234.5678, ".0:/", "1234.6:/")]
        [Arguments(1234.5678, "#,##0.00 :/", "1,234.57 :/")]
        [Arguments(408.4912697209919, "0:\"0\"/", "408:0/")]
        [Arguments(408.4912697209919, "0:[Red]/", "408:/")]
        [Arguments(408.4912697209919, "0E+0:/", "4E+2:/")]
        [Arguments(-1.3, "0:/;0:-/", "1:-/")]
        [Arguments(408.4912697209919, "#/#::", "817/2:")]
        [Arguments(408.4912697209919, "#/#:.,/", "817/2:.,/")]
        [Arguments(0.3, "?/8:%/", "240/8:%/")]
        [Arguments(408.4912697209919, "General::", "408.4912697:")]
        [Arguments(408.4912697209919, ":::/", ":/")]
        [Arguments(408.4912697209919, "x::", "x:")]
        public async Task TextAfterColon(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel cannot show more than 255 characters, and the library shows the plain number then. The limits were recorded with Excel 16
        [Test]
        [Arguments(1E+254, "0", 255)]
        [Arguments(-1E+253, "0", 255)]
        [Arguments(1E+249, "0.0000", 255)]
        [Arguments(1E+251, "0%", 255)]
        [Arguments(1E+257, "0,", 255)]
        [Arguments(1E+191, "#,##0", 255)]
        [Arguments(1E+253, "0_x", 255)]
        [Arguments(1E+255, "0", 6)]
        [Arguments(-1E+254, "0", 7)]
        [Arguments(1E+249, "0.00000", 6)]
        [Arguments(1E+252, "0%", 6)]
        [Arguments(1E+258, "0,", 6)]
        [Arguments(1E+192, "#,##0", 6)]
        [Arguments(1E+254, "0_x", 6)]
        [Arguments(1E+300, "0;0;0", 6)]
        public async Task NumberOver255Characters(double value, string format, int length)
        {
            var text = Format(value, format, CultureInfo.InvariantCulture);
            await Assert.That(text.Length).IsEqualTo(length);
            if (length < 255)
                await Assert.That(text).IsEqualTo(value.ToString("R", CultureInfo.InvariantCulture));
        }

        // A color or a condition ends a run of colons. Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "h::mm", "11:47")]
        [Arguments(408.4912697209919, "h:[Red]:mm", "11::47")]
        [Arguments(408.4912697209919, "[h]::mm", "9803:47")]
        [Arguments(408.4912697209919, "0:[Red]:", "408::")]
        [Arguments(408.4912697209919, "0::[>1]:", "408::")]
        [Arguments(408.4912697209919, "#/#:[Red]:/", "817/2::/")]
        [Arguments(408.4912697209919, "0[Red]:::", "408:")]
        public async Task RepeatedColon(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A color or a condition also ends a run of commas. Expected values were recorded with Excel 16
        [Test]
        [Arguments(408, "0:,[Red],", "408:,,")]
        [Arguments(408, "0:,,[Red],,", "408:,,")]
        [Arguments(408, "0:,[Red],[DBNum1],", "408:,,,")]
        [Arguments(408, "0:,[>1],", "408:,,")]
        [Arguments(408, "0x,[Red],", "408x,,")]
        [Arguments(408, "x,[Red],0", "x,,408")]
        [Arguments(408, ",[Red],0", ",,408")]
        [Arguments(408, "General,[Red],", "408,,")]
        [Arguments(408, "0%,[Red],", "40800%,,")]
        [Arguments(408, "0E+0x,[Red],", "4E+2x,,")]
        [Arguments(408, "#/#x,[Red],", "408/1x,,")]
        [Arguments(408, "0:.,[Red],", "408:.,,")]
        [Arguments(408, "yyyy,[Red],", "1901,,")]
        [Arguments(408, "[h],[Red],", "9792,,")]
        [Arguments(408, "0AM/PM,[Red],", "408AM,,")]
        [Arguments(408, "0,[Red],", "0")]
        [Arguments(408, "0:[Red],,", "408:,")]
        [Arguments(408, "s.0,[Red],", "0.0,,")]
        [Arguments(1234567.891, "# #x,[Red],#/#", "123456 7x,,8/9")]
        public async Task RepeatedComma(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments("abc", "@,[Red],", "abc,,")]
        public async Task RepeatedCommaAfterText(string value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A fill character has no text, as in Excel's TEXT function. Expected values were recorded with TEXT in Excel 16
        [Test]
        [Arguments(408.25, "0*x", "408")]
        [Arguments(-5, "0*x", "-5")]
        [Arguments(-5, "*x0", "-5")]
        [Arguments(408.25, "0* ", "408")]
        [Arguments(408.25, "0** ", "408 ")]
        [Arguments(408.25, "0*xx", "408x")]
        [Arguments(408.25, "*x", "")]
        [Arguments(408.25, "0*;", "408")]
        [Arguments(408.25, "0*x.0", "408.3")]
        [Arguments(1234567, "#,*x##0", "1234567")]
        [Arguments(408.25, "0x,*y,", "408x,,")]
        [Arguments(408.25, "0:*x:", "408::")]
        [Arguments(408.25, "General*x", "408.25")]
        [Arguments(408.25, "yyyy* mm", "190102")]
        [Arguments(408.25, "[h]*x", "9798")]
        [Arguments(408.25, "0*xAM/PM", "408AM")]
        [Arguments(408.25, "0.0*xE+0", "4.1E+2")]
        [Arguments(408.25, "#*x?/?", "4081/4")]
        [Arguments(-5, "#*x?/?", "-5   ")]
        [Arguments(408.25, "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)", " 408.25 ")]
        [Arguments(-5, "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)", " (5.00)")]
        [Arguments(0, "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)", " -   ")]
        [Arguments(1234567, "_-\\$* #,##0.0_ ;_-\\$* \\-#,##0.0\\ ;_-\\$* \"-\"?_ ;_-@_ ", " $1,234,567.0 ")]
        public async Task FillCharacter(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with TEXT in Excel 16
        [Test]
        [Arguments("abc", "*x@*y", "abc")]
        [Arguments("abc", "0;-0;*x;*x@", "abc")]
        public async Task FillCharacterAroundText(string value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A color or a condition ends a run of commas. The commas before it divide by 1000 each if a digit follows them, and the commas after it group the digits. Recorded with Excel 16
        [Test]
        [Arguments(1234567.891, "0,[Red],#", "1,235")]
        [Arguments(408.4912697209919, "0,[Red],#", "0")]
        [Arguments(-1234.5678, "0,[Red],#", "-01")]
        [Arguments(123456789012.345, "0,,[Red],#", "123,457")]
        [Arguments(123456789012.345, "0,[Red],,#", "123,456,789")]
        [Arguments(123456789012.345, "0,[Red],[>5],#", "123,457")]
        [Arguments(1234567.891, "0,[Red],[>5]#", "1,235")]
        [Arguments(1234567.891, "0,[>5],#", "1,235")]
        [Arguments(1234567.891, "0,[DBNum1],#", "1,235")]
        [Arguments(408.4912697209919, "0.,[Red],0", "0.4")]
        [Arguments(1234567.891, "0.0,[Red],0", "1234.57")]
        [Arguments(1234567.891, "0,[Red],0.0", "1,234.6")]
        [Arguments(1234567.891, "0,[Red],0.0,", "01.2")]
        [Arguments(1234567.891, "0,[Red],0%", "123,457%")]
        [Arguments(1234567.891, "0,[Red],0:", "1,235:")]
        [Arguments(1234567.891, "0,[Red],0 AM/PM", "1,235 PM")]
        [Arguments(1234567.891, "0,[Red],1", "1,2351")]
        [Arguments(1234567.891, "0,[Red]#", "1,234,568")]
        [Arguments(1234567.891, "0,[$-409],#", "123456,8")]
        [Arguments(1234567.891, "0,[Red],\"x\"0", "123456x8")]
        [Arguments(1234567.891, "0,[Red],", "1")]
        [Arguments(1234567.891, "0,[Red],0E+0", "123E+4")]
        [Arguments(1234567.891, "0,[Red],# ?/?", "1,234,567 8/9")]
        public async Task CommaBeforeAColorScales(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
