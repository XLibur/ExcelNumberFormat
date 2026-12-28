using System;
using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// Much of the test data was adapted from the SheetJS/ssf project.
// Copyright (C) 2013-present  SheetJS. 
// Licensed under the Apache License, Version 2.0

namespace ExcelNumberFormat.Tests
{
    public class FractionTests
    {
        [Test]
        public async Task TestFractionAlignmentSuffix()
        {
            await Test(0,   "??/??", " 0/1 ");
            await Test(1.5, "??/??", " 3/2 ");
            await Test(3.4, "??/??", "17/5 ");
            await Test(4.3, "??/??", "43/10");

            await Test(0,   "00/00", "00/01");
            await Test(1.5, "00/00", "03/02");
            await Test(3.4, "00/00", "17/05");
            await Test(4.3, "00/00", "43/10");

            await Test(0.00, "# ??/\"a\"?\"a\"0\"a\"", "0        a");
            await Test(0.10, "# ??/\"a\"?\"a\"0\"a\"", "0        a");
            await Test(0.12, "# ??/\"a\"?\"a\"0\"a\"", "  1/a8a0a");

            await Test(1.00, "# ??/\"a\"?\"a\"0\"a\"", "1        a");
            await Test(1.10, "# ??/\"a\"?\"a\"0\"a\"", "1  1/a9a0a");
            await Test(1.12, "# ??/\"a\"?\"a\"0\"a\"", "1  1/a8a0a");
        }

        [Test]
        public async Task TestFraction()
        {
            await Test(1, "# ?/?", "1    ");
            await Test(-1.2, "# ?/?", "-1 1/5");
            await Test(12.3, "# ?/?", "12 1/3");
            await Test(-12.34, "# ?/?", "-12 1/3");
            await Test(123.45, "# ?/?", "123 4/9");
            await Test(-123.456, "# ?/?", "-123 1/2");
            await Test(1234.567, "# ?/?", "1234 4/7");
            await Test(-1234.5678, "# ?/?", "-1234 4/7");
            await Test(12345.6789, "# ?/?", "12345 2/3");
            await Test(-12345.67891, "# ?/?", "-12345 2/3");

            await Test(1, "# ??/??", "1      ");
            await Test(-1.2, "# ??/??", "-1  1/5 ");
            await Test(12.3, "# ??/??", "12  3/10");
            await Test(-12.34, "# ??/??", "-12 17/50");
            await Test(123.45, "# ??/??", "123  9/20");
            await Test(-123.456, "# ??/??", "-123 26/57");
            await Test(1234.567, "# ??/??", "1234 55/97");
            await Test(-1234.5678, "# ??/??", "-1234 46/81");
            await Test(12345.6789, "# ??/??", "12345 55/81");
            await Test(-12345.67891, "# ??/??", "-12345 55/81");

            await Test(1, "# ???/???", "1        ");
            await Test(-1.2, "# ???/???", "-1   1/5  ");
            await Test(12.3, "# ???/???", "12   3/10 ");
            await Test(-12.34, "# ???/???", "-12  17/50 ");
            await Test(123.45, "# ???/???", "123   9/20 ");
            await Test(-123.456, "# ???/???", "-123  57/125");
            await Test(1234.567, "# ???/???", "1234  55/97 ");
            await Test(-1234.5678, "# ???/???", "-1234  67/118");
            await Test(12345.6789, "# ???/???", "12345  74/109");
            await Test(-12345.67891, "# ???/???", "-12345 573/844");


            await Test(1, "# ?/2", "1    ");
            await Test(-1.2, "# ?/2", "-1    ");
            await Test(12.3, "# ?/2", "12 1/2");
            await Test(-12.34, "# ?/2", "-12 1/2");
            await Test(123.45, "# ?/2", "123 1/2");
            await Test(-123.456, "# ?/2", "-123 1/2");
            await Test(1234.567, "# ?/2", "1234 1/2");
            await Test(-1234.5678, "# ?/2", "-1234 1/2");
            await Test(12345.6789, "# ?/2", "12345 1/2");
            await Test(-12345.67891, "# ?/2", "-12345 1/2");

            await Test(1, "# ?/4", "1    ");
            await Test(-1.2, "# ?/4", "-1 1/4");
            await Test(12.3, "# ?/4", "12 1/4");
            await Test(-12.34, "# ?/4", "-12 1/4");
            await Test(123.45, "# ?/4", "123 2/4");
            await Test(-123.456, "# ?/4", "-123 2/4");
            await Test(1234.567, "# ?/4", "1234 2/4");
            await Test(-1234.5678, "# ?/4", "-1234 2/4");
            await Test(12345.6789, "# ?/4", "12345 3/4");
            await Test(-12345.67891, "# ?/4", "-12345 3/4");

            await Test(1, "# ?/8", "1    ");
            await Test(-1.2, "# ?/8", "-1 2/8");
            await Test(12.3, "# ?/8", "12 2/8");
            await Test(-12.34, "# ?/8", "-12 3/8");
            await Test(123.45, "# ?/8", "123 4/8");
            await Test(-123.456, "# ?/8", "-123 4/8");
            await Test(1234.567, "# ?/8", "1234 5/8");
            await Test(-1234.5678, "# ?/8", "-1234 5/8");
            await Test(12345.6789, "# ?/8", "12345 5/8");
            await Test(-12345.67891, "# ?/8", "-12345 5/8");

            await Test(1, "# ??/16", "1      ");
            await Test(-1.2, "# ??/16", "-1  3/16");
            await Test(12.3, "# ??/16", "12  5/16");
            await Test(-12.34, "# ??/16", "-12  5/16");
            await Test(123.45, "# ??/16", "123  7/16");
            await Test(-123.456, "# ??/16", "-123  7/16");
            await Test(1234.567, "# ??/16", "1234  9/16");
            await Test(-1234.5678, "# ??/16", "-1234  9/16");
            await Test(12345.6789, "# ??/16", "12345 11/16");
            await Test(-12345.67891, "# ??/16", "-12345 11/16");

            await Test(1, "# ?/10", "1     ");
            await Test(-1.2, "# ?/10", "-1 2/10");
            await Test(12.3, "# ?/10", "12 3/10");
            await Test(-12.34, "# ?/10", "-12 3/10");
            await Test(123.45, "# ?/10", "123 5/10");
            await Test(-123.456, "# ?/10", "-123 5/10");
            await Test(1234.567, "# ?/10", "1234 6/10");
            await Test(-1234.5678, "# ?/10", "-1234 6/10");
            await Test(12345.6789, "# ?/10", "12345 7/10");
            await Test(-12345.67891, "# ?/10", "-12345 7/10");

            await Test(1, "# ??/100", "1       ");
            await Test(-1.2, "# ??/100", "-1 20/100");
            await Test(12.3, "# ??/100", "12 30/100");
            await Test(-12.34, "# ??/100", "-12 34/100");
            await Test(123.45, "# ??/100", "123 45/100");
            await Test(-123.456, "# ??/100", "-123 46/100");
            await Test(1234.567, "# ??/100", "1234 57/100");
            await Test(-1234.5678, "# ??/100", "-1234 57/100");
            await Test(12345.6789, "# ??/100", "12345 68/100");
            await Test(-12345.67891, "# ??/100", "-12345 68/100");

            await Test(1, "??/??", " 1/1 ");
            await Test(-1.2, "??/??", "- 6/5 ");
            await Test(12.3, "??/??", "123/10");
            await Test(-12.34, "??/??", "-617/50");
            await Test(123.45, "??/??", "2469/20");
            await Test(-123.456, "??/??", "-7037/57");
            await Test(1234.567, "??/??", "119753/97");
            await Test(-1234.5678, "??/??", "-100000/81");
            await Test(12345.6789, "??/??", "1000000/81");
            await Test(-12345.67891, "??/??", "-1000000/81");

            await Test(0.3, "# ?/?", " 2/7");
            await Test(1.3, "# ?/?", "1 1/3");
            await Test(2.3, "# ?/?", "2 2/7");

            // Not sure what/why ssf does here:
            // Test(0.123251512342345, "# ??/?????????", "  480894/3901729");
            // Test(0.123251512342345, "# ?? / ?????????", "  480894 / 3901729");
            // This implementation instead renders like this:
            await Test(0.123251512342345, "# ??/?????????", " 480894/3901729  ");
            await Test(0.123251512342345, "# ?? / ?????????", " 480894 / 3901729  ");

            await Test(0, "0", "0");

        }

        [Test]
        public async Task TestFractionConstantDenominator()
        {
            // Expected values were checked against Excel 16
            await Test(-0.25, "?/4", "-1/4");
            await Test(1.75, "?/4", "7/4");
            await Test(1.75, "# ?/4", "1 3/4");
            await Test(-1.75, "# ?/4", "-1 3/4");
        }

        [Test]
        [Arguments(0.5, "?/99999", "1/9    ")]
        [Arguments(0.3, "?/99999", "3/99   ")]
        [Arguments(2.123456, "?/99999", "33179/99999")]
        [Arguments(0.3, "?/99999 \"y\"", "3/99    y")]
        [Arguments(-2.125, "# ?/65534", "-2 1/6    ")]
        [Arguments(0.3, "?/65535", "2/6    ")]
        [Arguments(3.14159265358979, "?/65533", "355/655  ")]
        [Arguments(3.14159265358979, "?/50000", "5419351/50000")]
        [Arguments(0.3, "?/65536", "3/65   ")]
        [Arguments(0.3, "?/65537", "0/6    ")]
        [Arguments(0.3, "?/70000", "1339/7000 ")]
        [Arguments(0.3, "00/98304", "9830/98304")]
        [Arguments(0.3, "?/32768", "9830/32768")]
        [Arguments(0.3, "0/99999", "3/99")]
        [Arguments(-1.25, "# #/99999", "-1 1/9")]
        [Arguments(3.14159265358979, "#/99999", "5419351/9999933")]
        [Arguments(0.3, "#/70000", "1339/7000")]
        public async Task TestFractionConstantDenominatorWrapsAt16Bits(double value, string format, string expected)
        {
            // Expected values were checked against Excel 16
            await Test(value, format, expected);
        }

        [Test]
        [Arguments("?/100000")]
        [Arguments("# ?/12345678")]
        public async Task TestFractionConstantDenominatorOverFiveDigitsIsInvalid(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Checked against Excel 16, which rejects a thousands comma in the numerator or denominator.
        [Test]
        [Arguments("#,##0/##")]
        [Arguments("#,###/#")]
        [Arguments("0,000/1")]
        [Arguments("?,?/?")]
        [Arguments("#,##0/8")]
        [Arguments("#,,#/#")]
        [Arguments("#,#,/#")]
        [Arguments("# #,#/#")]
        [Arguments("#,##0\"x\"/#")]
        [Arguments("#,#%/#")]
        [Arguments("#,8/#")]
        [Arguments("# #/#,#")]
        [Arguments("# ?/1,000")]
        [Arguments("# #/\"x\"#,#")]
        [Arguments("0;#,#/#")]
        [Arguments("#[Red],#/#")]
        public async Task FractionThousandsCommaInNumeratorOrDenominatorIsInvalid(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Checked against Excel 16, which accepts a comma that does not group the digits of the numerator or denominator.
        [Test]
        [Arguments("#,##0 ?/?")]
        [Arguments("#,##0, ?/?")]
        [Arguments("#,/#")]
        [Arguments(",#/#")]
        [Arguments("# #,/#")]
        [Arguments("# #/,#")]
        [Arguments("#/#,")]
        [Arguments("#,\"x\"#/#")]
        [Arguments("#\"x\",#/#")]
        [Arguments("#%,#/#")]
        [Arguments("#\\,#/#")]
        [Arguments("8,8 #/#")]
        [Arguments("# ?/8 #,#")]
        [Arguments("# #/# 8,#")]
        public async Task FractionCommaOutsideNumeratorAndDenominatorDigitsIsValid(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsTrue();
        }

        [Test]
        [Arguments("?/12?")]
        [Arguments("?/5#")]
        [Arguments("?/32768?")]
        [Arguments("?/50000?")]
        [Arguments("# ?/12?")]
        [Arguments("0 0/5#")]
        [Arguments("?/12?0")]
        [Arguments("?/ 12?")]
        [Arguments("?/12?;0")]
        public async Task TestFractionConstantDenominatorBeforePlaceholderIsInvalid(string format)
        {
            // Excel 16 rejects these
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        [Test]
        [Arguments(0.3, "?/1 0", "3/1 00")]
        [Arguments(0.3, "?/50000 ?", "3/50    0")]
        [Arguments(0.3, "?/12 3", "1/1  3")]
        [Arguments(1234.5678, "?/12 0", "6172839/12 000")]
        [Arguments(0.5, "?/12 ?", "1/1  0")]
        [Arguments(0.3, "?/12 ?", "3/12  ")]
        [Arguments(0.104, "?/12 ?", "13/12 5")]
        [Arguments(3.14159265358979, "?/12 ?", "5419351/12 2")]
        [Arguments(3.14159265358979, "?/12 0", "5419351/12 250330")]
        [Arguments(3.14159265358979, "?/12 ? 0", "5419351/12 2 503300")]
        [Arguments(3.14159265358979, "#/12 0", "5419351/1225033 0")]
        [Arguments(3.14159265358979, "#/12 ?", "5419351/1225033  ")]
        [Arguments(0.5, "?/123 # ?", "1/1    0")]
        [Arguments(0.104, "?/123 ? ? 0", "13/123   0 00")]
        [Arguments(0.104, "?/123-?-?-?-?", "13/123- -0- -0")]
        [Arguments(0.104, "?/123-??-??", "13/123-  -00")]
        [Arguments(0.0000809913339272698, "?/123-0-?-?-0", "1/123-470-0- -00")]
        [Arguments(0.3, "?/12%0", "30/1 %0")]
        [Arguments(0.104, "?/123 ?.?", "13/123  .0")]
        [Arguments(3.14159265358979, "?/123 0.0", "5419351/123 50330.0")]
        [Arguments(0.0000809913339272698, "?/123 .##", "1/123 47.")]
        [Arguments(0.104, "?/123 .#?#", "13/123 .0")]
        [Arguments(3.14159265358979, "?/123 ,0", "5419351/123 ,50330")]
        [Arguments(0.5, "# ?/16\"in\".", " 1/1 in.")]
        [Arguments(0.104, "?/8 .", "13/8 25.")]
        [Arguments(0.5, "?/8\"in\",", "4/8in,")]
        [Arguments(0.5, "?/8\"in\",,", "4/8in,")]
        [Arguments(0.3, "?/12 34", "10/12 34")]
        [Arguments(0.3, "?/12 03", "1/1  03")]
        [Arguments(0.3, "?/12 3 0", "3/12 3 0")]
        [Arguments(0.5, "?/12 3.4", "4/1  3.4")]
        [Arguments(0.5, "?/1 12.5", "9/1 127.5")]
        [Arguments(0.5, "?/1 1.04", "1/1 1.04")]
        [Arguments(3.14159265358979, "?/12 40000", "5419351/12 4250330000")]
        [Arguments(0.3, "?/12 65536", "3/12 65536")]
        [Arguments(0.5, "?/12 65535", "1/1  65535")]
        [Arguments(0.5, "?/123 12345678901", "1/1   12345678901")]
        [Arguments(0.3, "?/12\"3\"", "4/123")]
        [Arguments(0.0, "# ?/12 0", "0       ")]
        [Arguments(0.5, "# ?/12 0", " 1/1  0")]
        [Arguments(0.0, "# ?/12 3", "0      3")]
        [Arguments(0.0, "# #/12 0 0", "0")]
        [Arguments(0.0, "# #/12 ?", "0  ")]
        [Arguments(0.0, "# #/12 \"ab\"?-3", "0    -3")]
        [Arguments(0.0, "# #/12 3 0 ? 4", "0   4")]
        [Arguments(3.14159265358979, "?# #/99999", " 3 244252/9999933")]
        public async Task TestFractionConstantDenominatorSuffix(double value, string format, string expected)
        {
            // Expected values were recorded with Excel 16
            await Test(value, format, expected);
        }

        [Test]
        [Arguments(0.5, "?/05", "3/0 ")]
        [Arguments(0.3, "?/01", "0/0 ")]
        [Arguments(0.3, "?/012", "4/01 ")]
        [Arguments(-0.25, "?/012", "-3/01 ")]
        [Arguments(0.3, "?/0100", "30/010 ")]
        [Arguments(0.3, "?/00012", "4/00   ")]
        [Arguments(4, "?/01234", "4936/0123 ")]
        [Arguments(0.3, "#/00012", "4/00")]
        [Arguments(0.3, "0 0/0012", "0 4/00")]
        [Arguments(3.14159265358979, "# ?/0100", "3 14/010 ")]
        [Arguments(-0.25, "# ?/05", "- 1/0 ")]
        [Arguments(4, "# ?/012", "4      ")]
        [Arguments(4, "# #/012", "4")]
        [Arguments(0.3, "? #/012", "  4/01 ")]
        [Arguments(0.3, "?/ 012", "4/ 01 ")]
        [Arguments(0.3, "?/012 \"x\"", "4/01  x")]
        [Arguments(0.5, "?/05%", "250/0 %")]
        [Arguments(-0.25, "0;?/012", "3/01 ")]
        [Arguments(0.3, "?/00", "3/10")]
        [Arguments(0.5, "?/000000", "1/000002")]
        [Arguments(0.5, "?/0 12", "1/2 12")]
        [Arguments(0.5, "?/00 5", "1/02 5")]
        [Arguments(0.5, "?/0\\012", "1/2012")]
        public async Task TestFractionConstantDenominatorLeadingZero(double value, string format, string expected)
        {
            // Expected values were recorded with Excel 16
            await Test(value, format, expected);
        }

        [Test]
        [Arguments("?/000001")]
        [Arguments("?/000100")]
        [Arguments("?/099999")]
        [Arguments("# ?/012345")]
        public async Task TestFractionConstantDenominatorLeadingZeroOverFiveDigitsIsInvalid(string format)
        {
            // Excel 16 rejects these
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        [Test]
        public async Task TestFractionRoundingCarry()
        {
            await Test(2.99, "# ?/4", "3    ");
            await Test(2.9999999, "# ?/?", "3    ");
            await Test(0.9999999, "?/?", "1/1");
        }

        [Test]
        public async Task TestFractionSignInSections()
        {
            await Test(-0.5, "?/?", "-1/2");
            await Test(-0.5, "?/?;?/?", "1/2");
            await Test(-2.5, "# ?/?", "-2 1/2");
            await Test(-2.5, "# ?/?;# ?/?", "2 1/2");
        }

        [Test]
        public async Task TestFractionLargeValues()
        {
            // The whole part must not wrap around or overflow like a 32-bit int
            await Test(3e9, "# ?/?", "3000000000    ");
        }

        [Test]
        public async Task TestFractionAroundInt32MaxValue()
        {
            // https://github.com/andersnm/ExcelNumberFormat/pull/32
            // The expected values were produced by Excel 16 with the same format strings.
            await Test((double)int.MaxValue, "# ?/?", "2147483647    ");
            await Test((double)int.MaxValue + 1, "# ?/?", "2147483648    ");
            await Test(2147483647.5, "# ?/?", "2147483647 1/2");
            await Test(4294967296.75, "# ?/?", "4294967296 3/4");
            await Test(123456789012.3333333, "# ?/?", "123456789012 1/3");
            await Test(-2147483648.0, "# ?/?", "-2147483648    ");
            await Test(-2147483649.5, "# ?/?", "-2147483649 1/2");
            await Test(1e15, "# ?/?", "1000000000000000    ");
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(-0.01, "# 0/8", "-0/8")]
        [Arguments(-0.5, "# 0/8", "-4/8")]
        [Arguments(0.07, "# 0/8", "1/8")]
        [Arguments(-0.49, "# 0/0", "-1/2")]
        [Arguments(0.0, "# 0/0", "0/1")]
        [Arguments(-0.124, "# #/#", "-1/8")]
        [Arguments(0.5, "# #/8", "4/8")]
        [Arguments(0.5, "# 00/16", "08/16")]
        [Arguments(0.5, "# #?/?", "1/2")]
        [Arguments(0.5, "# ?#/?", "  1/2")]
        [Arguments(0.5, "# ?/8", " 4/8")]
        [Arguments(0.5, "# \"and\" #/#", "1/2")]
        [Arguments(0.5, "# \"and\" ?/?", "     1/2")]
        [Arguments(0.5, "? \"and\" #/#", "      1/2")]
        [Arguments(-0.5, "\"a\"# #/8", "-a4/8")]
        [Arguments(0.5, "#_)#/#", "1/2")]
        [Arguments(0.5, "0 #/#", "0 1/2")]
        [Arguments(1.75, "# \"and\" #/8", "1 and 6/8")]
        public async Task FractionWithEmptyIntegerPart(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(-0.01, "# #/#", "-0")]
        [Arguments(0.0, "# #/#", "0")]
        [Arguments(-0.99, "# #/#", "-1")]
        [Arguments(-12345.001, "# #/#", "-12345")]
        [Arguments(2.0, "# #/8", "2")]
        [Arguments(0.0, "# ##/16", "0")]
        [Arguments(0.0, "0 #/#", "0")]
        [Arguments(2.0, "# #/# \"x\"", "2 x")]
        [Arguments(0.0, "# \"and\" #/#", "0")]
        [Arguments(-0.01, "# ?/?", "-0    ")]
        [Arguments(0.0, "# #/?", "0    ")]
        [Arguments(0.0, "# ?/#", "0    ")]
        [Arguments(0.0, "? #/#", "0    ")]
        [Arguments(0.0, "# \"and\" ?/?", "0        ")]
        [Arguments(2.0, "# \"x\" ?/8", "2      ")]
        [Arguments(0.0, "? \"and\" #/#", "0        ")]
        [Arguments(0.0, "\"a\"# #/8", "a0")]
        [Arguments(-0.001, "?# #/#", "- 0")]
        [Arguments(12345.0, "??# #/8", "12345")]
        [Arguments(3.0, "#?# #/#", " 3")]
        [Arguments(0.0, "?0 #/#", " 0")]
        [Arguments(0.0, "?#\" x \"#/#", " 0")]
        [Arguments(12345.0, "#,?# #/#", "12,345")]
        [Arguments(-0.001, "#? #/#", "-0    ")]
        [Arguments(3.0, "#0? #/#", "03    ")]
        [Arguments(0.0, "#?\" x \"#/#", "0      ")]
        [Arguments(-0.001, "?# #/?", "- 0    ")]
        [Arguments(0.0, "?# ?/8", " 0    ")]
        [Arguments(0.0, "?# #/#?", " 0 ")]
        [Arguments(3.0, "?# #/#?", " 3 ")]
        [Arguments(-0.001, "# #/#?", "-0 ")]
        [Arguments(0.0, "?0 #/#?", " 0 ")]
        [Arguments(0.0, "# #/#??", "0  ")]
        [Arguments(0.0, "# #/#?#", "0 ")]
        [Arguments(0.0, "# #/#?0", "0  ")]
        [Arguments(0.0, "# #/0??", "0  ")]
        [Arguments(3.0, "# \"and\" #/#?", "3 ")]
        [Arguments(3.0, "# #/#?\"c\"", "3 c")]
        [Arguments(0.0, "# #/?#", "0    ")]
        [Arguments(0.0, "# #?/#?", "0    ")]
        [Arguments(7.0, "# #/#\"cd\"?", "7   ")]
        [Arguments(7.0, "# #/#\"c\"0\"d\"?", "7  ")]
        [Arguments(7.0, "# #/16\"c\"?", "7  ")]
        public async Task HiddenFraction(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16. A trailing comma does not scale a fraction.
        [Test]
        [Arguments(-12345.001, "#,##0 ?/?", "-12,345    ")]
        [Arguments(-123456789.01, "#,##0 ?/?", "-123,456,789    ")]
        [Arguments(1E+15, "#,##0 ?/?", "1,000,000,000,000,000    ")]
        [Arguments(1234.5, "#,### ?/?", "1,234 1/2")]
        [Arguments(999.5, "0,000 ?/?", "0,999 1/2")]
        [Arguments(1234.5, "#,#,0 ?/?", "1,234 1/2")]
        [Arguments(1234567.25, "#,##0, ?/?", "1,234,567 1/4")]
        [Arguments(1234567.25, "#,##0,, ?/?", "1,234,567 1/4")]
        [Arguments(1234.5, "0, ?/?", "1234 1/2")]
        [Arguments(1234.5, "#, ?/?", "1234 1/2")]
        [Arguments(-12345.001, "#,##0 #/#", "-12,345")]
        [Arguments(12345678.75, "#,##0 ?/8", "12,345,678 6/8")]
        [Arguments(-123456789.01, "#,##0 ??/??", "-123,456,789  1/99")]
        [Arguments(1234567.25, "#,##0 \"a\" ?/?", "1,234,567 a 1/4")]
        [Arguments(0.5, "#,### ?/?", " 1/2")]
        public async Task FractionIntegerThousands(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(-123456789.01, "??/??", "-123456789/1 ")]
        [Arguments(-123456789.01, "???/???", "-123456789/1  ")]
        [Arguments(123456789.01, "00/00", "123456789/01")]
        [Arguments(123456789.01, "????/????", "123456789/1   ")]
        [Arguments(20000000.0101, "??/??", "1980000001/99")]
        [Arguments(21691754.0101, "??/??", "2147483647/99")]
        [Arguments(22000000.0101, "??/??", "22000000/1 ")]
        [Arguments(715827883.33, "?/?", "715827883/1")]
        [Arguments(200000000.3125, "??/??", "600000001/3 ")]
        [Arguments(100000000.3125, "??/??", "1600000005/16")]
        [Arguments(1500000000.5, "?/?", "1500000001/1")]
        [Arguments(1073741824.5, "#/#", "1073741825/1")]
        [Arguments(1073741823.4, "?/?", "3221225470/3")]
        [Arguments(1073741823.6, "??/??", "3221225471/3 ")]
        [Arguments(1200000032.7114048, "?/?", "1200000033/1")]
        [Arguments(1431655765.6666667, "?/?", "1431655766/1")]
        [Arguments(700000000.412594, "?/?", "1400000001/2")]
        [Arguments(900000000.75, "??/??", "900000001/1 ")]
        [Arguments(700000000.75, "?/?", "2800000003/4")]
        [Arguments(500000000.4, "?/?", "2500000002/5")]
        [Arguments(500000000.2, "?/?", "500000000/1")]
        [Arguments(1073741824.55, "?/?", "2147483649/2")]
        [Arguments(536870911.25, "?/?", "2147483645/4")]
        [Arguments(536870912.25, "?/?", "536870912/1")]
        [Arguments(-1073741824.5, "???/???", "-1073741825/1  ")]
        [Arguments(-522586549.7314815, "???/???", "-2090346199/4  ")]
        [Arguments(26546283.13131741, "??/??", "2628082030/99")]
        [Arguments(9315409.861769125, "????/????", "1145795413/123 ")]
        [Arguments(981434.9031467454, "????/????", "2401571208/2447")]
        public async Task FractionLargeNumerator(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16. Each % multiplies the value by 100, an escaped or quoted % does not.
        [Test]
        [Arguments(0.5, "#%?/?", "50    ")]
        [Arguments(0.123, "#%?/?", "12%1/3")]
        [Arguments(0.004, "0%?/?", "0%2/5")]
        [Arguments(0.123, "%# ?/?", "%12 1/3")]
        [Arguments(0.5, "# ?/?%", "50    %")]
        [Arguments(-0.0123, "# ?/?%", "-1 2/9%")]
        [Arguments(0.123, "?/?%", "37/3%")]
        [Arguments(-0.5, "%?/?", "-%50/1")]
        [Arguments(0.123, "# ?%/?", "12 1%/3")]
        [Arguments(0.123, "# ?/%?", "12 1/%3")]
        [Arguments(0.123, "# ?/8%", "12 2/8%")]
        [Arguments(0.5, "?/8%", "400/8%")]
        [Arguments(0.123, "# ?/?%%", "1230    %%")]
        [Arguments(0.123, "%# ?/?%", "%1230    %")]
        [Arguments(0.004, "%%?/?", "%%40/1")]
        [Arguments(0.5, "\\%# ?/?", "% 1/2")]
        [Arguments(0.5, "\"%\"# ?/?", "% 1/2")]
        [Arguments(0.5, "# ?/?\\%", " 1/2%")]
        public async Task FractionPercent(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16. A half rounds up. 1.15 is 11.5 tenths as a double, but its fraction part is just under 1.5 tenths.
        [Test]
        [Arguments(0.5, "?/1", "1/1")]
        [Arguments(2.5, "?/1", "3/1")]
        [Arguments(-2.5, "# ?/1", "-3    ")]
        [Arguments(0.25, "?/2", "1/2")]
        [Arguments(7.75, "# ?/2", "8    ")]
        [Arguments(0.125, "?/4", "1/4")]
        [Arguments(-0.625, "# ?/4", "- 3/4")]
        [Arguments(1.15, "?/10", "12/10")]
        [Arguments(1.15, "# ?/10", "1 1/10")]
        [Arguments(-0.9995, "?/1000", "-1000/1000")]
        [Arguments(0.9995, "# ?/1000", "1       ")]
        [Arguments(1.0005, "# ?/1000", "1       ")]
        [Arguments(12345.05, "# ?/10", "12345     ")]
        public async Task FractionConstantDenominatorHalf(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16 (32-bit). Excel rounds up a value that is one or two doubles under a half,
        // and one double fewer when the value's mantissa is under 1.5. With an integer part it measures from the fraction part.
        [Test]
        [Arguments(2.675, "?/100", "268/100")]
        [Arguments(0.37499999999999994, "?/4", "2/4")]
        [Arguments(1.4999999999999996, "?/1", "2/1")]
        [Arguments(1.4999999999999993, "?/1", "1/1")]
        [Arguments(2.4999999999999996, "?/1", "3/1")]
        [Arguments(2.499999999999999, "?/1", "2/1")]
        [Arguments(0.49999999999999983, "?/1", "0/1")]
        [Arguments(1.0049999999999997, "?/100", "100/100")]
        [Arguments(2.5004999999999993, "?/1000", "2500/1000")]
        [Arguments(-0.29999999999999993, "?/5", "-2/5")]
        [Arguments(768.0999999999998, "?/5", "3840/5")]
        [Arguments(0.0037499999999999994, "?/4%", "2/4%")]
        [Arguments(2.675, "# ?/100", "2 68/100")]
        [Arguments(0.6249999999999999, "# ?/4", " 3/4")]
        [Arguments(1.6249999999999998, "# ?/4", "1 2/4")]
        [Arguments(-1.8749999999999998, "# ?/4", "-2    ")]
        [Arguments(7.55, "# ?/10", "7 5/10")]
        public async Task FractionConstantDenominatorNearHalf(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(999.5, "?,??? ?/?", "  999 1/2")]
        [Arguments(5, "?,??? ?/?", "    5    ")]
        [Arguments(0.5, "?,??? #/#", "      1/2")]
        [Arguments(5, "?,\"a\"??? ?/?", " a  5    ")]
        [Arguments(0.5, "?0,### #/#", " 0,1/2")]
        [Arguments(0.5, "?,### #/#", "  1/2")]
        [Arguments(0.5, "?,?## #/#", "   1/2")]
        [Arguments(0.5, "?#,## #/#", "  1/2")]
        [Arguments(0.5, "?#,## #/8", "  4/8")]
        [Arguments(0.5, "?#,## #/?", "  1/2")]
        [Arguments(0.5, "?#,## #/??", "  1/2 ")]
        [Arguments(0.5, "?#,## ##/##", "  1/2")]
        [Arguments(0.5, "?,??# #/#", "    1/2")]
        [Arguments(0.5, "?,??# #/8", "    4/8")]
        [Arguments(0.5, "?,??# #/?", "    1/2")]
        [Arguments(0.5, "?,??# #/??", "    1/2 ")]
        [Arguments(0.5, "?,??# ##/##", "    1/2")]
        public async Task UnusedThousandSeparatorInIntegerPart(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16. A denominator of 1 leaves no fraction, and Excel rounds the integer as the format "0" does.
        [Test]
        [Arguments(1.4999999999999964, "# ?/1", "2    ")]
        [Arguments(1.4999999999999947, "# ?/1", "1    ")]
        [Arguments(0.49999999999999983, "# ?/1", "1    ")]
        [Arguments(1.4999999999999964, "# 0/1", "2 0/1")]
        [Arguments(-12345678901234.5, "# ?/1", "-12345678901235    ")]
        public async Task FractionDenominatorOneWithIntegerPart(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(0.5, "?# #/#", " 1/2")]
        [Arguments(-0.5, "?# #/#", "- 1/2")]
        [Arguments(0.5, "?0# #/#", " 01/2")]
        [Arguments(0.5, "0# #/#", "01/2")]
        [Arguments(-0.5, "#?# #/#", "- 1/2")]
        [Arguments(0.5, "#,?# #/#", " 1/2")]
        [Arguments(0.5, "?0#\" and \"#/#", " 01/2")]
        [Arguments(0.5, "?0#\\x#/8", " 04/8")]
        [Arguments(0.5, "#? #/#", "  1/2")]
        [Arguments(0.5, "0?\" and \"#/#", "0      1/2")]
        [Arguments(-0.5, "0?\\x#/8", "-0  4/8")]
        [Arguments(0.5, "?0 #/#", " 0 1/2")]
        [Arguments(0.5, "?0#\\x?#/#", " 0  1/2")]
        [Arguments(0.5, "?# 0/#", " 1/2")]
        public async Task ZeroIntegerPartLiterals(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Without an integer part, a value of 2147483647 or more shows ##### in Excel and TEXT gives #VALUE!, and the library shows the plain number.
        // The other expected values were recorded with Excel 16.
        [Test]
        [Arguments(2147483647, "?/?", "2147483647")]
        [Arguments(2147483646.9999998, "?/?", "2147483647/1")]
        [Arguments(2147483646.5, "?/?", "2147483647/1")]
        [Arguments(-2147483647, "?/?", "-2147483647")]
        [Arguments(-2147483646, "?/?", "-2147483646/1")]
        [Arguments(3000000000.5, "??/??", "3000000000.5")]
        [Arguments(3000000000.5, "#?/?", "3000000000.5")]
        [Arguments(3000000000.5, "\"x\"?/? \"y\"", "3000000000.5")]
        [Arguments(3000000000.5, "?/65535", "3000000000.5")]
        [Arguments(3000000000.5, "?/8", "3000000000.5")]
        [Arguments(3000000000.5, "?/1 0", "3000000000.5")]
        [Arguments(-3000000000.5, "0;?/?", "-3000000000.5")]
        [Arguments(3000000000.5, "[>5]?/?;0", "3000000000.5")]
        [Arguments(21474836.47, "?/?%", "21474836.47")]
        [Arguments(21474836.469999995, "?/?%", "2147483647/1%")]
        [Arguments(21474836.47, "?/?\\%", "42949673/2%")]
        [Arguments(2147483647, "# ?/?", "2147483647    ")]
        [Arguments(3000000000.5, "# ?/?", "3000000000 1/2")]
        [Arguments(3000000000.5, "# ?/8", "3000000000 4/8")]
        public async Task FractionWithoutIntegerPartOverInt32(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel keeps the numerator over a constant denominator in 16 bits. Over 32767, the cell shows ##### and TEXT gives #VALUE!,
        // and the library shows the plain number. The other expected values were recorded with Excel 16.
        [Test]
        [Arguments(1.7, "?/32767", "1.7")]
        [Arguments(4, "?/9999", "4")]
        [Arguments(12345.678, "?/70000 \"x\"", "12345.678")]
        [Arguments(32767, "?/1", "32767/1")]
        [Arguments(32767.49, "?/1", "32767/1")]
        [Arguments(32767.5, "?/1", "32767.5")]
        [Arguments(32768, "?/1", "32768")]
        [Arguments(1e12, "?/1", "1000000000000")]
        [Arguments(-32767, "?/1", "-32767/1")]
        [Arguments(-32768, "?/1", "-32768")]
        [Arguments(-32768, "0;?/1", "-32768")]
        [Arguments(327.67, "?/1%", "32767/1%")]
        [Arguments(327.68, "?/1%", "327.68")]
        [Arguments(32767, "?/65537", "32767/6    ")]
        [Arguments(32768, "?/65537", "32768")]
        [Arguments(0.99997, "# ?/32768", " 32767/32768")]
        [Arguments(1.99999, "# ?/32768", "1.99999")]
        [Arguments(1.99999, "# ?/98304", "1.99999")]
        [Arguments(1.99999, "# ?/32767", "2        ")]
        [Arguments(32768, "# ?/32768", "32768        ")]
        [Arguments(40000.25, "# ?/8", "40000 2/8")]
        [Arguments(32768, "?/1 0", "32768/1 0")]
        [Arguments(40000.25, "?/65535", "160001/6    ")]
        [Arguments(40000.25, "?/?", "160001/4")]
        public async Task FractionConstantDenominatorNumeratorOver16Bits(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A 0 in the numerator keeps a zero fraction visible, and the integer part then shows its 0 too. A last # directly before a leading 0 does not.
        // Recorded with Excel 16.
        [Test]
        [Arguments(0, "? 0/8", "0 0/8")]
        [Arguments(0, "? 0/0", "0 0/1")]
        [Arguments(0, "? \"and\" 0/0", "0 and 0/1")]
        [Arguments(0, "# #0/?", "0 0/1")]
        [Arguments(0, "# 0/0", "0/1")]
        [Arguments(0, "0? 0/8", "00 0/8")]
        [Arguments(0, "# #0/#", "0 0/1")]
        [Arguments(0, "?# ?0/#", " 0  0/1")]
        [Arguments(0, "0?\" and \"0/8", "00 and 0/8")]
        [Arguments(0, "# 0/8", "0/8")]
        [Arguments(0, "?# 0/#", " 0/1")]
        [Arguments(-0.0001, "0?_) 0/#", "-00  0/1")]
        [Arguments(0, "?,??? 0/8", "    0 0/8")]
        [Arguments(-0.01, "#0?\" and \"#0/8", "-00 and 0/8")]
        [Arguments(0, "#?\"ab\" 0/#", "0ab 0/1")]
        public async Task FractionZeroNumeratorShowsIntegerZero(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16. After a denominator, a 0 or # prints a zero, and so does each ? after it.
        [Test]
        [Arguments(100.5, "# #/#?\"c\"#", "100 1/2c0")]
        [Arguments(0.5, "# #/#\"c\"#\"d\"?", "1/2c0d0")]
        [Arguments(100.5, "# #/16 ?", "100 1/1  ")]
        [Arguments(-0.001, "0 ##/8 000", "-0 1/8000 000")]
        [Arguments(0.3, "? ?/?00#\"ab\"00", "  3/1000ab00")]
        [Arguments(3.14159265358979, "? ?/?00#\"ab\"00", "3 16/1013ab00")]
        [Arguments(0.5, "0 #/0# #0\"c\"0? #0?", "0 1/02 00c00 0000")]
        [Arguments(3, "0 #/0# #0\"c\"0? #0?", "3      ")]
        [Arguments(0.5, "0/?\"c\"0#?\"ab\"0", "1/2c000ab00")]
        [Arguments(0.5, "?/??0?\"ab\"0\"c\"#", "1/2 00ab0c0")]
        [Arguments(0.0123, "?/??0?\"ab\"0\"c\"#", "10/8103ab0c0")]
        [Arguments(0.5, "#/??\"ab\"# ? 000\"z\"", "1/2 ab 0 0000z")]
        [Arguments(0.3, "#/??\"ab\"# ? 000\"z\"", "3/10ab0 0 0000z")]
        [Arguments(0, "0 #/00? 000\"ab\"#0?", "0          ")]
        [Arguments(0, "0 ?/#\"c\"?#\"z\"", "0       z")]
        [Arguments(0, "0 #/0???\"c\"?#0", "0      ")]
        [Arguments(0.5, "?/??0?0\"c\"?#0", "1/2 000c 0")]
        [Arguments(0.5, "#/??0?0?\"c\"?#0", "1/2 000 c00")]
        [Arguments(0.5, "#/??0?0?0", "1/2 000 0")]
        [Arguments(0.5, "?/???0#?", "1/2  00")]
        [Arguments(0.5, "?/??\"a\"0.0#?", "1/2 a0.00")]
        [Arguments(0.5, "?/??0?\"a\"?.??", "1/2 00a .0 ")]
        public async Task FractionTextAfterDenominator(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel prints a comma that does not follow a placeholder, and only the first of several. Recorded with Excel 16.
        [Test]
        [Arguments(0.3, "?/\"x\",?", "2/x,7")]
        [Arguments(0.3, "?/,12", "4/,12")]
        [Arguments(0.3, "?/,?", "2/,7")]
        [Arguments(0.3, "?/?%,", "30/1%,")]
        [Arguments(0.3, "?/?\"x\",0", "2/7x,0")]
        [Arguments(0.3, "?/?\"x\",,0", "2/7x,0")]
        [Arguments(0.3, "?/8\" \",", "2/8 ,")]
        [Arguments(3.14159265358979, "# ,?/?", "3 ,1/7")]
        [Arguments(0.3, "# ,?/?", "  2/7")]
        [Arguments(3.14159265358979, "#\" a\",#\" \"?/?", " a,3 1/7")]
        [Arguments(-0.3, "(,?/?)", "-(,2/7)")]
        [Arguments(0.3, "?\" \",/?", "2 ,/7")]
        [Arguments(0.3, "0\"a\",?/8", "0a,2/8")]
        [Arguments(0.3, "?,/?", "2/7")]
        [Arguments(3.14159265358979, "#,\"a\"?/?", "3a1/7")]
        public async Task FractionCommaAfterLiteral(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel scales by 10^-3 for each comma after the last placeholder, but keeps the exponent in 8 bits: one comma is 10^253.
        // When the result does not fit, the cell shows ##### and TEXT gives #VALUE!, and the library shows the plain number. The other values were recorded with Excel 16.
        [Test]
        [Arguments(0.3, "?/?,", "0.3")]
        [Arguments(0, "?/?,", "0/1")]
        [Arguments(5, "# ?/?,", "5")]
        [Arguments(1E-250, "# ?/?,", "1000    ")]
        [Arguments(2.5E-252, "# ?/?,", "25    ")]
        [Arguments(-1.5E-250, "# ?/?,,", "-1 1/2")]
        [Arguments(0.3, "# ?/?,%%", "3    %%")]
        [Arguments(1E-250, "?/8,", "8000/8")]
        [Arguments(1E-254, "?/?\"x\"0,%", "10/1x0%")]
        [Arguments(0.3, "?/12,%", "0.3")]
        [Arguments(0.3, "?/?,\" \"?", "2/7  ")]
        [Arguments(1E-250, "?/8\"x\"0,.0", "1000/8x0.0")]
        [Arguments(1E-250, "?/?\"x\"0.0,", "1000/1x0.0")]
        [Arguments(0.5, "?/?\"x\"0,\"y\".", "1/2x0y.")]
        [Arguments(0.5, "?/?,\"x\".0", "1/2x.0")]
        public async Task FractionTrailingComma(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A value that overflows when it is scaled, or reaches 2^1023 when it is multiplied by a constant denominator, is 0. Recorded with Excel 16.
        // Where Excel shows ##### and TEXT gives #VALUE!, the library shows the plain number.
        [Test]
        [Arguments(1.5E+307, "?/?%", "0/1%")]
        [Arguments(1.5E+307, "# ?/?%", "0    %")]
        [Arguments(-1.5E+307, "0 0/0%", "-0 0/1%")]
        [Arguments(1E+306, "?/9999", "0/9999")]
        [Arguments(1E+300, "?/9999", "1E+300")]
        [Arguments(1E+306, "?/8%", "0/8%")]
        [Arguments(9E+307, "?/1", "0/1")]
        [Arguments(8E+307, "?/1", "8E+307")]
        [Arguments(-9E+307, "?/2", "0/2")]
        [Arguments(9E+307, "?/?", "9E+307")]
        public async Task FractionOverflowIsZero(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The integer part comes from the value rounded to 15 digits, a tie down, and the fraction from the value as it is. Recorded with Excel 16.
        [Test]
        [Arguments(2147483646.9999995, "# ?/99999", "2147483647 2097151/99999")]
        [Arguments(2147483646.9999995, "# ?/2 0", "2147483647 2097151/2 0971520")]
        [Arguments(2147483646.999995, "# ?/2 0", "2147483646 4194283/2 1943040")]
        [Arguments(123456789012345.6, "# ?/?", "123456789012346 3/5")]
        [Arguments(123456789012345.5, "# ?/?", "123456789012345 1/2")]
        [Arguments(123456789012345.5, "0 ?/1", "123456789012345    ")]
        [Arguments(999999999999999.5, "#,##0 ?/?", "999,999,999,999,999 1/2")]
        [Arguments(1234567890123456.5, "# ?/2 0", "1234567890123460 1/2 0")]
        [Arguments(1234567890123456.5, "# ?/?", "1234567890123460 1/2")]
        [Arguments(1234567890123455, "# ?/?", "1234567890123450    ")]
        [Arguments(99999999999999.95, "0 0/0", "100000000000000 0/1")]
        [Arguments(4.9999999999999964, "# ?/8", "5    ")]
        [Arguments(123456789012345678, "#,##0 ?/?", "123,456,789,012,346,000    ")]
        public async Task FractionIntegerPartRoundsTo15Digits(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel shows at most 255 characters, and counts a hidden fraction in full. Above that TEXT gives #VALUE!, and the library shows the plain number.
        [Test]
        [Arguments(1E+250, "# ?/?", 250, "    ")]
        [Arguments(1E+250, "# #/#", 250, "")]
        [Arguments(1E+50, "0 0/0", 50, " 0/1")]
        [Arguments(1E+242, "# ?/?\"abcdefgh\"", 242, "    abcdefgh")]
        public async Task FractionLongIntegerPart(double value, string format, int zeros, string end)
        {
            await Test(value, format, "1" + new string('0', zeros) + end);
        }

        [Test]
        [Arguments(1E+251, "# ?/?", "1E+251")]
        [Arguments(1E+251, "# #/#", "1E+251")]
        [Arguments(1E+243, "# ?/?\"abcdefgh\"", "1E+243")]
        [Arguments(1E+189, "#,##0 #/#", "1E+189")]
        [Arguments(1E+300, "# ?/?", "1E+300")]
        [Arguments(1.7976931348623157E+308, "# ?/?", "1.79769313486232E+308")]
        public async Task FractionOver255Characters(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "1/#", "1/2")]
        [Arguments(-1.3, "1/#", "-1/3")]
        [Arguments(0, "1/#", "1/1")]
        [Arguments(408.4912697209919, "1/8", "1/8")]
        [Arguments(-1.3, "12/#", "-12/3")]
        [Arguments(408.4912697209919, "1/99999", "1/9999982")]
        [Arguments(0.3, "1/8 0", "1/80 0")]
        [Arguments(0.3, "1/x#", "1/x7")]
        [Arguments(1234.5678, "1/8%", "1234.5678")]
        [Arguments(0.3, "1/8%", "1/8%")]
        [Arguments(408.4912697209919, "# 1/#", "408 1/2")]
        [Arguments(0.3, "# 1/#", " 1/7")]
        [Arguments(0, "# 1/#", "0")]
        [Arguments(0, "? 1/?", "0    ")]
        [Arguments(0.3, "0 1/#", "0 1/7")]
        [Arguments(408.4912697209919, "# 1/1", "408")]
        [Arguments(0.3, "#\"a\"1/#", "a1/7")]
        [Arguments(408.4912697209919, "#\" \"1\"b\"2/#", "408 1b2/2")]
        [Arguments(408.4912697209919, "0 0 1/#", "40 8 1/2")]
        [Arguments(408.4912697209919, "#1 2/#", "4081 2/2")]
        [Arguments(1234.5678, "#,# 1/#", "1,234 1/7")]
        [Arguments(408.4912697209919, "#1#/#", "8117/2")]
        [Arguments(408.4912697209919, "#1?1/#", "81171/2")]
        [Arguments(1234.5678, "# #1#/#", "1234 14/7")]
        [Arguments(0.3, "# 1#/#", "2/7")]
        [Arguments(0.3, "#? 50/ #", "   2/ 7")]
        public async Task FractionConstantNumerator(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel puts the numerator before the first decimal point, as if there were a placeholder. Expected values were recorded with Excel 16
        [Test]
        [Arguments(408.4912697209919, "./8", "3268./8")]
        [Arguments(0, "./8", "0./8")]
        [Arguments(-1.3, "./#", "-4./3")]
        [Arguments(408.4912697209919, "../#", "817../2")]
        [Arguments(408.4912697209919, "1.2/8", "13268.2/8")]
        [Arguments(0.3, ".8/#", "2.8/7")]
        [Arguments(408.4912697209919, "\"a\"./8", "a3268./8")]
        [Arguments(408.4912697209919, ",./8", ",3268./8")]
        [Arguments(408.4912697209919, ".x/8", "3268.x/8")]
        [Arguments(408.4912697209919, "# ./8", "408 4./8")]
        [Arguments(0, "# ./8", "0")]
        [Arguments(0.3, "# ./8", "0.3")]
        [Arguments(0, "# ./1", "0")]
        [Arguments(408.4912697209919, "# ./1", "408")]
        [Arguments(0, "? ./?", "0     ")]
        [Arguments(0.3, "0 ./8", "0 2./8")]
        [Arguments(0, "# 0.8/#", "0.8/1")]
        [Arguments(408.4912697209919, ". #/#", "817. /2")]
        [Arguments(408.4912697209919, ". 00/#", "817. 00/2")]
        [Arguments(408.4912697209919, ". ??/#", "817.   /2")]
        [Arguments(408.4912697209919, ". 1/8", "3268. 1/8")]
        [Arguments(408.4912697209919, "#. #/#", "4081. /2")]
        [Arguments(0.3, "#. #/#", "0.3")]
        [Arguments(0, "0. 0/#", "00. 0/1")]
        [Arguments(0, "?. ?/?", "0      ")]
        [Arguments(408.4912697209919, "0.5 #/#", "4081.5 /2")]
        [Arguments(408.4912697209919, ".  #?./1", "408.  0./1")]
        [Arguments(408.4912697209919, ".x?# /16", "6536.x 0 /16")]
        [Arguments(408.4912697209919, "./99999", "2150944277./99999")]
        [Arguments(0, "./99999", "0./9")]
        [Arguments(0, "#./99999x#", "0./9x0")]
        public async Task FractionNumeratorBeforeDecimalPoint(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The denominator is the sum of the digits, 17 for 12.5, and its last digit goes before the decimal point. A hidden fraction blanks all up to there. Expected values were recorded with Excel 16
        [Test]
        [Arguments(0, "# ?/1 12.5", "0        .5")]
        [Arguments(408.4912697209919, "# ?/1 12.5", "408 8/1 127.5")]
        [Arguments(0, "# ?/1 12.55", "0        .55")]
        [Arguments(0, "# ?/8 5.5x", "0       .5x")]
        [Arguments(0, "# ?/8 x12.5", "0         .5")]
        [Arguments(0, "# ?/8 12..5", "0        ..5")]
        [Arguments(0, "# ?/8 99.9", "0         .9")]
        [Arguments(0.3, "# ?/8 5.5%", "30       .5%")]
        [Arguments(0, "# ?/1 2 5.5", "0         .5")]
        [Arguments(0, "? #/8 12.5", "0        .5")]
        [Arguments(0, "? 1/8 12.5", "0        .5")]
        [Arguments(0, "# ??/8 12.5", "0         .5")]
        [Arguments(0, "# ?./8 12.5", "0         .5")]
        [Arguments(0, "# ?/8 5.5:.", "0       .5:.")]
        [Arguments(0, "# ?/1 1.5", "0     1.5")]
        [Arguments(0, "# ?/12 12.5", "0      12.5")]
        [Arguments(0, "# ?/8 12x.5", "0     12x.5")]
        [Arguments(0, "0 #/8 12.5", "0 12.5")]
        [Arguments(3, "# #./8 12.5", "3.5")]
        [Arguments(0, "0 1./8 12.5", "0.5")]
        public async Task HiddenFractionBeforeDecimalPoint(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Expected values were recorded with Excel 16
        [Test]
        [Arguments(3.000000001, "# ./8 #", "3")]
        [Arguments(3.000000001, "# #./8 x##", "3")]
        [Arguments(3.000000001, "# #./8 ?", "3  ")]
        [Arguments(3.000000001, "# #./1 9999.9#", "3")]
        [Arguments(3.000000001, "# #./1 9999.9?", "3   ")]
        [Arguments(3.000000001, "# ?/1 9999.9#", "3               ")]
        public async Task HiddenFractionWithDecimalPointAndSuffix(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A later number replaces the constant, and the numerator for it must also fit in 16 bits. Excel shows ##### otherwise, the library the plain number. Recorded with Excel 16
        [Test]
        [Arguments(1234.5678, "#/12 \"q\"50", "1234.5678")]
        [Arguments(-1234.5678, "#/12 \"q\"50", "-1234.5678")]
        [Arguments(408.4912697, "#/12 \"q\"50", "20425/12 q50")]
        [Arguments(655.34, "?/12 50", "32767/12 50")]
        [Arguments(655.35, "?/12 50", "655.35")]
        [Arguments(655.34, "?/12 05", "3277/1  05")]
        [Arguments(32767, "?/12 05", "32767")]
        [Arguments(327.67, "?/12 0 100", "32767/12 00 100")]
        [Arguments(327.68, "?/12 0 100", "327.68")]
        [Arguments(32767, "?/12 0 1", "32767/1  0 1")]
        [Arguments(32768, "?/12 0 1", "32768")]
        [Arguments(32768, "?/1 0", "32768/1 0")]
        [Arguments(1234.5678, "./12 50", "1234.5678")]
        public async Task NumeratorOver16BitsWithReplacedConstant(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // With a decimal point before the slash, the denominator starts at its first placeholder, as decimals do. Expected values were recorded with Excel 16
        [Test]
        [Arguments(0, "./0#x#", "0./1x0")]
        [Arguments(0.5, "./0#x#", "1./2x0")]
        [Arguments(0.04, "./0#x#", "1./25x")]
        [Arguments(3, "# #./? #", "3      ")]
        [Arguments(0.5, "# #./? #", "1./2 ")]
        [Arguments(0.5, "./0#", "1./2")]
        [Arguments(3, "./#0", "3./10")]
        [Arguments(3, "./00", "3./10")]
        [Arguments(0.3, "./00", "3./10")]
        [Arguments(3, "./#?", "3./1 ")]
        [Arguments(0.5, "./#?#", "1./2 0")]
        [Arguments(0.5, "./00#", "1./200")]
        [Arguments(0.04, "./00#", "1./25")]
        [Arguments(0.5, "./??", "1./2 ")]
        [Arguments(0.5, "./0#x?", "1./2x0")]
        [Arguments(0.04, "./00x#", "1./25x")]
        [Arguments(0.5, "./00x#", "1./20x0")]
        [Arguments(0.5, "./#x#", "1./2x")]
        [Arguments(0.5, "./#x#?", "1./2x0")]
        [Arguments(0.5, "./??#x?", "1./2 0x ")]
        [Arguments(0.3, "./#?x??", "3./10x  ")]
        [Arguments(0.123, "./##0#x00?", "123./1000x000")]
        [Arguments(0.3, "./##0#x00?", "3./1000x000")]
        [Arguments(3, "# #./#?", "3 ")]
        [Arguments(-0.04, "# #./#?", "-1./25")]
        public async Task DenominatorAfterDecimalPoint(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A thousands separator in the integer part also separates the digits and zeros after the denominator. Expected values were recorded with Excel 16
        [Test]
        [Arguments(0.5, "#,##0 ?/? 0", "0 1/2 0,")]
        [Arguments(0.5, "#,##0 ?/8 00", "0 1/8 0,0")]
        [Arguments(0.5, "#,##0 ?/8 0000", "0 1/8 0,000,")]
        [Arguments(0.5, "#,##0 ?/? 0000000", "0 1/2 0,000,000,")]
        [Arguments(0.5, "#,##0 ?/?\"c\"0?", "0 1/2c0,0")]
        [Arguments(0.5, "#,##0 ?/?\"c\"??", "0 1/2c  ")]
        [Arguments(0.5, "#,##0 ?/?\"c\"0?0", "0 1/2c0,00,0")]
        [Arguments(0.5, "#,##0 ?/?\"c\"0?000", "0 1/2c0,00,000,")]
        [Arguments(0.5, "#,##0 ?/?\"c\"0\"a\"?0", "0 1/2c0,a00,0")]
        [Arguments(0.375, "#,##0\" and \"?/\"p\"0#\"tu\"0\"z\"", "0 and 3/p08tu0,z")]
        [Arguments(-0.5, "#,# ?/? 00", "- 1/2 0,0")]
        [Arguments(0.5, "0,000 ?/? 00", "0,000 1/2 0,0")]
        [Arguments(0.5, "#,##0 ?/? 0,000", "0 1/2 0,000,")]
        [Arguments(3.14159265358979, "#,##0 ?/8 0", "3 244252/8 725,0330,")]
        [Arguments(1234567.3333, "#,##0 ?/16 0", "1,234,567 2943044/16 30,0150,")]
        [Arguments(1234567.3333, "#,##0 ?/8 ??0", "1,234,567 2943044/8 830,0150,00")]
        [Arguments(1234567.3333, "#,##0 ?/8 ????0", "1,234,567 2943044/8 8300150,000,0")]
        [Arguments(1234567.3333, "#,##0 ?/8 ??????0", "1,234,567 2943044/8 8300150,000,000,")]
        [Arguments(1234567.3333, "#,##0 ?/8 ?\"a\"0", "1,234,567 2943044/8 8a30,0150,0")]
        [Arguments(1234567.3333, "#,##0 ?/8 0?0", "1,234,567 2943044/8 830,0150,00,0")]
        [Arguments(1234567.3333, "#,##0 ?/8 ?.0", "1,234,567 2943044/8 830,015.0")]
        [Arguments(1234567.3333, "#,##0 #/8 0", "1,234,567 2943044/8830015 0,")]
        [Arguments(0.5, "#,##0 ?/8 0.000 0", "0 1/8 0,.000 0")]
        [Arguments(0.5, "#,##0 ./? 000", "0 1./2 000")]
        [Arguments(0.5, "#,##0 ?/?? ?0", "0 1/2  00,")]
        [Arguments(0.5, "#,##0 ?/?? ?0?0", "0 1/2  00,00,0")]
        [Arguments(0.5, "#,##0 ?/??0? 000", "0 1/2 00 00,0")]
        [Arguments(0.5, "#,##0 ?/??0?? 0", "0 1/2 00  0")]
        [Arguments(0.5, "#,##0 ?/????0??? 0000", "0 1/2   0000 0000,")]
        [Arguments(3, "#,##0 ?/#?# 0?", "3        ")]
        [Arguments(3, "#,##0 ?/?\"c\"\"a\"0\"b\"", "3        b")]
        public async Task ThousandSeparatorAfterDenominator(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // With a thousands separator in the integer part, some layouts after the denominator make the cell show ##### and TEXT give #VALUE!,
        // and the library shows the plain number. The other values show that the same format works for another value. Recorded with Excel 16
        [Test]
        [Arguments(0.5, "#,##0 ?/?\"c\"?0", "0.5")]
        [Arguments(0.5, "#,##0 ?/?\"c\"#0", "0.5")]
        [Arguments(0.5, "#,##0 ?/?\"c\"0#", "0.5")]
        [Arguments(0.5, "#,##0 ?/? 0\"a\"0", "0.5")]
        [Arguments(0.5, "#,##0 ?/?\"c\"00?0", "0.5")]
        [Arguments(0.5, "#,##0 ?/?\"c\"0??0", "0.5")]
        [Arguments(0.5, "#,##0 ?/?? 0", "0.5")]
        [Arguments(0.0625, "#,##0 ?/?? 0", "0 1/16 0,")]
        [Arguments(0.5, "#,##0 ?/16 0", "0.5")]
        [Arguments(0.0625, "#,##0 ?/16 0", "0 1/16 0,")]
        [Arguments(3, "#,##0 ?/8 ?0", "3")]
        [Arguments(1234567.3333, "#,##0 ?/8 ?0", "1,234,567 2943044/8 830,0150,0")]
        [Arguments(1234567.3333, "#,##0 ?/8 0#", "1234567.3333")]
        [Arguments(1234567.3333, "#,##0 ?/8 ???????0", "1234567.3333")]
        [Arguments(0.5, "#,##0 ?/??0? ?0", "0.5")]
        [Arguments(0.0625, "#,##0 ?/??0? ?0", "0 1/160  00,")]
        [Arguments(0.5, "#,##0 ?/???0?? 000", "0 1/2  000 000,")]
        [Arguments(0.0625, "#,##0 ?/???0?? 000", "0.0625")]
        public async Task ThousandSeparatorAfterDenominatorThatExcelCannotShow(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Each comma that scales the value moves the exponent, so the whole part shows how many there are. Without an integer part Excel shows #####,
        // because one comma multiplies by 10^253, and the library shows the plain number. Recorded with Excel 16
        [Test]
        [Arguments(0.3, "0/0-.,", "0.3")]
        [Arguments(1234.5, "./0-.,", "1234.5")]
        [Arguments(0.3, "0/0-.,.0", "0.3")]
        [Arguments(0.3, "0/0-.,0", "2/7-.0")]
        [Arguments(0.3, "0/0-.,-.", "2/7-.-.")]
        [Arguments(0.3, "0%%%%%%%%%%%% 0/0-0,-0", "300000000000000000000000%%%%%%%%%%%% 0/1-0-0")]
        [Arguments(0.3, "0%%%%%%%%%%%% 0/0-0,.-0", "300000000000000000000000%%%%%%%%%%%% 0/1-0.-0")]
        [Arguments(0.3, "0%%%%%%%%%%%% 0/0--0,.", "300000000000000000000%%%%%%%%%%%% 0/1--0.")]
        [Arguments(0.3, "0%%%%%%%%%%%% 0/0-.,.0", "300000000000000000000%%%%%%%%%%%% 0/1-..0")]
        [Arguments(0.3, "0%%%%%%%%%%%% 0/0-.,,", "300000000000000000%%%%%%%%%%%% 0/1-.")]
        public async Task TestFractionCommaScale(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16
        [Test]
        [Arguments(0.3, "0/0-.00#", "2/7-.000")]
        [Arguments(0.3, "0/0-.00?", "2/7-.000")]
        [Arguments(0.3, "0/0-0.000-?", "2/7-0.000-0")]
        [Arguments(0.3, "./0-0-0#", "2./7-0-0")]
        [Arguments(0.3, "./0-0-0?", "2./7-0-0 ")]
        [Arguments(1234.5, "./0-0.0#", "2469./2-0.0")]
        [Arguments(0.3, "./0-00#0#", "2./7-0000")]
        [Arguments(0.3, "./000#0#", "3./100000")]
        [Arguments(1234.5, "./000#0#", "2469./20000")]
        [Arguments(1234.0625, "./7-.?", "19745./7-6. ")]
        public async Task TestFractionPlaceholdersAfterPoint(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16. The last value is ##### in Excel, and the library shows the plain number
        [Test]
        [Arguments(1234567.5, "0,7 0/0", "1,234,5677 1/2")]
        [Arguments(1234567.5, "0%0,7%0?/0", "12,345,675,00%07%00/1")]
        [Arguments(1234567.5, "0-0,7-?/0", "1,234,56-77-1/2")]
        [Arguments(1234567.5, "0-0,-0 0/0", "12345-6-7 1/2")]
        [Arguments(1234567.5, "0,1-0/01%0-0", "1234567.5")]
        public async Task TestFractionThousandSeparatorBeforeDigit(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
