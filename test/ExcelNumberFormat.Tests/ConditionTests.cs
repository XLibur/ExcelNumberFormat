using System;
using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// Much of the test data was adapted from the SheetJS/ssf project.
// Copyright (C) 2013-present  SheetJS. 
// Licensed under the Apache License, Version 2.0

namespace ExcelNumberFormat.Tests
{
    public class ConditionTests
    {
        [Test]
        public async Task TestCondition()
        {
            await Test("Hello", "\"p\"0;\"m\"0;\"z\"0;\"t\"@", "tHello");
            await Test("Hello", "\"num\"0", "Hello");

            await Test(-1, "\"p\"0;\"m\"0;\"z\"0;\"t\"@", "m1");
            await Test(0, "\"p\"0;\"m\"0;\"z\"0;\"t\"@", "z0");
            await Test(1, "\"p\"0;\"m\"0;\"z\"0;\"t\"@", "p1");

            await Test(-1, "[<0]\"p\"0;\"m\"0;\"z\"0;\"t\"@", "p1");
            await Test(0, "[<0]\"p\"0;\"m\"0;\"z\"0;\"t\"@", "z0");
            await Test(1, "[<0]\"p\"0;\"m\"0;\"z\"0;\"t\"@", "z1");

            await Test(-1, "\"p\"0;[>0]\"m\"0;\"z\"0;\"t\"@", "-z1");
            await Test(0, "\"p\"0;[>0]\"m\"0;\"z\"0;\"t\"@", "z0");
            await Test(1, "\"p\"0;[>0]\"m\"0;\"z\"0;\"t\"@", "p1");

            await Test(-1, "[<0]\"LT0\";\"ELSE\"", "LT0");
            await Test(0, "[<0]\"LT0\";\"ELSE\"", "ELSE");
            await Test(1, "[<0]\"LT0\";\"ELSE\"", "ELSE");

            await Test(-1, "[<=0]\"LTE0\";\"ELSE\"", "-LTE0");
            await Test(0, "[<=0]\"LTE0\";\"ELSE\"", "LTE0");
            await Test(1, "[<=0]\"LTE0\";\"ELSE\"", "ELSE");

            await Test(-1, "[>0]\"GT0\";\"ELSE\"", "ELSE");
            await Test(0, "[>0]\"GT0\";\"ELSE\"", "ELSE");
            await Test(1, "[>0]\"GT0\";\"ELSE\"", "GT0");

            await Test(-1, "[>=0]\"GTE0\";\"ELSE\"", "ELSE");
            await Test(0, "[>=0]\"GTE0\";\"ELSE\"", "GTE0");
            await Test(1, "[>=0]\"GTE0\";\"ELSE\"", "GTE0");

            await Test(-1, "[=0]\"EQ0\";\"ELSE\"", "-ELSE");
            await Test(0, "[=0]\"EQ0\";\"ELSE\"", "EQ0");
            await Test(1, "[=0]\"EQ0\";\"ELSE\"", "ELSE");

            await Test(-1, "[<>0]\"NEQ0\";\"ELSE\"", "-NEQ0");
            await Test(0, "[<>0]\"NEQ0\";\"ELSE\"", "ELSE");
            await Test(1, "[<>0]\"NEQ0\";\"ELSE\"", "NEQ0");
        }

        [Test]
        public async Task TestTrailingTextSectionIsNotANumberSection()
        {
            // Excel 16: a last section with @ is only for text, so a number picks from the sections before it
            await Test(-1.5, "0;@", "-2");
            await Test(-1.5, "0.00;@", "-1.50");
            await Test(-1.5, "0;0.00;@", "1.50");
            await Test(0, "0;0.00;@", "0");
            await Test(-1.5, "0.00;\"neg\";@", "neg");
            await Test(-1.5, "0.00;\"neg\"", "neg");

            // With a condition, a number that fails it goes to the next number section
            await Test(3, "[>5]0;0.0;@", "3.0");
            await Test(0, "[>5]0;0.0;@", "0.0");
            await Test(7, "[<0]0;0.0;@", "7.0");
            await Test(3, "[>5]0;[<0]0.0;0.000;@", "3.000");

            // or, with none left, has no section: Excel shows #####, the library the plain number
            await Test(3, "[>5]0;@", "3");
            await Test(3, "[>5]0.00;@", "3");
        }

        // A section of only a color or a condition shows the number as General. With a locale code it is empty. Expected values were recorded with Excel 16
        [Test]
        [Arguments(0.5, "[Red];0", "0.5")]
        [Arguments(-0.5, "[Red];0", "1")]
        [Arguments(0, "[Red];0", "0")]
        [Arguments(408.4912697, "[Red];", "408.4912697")]
        [Arguments(-1234.5678, "[Red];", "")]
        [Arguments(-1234.5678, ";[Red]", "1234.5678")]
        [Arguments(0.5, ";[Red]", "")]
        [Arguments(-0.5, "1x0# ;[Red]", "0.5")]
        [Arguments(-0.5, "0;[Red]", "0.5")]
        [Arguments(0, ";;[Red]", "0")]
        [Arguments(-0.5, "[<0];0", "0.5")]
        [Arguments(0.5, "[<0];0", "1")]
        [Arguments(-0.5, "[>1];0", "-1")]
        [Arguments(408.4912697, "[>1];0", "408.4912697")]
        [Arguments(0, "[>5];[<0]", "0")]
        [Arguments(-0.5, "[>5];[<0]", "0.5")]
        [Arguments(-0.5, "[Red];@", "-0.5")]
        [Arguments(0.5, "[DBNum1];0", "0.5")]
        [Arguments(-0.5, "h;[Red]", "0.5")]
        [Arguments(0.5, "[$-409];0", "")]
        [Arguments(0.5, "[Red][$-409];0", "")]
        [Arguments(123456789012.345, "[Red]", "1.23457E+11")]
        [Arguments(123456789012.345, "[DBNum1]", "123456789012.345")]
        public async Task SectionOfOnlyBrackets(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel reads one number after the operator, ignores the rest, and compares with 0 without a number. Expected values were recorded with Excel 16
        [Test]
        [Arguments(0.5, "[=x]0", "0.5")]
        [Arguments(-0.5, "[=x]0", "-0.5")]
        [Arguments(0, "[=x]0", "0")]
        [Arguments(408, "[=x]0;0.0", "408.0")]
        [Arguments(0, "[=x]0;0.0", "0")]
        [Arguments(-0.5, "[>x]0;0.0", "0.5")]
        [Arguments(0, "[<=x]0;0.0", "0")]
        [Arguments(-0.5, "[<>]\"y\";\"n\"", "-y")]
        [Arguments(0, "[=]0;0.0", "0")]
        [Arguments(-2, "[<]0", "2")]
        [Arguments(2.4, "[<]0", "2.4")]
        [Arguments(2.4, "[>-]0", "2")]
        [Arguments(-2, "[>-]0", "2")]
        [Arguments(0, "[=.]0", "0")]
        [Arguments(-2, "[=.]0", "-2")]
        [Arguments(12, "[>= 1]0;0.0", "12")]
        [Arguments(-0.5, "[>= 1]0;0.0", "-0.5")]
        [Arguments(-0.5, "[<x]0", "1")]
        [Arguments(1, "[= 1]\"y\";\"n\"", "y")]
        [Arguments(0, "[= 1]\"y\";\"n\"", "n")]
        [Arguments(-1, "[= -1]\"y\";\"n\"", "y")]
        [Arguments(0, "[=- 1]\"y\";\"n\"", "y")]
        [Arguments(-1, "[=- 1]\"y\";\"n\"", "-n")]
        [Arguments(1, "[=+1]\"y\";\"n\"", "y")]
        [Arguments(0, "[=+-1]\"y\";\"n\"", "y")]
        [Arguments(0, "[=x1]\"y\";\"n\"", "y")]
        [Arguments(1, "[=x1]\"y\";\"n\"", "n")]
        [Arguments(0, "[=$1]\"y\";\"n\"", "y")]
        [Arguments(0, "[=.]\"y\";\"n\"", "y")]
        [Arguments(10, "[=1e1]\"y\";\"n\"", "y")]
        [Arguments(1, "[=1e1]\"y\";\"n\"", "n")]
        [Arguments(5, "[=.5e1]\"y\";\"n\"", "y")]
        [Arguments(10, "[=1e1x]\"y\";\"n\"", "y")]
        [Arguments(1, "[=1 e1]\"y\";\"n\"", "y")]
        [Arguments(0, "[=e1]\"y\";\"n\"", "y")]
        [Arguments(1, "[=1,0]\"y\";\"n\"", "y")]
        public async Task OperandOfCondition(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel rejects an exponent without digits, and a number that is too large
        [Test]
        [Arguments("[=1e]0")]
        [Arguments("[=1ex]0")]
        [Arguments("[=1e 1]0")]
        [Arguments("[=1ee1]0")]
        [Arguments("[=1e+x]0")]
        [Arguments("[=e]0")]
        [Arguments("[=-e]0")]
        [Arguments("[=1E400]0")]
        [Arguments("[ =1]0")]
        public async Task InvalidOperandOfCondition(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // With a condition in the second section and none in the first, the first section takes only numbers above 0. Excel shows ##### for a zero that misses the condition, the library the plain number. Recorded with Excel 16
        [Test]
        [Arguments(0.0, "0.00;[<0]0", "0")]
        [Arguments(0.0, "\"a\";[<0]0", "0")]
        [Arguments(0.0, "\"a\";[<=0]", "0")]
        [Arguments(0.0, "\"a\";[<=0]0.0", "0.0")]
        [Arguments(0.0, "\"a\";[>-5]\"b\"", "b")]
        [Arguments(0.0, "\"a\";[=0]\"b\";\"c\"", "b")]
        [Arguments(0.0, "\"a\";[<0]\"b\";\"c\"", "c")]
        [Arguments(0.0, "\"a\";[<0]\"b\";@", "0")]
        [Arguments(0.0, "\"a\";[>=0]\"b\";@", "b")]
        [Arguments(1.0, "\"a\";[<0]0", "a")]
        [Arguments(-0.5, "\"a\";[>0]0", "-0.5")]
        [Arguments(0.0, "\"a\";[Red]", "a")]
        [Arguments(0.0, "\"a\";\"b\"", "a")]
        public async Task ZeroGoesToTheConditionOfTheSecondSection(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // After an empty first section Excel shows ##### for a number that meets the condition of the second section, and the library the plain number. Recorded with Excel 16
        [Test]
        [Arguments(0.0, ";[<0]", "0")]
        [Arguments(-0.5, ";[<0]", "-0.5")]
        [Arguments(408.49, ";[<0]", "")]
        [Arguments(-0.5, ";[<0]\"x\"", "-0.5")]
        [Arguments(-0.5, ";[<0]\"x\";0", "-0.5")]
        [Arguments(0.0, ";[<=0]\"x\"", "0")]
        [Arguments(0.0, ";[<0]\"x\";\"z\"", "z")]
        [Arguments(-0.5, ";[>0]\"x\";\"z\"", "-z")]
        [Arguments(-0.5, "[$-409];[<0]\"x\"", "x")]
        [Arguments(-0.5, ";[Red]", "0.5")]
        [Arguments(-0.5, ";\"x\"", "x")]
        public async Task EmptyFirstSectionBlocksTheConditionOfTheSecond(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel drops the digits of an operand after the 15th, and takes one below the smallest normal double for 0. Recorded with Excel 16
        [Test]
        [Arguments(1.2345678901234568e+17, "[<=123456789012345678]\"y\";\"n\"", "n")]
        [Arguments(1.23456789012345e+17, "[=123456789012345678]\"y\";\"n\"", "y")]
        [Arguments(1.23456789012345e+17, "[<123456789012345678]\"y\";\"n\"", "n")]
        [Arguments(9.99999999999999e+17, "[=999999999999999999]\"y\";\"n\"", "y")]
        [Arguments(0.123456789012345, "[=0.1234567890123456789]\"y\";\"n\"", "y")]
        [Arguments(0.12345678901234568, "[=0.1234567890123456789]\"y\";\"n\"", "n")]
        [Arguments(-1.23456789012345e+17, "[=-123456789012345678]\"y\";\"n\"", "y")]
        [Arguments(0.3, "[=0.30000000000000004]\"y\";\"n\"", "y")]
        [Arguments(0.123456789012345, "[=12345678901234567890e-20]\"y\";\"n\"", "y")]
        [Arguments(0.0, "[=2.2e-308]\"y\";\"n\"", "y")]
        [Arguments(0.0, "[=2.3e-308]\"y\";\"n\"", "n")]
        [Arguments(0.0, "[=1e-309]\"y\";\"n\"", "y")]
        public async Task OperandHasFifteenDigits(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel subtracts the operand from the number. A difference too large for a double counts as no difference, so the two are equal. Recorded with Excel 16
        [Test]
        [Arguments(-1e308, "[<7.97693134862315e307]\"y\";\"n\"", "-y")]
        [Arguments(-1e308, "[<7.97693134862316e307]\"y\";\"n\"", "-n")]
        [Arguments(-1e308, "[>7.97693134862316e307]\"y\";\"n\"", "-n")]
        [Arguments(-1e308, "[=7.97693134862315e307]\"y\";\"n\"", "-n")]
        [Arguments(-1e308, "[=7.97693134862316e307]\"y\";\"n\"", "y")]
        [Arguments(-1e308, "[<>7.97693134862315e307]\"y\";\"n\"", "-y")]
        [Arguments(-1e308, "[<>7.97693134862316e307]\"y\";\"n\"", "-n")]
        [Arguments(-1e308, "[>=7.97693134862315e307]\"y\";\"n\"", "-n")]
        [Arguments(-1e308, "[>=7.97693134862316e307]\"y\";\"n\"", "-y")]
        [Arguments(-1e308, "[<=7.97693134862316e307]\"y\";\"n\"", "-y")]
        [Arguments(1e308, "[>-7.97693134862315e307]\"y\";\"n\"", "y")]
        [Arguments(1e308, "[>-7.97693134862316e307]\"y\";\"n\"", "n")]
        [Arguments(1e308, "[=-7.97693134862316e307]\"y\";\"n\"", "y")]
        [Arguments(1e308, "[<=-8.98e307]\"y\";\"n\"", "y")]
        [Arguments(-1e308, "[<8.98e307]\"y\";\"n\"", "-n")]
        [Arguments(-1.7e308, "[<5e307]\"y\";\"n\"", "-n")]
        [Arguments(-1e308, "[<-8.98e307]\"y\";\"n\"", "y")]
        public async Task NumberFarFromOperandIsEqualToIt(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Written as 0.1 to 1 times a power of ten, an operand must have a power from -308 to 308, also when it is 0. Recorded with Excel 16
        [Test]
        [Arguments("[<1e307]0", true)]
        [Arguments("[<1e308]0", false)]
        [Arguments("[<-1e308]0", false)]
        [Arguments("[<9.99e307]0", true)]
        [Arguments("[<10e307]0", false)]
        [Arguments("[<0.1e308]0", true)]
        [Arguments("[<0.1e309]0", false)]
        [Arguments("[<100e305]0", true)]
        [Arguments("[<100e306]0", false)]
        [Arguments("[<1e-309]0", true)]
        [Arguments("[<1e-310]0", false)]
        [Arguments("[<0.1e-308]0", true)]
        [Arguments("[<0.1e-309]0", false)]
        [Arguments("[<10000e-313]0", true)]
        [Arguments("[<10000e-314]0", false)]
        [Arguments("[<0e308]0", true)]
        [Arguments("[<0e309]0", false)]
        [Arguments("[<0.0e309]0", true)]
        [Arguments("[<0.0e310]0", false)]
        [Arguments("[<0e-308]0", true)]
        [Arguments("[<0e-309]0", false)]
        [Arguments("[<0.0e-308]0", false)]
        [Arguments("[<1e99999999999999999999]0", false)]
        [Arguments("[<1e00000000000000000000001]0", true)]
        public async Task ExponentOfOperandHasLimits(string format, bool isValid)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsEqualTo(isValid);
        }
    }
}
