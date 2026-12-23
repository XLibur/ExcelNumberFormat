using System;
using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// Much of the test data was adapted from the SheetJS/ssf project.
// Copyright (C) 2013-present  SheetJS. 
// Licensed under the Apache License, Version 2.0

namespace ExcelNumberFormat.Tests
{
    public class TextTests
    {
        [Test]
        public async Task TestTextSectionLiterals()
        {
            await Test("abc", "\"Prefix: \"@", "Prefix: abc");
            await Test("abc", "\"x\"@\"y\"", "xabcy");
            await Test("abc", "0;-0;0;\"Note: \"@", "Note: abc");
            await Test("abc", "0;\"Text: \"@", "Text: abc");
            await Test("abc", "0;-0;\"Text: \"@", "Text: abc");
            await Test("abc", "@", "abc");
            await Test("abc", "0;-0;0", "abc");
            await Test("abc", "0.00", "abc");
        }

        // Excel ignores a lone text section for a number and shows the number as General
        [Test]
        [Arguments(-5.0, "\"a\"@", "-5")]
        [Arguments(5.0, "@\"a\"", "5")]
        [Arguments(5.0, "\"a\"@\"b\"", "5")]
        [Arguments(-5.0, "[Red]\"a\"@", "-5")]
        [Arguments(5.0, "\\a@", "5")]
        [Arguments(5.0, "\"a\" @", "5")]
        [Arguments(-5.0, "@@", "-5")]
        [Arguments(5.0, "[$€-x-euro2]@", "5")]
        [Arguments(0.0, "\"a\"@", "0")]
        [Arguments(3.14159265358979, "\"a\"@", "3.141592654")]
        [Arguments(-123456789012.0, "\"a\"@\"b\"", "-1.23457E+11")]
        public async Task NumberInLoneTextSectionShowsGeneral(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Text has no time, so an AM/PM in the fourth section is the text AM in any locale. Expected values were recorded with Excel 16
        [Test]
        [Arguments("abc", "0;0;0;AM/PM", "AM")]
        [Arguments("abc", "0;0;0;A/P", "A")]
        [Arguments("abc", "0;0;0;a/p", "a")]
        [Arguments("abc", "0;0;0;Am/Pm", "AM")]
        [Arguments("abc", "0;0;0;\"x\"AM/PM", "xAM")]
        [Arguments("abc", "0;0;0;AM/PM\"x\"", "AMx")]
        [Arguments("abc", "0;0;0;AM/PM AM/PM", "AM AM")]
        [Arguments("abc", "0;0;0;AM/PMAM/PM", "AM")]
        [Arguments("abc", "0;0;0;A/PA/P", "AM")]
        [Arguments("abc", "0;0;0;AM/PM.", "AM.")]
        [Arguments("abc", "0;0;0;AM/PM,", "AM,")]
        [Arguments("abc", "0;0;0;[$-411]AM/PM", "AM")]
        [Arguments("abc", "0;0;0;AM/PM@", "AMabc")]
        [Arguments("abc", "0;0;0;@ AM/PM", "abc AM")]
        [Arguments("abc", "0;0;0;AM/PMGeneral", "AMabc")]
        [Arguments("abc", "0;0;AM/PM;AM/PM", "AM")]
        [Arguments("abc", "0;0;AM/PM", "abc")]
        public async Task AmPmInTextSection(string value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel rejects a part of a number or a date in the fourth section
        [Test]
        [Arguments("0;0;0;AM/PM0")]
        [Arguments("0;0;0;0AM/PM")]
        [Arguments("0;0;0;AM/PM%")]
        [Arguments("0;0;0;AM/PMh")]
        public async Task InvalidAmPmInTextSection(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }
    }
}
