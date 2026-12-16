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
    }
}
