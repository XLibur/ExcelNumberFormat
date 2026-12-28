using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class Section
    {
        public int SectionIndex { get; set; }

        public SectionType Type { get; set; }

        public Color Color { get; set; }

        public Condition Condition { get; set; }

        public List<string> WrittenTokens { get; set; }

        public bool IsWrittenAsDate { get; set; }

        /// <summary>
        /// Whether a negative number shows here without its minus sign. Set by the parser, as it depends on the other sections.
        /// </summary>
        public bool HidesSign { get; set; }

        public ExponentialSection Exponential { get; set; }

        /// <summary>
        /// The fraction of a fraction section. A system date or time that replaced such a section keeps it, as Excel shows ##### where it cannot show the fraction.
        /// </summary>
        public FractionSection Fraction { get; set; }

        public DecimalSection Number { get; set; }

        /// <summary>
        /// The tokens of a number with an AM/PM after it, as in "0 AM/PM", or null. The other properties hold the same number with a literal for the AM/PM.
        /// </summary>
        public List<string> NumberWithAmPm { get; set; }

        /// <summary>
        /// Locale id from a [$-XXX] token, or 0 if none.
        /// </summary>
        public int Lcid { get; set; }

        /// <summary>
        /// The index in <see cref="LocaleNames.Tags"/> of the language tag of a locale code such as [$-ja-JP], or -1 if the code has none.
        /// </summary>
        public int TagIndex { get; set; } = LocaleCode.NoTag;

        /// <summary>
        /// What the private part of the language tag changes, as in [$-ja-JP-x-gannen].
        /// </summary>
        public LanguageVariant Variant { get; set; }

        /// <summary>
        /// The index in <see cref="MonthCases.Tags"/> of the language tag, or -1 if the genitive names of its months are the usual ones.
        /// </summary>
        public int MonthCasesIndex { get; set; } = LocaleCode.NoTag;

        /// <summary>
        /// The index in <see cref="CalendarTags.Tags"/> of the language tag, or -1 if the code has no tag or one with an unknown part.
        /// </summary>
        public int CalendarTagIndex { get; set; } = LocaleCode.NoTag;

        /// <summary>
        /// The calendar for the year, the number of the month and the day.
        /// </summary>
        public DateCalendar Calendar { get; set; }

        /// <summary>
        /// The digit of a numeral shape such as [DBNum1], or 0 if the section has none.
        /// </summary>
        public int NumeralShape { get; set; }

        /// <summary>
        /// Whether General shows up to 15 digits and no exponent. It does with a numeral shape, except for [DBNum4] in a section that also has a locale code or a currency symbol such as [$€].
        /// </summary>
        public bool HasLongGeneral { get; set; }

        /// <summary>
        /// The digits that the section shows in place of 0 to 9, or null. Set by the parser, as it depends on the first section.
        /// </summary>
        public NumeralSystem Numerals { get; set; }

        /// <summary>
        /// Whether the numeral shape selects <see cref="Numerals"/>, and not the locale id. General with an exponent then keeps the digits 0 to 9.
        /// </summary>
        public bool HasNumeralsOfShape { get; set; }

        public List<string> GeneralTextDateDurationParts { get; set; }

        /// <summary>
        /// Whether nothing is between the separators, as in the middle of "0;;0". A section of only brackets is not empty.
        /// </summary>
        public bool IsEmpty => Type == SectionType.Text && GeneralTextDateDurationParts.Count == 0;

        /// <summary>
        /// The classified tokens of a date or duration section.
        /// </summary>
        public DateToken[] DateTokens { get; set; }

        /// <summary>
        /// Whether a date section uses a 12 hour clock.
        /// </summary>
        public bool DateContainsAmPm { get; set; }
    }
}