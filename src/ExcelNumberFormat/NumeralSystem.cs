using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The digits of a language that a section shows in place of 0 to 9, found by testing Excel 16.
    /// The numeral systems of Chinese, Japanese and Korean also write a number in words, as 四万三千六百 for 43600. Excel does so for General and for an elapsed time, but not for a number with placeholders.
    /// </summary>
    internal sealed class NumeralSystem
    {
        /// <summary>
        /// The first top byte of a locale id that selects a numeral system, see <see cref="DigitSystems"/>.
        /// </summary>
        private const int FirstDigitSystem = 0x02;

        /// <summary>
        /// The first top byte of a locale id that selects a numeral system with words, see <see cref="WordSystems"/>.
        /// </summary>
        private const int FirstWordSystem = 0x1B;

        private const int DigitsPerGroup = 4;

        /// <summary>
        /// The groups of digits that have a name. The one with the highest name also takes all digits before it.
        /// </summary>
        private const int NamedGroups = 3;

        /// <summary>
        /// The top bytes 02 to 13 of a locale id. Tamil and Ethiopic have no zero in Excel and keep the 0.
        /// </summary>
        private static readonly NumeralSystem[] DigitSystems =
        {
            new NumeralSystem("٠١٢٣٤٥٦٧٨٩"),
            new NumeralSystem("۰۱۲۳۴۵۶۷۸۹"),
            new NumeralSystem("०१२३४५६७८९"),
            new NumeralSystem("০১২৩৪৫৬৭৮৯"),
            new NumeralSystem("੦੧੨੩੪੫੬੭੮੯"),
            new NumeralSystem("૦૧૨૩૪૫૬૭૮૯"),
            new NumeralSystem("୦୧୨୩୪୫୬୭୮୯"),
            new NumeralSystem("0௧௨௩௪௫௬௭௮௯"),
            new NumeralSystem("౦౧౨౩౪౫౬౭౮౯"),
            new NumeralSystem("೦೧೨೩೪೫೬೭೮೯"),
            new NumeralSystem("൦൧൨൩൪൫൬൭൮൯"),
            new NumeralSystem("๐๑๒๓๔๕๖๗๘๙"),
            new NumeralSystem("໐໑໒໓໔໕໖໗໘໙"),
            new NumeralSystem("༠༡༢༣༤༥༦༧༨༩"),
            new NumeralSystem("၀၁၂၃၄၅၆၇၈၉"),
            new NumeralSystem("0፩፪፫፬፭፮፯፰፱"),
            new NumeralSystem("០១២៣៤៥៦៧៨៩"),
            new NumeralSystem("᠐᠑᠒᠓᠔᠕᠖᠗᠘᠙"),
        };

        /// <summary>
        /// The top bytes 1B to 27 of a locale id: three for each of Japanese, simplified Chinese, traditional Chinese and Korean, in the order of [DBNum1] to [DBNum3], and one more for Korean.
        /// The Korean digits 零, 參 and 六 and the place 拾 are the compatibility characters that Excel shows, which look the same as the usual ones.
        /// </summary>
        private static readonly NumeralSystem[] WordSystems =
        {
            new NumeralSystem("〇一二三四五六七八九", "十百千", "万億兆", DateNumber.WordsWithoutLeadingOne) { omitsOne = true },
            new NumeralSystem("〇壱弐参四伍六七八九", "拾百阡", "萬億兆", DateNumber.Words),
            new NumeralSystem("０１２３４５６７８９", "十百千", "万億兆", DateNumber.Digits) { omitsOne = true },
            new NumeralSystem("○一二三四五六七八九", "十百千", "万亿兆", DateNumber.WordsWithoutLeadingOne) { showsSkippedZeros = true },
            new NumeralSystem("零壹贰叁肆伍陆柒捌玖", "拾佰仟", "万亿兆", DateNumber.Words) { showsSkippedZeros = true },
            new NumeralSystem("０１２３４５６７８９", "十百千", "万亿兆", DateNumber.Digits) { showsSkippedZeros = true },
            new NumeralSystem("○一二三四五六七八九", "十百千", "萬億兆", DateNumber.WordsWithoutLeadingOne) { showsSkippedZeros = true },
            new NumeralSystem("零壹貳參肆伍陸柒捌玖", "拾佰仟", "萬億兆", DateNumber.Words) { showsSkippedZeros = true },
            new NumeralSystem("０１２３４５６７８９", "十百千", "萬億兆", DateNumber.Digits) { showsSkippedZeros = true },
            new NumeralSystem("０一二三四五\uF9D1七八九", "十百千", "万億兆", DateNumber.WordsWithoutLeadingOne),
            new NumeralSystem("\uF9B2壹貳\uF96B四伍\uF9D1七八九", "\uF973百阡", "萬億兆", DateNumber.Words),
            new NumeralSystem("０１２３４５６７８９", "十百千", "万億兆", DateNumber.Digits) { omitsOne = true },
            new NumeralSystem("영일이삼사오육칠팔구", "십백천", "만억조", DateNumber.WordsWithoutLeadingOne),
        };

        private readonly string digits;

        /// <summary>
        /// The names of ten, a hundred and a thousand, or null for a system without words.
        /// </summary>
        private readonly string places;

        /// <summary>
        /// The names of 10^4, 10^8 and 10^12.
        /// </summary>
        private readonly string groups;

        private readonly DateNumber dateNumber;

        /// <summary>
        /// Whether 10, 100 and 1000 have no digit one before their name.
        /// </summary>
        private bool omitsOne;

        /// <summary>
        /// Whether a zero stands for the zeros between two digits, as in 一百○五 for 105.
        /// </summary>
        private bool showsSkippedZeros;

        private NumeralSystem(string digits, string places = null, string groups = null, DateNumber dateNumber = DateNumber.Digits)
        {
            this.digits = digits;
            this.places = places;
            this.groups = groups;
            this.dateNumber = dateNumber;
        }

        /// <summary>
        /// How a date code shows a number from 10 to 99. All others show digits.
        /// </summary>
        private enum DateNumber
        {
            Digits,
            Words,

            /// <summary>
            /// 15 is 十五 and not 一十五.
            /// </summary>
            WordsWithoutLeadingOne,
        }

        /// <summary>
        /// Whether the digits are those of a language that also writes numbers in words.
        /// </summary>
        public bool HasWords => places != null;

        /// <summary>
        /// Whether date codes show numbers in words.
        /// </summary>
        public bool HasDateWords => dateNumber != DateNumber.Digits;

        /// <summary>
        /// The numeral system that the top byte of a locale id selects, without its highest bit, or null if it selects none.
        /// </summary>
        public static NumeralSystem Find(int lcid)
        {
            var index = (lcid >> 24) & 0x7F;
            if (index >= FirstWordSystem && index < FirstWordSystem + WordSystems.Length)
                return WordSystems[index - FirstWordSystem];

            return index >= FirstDigitSystem && index < FirstDigitSystem + DigitSystems.Length ? DigitSystems[index - FirstDigitSystem] : null;
        }

        /// <summary>
        /// The numeral system that a numeral shape, 1 to 4 for [DBNum1] to [DBNum4], selects for the language of a locale id, or null if it selects none.
        /// A top byte that is not 0 switches the shape off, and [DBNum4] selects none for any language.
        /// </summary>
        public static NumeralSystem Find(int lcid, int numeralShape)
        {
            const int ShapesPerLanguage = 3;
            const int TopByte = 0x7F000000;
            if ((lcid & TopByte) != 0 || numeralShape is < 1 or > ShapesPerLanguage)
                return null;

            var language = FindLanguage(lcid & 0xFFFF);
            return language < 0 ? null : WordSystems[language * ShapesPerLanguage + numeralShape - 1];
        }

        /// <summary>
        /// The position of a language in <see cref="WordSystems"/>, or -1 if a numeral shape does nothing for it.
        /// </summary>
        private static int FindLanguage(int language)
        {
            switch (language)
            {
                case 0x0011:
                case 0x0411:
                case 0xF411:
                case 0xF811:
                case 0xFC11:
                    return 0;
                case 0x0004:
                case 0x0804:
                case 0x1004:
                case 0x7804:
                case 0xF804:
                    return 1;
                case 0x0404:
                case 0x0C04:
                case 0x1404:
                case 0x7C04:
                case 0xF404:
                case 0xFC04:
                    return 2;
                case 0x0012:
                case 0x0412:
                case 0xF412:
                case 0xF812:
                case 0xFC12:
                    return 3;
                default:
                    return -1;
            }
        }

        /// <summary>
        /// The digit that a numeral system, or null for none, shows for 0 to 9. Other characters stay.
        /// </summary>
        public static char GetDigit(NumeralSystem numerals, char c)
        {
            return numerals != null && char.IsAsciiDigit(c) ? numerals.GetDigit(c) : c;
        }

        /// <summary>
        /// Replaces each digit 0 to 9 from <paramref name="start"/> to the end of the text.
        /// </summary>
        public void ReplaceDigits(StringBuilder text, int start)
        {
            for (var i = start; i < text.Length; i++)
            {
                if (char.IsAsciiDigit(text[i]))
                    text[i] = GetDigit(text[i]);
            }
        }

        /// <summary>
        /// Replaces the number of a date code, which is the digits from <paramref name="start"/> to the end of the text.
        /// </summary>
        public void ReplaceDateNumber(StringBuilder text, int start)
        {
            if (dateNumber == DateNumber.Digits || text.Length - start != 2 || text[start] == '0')
            {
                ReplaceDigits(text, start);
                return;
            }

            var tens = text[start];
            var ones = text[start + 1];
            text.Length = start;
            if (tens != '1' || dateNumber == DateNumber.Words)
                text.Append(GetDigit(tens));

            text.Append(places[0]);
            if (ones != '0')
                text.Append(GetDigit(ones));
        }

        /// <summary>
        /// Replaces a number that no placeholders lay out, which is the text from <paramref name="start"/> to the end. Its whole part is in words if the system has them, unless the number has an exponent.
        /// Zeros before the number, which pad an elapsed time, stay digits.
        /// </summary>
        public void ReplaceNumber(StringBuilder text, int start)
        {
            var number = text.ToString(start, text.Length - start);
            if (!HasWords || number.Contains('E'))
            {
                ReplaceDigits(text, start);
                return;
            }

            var wholeStart = 0;
            while (wholeStart < number.Length && !char.IsAsciiDigit(number[wholeStart]))
                wholeStart++;

            var wholeEnd = wholeStart;
            while (wholeEnd < number.Length && char.IsAsciiDigit(number[wholeEnd]))
                wholeEnd++;

            while (wholeStart < wholeEnd - 1 && number[wholeStart] == '0')
                wholeStart++;

            text.Length = start + wholeStart;
            ReplaceDigits(text, start);
            AppendWords(text, number.Substring(wholeStart, wholeEnd - wholeStart));
            var restStart = text.Length;
            text.Append(number, wholeEnd, number.Length - wholeEnd);
            ReplaceDigits(text, restStart);
        }

        /// <summary>
        /// Appends a whole number in words. Its digits are in groups of four, as 12|3456 for 十二万三千四百五十六. A group of only zeros is left out.
        /// More than four digits before the highest name have no words of their own: 10^17 is 一〇〇〇〇〇兆.
        /// </summary>
        private void AppendWords(StringBuilder text, string number)
        {
            if (number == "0")
            {
                text.Append(digits[0]);
                return;
            }

            var start = text.Length;
            var position = 0;
            var highDigits = number.Length - NamedGroups * DigitsPerGroup;
            if (highDigits > DigitsPerGroup)
            {
                for (; position < highDigits; position++)
                    text.Append(GetDigit(number[position]));

                text.Append(groups[NamedGroups - 1]);
            }

            var skippedZero = false;
            var isEmptyGroup = true;
            for (; position < number.Length; position++)
            {
                var digit = number[position];
                var place = number.Length - 1 - position;
                var placeInGroup = place % DigitsPerGroup;
                if (digit == '0')
                {
                    skippedZero = true;
                }
                else
                {
                    if (skippedZero && showsSkippedZeros && text.Length > start)
                        text.Append(digits[0]);

                    if (digit != '1' || placeInGroup == 0 || !omitsOne)
                        text.Append(GetDigit(digit));

                    if (placeInGroup > 0)
                        text.Append(places[placeInGroup - 1]);

                    skippedZero = false;
                    isEmptyGroup = false;
                }

                if (placeInGroup == 0)
                {
                    if (!isEmptyGroup && place > 0)
                        text.Append(groups[place / DigitsPerGroup - 1]);

                    skippedZero = false;
                    isEmptyGroup = true;
                }
            }
        }

        private char GetDigit(char digit)
        {
            return digits[digit - '0'];
        }
    }
}
