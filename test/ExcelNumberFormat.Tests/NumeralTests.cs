using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    /// <summary>
    /// The digits and words that a locale id or a numeral shape such as [DBNum1] shows in place of 0 to 9. Every expected value is the cell text in Excel 16.0, which agrees with TEXT() in every row.
    /// Excel shows some Korean digits as compatibility characters, which are escaped here because they look the same as the usual ones.
    /// </summary>
    public class NumeralTests
    {
        /// <summary>
        /// The top byte of a locale id selects the digits. Tamil and Ethiopic keep the 0, and 00, 01, 14 to 1A and 28 on select nothing.
        /// </summary>
        [Test]
        [Arguments(1234567890.0, "[$-01000409]0", "1234567890")]
        [Arguments(1234567890.0, "[$-02000409]0", "١٢٣٤٥٦٧٨٩٠")]
        [Arguments(1234567890.0, "[$-03000409]0", "۱۲۳۴۵۶۷۸۹۰")]
        [Arguments(1234567890.0, "[$-04000409]0", "१२३४५६७८९०")]
        [Arguments(1234567890.0, "[$-05000409]0", "১২৩৪৫৬৭৮৯০")]
        [Arguments(1234567890.0, "[$-06000409]0", "੧੨੩੪੫੬੭੮੯੦")]
        [Arguments(1234567890.0, "[$-07000409]0", "૧૨૩૪૫૬૭૮૯૦")]
        [Arguments(1234567890.0, "[$-08000409]0", "୧୨୩୪୫୬୭୮୯୦")]
        [Arguments(1234567890.0, "[$-09000409]0", "௧௨௩௪௫௬௭௮௯0")]
        [Arguments(1234567890.0, "[$-0A000409]0", "౧౨౩౪౫౬౭౮౯౦")]
        [Arguments(1234567890.0, "[$-0B000409]0", "೧೨೩೪೫೬೭೮೯೦")]
        [Arguments(1234567890.0, "[$-0C000409]0", "൧൨൩൪൫൬൭൮൯൦")]
        [Arguments(1234567890.0, "[$-0D000409]0", "๑๒๓๔๕๖๗๘๙๐")]
        [Arguments(1234567890.0, "[$-0E000409]0", "໑໒໓໔໕໖໗໘໙໐")]
        [Arguments(1234567890.0, "[$-0F000409]0", "༡༢༣༤༥༦༧༨༩༠")]
        [Arguments(1234567890.0, "[$-10000409]0", "၁၂၃၄၅၆၇၈၉၀")]
        [Arguments(1234567890.0, "[$-11000409]0", "፩፪፫፬፭፮፯፰፱0")]
        [Arguments(1234567890.0, "[$-12000409]0", "១២៣៤៥៦៧៨៩០")]
        [Arguments(1234567890.0, "[$-13000409]0", "᠑᠒᠓᠔᠕᠖᠗᠘᠙᠐")]
        [Arguments(1234567890.0, "[$-14000409]0", "1234567890")]
        [Arguments(1234567890.0, "[$-1A000409]0", "1234567890")]
        [Arguments(1234567890.0, "[$-1B000409]0", "一二三四五六七八九〇")]
        [Arguments(1234567890.0, "[$-1C000409]0", "壱弐参四伍六七八九〇")]
        [Arguments(1234567890.0, "[$-1D000409]0", "１２３４５６７８９０")]
        [Arguments(1234567890.0, "[$-1E000409]0", "一二三四五六七八九○")]
        [Arguments(1234567890.0, "[$-1F000409]0", "壹贰叁肆伍陆柒捌玖零")]
        [Arguments(1234567890.0, "[$-20000409]0", "１２３４５６７８９０")]
        [Arguments(1234567890.0, "[$-21000409]0", "一二三四五六七八九○")]
        [Arguments(1234567890.0, "[$-22000409]0", "壹貳參肆伍陸柒捌玖零")]
        [Arguments(1234567890.0, "[$-23000409]0", "１２３４５６７８９０")]
        [Arguments(1234567890.0, "[$-24000409]0", "一二三四五\uF9D1七八九０")]
        [Arguments(1234567890.0, "[$-25000409]0", "壹貳\uF96B四伍\uF9D1七八九\uF9B2")]
        [Arguments(1234567890.0, "[$-26000409]0", "１２３４５６７８９０")]
        [Arguments(1234567890.0, "[$-27000409]0", "일이삼사오육칠팔구영")]
        [Arguments(1234567890.0, "[$-28000409]0", "1234567890")]
        public async Task NumeralByteReplacesDigits(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// A number with placeholders shows digits and no words. Literal digits stay as they are, and so does the 0 that a # shows before a fraction.
        /// </summary>
        [Test]
        [Arguments(1234567.5, "[$-1B000409]10", "1一二三四五六八")]
        [Arguments(10.5, "[$-13000409]# ?/?", "᠑᠐ ᠑/᠒")]
        [Arguments(20.5, "[$-1B000409]# ?/?", "二〇 一/二")]
        [Arguments(0.0, "[$-22000409]# ?/?", "0    ")]
        [Arguments(0.0, "[$-22000409]# ?0/8", "0  零/捌")]
        [Arguments(0.0, "[$-22000409]0 ?/?", "零    ")]
        [Arguments(0.0, "[$-22000409]? ?/?", "零    ")]
        [Arguments(30.0, "[$-22000409]# ?/?", "參零    ")]
        [Arguments(30.0, "[$-22000409]# ?/8 7", "參零     7")]
        [Arguments(30.0, "[$-22000409]#\"5\" ?/?", "參零     ")]
        [Arguments(30.0, "[$-22000409]#,##0 ?/?", "參零    ")]
        [Arguments(20.0, "[$-1B000409]0E+0#", "二E+〇一")]
        [Arguments(20.0, "[$-1B000409]# ?/00", "二〇     ")]
        [Arguments(43600.0, "[$-2000000]0.00", "٤٣٦٠٠.٠٠")]
        public async Task PlaceholdersShowDigitForDigit(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// General shows the whole part in words for a language that has them, with a name for each place and for each group of four digits.
        /// </summary>
        [Test]
        [Arguments(123456789.0, "[$-1B000409]General", "一億二千三百四十五万六千七百八十九")]
        [Arguments(123456789.0, "[$-1C000409]General", "壱億弐阡参百四拾伍萬六阡七百八拾九")]
        [Arguments(123456789.0, "[$-1D000409]General", "１億２千３百４十５万６千７百８十９")]
        [Arguments(123456789.0, "[$-1E000409]General", "一亿二千三百四十五万六千七百八十九")]
        [Arguments(123456789.0, "[$-1F000409]General", "壹亿贰仟叁佰肆拾伍万陆仟柒佰捌拾玖")]
        [Arguments(123456789.0, "[$-20000409]General", "１亿２千３百４十５万６千７百８十９")]
        [Arguments(123456789.0, "[$-21000409]General", "一億二千三百四十五萬六千七百八十九")]
        [Arguments(123456789.0, "[$-22000409]General", "壹億貳仟參佰肆拾伍萬陸仟柒佰捌拾玖")]
        [Arguments(123456789.0, "[$-23000409]General", "１億２千３百４十５萬６千７百８十９")]
        [Arguments(123456789.0, "[$-24000409]General", "一億二千三百四十五万\uF9D1千七百八十九")]
        [Arguments(123456789.0, "[$-25000409]General", "壹億貳阡\uF96B百四\uF973伍萬\uF9D1阡七百八\uF973九")]
        [Arguments(123456789.0, "[$-26000409]General", "１億２千３百４十５万６千７百８十９")]
        [Arguments(123456789.0, "[$-27000409]General", "일억이천삼백사십오만육천칠백팔십구")]
        [Arguments(0.0, "[$-1B000409]General", "〇")]
        [Arguments(0.0, "[$-1E000409]General", "○")]
        [Arguments(15.0, "[$-1B000409]General", "十五")]
        [Arguments(15.0, "[$-1E000409]General", "一十五")]
        [Arguments(105.0, "[$-1B000409]General", "百五")]
        [Arguments(105.0, "[$-1E000409]General", "一百○五")]
        [Arguments(1010.0, "[$-1B000409]General", "千十")]
        [Arguments(1010.0, "[$-1E000409]General", "一千○一十")]
        [Arguments(10000.0, "[$-1B000409]General", "一万")]
        [Arguments(10000.0, "[$-1E000409]General", "一万")]
        [Arguments(1003000.0, "[$-1B000409]General", "百万三千")]
        [Arguments(1003000.0, "[$-1E000409]General", "一百万三千")]
        [Arguments(1000100000000.0, "[$-1B000409]General", "一.〇〇〇一E+一二")]
        [Arguments(1000100000000.0, "[$-1E000409]General", "一.○○○一E+一二")]
        public async Task GeneralShowsWords(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// [DBNum1] to [DBNum3] select the numerals of the language of the locale code. They do nothing for other languages, or if the locale id selects numerals itself.
        /// </summary>
        [Test]
        [Arguments(123456789012.345, "[DBNum1][$-411]General", "千二百三十四億五千六百七十八万九千十二.三四五")]
        [Arguments(123456789012.345, "[DBNum1][$-804]General", "一千二百三十四亿五千六百七十八万九千○一十二.三四五")]
        [Arguments(123456789012.345, "[DBNum1][$-404]General", "一千二百三十四億五千六百七十八萬九千○一十二.三四五")]
        [Arguments(123456789012.345, "[DBNum1][$-412]General", "一千二百三十四億五千\uF9D1百七十八万九千一十二.三四五")]
        [Arguments(123456789012.345, "[DBNum1][$-409]General", "123456789012.345")]
        [Arguments(123456789012.345, "[DBNum1][$-1000411]General", "123456789012.345")]
        [Arguments(123456789012.345, "[DBNum1][$-1B000000]General", "千二百三十四億五千六百七十八万九千十二.三四五")]
        [Arguments(123456789012.345, "[DBNum1][$-2000000]General", "١٢٣٤٥٦٧٨٩٠١٢.٣٤٥")]
        [Arguments(123456789012.345, "[DBNum1][$-50411]General", "千二百三十四億五千六百七十八万九千十二.三四五")]
        [Arguments(123456789012.345, "[DBNum1][$-ja-JP]General", "千二百三十四億五千六百七十八万九千十二.三四五")]
        [Arguments(10203.0, "[DBNum1][$-zh-hans-cn]General", "一万○二百○三")]
        [Arguments(10203.0, "[DBNum1][$-zh-hant-cn]General", "一万○二百○三")]
        [Arguments(10203.0, "[DBNum1][$-zh-hk_radstr]General", "一萬○二百○三")]
        [Arguments(10203.0, "[DBNum1][$-ko-kp]General", "一万二百三")]
        [Arguments(1234567890.0, "[DBNum1][$-411]General", "十二億三千四百五十六万七千八百九十")]
        [Arguments(43600.0, "[DBNum2][$-804]General", "肆万叁仟陆佰")]
        [Arguments(1010203.45, "[DBNum2][$-0412]General", "壹百壹萬貳百\uF96B.四伍")]
        [Arguments(1010203.45, "[DBNum3][$-0411]General", "百１万２百３.４５")]
        [Arguments(105.0, "[DBNum1][$-zh-Hans-CN]General", "一百○五")]
        public async Task NumeralShapeReplacesDigits(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// [DBNum4] selects no numerals. General shows up to 15 digits with it, but not if the section also has a locale code or a currency symbol.
        /// </summary>
        [Test]
        [Arguments(123456789012.345, "[DBNum4]General", "123456789012.345")]
        [Arguments(123456789012.345, "[DBNum4][Red]General", "123456789012.345")]
        [Arguments(123456789012.345, "[DBNum4]B1General", "123456789012.345")]
        [Arguments(123456789012.345, "[DBNum4][$-409]General", "1.23457E+11")]
        [Arguments(123456789012.345, "[DBNum4][$-411]General", "1.23457E+11")]
        [Arguments(123456789012.345, "[DBNum4][$-1B000000]General", "一.二三四五七E+一一")]
        [Arguments(123456789012.345, "[DBNum4][$-2000000]General", "١.٢٣٤٥٧E+١١")]
        [Arguments(123456789012.345, "[DBNum4][$$-1000000]General", "$1.23457E+11")]
        [Arguments(123456789012.345, "[$-411][>1E300]0;[DBNum4]General", "123456789012.345")]
        [Arguments(123456789012.345, "[>1E300]0;[DBNum4][$-411]General", "1.23457E+11")]
        public async Task FourthNumeralShapeOnlyChangesGeneral(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// The locale code of the first section selects the numerals of all sections, but a numeral shape counts only in its own.
        /// </summary>
        [Test]
        [Arguments(3.0, "[$-411][DBNum1][>100]0;[>50]0;0", "3")]
        [Arguments(3.0, "[$-411][DBNum1][>100]0;[>50]0;[DBNum1]0", "三")]
        [Arguments(3.0, "[$-ja,1B00]0;0;0", "三")]
        [Arguments(12.5, "[<5][$-411]0;[DBNum1]General", "十二.五")]
        [Arguments(12.5, "[<5]0;[DBNum1][$-411]d", "12")]
        [Arguments(12.5, "[<5][$-2000409]0;d", "١٢")]
        [Arguments(-12.5, "[$-411]0;[DBNum2]0", "壱参")]
        [Arguments(-12.5, "[$-411]0;[DBNum2][$-804]0", "壱参")]
        [Arguments(-12.5, "[DBNum1]0;[DBNum1][$-411]0", "13")]
        [Arguments(-12.5, "[$-1C000411]0;[$-1B000411]0", "壱参")]
        [Arguments(-12.5, "0;[DBNum2][$-411]0", "13")]
        [Arguments(-12.5, "0;0;[$-1B000409]0", "13")]
        public async Task SectionsShareTheFirstLocale(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// A date code shows a number from 10 on in words for some numerals, and digits otherwise.
        /// </summary>
        [Test]
        [Arguments(43600.76, "[$-27000409]m/d/yy h:mm AM/PM", "오/십오/십구 육:십사 PM")]
        [Arguments(43831.45, "[$-02000409]d\"|\"dd\"|\"m\"|\"mm\"|\"yy\"|\"yyyy\"|\"e\"|\"g", "١|٠١|١|٠١|٢٠|٢٠٢٠|٢٠٢٠|")]
        [Arguments(43831.45, "[$-1B000409]d\"|\"dd\"|\"m\"|\"mm\"|\"yy\"|\"yyyy\"|\"e\"|\"g", "一|〇一|一|〇一|二十|二〇二〇|二〇二〇|")]
        [Arguments(43831.45, "[$-1C000409]d\"|\"dd\"|\"m\"|\"mm\"|\"yy\"|\"yyyy\"|\"e\"|\"g", "壱|〇壱|壱|〇壱|弐拾|弐〇弐〇|弐〇弐〇|")]
        [Arguments(43831.45, "[$-1D000409]d\"|\"dd\"|\"m\"|\"mm\"|\"yy\"|\"yyyy\"|\"e\"|\"g", "１|０１|１|０１|２０|２０２０|２０２０|")]
        [Arguments(43831.45, "[$-1E000409]d\"|\"dd\"|\"m\"|\"mm\"|\"yy\"|\"yyyy\"|\"e\"|\"g", "一|○一|一|○一|二十|二○二○|二○二○|")]
        [Arguments(43600.76, "[$-1B000409]h\"|\"hh\"|\"mm\"|\"ss\"|\"ss.00\"|\"s.000", "十八|十八|十四|二十四|二十四.〇〇|二十四.〇〇〇")]
        [Arguments(10.4231, "[$-1B000409]h\"|\"hh\"|\"mm\"|\"ss\"|\"ss.00\"|\"s.000", "十|十|〇九|十五|十五.八四|十五.八四〇")]
        [Arguments(408.49, "[$x-sysdate]d", "x十一")]
        [Arguments(45000.75, "[$-ru,RU,]d mmmm", "壱拾伍 Март")]
        [Arguments(43600.76, "[$-1B000411]mmmm", "5月")]
        [Arguments(45000.75, "[$-ko-kp,1B00]mmmm\"|\"d", "3월|十五")]
        [Arguments(45000.75, "[$-ko-kp,5]b2mmmm", "3월")]
        [Arguments(45000.75, "[$-ko-kp,5]mmm\"|\"mmmm\"|\"ddd\"|\"dddd\"|\"d", "3|3월|수|수요일|15")]
        [Arguments(43600.76, "[$-1B070409]yy\"|\"yyyy", "十九|二五六二")]
        [Arguments(43600.76, "[$-1D070409]yy", "６２")]
        [Arguments(43600.76, "[DBNum1][$-50411]yy\"|\"yyyy", "十九|四三五二")]
        [Arguments(43600.76, "yy[$-1B070409]\"|\"yy\"|\"yyyy", "十九|十九|二五六二")]
        public async Task DateCodesShowNumerals(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// An elapsed time shows words as General does. The zeros that pad it stay digits.
        /// </summary>
        [Test]
        [Arguments(1.0, "[$-1B000409][hhhh]", "〇〇二十四")]
        [Arguments(43600.76, "[$-1B000409][hhhh]", "百四万六千四百十八")]
        [Arguments(43600.76, "[$-1D000409][hhhh]", "百４万６千４百十８")]
        [Arguments(43600.76, "[$-1E000409][s].000", "三十七亿六千七百一十万五千六百六十四.○○○")]
        [Arguments(43600.76, "[$-22000409][mm]\"|\"ss.0", "陸仟貳佰柒拾捌萬伍仟零玖拾肆|貳拾肆.零")]
        [Arguments(43600.76, "[$-02000409][h]\"|\"mm", "١٠٤٦٤١٨|١٤")]
        [Arguments(1e+20, "[$-1E000409][h]", "二四○○○○○○○○兆")]
        [Arguments(11574074074.0741, "[$-1E000409][h]", "二千七百七十七亿七千七百七十七万七千七百七十七")]
        [Arguments(0.0, "[$-1E000409][h]", "○")]
        public async Task ElapsedTimeShowsNumerals(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// A defect of Excel: with numerals that have words, "bb" shows its two digits twice and drops the two characters before it.
        /// </summary>
        [Test]
        [Arguments(43600.76, "[$-1B000409]\"xyz\"bb", "x一九一九")]
        [Arguments(43600.76, "[$-1B000409]\"x\"bb", "一九一九")]
        [Arguments(43600.76, "[$-1B000409]bb", "一九一九")]
        [Arguments(43600.76, "[$-1B000409]d\"|\"bb", "十一九一九")]
        [Arguments(43600.76, "[$-1B000409]bbbb\"|\"bb", "二〇一一九一九")]
        [Arguments(43600.76, "[$-02000409]\"xyz\"bb", "xyz١٩")]
        [Arguments(43600.76, "[$-1B070409]\"abc\"bb\"|\"yy", "a六二六二|十九")]
        public async Task BuddhistYearWithTwoDigitsAppearsTwice(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        /// <summary>
        /// With x-gannen the first year of an era is the digit one, not 元, where date codes show words.
        /// </summary>
        [Test]
        [Arguments(43586.0, "[$-ja-JP-x-gannen,1B00]ggee", "令一")]
        [Arguments(43586.0, "[$-ja-JP-x-gannen,1D03]ggee", "令元")]
        [Arguments(43586.0, "[$-ja-JP-x-gannen,1403]ggee", "令元")]
        [Arguments(43586.0, "[$-ja-JP-x-gannen,9B03]ggee", "令一")]
        [Arguments(43586.0, "[$-ja-JP-x-gannen,1B03]ggge\"年\"", "令和一年")]
        [Arguments(43586.0, "[$-ja-JP-x-gannen,1C03]ggge", "令和壱")]
        public async Task FirstYearNameIsADigitWithDateWords(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
