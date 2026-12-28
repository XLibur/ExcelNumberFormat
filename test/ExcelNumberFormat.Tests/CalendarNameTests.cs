using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// The expected values were recorded with Excel 16.

namespace ExcelNumberFormat.Tests
{
    public class CalendarNameTests
    {
        // A language tag that ends with x-gannen shows the first year of a Japanese era as 元, for a year code after the era as "gg" or "ggg"
        [Test]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]ggge", "令和元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]ggge", "令和元")]
        [Arguments(43585.0, "[$-ja-JP-x-gannen]ggge", "平成31")]
        [Arguments(43831.0, "[$-ja-JP-x-gannen]ggge", "令和2")]
        [Arguments(32516.0, "[$-ja-JP-x-gannen]ggge", "平成元")]
        [Arguments(4595.0, "[$-ja-JP-x-gannen]ggge", "大正元")]
        [Arguments(9856.0, "[$-ja-JP-x-gannen]ggge", "昭和元")]
        [Arguments(1.0, "[$-ja-JP-x-gannen]ggge", "明治33")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]ggge\"年\"m\"月\"d\"日\"", "令和元年5月15日")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]gggee\"年\"mm\"月\"", "令和元年05月")]
        [Arguments(43831.0, "[$-ja-JP-x-gannen]gggee\"年\"mm\"月\"", "令和02年01月")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]gge", "令元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]ge", "R1")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]e", "1")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]ee", "01")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]yyyy", "01")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]gggyy", "令和元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]e ggg", "1 令和")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]e ggg e", "1 令和 元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]ggg d e", "令和 15 元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]ggg\"x\"e", "令和x元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]g gg e", "R 令 元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]gg g e", "令 R 元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]g e", "R 1")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]ggge e", "令和元 元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]ggge;ggge", "令和元")]
        [Arguments(43600.0, "ggg[$-ja-JP-x-gannen]e", "令和元")]
        [Arguments(43600.0, "[$¥-ja-JP-x-gannen]ggge", "¥令和元")]
        [Arguments(43600.0, "[$-ja-x-gannen]ggge", "令和元")]
        [Arguments(43600.0, "[$-JA-JP-X-GANNEN]ggge", "令和元")]
        [Arguments(43600.0, "[$-en-US-x-gannen,3]ggge", "令和元")]
        [Arguments(43600.0, "[$-en-US-x-gannen]ggge", "2019")]
        [Arguments(43600.0, "[$-ja-JP-x-gannenx]ggge", "令和1")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,1]ggge", "2019")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,0]ggge", "令和元")]
        [Arguments(43600.0, "B1[$-ja-JP-x-gannen]ggge", "令和元")]
        [Arguments(43600.0, "[$-411]ggge", "令和1")]
        [Arguments(43600.0, "[$-30411]ggge", "令和1")]
        [Arguments(43600.0, "[$-ja-JP,3]ggge", "令和1")]
        public async Task GannenShowsTheFirstYearOfAnEraAsAName(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // After a "g" code, a "y" code shows the year of the Japanese era with two digits. A "b" code does not
        [Test]
        [Arguments(43600.0, "[$-411]gggyyyy", "令和01")]
        [Arguments(43585.0, "[$-411]ggg yyyy", "平成 31")]
        [Arguments(1.0, "[$-411]ggg yyyy", "明治 33")]
        [Arguments(43831.0, "[$-411]ggg yy", "令和 02")]
        [Arguments(43600.0, "[$-411]g yyyy", "R 01")]
        [Arguments(43600.0, "[$-411]gg yyyy e", "令 01 1")]
        [Arguments(43600.0, "[$-411]yyyy ggg", "2019 令和")]
        [Arguments(43600.0, "[$-411]e yyyy", "1 2019")]
        [Arguments(43600.0, "[$-411]yyyy g yyyy", "2019 R 01")]
        [Arguments(43600.0, "[$-411]g\"x\"yyyy", "Rx01")]
        [Arguments(43600.0, "[$-411]ggg d yyyy yy", "令和 15 01 01")]
        [Arguments(43600.0, "[$-ja]gggyyyy", "令和01")]
        [Arguments(43600.0, "[$-11]ggg yyyy", "令和 01")]
        [Arguments(43600.0, "ggg yyyy[$-411]", "令和 01")]
        [Arguments(43600.0, "yyyy[$-411]ggg yyyy", "2019令和 01")]
        [Arguments(43600.0, "yyyy ggg[$-30411] yyyy", "01 令和 01")]
        [Arguments(43600.0, "[$-411]ggg yyyy b", "令和 01 19")]
        [Arguments(43600.0, "[$-411]ggg bbbb", "令和 2019")]
        [Arguments(43600.0, "[$-30411]bb ggg bb yyyy", "19 令和 19 01")]
        [Arguments(43600.0, "[$-409]ggg yyyy", " 2019")]
        [Arguments(43600.0, "[$-10411]ggg yyyy", " 2019")]
        [Arguments(43600.0, "[$-7041E]g yyyy", " 2562")]
        [Arguments(2958465.0, "[$-411]yy g yy", "99 R 7981")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]gggyyyy", "令和元")]
        [Arguments(43831.0, "[$-ja-JP-x-gannen]gggyyyy", "令和02")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]g yyyy", "R 01")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]gg yyyy", "令 元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen]yyyy e ggg e yyyy", "2019 1 令和 元 元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen,3]yyyy ggg yyyy", "01 令和 元")]
        public async Task YearAfterAnEraIsTheYearOfTheJapaneseEra(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The calendars 06 and 17 show the names of the Hijri months. Each language has its own names, most have the same, and without a language that Excel knows they are Arabic
        [Test]
        [Arguments(43831.0, "[$-060401]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43861.0, "[$-060409]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|6|6|Jamada El Thaniah|Jamada El Thaniah|J|AlJumaa|AlJumaa||||1441")]
        [Arguments(44191.0, "[$-06040C]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1442|5|12|Jamada El Oula|Jamada El Oula|J|samedi|sam.||||1442")]
        [Arguments(43831.0, "[$-060429]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادی الاول|جمادی الاول|ج|چهارشنبه|چهارشنبه||||1441")]
        [Arguments(43861.0, "[$-060420]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|6|6|جمادى الثانی|جمادى الثانی|ج|جمعه|جمعه||||1441")]
        [Arguments(43831.0, "[$-060C01]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43861.0, "[$-060C01]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|6|6|جمادى الآخرة|جمادى الآخرة|ج|الجمعة|الجمعة||||1441")]
        [Arguments(43831.0, "[$-060000]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43831.0, "[$-060001]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43831.0, "[$-060FFF]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43831.0, "[$-060C00]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|Jamada El Oula|Jamada El Oula|J|AlArbia'a|AlArbia'a||||1441")]
        [Arguments(43831.0, "[$-060845]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|জুমাদা-আল-উলা|জুমাদা-আল-উলা|জ|বুধবার|বুধ.||||1441")]
        [Arguments(43831.0, "[$-060411]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|Jamada El Oula|Jamada El Oula|J|AlArbia'a|AlArbia'a||||1441")]
        [Arguments(43831.0, "[$-170401]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43861.0, "[$-170409]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|6|6|Jamada El Thaniah|Jamada El Thaniah|J|AlJumaa|AlJumaa||||1441")]
        [Arguments(43831.0, "[$-17040C]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|Jamada El Oula|Jamada El Oula|J|Mercredi|Mercredi||||1441")]
        [Arguments(43831.0, "[$-170429]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|چهار شنبه|چهار شنبه||||1441")]
        [Arguments(43831.0, "[$-170000]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43831.0, "[$-170463]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|جمادى الأولى|جمادى الأولى|ج|الأربعاء|الأربعاء||||1441")]
        [Arguments(43831.0, "[$-170420]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|5|6|Jamada El Oula|Jamada El Oula|J|AlArbia'a|AlArbia'a||||1441")]
        [Arguments(43831.0, "[$-06003F]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "5|Мамыр|Мам|Сәрсенбі|Сәр|М")]
        [Arguments(44191.0, "[$-06041F]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "5|Cemaziyelevvel|Cemaziyelevvel|Cumartesi|Cmt|C")]
        [Arguments(43861.0, "[$-063009]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "6|Jamadil Akhir|Jak|Friday|Fri|J")]
        [Arguments(43831.0, "[$-060014]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "5|جمادى الأولى|جمادى الأولى|الأربعاء|الأربعاء|ج")]
        [Arguments(43831.0, "[$-060400]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "5|Jamada El Oula|Jamada El Oula|AlArbia'a|AlArbia'a|J")]
        [Arguments(43831.0, "[$-061000]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "5|جمادى الأولى|جمادى الأولى|الأربعاء|الأربعاء|ج")]
        [Arguments(43861.0, "[$-ar-SA,6]dddd\"|\"mmmm", "الجمعة|جمادى الثانية")]
        [Arguments(43831.0, "[$-fr-FR,6]dddd\"|\"mmmm", "mercredi|Jamada El Oula")]
        [Arguments(43831.0, "[$-fr-FR,17]dddd\"|\"mmmm", "Mercredi|Jamada El Oula")]
        [Arguments(43831.0, "[$-zz,6]dddd\"|\"mmmm", "الأربعاء|جمادى الأولى")]
        [Arguments(43831.0, "[$-aa,6]dddd\"|\"mmmm", "AlArbia'a|Jamada El Oula")]
        [Arguments(1.0, "[$-60000]ddd\"|\"mmmm", "الأحد|شعبان")]
        [Arguments(1.0, "[$-60000]mmm\"|\"ddd", "شعبان|الأحد")]
        [Arguments(2722366.0, "[$-170000]mmm\"|\"ddd", "محرم|الثلاثاء")]
        [Arguments(0.0, "[$-60409]ddd\"|\"mmmm", "AsSabt|Sha'ban")]
        [Arguments(2958465.0, "[$-60401]mmm\"|\"ddd", "ربيع الثاني|الجمعة")]
        public async Task HijriCalendarsOfALocaleCodeHaveTheirOwnNames(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // After B2 the names of the months are those of the Hijri calendar in Arabic. A weekday before any other date code is the real weekday, where 1 January 1900 is a Monday. After a number or a time it is the weekday of Excel. After the name of a weekday, mmmm and mmmmm show that name. After the name of a month, a weekday shows the name of the weekday with the number of the month, and Saturday from the month 7 on
        [Test]
        [Arguments(43831.3, "B2d mmmm yyyy", "6 جمادى الأولى 1441")]
        [Arguments(43831.3, "B2dddd, d mmmm yyyy", "الأربعاء, 6 الأربعاء 1441")]
        [Arguments(1.0, "B2ddd", "الإثنين")]
        [Arguments(1.0, "B2d\"|\"ddd", "29|الأحد")]
        [Arguments(59.0, "B2aaaa", "الأربعاء")]
        [Arguments(59.0, "B2m\"|\"ddd", "10|الثلاثاء")]
        [Arguments(0.0, "B2dddd", "الإثنين")]
        [Arguments(0.5, "B2d\"|\"ddd", "29|السبت")]
        [Arguments(61.0, "B2ddd\"|\"d", "الخميس|29")]
        [Arguments(1.0, "B2\"x\"ddd", "xالإثنين")]
        [Arguments(1.0, "B2h\"|\"ddd", "0|الأحد")]
        [Arguments(2.0, "B2mmmm", "رمضان")]
        [Arguments(62.0, "B2mmm", "ذو القعدة")]
        [Arguments(43861.0, "B2mmmmm", "ج")]
        [Arguments(43831.3, "B2mmmm\"|\"dddd", "جمادى الأولى|الخميس")]
        [Arguments(43861.0, "B2mmmm\"|\"dddd", "جمادى الثانية|الجمعة")]
        [Arguments(45000.0, "B2mmmm\"|\"dddd", "شعبان|السبت")]
        [Arguments(43681.0, "B2mmmm\"|\"dddd\"|\"m\"|\"d", "ذو الحجة|السبت|12|3")]
        [Arguments(44071.0, "B2mmmm\"|\"dddd\"|\"m\"|\"d", "محرم|الأحد|1|10")]
        [Arguments(1.0, "B2dddd\"|\"mmmm", "الإثنين|الإثنين")]
        [Arguments(1.0, "B2dddd\"|\"mmm", "الإثنين|شعبان")]
        [Arguments(43831.3, "B2ddd\"|\"mmmm", "الأربعاء|الأربعاء")]
        [Arguments(1.0, "B2aaaa\"|\"mmm", "الإثنين|شعبان")]
        [Arguments(1.0, "B2dddd\"|\"mmmm\"|\"mmm\"|\"mmmmm", "الإثنين|الإثنين|شعبان|ش")]
        [Arguments(1.0, "B2dddd\"|\"mmmmm", "الإثنين|الإثنين")]
        [Arguments(1.0, "B2d\"|\"mmmm\"|\"dddd", "29|شعبان|الأحد")]
        [Arguments(1.0, "B2d\"|\"dddd\"|\"mmmm", "29|الأحد|شعبان")]
        [Arguments(1.0, "B2d\"|\"mmm\"|\"ddd\"|\"mmm", "29|شعبان|السبت|شعبان")]
        [Arguments(43831.3, "B2mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmm\"|\"mmm", "جمادى الأولى|جمادى الأولى|الخميس|الخميس|جمادى الأولى|جمادى الأولى")]
        [Arguments(1.0, "B2ddd\"|\"mmmm\"|\"mmm\"|\"ddd\"|\"mmmm\"|\"mmmmm", "الإثنين|الإثنين|شعبان|السبت|شعبان|ش")]
        [Arguments(1.0, "B2d\"|\"ddd\"|\"mmm\"|\"ddd\"|\"mmmm", "29|الأحد|شعبان|السبت|شعبان")]
        [Arguments(1.0, "B2g\"|\"ddd", "|الأحد")]
        [Arguments(0.5, "B2AM/PM\"|\"ddd", "PM|السبت")]
        [Arguments(1.0, "B2[h]\"|\"ddd", "24|الإثنين")]
        [Arguments(30.0, "B2[m]\"|\"ddd", "43200|الثلاثاء")]
        [Arguments(1.0, "B2e\"|\"ddd", "1317|الأحد")]
        [Arguments(1.0, "B2g\"|\"mmm\"|\"ddd", "|شعبان|السبت")]
        [Arguments(1.0, "B2g\"|\"mmmm\"|\"ddd", "|شعبان|الأحد")]
        [Arguments(1.0, "B2ddd;ddd", "الإثنين")]
        [Arguments(1.0, "B2[Red]ddd", "الإثنين")]
        [Arguments(43831.0, "B2d-mmm-yy", "6-جمادى الأولى-41")]
        [Arguments(1.0, "B2mmmmmm\"|\"ddd", "شعبان|السبت")]
        [Arguments(1.0, "B2ddddd\"|\"mmmm", "الإثنين|الإثنين")]
        [Arguments(1.0, "[Red]B2ddd\"|\"mmmm", "الإثنين|الإثنين")]
        public async Task B2ShowsArabicNames(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel shows ##### from the Hijri year 9000 on, which starts on the day 2722366, only for the real weekday, which a locale code with a language and a code before the weekday do not show
        [Test]
        [Arguments(2722366.0, "B2d\"|\"ddd", "1|الثلاثاء")]
        [Arguments(2958465.0, "B2mmm\"|\"ddd", "ربيع الثاني|الأربعاء")]
        [Arguments(2722366.0, "B2ddd\"|\"mmmm", "2722366")]
        [Arguments(2722365.0, "B2ddd\"|\"mmmm", "الإثنين|الإثنين")]
        [Arguments(2722366.0, "B2mmmm", "محرم")]
        [Arguments(2958465.0, "B2d\"|\"mmmm\"|\"dddd", "3|ربيع الثاني|الجمعة")]
        [Arguments(2722366.5, "B2mmmm\"|\"d\"|\"dddd", "محرم|1|الأحد")]
        [Arguments(2722366.0, "B2[$-409]ddd\"|\"mmmm", "AthThulatha|Muharram")]
        [Arguments(2958465.0, "B2[$€]mmmm\"|\"ddd", "€ربيع الثاني|الأربعاء")]
        [Arguments(2722366.0, "B2[$€]ddd\"|\"mmmm", "2722366")]
        public async Task B2HasNoRealWeekdayFromTheYear9000(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // A locale code with a language that Excel knows, anywhere in the section, shows the names of the language in the calendar 06 and the weekday of Excel. Only mmm stays Arabic, and after it so do the other names
        [Test]
        [Arguments(1.0, "B2[$-409]ddd\"|\"mmmm", "AlAhad|Sha'ban")]
        [Arguments(1.0, "B2[$-409]mmmm\"|\"ddd", "Sha'ban|AlAhad")]
        [Arguments(1.0, "B2[$-0409]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "8|Sha'ban|شعبان|السبت|السبت|ش")]
        [Arguments(43831.0, "B2[$-040C]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "5|Jamada El Oula|جمادى الأولى|الخميس|الخميس|ج")]
        [Arguments(43831.0, "B2[$-040C]dddd\"|\"mmmm", "mercredi|Jamada El Oula")]
        [Arguments(43861.0, "B2[$-0429]mmmm\"|\"dddd", "جمادی الثانی|جمعه")]
        [Arguments(1.0, "B2[$-0401]dddd\"|\"mmmm", "الأحد|شعبان")]
        [Arguments(1.0, "B2[$-401]mmm\"|\"ddd", "شعبان|السبت")]
        [Arguments(1.0, "B2[$€]ddd\"|\"mmmm", "€الإثنين|الإثنين")]
        [Arguments(1.0, "B2[$€]mmmm\"|\"ddd", "€شعبان|السبت")]
        [Arguments(1.0, "B2[$€]d\"|\"ddd", "€29|الأحد")]
        [Arguments(1.0, "B2[$-0]ddd\"|\"mmmm", "الإثنين|الإثنين")]
        [Arguments(1.0, "B2[$-1]mmm\"|\"ddd", "شعبان|السبت")]
        [Arguments(1.0, "B2[$-FFF]ddd\"|\"mmmm", "الإثنين|الإثنين")]
        [Arguments(1.0, "B2[$-zz]ddd\"|\"mmmm", "الإثنين|الإثنين")]
        [Arguments(1.0, "B2ddd\"|\"mmmm[$-409]", "AlAhad|Sha'ban")]
        [Arguments(1.0, "B2mmm\"|\"ddd[$-409]", "شعبان|السبت")]
        [Arguments(1.0, "B2ddd[$-409]\"|\"mmmm", "AlAhad|Sha'ban")]
        [Arguments(1.0, "B2[$-1000000]ddd\"|\"mmmm", "الإثنين|الإثنين")]
        [Arguments(1.0, "B2[$-60000]ddd\"|\"mmmm", "الأحد|شعبان")]
        [Arguments(1.0, "B2[$-60000]mmm\"|\"ddd", "شعبان|السبت")]
        [Arguments(43831.0, "B2[$-170000]mmm\"|\"ddd", "جمادى الأولى|الخميس")]
        [Arguments(1.0, "B2[$-409][Red]ddd\"|\"mmmm", "AlAhad|Sha'ban")]
        [Arguments(1.0, "B2[$-ar-SA]dddd\"|\"mmmm", "الأحد|شعبان")]
        [Arguments(43831.0, "B2[$-fr-FR]dddd\"|\"mmmm", "mercredi|Jamada El Oula")]
        [Arguments(43831.0, "B2[$-0C00]dddd\"|\"mmmm", "AlArbia'a|Jamada El Oula")]
        [Arguments(43831.0, "B2[$-0411]mmmm\"|\"dddd", "Jamada El Oula|AlArbia'a")]
        public async Task B2WithALocaleCodeShowsTheNamesOfTheLanguage(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // In the 1904 date system the weekday of Excel is the real weekday
        [Test]
        [Arguments(0.0, "B2ddd", "الجمعة")]
        [Arguments(1.0, "B2d\"|\"ddd", "14|السبت")]
        [Arguments(60.0, "B2ddd", "الثلاثاء")]
        [Arguments(43831.0, "B2mmmm\"|\"dddd", "جمادى الثانية|الجمعة")]
        [Arguments(30.0, "B2dddd\"|\"mmmm", "الأحد|الأحد")]
        [Arguments(59.0, "B2d\"|\"m\"|\"yyyy\"|\"ddd", "13|12|1321|الإثنين")]
        public async Task B2ShowsArabicNamesIn1904(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: true);
        }

        // The calendar 17 is the Um Al Qura calendar in the Hijri years 1318 to 1450, where its months start on other days than those of the calendar 06. Outside these years both show the same date
        [Test]
        [Arguments(149.0, "[$-170409]yyyy\"|\"m\"|\"d", "1318|1|29")]
        [Arguments(150.0, "[$-170409]yyyy\"|\"m\"|\"d", "1318|2|1")]
        [Arguments(121.0, "[$-170409]yyyy\"|\"m\"|\"d", "1318|1|1")]
        [Arguments(62.0, "[$-170409]yyyy\"|\"m\"|\"d", "1317|11|1")]
        [Arguments(43891.0, "[$-170409]yyyy\"|\"m\"|\"d", "1441|7|6")]
        [Arguments(47251.0, "[$-170409]yyyy\"|\"m\"|\"d", "1450|12|29")]
        [Arguments(47252.0, "[$-170409]yyyy\"|\"m\"|\"d", "1451|1|1")]
        [Arguments(30000.0, "[$-170409]yyyy\"|\"m\"|\"d", "1402|4|24")]
        [Arguments(1.0, "[$-170409]yyyy\"|\"m\"|\"d", "1317|8|29")]
        [Arguments(59.0, "[$-170409]yyyy\"|\"m\"|\"d", "1317|10|28")]
        [Arguments(2958465.0, "[$-170409]yyyy\"|\"m\"|\"d", "9666|4|3")]
        [Arguments(47854.0, "[$-170409]yyyy\"|\"m\"|\"d", "1452|9|13")]
        [Arguments(64523.0, "[$-170409]yyyy\"|\"m\"|\"d", "1499|9|27")]
        [Arguments(150.0, "[$-060409]yyyy\"|\"m\"|\"d", "1318|1|30")]
        [Arguments(43891.0, "[$-170401]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|7|6|رجب|رجب|ر|الأحد|الأحد||||1441")]
        [Arguments(43891.0, "[$-060401]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1441|7|7|رجب|رجب|ر|الأحد|الأحد||||1441")]
        public async Task Calendar17IsUmAlQura(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The calendar 16 is the Persian calendar. It has real dates, so no day 0 and no 29 February 1900. Each language has its names of the months, and without a language that Excel knows the names are those of the culture for the number of the month
        [Test]
        [Arguments(0.0, "[$-160409]yyyy\"|\"m\"|\"d", "1278|10|11")]
        [Arguments(1.0, "[$-160409]yyyy\"|\"m\"|\"d", "1278|10|11")]
        [Arguments(59.0, "[$-160409]yyyy\"|\"m\"|\"d", "1278|12|9")]
        [Arguments(60.0, "[$-160409]yyyy\"|\"m\"|\"d", "60")]
        [Arguments(61.0, "[$-160409]yyyy\"|\"m\"|\"d", "1278|12|10")]
        [Arguments(80.0, "[$-160409]yyyy\"|\"m\"|\"d", "1278|12|29")]
        [Arguments(81.0, "[$-160409]yyyy\"|\"m\"|\"d", "1279|1|1")]
        [Arguments(445.0, "[$-160409]yyyy\"|\"m\"|\"d", "1279|12|29")]
        [Arguments(446.0, "[$-160409]yyyy\"|\"m\"|\"d", "1280|1|1")]
        [Arguments(2958465.0, "[$-160409]yyyy\"|\"m\"|\"d", "9378|10|13")]
        [Arguments(43831.0, "[$-160409]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1398|10|11|Day|Day|D|Chahārshanbeh|Chahārshanbeh||||1398")]
        [Arguments(43831.0, "[$-160401]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1398|10|11|دی|دی|د|چهارشنبه|چهارشنبه||||1398")]
        [Arguments(43831.0, "[$-16040C]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1398|10|11|déy|déy|d|Chaharchanbé|Chaharchanbé||||1398")]
        [Arguments(43831.0, "[$-160000]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1398|10|11|October|Oct|O|Wednesday|Wed||||1398")]
        [Arguments(43921.0, "[$-160429]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "1|فروردین|فروردین|سه شنبه|سه شنبه|ف")]
        [Arguments(43981.0, "[$-16042C]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "3|Xürdad|Xür|Şənbə|Ş|X")]
        [Arguments(43981.0, "[$-160463]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "3|غبرګولی|غبرګولی|شنبه|شنبه|غ")]
        [Arguments(43981.0, "[$-16048C]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "3|جوزا|جوزا|شنبه|شنبه|ج")]
        [Arguments(43981.0, "[$-160001]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "3|March|Mar|Saturday|Sat|M")]
        public async Task Calendar16IsThePersianCalendar(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The calendar 10 is the Saka calendar. Its year starts on 22 March, or on 21 March in a leap year, and is 78 years behind. It has real dates, and names of the months as the Persian calendar has
        [Test]
        [Arguments(0.0, "[$-100409]yyyy\"|\"m\"|\"d", "1821|10|11")]
        [Arguments(59.0, "[$-100409]yyyy\"|\"m\"|\"d", "1821|12|9")]
        [Arguments(60.0, "[$-100409]yyyy\"|\"m\"|\"d", "60")]
        [Arguments(61.0, "[$-100409]yyyy\"|\"m\"|\"d", "1821|12|10")]
        [Arguments(81.0, "[$-100409]yyyy\"|\"m\"|\"d", "1821|12|30")]
        [Arguments(82.0, "[$-100409]yyyy\"|\"m\"|\"d", "1822|1|1")]
        [Arguments(111.0, "[$-100409]yyyy\"|\"m\"|\"d", "1822|1|30")]
        [Arguments(112.0, "[$-100409]yyyy\"|\"m\"|\"d", "1822|2|1")]
        [Arguments(446.0, "[$-100409]yyyy\"|\"m\"|\"d", "1822|12|30")]
        [Arguments(447.0, "[$-100409]yyyy\"|\"m\"|\"d", "1823|1|1")]
        [Arguments(52707.0, "[$-100409]yyyy\"|\"m\"|\"d", "1966|1|31")]
        [Arguments(2958465.0, "[$-100409]yyyy\"|\"m\"|\"d", "9921|10|10")]
        [Arguments(43831.0, "[$-100409]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1941|10|11|Pausa|Pausa|P|Budhavara|Budh||||1941")]
        [Arguments(43831.0, "[$-100401]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1941|10|11|पौसा|पौसा|प|बुधवार|बुधवार||||1941")]
        [Arguments(43831.0, "[$-100000]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "1941|10|11|October|Oct|O|Wednesday|Wed||||1941")]
        [Arguments(43921.0, "[$-100439]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "1|चैत्र|चैत्र|मंगलवार|मंगलवार|च")]
        [Arguments(43981.0, "[$-100001]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "3|March|Mar|Saturday|Sat|M")]
        public async Task Calendar10IsTheSakaCalendar(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The calendar 08 is the Hebrew calendar. A leap year has 13 months, and the names after the month 6 move up in a common year. Five m codes show the whole name of a Hebrew month. Without a language that Excel knows the names are those of the culture for the number of the month, and the month 13 has none.
        // A locale that starts with x- is a tag without a language. Excel does not read it as a locale id, as it does y-409-409, whose third byte is 08
        [Test]
        [Arguments(0.0, "[$-080409]yyyy\"|\"m\"|\"d", "5660|5|1")]
        [Arguments(59.0, "[$-080409]yyyy\"|\"m\"|\"d", "5660|6|29")]
        [Arguments(60.0, "[$-080409]yyyy\"|\"m\"|\"d", "60")]
        [Arguments(61.0, "[$-080409]yyyy\"|\"m\"|\"d", "5660|6|30")]
        [Arguments(62.0, "[$-080409]yyyy\"|\"m\"|\"d", "5660|7|1")]
        [Arguments(267.0, "[$-080409]yyyy\"|\"m\"|\"d", "5660|13|29")]
        [Arguments(268.0, "[$-080409]yyyy\"|\"m\"|\"d", "5661|1|1")]
        [Arguments(622.0, "[$-080409]yyyy\"|\"m\"|\"d", "5661|12|29")]
        [Arguments(623.0, "[$-080409]yyyy\"|\"m\"|\"d", "5662|1|1")]
        [Arguments(123705.0, "[$-080409]yyyy\"|\"m\"|\"d", "5998|12|29")]
        [Arguments(43831.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "5780|4|4|Tevet|Tevet|Tevet|Yom Revi'i|Yom Revi'i||||5780")]
        [Arguments(43831.0, "[$-080401]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "5780|4|4|טבת|טבת|טבת|יום רביעי|ד||||5780")]
        [Arguments(43831.0, "[$-080000]yyyy\"|\"m\"|\"d\"|\"mmmm\"|\"mmm\"|\"mmmmm\"|\"dddd\"|\"ddd\"|\"g\"|\"gg\"|\"ggg\"|\"e", "5780|4|4|April|Apr|A|Wednesday|Wed||||5780")]
        [Arguments(44610.0, "[$-080409]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "6|AdarI|AdarI|Yom Shishi|Yom Shishi|AdarI")]
        [Arguments(44640.0, "[$-080409]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "7|AdarII|AdarII|Yom Rishon|Yom Rishon|AdarII")]
        [Arguments(44820.0, "[$-080409]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "13|Elul|Elul|Yom Shishi|Yom Shishi|Elul")]
        [Arguments(44640.0, "[$-08040D]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "7|אדר ב|אדר ב|יום ראשון|א|אדר ב")]
        [Arguments(44820.0, "[$-080000]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "13|||Friday|Fri|\0")]
        [Arguments(43891.0, "[$-080409]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "6|Adar|Adar|Yom Rishon|Yom Rishon|Adar")]
        [Arguments(43921.0, "[$-080409]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "7|Nisan|Nisan|Yom Shlishi|Yom Shlishi|Nisan")]
        [Arguments(44071.0, "[$-080409]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "12|Elul|Elul|Yom Shishi|Yom Shishi|Elul")]
        [Arguments(43891.0, "[$-08040D]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "6|אדר|אדר|יום ראשון|א|אדר")]
        [Arguments(43921.0, "[$-080000]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "7|July|Jul|Tuesday|Tue|J")]
        [Arguments(43921.0, "[$-085C0A]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "7|AdarII|AdarII|Yom Shlishi|Yom Shlishi|AdarII")]
        [Arguments(44610.0, "[$-085C0A]m\"|\"mmmm\"|\"mmm\"|\"dddd\"|\"ddd\"|\"mmmmm", "6|Adar|Adar|Yom Shishi|Yom Shishi|Adar")]
        [Arguments(43831.0, "[$-x-409-409]yyyy\"|\"m\"|\"mmmm", "2020|1|January")]
        [Arguments(43831.0, "[$-y-409-409]yyyy\"|\"m\"|\"mmmm", "5780|4|April")]
        public async Task Calendar08IsTheHebrewCalendar(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The comma that ends the language of x-gannen is the first one after the dash. A comma in the symbol before the dash does not end it
        [Test]
        [Arguments(43600.0, "[$a,-ja-JP-x-gannen]ggge", "a,令和元")]
        [Arguments(43600.0, "[$a,b-ja-JP-x-gannen]ggge", "a,b令和元")]
        [Arguments(43600.0, "[$a-ja-JP-x-gannen]ggge", "a令和元")]
        public async Task GannenAppliesAfterASymbolWithAComma(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel shows the character 0 for five m codes in a month 13 without a name, and the codes after it follow
        [Test]
        [Arguments(44820.0, "[$-080000]mmmmm yyyy", "\0 5782")]
        [Arguments(44820.0, "[$-080000]mmmmm\"|\"yyyy\"|\"mmmmm\"|\"d", "\0|5782|\0|20")]
        [Arguments(44820.0, "[$-080000]yyyy mmmmm", "5782 \0")]
        public async Task MonthWithoutANameShowsTheCharacter0(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Excel has no date before 1900. A DateTime before the first day of the Saka or the Persian calendar still shows its time, as it does in the Hebrew calendar
        [Test]
        [Arguments("[$-80409]h:mm")]
        [Arguments("[$-100409]h:mm")]
        [Arguments("[$-160409]h:mm")]
        public async Task DateBeforeTheCalendarShowsItsTime(string format)
        {
            await Test(new System.DateTime(1, 1, 1, 13, 30, 0), format, "13:30");
        }

        // The last "x-" of a locale code starts its private part. A locale with one is a tag and no locale id. Recorded with Excel 16
        [Test]
        [Arguments(43600.0, "[$-ja-JP-x-a-x-gannen]ggge", "令和元")]
        [Arguments(43600.0, "[$-ja-x-gannen-x-gannen]ggge", "令和元")]
        [Arguments(43600.0, "[$-ja-JP-x-gannen-x-foo]ggge", "令和1")]
        [Arguments(43600.0, "[$-ja-JP-x-sysdate-x-gannen]ggge", "令和元")]
        [Arguments(43600.0, "[$-411-x-a]ggge", "2019")]
        [Arguments(43600.0, "[$-409-x-a]ggge", "2019")]
        [Arguments(43600.0, "[$-foo-x-1]ggge", "2019")]
        [Arguments(43600.0, "[$-411-x-foo-x-a]ggge", "2019")]
        [Arguments(43600.0, "[$-40411-x-411]d mmmm ggge yyyy", "15 May 2019 2019")]
        [Arguments(43600.0, "[$-7-x-30411]d mmmm ggge yyyy", "15 May 2019 2019")]
        [Arguments(43600.0, "[$-409-x-409]d mmmm ggge yyyy", "15 May 2019 2019")]
        [Arguments(43600.0, "[$-80409-x-foo]d mmmm ggge yyyy", "15 May 2019 2019")]
        public async Task PrivatePartStartsAtTheLastX(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // After an era, the y codes of the Japanese language show the year of the calendar with four digits, as "e" does, also in a calendar without eras. Recorded with Excel 16
        [Test]
        [Arguments(43600.0, "[$-ja,7]ggge yyyy", "2019 2019")]
        [Arguments(43600.0, "[$-70411]ggge yyyy", "2019 2019")]
        [Arguments(43600.0, "[$-ja,5]ggge yyyy", "2019 2019")]
        [Arguments(43831.3, "[$-70411]gyyyy", "2020")]
        [Arguments(43831.3, "[$-70411]ggyy", "2020")]
        [Arguments(43831.3, "[$-70411]gggy", "2020")]
        [Arguments(43831.3, "[$-50411]gyyyy", "2020")]
        [Arguments(43831.3, "[$-70411]gbbbb", "2563")]
        [Arguments(43831.3, "[$-70411]eyyyy", "20202563")]
        [Arguments(43831.3, "[$-70409]gyyyy", "2563")]
        [Arguments(43831.3, "ggg[$-70411]yyyy", "2020")]
        [Arguments(43831.3, "ggg[$-70409]yyyy", "2563")]
        [Arguments(43831.3, "yyyy\"|\"ggg[$-70411]\"|\"yyyy", "2020||2020")]
        [Arguments(43831.3, "[$-10411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2020|20|2020|2020||2020|2020|2020|20|2020|1")]
        [Arguments(43831.3, "[$-10011]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2020|20|2020|2020||2020|2020|2020|20|2020|1")]
        [Arguments(43831.3, "[$-20411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2020|20|2020|2020||2020|2020|2020|20|2020|1")]
        [Arguments(43831.3, "[$-50011]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "4353|53|2020|2020||2020|2020|2020|20|2020|1")]
        [Arguments(43831.3, "[$-60411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "1441|41|1441|1441||1441|1441|1441|41|1441|6")]
        [Arguments(43831.3, "[$-70011]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2563|63|2563|2020||2020|2020|2563|63|2020|1")]
        [Arguments(43831.3, "[$-80411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "5780|80|5780|5780||5780|5780|5780|80|5780|4")]
        [Arguments(43831.3, "[$-D0411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2020|20|2020|2020||2020|2020|2020|20|2020|1")]
        [Arguments(43831.3, "[$-100411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "1941|41|1941|1941||1941|1941|1941|41|1941|11")]
        [Arguments(43831.3, "[$-140411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2020|20|2020|2020||2020|2020|2020|20|2020|1")]
        [Arguments(43831.3, "[$-170411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "1441|41|1441|1441||1441|1441|1441|41|1441|6")]
        [Arguments(43831.3, "[$-870411]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2563|63|2563|2020||2020|2020|2563|63|2020|1")]
        [Arguments(43831.3, "[$-ja,87]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2563|63|2563|2020||2020|2020|2563|63|2020|1")]
        [Arguments(43831.3, "[$-D0409]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2020|20|2020|2020||2020|20|2020|20|2020|1")]
        [Arguments(43831.3, "[$-70409]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "2563|63|2563|2020||2563|63|2563|63|2020|1")]
        [Arguments(43831.3, "[$-50412]yyyy\"|\"yy\"|\"bbbb\"|\"e\"|\"g\"|\"yyyy\"|\"yy\"|\"bbbb\"|\"bb\"|\"e\"|\"d", "4353|53|2020|2020||4353|53|2020|20|2020|1")]
        [Arguments(43600.0, "B2[$-411]ggg yy", " 1440")]
        [Arguments(43600.0, "B2[$-411]yy ggg yy", "40  1440")]
        [Arguments(43600.0, "B2[$-409]ggg yy", " 40")]
        public async Task YearAfterAnEraInACalendarWithoutEras(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // x-genlower and x-genupper show the genitive name of a month, x-nomlower the usual one. Excel makes the other case by a shift of 32 code points, also for a letter where that gives another letter. Recorded with Excel 16
        [Test]
        [Arguments(43600.0, "[$-ru-x-genlower]mmmm", "мая")]
        [Arguments(43600.0, "[$-ru-x-genupper]d mmmm ggge", "15 Мая 2019")]
        [Arguments(43600.0, "[$-ru-x-nomlower]d mmmm ggge", "15 май 2019")]
        [Arguments(43600.0, "[$-ru-x-genupper]mmmm d", "Мая 15")]
        [Arguments(43600.0, "[$-uk-x-genupper]dmmmmm", "15Т")]
        [Arguments(43600.0, "d[$-ru-x-genlower]mmmm", "15мая")]
        [Arguments(43600.0, "[$-ru-x-GENupper]mmmm", "Мая")]
        [Arguments(43600.0, "[$-ru-ZZ-x-genupper]d mmmm mmm", "15 Мая май")]
        [Arguments(43586.0, "[$-ru-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "мая|май|м|1")]
        [Arguments(43586.0, "[$-ru-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Мая|май|М|1")]
        [Arguments(43586.0, "[$-ru-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "май|май|м|1")]
        [Arguments(43586.0, "[$-uk-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "травня|Тра|т|1")]
        [Arguments(43586.0, "[$-uk-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Травня|Тра|Т|1")]
        [Arguments(43586.0, "[$-uk-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Ѣравень|Тра|Ѣ|1")]
        [Arguments(43586.0, "[$-be-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "мая|май|м|1")]
        [Arguments(43586.0, "[$-be-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Мая|май|М|1")]
        [Arguments(43586.0, "[$-be-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ќай|май|ќ|1")]
        [Arguments(43586.0, "[$-lt-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "gegužės|geg.|g|1")]
        [Arguments(43586.0, "[$-lt-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Gegužės|geg.|G|1")]
        [Arguments(43586.0, "[$-lt-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "\u0087egužė|geg.|\u0087|1")]
        [Arguments(43586.0, "[$-tt-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Майның|май|М|1")]
        [Arguments(43586.0, "[$-tt-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ϼайның|май|ϼ|1")]
        [Arguments(43586.0, "[$-tt-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ќай|май|ќ|1")]
        [Arguments(43586.0, "[$-ug-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ماي|5-ئاي|م|1")]
        [Arguments(43586.0, "[$-ug-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "إاي|5-ئاي|إ|1")]
        [Arguments(43586.0, "[$-ug-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "٥اي|5-ئاي|٥|1")]
        [Arguments(43586.0, "[$-kn-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ಮೇನ|ಮೇ|ಮ|1")]
        [Arguments(43586.0, "[$-kn-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ಎೇನ|ಮೇ|ಎ|1")]
        [Arguments(43586.0, "[$-kn-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "೎ೇ|ಮೇ|೎|1")]
        [Arguments(43586.0, "[$-ru-md-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "мая|май|м|1")]
        [Arguments(43586.0, "[$-ru-md-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Мая|май|М|1")]
        [Arguments(43586.0, "[$-ru-md-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ќай|май|ќ|1")]
        [Arguments(43586.0, "[$-de-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Mai|Mai|M|1")]
        [Arguments(43586.0, "[$-de-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Mai|Mai|M|1")]
        [Arguments(43586.0, "[$-de-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Mai|Mai|M|1")]
        [Arguments(43586.0, "[$-pl-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "maj|maj|m|1")]
        [Arguments(43586.0, "[$-pl-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "maj|maj|m|1")]
        [Arguments(43586.0, "[$-pl-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "maj|maj|m|1")]
        [Arguments(43466.0, "[$-ca-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "de gener\tde febrer\tde març\td'abril\tde maig\tde juny\tde juliol\td'agost\tde setembre\td'octubre\tde novembre\tde desembre|gen.|d|1")]
        [Arguments(43497.0, "[$-ca-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "febrer|febr.|f|1")]
        [Arguments(43466.0, "[$-ca-es-x-genlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "gener|gen.|g|1")]
        [Arguments(43586.0, "[$-ru-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "мая|май|м|1")]
        [Arguments(43586.0, "[$-pl-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "maja|maj|m|1")]
        [Arguments(43586.0, "[$-de-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Mai|Mai|M|1")]
        [Arguments(43586.0, "[$-cs-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "května|V|k|1")]
        [Arguments(43586.0, "[$-ca-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "de maig|maig|d|1")]
        [Arguments(43586.0, "[$-ar-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "مايو|مايو|م|1")]
        [Arguments(43586.0, "[$-ar-eg-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "مايو|مايو|م|1")]
        [Arguments(43586.0, "[$-th-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "พฤษภาคม|พ.ค.|พ|1")]
        [Arguments(43586.0, "[$-fr-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "mai|mai|m|1")]
        [Arguments(43586.0, "[$-gl-x-genlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "maio|Maio|m|1")]
        [Arguments(43466.0, "[$-ca-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "De gener\tde febrer\tde març\td'abril\tde maig\tde juny\tde juliol\td'agost\tde setembre\td'octubre\tde novembre\tde desembre|gen.|D|1")]
        [Arguments(43497.0, "[$-ca-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "febrer|febr.|f|1")]
        [Arguments(43466.0, "[$-ca-es-x-genupper]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "gener|gen.|g|1")]
        [Arguments(43586.0, "[$-ru-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Мая|май|М|1")]
        [Arguments(43586.0, "[$-pl-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Maja|maj|M|1")]
        [Arguments(43586.0, "[$-de-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "-ai|Mai|-|1")]
        [Arguments(43586.0, "[$-cs-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Května|V|K|1")]
        [Arguments(43586.0, "[$-ca-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "De maig|maig|D|1")]
        [Arguments(43586.0, "[$-ar-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "مايو|مايو|م|1")]
        [Arguments(43586.0, "[$-ar-eg-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "إايو|مايو|إ|1")]
        [Arguments(43586.0, "[$-th-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "พฤษภาคม|พ.ค.|พ|1")]
        [Arguments(43586.0, "[$-fr-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Mai|mai|M|1")]
        [Arguments(43586.0, "[$-gl-x-genupper,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "Maio|Maio|M|1")]
        [Arguments(43466.0, "[$-ca-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "\u0087ener|gen.|\u0087|1")]
        [Arguments(43497.0, "[$-ca-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "febrer|febr.|f|1")]
        [Arguments(43466.0, "[$-ca-es-x-nomlower]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "gener|gen.|g|1")]
        [Arguments(43586.0, "[$-ru-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "май|май|м|1")]
        [Arguments(43586.0, "[$-pl-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "aj|maj||1")]
        [Arguments(43586.0, "[$-de-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "mai|Mai|m|1")]
        [Arguments(43586.0, "[$-cs-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "věten|V||1")]
        [Arguments(43586.0, "[$-ca-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "aig|maig||1")]
        [Arguments(43586.0, "[$-ar-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "مايو|مايو|م|1")]
        [Arguments(43586.0, "[$-ar-eg-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "٥ايو|مايو|٥|1")]
        [Arguments(43586.0, "[$-th-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "พฤษภาคม|พ.ค.|พ|1")]
        [Arguments(43586.0, "[$-fr-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "ai|mai||1")]
        [Arguments(43586.0, "[$-gl-x-nomlower,1]mmmm\"|\"mmm\"|\"mmmmm\"|\"d", "maio|Maio|m|1")]
        [Arguments(43497.0, "[$-ru-x-genupper,9]mmmm\"|\"mmmmm\"|\"mmm", "Février|F|févr.")]
        [Arguments(43497.0, "[$-ru-x-nomlower,9]mmmm\"|\"mmmmm\"|\"mmm", "\u0086évrier|\u0086|févr.")]
        [Arguments(43497.0, "[$-ar-x-genupper,9]mmmm\"|\"mmmmm\"|\"mmm", "Février|F|févr.")]
        [Arguments(43497.0, "[$-ar-x-nomlower,9]mmmm\"|\"mmmmm\"|\"mmm", "\u0086évrier|\u0086|févr.")]
        [Arguments(43497.0, "[$-ru-x-genupper,D]mmmm\"|\"mmmmm\"|\"mmm", "February|F|Feb")]
        [Arguments(43770.0, "B2[$-RU-x-genupper]d\"|\"mmmm\"|\"mmm\"|\"mmmmm", "4|Rabi' Awwal|ربيع الأول|ر")]
        [Arguments(43770.0, "[$-RU-x-genlower]B2mmmm", "ноября")]
        [Arguments(43770.0, "[$-ca-ES-valencia-x-genupper]mmmm;@", "novembre")]
        public async Task PrivatePartChangesTheCaseOfMonthNames(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // The ids and tags that Excel knows also have the names of a language in the calendars. An id such as 00AA is no language, though the tag aa is one. Recorded with Excel 16
        [Test]
        [Arguments(45700.5, "[$-6007F]mmmm mmm d dddd ddd", "Sha'ban Sha'ban 14 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-60471]mmmm mmm d dddd ddd", "Sha'ban Sha'ban 14 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-61400]mmmm mmm d dddd ddd", "Sha'ban Sha'ban 14 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-64C09]mmmm mmm d dddd ddd", "Syaaban Syb 14 Wednesday Wed")]
        [Arguments(45700.5, "[$-6F409]mmmm mmm d dddd ddd", "Sha'ban Sha'ban 14 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-6F866]mmmm mmm d dddd ddd", "Sha'ban Sha'ban 14 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-6F48C]mmmm mmm d dddd ddd", "شعبان شعبان 14 چهار شنبه چهار شنبه")]
        [Arguments(45700.5, "[$-6F892]mmmm mmm d dddd ddd", "شەعبان شەعبان 14 چوارشەممە چوارشەممە")]
        [Arguments(45700.5, "[$-80471]mmmm mmm d dddd ddd", "Shvat Shvat 14 Yom Revi'i Yom Revi'i")]
        [Arguments(45700.5, "[$-84C09]mmmm mmm d dddd ddd", "Shvat Shvat 14 Yom Revi'i Yom Revi'i")]
        [Arguments(45700.5, "[$-100471]mmmm mmm d dddd ddd", "Magha Magha 23 Budhavara Budh")]
        [Arguments(45700.5, "[$-104C09]mmmm mmm d dddd ddd", "Magha Magha 23 Budhavara Budh")]
        [Arguments(45700.5, "[$-160471]mmmm mmm d dddd ddd", "بهمن بهمن 24 چهارشنبه چهارشنبه")]
        [Arguments(45700.5, "[$-164C09]mmmm mmm d dddd ddd", "Bahmān Bahmān 24 Chahārshanbeh Chahārshanbeh")]
        [Arguments(45700.5, "[$-16F48C]mmmm mmm d dddd ddd", "دلو دلو 24 چهار شنبه چهار شنبه")]
        [Arguments(45700.5, "[$-170471]mmmm mmm d dddd ddd", "Sha'ban Sha'ban 13 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-17F892]mmmm mmm d dddd ddd", "شعبان شعبان 13 چهار شنبه چهار شنبه")]
        [Arguments(45700.5, "[$-140471]mmmm mmm d dddd ddd", "이월 이월 12 수요일 수")]
        [Arguments(45700.5, "[$-0471]mmmm mmm d dddd ddd h AM/PM", "February Feb 12 Wednesday Wed 12 PM")]
        [Arguments(45700.5, "[$-4C09]mmmm mmm d dddd ddd h AM/PM", "February Feb 12 Wednesday Wed 12 PM")]
        [Arguments(45700.5, "[$-F46B]mmmm mmm d dddd ddd h AM/PM", "Hatun puquy Hat 12 quyllurchaw quy 12 p.m.")]
        [Arguments(45700.5, "[$-F48C]mmmm mmm d dddd ddd h AM/PM", "فبروری دلو 12 چهار شنبه چهار شنبه 12 ب.ظ.")]
        [Arguments(45700.5, "[$-F492]mmmm mmm d dddd ddd h AM/PM", "شوبات شوبات 12 چوارشەممە چوارشەممە 12 د.ن")]
        [Arguments(45700.5, "[$-F501]mmmm mmm d dddd ddd h AM/PM", "[₣ĕьяμªґý !!!] ₣эБ 12 [Шěđлеśđαỳ !!!] Ẅëď 12 P̰̃M]")]
        [Arguments(45700.5, "[$-F5FE]mmmm mmm d dddd ddd h AM/PM", "2月 2 12 水曜日 水 12 午後")]
        [Arguments(45366.5, "[$-00AA]mmmm mmm dddd ddd AM/PM", "March Mar Friday Fri PM")]
        [Arguments(45366.5, "[$-00CA]mmmm mmm dddd ddd AM/PM", "March Mar Friday Fri PM")]
        [Arguments(45366.5, "[$-00DE]mmmm mmm dddd ddd AM/PM", "March Mar Friday Fri PM")]
        [Arguments(45366.5, "[$-400AA]mmmm mmm dddd ddd", "March Mar Friday Fri")]
        [Arguments(45366.5, "[$-400DE]mmmm mmm dddd ddd", "March Mar Friday Fri")]
        [Arguments(45700.5, "[$-bg,6]mmmm mmm yyyy d dddd ddd", "Sha'ban Sha'ban 1446 14 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-bg,8]mmmm mmm yyyy d dddd ddd", "Shvat Shvat 5785 14 Yom Revi'i Yom Revi'i")]
        [Arguments(45700.5, "[$-bg,10]mmmm mmm yyyy d dddd ddd", "Magha Magha 1946 23 Budhavara Budh")]
        [Arguments(45700.5, "[$-bg,16]mmmm mmm yyyy d dddd ddd", "بهمن بهمن 1403 24 چهارشنبه چهارشنبه")]
        [Arguments(45700.5, "[$-bg,17]mmmm mmm yyyy d dddd ddd", "Sha'ban Sha'ban 1446 13 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-bg-BG,6]mmmm mmm yyyy d dddd ddd", "Sha'ban Sha'ban 1446 14 AlArbia'a AlArbia'a")]
        [Arguments(45700.5, "[$-ar,8]mmmm mmm yyyy d dddd ddd", "שבט שבט 5785 14 יום\u00A0רביעי ד")]
        [Arguments(45700.5, "[$-ar-SA,10]mmmm mmm yyyy d dddd ddd", "माघ माघ 1946 23 बुधवार बुधवार")]
        [Arguments(45700.5, "[$-ar,16]mmmm mmm yyyy d dddd ddd", "بهمن بهمن 1403 24 چهارشنبه چهارشنبه")]
        [Arguments(45700.5, "[$-ar,6]mmmm mmm yyyy d dddd ddd", "شعبان شعبان 1446 14 الأربعاء الأربعاء")]
        public async Task CalendarNamesOfRareLocales(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
