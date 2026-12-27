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
        [Arguments(43831.0, "[$-prs-AF,6]dddd\"|\"mmmm", "چهار شنبه|جمادى الأول")]
        [Arguments(43861.0, "[$-ar-DZ,6]dddd\"|\"mmmm", "الجمعة|جمادى الآخرة")]
        [Arguments(1.0, "[$-60000]ddd\"|\"mmmm", "الأحد|شعبان")]
        [Arguments(1.0, "[$-60000]mmm\"|\"ddd", "شعبان|الأحد")]
        [Arguments(2722366.0, "[$-170000]mmm\"|\"ddd", "محرم|الثلاثاء")]
        [Arguments(0.0, "[$-60409]ddd\"|\"mmmm", "AsSabt|Sha'ban")]
        [Arguments(2958465.0, "[$-60401]mmm\"|\"ddd", "ربيع الثاني|الجمعة")]
        public async Task HijriCalendarsOfALocaleCodeHaveTheirOwnNames(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
