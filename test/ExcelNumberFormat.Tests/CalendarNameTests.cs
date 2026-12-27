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
    }
}
