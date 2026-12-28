using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// The expected values were recorded with Excel 16. Where Excel shows #####, the library shows the number.

namespace ExcelNumberFormat.Tests
{
    public class CalendarDateTests
    {
        // The Hebrew calendar 08. Excel has its years up to 2238 of the usual calendar in a table and repeats them after it, with 29 February in each fourth year.
        // It shows no name of a month from the year 8263 on, and none in the Hebrew language in the years 6000, 7000 and 8000
        [Test]
        [Arguments(123705.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "5998|12|29|Elul")]
        [Arguments(123706.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "5999|1|1|Tishrei")]
        [Arguments(123765.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "5999|3|1|Kislev")]
        [Arguments(123818.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "5999|4|25|Tevet")]
        [Arguments(123819.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "5999|5|1|Shvat")]
        [Arguments(124056.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "5999|13|1|Elul")]
        [Arguments(124085.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6000|1|1|Tishrei")]
        [Arguments(124540.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6001|4|12|Tevet")]
        [Arguments(124550.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6001|4|21|Tevet")]
        [Arguments(124439.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6001|1|1|Tishrei")]
        [Arguments(146157.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6060|6|13|Adar")]
        [Arguments(146158.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6060|6|15|Adar")]
        [Arguments(146463.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6061|4|24|Tevet")]
        [Arguments(146464.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6061|4|24|Tevet")]
        [Arguments(219207.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6260|6|4|Adar")]
        [Arguments(362578.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6653|1|4|Tishrei")]
        [Arguments(362640.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6653|3|7|Kislev")]
        [Arguments(362641.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "6653|3|8|Kislev")]
        [Arguments(500000.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "7029|3|23|Kislev")]
        [Arguments(608513.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "7326|5|16|Shvat")]
        [Arguments(855000.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "8001|3|16|Kislev")]
        [Arguments(950634.0, "[$-080409]yyyy\"|\"m\"|\"d\"|\"mmmm", "8262|13|29|Elul")]
        [Arguments(950635.0, "[$-080409]yyyy m/d", "8263 1/1")]
        [Arguments(2866000.0, "[$-080409]yyyy m/d", "13507 2/17")]
        [Arguments(2958465.0, "[$-080409]yyyy m/d", "13760 4/22")]
        [Arguments(950634.0, "[$-080409]mmmm", "Elul")]
        [Arguments(950635.0, "[$-080409]mmmm", "950635")]
        [Arguments(2958465.0, "[$-080409]mmmm", "2958465")]
        [Arguments(124084.0, "[$-080409]mmmm", "Elul")]
        [Arguments(124085.0, "[$-080409]mmmm", "Tishrei")]
        [Arguments(124438.0, "[$-080409]mmmm", "Elul")]
        [Arguments(124439.0, "[$-080409]mmmm", "Tishrei")]
        [Arguments(950634.0, "[$-080409]mmm", "Elul")]
        [Arguments(950635.0, "[$-080409]mmm", "950635")]
        [Arguments(2958465.0, "[$-080409]mmm", "2958465")]
        [Arguments(950634.0, "[$-080000]mmmm", "")]
        [Arguments(950635.0, "[$-080000]mmmm", "January")]
        [Arguments(2958465.0, "[$-080000]mmmm", "April")]
        [Arguments(124084.0, "[$-08040D]d mmmm yyyy", "29 אלול 5999")]
        [Arguments(124085.0, "[$-08040D]d mmmm yyyy", "124085")]
        [Arguments(124438.0, "[$-08040D]d mmmm yyyy", "124438")]
        [Arguments(124439.0, "[$-08040D]d mmmm yyyy", "1 תשרי 6001")]
        [Arguments(124084.0, "[$-he-IL,8]mmm", "אלול")]
        [Arguments(124085.0, "[$-he-IL,8]mmm", "124085")]
        [Arguments(124438.0, "[$-he-IL,8]mmm", "124438")]
        [Arguments(124439.0, "[$-he-IL,8]mmm", "תשרי")]
        [Arguments(124084.0, "[$-080401]mmmm", "אלול")]
        [Arguments(124085.0, "[$-080401]mmmm", "תשרי")]
        [Arguments(124438.0, "[$-080401]mmmm", "אלול")]
        [Arguments(124439.0, "[$-080401]mmmm", "תשרי")]
        [Arguments(124084.0, "[$-08040D]yyyy m/d", "5999 13/29")]
        [Arguments(124085.0, "[$-08040D]yyyy m/d", "6000 1/1")]
        [Arguments(124438.0, "[$-08040D]yyyy m/d", "6000 12/29")]
        [Arguments(124439.0, "[$-08040D]yyyy m/d", "6001 1/1")]
        [Arguments(124084.0, "[$-08040D]dddd", "יום\u00A0שני")]
        [Arguments(124085.0, "[$-08040D]dddd", "יום\u00A0שלישי")]
        [Arguments(124438.0, "[$-08040D]dddd", "יום\u00A0שישי")]
        [Arguments(124439.0, "[$-08040D]dddd", "שבת")]
        public async Task HebrewCalendarRepeatsItsYears(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }
    }
}
