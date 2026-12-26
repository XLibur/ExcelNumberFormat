using System;
using System.Globalization;
using System.Threading.Tasks;

namespace ExcelNumberFormat.Tests
{
    public class TryFormatTests
    {
        // Excel gives #VALUE! for TEXT with these formats, because it rejects them
        [Test]
        [Arguments(1E7, "[h] AM/PM", "10000000")]
        [Arguments(1E7, "0 [h]", "10000000")]
        public async Task ReportsAnInvalidFormat(double value, string formatString, string plain)
        {
            var format = new NumberFormat(formatString);

            var shown = format.TryFormat(value, CultureInfo.InvariantCulture, out var result);

            await Assert.That(shown).IsFalse();
            await Assert.That(result).IsEqualTo(plain);
            await Assert.That(result).IsEqualTo(format.Format(value, CultureInfo.InvariantCulture));
        }

        [Test]
        [Arguments(1234.5678, "#,##0.00", "1,234.57")]
        [Arguments(0.5, "0%", "50%")]
        [Arguments(0.5, "0 ?/?", "0 1/2")]
        [Arguments(1234.5, "General", "1234.5")]
        [Arguments(-1, ";;", "")]
        public async Task ReturnsTheFormattedTextOfAValidFormat(double value, string formatString, string expected)
        {
            var shown = new NumberFormat(formatString).TryFormat(value, CultureInfo.InvariantCulture, out var result);

            await Assert.That(shown).IsTrue();
            await Assert.That(result).IsEqualTo(expected);
        }

        // Excel shows ##### when the text is longer than 255 characters
        [Test]
        public async Task ReportsAValueThatExcelCannotShow()
        {
            var shown = new NumberFormat("# ?/?").TryFormat(1E+300, CultureInfo.InvariantCulture, out var result);

            await Assert.That(shown).IsFalse();
            await Assert.That(result).IsEqualTo(1E+300.ToString(CultureInfo.InvariantCulture));
        }

        [Test]
        public async Task EveryOverloadReportsAnInvalidFormat()
        {
            var format = new NumberFormat("[h] AM/PM");
            var culture = CultureInfo.InvariantCulture;

            await Assert.That(format.TryFormat((object)1, culture, out _)).IsFalse();
            await Assert.That(format.TryFormat(1f, culture, out _)).IsFalse();
            await Assert.That(format.TryFormat(1m, culture, out _)).IsFalse();
            await Assert.That(format.TryFormat(1L, culture, out _)).IsFalse();
            await Assert.That(format.TryFormat(1UL, culture, out _)).IsFalse();
            await Assert.That(format.TryFormat(DateTime.Today, culture, out _)).IsFalse();
            await Assert.That(format.TryFormat(TimeSpan.FromHours(1), culture, out _)).IsFalse();
        }

        [Test]
        public async Task EveryOverloadFormatsAValidFormat()
        {
            var format = new NumberFormat("0.0");
            var culture = CultureInfo.InvariantCulture;

            await Assert.That(format.TryFormat((object)1, culture, out var o)).IsTrue();
            await Assert.That(o).IsEqualTo("1.0");
            await Assert.That(format.TryFormat(1.5f, culture, out var f)).IsTrue();
            await Assert.That(f).IsEqualTo("1.5");
            await Assert.That(format.TryFormat(1.5m, culture, out var m)).IsTrue();
            await Assert.That(m).IsEqualTo("1.5");
            await Assert.That(format.TryFormat(2L, culture, out var l)).IsTrue();
            await Assert.That(l).IsEqualTo("2.0");
            await Assert.That(format.TryFormat(2UL, culture, out var u)).IsTrue();
            await Assert.That(u).IsEqualTo("2.0");

            var date = new NumberFormat("yyyy-mm-dd");
            await Assert.That(date.TryFormat(new DateTime(2020, 1, 2), culture, out var d)).IsTrue();
            await Assert.That(d).IsEqualTo("2020-01-02");

            var duration = new NumberFormat("[h]:mm");
            await Assert.That(duration.TryFormat(TimeSpan.FromMinutes(90), culture, out var t)).IsTrue();
            await Assert.That(t).IsEqualTo("1:30");
        }
    }
}
