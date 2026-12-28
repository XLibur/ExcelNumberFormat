using System;
using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

// The expected values were produced by Excel 16 with the same format strings.

namespace ExcelNumberFormat.Tests
{
    public class AmPmTests
    {
        private static readonly DateTime Morning = new DateTime(2020, 1, 1, 6, 0, 0);
        private static readonly DateTime Evening = new DateTime(2020, 1, 1, 18, 0, 0);

        [Test]
        public async Task TestLocaleCodeSelectsDesignators()
        {
            // https://github.com/andersnm/ExcelNumberFormat/issues/45
            await Test(Morning, "[$-405]h:mm AM/PM", "6:00 dop.");
            await Test(Evening, "[$-405]h:mm AM/PM", "6:00 odp.");
            await Test(Morning, "[$-405]h:mm am/pm", "6:00 dop.");
            await Test(Morning, "[$-411]h:mm AM/PM", "6:00 午前");
            await Test(Evening, "[$-411]h:mm AM/PM", "6:00 午後");
            await Test(Morning, "[$-804]h:mm AM/PM", "6:00 上午");
            await Test(Evening, "[$-804]h:mm AM/PM", "6:00 下午");
            await Test(Evening, "[$-409]h:mm AM/PM", "6:00 PM");
        }

        [Test]
        public async Task TestLocaleCodeAlsoAppliesToShortDesignator()
        {
            // Excel only keeps the letters of A/P when the format has no locale code
            await Test(Morning, "[$-405]h:mm A/P", "6:00 dop.");
            await Test(Evening, "[$-405]h:mm a/p", "6:00 odp.");
            await Test(Evening, "[$-409]h:mm A/P", "6:00 PM");
            await Test(Morning, "[$-407]h:mm a/p", "6:00 AM");
        }

        [Test]
        public async Task TestCultureSelectsDesignatorsWithoutLocaleCode()
        {
            var cs = new CultureInfo("cs-CZ");
            await Assert.That(Format(Morning, "h:mm AM/PM", cs)).IsEqualTo("6:00 " + cs.DateTimeFormat.AMDesignator);
            await Assert.That(Format(Evening, "h:mm AM/PM", cs)).IsEqualTo("6:00 " + cs.DateTimeFormat.PMDesignator);
            await Assert.That(Format(Evening, "h:mm A/P", cs)).IsEqualTo("6:00 P");
            await Assert.That(Format(Evening, "h:mm a/p", cs)).IsEqualTo("6:00 p");
        }

        [Test]
        public async Task TestLocaleCodeWinsOverCulture()
        {
            var cs = new CultureInfo("cs-CZ");
            await Assert.That(Format(Evening, "[$-409]h:mm AM/PM", cs)).IsEqualTo("6:00 PM");
            await Assert.That(Format(Evening, "[$-1010409]h:mm AM/PM", cs)).IsEqualTo("6:00 PM");
        }

        // After B1 or B2, a point before an AM/PM is a literal and not a number. Recorded with Excel 16
        [Test]
        [Arguments(43600.0, "B1.AM/PM", ".AM")]
        [Arguments(43600.76, "B1.AM/PM", ".PM")]
        [Arguments(43600.76, "B1..AM/PM", "..PM")]
        [Arguments(43600.76, "B1.AM/PM.", ".PM.")]
        [Arguments(43600.76, "B1.\"x\"AM/PM", ".xPM")]
        [Arguments(43600.76, "B1.,AM/PM", ".,PM")]
        [Arguments(43600.76, "B1.%AM/PM", ".%PM")]
        [Arguments(43600.76, "B1.AM/PM%", ".PM%")]
        [Arguments(43600.76, "B1.0AM/PM", ".0PM")]
        [Arguments(43600.0, "B1.AM/PMGeneral", ".AM0.499999803")]
        [Arguments(43600.76, "B1.AM/PMGeneral", ".PM24.49999998")]
        [Arguments(43600.76, "B1.GeneralAM/PM", ".24.49999998PM")]
        [Arguments(43600.76, "B1General.AM/PM", "24.49999998.PM")]
        [Arguments(43600.76, "B1-.AM/PM", "-.PM")]
        [Arguments(43600.76, "B1.AM/PM.0", ".PM.0")]
        [Arguments(43600.76, "B1.AM/PM:", ".PM:")]
        [Arguments(43600.76, "B1.A/P", ".P")]
        [Arguments(43600.76, "B2.AM/PM", ".PM")]
        [Arguments(43600.76, "B2.A/PGeneral", ".P24.49999998")]
        [Arguments(43600.76, "B1[$-404].AM/PM", ".下午")]
        [Arguments(43600.76, "[$-409]B1.AM/PM", ".PM")]
        [Arguments(43600.76, "B1[Red].AM/PMGeneral", ".PM24.49999998")]
        [Arguments(43600.76, "B1.AM/PM;0", ".PM")]
        [Arguments(43600.76, "0;B1.AM/PM", "43601")]
        [Arguments(43600.76, ".AM/PM", "43601.PM")]
        [Arguments(43600.76, "B1/AM/PM", "/PM")]
        public async Task PointBeforeAmPmAfterACalendarPrefix(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Recorded with Excel 16, which takes these as a section for text
        [Test]
        [Arguments("B1.AM/PM@", ".AMtxt")]
        [Arguments("B1.@AM/PM", ".txtAM")]
        [Arguments("B2/AM/PM@", "/AMtxt")]
        [Arguments("B1:.AM/PM@", ":.AMtxt")]
        [Arguments("B1.A/P@", ".Atxt")]
        [Arguments("0;0;0;B1.AM/PM", ".AM")]
        public async Task PointBeforeAmPmInASectionForText(string format, string expected)
        {
            await Assert.That(Format("txt", format, CultureInfo.InvariantCulture)).IsEqualTo(expected);
        }
    }
}
