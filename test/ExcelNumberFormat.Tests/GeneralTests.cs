using System.Globalization;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    /// <summary>
    /// How General shows a number: fitted into 11 characters, not counting the sign. Every expected value is the cell text in
    /// Excel 16.0, 1904 date system, which agrees with TEXT() in every row.
    /// </summary>
    public class GeneralTests
    {
        [Test]
        [Arguments(2.89351851851852E-05, "2.89352E-05")]
        [Arguments(-2.89351851851852E-05, "-2.89352E-05")]
        [Arguments(0.123456789012345, "0.123456789")]
        [Arguments(3.14159265358979, "3.141592654")]
        [Arguments(0.000123456789, "0.000123457")]
        [Arguments(-0.000123456789, "-0.000123457")]
        [Arguments(123456789012.0, "1.23457E+11")]
        [Arguments(100000000000.0, "1E+11")]
        [Arguments(99999999999.5, "1E+11")]
        [Arguments(99999999999.4, "99999999999")]
        [Arguments(12345678901.0, "12345678901")]
        [Arguments(-12345678901.0, "-12345678901")]
        [Arguments(9999999999.5, "10000000000")]
        [Arguments(1234567890.5, "1234567891")]
        [Arguments(1234567890123456.0, "1.23457E+15")]
        [Arguments(2.5E-07, "0.00000025")]
        [Arguments(1E-08, "0.00000001")]
        [Arguments(1.234E-08, "1.234E-08")]
        [Arguments(9.99999999E-05, "1E-04")]
        [Arguments(9.9999E-05, "0.000099999")]
        [Arguments(9.999949E-05, "9.99995E-05")]
        [Arguments(0.9999999999, "1")]
        [Arguments(123456.123456, "123456.1235")]
        [Arguments(0.30000000000000004, "0.3")]
        [Arguments(0.1, "0.1")]
        [Arguments(1.5, "1.5")]
        [Arguments(-0.5, "-0.5")]
        [Arguments(1234567.891, "1234567.891")]
        [Arguments(-1234567.891, "-1234567.891")]
        [Arguments(1E-10, "1E-10")]
        [Arguments(1E+20, "1E+20")]
        public async Task FitsElevenCharacters(double value, string expected)
        {
            await Test(value, "General", expected, true);
        }

        // An exponent of three digits leaves room for only 5 significant digits
        [Test]
        [Arguments(1E+100, "1E+100")]
        [Arguments(1.5E-100, "1.5E-100")]
        [Arguments(1.23456E+99, "1.2346E+99")]
        [Arguments(9.99995E+99, "1E+100")]
        [Arguments(1.234567E-98, "1.23457E-98")]
        public async Task LargeExponentKeepsFiveDigits(double value, string expected)
        {
            await Test(value, "General", expected, true);
        }

        [Test]
        [Arguments(3.14159265358979, "@", "3.141592654")]
        [Arguments(3.14159265358979, "0;General", "3")]
        [Arguments(3.14159265358979, "[<-0.5]0.00", "3.141592654")]
        [Arguments(3.14159265358979, "General;General", "3.141592654")]
        [Arguments(3.14159265358979, "0;0;General", "3")]
        [Arguments(-2.89351851851852E-05, "@", "-2.89352E-05")]
        [Arguments(-2.89351851851852E-05, "0;General", "2.89352E-05")]
        [Arguments(-2.89351851851852E-05, "[<-0.5]0.00", "2.89352E-05")]
        [Arguments(-2.89351851851852E-05, "General;General", "2.89352E-05")]
        [Arguments(-2.89351851851852E-05, "0;0;General", "0")]
        [Arguments(123456789012.0, "@", "1.23457E+11")]
        [Arguments(123456789012.0, "0;General", "123456789012")]
        [Arguments(123456789012.0, "[<-0.5]0.00", "1.23457E+11")]
        [Arguments(123456789012.0, "General;General", "1.23457E+11")]
        [Arguments(123456789012.0, "0;0;General", "123456789012")]
        [Arguments(2.5E-07, "@", "0.00000025")]
        [Arguments(2.5E-07, "0;General", "0")]
        [Arguments(2.5E-07, "[<-0.5]0.00", "0.00000025")]
        [Arguments(2.5E-07, "General;General", "0.00000025")]
        [Arguments(2.5E-07, "0;0;General", "0")]
        [Arguments(-0.000123456789, "@", "-0.000123457")]
        [Arguments(-0.000123456789, "0;General", "0.000123457")]
        [Arguments(-0.000123456789, "[<-0.5]0.00", "0.000123457")]
        [Arguments(-0.000123456789, "General;General", "0.000123457")]
        [Arguments(-0.000123456789, "0;0;General", "0")]
        public async Task SectionsShowGeneralTheSameWay(double value, string format, string expected)
        {
            await Test(value, format, expected, true);
        }

        [Test]
        public async Task UsesTheCultureDecimalSeparatorAndSign()
        {
            var culture = CultureInfo.GetCultureInfo("de-DE");
            await Assert.That(Format(-3.14159265358979, "General", culture)).IsEqualTo("-3,141592654");
            await Assert.That(Format(-2.89351851851852E-05, "General", culture)).IsEqualTo("-2,89352E-05");
        }
    }
}
