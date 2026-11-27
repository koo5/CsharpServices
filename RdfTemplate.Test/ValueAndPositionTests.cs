using System.Globalization;
using LodgeiT;

namespace CsharpServices.Test;

public class ValueAndPositionTests
{
    [Theory]
    [InlineData(0, "A")]
    [InlineData(25, "Z")]
    [InlineData(26, "AA")]
    [InlineData(51, "AZ")]
    [InlineData(52, "BA")]
    [InlineData(701, "ZZ")]
    [InlineData(702, "AAA")]
    [InlineData(16383, "XFD")]
    public void PositionFormatsExcelColumnBoundaries(int offset, string column)
    {
        var pos = new Pos { col = 'A' + offset, row = 42 };
        Assert.Equal(column, pos.GetExcelColumnName());
        Assert.Equal(column + "42", pos.Cell);
        Assert.Equal(pos.Cell, pos.ToString());
    }

    [Theory]
    [InlineData("A", 0)]
    [InlineData("Z", 25)]
    [InlineData("AA", 26)]
    [InlineData("aa", 26)]
    [InlineData("AZ", 51)]
    [InlineData("XFD", 16383)]
    public void ColumnParsingSupportsMultipleLetters(string column, int offset) =>
        Assert.Equal('A' + offset, Pos.ColFromString(column));

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("A1")]
    [InlineData("A B")]
    public void RejectsInvalidColumnNames(string? column) =>
        Assert.Throws<ArgumentException>(() => Pos.ColFromString(column!));

    [Fact]
    public void SheetEntrySnapshotsPosition()
    {
        var position = new Pos { col = 'D', row = 9 };
        var entry = new RdfSheetEntry(new VDS.RDF.Graph().CreateBlankNode(), position);
        position.col++;
        position.row++;
        Assert.NotSame(position, entry._pos);
        Assert.Equal("D9", Assert.IsType<Pos>(entry._pos).Cell);
    }

    [Theory]
    [InlineData("Quarterly report", "Quarterly report")]
    [InlineData("  Accounts  ", "Accounts")]
    [InlineData("one/two\\three*four'five?six[seven]:eight", "one two three four five six sev")]
    [InlineData("", "sheet")]
    [InlineData(" /\\*'?:[] ", "sheet")]
    [InlineData("12345678901234567890123456789012", "1234567890123456789012345678901")]
    public void SanitizesSheetNamesForExcel(string input, string expected)
    {
        using var fixture = new TemplateFixture();
        Assert.Equal(expected, fixture.Template.SanitizeSheetName(input));
    }

    [Theory]
    [InlineData("03/04/2024", 2024, 4, 3)]
    [InlineData("3/4/2024", 2024, 4, 3)]
    [InlineData("03/4/2024", 2024, 4, 3)]
    [InlineData("3/04/2024", 2024, 4, 3)]
    [InlineData("3 April 2024", 2024, 4, 3)]
    [InlineData("03 April 2024", 2024, 4, 3)]
    [InlineData("2024-04-03", 2024, 4, 3)]
    [InlineData("03.04.2024", 2024, 4, 3)]
    [InlineData("29/02/2024", 2024, 2, 29)]
    public void ParsesSupportedDatesIndependentlyOfCurrentCulture(string text, int year, int month, int day)
    {
        using var fixture = new TemplateFixture();
        var previous = CultureInfo.CurrentCulture;
        try
        {
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            var result = DateTime.MinValue;
            Assert.True(fixture.Template.ConvertDateStringToDateTime(text, ref result));
            Assert.Equal(new DateTime(year, month, day), result);
        }
        finally
        {
            CultureInfo.CurrentCulture = previous;
        }
    }

    [Theory]
    [InlineData("")]
    [InlineData("not a date")]
    [InlineData("31/04/2024")]
    [InlineData("29/02/2023")]
    [InlineData("04/30/2024")]
    [InlineData("03/04/24")]
    public void RejectsInvalidOrUnsupportedDates(string text)
    {
        using var fixture = new TemplateFixture();
        var result = DateTime.MinValue;
        Assert.False(fixture.Template.ConvertDateStringToDateTime(text, ref result));
    }
}
