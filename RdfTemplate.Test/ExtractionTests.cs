using VDS.RDF;
using VDS.RDF.Nodes;

namespace CsharpServices.Test;

public class ExtractionTests
{
    [Fact]
    public void ExtractsTypedValuesAndTheirSourceLocations()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "  Trading account  ";
        sheet.Cell("A5").Value = "Amount";
        sheet.Cell("B5").Value = 1234.56;

        Assert.True(f.Extract(), f.Template.Alerts);
        var record = f.Record;
        Assert.Equal("Trading account", f.Value(record, "name").AsValuedNode().AsString());
        Assert.Equal(1234.56m, f.Value(record, "amount").AsValuedNode().AsDecimal());
        Assert.Equal(TemplateFixture.Xsd + "decimal", ((ILiteralNode)f.Value(record, "amount")).DataType.ToString());
        Assert.Equal("A", f.Object(record, TemplateFixture.Excel + "col").AsValuedNode().AsString());
        Assert.Equal("3", f.Object(record, TemplateFixture.Excel + "row").AsValuedNode().AsString());
        var amount = f.Object(record, TemplateFixture.TestNamespace + "amount");
        Assert.Equal("B", f.Object(amount, TemplateFixture.Excel + "col").AsValuedNode().AsString());
        Assert.Equal("5", f.Object(amount, TemplateFixture.Excel + "row").AsValuedNode().AsString());
        Assert.Equal("Accounts", f.Object(amount, TemplateFixture.Excel + "has_sheet_name").AsValuedNode().AsString());
        var instance = Assert.Single(f.Instances);
        Assert.Equal(f.Node("sheet"), f.Object(instance, TemplateFixture.Excel + "sheet_instance_has_sheet_type"));
        Assert.Equal(record, f.Object(instance, TemplateFixture.Excel + "sheet_instance_has_sheet_data"));
        Assert.Equal("Accounts", f.Object(instance, TemplateFixture.Excel + "sheet_instance_has_sheet_name").AsValuedNode().AsString());
    }

    [Theory]
    [InlineData("name")]
    [InlineData(" ACCOUNT NAME ")]
    public void MatchesHeadersByLabelIgnoringCaseAndWhitespace(string header)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = header;
        sheet.Cell("B4").Value = "Savings";
        Assert.True(f.Extract(), f.Template.Alerts);
        Assert.Equal("Savings", f.Value(f.Record, "name").AsValuedNode().AsString());
    }

    [Theory]
    [InlineData(0)]
    [InlineData(-7)]
    [InlineData(2147483647)]
    public void ReadsIntegerCellsWithoutLosingTheirType(int number)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Count";
        sheet.Cell("B4").Value = number;
        Assert.True(f.Extract(TemplateFixture.Schema(fields: "t:countField")), f.Template.Alerts);
        var value = f.Value(f.Record, "count");
        Assert.Equal(number, value.AsValuedNode().AsInteger());
        Assert.Equal(TemplateFixture.Xsd + "integer", ((ILiteralNode)value).DataType.ToString());
    }

    [Theory]
    [InlineData("t:countField", "Count", 1.5, "integer")]
    [InlineData("t:countField", "Count", 2147483648d, "integer")]
    [InlineData("t:countField", "Count", "not a number", "integer")]
    [InlineData("t:amountField", "Amount", "not a number", "decimal")]
    public void RejectsMalformedNumericCellsWithLocation(string field, string header, object value, string type)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = header;
        sheet.Cell("B4").Value = value;
        Assert.False(f.Extract(TemplateFixture.Schema(fields: field)));
        Assert.Contains(type, f.Template.Alerts);
        Assert.Contains("Accounts", f.Template.Alerts);
        Assert.Contains("B4", f.Template.Alerts);
    }

    [Theory]
    [InlineData("t:dateField", "Date", "date")]
    [InlineData("t:timeField", "Time", "dateTime")]
    public void ReadsDatesFromExcelValuesAndText(string field, string header, string type)
    {
        foreach (var input in new object[] { new DateTime(2024, 4, 3), "03/04/2024" })
        {
            using var f = new TemplateFixture();
            var sheet = f.AddSheet();
            sheet.Cell("A4").Value = header;
            if (input is string text)
            {
                sheet.Cell("B4").SetValue(text);
                Assert.Equal(ClosedXML.Excel.XLDataType.Text, sheet.Cell("B4").DataType);
            }
            else
                sheet.Cell("B4").Value = input;
            Assert.True(f.Extract(TemplateFixture.Schema(fields: field)), f.Template.Alerts);
            var value = f.Value(f.Record, type == "date" ? "date" : "time");
            Assert.Equal(new DateTime(2024, 4, 3), value.AsValuedNode().AsDateTime().Date);
            Assert.Equal(TemplateFixture.Xsd + type, ((ILiteralNode)value).DataType.ToString());
        }
    }

    [Theory]
    [InlineData("t:dateField", "Date", "date")]
    [InlineData("t:timeField", "Time", "time")]
    public void PreservesUnparseableDateTextForDownstreamValidation(string field, string header, string property)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = header;
        sheet.Cell("B4").Value = "date to be confirmed";
        Assert.True(f.Extract(TemplateFixture.Schema(fields: field)), f.Template.Alerts);
        var value = f.Value(f.Record, property);
        Assert.Equal("date to be confirmed", value.AsValuedNode().AsString());
        Assert.Equal(TemplateFixture.Xsd + "string", value.AsValuedNode().EffectiveType);
    }

    [Theory]
    [InlineData("Cash", true)]
    [InlineData("cash", true)]
    [InlineData("Unlisted investment", false)]
    public void ResolvesChoiceLabelsAndUriFragmentsAndPreservesOtherText(string text, bool known)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Choice";
        sheet.Cell("B4").Value = text;
        Assert.True(f.Extract(TemplateFixture.Schema(fields: "t:choiceField")), f.Template.Alerts);
        var value = f.Value(f.Record, "choice");
        if (known)
            Assert.Equal(f.Node("cash"), value);
        else
            Assert.Equal(text, Assert.IsAssignableFrom<ILiteralNode>(value).Value);
    }

    [Fact]
    public void OmitsEmptyOptionalValues()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Savings";
        sheet.Cell("A5").Value = "Amount";
        Assert.True(f.Extract(), f.Template.Alerts);
        Assert.Empty(f.Objects(f.Record, TemplateFixture.TestNamespace + "amount"));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RejectsMissingRequiredValueOrHeader(bool includeHeader)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Savings";
        if (includeHeader)
            sheet.Cell("A5").Value = "Amount";
        Assert.False(f.Extract(TemplateFixture.Schema(extra: "t:amountField excel:optional false.")));
        Assert.Contains("required", f.Template.Alerts);
        Assert.Contains("Amount", f.Template.Alerts);
        Assert.Contains("Accounts", f.Template.Alerts);
    }

    [Fact]
    public void RejectsAnEmptyRequiredRecord()
    {
        using var f = new TemplateFixture();
        f.AddSheet().Cell("A4").Value = "Name";
        Assert.False(f.Extract());
        Assert.Contains("no values", f.Template.Alerts);
        Assert.Contains("Details", f.Template.Alerts);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExtractsMultipleRecordsInEitherOrientation(bool horizontal)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell(horizontal ? "A5" : "B4").Value = "Amount";
        sheet.Cell(horizontal ? "B4" : "A5").Value = "First";
        sheet.Cell("B5").Value = 10;
        // Leave one empty record between populated records.
        sheet.Cell(horizontal ? "D4" : "A7").Value = "Second";
        sheet.Cell(horizontal ? "D5" : "B7").Value = 20;
        Assert.True(f.Extract(TemplateFixture.Schema(cardinality: "multi",
            options: horizontal ? "excel:is_horizontal true;" : "")), f.Template.Alerts);
        var listRecord = f.Object(Assert.Single(f.Instances), TemplateFixture.Excel + "sheet_instance_has_sheet_data");
        var records = f.Request.GetListItems(f.Object(listRecord, TemplateFixture.Rdf + "value")).ToList();
        Assert.Equal(new[] { "First", "Second" }, records.Select(r => f.Value(r, "name").AsValuedNode().AsString()));
        Assert.Equal(new[] { 10m, 20m }, records.Select(r => f.Value(r, "amount").AsValuedNode().AsDecimal()));
        Assert.Equal(horizontal ? "D" : "A", f.Object(records[1], TemplateFixture.Excel + "col").AsValuedNode().AsString());
        Assert.Equal(horizontal ? "4" : "7", f.Object(records[1], TemplateFixture.Excel + "row").AsValuedNode().AsString());
    }

    [Fact]
    public void MalformedTableRowFailsInsteadOfBeingSilentlyDropped()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Amount";
        sheet.Cell("A5").Value = "Valid";
        sheet.Cell("B5").Value = 10;
        sheet.Cell("A6").Value = "Invalid";
        sheet.Cell("B6").Value = "not numeric";
        Assert.False(f.Extract(TemplateFixture.Schema(cardinality: "multi")));
        Assert.Contains("B6", f.Template.Alerts);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RequiredTableFieldsAllowEmptyRowsButRejectPartiallyFilledRows(bool supplyRequiredValue)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Amount";
        sheet.Cell("A5").Value = "First";
        sheet.Cell("B5").Value = 10;
        sheet.Cell("A7").Value = "Second";
        if (supplyRequiredValue)
            sheet.Cell("B7").Value = 20;
        Assert.Equal(supplyRequiredValue, f.Extract(TemplateFixture.Schema(cardinality: "multi",
            extra: "t:amountField excel:optional false.")));
        if (supplyRequiredValue)
            Assert.Empty(f.Template.Alerts);
        else
            Assert.Contains("B7", f.Template.Alerts);
    }

    [Fact]
    public void EmptyMultiTableProducesAnEmptyRdfList()
    {
        using var f = new TemplateFixture();
        f.AddSheet().Cell("A4").Value = "Name";
        Assert.True(f.Extract(TemplateFixture.Schema(cardinality: "multi")), f.Template.Alerts);
        var list = f.Object(Assert.Single(f.Instances), TemplateFixture.Excel + "sheet_instance_has_sheet_data");
        Assert.Empty(f.Request.GetListItems(f.Object(list, TemplateFixture.Rdf + "value")));
    }

    [Fact]
    public void UnknownHeadersAreIgnoredByDefault()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Savings";
        sheet.Cell("A5").Value = "User notes";
        sheet.Cell("B5").Value = "Keep this";
        Assert.True(f.Extract(), f.Template.Alerts);
        Assert.Empty(f.Objects(f.Record, TemplateFixture.Excel + "has_unknown_fields"));
    }

    [Fact]
    public void CapturesUnknownHeadersAndValuesWhenEnabled()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Savings";
        sheet.Cell("A5").Value = "User notes";
        sheet.Cell("B5").Value = "Keep this";
        Assert.True(f.Extract(TemplateFixture.Schema(options: "excel:grab_unknown_fields true;")), f.Template.Alerts);
        var field = Assert.Single(f.Request.GetListItems(f.Object(f.Record, TemplateFixture.Excel + "has_unknown_fields")));
        Assert.Equal("user notes", f.Object(field, TemplateFixture.Excel + "has_header_cell_value").AsValuedNode().AsString().ToLowerInvariant());
        Assert.Equal("Keep this", f.Object(f.Object(f.Record, field.ToString()), TemplateFixture.Rdf + "value").AsValuedNode().AsString());
    }
}
