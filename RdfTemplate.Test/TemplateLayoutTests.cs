using VDS.RDF.Nodes;

namespace CsharpServices.Test;

public class TemplateLayoutTests
{
    private const string Alternatives = """
        excel:alternative_positions (
            [excel:col "D"; excel:row 10]
            [excel:col "AA"; excel:row 20]
        );
        """;

    [Theory]
    [InlineData("A4", "B4", "A", "3")]
    [InlineData("D11", "E11", "D", "10")]
    [InlineData("AA21", "AB21", "AA", "20")]
    public void ReadsPrimaryAndAlternativeTablePositionsAndRecordsActualLocation(
        string header, string value, string column, string row)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell(header).Value = "Name";
        sheet.Cell(value).Value = "Legacy account";
        Assert.True(f.Extract(TemplateFixture.Schema(fields: "t:nameField", options: Alternatives)), f.Template.Alerts);
        Assert.Equal("Legacy account", f.Value(f.Record, "name").AsValuedNode().AsString());
        Assert.Equal(column, f.Object(f.Record, TemplateFixture.Excel + "col").AsValuedNode().AsString());
        Assert.Equal(row, f.Object(f.Record, TemplateFixture.Excel + "row").AsValuedNode().AsString());
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void UsesFirstMatchingPositionInDeclaredOrder(bool primaryPresent)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        if (primaryPresent)
        {
            sheet.Cell("A4").Value = "Name";
            sheet.Cell("B4").Value = "Primary";
        }
        sheet.Cell("D11").Value = "Name";
        sheet.Cell("E11").Value = "First alternative";
        sheet.Cell("AA21").Value = "Name";
        sheet.Cell("AB21").Value = "Second alternative";
        Assert.True(f.Extract(TemplateFixture.Schema(fields: "t:nameField", options: Alternatives)), f.Template.Alerts);
        Assert.Equal(primaryPresent ? "Primary" : "First alternative", f.Value(f.Record, "name").AsValuedNode().AsString());
    }

    [Fact]
    public void ReportsAllAttemptedHeaderLocationsWhenRequiredTableIsAbsent()
    {
        using var f = new TemplateFixture();
        f.AddSheet();
        Assert.False(f.Extract(TemplateFixture.Schema(options: Alternatives)));
        Assert.Contains("No headers found", f.Template.Alerts);
        Assert.Contains("Details", f.Template.Alerts);
        Assert.Contains("Accounts", f.Template.Alerts);
        Assert.Contains("A4", f.Template.Alerts);
        Assert.Contains("D11", f.Template.Alerts);
        Assert.Contains("AA21", f.Template.Alerts);
    }

    private static string NestedSchema(string optional = "", string childOptions = "") =>
        TemplateFixture.Schema(fields: "t:nameField t:childField", extra: $$"""
        t:childField excel:property t:child; excel:template t:childTable; {{optional}} rdfs:label "Child".
        t:childTable excel:cardinality excel:single; excel:class t:Child;
            excel:fields (t:amountField); excel:title "Child details";
            {{childOptions}} excel:position [excel:col "D"; excel:row 10].
        """);

    [Fact]
    public void OmitsAnAbsentOptionalNestedTableWithoutAlerts()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Parent";
        Assert.True(f.Extract(NestedSchema("excel:optional true;")), f.Template.Alerts);
        Assert.Empty(f.Objects(f.Record, TemplateFixture.TestNamespace + "child"));
        Assert.Empty(f.Template.Alerts);
    }

    [Theory]
    [InlineData("")]
    [InlineData("excel:optional false;")]
    public void NestedTablesAreRequiredUnlessExplicitlyOptional(string optional)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Parent";
        Assert.False(f.Extract(NestedSchema(optional)));
        Assert.Contains("Child details", f.Template.Alerts);
        Assert.Contains("D11", f.Template.Alerts);
    }

    [Theory]
    [InlineData("D11", "E11", "D", "10")]
    [InlineData("G21", "H21", "G", "20")]
    public void ExtractsPresentOptionalNestedTableIncludingAlternativePosition(
        string header, string cell, string column, string row)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Parent";
        sheet.Cell(header).Value = "Amount";
        sheet.Cell(cell).Value = 25.5;
        Assert.True(f.Extract(NestedSchema("excel:optional true;",
            "excel:alternative_positions ([excel:col \"G\"; excel:row 20]);")), f.Template.Alerts);
        var child = f.Object(f.Record, TemplateFixture.TestNamespace + "child");
        Assert.Equal(25.5m, f.Value(child, "amount").AsValuedNode().AsDecimal());
        Assert.Equal(column, f.Object(child, TemplateFixture.Excel + "col").AsValuedNode().AsString());
        Assert.Equal(row, f.Object(child, TemplateFixture.Excel + "row").AsValuedNode().AsString());
    }

    [Fact]
    public void PresentOptionalNestedTableStillValidatesItsValues()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Parent";
        sheet.Cell("D11").Value = "Amount";
        sheet.Cell("E11").Value = "not numeric";
        Assert.False(f.Extract(NestedSchema("excel:optional true;")));
        Assert.Contains("E11", f.Template.Alerts);
    }

    [Fact]
    public void MissingOptionalSiblingDoesNotReusePreviousNestedRecord()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Parent";
        sheet.Cell("D11").Value = "Amount";
        sheet.Cell("E11").Value = 25;
        var schema = NestedSchema("excel:optional true;")
            .Replace("t:nameField t:childField", "t:nameField t:childField t:otherChildField") + """

            t:otherChildField excel:property t:otherChild; excel:template t:otherChildTable; excel:optional true.
            t:otherChildTable excel:cardinality excel:single; excel:class t:Child;
                excel:fields (t:amountField); excel:position [excel:col "G"; excel:row 20].
            """;
        Assert.True(f.Extract(schema), f.Template.Alerts);
        Assert.Single(f.Objects(f.Record, TemplateFixture.TestNamespace + "child"));
        Assert.Empty(f.Objects(f.Record, TemplateFixture.TestNamespace + "otherChild"));
    }

    private const string AlternativeTitle = """t:name excel:alternative_title "Old name".""";

    [Theory]
    [InlineData("Old name")]
    [InlineData("old NAME")]
    [InlineData("Name")]
    public void ReadsColumnHeadedByAlternativeTitleOrRegularTitle(string header)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = header;
        sheet.Cell("B4").Value = "Legacy account";
        Assert.True(f.Extract(TemplateFixture.Schema(fields: "t:nameField", extra: AlternativeTitle)), f.Template.Alerts);
        Assert.Equal("Legacy account", f.Value(f.Record, "name").AsValuedNode().AsString());
    }

    [Fact]
    public void AlternativeTitleIsNotUsedWithoutTheDeclaration()
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Old name";
        sheet.Cell("B4").Value = "Legacy account";
        Assert.False(f.Extract(TemplateFixture.Schema(fields: "t:nameField")));
        Assert.Contains("No headers found", f.Template.Alerts);
    }

    [Fact]
    public void GenerationNeverWritesAlternativeTitle()
    {
        using var f = new TemplateFixture();
        Assert.True(f.Template.CreateSheetsFromTemplate(TemplateFixture.Schema(extra: AlternativeTitle)), f.Template.Alerts);
        var sheet = Assert.Single(f.Workbook.Worksheets);
        Assert.DoesNotContain(sheet.CellsUsed(), cell => cell.GetString() == "Old name");
        Assert.Contains(sheet.CellsUsed(), cell => cell.GetString() == "Amount");
    }
}
