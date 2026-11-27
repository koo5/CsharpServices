using VDS.RDF.Nodes;

namespace CsharpServices.Test;

public class SheetValidationTests
{
    [Fact]
    public void ExtractionReportsMissingSheetGroupInsteadOfDereferencingNull()
    {
        using var f = new TemplateFixture();
        var template = new LodgeiT.RdfTemplate(f.Workbook);
        Assert.False(template.ExtractSheetGroupData(TemplateFixture.Schema()));
        Assert.Contains("sheet-group template must be supplied", template.Alerts);
    }

    [Fact]
    public void ReportsMissingRequiredSheet()
    {
        using var f = new TemplateFixture();
        Assert.False(f.Extract());
        Assert.Contains("Accounts", f.Template.Alerts);
        Assert.Contains("not found", f.Template.Alerts);
    }

    [Fact]
    public void AllowsMissingOptionalSheetAndCreatesEmptyRequest()
    {
        using var f = new TemplateFixture();
        Assert.True(f.Extract(TemplateFixture.Schema(sheetOptions: "excel:optional true;")), f.Template.Alerts);
        Assert.Empty(f.Instances);
    }

    [Fact]
    public void IgnoresWorksheetsWithoutSheetTypeMarker()
    {
        using var f = new TemplateFixture();
        f.Workbook.AddWorksheet("Personal notes").Cell("A1").Value = "Not a template";
        Assert.True(f.Extract(TemplateFixture.Schema(sheetOptions: "excel:optional true;")), f.Template.Alerts);
        Assert.Empty(f.Instances);
    }

    [Fact]
    public void RejectsUnexpectedSheetType()
    {
        using var f = new TemplateFixture();
        f.AddSheet(sheetType: TemplateFixture.TestNamespace + "unexpected");
        Assert.False(f.Extract());
        Assert.Contains("unexpected sheet type", f.Template.Alerts);
        Assert.Contains(TemplateFixture.TestNamespace + "unexpected", f.Template.Alerts);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EnforcesSheetMultiplicity(bool allowMultiple)
    {
        using var f = new TemplateFixture();
        foreach (string name in new[] { "Accounts", "Accounts copy" })
        {
            var sheet = f.AddSheet(name);
            sheet.Cell("A4").Value = "Name";
            sheet.Cell("B4").Value = name;
        }
        var result = f.Extract(TemplateFixture.Schema(
            sheetOptions: allowMultiple ? "excel:multiple_sheets_allowed true;" : ""));
        Assert.Equal(allowMultiple, result);
        if (allowMultiple)
        {
            Assert.Equal(2, f.Instances.Count);
            Assert.Equal(new[] { "Accounts", "Accounts copy" }, f.Instances.Select(i =>
                f.Object(i, TemplateFixture.Excel + "sheet_instance_has_sheet_name").AsValuedNode().AsString()).OrderBy(s => s));
        }
        else
        {
            Assert.Contains("only one sheet", f.Template.Alerts);
        }
    }
}
