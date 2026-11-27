using System.Text;
using ClosedXML.Excel;
using LodgeiT;
using VDS.RDF;
using VDS.RDF.Nodes;
using VDS.RDF.Parsing;

namespace CsharpServices.Test;

public class GenerationAndSerializationTests
{
    [Fact]
    public void GenerationReportsAnExistingWorksheetWithoutOverwritingIt()
    {
        using var f = new TemplateFixture();
        var existing = f.Workbook.AddWorksheet("table");
        existing.Cell("A1").Value = "Existing data";
        Assert.False(f.Template.CreateSheetsFromTemplate(TemplateFixture.Schema()));
        Assert.Contains("already exists", f.Template.Alerts);
        Assert.Equal("Existing data", existing.Cell("A1").GetString());
        Assert.Single(f.Workbook.Worksheets);
    }

    [Fact]
    public void GeneratesWorksheetHeadersAndExtractsValuesAfterSavingAndReopening()
    {
        using var f = new TemplateFixture();
        var schema = TemplateFixture.Schema();
        Assert.True(f.Template.CreateSheetsFromTemplate(schema), f.Template.Alerts);
        var sheet = Assert.Single(f.Workbook.Worksheets);
        Assert.Equal("table", sheet.Name);
        Assert.Equal("sheet type:", sheet.Cell("A1").GetString());
        Assert.Equal(TemplateFixture.TestNamespace + "sheet", sheet.Cell("B1").GetString());
        Assert.Equal("Details", sheet.Cell("A3").GetString());
        Assert.Contains(sheet.Cell("A4").GetString(), new[] { "Name", "Account name" });
        Assert.Equal("Amount", sheet.Cell("A5").GetString());
        sheet.Cell("B4").Value = "Saved account";
        sheet.Cell("B5").Value = 42.25;

        using var stream = new MemoryStream();
        f.Workbook.SaveAs(stream);
        stream.Position = 0;
        using var reloaded = new TemplateFixture(new XLWorkbook(stream));
        Assert.True(reloaded.Extract(schema), reloaded.Template.Alerts);
        Assert.Equal("Saved account", reloaded.Value(reloaded.Record, "name").AsValuedNode().AsString());
        Assert.Equal(42.25m, reloaded.Value(reloaded.Record, "amount").AsValuedNode().AsDecimal());
    }

    [Fact]
    public void GenerationUsesPrimaryPositionEvenWhenAlternativesAreDefined()
    {
        using var f = new TemplateFixture();
        Assert.True(f.Template.CreateSheetsFromTemplate(TemplateFixture.Schema(options: """
            excel:position [excel:col "D"; excel:row 10];
            excel:alternative_positions ([excel:col "G"; excel:row 20]);
            """)), f.Template.Alerts);
        var sheet = Assert.Single(f.Workbook.Worksheets);
        Assert.Equal("Details", sheet.Cell("D10").GetString());
        Assert.Equal("Amount", sheet.Cell("D12").GetString());
        Assert.True(sheet.Cell("G20").IsEmpty());
    }

    private static string ResultSchema => TemplateFixture.Schema() + """

        t:result excel:is_result_sheet true;
            excel:sheet_instance_has_sheet_name "Totals/2024";
            excel:sheet_instance_has_sheet_type t:sheet;
            excel:sheet_instance_has_sheet_data t:resultRecord.
        t:resultRecord t:name [rdf:value "Final account"];
            t:amount [rdf:value 123.45; excel:suggested_display_format "0.000"].
        """;

    [Fact]
    public void RendersResultValuesAndSuggestedFormatsToSanitizedSheetName()
    {
        using var f = new TemplateFixture();
        using var reader = new StreamReader(new MemoryStream(Encoding.UTF8.GetBytes(ResultSchema)));
        f.Template.LoadResultSheets(reader);
        var sheet = Assert.Single(f.Workbook.Worksheets);
        Assert.Equal("Totals 2024", sheet.Name);
        Assert.Equal("Final account", sheet.Cell("B4").GetString());
        Assert.Equal(123.45, sheet.Cell("B5").GetDouble());
        Assert.Equal("0.000", sheet.Cell("B5").Style.NumberFormat.Format);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TrigSerializationPreservesBothGraphsAndRdfLists(bool useFile)
    {
        using var f = new TemplateFixture();
        var sheet = f.AddSheet();
        sheet.Cell("A4").Value = "Name";
        sheet.Cell("B4").Value = "Amount";
        sheet.Cell("A5").Value = "An account with \"quotes\" and café";
        sheet.Cell("B5").Value = 10.5;
        Assert.True(f.Extract(TemplateFixture.Schema(cardinality: "multi")), f.Template.Alerts);
        var original = f.Store;
        var reloaded = new TripleStore();
        var parser = new TriGParser();
        if (useFile)
        {
            var path = Path.Combine(Path.GetTempPath(), "csharp-services-" + Guid.NewGuid() + ".trig");
            try
            {
                f.Template.SerializeToFile(path);
                parser.Load(reloaded, path);
            }
            finally
            {
                File.Delete(path);
            }
        }
        else
        {
            parser.Load(reloaded, new StringReader(f.Template.Serialize()));
        }

        Assert.Equal(2, reloaded.Graphs.Count);
        foreach (var graph in original.Graphs)
        {
            var roundTripped = Assert.Single(reloaded.Graphs.Where(g => Equals(g.BaseUri, graph.BaseUri)));
            // Graph equality accounts for blank-node identities; compare semantics,
            // not TriG whitespace, generated ids, or triple order.
            Assert.True(graph.Equals(roundTripped), "RDF graph changed during serialization: " + graph.BaseUri);
        }
    }

    [Fact]
    public void ListsSheetSetsWithLabelsAndFallsBackToUriFragments()
    {
        using var f = new TemplateFixture();
        var sets = f.Template.AvailableSheetSets(TemplateFixture.Schema() + """

            t:unlabelled a excel:sheet_set; excel:sheets ().
            """);
        Assert.Equal(2, sets.Count);
        Assert.Contains(sets, s => s.uri == TemplateFixture.TestNamespace + "group" && s.label == "Test accounts");
        Assert.Contains(sets, s => s.uri == TemplateFixture.TestNamespace + "unlabelled" && s.label == "unlabelled");
    }

    [Fact]
    public void ListsExamplesExceptThoseMarkedAsHardcoded()
    {
        using var f = new TemplateFixture();
        var examples = f.Template.ExampleSheetSets(TemplateFixture.Prefixes + """
            t:visible a excel:example_sheet_set; rdfs:label "Visible".
            t:explicit a excel:example_sheet_set; excel:is_listed_by_hardcoding false.
            t:hidden a excel:example_sheet_set; excel:is_listed_by_hardcoding true.
            """);
        Assert.Equal(2, examples.Count);
        Assert.Contains(examples, e => e.label == "Visible");
        Assert.Contains(examples, e => e.label == "explicit");
        Assert.DoesNotContain(examples, e => e.uri.EndsWith("#hidden"));
    }

    [Fact]
    public void RepositoryTemplatesParseAndExposeTheInvestmentCalculator()
    {
        using var f = new TemplateFixture();
        var path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "RdfTemplates.n3");
        var sets = f.Template.AvailableSheetSets(File.ReadAllText(path));
        Assert.Contains(sets, s => s.uri == "https://rdf.lodgeit.net.au/v1/calcs/ic/ui#investment_calculator_sheets");
        Assert.All(sets, s => Assert.False(string.IsNullOrWhiteSpace(s.label)));
    }
}
