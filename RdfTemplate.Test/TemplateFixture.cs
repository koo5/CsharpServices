using ClosedXML.Excel;
using LodgeiT;
using VDS.RDF;

// RdfTemplate uses process-wide diagnostic state (C.root, C.current_context, Tw).
// Keep tests isolated until the service makes that state instance-local.
[assembly: CollectionBehavior(DisableTestParallelization = true)]

namespace CsharpServices.Test;

internal sealed class TemplateFixture : IDisposable
{
    internal const string TestNamespace = "https://example.test/schema#";
    internal const string Excel = "https://rdf.lodgeit.net.au/v1/excel#";
    internal const string Rdf = "http://www.w3.org/1999/02/22-rdf-syntax-ns#";
    internal const string Xsd = "http://www.w3.org/2001/XMLSchema#";
    internal const string Prefixes = """
        @prefix t: <https://example.test/schema#> .
        @prefix excel: <https://rdf.lodgeit.net.au/v1/excel#> .
        @prefix rdf: <http://www.w3.org/1999/02/22-rdf-syntax-ns#> .
        @prefix rdfs: <http://www.w3.org/2000/01/rdf-schema#> .
        @prefix xsd: <http://www.w3.org/2001/XMLSchema#> .
        @prefix : <https://rdf.lodgeit.net.au/v1/excel_request#> .

        """;

    private readonly TextWriter? previousWriter = RdfTemplate.Tw;
    internal XLWorkbook Workbook { get; }
    internal RdfTemplate Template { get; }
    internal ITripleStore Store => Template.GraphsTripleStore();
    internal IGraph Request => Store.Graphs.Single(g => g.BaseUri?.ToString() ==
        "https://rdf.lodgeit.net.au/v1/request#request_graph");

    internal TemplateFixture(XLWorkbook? workbook = null)
    {
        Workbook = workbook ?? new XLWorkbook();
        RdfTemplate.Tw = TextWriter.Null;
        Template = new RdfTemplate(Workbook, new Uri(TestNamespace + "group"));
    }

    internal static string Schema(string fields = "t:nameField t:amountField",
        string options = "", string sheetOptions = "", string extra = "", string cardinality = "single") =>
        Prefixes + $$"""
        t:group a excel:sheet_set; rdfs:label "Test accounts"; excel:sheets (t:sheet).
        t:sheet excel:root t:table; excel:name_prefix "Accounts"; {{sheetOptions}} rdfs:label "Accounts sheet".
        t:table excel:cardinality excel:{{cardinality}}; excel:class t:Record;
            excel:fields ({{fields}}); {{options}} excel:title "Details".
        t:nameField excel:property t:name; excel:type xsd:string.
        t:amountField excel:property t:amount; excel:type xsd:decimal.
        t:countField excel:property t:count; excel:type xsd:integer.
        t:dateField excel:property t:date; excel:type xsd:date.
        t:timeField excel:property t:time; excel:type xsd:dateTime.
        t:choiceField excel:property t:choice; excel:type excel:uri.
        t:name rdfs:label "Name", "Account name".
        t:amount rdfs:label "Amount".
        t:count rdfs:label "Count".
        t:date rdfs:label "Date".
        t:time rdfs:label "Time".
        t:choice rdfs:label "Choice"; rdfs:range t:Choice.
        t:cash a t:Choice; rdfs:label "Cash".
        {{extra}}
        """;

    internal IXLWorksheet AddSheet(string name = "Accounts", string? sheetType = null)
    {
        var sheet = Workbook.AddWorksheet(name);
        sheet.Cell("A1").Value = "sheet type:";
        sheet.Cell("B1").Value = sheetType ?? TestNamespace + "sheet";
        return sheet;
    }

    internal bool Extract(string? schema = null) => Template.ExtractSheetGroupData(schema ?? Schema());

    internal INode Node(string name) => Request.CreateUriNode(new Uri(TestNamespace + name));
    internal INode Predicate(string uri) => Request.CreateUriNode(new Uri(uri));
    internal IEnumerable<INode> Objects(INode subject, string predicate) => Store.Graphs
        .SelectMany(g => g.GetTriplesWithSubjectPredicate(subject, Predicate(predicate)))
        .Select(t => t.Object).Distinct();
    internal INode Object(INode subject, string predicate) => Assert.Single(Objects(subject, predicate));
    internal INode Value(INode record, string property) => Object(Object(record, TestNamespace + property), Rdf + "value");
    internal INode Record => Assert.Single(Request.GetTriplesWithPredicateObject(
        Predicate(Rdf + "type"), Node("Record"))).Subject;
    internal IList<INode> Instances
    {
        get
        {
            var request = Request.CreateUriNode(new Uri("https://rdf.lodgeit.net.au/v1/excel_request#request"));
            return Request.GetListItems(Object(request, Excel + "has_sheet_instances")).ToList();
        }
    }

    public void Dispose()
    {
        Workbook.Dispose();
        RdfTemplate.Tw = previousWriter!;
        C.root = null!;
        C.current_context = null!;
    }
}
