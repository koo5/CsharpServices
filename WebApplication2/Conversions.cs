using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using LodgeiT;

internal static class Conversions
{
    internal static RpcReply XlsxToRdf(XlsxToRdfRequest request)
    {
        var openSettings = new OpenSettings
        {
            RelationshipErrorHandlerFactory = _ => new UriRelationshipErrorHandler(),
        };

        // Repair relationships in a private copy so simultaneous conversions can read the same input.
        var scratch = Directory.CreateTempSubdirectory("csharp-services-");
        var fixupPath = Path.Combine(scratch.FullName, "fixup.xlsx");
        try
        {
            File.Copy(request.input_fn, fixupPath);
            using (var document = SpreadsheetDocument.Open(fixupPath, true, openSettings))
            {
                document.Save();
            }

            using var workbook = new XLWorkbook(fixupPath);
            var template = new RdfTemplate(workbook, new Uri(request.root));
            if (!template.ExtractSheetGroupData(""))
                return new RpcReply(null, template.Alerts);

            WriteOutput(request.output_fn, template.SerializeToFile);
            return new RpcReply("ok", null);
        }
        finally
        {
            scratch.Delete(recursive: true);
        }
    }

    internal static RpcReply TemplateRdfToXlsx(TemplateRdfToXlsxRequest request)
    {
        using var workbook = new XLWorkbook();
        var template = new RdfTemplate(workbook, new Uri(request.template_uri));
        if (!template.CreateSheetsFromTemplate(""))
            return new RpcReply(null, template.Alerts);

        WriteOutput(Path.Combine(request.output_directory, "template.xlsx"), path => workbook.SaveAs(path));
        return new RpcReply("ok", null);
    }

    internal static RpcReply ResultSheetsRdfToXlsx(ResultSheetsRdfToXlsxRequest request)
    {
        using var workbook = new XLWorkbook();
        using var input = File.OpenText(request.input_file);
        var template = new RdfTemplate(workbook);
        template.LoadResultSheets(input);
        WriteOutput(Path.Combine(request.output_directory, "result.xlsx"), path => workbook.SaveAs(path));
        return new RpcReply("ok", null);
    }

    private static void WriteOutput(string destination, Action<string> save)
    {
        // Keep the staging file on the same filesystem and preserve the format extension.
        var output = Path.GetFullPath(destination);
        var staged = Path.Combine(Path.GetDirectoryName(output)!, $".{Guid.NewGuid():N}{Path.GetExtension(output)}");
        try
        {
            save(staged);
            File.Move(staged, output, overwrite: true);
        }
        finally
        {
            File.Delete(staged);
        }
    }
}

public class UriRelationshipErrorHandler : RelationshipErrorHandler
{
    public override string Rewrite(Uri partUri, string? id, string? uri)
    {
        return "http://link-invalid.example.com";
    }
}
