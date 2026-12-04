using System.Diagnostics;
using System.Text.Json;
using LodgeiT;

internal static class ConversionProcess
{
    internal static async Task<RpcReply> RunAsync<TRequest>(string operation, TRequest request)
    {
        var executable = Environment.ProcessPath
            ?? throw new InvalidOperationException("Could not locate the service executable.");
        var startInfo = new ProcessStartInfo(executable)
        {
            UseShellExecute = false,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
        };
        // The container launches the DLL through dotnet. Local runs can use the apphost.
        if (string.Equals(Path.GetFileNameWithoutExtension(executable), "dotnet", StringComparison.OrdinalIgnoreCase))
            startInfo.ArgumentList.Add(typeof(ConversionProcess).Assembly.Location);
        startInfo.ArgumentList.Add("--convert");
        startInfo.ArgumentList.Add(operation);

        using var child = Process.Start(startInfo)
            ?? throw new InvalidOperationException($"Could not start {operation}.");

        try
        {
            var reply = child.StandardOutput.ReadToEndAsync();
            await child.StandardInput.WriteAsync(JsonSerializer.Serialize(request));
            child.StandardInput.Close();
            await child.WaitForExitAsync();

            if (child.ExitCode != 0)
                throw new InvalidOperationException($"{operation} exited with code {child.ExitCode}.");

            return JsonSerializer.Deserialize<RpcReply>(await reply)
                ?? throw new InvalidOperationException($"{operation} returned no reply.");
        }
        finally
        {
            if (!child.HasExited)
            {
                child.Kill();
                await child.WaitForExitAsync();
            }
        }
    }

    internal static int RunChild(string operation)
    {
        var replyOutput = Console.Out;
        // Conversion diagnostics can be verbose. Keep them out of the reply pipe.
        Console.SetOut(Console.Error);
        RdfTemplate.Tw = Console.Error;
        try
        {
            var request = Console.In.ReadToEnd();
            var reply = operation switch
            {
                "xlsx_to_rdf" => Conversions.XlsxToRdf(ReadRequest<XlsxToRdfRequest>(request)),
                "template_rdf_to_xlsx" => Conversions.TemplateRdfToXlsx(ReadRequest<TemplateRdfToXlsxRequest>(request)),
                "result_sheets_rdf_to_xlsx" => Conversions.ResultSheetsRdfToXlsx(ReadRequest<ResultSheetsRdfToXlsxRequest>(request)),
                _ => throw new ArgumentException($"Unknown conversion operation: {operation}", nameof(operation)),
            };
            replyOutput.WriteLine(JsonSerializer.Serialize(reply));
            return 0;
        }
        catch (Exception exception)
        {
            Console.Error.WriteLine(exception);
            return 1;
        }
    }

    private static TRequest ReadRequest<TRequest>(string json) where TRequest : class =>
        JsonSerializer.Deserialize<TRequest>(json) ?? throw new InvalidDataException("A conversion request is required.");
}

internal record XlsxToRdfRequest(string root, string input_fn, string output_fn);
internal record TemplateRdfToXlsxRequest(string template_uri, string output_directory);
internal record ResultSheetsRdfToXlsxRequest(string input_file, string output_directory);
internal record RpcReply(string? result, string? error);
