using Microsoft.AspNetCore.Mvc;

if (args is ["--convert", var operation])
    return ConversionProcess.RunChild(operation);

var builder = WebApplication.CreateBuilder(args);
builder.Services.AddEndpointsApiExplorer();
builder.Services.AddSwaggerGen();
builder.Logging.SetMinimumLevel(LogLevel.Trace);
builder.Services.AddLogging();
builder.Logging.AddConsole();
builder.Logging.AddDebug();

var app = builder.Build();

if (app.Environment.IsDevelopment())
{
    app.UseSwagger();
    app.UseSwaggerUI();
}

app.MapGet("/health", () => "ok").WithName("health");

app.MapPost("/xlsx_to_rdf", ([FromBody] XlsxToRdfRequest request) =>
        ConversionProcess.RunAsync("xlsx_to_rdf", request))
    .WithName("xlsx_to_rdf")
    .WithDescription("Returns either a result or an error with workbook validation alerts.");

app.MapPost("/template_rdf_to_xlsx", ([FromBody] TemplateRdfToXlsxRequest request) =>
        ConversionProcess.RunAsync("template_rdf_to_xlsx", request))
    .WithName("template_rdf_to_xlsx");

app.MapPost("/result_sheets_rdf_to_xlsx", ([FromBody] ResultSheetsRdfToXlsxRequest request) =>
        ConversionProcess.RunAsync("result_sheets_rdf_to_xlsx", request))
    .WithName("result_sheets_rdf_to_xlsx");

app.Run("http://0.0.0.0:17789");
return 0;
