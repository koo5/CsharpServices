## develop

.NET 10 is required for the service and tests. Docker provides the SDK; no host
installation is needed to run the suite.

## tests

From this directory:

```sh
docker build --target test --build-context static=../static -t csharp-services-tests .
docker run --rm csharp-services-tests
```

`--build-context static=../static` gives the tests the stack's templates,
accounts-assessor's `sources/static/RdfTemplates.n3` (this repo is its submodule at
`sources/CsharpServices`). There is no copy of the templates in this repo.

Rebuild after editing source files. Dependency restoration is cached separately.
The `test` target uses the same pinned .NET SDK image as the service build and
returns a nonzero exit code if compilation or any test fails. The final runtime
image remains the default Docker build target; it publishes only the service.
Both projects treat compiler and package warnings as errors.

Pass `dotnet test` options to select a configuration or subset:

```sh
docker run --rm csharp-services-tests --configuration Debug
docker run --rm csharp-services-tests --configuration Release --filter FullyQualifiedName~TemplateLayoutTests
```

The xUnit suite in `RdfTemplate.Test` covers typed cell extraction, required fields
and sheets, multi-record tables in both orientations, optional nested tables,
alternative positions and source coordinates, worksheet generation, result
rendering, and TriG serialization. It also parses the stack's RDF templates.
Tests use in-memory workbooks and inline RDF fixtures, with a save/reopen test for
the XLSX format. No running service, external calculator, or
`CSHARPSERVICES_DATADIR` is needed. HTTP routes are not currently covered.

Tests run serially because `RdfTemplate` shares static diagnostic state. New tests
should use `TemplateFixture` to dispose workbooks and reset that state. Assert RDF
values and graph equality rather than generated identifiers or serialization order.
`scraps/TestProject2` is a historical experiment outside the solution.

With a host .NET 10 SDK, the equivalent command is:

```sh
dotnet test RdfTemplate.sln --configuration Release
```

## running locally

Each conversion endpoint runs in a fresh process. To invoke a conversion directly,
pass `--convert` and the endpoint name without its leading slash to the published
binary. Send the HTTP request JSON on stdin and close stdin. The process writes
the same `result`/`error` JSON on stdout and diagnostics on stderr. A conversion
exception exits with status 1.

```
WebApplication2 (master) 
>> CSHARPSERVICES_DATADIR=../../static/ dotnet run -v 5
....
>> curl -L -S --fail --max-time 320  --header 'Content-Type: application/json' --data '{"root":"ic_ui:investment_calculator_sheets", "input_fn":"/home/koom/repos/lodgeit-labs/accounts-assessor/0/accounts-assessor/sources/CsharpServices/data/empty IC template.xlsx", "output_fn":"nnnnnnnnn"}' http://robust10.local:17789/xlsx_to_rdf
{"result":"ok","error":null}⏎                                                                                                            

```


