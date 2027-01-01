# Test a service quote

A project includes engineering, integration and consulting hours. Each line has its own rate. The quote rounds line amounts and applies 19% tax. The base project costs 22,640.00 before tax and 26,941.60 in total.

## Try the preview archive

From the extracted folder on the matching platform, run these commands individually. The CLI includes the .NET runtime. Excel and a separate SDK are unnecessary for these commands.

```sh
./sharpcell test pricing.xlsx pricing.cases.json --json -
./sharpcell test fixed-rate.xlsx pricing.cases.json --json - --junit failed.xml
./sharpcell diff pricing.xlsx fixed-rate.xlsx --json -
./sharpcell explain fixed-rate.xlsx 'Quote!D5' --steps
./sharpcell generate pricing.xlsx pricing.mapping.json Generated.cs --json -
```

The first run passes four scenarios. The next two commands deliberately exit 1. Both workbooks agree at the default rate of 100. In the specialist scenario, 22 hours at 120 should cost 2,640. The broken formula in D5 multiplies hours by a fixed 100 and charges 2,200. The diff catches the formula edit even at the default rate. The trace uses the workbook defaults. Use a fresh output path on every run.

The reports folder contains example results. To use the skill in another project, copy the included sharpcell folder from skills into .agents/skills for Codex or .claude/skills for Claude Code. Put the trusted executable on PATH or specify its absolute path to the agent. Keep sensitive files and reports private. Use trusted workbooks only.

## Run from the source tree

With the .NET 10 SDK, run from the repository root.

```sh
dotnet build tools/SharpCell.Cli -f net10.0
cli=tools/SharpCell.Cli/bin/Debug/net10.0/SharpCell.Cli.dll
model=samples/Pricing
out=$(mktemp -d)
dotnet "$cli" test "$model/pricing.xlsx" "$model/pricing.cases.json" --json "$out/tests.json" --junit "$out/tests.xml"
dotnet "$cli" generate "$model/pricing.xlsx" "$model/pricing.mapping.json" "$out/Quote.g.cs"
dotnet "$cli" diff "$model/pricing.xlsx" tests/fixtures/pricing/fixed-rate.xlsx --json -
```

The generated API needs a SharpCell reference and the workbook at runtime. Compile just one copy of Quote.g.cs. The test project compiles the checked-in copy and exercises this call.

```csharp
using Services.Pricing;
using SharpCell.Xlsx;

var book = XlsxReader.Load("pricing.xlsx");
var quote = Quote.Calculate(book, new Quote.Inputs
{
    EngineeringHours = 160, EngineeringRate = 100,
    IntegrationHours = 40, IntegrationRate = 100,
    ConsultingHours = 22, ConsultingRate = 120, TaxRate = 0.19
});
Console.WriteLine(quote.Total);
```

The checks use cached Microsoft Excel values in tests/corpus/excel/templates/invoice.xlsx, from IronCalc (see tests/corpus/excel/SOURCE.md). H15 through H17 supply three line amounts and H26 through H28 supply project totals. The demo is a separate workbook. Run python3 samples/Pricing/build.py to regenerate both demo books. The script overwrites these two fixtures.
