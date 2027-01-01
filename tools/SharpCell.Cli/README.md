# SharpCell model tests

Run a workbook against input/output cases or inspect the references that produced a result. Test, explain and diff work locally and leave the workbook unchanged. All workbook loads use the default [XlsxLoadOptions](../../docs/api/SharpCell.Xlsx.XlsxLoadOptions.md). These budgets cover XLSX resources only. The CLI reads the entire JSON case file and runs calculations in-process. Use trusted workbooks. Output includes formulas and cell contents, so keep CI logs private when testing confidential models.

## Quick start

From the repository root with the .NET 10 SDK installed, run the bundled example.

```sh
dotnet run --project tools/SharpCell.Cli -f net10.0 -- test samples/SharpCell.Sample/budget.xlsx samples/SharpCell.Sample/budget.cases.json
dotnet run --project tools/SharpCell.Cli -f net10.0 -- explain samples/SharpCell.Sample/budget.xlsx 'Budget!F2'
```

To build a local tool, run the following commands once from the repository root. Packaging is opt-in while the tool is in preview.

```sh
dotnet pack tools/SharpCell.Cli -c Release -p:PackSharpCellTool=true -p:PackageVersion=0.1.0-local -o artifacts/local
dotnet tool install SharpCell.Cli --version 0.1.0-local --tool-path artifacts/bin --add-source artifacts/local
artifacts/bin/sharpcell --help
```

## Cases

Use a JSON array with a unique name and at least one expected value per case. Provide expected values from a known good workbook calculated in Excel. The following example changes rent for one run and checks the original balance in the next.

```json
[
  {
    "name": "Higher rent",
    "set": { "Budget!B2": 1350 },
    "expect": { "Budget!B6": 1960, "Budget!F2": 1040 },
    "tolerance": 0.01
  },
  {
    "name": "Original budget",
    "expect": { "Budget!F2": 1190 }
  }
]
```

- Write the literal sheet name followed by `!` and a single A1 address. Use `Annual plan!B2` for a sheet named Annual plan.
- Each case starts from a fresh clone. Inputs may change constants or blank cells. Overwriting a formula or an existing spill result is an error.
- Numbers, strings, booleans and blanks (`null`) retain their types. Dates use Excel serial numbers. Strings starting with an equals sign remain text. Write `{"error":"#DIV/0!"}` for an Excel error.
- Numeric tolerance is absolute and defaults to zero. Text comparisons are case-sensitive.
- Volatile functions such as RAND can change on each calculation. Use stable inputs for regression checks.

## CI

Run `sharpcell test model.xlsx cases.json` and propagate its exit code.

| Exit code | Meaning |
| --- | --- |
| 0 | All checks passed or the requested trace completed |
| 1 | At least one expectation failed |
| 2 | Invalid arguments, invalid cases, workbook failure or calculation diagnostics |

Mismatches include a dependency trace and allow the remaining cases to run. Invalid cases and calculation diagnostics anywhere in a workbook stop the run. Excel errors can be checked as values when the engine reports no diagnostic.

## Reading a trace

`sharpcell explain model.xlsx 'Budget!F2'` shows the calculated value, formula and direct inputs recursively. Only references read during calculation appear. Ranges list populated cells. Repeated cells expand once. Output is bounded to 100 cells and range labels, with up to eight levels of dependencies. An ellipsis indicates truncation.
Add `--steps` to replay the selected formula once and print intermediate expressions in completion order. Unused branches are skipped. The replay uses cached inputs, runs volatile and custom functions again and can differ from the stored result. Arrays and ranges are summarized. Up to 256 steps appear, including the final result before spill placement.

## Compare two revisions

`sharpcell diff before.xlsx after.xlsx` recalculates both books, then compares typed cell values and formulas by sheet name and address. The command reports direct input edits, formula edits (even with equal results) and changes to calculated results. A changed result can list several upstream edits. These are possible contributors based on workbook dependencies. A list of contributors cannot establish the individual effect of each edit.

Formatting and empty sheets are outside the comparison. Moving rows or renaming sheets can produce many changes. Volatile results may differ without edits. The command returns 0 for no changes, 1 for differences and 2 for invalid files or calculation diagnostics.

## .NET tests

Reference `src/SharpCell.Testing/SharpCell.Testing.csproj` and use `SharpCell.Testing.ModelTest` with a workbook. Chain `Set` and `Expect`, then assert that `Run()` returns an empty list. Each mismatch exposes the calculated cell, expected value and tolerance. See [the executable examples](../../tests/SharpCell.Tests/ModelTests.cs).

## Generate and report

Try the [pricing walkthrough](../../samples/Pricing/README.md) and [mapping example](../../samples/Pricing/pricing.mapping.json).

```sh
sharpcell generate pricing.xlsx pricing.mapping.json Quote.g.cs --json -
sharpcell test pricing.xlsx pricing.cases.json --json tests.json --junit tests.xml
sharpcell diff previous.xlsx pricing.xlsx --json changes.json
sharpcell explain pricing.xlsx 'Quote!D5' --steps --json -
```

Supply report options after positional arguments and --steps. Use distinct new output files in existing directories. JSON on stdout suppresses the text trace. Invalid syntax can return usage text. Check the process exit code even if a report is missing.

JSON version 1 includes schemaVersion, command and exitCode. Test results include passed and failed counts, cases with failures, and expected and actual values. Excel errors use an error object. Empty cells use null. Diff lists changes, explain returns the cell and direct inputs with optional steps, and generate returns the output path. Execution errors may include error or diagnostics. JUnit is available for test and records one testcase per completed scenario, a failure for mismatches and an error for execution failures. Reports can contain sensitive workbook data.

## Automated checks

The [composite action](../../action.yml) builds the CLI using the .NET 10 SDK and runs Python 3.9+ on Linux. The [example workflow](../../.github/workflows/workbooks.yml) checks samples on pull requests and pushes to main. Manual runs check every tracked pair. Use full checkout history and a full base commit SHA for changed files. In another repository use a reviewed SharpCell revision as the action reference and set directory to your model folder (default models).

Pair NAME.xlsx or NAME.xlsm with NAME.cases.json. Updating either triggers the suite. Missing or ambiguous pairs fail. Removing both skips the model. Existing changed workbooks also get a diff against the base revision. A diff alone is informational. A mismatch or execution error fails the job. Mapping changes alone do not run scenarios. The reports output gives the runner directory. The example uploads reports for seven days. Restrict access or omit upload for private models. Use isolated disposable runners without secrets for untrusted changes.

Project skills live in .agents/skills/sharpcell and .claude/skills/sharpcell. Build a standalone preview from the repository root on macOS Apple Silicon with `bash tools/SharpCell.Cli/preview.sh osx-arm64`. The single-file executable bundles the runtime and extracts native libraries at launch.

## Review after edits

Keep the original workbook and verified scenarios outside the editing agent's write scope. For a local example run from the repository root.

```sh
sharpcell review samples/Pricing/pricing.xlsx tests/fixtures/pricing/fixed-rate.xlsx \
  tests/fixtures/pricing/financial-review.cases.json --json review.json --junit review.xml
```

The example intentionally exits 1. Quote!D5 multiplies hours by a fixed 100. Default totals still match. Swapping the two line items preserves the original Excel invoice totals, but exposes an undercharge of 440 before tax and 523.60 including tax. The four failed assertions overlap. Never sum their deltas.

Both revisions run the same cases independently. Up to 50 scenarios and 256 KiB of case JSON are supported. Each failed assertion is new, still failing or fixed. Delta is after minus before. Percent divides delta by the original value and is absent as a number for zero or nonnumeric inputs. Sources are candidate edits from the dependency graph. Default edits and downstream results are separate from scenario impacts. Check partial before interpreting the first 20 impacts, 10 entries per other list and 8 sources per entry.

Any current mismatch, formula removal or new Excel error at default inputs blocks review with exit 1. Exit 2 means validation or execution failed. Exit 0 covers the supplied checks only. Unasserted financial changes can pass. Review the diff as well.

When given a base SHA, the workbook action runs the current suite and rechecks existing same-path pairs against base-commit expectations, even on a cases-only edit. Read *.review.json and *.review.xml. New pairs, renames and all-files runs use current tests only. Removing both files skips the pair. Protect the workflow, reviewer code and baseline in CI. An agent allowed to replace the checker can bypass it.
