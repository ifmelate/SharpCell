# SharpCell.ModelGen

Generate a typed C# calculation API for a workbook using a reviewed list of inputs and outputs.
The generator and the SharpCell.Models library are local development projects. Both have packaging disabled.

## Try the budget example

Run from the repository root with a new output path.

```sh
mkdir -p artifacts
dotnet run --project tools/SharpCell.ModelGen -f net10.0 -- \
  samples/SharpCell.Sample/budget.xlsx \
  samples/SharpCell.ModelGen/budget.mapping.json \
  artifacts/Budget.preview.cs
```

Create the output directory first if it does not exist. The tool creates a new `.cs` file and refuses to overwrite an existing one.
It exits with 0 on success and 2 for invalid arguments, load errors, invalid mappings or write failures.
The CLI reads the workbook with the default `XlsxLoadOptions` resource limits and recalculates a clone.
Use trusted workbooks and review the mapping and generated source before compiling them.

[Budget.g.cs](../../samples/SharpCell.ModelGen/Budget.g.cs) is the generated file for
[budget.mapping.json](../../samples/SharpCell.ModelGen/budget.mapping.json).
Add the generated file to a C# 11 or later project targeting .NET 8 or .NET 10 with a reference to SharpCell.
The generated class needs only SharpCell at runtime. SharpCell.Xlsx can load the template from a file.
The [executable example](../../tests/SharpCell.Tests/ModelGeneratorTests.cs) calls
`Budget.Calculate` with a rent of 1350 and checks total expenses of 1960 and remaining funds of 1040.

## Mapping

All four top-level fields are required. The CLI accepts a single JSON object.

| Field | Meaning |
| --- | --- |
| `namespace` | Dot-separated C# namespace, such as `Business.Models` |
| `class` | Static class name, such as `Budget` |
| `inputs` | Object keyed by required input property names. Use `{}` for a read-only model. |
| `outputs` | Object keyed by output property names, with at least one entry |

Each property maps to an object containing exactly `cell` and `type`. For example,
`"Rent": { "cell": "Budget!B2", "type": "number" }` maps a required double to B2.
Use the literal sheet name followed by `!` and a single A1 address. The last `!` separates the address.
A cell may appear once per group. Duplicate JSON fields, unknown fields and ranges are rejected.

| Mapping type | Generated property | Workbook value |
| --- | --- | --- |
| `number` | `double` | Finite number |
| `text` | `string` | Literal text |
| `boolean` | `bool` | Boolean |

Namespace segments, class and property names must start with an uppercase ASCII letter and contain at most
128 ASCII letters, digits or underscores. The generator reserves `Inputs`, `Outputs`, `Calculate` and
the names of inherited object methods. Choose a namespace and class that do not conflict with existing code.

## Validation and calculation

`SharpCell.Models.ModelGenerator.Generate` accepts a template workbook and the mapping JSON string,
and returns deterministic C# source. It validates cell types on a calculated copy. Blank input cells are allowed.
Inputs cannot be formulas or spill results. Outputs must already have the declared type on the baseline.
A sheet name is emitted as an escaped string and the address is normalized by SharpCell.

Each generated `Calculate` call accepts the template, a required `Inputs` object and an optional cancellation token.
It clones the template, checks all input targets before writing, applies the inputs, recalculates and returns
an `Outputs` object. The caller's template stays unchanged. Calculation diagnostics and output type changes
(including errors and blanks) throw `InvalidOperationException`. A changed workbook can therefore invalidate
a previously valid mapping. Regenerate and review the class after workbook changes.
