using System;
using System.Collections.Generic;
using SharpCell.Parsing;

namespace SharpCell.Evaluation;

internal sealed class ExpressionTrace
{
    private const int MaxSteps = 256;
    private const int MaxLength = 512;
    private readonly List<(FormulaNode Node, string Value)> _steps = [];

    public void Record(FormulaNode node, Operand result)
    {
        // Keep one extra step to detect truncation. Print trees after unwinding the evaluator.
        if (_steps.Count < MaxSteps)
            _steps.Add((node, Describe(result)));
    }

    public IReadOnlyList<ExpressionTraceStep> Finish(FormulaNode root, CellValue result, CellAddress origin)
    {
        var truncated = _steps.Count == MaxSteps;
        var count = truncated ? MaxSteps - 2 : _steps.Count;
        var steps = new List<ExpressionTraceStep>(MaxSteps);
        for (var i = 0; i < count; i++)
            steps.Add(new(Clip(FormulaPrinter.Print(_steps[i].Node, origin)), _steps[i].Value));
        if (truncated)
            steps.Add(new("…", ""));
        steps.Add(new(Clip(FormulaPrinter.Print(root, origin)), Describe(result)));
        return steps;
    }

    private static string Describe(Operand result)
    {
        var value = result.Value;
        if (result.Reference is { } reference)
        {
            if (!reference.IsSingleArea)
                return FormattableString.Invariant($"Reference ({reference.Areas.Count} areas)");
            var (sheet, area) = reference.Areas[0];
            if (!area.IsSingleCell)
                return FormattableString.Invariant($"Range {area.Rows}x{area.Columns}");

            // A reference may be used for its address alone. Do not register an extra read.
            value = sheet.Store.Get(area.FirstRow, area.FirstColumn)?.Value ?? CellValue.Empty;
        }

        if (value.Kind != CellValueKind.Array)
            return Clip(value.ToString());
        var array = value.AsArray();
        return FormattableString.Invariant($"Array {array.GetLength(0)}x{array.GetLength(1)}");
    }

    private static string Clip(string text)
    {
        if (text.Length <= MaxLength)
            return text;
        var end = char.IsHighSurrogate(text[MaxLength - 2]) ? MaxLength - 2 : MaxLength - 1;
        return text[..end] + "…";
    }
}
