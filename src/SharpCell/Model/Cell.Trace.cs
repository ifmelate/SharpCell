using System;
using System.Collections.Generic;
using SharpCell.Evaluation;

namespace SharpCell;

/// <summary>One expression and its result during a call to <see cref="Cell.Trace"/>.</summary>
public sealed class ExpressionTraceStep
{
    internal ExpressionTraceStep(string expression, string value)
    {
        Expression = expression;
        Value = value;
    }

    /// <summary>Canonical A1 expression without a leading equals sign, or … for omitted steps.</summary>
    public string Expression { get; }

    /// <summary>Invariant scalar text, a single reference's cached value, or a range or array summary.</summary>
    public string Value { get; }
}

public sealed partial class Cell
{
    /// <summary>
    /// Evaluates this formula once against current cached inputs and lists expressions in completion
    /// order, skipping branches that did not run. Returns an empty list for cells without formulas.
    /// Volatile and custom functions run again and can give different results. The last step shows
    /// the formula result before spill placement or cycle handling. Stored results are unchanged.
    /// At most 256 steps are returned, keeping the final result. Each field is limited to 512
    /// characters and an ellipsis marks omissions.
    /// </summary>
    /// <exception cref="InvalidOperationException">The formula or a required input is out of date.
    /// Call <see cref="Workbook.Recalculate"/> first.</exception>
    public IReadOnlyList<ExpressionTraceStep> Trace()
    {
        Worksheet.ThrowIfCannotChange();
        var data = Key.Data;
        if (data?.Formula is not { } formula)
            return [];

        var message = $"{this} or its inputs need calculation. Call Recalculate first.";
        if (data.IsDirty)
            throw new InvalidOperationException(message);

        var trace = new ExpressionTrace();
        var context = new EvaluationContext(Worksheet.Workbook, Worksheet, Key.Address)
        {
            Trace = trace,
            Legacy = data.IsLegacy,
            LegacyFormula = data.IsLegacy,
        };
        var result = Calculation.EvaluateGuarded(formula, context);
        if (context.Pending.Count != 0)
            throw new InvalidOperationException(message);

        return trace.Finish(formula, result, context.Origin);
    }
}
