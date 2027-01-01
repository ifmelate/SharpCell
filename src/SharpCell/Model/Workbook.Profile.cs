using System;
using System.Collections.Generic;
using System.Threading;

namespace SharpCell;

/// <summary>Time spent evaluating one formula during <see cref="Workbook.Profile"/>.</summary>
public sealed class FormulaTiming
{
    internal FormulaTiming(Cell cell, TimeSpan elapsed, int attempts)
    {
        Cell = cell;
        Elapsed = elapsed;
        Attempts = attempts;
    }

    /// <summary>The formula cell in the original workbook.</summary>
    public Cell Cell { get; }

    /// <summary>Elapsed evaluation time across all attempts, excluding calculation of pending inputs and storing results.</summary>
    public TimeSpan Elapsed { get; }

    /// <summary>Evaluation count including retries for pending inputs and circular iterations.</summary>
    public int Attempts { get; }
}

public sealed partial class Workbook
{
    /// <summary>
    /// Recalculates all formulas on a copy and returns their timings, slowest first.
    /// Cached results, diagnostics and pending changes in this workbook stay untouched.
    /// Volatile and custom functions run again. External effects of custom functions are not isolated.
    /// Timings include runtime overhead such as first-use compilation and can vary between runs.
    /// </summary>
    /// <exception cref="OperationCanceledException">The token was cancelled.</exception>
    public IReadOnlyList<FormulaTiming> Profile(CancellationToken cancellationToken = default)
    {
        ThrowIfInCustomFunction();
        cancellationToken.ThrowIfCancellationRequested();
        var copy = Clone();
        var calculation = copy.Calculation;
        calculation.InvalidateAll();
        calculation.Timings = [];
        copy.Recalculate(cancellationToken);

        var order = calculation.SheetOrder();
        var results = new List<FormulaTiming>(calculation.Timings.Count);
        foreach (var (key, timing) in calculation.Timings)
        {
            var cell = Sheets[order[key.Sheet]][key.Row, key.Column];
            results.Add(new FormulaTiming(cell, timing.Elapsed, timing.Attempts));
        }
        results.Sort((a, b) => b.Elapsed.CompareTo(a.Elapsed));
        return results;
    }
}
