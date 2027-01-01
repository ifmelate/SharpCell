using System.Collections.Generic;
using System.Globalization;
using System.Threading;

namespace SharpCell.Evaluation;

/// <summary>Everything an evaluation needs besides the tree: workbook, current cell and settings.</summary>
internal sealed class EvaluationContext(Workbook workbook, Worksheet? sheet, CellAddress origin)
{
    // Names nest through other names; deeper chains than this are treated as circular.
    private const int MaxNameDepth = 64;

    private readonly List<NameDefinition> _activeNames = [];

    public Workbook Workbook { get; } = workbook;

    /// <summary>The sheet of the formula's cell; null for a formula evaluated outside any sheet.</summary>
    public Worksheet? Sheet { get; } = sheet;

    public CellAddress Origin { get; } = origin;

    public CultureInfo Culture => Workbook.Culture;

    public DateSystem DateSystem => Workbook.DateSystem;

    public CancellationToken CancellationToken { get; init; }

    /// <summary>Set when a volatile function ran, so the cell is recalculated every time.</summary>
    public bool UsedVolatile { get; set; }

    public ExpressionTrace? Trace { get; init; }

    // One entry per distinct message: an element-wise call can fail a million times the same way.
    public void Report(DiagnosticKind kind, string message)
    {
        foreach (var existing in _diagnostics)
        {
            if (existing.Kind == kind && existing.Message == message)
                return;
        }

        _diagnostics.Add(IsDetached || Sheet is null
            ? new CalculationDiagnostic(kind, null, null, message)
            : new CalculationDiagnostic(kind, Sheet, Origin.ToString(), message));
    }

    private readonly HashSet<CellKey> _pendingSet = [];
    private readonly List<CalculationDiagnostic> _diagnostics = [];

    /// <summary>What a read of a dirty cell returns; any value would do, the evaluation is discarded.</summary>
    public static CellValue PendingPlaceholder => CellValue.Error(ErrorKind.NA);

    /// <summary>LET names and LAMBDA parameters in effect; null outside any LET or LAMBDA.</summary>
    public Scope? Scope { get; set; }

    /// <summary>Lambda calls currently in progress.</summary>
    public int LambdaDepth { get; set; }

    /// <summary>Lambda calls made by this evaluation, for periodic cancellation checks.</summary>
    public long LambdaCalls { get; set; }

    /// <summary>
    /// The formula predates dynamic arrays; see <see cref="CellData.IsLegacy"/>. Cleared while an
    /// <see cref="Functions.ArgumentKind.ArrayContext"/> argument is evaluated.
    /// </summary>
    public bool Legacy { get; set; }

    /// <summary>The cell's formula predates dynamic arrays, whatever <see cref="Legacy"/> is at the moment.</summary>
    public bool LegacyFormula { get; init; }

    /// <summary>A formula evaluated through <see cref="Workbook.Evaluate(string)"/>, not in a cell.</summary>
    public bool IsDetached { get; init; }

    /// <summary>Problems reported by this evaluation; they count only if the evaluation is kept.</summary>
    public IReadOnlyList<CalculationDiagnostic> Diagnostics => _diagnostics;

    /// <summary>Records what the evaluation reads, for the dependency graph; null when not needed.</summary>
    public Dependencies? Dependencies { get; init; }

    /// <summary>
    /// Dirty formula cells the evaluation tried to read. When not empty the result is meaningless:
    /// these cells are computed and the formula is evaluated again.
    /// </summary>
    public List<CellKey> Pending { get; } = [];

    public CellValue ReadCell(Worksheet sheet, int row, int column) => Read(sheet, row, column, sheet.Store.Get(row, column));

    public CellValue ReadCell(Worksheet sheet, StoredCell cell) => Read(sheet, cell.Row, cell.Column, cell.Data);

    public void RecordReference(Reference reference)
    {
        if (Dependencies is null)
            return;
        foreach (var area in reference.Areas)
            Dependencies.Areas.Add(area);
    }

    public void RecordName(string upperName) => Dependencies?.Names.Add(upperName);

    /// <summary>Evaluates a cell of the cycle being iterated: reading another member is not touching the cycle from outside.</summary>
    public bool IsCycleMember { get; init; }

    /// <summary>Set when a cell outside the cycle being iterated read a member: the cell belongs to the cycle.</summary>
    public bool TouchedCycle { get; private set; }

    private CellValue Read(Worksheet sheet, int row, int column, CellData? data)
    {
        if (data is null)
            return CellValue.Empty;
        if (data.IsDirty && data.Formula is not null)
        {
            // A cell of the cycle being iterated gives its value from the last pass (0 at first).
            var key = new CellKey(sheet, row, column);
            if (Workbook.Calculation.ActiveCycle is { } cycle && cycle.Contains(key))
            {
                if (!IsCycleMember)
                    TouchedCycle = true;
                return data.Value.Kind == CellValueKind.Empty ? CellValue.Number(0) : data.Value;
            }

            return Wait(key);
        }

        // A spilled value is only as current as its anchor.
        if (data.SpillAnchor is { } anchor && anchor.Data is { IsDirty: true, Formula: not null } anchorData)
        {
            // An anchor in the cycle being iterated: an array formula's area holds this pass's
            // values; what a formula spilled before it became part of the cycle is gone.
            if (Workbook.Calculation.ActiveCycle is { } cycle && cycle.Contains(anchor))
            {
                if (!IsCycleMember)
                    TouchedCycle = true;
                return anchorData.FixedArray is not null ? data.Value : CellValue.Empty;
            }

            return Wait(anchor);
        }

        return data.Value;
    }

    /// <summary>
    /// Reads of dirty cells so far, repeats included. Code that must not act on a stand-in value
    /// compares this before and after: a second read of the same dirty cell counts too.
    /// </summary>
    public int PendingReads { get; private set; }

    /// <summary>Counts as a read of a dirty cell; used when a cached value was computed from one.</summary>
    public void SignalPending() => PendingReads++;

    private CellValue Wait(CellKey key)
    {
        PendingReads++;
        if (_pendingSet.Add(key))
            Pending.Add(key);
        return PendingPlaceholder;
    }

    public bool TryEnterName(NameDefinition name)
    {
        if (_activeNames.Count >= MaxNameDepth || _activeNames.Contains(name))
            return false;
        _activeNames.Add(name);
        return true;
    }

    public void LeaveName() => _activeNames.RemoveAt(_activeNames.Count - 1);
}
