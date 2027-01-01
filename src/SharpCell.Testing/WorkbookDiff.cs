namespace SharpCell.Testing;

/// <summary>What changed at a cell position.</summary>
public enum CellChangeKind
{
    /// <summary>A literal value was added, removed or replaced.</summary>
    Input,
    /// <summary>Formula text was added, removed or edited, even if its value stayed the same.</summary>
    Formula,
    /// <summary>A calculated value changed without an edit at this position, including spill results.</summary>
    Result
}

/// <summary>A snapshot of one difference between two calculated workbooks.</summary>
public sealed class CellChange
{
    private readonly List<string> sources = [];

    internal CellChange(string sheet, string address, Cell? before, Cell? after, CellChangeKind kind)
    {
        Sheet = sheet;
        Address = address;
        Before = before?.Value ?? CellValue.Empty;
        After = after?.Value ?? CellValue.Empty;
        BeforeFormula = before?.Formula;
        AfterFormula = after?.Formula;
        Kind = kind;
    }

    /// <summary>The literal sheet name.</summary>
    public string Sheet { get; }
    /// <summary>The A1 address on the sheet.</summary>
    public string Address { get; }
    /// <summary>The original typed value, empty for an absent cell.</summary>
    public CellValue Before { get; }
    /// <summary>The new typed value, empty for an absent cell.</summary>
    public CellValue After { get; }
    /// <summary>The original formula including the leading equals sign, if any.</summary>
    public string? BeforeFormula { get; }
    /// <summary>The new formula including the leading equals sign, if any.</summary>
    public string? AfterFormula { get; }
    /// <summary>Whether the change was an input edit, a formula edit or a calculated result.</summary>
    public CellChangeKind Kind { get; }
    /// <summary>Whether the value or its type changed.</summary>
    public bool ValueChanged => Before != After;
    /// <summary>
    /// For a result, possible upstream edits (Sheet!A1) connected by changed results in either
    /// calculation. These are dependencies, not proof of causation. Empty for direct edits or
    /// when no such path was found.
    /// </summary>
    public IReadOnlyList<string> Sources => sources;

    internal void AddSource(string source)
    {
        // Both graphs are walked consecutively for each edit.
        if (sources.Count == 0 || sources[^1] != source) sources.Add(source);
    }
}

/// <summary>Compares calculated cells by sheet name and position, ignoring formatting.</summary>
public static class WorkbookDiff
{
    /// <summary>
    /// Compare the last calculations without recalculating or modifying either workbook.
    /// Sheets are matched ignoring case, in original order followed by new sheets, then row and column.
    /// Traversal stops at the next direct edit or unchanged value, except for changed spills.
    /// </summary>
    public static IReadOnlyList<CellChange> Compare(Workbook before, Workbook after, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(before);
        ArgumentNullException.ThrowIfNull(after);
        cancellationToken.ThrowIfCancellationRequested();
        var changes = new List<CellChange>();
        var results = new Dictionary<string, CellChange>(StringComparer.OrdinalIgnoreCase);
        var anchors = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in before.Sheets.Concat(after.Sheets).DistinctBy(s => s.Name, StringComparer.OrdinalIgnoreCase))
        {
            before.TryGetSheet(sheet.Name, out var left);
            after.TryGetSheet(sheet.Name, out var right);
            foreach (var (row, column) in Positions(left).Union(Positions(right)).Order())
            {
                cancellationToken.ThrowIfCancellationRequested();
                var a = left?[row, column];
                var b = right?[row, column];
                var oldSpill = SpillAnchor(a);
                var newSpill = SpillAnchor(b);
                var formulaChanged = a?.Formula != b?.Formula;
                bool input = IsInput(a, oldSpill) || IsInput(b, newSpill);
                if (!formulaChanged && (a?.Value ?? CellValue.Empty) == (b?.Value ?? CellValue.Empty)
                    && (oldSpill is null) == (newSpill is null)) continue;

                var kind = formulaChanged ? CellChangeKind.Formula : input ? CellChangeKind.Input : CellChangeKind.Result;
                var cell = (b ?? a)!;
                var change = new CellChange(cell.Worksheet.Name, cell.Address, a, b, kind);
                changes.Add(change);
                if (kind == CellChangeKind.Result) results.Add(cell.ToString(), change);
                if (oldSpill != null) anchors.Add(oldSpill.ToString());
                if (newSpill != null) anchors.Add(newSpill.ToString());
            }
        }

        if (results.Count == 0) return changes;
        var unchangedAnchors = new HashSet<string>(anchors, StringComparer.OrdinalIgnoreCase);
        unchangedAnchors.ExceptWith(changes.Select(c => $"{c.Sheet}!{c.Address}"));
        foreach (var edit in changes)
        {
            if (edit.Kind == CellChangeKind.Result) continue;
            var source = $"{edit.Sheet}!{edit.Address}";
            if (!edit.ValueChanged && !anchors.Contains(source)) continue;
            // Keep the two walks separate so a path cannot switch graphs halfway through.
            Trace(before, edit, source);
            Trace(after, edit, source);
        }
        return changes;

        IEnumerable<(int Row, int Column)> Positions(Worksheet? worksheet)
        {
            if (worksheet == null) yield break;
            foreach (var cell in worksheet.Cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                yield return (cell.Row, cell.Column);
            }
        }

        void Trace(Workbook workbook, CellChange edit, string source)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!workbook.TryGetSheet(edit.Sheet, out var sheet)) return;
            var pending = new Queue<(Cell Cell, bool SpillOnly)>();
            var visited = new HashSet<string> { source };
            pending.Enqueue((sheet![edit.Address], !edit.ValueChanged));
            while (pending.TryDequeue(out var node))
            {
                cancellationToken.ThrowIfCancellationRequested();
                foreach (var reader in node.Cell.Dependents)
                {
                    // When only the spill changed, follow its children. Readers of the
                    // full array depend on those children, scalar reads of the anchor do not.
                    if (node.SpillOnly && reader.Formula != null) continue;
                    var key = reader.ToString();
                    if (!visited.Add(key)) continue;
                    if (results.TryGetValue(key, out var result)) result.AddSource(source);
                    else if (!unchangedAnchors.Contains(key)) continue;
                    pending.Enqueue((reader, result is null));
                }
            }
        }
    }

    private static bool IsInput(Cell? cell, Cell? anchor) =>
        cell is { Formula: null, Value.Kind: not CellValueKind.Empty } && anchor is null;

    private static Cell? SpillAnchor(Cell? cell) =>
        cell is { Formula: null } && cell.Precedents is [var range]
            ? range.Worksheet[range.FirstRow, range.FirstColumn] : null;
}
