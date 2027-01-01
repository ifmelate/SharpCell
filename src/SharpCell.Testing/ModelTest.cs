namespace SharpCell.Testing;

/// <summary>A failed comparison. The cell belongs to the calculated copy and exposes its formula and precedents.</summary>
public sealed class Mismatch
{
    internal Mismatch(Cell cell, CellValue expected, double tolerance) =>
        (Cell, Expected, Tolerance) = (cell, expected, tolerance);

    /// <summary>The output cell after calculation.</summary>
    public Cell Cell { get; }
    /// <summary>The requested value, including its type.</summary>
    public CellValue Expected { get; }
    /// <summary>Maximum absolute difference allowed for a number.</summary>
    public double Tolerance { get; }
}

/// <summary>One input/output scenario. Each run uses a fresh clone of the supplied workbook.</summary>
public sealed class ModelTest
{
    private readonly Workbook template;
    private readonly Dictionary<string, CellValue> inputs = new();
    private readonly Dictionary<string, (CellValue Value, double Tolerance)> checks = new();

    /// <summary>Use the current contents of this workbook as the baseline at each run.</summary>
    public ModelTest(Workbook template) => this.template = template ?? throw new ArgumentNullException(nameof(template));

    /// <summary>Find one cell using a literal sheet name followed by ! and an A1 address.</summary>
    public static Cell Resolve(Workbook workbook, string reference)
    {
        ArgumentNullException.ThrowIfNull(reference);
        int split = reference.LastIndexOf('!');
        if (split <= 0) throw new ArgumentException($"Expected Sheet!A1, got '{reference}'.");
        return workbook[reference[..split]][reference[(split + 1)..]];
    }

    /// <summary>Override one input. Strings stay literal. Formula and spill cells cannot be overwritten.</summary>
    public ModelTest Set(string reference, CellValue value)
    {
        var key = Resolve(template, reference).ToString();
        if (!inputs.TryAdd(key, value)) throw new ArgumentException($"Duplicate input {key}.");
        return this;
    }

    /// <summary>Check a typed result, optionally allowing an absolute numeric tolerance.</summary>
    public ModelTest Expect(string reference, CellValue expected, double tolerance = 0)
    {
        if (!double.IsFinite(tolerance) || tolerance < 0)
            throw new ArgumentOutOfRangeException(nameof(tolerance));
        var key = Resolve(template, reference).ToString();
        if (!checks.TryAdd(key, (expected, tolerance))) throw new ArgumentException($"Duplicate expectation {key}.");
        return this;
    }

    /// <summary>Recalculate an isolated copy and return all mismatches. Calculation diagnostics invalidate a run.</summary>
    public IReadOnlyList<Mismatch> Run(CancellationToken cancellationToken = default) =>
        Evaluate(cancellationToken).Failures;

    internal (Workbook Book, IReadOnlyList<Mismatch> Failures) Evaluate(CancellationToken cancellationToken = default)
    {
        if (checks.Count == 0) throw new InvalidOperationException("At least one expectation is required.");
        cancellationToken.ThrowIfCancellationRequested();
        var copy = template.Clone();
        if (inputs.Count != 0)
        {
            copy.Recalculate(cancellationToken);
            // Validate every target before the first write makes the dependency graph stale.
            foreach (var key in inputs.Keys)
            {
                var cell = Resolve(copy, key);
                if (cell.Formula is not null || cell.Precedents.Count != 0)
                    throw new InvalidOperationException($"{key} is a formula or spill result.");
            }
            foreach (var (key, value) in inputs) Resolve(copy, key).Value = value;
        }
        copy.Recalculate(cancellationToken);
        if (copy.Diagnostics.Count != 0)
            throw new InvalidOperationException(copy.Diagnostics[0].ToString());

        var failures = new List<Mismatch>();
        foreach (var (key, (expected, tolerance)) in checks)
        {
            var cell = Resolve(copy, key);
            var actual = cell.Value;
            if (actual.Equals(expected)) continue;
            if (actual.Kind == CellValueKind.Number && expected.Kind == CellValueKind.Number &&
                Math.Abs(actual.AsNumber() - expected.AsNumber()) <= tolerance) continue;
            failures.Add(new Mismatch(cell, expected, tolerance));
        }
        return (copy, failures);
    }
}
