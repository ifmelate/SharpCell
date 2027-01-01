using SharpCell.Testing;
using SharpCell.Xlsx;

namespace SharpCell.Cli;

internal static class Review
{
    internal static int Run(string beforePath, string afterPath, string casesPath, TextWriter output, Reports reports)
    {
        if (new FileInfo(casesPath).Length > 256 * 1024) throw new InvalidDataException("Review cases exceed 256 KiB.");
        var suite = File.ReadAllText(casesPath);
        var before = XlsxReader.Load(beforePath, new XlsxLoadOptions());
        var after = XlsxReader.Load(afterPath, new XlsxLoadOptions());
        before.Recalculate();
        after.Recalculate();
        if (before.Diagnostics.Count + after.Diagnostics.Count != 0)
            throw new InvalidDataException("Calculation diagnostics prevent review. Inspect both revisions separately.");
        var oldCases = ModelCase.Read(before, suite);
        var newCases = ModelCase.Read(after, suite);
        if (oldCases.Count > 50) throw new InvalidDataException("Review supports up to 50 scenarios.");
        var changes = WorkbookDiff.Compare(before, after);
        var lost = changes.Where(c => c.BeforeFormula != null && c.AfterFormula == null).ToArray();
        var errors = changes.Where(c => !c.Before.IsError && c.After.IsError).ToArray();
        var edits = changes.Where(c => c.Kind != CellChangeKind.Result).ToArray();
        int regressions = 0, existing = 0, fixedCount = 0;
        bool truncatedSources = false;
        var impacts = new List<object>();
        foreach (var (previous, current) in oldCases.Zip(newCases))
        {
            var a = previous.Evaluate();
            var b = current.Evaluate();
            reports.Case(current.Name, b.Failures);
            if (a.Failures.Count == 0 && b.Failures.Count == 0) continue;
            var old = a.Failures.ToDictionary(m => m.Cell.ToString(), StringComparer.OrdinalIgnoreCase);
            var next = b.Failures.ToDictionary(m => m.Cell.ToString(), StringComparer.OrdinalIgnoreCase);
            var diff = WorkbookDiff.Compare(a.Book, b.Book).ToDictionary(Key, StringComparer.OrdinalIgnoreCase);
            foreach (var address in old.Keys.Union(next.Keys, StringComparer.OrdinalIgnoreCase))
            {
                bool wasWrong = old.TryGetValue(address, out var first);
                bool isWrong = next.TryGetValue(address, out var last);
                string status;
                if (!wasWrong) { regressions++; status = "regression"; }
                else if (isWrong) { existing++; status = "existing"; }
                else { fixedCount++; status = "fixed"; }
                var check = last ?? first!;
                var left = ModelTest.Resolve(a.Book, address).Value;
                var right = ModelTest.Resolve(b.Book, address).Value;
                var (delta, percent) = Change(left, right);
                diff.TryGetValue(address, out var edit);
                var sources = Sources(edit);
                truncatedSources |= edit?.Sources.Count > 8;
                var difference = delta.HasValue ? $", delta {delta:G12}" : "";
                output.WriteLine(Command.Safe($"{status} {current.Name} {address} {left} → {right}, expected {check.Expected}{difference}"));
                if (sources.Length != 0) output.WriteLine(Command.Safe($"  Related edits: {string.Join(", ", sources)}"));
                if (impacts.Count < 20)
                    impacts.Add(new { scenario = current.Name, cell = address, status,
                        before = Reports.Value(left), after = Reports.Value(right), delta, percent,
                        expected = Reports.Value(check.Expected), tolerance = check.Tolerance, sources,
                        beforeFormula = edit?.BeforeFormula, afterFormula = edit?.AfterFormula });
            }
        }

        if (lost.Length + errors.Length > 0)
            reports.StructuralFailure($"{lost.Length} removed formulas, {errors.Length} new Excel errors");
        reports.Set("scenarios", oldCases.Count);
        reports.Set("regressions", regressions);
        reports.Set("existing", existing);
        reports.Set("fixed", fixedCount);
        reports.Set("impacts", impacts);
        reports.Set("lostFormulas", lost.Length);
        reports.Set("newErrors", errors.Length);
        reports.Set("lostCells", lost.Take(10).Select(Key));
        reports.Set("errorCells", errors.Take(10).Select(Key));
        reports.Set("editCount", edits.Length);
        reports.Set("edits", edits.Take(10).Select(c => new { cell = Key(c), kind = c.Kind.ToString(),
            before = c.BeforeFormula ?? Reports.Value(c.Before), after = c.AfterFormula ?? Reports.Value(c.After) }));
        var downstream = changes.Where(c => c.Kind == CellChangeKind.Result).ToArray();
        reports.Set("resultCount", downstream.Length);
        reports.Set("results", downstream.Take(10).Select(c => new { cell = Key(c),
            before = Reports.Value(c.Before), after = Reports.Value(c.After),
            delta = Change(c.Before, c.After).Delta, sources = Sources(c) }));
        reports.Set("partial", truncatedSources || edits.Length > 10 || downstream.Length > 10 || lost.Length > 10 || errors.Length > 10 ||
            regressions + existing + fixedCount > impacts.Count || changes.Any(c => c.Sources.Count > 8));
        output.WriteLine($"{oldCases.Count} scenarios, {regressions} new failures, {existing} existing, {fixedCount} fixed");
        output.WriteLine($"{edits.Length} edits, {downstream.Length} downstream changes, {lost.Length} removed formulas, {errors.Length} new errors");
        foreach (var change in edits.Take(10))
            output.WriteLine(Command.Safe($"  {Key(change)} {change.BeforeFormula ?? change.Before.ToString()} → {change.AfterFormula ?? change.After.ToString()}"));
        return regressions + existing + lost.Length + errors.Length == 0 ? 0 : 1;
    }

    private static string Key(CellChange change) => $"{change.Sheet}!{change.Address}";

    private static string[] Sources(CellChange? change) => change switch
    {
        null => [],
        { Kind: CellChangeKind.Result } => change.Sources.Take(8).ToArray(),
        _ => [Key(change)]
    };

    private static (double? Delta, double? Percent) Change(CellValue left, CellValue right)
    {
        if (left.Kind != CellValueKind.Number || right.Kind != CellValueKind.Number) return (null, null);
        var delta = right.AsNumber() - left.AsNumber();
        var pct = delta / left.AsNumber() * 100;
        return (double.IsFinite(delta) ? delta : null, double.IsFinite(pct) ? pct : null);
    }
}
