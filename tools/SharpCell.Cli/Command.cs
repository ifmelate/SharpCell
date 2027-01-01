using SharpCell.Testing;
using SharpCell.Xlsx;

namespace SharpCell.Cli;

internal static class Command
{
    private const string Usage = """
        sharpcell test <workbook.xlsx> <cases.json>
        sharpcell explain <workbook.xlsx> <Sheet!A1> [--steps]
        sharpcell diff <before.xlsx> <after.xlsx>
        sharpcell review <before.xlsx> <after.xlsx> <trusted.cases.json>
        sharpcell generate <workbook.xlsx> <mapping.json> <output.cs>
        Append --json <new-file|-> to any command or --junit <new-file> to test or review.
        Exit codes: 0 success, 1 mismatches or changes, 2 invalid request or calculation failure.
        """;

    public static int Main(string[] args) => Run(args, Console.Out);

    internal static int Run(string[] args, TextWriter output)
    {
        if (args is ["--help"] or ["-h"]) { output.WriteLine(Usage); return 0; }
        if (args.Length < 3 || args[0] is not ("test" or "explain" or "diff" or "generate" or "review"))
        {
            output.WriteLine(Usage);
            return 2;
        }
        var reports = new Reports(args[0]);
        int length = args[0] is "generate" or "review" || args is ["explain", _, _, "--steps", ..] ? 4 : 3;
        if (args.Length < length || !reports.Parse(args[length..])) { output.WriteLine(Usage); return 2; }
        var log = reports.MachineOutput ? TextWriter.Null : output;
        try
        {
            reports.CheckPaths(args[0] == "generate" ? args[3] : null);
            int code;
            string? error = null;
            try { code = Execute(args[..length], log, reports); }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                code = 2;
                error = Safe(ex.Message);
                log.WriteLine($"ERROR {error}");
            }
            reports.Finish(code, output, error);
            return code;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            if (reports.MachineOutput)
                output.WriteLine(System.Text.Json.JsonSerializer.Serialize(new { schemaVersion = 1, command = args[0], exitCode = 2, error = Safe(ex.Message) }));
            else output.WriteLine($"ERROR {Safe(ex.Message)}");
            return 2;
        }
    }

    private static int Execute(string[] args, TextWriter output, Reports reports)
    {
        if (args[0] == "review")
            return Review.Run(args[1], args[2], args[3], output, reports);
        if (args[0] == "generate")
        {
            ModelGen.GenerateFile.Write(args[1], args[2], args[3]);
            reports.Set("output", args[3]);
            output.WriteLine(Safe($"Generated {args[3]}"));
            return 0;
        }
        var book = XlsxReader.Load(args[1], new XlsxLoadOptions());
        if (args[0] == "diff") return Diff(book, XlsxReader.Load(args[2], new XlsxLoadOptions()), output, reports);
        if (args[0] == "explain")
        {
            book.Recalculate();
            var root = ModelTest.Resolve(book, args[2]);
            Trace(root, output);
            reports.Set("cell", new { address = root.ToString(), value = Reports.Value(root.Value), formula = root.Formula,
                inputs = root.Precedents.Select(range => range.ToString()).ToArray() });
            reports.Set("diagnostics", book.Diagnostics.Select(d => d.ToString()).ToArray());
            if (args.Length == 4 && root.Formula is not null)
            {
                output.WriteLine("Replay of the selected formula (volatile values may differ):");
                int index = 0;
                var steps = root.Trace();
                reports.Set("steps", steps.Select(s => new { expression = s.Expression, value = s.Value }));
                foreach (var step in steps)
                    output.WriteLine(Safe($"  {++index}. {step.Expression} → {step.Value}"));
            }
            foreach (var issue in book.Diagnostics) output.WriteLine(Safe(issue.ToString()));
            return book.Diagnostics.Count == 0 ? 0 : 2;
        }

        // Clones reuse the calculated template for unchanged inputs.
        book.Recalculate();
        var cases = ModelCase.Read(book, File.ReadAllText(args[2]));
        int total = cases.Count, failed = 0;
        foreach (var scenario in cases)
        {
            var failures = scenario.Run();
            reports.Case(scenario.Name, failures);
            if (failures.Count != 0) failed++;
            output.WriteLine($"{(failures.Count == 0 ? "PASS" : "FAIL")} {Safe(scenario.Name)}");
            foreach (var failure in failures)
            {
                output.WriteLine(FormattableString.Invariant(
                    $"  Expected {Safe(failure.Expected.ToString())} ± {failure.Tolerance:R}, actual {Safe(failure.Cell.Value.ToString())}"));
                Trace(failure.Cell, output);
            }
        }
        output.WriteLine($"{total - failed} passed, {failed} failed");
        return failed == 0 ? 0 : 1;
    }

    private static int Diff(Workbook before, Workbook after, TextWriter output, Reports reports)
    {
        before.Recalculate();
        after.Recalculate();
        if (before.Diagnostics.Count > 0 || after.Diagnostics.Count > 0)
        {
            reports.Set("diagnostics", new { before = before.Diagnostics.Select(d => d.ToString()), after = after.Diagnostics.Select(d => d.ToString()) });
            foreach (var issue in before.Diagnostics) output.WriteLine(Safe($"Before: {issue}"));
            foreach (var issue in after.Diagnostics) output.WriteLine(Safe($"After: {issue}"));
            return 2;
        }

        var changes = WorkbookDiff.Compare(before, after);
        reports.Set("changes", changes.Select(c => new
        {
            sheet = c.Sheet, address = c.Address, kind = c.Kind.ToString(),
            before = Reports.Value(c.Before), after = Reports.Value(c.After),
            beforeFormula = c.BeforeFormula, afterFormula = c.AfterFormula, sources = c.Sources
        }));
        int results = 0;
        foreach (var change in changes)
        {
            output.WriteLine(Safe($"{change.Kind} {change.Sheet}!{change.Address}"));
            output.WriteLine(Safe($"  {Describe(change.BeforeFormula, change.Before)} → {Describe(change.AfterFormula, change.After)}"));
            if (change.Kind != CellChangeKind.Result) continue;
            results++;
            output.WriteLine(change.Sources.Count == 0
                ? "  No upstream edit identified"
                : Safe($"  Upstream edits: {string.Join(", ", change.Sources)}"));
        }
        output.WriteLine($"{Count(changes.Count, "change")} ({Count(changes.Count - results, "edit")}, {Count(results, "result change")})");
        return changes.Count == 0 ? 0 : 1;

        static string Count(int n, string noun) => $"{n} {noun}{(n == 1 ? "" : "s")}";
        static string Describe(string? formula, CellValue value) =>
            formula is null ? value.ToString() : $"{formula} [{value}]";
    }

    internal static string Safe(string text) => string.Concat(text.Select(c => char.IsControl(c) ? ' ' : c));

    private static void Trace(Cell root, TextWriter output)
    {
        var seen = new HashSet<string>();
        int remaining = 100;
        Visit(root, 0);

        void Visit(Cell cell, int depth)
        {
            var indent = new string(' ', depth * 2);
            var formula = cell.Formula is { } f ? $"  {f}" : "";
            output.WriteLine(Safe($"{indent}{cell}  {cell.Value}{formula}"));
            remaining--;
            if (!seen.Add(cell.ToString())) return;
            foreach (var range in cell.Precedents)
            {
                if (remaining == 0 || depth >= 8)
                {
                    output.WriteLine($"{indent}  …");
                    return;
                }
                if (range.FirstRow == range.LastRow && range.FirstColumn == range.LastColumn)
                    Visit(range.Worksheet[range.FirstRow, range.FirstColumn], depth + 1);
                else
                {
                    output.WriteLine(Safe($"{indent}  {range}"));
                    remaining--;
                    foreach (var child in range.Cells)
                    {
                        if (remaining == 0) { output.WriteLine($"{indent}    …"); return; }
                        Visit(child, depth + 1);
                    }
                }
            }
        }
    }
}
