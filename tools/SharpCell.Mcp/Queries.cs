using SharpCell.Cli;
using SharpCell.Testing;
using SharpCell.Xlsx;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace SharpCell.Mcp;

internal static class Queries
{
    private static bool Address(string? text) => text is { Length: <= 64 } &&
        Regex.IsMatch(text, @"\A[^!\p{C}]{1,31}![A-Za-z]{1,3}[1-9][0-9]{0,6}\z");

    internal static bool Address(JsonElement item) => item.ValueKind == JsonValueKind.String && Address(item.GetString());

    internal static bool ValidCells(JsonElement items, int max)
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        return items.ValueKind == JsonValueKind.Array && items.GetArrayLength() >= 1 && items.GetArrayLength() <= max &&
            items.EnumerateArray().All(item => Address(item) && seen.Add(item.GetString()!));
    }

    internal static bool ValidBatch(JsonElement scenarios, JsonElement outputs) =>
        scenarios.ValueKind == JsonValueKind.Array && scenarios.GetArrayLength() is >= 1 and <= 100 &&
        ValidCells(outputs, 32) && scenarios.GetArrayLength() * outputs.GetArrayLength() <= 1024 &&
        scenarios.EnumerateArray().All(row => ValidSimulation(row, outputs));

    internal static bool ValidSimulation(JsonElement edits, JsonElement outputs)
    {
        if (edits.ValueKind != JsonValueKind.Object || outputs.ValueKind != JsonValueKind.Array ||
            outputs.GetArrayLength() is < 1 or > 32) return false;
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var entry in edits.EnumerateObject())
            if (!Address(entry.Name) || !seen.Add(entry.Name) || seen.Count > 32 ||
                entry.Value.ValueKind != JsonValueKind.Number || entry.Value.GetRawText().Length > 64 ||
                !entry.Value.TryGetDouble(out var number) || !double.IsFinite(number)) return false;
        if (seen.Count == 0) return false;
        seen.Clear();
        return outputs.EnumerateArray().All(item => Address(item) && seen.Add(item.GetString()!));
    }

    internal static string Execute(Workbook book, string command, string? payload)
    {
        Cell Target() => ModelTest.Resolve(book, JsonSerializer.Deserialize<string>(payload!)!);
        var report = new Dictionary<string, object>
        {
            ["schemaVersion"] = 1, ["command"] = command, ["exitCode"] = 0,
            ["diagnosticCount"] = book.Diagnostics.Count
        };
        switch (command)
        {
            case "query":
                var addresses = JsonSerializer.Deserialize<string[]>(payload!)!;
                report["values"] = addresses.ToDictionary(a => a, a => Reports.Value(ModelTest.Resolve(book, a).Value));
                break;
            case "explain":
                var root = Target();
                if (book.Diagnostics.Count != 0) throw new InvalidOperationException();
                report["cell"] = new { address = root.ToString(), value = Reports.Value(root.Value), formula = root.Formula,
                    inputs = root.Precedents.Select(range => range.ToString()) };
                report["diagnostics"] = Array.Empty<string>();
                break;
            case "scenarios":
                using (var batch = JsonDocument.Parse(payload!))
                {
                    var outputs = batch.RootElement.GetProperty("outputs");
                    report["outputs"] = outputs.Clone();
                    report["rows"] = batch.RootElement.GetProperty("scenarios").EnumerateArray()
                        .Select(row => Simulate(book, row, outputs, true)).ToArray();
                }
                break;
            case "inspect":
                report["sheets"] = book.Sheets.Take(100).Select(sheet => new
                {
                    name = sheet.Name, cells = sheet.Cells.Count(), formulas = sheet.Cells.Count(c => c.Formula != null),
                    visibility = sheet.Visibility.ToString()
                });
                report["partial"] = book.Sheets.Count > 100;
                break;
            case "analyze":
                var scan = StudioAnalyzerRules.Scan(book, maxIssues: 50);
                report["issues"] = scan.Issues.Select(i => new
                {
                    cell = i.Cell.ToString(), id = i.Id, severity = i.Severity, title = i.Title, detail = i.Detail
                });
                report["scanned"] = scan.Scanned;
                report["partial"] = scan.Partial;
                break;
            case "dependencies":
                var cell = Target();
                report["inputs"] = cell.Precedents.Take(64).Select(x => x.ToString());
                report["dependents"] = cell.Dependents.Take(64).Select(x => x.ToString());
                report["partial"] = cell.Precedents.Count > 64 || cell.Dependents.Count > 64;
                break;
            case "impact":
            case "root_cause":
                Traverse(Target(), command == "root_cause", report);
                break;
            case "profile":
                var timings = book.Profile();
                report["timings"] = timings.Take(25).Select(t => new
                {
                    cell = t.Cell.ToString(), elapsedMs = t.Elapsed.TotalMilliseconds, attempts = t.Attempts
                });
                report["partial"] = timings.Count > 25;
                break;
            case "simulate":
                using (var doc = JsonDocument.Parse(payload!))
                    report["results"] = Simulate(book, doc.RootElement.GetProperty("set"), doc.RootElement.GetProperty("outputs"), false);
                break;
            default: throw new InvalidOperationException();
        }
        return JsonSerializer.Serialize(report);
    }

    private static object Simulate(Workbook template, JsonElement edits, JsonElement outputs, bool compact)
    {
        var book = template.Clone();
        book.Recalculate();
        if (!ValidSimulation(edits, outputs) || book.Diagnostics.Count != 0) throw new InvalidOperationException();
        var targets = edits.EnumerateObject().Select(e => (cell: ModelTest.Resolve(book, e.Name), value: e.Value.GetDouble())).ToArray();
        if (targets.Any(t => t.cell.Formula != null || t.cell.Precedents.Count != 0 ||
            t.cell.Value.Kind is not (CellValueKind.Number or CellValueKind.Empty))) throw new InvalidOperationException();
        var cells = outputs.EnumerateArray().Select(e => ModelTest.Resolve(book, e.GetString()!)).ToArray();
        var before = cells.Select(c => Reports.Value(c.Value)).ToArray();
        foreach (var target in targets) target.cell.Value = target.value;
        book.Recalculate();
        if (book.Diagnostics.Count != 0) throw new InvalidOperationException();
        if (compact) return cells.Select(c => Reports.Value(c.Value)).ToArray();
        return cells.Select((c, i) => new { cell = c.ToString(), before = before[i], after = Reports.Value(c.Value) }).ToArray();
    }

    private static void Traverse(Cell root, bool upstream, Dictionary<string, object> report)
    {
        var seen = new HashSet<string> { root.ToString() };
        var queue = new Queue<Cell>();
        var results = new List<string>();
        report[upstream ? "candidates" : "affected"] = results;
        report["partial"] = true;
        if (!upstream || root.Value.IsError) queue.Enqueue(root);
        int budget = 10000;
        while (queue.TryDequeue(out var current))
        {
            bool hasErrorInput = false;
            IEnumerable<Cell> links = upstream ? current.Precedents.SelectMany(r => r.Cells) : current.Dependents;
            foreach (var next in links)
            {
                if (--budget < 0) return;
                if (upstream && !next.Value.IsError) continue;
                hasErrorInput = true;
                if (!seen.Add(next.ToString())) continue;
                if (seen.Count > 129) return;
                queue.Enqueue(next);
                if (!upstream) results.Add(next.ToString());
            }
            if (upstream && !hasErrorInput) results.Add(current.ToString());
        }
        report["partial"] = false;
    }
}
