using System.Text.Json;
using System.Xml.Linq;
using SharpCell.Testing;

namespace SharpCell.Cli;

internal sealed class Reports(string command)
{
    private readonly List<object> cases = [];
    private readonly List<XElement> tests = [];
    private readonly Dictionary<string, object?> data = new() { ["schemaVersion"] = 1, ["command"] = command };
    private int failed;
    private string? json;
    private string? junit;

    internal bool MachineOutput => json == "-";
    internal bool Structured => json != null || junit != null;
    internal void Set(string name, object? value) => data[name] = value;

    internal bool Parse(string[] flags)
    {
        for (var i = 0; i < flags.Length; i += 2)
        {
            if (i + 1 >= flags.Length || string.IsNullOrWhiteSpace(flags[i + 1])) return false;
            var path = flags[i + 1];
            if (flags[i] == "--json" && json == null) json = path;
            else if (flags[i] == "--junit" && (command is "test" or "review") && junit == null && path != "-") junit = path;
            else return false;
        }
        return true;
    }

    internal void CheckPaths(string? source)
    {
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (source != null) paths.Add(Path.GetFullPath(source));
        foreach (var path in new[] { json, junit })
        {
            if (path is null or "-") continue;
            var full = Path.GetFullPath(path);
            if (!paths.Add(full)) throw new IOException("Output paths must be distinct.");
            if (File.Exists(full) || Directory.Exists(full)) throw new IOException($"Output already exists: {path}");
            if (!Directory.Exists(Path.GetDirectoryName(full))) throw new IOException($"Missing output directory for {path}");
        }
    }

    internal static object? Value(CellValue cell) => cell.Kind switch
    {
        CellValueKind.Empty => null,
        CellValueKind.Boolean => cell.AsBoolean(),
        CellValueKind.Number => cell.AsNumber(),
        CellValueKind.Text => cell.AsText(),
        _ => new { error = cell.ToString() }
    };

    internal void Case(string name, IReadOnlyList<Mismatch> mismatches)
    {
        if (!Structured) return;
        if (mismatches.Count > 0) failed++;
        if (json != null)
            cases.Add(new
            {
                name, passed = mismatches.Count == 0,
                failures = mismatches.Select(m => new
                {
                    cell = m.Cell.ToString(), expected = Value(m.Expected), actual = Value(m.Cell.Value),
                    tolerance = m.Tolerance, formula = m.Cell.Formula
                }).ToArray()
            });
        if (junit == null) return;
        var test = Test(name);
        if (mismatches.Count != 0)
        {
            var message = string.Join("\n", mismatches.Select(m => FormattableString.Invariant(
                $"{m.Cell} expected {m.Expected} ± {m.Tolerance:R}, actual {m.Cell.Value}")));
            test.Add(new XElement("failure", new XAttribute("message", "Unexpected cell values"), XmlText(message)));
        }
        tests.Add(test);
    }

    internal void StructuralFailure(string reason)
    {
        if (junit == null) return;
        var test = Test("Workbook integrity");
        test.Add(new XElement("failure", new XAttribute("message", XmlText(reason))));
        tests.Add(test);
        failed++;
    }

    // XML 1.0 forbids most C0 control characters even when escaped.
    private static string XmlText(string value) => string.Concat(value.Select(c =>
        (c < ' ' && c is not ('\n' or '\r' or '\t')) || c is '\ufffe' or '\uffff' ? ' ' : c));

    private static XElement Test(string name) =>
        new("testcase", new XAttribute("classname", "SharpCell"), new XAttribute("name", XmlText(name)));

    internal void Finish(int code, TextWriter output, string? error = null)
    {
        if (junit != null)
        {
            if (code == 2)
            {
                var test = Test("Workbook validation");
                test.Add(new XElement("error", new XAttribute("message", XmlText(error ?? "Calculation failed"))));
                tests.Add(test);
            }
            var suite = new XElement("testsuite", new XAttribute("name", "SharpCell"),
                new XAttribute("tests", tests.Count), new XAttribute("failures", failed),
                new XAttribute("errors", code == 2 ? 1 : 0), tests);
            using var file = File.Open(junit, FileMode.CreateNew, FileAccess.Write);
            suite.Save(file);
        }
        if (json == null) return;
        data["exitCode"] = code;
        if (error != null) data["error"] = error;
        if (command == "test")
        {
            data["cases"] = cases;
            data["passed"] = cases.Count - failed;
            data["failed"] = failed;
        }
        var text = JsonSerializer.Serialize(data, new JsonSerializerOptions { WriteIndented = true });
        if (MachineOutput) output.WriteLine(text);
        else
        {
            using var file = new StreamWriter(File.Open(json, FileMode.CreateNew, FileAccess.Write));
            file.WriteLine(text);
        }
    }
}
