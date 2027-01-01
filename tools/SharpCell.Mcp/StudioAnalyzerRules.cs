using System.Globalization;
using System.Text.RegularExpressions;

namespace SharpCell.Mcp;

internal sealed record AnalyzerIssue(Cell Cell, string Id, string Severity, string Title, string Detail);
internal sealed record AnalyzerReport(int Scanned, bool Partial, IReadOnlyList<AnalyzerIssue> Issues);

internal static class StudioAnalyzerRules
{
    private const int LastRow = 1048576;
    private const int LastColumn = 16384;
    private const int MaxInputs = 256;
    private const int MaxFormulaLength = 8192;

    internal static AnalyzerReport Scan(Workbook book, int maxCells = 25000, int maxIssues = 2000)
    {
        var issues = new List<AnalyzerIssue>();
        var diagnostics = book.Diagnostics;
        var partial = diagnostics.Count > maxCells || book.Sheets.Count > maxCells;
        var byCell = diagnostics.Take(maxCells).ToLookup(d => (d.Sheet, d.Address));
        var scanned = 0;
        var gaps = new HashSet<(Worksheet, string)>();
        foreach (var sheet in book.Sheets.Take(maxCells))
        foreach (var cell in sheet.Cells)
        {
            if (scanned >= maxCells) return new(scanned, true, issues);
            scanned++;
            var formula = cell.Formula;
            var inputs = formula is null ? Array.Empty<CellRange>() : cell.Precedents;
            if (inputs.Count > MaxInputs || formula is { Length: > MaxFormulaLength }) partial = true;
            foreach (var issue in Inspect(cell, formula, inputs, byCell, gaps))
            {
                if (issues.Count >= maxIssues) return new(scanned, true, issues);
                issues.Add(issue);
            }
        }
        return new(scanned, partial, issues);
    }

    private static IEnumerable<AnalyzerIssue> Inspect(Cell cell, string? formula, IReadOnlyList<CellRange> inputs,
        ILookup<(Worksheet?, string?), CalculationDiagnostic> diagnostics, HashSet<(Worksheet, string)> gaps)
    {
        if (Basic(cell) is { } basic) yield return basic;
        if (diagnostics.Count > 0)
        {
            var diagnostic = diagnostics[(cell.Worksheet, cell.Address)].FirstOrDefault();
            if (diagnostic is not null)
                yield return diagnostic.Kind == DiagnosticKind.CircularReference
                    ? new(cell, "SC003", "Error", "Circular reference", diagnostic.Message)
                    : new(cell, "SC004", "Review", "Calculation diagnostic", $"{diagnostic.Kind} · {diagnostic.Message}");
        }

        if (formula is not null)
        {
            foreach (var gap in GapsAfter(cell))
                if (gaps.Add((gap.Worksheet, gap.Address)))
                    yield return new(gap, "SC005", "Review", "Blank between formulas",
                        "Check whether the neighboring formulas should also fill this cell.");
            foreach (var issue in References(cell, inputs)) yield return issue;
            foreach (var issue in FormulaText(cell, formula)) yield return issue;
        }
        else if (cell.Value.Kind == CellValueKind.Text && cell.Precedents.Count == 0)
            foreach (var issue in TextInput(cell, cell.Value.AsText())) yield return issue;
    }

    internal static AnalyzerIssue? Basic(Cell cell)
    {
        if (cell.Value.IsError)
            return new(cell, "SC001", "Error", "Cell error", $"{cell.Text} · Trace error inputs with sharpcell_root_cause.");
        if (cell.Formula is not null || cell.Value.Kind == CellValueKind.Empty) return null;
        var sheet = cell.Worksheet;
        var row = cell.Row;
        var col = cell.Column;
        var vertical = row is > 1 and < LastRow && sheet[row - 1, col].Formula is not null &&
                       sheet[row + 1, col].Formula is not null;
        var horizontal = col is > 1 and < LastColumn && sheet[row, col - 1].Formula is not null &&
                         sheet[row, col + 1].Formula is not null;
        return (vertical || horizontal) && cell.Precedents.Count == 0
            ? new(cell, "SC002", "Review", "Constant between formulas",
                "Check whether this value is an intentional override.") : null;
    }

    private static IEnumerable<Cell> GapsAfter(Cell cell)
    {
        var sheet = cell.Worksheet;
        var row = cell.Row;
        var col = cell.Column;
        if (row <= LastRow - 2 && sheet[row + 2, col].Formula is not null && Blank(sheet[row + 1, col]))
            yield return sheet[row + 1, col];
        if (col <= LastColumn - 2 && sheet[row, col + 2].Formula is not null && Blank(sheet[row, col + 1]))
            yield return sheet[row, col + 1];
    }

    private static bool Blank(Cell cell) => cell.Formula is null && cell.Value.Kind == CellValueKind.Empty &&
                                            cell.Precedents.Count == 0;

    private static IEnumerable<AnalyzerIssue> TextInput(Cell cell, string text)
    {
        var trimmed = text.Trim();
        if (trimmed.Length != text.Length)
            yield return new(cell, "SC006", "Review", "Outer whitespace",
                "Leading or trailing spaces can change lookup results. Check the original text.");
        if (trimmed.Length is > 0 and <= 32 && !(trimmed.Length > 1 && trimmed[0] == '0' && char.IsDigit(trimmed[1])) &&
            double.TryParse(trimmed, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) && double.IsFinite(value))
            yield return new(cell, "SC007", "Review", "Number stored as text",
                "Check whether this is an identifier or a value that should participate in calculations.");
        if (trimmed.Length > 1 && trimmed[0] == '=')
            yield return new(cell, "SC008", "Review", "Formula-like text",
                "The text starts with = and is stored literally. Check whether it should calculate.");
        if (cell.Row is > 1 and < LastRow && cell.Worksheet[cell.Row - 1, cell.Column].Value.Kind == CellValueKind.Number &&
            cell.Worksheet[cell.Row + 1, cell.Column].Value.Kind == CellValueKind.Number)
            yield return new(cell, "SC009", "Review", "Text between numbers",
                "Check whether this entry should be included in numeric totals.");
    }

    private static IEnumerable<AnalyzerIssue> References(Cell cell, IReadOnlyList<CellRange> inputs)
    {
        if (cell.Worksheet.IsRowHidden(cell.Row) || cell.Worksheet.IsColumnHidden(cell.Column))
            yield return new(cell, "SC010", "Info", "Hidden formula", "Review this calculation in its hidden row or column.");
        if (inputs.Count >= 32)
            yield return new(cell, "SC012", "Info", "Many input ranges",
                $"{inputs.Count} direct references. Consider grouping related calculations.");
        CellRange? whole = null;
        CellRange? blank = null;
        var sheets = new HashSet<Worksheet>();
        foreach (var range in inputs.Take(MaxInputs))
        {
            if (range.FirstRow == 1 && range.LastRow == LastRow ||
                range.FirstColumn == 1 && range.LastColumn == LastColumn) whole ??= range;
            sheets.Add(range.Worksheet);
            if (blank is null && range.FirstRow == range.LastRow && range.FirstColumn == range.LastColumn &&
                Blank(range.Worksheet[range.FirstRow, range.FirstColumn])) blank = range;
        }
        if (whole is not null)
            yield return new(cell, "SC011", "Info", "Whole column or row",
                $"{whole} · Check whether the reference should include future entries.");
        if (sheets.Count >= 3)
            yield return new(cell, "SC013", "Info", "Inputs across several sheets",
                $"At least {sheets.Count} input sheets. Check the sheet names and periods.");
        if (blank is not null)
            yield return new(cell, "SC014", "Review", "Blank input",
                $"{blank} was read in the last calculation. Check whether a value is missing.");
    }

    // These are text patterns, including inactive branches. Exclude strings, quoted sheet names
    // and structured reference labels so their contents cannot masquerade as function calls.
    private static readonly Regex Tokens = new(
        """("[^"]*"|'[^']*'|\[[^\]]*\])|#REF!|[\w.]+\(""",
        RegexOptions.NonBacktracking | RegexOptions.CultureInvariant);

    private static IEnumerable<AnalyzerIssue> FormulaText(Cell cell, string formula)
    {
        if (formula.Length >= 256)
            yield return new(cell, "SC019", "Info", "Long formula",
                $"{formula.Length} characters. Consider naming intermediate calculations.");
        if (formula.Length > MaxFormulaLength) yield break;
        var seen = new HashSet<string>();
        foreach (Match token in Tokens.Matches(formula))
        {
            if (token.Groups[1].Success) continue;
            var name = token.Value.ToUpperInvariant();
            AnalyzerIssue? issue = name switch
            {
                "IFERROR(" => new(cell, "SC015", "Review", "Broad error handling",
                    "IFERROR can mask several error types. Verify the fallback and the expected failure."),
                "RAND(" or "RANDBETWEEN(" or "RANDARRAY(" or "NOW(" or "TODAY(" =>
                    new(cell, "SC016", "Info", "Time or randomness",
                        $"{name[..^1]} appears in the formula. Its result may change on recalculation."),
                "INDIRECT(" or "OFFSET(" => new(cell, "SC017", "Review", "Dynamic reference",
                    $"{name[..^1]} can change which cells are read. Check the target after changing inputs."),
                "#REF!" => new(cell, "SC018", "Review", "Reference error in formula text",
                    "Check the #REF! token even if a branch currently skips it."),
                _ => null
            };
            if (issue is not null && seen.Add(issue.Id)) yield return issue;
        }
    }
}
