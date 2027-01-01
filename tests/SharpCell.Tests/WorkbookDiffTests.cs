using SharpCell.Testing;

namespace SharpCell.Tests;

public class WorkbookDiffTests
{
    [Fact]
    public void Compares_typed_values_and_formula_text_even_when_results_match()
    {
        var before = new Workbook();
        var sheet = before.AddSheet("Data!");
        sheet["A1"].Value = 1;
        sheet["B1"].Formula = "=1";
        sheet["A2"].Value = true;
        before.Recalculate();
        var after = before.Clone();
        after["Data!"]["A1"].Value = "1";
        after["Data!"]["B1"].Formula = "=2-1";
        after["Data!"]["A2"].Value = CellValue.Empty;
        after.AddSheet("Added")["C5"].Value = true;
        after.Recalculate();

        Assert.Empty(WorkbookDiff.Compare(before, before));
        var changes = WorkbookDiff.Compare(before, after);
        Assert.Equal(["A1", "B1", "A2", "C5"], changes.Select(c => c.Address));
        Assert.Equal(CellChangeKind.Input, changes[0].Kind);
        Assert.True(changes[0].ValueChanged);
        Assert.Equal(CellChangeKind.Formula, changes[1].Kind);
        Assert.False(changes[1].ValueChanged);
        Assert.Equal("=1", changes[1].BeforeFormula);
        Assert.Equal("=2-1", changes[1].AfterFormula);
        Assert.Equal(CellValue.Empty, changes[2].After);
        Assert.Equal(CellValue.Empty, changes[3].Before);
        Assert.Equal("Added", changes[3].Sheet);
    }

    [Fact]
    public void Traces_changed_readers_across_sheets_and_ranges_without_crossing_unchanged_values()
    {
        var before = new Workbook();
        var data = before.AddSheet("Data!");
        data["A1"].Value = 1;
        data["A2"].Value = 2;
        data["B1"].Value = 3;
        data["C1"].Formula = "=SUM(A:A)";
        data["D1"].Formula = "=B1*0";
        before.AddSheet("Out")["F1"].Formula = "='Data!'!C1+'Data!'!D1";
        before.Recalculate();
        var after = before.Clone();
        after["Data!"]["A1"].Value = CellValue.Empty;
        after["Data!"]["A2"].Value = 4;
        after["Data!"]["B1"].Value = 5;
        after.Recalculate();

        var changes = WorkbookDiff.Compare(before, after);
        var output = Assert.Single(changes, c => c.Sheet == "Out");
        Assert.Equal(CellChangeKind.Result, output.Kind);
        Assert.Equal(["Data!!A1", "Data!!A2"], output.Sources);
        Assert.DoesNotContain(changes, c => c.Address == "D1");
    }

    [Fact]
    public void Spill_growth_and_shrinkage_trace_through_an_unchanged_anchor()
    {
        var before = new Workbook();
        var sheet = before.AddSheet("Data");
        sheet["A1"].Value = 2;
        sheet["B1"].Formula = "=SEQUENCE(A1)";
        sheet["C1"].Formula = "=B3+1";
        before.Recalculate();
        var after = before.Clone();
        after["Data"]["A1"].Value = 3;
        after.Recalculate();

        foreach (var changes in new[] { WorkbookDiff.Compare(before, after), WorkbookDiff.Compare(after, before) })
        {
            Assert.Equal(["A1", "C1", "B3"], changes.Select(c => c.Address));
            Assert.All(changes.Skip(1), change =>
            {
                Assert.Equal(CellChangeKind.Result, change.Kind);
                Assert.Equal(["Data!A1"], change.Sources);
            });
        }
    }

    [Fact]
    public void Spill_growth_does_not_explain_scalar_reads_of_an_unchanged_anchor()
    {
        var before = new Workbook();
        var sheet = before.AddSheet("Data");
        sheet["A1"].Value = 2;
        sheet["A2"].Value = 1;
        sheet["B1"].Formula = "=SEQUENCE(A1)";
        sheet["C1"].Formula = "=B1+A2";
        sheet["D1"].Formula = "=SUM(B1#)";
        before.Recalculate();
        var after = before.Clone();
        after["Data"]["A1"].Value = 3;
        after["Data"]["A2"].Value = 4;
        after.Recalculate();

        var changes = WorkbookDiff.Compare(before, after);
        Assert.Equal(["Data!A2"], Assert.Single(changes, c => c.Address == "C1").Sources);
        Assert.Equal(["Data!A1"], Assert.Single(changes, c => c.Address == "D1").Sources);
    }

    [Fact]
    public void Honors_cancellation()
    {
        var book = new Workbook();
        Assert.Throws<OperationCanceledException>(() => WorkbookDiff.Compare(book, book, new CancellationToken(true)));
    }
}
