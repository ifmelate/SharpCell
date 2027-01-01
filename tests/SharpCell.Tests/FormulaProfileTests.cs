namespace SharpCell.Tests;

public class FormulaProfileTests
{
    [Fact]
    public void Full_profile_times_clean_and_dirty_formulas_without_updating_the_source()
    {
        var book = new Workbook();
        var sheet = book.AddSheet("First");
        var other = book.AddSheet("Second");
        var calls = 0;
        book.Functions.Add("TICK", _ =>
        {
            Thread.Sleep(10);
            return ++calls;
        });
        sheet["A1"].Value = 2;
        sheet["B1"].Formula = "=TICK()";
        book.Recalculate();
        var before = sheet["B1"].Value;
        other["A1"].Formula = "=B1+1";
        other["B1"].Formula = "=1/0";
        var profile = book.Profile();
        Assert.Equal(3, profile.Count);
        Assert.Equal(profile.OrderByDescending(row => row.Elapsed), profile);
        var clean = Assert.Single(profile, row => row.Cell.Worksheet == sheet);
        Assert.Equal("B1", clean.Cell.Address);
        Assert.True(clean.Elapsed >= TimeSpan.FromMilliseconds(5));
        Assert.Equal(2, calls);
        Assert.Equal(before, sheet["B1"].Value);
        Assert.Equal(CellValue.Empty, other["A1"].Value);
        Assert.Equal(2, Assert.Single(profile, row => row.Cell.Address == "A1").Attempts);
        book.Recalculate();
        Assert.True(other["A1"].Value.IsError);
    }

    [Fact]
    public void Includes_iterative_passes_without_publishing_diagnostics_or_spills()
    {
        var book = new Workbook { Iteration = new IterationSettings(true, 5, 0) };
        var sheet = book.AddSheet("Test");
        sheet["A1"].Formula = "=A1+1";
        sheet["B1"].Formula = "=SEQUENCE(4)";
        var profile = book.Profile();
        Assert.Equal(2, profile.Count);
        Assert.Equal(6, Assert.Single(profile, row => row.Cell.Address == "A1").Attempts);
        Assert.Empty(book.Diagnostics);
        Assert.Equal(CellValue.Empty, sheet["B4"].Value);
        Assert.Null(book.Calculation.Timings);
    }

    [Fact]
    public void Cancelled_profile_does_not_run_functions()
    {
        var book = new Workbook();
        var calls = 0;
        book.Functions.Add("TICK", _ => ++calls);
        book.AddSheet("Test")["B2"].Formula = "=TICK()";
        Assert.Throws<OperationCanceledException>(() => book.Profile(new CancellationToken(true)));
        Assert.Equal(0, calls);
    }
}
