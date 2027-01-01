namespace SharpCell.Tests;

public class ExpressionTraceTests
{
    [Fact]
    public void Follows_the_chosen_branch_and_records_left_associative_operations_once()
    {
        var book = new Workbook();
        var sheet = book.AddSheet("Sheet1");
        var calls = 0;
        book.Functions.Add("TICK", _ => ++calls);
        sheet["A1"].Value = 2;
        var cell = sheet["B1"];
        cell.Formula = "=IF(A1>0,TICK()+A1+3,1/0)";
        book.Recalculate();
        var before = calls;
        var stored = cell.Value;
        var steps = cell.Trace();
        Assert.Equal(before + 1, calls);
        Assert.Equal(stored, cell.Value);
        Assert.Equal(["A1", "0", "A1>0", "TICK()", "A1", "TICK()+A1", "3", "TICK()+A1+3", "IF(A1>0,TICK()+A1+3,1/0)"],
            steps.Select(step => step.Expression));
        Assert.Equal("2", steps[0].Value);
        Assert.Equal("TRUE", steps[2].Value);
        Assert.Equal((calls + 5).ToString(System.Globalization.CultureInfo.InvariantCulture), steps[^1].Value);
    }

    [Fact]
    public void Let_evaluates_a_used_binding_once_and_skips_an_unused_one()
    {
        var book = new Workbook();
        var cell = book.AddSheet("S")["A1"];
        var calls = 0;
        book.Functions.Add("TICK", _ => ++calls);
        cell.Formula = "=LET(unused,TICK()+1,x,TICK(),x+x)";
        book.Recalculate();
        var before = calls;
        var steps = cell.Trace();
        Assert.Equal(before + 1, calls);
        Assert.Single(steps, step => step.Expression == "TICK()");
        Assert.DoesNotContain(steps, step => step.Expression == "TICK()+1");
        Assert.Equal(2, steps.Count(step => step.Expression == "x"));
    }

    [Fact]
    public void Requires_current_inputs_and_summarizes_arrays_and_ranges()
    {
        var book = new Workbook();
        var sheet = book.AddSheet("S");
        sheet["A1"].Value = 2;
        Assert.Empty(sheet["A1"].Trace());
        var cell = sheet["B1"];
        cell.Formula = "=A1:A2*2";
        Assert.Throws<InvalidOperationException>(() => cell.Trace());
        book.Recalculate();
        var steps = cell.Trace();
        Assert.Equal("Range 2x1", steps[0].Value);
        Assert.Equal("Array 2x1", steps[^1].Value);
        sheet["A1"].Value = 3;
        Assert.Throws<InvalidOperationException>(() => cell.Trace());
    }

    [Fact]
    public void Retains_the_final_error_after_truncation()
    {
        var book = new Workbook();
        var cell = book.AddSheet("S")["A1"];
        cell.Formula = "=" + string.Concat(Enumerable.Repeat("1+", 600)) + "1/0";
        book.Recalculate();
        var steps = cell.Trace();
        Assert.Equal(256, steps.Count);
        Assert.Equal("…", steps[^2].Expression);
        Assert.Equal("#DIV/0!", steps[^1].Value);
        Assert.True(steps[^1].Expression.Length <= 512);
    }
}
