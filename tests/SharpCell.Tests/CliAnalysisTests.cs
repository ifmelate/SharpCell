using SharpCell.Tests.Docs;
using SharpCell.Xlsx;

namespace SharpCell.Tests;

public class CliAnalysisTests
{
    [Fact]
    public void Explain_steps_includes_an_intermediate_operation_and_the_dependency_trace()
    {
        WithCopy(sheet => sheet["F2"].Formula = "=F1-(B2+B3)", path =>
        {
            var output = new StringWriter();
            Assert.Equal(0, Cli.Command.Run(["explain", path, "Budget!F2", "--steps"], output));
            var text = output.ToString();
            Assert.Contains("Replay", text);
            Assert.Contains("B2+B3", text);
            Assert.Contains("1650", text);
            Assert.Contains("Budget!B3", text);
        });
    }

    [Fact]
    public void Identical_files_have_no_changes()
    {
        var output = new StringWriter();
        Assert.Equal(0, Cli.Command.Run(["diff", SampleTests.BudgetPath, SampleTests.BudgetPath], output));
        Assert.Contains("0 changes", output.ToString());
    }

    [Fact]
    public void Diff_reports_edits_and_downstream_results_with_an_exit_code_for_CI()
    {
        WithCopy(sheet => sheet["B2"].Value = 1350, path =>
        {
            var output = new StringWriter();
            Assert.Equal(1, Cli.Command.Run(["diff", SampleTests.BudgetPath, path], output));
            var text = output.ToString();
            Assert.Contains("1 edit, 5 result changes", text);
            Assert.Contains("Input Budget!B2", text);
            Assert.Contains("Result Budget!F2", text);
            Assert.Contains("1190", text);
            Assert.Contains("1040", text);
            Assert.Contains("Upstream edits: Budget!B2", text);
        });
    }

    [Fact]
    public void Formula_changes_are_visible_even_with_equal_values()
    {
        WithCopy(sheet => sheet["F2"].Formula = "=F1-B6+0", path =>
        {
            var output = new StringWriter();
            Assert.Equal(1, Cli.Command.Run(["diff", SampleTests.BudgetPath, path], output));
            Assert.Contains("Formula Budget!F2", output.ToString());
            Assert.Contains("=F1-B6+0", output.ToString());
        });
    }

    [Fact]
    public void Invalid_flags_are_usage_errors()
    {
        Assert.Equal(2, Cli.Command.Run(["diff", "a", "b", "--steps"], TextWriter.Null));
    }

    private static void WithCopy(Action<Worksheet> edit, Action<string> verify)
    {
        var path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.xlsx");
        try
        {
            var book = XlsxReader.Load(SampleTests.BudgetPath);
            edit(book["Budget"]);
            book.Recalculate();
            XlsxWriter.Save(book, path);
            verify(path);
        }
        finally { File.Delete(path); }
    }
}
