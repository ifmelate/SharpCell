using SharpCell.Testing;
using SharpCell.Tests.Docs;
using SharpCell.Xlsx;

namespace SharpCell.Tests;

public class ModelTests
{
    [Fact]
    public void Scenarios_are_independent_and_report_actual_inputs()
    {
        var template = XlsxReader.Load(SampleTests.BudgetPath);
        var failures = new ModelTest(template)
            .Set("Budget!B2", 1350)
            .Expect("Budget!B6", 1960)
            .Expect("Budget!F2", 1190)
            .Run();
        var failure = Assert.Single(failures);
        Assert.Equal("F2", failure.Cell.Address);
        Assert.Equal(1040, failure.Cell.Value.AsNumber());
        Assert.Contains("Budget!B6", failure.Cell.Precedents.Select(x => x.ToString()));
        Assert.Empty(new ModelTest(template).Expect("Budget!F2", 1190).Run());
        Assert.Equal(1200, template["Budget"]["B2"].Value.AsNumber());
    }

    [Fact]
    public void Values_are_typed_and_the_tolerance_is_absolute()
    {
        var template = XlsxReader.Load(SampleTests.BudgetPath);
        var failures = new ModelTest(template)
            .Expect("Budget!F2", 1190.01, 0.02)
            .Expect("Budget!B6", "1810")
            .Expect("Budget!A2", "Rent")
            .Expect("Budget!G10", CellValue.Empty)
            .Run();
        Assert.Equal("B6", Assert.Single(failures).Cell.Address);
    }

    [Theory]
    [InlineData("[]")]
    [InlineData("""[{"name":"empty","expect":{}}]""")]
    [InlineData("""[{"name":"typo","inputs":{},"expect":{"Budget!B6":1810}}]""")]
    [InlineData("""[{"name":"dup","expect":{"Budget!B6":0,"Budget!b6":1810}}]""")]
    [InlineData("""[{"name":"dup","expect":{"Budget!B6":0,"Budget!B6":1810}}]""")]
    [InlineData("""[{"name":"invalid","expect":{"Budget!B6":0},"tolerance":-1}]""")]
    [InlineData("""[{"name":"wrong","set":{"Budget!B6":1},"expect":{"Budget!B6":1}}]""")]
    public void Invalid_cases_never_pass(string json)
    {
        Assert.Equal(2, TestCases(json).Code);
    }

    [Fact]
    public void Cli_runs_all_cases_and_explains_mismatches()
    {
        var result = TestCases("""
            [
              {"name":"higher rent","set":{"Budget!B2":1350},"expect":{"Budget!F2":1190}},
              {"name":"original","expect":{"Budget!F2":1190}}
            ]
            """);
        Assert.Equal(1, result.Code);
        Assert.Contains("FAIL higher rent", result.Text);
        Assert.Contains("PASS original", result.Text);
        Assert.Contains("Budget!B6", result.Text);
        Assert.Contains("1040", result.Text);
    }

    [Fact]
    public void The_shipped_case_file_passes()
    {
        var path = Path.ChangeExtension(SampleTests.BudgetPath, "cases.json");
        var result = TestCases(File.ReadAllText(path));
        Assert.Equal(0, result.Code);
        Assert.Contains("2 passed, 0 failed", result.Text);
    }

    [Fact]
    public void Errors_are_distinct_from_text()
    {
        var result = TestCases("""
            [
              {"name":"no income","set":{"Budget!F1":0},"expect":{"Budget!F3":{"error":"#DIV/0!"}}},
              {"name":"literal","set":{"Budget!F1":0},"expect":{"Budget!F3":"#DIV/0!"}}
            ]
            """);
        Assert.Equal(1, result.Code);
        Assert.Contains("PASS no income", result.Text);
        Assert.Contains("FAIL literal", result.Text);
    }

    [Fact]
    public void Spill_outputs_cannot_be_overwritten()
    {
        var template = new Workbook();
        template.AddSheet("Sheet!One")["A1"].Formula = "=SEQUENCE(2)";
        var test = new ModelTest(template).Set("Sheet!One!A2", 5).Expect("Sheet!One!A2", 5);
        Assert.Throws<InvalidOperationException>(() => test.Run());
    }

    [Fact]
    public void Calculation_diagnostics_do_not_pass_as_valid_results()
    {
        var template = new Workbook();
        template.AddSheet("Test")["A1"].Formula = "=A1";
        var test = new ModelTest(template).Expect("Test!A1", 0);
        Assert.Throws<InvalidOperationException>(() => test.Run());
    }

    [Fact]
    public void Explain_shows_the_chain_of_calculated_inputs()
    {
        var output = new StringWriter();
        Assert.Equal(0, Cli.Command.Run(["explain", SampleTests.BudgetPath, "Budget!F2"], output));
        Assert.Contains("=F1-B6", output.ToString());
        Assert.Contains("=SUM(B2:B5)", output.ToString());
        Assert.Contains("Budget!B2", output.ToString());
    }

    private static (int Code, string Text) TestCases(string json)
    {
        var path = Path.GetTempFileName();
        try
        {
            File.WriteAllText(path, json);
            var output = new StringWriter();
            return (Cli.Command.Run(["test", SampleTests.BudgetPath, path], output), output.ToString());
        }
        finally { File.Delete(path); }
    }
}
