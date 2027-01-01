using Business.Models;
using SharpCell.Models;
using SharpCell.Tests.Docs;
using SharpCell.Xlsx;

namespace SharpCell.Tests;

public class ModelGeneratorTests
{
    private static string Sample(string name) =>
        Path.Combine(Path.GetDirectoryName(SampleTests.BudgetPath)!, "..", "SharpCell.ModelGen", name);
    private static string Mapping => File.ReadAllText(Sample("budget.mapping.json"));

    [Fact]
    public void The_checked_in_class_matches_the_generated_code()
    {
        var book = XlsxReader.Load(SampleTests.BudgetPath);
        var code = ModelGenerator.Generate(book, Mapping);
        Assert.Equal(File.ReadAllText(Sample("Budget.g.cs")).ReplaceLineEndings("\n"), code);
    }

    [Fact]
    public void The_generated_example_runs_on_a_copy()
    {
        var template = XlsxReader.Load(SampleTests.BudgetPath, new XlsxLoadOptions());
        var result = Budget.Calculate(template, new Budget.Inputs { Rent = 1350 });
        Assert.Equal(1960, result.Total);
        Assert.Equal(1040, result.Remaining);
        Assert.Equal("Rent", result.Category);
        Assert.Equal(1200, template["Budget"]["B2"].Value.AsNumber());
    }

    [Fact]
    public void The_generated_class_checks_input_and_output_types_on_subsequent_workbooks()
    {
        var template = XlsxReader.Load(SampleTests.BudgetPath);
        var sheet = template["Budget"];
        var inputs = new Budget.Inputs { Rent = 1350 };
        Assert.Throws<ArgumentOutOfRangeException>(() => Budget.Calculate(template, new Budget.Inputs { Rent = double.NaN }));
        sheet["B2"].Formula = "=1";
        Assert.Throws<InvalidOperationException>(() => Budget.Calculate(template, inputs));
        sheet["B2"].Value = "text";
        Assert.Throws<InvalidOperationException>(() => Budget.Calculate(template, inputs));
        sheet["B2"].Value = 1200;
        sheet["F2"].Formula = "=1/0";
        var failure = Assert.Throws<InvalidOperationException>(() => Budget.Calculate(template, inputs));
        Assert.Contains("Budget!F2", failure.Message);
    }

    [Fact]
    public void Cli_writes_new_source_and_never_overwrites_an_existing_file()
    {
        string path = Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.cs");
        try
        {
            string[] args = [SampleTests.BudgetPath, Sample("budget.mapping.json"), path];
            Assert.Equal(0, ModelGen.Command.Run(args, TextWriter.Null));
            Assert.Equal(File.ReadAllText(Sample("Budget.g.cs")).ReplaceLineEndings("\n"), File.ReadAllText(path));
            File.WriteAllText(path, "existing");
            Assert.Equal(2, ModelGen.Command.Run(args, TextWriter.Null));
            Assert.Equal("existing", File.ReadAllText(path));
        }
        finally { File.Delete(path); }
    }

    [Theory]
    [InlineData("Rent", "Rent } public class Attack {")]
    [InlineData("Rent", "Inputs")]
    [InlineData("Rent", "GetType")]
    [InlineData("Business.Models", "Business..Models")]
    [InlineData("Business.Models", "Business.class")]
    [InlineData("number", "double")]
    [InlineData("Budget!B2", "Budget!B6")]
    [InlineData("Budget!B2", "Budget!A2")]
    [InlineData("Budget!F2", "Budget!b6")]
    [InlineData("Budget!F2", "Missing!B2")]
    [InlineData("Budget!F2", "Budget!B2:B3")]
    [InlineData("outputs", "output")]
    [InlineData("\"Rent\":", "\"Rent\":{\"cell\":\"Budget!B3\",\"type\":\"number\"},\"Rent\":")]
    public void Rejects_unsafe_names_invalid_shapes_and_type_mismatches(string before, string after)
    {
        var book = XlsxReader.Load(SampleTests.BudgetPath);
        Assert.Throws<FormatException>(() => ModelGenerator.Generate(book, Mapping.Replace(before, after)));
    }

    [Fact]
    public void Sheet_names_stay_inside_string_literals()
    {
        var book = new Workbook();
        var sheet = book.AddSheet("Sheet\"!One");
        sheet["A1"].Value = true;
        var code = ModelGenerator.Generate(book, """
            {"namespace":"Demo","class":"Flags","inputs":{},
             "outputs":{"Flag":{"type":"boolean","cell":"Sheet\u0022!One!A1"}}}
            """);
        Assert.DoesNotContain("Sheet\"!One", code);
        Assert.Contains("bool Flag", code);
    }
}
