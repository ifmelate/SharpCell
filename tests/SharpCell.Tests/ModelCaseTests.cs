using SharpCell.Testing;

namespace SharpCell.Tests;

public class ModelCaseTests
{
    [Fact]
    public void Reads_the_cli_format_and_keeps_each_failure_in_its_own_calculated_copy()
    {
        var book = new Workbook();
        var sheet = book.AddSheet("Data");
        sheet["A1"].Value = 2;
        sheet["B1"].Formula = "=A1*2";
        var cases = ModelCase.Read(book, """
            [
              {"name":"override","set":{"Data!A1":5},"expect":{"Data!B1":4}},
              {"name":"baseline","expect":{"Data!B1":4.01},"tolerance":0.1}
            ]
            """);
        Assert.Equal(["override", "baseline"], cases.Select(c => c.Name));
        var failure = Assert.Single(cases[0].Run());
        Assert.NotSame(book, failure.Cell.Worksheet.Workbook);
        Assert.Equal(10, failure.Cell.Value.AsNumber());
        Assert.Equal(5, failure.Cell.Worksheet["A1"].Value.AsNumber());
        Assert.Empty(cases[1].Run());
        Assert.Equal(2, sheet["A1"].Value.AsNumber());
        Assert.Throws<OperationCanceledException>(() => cases[0].Run(new CancellationToken(true)));
    }

    [Theory]
    [InlineData("[]")]
    [InlineData("""[{"name":"one","expect":{}}]""")]
    [InlineData("""[{"name":"one","expect":{"Data!A1":1}},{"name":"one","expect":{"Data!A1":2}}]""")]
    [InlineData("""[{"name":"one","expect":{"Data!A1":1,"Data!a1":2}}]""")]
    public void Rejects_ambiguous_or_empty_tests_before_execution(string json)
    {
        var book = new Workbook();
        book.AddSheet("Data");
        Assert.Throws<FormatException>(() => ModelCase.Read(book, json));
    }
}
