using System.Text.Json;
using System.Xml.Linq;
using SharpCell.Tests.Docs;
using SharpCell.Xlsx;

namespace SharpCell.Tests;

public sealed class CliReviewTests : IDisposable
{
    private readonly DirectoryInfo dir = Directory.CreateTempSubdirectory();
    private static readonly string Root = Path.GetFullPath(Path.Combine(Path.GetDirectoryName(SampleTests.BudgetPath)!, "../.."));
    private static readonly string Good = Path.Combine(Root, "samples/Pricing/pricing.xlsx");
    private static readonly string Bad = Path.Combine(Root, "tests/fixtures/pricing/fixed-rate.xlsx");
    private static readonly string Cases = Path.Combine(Root, "samples/Pricing/pricing.cases.json");
    private string Temp(string file) => Path.Combine(dir.FullName, file);
    public void Dispose() => dir.Delete(true);

    private JsonElement Review(string before, string after, string suite, int code)
    {
        var output = new StringWriter();
        Assert.Equal(code, Cli.Command.Run(["review", before, after, suite, "--json", "-"], output));
        return JsonSerializer.Deserialize<JsonElement>(output.ToString());
    }

    [Fact]
    public void Distinguishes_new_existing_and_fixed_mismatches()
    {
        var regression = Review(Good, Bad, Cases, 1);
        Assert.Equal(1, regression.GetProperty("regressions").GetInt32());
        var item = regression.GetProperty("impacts")[0];
        Assert.Equal(-440, item.GetProperty("delta").GetDouble());
        Assert.Equal(-100.0/6, item.GetProperty("percent").GetDouble(), 6);
        Assert.Equal("Specialist rate", item.GetProperty("scenario").GetString());
        Assert.Equal("Quote!D5", item.GetProperty("sources")[0].GetString());
        Assert.Equal(1, Review(Bad, Good, Cases, 0).GetProperty("fixed").GetInt32());
        var existing = Review(Bad, Bad, Cases, 1);
        Assert.Equal(0, existing.GetProperty("regressions").GetInt32());
        Assert.Equal(1, existing.GetProperty("existing").GetInt32());
        Assert.Equal(0, Review(Good, Good, Cases, 0).GetProperty("impacts").GetArrayLength());
        Assert.Equal(2, Review(Good, Bad, Temp("missing"), 2).GetProperty("exitCode").GetInt32());
    }

    [Fact]
    public void Traces_the_total_back_to_a_rate_edit_and_reports_junit()
    {
        // Swap two invoice lines. The reference total is still Excel's invoice H28.
        File.WriteAllText(Temp("swap.json"), """
            [{"name":"Swap","set":{"Quote!B5":22,"Quote!C5":120,"Quote!B7":160,"Quote!C7":100},
              "expect":{"Quote!D10":26941.60},"tolerance":0.000001}]
            """);
        var impact = Review(Good, Bad, Temp("swap.json"), 1).GetProperty("impacts")[0];
        Assert.Equal("Quote!D10", impact.GetProperty("cell").GetString());
        Assert.Equal("Quote!D5", impact.GetProperty("sources")[0].GetString());
        Assert.Equal(1, Cli.Command.Run(["review", Good, Bad, Temp("swap.json"), "--junit", Temp("review.xml")], TextWriter.Null));
        Assert.Single(XDocument.Load(Temp("review.xml")).Descendants("failure"));
    }

    [Fact]
    public void Replacing_a_formula_with_its_current_value_requires_review()
    {
        var book = XlsxReader.Load(Good);
        book.Recalculate();
        var cell = book["Quote"]["D10"];
        cell.Value = cell.Value;
        book.Recalculate();
        XlsxWriter.Save(book, Temp("frozen.xlsx"));
        var result = Review(Good, Temp("frozen.xlsx"), Cases, 1);
        Assert.Equal(1, result.GetProperty("lostFormulas").GetInt32());
        Assert.Equal(0, result.GetProperty("regressions").GetInt32());
    }
}
