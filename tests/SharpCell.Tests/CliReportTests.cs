using System.Text.Json;
using System.Xml.Linq;
using SharpCell.Tests.Docs;
using SharpCell.Xlsx;

namespace SharpCell.Tests;

public class CliReportTests : IDisposable
{
    private readonly DirectoryInfo dir = Directory.CreateTempSubdirectory();
    private static string Pricing(string file) =>
        Path.GetFullPath(Path.Combine(Path.GetDirectoryName(SampleTests.BudgetPath)!, "..", "Pricing", file == "fixed-rate.xlsx" ? "../../tests/fixtures/pricing/fixed-rate.xlsx" : file));
    private string Temp(string file) => Path.Combine(dir.FullName, file);
    public void Dispose() => dir.Delete(true);

    [Fact]
    public void Generates_the_pricing_API_without_overwriting_existing_source()
    {
        string[] args = ["generate", Pricing("pricing.xlsx"), Pricing("pricing.mapping.json"), Temp("Quote.cs")];
        Assert.Equal(0, Cli.Command.Run(args, TextWriter.Null));
        Assert.Equal(File.ReadAllLines(Pricing("Quote.g.cs")), File.ReadAllLines(args[3]));
        Assert.Equal(2, Cli.Command.Run(args, TextWriter.Null));
    }

    [Fact]
    public void Pricing_scenarios_have_Excel_reference_values_and_report_a_broken_rate()
    {
        var invoice = XlsxReader.Load(Pricing("../../tests/corpus/excel/templates/invoice.xlsx"))["Invoice"];
        var result = Services.Pricing.Quote.Calculate(XlsxReader.Load(Pricing("pricing.xlsx")), new()
        {
            EngineeringHours = 160, EngineeringRate = 100, IntegrationHours = 40, IntegrationRate = 100,
            ConsultingHours = 22, ConsultingRate = 120, TaxRate = .19
        });
        Assert.Equal(invoice["H26"].Value.AsNumber(), result.Subtotal, 6);
        Assert.Equal(invoice["H27"].Value.AsNumber(), result.Tax, 6);
        Assert.Equal(invoice["H28"].Value.AsNumber(), result.Total, 6);
        using var data = JsonDocument.Parse(File.ReadAllText(Pricing("pricing.cases.json")));
        var cases = data.RootElement.EnumerateArray().ToArray();
        Assert.Equal(4, cases.Length);
        foreach (var (item, row) in cases.Zip(new[] { 15, 16, 17 }))
            Assert.Equal(invoice[$"H{row}"].Value.AsNumber(), item.GetProperty("expect").GetProperty("Quote!D5").GetDouble());
        foreach (var (row, address) in new[] { (26,"D8"), (27,"D9"), (28,"D10") })
            Assert.Equal(invoice[$"H{row}"].Value.AsNumber(), cases[3].GetProperty("expect").GetProperty("Quote!" + address).GetDouble(), 6);
        foreach (var name in new[] { "pricing", "fixed-rate" })
        {
            var code = Cli.Command.Run(["test", Pricing(name + ".xlsx"), Pricing("pricing.cases.json"),
                "--json", Temp(name + ".json"), "--junit", Temp(name + ".xml")], TextWriter.Null);
            Assert.Equal(name == "pricing" ? 0 : 1, code);
            using var report = JsonDocument.Parse(File.ReadAllText(Temp(name + ".json")));
            Assert.Equal(code, report.RootElement.GetProperty("exitCode").GetInt32());
            var xml = XDocument.Load(Temp(name + ".xml"));
            Assert.Equal(4, xml.Descendants("testcase").Count());
            Assert.Equal(code, xml.Descendants("failure").Count());
            if (code == 1)
            {
                var failure = report.RootElement.GetProperty("cases")[2].GetProperty("failures")[0];
                Assert.Equal(2640, failure.GetProperty("expected").GetDouble());
                Assert.Equal(2200, failure.GetProperty("actual").GetDouble());
            }
        }
    }

    [Fact]
    public void Json_stdout_is_parseable_for_diff_trace_and_errors()
    {
        foreach (var command in new[] { "diff", "explain", "test" })
        {
            var output = new StringWriter();
            var last = command switch { "diff" => Pricing("fixed-rate.xlsx"), "explain" => "Quote!D5", _ => Temp("missing") };
            int code = Cli.Command.Run([command, Pricing("pricing.xlsx"), last, "--json", "-"], output);
            Assert.Equal(command switch { "diff" => 1, "explain" => 0, _ => 2 }, code);
            using var doc = JsonDocument.Parse(output.ToString());
            var root = doc.RootElement;
            Assert.Equal(code, root.GetProperty("exitCode").GetInt32());
            if (code == 1) Assert.Equal("D5", root.GetProperty("changes")[0].GetProperty("address").GetString());
            if (code == 0) Assert.Equal(16000, root.GetProperty("cell").GetProperty("value").GetDouble());
            if (code == 2) Assert.True(root.TryGetProperty("error", out _));
        }
    }

    [Fact]
    public void Junit_escapes_names_and_reports_all_mismatches_in_one_case()
    {
        var cases = Temp("cases.json");
        File.WriteAllText(cases, """[{"name":"A & <B>\u0001","expect":{"Budget!F2":0,"Budget!B6":0}}]""");
        Assert.Equal(1, Cli.Command.Run(["test", SampleTests.BudgetPath, cases, "--junit", Temp("j.xml")], TextWriter.Null));
        var xml = XDocument.Load(Temp("j.xml"));
        Assert.Equal("A & <B> ", (string?)Assert.Single(xml.Descendants("testcase")).Attribute("name"));
        var text = Assert.Single(xml.Descendants("failure")).Value;
        Assert.Contains("Budget!B6", text);
        Assert.Contains("Budget!F2", text);
    }

    [Fact]
    public void Invalid_input_is_a_JUnit_error_and_report_paths_are_create_only()
    {
        var path = Temp("report.xml");
        string[] args = ["test", SampleTests.BudgetPath, Temp("missing"), "--junit", path];
        Assert.Equal(2, Cli.Command.Run(args, TextWriter.Null));
        Assert.Single(XDocument.Load(path).Descendants("error"));
        File.WriteAllText(path, "keep");
        Assert.Equal(2, Cli.Command.Run(args, TextWriter.Null));
        Assert.Equal("keep", File.ReadAllText(path));
    }
}
