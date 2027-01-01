using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using System.Text.Json;

using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(60));
var token = timeout.Token;
var cli = Path.GetFullPath(args.Single());
string good = Path.GetFullPath("samples/Pricing/pricing.xlsx");
string bad = Path.GetFullPath("tests/fixtures/pricing/fixed-rate.xlsx");
string cases = Path.GetFullPath("samples/Pricing/pricing.cases.json");
static void Check(bool ok)
{
    if (!ok) throw new InvalidOperationException("Unexpected MCP response");
}

async Task<McpClient> Start(params string[] files) =>
    await McpClient.CreateAsync(new StdioClientTransport(new()
    {
        Command = cli, Arguments = files, StandardErrorLines = Console.Error.WriteLine
    }), cancellationToken: token);

await using var client = await Start(bad, "--cases", cases, "--baseline", good);
Console.WriteLine($"Negotiated MCP {client.NegotiatedProtocolVersion}");
var tools = await client.ListToolsAsync(cancellationToken: token);
Check(tools.Count == 13 && tools.All(t => t.ProtocolTool.Annotations?.ReadOnlyHint == true &&
    t.ProtocolTool.OutputSchema is not null));
async Task<JsonElement> Run(string name, Dictionary<string,object?>? input = null)
{
    var result = await client.CallToolAsync(name, input, cancellationToken: token);
    Check(result.IsError != true && result.StructuredContent != null);
    var json = result.StructuredContent!.Value;
    Check(JsonElement.DeepEquals(json, JsonDocument.Parse(((TextContentBlock)result.Content.Single()).Text).RootElement));
    return json;
}
var review = await Run("sharpcell_review");
Check(review.GetProperty("regressions").GetInt32() == 1);
await using var shortReview = await Start(bad, "--cases", cases, "--baseline", good, "--compact");
Check((await shortReview.ListToolsAsync(cancellationToken: token)).Count == 2);
var brief = await shortReview.CallToolAsync("sharpcell_review", cancellationToken: token);
Check(JsonElement.DeepEquals(review, brief.StructuredContent!.Value));
var summary = ((TextContentBlock)brief.Content.Single()).Text;
Check(summary.Contains("Quote!D5") && summary.Length < review.GetRawText().Length);
Check((await Run("sharpcell_test")).GetProperty("failed").GetInt32() == 1);
Check((await Run("sharpcell_diff")).GetProperty("changes")[0].GetProperty("address").GetString() == "D5");
Check((await Run("sharpcell_explain", new() { ["cell"] = "Quote!D5" })).GetProperty("cell").GetProperty("formula").GetString()!.Contains("100"));
foreach (var (tool, key, value) in new[] {
    ("sharpcell_test","path","../../secret.xlsx"), ("sharpcell_explain","cell","--json"),
    ("sharpcell_explain","cell","Quote!Z99999999"), ("sharpcell_explain","cell","Missing!A1") })
{
    var error = await client.CallToolAsync(tool, new Dictionary<string,object?> { [key] = value }, cancellationToken: token);
    Check(error.IsError == true && !JsonSerializer.Serialize(error).Contains(Path.GetDirectoryName(good)!));
}
await using var minimal = await Start(good);
Check((await minimal.ListToolsAsync(cancellationToken: token)).Count == 10);
await using var compact = await Start(good, "--compact");
var shortTools = await compact.ListToolsAsync(cancellationToken: token);
Check(shortTools.Single().Name == "sharpcell_query");
var shortResult = await compact.CallToolAsync("sharpcell_query", new Dictionary<string,object?> {
    ["cells"] = new[]{"Quote!D5","Quote!D10"} }, cancellationToken: token);
Check(shortResult.StructuredContent!.Value.GetProperty("values").GetProperty("Quote!D5").GetDouble() == 16000);
Check(((TextContentBlock)shortResult.Content.Single()).Text.Length < shortResult.StructuredContent.Value.GetRawText().Length);
var d5 = new Dictionary<string,object?> { ["cell"] = "Quote!D5" };
Check((await Run("sharpcell_inspect")).GetProperty("sheets")[0].GetProperty("name").GetString() == "Quote");
Check((await Run("sharpcell_dependencies", d5)).GetProperty("inputs").GetArrayLength() == 1);
Check((await Run("sharpcell_impact", d5)).GetProperty("affected").EnumerateArray().Any(x => x.GetString() == "Quote!D10"));
Check((await Run("sharpcell_root_cause", d5)).GetProperty("candidates").GetArrayLength() == 0);
Check((await Run("sharpcell_profile")).GetProperty("timings").GetArrayLength() == 6);
var changes = new Dictionary<string,object?> {
    ["set"] = new Dictionary<string,double> { ["Quote!B5"] = 22, ["Quote!C5"] = 120 },
    ["outputs"] = new[] { "Quote!D5" }
};
var cells = new Dictionary<string, object?> { ["cells"] = new[] { "Quote!D5", "Quote!D10" } };
var batch = new Dictionary<string, object?> {
    ["scenarios"] = new[] { changes["set"], new Dictionary<string,double> { ["Quote!B5"] = 40 } },
    ["outputs"] = changes["outputs"]
};
var scenarioReport = (await minimal.CallToolAsync("sharpcell_scenarios", batch, cancellationToken: token)).StructuredContent!.Value;
Check(scenarioReport.GetProperty("rows")[0][0].GetDouble() == 2640);
Check(scenarioReport.GetProperty("rows")[1][0].GetDouble() == 4000);
var read = (await minimal.CallToolAsync("sharpcell_query", cells, cancellationToken: token)).StructuredContent!.Value;
Check(read.GetProperty("values").GetProperty("Quote!D5").GetDouble() == 16000);
Check(read.GetProperty("values").GetProperty("Quote!D10").GetDouble() == 26941.60);
foreach (var list in new[] { Array.Empty<string>(), new[] { "Quote!D5", "quote!d5" },
    Enumerable.Range(1,129).Select(i => $"Quote!B{i}").ToArray() })
    Check((await client.CallToolAsync("sharpcell_query", new Dictionary<string, object?> { ["cells"] = list }, cancellationToken: token)).IsError == true);
batch["scenarios"] = new[] { new Dictionary<string,double> { ["Quote!D5"] = 1 } };
Check((await client.CallToolAsync("sharpcell_scenarios", batch, cancellationToken: token)).IsError == true);
var simulation = await minimal.CallToolAsync("sharpcell_simulate", changes, cancellationToken: token);
Check(simulation.StructuredContent!.Value.GetProperty("results")[0].GetProperty("after").GetDouble() == 2640);
Check((await Run("sharpcell_simulate", changes)).GetProperty("results")[0].GetProperty("after").GetDouble() == 2200);
Check((await Run("sharpcell_explain", d5)).GetProperty("cell").GetProperty("value").GetDouble() == 16000);
foreach (var key in new[] { "Quote!D5", "Quote!B0", "Other!C5" })
{
    changes["set"] = new Dictionary<string,double> { [key] = 3 };
    Check((await client.CallToolAsync("sharpcell_simulate", changes, cancellationToken: token)).IsError == true);
}
var scratch = Directory.CreateDirectory(Path.Combine("artifacts", Guid.NewGuid().ToString("N")));
try
{
    var errors = Path.Combine(scratch.FullName, "errors.xlsx");
    var workbook = new SharpCell.Workbook();
    var sheet = workbook.AddSheet("Sheet");
    sheet["A1"].Formula = "=1/0";
    sheet["A2"].Formula = "=A1+1";
    workbook.Recalculate();
    SharpCell.Xlsx.XlsxWriter.Save(workbook, errors);
    await using var faulty = await Start(errors);
    var cause = await faulty.CallToolAsync("sharpcell_root_cause", new Dictionary<string,object?> { ["cell"] = "Sheet!A2" }, cancellationToken: token);
    Check(cause.StructuredContent!.Value.GetProperty("candidates")[0].GetString() == "Sheet!A1");
    var analysis = await faulty.CallToolAsync("sharpcell_analyze", cancellationToken: token);
    Check(analysis.StructuredContent!.Value.GetProperty("issues")[0].GetProperty("id").GetString() == "SC001");
    var model = Path.Combine(scratch.FullName, "trusted quote.xlsx");
    var suite = Path.Combine(scratch.FullName, "quote.cases.json");
    File.Copy(good, model);
    File.Copy(cases, suite);
    await using var bounded = await Start(model, "--cases", suite);
    var graph = (await bounded.CallToolAsync("sharpcell_dependencies", d5, cancellationToken: token)).StructuredContent!.Value;
    Check(graph.GetProperty("inputs").GetArrayLength() == 2);
    var modified = File.GetLastWriteTimeUtc(model);
    File.Copy(bad, model, true);
    File.SetLastWriteTimeUtc(model, modified);
    graph = (await bounded.CallToolAsync("sharpcell_dependencies", d5, cancellationToken: token)).StructuredContent!.Value;
    Check(graph.GetProperty("inputs").GetArrayLength() == 1);
    File.Copy(good, model, true);
    var pass = await bounded.CallToolAsync("sharpcell_test", cancellationToken: token);
    Check(pass.StructuredContent!.Value.GetProperty("passed").GetInt32() == 4);
    File.WriteAllBytes(suite, new byte[262145]);
    Check((await bounded.CallToolAsync("sharpcell_test", cancellationToken: token)).IsError == true);
    File.Copy(cases, suite, true);
    if (!OperatingSystem.IsWindows())
    {
        File.Delete(model);
        File.CreateSymbolicLink(model, bad);
        Check((await bounded.CallToolAsync("sharpcell_test", cancellationToken: token)).IsError == true);
    }
}
finally { scratch.Delete(true); }
Console.WriteLine("MCP smoke tests passed");
