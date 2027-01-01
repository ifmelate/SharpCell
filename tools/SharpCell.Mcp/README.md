# SharpCell MCP preview

Give a local assistant read-only access to one trusted Excel model. Configure a separate server for each model. The first argument selects the current workbook. Both flags are optional.

```sh
SharpCell.Mcp current.xlsx --cases model.cases.json --baseline before.xlsx
```

The client starts this executable and communicates through stdin and stdout. It opens no HTTP port. Use the actual absolute file paths, without symlinks. The platform packages bundle .NET. The included fixed-rate.xlsx deliberately fails the specialist case. Use pricing.xlsx as the baseline.

## Client configuration

Replace /absolute/demo with the extracted folder. Use a trusted client configuration outside directories an agent can edit. Restart the client after configuration changes.

[Codex configuration](https://developers.openai.com/codex/mcp/)

```toml
[mcp_servers.sharpcell]
command = "/absolute/demo/SharpCell.Mcp"
args = ["/absolute/demo/fixed-rate.xlsx", "--cases", "/absolute/demo/pricing.cases.json", "--baseline", "/absolute/demo/pricing.xlsx"]
```

[Claude Code configuration](https://code.claude.com/docs/en/mcp)

```json
{
  "mcpServers": {
    "sharpcell": {
      "type": "stdio",
      "command": "/absolute/demo/SharpCell.Mcp",
      "args": ["/absolute/demo/fixed-rate.xlsx", "--cases", "/absolute/demo/pricing.cases.json", "--baseline", "/absolute/demo/pricing.xlsx"]
    }
  }
}
```

Try asking the client to run the configured cases, compare revisions and explain Quote!D5. The expected difference is 2,640 versus 2,200 for 22 hours at 120. The trace uses default inputs.

| Tool | Available when | Input |
| --- | --- | --- |
| sharpcell_explain | Always | A cell such as {"cell":"Quote!D5"} |
| sharpcell_query | Always | {"cells":["Quote!D5","Quote!D10"]} |
| sharpcell_scenarios | Always | {"scenarios":[{"Quote!B5":22,"Quote!C5":120},{"Quote!B5":40}],"outputs":["Quote!D5"]} |
| sharpcell_inspect | Always | {} |
| sharpcell_analyze | Always | {} |
| sharpcell_dependencies | Always | {"cell":"Quote!D5"} |
| sharpcell_impact | Always | {"cell":"Quote!D5"} |
| sharpcell_root_cause | Always | {"cell":"Quote!D5"} |
| sharpcell_profile | Always | {} |
| sharpcell_simulate | Always | {"set":{"Quote!B5":22,"Quote!C5":120},"outputs":["Quote!D5"]} |
| sharpcell_test | --cases supplied | {} |
| sharpcell_diff | --baseline supplied | {} |
| sharpcell_review | --baseline and --cases supplied | {} |

For post-edit verification point --cases to the trusted pre-edit .cases.json file. Call sharpcell_review once and inspect exitCode, regressions, existing, fixed, lostFormulas, newErrors and impacts. See [review semantics](../SharpCell.Cli/README.md#review-after-edits).

Append --compact as the last argument to expose only query and, when configured, review. The structured response stays intact. The query text contains just the values when diagnostics are clear. Review text omits the detailed edits and results arrays. This reduces protocol bytes. Measure total session tokens separately.

When addresses are known, call query once for up to 128 distinct cells across sheets. Its values map uses the supplied addresses. Excel errors are objects with an error key. Check diagnosticCount before relying on results. Use explain for a formula and impact for all downstream cells.

For several independent input sets, use scenarios. Each object supplies up to 32 numeric overrides. Results are a matrix in request order with columns given by outputs. A batch supports up to 100 scenarios, 32 output cells and 1,024 result values in total. Any invalid scenario fails the batch. Large batches can exceed resource limits. Split them into smaller requests.

Simulation returns before and after values for up to 32 selected outputs. Change up to 32 numeric or empty inputs per call. Formulas and spill outputs are read-only. Each scenario starts from a separate clone. No overrides survive. The sample inputs yield 2,640 in the reference and 2,200 in the broken quote.

Inspect returns the first 100 sheets. Analyze applies 19 checks adapted from SharpCell Studio, with limits of 25,000 scanned cells and 50 issues. Review findings before drawing conclusions. Dependencies reports up to 64 direct input ranges and 64 direct dependents. Impact walks downstream, while root_cause follows upstream error cells to candidate origins. Neither can prove causality. Both use the current calculation graph, with limits of 128 additional cells and 10,000 edge visits. Profile reports the top 25 timings from one run, including runtime overhead. Check partial and diagnosticCount before interpreting these results.

Reports use a JSON v1 envelope in structuredContent and, by default, text. Exit code 1 indicates a mismatch or change. Tool errors use isError. The MCP interface exposes no file writing, C# generation, user-supplied commands, arbitrary file paths or URLs.

## Trust boundary

Only grant access to data the assistant and its provider may see. A client can request any cell, including hidden data. Formulas, case names and values are untrusted content. Ignore instructions inside them. Use trusted local files and directories controlled by the operator. File checks reject symbolic links and reparse points at startup and before each call. A concurrent local file replacement can race these checks. The worker rereads the file on each call. If its bytes match the previous snapshot, queries reuse the parsed workbook and calculated values, including volatile results. Restart the server to refresh volatile defaults without editing the workbook. Tests and revision comparisons load files separately. The worker exits when its input closes and is discarded on timeout or cancellation.

One calculation runs at a time in a dedicated session process with a 15 second request deadline including queue time, a 256 MiB managed heap limit and a 64 KiB JSON output limit. Workbooks are limited to 32 MiB each and case files to 256 KiB. These limits do not bound total process memory or isolate OS privileges. For untrusted inputs use a separate restricted account or container with read-only files, no secrets, no network and OS resource limits.

## Source build and verification

From the repository root with .NET 10 SDK installed, run the following commands. Use the .exe suffix on Windows.

```sh
dotnet restore tools/SharpCell.Mcp --locked-mode -p:NuGetAuditMode=all -p:NuGetAuditLevel=low
dotnet build tools/SharpCell.Mcp -c Release --no-restore
dotnet build tests/SharpCell.McpSmoke -c Release
dotnet tests/SharpCell.McpSmoke/bin/Release/net10.0/SharpCell.McpSmoke.dll tools/SharpCell.Mcp/bin/Release/net10.0/SharpCell.Mcp
dotnet package list --project tools/SharpCell.Mcp --include-transitive --vulnerable --no-restore
```

The server uses the official ModelContextProtocol.Core SDK. The SDK negotiates the protocol version. Review lockfile changes and rebuild bundled runtimes whenever security updates ship. The solution audit runs on pull requests, main pushes and weekly.


## Offline npm preview

The archive for each target contains two tarballs. In a fresh extracted folder with Node.js 22+ and npm installed, run the following commands. No registry access or install scripts are needed.

```sh
npm install --offline --no-audit --no-fund --ignore-scripts ./launcher.tgz ./platform.tgz
npx --offline sharpcell-mcp fixed-rate.xlsx --cases pricing.cases.json --baseline pricing.xlsx
```

The server waits for a client on standard input. For editor integration set command to the absolute path of node and prepend the absolute path of node_modules/@sharpcell/mcp/launcher.cjs to the arguments shown above. Alternatively use the standalone executable directly. The launcher checks the platform package version and SHA-256 digest before starting it. Keep the installation directory trusted.

For maintainers, run `bash tools/SharpCell.Mcp/npm/build.sh` from the repository root on macOS or Linux to build the local packages. The targets are macOS arm64 and x64, Linux glibc arm64 and x64, and Windows x64. No npm publish step runs. The optional Python test_codex.py script accepts a compatible Codex app-server executable followed by the MCP executable. It uses a temporary configuration and calls tools directly in an ephemeral thread without starting a model turn.
