# Does an agent benefit from SharpCell?

This small paired evaluation measures 24 answers across six workbook sessions per condition. The same Codex model, reasoning effort, workbook bytes and prompt are used on both sides. One side has local commands and Python. The other also has the read-only SharpCell MCP server. The prompt explicitly asks to use SharpCell when available. It measures assisted use, not spontaneous discovery.

## Local reference check

From the repository root on macOS or Linux, use Python 3.10+ and a built MCP executable. These checks are offline and run in CI.

```sh
python3 tools/ai-benchmark/test_benchmark.py
python3 tools/ai-benchmark/check_server.py tools/SharpCell.Mcp/bin/Release/net10.0/SharpCell.Mcp
```

The check calls the actual server over stdio with a fixed sequence of operations. It tests whether the tools can recover the references without a model. Keep this score separate from the model scores.

## Live comparison

The live run uses your signed-in Codex CLI, consumes model quota and sends prompts and selected workbook data to its model provider. Use the bundled fixtures only. No private workbook is needed. The CLI must support ephemeral JSON output, ignoring user config and per-run MCP overrides. Use absolute paths for executables and a fresh output directory. Set --model to a model available on your account if needed.

```sh
python3 tools/ai-benchmark/benchmark.py \
  --codex "$(command -v codex)" \
  --server "$PWD/tools/SharpCell.Mcp/bin/Release/net10.0/SharpCell.Mcp" \
  --model gpt-6.3-astra --out artifacts/ai-run
python3 tools/ai-benchmark/report.py artifacts/ai-run
```

Open report.html locally and expand each pair to compare answers. settings.json records the model, effort, CLI version and fingerprints. runs.jsonl records prompts, reference and submitted answers, file hashes, aggregate token counts, elapsed seconds and observed MCP tool names. Raw tool traces are discarded. Keep local failure messages private. summary.json and comparison.csv include complete pairs only. Check that all six pairs completed and that MCP calls were observed before interpreting a run. Re-run the entire comparison in a new directory if the environment changes.

## Questions and reference data

| Workbook | Questions | Source of truth |
| --- | --- | --- |
| Service quote | Formula edit, rate change, tax-inclusive total and downstream impact | Pricing fixtures and Excel invoice H17 and H28 |
| Monthly budget | Direct inputs, downstream impact, formula text and direct dependents | Manually reviewed formulas from the budget sample |
| Travel expenses | Category total, daily average, largest expense and trip length | Excel Overview E8, F9, C21, D33 |
| Periodic cash flows | NPV with different ranges and error propagation | Excel NPV K2, M3, N6, L9 |
| Irregular cash flows | XNPV with dates, mismatched ranges and negative returns | Excel XNPV Q2, S2, Q3, Q6 |
| Sales | Filtered minimum, maximum, average and sum | Excel database B28, C31, D32, E34 |

Excel references come from the [IronCalc corpus](../../tests/corpus/excel/SOURCE.md). The evaluator reads saved results before stripping formula caches from all worksheet XML in the supplied copies. The agent receives only the current book and, for pricing, a previous revision. The source fixtures remain unchanged. The intentionally faulty rate is in the previous revision. Numeric answers have absolute tolerance 0.000001. Lists are unordered and preserve duplicates. Formula and error strings must match exactly. Missing answers fail. Interrupted pairs are reported separately.

## Interpreting a result

Each session receives four related questions. Individual questions share context and are not independent time measurements. The starting condition alternates by workbook. Each turn starts a fresh CLI process with a temporary working directory, read-only sandbox, disabled web search, no subagents and no user configuration. This is not a hard data isolation boundary. The model can also know publicly available examples.

Elapsed time includes startup, tool calls and network latency. Total tokens are reported input plus output, with cached input included once. The cache-adjusted count subtracts cached input. Neither metric is a dollar cost. Inspect tool usage before attributing an answer to SharpCell. For example, an agent can inspect one sheet through MCP and calculate everything else in Python. Repeat with new workbooks and reversed order before making broad performance claims.

## Advanced workloads and version comparison

Add `--advanced` to benchmark.py for four additional paired sessions. Use a separate output directory. The generator creates deterministic XLSX files without cached formula results. These are synthetic workloads with known references. They are designed to separate spreadsheet size, graph depth, formula edits and scenario handling.

| Workbook | Workload | Reference |
| --- | --- | --- |
| Portfolio | 100,000 line formulas in 20 team sheets plus a summary | Excel invoice H15:H17 and H28, with hours split across teams |
| Revision | 10,000 line formulas per revision, a single hard-coded rate with unchanged default totals | Generator edit at Team_07!B321 and invoice H28 |
| Propagation | Two distinct errors in 100 rows, including a downstream branch | Known graph edges and NPV B9 |
| Discounts | Four independent rate and cash-flow scenarios | Excel NPV M2, M6, M9 and L2 |

The separate offline server check also submits one batch of 100 scenarios, repeating the four validated sets 25 times. This checks ordering and isolation, not 100 distinct business assumptions. The two evaluation tracks have different inputs and must be reported separately.

```sh
python3 -m unittest discover -s tools/ai-benchmark
python3 tools/ai-benchmark/check_server.py tools/SharpCell.Mcp/bin/Release/net10.0/SharpCell.Mcp --advanced
python3 tools/ai-benchmark/compare.py artifacts/ai-run-before artifacts/ai-run-after
```

The comparator requires matching question texts, reference answers, input hashes, model, effort, timeout, CLI version and session order. It writes versions.json in the newer directory with the two controls, both MCP runs, percentage changes and any answers that regressed or improved. Compare two runs of the same track. A single observed difference in wall time can reflect host load or model latency.

## Public financial models

Use the capital structure spreadsheet and two FCFF valuations by [Aswath Damodaran at NYU Stern](https://pages.stern.nyu.edu/~adamodar/New_Home_Page/spreadsh.htm). The files stay local in ignored artifacts. Fetch checks pinned SHA-256 hashes. Review upstream changes before updating them. Four formula outputs per workbook use the original Excel caches as references. All worksheet formula caches are stripped from the copies used for calculation.

```sh
server=tools/SharpCell.Mcp/bin/Release/net10.0/SharpCell.Mcp
python3 tools/ai-benchmark/finance.py --fetch
python3 tools/ai-benchmark/check_finance.py "$server"
```

The second command checks all 12 results in both MCP modes and checks the pricing regression. It prints response sizes in UTF-8 bytes including JSON-RPC framing. Neither step requires an AI account.

The optional live experiment sends prompts and model-visible workbook data to the configured AI provider and consumes quota. Use public inputs only. Choose a new output directory and available Codex model IDs.

```sh
python3 tools/ai-benchmark/finance.py --server "$server" --models gpt-6.3-astra gpt-6.2-astra --rounds 2 --out artifacts/public-run
python3 tools/ai-benchmark/finance_report.py artifacts/public-run
```

Open index.html alongside trials.csv, summary.json, settings.json and runs.jsonl. Both conditions use MCP with the same four requested addresses per session. Paired runs alternate order. Exclude both sessions from totals on execution error. Duplicate, missing or unmatched trials invalidate the report. Compare total tokens and tokens excluding cached input separately. This measures known-address calculations only.

The first local run yielded 48/48 in each condition. Full used 392,234 total tokens (44,486 excluding cached input). Compact used 473,859 (43,700 excluding cached input). The two rounds provide insufficient evidence of systematic savings. Keep full as the default. Run deterministic CLI checks before involving a model.
