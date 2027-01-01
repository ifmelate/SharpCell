"""Build an offline, inspectable report from paired Codex runs."""
import argparse
import csv
from collections import Counter
from html import escape
import json
from pathlib import Path

MODES = ('plain', 'mcp')


def group(rows):
    groups = {}
    for row in rows:
        mode = row['mode']
        pair = groups.setdefault(row['suite'], {})
        if mode not in MODES or mode in pair:
            raise ValueError('Invalid or duplicate run')
        pair[mode] = row
    return groups


def summarize(rows):
    stats = dict(pairs=0, questions=0, both=0, only_plain=0, only_mcp=0, neither=0, excluded=[],
                 mcp_sessions_with_calls=0, tool_counts=Counter())
    for mode in MODES:
        stats[mode] = dict(seconds=0, tokens=0, cached=0, noncached=0, score=0, calls=0, failed_calls=0)
    for name, pair in group(rows).items():
        if len(pair) != 2 or any('error' in row for row in pair.values()):
            stats['excluded'].append(name)
            continue
        a, b = pair['plain'], pair['mcp']
        if any(a[k] != b[k] for k in ('files','prompt','truth')) or a['calls']:
            raise ValueError(f'Unmatched inputs or contaminated control in {name}')
        stats['pairs'] += 1
        stats['questions'] += len(a['truth'])
        stats['mcp_sessions_with_calls'] += int(b['calls'] > 0)
        stats['tool_counts'].update(b.get('tools', []))
        for mode, row in pair.items():
            dest = stats[mode]
            for metric in ('seconds','tokens','cached','calls','score','failed_calls'):
                dest[metric] += row.get(metric, 0)
            dest['noncached'] += row['tokens'] - row['cached']
            dest['seconds'] = round(dest['seconds'], 2)
        for k in a['truth']:
            stats[['neither','only_plain','only_mcp','both'][a['checks'][k] + 2*b['checks'][k]]] += 1
    return stats


def html(settings, rows, stats):
    def safe(x):
        return escape(str(x))

    def show(x):
        return safe(json.dumps(x, ensure_ascii=False))

    def item(row, k):
        cls = 'ok' if row['checks'][k] else 'miss'
        icon = '✓' if cls == 'ok' else '✗'
        return f'<td class="{cls}">{icon} {show(row["answers"].get(k))}</td>'

    title = 'SharpCell · Agent benchmark'
    body = [f'''<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1"><title>{title}</title>
<style>
*{{box-sizing:border-box}}body{{background:#f4f6f7;color:#162e41;font:16px/1.5 system-ui;margin:0 auto;padding:4vw;max-width:1120px}}
h1{{font-size:clamp(28px,4vw,48px);letter-spacing:-.04em;margin:8px 0}}
small,aside{{color:#486175}}aside{{font-size:14px;margin:20px 0}}section,details{{background:white;border:1px solid #dce5eb;border-radius:12px;padding:18px;margin:12px 0;overflow:auto}}
table{{width:100%;border-collapse:collapse;font-variant-numeric:tabular-nums}}td,th{{text-align:left;padding:9px;border-bottom:1px solid #e5ecf1;vertical-align:top}}th{{font-size:13px;color:#516779}}
summary{{cursor:pointer;font-weight:650}}summary span{{float:right;color:#336472;font-weight:450}}.ok{{color:#056557}}.miss{{color:#ac321f;background:#fff0eb}}code{{overflow-wrap:anywhere}}details table{{min-width:660px;font-size:14px}}details td:first-child{{width:38%}}h2{{margin:26px 0 0}}
</style><body><small>SHARPCELL &nbsp; / &nbsp; {safe(settings['model'])} · {safe(settings['effort'])} · {safe(settings['codex'])}</small>
<h1>Does MCP help on these workbooks?</h1>
<p>{stats['questions']} scored questions · {stats['pairs']} complete pairs · {stats['mcp_sessions_with_calls']} MCP sessions with recorded calls</p>
<section><table><tr><th>Measure</th><th>Codex alone</th><th>Codex + SharpCell</th><th>Change</th></tr>''']
    for metric, label in [('score','Correct answers'),('seconds','Elapsed seconds'),('tokens','Total tokens'),
                          ('cached','Cached input tokens'),('noncached','Total less cached input'),('calls','MCP calls')]:
        a, b = [stats[m][metric] for m in MODES]
        change = f'{(b/a-1):+.1%}' if a and metric != 'score' else f'{b-a:+,}'
        body.append(f'<tr><td>{label}</td><td>{a:,}</td><td>{b:,}</td><td>{change}</td></tr>')
    body.append(f'''</table></section>
<p>Both correct {stats['both']} · Only Codex alone {stats['only_plain']} · Only with MCP {stats['only_mcp']} · Neither {stats['neither']}</p>
<aside>Time includes process startup and tool calls. Each session answers four questions. Total tokens include cached inputs.
Subtracting cached input is a volume measure, not a price. One run per condition cannot establish statistical significance.
Incomplete pairs are excluded from both columns.</aside><h2>Review individual answers</h2>''')
    for key, pair in group(rows).items():
        if key in stats['excluded']:
            body.append(f'<p class="miss">{safe(key)} · incomplete pair</p>')
            continue
        a,b = [pair[m] for m in MODES]
        count = len(a['truth'])
        body.append(f'''<details><summary>{safe(key.title())} <span>{a['score']}/{count} → {b['score']}/{count}</span></summary>
<p>Elapsed {a['seconds']} → {b['seconds']} s · Tokens {a['tokens']:,} → {b['tokens']:,} · MCP calls {b['calls']}</p>
<table><tr><th>Question</th><th>Reference</th><th>Codex alone</th><th>Codex + MCP</th></tr>''')
        for k, question in zip(a['truth'], a['prompt'].splitlines()[1:], strict=True):
            body.append(f'<tr><td>{safe(question)}</td><td>{show(a["truth"][k])}</td>{item(a,k)}{item(b,k)}</tr>')
        tools = ', '.join(f'{name} × {n}' for name,n in Counter(b['tools']).items()) or 'None'
        body.append(f'</table><p><code>{safe(tools)}</code></p></details>')
    body.append('''<aside>Numeric tolerance ±0.000001. Addresses are compared as unordered lists.
Numeric results and Excel errors come from Excel-saved reference values. Structural answers use the source formulas.
Both sessions see the same inputs with formula caches removed. The prompt requests MCP when available.
The first mode alternates by workbook. Questions within a workbook share context.</aside></body></html>''')
    return ''.join(body)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('folder', type=Path)
    folder = parser.parse_args().folder
    settings = json.loads((folder/'settings.json').read_text())
    rows = [json.loads(line) for line in (folder/'runs.jsonl').read_text().splitlines()]
    stats = summarize(rows)
    text = json.dumps(stats, indent=2)
    (folder/'summary.json').write_text(text + '\n')
    (folder/'report.html').write_text(html(settings, rows, stats))
    with (folder/'comparison.csv').open('w', newline='') as file:
        writer = csv.writer(file)
        writer.writerow(['Workbook', 'Mode', 'Score', 'Questions', 'Seconds', 'Tokens', 'Cached input',
                         'Total minus cached', 'SharpCell calls', 'Failed calls'])
        for name, pair in group(rows).items():
            if name in stats['excluded']:
                continue
            for mode in MODES:
                row = pair[mode]
                writer.writerow([name, mode, row['score'], len(row['truth']), row['seconds'], row['tokens'],
                                 row['cached'], row['tokens']-row['cached'], row['calls'], row['failed_calls']])
    print(text)
