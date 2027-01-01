"""Summarize complete pairs and retain rejected trials for inspection."""
import csv
from html import escape
import json
from pathlib import Path
import sys
import benchmark
from finance import MODELS, BASE

MODES = ('full', 'compact')


def summarize(settings, runs):
    expected = {(m, r, k, mode) for m in settings['models']
                for r in range(1, settings['rounds']+1) for k in MODELS for mode in MODES}
    records = {}
    for row in runs:
        key = tuple(row[f] for f in ('model','repeat','suite','mode'))
        if key in records or key not in expected:
            raise ValueError(f'Unexpected trial {key}')
        records[key] = row
    if set(records) != expected:
        raise ValueError('Incomplete run matrix')
    valid = []
    rejected = []
    for key in sorted({k[:3] for k in expected}):
        pair = [records[key+(mode,)] for mode in MODES]
        if any(pair[0][f] != pair[1][f] for f in ('files','truth','prompt')):
            raise ValueError(f'Unmatched pair {key}')
        if any('error' in row for row in pair):
            rejected.append(key)
            continue
        for row in pair:
            if set(row['truth']) != set('abcd'):
                raise ValueError('Missing reference answers')
            row['score'] = sum(benchmark.correct(row['answers'].get(k), v) for k,v in row['truth'].items())
            row['uncached'] = row['tokens'] - row['cached']
        valid.extend(pair)
    groups = []
    for model in [*settings['models'], 'All']:
        for mode in MODES:
            rows = [r for r in valid if (model == 'All' or r['model']==model) and r['mode']==mode]
            totals = {k:sum(r[k] for r in rows) for k in ('score','tokens','cached','uncached','calls','failed_calls')}
            groups.append(dict(model=model, mode=mode, answers=len(rows)*4, **totals,
                               seconds=round(sum(r['seconds'] for r in rows),2)))
    return dict(pairs=len(valid)//2, rejected=rejected, totals=groups)


def report(folder):
    settings = json.loads((folder/'settings.json').read_text())
    rows = list(map(json.loads,(folder/'runs.jsonl').read_text().splitlines()))
    result = summarize(settings, rows)
    (folder/'summary.json').write_text(json.dumps(result, indent=2))
    fields = ['model','suite','repeat','mode','score','tokens','cached','uncached','calls','failed_calls','seconds','error']
    with (folder/'trials.csv').open('w',newline='') as stream:
        writer = csv.DictWriter(stream,fieldnames=fields,extrasaction='ignore')
        writer.writeheader()
        writer.writerows(rows)

    def table(items, names):
        head = ''.join(f'<th>{escape(k)}</th>' for k in names)
        body = ''.join('<tr>'+''.join(f'<td>{escape(str(row.get(k,"")))}</td>' for k in names)+'</tr>' for row in items)
        return f'<div><table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>'

    full, compact = result['totals'][-2:]
    def change(field):
        return f"{100*(compact[field]/full[field]-1):+.1f}%" if full[field] else 'N/A'
    page = f"""<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width">
<title>SharpCell | Public financial models</title><style>
body{{font:16px/1.55 system-ui;margin:4% auto;padding:0 3%;max-width:1180px;color:#14304a}}
h1{{line-height:1.1}} b,a{{color:#087565}}div{{overflow:auto}}table{{width:100%;border-collapse:collapse;font-size:14px}}
th,td{{padding:8px;text-align:right;white-space:nowrap}}tr:nth-child(even),th{{background:#edf5f5}}
td:first-child,th:first-child{{text-align:left}}summary{{cursor:pointer;padding:15px 0}}</style>
<b>SHARPCELL / MCP</b><h1>Public financial models</h1>
<p>{result['pairs']} matched pairs · {len(result['rejected'])} pairs excluded due to execution errors · {settings['rounds']} rounds · {escape(settings['codex'])}</p>
<h2>Compact vs full</h2><p>Total tokens <b>{change('tokens')}</b> · Excluding cached input <b>{change('uncached')}</b></p>
{table(result['totals'], full.keys())}
<p>Score counts correct answers. Both modes use MCP. Each session asks for four known outputs on one workbook after stripping formula caches. The order alternates across rounds. Excel reference values use an absolute tolerance of 0.000001.</p>
<p>Tokens include input and output across the session. Uncached excludes cached input. Timing and cache reuse vary. This small sample does not estimate monetary cost or performance on arbitrary edits.</p>
<details><summary>Session data</summary>{table(rows,fields)}</details>
<h2>Excel references</h2><p>Source · <a href="https://pages.stern.nyu.edu/~adamodar/New_Home_Page/spreadsh.htm">Aswath Damodaran, NYU Stern</a></p>"""
    for key, (_,_,sheet,targets) in MODELS.items():
        subset = [r for r in rows if r['suite']==key]
        page += f'<h3><a href="{BASE}{key}.xlsx">{key}</a> · {escape(sheet)}</h3>'
        page += table([dict(cell=a, metric=label, Excel=subset[0]['truth'][letter])
                       for letter,(a,label) in zip('abcd',targets.items())], ['cell','metric','Excel'])
        page += '<details><summary>Model answers in cell order</summary>'+table(
            [dict(r, **r.get('answers',{})) for r in subset], ['model','repeat','mode','a','b','c','d'])+'</details>'
    (folder/'index.html').write_text(page)
    print(json.dumps(result, indent=2))


if __name__ == '__main__':
    report(Path(sys.argv[1]))
