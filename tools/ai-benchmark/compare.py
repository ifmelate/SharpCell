"""Refuse unpaired version comparisons and keep both control runs visible."""
import argparse
import json
from pathlib import Path
from report import group, summarize


def compare(before, after):
    previous, current = summarize(before), summarize(after)
    if previous['excluded'] or current['excluded'] or not previous['pairs']:
        raise ValueError('Need complete pairs')
    a, b = group(before), group(after)
    if [(r['suite'], r['mode']) for r in before] != [(r['suite'], r['mode']) for r in after]:
        raise ValueError('Different session order or suites')
    regressions = []
    gains = []
    for key in a:
        old, new = a[key]['mcp'], b[key]['mcp']
        if any(old[f] != new[f] for f in ('prompt','truth','files')):
            raise ValueError(f'Changed benchmark inputs for {key}')
        for k in old['truth']:
            if old['checks'][k] != new['checks'][k]:
                (gains if new['checks'][k] else regressions).append(f'{key}.{k}')
    metrics = {}
    for key in ('score','seconds','tokens','noncached','calls','failed_calls'):
        row = {f'{mode}_{label}': data[mode][key] for label,data in [('before',previous),('after',current)]
               for mode in ('plain','mcp')}
        if row['mcp_before']:
            row['mcp_change_pct'] = round(100*(row['mcp_after']/row['mcp_before']-1),2)
        metrics[key] = row
    return dict(pairs=current['pairs'], questions=current['questions'], regressions=regressions, gains=gains,
                metrics=metrics)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('before', type=Path)
    parser.add_argument('after', type=Path)
    args = parser.parse_args()
    folders = [args.before, args.after]
    settings = [json.loads((d/'settings.json').read_text()) for d in folders]
    for key in ('model','effort','codex','timeout'):
        if settings[0][key] != settings[1][key]:
            raise ValueError(f'Different {key}')
    results = compare(*[[json.loads(line) for line in (d/'runs.jsonl').read_text().splitlines()] for d in folders])
    results['server_sha256'] = [s['server_sha256'] for s in settings]
    output = json.dumps(results, indent=2)
    (args.after/'versions.json').write_text(output+'\n')
    print(output)
