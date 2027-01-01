"""Check the model-independent path from stripped workbooks through real MCP calls."""
import argparse
import json
from pathlib import Path
import subprocess
import tempfile

import advanced
from benchmark import SUITES, TARGETS, prepare, correct


def check(server, key, folder):
    truth = (advanced.prepare if key in advanced.SUITES else prepare)(key, folder)
    command = [server, folder / 'current.xlsx']
    if (folder / 'baseline.xlsx').exists():
        command += ['--baseline', folder / 'baseline.xlsx']
    proc = subprocess.Popen(command, stdout=subprocess.PIPE, stdin=subprocess.PIPE, text=True)
    seq = 0

    def request(method, **params):
        nonlocal seq
        seq += 1
        msg = dict(jsonrpc='2.0', method=method, params=params)
        if not method.startswith('notifications/'):
            msg['id'] = seq
        print(json.dumps(msg), file=proc.stdin, flush=True)
        if 'id' in msg:
            for line in proc.stdout:
                response = json.loads(line)
                if response.get('id') == seq:
                    return response['result']
            raise RuntimeError('MCP exited')

    def call(tool, **params):
        result = request('tools/call', name='sharpcell_' + tool, arguments=params)
        if result.get('isError'):
            raise RuntimeError(result['content'][0]['text'])
        data = result['structuredContent']
        if data.get('partial'):
            raise RuntimeError('Partial tool output')
        return data

    def bare(items):
        return [s.rsplit('!', 1)[-1] for s in items]

    def value(cell):
        v = call('explain', cell=cell)['cell']['value']
        return v['error'] if isinstance(v, dict) else v

    try:
        request('initialize', protocolVersion='2025-11-25', capabilities={},
                clientInfo={'name':'sharpcell-reference-check', 'version':'1'})
        request('notifications/initialized')
        if key == 'portfolio':
            cells = [f'Summary!B{i}' for i in range(1,5)]
            result = call('query', cells=cells)['values']
            values = [result[c] for c in cells]
        elif key == 'revision':
            changed, = call('diff')['changes']
            values = [changed['address'], changed['sheet'], changed['afterFormula'], value('Summary!B4')]
        elif key == 'propagation':
            def origin(col):
                candidate, = bare(call('root_cause', cell=f'Trace!{col}100')['candidates'])
                return candidate
            impacted = bare(call('impact', cell='Trace!B55')['affected'])
            values = [origin('B'),value('Trace!B100'),origin('C'),[c for c in impacted if c.endswith('100')]]
        elif key == 'discounts':
            scenarios = [dict(zip(['Model!A1','Model!B1','Model!C1','Model!D1'],row)) for row in advanced.SETS]
            rows = call('scenarios', scenarios=scenarios*25, outputs=['Model!F1'])['rows']
            if len(rows) != 100 or rows != rows[:4]*25:
                raise ValueError('Scenario order or isolation error')
            values = [r[0] for r in rows[:4]]
        elif key == 'pricing':
            changed, = call('diff')['changes']
            result = call('simulate', set={'Quote!B5':22,'Quote!C5':120}, outputs=['Quote!D5'])
            values = [changed['address'], result['results'][0]['after'], value('Quote!D10'),
                      bare(call('impact', cell='Quote!C5')['affected'])]
        elif key == 'budget':
            first, = bare(call('dependencies', cell='Budget!B6')['inputs'])
            start, end = first.split(':')
            values = [[f'B{i}' for i in range(int(start[1:]),int(end[1:])+1)],
                      bare(call('impact', cell='Budget!B2')['affected']),
                      call('explain', cell='Budget!F2')['cell']['formula'],
                      bare(call('dependencies', cell='Budget!F1')['dependents'])]
        else:
            _, sheet, fields = TARGETS[key]
            values = [value(f'{sheet}!{field}') for field in fields]
        return {k: v for k,v in zip(truth, values, strict=True) if not correct(v, truth[k])}
    finally:
        proc.stdin.close()
        proc.wait(timeout=10)
        proc.stdout.close()


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('server', type=Path)
    parser.add_argument('--advanced', action='store_true')
    args = parser.parse_args()
    passed = True
    for name in (advanced.SUITES if args.advanced else SUITES):
        with tempfile.TemporaryDirectory(dir='/private/tmp' if Path('/private/tmp').is_dir() else '/tmp') as tmp:
            try:
                differences = check(args.server.resolve(), name, Path(tmp))
                print(name, differences or '4/4')
                passed &= not differences
            except (RuntimeError, ValueError, KeyError) as error:
                print(name, str(error))
                passed = False
    raise SystemExit(0 if passed else 1)
