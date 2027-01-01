"""Verify the public Excel references over stdio without an AI provider."""
import json
from pathlib import Path
import subprocess
import sys
import tempfile
from finance import MODELS, prepare
from benchmark import ROOT, correct


def measure(command, name, arguments):
    requests = [
        ('initialize', dict(protocolVersion='2025-11-25', capabilities={},
                            clientInfo=dict(name='finance-check',version='1'))),
        ('notifications/initialized', {}),
        ('tools/list', {}),
        ('tools/call', dict(name='sharpcell_'+name, arguments=arguments))]
    with subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, text=True) as proc:
        try:
            sizes = {}
            for i,(method,params) in enumerate(requests):
                msg = dict(jsonrpc='2.0', method=method, params=params)
                if i != 1:
                    msg['id'] = i
                print(json.dumps(msg), file=proc.stdin, flush=True)
                if i == 1:
                    continue
                for line in proc.stdout:
                    reply = json.loads(line)
                    if reply.get('id') == i:
                        result = reply['result']
                        sizes[method] = len(line.encode())
                        break
                else:
                    raise RuntimeError('No MCP response')
            if result.get('isError'):
                raise ValueError('MCP request failed')
            return sizes, result['structuredContent']
        finally:
            proc.stdin.close()
            try:
                proc.wait(timeout=5)
            except subprocess.TimeoutExpired:
                proc.kill()


def check(server):
    stats = {}
    def compare(key, files, name, **args):
        full, first = measure([server,*files],name,args)
        short, second = measure([server,*files,'--compact'],name,args)
        if first != second or first.get('partial'):
            raise ValueError(f'Inconsistent or incomplete answers for {key}')
        stats[key] = dict(full=full,compact=short)
        return first

    for key, (_,_,sheet,fields) in MODELS.items():
        with tempfile.TemporaryDirectory() as d:
            truth, _, _ = prepare(key,ROOT/'artifacts/public-finance',Path(d))
            addresses = [sheet+'!'+cell for cell in fields]
            data = compare(key,[Path(d).resolve()/'current.xlsx'],'query',cells=addresses)
            if data['diagnosticCount'] or not all(correct(data['values'][a],v) for a,v in zip(addresses,truth.values(),strict=True)):
                raise ValueError(f'Excel mismatch or diagnostics for {key}')
    demo = ROOT/'samples/Pricing'
    review = compare('pricing',[ROOT/'tests/fixtures/pricing/fixed-rate.xlsx','--cases',
                      ROOT/'tests/fixtures/pricing/financial-review.cases.json','--baseline',demo/'pricing.xlsx'],'review')
    total = next(item for item in review['impacts'] if item['cell']=='Quote!D10')
    if review['regressions'] != 4 or not correct(total['delta'],-523.6) or total['sources'] != ['Quote!D5']:
        raise ValueError('Unexpected pricing impact')
    return stats


if __name__ == '__main__':
    print(json.dumps(check(Path(sys.argv[1]).resolve(strict=True)),indent=2))
