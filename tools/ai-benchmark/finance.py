"""Public NYU Stern spreadsheets. Fetch explicitly, then run counterbalanced full/compact MCP pairs."""
import argparse
import hashlib
import json
from pathlib import Path
import subprocess
import tempfile
from urllib.request import urlopen
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import benchmark as b

BASE = 'https://pages.stern.nyu.edu/~adamodar/pc/'
MODELS = {
    'capstru': ('32ccdad0e50d87226908162ab512e067a7614fbbe26b9291b7f0de155d2b7115', 4,
                'Optimal CS Worksheet', {'E19':'current WACC', 'F19':'optimal WACC',
                'E21':'current enterprise value', 'F21':'optimal enterprise value'}),
    'fcffsimpleginzu': ('d6ffb67d965dc22463e4d013636befab3da431e7fc608936a82612fa73198e72', 2,
                'Valuation output', {'C9':'first-year FCFF','B18':'terminal value',
                'B29':'equity value','B33':'value per share'}),
    'fcffginzu': ('df8f9e91cc53afe2bdb33cf39b8f2719206ac03b6a5031f1858f82235ea944c9', 3,
                'Valuation Model', {'D31':'cost of capital','F63':'operating assets',
                'F68':'equity value','F71':'value per share'}),
}


def verify(file):
    if hashlib.sha256(file.read_bytes()).hexdigest() != MODELS[file.stem][0]:
        raise ValueError(f'Source changed. Review workbook before updating its fingerprint: {file.name}')


def prepare(key, source, folder):
    digest, index, sheet, fields = MODELS[key]
    file = source / (key+'.xlsx')
    verify(file)
    with ZipFile(file) as z:
        if 'Excel' not in ET.fromstring(z.read('docProps/app.xml')).findtext('{*}Application'):
            raise ValueError('Excel-saved workbook required')
        root = ET.fromstring(z.read('xl/workbook.xml'))
        if root.findall('.//{*}sheet')[index-1].get('name') != sheet:
            raise ValueError('Unexpected sheet')
        cells = {c.get('r'): c for c in ET.fromstring(z.read(f'xl/worksheets/sheet{index}.xml')).findall('.//{*}c')}
        values = [float(cells[a].findtext('{*}v')) for a in fields]
        if any(cells[a].find('{*}f') is None for a in fields):
            raise ValueError('Expected formula cells')
    book = folder/'current.xlsx'
    b.blind(file, book)
    with ZipFile(book) as z:
        for path in z.namelist():
            if path.startswith('xl/worksheets/sheet') and path.endswith('.xml'):
                for cell in ET.fromstring(z.read(path)).findall('.//{*}c'):
                    if cell.find('{*}f') is not None and cell.find('{*}v') is not None:
                        raise ValueError('Unexpected cached result')
    prompt = b.prompt(key, {key: ('', [f'Calculate {sheet}!{a} ({label}). Use raw numbers, including decimal rates.'
                                       for a,label in fields.items()])})
    return dict(zip('abcd',values,strict=True)), prompt, hashlib.sha256(book.read_bytes()).hexdigest()


def run(args):
    args.out.mkdir(parents=True, exist_ok=False)
    args.server = args.server.resolve(strict=True)
    identity = dict(models=args.models, rounds=args.rounds, effort='low',
                    codex=subprocess.check_output([args.codex,'--version'],text=True).strip(),
                    sources={k:dict(url=BASE+k+'.xlsx',sha256=m[0]) for k,m in MODELS.items()},
                    binaries={p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in args.server.parent.glob('SharpCell*.dll')})
    identity['binaries'][args.server.name] = hashlib.sha256(args.server.read_bytes()).hexdigest()
    (args.out/'settings.json').write_text(json.dumps(identity,indent=2))
    temp = '/private/tmp' if Path('/private/tmp').is_dir() else '/tmp'
    with (args.out/'runs.jsonl').open('x') as log:
        for repeat in range(args.rounds):
            for i,key in enumerate(MODELS):
                for j,model in enumerate(args.models):
                    for mode in ([True,False] if (i+j+repeat)%2 else [False,True]):
                        args.model, args.compact = model, mode
                        with tempfile.TemporaryDirectory(dir=temp) as d:
                            folder = Path(d)
                            truth, question, digest = prepare(key,args.source,folder)
                            row = dict(model=model, suite=key, repeat=repeat+1, mode='compact' if mode else 'full',
                                       truth=truth, prompt=question, files={'current.xlsx':digest})
                            try:
                                result = b.execute(args, question, folder, True)
                                checks = {k:b.correct(result['answers'].get(k),v) for k,v in truth.items()}
                                row.update(**result, checks=checks, score=sum(checks.values()))
                            except (RuntimeError, ValueError) as error:
                                row['error'] = str(error)[:300]
                            print(json.dumps(row,allow_nan=False),file=log,flush=True)
                            print(repeat+1,model,key,row['mode'],row.get('score'),row.get('tokens'),
                                  row.get('calls'),row.get('error',''),flush=True)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--source',type=Path,default=b.ROOT/'artifacts/public-finance')
    parser.add_argument('--fetch',action='store_true')
    parser.add_argument('--models',nargs='+',default=['gpt-6.3-astra','gpt-6.2-astra'])
    parser.add_argument('--rounds',type=int,default=2)
    parser.add_argument('--codex',default='codex')
    parser.add_argument('--server',type=Path)
    parser.add_argument('--out',type=Path)
    parser.add_argument('--timeout',type=int,default=90)
    args = parser.parse_args()
    for key in MODELS:
        if args.fetch:
            args.source.mkdir(parents=True,exist_ok=True)
            file = args.source/(key+'.xlsx')
            if not file.exists():
                with urlopen(BASE+file.name,timeout=40) as response:
                    data = response.read(10_000_001)
                if hashlib.sha256(data).hexdigest() != MODELS[key][0]:
                    raise ValueError('Workbook fingerprint mismatch')
                with file.open('xb') as f:
                    f.write(data)
        with tempfile.TemporaryDirectory() as d:
            print(key,prepare(key,args.source,Path(d))[0])
    if args.out:
        if not args.server or args.rounds < 1:
            parser.error('Supply --server and positive rounds')
        run(args)
