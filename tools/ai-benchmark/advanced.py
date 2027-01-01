"""Generate deterministic, cache-free cross-sheet models without external packages."""
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
from benchmark import CORPUS, excel

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
NPV = CORPUS / 'calc_tests/FINANCIAL/NPV.xlsx'
SETS = [(0.05, 4, 5, 6), (1.5, 45, 60, 90), (0.02, 10, 12, 14), (0.05, 100, 25, 125)]
SUITES = {
    'portfolio': ('', [f'Calculate Summary!B{n} ({label}) across all 20 teams.'
                       for n,label in enumerate(['engineering', 'integration', 'consulting', 'total with tax'], 1)]),
    'revision': ('', ['Compare to baseline.xlsx. Which single formula address changed? Omit the sheet.',
                       'Which worksheet contains the changed formula? Return its exact name.',
                       'Give the new formula including the equals sign.',
                       'What is the current tax-inclusive Summary!B4 at default rates?']),
    'propagation': ('', ['Which cell first creates the error that feeds Trace!B100? Return the address only.',
                          'What Excel error reaches Trace!B100?',
                          'Which cell first creates the error that feeds Trace!C100? Return the address only.',
                          'Which of B100, C100, D100 depend transitively on Trace!B55? Return an array.']),
    'discounts': ('', [f'Set Model!A1,B1,C1,D1 together to {list(values)}. Calculate Model!F1 independently.'
                       for values in SETS]),
}


def save(path, sheets):
    with ZipFile(path,'w') as archive:
        def put(name, data):
            archive.writestr(ZipInfo(name), data, compress_type=ZIP_DEFLATED)
        types, names, links = [], [], []
        for n, (name, rows) in enumerate(sheets, 1):
            part = f'worksheets/sheet{n}.xml'
            types.append(f'<Override PartName="/xl/{part}" ContentType="{MIME}.worksheet+xml"/>')
            names.append(f'<sheet name="{name}" sheetId="{n}" r:id="r{n}"/>')
            links.append(f'<Relationship Id="r{n}" Type="{REL}/worksheet" Target="{part}"/>')
            put('xl/'+part, f'<worksheet xmlns="{NS}"><sheetData>{"".join(rows)}</sheetData></worksheet>')
        put('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{MIME}.sheet.main+xml"/>{"".join(types)}</Types>')
        put('_rels/.rels', f'<Relationships xmlns="{PKG}"><Relationship Id="r1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        put('xl/workbook.xml', f'<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets>{"".join(names)}</sheets></workbook>')
        put('xl/_rels/workbook.xml.rels', f'<Relationships xmlns="{PKG}">{"".join(links)}</Relationships>')


def row(n, **fields):
    cells = []
    for col, value in fields.items():
        tag = 'f' if isinstance(value, str) else 'v'
        cells.append(f'<c r="{col}{n}"><{tag}>{value}</{tag}></c>')
    return f'<row r="{n}">{"".join(cells)}</row>'


def portfolio(path, size, edited=False):
    # Distribute three Excel invoice lines across teams and variable-sized time entries.
    totals = [[], [], []]
    sheets = []
    for team in range(1,21):
        group = 1 if team <= 10 else 2 if team <= 16 else 3
        name = f'Team_{team:02}'
        totals[group-1].append(f'{name}!B{size+1}')
        hours = (16, 40/6, 22/4)[group-1]
        weights = [((i * 13 + team) % 17) + 1 for i in range(size)]
        scale = hours / sum(weights)
        rows = [row(i, A=w*scale, B='A321*100' if edited and team == 7 and i == 321
                    else f'A{i}*Summary!A{group}') for i,w in enumerate(weights,1)]
        rows.append(row(size+1, B=f'SUM(B1:B{size})'))
        sheets.append((name, rows))
    summary = [row(i, A=rate, B=f'ROUND(SUM({",".join(group)}),2)')
               for i,(rate,group) in enumerate(zip([100,100,120], totals),1)]
    summary.append(row(4, A=0.19, B='ROUND(SUM(B1:B3)*(1+A4),2)'))
    save(path, [('Summary',summary), *sheets])


def prepare(key, folder):
    current = folder/'current.xlsx'
    if key in ('portfolio', 'revision'):
        invoice = excel(CORPUS/'templates/invoice.xlsx', ['H15','H16','H17','H28'])
        if key == 'portfolio':
            portfolio(current, 5000)
            values = invoice
        else:
            portfolio(folder/'baseline.xlsx', 500)
            portfolio(current, 500, True)
            values = ['B321','Team_07','=A321*100',invoice[-1]]
    elif key == 'propagation':
        rows = [row(1, B=1,C=2,D=3)]
        for n in range(2,101):
            rows.append(row(n,B='1/0' if n == 19 else f'B{n-1}+1',
                            C='NA()' if n == 43 else f'C{n-1}+1',
                            D='B55' if n == 56 else f'D{n-1}+1'))
        save(current, [('Trace',rows)])
        values = ['B19',excel(NPV,['B9'])[0],'C43',['B100','D100']]
    elif key == 'discounts':
        save(current, [('Model',[row(1,A=0.1,B=1,C=2,D=3,F='NPV(A1,B1:D1)')])])
        values = excel(NPV,['M2','M6','M9','L2'])
    else:
        raise KeyError(key)
    return dict(zip('abcd',values,strict=True))
