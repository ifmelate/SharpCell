"""Build the two demo packages using the existing Excel invoice as an independent oracle."""
from pathlib import Path
from zipfile import ZipFile, ZipInfo, ZIP_DEFLATED
from xml.etree import ElementTree as ET

here = Path(__file__).resolve().parent
with ZipFile(here / "../../tests/corpus/excel/templates/invoice.xlsx") as src:
    sheet = ET.fromstring(src.read("xl/worksheets/sheet1.xml"))
cached = {c.get("r"): c.findtext("{*}v") for c in sheet.findall(".//{*}c")}
main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
pkg = "http://schemas.openxmlformats.org/package/2006"
mime = "application/vnd.openxmlformats-officedocument.spreadsheetml"
parts = {
    "[Content_Types].xml": f'''<Types xmlns="{pkg}/content-types">
    <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
    <Default Extension="xml" ContentType="application/xml"/>
    <Override PartName="/xl/workbook.xml" ContentType="{mime}.sheet.main+xml"/>
    <Override PartName="/xl/worksheets/sheet1.xml" ContentType="{mime}.worksheet+xml"/>
    <Override PartName="/xl/styles.xml" ContentType="{mime}.styles+xml"/></Types>''',
    "_rels/.rels": f'<Relationships xmlns="{pkg}/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    "xl/workbook.xml": f'<workbook xmlns="{main}" xmlns:r="{rel}"><sheets><sheet name="Quote" sheetId="1" r:id="rId1"/></sheets></workbook>',
    "xl/_rels/workbook.xml.rels": f'''<Relationships xmlns="{pkg}/relationships">
    <Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/>
    <Relationship Id="rId2" Type="{rel}/styles" Target="styles.xml"/></Relationships>''',
    "xl/styles.xml": f'''<styleSheet xmlns="{main}">
    <fonts count="3"><font><sz val="11"/><name val="Calibri"/></font><font><b/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><color rgb="FF275BC0"/><name val="Calibri"/></font></fonts>
    <fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF152C40"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFEAF1FF"/></patternFill></fill></fills>
    <borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
    <cellXfs count="7">''' + "".join(f'<xf numFmtId="{n}" fontId="{f}" fillId="{b}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyNumberFormat="1"/>' for n,f,b in [(0,0,0),(0,1,2),(0,2,3),(4,2,3),(4,0,0),(9,2,3),(4,1,2)]) +
    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
}
def text(s, style=0):
    return f's="{style}" t="inlineStr"><is><t>{s}</t></is>'
def num(v, style):
    return f's="{style}"><v>{v}</v>'
def formula(expr, ref, style=4):
    return f's="{style}"><f>{expr}</f><v>{cached[ref]}</v>'

for broken in (False, True):
    rows = {1: [text("Project quote   /   EUR", 1)] + [text("", 1)] * 3,
            2: [text("Blue cells are inputs")],
            4: [text(s, 1) for s in ("Service", "Hours", "Hourly rate", "Line total")]}
    for r, name in enumerate(["Engineering", "Integration", "Consulting"], 5):
        rate = "100" if broken and r == 5 else f"C{r}"
        rows[r] = [text(name), num(cached[f"F{r+10}"], 2), num(cached[f"G{r+10}"], 3),
                   formula(f"ROUND(B{r}*{rate},2)", f"H{r+10}")]
    rows[8] = [text("Subtotal"), None, None, formula("SUM(D5:D7)", "H26")]
    rows[9] = [text("Tax"), None, num("0.19", 5), formula("ROUND(D8*C9,2)", "H27")]
    rows[10] = [text("Total due", 1), text("", 1), text("", 1), formula("ROUND(D8+D9,2)", "H28", 6)]
    xml = f'<worksheet xmlns="{main}"><cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="4" width="18" customWidth="1"/></cols><sheetData>'
    for row, fields in rows.items():
        xml += f'<row r="{row}" ht="22" customHeight="1">'
        xml += "".join(f'<c r="{col}{row}" {field}</c>' for col,field in zip("ABCD",fields) if field)
        xml += "</row>"
    parts["xl/worksheets/sheet1.xml"] = xml + "</sheetData></worksheet>"
    path = here / ("../../tests/fixtures/pricing/fixed-rate.xlsx" if broken else "pricing.xlsx")
    path.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(path, "w") as out:
        for key, content in parts.items():
            out.writestr(ZipInfo(key), content, compress_type=ZIP_DEFLATED)
