"""Exercise report pagination with five columns and the supported amount/record limits."""
import argparse
import json
from pathlib import Path
import runpy
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pymupdf

ROOT = Path(__file__).resolve().parents[1]
long_report = runpy.run_path(str(ROOT / 'tests/verify_report_pages.py'))
report = long_report['report']
NAMES = ['业务区域名称', '年度签约销售金额', '本季度实际回款额', '本季度毛利润金额', '年度预计支出金额']
LABELS = [f'华东事业群第{i:02}分部' for i in range(1, 13)]


def fixture(folder):
    data = json.loads((ROOT / 'examples/Office-sales-source.zbit').read_bytes())
    table = data['tables'][0]
    table['nextRecordSeq'] = 121
    table['views'][0].update(filters=[], hiddenFieldIds=[])
    for i, field in enumerate(table['fields']):
        field.update(name=NAMES[i], kind=int(i > 0))
    rows = []
    for i in range(120):
        values = [LABELS[i % 12], 9900000000 + i, -9765432100 - i, 1234567890 + i, -9765432100 + i]
        rows.append({'id': f'rec_{i+1}', 'cells': {f'fld_{c+1}': v for c, v in enumerate(values)}})
    table['records'] = rows
    source = folder / 'wide.zbit'
    source.write_text(json.dumps(data, ensure_ascii=False), encoding='utf8')
    return source


def compact(text):
    return ''.join(text.split())


def check(path, pdfs, grouped):
    word = path.suffix == '.docx'
    with ZipFile(path) as z:
        report['check_parts'](z)
        if word:
            root = ET.fromstring(z.read('word/document.xml'))
            size = root.find('.//{*}pgSz')
            assert 'landscape' in size.attrib.values(), size.attrib
            tables = root.findall('.//{*}tbl')
        else:
            tables = [ET.fromstring(z.read(f'ppt/slides/slide{i}.xml')).find('.//{*}tbl')
                      for i in range(3, 100) if f'ppt/slides/slide{i}.xml' in z.namelist()]
        pages = []
        for t in tables:
            rows = [[''.join(c.itertext()).strip() for c in r.findall('{*}tc')] for r in t.findall('{*}tr')]
            assert rows[0] == NAMES and len(rows) >= 3, rows
            pages.append(rows)
    data = json.loads((path.parent / 'wide.zbit').read_bytes())['tables'][0]['records']
    cells = [[row['cells'][f'fld_{i}'] for i in range(1, 6)] for row in data]
    groups = [[r for r in cells if r[0] == label] for label in LABELS]

    def fmt(label, values):
        return [label] + [f'{sum(column):,.2f}' for column in list(zip(*values))[1:]]

    summary = [fmt(label, rows) for label, rows in zip(LABELS, groups)] + [fmt('合计', cells)]
    details = []
    if grouped:
        for label, rows in zip(LABELS, groups):
            details.extend(fmt(label, [r]) for r in rows)
            details.append(fmt(label + ' · 小计', rows))
    else:
        details = [fmt(r[0], [r]) for r in cells]
    actual = []
    for page in pages:
        body = page[1:]
        if len(actual) >= len(summary) and grouped:
            label = body[1][0]
            title = NAMES[0] + '  ·  ' + label + ('（续）' if actual[-1][0] == label else '')
            assert body[0][0] == title and not any(body[0][1:]), body[0]
            body = body[1:]
            assert sum(row[0] == label for row in body) >= 2, body
            if word:
                assert len(body) == 11 and body[-1][0] == label + ' · 小计', body
        actual.extend(body)
    assert actual == summary + details, (path, len(actual), actual[-1])
    skip = 1 if word else 2
    for pdf in pdfs:
        with pymupdf.open(pdf) as doc:
            assert len(doc) == len(pages) + skip, (pdf, len(doc), len(pages) + skip)
            for index, rows in enumerate(pages):
                page = doc[index + skip]
                text = compact(page.get_text())
                expected = compact(''.join(''.join(row) for row in rows))
                assert expected in text, (pdf, index, expected, text)
                for row in rows[1:]:
                    for value in row[1:]:
                        if value:
                            boxes = page.search_for(value)
                            assert len(boxes) == sum(r.count(value) for r in rows), (pdf, index, value, boxes)
                if index == 0 or index == len(pages) - 1:
                    page.get_pixmap().save(str(pdf.parent / f'{pdf.stem}-{index}.png'))
        print('PASS', pdf.name, len(pages) + skip, 'pages, 120 rows, 12 categories, intact signed amounts, exact totals')


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument('exe', type=Path)
    p.add_argument('folder', type=Path)
    p.add_argument('--office', action='store_true')
    p.add_argument('--worker', action='store_true')
    args = p.parse_args()
    if not args.worker:
        isolated = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['run_isolated']
        sys.exit(isolated([sys.executable, '-I', '-X', 'utf8', '-u', __file__, *sys.argv[1:], '--worker']))
    exe = args.exe.resolve()
    folder = args.folder.resolve()
    folder.mkdir(parents=True)
    source = fixture(folder)
    for mode in ['plain', 'grouped']:
        start = report['BITABLE_DESIGN'] + 'wait 650\n'
        if mode == 'grouped':
            start += 'click 1310 344\nwait 350\n' * 2
        for ext, x in [('docx', 960), ('pptx', 1310)]:
            dest = folder / f'{mode}-{ext}.{ext}'
            steps = start + f'click {x} 936\nwait 1800\nredraw full\ndump pixels {dest.stem}.raw 0 0 1920 1182\n'
            report['ui'](exe, source, dest.stem, steps + report['save'](dest.name))
            assert dest.exists(), dest
            pdfs = [report['export'](exe, dest)]
            if args.office:
                pdfs.append(folder / f'office-{dest.stem}.pdf')
                long_report['native'](dest, pdfs[-1])
            check(dest, pdfs, mode == 'grouped')


if __name__ == '__main__':
    main()
