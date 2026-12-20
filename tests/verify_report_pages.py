"""Validate grouped Word/PPT pagination and PDF output using 120 visible records."""
import argparse
import json
from pathlib import Path
import runpy
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile
import pymupdf

ROOT = Path(__file__).resolve().parents[1]
designer = runpy.run_path(str(ROOT / 'tests/smoke_report_designer.py'))
report = designer['reports']


def fixture(folder):
    data = json.loads((ROOT / 'examples/Office-sales-source.zbit').read_bytes())
    table = data['tables'][0]
    table['records'] = [{'id': f'rec_{i}', 'cells': {'fld_1': '华东', 'fld_2': i, 'fld_3': 200 + i,
                         'fld_4': '已确认', 'fld_5': 999999}} for i in range(1, 121)]
    source = folder / 'long.zbit'
    source.write_text(json.dumps(data, ensure_ascii=False), encoding='utf8')
    return source


def check(path):
    word = path.suffix == '.docx'
    expected = 1
    pages = []
    with ZipFile(path) as z:
        report['check_parts'](z)
        if word:
            tables = ET.fromstring(z.read('word/document.xml')).findall('.//{*}tbl')[1:]
        else:
            tables = []
            for i in range(4, 200):
                file = f'ppt/slides/slide{i}.xml'
                if file not in z.namelist():
                    break
                tables.append(ET.fromstring(z.read(file)).find('.//{*}tbl'))
        assert (7 <= len(tables) <= 10 if word else len(tables) == 25), len(tables)
        for i, table in enumerate(tables):
            rows = [[''.join(c.itertext()).strip() for c in r.findall('{*}tc')] for r in table.findall('{*}tr')]
            assert rows[0] == report['HEADER']
            title = '区域  ·  华东' + ('（续）' if i else '')
            assert rows[1][0] == title and not any(rows[1][1:]), rows[1]
            last = i == len(tables) - 1
            body = rows[2:-1] if last else rows[2:]
            assert len(body) >= 2
            for row in body:
                assert row == ['华东', f'{expected}.00', f'{expected + 200}.00'], row
                expected += 1
            if last:
                assert rows[-1] == ['华东 · 小计', '7,260.00', '31,260.00'], rows[-1]
            pages.append(''.join(''.join(''.join(row).split()) for row in rows))
    assert expected == 121
    print('PASS', path.name, len(tables), 'detail pages, 120 unique records, continuation headings, final subtotal')
    return pages


def pdf_check(pdf, pages, skip):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == len(pages) + skip, (pdf, len(doc), len(pages) + skip)
        for i, expected in enumerate(pages):
            text = ''.join(doc[i + skip].get_text().split())
            assert expected in text, (pdf, i, expected, text)
            assert text.count('小计') == int(i == len(pages) - 1)
            assert '999999' not in text
        doc[skip + 1].get_pixmap().save(str(pdf.with_suffix('.png')))
    print('PASS', pdf.name, 'all repeated headers, continuation labels and exact rows on expected pages')


def native(path, target):
    from win32com.client import DispatchEx
    word = path.suffix == '.docx'
    app = DispatchEx('Word.Application' if word else 'PowerPoint.Application')
    try:
        if word:
            doc = app.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False, Visible=False)
        else:
            doc = app.Presentations.Open(str(path), ReadOnly=True, WithWindow=False)
        try:
            print(app.Name, app.Version)
            if word:
                doc.ExportAsFixedFormat(str(target), 17)
            else:
                doc.SaveAs(str(target), 32)
        finally:
            if word:
                doc.Close(False)
            else:
                doc.Close()
    finally:
        if word:
            app.Quit(0)
        elif app.Presentations.Count == 0:
            app.Quit()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('folder', type=Path)
    parser.add_argument('--office', action='store_true')
    parser.add_argument('--worker', action='store_true')
    args = parser.parse_args()
    if not args.worker:
        isolated = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['run_isolated']
        sys.exit(isolated([sys.executable, '-I', '-X', 'utf8', '-u', __file__, *sys.argv[1:], '--worker']))
    exe = args.exe.resolve()
    folder = args.folder.resolve()
    folder.mkdir(parents=True)
    source = fixture(folder)
    start = report['BITABLE_DESIGN'] + 'wait 600\n' + 'click 1310 344\nwait 350\n' * 2
    shot = designer['SHOT']
    for ext, skip in [('docx', 1), ('pptx', 3)]:
        dest = folder / ('long-' + ext + '.' + ext)
        if ext == 'docx':
            steps = ('click 1135 279\nwait 1600\n' + shot.format('preview') +
                     'keydown 35 0\nkeyup 35 0\nwait 800\n' + shot.format('last') +
                     'keydown 27 0\nkeyup 27 0\nwait 500\n')
        else:
            steps = 'click 1310 936\nwait 1700\n'
        report['ui'](exe, source, ext, start + steps + report['save'](dest.name))
        if ext == 'docx':
            for name in ['preview', 'last']:
                designer['preview'](folder, name)
            assert (folder / 'preview.png').read_bytes() != (folder / 'last.png').read_bytes()
        pages = check(dest)
        pdf_check(report['export'](exe, dest), pages, skip)
        if args.office:
            target = folder / ('office-' + ext + '.pdf')
            native(dest, target)
            pdf_check(target, pages, skip)


if __name__ == '__main__':
    main()
