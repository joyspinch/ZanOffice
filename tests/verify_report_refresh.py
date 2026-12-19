"""Compare grouped report fixtures from the report_layout gate with desktop PDF and optional Word."""
from pathlib import Path
import runpy
from shutil import copyfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pymupdf

TESTS = Path(__file__).resolve().parent
GATES = TESTS.parent / 'build/gates'
checks = runpy.run_path(str(TESTS / 'verify_report_pages.py'))
report = checks['report']
designer = checks['designer']


def document(path):
    with ZipFile(path) as archive:
        report['check_parts'](archive)
        xml = archive.read('word/document.xml')
    assert b'999999' not in xml and xml.count(b'F7D59B') == 12
    return xml


def detail_pages(path):
    root = ET.fromstring(document(path))
    pages = []
    changed = path.stem == 'changed'
    records = [2, 1, *range(3, 40)] if changed else list(range(1, 39))
    actual = []
    for table in root.findall('.//{*}tbl')[1:]:
        page = []
        for row in table.findall('{*}tr'):
            cells = [''.join(c.itertext()).strip() for c in row.findall('{*}tc')]
            if len(cells) == 3 and cells[0] in ('华东', '华南', '华东（续）'):
                n = records[len(actual)]
                expect = '华东' if n <= 34 else ('华南' if n <= 38 else '华东（续）')
                assert cells == [expect, '-17.25' if changed and n == 1 else f'{n}.00', f'{200+n}.00'], cells
                styled = b'F7D59B' in ET.tostring(row)
                assert styled == (n <= 34 and n % 3 == 1)
                if styled:
                    runs = row.find('{*}tc').findall('.//{*}r')
                    assert len(runs) == 2 and '36' in runs[1].find('.//{*}sz').attrib.values()
                    assert '宋体' in runs[1].find('.//{*}rFonts').attrib.values()
                actual.append(n)
            page.append(cells)
        assert page[0] == report['HEADER'] and len(page[1]) == 1 and len(page[2]) == 3
        assert page[1][0] == '区域  ·  ' + page[2][0] + ('（续）' if pages and page[2][0] == '华东' else '')
        for i, cells in enumerate(page):
            if cells[0].endswith(' · 小计'):
                assert page[i-1][0] + ' · 小计' == cells[0]
        pages.append(''.join(''.join(''.join(cells).split()) for cells in page))
    assert actual == records
    text = ''.join(pages)
    assert text.count('小计') == (3 if changed else 2)
    assert ('华东·小计576.757,395.00' if changed else '华东·小计595.007,395.00') in text
    assert '华南·小计146.00946.00' in text
    if changed:
        assert '华东（续）·小计39.00239.00' in text
    return pages


def check_pdf(path, pages):
    with pymupdf.open(path) as pdf:
        assert len(pdf) == 1 + len(pages), (path, len(pdf), len(pages))
        for i, expected in enumerate(pages, 1):
            page = pdf[i]
            text = ''.join(page.get_text().split())
            assert expected in text and '999999' not in text, (path, i, text, expected)
            assert text.count('小计') == expected.count('小计')
            assert f'第{i+1}/{len(pdf)}页' in text
            words = [word for word in page.get_text('words') if word[1] < page.rect.height - 72]
            for k, word in enumerate(words):
                assert 48 < word[0] < word[2] < page.rect.width - 48, (path, i, word)
                assert 48 < word[1] < word[3] < page.rect.height - 70, (path, i, word)
                for other in words[k+1:]:
                    # Word uses overlapping font boxes for adjacent glyphs of the same label (华东 · 小计).
                    if word[5:7] == other[5:7] and (word[4] == '·' or other[4] == '·'):
                        continue
                    assert (word[2] <= other[0] + 0.5 or other[2] <= word[0] + 0.5 or
                            word[3] <= other[1] + 0.5 or other[3] <= word[1] + 0.5), (path, i, word, other)
        print('PASS', path.name, len(pdf), 'pages, exact rows, intact amounts, subtotals, no text collisions in details')


def verify(args):
    folder = args.output
    folder.mkdir(parents=True)
    assert document(GATES / 'report-mixed.docx') == document(GATES / 'report-again.docx')
    print('PASS second refresh has identical document XML')
    for name in ('mixed', 'font', 'narrow', 'changed'):
        path = folder / (name + '.docx')
        copyfile(GATES / ('report-' + name + '.docx'), path)
        pages = detail_pages(path)
        check_pdf(report['export'](args.exe, path), pages)
        if args.office:
            target = folder / ('word-' + name + '.pdf')
            checks['native'](path, target)
            check_pdf(target, pages)
    shot = designer['SHOT']
    steps = ('keydown 80 1\nkeyup 80 1\nwait 1700\n' + 'keydown 34 0\nkeyup 34 0\nwait 950\n' + shot.format('first') +
             'keydown 34 0\nkeyup 34 0\nwait 950\n' + shot.format('continued') +
             'keydown 35 0\nkeyup 35 0\nwait 950\n' + shot.format('last') + 'keydown 27 0\nkeyup 27 0\nwait 500\n')
    report['ui'](args.exe, folder / 'mixed.docx', 'preview', steps)
    images = set()
    for name in ('first', 'continued', 'last'):
        designer['preview'](folder, name)
        images.add((folder / (name + '.png')).read_bytes())
    assert len(images) == 3
    print('PASS distinct print previews for first detail, continuation and final page')


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    verify(parse(__file__, __doc__, office=True))
