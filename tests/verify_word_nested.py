"""Check nested and oversized table rows in the Word editor and print previews."""
from itertools import product
from pathlib import Path
import re
import runpy
from xml.etree import ElementTree as ET
from zipfile import ZipFile
from PIL import Image
import pymupdf

ROOT = Path(__file__).resolve().parents[1]
paragraph = runpy.run_path(str(ROOT / 'tests/verify_word_rows.py'))['paragraph']
designer = runpy.run_path(str(ROOT / 'tests/smoke_report_designer.py'))


def fixture(path):
    rows = []
    for i in range(36):
        cells = ''
        for c in range(2):
            color = ('EF542D' if i == 35 else '147C68') if c else 'C3E6E4'
            upper, lower = (80, 20) if c else (30, 60)
            text = f'RECORD-{i+1:02}-{c}'
            merge = ''
            if not c:
                merge = '<w:vMerge w:val="restart"/>' if i % 2 == 0 else '<w:vMerge/>'
                if i % 2:
                    text = ''
            cells += ('<w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/>' + merge +
                      f'<w:shd w:fill="{color}"/><w:tcMar><w:top w:w="{upper}" w:type="dxa"/>'
                      f'<w:bottom w:w="{lower}" w:type="dxa"/></w:tcMar></w:tcPr>' + paragraph(text) + '</w:tc>')
        rows.append('<w:tr><w:trPr><w:trHeight w:val="500" w:hRule="atLeast"/></w:trPr>' + cells + '</w:tr>')
    nested = ('<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/></w:tblPr>'
              '<w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid>' + ''.join(rows) + '</w:tbl>')
    outer = ('<w:tbl><w:tblPr><w:tblW w:w="8000" w:type="dxa"/></w:tblPr>'
             '<w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="8000" w:type="dxa"/>'
             '</w:tcPr>' + paragraph('BEFORE') + nested + paragraph('AFTER') + '</w:tc></w:tr></w:tbl>')
    write_document(path, outer)


def parallel_fixture(path, repeats=1):
    def table(width, rows):
        return (f'<w:tbl><w:tblPr><w:tblW w:w="{2*width}" w:type="dxa"/></w:tblPr>'
                '<w:tblGrid>' + f'<w:gridCol w:w="{width}"/>' * 2 + '</w:tblGrid>' + rows + '</w:tbl>')

    def cell(width, content, color, merge=''):
        return (f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{merge}'
                f'<w:shd w:fill="{color}"/></w:tcPr>{content}</w:tc>')

    def child(tag, count, height, color):
        rows = ''
        for i in range(1, count + 1):
            merge = '<w:vMerge w:val="restart"/>' if i % 2 else '<w:vMerge/>'
            label = f'{tag}G{i:02}' if i % 2 else ''
            shade = 'EF542D' if tag == 'B' and i == count else color
            rows += (f'<w:tr><w:trPr><w:trHeight w:val="{height}" w:hRule="atLeast"/></w:trPr>' +
                     cell(2100, paragraph(label), 'D7E9ED', merge) +
                     cell(2100, paragraph(f'{tag}{i:02}'), shade) + '</w:tr>')
        return table(2100, rows)

    header = ('<w:tr><w:trPr><w:tblHeader/><w:trHeight w:val="540" w:hRule="atLeast"/></w:trPr>' +
              ''.join(cell(4700, paragraph(label), 'F1BF56') for label in ('LEFT', 'RIGHT')) + '</w:tr>')
    left = (paragraph('OPEN') + child('A', 30, 670, '147C68') + paragraph('MIDDLE') +
            child('B', 26, 670, '147C68') + paragraph('CLOSE'))
    right = paragraph('START') + child('C', 26, 830, '4787CB') + paragraph('STOP')
    body = '<w:tr>' + cell(4700, left, 'FFFFFF') + cell(4700, right, 'FFFFFF') + '</w:tr>'
    if repeats > 1:
        body = ''.join(re.sub(r'<w:t>([^<]+)</w:t>', fr'<w:t>G{i:02}\g<1></w:t>', body) for i in range(repeats))
    outer = table(4700, header + body)
    write_document(path, outer)


def write_document(path, outer, mode=None, size=(11906, 16838)):
    with ZipFile(ROOT / 'examples/Office-sales.docx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if mode and part == '[Content_Types].xml':
                data = data.replace(b'</Types>', b'<Override PartName="/word/settings.xml" ContentType="application/'
                                    b'vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>')
            if mode and part == 'word/_rels/document.xml.rels':
                data = data.replace(b'</Relationships>', b'<Relationship Id="rIdSettings" Type="http://schemas.'
                                    b'openxmlformats.org/officeDocument/2006/relationships/settings" '
                                    b'Target="settings.xml"/></Relationships>')
            if part == 'word/document.xml':
                data = (data.decode().partition('<w:body>')[0] + '<w:body>' + outer + paragraph('END') +
                        f'<w:sectPr><w:pgSz w:w="{size[0]}" w:h="{size[1]}"/>'
                        '<w:pgMar w:top="1250" w:bottom="1250" w:left="1153" w:right="1153"/>'
                        '</w:sectPr></w:body></w:document>')
            dest.writestr(part, data)
        if mode:
            assert 'word/settings.xml' not in src.namelist()
            dest.writestr('word/settings.xml',
                          '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                          '<w:compat><w:compatSetting w:name="compatibilityMode" '
                          f'w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>')


def long_fixture(path, kind):
    def para(text):
        xml = paragraph(text).replace('<w:spacing', '<w:widowControl w:val="0"/><w:spacing')
        if kind == 'cjk':
            xml = xml.replace('w:ascii="Arial"', 'w:ascii="Arial" w:eastAsia="宋体"')
        return xml

    def cell(content, color):
        return ('<w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/>'
                f'<w:shd w:fill="{color}"/></w:tcPr>{content}</w:tc>')

    def row(x, y, header=False):
        props = '<w:trPr><w:tblHeader/><w:trHeight w:val="480" w:hRule="atLeast"/></w:trPr>' if header else ''
        return ('<w:tr>' + props + cell(x, 'F6C066' if header else 'DCEFF6') +
                cell(y, 'F6C066' if header else 'C4E8DD') + '</w:tr>')

    def column(tag, count):
        words = [f'{tag}{i:03}' for i in range(1, count + 1)]
        if kind == 'mixed' and tag == 'A':
            # Child table crosses a page boundary between two long paragraphs.
            child = ('<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="1800"/>'
                     '<w:tblLayout w:type="fixed"/><w:tblCellMar>' + margins +
                     '</w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid>')
            for word in words[37:41]:
                child += ('<w:tr><w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/>'
                          '<w:shd w:fill="F6C066"/></w:tcPr>' + para(word) + '</w:tc></w:tr>')
            br = '</w:t><w:br/><w:t>'
            return para(br.join(words[:37])) + child + '</w:tbl>' + para(br.join(words[41:]))
        if kind == 'blocks':
            return ''.join(map(para, words))
        if kind == 'cjk':
            words = [f'地区 {word} 收入' for word in words]
        if kind in ('lines', 'cjk'):
            return para('</w:t><w:br/><w:t>'.join(words))
        if kind == 'wrapped':
            return para(' '.join(words))
        runs = []
        # Neither line nor page boundaries align with the 13-word color changes.
        for i in range(0, count, 13):
            color = '007E64' if i % 2 else '184377'
            text = ' '.join(words[i:i+13]) + (' ' if i+13 < count else '')
            runs.append(f'<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="20"/><w:color w:val="{color}"/></w:rPr>'
                        f'<w:t xml:space="preserve">{text}</w:t></w:r>')
        return para('X').partition('<w:r>')[0] + ''.join(runs) + '</w:p>'

    left, right = (281, 140) if kind in ('styled', 'wrapped') else (93, 46)
    if kind == 'mixed':
        right = 140
    margins = ''.join(f'<w:{side} w:w="{n}" w:type="dxa"/>'
                      for side, n in [('left', 100), ('right', 100), ('top', 0), ('bottom', 0)])
    table = ('<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4400"/><w:tblLayout w:type="fixed"/><w:tblCellMar>' +
             margins + '</w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="2200"/></w:tblGrid>' +
             row(para('LEFT'), para('RIGHT'), True) + row(column('A', left), column('B', right)) +
             row(para('CLOSE'), para('STOP')) + '</w:tbl>')
    write_document(path, para('OPEN') + table, 15, (7100, 8000))


def long_words(pdf, kind):
    wrap = kind in ('styled', 'wrapped')
    left = [57, 60, 60, 60, 44] if wrap else [19, 20, 20, 20, 14]
    right = [57, 60, 23, 0, 0] if wrap or kind == 'mixed' else [19, 20, 7, 0, 0]
    pattern = r'B(\d{3})' if kind == 'mixed' else r'[AB](\d{3})'
    result = []
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 5, (pdf, len(doc))
        for i, page in enumerate(doc):
            expected = (['OPEN'] if not i else []) + ['LEFT', 'RIGHT']
            for tag, counts in [('A', left), ('B', right)]:
                start = sum(counts[:i]) + 1
                for j in range(start, start + counts[i]):
                    label = f'{tag}{j:03}'
                    expected.extend(['地区', label, '收入'] if kind == 'cjk' else [label])
            if i == 4:
                expected.extend(['CLOSE', 'STOP', 'END'])
            words = page.get_text('words')
            assert [w[4] for w in words] == expected, (pdf, i, words)
            assert all(60 < w[1] < w[3] < page.rect.height - 60 for w in words)
            if kind in ('styled', 'mixed'):
                for block in page.get_text('dict')['blocks']:
                    for line in block.get('lines', []):
                        for span in line['spans']:
                            for number in re.findall(pattern, span['text']):
                                color = (0x184377, 0x007E64)[(int(number)-1)//13 % 2]
                                assert span['color'] == color, (pdf, i, number, span)
            result.extend((w[0], w[1]) for w in words)
    return result


def long_check(args, cases=('blocks', 'lines', 'wrapped', 'styled', 'cjk', 'mixed')):
    for kind in cases:
        path = args.output / f'{kind}.docx'
        long_fixture(path, kind)
        actual = long_words(designer['reports']['export'](args.exe, path), kind)
        if kind in ('styled', 'mixed'):
            name = 'long' if kind == 'styled' else kind
            saved = args.output / f'{name}-returned.docx'
            designer['reports']['ui'](args.exe, path, f'save-{name}', designer['reports']['save'](saved.name))
            with ZipFile(path) as src, ZipFile(saved) as dest:
                before, after = [ET.fromstring(z.read('word/document.xml')) for z in (src, dest)]
                for tag in ('tbl', 'tr', 'br'):
                    assert len(after.findall('.//{*}' + tag)) == len(before.findall('.//{*}' + tag))
                assert [t.text for t in before.findall('.//{*}t')] == [t.text for t in after.findall('.//{*}t')]
            if kind == 'mixed':
                assert long_words(designer['reports']['export'](args.exe, saved), kind) == actual
        if args.office:
            ref = args.output / f'{kind}-word.pdf'
            runpy.run_path(str(ROOT / 'tests/verify_report_pages.py'))['native'](path, ref)
            expected = long_words(ref, kind)
            delta = max(abs(a-b) for point, other in zip(actual, expected) for a, b in zip(point, other))
            assert delta < .25, (kind, delta)
        print('PASS', kind, '5 pages with independent text continuations and repeated headers', len(actual), 'words')


def origins(pdf):
    with pymupdf.open(pdf) as doc:
        return [(page.number, s['text'].strip(), *s['origin']) for page in doc for b in page.get_text('dict')['blocks']
                for line in b.get('lines', []) for s in line['spans'] if s['text'].strip()[:1].isalpha()]


def compare_order(actual, reference):
    # Native extraction order, without sorting by coordinates. Repeated headers are page-local.
    a, b = origins(actual), origins(reference)
    assert a and len(a) == len(b), (actual, len(a), len(b))
    for left, right in zip(a, b):
        assert left[:2] == right[:2], (actual, left, right)
    dx, dy = [max(abs(x[i]-y[i]) for x, y in zip(a, b)) for i in (2, 3)]
    assert dx < .15 and dy < .25, (actual, dx, dy)
    print(f'PASS {actual.name} {len(a)} text runs in Word order, maximum x {dx:.3f} pt and baseline {dy:.3f} pt')


def deep_check(args):
    def table(w, pad, content, indent):
        margins = '' if pad < 0 else (f'<w:tblCellMar><w:left w:type="dxa" w:w="{pad}"/>'
                                       f'<w:right w:type="dxa" w:w="{pad}"/></w:tblCellMar>')
        return (f'<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="{w}"/><w:tblInd w:w="{indent}" w:type="dxa"/>'
                f'<w:tblLayout w:type="fixed"/>{margins}</w:tblPr><w:tblGrid><w:gridCol w:w="{w}"/></w:tblGrid>'
                f'<w:tr><w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/></w:tcPr>{content}</w:tc></w:tr></w:tbl>')

    body, expected = [], []
    for i, (outer, inner, indent) in enumerate([(-1, -1, 0), (0, 0, 0), (100, 100, 0), (140, 60, 0), (100, 80, 240)]):
        labels = [f'{name}{i}' for name in ('First', 'Inner', 'Deep', 'Tail', 'Last', 'Done')]
        expected.extend(labels)
        first, start, deep, tail, last, done = map(paragraph, labels)
        sub = table(3400, inner, start + table(2000, inner, deep, 0) + tail, indent)
        body.append(table(7000, outer, first + sub + last, indent) + done)
    explicit = ''.join(body)
    omitted = re.sub(r'<w:tblInd [^>]+/>', '', explicit)
    for mode, xml in product((None, 14, 15), (explicit, omitted)):
        suffix = '' if xml == explicit else '-no-indent'
        path = args.output / f'deep-{mode or "default"}{suffix}.docx'
        write_document(path, xml, mode)
        actual = designer['reports']['export'](args.exe, path)
        runs = origins(actual)
        assert [(page, label) for page, label, x, y in runs] == [(0, name) for name in expected + ['END']]
        assert all(abs(y - 72.1 - 12*i) < .1 for i, (_, _, x, y) in enumerate(runs))
        # Explicit zero indentation anchors the first text in legacy mode. Omission anchors the grid.
        offsets = (5, 9, 13) if suffix else ((17, 33, 37) if mode == 15 else (12, 28, 32))
        for run, dx in zip(runs[24:27], offsets):
            assert abs(run[2] - runs[-1][2] - dx) < .1, (path, run, dx)
        if args.office:
            ref = path.with_name(path.stem + '-word.pdf')
            runpy.run_path(str(ROOT / 'tests/verify_report_pages.py'))['native'](path, ref)
            compare_order(actual, ref)


def parallel_pdf(pdf):
    positions = {}
    ranges = ((('A', 1, 20), ('C', 1, 16)),
              (('A', 21, 30), ('B', 1, 10), ('C', 17, 26)),
              (('B', 11, 26),))
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 3, (pdf, len(doc))
        for i, page in enumerate(doc):
            words = [w for w in page.get_text('words') if w[4].isascii() and w[4][0].isalpha()]
            expected = ['LEFT', 'RIGHT', *(('OPEN', 'START'), ('MIDDLE', 'STOP'), ('CLOSE', 'END'))[i]]
            for tag, first, last in ranges[i]:
                expected.extend(f'{tag}{j:02}' for j in range(first, last + 1))
                expected.extend(f'{tag}G{j:02}' for j in range(first, last + 1, 2))
            assert sorted(w[4] for w in words) == sorted(expected), (pdf, i, words)
            by_id = {w[4]: w for w in words}
            for word in words:
                assert 60 <= word[1] < word[3] < page.rect.height - 60, (pdf, i, word)
                positions[i, word[4]] = word[1]
            for tag, first, last in ranges[i]:
                rows = [by_id[f'{tag}{j:02}'] for j in range(first, last + 1)]
                assert all(a[3] < b[1] for a, b in zip(rows, rows[1:])), (tag, rows)
                for j in range(first, last + 1, 2):
                    group, row = by_id[f'{tag}G{j:02}'], by_id[f'{tag}{j:02}']
                    assert group[2] < row[0] and abs(group[1] - row[1]) < 1, (group, row)
            for a in words:
                for b in words:
                    if a is not b:
                        assert a[2] <= b[0] or b[2] <= a[0] or a[3] <= b[1] or b[3] <= a[1], (a, b)
            chains = ((('LEFT', 'OPEN', 'A01'), ('RIGHT', 'START', 'C01')),
                      (('LEFT', 'A21', 'A30', 'MIDDLE', 'B01'), ('RIGHT', 'C17', 'C26', 'STOP')),
                      (('LEFT', 'B11', 'B26', 'CLOSE', 'END'),))
            for chain in chains[i]:
                assert all(by_id[a][3] < by_id[b][1] for a, b in zip(chain, chain[1:])), (pdf, i, chain)
                order = [w[4] for w in words if w[4] in chain]
                assert order == list(chain), (pdf, i, order, chain)
    print('PASS', pdf.name, '3 pages, all 82 rows, 41 merged pairs, repeated headers, no text overlaps')
    return positions


def parallel_check(args):
    folder = args.output / 'parallel'
    folder.mkdir()
    path = folder / 'parallel.docx'
    parallel_fixture(path)
    shot = designer['SHOT']
    steps = (shot.format('editor') + 'keydown 80 1\nkeyup 80 1\nwait 1700\n' + shot.format('preview') +
             'keydown 34 0\nkeyup 34 0\nwait 950\n' + shot.format('middle') +
             'keydown 35 0\nkeyup 35 0\nwait 950\n' + shot.format('last') + 'keydown 27 0\nkeyup 27 0\nwait 800\n')
    designer['reports']['ui'](args.exe, path, 'parallel', steps + designer['reports']['save']('returned.docx'))
    for name in ('editor', 'preview', 'middle', 'last'):
        designer['preview'](folder, name)
        with Image.open(folder / f'{name}.png') as image:
            counts = {rgb: pixels for pixels, rgb in image.getcolors(1920 * 1182)}
            green, blue, gold, coral = [counts.get(rgb, 0) for rgb in
                                        [(20, 124, 104), (71, 135, 203), (241, 191, 86), (239, 84, 45)]]
            print(name, green, blue, gold, coral)
            assert green > 40000 and gold > 10000, name
            if name == 'last':
                assert blue == 0 and coral > 1000, name
            else:
                assert blue > 30000 and coral == 0, name
    with ZipFile(path) as source, ZipFile(folder / 'returned.docx') as saved:
        original, returned = [ET.fromstring(z.read('word/document.xml')) for z in (source, saved)]
        for tag, count in [('tbl', 4), ('tr', 84), ('vMerge', 82), ('tblHeader', 1)]:
            assert len(returned.findall('.//{*}' + tag)) == count, tag
        assert [t.text for t in original.findall('.//{*}t') if t.text] == [
            t.text for t in returned.findall('.//{*}t') if t.text]
    positions = parallel_pdf(designer['reports']['export'](args.exe, path))
    if args.office:
        reference = folder / 'parallel-word.pdf'
        export_word = runpy.run_path(str(ROOT / 'tests/verify_report_pages.py'))['native']
        export_word(path, reference)
        native = parallel_pdf(reference)
        compare_order(path.with_suffix('.pdf'), reference)
        saved = folder / 'returned-word.pdf'
        export_word(folder / 'returned.docx', saved)
        reopened = parallel_pdf(saved)
        assert max(abs(y - reopened[key]) for key, y in native.items()) < 0.1
        delta = max(abs(y - native[key]) for key, y in positions.items())
        assert delta < 2, delta
        print(f'PASS {len(native)} text positions compared with Word, max vertical difference {delta:.2f} pt')


def check(args):
    folder = args.output
    folder.mkdir(parents=True)
    path = folder / 'nested.docx'
    fixture(path)
    shot = designer['SHOT']
    steps = (shot.format('editor') + 'keydown 80 1\nkeyup 80 1\nwait 1700\n' + shot.format('preview') +
             'keydown 35 0\nkeyup 35 0\nwait 850\n' + shot.format('last') + 'keydown 27 0\nkeyup 27 0\nwait 800\n')
    designer['reports']['ui'](args.exe, path, 'nested', steps + designer['reports']['save']('returned.docx'))
    for name in ('editor', 'preview', 'last'):
        designer['preview'](folder, name)
        with Image.open(folder / f'{name}.png') as image:
            colors = image.getcolors(1920 * 1182)
            count = {rgb: pixels for pixels, rgb in colors}
            green = count.get((20, 124, 104), 0)
            coral = count.get((239, 84, 45), 0)
            print(name, green, coral)
            assert green > 10000 and (coral > 500 if name == 'last' else coral == 0), name
    with ZipFile(folder / 'returned.docx') as z:
        xml = z.read('word/document.xml')
        assert xml.count(b'<w:tbl>') == 2 and xml.count(b'RECORD-') == 54
        assert xml.index(b'BEFORE') < xml.index(b'RECORD-36-1') < xml.index(b'AFTER') < xml.index(b'END')
    pdfs = [designer['reports']['export'](args.exe, path)]
    if args.office:
        reference = folder / 'nested-word.pdf'
        runpy.run_path(str(ROOT / 'tests/verify_report_pages.py'))['native'](path, reference)
        pdfs.append(reference)
        compare_order(pdfs[0], reference)
    for pdf in pdfs:
        with pymupdf.open(pdf) as doc:
            assert len(doc) == 2, len(doc)
            for page, first, last in ((doc[0], 1, 22), (doc[1], 23, 36)):
                rows = [w for w in page.get_text('words') if w[4].endswith('-1')]
                assert [w[4] for w in rows] == [f'RECORD-{i:02}-1' for i in range(first, last + 1)], rows
                assert all(a[3] < b[1] for a, b in zip(rows, rows[1:]))
            assert doc[1].search_for('AFTER')[0].y0 > rows[-1][3]
            assert doc[1].get_text().split()[-2:] == ['AFTER', 'END']
        print('PASS', pdf.name, '22 rows followed by 14 rows')
    print('PASS two pages, mixed insets, nested vertical merges, terminal row on final page and roundtrip')


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    args = parse(__file__, __doc__, office=True)
    check(args)
    parallel_check(args)
    deep_check(args)
    long_check(args)
