"""Check report reflow and nine-row nested merges in Zan Office and optionally Word and PowerPoint."""
from pathlib import Path
from itertools import groupby
import runpy
from shutil import copyfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pymupdf
from PIL import Image, ImageChops

TESTS = Path(__file__).resolve().parent
refresh = runpy.run_path(str(TESTS / 'verify_report_refresh.py'))
checks = refresh['checks']
report = checks['report']
GATES = refresh['GATES']
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def compact(node):
    return ''.join(''.join(node.itertext()).split())


def fills(page, color):
    rgb = tuple(bytes.fromhex(color))
    return [d['rect'] for d in page.get_drawings() if d.get('fill') and
            tuple(round(c * 255) for c in d['fill']) == rgb]


def check_tables(path, pages):
    refresh['check_pdf'](path, pages)
    with pymupdf.open(path) as doc:
        if path.stem.endswith('flat'):
            count = 0
            for i in range(3, len(doc)):
                page = doc[i]
                boxes = [b for b in fills(page, 'F7D59B') if b.height > 70]
                for box in boxes:
                    assert abs(box.height - 80) < 1
                    amounts = [w[4] for w in page.get_text('words') if w[0] > box.x1 and
                               box.y0 < w[1] < w[3] < box.y1]
                    n = 1 + 3 * count
                    assert amounts == [f'{n}.00', f'{n+200}.00'], (path, i, box, amounts)
                    count += 1
            assert count == 13
        else:
            for i, header, label in [(2, '793558', 'F8E5CC'), (3, '153759', 'E3E5FF')]:
                head = max(fills(doc[i], header), key=lambda r: r.width)
                band = max(fills(doc[i], label), key=lambda r: r.width)
                assert head.width > 150 and band.width > 470 and abs(head.y1 - band.y0) < 1
    print('PASS', path.name, 'rendered fills and row placement')


def rebuilt(path):
    with ZipFile(path) as archive:
        report['check_parts'](archive)
        root = ET.fromstring(archive.read('word/document.xml'))
    tables = root.findall('.//{*}tbl')[1:]
    assert all(t.find('{*}tblPr/{*}tblCellMar/{*}right').get(W+'w') == '260' for t in tables)
    rows = [row for table in tables for row in table.findall('{*}tr')[1:]
            if len(row.findall('{*}tc')) == 3 and compact(row.find('{*}tc')) in ('华东', '华南')]
    assert len(rows) == 38
    for i, row in enumerate(rows, 1):
        assert [compact(c) for c in row.findall('{*}tc')][1:] == [f'{i}.00', f'{200+i}.00']
        assert (b'FFC5A1' in ET.tostring(row)) == (i == 1)
        override = row.findall('{*}tc')[1].find('{*}tcPr/{*}tcMar/{*}right')
        assert (override.get(W+'w') if override is not None else None) == ('420' if i == 1 else None)
    return [compact(t) for t in tables]


def check_rebuilt(path, pages):
    refresh['check_pdf'](path, pages)
    with pymupdf.open(path) as doc:
        highlights = [(page.number, box) for page in doc for box in fills(page, 'FFC5A1') if box.height > 25]
        (index, box), = highlights
        assert index == 1 and doc[index].get_text('text', clip=box).strip() == '1.00', (path, index, box)
        amounts = {w[4]: box.x1-w[2] for w in doc[index].get_text('words') if w[4] in ('1.00', '2.00')}
        assert abs(amounts['1.00']-21) < .2 and abs(amounts['2.00']-13) < .2, (path, amounts)
        print('PASS', path.name, '21 pt override and 13 pt inherited right margin')
        print('PASS', path.name, 'recreated row moved back with original style and refreshed amount')


def check_narrow(path, pages):
    refresh['check_pdf'](path, pages)
    with pymupdf.open(path) as doc:
        highlights = [(page.number, box) for page in doc for box in fills(page, 'F7D59B') if box.height > 45]
        (index, box), = highlights
        assert doc[index].get_text('text', clip=box).strip() == '18.00', (path, index, box)
        assert abs(box.height - 58.85) < .5, (path, box)
        print('PASS', path.name, 'highlight on amount 18.00 after reflow, height', round(box.height, 2), 'pt')


def narrow(path):
    with ZipFile(path) as archive:
        report['check_parts'](archive)
        root = ET.fromstring(archive.read('word/document.xml'))
    tables = root.findall('.//{*}tbl')[1:]
    assert len(tables) >= 3
    i = 0
    for table in tables:
        assert table.find('{*}tblGrid/{*}gridCol').get(W+'w') == '480'
        for row in table.findall('{*}tr')[1:]:
            cells = [compact(c) for c in row.findall('{*}tc')]
            if len(cells) == 1 or cells[0].endswith('小计'):
                continue
            i += 1
            assert cells == ['华东' if i <= 34 else '华南', f'{i}.00', f'{200+i}.00'], cells
            assert (b'F7D59B' in ET.tostring(row)) == (i == 18)
    assert i == 38
    print('PASS', path.name, 'manual widths across', len(tables), 'detail pages, 38 amounts and highlighted row')
    return [compact(t) for t in tables]


def local_summary(path):
    with ZipFile(path) as archive, ZipFile(GATES / f'report-{path.stem}-again.docx') as again:
        report['check_parts'](archive)
        xml = archive.read('word/document.xml')
        assert xml == again.read('word/document.xml')
    tables = ET.fromstring(xml).findall('.//{*}tbl')
    keys = list(range(1, 13))
    if path.stem in ('summary-remove', 'summary-replace'):
        keys.remove(4)
    if path.stem == 'summary-replace':
        keys.append(13)
    dropped = {'summary-drop-first': 0, 'summary-drop-page': 1, 'summary-drop-last': 2}.get(path.stem)
    def original_page(i):
        return 0 if i <= 7 else 1 if i <= 10 else 2
    keys = [i for i in keys if original_page(i) != dropped]
    pages = {p: [] for p in range(3) if p != dropped}
    for i in keys:
        pages[original_page(i)].append([f'区域{i}', f'{i}.00', f'{200+i}.00'])
    pages[max(pages)].append(['合计', f'{sum(keys)}.00', f'{200*len(keys)+sum(keys):,}.00'])
    for table, (page, rows) in zip(tables, pages.items(), strict=True):
        width = table.find('{*}tblGrid/{*}gridCol').get(W+'w')
        if path.stem == 'summary-donor' and page == 2:
            assert 3092 < int(width) < 8700
        else:
            assert width == ('640' if page == 1 else '3092')
        if page == 1 or dropped is not None:
            assert table.find('{*}tblPr/{*}tblCellMar/{*}right').get(W+'w') == ('100', '260', '380')[page]
        if dropped is not None:
            color = table.findall('{*}tr/{*}tc')[1].find('{*}tcPr/{*}shd').get(W+'fill')
            assert (color == '28416F') == (page == 2)
        if path.stem in ('summary-repair', 'summary-donor'):
            widths = [int(c.get(W+'w')) for c in table.findall('{*}tblGrid/{*}gridCol')]
            if page == 1 and path.stem == 'summary-donor':
                assert widths == [640, 5751, 3209], widths
            elif page == 1:
                assert 450 < widths[1] < 5751 and sum(widths) == 9600, widths
            elif path.stem == 'summary-donor' and page == 2:
                assert min(widths[1:]) > 450 and sum(widths) == 9600, widths
            else:
                assert widths == [3092, 3299, 3209], widths
            for row in table.findall('{*}tr'):
                assert [int(c.get(W+'w')) for c in row.findall('{*}tc/{*}tcPr/{*}tcW')] == widths
        actual = [[compact(c) for c in row.findall('{*}tc')] for row in table.findall('{*}tr')[1:]]
        assert actual == rows, actual
    return [compact(t) for t in tables]


def summary_chart(page):
    """Read the actual Word preview pixels, independently of the source chart cache."""
    info, = page.get_image_info(xrefs=True)
    pix = pymupdf.Pixmap(page.parent, info['xref'])
    image = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
    assert image.size == (960, 480)
    assert image.getpixel((0, 0)) == (255, 255, 255)
    for point in ((0, 100), (480, 0), (959, 100), (480, 479)):
        assert max(image.getpixel(point)) < 200, point

    def runs(projection):
        for ink, group in groupby(range(len(projection)), key=lambda k: bool(projection[k])):
            if ink:
                cells = list(group)
                yield cells[0], cells[-1]+1

    teal = ImageChops.difference(image, Image.new('RGB', image.size, '#0D766E'))
    mask = teal.convert('L').point(lambda n: 0 if n else 255).crop((0, 0, 960, 400))
    black = image.convert('L').point(lambda n: 255 if n < 124 else 0)
    ticks = list(runs(black.crop((5, 65, 68, 408)).getprojection()[1]))
    assert len(ticks) == 8, ticks
    boxes = []
    labels = []
    for left, right in runs(mask.getprojection()[0]):
        _, top, _, bottom = mask.crop((left, 0, right, 400)).getbbox()
        boxes.append((left, top, right, bottom))
        x = (left + right)//2
        ink = black.crop((x-33, bottom+12, x+34, bottom+44))
        assert ink.getbbox(), (left, right)
        labels.append(ink.crop(ink.getbbox()))
    assert len(boxes) == 12 and len({b[3] for b in boxes}) == 1
    # The final three labels need both the shared prefix and two distinct digits.
    assert all(ink.width >= 56 for ink in labels[9:])
    assert len({ink.crop((0, 0, 36, ink.height)).tobytes() for ink in labels}) == 1
    assert len({ink.tobytes() for ink in labels}) == 12
    span = ticks[-1][0] - ticks[0][0]
    assert all(abs((b[3]-b[1])/span - n/14) < .01 for n, b in enumerate(boxes, 1))
    x, y = info['bbox'][:2]
    return [tuple(a/2 + (x if i % 2 == 0 else y) for i, a in enumerate(b)) for b in boxes]


def check_local_summary(path, pages):
    refresh['check_pdf'](path, pages)
    with pymupdf.open(path) as doc:
        box, = [b for b in fills(doc[-1], 'F7D59B') if b.height > 30]
        name = path.stem.removeprefix('office-')
        total = {'local-summary': '78.00', 'summary-repair': '78.00', 'summary-donor': '78.00', 'summary-drop-page': '51.00',
                 'summary-drop-first': '50.00', 'summary-drop-last': '55.00',
                 'summary-remove': '74.00', 'summary-replace': '87.00'}[name]
        assert doc[-1].get_text('text', clip=box).strip() == total
        last = {'summary-replace': '区域13', 'summary-drop-last': '区域10'}.get(name, '区域12')
        assert last in ''.join(doc[-1].get_text().split())
        if name in ('summary-drop-page', 'summary-drop-first'):
            assert any(b.height > 25 for b in fills(doc[-1], '28416F'))
        if name not in ('local-summary', 'summary-drop-first'):
            # Word paints both the full cell and a second rectangle behind the text.
            anchor, = [b for b in fills(doc[1], 'DEED92') if b.height > 30]
            assert doc[1].get_text('text', clip=anchor).strip() == '7.00'
        if path.stem in ('local-summary', 'summary-repair'):
            summary_chart(doc[0])
            print('PASS 12 distinct category labels, rounded frame and eight ticks from 0 to 14')
        print('PASS', path.name, 'category boundaries, repeated headers, final total and highlight after two refreshes')


def amount_positions(path):
    with pymupdf.open(path) as doc:
        # Skip the cover chart, which also contains decimal axis labels in Word.
        return [(p.number, s['text'], *s['origin']) for p in doc if p.number
                for b in p.get_text('dict')['blocks'] for line in b.get('lines', [])
                for s in line['spans'] if s['text'].endswith('.00')]


def local_flat(path):
    with ZipFile(path) as archive, ZipFile(GATES / 'report-local-again.docx') as again:
        report['check_parts'](archive)
        xml = archive.read('word/document.xml')
        assert xml == again.read('word/document.xml'), 'page layouts changed after second refresh'
    tables = ET.fromstring(xml).findall('.//{*}tbl')[1:]
    i = 0
    for page, (table, count) in enumerate(zip(tables, (13, 10, 15), strict=True)):
        width = table.find('{*}tblGrid/{*}gridCol').get(W+'w')
        assert width == ('640' if page == 1 else '2950')
        if page == 1:
            assert table.find('{*}tblPr/{*}tblCellMar/{*}right').get(W+'w') == '260'
        rows = table.findall('{*}tr')[1:]
        assert len(rows) == count
        for row in rows:
            i += 1
            cells = [compact(c) for c in row.findall('{*}tc')]
            assert cells == ['华东' if i <= 34 else '华南', f'{i}.00', f'{200+i}.00'], cells
            assert (b'F7D59B' in ET.tostring(row)) == (i == 26)
    return [compact(t) for t in tables]


def local_groups(path):
    with ZipFile(path) as archive, ZipFile(GATES / 'report-local-groups-again.docx') as again:
        report['check_parts'](archive)
        xml = archive.read('word/document.xml')
        assert xml == again.read('word/document.xml'), 'group boundaries moved on second refresh'
    tables = ET.fromstring(xml).findall('.//{*}tbl')[1:]
    i = 0
    for page, (table, count) in enumerate(zip(tables, (12, 9, 13, 4), strict=True)):
        width = table.find('{*}tblGrid/{*}gridCol').get(W+'w')
        assert width == ('640' if page == 1 else '3355')
        if page == 1:
            assert table.find('{*}tblPr/{*}tblCellMar/{*}right').get(W+'w') == '260'
        rows = table.findall('{*}tr')[1:]
        region = '华南' if page == 3 else '华东'
        assert compact(rows[0]) == '区域·' + region + ('（续）' if page in (1, 2) else '')
        assert (b'F8E5CC' in ET.tostring(rows[0])) == (page == 1)
        if page >= 2:
            assert compact(rows.pop()) == ('华东·小计595.007,395.00' if page == 2 else '华南·小计146.00946.00')
        assert len(rows) == count + 1
        for row in rows[1:]:
            i += 1
            assert [compact(c) for c in row.findall('{*}tc')] == [region, f'{i}.00', f'{i+200}.00']
            assert (b'F7D59B' in ET.tostring(row)) == (i == 24)
    return [compact(t) for t in tables]


def check_local(path, pages):
    refresh['check_pdf'](path, pages)
    grouped = path.stem.endswith('groups')
    value = '24.00' if grouped else '26.00'
    counts = (12, 9, 14, 5) if grouped else (13, 10, 15)
    with pymupdf.open(path) as doc:
        # Word also paints a shorter rectangle behind the text in the same cell.
        highlights = [(page.number, box) for page in doc for box in fills(page, 'F7D59B') if box.height > 30]
        (index, box), = highlights
        assert index == 3 and doc[index].get_text('text', clip=box).strip() == value, (path, index, box)
        for i, count in enumerate(counts, 1):
            margin = 13 if i == 2 else 5
            amounts = [w for w in doc[i].get_text('words') if w[4].endswith('.00') and w[2] < 400]
            assert len(amounts) == count and all(abs(box.x1-w[2]-margin) < .25 for w in amounts), (i, amounts)
        print('PASS', path.name, f'page-specific widths, 38 rows, moved highlight on {value}, stable second refresh')


def dropped_details(path):
    with ZipFile(path) as archive, ZipFile(GATES / f'report-{path.stem}-again.docx') as again:
        report['check_parts'](archive)
        xml = archive.read('word/document.xml')
        assert xml == again.read('word/document.xml'), path
    grouped = 'groups' in path.stem
    ranges = [(1, 12), (13, 24), (25, 34), (35, 38)] if grouped else [(1, 13), (14, 26), (27, 38)]
    removed = {'first': 0, 'middle': 1, 'last': len(ranges)-1}[path.stem.split('-')[-1]]
    pages = [i for i in range(len(ranges)) if i != removed]
    tables = ET.fromstring(xml).findall('.//{*}tbl')[1:]
    east = []
    for table, i in zip(tables, pages, strict=True):
        a, b = ranges[i]
        assert table.find('{*}tblPr/{*}tblCellMar/{*}right').get(W+'w') == str(100+40*i)
        header, *rows = table.findall('{*}tr')
        assert b'FF00CC' not in ET.tostring(header)
        if grouped:
            label = rows.pop(0)
            region = '华南' if i == 3 else '华东'
            repeat = bool(east) and i != 3
            assert compact(label) == '区域·'+region+('（续）' if repeat else '')
            assert (b'FFCFAA' in ET.tostring(label)) == (i == 1 and repeat)
            if i != 3:
                east.extend(range(a, b+1))
            if i >= 2:
                numbers = east if i == 2 else range(35, 39)
                assert compact(rows.pop()) == f'{region}·小计{sum(numbers):,.2f}{sum(n+200 for n in numbers):,.2f}'
        for row, n in zip(rows, range(a, b+1), strict=True):
            assert [compact(c) for c in row.findall('{*}tc')] == [
                '华东' if n <= 34 else '华南', f'{n}.00', f'{n+200}.00']
    return [compact(t) for t in tables]


def changed_details(path):
    with ZipFile(path) as archive, ZipFile(GATES / f'report-{path.stem}-again.docx') as again:
        report['check_parts'](archive)
        xml = archive.read('word/document.xml')
        assert xml == again.read('word/document.xml'), path
    grouped = 'groups' in path.stem
    replaced = path.stem.endswith('-replace')
    added = replaced or path.stem.endswith('-add')
    records = list(range(1, 39))
    if added:
        records.insert(3, 39)
        if replaced:
            records.remove(30)
    else:
        records.remove(4)
    anchor = 12 if grouped else 13
    counts = [anchor + (1 if added else -1)] + ([9, 13, 4] if grouped else [10, 15])
    if replaced:
        counts[2] -= 1
    tables = ET.fromstring(xml).findall('.//{*}tbl')[1:]
    pos = 0
    for i, (table, count) in enumerate(zip(tables, counts, strict=True)):
        width = int(table.find('{*}tblGrid/{*}gridCol').get(W+'w'))
        assert width == (640 if i == 1 else 3355 if grouped else 2950)
        if i == 1:
            assert table.find('{*}tblPr/{*}tblCellMar/{*}right').get(W+'w') == '260'
        rows = table.findall('{*}tr')[1:]
        if grouped:
            assert compact(rows.pop(0)) == ('区域·华东', '区域·华东（续）', '区域·华东（续）', '区域·华南')[i]
            if i == 2:
                east = [n for n in records if not 35 <= n <= 38]
                assert compact(rows.pop()) == f'华东·小计{sum(east):,.2f}{sum(n+200 for n in east):,.2f}'
            if i == 3:
                assert compact(rows.pop()) == '华南·小计146.00946.00'
        assert len(rows) == count
        for row in rows:
            n = records[pos]
            region = '华南' if 35 <= n <= 38 else '华东'
            assert [compact(c) for c in row.findall('{*}tc')] == [region, f'{n}.00', f'{n+200}.00']
            assert (b'F7D59B' in ET.tostring(row)) == (n == anchor)
            pos += 1
    assert pos == len(records)
    return [compact(t) for t in tables]


def check_changed(path, pages):
    refresh['check_pdf'](path, pages)
    with pymupdf.open(path) as doc:
        anchor = '12.00' if 'groups' in path.stem else '13.00'
        box, = [b for b in fills(doc[1], 'F7D59B') if b.height > 30]
        assert doc[1].get_text('text', clip=box).strip() == anchor
        assert all(w[1] < box.y1 for w in doc[1].get_text('words') if w[4].endswith('.00'))
        print('PASS', path.name, 'first detail page still ends on highlighted record', anchor)


def flat(path):
    with ZipFile(path) as archive, ZipFile(GATES / 'report-flat-again.docx') as again:
        report['check_parts'](archive)
        for part in ('word/document.xml', 'word/comments.xml'):
            assert archive.read(part) == again.read(part), part
        root = ET.fromstring(archive.read('word/document.xml'))
        comments = ET.fromstring(archive.read('word/comments.xml'))
    assert [(c.get(W+'id'), c.get(W+'author'), compact(c)) for c in comments] == [
        ('5', 'QA', '复核标题'), ('7', 'QA', '核对明细')]
    anchors = [(c.get(W+'id'), i, compact(p)) for i, p in enumerate(root.findall('{*}body/{*}p'))
               for c in p.findall('.//{*}commentReference')]
    assert anchors == [('5', 1, '区域销售·分类报表'), ('7', 5, '明细记录1/4')], anchors
    tables = root.findall('.//{*}tbl')
    assert len(tables) == 6
    rows = [row for table in tables[2:] for row in table.findall('{*}tr')[1:]]
    assert len(rows) == 38
    for i, row in enumerate(rows, 1):
        assert [compact(c) for c in row.findall('{*}tc')] == ['华东' if i <= 34 else '华南', f'{i}.00', f'{200+i}.00']
        assert (b'F7D59B' in ET.tostring(row)) == (i % 3 == 1)
        if i % 3 == 1:
            assert row.find('.//{*}trHeight').get(W+'val') == '1450'
    assert compact(tables[0]).endswith('华东595.007,395.00')
    assert compact(tables[1]).endswith('华南146.00946.00合计741.008,341.00')
    print('PASS two identical refreshes, two relocated comment anchors, 13 manual heights and fills')
    return [compact(t) for t in tables]


def variants(path):
    pages = refresh['detail_pages'](path)
    tables = ET.fromstring(refresh['document'](path)).findall('.//{*}tbl')
    for i, colors in [(2, ['793558', 'F8E5CC']), (3, ['153759', 'E3E5FF'])]:
        assert [r.find('{*}tc/{*}tcPr/{*}shd').get(W+'fill') for r in tables[i].findall('{*}tr')[:2]] == colors
    print('PASS independent header and continuation colors')
    return pages


def page_margins(path):
    with ZipFile(path) as z:
        report['check_parts'](z)
        root = ET.fromstring(z.read('word/document.xml'))
    tables = root.findall('.//{*}tbl')
    first = 2 if path.stem.endswith('flat') else 1
    details = tables[first:]
    widths = [[col.get(W+'w') for col in t.findall('{*}tblGrid/{*}gridCol')] for t in details]
    assert len(details) >= 3 and all(grid == widths[0] for grid in widths)
    margins = [int(t.find('{*}tblPr/{*}tblCellMar/{*}right').get(W+'w')) for t in details]
    assert margins == [100, 260, 380] + [100] * (len(details)-3), margins
    # Grouped reports share the cover with the summary. Flat reports here
    # start their two tall summary tables on fresh pages.
    return [compact(t) for t in tables], first, margins


def check_margins(path, expected):
    pages, first, margins = expected
    cover_tables = 1 if first == 1 else 0
    refresh['check_pdf'](path, pages[cover_tables:])
    with pymupdf.open(path) as doc:
        if cover_tables:
            assert pages[0] in ''.join(doc[0].get_text().split())
        amounts = []
        expected_amounts = [f'{n}.00' for n in range(201, 239)]
        for i, margin in enumerate(margins, first + 1 - cover_tables):
            page = doc[i]
            right = max(d['rect'].x1 for d in page.get_drawings() if d['fill'] and d['rect'].height > 20
                        and 100 < d['rect'].width < 250)
            for word in page.get_text('words'):
                if word[4] in expected_amounts:
                    assert abs(right - word[2] - margin/20) < .25, (path, i, word, right, margin)
                    amounts.append(word[4])
        assert amounts == expected_amounts, amounts
    print('PASS', path.name, '38 amounts, distinct 5, 13 and 19 pt page margins after two refreshes')


def slides(path):
    pages = []
    expanded = path.stem == 'expanded'
    count = 11 if expanded else 10
    with ZipFile(path) as z:
        report['check_parts'](z)
        presentation = ET.fromstring(z.read('ppt/presentation.xml'))
        assert len(presentation.findall('{*}sldIdLst/{*}sldId')) == count
        size = presentation.find('{*}sldSz')
        width, height = int(size.get('cx')), int(size.get('cy'))
        for i in range(1, count+1):
            tree = ET.fromstring(z.read(f'ppt/slides/slide{i}.xml')).find('.//{*}spTree')
            boxes = []
            for shape in tree:
                if shape.tag.endswith('}nvGrpSpPr') or shape.tag.endswith('}grpSpPr'):
                    continue
                frame = shape.find('.//{*}xfrm')
                origin, extent = frame.find('{*}off'), frame.find('{*}ext')
                x, y = int(origin.get('x')), int(origin.get('y'))
                w, h = int(extent.get('cx')), int(extent.get('cy'))
                assert 0 <= x < x+w <= width and 0 <= y < y+h <= height, (i, x, y, w, h)
                if (x, y, w, h) == (0, 0, width, height):
                    continue
                for left, top, right, bottom in boxes:
                    assert x+w <= left or y+h <= top or right <= x or bottom <= y, (i, boxes, x, y, w, h)
                boxes.append((x, y, x+w, y+h))
                table = shape.find('.//{*}tbl')
                if table is not None:
                    assert sum(int(c.get('w')) for c in table.findall('{*}tblGrid/{*}gridCol')) == w
                    assert sum(int(r.get('h')) for r in table.findall('{*}tr')) == h
                    if i == 3:
                        assert b'F7D59B' in ET.tostring(table)
                    if i == 3 and not expanded:
                        rows = table.findall('{*}tr')
                        heading = rows[0].findall('{*}tc')[1].find('.//{*}p')
                        assert [r.tag.split('}')[-1] for r in heading if not r.tag.endswith('}pPr')] == ['r', 'br', 'r']
                        assert [(r.find('{*}t').text, r.find('{*}rPr').get('sz')) for r in heading.findall('{*}r')] == [
                            ('净', '1200'), ('销售额', '1300')]
                        label, amount = rows[1].findall('{*}tc')[:2]
                        fmt = label.find('.//{*}pPr')
                        assert (fmt.get('marL'), fmt.get('indent')) == ('190500', '-63500')
                        assert fmt.find('{*}lnSpc/{*}spcPct').get('val') == '120000'
                        assert fmt.find('{*}spcAft/{*}spcPts').get('val') == '100'
                        assert label.find('.//{*}rPr').get('sz') == '1600'
                        assert amount.find('.//{*}pPr').get('marL', '0') == '0'
                        assert rows[2].findall('{*}tc')[1].find('.//{*}rPr').get('sz') == '1500'
                    if i == 4:
                        assert x == 840000
                        if expanded:
                            assert b'CFE5FC' in ET.tostring(table.findall('{*}tr')[1].findall('{*}tc')[1])
            pages.append(compact(tree))
    if expanded:
        assert '合计990.009,790.00' in pages[2] and '合计741.00' not in pages[2]
        assert '明细记录8/8' in pages[-1] and '华南44.00244.00' in pages[-1]
        assert all(pages[i].endswith(f'{i}/10') for i in range(1, count))
    else:
        assert '合计741.008,341.00' in pages[2]
    print('PASS all slide boxes, table dimensions, retained color and valid manual position')
    return pages


def check_slides(path, pages):
    expanded = len(pages) == 11
    with pymupdf.open(path) as pdf:
        assert len(pdf) == len(pages)
        for i, page in enumerate(pdf):
            text = ''.join(page.get_text().split())
            if i == 1:
                labels = (['净销售额合计990.00', '595.00', '395.00', '1/10'] if expanded else
                          ['净销售额合计741.00', '595.00', '146.00', '1/9'])
                assert all(label in text for label in labels), text
                continue
            if i == 2:
                assert any(b.width > 270 and b.height > 45 for b in fills(page, 'F7D59B'))
            if expanded and i == 3:
                assert any(b.width > 270 and b.height > 45 for b in fills(page, 'CFE5FC'))
            if i == 2 and not expanded:
                labels = {w[4]: w[0] for w in page.get_text('words')}
                heading = {w[4]: w[:4] for w in page.get_text('words') if w[4] in ('净', '销售额')}
                first, second = heading['净'], heading['销售额']
                assert 13 < second[1]-first[1] < 17 and abs(first[2]-second[2]) < 2, (path, heading)
                # Both engines include font leading in the CJK boxes. Check the actual ink
                # across the two lines, requiring at least 2 pt of unbroken dark background.
                clip = pymupdf.Rect(second[0]-1, first[1]+5, first[2]+1, second[1]+9)
                pix = page.get_pixmap(matrix=pymupdf.Matrix(4, 4), clip=clip)
                ink = ''.join('1' if any(min(pix.pixel(x, y)) > 180 for x in range(pix.width)) else '0'
                              for y in range(pix.height)).strip('0')
                assert '0'*8 in ink, (path, ink)
                assert abs(labels['华东']-labels['华南']-10) < .15, (path, labels)
                assert abs(labels['595.00']-labels['146.00']) < .15, (path, labels)
            assert text == pages[i], (path, i, text, pages[i])
            words = page.get_text('words')
            for j, word in enumerate(words):
                assert page.rect.contains(pymupdf.Rect(word[:4])), (path, i, word)
                for other in words[j+1:]:
                    if word[5:7] == other[5:7]:
                        continue
                    if not expanded and i == 2 and {word[4], other[4]} == {'净', '销售额'}:
                        continue  # Ink separation checked above.
                    assert (word[2] <= other[0]+0.5 or other[2] <= word[0]+0.5 or
                            word[3] <= other[1]+0.5 or other[3] <= word[1]+0.5), (path, i, word, other)
    print('PASS', path.name, len(pages), 'slides, chart labels, summary and details, no title/table text overlap')


def merge(path):
    nested_checks = runpy.run_path(str(TESTS / 'verify_word_nested.py'))
    p = nested_checks['paragraph']
    rows = []
    for i in range(9):
        label = p('REGION') + p('NORTH') if not i else p('')
        kind = 'restart' if i == 0 else 'continue'
        rows.append('<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="4300" w:hRule="atLeast"/></w:trPr>'
                    '<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>'
                    f'<w:vMerge w:val="{kind}"/><w:shd w:fill="D7E9ED"/></w:tcPr>{label}</w:tc>'
                    '<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/></w:tcPr>' + p(f'LINE{i}') + '</w:tc></w:tr>')
    nested = ('<w:tbl><w:tblPr><w:tblW w:w="6400" w:type="dxa"/></w:tblPr><w:tblGrid>'
              '<w:gridCol w:w="3200"/><w:gridCol w:w="3200"/></w:tblGrid>' + ''.join(rows) + '</w:tbl>')
    outer = ('<w:tbl><w:tblPr><w:tblW w:w="7500" w:type="dxa"/></w:tblPr>'
             '<w:tblGrid><w:gridCol w:w="7500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="7500" w:type="dxa"/>'
             '</w:tcPr>' + nested + p('AFTER') + '</w:tc></w:tr></w:tbl>')
    nested_checks['write_document'](path, outer)


def check_merge(path):
    result = {}
    with pymupdf.open(path) as pdf:
        assert len(pdf) == 3, (path, len(pdf))
        for i, page in enumerate(pdf):
            # The source package contains footer1.xml, but no section references it.
            assert '页' not in page.get_text(), (path, i, 'unreferenced footer rendered')
            shades = [b for b in fills(page, 'D7E9ED') if b.width > 150 and b.height > 200]
            assert all(any(b.y0 <= y <= b.y1 for b in shades) for y in range(63, 708, 5))
            assert max(b.y1 for b in shades) < 709
            words = [w for w in page.get_text('words') if w[4].isascii() and w[4][0].isalpha()]
            expected = (['REGION', 'NORTH'] if not i else []) + [f'LINE{k}' for k in range(3*i, 3*i+3)]
            if i == 2:
                expected += ['AFTER', 'END']
            assert [w[4] for w in words] == expected, (path, i, words)
            for word in words:
                result[word[4]] = word[1]
                assert 60 < word[1] < word[3] < page.rect.height - 60
            assert all(result[f'LINE{k}'] + 200 < result[f'LINE{k+1}'] for k in range(3*i, 3*i+2))
            if i == 0:
                assert result['REGION'] < result['NORTH'] < result['LINE1']
                assert abs(result['REGION'] - result['LINE0']) < 1
            if i == 2:
                assert result['LINE8'] + 200 < result['AFTER'] < result['END']
    print('PASS', path.name, 'nine-row nested merge, one label, all rows on three pages and both trailing paragraphs')
    return result


def verify(args):
    args.output.mkdir(parents=True)
    dropped = [(f'drop-{layout}-{side}.docx', dropped_details, refresh['check_pdf'])
               for layout in ('flat', 'groups') for side in ('first', 'middle', 'last')]
    for name, inspect, compare in [*dropped, ('rebuilt-flat.docx', rebuilt, check_rebuilt),
                                   ('rebuilt-groups.docx', rebuilt, check_rebuilt),
                                   ('narrow-flat.docx', narrow, check_narrow),
                                   ('narrow-groups.docx', narrow, check_narrow),
                                   ('local-flat.docx', local_flat, check_local),
                                   ('local-groups.docx', local_groups, check_local),
                                   ('changing-groups-add.docx', changed_details, check_changed),
                                   ('changing-groups-remove.docx', changed_details, check_changed),
                                   ('changing-groups-replace.docx', changed_details, check_changed),
                                   ('changing-flat-add.docx', changed_details, check_changed),
                                   ('changing-flat-remove.docx', changed_details, check_changed),
                                   ('changing-flat-replace.docx', changed_details, check_changed),
                                   ('local-summary.docx', local_summary, check_local_summary),
                                   ('summary-repair.docx', local_summary, check_local_summary),
                                   ('summary-donor.docx', local_summary, check_local_summary),
                                   ('summary-drop-page.docx', local_summary, check_local_summary),
                                   ('summary-drop-first.docx', local_summary, check_local_summary),
                                   ('summary-drop-last.docx', local_summary, check_local_summary),
                                   ('summary-remove.docx', local_summary, check_local_summary),
                                   ('summary-replace.docx', local_summary, check_local_summary),
                                   ('flat.docx', flat, check_tables),
                                   ('variants.docx', variants, check_tables),
                                   ('margins-flat.docx', page_margins, check_margins),
                                   ('margins-groups.docx', page_margins, check_margins),
                                   ('repaired.pptx', slides, check_slides),
                                   ('expanded.pptx', slides, check_slides), ('merge.docx', merge, None)]:
        path = args.output / name
        if inspect != merge:
            copyfile(GATES / ('report-' + name), path)
        expected = inspect(path)
        positions = []
        pdf = report['export'](args.exe, path)
        for native in [False, True] if args.office else [False]:
            if native:
                pdf = args.output / ('office-' + path.stem + '.pdf')
                checks['native'](path, pdf)
            if compare:
                compare(pdf, expected)
            else:
                positions.append(check_merge(pdf))
        if name in ('local-summary.docx', 'summary-repair.docx') and args.office:
            with pymupdf.open(path.with_suffix('.pdf')) as zan, pymupdf.open(pdf) as word:
                bars = summary_chart(zan[0])
                text = word[0].get_text().splitlines()
                assert all(f'{k}.00' in text for k in range(0, 15, 2))
                native_bars = [item[1] for d in word[0].get_drawings() if d['fill'] and
                               all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex('0D766E')))
                               for item in d['items'] if item[0] == 're' and item[1].height > 8]
                delta = max(abs(x-y) for a, b in zip(bars, native_bars, strict=True) for x, y in zip(a, b))
                assert delta < 1.5, (delta, bars, native_bars)
                print(f'PASS 12 bar outlines, maximum displacement from Word {delta:.3f} pt')
        if args.office and inspect in (local_summary, local_flat, local_groups, changed_details, dropped_details):
            changed_count = (78 if '-add.' in name else 76 if '-replace.' in name else 74) + (4 if 'groups' in name else 0)
            summary_count = {'summary-remove.docx': 24, 'summary-drop-page.docx': 20,
                             'summary-drop-first.docx': 12, 'summary-drop-last.docx': 22}.get(name, 26)
            count = {local_summary: summary_count, dropped_details: sum(s.count('.00') for s in expected),
                     local_flat: 76, local_groups: 80, changed_details: changed_count}[inspect]
            actual = amount_positions(path.with_suffix('.pdf'))
            reference = amount_positions(pdf)
            assert len(actual) == len(reference) == count
            assert [p[:2] for p in actual] == [p[:2] for p in reference]
            dx, dy = [max(abs(a[k]-b[k]) for a, b in zip(actual, reference)) for k in (2, 3)]
            assert dx < .25 and dy < .25, (dx, dy)
            print(f'PASS {name} {count} amounts on matching Word pages, x {dx:.3f} pt, baseline {dy:.3f} pt')
        if len(positions) == 2:
            delta = max(abs(y - positions[1][label]) for label, y in positions[0].items())
            assert delta < 2, (delta, positions)
            print(f'PASS all 13 merge text positions within {delta:.3f} pt of Word')


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    verify(parse(__file__, __doc__, office=True))
