"""Compare narrow Word report panels, independent widths and native chart labels on isolated desktops."""
from io import BytesIO
from pathlib import Path
import runpy
from shutil import copyfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

import pymupdf

TESTS = Path(__file__).resolve().parent
reflow = runpy.run_path(str(TESTS / 'verify_report_reflow.py'))
report, gates, W = reflow['report'], reflow['GATES'], reflow['W']
NAMES = ['净销售额', '毛利额', '净回款', '内部成本']
GROUPS = [('华东', range(1, 22)), ('华南', range(22, 28))]


def amount(index, column):
    return (9800000000 + index, -9700000000 - index, 8700000000 + index, -8100000000 - index)[column]


def values(indices, columns, mixed):
    row = []
    for c in columns:
        value = sum(amount(i, c) for i in indices)
        if mixed and c == 3:
            value /= len(indices)
        row.append(f'{value:,.2f}')
    return row


def expected_pages(grouped, mixed):
    panels = [[i] for i in range(4)] if grouped else [[0, 1], [2, 3]]
    for summary in ([True] if mixed else [True, False]):
        for columns in panels:
            suffix = '–'.join(str(c+1) for c in columns)
            title = ('区域汇总' if summary else ('分组明细' if grouped else '明细记录')) + ' · 指标 ' + suffix
            header = ['区域'] + [NAMES[c] + ((' · 平均值' if c == 3 else ' · 合计') if mixed else '') for c in columns]
            if summary:
                rows = [[name, *values(indices, columns, mixed)] for name, indices in GROUPS]
                rows.append(['汇总' if mixed else '合计', *values(range(1, 28), columns, mixed)])
                yield title, [header, *rows]
            elif grouped:
                for j, (name, start, end) in enumerate([('华东', 1, 12), ('华东', 12, 22), ('华南', 22, 28)]):
                    rows = [[name, *values([k], columns, False)] for k in range(start, end)]
                    if j > 0:
                        rows.append([name + ' · 小计', *values(GROUPS[j-1][1], columns, False)])
                    yield f'{title}    {j+1} / 3', [header, ['区域  ·  ' + name + ('（续）' if j == 1 else '')], *rows]
            else:
                rows = [[name, *values([i], columns, False)] for name, indices in GROUPS for i in indices]
                yield title + '    1 / 2', [header, *rows[:14]]
                yield title + '    2 / 2', [header, *rows[14:]]


def check_docx(path, width, pages):
    with ZipFile(path) as z:
        report['check_parts'](z)
        xml = z.read('word/document.xml')
        root = ET.fromstring(xml)
        chart = ET.fromstring(z.read('word/charts/chart1.xml'))
        assert chart.find('.//{*}showVal').get('val') == '0'
        assert len(chart.findall('.//{*}ser')) == 1
        assert chart.find('.//{*}ser/{*}spPr/{*}solidFill/{*}srgbClr').get('val') == '0D766E'
        assert chart.find('.//{*}barChart/{*}ser/{*}invertIfNegative').get('val') == '0'
        numbers = [float(pt.text) for pt in chart.findall('.//{*}val/{*}numRef/{*}numCache/{*}pt/{*}v')]
        assert numbers == ([-8100000011, -8100000024.5] if 'summary' in path.stem else [205800000231, 58800000147])
        with ZipFile(BytesIO(z.read('word/embeddings/ZanChartData1.xlsx'))) as book:
            sheet = ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
            assert sheet.find('{*}dimension').get('ref') == 'A1:B3'
            assert [float(sheet.find(f'.//{{*}}c[@r="B{i}"]/{{*}}v').text) for i in (2, 3)] == numbers
    edited = path.stem.endswith('-widths')
    if not edited:
        with ZipFile(gates / f'report-{path.stem}-again.docx') as again:
            assert xml == again.read('word/document.xml'), 'second refresh changed layout'
    size = root.find('.//{*}pgSz')
    assert int(size.get(W+'w')) == width + 2306 and size.get(W+'orient') == 'portrait'
    blocks = list(root.find('{*}body'))[3:-1]
    assert len(blocks) == len(pages)*2
    widths = []
    for i, (title, expected) in enumerate(pages):
        heading, table = blocks[2*i:2*i+2]
        assert ''.join(heading.itertext()) == title
        assert (heading.find('.//{*}pageBreakBefore') is not None) == (i > 0)
        grid = [int(col.get(W+'w')) for col in table.findall('{*}tblGrid/{*}gridCol')]
        assert sum(grid) == width and len(grid) == len(expected[0])
        widths.append(grid)
        rows = table.findall('{*}tr')
        assert len(rows) == len(expected)
        for row, data in zip(rows, expected):
            cells = row.findall('{*}tc')
            assert [''.join(c.itertext()) for c in cells] == data, (i, data, ''.join(row.itertext()))
            sizes = [int(c.find('{*}tcPr/{*}tcW').get(W+'w')) for c in cells]
            assert sizes == ([width] if len(cells) == 1 else grid), (i, data, sizes, grid)
    if edited:
        first = 4 if 'grouped' in path.stem else 2
        assert widths[first][0] - widths[first+1][0] == 200
        assert xml.count(b'F7D59B') == 1
    print('PASS', path.name, 'exact headers, signed amounts, totals, widths, chart cache and embedded workbook')
    return widths


def compact(text):
    return ''.join(text.split())


def check_preview(page):
    """A fixed 2:1 bitmap in a narrow frame used to squash the tick and category text."""
    image, = page.get_image_info(xrefs=True)
    frame = pymupdf.Rect(image['bbox'])
    sx, sy = image['width'] / frame.width, image['height'] / frame.height
    assert abs(sx / sy - 1) < .005 and min(sx, sy) >= 1.99, (frame, sx, sy)
    pix = pymupdf.Pixmap(page.parent, image['xref'])
    assert pix.n == 3
    data = pix.samples
    stride = pix.stride
    # A single-series legend must have its own row below both bars and their category labels.
    ink = bytes.fromhex('0D766E')
    rows = [data[y*stride:(y+1)*stride].count(ink) for y in range(pix.height)]
    legend = int(pix.height * .85)
    assert max(rows[:legend]) >= 40 and 6 <= max(rows[legend:]) <= 12, (frame, rows)
    bar_end = max(y for y in range(legend) if rows[y] > 20)
    marker = min(y for y in range(legend, pix.height) if rows[y] > 5)
    assert marker - bar_end >= 35, (frame, bar_end, marker)


def check_pdf(path, width, pages, grids):
    with pymupdf.open(path) as doc:
        assert len(doc) == len(pages), (path, len(doc))
        for i, (title, rows) in enumerate(pages):
            page = doc[i]
            assert abs(page.rect.width - (width+2306)/20) < 1
            text = compact(page.get_text())
            expected = compact(title + ''.join(''.join(row) for row in rows))
            assert expected in text and f'第{i+1}/{len(doc)}页' in text, (path, i, expected, text)
            words = page.get_text('words')
            # Check physical columns and unbroken numeric strings, including minus signs and commas.
            table_top = min(w[1] for w in words if w[4] == '区域' and (i > 0 or w[1] > 310))
            numeric = [w for w in words if w[1] > table_top and ',' in w[4]]
            expected_numbers = [(c, value) for row in rows[1:] for c, value in enumerate(row) if c]
            assert [w[4] for w in numeric] == [v for c, v in expected_numbers], (path, i, numeric)
            if path.stem.endswith('-widths') and i == (5 if 'grouped' in path.stem else 3):
                assert any(b.contains(pymupdf.Rect(numeric[0][:4])) for b in reflow['fills'](page, 'F7D59B'))
            for word, (c, value) in zip(numeric, expected_numbers):
                left = (1153 + sum(grids[i][:c])) / 20
                right = left + grids[i][c] / 20
                assert left < word[0] < word[2] < right and word[3] < page.rect.height - 60, (path, i, word, left, right)
            if i == 0:
                if not path.name.startswith('office-'):
                    check_preview(page)
                section = min(w[1] for w in words if w[4] == '区域汇总')
                chart = [w for w in words if 125 < w[1] < section - 1]
                for j, w in enumerate(chart):
                    assert w[3] < section and w[4] != '-', (path, w)
                    for other in chart[j+1:]:
                        if w[5:7] != other[5:7]:
                            assert (w[2] <= other[0]+0.5 or other[2] <= w[0]+0.5 or
                                    w[3] <= other[1]+0.5 or other[3] <= w[1]+0.5), (path, w, other)
    print('PASS', path.name, len(pages), 'pages, correct column boundaries, no clipped or wrapped amounts')


def compare_overview(export, reference, width):
    """Word draws the chart as paths while the desktop embeds a raster preview."""
    with pymupdf.open(export) as actual, pymupdf.open(reference) as word:
        def footer(p):
            spans = [s for block in p.get_text('dict')['blocks']
                     for line in block.get('lines', []) for s in line['spans']
                     if s['origin'][1] > p.rect.height - 60 and s['text'].strip()]
            assert compact(''.join(s['text'] for s in spans)) == f'第{p.number+1}/{len(p.parent)}页'
            return spans[0]['origin'][0], spans[0]['origin'][1], spans[0]['size']

        assert len(actual) == len(word)
        deltas = [tuple(abs(x-y) for x, y in zip(footer(p), footer(q)))
                  for p, q in zip(actual, word, strict=True)]
        dx, dy, ds = map(max, zip(*deltas))
        assert dx < .5 and dy < .25 and ds < .1, (export, deltas)
        print(f'{export.name} {len(actual)} footers, max x {dx:.3f}, baseline {dy:.3f}, size {ds:.3f} pt')
        page = actual[0]
        image, = page.get_image_info()
        frame = pymupdf.Rect(image['bbox'])
        expected = next(d['rect'] for d in word[0].get_drawings()
                        if abs(d['rect'].width - width / 20) < .2 and abs(d['rect'].height - 180) < .2)
        bars = [item[1] for d in word[0].get_drawings() if d['fill'] and
                all(abs(a*255-b) < 2 for a, b in zip(d['fill'], bytes.fromhex('0D766E')))
                for item in d['items'] if item[0] == 're' and item[1].height > 10]
        assert len(bars) == 2 and all(expected.contains(bar) for bar in bars), (export, bars)
        if 'summary' in export.stem:
            assert abs(bars[0].y0-bars[1].y0) < .2 and bars[0].y1 < bars[1].y1, bars
        delta = max(abs(x-y) for x, y in zip(frame, expected))
        assert delta < 1, (export, frame, expected)
        headers = [min(box.y0 for box in reflow['fills'](p, '144252')) for p in (page, word[0])]
        assert abs(headers[0] - headers[1]) < 1, (export, headers)
        def origins(p):
            # Word's native chart also contains category names. Exclude its drawing area.
            return [(s['text'].strip(), s['origin'][1]) for block in p.get_text('dict')['blocks']
                    for line in block.get('lines', []) for s in line['spans']
                    if s['text'].strip() and not frame.y0 <= s['origin'][1] <= frame.y1 + .5]

        a, b = origins(page), origins(word[0])
        errors = {}
        for prefix in ('已确认销售', '区域销售', '区域汇总', '区域', '华东', '华南'):
            def locate(spans):
                return next(y for text, y in spans if text == prefix or text.startswith(prefix+' '))
            errors[prefix] = abs(locate(a) - locate(b))
        for amount in (text for text, y in a if ',' in text and y > headers[0]):
            errors[amount] = abs(next(y for t, y in a if t == amount) - next(y for t, y in b if t == amount))
        assert len(errors) >= 9, errors
        assert max(errors.values()) < .5, (export, errors)
        print(f'{export.name} source, title, section, header, two rows and amounts, max baseline delta {max(errors.values()):.3f} pt')
        section = page.search_for('区域汇总')[0]
        assert frame.y1 < section.y0 < section.y1 < headers[0], (export, frame, section, headers)
        print(f'{export.name} frame delta {delta:.3f} pt, table delta {abs(headers[0]-headers[1]):.3f} pt')


def verify(args):
    args.output.mkdir(parents=True)
    for name in ['columns', 'columns-grouped', 'columns-summary', 'columns-widths', 'columns-grouped-widths']:
        path = args.output / (name + '.docx')
        copyfile(gates / ('report-' + path.name), path)
        grouped = 'grouped' in name
        width = 4000 if grouped else 6100
        pages = list(expected_pages(grouped, 'summary' in name))
        grids = check_docx(path, width, pages)
        check_pdf(report['export'](args.exe, path), width, pages, grids)
        if args.office:
            target = args.output / ('office-' + name + '.pdf')
            reflow['checks']['native'](path, target)
            check_pdf(target, width, pages, grids)
            compare_overview(path.with_suffix('.pdf'), target, width)


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    verify(parse(__file__, __doc__, office=True))
