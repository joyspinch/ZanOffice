"""Check chart frame ratio, dPt overrides, legend and OOXML gapWidth using desktop pixels."""
from io import BytesIO
import math
from pathlib import Path
import re
import runpy
from zipfile import ZipFile

import pymupdf
from PIL import Image, ImageChops, ImageFilter

ROOT = Path(__file__).resolve().parents[1]
TESTS = ROOT / 'tests'
reports = runpy.run_path(str(TESTS / 'smoke_office_reports.py'))
COLORS = ('18569D', 'ED7D31', '007E64', '18569D')
MARKERS = ('893EDF', 'E92689', '18BE5A')


def scatter(path, kind, reverse, multiple, *, xs=None, ys=None, smooth=False, crossing=False):
    def values(axis, nums):
        pts = ''.join(f'<c:pt idx="{i}"><c:v>{n}</c:v></c:pt>' for i, n in enumerate(nums) if n is not None)
        return (f'<c:{axis}Val><c:numLit><c:formatCode>General</c:formatCode>'
                f'<c:ptCount val="{len(nums)}"/>{pts}</c:numLit></c:{axis}Val>')

    def axis(index, pos, low, high, step, fmt):
        cross = f'<c:crossesAt val="{40 if index == 1 else 3}"/>' if crossing else '<c:crosses val="min"/>'
        minor = crossing and index == 1
        unit = '<c:minorUnit val="0.5"/>' if minor else ''
        return (f'<c:valAx><c:axId val="{index}"/><c:scaling><c:orientation val="minMax"/>'
                f'<c:max val="{high}"/><c:min val="{low}"/></c:scaling><c:delete val="0"/>'
                f'<c:axPos val="{pos}"/><c:majorGridlines/><c:numFmt formatCode="{fmt}" sourceLinked="0"/>'
                f'<c:majorTickMark val="out"/><c:minorTickMark val="{"in" if minor else "none"}"/><c:tickLblPos val="low"/>'
                f'<c:crossAx val="{3-index}"/>{cross}<c:majorUnit val="{step}"/>{unit}</c:valAx>')

    x = values('x', xs or [-2, 2, 4, 6, 8, 12])
    y = values('y', ys or [30, 50, 110, 10, 40, 80])
    axes = [axis(1, 'b', 0, 10, 2, '0.0'), axis(2, 'l', 20, 90, 10, '0')]
    if reverse:
        axes.reverse()
    extra = ''
    if multiple:
        extra = ('<c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Other</c:v></c:tx>'
                 '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
                 '<c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>'
                 + values('x', [9, 1, 5]) + values('y', [60, 70, 80]) + '</c:ser>')
    ink = '<a:noFill/>' if kind == 'marker' else '<a:solidFill><a:srgbClr val="18569D"/></a:solidFill>'
    plot = (f'<c:scatterChart><c:scatterStyle val="{kind}"/><c:varyColors val="0"/>'
            '<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Test</c:v></c:tx>'
            f'<c:spPr><a:ln w="25400">{ink}</a:ln></c:spPr>'
            f'<c:marker><c:symbol val="circle"/><c:size val="6"/></c:marker>{x}{y}'
            f'<c:smooth val="{int(smooth)}"/></c:ser>{extra}<c:axId val="1"/><c:axId val="2"/></c:scatterChart>'+''.join(axes))
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/presentation.xml':
                a, b = b'<p:sldId id="256" r:id="rId2"/>', b'<p:sldId id="257" r:id="rId3"/>'
                data = data.replace(a+b, b+a)
            if part.endswith('/charts/chart1.xml'):
                data = re.sub(r'<c:barChart>.*?</c:valAx>', plot, data.decode()).encode()
            dest.writestr(part, data)


def check_scatter(args):
    for kind, reverse, multiple in [('lineMarker', False, False), ('marker', True, False), ('marker', False, True)]:
        path = args.output / f'scatter-{kind}-{multiple}.pptx'
        scatter(path, kind, reverse, multiple)
        pdfs = [reports['export'](args.exe, path)]
        if args.office:
            pdfs.append(path.with_suffix('.office.pdf'))
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, pdfs[-1])
        samples = []
        for pdf in pdfs:
            with pymupdf.open(pdf) as doc:
                page = doc[0]
                words = [w for w in page.get_text('words') if 175 < w[1] < 450]
                labels = [f'{i}.0' for i in range(0, 11, 2)] + [str(i) for i in range(20, 91, 10)]
                assert sorted(w[4] for w in words) == sorted(labels), (pdf, words)
                boxes = {w[4]: pymupdf.Rect(w[:4]) for w in words}
                assert all(not boxes[a].intersects(boxes[b]) for i, a in enumerate(labels) for b in labels[:i])
                centers = [((boxes[t].x0+boxes[t].x1)/2, (boxes[t].y0+boxes[t].y1)/2) for t in labels]
                drawings = page.get_drawings()
                marks = sorted(((r.x0+r.x1)/2, (r.y0+r.y1)/2) for d in drawings
                               if d['fill'] and min(d['fill']) < .75 and 175 < (r := d['rect']).y0 < 425
                               and abs(r.width-6) < .1 and abs(r.height-6) < .1)
                expected = [(2, 50), (8, 40)] + ([(9, 60), (1, 70), (5, 80)] if multiple else [])
                assert len(marks) == len(expected), (pdf, marks)
                samples.append(centers+marks)
                if pdf != pdfs[0]:
                    continue
                left, right = centers[0][0], centers[5][0]
                bottom, top = centers[6][1], centers[-1][1]

                def project(x, y):
                    return left+(right-left)*x/10, bottom+(top-bottom)*(y-20)/70

                for mark, point in zip(marks, sorted(expected), strict=True):
                    assert math.dist(mark, project(*point)) < 2.2, (path, mark, point)
                lines = [d for d in drawings if d['color'] and d['color'][2]-d['color'][0] > .4
                         and 175 < d['rect'].y0 < 430]
                segments = [((0, 40), (2, 50)), ((2, 50), (10/3, 90)), ((4.4, 90), (5.8, 20)),
                            ((20/3, 20), (8, 40)), ((8, 40), (10, 60))] if kind == 'lineMarker' else []
                assert len(lines) == len(segments), (path, lines)
                for line, ends in zip(lines, segments, strict=True):
                    assert abs(line['width']-2) < .01
                    points = sorted(line['items'][0][1:3], key=lambda p: p.x)
                    for point, xy in zip(points, ends, strict=True):
                        assert math.dist(point, project(*xy)) < 2.2, (path, point, xy)
        if args.office:
            delta = max(abs(x-y) for a, b in zip(*samples, strict=True) for x, y in zip(a, b))
            assert delta < 3, (path, delta, samples)
            print(f'PASS {path.name} 14 ticks and {len(marks)} markers within {delta:.3f} pt of PowerPoint')
        print('PASS', path.name, 'axis order, independent scales and clipped series')


def scatter_path(pdf):
    with pymupdf.open(pdf) as doc:
        return [item for d in doc[0].get_drawings() if d['color'] and d['color'][2]-d['color'][0] > .4
                and d['rect'].y0 < 440 for item in d['items']]


def scatter_distance(lines, curves):
    # PowerPoint emits unclipped cubic control points inside a PDF clip. Sample the visible
    # path in both directions to catch extra straight chords as well as missing portions.
    def points(items):
        for kind, *p in items:
            n = max(1, math.ceil(4*sum(math.dist(a, b) for a, b in zip(p, p[1:]))))
            for i in range(n+1):
                t = i/n
                s = 1-t
                weights = (s, t) if kind == 'l' else (s**3, 3*t*s*s, 3*t*t*s, t**3)
                x, y = (sum(w*q[k] for w, q in zip(weights, p, strict=True)) for k in range(2))
                if kind == 'l' or (87.2 <= x <= 879.5 and 187.1 <= y <= 429.7):
                    yield complex(x, y)

    def distance(src, dest):
        # Index by x, using distance to the current nearest point as the search radius.
        import bisect
        dest.sort(key=lambda q: q.real)
        xs = [q.real for q in dest]
        worst = 0
        for p in src:
            nearest = abs(p-dest[min(len(dest)-1, bisect.bisect_left(xs, p.real))])
            if nearest <= worst:
                continue
            for i in range(bisect.bisect_left(xs, p.real-nearest), bisect.bisect_right(xs, p.real+nearest)):
                nearest = min(nearest, abs(p-dest[i]))
                if nearest <= worst:
                    break
            worst = max(worst, nearest)
        return worst

    actual, reference = list(points(lines)), list(points(curves))
    assert actual and reference
    return max(distance(actual, reference), distance(reference, actual))


def scatter_axes(pdf):
    with pymupdf.open(pdf) as doc:
        lines = [(min(a.x, b.x), min(a.y, b.y), max(a.x, b.x), max(a.y, b.y))
                 for d in doc[0].get_drawings() if d['color'] and max(d['color']) < .4
                 for kind, a, b, *rest in d['items'] if kind == 'l' and 180 < a.y < 435]
    vertical = [x for x, y, u, v in lines if x == u and v-y > 200 and abs(x-325) < 1]
    horizontal = [y for x, y, u, v in lines if y == v and u-x > 750 and abs(y-360) < 1]
    assert len(vertical) == len(horizontal) == 1, (pdf, lines)
    ticks = sorted(x for x, y, u, v in lines if x == u and abs(v-horizontal[0]) < .1 and 1.5 < v-y < 3)
    assert len(ticks) == 21 and all(abs(x-(87.36+39.6*i)) < 1 for i, x in enumerate(ticks)), (pdf, ticks)
    assert sum(1 for x, y, u, v in lines if y == v and abs(u-vertical[0]) < .1 and 2 < u-x < 4) == 8
    return vertical+horizontal+ticks


def check_scatter_editor(exe, path):
    # The two points with x=5 line up vertically. On the isolated desktop the
    # cubic bows about 31 pixels to their right at mid-height.
    image = capture(exe, path)
    ink = tuple(bytes.fromhex('18569D'))
    for y in range(283, 296):
        xs = [x for x in range(540, 615) if image.getpixel((x, y)) == ink]
        assert xs and min(xs) > 581 and max(xs) < 595, (path, y, xs)
    print('PASS', path.name, 'editor renders the return curve between equal X values')


def check_scatter_curves(args):
    for case, xs, ys in [
        ('clipped', None, None),
        ('smooth', None, [40, 60, 80, 30, 40, 60]),
        ('unequal', [0, 1, 2, 6, 7, 9], [60, 50, 40, 60, 40, 80]),
        ('turn', [0, 3, 5, 5, 2, 9], [30, 60, 80, 50, 45, 40]),
        ('flat', None, [60]*6),
        ('off', None, [40, 60, 80, 30, 40, 60]),
        ('two', [0, 10], [25, 80]),
        ('gap', [0, 2, 4, 6, 8], [30, 50, None, 30, 80]),
    ]:
        path = args.output / f'scatter-{case}.pptx'
        xs = xs or (None if case == 'clipped' else [0, 2, 4, 6, 8, 10])
        scatter(path, 'smoothMarker', False, False, xs=xs, ys=ys, smooth=case != 'off', crossing=case == 'turn')
        pdf = reports['export'](args.exe, path)
        lines = scatter_path(pdf)
        assert all(kind == 'l' and all(86.8 <= p.x <= 880 and 187 <= p.y <= 430 for p in (a, b))
                   for kind, a, b in lines), (case, lines)
        if case in ('flat', 'off', 'two', 'gap'):
            assert len(lines) == {'flat': 5, 'off': 5, 'two': 1, 'gap': 2}[case], (path, lines)
        else:
            assert 10 < len(lines) <= 320, (path, len(lines))
        if case == 'turn':
            axes = scatter_axes(pdf)
            check_scatter_editor(args.exe, path)
        if args.office and case not in ('off', 'two', 'gap'):
            ref = path.with_suffix('.office.pdf')
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, ref)
            if case == 'turn':
                assert max(abs(a-b) for a, b in zip(axes, scatter_axes(ref), strict=True)) < 1
            curves = scatter_path(ref)
            assert len(curves) == 5 and all(c[0] == 'c' for c in curves)
            delta = scatter_distance(lines, curves)
            assert delta < 1.6, (case, delta)
            print(f'PASS {case} visible curve within {delta:.3f} pt of PowerPoint')
        print('PASS', path.name, len(lines), 'visible segments')


def area_fixture(path, values, cross):
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/presentation.xml':
                a, b = b'<p:sldId id="256" r:id="rId2"/>', b'<p:sldId id="257" r:id="rId3"/>'
                data = data.replace(a+b, b+a)
            if part.endswith('/charts/chart1.xml'):
                nums = iter(values)
                xml = re.sub(r'<c:v>[0-9.]+</c:v>', lambda _: f'<c:v>{next(nums)}</c:v>', data.decode())
                xml = xml.replace('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>',
                                  '<c:areaChart><c:grouping val="standard"/>').replace('</c:barChart>', '</c:areaChart>')
                xml = xml.replace('<c:cat>', '<c:spPr><a:solidFill><a:srgbClr val="18569D"/></a:solidFill>'
                                  '<a:ln><a:noFill/></a:ln></c:spPr><c:cat>')
                xml = xml.replace('<c:crossAx val="2"/>', '<c:tickLblPos val="low"/><c:crossAx val="2"/>'
                                  '<c:crosses val="autoZero"/>')
                axis = '<c:valAx><c:axId val="2"/><c:scaling>'
                xml = xml.replace(axis, axis + '<c:max val="80"/><c:min val="-20"/>')
                data = xml.replace('</c:valAx>', f'<c:crossBetween val="{cross}"/><c:majorUnit val="20"/></c:valAx>').encode()
            dest.writestr(part, data)


def area_mask(path, case, native=False):
    with pymupdf.open(path) as doc:
        page = doc[0]
        words = {w[4] for w in page.get_text('words')}
        assert {'华东', '华北', '华南', '西南', '-20', '0', '20', '40', '60', '80'} <= words, words
        if not native:
            assert not page.get_images()
            fill, = [d for d in page.get_drawings() if d['fill'] and d['rect'].width > 500 and
                     all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex('18569D')))]
            edges = fill['items']
            assert edges[0][1] == edges[-1][2] and len(edges) == {'area': 9, 'band': 11, 'simple': 6}[case]
            assert 187 <= fill['rect'].y0 < fill['rect'].y1 <= 425
        # PowerPoint clips its path at paint time. Compare visible ink including the
        # two opposite axis crossings, not the unclipped control polygon.
        pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2), clip=pymupdf.Rect(60, 170, 900, 440))
        image = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
        diff = ImageChops.difference(image, Image.new('RGB', image.size, '#18569D'))
        mask = diff.convert('L').point(lambda p: 255 if p < 4 else 0)
        left, top, right, bottom = mask.getbbox()
        assert right-left > 1150 and bottom-top > 285, (case, mask.getbbox())
        return mask


def check_area(args):
    for case, values, cross in [('area', [130, 40, -60, 60], 'midCat'), ('band', [130, -70, 120, 30], 'between'),
                                ('simple', [45, 16, 62, 10], 'midCat')]:
        path = args.output / (case + '.pptx')
        area_fixture(path, values, cross)
        mask = area_mask(reports['export'](args.exe, path), case)
        if case != 'simple':
            image = capture(args.exe, path)
            for y, expected in [(184, (63, 249)), (475, (586, 833))] if case == 'area' else [
                    (184, (188, 252, 634, 802)), (475, (374, 505))]:
                row = bytes(int(image.getpixel((x, y)) == (24, 86, 157)) for x in range(image.width))
                ends = [v for m in re.finditer(b'\x01+', row) for v in (m.start(), m.end()-1)]
                assert max(abs(a-b) for a, b in zip(ends, expected, strict=True)) <= 4, (case, y, ends)
        if args.office:
            ref = path.with_suffix('.office.pdf')
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, ref)
            native = area_mask(ref, case, True)
            for first, second in ((mask, native), (native, mask)):
                excess = ImageChops.subtract(first, second.filter(ImageFilter.MaxFilter(7)))
                assert not excess.getbbox(), (case, excess.getbbox())
            print('PASS', path.name, 'visible fill within 1.5 pt per axis of PowerPoint at 2x')
        print('PASS', path.name, 'closed vector area, axis bounds and labels')


def radar_labels(path, style):
    names = ('华东', '华北', '华南', '西南')
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/presentation.xml':
                a, b = b'<p:sldId id="256" r:id="rId2"/>', b'<p:sldId id="257" r:id="rId3"/>'
                data = data.replace(a+b, b+a)
            if part.endswith('/charts/chart1.xml'):
                xml = data.decode().replace('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>',
                                            f'<c:radarChart><c:radarStyle val="{style}"/>')
                xml = xml.replace('</c:barChart>', '</c:radarChart>')
                for label in names:
                    xml = xml.replace(label, label+'销售中心')
                data = xml.encode()
            dest.writestr(part, data)
    return [name+'销售中心' for name in names]


def check_radar(args):
    for style in ('standard', 'marker', 'filled'):
        path = args.output / f'radar-{style}.pptx'
        names = radar_labels(path, style)
        expected = names + [str(x) for x in range(0, 45001, 5000)] + ['净销售额（按区域汇总）', '净销售额']
        pdfs = [reports['export'](args.exe, path)]
        if args.office:
            pdfs.append(path.with_suffix('.office.pdf'))
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, pdfs[-1])
        positions = []
        outlines = []
        for pdf in pdfs:
            with pymupdf.open(pdf) as doc:
                page = doc[0]
                words = [w for w in page.get_text('words') if 130 < w[1] < 480 and w[4] in expected]
                assert sorted(w[4] for w in words) == sorted(expected), (pdf, words)
                boxes = {w[4]: pymupdf.Rect(w[:4]) for w in words}
                for i, a in enumerate(expected):
                    for b in expected[:i]:
                        assert not boxes[a].intersects(boxes[b]), (pdf, a, b)
                assert all(boxes[str(y)].y0 < boxes[str(y-5000)].y0 for y in range(5000, 45001, 5000))
                if style == 'filled':
                    paths = [d for d in page.get_drawings() if d['fill'] and
                             all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex('0D766E')))]
                    polygon, = [d for d in paths if d['rect'].width > 80 and d['rect'].height > 150]
                    assert len(polygon['items']) == 4 and not page.get_images()
                    assert any(d['rect'].y0 > 450 and 3 <= d['rect'].height < 8 for d in paths)
                    outlines.append(polygon['rect'])
                if pdf == pdfs[0]:
                    ends = [boxes[str(y)].x1 for y in range(0, 45001, 5000)]
                    assert max(ends)-min(ends) < 2, (pdf, ends)
                    segments = [item[1:3] for d in page.get_drawings() if d['color'] and
                                d['color'][1] < .75 and 175 < d['rect'].y0 < 440
                                for item in d['items'] if item[0] == 'l']
                    assert len(segments) == 4, (pdf, segments)
                    for a, b in segments:
                        if a.x > b.x:
                            a, b = b, a
                        assert b.x > a.x
                        for label, box in boxes.items():
                            left, right = max(a.x, box.x0), min(b.x, box.x1)
                            if right < left:
                                continue
                            ys = [a.y+(b.y-a.y)*(x-a.x)/(b.x-a.x) for x in (left, right)]
                            assert max(ys) < box.y0 or min(ys) > box.y1, (pdf, label, box, a, b)
                centers = [((boxes[a].x0+boxes[a].x1)/2, (boxes[a].y0+boxes[a].y1)/2) for a in names]
                assert centers[3][0] < centers[0][0] < centers[1][0]
                assert centers[0][1] < centers[1][1] < centers[2][1]
                positions.append(centers)
        if args.office:
            if style == 'filled':
                assert max(abs(a-b) for a, b in zip(*outlines)) < 2, outlines
            delta = max(abs(a-b) for pair in zip(*positions, strict=True) for a, b in zip(*pair))
            assert delta < 6, (path, delta, positions)
            print(f'PASS {path.name} radar category centers within {delta:.3f} pt of PowerPoint')
        print('PASS', path.name, 'four categories, ten ticks, title and legend without text overlap')


def line_fixture(path, combo=False, shaped=False, position='b', clipped=False):
    with ZipFile(ROOT / 'examples' / ('Office-sales' + path.suffix)) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/presentation.xml':
                one, two = b'<p:sldId id="256" r:id="rId2"/>', b'<p:sldId id="257" r:id="rId3"/>'
                data = data.replace(one + two, two + one)
            if part.endswith('/charts/chart1.xml'):
                xml = data.decode()
                bars = re.search(r'<c:barChart>.*?</c:barChart>', xml).group()
                series = re.search(r'<c:ser>.*?</c:ser>', bars).group()

                def marker(color):
                    symbol = '<c:symbol val="circle"/>'
                    if shaped:
                        shape, size = [('square', 12), ('diamond', 16), ('triangle', 10)][MARKERS.index(color)]
                        symbol = f'<c:symbol val="{shape}"/><c:size val="{size}"/>'
                    return (f'<c:marker>{symbol}<c:spPr><a:solidFill>'
                            f'<a:srgbClr val="{color}"/></a:solidFill></c:spPr></c:marker>')

                def line(index):
                    values = series.replace('<c:idx val="0"/><c:order val="0"/>',
                                            f'<c:idx val="{index}"/><c:order val="{index}"/>')
                    # Missing category 1 must not shift the color of category 2.
                    values = re.sub(r'<c:pt idx="1"><c:v>18620[^<]*</c:v></c:pt>', '', values)
                    if index == 2:
                        values = re.sub(r'<c:v>42250[^<]*</c:v>', '<c:v>10800</c:v>', values)
                        values = re.sub(r'<c:pt idx="[23]"><c:v>(26999|20580)[^<]*</c:v></c:pt>', '', values)
                        style = marker(MARKERS[2])
                    else:
                        style = (marker(MARKERS[0]) + '<c:dPt><c:idx val="2"/>' + marker(MARKERS[1]) +
                                 '</c:dPt><c:dPt><c:idx val="3"/><c:marker><c:symbol val="none"/></c:marker></c:dPt>')
                    return values.replace('<c:cat>', style + '<c:cat>')

                lines = ('<c:lineChart><c:grouping val="standard"/>' + (line(1) + line(2) if combo else line(0)) +
                         '<c:axId val="1"/><c:axId val="2"/></c:lineChart>')
                xml = xml.replace(bars, (bars if combo else '') + lines)
                xml = xml.replace('<c:legendPos val="b"/>', f'<c:legendPos val="{position}"/>')
                if shaped:
                    xml = xml.replace('<c:chart>', '<c:roundedCorners val="0"/><c:chart>')
                if clipped:
                    left, sep, right = xml.partition('<c:valAx>')
                    right = right.replace('</c:scaling>', '<c:max val="25000"/><c:min val="15000"/></c:scaling>', 1)
                    xml = left + sep + right.replace('</c:valAx>', '<c:majorUnit val="2500"/></c:valAx>')
                else:
                    xml = re.sub(r'(<c:legend><c:legendPos [^>]*/>)',
                                 r'\1<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>', xml)
                data = xml.encode()
            dest.writestr(part, data)


PIE = ('AC2362', '126ABC', '009976', 'D66B21')


def pie_fixture(path, position, *, tiny=False):
    with ZipFile(ROOT / 'examples' / ('Office-sales' + path.suffix)) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/presentation.xml':
                one, two = b'<p:sldId id="256" r:id="rId2"/>', b'<p:sldId id="257" r:id="rId3"/>'
                data = data.replace(one + two, two + one)
            if part.endswith('/charts/chart1.xml'):
                xml = data.decode()
                series = re.search(r'<c:ser>.*?</c:ser>', xml).group()
                points = ''.join(f'<c:dPt><c:idx val="{i}"/><c:spPr><a:solidFill><a:srgbClr val="{code}"/>'
                                 '</a:solidFill></c:spPr></c:dPt>' for i, code in enumerate(PIE))
                series = series.replace('<c:cat>', points + '<c:cat>')
                if tiny:
                    values = iter(('1', '199', '200', '400'))
                    series, count = re.subn(r'<c:v>[0-9.]+</c:v>', lambda _: f'<c:v>{next(values)}</c:v>', series)
                    assert count == 4
                if position == 'b':
                    for label in ('华东', '华北', '华南', '西南'):
                        series = series.replace(label, label + '区域销售与渠道年度回款分析及经销商业务数据汇总')
                angle = '<c:firstSliceAng val="315"/>' if position == 'r' else ''
                pie = f'<c:pieChart><c:varyColors val="1"/>{series}{angle}</c:pieChart>'
                xml = re.sub(r'<c:barChart>.*?</c:valAx>', pie, xml)
                hidden = '<c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>' if position == 'l' else ''
                xml = xml.replace('<c:legendPos val="b"/>', f'<c:legendPos val="{position}"/>' + hidden)
                data = xml.encode()
            dest.writestr(part, data)


def check_circle(image, sectors, degrees):
    # Verify all four quadrants. A negative start angle used to drop the upper left quadrant
    # on GPU desktops, even though the four colors appeared in both plot and legend.
    xs, ys = zip(*(pt for sector in sectors for pt in sector))
    cx, cy = (min(xs)+max(xs))/2, (min(ys)+max(ys))/2
    radius = (max(xs)-min(xs)+1)/2
    assert abs(max(ys)-min(ys)+1-2*radius) <= 2
    occupied = sum(map(len, sectors)) / (math.pi * radius**2)
    assert .97 < occupied < 1.02, occupied
    values = [42250.7, 18620.15, 26999.75, 20580]
    for code, sector, value in zip(PIE, sectors, values, strict=True):
        fraction = value / sum(values)
        assert abs(len(sector) / len(xs) - fraction) < .01, (code, len(sector), len(xs), fraction)
        mid = math.radians(degrees + fraction * 180)
        x, y = round(cx + radius*.7*math.sin(mid)), round(cy - radius*.7*math.cos(mid))
        assert image.getpixel((x, y)) == tuple(bytes.fromhex(code)), (code, x, y, degrees)
        degrees += fraction * 360


def check_small_slice(args, ext):
    # 1 / 800 of the disk is 0.45 degrees. The first key is hidden, so its ink can only
    # come from the arc. Look for partial coverage as well as opaque pixels along the ray.
    path = args.output / f'fraction-{ext}.{ext}'
    pie_fixture(path, 'l', tiny=True)
    image = capture(args.exe, path).convert('RGB')
    points = [pt for color in PIE[1:] for pt in marker_parts(image, color, True, 'l', min_gap=5)[0]]
    xs, ys = zip(*points)
    cx = (min(xs) + max(xs)) / 2
    cy = (min(ys) + max(ys)) / 2
    radius = (max(ys) - min(ys) + 1) / 2
    rows = 0
    for y in range(round(cy - radius*.95), round(cy - radius*.6)):
        band = [image.getpixel((x, y)) for x in range(round(cx)-2, round(cx)+4)]
        if any(r > g + 45 and b > g + 15 for r, g, b in band):
            rows += 1
    assert rows > radius*.22, (path, rows, radius)
    print('PASS', path.name, 'visible 0.45 degree sector without a legend key, colored rows', rows)


def check_pie(args, ext):
    for pos in ('l', 'r', 'tr', 't', 'b'):
        path = args.output / f'pie-{pos}-{ext}.{ext}'
        pie_fixture(path, pos)
        image = capture(args.exe, path).convert('RGB')
        keys = []
        sectors = []
        for idx, color in enumerate(PIE):
            if idx == 0 and pos == 'l':
                pixels, _ = marker_parts(image, color, False)
                sectors.append(pixels)
                assert len(pixels) > 1000 and min(x for x, _ in pixels) > image.width * .25
                continue
            plot, key = marker_parts(image, color, True, pos, min_gap=5)
            sectors.append(plot)
            assert len(plot) > 1000 and 40 <= len(key) <= 90, (path, color, len(plot), len(key))
            keys.append(tuple(round(sum(v)/len(v)) for v in zip(*key)))
        check_circle(image, sectors, 315 if pos == 'r' else 0)
        if pos == 'b':
            assert len({y for x, y in keys}) > 1, (path, keys)
            assert all(y > image.height*.55 for x, y in keys), keys
        elif pos == 't':
            assert len({y for x, y in keys}) == 1 and keys[0][1] < image.height*.4, keys
        else:
            assert len({x for x, y in keys}) == 1 and keys[0][1] + 20 < keys[-1][1], keys
            assert keys[0][0] < image.width*.25 if pos == 'l' else keys[0][0] > image.width*.7, keys
            if pos == 'tr':
                assert keys[0][1] < image.height*.4, keys
        print('PASS', path.name, 'point colors, legend layout and plot separation', keys)
        if args.office and pos == 'l':
            reference = path.with_name('office-' + path.stem + '.pdf')
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, reference)
            with pymupdf.open(reference) as doc:
                drawings = doc[0].get_drawings()
                for idx, color in enumerate(PIE):
                    matches = [d['rect'] for d in drawings if d['fill'] and
                               all(abs(c*255-n) < 2 for c, n in zip(d['fill'], bytes.fromhex(color)))]
                    assert matches and any(b.height > 20 for b in matches), (path, color, matches)
                    assert any(b.height < 15 for b in matches) == (idx != 0), (path, color, matches)
            print('PASS', reference.name, 'native pie colors and hidden category')


def marker_parts(image, code, combo, position='b', min_gap=15):
    # In this fixture every data color appears at a single point. Partition all exact pixels
    # at the empty band separating the legend from the plot, then validate both components.
    rgb = tuple(bytes.fromhex(code))
    pixels = image.load()
    points = [(x, y) for y in range(image.height) for x in range(image.width) if pixels[x, y] == rgb]
    if not combo or code == MARKERS[1]:
        return points, []
    axis = 0 if position in ('l', 'r', 'tr') else 1
    coords = sorted({pt[axis] for pt in points})
    gap, split = max((b-a, b) for a, b in zip(coords, coords[1:]))
    assert gap > min_gap, (code, position, gap)
    lo = [pt for pt in points if pt[axis] < split]
    hi = [pt for pt in points if pt[axis] >= split]
    plot, key = (hi, lo) if position in ('t', 'l') else (lo, hi)
    xs, ys = zip(*key)
    assert max(xs)-min(xs) < 15 and max(ys)-min(ys) < 15, (code, position, key)
    return plot, key


def side_fixture(path, position):
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/presentation.xml':
                one, two = b'<p:sldId id="256" r:id="rId2"/>', b'<p:sldId id="257" r:id="rId3"/>'
                data = data.replace(one + two, two + one)
            if part == 'ppt/slides/slide2.xml':
                data = data.replace(b'cx="10640000" cy="4350000"', b'cx="10640000" cy="2286000"')
            if part.endswith('/charts/chart1.xml'):
                xml = data.decode()
                series = re.search(r'<c:ser>.*?</c:ser>', xml).group()
                items = []
                for i in range(11):
                    item = series.replace('<c:idx val="0"/><c:order val="0"/>', f'<c:idx val="{i}"/><c:order val="{i}"/>')
                    item = re.sub(r'<c:tx>.*?</c:tx>', f'<c:tx><c:v>Q{i:02}</c:v></c:tx>', item)
                    item = re.sub(r'<c:v>([0-9.]+)</c:v>', lambda m: f'<c:v>{int(float(m[1])*(.5+i*.05))}</c:v>', item)
                    items.append(item)
                xml = xml.replace(series, ''.join(items))
                hide = '<c:legendEntry><c:idx val="4"/><c:delete val="1"/></c:legendEntry>'
                xml = xml.replace('<c:legendPos val="b"/>', f'<c:legendPos val="{position}"/>' + hide)
                data = xml.encode()
            dest.writestr(part, data)


def side_keys(pdf, position):
    with pymupdf.open(pdf) as doc:
        words = doc[0].get_text('words')
        keys = [w for w in words if w[4].startswith('Q')]
        assert [w[4] for w in keys] == [f'Q{i:02}' for i in range(11) if i != 4], (pdf, keys)
        # Ten visible keys must fit in two vertical columns without intersecting ticks or bars.
        for column in (keys[:5], keys[5:]):
            assert max(w[0] for w in column) - min(w[0] for w in column) < 1, column
            assert all(a[3] < b[1] for a, b in zip(column, column[1:]))
        assert max(w[2] for w in keys[:5]) + 8 < min(w[0] for w in keys[5:])
        assert abs(keys[0][1] - keys[5][1]) < .5
        frame = pymupdf.Rect(780000/12700, 1730000/12700, 11420000/12700, 1730000/12700+180)
        bars = [item['rect'] for item in doc[0].get_drawings() if item['fill'] and frame.contains(item['rect']) and
                8 < item['rect'].width < 24 and item['rect'].height > 8]
        assert len(bars) == 44, (pdf, bars)
        if position == 'l':
            assert max(w[2] for w in keys) < min(r.x0 for r in bars)
        else:
            assert max(r.x1 for r in bars) < min(w[0] for w in keys) - 8
        return keys[0][1]


def multi_column_legends(exe, output):
    tops = {}
    for position in ('l', 'r', 'tr'):
        path = output / f'side-{position}.pptx'
        side_fixture(path, position)
        tops[position] = side_keys(reports['export'](exe, path), position)
        print('PASS', path.name, 'two side columns, 10 visible keys, 44 bars, no legend overlap')
    assert abs(tops['l'] - tops['r']) < 1 and tops['tr'] < tops['r'] - 2, tops


def check_positions(exe, output, ext):
    for pos in ('t', 'l', 'r', 'tr'):
        path = output / f'legend-{pos}-{ext}.{ext}'
        line_fixture(path, combo=True, shaped=True, position=pos)
        image = capture(exe, path).convert('RGB')
        keys = []
        for code in (MARKERS[0], MARKERS[2]):
            plot, key = marker_parts(image, code, True, pos)
            assert len(plot) > len(key) > 5, (path, len(plot), len(key))
            keys.append(tuple(sum(v)/len(v) for v in zip(*key)))
        (x, y), (u, v) = keys
        if pos == 't':
            assert abs(y-v) < 4 and u > x+30 and y < image.height * .4, keys
        else:
            assert abs(x-u) < 3 and v > y + 10, keys
            assert x < image.width * .2 if pos == 'l' else x > image.width * .7, keys
            if pos == 'tr':
                assert y < image.height * .4, keys
        print('PASS', path.name, 'legend keys separated from plotted data', keys)


def check_markers(exe, path, combo):
    line_fixture(path, combo)
    image = capture(exe, path).convert('RGB')
    points = []
    for marker in MARKERS[:3 if combo else 2]:
        pixels, legend = marker_parts(image, marker, combo)
        if legend:
            assert 5 <= len(legend) <= 120, (marker, legend)
        assert 5 <= len(pixels) <= 40, (path, marker, len(pixels))
        xs, ys = zip(*pixels)
        assert max(xs)-min(xs) <= 6 and max(ys)-min(ys) <= 6, (path, marker, pixels)
        points.append((sum(xs)/len(xs), sum(ys)/len(ys)))
    assert points[1][0] - points[0][0] > image.width * .25, (path, points)
    if combo:
        assert abs(points[0][0] - points[2][0]) < 2 and points[2][1] > points[0][1] + 15, points
    print('PASS', path.name, 'sparse series marker positions and colors', points)


def check_shapes(exe, path, office):
    line_fixture(path, combo=True, shaped=True)
    image = capture(exe, path).convert('RGB')
    scale = 1204 / 960 if path.suffix == '.pptx' else 2
    found = {}
    for code, shape, size in zip(MARKERS, ('square', 'diamond', 'triangle'), (12, 16, 10)):
        pixels, key = marker_parts(image, code, True)
        if key:
            kx, ky = zip(*key)
            key_size = max(kx)-min(kx)+1, max(ky)-min(ky)+1
            assert all(abs(n-6*scale) <= 3 for n in key_size), (shape, key_size)
            if shape == 'square':
                assert len(key) == key_size[0] * key_size[1], key_size
            else:
                assert ky.count(min(ky)) < ky.count(max(ky)), key_size
        assert pixels, (path, shape)
        xs, ys = zip(*pixels)
        w, h = max(xs)-min(xs)+1, max(ys)-min(ys)+1
        assert max(abs(w-size*scale), abs(h-size*scale)) <= 3, (path, shape, w, h)
        widths = [ys.count(y) for y in range(min(ys), max(ys)+1)]
        top, mid, bottom = widths[h//5], widths[h//2], widths[-1-h//5]
        if shape == 'square':
            assert min(widths) == w, (path, widths)
        elif shape == 'diamond':
            assert mid > max(top, bottom) * 1.5, (path, widths)
        else:
            assert bottom > mid > top, (path, widths)
        found[shape] = w, h
    print('PASS', path.name, 'marker shapes and dimensions in pixels', found)
    if office:
        reference = path.with_name('office-' + path.stem + '.pdf')
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, reference)
        with pymupdf.open(reference) as doc:
            drawings = doc[0].get_drawings()
            for code, shape in zip(MARKERS, found):
                # The 6 pt legend keys use the same fills. Only compare the plotted data.
                match, = [d for d in drawings if d['fill'] and d['rect'].width > 8 and
                          all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex(code)))]
                if shape != 'diamond':
                    small, = [d['rect'] for d in drawings if d['fill'] and d['rect'].width <= 8 and
                              all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex(code)))]
                    assert abs(small.width - 6) < .1 and abs(small.height - 6) < .1, small
                rect = match['rect']
                w, h = found[shape]
                assert max(abs(w-rect.width*scale), abs(h-rect.height*scale)) <= 3, (path, shape, rect, w, h)
                assert match['items'][0][0] == ('re' if shape == 'square' else 'l'), match
        print('PASS', path.name, 'three plotted marker sizes match native Office within 3 px')


def fixture(path, gap, axis=None, category_labels=False, amounts=None, invert_negative=False,
            position=None, crossing=None, point_invert=None, outlines=False, label_flags=None):
    ppt = path.suffix == '.pptx'
    with ZipFile(ROOT / 'examples' / ('Office-sales' + path.suffix)) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/presentation.xml':
                # Change presentation order without breaking bidirectional notes relationships.
                first = b'<p:sldId id="256" r:id="rId2"/>'
                second = b'<p:sldId id="257" r:id="rId3"/>'
                assert first + second in data
                data = data.replace(first + second, second + first)
            if part.endswith('/charts/chart1.xml'):
                xml = data.decode()
                def fill(value, index=0):
                    line = ''
                    if outlines and index < 2:
                        width, color = [(38100, '3B107A'), (63500, 'B83426')][index]
                        line = f'<a:ln w="{width}"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln>'
                    return f'<c:spPr><a:solidFill>{value}</a:solidFill>{line}</c:spPr>'
                style = fill('<a:srgbClr val="18569D"/>')
                if amounts is not None:
                    values = iter(amounts)
                    xml, count = re.subn(r'<c:v>[0-9.]+</c:v>', lambda _: f'<c:v>{next(values)}</c:v>', xml)
                    assert count == len(amounts)
                    if invert_negative is not None:
                        style += f'<c:invertIfNegative val="{"1" if invert_negative else "0"}"/>'
                for i in (1, 2):
                    color = '<a:schemeClr val="accent2"/>' if ppt and i == 1 else f'<a:srgbClr val="{COLORS[i]}"/>'
                    override = '' if point_invert is None else f'<c:invertIfNegative val="{int(point_invert)}"/>'
                    style += f'<c:dPt><c:idx val="{i}"/>{override}{fill(color, i)}</c:dPt>'
                if position:
                    xml = xml.replace('<c:crossAx val="2"/>', f'<c:tickLblPos val="{position}"/><c:crossAx val="2"/>')
                if crossing is not None:
                    tag = 'crosses' if isinstance(crossing, str) else 'crossesAt'
                    xml = xml.replace('</c:catAx>', f'<c:{tag} val="{crossing}"/></c:catAx>')
                if category_labels:
                    xml = xml.replace('<c:varyColors val="0"/>', '<c:varyColors val="1"/>')
                    xml = xml.replace('<c:legendPos val="b"/>', '<c:legendPos val="b"/>'
                                      '<c:legendEntry><c:idx val="1"/><c:delete val="1"/></c:legendEntry>')
                    style += ('<c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="0"/>'
                              '<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="1"/>'
                              '<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>'
                              '<c:separator> / </c:separator></c:dLbls>')
                elif label_flags is not None:
                    style += f'<c:dLbls>{label_flags}</c:dLbls>'
                else:
                    style += '<c:dLbls><c:showVal val="0"/></c:dLbls>'
                xml = xml.replace('<c:cat>', style + '<c:cat>')
                xml = xml.replace('</c:ser>', f'</c:ser><c:gapWidth val="{gap}"/>')
                xml = xml.replace('<c:axPos val="l"/>', '<c:axPos val="l"/><c:numFmt formatCode="#,##0.00" sourceLinked="0"/>')
                if axis:
                    low, high, step = axis
                    left, separator, right = xml.partition('<c:valAx>')
                    assert separator
                    right = right.replace('</c:scaling>', f'<c:max val="{high}"/><c:min val="{low}"/></c:scaling>', 1)
                    xml = left + separator + right.replace('</c:valAx>', f'<c:majorUnit val="{step}"/></c:valAx>')
                data = xml.encode()
            dest.writestr(part, data)


def bars(image):
    # Take the row with the most solid fill. All four values in this fixture are positive.
    palette = {tuple(bytes.fromhex(h)): h for h in COLORS}
    pixels = image.convert('RGB').load()
    best = []
    for y in range(image.height):
        runs = []
        start = 0
        previous = None
        for x in range(image.width):
            color = palette.get(pixels[x, y])
            if color != previous:
                if previous and x - start > 5:
                    runs.append((previous, start, x - start))
                previous, start = color, x
        if sum(r[2] for r in runs) > sum(r[2] for r in best):
            best = runs
    return best


def capture(exe, source):
    if source.suffix == '.pptx':
        raw = source.with_suffix('.raw')
        reports['ui'](exe, source, source.stem, f'wait 700\nredraw full\ndump pixels {raw.name} 0 0 1920 1182\n')
        image = Image.frombytes('RGB', (1920, 1182), raw.read_bytes()[24:], 'raw', 'BGRX')
        image = image.crop((380, 405, 1508, 1000))
    else:
        with pymupdf.open(reports['export'](exe, source)) as doc:
            meta, = doc[0].get_image_info(xrefs=True)
            image = Image.open(BytesIO(doc.extract_image(meta['xref'])['image'])).convert('RGB')
            rect = pymupdf.Rect(meta['bbox'])
            assert abs(image.width * rect.height / (image.height * rect.width) - 1) < .005
    image.save(source.with_suffix('.png'))
    return image


def relative_heights(image):
    runs = bars(image)
    assert tuple(code for code, x, width in runs) == COLORS, runs
    heights = []
    for code, x, width in runs:
        rgb = tuple(bytes.fromhex(code))
        heights.append(sum(image.getpixel((x + width//2, y)) == rgb for y in range(image.height)))
    return [height / heights[0] for height in heights]


def native_heights(page):
    boxes = []
    for drawing in page.get_drawings():
        if not drawing['fill']:
            continue
        for code in set(COLORS):
            if all(abs(c*255-v) < 2 for c, v in zip(drawing['fill'], bytes.fromhex(code))):
                boxes.extend((item[1].x0, item[1].height) for item in drawing['items']
                             if item[0] == 're' and item[1].height > 10)
    boxes.sort()
    assert len(boxes) == 4, boxes
    return [height / boxes[0][1] for x, height in boxes]


def axis_ticks(page):
    ticks = [f'{n:,}.00' for n in range(10000, 60001, 6250)]
    words = [w for w in page.get_text('words') if w[4] in ticks]
    assert [w[4] for w in words] == ticks, words
    assert all(a[1] > b[3] for a, b in zip(words, words[1:])), words
    return ticks


def category_pixels(image, *, slide):
    runs = bars(image)
    assert tuple(r[0] for r in runs) == COLORS, runs
    rgb = {tuple(bytes.fromhex(code)): code for code in COLORS}
    pixels = image.load()
    keys = []
    for y in range(round(image.height*.84), image.height):
        row = [rgb.get(pixels[x, y]) for x in range(image.width)]
        found = [code for i, code in enumerate(row) if code and (not i or code != row[i-1])]
        if found:
            assert found == ['18569D', '007E64', '18569D'], found
            keys.append(y)
    assert 5 <= len(keys) <= 9, keys
    for code, x, width in runs:
        center = x + width//2
        top = next(y for y in range(image.height) if rgb.get(pixels[center, y]) == code)
        # Label ink spans both category and value. Grid lines may continue on
        # either side, but cannot run through the center of this text.
        ink = [(a, b) for a in range(center-75, center+75) for b in range(top-34, top-3)
               if max(pixels[a, b]) < 160]
        # 10 pt PowerPoint text at slide zoom and a higher resolution Word chart bitmap.
        low, high = (72, 86) if slide else (115, 140)
        assert len(ink) > 110 and low <= max(a for a, b in ink)-min(a for a, b in ink) <= high, (code, len(ink))
        assert not any(pixels[a, b] == (223, 229, 236) for a in range(center-48, center+48)
                       for b in range(min(y for x, y in ink), max(y for x, y in ink)+1))
    return len(keys)


def category_pdf(page, *, word=False):
    axis_ticks(page)
    # Word repeats all four category names in the summary table below the chart.
    clip = page.rect
    if word:
        clip.y1 = max(box.y0 for box in page.search_for('区域汇总'))
    lines = [''.join(line.split()) for line in page.get_text(clip=clip).splitlines()]
    labels = ['华东/42,251', '华北/18,620', '华南/27,000', '西南/20,580']
    assert [line for line in lines if line in labels] == labels, lines
    names = ['华东', '华北', '华南', '西南']
    assert [lines.count(name) for name in names] == [2, 1, 2, 2], lines
    keys = []
    for d in page.get_drawings():
        box = d['rect']
        if d['fill'] and 3 <= box.width < 8 and 3 <= box.height < 8:
            for code in set(COLORS):
                if all(abs(c*255-n) < 2 for c, n in zip(d['fill'], bytes.fromhex(code))):
                    keys.append((box.x0, code))
    assert [code for x, code in sorted(keys)] == [COLORS[0], COLORS[2], COLORS[3]], keys
    return labels


def slide_geometry(page):
    ticks = [span for b in page.get_text('dict')['blocks'] for line in b.get('lines', [])
             for span in line['spans'] if span['text'].endswith('.00')]
    assert len(ticks) == 9 and all(abs(s['size']-10) < .1 for s in ticks), ticks
    boxes = [d['rect'] for d in page.get_drawings() if d['fill'] and 100 < d['rect'].width < 115]
    assert len(boxes) == 4
    return sorted(tuple(box) for box in boxes)


def explicit_axes(args, source):
    path = args.output / 'explicit-axes.pptx'
    def stroke(color):
        return f'<a:ln><a:solidFill><a:srgbClr val="{color}"/></a:solidFill></a:ln>'

    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part.endswith('/charts/chart1.xml'):
                xml = data.decode()
                for pos, code in [('l', '7C398A'), ('b', '176F87')]:
                    token = f'<c:axPos val="{pos}"/>'
                    xml = xml.replace(token, token + f'<c:majorGridlines><c:spPr>{stroke(code)}</c:spPr></c:majorGridlines>')
                xml = xml.replace('<c:crossAx', '<c:majorTickMark val="none"/><c:crossAx')
                xml = xml.replace('</c:plotArea>', '<c:spPr><a:solidFill><a:srgbClr val="FBF3D0"/>'
                                  '</a:solidFill></c:spPr></c:plotArea>')
                xml = xml.replace('</c:chart>', f'</c:chart><c:spPr><a:noFill/>{stroke("35662A")}</c:spPr>')
                data = xml.encode()
            dest.writestr(part, data)
    with pymupdf.open(reports['export'](args.exe, path)) as doc:
        page = doc[0]
        category_pdf(page)
        paths = page.get_drawings()

        def color_boxes(key, code):
            return [d['rect'] for d in paths if d[key] and
                    all(abs(c*255-n) < 2 for c, n in zip(d[key], bytes.fromhex(code)))]

        assert len([b for b in color_boxes('color', '7C398A') if b.width > 700]) == 9
        assert len([b for b in color_boxes('color', '176F87') if b.height > 200]) == 5
        assert len([b for b in color_boxes('fill', 'FBF3D0') if b.width > 700]) == 1
        outline, = color_boxes('color', '35662A')
        assert outline.width > 830 and outline.height > 340
        minor_positions(page, 'cross', 40)
        print('PASS explicit plot fill, transparent frame, outline, two grid colors and minor ticks only')


def minor_positions(page, kind, intervals):
    # PowerPoint groups its line segments into paths. Compare individual endpoints.
    lines = [item[1:3] for d in page.get_drawings() if d['color'] for item in d['items'] if item[0] == 'l']
    short = [(a, b) for a, b in lines if 0 < abs(a.x-b.x) + abs(a.y-b.y) < 8]
    if kind == 'none':
        assert not short, short
        return []
    horizontal = sorted([(a.y, min(a.x, b.x), max(a.x, b.x)) for a, b in short if a.y == b.y], reverse=True)
    vertical = sorted((a.x, min(a.y, b.y), max(a.y, b.y)) for a, b in short if a.x == b.x)
    assert len(horizontal) == int(intervals)+1 and len(vertical) == 5, (horizontal, vertical)
    left, right = next((min(a.x, b.x), max(a.x, b.x)) for a, b in lines if abs(a.x-b.x) > 700 and a.y == b.y)
    top, bottom = next((min(a.y, b.y), max(a.y, b.y)) for a, b in lines if abs(a.y-b.y) > 200 and a.x == b.x)
    for i, (y, x0, x1) in enumerate(horizontal):
        assert abs(y - (bottom - i*(bottom-top)/intervals)) < .4
        assert abs((x1 if kind == 'out' else x0 if kind == 'in' else (x0+x1)/2) - left) < .2
    for (x, y0, y1), ratio in zip(vertical, (.125, .375, .625, .875, 1), strict=True):
        assert abs(x - left - (right-left)*ratio) < .4
        assert abs((y0 if kind == 'out' else y1 if kind == 'in' else (y0+y1)/2) - bottom) < .2
    return [n for line in horizontal+vertical for n in line]


def axis_type(page):
    spans = [s for block in page.get_text('dict')['blocks'] for line in block.get('lines', []) for s in line['spans']]
    title, = [s for s in spans if s['text'] == '净销售额（按区域汇总）']
    assert title['flags'] & pymupdf.TEXT_FONT_BOLD and abs(title['size']-16) < .1 and title['color'] == 0x5E3053
    values = [s for s in spans if s['text'].endswith('.00')]
    assert len(values) == 9 and all(abs(s['size']-12) < .1 and s['color'] == 0x3462A4 for s in values)
    cats = [s for s in spans if s['color'] == 0x0D766E]
    assert [s['text'] for s in cats] == ['华东', '华北', '华南', '西南'] and all(abs(s['size']-11) < .1 for s in cats)
    return sorted(s['origin'][1] for s in values+cats+[title])


def axis_variants(args, source):
    for kind in ('out', 'in', 'none', 'partial', 'type'):
        path = args.output / f'axis-{kind}.pptx'
        tick = 'out' if kind == 'partial' else kind
        high = 63750 if kind == 'partial' else 60000
        with ZipFile(source) as src, ZipFile(path, 'w') as dest:
            for part in src.namelist():
                data = src.read(part)
                if part.endswith('/charts/chart1.xml'):
                    xml = data.decode()
                    if kind == 'type':
                        xml = xml.replace('<a:r><a:t>', '<a:r><a:rPr sz="1600" b="1"><a:solidFill>'
                                          '<a:srgbClr val="5E3053"/></a:solidFill></a:rPr><a:t>', 1)
                        for axis, size, color in [(1, 1200, '<a:srgbClr val="3462A4"/>'),
                                                  (2, 1100, '<a:schemeClr val="accent1"/>')]:
                            token = f'<c:crossAx val="{axis}"/>'
                            xml = xml.replace(token, '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr>'
                                              f'<a:defRPr sz="{size}"><a:solidFill>{color}</a:solidFill></a:defRPr>'
                                              '</a:pPr></a:p></c:txPr>' + token)
                    else:
                        xml = xml.replace('<c:max val="60000"/>', f'<c:max val="{high}"/>')
                        xml = xml.replace('<c:crossAx', '<c:majorTickMark val="none"/>'
                                          f'<c:minorTickMark val="{tick}"/><c:crossAx')
                        xml = xml.replace('</c:valAx>', '<c:minorUnit val="2500"/></c:valAx>')
                    data = xml.encode()
                dest.writestr(part, data)
        outputs = [reports['export'](args.exe, path)]
        if args.office:
            reference = path.with_name(path.stem + '-office.pdf')
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, reference)
            outputs.append(reference)
        positions = []
        for pdf in outputs:
            with pymupdf.open(pdf) as doc:
                category_pdf(doc[0])
                positions.append(axis_type(doc[0]) if kind == 'type' else
                                 minor_positions(doc[0], tick, (high-10000)/2500))
        if args.office and positions[0]:
            delta = max(abs(x-y) for x, y in zip(*positions, strict=True))
            assert delta < 2.5, (kind, delta)
            print(f'PASS {kind} maximum displacement from PowerPoint {delta:.3f} pt')
        print('PASS', path.name, 'title and independent axis styles' if kind == 'type' else 'minor tick placement')


def check_category_labels(args, ext):
    source = args.output / f'category-{ext}.{ext}'
    fixture(source, 75, axis=(10000, 60000, 6250), category_labels=True)
    category_pixels(capture(args.exe, source), slide=ext == 'pptx')
    if ext == 'pptx':
        with pymupdf.open(reports['export'](args.exe, source)) as doc:
            category_pdf(doc[0])
            boxes = slide_geometry(doc[0])
            paths = doc[0].get_drawings()
            assert not any(800 < d['rect'].width < 850 and d['rect'].height > 300 for d in paths)
            assert len([d for d in paths if d['color'] and d['rect'].width > 700]) == 1
            assert len([d for d in paths if d['color'] and abs(d['rect'].width-6) < .1]) == 9
            assert len([d for d in paths if d['color'] and abs(d['rect'].height-6) < .1]) == 5
        explicit_axes(args, source)
        axis_variants(args, source)
    if args.office:
        reference = source.with_name(source.stem + '-office.pdf')
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](source, reference)
        with pymupdf.open(reference) as doc:
            category_pdf(doc[0], word=ext == 'docx')
            if ext == 'pptx':
                expected = slide_geometry(doc[0])
                delta = max(abs(a-b) for x, y in zip(boxes, expected, strict=True) for a, b in zip(x, y))
                assert delta < 2.5, (boxes, expected)
                print(f'PASS PowerPoint automatic axes, 10 pt labels, maximum bar edge displacement {delta:.3f} pt')
    print('PASS', source.name, 'four composite labels clear of grid lines and three matching category keys')


def check_scale(args, ext, upper=60000):
    path = args.output / f'axis-{ext}-{upper}.{ext}'
    fixture(path, 75, axis=(10000, upper, 6250))
    actual = relative_heights(capture(args.exe, path))
    if ext == 'pptx':
        with pymupdf.open(reports['export'](args.exe, path)) as doc:
            axis_ticks(doc[0])
            # A partial last interval leaves space above the top tick. Never stretch
            # the tick grid relative to the bars or add a tick at the manual maximum.
            words = doc[0].get_text('words')
            ticks = [w[1] for w in words if w[4].endswith('.00')]
            assert len(ticks) == 9
            tallest = max(d['rect'].height for d in doc[0].get_drawings() if d['fill'] and
                          all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex(COLORS[0]))))
            assert abs(tallest / (ticks[0]-ticks[-1]) - (42250.7-10000)/50000) < .005
    expected = [(value-10000) / (42250.7-10000) for value in (42250.7, 18620.15, 26999.75, 20580)]
    if args.office:
        out = path.with_name(path.stem + '-office.pdf')
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, out)
        with pymupdf.open(out) as doc:
            axis_ticks(doc[0])
            expected = native_heights(doc[0])
    error = max(abs(a-b) for a, b in zip(actual, expected, strict=True))
    assert error < .015, (path, actual, expected)
    print(f'PASS {path.name} manual scale, relative height error {error:.4f}')


def clipped_bars(page, low, high, amounts):
    ticks = [t[4] for t in page.get_text('words') if t[0] < 120 and re.fullmatch(r'-?\d+\.\d{2}', t[4])]
    assert ticks == [f'{v}.00' for v in range(low, high+1, 20)], ticks
    # PowerPoint writes the entire rectangle under a PDF clipping path. Sample
    # visible ink away from the axis ticks, including the space outside the plot.
    pix = page.get_pixmap(matrix=pymupdf.Matrix(3, 3), alpha=False)
    image = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
    result = []
    origin = max(low, min(high, 0))
    for x, code, value in zip((225, 420, 620, 815), COLORS, amounts, strict=True):
        rgb = bytes.fromhex(code)
        pixels = [y/3 for y in range(3*80, 3*460)
                  if all(abs(a-b) < 4 for a, b in zip(image.getpixel((x*3, y)), rgb))]
        end = max(low, min(high, value))
        if end == origin:
            assert len(pixels) <= 3, pixels
            continue
        assert pixels and min(pixels) >= 186 and max(pixels) <= 445, (value, pixels[:2], pixels[-2:])
        expected = (444 if low < 0 else 424.7) - 187.2
        assert abs(max(pixels)-min(pixels) - expected*abs(end-origin)/(high-low)) < 1.5
        result.extend((min(pixels), max(pixels)))
    return result


def clipped_line(page, native):
    ticks = [t[4] for t in page.get_text('words') if t[0] < 120 and t[4].isdigit()]
    assert ticks == [str(i) for i in range(15000, 25001, 2500)], ticks
    lines = [d['rect'] for d in page.get_drawings() if d['color'] and d['rect'].width > 40 and d['rect'].height > 40]
    line, = lines
    # Only categories 2 and 3 are connected. The first is above the chart.
    # The visible segment starts about 31% of the way to category 3.
    top = 187.2
    x = line.x0
    if native:
        x += (top-line.y0)*line.width/line.height
    else:
        assert abs(line.y0-top) < .5
    assert 650 < x < 660 and 785 < line.x1 < 795 and abs(line.y1-292.14) < 1, line
    return x, line.x1, line.y1


def check_clipping(args):
    cases = [('mixed', -40, 60, (90, -60, 30, -15)), ('positive', 20, 100, (160, 10, 30, 75)),
             ('negative', -100, -20, (-110, -5, -45, -55)), ('line', 0, 0, None), ('combo', 0, 0, None)]
    for name, low, high, amounts in cases:
        path = args.output / f'clip-{name}.pptx'
        if amounts:
            fixture(path, 75, axis=(low, high, 20), amounts=amounts, point_invert=False)
        else:
            line_fixture(path, combo=name == 'combo', clipped=True)
        pdf = reports['export'](args.exe, path)
        with pymupdf.open(pdf) as doc:
            actual = clipped_bars(doc[0], low, high, amounts) if amounts else clipped_line(doc[0], False)
        if args.office:
            ref = path.with_name(path.stem + '-office.pdf')
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, ref)
            with pymupdf.open(ref) as doc:
                expected = clipped_bars(doc[0], low, high, amounts) if amounts else clipped_line(doc[0], True)
            error = max(abs(x-y) for x, y in zip(actual, expected, strict=True))
            assert error < (1 if amounts else 2), (path, actual, expected)
            print(f'PASS {path.name} visible geometry vs PowerPoint, maximum error {error:.3f} pt')


def column_outlines(args):
    for name, amounts in [('negative', (-85, -95, -90, -88)), ('mixed', (95, -25, 35, -14))]:
        path = args.output / f'outline-{name}.pptx'
        fixture(path, 75, amounts=amounts, invert_negative=True, outlines=True)
        paths = [reports['export'](args.exe, path)]
        if args.office:
            paths.append(path.with_name(path.stem+'-office.pdf'))
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, paths[-1])
        positions, legend_positions = [], []
        for pdf in paths:
            with pymupdf.open(pdf) as doc:
                bars = sorted((d for d in doc[0].get_drawings() if d['fill'] and 100 < d['rect'].width < 120),
                              key=lambda d: d['rect'].x0)
                assert len(bars) == 4
                keys = sorted((d for d in doc[0].get_drawings() if d['fill'] and 5 < d['rect'].width < 6
                               and 200 < d['rect'].y0 < 450), key=lambda d: d['rect'].x0)
                assert len(keys) == 4, (pdf, keys)
                legend = sorted((d for d in doc[0].get_drawings() if d['fill'] and 5 < d['rect'].width < 6
                                 and d['rect'].y0 > 450), key=lambda d: d['rect'].x0)
                names = sorted(w for w in doc[0].get_text('words') if 450 < w[1] < 480)
                assert len(legend) == 4 and [w[4] for w in names] == list(reports['GROUPS']), (pdf, legend, names)
                legend_positions.append([(w[0], (w[1]+w[3])/2) for w in names])
                centers = []
                for i, (key, bar, category) in enumerate(zip(keys, bars, reports['GROUPS'], strict=True)):
                    text = '净销售额, ' + category
                    assert doc[0].get_text().splitlines().count(text) == 1, (pdf, text)
                    # PowerPoint uses different font runs for Chinese and the separator.
                    label = pymupdf.Rect()
                    for fragment in doc[0].search_for(text):
                        label |= fragment
                    box = key['rect']
                    assert box.x1 <= label.x0 and box.y0 < label.y1 and box.y1 > label.y0, (box, label)
                    assert abs(box.x0 + label.x1 - bar['rect'].x0 - bar['rect'].x1) < 6
                    gap = bar['rect'].y0-label.y1 if amounts[i] > 0 else label.y0-bar['rect'].y1
                    assert 2 < gap < 10, (pdf, gap, label)
                    swatch, name_box = legend[i]['rect'], pymupdf.Rect(names[i][:4])
                    assert swatch.x1 <= name_box.x0 and swatch.y0 < name_box.y1 and swatch.y1 > name_box.y0
                    if i:
                        assert names[i-1][2] < swatch.x0
                    for mark in (key, legend[i]):
                        assert mark['fill'] == bar['fill'] and mark['color'] == bar['color']
                        assert (mark['width'] or 0) == min(4, bar['width'] or 0)
                    centers.append(((label.x0 + label.x1)/2, (label.y0 + label.y1)/2))
                positions.append(centers)
                for i, (bar, width, code) in enumerate(zip(bars, (3, 5, .75, 3),
                                                           ('3B107A', 'B83426', '000000', '3B107A'), strict=True)):
                    if i == 2 and amounts[i] > 0:
                        assert bar['color'] is None
                        continue
                    assert abs(bar['width']-width) < .01, (pdf, i, bar['width'])
                    assert all(abs(a*255-b) < 1 for a, b in zip(bar['color'], bytes.fromhex(code), strict=True))
            print('PASS', pdf.name, 'series and point outlines, independent positive and inverted defaults')
        if args.office:
            delta = max(abs(x-y) for a, b in zip(*positions, strict=True) for x, y in zip(a, b))
            assert delta < 3, (delta, positions)
            offset = max(abs(x-y) for a, b in zip(*legend_positions, strict=True) for x, y in zip(a, b))
            assert offset < 3, (offset, legend_positions)
            print(f'PASS {name} four series/category labels and matching legend, max errors {delta:.3f}, {offset:.3f} pt')


def column_label_flags(args):
    amounts = (-85, -95, -90, -88)
    for name, flags, show_values, key_count in (
            ('values', '<c:showVal val="1"/>', True, 4),
            ('no-key', '<c:showLegendKey val="0"/><c:showVal val="0"/>', False, 0)):
        path = args.output / f'label-{name}.pptx'
        fixture(path, 75, amounts=amounts, invert_negative=True, outlines=True, label_flags=flags)
        paths = [reports['export'](args.exe, path)]
        if args.office:
            paths.append(path.with_name(path.stem+'-office.pdf'))
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, paths[-1])
        for pdf in paths:
            with pymupdf.open(pdf) as doc:
                labels = [s for s in doc[0].get_text().splitlines() if s.startswith('净销售额, ')]
                expected = ['净销售额, ' + cat + (f', {amount}' if show_values else '')
                            for cat, amount in zip(reports['GROUPS'], amounts, strict=True)]
                assert sorted(labels) == sorted(expected), (pdf, labels)
                keys = [d for d in doc[0].get_drawings() if d['fill'] and 5 < d['rect'].width < 6]
                assert sum(200 < d['rect'].y0 < 450 for d in keys) == key_count, (pdf, keys)
                assert sum(d['rect'].y0 > 450 for d in keys) == 4
            print('PASS', pdf.name, 'independent value, name and key flags')


def signed_columns(args):
    mixed = (95, -25, 35, -14)
    negative = (-85, -95, -90, -88)
    for name, amounts, lower, upper, unit, options in (
            ('mixed', mixed, -40, 120, 20, {}),
            ('mixed-zero', (10, -10, 0, 0), -15, 15, 5, {}),
            ('negative', negative, -96, -80, 2, {}),
            ('negative-default', negative, -96, -80, 2, dict(invert_negative=None)),
            ('negative-points', negative, -96, -80, 2, dict(point_invert=False)),
            ('close', (98, 100, 99, 98.5), 97, 100.5, .5, {}),
            ('zero', (0, 0, 0, 0), 0, 1, .1, {}),
            ('low', mixed, -40, 120, 20, dict(position='low')),
            ('high', mixed, -40, 120, 20, dict(position='high')),
            ('hidden', mixed, -40, 120, 20, dict(position='none')),
            ('cross', mixed, -40, 120, 20, dict(position='nextTo', crossing=40)),
            ('top', mixed, -40, 120, 20, dict(crossing='max')),
            ('bottom', mixed, -40, 120, 20, dict(crossing='min'))):
        source = args.output / f'auto-{name}.pptx'
        fixture(source, 75, amounts=amounts, **options)
        paths = [reports['export'](args.exe, source)]
        if args.office:
            paths.append(source.with_name('office-' + source.stem + '.pdf'))
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](source, paths[-1])
        ticks = [f'{lower+i*unit:.2f}' for i in range(round((upper-lower)/unit)+1)]
        crossing = options.get('crossing', 0)
        baseline = {'max': upper, 'min': lower}.get(crossing, crossing)
        baseline = min(upper, max(baseline, lower))
        positions = []
        for pdf in paths:
            with pymupdf.open(pdf) as doc:
                page = doc[0]
                text = page.get_text('words')
                words = [w for w in text if w[0] < 120 and re.fullmatch(r'-?\d+\.\d{2}', w[4])]
                assert [w[4] for w in words] == ticks, (pdf, words)
                assert all(a[1] > b[3] for a, b in zip(words, words[1:]))
                span = words[0][1] - words[-1][1]
                bars = sorted(((item[1], d['fill']) for d in page.get_drawings() if d['fill'] for item in d['items']
                               if item[0] == 're' and 90 < item[1].width < 120), key=lambda pair: pair[0].x0)
                zero, edges = [], []
                visible = [(i, a) for i, a in enumerate(amounts) if a != baseline]
                legend = sorted((d for d in page.get_drawings() if d['fill'] and 5 < d['rect'].width < 6
                                 and d['rect'].y0 > 450), key=lambda d: d['rect'].x0)
                assert len(legend) == 4, (pdf, legend)
                for (box, fill), (i, value) in zip(bars, visible, strict=True):
                    assert abs(box.height/span - abs(value-baseline)/(upper-lower)) < .005, (pdf, box, span)
                    zero.append(box.y1 if value > baseline else box.y0)
                    edges.extend([box.y0, box.y1])
                    # PowerPoint gives a formatted dPt its own default inversion, independent of the series.
                    if i in (1, 2):
                        invert = options.get('point_invert', True)
                    else:
                        invert = options.get('invert_negative', False) is not False
                    code = 'FFFFFF' if value < baseline and invert else COLORS[i]
                    assert all(abs(c*255-v) < 2 for c, v in zip(fill, bytes.fromhex(code))), (pdf, i, code, fill)
                    assert legend[i]['fill'] == fill, (pdf, i, baseline, legend[i]['fill'], fill)
                    if code == 'FFFFFF':
                        # A white bar on a light background must retain its visible edge.
                        strip = pymupdf.Rect(box.x0-2, box.y0+2, box.x0+2, box.y1-2)
                        edge = page.get_pixmap(matrix=pymupdf.Matrix(3, 3), clip=strip, colorspace=pymupdf.csGRAY)
                        pixels = edge.samples
                        dark = sum(min(pixels[y:y+edge.width]) < 100 for y in range(0, len(pixels), edge.stride))
                        assert dark > edge.height * .85, (pdf, i, dark, edge.height)
                if zero:
                    assert max(zero)-min(zero) < .25, (pdf, zero)
                # Exclude the bottom legend and the series-prefixed data labels in the native PDF.
                labels = [w for w in text if w[4] in reports['GROUPS'] and w[1] < 450 and w[7] == 0]
                assert [w[4] for w in labels] == ([] if name == 'hidden' else reports['GROUPS']), (pdf, labels)
                if labels:
                    y = (labels[0][1]+labels[0][3])/2
                    anchor = words[-1] if name in ('high', 'top') else words[0]
                    expected = (anchor[1]+anchor[3])/2 + (-15 if name in ('high', 'top') else 15)
                    if name not in ('high', 'low', 'top') and zero:
                        expected = zero[0]+15
                    assert all(abs((w[1]+w[3])/2-expected) < 3 for w in labels), (pdf, labels, expected)
                    edges.append(y)
                positions.append(edges)
        if args.office and positions[0]:
            delta = max(abs(a-b) for a, b in zip(*positions, strict=True))
            assert delta < .5, (source, delta, positions)
            print(f'PASS {name} maximum vertical displacement from PowerPoint {delta:.3f} pt')
        print('PASS', source.name, 'ticks, category labels, fills, signed lengths and common baseline')


def compare_auto_columns(exported, reference):
    # PowerPoint may put multiple bars of the same color into one drawing.
    def bars_in(page):
        bars = [tuple(item[1]) for d in page.get_drawings() if d['fill'] and
                any(all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex(code))) for code in COLORS)
                for item in d['items'] if item[0] == 're' and item[1].height > 10]
        assert len(bars) == 4, bars
        return sorted(bars)

    with pymupdf.open(exported) as doc:
        actual = bars_in(doc[0])
    expected = bars_in(reference)
    dx, dy = [max(abs(a[k]-b[k]) for a, b in zip(actual, expected) for k in edges)
              for edges in ((0, 2), (1, 3))]
    assert dx < 2 and dy < .5, (actual, expected)
    print(f'PASS auto scale 0 to 45,000, maximum bar edge errors vs PowerPoint x {dx:.3f} pt, y {dy:.3f} pt')


def vector_plot(exe, source, gap=None):
    """The same slide must keep vector colors, positions and text in the desktop PDF."""
    with pymupdf.open(reports['export'](exe, source)) as document:
        page = document[0]
        assert not page.get_images(), source
        text = page.get_text().splitlines()
        assert all(name in text for name in reports['GROUPS']), (source, text)
        drawings = page.get_drawings()

        def fills(code):
            return [d['rect'] for d in drawings if d['fill'] and d['rect'].width > 8 and
                    all(abs(c*255-v) < 2 for c, v in zip(d['fill'], bytes.fromhex(code)))]

        if gap is None:
            shapes = []
            for code, size in zip(MARKERS, [12, 16, 10]):
                box, = fills(code)
                assert abs(box.width-size) < .1 and abs(box.height-size) < .1, (source, box)
                shapes.append(box)
            x = [(box.x0+box.x1)/2 for box in shapes]
            assert abs(x[0]-x[2]) < 1 and x[1]-x[0] > page.rect.width*.25, x
            print('PASS', source.name, 'PDF vector marker sizes and sparse coordinates')
        else:
            assert all(f'{n:,}.00' in text for n in range(0, 45001, 5000)) and '50,000.00' not in text, text
            bars = sorted([(box.x0, code, box.width) for code in set(COLORS) for box in fills(code)])
            assert tuple(b[1] for b in bars) == COLORS, bars
            ratio = (bars[-1][0]-bars[0][0]) / 3 / bars[0][2] - 1
            assert abs(ratio-gap/100) < .06, (source, ratio)
            print('PASS', source.name, 'PDF formatted axis, vector bar colors and gap', round(ratio*100, 1))


def sheet_bars(image):
    mask = ImageChops.difference(image.convert('RGB'), Image.new('RGB', image.size, '#4472C4'))
    mask = mask.convert('L').point(lambda v: 255 if v <= 5 else 0)
    runs = []
    for x in range(mask.width):
        box = mask.crop((x, 0, x+1, mask.height)).getbbox()
        if box is None or box[3]-box[1] < 3:
            continue
        if runs and x == runs[-1][2]:
            left, top, _, bottom = runs.pop()
            runs.append((left, min(top, box[1]), x+1, max(bottom, box[3])))
        else:
            runs.append((x, box[1], x+1, box[3]))
    return [b for b in runs if b[2]-b[0] >= 5]


def check_sheet_chart(exe, path, reference, sign):
    raw = path.with_suffix('.raw')
    reports['ui'](exe, path, path.stem, f'wait 850\nredraw full\ndump pixels {raw.name} 0 0 1920 1182\n')
    image = Image.frombytes('RGB', (1920, 1182), raw.read_bytes()[24:], 'raw', 'BGRX')
    image.save(path.with_suffix('.png'))
    actual = sheet_bars(image.crop((440, 485, 1570, 982)))
    with Image.open(reference) as ref:
        native = sheet_bars(ref)
    for bars in (native, actual):
        assert len(bars) == 30, (path, len(bars), bars)
        # The first 24 points are positive. All six trailing points must start at the same zero.
        zero = bars[0][3]
        assert all(abs(b[3 if sign > 0 else 1]-zero) <= 2 for b in bars[24:]), bars
    def heights(bars):
        return [(b[3]-b[1]) / (bars[-1][3]-bars[-1][1]) for b in bars]
    error = max(abs(a-b) for a, b in zip(heights(actual), heights(native), strict=True))
    assert error < .015, (path, error)
    print(f'PASS {path.name} 30 bars, signed tail and normalized heights within {error:.4f} of Excel')


def sheet_charts(args):
    from win32com.client import DispatchEx
    # Identical leading rows used to hide a 24-point truncation on both screen and print.
    excel = DispatchEx('Excel.Application')
    try:
        for name, sign in [('positive', 1), ('negative', -1)]:
            path = args.output / f'{name}.xlsx'
            reference = args.output / f'{name}-excel.png'
            book = excel.Workbooks.Add()
            try:
                sheet = book.Worksheets(1)
                sheet.Name = 'Series'
                rows = [(f'D{i:02}', 5+i % 7 if i <= 24 else sign*(i-23)*20) for i in range(1, 31)]
                sheet.Range('A1:B31').Value = (('Day', 'Amount'), *rows)
                chart = sheet.ChartObjects().Add(170, 24, 575, 275).Chart
                chart.ChartType = 51
                chart.SetSourceData(sheet.Range('A1:B31'), 2)
                chart.HasTitle = True
                chart.ChartTitle.Text = 'Daily sales'
                chart.HasLegend = False
                assert list(chart.SeriesCollection(1).Values) == [v for _, v in rows]
                assert chart.Export(str(reference), 'PNG')
                book.SaveAs(str(path), 51)
            finally:
                book.Close(False)
            check_sheet_chart(args.exe, path, reference, sign)
    finally:
        excel.Quit()


def check(args):
    args.output.mkdir(parents=True)
    check_scatter(args)
    check_scatter_curves(args)
    check_area(args)
    check_radar(args)
    column_outlines(args)
    column_label_flags(args)
    check_clipping(args)
    signed_columns(args)
    multi_column_legends(args.exe, args.output)
    if args.office:
        sheet_charts(args)
    for ext in ('pptx', 'docx'):
        check_category_labels(args, ext)
        check_scale(args, ext)
        if ext == 'pptx':
            check_scale(args, ext, 61000)
        check_markers(args.exe, args.output / f'line-{ext}.{ext}', False)
        check_markers(args.exe, args.output / f'combo-{ext}.{ext}', True)
        check_shapes(args.exe, args.output / f'shapes-{ext}.{ext}', args.office)
        if ext == 'pptx':
            vector_plot(args.exe, args.output / 'shapes-pptx.pptx')
        check_positions(args.exe, args.output, ext)
        check_pie(args, ext)
        check_small_slice(args, ext)
        for gap in (75, 225):
            source = args.output / f'points-{ext}-{gap}.{ext}'
            fixture(source, gap)
            image = capture(args.exe, source)
            runs = bars(image)
            assert tuple(r[0] for r in runs) == COLORS, (source, runs)
            ratio = (runs[3][1] - runs[0][1]) / 3 / runs[0][2] - 1
            assert abs(ratio - gap / 100) < .10, (source, ratio)
            print('PASS', source.name, 'four bar colors, measured gap', round(ratio * 100, 1), '%')
            if ext == 'pptx':
                vector_plot(args.exe, source, gap)
            if args.office and gap == 75:
                out = source.with_name('office-' + source.stem + '.pdf')
                runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](source, out)
                with pymupdf.open(out) as ref:
                    page = ref[0]
                    fills = [d['fill'] for d in page.get_drawings() if d['fill'] and d['rect'].height > 10]
                    for code in set(COLORS):
                        assert any(all(abs(c*255 - n) < 2 for c, n in zip(fill, bytes.fromhex(code))) for fill in fills), code
                    assert all(f'{n:,}.00' in page.get_text().splitlines() for n in range(0, 45001, 5000))
                    if ext == 'pptx':
                        compare_auto_columns(source.with_suffix('.pdf'), page)
                print('PASS', out.name, 'reference fills and formatted ticks')


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    check(parse(__file__, __doc__, office=True))
