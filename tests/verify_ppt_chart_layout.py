"""Verify PPTX chart series colors, negative and zero points, label formats and overrides."""
from pathlib import Path
import runpy
from zipfile import ZipFile
import pymupdf

ROOT = Path(__file__).resolve().parents[1]


def fixture(path, visible):
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/charts/chart1.xml':
                xml = data.decode().replace('18620.15', '-12.5').replace('26999.75', '0')
                # Ask for value-only labels. PowerPoint enables names and keys when omitted.
                # This fixture requires the same RGB on both sides of the axis.
                # verify_chart_frames covers the default white inversion separately.
                style = ('<c:spPr><a:solidFill><a:srgbClr val="1962B2"/></a:solidFill></c:spPr>'
                         '<c:invertIfNegative val="0"/>'
                         '<c:dLbls><c:numFmt formatCode="#,##0.00" sourceLinked="0"/>'
                         f'<c:showLegendKey val="0"/><c:showVal val="{int(visible)}"/>'
                         '<c:showCatName val="0"/><c:showSerName val="0"/></c:dLbls>')
                data = xml.replace('<c:cat>', style + '<c:cat>')
            dest.writestr(part, data)


def check(args):
    reports = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))
    args.output.mkdir(parents=True)
    for visible in (True, False):
        source = args.output / ('visible.pptx' if visible else 'hidden.pptx')
        fixture(source, visible)
        with pymupdf.open(reports['export'](args.exe, source)) as doc:
            page = doc[1]
            text = page.get_text()
            page.get_pixmap(matrix=pymupdf.Matrix(1.5, 1.5)).save(source.with_suffix('.png'))
            labels = ('42,250.70', '-12.50', '0.00', '20,580.00')
            for label in labels:
                assert (label in text.splitlines()) == visible, (label, text)
            bars = [d['rect'] for d in page.get_drawings() if d['fill'] and d['rect'].width > 18
                    and all(abs(c * 255 - v) < 1 for c, v in zip(d['fill'], (25, 98, 178)))]
            assert len(bars) == 3 and bars[1].y0 >= bars[0].y1 - 0.1, bars
            assert bars[1].y1 > bars[1].y0 and bars[0].height > bars[2].height, bars
            if visible:
                boxes = [page.search_for(label)[0] for label in labels]
                assert all(a.x1 < b.x0 for a, b in zip(boxes, boxes[1:])), boxes
                assert boxes[1].y0 > boxes[0].y1, boxes
        print('PASS', source.name, 'signed bars, series RGB, zero, label visibility and formatting')


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    check(parse(__file__, __doc__))
