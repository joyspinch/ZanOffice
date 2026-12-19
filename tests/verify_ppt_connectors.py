"""Compare eight DrawingML connector presets, custom guides and transformed groups with PowerPoint."""
from pathlib import Path
import runpy
from zipfile import ZipFile
import pymupdf
from PIL import Image, ImageFilter, ImageChops

ROOT = Path(__file__).resolve().parents[1]


def fixture(path, transformed):
    shapes = ''
    for idx in range(8):
        x, y = 45 + (idx % 4) * 230, 80 + 250 * (idx // 4)
        n = idx % 4 + 2
        geom = ('bent' if idx < 4 else 'curved') + 'Connector' + str(n)
        gd = ''.join(f'<a:gd name="adj{j+1}" fmla="val {v}"/>'
                     for j, v in enumerate([30000, 65000, 80000][:n-2]))
        attrs = ' flipH="1" rot="900000"' if transformed else ''
        shapes += (f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{idx+2}" name="{geom}"/>'
                   f'<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr><a:xfrm{attrs}>'
                   f'<a:off x="{x*12700}" y="{y*12700}"/><a:ext cx="2286000" cy="1524000"/></a:xfrm>'
                   f'<a:prstGeom prst="{geom}"><a:avLst>{gd}</a:avLst></a:prstGeom>'
                   '<a:ln w="38100"><a:solidFill><a:srgbClr val="1962B2"/></a:solidFill></a:ln></p:spPr></p:cxnSp>')
    if transformed:
        shapes = ('<p:grpSp><p:nvGrpSpPr><p:cNvPr id="11" name="Group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                  '<p:grpSpPr><a:xfrm flipV="1"><a:off x="1219200" y="685800"/><a:ext cx="9753600" cy="5486400"/>'
                  '<a:chOff x="0" y="0"/><a:chExt cx="12192000" cy="6858000"/></a:xfrm></p:grpSpPr>' + shapes + '</p:grpSp>')
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/slides/slide1.xml':
                xml = data.decode()
                data = xml[:xml.index('<p:sp>')] + shapes + xml[xml.index('</p:spTree>'):]
            dest.writestr(part, data)


def strokes(path):
    with pymupdf.open(path) as pdf:
        return [d['items'] for d in pdf[0].get_drawings() if d['type'] == 's']


def check(args, transformed):
    folder = args.output / ('group' if transformed else 'guides')
    folder.mkdir(parents=True)
    source = folder / 'connectors.pptx'
    fixture(source, transformed)
    reports = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))
    reports['ui'](args.exe, source, 'screen', 'wait 400\nredraw full\ndump pixels slide.raw 0 0 1920 1182\n')
    img = Image.frombytes('RGB', (1920, 1182), (folder / 'slide.raw').read_bytes()[24:], 'raw', 'BGRX')
    slide = img.crop((331, 352, 1535, 1028))
    slide.save(folder / 'slide.png')
    actual = strokes(reports['export'](args.exe, source))
    assert [len(s) for s in actual] == [2, 3, 4, 5, 1, 2, 3, 4], actual
    if not args.office:
        return
    from win32com.client import DispatchEx
    app = DispatchEx('PowerPoint.Application')
    try:
        doc = app.Presentations.Open(str(source), ReadOnly=True, WithWindow=False)
        try:
            doc.Slides(1).Export(str(folder / 'reference.png'), 'PNG', 1280, 720)
            doc.SaveAs(str(folder / 'reference.pdf'), 32)
        finally:
            doc.Close()
    finally:
        if app.Presentations.Count == 0:
            app.Quit()
    expected = strokes(folder / 'reference.pdf')
    assert len(expected) == len(actual)
    for a, b in zip(actual, expected):
        assert [i[0] for i in a] == [i[0] for i in b]
        for u, v in zip(a, b):
            assert all(abs(x - y) < 0.25 for x, y in zip(u[1:], v[1:])), (u, v)
    mask = runpy.run_path(str(ROOT / 'tests/verify_ppt_curves.py'))['mask']
    with Image.open(folder / 'reference.png') as ref:
        a, b = mask(slide), mask(ref.convert('RGB').resize(slide.size))
    for src, dst in [(a, b), (b, a)]:
        diff = ImageChops.subtract(src, dst.filter(ImageFilter.MaxFilter(5)))
        assert diff.getbbox() is None, diff.getbbox()
    print('PASS', folder.name, '8 connectors, PDF control points and bidirectional contours')


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    args = parse(__file__, __doc__, office=True)
    for grouped in (False, True):
        check(args, grouped)
