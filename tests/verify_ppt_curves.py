"""Render DrawingML curves and a rotated ellipse in an isolated desktop, 1920 x 1182 at 150%."""
from pathlib import Path
import runpy
from zipfile import ZipFile
from PIL import Image, ImageFilter, ImageChops

ROOT = Path(__file__).resolve().parents[1]


def fixture(path):
    def shape(idx, x, y, w, h, color, body='', angle=0):
        geom = ('<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/>'
                '<a:pathLst><a:path w="200" h="100" fill="none">' + body + '</a:path></a:pathLst></a:custGeom>'
                if body else '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>')
        return (f'<p:sp><p:nvSpPr><p:cNvPr id="{idx}" name="Curve {idx}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                f'<p:spPr><a:xfrm rot="{angle * 60000}"><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/>'
                f'</a:xfrm>{geom}<a:noFill/><a:ln w="63500"><a:solidFill><a:srgbClr val="{color}"/>'
                '</a:solidFill></a:ln></p:spPr></p:sp>')
    shapes = shape(2, 1000000, 1280000, 4400000, 1550000, '1962B2', angle=30)
    shapes += shape(3, 6700000, 1000000, 4400000, 2200000, '02866A',
                    '<a:moveTo><a:pt x="200" y="50"/></a:moveTo>'
                    '<a:arcTo wR="100" hR="50" stAng="0" swAng="-18900000"/>')
    shapes += shape(4, 900000, 4170000, 4600000, 1900000, '8438AE',
                    '<a:moveTo><a:pt x="0" y="50"/></a:moveTo><a:cubicBezTo>'
                    '<a:pt x="60" y="-100"/><a:pt x="140" y="200"/><a:pt x="200" y="50"/></a:cubicBezTo>')
    shapes += shape(5, 6700000, 4170000, 4400000, 1900000, 'DC542A',
                    '<a:moveTo><a:pt x="0" y="100"/></a:moveTo><a:quadBezTo>'
                    '<a:pt x="100" y="-100"/><a:pt x="200" y="100"/></a:quadBezTo>')
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/slides/slide1.xml':
                xml = data.decode()
                data = xml[:xml.index('<p:sp>')] + shapes + xml[xml.index('</p:spTree>'):]
            dest.writestr(part, data)


def render(exe, folder):
    folder.mkdir(parents=True)
    source = folder / 'curves.pptx'
    fixture(source)
    ui = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))['ui']
    ui(exe, source, 'render', 'wait 400\nredraw full\ndump pixels curves.raw 0 0 1920 1182\n')
    img = Image.frombytes('RGB', (1920, 1182), (folder / 'curves.raw').read_bytes()[24:], 'raw', 'BGRX')
    slide = img.crop((331, 352, 1535, 1028))
    slide.save(folder / 'curves.png')
    ink = mask(slide)
    # Bounds in the fitted slide, including stroke width. Catch lost rotations and missing paths.
    for rect, expected in [((0, 0, 602, 338), (121, 73, 512, 333)),
                           ((602, 0, 1204, 338), (658, 96, 1100, 319)),
                           ((0, 338, 602, 676), (86, 421, 546, 590)),
                           ((602, 338, 1204, 676), (658, 409, 1100, 600))]:
        bounds = ink.crop(rect).getbbox()
        assert bounds, rect
        actual = tuple(v + rect[i % 2] for i, v in enumerate(bounds))
        assert max(abs(a - b) for a, b in zip(actual, expected)) <= 4, (actual, expected)
    print('PASS rotated ellipse, negative arc, cubic and quadratic bounds')
    return slide


def mask(image):
    return image.convert('L').point(lambda value: 255 if value < 190 else 0)


def compare(slide, folder):
    from win32com.client import DispatchEx
    reference = folder / 'powerpoint.png'
    app = DispatchEx('PowerPoint.Application')
    try:
        doc = app.Presentations.Open(str(folder / 'curves.pptx'), ReadOnly=True, WithWindow=False)
        try:
            doc.Slides(1).Export(str(reference), 'PNG', 1280, 720)
        finally:
            doc.Close()
    finally:
        if app.Presentations.Count == 0:
            app.Quit()
    with Image.open(reference) as image:
        a, b = mask(slide), mask(image.convert('RGB').resize(slide.size))
    for src, dst in [(a, b), (b, a)]:
        unmatched = ImageChops.subtract(src, dst.filter(ImageFilter.MaxFilter(5)))
        assert unmatched.getbbox() is None, unmatched.getbbox()
    print('PASS PowerPoint contour comparison in both directions, 2 px per axis at', slide.size)


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    args = parse(__file__, __doc__, office=True)
    slide = render(args.exe, args.output)
    if args.office:
        compare(slide, args.output)
