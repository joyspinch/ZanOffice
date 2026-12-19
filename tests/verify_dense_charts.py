"""Check the shared desktop chart painter with near-coincident lines and a combo series."""
from pathlib import Path
import re
import runpy
from zipfile import ZipFile
from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parents[1]


def fixture(path, kind, visible):
    with ZipFile(ROOT / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part.replace('slide1.xml', 'slide2.xml') if part.startswith('ppt/slides/') else part)
            if part == 'ppt/charts/chart1.xml':
                xml = data.decode()
                series = re.search('<c:ser>.*?</c:ser>', xml)[0]
                labels = ('<c:dLbls><c:numFmt formatCode="#,##0.00" sourceLinked="0"/>'
                          f'<c:showVal val="{int(visible)}"/></c:dLbls>')
                series = series.replace('<c:cat>', labels + '<c:cat>')
                other = series.replace('val="0"/>', 'val="1"/>', 2).replace('净销售额', '对照组')
                other = other.replace('42250.7', '42180.2').replace('18620.15', '18640.75').replace('26999.75', '-1500.5')
                axes = '<c:axId val="1"/><c:axId val="2"/>'
                line = '<c:lineChart><c:grouping val="standard"/>'
                if kind == 'line':
                    content = line + series + other + axes + '</c:lineChart>'
                else:
                    content = ('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>' + series + axes +
                               '</c:barChart>' + line + other + axes + '</c:lineChart>')
                data = re.sub('<c:barChart>.*?</c:barChart>', content, xml).encode()
            dest.writestr(part, data)


def check(args):
    reports = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))
    args.output.mkdir(parents=True)
    for kind in ('line', 'combo'):
        images = []
        for visible in (False, True):
            name = kind + ('-shown' if visible else '-hidden')
            path = args.output / (name + '.pptx')
            fixture(path, kind, visible)
            reports['ui'](args.exe, path, name, f'wait 700\nredraw full\ndump pixels {name}.raw 0 0 1920 1182\n')
            image = Image.frombytes('RGB', (1920, 1182), path.with_suffix('.raw').read_bytes()[24:], 'raw', 'BGRX')
            image = image.crop((380, 405, 1508, 1000))
            images.append(image)
            image.save(path.with_suffix('.png'))
        diff = ImageChops.difference(*images).convert('L').point(lambda x: 255 if x > 45 else 0)
        diff.save(args.output / f'{kind}-diff.png')
        changed = diff.histogram()[255]
        assert 100 < changed < 8000, (kind, changed)
        print('PASS', kind, 'showVal toggles data labels on the desktop', changed, 'changed pixels')


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    check(parse(__file__, __doc__))
