"""Compare table baselines on slide 3 of the same presentation in Zan and PowerPoint."""
from copy import deepcopy
from pathlib import Path
import runpy
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import pymupdf
from PIL import Image

TESTS = Path(__file__).resolve().parent
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
FONTS = ('Calibri', 'Arial', 'Times New Roman', 'Aptos', 'Cambria', '微软雅黑', '宋体', '等线')
SIZES = (9, 11, 14, 17, 21, 28)
SPACING = (0, 100000, 125000, 80000, 1500, 1000)
LARGE = (50000, 150000, 200000, 250000, 2400, 3000)


def fixture(path, font, spacing, lines, *, mixed_east=None, tracking=False):
    with ZipFile(TESTS.parent / 'examples/Office-sales.pptx') as src, ZipFile(path, 'w', ZIP_DEFLATED) as dst:
        for part in src.namelist():
            data = src.read(part)
            if part == 'ppt/slides/slide3.xml':
                page = ET.fromstring(data)
                rows = page.findall('.//{*}tbl/{*}tr')
                assert len(rows) == len(SIZES)
                for i, row in enumerate(rows):
                    for j, (cell, anchor) in enumerate(zip(row.findall(A+'tc'), ('t', 'ctr', 'b'), strict=True)):
                        cell.find(A+'tcPr').set('anchor', anchor)
                        para = cell.find('.//'+A+'p')
                        run = para.find(A+'r')
                        props = run.find(A+'rPr')
                        props.set('sz', '1000' if spacing else str(100*SIZES[i]))
                        props.set('b', '0')
                        for tag in ('latin', 'ea'):
                            props.find(A+tag).set('typeface', font)
                        run.find(A+'t').text = ('Test' if font.isascii() else '测试') + str(j)
                        if tracking:
                            props.set('sz', '1400')
                            props.set('spc', str(i*100))
                            run.find(A+'t').text = 'MMMMMMMM'
                            fmt = para.find(A+'pPr')
                            if fmt is None:
                                fmt = ET.Element(A+'pPr')
                                para.insert(0, fmt)
                            fmt.set('algn', ('l', 'ctr', 'r')[j])
                        if mixed_east:
                            extra = deepcopy(run)
                            para.insert(list(para).index(run)+1, extra)
                            for k, fragment in enumerate((run, extra)):
                                east = k == i % 2
                                style = fragment.find(A+'rPr')
                                style.set('sz', str(900 if k == 0 else 1600+200*(i//2)))
                                for tag in ('latin', 'ea'):
                                    style.find(A+tag).set('typeface', mixed_east if east else font)
                                fragment.find(A+'t').text = '测试' if east else 'Test'
                        if spacing and spacing[i]:
                            fmt = para.find(A+'pPr')
                            if fmt is None:
                                fmt = ET.Element(A+'pPr')
                                para.insert(0, fmt)
                            step = ET.Element(A+'lnSpc')
                            fmt.insert(0, step)
                            ET.SubElement(step, A+('spcPct' if i < 4 else 'spcPts'), val=str(spacing[i]))
                        if lines == 2:
                            ET.SubElement(para, A+'br')
                            para.append(deepcopy(run))
                data = ET.tostring(page, encoding='utf-8', xml_declaration=True)
            dst.writestr(part, data)


def baselines(pdf, spacing, lines):
    with pymupdf.open(pdf) as doc:
        spans = [s for b in doc[2].get_text('dict')['blocks'] for line in b.get('lines', [])
                 for s in line['spans'] if s['text'].startswith(('Test', '测试'))]
        assert len(spans) == 18*lines, (pdf, len(spans))
        ys = [s['origin'][1] for s in spans]
        for i in range(6):
            row = spans[i*3*lines:(i+1)*3*lines:lines]
            assert row[0]['origin'][0] < row[1]['origin'][0] < row[2]['origin'][0], (pdf, i)
            top, middle, bottom = [s['origin'][1] for s in row]
            assert top < middle < bottom and abs(top+bottom-2*middle) < .4, (pdf, i, top, middle, bottom)
            if lines == 2:
                step = (12, 12, 15, 9.6, 15, 10)[i]
                for k in range(6*i, 6*i+6, 2):
                    assert abs(ys[k+1]-ys[k]-step) < .2, (pdf, k, spacing[i])
        return ys


def check_editor(args, ui, path, pdf, *, tracking=False):
    # Select slide three at 150% DPI. Compare ink, excluding the grid and the
    # colored row backgrounds. The header has light text on a dark fill.
    raw = path.with_suffix('.raw')
    ui(args.exe, path, path.stem+'-editor',
       f'click 150 720\nwait 850\nredraw full\ndump pixels {raw.name} 0 0 1920 1182\n')
    image = Image.frombytes('RGB', (1920, 1182), raw.read_bytes()[24:], 'raw', 'BGRX')
    slide = image.crop((331, 352, 1535, 1028))
    slide.save(path.with_suffix('.png'))
    with pymupdf.open(pdf) as doc:
        page = doc[2]
        pix = page.get_pixmap(matrix=pymupdf.Matrix(slide.width/page.rect.width, slide.height/page.rect.height))
        reference = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
    horizontal = []
    for row in range(6):
        top = 212 + round(row*60.24)
        for left, right in ((80, 421), (433, 770), (782, 1123)):
            edges = []
            for source in (slide, reference):
                cell = source.crop((left, top+3, right, top+57)).convert('L')
                mask = cell.point(lambda v: 255 if (v > 180 if row == 0 else v < 140) else 0)
                box = mask.getbbox()
                assert box, (path, row, left)
                edges.append((box[1], box[3]))
                if tracking and source is slide:
                    actual = (box[0], box[2])
                elif tracking:
                    delta = max(abs(actual[0]-box[0]), abs(actual[1]-box[2]))
                    if row:
                        horizontal.append(delta)
                    else:
                        assert delta <= 4, (path, row, left, actual, box)
            assert max(abs(a-b) for a, b in zip(*edges)) <= 2, (path, row, left, edges)
    if tracking:
        assert len(horizontal) == 15 and max(horizontal) <= 2, (path, horizontal)
        print('PASS', path.name, '15 tracked cell ink bounds, max horizontal error', max(horizontal), 'px')
    print('PASS', path.name, '18 editor cell ink bounds within 2 px of', pdf.name)


def mixed_baselines(pdf):
    with pymupdf.open(pdf) as doc:
        spans = [s for b in doc[2].get_text('dict')['blocks'] for line in b.get('lines', [])
                 for s in line['spans'] if s['text'] in ('测试', 'Test')]
        assert len(spans) == 36, (pdf, len(spans))
        for i in range(0, len(spans), 2):
            small, large = spans[i:i+2]
            assert small['text'] != large['text'] and small['size'] < large['size'], (pdf, i)
            assert abs(small['origin'][1]-large['origin'][1]) < .2, (pdf, i)
        return [s['origin'][1] for s in spans]


def run(args):
    reports = runpy.run_path(str(TESTS / 'smoke_office_reports.py'))
    native = runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native']
    args.output.mkdir(parents=True)
    cases = [(font, None, 1) for font in FONTS]
    cases.extend([('Calibri', SPACING, 2), ('Calibri', SPACING, 1),
                  ('Calibri', LARGE, 1), ('微软雅黑', SPACING, 1)])
    for i, (font, spacing, lines) in enumerate(cases):
        path = args.output / f'table-{i}.pptx'
        fixture(path, font, spacing, lines)
        pdf = reports['export'](args.exe, path)
        actual = baselines(pdf, spacing, lines)
        if args.office:
            ref = path.with_name(path.stem+'-office.pdf')
            native(path, ref)
            expected = baselines(ref, spacing, lines)
            delta = max(abs(a-b) for a, b in zip(actual, expected, strict=True))
            assert delta < .4, (path, font, delta)
            print(f'PASS {path.name} {font} {len(actual)} baselines, max difference {delta:.3f} pt')
        else:
            print('PASS', path.name, font, len(actual), 'baselines')
        if i == 0 or lines == 2:
            check_editor(args, reports['ui'], path, ref if args.office else pdf)

    for name, east in (('yahei', '微软雅黑'), ('simsun', '宋体')):
        path = args.output / f'table-mixed-{name}.pptx'
        fixture(path, 'Calibri', None, 1, mixed_east=east)
        pdf = reports['export'](args.exe, path)
        actual = mixed_baselines(pdf)
        if args.office:
            ref = path.with_name(path.stem+'-office.pdf')
            native(path, ref)
            expected = mixed_baselines(ref)
            delta = max(abs(a-b) for a, b in zip(actual, expected, strict=True))
            assert delta < .4, (path, delta)
            print(f'PASS {path.name} 36 mixed run baselines, max difference {delta:.3f} pt')
        check_editor(args, reports['ui'], path, ref if args.office else pdf)

    if args.office:
        path = args.output / 'table-tracking.pptx'
        fixture(path, 'Calibri', None, 1, tracking=True)
        ref = path.with_name(path.stem+'-office.pdf')
        native(path, ref)
        check_editor(args, reports['ui'], path, ref, tracking=True)


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    run(parse(__file__, __doc__, office=True))
