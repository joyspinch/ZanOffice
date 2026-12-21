"""Generate four report designs from one workbook and compare their native Office output."""
from pathlib import Path
import runpy
from shutil import copyfile
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

import pymupdf
from PIL import Image

TESTS = Path(__file__).resolve().parent
reports = runpy.run_path(str(TESTS / 'smoke_office_reports.py'))
native = runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native']
# Each entry specifies the chart, Word and slide headers, total, cover, and title size.
THEMES = [
    ('0D766E', '144252', '10685F', 'D2EDE7', '102E3A', 42),
    ('2256C4', '15376B', '15376B', 'CEDFFA', '15376B', 42),
    ('323232', 'E5E5E5', 'E5E5E5', 'EDEDED', 'FFFFFF', 36),
    ('B74B2C', '783121', '783121', 'F4D4BA', 'FFF5E7', 50),
]


def inspect(path, index):
    word = path.suffix == '.docx'
    accent, header, slide_header, total, cover, size = THEMES[index]
    with ZipFile(path) as z:
        reports['check_parts'](z)
        chart = ET.fromstring(z.read(('word' if word else 'ppt') + '/charts/chart1.xml'))
        series, = chart.findall('.//{*}barChart/{*}ser')
        assert series.find('{*}invertIfNegative').get('val') == '0'
        assert series.find('{*}spPr/{*}solidFill/{*}srgbClr').get('val') == accent
        assert [float(v.text) for v in series.findall('{*}val//{*}pt/{*}v')] == reports['VALUES']
        if word:
            root = ET.fromstring(z.read('word/document.xml'))
            w = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
            title = root.findall('{*}body/{*}p')[1]
            assert title.find('.//{*}sz').get(w+'val') == str(size)
            assert (title.find('{*}pPr/{*}jc') is not None and
                    title.find('{*}pPr/{*}jc').get(w+'val') == 'center') == (index == 2)
            table, = root.findall('.//{*}tbl')
            assert (table.find('.//{*}tblBorders/{*}insideH').get(w+'val') == 'single') == (index == 2)
        else:
            assert 'ppt/slides/slide4.xml' not in z.namelist()
            first = ET.fromstring(z.read('ppt/slides/slide1.xml'))
            assert first.find('.//{*}sp/{*}spPr/{*}solidFill/{*}srgbClr').get('val') == cover
            table, = ET.fromstring(z.read('ppt/slides/slide3.xml')).findall('.//{*}tbl')
            assert all(c.find('{*}tcPr').get('anchor') == 'ctr' for c in table.findall('.//{*}tc'))
        rows = table.findall('{*}tr')
        contents = [[''.join(c.itertext()) for c in row.findall('{*}tc')] for row in rows]
        assert contents == [reports['HEADER'], *reports['SUMMARY']], (path, contents)
        for row, expected in ((rows[0], header if word else slide_header), (rows[-1], total)):
            for cell in row.findall('{*}tc'):
                props = cell.find('{*}tcPr')
                color = (props.find('{*}shd').get(w+'fill') if word else
                         props.find('{*}solidFill/{*}srgbClr').get('val'))
                assert color == expected, (path, color, expected)


def check_pdf(pdf, index, word):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == (1 if word else 3), (pdf, len(doc))
        chart = doc[0 if word else 1]
        accent = bytes.fromhex(THEMES[index][0])
        if word and not pdf.stem.endswith('-office'):
            image, = chart.get_image_info(xrefs=True)
            pixels = pymupdf.Pixmap(doc, image['xref'])
            assert pixels.n == 3 and pixels.samples.count(accent) > 50000, pdf
        else:
            bars = [item[1] for d in chart.get_drawings() if d['fill'] and
                    all(abs(a*255-b) < 2 for a, b in zip(d['fill'], accent))
                    for item in d['items'] if item[0] == 're' and item[1].width > 12 and item[1].height > 20]
            assert len(bars) == 4, (pdf, bars)
            for bar, value in zip(sorted(bars, key=lambda b: b.x0), reports['VALUES'], strict=True):
                assert abs(bar.height / max(b.height for b in bars) - value / max(reports['VALUES'])) < .01
        page = doc[-1]
        text = page.get_text()
        amounts = [value for row in reports['SUMMARY'] for value in row[1:]]
        assert all(value in text for value in amounts), (pdf, text)
        drawings = page.get_drawings()
        for color in (THEMES[index][1 if word else 2], THEMES[index][3]):
            assert any(d['fill'] and d['rect'].width > 90 and d['rect'].height > 15 and
                       all(abs(a*255-b) < 2 for a, b in zip(d['fill'], bytes.fromhex(color)))
                       for d in drawings), (pdf, color)
        # A Word chart can contain the same amounts. The summary comes last on the page.
        boxes = [max(page.search_for(value), key=lambda b: b.y0) for value in amounts]
        for i, box in enumerate(boxes):
            assert page.rect.contains(box)
            if i % 2:
                assert boxes[i-1].x1 < box.x0 and abs(boxes[i-1].y0-box.y0) < 1
            if i >= 2:
                assert boxes[i-2].y1 < box.y0
        return boxes


def mixed_anchors(args, source, centered):
    # Leave bodyPr centered throughout. PowerPoint uses the cell attribute, defaulting to top.
    path = args.output / 'mixed-anchors.pptx'
    anchors = [None, 't', 'b', 'ctr', 'b', None]
    with ZipFile(source) as doc, ZipFile(path, 'w', ZIP_DEFLATED) as out:
        for part in doc.namelist():
            data = doc.read(part)
            if part == 'ppt/slides/slide3.xml':
                page = ET.fromstring(data)
                for row, anchor in zip(page.findall('.//{*}tbl/{*}tr'), anchors, strict=True):
                    for cell in row.findall('{*}tc'):
                        props = cell.find('{*}tcPr')
                        assert cell.find('{*}txBody/{*}bodyPr').get('anchor') == 'ctr'
                        if anchor is None:
                            del props.attrib['anchor']
                        else:
                            props.set('anchor', anchor)
                data = ET.tostring(page, encoding='utf-8', xml_declaration=True)
            out.writestr(part, data)
    boxes = check_pdf(reports['export'](args.exe, path), 0, False)
    for i, (box, original) in enumerate(zip(boxes, centered, strict=True)):
        anchor = anchors[1+i//2]
        shift = box.y1-original.y1
        assert (abs(shift) < .1 if anchor == 'ctr' else
                shift > 10 if anchor == 'b' else shift < -10), (i, shift)
    if args.office:
        ref = args.output / 'mixed-anchors-office.pdf'
        native(path, ref)
        expected = check_pdf(ref, 0, False)
        delta = max(abs(a.y1-b.y1) for a, b in zip(boxes, expected, strict=True))
        assert delta < .4, delta
        print(f'PASS mixed anchors, max bottom edge difference {delta:.3f} pt')


def run(args):
    args.output.mkdir(parents=True)
    source = copyfile(TESTS.parent / 'examples/Office-sales-source.xlsx', args.output / 'sales.xlsx')
    for index in range(len(THEMES)):
        for ext, x in [('docx', 960), ('pptx', 1310)]:
            path = args.output / f'theme-{index}-{ext}.{ext}'
            steps = reports['SELECT'] + reports['GRID_DESIGN'] + 'wait 900\nclick 1310 344\nwait 350\n'
            steps += 'click 950 279\nwait 280\n' * index
            if ext == 'docx':
                steps += f'redraw full\ndump pixels preview-{index}.raw 0 0 1920 1182\n'
            steps += f'click {x} 936\nwait 1400\n' + reports['REFRESH'] + 'wait 1500\n'
            reports['ui'](args.exe, source, path.stem, steps + reports['save'](path.name))
            if ext == 'docx':
                raw = args.output / f'preview-{index}.raw'
                image = Image.frombytes('RGB', (1920, 1182), raw.read_bytes()[24:], 'raw', 'BGRX')
                image.save(raw.with_suffix('.png'))
                pixels = image.crop((1060, 390, 1480, 480))
                colors = {color: count for count, color in pixels.getcolors(65536)}
                assert colors.get(tuple(bytes.fromhex(THEMES[index][1])), 0) > 5000
            inspect(path, index)
            boxes = check_pdf(reports['export'](args.exe, path), index, ext == 'docx')
            if args.office:
                ref = path.with_name(path.stem+'-office.pdf')
                native(path, ref)
                expected = check_pdf(ref, index, ext == 'docx')
                delta = max(abs(a.y1-b.y1) for a, b in zip(boxes, expected, strict=True))
                assert delta < (1 if ext == 'docx' else .4), (path, delta)
                print(f'PASS {path.name} ten amounts, max bottom edge difference {delta:.3f} pt')
            print('PASS', path.name, 'theme, chart and summary after refresh')
            if index == 0 and ext == 'pptx':
                mixed_anchors(args, path, boxes)


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    run(parse(__file__, __doc__, office=True))
