"""Create the paired exhibition templates from Home at 1920x1182 and 150% DPI."""
import argparse
from io import BytesIO
import re
import runpy
from pathlib import Path
from types import SimpleNamespace
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ai = runpy.run_path(str(Path(__file__).with_name('smoke_office_ai.py')))
launch = ai['launch']
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def check_report(path):
    with ZipFile(path) as z:
        doc = ET.fromstring(z.read('word/document.xml'))
        assert len(doc.findall('.//{*}drawing')) == 2
        assert len([p for p in z.namelist() if p.startswith('word/media/')]) == 2
        assert doc.find('.//{*}pageBreakBefore') is not None
        tables = doc.findall('.//{*}tbl')
        assert len(tables) == 3
        for table in tables:
            widths = [int(c.get(W + 'w')) for c in table.findall('./{*}tblGrid/{*}gridCol')]
            assert sum(widths) == 9600
            for row in table.findall('./{*}tr'):
                assert [int(c.get(W + 'w')) for c in row.findall('.//{*}tcW')] == widths
        rows = tables[1].findall('./{*}tr')
        assert len(rows) == 19 and rows[0].find('.//{*}tblHeader') is not None
        plan = []
        for i, row in enumerate(rows[1:]):
            time, count, staff, note = [''.join(c.itertext()) for c in row.findall('./{*}tc')]
            assert time == f'{9+i//2:02d}:{30*(i%2):02d}' and note
            assert int(staff.split()[0]) == (int(count) + 49) // 50
            plan.append(int(count))
        assert sum(plan) == 1200
        return [a + b for a, b in zip(plan[::2], plan[1::2])]


def check_deck(path, hourly):
    with ZipFile(path) as z:
        sources = {1: 'as08-14-2383', 2: 'as08-13-2329', 6: 'as08-14-2384'}
        for n in range(1, 7):
            slide = ET.fromstring(z.read(f'ppt/slides/slide{n}.xml'))
            assert slide.find('.//{*}t') is not None
            if n in sources:
                assert slide.find('.//{*}pic') is not None
                assert sources[n] in z.read(f'ppt/notesSlides/notesSlide{n}.xml').decode()
            if n == 4:
                assert slide.find('.//{*}chart') is not None
            if n == 5:
                assert len(slide.findall('.//{*}tbl/{*}tr/{*}tc')) == 16
            for xf in slide.findall('.//{*}xfrm'):
                off, ext = xf.find('{*}off'), xf.find('{*}ext')
                for axis, limit in [('x', 12192000), ('y', 6858000)]:
                    pos = int(off.get(axis))
                    assert 0 <= pos <= pos + int(ext.get('c' + axis)) <= limit
        chart = ET.fromstring(z.read('ppt/charts/chart1.xml'))
        line = chart.find('.//{*}lineChart')
        assert line.find('{*}varyColors').get('val') == '0'
        assert line.find('{*}smooth').get('val') == '0'
        assert line.find('{*}ser/{*}smooth').get('val') == '0'
        points = chart.findall('.//{*}lineChart/{*}ser/{*}val//{*}pt/{*}v')
        assert [float(pt.text) for pt in points] == hourly
        assert hourly[5] == max(hourly) == 260
        with ZipFile(BytesIO(z.read('ppt/embeddings/ZanChartData1.xlsx'))) as book:
            sheet = ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
            assert [float(sheet.find(f'.//{{*}}c[@r="B{i}"]/{{*}}v').text) for i in range(2, 11)] == hourly


def verify_office(directory, hourly):
    """Optional comparison using desktop Office on the newly generated files."""
    import pymupdf
    from win32com.client import DispatchEx

    word = DispatchEx('Word.Application')
    try:
        doc = word.Documents.Open(str(directory / 'Office-earthrise.docx'), ReadOnly=True,
                                  AddToRecentFiles=False, Visible=False, ConfirmConversions=False)
        try:
            assert doc.Tables.Count == 3 and doc.InlineShapes.Count == 2
            table = doc.Tables(2)
            assert table.Rows.Count == 19 and table.Rows(1).HeadingFormat
            widths = [round(table.Columns(i).Width, 2) for i in range(1, 5)]
            assert abs(sum(widths) - 480) < 1, widths
            assert doc.ComputeStatistics(2) == 3
            doc.ExportAsFixedFormat(str(directory / 'word.pdf'), 17)
            print('PASS: Word', word.Version, '3 pages, repeating header, columns (pt)', widths)
        finally:
            doc.Close(False)
    finally:
        word.Quit(0)

    expected = [f'{9+i//2:02d}:{30*(i%2):02d}' for i in range(18)]
    for pdf in ('docx.pdf', 'word.pdf'):
        with pymupdf.open(directory / pdf) as pages:
            for index, times in [(1, expected[:8]), (2, expected[8:])]:
                body = pages[index].get_text().partition('闭馆复盘')[0]
                assert body.count('入场时间') == 1, (pdf, index, body)
                actual = re.findall(r'\d{2}:\d{2}', body)
                assert times == actual, (pdf, index, actual)
    print('PASS: Word and Zan PDF repeat the header and split the 18 shifts at 13:00')

    ppt = DispatchEx('PowerPoint.Application')
    try:
        deck = ppt.Presentations.Open(str(directory / 'Office-earthrise.pptx'), ReadOnly=True, WithWindow=False)
        try:
            assert deck.Slides.Count == 6
            chart, = [s.Chart for s in deck.Slides(4).Shapes if s.HasChart]
            assert not chart.ChartData.IsLinked
            assert list(chart.SeriesCollection(1).Values) == hourly
            assert not chart.SeriesCollection(1).Smooth
            table, = [s.Table for s in deck.Slides(5).Shapes if s.HasTable]
            assert table.Rows.Count == table.Columns.Count == 4
            deck.SaveAs(str(directory / 'powerpoint.pdf'), 32)
            print('PASS: PowerPoint', ppt.Version, '6 slides, editable table and chart', hourly)
        finally:
            deck.Close()
    finally:
        if ppt.Presentations.Count == 0:
            ppt.Quit()


def create(exe, directory, ext, x):
    target = directory / ('Office-earthrise.' + ext)
    script = directory / (ext + '.txt')
    script.write_text(f'''wait 1300
dump pixels home.raw 0 0 1920 1182
click {x} 588
wait 1400
dump pixels {ext}.raw 0 0 1920 1182
keydown 83 3
keyup 83 3
wait 750
keydown 65 1
keyup 65 1
type {target.name}
wait 400
keydown 13 0
keyup 13 0
wait 1800
quit
''', encoding='ascii')
    launch(exe, [], SimpleNamespace(requests=[], server_port=1), ext, directory, script, cwd=directory)
    with ZipFile(target) as z:
        assert z.testzip() is None
    original = target.read_bytes()
    script = directory / ('export-' + ext + '.txt')
    script.write_text('wait 1200\n' + ai['PDF_CLICK'] + 'wait 750\nkeydown 13 0\nkeyup 13 0\nwait 2200\nquit\n', encoding='ascii')
    launch(exe, [target], SimpleNamespace(requests=[], server_port=1), ext, directory, script, cwd=directory)
    assert target.read_bytes() == original
    pdf = target.with_suffix('.pdf').rename(directory / (ext + '.pdf'))
    count = len(re.findall(rb'/Type\s*/Page\b', pdf.read_bytes()))
    assert count == (3 if ext == 'docx' else 6), (ext, count)
    print(ext, 'Zan PDF pages', count)
    return target


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--office', action='store_true', help='also check via Word and PowerPoint with pywin32')
    args = parser.parse_args()
    directory = args.output.resolve()
    directory.mkdir(parents=True)
    exe = args.exe.resolve()
    hourly = check_report(create(exe, directory, 'docx', 1350))
    check_deck(create(exe, directory, 'pptx', 1670), hourly)
    print('PASS: exhibition documents, table widths, shifts, slide bounds, photos, chart and embedded workbook')
    if args.office:
        verify_office(directory, hourly)


if __name__ == '__main__':
    main()
