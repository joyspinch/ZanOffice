"""Native XLSX to Word and PowerPoint reports, 1920 x 1182 at 150% DPI."""
import argparse
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import runpy
from shutil import copyfile
from types import SimpleNamespace
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
ai = runpy.run_path(str(ROOT / 'tests/smoke_office_ai.py'))
launch = ai['launch']
WORD_REPORT = 976
PPT_REPORT = 1084
GRID_DESIGN = 'click 860 75\n'
BITABLE_DESIGN = 'click 1185 75\n'
REFRESH = 'click 1080 75\n'
SELECT = 'keydown 65 1\nkeyup 65 1\nwait 650\n'


def save(name):
    # Type in the same input batch as Select All. Another test opening an Office
    # window in between can move focus and collapse the custom picker's selection.
    return ('keydown 83 3\nkeyup 83 3\nwait 1200\nredraw full\nwait 350\nkeydown 65 1\nkeyup 65 1\n' +
            f'type {name}\nwait 450\nkeydown 13 0\nkeyup 13 0\nwait 2100\n')


def ui(exe, source, name, steps):
    folder = source.parent
    script = folder / (name + '.txt')
    script.write_text('wait 1400\nredraw full\n' + steps + 'quit\n', encoding='ascii')
    before = source.read_bytes()
    launch(exe, [source], SimpleNamespace(requests=[], server_port=1), name, folder, script, cwd=folder)
    assert before == source.read_bytes()


def generate(exe, folder, ext, x):
    folder.mkdir()
    source = folder / 'Office-sales-source.xlsx'
    copyfile(ROOT / 'examples' / source.name, source)
    report = folder / ('Office-sales.' + ext)
    ui(exe, source, 'create', SELECT + 'dump pixels selection.raw 0 0 1920 1182\n' +
       f'click {x} 75\nwait 1400\nredraw full\ndump pixels report.raw 0 0 1920 1182\n' + save(report.name))
    assert report.is_file(), report
    return report


def export(exe, path):
    pdf = path.with_suffix('.pdf')
    before = pdf.stat().st_mtime_ns if pdf.exists() else None
    ui(exe, path, 'export-' + path.stem, ai['PDF_CLICK'] + 'wait 850\nkeydown 13 0\nkeyup 13 0\nwait 2300\n')
    assert pdf.is_file() and pdf.stat().st_mtime_ns != before and pdf.stat().st_size > 0, pdf
    return pdf


VALUES = [42250.70, 18620.15, 26999.75, 20580.00]
GROUPS = ['华东', '华北', '华南', '西南']


def check_chart(chart):
    assert not chart.ChartData.IsLinked
    series = chart.SeriesCollection(1)
    assert list(series.Values) == VALUES, series.Values
    assert list(series.XValues) == GROUPS, series.XValues


def office(path, edit):
    """Use only our test files. Edit the summary header in a separate copy."""
    from win32com.client import DispatchEx
    dest = path.with_name('Revised' + path.suffix)
    expected = '区域' if edit else '销售区域'
    if path.suffix == '.docx':
        app = DispatchEx('Word.Application')
        try:
            doc = app.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False,
                                     Visible=False, ConfirmConversions=False)
            try:
                assert doc.Tables.Count == 2 and doc.InlineShapes.Count == 1
                check_chart(doc.InlineShapes(1).Chart)
                assert doc.Tables(1).Rows(1).HeadingFormat
                assert doc.Tables(2).Rows.Count == 9
                assert doc.ComputeStatistics(2) == 2
                header = doc.Tables(1).Cell(1, 1).Range
                assert header.Text.rstrip('\r\x07') == expected, header.Text
                if edit:
                    doc.ExportAsFixedFormat(str(path.parent / 'word.pdf'), 17)
                    header.Text = '销售区域'
                    doc.SaveAs2(str(dest), 16, AddToRecentFiles=False)
                print('PASS Word', app.Version, path.name, expected)
            finally:
                doc.Close(False)
        finally:
            app.Quit(0)
    else:
        app = DispatchEx('PowerPoint.Application')
        try:
            deck = app.Presentations.Open(str(path), ReadOnly=True, WithWindow=False)
            try:
                assert deck.Slides.Count == 5
                chart, = [shape.Chart for shape in deck.Slides(2).Shapes if shape.HasChart]
                check_chart(chart)
                table, = [shape.Table for shape in deck.Slides(3).Shapes if shape.HasTable]
                assert table.Rows.Count == 6 and table.Columns.Count == 3
                header = table.Cell(1, 1).Shape.TextFrame.TextRange
                assert header.Text == expected, header.Text
                if edit:
                    deck.SaveAs(str(path.parent / 'powerpoint.pdf'), 32)
                    header.Text = '销售区域'
                    deck.SaveAs(str(dest), 24)
                print('PASS PowerPoint', app.Version, path.name, expected)
            finally:
                deck.Close()
        finally:
            if app.Presentations.Count == 0:
                app.Quit()
    return dest


HEADER = ['区域', '净销售额', '毛利额']
SUMMARY = [['华东', '42,250.70', '8,700.50'], ['华北', '18,620.15', '4,100.50'],
           ['华南', '26,999.75', '6,287.50'], ['西南', '20,580.00', '4,800.00'],
           ['合计', '108,450.60', '23,888.50']]
DETAIL = [['华东', '31,250.65', '7,100.25'], ['华北', '18,620.15', '4,100.50'],
          ['华南', '27,100.00', '6,300.00'], ['西南', '12,480.00', '3,000.00'],
          ['华东', '11,000.05', '1,600.25'], ['华南', '-100.25', '-12.50'],
          ['华北', '0.00', '0.00'], ['西南', '8,100.00', '1,800.00']]


def check_parts(z):
    assert z.testzip() is None
    for name in z.namelist():
        if name.endswith(('.xml', '.rels')):
            xml = z.read(name).decode('utf-8')
            assert not any(x in xml for x in ('内部备注', '门店甲', '不公开', '隐藏行', 'TargetMode="External"')), name


def check_report(path):
    word = path.suffix == '.docx'
    base = 'word' if word else 'ppt'
    with ZipFile(path) as z:
        check_parts(z)
        chart = ET.fromstring(z.read(base + '/charts/chart1.xml'))
        bar = chart.find('.//{*}barChart')
        assert bar.find('{*}varyColors').get('val') == '0'
        labels = bar.find('{*}ser/{*}dLbls')
        assert labels.find('{*}numFmt').get('formatCode') == '#,##0.00'
        for field in ('showLegendKey', 'showVal', 'showCatName', 'showSerName', 'showPercent', 'showBubbleSize'):
            assert labels.find('{*}' + field).get('val') == ('1' if field == 'showVal' else '0'), field
        assert [p.text for p in bar.findall('.//{*}cat//{*}pt/{*}v')] == GROUPS
        assert [float(p.text) for p in bar.findall('.//{*}val//{*}pt/{*}v')] == VALUES
        with ZipFile(BytesIO(z.read(base + '/embeddings/ZanChartData1.xlsx'))) as book:
            check_parts(book)
            sheet = ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
            labels = ET.fromstring(book.read('xl/sharedStrings.xml'))
            assert [p.text for p in labels.findall('.//{*}t')] == ['净销售额'] + GROUPS
            assert len(sheet.findall('.//{*}c')) == 9
            assert [float(sheet.find(f'.//{{*}}c[@r="B{i}"]/{{*}}v').text) for i in range(2, 6)] == VALUES
        if word:
            tables = ET.fromstring(z.read('word/document.xml')).findall('.//{*}tbl')
            assert all(t.find('./{*}tr/{*}trPr/{*}tblHeader') is not None for t in tables)
        else:
            tables = [ET.fromstring(z.read(f'ppt/slides/slide{i}.xml')).find('.//{*}tbl') for i in range(3, 6)]
        rows = [[[''.join(c.itertext()) for c in row.findall('{*}tc')] for row in t.findall('{*}tr')] for t in tables]
        assert rows[0] == [HEADER] + SUMMARY, rows[0]
        for table in rows[1:]:
            assert table[0] == HEADER and len(table) == (9 if word else 5), table
        assert [r for t in rows[1:] for r in t[1:]] == DETAIL, rows
    print('PASS', path.name, '8 visible records, native tables, 4 groups, exact totals, embedded workbook')


def check_pdf(path, word, revised):
    import pymupdf
    with pymupdf.open(path) as pages:
        assert len(pages) == (2 if word else 5)
        summary = pages[0 if word else 2].get_text()
        assert ('销售区域' in summary) == revised, summary
        if not word and not revised and path.name == 'Office-sales.pdf':
            chart = pages[1]
            lines = chart.get_text().splitlines()
            for label in ['净销售额', '0.00', '10,000.00', *GROUPS, *(f'{v:,.2f}' for v in VALUES)]:
                assert label in lines, (label, lines)
            assert not chart.get_images(), 'expected selectable text and vector bars'
            bars = sorted((d['rect'] for d in chart.get_drawings()
                           if d['fill'] and 30 < d['rect'].width < 150 and d['rect'].height > 40),
                          key=lambda r: r.x0)
            assert len(bars) == len(VALUES), bars
            for rect, value in zip(bars, VALUES):
                label, = chart.search_for(f'{value:,.2f}')
                assert label.y1 < rect.y0 and abs(label.x0 + label.x1 - rect.x0 - rect.x1) < 3, (rect, label)
            print('PASS selectable axis, legend and four currency labels above vector bars')
        assert all(s in summary for row in SUMMARY for s in row)
        detail = ''.join(p.get_text() for p in list(pages)[1 if word else 3:])
        assert all(s in detail for row in DETAIL for s in row), detail
        assert '不公开' not in summary + detail and '内部备注' not in summary + detail
    print('PASS', path.name, 'summary and visible detail')


def check_excel(source):
    from win32com.client import DispatchEx
    excel = DispatchEx('Excel.Application')
    try:
        book = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True, AddToMru=False)
        try:
            sheet = book.Worksheets(1)
            assert sheet.Rows(5).Hidden and sheet.Columns(3).Hidden
            assert sheet.Range('D10').HasFormula and sheet.Range('D10').Value == 1800
            assert round(excel.WorksheetFunction.Subtotal(109, sheet.Range('B2:B10')), 2) == 108450.60
            assert round(excel.WorksheetFunction.Subtotal(109, sheet.Range('D2:D10')), 2) == 23888.50
            print('PASS Excel', excel.Version, 'formula, hidden row and column, visible totals')
        finally:
            book.Close(False)
    finally:
        excel.Quit()


def rejected(exe, folder):
    # The current tab must still be the spreadsheet on both paths. Compare the tab strip
    # and the selected cells outside the toast. The area containing the warning must change.
    folder.mkdir()
    for case, part, old, new, button in [
        ('subtotal', 'xl/sharedStrings.xml', '华北', '合计', WORD_REPORT),
        ('precision', 'xl/worksheets/sheet1.xml', '31250.65', '0.0000001', PPT_REPORT),
    ]:
        source = folder / (case + '.xlsx')
        with ZipFile(ROOT / 'examples/Office-sales-source.xlsx') as original, ZipFile(source, 'w') as book:
            for name in original.namelist():
                data = original.read(name)
                if name == part:
                    assert data.count(old.encode()) == 1
                    data = data.replace(old.encode(), new.encode())
                book.writestr(name, data)
        ui(exe, source, case, SELECT + 'dump pixels before.raw 0 0 800 810\n' +
           f'click {button} 75\nwait 800\nredraw full\ndump pixels after.raw 0 0 800 810\n')
        before, after = [(folder / (s + '.raw')).read_bytes()[24:] for s in ('before', 'after')]
        assert len(before) == len(after) == 800 * 810 * 4
        assert before[800 * 4 * 48:800 * 4 * 98] == after[800 * 4 * 48:800 * 4 * 98]
        assert before[800 * 4 * 362:] == after[800 * 4 * 362:]
        assert before[800 * 4 * 110:800 * 4 * 190] != after[800 * 4 * 110:800 * 4 * 190]
        print('PASS rejected', case, 'without changing tabs, selection or source')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--office', action='store_true')
    args = parser.parse_args()
    directory = args.output.resolve()
    directory.mkdir(parents=True)
    exe = args.exe.resolve()
    if args.office:
        check_excel(ROOT / 'examples/Office-sales-source.xlsx')
    for ext, x in [('docx', WORD_REPORT), ('pptx', PPT_REPORT)]:
        path = generate(exe, directory / ext, ext, x)
        check_report(path)
        check_pdf(export(exe, path), ext == 'docx', False)
        if args.office:
            revised = office(path, True)
            check_pdf(path.parent / ('word.pdf' if ext == 'docx' else 'powerpoint.pdf'), ext == 'docx', False)
            # An external editor updates the document without rewriting Zan's sidecars.
            backup = revised.with_suffix(revised.suffix + '.bak')
            checksum = revised.with_suffix(revised.suffix + '.sha256')
            copyfile(path, backup)
            digest = sha256(path.read_bytes()).hexdigest()
            assert sha256(revised.read_bytes()).hexdigest() != digest
            checksum.write_text(digest, encoding='ascii')
            check_pdf(export(exe, revised), ext == 'docx', True)
            returned = revised.with_name('Returned.' + ext)
            ui(exe, revised, 'return', save(returned.name))
            assert backup.read_bytes() == path.read_bytes() and checksum.read_text('ascii') == digest
            office(returned, False)
            print('PASS', revised.name, 'external edit preserved with stale digest and backup')
    rejected(exe, directory / 'invalid')


if __name__ == '__main__':
    main()
