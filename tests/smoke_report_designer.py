"""Desktop report designer regression. 1920 x 1182, 150% DPI, synthetic data only."""
import argparse
import json
from http.server import ThreadingHTTPServer
from io import BytesIO
from pathlib import Path
import runpy
from shutil import copyfile
from threading import Thread
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
reports = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))
ai = runpy.run_path(str(ROOT / 'tests/smoke_office_ai.py'))
PROFIT = [8700.50, 4100.50, 6287.50, 4800.00]
DESIGN = 'wait 500\nclick 590 344\nclick 960 344\nclick 1310 344\nwait 600\n'
SHOT = 'redraw full\ndump pixels {}.raw 0 0 1920 1182\n'
SEND = 'keydown 13 1\nkeyup 13 1\nwait 1100\n'


def preview(directory, name):
    from PIL import Image
    target = directory / (name + '.raw')
    image = Image.frombytes('RGB', (1920, 1182), target.read_bytes()[24:], 'raw', 'BGRX')
    image.save(target.with_suffix('.png'))
    if name == 'design':
        # Count ink inside the two label gutters, away from the KPI and the amount table.
        # A clipped ChartView still paints the line, ticks and grid but fails the gutters.
        def ink(rect):
            return sum(n for n, rgb in image.crop(rect).getcolors(65536) if max(rgb) < 150)
        vertical = ink((453, 500, 520, 818))
        horizontal = ink((528, 798, 1005, 834))
        assert vertical > 450 and horizontal > 300, (directory, vertical, horizontal)
        assert ink((520, 508, 1000, 790)) > 750, 'missing line series'
        print('PASS report plot and both axis label gutters', vertical, horizontal)


def verify(path, values, total, sales, mode='合计', mixed=False):
    word = path.suffix == '.docx'
    base = 'word' if word else 'ppt'
    with ZipFile(path) as z:
        reports['check_parts'](z)
        chart = ET.fromstring(z.read(base + '/charts/chart1.xml'))
        line = chart.find('.//{*}lineChart')
        assert line is not None
        assert [p.text for p in line.findall('.//{*}cat//{*}pt/{*}v')] == reports['GROUPS']
        assert [float(p.text) for p in line.findall('.//{*}val//{*}pt/{*}v')] == values
        with ZipFile(BytesIO(z.read(base + '/embeddings/ZanChartData1.xlsx'))) as book:
            reports['check_parts'](book)
            labels = ET.fromstring(book.read('xl/sharedStrings.xml'))
            series = '毛利额' if mode == '合计' else '毛利额 · ' + mode
            assert [p.text for p in labels.findall('.//{*}t')] == [series] + reports['GROUPS']
            sheet = ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
            assert [float(sheet.find(f'.//{{*}}c[@r="B{i}"]/{{*}}v').text) for i in range(2, 6)] == values
        if not word:
            assert 'ppt/slides/slide4.xml' not in z.namelist()
            assert total in z.read('ppt/slides/slide2.xml').decode()
        document = ET.fromstring(z.read('word/document.xml' if word else 'ppt/slides/slide3.xml'))
        table, = document.findall('.//{*}tbl')
        assert len(table.findall('{*}tr')) == 6
        if mixed:
            headers = [''.join(c.itertext()) for c in table.findall('{*}tr')[0].findall('{*}tc')]
            assert headers == ['区域', '净销售额 · 合计', '毛利额 · 平均值'], headers
        assert [''.join(c.itertext()) for c in table.findall('{*}tr')[-1].findall('{*}tc')] == ['汇总' if mixed else mode, sales, total]
        for name in z.namelist():
            if name.endswith('.xml'):
                xml = z.read(name).decode()
                assert all(token not in xml for token in ['待审核区', '内部成本', '明细记录', '999999.00'])
    print('PASS', path.name, 'line series, embedded workbook, summary only, totals', sales, total)


def verify_grouped(path):
    word = path.suffix == '.docx'
    with ZipFile(path) as z:
        reports['check_parts'](z)
        if word:
            doc = ET.fromstring(z.read('word/document.xml'))
            summary, detail = doc.findall('.//{*}tbl')
            tables = [detail]
        else:
            assert 'ppt/slides/slide8.xml' not in z.namelist()
            slides = [ET.fromstring(z.read(f'ppt/slides/slide{i}.xml')) for i in range(3, 8)]
            summary, *tables = [slide.find('.//{*}tbl') for slide in slides]
        def rows(table):
            return [[''.join(c.itertext()) for c in r.findall('{*}tc')] for r in table.findall('{*}tr')]
        assert rows(summary)[1:] == reports['SUMMARY']
        expected = []
        for region, sales, profit in reports['SUMMARY'][:-1]:
            expected.append(['区域  ·  ' + region])
            expected.extend(row for row in reports['DETAIL'] if row[0] == region)
            expected.append([region + ' · 小计', sales, profit])
        actual = []
        for table in tables:
            contents = rows(table)
            assert contents[0] == reports['HEADER'] and not contents[1][0].endswith('小计')
            assert contents[-1][0].endswith('小计')
            assert contents[1][0].startswith('区域  ·  ')
            actual.extend([r[0]] if r[0].startswith('区域  ·  ') and not any(r[1:]) else r for r in contents[1:])
        assert actual == expected, actual
        if word:
            for i, row in enumerate(detail.findall('{*}tr')[1:]):
                if i % 4 == 0:
                    assert row.find('.//{*}gridSpan') is not None
                if i % 4 in (0, 2):
                    assert row.find('.//{*}keepNext') is not None
    print('PASS', path.name, 'four subtotals, eight visible records, repeated headers, unchanged overall totals')


def native(path, values=PROFIT, grouped=False):
    from win32com.client import DispatchEx
    word = path.suffix == '.docx'
    app = DispatchEx('Word.Application' if word else 'PowerPoint.Application')
    try:
        if word:
            doc = app.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False, Visible=False)
        else:
            doc = app.Presentations.Open(str(path), ReadOnly=True, WithWindow=False)
        try:
            if word:
                assert doc.Tables.Count == (2 if grouped else 1) and doc.ComputeStatistics(2) == (2 if grouped else 1)
                chart = doc.InlineShapes(1).Chart
                doc.ExportAsFixedFormat(str(path.with_suffix('.pdf')), 17)
            else:
                assert doc.Slides.Count == (7 if grouped else 3)
                chart, = [s.Chart for s in doc.Slides(2).Shapes if s.HasChart]
                doc.SaveAs(str(path.with_suffix('.pdf')), 32)
            assert not chart.ChartData.IsLinked
            assert list(chart.SeriesCollection(1).Values) == values
            print('PASS', app.Name, app.Version, path.name, 'native series')
        finally:
            if word:
                doc.Close(False)
            else:
                doc.Close()
    finally:
        if word:
            app.Quit(0)
        elif app.Presentations.Count == 0:
            app.Quit()


def run(exe, folder, server, kind, office):
    folder.mkdir()
    grid = kind == 'xlsx'
    source = folder / ('Office-sales-source.' + kind)
    copyfile(ROOT / 'examples' / source.name, source)
    original = source.read_bytes()
    start = 'wait 1500\n' + (reports['SELECT'] + reports['GRID_DESIGN'] if grid else reports['BITABLE_DESIGN']) + DESIGN

    def drive(name, steps, expected=0):
        # An unsaved source in the refresh case must not restore into another test.
        case = folder / name
        case.mkdir()
        script = case / (name + '.txt')
        script.write_text(start + steps + 'quit\n', encoding='ascii')
        reports['launch'](exe, [source], server, name, case, script, cwd=folder)
        for shot in case.glob('*.raw'):
            copyfile(shot, folder / shot.name)
        assert original == source.read_bytes() and len(server.requests) == expected, name

    dest = folder / ('Office-profit.docx' if grid else 'Office-profit.pptx')
    drive('design', SHOT.format('design') + SEND + ('click 960 936\n' if grid else 'click 1310 936\n') +
          'wait 1400\n' + SHOT.format('result') + reports['save'](dest.name))
    preview(folder, 'design')
    preview(folder, 'result')
    verify(dest, PROFIT, '23,888.50', '108,450.60')
    if office:
        native(dest)
    if grid:
        # Change D2 then move to D3. Refresh must still use A1:D10 and preserve the first draft.
        drive('refresh', 'click 960 936\nwait 1100\nclick 234 75\nwait 550\nclick 620 437\nwait 300\ntype 1\nwait 350\n'
              'keydown 13 0\nkeyup 13 0\nwait 600\nclick 480 75\nwait 600\n' + reports['REFRESH'] + 'wait 1200\n' +
              reports['save']('refreshed.docx') + 'click 480 75\nwait 550\n' + reports['save']('original.docx'))
        verify(folder / 'refreshed.docx', [1601.25] + PROFIT[1:], '16,789.25', '108,450.60')
        verify(folder / 'original.docx', PROFIT, '23,888.50', '108,450.60')
    drive('cancel', 'click 590 936\nwait 600\nkeydown 27 0\nwait 300\n')
    drive('analyze', 'click 590 936\nwait 600\n' + SHOT.format('excerpt') + SEND, 1)
    preview(folder, 'excerpt')
    endpoint, payload = server.requests[0]
    assert endpoint == '/v1/chat/completions'
    content = payload['messages'][1]['content']
    sample = content.partition('以下为数据摘录\n')[2].strip()
    assert sample == '分类汇总 · 区域 | 毛利额\n' + '\n'.join(f'{r[0]} | {r[2]}' for r in reports['SUMMARY']), repr(sample)
    assert all(item not in content for item in ['内部成本', '净销售额', '待审核区', '7,100.25', '31,250.65', 'A1:D10', '隐藏行'])
    print('PASS', kind, 'no network on local design or cancel, confirmed request limited to one aggregate metric')

    grouped = folder / ('Office-grouped' + dest.suffix)
    drive('grouped', 'click 1310 344\nwait 350\n' + SHOT.format('grouped') +
          ('click 960 936\nwait 1400\n' + reports['REFRESH'] if grid else 'click 1310 936\n') +
          'wait 1400\n' + reports['save'](grouped.name))
    preview(folder, 'grouped')
    verify_grouped(grouped)
    if office:
        native(grouped, grouped=True)

    toggle = 'click 800 344\nwait 300\n'
    avg = [4350.25, 2050.25, 3143.75, 2400.0]
    mixed = folder / ('Office-mixed' + dest.suffix)
    single = 'click 1350 875\nwait 350\n'
    # Cycle the chart selection away and back. Neither metric should lose its aggregation.
    drive('mixed', single + 'click 590 344\nwait 300\n' * 2 + SHOT.format('mixed') +
          ('click 960 936\nwait 1400\n' + reports['REFRESH'] if grid else 'click 1310 936\n') +
          'wait 1400\n' + reports['save'](mixed.name))
    preview(folder, 'mixed')
    verify(mixed, avg, '2,986.06', '108,450.60', '平均值', mixed=True)
    if office:
        native(mixed, avg)
    average = folder / ('Office-average' + dest.suffix)
    drive('average', toggle + SHOT.format('average') +
          ('click 960 936\n' if grid else 'click 1310 936\n') + 'wait 1400\n' + reports['save'](average.name))
    preview(folder, 'average')
    verify(average, avg, '2,986.06', '13,556.33', '平均值')
    if office:
        native(average, avg)
    if grid:
        drive('maximum', toggle * 2 + 'click 960 936\nwait 1100\n' + reports['REFRESH'] + 'wait 1200\n' +
              reports['save']('maximum.docx'))
        verify(folder / 'maximum.docx', [7100.25, 4100.50, 6300, 3000], '7,100.25', '31,250.65', '最大值')
        drive('minimum', toggle * 3 + 'click 590 936\nwait 600\n' + SEND, 1)
        sample = server.requests[0][1]['messages'][1]['content'].partition('以下为数据摘录\n')[2].strip()
        assert sample == ('分类最小值 · 区域 | 毛利额\n华东 | 1,600.25\n华北 | 0.00\n'
                          '华南 | -12.50\n西南 | 1,800.00\n最小值 | -12.50'), repr(sample)
        print('PASS maximum refresh, minimum AI sample with zero and negative')
    else:
        # Three rows in the first group and one in the second. Include a negative half-cent.
        fixture = json.loads(original)
        rows = fixture['tables'][0]['records']
        rows[6]['cells']['fld_1'] = '华东'
        rows[2]['cells']['fld_3'] = -0.01
        source = folder / 'uneven.zbit'
        original = json.dumps(fixture, ensure_ascii=False).encode()
        source.write_bytes(original)
        drive('uneven', toggle + 'click 590 936\nwait 600\n' + SEND, 1)
        sample = server.requests[0][1]['messages'][1]['content'].partition('以下为数据摘录\n')[2].strip()
        assert sample == ('分类平均值 · 区域 | 毛利额\n华东 | 2,900.17\n华北 | 4,100.50\n'
                          '华南 | -6.26\n西南 | 2,400.00\n平均值 | 2,198.56'), repr(sample)
        print('PASS weighted mean and negative half-cent rounding')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--office', action='store_true')
    args = parser.parse_args()
    folder = args.output.resolve()
    folder.mkdir(parents=True)
    with ThreadingHTTPServer(('127.0.0.1', 0), ai['Responder']) as server:
        server.requests = []
        worker = Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            for kind in ['xlsx', 'zbit']:
                run(args.exe.resolve(), folder / kind, server, kind, args.office)
        finally:
            server.shutdown()
            worker.join()


if __name__ == '__main__':
    main()
