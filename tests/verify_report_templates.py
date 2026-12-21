"""Report template UI regression across separate desktop processes. 1920x1182, 150%."""
import argparse
import json
from pathlib import Path
from shutil import copyfile
import runpy
import sys
from http.server import ThreadingHTTPServer
from threading import Thread
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
designer = runpy.run_path(str(ROOT / 'tests/smoke_report_designer.py'))
reports = designer['reports']


def click(x, y):
    return f'click {x} {y}\nwait 280\n'


OPEN = click(1320, 279)
LOAD = click(1100, 343)
APPLY = click(1220, 936)
SAVE = click(1320, 343)
DELETE = click(1430, 343)
SHOT = designer['SHOT']


def run(exe, folder, server):
    folder.mkdir(parents=True)
    def drive(source, case, steps, requests=0):
        before = source.read_bytes()
        start = reports['SELECT'] + reports['GRID_DESIGN'] if source.suffix == '.xlsx' else reports['BITABLE_DESIGN']
        script = folder / (case + '.txt')
        script.write_text('wait 1550\n' + start + 'wait 880\n' + steps + 'wait 300\nquit\n', encoding='ascii')
        reports['launch'](exe, [source], server, case, folder, script, cwd=folder)
        assert source.read_bytes() == before and len(server.requests) == requests, case
        for shot in folder.glob('*.raw'):
            if not shot.with_suffix('.png').exists():
                designer['preview'](folder, shot.stem)

    book = copyfile(ROOT / 'examples/Office-sales-source.xlsx', folder / 'source.xlsx')
    config = folder / 'data/report-templates.json'
    setup = designer['DESIGN'] + click(1350, 875) + click(950, 279) + OPEN
    # Exchange metric positions, remove sales, keep the selected profit metric and average.
    edit = click(650, 530) + click(1170, 588) + click(600, 763)
    drive(book, 'save', setup + SHOT.format('fields') + edit + click(620, 343) + 'type Margin\nwait 350\n' + SAVE + SHOT.format('saved'))
    first = config.read_bytes()
    assert json.loads(first) == {'version': 1, 'templates': [{'name': 'Margin', 'category': '区域', 'chart': 1,
        'metric': 0, 'layout': 0, 'theme': 1, 'measures': [{'heading': '毛利额', 'mode': 1}]}]}, first
    print('PASS named template stores one metric, no source paths, records or hidden fields')
    source = json.loads((ROOT / 'examples/Office-sales-source.zbit').read_bytes())
    table = source['tables'][0]
    fields = table['fields']
    table['fields'] = [fields[i] for i in (1, 3, 0, 4, 2)]
    view = folder / 'reordered.zbit'
    view.write_text(json.dumps(source, ensure_ascii=False), encoding='utf8')
    drive(view, 'reopen', LOAD + SHOT.format('loaded') + APPLY + SHOT.format('applied') + click(1310, 936) +
          'wait 1300\n' + reports['REFRESH'] + 'wait 1580\n' + reports['save']('mapped.pptx'))
    with ZipFile(folder / 'mapped.pptx') as z:
        reports['check_parts'](z)
        assert 'ppt/slides/slide4.xml' not in z.namelist()
        chart = ET.fromstring(z.read('ppt/charts/chart1.xml'))
        assert [float(v.text) for v in chart.findall('.//{*}lineChart//{*}val//{*}pt/{*}v')] == [4350.25, 2050.25, 3143.75, 2400]
        xml = ET.fromstring(z.read('ppt/slides/slide3.xml'))
        assert xml.find('.//{*}tcPr/{*}solidFill/{*}srgbClr').get('val') == '15376B'
        assert chart.find('.//{*}lineChart/{*}ser/{*}spPr/{*}ln/{*}solidFill/{*}srgbClr').get('val') == '2256C4'
        assert [''.join(c.itertext()) for c in xml.findall('.//{*}tr')[-1].findall('{*}tc')] == ['平均值', '2,986.06']
        assert all(token not in z.read(part).decode() for part in z.namelist() if part.endswith('.xml')
                   for token in ['净销售额', '内部成本', '待审核区', '999999'])
    print('PASS Excel to reordered Bitable, native PowerPoint chart, refresh and exclusions')
    drive(view, 'analysis', LOAD + APPLY + click(590, 936) + 'wait 400\n' + designer['SEND'], 1)
    content = server.requests[0][1]['messages'][1]['content']
    assert '平均值 | 2,986.06' in content and '净销售额' not in content and '内部成本' not in content
    table['views'][0]['hiddenFieldIds'].append('fld_3')
    view.write_text(json.dumps(source, ensure_ascii=False), encoding='utf8')
    drive(view, 'hidden', LOAD + APPLY + SHOT.format('hidden') + click(590, 936) + designer['SEND'])
    assert config.read_bytes() == first
    # Numeric first, category beyond the first five fields. A second template uses
    # the new field names. A failed match must stay in mapping until explicitly fixed.
    from openpyxl import Workbook
    wide = folder / 'wide.xlsx'
    wb = Workbook()
    sheet = wb.active
    sheet.append(['记录号', '部门', '渠道', '经办人', '成本', '片区', '利润', '备注'])
    for i, value in enumerate([12.5, 0, -3.5]):
        sheet.append([i + 1, '甲', '线上', '员工', 999999, '北区' if i < 2 else '南区', value, '不共享'])
    wb.save(wide)
    wb.close()
    drive(wide, 'manual', LOAD + APPLY + SHOT.format('mismatch') + click(1410, 763) +
          click(1100, 470) + click(1100, 530) + SHOT.format('manual') + APPLY +
          click(960, 936) + 'wait 1300\n' + reports['save']('manual.docx'))
    with ZipFile(folder / 'manual.docx') as z:
        reports['check_parts'](z)
        doc = ET.fromstring(z.read('word/document.xml'))
        assert doc.find('.//{*}tcPr/{*}shd').get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}fill') == '15376B'
        chart = ET.fromstring(z.read('word/charts/chart1.xml'))
        assert chart.find('.//{*}lineChart/{*}ser/{*}spPr/{*}ln/{*}solidFill/{*}srgbClr').get('val') == '2256C4'
        assert [[''.join(c.itertext()) for c in r.findall('{*}tc')] for r in doc.findall('.//{*}tr')] == [
            ['片区', '利润'], ['北区', '6.25'], ['南区', '-3.50'], ['平均值', '3.00']]
        assert all(token not in z.read(part).decode() for part in z.namelist() if part.endswith('.xml')
                   for token in ['不共享', '999999', '员工', '记录号', '毛利额', '内部成本'])
    assert config.read_bytes() == first
    print('PASS wide XLSX, mismatched names, manual remap across pages, omitted text and amounts, mean with negative and zero')
    drive(book, 'cancel', OPEN + LOAD + DELETE + click(600, 936) + OPEN + SAVE + SHOT.format('cancelled'))
    assert config.read_bytes() == first
    drive(book, 'delete', OPEN + LOAD + DELETE * 2)
    assert json.loads(config.read_bytes()) == {'version': 1, 'templates': []}
    print('PASS confirmed AI sample, hidden field refusal, cancel and explicit delete')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--worker', action='store_true')
    args = parser.parse_args()
    if not args.worker:
        isolated = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['run_isolated']
        sys.exit(isolated([sys.executable, '-I', '-X', 'utf8', '-u', __file__, *sys.argv[1:], '--worker']))
    with ThreadingHTTPServer(('127.0.0.1', 0), designer['ai']['Responder']) as server:
        server.requests = []
        worker = Thread(target=server.serve_forever, daemon=True)
        worker.start()
        try:
            run(args.exe.resolve(), args.output.resolve(), server)
        finally:
            server.shutdown()
            worker.join()


if __name__ == '__main__':
    main()
