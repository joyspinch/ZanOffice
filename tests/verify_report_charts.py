"""Exercise an Excel edit inside both report formats, then round-trip via Zan Office."""
import argparse
from pathlib import Path
import runpy
from shutil import copyfile
from time import monotonic, sleep

from pywintypes import com_error
from win32com.client import DispatchEx

reports = runpy.run_path(str(Path(__file__).with_name('smoke_office_reports.py')))


def wait_for(read):
    # Word and Excel can temporarily reject COM calls while activating the embedded sheet.
    until = monotonic() + 15
    while True:
        try:
            return read()
        except (AttributeError, com_error):
            if monotonic() >= until:
                raise
            sleep(0.3)


def workbook(chart, edit):
    expected = 42250.70 if edit else 43000.25
    assert not chart.ChartData.IsLinked
    assert list(chart.SeriesCollection(1).Values) == [expected, *reports['VALUES'][1:]]
    data = chart.ChartData
    data.Activate()
    book = wait_for(lambda: data.Workbook)
    try:
        sheet = wait_for(lambda: book.Worksheets(1))
        cell = wait_for(lambda: sheet.Range('B2'))
        assert wait_for(lambda: cell.Value) == expected
        if edit:
            cell.Value = 43000.25
            until = monotonic() + 15
            while wait_for(lambda: chart.SeriesCollection(1).Values[0]) != 43000.25:
                if monotonic() >= until:
                    raise AssertionError('Chart did not refresh from Excel')
                sleep(0.3)
                wait_for(chart.Refresh)
    finally:
        book.Close(edit)
    print('PASS', 'edited' if edit else 'reopened', 'embedded workbook and chart, B2 = 43000.25')


def verify(path, edit):
    word = path.suffix == '.docx'
    app = DispatchEx('Word.Application' if word else 'PowerPoint.Application')
    try:
        if word:
            doc = app.Documents.Open(str(path), ReadOnly=not edit, AddToRecentFiles=False,
                                     Visible=False, ConfirmConversions=False)
        else:
            doc = app.Presentations.Open(str(path), ReadOnly=not edit, WithWindow=False)
        try:
            if word:
                chart = doc.InlineShapes(1).Chart
                value = doc.Tables(1).Cell(2, 2).Range.Text.rstrip('\r\x07')
            else:
                chart, = [s.Chart for s in doc.Slides(2).Shapes if s.HasChart]
                grid, = [s.Table for s in doc.Slides(3).Shapes if s.HasTable]
                value = grid.Cell(2, 2).Shape.TextFrame.TextRange.Text
            assert value == '42,250.70', value
            print(path.name, 'independent summary cell', value)
            workbook(chart, edit)
            if edit:
                wait_for(lambda: doc.Save())
        finally:
            if word:
                wait_for(lambda: doc.Close(False))
            else:
                doc.Saved = True
                doc.Close()
    finally:
        if word:
            app.Quit(0)
        elif app.Presentations.Count == 0:
            app.Quit()


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--examples', type=Path, default=Path(__file__).resolve().parents[1] / 'examples')
    args = parser.parse_args()
    folder = args.output.resolve()
    folder.mkdir(parents=True)
    for ext in ['docx', 'pptx']:
        source = args.examples / ('Office-sales.' + ext)
        edited = folder / ('ExcelEdit.' + ext)
        returned = folder / ('ExcelReturned.' + ext)
        copyfile(source, edited)
        verify(edited, True)
        reports['ui'](args.exe.resolve(), edited, 'chart-' + ext, reports['save'](returned.name))
        verify(returned, False)


if __name__ == '__main__':
    main()
