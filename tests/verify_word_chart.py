"""Optional Windows acceptance test for the generated handout. Requires pywin32, Word and Excel."""

import argparse
from pathlib import Path
import shutil
import tempfile
import time
import zipfile
import xml.etree.ElementTree as ET


SOURCE = Path(__file__).resolve().parents[1] / "examples/Office-chart-handout.docx"


def verify_document(word, path, expected, edit=False):
    doc = word.Documents.Open(str(path), ReadOnly=not edit, AddToRecentFiles=False,
                              Visible=False, ConfirmConversions=False)
    try:
        if doc.Tables.Count != 2 or doc.InlineShapes.Count != 1 or not doc.InlineShapes(1).HasChart:
            raise AssertionError("Expected a native chart and two editable tables")
        chart = doc.InlineShapes(1).Chart
        if chart.SeriesCollection().Count != 2 or chart.ChartData.IsLinked:
            raise AssertionError("Expected two series with an embedded data source")
        first = tuple(chart.SeriesCollection(1).Values)
        second = tuple(chart.SeriesCollection(2).Values)
        if first != (128, 142, 135, 168, 179, expected) or second != (120, 139, 140, 159, 182, 196):
            raise AssertionError(f"Unexpected series {first}, {second}")
        for index in (1, 2):
            if doc.Tables(index).Cell(7, 2).Range.Text.rstrip("\r\x07") != "204":
                raise AssertionError("A chart edit unexpectedly changed the document table")
        print(f"Word {word.Version} read {first} and {second}, both tables still contain 204")
        if edit:
            chart.ChartData.Activate()
            book = chart.ChartData.Workbook
            try:
                sheet = book.Worksheets(1)
                if sheet.Name != "Sheet1" or sheet.Range("B7").Value != expected:
                    raise AssertionError("Embedded workbook and chart cache disagree")
                sheet.Range("B7").Value = 246.25
                # Let Word consume the Excel change event while the workbook is still active.
                deadline = time.monotonic() + 12
                while tuple(chart.SeriesCollection(1).Values)[-1] != 246.25:
                    if time.monotonic() >= deadline:
                        raise AssertionError("Word did not refresh the series from Excel")
                    time.sleep(0.15)
                    chart.Refresh()
                print(f"Excel {book.Application.Version} updated Sheet1!B7 to 246.25")
            finally:
                book.Close(True)
            doc.Save()
    finally:
        doc.Close(False)


def verify_selection(word, path, cross_page):
    doc = word.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False,
                              Visible=False, ConfirmConversions=False)
    try:
        if (doc.ComputeStatistics(2) != 2 or doc.Tables.Count != 2 or doc.InlineShapes.Count != 1
                or not doc.InlineShapes(1).HasChart):
            raise AssertionError("Formatting changed the handout layout or drawings")
        if cross_page:
            second = doc.Tables(1).Range.End
            if doc.Range(0, 1).Font.Underline != 1 or doc.Range(second, second + 1).Font.Underline != 1:
                raise AssertionError("Word did not see the selection on both pages")
        else:
            title = [doc.Range(i, i + 1).Font.Italic for i in range(4)]
            start = doc.Paragraphs(2).Range.Start
            if (title != [0, 0, -1, -1] or doc.Range(start, start + 6).Font.Underline != 0
                    or doc.Range(start + 6, start + 10).Text != "客户服务"
                    or doc.Range(start + 6, start + 10).Font.Underline != 1
                    or doc.Range(start + 10, start + 12).Text != "月报"
                    or doc.Range(start + 10, start + 12).Font.Underline != 0
                    or doc.Paragraphs(3).Range.Characters(1).Font.Italic != -1):
                raise AssertionError("Word did not see the exact character ranges")
        for col in (2, 3):
            start = doc.Tables(1).Cell(2, col).Range.Start
            expected = 1 if col == 2 and not cross_page else 0
            if doc.Range(start, start + 3).Font.Underline != expected:
                raise AssertionError(f"Unexpected formatting in column {col}")
        print(f"PASS: Word {word.Version} read {path.name} with expected text ranges, tables and chart")
    finally:
        doc.Close(False)


def verify_table_size(word, path):
    doc = word.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False,
                              Visible=False, ConfirmConversions=False)
    try:
        if (doc.ComputeStatistics(2) != 2 or doc.Tables.Count != 2 or doc.InlineShapes.Count != 1
                or not doc.InlineShapes(1).HasChart):
            raise AssertionError("Table resize changed pagination or drawings")
        equal = (138.45, 138.4, 138.45)
        first, height = {"resized.docx": ((168.45, 108.4, 138.45), 51),
                         "precise.docx": ((180, 96.85, 138.45), 72),
                         "ribbon.docx": ((180, 96.85, 138.45), 0),
                         "balanced.docx": (equal, 0)}[path.name]
        for i, expected in enumerate((first, equal), start=1):
            table = doc.Tables(i)
            widths = [table.Cell(2, c).Width for c in (1, 2, 3)]
            if (any(abs(a - b) > 0.06 for a, b in zip(widths, expected))
                    or table.Rows(2).HeightRule != (1 if i == 1 and height else 0)
                    or (i == 1 and height and abs(table.Rows(2).Height - height) > 0.06)
                    or table.Cell(2, 2).Range.Text.rstrip("\r\x07") != "128"):
                raise AssertionError(f"Word table {i} changed size or content: {widths}")
        if path.name == "ribbon.docx":
            table = doc.Tables(1)
            # Word exposes RGB through a COLORREF (BGR) integer.
            colors = [table.Cell(2, c).Shading.BackgroundPatternColor for c in (2, 3)]
            if (colors != [0x99E6FF, 0xEEF6E6] or table.Cell(2, 2).VerticalAlignment != 3
                    or table.Rows(1).HeadingFormat != 0 or doc.Tables(2).Rows(1).HeadingFormat != -1):
                raise AssertionError(f"Word lost table ribbon formatting: {colors}")
            print(f"PASS: Word {word.Version} read both fills, bottom alignment and independent repeating headers")
        print(f"PASS: Word {word.Version} read {path.name} with expected grids and row height ({height} pt, 0 = auto)")
    finally:
        doc.Close(False)


def main():
    import win32com.client

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--desktop-dir", type=Path, help="Check handouts from smoke_office_ai.py --fields --pdf-output")
    args = parser.parse_args()
    source = args.desktop_dir / "edited.docx" if args.desktop_dir else SOURCE
    # Only exercise the synthetic example, on a disposable copy, without following external links.
    files = [source]
    if args.desktop_dir:
        files.extend(args.desktop_dir / name for name in ("inserted.docx", "selected.docx", "cross-page.docx", "resized.docx",
                                                         "precise.docx", "balanced.docx", "ribbon.docx"))
    for item in files:
        with zipfile.ZipFile(item) as bundle:
            for name in bundle.namelist():
                if name.endswith(".rels") and any(r.get("TargetMode") == "External" for r in ET.fromstring(bundle.read(name))):
                    raise AssertionError("Unexpected external relationship in example")
    with tempfile.TemporaryDirectory() as temp:
        path = Path(temp) / SOURCE.name
        shutil.copyfile(source, path)
        word = win32com.client.DispatchEx("Word.Application")
        try:
            word.Visible = False
            word.DisplayAlerts = 0
            word.AutomationSecurity = 3
            verify_document(word, path, 231.75 if args.desktop_dir else 204, edit=True)
            verify_document(word, path, 246.25)
            if args.desktop_dir:
                for item in files[2:]:
                    copy = Path(temp) / item.name
                    shutil.copyfile(item, copy)
                    if item.name in ("resized.docx", "precise.docx", "balanced.docx", "ribbon.docx"):
                        verify_table_size(word, copy)
                    else:
                        verify_selection(word, copy, item.name == "cross-page.docx")
                second = Path(temp) / "inserted.docx"
                shutil.copyfile(args.desktop_dir / second.name, second)
                doc = word.Documents.Open(str(second), ReadOnly=True, AddToRecentFiles=False, Visible=False)
                try:
                    if doc.InlineShapes.Count != 2 or not all(doc.InlineShapes(i).HasChart for i in (1, 2)):
                        raise AssertionError("Word cannot read both inline charts")
                    values = [tuple(doc.InlineShapes(i).Chart.SeriesCollection(1).Values) for i in (1, 2)]
                    if values != [(42, 68, 55, 84), (128, 142, 135, 168, 179, 231.75)]:
                        raise AssertionError(f"Unexpected values after inserting a second chart {values}")
                    print("Word read both independent charts", values)
                finally:
                    doc.Close(False)
        finally:
            word.Quit(False)
    print("PASS: native Word chart data edited in Excel, saved and reopened")


if __name__ == "__main__":
    main()
