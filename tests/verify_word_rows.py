"""Check 54 table rows against Word's PDF, 1920 x 1182 at 150% DPI."""
from pathlib import Path
import runpy
from zipfile import ZipFile
import pymupdf

ROOT = Path(__file__).resolve().parents[1]
RULES = [('exact', 720), ('atLeast', 720), ('auto', 720), ('atLeast', 240), ('exact', 720), ('exact', 720)]


def paragraph(text):
    return ('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>'
            '<w:r><w:rPr><w:rFonts w:ascii="Arial"/><w:sz w:val="20"/></w:rPr>'
            f'<w:t>{text}</w:t></w:r></w:p>')


def table(top, bottom, mixed=False):
    rows = []
    for index, (rule, height) in enumerate(RULES):
        shade = 'DDEEFF' if index % 2 else 'FFDDCC'
        cells = ''
        for col in range(2 if mixed else 1):
            width = 2500 if mixed else 5000
            margins = ''
            if mixed:
                upper, lower = (40, bottom) if col else (top, 60)
                margins = (f'<w:tcMar><w:top w:w="{upper}" w:type="dxa"/>'
                           f'<w:bottom w:w="{lower}" w:type="dxa"/></w:tcMar>')
            cells += (f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>'
                      f'<w:shd w:fill="{shade}"/>{margins}</w:tcPr>' + paragraph(f'C{col}_{top}_{index}') + '</w:tc>')
        rows.append(f'<w:tr><w:trPr><w:trHeight w:val="{height}" w:hRule="{rule}"/></w:trPr>{cells}</w:tr>')
    grid = '<w:gridCol w:w="2500"/>' * 2 if mixed else '<w:gridCol w:w="5000"/>'
    return ('<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblCellMar>'
            f'<w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/>'
            '</w:tblCellMar></w:tblPr><w:tblGrid>' + grid + '</w:tblGrid>' + ''.join(rows) + '</w:tbl>')


def fixture(path, symmetric, mixed=False):
    tables = ''.join(paragraph(f'start{p}') + table(p, p if symmetric else 60, mixed) for p in (0, 120, 200))
    with ZipFile(ROOT / 'examples/Office-sales.docx') as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                data = (data.decode().partition('<w:body>')[0] + '<w:body>' + tables + paragraph('end') +
                        '<w:sectPr><w:pgSz w:w="12240" w:h="18000"/>'
                        '<w:pgMar w:top="1000" w:bottom="1000" w:left="1000" w:right="1000"/>'
                        '</w:sectPr></w:body></w:document>')
            dest.writestr(part, data)


def heights(path):
    with pymupdf.open(path) as doc:
        assert len(doc) == 1, path
        # Word also paints text and padding backgrounds. Only full-width row fills count.
        rows = [d['rect'].height for d in doc[0].get_drawings()
                if d['fill'] and d['rect'].width > 249.7 and d['rect'].height > 11]
        assert len(rows) == 18, (path, rows)
        return rows


def check(args):
    from win32com.client import DispatchEx
    export = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))['export']
    args.output.mkdir(parents=True)
    word = DispatchEx('Word.Application')
    try:
        for name in ('symmetric', 'asymmetric', 'mixed'):
            path = args.output / (name + '.docx')
            reference = args.output / (name + '-word.pdf')
            fixture(path, name != 'asymmetric', name == 'mixed')
            doc = word.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False, Visible=False)
            try:
                doc.ExportAsFixedFormat(str(reference), 17)
            finally:
                doc.Close(False)
            pdf = export(args.exe, path)
            if name == 'mixed':
                # Word splits background fills when margins differ. Compare the shared text baselines.
                with pymupdf.open(pdf) as actual, pymupdf.open(reference) as expected:
                    def offsets(doc):
                        words = {w[4]: w[1] for w in doc[0].get_text('words')}
                        return [words[f'C{c}_{t}_{i}'] - words[f'start{t}']
                                for t in (0, 120, 200) for i in range(6) for c in range(2)]
                    a, b = offsets(actual), offsets(expected)
                    delta = max(abs(x - y) for x, y in zip(a, b))
                    assert delta < 0.2, (a, b)
                    print(f'PASS mixed cell margins, 36 positions, max error {delta:.3f} pt')
                continue
            actual, expected = heights(pdf), heights(reference)
            delta = max(abs(a - b) for a, b in zip(actual, expected))
            assert delta < 0.2, (actual, expected)
            print(f'PASS Word {word.Version}, {name}, 18 rows, max error {delta:.3f} pt')
    finally:
        word.Quit(0)


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    check(parse(__file__, __doc__))
