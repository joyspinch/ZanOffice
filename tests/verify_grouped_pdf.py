"""Compare the grouped report fixtures from smoke_report_designer.py --office with Zan PDF output."""
import argparse
from pathlib import Path
import runpy
from shutil import copyfile
import sys
import pymupdf

ROOT = Path(__file__).resolve().parents[1]


def verify(pdf, word, reports):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == (2 if word else 7), (pdf, len(doc))
        for index in ([1] if word else range(3, 7)):
            page = doc[index]
            text = ''.join(page.get_text().split())
            groups = reports['SUMMARY'][:-1]
            if not word:
                groups = groups[index - 3:index - 2]
            assert text.count('小计') == len(groups), text
            assert ''.join(reports['HEADER']) in text, text
            for region, sales, profit in groups:
                # Require details and subtotal together in reading order on this page.
                expected = '区域·' + region + ''.join(''.join(r) for r in reports['DETAIL'] if r[0] == region)
                expected += region + '·小计' + sales + profit
                assert expected in text, (expected, text)
            boxes = sorted((w[1], w[3]) for w in page.get_text('words') if w[4] in ('小计', '·小计'))
            assert len(boxes) == len(groups)
            assert all(b[0] > a[1] for a, b in zip(boxes, boxes[1:]))
    print('PASS', pdf.name, 'pagination, visible details and four matching subtotals')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('designer', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--worker', action='store_true', help=argparse.SUPPRESS)
    args = parser.parse_args()
    if not args.worker:
        isolated = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['run_isolated']
        sys.exit(isolated([sys.executable, '-I', '-X', 'utf8', '-u', __file__, *sys.argv[1:], '--worker']))
    base = args.designer.resolve()
    folder = args.output.resolve()
    folder.mkdir(parents=True)
    reports = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))
    for kind, ext in [('xlsx', 'docx'), ('zbit', 'pptx')]:
        src = base / kind / ('Office-grouped.' + ext)
        local = copyfile(src, folder / ('grouped-' + ext + '.' + ext))
        verify(src.with_suffix('.pdf'), ext == 'docx', reports)
        verify(reports['export'](args.exe.resolve(), local), ext == 'docx', reports)


if __name__ == '__main__':
    main()
