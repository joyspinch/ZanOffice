"""Check merged labels, repeated headings and independent pagination across 12 parallel table rows."""
from pathlib import Path
import runpy
import pymupdf

TESTS = Path(__file__).resolve().parent
nested = runpy.run_path(str(TESTS / 'verify_word_nested.py'))


def positions(pdf):
    expected = []
    for group in range(12):
        for tag, count in [('A', 30), ('B', 26), ('C', 26)]:
            expected.extend(f'G{group:02}{tag}{i:02}' for i in range(1, count + 1))
            expected.extend(f'G{group:02}{tag}G{i:02}' for i in range(1, count + 1, 2))
        expected.extend(f'G{group:02}{label}' for label in ['OPEN', 'START', 'MIDDLE', 'STOP', 'CLOSE'])
    expected.append('END')
    found = []
    result = {}
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 35, len(doc)
        for page in doc:
            words = [w for w in page.get_text('words') if w[4].isascii() and w[4][0].isalpha()]
            labels = [w[4] for w in words]
            assert len(labels) > 2 and labels.count('LEFT') == labels.count('RIGHT') == 1, page.number
            for x0, y0, x1, y1, text, *_ in words:
                if text not in ('LEFT', 'RIGHT'):
                    found.append(text)
                assert 60 < y0 < y1 < page.rect.height - 60, (page.number, text)
                assert 50 < x0 < x1 < page.rect.width - 50, (page.number, text)
                result[page.number, text] = y0
            for i, a in enumerate(words):
                for b in words[i+1:]:
                    assert a[2] <= b[0] or b[2] <= a[0] or a[3] <= b[1] or b[3] <= a[1], (page.number, a, b)
    assert sorted(found) == sorted(expected), (pdf, len(found))
    assert (2, 'G01AG03') in result and (2, 'G01A03') in result and (3, 'G01A04') in result
    print('PASS', pdf.name, '35 pages, 984 rows, 492 merged labels, 60 paragraphs, repeated headers, no overlaps')
    return result


def check(args):
    args.output.mkdir(parents=True)
    path = args.output / 'stress.docx'
    nested['parallel_fixture'](path, repeats=12)
    zan = positions(nested['designer']['reports']['export'](args.exe, path))
    if args.office:
        reference = args.output / 'stress-word.pdf'
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, reference)
        native = positions(reference)
        nested['compare_order'](path.with_suffix('.pdf'), reference)
        assert zan.keys() == native.keys(), sorted(zan.keys() ^ native.keys())[:10]
        delta = max(abs(y - native[key]) for key, y in zan.items())
        assert delta < 2, delta
        print(f'PASS {len(zan)} text positions on matching pages, max vertical difference {delta:.2f} pt')


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    check(parse(__file__, __doc__, office=True))
