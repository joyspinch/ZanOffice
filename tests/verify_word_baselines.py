"""Compare first baselines and line spacing with Word 16 on an isolated Windows desktop."""
from pathlib import Path
import runpy
from zipfile import ZipFile

import pymupdf
from PIL import Image

TESTS = Path(__file__).resolve().parent
FONTS = [('微软雅黑', '春秋'), ('宋体', '春秋'), ('等线', '春秋'), ('Calibri', 'Test'), ('Arial', 'Test')]
RULES = [('auto', 240), ('auto', 312), ('auto', 480), ('exact', 820), ('atLeast', 820)]


def fixture(path):
    cases = []
    body = []
    for font, text in FONTS:
        family = f'w:ascii="{font}"' if text.isascii() else f'w:ascii="Calibri" w:eastAsia="{font}"'
        for size in [21, 42]:
            for rule, line in RULES:
                for i in range(2):
                    page = '<w:pageBreakBefore/>' if cases and not i else ''
                    body.append(f'<w:p><w:pPr>{page}<w:spacing w:before="0" w:after="0" w:line="{line}" '
                                f'w:lineRule="{rule}"/></w:pPr><w:r><w:rPr><w:rFonts {family}/>'
                                f'<w:sz w:val="{size}"/></w:rPr><w:t>{text}</w:t></w:r></w:p>')
                cases.append((font, size/2, rule, line, text))
    with ZipFile(TESTS.parent / 'examples/Office-sales.docx') as source, ZipFile(path, 'w') as dest:
        for name in source.namelist():
            data = source.read(name)
            if name == 'word/document.xml':
                data = (data.decode().partition('<w:body>')[0] + '<w:body>' + ''.join(body) +
                        '<w:sectPr><w:pgSz w:w="12240" w:h="16000"/><w:pgMar w:top="1200" '
                        'w:left="1200" w:right="1200" w:bottom="1200"/></w:sectPr></w:body></w:document>')
            dest.writestr(name, data)
    return cases


def positions(path, cases):
    with pymupdf.open(path) as doc:
        assert len(doc) == len(cases), (path, len(doc))
        for case, page in zip(cases, doc):
            spans = [s for b in page.get_text('dict')['blocks'] for ln in b.get('lines', [])
                     for s in ln['spans'] if s['text'].strip()]
            assert [s['text'].strip() for s in spans] == [case[-1]] * 2, (path, case, spans)
            y, y2 = [s['origin'][1] for s in spans]
            yield y - 60, y2 - y


def compare(actual, reference, cases):
    errors = []
    for case, a, b in zip(cases, positions(actual, cases), positions(reference, cases), strict=True):
        delta = max(abs(x-y) for x, y in zip(a, b))
        print(*case[:4], 'baseline %.3f / %.3f, advance %.3f / %.3f' % (a[0], b[0], a[1], b[1]))
        errors.append((delta, case, a, b))
    assert max(errors)[0] < .25, sorted(errors, reverse=True)[:5]
    print(f'PASS {len(cases)} pages, max baseline or advance delta {max(errors)[0]:.3f} pt')


def band_fixture(path):
    ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
    rel_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    parts = {'settings.xml': f'<w:settings xmlns:w="{ns}"><w:evenAndOddHeaders/></w:settings>'}
    links, types, refs = [], [], []
    for part, tag, label in [('header', 'hdr', '题'), ('footer', 'ftr', '尾')]:
        for i, (kind, caption, align, size) in enumerate([('first', '首', 'left', 26),
                ('even', '双', 'right', 18), ('default', '单', 'center', 22)]):
            name = f'{part}{9-i}.xml'
            refs.append(f'<w:{part}Reference w:type="{kind}" r:id="{name[:-4]}"/>')
            parts[name] = (f'<w:{tag} xmlns:w="{ns}"><w:p><w:pPr><w:jc w:val="{align}"/>'
                           '<w:spacing w:after="60" w:line="240" w:lineRule="auto"/></w:pPr>'
                           f'<w:r><w:rPr><w:sz w:val="{size}"/></w:rPr><w:t>{caption}{label}</w:t></w:r>'
                           f'</w:p></w:{tag}>')
    for name in parts:
        kind = name[:-4].rstrip('0123456789')
        types.append(f'<Override PartName="/word/{name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>')
        links.append(f'<Relationship Id="{name[:-4]}" Type="{rel_ns}/{kind}" Target="{name}"/>')
    first = '<w:p><w:r><w:t>正文</w:t></w:r></w:p>'
    body = first + first.replace('<w:p>', '<w:p><w:pPr><w:pageBreakBefore/></w:pPr>') * 3
    with ZipFile(TESTS.parent / 'examples/Office-sales.docx') as source, ZipFile(path, 'w') as dest:
        for name in source.namelist():
            data = source.read(name)
            if name == 'word/document.xml':
                data = (data.decode().partition('<w:body>')[0] + '<w:body>' + body + '<w:sectPr>' + ''.join(refs) +
                        '<w:pgSz w:w="9000" w:h="7400"/><w:pgMar w:top="1400" w:bottom="1500" '
                        'w:left="1200" w:right="1100" w:header="420" w:footer="540"/>'
                        '<w:titlePg/></w:sectPr></w:body></w:document>')
            if name == '[Content_Types].xml':
                data = data.decode().replace('</Types>', ''.join(types) + '</Types>')
            if name == 'word/_rels/document.xml.rels':
                data = data.decode().replace('</Relationships>', ''.join(links) + '</Relationships>')
            dest.writestr(name, data)
        for name, data in parts.items():
            dest.writestr('word/' + name, data)


def compare_bands(actual, reference):
    def spans(page):
        runs = [(s['text'].strip(), (*s['origin'], s['size'])) for b in page.get_text('dict')['blocks']
                for line in b.get('lines', []) for s in line['spans'] if s['text'].strip()]
        assert len(runs) == 3, (page.number, runs)
        return dict(runs)
    errors = []
    with pymupdf.open(actual) as doc, pymupdf.open(reference) as word:
        assert len(doc) == len(word) == 4
        for i, prefix in enumerate('首双单双'):
            a, b = spans(doc[i]), spans(word[i])
            assert set(a) == set(b) == {'正文', prefix+'题', prefix+'尾'}, (i, a, b)
            for text in a:
                errors.append((max(abs(x-y) for x,y in zip(a[text], b[text])), i+1, text, a[text], b[text]))
    assert max(errors)[0] < .25, sorted(errors, reverse=True)
    print(f'PASS first, even and odd page headers and footers, max position or size delta {max(errors)[0]:.3f} pt')


def compare_editor(reports, exe, path, actual):
    reports['ui'](exe, path, 'bands-editor', 'wait 700\nredraw full\ndump pixels bands.raw 0 0 1920 1182\n')
    raw = path.with_suffix('.raw').read_bytes()
    editor = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
    editor.save(path.with_name('bands-editor.png'))
    with pymupdf.open(actual) as doc:
        pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(2, 2))
        assert (pix.width, pix.height) == (900, 740)
        exported = Image.frombytes('RGB', (pix.width, pix.height), pix.samples)
    # A 450 x 370 pt page fits entirely in the 150% DPI test viewport.
    page = editor.crop((327, 349, 1227, 1089))
    for top in (0, 590):
        def ink(image):
            area = image.crop((0, top, 900, top+120)).convert('L')
            return area.point(lambda n: 255 if n < 128 else 0).getbbox()
        a, b = ink(page), ink(exported)
        assert a and b and max(abs(x-y) for x, y in zip(a, b)) <= 2, (top, a, b)
    print('PASS header and footer ink bounds match desktop PDF within 2 px at 150% DPI')


if __name__ == '__main__':
    args = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args'](__file__, __doc__)
    args.output.mkdir(parents=True)
    path = args.output / 'metrics.docx'
    reference = args.output / 'word.pdf'
    cases = fixture(path)
    reports = runpy.run_path(str(TESTS / 'smoke_office_reports.py'))
    actual = reports['export'](args.exe, path)
    runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, reference)
    compare(actual, reference, cases)
    path = args.output / 'bands.docx'
    reference = args.output / 'word-bands.pdf'
    band_fixture(path)
    actual = reports['export'](args.exe, path)
    runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, reference)
    compare_bands(actual, reference)
    compare_editor(reports, args.exe, path, actual)
