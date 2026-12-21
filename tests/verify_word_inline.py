"""Check inline placement against an independent line model and optionally Microsoft Word."""
from io import BytesIO
from pathlib import Path
import re
import runpy
from zipfile import ZipFile

import pymupdf
from PIL import Image, ImageChops, ImageDraw

TESTS = Path(__file__).resolve().parent
# Height in points, line multiplier in 240ths, paragraph alignment, expected left edge.
ROWS = [(36, 240, 'left', 60), (72, 312, 'center', 180), (144, 360, 'right', 300),
        (36, 480, 'center', 180), (36, 312, 'right', 300), (180, 312, 'center', 180),
        (72, 240, 'left', 60)]
MIXED = [(align, order) for align in ('left', 'center', 'right') for order in ('it', 'ti', 'iti', 'tit')]


def mixed_fixture(source, path):
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                image = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                body = [xml.partition('<w:body>')[0], '<w:body>']
                idx = 0
                for align, order in MIXED:
                    body.append('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" '
                                f'w:lineRule="auto"/><w:jc w:val="{align}"/></w:pPr>')
                    for kind in order:
                        if kind == 'i':
                            idx += 1
                            body.append(image.replace('wp:docPr id="1"', f'wp:docPr id="{idx}"'))
                        else:
                            body.append('<w:r><w:t>Test</w:t></w:r>')
                    body.append('</w:p>')
                body.extend(['<w:sectPr>', xml.partition('<w:sectPr>')[2]])
                data = ''.join(body).encode()
            dest.writestr(part, data)


def breaks_fixture(source, path):
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                image = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                body = [xml.partition('<w:body>')[0], '<w:body>']
                for i, align in enumerate(('left', 'center', 'right', 'left')):
                    body.append(f'<w:p><w:pPr><w:widowControl w:val="0"/><w:jc w:val="{align}"/>'
                                '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>')
                    for j in range(3):
                        idx = 3*i+j+1
                        text = f'<w:r><w:t>Mark{idx}</w:t></w:r>'
                        pic = image.replace('wp:docPr id="1"', f'wp:docPr id="{idx}"')
                        if j == 0:
                            body.append(text + pic)
                        elif j == 1:
                            body.append('<w:r><w:br/></w:r>' + pic + text)
                        else:
                            body.append(f'<w:r><w:cr/><w:t>Note{i}</w:t></w:r>' + pic + text)
                    body.append('</w:p>')
                body.append('<w:sectPr><w:pgSz w:w="7200" w:h="6600"/><w:pgMar w:top="1200" w:left="1200" '
                            'w:right="1200" w:bottom="1200"/></w:sectPr></w:body></w:document>')
                data = ''.join(body).encode()
            dest.writestr(part, data)


def breaks_positions(path):
    frames, labels = [], []
    with pymupdf.open(path) as doc:
        for page, count in zip(doc, (5, 5, 2), strict=True):
            words = page.get_text('words')
            images = [i['bbox'] for i in page.get_image_info()]
            assert len(images) == count
            for j, box in enumerate(images):
                i = len(frames)
                assert abs(box[1] - (60 + j*(36 + 11*550/2048))) < .1, box
                row = [w for w in words if box[1] < w[1] < box[3]]
                expected = ([f'Note{i//3}'] if i % 3 == 2 else []) + [f'Mark{i+1}']
                assert [w[4] for w in row] == expected, (i, row)
                if i % 3 != 1:
                    assert abs(row[0][2] - box[0]) < .35, row
                if i % 3:
                    assert abs(row[-1][0] - box[2]) < .25, row
                frames.append(box)
            labels.extend(w[:2] for w in words)
    assert len(labels) == 16
    print('PASS', path.name, '12 pictures and 16 words on three pages with explicit line breaks')
    return frames, labels


def blank_fixture(source, path):
    # The first two breaks precede all text. A blank line between images must
    # take up a paragraph mark's height without shifting the following spans.
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                body = xml.partition('<w:body>')[2].partition('<w:sectPr>')[0]
                line = '<w:r><w:br/></w:r>'
                para = body.partition('</w:p>')[0] + '</w:p>'
                para = para.replace(line, line*2).replace('<w:r><w:t>Mark1</w:t></w:r>', line)
                cell = re.sub(r'wp:docPr id="(\d+)"', lambda m: f'wp:docPr id="{int(m[1])+3}"',
                              para.replace('<w:cr/>', '<w:br/></w:r><w:r>'))
                table = ('<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/>'
                         '<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
                         '<w:bottom w:w="80" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'
                         '</w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr>'
                         '<w:tcW w:w="4000" w:type="dxa"/></w:tcPr>' + cell + '</w:tc></w:tr></w:tbl><w:p/>')
                data = xml.replace(body, para+table).replace('w:h="6600"', 'w:h="14000"').encode()
            dest.writestr(part, data)


def blank_positions(path):
    with pymupdf.open(path) as doc:
        page, = doc
        frames = [i['bbox'] for i in page.get_image_info()]
        words = page.get_text('words')
        assert [w[4] for w in words] == ['Mark2', 'Note0', 'Mark3']*2
        for box, top in zip(frames, (73.43, 122.86, 161.81, 218.19, 267.62, 306.57), strict=True):
            assert abs(box[1] - top) < .15, box
        return frames, [w[:2] for w in words]


def wrap_fixture(source, path, variant='wrap'):
    # A 148 pt column fits one picture plus one word. The last word is split across two runs.
    orders = [('left', 'ititit'), ('center', 'tititi'), ('right', 'ititit'),
              ('left', 'iiit'), ('center', 'tii'), ('left', 'itTTtt')]
    if variant == 'cjk':
        orders = orders[:3]
    if variant == 'long':
        orders = orders[:1]
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                image = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                body = [xml.partition('<w:body>')[0], '<w:body>']
                idx = 0
                for align, order in orders:
                    body.append('<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" '
                                f'w:line="240" w:lineRule="auto"/><w:jc w:val="{align}"/></w:pPr>')
                    for kind in order:
                        if kind == 'i':
                            idx += 1
                            body.append(image.replace('wp:docPr id="1"', f'wp:docPr id="{idx}"'))
                        elif kind == 't':
                            word = '图文' if variant == 'cjk' else 'Test'
                            if variant == 'long' and idx == 1:
                                word *= 12
                            body.append(f'<w:r><w:t>{word}</w:t></w:r>')
                        else:
                            body.append('<w:r><w:t xml:space="preserve"> Test Test Test </w:t></w:r>')
                    body.append('</w:p>')
                body.append('<w:sectPr><w:pgSz w:w="5360" w:h="6600"/><w:pgMar w:top="1200" w:left="1200" '
                            'w:right="1200" w:bottom="1200"/></w:sectPr></w:body></w:document>')
                data = ''.join(body).encode()
            dest.writestr(part, data)


def styled_fixture(source, path):
    # The same 48-letter word crosses two formatting boundaries. Only the third
    # paragraph changes size, so its second line must also use the larger descent.
    formats = [('', '<w:color w:val="004EC0"/>', ''), ('', '<w:b/>', '<w:i/>'),
               ('', '<w:sz w:val="32"/>', '')]
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                para = xml.partition('<w:body>')[2].partition('<w:sectPr>')[0]
                word = '<w:r><w:t>' + 'Test' * 12 + '</w:t></w:r>'
                assert para.count(word) == 1 and para.count('<wp:docPr ') == 3
                body = []
                for i, styles in enumerate(formats):
                    runs = ''.join(f'<w:r><w:rPr>{style}</w:rPr><w:t>{"Test"*n}</w:t></w:r>'
                                   for style, n in zip(styles, (3, 4, 5), strict=True))
                    row = para.replace(word, runs)
                    for num in (1, 2, 3):
                        row = row.replace(f'wp:docPr id="{num}"', f'wp:docPr id="{num+3*i}"')
                    body.append(row)
                data = xml.replace(para, ''.join(body)).encode()
            dest.writestr(part, data)


def hanging_fixture(source, path):
    # A 158 pt cell with 5 pt padding on each side leaves 148 pt for the word.
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                body = xml.partition('<w:body>')[2].partition('<w:sectPr>')[0]
                para = re.findall('<w:p>.*?</w:p>', body)[1]
                table = ['<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="3160"/><w:tblLayout w:type="fixed"/>'
                         '<w:tblCellMar><w:top w:w="80" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
                         '<w:bottom w:w="80" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'
                         '</w:tblPr><w:tblGrid><w:gridCol w:w="3160"/></w:tblGrid>']
                for i, indent in enumerate(('', '<w:ind w:left="20" w:hanging="20"/>', '<w:ind w:firstLine="40"/>')):
                    row = para.replace('</w:pPr>', indent + '</w:pPr>')
                    row = re.sub(r'wp:docPr id="(\d+)"', lambda m: f'wp:docPr id="{int(m[1])+3*i}"', row)
                    table.append('<w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="3160"/></w:tcPr>'
                                 + row + '</w:tc></w:tr>')
                table.append('</w:tbl><w:p/>')
                data = xml.replace(body, ''.join(table)).replace('<w:pgSz w:w="5360" w:h="6600"/>',
                                                                  '<w:pgSz w:w="6000" w:h="14000"/>').encode()
            dest.writestr(part, data)


def styled_lines(page, spans, images, in_table):
    if in_table:
        assert len(spans) == 18 and len(images) == 9
        expected = [60, 60, 60, 60, 61, 61, 62, 60, 60]
        assert all(abs(box[0]-x) < .1 for box, x in zip(images, expected))
        groups = [(0, 4, 33, 0), (6, 10, 32, 3), (12, 16, 33, 6)]
        for start, stop, split, image in groups:
            assert [len(s['text'].strip()) for s in spans[start:stop]] == [12, 16, split-28, 48-split]
    else:
        groups = ([(0, 4, 33, 0), (6, 10, 33, 3)], [(2, 6, 26, 2)], [])[page]
        styled_formats(page, spans)
    for start, stop, split, image in groups:
        runs = spans[start:stop]
        top, bottom = runs[0]['origin'][1], runs[-1]['origin'][1]
        assert images[image][3] < top < bottom < (images[image+1][1] if image+1 < len(images) else 270)
        lines = [''.join(s['text'].strip() for s in runs if abs(s['origin'][1]-y) < .1) for y in (top, bottom)]
        assert lines == [('Test'*12)[:split], ('Test'*12)[split:]], (page, runs)


def styled_formats(page, spans):
    lengths = ([12, 16, 5, 15, 4, 4, 12, 16, 5, 15], [4, 4, 12, 14, 2, 20, 4], [4])
    assert [len(s['text'].strip()) for s in spans] == lengths[page], (page, spans)
    if page == 0:
        assert spans[1]['color'] == 0x004EC0 and spans[7]['flags'] & pymupdf.TEXT_FONT_BOLD
        assert all(s['flags'] & pymupdf.TEXT_FONT_ITALIC for s in spans[8:])
    if page == 1:
        assert all(abs(s['size'] - 16) < .1 for s in spans[3:5])


def wrapped(pdf, variant='wrap'):
    frames, texts = [], []
    with pymupdf.open(pdf) as doc:
        counts, word_counts = (5, 5, 5, 0), (5, 4, 9, 2)
        if variant == 'cjk':
            counts, word_counts = (5, 4), (5, 4)
        if variant == 'long':
            counts, word_counts = (3,), (14,)
        if variant == 'styled':
            counts, word_counts = (4, 4, 1), (26, 15, 1)
        if variant == 'hanging':
            counts, word_counts = (9,), (42,)
        for page, count, words in zip(doc, counts, word_counts, strict=True):
            images = [i['bbox'] for i in page.get_image_info()]
            bottom = 640.1 if variant == 'hanging' else 270.1
            assert len(images) == count and all(59.9 <= x < xx <= 208.1 and 59.9 <= y < yy <= bottom
                                               for x, y, xx, yy in images), (pdf, images)
            assert all(a[3] <= b[1] + .01 for a, b in zip(images, images[1:])), images
            frames.extend(images)
            spans = [s for b in page.get_text('dict')['blocks'] for line in b.get('lines', [])
                     for s in line['spans'] if s['text'].strip()]
            word = '图文' if variant == 'cjk' else 'Test'
            assert ''.join(''.join(s['text'].split()) for s in spans) == word * words, spans
            if variant == 'long':
                assert [len(s['text'].strip()) for s in spans] == [33, 15, 4, 4], spans
                assert images[0][3] < spans[0]['origin'][1] < spans[1]['origin'][1] < images[1][1]
            if variant in ('styled', 'hanging'):
                styled_lines(page.number, spans, images, variant == 'hanging')
            if page.number == 3:
                assert len(spans) == 1 and spans[0]['text'].strip() == 'TestTest', spans
            texts.extend((s['text'].rstrip(), *s['origin']) for s in spans)
    print('PASS', pdf.name, 'images by page', counts, 'selectable text, word counts', word_counts)
    return frames, texts


def mixed_positions(path):
    with pymupdf.open(path) as doc:
        assert len(doc) == 1
        page = doc[0]
        images = [item['bbox'] for item in page.get_image_info()]
        texts = [s for block in page.get_text('dict')['blocks'] for line in block.get('lines', [])
                 for s in line['spans'] if s['text'].strip()]
        assert len(images) == len(texts) == 15 and all(s['text'].strip() == 'Test' for s in texts)
        result = []
        for i, (align, order) in enumerate(MIXED):
            expected = 96 + i * (36 + 11 * 550 / 2048)
            objects = [('i', rect[0], rect[2], rect[3]) for rect in images if abs(rect[3]-expected) < .25]
            objects.extend(('t', s['origin'][0], s['bbox'][2], s['origin'][1]) for s in texts
                           if abs(s['origin'][1]-expected) < .25)
            objects.sort(key=lambda obj: obj[1])
            assert ''.join(o[0] for o in objects) == order, (path, align, i, order, objects)
            assert all(a[2] <= b[1] + .25 for a, b in zip(objects, objects[1:])), (path, i, objects)
            result.extend((obj[1], obj[3]) for obj in objects)
        return result


def captions(path):
    with pymupdf.open(path) as doc:
        return [s['origin'][1] for block in doc[0].get_text('dict')['blocks']
                for line in block.get('lines', []) for s in line['spans'] if s['text'].startswith('After')]


def fixture(path):
    # Reuse the drawing and relationship from a real Word file. All seven runs refer to one asset.
    with ZipFile(TESTS.parent / 'examples/Office-figures.docx') as source, ZipFile(path, 'w') as dest:
        xml = source.read('word/document.xml').decode()
        drawing = xml[xml.index('<w:drawing>'):xml.index('</w:drawing>') + len('</w:drawing>')]
        body = [xml.split('<w:body>')[0], '<w:body>']
        for index, (height, spacing, align, _) in enumerate(ROWS, 1):
            image = drawing.replace('cx="5400000" cy="2408108"', f'cx="1524000" cy="{height*12700}"')
            image = image.replace('wp:docPr id="1"', f'wp:docPr id="{index}"')
            assert image.count('cx="1524000"') == 2
            body.append(f'<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{spacing}" w:lineRule="auto"/>'
                        f'<w:jc w:val="{align}"/></w:pPr><w:r>{image}</w:r></w:p>'
                        '<w:p><w:pPr><w:spacing w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>'
                        f'<w:r><w:t>After {index}</w:t></w:r></w:p>')
        body.append('<w:sectPr><w:pgSz w:w="9600" w:h="23000"/><w:pgMar w:top="1200" w:bottom="1200" '
                    'w:left="1200" w:right="1200"/></w:sectPr></w:body></w:document>')
        tile = Image.new('RGB', (240, 120), '#10685F')
        ImageDraw.Draw(tile).rectangle((0, 0, 12, 119), fill='#ECB75B')
        buf = BytesIO()
        tile.save(buf, 'PNG')
        for part in source.namelist():
            data = source.read(part)
            if part == 'word/document.xml':
                data = ''.join(body).encode()
            elif part == 'word/styles.xml':
                data = ('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                        '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/>'
                        '<w:rPr><w:rFonts w:ascii="Calibri" w:eastAsia="微软雅黑"/><w:sz w:val="22"/>'
                        '</w:rPr></w:style></w:styles>').encode()
            elif part == 'word/media/image1.png':
                data = buf.getvalue()
            dest.writestr(part, data)


def frames(pdf):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 1, (pdf, len(doc))
        page = doc[0]
        boxes = [item['bbox'] for item in page.get_image_info()]
        assert len(boxes) == len(ROWS), boxes
        top = 60.0
        for index, ((height, spacing, _, left), box) in enumerate(zip(ROWS, boxes), 1):
            expected = left, top, left + 120, top + height
            assert max(abs(a-b) for a, b in zip(box, expected)) < .6, (pdf, index, box, expected)
            caption, = page.search_for(f'After {index}')
            assert caption.y1 > box[3] and (index == len(boxes) or caption.y1 < boxes[index][1]), caption
            # Word 16 with 11 pt Calibri leaves 13.43 pt of extra leading at double spacing.
            top += height + 20 + (spacing / 240 - 1) * 13.43
        print('PASS', pdf.name, 'seven frames, three alignments, four line spacings')
        return boxes


def aligned_tab_fixture(source, path, text_only):
    rows = [('left', 'ati'), ('right', 'ati'), ('center', 'ati'), ('decimal', 'ati'),
            ('right', 'ita'), ('center', 'ita'), ('decimal', 'ita'),
            ('right', 'aitb'), ('center', 'aitb'), ('decimal', 'aitb'), ('right', 'atib'),
            ('right', 'atbtc'), ('decimal', 'atbtc'), ('right', 'atb'), ('center', 'atb'), ('decimal', 'atb')]
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                image = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                image = image.replace('cx="1524000"', 'cx="508000"')
                body = [xml.partition('<w:body>')[0], '<w:body>']
                for i, (kind, order) in enumerate(rows, 1):
                    if text_only and 'i' in order:
                        continue
                    body.append(f'<w:p><w:pPr><w:tabs><w:tab w:val="{kind}" w:pos="3600"/>'
                                '<w:tab w:val="right" w:pos="5400"/></w:tabs>'
                                '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>')
                    for token in order:
                        if token == 'i':
                            body.append(image.replace('wp:docPr id="1"', f'wp:docPr id="{i}"'))
                        elif token == 't':
                            body.append('<w:r><w:tab/></w:r>')
                        else:
                            text = {'a': 'Test', 'b': '123.45', 'c': 'End'}[token]
                            body.append(f'<w:r><w:t>{text}</w:t></w:r>')
                    body.append('</w:p>')
                body.append('<w:sectPr>' + xml.partition('<w:sectPr>')[2])
                data = ''.join(body).encode()
            elif text_only and part == 'word/_rels/document.xml.rels':
                data = re.sub(b'<Relationship [^>]*?/image"[^>]*/>', b'', data)
            elif text_only and part.startswith('word/media/'):
                continue
            dest.writestr(part, data)


def verify_aligned_tabs(args, reports, source):
    for text_only in (False, True):
        path = args.output / ('text-tabs.docx' if text_only else 'tabs.docx')
        aligned_tab_fixture(source, path, text_only)
        pdf = reports['export'](args.exe, path)
        with pymupdf.open(pdf) as doc:
            assert len(doc) == 1
            words = doc[0].get_text('words')
            boxes = [v['bbox'] for v in doc[0].get_image_info()]
        expected = [] if text_only else [240, 200, 220, 200, 60, 60, 60, 77.72, 77.72, 77.72, 169.35]
        assert len(boxes) == len(expected) and all(abs(a[0]-b) < .25 for a, b in zip(boxes, expected)), boxes
        amounts = [w[0] for w in words if w[4] == '123.45']
        xs = [209.45, 223.27, 209.45, 224.83, 223.27]
        if text_only:
            reports['ui'](args.exe, path, 'text-editor',
                          'wait 700\nredraw full\ndump pixels text-editor.raw 0 0 1920 1182\n')
            raw = path.with_name('text-editor.raw').read_bytes()
            image = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
            for w in words:
                if w[4] not in ('123.45', 'End'):
                    continue
                x, y = round(297+2*w[0]), round(349+2*w[1])
                ink = image.crop((x-6, y, x+80, y+24)).convert('L').point(lambda n: 255 if n < 64 else 0)
                box = ink.getbbox()
                right = 66 if w[4] == '123.45' else 38
                assert box and abs(box[0]-8) <= 2 and abs(box[2]-right) <= 2, (w, box)
            print('PASS five amounts and two following tab fields in the editor at 150% DPI')
        else:
            xs = [209.45, 224.83, 223.27, 209.45] + xs
            editor(reports, args.exe, path, boxes[:8], name='tabs-editor')
        assert len(xs) == len(amounts) and all(abs(x-y) < .25 for x, y in zip(xs, amounts)), amounts
        if args.office:
            ref = path.with_suffix('.office.pdf')
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, ref)
            with pymupdf.open(ref) as doc:
                assert len(doc) == 1
                other = doc[0].get_text('words')
                pictures = [v['bbox'] for v in doc[0].get_image_info()]
            assert [w[4] for w in words] == [w[4] for w in other]
            delta = max(abs(a[k]-b[k]) for a, b in zip(words+boxes, other+pictures, strict=True) for k in (0, 1))
            assert delta < .25, (pdf, delta)
            print(f'PASS {path.name} {len(words)} words and {len(boxes)} images within {delta:.3f} pt of Word')


def editor(reports, exe, path, boxes, texts=(), name=None):
    name = name or ('mixed-editor' if texts else 'editor')
    reports['ui'](exe, path, name, f'wait 700\nredraw full\ndump pixels {name}.raw 0 0 1920 1182\n')
    raw = path.with_name(name + '.raw').read_bytes()
    image = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
    image.save(path.with_name(name + '.png'))
    # At 150% DPI, the document's upper left is (297, 349), with two pixels per point.
    # A narrow gold band occupies the first 13/240 of each image. Test the solid teal area.
    for x0, y0, x1, y1 in boxes:
        x = round(297 + 2 * x0)
        y = round(349 + 2 * y0)
        width, height = round(2 * (x1-x0)), round(2 * (y1-y0))
        # Neighboring mixed rows are only 5.9 px apart at this zoom.
        pad = 3 if texts or name == 'tabs-editor' else 6
        region = image.crop((x-pad, y-pad, x+width+pad, y+height+pad))
        diff = ImageChops.difference(region, Image.new('RGB', region.size, '#10685F'))
        mask = ImageChops.invert(diff.convert('L').point(lambda n: 255 if n else 0))
        bounds = mask.getbbox()
        expected = (round(13*width/240)+pad, pad, width+pad, height+pad)
        assert bounds and max(abs(a-b) for a, b in zip(bounds, expected)) <= 2, (bounds, expected)
    for x0, y0 in texts:
        x = round(297 + 2 * x0)
        y = round(349 + 2 * y0)
        # Dark glyphs, excluding both image colors and any insertion caret at the left edge.
        ink = image.crop((x+2, y-22, x+34, y+3)).convert('L').point(lambda n: 255 if n < 54 else 0)
        bounds = ink.getbbox()
        assert bounds and bounds[2]-bounds[0] >= 25 and 20 <= bounds[3] <= 24, (x, y, bounds)
    print(f'PASS {len(boxes)} editor frames and {len(texts)} mixed text runs match PDF at 150% DPI')


def fit_fixture(source, path, wide):
    # “i” is a 120 × 36 pt inline frame. The narrow column is only 100 pt wide.
    rows = [(18, 'i'), (18, 'it'), (18, 'ti'), (36, 'it'), (48, 'i'), (48, 'it'),
            (72, 'it'), (24, 'ititit'), (0, 'i-t'), (0, 't-i-t'), (0, 'it-t'), (0, 'it-t-t-t')]
    if wide:
        rows = [(0, 'i'), (0, 'it'), (0, 'ti'), (0, 'iit'), (25, 'it')]
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                image = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                body = [xml.partition('<w:body>')[0], '<w:body>']
                idx = 0
                for height, order in rows:
                    rule = 'exact' if height else 'auto'
                    body.append('<w:p><w:pPr><w:widowControl w:val="0"/><w:tabs><w:tab w:val="left" w:pos="720"/>'
                                '<w:tab w:val="left" w:pos="3200"/></w:tabs><w:spacing w:before="0" w:after="0" '
                                f'w:line="{height*20 or 240}" w:lineRule="{rule}"/></w:pPr>')
                    for kind in order:
                        if kind == 'i':
                            idx += 1
                            body.append(image.replace('wp:docPr id="1"', f'wp:docPr id="{idx}"'))
                        elif kind == 't':
                            body.append('<w:r><w:t>Test</w:t></w:r>')
                        else:
                            body.append('<w:r><w:tab/></w:r>')
                    body.append('</w:p><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="400" '
                                f'w:lineRule="exact"/></w:pPr><w:r><w:t>After {idx}</w:t></w:r></w:p>')
                body.append(f'<w:sectPr><w:pgSz w:w="{4400 if wide else 7200}" w:h="23000"/>'
                            '<w:pgMar w:top="1200" w:left="1200" w:right="1200" w:bottom="1200"/>'
                            '</w:sectPr></w:body></w:document>')
                data = ''.join(body).encode()
            dest.writestr(part, data)


def cell_fixture(source, path):
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                paragraphs = re.findall(r'<w:p>.*?</w:p>', xml)
                grid = ['<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4600"/><w:tblLayout w:type="fixed"/>'
                        '<w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
                        '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'
                        '</w:tblPr><w:tblGrid><w:gridCol w:w="4600"/></w:tblGrid>']
                for i, align in enumerate(('top', 'center', 'bottom')):
                    grid.append('<w:tr><w:trPr><w:trHeight w:val="3000" w:hRule="atLeast"/></w:trPr><w:tc>'
                                f'<w:tcPr><w:tcW w:w="4600" w:type="dxa"/><w:vAlign w:val="{align}"/></w:tcPr>')
                    grid.extend(paragraphs[i*2:i*2+2])
                    row = ''.join(paragraphs[14:16])
                    for idx in range(10, 7, -1):
                        row = row.replace(f'wp:docPr id="{idx}"', f'wp:docPr id="{idx+3*i}"')
                    grid.extend([row, '</w:tc></w:tr>'])
                data = (xml.partition('<w:body>')[0] + '<w:body>' + ''.join(grid) + '</w:tbl><w:p/><w:sectPr>' +
                        xml.partition('<w:sectPr>')[2]).encode()
            dest.writestr(part, data)


def default_table_fixture(source, path, mode, marked=False, short=False, keep=False, minimum=0, keep_col=None):
    """No table style, horizontal cell margins or line spacing in the file."""
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/settings.xml':
                data, count = re.subn(rb'(w:name="compatibilityMode"[^>]+w:val=")\d+',
                                      rb'\g<1>'+str(mode).encode(), data)
                assert count == 1
            if part == 'word/document.xml':
                xml = data.decode()
                image = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                image = image.replace('cx="1524000"', 'cx="508000"')
                body = [xml.partition('<w:body>')[0], '<w:body>']
                for i, align in enumerate(('left', 'center', 'right')):
                    body.append('<w:tbl><w:tblPr><w:tblW w:w="4400" w:type="dxa"/>'
                                f'<w:jc w:val="{align}"/><w:tblLayout w:type="fixed"/></w:tblPr>'
                                '<w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="2200"/></w:tblGrid><w:tr>')
                    if keep:
                        body.append('<w:trPr><w:cantSplit/></w:trPr>')
                    elif minimum and i == 2:
                        body.append(f'<w:trPr><w:trHeight w:val="{minimum*20}" w:hRule="atLeast"/></w:trPr>')
                    for j, just in enumerate(('left', 'right')):
                        pic = image.replace('wp:docPr id="1"', f'wp:docPr id="{1+i*2+j}"')
                        keep_next = '<w:keepNext/>' if i == 2 and j == keep_col else ''
                        body.append('<w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/><w:shd w:fill="E3E5FF"/></w:tcPr>'
                                    f'<w:p><w:pPr>{keep_next}<w:jc w:val="{just}"/></w:pPr><w:r><w:t>Cell{i}{j}0</w:t></w:r></w:p>'
                                    f'<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Cell{i}{j}1</w:t></w:r>'
                                    + pic + '</w:p></w:tc>')
                    body.append('</w:tr></w:tbl>')
                    body.append('<w:p><w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr></w:p>' if marked else '<w:p/>')
                height = 6300 if short else 14000
                body.append(f'<w:sectPr><w:pgSz w:w="7200" w:h="{height}"/><w:pgMar w:top="1200" w:left="1200" '
                            'w:right="1200" w:bottom="1200"/></w:sectPr></w:body></w:document>')
                data = ''.join(body).encode()
            dest.writestr(part, data)


def tall_cell_fixture(source, path, kind):
    # Nine instances share one relationship. Vary their heights so a constant
    # line step, or a fragment rebuilt from the asset size, cannot pass.
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/document.xml':
                xml = data.decode()
                pic = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                height = '<w:trPr><w:trHeight w:val="4600" w:hRule="atLeast"/></w:trPr>' if kind == 'oversize' else ''
                keep = '<w:keepNext/>' if kind == 'keep' else ''
                body = [xml.partition('<w:body>')[0],
                        '<w:body><w:tbl><w:tblPr><w:tblW w:w="4600" w:type="dxa"/>'
                        '<w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>'
                        '<w:gridCol w:w="3200"/><w:gridCol w:w="1400"/></w:tblGrid>'
                        f'<w:tr>{height}<w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>'
                        f'<w:shd w:fill="E3E5FF"/></w:tcPr><w:p><w:pPr>{keep}<w:widowControl w:val="0"/>'
                        '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>']
                for i in range(9):
                    image = pic.replace('wp:docPr id="1"', f'wp:docPr id="{i+1}"')
                    image = image.replace('cy="457200"', f'cy="{(32 + 4*(i%3))*12700}"')
                    if kind in ('break', 'prefix') and i:
                        body.append('<w:r><w:br/></w:r>')
                    label = f'<w:r><w:t>A{i}</w:t></w:r>'
                    if kind == 'prefix':
                        body.append(label)
                    body.append(image)
                    if kind not in ('prefix', 'images'):
                        body.append(label)
                if keep:
                    body.append('</w:p><w:p><w:r><w:t>Tail</w:t></w:r>')
                body.append('</w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="1400" w:type="dxa"/></w:tcPr>'
                            '<w:p><w:r><w:t>Side</w:t></w:r></w:p></w:tc></w:tr></w:tbl>'
                            '<w:p><w:r><w:t>End</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="7200" w:h="5100"/>'
                            '<w:pgMar w:top="1200" w:left="1200" w:right="1200" w:bottom="1200"/>'
                            '</w:sectPr></w:body></w:document>')
                data = ''.join(body).encode()
                if keep:
                    data = data.replace(b'w:h="5100"', b'w:h="4800"')
            dest.writestr(part, data)


def tall_cell_positions(path, kind):
    frames, labels = [], []
    with pymupdf.open(path) as doc:
        assert len(doc) == (4 if kind in ('keep', 'oversize') else 3), (path, len(doc))
        for page in doc:
            images = [im['bbox'] for im in page.get_image_info()]
            if page.number == 3:
                tail = ['Tail', 'End'] if kind == 'keep' else ['End']
                assert not images and [w[4] for w in page.get_text('words')] == tail
                continue
            if kind == 'oversize':
                fills = [d['rect'] for d in page.get_drawings() if d['fill'] and d['rect'].height > 100]
                assert len(fills) == 1 and abs(fills[0].height - 135) < .15, fills
            assert len(images) == 3, (path, page.number, images)
            words = page.get_text('words')
            expected = [] if kind == 'images' else [f'A{3*page.number+i}' for i in range(3)]
            if page.number == 0:
                expected.append('Side')
            if page.number == len(doc) - 1:
                expected.append('End')
            assert [w[4] for w in words] == expected, (path, words)
            top = 60
            for i, (x, y, right, bottom) in enumerate(images):
                assert abs(y-top) < .15 and abs(right-x-120) < .1 and abs(bottom-y-32-4*i) < .1, images
                assert abs(x-(72 if kind == 'prefix' else 60)) < .1, images
                if kind != 'images':
                    text_x = 60 if kind == 'prefix' else right
                    assert abs(words[i][0]-text_x) < .1 and abs(words[i][3]-bottom-2.8) < .3, words
                    labels.append(words[i][:2])
                top = bottom + (0 if kind == 'images' else 2.95)
            frames.extend(images)
    return frames, labels


def tall_cell_editor(reports, exe, path, frames):
    # Ctrl+End leaves both continuation pages visible. Compare every coloured
    # scanline, including the blank gap where a duplicate would otherwise land.
    name = path.stem + '-editor'
    reports['ui'](exe, path, name, 'wait 700\nkeydown 35 1\nkeyup 35 1\n'
                  f'wait 700\nredraw full\ndump pixels {name}.raw 0 0 1920 1182\n')
    raw = path.with_name(name + '.raw').read_bytes()
    image = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
    stripe = [image.getpixel((620, y)) == (16, 104, 95) for y in range(image.height)]
    edges = [y for y in range(1, len(stripe)) if stripe[y] != stripe[y-1]]
    expected = [origin + 2*box[k] for origin, page in ((270, frames[3:6]), (804, frames[6:]))
                for box in page for k in (1, 3)]
    assert len(edges) == len(expected) and all(abs(a-b) <= 2 for a, b in zip(edges, expected)), (edges, expected)
    print('PASS two continuation pages, six inline pictures within 2 px of PDF')


def check_mark_pages(args, reports, source, keep, minimum=0, keep_col=None):
    path = args.output / ('mark-keep-row.docx' if keep else 'mark-split-row.docx')
    if minimum:
        path = args.output / f'mark-min-{minimum}.docx'
    if keep_col is not None:
        path = args.output / f'mark-keep-col-{keep_col}.docx'
    default_table_fixture(source, path, 14, marked=True, short=True, keep=keep, minimum=minimum, keep_col=keep_col)
    together = keep or minimum > 46 or keep_col == 0
    targets = [reports['export'](args.exe, path)]
    if args.office:
        targets.append(args.output / (path.stem + '-word.pdf'))
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, targets[-1])
    for target in targets:
        with pymupdf.open(target) as doc:
            assert len(doc) == (3 if minimum > 195 else 2)
            if len(doc) == 3:
                assert not doc[2].get_text('words') and not doc[2].get_image_info()
            for page, rows, origins in zip((doc[0], doc[1]), ((0, 1), (2,)), ((73.43, 147.78), (73.43 if together else 60,)), strict=True):
                words = [w[4] for w in page.get_text('words') if w[4].startswith('Cell')]
                expected = [f'Cell{i}{j}{k}' for i in rows for j in range(2) for k in range(2)]
                if not together:
                    expected = expected + ['Cell200', 'Cell210'] if page.number == 0 else ['Cell201', 'Cell211']
                assert words == expected, (target, words)
                images = page.get_image_info()
                assert len(images) == 2*len(rows)
                assert all(abs(box['bbox'][1]-origins[i//2]) < .1 for i, box in enumerate(images))
            if minimum:
                page = doc[int(together)]
                fills = [d['rect'] for d in page.get_drawings() if d['fill'] and d['rect'].width > 85]
                assert sum(abs(box.height-min(minimum, 195)) < .2 for box in fills) >= 2, fills
        print('PASS', target.name, '18 pt marks, third row', 'kept together' if together else 'split at picture paragraphs')
    if not together:
        table_editor(reports, args.exe, path, split=True)


def inherited_table_fixture(source, path, mode):
    # Distribute the two edges between parent, child and direct table properties.
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if mode is None and part == 'word/settings.xml':
                data, count = re.subn(rb'<w:compatSetting\b[^>]*w:name="compatibilityMode"[^>]*/>', b'', data)
                assert count == 1
            if mode and part == 'word/document.xml':
                data = data.replace(b'<w:tblPr>', b'<w:tblPr><w:tblStyle w:val="OfficeTable"/>')
                if mode == 14:
                    data = data.replace(b'</w:tblPr>', b'<w:tblCellMar><w:right w:w="100" w:type="dxa"/>'
                                        b'</w:tblCellMar></w:tblPr>')
            if mode and part == 'word/styles.xml':
                data = data.replace(
                    b'</w:styles>',
                    b'<w:style w:type="table" w:styleId="OfficeTable">'
                    b'<w:name w:val="Office Table"/><w:basedOn w:val="BaseTable"/>'
                    b'<w:tblPr><w:tblCellMar><w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr>'
                    b'</w:style><w:style w:type="table" w:styleId="BaseTable">'
                    b'<w:name w:val="Base Table"/><w:tblPr><w:tblCellMar>'
                    b'<w:left w:w="240" w:type="dxa"/><w:right w:w="160" w:type="dxa"/>'
                    b'</w:tblCellMar></w:tblPr></w:style></w:styles>')
            dest.writestr(part, data)


def table_defaults_fixture(source, path, normal, edge, parent_first=False):
    # Remove the part, override and relationship together. A physical orphan
    # stylesWithEffects part must not affect a document without its relationship.
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            if part == 'word/settings.xml':
                continue
            data = src.read(part)
            if part == '[Content_Types].xml':
                data = re.sub(rb'<Override\b[^>]*PartName="/word/settings.xml"[^>]*/>', b'', data)
            if part == 'word/_rels/document.xml.rels':
                data = re.sub(rb'<Relationship\b[^>]*Type="[^"]+/settings"[^>]*/>', b'', data)
                if not normal:
                    data, count = re.subn(rb'<Relationship\b[^>]*Type="[^"]+/stylesWithEffects"[^>]*/>', b'', data)
                    assert count == 1
            if part == 'word/document.xml' and edge:
                mar = f'<w:tblCellMar><w:{edge} w:w="240" w:type="dxa"/></w:tblCellMar>'
                data = data.replace(b'</w:tblPr>', mar.encode() + b'</w:tblPr>')
            if part == 'word/styles.xml' and parent_first:
                data, count = re.subn(rb'(<w:style w:type="table" w:styleId="OfficeTable">.*?</w:style>)'
                                      rb'(<w:style w:type="table" w:styleId="BaseTable">.*?</w:style>)',
                                      rb'\2\1', data)
                assert count == 1
            dest.writestr(part, data)


def chained_table_fixture(source, path, order, *, indents=None, vertical=False, condition=None, direct=None, override=None):
    # A declares both edges, B overrides the right, C overrides the left.
    def style(name, parent, edges):
        props = ''.join(f'<w:{side} w:type="dxa" w:w="{width}"/>' for side, width in edges)
        base = f'<w:basedOn w:val="{parent}"/>' if parent else ''
        indent = ''
        if indents and name in indents:
            indent = f'<w:tblInd w:w="{indents[name]}" w:type="dxa"/>'
        if vertical and name == 'BaseTable':
            props = '<w:top w:type="dxa" w:w="120"/><w:bottom w:type="dxa" w:w="80"/>' + props
        if vertical and name == 'MidTable':
            props = '<w:bottom w:type="dxa" w:w="200"/>' + props
        rule = ''
        if condition and name == 'OfficeTable':
            rule = (f'<w:tblStylePr w:type="{condition}"><w:tcPr><w:tcMar>'
                    '<w:top w:type="dxa" w:w="400"/><w:left w:type="dxa" w:w="260"/>'
                    '</w:tcMar></w:tcPr></w:tblStylePr>')
        return (f'<w:style w:type="table" w:styleId="{name}"><w:name w:val="{name}"/>{base}'
                f'<w:tblPr>{indent}<w:tblCellMar>{props}</w:tblCellMar></w:tblPr>{rule}</w:style>')

    styles = {'a': style('BaseTable', '', [('left', 240), ('right', 160)]),
              'b': style('MidTable', 'BaseTable', [('right', 80)]),
              'c': style('OfficeTable', 'MidTable' if len(order) > 1 else '', [('left', 140)])}
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/styles.xml':
                data = re.sub(rb'<w:style w:type="table".*?</w:style>', b'', data)
                data = data.replace(b'</w:styles>', ''.join(styles[i] for i in order).encode() + b'</w:styles>')
            elif part == 'word/document.xml':
                data = re.sub(rb'<w:tblCellMar>.*?</w:tblCellMar>', b'', data)
                if direct is not None:
                    data = data.replace(b'<w:tblLayout', f'<w:tblInd w:w="{direct}" w:type="dxa"/><w:tblLayout'.encode())
                if override == 'bottom':
                    data = data.replace(b'</w:tblPr>', b'<w:tblCellMar><w:bottom w:type="dxa" w:w="0"/></w:tblCellMar></w:tblPr>')
                if override == 'cell':
                    data = data.replace(b'</w:tcPr>', b'<w:tcMar><w:top w:type="dxa" w:w="40"/></w:tcMar></w:tcPr>')
                if condition:
                    # Three adjacent rows, with a contrasting middle fill so the editor
                    # check can distinguish the shared borders at 150% DPI.
                    rows = re.findall(rb'<w:tr>.*?</w:tr>', data)
                    rows[1] = rows[1].replace(b'E3E5FF', b'FFE5D0')
                    flags = {'off': b' w:firstRow="0"', 'no-last': b' w:lastColumn="0"'}
                    look = b'<w:tblLook w:val="01E0"' + flags.get(override, b'') + b'/>'
                    data = (data.partition(b'<w:tr>')[0].replace(b'</w:tblPr>', look + b'</w:tblPr>') + b''.join(rows)
                            + b'</w:tbl><w:p/><w:sectPr>' + data.partition(b'<w:sectPr>')[2])
            dest.writestr(part, data)


def verify_table_chain(args, reports):
    native = runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native']
    for mode, case, expected, vertical in [(14, 'parent', 15, (6, 10)), (15, 'child', 6, (6, 10)),
                                           (14, 'zero', 0, (6, 10)), (15, 'direct', 10, (6, 10)),
                                           (0, 'bottom', 15, (6, 0)), (14, 'cell', 15, (2, 10))]:
        path = args.output / f'indents-{mode}-{case}.docx'
        indents = {'BaseTable': 300}
        if case in ('child', 'zero', 'direct'):
            indents['MidTable'] = 0 if case == 'zero' else 120
        source = args.output / (f'table-style{mode}.docx' if mode else 'parent-first.docx')
        chained_table_fixture(source, path, 'abc', indents=indents, vertical=True, override=case,
                              direct=200 if case == 'direct' else None)
        output = reports['export'](args.exe, path)
        points = default_table_positions(output, mode, (7, 4), indent=expected, vertical=vertical)
        table_editor(reports, args.exe, path)
        if args.office:
            ref = path.with_suffix('.word.pdf')
            native(path, ref)
            reference = default_table_positions(ref, mode, (7, 4), indent=expected, vertical=vertical)
            compare_chain(path, points, reference)

    for condition, override, active in [('firstRow', None, [0]), ('lastRow', None, [2]),
                                        ('firstCol', None, [0, 1, 2]), ('lastCol', None, [0, 1, 2]),
                                        ('nwCell', None, [0]), ('neCell', None, [0]),
                                        ('swCell', None, [2]), ('seCell', None, [2]),
                                        ('nwCell', 'off', []), ('seCell', 'no-last', []),
                                        ('band1Horz', None, []), ('band2Vert', None, []),
                                        ('firstRow', 'off', []), ('firstRow', 'cell', [0])]:
        path = args.output / f'conditional-{condition}-{override}.docx'
        chained_table_fixture(args.output / 'table-style15.docx', path, 'abc', indents={'BaseTable': 300},
                              vertical=True, condition=condition, override=override)
        output = reports['export'](args.exe, path)
        table_editor(reports, args.exe, path, adjacent=True)
        targets = [output]
        if args.office:
            targets.append(path.with_suffix('.word.pdf'))
            native(path, targets[-1])
        measured = []
        for target in targets:
            with pymupdf.open(target) as doc:
                page, = doc
                words = [w[:2] for w in page.get_text('words') if w[4].startswith('Cell')]
                images = [p['bbox'][:2] for p in page.get_image_info()]
                assert len(images) == 6 and len(words) == 12
                y = 73.43
                for i in range(3):
                    y += 2 if override == 'cell' else 20 if i in active else 6
                    for j in range(2):
                        left, top = images[2*i+j]
                        assert abs(left - (131.06 if i in active else 128.06) - j*110) < .1, (target, i, left)
                        assert abs(top-y) < .15, (target, i, top, y)
                    y += 62.38
                measured.append(words + images)
        if args.office:
            compare_chain(path, *measured)

    verify_collapsed_conditions(args, reports, native)
    verify_inherited_conditions(args, reports, native)


def verify_inherited_conditions(args, reports, native):
    source = args.output / 'conditional-firstRow-None.docx'
    # Each entry gives the active rows, top inset and x coordinate of the first picture.
    for case, condition, active, top, x, merge in [
        ('base', 'firstRow', (0,), 20, 131.06, ()),
        ('mid', 'firstRow', (0,), 20, 131.06, ()),
        ('mixed', 'firstRow', (0, 2), 20, 131.06, ()),
        ('same', 'firstRow', (0,), 30, 131.06, ()),
        ('both', 'firstRow', (0,), 20, 135.06, ()),
        ('vleft', 'firstRow', (0,), 20, 131.06, (0,)),
        ('vright', 'firstRow', (0,), 20, 131.06, (1,)),
        ('vfirst', 'firstCol', (0, 1, 2), 20, 131.06, (0,)),
        ('vlast', 'lastCol', (0, 1, 2), 20, 131.06, (1,)),
        ('vbot', 'lastRow', (2,), 20, 131.06, (1,)),
        ('vboth', 'firstRow', (0,), 20, 131.06, (0, 1)),
        ('vne', 'neCell', (0,), 20, 131.06, (1,)),
        ('vse', 'seCell', (2,), 20, 131.06, (1,)),
    ]:
        path = args.output / f'inherit-{case}.docx'
        start = 1 if condition in ('lastRow', 'seCell') else 0
        with ZipFile(source) as src, ZipFile(path, 'w') as dest:
            for part in src.namelist():
                data = src.read(part)
                if part == 'word/styles.xml':
                    rule = re.search(rb'<w:tblStylePr.*?</w:tblStylePr>', data).group()
                    if merge:
                        data = data.replace(rule, rule.replace(b'firstRow', condition.encode()))
                    else:
                        child = {'mixed': rule.replace(b'firstRow', b'lastRow'),
                                 'same': rule.replace(b'"400"', b'"600"'),
                                 'both': re.sub(rb'<w:top [^>]*/>', b'', rule).replace(b'"260"', b'"420"')}
                        data = data.replace(rule, child.get(case, b''))
                        name = b'MidTable' if case == 'mid' else b'BaseTable'
                        pos = data.index(b'</w:style>', data.index(b'w:styleId="'+name+b'"'))
                        data = data[:pos]+rule+data[pos:]
                if part == 'word/document.xml' and merge:
                    rows = re.findall(rb'<w:tr>.*?</w:tr>', data)
                    for i, row in enumerate(rows[start:start+2]):
                        cells = re.findall(rb'<w:tc>.*?</w:tc>', row)
                        updated = row
                        for k in merge:
                            before, _, after = cells[k].partition(b'</w:tcPr>')
                            replacement = (b'<w:vMerge/></w:tcPr><w:p/></w:tc>' if i else
                                           b'<w:vMerge w:val="restart"/></w:tcPr>'+after)
                            updated = updated.replace(cells[k], before+replacement)
                        data = data.replace(row, updated)
                dest.writestr(part, data)
        targets = [reports['export'](args.exe, path)]
        if args.office:
            targets.append(path.with_suffix('.word.pdf'))
            native(path, targets[-1])
        samples = {'vleft': [(195, 'E3E5FF'), (205, 'FFE5D0'), (215, 'E3E5FF')],
                   'vboth': [(125, 'E3E5FF'), (137, 'FFE5D0'), (155, 'E3E5FF')]}.get(case)
        if samples:
            check_merge_editor(reports, args.exe, path, 349, samples)
        measured = []
        for target in targets:
            with pymupdf.open(target) as doc:
                page, = doc
                images = [p['bbox'][:2] for p in page.get_image_info()]
                words = [w[:2] for w in page.get_text('words') if w[4].startswith('Cell')]
                assert len(images) == 6-len(merge) and len(words) == 2*len(images)
                if samples:
                    check_merge_fill(page, samples)
                index = 0
                y = 73.43
                for i in range(3):
                    if len(merge) == 2 and i == start+1:
                        continue
                    y += top if i in active else 6
                    for j in range(2):
                        if i == start+1 and j in merge:
                            continue
                        left, actual = images[index]
                        index += 1
                        assert abs(left-(x if i in active else 128.06)-110*j) < .1, (target, left)
                        assert abs(actual-y) < .15, (target, actual, y)
                    y += 62.38
                measured.append(words+images)
        if args.office:
            compare_chain(path, *measured)
    verify_merge_pages(args, reports, native)


def check_merge_fill(page, samples):
    pixmap = page.get_pixmap()
    for y, color in samples:
        pixel = pixmap.pixel(80, y)
        assert max(abs(a-b) for a, b in zip(pixel, bytes.fromhex(color))) <= 2, (y, pixel, color)


def check_merge_editor(reports, exe, path, top, samples, *, last_page=False):
    name = path.stem + '-editor'
    scroll = 'wait 700\nkeydown 35 1\nkeyup 35 1\n' if last_page else ''
    reports['ui'](exe, path, name, scroll + f'wait 700\nredraw full\ndump pixels {name}.raw 0 0 1920 1182\n')
    raw = path.with_name(name + '.raw').read_bytes()
    image = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
    if last_page:
        for x, y in [(150, 110), (260, 110), (258, 178), (148, 246), (258, 246)]:
            pixel = image.getpixel((417 + 2*x, top + 2*y))
            assert bytes(pixel).hex().upper() == '10685F', (name, x, y, pixel)
    for y, color in samples:
        for dy in (0, 1):
            pixel = image.getpixel((417 + 2*80, top + 2*y + dy))
            assert bytes(pixel).hex().upper() == color, (name, y, pixel, color)
    print('PASS', name, 'merged fill at both insets and across the body')


def verify_merge_pages(args, reports, native):
    # Same table, first with the break just after the merged area, then through it.
    for height, counts, header in [(6100, [3, 2], False), (4800, [2, 1, 2], False),
                                   (14000, [5], True), (6100, [3, 2], True), (4800, [2, 1, 2], True)]:
        prefix = 'merged-header' if header else 'merged-pages'
        path = args.output / f'{prefix}-{height}.docx'
        with ZipFile(args.output / 'inherit-vleft.docx') as src, ZipFile(path, 'w') as dest:
            for part in src.namelist():
                data = src.read(part)
                if part == 'word/document.xml':
                    data = data.replace(b'w:h="14000"', f'w:h="{height}"'.encode())
                    data = data.replace(b'<w:tr>', b'<w:tr><w:trPr><w:cantSplit/></w:trPr>')
                    if header:
                        data = data.replace(b'<w:cantSplit/>', b'<w:cantSplit/><w:tblHeader/>', 1)
                dest.writestr(part, data)
        samples = [(62, 'FFE5D0'), (85, 'E3E5FF'), (123, 'FFE5D0')]
        if height == 4800:
            check_merge_editor(reports, args.exe, path, 853, samples)
        targets = [reports['export'](args.exe, path)]
        if args.office:
            targets.append(path.with_suffix('.word.pdf'))
            native(path, targets[-1])
        measured = []
        for target in targets:
            points = []
            with pymupdf.open(target) as doc:
                # Word sometimes adds a blank final page after the table when a merge crosses the header.
                if header and target != targets[0] and len(doc) == len(counts)+1:
                    assert not doc[-1].get_text().strip() and not doc[-1].get_image_info()
                else:
                    assert len(doc) == len(counts), (target, len(doc))
                labels = []
                for i in range(len(counts)):
                    page = doc[i]
                    images = [p['bbox'][:2] for p in page.get_image_info()]
                    words = [w for w in page.get_text('words') if w[4].startswith('Cell')]
                    assert len(images) == counts[i] and len(words) == counts[i]*2, (target, i, words)
                    labels.extend(w[4] for w in words)
                    points.extend(images + [w[:2] for w in words])
                    if height == 4800 and i == 1:
                        check_merge_fill(page, samples)
                assert labels == [f'Cell{i}{j}{k}' for i in range(3) for j in range(2)
                                  if (i, j) != (1, 0) for k in range(2)]
            measured.append(points)
        if args.office:
            compare_chain(path, *measured)
    verify_merged_headers(args, reports, native)


def verify_merged_headers(args, reports, native):
    # A merge from the first (header) row into the second row causes Word to
    # repeat both rows, provided the pair and a body row fit on a fresh page.
    for height, capacity in [(8000, 1), (10000, 3)]:
        path = args.output / f'merged-long-{height}.docx'
        with ZipFile(args.output / 'merged-header-6100.docx') as src, ZipFile(path, 'w') as dest:
            for part in src.namelist():
                data = src.read(part)
                if part == 'word/document.xml':
                    data = data.replace(b'w:h="6100"', f'w:h="{height}"'.encode())
                    last = re.findall(rb'<w:tr>.*?</w:tr>', data)[-1]
                    copies = []
                    for i in range(3, 9):
                        row = last.replace(b'Cell2', f'Cell{i}'.encode())
                        for j in (1, 2):
                            row = row.replace(f'wp:docPr id="{4+j}"'.encode(), f'wp:docPr id="{2*i+j}"'.encode())
                        copies.append(row)
                    data = data.replace(last, last+b''.join(copies))
                dest.writestr(part, data)
        # After Ctrl+End the last table row is anchored at the same screen position
        # for both heights. The repeated header must still contain its two pictures
        # in the first row and a third beside the continuation.
        check_merge_editor(reports, args.exe, path, 600,
                           [(65, 'E3E5FF'), (195, 'E3E5FF'), (205, 'FFE5D0'), (215, 'E3E5FF'),
                            (270, 'E3E5FF'), (281, 'FFFFFF')], last_page=True)
        targets = [reports['export'](args.exe, path)]
        if args.office:
            targets.append(path.with_suffix('.word.pdf'))
            native(path, targets[-1])
        measured = []
        for target in targets:
            points = []
            with pymupdf.open(target) as doc:
                for page, first in zip(doc, range(2, 9, capacity), strict=True):
                    check_merge_fill(page, [(195, 'E3E5FF'), (205, 'FFE5D0'), (215, 'E3E5FF')])
                    rows = [0, 1, *range(first, min(9, first+capacity))]
                    words = [w for w in page.get_text('words') if w[4].startswith('Cell')]
                    expected = [f'Cell{i}{j}{k}' for i in rows for j in range(2) if (i, j) != (1, 0) for k in range(2)]
                    assert [w[4] for w in words] == expected, (target, page.number, words)
                    images = [p['bbox'][:2] for p in page.get_image_info()]
                    assert 2*len(images) == len(words), (target, page.number, images)
                    points.extend(images+[w[:2] for w in words])
            measured.append(points)
        if args.office:
            compare_chain(path, *measured)


def verify_collapsed_conditions(args, reports, native):
    source = args.output / 'conditional-firstRow-None.docx'
    all_rules = ('firstCol', 'lastCol', 'firstRow', 'lastRow', 'nwCell', 'neCell', 'swCell', 'seCell')
    for rows, columns, rules, tops, merged in [
        (3, 1, ('firstCol', 'lastCol'), (10, 10, 10), ()),
        (3, 1, ('firstRow', 'nwCell'), (15, 6, 6), ()),
        (3, 1, ('lastRow', 'swCell'), (6, 6, 15), ()),
        (1, 1, ('neCell', 'nwCell'), (15,), ()),
        (1, 1, ('firstRow', 'lastRow'), (10,), ()),
        (1, 1, ('lastCol',), (10,), ()),
        (1, 2, ('firstCol', 'lastCol'), (15,), ()),
        (1, 2, ('firstRow', 'nwCell'), (10,), ()),
        (3, 2, all_rules, (30, 15, 45), (0,)),
        (3, 2, all_rules, (35, 10, 45), (1,)),
        (3, 2, all_rules, (35, 15, 40), (2,)),
        (3, 2, all_rules, (30, 10, 40), (0, 1, 2)),
        (3, 2, ('firstRow', 'nwCell'), (15, 6, 6), (0,)),
        (3, 2, ('lastRow', 'swCell'), (6, 6, 15), (2,)),
        (3, 2, ('lastCol',), (10, 10, 10), (1,)),
        (3, 2, ('neCell',), (10, 6, 6), (0,)),
    ]:
        prefix = 'span'+''.join(map(str, merged)) if merged else 'edge'
        path = args.output / f"{prefix}-{rows}x{columns}-{'-'.join(rules)}.docx"
        with ZipFile(source) as src, ZipFile(path, 'w') as dest:
            for part in src.namelist():
                data = src.read(part)
                if part == 'word/styles.xml':
                    rule = re.search(rb'<w:tblStylePr.*?</w:tblStylePr>', data).group()
                    data = data.replace(rule, b''.join(
                        rule.replace(b'firstRow', name.encode()).replace(b'"400"', f'"{200+i*100}"'.encode())
                        for i, name in enumerate(rules)))
                if part == 'word/document.xml':
                    for i, row in enumerate(re.findall(rb'<w:tr>.*?</w:tr>', data)):
                        if i in merged:
                            cell = row.split(b'</w:tc>')[0].replace(
                                b'<w:tcW w:w="2200" w:type="dxa"/>',
                                b'<w:tcW w:w="4400" w:type="dxa"/><w:gridSpan w:val="2"/>')
                            data = data.replace(row, cell+b'</w:tc></w:tr>')
                    for row in re.findall(rb'<w:tr>.*?</w:tr>', data)[rows:]:
                        data = data.replace(row, b'')
                    if columns == 1:
                        data = re.sub(rb'(<w:gridCol [^>]*/>)<w:gridCol [^>]*/>', rb'\1', data)
                        data = re.sub(rb'(</w:tc>)<w:tc>.*?</w:tc>', rb'\1', data)
                        data = data.replace(b'w:w="4400"', b'w:w="2200"')
                dest.writestr(part, data)
        targets = [reports['export'](args.exe, path)]
        if args.office:
            targets.append(path.with_suffix('.word.pdf'))
            native(path, targets[-1])
        measured = []
        for target in targets:
            with pymupdf.open(target) as doc:
                page, = doc
                pictures = [p['bbox'][:2] for p in page.get_image_info()]
                words = [w[:2] for w in page.get_text('words') if w[4].startswith('Cell')]
                assert len(pictures) == rows*columns-len(merged) and len(words) == 2*len(pictures)
                y = 73.43
                index = 0
                for i, top in enumerate(tops):
                    y += top
                    for j in range(1 if i in merged else columns):
                        x, actual = pictures[index]
                        index += 1
                        offset = 55 if i in merged else 110*j
                        assert abs(x-(128.06 if top == 6 else 131.06)-offset) < .1, (target, x)
                        assert abs(actual-y) < .15, (target, actual, y)
                    y += 62.38
                measured.append(words + pictures)
        if args.office:
            compare_chain(path, *measured)


def compare_chain(path, points, reference):
    dx, dy = [max(abs(a[k]-b[k]) for a, b in zip(points, reference, strict=True)) for k in (0, 1)]
    assert dx < .25 and dy < .4, (path, dx, dy)
    print(f'PASS {path.name} inherited and conditional margins, x {dx:.3f} pt, y {dy:.3f} pt')


def custom_default_fixture(source, path, name, indent, direct):
    margins = ('<w:tblCellMar><w:left w:w="220" w:type="dxa"/><w:right w:w="160" w:type="dxa"/>'
               '</w:tblCellMar>') if indent else ''
    offset = '<w:tblInd w:w="300" w:type="dxa"/>' if indent else ''
    # TableNormal is also a valid ID for an unrelated user-defined style.
    style = (f'<w:style w:type="table" w:styleId="TableNormal" w:default="1"><w:name w:val="{name}"/>'
             f'<w:tblPr>{offset}{margins}</w:tblPr></w:style>')
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/styles.xml':
                assert b'<w:style w:type="table"' not in data
                data = data.replace(b'</w:styles>', style.encode() + b'</w:styles>')
            elif part == 'word/document.xml' and direct:
                data = data.replace(b'<w:tblLayout', b'<w:tblInd w:w="100" w:type="dxa"/><w:tblLayout')
            dest.writestr(part, data)


def default_table_positions(path, mode, style_edges=None, marked=False, normal=True, edge=None, indent=None, vertical=(0, 0)):
    with pymupdf.open(path) as doc:
        page, = doc
        words = [w for w in page.get_text('words') if w[4].startswith('Cell')]
        assert [w[4] for w in words] == [f'Cell{i}{j}{k}' for i in range(3) for j in range(2) for k in range(2)]
        pictures = [img['bbox'] for img in page.get_image_info()]
        assert len(pictures) == 6
        default = 5.4 if normal else .5
        pad_left, pad_right = style_edges or (12 if edge == 'left' else default, 12 if edge == 'right' else default)
        starts = (60, 70, 80) if mode == 15 else (60 if style_edges or not normal else 60-pad_left, 70, 80+pad_left)
        if indent is not None:
            starts = (60 + indent - (0 if mode == 15 else pad_left), *starts[1:])
        for i, left in enumerate(starts):
            assert abs(words[4*i][0] - left - pad_left) < .15
            assert abs(words[4*i+2][2] - (left+220-pad_right)) < .25
            for j in range(2):
                x, y = pictures[2*i+j][:2]
                assert abs(x - left - 110*j - 51.56 - (pad_left-pad_right)/2) < .1
                assert abs(y - 73.43 - vertical[0] - i*((74.35 if marked else 65.8) + sum(vertical))) < .35, (path, i, y)
        return [w[:2] for w in words] + [box[:2] for box in pictures]


def table_editor(reports, exe, path, split=False, adjacent=False):
    name = path.stem + '-editor'
    # Ctrl+End brings the complete second fragment into view on the short page.
    scroll = 'wait 700\nkeydown 35 1\nkeyup 35 1\n' if split else ''
    reports['ui'](exe, path, name, scroll + f'wait 700\nredraw full\ndump pixels {name}.raw 0 0 1920 1182\n')
    raw = path.with_name(name + '.raw').read_bytes()
    image = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
    # Page origins at 150% DPI in the isolated desktop. Compare both outer
    # grid edges and inline images so the text-area clip cannot hide a margin.
    origins = (289, 944) if split else (349,)
    with pymupdf.open(path.with_suffix('.pdf')) as pdf:
        rows, pictures = [], []
        for page, top in zip(pdf, origins, strict=True):
            cells = [p['rect'] for p in page.get_drawings() if p['fill']]
            assert len(cells) == (6 if page.number == 0 else 2)
            rows.extend((top, cells[i] | cells[i+1]) for i in range(0, len(cells), 2))
            pictures.extend((top, p['bbox']) for p in page.get_image_info())
        assert len(pictures) == 6
        groups = [(rows, ['#E3E5FF']), (pictures, ['#ECB75B', '#10685F'])]
        if adjacent:
            groups[0] = (rows[::2], ['#E3E5FF'])
            groups.append((rows[1::2], ['#FFE5D0']))
        for boxes, colors in groups:
            for top, (x0, y0, x1, y1) in boxes:
                x, y = round(417 + x0*2), round(top + y0*2)
                w, h = round((x1-x0)*2), round((y1-y0)*2)
                region = image.crop((x-8, y-8, x+w+8, y+h+8))
                # Include the gold stripe. Scaling blends its boundary into the green fill.
                mask = Image.new('L', region.size)
                for color in colors:
                    diff = ImageChops.difference(region, Image.new('RGB', region.size, color))
                    ink = diff.convert('L').point(lambda n: 0 if n else 255)
                    assert ink.getbbox(), (name, color)
                    mask = ImageChops.lighter(mask, ink)
                box = mask.getbbox()
                expected = (8, 8, w+8, h+8)
                assert box and max(abs(a-b) for a, b in zip(box, expected)) <= 2, (name, box, expected)
    print('PASS', name, len(rows), 'table rows and six inline images within 2 px of PDF')


def origin_fixture(source, path, mode):
    positions = [('left', 0), ('center', 0), ('right', 0), ('left', 340), ('left', -160),
                 ('right', 260), ('center', 280)]
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/settings.xml':
                assert b'w:name="compatibilityMode"' in data
                data = data.replace(b'w:val="14"', f'w:val="{mode}"'.encode())
            if part == 'word/document.xml':
                xml = data.decode()
                body = []
                for j, (align, indent) in enumerate(positions):
                    props = f'<w:jc w:val="{align}"/><w:tblInd w:type="dxa" w:w="{indent}"/>'
                    table = re.search('<w:tbl>.*?</w:tbl>', xml).group().split('</w:tr>')[0] + '</w:tr></w:tbl>'
                    table = table.replace('<w:tblLayout', props+'<w:tblLayout').replace('4600', '3000')
                    table = table.replace('3000" w:hRule', '740" w:hRule')
                    text = ('</w:tcPr><w:p><w:pPr><w:spacing w:after="0"/></w:pPr>'
                            f'<w:r><w:t>Table{j}</w:t></w:r></w:p></w:tc>')
                    body.extend([re.sub('</w:tcPr>.*?</w:tc>', text, table), '<w:p/>'])
                data = (xml.partition('<w:body>')[0] + '<w:body>' + ''.join(body) + '<w:sectPr>' +
                        xml.partition('<w:sectPr>')[2]).encode()
            dest.writestr(part, data)


def inset_fixture(source, path, mode):
    """Three table alignments, five combinations of cell overrides and three paragraph alignments."""
    with ZipFile(source) as src, ZipFile(path, 'w') as dest:
        for part in src.namelist():
            data = src.read(part)
            if part == 'word/settings.xml':
                assert b'w:name="compatibilityMode"' in data
                data = data.replace(b'w:val="14"', f'w:val="{mode}"'.encode())
            if part == 'word/document.xml':
                xml = data.decode()
                image = re.search('<w:r><w:drawing>.*?</w:drawing></w:r>', xml).group()
                image = image.replace('1524000', '1016000').replace('457200', '152400')
                body = [xml.partition('<w:body>')[0], '<w:body>']
                index = 0
                for align in ('left', 'center', 'right'):
                    body.append(f'<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="3200"/><w:jc w:val="{align}"/>'
                                '<w:tblInd w:type="dxa" w:w="0"/><w:tblLayout w:type="fixed"/><w:tblCellMar>'
                                '<w:top w:w="60" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
                                '<w:bottom w:w="60" w:type="dxa"/><w:right w:w="340" w:type="dxa"/>'
                                '</w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="3200"/></w:tblGrid>')
                    for left, right in [(-1, -1), (400, 40), (0, 0), (-1, 500), (660, -1)]:
                        edges = ''.join(f'<w:{side} w:w="{value}" w:type="dxa"/>'
                                        for side, value in [('left', left), ('right', right)] if value >= 0)
                        margins = f'<w:tcMar>{edges}</w:tcMar>' if edges else ''
                        body.append('<w:tr><w:tc><w:tcPr><w:tcW w:w="3200" w:type="dxa"/>'
                                    f'<w:shd w:fill="DCEFF6"/>{margins}</w:tcPr>')
                        for jc in ('left', 'center', 'right'):
                            body.append('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="300" '
                                        f'w:lineRule="exact"/><w:jc w:val="{jc}"/></w:pPr>'
                                        f'<w:r><w:t>{jc[0].upper()}{index:02}</w:t></w:r></w:p>')
                        if index % 5 != 4:
                            picture = image.replace('wp:docPr id="1"', f'wp:docPr id="{index+1}"')
                            body.append('<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="360" '
                                        f'w:lineRule="exact"/><w:jc w:val="right"/></w:pPr>{picture}</w:p>')
                        body.append('</w:tc></w:tr>')
                        index += 1
                    body.append('</w:tbl><w:p/>')
                body.append('<w:sectPr><w:pgSz w:w="9000" w:h="26000"/><w:pgMar w:top="1200" w:left="1200" '
                            'w:right="1200" w:bottom="1200"/></w:sectPr></w:body></w:document>')
                data = ''.join(body).encode()
            dest.writestr(part, data)


def inset_positions(pdf, mode):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 1
        words = doc[0].get_text('words')
        pictures = [image['bbox'] for image in doc[0].get_image_info()]
        assert [w[4] for w in words] == [f'{name}{i:02}' for i in range(15) for name in 'LCR']
        assert len(pictures) == 12
        for i in range(15):
            left, center, right = words[3*i:3*i+3]
            pad, end = [(5, 17), (20, 2), (0, 0), (5, 25), (33, 17)][i % 5]
            grid = ([55, 145, 230+pad] if mode == 14 else [60, 145, 230])[i//5]
            assert abs(left[0]-grid-pad) < .25 and abs(right[2]-grid-160+end) < .3, (pdf, left, right)
            assert abs((center[0]+center[2]) - (left[0]+right[2])) < .35
            if i % 5 != 4:
                frame = pictures[4*(i//5)+i%5]
                assert abs(frame[2]-grid-160+end) < .1 and abs(frame[2]-frame[0]-80) < .1
                assert right[3] < frame[1] and frame[3] < words[3*i+3][1], (pdf, frame)
        return [w[0] for w in words], [p[0] for p in pictures]


def origins(pdf, mode):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 1
        words = doc[0].get_text('words')
        assert [w[4] for w in words] == [f'Table{i}' for i in range(7)], words
        expected = [60, 110, 160, 77, 52, 160, 110] if mode == 14 else [65, 110, 155, 82, 57, 155, 110]
        assert max(abs(w[0] - x) for w, x in zip(words, expected)) < .15, (pdf, words)
        return [w[0] for w in words]


def cell_positions(pdf):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 1
        page = doc[0]
        boxes = [i['bbox'] for i in page.get_image_info()]
        words = [(w[1], w[0], w[4]) for w in page.get_text('words') if not w[4].isdigit()]
        assert words == sorted(words), (pdf, 'fixed pictures and captions out of reading order', words)
        assert len(boxes) == 12 and len(words) == 17
        for i, box in enumerate(boxes):
            expected = [77.4, 120.2, 144.2, 168.2][i % 4] + 166 * (i // 4)
            assert abs(box[3] - expected) < .05 and abs(box[3]-box[1]-36) < .05, (pdf, box, expected)
        print('PASS', pdf.name, '12 fixed inline pictures in top, centered and bottom-aligned cells')
        return boxes, words


def fit_positions(pdf, wide, *, native=False):
    with pymupdf.open(pdf) as doc:
        assert len(doc) == 1, (pdf, len(doc))
        page = doc[0]
        boxes = [i['bbox'] for i in page.get_image_info()]
        bottoms = ([96, 152, 234.86, 290.86, 326.86, 380.28] if wide else
                   [74.4, 112.4, 150.4, 202.8, 268.4, 336.4, 423.6, 477.2, 501.2, 525.2, 586, 644.95, 703.91, 762.86])
        for (x, y, right, bottom), end in zip(boxes, bottoms, strict=True):
            assert max(abs(right-x-120), abs(bottom-y-36), abs(bottom-end)) < .1, (pdf, boxes)
        # Image metadata alone cannot tell whether the picture obscures the previous caption.
        pix = page.get_pixmap(matrix=pymupdf.Matrix(2, 2))
        def teal(x, y):
            r, g, b = pix.pixel(round(2*x), round(2*y))
            return g > r+50 and b > r+50
        clips = [(360.28, 380.28)] if wide else [(60, 74.4), (98, 112.4), (136, 150.4)]
        # Word can overpaint a preceding row inside the same paragraph. The editor must keep
        # a gap between successive frames, while matching Word's baseline and paragraph height.
        if not native and not wide:
            clips.extend([(458, 477.2), (482, 501.2)])
        for top, bottom in clips:
            assert not teal(110, top-2) and teal(110, top+1) and teal(110, bottom-2) and not teal(110, bottom+1), (pdf, top)
        if wide:
            assert teal(178, 373), 'picture clipped horizontally at the paragraph margin'
        words = [(w[4], w[0], w[1]) for w in page.get_text('words') if w[4] in ('Test', 'After')]
        xs = [x for name, x, _ in words if name == 'Test']
        assert len(words) == (9 if wide else 29), (pdf, words)
        assert max(abs(a-b) for a, b in zip(xs[-4:], [60]*4 if wide else [180, 220, 240, 276])) < .25, xs
        print('PASS', pdf.name, len(boxes), 'original-size pictures, exact line clips and text positions')
        return boxes, words


def styled_editor(reports, exe, path):
    reports['ui'](exe, path, 'styled-editor', 'wait 700\nredraw full\ndump pixels styled-editor.raw 0 0 1920 1182\n')
    raw = path.with_name('styled-editor.raw').read_bytes()
    image = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
    image.save(path.with_name('styled-editor.png'))
    # At 150% DPI the narrow page starts at x=509, with 120 px of left margin.
    # Both words must continue beyond the last change of format on their first line.
    for baseline, right in ((562, 293), (589, 131), (844, 297), (871, 130)):
        line = image.crop((630, baseline-21, 960, baseline+4))
        ink = line.convert('L').point(lambda n: 255 if n < 55 else 0)
        bounds = ink.getbbox()
        assert bounds and abs(bounds[2]-right) <= 3 and 18 <= bounds[3] <= 22, (baseline, bounds)
    print('PASS editor wrapped color, bold and italic words at 150% DPI')


def fixed_editor(reports, exe, path):
    reports['ui'](exe, path, 'fixed-editor', 'wait 700\nredraw full\ndump pixels fixed-editor.raw 0 0 1920 1182\n')
    raw = path.with_name('fixed-editor.raw').read_bytes()
    image = Image.frombytes('RGB', (1920, 1182), raw[24:], 'raw', 'BGRX')
    image.save(path.with_name('fixed-editor.png'))
    for top in (469, 545, 621):
        region = image.crop((150, top-12, 1750, top+41))
        diff = ImageChops.difference(region, Image.new('RGB', region.size, '#10685F'))
        bounds = diff.convert('L').point(lambda n: 0 if n else 255).getbbox()
        assert bounds and abs(bounds[2]-bounds[0]-227) < 3 and abs(bounds[1]-12) < 3 and abs(bounds[3]-41) < 3, bounds
    print('PASS editor fixed line clipping at 150% DPI')


def verify(args):
    args.output.mkdir(parents=True)
    path = args.output / 'inline.docx'
    fixture(path)
    reports = runpy.run_path(str(TESTS / 'smoke_office_reports.py'))
    verify_aligned_tabs(args, reports, path)
    broken = args.output / 'breaks.docx'
    breaks_fixture(path, broken)
    blank = args.output / 'blank.docx'
    blank_fixture(broken, blank)
    cases = [(broken, breaks_positions), (blank, blank_positions)]
    for kind in ('auto', 'break', 'prefix', 'images', 'oversize', 'keep'):
        tall = args.output / f'tall-{kind}.docx'
        tall_cell_fixture(path, tall, kind)
        cases.append((tall, lambda pdf, mode=kind: tall_cell_positions(pdf, mode)))
    for source, positions_for in cases:
        boxes, words = positions_for(reports['export'](args.exe, source))
        if source.stem == 'tall-auto':
            tall_cell_editor(reports, args.exe, source, boxes)
        if not args.office:
            continue
        reference = args.output / f'{source.stem}-word.pdf'
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](source, reference)
        expected, text = positions_for(reference)
        shift = max(abs(a-b) for x, y in zip(boxes, expected, strict=True) for a, b in zip(x, y))
        delta = max((abs(a-b) for x, y in zip(words, text, strict=True) for a, b in zip(x, y)), default=0)
        assert shift < .1 and delta < .25, (shift, delta)
        print(f'PASS Word {source.stem} maximum displacement pictures {shift:.3f} pt, words {delta:.3f} pt')
    actual = frames(reports['export'](args.exe, path))
    editor(reports, args.exe, path, actual[:3])
    mixed = args.output / 'mixed.docx'
    mixed_fixture(path, mixed)
    positions = mixed_positions(reports['export'](args.exe, mixed))
    with pymupdf.open(mixed.with_suffix('.pdf')) as doc:
        boxes = [item['bbox'] for item in doc[0].get_image_info()][:10]
        texts = [s['origin'] for b in doc[0].get_text('dict')['blocks'] for ln in b.get('lines', [])
                 for s in ln['spans'] if s['text'].strip()][:10]
    editor(reports, args.exe, mixed, boxes, texts)
    for wide in (False, True):
        fit = args.output / ('wide.docx' if wide else 'fixed.docx')
        fit_fixture(path, fit, wide)
        boxes, words = fit_positions(reports['export'](args.exe, fit), wide)
        if not wide:
            fixed_editor(reports, args.exe, fit)
        if args.office:
            ref = fit.with_name(fit.stem+'-word.pdf')
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](fit, ref)
            native_boxes, native_words = fit_positions(ref, wide, native=True)
            assert [w[0] for w in words] == [w[0] for w in native_words]
            displacement = max(abs(x-y) for a, b in zip(boxes, native_boxes) for x, y in zip(a, b))
            text = max(abs(x-y) for a, b in zip(words, native_words) for x, y in zip(a[1:], b[1:]))
            assert displacement < .1 and text < .25, (displacement, text)
            print(f'PASS {fit.name} maximum displacement {displacement:.3f} pt for pictures, {text:.3f} pt for words')
    cell = args.output / 'fixed-cell.docx'
    cell_fixture(args.output / 'fixed.docx', cell)
    boxes, words = cell_positions(reports['export'](args.exe, cell))
    if args.office:
        ref = args.output / 'fixed-cell-word.pdf'
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](cell, ref)
        ref_boxes, ref_words = cell_positions(ref)
        assert [w[2] for w in words] == [w[2] for w in ref_words]
        assert max(abs(a[0]-b[0]) for a, b in zip(boxes, ref_boxes)) < .1
        delta = max(abs(a[0]-b[0]) for a, b in zip(words, ref_words))
        dx = max(abs(a[1]-b[1]) for a, b in zip(words, ref_words))
        assert delta < .25 and dx < .25, (delta, dx)
        print(f'PASS fixed cell text displacement x {dx:.3f} pt, y {delta:.3f} pt, PDF reading order')
    marked = args.output / 'mark.docx'
    default_table_fixture(path, marked, 14, marked=True)
    points = default_table_positions(reports['export'](args.exe, marked), 14, marked=True)
    table_editor(reports, args.exe, marked)
    if args.office:
        ref = args.output / 'mark-word.pdf'
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](marked, ref)
        reference = default_table_positions(ref, 14, marked=True)
        dy = max(abs(a[1]-b[1]) for a, b in zip(points, reference, strict=True))
        assert dy < .4, dy
        print(f'PASS 18 pt paragraph marks between tables, maximum y error {dy:.3f} pt')
    for keep in (True, False):
        check_mark_pages(args, reports, path, keep)
    for minimum in (20, 66, 230):
        check_mark_pages(args, reports, path, False, minimum)
    for column in (0, 1):
        check_mark_pages(args, reports, path, False, keep_col=column)
    for mode in (14, 15):
        plain = args.output / f'defaults{mode}.docx'
        default_table_fixture(path, plain, mode)
        points = default_table_positions(reports['export'](args.exe, plain), mode)
        table_editor(reports, args.exe, plain)
        if args.office:
            ref = args.output / f'defaults{mode}-word.pdf'
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](plain, ref)
            reference = default_table_positions(ref, mode)
            dx, dy = [max(abs(a[k]-b[k]) for a, b in zip(points, reference, strict=True)) for k in (0, 1)]
            assert dx < .25 and dy < .4, (dx, dy)
            print(f'PASS mode {mode} default table margins and line spacing, x {dx:.3f} pt, y {dy:.3f} pt')
        path_mode = args.output / f'origin{mode}.docx'
        origin_fixture(cell, path_mode, mode)
        xs = origins(reports['export'](args.exe, path_mode), mode)
        if args.office:
            ref = args.output / f'origin{mode}-word.pdf'
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path_mode, ref)
            native = origins(ref, mode)
            dx = max(abs(x-y) for x, y in zip(xs, native))
            assert dx < .15
            print(f'PASS mode {mode} signed indents, center and right alignment, maximum displacement {dx:.3f} pt')
        inset = args.output / f'pad{mode}.docx'
        inset_fixture(cell, inset, mode)
        text_x, picture_x = inset_positions(reports['export'](args.exe, inset), mode)
        if args.office:
            ref = args.output / f'pad{mode}-word.pdf'
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](inset, ref)
            native_x, frame_x = inset_positions(ref, mode)
            dx = max(abs(x-y) for x, y in zip(text_x, native_x, strict=True))
            pic = max(abs(x-y) for x, y in zip(picture_x, frame_x, strict=True))
            assert dx < .25 and pic < .1, (dx, pic)
            print(f'PASS mode {mode} asymmetric cell insets, 45 words x {dx:.3f} pt, 12 pictures x {pic:.3f} pt')
    cases = [('implicit', None, True, None, None), ('table-style14', 14, True, None, (12, 5)),
             ('table-style15', 15, True, None, (12, 4))]
    cases += [(f'no-settings-{normal}-{edge}', 0, normal, edge, None)
              for normal in (True, False) for edge in (None, 'left', 'right')]
    cases += [('child-first', 0, True, None, (0, 5)), ('parent-first', 0, True, None, (12, 5))]
    cases += [(f'chain-{mode}-{order}', mode, True, None, (7, right))
              for mode, order, right in [(0, 'c', 0), (0, 'abc', 4), (0, 'cba', 0), (14, 'cba', 4)]]
    for name, mode, normal, edge, style_edges in cases:
        table_doc = args.output / f'{name}.docx'
        if name.startswith('chain-'):
            source = args.output / ('table-style14.docx' if mode else 'child-first.docx')
            chained_table_fixture(source, table_doc, name.split('-')[-1])
        elif mode == 0:
            source = args.output / ('table-style14.docx' if style_edges else 'defaults14.docx')
            table_defaults_fixture(source, table_doc, normal, edge, parent_first=name == 'parent-first')
        else:
            inherited_table_fixture(args.output / f'defaults{mode or 14}.docx', table_doc, mode)
        exported = reports['export'](args.exe, table_doc)
        points = default_table_positions(exported, mode, style_edges, normal=normal, edge=edge)
        table_editor(reports, args.exe, table_doc)
        if args.office:
            reference_path = args.output / f'{name}-word.pdf'
            runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](table_doc, reference_path)
            reference = default_table_positions(reference_path, mode, style_edges, normal=normal, edge=edge)
            dx, dy = [max(abs(a[k]-b[k]) for a, b in zip(points, reference, strict=True)) for k in (0, 1)]
            assert dx < .25 and dy < .4, (name, dx, dy)
            print(f'PASS {name} table margins, x {dx:.3f} pt, y {dy:.3f} pt')
    for mode in (0, 15):
        source = args.output / ('defaults15.docx' if mode else 'no-settings-False-None.docx')
        for case, label, edges, indent in [('cn', '普通表格', None, None), ('empty', 'Custom', (0, 0), None),
                                           ('style', 'Custom', (11, 8), 15), ('direct', 'Custom', (11, 8), 5)]:
            path_default = args.output / f'default-{mode}-{case}.docx'
            custom_default_fixture(source, path_default, label, indent is not None, case == 'direct')
            output = reports['export'](args.exe, path_default)
            points = default_table_positions(output, mode, edges, indent=indent)
            table_editor(reports, args.exe, path_default)
            if args.office:
                ref = path_default.with_name(path_default.stem + '-word.pdf')
                runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path_default, ref)
                reference = default_table_positions(ref, mode, edges, indent=indent)
                dx, dy = [max(abs(a[k]-b[k]) for a, b in zip(points, reference, strict=True)) for k in (0, 1)]
                assert dx < .25 and dy < .4, (path_default, dx, dy)
                print(f'PASS {path_default.name} default style and indent, x {dx:.3f} pt, y {dy:.3f} pt')
    verify_table_chain(args, reports)
    for variant in ('wrap', 'cjk', 'long', 'styled', 'hanging'):
        narrow = args.output / f'{variant}.docx'
        if variant == 'styled':
            styled_fixture(args.output / 'long.docx', narrow)
        elif variant == 'hanging':
            hanging_fixture(args.output / 'styled.docx', narrow)
        else:
            wrap_fixture(path, narrow, variant)
        boxes, words = wrapped(reports['export'](args.exe, narrow), variant)
        if variant == 'styled':
            styled_editor(reports, args.exe, narrow)
        if not args.office:
            continue
        wrap_ref = args.output / f'{variant}-word.pdf'
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](narrow, wrap_ref)
        ref_boxes, ref_words = wrapped(wrap_ref, variant)
        assert [w[0] for w in words] == [w[0] for w in ref_words]
        frames_error = max(abs(a-b) for x, y in zip(boxes, ref_boxes, strict=True) for a, b in zip(x, y))
        text_error = max(abs(a-b) for x, y in zip(words, ref_words, strict=True) for a, b in zip(x[1:], y[1:]))
        assert frames_error < .1 and text_error < .25, (frames_error, text_error)
        print(f'PASS Word {variant} pictures max displacement {frames_error:.3f} pt, text {text_error:.3f} pt')
    if args.office:
        reference = args.output / 'office.pdf'
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](path, reference)
        expected = frames(reference)
        delta = max(abs(x-y) for a, b in zip(actual, expected) for x, y in zip(a, b))
        assert delta < .6, delta
        print(f'PASS maximum frame displacement {delta:.3f} pt relative to Microsoft Word')
        a, b = captions(path.with_suffix('.pdf')), captions(reference)
        assert len(a) == len(b) == 7 and max(abs(x-y) for x, y in zip(a, b)) < .3, (a, b)
        target = args.output / 'mixed-word.pdf'
        runpy.run_path(str(TESTS / 'verify_report_pages.py'))['native'](mixed, target)
        expected = mixed_positions(target)
        dx = max(abs(a[0]-b[0]) for a, b in zip(positions, expected, strict=True))
        dy = max(abs(a[1]-b[1]) for a, b in zip(positions, expected, strict=True))
        # A missing Calibri kerning adjustment shifts each "Test" by about 1.1 pt.
        assert dx < .3 and dy < .25, (dx, dy)
        print(f'PASS seven captions, twelve mixed lines, max displacement x {dx:.3f} pt, y {dy:.3f} pt')


if __name__ == '__main__':
    parse = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['desktop_args']
    verify(parse(__file__, __doc__, office=True))
