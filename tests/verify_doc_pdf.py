"""Optional text/geometry checks after run_gates.py --only doc_layout (requires PyMuPDF)."""

import argparse
from pathlib import Path
import re
import xml.etree.ElementTree as ET
import zipfile

import pymupdf


ROOT = Path(__file__).resolve().parents[1]


def check(condition, message):
    if not condition:
        raise AssertionError(message)


def body(page):
    text = re.sub(r"\s+", "", page.get_text())
    footer = f"第{page.number + 1}/2页"
    check(text.count(footer) == 1, f"page {page.number + 1}: missing or duplicate footer")
    return text.replace(footer, "")


def row_gap(page, first, second, expected):
    top = page.search_for(first)
    bottom = page.search_for(second)
    check(top and bottom, f"cannot find both rows: {first}, {second}")
    gap = bottom[-1].y0 - top[0].y0
    check(abs(gap - expected) < 0.5, f"{first} to {second}: {gap:.3f} pt, expected {expected} pt")
    return gap


def render_pages(doc):
    # Compare outputs from this run, independent of PDF metadata or platform-specific font versions.
    return [page.get_pixmap().digest for page in doc]


def verify_desktop(directory, handout, handout_pixels):
    # The chart fixture is produced only by the full --fields desktop suite.
    chart = directory / "chart-handout.pdf"
    if chart.exists():
        with pymupdf.open(chart) as doc:
            check(len(doc) == 2 and not doc[0].get_image_info(), "chart handout: unexpected page count or drawing on first page")
            page = doc[1]
            text = body(page)
            check(text.startswith("第3页上半年工单处理量（件）月份（折线图数据）分类受理办结"),
                  "chart handout: orphaned heading or missing caption")
            check("2月1423月1350" in text and text.endswith("6月204196"), "chart handout: sparse row alignment")
            image, = page.get_image_info()
            x0, y0, x1, y1 = image["bbox"]
            check(page.search_for("上半年工单处理量")[0].y1 <= y0 < y1 <= page.search_for("折线图数据")[0].y0,
                  "chart handout: preview overlaps heading or caption")
            check(x1 - x0 > 400 and abs((x1 - x0) / (y1 - y0) - 2.0) < 0.01,
                  "chart handout: preview size or aspect ratio changed")
            print("PASS: chart preview between heading and caption, sparse table text and page break")
    # This fixture has sequential slide parts and no hidden shapes. Only slide XML belongs in the PDF.
    with zipfile.ZipFile(ROOT / "examples/Office-review.pptx") as deck:
        size = ET.fromstring(deck.read("ppt/presentation.xml")).find("{*}sldSz")
        width, height = (int(size.attrib[key]) / 12700 for key in ("cx", "cy"))
        slides = []
        for number in range(1, 5):
            slide = ET.fromstring(deck.read(f"ppt/slides/slide{number}.xml"))
            text = "".join(node.text or "" for node in slide.findall(".//{*}t"))
            slides.append(re.sub(r"\s+", "", text))
        notes = ET.fromstring(deck.read("ppt/notesSlides/notesSlide2.xml"))
        check(any("内部提示" in (node.text or "") for node in notes.findall(".//{*}t")),
              "fixture must contain private speaker notes")
    slide_pixels = None
    for mode in ("click", "enter"):
        with pymupdf.open(directory / f"pdf-docx-{mode}.pdf") as doc:
            check(len(doc) == 2 and [body(p) for p in doc] == handout,
                  f"Word {mode}: desktop PDF differs from the standalone PDF")
            row_gap(doc[0], "数据导入", "文档编辑", 40.0)
            check(render_pages(doc) == handout_pixels, f"Word {mode}: different rendered pages")
        with pymupdf.open(directory / f"pdf-pptx-{mode}.pdf") as doc:
            check(len(doc) == len(slides), f"PPT {mode}: unexpected slide count")
            for page, expected in zip(doc, slides):
                check(abs(page.rect.width - width) < 0.1 and abs(page.rect.height - height) < 0.1,
                      f"PPT {mode}: slide {page.number + 1} dimensions differ from PPTX")
                actual = re.sub(r"\s+", "", page.get_text())
                check("内部提示" not in actual, f"PPT {mode}: speaker notes leaked")
                check(actual == expected, f"PPT {mode}: text mismatch on slide {page.number + 1}")
            pixels = render_pages(doc)
            if slide_pixels is not None:
                check(pixels == slide_pixels, "PPT: click and Enter produced different rendered slides")
            slide_pixels = pixels
    print("PASS: desktop click and Enter render alike, handout spacing, slide size and text without notes")


def verify(directory, reference, desktop=None):
    for name, counts in [('body', [2, 1]), ('cell', [3]), ('images', [2, 2, 1])]:
        with pymupdf.open(directory / f'layout-wrapped-{name}.pdf') as doc:
            check(len(doc) == len(counts), f'{name}: unexpected page count')
            for page, count in zip(doc, counts):
                boxes = [i['bbox'] for i in page.get_image_info()]
                check(len(boxes) == count and all(abs(x1-x0-120) < .05 and abs(y1-y0-36) < .05
                                                  for x0, y0, x1, y1 in boxes), f'{name}: missing or scaled frame')
                check(all(a[3] <= b[1]+.01 for a, b in zip(boxes, boxes[1:])), f'{name}: overlapping frames')
                if name == 'images':
                    check(not page.get_text().strip() and boxes[-1][3] <= 150, 'overflowing image-only paragraph')
                    continue
                spans = [s for b in page.get_text('dict')['blocks'] for ln in b.get('lines', []) for s in ln['spans']]
                if name == 'cell':
                    end = spans.pop()
                    check(end['text'] == 'END' and end['origin'][1] > boxes[-1][3] + 10, 'cell caption collision')
                check(len(spans) == count and all(s['text'] == 'Test' and abs(s['origin'][0]-box[2]) < .05
                                                and abs(s['origin'][1]-box[3]) < .05 for s, box in zip(spans, boxes)),
                      f'{name}: inline pair separated or duplicated')
            print('PASS wrapped', name, 'frames by page', counts)
    with pymupdf.open(directory / 'layout-fixed-cell.pdf') as doc:
        page = doc[0]
        boxes = [i['bbox'] for i in page.get_image_info()]
        clips = [d['scissor'] for d in page.get_drawings(extended=True) if d['type'] == 'clip']
        check(len(doc) == 1 and len(boxes) == 3, 'expected three clipped pictures in the same cell')
        for i, box in enumerate(boxes):
            top = 63 + i*18
            check(abs(box[3]-top-14.4) < .01 and abs(box[3]-box[1]-36) < .01 and
                  any(abs(c.y0-top) < .01 and abs(c.height-18) < .01 for c in clips), 'cell clip or baseline')
        words = page.get_text('words')
        check([w[4] for w in words] == ['Test', 'Test', 'Test', 'END'] and abs(words[1][0]-225) < .01 and
              words[-1][1] > boxes[-1][3], 'tab placement or caption in clipped cell')
        print('PASS fixed cell clips, tab stop and caption')
    for name in ('mixed-pictures', 'mixed-cell'):
        with pymupdf.open(directory / f'layout-{name}.pdf') as doc:
            image, = doc[0].get_image_info()
            x0, y0, x1, y1 = image['bbox']
            text = [s for b in doc[0].get_text('dict')['blocks'] for line in b.get('lines', []) for s in line['spans']]
            check([s['text'] for s in text] == ['Test', 'Test'], f'{name} lost selectable text')
            check(max(abs(s['origin'][1] - y1) for s in text) < .05 and abs(y1-y0-36) < .05,
                  f'{name} picture baseline')
            check(abs(text[0]['bbox'][2] - x0) < .05 and abs(text[1]['origin'][0] - x1) < .05,
                  f'{name} picture boundaries')
            print('PASS', name, 'selectable text on both sides of inline image')
    with pymupdf.open(directory / 'layout-cell-pictures.pdf') as doc:
        check(len(doc) == 1, 'unexpected cell picture overflow')
        boxes = [img['bbox'] for img in doc[0].get_image_info()]
        expected = [(55, 33, 155, 93), (155, 63, 215, 93), (85, 93, 185, 153)]
        check(len(boxes) == 3 and all(abs(x-y) < .05 for box, target in zip(boxes, expected)
                                     for x, y in zip(box, target)), f'cell picture wrapping {boxes}')
        label, = doc[0].search_for('END')
        check(label.y0 > boxes[-1][3] and label.y1 < 177, f'cell caption {label}')
        print('PASS cell pair, centered second row and selectable caption')
    with pymupdf.open(directory / 'layout-inline.pdf') as file, \
            pymupdf.open(directory / 'layout-inline-print.pdf') as printed:
        check(len(file) == 2 and render_pages(file) == render_pages(printed), "inline print/export mismatch")
        for page, boxes in zip(file, [[(90, 30, 190, 110), (190, 70, 230, 110)], [(160, 30, 260, 110)]]):
            images = page.get_image_info()
            check(len(images) == len(boxes), "wrong number of inline images")
            for image, bounds in zip(images, boxes):
                check(max(abs(a-b) for a, b in zip(image['bbox'], bounds)) < .05, f"inline frame {image['bbox']}")
        check(file[1].get_text().split() == ['AFTER', '2'] and file[1].search_for('AFTER')[0].y0 > 115,
              'minimum line height or total page field lost')
        print('PASS inline pair, alignment, automatic page break and identical vector print')
    with pymupdf.open(directory / "layout-handout.pdf") as export:
        check(len(export) == 2, "handout must have two pages")
        pages = [body(page) for page in export]
        header = "模块事项进度"
        check(pages[0].count(header) == 2 and pages[0].endswith("交付日程确认会议时间待确认"),
              "first page tables or last row differ")
        check(pages[1].startswith(header + "客户确认发送验收清单待发送第4页会前安排"),
              "repeated header and final row must precede the next section")
        for text in ("客户确认", "交付日程", "演讲者备注", "发送验收清单", "内部提示"):
            check(sum(p.count(text) for p in pages) == 1, f"missing or duplicated text: {text}")
        gap = row_gap(export[0], "数据导入", "文档编辑", 40.0)
        if reference:
            with pymupdf.open(reference) as word:
                check(len(word) == 2 and pages == [body(page) for page in word],
                      "page text differs from the Word reference")
        with pymupdf.open(directory / "layout-handout-desktop.pdf") as rendered:
            check(len(rendered) == 2 and [body(p) for p in rendered] == pages, "handout text and pagination")
            row_gap(rendered[0], "数据导入", "文档编辑", 40.0)
            if desktop:
                verify_desktop(desktop, pages, render_pages(rendered))
    for name, step in (("cells", 54.0), ("nested", 60.0)):
        with pymupdf.open(directory / f"layout-{name}-fit.pdf") as doc:
            check(len(doc) == 1 and len(doc[0].search_for("row")) == 2, f"{name}: missing rows")
            row_gap(doc[0], "row", "row", step)
        with pymupdf.open(directory / f"layout-{name}-break.pdf") as doc:
            check(len(doc) == 2 and all(len(page.search_for("row")) == 1 for page in doc),
                  f"{name}: expected one row per page")
    with pymupdf.open(directory / "layout-merged-label.pdf") as doc:
        check(len(doc) == 2, "merged label page count")
        check(doc[0].get_text().split() == ['GROUP0', 'ITEM0', 'ITEM1', 'GROUP2', 'ITEM2'], "first part of merge")
        check(doc[1].get_text().split() == ['ITEM3', 'GROUP4', 'ITEM4', 'ITEM5'], "merged label must not repeat")
        print('PASS merged labels across page boundary without missing or repeated text')
    with pymupdf.open(directory / "layout-parallel-flow.pdf") as doc:
        check(len(doc) == 3, "parallel tables should span three pages")
        for i, page in enumerate(doc):
            expected = ['HEAD0', 'HEAD1', 'HEAD2']
            expected.extend(f'L{j}' for j in range(i * 6 + 1, min(17, i * 6 + 7)))
            expected.extend(f'R{j}' for j in range(i * 4 + 1, min(9, i * 4 + 5)))
            if i == 0:
                expected.append('SHORT')
            check(page.get_text().split() == expected, f"parallel cells page {i + 1} lost or repeated text")
        print('PASS parallel tables, three repeated headings, independent row breaks, short column only once')
    with pymupdf.open(directory / "layout-long-merge.pdf") as doc:
        check(len(doc) == 3, "nine-row merge must span three pages")
        for i, page in enumerate(doc):
            expected = (['REGION', 'NORTH'] if i == 0 else []) + [f'LINE{j}' for j in range(3 * i, 3 * i + 3)]
            check(page.get_text().split() == expected, f"long merge content on page {i + 1}")
            boxes = [w for w in page.get_text('words') if w[4].startswith('LINE')]
            check(all(a[3] < b[1] for a, b in zip(boxes, boxes[1:])), "long merge line collision")
        print("PASS nine-row merge, three independent fragments and a single two-line label")
    with pymupdf.open(directory / "layout-nested-order.pdf") as doc:
        check(len(doc) == 1, "three-level table fits one page")
        words = doc[0].get_text('words')
        check([w[4] for w in words] == ['FIRST', 'INNER', 'DEEP', 'TAIL', 'LAST'],
              "parent paragraphs and nested tables must remain in document order")
        for i, (word, dx) in enumerate(zip(words, (0, 16, 20, 16, 0))):
            check(abs(word[0]-words[0][0]-dx) < .1 and abs(word[1]-words[0][1]-12*i) < .1,
                  "nested indentation or line spacing drift")
    with pymupdf.open(directory / "layout-nested-desktop.pdf") as doc:
        check(len(doc) == 2, "nested desktop page count")
        check([w[4] for page in doc for w in page.get_text('words')] ==
              [f'RECORD-{i}' for i in range(1, 37)] + ['AFTER'], "continuation precedes closing text")
    with pymupdf.open(directory / "layout-nested-flow.pdf") as doc:
        check(len(doc) == 2, "nested table should span two pages")
        for page, first, last in ((doc[0], 1, 20), (doc[1], 21, 36)):
            rows = [w for w in page.get_text('words') if w[4].startswith('RECORD-')]
            check([w[4] for w in rows] == [f'RECORD-{i}' for i in range(first, last + 1)], "nested row order")
            check(all(a[3] < b[1] for a, b in zip(rows, rows[1:])), "overlapping nested rows")
            check(rows[-1][3] < page.rect.height, "nested rows clipped by page edge")
        check(doc[1].search_for('AFTER')[0].y0 > rows[-1][3], "text following the nested table overlaps")
        print('PASS nested table, 36 rows across 2 pages, no split merge pairs or overlapping text')
    with pymupdf.open(directory / "layout-margins-fit.pdf") as doc:
        check(len(doc) == 1, "asymmetric margins must fit at 126 pt")
        for i, step in enumerate((45, 21, 21)):
            row_gap(doc[0], f"r{i}", f"r{i+1}", step)
        check(not any(d["type"] == "s" for d in doc[0].get_drawings()), "unexpected border on borderless table")
    with pymupdf.open(directory / "layout-margins-break.pdf") as doc:
        check(len(doc) == 2 and doc[1].search_for("r3"), "last row must move at 125 pt")
    print(f"PASS: selectable handout text, repeated header, footers, row spacing ({gap:.3f} pt), nested cells, asymmetric margins")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--directory", type=Path, default=ROOT / "build/gates")
    parser.add_argument("--word-reference", type=Path, help="PDF exported by Word from examples/Office-speaker.docx")
    parser.add_argument("--desktop-dir", type=Path, help="PDFs from smoke_office_ai.py --pdf-output")
    args = parser.parse_args()
    verify(args.directory, args.word_reference, args.desktop_dir)
