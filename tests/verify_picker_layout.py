"""Save As dialog pixel checks on an isolated Windows desktop, 1920 x 1182, 150% DPI."""
from pathlib import Path
import runpy
from shutil import copyfile
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
ui = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))['ui']


def capture(exe, folder, name):
    folder.mkdir(parents=True)
    source = copyfile(ROOT / 'examples' / name, folder / name)
    ui(exe, source, 'picker', 'keydown 83 3\nkeyup 83 3\nwait 1200\nredraw full\nwait 350\n'
       'dump pixels picker.raw 0 0 1920 1182\nkeydown 27 0\nwait 300\n')
    image = Image.frombytes('RGB', (1920, 1182), (folder / 'picker.raw').read_bytes()[24:], 'raw', 'BGRX')
    # The three editors have different toolbar heights. Locate the button border.
    line = next(y for y in range(300, 500) if all(image.getpixel((x, y)) == (222, 226, 232)
                for x in (1218, 1301)) and image.getpixel((1226, y)) == (241, 242, 244))
    top = line - 62
    dialog = image.crop((580, top, 1340, top + 144))
    dialog.save(folder / 'picker.png')
    # The default light theme paints the path and filter with two distinct inks.
    # Include antialiasing in the blank gutter check, excluding the button outline.
    row = dialog.crop((38, 57, 638, 88))
    def columns(color):
        return [x for x in range(row.width) if any(row.getpixel((x, y)) == color for y in range(row.height))]
    path, detail = columns((77, 83, 96)), columns((119, 126, 139))
    assert path and detail and max(path) - min(path) > 150 and max(detail) - min(detail) > 50, folder
    if name.endswith('.docx'):
        assert max(detail) - min(detail) > 300, 'Truncated Word filter'
    gap = min(detail) - max(path) - 1
    assert gap >= 18 and row.width - max(detail) - 1 >= 12, (folder, gap)
    gutter = row.crop((max(path) + 3, 0, min(detail) - 2, row.height))
    assert len(gutter.getcolors(2) or []) == 1, folder
    assert any(color == (32, 35, 43) for _, color in dialog.crop((660, 57, 700, 88)).getcolors(2000)), 'Up button missing'
    print('PASS', name, 'path/filter gap', gap, 'px, filter/button gap', row.width - max(detail) - 1, 'px')


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    args = parse(__file__, __doc__)
    exe, folder = args.exe, args.output
    capture(exe, folder / 'xlsx', 'Office-sales.docx')
    for name in ['Office-sales.docx', 'Office-sales-source.xlsx', 'Office-sales.pptx']:
        capture(exe, folder / '季度经营分析和汇总复核资料' / ('归档-' + Path(name).suffix[1:]), name)
