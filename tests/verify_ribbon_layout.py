"""Exercise Word ribbon overflow at the minimum client size, 880 x 560 logical pixels, 150% DPI."""
from pathlib import Path
import runpy
from shutil import copyfile
from PIL import Image, ImageChops

ROOT = Path(__file__).resolve().parents[1]


def check(args):
    folder = args.output
    folder.mkdir(parents=True)
    path = copyfile(ROOT / 'examples/Office-sales.docx', folder / 'word.docx')
    ui = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))['ui']

    def shot(name):
        return f'wait 350\nredraw full\ndump pixels {name}.raw 0 0 1320 840\n'

    ui(args.exe, path, 'ribbon', 'resize 880 560\nwait 500\n' + shot('home') +
       'click 296 205\n' + shot('menu') + 'click 254 792\n' + shot('last') +
       'click 254 249\n' + shot('first') + 'keydown 27 0\nkeyup 27 0\nclick 1286 216\n' + shot('right'))
    assert 'command_errors=0' in (folder / 'results.log').read_text('utf8')

    def image(name):
        raw = (folder / (name + '.raw')).read_bytes()
        frame = Image.frombytes('RGB', (1320, 840), raw[24:], 'raw', 'BGRX')
        frame.save(folder / (name + '.png'))
        return frame

    home, menu, last, first, right = map(image, ('home', 'menu', 'last', 'first', 'right'))
    # Ignore shadow, cursor and hover differences on the navigation arrows.
    items = (197, 272, 315, 766)
    assert ImageChops.difference(menu.crop(items), last.crop(items)).getbbox()
    assert not ImageChops.difference(menu.crop(items), first.crop(items)).getbbox()
    # Moving off the trigger clears its hover fill. Compare the dark text strokes only.
    def trigger(frame):
        return frame.crop((215, 194, 280, 218)).convert('L').point(lambda v: 255 if v < 85 else 0)

    assert trigger(home).getbbox()
    for frame in (menu, last, first):
        assert not ImageChops.difference(trigger(home), trigger(frame)).getbbox()
    left = (86, 158, 900, 250)
    assert ImageChops.difference(home.crop(left), right.crop(left)).getbbox()
    print('PASS minimum client, size menu page down/up and ribbon scroll')


if __name__ == '__main__':
    parse = runpy.run_path(str(ROOT / 'tests/verify_word_layout.py'))['desktop_args']
    check(parse(__file__, __doc__))
