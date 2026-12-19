"""Reopen and save the shipped Word and PowerPoint corpus in isolated desktop sessions."""
import argparse
from hashlib import sha256
from io import BytesIO
from pathlib import Path
import re
import runpy
from shutil import copyfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile

ROOT = Path(__file__).resolve().parents[1]
reports = runpy.run_path(str(ROOT / 'tests/smoke_office_reports.py'))


def signature(path):
    with ZipFile(path) as z:
        assert z.testzip() is None
        parts = {}
        for name in sorted(z.namelist()):
            if re.fullmatch(r'word/document.xml|ppt/slides/slide\d+\.xml|ppt/notesSlides/notesSlide\d+\.xml', name):
                xml = ET.fromstring(z.read(name))
                parts[name] = (''.join(n.text or '' for n in xml.findall('.//{*}t')),
                               len(xml.findall('.//{*}tbl')), len(xml.findall('.//{*}tr')),
                               len(xml.findall('.//{*}blip')), len(xml.findall('.//{*}chart')))
            elif re.fullmatch(r'(word|ppt)/charts/chart\d+\.xml', name):
                chart = ET.fromstring(z.read(name))
                parts[name] = tuple(n.text for n in chart.findall('.//{*}pt/{*}v'))
            elif re.fullmatch(r'(word|ppt)/embeddings/.+\.xlsx', name):
                with ZipFile(BytesIO(z.read(name))) as book:
                    assert book.testzip() is None
                    parts[name] = sorted((s, sha256(book.read(s)).digest()) for s in book.namelist())
            elif '/media/' in name and not name.endswith('/'):
                parts[name] = sha256(z.read(name)).digest()
        assert parts and any(name.startswith(('word/document.', 'ppt/slides/')) for name in parts)
        return parts


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    output = args.output.resolve()
    output.mkdir(parents=True)
    sources = sorted(p for p in (ROOT / 'examples').iterdir() if p.suffix in ('.docx', '.pptx') and not p.name.startswith('~'))
    assert sources
    failures = []
    for source in sources:
        case = output / source.name.replace('.', '-')
        case.mkdir()
        original = Path(copyfile(source, case / source.name))
        saved = case / ('Returned' + source.suffix)
        try:
            before = signature(original)
            reports['ui'](args.exe.resolve(), original, 'roundtrip', reports['save'](saved.name))
            after = signature(saved)
            diff = [name for name in before.keys() | after.keys() if before.get(name) != after.get(name)]
            assert not diff, sorted(diff)
        except Exception as error:
            failures.append(source.name)
            print('FAIL', source.name, repr(error))
        else:
            print('PASS', source.name, len(before), 'content parts')
    if failures:
        raise SystemExit('Failed files: ' + ', '.join(failures))
    print('PASS', len(sources), 'files, text, tables, charts, embedded worksheets and media')


if __name__ == '__main__':
    main()
