"""Package the accepted Windows binary with examples, guides and optional staged evidence."""
import argparse
from hashlib import sha256
import json
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

ROOT = Path(__file__).resolve().parents[1]


def package(exe, extras, output):
    lock = ROOT / 'tools/windows-sdk.lock.json'
    files = {'ZanOffice.exe': exe, 'verification/windows-sdk.lock.json': lock,
             'AI.md': ROOT / 'AI.md', '报表制作指南.md': ROOT / 'REPORT.md',
             'THIRD_PARTY_NOTICES.md': ROOT / 'THIRD_PARTY_NOTICES.md'}
    for item in (ROOT / 'examples').iterdir():
        if item.name.startswith(('Office-', 'AI-')) and item.name.endswith(('.docx', '.pptx', '.xlsx', '.zbit', '.zanflow.json')):
            files['examples/' + item.name] = item
    if extras:
        if not extras.is_dir():
            raise ValueError(f'No staged files at {extras}')
        for item in extras.rglob('*'):
            if not item.is_file():
                continue
            name = item.relative_to(extras).as_posix()
            if name in files or name == 'manifest.json' or item.suffix.lower() not in {
                    '.txt', '.json', '.md', '.pdf', '.png', '.docx', '.pptx'}:
                raise ValueError(f'Unexpected or duplicate staged file: {name}')
            files[name] = item
    manifest = {'application': 'ZanOffice.exe', 'sdk_revision': json.loads(lock.read_text('utf8'))['revision'],
                'sha256': {name: sha256(path.read_bytes()).hexdigest() for name, path in sorted(files.items())}}
    with ZipFile(output, 'x', compression=ZIP_DEFLATED, compresslevel=9) as archive:
        for name, path in sorted(files.items()):
            archive.write(path, name)
        archive.writestr('manifest.json', json.dumps(manifest, ensure_ascii=False, indent=2) + '\n')
    with ZipFile(output) as archive:
        if archive.testzip() is not None or json.loads(archive.read('manifest.json')) != manifest:
            raise ValueError('Archive or manifest failed verification')
        for name, expected in manifest['sha256'].items():
            if sha256(archive.read(name)).hexdigest() != expected:
                raise ValueError(f'Content mismatch: {name}')
    print(f'PASS {len(files)} SHA-256 checks, SDK {manifest["sdk_revision"]}')
    print(f'{output.name} {sha256(output.read_bytes()).hexdigest()}')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output', type=Path)
    parser.add_argument('--exe', type=Path, default=ROOT / 'build/ZanOffice.exe')
    parser.add_argument('--extras', type=Path, help='Staged previews, verification results or additional examples')
    args = parser.parse_args()
    package(args.exe, args.extras, args.output)
