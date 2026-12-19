"""Run the optional Windows desktop acceptance suite on isolated test desktops at 1920x1182, 150% DPI."""
import argparse
from concurrent.futures import ThreadPoolExecutor
from hashlib import sha256
import json
from pathlib import Path
import runpy
from shutil import copyfile
import subprocess
import sys
from threading import Lock

TESTS = Path(__file__).resolve().parent
ROOT = TESTS.parent
PYTHON = [sys.executable, '-I', '-X', 'utf8', '-u']


def isolated(argv):
    # Each launcher has its own PID, which run_isolated uses as its desktop name.
    launch = runpy.run_path(str(TESTS / 'verify_word_layout.py'))['run_isolated']
    return launch([*PYTHON, *argv])


def run(args):
    exe = args.exe.resolve(strict=True)
    output = args.output.resolve()
    output.mkdir(parents=True, exist_ok=False)
    digest = sha256(exe.read_bytes()).hexdigest()
    results = {}
    lock = Lock()
    native = ['--office'] if args.office else []

    def test(label, script, *options, wrap=False, inputs=()):
        cmd = list(PYTHON)
        if wrap:
            cmd.extend([__file__, '--isolated'])
        cmd.extend([str(TESTS / f'{script}.py'), str(exe), *inputs, str(output / label), *options])
        with lock:
            print('Start', label, flush=True)
        with (output / f'{label}.log').open('wb') as log:
            code = subprocess.run(cmd, cwd=ROOT, stdout=log, stderr=subprocess.STDOUT).returncode
        with lock:
            results[label] = code
            print('Finished', label, code, flush=True)
        return code == 0

    def reports():
        if test('design', 'smoke_report_designer', *native, wrap=True) and args.office:
            test('grouped', 'verify_grouped_pdf', inputs=[str(output / 'design')])

    def documents():
        test('corpus', 'verify_office_corpus', wrap=True)
        test('reports', 'smoke_office_reports', *native, wrap=True)

    def templates():
        test('templates', 'verify_report_templates')
        test('pages', 'verify_report_pages', *native)
        test('paths', 'verify_ppt_connectors', *native)
        test('curves', 'verify_ppt_curves', *native)

    def editor():
        test('ribbon', 'verify_ribbon_layout')
        test('selection', 'verify_word_layout')
        test('chart', 'verify_ppt_chart_layout')
        test('picker', 'verify_picker_layout')
        if args.office:
            test('rows', 'verify_word_rows')
            test('baselines', 'verify_word_baselines')

    def tables():
        test('nested', 'verify_word_nested', *native)
        test('dense', 'verify_dense_charts')
        test('desktop-pdf', 'smoke_office_ai', inputs=['--pdf-only', '--pdf-output'], wrap=True)

    def wide():
        test('wide', 'verify_wide_reports', *native)

    with ThreadPoolExecutor(max_workers=args.jobs) as pool:
        futures = [pool.submit(task) for task in (reports, documents, templates, wide, tables, editor)]
        for future in futures:
            future.result()
    if args.office and results['reports'] == 0:
        # Only edit copies of reports just produced by this executable.
        fresh = output / 'fresh'
        fresh.mkdir()
        for ext in ('docx', 'pptx'):
            filename = f'Office-sales.{ext}'
            copyfile(output / 'reports' / ext / filename, fresh / filename)
        test('excel', 'verify_report_charts', '--examples', str(fresh), wrap=True)
    same = digest == sha256(exe.read_bytes()).hexdigest()
    summary = {'exe_sha256': digest, 'unchanged': same, 'office': args.office, 'exit_codes': results}
    (output / 'desktop.json').write_text(json.dumps(summary, indent=2, sort_keys=True) + '\n', encoding='utf8')
    failed = [name for name, code in results.items() if code]
    if failed or not same:
        raise SystemExit(f'Failed tests {failed}, executable unchanged {same}')
    print('PASS', len(results), 'desktop checks', digest)


if __name__ == '__main__':
    if sys.argv[1:2] == ['--isolated']:
        sys.exit(isolated(sys.argv[2:]))
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path, help='A new directory for artifacts and per-test logs')
    parser.add_argument('--office', action='store_true', help='Also compare with Word, PowerPoint and Excel')
    parser.add_argument('--jobs', type=int, default=1, choices=range(1, 7))
    run(parser.parse_args())
