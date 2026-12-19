"""Run Word selection and table UI checks on a separate Windows test desktop (pywin32)."""
import argparse
import os
from pathlib import Path
import runpy
import subprocess
import sys
from types import SimpleNamespace


def run_isolated(cmd):
    import win32con
    import win32event
    import win32process
    import win32service

    name = f'ZanOfficeLayoutQA{os.getpid()}'
    desktop = win32service.CreateDesktop(name, 0, win32con.GENERIC_ALL, None)
    try:
        info = win32process.STARTUPINFO()
        info.lpDesktop = name
        process, thread, _, _ = win32process.CreateProcess(
            None, subprocess.list2cmdline(cmd), None, None, True, 0, None, None, info)
        try:
            win32event.WaitForSingleObject(process, win32event.INFINITE)
            return win32process.GetExitCodeProcess(process)
        finally:
            thread.Close()
            process.Close()
    finally:
        desktop.CloseDesktop()


def desktop_args(script, description, *, office=False):
    parser = argparse.ArgumentParser(description=description)
    parser.add_argument('exe', type=Path)
    parser.add_argument('output', type=Path)
    parser.add_argument('--worker', action='store_true', help=argparse.SUPPRESS)
    if office:
        parser.add_argument('--office', action='store_true', help='Compare against installed Microsoft Office')
    args = parser.parse_args()
    if not args.worker:
        sys.exit(run_isolated([sys.executable, '-I', '-X', 'utf8', '-u', script, *sys.argv[1:], '--worker']))
    args.exe = args.exe.resolve()
    args.output = args.output.resolve()
    return args


if __name__ == '__main__':
    args = desktop_args(__file__, __doc__)
    checks = runpy.run_path(str(Path(__file__).with_name('smoke_office_ai.py')))
    args.output.mkdir(parents=True)
    checks['run_word_selection'](args.exe, SimpleNamespace(requests=[], server_port=1),
                                 args.output / 'session', args.output)
