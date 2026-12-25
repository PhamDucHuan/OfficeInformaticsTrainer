"""Apply a prepared local build after the running app exits; keep Exams and user data."""
import argparse
import ctypes
from ctypes import wintypes
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import uuid

ROOT = Path(__file__).resolve().parents[1]
REPORT = ROOT / 'artifacts/status-text-update.json'


def report(stage, **values):
    REPORT.write_text(json.dumps({'stage': stage, **values}, ensure_ascii=False, indent=2), encoding='utf-8')


def fingerprint(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def wait_for_app(pid, executable, check_only):
    kernel = ctypes.WinDLL('kernel32', use_last_error=True)
    kernel.OpenProcess.argtypes = [wintypes.DWORD, wintypes.BOOL, wintypes.DWORD]
    kernel.OpenProcess.restype = wintypes.HANDLE
    kernel.QueryFullProcessImageNameW.argtypes = [wintypes.HANDLE, wintypes.DWORD, wintypes.LPWSTR, ctypes.POINTER(wintypes.DWORD)]
    kernel.WaitForSingleObject.argtypes = [wintypes.HANDLE, wintypes.DWORD]
    kernel.CloseHandle.argtypes = [wintypes.HANDLE]
    handle = kernel.OpenProcess(0x100000 | 0x1000, False, pid)
    if not handle:
        if ctypes.get_last_error() == 87:  # Already exited.
            return
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        buffer = ctypes.create_unicode_buffer(32768)
        length = wintypes.DWORD(len(buffer))
        if not kernel.QueryFullProcessImageNameW(handle, 0, buffer, ctypes.byref(length)):
            raise ctypes.WinError(ctypes.get_last_error())
        if Path(buffer.value).resolve() != executable:
            raise RuntimeError('The selected process is not the intended app.')
        if not check_only:
            report('waiting_for_app_exit', pid=pid, executable=str(executable))
            result = kernel.WaitForSingleObject(handle, 30 * 60 * 1000)
            if result != 0:
                raise RuntimeError('The app has not exited within the update window; no files were changed.')
    finally:
        kernel.CloseHandle(handle)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--source', type=Path, required=True)
    parser.add_argument('--target', type=Path, required=True)
    parser.add_argument('--wait-pid', type=int, required=True)
    parser.add_argument('--check', action='store_true')
    args = parser.parse_args()
    source, target = args.source.resolve(), args.target.resolve()
    assert source.is_relative_to(ROOT / 'dist') and target.is_relative_to(ROOT / 'dist') and source != target
    assert (source / 'MosTrainer.exe').is_file() and (source / 'MosTrainer.exe.config').is_file()
    assert (target / 'MosTrainer.exe').is_file() and (target / 'Exams').is_dir()
    runtime = [p for p in source.iterdir() if p.is_file() and p.suffix.lower() in {'.exe', '.dll', '.config'}]
    wait_for_app(args.wait_pid, target / 'MosTrainer.exe', args.check)
    if args.check:
        print(json.dumps({'runtime_files': len(runtime), 'source': str(source), 'target': str(target), 'exe_sha256': fingerprint(source / 'MosTrainer.exe')}))
        return
    report('installing', target=str(target))
    for file in runtime:
        destination = target / file.name
        if destination.is_file() and fingerprint(destination) == fingerprint(file):
            continue
        temporary = target / (file.name + '.update-' + uuid.uuid4().hex)
        try:
            shutil.copy2(file, temporary)
            os.replace(temporary, destination)
        finally:
            if temporary.exists():
                temporary.unlink()
    assert fingerprint(source / 'MosTrainer.exe') == fingerprint(target / 'MosTrainer.exe')
    process = subprocess.Popen([str(target / 'MosTrainer.exe'), '--program', 'mos', '--office-version', '2019'], cwd=target)
    report('launched_updated_app', pid=process.pid, executable=str(target / 'MosTrainer.exe'))


if __name__ == '__main__':
    try:
        main()
    except Exception as error:
        report('failed', error=str(error))
        raise
