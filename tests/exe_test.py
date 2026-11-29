"""Checks the built dist\\WinConverter\\WinConverter.exe (run after build.py).

    python tests\\exe_test.py

The smoke test checks the code; this checks the packaging: every sample in
tests/samples is converted once by the .exe, so a library or DLL that
PyInstaller left out shows up here before a release goes out.
"""
import os
import shutil
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import winconverter as ch

EXE = os.path.join(ROOT, "dist", "WinConverter", "WinConverter.exe")
SAMPLES = os.path.join(ROOT, "tests", "samples")
OUT = os.path.join(ROOT, "tests", "_out_exe")


def run(*args):
    env = dict(os.environ, WINCONVERTER_QUIET="1")
    return subprocess.run([EXE, *args], env=env, capture_output=True, text=True, timeout=600)


def main():
    if not os.path.exists(EXE):
        sys.exit(f"{EXE} not found - run build.py first")
    shutil.rmtree(OUT, ignore_errors=True)
    shutil.copytree(SAMPLES, OUT)
    ok = fail = 0

    version = run("--version").stdout.strip()
    if version == ch.__version__:
        print(f"OK   --version {version}")
        ok += 1
    else:
        print(f"FAIL --version printed {version!r}, expected {ch.__version__!r}")
        fail += 1

    for name in sorted(os.listdir(OUT)):
        ext = os.path.splitext(name)[1][1:].lower()
        targets = ch.targets_for(ext, available_only=True)
        if not targets:
            continue
        # one target per sample, preferring the one most likely to use another engine
        target = next((t for t in ("pdf", "png", "mp3", "json", "html") if t in targets), targets[0])
        before = set(os.listdir(OUT))
        t0 = time.time()
        result = run(target, os.path.join(OUT, name))
        produced = set(os.listdir(OUT)) - before
        if result.returncode == 0 and produced:
            print(f"OK   {name:<16} -> {target:<5} {time.time() - t0:5.1f}s")
            ok += 1
        else:
            print(f"FAIL {name:<16} -> {target:<5} exit code {result.returncode}, see %LOCALAPPDATA%\\WinConverter\\log.txt")
            fail += 1

    for action in ("--register", "--unregister"):
        result = run(action)
        print(f"{'OK  ' if result.returncode == 0 else 'FAIL'} {action}")
        ok, fail = (ok + 1, fail) if result.returncode == 0 else (ok, fail + 1)

    print(f"\n{ok} passed, {fail} failed")
    if fail:
        print("\nIf smoke_test.py passes but this fails, the code works but the .exe is missing\n"
              "something: usually a new Python library that PyInstaller didn't pick up. Add it to\n"
              "the PyInstaller options in build.py (e.g. --collect-all <package> or\n"
              "--hidden-import <module>), then: python build.py --no-setup && python tests\\exe_test.py")
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
