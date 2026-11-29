"""Smoke test: converts every file in tests/samples to every format it supports.

    python tests\\smoke_test.py            all samples
    python tests\\smoke_test.py psd webp   only these extensions

Adding a new input format? Put a small sample file of it in tests/samples
(e.g. tests/samples/sample.psd). The test fails if an extension the menu offers
has no sample there.

Conversions whose engine is missing (FFmpeg / Office / LibreOffice / a Python
package) are skipped. Output goes to tests\\_out (git-ignored).
"""
import os
import shutil
import sys
import time
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import winconverter as ch

SAMPLES = os.path.join(ROOT, "tests", "samples")
OUT = os.path.join(ROOT, "tests", "_out")
p = lambda n: os.path.join(OUT, n)

ok = fail = 0


def report(passed, label, detail=""):
    global ok, fail
    print(f"{'OK  ' if passed else 'FAIL'} {label} {detail}".rstrip())
    if passed:
        ok += 1
    else:
        fail += 1


def ext_of(name):
    return os.path.splitext(name)[1][1:].lower()


def attempt(src, tgt, engine=None):
    label = f"{src:<16} -> {tgt:<5}" + (f" [{engine}]" if engine else "")
    t0 = time.time()
    try:
        ch.convert(p(src), tgt, engine=engine)
        report(True, label, f"{time.time() - t0:5.1f}s")
    except Exception as e:
        report(False, label, ch.error_text(e))


def check_coverage(samples):
    """Every input extension the menu offers must have a sample file."""
    have = {ext_of(s) for s in samples}
    missing = [e for e in ch.all_input_exts() if ch.targets_for(e, available_only=True) and e not in have]
    for ext in missing:
        report(False, f"no sample file for .{ext}", "-> add one to tests/samples (e.g. sample." + ext + ")")
    if not missing:
        report(True, "every input extension has a sample file")


def check_remux():
    """An OBS-style MKV (H.264 + AAC) -> MP4 must copy the streams, not re-encode."""
    ff = ch.find_ffmpeg(required=False)
    if ff and os.path.exists(p("sample.mkv")):
        report(ch.try_remux(ff, p("sample.mkv"), p("remux-check.mp4"), "mp4"),
               "sample.mkv       -> mp4   stream copy (no re-encode)")


def check_passwords():
    """Protected files must be rejected at once, not hang in a hidden prompt."""
    with open(p("locked.docx"), "wb") as f:  # encrypted OOXML = OLE container instead of ZIP
        f.write(ch.OLE_MAGIC + b"\0" * 504)
    with zipfile.ZipFile(p("locked.odt"), "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("META-INF/manifest.xml", "<manifest><file-entry><encryption-data/></file-entry></manifest>")
    for name in ("locked.docx", "locked.odt"):
        t0 = time.time()
        try:
            ch.convert(p(name), "pdf")
            passed = False
        except ch.PasswordProtected:
            passed = time.time() - t0 < 5
        except ValueError:  # no document engine installed: nothing to check
            continue
        report(passed, f"{name:<16} -> pdf   rejected as password-protected")


def main():
    only = {a.lower().lstrip(".") for a in sys.argv[1:]}
    shutil.rmtree(OUT, ignore_errors=True)
    shutil.copytree(SAMPLES, OUT)  # convert copies, so tests/samples stays clean
    samples = sorted(f for f in os.listdir(OUT) if not only or ext_of(f) in only)
    if only and not samples:
        print(f"No sample file for: {', '.join(sorted(only))}. Add one to tests/samples.")
        return 1

    for src in samples:
        for tgt in ch.targets_for(ext_of(src), available_only=True):
            attempt(src, tgt)

    # With Microsoft Office installed, LibreOffice is only a fallback: test it explicitly
    if ch.engine_available("libreoffice") and any(ch.engine_available(e) for e in ("word", "excel", "powerpoint")):
        for src in samples:
            for tgt in ch.targets_for(ext_of(src), available_only=True):
                if any(r[0] == "libreoffice" for r in ch.rows_for(ext_of(src), tgt)):
                    attempt(src, tgt, engine="libreoffice")

    if not only:
        check_coverage(samples)
        check_remux()
        check_passwords()
    print(f"\n{ok} passed, {fail} failed")
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
