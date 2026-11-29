"""Smoke test: generates sample files and runs every supported conversion.

    python tests\\smoke_test.py

Conversions whose engine is missing (FFmpeg / Office / a Python package) are skipped.
Output goes to tests\\_out (git-ignored).
"""
import json
import os
import shutil
import subprocess
import sys
import time

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
import winconverter as ch

OUT = os.path.join(ROOT, "tests", "_out")
shutil.rmtree(OUT, ignore_errors=True)
os.makedirs(OUT)
p = lambda n: os.path.join(OUT, n)


def write(name, text):
    with open(p(name), "w", encoding="utf-8") as f:
        f.write(text)
    return name


def make_samples():
    from PIL import Image, ImageDraw
    samples = []

    im = Image.new("RGBA", (300, 200), (0, 0, 0, 0))
    ImageDraw.Draw(im).ellipse([20, 20, 280, 180], fill=(255, 0, 0, 200))
    im.save(p("image.png"))
    frames = [Image.new("RGB", (100, 100), (i * 40, 0, 255 - i * 40)) for i in range(5)]
    frames[0].save(p("anim.gif"), save_all=True, append_images=frames[1:], duration=200, loop=0)
    samples += ["image.png", "anim.gif"]

    ff = ch.find_ffmpeg(required=False)
    if ff:
        run = lambda *a: subprocess.run([ff, "-y", "-loglevel", "error", *a], check=True)
        src = ["-f", "lavfi", "-i", "testsrc=duration=2:size=320x240:rate=25",
               "-f", "lavfi", "-i", "sine=frequency=440:duration=2", "-shortest",
               "-c:v", "libx264", "-pix_fmt", "yuv420p", "-c:a", "aac"]
        run(*src, p("video.mp4"))
        run(*src, p("obs.mkv"))  # like an OBS recording: H.264 + AAC in MKV
        run("-f", "lavfi", "-i", "sine=frequency=440:duration=2", p("audio.wav"))
        samples += ["video.mp4", "obs.mkv", "audio.wav"]

    samples.append(write("people.csv", "name;age;city\nAna;30;Cluj\nIon;25;Iași\n"))
    samples.append(write("people.tsv", "name\tage\nAna\t30\nIon\t25\n"))
    samples.append(write("people.json", json.dumps(
        [{"name": "Ana", "age": 30, "address": {"city": "Cluj"}, "tags": ["a", "b"]},
         {"name": "Ion", "age": 25, "address": {"city": "Iași"}}], ensure_ascii=False)))
    samples.append(write("users.yaml", "- name: Ana\n  roles: [admin, dev]\n  address:\n    city: Cluj\n"
                                       "- name: Ion\n  roles: [dev]\n"))
    samples.append(write("notes.md", "# Title\n\nSome **bold** text and a list:\n\n- one\n- two\n\n"
                                     "| a | b |\n|---|---|\n| 1 | 2 |\n\n```\ncode()\n```\n"))
    samples.append(write("notes.txt", "Plain text.\n\nSecond paragraph with diacritics: ăîșțâ.\n"))

    samples.append(write("doc.rtf", r"{\rtf1\ansi Hello \b world\b0 !\par\page Page two\par}"))
    if ch.engine_available("word"):
        ch.word_save(p("doc.rtf"), p("doc.pdf"), "pdf")
        samples.append("doc.pdf")
    elif ch.engine_available("pillow"):
        pages = [Image.new("RGB", (200, 280), c) for c in ("white", "lightblue")]
        pages[0].save(p("doc.pdf"), save_all=True, append_images=pages[1:])
        samples.append("doc.pdf")

    if ch.engine_available("excel"):
        samples.append("people.csv")
    if ch.engine_available("powerpoint"):
        import win32com.client
        app = win32com.client.DispatchEx("PowerPoint.Application")
        pres = app.Presentations.Add(WithWindow=False)
        for i in (1, 2):
            pres.Slides.Add(i, 1).Shapes(1).TextFrame.TextRange.Text = f"Slide {i}"
        pres.SaveAs(p("deck.pptx"))
        pres.Close()
        app.Quit()
        samples.append("deck.pptx")
    return list(dict.fromkeys(samples))


def check_remux():
    """OBS-style MKV -> MP4 must copy the streams, not re-encode."""
    ff = ch.find_ffmpeg(required=False)
    if not ff or not os.path.exists(p("obs.mkv")):
        return True
    dst = p("remux-check.mp4")
    ok = ch.try_remux(ff, p("obs.mkv"), dst, "mp4")
    print(f"{'OK  ' if ok else 'FAIL'} obs.mkv    -> mp4   stream copy (no re-encode)")
    return ok


def check_passwords():
    """Protected files must be rejected at once, not hang in a hidden prompt."""
    import zipfile
    with open(p("locked.docx"), "wb") as f:  # encrypted OOXML = OLE container instead of ZIP
        f.write(ch.OLE_MAGIC + b"\0" * 504)
    with zipfile.ZipFile(p("locked.odt"), "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.text")
        z.writestr("META-INF/manifest.xml", "<manifest><file-entry><encryption-data/></file-entry></manifest>")
    results = []
    for name in ("locked.docx", "locked.odt"):
        t0 = time.time()
        try:
            ch.convert(p(name), "pdf")
            ok = False
        except ch.PasswordProtected:
            ok = time.time() - t0 < 5
        except ValueError:  # no document engine installed: nothing to check
            continue
        print(f"{'OK  ' if ok else 'FAIL'} {name:<11} -> pdf   rejected as password-protected")
        results.append(ok)
    return results


def main():
    samples = make_samples()
    ok = fail = 0

    def attempt(src, tgt, engine=None):
        nonlocal ok, fail
        label = f"{src:<11} -> {tgt:<5}" + (f" [{engine}]" if engine else "")
        t0 = time.time()
        try:
            ch.convert(p(src), tgt, engine=engine)
            print(f"OK   {label} {time.time() - t0:5.1f}s")
            ok += 1
        except Exception as e:
            print(f"FAIL {label} {ch.error_text(e)}")
            fail += 1

    for src in samples:
        for tgt in ch.targets_for(os.path.splitext(src)[1], available_only=True):
            attempt(src, tgt)

    # With Microsoft Office installed, LibreOffice is only a fallback: test it explicitly
    if ch.engine_available("libreoffice") and any(ch.engine_available(e) for e in ("word", "excel", "powerpoint")):
        for src in samples:
            ext = os.path.splitext(src)[1][1:]
            for tgt in ch.targets_for(ext, available_only=True):
                if any(r[0] == "libreoffice" for r in ch.rows_for(ext, tgt)):
                    attempt(src, tgt, engine="libreoffice")

    for result in [check_remux()] + check_passwords():
        ok, fail = (ok + 1, fail) if result else (ok, fail + 1)
    print(f"\n{ok} passed, {fail} failed")
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
