"""Smoke test: generates sample files and runs every supported conversion.

    python tests\\smoke_test.py

Categories whose engine is missing (FFmpeg / Office) are skipped.
Output goes to tests\\_out (git-ignored).
"""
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


def make_samples():
    from PIL import Image, ImageDraw
    samples = {}

    im = Image.new("RGBA", (300, 200), (0, 0, 0, 0))
    ImageDraw.Draw(im).ellipse([20, 20, 280, 180], fill=(255, 0, 0, 200))
    im.save(p("image.png"))
    frames = [Image.new("RGB", (100, 100), (i * 40, 0, 255 - i * 40)) for i in range(5)]
    frames[0].save(p("anim.gif"), save_all=True, append_images=frames[1:], duration=200, loop=0)
    samples["image"] = ["image.png", "anim.gif"]

    ff = ch.find_ffmpeg(required=False)
    if ff:
        run = lambda *a: subprocess.run([ff, "-y", "-loglevel", "error", *a], check=True)  # noqa: E731
        run("-f", "lavfi", "-i", "testsrc=duration=2:size=320x240:rate=25",
            "-f", "lavfi", "-i", "sine=frequency=440:duration=2", "-shortest", p("video.mp4"))
        run("-f", "lavfi", "-i", "sine=frequency=440:duration=2", p("audio.wav"))
        samples["video"], samples["audio"] = ["video.mp4"], ["audio.wav"]

    if ch.category_available("word"):
        with open(p("doc.rtf"), "w") as f:
            f.write(r"{\rtf1\ansi Hello \b world\b0 !\par}")
        samples["word"] = ["doc.rtf"]
    if ch.category_available("excel"):
        with open(p("sheet.csv"), "w") as f:
            f.write("a,b\n1,2\n3,4\n")
        samples["excel"] = ["sheet.csv"]
    if ch.category_available("powerpoint"):
        import win32com.client
        app = win32com.client.DispatchEx("PowerPoint.Application")
        pres = app.Presentations.Add(WithWindow=False)
        pres.Slides.Add(1, 1).Shapes(1).TextFrame.TextRange.Text = "Test"
        pres.SaveAs(p("deck.pptx"))
        pres.Close()
        app.Quit()
        samples["powerpoint"] = ["deck.pptx"]
    return samples


def main():
    samples = make_samples()
    for cat in ch.CATEGORIES:
        if cat not in samples:
            print(f"SKIP {cat} (engine not installed)")
    ok = fail = 0
    for cat, files in samples.items():
        for src in files:
            for tgt in ch.targets_for(os.path.splitext(src)[1]):
                t0 = time.time()
                try:
                    ch.convert(p(src), tgt)
                    print(f"OK   {src:<10} -> {tgt:<5} {time.time() - t0:5.1f}s")
                    ok += 1
                except Exception as e:
                    print(f"FAIL {src:<10} -> {tgt:<5} {e}")
                    fail += 1
    print(f"\n{ok} passed, {fail} failed")
    return 1 if fail else 0


if __name__ == "__main__":
    sys.exit(main())
