"""WinConverter - convert files from the Windows right-click menu.

Usage:    pythonw winconverter.py <target_format> <file> [<file> ...]
Example:  pythonw winconverter.py jpg "C:\\Photos\\a.png"

To add formats: edit the FORMAT TABLE below, then run install.bat again.
"""
import glob
import html
import os
import shutil
import subprocess
import sys
import time
import traceback

__version__ = "1.0.0"

APP_NAME = "WinConverter"
APP_ID = "WinConverter.ContextMenu"
DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), APP_NAME)
LOG_FILE = os.path.join(DATA_DIR, "log.txt")
NO_WINDOW = 0x08000000  # CREATE_NO_WINDOW

# ---------------------------------------------------------------------------
# FORMAT TABLE: category -> (input extensions, output formats)
# ---------------------------------------------------------------------------
IMAGE_IN = ["png", "jpg", "jpeg", "webp", "bmp", "gif", "tif", "tiff", "ico", "heic", "heif", "avif"]
IMAGE_OUT = ["png", "jpg", "webp", "bmp", "gif", "tiff", "ico", "avif", "pdf"]

AUDIO_IN = ["mp3", "wav", "flac", "ogg", "m4a", "aac", "wma", "opus", "aiff"]
AUDIO_OUT = ["mp3", "wav", "flac", "ogg", "m4a", "opus"]

VIDEO_IN = ["mp4", "mkv", "avi", "mov", "webm", "wmv", "flv", "m4v", "3gp", "mpg", "mpeg", "ts"]
VIDEO_OUT = ["mp4", "mkv", "webm", "avi", "mov", "gif", "mp3", "wav", "m4a"]

WORD_IN = ["docx", "doc", "odt", "rtf"]
WORD_OUT = ["pdf", "docx", "doc", "odt", "rtf", "txt", "html"]

EXCEL_IN = ["xlsx", "xls", "ods", "csv"]
EXCEL_OUT = ["pdf", "xlsx", "xls", "ods", "csv"]

PPT_IN = ["pptx", "ppt", "odp"]
PPT_OUT = ["pdf", "pptx", "ppt", "odp", "png"]

CATEGORIES = {
    "image": (IMAGE_IN, IMAGE_OUT),
    "audio": (AUDIO_IN, AUDIO_OUT),
    "video": (VIDEO_IN, VIDEO_OUT),
    "word": (WORD_IN, WORD_OUT),
    "excel": (EXCEL_IN, EXCEL_OUT),
    "powerpoint": (PPT_IN, PPT_OUT),
}

# extensions that are the same format (don't offer jpeg -> jpg)
SAME = {"jpeg": "jpg", "tif": "tiff", "heif": "heic", "mpeg": "mpg"}


def norm(ext):
    ext = ext.lower().lstrip(".")
    return SAME.get(ext, ext)


def category_of(ext):
    ext = ext.lower().lstrip(".")
    for cat, (ins, _) in CATEGORIES.items():
        if ext in ins:
            return cat
    return None


def targets_for(ext):
    """Formats an extension can be converted to (used by the installer)."""
    cat = category_of(ext)
    if not cat:
        return []
    return [t for t in CATEGORIES[cat][1] if t != norm(ext)]


def menu_label(ext, target):
    cat = category_of(ext)
    if cat == "powerpoint" and target == "png":
        return "PNG (slides)"
    if cat == "video" and target in ("mp3", "wav", "m4a"):
        return f"{target.upper()} (audio only)"
    return target.upper()


def log(msg):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + msg + "\n")
    except OSError:
        pass


def unique_path(path):
    """photo.jpg -> photo (1).jpg if it already exists. Never overwrites."""
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 1
    while os.path.exists(f"{base} ({i}){ext}"):
        i += 1
    return f"{base} ({i}){ext}"


def notify(title, message, open_path=None, error=False):
    launch = ""
    if open_path:
        uri = "file:///" + open_path.replace("\\", "/")
        launch = f' activationType="protocol" launch="{html.escape(uri, quote=True)}"'
    xml = (
        f'<toast{launch}><visual><binding template="ToastGeneric">'
        f"<text>{html.escape(title)}</text><text>{html.escape(message)}</text>"
        f"</binding></visual></toast>"
    )
    ps = (
        "[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType=WindowsRuntime] | Out-Null;"
        "[Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom, ContentType=WindowsRuntime] | Out-Null;"
        "$x = New-Object Windows.Data.Xml.Dom.XmlDocument; $x.LoadXml($env:CH_XML);"
        "$n = [Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($env:CH_APPID);"
        "if ($n.Setting -eq 'Enabled') { $n.Show([Windows.UI.Notifications.ToastNotification]::new($x)) }"
        "elseif ($env:CH_ERR -eq '1') { Add-Type -AssemblyName System.Windows.Forms;"
        "[System.Windows.Forms.MessageBox]::Show($env:CH_MSG, $env:CH_TITLE, 'OK', 'Error') | Out-Null }"
    )
    env = dict(os.environ, CH_XML=xml, CH_APPID=APP_ID, CH_ERR="1" if error else "0",
               CH_MSG=message, CH_TITLE=f"{APP_NAME} - {title}")
    try:
        subprocess.Popen(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-Command", ps],
            env=env, creationflags=NO_WINDOW,
        )
    except OSError as e:
        log(f"notify failed: {e}")


def find_ffmpeg(required=True):
    exe = shutil.which("ffmpeg")
    if exe:
        return exe
    # Explorer may keep the old PATH until you sign out; look where winget puts it
    local = os.environ.get("LOCALAPPDATA", "")
    for pattern in (
        os.path.join(local, "Microsoft", "WinGet", "Links", "ffmpeg.exe"),
        os.path.join(local, "Microsoft", "WinGet", "Packages", "*FFmpeg*", "*", "bin", "ffmpeg.exe"),
        r"C:\ProgramData\chocolatey\bin\ffmpeg.exe",
        os.path.join(os.path.expanduser("~"), "scoop", "shims", "ffmpeg.exe"),
        r"C:\ffmpeg\bin\ffmpeg.exe",
    ):
        hits = glob.glob(pattern)
        if hits:
            return hits[0]
    if required:
        raise RuntimeError("FFmpeg is not installed. Run: winget install Gyan.FFmpeg")
    return None


def office_app_installed(prog_id):
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id + "\\CLSID"))
        return True
    except OSError:
        return False


OFFICE_PROGID = {"word": "Word.Application", "excel": "Excel.Application",
                 "powerpoint": "PowerPoint.Application"}


def category_available(cat):
    if cat == "image":
        return True
    if cat in ("audio", "video"):
        return find_ffmpeg(required=False) is not None
    return office_app_installed(OFFICE_PROGID[cat])


class OfficeLock:
    def __enter__(self):
        import msvcrt
        os.makedirs(DATA_DIR, exist_ok=True)
        self.f = open(os.path.join(DATA_DIR, "office.lock"), "a+")
        while True:
            try:
                self.f.seek(0)
                msvcrt.locking(self.f.fileno(), msvcrt.LK_NBLCK, 1)
                return self
            except OSError:
                time.sleep(0.5)

    def __exit__(self, *a):
        import msvcrt
        try:
            self.f.seek(0)
            msvcrt.locking(self.f.fileno(), msvcrt.LK_UNLCK, 1)
        finally:
            self.f.close()


def convert_image(src, dst, target):
    from PIL import Image, ImageSequence
    try:
        import pillow_heif
        pillow_heif.register_heif_opener()
    except ImportError:
        pass

    img = Image.open(src)
    animated = getattr(img, "n_frames", 1) > 1

    def flatten(im):
        """For formats without transparency: put it on a white background."""
        if im.mode in ("RGBA", "LA", "P"):
            im = im.convert("RGBA")
            bg = Image.new("RGB", im.size, (255, 255, 255))
            bg.paste(im, mask=im.getchannel("A"))
            return bg
        return im.convert("RGB") if im.mode != "RGB" else im

    if target in ("gif", "webp") and animated:
        frames = [f.copy().convert("RGBA") for f in ImageSequence.Iterator(img)]
        frames[0].save(dst, save_all=True, append_images=frames[1:],
                       loop=img.info.get("loop", 0), duration=img.info.get("duration", 100))
        return

    if target == "jpg":
        flatten(img).save(dst, "JPEG", quality=92, optimize=True)
    elif target == "pdf":
        frames = [flatten(f.copy()) for f in ImageSequence.Iterator(img)] if animated else [flatten(img)]
        frames[0].save(dst, "PDF", save_all=True, append_images=frames[1:], resolution=100)
    elif target == "bmp":
        flatten(img).save(dst, "BMP")
    elif target == "ico":
        im = img.convert("RGBA")
        side = max(im.size)
        square = Image.new("RGBA", (side, side), (0, 0, 0, 0))
        square.paste(im, ((side - im.width) // 2, (side - im.height) // 2))
        sizes = [(s, s) for s in (16, 24, 32, 48, 64, 128, 256) if s <= side] or [(side, side)]
        square.save(dst, "ICO", sizes=sizes)
    elif target == "webp":
        img.save(dst, "WEBP", quality=90)
    elif target == "avif":
        img.save(dst, "AVIF", quality=80)
    elif target == "gif":
        img.convert("RGBA" if "A" in img.getbands() or img.mode == "P" else "RGB").save(dst, "GIF")
    elif target == "tiff":
        img.save(dst, "TIFF", compression="tiff_lzw")
    else:  # png
        img.save(dst, target.upper(), optimize=True)


AUDIO_ARGS = {
    "mp3": ["-c:a", "libmp3lame", "-q:a", "2"],
    "wav": ["-c:a", "pcm_s16le"],
    "flac": ["-c:a", "flac"],
    "ogg": ["-c:a", "libvorbis", "-q:a", "6"],
    "m4a": ["-c:a", "aac", "-b:a", "192k"],
    "opus": ["-c:a", "libopus", "-b:a", "128k"],
}
VIDEO_ARGS = {
    "mp4": ["-c:v", "libx264", "-crf", "23", "-preset", "medium", "-pix_fmt", "yuv420p",
            "-c:a", "aac", "-b:a", "192k", "-movflags", "+faststart"],
    "mov": ["-c:v", "libx264", "-crf", "23", "-preset", "medium", "-pix_fmt", "yuv420p",
            "-c:a", "aac", "-b:a", "192k"],
    "mkv": ["-c:v", "libx264", "-crf", "23", "-preset", "medium", "-c:a", "aac", "-b:a", "192k"],
    "webm": ["-c:v", "libvpx-vp9", "-crf", "32", "-b:v", "0", "-row-mt", "1", "-deadline", "good",
             "-cpu-used", "4", "-c:a", "libopus", "-b:a", "128k"],
    "avi": ["-c:v", "mpeg4", "-q:v", "3", "-c:a", "libmp3lame", "-q:a", "2"],
    "gif": ["-vf", "fps=12,scale='min(480,iw)':-2:flags=lanczos,split[a][b];[a]palettegen[p];[b][p]paletteuse",
            "-an", "-loop", "0"],
}


def convert_media(src, dst, target):
    ffmpeg = find_ffmpeg()
    args = VIDEO_ARGS[target] if target in VIDEO_ARGS else ["-vn"] + AUDIO_ARGS[target]
    cmd = [ffmpeg, "-hide_banner", "-loglevel", "error", "-n", "-i", src, "-map_metadata", "0"] + args + [dst]
    p = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace",
                       creationflags=NO_WINDOW)
    if p.returncode != 0:
        if os.path.exists(dst):
            os.remove(dst)
        raise RuntimeError("FFmpeg: " + (p.stderr.strip().splitlines() or ["unknown error"])[-1])


# Office SaveAs format codes (WdSaveFormat / XlFileFormat / PpSaveAsFileType)
WORD_FMT = {"pdf": 17, "docx": 16, "doc": 0, "odt": 23, "rtf": 6, "txt": 7, "html": 10}
EXCEL_FMT = {"xlsx": 51, "xls": 56, "ods": 60, "csv": 62}
PPT_FMT = {"pdf": 32, "pptx": 24, "ppt": 1, "odp": 35}


def convert_word(src, dst, target):
    import win32com.client
    app = win32com.client.DispatchEx("Word.Application")
    app.Visible = False
    app.DisplayAlerts = 0
    try:
        doc = app.Documents.Open(src, ConfirmConversions=False, ReadOnly=True, AddToRecentFiles=False)
        try:
            doc.SaveAs2(dst, FileFormat=WORD_FMT[target], AddToRecentFiles=False)
        finally:
            doc.Close(SaveChanges=0)
    finally:
        app.Quit()


def convert_excel(src, dst, target):
    import win32com.client
    app = win32com.client.DispatchEx("Excel.Application")
    app.Visible = False
    app.DisplayAlerts = False
    try:
        wb = app.Workbooks.Open(src, ReadOnly=True, AddToMru=False)
        try:
            if target == "pdf":
                wb.ExportAsFixedFormat(0, dst)
            else:
                wb.SaveAs(dst, FileFormat=EXCEL_FMT[target])
        finally:
            wb.Close(SaveChanges=False)
    finally:
        app.Quit()


def convert_powerpoint(src, dst, target):
    import win32com.client
    app = win32com.client.DispatchEx("PowerPoint.Application")
    try:
        pres = app.Presentations.Open(src, ReadOnly=True, Untitled=False, WithWindow=False)
        try:
            if target == "png":
                pres.Export(dst, "png")
            else:
                pres.SaveAs(dst, PPT_FMT[target])
        finally:
            pres.Close()
    finally:
        app.Quit()


def output_path(src, target, cat):
    base = os.path.splitext(src)[0]
    if cat == "powerpoint" and target == "png":
        return unique_path(base + " - slides")
    return unique_path(f"{base}.{target}")


def convert(src, target):
    src = os.path.abspath(src)
    target = target.lower()
    ext = os.path.splitext(src)[1].lstrip(".")
    cat = category_of(ext)
    if not cat or target not in targets_for(ext):
        raise ValueError(f".{ext} -> .{target} is not supported")
    dst = output_path(src, target, cat)

    if cat == "image":
        convert_image(src, dst, target)
    elif cat in ("audio", "video"):
        convert_media(src, dst, target)
    else:
        fn = {"word": convert_word, "excel": convert_excel, "powerpoint": convert_powerpoint}[cat]
        with OfficeLock():
            fn(src, dst, target)

    if not os.path.exists(dst):
        raise RuntimeError("The output file was not created")
    return dst


def main():
    if len(sys.argv) < 3:
        print(__doc__)
        return 2
    target, files = sys.argv[1], sys.argv[2:]
    for src in files:
        name = os.path.basename(src)
        slow = category_of(os.path.splitext(src)[1].lstrip(".")) not in (None, "image")
        if slow:
            notify(f"Converting to {target.upper()}...", name)
        try:
            t0 = time.time()
            dst = convert(src, target)
            log(f"OK   {src} -> {dst} ({time.time() - t0:.1f}s)")
            notify("Done", f"{name} -> {os.path.basename(dst)}", os.path.dirname(dst))
        except Exception as e:
            log(f"FAIL {src} -> {target}: {e}\n{traceback.format_exc()}")
            notify("Conversion failed", f"{name}: {e}", error=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
