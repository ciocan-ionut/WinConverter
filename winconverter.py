"""WinConverter - convert files from the Windows right-click menu.

Usage:    WinConverter.exe <target_format> <file> [<file> ...]
          (or, from a clone: pythonw winconverter.py <target_format> <file> ...)
Example:  WinConverter.exe jpg "C:\\Photos\\a.png"
Menu:     WinConverter.exe --register / --unregister

To add formats: edit the FORMAT TABLE below, then run install.bat again.
"""
import contextlib
import csv
import glob
import html
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
import time
import traceback

__version__ = "1.3.1"

APP_NAME = "WinConverter"
APP_ID = "WinConverter.ContextMenu"
DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), APP_NAME)
LOG_FILE = os.path.join(DATA_DIR, "log.txt")
NO_WINDOW = 0x08000000  # CREATE_NO_WINDOW

# ---------------------------------------------------------------------------
# FORMAT TABLE
# ---------------------------------------------------------------------------
IMAGE_IN = ["png", "jpg", "jpeg", "jfif", "webp", "bmp", "gif", "tif", "tiff", "ico", "heic", "heif", "avif"]
IMAGE_OUT = ["png", "jpg", "webp", "bmp", "gif", "tiff", "ico", "avif", "pdf"]

AUDIO_IN = ["mp3", "wav", "flac", "ogg", "m4a", "aac", "wma", "opus", "aiff"]
AUDIO_OUT = ["mp3", "wav", "flac", "ogg", "m4a", "opus"]

VIDEO_IN = ["mp4", "mkv", "avi", "mov", "webm", "wmv", "flv", "m4v", "3gp", "mpg", "mpeg", "ts"]
VIDEO_OUT = ["mp4", "mkv", "webm", "avi", "mov", "gif", "mp3", "wav", "m4a"]

WORD_IN = ["docx", "doc", "odt", "rtf"]
WORD_OUT = ["pdf", "docx", "doc", "odt", "rtf", "txt", "html", "xps"]

EXCEL_IN = ["xlsx", "xlsm", "xls", "ods", "csv", "tsv"]
EXCEL_OUT = ["pdf", "xlsx", "xlsm", "xls", "ods", "csv", "tsv", "xps"]

PPT_IN = ["pptx", "ppt", "ppsx", "odp"]
PPT_OUT = ["pdf", "pptx", "ppt", "ppsx", "odp", "png", "jpg", "xps"]

DATA_IN = ["csv", "tsv", "json", "yaml", "yml"]
DATA_OUT = ["json", "yaml", "csv", "tsv"]

TEXT_IN = ["md", "markdown", "txt"]

# (engine, converter function, inputs, outputs). One extension can appear in
# several rows (e.g. pdf -> docx through Word, pdf -> png through pdfium).
CONVERSIONS = [
    ("pillow", "convert_image", IMAGE_IN, IMAGE_OUT),
    ("ffmpeg", "convert_media", AUDIO_IN, AUDIO_OUT),
    ("ffmpeg", "convert_media", VIDEO_IN, VIDEO_OUT),
    ("word", "convert_word", WORD_IN, WORD_OUT),
    ("pdfium", "convert_pdf", ["pdf"], ["png", "jpg", "txt"]),
    ("excel", "convert_excel", EXCEL_IN, EXCEL_OUT),
    ("powerpoint", "convert_powerpoint", PPT_IN, PPT_OUT),
    ("python", "convert_data", DATA_IN, DATA_OUT),
    ("markdown", "convert_text", TEXT_IN, ["html"]),
    ("word", "convert_text", TEXT_IN, ["pdf", "docx"]),
    # LibreOffice: used when Microsoft Office is missing or fails
    ("libreoffice", "convert_libreoffice", WORD_IN, ["pdf", "docx", "doc", "odt", "rtf", "txt", "html"]),
    ("libreoffice", "convert_libreoffice", EXCEL_IN, ["pdf", "xlsx", "xls", "ods", "csv"]),
    ("libreoffice", "convert_libreoffice", PPT_IN, ["pdf", "pptx", "ppt", "odp"]),
    ("libreoffice", "convert_text_libreoffice", TEXT_IN, ["pdf", "docx"]),
]

# when several rows can do the same conversion, the cheapest one is tried first
# (csv -> tsv in Python, Office before LibreOffice); the others are fallbacks
ENGINE_COST = {"python": 0, "markdown": 0, "pillow": 1, "pdfium": 1, "ffmpeg": 2,
               "word": 3, "excel": 3, "powerpoint": 3, "libreoffice": 4}
OFFICE_ENGINES = ("word", "excel", "powerpoint", "libreoffice")

SAME = {"jpeg": "jpg", "jfif": "jpg", "tif": "tiff", "heif": "heic", "mpeg": "mpg",
        "yml": "yaml", "markdown": "md"}


def norm(ext):
    ext = ext.lower().lstrip(".")
    return SAME.get(ext, ext)


def _ext(path):
    return os.path.splitext(path)[1].lower().lstrip(".")


def rows_for(ext, target):
    ext = ext.lower().lstrip(".")
    rows = [r for r in CONVERSIONS if ext in r[2] and target in r[3] and target != norm(ext)]
    return sorted(rows, key=lambda r: ENGINE_COST[r[0]])


def all_input_exts():
    seen = []
    for row in CONVERSIONS:
        seen += [e for e in row[2] if e not in seen]
    return seen


def targets_for(ext, available_only=False):
    """Formats an extension can be converted to, in menu order."""
    ext = ext.lower().lstrip(".")
    out = []
    for engine, _, ins, outs in CONVERSIONS:
        if ext not in ins or (available_only and not engine_available(engine)):
            continue
        out += [t for t in outs if t != norm(ext) and t not in out]
    return out


def menu_label(ext, target):
    ext = ext.lower().lstrip(".")
    if ext in PPT_IN and target in ("png", "jpg"):
        return f"{target.upper()} (slides)"
    if ext == "pdf" and target in ("png", "jpg"):
        return f"{target.upper()} (pages)"
    if ext in VIDEO_IN and target in AUDIO_OUT:
        return f"{target.upper()} (audio only)"
    if ext == "pdf" and target == "txt":
        return "TXT (text only)"
    return target.upper()


LOG_MAX_BYTES = 1_000_000


def log(msg):
    try:
        os.makedirs(DATA_DIR, exist_ok=True)
        if os.path.exists(LOG_FILE) and os.path.getsize(LOG_FILE) > LOG_MAX_BYTES:
            os.replace(LOG_FILE, LOG_FILE[:-4] + ".old.txt")  # keep one previous log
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
        import pathlib
        uri = pathlib.Path(open_path).as_uri()  # percent-encodes spaces, '#', '%', diacritics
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


def find_ffmpeg(required=True, name="ffmpeg"):
    # the installer puts its own copy next to WinConverter.exe
    here = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
    private = os.path.join(here, "ffmpeg", f"{name}.exe")
    if os.path.exists(private):
        return private
    exe = shutil.which(name)
    if exe:
        return exe
    # Explorer may keep the old PATH until you sign out; look where winget puts it
    local = os.environ.get("LOCALAPPDATA", "")
    for pattern in (
        os.path.join(local, "Microsoft", "WinGet", "Links", f"{name}.exe"),
        os.path.join(local, "Microsoft", "WinGet", "Packages", "*FFmpeg*", "*", "bin", f"{name}.exe"),
        rf"C:\ProgramData\chocolatey\bin\{name}.exe",
        os.path.join(os.path.expanduser("~"), "scoop", "shims", f"{name}.exe"),
        rf"C:\ffmpeg\bin\{name}.exe",
    ):
        hits = glob.glob(pattern)
        if hits:
            return hits[0]
    if required:
        raise RuntimeError("FFmpeg is not installed. Run the WinConverter installer again, "
                           "or: winget install Gyan.FFmpeg")
    return None


def office_app_installed(prog_id):
    import winreg
    try:
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, prog_id + "\\CLSID"))
        return True
    except OSError:
        return False


def _importable(module):
    import importlib
    try:  # a real import also works inside the PyInstaller .exe
        importlib.import_module(module)
        return True
    except ImportError:
        return False


def engine_available(engine):
    return {
        "pillow": lambda: _importable("PIL"),
        "python": lambda: True,
        "markdown": lambda: _importable("markdown"),
        "pdfium": lambda: _importable("pypdfium2"),
        "ffmpeg": lambda: find_ffmpeg(required=False) is not None,
        "word": lambda: office_app_installed("Word.Application"),
        "excel": lambda: office_app_installed("Excel.Application"),
        "powerpoint": lambda: office_app_installed("PowerPoint.Application"),
        "libreoffice": lambda: find_soffice() is not None,
    }[engine]()


def find_soffice():
    for path in (shutil.which("soffice"),
                 os.path.join(os.environ.get("ProgramFiles", r"C:\Program Files"), "LibreOffice", "program", "soffice.exe"),
                 os.path.join(os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"), "LibreOffice", "program", "soffice.exe")):
        if path and os.path.exists(path):
            return path
    return None


MEDIA_SLOTS = 2


class SlotLock:
    """Lets at most `slots` conversions of one kind run at the same time
    (Explorer starts one process per selected file)."""

    def __init__(self, name, slots=1):
        self.name, self.slots = name, slots

    def __enter__(self):
        import msvcrt
        os.makedirs(DATA_DIR, exist_ok=True)
        while True:
            for i in range(self.slots):
                f = open(os.path.join(DATA_DIR, f"{self.name}.{i}.lock"), "a+")
                try:
                    f.seek(0)
                    msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
                    self.f = f
                    return self
                except OSError:
                    f.close()
            time.sleep(0.5)

    def __exit__(self, *a):
        import msvcrt
        try:
            self.f.seek(0)
            msvcrt.locking(self.f.fileno(), msvcrt.LK_UNLCK, 1)
        finally:
            self.f.close()


class PasswordProtected(Exception):
    def __init__(self, src):
        super().__init__(f"{os.path.basename(src)} is password-protected. "
                         "Remove the password (or save an unprotected copy) and try again.")


OOXML = {"docx", "xlsx", "xlsm", "pptx", "ppsx"}
ODF = {"odt", "ods", "odp"}
OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
DUMMY_PASSWORD = "winconverter-no-password"  # wrong on purpose: fail fast instead of a hidden prompt


def is_password_protected(src):
    """Detect encrypted Office files without opening them in Office."""
    ext = _ext(src)
    try:
        with open(src, "rb") as f:
            head = f.read(8)
        if ext in OOXML:
            # normal OOXML files are ZIPs; encrypted ones are wrapped in an OLE container
            return head == OLE_MAGIC
        if ext in ODF:
            import zipfile
            with zipfile.ZipFile(src) as z:
                return b"encryption-data" in z.read("META-INF/manifest.xml")
        if ext in ("xls", "doc") and head == OLE_MAGIC:
            import olefile
            with olefile.OleFileIO(src) as ole:
                if ext == "doc" and ole.exists("WordDocument"):
                    fib = ole.openstream("WordDocument").read(12)
                    return bool(int.from_bytes(fib[10:12], "little") & 0x0100)  # FibBase.fEncrypted
                for name in ("Workbook", "Book"):
                    if ole.exists(name):
                        data = ole.openstream(name).read(64 * 1024)
                        pos = 0
                        while pos + 4 <= len(data):  # BIFF records: type, length, body
                            rtype = int.from_bytes(data[pos:pos + 2], "little")
                            size = int.from_bytes(data[pos + 2:pos + 4], "little")
                            if rtype == 0x002F:  # FILEPASS
                                return True
                            if rtype == 0x000A:  # EOF of the first substream
                                break
                            pos += 4 + size
    except ImportError:
        return False
    except Exception as e:  # damaged file: let the converter report it
        log(f"password check skipped for {src}: {e}")
    return False


def _password_error(e):
    return "password" in str(e).lower()


def folder_for(dst, suffix):
    """report.pdf -> 'report - pages' folder next to it (never overwrites)."""
    return unique_path(os.path.splitext(dst)[0] + f" - {suffix}")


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


def convert_pdf(src, dst, target):
    """PDF -> text, or one image per page (one file for a single page, else a folder)."""
    import pypdfium2 as pdfium
    try:
        pdf = pdfium.PdfDocument(src)
    except pdfium.PdfiumError as e:
        if _password_error(e):
            raise PasswordProtected(src) from None
        raise
    try:
        n = len(pdf)
        if target == "txt":
            with open(dst, "w", encoding="utf-8") as f:
                for i in range(n):
                    if i:
                        f.write("\n\n")
                    f.write(pdf[i].get_textpage().get_text_range().replace("\r\n", "\n"))
            return dst
        out_dir = None if n == 1 else folder_for(dst, "pages")
        if out_dir:
            os.makedirs(out_dir)
        for i in range(n):
            img = pdf[i].render(scale=150 / 72).to_pil()  # 150 DPI
            path = dst if n == 1 else os.path.join(out_dir, f"page-{i + 1:0{len(str(n))}d}.{target}")
            if target == "jpg":
                img.convert("RGB").save(path, "JPEG", quality=90)
            else:
                img.save(path, "PNG", optimize=True)
        return out_dir or dst
    finally:
        pdf.close()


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

# Codecs a container can hold as-is, so we can copy the streams instead of
# re-encoding (e.g. OBS recordings: MKV with H.264 + AAC -> MP4 in seconds).
REMUX_OK = {
    "mp4": ({"h264", "hevc", "av1"}, {"aac", "mp3", "ac3", "eac3"}),
    "mov": ({"h264", "hevc", "prores"}, {"aac", "mp3", "pcm_s16le", "pcm_s24le"}),
    "mkv": ({"h264", "hevc", "av1", "vp8", "vp9", "mpeg4", "mpeg2video"},
            {"aac", "mp3", "ac3", "eac3", "opus", "vorbis", "flac", "pcm_s16le", "pcm_s24le"}),
}


def _run_ffmpeg(args):
    p = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace",
                       creationflags=NO_WINDOW)
    return p.returncode, p.stderr


def probe_codecs(src):
    ffprobe = find_ffmpeg(required=False, name="ffprobe")
    if not ffprobe:
        return None
    p = subprocess.run([ffprobe, "-v", "error", "-show_entries", "stream=codec_type,codec_name",
                        "-of", "json", src], capture_output=True, text=True, encoding="utf-8",
                       errors="replace", creationflags=NO_WINDOW)
    if p.returncode != 0:
        return None
    streams = json.loads(p.stdout or "{}").get("streams", [])
    video = {s["codec_name"] for s in streams if s.get("codec_type") == "video"}
    audio = {s["codec_name"] for s in streams if s.get("codec_type") == "audio"}
    return video, audio


def try_remux(ffmpeg, src, dst, target):
    """Copy streams into the new container without re-encoding, if possible."""
    if target not in REMUX_OK or _ext(src) not in VIDEO_IN:
        return False
    codecs = probe_codecs(src)
    if not codecs or not codecs[0]:
        return False
    video, audio = codecs
    ok_v, ok_a = REMUX_OK[target]
    if not video <= ok_v or not audio <= ok_a:
        return False
    args = [ffmpeg, "-hide_banner", "-loglevel", "error", "-n", "-i", src,
            "-map", "0:v", "-map", "0:a?", "-map_metadata", "0", "-c", "copy"]
    if target == "mp4":
        args += ["-movflags", "+faststart"]
    if "hevc" in video and target in ("mp4", "mov"):
        args += ["-tag:v", "hvc1"]  # so Windows/Apple players recognise HEVC
    code, err = _run_ffmpeg(args + [dst])
    if code != 0:
        log(f"remux failed, re-encoding instead: {err.strip()[-300:]}")
        if os.path.exists(dst):
            os.remove(dst)
        return False
    return True


def convert_media(src, dst, target):
    ffmpeg = find_ffmpeg()
    if try_remux(ffmpeg, src, dst, target):
        return
    args = VIDEO_ARGS[target] if target in VIDEO_ARGS else ["-vn"] + AUDIO_ARGS[target]
    code, err = _run_ffmpeg([ffmpeg, "-hide_banner", "-loglevel", "error", "-n", "-i", src,
                             "-map_metadata", "0"] + args + [dst])
    if code != 0:
        if os.path.exists(dst):
            os.remove(dst)
        raise RuntimeError("FFmpeg: " + (err.strip().splitlines() or ["unknown error"])[-1])


WORD_FMT = {"pdf": 17, "xps": 18, "docx": 16, "doc": 0, "odt": 23, "rtf": 6, "txt": 7, "html": 10}
EXCEL_FMT = {"xlsx": 51, "xlsm": 52, "xls": 56, "ods": 60, "csv": 62}
PPT_FMT = {"pdf": 32, "xps": 33, "pptx": 24, "ppt": 1, "ppsx": 28, "odp": 35}


OFFICE_TIMEOUT = 300  # seconds; a hidden Office dialog would otherwise hang forever


MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3  # never run macros in files we open


class OfficeApp:
    """Starts a private, invisible Office instance with macros disabled,
    and kills it if it hangs."""

    def __init__(self, prog_id, exe):
        self.prog_id, self.exe = prog_id, exe
        self.killed = False

    def _pids(self):
        out = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {self.exe}", "/FO", "CSV", "/NH"],
                             capture_output=True, text=True, creationflags=NO_WINDOW).stdout
        return {int(line.split('","')[1]) for line in out.splitlines() if line.startswith('"')}

    def _own_pid(self):
        """Exact PID from the app's window handle (Excel, PowerPoint)."""
        for attr in ("Hwnd", "HWND"):
            try:
                import win32process
                return {win32process.GetWindowThreadProcessId(int(getattr(self.app, attr)))[1]}
            except Exception:
                continue
        return None

    def __enter__(self):
        import threading
        import win32com.client
        before = self._pids()
        self.app = win32com.client.DispatchEx(self.prog_id)
        self.app.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
        # Word has no window handle; fall back to "the instance that just appeared"
        self.new_pids = self._own_pid() or (self._pids() - before)
        self.timer = threading.Timer(OFFICE_TIMEOUT, self._kill)
        self.timer.daemon = True
        self.timer.start()
        return self.app

    def _kill(self):
        self.killed = True
        log(f"{self.exe} did not finish in {OFFICE_TIMEOUT}s, killing it")
        for pid in self.new_pids:
            subprocess.run(["taskkill", "/PID", str(pid), "/F"], capture_output=True,
                           creationflags=NO_WINDOW)

    def __exit__(self, *exc):
        self.timer.cancel()
        try:
            self.app.Quit()
        except Exception:
            pass
        # timer.finished is also set by cancel(), so track the kill ourselves
        if self.killed and exc[0] is not None:
            raise RuntimeError(f"{self.exe} stopped responding and was closed")


def word_save(src, dst, target):
    with OfficeApp("Word.Application", "WINWORD.EXE") as app:
        app.Visible = False
        app.DisplayAlerts = 0
        doc = app.Documents.Open(src, ConfirmConversions=False, ReadOnly=True,
                                 AddToRecentFiles=False, Visible=False,
                                 PasswordDocument=DUMMY_PASSWORD)
        try:
            doc.SaveAs2(dst, FileFormat=WORD_FMT[target], AddToRecentFiles=False, Encoding=65001)
        finally:
            doc.Close(SaveChanges=0)


def convert_word(src, dst, target):
    word_save(src, dst, target)


def sniff_delimiter(text, default=","):
    try:
        return csv.Sniffer().sniff(text[:20000], delimiters=",;\t|").delimiter
    except csv.Error:
        return "\t" if "\t" in text.split("\n", 1)[0] else default


def ansi_codepage():
    """Windows' legacy 'ANSI' encoding, e.g. cp1250 on Romanian systems."""
    try:
        import ctypes
        return f"cp{ctypes.windll.kernel32.GetACP()}"
    except Exception:
        return "cp1252"


def read_text(path):
    with open(path, "rb") as f:
        raw = f.read()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    for enc in ("utf-8-sig", ansi_codepage()):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, LookupError):
            pass
    return raw.decode("latin-1")


def convert_excel(src, dst, target):
    tmp = tempfile.mkdtemp(prefix="winconverter-")
    with OfficeApp("Excel.Application", "EXCEL.EXE") as app:
        try:
            _excel_convert(app, src, dst, target, tmp)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


def _excel_convert(app, src, dst, target, tmp):
    app.Visible = False
    app.DisplayAlerts = False
    if _ext(src) in ("csv", "tsv"):
        # Excel ignores the delimiter for *.csv files, so open a .txt copy
        # with the delimiter we detected (handles ';' CSVs from EU locales).
        text = read_text(src)
        delim = sniff_delimiter(text, "\t" if _ext(src) == "tsv" else ",")
        txt = os.path.join(tmp, "data.txt")
        with open(txt, "w", encoding="utf-8") as f:
            f.write(text)
        opts = {"Tab": delim == "\t", "Semicolon": delim == ";", "Comma": delim == ","}
        if delim == "|":
            opts.update(Other=True, OtherChar="|")
        app.Workbooks.OpenText(txt, Origin=65001, StartRow=1, DataType=1, TextQualifier=1,
                               ConsecutiveDelimiter=False, Space=False, **opts)
        wb = app.ActiveWorkbook
    else:
        wb = app.Workbooks.Open(src, ReadOnly=True, AddToMru=False)
    try:
        if target in ("pdf", "xps"):
            wb.ExportAsFixedFormat(0 if target == "pdf" else 1, dst)
        elif target == "tsv":
            tmp_csv = os.path.join(tmp, "out.csv")
            wb.SaveAs(tmp_csv, FileFormat=EXCEL_FMT["csv"])
            with open(tmp_csv, encoding="utf-8-sig", newline="") as f:
                rows = list(csv.reader(f))
            with open(dst, "w", encoding="utf-8", newline="") as f:
                csv.writer(f, delimiter="\t").writerows(rows)
        else:
            wb.SaveAs(dst, FileFormat=EXCEL_FMT[target])
    finally:
        wb.Close(SaveChanges=False)


def convert_powerpoint(src, dst, target):
    with OfficeApp("PowerPoint.Application", "POWERPNT.EXE") as app:
        # "file::password" syntax: a wrong password errors out instead of prompting
        pres = app.Presentations.Open(f"{src}::{DUMMY_PASSWORD}", ReadOnly=True, Untitled=False,
                                      WithWindow=False)
        try:
            if target in ("png", "jpg"):
                out_dir = folder_for(dst, "slides")
                pres.Export(out_dir, target)
                return out_dir
            pres.SaveAs(dst, PPT_FMT[target])
        finally:
            pres.Close()


# --convert-to filters where LibreOffice's default isn't what we want
LO_FILTER = {
    "txt": 'txt:Text (encoded):UTF8',
    "csv": "csv:Text - txt - csv (StarCalc):44,34,76,1",  # comma, quote, UTF-8
    "html": "html:HTML (StarWriter)",
}


def convert_libreoffice(src, dst, target):
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice is not installed")
    profile = os.path.join(DATA_DIR, "libreoffice-profile")  # private: never touches the user's own LibreOffice
    tmp = tempfile.mkdtemp(prefix="winconverter-")
    try:
        cmd = [soffice, "--headless", "--norestore", "--nologo", "--nolockcheck",
               "-env:UserInstallation=" + pathlib_uri(profile),
               "--convert-to", LO_FILTER.get(target, target), "--outdir", tmp]
        if _ext(src) in ("csv", "tsv"):
            delim = sniff_delimiter(read_text(src), "\t" if _ext(src) == "tsv" else ",")
            cmd.append(f"--infilter=CSV:{ord(delim)},34,76,1")
        elif _ext(src) == "html":
            cmd.append("--infilter=HTML (StarWriter)")  # open as a normal document, not a web page
        proc = subprocess.Popen(cmd + [src], stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                                creationflags=NO_WINDOW)
        try:
            out, err = proc.communicate(timeout=OFFICE_TIMEOUT)
        except subprocess.TimeoutExpired:
            subprocess.run(["taskkill", "/PID", str(proc.pid), "/T", "/F"], capture_output=True,
                           creationflags=NO_WINDOW)
            raise RuntimeError("LibreOffice stopped responding and was closed")
        produced = [f for f in os.listdir(tmp) if f.lower().endswith("." + target)]
        if not produced:
            msg = (err or out).decode("utf-8", "replace").strip().splitlines()
            raise RuntimeError("LibreOffice: " + (msg[-1] if msg else "conversion failed"))
        shutil.move(os.path.join(tmp, produced[0]), dst)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def pathlib_uri(path):
    import pathlib
    return pathlib.Path(path).as_uri()


def _flatten(obj, prefix=""):
    """{'a': {'b': 1}} -> {'a.b': 1}; lists become JSON text."""
    out = {}
    for k, v in obj.items():
        key = f"{prefix}{k}"
        if isinstance(v, dict):
            out.update(_flatten(v, key + "."))
        elif isinstance(v, list):
            out[key] = json.dumps(v, ensure_ascii=False)
        else:
            out[key] = "" if v is None else v
    return out


def _to_records(data):
    if isinstance(data, dict):
        lists = [v for v in data.values() if isinstance(v, list)]
        data = lists[0] if len(lists) == 1 else [data]
    if not isinstance(data, list) or not all(isinstance(r, dict) for r in data):
        raise ValueError("Only a list of objects can become a table (CSV/TSV)")
    return [_flatten(r) for r in data]


def convert_data(src, dst, target):
    ext = norm(_ext(src))
    text = read_text(src)
    if ext in ("csv", "tsv"):
        delim = sniff_delimiter(text, "\t" if ext == "tsv" else ",")
        rows = list(csv.reader(io.StringIO(text), delimiter=delim))
        if target in ("csv", "tsv"):
            data = rows
        else:
            header, body = (rows[0], rows[1:]) if rows else ([], [])
            data = [dict(zip(header, r)) for r in body]
    elif ext == "json":
        data = json.loads(text)
    else:
        import yaml
        data = yaml.safe_load(text)

    if target == "json":
        with open(dst, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2, default=str)
    elif target == "yaml":
        import yaml
        with open(dst, "w", encoding="utf-8") as f:
            yaml.safe_dump(data, f, allow_unicode=True, sort_keys=False)
    else:
        delim = "\t" if target == "tsv" else ","
        with open(dst, "w", encoding="utf-8-sig" if target == "csv" else "utf-8", newline="") as f:
            w = csv.writer(f, delimiter=delim)
            if ext in ("csv", "tsv"):
                w.writerows(data)
            else:
                records = _to_records(data)
                header = []
                for r in records:
                    header += [k for k in r if k not in header]
                w.writerow(header)
                w.writerows([[r.get(k, "") for k in header] for r in records])


HTML_PAGE = """<!doctype html>
<html><head><meta charset="utf-8"><title>{title}</title>
<style>
body {{ font-family: Calibri, "Segoe UI", Arial, sans-serif; font-size: 11pt; line-height: 1.45;
       max-width: 46em; margin: 2em auto; padding: 0 1em; color: #222; }}
pre, code {{ font-family: Consolas, monospace; background: #f4f4f4; }}
pre {{ padding: .6em; white-space: pre-wrap; }}
table {{ border-collapse: collapse; }} th, td {{ border: 1px solid #bbb; padding: .3em .6em; }}
blockquote {{ border-left: 3px solid #ccc; margin-left: 0; padding-left: 1em; color: #555; }}
.txt {{ white-space: pre-wrap; }}
</style></head><body>
{body}
</body></html>
"""


def text_to_html(src):
    text = read_text(src)
    title = html.escape(os.path.splitext(os.path.basename(src))[0])
    if norm(_ext(src)) == "md":
        import markdown
        body = markdown.markdown(text, extensions=["tables", "fenced_code", "sane_lists"])
    else:
        body = f'<div class="txt">{html.escape(text)}</div>'
    return HTML_PAGE.format(title=title, body=body)


def convert_text(src, dst, target, save=None):
    page = text_to_html(src)
    if target == "html":
        with open(dst, "w", encoding="utf-8") as f:
            f.write(page)
        return
    tmp = tempfile.mkdtemp(prefix="winconverter-")
    try:
        tmp_html = os.path.join(tmp, "page.html")
        with open(tmp_html, "w", encoding="utf-8") as f:
            f.write(page)
        (save or word_save)(tmp_html, dst, target)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def convert_text_libreoffice(src, dst, target):
    convert_text(src, dst, target, save=convert_libreoffice)


def _run_row(row, src, dst, target):
    engine, fn_name, _, _ = row
    if engine in OFFICE_ENGINES:
        lock = SlotLock("office")
    elif engine == "ffmpeg":
        lock = SlotLock("media", MEDIA_SLOTS)
    else:
        lock = contextlib.nullcontext()
    with lock:
        result = globals()[fn_name](src, dst, target)
    out = result or dst
    if not os.path.exists(out):
        raise RuntimeError("The output file was not created")
    return out


def convert(src, target, engine=None):
    """Convert one file; returns the output path (a file or a folder).
    If an engine fails, the next one that can do the job is tried
    (e.g. Microsoft Office, then LibreOffice). `engine` forces one engine."""
    src = os.path.abspath(src)
    target = target.lower()
    ext = _ext(src)
    rows = [r for r in rows_for(ext, target)
            if (engine is None or r[0] == engine) and engine_available(r[0])]
    if not rows:
        raise ValueError(f".{ext} -> .{target} is not supported")
    if is_password_protected(src):
        raise PasswordProtected(src)

    dst = unique_path(f"{os.path.splitext(src)[0]}.{target}")
    first_error = None
    for i, row in enumerate(rows):
        try:
            return _run_row(row, src, dst, target)
        except PasswordProtected:
            raise
        except Exception as e:
            if row[0] in OFFICE_ENGINES and _password_error(e):
                raise PasswordProtected(src) from None
            if os.path.isfile(dst):
                os.remove(dst)
            first_error = first_error or e
            if i == len(rows) - 1:
                raise first_error  # the preferred engine's error is usually the clearest
            log(f"{row[0]} failed for {src} -> {target} ({error_text(e)}); trying {rows[i + 1][0]}")


def error_text(e):
    """Readable message, e.g. the text inside a COM error from Office."""
    info = getattr(e, "excepinfo", None)
    if info and len(info) > 2 and info[2]:
        return " ".join(str(info[2]).split())
    return str(e)


def is_slow(src, target):
    rows = rows_for(_ext(src), target.lower())
    return bool(rows) and rows[0][0] in ("ffmpeg",) + OFFICE_ENGINES


FROZEN = getattr(sys, "frozen", False)  # running as WinConverter.exe (PyInstaller)


def exe_menu_setup(action):
    """WinConverter.exe --register / --unregister (run by the installer)."""
    import menu
    if action == "--unregister":
        menu.unregister()
        return 0
    icon = os.path.join(getattr(sys, "_MEIPASS", os.path.dirname(sys.executable)), "icon.ico")
    n_ext, n_conv = menu.register(f'"{sys.executable}"', icon, out=log)
    log(f"menu registered: {n_ext} file types, {n_conv} conversions")
    return 0


def main():
    args = sys.argv[1:]
    if args and args[0] in ("--register", "--unregister"):
        return exe_menu_setup(args[0])
    if args and args[0] == "--version":
        print(__version__)
        return 0
    if len(args) < 2:
        print(__doc__)
        return 2
    quiet = os.environ.get("WINCONVERTER_QUIET") == "1"  # tests: no notifications
    say = (lambda *a, **k: None) if quiet else notify
    target, files = args[0], args[1:]
    failed = 0
    for src in files:
        name = os.path.basename(src)
        if is_slow(src, target):
            say(f"Converting to {target.upper()}...", name)
        try:
            t0 = time.time()
            dst = convert(src, target)
            log(f"OK   {src} -> {dst} ({time.time() - t0:.1f}s)")
            where = dst if os.path.isdir(dst) else os.path.dirname(dst)
            say("Done", f"{name} -> {os.path.basename(dst)}", where)
        except Exception as e:
            failed += 1
            log(f"FAIL {src} -> {target}: {e}\n{traceback.format_exc()}")
            say("Conversion failed", f"{name}: {error_text(e)}", error=True)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
