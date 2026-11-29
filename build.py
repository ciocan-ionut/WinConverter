"""Build WinConverter.exe (PyInstaller) and WinConverter-Setup.exe (Inno Setup).

    python -m pip install -r requirements.txt pyinstaller
    python build.py              # dist\\WinConverter\\ and dist\\WinConverter-Setup.exe
    python build.py --no-setup   # only the .exe folder

Needs Inno Setup 6 for the installer (winget install JRSoftware.InnoSetup).
"""
import glob
import os
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.abspath(__file__))
BUILD = os.path.join(ROOT, "build")
DIST = os.path.join(ROOT, "dist")
sys.path.insert(0, ROOT)
import winconverter as ch
import menu

VERSION_INFO = """VSVersionInfo(
  ffi=FixedFileInfo(filevers={v}, prodvers={v}),
  kids=[StringFileInfo([StringTable('040904B0', [
    StringStruct('CompanyName', 'ciocan-ionut'),
    StringStruct('FileDescription', 'WinConverter - convert files from the right-click menu'),
    StringStruct('FileVersion', '{s}'),
    StringStruct('InternalName', 'WinConverter'),
    StringStruct('LegalCopyright', 'MIT License'),
    StringStruct('OriginalFilename', 'WinConverter.exe'),
    StringStruct('ProductName', 'WinConverter'),
    StringStruct('ProductVersion', '{s}')])]),
    VarFileInfo([VarStruct('Translation', [1033, 1200])])]
)
"""


def find_iscc():
    for pattern in (r"C:\Program Files (x86)\Inno Setup*\ISCC.exe", r"C:\Program Files\Inno Setup*\ISCC.exe",
                    os.path.join(os.environ.get("LOCALAPPDATA", ""), "Programs", "Inno Setup*", "ISCC.exe")):
        hits = glob.glob(pattern)
        if hits:
            return hits[0]
    return shutil.which("iscc")


def main():
    shutil.rmtree(BUILD, ignore_errors=True)
    shutil.rmtree(DIST, ignore_errors=True)
    os.makedirs(BUILD)
    icon = os.path.join(BUILD, "icon.ico")
    menu.make_icon(icon)

    parts = (ch.__version__.split(".") + ["0", "0", "0"])[:4]
    with open(os.path.join(BUILD, "version_info.txt"), "w", encoding="utf-8") as f:
        f.write(VERSION_INFO.format(v=tuple(int(x) for x in parts), s=ch.__version__))

    subprocess.run([
        sys.executable, "-m", "PyInstaller", "--noconfirm", "--clean",
        "--name", "WinConverter",
        "--windowed",  # no console window when started from the menu
        "--icon", icon,
        "--version-file", os.path.join(BUILD, "version_info.txt"),
        "--add-data", f"{icon};.",
        # loaded dynamically, so PyInstaller can't see them by itself
        "--collect-all", "pillow_heif",
        "--collect-all", "pypdfium2",
        "--collect-all", "pypdfium2_raw",
        "--collect-submodules", "markdown.extensions",
        "--hidden-import", "menu",
        "--distpath", DIST, "--workpath", os.path.join(BUILD, "pyinstaller"), "--specpath", BUILD,
        os.path.join(ROOT, "winconverter.py"),
    ], check=True, cwd=ROOT)
    print(f"\nBuilt {os.path.join(DIST, 'WinConverter', 'WinConverter.exe')}")

    if "--no-setup" in sys.argv:
        return
    iscc = find_iscc()
    if not iscc:
        sys.exit("Inno Setup not found (winget install JRSoftware.InnoSetup), or use --no-setup")
    subprocess.run([iscc, f"/DAppVersion={ch.__version__}", os.path.join(ROOT, "installer", "WinConverter.iss")],
                   check=True, cwd=ROOT)
    print(f"Built {os.path.join(DIST, 'WinConverter-Setup.exe')}")


if __name__ == "__main__":
    main()
