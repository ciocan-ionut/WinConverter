"""Install / uninstall the WinConverter right-click menu.

  python install.py            -> install (or reinstall after editing formats)
  python install.py uninstall  -> remove everything

Writes only to HKEY_CURRENT_USER (no admin needed) and copies the app to
%LOCALAPPDATA%\\WinConverter. Categories whose engine is missing (FFmpeg,
Microsoft Office) are skipped, so the menu never offers a conversion that
can't work. Install the missing engine and run this again to add them.
"""
import os
import shutil
import sys
import winreg

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import winconverter as ch

VERB = ch.APP_NAME  # registry key name (not shown)
MENU_LABEL = "Convert to"
ASSOC = "Software\\Classes\\SystemFileAssociations"
AUMID_KEY = "Software\\Classes\\AppUserModelId\\" + ch.APP_ID
INSTALL_DIR = ch.DATA_DIR
ICON = os.path.join(INSTALL_DIR, "icon.ico")

ENGINES = {
    "pillow": ("images", "pip install Pillow"),
    "ffmpeg": ("audio, video", "winget install Gyan.FFmpeg"),
    "word": ("Word documents, Markdown/TXT -> PDF/DOCX", "needs Microsoft Word"),
    "excel": ("spreadsheets", "needs Microsoft Excel"),
    "powerpoint": ("presentations", "needs Microsoft PowerPoint"),
    "pdfium": ("PDF -> images", "pip install pypdfium2"),
    "python": ("CSV / TSV / JSON", ""),
    "markdown": ("Markdown -> HTML", "pip install markdown"),
    "libreoffice": ("documents with LibreOffice (when Office is missing or fails)",
                    "winget install TheDocumentFoundation.LibreOffice"),
}


def delete_tree(root, path):
    try:
        with winreg.OpenKey(root, path, 0, winreg.KEY_ALL_ACCESS) as k:
            while True:
                try:
                    sub = winreg.EnumKey(k, 0)
                except OSError:
                    break
                delete_tree(root, path + "\\" + sub)
        winreg.DeleteKey(root, path)
    except FileNotFoundError:
        pass


def set_values(path, values):
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path) as k:
        for name, val in values.items():
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, val)


def make_icon():
    from PIL import Image, ImageDraw
    s = 256
    im = Image.new("RGBA", (s, s), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([8, 8, s - 8, s - 8], radius=56, fill=(37, 99, 235, 255))
    w = (255, 255, 255, 255)
    d.rectangle([60, 82, 160, 108], fill=w)          # arrow right (top)
    d.polygon([(150, 52), (205, 95), (150, 138)], fill=w)
    d.rectangle([96, 148, 196, 174], fill=w)         # arrow left (bottom)
    d.polygon([(106, 118), (51, 161), (106, 204)], fill=w)
    im.save(ICON, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (256, 256)])


def uninstall_registry():
    hkcu = winreg.HKEY_CURRENT_USER
    exts = []
    try:
        with winreg.OpenKey(hkcu, ASSOC) as k:
            i = 0
            while True:
                try:
                    exts.append(winreg.EnumKey(k, i))
                    i += 1
                except OSError:
                    break
    except FileNotFoundError:
        pass
    # remove from every extension, including ones dropped from the table since
    for ext in exts:
        delete_tree(hkcu, f"{ASSOC}\\{ext}\\shell\\{VERB}")
    delete_tree(hkcu, AUMID_KEY)


def is_store_python():
    """Microsoft Store Python writes the registry into a private copy that
    Explorer never reads, so the menu would silently not appear."""
    path = (sys.executable + sys.prefix).lower()
    return "windowsapps" in path or "pythonsoftwarefoundation" in path


def install():
    if is_store_python():
        sys.exit("Python from the Microsoft Store can't add right-click menu entries.\n"
                 "Install Python from python.org (or: winget install Python.Python.3.13),\n"
                 "then run install.bat again.")
    pythonw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")
    if not os.path.exists(pythonw):
        sys.exit(f"pythonw.exe not found next to {sys.executable}")

    os.makedirs(INSTALL_DIR, exist_ok=True)
    script = os.path.join(INSTALL_DIR, "winconverter.py")
    shutil.copy2(os.path.join(HERE, "winconverter.py"), script)
    make_icon()

    uninstall_registry()
    set_values(AUMID_KEY, {"DisplayName": ch.APP_NAME, "IconUri": ICON})

    print()
    for engine, (what, hint) in ENGINES.items():
        if ch.engine_available(engine):
            print(f"  [ ok ] {what}")
        else:
            print(f"  [skip] {what:<50} {hint}")

    n_ext = n_conv = 0
    for ext in ch.all_input_exts():
        targets = ch.targets_for(ext, available_only=True)
        if not targets:
            continue
        base = f"{ASSOC}\\.{ext}\\shell\\{VERB}"
        set_values(base, {"MUIVerb": MENU_LABEL, "SubCommands": "", "Icon": ICON})
        for i, target in enumerate(targets):
            sub = f"{base}\\shell\\{i:02d}_{target}"
            set_values(sub, {"MUIVerb": ch.menu_label(ext, target), "MultiSelectModel": "Player"})
            set_values(sub + "\\command", {"": f'"{pythonw}" "{script}" {target} "%1"'})
            n_conv += 1
        n_ext += 1

    refresh_explorer()
    print(f"\nWinConverter {ch.__version__} installed to {INSTALL_DIR}")
    print(f"{n_ext} file types, {n_conv} conversions.")
    print('Windows 11: right-click a file > "Show more options" (or Shift + right-click) > Convert to')


def refresh_explorer():
    """Tell the running Explorer that file associations changed, so the menu
    shows up right away instead of after a restart or sign-out."""
    import ctypes
    SHCNE_ASSOCCHANGED, SHCNF_IDLIST = 0x08000000, 0x0000
    ctypes.windll.shell32.SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, None, None)


def uninstall():
    uninstall_registry()
    refresh_explorer()
    shutil.rmtree(INSTALL_DIR, ignore_errors=True)
    print("WinConverter uninstalled.")


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1].lower() == "uninstall":
        uninstall()
    else:
        install()
