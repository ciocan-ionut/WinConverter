"""The "Convert to" right-click menu: add it to / remove it from the registry.

Used by WinConverter.exe (--register / --unregister, run by the installer) and by
install.py (developer install from a clone). Writes only to HKEY_CURRENT_USER.
Conversions whose engine is missing (FFmpeg, Office, LibreOffice) are left out,
so the menu never offers something that can't work; register again after
installing one of them to add its conversions.
"""
import winreg

import winconverter as ch

VERB = ch.APP_NAME  # registry key name (not shown)
MENU_LABEL = "Convert to"
ASSOC = "Software\\Classes\\SystemFileAssociations"
AUMID_KEY = "Software\\Classes\\AppUserModelId\\" + ch.APP_ID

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


def _delete_tree(path):
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, path, 0, winreg.KEY_ALL_ACCESS) as k:
            while True:
                try:
                    sub = winreg.EnumKey(k, 0)
                except OSError:
                    break
                _delete_tree(path + "\\" + sub)
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
    except FileNotFoundError:
        pass


def _set_values(path, values):
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path) as k:
        for name, val in values.items():
            winreg.SetValueEx(k, name, 0, winreg.REG_SZ, val)


def make_icon(path):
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
    im.save(path, sizes=[(16, 16), (24, 24), (32, 32), (48, 48), (256, 256)])


def refresh_explorer():
    """Tell the running Explorer that file associations changed, so the menu
    shows up right away instead of after a restart or sign-out."""
    import ctypes
    SHCNE_ASSOCCHANGED, SHCNF_IDLIST = 0x08000000, 0x0000
    ctypes.windll.shell32.SHChangeNotify(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, None, None)


def unregister():
    exts = []
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, ASSOC) as k:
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
        _delete_tree(f"{ASSOC}\\{ext}\\shell\\{VERB}")
    _delete_tree(AUMID_KEY)
    refresh_explorer()


def register(command, icon, out=print):
    """command: how to start the converter, e.g. '"C:\\...\\WinConverter.exe"';
    each menu item runs: <command> <format> "<file>"."""
    unregister()
    _set_values(AUMID_KEY, {"DisplayName": ch.APP_NAME, "IconUri": icon})

    for engine, (what, hint) in ENGINES.items():
        if ch.engine_available(engine):
            out(f"  [ ok ] {what}")
        else:
            out(f"  [skip] {what:<50} {hint}")

    n_ext = n_conv = 0
    for ext in ch.all_input_exts():
        targets = ch.targets_for(ext, available_only=True)
        if not targets:
            continue
        base = f"{ASSOC}\\.{ext}\\shell\\{VERB}"
        _set_values(base, {"MUIVerb": MENU_LABEL, "SubCommands": "", "Icon": icon})
        for i, target in enumerate(targets):
            sub = f"{base}\\shell\\{i:02d}_{target}"
            _set_values(sub, {"MUIVerb": ch.menu_label(ext, target), "MultiSelectModel": "Player"})
            _set_values(sub + "\\command", {"": f'{command} {target} "%1"'})
            n_conv += 1
        n_ext += 1
    refresh_explorer()
    return n_ext, n_conv
