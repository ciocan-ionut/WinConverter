"""Developer install: run WinConverter from this clone, without building the .exe.

  python install.py            -> install (or reinstall after editing formats)
  python install.py uninstall  -> remove everything

Regular users install WinConverter-Setup.exe from the GitHub releases instead.
This copies the scripts to %LOCALAPPDATA%\\WinConverter and adds the right-click
menu to HKEY_CURRENT_USER (no admin needed).
"""
import os
import shutil
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import winconverter as ch
import menu

INSTALL_DIR = ch.DATA_DIR
ICON = os.path.join(INSTALL_DIR, "icon.ico")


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
    menu.make_icon(ICON)

    print()
    n_ext, n_conv = menu.register(f'"{pythonw}" "{script}"', ICON)
    print(f"\nWinConverter {ch.__version__} installed to {INSTALL_DIR}")
    print(f"{n_ext} file types, {n_conv} conversions.")
    print('Windows 11: right-click a file > "Show more options" (or Shift + right-click) > Convert to')


def uninstall():
    menu.unregister()
    shutil.rmtree(INSTALL_DIR, ignore_errors=True)
    print("WinConverter uninstalled.")


if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1].lower() == "uninstall":
        uninstall()
    else:
        install()
