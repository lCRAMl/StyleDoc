# AUTOBUILD.py
#
# Baut StyleDoc mit PyInstaller als Programmordner (startet in etwa einer Sekunde; eine
# einzelne EXE müsste bei jedem Start alles erst auspacken). Schreibt build_version.py
# (Version aus git), bündelt das Icon, legt die Vorlage.docx neben die Exe (dort bleibt
# sie in Word änderbar), startet den Selbsttest des gebauten Programms und richtet die
# Startmenü-Verknüpfung "StyleDoc" auf den neuen Build. Eine daran angeheftete Kachel
# startet so immer die neueste Version.
# Übernommen aus LayerForge/AUTOBUILD.py.
#
# Aufruf:   python AUTOBUILD.py
# Ergebnis: output/StyleDoc_<version>/StyleDoc_<version>.exe (+ _internal/, Vorlage.docx)

import os
import shutil
import subprocess
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path

from styledoc import APP_NAME

# Die Statuszeilen mit Emoji dürfen einen Build nicht abbrechen, dessen Ausgabe in eine
# Datei oder eine Konsole mit alter Codepage (cp1252) geht.
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

# =========================
# EINSTELLUNGEN
# =========================

ICON_PATH = "styledoc/resources/styledoc.ico"

# Datendateien, die PyInstaller nicht über Importe findet: Quelle -> Ordner im Build.
# Der Code sucht sie relativ zu seinem Paket, die Ordnernamen müssen also passen.
DATA_PATHS = {
    "styledoc/resources": "styledoc/resources",
}

# Liegen neben der Exe statt in _internal: der Benutzer soll sie ändern können.
BESIDE_EXE = ["Vorlage.docx"]

# Nie bündeln: eine zweite Qt-Anbindung (auf diesem Rechner installiert, darf nicht mit
# PyQt6 gemischt werden) und Pakete, die nur Tests oder andere Programme brauchen.
EXCLUDES = ["PySide6", "shiboken6", "tkinter", "pytest", "pytestqt", "reportlab", "IPython",
            "matplotlib", "PIL", "numpy", "cv2", "pandas", "scipy"]

# Große Dateien, die die Hooks mitnehmen, StyleDoc aber nie lädt; nach dem Build und vor
# dem Selbsttest entfernt, damit der Test beweist, dass es ohne sie geht.
PRUNE = [
    "_internal/PyQt6/Qt6/bin/opengl32sw.dll",      # Software-OpenGL; StyleDoc nutzt keins
]

ENTRY_SCRIPT = "StyleDoc.py"
VERSION_FILE = "build_version.py"
OUTPUT_DIR = Path("output")
BUILD_DIR = Path("pyinstaller_build")


# =========================
# VERSION
# =========================

def git(*args: str) -> str:
    return subprocess.check_output(["git", *args]).decode().strip()


def get_git_version() -> str:
    try:
        # Nur Release-Tags der Form v1.2.3.
        return git("describe", "--tags", "--long", "--match", "v[0-9]*")
    except Exception:
        return "0.0.0-0-unknown"


def get_git_commit() -> str:
    try:
        return git("rev-parse", "--short", "HEAD")
    except Exception:
        return "unknown"


def get_git_commit_url() -> str:
    try:
        commit = git("rev-parse", "HEAD")
        remote = git("config", "--get", "remote.origin.url")
        # SSH-Adresse in HTTPS umschreiben, ".git" am Ende weglassen
        if remote.startswith("git@github.com:"):
            remote = remote.replace("git@github.com:", "https://github.com/", 1)
        return f"{remote.removesuffix('.git')}/commit/{commit}"
    except Exception:
        return "unknown-commit-url"


def write_version_file(version: str, build_time: str, commit: str, commit_url: str) -> None:
    content = f'''# AUTOMATISCH ERZEUGT - von AUTOBUILD.py geschrieben, nicht einchecken
APP_NAME = "{APP_NAME}"
VERSION = "{version}"
BUILD_TIME = "{build_time}"
COMMIT = "{commit}"
COMMIT_URL = "{commit_url}"
'''
    Path(VERSION_FILE).write_text(content, encoding="utf-8")
    print(f"✅ Versionsdatei geschrieben: {VERSION_FILE}")


# =========================
# VERKNÜPFUNG
# =========================

def get_start_menu_programs_dir() -> str:
    """Der Ordner "Startmenü\\Programme" des Benutzers (auch bei umgeleiteten Profilen)."""
    CSIDL_PROGRAMS = 0x0002
    SHGFP_TYPE_CURRENT = 0
    try:
        import ctypes
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(0, CSIDL_PROGRAMS, 0, SHGFP_TYPE_CURRENT, buf) == 0 \
                and buf.value:
            return buf.value
    except Exception:
        pass
    appdata = os.environ.get("APPDATA") or os.path.join(
        "C:\\Users", os.environ.get("USERNAME", ""), "AppData", "Roaming")
    return os.path.join(appdata, "Microsoft", "Windows", "Start Menu", "Programs")


def create_shortcut(app_name: str, target_exe: Path, working_dir: Path) -> Path | None:
    """Legt Startmenü\\Programme\\<app_name>.lnk an oder richtet sie neu aus.

    Der Name trägt absichtlich keine Version: eine daran angeheftete Startkachel bleibt
    nach jedem Build gültig und startet immer den neuesten. (Heftet man die Exe selbst
    an, legt Windows eine Verknüpfung mit Version an, die beim nächsten Build veraltet.)
    """
    try:
        import pythoncom
        from win32com.shell import shell

        pythoncom.CoInitialize()          # nötig, bevor die Verknüpfung entsteht
        target = os.path.realpath(target_exe)
        for _ in range(50):
            if os.path.exists(target) and os.path.getsize(target) > 0:
                break
            time.sleep(0.1)
        else:
            raise FileNotFoundError("Exe noch nicht fertig: " + target)

        shortcut_dir = get_start_menu_programs_dir()
        os.makedirs(shortcut_dir, exist_ok=True)
        shortcut_path = os.path.join(shortcut_dir, f"{app_name}.lnk")
        link = pythoncom.CoCreateInstance(shell.CLSID_ShellLink, None,
                                          pythoncom.CLSCTX_INPROC_SERVER, shell.IID_IShellLinkW)
        link.SetPath(target)
        link.SetWorkingDirectory(os.path.realpath(working_dir))
        link.SetDescription(app_name)
        link.SetIconLocation(target, 0)
        link.QueryInterface(pythoncom.IID_IPersistFile).Save(shortcut_path, 0)
        print(f"🔗 Startmenü-Verknüpfung zeigt auf den neuen Build: {shortcut_path}")
        return Path(shortcut_path)
    except Exception as exc:
        print(f"⚠ Verknüpfung nicht angelegt: {exc}")
        return None


def start_tile_present(shortcut: Path) -> bool:
    """True, wenn das Startmenü eine Kachel für diese Verknüpfung hat (Export-StartLayout)."""
    with tempfile.TemporaryDirectory() as tmp:
        layout = Path(tmp) / "layout.xml"
        subprocess.run(["powershell", "-NoProfile", "-Command",
                        f"Export-StartLayout -Path '{layout}'"], capture_output=True, timeout=60)
        if not layout.exists():
            return False
        text = layout.read_text(encoding="utf-8", errors="ignore").lower()
    return f"\\{shortcut.name.lower()}" in text


def check_start_tile(shortcut: Path) -> None:
    """Meldet, ob die Startkachel da ist; anlegen kann dieses Skript sie nicht.

    Windows 10 verweigert "An Start anheften" jedem Programm außer dem Explorer (das
    Shell-Verb liefert E_ACCESSDENIED). Anheften bleibt also ein Rechtsklick; weil der
    Name der Verknüpfung gleich bleibt, folgt die Kachel danach jedem Build.
    """
    if start_tile_present(shortcut):
        print("📌 Startkachel vorhanden - sie startet jetzt den neuen Build")
    else:
        print(f"📌 Noch keine Startkachel. Einmal anheften: Start > Alle Apps > {shortcut.stem} >"
              " Rechtsklick > An Start anheften. Jeder spätere Build hält sie aktuell.")


# =========================
# PYINSTALLER
# =========================

def build_pyinstaller(name: str) -> Path:
    """Baut direkt nach OUTPUT_DIR/<name>/ und gibt diesen Ordner zurück.

    Absichtlich an Ort und Stelle: einen frischen Build auf dem Netzlaufwerk zu
    verschieben scheitert, solange der Virenscanner die neuen DLLs noch offen hält.
    """
    cmd = [
        sys.executable, "-m", "PyInstaller",
        "--noconfirm",
        "--clean",
        "--windowed",
        f"--name={name}",
        f"--distpath={OUTPUT_DIR}",
        f"--workpath={BUILD_DIR / 'work'}",
        f"--specpath={BUILD_DIR}",
        f"--icon={Path(ICON_PATH).resolve()}",
    ]
    for source, target in DATA_PATHS.items():
        cmd.append(f"--add-data={Path(source).resolve()}{os.pathsep}{target}")
    for module in EXCLUDES:
        cmd.append(f"--exclude-module={module}")
    cmd.append(ENTRY_SCRIPT)

    print("\n🚀 Build läuft:\n")
    print(" ".join(cmd), "\n")
    subprocess.run(cmd, check=True)
    return OUTPUT_DIR / name


def copy_beside_exe(folder: Path) -> None:
    for name in BESIDE_EXE:
        shutil.copy2(name, folder / Path(name).name)
        print(f"📄 Neben die Exe gelegt: {Path(name).name}")


def prune(folder: Path) -> None:
    freed = 0
    for pattern in PRUNE:
        for path in folder.glob(pattern):
            freed += path.stat().st_size
            path.unlink()
    print(f"🧹 {freed / 1048576:.0f} MB ungenutzter Dateien entfernt")


def selftest(exe: Path) -> bool:
    """Startet das gebaute Programm im Selbsttest; es prüft Vorlage, Daten, Word und Fenster."""
    report = BUILD_DIR / "selftest.txt"
    result = subprocess.run([str(exe), "--selftest", str(report.resolve())], timeout=180)
    if report.exists():
        print(report.read_text(encoding="utf-8"))
    return result.returncode == 0


def clean() -> None:
    shutil.rmtree(BUILD_DIR, ignore_errors=True)


# =========================
# ABLAUF
# =========================

def main() -> int:
    # Alle Pfade oben, git und PyInstaller arbeiten relativ zum Projektordner; der Build
    # darf also nicht davon abhängen, wo er gestartet wurde.
    os.chdir(Path(__file__).resolve().parent)
    print("🔧 Build gestartet ...")
    version = get_git_version()
    build_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    commit = get_git_commit()
    commit_url = get_git_commit_url()
    print(f"📦 Git-Version: {version}")
    print(f"⏱ Build-Zeit: {build_time}")
    print(f"🔗 Commit: {commit}")
    print(f"🌐 Commit-URL: {commit_url}")
    write_version_file(version, build_time, commit, commit_url)

    safe_app = APP_NAME.replace(" ", "")
    safe_version = version.replace("+", "_").replace(" ", "_")
    name = f"{safe_app}_{safe_version}"
    target = build_pyinstaller(name)
    copy_beside_exe(target)
    prune(target)
    exe = (target / f"{name}.exe").resolve()

    ok = selftest(exe)
    print("🧪 Selbsttest", "bestanden" if ok else "FEHLGESCHLAGEN")
    if ok:
        shortcut = create_shortcut(safe_app, exe, target)
        if shortcut is not None:
            check_start_tile(shortcut)
    clean()
    print(f"\n{'✅ FERTIG' if ok else '❌ BUILD UNBRAUCHBAR'}: {exe}")
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
