"""Build a portable Windows executable without embedding credentials or tokens."""

import hashlib
import importlib.metadata
import json
import os
from pathlib import Path
import platform
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from src.paths import APP_VERSION


def main():
    if sys.platform != "win32":
        raise SystemExit("Build the Windows release on Windows.")
    output = ROOT / "dist"
    work = ROOT / "build"
    work.mkdir(exist_ok=True)
    version = work / "windows-version.txt"
    parts = tuple(int(part) for part in APP_VERSION.split(".")) + (0,)
    version.write_text(
        "VSVersionInfo(\n"
        f"ffi=FixedFileInfo(filevers={parts}, prodvers={parts}, mask=0x3f, flags=0x0, OS=0x40004, fileType=0x1, subtype=0x0, date=(0, 0)),\n"
        "kids=[StringFileInfo([StringTable('040904B0', [\n"
        "StringStruct('CompanyName', 'chrismikh'),\n"
        "StringStruct('FileDescription', 'EV Bet Calculator'),\n"
        f"StringStruct('FileVersion', '{APP_VERSION}'),\n"
        "StringStruct('InternalName', 'ev-bet-calculator'),\n"
        "StringStruct('OriginalFilename', 'ev-bet-calculator.exe'),\n"
        "StringStruct('ProductName', 'EV Bet Calculator'),\n"
        f"StringStruct('ProductVersion', '{APP_VERSION}')\n"
        "])]), VarFileInfo([VarStruct('Translation', [1033, 1200])])]\n)\n",
        encoding="utf-8",
    )
    env = dict(os.environ, PYINSTALLER_CONFIG_DIR=str(work / "pyinstaller-cache"))
    command = [
        sys.executable, "-m", "PyInstaller", "--noconfirm", "--onefile", "--windowed",
        "--name", "ev-bet-calculator", "--paths", str(ROOT),
        "--distpath", str(output), "--workpath", str(work / "pyinstaller"), "--specpath", str(work),
        "--version-file", str(version), "--add-data", f"{ROOT / 'src' / 'icons'};icons",
    ]
    for module in ("matplotlib", "numpy", "pandas", "scipy", "tkinter", "pytest", "tests"):
        command.extend(("--exclude-module", module))
    command.append(str(ROOT / "src" / "main.py"))
    subprocess.run(command, cwd=ROOT, env=env, check=True)

    executable = output / "ev-bet-calculator.exe"
    # Inspect the actual bundle before making it available for publication.
    from PyInstaller.archive.readers import CArchiveReader
    archive = CArchiveReader(str(executable))
    forbidden = {"client_secrets.json", "token.json", ".env"}
    leaked = [name for name in archive.toc if Path(name.replace("\\", "/")).name.lower() in forbidden]
    if leaked:
        raise RuntimeError(f"Private configuration was included in the executable: {leaked}")
    shutil.copyfile(ROOT / "client_secrets.example.json", output / "client_secrets.example.json")
    (output / "WINDOWS-README.txt").write_text(
        f"EV Bet Calculator {APP_VERSION} - Windows x64\n\n"
        "1. Put ev-bet-calculator.exe in a folder you can keep. Python is not required.\n"
        "2. Place your Google Desktop OAuth client_secrets.json beside the executable.\n"
        "   The example JSON shows the required format and contains placeholders only.\n"
        "   Include your Firebase project_id and firebase_api_key inside installed.\n"
        "3. Enable Firestore and Google Sign-In in your Firebase project.\n"
        "4. Launch the executable and sign in with Google.\n\n"
        "Saved login tokens are stored in %LOCALAPPDATA%\\EV Bet Calculator\\token.json.\n"
        "Your configuration and saved logins are not included in this release.\n"
        "Windows may display a SmartScreen prompt because the executable is unsigned.\n",
        encoding="utf-8",
    )
    manifest = {
        "version": APP_VERSION, "python": platform.python_version(), "architecture": platform.machine(),
        "dependencies": {name: importlib.metadata.version(name) for name in
                         ("pyinstaller", "PyQt6", "PyQt6-Qt6", "openpyxl", "requests", "google-auth", "google-auth-oauthlib")},
    }
    (output / "build-info.json").write_text(json.dumps(manifest, indent=2), encoding="utf-8")
    files = [executable, output / "client_secrets.example.json", output / "WINDOWS-README.txt", output / "build-info.json"]
    checksums = [f"{hashlib.sha256(path.read_bytes()).hexdigest()}  {path.name}" for path in files]
    (output / "SHA256SUMS.txt").write_text("\n".join(checksums) + "\n", encoding="utf-8")
    print(f"Built version {APP_VERSION}: {executable} ({executable.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
