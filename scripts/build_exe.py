"""Build dist/InvoiceGenerator/InvoiceGenerator.exe with PyInstaller.   python scripts/build_exe.py"""

import sys
from pathlib import Path

import PyInstaller.__main__

ROOT = Path(__file__).resolve().parents[1]

PyInstaller.__main__.run([
    str(ROOT / "scripts" / "launcher.py"),
    "--name", "InvoiceGenerator",
    "--windowed",
    "--noconfirm",
    "--icon", str(ROOT / "scripts" / "icon.ico"),
    "--recursive-copy-metadata", "invoice-generator",  # with the licences of the libraries inside
    "--paths", str(ROOT),
    "--add-data", f"{ROOT / 'sample_data'}:sample_data",
    "--add-data", f"{ROOT / 'invoice_generator' / 'templates'}:invoice_generator/templates",
    "--distpath", str(ROOT / "dist"),
    "--workpath", str(ROOT / "build" / "pyinstaller"),
    "--specpath", str(ROOT / "build"),
    *sys.argv[1:],
])
