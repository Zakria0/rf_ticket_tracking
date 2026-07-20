# rf_tracker.spec
# PyInstaller build specification for RF Ticket Tracker.
# Build with:  pyinstaller rf_tracker.spec

import sys
from pathlib import Path

block_cipher = None

a = Analysis(
    ["main.py"],
    pathex=["."],
    binaries=[],
    datas=[
        # Nothing bundled — all user data lives outside the exe
    ],
    hiddenimports=[
        # openpyxl internals that PyInstaller misses
        "openpyxl.cell._writer",
        "openpyxl.styles.stylesheet",
        "openpyxl.reader.excel",
        "openpyxl.reader.strings",
        "openpyxl.writer.excel",
        # xml is required by openpyxl — must NOT be excluded
        "xml",
        "xml.etree",
        "xml.etree.ElementTree",
        "xml.etree.cElementTree",
        "xml.dom",
        "xml.dom.minidom",
        # matplotlib backends
        "matplotlib.backends.backend_agg",
        "matplotlib.backends.backend_pdf",
        # numpy internals
        "numpy.core._methods",
        "numpy.lib.format",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # Things we definitely don't need
        "pytest",
        "IPython",
        "jupyter",
        "sphinx",
        "docutils",
        "setuptools",
        "distutils",
        "email",
        # xml is intentionally NOT excluded — openpyxl depends on xml.etree
        "xmlrpc",
        "http.server",
        "ftplib",
        "imaplib",
        "poplib",
        "smtplib",
        "telnetlib",
        "unittest",
        "pdb",
        "test",
        "_pytest",
        "curses",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name="rf_ticket_tracker",
    debug=False,
    bootloader_ignore_signals=False,
    strip=True,
    upx=False,         # Disabled: UPX often corrupts python3.dll on Windows
    upx_exclude=[],
    runtime_tmpdir=None,
    # On Windows: no console window (GUI app).
    # On Linux:   console is expected.
    console=(sys.platform != "win32"),
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # icon="assets/icon.ico",  # Uncomment and add an .ico file if desired
)
