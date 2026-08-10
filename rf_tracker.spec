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
        # ── openpyxl internals ────────────────────────────────────────────────
        "openpyxl.cell._writer",
        "openpyxl.styles.stylesheet",
        "openpyxl.reader.excel",
        "openpyxl.reader.strings",
        "openpyxl.writer.excel",
        # openpyxl image/drawing support (used by generate_charts.py build_excel)
        "openpyxl.drawing.image",
        "openpyxl.drawing.spreadsheet_drawing",
        "openpyxl.drawing.xdr",
        # ── xml — required by openpyxl (must NOT be excluded) ────────────────
        "xml",
        "xml.etree",
        "xml.etree.ElementTree",
        "xml.etree.cElementTree",
        "xml.dom",
        "xml.dom.minidom",
        # ── matplotlib — all submodules used by generate_charts.py ───────────
        "matplotlib.backends.backend_agg",   # non-interactive PNG rendering
        "matplotlib.backends.backend_pdf",
        "matplotlib.patheffects",            # white-stroke text effect on green IN labels
        "matplotlib.patches",
        "matplotlib.lines",
        "matplotlib.font_manager",
        "matplotlib.ticker",
        "matplotlib.transforms",
        "matplotlib.figure",
        "matplotlib.axes",
        "matplotlib.axes._axes",
        "matplotlib.axes._base",
        "matplotlib.axis",
        "matplotlib.text",
        "matplotlib.colors",
        "matplotlib.cm",
        "matplotlib.image",
        "matplotlib.collections",
        "matplotlib.legend",
        "matplotlib.artist",
        "matplotlib.scale",
        "matplotlib.gridspec",
        "matplotlib.container",
        # pyparsing — used by matplotlib._fontconfig_pattern (font name parsing)
        "pyparsing",
        "pyparsing.core",
        "pyparsing.helpers",
        "pyparsing.actions",
        "pyparsing.common",
        "pyparsing.exceptions",
        # ── numpy internals ───────────────────────────────────────────────────
        "numpy.lib.format",
        # ── Pillow — image I/O used by matplotlib + openpyxl image embedding ─
        "PIL",
        "PIL.Image",
        "PIL.PngImagePlugin",
        "PIL.JpegImagePlugin",
        "PIL.BmpImagePlugin",
        "PIL.TiffImagePlugin",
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
        # NOTE: 'unittest' must NOT be excluded — pyparsing.testing (a matplotlib
        #       dependency) imports it at module load time and will crash otherwise.
        # NOTE: 'pdb' intentionally kept in — harmless and sometimes pulled in transitively.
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
    # On Windows: console enabled so stdout/stderr can be viewed.
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # icon="assets/icon.ico",  # Uncomment and add an .ico file if desired
)
