# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller onedir specification for PUB-Rettung 2.0.

Produces both:
- PUB-Rettung.exe (windowless GUI executable, console=False)
- PUB-Rettung-CLI.exe (console Dual-Use CLI executable, console=True, sharing _internal/)
"""

block_cipher = None

a = Analysis(
    ["pub_rescue/__main__.py"],
    pathex=["."],
    binaries=[],
    datas=[
        ("SKILL.md", "."),
        ("llms.txt", "."),
        ("llm.txt", "."),
        ("LICENSE", "."),
        ("NOTICE", "."),
        ("THIRD_PARTY_LICENSES.txt", "."),
    ],
    hiddenimports=[
        "pub_rescue",
        "pub_rescue.core",
        "pub_rescue.cli",
        "pub_rescue.gui",
        "pub_rescue.i18n",
        "pub_rescue.libreoffice",
        "PySide6.QtCore",
        "PySide6.QtGui",
        "PySide6.QtWidgets",
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter",
        "PyQt5",
        "PyQt6",
        "matplotlib",
        "numpy",
        "pandas",
        "scipy",
        "sklearn",
        "PIL",
        "cv2",
        "pytest",
        "ruff",
        "IPython",
        "jupyter",
        "setuptools",
        "pip",
        "wheel",
        "pdf2docx",
        "fitz",
        "pymupdf",
        "PySide6.QtWebEngine",
        "PySide6.QtWebEngineCore",
        "PySide6.QtWebEngineWidgets",
        "PySide6.QtMultimedia",
        "PySide6.QtMultimediaWidgets",
        "PySide6.Qt3DCore",
        "PySide6.Qt3DRender",
        "PySide6.QtCharts",
        "PySide6.QtDataVisualization",
        "PySide6.QtNetwork",
        "PySide6.QtBluetooth",
        "PySide6.QtPositioning",
        "PySide6.QtSensors",
        "PySide6.QtSerialPort",
        "PySide6.QtSvg",
        "PySide6.QtTest",
        "PySide6.QtXml",
        "PySide6.QtDesigner",
        "PySide6.QtHelp",
        "PySide6.QtOpenGL",
        "PySide6.QtOpenGLWidgets",
        "PySide6.QtPdf",
        "PySide6.QtPdfWidgets",
        "PySide6.QtQuick",
        "PySide6.QtQml",
    ],
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe_gui = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PUB-Rettung",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
)

exe_cli = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="PUB-Rettung-CLI",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
)

coll = COLLECT(
    exe_gui,
    exe_cli,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=False,
    upx_exclude=[],
    name="PUB-Rettung",
)
