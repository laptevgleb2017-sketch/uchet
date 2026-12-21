# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller spec для «Учёт» (Windows, onefile).
Сборка: pyinstaller build.spec --clean --noconfirm
Результат: dist/Учёт.exe
"""
import os
import sys

SPEC_DIR = os.path.abspath(SPECPATH)
LIBS_DIR = os.path.join(SPEC_DIR, 'libs')
ICON_PATH = os.path.join(SPEC_DIR, 'app.ico')

extra_paths = []
datas = []
if os.path.isdir(LIBS_DIR):
    sys.path.insert(0, LIBS_DIR)
    extra_paths.append(LIBS_DIR)
    datas.append((LIBS_DIR, 'libs'))

hiddenimports = [
    'openpyxl',
    'openpyxl.cell._writer',
    'openpyxl.worksheet._writer',
    'tkinter',
    'tkinter.ttk',
    'tkinter.filedialog',
    'tkinter.messagebox',
    'tkinter.simpledialog',
    'tkinter.font',
]

for mod, subs in [
    ('ttkbootstrap', ['ttkbootstrap']),
    ('tkinterdnd2', ['tkinterdnd2', 'tkinterdnd2.TkinterDnD']),
    ('PIL', ['PIL._tkinter_finder']),
    ('xlrd', ['xlrd']),
]:
    try:
        __import__(mod)
        hiddenimports.extend(subs)
    except ImportError:
        pass

try:
    import matplotlib
    hiddenimports += [
        'matplotlib',
        'matplotlib.backends.backend_tkagg',
        'matplotlib.figure',
    ]
except ImportError:
    pass

excludes = [
    'numpy', 'scipy', 'pandas', 'IPython', 'jupyter',
    'PyQt5', 'PyQt6', 'PySide2', 'PySide6',
    'wx', 'gtk',
    'test', 'unittest', 'pydoc', 'doctest',
]

block_cipher = None

a = Analysis(
    ['main.py'],
    pathex=extra_paths,
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=excludes,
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
    name='Учёт',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=ICON_PATH if os.path.exists(ICON_PATH) else None,
)
