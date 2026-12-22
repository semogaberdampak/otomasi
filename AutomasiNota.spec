# -*- mode: python ; coding: utf-8 -*-


a = Analysis(
    ['app_automasi.py'],
    pathex=[],
    binaries=[],
    datas=[('tombol_preview.png', '.'), ('tombol_next.png', '.'), ('CHANGELOG.md', '.')],
    # cv2 + numpy wajib dibundel: pyautogui.locateOnScreen(confidence=...)
    # membutuhkan OpenCV. Tanpa keduanya, deteksi tombol selalu gagal di .exe.
    hiddenimports=['tkcalendar', 'babel.numbers', 'cv2', 'numpy', 'pyscreeze'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['pandas', 'scipy', 'matplotlib', 'pyarrow', 'psycopg2', 'psycopg', 'torch', 'sklearn', 'IPython', 'PyQt5', 'PyQt6', 'PySide2', 'PySide6', 'wx', 'notebook', 'pytest', 'sqlalchemy', 'pymupdf4llm', 'pymupdf_layout'],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name='AutomasiNota',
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
)
