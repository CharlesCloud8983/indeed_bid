# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import get_package_paths
orderedmultidict_path = get_package_paths('orderedmultidict')[1]
a = Analysis(
    ['main.py', 'bid_record.py', 'exp_manage.py', 'experience_to_docx.py', 'gpt_helper.py', 'jd_extractor.py', 'job_bidder.py', 'resume_creator.py', 'resume_extractor.py', 'url_processor.py', 'utils.py'],
    pathex=['.'],
    binaries=[],
    datas=
    [
        (f'{orderedmultidict_path}/__version__.py', 'orderedmultidict')
    ],
    hiddenimports=['jinja2'],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='main',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=True,
    disable_windowed_traceback=False,
    runtime_tmpdir=None,
    onefile=True,  # :point_left: THIS is the key line
)