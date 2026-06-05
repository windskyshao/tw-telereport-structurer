# -*- mode: python ; coding: utf-8 -*-
# 電傳謄本結構化 - onefile 打包（比照「電子謄本結構化」GUI_transcript_pdf 1141021-01.spec）
#
# 用法（在專案根 D:\projects\A 執行）：
#     pyinstaller 電傳謄本結構化.spec --noconfirm
# 產出：dist\電傳謄本結構化v{版本}.exe（單一檔），版本自動取自 telereport_simple.__version__
#
# 產出後請把該 exe 放到 main.py（地籍資料查詢系統）exe 同層目錄，
# main.py 會以 glob「電傳謄本結構化*.exe」自動抓最新版啟動。

import os
import re

# telereport 模組所在資料夾
_CODE = os.path.join('電傳謄本系統', '程式碼')

# 版本：從 telereport_simple.__version__ 取（單一來源，不寫死）
with open(os.path.join(_CODE, 'telereport_simple.py'), encoding='utf-8') as _f:
    _ver = re.search(r'__version__\s*=\s*["\']([^"\']+)["\']', _f.read()).group(1)
_exe_name = f'電傳謄本結構化v{_ver}'

# RapidOCR 模型路徑（動態取得套件位置，不寫死）
import rapidocr_onnxruntime
_rapidocr_path = os.path.dirname(rapidocr_onnxruntime.__file__)

block_cipher = None

a = Analysis(
    [os.path.join(_CODE, 'GUI_telereport.py')],
    pathex=[_CODE],  # 讓 telereport_* / segment_name_mapping 能被 import
    binaries=[],
    datas=[
        # 電傳本地模組
        (os.path.join(_CODE, 'telereport_simple.py'), '.'),
        (os.path.join(_CODE, 'telereport_merger.py'), '.'),
        (os.path.join(_CODE, 'telereport_output_writer.py'), '.'),
        (os.path.join(_CODE, 'telereport_ocr_fallback.py'), '.'),
        (os.path.join(_CODE, 'segment_name_mapping.py'), '.'),
        # 專案根的共用模組
        ('pdf_parser.py', '.'),
        ('base_dir_helper.py', '.'),
        # RapidOCR 模型與設定
        (os.path.join(_rapidocr_path, 'models'), 'rapidocr_onnxruntime/models'),
        (os.path.join(_rapidocr_path, 'config.yaml'), 'rapidocr_onnxruntime'),
    ],
    hiddenimports=[
        'rapidocr_onnxruntime', 'onnxruntime', 'pyclipper',
        'fitz', 'PIL', 'cv2', 'numpy',
        'pandas', 'openpyxl',
        # 本地模組
        'telereport_simple', 'telereport_merger', 'telereport_output_writer',
        'telereport_ocr_fallback', 'segment_name_mapping',
        'pdf_parser', 'base_dir_helper',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # 排除不需要的大型套件以縮小體積
        'torch', 'torch.utils', 'torchvision',
        'tensorflow', 'tensorflow-cpu',
        'scipy', 'matplotlib', 'sklearn', 'scikit-learn', 'scikit-image',
        'sqlalchemy', 'pygments', 'lxml', 'cryptography',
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
    name=_exe_name,
    debug=False,
    bootloader_ignore_signals=False,
    strip=True,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,  # GUI 程式不顯示控制台
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)
