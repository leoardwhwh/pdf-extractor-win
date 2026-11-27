# -*- mode: python ; coding: utf-8 -*-
# PyInstaller 配置：onedir + 无控制台窗口。
# rapidocr_onnxruntime 自带 onnx 模型文件，onnxruntime 带推理 DLL，必须 collect_all 全量收集。
from PyInstaller.utils.hooks import collect_all

datas, binaries, hiddenimports = [], [], []
for pkg in ("rapidocr_onnxruntime", "onnxruntime", "certifi"):
    d, b, h = collect_all(pkg)
    datas += d
    binaries += b
    hiddenimports += h

# extract / pipeline 是动态 import 的本地模块；其余是 rapidocr 的间接依赖，兜底显式声明
hiddenimports += ["extract", "pipeline", "PIL", "pyclipper", "shapely", "yaml", "cv2"]

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    exclude_binaries=True,
    name="PdfExtractor",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,          # GUI 程序，不弹黑色控制台
    icon=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=False,
    name="PdfExtractor",
)