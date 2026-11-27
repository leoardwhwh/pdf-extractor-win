#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""zip 解压 + 并发 PDF 提取 + Excel 汇总 的编排层（GUI 与 CLI 共用）。

核心字段抽取完全复用 extract.py，这里只负责：
  1. 解压缩包（中文文件名修复 / 嵌套 zip / 防路径穿越）
  2. 收集 PDF 并发跑 extract.process_one
  3. 汇总写 Excel，返回结果摘要
"""
import os
import shutil
import zipfile
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

import extract


# ==================== 解压 ====================
def _fixed_name(info):
    """zip 内中文文件名修复：无 UTF-8 标志位时 Python 按 cp437 解码，需还原成 gbk。"""
    if info.flag_bits & 0x800:
        return info.filename
    try:
        return info.filename.encode("cp437").decode("gbk")
    except (UnicodeEncodeError, UnicodeDecodeError):
        return info.filename


def _safe_target(dest, name):
    """防 zip 路径穿越：去掉盘符 / .. / 空段，保证落在 dest 内。"""
    name = name.replace("\\", "/")
    if ":" in name.split("/")[0]:
        name = name.split("/", 1)[-1] if "/" in name else ""
    parts = [p for p in name.split("/") if p not in ("", ".", "..")]
    if not parts:
        return None
    return dest.joinpath(*parts)


def extract_zip(zip_path, dest_dir, log=print):
    """解压 zip 到 dest_dir（嵌套 zip 递归解到同名子目录），返回其中的 PDF 列表。"""
    dest_dir = Path(dest_dir)
    dest_dir.mkdir(parents=True, exist_ok=True)
    inner_zips = []
    with zipfile.ZipFile(zip_path) as zf:
        for info in zf.infolist():
            name = _fixed_name(info)
            if "__MACOSX" in name or name.endswith(".DS_Store"):
                continue
            target = _safe_target(dest_dir, name)
            if target is None:
                continue
            if info.is_dir():
                target.mkdir(parents=True, exist_ok=True)
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info) as src, open(target, "wb") as out:
                shutil.copyfileobj(src, out)
            if target.suffix.lower() == ".zip":
                inner_zips.append(target)
    for z in inner_zips:
        log("发现嵌套压缩包，继续解压: %s" % z.name)
        extract_zip(z, z.with_suffix(""), log)
    return collect_pdfs(dest_dir)


def collect_pdfs(root):
    root = Path(root)
    if root.is_file():
        return [root] if root.suffix.lower() == ".pdf" else []
    return sorted(f for f in root.rglob("*")
                  if f.suffix.lower() == ".pdf" and not f.name.startswith("."))


def prepare_input(input_path, out_dir, log=print):
    """zip -> 解压目录；pdf / 文件夹原样。返回 (PDF 列表, 汇总文件名前缀)。"""
    p = Path(input_path)
    out_dir = Path(out_dir)
    if p.suffix.lower() == ".zip":
        dest = out_dir / (p.stem + "_解压")
        log("解压 %s -> %s" % (p.name, dest))
        pdfs = extract_zip(p, dest, log)
        return pdfs, p.stem
    if p.is_file() and p.suffix.lower() == ".pdf":
        return [p], p.stem
    if p.is_dir():
        return collect_pdfs(p), p.name
    raise ValueError("不支持的输入：%s（仅支持 zip / pdf / 文件夹）" % p)


# ==================== 流水线 ====================
def run(input_path, out_dir=None, workers=None, pages=10, dpi=200,
        vl="auto", progress=None, log=print):
    """完整流水线。progress(done, total, row) 每完成一份回调一次。

    返回 {"excel", "out_dir", "total", "ok", "bad"}。
    """
    p = Path(input_path).expanduser()
    out_dir = Path(out_dir).expanduser() if out_dir else p.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    pdfs, stem = prepare_input(p, out_dir, log)
    if not pdfs:
        raise ValueError("没有找到 PDF 文件")

    # 引擎与 VL 配置写进环境变量，spawn 出的子进程重新 import extract 时读到同一份
    extract.set_ocr("rapid")
    extract.set_vl(vl, warn=False)
    log("OCR 引擎: %s | 手写电话模型精读: %s"
        % (extract.engine_label(),
           "开启 " + extract.VL_MODEL if extract.VL_MODE == "on" else "关闭（本地 OCR + 截图人工核对）"))

    workers = workers or min(8, os.cpu_count() or 4)
    shot_dir = out_dir / "电话截图"
    shot_dir.mkdir(parents=True, exist_ok=True)

    total = len(pdfs)
    log("共 %d 份 PDF，并发 %d，每份最多 %d 页，dpi=%d" % (total, workers, pages, dpi))
    rows = []
    if total == 1:
        row = extract.process_one(pdfs[0], pages, dpi, shot_dir)
        rows.append(row)
        if progress:
            progress(1, 1, row)
    else:
        with ProcessPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(extract.process_one, f, pages, dpi, shot_dir): f for f in pdfs}
            done = 0
            for fut in as_completed(futs):
                f = futs[fut]
                try:
                    row = fut.result()
                except Exception as exc:
                    row = {"文件名": f.name, "质量": "处理失败", "备注": str(exc)[:300]}
                rows.append(row)
                done += 1
                if progress:
                    progress(done, total, row)

    order = {f.name: i for i, f in enumerate(pdfs)}
    rows.sort(key=lambda r: order.get(r.get("文件名", ""), 99999))
    excel = out_dir / ("工伤认定汇总_%s.xlsx" % stem)
    extract.write_excel(rows, str(excel))
    ok = sum(1 for r in rows if r.get("质量") == "OK")
    log("完成 -> %s（正常 %d / %d，需人工复核 %d）" % (excel, ok, len(rows), len(rows) - ok))
    return {"excel": str(excel), "out_dir": str(out_dir), "total": len(rows),
            "ok": ok, "bad": len(rows) - ok}