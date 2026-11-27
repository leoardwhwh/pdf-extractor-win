#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
工伤认定卷宗 PDF -> Excel 结构化提取（macOS / Apple Vision OCR）

用法:
    # 批量（先拿 5 个试跑，确认字段对再全量）
    python3 extract.py -i ~/Desktop/CamScanner -o 工伤认定汇总.xlsx -w 8

    # 单文件调试：打印原始 OCR 文本 + 每个字段的证据行
    python3 extract.py -i a.pdf -o test.xlsx --debug

    # 更快：只 OCR 前 6 页
    python3 extract.py -i ~/Desktop/CamScanner -o out.xlsx --pages 6

    # 只处理前 20 个文件（冒烟）
    python3 extract.py -i ~/Desktop/CamScanner -o out.xlsx --limit 20

    # 手写电话自动用 VL 模型精读（auto：读到 BASE_MODEL_API_KEY 就开，键不住自动降级）
    python3 extract.py -i ~/Desktop/CamScanner -o out.xlsx --vl on --vl-model qwen3.5-ocr
"""
import argparse
import multiprocessing
import os
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import traceback
from concurrent.futures import ProcessPoolExecutor, as_completed
from pathlib import Path

import fitz

# ---------------- 路径（兼容源码运行与 PyInstaller 单文件） ----------------
# PyInstaller onefile 运行时会把资源解压到临时目录执行，__file__ 随之变成那里的路径。
# 所以拆成两个目录：RES_DIR 放打包进去的资源，APP_DIR 放用户可改的东西（vl.env / 输出）。
FROZEN = bool(getattr(sys, "frozen", False))
RES_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
APP_DIR = Path(sys.executable).resolve().parent if FROZEN else Path(__file__).resolve().parent

OCR_BIN = RES_DIR / "vision_ocr2"
OCR_SWIFT = RES_DIR / "vision_ocr2.swift"

# ---------------- OCR 引擎 ----------------
# macOS 走 Apple Vision（原生、快、印刷体近乎全对）；其他平台走 RapidOCR（onnxruntime CPU 推理）。
# 两者都输出 0-1 归一化、左上原点的 bbox，所以下游 parse_ocr_output 与字段抽取逻辑完全共用。
IS_MAC = sys.platform == "darwin"
OCR_MODE = os.getenv("PDFX_OCR", "auto")   # auto / vision / rapid
OCR_ENGINE = ""                            # 运行期解析出的实际引擎
OCR_WORKERS = int(os.getenv("PDFX_OCR_WORKERS", "1") or 1)

# ---------------- 可调参数 ----------------
CROP_TOP = 0.025      # 裁掉顶部 URL/时间戳水印（相对页面高度）
CROP_BOTTOM = 0.950   # 裁掉底部"扫描全能王"+条码+页码
OCR_TIMEOUT = 900     # 单个 PDF 的 OCR 超时（秒）

FIELDS = ["姓名", "身份证号", "联系电话", "单位", "申请人", "受理时间", "认定时间", "认定结论"]

# ---------------- 正则 ----------------
ID18_RE = re.compile(r"(?<![0-9A-Za-z])(\d{17}[\dXx])(?![0-9A-Za-z])")
MOBILE_RE = re.compile(r"(?<!\d)(1[3-9]\d{9})(?!\d)")
TEL_RE = re.compile(r"(?<!\d)(0\d{2,3}-?\d{7,8})(?!\d)")
DATE_RE = re.compile(r"(20\d{2})\s*[年\-./]\s*(\d{1,2})\s*[月\-./]\s*(\d{1,2})")
CASE_NO_RE = re.compile(r"第\s*[（(]?\s*(\d+)\s*[）)]?\s*号")

NOISE_RE = re.compile(
    r"(扫描全能王|3亿人都在用|scanner|www\.|https?://|\.gov\.cn|gsy\w*b|sbzx\.|ghenyang|"
    r"^\d{2}[/\-.]\d{2}[/\-.]\d{2}\s*\d{0,2}:?\d{0,2}$)",
    re.I,
)

ID_W = [7, 9, 10, 5, 8, 4, 2, 1, 6, 3, 7, 9, 10, 5, 8, 4, 2]
ID_M = "10X98765432"


# ---------------- 模型通道（可选，只用于精读手写电话） ----------------
# 本地 Vision 对印刷体几乎全对，但手写数字经常错位（11 位认成 10 位、797 认成 456）。
# 开启后把手写电话那一格的 400DPI 截图单独送给 VL 模型精读；鉴权失败自动降级，不影响主流程。
#
# 配置优先级（高 -> 低）：
#   1. 命令行  --vl-key / --vl-url / --vl-model
#   2. 环境变量 PDFX_VL_KEY / PDFX_VL_URL / PDFX_VL_MODEL
#   3. 本目录 vl.env（推荐：不会被 shell history 记下）
#   4. 项目根 .env 的 BASE_MODEL_API_KEY（兼容原有配置）
ENV_FILE = Path(os.getenv("PDFX_ENV_FILE")
                or ((APP_DIR / ".env") if FROZEN else (APP_DIR.parent.parent / ".env")))
VL_CONF = APP_DIR / "vl.env"
VL_TIMEOUT = 90
DEFAULT_VL_URL = "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
VL_PROMPT = (
    "这是一份工伤认定申请表中「联系电话」栏的截图，内容是人工手写的中国手机号。"
    "请逐位仔细辨认，输出 11 位号码。号段规则：首位是 1，第二位是 3-9。"
    "只输出号码本身，不要任何解释。"
)
VL_PROMPT_OCR = "Read all text in the image."   # qwen-vl-ocr 老版专用 OCR 模型只认这句

VL_TEMPLATE = """# 手写电话识别用的视觉模型配置（含 key，不要提交仓库）
# 填好 VL_KEY 后执行：python3 extract.py --vl-test
#
# 模型可选：qwen3.5-ocr / qwen3-vl-plus / qwen-vl-ocr / 其他 OpenAI 兼容视觉模型
VL_KEY=
VL_URL=https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions
VL_MODEL=qwen3.5-ocr
"""


def _read_env_file(name):
    """从项目根 .env 取单个变量（逐行解析，不 source，避开格式问题）。"""
    try:
        for line in ENV_FILE.read_text(encoding="utf-8", errors="ignore").splitlines():
            if line.startswith(name + "="):
                return line.split("=", 1)[1].strip()
    except OSError:
        pass
    return ""


def _read_vl_conf():
    """读本目录 vl.env（KEY=VALUE，一行一个，支持 # 注释）。"""
    conf = {}
    try:
        for line in VL_CONF.read_text(encoding="utf-8", errors="ignore").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            conf[k.strip().upper()] = v.strip()
    except OSError:
        pass
    return conf


_VL_CONF = _read_vl_conf()


def _vl_key_source(cli_key=None):
    """告知 key 到底从哪读的——配了却不生效时全靠这行排查。"""
    if cli_key:
        return "命令行 --vl-key"
    if _VL_CONF.get("VL_KEY"):
        return "vl.env"
    if _read_env_file("BASE_MODEL_API_KEY"):
        return "项目根 .env 的 BASE_MODEL_API_KEY（不是你配的 vl.env）"
    return "未配置"


VL_MODE = os.getenv("PDFX_VL", "off")          # off / on
VL_KEY = (os.getenv("PDFX_VL_KEY") or _VL_CONF.get("VL_KEY")
          or _read_env_file("BASE_MODEL_API_KEY"))
VL_URL = os.getenv("PDFX_VL_URL") or _VL_CONF.get("VL_URL") or DEFAULT_VL_URL
VL_MODEL = os.getenv("PDFX_VL_MODEL") or _VL_CONF.get("VL_MODEL") or "qwen3.5-ocr"
VL_SRC = _vl_key_source()


# ==================== 工具 ====================
def id_valid(s):
    """身份证号 GB11643 校验位验证，能直接挡掉 OCR 认错数字的情况。"""
    if not s or len(s) != 18:
        return False
    try:
        total = sum(int(s[i]) * ID_W[i] for i in range(17))
    except ValueError:
        return False
    return ID_M[total % 11] == s[17].upper()


def norm_date(y, m, d):
    try:
        return "%04d-%02d-%02d" % (int(y), int(m), int(d))
    except (TypeError, ValueError):
        return ""


def strip_label(v):
    """去掉值里残留的冒号、括号、后续标签。"""
    v = v.strip(" :：\t")
    v = re.sub(r"^[（(]\s*", "", v)
    return v.strip()


def same_row(a, b, tol=None):
    if tol is None:
        tol = max(0.010, min(a["h"], b["h"]) * 0.7)
    ay, by = a["y"] + a["h"] / 2, b["y"] + b["h"] / 2
    return abs(ay - by) <= tol


def dedupe(seq):
    seen, out = set(), []
    for s in seq:
        if s and s not in seen:
            seen.add(s)
            out.append(s)
    return out


# ==================== 渲染 + OCR ====================
def render_pages(pdf_path, out_dir, max_pages, dpi, cb=None):
    doc = fitz.open(pdf_path)
    try:
        n = min(len(doc), max_pages)
        imgs = []
        for i in range(n):
            page = doc[i]
            r = page.rect
            clip = fitz.Rect(r.x0, r.y0 + r.height * CROP_TOP, r.x1, r.y0 + r.height * CROP_BOTTOM)
            pix = page.get_pixmap(clip=clip, dpi=dpi, colorspace=fitz.csGRAY)
            p = out_dir / ("p%03d.png" % (i + 1))
            pix.save(str(p))
            imgs.append(p)
            if cb:
                cb(i + 1, n)
        return imgs, len(doc)
    finally:
        doc.close()


def parse_ocr_output(text):
    """解析 vision_ocr 输出: ===== FILE p001.png / x \t y \t w \t h \t text"""
    pages, cur = {}, None
    for line in text.splitlines():
        if line.startswith("===== FILE "):
            m = re.search(r"p(\d+)\.png", line)
            cur = int(m.group(1)) if m else 0
            pages.setdefault(cur, [])
            continue
        if cur is None or not line.strip():
            continue
        parts = line.split("\t", 4)
        if len(parts) < 5:
            continue
        try:
            x, y, w, h = (float(p.replace(",", ".")) for p in parts[:4])
        except ValueError:
            continue
        t = parts[4].strip()
        if not t or NOISE_RE.search(t):
            continue
        pages[cur].append({"x": x, "y": y, "w": w, "h": h, "text": t, "page": cur})
    return pages


def resolve_engine():
    """auto 时按平台选：macOS 用 Vision，其余用 RapidOCR。结果缓存，子进程各自再算一次。"""
    global OCR_ENGINE
    if not OCR_ENGINE:
        if OCR_MODE in ("vision", "rapid"):
            OCR_ENGINE = OCR_MODE
        else:
            OCR_ENGINE = "vision" if IS_MAC else "rapid"
    return OCR_ENGINE


def engine_label():
    return "Apple Vision（macOS 原生）" if resolve_engine() == "vision" else "RapidOCR（onnx CPU）"


def _ocr_vision(imgs):
    env = dict(os.environ)
    env["OCR_BBOX"] = "1"
    cmd = [str(OCR_BIN)] + [str(p) for p in imgs]
    r = subprocess.run(cmd, capture_output=True, text=True, env=env, timeout=OCR_TIMEOUT)
    if r.returncode != 0:
        raise RuntimeError("OCR 进程失败 rc=%s stderr=%s" % (r.returncode, r.stderr[:500]))
    return r.stdout


_RAPID = None


def _rapid_engine():
    """RapidOCR 实例常驻复用。每个 worker 进程各持一份模型（约 200MB），-w 8 要留 1.5G 内存。

    默认 intra_op=-1 会让每个进程开满 CPU 核数的推理线程，多进程并发时互相踩踏；
    固定小线程又拖慢单份延迟。这里按并发数分摊：每进程线程 ≈ 逻辑核数/并发数，
    总线程数不超核数（可用 PDFX_OCR_THREADS 强制覆盖）。
    """
    global _RAPID
    if _RAPID is None:
        from rapidocr_onnxruntime import RapidOCR
        try:
            threads = int(os.getenv("PDFX_OCR_THREADS", "0"))
        except ValueError:
            threads = 0
        if threads <= 0:
            threads = max(1, (os.cpu_count() or 4) // max(1, OCR_WORKERS))
        _RAPID = RapidOCR(
            intra_op_num_threads=threads,
            det_intra_op_num_threads=threads, cls_intra_op_num_threads=threads,
            rec_intra_op_num_threads=threads)
    return _RAPID


def _img_wh(path):
    # 必须取像素尺寸：fitz.open(png).rect 会按 PNG 的 DPI 元数据折算成点（200DPI 时缩小 2.78 倍），
    # 而 RapidOCR 返回的是像素坐标，两者相除会让归一化坐标整体膨胀，裁图时飞出页面
    pm = fitz.Pixmap(str(path))
    return max(pm.width, 1), max(pm.height, 1)


def _rapid_lines(res):
    """兼容 rapidocr 1.3（[[box, text, score], ...]）与 1.4（带 boxes/txts 属性的对象）。"""
    if res is None:
        return []
    boxes = getattr(res, "boxes", None)
    txts = getattr(res, "txts", None)
    if boxes is not None and txts is not None:
        return [(b, t) for b, t in zip(boxes, txts) if t]
    return [(it[0], it[1]) for it in res if len(it) >= 2 and it[1]]


def _ocr_rapid(imgs, cb=None):
    """产出与 Vision 同构的文本：===== FILE <path> 然后 x\ty\tw\th\ttext（0-1 归一化）。"""
    eng = _rapid_engine()
    lines = []
    for i, p in enumerate(imgs):
        w, h = _img_wh(p)
        res, _elapse = eng(str(p))
        lines.append("===== FILE %s" % p)
        for box, text in _rapid_lines(res):
            text = (text or "").replace("\t", " ").replace("\n", " ").strip()
            if not text:
                continue
            xs = [pt[0] for pt in box]
            ys = [pt[1] for pt in box]
            x0, y0 = min(xs), min(ys)
            lines.append("%.4f\t%.4f\t%.4f\t%.4f\t%s" % (
                x0 / w, y0 / h, (max(xs) - x0) / w, (max(ys) - y0) / h, text))
        if cb:
            cb(i + 1, len(imgs))
    return "\n".join(lines)


def run_ocr(imgs, cb=None):
    if not imgs:
        return ""
    if resolve_engine() == "vision":
        out = _ocr_vision(imgs)
        if cb:
            cb(len(imgs), len(imgs))   # Vision 单次子进程跑全部页，只能报完成
        return out
    return _ocr_rapid(imgs, cb)


def run_pool(files, max_pages, dpi, shot_dir, workers, debug=False, progress=None, detail=None):
    """并发处理多份 PDF，返回 rows。

    progress(done, total, row)：每完成一份回调。
    detail(name, stage, d, t)：页级细粒度进展（render/ocr/parse），经跨进程队列转发。
    """
    global OCR_WORKERS
    workers = max(1, min(workers, len(files)))   # 进程数不超文件数，避免线程分摊过细
    OCR_WORKERS = workers
    os.environ["PDFX_OCR_WORKERS"] = str(workers)   # spawn 子进程重新 import 时读到

    # 普通 mp.Queue 不能经 ProcessPoolExecutor 的参数 pickle 传递（只能进程继承），
    # 用 Manager 代理队列；事件量小（每份约十条），代理开销可忽略
    mgr = multiprocessing.Manager() if detail else None
    pq = mgr.Queue() if detail else None
    stop = threading.Event()

    def _drain():
        while not stop.is_set():
            try:
                name, stage, d, t = pq.get(timeout=0.2)
            except queue.Empty:
                continue
            except Exception:
                break
            try:
                detail(name, stage, d, t)
            except Exception:
                pass

    th = None
    if detail:
        th = threading.Thread(target=_drain, daemon=True)
        th.start()
    rows = []
    try:
        with ProcessPoolExecutor(max_workers=workers) as ex:
            futs = {ex.submit(process_one, f, max_pages, dpi, shot_dir, debug, pq): f for f in files}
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
                    progress(done, len(files), row)
    finally:
        if th:
            stop.set()
            th.join(timeout=1)
        if mgr:
            mgr.shutdown()
    return rows


# ==================== 字段抽取 ====================
def find_labelled(pages, labels, prefer_pages=None):
    """
    按标签取值，返回 (value, evidence)。
    兼容两种 OCR 布局：
      1) "联系电话18202798843" 单块
      2) "联系电话" 与 "18202798843" 分属同一行的两个单元格
    """
    labels = [l if isinstance(l, (list, tuple)) else (l,) for l in labels]
    order = list(pages.keys())
    if prefer_pages:
        order = [p for p in order if p in prefer_pages] + [p for p in order if p not in prefer_pages]

    for pno in order:
        obs = pages[pno]
        for group in labels:
            for lab in obs:
                if not any(g in lab["text"] for g in group):
                    continue
                tail = lab["text"]
                for g in group:
                    tail = tail.replace(g, "|", 1)
                cand = strip_label(tail.split("|")[-1]) if "|" in tail else ""
                if cand and re.search(r"[\u4e00-\u9fa5\d]", cand):
                    return cand, "[p%d] %s" % (pno, lab["text"])
                # 同一行右侧单元格
                right = [o for o in obs
                         if o is not lab and same_row(lab, o) and o["x"] >= lab["x"] + lab["w"] * 0.5]
                right.sort(key=lambda o: o["x"])
                for o in right:
                    if re.search(r"[\u4e00-\u9fa5\d]", o["text"]):
                        return strip_label(o["text"]), "[p%d] %s | %s" % (pno, lab["text"], o["text"])
    return "", ""


def all_text(pages, prefer_pages=None):
    order = list(pages.keys())
    if prefer_pages:
        order = [p for p in order if p in prefer_pages] + [p for p in order if p not in prefer_pages]
    return "\n".join(o["text"] for p in order for o in pages[p])


def pick_id(pages, prefer_pages):
    cands = []
    for pno in pages:
        for o in pages[pno]:
            for m in ID18_RE.finditer(o["text"]):
                cands.append((o.get("page", 0) in (prefer_pages or set()), id_valid(m.group(1)), m.group(1),
                              "[p%d] %s" % (o.get("page", 0), o["text"])))
    if not cands:
        return "", ""
    cands.sort(key=lambda c: (c[0], c[1]), reverse=True)
    return cands[0][2].upper(), cands[0][3]


TEL_LABEL = re.compile(r"电话|手机|联系方式")


def pick_phone(pages, prefer_pages):
    """
    取职工本人联系电话。
    职工电话在《工伤认定申请表》表格里，与“身份证号码”同行（y 最小）。
    同页还有“工作单位”行的联系电话，以及申请人页的联系电话，都不能取错。
    返回 (value, evidence, box, page)。
     """
    order = sorted(pages.keys())
    # 第一轮：表格页（同时含身份证号码与联系电话）里的职工行
    for pno in order:
        obs = pages[pno]
        txt = "".join(o["text"] for o in obs)
        if "身份证号码" not in txt or "电话" not in txt:
            continue
        labs = [o for o in obs if TEL_LABEL.search(o["text"])]
        labs.sort(key=lambda o: o["y"])
        for lab in labs:
            hit = _phone_near(lab, obs)
            if hit:
                return hit[0], "[p%d] %s | %s" % (pno, lab["text"], hit[1]), hit[2], pno
    # 第二轮：任意页的“联系电话”
    for pno in order:
        for lab in pages[pno]:
            if not TEL_LABEL.search(lab["text"]):
                continue
            hit = _phone_near(lab, pages[pno])
            if hit:
                return hit[0], "[p%d] %s | %s" % (pno, lab["text"], hit[1]), hit[2], pno
    # 兜底：全文第一个手机号
    for pno in order:
        for o in pages[pno]:
            m = MOBILE_RE.search(o["text"].replace(" ", ""))
            if m:
                return m.group(1), "[p%d] %s" % (pno, o["text"]), None, pno
    return "", "", None, None


def fix_phone(d):
    """
    修正常见的 OCR 数字余/缺：
      12 位且去掉首/尾一位后合法 -> 取合法的那一段（多认了一个字符）
    返回 (修正后, 原始串备注)。
    """
    if MOBILE_RE.fullmatch(d):
        return d, ""
    if len(d) in (12, 13):
        for c in (d[1:], d[:-1]):
            if MOBILE_RE.fullmatch(c):
                return c, "原串%s" % d
    return d, ""


def _phone_near(lab, obs):
    """返回 (号码, 原始文本, bbox)；拿不到合法号时回退为数字候选，交由上层标待核。"""
    box = (lab["x"], lab["y"], lab["x"] + lab["w"], lab["y"] + lab["h"])
    # 1) 标签与号码在同一个块里
    flat = lab["text"].replace(" ", "")
    for m in MOBILE_RE.finditer(flat):
        return m.group(1), lab["text"], box
    # 2) 同一行右侧单元格
    right = [o for o in obs
             if o is not lab and same_row(lab, o) and o["x"] >= lab["x"] + lab["w"] * 0.5]
    right.sort(key=lambda o: o["x"])
    pools = [(o["text"], (o["x"], o["y"], o["x"] + o["w"], o["y"] + o["h"])) for o in right]
    # 1) 先要严格 11 位合法手机号，避免抓同行的卷宗号/身份证等长数字串
    for text, bx in pools:
        m = MOBILE_RE.search(text.replace(" ", ""))
        if m:
            return m.group(1), text, bx
    # 2) 手写常认不全，退而取数字候选（交上层标待核）
    if not pools:  # 标签与号码被识别成同一块时，才用标签块自身
        pools = [(lab["text"], box)]
    for text, bx in pools:
        digits = re.sub(r"\D", "", text)
        if len(digits) >= 7:
            return digits, text, bx
    return None


def pick_dates(pages, prefer_pages):
    """返回所有 (归一化日期, y, page, 原文)，用于区分受理/认定时间。"""
    out = []
    for pno in pages:
        for o in pages[pno]:
            for m in DATE_RE.finditer(o["text"]):
                d = norm_date(*m.groups())
                if d:
                    out.append({"date": d, "y": o["y"], "page": pno, "raw": o["text"],
                                "pref": pno in (prefer_pages or set())})
    return out


def pick_conclusion(text):
    t = text.replace(" ", "")
    if re.search(r"不予认定(为)?工伤|不认定(为)?工伤", t):
        return "不予认定工伤"
    if "视同工伤" in t:
        return "视同工伤"
    if re.search(r"(予以)?认定(为)?工伤|属于工伤认定范围", t):
        return "认定工伤"
    return ""


def parse(pages, debug=False):
    res = {k: "" for k in FIELDS}
    ev = {k: "" for k in FIELDS}
    extra = {"tel_box": None, "tel_page": None}

    # 决定书页：含"认定工伤决定书"标题，或同时出现"受伤害职工"+"身份证号码"
    dec_pages = set()
    for pno, obs in pages.items():
        txt = "".join(o["text"] for o in obs)
        if "认定工伤决定" in txt or ("受伤害职工" in txt and "身份证号码" in txt):
            dec_pages.add(pno)
    prefer = dec_pages or set(pages.keys())

    # 姓名：受伤害职工 / 职工姓名
    v, e = find_labelled(pages, [("受伤害职工",), ("职工姓名",), ("姓名",)], prefer)
    if v:
        m = re.match(r"([\u4e00-\u9fa5]{2,4})", v.replace(" ", ""))
        res["姓名"] = m.group(1) if m else v
        ev["姓名"] = e

    res["身份证号"], ev["身份证号"] = pick_id(pages, prefer)
    tel, tev, tbox, tpage = pick_phone(pages, prefer)
    if tel:
        fixed, note = fix_phone(tel)
        if note:
            tev = (tev + " " + note).strip()
        tel = fixed
    res["联系电话"] = tel
    ev["联系电话"] = tev
    extra["tel_box"], extra["tel_page"] = tbox, tpage

    v, e = find_labelled(pages, [("用人单位",), ("工作单位",), ("用工单位",)], prefer)
    if v:
        res["单位"] = re.split(r"[；;]", v)[0].strip()
        ev["单位"] = e

    v, e = find_labelled(pages, [("申请人",), ("申请单位",)], prefer)
    if v:
        res["申请人"] = re.split(r"[，,；;]", v)[0].strip()
        ev["申请人"] = e

    # 日期
    dates = pick_dates(pages, prefer)
    v, e = find_labelled(pages, [("受理时间",), ("受理日期",)], prefer)
    m = DATE_RE.search(v) if v else None
    if m:
        res["受理时间"] = norm_date(*m.groups())
    else:
        # 兜底：正文里"受理"附近最近日期
        for pno in sorted(prefer):
            for o in pages[pno]:
                if "受理" in o["text"]:
                    dm = DATE_RE.search(o["text"])
                    if dm:
                        res["受理时间"] = norm_date(*dm.groups())
                        e = "[p%d] %s" % (pno, o["text"])
                        break
    ev["受理时间"] = e

    # 认定时间：决定书落款日期 —— 优先"只有日期"的独立行且 y 最大
    standalone = [d for d in dates if re.fullmatch(r"\s*20\d{2}\s*[年\-./]\s*\d{1,2}\s*[月\-./]\s*\d{1,2}\s*日?\s*", d["raw"])]
    pool = standalone or dates
    if pool:
        best = max(pool, key=lambda d: (d["pref"], d["y"]))
        res["认定时间"] = best["date"]
        ev["认定时间"] = "[p%d] %s" % (best["page"], best["raw"])

    text = all_text(pages, prefer)
    res["认定结论"] = pick_conclusion(text)
    if res["认定结论"]:
        ev["认定结论"] = "正文关键词命中"

    if debug:
        print("\n--- OCR 原始文本（按页）---")
        for pno in sorted(pages):
            print("==== page %d ====" % pno)
            for o in sorted(pages[pno], key=lambda k: (k["y"], k["x"])):
                print("  [%.3f,%.3f] %s" % (o["y"], o["x"], o["text"]))
        print("\n--- 字段结果 ---")
        for k in FIELDS:
            print("  %-6s = %-32s <- %s" % (k, res[k] or "(空)", ev[k]))

    return res, ev, extra


def export_cell(pdf_path, pno, box, out_path, dpi=400):
    """裁出单元格高清图，供人工核对（手写数字靠不住）。"""
    doc = fitz.open(pdf_path)
    try:
        page = doc[pno - 1]
        R = page.rect
        x0, y0, x1, y1 = box
        # 坐标兜底：OCR 偶尔给出越界 bbox，不夹取会裁出空图（0 字节 PNG）
        x0, x1 = min(max(x0, 0.0), 1.0), min(max(x1, 0.0), 1.0)
        y0, y1 = min(max(y0, 0.0), 1.0), min(max(y1, 0.0), 1.0)
        h = CROP_BOTTOM - CROP_TOP
        y0p, y1p = CROP_TOP + y0 * h, CROP_TOP + y1 * h
        pad = 0.010
        clip = fitz.Rect(R.x0 + max(x0 - pad, 0) * R.width, R.y0 + max(y0p - pad, 0) * R.height,
                         R.x0 + min(x1 + pad, 1) * R.width, R.y0 + min(y1p + pad, 1) * R.height)
        if clip.width < 2 or clip.height < 2:
            raise ValueError("电话单元格 bbox 无效: %s" % (box,))
        pix = page.get_pixmap(clip=clip, dpi=dpi, colorspace=fitz.csGRAY)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        pix.save(str(out_path))
    finally:
        doc.close()


def _vl_prompt():
    """qwen-vl-ocr 老版专用 OCR 模型只认固定指令，其余模型用业务化 prompt。"""
    return VL_PROMPT_OCR if VL_MODEL.startswith("qwen-vl-ocr") else VL_PROMPT


def vl_read_phone(img_path):
    """把电话单元格截图交给 VL 模型精读。返回 (号码, 说明)。

    鉴权失败/模型不存在时整体降级（置 VL_MODE=off），避免 1000 份文件反复发无效请求。
    """
    global VL_MODE
    if VL_MODE != "on":
        return "", ""
    if not VL_KEY:
        VL_MODE = "off"
        return "", "无key"
    try:
        import base64
        import json as _json
        import ssl
        import urllib.error
        import urllib.request

        import certifi
    except ImportError as exc:
        VL_MODE = "off"
        return "", "缺依赖:%s" % exc

    payload = {
        "model": VL_MODEL,
        "messages": [{"role": "user", "content": [
            {"type": "image_url",
             "image_url": {"url": "data:image/png;base64," + base64.b64encode(Path(img_path).read_bytes()).decode()}},
            {"type": "text", "text": _vl_prompt()},
        ]}],
    }
    req = urllib.request.Request(
        VL_URL,
        data=_json.dumps(payload).encode(),
        headers={"Authorization": "Bearer " + VL_KEY, "Content-Type": "application/json"},
    )
    try:
        ctx = ssl.create_default_context(cafile=certifi.where())
        with urllib.request.urlopen(req, timeout=VL_TIMEOUT, context=ctx) as resp:
            txt = _json.loads(resp.read().decode())["choices"][0]["message"]["content"]
    except urllib.error.HTTPError as exc:
        if exc.code in (401, 403, 404):
            VL_MODE = "off"
            print("[!] 模型不可用(%s %s)，本轮降级为本地 OCR" % (exc.code, VL_MODEL),
                  file=sys.stderr, flush=True)
        try:
            detail = exc.read().decode(errors="replace")[:120]
        except Exception:
            detail = ""
        return "", "HTTP%s %s" % (exc.code, detail)
    except Exception as exc:
        return "", type(exc).__name__

    flat = (txt or "").replace(" ", "")
    m = MOBILE_RE.search(flat)
    if m:
        return m.group(1), "模型"
    digits = re.sub(r"\D", "", flat)
    return (digits, "模型(非11位)") if digits else ("", "模型无输出")


# ==================== 单个文件处理 ====================
def process_one(path, max_pages, dpi, shot_dir=None, debug=False, progress_q=None):
    t0 = time.time()
    name = Path(path).name

    def _p(stage, d, t):
        if progress_q is not None:
            try:
                progress_q.put((name, stage, d, t))
            except Exception:
                pass

    row = {k: "" for k in FIELDS}
    row["文件名"] = name
    tmpdir = Path(tempfile.mkdtemp(prefix="pdfx_"))
    try:
        imgs, total_pages = render_pages(path, tmpdir, max_pages, dpi,
                                         cb=lambda d, t: _p("render", d, t))
        raw = run_ocr(imgs, cb=lambda d, t: _p("ocr", d, t))
        _p("parse", 1, 1)
        pages = parse_ocr_output(raw)
        res, ev, extra = parse(pages, debug=debug)
        row.update(res)
        # 手写电话：先裁图（无论对错都留证据），本地识别不合法时再用模型精读这一格
        shot = None
        if shot_dir and extra.get("tel_page") and extra.get("tel_box"):
            shot = Path(shot_dir) / (Path(path).stem[:40] + "_电话.png")
            try:
                export_cell(path, extra["tel_page"], extra["tel_box"], shot)
                row["电话截图"] = str(Path(shot).name)
            except Exception:
                # 失败时清掉可能残留的 0 字节文件，避免下游拿空图去请求模型
                if shot.exists():
                    shot.unlink(missing_ok=True)
                shot = None
        if shot and not MOBILE_RE.fullmatch(row["联系电话"] or ""):
            num, src = vl_read_phone(str(shot))
            if num:
                fixed, _note = fix_phone(num)
                if MOBILE_RE.fullmatch(fixed):
                    row["联系电话"] = fixed
                    row["电话来源"] = src
                    ev["联系电话"] = (ev.get("联系电话") or "") + " | %s:%s" % (src, num)
        row["页数"] = total_pages
        row["OCR页数"] = len(imgs)
        row["耗时s"] = round(time.time() - t0, 1)
        row["备注"] = " ; ".join("%s:%s" % (k, v) for k, v in ev.items() if v)[:400]
        m = CASE_NO_RE.search(row["文件名"])
        row["卷宗号"] = m.group(1) if m else ""
        # 质量标记
        flags = []
        if not row["姓名"]:
            flags.append("缺姓名")
        if not row["身份证号"]:
            flags.append("缺身份证")
        elif not id_valid(row["身份证号"]):
            flags.append("身份证校验失败")
        if not row["联系电话"]:
            flags.append("缺电话")
        elif not MOBILE_RE.fullmatch(row["联系电话"]):
            flags.append("电话格式异常")
        if not row["认定时间"]:
            flags.append("缺认定时间")
        if not row["认定结论"]:
            flags.append("缺结论")
        row["质量"] = "OK" if not flags else "/".join(flags)
        return row
    except Exception as exc:
        row["页数"] = row.get("页数", "")
        row["耗时s"] = round(time.time() - t0, 1)
        row["质量"] = "处理失败"
        row["备注"] = "%s: %s" % (type(exc).__name__, str(exc)[:300])
        if debug:
            traceback.print_exc()
        return row
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


# ==================== Excel ====================
def write_excel(rows, out_path):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    # 主表只要这 8 个字段；序号/文件名是定位用（没文件名无法对应回哪份 PDF）
    cols = ["序号", "文件名"] + FIELDS
    wb = Workbook()
    ws = wb.active
    ws.title = "工伤认定汇总"

    head_fill = PatternFill("solid", fgColor="1F4E79")
    head_font = Font(color="FFFFFF", bold=True, size=11)
    thin = Side(style="thin", color="BFBFBF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    warn_fill = PatternFill("solid", fgColor="FFF2CC")
    bad_fill = PatternFill("solid", fgColor="FCE4E4")

    ws.append(cols)
    for c in ws[1]:
        c.fill, c.font = head_fill, head_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border

    for i, r in enumerate(rows, 1):
        r = dict(r)
        r["序号"] = i
        ws.append([r.get(c, "") for c in cols])
        line = ws.max_row
        for c in ws[line]:
            c.border = border
            c.alignment = Alignment(vertical="center")
        # 哪个格子有问题就把哪个标黄，不再单独占一列
        for name in FIELDS:
            v = r.get(name, "")
            bad = (not v
                   or (name == "身份证号" and not id_valid(v))
                   or (name == "联系电话" and not MOBILE_RE.fullmatch(v)))
            if bad:
                ws.cell(line, cols.index(name) + 1).fill = (
                    bad_fill if "处理失败" in (r.get("质量") or "") else warn_fill)

    widths = {"序号": 6, "文件名": 34, "姓名": 10, "身份证号": 20, "联系电话": 14, "单位": 40,
              "申请人": 30, "受理时间": 13, "认定时间": 13, "认定结论": 12}
    for c in cols:
        ws.column_dimensions[get_column_letter(cols.index(c) + 1)].width = widths.get(c, 14)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    ws.row_dimensions[1].height = 22

    # 第二页：只列有问题的，方便逐条核对（正常行不占版面）
    bad_rows = [r for r in rows if r.get("质量") and r["质量"] != "OK"]
    s = wb.create_sheet("待核对")
    s.append(["共 %d 份：%d 份正常，%d 份需人工看一眼"
              % (len(rows), len(rows) - len(bad_rows), len(bad_rows))])
    s.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
    s["A1"].font = Font(bold=True, size=12, color="C00000")
    s.append(["文件名", "问题", "联系电话", "电话来源", "看图核对", "备注（OCR 证据）"])
    for c in s[2]:
        c.fill, c.font = head_fill, head_font
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = border
    for r in bad_rows:
        s.append([r.get("文件名", ""), r.get("质量", ""), r.get("联系电话", ""),
                  r.get("电话来源", "") or "本地OCR", "", r.get("备注", "")])
        line = s.max_row
        shot = r.get("电话截图")
        if shot:
            cell = s.cell(line, 5)
            cell.value = "看图核对"
            cell.hyperlink = "电话截图/" + shot
            cell.font = Font(color="0563C1", underline="single")
        for c in s[line]:
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=(c.column == 6))
    for col, w in zip("ABCDEF", (34, 22, 14, 12, 11, 70)):
        s.column_dimensions[col].width = w
    s.freeze_panes = "A3"

    wb.save(out_path)


# ==================== 自测 ====================
MOCK = {
    3: [
        {"x": .17, "y": .16, "w": .12, "h": .02, "text": "申请人：沈阳名仕人力资源管理有限公司"},
        {"x": .17, "y": .20, "w": .13, "h": .02, "text": "申请时间：2020年07月30日"},
        {"x": .17, "y": .24, "w": .13, "h": .02, "text": "受理时间：2020年10月22日"},
        {"x": .17, "y": .28, "w": .09, "h": .02, "text": "受伤害职工：于静峰，性别：女，年龄：44岁"},
        {"x": .17, "y": .32, "w": .10, "h": .02, "text": "身份证号码：220722197607240043，职业/工种/工作岗位：理货员"},
        {"x": .17, "y": .37, "w": .08, "h": .02, "text": "用人单位：沈阳名仕人力资源管理有限公司"},
        {"x": .17, "y": .41, "w": .14, "h": .02, "text": "用工单位及所在地：浙江心怡科技供应链管理有限公司沈阳仓储分公司；辽宁省沈阳市"},
        {"x": .17, "y": .52, "w": .30, "h": .02, "text": "于静峰同志受到的事故伤害（或患职业病），符合《工伤保险条例》"},
        {"x": .17, "y": .55, "w": .30, "h": .02, "text": "规定，属于工伤认定范围，现予以认定为工伤。"},
        {"x": .42, "y": .78, "w": .18, "h": .02, "text": "2020年12月14日"},
        {"x": .01, "y": .01, "w": .40, "h": .01, "text": "gsylwb.sbzx.shenyang.gov.cn/aysb/Gardsp"},
        {"x": .80, "y": .96, "w": .15, "h": .02, "text": "扫描全能王"},
    ],
    9: [
        {"x": .12, "y": .13, "w": .09, "h": .02, "text": "职工姓名"},
        {"x": .21, "y": .13, "w": .06, "h": .02, "text": "于静峰"},
        {"x": .27, "y": .13, "w": .04, "h": .02, "text": "性别"},
        {"x": .31, "y": .13, "w": .02, "h": .02, "text": "女"},
        {"x": .12, "y": .19, "w": .09, "h": .02, "text": "身份证号码"},
        {"x": .21, "y": .19, "w": .14, "h": .02, "text": "220722196672419043"},
        {"x": .35, "y": .19, "w": .06, "h": .02, "text": "联系电话"},
        {"x": .41, "y": .19, "w": .10, "h": .02, "text": "18202798843"},
        {"x": .12, "y": .28, "w": .09, "h": .02, "text": "工作单位"},
        {"x": .21, "y": .28, "w": .20, "h": .02, "text": "沈阳名仕人力资源管理有限公司"},
        {"x": .41, "y": .28, "w": .06, "h": .02, "text": "联系电话"},
        {"x": .47, "y": .28, "w": .10, "h": .02, "text": "15940008593"},
    ],
}


def selftest():
    print("=== selftest: 印刷体决定书 + 手写申请表 混合 ===")
    res, ev, extra = parse(MOCK)
    exp = {"姓名": "于静峰", "身份证号": "220722197607240043", "联系电话": "18202798843",
           "单位": "沈阳名仕人力资源管理有限公司", "申请人": "沈阳名仕人力资源管理有限公司",
           "受理时间": "2020-10-22", "认定时间": "2020-12-14", "认定结论": "认定工伤"}
    bad = 0
    for k in FIELDS:
        ok = res[k] == exp[k]
        bad += 0 if ok else 1
        print("  %-6s %-24s %s" % (k, res[k] or "(空)", "OK" if ok else "FAIL 期望 " + exp[k]))
    print("身份证校验:", id_valid("220722197607240043"), "| 手写错号校验:", id_valid("220722196672419043"))
    print("自测结果:", "全部通过" if bad == 0 else "%d 项不符" % bad)
    return bad


# ==================== 入口 ====================
def collect(input_path, limit=None):
    p = Path(input_path).expanduser()
    if p.is_file():
        return [p]
    files = sorted([f for f in p.rglob("*") if f.suffix.lower() == ".pdf" and not f.name.startswith(".")])
    return files[:limit] if limit else files


def ensure_ocr():
    """准备 OCR 能力：Vision 要二进制（缺了就编译），RapidOCR 要能 import 到包。"""
    if resolve_engine() == "rapid":
        try:
            import rapidocr_onnxruntime  # noqa: F401
            return True
        except ImportError:
            print("[!] 缺少 rapidocr-onnxruntime，执行下面这条装上：", file=sys.stderr)
            print('    "%s" -m pip install rapidocr-onnxruntime' % sys.executable, file=sys.stderr)
            return False
    if OCR_BIN.exists():
        try:
            os.chmod(OCR_BIN, 0o755)   # onefile 解压出来可能丢执行位
        except OSError:
            pass
        return True
    if FROZEN or not IS_MAC:
        print("[!] 当前引擎是 Vision 但找不到 vision_ocr2，请重新打包", file=sys.stderr)
        return False
    if not OCR_SWIFT.exists():
        print("[!] 缺少 vision_ocr2 与 vision_ocr2.swift，请用原生重编译", file=sys.stderr)
        return False
    print("[*] 首次运行，编译 Vision OCR ...", flush=True)
    r = subprocess.run(["swiftc", "-O", str(OCR_SWIFT), "-o", str(OCR_BIN)], capture_output=True, text=True)
    if r.returncode != 0:
        print("[!] 编译失败:", r.stderr[:800], file=sys.stderr)
        return False
    os.chmod(OCR_BIN, 0o755)
    print("[*] 编译完成:", OCR_BIN, flush=True)
    return True


def set_ocr(mode):
    """把引擎选择写进环境变量，spawn 出的子进程重新 import 时才能读到同一个选择。"""
    global OCR_MODE, OCR_ENGINE
    OCR_MODE = mode
    OCR_ENGINE = ""
    if mode and mode != "auto":
        os.environ["PDFX_OCR"] = mode
    else:
        os.environ.pop("PDFX_OCR", None)


def set_vl(mode, model=None, key=None, url=None, warn=True):
    """把 VL 配置写进环境变量，spawn 出的子进程会重新 import 本模块并读到它。"""
    global VL_MODE, VL_MODEL, VL_KEY, VL_URL, VL_SRC
    if key:
        VL_KEY = key
        VL_SRC = "命令行 --vl-key"
    if url:
        VL_URL = url
    if model:
        VL_MODEL = model
    if mode == "off":
        VL_MODE = "off"
    else:
        VL_MODE = "on" if VL_KEY else "off"
    os.environ["PDFX_VL"] = VL_MODE
    os.environ["PDFX_VL_MODEL"] = VL_MODEL
    os.environ["PDFX_VL_URL"] = VL_URL
    if VL_KEY:
        os.environ["PDFX_VL_KEY"] = VL_KEY
    if warn and mode != "off" and not VL_KEY:
        print("[!] 没读到 VL_KEY（%s），模型通道关闭" % VL_CONF,
              file=sys.stderr, flush=True)


def _write_vl_template():
    if VL_CONF.exists():
        print("    已有配置文件：%s" % VL_CONF, file=sys.stderr)
        return
    try:
        VL_CONF.write_text(VL_TEMPLATE, encoding="utf-8")
        print("    已生成配置模板：%s" % VL_CONF, file=sys.stderr)
        print("    在 VL_KEY= 后面填上你的 key，再执行：python3 extract.py --vl-test",
              file=sys.stderr)
    except OSError as exc:
        print("    写模板失败：%s" % exc, file=sys.stderr)


def _probe_png(path):
    """用 fitz 画一张写着手机号的图：既验连通性，也验这个模型到底识不认得准。"""
    doc = fitz.open()
    try:
        page = doc.new_page(width=320, height=90)
        page.insert_text((18, 58), "18202798843", fontsize=34, fontname="helv")
        page.get_pixmap(dpi=200).save(str(path))
    finally:
        doc.close()


def vl_selftest():
    """连通性自检：不跑 PDF，直接打一次模型请求，把 key/网络/权限问题暴露出来。"""
    global VL_MODE
    print("[*] 配置文件: %s%s" % (VL_CONF, "" if VL_CONF.exists() else "  (尚未创建)"))
    print("[*] key 来源: %s" % VL_SRC)
    print("[*] VL_URL  : %s" % VL_URL)
    print("[*] VL_MODEL: %s" % VL_MODEL)
    if not VL_KEY:
        print("[!] 没读到 VL_KEY", file=sys.stderr)
        _write_vl_template()
        return 2
    print("[*] VL_KEY  : %s...%s  (len=%d)" % (VL_KEY[:6], VL_KEY[-4:], len(VL_KEY)))

    tmp = Path(tempfile.mkdtemp(prefix="vltest_"))
    try:
        img = tmp / "probe.png"
        _probe_png(img)
        print("[*] 请求中（图中号码应为 18202798843）...", flush=True)
        VL_MODE = "on"
        num, msg = vl_read_phone(str(img))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    if msg.startswith("HTTP"):
        print("[!] 调用失败: %s" % msg, file=sys.stderr)
        if "403" in msg or "401" in msg:
            print("    403/401 是鉴权或模型未开通，跟代码无关：", file=sys.stderr)
            print("    - key 不属于当前 VL_URL 那家账号", file=sys.stderr)
            print("    - 该账号未开通这个视觉模型（百炼控制台 -> 模型广场）", file=sys.stderr)
        return 3
    if msg.startswith("缺依赖"):
        print("[!] %s（执行：python3 -m pip install certifi）" % msg, file=sys.stderr)
        return 3
    if num == "18202798843":
        print("[+] 完全可用，读出的号码与预期一致")
        return 0
    print("[+] 鉴权已通过，但读数有偏差：返回 %r (%s)" % (num, msg))
    print("    如果这张干净印刷体都读错，改用 --vl-model qwen3-vl-plus 再测")
    return 0


def ocr_selftest():
    print("[*] 平台: %s" % sys.platform)
    print("[*] 引擎: %s%s" % (engine_label(), "" if OCR_MODE == "auto" else "（--ocr %s 强制）" % OCR_MODE))
    if not ensure_ocr():
        return 3
    tmp = Path(tempfile.mkdtemp(prefix="ocrtest_"))
    try:
        img = tmp / "probe.png"
        _probe_png(img)
        print("[*] 识别中（图中号码应为 18202798843）...", flush=True)
        txt = run_ocr([img])
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    texts = [l.split("\t", 4)[-1] for l in txt.splitlines()
             if l.strip() and not l.startswith("===== FILE")]
    flat = "".join(texts).replace(" ", "")
    if "18202798843" in flat:
        print("[+] OCR 可用，读出的号码与预期一致")
        return 0
    print("[+] OCR 已跑通，但读数有偏差：%r" % flat[:40])
    print("    引擎之间对数字的识别本来就有差异，这不代表不能用；")
    print("    拿真实 PDF 跑 --limit 1 --debug，看 8 个字段的实际效果。")
    return 0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-i", "--input", help="PDF 文件或目录")
    ap.add_argument("-o", "--output", default="工伤认定汇总.xlsx")
    ap.add_argument("-w", "--workers", type=int, default=min(8, os.cpu_count() or 4))
    ap.add_argument("--pages", type=int, default=10, help="每个 PDF 最多 OCR 页数")
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--limit", type=int, default=0, help="只处理前 N 个文件")
    ap.add_argument("--debug", action="store_true", help="打印 OCR 原文与字段证据")
    ap.add_argument("--vl", choices=["auto", "on", "off"], default="auto",
                    help="手写电话用 VL 模型精读：auto=有 key 就用，on=强制，off=关闭")
    ap.add_argument("--vl-model", default=VL_MODEL, help="默认 qwen3.5-ocr")
    ap.add_argument("--vl-key", help="模型 key（建议写进 vl.env，避免进 shell 历史）")
    ap.add_argument("--vl-url", help="OpenAI 兼容端点，默认 dashscope")
    ap.add_argument("--ocr", choices=["auto", "vision", "rapid"], default=OCR_MODE,
                    help="OCR 引擎：auto=macOS 用 Vision、其余平台用 RapidOCR")
    ap.add_argument("--ocr-test", action="store_true", help="只测 OCR 引擎能否出字，不跑 PDF")
    ap.add_argument("--vl-test", action="store_true", help="只测模型连通性，不跑 PDF")
    ap.add_argument("--selftest", action="store_true")
    args = ap.parse_args()

    set_ocr(args.ocr)
    if args.ocr_test:
        sys.exit(ocr_selftest())
    if args.selftest:
        sys.exit(1 if selftest() else 0)
    if args.vl_test:
        set_vl(args.vl, args.vl_model, args.vl_key, args.vl_url, warn=False)
        sys.exit(vl_selftest())
    if not args.input:
        ap.print_help()
        sys.exit(2)
    if not ensure_ocr():
        sys.exit(3)
    set_vl(args.vl, args.vl_model, args.vl_key, args.vl_url)

    files = collect(args.input, args.limit or None)
    if not files:
        print("[!] 未找到 PDF:", args.input, file=sys.stderr)
        sys.exit(4)
    print("[*] OCR 引擎: %s" % engine_label(), flush=True)
    print("[*] 待处理 %d 个 PDF，并发 %d，每份最多 %d 页，dpi=%d"
          % (len(files), args.workers, args.pages, args.dpi), flush=True)
    print("[*] 手写电话模型精读: %s"
          % ("开启 " + VL_MODEL if VL_MODE == "on" else "关闭（本地 OCR + 截图人工核对）"),
          flush=True)

    t0 = time.time()
    rows, done = [], 0
    shot_dir = Path(args.output).resolve().parent / "电话截图"
    shot_dir.mkdir(parents=True, exist_ok=True)
    if len(files) == 1:
        rows.append(process_one(files[0], args.pages, args.dpi, shot_dir, debug=args.debug))
        write_excel(rows, args.output)
        print("[*] 完成 ->", args.output)
        return

    def _prog(done, total, row):
        if done % 5 == 0 or done == total:
            el = time.time() - t0
            eta = el / done * (total - done)
            print("[%d/%d] %.1fs 剩余约 %.0fs | %s | %s | %s"
                  % (done, total, el, eta, row.get("姓名") or "-",
                     row.get("身份证号") or "-", Path(row.get("文件名", "")).name), flush=True)

    rows = run_pool(files, args.pages, args.dpi, shot_dir, args.workers,
                    debug=args.debug, progress=_prog)

    order = {f.name: i for i, f in enumerate(files)}
    rows.sort(key=lambda r: order.get(r.get("文件名", ""), 99999))
    rows = [r for r in rows if r.get("文件名")]
    write_excel(rows, args.output)
    ok = sum(1 for r in rows if r.get("质量") == "OK")
    print("\n[*] 总耗时 %.1fs  ->  %s" % (time.time() - t0, args.output))
    print("[*] 完全正常 %d / %d，需人工复核 %d" % (ok, len(rows), len(rows) - ok))


if __name__ == "__main__":
    # PyInstaller 打包后必须调用 freeze_support()：否则 multiprocessing 拉起的子进程会把
    # "-B -S -I -c from multiprocessing..." 当作脚本参数传给 argparse 而直接报错。
    multiprocessing.freeze_support()
    main()