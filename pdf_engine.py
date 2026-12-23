"""PDF 编辑内核 —— 基于 PyMuPDF 的「擦除 + 原位重写」引擎。

原理与 WPS / Acrobat 的文字编辑一致：
  1. 读取页面文字 span（文本、坐标、字号、颜色、字体、粗斜体）
  2. 用 redaction 精确擦除目标区域，但保留矢量图形与图片（背景色块/底纹/照片不受伤）
  3. 在原基线位置用匹配的字体重新写入新文字

编辑以「操作集（ops）」记录，任何时刻都从原始文件重放，因此撤销/重做天然可靠。
"""

from __future__ import annotations

import math
import os
import threading
import time

import pymupdf

# ---------------------------------------------------------------- 字体解析

FONT_DIR = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")

from paths import WORK_DIR  # noqa: E402  （打包后必须落在可写目录）

# (关键词, 常规字体文件, 粗体字体文件, 展示名)
_FONT_RULES = [
    (("yahei", "msyh", "microsoftyahei", "微软雅黑"), "msyh.ttc", "msyhbd.ttc", "微软雅黑"),
    (("simhei", "heiti", "黑体", "stheiti", "sourcehansans"), "simhei.ttf", "simhei.ttf", "黑体"),
    (("simsun", "song", "宋体", "nsimsun", "stsong", "fzss", "fzshusong"), "simsun.ttc", "simsun.ttc", "宋体"),
    (("simkai", "kai", "楷体", "kaiti"), "simkai.ttf", "simkai.ttf", "楷体"),
    (("simfang", "fang", "仿宋", "fangsong"), "simfang.ttf", "simfang.ttf", "仿宋"),
    (("dengxian", "deng", "等线"), "Deng.ttf", "Dengb.ttf", "等线"),
    (("arial", "helvetica", "helv"), "arial.ttf", "arialbd.ttf", "Arial"),
    (("times", "timesnewroman", "timesroman"), "times.ttf", "timesbd.ttf", "Times New Roman"),
    (("calibri",), "calibri.ttf", "calibrib.ttf", "Calibri"),
    (("courier", "mono"), "cour.ttf", "courbd.ttf", "Courier New"),
    (("georgia",), "georgia.ttf", "georgiab.ttf", "Georgia"),
    (("verdana",), "verdana.ttf", "verdanab.ttf", "Verdana"),
    (("cambria",), "cambria.ttc", "cambriab.ttf", "Cambria"),
]


def _bake_page_rotation(page: "pymupdf.Page") -> None:
    """把页面旋转烘焙进内容流并重置 rotation=0，保持可见区域不变。

    PyMuPDF 的文本坐标 / 插入坐标属于「未旋转」坐标系，而渲染输出是
    「显示」坐标系。rotation≠0 的页面如果不先归正，文字热区、重写位置、
    马赛克裁剪都会与屏幕错位。归正后两套坐标系重合。
    """
    rot = page.rotation % 360
    if not rot:
        return
    old_crop = pymupdf.Rect(page.cropbox)
    mb = pymupdf.Rect(page.mediabox)
    # rotation_matrix 的平移量取决于 cropbox，先把 cropbox 摊平到 mediabox
    page.set_cropbox(mb)
    new_crop = old_crop * page.rotation_matrix
    page.remove_rotation()
    new_mb = pymupdf.Rect(page.mediabox)
    crop = pymupdf.Rect(new_crop) & new_mb
    if crop.is_empty or crop.is_infinite:
        crop = new_mb
    page.set_cropbox(crop)


MOSAIC_ZOOM = 3.0          # 马赛克渲染倍率：块边缘在 216dpi 下渲染，导出清晰
MOSAIC_MAX_PIXELS = 12_000_000


def _mosaic_region(op: dict):
    """返回马赛克的覆盖范围 (x0, y0, x1, y1) 与形状信息；空则返回 None。"""
    if op.get("mode") == "rect" or (op.get("rect") and not op.get("strokes")):
        try:
            x0, y0, x1, y1 = [float(v) for v in op["rect"]]
        except (KeyError, TypeError, ValueError):
            return None
        if x1 - x0 < 0.5 or y1 - y0 < 0.5:
            return None
        return (x0, y0, x1, y1)
    strokes = op.get("strokes") or []
    if not strokes:
        return None
    x0 = min(float(s["x"]) - float(s["r"]) for s in strokes)
    y0 = min(float(s["y"]) - float(s["r"]) for s in strokes)
    x1 = max(float(s["x"]) + float(s["r"]) for s in strokes)
    y1 = max(float(s["y"]) + float(s["r"]) for s in strokes)
    if x1 - x0 < 0.5 or y1 - y0 < 0.5:
        return None
    return (x0, y0, x1, y1)


def _point_in_mosaic(op: dict, px: float, py: float, pad: float = 0.0) -> bool:
    """点是否落在某条马赛克的覆盖范围内。"""
    if op.get("mode") == "rect" or (op.get("rect") and not op.get("strokes")):
        try:
            rx0, ry0, rx1, ry1 = [float(v) for v in op["rect"]]
        except (KeyError, TypeError, ValueError):
            return False
        return (min(rx0, rx1) - pad) <= px <= (max(rx0, rx1) + pad) and \
               (min(ry0, ry1) - pad) <= py <= (max(ry0, ry1) + pad)
    for s in op.get("strokes") or []:
        r = float(s["r"]) - pad
        if r <= 0:
            continue
        dx = px - float(s["x"])
        dy = py - float(s["y"])
        if dx * dx + dy * dy <= r * r:
            return True
    return False


def _mosaic_text_rects(page: "pymupdf.Page", mosaic_ops: list[dict]):
    """找出被马赛克盖住的字符，返回需要从文本层擦除的矩形列表。

    PyMuPDF 的 redaction 是按「与矩形相交的字符」粒度擦除的，
    所以逐字符判断中心点是否落在马赛克范围内，就能做到
    「盖住的字从文本层删掉、没盖住的字原样保留」，不会出现
    马赛克下面还能复制出原文的隐私漏洞。
    """
    rects = []
    try:
        raw = page.get_text("rawdict", sort=False)
    except Exception:
        return rects
    for blk in raw.get("blocks", []):
        if blk.get("type") != 0:
            continue
        for line in blk.get("lines", []):
            for sp in line.get("spans", []):
                for ch in sp.get("chars", []):
                    c = ch.get("c") or ""
                    if not c.strip():
                        continue
                    b = ch.get("bbox")
                    if not b:
                        continue
                    cx, cy = (b[0] + b[2]) / 2.0, (b[1] + b[3]) / 2.0
                    if any(_point_in_mosaic(mo, cx, cy) for mo in mosaic_ops):
                        rects.append(pymupdf.Rect(b[0] - 0.4, b[1] - 0.4, b[2] + 0.4, b[3] + 0.4))
    return rects


def _mosaic_mask_poly(strokes: list[dict], rect: "pymupdf.Rect", eff_block: float,
                      w: int, h: int, block_px: int, nx: int, ny: int):
    """生成块对齐的二值遮罩：整块落在笔刷内就整块打码，边界沿着马赛克块走。

    业界常见马赛克（Photoshop / 微信截图 / 各类打码工具）的边界都对齐到像素块，
    而不是在块上切一刀——后者会在边缘留下半透明的"脏边"，既不好看也遮不干净。
    """
    from PIL import Image, ImageDraw

    # 1) 在「块坐标」上画遮罩：一块 = 1 个像素，坐标以块中心为准
    ss = 4  # 块坐标上的超采样，避免圆心/半径的取整误差
    big = Image.new("L", (nx * ss, ny * ss), 0)
    bdrw = ImageDraw.Draw(big)
    pts = [((float(s["x"]) - rect.x0) / eff_block * ss,
            (float(s["y"]) - rect.y0) / eff_block * ss,
            max(0.25, float(s["r"]) / eff_block * ss)) for s in strokes]

    def _ellipse(cx, cy, rr):
        bdrw.ellipse((cx - rr, cy - rr, cx + rr, cy + rr), fill=255)

    def _seg(p0, p1, rr):
        # 两圆之间的圆头连线：用两点距离上的密集圆填充，保证快速拖动不留缝
        px, py, pr = p0
        qx, qy, qr = p1
        dist = math.hypot(qx - px, qy - py)
        steps = max(1, int(math.ceil(dist / max(0.5, (pr + qr) * 0.5))))
        for i in range(steps + 1):
            t = i / steps
            _ellipse(px + (qx - px) * t, py + (qy - py) * t,
                     pr + (qr - pr) * t)

    for k, p in enumerate(pts):
        _ellipse(*p)
        if k:
            _seg(pts[k - 1], p, 0)
    mask = big.resize((nx, ny), Image.BOX)
    # 2) 二值化：块中心被覆盖过半 → 整块打码
    mask = mask.point(lambda v: 255 if v >= 128 else 0)
    # 3) 放大到像素分辨率：块内全等、边界沿块走
    mask = mask.resize((w, h), Image.NEAREST)
    return mask


def _mosaic_render(page: "pymupdf.Page", op: dict):
    """生成标准马赛克贴片，返回 (rect, pixmap)；失败返回 None。

    与市面上常见工具的「像素化」一致：
      * 整片区域按统一网格切成 N×N 像素块，块内取严格平均值、块间边界锐利；
      * 块网格锚定页面原点（0,0），多次涂抹的块完全对齐；
      * 边界沿马赛克块走（整块打码 / 整块保留），贴片不含透明通道，
        避免部分阅读器把透明像素按黑色插值、在边缘留下灰线。
    """
    region = _mosaic_region(op)
    if region is None:
        return None
    is_rect = op.get("mode") == "rect" or (bool(op.get("rect")) and not op.get("strokes"))
    strokes = op.get("strokes") or []
    try:
        from PIL import Image
    except Exception:
        return _mosaic_render_fallback(page, op)

    r_min_x, r_min_y, r_max_x, r_max_y = region
    if r_max_x - r_min_x < 0.5 or r_max_y - r_min_y < 0.5:
        return None

    block_pt = max(1.0, float(op.get("block", 8.0)))
    zoom = float(MOSAIC_ZOOM)
    # 超大区域降倍率，避免一次性渲染占用过多内存
    area_pt = max(1.0, (r_max_x - r_min_x) * (r_max_y - r_min_y))
    if area_pt * zoom * zoom > MOSAIC_MAX_PIXELS:
        zoom = max(1.0, math.sqrt(MOSAIC_MAX_PIXELS / area_pt))

    block_px = max(3, int(round(block_pt * zoom)))
    eff_block = block_px / zoom  # 实际块边长（pt），保证块严格落在像素网格上
    # 块网格锚定页面原点；只覆盖笔刷/选区包围盒涉及的整块
    bx0 = int(math.floor(r_min_x / eff_block))
    by0 = int(math.floor(r_min_y / eff_block))
    bx1 = int(math.ceil(r_max_x / eff_block))
    by1 = int(math.ceil(r_max_y / eff_block))
    nx, ny = max(1, bx1 - bx0), max(1, by1 - by0)
    rect = pymupdf.Rect(bx0 * eff_block, by0 * eff_block,
                        (bx0 + nx) * eff_block, (by0 + ny) * eff_block)
    w, h = nx * block_px, ny * block_px
    if w < 2 or h < 2:
        return None

    pix = page.get_pixmap(clip=rect, matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    if pix.width == w and pix.height == h:
        im = Image.frombytes("RGB", (w, h), pix.samples)
    else:
        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).resize((w, h), Image.BILINEAR)

    # 1) 块平均：BOX 下采样到 nx×ny 即严格面积平均，再用 NEAREST 还原成等大方块
    small = im.resize((nx, ny), Image.BOX)
    mos = small.resize((w, h), Image.NEAREST)

    if is_rect:
        # 矩形选区：整个贴片都打码（边界天然对齐马赛克块）
        out = mos.convert("RGB")
        return rect, pymupdf.Pixmap(pymupdf.csRGB, w, h, out.tobytes(), 0)

    # 2) 块对齐遮罩：边界沿马赛克块走，块内部纯色、不透明
    mask = _mosaic_mask_poly(strokes, rect, eff_block, w, h, block_px, nx, ny)
    # 3) 不透明合成：遮罩内用马赛克，遮罩外保留原像素
    out = Image.composite(mos, im, mask).convert("RGB")
    return rect, pymupdf.Pixmap(pymupdf.csRGB, w, h, out.tobytes(), 0)


def _mosaic_render_fallback(page: "pymupdf.Page", op: dict):
    """无 Pillow 时的兜底实现（纯 Python 块平均 + 硬边遮罩）。"""
    region = _mosaic_region(op)
    if region is None:
        return None
    is_rect = op.get("mode") == "rect" or (bool(op.get("rect")) and not op.get("strokes"))
    strokes = op.get("strokes") or []
    r_min_x, r_min_y, r_max_x, r_max_y = region
    block_pt = max(1.0, float(op.get("block", 8.0)))
    zoom = 2.0
    block_px = max(3, int(round(block_pt * zoom)))
    eff_block = block_px / zoom
    bx0 = int(math.floor(r_min_x / eff_block))
    by0 = int(math.floor(r_min_y / eff_block))
    bx1 = int(math.ceil(r_max_x / eff_block))
    by1 = int(math.ceil(r_max_y / eff_block))
    nx, ny = max(1, bx1 - bx0), max(1, by1 - by0)
    rect = pymupdf.Rect(bx0 * eff_block, by0 * eff_block,
                        (bx0 + nx) * eff_block, (by0 + ny) * eff_block)
    w, h = nx * block_px, ny * block_px
    pix = page.get_pixmap(clip=rect, matrix=pymupdf.Matrix(zoom, zoom), alpha=False)
    if pix.width != w or pix.height != h:
        return None
    src = pix.samples
    out = bytearray(src)
    for by in range(ny):
        for bx in range(nx):
            x0, x1 = bx * block_px, (bx + 1) * block_px
            y0, y1 = by * block_px, (by + 1) * block_px
            sr = sg = sb = 0
            for yy in range(y0, y1):
                base = yy * w
                for xx in range(x0, x1):
                    i = (base + xx) * 3
                    sr += src[i]; sg += src[i + 1]; sb += src[i + 2]
            n = (x1 - x0) * (y1 - y0)
            r, g, b = sr // n, sg // n, sb // n
            for yy in range(y0, y1):
                base = yy * w
                for xx in range(x0, x1):
                    i = (base + xx) * 3
                    out[i] = r; out[i + 1] = g; out[i + 2] = b
    # 遮罩外的像素还原成原图（不透明贴片，避免透明边缘插值发灰）
    for yy in range(h):
        py = rect.y0 + (yy + 0.5) / zoom
        for xx in range(w):
            px = rect.x0 + (xx + 0.5) / zoom
            hit = bool(is_rect)
            if not hit:
                for s in strokes:
                    dx = px - s["x"]; dy = py - s["y"]
                    if dx * dx + dy * dy <= s["r"] * s["r"]:
                        hit = True
                        break
            if not hit:
                i = (yy * w + xx) * 3
                out[i] = src[i]; out[i + 1] = src[i + 1]; out[i + 2] = src[i + 2]
    patch = pymupdf.Pixmap(pymupdf.csRGB, w, h, bytes(out), 0)
    return rect, patch


def _norm(name: str) -> str:
    return "".join(str(name or "").lower().split()).replace("-", "").replace("_", "")


def _has_cjk(text: str) -> bool:
    for ch in text or "":
        o = ord(ch)
        if 0x2E80 <= o <= 0x9FFF or 0xF900 <= o <= 0xFAFF or 0xFF00 <= o <= 0xFFEF:
            return True
    return False


def resolve_font(font_name: str, text: str, bold: bool = False) -> tuple[str, str | None]:
    """PDF 字体名 + 文本内容 → (PyMuPDF 字体别名, 字体文件绝对路径或 None)。

    返回 None 表示使用 PyMuPDF 内置 Base14 字体（helv / tiro 等）。
    """
    n = _norm(font_name)

    for keys, regular, bolder, _label in _FONT_RULES:
        if any(k in n for k in keys):
            fname = bolder if bold else regular
            path = os.path.join(FONT_DIR, fname)
            if os.path.exists(path):
                return os.path.splitext(fname)[0], path
            break

    # 未命中关键词：按内容判定语言
    if _has_cjk(text):
        cand = "msyhbd.ttc" if bold else "msyh.ttc"
        path = os.path.join(FONT_DIR, cand)
        if os.path.exists(path):
            return "msyh", path
        path = os.path.join(FONT_DIR, "simsun.ttc")
        if os.path.exists(path):
            return "simsun", path
        return "china-s", None  # PyMuPDF 内置 CJK 兜底

    # 西文兜底：衬线特征走 times，其余 helv
    return ("tibo" if bold else "tiro", None) if "serif" in n else ("hebo" if bold else "helv", None)


def display_font(font_name: str, text: str = "") -> str:
    n = _norm(font_name)
    for keys, _, _, label in _FONT_RULES:
        if any(k in n for k in keys):
            return label
    return "微软雅黑" if _has_cjk(text) else "Arial"


# ---------------------------------------------------------------- 数据结构


def _color_int_to_rgb(c: int) -> list[int]:
    return [(c >> 16) & 0xFF, (c >> 8) & 0xFF, c & 0xFF]


def _infer_align(span: dict, line: dict, block: dict, page_width: float = 595.0) -> str:
    """推断文字块的对齐方式。

    PDF 里没有"对齐"这个属性，只能靠位置反推。先用行/块内相对位置判断，
    单 span 撑满或压根无参照时，退到页面级留白来判断（标题、标语多居中）。
    """
    sx0, _, sx1, _ = span["bbox"]
    span_w = sx1 - sx0
    if span_w <= 0 or page_width <= 0:
        return "left"

    lx0, _, lx1, _ = line["bbox"]
    bx0, _, bx1, _ = block["bbox"]
    ref0, ref1 = (bx0, bx1) if (bx1 - bx0) > (lx1 - lx0) + 2 else (lx0, lx1)
    ref_w = ref1 - ref0
    tol = max(2.0, span["size"] * 0.15)

    # 一、行/块内有可比对象时，按相对留白判断
    if ref_w > 0 and abs(span_w - ref_w) > tol:
        lg, rg = sx0 - ref0, ref1 - sx1
        if lg > tol and rg > tol and abs(lg - rg) <= max(tol, ref_w * 0.06):
            return "center"
        if lg > tol * 2 and rg <= tol:
            return "right"
        if lg <= tol:
            return "left"

    # 二、退到页面级留白（覆盖标题、居中标语、右对齐页眉）
    pl, pr = sx0, page_width - sx1
    tol_p = max(3.0, page_width * 0.015)
    if pl > page_width * 0.06 and pr > page_width * 0.06 and abs(pl - pr) <= max(tol_p * 2, page_width * 0.035):
        return "center"
    if pr < pl * 0.45 and pl > page_width * 0.12:
        return "right"
    return "left"


_FONT_OBJ_CACHE: dict = {}


def get_font_obj(fontfile: str | None, alias: str | None):
    """缓存 pymupdf.Font 对象。

    字体文件（尤其 10MB 级的中文字体）解析一次约 30ms，逐个文字块重复解析
    会让"改几十处"的文档明显卡顿，因此全局复用。
    """
    key = fontfile or ("alias:" + str(alias))
    obj = _FONT_OBJ_CACHE.get(key)
    if obj is None:
        try:
            obj = pymupdf.Font(fontfile=fontfile) if fontfile else pymupdf.Font(fontname=alias)
        except Exception:
            obj = None
        _FONT_OBJ_CACHE[key] = obj
    return obj


def _wrap_text(font_obj, text: str, size: float, max_w: float) -> list[str]:
    """按实际字形宽度折行：中文逐字断，西文优先在空格处断。"""
    if not text:
        return [""]
    try:
        if font_obj.text_length(text, fontsize=size) <= max_w:
            return [text]
    except Exception:
        return [text]

    out: list[str] = []
    cur = ""
    for ch in text:
        if cur and font_obj.text_length(cur + ch, fontsize=size) > max_w:
            # 西文尽量不切断单词
            if ch.isascii() and ch.isalnum() and " " in cur:
                cut = cur.rfind(" ")
                if cut > len(cur) * 0.5:
                    out.append(cur[:cut])
                    cur = cur[cut + 1:] + ch
                    continue
            out.append(cur)
            cur = ch
        else:
            cur += ch
    if cur:
        out.append(cur)
    return out


def _font_family(name: str) -> str:
    """归一化字体标识。

    Type3 文档常给每个字形分配独立字体对象（Type3 (8 0 R)、(9 0 R)…），
    直接比字符串会导致同一行文字永远无法合并，因此按家族归并。
    """
    n = str(name or "")
    if n.startswith("Type3"):
        return "Type3"
    return n


def _merge_line_spans(spans: list[dict]) -> list[dict]:
    """把同一行内样式一致、紧邻的 span 合并成一个可编辑块。

    某些 PDF（尤其是打印驱动、OCR、Type3 字体）会把每个字拆成独立 span，
    直接暴露给用户会变成"一次只能改一个字"。合并后才是正常的编辑粒度。
    """
    if len(spans) <= 1:
        return list(spans)

    out: list[dict] = []
    for sp in spans:
        if not out:
            out.append(dict(sp))
            continue

        prev = out[-1]
        psize = float(prev.get("size", 0)) or 1.0
        same_style = (
            _font_family(prev.get("font")) == _font_family(sp.get("font"))
            and prev.get("color") == sp.get("color")
            and prev.get("flags") == sp.get("flags")
            and abs(psize - float(sp.get("size", 0))) < 0.15
        )

        gap = sp["bbox"][0] - prev["bbox"][2]
        same_line = abs(sp["bbox"][1] - prev["bbox"][1]) < psize * 0.5
        # 同一列内几乎没有间隙；跨列/跨单元格会有明显留白
        close_enough = -psize * 0.8 < gap < psize * 0.9

        if same_style and same_line and close_enough:
            prev["text"] = prev.get("text", "") + sp.get("text", "")
            prev["bbox"] = [
                min(prev["bbox"][0], sp["bbox"][0]),
                min(prev["bbox"][1], sp["bbox"][1]),
                max(prev["bbox"][2], sp["bbox"][2]),
                max(prev["bbox"][3], sp["bbox"][3]),
            ]
        else:
            out.append(dict(sp))
    return out


class DocSession:
    """一份打开的文档及其全部编辑操作。"""

    def __init__(self, path: str, doc_id: str, orig_dir: str | None = None):
        self.id = doc_id
        self.src = path
        self.name = os.path.basename(path)
        # 用户是从哪个目录打开这份 PDF 的（拖拽/上传时为空）
        self.orig_dir = orig_dir or ""
        self.ops: list[dict] = []
        self.redo_stack: list[dict] = []      # 兼容旧字段（保留未用）
        self._history: list[tuple[dict, list[dict]]] = []  # 撤销快照：(被替换的 op, 旧 ops 副本)
        self._closed = False
        self.version = 0
        self.lock = threading.RLock()
        self._spans: dict[int, list[dict]] = {}
        self._render_cache: dict[tuple, bytes] = {}
        self._built = None          # 重放结果缓存，供渲染复用
        self._page_hist: list[tuple[dict, dict]] = []   # 页面结构操作的 (前状态, 后状态)
        self._page_redo: list[tuple[dict, dict]] = []
        self._built_ver = -1
        self._size_cache: tuple[int, float, float] | None = None
        self._build_baseline()

    # -- 基线 ---------------------------------------------------------
    def _open_src(self) -> pymupdf.Document:
        d = pymupdf.open(self.src)
        if d.needs_pass:
            d.authenticate("")
        # 归正旋转页面：让文字坐标 / 插入坐标 / 渲染坐标统一到同一套显示坐标系
        for page in d:
            _bake_page_rotation(page)
        return d

    def _build_baseline(self) -> None:
        doc = self._open_src()
        self._doc = doc
        self._size_cache = (doc.page_count, 0, 0)

    @property
    def page_count(self) -> int:
        return self._doc.page_count

    def page_size(self, index: int) -> list[float]:
        r = self._doc[index].rect
        w, h = r.width, r.height
        # 会话内已经旋转过的页，宽高需要对调
        for o in self.ops:
            if o.get("type") == "page" and o.get("action") == "rotate" and int(o.get("page", -1)) == index:
                if int(o.get("angle", 90)) % 180 == 90:
                    w, h = h, w
        return [round(w, 2), round(h, 2)]

    def all_page_sizes(self) -> list[list[float]]:
        return [self.page_size(i) for i in range(self.page_count)]

    # -- 文字提取 -----------------------------------------------------
    def spans(self, page_index: int) -> list[dict]:
        if page_index in self._spans:
            return self._spans[page_index]

        page = self._doc[page_index]
        out: list[dict] = []
        idx = 0
        raw = page.get_text("dict", sort=False)
        for block in raw.get("blocks", []):
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                ldir = line.get("dir") or (1, 0)
                for span in _merge_line_spans(line.get("spans", [])):
                    text = span.get("text", "")
                    if not text.strip():
                        continue
                    flags = span.get("flags", 0)
                    bold = bool(flags & 16) or "bold" in _norm(span.get("font", ""))
                    italic = bool(flags & 2)
                    size = round(float(span.get("size", 12)), 2)
                    origin = span.get("origin") or (span["bbox"][0], span["bbox"][3])
                    out.append({
                        "id": f"p{page_index}_s{idx}",
                        "page": page_index,
                        "text": text,
                        "bbox": [round(v, 2) for v in span["bbox"]],
                        "origin": [round(origin[0], 2), round(origin[1], 2)],
                        "size": size,
                        "color": _color_int_to_rgb(span.get("color", 0)),
                        "font": span.get("font", ""),
                        "fontLabel": display_font(span.get("font", ""), text),
                        "bold": bold,
                        "italic": italic,
                        "align": _infer_align(span, line, block, page.rect.width),
                        "lineHeight": round(size * 1.2, 2),
                        "dir": [round(float(ldir[0]), 3), round(float(ldir[1]), 3)],
                    })
                    idx += 1
        self._spans[page_index] = out
        return out

    def find_span(self, page_index: int, span_id: str) -> dict | None:
        for s in self.spans(page_index):
            if s["id"] == span_id:
                return s
        return None

    def mosaic_spans(self, page_index: int) -> list[str]:
        """返回被马赛克「碰到」的文字块 id：前端据此撤掉热区。

        只要 span 里有**任何字符**已被马赛克覆盖并从文本层擦除，这个 span 就
        不再是原文了——若保留它的编辑热区，双击后前端会按 baseline 的原文重写，
        把已经被擦掉的字符又写回来，等于绕过了马赛克的隐私保护。
        """
        mos = [o for o in self.ops
               if o.get("type") == "mosaic" and int(o.get("page", -1)) == page_index]
        if not mos:
            return []
        out = []
        for sp in self.spans(page_index):
            b = sp["bbox"]
            w, h = max(0.1, b[2] - b[0]), max(0.1, b[3] - b[1])
            hit = False
            for gy in range(3):
                py = b[1] + h * (gy + 0.5) / 3.0
                for gx in range(5):
                    px = b[0] + w * (gx + 0.5) / 5.0
                    if any(_point_in_mosaic(mo, px, py) for mo in mos):
                        hit = True
                        break
                if hit:
                    break
            if hit:
                out.append(sp["id"])
        return out

    # -- 操作集 -------------------------------------------------------
    def apply_op(self, op: dict) -> dict:
        typ = op.get("type")
        with self.lock:
            # 快照式历史：所有会修改 / 删除已有 op 的动作（改字、拖图、改新增文字、
            # 删除、页面旋转…）逆操作并不都是「pop 最后一个 op」，实体撤销必须存完整状态。
            # 快照用浅拷贝即可——每个 op 在修改时整体替换、不会被原地改写。
            prev_ops = self.ops[:]
            if typ == "text":
                result = self._op_text(op)
            elif typ == "delete":
                result = self._op_delete(op)
            elif typ == "redact":
                result = self._op_redact(op)
            elif typ == "mosaic":
                result = self._op_mosaic(op)
            elif typ == "freeText":
                result = self._op_free_text(op)
            elif typ == "image":
                result = self._op_image(op)
            elif typ == "imageUpdate":
                result = self._op_image_update(op)
            elif typ == "page":
                result = self._op_page(op)
            elif typ == "remove":
                result = self._op_remove(op)
            else:
                raise ValueError(f"未知操作类型: {typ}")
            if self.ops != prev_ops:
                self._history.append((op, prev_ops))
                if len(self._history) > 200:
                    del self._history[:50]
            self.version += 1
            self.redo_stack.clear()
            return result

    def _op_text(self, op: dict) -> dict:
        sid = op.get("spanId")
        page = int(op.get("page", 0))
        span = self.find_span(page, sid) if sid else None
        if span is None:
            raise ValueError(f"文字块不存在: {sid}")

        prev = next((o for o in self.ops if o.get("type") == "text" and o.get("spanId") == sid), None)
        self.ops = [o for o in self.ops if not (o.get("type") == "text" and o.get("spanId") == sid)]

        base = prev or {}
        text = str(op.get("text", base.get("text", span["text"])))
        size = float(op.get("size", base.get("size", span["size"])))
        color = op.get("color") or base.get("color") or span["color"]
        bold = bool(op.get("bold", base.get("bold", span["bold"])))
        italic = bool(op.get("italic", base.get("italic", span["italic"])))
        align = op.get("align") or base.get("align") or span["align"]
        font = op.get("font") or base.get("font") or span["font"]
        offset = op.get("offset") or base.get("offset") or [0.0, 0.0]
        line_height = float(op.get("lineHeight", base.get("lineHeight", 1.2)))

        unchanged = (
            text.strip() == span["text"].strip()
            and abs(float(offset[0])) < 0.01 and abs(float(offset[1])) < 0.01
            and abs(size - span["size"]) < 0.01
            and list(color) == list(span["color"])
            and bold == span["bold"] and italic == span["italic"]
            and align == span["align"] and font == span["font"]
            and abs(line_height - 1.2) < 0.01
        )
        if unchanged:
            return {"type": "text", "page": page, "spanId": sid, "text": span["text"]}

        merged = {
            "type": "text",
            "page": page,
            "spanId": sid,
            "bbox": span["bbox"],
            "origin": span["origin"],
            "size": size,
            "color": list(color),
            "bold": bold,
            "italic": italic,
            "align": align,
            "font": font,
            "lineHeight": line_height,
            "offset": [float(offset[0]), float(offset[1])],
            "text": text,
            "dir": span.get("dir") or [1, 0],
            "_spanText": span["text"],
        }
        self.ops.append(merged)
        return merged

    def _op_delete(self, op: dict) -> dict:
        page = int(op.get("page", 0))
        span = self.find_span(page, op.get("spanId"))
        if span is None:
            raise ValueError("文字块不存在")
        self.ops = [o for o in self.ops if o.get("spanId") != op.get("spanId")]
        rec = {
            "type": "delete", "page": page, "spanId": op["spanId"],
            "bbox": span["bbox"], "_spanText": span["text"],
        }
        self.ops.append(rec)
        return rec

    def _op_redact(self, op: dict) -> dict:
        """涂色遮盖：先真擦除原文字，再铺一块底色，视觉上等同于涂改带。"""
        page = int(op.get("page", 0))
        span = self.find_span(page, op.get("spanId"))
        if span is None:
            raise ValueError("文字块不存在")
        self.ops = [o for o in self.ops if o.get("spanId") != op.get("spanId")]
        fill = op.get("fill") or [1, 1, 1]
        fill = [max(0.0, min(1.0, float(c))) for c in fill][:3]
        rec = {
            "type": "redact", "page": page, "spanId": op["spanId"],
            "bbox": span["bbox"], "fill": fill, "_spanText": span["text"],
        }
        self.ops.append(rec)
        return rec

    def _op_mosaic(self, op: dict) -> dict:
        """马赛克：支持涂抹轨迹（strokes）与矩形选区（rect）两种模式。"""
        page = int(op.get("page", 0))
        mode = str(op.get("mode") or "").strip().lower()
        rect = None
        if mode == "rect" or (op.get("rect") and not op.get("strokes") and mode != "brush"):
            try:
                x0, y0, x1, y1 = [float(v) for v in op["rect"]]
                if x1 < x0:
                    x0, x1 = x1, x0
                if y1 < y0:
                    y0, y1 = y1, y0
                if x1 - x0 >= 0.5 and y1 - y0 >= 0.5:
                    rect = [x0, y0, x1, y1]
            except (KeyError, TypeError, ValueError):
                rect = None
        if rect is not None:
            rec = {
                "type": "mosaic", "mode": "rect", "page": page, "rect": rect,
                "block": max(1.0, float(op.get("block", 8.0))),
            }
            self.ops.append(rec)
            return rec
        strokes = []
        for s in op.get("strokes") or []:
            try:
                strokes.append({
                    "x": float(s["x"]), "y": float(s["y"]),
                    "r": max(1.0, float(s.get("r", 6))),
                })
            except (KeyError, TypeError, ValueError):
                continue
        if not strokes:
            raise ValueError("没有涂抹轨迹")
        rec = {
            "type": "mosaic", "mode": "brush", "page": page, "strokes": strokes,
            "block": max(1.0, float(op.get("block", 8.0))),
        }
        self.ops.append(rec)
        return rec

    def _draw_mosaic(self, page: pymupdf.Page, op: dict) -> None:
        """兼容旧调用：单独贴一块马赛克（重放路径已改为先采样再挖空）。"""
        pt = _mosaic_render(page, op)
        if pt is not None:
            page.insert_image(pt[0], pixmap=pt[1], overlay=True)

    def _op_free_text(self, op: dict) -> dict:
        """在空白处新增文字（不属于原文档任何文字块）。"""
        page = int(op.get("page", 0))
        size = float(op.get("size", 12))
        fid = op.get("id")

        # 已存在则整体替换（副本快照撤销依赖 op 不被原地改写），避免重复叠加
        if fid:
            idx = next((i for i, o in enumerate(self.ops)
                        if o.get("type") == "freeText" and o.get("id") == fid), None)
            if idx is not None:
                merged = dict(self.ops[idx])
                for k in ("text", "size", "color", "bold", "italic", "align", "font", "lineHeight"):
                    if k in op:
                        merged[k] = op[k]
                if op.get("rect"):
                    merged["rect"] = [float(v) for v in op["rect"]]
                    merged["bbox"] = list(merged["rect"])
                    merged["origin"] = [merged["rect"][0], merged["rect"][1] + float(merged.get("size", 12))]
                self.ops[idx] = merged
                return merged

        rect = [float(v) for v in op["rect"]]
        rec = {
            "type": "freeText",
            "id": op.get("id") or f"ft{int(time.time() * 1000) % 1000000}",
            "page": page,
            "rect": rect,
            "bbox": list(rect),
            "origin": [rect[0], rect[1] + size],
            "text": str(op.get("text", "新文字")),
            "size": size,
            "color": list(op.get("color") or [0, 0, 0]),
            "bold": bool(op.get("bold", False)),
            "italic": bool(op.get("italic", False)),
            "align": op.get("align") or "left",
            "font": op.get("font") or "微软雅黑",
            "lineHeight": float(op.get("lineHeight", 1.2)),
            "offset": [0.0, 0.0],
        }
        self.ops.append(rec)
        return rec

    def _op_image(self, op: dict) -> dict:
        rec = {
            "type": "image",
            "id": op.get("id") or f"im{int(time.time() * 1000) % 1000000}",
            "page": int(op["page"]),
            "rect": [float(v) for v in op["rect"]],
            "data": op["data"],
            "keepRatio": bool(op.get("keepRatio", True)),
        }
        self.ops.append(rec)
        return {k: v for k, v in rec.items() if k != "data"}

    def _op_image_update(self, op: dict) -> dict:
        idx = next((i for i, o in enumerate(self.ops)
                    if o.get("type") == "image" and o.get("id") == op.get("id")), None)
        if idx is None:
            raise ValueError("图片不存在")
        merged = dict(self.ops[idx])
        if op.get("rect"):
            merged["rect"] = [float(v) for v in op["rect"]]
        self.ops[idx] = merged
        return {k: v for k, v in merged.items() if k != "data"}

    def _op_remove(self, op: dict) -> dict:
        """删除一条由本编辑器新增的内容（新增文字 / 图片）。"""
        oid = op.get("id")
        before = len(self.ops)
        self.ops = [o for o in self.ops if o.get("id") != oid]
        return {"removed": before - len(self.ops), "id": oid}

    def _op_page(self, op: dict) -> dict:
        action = op.get("action")
        if action not in ("rotate", "delete", "insert"):
            raise ValueError(f"未知页面操作: {action}")
        rec = {
            "type": "page",
            "action": action,
            "page": int(op.get("page", 0)),
            "angle": int(op.get("angle", 0)),
            "width": float(op.get("width", 595)),
            "height": float(op.get("height", 842)),
        }
        # 同一页的旋转只保留最后一次；删除是幂等的
        if action == "rotate":
            self.ops = [o for o in self.ops
                        if not (o.get("type") == "page" and o.get("action") == "rotate" and o.get("page") == rec["page"])]
        if action == "delete":
            self.ops = [o for o in self.ops
                        if not (o.get("type") == "page" and o.get("action") == "delete" and o.get("page") == rec["page"])]
        self.ops.append(rec)
        return rec

    @property
    def can_undo(self) -> bool:
        return bool(self._history or self._page_hist)

    @property
    def can_redo(self) -> bool:
        return bool(self.redo_stack or self._page_redo)

    def undo(self) -> bool:
        with self.lock:
            if self._history:
                op, prev_ops = self._history.pop()
                self.redo_stack.append({"op": op, "prev": prev_ops, "cur": self.ops[:]})
                self.ops = prev_ops
                self.version += 1
                return True
            if self._page_hist:
                before, after = self._page_hist.pop()
                self._page_redo.append((before, after))
                self._set_page_state(before)
                return True
            return False

    def redo(self) -> bool:
        with self.lock:
            if self.redo_stack:
                item = self.redo_stack.pop()
                if isinstance(item, dict) and "cur" in item:
                    self.ops = item["cur"]
                    self._history.append((item["op"], item["prev"]))
                    self.version += 1
                    return True
            if self._page_redo:
                before, after = self._page_redo.pop()
                self._page_hist.append((before, after))
                self._set_page_state(after)
                return True
            return False

    def reset(self) -> None:
        with self.lock:
            self.ops.clear()
            self._history.clear()
            self.redo_stack.clear()
            self._page_hist.clear()
            self._page_redo.clear()
            self.version += 1

    def ops_for(self, page: int) -> list[dict]:
        return [o for o in self.ops if o.get("page") == page]

    # -- 页面结构 ------------------------------------------------------
    def _set_page_state(self, state: dict) -> None:
        self._drop_built()
        try:
            self._doc.close()
        except Exception:
            pass
        self.src = state["src"]
        self._doc = pymupdf.open(self.src)
        self.ops = state["ops"]
        self._spans.clear()
        self._render_cache.clear()
        self.version += 1

    def mutate_pages(self, action: str, page: int, width: float | None = None,
                     height: float | None = None) -> dict:
        """旋转 / 删除 / 新增页面（可撤销：每次操作前保存 {基线文件, ops} 快照）。"""
        with self.lock:
            doc = self._replay()

            if action == "rotate":
                if not (0 <= page < doc.page_count):
                    raise ValueError("页码超出范围")
                pg = doc[page]
                pg.set_rotation((pg.rotation + 90) % 360)
                # 立刻把旋转烘焙进内容：基线文件始终保持 rotation=0，坐标体系才统一
                _bake_page_rotation(pg)
            elif action == "delete":
                if doc.page_count <= 1:
                    raise ValueError("至少需要保留一页")
                if not (0 <= page < doc.page_count):
                    raise ValueError("页码超出范围")
                doc.delete_page(page)
            elif action == "insert":
                ref = doc[0].rect
                doc.new_page(-1, width=width or ref.width, height=height or ref.height)
            else:
                raise ValueError(f"未知页面操作: {action}")

            before = {"src": self.src, "ops": self.ops[:]}
            tmp = os.path.join(WORK_DIR, f"base_{self.id}_{int(time.time() * 1000)}.pdf")
            doc.save(tmp, garbage=3, deflate=True)
            doc.close()

            self._drop_built()
            try:
                self._doc.close()
            except Exception:
                pass
            self.src = tmp
            self._doc = pymupdf.open(tmp)
            self.ops = []
            self._history.clear()
            self.redo_stack.clear()
            self._spans.clear()
            self._render_cache.clear()
            self.version += 1
            after = {"src": self.src, "ops": self.ops[:]}
            self._page_hist.append((before, after))
            self._page_redo.clear()

            return {
                "pageCount": self._doc.page_count,
                "pages": self.all_page_sizes(),
            }

    # -- 图片 / 检索 ---------------------------------------------------
    def images(self, page_index: int) -> list[dict]:
        return [{k: v for k, v in o.items() if k != "data"}
                for o in self.ops
                if o.get("type") == "image" and int(o.get("page", -1)) == page_index]

    def free_texts(self, page_index: int) -> list[dict]:
        return [o for o in self.ops
                if o.get("type") == "freeText" and int(o.get("page", -1)) == page_index]

    def find_text(self, query: str, limit: int = 500) -> list[dict]:
        """在整份文档里查找文字，返回命中的文字块。"""
        q = (query or "").strip()
        if not q:
            return []
        hits: list[dict] = []
        for p in range(self.page_count):
            for sp in self.spans(p):
                cur = self._current_text(sp)
                if q in cur:
                    hits.append({
                        "page": p,
                        "spanId": sp["id"],
                        "text": cur,
                        "bbox": sp["bbox"],
                        "count": cur.count(q),
                    })
                    if len(hits) >= limit:
                        return hits
        return hits

    def _current_text(self, span: dict) -> str:
        for o in self.ops:
            if o.get("type") == "text" and o.get("spanId") == span["id"]:
                return o.get("text", "")
            if o.get("type") in ("delete", "redact") and o.get("spanId") == span["id"]:
                return ""
        # 被马赛克覆盖的 span：文本层里的字已被擦除，检索也不能再搜出原文
        # （否则「查找 张三」还能定位到马赛克下面的内容，隐私保护形同虚设）
        if self._span_mosaicked(span):
            return ""
        return span["text"]

    def _span_mosaicked(self, span: dict) -> bool:
        mos = [o for o in self.ops
               if o.get("type") == "mosaic" and int(o.get("page", -1)) == int(span.get("page", -1))]
        if not mos:
            return False
        b = span["bbox"]
        w, h = max(0.1, b[2] - b[0]), max(0.1, b[3] - b[1])
        for gy in range(3):
            py = b[1] + h * (gy + 0.5) / 3.0
            for gx in range(5):
                px = b[0] + w * (gx + 0.5) / 5.0
                if any(_point_in_mosaic(mo, px, py) for mo in mos):
                    return True
        return False

    def replace_all(self, find: str, repl: str) -> int:
        q = (find or "")
        if not q:
            return 0
        total = 0
        for p in range(self.page_count):
            for sp in self.spans(p):
                cur = self._current_text(sp)
                if q in cur:
                    total += cur.count(q)
                    self.apply_op({
                        "type": "text", "page": p, "spanId": sp["id"],
                        "text": cur.replace(q, repl),
                    })
        return total

    # -- 重放 ---------------------------------------------------------
    def build(self) -> pymupdf.Document:
        """返回反映当前全部编辑的文档对象（带缓存，供渲染复用）。

        多页缩略图会连续命中这里，若每次都从头重放，页数一多就会明显卡顿。
        """
        with self.lock:
            if not self.ops:
                return self._doc
            if self._built is not None and self._built_ver == self.version:
                return self._built

            doc = self._replay()
            self._drop_built()
            self._built = doc
            self._built_ver = self.version
            return doc

    def _drop_built(self) -> None:
        if self._built is not None:
            try:
                self._built.close()
            except Exception:
                pass
            self._built = None
            self._built_ver = -1

    def _replay(self) -> pymupdf.Document:
        """从原始文件重放全部操作，生成一份全新的文档。"""
        doc = self._open_src()

        content_ops = [o for o in self.ops if o.get("type") != "page"]
        page_ops = [o for o in self.ops if o.get("type") == "page"]

        by_page: dict[int, list[dict]] = {}
        for op in content_ops:
            by_page.setdefault(int(op["page"]), []).append(op)

        for page_index, ops in by_page.items():
            if page_index >= doc.page_count:
                continue
            page = doc[page_index]

            # 1) 批量擦除（擦除会吞掉区域内图形，故关闭 graphics/images 处理）
            need_redact = False
            for op in ops:
                if op["type"] in ("text", "delete", "redact"):
                    b = op["bbox"]
                    rect = pymupdf.Rect(b[0] - 0.6, b[1] - 0.6, b[2] + 0.6, b[3] + 0.6)
                    page.add_redact_annot(rect, fill=None)
                    need_redact = True
            if need_redact:
                page.apply_redactions(
                    images=pymupdf.PDF_REDACT_IMAGE_NONE,
                    graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                    text=pymupdf.PDF_REDACT_TEXT_REMOVE,
                )

            # 2) 再写入新内容
            for op in ops:
                if op["type"] in ("text", "freeText"):
                    self._write_text(page, op)
                elif op["type"] == "image":
                    self._write_image(page, op)
                elif op["type"] == "redact":
                    b = op["bbox"]
                    r = pymupdf.Rect(b[0] - 0.6, b[1] - 0.6, b[2] + 0.6, b[3] + 0.6)
                    page.draw_rect(r, color=None, fill=tuple(op.get("fill") or (1, 1, 1)),
                                   overlay=True)

            # 3) 马赛克最后贴，盖在其他内容之上
            mosaic_ops = [o for o in ops if o["type"] == "mosaic"]
            if mosaic_ops:
                # 3.1 先在「挖空之前」生成贴片：被覆盖的原文要保留原样像素，才做得出真实块平均
                patches = []
                for op in mosaic_ops:
                    pt = _mosaic_render(page, op)
                    if pt is not None:
                        patches.append(pt)
                # 3.2 字符级挖空被马赛克遮住的原文（不处理图像/线条），防止复制或提取
                try:
                    cut = _mosaic_text_rects(page, mosaic_ops)
                    if cut:
                        for r in cut:
                            page.add_redact_annot(r, fill=None)
                        page.apply_redactions(
                            images=pymupdf.PDF_REDACT_IMAGE_NONE,
                            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
                            text=pymupdf.PDF_REDACT_TEXT_REMOVE,
                        )
                except Exception:
                    pass
                # 3.3 贴上不透明马赛克贴片（遮罩外是原像素，PDF 里没有透明边缘）
                for rect, patch in patches:
                    page.insert_image(rect, pixmap=patch, overlay=True)

        # 3) 页面级操作：先旋转、再追加空白页、最后倒序删除（都基于原始页码）
        for o in page_ops:
            if o["action"] == "rotate" and 0 <= o["page"] < doc.page_count:
                page = doc[o["page"]]
                page.set_rotation((page.rotation + o["angle"]) % 360)

        for o in page_ops:
            if o["action"] == "insert":
                doc.new_page(-1, width=o["width"], height=o["height"])

        deletes = sorted({o["page"] for o in page_ops if o["action"] == "delete"}, reverse=True)
        for idx in deletes:
            if 0 <= idx < doc.page_count and doc.page_count > 1:
                doc.delete_page(idx)

        return doc

    def _write_text(self, page: pymupdf.Page, op: dict) -> None:
        text = op.get("text", "")
        if not text:
            return
        size = float(op["size"])
        color = tuple(c / 255.0 for c in op["color"])
        alias, fontfile = resolve_font(op.get("font", ""), text, op.get("bold", False))
        line_h = float(op.get("lineHeight", 1.2)) or 1.2
        lh = size * line_h
        off = op.get("offset") or [0.0, 0.0]
        dx0, dy0 = float(off[0]), float(off[1])
        x = float(op["origin"][0]) + dx0
        baseline = float(op["origin"][1]) + dy0
        b = op.get("bbox") or op.get("rect") or [x, baseline, x, baseline]
        bbox = [b[0] + dx0, b[1] + dy0, b[2] + dx0, b[3] + dy0]
        align = op.get("align", "left")
        # 竖排 / 旋转文字：沿用原 span 的书写方向，改字后不会突然横过来
        sdir = op.get("dir") or [1, 0]
        rot = 0
        try:
            dxs, dys = float(sdir[0]), float(sdir[1])
            if dys < -0.5:
                rot = 90          # 从下往上
            elif dxs < -0.5:
                rot = 180         # 从右往左
            elif dys > 0.5:
                rot = 270         # 从上往下
        except Exception:
            rot = 0
        vertical = rot in (90, 270)

        # 用真实字形测宽，超出版心时自动折行，避免文字被页面裁掉
        fobj = get_font_obj(fontfile, alias)

        if vertical:
            limit = max(page.rect.height - baseline - 16, size * 4)
        else:
            limit = max(page.rect.width - x - 16, size * 4)
        lines: list[str] = []
        for raw in text.split("\n"):
            if fobj and raw:
                lines.extend(_wrap_text(fobj, raw, size, limit))
            else:
                lines.append(raw)
        for i, line in enumerate(lines):
            if not line:
                continue
            # 多行：水平向右排版时往下错行；rotate=90 往上长；rotate=270 往下长；180 往左长
            if rot == 90:
                px, py = x, baseline - i * lh
            elif rot == 180:
                px, py = x - i * lh, baseline
            elif rot == 270:
                px, py = x, baseline + i * lh
            else:
                px, py = x, baseline + i * lh
            dx = 0.0
            # 水平文字的对齐仍按行宽微调；竖向文字本身没有「行宽居中」的概念，不做水平微调
            if not vertical and align in ("center", "right"):
                try:
                    if fobj is not None:
                        w = fobj.text_length(line, fontsize=size)
                    else:
                        w = pymupdf.get_text_length(line, fontname=alias, fontsize=size)
                except Exception:
                    w = len(line) * size * 0.6
                if align == "center":
                    dx = (bbox[0] + bbox[2]) / 2.0 - w / 2.0 - x
                else:
                    dx = bbox[2] - w - x
            try:
                page.insert_text(
                    (px + dx, py), line,
                    fontsize=size, fontname=alias, fontfile=fontfile,
                    color=color, render_mode=0, rotate=rot,
                )
            except Exception:
                # 字体异常时退回内置 CJK / Helvetica，保证不丢内容
                alias2, _ = ("china-s", None) if _has_cjk(line) else ("helv", None)
                page.insert_text((px + dx, py), line, fontsize=size, fontname=alias2,
                                 color=color, rotate=rot)

    def _write_image(self, page: pymupdf.Page, op: dict) -> None:
        import base64
        data = op["data"]
        if "," in data and data.strip().startswith("data:"):
            data = data.split(",", 1)[1]
        raw = base64.b64decode(data)
        # 严格贴合「用户指定的矩形」：前端选框就是按这个 rect 画的，
        # 若启用 keep_proportion，图案会在框内居中缩小、与选框/拖动手柄错位。
        page.insert_image(pymupdf.Rect(op["rect"]), stream=raw, keep_proportion=False)

    # -- 渲染 ---------------------------------------------------------
    def render(self, page_index: int, dpi: int = 110) -> bytes:
        key = (page_index, dpi, self.version, len(self.ops))
        cached = self._render_cache.get(key)
        if cached is not None:
            return cached

        doc = self.build()
        page = doc[page_index]
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        data = pix.tobytes("png")

        self._render_cache[key] = data
        if len(self._render_cache) > 400:
            self._render_cache.clear()
            self._render_cache[key] = data
        return data

    def export(self, out_path: str) -> str:
        with self.lock:
            # 导出必须用独立副本：subset_fonts 会改写文档结构，
            # 复用渲染缓存会让后续预览出现缺字。
            doc = self._replay()
            # 关键：insert_text 会完整嵌入字体（中文字体可达 10~20MB），
            # 不做子集化会让一个 150KB 的文件膨胀到 10MB。
            try:
                doc.subset_fonts(fallback=False)
            except Exception:
                try:
                    doc.subset_fonts()
                except Exception:
                    pass
            doc.save(out_path, garbage=4, deflate=True, clean=True)
            doc.close()
        return out_path

    def close(self) -> None:
        self._drop_built()
        try:
            self._doc.close()
        except Exception:
            pass


# ---------------------------------------------------------------- 会话管理


class Engine:
    def __init__(self):
        self.sessions: dict[str, DocSession] = {}
        self._lock = threading.Lock()
        self._counter = 0

    def open(self, path: str, orig_dir: str | None = None) -> DocSession:
        path = os.path.abspath(path)
        if not os.path.exists(path):
            raise FileNotFoundError(path)
        with self._lock:
            for s in self.sessions.values():
                if s.src == path:
                    if orig_dir and not s.orig_dir:
                        s.orig_dir = orig_dir
                    return s
            self._counter += 1
            doc_id = f"d{self._counter}_{int(time.time())}"
            sess = DocSession(path, doc_id, orig_dir)
            self.sessions[doc_id] = sess
            return sess

    def get(self, doc_id: str) -> DocSession:
        sess = self.sessions.get(doc_id)
        if sess is None:
            raise KeyError("文档会话已失效，请重新打开")
        return sess

    def drop(self, doc_id: str) -> None:
        sess = self.sessions.pop(doc_id, None)
        if sess:
            sess.close()
