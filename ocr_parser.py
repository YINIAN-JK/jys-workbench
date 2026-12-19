# -*- coding: utf-8 -*-
"""圆弧下单自动解析：文本规格 / Excel 表格 / 图纸表格截图（OCR）。

统一输出结构：
{
    "terminal": "识别到的终端（可为空）",
    "items": [
        {"name": "圆弧板", "type": "圆弧板", "h": 1570, "face_w": 70, "depth": 320,
         "r": 50, "qty": 1, "double_r": False, "flush": False, "edge_band": False, "reinforce": False}
    ],
    "source": "text|xlsx|image",
}
"""
import base64
import math
import os
import re
import tempfile
from pathlib import Path

_R_RE = re.compile(r"(双)?\s*(?:R|r|半径)\s*[:：]?\s*(\d+(?:\.\d+)?)")
_R_TOKEN_RE = re.compile(r"(双)?\s*(?:R|r|半径)\s*[:：]?\s*(\d+(?:\.\d+)?)")
# 2000*80*600*R50 / 2000x80x600x双R50 / 2000×80×600×R 50
_SPEC_RE = re.compile(
    r"(\d+(?:\.\d+)?)\s*[*xX×＊✕]\s*(\d+(?:\.\d+)?)\s*[*xX×＊✕]\s*(\d+(?:\.\d+)?)\s*[*xX×＊✕]\s*"
    r"(双)?\s*(?:R|r|半径)\s*[:：]?\s*(\d+(?:\.\d+)?)"
)
_TERMINAL_RE = re.compile(r"(?:终端地址|终端|工地|收货地址)\s*[:：]\s*([^\r\n\t]+)")
_NUM_RE = re.compile(r"^-?\d+(?:\.\d+)?$")


def _num(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        f = float(v)
    else:
        s = str(v).strip().replace(",", "").replace("，", "")
        if not s:
            return None
        m = re.search(r"-?\d+(?:\.\d+)?", s)
        if not m:
            return None
        f = float(m.group(0))
    if not math.isfinite(f):
        return None
    return int(f) if abs(f - round(f)) < 1e-9 else round(f, 3)


def _new_item(h, w, d, r, qty=1, double_r=False, name="圆弧板", itype="圆弧板", color="0"):
    if h is None or h <= 0 or w is None or w <= 0 or d is None or d <= 0 or r is None or r <= 0:
        return None
    q = int(qty) if qty and qty > 0 else 1
    color_txt = str(color).strip() if color is not None else ""
    return {
        "name": name or "圆弧板",
        "type": itype or "圆弧板",
        "color": color_txt or "0",
        "h": _num(h),
        "face_w": _num(w),
        "depth": _num(d),
        "r": _num(r),
        "qty": q,
        "double_r": bool(double_r),
        "flush": False,
        "edge_band": False,
        "reinforce": False,
    }


def _extract_terminal(text):
    m = _TERMINAL_RE.search(text or "")
    if not m:
        return ""
    return m.group(1).strip().strip("：:;；,，")


def _qty_from_segment(seg):
    """从规格后的尾段识别数量：=2 / *2 / x2 / ×2 / 2件 / (2) / 数量2。无则 1。"""
    s = (seg or "").strip()
    if not s:
        return 1
    # 只取到第一个明显分隔说明文字前的片段（保留 = * x × 括号 数字 单位）
    m = re.match(
        r"^\s*(?:[=＝]\s*|(?:[×xX*＊✕])\s*|(?:数量|件数|qty)\s*[:：=]?\s*)?(\d{1,4})\s*(?:件|个|块|张|套|片|条)?",
        s, re.I,
    )
    if not m:
        m2 = re.match(r"^\s*[（(]\s*(\d{1,4})\s*(?:件|个|块|张|套|片|条)?\s*[)）]", s)
        if not m2:
            return 1
        m = m2
    qv = int(m.group(1))
    # 纯尾随数字（如 “R50 2”）容易与备注数字冲突，必须带前缀符号或单位才认
    has_marker = bool(re.match(r"^\s*(?:[=＝×xX*＊✕]|数量|件数|qty|[（(])", s, re.I)) or bool(re.match(r"^\s*\d{1,4}\s*(?:件|个|块|张|套|片|条)", s))
    if not has_marker:
        return 1
    if 1 <= qv <= 9999:
        return qv
    return 1


def _qty_before(prefix):
    """规格前的数量：2件 2000*80*600*R50 / 2个 / 数量：2。"""
    s = (prefix or "").strip()
    if not s:
        return 1
    m = re.search(r"(\d{1,4})\s*(?:件|个|块|张|套|片|条)\s*$", s)
    if not m:
        m = re.search(r"(?:数量|件数|qty)\s*[:：=]?\s*(\d{1,4})\s*$", s, re.I)
    if m:
        qv = int(m.group(1))
        if 1 <= qv <= 9999:
            return qv
    return 1


def _parse_spec_line(raw):
    """解析一行内的所有 高*宽*深*R 规格（可带数量），返回 item 列表。"""
    matches = list(_SPEC_RE.finditer(raw))
    out = []
    for i, m in enumerate(matches):
        h, w, d, dbl, r = m.groups()
        seg_end = matches[i + 1].start() if i + 1 < len(matches) else len(raw)
        seg = raw[m.end(): seg_end]
        prefix_start = matches[i - 1].end() if i > 0 else 0
        prefix = raw[prefix_start: m.start()]
        qty = _qty_from_segment(seg)
        if qty == 1:
            qty = _qty_before(prefix)
        it = _new_item(_num(h), _num(w), _num(d), _num(r), qty, bool(dbl))
        if it:
            out.append(it)
    return out


def _parse_line(line, items):
    """解析单行：支持 2000*80*600*R50，也支持 高 宽 深 R 分列的表格行。"""
    raw = line.strip()
    if not raw:
        return
    # 1) 标准星号规格（一行可出现多条，支持 =2 / x2 / 2件 数量）
    found = _parse_spec_line(raw)
    if found:
        items.extend(found)
        return

    # 2) 分列文本：先找 R
    if not re.search(r"(?:R|r|半径)\s*[:：]?\s*\d", raw):
        return
    # 排除明显表头/备注行（包含汉字但没有足够数字）
    rmatch = _R_TOKEN_RE.search(raw)
    if not rmatch:
        return
    rval = _num(rmatch.group(2))
    double_r = bool(rmatch.group(1))
    if rval is None or rval <= 0:
        return
    before, after = [], []
    left_raw = raw[: rmatch.start()]
    right_raw = raw[rmatch.end():]
    for part, bucket in ((left_raw, before), (right_raw, after)):
        for t in re.split(r"\t+|[,，、|｜]+|\s+", part.strip()):
            t = t.strip()
            if not t:
                continue
            v = None
            if _NUM_RE.match(t):
                v = float(t)
            else:
                mt = re.match(
                    r"^(?:正面宽|高度|宽度|深度|高|宽|深|厚)\s*[:：]?\s*(\d+(?:\.\d+)?)\s*(?:mm|MM|毫米)?$", t
                )
                if mt:
                    v = float(mt.group(1))
            if v is not None:
                bucket.append(v)
    # 数量列、序号列干扰：优先取 R 前的最后 3 个数字，其次用 R 后的补齐；再取前 3 个
    if len(before) >= 3:
        nums = before[-3:] + after
    else:
        nums = before + after
    if len(nums) < 3:
        return
    h, w, d = nums[0], nums[1], nums[2]
    # 若序号列在最后且长度>3 已被 before[-3:] 规避；
    # qty 可通过行尾“x2 / *2 / 2件”粗识别（默认 1）
    qty = 1
    mq = re.search(r"(?:[×xX*]\s*(\d+)\s*(?:件|个|块|张)?|(\d+)\s*(?:件|个|块|张))\s*$", raw[rmatch.end():])
    if mq:
        qv = mq.group(1) or mq.group(2)
        if qv and 1 <= int(qv) <= 999:
            qty = int(qv)
    it = _new_item(h, w, d, rval, qty, double_r)
    if it:
        items.append(it)


def parse_text(text):
    text = (text or "").replace("\r\n", "\n").replace("\r", "\n")
    terminal = _extract_terminal(text)
    items = []
    for line in text.split("\n"):
        # 先尝试整行多条星号规格（含数量后缀）
        if _SPEC_RE.search(line):
            items.extend(_parse_spec_line(line))
            continue
        # 表格行里可能同时有表头文字与数字，跳过纯表头
        if re.search(r"高|宽|深|半径", line) and not re.search(r"(?:R|r|半径)\s*[:：]?\s*\d", line):
            continue
        _parse_line(line, items)
    return {"terminal": terminal, "items": items, "source": "text"}


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------
def parse_xlsx(path):
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    terminal = ""
    items = []
    try:
        for ws in wb.worksheets:
            rows = []
            for i, row in enumerate(ws.iter_rows(values_only=True)):
                rows.append(["" if v is None else str(v).strip() for v in row[:20]])
                if i >= 400:
                    break
            # 终端
            for r in rows[:12]:
                joined = " ".join(x for x in r if x)
                tm = _TERMINAL_RE.search(joined)
                if tm:
                    terminal = tm.group(1).strip()
                    break
            # 表头定位
            header_idx = None
            col_map = {}
            for i, r in enumerate(rows[:20]):
                cells = [c.replace(" ", "") for c in r]
                has_h = any(c in ("高", "高度", "高(mm)", "高度(mm)") or c.startswith("高(") or c.startswith("高度") for c in cells)
                has_r = any(c.startswith("R") or c in ("半径", "R值", "圆弧半径") or "半径" in c for c in cells)
                has_dim = any(("深" in c or "宽" in c) for c in cells)
                # 或者单列规格
                spec_col = None
                for j, c in enumerate(cells):
                    if re.search(r"高.*宽.*深", c) or re.search(r"高.*宽.*R", c) or "规格" in c:
                        spec_col = j
                if spec_col is not None:
                    header_idx = i
                    col_map = {"spec": spec_col}
                    break
                if has_h and has_r and has_dim:
                    header_idx = i
                    for j, c in enumerate(cells):
                        if c in ("高", "高度") or c.startswith("高"):
                            col_map.setdefault("h", j)
                        elif c in ("宽", "宽度", "正面宽", "面宽") or c.startswith("宽") or "正面宽" in c:
                            col_map.setdefault("w", j)
                        elif c in ("深", "深度") or c.startswith("深") or "深度" in c:
                            col_map.setdefault("d", j)
                        elif c.startswith("R") or c in ("半径", "R值", "圆弧半径") or "半径" in c:
                            col_map.setdefault("r", j)
                        elif "数量" in c or c in ("件数", "数"):
                            col_map.setdefault("qty", j)
                        elif "颜色" in c or c in ("色号", "花色"):
                            col_map.setdefault("color", j)
                        elif "品名" in c or "名称" in c:
                            col_map.setdefault("name", j)
                        elif "备注" in c:
                            col_map.setdefault("note", j)
                    break
            if header_idx is None:
                # 无表头：把整表文本拼起来用文本规则解析
                txt = "\n".join(" ".join(x for x in r if x) for r in rows)
                res = parse_text(txt)
                items.extend(res["items"])
                terminal = terminal or res["terminal"]
                if items:
                    break
                continue

            if "spec" in col_map and "h" not in col_map:
                color_col = col_map.get("color")
                for r in rows[header_idx + 1:]:
                    if col_map["spec"] >= len(r):
                        continue
                    found = []
                    _parse_line(r[col_map["spec"]], found)
                    if not found:
                        continue
                    color = ""
                    if color_col is not None and color_col < len(r):
                        color = str(r[color_col]).strip()
                    for it in found:
                        it["color"] = color or "0"
                    items.extend(found)
            else:
                for r in rows[header_idx + 1:]:
                    def cell(k):
                        j = col_map.get(k)
                        return r[j] if j is not None and j < len(r) else ""
                    h, w, d = _num(cell("h")), _num(cell("w")), _num(cell("d"))
                    rcell = str(cell("r"))
                    if not rcell and h is None:
                        # 可能该行是单列规格文本
                        for c in r:
                            if re.search(r"[*xX×]", c) and re.search(r"R\d", c, re.I):
                                _parse_line(c, items)
                        continue
                    rm = re.search(r"(\d+(?:\.\d+)?)", rcell)
                    rv = _num(rm.group(1)) if rm else None
                    dbl = "双" in rcell or ("双" in str(cell("name")))
                    qty = _num(cell("qty")) or 1
                    color = str(cell("color") or "0").strip() or "0"
                    note = str(cell("note"))
                    if "双" in note:
                        dbl = True
                    it = _new_item(h, w, d, rv, qty, dbl, cell("name") or "圆弧板", color=color)
                    if it:
                        items.append(it)
            if items:
                break
    finally:
        wb.close()
    return {"terminal": terminal, "items": items, "source": "xlsx"}


# ---------------------------------------------------------------------------
# 图片 OCR
# ---------------------------------------------------------------------------
_OCR = None
_OCR_INIT_ERROR = ""


def _get_ocr():
    global _OCR, _OCR_INIT_ERROR
    if _OCR is None and not _OCR_INIT_ERROR:
        try:
            from rapidocr_onnxruntime import RapidOCR

            _OCR = RapidOCR()
        except Exception as e:  # pragma: no cover
            _OCR_INIT_ERROR = f"OCR 引擎不可用：{e}"
    return _OCR


def _cluster_rows(entries):
    """按 y 坐标把 OCR 文本块聚成表格行。"""
    if not entries:
        return []
    hs = sorted(e["h"] for e in entries)
    med_h = hs[len(hs) // 2] or 16
    tol = max(8.0, med_h * 0.55)
    entries = sorted(entries, key=lambda e: e["yc"])
    rows = []
    for e in entries:
        placed = False
        for row in rows:
            if abs(e["yc"] - row["yc"]) <= tol:
                row["cells"].append(e)
                row["yc"] = sum(c["yc"] for c in row["cells"]) / len(row["cells"])
                placed = True
                break
        if not placed:
            rows.append({"yc": e["yc"], "cells": [e]})
    for row in rows:
        row["cells"].sort(key=lambda c: c["x0"])
    rows.sort(key=lambda r: r["yc"])
    return rows


def parse_image(path):
    ocr = _get_ocr()
    if ocr is None:
        raise RuntimeError(_OCR_INIT_ERROR or "OCR 引擎不可用")
    res, _ = ocr(str(path))
    if not res:
        return {"terminal": "", "items": [], "source": "image"}
    entries = []
    for box, text, score in res:
        text = (text or "").strip()
        if not text:
            continue
        xs = [float(p[0]) for p in box]
        ys = [float(p[1]) for p in box]
        entries.append({
            "text": text,
            "x0": min(xs), "x1": max(xs),
            "xc": (min(xs) + max(xs)) / 2.0,
            "yc": (min(ys) + max(ys)) / 2.0,
            "h": max(ys) - min(ys),
        })
    rows = _cluster_rows(entries)

    terminal = ""
    items = []
    col_centers = None  # {"h": xc, "w": xc, "d": xc, "r": xc, "qty": xc, "name": xc}

    def classify(cell_text):
        t = cell_text.replace(" ", "")
        if t in ("高", "高度", "高mm", "高度mm") or t.startswith("高"):
            return "h"
        if t in ("宽", "宽度", "正面宽", "面宽") or t.startswith("宽"):
            return "w"
        if t in ("深", "深度") or t.startswith("深"):
            return "d"
        if (t.upper().startswith("R") or t in ("半径", "R值")) and not re.search(r"\d", t):
            return "r"
        if "半径" in t and not re.search(r"\d", t):
            return "r"
        if t in ("数量", "件数", "数") or t.startswith("数量"):
            return "qty"
        if t.startswith("品名") or t.startswith("名称"):
            return "name"
        if t in ("颜色", "色号", "花色", "颜色编号") or t.startswith("颜色"):
            return "color"
        if t in ("面积", "展开面积") or t.startswith("面积"):
            return "area"
        return None

    for row in rows:
        texts = [c["text"] for c in row["cells"]]
        joined = " ".join(texts)
        # 终端行
        if re.search(r"终端|工地|收货地址", joined) and not re.search(r"高|宽", joined):
            m = _TERMINAL_RE.search(joined)
            if m:
                terminal = m.group(1)
            elif "：" in joined or ":" in joined:
                terminal = re.split(r"[：:]", joined, maxsplit=1)[1].strip()
            continue
        # 表头行：识别列位置
        cols = {}
        for c in row["cells"]:
            k = classify(c["text"])
            if k and k not in cols:
                cols[k] = c["xc"]
        if cols and (("h" in cols and ("w" in cols or "d" in cols)) or "r" in cols):
            # 表头行通常无长数字；但若包含数据（如“高 1570”）则继续当数据行处理
            if len(re.findall(r"\d{2,}", joined)) == 0:
                col_centers = cols
                continue
        if col_centers and all(k in col_centers for k in ("h", "w", "d")) and ("r" in col_centers or "area" in col_centers):
            mapped = {"h": None, "w": None, "d": None, "r": None, "qty": None, "name": None, "area": None, "color": None}
            # 以表头 x 中心就近分列（列距取相邻列中心最小间距的一半为容差，否则按最近列）
            keys = list(col_centers.keys())
            for c in row["cells"]:
                best = min(keys, key=lambda k: abs(col_centers[k] - c["xc"]))
                cur = mapped.get(best)
                if cur is None or (best in ("h", "w", "d", "r", "qty") and not re.search(r"\d", str(cur))):
                    mapped[best] = c["text"]
                elif c["xc"] > 0 and cur:
                    mapped[best] = cur + " " + c["text"]
            rcell = str(mapped.get("r") or "")
            # 有些表格把 R 值写在「面积」列（如 r30 / 双R50）；数字面积则忽略
            if not re.search(r"[Rr双]", rcell):
                area_txt = str(mapped.get("area") or "")
                if re.search(r"[Rr双]", area_txt):
                    rcell = area_txt
            rm = re.search(r"(\d+(?:\.\d+)?)", rcell)
            rv = _num(rm.group(1)) if rm else None
            dbl = "双" in rcell
            color_txt = str(mapped.get("color") or "").strip()
            hh, ww, dd = _num(mapped.get("h")), _num(mapped.get("w")), _num(mapped.get("d"))
            # 颜色文本被 OCR 拆成多行（如 杰家-SPD- / 517）：续行补到上一条明细
            if color_txt and hh is None and ww is None and dd is None and not rcell and items:
                prev = items[-1].get("color") or ""
                prev = "" if prev == "0" else prev
                items[-1]["color"] = (prev + color_txt).strip() or "0"
                continue
            it = _new_item(hh, ww, dd, rv, _num(mapped.get("qty")) or 1, dbl,
                           mapped.get("name") or "圆弧板", color=color_txt or "0")
            if it:
                items.append(it)
                continue
        # 无表头/兜底：按行拼接用文本规则
        line = "\t".join(texts)
        _parse_line(line, items)

    # 兜底：整页 OCR 文本按文本规则再试一次（例如纯文字清单）
    if not items:
        full = "\n".join("\t".join(c["text"] for c in row["cells"]) for row in rows)
        res2 = parse_text(full)
        items = res2["items"]
        terminal = terminal or res2["terminal"]

    return {"terminal": terminal.strip(), "items": items, "source": "image"}


# ---------------------------------------------------------------------------
# 统一入口
# ---------------------------------------------------------------------------
def parse_upload(filename, data_bytes):
    ext = Path(filename or "").suffix.lower()
    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff", ".gif"):
        fd, tmp = tempfile.mkstemp(suffix=ext)
        try:
            with os.fdopen(fd, "wb") as f:
                f.write(data_bytes)
            return parse_image(tmp)
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass
    if ext in (".xlsx", ".xlsm"):
        fd, tmp = tempfile.mkstemp(suffix=ext)
        try:
            with os.fdopen(fd, "wb") as f:
                f.write(data_bytes)
            return parse_xlsx(tmp)
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass
    if ext in (".txt", ".csv", ".tsv", ".md", ".text"):
        text = ""
        for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
            try:
                text = data_bytes.decode(enc)
                break
            except Exception:
                continue
        return parse_text(text)
    if ext == ".xls":
        raise ValueError("暂不支持旧版 .xls，请另存为 .xlsx 或截图上传")
    raise ValueError("暂不支持该文件类型（支持图片 png/jpg、Excel .xlsx、文本 .txt/.csv）")


def _decode_b64(b64):
    raw = (b64 or "").strip()
    if "," in raw and raw.startswith("data:"):
        raw = raw.split(",", 1)[1]
    try:
        data = base64.b64decode(raw)
    except Exception:
        raise ValueError("文件内容解码失败")
    if not data:
        raise ValueError("文件为空")
    if len(data) > 20 * 1024 * 1024:
        raise ValueError("文件超过 20MB，请压缩后重试")
    return data


def parse_upload_base64(filename, b64):
    return parse_upload(filename, _decode_b64(b64))


def extract_table_text(filename, data_bytes):
    """提取表格/图片里的原始文字（按行、单元格以制表符分隔），供大模型理解任意列顺序。"""
    ext = Path(filename or "").suffix.lower()
    if ext in (".png", ".jpg", ".jpeg", ".bmp", ".webp", ".tif", ".tiff", ".gif"):
        fd, tmp = tempfile.mkstemp(suffix=ext)
        try:
            with os.fdopen(fd, "wb") as f:
                f.write(data_bytes)
            ocr = _get_ocr()
            if ocr is None:
                raise RuntimeError(_OCR_INIT_ERROR or "OCR 引擎不可用")
            res, _ = ocr(tmp)
            if not res:
                return ""
            entries = []
            for box, text, score in res:
                text = (text or "").strip()
                if not text:
                    continue
                xs = [float(p[0]) for p in box]
                ys = [float(p[1]) for p in box]
                entries.append({
                    "text": text, "x0": min(xs), "x1": max(xs),
                    "xc": (min(xs) + max(xs)) / 2.0, "yc": (min(ys) + max(ys)) / 2.0,
                    "h": max(ys) - min(ys),
                })
            rows = _cluster_rows(entries)
            return "\n".join("\t".join(c["text"] for c in row["cells"]) for row in rows)
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        fd, tmp = tempfile.mkstemp(suffix=ext)
        try:
            with os.fdopen(fd, "wb") as f:
                f.write(data_bytes)
            wb = openpyxl.load_workbook(tmp, data_only=True, read_only=True)
            try:
                lines = []
                for ws in wb.worksheets[:2]:
                    for i, row in enumerate(ws.iter_rows(values_only=True)):
                        if i >= 300:
                            break
                        cells = ["" if v is None else str(v).strip() for v in row[:30]]
                        if any(cells):
                            lines.append("\t".join(cells))
                return "\n".join(lines)
            finally:
                wb.close()
        finally:
            try:
                os.remove(tmp)
            except Exception:
                pass
    if ext in (".txt", ".csv", ".tsv", ".md", ".text"):
        for enc in ("utf-8-sig", "utf-8", "gb18030", "gbk"):
            try:
                return data_bytes.decode(enc)
            except Exception:
                continue
        return ""
    if ext == ".xls":
        raise ValueError("暂不支持旧版 .xls，请另存为 .xlsx 或截图上传")
    raise ValueError("暂不支持该文件类型（支持图片 png/jpg、Excel .xlsx、文本 .txt/.csv）")


def extract_table_base64(filename, b64):
    return extract_table_text(filename, _decode_b64(b64))
