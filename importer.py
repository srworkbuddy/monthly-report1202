#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""智慧零售交付月报看板 · PPT 导入器

用法：python3 importer.py <新版pptx路径>
（正常由 server.py 的 /api/import 调用，也可命令行单独执行）

设计原则（模板固化）：
- 只更新：表格单元格文字(t)、文字颜色(segs/c/b)、说明文字(text)及其富文本(rich)
- 永不更新：行列结构、合并(rs/cs)、单元格底色(bg)、全部渲染格式（深蓝表头/明细列/卡片等）
- 页码映射与 data.js 表格的对应关系固化（与原构建脚本一致）；
  行匹配 = 源表行池按整行指纹去重（自动消除拼接源的重复表头）后按位置对齐
- 导入前自动备份 data.js
"""
import difflib
import json
import os
import re
import shutil
import sys
import zipfile
from datetime import datetime

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

BASE = os.path.dirname(os.path.abspath(__file__))
DATA_JS = os.path.join(BASE, "data.js")

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"

# ---------------------------------------------------------------- 基础工具

def norm(s):
    """归一化：全角→半角、去所有空白，用于比对/指纹"""
    if not s:
        return ""
    out = []
    for ch in s:
        o = ord(ch)
        if 0xFF01 <= o <= 0xFF5E:
            ch = chr(o - 0xFEE0)
        elif ch in "（":
            ch = "("
        elif ch in "）":
            ch = ")"
        out.append(ch)
    return re.sub(r"\s+", "", "".join(out))


def load_theme_resolver(pptx_path):
    """从 pptx 包内 theme*.xml 解析主题色（schemeClr → RGB）"""
    themes = []
    try:
        zf = zipfile.ZipFile(pptx_path)
        for name in zf.namelist():
            if re.match(r"ppt/theme/theme\d+\.xml$", name):
                try:
                    themes.append(etree.fromstring(zf.read(name)))
                except Exception:
                    pass
        zf.close()
    except Exception:
        pass
    lookup = {}
    ns = {"a": A_NS}
    for tree in themes:
        cs = tree.find(".//a:clrScheme", ns)
        if cs is None:
            continue
        for child in cs:
            tag = etree.QName(child).localname.upper()
            if tag in lookup:
                continue
            srgb = child.find("a:srgbClr", ns)
            sysc = child.find("a:sysClr", ns)
            if srgb is not None:
                lookup[tag] = srgb.get("val")
            elif sysc is not None:
                lookup[tag] = sysc.get("lastClr")
    name_map = {"TX1": "DK1", "BG1": "LT1", "TX2": "DK2", "BG2": "LT2"}

    def resolve(name):
        n = name_map.get((name or "").upper(), (name or "").upper())
        return lookup.get(n)

    return resolve


# ---------------------------------------------------------------- PPT 解析

def run_style(r_el, resolve):
    """run 的颜色/加粗（兼容 srgbClr 与 schemeClr；b 兼容 "1" 与 "true" 两种写法）"""
    r_pr = r_el.find(qn("a:rPr"))
    b = r_pr is not None and r_pr.get("b") in ("1", "true")
    col = None
    if r_pr is not None:
        fill = r_pr.find(qn("a:solidFill"))
        if fill is not None:
            srgb = fill.find(qn("a:srgbClr"))
            if srgb is not None:
                col = srgb.get("val")
            else:
                scheme = fill.find(qn("a:schemeClr"))
                if scheme is not None:
                    col = resolve(scheme.get("val"))
    return col, b


def runs_from_paragraph(p_el, resolve, keep_space_runs):
    """单个 a:p → run 列表（a:br → \n 段）"""
    segs = []
    for child in p_el:
        if child.tag == qn("a:br"):
            segs.append({"t": "\n"})
        elif child.tag == qn("a:r"):
            t = "".join((x.text or "") for x in child.findall(qn("a:t")))
            if not t:
                continue
            if not keep_space_runs and not t.strip():
                continue  # 说明文字沿用 notes 提取口径：跳过纯空格 run
            col, b = run_style(child, resolve)
            segs.append({"t": t, "c": col, "b": b})
    return segs


def extract_txbody_segs(txbody, resolve, keep_space_runs):
    """txBody → run 级 segs（a:br 与段落断行 → \\n 段）。表格用 keep_space_runs=True"""
    segs = []
    if txbody is None:
        return segs
    for pi, p in enumerate(txbody.findall(qn("a:p"))):
        if pi > 0:
            segs.append({"t": "\n"})
        segs.extend(runs_from_paragraph(p, resolve, keep_space_runs))
    return segs


def parse_table_shape(shape, resolve):
    """表格 shape → {nrows, ncols, cells:{"r,c":{t,segs?}}}（跳过被合并覆盖格）"""
    tbl = shape.table
    trs = tbl._tbl.findall(qn("a:tr"))
    cells = {}
    nrows = len(trs)
    ncols = 0
    for ri, tr in enumerate(trs):
        tcs = tr.findall(qn("a:tc"))
        ncols = max(ncols, len(tcs))
        for ci, tc in enumerate(tcs):
            # 被合并覆盖的格子（hMerge/vMerge）不产出内容
            if tc.get("hMerge") == "1" or tc.get("vMerge") == "1":
                continue
            segs = extract_txbody_segs(tc.find(qn("a:txBody")), resolve, keep_space_runs=True)
            text = "".join(s["t"] for s in segs).strip()
            cell = {"t": text}
            if any((s.get("c") and s["c"] not in ("000000", "FFFFFF")) or s.get("b") for s in segs):
                cell["segs"] = segs
            cells["%d,%d" % (ri, ci)] = cell
    return {"nrows": nrows, "ncols": ncols, "cells": cells}


def parse_pptx(path):
    """解析 pptx → {slides, tables:{页:[表]}, shapes:{页:[[para runs]..]}}（页码 1 起）"""
    resolve = load_theme_resolver(path)
    prs = Presentation(path)
    tables, shapes = {}, {}
    for idx, slide in enumerate(prs.slides, start=1):
        # 表格
        page_tables = []
        for shp in slide.shapes:
            if shp.has_table:
                page_tables.append(parse_table_shape(shp, resolve))
        if page_tables:
            tables[str(idx)] = page_tables
        # 非表格文本框（含组合内）：逐形状收集段落 runs（保留形状归属，防跨形状/跨页误配）
        page_shapes = []
        root = slide._element
        PP_SP = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
        for sp in root.iter(PP_SP + "sp"):
            txbody = sp.find(".//" + PP_SP + "txBody")
            if txbody is None:
                txbody = sp.find(".//" + qn("a:txBody"))
            if txbody is None:
                continue
            sp_paras = []
            for p in txbody.findall(qn("a:p")):
                runs = runs_from_paragraph(p, resolve, keep_space_runs=False)
                if not runs:
                    continue
                # 拆软换行（a:br 元素与 run 文本内嵌 \n 两种形态），与看板说明行结构对齐
                cur = []
                for r in runs:
                    parts = str(r["t"]).split("\n")
                    for j, part in enumerate(parts):
                        if j > 0 and cur:
                            sp_paras.append(cur)
                            cur = []
                        if part:
                            rr = dict(r)
                            rr["t"] = part
                            cur.append(rr)
                if cur:
                    sp_paras.append(cur)
            if sp_paras:
                page_shapes.append(sp_paras)
        if page_shapes:
            shapes[str(idx)] = page_shapes
    return {"slides": len(prs.slides), "tables": tables, "shapes": shapes}


# ---------------------------------------------------------------- 页码映射（与原构建脚本一致，已全量维度校验）

def build_page_map(data):
    """返回 [(看板表路径, 表对象, 源[(页,表idx,起始行,结束行None=末尾)..]), ...]
    拼接表用显式行区间固化拼接结构（麦当劳=T26全表+T27第4行起；迅销=T31全表+T32第5行起）"""
    def R(pl):
        if not isinstance(pl, list):
            pl = [pl]
        return [(p, i, 0, None) for (p, i) in pl]
    mp = []
    t1 = data["tabs"][0]
    T1 = [[(4, 0)], [(5, 0), (5, 1)], [(6, 0)], [(7, 0)], [(8, 0), (9, 0)]]
    for si, sub in enumerate(t1["subs"]):
        idx = 0
        for bi, b in enumerate(sub["blocks"]):
            if b.get("type") == "table" and idx < len(T1[si]):
                mp.append(("Tab1 · %s · 表%d" % (sub.get("name", ""), idx + 1), b["table"], R(T1[si][idx])))
                idx += 1
    t2 = data["tabs"][1]
    T2 = [[(11, 0), (12, 0), (13, 0)],
          [(14, 0), (15, 0), (16, 0), (17, 0), (18, 0), (19, 0), (20, 0)],
          [(21, 0), (22, 0), (23, 0), (24, 0)]]
    for si, sub in enumerate(t2["subs"]):
        idx = 0
        for bi, b in enumerate(sub["blocks"]):
            if b.get("type") == "table" and idx < len(T2[si]):
                mp.append(("Tab2 · %s · 表%d" % (sub.get("name", ""), idx + 1), b["table"], R(T2[si][idx])))
                idx += 1
    t3 = data["tabs"][2]
    CM = {"c1": [(26, 0, 0, None), (27, 0, 4, None)],
          "c5": [(31, 0, 0, None), (32, 0, 5, None)],
          "c2": [(28, 0, 0, None)], "c3": [(29, 0, 0, None)], "c4": [(30, 0, 0, None)],
          "c6": [(33, 0, 0, None)], "c7": [(34, 0, 0, None)]}
    for g in t3["groups"]:
        for c in g["customers"]:
            name = c.get("name", c.get("id", ""))
            mp.append(("Tab3 · %s" % name, c["tables"][0]["table"], CM.get(c["id"], [])))
    t4 = data["tabs"][3]
    for i, item in enumerate(t4["subs"][1]["blocks"][0]["list"]):
        mp.append(("Tab4 · 合规明细%d" % (i + 1), item["table"], [(37 + i, 0, 0, None)]))
    # 2026-11-30 应用户要求删除 t4s3/t4s4/t4s5（无合同超期项目/分包卡点风险管控/分包合规管控明细）
    # 对应 PPT 第 44~47 页的表格映射一并移除：重新导入 PPT 时这些页自动跳过，已删小节不会复活
    return mp


# ---------------------------------------------------------------- 表格合并

def row_of_cells(table_cells, r, ncols):
    """取第 r 行：{列号: cell}"""
    row = {}
    for c in range(ncols):
        cell = table_cells.get("%d,%d" % (r, c))
        if cell is not None:
            row[c] = cell
    return row


def row_fingerprint(row, ncols):
    return "".join(norm((row.get(c) or {}).get("t", "")) for c in range(ncols))


def colored_signature_from_runs(runs):
    """视觉签名：有色或加粗的片段（相邻同色同粗合并）——颜色与加粗均参与比较，确保PPT加粗同步"""
    sig = []
    for s in runs:
        c = s.get("c")
        col = c if (c and c not in ("000000", "FFFFFF")) else None
        bold = bool(s.get("b"))
        if col is None and not bold:
            continue
        if sig and sig[-1][1] == col and sig[-1][2] == bold:
            sig[-1][0] += s["t"]
        else:
            sig.append([s["t"], col, bold])
    return [[t, c, b] for t, c, b in sig]


def cell_color_signature(cell):
    """看板单元格的颜色签名（语义比较，格式无关）"""
    if "segs" in cell:
        return colored_signature_from_runs(cell["segs"])
    c = cell.get("c")
    if c and c not in ("000000", "FFFFFF"):
        return [[cell.get("t", ""), c]]
    return []


def apply_new_cell_state(cell, new_cell):
    """把新 PPT 单元格的文字+颜色写进看板单元格；保留 bg/rs/cs/b 等一切模板字段"""
    cell["t"] = new_cell["t"]
    for k in ("segs", "c"):
        if k in cell:
            del cell[k]
    if new_cell.get("segs"):
        cell["segs"] = new_cell["segs"]


def merge_table(dash_table, src_ranges, parsed_tables, label, report):
    """一个看板表 ← 源表行区间拼接 → 按位置逐格更新（行区间固化拼接结构，无去重依赖）"""
    warnings = []
    ncols = dash_table["ncols"]
    pool = []
    missing = False
    for (p, tidx, r0, r1) in src_ranges:
        pt = parsed_tables.get(str(p), [])
        if tidx >= len(pt):
            missing = True
            break
        st = pt[tidx]
        end = st["nrows"] if r1 is None else min(r1, st["nrows"])
        for r in range(r0, max(r0, end)):
            pool.append(row_of_cells(st["cells"], r, st["ncols"]))
    if missing:
        report.append({"name": label, "textChanges": 0, "colorChanges": 0, "updated": False,
                       "warning": "新PPT缺少对应页码的表格，本表未更新"})
        return
    # 行对齐：按位置
    n = dash_table["nrows"]
    row_map = {}
    for r in range(n):
        if r < len(pool):
            row_map[r] = pool[r]
    if len(pool) > n:
        warnings.append("新PPT多出 %d 行未导入（模板固化不自动加行），请人工确认" % (len(pool) - n))
    # 对齐质量校验：整表平均行相似度过低 → 判定错位，放弃更新
    ratios = []
    for r, nrow in row_map.items():
        d_fp = "".join(norm((dash_table["cells"].get("%d,%d" % (r, c)) or {}).get("t", "")) for c in range(ncols))
        n_fp = row_fingerprint(nrow, ncols)
        if d_fp or n_fp:
            ratios.append(difflib.SequenceMatcher(None, d_fp, n_fp).ratio())
    avg = sum(ratios) / len(ratios) if ratios else 1.0
    if avg < 0.45:
        report.append({"name": label, "textChanges": 0, "colorChanges": 0, "updated": False,
                       "warning": "行对齐校验未通过（相似度 %.2f），疑似新版PPT结构调整，本表未更新，请人工核对" % avg})
        return
    # 逐格更新
    text_n = color_n = 0
    for key, cell in dash_table["cells"].items():
        r, c = (int(x) for x in key.split(","))
        nrow = row_map.get(r)
        if nrow is None:
            continue
        new_cell = nrow.get(c)
        if new_cell is None:
            continue
        text_changed = norm(new_cell["t"]) != norm(cell.get("t", ""))
        new_sig = colored_signature_from_runs(new_cell["segs"]) if new_cell.get("segs") else []
        color_changed = cell_color_signature(cell) != new_sig
        if text_changed or color_changed:
            apply_new_cell_state(cell, new_cell)
            if text_changed:
                text_n += 1
            if color_changed:
                color_n += 1
    entry = {"name": label, "textChanges": text_n, "colorChanges": color_n, "updated": True}
    if n > len(pool):
        entry["keptRows"] = n - len(pool)
        warnings.append("看板独有 %d 行已保留（新PPT无对应行）" % (n - len(pool)))
    if warnings:
        entry["warning"] = "；".join(warnings)
    report.append(entry)


# ---------------------------------------------------------------- 说明文字合并

def para_text(runs):
    return "".join(r["t"] for r in runs)


def para_has_color(runs):
    """有视觉标注（有色 **或有加粗**）——note 富文本生成门槛。
    注意：纯黑加粗（b=True c=000000）也必须生成 rich，否则说明段加粗永远不同步"""
    return any(r.get("b") or (r.get("c") and r["c"] not in ("000000", "FFFFFF")) for r in runs)


def line_label(t):
    """标签前缀：首个全/半角冒号前的文本（norm 后 ≥3 字符才算标签）"""
    for sep in ("：", ":"):
        i = t.find(sep)
        if i > 0:
            lab = norm(t[:i])
            if len(lab) >= 3:
                return lab
    return None


def merge_note(note, shape_pool, label, report):
    """note ← 最佳匹配形状的严格镜像：段落 DP 保序对齐后，更新/删除/新增全部跟随新版 PPT
    行命中条件：相似度 ≥0.55（新旧标签不同时需 ≥0.75），或标签前缀相同（首"："前文本一致）——后者保证极端改写也能跟随新版
      - 更新：命中行取新版文字与颜色（批注防护除外）
      - 删除：旧行在最佳形状未命中、且新版同页其他形状也找不到（≥0.75 或同标签）→ 看板同步删除
      - 新增：最佳形状中未被任何旧行命中的段落 → 看板同步新增（版式小标题除外）
    整条说明在新版完全找不到时保留原样并提示（防整块误删，由人工在后台处理）"""
    lines = str(note.get("text", "")).split("\n")
    old_rich = note.get("rich") or {}

    def pair_ratio(old_ln, runs):
        ntext = para_text(runs)
        r = difflib.SequenceMatcher(None, norm(old_ln), norm(ntext)).ratio()
        lab_old, lab_new = line_label(old_ln), line_label(ntext)
        if r >= 0.55:
            # 标签不同的两个槽位（如"二中心整体"vs"一中心整体"）结构天然相似，
            # 相似度不上 0.75 视为疑似错位，拒绝
            if lab_old and lab_new and lab_old != lab_new and r < 0.75:
                return 0.0
            return r
        if lab_old and lab_new and lab_old == lab_new:
            return 0.9  # 标签前缀相同：视为命中（极端改写也能跟随新版）
        return 0.0

    def align(sp_paras):
        """旧行 × 形状段落的保序 DP 对齐；返回 (ops, 得分, 命中数)
        ops: [("M", 行, 段) 命中 / ("D", 行, None) 旧行无对应段 / ("I", None, 段) 新段无对应行]"""
        n, m = len(lines), len(sp_paras)
        mat = [[0.0] * m for _ in range(n)]
        for i, ln in enumerate(lines):
            if not ln.strip():
                continue
            for j, runs in enumerate(sp_paras):
                mat[i][j] = pair_ratio(ln, runs)
        NEG = -1e9
        score = [[0.0] * (m + 1) for _ in range(n + 1)]
        pick = [[""] * (m + 1) for _ in range(n + 1)]
        for i in range(n + 1):
            for j in range(m + 1):
                if i == 0 and j == 0:
                    continue
                best, op = NEG, ""
                if i > 0 and j > 0 and mat[i - 1][j - 1] > 0:
                    cand = score[i - 1][j - 1] + mat[i - 1][j - 1]
                    if cand > best:
                        best, op = cand, "M"
                if i > 0 and score[i - 1][j] > best:
                    best, op = score[i - 1][j], "D"
                if j > 0 and score[i][j - 1] > best:
                    best, op = score[i][j - 1], "I"
                score[i][j], pick[i][j] = best, op
        ops = []
        i, j = n, m
        while i > 0 or j > 0:
            op = pick[i][j]
            if op == "M":
                ops.append(("M", i - 1, j - 1))
                i -= 1
                j -= 1
            elif op == "D":
                ops.append(("D", i - 1, None))
                i -= 1
            else:
                ops.append(("I", None, j - 1))
                j -= 1
        ops.reverse()
        return ops, score[n][m], sum(1 for o in ops if o[0] == "M")

    # 1) 全量形状对齐打分 → 按 (命中行数, 对齐得分) 选最佳来源形状
    scored = []
    for page, sidx, sp_paras in shape_pool:
        ops, sc, hit = align(sp_paras)
        scored.append(((hit, round(sc, 4)), -int(page), -sidx, page, sidx, sp_paras, ops))
    scored.sort(key=lambda x: x[:3], reverse=True)
    if not scored or scored[0][0][0] == 0:
        report.append({"name": label, "textChanges": 0, "colorChanges": 0,
                       "warning": "新版PPT中未找到对应内容，已保留原样（如已删除请到后台手动移除）"})
        return
    _, _, _, page, sidx, sp_paras, ops = scored[0]

    # 2) 同页其他形状段落池：被"删除"的行若只是挪到同页其他文本框则保留
    same_page_paras = []
    for pg2, sidx2, sp2 in shape_pool:
        if pg2 == page and sidx2 != sidx:
            same_page_paras.extend(sp2)

    def kept_elsewhere(ln):
        return any(pair_ratio(ln, runs) >= 0.75 for runs in same_page_paras)

    def rich_from_runs(runs):
        segs = []
        for r in runs:
            seg = {"t": r["t"]}
            if r.get("c") and r["c"] not in ("000000", "FFFFFF"):
                seg["c"] = r["c"]
            if r.get("b"):
                seg["b"] = True
            segs.append(seg)
        return segs

    new_lines, new_rich = [], {}
    changed_text = deleted = added = 0
    del_prev, add_prev = [], []
    for op, li, pj in ops:
        if op == "M":
            runs = sp_paras[pj]
            ntext = para_text(runs)
            if is_annotation(lines[li], ntext):
                new_lines.append(lines[li])  # 批注防护：旧文是新文前缀且新增很短 → 保留
                if str(li) in old_rich:
                    new_rich[str(len(new_lines) - 1)] = old_rich[str(li)]
                continue
            if norm(ntext) != norm(lines[li]):
                changed_text += 1
            new_lines.append(ntext)
            if para_has_color(runs):
                new_rich[str(len(new_lines) - 1)] = rich_from_runs(runs)
        elif op == "D":
            ln = lines[li]
            if not ln.strip() or kept_elsewhere(ln):
                new_lines.append(ln)  # 空行保留；同页其他文本框仍存在的行保留
                if str(li) in old_rich:
                    new_rich[str(len(new_lines) - 1)] = old_rich[str(li)]
                continue
            deleted += 1  # 新版已删除该段 → 看板同步删除
            if len(del_prev) < 4:
                del_prev.append(ln.strip()[:18])
        else:  # I：新版新增段落 → 看板同步新增
            runs = sp_paras[pj]
            ntext = para_text(runs)
            if is_header_para(ntext):
                continue  # 版式小标题（如"成果参考"）不加入
            added += 1
            if len(add_prev) < 4:
                add_prev.append(ntext.strip()[:18])
            new_lines.append(ntext)
            if para_has_color(runs):
                new_rich[str(len(new_lines) - 1)] = rich_from_runs(runs)

    def rich_signature(rich):
        sig = {}
        for k, segs in (rich or {}).items():
            s = colored_signature_from_runs(segs)
            if s:
                sig[k] = s
        return sig

    color_changed = rich_signature(old_rich) != rich_signature(new_rich)
    if changed_text or color_changed or deleted or added:
        note["text"] = "\n".join(new_lines)
        if new_rich:
            note["rich"] = new_rich
        elif "rich" in note:
            del note["rich"]
    entry = {"name": label, "textChanges": changed_text, "colorChanges": 1 if color_changed else 0}
    if deleted or added:
        entry["deleted"], entry["added"] = deleted, added
        parts = []
        if del_prev:
            parts.append("删除 %d 段：%s" % (deleted, " / ".join(del_prev)))
        if add_prev:
            parts.append("新增 %d 段：%s" % (added, " / ".join(add_prev)))
        entry["note"] = "；".join(parts)
    report.append(entry)


def collect_notes(data):
    """收集全部 note 块：(标签, note对象)"""
    out = []
    for ti, tab in enumerate(data["tabs"]):
        for si, sub in enumerate(tab.get("subs", [])):
            for bi, b in enumerate(sub.get("blocks", [])):
                if b.get("type") == "note" and "text" in b:
                    out.append(("Tab%d · %s · 说明%d" % (ti + 1, sub.get("name", ""), bi + 1), b))
    return out


# ---------------------------------------------------------------- 特殊卡片块 + meta（文字全量跟随新版PPT）

BULLET_RE = re.compile(r"^[•●◆▲▪·\s]+")


def strip_bullet(t):
    return BULLET_RE.sub("", t or "").strip()


def tidy(t):
    """轻量清理：去首尾空白与悬挂顿号"""
    return (t or "").strip().rstrip("、，,").strip()


def is_header_para(t):
    """疑似版面小标题：很短且无标点（如"成果参考"）——不应混入能力/规划列表"""
    n = norm(t)
    return 0 < len(n) <= 6 and not re.search(r"[:：.。;；,，]", t)


def is_annotation(old, new):
    """批注防护：旧文是 new 的前缀且新增很短（如 PPT 作者批注"总结一两句话"）"""
    no, nn = norm(old), norm(new)
    return bool(no) and nn.startswith(no) and 0 < len(nn) - len(no) <= 12


def paras_of(parsed, pages):
    """取若干页的全部段落文本（页内按形状顺序、形状内按段落顺序）"""
    out = []
    for p in pages:
        for sp_paras in parsed["shapes"].get(str(p), []):
            for runs in sp_paras:
                t = para_text(runs)
                if t.strip():
                    out.append(t)
    return out


def locate_card_pages(parsed):
    """锚点定位特殊卡片页码（防用户增删 PPT 页导致硬编码页码漂移）：
    总览页 = 含「AI专项」的唯一页；各卡片区 = 含关键词且非总览页的页。
    锚点失效时回退历史默认页码（并照常走"无内容"警告路径）。"""
    texts = {}
    for pg in sorted(parsed["shapes"], key=int):
        texts[int(pg)] = "\n".join(paras_of(parsed, [int(pg)]))

    def hits(kw):
        return [pg for pg, t in texts.items() if kw in t]

    ov = hits("AI专项")
    ov_page = ov[0] if len(ov) == 1 else None

    def pick(kw, default):
        pages = [pg for pg in hits(kw) if ov_page is None or pg != ov_page]
        return pages if pages else list(default)

    return {
        "aiQuad": [ov_page] if ov_page is not None else [48],
        "compOverview": pick("合规风险总览", [36]),
        "skills": pick("已落地", [49, 50]),
        "panshi": pick("磐石", [51]),
        "dfi": pick("DFI", [52, 53]),
        "fila": pick("FILA", [54]),
        "miniapp": pick("小程序", [55]),
    }


def best_para(paras, text, min_ratio=0.55, allow_pair=True):
    """在段落池中找与 text 最相似的段落（支持相邻两段拼接，处理手工合并的长文）"""
    nt = norm(text)
    if not nt:
        return None, 0.0, None
    best, best_r, best_kind = None, 0.0, "single"
    for i, p in enumerate(paras):
        r = difflib.SequenceMatcher(None, nt, norm(p)).ratio()
        if r > best_r:
            best, best_r, best_kind = p, r, "single"
        if allow_pair and i + 1 < len(paras):
            pp = p + paras[i + 1]
            r2 = difflib.SequenceMatcher(None, nt, norm(pp)).ratio()
            if r2 > best_r:
                best, best_r, best_kind = pp, r2, "pair"
    if best_r >= min_ratio:
        return best, best_r, best_kind
    return None, best_r, best_kind


def find_marker(paras, marker, min_ratio=0.6):
    """按文本定位段落标记（如"核心能力："），返回索引或 -1"""
    best_i, best_r = -1, 0.0
    for i, p in enumerate(paras):
        r = difflib.SequenceMatcher(None, norm(marker), norm(p)).ratio()
        if r > best_r:
            best_i, best_r = i, r
    return best_i if best_r >= min_ratio else -1


def upd(obj, key, new_text, counter, label_report=None, guard_annotation=True):
    """带防护的字段更新；返回是否变更"""
    old = obj.get(key)
    if new_text is None:
        return False
    new_text = tidy(new_text)
    if guard_annotation and old and is_annotation(old, new_text):
        return False
    if norm(old or "") != norm(new_text):
        obj[key] = new_text
        counter[0] += 1
        return True
    return False


def upd_list(obj, key, new_items, counter, strip=True):
    """列表字段整体替换为新版（条数随新版）"""
    items = [tidy(strip_bullet(x) if strip else x) for x in new_items if x and x.strip()]
    if not items:
        return False
    old = obj.get(key) or []
    if [norm(x) for x in old] != [norm(x) for x in items]:
        obj[key] = items
        counter[0] += 1
        return True
    return False


def update_meta(data, parsed, report):
    """meta：标题/日期/汇报人（P1）+ 数据截止（全文档搜索）"""
    c = [0]
    p1 = paras_of(parsed, [1])
    if p1:
        for p in p1:
            if re.match(r"^\d{4}\.\d{1,2}$", p.strip()):
                upd(data["meta"], "date", p.strip(), c, guard_annotation=False)
            elif p.strip().startswith("汇报人"):
                upd(data["meta"], "reporter", re.sub(r"^汇报人\s*[:：]?\s*", "", p.strip()), c, guard_annotation=False)
            else:
                t, r, _ = best_para(p1, data["meta"].get("title", ""), 0.5)
                if t is None and len(p.strip()) >= 8:
                    upd(data["meta"], "title", p.strip(), c)
    # 数据截止
    for page in sorted(parsed["shapes"], key=int):
        hit = None
        for sp_paras in parsed["shapes"][page]:
            for runs in sp_paras:
                t = para_text(runs)
                if re.match(r"^数据截止\s*[:：]", t.strip()):
                    hit = t.strip()
                    break
            if hit:
                break
        if hit:
            upd(data["meta"], "asOf", hit, c, guard_annotation=False)
            break
    report.append({"name": "基本信息（标题/日期）", "textChanges": c[0]})


def update_comp_overview(block, parsed, report, pages):
    """合规风险总览（锚点定位页）：结构化解析九环节"""
    paras = paras_of(parsed, pages)
    c = [0]
    warn = []
    if not paras:
        report.append({"name": "合规风险总览", "textChanges": 0,
                       "warning": "新PPT第%s页无内容，未更新" % "、".join(map(str, pages))})
        return
    upd(block, "note", best_para(paras, block.get("note", ""), 0.55)[0], c)
    # 标题（带批注防护）
    t, r, _ = best_para(paras, block.get("title", ""), 0.5)
    if t:
        upd(block, "title", t, c)
    # 结构化解析环节
    stages, cur, mode = [], None, None
    for p in paras:
        s = p.strip()
        m = re.match(r"^([1-9])\s+(\S.+)$", s)
        if m and (cur is None or int(m.group(1)) == len(stages) + 1):
            cur = {"n": m.group(1), "name": m.group(2).strip(), "risks": [], "guards": []}
            stages.append(cur)
            mode = None
            continue
        if cur is None:
            continue
        if re.match(r"^\d+\s*项$", s):
            cur["count"] = s
        elif re.match(r"^高\s*\d+.*中\s*\d+", s):
            cur["hm"] = re.sub(r"\s+", " ", s)
        elif s in ("主责", "协助"):
            cur["owner"] = s
        elif "重点风险" in s and len(norm(s)) <= 8:
            mode = "risk"
        elif "关键防范" in s and len(norm(s)) <= 8:
            mode = "guard"
        elif s.startswith(("•", "●", "◆", "▲")):
            if mode == "risk":
                cur["risks"].append(strip_bullet(s))
            elif mode == "guard":
                cur["guards"].append(strip_bullet(s))
        elif "owner" in cur and "role" not in cur and len(norm(s)) <= 14 and not s.startswith("▲"):
            cur["role"] = s
    data_stages = block.get("stages") or []
    if len(stages) != len(data_stages):
        warn.append("新PPT解析到 %d 个环节（看板 %d 个），按位置更新，请人工确认增删" % (len(stages), len(data_stages)))
    for i, st in enumerate(data_stages):
        if i >= len(stages):
            warn.append("环节「%s」在新PPT中未找到，保留原样" % st.get("name", ""))
            continue
        ns = stages[i]
        upd(st, "name", ns.get("name"), c)
        upd(st, "count", ns.get("count"), c)
        upd(st, "hm", ns.get("hm"), c)
        upd(st, "owner", ns.get("owner"), c)
        upd(st, "role", ns.get("role"), c)
        upd_list(st, "risks", ns.get("risks", []), c, strip=False)
        upd_list(st, "guards", ns.get("guards", []), c, strip=False)
    entry = {"name": "合规风险总览", "textChanges": c[0]}
    if warn:
        entry["warning"] = "；".join(warn[:4])
    report.append(entry)


def card_title_paras(paras):
    """找 'N、标题' 形态的卡片标题段：{序号: (索引, 去序号标题)}"""
    out = {}
    for i, p in enumerate(paras):
        m = re.match(r"^([一二三四五六七八九十])\s*[、,，.]\s*(\S.+)$", p.strip())
        if m:
            out.setdefault(m.group(1), (i, m.group(2).strip()))
    return out


def update_ai_quad(block, parsed, report, pages):
    """AI专项四象限（锚点定位页）：标题段定位卡片窗口，窗口内 lead + lines"""
    paras = paras_of(parsed, pages)
    c = [0]
    data_ = block.get("data") or {}
    if not paras:
        report.append({"name": "AI专项四象限", "textChanges": 0,
                       "warning": "新PPT第%s页无内容，未更新" % "、".join(map(str, pages))})
        return
    upd(data_, "intro", best_para(paras, data_.get("intro", ""), 0.5)[0], c)
    titles = card_title_paras(paras)
    idxs = sorted(v[0] for v in titles.values())
    for card in data_.get("cards", []):
        hit = titles.get(card.get("no", ""))
        if not hit:
            continue
        ti, title_text = hit
        upd(card, "title", title_text, c)
        start = ti + 1
        end = idxs[idxs.index(ti) + 1] if idxs.index(ti) + 1 < len(idxs) else len(paras)
        window = [p for p in paras[start:end] if not re.match(r"^(核心能力|Skill使用演示|痛点|AI应用成果)", p.strip())]
        if not window:
            continue
        if card.get("lead"):
            lead_text = window[0]
            if lead_text.strip().endswith(("：", ":")) or best_para([lead_text], card["lead"], 0.35)[1] > 0:
                upd(card, "lead", lead_text, c)
                window = window[1:]
        upd_list(card, "lines", window, c, strip=False)
    report.append({"name": "AI专项四象限", "textChanges": c[0]})


def update_skills(block, parsed, report, pages):
    """已落地Skill（锚点定位页）：intro + 卡片标题/能力（内容匹配，页面乱序安全）"""
    paras = paras_of(parsed, pages)
    c = [0]
    data_ = block.get("data") or {}
    if not paras:
        report.append({"name": "已落地Skill", "textChanges": 0,
                       "warning": "新PPT第%s页无内容，未更新" % "、".join(map(str, pages))})
        return
    upd(data_, "intro", best_para(paras, data_.get("intro", ""), 0.5)[0], c)
    titles = card_title_paras(paras)
    # 能力段 = '核心能力：' 标记的下一段
    ability_paras = [paras[i + 1] for i, p in enumerate(paras)
                     if norm(p).startswith(norm("核心能力")) and i + 1 < len(paras)]
    for card in data_.get("cards", []):
        hit = titles.get(card.get("no", ""))
        if hit:
            upd(card, "title", hit[1], c)
        if card.get("ability"):
            t, r, _ = best_para(ability_paras, card["ability"], 0.5)
            if t:
                upd(card, "ability", t, c)
    report.append({"name": "已落地Skill", "textChanges": c[0]})


def update_panshi(block, parsed, report, pages):
    """磐石/AI应用规划（锚点定位页）：intro + 能力/规划列表（标记切段）"""
    paras = paras_of(parsed, pages)
    c = [0]
    data_ = block.get("data") or {}
    if not paras:
        report.append({"name": "AI应用规划", "textChanges": 0,
                       "warning": "新PPT第%s页无内容，未更新" % "、".join(map(str, pages))})
        return
    upd(data_, "intro", best_para(paras, data_.get("intro", ""), 0.5)[0], c)
    m1 = find_marker(paras, "核心能力：")
    m2 = find_marker(paras, "后续具体规划：")
    if m1 >= 0:
        end = m2 if m2 > m1 else len(paras)
        upd_list(data_, "abilities", [p for p in paras[m1 + 1:end] if not is_header_para(p)], c, strip=False)
    if m2 >= 0:
        upd_list(data_, "plans", [p for p in paras[m2 + 1:] if not is_header_para(p)], c, strip=False)
    report.append({"name": "AI应用规划", "textChanges": c[0]})


def update_dfi(block, parsed, report, pages):
    """DFI（锚点定位页）：bg/pm + 六卡（标题/痛点/成果内容匹配）"""
    paras = paras_of(parsed, pages)
    c = [0]
    data_ = block.get("data") or {}
    if not paras:
        report.append({"name": "DFI项目AI应用", "textChanges": 0,
                       "warning": "新PPT第%s页无内容，未更新" % "、".join(map(str, pages))})
        return
    for key, prefix in (("bg", "项目背景："), ("pm", "PM 承担职责：")):
        old = data_.get(key, "")
        core = re.sub(r"^(项目背景|PM 承担职责)\s*[:：]\s*", "", old)
        t, r, kind = best_para(paras, core, 0.5)
        if t:
            t = re.sub(r"^(项目背景|PM 承担职责)\s*[:：]\s*", "", t)  # 新版段落可能自带标签，去重防"标签：标签："
            upd(data_, key, prefix + t, c)
    titles = card_title_paras(paras)
    pain_paras = [paras[i + 1] for i, p in enumerate(paras)
                  if norm(p) == norm("痛点：") and i + 1 < len(paras)]
    gain_paras = [paras[i + 1] for i, p in enumerate(paras)
                  if norm(p) == norm("AI应用成果：") and i + 1 < len(paras)]
    for card in data_.get("cards", []):
        hit = titles.get(card.get("no", ""))
        if hit:
            upd(card, "title", hit[1], c)
        for key, pool in (("pain", pain_paras), ("gain", gain_paras)):
            if card.get(key):
                t, r, _ = best_para(pool, card[key], 0.5)
                if t:
                    upd(card, key, t, c)
    report.append({"name": "DFI项目AI应用", "textChanges": c[0]})


def update_fila(block, parsed, report, pages):
    """FILA（锚点定位页）：bg/pm（前缀+段）+ 痛点/成果列表（标记切段）"""
    paras = paras_of(parsed, pages)
    c = [0]
    data_ = block.get("data") or {}
    if not paras:
        report.append({"name": "FILA BI工具", "textChanges": 0,
                       "warning": "新PPT第%s页无内容，未更新" % "、".join(map(str, pages))})
        return
    for key, prefix in (("bg", "项目背景："), ("pm", "PM 承担职责：")):
        old = data_.get(key, "")
        core = re.sub(r"^(项目背景|PM 承担职责)\s*[:：]\s*", "", old)
        t, r, kind = best_para(paras, core, 0.5)
        if t:
            t = re.sub(r"^(项目背景|PM 承担职责)\s*[:：]\s*", "", t)  # 新版段落可能自带标签，去重防"标签：标签："
            upd(data_, key, prefix + t, c)
    m_pain = find_marker(paras, "痛点：")
    m_gain = find_marker(paras, "AI应用成果：")
    m_bg = find_marker(paras, "项目背景：")
    if m_pain >= 0:
        end = m_gain if m_gain > m_pain else len(paras)
        upd_list(data_, "pains", paras[m_pain + 1:end], c, strip=False)
    if m_gain >= 0:
        end = m_bg if m_bg > m_gain else len(paras)
        upd_list(data_, "gains", paras[m_gain + 1:end], c, strip=False)
    report.append({"name": "FILA BI工具", "textChanges": c[0]})


def update_miniapp(block, parsed, report, pages):
    """小程序（锚点定位页）：bg（前缀+双段拼接）+ gains/values 列表"""
    paras = paras_of(parsed, pages)
    c = [0]
    data_ = block.get("data") or {}
    if not paras:
        report.append({"name": "小程序开发实践", "textChanges": 0,
                       "warning": "新PPT第%s页无内容，未更新" % "、".join(map(str, pages))})
        return
    m_bg = find_marker(paras, "体验背景：")
    m_gain = find_marker(paras, "AI应用成果：")
    m_val = find_marker(paras, "通过本次实操沉淀，实现多重业务价值：")
    if m_bg >= 0:
        end = m_gain if m_gain > m_bg else len(paras)
        window = paras[m_bg + 1:end]
        if window:
            old = data_.get("bg", "")
            core = re.sub(r"^体验背景\s*[:：]\s*", "", old)
            _, _, kind = best_para(window, core, 0.3)
            new_bg = window[0] if kind == "single" else "".join(window)
            new_bg = re.sub(r"^体验背景\s*[:：]\s*", "", new_bg)  # 新版段落可能自带标签，去重
            upd(data_, "bg", "体验背景：" + new_bg, c)
    else:
        # 标记与内容合并成同一段落的形态：直接按内容全局匹配
        old = data_.get("bg", "")
        core = re.sub(r"^体验背景\s*[:：]\s*", "", old)
        t, r, _ = best_para(paras, core, 0.5)
        if t:
            t = re.sub(r"^体验背景\s*[:：]\s*", "", t)
            upd(data_, "bg", "体验背景：" + t, c)
    if m_gain >= 0:
        end = m_val if m_val > m_gain else len(paras)
        upd_list(data_, "gains", paras[m_gain + 1:end], c, strip=False)
    if m_val >= 0:
        upd_list(data_, "values", paras[m_val + 1:], c, strip=False)
    report.append({"name": "小程序开发实践", "textChanges": c[0]})


def resync_card_rich(data, parsed, report):
    """卡片内容富文本重同步：按新版 PPT run 级加粗/颜色重建特殊卡片块各字段的 segs。
    写入 block.data._rich（扁平键），渲染端有 segs 则富文本、无则纯文本；
    后台手改文字后 segs 与文字不匹配时渲染端自动降级纯文本，不会显示错位内容。"""
    import difflib

    pool = {}
    for _pg, sp_list in parsed["shapes"].items():
        for sp in sp_list:
            for runs in sp:
                t = norm(para_text(runs))
                if t and t not in pool:
                    pool[t] = runs

    def find_runs(text):
        nt = norm(text)
        if not nt:
            return None
        if nt in pool:
            return pool[nt]
        best, br = None, 0.0
        for k, v in pool.items():
            r = difflib.SequenceMatcher(None, nt, k).ratio()
            if r > br:
                best, br = v, r
        return best if br >= 0.9 else None

    def segs_of(runs):
        segs = []
        for r in runs:
            seg = {"t": r["t"]}
            if r.get("c") and r["c"] not in ("000000", "FFFFFF"):
                seg["c"] = r["c"]
            if r.get("b"):
                seg["b"] = True
            segs.append(seg)
        # 无任何标注则不产出
        if not any(s.get("c") or s.get("b") for s in segs):
            return None
        # 段首 bullet 字符（•●◆ 等）不随富文本带入：看板字段文本无 bullet，带前缀会触发渲染端降级
        segs[0]["t"] = BULLET_RE.sub("", segs[0]["t"])
        if not any(norm(s["t"]) for s in segs):
            return None
        return segs

    changed = [0]

    def put(d, key, text):
        """为字段 text 生成 segs；与现有不一致才写入"""
        if not text:
            return
        runs = find_runs(text)
        segs = segs_of(runs) if runs is not None else None
        rich = d.setdefault("_rich", {})
        cur = rich.get(key)
        if segs is None:
            if key in rich:
                del rich[key]
                changed[0] += 1
            return
        cur_sig = [(norm(s["t"]), s.get("c"), bool(s.get("b"))) for s in (cur or []) if norm(s["t"])]
        new_sig = [(norm(s["t"]), s.get("c"), bool(s.get("b"))) for s in segs if norm(s["t"])]
        if cur_sig != new_sig:
            rich[key] = segs
            changed[0] += 1

    fields = []  # (block, 字段访问器列表)

    def collect(b, btype):
        d = b.get("data") or {}
        if btype == "aiQuad":
            for i, c in enumerate(d.get("cards", [])):
                fields.append(lambda c=c, i=i: put(d, "c%d.lead" % i, c.get("lead")))
                for j, ln in enumerate(c.get("lines") or []):
                    fields.append(lambda ln=ln, i=i, j=j: put(d, "c%d.l%d" % (i, j), ln))
        elif btype == "skills":
            for i, c in enumerate(d.get("cards", [])):
                fields.append(lambda c=c, i=i: put(d, "c%d.ability" % i, c.get("ability")))
        elif btype == "panshi":
            for i, ab in enumerate(d.get("abilities") or []):
                fields.append(lambda ab=ab, i=i: put(d, "ab%d" % i, ab))
            for j, pl in enumerate(d.get("plans") or []):
                fields.append(lambda pl=pl, j=j: put(d, "pl%d" % j, pl))
        elif btype == "dfi":
            fields.append(lambda: put(d, "bg", d.get("bg")))
            fields.append(lambda: put(d, "pm", d.get("pm")))
            for i, c in enumerate(d.get("cards", [])):
                fields.append(lambda c=c, i=i: put(d, "c%d.pain" % i, c.get("pain")))
                fields.append(lambda c=c, i=i: put(d, "c%d.gain" % i, c.get("gain")))
        elif btype in ("fila", "miniapp"):
            fields.append(lambda: put(d, "bg", d.get("bg")))
            fields.append(lambda: put(d, "pm", d.get("pm")))
            for i, x in enumerate(d.get("pains") or []):
                fields.append(lambda x=x, i=i: put(d, "p%d" % i, x))
            for j, x in enumerate(d.get("gains") or []):
                fields.append(lambda x=x, j=j: put(d, "g%d" % j, x))
            for k, x in enumerate(d.get("values") or []):
                fields.append(lambda x=x, k=k: put(d, "v%d" % k, x))
        elif btype == "compOverview":
            # stages 挂在 block 上而非 data；_rich 也放 block 上（与渲染端 rseg(b,…) 对应）
            for si, s in enumerate(b.get("stages") or []):
                for ri, x in enumerate(s.get("risks") or []):
                    fields.append(lambda x=x, si=si, ri=ri, b=b: put(b, "s%d.r%d" % (si, ri), x))
                for gi, x in enumerate(s.get("guards") or []):
                    fields.append(lambda x=x, si=si, gi=gi, b=b: put(b, "s%d.g%d" % (si, gi), x))

    for tab in data["tabs"]:
        for sub in tab.get("subs", []):
            for b in sub.get("blocks", []):
                if b.get("type") in ("aiQuad", "skills", "panshi", "dfi", "fila", "miniapp", "compOverview"):
                    collect(b, b["type"])
    for fn in fields:
        fn()
    # 清理空的 _rich（data 级与 block 级）
    for tab in data["tabs"]:
        for sub in tab.get("subs", []):
            for b in sub.get("blocks", []):
                for holder in (b.get("data") or {}, b):
                    if "_rich" in holder and not holder["_rich"]:
                        del holder["_rich"]
    if changed[0]:
        report.append({"name": "卡片富文本（加粗/颜色）", "textChanges": changed[0]})


def apply_title_template(data):
    """标题模板规则（用户确认口吻，永久生效）：
    战略客户（Tab3）标题只保留「中心-客户名」，去掉（客户动态 · 重点商机 · …）等括号后缀。
    项目（Tab2）的小标签由渲染端隐藏，数据不动，保留 PPT 原始标题供后台查阅。"""
    n = 0
    for g in data["tabs"][2].get("groups", []):
        for c in g.get("customers", []):
            for t in c.get("tables", []):
                old = t.get("title", "")
                new = re.sub(r"（[^）]*）", "", old).strip()
                if new != old:
                    t["title"] = new
                    n += 1
    if n:
        print("[template] 战略客户标题去括号后缀 %d 处" % n)


def update_special_blocks(data, parsed, report):
    """Tab4 特殊卡片块全量更新（媒体图片不动；页码按锚点自动定位，防增删页漂移）"""
    t4 = data["tabs"][3]
    by_type = {}
    for sub in t4.get("subs", []):
        for b in sub.get("blocks", []):
            by_type.setdefault(b.get("type"), []).append(b)
    CP = locate_card_pages(parsed)
    for b in by_type.get("compOverview", []):
        update_comp_overview(b, parsed, report, CP["compOverview"])
    for b in by_type.get("aiQuad", []):
        update_ai_quad(b, parsed, report, CP["aiQuad"])
    for b in by_type.get("skills", []):
        update_skills(b, parsed, report, CP["skills"])
    for b in by_type.get("panshi", []):
        update_panshi(b, parsed, report, CP["panshi"])
    for b in by_type.get("dfi", []):
        update_dfi(b, parsed, report, CP["dfi"])
    for b in by_type.get("fila", []):
        update_fila(b, parsed, report, CP["fila"])
    for b in by_type.get("miniapp", []):
        update_miniapp(b, parsed, report, CP["miniapp"])


# ---------------------------------------------------------------- 主流程

def run_import(pptx_path, data_js=DATA_JS, write=True):
    src = open(data_js, encoding="utf-8").read()
    m = re.search(r"var DASH_DATA = (\{.*\});\s*$", src, re.S)
    if not m:
        raise ValueError("data.js 格式无法解析")
    data = json.loads(m.group(1))

    parsed = parse_pptx(pptx_path)

    # 表格
    tbl_report = []
    for label, table, pages in build_page_map(data):
        merge_table(table, pages, parsed["tables"], label, tbl_report)

    # 说明文字（shape 作用域池：[(页, 形状序号, 段落列表)]）
    shape_pool = []
    for page in sorted(parsed["shapes"], key=int):
        for sidx, sp_paras in enumerate(parsed["shapes"][page]):
            shape_pool.append((int(page), sidx, sp_paras))
    note_report = []
    for label, note in collect_notes(data):
        merge_note(note, shape_pool, label, note_report)

    # 特殊卡片块 + meta（文字全量跟随新版PPT）
    card_report = []
    update_special_blocks(data, parsed, card_report)
    update_meta(data, parsed, card_report)
    resync_card_rich(data, parsed, card_report)
    apply_title_template(data)

    result = {
        "ok": True,
        "slides": parsed["slides"],
        "tables": tbl_report,
        "notes": note_report,
        "cards": card_report,
        "summary": {
            "tablesUpdated": sum(1 for t in tbl_report if t.get("updated")),
            "cellTextChanges": sum(t["textChanges"] for t in tbl_report),
            "cellColorChanges": sum(t["colorChanges"] for t in tbl_report),
            "notesChanged": sum(1 for n in note_report
                                if n["textChanges"] or n["colorChanges"] or n.get("deleted") or n.get("added")),
            "cardsChanged": sum(1 for k in card_report if k["textChanges"]),
            "warnings": sum(1 for t in tbl_report + note_report + card_report if t.get("warning")),
        },
        "notice": "文字与数据已全量同步新版PPT（表格/说明/AI专项等卡片/标题日期）；说明段落的删除与新增自动跟随新版；图片与演示动图不自动更新，如有变化请在后台手工替换 media/ 目录文件",
    }

    if write:
        ts = datetime.now().strftime("%Y%m%d-%H%M%S")
        backup = os.path.join(BASE, "data.import-backup-%s.js" % ts)
        shutil.copy2(data_js, backup)
        out = "var DASH_DATA = " + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\n"
        with open(data_js, "w", encoding="utf-8") as f:
            f.write(out)
        result["backup"] = os.path.basename(backup)
        result["bytes"] = len(out.encode("utf-8"))
    return result


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python3 importer.py <新版pptx>")
        sys.exit(1)
    rpt = run_import(sys.argv[1])
    print(json.dumps(rpt["summary"], ensure_ascii=False))
    for t in rpt["tables"]:
        if t.get("warning") or t["textChanges"] or t["colorChanges"]:
            print("  [表] %-24s 文字%3d 颜色%3d %s" % (t["name"], t["textChanges"], t["colorChanges"], t.get("warning", "")))
    for n in rpt["notes"]:
        if n.get("warning") or n["textChanges"] or n["colorChanges"] or n.get("deleted") or n.get("added"):
            print("  [说明] %-24s 文字%3d 颜色%3d 删%2d 增%2d %s%s" % (
                n["name"], n["textChanges"], n["colorChanges"], n.get("deleted", 0), n.get("added", 0),
                n.get("warning", ""), n.get("note", "")))
    for k in rpt.get("cards", []):
        if k.get("warning") or k["textChanges"]:
            print("  [卡片] %-24s 文字%3d %s" % (k["name"], k["textChanges"], k.get("warning", "")))
    if "backup" in rpt:
        print("备份:", rpt["backup"])
