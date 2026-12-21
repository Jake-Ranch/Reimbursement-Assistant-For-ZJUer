# -*- coding: utf-8 -*-
# SPDX-FileCopyrightText: 2026 Jake-Ranch and contributors
# SPDX-License-Identifier: MIT
"""
入库单导出.py —— 把已提取的发票数据写成《浙江大学科研材料入库单》Word 文档

代码从早期版本的单文件脚本中的 fill_docx() + build_rows() 移植而来
移植而来（保留原有的所有安全措施），供 `发票信息提取工具.py` 调用：

  · 克隆模板里的"样式行"逐行填编号/品名/型号/单位/数量/金额/税额/小计/备注；
  · 默认按分类规则拆成【纵向】和【横向】两份；也可以合并成一份；
  · 覆盖前自动备份（.bak_时间戳），写盘用"临时文件 + 原子替换"；
  · 写盘前后各复核一次"数据行数 == 本次应写行数"，绝不让上一批已报销内容残留。

对外接口
========
    generate(invoices, classify, out_dir, template, ...) -> dict
"""

from __future__ import annotations

import os
import re
import shutil
import time
from copy import deepcopy

import docx
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from docx.table import _Row
from docx.text.run import Run

from 发票提取核心 import (NON_REIMBURSABLE_REMARK, ENTITY_MATERIAL_REMARK,
                          annotate_invoice_items, effective_item_remark,
                          is_summary_item, fmt_money, rmb_upper, dedup_invoices)

# 分类备注 → 进哪一份
LONG_GROUP_REMARKS = {"纵向专用材料费", "纵向测试加工费"}
MATERIAL_REMARKS = {"横向专用材料费", "纵向专用材料费", ENTITY_MATERIAL_REMARK}
LATERAL_DEFAULT = "横向专用材料费"
LONG_GROUP = "纵向"
LATERAL_GROUP = "横向"

# 四份入库单：和主界面四个小项目一一对应
FOUR_GROUPS = [
    ("横向专用材料", "material", "横向专用材料入库单_%s.docx"),
    ("纵向专用材料", "material", "纵向专用材料入库单_%s.docx"),
    ("横向测试加工", "test", "横向测试加工入库单_%s.docx"),
    ("纵向测试加工", "test", "纵向测试加工入库单_%s.docx"),
]


def _group_index(remark: str) -> int:
    if remark in ("横向专用材料费", ENTITY_MATERIAL_REMARK) or not remark:
        return 0
    if remark == "纵向专用材料费":
        return 1
    if remark == "横向测试加工费":
        return 2
    if remark == "纵向测试加工费":
        return 3
    return 0


# ----------------------------------------------------------------------------
# docx 单元格
# ----------------------------------------------------------------------------
def _set_cell_text(cell, text: str) -> None:
    """写入单元格文本，完全沿用该单元格原有 run 的字体/字号/对齐。支持 \\n 换行。"""
    paras = list(cell.paragraphs)
    if not paras:
        cell.add_paragraph()
        paras = list(cell.paragraphs)
    p = paras[0]
    if not p.runs:
        p.add_run("")
    runs = list(p.runs)
    first = runs[0]
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    for extra in paras[1:]:
        extra._p.getparent().remove(extra._p)

    parts = str(text).split("\n")
    first.text = parts[0]
    for ln in parts[1:]:
        el = deepcopy(first._r)
        for ch in list(el):
            if ch.tag in (qn("w:t"), qn("w:br"), qn("w:tab")):
                el.remove(ch)
        first._r.addnext(el)
        run = Run(el, p)
        run.add_break()
        run.add_text(ln)


def _row_cells(row) -> list:
    """取一行的物理单元格（合并单元格只算一次）。"""
    out, seen = [], set()
    for c in row.cells:
        key = id(c._tc)
        if key in seen:
            continue
        seen.add(key)
        out.append(c)
    return out


def _find_row(tbl, pred):
    for i, row in enumerate(tbl.rows):
        if pred(row):
            return i
    return None


def _set_repeat_header(hdr_tr) -> bool:
    """给表头行加 w:tblHeader —— 表格跨页时每页自动重复表头。"""
    trPr = hdr_tr.find(qn("w:trPr"))
    if trPr is None:
        trPr = OxmlElement("w:trPr")
        hdr_tr.insert(0, trPr)
    if trPr.find(qn("w:tblHeader")) is not None:
        return False
    trPr.append(OxmlElement("w:tblHeader"))
    return True


# ----------------------------------------------------------------------------
# 页面 / 表格版式规范化
# ----------------------------------------------------------------------------
# A4 21 x 29.7cm，左右 2.5cm、上下 2.54cm → 正文宽 16.0cm = 9072 twips
_GRID_10 = [454, 2155, 1191, 454, 624, 1020, 794, 1000, 77, 1303]
_GRID_9 = [454, 2155, 1191, 454, 624, 1020, 794, 1077, 1303]


def _normalize_layout(doc) -> None:
    """统一页边距和表格宽度：表格必须完整落在正文宽 16cm 内。"""
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.5)
    sec.right_margin = Cm(2.5)
    sec.top_margin = Cm(2.54)
    sec.bottom_margin = Cm(2.54)
    if not doc.tables:
        return
    tbl = doc.tables[0]
    grid = tbl._tbl.tblGrid
    cols = grid.findall(qn("w:gridCol")) if grid is not None else []
    if len(cols) == 10:
        widths = list(_GRID_10)
    elif len(cols) == 9:
        widths = list(_GRID_9)
    else:
        raise RuntimeError("模板表格列数异常：%d（应为 9 或 10）" % len(cols))
    total = sum(widths)
    for g, w in zip(cols, widths):
        g.set(qn("w:w"), str(w))

    tblPr = tbl._tbl.tblPr
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total))
    tblW.set(qn("w:type"), "dxa")
    ind = tblPr.find(qn("w:tblInd"))
    if ind is None:
        ind = OxmlElement("w:tblInd")
        tblPr.append(ind)
    ind.set(qn("w:w"), "0")
    ind.set(qn("w:type"), "dxa")
    layout = tblPr.find(qn("w:tblLayout"))
    if layout is None:
        layout = OxmlElement("w:tblLayout")
        tblPr.append(layout)
    layout.set(qn("w:type"), "fixed")
    tbl.autofit = False
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 每个合并单元格的宽度 = 它跨过的 gridCol 宽度之和
    for tr in tbl._tbl.tr_lst:
        pos = 0
        for tc in tr.tc_lst:
            span = tc.grid_span
            if pos + span > len(widths):
                span = max(1, len(widths) - pos)
            w = sum(widths[pos:pos + span])
            tcPr = tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.insert(0, tcW)
            tcW.set(qn("w:w"), str(w))
            tcW.set(qn("w:type"), "dxa")
            pos += span


def _set_row_auto(row) -> None:
    """行高设为自动：商品名、备注换行时该行自动变高，每行可以不一样。"""
    trPr = row._tr.get_or_add_trPr()
    trH = trPr.find(qn("w:trHeight"))
    if trH is None:
        trH = OxmlElement("w:trHeight")
        trPr.append(trH)
    trH.set(qn("w:val"), "0")
    trH.set(qn("w:hRule"), "auto")


def _fill_project_date(tbl, hdr_idx: int, date_text: str | None = None) -> None:
    """把表头上方“年 月 日”填成当前日期（可用 date_text 覆盖，便于测试）。"""
    if hdr_idx is None or hdr_idx <= 0:
        return
    if not date_text:
        lt = time.localtime()
        date_text = "%d 年 %d 月 %d 日" % (lt.tm_year, lt.tm_mon, lt.tm_mday)
    for cell in _row_cells(tbl.rows[hdr_idx - 1]):
        txt = cell.text
        if "年" in txt and "月" in txt and "日" in txt:
            _set_cell_text(cell, date_text)
            return


def _backup(path: str) -> str:
    bak = "%s.bak_%s%s" % (os.path.splitext(path)[0],
                           time.strftime("%Y%m%d-%H%M%S"),
                           os.path.splitext(path)[1])
    shutil.copy2(path, bak)
    return bak


def _docx_same_content(a_path: str, b_path: str) -> bool:
    """比较两个 docx 的可见文本（所有单元格 + 段落）是否完全相同。"""
    try:
        da, db = docx.Document(a_path), docx.Document(b_path)
        ta = da.tables[0] if da.tables else None
        tb = db.tables[0] if db.tables else None
        if (ta is None) != (tb is None):
            return False
        if ta is not None:
            if len(ta.rows) != len(tb.rows):
                return False
            for ra, rb in zip(ta.rows, tb.rows):
                if [c.text for c in ra.cells] != [c.text for c in rb.cells]:
                    return False
        return [p.text for p in da.paragraphs] == [p.text for p in db.paragraphs]
    except Exception:                               # noqa: BLE001
        return False


def lock_files(docx_path: str) -> list:
    """WPS/Word 打开文档时会生成 ~$ 锁文件。"""
    d = os.path.dirname(os.path.abspath(docx_path))
    base = os.path.basename(docx_path)
    found = []
    if os.path.isdir(d):
        for n in os.listdir(d):
            if n.startswith("~$") and n[2:] == base:
                found.append(os.path.join(d, n))
    return found


# ----------------------------------------------------------------------------
# 填表
# ----------------------------------------------------------------------------
def fill_docx(docx_path: str, out_path: str, rows_data: list, total_cents: int,
              keep_old: bool = False, repeat_header: bool = True,
              backup: bool = True, doc_kind: str = "material",
              doc_title: str = "") -> dict:
    """
    把 rows_data 填进模板表格。
    rows_data 每项: dict(index, name, spec, unit, qty, amount, tax, subtotal, remark)
    """
    doc = docx.Document(docx_path)
    if not doc.tables:
        raise RuntimeError("模板中没有表格")
    _normalize_layout(doc)
    tbl = doc.tables[0]

    hdr_idx = _find_row(tbl, lambda r: any("品名" in c.text for c in _row_cells(r))
                        and any("编号" in c.text for c in _row_cells(r)))
    tot_idx = _find_row(tbl, lambda r: r.cells[0].text.strip().startswith("金额合计"))
    if hdr_idx is None or tot_idx is None or tot_idx <= hdr_idx + 1:
        raise RuntimeError("模板结构不符合预期：表头行=%s 合计行=%s" % (hdr_idx, tot_idx))

    if doc_title:
        for cell in _row_cells(tbl.rows[0]):
            if "浙江大学" in cell.text:
                _set_cell_text(cell, "浙江大学%s（财务记账联）" % doc_title)
                break
    elif doc_kind == "test":
        for cell in _row_cells(tbl.rows[0]):
            if "科研材料入库单" in cell.text:
                _set_cell_text(cell, cell.text.replace("科研材料入库单", "科研测试加工入库单"))
                break
    if doc_kind == "test":
        for cell in _row_cells(tbl.rows[hdr_idx]):
            t = cell.text.replace("\n", "")
            if "品名" in t:
                _set_cell_text(cell, "测试加工名称")
            elif "入库" in t and "数量" in t:
                _set_cell_text(cell, "数量")

    data_first = hdr_idx + 1
    # 项目行右上角的“年 月 日”自动填当前日期
    _fill_project_date(tbl, hdr_idx)
    # 数据行高度设为自动（long 品名/备注换行时自动变高）
    for _i in range(hdr_idx + 1, tot_idx):
        _set_row_auto(tbl.rows[_i])
    template_tr = deepcopy(tbl.rows[data_first]._tr)   # 以第一条数据行作为样式模板
    total_tr = tbl.rows[tot_idx]._tr
    old_rows = tot_idx - data_first

    hdr_repeated = _set_repeat_header(tbl.rows[hdr_idx]._tr) if repeat_header else False

    # ★ 先把"上一批已报销"的数据行整行删除（保证新表单绝不留旧账）
    if not keep_old:
        for i in range(tot_idx - 1, hdr_idx, -1):
            tr = tbl.rows[i]._tr
            if tr is total_tr:
                continue
            tr.getparent().remove(tr)

    # 逐条插入新行（按模板行样式克隆）
    for rd in rows_data:
        new_tr = deepcopy(template_tr)
        total_tr.addprevious(new_tr)
        row = _Row(new_tr, tbl)
        _set_row_auto(row)
        cells = _row_cells(row)
        if len(cells) < 9:
            raise RuntimeError("模板数据行单元格数异常：%d" % len(cells))
        _set_cell_text(cells[0], str(rd["index"]))
        _set_cell_text(cells[1], rd["name"])
        _set_cell_text(cells[2], rd.get("spec", ""))
        _set_cell_text(cells[3], rd.get("unit", ""))
        _set_cell_text(cells[4], rd.get("qty", ""))
        _set_cell_text(cells[5], rd.get("amount", ""))
        _set_cell_text(cells[6], rd.get("tax", ""))
        _set_cell_text(cells[7], rd.get("subtotal", ""))
        _set_cell_text(cells[-1], rd.get("remark", ""))

    # 合计行：[0] 标签 + 中文大写，[1] 小写数字（旧值一定被覆盖）
    tot_now = _find_row(tbl, lambda r: r.cells[0].text.strip().startswith("金额合计"))
    tcells = _row_cells(tbl.rows[tot_now])
    upper = rmb_upper(total_cents)
    _set_cell_text(tcells[0], "金额合计（大写） %s" % upper)
    _set_cell_text(tcells[1], fmt_money(total_cents))
    for extra in tcells[2:]:
        _set_cell_text(extra, "")

    # ★ 落盘前先在内存里复核：数据行必须"正好等于"本次要写的行数
    def _data_rows(docobj):
        tt = docobj.tables[0]
        h = _find_row(tt, lambda r: any("编号" in c.text for c in _row_cells(r))
                      and any(("品名" in c.text or "测试加工名称" in c.text)
                              for c in _row_cells(r)))
        t = _find_row(tt, lambda r: r.cells[0].text.strip().startswith("金额合计"))
        return h, t

    h2, t2 = _data_rows(doc)
    n_mem = (t2 - h2 - 1) if (h2 is not None and h2 >= 0) else -1
    if n_mem != len(rows_data):
        raise RuntimeError(
            "写盘前复核失败：内存中的表单有 %d 个数据行，但本次只应写 %d 行 —— "
            "表单残留了上一批内容，已中止（文件未被改动）。" % (n_mem, len(rows_data)))

    # ★ 写临时文件再原子替换：目标被 WPS/Word 占用时绝不会把原文件截断成半成品
    tmp_out = "%s.tmp%d%s" % (os.path.splitext(out_path)[0], os.getpid(),
                              os.path.splitext(out_path)[1])
    unchanged = False
    try:
        doc.save(tmp_out)
        if os.path.exists(out_path) and _docx_same_content(tmp_out, out_path):
            os.remove(tmp_out)
            unchanged = True
        else:
            if backup and os.path.exists(out_path):
                _backup(out_path)
            os.replace(tmp_out, out_path)
    except PermissionError:
        if os.path.exists(tmp_out):
            try:
                os.remove(tmp_out)
            except OSError:
                pass
        raise RuntimeError(
            "写入 %s 失败：文件被占用。请先在 WPS/Word 里关掉它再试，原文件未被改动。"
            % os.path.basename(out_path))

    # ★ 写盘后再复核一次（确认落盘的成品没有残留）
    chk = docx.Document(out_path)
    chk_hdr, chk_tot = _data_rows(chk)
    n_data = (chk_tot - chk_hdr - 1) if (chk_hdr is not None and chk_hdr >= 0) else -1
    if n_data != len(rows_data):
        raise RuntimeError(
            "写盘复核失败：数据行 %d 行 != 本次应写 %d 行 —— 请检查 %s"
            % (n_data, len(rows_data), os.path.basename(out_path)))

    return {
        "old_rows_removed": 0 if keep_old else old_rows,
        "new_rows": len(rows_data),
        "total": fmt_money(total_cents),
        "total_upper": upper,
        "header_repeated": hdr_repeated,
        "verified_rows": n_data,
        "unchanged": unchanged,
    }


# ----------------------------------------------------------------------------
# 发票 → 入库单行（一张发票一行 / 一个商品一行）
# ----------------------------------------------------------------------------
def _sum_qty(items) -> str:
    """把各商品的数量求和（整数则不显示小数）；解析不了就退回第一项的数量。"""
    tot, ok = 0.0, False
    for it in items:
        v = str(it.get("qty") or "").replace(" ", "").replace(",", "")
        try:
            tot += float(v)
            ok = True
        except ValueError:
            continue
    if not ok:
        return str(items[0].get("qty") or "").strip() if items else ""
    return str(int(round(tot))) if abs(tot - round(tot)) < 1e-9 else ("%g" % tot)


def _clean_name(s: str, mode: str = "keep") -> str:
    """keep: 原样；strip: 去掉最前面的 '*'；product: 只留 '*' 后面的商品名。"""
    t = re.sub(r"\s+", " ", str(s)).strip()
    if mode == "strip" and t.startswith("*"):
        t = t[1:]
    elif mode == "product":
        parts = t.split("*")
        if len(parts) >= 3:
            t = "*".join(parts[2:]).strip()
        elif t.startswith("*"):
            t = t[1:]
    return t


def _clean_qty(s: str) -> str:
    return re.sub(r"\s+", "", str(s))


def _remark_for(inv: dict, classify, merged: bool) -> tuple:
    """算出一行的备注。返回 (备注, 命中关键词, 混合分类列表)。"""
    if classify is None:
        return "", None, []
    if not merged:
        it = inv["items"][0]
        rm, kw = effective_item_remark(it, classify)
        return rm, kw, []
    marks, first_kw = [], None
    for it in inv["items"]:
        m, kw = effective_item_remark(it, classify)
        if m not in marks:
            marks.append(m)
        if first_kw is None:
            first_kw = kw
    return (marks[0] if marks else ""), first_kw, (marks if len(marks) > 1 else [])


def _merge_invoice(inv: dict, index: int, classify, merge_detail: bool = False) -> dict:
    """把一张发票的多个商品合并成一行（一张发票一行模式）。"""
    items = inv["items"]
    names = [_clean_name(it["name"]) for it in items]
    name = names[0]
    if len(items) > 1:
        name = "；".join(names) if merge_detail else "%s 等%d项" % (names[0], len(items))
    specs = [it["spec"] for it in items if it["spec"]]
    spec = "；".join(specs) if merge_detail else (specs[0] if specs else "")
    units = []
    for it in items:
        u = str(it.get("unit") or "").strip()
        if u and u not in units:
            units.append(u)
    amount_c = sum(it["amount_c"] or 0 for it in items)
    tax_c = sum(it["tax_c"] or 0 for it in items)
    subtotal_c = inv["total"] if inv["total"] is not None else (amount_c + tax_c)
    rm, cls_kw, cls_mixed = _remark_for(inv, classify, merged=True)
    return {
        "index": index, "name": name, "spec": spec,
        "unit": "/".join(units), "qty": _sum_qty(items),
        "amount": fmt_money(amount_c), "tax": fmt_money(tax_c),
        "subtotal": fmt_money(subtotal_c), "remark": rm,
        "_inv": inv["invoice_no"], "_seller": inv["seller"], "_date": inv["date"],
        "_file": inv["file"], "_cls_mixed": cls_mixed, "_cls_matched": cls_kw,
        "_amount_c": amount_c, "_tax_c": tax_c, "_subtotal_c": subtotal_c,
    }


def _invoice_group_stats(inv: dict, classify):
    sums = [0, 0, 0, 0]
    present, first = [], None
    for it in annotate_invoice_items(inv, classify):
        rm, _kw = effective_item_remark(it, classify) if classify else ("", None)
        if rm == NON_REIMBURSABLE_REMARK:
            continue
        idx = _group_index(rm)
        if first is None:
            first = idx
        if idx not in present:
            present.append(idx)
        sums[idx] += int(it.get("subtotal_c") or 0)
    return sums, present, first


def invoice_group_indexes(inv: dict, classify) -> list:
    """这张票涉及哪几类（按主界面四个分类）。"""
    return _invoice_group_stats(inv, classify)[1]


def invoice_group_index(inv: dict, classify):
    """整张发票只归一个类别：金额最大的类；金额相同则取第一项所在类。"""
    sums, present, first = _invoice_group_stats(inv, classify)
    if not present:
        return None
    best = max(present, key=lambda i: sums[i])
    tied = [i for i in present if sums[i] == sums[best]]
    if len(tied) > 1 and first in tied:
        return first
    return best


def build_invoice_category_rows(invoices: list, classify=None,
                                sort_by: str = "amount_asc") -> tuple:
    """一张发票一行，整张票只归一个类别；不把一张发票拆到两个入库单。

    类别 = 该发票金额最大的类别；金额相同取第一项所在类别。
    金额取整张发票非无法报销明细的合计，数量固定 1。
    sort_by:
      date_asc / date_desc   按开票日期（同一日期按发票号）
      amount_asc / amount_desc  按本行金额小计（同一金额按日期、发票号）
    """
    rows, warnings = [], []
    group_remarks = ["横向专用材料费", "纵向专用材料费",
                     "横向测试加工费", "纵向测试加工费"]
    ordered = sorted(invoices, key=lambda inv: (
        str(inv.get("date") or "9999-99-99"),
        str(inv.get("invoice_no") or "")))
    for inv in ordered:
        idx = invoice_group_index(inv, classify)
        if idx is None:
            continue
        items = []
        for it in annotate_invoice_items(inv, classify):
            rm, _kw = effective_item_remark(it, classify) if classify else ("", None)
            if rm == NON_REIMBURSABLE_REMARK:
                continue
            items.append(it)
        if not items:
            continue
        first = items[0]
        total_c = inv.get("total")
        if total_c is None:
            total_c = sum(int(it.get("subtotal_c") or 0) for it in items)
        total_c = int(total_c or 0)
        rows.append({
            "index": len(rows) + 1,
            "name": _clean_name(first.get("name") or ""),
            "spec": first.get("spec") or "",
            "unit": first.get("unit") or "",
            "qty": "1",
            # 直接取发票右下角“价税合计”，不按商品行拆算；税额列留空
            "amount": fmt_money(total_c),
            "tax": "",
            "subtotal": fmt_money(total_c),
            "remark": group_remarks[idx],
            "_inv": inv.get("invoice_no"),
            "_seller": inv.get("seller"),
            "_date": inv.get("date"),
            "_file": inv.get("file"),
            "_cls_mixed": [], "_cls_matched": "发票汇总",
            "_amount_c": total_c, "_tax_c": 0, "_subtotal_c": total_c,
        })
    def _date_key(r):
        return (str(r.get("_date") or "9999-99-99"), str(r.get("_inv") or ""))

    if sort_by == "date_desc":
        rows.sort(key=_date_key, reverse=True)
    elif sort_by == "amount_asc":
        rows.sort(key=lambda r: (int(r.get("_subtotal_c") or 0),) + _date_key(r))
    elif sort_by == "amount_desc":
        rows.sort(key=lambda r: (-int(r.get("_subtotal_c") or 0),) + _date_key(r))
    else:
        rows.sort(key=_date_key)
    return rows, warnings


def build_rows(invoices: list, classify=None, by_invoice: bool = True,
               merge_detail: bool = False, materials_only: bool = True) -> tuple:
    """把发票明细摊平成入库单行。返回 (rows, total_cents, warnings)。

    materials_only=True 时只保留专用材料费/实体材料；测试加工费、服务、
    空白非实物都不写入材料入库单。
    """
    rows, total, warnings = [], 0, []
    n = 0
    for inv in invoices:
        items = annotate_invoice_items(inv, classify)
        if not items:
            warnings.append("%s：没有明细，已跳过" % inv.get("file", ""))
            continue
        inv = dict(inv)
        inv["items"] = items
        if classify:
            keep, dropped_nr, dropped_service = [], [], []
            for it in items:
                rm, _kw = effective_item_remark(it, classify)
                if rm == NON_REIMBURSABLE_REMARK:
                    dropped_nr.append(it)
                elif materials_only and rm not in MATERIAL_REMARKS:
                    dropped_service.append(it)
                else:
                    keep.append(it)
            if dropped_nr:
                warnings.append("%s（%s）：%d 项无法报销商品已从入库单剔除（%s）" % (
                    inv.get("invoice_no") or "", inv.get("file", ""), len(dropped_nr),
                    "、".join(_clean_name(it.get("name") or "")[:24]
                             for it in dropped_nr[:5])))
            if dropped_service:
                warnings.append("%s（%s）：%d 项测试加工/服务/非实物未写入材料入库单（%s）" % (
                    inv.get("invoice_no") or "", inv.get("file", ""), len(dropped_service),
                    "、".join(_clean_name(it.get("name") or "")[:24]
                             for it in dropped_service[:5])))
            if not keep:
                continue
            inv = dict(inv)
            inv["items"] = keep
            inv["total"] = sum(int(it.get("subtotal_c") or 0) for it in keep)
        if by_invoice:
            n += 1
            r = _merge_invoice(inv, n, classify, merge_detail)
            rows.append(r)
            total += r["_subtotal_c"]
            if r["_cls_mixed"]:
                warnings.append("%s（%s）：同一张票里混了多种备注 %s —— 合并成一行只能写一个，"
                                "建议改用「一个商品一行」" % (
                                    inv["invoice_no"], inv["file"], " / ".join(r["_cls_mixed"])))
        else:
            for it in inv["items"]:
                n += 1
                rm, cls_kw = effective_item_remark(it, classify) if classify else ("", None)
                rows.append({
                    "index": n,
                    "name": _clean_name(it["name"]),
                    "spec": it["spec"],
                    "unit": it["unit"],
                    "qty": _clean_qty(it["qty"]),
                    "amount": fmt_money(it["amount_c"]),
                    "tax": fmt_money(it["tax_c"]),
                    "subtotal": fmt_money(it["subtotal_c"]),
                    "remark": rm,
                    "_inv": inv["invoice_no"],
                    "_seller": inv["seller"],
                    "_date": inv["date"],
                    "_file": inv["file"],
                    "_cls_mixed": [], "_cls_matched": cls_kw,
                    "_amount_c": it["amount_c"] or 0,
                    "_tax_c": it["tax_c"] or 0,
                    "_subtotal_c": it["subtotal_c"],
                })
                total += it["subtotal_c"]
        for w in inv.get("warnings") or []:
            msg = "%s：%s" % (inv["file"], w)
            if msg not in warnings:
                warnings.append(msg)
    return rows, total, warnings


def batch_label(invoices) -> str:
    """批次名：从第一张发票所在目录名里抽 8 位日期（如发票目录名中的 YYYYMMDD）。"""
    if invoices:
        folder = os.path.basename(os.path.dirname(os.path.abspath(invoices[0].get("path") or "")))
        m = re.search(r"(20\d{6})", folder)
        if m:
            return m.group(1)
    return time.strftime("%Y%m%d")


# ----------------------------------------------------------------------------
# 生成
# ----------------------------------------------------------------------------
def _write_group(template: str, out_path: str, rows: list,
                 doc_kind: str = "material", doc_title: str = "") -> dict:
    """把一组行写进一份 docx（编号从 1 重排、重算合计）。"""
    new_rows, sub = [], 0
    for i, r in enumerate(rows, 1):
        sub += r["_subtotal_c"]
        rr = dict(r)
        rr["index"] = i
        new_rows.append(rr)
    info = fill_docx(template, out_path, new_rows, sub, keep_old=False,
                     repeat_header=True, backup=True, doc_kind=doc_kind,
                     doc_title=doc_title)
    info.update({"path": out_path, "rows": len(new_rows),
                 "total": fmt_money(sub), "upper": rmb_upper(sub)})
    return info


def generate(invoices, classify, out_dir: str, template: str,
             by_invoice: bool = False, stamp_unknown: bool = False,
             split_groups: bool = True, merge_detail: bool = False,
             label: str | None = None, sort_by: str = "amount_asc") -> dict:
    """
    生成四份入库单 Word，分别对应主界面的四个小项目：
      横向专用材料 / 纵向专用材料 / 横向测试加工 / 纵向测试加工
    一张发票一行，整张票不拆；跨类发票归入金额最大的类别。

    by_invoice / split_groups / merge_detail 仅保留参数兼容，实际不再合并。
    返回 {"groups": {四类: {...}}, "material_items", "service_items", ...}
    """
    if not invoices:
        raise RuntimeError("还没有提取到发票")
    # 同一张票在原始文件和合并 PDF 里会重复出现；入库单只按发票张数写一行
    invoices, _removed_dups = dedup_invoices(invoices)
    if not invoices:
        raise RuntimeError("去重后没有可写入入库单的发票")
    if not template or not os.path.isfile(template):
        raise RuntimeError("找不到入库单模板：%s" % template)
    if not classify:
        raise RuntimeError("分类规则未加载，无法生成四类入库单")

    non_reimb = material_count = service_count = mixed_count = 0
    for inv in invoices:
        if len(invoice_group_indexes(inv, classify)) > 1:
            mixed_count += 1
        for it in annotate_invoice_items(inv, classify):
            rm = effective_item_remark(it, classify)[0]
            if rm == NON_REIMBURSABLE_REMARK:
                non_reimb += 1
            elif rm in MATERIAL_REMARKS:
                material_count += 1
            else:
                service_count += 1

    # 一张发票一行，整张票只归一个类别；数量固定 1，金额取整张票合计
    rows, warns = build_invoice_category_rows(invoices, classify, sort_by=sort_by)
    if not rows:
        if non_reimb:
            raise RuntimeError("勾选的发票全部是「无法报销」商品，入库单没有可写内容。")
        raise RuntimeError("没有可写入入库单的明细")
    label = label or batch_label(invoices)
    os.makedirs(out_dir, exist_ok=True)

    result = {"out_dir": out_dir, "label": label, "uncertain": 0,
              "non_reimbursable": non_reimb,
              "excluded_service": 0,
              "material_items": material_count,
              "service_items": service_count,
              "mixed_invoices": mixed_count,
              "sort_by": sort_by,
              "groups": {}, "warnings": list(warns), "template": template}

    for idx, (key, _doc_kind, pattern) in enumerate(FOUR_GROUPS):
        grows = [r for r in rows if _group_index(r["remark"]) == idx]
        out_path = os.path.join(out_dir, pattern % label)
        if os.path.abspath(out_path) == os.path.abspath(template):
            raise RuntimeError("输出文件与模板是同一个文件，请换一个输出目录")
        info = _write_group(template, out_path, grows, doc_kind="material")
        info["key"] = key
        locks = lock_files(out_path)
        if locks:
            result["warnings"].append("%s 正被 WPS/Word 打开（%s），请先关闭，"
                                      "否则编辑器保存时会用旧内容覆盖回去"
                                      % (os.path.basename(out_path),
                                         "、".join(os.path.basename(x) for x in locks)))
        result["groups"][key] = info
    return result


def default_out_dir(invoices) -> str:
    """默认输出目录：第一张发票所在目录下的 `入库单`。"""
    if invoices:
        p = invoices[0].get("path") or ""
        if p:
            return os.path.join(os.path.dirname(os.path.abspath(p)), "入库单")
    return os.path.abspath("入库单")
