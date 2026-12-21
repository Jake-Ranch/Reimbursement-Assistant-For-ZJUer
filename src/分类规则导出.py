# -*- coding: utf-8 -*-
# SPDX-FileCopyrightText: 2026 Jake-Ranch and contributors
# SPDX-License-Identifier: MIT
"""分类规则导出.py —— 把 分类规则.json 导出成可维护/可打印的 xlsx。

无法报销也作为「分类规则」的一条；记录按钮会把关键词追加进这条规则。
每次导出/覆盖都写同一个文件，不按批次生成新文件。
"""
from __future__ import annotations

import os
import time

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

NR = "无法报销"
LONG = {"纵向专用材料费", "纵向测试加工费"}
LATERAL = "横向专用材料费"

TITLE_FILL = PatternFill("solid", fgColor="1F3864")
TITLE_FONT = Font(name="微软雅黑", size=15, bold=True, color="FFFFFF")
HEAD_FILL = PatternFill("solid", fgColor="2F5597")
HEAD_FONT = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
BODY = Font(name="微软雅黑", size=10)
THIN = Side(style="thin", color="C9D3E0")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(vertical="top", wrap_text=True)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
FILL_RED = PatternFill("solid", fgColor="FCE4E4")
FILL_BLUE = PatternFill("solid", fgColor="DDEBF7")
FILL_GREEN = PatternFill("solid", fgColor="E2EFDA")
FILL_GREY = PatternFill("solid", fgColor="F2F2F2")
FILL_LIGHT = PatternFill("solid", fgColor="F7F9FC")


def _dest(remark: str) -> str:
    if remark == NR:
        return "不入库单；自动锁定"
    if remark == "横向测试加工费":
        return "横向测试加工入库单"
    if remark == "纵向测试加工费":
        return "纵向测试加工入库单"
    if remark in LONG:
        return "纵向专用材料入库单"
    if remark in (LATERAL, "实体材料"):
        return "横向专用材料入库单"
    return "横向专用材料入库单（默认材料）"


def _in_word(remark: str) -> str:
    if remark == NR:
        return "否（剔除）"
    if remark == "横向测试加工费":
        return "是（横向测试加工单）"
    if remark == "纵向测试加工费":
        return "是（纵向测试加工单）"
    if remark in LONG:
        return "是（纵向专用材料单）"
    if remark in (LATERAL, "实体材料"):
        return "是（横向专用材料单）"
    return "是（横向专用材料单，默认材料）"


def _classify(rule_list, name: str):
    """先按导出的规则匹配，再用软件同一套大类/核心板卡例外复核。"""
    import 发票提取核心 as core

    low = str(name or "").lower()

    def raw(n):
        for r in rule_list:
            for k in (r.get("关键词") or []):
                k = str(k).strip()
                if k and k.lower() in low:
                    return str(r.get("备注") or "").strip(), k
        return "", None

    return core.effective_classify(name, "", raw)


def _classify(rule_list, name: str):
    low = str(name or "").lower()
    for r in rule_list:
        for k in (r.get("关键词") or []):
            k = str(k).strip()
            if k and k.lower() in low:
                return str(r.get("备注") or "").strip(), k
    return "", None


def _make_sheet(wb, name, title, headers, widths, tab, rows, fills=None,
                row_height=32):
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = tab
    n = len(headers)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    c = ws.cell(1, 1, title)
    c.fill = TITLE_FILL
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 30
    for i, h in enumerate(headers, 1):
        cell = ws.cell(2, i, h)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER
    ws.row_dimensions[2].height = 30
    for r in rows:
        ws.append(r)
    for ridx in range(3, ws.max_row + 1):
        fill = fills[ridx - 3] if fills and ridx - 3 < len(fills) else None
        for cidx in range(1, n + 1):
            cell = ws.cell(ridx, cidx)
            cell.font = BODY
            cell.border = BORDER
            cell.alignment = WRAP
            if fill:
                cell.fill = fill
        ws.row_dimensions[ridx].height = row_height
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = "A2:%s%d" % (get_column_letter(n), max(2, ws.max_row))
    ws.print_title_rows = "1:2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    return ws


def export_rules_xlsx(rules: dict, out_path: str, rules_path: str = "") -> dict:
    """把规则导出到固定 xlsx；无法报销记录从「无法报销」规则里取。"""
    rlist = list(rules.get("规则") or [])
    kw_total = sum(len(r.get("关键词") or []) for r in rlist)
    nr_rule = next((r for r in rlist if str(r.get("备注") or "").strip() == NR), None)
    records = list((nr_rule or {}).get("记录") or [])

    wb = Workbook()
    wb.remove(wb.active)
    wb.properties.title = "发票分类判断规则"
    wb.properties.subject = "横向/纵向、专用材料费、无法报销规则"
    wb.properties.creator = "发票信息提取工具"
    wb.properties.description = "由 分类规则.json 导出；程序实际读取 JSON。"

    # ---------------- 说明 ----------------
    ws = wb.create_sheet("说明")
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "1F3864"
    ws.merge_cells("A1:B1")
    c = ws["A1"]
    c.value = "发票分类判断规则"
    c.fill = TITLE_FILL
    c.font = TITLE_FONT
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[1].height = 36

    info = [
        ("生成时间", time.strftime("%Y-%m-%d %H:%M:%S")),
        ("分类规则文件", rules_path or "(内置默认)"),
        ("规则数量", len(rlist)),
        ("关键词总数", kw_total),
        ("无法报销记录数", len(records)),
        ("本文件说明", "这是导出快照；程序读取 分类规则.json，修改本 xlsx 不会改变分类。"),
    ]
    r = 3
    for k, v in info:
        ws.cell(r, 1, k).font = Font(name="微软雅黑", size=10, bold=True)
        ws.cell(r, 1).fill = FILL_GREY
        ws.cell(r, 1).border = BORDER
        ws.cell(r, 1).alignment = Alignment(vertical="center")
        ws.cell(r, 2, v).font = BODY
        ws.cell(r, 2).border = BORDER
        ws.cell(r, 2).alignment = WRAP
        r += 1

    sections = [
        ("一句话原则",
         "横向/纵向不是按销售方、金额、日期判断的。先按每个商品的「品名」顺序匹配关键词；"
         "品名没命中时，型号/规格里的 cnc加工件、3D打印、定制、亚克力、STEP/STP/IGS/IGES 等会兜底为横向测试加工费；"
         "抛光液/光敏树脂/打印耗材等实体耗材例外，归横向专用材料费；"
         "单项低于20元的纵向材料默认先转横向，核心纵向件例外；"
         "线材/连接器/端子/排线/插头/公母头/XT30/FPC/FFC/开关/按钮/继电器等电子配套件也归横向专用材料费；"
         "开发板/开关电源/转接板/电路板等核心板卡仍归纵向；"
         "空白实物兜底为「实体材料」，按横向专用材料费统计。"),
        ("决策树（从上到下，命中即停）",
         "品名 / 型号规格\n"
         " ├─ 含 手机 / 手机膜 / 钢化膜 / 鼠标 → 无法报销\n"
         " ├─ 含 服务/服务器/3D打印/CNC/亚克力/定制/STEP/STP/IGS/IGES/测试检测 → 横向测试加工费\n"
         " ├─ 含 开发板/开关电源/转接板/电路板/PCB/传感器 → 纵向专用材料费（核心板卡优先）\n"
         " ├─ 含 线材/连接器/端子/排线/插头/公母头/XT30/FPC/FFC/开关/按钮/继电器 → 横向专用材料费\n"
         " ├─ 含 横向实物关键词 → 横向专用材料费\n"
         " ├─ 含 纵向实物关键词 → 纵向专用材料费\n"
         " └─ 都没命中 → 实物兜底「实体材料」；其余默认横向专用材料费"),
        ("分到哪个文件",
         "四份入库单分别对应主界面四类：\n"
         "横向专用材料费 / 实体材料 / 其他未识别 → 横向专用材料入库单\n"
         "纵向专用材料费 → 纵向专用材料入库单\n"
         "横向测试加工费（CNC/3D打印/亚克力/云服务/测试检测等） → 横向测试加工入库单\n"
         "纵向测试加工费 → 纵向测试加工入库单（当前为空）\n"
         "无法报销 → 四份都不进；自动不勾选/锁定\n"
         "系统不再保留「未分类」；空白商品默认横向专用材料费"),
        ("专用材料费怎么判断",
         "「专用材料费」只包括横向/纵向专用材料费和实体材料/默认材料；"
         "CNC/3D打印/亚克力/定制/云服务/测试检测等测试加工费不进材料单，而是进单独的测试加工入库单。"
         "空白实物兜底为「实体材料」，其他空白默认横向专用材料费。"),
        ("重要限制",
         "1. 先匹配品名关键词；品名没命中时，型号/规格里的 cnc加工件、3D打印、定制、亚克力、STEP/STP/IGS/IGES 等"
         "会归入横向测试加工费。\n"
         "2. 规则顺序就是优先级：无法报销 → 横向测试 → 核心纵向（开发板/开关电源/转接板/电路板）→ 横向线材接插件开关 → 其他横向 → 纵向。\n"
         "3. 线材/连接器/端子/排线/插头/公母头/XT30/FPC/FFC/开关/按钮/继电器按大类归横向，不再只匹配“电线”两个字。\n"
         "4. 开发板/开关电源/转接板/电路板等即使带排针/排线/开关字样，也仍归纵向。\n"
         "5. 测试加工费写入单独的测试加工入库单，不并进材料单。\n"
         "6. 空白商品不再留「未分类」：实物记实体材料；其余默认横向专用材料费。\n"
         "7. 抛光液/光敏树脂/打印耗材等实体耗材例外，按横向专用材料费，不按3D打印服务。\n"
         "8. 同票价外费用跟随该票材料；没有材料的票按默认横向材料。\n"
         "9. 无法报销关键词由右键加入/删除维护；修改后自动更新本 xlsx。\n"
         "10. 本 xlsx 是导出快照；程序读取 分类规则.json。"),
    ]
    r += 1
    for title, text in sections:
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        c = ws.cell(r, 1, title)
        c.fill = HEAD_FILL
        c.font = HEAD_FONT
        c.alignment = Alignment(vertical="center")
        c.border = BORDER
        ws.row_dimensions[r].height = 24
        r += 1
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        c = ws.cell(r, 1, text)
        c.font = BODY
        c.alignment = WRAP
        c.border = BORDER
        c.fill = FILL_LIGHT
        ws.row_dimensions[r].height = max(48, 24 * (text.count("\n") + 1))
        r += 2
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 118

    # ---------------- 分类规则 ----------------
    rows, fills = [], []
    for i, rule in enumerate(rlist, 1):
        remark = str(rule.get("备注") or "").strip()
        kws = [str(k).strip() for k in (rule.get("关键词") or []) if str(k).strip()]
        rows.append([
            i, remark, _dest(remark), "品名包含以下任一关键词",
            len(kws), "、".join(kws), rule.get("说明") or "",
            len(rule.get("记录") or []), _in_word(remark),
            ("是（命中即不勾选/锁定）" if remark == NR else "否"),
        ])
        fills.append(FILL_RED if remark == NR else (FILL_BLUE if remark in LONG else FILL_GREEN))
    _make_sheet(wb, "分类规则", "分类规则总表（顺序 = 优先级，命中第一条即停）",
                ["优先级", "备注", "去向", "判断条件", "关键词数量", "全部关键词",
                 "规则说明", "记录数", "是否进入库单", "自动锁定"],
                [8, 18, 26, 22, 10, 82, 42, 8, 18, 24], "C00000",
                rows, fills=fills, row_height=110)

    # ---------------- 关键词明细 ----------------
    rows, fills, seq = [], [], 0
    for i, rule in enumerate(rlist, 1):
        remark = str(rule.get("备注") or "").strip()
        for k in (rule.get("关键词") or []):
            k = str(k).strip()
            if not k:
                continue
            seq += 1
            rows.append([seq, i, remark, _dest(remark), k, len(k)])
            fills.append(FILL_RED if remark == NR else (FILL_BLUE if remark in LONG else FILL_GREEN))
    _make_sheet(wb, "关键词明细", "全部关键词明细（共 %d 个）" % len(rows),
                ["序号", "优先级", "备注", "去向", "关键词", "字符数"],
                [8, 8, 18, 26, 32, 8], "C00000", rows, fills=fills, row_height=24)

    # ---------------- 横向纵向分组 ----------------
    group_rows = [
        ["纵向专用材料费", "纵向材料单", "材料 + 开发板/开关电源/转接板/电路板/传感器等核心板卡"],
        ["纵向测试加工费", "纵向测试单", "当前为空；进入纵向测试加工入库单（0.00）"],
        ["横向专用材料费", "横向材料单", "材料 + 线材/连接器/端子/排线/插头/公母头/XT30/FPC/FFC/开关/按钮/继电器等电子配套件"],
        ["横向测试加工费", "横向测试单", "CNC/3D打印/亚克力/云服务/测试检测等；进入横向测试加工入库单"],
        ["实体材料", "横向材料单", "空白实物兜底；金额计入横向专用材料费"],
        ["无法报销", "不入库单", "四份都不进；自动不勾选/锁定；关键词维护在规则表"],
        ["空白商品（默认）", "横向材料单", "未命中规则且非实物的商品默认横向专用材料费"],
    ]
    _make_sheet(wb, "横向纵向分组", "备注 → 文件分组（纵向/横向按备注分）",
                ["分类备注", "进入哪个文件", "说明"], [26, 22, 92], "548235",
                group_rows, row_height=45)

    # ---------------- 专用材料费 ----------------
    special = []
    for rule in rlist:
        remark = str(rule.get("备注") or "").strip()
        if "专用材料费" not in remark:
            continue
        kws = [str(k).strip() for k in (rule.get("关键词") or []) if str(k).strip()]
        special.append([remark, "纵向" if remark in LONG else "横向",
                        "品名包含以下关键词之一", len(kws), "、".join(kws),
                        rule.get("说明") or ""])
    hx_test = next((r for r in rlist if r.get("备注") == "横向测试加工费"), {})
    zx_test = next((r for r in rlist if r.get("备注") == "纵向测试加工费"), {})
    hx_kws = [str(k).strip() for k in (hx_test.get("关键词") or []) if str(k).strip()]
    zx_kws = [str(k).strip() for k in (zx_test.get("关键词") or []) if str(k).strip()]
    special.append(["纵向测试加工费", "纵向", "当前保留为空；进入纵向测试加工入库单", len(zx_kws),
                    "、".join(zx_kws) or "—", zx_test.get("说明") or ""])
    special.append(["横向测试加工费", "横向", "CNC/3D打印/亚克力/STEP/STP/IGS/IGES 3D定制文件/云服务/测试检测等测试加工",
                    len(hx_kws), "、".join(hx_kws) or "—",
                    "进入横向测试加工入库单，不并进材料单。"])
    special.append(["实体材料", "横向", "空白实物兜底，不是关键词规则", 0, "—",
                    "单位/品名判断为实物时自动写；金额计入横向专用材料费。"])
    _make_sheet(wb, "专用材料费", "专用材料费怎么判断（只是备注名，不是材质推断）",
                ["类型", "文件分组", "判断方式", "关键词数量", "全部关键词", "说明"],
                [24, 14, 36, 10, 88, 46], "BF8F00", special,
                fills=[FILL_BLUE if x[1] == "纵向" else FILL_GREEN for x in special],
                row_height=110)

    # ---------------- 判定示例 ----------------
    examples = [
        ("*生产生活服务*云服务费", "", "命中服务，横向测试加工；写入横向测试加工入库单"),
        ("*现代服务*3D打印服务", "", "命中3D打印，横向测试加工；写入横向测试加工入库单"),
        ("*塑料制品*3D打印产品", "", "3D打印产品，横向测试加工；写入横向测试加工入库单"),
        ("*塑料制品*亚克力制品", "1*1", "亚克力定制，横向测试加工；写入横向测试加工入库单"),
        ("*金属制品*304不锈钢螺丝", "", "命中螺丝，纵向专用材料，写入材料入库单"),
        ("*金属制品*螺丝刀", "", "横向螺丝刀排在纵向螺丝之前"),
        ("*移动通信设备*手机镜头", "", "无法报销规则最前"),
        ("*计算机外部设备*鼠标", "", "鼠标属于无法报销"),
        ("*计算机外部设备*键盘", "", "键盘仍是横向专用材料，写入材料入库单"),
        ("*金属制品*加工件", "件", "加工件，横向测试加工；写入测试加工入库单"),
        ("*计算机配套产品*3D打印抛光液", "500ml", "抛光液是实体耗材，横向专用材料；不按3D打印服务"),
        ("*金属制品*minif-11-fittings.STEP", "S5067405", "STEP 3D定制文件，横向测试加工；写入测试加工入库单"),
        ("*电子元件*软排线", "", "软排线按线材大类，横向专用材料；写入材料入库单"),
        ("*电力电子元器件*XT30U-M公头16AWG10CM", "", "XT30/公头/线材大类，横向专用材料；不因“元器件”归纵向"),
        ("*电子元件*开关", "", "开关大类，横向专用材料；写入材料入库单"),
        ("*电子元件*连接器", "", "连接器大类，横向专用材料；写入材料入库单"),
        ("*电子元件*FPC转接板0.5mm软排线", "", "转接板是核心板卡，纵向专用材料；不按排线归横向"),
        ("*电工仪器仪表*开关电源", "", "开关电源是核心电源，纵向专用材料；不按开关归横向"),
        ("*电子元件*开发板", "", "开发板是核心板卡，纵向专用材料；不按排针/排线归横向"),
        ("*金属制品*螺丝", "", "螺丝/紧固件大类，不按价格放纵向；横向专用材料"),
        ("*电子元件*电子模块（CH340C串口线）", "CH340C串口线", "规格是串口线，按电线大类归横向；不按“电子模块”归纵向"),
        ("*金属制品*cnc加工件", "", "cnc，横向测试加工；写入测试加工入库单"),
        ("*金属制品*其他金属制品", "cnc加工件", "品名不命中，型号含 CNC；横向测试加工；写入测试加工入库单"),
        ("*集成电路*价外费用", "个", "含费用；同票有材料则跟随材料，否则默认横向材料"),
        ("*杂项*未知商品", "", "没有关键词且非实物，默认横向专用材料费；不再留未分类"),
    ]
    ex = []
    for name, spec, note in examples:
        remark, kw = _classify(rlist, name)
        ex.append([name, spec or "—", kw or "—", remark or "默认材料",
                   _dest(remark) if remark else _dest(""), note])
    _make_sheet(wb, "判定示例", "判定示例（品名优先；型号/规格只在品名没命中时兜底）",
                ["商品品名", "型号/规格（空白时兜底）", "命中关键词", "分类备注", "去向", "说明"],
                [42, 26, 16, 22, 30, 66], "7030A0", ex, row_height=40)

    # ---------------- 无法报销记录 ----------------
    rec_rows = []
    for i, rec in enumerate(records, 1):
        rec_rows.append([i, rec.get("关键词") or "",
                         rec.get("发票号码") or rec.get("来源发票") or "",
                         rec.get("品名") or "", rec.get("时间") or ""])
    if not rec_rows:
        rec_rows = [["—", "还没有记录", "", "", "点「记录未勾选为无法报销」并保存后追加到这里"]]
    _make_sheet(wb, "无法报销记录", "无法报销关键词记录（维护在「无法报销」规则里，全局共享）",
                ["序号", "关键词", "来源发票", "品名", "记录时间"],
                [8, 36, 26, 52, 22], "808080", rec_rows, row_height=30)

    # ---------------- 注意事项 ----------------
    notes = [
        [1, "先品名，后型号兜底", "规则只匹配品名；品名没命中时，型号/规格含 cnc加工件/3D打印/定制/亚克力等归横向测试加工。"],
        [2, "分类顺序", "无法报销 → 横向测试 → 核心板卡（开发板/开关电源/转接板/电路板）→ 线材接插件开关 → 其他横向 → 纵向专用。"],
        [3, "测试加工单独入库", "CNC/3D打印/亚克力/云服务/测试检测等归横向测试加工，进入横向测试加工入库单，不并进材料单。"],
        [4, "鼠标 vs 键盘", "鼠标在无法报销；键盘仍是横向专用材料，写入材料入库单。"],
        [5, "无法报销的维护方式", "右键加入/删除或记录按钮修改「无法报销」规则，修改后自动更新本 xlsx，保留之前关键词。"],
        [6, "四份入库单", "横向专用材料、纵向专用材料、横向测试加工、纵向测试加工各一份，对应主界面四类。"],
        [7, "实体材料不是规则", "空白实物的兜底备注为「实体材料」，不写进关键词规则；金额计入横向专用材料费并写入材料入库单。"],
        [8, "空白默认材料", "未命中关键词且不是实物的商品，默认横向专用材料费；系统不再保留「未分类」。"],
        [9, "同票价外费用", "同票有专用材料时跟随材料（横向/纵向）；无材料时默认横向材料。"],
        [10, "本文件是导出快照", "程序实际读取 分类规则.json；改本 xlsx 不会改变判断。"],
        [11, "耗材例外", "抛光液、光敏树脂、打印树脂、3D打印耗材、打印耗材等实体耗材按横向专用材料，不按3D打印服务。"],
        [12, "线材/接插件/开关大类", "软排线、连接器、端子、排针/排母、插头/插座、公头/母头、XT30/XT60/JST、FPC/FFC、开关/按钮/继电器等按横向专用，不再只匹配“电线”。"],
        [13, "核心板卡例外", "开发板、开关电源、转接板、电路板、PCB、传感器等即使名称带排针/排线/开关，也仍归纵向。"],
        [14, "低价偏好", "单项价税合计低于20元的纵向材料默认转横向；电机/步进/轴承/同步带/同步轮/齿轮/开发板/集成电路/传感器/转接板/开关电源等核心件保留纵向。"],
        [15, "螺丝与串口线", "螺丝/螺母/铜柱等紧固件不论价格都归横向；规格里的串口线/连接线/排线也按线材归横向，不因品名“电子模块”归纵向。"],
    ]
    _make_sheet(wb, "注意事项", "注意事项与常见误区",
                ["编号", "主题", "说明"], [8, 26, 110], "808080", notes,
                row_height=50)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    wb.save(out_path)
    return {"path": out_path, "rules": len(rlist), "keywords": kw_total,
            "records": len(records), "sheets": len(wb.sheetnames)}
