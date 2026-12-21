# -*- coding: utf-8 -*-
# SPDX-FileCopyrightText: 2026 Jake-Ranch and contributors
# SPDX-License-Identifier: MIT
"""
发票提取核心.py —— 从 PDF 电子发票里提取结构化信息（只读发票，不写 Word）

来源
====
从早期版本的单文件脚本中的 `parse_invoice()` 抽取整理而来，
去掉全部 python-docx / 填表逻辑，只保留"把发票读成数据"的部分，
供 `发票信息提取工具.py`（图形界面）和命令行共用。

支持版式
========
1. 全电发票（电子发票（普通发票）/（增值税专用发票））—— 595×397pt 横版，目前最主流；
2. 旧版增值税电子普通发票 —— 表头为"货物或应税劳务、服务名称"，如广东代开票；
3. 多页 / 合并 PDF —— 逐页解析，每页各自成为一张发票；同一张票跨页时自动合并。

提取字段
========
发票号码 / 发票代码 / 开票日期 / 购买方(名称+税号) / 销售方(名称+税号) /
价税合计(分) / 价税合计大写 / 行项目列表
行项目: 品名 / 规格型号 / 单位 / 数量 / 单价 / 金额(不含税) / 税率 / 税额 / 小计

算法（按版式坐标）
==================
    page.get_text("words") → 每个词 (x0, y0, x1, y1, text)
    → 按 y 聚成"视觉行"（同一行基线可能差几 pt）
    → 按 x0 落到"列"（全电发票列边界见 COL_SPLITS，旧版见 COL_SPLITS_OLD）
    → 表头行(项目名称/规格型号) 与 表尾行(合计/价税合计) 之间 = 商品明细
    → 折扣行（负数金额）并回上一个商品；名称折行拼回原项目
    → 发票号码 = 右上角 20 位数字（旧版 8 位）；日期 = "YYYY年MM月DD日"
    → 价税合计 = "价税合计" 行右侧的 ¥ 金额，并与"逐行金额+税额"交叉校验

金额一律用"分"(int) 表示，避免浮点误差。
"""

from __future__ import annotations

import csv
import datetime
import json
import os
import re
import shutil
import time

try:  # PyMuPDF >= 1.24 同时提供 pymupdf / fitz 两个名字
    import pymupdf as fitz
except ImportError:  # pragma: no cover - 老版本 PyMuPDF
    import fitz  # type: ignore

APP_NAME = "发票信息提取"
APP_VERSION = "1.2"

# ----------------------------------------------------------------------------
# 版式常量
# ----------------------------------------------------------------------------
LAYOUT_QUAN_DIAN = "全电发票"
LAYOUT_OLD_VAT = "旧版增值税发票"
LAYOUT_UNKNOWN = "未识别版式"

# 全电发票表体各列左边界 (单位 pt, 595×397 的 A5 横版) —— 39 张样本实测稳定
COL_SPLITS = [
    ("name", -1e9, 115.0),      # 项目名称（含 *税收分类* 前缀）
    ("spec", 115.0, 180.0),     # 规格型号
    ("unit", 180.0, 255.0),     # 单位
    ("qty", 255.0, 293.0),      # 数量
    ("price", 293.0, 390.0),    # 单价
    ("amount", 390.0, 440.0),   # 金额(不含税)
    ("rate", 440.0, 520.0),     # 税率/征收率
    ("tax", 520.0, 1e9),        # 税额
]

# 旧版增值税电子普通发票（"货物或应税劳务、服务名称" 表头）的列边界
COL_SPLITS_OLD = [
    ("name", -1e9, 185.0),
    ("spec", 185.0, 245.0),
    ("unit", 245.0, 295.0),
    ("qty", 295.0, 350.0),
    ("price", 350.0, 420.0),
    ("amount", 420.0, 480.0),
    ("rate", 480.0, 530.0),
    ("tax", 530.0, 1e9),
]

COL_CN = {
    "name": "品名",
    "spec": "型号（规格）",
    "unit": "单位",
    "qty": "数量",
    "price": "单价",
    "amount": "金额（不含税）",
    "rate": "税率",
    "tax": "税额",
    "subtotal": "金额小计",
}

# 识别"商品表头行"的关键词：全电发票 / 旧版增值税发票
HEADER_STD = ("项目名称", "规格型号")
HEADER_OLD = ("货物或应税劳务", "服务名称", "规格型号")

# 分类规则文件（放在程序旁边或用户配置目录里可覆盖内置默认）
CLASSIFY_FILE = "分类规则.json"
BLACKLIST_FILE = "无法报销关键词.json"
NON_REIMBURSABLE_REMARK = "无法报销"
ENTITY_MATERIAL_REMARK = "实体材料"
MATERIAL_REMARKS = {"横向专用材料费", "纵向专用材料费", ENTITY_MATERIAL_REMARK}
_INVOICE_CHARGES = ("价外费用",)

# 空白实物兜底：只用于「分类规则完全没命中」的商品。
# 有明确单位时优先看单位；名称里出现明显的服务/资料词时，不按实物处理。
_SERVICE_UNITS = {
    "项", "次", "份", "页", "人天", "人日", "小时", "机时", "台时",
    "天", "月", "年", "gb", "tb", "mb",
}
_PHYSICAL_UNITS = {
    "件", "个", "只", "台", "套", "块", "根", "米", "卷", "包", "箱", "盒",
    "瓶", "支", "把", "副", "对", "组", "片", "条", "张", "本", "册", "批",
    "pcs", "pc", "set", "sets", "kg", "g", "l", "ml", "吨", "升", "cm", "mm",
}
_VIRTUAL_NAME = (
    "服务", "费用", "软件", "系统", "平台", "云服务", "云平台", "云计算", "云存储",
    "数据库", "数据服务", "数据分析", "数据处理", "数据采集", "数据集",
    "资料", "文档", "报告", "图纸", "文献", "论文", "专利",
    "授权", "许可", "账号", "账户", "会员", "订阅", "课程", "培训", "会议", "差旅",
    "网络服务", "网络费", "流量", "存储空间", "算力", "机时", "工时", "人天", "人日",
    "技术咨询", "技术服务", "技术开发", "技术转让",
    "检测服务", "检测费", "运输费", "运输服务", "快递费", "快递服务",
    "租赁费", "租赁服务", "安装费", "安装服务", "调试费", "调试服务",
    "设计费", "设计服务", "开发费", "开发服务",
    "加工费", "加工服务", "测试费", "测试服务", "测试加工",
)
_PHYSICAL_NAME = (
    "材料", "器件", "元件", "零件", "螺丝", "螺钉", "螺栓", "螺母", "垫片", "弹簧",
    "轴承", "电机", "马达", "舵机", "齿轮", "传感器", "模块", "电源", "电池",
    "电路", "芯片", "线路", "电缆", "电线", "数据线", "连接器", "端子", "插头",
    "插座", "开关", "继电器", "驱动器", "导轨", "滑块", "丝杆", "皮带", "轮",
    "轴", "阀", "泵", "管", "板", "片", "膜", "胶", "粉", "丝", "棒", "块",
    "镜", "灯", "工具", "耗材", "样品", "试剂", "气体", "液体", "金属", "塑料",
    "陶瓷", "玻璃", "纸", "箱", "盒", "瓶", "夹具", "支架", "接头", "云台",
    "相机", "镜头", "麦克风", "存储卡", "硬盘", "服务器", "推杆", "针头",
    "烙铁", "焊锡", "锡浆", "助焊", "保养套装", "套装",
)


def _norm_token(value) -> str:
    return re.sub(r"\s+", "", str(value or "")).lower()


def is_summary_item(item: dict) -> bool:
    """识别旧版发票被误当成商品的「合 / 合计」表尾行。"""
    name = _norm_token(item.get("name"))
    spec = _norm_token(item.get("spec"))
    return name in ("合", "合计") and (not spec or spec in ("计", "合计"))


def is_physical_item(name, unit) -> bool:
    """粗判空白商品是不是实物；保守：明显是服务/资料时不当实物。"""
    nm = _norm_token(name)
    un = _norm_token(unit)
    if not nm:
        return False
    if any(v in nm for v in _VIRTUAL_NAME):
        return False
    if un in _SERVICE_UNITS:
        return False
    if un in _PHYSICAL_UNITS:
        return True
    return any(p in nm for p in _PHYSICAL_NAME)


_PHYSICAL_SPEC_KEYWORDS = (
    "cnc", "加工件", "3d打印", "三维打印", "定制", "亚克力",
    ".step", ".stp", ".igs", ".iges", "step文件", "stp文件",
)
# 这些是“3D打印”相关但本身是实体耗材，不是打印服务；必须先于测试加工规则
_MATERIAL_EXCEPTIONS = ("抛光液", "光敏树脂", "打印树脂", "3d打印耗材", "打印耗材")
# 核心板卡/电源类：即使带排针/排线/开关字样，也仍归纵向核心器件
_VERTICAL_CORE_KEYWORDS = (
    "开发板", "开发模块", "电路板", "pcb", "转接板", "扩展板", "驱动板",
    "单片机", "芯片", "传感器", "开关电源", "电源模块",
)
# 线材/接插件/开关这一“电子配套件”大类，优先归横向专用材料
_HORIZONTAL_PART_KEYWORDS = (
    "电线", "电缆", "线材", "导线", "线束", "电源线", "信号线", "数据线",
    "连接线", "转接线", "延长线", "端子线", "排线", "软排线", "扁平排线",
    "fpc", "ffc", "杜邦线", "串口线",
    "连接器", "接插件", "端子", "排针", "排母", "针座", "胶壳",
    "插头", "插座", "公头", "母头", "转接头", "插针",
    "开关", "按钮", "按键", "船型", "微动", "拨动", "翘板", "钮子", "继电器",
    "xt30", "xt60", "jst", "awg",
    "螺丝", "螺钉", "螺栓", "螺杆", "螺柱", "螺母", "螺帽", "铜柱",
    "垫片", "垫圈", "弹簧", "卡簧", "销钉", "铆钉", "自攻", "紧固件",
)
# 价格很低时一般不可能是核心纵向件；但这些核心词仍保留纵向
_LOW_PRICE_CENTS = 2000
_STRONG_VERTICAL_KEYWORDS = (
    "开发板", "开发模块", "电路板", "pcb", "转接板", "扩展板", "驱动板", "驱动器",
    "单片机", "芯片", "集成电路", "传感器", "开关电源", "电源模块",
    "电机", "马达", "舵机", "步进", "减速机", "减速器", "齿轮", "同步带", "同步轮",
    "轴承", "联轴器", "丝杆", "导轨", "滑块", "皮带轮", "铝型材", "车架", "底盘",
    "支架", "机械件",
)


def effective_classify(name, unit, classify, spec="", subtotal_c=None):
    """分类规则结果 + 耗材例外 + 大类优先 + 低价偏好 + 空白实物兜底。"""
    if classify:
        nm = _norm_token(name)
        for k in _MATERIAL_EXCEPTIONS:
            if k in nm:
                return "横向专用材料费", "耗材：" + k
    rm, kw = classify(name) if classify else ("", None)
    # 核心板卡/开关电源 优先于“排针/排线/开关”等配套词；测试加工和无法报销不覆盖
    if (classify and not is_invoice_charge(name)
            and rm != NON_REIMBURSABLE_REMARK and "测试加工费" not in (rm or "")):
        nm = _norm_token(name)
        sp = _norm_token(spec)
        for k in _VERTICAL_CORE_KEYWORDS:
            if k in nm:
                return "纵向专用材料费", "核心器件：" + k
        # 核心纵向件优先于“排线/连接线/排针”等名称/规格里的配套词
        for k in _STRONG_VERTICAL_KEYWORDS:
            if k in nm:
                return "纵向专用材料费", "核心纵向：" + k
        part_text = nm + " " + sp
        for k in _HORIZONTAL_PART_KEYWORDS:
            if k in part_text:
                return "横向专用材料费", "线材/接插件/开关：" + k
        # 低于 20 元的纵向材料，默认先看横向；核心纵向件（电机/轴承/开发板等）保留纵向
        if rm == "纵向专用材料费" and subtotal_c is not None:
            try:
                low = 0 < int(subtotal_c) < _LOW_PRICE_CENTS
            except (TypeError, ValueError):
                low = False
            if low and not is_invoice_charge(name) and not any(
                    k in nm for k in _STRONG_VERTICAL_KEYWORDS):
                return "横向专用材料费", "低价横向：" + str(int(subtotal_c))
    if rm:
        return rm, kw
    sp = _norm_token(spec)
    if any(k in sp for k in _PHYSICAL_SPEC_KEYWORDS):
        return "横向测试加工费", "型号：" + str(spec or "").strip()
    if is_physical_item(name, unit):
        return ENTITY_MATERIAL_REMARK, ENTITY_MATERIAL_REMARK
    return rm, kw


def is_invoice_charge(name) -> bool:
    """发票级附加费（如价外费用），不是独立商品。"""
    nm = _norm_token(name)
    return any(k in nm for k in _INVOICE_CHARGES)


def annotate_invoice_items(inv: dict, classify):
    """给同一张发票的明细做分类；空白商品默认横向专用材料费。

    「价外费用」这类发票级附费，若同票存在专用材料，则跟随材料类别；
    若没有材料，则和其他空白商品一样默认横向专用材料费。
    """
    items = [it for it in (inv.get("items") or []) if not is_summary_item(it)]
    if not classify:
        return [dict(it) for it in items]
    base = []
    for it in items:
        rm, kw = effective_classify(
            it.get("name") or "", it.get("unit") or "",
            classify, it.get("spec") or "", it.get("subtotal_c"))
        base.append((it, rm, kw))
    vertical = sum(int(it.get("subtotal_c") or 0) for it, rm, _kw in base
                   if rm == "纵向专用材料费")
    horizontal = sum(int(it.get("subtotal_c") or 0) for it, rm, _kw in base
                     if rm in ("横向专用材料费", ENTITY_MATERIAL_REMARK))
    if vertical <= 0 and horizontal <= 0:
        follow = None
    elif vertical > horizontal:
        follow = "纵向专用材料费"
    else:
        follow = "横向专用材料费"
    out = []
    for it, rm, kw in base:
        row = dict(it)
        if not rm:
            if follow and is_invoice_charge(it.get("name") or ""):
                row["_follow_remark"] = follow
                row["_follow_kw"] = "随票：" + follow
            else:
                row["_default_material"] = True
        out.append(row)
    return out


def effective_item_remark(item: dict, classify):
    """先按商品分类；随票附费跟随材料；其余空白默认横向材料。"""
    rm, kw = effective_classify(
        item.get("name") or "", item.get("unit") or "",
        classify, item.get("spec") or "", item.get("subtotal_c"))
    if rm:
        return rm, kw
    if item.get("_follow_remark"):
        return item["_follow_remark"], item.get("_follow_kw") or "随票材料"
    if item.get("_default_material"):
        return "横向专用材料费", "默认材料"
    return rm, kw


DEFAULT_CLASSIFY = {
    "_说明": ("按'品名'逐条匹配关键词(不区分大小写、子串匹配), 命中第一条规则就用它的'备注'。"
              "★ 一条都不命中时：若单位/品名判断为实物，备注写「实体材料」；其他空白默认「横向专用材料费」，"
              "系统不再保留未分类。规则顺序 = 优先级, 不要随意调换。"
              "★ 线材/接插件（连接器、端子、排线、串口线、杜邦线、插头、XT30、公母头、FPC/FFC）/螺丝等紧固件/开关/按钮/继电器等电子配套件归「横向专用材料费」；"
              "开发板/开关电源/转接板/电路板等核心板卡仍归纵向。"
              "★ CNC/3D打印/亚克力/定制/STEP/STP/IGS/IGES 3D定制文件等测试加工费统一归「横向测试加工费」，只统计；"
              "但抛光液、光敏树脂、打印耗材等实体耗材归「横向专用材料费」。"
              "测试加工费单独生成测试加工入库单，不并进材料入库单；"
              "★ 低价偏好：单项价税合计低于20元的纵向材料，默认转横向；但电机/步进/轴承/同步带/同步轮/齿轮/开发板/集成电路/传感器/转接板/开关电源等核心纵向件保留纵向。"
              "★「无法报销」规则必须放在最前面，命中后不会进入入库单，只会进无法报销列表。"),
    "默认备注": "",
    "规则": [
        {
            "备注": NON_REIMBURSABLE_REMARK,
            "说明": "私人用品/个人消费，不能报销；命中后从入库单剔除并自动锁定；记录按钮会持续追加关键词",
            "关键词": ["手机", "手机膜", "钢化膜", "鼠标"],
            "记录": [],
        },
        {
            "备注": "横向测试加工费",
            "说明": "服务器/云服务/3D打印/CNC/金属加工/亚克力定制/测试检测等，按测试加工费处理；只统计，不写入材料入库单",
            "关键词": [
                "服务", "服务器", "云服务", "云服务器", "算力",
                "技术服务", "技术服务费", "技术咨询",
                "3d打印", "三维打印", "打印服务", "打印产品", "打印抛光",
                "金属加工", "cnc", "cnc加工", "加工件", "加工费", "加工服务",
                "测试费", "测试服务", "测试加工", "检测费", "检测服务",
                "激光切割", "线切割", "钣金加工", "机加工",
                "亚克力", "定制", "定制件", "定制加工",
                ".step", ".stp", ".igs", ".iges", "step文件", "stp文件",
            ],
        },
        {
            "备注": "纵向测试加工费",
            "说明": "当前测试加工统一归横向测试；此类型保留为空，用于以后特殊纵向服务",
            "关键词": [],
        },
        {
            "备注": "横向专用材料费",
            "说明": ("偏日常/通用的实物材料，以及线材/接插件/开关等电子配套件。"
                     "⚠ 本规则排在'纵向专用材料费'之前: 否则'螺丝刀'会被'螺丝'抢先命中而误判"),
            "关键词": [
                "婚庆", "道具", "布", "帆布", "布艺", "印刷", "标贴", "贴纸", "标识", "logo",
                "电线", "电缆", "信号线", "数据线", "延长线", "线材", "导线", "线束",
                "电源线", "连接线", "转接线", "端子线", "排线", "软排线", "扁平排线",
                "fpc", "ffc", "杜邦线", "串口线", "连接器", "接插件", "端子", "排针", "排母",
                "针座", "胶壳", "插头", "插座", "公头", "母头", "转接头", "插针",
                "开关", "按钮", "按键", "船型", "微动", "拨动", "翘板", "钮子", "继电器",
                "xt30", "xt60", "jst", "awg",
                "螺丝", "螺钉", "螺栓", "螺杆", "螺柱", "螺母", "螺帽", "铜柱",
                "垫片", "垫圈", "弹簧", "卡簧", "销钉", "铆钉", "自攻", "紧固件",
                "键盘", "摄像头", "网卡", "排插",
                "日用杂品", "工艺品", "照明装置", "橡胶制品", "涂料",
                "非金属矿物制品", "化学试剂助剂",
                "手套", "刷子", "自喷漆", "油漆", "漏斗", "玻璃制品", "电烙铁",
                "胶带", "扎带", "抹布", "收纳",
                "钻头", "锉刀", "锯", "焊锡枪", "卡尺", "电路连接装置",
                "螺丝刀", "改锥", "扳手", "起子", "钳", "镊子", "锤子",
            ],
        },
        {
            "备注": "纵向专用材料费",
            "说明": "与科研机器人开发直接相关的实物材料 (紧固件/传动件/电子电气/结构件等)",
            "关键词": [
                "电机", "马达", "舵机", "步进", "减速机", "减速器", "齿轮", "轴承",
                "联轴器", "同步带", "丝杆", "导轨", "滑块", "皮带轮",
                "电子元件", "电子模块", "元器件", "电路板", "pcb", "芯片",
                "单片机", "开发板", "传感器", "驱动器", "驱动板",
                "电源", "转换器", "变压器", "稳压",
                "电位器", "电阻", "电容", "二极管", "三极管",
                "铝型材", "车架", "底盘", "支架", "机械件",
                "电池", "蓄电池",
            ],
        },
    ],
}

# 实物加工必须排在「服务」之前；有实物优先归材料，避免 CNC/3D打印/亚克力被「服务」抢走
_RULE_PRIORITY = ["无法报销", "横向测试加工费", "横向专用材料费",
                  "纵向测试加工费", "纵向专用材料费"]
DEFAULT_CLASSIFY["规则"].sort(
    key=lambda rule: _RULE_PRIORITY.index(rule.get("备注"))
    if rule.get("备注") in _RULE_PRIORITY else 99)

# ----------------------------------------------------------------------------
# 金额工具（分为最小单位，避免浮点误差）
# ----------------------------------------------------------------------------
_NUM_RE = re.compile(r"^[¥￥]?-?[\d,]+(?:\.\d+)?$")
_MONEY_RE = re.compile(r"^[¥￥]?-?[\d,]+\.\d{2}$")
_DATE_RE = re.compile(r"(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日")
_ID_RE = re.compile(r"^[0-9A-Z]{15,20}$")
_CN_UPPER_RE = re.compile(r"^[零壹贰叁肆伍陆柒捌玖拾佰仟万亿圆元角分整]{2,}$")


def to_cents(s) -> int | None:
    """把 '¥1,234.56' / '-8.85' 之类解析成"分"。无法解析返回 None。"""
    if s is None:
        return None
    t = str(s).strip().replace("¥", "").replace("￥", "").replace(",", "")
    t = t.replace(" ", "")
    if not t or not re.match(r"^-?\d+(?:\.\d+)?$", t):
        return None
    neg = t.startswith("-")
    if neg:
        t = t[1:]
    if "." in t:
        a, b = t.split(".", 1)
    else:
        a, b = t, ""
    b = (b + "00")[:2]
    v = int(a or "0") * 100 + int(b)
    return -v if neg else v


def fmt_money(cents: int | None) -> str:
    """分 → '1234.56' 两位小数。"""
    if cents is None:
        return ""
    neg = cents < 0
    c = abs(int(cents))
    s = "%d.%02d" % (c // 100, c % 100)
    return ("-" + s) if neg else s


def fmt_amount(cents: int | None) -> str:
    """分 → '¥1,234.56'（带千分位，界面/导出用）。"""
    if cents is None:
        return ""
    neg = cents < 0
    c = abs(int(cents))
    s = "{:,}.{:02d}".format(c // 100, c % 100)
    return ("-¥" + s) if neg else ("¥" + s)


def fmt_price(raw) -> str:
    """单价统一显示 2 位小数（发票上常印一长串 '709.141509433962'）。无法解析则原样返回。"""
    t = str(raw or "").strip()
    if not t:
        return ""
    c = to_cents(t)
    return fmt_money(c) if c is not None else t


_CN_DIGITS = "零壹贰叁肆伍陆柒捌玖"
_CN_UNITS = ("", "拾", "佰", "仟")
_CN_GROUPS = ("", "万", "亿", "万亿")


def _group_upper(g: int) -> str:
    """1..9999 → 组内中文大写 (如 1005 → 壹仟零伍)。"""
    seg = ""
    zero_pending = False
    for i in range(4):
        d = g % 10
        g //= 10
        if d == 0:
            if seg:
                zero_pending = True
        else:
            if zero_pending:
                seg = _CN_DIGITS[0] + seg
                zero_pending = False
            seg = _CN_DIGITS[d] + _CN_UNITS[i] + seg
    return seg


def _int_upper(n: int) -> str:
    """整数 → 中文大写 (壹佰贰拾叁)，遵循"零"的书写规则。"""
    if n <= 0:
        return ""
    groups = []
    gi = 0
    while n > 0:
        g = n % 10000
        n //= 10000
        if g:
            groups.append((gi, g, _group_upper(g)))
        gi += 1
    groups.reverse()
    out = ""
    for idx, (gi, gval, gtxt) in enumerate(groups):
        if idx > 0 and gval < 1000:
            out += _CN_DIGITS[0]
        out += gtxt + _CN_GROUPS[gi]
    return out


def rmb_upper(cents: int | None) -> str:
    """分 → 人民币中文大写，如 2787.52 → 贰仟柒佰捌拾柒圆伍角贰分。"""
    if cents is None:
        return ""
    neg = cents < 0
    cents = abs(int(cents))
    yuan, rem = divmod(cents, 100)
    jiao, fen = divmod(rem, 10)
    s = (_int_upper(yuan) + "圆") if yuan else ("零圆" if cents else "")
    if jiao == 0 and fen == 0:
        s += "整"
    elif jiao == 0:
        s += _CN_DIGITS[0] + _CN_DIGITS[fen] + "分"
    elif fen == 0:
        s += _CN_DIGITS[jiao] + "角整"
    else:
        s += _CN_DIGITS[jiao] + "角" + _CN_DIGITS[fen] + "分"
    if not s:
        s = "零圆整"
    return ("负" + s) if neg else s


# ----------------------------------------------------------------------------
# 版式：行 / 列
# ----------------------------------------------------------------------------
def _col_of(x0: float, splits) -> str | None:
    for name, lo, hi in splits:
        if lo <= x0 < hi:
            return name
    return None


def _group_lines(words) -> list:
    """把 words 按 y 聚成视觉行（同一行内字符的基线可能相差几个 pt）。"""
    rows = []
    for wd in sorted(words, key=lambda t: (round(t[1], 1), t[0])):
        for r in rows:
            if abs(r["y"] - wd[1]) < 4.5:
                r["items"].append(wd)
                break
        else:
            rows.append({"y": wd[1], "items": [wd]})
    rows.sort(key=lambda r: r["y"])
    for r in rows:
        r["items"].sort(key=lambda t: t[0])
    return rows


def _line_text(row) -> str:
    return "".join(it[4] for it in row["items"])


def _cols(row, splits) -> dict:
    """把一行 words 按列归类（每列按 x 排序后拼接）。"""
    out = {k: [] for k, _, _ in splits}
    out["_other"] = []
    for it in row["items"]:
        c = _col_of(it[0], splits)
        (out[c] if c else out["_other"]).append(it[4])
    return out


def _detect_table(lines) -> tuple:
    """找商品表头行 → (表头 y, 列边界, 版式)；找不到返回 (None, None, 未识别版式)。"""
    for r in lines:
        t = _line_text(r)
        if all(k in t for k in HEADER_STD):
            return r["y"], COL_SPLITS, LAYOUT_QUAN_DIAN
    for r in lines:
        t = _line_text(r)
        if "规格型号" in t and any(k in t for k in HEADER_OLD):
            return r["y"], COL_SPLITS_OLD, LAYOUT_OLD_VAT
    return None, None, LAYOUT_UNKNOWN


# ----------------------------------------------------------------------------
# 头部字段：发票号码 / 日期 / 购销方 / 税号
# ----------------------------------------------------------------------------
def _extract_invoice_no(lines) -> tuple:
    """返回 (发票号码, 发票代码)。"""
    no = code = ""
    # ① 全电发票：右上角 20 位数字
    for r in lines:
        for it in r["items"]:
            if it[0] > 470 and re.fullmatch(r"\d{20}", it[4].strip()):
                return it[4].strip(), ""
    # ② 旧版："发票号码：" 后面的 8~20 位数字
    for r in lines:
        t = _line_text(r)
        if "发票号码" in t:
            for it in r["items"]:
                v = it[4].strip()
                if re.fullmatch(r"\d{8,20}", v):
                    no = v
                    break
        if not code and "发票代码" in t:
            for it in r["items"]:
                v = it[4].strip()
                if re.fullmatch(r"\d{10,12}", v):
                    code = v
                    break
        if no and code:
            break
    return no, code


def _extract_date(lines) -> str:
    """开票日期 → 'YYYY-MM-DD'；优先右上角 (x>470)，其次"开票日期"那一行。"""
    for r in lines:
        if not any(it[0] > 470 for it in r["items"]):
            continue
        m = _DATE_RE.search(_line_text(r))
        if m:
            return "%04d-%02d-%02d" % (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    for r in lines:
        if "开票日期" not in _line_text(r).replace(" ", ""):
            continue
        m = _DATE_RE.search(_line_text(r))
        if m:
            return "%04d-%02d-%02d" % (int(m.group(1)), int(m.group(2)), int(m.group(3)))
    return ""


def _valid_party_name(s: str) -> bool:
    """过滤密码区乱码 / 标签 / 纯数字等"不像名称"的串。"""
    t = (s or "").strip()
    if not (2 <= len(t) <= 60):
        return False
    if any(ch in t for ch in "/\\<>*+=^~|_"):
        return False
    if re.fullmatch(r"[\d\s\-—.,;:：()（）]+", t):
        return False
    if t.endswith("：") or t.endswith(":"):
        return False
    if "识别号" in t or "地址" in t or "电话" in t or "开户行" in t:
        return False
    return True


def _extract_parties(lines) -> tuple:
    """
    提取 (购买方, 购买方税号, 销售方, 销售方税号)。
    思路：找"名称："标签右边的第一个词 —— 第一处=购买方，第二处=销售方；
    税号同理，找含"纳税人识别号/统一社会信用代码"那几行里的 15~20 位代码。
    这样全电发票（左右两栏）和旧版发票（上下两栏）都能用。
    """
    names = []      # (y, x, text)
    ids = []        # (y, x, text)
    for r in lines:
        its = r["items"]
        # ---- 名称 ----
        for i, it in enumerate(its):
            t = it[4].strip()
            if not t.endswith("：") and not t.endswith(":"):
                continue
            prev = "".join(x[4] for x in its[max(0, i - 3):i]).replace(" ", "")
            lab = (prev + t).replace(" ", "")
            if not (lab.endswith("名称：") or lab.endswith("名称:")):
                continue
            if "项目名称" in lab:
                continue
            for j in range(i + 1, len(its)):
                v = its[j][4].strip()
                if not v or v.endswith("：") or v.endswith(":"):
                    continue
                if v in ("（小写）", "(小写)", "（大写）", "(大写)"):
                    continue
                if _valid_party_name(v):
                    names.append((r["y"], its[j][0], v))
                break
        # ---- 税号 ----
        joined = "".join(it[4] for it in its).replace(" ", "")
        if "纳税人识别号" in joined or "统一社会信用代码" in joined:
            for it in its:
                v = it[4].strip()
                if _ID_RE.fullmatch(v):
                    ids.append((r["y"], it[0], v))

    names.sort(key=lambda t: (round(t[0], 1), t[1]))
    ids.sort(key=lambda t: (round(t[0], 1), t[1]))
    buyer = names[0][2] if names else ""
    seller = names[1][2] if len(names) > 1 else ""
    buyer_id = ids[0][2] if ids else ""
    seller_id = ids[1][2] if len(ids) > 1 else ""
    return buyer, buyer_id, seller, seller_id


# ----------------------------------------------------------------------------
# 价税合计
# ----------------------------------------------------------------------------
def _extract_total(lines, foot_y: float, splits) -> tuple:
    """返回 (价税合计(分), 票面大写)。"""
    # 表体之下、"备注"之上；备注行可能不在名称列（旧版），所以用"备注"二字整体判断
    y_end = 1e9
    for r in lines:
        if r["y"] <= foot_y:
            continue
        if "备注" in _line_text(r).replace(" ", ""):
            y_end = r["y"]
            break

    best = None
    for r in lines:
        if not (foot_y - 12.0 <= r["y"] < y_end):
            continue
        for it in r["items"]:
            # 金额列 x0∈[380,500) 的 ¥xx.xx，取最靠下的一个（即 价税合计）
            if _MONEY_RE.match(it[4]) and 380 <= it[0] < 500:
                best = it
    total = to_cents(best[4]) if best is not None else None

    # 兜底：直接找"价税合计"那一行最右边的金额（旧版/其它版式）
    if total is None:
        for r in lines:
            t = _line_text(r).replace(" ", "")
            if "价税合计" not in t and "（小写）" not in t and "(小写)" not in t:
                continue
            cands = [it for it in r["items"]
                     if _MONEY_RE.match(it[4]) and it[0] > 300]
            if cands:
                total = to_cents(max(cands, key=lambda it: it[0])[4])
                break

    # 票面大写（仅作交叉校验/展示）
    upper = ""
    grand_y = None
    for r in lines:
        if "价税合计" in _line_text(r).replace(" ", ""):
            grand_y = r["y"]
            break
    if grand_y is not None:
        for r in lines:
            if abs(r["y"] - grand_y) > 14:
                continue
            for it in r["items"]:
                if _CN_UPPER_RE.match(it[4].strip()):
                    upper = it[4].strip()
                    break
            if upper:
                break
    return total, upper


# ----------------------------------------------------------------------------
# 表体（商品明细）
# ----------------------------------------------------------------------------
def _extract_items(lines, hdr_y: float, foot_y: float, splits, join: str = "none") -> list:
    """
    逐行解析商品明细。
      · 有数量/单价 的行         → 新商品
      · 有金额但没数量/单价 且金额为正 → 新商品（如"批"为单位、数量栏留空的发票）
      · 负数金额行（折扣行）      → 并回上一个商品
      · 既没数量也没金额的行      → 折行续行，拼回上一个商品的名称
    """
    sep = "\n" if join == "newline" else ""
    entries = []
    cur = None
    skip_cont = False
    for r in lines:
        if not (hdr_y + 1 < r["y"] < foot_y - 1.0):
            continue
        c = _cols(r, splits)
        name = "".join(c["name"]).strip()
        spec = "".join(c["spec"]).strip()
        unit = "".join(c["unit"]).strip()
        qty = "".join(c["qty"]).strip()
        price = "".join(c["price"]).strip()
        amount = "".join(c["amount"]).strip()
        rate = "".join(c["rate"]).strip()
        tax = "".join(c["tax"]).strip()

        amount_c = to_cents(amount)
        tax_c = to_cents(tax)
        has_money = bool(amount or tax)
        has_qty = bool(qty or price)
        positive = (amount_c or 0) > 0 or (tax_c or 0) > 0
        negative = (amount_c is not None and amount_c < 0) or (tax_c is not None and tax_c < 0)

        def _new():
            return {
                "name": name, "spec": spec, "unit": unit, "qty": qty, "price": price,
                "amount_c": amount_c, "tax_c": tax_c, "rate": rate,
                "amount_raw": amount, "tax_raw": tax, "lines": 1,
            }

        if has_qty:
            cur = _new()
            entries.append(cur)
            skip_cont = False
        elif has_money and cur is not None and negative:
            # 折扣行（同一商品的负数行）：金额/税额并入上一个商品，名称不重复累加
            if amount_c is not None:
                cur["amount_c"] = (cur["amount_c"] or 0) + amount_c
            if tax_c is not None:
                cur["tax_c"] = (cur["tax_c"] or 0) + tax_c
            cur["lines"] += 1
            skip_cont = True
        elif name and positive:
            # 没数量/单价、但有正金额的独立商品行
            cur = _new()
            entries.append(cur)
            skip_cont = False
        elif has_money and cur is not None:
            # 没名字的金额行（极少见）→ 当折扣处理
            if amount_c is not None:
                cur["amount_c"] = (cur["amount_c"] or 0) + amount_c
            if tax_c is not None:
                cur["tax_c"] = (cur["tax_c"] or 0) + tax_c
            cur["lines"] += 1
            skip_cont = True
        elif cur is not None and not skip_cont:
            # 折行续行：直接拼接回原串
            if name:
                cur["name"] += sep + name
            if spec:
                cur["spec"] += sep + spec
            if unit and not cur["unit"]:
                cur["unit"] = unit

    for e in entries:
        e["subtotal_c"] = (e["amount_c"] or 0) + (e["tax_c"] or 0)
    return entries


# ----------------------------------------------------------------------------
# 单页解析
# ----------------------------------------------------------------------------
def _parse_page(doc, pno: int, join: str = "none") -> dict:
    """解析 PDF 的第 pno 页（0 起）。返回页级记录。"""
    page = doc[pno]
    words = page.get_text("words")
    lines = _group_lines(words)

    rec = {
        "page": pno + 1,
        "is_invoice": False,
        "layout": LAYOUT_UNKNOWN,
        "invoice_no": "",
        "invoice_code": "",
        "date": "",
        "buyer": "",
        "buyer_id": "",
        "seller": "",
        "seller_id": "",
        "total": None,
        "total_upper": "",
        "items": [],
        "warnings": [],
        "has_text": bool(words),
    }

    # ---- 头部字段（即使版式不认识也尽量拿到） ----
    no, code = _extract_invoice_no(lines)
    rec["invoice_no"], rec["invoice_code"] = no, code
    rec["date"] = _extract_date(lines)
    buyer, buyer_id, seller, seller_id = _extract_parties(lines)
    rec["buyer"], rec["buyer_id"] = buyer, buyer_id
    rec["seller"], rec["seller_id"] = seller, seller_id

    # 兜底：确实是浙江大学的票，但没识别出税号 → 用学校统一税号
    if rec["buyer"] == "浙江大学" and not rec["buyer_id"]:
        rec["buyer_id"] = "12100000470095016Q"

    # ---- 表体定位 ----
    hdr_y, splits, layout = _detect_table(lines)
    rec["layout"] = layout
    if hdr_y is None:
        rec["is_invoice"] = bool(no or rec["date"])
        if rec["has_text"]:
            rec["warnings"].append("未找到商品表头（项目名称/规格型号），版式暂不支持，明细未提取")
        return rec

    # 表尾：合计行 / 价税合计行里靠上的那条
    tot_y = grand_y = None
    for r in lines:
        if r["y"] <= hdr_y:
            continue
        nm = "".join(_cols(r, splits)["name"]).replace(" ", "")
        if tot_y is None and nm == "合计":
            tot_y = r["y"]
        if grand_y is None and "价税合计" in _line_text(r).replace(" ", ""):
            grand_y = r["y"]
        if tot_y is not None and grand_y is not None:
            break
    if tot_y is None and grand_y is None:
        foot_y = 1e9
        rec["warnings"].append("未找到'合计/价税合计'行，明细范围可能不准")
    else:
        foot_y = min([y for y in (tot_y, grand_y) if y is not None])

    # ---- 价税合计 ----
    rec["total"], rec["total_upper"] = _extract_total(lines, foot_y, splits)

    # ---- 表体 ----
    rec["items"] = _extract_items(lines, hdr_y, foot_y, splits, join)

    # ---- 校验 ----
    rec["is_invoice"] = True
    if rec["total"] is not None:
        s = sum(e["subtotal_c"] for e in rec["items"])
        if s != rec["total"]:
            rec["warnings"].append(
                "逐行相加 %s 与票面价税合计 %s 不一致（差 %s）"
                % (fmt_money(s), fmt_money(rec["total"]), fmt_money(s - rec["total"])))
    if rec["buyer"] and rec["buyer"] != "浙江大学":
        rec["warnings"].append("购买方不是浙江大学：%s" % rec["buyer"])
    return rec


# ----------------------------------------------------------------------------
# 整份 PDF
# ----------------------------------------------------------------------------
def _new_invoice(pg: dict, path: str) -> dict:
    return {
        "file": os.path.basename(path),
        "path": path,
        "pages": [pg["page"]],
        "page_count": 0,
        "layout": pg["layout"],
        "invoice_no": pg["invoice_no"],
        "invoice_code": pg["invoice_code"],
        "date": pg["date"],
        "buyer": pg["buyer"],
        "buyer_id": pg["buyer_id"],
        "seller": pg["seller"],
        "seller_id": pg["seller_id"],
        "total": pg["total"],
        "total_upper": pg["total_upper"],
        "items": list(pg["items"]),
        "warnings": list(pg["warnings"]),
    }


def _merge_page(inv: dict, pg: dict) -> None:
    for k in ("invoice_no", "invoice_code", "date", "buyer", "buyer_id",
              "seller", "seller_id", "total_upper", "layout"):
        if not inv.get(k) and pg.get(k):
            inv[k] = pg[k]
    if pg["total"] is not None:
        inv["total"] = pg["total"]
    # 续页只保留"版式/不一致"类提示；页级的"未识别购买方"等由合并后的发票统一判断
    for w in pg["warnings"]:
        if w.startswith(("未识别", "未解析到", "未找到")):
            continue
        if w not in inv["warnings"]:
            inv["warnings"].append(w)
    inv["items"].extend(pg["items"])
    inv["pages"].append(pg["page"])


def _finalize_invoice(inv: dict) -> None:
    """合并后统一补齐提示，避免多页票每页各报一遍。"""
    ws = inv["warnings"]

    def add(msg):
        if msg not in ws:
            ws.append(msg)

    if inv["total"] is None:
        add("未解析到价税合计（小写）")
    if not inv["items"]:
        add("未解析到商品明细")
    if not inv["invoice_no"]:
        add("未识别发票号码")
    if not inv["buyer"]:
        add("未识别购买方")
    elif inv["buyer"] != "浙江大学":
        add("购买方不是浙江大学：%s" % inv["buyer"])
    if not inv["seller"]:
        add("未识别销售方")
    if inv["total"] is not None and inv["items"]:
        s = sum(e["subtotal_c"] for e in inv["items"])
        if s != inv["total"]:
            msg = ("逐行相加 %s 与票面价税合计 %s 不一致（差 %s）"
                   % (fmt_money(s), fmt_money(inv["total"]), fmt_money(s - inv["total"])))
            if not any("逐行相加" in w for w in ws):
                ws.append(msg)


def parse_pdf(path: str, join: str = "none") -> tuple:
    """
    解析一份 PDF（可含多张发票 / 多页）。
    返回 (发票列表, 说明)。说明在"整份都没识别出发票"时给出原因。
    """
    doc = fitz.open(path)
    try:
        pages = [_parse_page(doc, i, join) for i in range(doc.page_count)]
    finally:
        doc.close()

    invoices = []
    cur = None
    skipped = []
    for pg in pages:
        if not pg["is_invoice"]:
            skipped.append(pg)
            continue
        start_new = False
        if cur is None:
            start_new = True
        elif pg["invoice_no"] and cur["invoice_no"] and pg["invoice_no"] != cur["invoice_no"]:
            start_new = True          # 换了发票号码 → 新的一张
        elif pg["invoice_no"] and not cur["invoice_no"] and (cur["items"] or cur["total"] is not None):
            start_new = True
        elif pg["total"] is not None and cur["total"] is not None:
            start_new = True          # 两页都有价税合计 → 不可能是同一张
        elif pg["items"] and cur["total"] is not None:
            start_new = True          # 上一张已经"结账"，这页又是新表体
        if start_new:
            cur = _new_invoice(pg, path)
            invoices.append(cur)
        else:
            _merge_page(cur, pg)

    for inv in invoices:
        inv["page_count"] = len(inv["pages"])
        _finalize_invoice(inv)

    note = ""
    if not invoices:
        if not pages:
            note = "PDF 里没有页面"
        elif not any(p["has_text"] for p in pages):
            note = "PDF 是扫描图片，没有可提取的文字（不是电子发票）"
        else:
            note = "未识别出发票（没有发票号码/开票日期/商品表头）"
    return invoices, note


def parse_many(paths, progress=None, join: str = "none") -> dict:
    """
    批量解析。paths 里可以是 PDF 文件或文件夹（只扫本层 *.pdf）。
    返回 {"invoices": [...], "files": [...], "failed": [...], "ignored": [...]}
    """
    files, ignored = [], []
    for p in paths:
        p = os.path.abspath(str(p))
        if os.path.isdir(p):
            names = sorted(os.listdir(p))
            subdirs = [n for n in names if os.path.isdir(os.path.join(p, n))]
            for n in names:
                if n.lower().endswith(".pdf"):
                    files.append(os.path.join(p, n))
            if subdirs:
                ignored.append((p, subdirs))
        elif p.lower().endswith(".pdf") and os.path.isfile(p):
            files.append(p)
    # 去重且保持顺序
    seen, uniq = set(), []
    for f in files:
        k = os.path.normcase(os.path.abspath(f))
        if k not in seen:
            seen.add(k)
            uniq.append(f)
    files = uniq

    invoices, failed, per_file = [], [], []
    for i, f in enumerate(files, 1):
        try:
            invs, note = parse_pdf(f, join=join)
        except Exception as e:                      # noqa: BLE001
            failed.append({"file": os.path.basename(f), "path": f, "error": str(e)})
            per_file.append({"file": os.path.basename(f), "path": f, "count": 0,
                             "note": "解析失败：%s" % e})
            if progress:
                progress(i, len(files), f, None)
            continue
        invoices.extend(invs)
        per_file.append({"file": os.path.basename(f), "path": f,
                         "count": len(invs), "note": note})
        if progress:
            progress(i, len(files), f, len(invs))
    return {"invoices": invoices, "files": files, "per_file": per_file,
            "failed": failed, "ignored": ignored}


# ----------------------------------------------------------------------------
# 发票 → 平铺明细行 / 统计
# ----------------------------------------------------------------------------
def invoice_amount(inv: dict) -> int:
    """一张发票的价税合计（票面优先，缺失时用逐行相加）。"""
    if inv.get("total") is not None:
        return int(inv["total"])
    return sum(int(it.get("subtotal_c") or 0) for it in inv.get("items") or [])


def invoice_base(inv: dict) -> tuple:
    """一张发票的 (不含税金额, 税额)。"""
    a = sum(int(it.get("amount_c") or 0) for it in inv.get("items") or [])
    t = sum(int(it.get("tax_c") or 0) for it in inv.get("items") or [])
    return a, t


def source_label(inv: dict) -> str:
    """来源显示：单页文件只写文件名，多页写 '文件（第1-2页）'。"""
    pgs = inv.get("pages") or []
    if len(pgs) <= 1:
        return inv["file"]
    if pgs == list(range(pgs[0], pgs[0] + len(pgs))):
        return "%s（第%d-%d页）" % (inv["file"], pgs[0], pgs[-1])
    return "%s（第%s页）" % (inv["file"], ",".join(str(p) for p in pgs))


def flatten_rows(invoices, classify=None) -> list:
    """把发票明细摊平成"一个商品一行"，用于表格和导出。"""
    rows = []
    n = 0
    for inv in invoices:
        for it in annotate_invoice_items(inv, classify):
            n += 1
            rm, kw = effective_item_remark(it, classify)
            rows.append({
                "index": n,
                "invoice_no": inv.get("invoice_no") or "",
                "date": inv.get("date") or "",
                "buyer": inv.get("buyer") or "",
                "seller": inv.get("seller") or "",
                "name": it.get("name") or "",
                "spec": it.get("spec") or "",
                "unit": it.get("unit") or "",
                "qty": it.get("qty") or "",
                "price": it.get("price") or "",
                "amount": it.get("amount_c"),
                "rate": it.get("rate") or "",
                "tax": it.get("tax_c"),
                "subtotal": it.get("subtotal_c"),
                "remark": rm,
                "matched": kw,
                "file": inv.get("file") or "",
                "path": inv.get("path") or "",
                "source": source_label(inv),
                "page": ",".join(str(p) for p in (inv.get("pages") or [])),
                "layout": inv.get("layout") or "",
            })
    return rows


def summarize(invoices) -> dict:
    total = sum(invoice_amount(i) for i in invoices)
    base = tax = 0
    for i in invoices:
        a, t = invoice_base(i)
        base += a
        tax += t
    items = sum(1 for i in invoices for it in (i.get("items") or [])
                if not is_summary_item(it))
    unknown = sum(1 for i in invoices if not i.get("items"))
    return {"count": len(invoices), "items": items, "total": total,
            "base": base, "tax": tax, "no_items": unknown}


def find_duplicates(invoices) -> dict:
    """发票号码重复的发票：{号码: [发票, ...]}（号码为空的不算）。"""
    seen = {}
    for inv in invoices:
        no = (inv.get("invoice_no") or "").strip()
        if not no:
            continue
        seen.setdefault(no, []).append(inv)
    return {k: v for k, v in seen.items() if len(v) > 1}


def parse_date_value(value):
    """发票日期/用户输入的日期 → datetime.date；解析不了返回 None。"""
    s = str(value or "").strip()
    if not s:
        return None
    s = (s.replace("年", "-").replace("月", "-").replace("日", "")
           .replace("/", "-").replace(".", "-").strip())
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%Y%m%d"):
        try:
            return datetime.datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def dedup_invoices(invoices) -> tuple:
    """按发票号码去重，保留信息最全的一张（明细多 > 金额大 > 警告少）。

    返回 (保留列表, 被移除列表)，保留列表顺序按发票第一次出现的顺序。
    没有发票号码的发票不去重（无法判断）。
    """
    def quality(inv):
        return (len(inv.get("items") or []),
                invoice_amount(inv) or 0,
                -len(inv.get("warnings") or []))

    kept, index, removed = [], {}, []
    for inv in invoices:
        no = (inv.get("invoice_no") or "").strip()
        if not no:
            kept.append(inv)
            continue
        if no not in index:
            index[no] = len(kept)
            kept.append(inv)
            continue
        old = kept[index[no]]
        if quality(inv) > quality(old):
            kept[index[no]] = inv
            removed.append(old)
        else:
            removed.append(inv)
    return kept, removed


def filter_invoices_by_date(invoices, start_date, end_date=None) -> tuple:
    """只保留开票日期在 [start_date, end_date] 内的发票。

    参数可以是 datetime.date 或 YYYY-MM-DD 字符串；start_date=None 表示不限。
    日期为空/解析不了的发票：只要设了日期范围就排除。
    返回 (保留列表, 被移除列表)。
    """
    if isinstance(start_date, str):
        start_date = parse_date_value(start_date)
    if isinstance(end_date, str):
        end_date = parse_date_value(end_date)
    if start_date is None and end_date is None:
        return list(invoices), []

    kept, removed = [], []
    for inv in invoices:
        d = parse_date_value(inv.get("date"))
        if d is None:
            removed.append(inv)
        elif start_date is not None and d < start_date:
            removed.append(inv)
        elif end_date is not None and d > end_date:
            removed.append(inv)
        else:
            kept.append(inv)
    return kept, removed


# ----------------------------------------------------------------------------
# 分类规则
# ----------------------------------------------------------------------------
def _normalize_rules(data) -> dict:
    if not isinstance(data, dict) or not isinstance(data.get("规则"), list):
        raise ValueError("分类规则结构不对")
    return data


def load_classify_rules(folder: str | None) -> tuple:
    """读取 folder/分类规则.json；不存在则写入内置默认。返回 (规则, 路径|None)。"""
    if not folder:
        return DEFAULT_CLASSIFY, None
    path = os.path.join(folder, CLASSIFY_FILE)
    if not os.path.isfile(path):
        try:
            os.makedirs(folder, exist_ok=True)
            with open(path, "w", encoding="utf-8") as fp:
                json.dump(DEFAULT_CLASSIFY, fp, ensure_ascii=False, indent=2)
            return DEFAULT_CLASSIFY, path
        except OSError:
            return DEFAULT_CLASSIFY, None
    try:
        with open(path, "r", encoding="utf-8-sig") as fp:
            return _normalize_rules(json.load(fp)), path
    except Exception:                              # noqa: BLE001
        return DEFAULT_CLASSIFY, path


def save_classify_rules(folder: str, rules: dict) -> str:
    """保存分类规则；覆盖前自动备份。返回路径。"""
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, CLASSIFY_FILE)
    if os.path.isfile(path):
        try:
            shutil.copy2(path, path + ".bak_" + time.strftime("%Y%m%d-%H%M%S"))
        except OSError:
            pass
    with open(path, "w", encoding="utf-8") as fp:
        json.dump(rules, fp, ensure_ascii=False, indent=2)
    return path


def make_classifier(rules: dict):
    """品名 → (备注, 命中关键词|None)。规则顺序 = 优先级，命中即返回。"""
    compiled = []
    for r in rules.get("规则", []):
        remark = str(r.get("备注", "")).strip()
        kws = [str(k).strip().lower() for k in (r.get("关键词") or []) if str(k).strip()]
        if remark and kws:
            compiled.append((remark, kws))
    default = str(rules.get("默认备注", "")).strip()

    def classify(name: str) -> tuple:
        low = str(name or "").lower()
        for remark, kws in compiled:
            for k in kws:
                if k in low:
                    return remark, k
        return default, None

    return classify


# ----------------------------------------------------------------------------
# 手动记录的「无法报销」关键词（下次自动锁定/不勾选）
# ----------------------------------------------------------------------------
def _empty_blacklist() -> dict:
    return {"_说明": "手动记录为无法报销的商品关键词；命中后发票自动不勾选（锁定），"
                     "要勾选需在工具里确认。", "关键词": [], "记录": []}


def load_blacklist(folder: str | None) -> dict:
    if not folder:
        return _empty_blacklist()
    path = os.path.join(folder, BLACKLIST_FILE)
    if not os.path.isfile(path):
        return _empty_blacklist()
    try:
        with open(path, "r", encoding="utf-8-sig") as fp:
            data = json.load(fp)
        if not isinstance(data, dict):
            return _empty_blacklist()
        data.setdefault("_说明", _empty_blacklist()["_说明"])
        data["关键词"] = blacklist_keywords(data)
        data.setdefault("记录", [])
        return data
    except Exception:                                # noqa: BLE001
        return _empty_blacklist()


def save_blacklist(folder: str, data: dict) -> str:
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, BLACKLIST_FILE)
    with open(path, "w", encoding="utf-8") as fp:
        json.dump(data, fp, ensure_ascii=False, indent=2)
    return path


def blacklist_keywords(data) -> list:
    if isinstance(data, dict):
        data = data.get("关键词") or []
    out, seen = [], set()
    for k in data or []:
        s = str(k or "").strip()
        if s and s.lower() not in seen:
            seen.add(s.lower())
            out.append(s)
    return out


def keyword_from_name(name) -> str:
    """从商品名生成建议关键词：去掉开头的 *分类*，压缩空白。"""
    s = str(name or "").strip()
    s = re.sub(r"^\*[^*]+\*", "", s).strip()
    s = re.sub(r"\s+", " ", s)
    return s or str(name or "").strip()


def blacklist_matches(inv: dict, keywords) -> list:
    """发票里命中记录关键词的商品关键词列表。"""
    kws = blacklist_keywords(keywords)
    if not kws:
        return []
    text = " ".join(
        "%s %s" % (it.get("name") or "", it.get("spec") or "")
        for it in inv.get("items") or []
    ).lower()
    return [k for k in kws if k.lower() in text]


# ----------------------------------------------------------------------------
# 导出
# ----------------------------------------------------------------------------
SUMMARY_HEADERS = [
    "序号", "发票号码", "发票代码", "开票日期", "购买方", "购买方税号",
    "销售方", "销售方税号", "金额（不含税）", "税额", "价税合计", "大写金额",
    "明细行数", "版式", "来源文件", "页码", "提示",
]
DETAIL_HEADERS = [
    "序号", "发票号码", "开票日期", "购买方", "销售方", "品名", "型号（规格）",
    "单位", "数量", "单价", "金额（不含税）", "税率", "税额", "金额小计",
    "分类备注", "来源文件", "页码",
]


def _summary_cells(inv: dict, i: int) -> list:
    base, tax = invoice_base(inv)
    return [
        i,
        inv.get("invoice_no") or "",
        inv.get("invoice_code") or "",
        inv.get("date") or "",
        inv.get("buyer") or "",
        inv.get("buyer_id") or "",
        inv.get("seller") or "",
        inv.get("seller_id") or "",
        fmt_money(base),
        fmt_money(tax),
        fmt_money(invoice_amount(inv)),
        inv.get("total_upper") or "",
        len(inv.get("items") or []),
        inv.get("layout") or "",
        inv.get("file") or "",
        ",".join(str(p) for p in (inv.get("pages") or [])),
        "；".join(inv.get("warnings") or []),
    ]


def _detail_cells(row: dict) -> list:
    return [
        row["index"], row["invoice_no"], row["date"], row["buyer"], row["seller"],
        row["name"], row["spec"], row["unit"], row["qty"], fmt_price(row["price"]),
        fmt_money(row["amount"]), row["rate"], fmt_money(row["tax"]),
        fmt_money(row["subtotal"]), row["remark"], row["file"], row["page"],
    ]


def export_csv(invoices, base_path: str, classify=None) -> list:
    """
    导出两个 CSV：`<base>_发票汇总.csv`、`<base>_发票明细.csv`（UTF-8 BOM，Excel 直接打开）。
    返回实际写出的路径列表。
    """
    root, ext = os.path.splitext(base_path)
    if ext.lower() != ".csv":
        root = base_path
    p1 = root + "_发票汇总.csv"
    p2 = root + "_发票明细.csv"

    with open(p1, "w", encoding="utf-8-sig", newline="") as fp:
        w = csv.writer(fp)
        w.writerow(SUMMARY_HEADERS)
        for i, inv in enumerate(invoices, 1):
            w.writerow(_summary_cells(inv, i))
        s = summarize(invoices)
        w.writerow([])
        w.writerow(["合计", "", "", "", "", "", "", "",
                    fmt_money(s["base"]), fmt_money(s["tax"]), fmt_money(s["total"]),
                    rmb_upper(s["total"]), s["items"], "", "%d 张发票" % s["count"], "", ""])

    rows = flatten_rows(invoices, classify=classify)
    with open(p2, "w", encoding="utf-8-sig", newline="") as fp:
        w = csv.writer(fp)
        w.writerow(DETAIL_HEADERS)
        for row in rows:
            w.writerow(_detail_cells(row))
    return [p1, p2]


def export_xlsx(invoices, out_path: str, classify=None) -> str:
    """导出到一个 Excel 文件（两张工作表：发票汇总 / 商品明细）。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    head_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="2F5597")
    body_font = Font(name="微软雅黑", size=10)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def write_sheet(ws, headers, rows, money_cols=(), qty_cols=()):
        ws.append(headers)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=c)
            cell.font = head_font
            cell.fill = head_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        for r in rows:
            ws.append(r)
        for ridx in range(2, ws.max_row + 1):
            for cidx in range(1, len(headers) + 1):
                cell = ws.cell(row=ridx, column=cidx)
                cell.font = body_font
                cell.border = border
                cell.alignment = Alignment(vertical="center", wrap_text=False)
                if cidx in money_cols:
                    cell.number_format = "#,##0.00"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                elif cidx in qty_cols:
                    cell.number_format = "General"
                    cell.alignment = Alignment(horizontal="right", vertical="center")
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(headers)), max(1, ws.max_row))
        # 列宽：按内容长度估算
        for cidx, h in enumerate(headers, 1):
            width = len(str(h)) * 1.9 + 4
            for ridx in range(2, min(ws.max_row, 200) + 1):
                v = ws.cell(row=ridx, column=cidx).value
                if v is None:
                    continue
                width = max(width, min(52, len(str(v)) * 1.7 + 3))
            ws.column_dimensions[get_column_letter(cidx)].width = width
        ws.row_dimensions[1].height = 30

    ws1 = wb.active
    ws1.title = "发票汇总"
    rows1 = []
    for i, inv in enumerate(invoices, 1):
        base, tax = invoice_base(inv)
        pages = ",".join(str(p) for p in (inv.get("pages") or []))
        rows1.append([
            i, inv.get("invoice_no") or "", inv.get("invoice_code") or "",
            inv.get("date") or "", inv.get("buyer") or "", inv.get("buyer_id") or "",
            inv.get("seller") or "", inv.get("seller_id") or "",
            base / 100.0, tax / 100.0, invoice_amount(inv) / 100.0,
            inv.get("total_upper") or "", len(inv.get("items") or []),
            inv.get("layout") or "", inv.get("file") or "",
            (int(pages) if pages.isdigit() else pages),
            "；".join(inv.get("warnings") or []),
        ])
    write_sheet(ws1, SUMMARY_HEADERS, rows1, money_cols=(9, 10, 11))
    s = summarize(invoices)
    ws1.append([])
    ws1.append(["合计", "", "", "", "", "", "", "",
                s["base"] / 100.0, s["tax"] / 100.0, s["total"] / 100.0,
                rmb_upper(s["total"]), s["items"], "", "%d 张发票" % s["count"], "", ""])
    total_row = ws1.max_row
    for cidx in range(1, len(SUMMARY_HEADERS) + 1):
        cell = ws1.cell(row=total_row, column=cidx)
        cell.font = Font(name="微软雅黑", size=10, bold=True)
        cell.border = border
        if cidx in (9, 10, 11):
            cell.number_format = "#,##0.00"

    ws2 = wb.create_sheet("商品明细")
    rows2 = []

    def _money_cell(v):
        """金额（分）→ 元；明细里可能没有金额，返回空单元格而不是报错。"""
        return (v / 100.0) if v is not None else None

    for row in flatten_rows(invoices, classify=classify):
        qty = row["qty"]
        try:
            qty_v = float(str(qty).replace(",", "")) if str(qty).strip() else None
        except ValueError:
            qty_v = str(qty)
        price_c = to_cents(row["price"]) if row["price"] else None
        rows2.append([
            row["index"], row["invoice_no"], row["date"], row["buyer"], row["seller"],
            row["name"], row["spec"], row["unit"], qty_v,
            (price_c / 100.0) if price_c is not None else (row["price"] or ""),
            _money_cell(row["amount"]), row["rate"], _money_cell(row["tax"]),
            _money_cell(row["subtotal"]), row["remark"], row["file"],
            (int(row["page"]) if str(row["page"]).isdigit() else row["page"]),
        ])
    write_sheet(ws2, DETAIL_HEADERS, rows2, money_cols=(10, 11, 13, 14), qty_cols=(9,))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    wb.save(out_path)
    return out_path


def export_json(invoices, out_path: str) -> str:
    """把结构化结果写成 JSON（便于二次处理/自动核对）。"""
    data = []
    for inv in invoices:
        d = {k: v for k, v in inv.items() if k != "path"}
        d["items"] = [
            {
                "品名": it.get("name", ""), "型号规格": it.get("spec", ""),
                "单位": it.get("unit", ""), "数量": it.get("qty", ""),
                "单价": fmt_price(it.get("price", "")),
                "金额": fmt_money(it.get("amount_c")),
                "税率": it.get("rate", ""),
                "税额": fmt_money(it.get("tax_c")),
                "小计": fmt_money(it.get("subtotal_c")),
            }
            for it in inv.get("items") or []
        ]
        d["价税合计"] = fmt_money(invoice_amount(inv))
        d["来源"] = source_label(inv)
        data.append(d)
    with open(out_path, "w", encoding="utf-8") as fp:
        json.dump({"生成时间": time.strftime("%Y-%m-%d %H:%M:%S"),
                   "发票": data}, fp, ensure_ascii=False, indent=2)
    return out_path


NON_REIMB_HEADERS = [
    "序号", "发票号码", "开票日期", "销售方", "品名", "型号规格", "单位", "数量",
    "单价", "金额（不含税）", "税率", "税额", "金额小计", "来源文件", "分类/原因",
]


def collect_non_reimbursable(invoices, classify=None, keywords=None) -> list:
    """返回「无法报销」商品行：分类规则命中的 + 手动记录关键词命中的。"""
    kws = blacklist_keywords(keywords)
    out, seen = [], set()
    for r in flatten_rows(invoices, classify=classify):
        text = ("%s %s" % (r.get("name") or "", r.get("spec") or "")).lower()
        hit = (r.get("remark") == NON_REIMBURSABLE_REMARK
               or any(k.lower() in text for k in kws))
        if not hit:
            continue
        key = (r.get("invoice_no"), r.get("name"), r.get("spec"), r.get("subtotal"))
        if key in seen:
            continue
        seen.add(key)
        out.append(r)
    return out


def _blacklist_sheet_rows(blacklist) -> list:
    kws = blacklist_keywords(blacklist)
    recs = (blacklist or {}).get("记录") or [] if isinstance(blacklist, dict) else []
    rows, seen = [], set()
    for rec in recs:
        kw = str(rec.get("关键词") or "").strip()
        if not kw:
            continue
        rows.append([kw, rec.get("发票号码") or "", rec.get("品名") or "",
                     rec.get("时间") or ""])
        seen.add(kw.lower())
    for kw in kws:
        if kw.lower() not in seen:
            rows.append([kw, "", "", ""])
    return rows


def _write_blacklist_sheet(ws, blacklist) -> None:
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    headers = ["关键词", "来源发票", "品名", "记录时间"]
    ws.append(headers)
    head_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="C00000")
    body_font = Font(name="微软雅黑", size=10)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, 5):
        cell = ws.cell(row=1, column=c)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
    rows = _blacklist_sheet_rows(blacklist)
    if rows:
        for row in rows:
            ws.append(row)
    else:
        ws.append(["还没有记录关键词"])
    for ridx in range(2, ws.max_row + 1):
        for cidx in range(1, 5):
            cell = ws.cell(row=ridx, column=cidx)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=False)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:D%d" % max(1, len(rows) + 1)
    for cidx, h in enumerate(headers, 1):
        width = len(str(h)) * 1.9 + 4
        for ridx in range(2, min(ws.max_row, 300) + 1):
            v = ws.cell(row=ridx, column=cidx).value
            if v is None:
                continue
            width = max(width, min(52, len(str(v)) * 1.7 + 3))
        ws.column_dimensions[get_column_letter(cidx)].width = width
    ws.row_dimensions[1].height = 28


def export_blacklist_xlsx(blacklist, out_path: str) -> dict:
    """把手动记录的无法报销关键词写成 xlsx（记录按钮会更新这个文件）。"""
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "记录关键词"
    _write_blacklist_sheet(ws, blacklist)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    wb.save(out_path)
    return {"path": out_path, "keywords": len(blacklist_keywords(blacklist)),
            "records": len((blacklist or {}).get("记录") or [])
            if isinstance(blacklist, dict) else 0}


def export_non_reimbursable_xlsx(invoices, out_path: str, classify=None,
                                 blacklist=None) -> dict:
    """把「无法报销」商品单独导出一个 xlsx，方便核对/留档。"""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    kws = blacklist_keywords(blacklist)
    rows = collect_non_reimbursable(invoices, classify, kws)
    wb = Workbook()
    ws = wb.active
    ws.title = "无法报销"
    head_font = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
    head_fill = PatternFill("solid", fgColor="C00000")
    body_font = Font(name="微软雅黑", size=10)
    thin = Side(style="thin", color="D9D9D9")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(NON_REIMB_HEADERS)
    for c in range(1, len(NON_REIMB_HEADERS) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = head_font
        cell.fill = head_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    total = 0
    for seq, r in enumerate(rows, 1):
        price_c = to_cents(r.get("price"))
        price = (price_c / 100.0) if price_c is not None else (r.get("price") or "")
        amount = (r.get("amount") or 0) / 100.0
        tax = (r.get("tax") or 0) / 100.0
        subtotal = (r.get("subtotal") or 0) / 100.0
        total += int(r.get("subtotal") or 0)
        reason = (NON_REIMBURSABLE_REMARK if r.get("remark") == NON_REIMBURSABLE_REMARK
                  else "记录关键词")
        ws.append([
            seq, r.get("invoice_no"), r.get("date"), r.get("seller"),
            r.get("name"), r.get("spec"), r.get("unit"), r.get("qty"),
            price, amount, r.get("rate"), tax, subtotal, r.get("source"), reason,
        ])
    if rows:
        ws.append(["合计"] + [""] * 11 + [total / 100.0, "", ""])
    else:
        ws.append(["没有识别到「无法报销」商品"])

    for ridx in range(2, ws.max_row + 1):
        for cidx in range(1, len(NON_REIMB_HEADERS) + 1):
            cell = ws.cell(row=ridx, column=cidx)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=False)
            if cidx in (9, 10, 12, 13):
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = "A1:%s%d" % (get_column_letter(len(NON_REIMB_HEADERS)),
                                      max(1, len(rows) + 1))
    for cidx, h in enumerate(NON_REIMB_HEADERS, 1):
        width = len(str(h)) * 1.9 + 4
        for ridx in range(2, min(ws.max_row, 200) + 1):
            v = ws.cell(row=ridx, column=cidx).value
            if v is None:
                continue
            width = max(width, min(52, len(str(v)) * 1.7 + 3))
        ws.column_dimensions[get_column_letter(cidx)].width = width
    ws.row_dimensions[1].height = 30

    if isinstance(blacklist, dict):
        ws2 = wb.create_sheet("记录关键词")
        _write_blacklist_sheet(ws2, blacklist)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    wb.save(out_path)
    return {"path": out_path, "rows": len(rows), "total": total,
            "keywords": len(kws)}


def merge_invoices_pdf(invoices, out_path: str, progress=None) -> dict:
    """把发票对应的源 PDF 页面按给定顺序合并成一个 PDF。

    - 只复制每张发票的 pages（合并 PDF 里只取勾中的那几页）；
    - 同一源文件的同一页只放一次；
    - 找不到/打不开的源文件会记入 missing，不影响其它发票。
    """
    out = fitz.open()
    added = 0
    missing = []
    duplicate_pages = 0
    seen = set()
    src_paths = set()
    try:
        for i, inv in enumerate(invoices):
            path = inv.get("path") or ""
            pages = list(inv.get("pages") or [])
            if not pages:
                p = inv.get("page")
                try:
                    pages = [int(p)]
                except (TypeError, ValueError):
                    pages = [1]
            if not path or not os.path.isfile(path):
                missing.append(inv.get("file") or path or "(未知)")
                continue
            src_paths.add(os.path.abspath(path))
            try:
                src = fitz.open(path)
            except Exception as e:                  # noqa: BLE001
                missing.append("%s（%s）" % (inv.get("file") or path, e))
                continue
            try:
                for p in pages:
                    try:
                        pno = int(p)
                    except (TypeError, ValueError):
                        continue
                    if pno < 1 or pno > src.page_count:
                        continue
                    key = (os.path.abspath(path), pno)
                    if key in seen:
                        duplicate_pages += 1
                        continue
                    seen.add(key)
                    out.insert_pdf(src, from_page=pno - 1, to_page=pno - 1)
                    added += 1
            finally:
                src.close()
            if progress:
                try:
                    progress(i + 1, len(invoices), inv)
                except Exception:                   # noqa: BLE001
                    pass
        if added == 0:
            raise ValueError("没有可合并的发票页面（源 PDF 可能已被移动或删除）")
        out_abs = os.path.abspath(out_path)
        if out_abs in src_paths:
            raise ValueError("输出文件不能覆盖源发票 PDF")
        folder = os.path.dirname(out_abs) or "."
        os.makedirs(folder, exist_ok=True)
        tmp = out_abs + ".tmp_%d" % os.getpid()
        try:
            out.set_metadata({"title": "发票合并", "producer": "发票信息提取工具"})
            out.save(tmp, garbage=3, deflate=True)
        except Exception:
            try:
                os.remove(tmp)
            except OSError:
                pass
            raise
        out.close()
        os.replace(tmp, out_abs)
        return {"path": out_abs, "pages": added,
                "invoices": len(invoices) - len(missing),
                "missing": missing, "duplicate_pages": duplicate_pages}
    finally:
        try:
            out.close()
        except Exception:                           # noqa: BLE001
            pass


# ----------------------------------------------------------------------------
# 命令行（也用于打包后自检）
# ----------------------------------------------------------------------------
def main(argv=None) -> int:
    import argparse

    ap = argparse.ArgumentParser(
        description="从 PDF 电子发票提取结构化信息（发票号码/日期/购销方/明细/价税合计）")
    ap.add_argument("paths", nargs="*", help="PDF 文件或包含 PDF 的文件夹")
    ap.add_argument("--json", help="把结果写成 JSON")
    ap.add_argument("--csv", help="导出 CSV 的文件名前缀")
    ap.add_argument("--xlsx", help="导出 Excel 文件路径")
    ap.add_argument("--list", action="store_true", help="只在终端列出发票信息")
    args = ap.parse_args(argv)

    res = parse_many(args.paths or ["."])
    invoices = res["invoices"]
    if res["failed"]:
        for f in res["failed"]:
            print("[失败] %s: %s" % (f["file"], f["error"]))
    if not invoices:
        print("没有提取到任何发票")
        return 1
    if args.list or not (args.json or args.csv or args.xlsx):
        for inv in invoices:
            print("%-22s %-11s %-30s %10s  %d 行  %s" % (
                inv["invoice_no"] or "(无号码)", inv["date"] or "",
                (inv["seller"] or "")[:30], fmt_money(invoice_amount(inv)),
                len(inv["items"]), source_label(inv)))
            for w in inv["warnings"]:
                print("    ! %s" % w)
        s = summarize(invoices)
        print("-" * 90)
        print("共 %d 张发票 / %d 条明细 / 价税合计 %s 元" % (
            s["count"], s["items"], fmt_money(s["total"])))
    if args.json:
        print("JSON →", export_json(invoices, args.json))
    if args.csv:
        for p in export_csv(invoices, args.csv):
            print("CSV →", p)
    if args.xlsx:
        print("XLSX →", export_xlsx(invoices, args.xlsx))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
