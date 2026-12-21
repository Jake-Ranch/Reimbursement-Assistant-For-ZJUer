import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "src"))

import 发票提取核心 as core  # noqa: E402


def test_summary_artifact_detection():
    assert core.is_summary_item({"name": "合", "spec": "计"})
    assert core.is_summary_item({"name": "合计", "spec": ""})
    assert not core.is_summary_item({"name": "其他金属制品", "spec": "cnc加工件"})


def test_physical_item_heuristic():
    assert core.is_physical_item("*计算机外部设备*存储卡", "个")
    assert core.is_physical_item("*金属制品*其他金属制品", "件")
    assert not core.is_physical_item("*现代服务*3D打印服务", "项")
    assert not core.is_physical_item("*集成电路*价外费用", "个")
    assert not core.is_physical_item("*资料*实验报告", "份")


def test_blank_physical_falls_back_to_entity_material():
    classify = lambda name: ("纵向测试加工费", "服务") if "服务" in name else ("", None)
    assert core.effective_classify(
        "*现代服务*3D打印服务", "项", classify)[0] == "纵向测试加工费"
    assert core.effective_classify(
        "*杂项*未知金属件", "件", classify)[0] == core.ENTITY_MATERIAL_REMARK
    assert core.effective_classify(
        "*集成电路*价外费用", "个", classify)[0] == ""


def test_default_rule_order_and_categories():
    remarks = [r["备注"] for r in core.DEFAULT_CLASSIFY["规则"]]
    assert remarks[:3] == ["无法报销", "横向测试加工费", "横向专用材料费"]
    assert "横向专用材料费" in remarks
    assert "纵向专用材料费" in remarks
    nr = next(r for r in core.DEFAULT_CLASSIFY["规则"] if r["备注"] == "无法报销")
    assert "记录" in nr


def test_low_price_defaults_horizontal_except_core():
    c = core.make_classifier(core.DEFAULT_CLASSIFY)
    assert core.effective_classify(
        "*金属制品*304不锈钢螺丝", "个", c, "", 527)[0] == "横向专用材料费"
    assert core.effective_classify(
        "*金属制品*铜柱", "个", c, "", 527)[0] == "横向专用材料费"
    assert core.effective_classify(
        "*电子元件*电子元器件", "个", c, "", 242)[0] == "横向专用材料费"
    assert core.effective_classify(
        "*金属制品*螺丝", "套", c, "", 2080)[0] == "横向专用材料费"
    assert core.effective_classify(
        "*电子元件*电子模块", "个", c, "CH340C串口线", 632)[0] == "横向专用材料费"
    for name, sub in (
        ("*电动机*42步进电机", 1773),
        ("*齿轮*同步带", 596),
        ("*轴承*轴承", 701),
        ("*电子元件*开发板", 1890),
        ("*电子元件*VL53L0X传感器模块", 649),
    ):
        assert core.effective_classify(name, "", c, "", sub)[0] == "纵向专用材料费", name


def test_default_word_sort_is_amount_ascending():
    import 入库单导出 as word
    c = core.make_classifier(core.DEFAULT_CLASSIFY)

    def inv(no, date, total):
        return {
            "invoice_no": no, "date": date, "seller": "测试", "file": "x.pdf",
            "buyer": "浙江大学", "total": total,
            "items": [{"name": "*金属制品*螺丝", "spec": "", "unit": "件",
                       "qty": 1, "amount_c": total, "tax_c": 0,
                       "subtotal_c": total}],
        }

    rows, _warns = word.build_invoice_category_rows(
        [inv("A", "2026-01-02", 50000), inv("B", "2026-01-01", 10000)], c)
    assert [r["_subtotal_c"] for r in rows] == [10000, 50000]


def test_invoice_is_not_split_across_sheets():
    import 入库单导出 as word
    c = core.make_classifier(core.DEFAULT_CLASSIFY)
    inv = {
        "invoice_no": "TEST-MIXED", "date": "2026-11-26", "seller": "测试",
        "file": "test.pdf", "buyer": "浙江大学", "total": 27800,
        "items": [
            {"name": "*其他电气设备*开发板", "spec": "", "unit": "个", "qty": 1,
             "amount_c": 18938, "tax_c": 2462, "subtotal_c": 21400},
            {"name": "*计算机外部设备*摄像头模组", "spec": "JP200W93", "unit": "个",
             "qty": 1, "amount_c": 5664, "tax_c": 736, "subtotal_c": 6400},
        ],
    }
    rows, _warns = word.build_invoice_category_rows([inv], c)
    assert len(rows) == 1
    assert rows[0]["remark"] == "纵向专用材料费"
    assert rows[0]["_subtotal_c"] == 27800
    assert rows[0]["_amount_c"] == 27800
    assert rows[0]["tax"] == ""


def test_wire_connector_switch_families():
    c = core.make_classifier(core.DEFAULT_CLASSIFY)
    for name in (
        "*电子元件*软排线",
        "*电力电子元器件*XT30U-M公头16AWG10CM",
        "*电子元件*开关",
        "*电子元件*小船型开关船形电源开关",
        "*电力电子元器件*微动开关",
        "*电子元件*连接器",
        "*电子元件*连接线",
        "*电子元件*杜邦线",
        "*电子元件*FPC排线",
    ):
        assert core.effective_classify(name, "", c)[0] == "横向专用材料费", name
    for name in (
        "*电子元件*开发板",
        "*电工仪器仪表*开关电源",
        "*电子元件*FPC转接板0.5mm软排线",
        "*电子元件*ASRPRO2.0语音识别开发板（排针）",
    ):
        assert core.effective_classify(name, "", c)[0] == "纵向专用材料费", name


def test_test_processing_is_horizontal():
    c = core.make_classifier(core.DEFAULT_CLASSIFY)
    for name in (
        "*现代服务*3D打印服务",
        "*塑料制品*亚克力制品",
        "*金属制品*cnc加工件",
        "*金属制品*minif-11-fittings.STEP",
        "*生产生活服务*云服务费",
    ):
        assert c(name)[0] == "横向测试加工费", name
    zx = next(r for r in core.DEFAULT_CLASSIFY["规则"] if r["备注"] == "纵向测试加工费")
    assert zx["关键词"] == []
    assert core.effective_classify(
        "*计算机配套产品*3D打印抛光液", "瓶", c)[0] == "横向专用材料费"


def test_spec_cnc_falls_back_to_horizontal_test():
    c = core.make_classifier(core.DEFAULT_CLASSIFY)
    assert core.effective_classify(
        "*金属制品*其他金属制品", "件", c, "cnc加工件")[0] == "横向测试加工费"
    assert core.effective_classify(
        "*金属制品*其他金属制品", "件", c, "")[0] == core.ENTITY_MATERIAL_REMARK


def test_invoice_charge_follows_same_invoice_material():
    c = core.make_classifier(core.DEFAULT_CLASSIFY)
    inv = {"items": [
        {"name": "*其他电气设备*开发板", "spec": "", "unit": "个",
         "subtotal_c": 10000, "amount_c": 10000, "tax_c": 0},
        {"name": "*集成电路*价外费用", "spec": "", "unit": "个",
         "subtotal_c": 260, "amount_c": 257, "tax_c": 3},
    ]}
    ann = core.annotate_invoice_items(inv, c)
    assert core.effective_item_remark(ann[1], c)[0] == "纵向专用材料费"
    only_fee = {"items": [{"name": "*集成电路*价外费用", "spec": "", "unit": "个",
                           "subtotal_c": 260, "amount_c": 257, "tax_c": 3}]}
    ann2 = core.annotate_invoice_items(only_fee, c)
    assert core.effective_item_remark(ann2[0], c)[0] == "横向专用材料费"


def test_default_rules_are_not_personal():
    text = repr(core.DEFAULT_CLASSIFY)
    forbidden = ["手机号", "身份证", "@", "发票号码"]
    for item in forbidden:
        assert item not in text
