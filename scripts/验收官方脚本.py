# -*- coding: utf-8 -*-
"""官方填表脚本和转图脚本的验收。"""
import json
import shutil
import subprocess
import sys
import os
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

根 = Path(__file__).resolve().parents[1]
模板 = 根 / "assets" / "抽凭检查底稿_空白模板.xlsx"
填表 = 根 / "scripts" / "填写底稿.py"
转图 = 根 / "scripts" / "转换凭证图片.py"
蟒 = sys.executable


def 跑(脚本, 参数):
    完成 = subprocess.run(
        [str(蟒), "-X", "utf8", str(脚本), *参数],
        capture_output=True,
        env={**os.environ, "抽凭备份目录": str(Path(参数[1]).parent / "备份")},
        text=True,
        encoding="utf-8",
    )
    return 完成.returncode, (完成.stdout or "") + (完成.stderr or "")


def 写序时账(路径):
    簿 = Workbook()
    表 = 簿.active
    表.title = "序时账"
    表.append(["凭证号", "借方金额", "贷方金额"])
    表.append(["00145", 100, None])
    表.append(["00377", None, 100])
    簿.save(路径)


def 基本凭证():
    return {
        "序时账": {},
        "凭证": {
            "凭证号": "2026年2月第00145号",
            "序时账凭证号": "00145",
            "源文件": "附件01.jpg",
            "问题情况": "正常",
            "基本信息": {
                "主体／账套": "测试主体",
                "凭证号": "2026年2月第00145号",
                "记账日期": "2026-02-09",
                "业务阶段": "计提担保费",
                "票面摘要": "担保费",
                "受检金额(元)": 100,
                "币种及单位": "人民币元",
                "检查范围及金额口径": "借方",
                "账簿及票面位置": "序时账行2",
                "适用会计框架及依据": "测试",
                "已读文件与页码": "附件01.jpg 第1页",
                "未读范围": "",
                "后附附件概要": "发票1张",
            },
            "分录": [
                {
                    "行次": 2,
                    "摘要": "担保费",
                    "科目及明细": "财务费用",
                    "借方": 100,
                    "贷方": None,
                    "交易对方": "担保公司",
                    "出处": "序时账!A2",
                }
            ],
            "证据": [
                {
                    "索引": "E1",
                    "种类": "发票",
                    "文件路径": "C:\\测试\\附件01.jpg",
                    "页码位置": "第1页",
                    "关键事实": "金额100",
                }
            ],
            "五项": [
                ["原始凭证是否齐全", "齐全"],
                ["记账凭证与原始凭证是否相符", "相符"],
                ["账务处理是否正确", "正确"],
                ["是否记录于恰当会计期间", "恰当"],
                ["回款单位与销售客户名称是否一致", "不适用"],
            ],
            "结论": {
                "执行状态": "现有资料检查已完成",
                "当前结论": "所执行检查未发现具体问题",
                "结论依据": "金额一致",
                "未解决事项": "",
                "调整及期间影响": "",
                "实际执行者": "测试",
                "完成时间": "2026-12-10",
                "初次结论与日期": "2026-12-10 所执行检查未发现具体问题",
            },
            "问题": [],
        },
    }


def 找行(表, 标题):
    for 行 in range(1, 表.max_row + 1):
        if 表.cell(行, 1).value == 标题:
            return 行
    raise AssertionError("找不到 " + 标题)


class 测试(unittest.TestCase):
    def setUp(self):
        self.临时 = tempfile.TemporaryDirectory()
        self.目录 = Path(self.临时.name)
        self.底稿 = self.目录 / "底稿.xlsx"
        shutil.copy(模板, self.底稿)
        self.账 = self.目录 / "序时账.xlsx"
        写序时账(self.账)

    def tearDown(self):
        self.临时.cleanup()

    def 调用填表(self, 数据):
        数据["序时账"] = {"路径": str(self.账), "工作表": "序时账"}
        路径 = self.目录 / "数据.json"
        路径.write_text(json.dumps(数据, ensure_ascii=False), encoding="utf-8")
        return 跑(填表, ["--底稿", str(self.底稿), "--数据", str(路径)])

    def test_短凭证写入并让总表指向明细(self):
        码, 出 = self.调用填表(基本凭证())
        self.assertEqual(码, 0, 出)
        self.assertIn("已写入完整", 出)
        簿 = load_workbook(self.底稿)
        self.assertEqual(
            簿.sheetnames,
            ["说明", "抽凭结果总表", "2026年2月第00145号", "单张凭证底稿"],
        )
        明细 = 簿["2026年2月第00145号"]
        self.assertEqual(明细["B4"].value, "2026年2月第00145号")
        self.assertEqual(明细["B8"].value, 100)
        结果行 = 找行(明细, "原始凭证是否齐全")
        公式 = 簿["抽凭结果总表"]["F2"].value
        self.assertIn("2026年2月第00145号", 公式)
        self.assertIn("H" + str(结果行), 公式)
        self.assertEqual(簿["抽凭结果总表"]["B2"].value, "附件01.jpg")
        self.assertEqual(簿["抽凭结果总表"]["M2"].hyperlink.location, "'2026年2月第00145号'!A1")
        self.assertEqual(明细["H1"].hyperlink.location, "'抽凭结果总表'!A2")
        self.assertNotIn("问题及未决事项", 簿.sheetnames)

    def test_分录超过预留行后总表仍指向五项结果(self):
        数据 = 基本凭证()
        簿 = load_workbook(self.账)
        for _ in range(12):
            簿.active.append(["00145", 100, None])
        簿.save(self.账)
        分录 = []
        for i in range(1, 13):
            分录.append(
                {
                    "行次": i + 3,
                    "摘要": "第%d行" % i,
                    "科目及明细": "科目",
                    "借方": 100,
                    "贷方": None,
                    "交易对方": "",
                    "出处": "",
                }
            )
        数据["凭证"]["分录"] = 分录
        数据["凭证"]["证据"] = [
            {
                "索引": "E%d" % i,
                "种类": "附件",
                "文件路径": "C:\\测试\\a%d.jpg" % i,
                "页码位置": "第1页",
                "关键事实": "事实",
            }
            for i in range(1, 5)
        ]
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        明细 = 簿["2026年2月第00145号"]
        self.assertEqual(明细.cell(找行(明细, "分录记录") + 13, 2).value, "第12行")
        结果行 = 找行(明细, "原始凭证是否齐全")
        self.assertGreater(结果行, 34)
        self.assertIn("H" + str(结果行), 簿["抽凭结果总表"]["F2"].value)

    def test_金额相同但凭证号不是这一行就拒绝(self):
        数据 = 基本凭证()
        数据["凭证"]["分录"][0]["行次"] = 3
        数据["凭证"]["分录"][0]["借方"] = None
        数据["凭证"]["分录"][0]["贷方"] = 100
        码, 出 = self.调用填表(数据)
        self.assertNotEqual(码, 0, 出)
        self.assertIn("2026年2月第00145号", 出)
        self.assertIn("00377", 出)
        簿 = load_workbook(self.底稿)
        self.assertNotIn("2026年2月第00145号", 簿.sheetnames)

    def test_单项结果不在选项里就停并指出单元格(self):
        数据 = 基本凭证()
        数据["凭证"]["五项"][0][1] = "差不多"
        码, 出 = self.调用填表(数据)
        self.assertNotEqual(码, 0)
        self.assertIn("单元格", 出)
        self.assertIn("原始凭证是否齐全", 出)
        簿 = load_workbook(self.底稿)
        self.assertNotIn("2026年2月第00145号", 簿.sheetnames)

    def test_有未读仍写全部核完就拒绝(self):
        数据 = 基本凭证()
        数据["凭证"]["基本信息"]["已读文件与页码"] = "附件已全部核完"
        数据["凭证"]["基本信息"]["未读范围"] = "其余46份"
        码, 出 = self.调用填表(数据)
        self.assertNotEqual(码, 0, 出)
        self.assertIn("未读", 出)

    def test_续写未保留空白模板的底稿(self):
        簿 = load_workbook(self.底稿)
        del 簿["单张凭证底稿"]
        簿.save(self.底稿)
        码, 出 = self.调用填表(基本凭证())
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        self.assertNotIn("单张凭证底稿", 簿.sheetnames)
        明细 = 簿["2026年2月第00145号"]
        self.assertEqual(明细.freeze_panes, "A2")
        self.assertTrue(any("H34" in 项 for 项 in 明细.data_validations.dataValidation))

    def test_说明页长文字自动增加行高(self):
        数据 = 基本凭证()
        说明 = "已核对的实际范围与限制。" * 35
        数据["说明"] = {"资料形态与检查限制": 说明}
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        页 = 簿["说明"]
        self.assertEqual(页["B7"].value, 说明)
        self.assertTrue(页["B7"].alignment.wrap_text)
        self.assertGreater(页.row_dimensions[7].height, 18)

    def test_有问题就建问题页(self):
        数据 = 基本凭证()
        数据["凭证"]["问题情况"] = "明确问题"
        数据["凭证"]["结论"]["当前结论"] = "发现明确问题"
        数据["凭证"]["问题"] = [
            {
                "事项": "测试事项",
                "具体事实": "事实",
                "标准": "规范",
                "差异金额": 1,
                "性质": "其他明确问题",
                "证据位置": "E1",
                "当前状态": "未决",
                "口径说明": "",
            }
        ]
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        self.assertEqual(簿.sheetnames[2], "问题及未决事项")
        self.assertEqual(簿.sheetnames[-1], "单张凭证底稿")
        self.assertEqual(簿["问题及未决事项"]["A2"].value, "2026年2月第00145号")

    def test_凭证数字格式和遗漏另一边(self):
        簿 = load_workbook(self.账)
        表 = 簿.active
        表["A2"] = 145
        表["C2"] = 25
        簿.save(self.账)
        原稿 = self.底稿.read_bytes()
        数据 = 基本凭证()
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 2, 出)
        self.assertIn("贷方", 出)
        self.assertEqual(self.底稿.read_bytes(), 原稿)
        数据["凭证"]["分录"][0]["贷方"] = 25
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)

    def test_号码金额相同但月份不同(self):
        簿 = load_workbook(self.账)
        簿.active["D1"] = "记账日期"
        簿.active["D2"] = "2026-03-09"
        簿.save(self.账)
        原稿 = self.底稿.read_bytes()
        码, 出 = self.调用填表(基本凭证())
        self.assertEqual(码, 2, 出)
        self.assertIn("2026-03-09", 出)
        self.assertEqual(self.底稿.read_bytes(), 原稿)

    def test_写入无效日期不留下半成品(self):
        self.底稿 = self.目录 / "新底稿.xlsx"
        数据 = 基本凭证()
        数据["凭证"]["基本信息"]["记账日期"] = "2026-02-31"
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 2, 出)
        self.assertIn("单元格=B5", 出)
        self.assertFalse(self.底稿.exists())

    def test_暂存回执分别报已保存及完成张数(self):
        数据 = 基本凭证()
        数据["凭证"]["结论"]["执行状态"] = "检查中"
        数据["凭证"]["结论"]["当前结论"] = "检查中"
        数据["凭证"]["五项"][3][1] = "未执行"
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)
        self.assertIn("本次已保存张数=1", 出)
        self.assertIn("已检查张数=0", 出)

    def test_检查中不能计作已完成(self):
        数据 = 基本凭证()
        数据["凭证"]["结论"]["当前结论"] = "检查中"
        原稿 = self.底稿.read_bytes()
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 2, 出)
        self.assertIn("执行状态与当前结论", 出)
        self.assertEqual(self.底稿.read_bytes(), 原稿)

    def test_分录金额不静默舍入(self):
        簿 = load_workbook(self.账)
        簿.active["B2"] = 100.001
        簿.save(self.账)
        数据 = 基本凭证()
        数据["凭证"]["分录"][0]["借方"] = 100.002
        原稿 = self.底稿.read_bytes()
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 2, 出)
        self.assertIn("100.001", 出)
        self.assertIn("100.002", 出)
        self.assertEqual(self.底稿.read_bytes(), 原稿)
        数据["凭证"]["分录"][0]["借方"] = 100.001
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        明细 = 簿[数据["凭证"]["凭证号"]]
        self.assertEqual(明细.cell(找行(明细, "分录记录") + 2, 4).value, 100.001)

    def test_完成凭证的结论与问题情况必须一致(self):
        场景 = [
            ("正常", "发现明确问题"),
            ("明确问题", "所执行检查未发现具体问题"),
            ("有未决事项", "发现明确问题"),
        ]
        for 序号, (问题情况, 当前结论) in enumerate(场景):
            with self.subTest(问题情况=问题情况, 当前结论=当前结论):
                self.底稿 = self.目录 / f"矛盾底稿{序号}.xlsx"
                shutil.copy(模板, self.底稿)
                数据 = 基本凭证()
                数据["凭证"]["问题情况"] = 问题情况
                数据["凭证"]["结论"]["当前结论"] = 当前结论
                if 问题情况 != "正常":
                    数据["凭证"]["问题"] = [{"事项": "测试事项"}]
                原稿 = self.底稿.read_bytes()
                码, 出 = self.调用填表(数据)
                self.assertEqual(码, 2, 出)
                self.assertIn("问题情况与当前结论", 出)
                self.assertEqual(self.底稿.read_bytes(), 原稿)

    def test_拒绝缺少一项结果(self):
        数据 = 基本凭证()
        数据["凭证"]["五项"].pop()
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 2, 出)
        self.assertIn("回款单位", 出)

    def test_复核保留历史并只保留当前事项(self):
        数据 = 基本凭证()
        凭证 = 数据["凭证"]
        凭证["问题情况"] = "明确问题"
        凭证["问题"] = [{"事项": "待复核事项"}]
        凭证["结论"]["当前结论"] = "发现明确问题"
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        明细 = 簿[凭证["凭证号"]]
        历史行 = 找行(明细, "修订历史") + 2
        明细.cell(历史行, 1, "此前复核")
        簿.save(self.底稿)
        原稿 = self.底稿.read_bytes()
        新 = 基本凭证()
        新["凭证"]["修订"] = {"时间": "2026-12-10", "执行者": "复核人",
                                "修改原因": "重新核对", "证据位置": "E1"}
        新["凭证"].pop("分录")
        新["凭证"].pop("证据")
        码, 出 = self.调用填表(新)
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        明细 = 簿[凭证["凭证号"]]
        self.assertEqual(明细.cell(历史行, 1).value, "此前复核")
        self.assertEqual(明细.cell(历史行 + 1, 3).value, "发现明确问题")
        self.assertEqual(明细.cell(找行(明细, "分录记录") + 2, 4).value, 100)
        self.assertEqual(明细.cell(找行(明细, "证据索引") + 2, 1).value, "E1")
        self.assertNotIn("问题及未决事项", 簿.sheetnames)
        self.assertIsNone(簿["抽凭结果总表"]["L2"].fill.patternType)
        self.assertTrue(any(备份.read_bytes() == 原稿 for 备份 in (self.目录 / "备份").rglob("底稿.xlsx")))

    def test_超长证据保留验证冻结及结论合并(self):
        数据 = 基本凭证()
        数据["凭证"]["证据"] *= 49
        码, 出 = self.调用填表(数据)
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(self.底稿)
        明细 = 簿[数据["凭证"]["凭证号"]]
        self.assertEqual(明细.freeze_panes, "A2")
        结果 = "H" + str(找行(明细, "原始凭证是否齐全"))
        结论 = 找行(明细, "当前结论")
        self.assertTrue(any(结果 in 项 for 项 in 明细.data_validations.dataValidation))
        self.assertIn(f"B{结论}:I{结论}", 明细.merged_cells)

    def test_同名PDF转图不会覆盖(self):
        import pymupdf

        目标们 = []
        for 名 in ["甲", "乙"]:
            目录 = self.目录 / 名
            目录.mkdir()
            pdf = 目录 / "同名.pdf"
            with pymupdf.open() as 文:
                文.new_page().insert_text((72, 72), "FILE " + ("A" if 名 == "甲" else "B"))
                文.save(pdf)
            码, 出 = 跑(转图, ["--pdf", str(pdf), "--页", "1"])
            self.assertEqual(码, 0, 出)
            路径 = Path(出.strip().partition(" ")[2])
            目标们.append((路径, 路径.read_bytes()))
        self.assertNotEqual(目标们[0][0], 目标们[1][0])
        self.assertEqual(目标们[0][0].read_bytes(), 目标们[0][1])

    def test_只转没有文字的页且不改原pdf(self):
        import pymupdf

        pdf = self.目录 / "票.pdf"
        文 = pymupdf.open()
        首页 = 文.new_page()
        首页.insert_text((72, 72), "发票金额100")
        文.new_page()
        文.save(pdf)
        文.close()
        原来 = pdf.read_bytes()
        码, 出 = 跑(转图, ["--pdf", str(pdf), "--缺少文字的页"])
        self.assertEqual(码, 0, 出)
        self.assertIn("第2页", 出)
        self.assertNotIn("第1页", 出)
        self.assertEqual(pdf.read_bytes(), 原来)
        码, 出 = 跑(转图, ["--pdf", str(pdf), "--页", "1"])
        self.assertEqual(码, 0, 出)
        self.assertIn("第1页", 出)


if __name__ == "__main__":
    unittest.main(verbosity=2)
