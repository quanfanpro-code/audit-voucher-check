# -*- coding: utf-8 -*-
"""第二张凭证应写在总表下一行，不能跳过模板里预留的公式行。"""
import json
import shutil
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from 验收填写抽凭底稿 import 基本凭证, 跑, 写序时账

根 = Path(__file__).resolve().parents[1]
模板 = 根 / "assets" / "抽凭检查底稿_空白模板.xlsx"
填表 = 根 / "scripts" / "填写抽凭底稿.py"


class 测试(unittest.TestCase):
    def test_第二张写在总表第3行(self):
        临时 = tempfile.TemporaryDirectory()
        目录 = Path(临时.name)
        底稿 = 目录 / "底稿.xlsx"
        shutil.copy(模板, 底稿)
        账 = 目录 / "序时账.xlsx"
        写序时账(账)
        第一 = 基本凭证()
        第一["序时账"] = {"路径": str(账), "工作表": "序时账"}
        路径 = 目录 / "第一.json"
        路径.write_text(json.dumps(第一, ensure_ascii=False), encoding="utf-8")
        码, 出 = 跑(填表, ["--底稿", str(底稿), "--数据", str(路径)])
        self.assertEqual(码, 0, 出)
        第二 = 基本凭证()
        第二["序时账"] = {"路径": str(账), "工作表": "序时账"}
        第二["凭证"]["凭证号"] = "2026年2月第00377号"
        第二["凭证"]["序时账凭证号"] = "00377"
        第二["凭证"]["基本信息"]["凭证号"] = "2026年2月第00377号"
        第二["凭证"]["分录"][0]["行次"] = 3
        第二["凭证"]["分录"][0]["借方"] = None
        第二["凭证"]["分录"][0]["贷方"] = 100
        路径 = 目录 / "第二.json"
        路径.write_text(json.dumps(第二, ensure_ascii=False), encoding="utf-8")
        码, 出 = 跑(填表, ["--底稿", str(底稿), "--数据", str(路径)])
        self.assertEqual(码, 0, 出)
        簿 = load_workbook(底稿)
        self.assertEqual(
            簿.sheetnames,
            [
                "说明",
                "抽凭结果总表",
                "2026年2月第00145号",
                "2026年2月第00377号",
                "单张凭证底稿",
            ],
        )
        总 = 簿["抽凭结果总表"]
        self.assertIn("2026年2月第00145号", 总["A2"].value)
        self.assertIn("2026年2月第00377号", 总["A3"].value)
        临时.cleanup()


if __name__ == "__main__":
    unittest.main(verbosity=2)
