# -*- coding: utf-8 -*-
"""把模型已经判断好的一张凭证写入抽凭底稿。不代下结论，不代算利息。"""
import argparse
import json
import os
import shutil
import tempfile
from copy import copy, deepcopy
from datetime import datetime
from decimal import Decimal, InvalidOperation
from hashlib import file_digest
from math import ceil
from pathlib import Path
from unicodedata import east_asian_width
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import column_index_from_string
from openpyxl.utils.exceptions import IllegalCharacterError
from openpyxl.worksheet.hyperlink import Hyperlink

根 = Path(__file__).resolve().parents[1]
模板 = 根 / "assets" / "抽凭检查底稿_空白模板.xlsx"

五项选项 = {
    "原始凭证是否齐全": {"齐全", "不齐", "未能核实", "不适用", "未执行"},
    "记账凭证与原始凭证是否相符": {"相符", "不符", "未能核实", "不适用", "未执行"},
    "账务处理是否正确": {"正确", "不正确", "未能核实", "不适用", "未执行"},
    "是否记录于恰当会计期间": {"恰当", "不恰当", "未能核实", "不适用", "未执行"},
    "回款单位与销售客户名称是否一致": {"一致", "不一致", "未能核实", "不适用", "未执行"},
}
结论选项 = {
    "未执行",
    "检查中",
    "所执行检查未发现具体问题",
    "尚有具体事项未能判断",
    "发现明确问题",
    "发现明确问题，另有事项未能判断",
}
状态选项 = {"未开始", "检查中", "现有资料检查已完成"}
问题选项 = {"明确问题", "有未决事项", "正常"}
着色 = {
    "明确问题": "FFC7CE",
    "有未决事项": "FFEB9C",
}


def 失败(凭证号, 页签, 字段, 单元格, 原因):
    print(
        "失败 凭证号=%s 页签=%s 字段=%s 单元格=%s 原因=%s"
        % (凭证号, 页签, 字段, 单元格, 原因)
    )
    raise SystemExit(2)


def 金额(值):
    if 值 is None or 值 == "":
        return None
    try:
        数 = Decimal(str(值))
        if 数.is_finite():
            return 数
    except InvalidOperation:
        pass
    raise ValueError(f"金额格式无效：{值}")


def 写值(表, 格, 字段, 值, 凭证号):
    try:
        if isinstance(值, str) and len(值) > 32767:
            raise ValueError("内容超过 Excel 单元格字数上限")
        格.value = 值
        if isinstance(值, str):
            格.data_type = "s"
    except (ValueError, AttributeError, IllegalCharacterError) as 错:
        失败(凭证号, 表.title, 字段, 格.coordinate, str(错) or "Excel 无法保存该字符")


def 写数字(格, 值):
    格.value = 金额(值)
    格.number_format = "#,##0.00"


def 找(表, 标题):
    for 行 in range(1, 表.max_row + 1):
        if 表.cell(行, 1).value == 标题:
            return 行
    return None


def 引用(页名, 格子):
    return "'%s'!%s" % (页名.replace("'", "''"), 格子)


def 核对分录(数据, 凭证):
    号 = 凭证["凭证号"]
    账 = 数据.get("序时账") or {}
    页 = 账.get("工作表") or ""
    字段 = ("凭证号", "借方金额", "贷方金额")
    期望 = str(凭证.get("序时账凭证号") or "").strip()
    分录 = 凭证.get("分录")
    if not 分录 or not 账.get("路径") or not 页 or not 期望:
        失败(号, 页, "分录", "", "请给出分录、序时账路径、工作表及账上凭证号")
    try:
        簿 = load_workbook(账["路径"], read_only=True, data_only=True)
        try:
            表 = 簿[页]
            列 = {}
            if 账.get("列"):
                列 = {名: column_index_from_string(账["列"][名]) - 1 for 名 in 字段}
                if 账["列"].get("记账日期"):
                    列["记账日期"] = column_index_from_string(账["列"]["记账日期"]) - 1
            else:
                for 行 in 表.iter_rows(max_row=8, values_only=True):
                    列 = {值.strip(): i for i, 值 in enumerate(行)
                         if isinstance(值, str) and 值.strip() in (*字段, "记账日期")}
                    if set(字段) <= 列.keys():
                        break
            if not set(字段) <= 列.keys() or len(set(列.values())) != len(列):
                失败(号, 页, "表头", "", "请提供凭证号、借方金额、贷方金额对应的三个列字母")
            行次集合 = {条["行次"] for 条 in 分录}
            if any(type(行次) is not int or 行次 < 1 for 行次 in 行次集合):
                失败(号, 页, "行次", "", "原始行次必须为正整数")
            if len(行次集合) != len(分录):
                失败(号, 页, "行次", "", "不同分录不能重复引用同一个原始行次")
            行们 = {i: 行 for i, 行 in enumerate(
                表.iter_rows(min_row=min(行次集合), max_row=max(行次集合),
                              max_col=max(列.values()) + 1, values_only=True), min(行次集合)
            ) if i in 行次集合}
        finally:
            簿.close()
    except (OSError, ValueError, KeyError, TypeError, BadZipFile) as 错:
        失败(号, 页, "序时账", "", str(错))
    for 条 in 分录:
        行次 = 条["行次"]
        源 = 行们.get(行次)
        if 源 is None:
            失败(号, 页, "行次", 行次, "序时账没有这一行")
        原号 = 源[列["凭证号"]]
        实际 = "" if 原号 is None else str(原号).strip()
        数字相同 = type(原号) in (int, float) and 期望.isdecimal() and 原号 == int(期望)
        if 实际 != 期望 and not 数字相同:
            失败(号, 页, "行次", 行次, f"这一行的凭证号是{实际}，输入为{期望}")
        if "记账日期" in 列:
            源日期 = 源[列["记账日期"]]
            输入日期 = (凭证.get("基本信息") or {}).get("记账日期")
            if not 输入日期 or str(源日期)[:10] != 输入日期:
                失败(号, 页, "记账日期", 行次, f"账载{源日期}，输入{输入日期}")
        if all(条.get(侧) in (None, "") for 侧 in ("借方", "贷方")):
            失败(号, 页, "分录", 行次, "这一行没有借方或贷方金额")
        for 侧 in ("借方", "贷方"):
            try:
                输入 = 金额(条.get(侧))
                账载 = 金额(源[列[侧 + "金额"]])
            except ValueError as 错:
                失败(号, 页, 侧, 行次, str(错))
            if (输入 or 0) != (账载 or 0):
                失败(号, 页, 侧, 行次, f"账载{账载}，输入{输入}")


def 校验选项(凭证):
    号 = 凭证.get("凭证号") or ""
    if not 号:
        失败("", "", "凭证号", "", "没有凭证号")

    信息 = 凭证.get("基本信息") or {}
    已读 = 信息.get("已读文件与页码") or ""
    未读 = 信息.get("未读范围") or ""
    if 未读 and "全部核完" in 已读:
        失败(号, "单张凭证底稿", "已读文件与页码", "B13", "还有未读范围，不能写附件已全部核完")
    if 凭证.get("问题情况") not in 问题选项:
        失败(号, "抽凭结果总表", "问题情况", "", "问题情况必须是明确问题、有未决事项或正常")
    结论 = 凭证.get("结论") or {}
    if 结论.get("当前结论") not in 结论选项:
        失败(号, "", "当前结论", "", "当前结论不在允许的选项里")
    if 结论.get("执行状态") not in 状态选项:
        失败(号, "", "执行状态", "", "执行状态不在允许的选项里")
    初始结论 = {"未开始": "未执行", "检查中": "检查中"}
    状态 = 结论["执行状态"]
    当前 = 结论["当前结论"]
    if (初始结论.get(状态) or 当前) != 当前 or (
        状态 == "现有资料检查已完成" and 当前 in 初始结论.values()
    ):
        失败(号, "单张凭证底稿", "执行状态与当前结论", "", "两者所处的检查阶段不一致")
    if 状态 == "现有资料检查已完成":
        结论对应 = {
            "正常": {"所执行检查未发现具体问题"},
            "明确问题": {"发现明确问题", "发现明确问题，另有事项未能判断"},
            "有未决事项": {"尚有具体事项未能判断"},
        }
        if 当前 not in 结论对应[凭证["问题情况"]]:
            失败(号, "抽凭结果总表", "问题情况与当前结论", "", "两者不一致")
    簿 = load_workbook(模板, read_only=True)
    try:
        表 = 簿["单张凭证底稿"]
        位置 = {}
        for 行 in 表.iter_rows(min_col=1, max_col=1, values_only=False):
            格 = 行[0]
            if 格.value:
                位置[格.value] = 格.row
    finally:
        簿.close()
    已填 = set()
    for 项 in 凭证.get("五项") or []:
        名称, 结果 = 项[:2]
        if 名称 not in 五项选项 or 名称 in 已填:
            失败(号, "单张凭证底稿", 名称, "", "检查项不存在或重复")
        已填.add(名称)
        if 结果 not in 五项选项[名称]:
            失败(号, "单张凭证底稿", 名称, f"H{位置[名称]}", "单项结果不在允许的选项里")
        if 结果 == "未执行" and 结论.get("执行状态") == "现有资料检查已完成":
            失败(号, "单张凭证底稿", 名称, f"H{位置[名称]}", "仍有程序未执行，请如实填写执行状态")
    for 名称 in 五项选项.keys() - 已填:
        失败(号, "单张凭证底稿", 名称, f"H{位置[名称]}", "必须填写五项结果")
    if (凭证["问题情况"] != "正常") != bool(凭证.get("问题")):
        失败(号, "问题及未决事项", "问题", "", "问题情况与事项清单不一致")


def 扩到(表, 标题, 下一标题, 条数):
    头 = 找(表, 标题) + 1
    尾 = 找(表, 下一标题)
    容量 = 尾 - 头 - 1
    缺口 = 条数 - 容量
    if 缺口 > 0:
        扩行(表, 尾, 缺口)
        样板 = 尾 - 1
        for 偏移 in range(缺口):
            for 列 in range(1, 10):
                来 = 表.cell(样板, 列)
                去 = 表.cell(尾 + 偏移, 列)
                if 来.has_style:
                    去.font = copy(来.font)
                    去.border = copy(来.border)
                    去.fill = copy(来.fill)
                    去.number_format = 来.number_format
                    去.alignment = copy(来.alignment)
                去.value = None
    return 头


def 扩行(表, 行, 数量):
    合并区 = list(表.merged_cells.ranges)
    for 区 in 合并区:
        表.unmerge_cells(str(区))
    for 原行 in sorted(list(表.row_dimensions), reverse=True):
        if 原行 >= 行:
            样式 = 表.row_dimensions[原行]
            样式.index = 原行 + 数量
            表.row_dimensions[样式.index] = 样式
            del 表.row_dimensions[原行]
    表.insert_rows(行, 数量)
    for 区 in 合并区:
        if 区.min_row >= 行:
            区.shift(row_shift=数量)
        表.merge_cells(str(区))
    for 验证 in 表.data_validations.dataValidation:
        区域 = list(验证.sqref.ranges)
        验证.sqref = ""
        for 区 in 区域:
            if 区.min_row >= 行:
                区.shift(row_shift=数量)
            验证.add(str(区))


def 复制明细(簿, 页名):
    if "单张凭证底稿" in 簿.sheetnames:
        母版 = 簿["单张凭证底稿"]
        新 = 簿.copy_worksheet(母版)
        新.title = 页名
    else:
        模板簿 = load_workbook(模板)
        try:
            母版 = 模板簿["单张凭证底稿"]
            新 = 簿.create_sheet(页名)
            for 行 in 母版.iter_rows():
                for 格 in 行:
                    新格 = 新[格.coordinate]
                    新格.value = 格.value
                    if 格.has_style:
                        for 属性 in ("font", "fill", "border", "alignment", "number_format", "protection"):
                            setattr(新格, 属性, copy(getattr(格, 属性)))
            for 区 in 母版.merged_cells.ranges:
                新.merge_cells(str(区))
            for 列, 样式 in 母版.column_dimensions.items():
                新.column_dimensions[列].width = 样式.width
            for 行, 样式 in 母版.row_dimensions.items():
                新.row_dimensions[行].height = 样式.height
        finally:
            模板簿.close()
    新.freeze_panes = 母版.freeze_panes
    新.data_validations = deepcopy(母版.data_validations)
    return 新


def 写基本信息(表, 凭证):
    信息 = dict(凭证.get("基本信息") or {})
    未读 = 信息.get("未读范围") or ""
    已读 = 信息.get("已读文件与页码") or ""
    if 未读 and 未读 not in 已读:
        已读 = (已读 + " 未读：" + 未读).strip()
    if "已读文件与页码" in 信息 or 未读:
        信息["已读文件与页码"] = 已读
    信息["凭证号"] = 凭证["凭证号"]
    for 键, 值 in 信息.items():
        if 键 == "未读范围":
            continue
        行 = 找(表, 键)
        if not 行:
            失败(凭证["凭证号"], 表.title, 键, "", "底稿没有此字段")
        格 = 表.cell(行, 2)
        try:
            if 键 == "记账日期" and 值:
                格.value = datetime.strptime(值, "%Y-%m-%d")
                格.number_format = "yyyy-mm-dd"
            elif 键 == "受检金额(元)":
                写数字(格, 值)
            else:
                写值(表, 格, 键, 值, 凭证["凭证号"])
        except (TypeError, ValueError, AttributeError) as 错:
            失败(凭证["凭证号"], 表.title, 键, 格.coordinate, str(错))
    表["A1"] = "%s 抽凭底稿" % 凭证["凭证号"]


def 写记录(表, 起始, 结束, 记录, 字段, 金额列=()):
    头 = 扩到(表, 起始, 结束, len(记录))
    for 行 in range(头 + 1, 找(表, 结束)):
        条 = 记录[行 - 头 - 1] if 行 - 头 <= len(记录) else {}
        for 列, 名 in enumerate(字段, 1):
            格 = 表.cell(行, 列)
            try:
                if 列 in 金额列:
                    写数字(格, 条.get(名))
                else:
                    写值(表, 格, 名, 条.get(名), 表["B4"].value)
            except ValueError as 错:
                失败(表["B4"].value, 表.title, 名, 格.coordinate, str(错))


def 写五项(表, 五项):
    for 项 in 五项:
        行 = 找(表, 项[0])
        表.cell(行, 8).value = 项[1]
        if len(项) > 2 and isinstance(项[2], dict):
            对应 = {
                "是否适用": 2,
                "标准及出处": 3,
                "账载值": 4,
                "原始值": 5,
                "证据位置": 6,
                "实际动作与复算": 7,
                "说明": 9,
            }
            for 键, 列 in 对应.items():
                if 键 in 项[2]:
                    写值(表, 表.cell(行, 列), 键, 项[2][键], 表["B4"].value)


def 写结论(表, 结论):
    for 键, 值 in (结论 or {}).items():
        行 = 找(表, 键)
        if not 行:
            失败(表["B4"].value, 表.title, 键, "", "底稿没有此字段")
        写值(表, 表.cell(行, 2), 键, 值, 表["B4"].value)


def 总表落点(总, 页名, 凭证号):
    空行 = None
    for 行 in range(2, 总.max_row + 1):
        值 = 总.cell(行, 1).value
        if 值 == 凭证号 or 引用(页名, "") in str(值):
            return 行
        if 空行 is None and (值 in (None, "") or 引用("单张凭证底稿", "") in str(值)):
            空行 = 行
    return 空行 or 总.max_row + 1


def 写总表(簿, 表, 凭证, 页名):
    总 = 簿["抽凭结果总表"]
    行 = 总表落点(总, 页名, 凭证["凭证号"])
    for 列 in range(1, 15):
        格子 = 总.cell(行, 列)
        if not 格子.has_style:
            格子._style = copy(总.cell(2, 列)._style)
        格子.fill = PatternFill()
    总.cell(行, 3).number_format = "yyyy-mm-dd"
    总.cell(行, 5).number_format = "#,##0.00"
    格 = {
        "A": 找(表, "凭证号"),
        "C": 找(表, "记账日期"),
        "D": 找(表, "业务阶段"),
        "E": 找(表, "受检金额(元)"),
        "K": 找(表, "当前结论"),
        "N": 找(表, "后附附件概要"),
    }
    五项行 = [找(表, 名) for 名 in 五项选项]
    def 公式(列名):
        return '=IF(%s="","",%s)' % (引用(页名, "$B$%s" % 格[列名]), 引用(页名, "$B$%s" % 格[列名]))

    总.cell(行, 1).value = 公式("A")
    总.cell(行, 3).value = 公式("C")
    总.cell(行, 4).value = 公式("D")
    总.cell(行, 5).value = 公式("E")
    for 列, 结果行 in zip(range(6, 11), 五项行):
        总.cell(行, 列).value = '=IF(%s="","",%s)' % (
            引用(页名, "H%s" % 结果行),
            引用(页名, "H%s" % 结果行),
        )
    总.cell(行, 11).value = 公式("K")
    总.cell(行, 14).value = 公式("N")
    if "源文件" in 凭证:
        写值(总, 总.cell(行, 2), "源文件", 凭证["源文件"], 凭证["凭证号"])
    总.cell(行, 12).value = 凭证.get("问题情况")
    链接 = 总.cell(行, 13)
    链接.value = "打开"
    链接.hyperlink = Hyperlink(ref=链接.coordinate, location=引用(页名, "A1"), display="打开")
    颜色 = 着色.get(凭证.get("问题情况"))
    if 颜色:
        填充 = PatternFill("solid", fgColor=颜色)
        for 列 in range(1, 15):
            总.cell(行, 列).fill = 填充
    返回 = 表["H1"]
    返回.value = "← 返回总表"
    返回.hyperlink = Hyperlink(ref="H1", location=引用(总.title, f"A{行}"), display=返回.value)
    return 行


def 写问题(簿, 凭证, 源文件):
    名 = "问题及未决事项"
    问题 = 凭证.get("问题") or []
    字段 = ["事项", "具体事实", "标准", "差异金额", "性质", "证据位置", "当前状态", "口径说明"]
    号 = 凭证["凭证号"]
    if 名 in 簿.sheetnames:
        汇总 = 簿[名]
        if 汇总["B1"].value == "事项":
            汇总.insert_cols(2)
            汇总["B1"] = "源文件"
        for 行 in range(汇总.max_row, 1, -1):
            if 汇总.cell(行, 1).value == 号:
                汇总.delete_rows(行)
    elif 问题:
        汇总 = 簿.create_sheet(名)
        汇总.append(["凭证号", "源文件", *字段])
        for 格 in 汇总[1]:
            格.font = Font(bold=True)
            格.fill = PatternFill("solid", fgColor="DCE7F0")
            汇总.column_dimensions[格.column_letter].width = 23
    else:
        return
    for 条 in 问题:
        行 = 汇总.max_row + 1
        for 列, (键, 值) in enumerate(zip(
            ["凭证号", "源文件", *字段],
            [号, 源文件, *(条.get(键) for 键 in 字段)],
        ), 1):
            格 = 汇总.cell(行, 列)
            if 键 == "差异金额":
                try:
                    写数字(格, 值)
                except ValueError as 错:
                    失败(号, 名, 键, 格.coordinate, str(错))
            else:
                写值(汇总, 格, 键, 值, 号)
            格.alignment = Alignment(wrap_text=True, vertical="center")
            格.fill = PatternFill("solid", fgColor=着色[凭证["问题情况"]])
    汇总.freeze_panes = "A2"
    汇总.auto_filter.ref = f"A1:J{汇总.max_row}"
    if 汇总.max_row == 1:
        del 簿[名]
    else:
        汇总.sheet_state = "visible"


def 写修订(表, 凭证, 原结论, 原结果):
    新结论 = 凭证["结论"]["当前结论"]
    新结果 = dict(项[:2] for 项 in 凭证["五项"])
    变化 = [f"{名}：{原结果[名]} → {值}" for 名, 值 in 新结果.items() if 原结果[名] != 值]
    修订 = 凭证.get("修订")
    if 新结论 == 原结论 and not 变化:
        return
    if 原结论 in (None, "未执行", "检查中"):
        return
    字段 = ("时间", "执行者", "修改原因", "证据位置")
    if not 修订 or not all(修订.get(键) for 键 in 字段):
        失败(凭证["凭证号"], 表.title, "修订", "", "更改已有判断须填写修订时间、执行者、原因和证据位置")
    原因 = "\n".join([修订["修改原因"], *变化])
    记录 = [修订["时间"], 修订["执行者"], 原结论, 新结论, 原因, 修订["证据位置"]]
    行 = max(找(表, "修订历史") + 2, 表.max_row + 1)
    while 行 > 找(表, "修订历史") + 2 and all(表.cell(行 - 1, 列).value is None for 列 in range(1, 7)):
        行 -= 1
    for 列, 值 in enumerate(记录, 1):
        写值(表, 表.cell(行, 列), "修订历史", 值, 凭证["凭证号"])


def 排页签(簿):
    顺序 = ["说明", "抽凭结果总表"]
    if "问题及未决事项" in 簿.sheetnames:
        顺序.append("问题及未决事项")
    for 名 in list(簿.sheetnames):
        if 名 not in 顺序 and 名 != "单张凭证底稿":
            顺序.append(名)
    if "单张凭证底稿" in 簿.sheetnames:
        顺序.append("单张凭证底稿")
    for i, 名 in enumerate(顺序):
        簿.move_sheet(名, offset=i - 簿.index(簿[名]))
    簿.active = 簿["说明"]


def 核对落盘(路径, 顺序, 快照, 链接, 号):
    簿 = load_workbook(路径)
    try:
        if 簿.sheetnames != 顺序:
            失败(号, "说明", "页签顺序", "", "重新打开后的页签顺序不一致")
        for 名, 格子们 in 快照.items():
            for 坐标, 预期 in 格子们.items():
                实际 = 簿[名][坐标].value
                if 实际 != 预期 and not (
                    (实际 is None and 预期 == "") or
                    (isinstance(预期, Decimal) and 实际 == float(预期))
                ):
                    失败(号, 名, "落盘回读", 坐标, "实际值与写入值不一致")
        for 页名, 地址, 目标 in 链接:
            超链 = 簿[页名][地址].hyperlink
            if 超链 is None or 超链.location != 目标:
                失败(号, 页名, "导航链接", 地址, "重新打开后的链接目标不一致")
    finally:
        簿.close()


def 哈希(路径):
    with 路径.open("rb") as 文件:
        return file_digest(文件, "sha256").hexdigest()


def 保存(簿, 底稿, 原哈希, 快照, 链接, 号):
    顺序 = 簿.sheetnames
    with tempfile.TemporaryDirectory(prefix="抽凭写入-", dir=底稿.parent) as 目录:
        待发布 = Path(目录) / 底稿.name
        簿.save(待发布)
        核对落盘(待发布, 顺序, 快照, 链接, 号)
        if (哈希(底稿) if 底稿.exists() else None) != 原哈希:
            失败(号, "说明", "底稿", "", "写入期间磁盘文件有变化，先核对版本")
        if 原哈希 is not None:
            备份根 = Path(os.environ.get("抽凭备份目录") or Path.home() / "BackUp")
            子目录 = datetime.now().strftime("抽凭底稿_%Y%m%d_%H%M%S_%f")
            备份 = 备份根 / 子目录 / 底稿.name
            备份.parent.mkdir(parents=True)
            shutil.copy2(底稿, 备份)
            if 哈希(备份) != 原哈希 or 哈希(底稿) != 原哈希:
                失败(号, "说明", "底稿备份", "", "备份与写入前的底稿不一致")
        if 原哈希 is None:
            待发布.rename(底稿)
        else:
            待发布.replace(底稿)
        核对落盘(底稿, 顺序, 快照, 链接, 号)


def 填写(底稿, 数据):
    凭证 = 数据["凭证"]
    号 = 凭证["凭证号"]
    校验选项(凭证)
    底稿 = Path(底稿).resolve()
    源账 = (数据.get("序时账") or {}).get("路径")
    if 底稿.suffix.lower() != ".xlsx" or 底稿 == 模板.resolve() or (源账 and 底稿 == Path(源账).resolve()):
        失败(号, "", "底稿路径", "", "请指定独立的 .xlsx 底稿文件")
    原哈希 = 哈希(底稿) if 底稿.exists() else None
    簿 = load_workbook(底稿 if 原哈希 else 模板)
    try:
        必需页签 = {"说明", "抽凭结果总表"}
        if not 必需页签 <= set(簿.sheetnames):
            失败(号, "", "页签", "", f"底稿缺少页签：{'、'.join(sorted(必需页签 - set(簿.sheetnames)))}")
        总表头 = ("凭证号", "源文件", "记账日期", "业务内容", "受检金额(元)", "原始凭证",
               "账证相符", "账务处理", "期间归属", "回款户名", "一句话结论", "问题情况", "明细页", "后附附件概要")
        for 列, 预期 in enumerate(总表头, 1):
            格 = 簿["抽凭结果总表"].cell(1, 列)
            if 格.value != 预期:
                失败(号, "抽凭结果总表", 预期, 格.coordinate, "工作簿表头与现行格式不同")
        记录明细 = [页 for 页 in 簿.worksheets if 页.title not in
                   {"说明", "抽凭结果总表", "问题及未决事项", "单张凭证底稿"}]
        已有 = next((页 for 页 in 记录明细 if 页["B4"].value == 号), None)
        页名 = 凭证.get("页签简称") or 号
        if 已有 is None and (
            页名 in ("单张凭证底稿", "问题及未决事项")
            or
            len(页名) > 31 or any(字 in 页名 for 字 in '\\\\/*?:[]')
            or any(页名.casefold() == 名.casefold() for 名 in 簿.sheetnames)
        ):
            失败(号, 页名, "页签名", "", "请提供可辨认且不重名的页签简称")
        if 已有 is None or "分录" in 凭证:
            核对分录(数据, 凭证)
        主体 = (凭证.get("基本信息") or {}).get("主体／账套")
        if 已有 is None and not 主体:
            失败(号, 页名, "主体／账套", "B3", "新增凭证须注明主体或账套")
        if 主体 and any(页["B3"].value not in (None, "", 主体) for 页 in 记录明细):
            失败(号, 页名, "主体／账套", "B3", "工作簿已有其他主体或账套")
        表 = 已有 if 已有 is not None else 复制明细(簿, 页名)
        原结论 = 表.cell(找(表, "当前结论"), 2).value
        原结果 = {名: 表.cell(找(表, 名), 8).value for 名 in 五项选项}
        原首次 = 表.cell(找(表, "初次结论与日期"), 2).value

        写基本信息(表, 凭证)
        if "分录" in 凭证:
            写记录(表, "分录记录", "证据索引", 凭证["分录"],
                 ("行次", "摘要", "科目及明细", "借方", "贷方", "交易对方", "出处"), (4, 5))
        if "证据" in 凭证:
            写记录(表, "证据索引", "五项检查", 凭证["证据"],
                 ("索引", "种类", "文件路径", "页码位置", "关键事实"))
        写五项(表, 凭证["五项"])
        写结论(表, 凭证["结论"])
        if 原首次:
            表.cell(找(表, "初次结论与日期"), 2).value = 原首次
        写修订(表, 凭证, 原结论, 原结果)
        总表行 = 写总表(簿, 表, 凭证, 表.title)
        总表 = 簿["抽凭结果总表"]
        写问题(簿, 凭证, 总表.cell(总表行, 2).value)
        说明 = 簿["说明"]
        for 字段, 值 in (数据.get("说明") or {}).items():
            行 = 找(说明, 字段)
            if not 行:
                失败(号, "说明", 字段, "", "说明页没有该字段")
            格 = 说明.cell(行, 2)
            写值(说明, 格, 字段, 值, 号)
            对齐 = copy(格.alignment)
            对齐.wrap_text = True
            格.alignment = 对齐
            字符宽度 = max(int(说明.column_dimensions["B"].width) - 2, 1)
            行数 = sum(max(1, ceil(sum(2 if east_asian_width(字) in ("W", "F") else 1
                                     for 字 in 段) / 字符宽度)) for 段 in str(值 or "").split("\n"))
            说明.row_dimensions[行].height = min(409, max(18, 16 * 行数 + 3))
        排页签(簿)
        完成张数 = sum(
            页.cell(行, 2).value == "现有资料检查已完成"
            for 页 in 簿.worksheets if 页.title not in
            {"说明", "抽凭结果总表", "问题及未决事项", "单张凭证底稿"}
            if (行 := 找(页, "执行状态"))
        )
        统计行 = 找(说明, "已检查张数") or 说明.max_row + 1
        说明.cell(统计行, 1, "已检查张数")
        说明.cell(统计行, 2).value = 完成张数
        快照 = {
            页.title: {格.coordinate: 格.value for 行 in 页.iter_rows() for 格 in 行 if 格.value is not None}
            for 页 in (表, 说明)
        }
        快照[总表.title] = {格.coordinate: 格.value for 格 in 总表[总表行] if 格.value is not None}
        if "问题及未决事项" in 簿.sheetnames:
            页 = 簿["问题及未决事项"]
            快照[页.title] = {格.coordinate: 格.value for 行 in 页.iter_rows() for 格 in 行 if 格.value is not None}
        链接 = [(表.title, "H1", 引用(总表.title, f"A{总表行}")),
              (总表.title, f"M{总表行}", 引用(表.title, "A1"))]
        保存(簿, 底稿, 原哈希, 快照, 链接, 号)
    finally:
        簿.close()
    状态 = 凭证["结论"]["执行状态"]
    print(f"已写入完整 凭证号={号} 本次已保存张数=1 执行状态={状态} 已检查张数={完成张数}")


def main():
    参数 = argparse.ArgumentParser()
    参数.add_argument("--底稿", required=True)
    参数.add_argument("--数据", required=True)
    得到 = 参数.parse_args()
    号 = ""
    try:
        数据 = json.loads(Path(得到.数据).read_text(encoding="utf-8-sig"))
        号 = 数据["凭证"]["凭证号"]
        填写(得到.底稿, 数据)
    except (OSError, ValueError, TypeError, KeyError, AttributeError, BadZipFile) as 错:
        失败(号, "", "数据或工作簿", "", str(错))


if __name__ == "__main__":
    main()
