# -*- coding: utf-8 -*-
"""把模型已经判断好的一张凭证写入抽凭底稿。不代下结论，不代算利息。"""
import argparse
import json
import shutil
import sys
from copy import copy
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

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
        return Decimal(str(值)).quantize(Decimal("0.01"))
    except InvalidOperation:
        return None


def 写数字(格, 值):
    数 = 金额(值)
    if 数 is None:
        格.value = None
        return
    格.value = int(数) if 数 == 数.to_integral() else float(数)
    格.number_format = "#,##0.00"


def 找(表, 标题):
    for 行 in range(1, 表.max_row + 1):
        if 表.cell(行, 1).value == 标题:
            return 行
    return None


def 引用(页名, 格子):
    return "'%s'!%s" % (页名.replace("'", "''"), 格子)


def 读序时账(路径, 工作表):
    簿 = load_workbook(路径, read_only=True, data_only=True)
    try:
        表 = 簿[工作表] if 工作表 else 簿[簿.sheetnames[0]]
        return [行 for 行 in 表.iter_rows(values_only=True)]
    finally:
        簿.close()


def 表头列(行们):
    for 行 in 行们[:8]:
        映射 = {}
        for 序号, 值 in enumerate(行):
            if isinstance(值, str) and 值.strip() in ("凭证号", "借方金额", "贷方金额"):
                映射[值.strip()] = 序号
        if {"凭证号", "借方金额", "贷方金额"} <= set(映射):
            return 映射
    return None


def 核对分录(数据, 凭证):
    号 = 凭证.get("凭证号") or ""
    账 = 数据.get("序时账") or {}
    if not 账.get("路径"):
        失败(号, "", "序时账", "", "没有给出序时账路径")
    行们 = 读序时账(账["路径"], 账.get("工作表") or "")
    列 = 表头列(行们)
    if not 列:
        失败(号, 账.get("工作表") or "", "序时账", "", "表头里没有凭证号、借方金额、贷方金额")
    期望 = str(凭证.get("序时账凭证号") or "").strip()
    if not 期望:
        失败(号, "", "序时账凭证号", "", "没有给出序时账上的凭证号")
    for 条 in 凭证.get("分录") or []:
        行次 = int(条.get("行次") or 0)
        if 行次 < 1 or 行次 > len(行们):
            失败(号, 账.get("工作表") or "", "行次", str(行次), "序时账没有这一行")
        源 = 行们[行次 - 1]
        实际 = "" if 源[列["凭证号"]] is None else str(源[列["凭证号"]]).strip()
        if 实际 != 期望:
            失败(
                号,
                账.get("工作表") or "",
                "行次",
                str(行次),
                "这一行的凭证号是%s，不是%s" % (实际, 期望),
            )
        借 = 金额(条.get("借方"))
        贷 = 金额(条.get("贷方"))
        if 借 is None and 贷 is None:
            失败(号, "", "分录", str(行次), "这一行没有借方或贷方金额")
        if 借 is not None and 金额(源[列["借方金额"]]) != 借:
            失败(号, "", "借方", str(行次), "与序时账借方金额不一致")
        if 贷 is not None and 金额(源[列["贷方金额"]]) != 贷:
            失败(号, "", "贷方", str(行次), "与序时账贷方金额不一致")


def 校验选项(凭证):
    号 = 凭证.get("凭证号") or ""
    if not 号:
        失败("", "", "凭证号", "", "没有凭证号")
    for 字 in '\\/*?:[]':
        if 字 in 号 or len(号) > 31:
            失败(号, "", "页签名", 号, "凭证号不能作为页签名")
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
    for 项 in 凭证.get("五项") or []:
        名称, 结果 = 项[0], 项[1]
        if 名称 not in 五项选项:
            失败(号, "单张凭证底稿", 名称, "", "底稿上没有这个检查项")
        行 = 位置.get(名称)
        if 结果 not in 五项选项[名称]:
            失败(号, "单张凭证底稿", 名称, "H%s" % 行, "单项结果不在允许的选项里")


def 扩到(表, 标题, 下一标题, 条数):
    头 = 找(表, 标题) + 1
    尾 = 找(表, 下一标题)
    容量 = 尾 - 头 - 1
    缺口 = 条数 - 容量
    if 缺口 > 0:
        表.insert_rows(尾, 缺口)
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


def 解除合并(表):
    for 区 in list(表.merged_cells.ranges):
        表.unmerge_cells(str(区))


def 复制明细(簿, 页名):
    if 页名 in 簿.sheetnames:
        del 簿[页名]
    新 = 簿.copy_worksheet(簿["单张凭证底稿"])
    新.title = 页名
    解除合并(新)
    return 新


def 写基本信息(表, 凭证):
    信息 = dict(凭证.get("基本信息") or {})
    未读 = 信息.get("未读范围") or ""
    已读 = 信息.get("已读文件与页码") or ""
    if 未读 and "未读" not in 已读:
        已读 = (已读 + " 未读：" + 未读).strip()
    信息["已读文件与页码"] = 已读
    信息["凭证号"] = 凭证["凭证号"]
    for 键, 值 in 信息.items():
        if 键 == "未读范围":
            continue
        行 = 找(表, 键)
        if not 行:
            continue
        格 = 表.cell(行, 2)
        if 键 == "记账日期" and 值:
            格.value = datetime.strptime(str(值)[:10], "%Y-%m-%d")
            格.number_format = "yyyy-mm-dd"
        elif 键 == "受检金额(元)":
            写数字(格, 值)
        else:
            格.value = 值
    表["A1"] = "%s 抽凭底稿" % 凭证["凭证号"]


def 写分录(表, 分录):
    头 = 扩到(表, "分录记录", "证据索引", len(分录))
    for 序号, 条 in enumerate(分录, start=1):
        行 = 头 + 序号
        表.cell(行, 1).value = 条.get("行次")
        表.cell(行, 2).value = 条.get("摘要")
        表.cell(行, 3).value = 条.get("科目及明细")
        写数字(表.cell(行, 4), 条.get("借方"))
        写数字(表.cell(行, 5), 条.get("贷方"))
        表.cell(行, 6).value = 条.get("交易对方")
        表.cell(行, 7).value = 条.get("出处")


def 写证据(表, 证据):
    头 = 扩到(表, "证据索引", "五项检查", len(证据))
    for 序号, 条 in enumerate(证据, start=1):
        行 = 头 + 序号
        表.cell(行, 1).value = 条.get("索引")
        表.cell(行, 2).value = 条.get("种类")
        表.cell(行, 3).value = 条.get("文件路径")
        表.cell(行, 4).value = 条.get("页码位置")
        表.cell(行, 5).value = 条.get("关键事实")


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
                    表.cell(行, 列).value = 项[2][键]


def 写结论(表, 结论):
    for 键, 值 in (结论 or {}).items():
        行 = 找(表, 键)
        if 行:
            表.cell(行, 2).value = 值


def 总表落点(总, 页名):
    for 行 in range(2, 总.max_row + 2):
        值 = 总.cell(行, 1).value
        if isinstance(值, str) and ("'%s'" % 页名) in 值:
            return 行
    for 行 in range(2, 总.max_row + 1):
        值 = 总.cell(行, 1).value
        if isinstance(值, str) and 值.startswith("=") and "单张凭证底稿" not in 值:
            break
    else:
        return 2
    行 = 2
    while 总.cell(行, 1).value not in (None, ""):
        行 += 1
    return 行


def 写总表(簿, 表, 凭证, 页名):
    总 = 簿["抽凭结果总表"]
    行 = 总表落点(总, 页名)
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
    总.cell(行, 2).value = 凭证.get("源文件") or ""
    总.cell(行, 12).value = 凭证.get("问题情况")
    总.cell(行, 13).value = '=IF(A%d="","",HYPERLINK("#%s","打开"))' % (
        行,
        引用(页名, "A1"),
    )
    颜色 = 着色.get(凭证.get("问题情况"))
    if 颜色:
        填充 = PatternFill("solid", fgColor=颜色)
        for 列 in range(1, 15):
            总.cell(行, 列).fill = 填充
    表["H1"] = '=HYPERLINK("#抽凭结果总表!A%d","← 返回总表")' % 行
    return 行


def 写问题(簿, 凭证):
    问题 = 凭证.get("问题") or []
    if not 问题:
        return
    名 = "问题及未决事项"
    if 名 not in 簿.sheetnames:
        表 = 簿.create_sheet(名)
        for 列, 标题 in enumerate(
            ["凭证号", "事项", "具体事实", "标准", "差异金额", "性质", "证据位置", "当前状态", "口径说明"],
            start=1,
        ):
            格 = 表.cell(1, 列, 标题)
            格.font = Font(bold=True)
        表.freeze_panes = "A2"
        表.auto_filter.ref = "A1:I1"
    else:
        表 = 簿[名]
    起点 = 表.max_row + 1
    if 表.cell(1, 1).value != "凭证号":
        起点 = 1
    for 条 in 问题:
        值 = [
            凭证["凭证号"],
            条.get("事项"),
            条.get("具体事实"),
            条.get("标准"),
            条.get("差异金额"),
            条.get("性质"),
            条.get("证据位置"),
            条.get("当前状态"),
            条.get("口径说明"),
        ]
        for 列, 项 in enumerate(值, start=1):
            格 = 表.cell(起点, 列, 项)
            格.alignment = Alignment(wrap_text=True, vertical="center")
        if isinstance(值[4], (int, float)):
            表.cell(起点, 5).number_format = "#,##0.00"
        起点 += 1


def 排页签(簿):
    顺序 = ["说明", "抽凭结果总表"]
    if "问题及未决事项" in 簿.sheetnames:
        顺序.append("问题及未决事项")
    for 名 in list(簿.sheetnames):
        if 名 not in 顺序 and 名 != "单张凭证底稿":
            顺序.append(名)
    if "单张凭证底稿" in 簿.sheetnames:
        顺序.append("单张凭证底稿")
    现有 = {表.title: 表 for 表 in 簿.worksheets}
    簿._sheets = [现有[名] for 名 in 顺序]


def 核对落盘(路径, 页名, 凭证号, 结果行, 总表行):
    簿 = load_workbook(路径)
    if 簿.sheetnames[0] != "说明" or 簿.sheetnames[1] != "抽凭结果总表":
        失败(凭证号, "说明", "页签顺序", "", "说明或总表不在最前")
    if 簿.sheetnames[-1] != "单张凭证底稿":
        失败(凭证号, "单张凭证底稿", "页签顺序", "", "空白模板不在最后")
    明细 = 簿[页名]
    if 明细["B4"].value != 凭证号:
        失败(凭证号, 页名, "凭证号", "B4", "重新打开后凭证号不对")
    公式 = 簿["抽凭结果总表"].cell(总表行, 6).value or ""
    if 页名 not in 公式 or ("H%d" % 结果行) not in 公式:
        失败(凭证号, "抽凭结果总表", "原始凭证", "F%d" % 总表行, "总表公式没有指到扩行后的结果格")
    实际行 = 找(明细, "原始凭证是否齐全")
    if 实际行 != 结果行:
        失败(凭证号, 页名, "原始凭证是否齐全", "H%d" % 实际行, "重新打开后结果行变了")


def 填写(底稿, 数据):
    凭证 = 数据["凭证"]
    号 = 凭证.get("凭证号") or ""
    核对分录(数据, 凭证)
    校验选项(凭证)
    if not Path(底稿).exists():
        shutil.copy(模板, 底稿)
    簿 = load_workbook(底稿)
    表 = 复制明细(簿, 号)
    写基本信息(表, 凭证)
    写分录(表, 凭证.get("分录") or [])
    写证据(表, 凭证.get("证据") or [])
    写五项(表, 凭证.get("五项") or [])
    写结论(表, 凭证.get("结论") or {})
    总表行 = 写总表(簿, 表, 凭证, 号)
    写问题(簿, 凭证)
    排页签(簿)
    结果行 = 找(表, "原始凭证是否齐全")
    簿.save(底稿)
    簿.close()
    核对落盘(底稿, 号, 号, 结果行, 总表行)
    print("已写入完整 凭证号=%s" % 号)


def main():
    参数 = argparse.ArgumentParser()
    参数.add_argument("--底稿", required=True)
    参数.add_argument("--数据", required=True)
    得到 = 参数.parse_args()
    数据 = json.loads(Path(得到.数据).read_text(encoding="utf-8-sig"))
    填写(得到.底稿, 数据)


if __name__ == "__main__":
    main()
