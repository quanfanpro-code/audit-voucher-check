# -*- coding: utf-8 -*-
"""把 PDF 指定页或没有文字的页转成图片。不修改原 PDF。"""
import argparse
import sys
import tempfile
from pathlib import Path

import pymupdf


def 转(pdf路径, 指定页, 缺少文字):
    路径 = Path(pdf路径)
    文 = pymupdf.open(路径)
    try:
        要 = set(指定页)
        if 缺少文字:
            for 序号, 页 in enumerate(文, start=1):
                文字 = 页.get_text("text") or ""
                if not 文字.strip():
                    要.add(序号)
        if not 要:
            print("没有需要转出的页")
            return 0
        目录 = Path(tempfile.gettempdir()) / "凭证图片" / 路径.stem
        目录.mkdir(parents=True, exist_ok=True)
        for 号 in sorted(要):
            if 号 < 1 or 号 > 文.page_count:
                print("失败 字段=页 单元格=%s 原因=PDF没有这一页" % 号)
                return 2
            目标 = 目录 / ("第%d页.png" % 号)
            文[号 - 1].get_pixmap(matrix=pymupdf.Matrix(2, 2)).save(str(目标))
            print("第%d页 %s" % (号, 目标))
        return 0
    finally:
        文.close()


def main():
    参数 = argparse.ArgumentParser()
    参数.add_argument("--pdf", required=True)
    参数.add_argument("--页", default="")
    参数.add_argument("--缺少文字的页", action="store_true")
    得到 = 参数.parse_args()
    指定 = []
    if 得到.页.strip():
        指定 = [int(块) for 块 in 得到.页.split(",") if 块.strip()]
    raise SystemExit(转(得到.pdf, 指定, 得到.缺少文字的页))


if __name__ == "__main__":
    main()
