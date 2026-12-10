# -*- coding: utf-8 -*-
"""把 PDF 指定页或没有文字的页转成图片。不修改原 PDF。"""
import argparse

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
        越界 = sorted(页 for 页 in 要 if not 1 <= 页 <= 文.page_count)
        if 越界:
            print(f"失败 文件={路径} 页码={越界[0]} 原因=PDF没有这一页")
            return 2
        根目录 = Path(tempfile.gettempdir()) / "凭证图片"
        根目录.mkdir(exist_ok=True)
        目录 = Path(tempfile.mkdtemp(prefix="转图-", dir=根目录))
        for 号 in sorted(要):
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
    try:
        指定 = [int(块) for 块 in 得到.页.split(",") if 块.strip()]
        if not 指定 and not 得到.缺少文字的页:
            参数.error("请指定 --页 或 --缺少文字的页")
        结果 = 转(得到.pdf, 指定, 得到.缺少文字的页)
    except (ValueError, OSError, RuntimeError, pymupdf.FileDataError) as 错:
        print(f"失败 文件={得到.pdf} 页码={得到.页} 原因={错}")
        结果 = 2
    raise SystemExit(结果)


if __name__ == "__main__":
    main()
