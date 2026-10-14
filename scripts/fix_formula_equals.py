#!/usr/bin/env python3
"""修复 xlsx 中公式单元格的「多余等号」。

背景：
    部分表格写入工具在写公式时，底层 OOXML 会把 <f> 的内容误写成 "=FORMULA"
    （即多出一个前导等号），例如 <f>=VLOOKUP(...)</f>。这在 Excel/WPS 中属于
    非法公式，打开时可能报错或显示为文本。正确写法应为 <f>VLOOKUP(...)</f>。

本脚本在 zip 层面修正该问题：
    - 只把公式节点 <f ...>= 修正为 <f ...>=（去掉多余等号），
    - 不改动任何其它内容与压缩结构，保留原有格式。

用法:
    python fix_formula_equals.py <input.xlsx> [output.xlsx]

    - 不指定 output 时，原地修复（先写临时文件，再替换原文件）。
    - 会打印修复的公式数量。

退出码:
    0 = 成功（含无需修复）
    1 = 参数/IO 错误
"""

import os
import re
import sys
import shutil
import zipfile
import tempfile

FORMULA_RE = re.compile(rb'(<f[^>]*>)=')


def fix_file(src: str, dst: str) -> int:
    """把 src 中的 <f>= 修正为 <f>，写入 dst。返回修正的公式数量。"""
    fixed = 0
    with zipfile.ZipFile(src, 'r') as zin, \
            zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.endswith('.xml') and b'<f' in data:
                new_data, n = FORMULA_RE.subn(rb'\1', data)
                if n:
                    fixed += n
                    data = new_data
            zout.writestr(item, data)
    return fixed


def main() -> int:
    if len(sys.argv) < 2 or len(sys.argv) > 3:
        print(__doc__)
        return 1

    src = os.path.abspath(sys.argv[1])
    if not os.path.isfile(src):
        print(f"错误：找不到文件 {src}")
        return 1

    in_place = len(sys.argv) == 2
    dst = src if in_place else os.path.abspath(sys.argv[2])

    if in_place:
        fd, tmp = tempfile.mkstemp(suffix='.xlsx')
        os.close(fd)
    else:
        tmp = dst

    try:
        fixed = fix_file(src, tmp)
        if in_place:
            shutil.move(tmp, src)
    except Exception as e:  # noqa: BLE001
        print(f"错误：修复失败 - {e}")
        if in_place and os.path.exists(tmp):
            os.remove(tmp)
        return 1

    if fixed:
        print(f"已修正 {fixed} 个公式（去掉多余等号）。")
    else:
        print("未发现需要修正的公式。")
    print(f"输出文件：{dst}")
    return 0


if __name__ == '__main__':
    sys.exit(main())
