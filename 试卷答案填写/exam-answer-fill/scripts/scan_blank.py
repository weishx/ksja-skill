# -*- coding: utf-8 -*-
"""扫描一行带内的"零墨迹列"区间，用来量括号/方框/圆圈内部的真实空白中心。
用法: python scan_blank.py <page.png> <x0> <x1> <y0> <y1> [minlen=18]
输出: 每个区间 (start, end, width, center)
说明:
- x0..x1 限定横向搜索范围，y0..y1 为行带(取文字高度范围即可，如 OCR 框的 y0..y1)
- 量选择题括号: 扫描整行, 找 width≈70~120 的区间 -> center 即答案中心
- 量比较符号圆圈: 取圆圈垂直中线窄条 y=cy-4..cy+4 扫描, 圆内空白区间中点即圆心
- 量方框(□): 扫描该数所在行, 小缝隙(26~95px)中点即方框中心
- 若带内有下划线/浅色线导致找不到空白，换更窄的 y 带（避开线）再试
"""
import sys
import numpy as np
from PIL import Image

def main():
    png = sys.argv[1]
    x0, x1, y0, y1 = map(int, sys.argv[2:6])
    minlen = int(sys.argv[6]) if len(sys.argv) > 6 else 18
    a = np.array(Image.open(png).convert('L'))
    band = a[y0:y1, x0:x1]
    ink = (band < 128).sum(axis=0)
    runs = []
    st = None
    for i, v in enumerate(ink):
        if v == 0:
            if st is None:
                st = i
        else:
            if st is not None:
                if i - st >= minlen:
                    runs.append((x0 + st, x0 + i))
                st = None
    if st is not None and len(ink) - st >= minlen:
        runs.append((x0 + st, x0 + len(ink)))
    for a0, b0 in runs:
        print(f'start={a0} end={b0} width={b0-a0} center={(a0+b0)/2:.1f}')
    if not runs:
        print('(no zero-ink run; try narrower y band or smaller minlen)')

if __name__ == '__main__':
    main()
