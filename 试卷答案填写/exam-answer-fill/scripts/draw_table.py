# -*- coding: utf-8 -*-
"""在已填字的页图上画红色表格框线（用于还原答案页的表格结构）。

用法:
  python draw_table.py <page.png> <x0> <y0> <x1> <y1> <rows> <cols> [line_width=3] [out.png]

说明:
- x0,y0 为表格左上角，x1,y1 为右下角（像素坐标）
- rows/cols 为行数、列数，网格线等分
- 默认原地覆盖 page.png；指定 out.png 则另存
"""
import sys
from PIL import Image, ImageDraw


def main():
    if len(sys.argv) < 8:
        print(__doc__)
        sys.exit(1)
    png = sys.argv[1]
    x0, y0, x1, y1 = map(int, sys.argv[2:6])
    rows, cols = int(sys.argv[6]), int(sys.argv[7])
    line_width = int(sys.argv[8]) if len(sys.argv) > 8 else 3
    out = sys.argv[9] if len(sys.argv) > 9 else png

    if rows < 1 or cols < 1 or x1 <= x0 or y1 <= y0:
        print('invalid table geometry or rows/cols')
        sys.exit(1)

    img = Image.open(png).convert('RGB')
    d = ImageDraw.Draw(img)
    red = (220, 0, 0)
    lw = max(1, line_width)

    d.rectangle([x0, y0, x1, y1], outline=red, width=lw)
    for r in range(1, rows):
        y = round(y0 + (y1 - y0) * r / rows)
        d.line([(x0, y), (x1, y)], fill=red, width=lw)
    for c in range(1, cols):
        x = round(x0 + (x1 - x0) * c / cols)
        d.line([(x, y0), (x, y1)], fill=red, width=lw)

    img.save(out)
    print(f'drew {rows}x{cols} table on {out}')


if __name__ == '__main__':
    main()