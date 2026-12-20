# -*- coding: utf-8 -*-
"""在页图上画出 OCR 框，验证 OCR 坐标是否与图上文字对齐。
用法: python check_ocr.py <page.png> <ocr.json> <page_no> <out.png> [y0 y1]
不给 y0 y1 则画整页(可能很多框，可只取一段 y 区间看局部)。
"""
import sys, json
from PIL import Image, ImageDraw

def main():
    img_path, ocr_path, pno, out = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
    y0 = int(sys.argv[5]) if len(sys.argv) > 5 else 0
    y1 = int(sys.argv[6]) if len(sys.argv) > 6 else 10**9
    ocr = json.load(open(ocr_path, encoding='utf-8'))
    img = Image.open(img_path).convert('RGB')
    d = ImageDraw.Draw(img)
    n = 0
    for L in ocr[str(pno)]:
        if L['y0'] >= y0 and L['y1'] <= y1:
            d.rectangle([L['x0'], L['y0'], L['x1'], L['y1']], outline=(255, 0, 0), width=3)
            n += 1
    y0 = max(0, min(y0, img.height))
    y1 = max(y0, min(y1, img.height))
    img.crop((0, y0, img.width, y1)).save(out)
    print('drew', n, 'boxes ->', out)

if __name__ == '__main__':
    main()
