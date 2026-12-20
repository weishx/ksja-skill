# -*- coding: utf-8 -*-
"""对试卷页图跑 OCR，输出带坐标 JSON。
用法: python run_ocr.py <png_dir> <out.json>
关键: 关闭文档预处理/矫正(use_doc_orientation_classify=False, use_doc_unwarping=False)，
否则返回坐标整体偏移，填答案会全错位。另需 enable_mkldnn=False 避免部分环境报错。
"""
import sys, os, json, glob, re
from paddleocr import PaddleOCR

def main():
    png_dir, out_json = sys.argv[1], sys.argv[2]
    files = sorted(glob.glob(os.path.join(png_dir, 'page-*.png')))
    if not files:
        print('no page-*.png in', png_dir); sys.exit(1)
    ocr = PaddleOCR(lang='ch', enable_mkldnn=False,
                    use_doc_orientation_classify=False,
                    use_doc_unwarping=False,
                    use_textline_orientation=False)
    allres = {}
    for f in files:
        m = re.search(r'page-(\d+)\.png$', f)
        p = int(m.group(1))
        r = ocr.ocr(f)
        d = r[0].json['res']
        lines = []
        for txt, sc, box in zip(d['rec_texts'], d['rec_scores'], d['rec_boxes']):
            x0, y0, x1, y1 = box
            lines.append({'text': txt, 'conf': float(sc),
                          'x0': float(x0), 'x1': float(x1),
                          'y0': float(y0), 'y1': float(y1)})
        lines.sort(key=lambda a: (round(a['y0']/25), a['x0']))
        allres[str(p)] = lines
        print('page', p, 'lines', len(lines))
    with open(out_json, 'w', encoding='utf-8') as fp:
        json.dump(allres, fp, ensure_ascii=False, indent=1)
    print('saved', out_json)

if __name__ == '__main__':
    main()
