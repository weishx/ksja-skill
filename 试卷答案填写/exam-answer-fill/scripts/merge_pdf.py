# -*- coding: utf-8 -*-
"""把批注后的页图按原PDF页面尺寸合并成新PDF(不修改原PDF)。
用法: python merge_pdf.py <原exam.pdf> <png路径模板> <out.pdf>
模板里用 {p} 代表页码(1起), 如 "C:/work/center_p{p}.png"
若输出文件被占用: 自动提示改用 _v2/_v3 新文件名。
"""
import sys, os, shutil, tempfile
import fitz

def main():
    exam_pdf, pattern, out_pdf = sys.argv[1], sys.argv[2], sys.argv[3]
    src = fitz.open(exam_pdf)
    out = fitz.open()
    for i in range(src.page_count):
        p = i + 1
        png = pattern.format(p=p)
        if not os.path.exists(png):
            print('MISSING page image:', png); sys.exit(1)
        r = src[i].rect
        pg = out.new_page(width=r.width, height=r.height)
        pg.insert_image(r, filename=png)
    tmp = out_pdf + '.tmp.pdf'
    out.save(tmp, garbage=4, deflate=True)
    out.close(); src.close()
    try:
        shutil.copyfile(tmp, out_pdf)
        os.remove(tmp)
        print('SAVED', out_pdf)
    except PermissionError as e:
        print('LOCKED (目标文件被占用，可能开在预览里):', e)
        print('请改用新文件名如 xxx_v2.pdf / xxx_v3.pdf 作为 out_pdf 重试')
        sys.exit(2)

if __name__ == '__main__':
    main()
