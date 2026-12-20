# -*- coding: utf-8 -*-
"""自动检测试卷空格并用红字居中填入答案。
用法: python fill_exam.py <config.json>
配置格式见 SKILL.md 第三节。
核心规则:
- 括号/内嵌/方框空位: 用像素列扫描找真实空白区间中心, anchor='mm' 居中画红字
- '=' 与 '：' 后空位: 左对齐紧跟画
- 自动空位按阅读顺序与 answers[页] 一一配对; 数量不等立即报警并停止
"""
import sys, os, json, re
import numpy as np
from PIL import Image, ImageDraw, ImageFont


def est_w(t, s):
    return sum(1.0 if ord(c) > 127 else 0.55 for c in t) * s


def make_lines(boxes):
    lines = []
    for b in sorted(boxes, key=lambda b: ((b['y0'] + b['y1']) / 2, b['x0'])):
        yc = (b['y0'] + b['y1']) / 2
        if lines and abs(yc - lines[-1]['yc']) <= 20:
            l = lines[-1]; l['boxes'].append(b)
            l['yc'] = (l['yc'] * l['n'] + yc) / (l['n'] + 1); l['n'] += 1
        else:
            lines.append({'yc': yc, 'n': 1, 'boxes': [b]})
    for l in lines:
        l['boxes'].sort(key=lambda b: b['x0'])
        l['text'] = ''.join(b['text'] for b in l['boxes'])
    lines.sort(key=lambda l: l['yc'])
    return lines


def slots_from_line(l):
    out = []; boxes = l['boxes']
    for i, b in enumerate(boxes):
        t = b['text'].strip()
        if not t:
            continue
        for m in re.finditer(r'[（(]\s*[)）]', t):
            cw = (b['x1'] - b['x0']) / max(len(t), 1)
            out.append({'x': b['x0'] + m.start() * cw, 'y': b['y0'], 'yb': b['y1'],
                        'w': max((m.end() - m.start()) * cw, 18), 'kind': 'inline'})
        if t.endswith(('(', '（')):
            x = b['x1'] + 6; w = 260
            if i + 1 < len(boxes) and boxes[i + 1]['text'].strip()[:1] in (')', '）'):
                w = max(boxes[i + 1]['x0'] - x - 2, 24)
            out.append({'x': x, 'y': b['y0'], 'yb': b['y1'], 'w': w, 'kind': 'open'})
        if t.endswith('='):
            out.append({'x': b['x1'] + 6, 'y': b['y0'], 'yb': b['y1'], 'w': 260, 'kind': 'eq'})
        if t.endswith(('：', ':')):
            out.append({'x': b['x1'] + 6, 'y': b['y0'], 'yb': b['y1'], 'w': 320, 'kind': 'colon'})
    for i in range(len(boxes) - 1):
        a, b = boxes[i], boxes[i + 1]
        ta, tb = a['text'].strip(), b['text'].strip()
        gap = b['x0'] - a['x1']
        if (26 <= gap <= 95 and ta and tb and ta[-1].isdigit() and tb[0].isdigit()
                and '×' not in ta + tb and '≈' in l['text']):
            out.append({'x': a['x1'] + 10, 'y': a['y0'], 'yb': a['y1'], 'w': gap - 12, 'kind': 'num'})
    out.sort(key=lambda s: s['x'])
    return out


def find_run(arr, s):
    """在槽位附近的行带找连续零墨迹列(真实空白区间)。返回 (start,end) 或 None"""
    y0 = max(0, int(s['y'] - 4)); y1 = min(arr.shape[0], int(s.get('yb', s['y'] + 40) + 4))
    xg = s['x']; we = s['w']
    xs = max(0, int(xg - 30)); xe = min(arr.shape[1], int(xg + max(we, 220) + 100))
    band = arr[y0:y1, xs:xe]
    ink = (band < 128).sum(axis=0)
    runs = []; st = None
    for i, v in enumerate(ink):
        if v == 0:
            if st is None:
                st = i
        else:
            if st is not None:
                if i - st >= 20:
                    runs.append((xs + st, xs + i))
                st = None
    if st is not None and len(ink) - st >= 20:
        runs.append((xs + st, xs + len(ink)))
    cand = [r for r in runs if xg - 30 <= r[0] <= xg + 110 and 20 <= r[1] - r[0] <= 380]
    if not cand:
        return None
    return min(cand, key=lambda r: abs((r[1] - r[0]) - min(we, 200)))


def get_key(d, p):
    return d.get(str(p), d.get(p, []))


def main():
    cfg = json.load(open(sys.argv[1], encoding='utf-8'))
    work = cfg['work']
    ocr = json.load(open(os.path.join(work, cfg.get('ocr', 'ocr.json')), encoding='utf-8'))
    font_path = cfg.get('font', 'C:/Windows/Fonts/simsun.ttc')
    pages = cfg.get('pages', 4)
    answers = cfg['answers']
    exclude = cfg.get('exclude', {})
    manual = cfg.get('manual', {})
    centered = cfg.get('centered', {})
    notes = cfg.get('notes', {})
    notes_fixed = notes.get('fixed', [])
    notes_after = notes.get('after_answers', {})
    after_text = notes.get('after_text', '(答案不唯一)')
    after_size = notes.get('after_size', 26)
    after_gap = notes.get('after_gap', 14)
    red = tuple(cfg.get('color', [220, 0, 0]))
    default_size = cfg.get('font_size', 34)

    for p in range(1, pages + 1):
        lines = make_lines(ocr[str(p)])
        ex = get_key(exclude, p)
        auto = []
        for l in lines:
            if any(k in l['text'] for k in ex):
                continue
            auto.extend(slots_from_line(l))
        auto.sort(key=lambda s: (round(s['y'] / 20), s['x']))
        ans = get_key(answers, p)
        print(f'page {p}: auto={len(auto)} ans={len(ans)}')
        if len(auto) != len(ans):
            print('  !!! MISMATCH - fix exclude/answers/centered before continuing. slots preview:')
            for i, s in enumerate(auto):
                print('   ', i, round(s['x']), round(s['y']), round(s['w']), s['kind'])
            sys.exit(1)

        png_path = os.path.join(work, cfg.get('png_pattern', 'exam_hi/page-{p:04d}.png').format(p=p))
        arr = np.array(Image.open(png_path).convert('L'))
        img = Image.open(png_path).convert('RGB')
        d = ImageDraw.Draw(img)
        ans_geo = {}   # text -> (left, right, y_top) 用于 after_answers 标注定位

        for s, t in zip(auto, ans):
            cy = (s['y'] + s.get('yb', s['y'] + 40)) / 2
            if s['kind'] in ('eq', 'colon'):
                f = ImageFont.truetype(font_path, default_size)
                d.text((s['x'], s['y']), t, fill=red, font=f)
                w = est_w(t, default_size)
                ans_geo[t] = (s['x'], s['x'] + w, s['y'])
                continue
            r = find_run(arr, s)
            size = default_size
            if r:
                rw = r[1] - r[0]; cx = (r[0] + r[1]) / 2
                if est_w(t, size) > rw - 6:
                    size = max(24, int(size * (rw - 6) / est_w(t, size)))
            else:
                cx = s['x'] + min(s['w'], 200) / 2
            f = ImageFont.truetype(font_path, size)
            d.text((cx, cy), t, fill=red, font=f, anchor='mm')
            w = est_w(t, size)
            ans_geo[t] = (cx - w / 2, cx + w / 2, s['y'])

        for item in get_key(manual, p):
            x, y, t, size = item
            d.text((x, y), t, fill=red, font=ImageFont.truetype(font_path, size))

        for item in get_key(centered, p):
            cx, cy, t, size = item
            d.text((cx, cy), t, fill=red, font=ImageFont.truetype(font_path, size), anchor='mm')
            w = est_w(t, size)
            ans_geo.setdefault(t, (cx - w / 2, cx + w / 2, cy - size / 2))

        for item in notes_fixed:
            n_page, x, y, t, size = item
            if int(n_page) == p:
                d.text((x, y), t, fill=red, font=ImageFont.truetype(font_path, size))

        for val in get_key(notes_after, p):
            if val in ans_geo:
                left, right, ytop = ans_geo[val]
                d.text((right + after_gap, ytop + 2), after_text, fill=red,
                       font=ImageFont.truetype(font_path, after_size))
            else:
                print('  WARN: note target not found:', val)

        out_name = cfg.get('out_pattern', 'center_p{p}.png').format(p=p)
        out_path = os.path.join(work, out_name)
        img.save(out_path)
        print('  saved', out_path)


if __name__ == '__main__':
    main()
