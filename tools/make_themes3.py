"""추가 테마 5종 (9~13) — 글자 자리(배너 제목 띠, 본문, 로고)는 비워 두고 가장자리만 꾸밈"""
import os, sys, math, random
sys.path.insert(0, os.path.dirname(__file__))
from make_themes import svg, band, W, H, OUT
from playwright.sync_api import sync_playwright

# ---------------------------------------------------------------- 9. 감람나무 (베이지 + 올리브 가지)
OLIVE, OLIVE_D, SAND = '#6b7a3a', '#4b5726', '#f7f2e6'
def branch(x, y, ang, length, scale=1.0, flip=1):
    """감람나무 가지: 곡선 줄기 + 잎사귀 (x,y에서 ang 방향으로)"""
    s = f'<g transform="translate({x},{y}) rotate({ang}) scale({scale},{scale * flip})">'
    s += f'<path d="M0 0 Q {length*.5} -40 {length} -10" fill="none" stroke="{OLIVE_D}" stroke-width="5" stroke-linecap="round"/>'
    for i in range(1, 9):
        t = i / 9; px = length * t; py = -40 * 4 * t * (1 - t) * .5 - 10 * t
        for side in (-1, 1):
            s += (f'<ellipse cx="{px + 18}" cy="{py + side * 16}" rx="30" ry="9" fill="{OLIVE}" opacity=".85" '
                  f'transform="rotate({side * 32} {px} {py})"/>')
    s += f'<circle cx="{length*.62}" cy="-2" r="9" fill="{OLIVE_D}"/><circle cx="{length*.8}" cy="8" r="8" fill="{OLIVE_D}"/>'
    return s + '</g>'
def t9(kind):
    defs = f'<radialGradient id="g" cx="50%" cy="40%" r="75%"><stop offset="0" stop-color="#fffdf7"/><stop offset="1" stop-color="{SAND}"/></radialGradient>'
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    if kind == 'cover':
        b += branch(40, 1040, -28, 520) + branch(1880, 40, 152, 520)
        b += f'<line x1="700" y1="718" x2="1220" y2="718" stroke="{OLIVE}" stroke-width="3"/>'
        b += f'<line x1="960" y1="205" x2="960" y2="330" stroke="{OLIVE_D}" stroke-width="5"/><line x1="918" y1="246" x2="1002" y2="246" stroke="{OLIVE_D}" stroke-width="5"/>'
    elif kind == 'banner':
        b += band(OLIVE_D, '#c9b27a')
        b += branch(-10, 1060, -18, 330, .8) + branch(1930, 1060, 198, 330, .8, -1)
    else:
        b += branch(-10, 1060, -18, 360, .85) + branch(1930, 20, 162, 300, .7, -1)
    return svg(b, defs)

# ---------------------------------------------------------------- 10. 말씀 (펼친 성경 + 버건디)
WINE, WINE_L, PAPER = '#6d1f2f', '#b0828a', '#fbf9f6'
def book(cx, cy, w, color, op):
    h = w * .32
    s = f'<g fill="none" stroke="{color}" stroke-width="3" opacity="{op}">'
    s += f'<path d="M{cx} {cy} C {cx - w*.25} {cy - h*.35}, {cx - w*.4} {cy - h*.3}, {cx - w*.5} {cy - h*.1} L {cx - w*.5} {cy + h*.6} C {cx - w*.4} {cy + h*.4}, {cx - w*.25} {cy + h*.45}, {cx} {cy + h*.75} Z"/>'
    s += f'<path d="M{cx} {cy} C {cx + w*.25} {cy - h*.35}, {cx + w*.4} {cy - h*.3}, {cx + w*.5} {cy - h*.1} L {cx + w*.5} {cy + h*.6} C {cx + w*.4} {cy + h*.4}, {cx + w*.25} {cy + h*.45}, {cx} {cy + h*.75} Z"/>'
    for k in range(1, 6):
        y = cy + h * .08 * k
        s += f'<path d="M{cx - w*.44} {y} C {cx - w*.3} {y - h*.2}, {cx - w*.15} {y - h*.15}, {cx - w*.05} {y + h*.02}"/>'
        s += f'<path d="M{cx + w*.44} {y} C {cx + w*.3} {y - h*.2}, {cx + w*.15} {y - h*.15}, {cx + w*.05} {y + h*.02}"/>'
    return s + '</g>'
def t10(kind):
    b = f'<rect width="{W}" height="{H}" fill="{PAPER}"/>'
    b += f'<rect x="0" y="{H-14}" width="{W}" height="14" fill="{WINE}"/>'
    if kind == 'cover':
        b += book(960, 140, 330, WINE, .9)
        b += f'<rect x="0" y="0" width="{W}" height="14" fill="{WINE}"/>'
        b += f'<line x1="640" y1="718" x2="1280" y2="718" stroke="{WINE_L}" stroke-width="2"/>'
        b += book(1700, 860, 420, WINE_L, .35)
    elif kind == 'banner':
        b += f'<rect x="0" y="22" width="{W}" height="136" fill="{WINE}"/><rect x="0" y="158" width="{W}" height="5" fill="#c8a75a"/>'
        b += book(1760, 960, 300, WINE_L, .4)
    else:
        b += f'<rect x="0" y="0" width="{W}" height="14" fill="{WINE}"/>'
        b += book(1760, 960, 300, WINE_L, .4)
    return svg(b)

# ---------------------------------------------------------------- 11. 저녁 노을 (복숭아 → 라벤더)
PLUM = '#4a2f5e'
def t11(kind):
    defs = ('<linearGradient id="g" x1="0" y1="0" x2="1" y2="1"><stop offset="0" stop-color="#fde9d9"/>'
            '<stop offset=".55" stop-color="#f6e6ee"/><stop offset="1" stop-color="#e3def3"/></linearGradient>'
            '<radialGradient id="sun" cx="50%" cy="50%" r="50%"><stop offset="0" stop-color="#ffd39b" stop-opacity=".9"/><stop offset="1" stop-color="#ffd39b" stop-opacity="0"/></radialGradient>')
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    hills = (f'<path d="M0 {H} V 960 C 300 900, 520 930, 700 985 S 1000 1060, 1100 1080 Z" fill="#b9a3cf" opacity=".55"/>'
             f'<path d="M1920 {H} V 900 C 1700 860, 1450 900, 1300 975 S 1180 1060, 1150 1080 Z" fill="#9c84b8" opacity=".6"/>')
    if kind == 'cover':
        b += f'<circle cx="1640" cy="250" r="380" fill="url(#sun)"/><circle cx="1640" cy="250" r="95" fill="#ffc98a" opacity=".75"/>'
        b += hills
        b += f'<line x1="680" y1="718" x2="1240" y2="718" stroke="{PLUM}" stroke-width="2" opacity=".6"/>'
    elif kind == 'banner':
        b += f'<circle cx="1800" cy="1000" r="300" fill="url(#sun)"/>' + hills
        b += band(PLUM, '#e7a77a')
    else:
        b += f'<circle cx="1820" cy="880" r="300" fill="url(#sun)"/><circle cx="1820" cy="880" r="62" fill="#ffc98a" opacity=".7"/>' + hills
    return svg(b, defs)

# ---------------------------------------------------------------- 12. 숲의 십자가 (초록 언덕 + 십자가)
FOREST, FOREST_L = '#2e5a3c', '#7fae86'
def tree(x, y, h, c):
    return f'<polygon points="{x},{y-h} {x+h*.32},{y} {x-h*.32},{y}" fill="{c}"/><rect x="{x-4}" y="{y}" width="8" height="{h*.12}" fill="{c}"/>'
def t12(kind):
    defs = '<linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#eef7f1"/><stop offset="1" stop-color="#fbfdf9"/></linearGradient>'
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    if kind == 'cover':
        b += f'<path d="M0 1080 V 860 C 300 800, 520 840, 700 900 S 1000 1000, 1060 1080 Z" fill="{FOREST_L}" opacity=".7"/>'
        b += f'<path d="M1920 1080 V 760 C 1700 700, 1500 760, 1380 860 S 1200 1040, 1160 1080 Z" fill="{FOREST}"/>'
        b += ''.join(tree(x, y, h, FOREST) for x, y, h in [(120, 870, 150), (230, 860, 110), (330, 880, 130)])
        b += f'<rect x="1752" y="590" width="16" height="200" fill="{FOREST}"/><rect x="1700" y="642" width="120" height="16" fill="{FOREST}"/>'
        b += f'<line x1="680" y1="718" x2="1240" y2="718" stroke="{FOREST}" stroke-width="2" opacity=".6"/>'
    elif kind == 'banner':
        b += band(FOREST, '#b9d3a5')
        b += f'<path d="M1920 1080 V 940 C 1780 900, 1640 930, 1560 1000 S 1480 1070, 1460 1080 Z" fill="{FOREST}"/>'
        b += ''.join(tree(x, y, h, FOREST_L) for x, y, h in [(70, 1060, 120), (160, 1065, 90)])
        b += f'<rect x="1774" y="820" width="10" height="130" fill="{FOREST}"/><rect x="1740" y="854" width="78" height="10" fill="{FOREST}"/>'
    else:
        b += f'<path d="M1920 1080 V 900 C 1760 860, 1610 900, 1520 980 S 1430 1070, 1410 1080 Z" fill="{FOREST}"/>'
        b += f'<rect x="1764" y="760" width="12" height="150" fill="{FOREST}"/><rect x="1724" y="798" width="92" height="12" fill="{FOREST}"/>'
        b += f'<rect x="0" y="0" width="20" height="{H}" fill="{FOREST}"/><rect x="20" y="0" width="6" height="{H}" fill="{FOREST_L}"/>'
    return svg(b, defs)

# ---------------------------------------------------------------- 13. 수채화 하늘 (파스텔 번짐)
INDIGO = '#2b3f7a'
def blobs(spots):
    return ''.join(f'<circle cx="{x}" cy="{y}" r="{r}" fill="{c}" opacity="{o}" filter="url(#blur)"/>' for x, y, r, c, o in spots)
def t13(kind):
    defs = '<filter id="blur" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="70"/></filter>'
    b = f'<rect width="{W}" height="{H}" fill="#fbfcff"/>'
    corners = [(80, 1020, 320, '#a9c8f0', .8), (330, 1080, 260, '#c9b5ec', .65), (1860, 60, 330, '#a9d6f0', .75), (1600, -40, 260, '#f3c6dc', .55),
               (1900, 1060, 240, '#c9b5ec', .55)]
    if kind == 'cover':
        b += blobs(corners + [(40, 120, 200, '#f6dcb8', .5)])
        b += f'<line x1="700" y1="718" x2="1220" y2="718" stroke="{INDIGO}" stroke-width="2" opacity=".5"/>'
    elif kind == 'banner':
        b += blobs(corners[:2] + corners[4:])
        b += band(INDIGO, '#9fb7e6')
    else:
        b += blobs(corners)
    return svg(b, defs)

THEMES3 = [('t9', '감람나무', t9, '4b5726'), ('t10', '말씀 (버건디)', t10, '6d1f2f'), ('t11', '저녁 노을', t11, '4a2f5e'),
           ('t12', '숲의 십자가', t12, '2e5a3c'), ('t13', '수채화 하늘', t13, '2b3f7a')]

if __name__ == '__main__':
    from PIL import Image
    with sync_playwright() as p:
        br = p.chromium.launch(); pg = br.new_page(viewport={'width': W, 'height': H})
        for key, name, fn, _ in THEMES3:
            for kind in ('cover', 'banner', 'plain'):
                pg.set_content('<html><body style="margin:0">' + fn(kind) + '</body></html>')
                pg.screenshot(path=f'{OUT}/{key}-{kind}.png')
                Image.open(f'{OUT}/{key}-{kind}.png').convert('RGB').save(f'{OUT}/{key}-{kind}.jpg', quality=88, optimize=True)
        br.close()
    print('done')
