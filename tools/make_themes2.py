"""추가 테마 3종 (1번 은혜의 빛 + 5번 모던 네이비 방향)"""
import os, sys
sys.path.insert(0, os.path.dirname(__file__))
from make_themes import svg, W, H, OUT
from playwright.sync_api import sync_playwright

NAVY, TEAL, GOLD = '#14365d', '#2f86b8', '#b8923a'

# ---------------------------------------------------------------- 6. 새벽빛 (금색 동심원 + 남색 도형)
def t6(kind):
    defs = '<linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fcf7ec"/><stop offset="1" stop-color="#f2f5f9"/></linearGradient>'
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    if kind == 'plain':
        b += f'<g fill="none" stroke="{GOLD}" stroke-width="3">' + ''.join(f'<circle cx="{W}" cy="{H}" r="{r}" opacity="{0.75 - i * .12}"/>' for i, r in enumerate(range(120, 420, 60))) + '</g>'
        b += f'<rect x="0" y="0" width="22" height="{H}" fill="{NAVY}"/><rect x="22" y="0" width="6" height="{H}" fill="{GOLD}"/>'
        return svg(b, defs)
    b += f'<g fill="none" stroke="{GOLD}" stroke-width="3">' + ''.join(f'<circle cx="{W}" cy="0" r="{r}" opacity="{0.8 - i * .1}"/>' for i, r in enumerate(range(160, 560, 70))) + '</g>'
    b += f'<circle cx="{W}" cy="0" r="110" fill="{GOLD}" opacity=".18"/>'
    if kind == 'cover':
        b += f'<circle cx="0" cy="{H}" r="330" fill="{NAVY}"/><circle cx="0" cy="{H}" r="390" fill="none" stroke="{TEAL}" stroke-width="10"/>'
        b += f'<rect x="660" y="712" width="600" height="3" fill="{GOLD}"/>'
        b += f'<line x1="960" y1="215" x2="960" y2="330" stroke="{NAVY}" stroke-width="5"/><line x1="922" y1="252" x2="998" y2="252" stroke="{NAVY}" stroke-width="5"/>'
    else:
        b += f'<rect x="0" y="22" width="{W}" height="136" fill="{NAVY}"/><rect x="0" y="158" width="{W}" height="7" fill="{GOLD}"/>'
        b += f'<circle cx="0" cy="{H}" r="170" fill="{NAVY}"/><circle cx="0" cy="{H}" r="215" fill="none" stroke="{TEAL}" stroke-width="8"/>'
    return svg(b, defs)

# ---------------------------------------------------------------- 7. 언약 (아이보리 + 금색 액자 + 남색 모서리)
def frame():
    s = f'<rect x="20" y="20" width="{W-40}" height="{H-40}" fill="none" stroke="{GOLD}" stroke-width="4"/>'
    s += f'<rect x="32" y="32" width="{W-64}" height="{H-64}" fill="none" stroke="{GOLD}" stroke-width="1.5"/>'
    for x, y, sx, sy in [(20, 20, 1, 1), (W - 20, 20, -1, 1), (20, H - 20, 1, -1), (W - 20, H - 20, -1, -1)]:
        s += f'<polygon points="{x},{y} {x+70*sx},{y} {x},{y+70*sy}" fill="{NAVY}"/>'
    return s
def diamond(cx, cy, r, fill):
    return f'<polygon points="{cx},{cy-r} {cx+r},{cy} {cx},{cy+r} {cx-r},{cy}" fill="{fill}"/>'
def t7(kind):
    b = f'<rect width="{W}" height="{H}" fill="#fbf8f1"/>' + frame()
    if kind == 'cover':
        b += f'<line x1="960" y1="200" x2="960" y2="330" stroke="{GOLD}" stroke-width="5"/><line x1="918" y1="242" x2="1002" y2="242" stroke="{GOLD}" stroke-width="5"/>'
        b += f'<line x1="620" y1="725" x2="930" y2="725" stroke="{GOLD}" stroke-width="2"/><line x1="990" y1="725" x2="1300" y2="725" stroke="{GOLD}" stroke-width="2"/>'
        b += diamond(960, 725, 12, NAVY) + diamond(940, 725, 5, GOLD) + diamond(980, 725, 5, GOLD)
    elif kind == 'banner':
        b += f'<rect x="32" y="32" width="{W-64}" height="124" fill="{NAVY}"/><rect x="32" y="156" width="{W-64}" height="4" fill="{GOLD}"/>'
        b += diamond(960, 158, 10, GOLD)
    else:
        b += f'<line x1="110" y1="80" x2="110" y2="1000" stroke="{GOLD}" stroke-width="2"/>' + diamond(110, 200, 9, NAVY)
    return svg(b)

# ---------------------------------------------------------------- 8. 생수의 강 (남색·하늘색 물결 + 금색 선)
def waves(top):
    # 가운데(로고 자리)는 깊게 내려가고 양옆은 높게 흐르는 물결
    s = f'<path d="M0 {top-60} C 420 {top-110}, 640 {top+175}, 960 {top+175} S 1500 {top-130}, 1920 {top-90} V1080 H0 Z" fill="{TEAL}" opacity=".25"/>'
    s += f'<path d="M0 {top} C 400 {top-50}, 660 {top+195}, 960 {top+195} S 1520 {top-60}, 1920 {top-30} V1080 H0 Z" fill="{TEAL}"/>'
    s += f'<path d="M0 {top+45} C 420 {top}, 680 {top+225}, 960 {top+225} S 1540 {top-10}, 1920 {top+20} V1080 H0 Z" fill="{NAVY}"/>'
    s += f'<path d="M0 {top+30} C 410 {top-18}, 670 {top+212}, 960 {top+212} S 1530 {top-32}, 1920 {top}" fill="none" stroke="{GOLD}" stroke-width="3"/>'
    return s
def t8(kind):
    defs = '<radialGradient id="g" cx="15%" cy="0%" r="110%"><stop offset="0" stop-color="#ffffff"/><stop offset="1" stop-color="#eef4f8"/></radialGradient>'
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    if kind == 'cover':
        b += waves(900)
        b += f'<circle cx="160" cy="150" r="230" fill="{TEAL}" opacity=".07"/><circle cx="1780" cy="220" r="140" fill="{GOLD}" opacity=".10"/>'
        b += f'<line x1="960" y1="215" x2="960" y2="330" stroke="{NAVY}" stroke-width="5"/><line x1="922" y1="252" x2="998" y2="252" stroke="{NAVY}" stroke-width="5"/>'
    elif kind == 'banner':
        b += waves(935)
        b += f'<path d="M0 22 H{W} V150 C 1500 185, 420 120, 0 165 Z" fill="{NAVY}"/>'
        b += f'<path d="M0 165 C 420 120, 1500 185, {W} 150" fill="none" stroke="{GOLD}" stroke-width="4"/>'
    else:
        b += waves(985)
    return svg(b, defs)

THEMES2 = [('t6', '새벽빛', t6, '14365d'), ('t7', '언약 (금색 액자)', t7, '14365d'), ('t8', '생수의 강', t8, '14365d')]

if __name__ == '__main__':
    from PIL import Image
    with sync_playwright() as p:
        br = p.chromium.launch(); pg = br.new_page(viewport={'width': W, 'height': H})
        for key, name, fn, _ in THEMES2:
            for kind in ('cover', 'banner', 'plain'):
                pg.set_content('<html><body style="margin:0">' + fn(kind) + '</body></html>')
                pg.screenshot(path=f'{OUT}/{key}-{kind}.png')
                Image.open(f'{OUT}/{key}-{kind}.png').convert('RGB').save(f'{OUT}/{key}-{kind}.jpg', quality=88, optimize=True)
        br.close()
    print('done')
