"""5가지 교회 광고 배경 테마 (표지 / 제목형 / 일반) — SVG로 그려 1920x1080 JPG로 저장"""
import math, random, os
from playwright.sync_api import sync_playwright

W, H = 1920, 1080
OUT = '/home/claude/work/themes/out'
os.makedirs(OUT, exist_ok=True)

# 원본 PPT 글자 위치(px): 배너 제목 y 39~141, 본문 y 185~890, 로고 x 763~1121 y 901~999, 일반 본문 x 181~
def svg(body, defs=''):
    return f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}"><defs>{defs}</defs>{body}</svg>'

def band(color, accent, y0=22, y1=158, slant=60, accent_h=6):
    """배너 제목 띠 (원본처럼 양 끝이 비스듬한 띠)"""
    return (f'<polygon points="{150},{y0} {W-150},{y0} {W-150-slant},{y1} {150+slant},{y1}" fill="{color}"/>'
            f'<polygon points="{150+slant},{y1} {W-150-slant},{y1} {W-150-slant-4},{y1+accent_h} {150+slant+4},{y1+accent_h}" fill="{accent}"/>')

# ---------------------------------------------------------------- 1. 은혜의 빛
def t1(kind):
    defs = ('<radialGradient id="g" cx="88%" cy="0%" r="120%"><stop offset="0" stop-color="#fffdf6"/>'
            '<stop offset=".55" stop-color="#fbf3e2"/><stop offset="1" stop-color="#efe0c2"/></radialGradient>'
            '<linearGradient id="ray" x1="1" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fff" stop-opacity=".75"/><stop offset="1" stop-color="#fff" stop-opacity="0"/></linearGradient>')
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    for a in [100, 112, 125, 140, 158]:   # 오른쪽 위에서 내리는 빛줄기
        r = math.radians(a); r2 = math.radians(a + 4)
        b += f'<polygon points="{W},0 {W+2600*math.cos(r):.0f},{2600*math.sin(r):.0f} {W+2600*math.cos(r2):.0f},{2600*math.sin(r2):.0f}" fill="url(#ray)" opacity=".55"/>'
    gold = '#b8923a'
    if kind == 'cover':
        b += f'<line x1="960" y1="190" x2="960" y2="330" stroke="{gold}" stroke-width="5"/><line x1="910" y1="235" x2="1010" y2="235" stroke="{gold}" stroke-width="5"/>'
        b += f'<line x1="760" y1="720" x2="1160" y2="720" stroke="{gold}" stroke-width="2"/>'
    elif kind == 'banner':
        b += band('#1f3352', gold)
    else:
        b += f'<line x1="95" y1="70" x2="95" y2="1010" stroke="{gold}" stroke-width="3" opacity=".7"/>'
        b += f'<line x1="60" y1="190" x2="130" y2="190" stroke="{gold}" stroke-width="3" opacity=".7"/>'
    b += f'<rect y="{H-14}" width="{W}" height="14" fill="{gold}" opacity=".85"/>'
    return svg(b, defs)

# ---------------------------------------------------------------- 2. 스테인드글라스
JEWEL = ['#7b1e3a', '#1e4e8c', '#c9a227', '#2e6b4f', '#5b2a86', '#2f86b8', '#b5532c', '#e3c873']
def glass(x0, w, seed):
    rnd = random.Random(seed); cols, rows = 3, 14
    cw, ch = w / cols, H / rows
    pts = [[(x0 + c * cw + (rnd.uniform(-.25, .25) * cw if 0 < c < cols else 0),
             r * ch + (rnd.uniform(-.25, .25) * ch if 0 < r < rows else 0)) for c in range(cols + 1)] for r in range(rows + 1)]
    s = ''
    for r in range(rows):
        for c in range(cols):
            a, b_, cc, d = pts[r][c], pts[r][c + 1], pts[r + 1][c + 1], pts[r + 1][c]
            for tri in ([a, b_, cc], [a, cc, d]) if rnd.random() < .5 else ([a, b_, d], [b_, cc, d]):
                col = rnd.choice(JEWEL)
                s += '<polygon points="' + ' '.join(f'{x:.0f},{y:.0f}' for x, y in tri) + f'" fill="{col}" fill-opacity=".85" stroke="#2a2a2a" stroke-width="5" stroke-linejoin="round"/>'
    return s + f'<rect x="{x0}" y="0" width="{w}" height="{H}" fill="none" stroke="#2a2a2a" stroke-width="8"/>'
def t2(kind):
    defs = '<linearGradient id="g" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#fdfcf9"/><stop offset="1" stop-color="#f3efe6"/></linearGradient>'
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    if kind == 'cover':
        b += glass(0, 150, 1) + glass(W - 150, 150, 2)
        b += '<path d="M860 330 V250 A100 100 0 0 1 1060 250 V330" fill="none" stroke="#c9a227" stroke-width="4"/>'
        b += '<line x1="960" y1="180" x2="960" y2="300" stroke="#7b1e3a" stroke-width="6"/><line x1="925" y1="215" x2="995" y2="215" stroke="#7b1e3a" stroke-width="6"/>'
    elif kind == 'banner':
        b += band('#7b1e3a', '#c9a227')
    else:
        b += glass(0, 140, 3)
    return svg(b, defs)

# ---------------------------------------------------------------- 3. 푸른 초장 (시편 23)
def t3(kind):
    defs = ('<linearGradient id="sky" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#d7eefa"/><stop offset=".6" stop-color="#f7fcff"/><stop offset="1" stop-color="#ffffff"/></linearGradient>')
    b = f'<rect width="{W}" height="{H}" fill="url(#sky)"/>'
    for cx, cy, s in [(1500, 150, 1.0), (380, 110, .7), (1150, 260, .55)]:  # 구름
        b += f'<g fill="#fff" opacity=".9" transform="translate({cx},{cy}) scale({s})"><ellipse cx="0" cy="0" rx="120" ry="45"/><ellipse cx="-80" cy="15" rx="80" ry="35"/><ellipse cx="85" cy="18" rx="90" ry="32"/><ellipse cx="10" cy="-30" rx="70" ry="40"/></g>'
    top = 930 if kind != 'plain' else 960
    b += f'<path d="M0 {top} C 400 {top-90}, 800 {top+40}, 1200 {top-30} S 1750 {top-110}, 1920 {top-40} V1080 H0 Z" fill="#cfe8c1"/>'
    b += f'<path d="M0 {top+60} C 500 {top-10}, 900 {top+90}, 1400 {top+20} S 1800 {top+10}, 1920 {top+50} V1080 H0 Z" fill="#a9d396"/>'
    b += f'<path d="M0 {top+110} C 600 {top+60}, 1100 {top+140}, 1920 {top+80} V1080 H0 Z" fill="#7fb86c"/>'
    if kind == 'cover':
        b += f'<g transform="translate(1560,{top-120})"><rect x="-5" y="0" width="10" height="95" fill="#5b7f4a"/><rect x="-28" y="22" width="56" height="9" fill="#5b7f4a"/></g>'
        b += '<path d="M1700 400 l18 -12 l18 12 M1745 380 l14 -10 l14 10" fill="none" stroke="#6b8aa0" stroke-width="3"/>'
    elif kind == 'banner':
        b += band('#2f6b3f', '#a9d396')
    return svg(b, defs)

# ---------------------------------------------------------------- 4. 성탄 · 대림절
def star(cx, cy, r, fill, op=1):
    pts = []
    for i in range(10):
        a = -math.pi / 2 + i * math.pi / 5; rr = r if i % 2 == 0 else r * .42
        pts.append(f'{cx + rr * math.cos(a):.1f},{cy + rr * math.sin(a):.1f}')
    return f'<polygon points="{" ".join(pts)}" fill="{fill}" opacity="{op}"/>'
def t4(kind):
    defs = ('<radialGradient id="g" cx="50%" cy="0%" r="110%"><stop offset="0" stop-color="#fffdf8"/><stop offset="1" stop-color="#f4ece0"/></radialGradient>'
            '<radialGradient id="glow"><stop offset="0" stop-color="#f6d98b" stop-opacity=".9"/><stop offset="1" stop-color="#f6d98b" stop-opacity="0"/></radialGradient>')
    b = f'<rect width="{W}" height="{H}" fill="url(#g)"/>'
    rnd = random.Random(7)
    for _ in range(38):   # 흩어진 작은 별
        x, y = rnd.uniform(0, W), rnd.uniform(0, 330 if kind != 'plain' else 1000)
        if kind == 'plain' and x > 250 and y > 60: continue
        b += star(x, y, rnd.uniform(5, 12), '#c9a227', rnd.uniform(.35, .8))
    green = '#1f5a3a'
    b += f'<path d="M0 1040 Q 240 1000 480 1040 T 960 1040 T 1440 1040 T 1920 1040 V1080 H0 Z" fill="{green}"/>'
    for i in range(16):
        b += f'<circle cx="{60 + i * 120}" cy="1030" r="7" fill="{"#b3202b" if i % 2 else "#c9a227"}"/>'
    if kind == 'cover':
        b += '<circle cx="960" cy="230" r="150" fill="url(#glow)"/>' + star(960, 230, 70, '#c9a227')
    elif kind == 'banner':
        b += band('#8b1c24', '#c9a227')
        b += star(1810, 90, 26, '#c9a227')
    else:
        b += '<circle cx="1790" cy="925" r="95" fill="url(#glow)"/>' + star(1790, 925, 42, '#c9a227')
    return svg(b, defs)

# ---------------------------------------------------------------- 5. 모던 네이비 (언약)
def t5(kind):
    navy, teal, light = '#14365d', '#2f86b8', '#f6f8fb'
    b = f'<rect width="{W}" height="{H}" fill="{light}"/>'
    b += f'<g stroke="{teal}" stroke-width="2" opacity=".35">' + ''.join(f'<line x1="{1500 + i * 40}" y1="0" x2="{1920}" y2="{420 - i * 40}"/>' for i in range(11)) + '</g>'
    if kind == 'cover':
        b += f'<polygon points="0,1080 0,640 520,1080" fill="{navy}"/><polygon points="0,1080 0,820 300,1080" fill="{teal}"/>'
        b += f'<polygon points="1920,0 1920,300 1580,0" fill="{navy}" opacity=".9"/>'
        b += f'<rect x="610" y="712" width="700" height="4" fill="{teal}"/>'
        b += f'<g fill="none" stroke="{navy}" stroke-width="5" opacity=".85"><rect x="944" y="215" width="32" height="120"/><rect x="915" y="246" width="90" height="30"/></g>'
    elif kind == 'banner':
        b += f'<rect x="0" y="22" width="{W}" height="136" fill="{navy}"/><rect x="0" y="158" width="{W}" height="8" fill="{teal}"/>'
        b += f'<polygon points="0,1080 0,900 260,1080" fill="{navy}"/><polygon points="0,1080 0,980 150,1080" fill="{teal}"/>'
    else:
        b += f'<rect x="0" y="0" width="26" height="{H}" fill="{navy}"/><rect x="26" y="0" width="8" height="{H}" fill="{teal}"/>'
        b += f'<polygon points="1920,1080 1920,860 1640,1080" fill="{navy}"/><polygon points="1920,1080 1920,960 1790,1080" fill="{teal}"/>'
    return svg(b)

THEMES = [
    ('t1', '은혜의 빛', t1, '1f3352'),
    ('t2', '스테인드글라스', t2, '7b1e3a'),
    ('t3', '푸른 초장', t3, '2f6b3f'),
    ('t4', '성탄 · 대림절', t4, '8b1c24'),
    ('t5', '모던 네이비', t5, '14365d'),
]

if __name__ == '__main__':
    with sync_playwright() as p:
        b = p.chromium.launch(); pg = b.new_page(viewport={'width': W, 'height': H})
        for key, name, fn, _ in THEMES:
            for kind in ('cover', 'banner', 'plain'):
                pg.set_content('<html><body style="margin:0">' + fn(kind) + '</body></html>')
                pg.screenshot(path=f'{OUT}/{key}-{kind}.png')
        b.close()
    from PIL import Image
    for f in os.listdir(OUT):
        if f.endswith('.png'):
            Image.open(f'{OUT}/{f}').convert('RGB').save(f'{OUT}/{f[:-4]}.jpg', quality=88, optimize=True)
    print('done', sorted(os.listdir(OUT)))
