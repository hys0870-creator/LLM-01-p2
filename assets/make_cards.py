# README 그림(SVG) 만들기 — 프로젝트를 바꾸면 아래 내용을 고치고 `python assets/make_cards.py` 실행
# 색: 모눈종이 오프화이트 · 잉크 블랙 · 와인 레드 · 더스티 블루 · 크림
# 모양: 모눈 배경, 흐릿한 꽃 모양, 겹쳐 쌓인 폴더 탭
import os, math
D = os.path.dirname(os.path.abspath(__file__))
FONT = "'Pretendard','IBM Plex Sans KR','Noto Sans KR','Apple SD Gothic Neo','Malgun Gothic',sans-serif"
PAPER, GRID, INK, SUB = "#F4F2EE", "#E4DFD8", "#151515", "#5E5A55"
WINE, BLUE, CREAM, BLUE_D = "#7C1C22", "#A9C3DA", "#ECE7DF", "#4F7593"

def esc(s): return s.replace("&", "&amp;").replace("<", "&lt;")
def save(name, s): open(os.path.join(D, name), "w", encoding="utf-8").write(s)
def tw(t, size): return int(len(t) * size * 0.95)

def defs(uid):
    return (f'<defs><pattern id="g{uid}" width="22" height="22" patternUnits="userSpaceOnUse">'
            f'<path d="M22 0H0V22" fill="none" stroke="{GRID}" stroke-width="1"/></pattern>'
            f'<filter id="b{uid}" x="-50%" y="-50%" width="200%" height="200%"><feGaussianBlur stdDeviation="14"/></filter></defs>')

MOTION = '''<style>
.up{animation:up .8s cubic-bezier(.2,.8,.2,1) both}
.d1{animation-delay:.25s}.d2{animation-delay:.5s}.d3{animation-delay:.75s}.d4{animation-delay:1s}
.fade{animation:fade 1s ease-out both}

.draw{stroke-dasharray:1;stroke-dashoffset:1;animation:draw .7s ease-out forwards}
.slide{animation:slide .9s cubic-bezier(.2,.8,.2,1) both}
.pop{animation:pop .6s cubic-bezier(.3,1.4,.5,1) both;transform-box:fill-box;transform-origin:center}
.spin{animation:spin 40s linear infinite;transform-box:fill-box;transform-origin:center}
.breathe{animation:breathe 7s ease-in-out infinite;transform-box:fill-box;transform-origin:center}
@keyframes up{from{transform:translateY(70px);opacity:0}to{transform:none;opacity:1}}
@keyframes fade{from{opacity:0}to{opacity:1}}
@keyframes slide{from{transform:translateX(-24px);opacity:0}to{transform:none;opacity:1}}
@keyframes pop{from{transform:scale(.85);opacity:0}to{transform:none;opacity:1}}
@keyframes draw{to{stroke-dashoffset:0}}
@keyframes spin{to{transform:rotate(360deg)}}
@keyframes breathe{0%,100%{transform:scale(1)}50%{transform:scale(1.08)}}
@media (prefers-reduced-motion:reduce){*{animation:none!important}.draw{stroke-dashoffset:0}}
</style>'''

def flower(cx, cy, r, col, uid, op=0.9, petals=6):
    # 꽃잎 여러 개를 겹친 뒤 흐리게 — 흐릿한 꽃 장식
    ps = []
    for i in range(petals):
        a = math.pi * 2 * i / petals
        px, py = cx + math.cos(a) * r * 0.55, cy + math.sin(a) * r * 0.55
        ps.append(f'<ellipse cx="{px:.1f}" cy="{py:.1f}" rx="{r * 0.42:.1f}" ry="{r * 0.30:.1f}" transform="rotate({math.degrees(a):.1f} {px:.1f} {py:.1f})"/>')
    return f'<g class="breathe"><g class="spin"><g fill="{col}" fill-opacity="{op}" filter="url(#b{uid})"><circle cx="{cx}" cy="{cy}" r="{r * 0.35:.1f}"/>{"".join(ps)}</g></g></g>'

def folder(x, y, w, h, tabw, col, label, fg, size=17):
    # 왼쪽 위에 탭이 달린 폴더 모양
    t = 34
    path = (f'M{x} {y + 12} Q{x} {y} {x + 12} {y} H{x + tabw - 14} Q{x + tabw} {y} {x + tabw + 8} {y + 12} L{x + tabw + 18} {y + t - 4} '
            f'H{x + w - 12} Q{x + w} {y + t - 4} {x + w} {y + t + 8} V{y + h} H{x} Z')
    return (f'<path d="{path}" fill="{col}"/>'
            f'<text x="{x + 20}" y="{y + 24}" fill="{fg}" font-size="{size}" font-weight="700">{esc(label)}</text>')

def header():
    W, H = 1200, 320
    s = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">', MOTION, defs("h"),
         f'<clipPath id="ch"><rect width="{W}" height="{H}" rx="18"/></clipPath><g clip-path="url(#ch)" font-family="{FONT}">',
         f'<rect width="{W}" height="{H}" fill="{PAPER}"/><rect width="{W}" height="{H}" fill="url(#gh)"/>',
         flower(1150, 20, 130, WINE, "h", 0.55), flower(40, 300, 90, BLUE, "h", 0.75),
         f'<g class="slide"><text x="70" y="88" fill="{INK}" font-size="20" font-weight="500">영업 현장의 반복 업무를</text>',
         f'<text x="66" y="160" fill="{INK}" font-size="64" font-weight="900" letter-spacing="-2">윤현수</text></g>',
         f'<g class="slide d1"><text x="70" y="208" fill="{INK}" font-size="20" font-weight="500">거래처의 말과 자료를 <tspan font-weight="800" text-decoration="underline">빠르게 읽고</tspan>, 다음 할 일로 바꿉니다</text></g>',
         f'<text class="fade d3" x="70" y="262" fill="{WINE}" font-size="14" font-weight="800" letter-spacing="3">B2B SALES · AI WORK AUTOMATION</text>']
    # 오른쪽: 메일·엑셀·미팅 → AI → 할 일·견적·일정 → 모두 담당자가 확인 (선이 그어지며 차례로 나타남)
    g = ['<g font-size="16" font-weight="700" text-anchor="middle">']
    ins, outs = ["메일", "엑셀·워드", "미팅 녹음"], ["할 일", "견적 계산", "일정"]
    for i, t in enumerate(ins):
        y = 62 + i * 70
        g.append(f'<g class="pop d1"><rect x="578" y="{y}" width="120" height="42" rx="21" fill="#FFFFFF" stroke="{INK}" stroke-width="2"/><text x="638" y="{y + 27}" fill="{INK}">{t}</text></g>')
        g.append(f'<path class="draw d2" pathLength="1" d="M698 {y + 21} C 736 {y + 21}, 736 152, 774 152" stroke="{INK}" stroke-opacity="0.45" stroke-width="2" fill="none"/>')
    g.append(f'<g class="pop d2"><circle cx="818" cy="152" r="44" fill="{WINE}"/><circle cx="818" cy="152" r="56" fill="none" stroke="{WINE}" stroke-opacity="0.3" stroke-width="2"/>'
             f'<text x="818" y="160" fill="#FFFFFF" font-size="24" font-weight="900">AI</text></g>')
    for i, t in enumerate(outs):
        y = 62 + i * 70
        g.append(f'<path class="draw d3" pathLength="1" d="M862 152 C 896 152, 896 {y + 21}, 930 {y + 21}" stroke="{WINE}" stroke-opacity="0.55" stroke-width="2" fill="none"/>')
        g.append(f'<g class="pop d3"><rect x="930" y="{y}" width="116" height="42" rx="21" fill="{BLUE}"/><text x="988" y="{y + 27}" fill="{INK}">{t}</text></g>')
        g.append(f'<path class="draw d4" pathLength="1" d="M1046 {y + 21} C 1068 {y + 21}, 1068 152, 1090 152" stroke="{INK}" stroke-opacity="0.55" stroke-width="2" fill="none"/>')
    g.append(f'<g class="pop d4"><rect x="1090" y="110" width="88" height="84" rx="10" fill="{INK}"/>'
             f'<text x="1134" y="146" fill="{CREAM}" font-size="16">담당자</text><text x="1134" y="170" fill="{CREAM}" font-size="16">확인</text></g>')
    g.append('</g>')
    s += g
    s.append(flow(ins, outs))
    s.append('</g></svg>')
    save("header.svg", "".join(s))

# 빛 흐름: 입력 3곳 → AI(맥박) → 결과 3곳(반짝) → 담당자 확인(빛남), 3.8초마다 반복
CYCLE, START = 3.8, 1.7
FLOW_CSS = f'''<style>
.cm{{stroke-dasharray:.26 2;stroke-dashoffset:.26;opacity:0;animation:{CYCLE}s linear {START}s infinite both}}
.s1{{animation-name:s1}}.s2{{animation-name:s2}}.s3{{animation-name:s3}}
@keyframes s1{{0%{{stroke-dashoffset:.26;opacity:0;animation-timing-function:cubic-bezier(.45,0,.55,1)}}3%{{opacity:1}}27%{{opacity:1}}30%,100%{{stroke-dashoffset:-1;opacity:0}}}}
@keyframes s2{{0%,33%{{stroke-dashoffset:.26;opacity:0;animation-timing-function:cubic-bezier(.45,0,.55,1)}}36%{{opacity:1}}55%{{opacity:1}}58%,100%{{stroke-dashoffset:-1;opacity:0}}}}
@keyframes s3{{0%,61%{{stroke-dashoffset:.26;opacity:0;animation-timing-function:cubic-bezier(.45,0,.55,1)}}64%{{opacity:1}}79%{{opacity:1}}82%,100%{{stroke-dashoffset:-1;opacity:0}}}}
.pl{{opacity:0;transform-box:fill-box;transform-origin:center;animation:{CYCLE}s ease-out {START}s infinite both}}
.p1{{animation-name:p1}}.p2{{animation-name:p2}}.p3{{animation-name:p3}}.p4{{animation-name:p4}}
@keyframes p1{{0%,27%{{opacity:0;transform:scale(1)}}31%{{opacity:.75;transform:scale(1)}}50%,100%{{opacity:0;transform:scale(1.55)}}}}
@keyframes p2{{0%,55%{{opacity:0}}59%{{opacity:1}}72%,100%{{opacity:0}}}}
@keyframes p3{{0%,79%{{opacity:0;transform:scale(1)}}83%{{opacity:.85;transform:scale(1)}}100%{{opacity:0;transform:scale(1.18)}}}}
@keyframes p4{{0%,80%{{opacity:0;transform:scale(1)}}84%{{opacity:.9;transform:scale(1.02)}}100%{{opacity:0;transform:scale(1.4)}}}}
.core{{opacity:0;animation:{CYCLE}s ease-out {START}s infinite both}}
.c1{{animation-name:c1}}
@keyframes c1{{0%,28%{{opacity:0}}32%{{opacity:.18}}45%,100%{{opacity:0}}}}
@media (prefers-reduced-motion:reduce){{.cm,.pl,.core{{animation:none!important;opacity:0}}}}
</style>'''

def flow(ins, outs):
    def comet(d, stage, halo, edge=None):
        if edge:  # 흰 빛: 검은 테두리를 두르고 그 안을 흰색으로
            return (f'<path class="cm {stage}" pathLength="1" d="{d}" stroke="{halo}" stroke-width="10" stroke-linecap="round" fill="none" filter="url(#glow)"/>'
                    f'<path class="cm {stage}" pathLength="1" d="{d}" stroke="{edge}" stroke-width="6" stroke-linecap="round" fill="none"/>'
                    f'<path class="cm {stage}" pathLength="1" d="{d}" stroke="#FFFFFF" stroke-width="3.4" stroke-linecap="round" fill="none"/>')
        # 색 번짐(halo) 위에 흰 심지(core) — 선을 따라 빛 한 줄기가 지나감
        return (f'<path class="cm {stage}" pathLength="1" d="{d}" stroke="{halo}" stroke-width="9" stroke-linecap="round" fill="none" filter="url(#glow)"/>'
                f'<path class="cm {stage}" pathLength="1" d="{d}" stroke="#FFFFFF" stroke-width="2.6" stroke-linecap="round" fill="none"/>')
    f = [FLOW_CSS, '<defs><filter id="glow" filterUnits="userSpaceOnUse" x="0" y="0" width="1200" height="320"><feGaussianBlur stdDeviation="3.2"/></filter></defs>']
    for i in range(len(ins)):
        y = 62 + i * 70
        f.append(comet(f"M698 {y + 21} C 736 {y + 21}, 736 152, 774 152", "s1", "#FFFFFF", INK))
    # AI: 물결처럼 퍼지는 고리 + 안쪽이 잠깐 밝아짐
    f.append(f'<circle class="pl p1" cx="818" cy="152" r="50" fill="none" stroke="{WINE}" stroke-width="3"/>')
    f.append(f'<circle class="core c1" cx="818" cy="152" r="44" fill="#FFFFFF"/>')
    for i in range(len(outs)):
        y = 62 + i * 70
        f.append(comet(f"M862 152 C 896 152, 896 {y + 21}, 930 {y + 21}", "s2", WINE))
        f.append(f'<rect class="pl p2" x="928" y="{y - 2}" width="120" height="46" rx="23" fill="none" stroke="#FFFFFF" stroke-width="3" filter="url(#glow)"/>')
        f.append(f'<rect class="pl p2" x="930" y="{y}" width="116" height="42" rx="21" fill="none" stroke="{BLUE_D}" stroke-width="1.5"/>')
        f.append(comet(f"M1046 {y + 21} C 1068 {y + 21}, 1068 152, 1090 152", "s3", BLUE_D))
    # 담당자 확인: 테두리가 빛나며 퍼짐
    f.append(f'<rect class="pl p3" x="1085" y="105" width="98" height="94" rx="14" fill="none" stroke="{INK}" stroke-width="7" filter="url(#glow)"/>')
    f.append(f'<rect class="pl p4" x="1086" y="106" width="96" height="92" rx="13" fill="none" stroke="{INK}" stroke-width="2"/>')
    return "".join(f)

def featured():
    # 왼쪽: 무엇을 하는 앱인지 / 오른쪽: 자동화한 일 5가지 (입력 → 결과)
    W, H = 1200, 340
    s = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">', MOTION, defs("f"),
         f'<clipPath id="cf"><rect width="{W}" height="{H}" rx="16"/></clipPath><g clip-path="url(#cf)" font-family="{FONT}">',
         f'<rect width="{W}" height="{H}" fill="{PAPER}"/><rect width="{W}" height="{H}" fill="url(#gf)"/>',
         flower(40, 330, 100, BLUE, "f", 0.5),
         folder(24, 22, 560, 300, 230, INK, "대표 프로젝트 · AI 에이전트 앱", CREAM, 15),
         f'<text x="56" y="118" fill="#FFFFFF" font-size="36" font-weight="900" letter-spacing="-1">반복 업무 자동화 에이전트</text>',
         f'<text x="56" y="164" fill="#E9E4DC" font-size="18">영업 담당자가 매일 손으로 하던</text>',
         f'<text x="56" y="192" fill="#E9E4DC" font-size="18"><tspan font-weight="800">읽고 정리하는 일</tspan>을 AI가 대신합니다</text>',
         f'<rect x="56" y="232" width="8" height="8" fill="{WINE}"/><text x="76" y="242" fill="#CFC9C1" font-size="16">사람은 확인 · 발송 · 승인만</text>',
         f'<text x="56" y="284" fill="#8D877F" font-size="14">Claude · Gmail · Google 캘린더 · Fireflies · Notion</text>',
         f'<text x="612" y="48" fill="{WINE}" font-size="14" font-weight="800" letter-spacing="2">자동화한 일</text>']
    rows = [("메일", "긴급한 것부터 한 줄 요약"), ("엑셀·워드 첨부", "계산·대조해서 견적 작성"), ("미팅 녹음·회의록", "할 일·거래처 메모로 정리"),
            ("메일 속 확정 미팅", "달력에 자동 등록"), ("거래처별 할인", "품목 단가 자동 계산")]
    for i, (a, b) in enumerate(rows):
        y = 62 + i * 54
        s.append(f'<g class="slide d{min(i + 1, 4)}"><rect x="612" y="{y}" width="564" height="44" rx="8" fill="#FFFFFF" stroke="{GRID}" stroke-width="2"/>'
                 f'<text x="632" y="{y + 28}" fill="{INK}" font-size="17" font-weight="800">{esc(a)}</text>'
                 f'<text x="808" y="{y + 28}" fill="{WINE}" font-size="17" font-weight="800">→</text>'
                 f'<text x="836" y="{y + 28}" fill="{INK}" font-size="17">{esc(b)}</text></g>')
    s.append('</g></svg>')
    save("card-automation.svg", "".join(s))

CARDS = [  # 파일, 탭 글자, 제목, 소개(최대 3줄), 탭 색, 탭 글자색
    ("card-borntowin", "B2B 제안서", "본투윈 × 무신사 팝업 제안서",
     ["본투윈의 무신사 성수 팝업 입점을 제안한 B2B 제안서.", "공식몰 리뷰로 고객 근거를 세우고,", "바이어 입장에서 다시 검토하며 다듬었습니다."], WINE, CREAM),
    ("card-zeroid", "B2B 제안서", "제로이드 × 무신사 뷰티",
     ["뷰티 브랜드 제로이드의 무신사 뷰티 입점 제안서.", "바이어가 할 만한 반론을 먼저 짚고,", "그 답을 제안서 안에 담았습니다."], BLUE, INK),
    ("card-contentteam", "에이전트 팀 설계", "콘텐츠 에이전트 팀",
     ["콘텐츠 제작을 리서치·기획·제작 팀으로 나눈", "에이전트 조직을 설계했습니다.", "사람이 결재할 지점을 정해 두었습니다."], INK, CREAM),
    ("card-blog", "콘텐츠 자동화", "네이버 블로그 에이전트 팀",
     ["메모 한 장을 블로그 글 한 편으로 만드는", "리서치 → 작성 → 이미지 → 조립 흐름을", "설계하고 실제 글로 시험했습니다."], WINE, CREAM),
    ("card-reels", "숏폼 콘텐츠", "잡지식 릴스",
     ["40초 안에 '왜?' 하나를 푸는 세로 영상 시리즈.", "주제부터 대본·장면·자막까지", "제작시트로 정리해 영상을 만들었습니다."], BLUE, INK),
    ("card-ott", "추천 에이전트", "OTT추천 에이전트 · 밥이식기전에",
     ["구독 중인 OTT에서 오늘 볼 3편을 골라 주는 앱.", "작품 500편 정보를 출처와 함께 확인해 넣고,", "두 번의 사용 테스트로 추천 규칙을 고쳤습니다."], BLUE, INK),
    ("card-sofapad", "카드뉴스", "무드온룸 소파패드 카드뉴스",
     ["레이스 퀼팅 소파패드를 소개하는 인스타그램 카드뉴스 6장.", "상세페이지에서 사실만 골라 문구를 쓰고,", "사진 중심 감성 톤으로 캔바용 파일까지 만들었습니다."], WINE, CREAM),
]

def card(c, k):
    fn, tab, title, lines, col, fg = c
    W, H = 600, 250
    uid = f"c{k}"
    s = [f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" viewBox="0 0 {W} {H}">', defs(uid),
         f'<clipPath id="k{uid}"><rect width="{W}" height="{H}" rx="14"/></clipPath><g clip-path="url(#k{uid})" font-family="{FONT}">',
         f'<rect width="{W}" height="{H}" fill="{PAPER}"/><rect width="{W}" height="{H}" fill="url(#g{uid})"/>',
         f'<rect x="1" y="1" width="{W - 2}" height="{H - 2}" rx="14" fill="none" stroke="{GRID}" stroke-width="2"/>',
         folder(20, 20, 560, 60, tw(tab, 15) + 40, col, tab, fg, 15),
         f'<text x="40" y="126" fill="{INK}" font-size="27" font-weight="900" letter-spacing="-0.5">{esc(title)}</text>',
         f'<rect x="40" y="142" width="36" height="3" fill="{WINE}"/>']
    for i, l in enumerate(lines):
        s.append(f'<text x="40" y="{176 + i * 26}" fill="{SUB}" font-size="16.5">{esc(l)}</text>')
    s.append('</g></svg>')
    save(fn + ".svg", "".join(s))

header(); featured()
for k, c in enumerate(CARDS): card(c, k)
for old in ["stats.svg", "more-projects.svg"]:
    p = os.path.join(D, old)
    if os.path.exists(p): os.remove(p)
print("ok")
