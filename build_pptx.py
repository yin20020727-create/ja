#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
한국어교육실습 교수·학습 지도안 연구 — 18 슬라이드 PPT 생성 스크립트
파이썬 표준 라이브러리만 사용하여 OOXML(.pptx)을 직접 생성합니다.
스타일: 연한 파랑 + 흰색 + 진한 회색, Noto Sans KR.
"""

import os
import zipfile
from xml.sax.saxutils import escape

# ---------------------------------------------------------------------------
# 색상 / 폰트
# ---------------------------------------------------------------------------
LIGHT_BLUE = "DCE9F7"      # 메인 배경 액센트
PALE_BLUE  = "EAF2FB"      # 더 연한 배경
ACCENT     = "4F8FC0"      # 강조 파랑
DEEP_BLUE  = "1F4E79"      # 진한 파랑
ICON_BLUE  = "5B9BD5"      # 아이콘 파랑
WHITE      = "FFFFFF"
DARK       = "333333"      # 본문 진한 회색
MID        = "595959"      # 보조 회색
SOFT       = "BFBFBF"      # 연한 회색
LINE_GRAY  = "D9D9D9"

FONT = "Noto Sans KR"

SLIDE_W = 12192000
SLIDE_H = 6858000

# 공용 좌표
HEADER_BAR_H = 220000
SIDE_BAR_W   = 90000
TITLE_X      = 700000
TITLE_Y      = 420000
TITLE_W      = 10800000
TITLE_H      = 800000
BODY_X       = 700000
BODY_Y       = 1500000
BODY_W       = 10800000
FOOTER_Y     = 6520000

# ---------------------------------------------------------------------------
# 셰이프 / 텍스트 헬퍼
# ---------------------------------------------------------------------------

def _fill(color):
    if color is None:
        return "<a:noFill/>"
    return f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'

def _line(color, w=12700):
    if color is None:
        return '<a:ln><a:noFill/></a:ln>'
    return f'<a:ln w="{w}" cap="flat"><a:solidFill><a:srgbClr val="{color}"/></a:solidFill><a:prstDash val="solid"/></a:ln>'

def run(text, sz=1800, b=False, color=DARK, font=FONT):
    bold = "1" if b else "0"
    return (
        f'<a:r><a:rPr lang="ko-KR" sz="{sz}" b="{bold}" dirty="0">'
        f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
        f'<a:latin typeface="{font}"/><a:ea typeface="{font}"/><a:cs typeface="{font}"/>'
        f'</a:rPr><a:t>{escape(text)}</a:t></a:r>'
    )

def para(runs_xml, algn="l", bullet=False, bu_color=ACCENT, indent=0, line_spacing=120):
    bu = (
        f'<a:buClr><a:srgbClr val="{bu_color}"/></a:buClr>'
        f'<a:buFont typeface="Arial"/>'
        f'<a:buChar char="●"/>'
    ) if bullet else "<a:buNone/>"
    ind_attr = f' indent="-228600" marL="285750"' if bullet else ''
    return (
        f'<a:p><a:pPr algn="{algn}"{ind_attr}>'
        f'<a:lnSpc><a:spcPct val="{line_spacing*1000}"/></a:lnSpc>'
        f'<a:spcBef><a:spcPts val="600"/></a:spcBef>'
        f'{bu}</a:pPr>{runs_xml}</a:p>'
    )

def empty_para():
    return '<a:p><a:pPr><a:buNone/></a:pPr><a:endParaRPr lang="ko-KR"/></a:p>'

def text_body(paragraphs, anchor="t", wrap="square"):
    body = "".join(paragraphs) if paragraphs else empty_para()
    return (
        f'<p:txBody>'
        f'<a:bodyPr wrap="{wrap}" anchor="{anchor}" lIns="91440" rIns="91440" '
        f'tIns="45720" bIns="45720" anchorCtr="0"/>'
        f'<a:lstStyle/>{body}</p:txBody>'
    )

_id_counter = [10]
def next_id():
    _id_counter[0] += 1
    return _id_counter[0]

def shape(x, y, cx, cy, prst="rect", fill=WHITE, line=None, line_w=12700,
          tb=None, name=None, rot=None):
    sid = next_id()
    nm = name or f"Shape{sid}"
    rot_attr = f' rot="{rot}"' if rot is not None else ""
    fill_xml = _fill(fill) if fill else "<a:noFill/>"
    line_xml = _line(line, line_w)
    body = tb if tb else ""
    return (
        f'<p:sp>'
        f'<p:nvSpPr><p:cNvPr id="{sid}" name="{nm}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
        f'<p:spPr>'
        f'<a:xfrm{rot_attr}><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        f'<a:prstGeom prst="{prst}"><a:avLst/></a:prstGeom>'
        f'{fill_xml}{line_xml}'
        f'</p:spPr>'
        f'<p:style>'
        f'<a:lnRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:lnRef>'
        f'<a:fillRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:fillRef>'
        f'<a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef>'
        f'<a:fontRef idx="minor"><a:schemeClr val="tx1"/></a:fontRef>'
        f'</p:style>'
        f'{body}'
        f'</p:sp>'
    )

def textbox(x, y, cx, cy, paragraphs, anchor="t"):
    return shape(x, y, cx, cy, prst="rect", fill=None, line=None,
                 tb=text_body(paragraphs, anchor=anchor))

# ---------------------------------------------------------------------------
# 슬라이드 공용 장식 요소 (헤더 바, 좌측 막대, 하단 푸터, 페이지번호, 제목)
# ---------------------------------------------------------------------------

def slide_chrome(page_no, total, title, subtitle=None):
    parts = []
    # 상단 가는 띠 (연한 파랑)
    parts.append(shape(0, 0, SLIDE_W, HEADER_BAR_H, fill=LIGHT_BLUE))
    # 진한 파랑 좌측 사이드 바
    parts.append(shape(0, 0, SIDE_BAR_W, SLIDE_H, fill=DEEP_BLUE))
    # 제목 좌측 작은 컬러바
    parts.append(shape(TITLE_X - 220000, TITLE_Y + 130000, 80000, 480000,
                       fill=ACCENT))
    # 제목
    parts.append(textbox(TITLE_X, TITLE_Y, TITLE_W, TITLE_H,
                         [para(run(title, sz=3000, b=True, color=DARK))],
                         anchor="ctr"))
    # 부제 (옵션)
    if subtitle:
        parts.append(textbox(TITLE_X, TITLE_Y + 760000, TITLE_W, 360000,
                             [para(run(subtitle, sz=1400, color=MID))],
                             anchor="ctr"))
    # 제목 아래 가로 가는 선
    parts.append(shape(TITLE_X, 1330000, 1100000, 30000, fill=ACCENT))
    parts.append(shape(TITLE_X + 1120000, 1340000, BODY_W - 1120000, 10000,
                       fill=LINE_GRAY))
    # 푸터 — 좌측 학과명, 우측 페이지 번호
    parts.append(textbox(TITLE_X, FOOTER_Y, 6000000, 280000,
                         [para(run("호남대학교 대학원 한국어교육학과",
                                   sz=1000, color=SOFT))]))
    parts.append(textbox(SLIDE_W - 1500000, FOOTER_Y, 1200000, 280000,
                         [para(run(f"{page_no} / {total}",
                                   sz=1000, color=SOFT), algn="r")]))
    return "".join(parts)

# ---------------------------------------------------------------------------
# 작은 시각 요소
# ---------------------------------------------------------------------------

def chip(x, y, cx, cy, text, fill=LIGHT_BLUE, fg=DEEP_BLUE, sz=1400, b=True):
    tb = text_body([para(run(text, sz=sz, b=b, color=fg), algn="ctr")],
                   anchor="ctr")
    return shape(x, y, cx, cy, prst="roundRect", fill=fill, line=None, tb=tb)

def numbered_card(x, y, cx, cy, num, title, desc=None):
    parts = []
    # 카드 배경
    parts.append(shape(x, y, cx, cy, prst="roundRect",
                       fill=WHITE, line=LINE_GRAY, line_w=9525))
    # 좌측 번호 원
    parts.append(shape(x + 140000, y + 140000, 540000, 540000,
                       prst="ellipse", fill=ACCENT,
                       tb=text_body([para(run(str(num), sz=1800, b=True,
                                              color=WHITE), algn="ctr")],
                                    anchor="ctr")))
    # 제목
    parts.append(textbox(x + 760000, y + 120000, cx - 880000, 380000,
                         [para(run(title, sz=1500, b=True, color=DARK))]))
    # 설명
    if desc:
        parts.append(textbox(x + 760000, y + 480000, cx - 880000, cy - 540000,
                             [para(run(desc, sz=1100, color=MID))]))
    return "".join(parts)

def flow_step(x, y, cx, cy, text, fill=ACCENT, fg=WHITE, sz=1400):
    tb = text_body([para(run(text, sz=sz, b=True, color=fg), algn="ctr")],
                   anchor="ctr")
    return shape(x, y, cx, cy, prst="roundRect", fill=fill, line=None, tb=tb)

def arrow_right(x, y, cx, cy, fill=ICON_BLUE):
    return shape(x, y, cx, cy, prst="rightArrow", fill=fill, line=None)

def arrow_down(x, y, cx, cy, fill=ICON_BLUE):
    return shape(x, y, cx, cy, prst="downArrow", fill=fill, line=None)

def callout_box(x, y, cx, cy, lines, fill=PALE_BLUE, line_color=ACCENT,
                title=None):
    parts = []
    parts.append(shape(x, y, cx, cy, prst="roundRect",
                       fill=fill, line=line_color, line_w=12700))
    paragraphs = []
    if title:
        paragraphs.append(para(run(title, sz=1300, b=True, color=ACCENT)))
        paragraphs.append(empty_para())
    for ln in lines:
        if isinstance(ln, tuple):
            text, sz, bold, color = ln
            paragraphs.append(para(run(text, sz=sz, b=bold, color=color)))
        else:
            paragraphs.append(para(run(ln, sz=1500, color=DARK)))
    parts.append(textbox(x + 240000, y + 200000,
                         cx - 480000, cy - 400000, paragraphs))
    return "".join(parts)

def keyword_row(x, y, words, chip_w=1900000, chip_h=520000, gap=200000):
    parts = []
    cx = x
    for w in words:
        parts.append(chip(cx, y, chip_w, chip_h, w))
        cx += chip_w + gap
    return "".join(parts)

# ---------------------------------------------------------------------------
# 18 슬라이드 정의
# ---------------------------------------------------------------------------

def slide_01():
    parts = []
    # 전체 연한 파랑 배경
    parts.append(shape(0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_BLUE))
    # 우측 그라데이션 느낌의 사선 장식 (사각형 두 개)
    parts.append(shape(SLIDE_W - 2200000, 0, 2200000, SLIDE_H, fill=PALE_BLUE))
    parts.append(shape(SLIDE_W - 1100000, 0, 1100000, SLIDE_H, fill=WHITE))
    # 좌측 진한 파랑 사이드 바
    parts.append(shape(0, 0, 200000, SLIDE_H, fill=DEEP_BLUE))
    # 상단 작은 라벨
    parts.append(textbox(900000, 1100000, 8000000, 350000,
                         [para(run("KOREAN LANGUAGE EDUCATION  |  PRACTICUM",
                                   sz=1100, b=True, color=ACCENT))]))
    # 메인 제목
    parts.append(textbox(900000, 1700000, 9500000, 1400000,
                         [para(run("한국어교육실습", sz=4400, b=True, color=DARK)),
                          para(run("교수·학습 지도안 연구",
                                   sz=4000, b=True, color=DEEP_BLUE))]))
    # 가는 가로선
    parts.append(shape(900000, 3550000, 1500000, 50000, fill=ACCENT))
    # 부제
    parts.append(textbox(900000, 3700000, 9500000, 500000,
                         [para(run("호남대학교 대학원 한국어교육학과",
                                   sz=1800, b=True, color=DARK))]))
    parts.append(textbox(900000, 4150000, 9500000, 380000,
                         [para(run("Department of Korean Language Education",
                                   sz=1200, color=MID))]))
    # 발표자 정보 박스
    parts.append(shape(900000, 5200000, 4200000, 900000,
                       prst="roundRect", fill=WHITE, line=ACCENT, line_w=12700))
    parts.append(textbox(1100000, 5280000, 3800000, 360000,
                         [para(run("발표자  |  김유정",
                                   sz=1300, b=True, color=DARK))]))
    parts.append(textbox(1100000, 5680000, 3800000, 360000,
                         [para(run("일자  |  2026. 05. 18.",
                                   sz=1300, color=MID))]))
    return "".join(parts)

def slide_02():
    parts = [slide_chrome(2, 18, "교육실습의 의미",
                          "한국어교육실습이란 무엇인가?")]
    bullets = [
        "예비 한국어교사가 실제 수업 환경에서 진행하는 현장 교육",
        "이론으로 배운 교수법을 실제 학습자에게 적용하는 과정",
        "이론과 현장을 연결하는 핵심 학습 단계",
    ]
    paras = [para(run(b, sz=1700, color=DARK), bullet=True) for b in bullets]
    parts.append(textbox(BODY_X, BODY_Y, 7000000, 3200000, paras))

    # 우측 키워드 카드 4개 (세로 정렬)
    kx = 8200000
    ky = BODY_Y
    kw = 3200000
    kh = 700000
    gap = 220000
    parts.append(textbox(kx, ky - 100000, kw, 320000,
                         [para(run("KEY WORDS",
                                   sz=1000, b=True, color=ACCENT))]))
    for i, w in enumerate(["실습", "경험", "교육현장", "한국어교사"]):
        parts.append(chip(kx, ky + 350000 + i * (kh + gap), kw, kh, w,
                          fill=PALE_BLUE, fg=DEEP_BLUE, sz=1500))

    # 하단 강조
    parts.append(callout_box(BODY_X, 5300000, 7000000, 900000,
                             [("이론  →  실천  →  반성을 통한 전문성 신장",
                               1500, True, DEEP_BLUE)],
                             fill=PALE_BLUE, line_color=ACCENT))
    return "".join(parts)

def slide_03():
    parts = [slide_chrome(3, 18, "교육실습의 목적",
                          "왜 교육실습이 필요한가?")]
    items = [
        ("1", "교수 능력 향상", "실제 수업을 통한 교수법 숙달"),
        ("2", "수업 운영 능력 강화", "학급 관리와 시간 운영 경험"),
        ("3", "학습자 이해", "다양한 학습자 특성 파악"),
        ("4", "실제 수업 경험", "현장 감각과 자신감 형성"),
    ]
    # 2x2 그리드
    cx = 5100000
    cy = 1900000
    gap = 250000
    positions = [
        (BODY_X, 1600000),
        (BODY_X + cx + gap, 1600000),
        (BODY_X, 1600000 + cy + gap),
        (BODY_X + cx + gap, 1600000 + cy + gap),
    ]
    for (n, t, d), (x, y) in zip(items, positions):
        parts.append(numbered_card(x, y, cx, cy, n, t, d))
    return "".join(parts)

def slide_04():
    parts = [slide_chrome(4, 18, "교수·학습 지도안이란?",
                          "수업을 설계하는 문서")]
    bullets = [
        "교사가 수업 전에 작성하는 체계적인 수업 계획 문서",
        "수업 목표, 활동, 자료, 시간 배분 등을 미리 제시",
        "체계적이고 일관된 수업 진행을 가능하게 함",
    ]
    paras = [para(run(b, sz=1600, color=DARK), bullet=True) for b in bullets]
    parts.append(textbox(BODY_X, BODY_Y, BODY_W, 1700000, paras))

    # 플로우차트: 목표 → 제시 → 연습 → 활용 → 정리
    parts.append(textbox(BODY_X, 3500000, BODY_W, 320000,
                         [para(run("수업 흐름 (FLOW)",
                                   sz=1100, b=True, color=ACCENT))]))
    steps = ["목표", "제시", "연습", "활용", "정리"]
    bw = 1650000
    bh = 760000
    arrow_w = 360000
    total = len(steps) * bw + (len(steps) - 1) * arrow_w
    sx = BODY_X + (BODY_W - total) // 2
    sy = 3950000
    fills = [DEEP_BLUE, ACCENT, ICON_BLUE, ACCENT, DEEP_BLUE]
    for i, (s, f) in enumerate(zip(steps, fills)):
        x = sx + i * (bw + arrow_w)
        parts.append(flow_step(x, sy, bw, bh, s, fill=f, sz=1700))
        if i < len(steps) - 1:
            parts.append(arrow_right(x + bw + 30000, sy + 220000,
                                     arrow_w - 60000, bh - 440000,
                                     fill=SOFT))
    parts.append(textbox(BODY_X, 4900000, BODY_W, 320000,
                         [para(run("→ 학습 목표를 중심으로 단계적으로 구성",
                                   sz=1200, color=MID), algn="ctr")]))
    return "".join(parts)

def slide_05():
    parts = [slide_chrome(5, 18, "지도안 작성 요소",
                          "체계적인 수업 설계를 위한 핵심 항목")]
    items = [
        ("01", "학습 목표", "학습자가 도달해야 할 명확한 목표"),
        ("02", "수업 내용", "어휘 · 문법 · 표현 등 수업 자료"),
        ("03", "준비물", "교재, 그림카드, 활동지, 미디어 자료"),
        ("04", "교수 활동", "교사와 학생의 상호 활동 단계"),
        ("05", "시간 배분", "각 활동에 할당된 적정 시간"),
    ]
    y = 1600000
    h = 760000
    gap = 100000
    for i, (n, t, d) in enumerate(items):
        cy = y + i * (h + gap)
        # 좌측 번호 박스
        parts.append(shape(BODY_X, cy, 700000, h, prst="roundRect",
                           fill=ACCENT, line=None,
                           tb=text_body([para(run(n, sz=1800, b=True,
                                                  color=WHITE), algn="ctr")],
                                        anchor="ctr")))
        # 본문 박스
        parts.append(shape(BODY_X + 740000, cy, BODY_W - 740000, h,
                           prst="roundRect", fill=WHITE,
                           line=LINE_GRAY, line_w=9525))
        parts.append(textbox(BODY_X + 950000, cy + 80000,
                             4000000, 380000,
                             [para(run(t, sz=1500, b=True, color=DARK))]))
        parts.append(textbox(BODY_X + 950000, cy + 420000,
                             BODY_W - 1100000, 320000,
                             [para(run(d, sz=1200, color=MID))]))
    return "".join(parts)

def slide_06():
    parts = [slide_chrome(6, 18, "수업 단계 소개",
                          "한 차시 수업의 다섯 단계")]
    steps = [
        ("도입", "동기 유발 · 목표 제시", DEEP_BLUE),
        ("제시", "새 학습 내용 소개", ACCENT),
        ("연습", "기계적 · 형태 연습", ICON_BLUE),
        ("활용", "실제 의사소통 활동", ACCENT),
        ("마무리", "정리 · 평가 · 과제", DEEP_BLUE),
    ]
    bw = 1850000
    bh = 760000
    gap_x = 240000
    total = len(steps) * bw + (len(steps) - 1) * gap_x
    sx = BODY_X + (BODY_W - total) // 2
    sy = 2100000
    for i, (name, desc, color) in enumerate(steps):
        x = sx + i * (bw + gap_x)
        # 단계 박스
        parts.append(shape(x, sy, bw, bh, prst="roundRect",
                           fill=color, line=None,
                           tb=text_body([para(run(name, sz=2000, b=True,
                                                  color=WHITE), algn="ctr")],
                                        anchor="ctr")))
        # 단계 설명
        parts.append(textbox(x, sy + bh + 120000, bw, 600000,
                             [para(run(desc, sz=1100, color=MID),
                                   algn="ctr")]))
        # 화살표
        if i < len(steps) - 1:
            parts.append(arrow_right(x + bw + 20000, sy + 240000,
                                     gap_x - 40000, bh - 480000,
                                     fill=SOFT))
    # 하단 박스
    parts.append(callout_box(BODY_X, 4400000, BODY_W, 1200000,
                             ["• 각 단계는 학습 목표 달성을 위해 유기적으로 연결",
                              "• 교사는 단계별 시간을 적절히 배분해야 함"],
                             fill=PALE_BLUE, line_color=ACCENT,
                             title="수업 운영 포인트"))
    return "".join(parts)

def slide_07():
    parts = [slide_chrome(7, 18, "도입 단계", "수업의 시작")]
    bullets = [
        "학습 동기 유발 — 흥미와 관심 끌기",
        "학습 목표 제시 — 오늘 배울 내용 안내",
        "자연스러운 대화 활용 — 학습자와의 친근한 상호작용",
    ]
    paras = [para(run(b, sz=1600, color=DARK), bullet=True) for b in bullets]
    parts.append(textbox(BODY_X, BODY_Y, 6000000, 2800000, paras))

    # 우측 예시 박스 — 말풍선 느낌
    ex_x = 7400000
    ex_y = 1700000
    parts.append(shape(ex_x, ex_y, 4000000, 1100000, prst="wedgeRoundRectCallout",
                       fill=PALE_BLUE, line=ACCENT, line_w=12700,
                       tb=text_body([para(run("주말에 뭐 할 거예요?",
                                              sz=2000, b=True, color=DEEP_BLUE),
                                          algn="ctr")], anchor="ctr")))
    parts.append(textbox(ex_x, ex_y + 1180000, 4000000, 320000,
                         [para(run("교사의 자연스러운 발화 예시",
                                   sz=1100, color=MID), algn="ctr")]))

    # 하단 강조
    parts.append(callout_box(BODY_X, 5100000, BODY_W, 1100000,
                             [("학습자의 호기심을 자극하고 학습 분위기를 조성하는 단계",
                               1500, True, DEEP_BLUE)],
                             fill=PALE_BLUE, line_color=ACCENT,
                             title="도입 단계의 핵심"))
    return "".join(parts)

def slide_08():
    parts = [slide_chrome(8, 18, "제시 단계", "새로운 학습 내용 소개")]
    bullets = [
        "목표 문법의 구조와 규칙을 명확히 설명",
        "의미와 형태를 시각 자료와 함께 제시",
        "다양한 예문을 통해 사용 맥락 이해",
    ]
    paras = [para(run(b, sz=1600, color=DARK), bullet=True) for b in bullets]
    parts.append(textbox(BODY_X, BODY_Y, 6000000, 2700000, paras))

    # 우측 목표 문법 강조 박스
    gx = 7400000
    gy = 1650000
    parts.append(shape(gx, gy, 4000000, 1300000, prst="roundRect",
                       fill=DEEP_BLUE, line=None))
    parts.append(textbox(gx, gy + 140000, 4000000, 360000,
                         [para(run("TARGET GRAMMAR", sz=1100, b=True,
                                   color=LIGHT_BLUE), algn="ctr")]))
    parts.append(textbox(gx, gy + 540000, 4000000, 600000,
                         [para(run("-(으)ㄹ 거예요", sz=2800, b=True,
                                   color=WHITE), algn="ctr")]))
    parts.append(textbox(gx, gy + 1380000, 4000000, 320000,
                         [para(run("미래 계획 · 의지 표현",
                                   sz=1200, color=MID), algn="ctr")]))

    # 하단 박스
    parts.append(callout_box(BODY_X, 5100000, BODY_W, 1100000,
                             ["• 형태(form) — 받침 유무에 따른 결합",
                              "• 의미(meaning) — 미래의 계획·의지·추측"],
                             fill=PALE_BLUE, line_color=ACCENT,
                             title="제시 포인트"))
    return "".join(parts)

def slide_09():
    parts = [slide_chrome(9, 18, "문법 설명",
                          "-(으)ㄹ 거예요 — 형태 변화")]
    examples = [
        ("가다", "갈 거예요", "받침 X"),
        ("먹다", "먹을 거예요", "받침 O"),
        ("듣다", "들을 거예요", "ㄷ 불규칙"),
    ]
    bw = 3300000
    bh = 1900000
    gap = 250000
    total = len(examples) * bw + (len(examples) - 1) * gap
    sx = BODY_X + (BODY_W - total) // 2
    sy = 1700000
    for i, (a, b, note) in enumerate(examples):
        x = sx + i * (bw + gap)
        # 카드 배경
        parts.append(shape(x, sy, bw, bh, prst="roundRect",
                           fill=WHITE, line=ACCENT, line_w=12700))
        # 상단 라벨
        parts.append(shape(x, sy, bw, 380000, prst="roundRect",
                           fill=ACCENT, line=None))
        parts.append(textbox(x, sy + 30000, bw, 320000,
                             [para(run(note, sz=1100, b=True, color=WHITE),
                                   algn="ctr")]))
        # 기본형
        parts.append(textbox(x, sy + 480000, bw, 480000,
                             [para(run(a, sz=2200, b=True, color=DARK),
                                   algn="ctr")]))
        # 화살표 (다운)
        parts.append(arrow_down(x + bw // 2 - 100000, sy + 1020000,
                                200000, 200000, fill=ICON_BLUE))
        # 활용형
        parts.append(textbox(x, sy + 1300000, bw, 480000,
                             [para(run(b, sz=2000, b=True, color=DEEP_BLUE),
                                   algn="ctr")]))

    # 하단 강조 — 의미
    parts.append(callout_box(BODY_X, 4000000, BODY_W, 800000,
                             [("→ 미래 계획을 표현하는 한국어의 대표적 문형",
                               1500, True, DEEP_BLUE)],
                             fill=PALE_BLUE, line_color=ACCENT))
    # 추가 예문
    parts.append(textbox(BODY_X, 5050000, BODY_W, 320000,
                         [para(run("예문",
                                   sz=1100, b=True, color=ACCENT))]))
    parts.append(textbox(BODY_X + 200000, 5400000, BODY_W, 350000,
                         [para(run("· 내일 친구를 만날 거예요.",
                                   sz=1400, color=DARK))]))
    parts.append(textbox(BODY_X + 200000, 5750000, BODY_W, 350000,
                         [para(run("· 주말에 음악을 들을 거예요.",
                                   sz=1400, color=DARK))]))
    return "".join(parts)

def slide_10():
    parts = [slide_chrome(10, 18, "연습 단계", "기계적·형태 연습")]
    bullets = [
        "기계적 연습 — 정확한 형태 익히기",
        "반복 연습 — 발화 자동화",
        "형태 변화 연습 — 받침 유무에 따른 활용",
    ]
    paras = [para(run(b, sz=1600, color=DARK), bullet=True) for b in bullets]
    parts.append(textbox(BODY_X, BODY_Y, 6000000, 2700000, paras))

    # 우측 간단 대화 예시
    dx = 7400000
    dy = 1650000
    parts.append(shape(dx, dy, 4000000, 1900000, prst="roundRect",
                       fill=PALE_BLUE, line=ACCENT, line_w=12700))
    parts.append(textbox(dx, dy + 140000, 4000000, 320000,
                         [para(run("PRACTICE DIALOGUE",
                                   sz=1100, b=True, color=ACCENT),
                               algn="ctr")]))
    parts.append(textbox(dx + 240000, dy + 560000, 3500000, 380000,
                         [para(run("T: 가다 → ?",
                                   sz=1500, b=True, color=DARK))]))
    parts.append(textbox(dx + 240000, dy + 940000, 3500000, 380000,
                         [para(run("S: 갈 거예요.",
                                   sz=1500, color=DEEP_BLUE))]))
    parts.append(textbox(dx + 240000, dy + 1320000, 3500000, 380000,
                         [para(run("T: 먹다 → ? / S: 먹을 거예요.",
                                   sz=1300, color=MID))]))

    # 하단 박스
    parts.append(callout_box(BODY_X, 4900000, BODY_W, 1200000,
                             ["• 짧고 빠른 응답으로 형태 정확성 강화",
                              "• 학습자 전체 → 모둠 → 개인 순으로 진행"],
                             fill=PALE_BLUE, line_color=ACCENT,
                             title="연습 운영 팁"))
    return "".join(parts)

def slide_11():
    parts = [slide_chrome(11, 18, "유의적 연습 활동",
                          "주말 계획 인터뷰 활동")]

    # 좌측: 활동 안내
    parts.append(shape(BODY_X, BODY_Y, 5600000, 4500000,
                       prst="roundRect", fill=PALE_BLUE,
                       line=ACCENT, line_w=12700))
    parts.append(textbox(BODY_X + 240000, BODY_Y + 200000,
                         5200000, 360000,
                         [para(run("ACTIVITY", sz=1100, b=True,
                                   color=ACCENT))]))
    parts.append(textbox(BODY_X + 240000, BODY_Y + 560000,
                         5200000, 480000,
                         [para(run("주말 계획 인터뷰",
                                   sz=2200, b=True, color=DEEP_BLUE))]))
    activity = [
        "1. 짝과 함께 인터뷰 활동 진행",
        "2. -(으)ㄹ 거예요를 사용해 답하기",
        "3. 발표를 통해 친구의 계획 소개",
    ]
    for i, t in enumerate(activity):
        parts.append(textbox(BODY_X + 240000,
                             BODY_Y + 1200000 + i * 480000,
                             5200000, 420000,
                             [para(run(t, sz=1400, color=DARK))]))

    # 학습 효과
    parts.append(textbox(BODY_X + 240000, BODY_Y + 2900000,
                         5200000, 360000,
                         [para(run("학습 효과",
                                   sz=1200, b=True, color=ACCENT))]))
    parts.append(textbox(BODY_X + 240000, BODY_Y + 3260000,
                         5200000, 380000,
                         [para(run("의사소통 능력 + 협업 능력",
                                   sz=1400, color=DARK))]))

    # 우측: 대화 예시
    dx = 7600000
    parts.append(shape(dx, BODY_Y, 3900000, 4500000, prst="roundRect",
                       fill=WHITE, line=ACCENT, line_w=12700))
    parts.append(textbox(dx, BODY_Y + 200000, 3900000, 360000,
                         [para(run("DIALOGUE EXAMPLE",
                                   sz=1100, b=True, color=ACCENT),
                               algn="ctr")]))
    # 말풍선 A
    parts.append(shape(dx + 200000, BODY_Y + 700000, 3500000, 800000,
                       prst="roundRect", fill=LIGHT_BLUE, line=None))
    parts.append(textbox(dx + 320000, BODY_Y + 740000, 3300000, 360000,
                         [para(run("A", sz=1100, b=True, color=DEEP_BLUE))]))
    parts.append(textbox(dx + 320000, BODY_Y + 1080000, 3300000, 380000,
                         [para(run("주말에 뭐 할 거예요?",
                                   sz=1400, color=DARK))]))
    # 말풍선 B
    parts.append(shape(dx + 200000, BODY_Y + 1700000, 3500000, 800000,
                       prst="roundRect", fill=PALE_BLUE, line=None))
    parts.append(textbox(dx + 320000, BODY_Y + 1740000, 3300000, 360000,
                         [para(run("B", sz=1100, b=True, color=ACCENT))]))
    parts.append(textbox(dx + 320000, BODY_Y + 2080000, 3300000, 380000,
                         [para(run("친구를 만날 거예요.",
                                   sz=1400, color=DARK))]))
    # 말풍선 A2
    parts.append(shape(dx + 200000, BODY_Y + 2700000, 3500000, 800000,
                       prst="roundRect", fill=LIGHT_BLUE, line=None))
    parts.append(textbox(dx + 320000, BODY_Y + 2740000, 3300000, 360000,
                         [para(run("A", sz=1100, b=True, color=DEEP_BLUE))]))
    parts.append(textbox(dx + 320000, BODY_Y + 3080000, 3300000, 380000,
                         [para(run("어디에서 만날 거예요?",
                                   sz=1400, color=DARK))]))
    # 활동 키워드
    parts.append(textbox(dx, BODY_Y + 3700000, 3900000, 360000,
                         [para(run("#짝활동  #말하기  #실제발화",
                                   sz=1100, color=MID), algn="ctr")]))
    return "".join(parts)

def slide_12():
    parts = [slide_chrome(12, 18, "활용 단계", "실제 의사소통 활동")]
    bullets = [
        "실제 의사소통 상황에서 학습 내용 활용",
        "친구와 자유롭게 자신의 계획 이야기하기",
        "역할극(Role-play) 활동을 통한 통합 활용",
    ]
    paras = [para(run(b, sz=1600, color=DARK), bullet=True) for b in bullets]
    parts.append(textbox(BODY_X, BODY_Y, 7000000, 2900000, paras))

    # 우측 키워드
    parts.append(textbox(8200000, BODY_Y - 100000, 3200000, 320000,
                         [para(run("KEY CONCEPT",
                                   sz=1000, b=True, color=ACCENT))]))
    keywords = ["의사소통", "활동 중심 수업", "유의미한 발화"]
    for i, w in enumerate(keywords):
        parts.append(chip(8200000, BODY_Y + 350000 + i * 720000,
                          3200000, 600000, w,
                          fill=ACCENT, fg=WHITE, sz=1500))

    # 하단 박스
    parts.append(callout_box(BODY_X, 4900000, BODY_W, 1200000,
                             ["• 정확성(Accuracy)에서 유창성(Fluency)으로 전환",
                              "• 학습자가 실제 발화의 주체가 되는 단계"],
                             fill=PALE_BLUE, line_color=ACCENT,
                             title="활용 단계의 의의"))
    return "".join(parts)

def slide_13():
    parts = [slide_chrome(13, 18, "마무리 단계", "수업의 정리와 다음 차시 안내")]
    items = [
        ("01", "수업 내용 정리",   "오늘 배운 핵심 내용 요약"),
        ("02", "질문 받기",        "학습자의 의문점 확인 및 해소"),
        ("03", "숙제 제시",        "복습과 추가 연습 과제 안내"),
        ("04", "다음 수업 예고",   "다음 차시 학습 주제 미리 안내"),
    ]
    cx = 5100000
    cy = 1750000
    gap = 250000
    positions = [
        (BODY_X, 1600000),
        (BODY_X + cx + gap, 1600000),
        (BODY_X, 1600000 + cy + gap),
        (BODY_X + cx + gap, 1600000 + cy + gap),
    ]
    for (n, t, d), (x, y) in zip(items, positions):
        parts.append(numbered_card(x, y, cx, cy, n, t, d))

    parts.append(textbox(BODY_X, 5450000, BODY_W, 320000,
                         [para(run("→ 학습한 내용을 학습자의 장기 기억으로 연결하는 단계",
                                   sz=1300, b=True, color=ACCENT),
                               algn="ctr")]))
    return "".join(parts)

def slide_14():
    parts = [slide_chrome(14, 18, "교육실습생 유의사항",
                          "현장에서 지켜야 할 기본 자세")]
    items = [
        ("시간 준수",       "수업 · 출근 · 회의 시간 엄수"),
        ("바른 태도",       "단정한 복장과 예의 있는 말투"),
        ("학생 존중",       "학습자의 의견과 인격 존중"),
        ("지도교사와 협력", "지도교사의 조언을 적극 수용"),
    ]
    cx = 5100000
    cy = 1750000
    gap = 250000
    positions = [
        (BODY_X, 1600000),
        (BODY_X + cx + gap, 1600000),
        (BODY_X, 1600000 + cy + gap),
        (BODY_X + cx + gap, 1600000 + cy + gap),
    ]
    icons = ["⏰", "👔", "🤝", "📚"]
    for i, ((t, d), (x, y)) in enumerate(zip(items, positions)):
        # 카드
        parts.append(shape(x, y, cx, cy, prst="roundRect",
                           fill=WHITE, line=LINE_GRAY, line_w=9525))
        # 좌측 색띠
        parts.append(shape(x, y, 100000, cy, fill=ACCENT))
        # 아이콘 영역 (이모지 대신 작은 원 + 알파벳 인덱스)
        parts.append(shape(x + 240000, y + 240000, 600000, 600000,
                           prst="ellipse", fill=PALE_BLUE,
                           tb=text_body([para(run(str(i+1),
                                                  sz=1800, b=True,
                                                  color=DEEP_BLUE),
                                              algn="ctr")], anchor="ctr")))
        # 제목
        parts.append(textbox(x + 950000, y + 220000,
                             cx - 1100000, 460000,
                             [para(run(t, sz=1700, b=True, color=DARK))]))
        # 설명
        parts.append(textbox(x + 950000, y + 700000,
                             cx - 1100000, 700000,
                             [para(run(d, sz=1200, color=MID))]))
    return "".join(parts)

def slide_15():
    parts = [slide_chrome(15, 18, "좋은 한국어 교사의 조건",
                          "전문성 + 인성 + 문화이해")]
    items = [
        ("정확한 발음",        "표준 발음과 명확한 전달"),
        ("친절한 태도",        "학습자에게 다가가는 따뜻한 자세"),
        ("적극적인 상호작용",  "학습자 발화를 이끄는 질문과 피드백"),
        ("문화 이해",          "한국 문화를 자연스럽게 통합 지도"),
    ]
    y = 1600000
    h = 760000
    gap = 100000
    for i, (t, d) in enumerate(items):
        cy = y + i * (h + gap)
        parts.append(shape(BODY_X, cy, 80000, h, fill=ACCENT))
        parts.append(shape(BODY_X + 100000, cy, BODY_W - 100000, h,
                           prst="rect", fill=WHITE,
                           line=LINE_GRAY, line_w=9525))
        # 번호 원
        parts.append(shape(BODY_X + 240000, cy + 130000, 500000, 500000,
                           prst="ellipse", fill=DEEP_BLUE,
                           tb=text_body([para(run(f"0{i+1}",
                                                  sz=1300, b=True,
                                                  color=WHITE),
                                              algn="ctr")], anchor="ctr")))
        # 제목
        parts.append(textbox(BODY_X + 820000, cy + 90000, 4000000, 360000,
                             [para(run(t, sz=1500, b=True, color=DARK))]))
        # 설명
        parts.append(textbox(BODY_X + 820000, cy + 420000,
                             BODY_W - 900000, 320000,
                             [para(run(d, sz=1200, color=MID))]))
    return "".join(parts)

def slide_16():
    parts = [slide_chrome(16, 18, "교육실습을 통해 배운 점",
                          "현장 경험에서 얻은 통찰")]
    items = [
        ("실제 수업의 중요성",
         "이론과는 다른 현장 변수를 직접 경험"),
        ("학습자 중심 수업의 필요성",
         "학습자 수준과 흥미에 맞춘 수업 설계의 중요성"),
        ("교사의 역할 이해",
         "단순 전달자가 아닌 학습 촉진자(facilitator)"),
    ]
    y = 1700000
    h = 1100000
    gap = 200000
    for i, (t, d) in enumerate(items):
        cy = y + i * (h + gap)
        parts.append(shape(BODY_X, cy, BODY_W, h, prst="roundRect",
                           fill=WHITE, line=LINE_GRAY, line_w=9525))
        # 좌측 번호 라벨
        parts.append(shape(BODY_X, cy, 400000, h, prst="roundRect",
                           fill=ACCENT, line=None,
                           tb=text_body([para(run(f"0{i+1}",
                                                  sz=1500, b=True,
                                                  color=WHITE),
                                              algn="ctr")], anchor="ctr")))
        parts.append(textbox(BODY_X + 500000, cy + 120000,
                             BODY_W - 600000, 460000,
                             [para(run(t, sz=1700, b=True, color=DEEP_BLUE))]))
        parts.append(textbox(BODY_X + 500000, cy + 560000,
                             BODY_W - 600000, 480000,
                             [para(run(d, sz=1300, color=MID))]))
    return "".join(parts)

def slide_17():
    parts = [slide_chrome(17, 18, "느낀 점 및 발전 방향",
                          "반성과 다짐")]
    # 좌측: 느낀 점
    parts.append(shape(BODY_X, BODY_Y, 5200000, 4500000,
                       prst="roundRect", fill=PALE_BLUE,
                       line=ACCENT, line_w=12700))
    parts.append(textbox(BODY_X + 240000, BODY_Y + 240000,
                         4800000, 460000,
                         [para(run("느낀 점", sz=1900, b=True,
                                   color=DEEP_BLUE))]))
    feel = [
        "• 부족한 점을 발견하고 반성",
        "• 이론과 현장의 차이를 체감",
        "• 학습자 반응의 중요성 인식",
    ]
    for i, t in enumerate(feel):
        parts.append(textbox(BODY_X + 240000,
                             BODY_Y + 900000 + i * 580000,
                             4800000, 500000,
                             [para(run(t, sz=1400, color=DARK))]))

    # 우측: 발전 방향
    rx = BODY_X + 5400000
    parts.append(shape(rx, BODY_Y, 5400000, 4500000,
                       prst="roundRect", fill=DEEP_BLUE, line=None))
    parts.append(textbox(rx + 240000, BODY_Y + 240000,
                         5000000, 460000,
                         [para(run("발전 방향", sz=1900, b=True,
                                   color=WHITE))]))
    plan = [
        "• 교수 능력 향상을 위한 지속적 연구",
        "• 다양한 교수법 학습과 적용",
        "• 학습자 중심 수업 설계 능력 강화",
    ]
    for i, t in enumerate(plan):
        parts.append(textbox(rx + 240000,
                             BODY_Y + 900000 + i * 580000,
                             5000000, 500000,
                             [para(run(t, sz=1400, color=WHITE))]))
    return "".join(parts)

def slide_18():
    parts = []
    # 배경
    parts.append(shape(0, 0, SLIDE_W, SLIDE_H, fill=LIGHT_BLUE))
    # 좌우 사이드 진한 파랑 띠
    parts.append(shape(0, 0, 200000, SLIDE_H, fill=DEEP_BLUE))
    parts.append(shape(SLIDE_W - 200000, 0, 200000, SLIDE_H, fill=DEEP_BLUE))
    # 중앙 흰색 카드
    cx = 8000000
    cy = 4400000
    x = (SLIDE_W - cx) // 2
    y = (SLIDE_H - cy) // 2
    parts.append(shape(x, y, cx, cy, prst="roundRect",
                       fill=WHITE, line=ACCENT, line_w=19050))
    # 결론 라벨
    parts.append(textbox(x, y + 400000, cx, 360000,
                         [para(run("CONCLUSION",
                                   sz=1100, b=True, color=ACCENT),
                               algn="ctr")]))
    # 결론 본문
    parts.append(textbox(x + 400000, y + 900000, cx - 800000, 800000,
                         [para(run("교육실습은 예비 한국어교사에게",
                                   sz=1700, color=DARK), algn="ctr"),
                          para(run("가장 중요한 성장의 경험이다.",
                                   sz=1700, b=True, color=DEEP_BLUE),
                               algn="ctr")]))
    # 가는 가로선
    parts.append(shape(x + cx // 2 - 400000, y + 2500000, 800000, 30000,
                       fill=ACCENT))
    # 감사합니다
    parts.append(textbox(x, y + 2700000, cx, 1000000,
                         [para(run("감사합니다", sz=5400, b=True,
                                   color=DEEP_BLUE), algn="ctr")]))
    parts.append(textbox(x, y + 3800000, cx, 360000,
                         [para(run("Thank you for your attention.",
                                   sz=1300, color=MID), algn="ctr")]))
    # 푸터
    parts.append(textbox(0, SLIDE_H - 500000, SLIDE_W, 320000,
                         [para(run("호남대학교 대학원 한국어교육학과   |   김유정",
                                   sz=1100, color=MID), algn="ctr")]))
    return "".join(parts)


SLIDE_FUNCS = [
    slide_01, slide_02, slide_03, slide_04, slide_05,
    slide_06, slide_07, slide_08, slide_09, slide_10,
    slide_11, slide_12, slide_13, slide_14, slide_15,
    slide_16, slide_17, slide_18,
]

# ---------------------------------------------------------------------------
# 슬라이드 XML 래퍼
# ---------------------------------------------------------------------------

SLIDE_HEAD = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
    'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
    '<p:cSld><p:spTree>'
    '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
    '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/>'
    '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
)
SLIDE_TAIL = (
    '</p:spTree></p:cSld>'
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>'
    '</p:sld>'
)

def build_slide_xml(fn):
    _id_counter[0] = 10
    return SLIDE_HEAD + fn() + SLIDE_TAIL

# ---------------------------------------------------------------------------
# 정적 부속 XML들
# ---------------------------------------------------------------------------

CONTENT_TYPES = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/ppt/presentation.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>'
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>'
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>'
    '{slide_overrides}'
    '<Override PartName="/ppt/theme/theme1.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
    '<Override PartName="/ppt/presProps.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"/>'
    '<Override PartName="/ppt/viewProps.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"/>'
    '<Override PartName="/ppt/tableStyles.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/>'
    '<Override PartName="/docProps/core.xml" '
    'ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
    '<Override PartName="/docProps/app.xml" '
    'ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
    '</Types>'
)

ROOT_RELS = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
    'Target="ppt/presentation.xml"/>'
    '<Relationship Id="rId2" '
    'Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" '
    'Target="docProps/core.xml"/>'
    '<Relationship Id="rId3" '
    'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" '
    'Target="docProps/app.xml"/>'
    '</Relationships>'
)

THEME_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Korean Theme">
<a:themeElements>
<a:clrScheme name="Korean">
<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>
<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="333333"/></a:dk2>
<a:lt2><a:srgbClr val="DCE9F7"/></a:lt2>
<a:accent1><a:srgbClr val="4F8FC0"/></a:accent1>
<a:accent2><a:srgbClr val="5B9BD5"/></a:accent2>
<a:accent3><a:srgbClr val="1F4E79"/></a:accent3>
<a:accent4><a:srgbClr val="A6C3E0"/></a:accent4>
<a:accent5><a:srgbClr val="2E75B6"/></a:accent5>
<a:accent6><a:srgbClr val="9DC3E6"/></a:accent6>
<a:hlink><a:srgbClr val="0563C1"/></a:hlink>
<a:folHlink><a:srgbClr val="954F72"/></a:folHlink>
</a:clrScheme>
<a:fontScheme name="Korean">
<a:majorFont>
<a:latin typeface="Noto Sans KR"/><a:ea typeface="Noto Sans KR"/><a:cs typeface=""/>
</a:majorFont>
<a:minorFont>
<a:latin typeface="Noto Sans KR"/><a:ea typeface="Noto Sans KR"/><a:cs typeface=""/>
</a:minorFont>
</a:fontScheme>
<a:fmtScheme name="Office">
<a:fillStyleLst>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
</a:fillStyleLst>
<a:lnStyleLst>
<a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
<a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
<a:ln w="38100" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/></a:ln>
</a:lnStyleLst>
<a:effectStyleLst>
<a:effectStyle><a:effectLst/></a:effectStyle>
<a:effectStyle><a:effectLst/></a:effectStyle>
<a:effectStyle><a:effectLst/></a:effectStyle>
</a:effectStyleLst>
<a:bgFillStyleLst>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>
</a:bgFillStyleLst>
</a:fmtScheme>
</a:themeElements>
<a:objectDefaults/>
<a:extraClrSchemeLst/>
</a:theme>'''

SLIDE_MASTER_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
<p:cSld>
<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
</p:spTree>
</p:cSld>
<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
<p:sldLayoutIdLst>
<p:sldLayoutId id="2147483649" r:id="rId1"/>
</p:sldLayoutIdLst>
<p:txStyles>
<p:titleStyle>
<a:lvl1pPr algn="l"><a:defRPr sz="3200" b="1"><a:solidFill><a:srgbClr val="333333"/></a:solidFill><a:latin typeface="Noto Sans KR"/><a:ea typeface="Noto Sans KR"/></a:defRPr></a:lvl1pPr>
</p:titleStyle>
<p:bodyStyle>
<a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:srgbClr val="333333"/></a:solidFill><a:latin typeface="Noto Sans KR"/><a:ea typeface="Noto Sans KR"/></a:defRPr></a:lvl1pPr>
<a:lvl2pPr><a:defRPr sz="1600"><a:solidFill><a:srgbClr val="595959"/></a:solidFill><a:latin typeface="Noto Sans KR"/><a:ea typeface="Noto Sans KR"/></a:defRPr></a:lvl2pPr>
</p:bodyStyle>
<p:otherStyle>
<a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr>
<a:lvl1pPr><a:defRPr sz="1800"><a:latin typeface="Noto Sans KR"/></a:defRPr></a:lvl1pPr>
</p:otherStyle>
</p:txStyles>
</p:sldMaster>'''

SLIDE_MASTER_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>'''

SLIDE_LAYOUT_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
<p:cSld name="Blank">
<p:spTree>
<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
</p:spTree>
</p:cSld>
<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>'''

SLIDE_LAYOUT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>'''

PRES_PROPS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'''

VIEW_PROPS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>'''

TABLE_STYLES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>'''

CORE_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<dc:title>한국어교육실습 교수·학습 지도안 연구</dc:title>
<dc:creator>호남대학교 대학원 한국어교육학과</dc:creator>
<cp:lastModifiedBy>호남대학교 대학원 한국어교육학과</cp:lastModifiedBy>
<dcterms:created xsi:type="dcterms:W3CDTF">2026-05-18T00:00:00Z</dcterms:created>
<dcterms:modified xsi:type="dcterms:W3CDTF">2026-05-18T00:00:00Z</dcterms:modified>
</cp:coreProperties>'''

APP_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
<Application>Custom-PPTX-Builder</Application>
<Slides>18</Slides>
</Properties>'''

# ---------------------------------------------------------------------------
# presentation.xml + rels
# ---------------------------------------------------------------------------

def build_presentation_xml(num_slides):
    sld_id_lst = "".join(
        f'<p:sldId id="{256 + i}" r:id="rId{i + 2}"/>'
        for i in range(num_slides)
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" '
        'saveSubsetFonts="1">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{sld_id_lst}</p:sldIdLst>'
        f'<p:sldSz cx="{SLIDE_W}" cy="{SLIDE_H}" type="screen16x9"/>'
        '<p:notesSz cx="6858000" cy="9144000"/>'
        '<p:defaultTextStyle>'
        '<a:defPPr><a:defRPr lang="ko-KR"/></a:defPPr>'
        f'<a:lvl1pPr><a:defRPr sz="1800"><a:latin typeface="{FONT}"/><a:ea typeface="{FONT}"/></a:defRPr></a:lvl1pPr>'
        '</p:defaultTextStyle>'
        '</p:presentation>'
    )

def build_presentation_rels(num_slides):
    rels = [
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" '
        'Target="slideMasters/slideMaster1.xml"/>'
    ]
    for i in range(num_slides):
        rels.append(
            f'<Relationship Id="rId{i+2}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" '
            f'Target="slides/slide{i+1}.xml"/>'
        )
    next_rid = num_slides + 2
    rels.append(
        f'<Relationship Id="rId{next_rid}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" '
        'Target="theme/theme1.xml"/>'
    )
    rels.append(
        f'<Relationship Id="rId{next_rid+1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps" '
        'Target="presProps.xml"/>'
    )
    rels.append(
        f'<Relationship Id="rId{next_rid+2}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps" '
        'Target="viewProps.xml"/>'
    )
    rels.append(
        f'<Relationship Id="rId{next_rid+3}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles" '
        'Target="tableStyles.xml"/>'
    )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + "".join(rels) +
        '</Relationships>'
    )

def slide_rels():
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" '
        'Target="../slideLayouts/slideLayout1.xml"/>'
        '</Relationships>'
    )

# ---------------------------------------------------------------------------
# 패키징
# ---------------------------------------------------------------------------

def build_pptx(out_path):
    n = len(SLIDE_FUNCS)
    overrides = "".join(
        f'<Override PartName="/ppt/slides/slide{i+1}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>'
        for i in range(n)
    )
    content_types = CONTENT_TYPES.replace("{slide_overrides}", overrides)

    files = {
        "[Content_Types].xml":                    content_types,
        "_rels/.rels":                            ROOT_RELS,
        "docProps/core.xml":                      CORE_XML,
        "docProps/app.xml":                       APP_XML,
        "ppt/presentation.xml":                   build_presentation_xml(n),
        "ppt/_rels/presentation.xml.rels":        build_presentation_rels(n),
        "ppt/theme/theme1.xml":                   THEME_XML,
        "ppt/slideMasters/slideMaster1.xml":      SLIDE_MASTER_XML,
        "ppt/slideMasters/_rels/slideMaster1.xml.rels": SLIDE_MASTER_RELS,
        "ppt/slideLayouts/slideLayout1.xml":      SLIDE_LAYOUT_XML,
        "ppt/slideLayouts/_rels/slideLayout1.xml.rels": SLIDE_LAYOUT_RELS,
        "ppt/presProps.xml":                      PRES_PROPS,
        "ppt/viewProps.xml":                      VIEW_PROPS,
        "ppt/tableStyles.xml":                    TABLE_STYLES,
    }

    for i, fn in enumerate(SLIDE_FUNCS, 1):
        files[f"ppt/slides/slide{i}.xml"] = build_slide_xml(fn)
        files[f"ppt/slides/_rels/slide{i}.xml.rels"] = slide_rels()

    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        # [Content_Types].xml MUST be first for some readers, though not required.
        z.writestr("[Content_Types].xml", files["[Content_Types].xml"])
        for name, data in files.items():
            if name == "[Content_Types].xml":
                continue
            z.writestr(name, data)

if __name__ == "__main__":
    out = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       "한국어교육실습_교수학습_지도안.pptx")
    build_pptx(out)
    print(f"Generated: {out}")
    print(f"Size: {os.path.getsize(out):,} bytes")
