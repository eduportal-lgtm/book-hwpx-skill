# -*- coding: utf-8 -*-
"""원고(.txt/.md/.docx)를 에듀포털 서식(A5 흑백) 인쇄용 한글 파일(.hwpx)로 만든다.

파이썬 표준 라이브러리만 쓴다(설치할 것 없음). 한글 프로그램이 없어도 파일은 만들어지고,
열어 보기·인쇄는 한글 2014 이상 또는 무료 한컴오피스 뷰어로 한다.

원고 쓰는 법
  # 장 제목        → 새 쪽에서 시작하는 장 제목
  ## 소제목        → 굵은 소제목
  > 문장           → 테두리 상자(인용·정리 글)
  * * *, ***, ---  → 장면 바꿈 표시(가운데 별)
  **굵게**         → 별표는 지우고 글만 남긴다
  나머지 한 줄      → 본문 한 문단 (빈 줄은 무시)
  워드(.docx)는 '제목 1' → 장 제목, '제목 2' → 소제목으로 읽는다.

사용법
  python make_book.py 원고.txt
  python make_book.py 원고.docx --제목 "책 제목" --저자 "지은이" --출력 내책.hwpx
"""
import argparse
import os
import re
import sys
import zipfile
from xml.sax.saxutils import escape

MM = 283.465  # 1mm = 283.465 HWPUNIT

# ---- 판형: 에듀포털 서식(A5 국판) ----
# A5 도련 포함 154×216, 맞쪽, 여백 안쪽 28·바깥 23·위아래 18, 머리말 7·꼬리말 13
PAGE_W, PAGE_H = round(154 * MM), round(216 * MM)
M_IN, M_OUT, M_TOP, M_BOT = round(28 * MM), round(23 * MM), round(18 * MM), round(18 * MM)
M_HEAD, M_FOOT = round(7 * MM), round(13 * MM)
BODY_PT = 10.5          # 본문 글자 크기
BODY_RATIO = 104        # 장평 %
BODY_SPACING = -5       # 자간 %
LINE_PCT = 200          # 줄 간격 %
FOOT_PT = 8             # 꼬리말(쪽 번호 줄) 글자 크기

NS = ('xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
      'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
      'xmlns:hp10="http://www.hancom.co.kr/hwpml/2016/paragraph" '
      'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
      'xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" '
      'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" '
      'xmlns:hhs="http://www.hancom.co.kr/hwpml/2011/history" '
      'xmlns:hm="http://www.hancom.co.kr/hwpml/2011/master-page" '
      'xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf" '
      'xmlns:dc="http://purl.org/dc/elements/1.1/" '
      'xmlns:opf="http://www.idpf.org/2007/opf/" '
      'xmlns:ooxmlchart="http://www.hancom.co.kr/hwpml/2016/ooxmlchart" '
      'xmlns:hwpunitchar="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar" '
      'xmlns:epub="http://www.idpf.org/2007/ops" '
      'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"')
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
LANGS = ["HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER"]
# 0 = 본문, 1 = 제목. 기본은 KoPubWorld바탕체(무료·상업용 가능). --본문글꼴·--제목글꼴로 바꾼다
FONTS = ["KoPubWorld바탕체 Light", "KoPubWorld바탕체 Bold"]
# 쪽 번호는 꼬리말로: 짝수 쪽 왼쪽 아래 "쪽 번호 + 책 제목", 홀수 쪽 오른쪽 아래 "장 제목 + 쪽 번호"


def font_installed(face):
    """윈도에 깔린 글꼴인지 본다. 함초롬 글꼴은 한글 프로그램이 따로 들고 있어 늘 있는 것으로 친다."""
    if face.startswith("함초롬"):
        return True
    try:
        import winreg
    except ImportError:  # 맥·리눅스: 확인 생략
        return True
    key = r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"
    for root in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            with winreg.OpenKey(root, key) as k:
                i = 0
                while True:
                    name = winreg.EnumValue(k, i)[0]
                    if face.replace(" ", "").lower() in name.replace(" ", "").lower():
                        return True
                    i += 1
        except OSError:
            continue
    return False

# 한글 기본 문단 번호 정의(한글이 만든 파일에서 그대로 가져옴)
NUMBERINGS = '<hh:numberings itemCnt="1"><hh:numbering id="1" start="0"><hh:paraHead start="1" level="1" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="DIGIT" charPrIDRef="4294967295" checkable="0">^1.</hh:paraHead><hh:paraHead start="1" level="2" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="HANGUL_SYLLABLE" charPrIDRef="4294967295" checkable="0">^2.</hh:paraHead><hh:paraHead start="1" level="3" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="DIGIT" charPrIDRef="4294967295" checkable="0">^3)</hh:paraHead><hh:paraHead start="1" level="4" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="HANGUL_SYLLABLE" charPrIDRef="4294967295" checkable="0">^4)</hh:paraHead><hh:paraHead start="1" level="5" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="DIGIT" charPrIDRef="4294967295" checkable="0">(^5)</hh:paraHead><hh:paraHead start="1" level="6" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="HANGUL_SYLLABLE" charPrIDRef="4294967295" checkable="0">(^6)</hh:paraHead><hh:paraHead start="1" level="7" align="LEFT" useInstWidth="0" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" textOffset="50" numFormat="CIRCLED_DIGIT" charPrIDRef="4294967295" checkable="1">^7</hh:paraHead><hh:paraHead start="1" level="8" align="LEFT" useInstWidth="0" autoIndent="0" widthAdjust="0" textOffsetType="PERCENT" textOffset="0" numFormat="DIGIT" charPrIDRef="0" checkable="0"/><hh:paraHead start="1" level="9" align="LEFT" useInstWidth="0" autoIndent="0" widthAdjust="0" textOffsetType="PERCENT" textOffset="0" numFormat="DIGIT" charPrIDRef="0" checkable="0"/><hh:paraHead start="1" level="10" align="LEFT" useInstWidth="0" autoIndent="0" widthAdjust="0" textOffsetType="PERCENT" textOffset="0" numFormat="DIGIT" charPrIDRef="0" checkable="0"/></hh:numbering></hh:numberings>'


# ----------------------------------------------------------------- 원고 읽기
def read_docx(path):
    """워드 파일을 (종류, 글) 목록으로. 표준 라이브러리만 사용."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8")
    out = []
    for p in re.findall(r"<w:p[ >].*?</w:p>", xml, flags=re.S):
        style = re.search(r'<w:pStyle w:val="([^"]+)"', p)
        style = style.group(1).lower() if style else ""
        text = "".join(re.findall(r"<w:t(?: [^>]*)?>(.*?)</w:t>", p, flags=re.S))
        text = (text.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"')
                .replace("&apos;", "'").replace("&amp;", "&")).strip()
        if not text:
            continue
        if style in ("heading1", "1", "title") or style.startswith("heading1"):
            out.append(("chapter", text))
        elif style in ("heading2", "2") or style.startswith("heading2"):
            out.append(("sub", text))
        else:
            out.append(classify(text))
    return out


def classify(line):
    s = re.sub(r"\*\*(.+?)\*\*", r"\1", line.strip())   # 마크다운 굵게 표시(**)는 지운다
    if re.fullmatch(r"(\*\s*){3,}|-{3,}", s):
        return ("break", "*  *  *")
    if s.startswith("## "):
        return ("sub", s[3:].strip())
    if s.startswith("# "):
        return ("chapter", s[2:].strip())
    if s.startswith(">"):
        return ("box", s.lstrip(">").strip())
    return ("body", s)


def read_text(path):
    for enc in ("utf-8-sig", "cp949"):
        try:
            with open(path, encoding=enc) as f:
                raw = f.read()
            break
        except UnicodeDecodeError:
            continue
    else:
        sys.exit("원고 글자를 읽지 못했습니다. 메모장에서 'UTF-8'로 다시 저장해 주세요.")
    return [classify(l) for l in raw.splitlines() if l.strip()]


def read_manuscript(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return read_docx(path)
    if ext in (".txt", ".md", ".markdown"):
        return read_text(path)
    if ext in (".hwp", ".hwpx"):
        sys.exit("한글 원고는 한글에서 '다른 이름으로 저장 → 워드(.docx)' 또는 '텍스트(.txt)'로 저장한 뒤 넣어 주세요.")
    sys.exit(f"지원하지 않는 원고 형식입니다: {ext} (txt·md·docx만 됩니다)")


# ----------------------------------------------------------------- header.xml
def char_pr(i, pt, font, bold=False, ratio=100, spacing=0):
    h = round(pt * 100)
    refs = " ".join(f'{k}="{font}"' for k in ["hangul", "latin", "hanja", "japanese", "other", "symbol", "user"])
    same = lambda v: " ".join(f'{k}="{v}"' for k in ["hangul", "latin", "hanja", "japanese", "other", "symbol", "user"])
    return (f'<hh:charPr id="{i}" height="{h}" textColor="#000000" shadeColor="none" useFontSpace="0" '
            f'useKerning="0" symMark="NONE" borderFillIDRef="2"><hh:fontRef {refs}/><hh:ratio {same(ratio)}/>'
            f'<hh:spacing {same(spacing)}/><hh:relSz {same(100)}/><hh:offset {same(0)}/>'
            + ("<hh:bold/>" if bold else "") +
            '<hh:underline type="NONE" shape="SOLID" color="#000000"/><hh:strikeout shape="NONE" color="#000000"/>'
            '<hh:outline type="NONE"/><hh:shadow type="NONE" color="#B2B2B2" offsetX="10" offsetY="10"/></hh:charPr>')


def para_pr(i, align="JUSTIFY", indent=0, left=0, right=0, prev=0, nxt=0, keep_next=0, border=1, boff=0, line=None):
    m = (f'<hh:margin><hc:intent value="{indent}" unit="HWPUNIT"/><hc:left value="{left}" unit="HWPUNIT"/>'
         f'<hc:right value="{right}" unit="HWPUNIT"/><hc:prev value="{prev}" unit="HWPUNIT"/>'
         f'<hc:next value="{nxt}" unit="HWPUNIT"/></hh:margin>'
         f'<hh:lineSpacing type="PERCENT" value="{line or LINE_PCT}" unit="HWPUNIT"/>')
    return (f'<hh:paraPr id="{i}" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="1" '
            f'suppressLineNumbers="0" checked="0"><hh:align horizontal="{align}" vertical="BASELINE"/>'
            f'<hh:heading type="NONE" idRef="0" level="0"/>'
            f'<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="KEEP_WORD" widowOrphan="1" '
            f'keepWithNext="{keep_next}" keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/>'
            f'<hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
            f'<hp:switch><hp:case hp:required-namespace="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">{m}</hp:case>'
            f'<hp:default>{m}</hp:default></hp:switch>'
            f'<hh:border borderFillIDRef="{border}" offsetLeft="{boff}" offsetRight="{boff}" offsetTop="{boff}" '
            f'offsetBottom="{boff}" connect="0" ignoreMargin="0"/></hh:paraPr>')


def border_fill(i, line="NONE", fill=False):
    b = lambda side: f'<hh:{side} type="{line}" width="0.12 mm" color="#000000"/>'
    return (f'<hh:borderFill id="{i}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
            '<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
            + b("leftBorder") + b("rightBorder") + b("topBorder") + b("bottomBorder") +
            '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>'
            + ('<hc:fillBrush><hc:winBrush faceColor="none" hatchColor="#999999" alpha="0"/></hc:fillBrush>' if fill else "")
            + '</hh:borderFill>')


# 글자 모양 번호
C_BODY, C_CHAP, C_SUB, C_BOX, C_PNUM, C_TITLE, C_AUTHOR = range(7)
# 문단 모양 번호
P_BODY, P_CHAP, P_SUB, P_BOX, P_CENTER, P_TITLE, P_FOOT_L, P_FOOT_R = range(8)


def header_xml():
    fontfaces = "".join(
        f'<hh:fontface lang="{lang}" fontCnt="{len(FONTS)}">' + "".join(
            f'<hh:font id="{i}" face="{f}" type="TTF" isEmbedded="0"><hh:typeInfo familyType="FCAT_GOTHIC" '
            f'weight="6" proportion="0" contrast="0" strokeVariation="1" armStyle="1" letterform="1" '
            f'midline="1" xHeight="1"/></hh:font>' for i, f in enumerate(FONTS)) + "</hh:fontface>"
        for lang in LANGS)
    body = dict(ratio=BODY_RATIO, spacing=BODY_SPACING)
    chars = [char_pr(C_BODY, BODY_PT, 0, **body), char_pr(C_CHAP, 16, 1, True), char_pr(C_SUB, 12, 1, True),
             char_pr(C_BOX, BODY_PT - 0.5, 0, **body), char_pr(C_PNUM, FOOT_PT, 0), char_pr(C_TITLE, 22, 1, True),
             char_pr(C_AUTHOR, 12, 0)]
    ind = round(BODY_PT * 100)  # 첫 줄 한 글자 들여쓰기
    paras = [para_pr(P_BODY, indent=ind),
             para_pr(P_CHAP, align="LEFT", prev=round(30 * MM), nxt=round(12 * MM), keep_next=1),
             para_pr(P_SUB, align="LEFT", prev=round(6 * MM), nxt=round(2 * MM), keep_next=1),
             para_pr(P_BOX, left=round(4 * MM), right=round(4 * MM), prev=round(3 * MM), nxt=round(3 * MM),
                     border=3, boff=round(2.5 * MM)),
             para_pr(P_CENTER, align="CENTER", prev=round(3 * MM), nxt=round(3 * MM)),
             para_pr(P_TITLE, align="CENTER", prev=round(50 * MM), nxt=round(10 * MM)),
             para_pr(P_FOOT_L, align="LEFT", line=100), para_pr(P_FOOT_R, align="RIGHT", line=100)]
    styles = [("바탕글", "Normal", P_BODY, C_BODY), ("장 제목", "Chapter", P_CHAP, C_CHAP),
              ("소제목", "Subheading", P_SUB, C_SUB), ("상자 글", "Box", P_BOX, C_BOX),
              ("가운데", "Center", P_CENTER, C_BODY), ("책 제목", "Book Title", P_TITLE, C_TITLE)]
    style_xml = "".join(
        f'<hh:style id="{i}" type="PARA" name="{n}" engName="{e}" paraPrIDRef="{p}" charPrIDRef="{c}" '
        f'nextStyleIDRef="0" langID="1042" lockForm="0"/>' for i, (n, e, p, c) in enumerate(styles))
    return (XML + f'<hh:head {NS} version="1.4" secCnt="1">'
            '<hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/><hh:refList>'
            f'<hh:fontfaces itemCnt="{len(LANGS)}">{fontfaces}</hh:fontfaces>'
            f'<hh:borderFills itemCnt="3">{border_fill(1)}{border_fill(2, fill=True)}{border_fill(3, "SOLID")}</hh:borderFills>'
            f'<hh:charProperties itemCnt="{len(chars)}">{"".join(chars)}</hh:charProperties>'
            '<hh:tabProperties itemCnt="1"><hh:tabPr id="0" autoTabLeft="0" autoTabRight="0"/></hh:tabProperties>'
            + NUMBERINGS +
            f'<hh:paraProperties itemCnt="{len(paras)}">{"".join(paras)}</hh:paraProperties>'
            f'<hh:styles itemCnt="{len(styles)}">{style_xml}</hh:styles>'
            '</hh:refList><hh:compatibleDocument targetProgram="HWP201X"><hh:layoutCompatibility/>'
            '</hh:compatibleDocument><hh:docOption><hh:linkinfo path="" pageInherit="1" footnoteInherit="0"/>'
            '</hh:docOption><hh:trackchageConfig flags="56"/></hh:head>')


# ----------------------------------------------------------------- section0.xml
STYLE_OF = {P_BODY: 0, P_CHAP: 1, P_SUB: 2, P_BOX: 3, P_CENTER: 4, P_TITLE: 5, P_FOOT_L: 0, P_FOOT_R: 0}
_CTRL_ID = [1000]


def footer_ctrl(page_type, text):
    """꼬리말 조판 부호. EVEN = 짝수(왼쪽) 쪽: 쪽 번호 + 글, ODD = 홀수(오른쪽) 쪽: 글 + 쪽 번호(오른쪽 정렬).
    장 제목 문단마다 ODD 꼬리말을 새로 넣으면 그 쪽부터 장 제목이 바뀐다."""
    _CTRL_ID[0] += 1
    num = ('<hp:ctrl><hp:autoNum num="1" numType="PAGE"><hp:autoNumFormat type="DIGIT" userChar="" '
           'prefixChar="" suffixChar="" supscript="0"/></hp:autoNum></hp:ctrl>')
    t = f'<hp:t>{escape(text)}</hp:t>' if text else ''
    gap = '<hp:t>    </hp:t>' if text else ''
    inner = (num + gap + t) if page_type == "EVEN" else (t + gap + num)
    ppr = P_FOOT_L if page_type == "EVEN" else P_FOOT_R
    width = PAGE_W - M_IN - M_OUT
    return (f'<hp:ctrl><hp:footer id="{_CTRL_ID[0]}" applyPageType="{page_type}">'
            f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="BOTTOM" linkListIDRef="0" '
            f'linkListNextIDRef="0" textWidth="{width}" textHeight="{M_FOOT}" hasTextRef="0" hasNumRef="0">'
            f'<hp:p id="0" paraPrIDRef="{ppr}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="{C_PNUM}">{inner}</hp:run></hp:p></hp:subList></hp:footer></hp:ctrl>')


# 제목 쪽에는 꼬리말(쪽 번호)을 감춘다
PAGE_HIDING = ('<hp:ctrl><hp:pageHiding hideHeader="0" hideFooter="1" hideMasterPage="0" hideBorder="0" '
               'hideFill="0" hidePageNum="1"/></hp:ctrl>')


def sec_pr():
    note = ('<hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
            '<hp:noteLine length="-1" type="SOLID" width="0.1 mm" color="#000000"/>'
            '<hp:noteSpacing betweenNotes="850" belowLine="567" aboveLine="567"/>'
            '<hp:numbering type="CONTINUOUS" newNum="1"/>')
    pbf = "".join(f'<hp:pageBorderFill type="{t}" borderFillIDRef="1" textBorder="PAPER" headerInside="0" '
                  f'footerInside="0" fillArea="PAPER"><hp:offset left="1417" right="1417" top="1417" bottom="1417"/>'
                  f'</hp:pageBorderFill>' for t in ("BOTH", "EVEN", "ODD"))
    return ('<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" tabStopVal="4000" '
            'tabStopUnit="HWPUNIT" outlineShapeIDRef="1" memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0">'
            '<hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0"/>'
            '<hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/>'
            '<hp:visibility hideFirstHeader="0" hideFirstFooter="0" hideFirstMasterPage="0" border="SHOW_ALL" '
            'fill="SHOW_ALL" hideFirstPageNum="0" hideFirstEmptyLine="0" showLineNumber="0"/>'
            '<hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>'
            f'<hp:pagePr landscape="WIDELY" width="{PAGE_W}" height="{PAGE_H}" gutterType="LEFT_RIGHT">'
            f'<hp:margin header="{M_HEAD}" footer="{M_FOOT}" gutter="0" left="{M_IN}" right="{M_OUT}" '
            f'top="{M_TOP}" bottom="{M_BOT}"/></hp:pagePr>'
            f'<hp:footNotePr>{note}<hp:placement place="EACH_COLUMN" beneathText="0"/></hp:footNotePr>'
            f'<hp:endNotePr>{note}<hp:placement place="END_OF_DOCUMENT" beneathText="0"/></hp:endNotePr>'
            f'{pbf}</hp:secPr>')


def para(pid, ppr, cpr, text, page_break=False, first=False, ctrls=""):
    head = ""
    if first:
        head = (f'<hp:run charPrIDRef="{cpr}">{sec_pr()}'
                '<hp:ctrl><hp:colPr id="" type="NEWSPAPER" layout="LEFT" colCount="1" sameSz="1" sameGap="0"/></hp:ctrl>'
                f'{ctrls}</hp:run>')
    elif ctrls:
        head = f'<hp:run charPrIDRef="{cpr}">{ctrls}</hp:run>'
    body = f'<hp:run charPrIDRef="{cpr}"><hp:t>{escape(text)}</hp:t></hp:run>' if text else f'<hp:run charPrIDRef="{cpr}"/>'
    return (f'<hp:p id="{pid}" paraPrIDRef="{ppr}" styleIDRef="{STYLE_OF[ppr]}" pageBreak="{1 if page_break else 0}" '
            f'columnBreak="0" merged="0">{head}{body}</hp:p>')


def section_xml(items, title=None, author=None):
    out, pid = [], 0
    blocks = []          # (문단 모양, 글자 모양, 글, 새 쪽, 붙일 조판 부호)
    book = title or ""
    if title:
        blocks.append((P_TITLE, C_TITLE, title, False, PAGE_HIDING))
        if author:
            blocks.append((P_CENTER, C_AUTHOR, author, False, ""))
    seen_chapter = False
    n_title = len(blocks)  # 제목 쪽 문단 수: 본문 첫 문단은 새 쪽에서 시작
    for kind, text in items:
        if kind == "chapter":
            brk = bool(blocks)  # 맨 처음이 아니면 새 쪽에서 시작
            # 홀수 쪽 꼬리말을 이 장 제목으로 바꾼다
            blocks.append((P_CHAP, C_CHAP, text, brk, footer_ctrl("ODD", text)))
            seen_chapter = True
        elif kind == "sub":
            blocks.append((P_SUB, C_SUB, text, False, ""))
        elif kind == "box":
            blocks.append((P_BOX, C_BOX, text, False, ""))
        elif kind == "break":
            blocks.append((P_CENTER, C_BODY, text, False, ""))
        else:
            blocks.append((P_BODY, C_BODY, text, False, ""))
    if not blocks:
        sys.exit("원고에 글이 없습니다.")
    if n_title and len(blocks) > n_title:
        b = blocks[n_title]
        blocks[n_title] = b[:3] + (True,) + b[4:]
    # 첫 문단에 짝수 쪽 꼬리말(책 제목)과, 장 제목이 나오기 전까지 쓸 홀수 쪽 꼬리말(책 제목)을 단다
    p0 = blocks[0]
    first_ctrls = footer_ctrl("EVEN", book) + ("" if p0[0] == P_CHAP else footer_ctrl("ODD", book)) + p0[4]
    blocks[0] = p0[:4] + (first_ctrls,)
    for i, (ppr, cpr, text, brk, ctrls) in enumerate(blocks):
        out.append(para(pid, ppr, cpr, text, page_break=brk, first=(i == 0), ctrls=ctrls))
        pid += 1
    return XML + f'<hs:sec {NS}>' + "".join(out) + "</hs:sec>", seen_chapter


# ----------------------------------------------------------------- 묶기
def write_hwpx(path, header, section, preview, title):
    content = (XML + f'<opf:package {NS} version="" unique-identifier="" id=""><opf:metadata>'
               f'<opf:title>{escape(title or "")}</opf:title><opf:language>ko</opf:language></opf:metadata>'
               '<opf:manifest><opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>'
               '<opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>'
               '<opf:item id="settings" href="settings.xml" media-type="application/xml"/></opf:manifest>'
               '<opf:spine><opf:itemref idref="header" linear="no"/><opf:itemref idref="section0" linear="no"/>'
               '</opf:spine></opf:package>')
    files = [
        ("mimetype", "application/hwp+zip", zipfile.ZIP_STORED),
        ("version.xml", XML + '<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" '
         'tagetApplication="WORDPROCESSOR" major="5" minor="1" micro="0" buildNumber="1" os="1" '
         'xmlVersion="1.4" application="Hancom Office Hangul" appVersion="11, 0, 0, 0 WIN32LEWindows_10"/>',
         zipfile.ZIP_STORED),
        ("Contents/header.xml", header, zipfile.ZIP_DEFLATED),
        ("Contents/section0.xml", section, zipfile.ZIP_DEFLATED),
        ("Preview/PrvText.txt", preview[:1000], zipfile.ZIP_DEFLATED),
        ("settings.xml", XML + '<ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" '
         'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0">'
         '<ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/></ha:HWPApplicationSetting>', zipfile.ZIP_DEFLATED),
        ("META-INF/container.rdf", XML + '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
         '<rdf:Description rdf:about=""><ns0:hasPart xmlns:ns0="http://www.hancom.co.kr/hwpml/2016/meta/pkg#" '
         'rdf:resource="Contents/header.xml"/></rdf:Description><rdf:Description rdf:about="Contents/header.xml">'
         '<rdf:type rdf:resource="http://www.hancom.co.kr/hwpml/2016/meta/pkg#HeaderFile"/></rdf:Description>'
         '<rdf:Description rdf:about=""><ns0:hasPart xmlns:ns0="http://www.hancom.co.kr/hwpml/2016/meta/pkg#" '
         'rdf:resource="Contents/section0.xml"/></rdf:Description><rdf:Description rdf:about="Contents/section0.xml">'
         '<rdf:type rdf:resource="http://www.hancom.co.kr/hwpml/2016/meta/pkg#SectionFile"/></rdf:Description>'
         '<rdf:Description rdf:about=""><rdf:type rdf:resource="http://www.hancom.co.kr/hwpml/2016/meta/pkg#Document"/>'
         '</rdf:Description></rdf:RDF>', zipfile.ZIP_DEFLATED),
        ("Contents/content.hpf", content, zipfile.ZIP_DEFLATED),
        ("META-INF/container.xml", XML + '<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container" '
         'xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf"><ocf:rootfiles>'
         '<ocf:rootfile full-path="Contents/content.hpf" media-type="application/hwpml-package+xml"/>'
         '<ocf:rootfile full-path="Preview/PrvText.txt" media-type="text/plain"/>'
         '<ocf:rootfile full-path="META-INF/container.rdf" media-type="application/rdf+xml"/>'
         '</ocf:rootfiles></ocf:container>', zipfile.ZIP_DEFLATED),
        ("META-INF/manifest.xml", XML + '<odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
         zipfile.ZIP_DEFLATED),
    ]
    with zipfile.ZipFile(path, "w") as z:
        for name, data, comp in files:
            z.writestr(zipfile.ZipInfo(name), data.encode("utf-8"), compress_type=comp)


def main():
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass
    ap = argparse.ArgumentParser(description="원고를 에듀포털 서식(A5 흑백) 인쇄용 한글 파일(.hwpx)로 만듭니다.")
    ap.add_argument("원고", help="원고 파일(.txt / .md / .docx)")
    ap.add_argument("--제목", dest="title", help="책 제목(넣으면 첫 쪽에 제목 쪽을 만듭니다)")
    ap.add_argument("--저자", dest="author", help="지은이 이름")
    ap.add_argument("--출력", dest="out", help="저장할 파일 이름(기본: 원고이름_인쇄용.hwpx)")
    ap.add_argument("--본문글꼴", dest="body_font", default=FONTS[0], help="본문 글꼴 이름(기본: KoPubWorld바탕체 Light)")
    ap.add_argument("--제목글꼴", dest="head_font", default=FONTS[1], help="장 제목·소제목 글꼴 이름(기본: KoPubWorld바탕체 Bold)")
    ap.add_argument("--안쪽", dest="inner", type=float, default=28, help="안쪽(책 접히는 쪽) 여백 mm(기본 28)")
    ap.add_argument("--바깥", dest="outer", type=float, default=23, help="바깥쪽 여백 mm(기본 23)")
    a = ap.parse_args()
    FONTS[0], FONTS[1] = a.body_font, a.head_font
    global M_IN, M_OUT
    M_IN, M_OUT = round(a.inner * MM), round(a.outer * MM)
    missing = [f for f in dict.fromkeys(FONTS) if not font_installed(f)]

    items = read_manuscript(a.원고)
    out = a.out or os.path.splitext(a.원고)[0] + "_인쇄용.hwpx"
    section, has_chapter = section_xml(items, a.title, a.author)
    preview = "\n".join(t for _, t in items)
    write_hwpx(out, header_xml(), section, preview, a.title)

    chars = sum(len(t) for _, t in items)
    n = {k: sum(1 for kk, _ in items if kk == k) for k in ("chapter", "sub", "box", "body")}
    pages = round(chars / 590 + n["chapter"] * 0.6 + (1 if a.title else 0))  # A5·10.5pt·200% 기준 어림
    print(f"완성: {out}")
    print(f"  장 {n['chapter']}개 · 소제목 {n['sub']}개 · 상자 {n['box']}개 · 본문 문단 {n['body']}개")
    print(f"  글자 수 {chars:,}자 → 예상 약 {pages}쪽 (정확한 쪽수는 한글에서 열어 확인)")
    print(f"  글꼴 본문 {FONTS[0]} · 제목 {FONTS[1]} / 여백 안쪽 {a.inner:g}mm · 바깥 {a.outer:g}mm")
    if missing:
        print(f"  주의: 이 컴퓨터에 '{', '.join(missing)}' 글꼴이 없습니다. 한글에서 다른 글꼴로 바뀌어 보입니다. "
              "글꼴을 설치하거나 인쇄소에는 PDF로 넘겨 주세요.")
    if not has_chapter:
        print("  알림: '# 장 제목' 줄이 없습니다. 장마다 새 쪽에서 시작하게 하려면 '# '로 시작하는 줄을 넣어 주세요.")
    if pages >= 250:
        print("  주의: 예상 쪽수가 250쪽을 넘습니다. 모임 출간 기준은 250쪽 미만입니다.")


if __name__ == "__main__":
    main()
