"""시험용 작은 HWPX를 만든다. 학교 이름과 사업은 모두 가상이다."""
from pathlib import Path
import sys
import zipfile

import pytest

sys.path.insert(0, str(Path(__file__).parents[1]/'scripts'))
from hwpx import P, Book  # noqa: E402

NS = ('xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" '
      'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" '
      'xmlns:opf="http://www.idpf.org/2007/opf/"')
SEC = ('<hp:secPr masterPageCnt="0"><hp:pagePr width="59528" height="84188"><hp:margin left="5669" right="5669"/></hp:pagePr>'
       '</hp:secPr>')
COL = '<hp:ctrl><hp:colPr type="NEWSPAPER" colCount="1"/></hp:ctrl>'


def p(text='', char=0, para=0, extra='', raw=''):
    """글 문단. raw를 주면 run 안에 그대로 넣는다."""
    body = raw or (f'<hp:t>{text}</hp:t>' if text else '')
    return (f'<hp:p id="0" paraPrIDRef="{para}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">{extra}'
            f'<hp:run charPrIDRef="{char}">{body}</hp:run>'
            '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000"/></hp:linesegarray></hp:p>')


def box(text, char=2):
    return p(raw=f'<hp:rect><hp:drawText><hp:subList>{p(text, char)}</hp:subList></hp:drawText></hp:rect>')


def tbl(rows, char=0, spans=None, height=1000):
    """rows는 글 목록. spans는 {(행, 열): 행 병합 수}. 병합에 가려진 칸은 rows에 None으로 둔다."""
    spans, body = spans or {}, ''
    for r, row in enumerate(rows):
        body += '<hp:tr>'
        for c, value in enumerate(row):
            if value is None:
                continue
            n = spans.get((r, c), 1)
            inner = value if value.startswith('<hp:p') else p(value, char)
            body += (f'<hp:tc hasMargin="0" borderFillIDRef="1"><hp:subList>{inner}</hp:subList><hp:cellAddr colAddr="{c}" rowAddr="{r}"/>'
                     f'<hp:cellSpan colSpan="1" rowSpan="{n}"/><hp:cellSz width="9000" height="{height*n}"/>'
                     '<hp:cellMargin left="0" right="0" top="0" bottom="0"/></hp:tc>')
        body += '</hp:tr>'
    return (f'<hp:tbl id="1" rowCnt="{len(rows)}" colCnt="{len(rows[0])}" borderFillIDRef="1"><hp:sz width="27000" height="{height*len(rows)}"/>'
            f'<hp:inMargin left="100" right="100" top="0" bottom="0"/>{body}</hp:tbl>')


def table(rows, char=0, spans=None, height=1000):
    return p(raw=tbl(rows, char, spans, height))


def picture(name):
    return p(raw=f'<hp:pic><hc:img binaryItemIDRef="{name}"/></hp:pic>')


def write(path, sections, pictures=('image1',), fonts=('가상체', '표체'), numbers=()):
    # numbers는 문단 모양 2번부터 차례로 쓸 자동 번호의 (목록, 수준). 수준 2는 '가.', 3은 '1)', 4는 '가)'다
    # 글자 모양 0 본문 11pt, 1 사업 제목 14pt, 2 부서 표지 24pt, 3 묶음 제목 16pt
    chars = ''.join(f'<hh:charPr id="{i}" height="{h}" textColor="#000000"><hh:fontRef hangul="0" latin="0"/></hh:charPr>'
                    for i, h in enumerate((1100, 1400, 2400, 1600)))
    shapes = [('NONE', 0, 0, 170), ('NUMBER', 1, 0, 160), *(('NUMBER', ref, level, 160) for ref, level in numbers)]
    paras = ''.join(f'<hh:paraPr id="{i}" tabPrIDRef="0"><hh:heading type="{t}" idRef="{ref}" level="{level}"/><hh:lineSpacing type="PERCENT" value="{v}"/>'
                    f'</hh:paraPr>' for i, (t, ref, level, v) in enumerate(shapes))
    looks = ''.join(f'<hh:paraHead level="{n}" start="1" numFormat="{kind}">{look}</hh:paraHead>' for n, kind, look in
                    ((1, 'DIGIT', '^1.'), (2, 'DIGIT', '^2.'), (3, 'HANGUL_SYLLABLE', '^3.'), (4, 'DIGIT', '^4)'), (5, 'HANGUL_SYLLABLE', '^5)')))
    lists = list(dict.fromkeys([1, *(ref for ref, _ in numbers)]))
    faces = ''.join(f'<hh:fontface lang="{g}">' + ''.join(f'<hh:font id="{i}" face="{f}"/>' for i, f in enumerate(fonts)) + '</hh:fontface>'
                    for g in ('HANGUL', 'LATIN'))
    head = (f'<hh:head {NS} secCnt="{len(sections)}"><hh:refList><hh:fontfaces>{faces}</hh:fontfaces><hh:borderFills itemCnt="1">'
            f'<hh:borderFill id="1"/></hh:borderFills><hh:charProperties itemCnt="4">{chars}</hh:charProperties>'
            f'<hh:numberings itemCnt="{len(lists)}">' + ''.join(f'<hh:numbering id="{n}" start="1">{looks}</hh:numbering>' for n in lists) + '</hh:numberings>'
            f'<hh:paraProperties itemCnt="{len(shapes)}">{paras}</hh:paraProperties></hh:refList></hh:head>')
    items = ''.join(f'<opf:item id="section{i}" href="Contents/section{i}.xml"/>' for i in range(len(sections)))
    items += ''.join(f'<opf:item id="{n}" href="BinData/{n}.png" media-type="image/png" isEmbeded="1"/>' for n in pictures)
    hpf = (f'<opf:package {NS}><opf:metadata><opf:title>비밀 제목</opf:title><opf:language>ko</opf:language></opf:metadata><opf:manifest>'
           f'<opf:item id="header" href="Contents/header.xml"/>{items}<opf:item id="settings" href="settings.xml"/></opf:manifest><opf:spine>'
           + ''.join(f'<opf:itemref idref="section{i}"/>' for i in range(len(sections))) + '</opf:spine></opf:package>')
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('mimetype', 'application/hwp+zip', compress_type=zipfile.ZIP_STORED)
        z.writestr('version.xml', '<v/>')
        z.writestr('Contents/header.xml', head)
        for i, body in enumerate(sections):
            z.writestr(f'Contents/section{i}.xml', f'<hs:sec {NS}>{"".join(body)}</hs:sec>')
        z.writestr('Contents/content.hpf', hpf)
        z.writestr('settings.xml', '<s><CaretPosition listIDRef="3" paraIDRef="9" pos="4"/></s>')
        z.writestr('Preview/PrvText.txt', '전체 문서 미리보기')
        for n in pictures:
            z.writestr(f'BinData/{n}.png', n.encode())
    return path


def first(text='', col=COL):
    """구역의 첫 문단. 용지와 단 설정이 들어 있다."""
    return p(text, extra=f'<hp:run charPrIDRef="0">{SEC}{col}</hp:run>')


@pytest.fixture
def school(tmp_path):
    """부서 표지, 묶음 제목, 사업 제목, 본문이 차례로 있는 가상 계획서."""
    def title(code, name, who='담당'):
        return table([[code, name, who]], 1)

    def group(code, name, dept):
        return table([[code, name, dept]], 3)

    body = [
        first('가상 교육계획'),                                                   # 0
        table([['차례', '쪽'], ['별빛 관찰', '3'], ['숲길 걷기', '5']]),              # 1
        box('하늘부'),                                                          # 2
        group('1-1', '탐구하는 학교', '하늘부'),                                    # 3
        title('1-1-1-1', '별빛 관찰'), p('밤하늘을 관찰한다.', para=1), p('연 2회 운영한다.', para=1),   # 4 5 6
        title('1-1-1-2', '구름 기록'), p('구름을 날마다 기록한다.', para=1),              # 7 8
        box('숲부'),                                                           # 9
        group('2-1', '걷는 학교', '숲부'),                                        # 10
        title('2-1-1-1', '숲길 걷기'), p('숲길을 걷는다.', para=1),                   # 11 12
        table([['구분', '시기', '횟수'], ['봄', '4월', '1회'], ['가을', '10월', '1회']]),   # 13
        group('1-1', '탐구하는 학교', '숲부'),                                      # 14
        title('1-1-2-1', '나무 이름표'), p('나무에 이름표를 단다.', para=1),              # 15 16
        p('부록', 2), p('규정', 0),                                             # 17 18
    ]
    return write(tmp_path/'계획서.hwpx', [body])


def put_on_pages(path, tops):
    """문단마다 쪽 안의 세로 위치를 적어, 0인 문단이 쪽의 처음이 되게 한다."""
    book = Book(path)
    for i, q in enumerate(book.tops(0)):
        if (seg := q.find(P+'linesegarray/'+P+'lineseg')) is not None:
            seg.set('vertpos', '0' if i in tops else str(1000*(i+1)))
    path.unlink()
    book.save(path)
