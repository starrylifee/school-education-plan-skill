"""받은 자료(시수 편제, 학교평가 결과)를 계획서의 표에 채운다. 그 학교 표의 칸 모양과 너비는 그대로 두고 글만 바꾼다. 줄이 늘거나 줄면 옆 줄을 본떠 더하거나 뺀다.

  python fill.py 계획서.hwpx --list 시수 이수            그 말 가운데 하나라도 든 표를 주소, 크기, 바로 위의 제목과 함께 보여 준다. 말을 빼면 모든 표
  python fill.py 계획서.hwpx --show 2/131#0 2/135#0      표를 '행,열' 번호와 함께 본다. ↓2는 아래로 두 줄, →3은 옆으로 세 칸 합친 것. ●는 표의 셈법대로 저절로 채워지는 칸
  python fill.py 시수편제.xlsx --show 1학년               받은 자료도 본다(엑셀은 시트 이름, 한글은 표 주소)
  python fill.py 계획서.hwpx --match 시수편제.xlsx --year 2027 --last 작년계획서.hwpx --out 채우기.json
                                                       교과·학년·학기 이름이 맞는 칸을 찾아 채우기.json에 적는다. 한 학년군을 두 해로 적은 표의 지난해 칸은 --last에서 가져온다
  python fill.py 계획서.hwpx 채우기.json 결과.hwpx        채운다. 바뀐 글은 빨간색이다(--color 파란)

채우기.json은 목록이다. 표 하나에 여러 번 적어도 된다. 주소는 모두 고치기 전 계획서의 것이다.
  {"표": "2/131#0", "값": {"2,3": "126", "2,4": "114"}}                               칸 하나씩
  {"표": "2/131#0", "처음": "2,3", "줄": [["126", "114"], ["62", null]]}                네모로 붙이기. 왼쪽 위 칸이 '처음'이고 null은 건너뛴다
  {"표": "2/131#0", "처음": "2,3", "자료": "시수편제.xlsx", "시트": "1학년", "곳": "C5:D13"}   엑셀의 네모를 그대로. 한글 표면 "곳": "0/12#0:2,3-10,4"
  {"표": "0/92#0", "머리": 2, "새줄": [["Ⅰ. 학교자치", "소통이 잘 된다", "…"], [null, "…", "…"]]}   제목 두 줄 아래를 새 줄로 바꾼다. null은 위 칸이나 왼쪽 칸에 합친 자리, "="는 이름이 같은 작년 줄의 그 칸 그대로다
칸 안에서 줄을 나눌 때는 \\n을 적는다. "왜"에 자료 이름을 적으면 기록에 남는다.

합계는 적지 않아도 된다(새줄에는 "="). 작년 표에서 맞아떨어지던 셈(소계=1학기+2학기, 증감=계-기준, 총계=소계의 합)을 찾아 다시 센다. 적은 값이 셈과 다르거나 다시 세지 못한 합계가 있으면 알린다. "셈": false를 적은 표는 세지 않는다.
교과나 학기 이름이 서로 다른 칸으로 옮기려 하면 멈춘다. 이름을 달리 적었을 뿐이면 "이름": false를 적는다.
"""
import argparse
from collections import Counter, defaultdict
import copy
from difflib import SequenceMatcher
from functools import cached_property, lru_cache
from itertools import combinations, pairwise, takewhile
from pathlib import Path
import re
from typing import NamedTuple

import apply
from hwpx import ET, MARKS, P, Book, Problem, cell_text, cells_of, char_heights, cli, load_json, load_workbook, new_path, outer_tables, resolve, save_json, set_cell, squeeze, tables_of, text

NUMBER = re.compile(r'[-+−–△▲]?\s?\d[\d,]*(?:\.\d+)?')
NOTHING = {'', *'-–—−․·・.‧∙⋅•ㆍ○◦*/~'}          # 0 대신 적는 표시
SUBJECT = [('바른생활', '바른생활|바생'), ('슬기로운생활', '슬기로운생활|슬생'), ('즐거운생활', '즐거운생활|즐생'), ('안전한생활', '안전한생활'), ('국어', '국어'), ('도덕', '도덕'), ('사회', '사회'), ('수학', '수학'),
           ('과학', '과학'), ('실과', '실과'), ('체육', '체육'), ('음악', '음악'), ('미술', '미술'), ('영어', '영어'), ('자율', '자율'), ('동아리', '동아리'), ('진로', '진로활동')]
SUM = re.compile(r'(?:계|합|합계|총계|총합|이수\s*시수|본교\s*시수)(?:\s*시수)?\s*$')          # 셈해서 적는 줄이나 열의 이름
TOTAL = re.compile(r'(?:계|합|합계|총계|총합)(?:\s*시수)?\s*$')
GAP = re.compile('증감|편차|증배|차이')
BASE = re.compile('기준|법정|배당|국가')
PLAN = re.compile('학년군|편성|본교|이수')          # 두 해를 더해 적는 열
WEEKLY = re.compile(r'주당|주\s?시수')          # 한 주의 시수. 한 해의 시수를 넣지 않는다
AREAS = ('자율', '동아리', '진로')
WHOLE = '창의적체험활동'
COMMON = re.compile(r'20\d\d|학년도|학년군|학년|학기|계획|예정|소계|합계|총계|총합|시수|시간|연간|편성|주당|이수|본교|기준|법정|배당|국가|증감|편차|교과군|교과|창의적체험활동|창체|구분|[계합군년순]|\d')
SIDE, DOWN = ('옆',), ('위',)          # 왼쪽 칸이나 위 칸에 합친 자리


def plain(s):
    return re.sub('[^가-힣A-Za-z0-9]', '', s)


def common(s):
    """교과 이름이 아니라 학년, 학기, 계, 시수처럼 어느 표에나 있는 말뿐인가"""
    return not COMMON.sub('', plain(s))


def kind(s):
    """적힌 이름이 가리키는 교과나 창체 영역. 둘을 합쳐 적었거나 목록에 없으면 None"""
    s = plain(s)
    if re.search('학교자율|자율시간', s):          # 교과 시수를 덜어 쓰는 학교자율시간. 창체의 자율활동과 다르다
        return '학교자율시간'
    hits = [name for name, way in SUBJECT if re.search(way, s)]
    return hits[0] if len(hits) == 1 else '동아리' if '동아리' in hits else None


def area(s):
    """세 영역을 나누지 않고 '창의적 체험활동' 한 줄로 적은 이름인가"""
    return bool(re.fullmatch('(?:창의적체험활동|창체)(?:시수|시간)?', plain(s)))


def number(s):
    """칸에 적힌 수 하나. 수가 아니거나 둘이면 None"""
    s = s.strip()
    if s in NOTHING:
        return 0
    found = NUMBER.findall(s)
    if len(found) != 1 or re.sub(r'시간|차시|학급|[()\s%회명주일]', '', s.replace(found[0], '', 1)):
        return None
    value = float(re.sub(r'[^\d.]', '', found[0]))
    return -value if found[0][0] in '-−–△▲' else value


def filled(s):
    return s.strip() not in NOTHING and number(s) is not None


MARK = re.compile(r'\s*(?:(\d+(?:-\d+)+\.?)|(\d+)\.|(\d+)\)|(\(\d+\))|([가-하])\.|([가-하])\)|(\([가-하]\))|([①-⑳])|([ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]))')


def headings(above):
    """표 위의 글 가운데 이 표의 제목들(가까운 것부터). 문장과 '※ …'는 빼고, 같은 꼴의 번호가 붙은 앞 제목도 뺀다. '사. 특수학급'의 표를 그 앞의 '바. 6학년'으로 읽지 않는다."""
    out, seen = [], set()
    for t in above:
        if not t or len(t) > 70 or re.match(r'\s*[※*☞•-]', t) or re.search(r'(?:[다요]|[함음임됨])\.?\s*$', t):
            continue
        level = m.lastindex if (m := MARK.match(t)) else 0
        if not level or level not in seen:
            out.append(t)
        seen.add(level)
    return out


class Grid:
    """표 하나를 행과 열로 본다. 합친 칸의 글은 그 칸이 덮는 모든 자리에서 보인다."""

    def __init__(self, name, cells, above=()):
        self.name, self.cells, self.above, self.titles = name, cells, [s for s in above if s], headings(above)          # {(행, 열): (글, 행 수, 열 수)}, 표 바로 위의 글(가까운 것부터), 그 가운데 이 표의 제목
        self.at = {(r+i, c+k): (r, c) for (r, c), (_, h, w) in cells.items() for i in range(h) for k in range(w)}
        self.height, self.width = 1+max((r for r, _ in self.at), default=-1), 1+max((c for _, c in self.at), default=-1)
        self.head = next((r for r in range(self.height) if sum(filled(s) and not re.fullmatch(r'20\d\d', s.strip()) for o in self.row(r) for s in [self.cells[o][0]]) > 1), self.height)          # 제목 줄의 수
        some = {c: [number(self.cells[o][0]) for r in range(self.head, self.height) if (o := self.at.get((r, c))) == (r, c) and filled(self.cells[o][0])] for c in range(self.width)}
        self.names = next((c for c, got in some.items() if got and got != [*range(1, len(got)+1)]), next((c for c, got in some.items() if got), 0))          # 이름이 적힌 열의 수. 1, 2, 3으로 매긴 연번 열은 이름 쪽이다

    def row(self, r):
        return dict.fromkeys(o for c in range(self.width) if (o := self.at.get((r, c))))

    def say(self, r, c):
        return self.cells[o][0] if (o := self.at.get((r, c))) else ''

    def word(self, o, r=0):
        """이름으로 읽을 글. 수나 표시뿐이면 빈 글"""
        s = self.cells[o][0].strip()
        return s if re.search('[가-힣A-Za-z0-9]', s) and (number(s) is None or r < self.head and re.fullmatch(r'20\d\d', s)) else ''

    def left(self, r, c):
        """그 줄의 이름. 가까운 것부터"""
        return [s for o in reversed([*self.row(r)]) if o[1] < c and (s := self.word(o))]

    def ups(self, r, c):
        """그 열의 제목을 가까운 것부터. (이 표의 제목 줄, 그보다 위의 글). 한 시트에 표를 이어 붙였으면 위 표의 제목은 뒤쪽에 든다"""
        own, high, now = [], [], None
        for a in range(r-1, -1, -1):
            o = self.at.get((a, c))
            if o is None or o == now:
                continue
            now = o
            if s := self.word(o, a):
                (high if high or own and own[-1] is None else own).append(s)
            elif own and filled(self.cells[o][0]):          # 제목을 지나 다시 수가 나오면 위의 다른 표다
                own.append(None)
        return [s for s in own if s is not None], high

    def over(self, r, c):
        return self.ups(r, c)[0]

    @cached_property
    def lead(self):
        """{열: 그 열이 딸린 제목의 첫 열}. 제목 한 칸이 두 열을 덮는 표에서는 줄마다 칸이 다르게 나뉘기도 한다."""
        return {c: self.at.get((self.head-1, c), (0, c))[1] for c in range(self.width)}

    def seat(self, r, c):
        """그 줄에서 c열 제목에 딸린 칸"""
        return next((o for k in range(c, self.width) if self.lead[k] == c and (o := self.at.get((r, k))) and o[1] == k), None)

    def role(self, r):
        """그 줄이 기준이나 증감을 적은 줄인가. 교과마다, 학년마다 '기준 / 이수 / 증감'을 줄로 나눠 적기도 한다."""
        own = (self.left(r, self.names) or [''])[0]
        return '증감' if GAP.search(own) else '기준' if BASE.search(own) and not PLAN.search(own) else ''

    @cached_property
    def across(self):
        """교과 이름이 열의 제목에 있는 표인가"""
        rows = [(r, o[1]) for r in range(self.head, self.height) for o in self.row(r) if o[0] == r and filled(self.cells[o][0])]
        return sum(any(map(kind, self.over(*at)[:3])) for at in rows) > sum(any(map(kind, self.left(*at))) for at in rows)

    @cached_property
    def sums(self):
        """소계, 합계 줄"""
        named = {r: re.sub(r'\s', '', ' '.join(dict.fromkeys(self.cells[o][0].strip() for o in self.row(r) if o[1] < self.names))) for r in range(self.head, self.height)}
        if not self.across:
            return [r for r, s in named.items() if SUM.search(s)]
        whose = {r: read(s)[0] for r, s in named.items()}          # 교과가 열인 표의 '이수시수'는 더한 줄이 아니라 그 학년의 시수다. '5학년 | 계' 한 줄뿐이어도 그렇다
        return [r for r, s in named.items() if TOTAL.search(s) and (not whose[r] or any(whose[a] == whose[r] and not self.role(a) for a in named if a < r))]


def from_table(name, tbl, above=()):
    return Grid(name, {at: (cell_text(tc, '\n'), *(int(tc.find(P+'cellSpan').get(k)) for k in ('rowSpan', 'colSpan'))) for at, tc in cells_of(tbl).items()}, above)


def tables_in(book, where=None):
    """계획서의 표마다 (주소, 표, 바로 위의 글들). where는 표 주소들이다."""
    for sec in sorted(book.sections):
        said = []
        for i, p in enumerate(book.tops(sec)):
            for path, tbl in tables_of(p).items():
                name = f'{sec}/{i}#{path}'
                if where is None or name in where:
                    yield name, tbl, said[::-1][:4]
            if (s := ' '.join(text(p).split())) and not outer_tables(p):
                said.append(s)


def sheets_in(path):
    """엑셀의 시트마다 표 하나로"""
    from table import typed
    wb, out = load_workbook(path, data_only=True), {}
    for ws in wb:
        spans, inside = {}, set()
        for m in ws.merged_cells.ranges:
            spans[m.min_row, m.min_col] = m.max_row-m.min_row+1, m.max_col-m.min_col+1
            inside |= {(r, c) for r in range(m.min_row, m.max_row+1) for c in range(m.min_col, m.max_col+1)}-{(m.min_row, m.min_col)}
        cells = {(c.row-1, c.column-1): (typed(c), *spans.get((c.row, c.column), (1, 1))) for row in ws.iter_rows() for c in row if (c.row, c.column) not in inside and (c.value is not None or (c.row, c.column) in spans)}
        if cells:
            out[ws.title] = Grid(ws.title, cells, [ws.title])
    return out


def grids(path):
    if path.lower().endswith('.xlsx'):
        return sheets_in(path)
    return {name: from_table(name, tbl, above) for name, tbl, above in tables_in(Book(path))}


def letters(c):
    s = ''
    while c >= 0:
        s, c = chr(65+c % 26)+s, c//26-1
    return s


def corner(s):
    """'C5' → (4, 2)"""
    m = re.fullmatch(r'\s*\$?([A-Za-z]{1,3})\$?(\d+)\s*', s)
    if not m:
        raise Problem(f"엑셀의 칸 주소를 읽을 수 없습니다. {s!r} (예 C5:D13)")
    c = 0
    for ch in m[1].upper():
        c = c*26+ord(ch)-64
    return int(m[2])-1, c-1


def some_of(rows, n=12):
    return ', '.join(rows[:n])+(f' 외 {len(rows)-n}개' if len(rows) > n else '')


# ── 이름 읽기 ──
def read(s, heading=False):
    """제목 하나에 적힌 (학년, 학기, 해). 없거나 여럿이면 None. heading이면 '2-1. 1학년'의 2-1을 학기로 읽지 않는다"""
    s, grade, half = ' '.join(s.split()), None, None
    if not heading and (m := re.search(r'(?<![\d~∼.-])([1-6])\s?[-–]\s?([12])(?![\d.)]|\s?학년)', s)):
        grade, half = int(m[1]), int(m[2])
    if not half and (m := re.search(r'(?<!\d)([12])\s?학기(?!당)', s)) and not re.search(r'[12]\s*[·,・~∼/+-]\s*[12]\s?학기', s):
        half = int(m[1])
    if not grade and (m := re.search(r'(?<!\d)([1-6])\s?학년(?!군|도)', s)) and not re.search(r'[1-6]\s*(?:학년)?\s*[·,・~∼/+-]\s*[1-6]\s?학년', s):
        grade = int(m[1])
    years = {int(y) for y in re.findall(r'(?<!\d)(20\d\d)(?!\d|\s?개정)', re.sub(r'20\d\d\s?[~∼–-]\s?(?:20)?\d\d(?!\d)', ' ', s))}          # '2026~2027'은 어느 해인지 모른다
    return grade, half, years.pop() if len(years) == 1 else None


def whole(s):
    """한 해의 합을 적는 이름인가"""
    s = plain(s)
    return bool(re.search('[계합]$', s)) or s in ('연간', '연간시수', '총시수')


def term(g, r, c):
    """그 칸의 (학년, 학기, 해). 학기는 1, 2, '계'다. 셈이나 기준을 적은 열이거나 알 수 없으면 None"""
    (own, high), left = g.ups(r, c), g.left(r, c)
    near = own[0] if own else ''
    grade, half, year = read(near)
    if GAP.search(near) or BASE.search(near) or PLAN.search(near) and not grade and not half or g.role(r) or any(map(WEEKLY.search, own)):
        return None
    if g.titles and (re.search('특수', g.titles[0]) or re.search('국가', g.titles[0]) and not re.search('본교|우리|편성|이수', g.titles[0])):          # 특수학급의 표, 국가 기준만 적은 표
        return None
    total = whole(near) and not half
    for s in [*own[1:], *left]:
        a, b, y = read(s)
        grade, half, year = grade or a, half or b, year or y
    for s in high:
        a, _, y = read(s)
        grade, year = grade or a, year or y
    for k, s in enumerate(g.titles):
        a, b, y = read(s, True)
        year = year or (y if k == 0 or a and not grade else None)
        grade, half = grade or a, half or (b if k == 0 else None)
    if not grade:
        return None
    if total or not half and (read(near)[0] or common(near) or kind(near) and g.across):
        half = '계'
    return (grade, half, year) if half else None


class Hour(NamedTuple):
    """시수 한 칸이 무엇의 시수인가. path는 그 줄에 적힌 이름들(가까운 것부터)"""
    grade: int
    half: object
    year: object
    path: tuple
    text: str
    cell: tuple


def hour(g, o):
    """그 칸의 시수가 누구의 것인가. 소계 줄이나 이름을 모르는 줄이면 None"""
    when, names = term(g, *o), g.over(*o)[:1] if g.across else g.left(*o)
    path = tuple(plain(s) for s in names if not common(s))
    if not path and names and area(names[0]) and (g.across or any(plain(g.cells[q][0]) == plain(names[0]) and g.cells[q][1] == g.cells[o][1] for q in g.row(o[0]))):          # 세 영역으로 나누지 않은 창체 줄
        path = (WHOLE,)
    if not when or not path:
        return None
    if SUM.search(plain(names[0])):          # '국어 | 1학기, 2학기, 계'처럼 교과 안에서 더한 줄은 그 교과의 계다
        holder = next(q for q in g.row(o[0]) if plain(g.cells[q][0]) == path[0]) if not common(names[0]) or path else None
        if holder is None or not common(names[0]) or not any('학기' in s for a in range(holder[0], holder[0]+g.cells[holder][1]) for s in g.left(a, o[1])):
            return None
        when = (when[0], '계', when[2])
    return Hour(*when, path, g.cells[o][0].strip(), o)


def key(g, r, c):
    """그 칸의 (학년, 학기, 교과, 해). 모르는 것은 None"""
    names = g.over(r, c)[:1] if g.across else g.left(r, c)
    what = next((k for s in names if (k := kind(s))), None) if not names or not SUM.search(plain(names[0])) else None
    when = term(g, r, c)
    return (when[0], when[1], what, when[2]) if when else (None, None, what, None)


def known(g):
    """표에 적힌 시수들. 빈칸은 빼고 '·'처럼 없음을 적은 칸은 넣는다."""
    return [x for o in sorted(g.cells) if o[0] >= g.head and g.cells[o][0].strip() and number(g.cells[o][0]) is not None and (x := hour(g, o))]


# ── 셈법 ──
class Rule(NamedTuple):
    name: str
    way: tuple          # 다른 표에 옮겨 쓸 수 있는 셈법. ('열', ((열, 곱할 수), …)), ('줄', '묶음'|'전부'|2|3), ('차이', 열)
    cells: list          # [(칸, 곱할 수)]
    more: float
    ok: bool          # 작년 값이 이 셈과 맞았나


def columns_of(g):
    """{열: (갈래, 제목 묶음)}. 갈래는 기준, 증감, 계, 군(두 해를 더한 것), 시수. 묶음은 '2026학년도'처럼 그 열 위에 걸친 칸이다."""
    out = {}
    for c in range(g.names, g.width):
        if g.lead[c] != c:
            continue
        own = g.over(g.head, c)
        last = own[0] if own else ''
        what = '증감' if any(map(GAP.search, own)) else '기준' if BASE.search(last) else '군' if PLAN.search(last) and not any(read(last)[:2]) else '계' if whole(last) else '시수'
        out[c] = what, next((o for r in reversed(range(g.head)) if (o := g.at.get((r, c))) and len({g.lead[k] for k in range(o[1], o[1]+g.cells[o][2])}) > 1), None)
    return out


def time_of(g, c):
    """열의 제목에 적힌 (학년, 해)"""
    some = [read(s) for s in g.over(g.head, c)]
    return next((a for a, _, _ in some if a), None), next((y for _, _, y in some if y), None)


def parts(g, o, way):
    """칸 o를 그 셈으로 셀 때 더할 칸들. 그 줄 밖으로 걸친 칸이 있으면 None"""
    (r, c), h = o, g.cells[o][1]
    if way[0] == '행':
        cells = [(g.seat(r+up, c), k) for up, k in way[1]]
        return cells if all(q for q, _ in cells) else None
    if way[0] in ('열', '차이'):
        rows = range(r, r+h)
        some = [a for a in rows if a not in g.sums] or rows          # 소계 줄까지 한 칸으로 합친 자리에서는 소계를 빼야 두 번 더하지 않는다
        out = []
        for x, k in way[1] if way[0] == '열' else ((way[1], 1),):
            cells = dict.fromkeys(g.seat(a, x) for a in some)
            if None in cells or any(q[0] < r or q[0]+g.cells[q][1] > r+h for q in cells):
                return None
            out += [(q, k) for q in cells]
        return out
    above = [a for a in g.sums if a < r]
    if way[1] == '묶음':
        chosen = {*range(above[-1]+1 if above else g.head, r)}
    else:
        chosen = {a for a in range(g.head, r) if a not in g.sums} if way[1] == '전부' else {*above[-way[1]:]} if len(above) >= way[1] else set()
    cells = dict.fromkeys(q for a in sorted(chosen) if (q := g.seat(a, c) if g.lead[c] == c else (a, c) if (a, c) in g.cells else None))
    for q in cells:
        span = {*range(q[0], q[0]+g.cells[q][1])}
        if r in span or not ({a for a in span if a in g.sums} if way[1] in (2, 3) else {a for a in span if a not in g.sums} or span) <= chosen:
            return None
    return [(q, 1) for q in cells] or None


def rule(g, name, o, way):
    cells = parts(g, o, way)
    if not cells or o in {q for q, _ in cells} or any(number(g.cells[q][0]) is None for q, _ in cells) or number(g.cells[o][0]) is None:
        return None
    if way[0] == '줄' and not any(g.cells[q][0].strip() for q, _ in cells):          # 빈칸만 더한 것은 맞았다고 볼 근거가 아니다
        return None
    return Rule(name, way, cells, 0, abs(sum(k*number(g.cells[q][0]) for q, k in cells)-number(g.cells[o][0])) < .01)


def ways_for(g, cols, c):
    """c열의 값을 셀 만한 셈법들(그럴듯한 것부터), 증감이면 딸린 합계 열, 제목만 보아도 그럴듯한 셈법의 수"""
    what, group = cols[c]
    mine_ = time_of(g, c) if what == '계' else (None, None)          # '5학년(2026) 소계'는 6학년 열을 더한 것이 아니다. 우연히 같은 수가 되기도 한다
    pick = lambda *kinds, near=False: [x for x in cols if x != c and cols[x][0] in kinds and (not near or cols[x][1] == group) and not any(a and b and a != b for a, b in zip(mine_, time_of(g, x), strict=True))]
    if what == '증감':
        base, mine = pick('기준'), [x for x in pick('계', near=True) if x < c][-1:] if group else []
        if mine:
            return [((mine[0], 1), (b, -k)) for b in base for k in (.5, 1)], mine[0], 0
        years = [x for x in pick('증감') if cols[x][1]]
        both = pick('군') or []
        ends = pick('계')
        ways = [*(((x, 1), (b, -1)) for x in both for b in base), *([tuple((x, 1) for x in years)] if len(years) > 1 else []), *((*((x, 1) for x in ends), (b, -1)) for b in base if ends)]
        return ways, (both or [None])[0], len(ways)
    if what not in ('계', '군'):
        return [], None, 0
    run = []          # 바로 왼쪽에 잇닿은 시수 열들. 소계가 끼면 두 번 더하는 셈이 된다
    while cols.get(c-1-len(run), ('',))[0] == '시수':
        run.insert(0, c-1-len(run))
    ends = pick('계')
    lone = [x for x in pick('시수') if not any(cols[x][1] and cols[x][1] == cols[e][1] for e in ends)]
    near = [run[-k:] for k in (2, 3, 4, len(run)) if 1 < k <= len(run)]
    far = [ends, [*ends, *lone], pick('시수')]
    pairs = [list(t) for t in combinations(pick('시수', '계', '군'), 2)]
    some = dict.fromkeys(tuple(t) for t in ([*near, *far] if what == '계' else [*far, *near]) if len(t) > 1)
    return [tuple((x, 1) for x in t) for t in {**some, **dict.fromkeys(map(tuple, pairs))}], None, len(some)


def fits(rules, zero):
    """그 셈이 이 열이나 줄에 맞는가. 맞은 비율, 아니면 None. 0이 아닌 값이 둘은 맞아야 우연이 아니다"""
    good = [ok for ok, _ in rules].count(True)
    real = sum(ok and value != 0 for ok, value in rules)
    return good/len(rules) if good >= 2 and good*2 >= len(rules) and (real >= 2 or real and len(rules) < 4 or zero and good >= 3) else None


def learn(g):
    """작년 표에서 맞아떨어지는 셈. {칸: [Rule]}. 열의 셈(소계=1학기+2학기)과 줄의 셈(총계=소계의 합)을 따로 찾고, 칸마다 작년에 맞던 셈을 앞에 둔다."""
    out, cols = defaultdict(list), columns_of(g)

    def best(name, targets, ways, sure):
        """sure는 다른 줄과 상관없이 믿을 만한 셈법의 수. 나머지는 아무 두 열이나 더해 본 것이라 여러 줄에서 맞아야 한다"""
        found = []
        for n, way in enumerate(ways):
            rules = {o: x for o in targets if (x := rule(g, name, o, way))}
            told = [(x.ok, number(g.cells[o][0])) for o, x in rules.items() if name == '증감' or filled(g.cells[o][0])]          # 증감이 빈칸이면 0이다. 다른 열의 빈칸은 세지 않은 것이다
            if told and (rate := fits(told, name == '증감')) is not None:
                found.append((-rate, n, rules))
        ranked = [rules for _, _, rules in sorted(found, key=lambda t: t[:2])[:3]]
        for o in targets:          # 칸마다 하나만. 두 해의 계가 우연히 같으면 다른 해의 학기를 더해도 맞아 보인다
            some = [rules[o] for rules in ranked if o in rules]
            more = [] if any(x.ok for x in some) or not filled(g.cells[o][0]) or number(g.cells[o][0]) < 20 else [x for way in ways[:sure] if (x := rule(g, name, o, way)) and x.ok]          # 그 칸만 다른 셈으로 맞는다. 작은 수는 우연히도 맞는다
            if some or more:
                out[o].append(next((x for x in [*some, *more] if x.ok), some[0] if some else None))

    for c, (what, _) in cols.items():
        targets = [*dict.fromkeys(o for r in range(g.head, g.height) if (o := g.seat(r, c)) and o[0] == r)]
        ways, total, sure = ways_for(g, cols, c)
        best('증감' if what == '증감' else '합', targets, [('열', w) for w in ways], sure)
        if what == '증감' and total is None:
            total = next(iter([x for x in cols if cols[x][0] == '계'][-1:]), None) if sum(cols[x][0] == '계' for x in cols) == 1 else None
        for o in targets if total is not None else ():          # 기준이 두 교과에 함께 적혀 셈을 찾지 못한 칸. 작년 표의 '계-증감'이 그 교과의 기준이므로 계가 바뀐 만큼 바뀐다
            cells = parts(g, o, ('차이', total))
            if not any(x.ok or near(x, {q: s for q, (s, _, _) in g.cells.items()}, o) for x in out[o]) and cells and g.cells[o][0].strip() and number(g.cells[o][0]) is not None and all(number(g.cells[q][0]) is not None for q, _ in cells) and any(filled(g.cells[q][0]) for q, _ in cells):
                out[o].insert(0, Rule('증감', ('차이', total), cells, number(g.cells[o][0])-sum(number(g.cells[q][0]) for q, _ in cells), True))
    for r in range(g.head, g.height):          # 기준과 이수를 위의 줄에 적은 증감 줄
        if g.role(r) != '증감':
            continue
        above = list(takewhile(lambda a: g.role(a) != '증감', range(r-1, g.head-1, -1)))
        base, plan = next((a for a in above if g.role(a) == '기준'), None), next((a for a in above if not g.role(a) and any(filled(g.cells[q][0]) for q in g.row(a) if q[1] >= g.names)), None)
        if base is not None and plan is not None:
            best('증감', [o for o in g.row(r) if o[0] == r and o[1] >= g.names], [('행', ((plan-r, 1), (base-r, -1)))], 1)
    for r in g.sums:
        best('줄의 합', [o for o in g.row(r) if o[0] == r and g.cells[o][1] == 1 and o[1] >= g.names], [('줄', w) for w in ('묶음', 2, 3, '전부')], 4)
    return {o: sorted(ways, key=lambda x: (not x.ok, x.name != '줄의 합')) for o, ways in out.items() if ways}


def spelled(value, g, o):
    """셈한 수를 그 열에서 적던 꼴로. +를 붙이는지, 0을 무엇으로 적는지, 쉼표를 찍는지"""
    column = [g.cells[q][0].strip() for r in range(g.head, g.height) if g.role(r) == g.role(o[0]) for q in (g.row(r) if g.role(r) else [g.at.get((r, o[1]))]) if q and q[1] >= g.names]          # 증감을 줄로 적은 표에서는 그 줄들의 꼴을 본다
    now = g.cells[o][0] if o in g.cells else ''
    if value == 0:
        zeros = Counter(s for s in column if s in NOTHING or s == '0')
        return now if now.strip() in {*NOTHING, '0'} and o in g.cells else zeros.most_common(1)[0][0] if zeros else '0'
    digits = f'{abs(value):,.1f}'.removesuffix('.0')
    if not any(',' in s for s, _, _ in g.cells.values()):
        digits = digits.replace(',', '')
    minus = next((s[0] for s in column if s[:1] in '−–△▲' and s not in NOTHING), '-')
    new = (minus if value < 0 else '+' if any(s.startswith('+') for s in column) else '')+digits
    found = NUMBER.search(now)
    return now[:found.start()]+new+now[found.end():] if found and number(now) is not None and now.strip() not in NOTHING else new


def leans(g, cols, o, touched):
    """합계나 증감을 적는 칸 o가 바뀐 칸에 딸려 있나"""
    (r, c), (_, h, w), (what, group) = o, g.cells[o], cols.get(g.lead[o[1]], ('', None))
    if r in g.sums and h == 1:
        above = [a for a in g.sums if a < r]
        top = above[-1]+1 if above and r != g.sums[-1] else g.head
        if any(top <= q[0] < r and q[1] < c+w and c < q[1]+g.cells[q][2] for q in touched):
            return True
    if what not in ('계', '군', '증감'):
        return False
    since = max((x for x in cols if x < c and cols[x][0] == '계'), default=g.names-1)          # 묶음 제목이 없으면 앞의 계 다음부터가 이 계의 것이다
    mine = {x for x in cols if x != g.lead[c] and cols[x][0] not in ('기준', '증감') and (what == '군' or what == '증감' and not group or cols[x][1] == group and (group or since < x < c))}
    return any(q[0] < r+h and r < q[0]+g.cells[q][1] and g.lead[q[1]] in mine for q in touched)


def recount(g, given):
    """새로 적은 값에 맞춰 합계를 다시 센다. ({칸: 새 글}, 셈과 어긋나는 것, 다시 세지 못한 것). given은 {칸: 새 글}이다."""
    rules, cols, old = learn(g), columns_of(g), {o: s for o, (s, _, _) in g.cells.items()}
    now, touched, mended = {**old, **given}, {o for o in given if given[o].strip() != old[o].strip()}, {}
    odd = {o for o, some in rules.items() if not any(x.ok for x in some)}          # 작년 값이 어느 셈과도 맞지 않는 칸. 거기에 기댄 '계-증감'도 믿을 수 없다
    sure = lambda x: x.ok and not (x.way[0] == '차이' and any(q in odd for q, _ in x.cells))
    rules = {o: ways for o, some in rules.items() if (ways := [x for x in some if sure(x)] or [x for x in some if x.way[0] != '차이' and near(x, old, o)][:1])}
    gaps = [o for r in range(g.head, g.height) for c, (what, _) in cols.items() if what == '증감' and (o := g.seat(r, c)) and o[0] == r]
    void = {o for o in gaps if not old[o].strip() and o not in given and not any(x.ok for x in rules.get(o, [])) and any(q[0] == o[0] and cols.get(g.lead[q[1]], ('',))[0] in ('시수', '계', '군') for q in touched)} if any(filled(old[o]) for o in gaps) else set()          # 0이라 비워 두었는지 셈하지 않은 것인지 알 수 없는 증감. 거기에 기댄 합도 세지 못한다
    blank = sorted(void)
    while more := {o for o, ways in rules.items() if o not in void and o not in given and all(any(q in void for q, _ in x.cells) for x in ways)}:
        void |= more
    for _ in range(12):
        again = False
        for o, ways in rules.items():
            way = next((x for x in ways if any(q in touched for q, _ in x.cells) and not any(q in void for q, _ in x.cells)), None)
            if o in given or way is None or any(number(now[q]) is None for q, _ in way.cells):
                continue
            value = way.more+sum(k*number(now[q]) for q, k in way.cells)
            if not way.ok and mended.get(o) != value:          # 작년에 틀렸던 칸은 이제 맞는 값이어도 거기에 기댄 칸을 다시 센다
                mended[o], again = value, True
                touched.add(o)
            if abs(number(now[o])-value) > .01:
                now[o], again = spelled(value, g, o), True
                touched.add(o)
        if not again:
            break
    wrong = [f"{o[0]},{o[1]} '{old[o].strip()}' → '{now[o].strip()}': 작년 표에서도 셈과 맞지 않던 칸입니다. 셈한 값을 적었으니 맞는지 보세요" for o in mended if now[o] != old[o]]
    if kept := [f"{o[0]},{o[1]} '{old[o].strip()}'(세면 {ways[0].more+sum(k*number(old[q]) for q, k in ways[0].cells):g})" for o, ways in rules.items() if o in odd and o not in mended and o not in given and old[o].strip()]:
        wrong.append(f'작년 표부터 셈과 달랐고 이번에 바뀔 일이 없어 그대로 둔 칸 {some_of(kept, 6)}')
    for o, ways in rules.items():
        for x in ways:
            if x.ok and any(q in touched for q, _ in [*x.cells, (o, 1)]) and not any(q in void for q, _ in x.cells) and all(number(now[q]) is not None for q, _ in [*x.cells, (o, 1)]):
                value = x.more+sum(k*number(now[q]) for q, k in x.cells)
                if abs(number(now[o])-value) > .01:
                    wrong.append(f"{o[0]},{o[1]} '{now[o].strip()}': {x.name}으로 세면 {value:g} ({' '.join(f'{q[0]},{q[1]}={now[q].strip() or 0}' for q, _ in x.cells[:6])})")
                    break
    stale = {}
    counted = lambda o: any(all(number(now[q]) is not None and q not in stale and q not in void for q, _ in x.cells) for x in rules.get(o, []))
    while more := [o for o in sorted(g.cells) if o[0] >= g.head and o[1] >= g.names and o not in {*given, *stale} and old[o].strip() and number(old[o]) is not None and not counted(o) and leans(g, cols, o, touched)]:          # 다시 세지 못한 칸에 딸린 칸도 다시 세지 못한 것이다
        stale.update({o: f"{o[0]},{o[1]} '{old[o].strip()}'" for o in more})
        touched.update(more)
    if blank:
        wrong.append(f'증감이 비어 있어 그대로 둔 칸 {some_of([f"{r},{c}" for r, c in blank], 12)}. 0이라 비워 둔 것이면 시수가 바뀌었으니 다시 적으세요')
    return {o: s for o, s in now.items() if s != old[o] and o not in given}, list(dict.fromkeys(wrong)), [stale[o] for o in sorted(stale)]


def dark(g, seen):
    """수가 적혀 있는데 무슨 시수인지, 어떻게 셈한 것인지 읽지 못한 칸. 기준 시수는 바뀌지 않으므로 뺀다. seen은 읽은 칸들이다."""
    cols = columns_of(g)
    return [f"{r},{c} '{' '.join(s.split())[:8]}'({(g.left(r, c) or g.over(r, c) or [''])[0][:10]})" for (r, c), (s, _, _) in sorted(g.cells.items())
            if r >= g.head and c >= g.names and filled(s) and (r, c) not in seen and g.role(r) != '기준' and cols.get(g.lead[c], ('',))[0] != '기준' and not any(BASE.search(w) and not PLAN.search(w) for w in g.over(r, c)[:1])]


def near(way, old, o):
    """작년 값이 셈과 조금 달랐나. 많이 다르거나 비워 두었으면 다른 뜻으로 적은 칸이니 덮지 않는다."""
    value = way.more+sum(k*number(old[q]) for q, k in way.cells)
    return bool(old[o].strip()) and abs(number(old[o])-value) <= max(20, .15*abs(value))


# ── 이름으로 맞추기 ──
def pick(pool, path, alone):
    """자료에서 이름이 맞는 것들. 적힌 이름이 모두 같은 것, 가장 가까운 이름이 같은 것, 같은 교과인 것 차례로 본다. 양쪽에 하나뿐일 때만 맞춘다."""
    for n, same in enumerate((lambda p: p == path, lambda p: p[0] == path[0], lambda p: kind(p[0]) and kind(p[0]) == kind(path[0]))):
        if hits := [t for t in pool if same(t[0].path)]:
            return hits if n == 0 or len({x.path for x, *_ in hits}) == 1 and alone(n) else []
    return []


def match(a):
    """교과·학년·학기가 맞는 칸을 찾아 채우기.json에 적는다."""
    book, jobs, excel = Book(a.book), [], a.match.lower().endswith('.xlsx')
    found = [(x, f'{name} {letters(x.cell[1])}{x.cell[0]+1}' if excel else f'{name}:{x.cell[0]},{x.cell[1]}') for name, g in grids(a.match).items() for x in known(g)]
    years = {x.year for x, _ in found}
    if not found:
        raise Problem('자료에서 학년, 학기, 교과 이름을 함께 찾지 못했습니다. --show로 자료를 보고 채우기.json에 네모(처음, 자료, 곳)로 적으세요.')
    if not years & {None, a.year}:
        raise Problem(f"자료에 {a.year}학년도 시수가 없습니다. 자료에 적힌 해는 {', '.join(map(str, sorted(years)))}입니다. --year를 확인하세요.")
    last = [(x, name) for name, tbl, above in tables_in(Book(a.last)) for x in known(from_table(name, tbl, above))] if a.last else []
    shelf = defaultdict(list)          # {(해, 학년, 학기): [(시수, 어디서)]}
    for x, where in found:
        shelf[x.year or a.year, x.grade, x.half].append((x, where))
    for x, where in last:
        if (x.year or a.year-1) == a.year-1:
            shelf['작년', x.grade, x.half].append((x, where))
    used, twice, unread, others, behind, whole_ = set(), [], [], [], 0, {}

    def look(year, x, alone):
        """x 칸에 넣을 (수, 자료의 자리들). 자료에 학기만 있으면 두 학기를 더한다. 없으면 None"""
        def one(half):
            hits = pick(shelf[year, x.grade, half], x.path, alone)
            if len({number(h.text) for h, _ in hits}) > 1:
                twice.append(f'{hits[0][1]}의 {hits[0][0].text}을(를) 쓰고 '+', '.join(f'{w}의 {h.text}' for h, w in hits[1:] if number(h.text) != number(hits[0][0].text))+'은(는) 쓰지 않았습니다')
            return hits
        def areas(half):          # 자료가 창체를 세 영역으로 나눠 적었으면 더한다
            some = [[t for t in shelf[year, x.grade, half] if kind(t[0].path[0]) == name] for name in AREAS]
            return (sum(number(hits[0][0].text) for hits in some), [t for hits in some for t in hits]) if all(len(hits) == 1 for hits in some) else None

        if hits := one(x.half):
            return number(hits[0][0].text), hits
        if x.path == (WHOLE,) and (got := areas(x.half)):
            return got
        if x.half == '계' and (first := one(1)) and (second := one(2)):
            return number(first[0][0].text)+number(second[0][0].text), [*first, *second]
        if x.half == '계' and x.path == (WHOLE,) and (first := areas(1)) and (second := areas(2)):
            return first[0]+second[0], [*first[1], *second[1]]
        return None

    for name, tbl, above in tables_in(book):
        g = from_table(name, tbl, above)
        if not 12 <= g.height*g.width <= 2500:
            continue
        rules = learn(g)
        mine = [x for o in sorted(g.cells) if o[0] >= g.head and o not in rules and (g.cells[o][0].strip() or g.cells[o][1] == 1) and (x := hour(g, o))]
        paths = defaultdict(set)
        for x in mine:
            for n, name_ in ((1, x.path[0]), (2, kind(x.path[0]))):
                paths[x.year, x.grade, x.half, n, name_].add(x.path)
        put, lack, later, some, sizes, words, wild = {}, [], [], set(), [], [], []
        when = defaultdict(set)
        for x in mine:
            when[x.grade].add(x.year)
        cohort = {k for k, some_ in when.items() if len(some_-{None}) > 1 and not any(read(s)[0] for x in mine if x.grade == k for s in g.over(*x.cell))}          # '2학년' 표에 두 학년도를 나란히 적었다. 앞 해의 칸은 그 아이들이 1학년일 때의 것이기도 하다
        took = set()
        for x in mine:
            year = '작년' if x.year == a.year-1 else x.year or a.year
            if year != '작년' and year < a.year-1:
                continue
            if x.grade in cohort and x.year != max(when[x.grade]-{None}):
                if filled(x.text):
                    lack.append(f"{x.cell[0]},{x.cell[1]}({x.year}학년도 {x.path[0]}. 몇 학년 때의 시수인지 표만 보고는 알 수 없음)")
                continue
            got = look(year, x, lambda n, x=x: len(paths[x.year, x.grade, x.half, n, x.path[0] if n == 1 else kind(x.path[0])]) == 1) or (look(a.year-1, x, lambda n: True) if year == '작년' else None)
            if got is None:
                if filled(x.text):
                    (later if year != '작년' and year > a.year else lack).append(f"{x.cell[0]},{x.cell[1]}({x.grade}학년 {half_(x.half)} {x.path[0]})")
                continue
            if number(x.text) is None:          # 교과 이름이나 '영어 6' 같은 글이 적힌 칸. 시간표와 배정표다
                words.append(f"{x.cell[0]},{x.cell[1]} '{' '.join(x.text.split())[:12]}'")
                continue
            value, hits = got
            some.add(kind(x.path[0]) or x.path[0])
            if value and number(x.text):
                sizes.append(value/number(x.text))
            if (was := number(x.text)) and not was/2-17 <= value <= 2*was+17 or not was and value > 102:          # 다른 것을 적은 칸을 시수로 잘못 읽었을 수 있다
                wild.append(f"{x.cell[0]},{x.cell[1]} '{x.text}' → {value:g}({x.path[0]})")
                continue
            took |= {(h, w) for h, w in hits}
            if value != number(x.text):
                put[f'{x.cell[0]},{x.cell[1]}'] = spelled(value, g, x.cell)
        title = f"[{name}] {(above or [''])[0][:40]}"
        if not mine and any(map(WEEKLY.search, [*above[:1], *(g.cells[o][0] for r in range(g.head) for o in g.row(r))])) and len({k for o in g.cells if (k := kind(g.cells[o][0]))}) > 2:
            print(f'{title}: 주당 시수를 적은 표라 건드리지 않았습니다.')
            continue
        if len(words) > len(sizes):
            print(f'{title}: 수가 아니라 글이 적힌 칸이 많습니다(시간표나 배정표로 보입니다). 건드리지 않았습니다.')
            continue
        if (put or wild) and (len(some) < 3 or sizes and not .6 < sorted(sizes)[len(sizes)//2] < 1.7):          # 주당 시수나 시간표, 전담 배정표다
            print(f"{title}: 이름이 맞는 칸이 {len(put)+len(wild)}개 있지만 "+('교과가 셋이 안 됩니다' if len(some) < 3 else '값의 크기가 다릅니다(주당 시수나 시간표로 보입니다)')+'. 건드리지 않았습니다.')
            continue
        used |= took
        blind = dark(g, {*rules, *(x.cell for x in mine)}) if put else []
        behind += sum(x.year == a.year-1 for x in mine) if not any(x.year in (None, a.year) for x in mine) else 0
        rest = (f". 작년 값과 크게 달라 넣지 않은 칸 {len(wild)}개: {some_of(wild)}. 맞는 값이면 채우기 목록의 '값'에 더하세요" if wild else '')+(f'. 무엇인지 읽지 못해 작년 값 그대로 두는 수 {len(blind)}개: {some_of(blind)}' if blind else '')+(f'. 수가 둘이거나 글이 섞여 넣지 못한 칸 {len(words)}개: {some_of(words, 4)}' if words else '')+(f'. 자료에 없어 작년 값 그대로 두는 칸 {len(lack)}개: {some_of(lack, 6)}' if lack else '')+(f'. {a.year+1}학년도 칸도 {len(later)}개가 자료에 없어 작년 값 그대로입니다: {some_of(later, 3)}' if later else '')
        now = [x for x in mine if x.year in (None, a.year) and x.half != '계' and filled(x.text)]
        fresh = sum(got[0] for x in now if (got := look(a.year, x, lambda n, x=x: len(paths[x.year, x.grade, x.half, n, x.path[0] if n == 1 else kind(x.path[0])]) == 1)))
        if put and abs(fresh-(was := sum(number(x.text) for x in now))) >= 10:
            whole_[name] = f"{'·'.join(map(str, sorted({x.grade for x in now})))}학년 {fresh:g}(작년 {was:g})"
        if put or words or wild:
            if put:
                jobs.append({'표': name, '값': put, '왜': Path(a.match).name, **({'남은것': left_} if (left_ := [*(['작년 값과 크게 달라 넣지 않은 칸 '+some_of(wild, 6)] if wild else []), *(['무엇인지 읽지 못해 작년 값 그대로 둔 수 '+some_of(blind, 6)] if blind else []), *(['자료에 없어 작년 값 그대로 둔 칸 '+some_of(lack, 6)] if lack else [])]) else {})})
            print(f'{title}: 바뀔 칸 {len(put)}개{rest}')
        elif len(lack)+len(later) > 5 and len({k for x in mine if (k := kind(x.path[0]))}) > 2:
            print(f'{title}: 맞는 자료가 없어 그대로 둡니다. {some_of(lack or later, 4)}')
        elif len(lack)+len(later) > 5 and re.search('시수|시간|차시', ' '.join([*above[:1], *(g.cells[o][0] for r in range(g.head) for o in g.row(r))])):
            others.append(f"{name}({(above or [''])[0][:20]})")
        elif not mine and len({k for o in g.cells if (k := kind(g.cells[o][0]))}) > 3 and 15 < sorted([number(s) for s, _, _ in g.cells.values() if filled(s)] or [0])[sum(filled(s) for s, _, _ in g.cells.values())//2] < 500:
            unread.append(f"{name}({(above or [''])[0][:20]})")
    halves = {(x.year, x.grade, x.path) for x, _ in found if x.half != '계'}
    if left := [f'{x.grade}학년 {half_(x.half)} {x.path[0]}={x.text}({w})' for x, w in found if (x, w) not in used and number(x.text) and (x.year or a.year) >= a.year and not (x.half == '계' and (x.year, x.grade, x.path) in halves)]:
        print(f'자료에는 있는데 넣을 칸을 찾지 못한 값 {len(left)}개. --show로 표를 보고 직접 적으세요: {some_of(left)}')
    if whole_:
        print(f"자료의 합이 작년 표와 많이 다른 곳: {some_of([*whole_.values()], 8)}. 학교자율시간처럼 자료에 빠진 교과가 있는지, 작년 표가 틀렸는지 보고 선생님께 알리세요.")
    if twice:
        print(f'자료에 두 번 나오고 값이 다른 것 {len(set(twice))}개. 어느 쪽이 맞는지 보세요: '+' / '.join(list(dict.fromkeys(twice))[:6]))
    if others:
        print(f'학년별 시수가 적혀 있지만 자료에 없어 작년 값 그대로인 표 {len(others)}개(범교과, 창의적 체험활동 따위): {some_of(others, 8)}')
    if unread:
        print(f'교과 이름과 시수가 있지만 학년이나 학기를 읽지 못해 손대지 않은 표 {len(unread)}개: {some_of(unread, 8)}')
    if not jobs and behind:
        print(f'계획서의 시수표가 {a.year-1}학년도로 적혀 있습니다. 연도를 먼저 올린 파일로 하세요(year.py).')
    save_json(new_path(a.out), jobs)
    print(f"{a.out}에 표 {len(jobs)}개를 적었습니다. 훑어보고 채우세요: fill.py {Path(a.book).name} {Path(a.out).name} 결과.hwpx")


def half_(h):
    return h if h == '계' else f'{h}학기'


# ── 채우기 ──
def pairs(job, g, base, own):
    """네모로 붙이는 채우기를 {칸: (새 글, 어디서, 그 칸의 이름)}으로"""
    top = tuple(map(int, str(job['처음']).split(',')))
    if '줄' in job:
        rows, name = [[(None if s is None else str(s), '', None) for s in row] for row in job['줄']], ''
    else:
        path = str(job.get('자료') or own)
        path = path if Path(path).is_absolute() or Path(path).exists() else str(base/path)
        some = grids(path)
        if path.lower().endswith('.xlsx'):
            source = some.get(str(job.get('시트') or '')) or (next(iter(some.values())) if len(some) == 1 else None)
            if source is None:
                raise Problem(f"{Path(path).name}의 시트 이름을 '시트'에 적으세요. 있는 시트: {', '.join(some)}")
            a, _, b = str(job['곳']).partition(':')
            (r1, c1), (r2, c2) = corner(a), corner(b or a)
        else:
            m = re.fullmatch(r'(\d+/\d+#[\d.]+):(\d+),(\d+)(?:-(\d+),(\d+))?', str(job['곳']).strip())
            if not m or m[1] not in some:
                raise Problem(f"한글 자료의 '곳'은 '0/12#0:2,3-10,4'처럼 적습니다. {job['곳']}")
            source, (r1, c1, r2, c2) = some[m[1]], [int(x) for x in (m[2], m[3], m[4] or m[2], m[5] or m[3])]
        name = source.name
        rows = [[(source.say(r, c).strip(), f'{name} {letters(c)}{r+1}' if path.lower().endswith('.xlsx') else f'{name}:{r},{c}', key(source, r, c)) if source.at.get((r, c)) in (None, (r, c)) else (None, '', None)
                 for c in range(c1, c2+1)] for r in range(r1, r2+1)]
    out = {}
    for i, row in enumerate(rows):
        for k, (s, where, mine) in enumerate(row):
            at = top[0]+i, top[1]+k
            if s is None:
                continue
            if at not in g.at:
                raise Problem(f"{job['표']}에 {at[0]},{at[1]} 칸이 없습니다. 이 표는 {g.height}줄 {g.width}칸입니다.")
            if g.at[at] == at:
                out[at] = s, where, mine
            elif s:
                raise Problem(f"{job['표']}의 {at[0]},{at[1]}은(는) {g.at[at][0]},{g.at[at][1]}에 합친 칸입니다. 그 자리는 null로 두세요. 넣으려던 글 {s[:20]!r}")
    return out


def differ(mine, theirs):
    """두 칸의 이름이 서로 어긋나나. 한쪽을 모르면 어긋난 것이 아니다"""
    return [(a, b) for a, b in zip(mine[:3], theirs[:3], strict=True) if a and b and a != b]


@lru_cache(None)
def same(a, b):
    a, b = (squeeze(s)[0] for s in (a, b))
    return SequenceMatcher(None, a, b, False).ratio() if a and b else float(a == b)


def carried(rows):
    """줄마다 칸마다 보이는 글. 위나 옆에 합친 자리에는 그 칸의 글이 보인다."""
    out = []
    for row in rows:
        seen = []
        for c, s in enumerate(row):
            seen.append(s if isinstance(s, str) else seen[c-1] if s is SIDE else out[-1][c] if out else '')
        out.append(seen)
    return out


def framed(rows, top=0):
    """줄들을 {(행, 열): (글, 행 수, 열 수)}로"""
    out = {}
    for r, row in enumerate(rows):
        for c, s in enumerate(row):
            if isinstance(s, str):
                h = next((k for k in range(1, len(rows)-r) if rows[r+k][c] is not DOWN), len(rows)-r)
                out[top+r, c] = s, h, next((k for k in range(1, len(row)-c) if row[c+k] is not SIDE), len(row)-c)
    return out


class Rows:
    """제목 줄 아래를 새 줄로 바꾼다. 이름이 비슷한 옛 줄을 찾아 고쳐 쓰고, 모자라면 옆 줄을 본떠 더하고, 남으면 뺀다."""

    def __init__(self, job, g):
        self.at, self.g, self.head = job['표'], g, int(job.get('머리', g.head))
        want = [[None if s is None else str(s) for s in row] for row in job['새줄']]
        if bad := [n for n, row in enumerate(want) if len(row) != g.width]:
            raise Problem(f"{self.at}는 {g.width}칸짜리 표인데 새줄 {', '.join(map(str, bad[:5]))}번째(0부터)의 칸 수가 다릅니다. 합친 자리는 null로 적어 {g.width}개를 맞추세요.")
        if not want or want[0][0] is None:
            raise Problem(f'{self.at}의 새줄은 첫 줄의 첫 칸부터 글이 있어야 합니다.')
        if self.head >= g.height:
            raise Problem(f'{self.at}에는 제목 {self.head}줄 아래에 본보기로 쓸 줄이 없습니다.')
        if any(o[0] < self.head < o[0]+h for o, (_, h, _) in g.cells.items()) or len(g.at) != g.height*g.width:
            raise Problem(f"{self.at}의 제목 {self.head}줄과 그 아래 줄에 걸쳐 합친 칸이 있습니다. '머리'에 제목 줄의 수를 바르게 적으세요.")
        self.old = [[SIDE if (o := g.at[r, c])[1] < c else DOWN if o[0] < r else g.cells[o][0] for c in range(g.width)] for r in range(self.head, g.height)]
        self.groups = sorted({c for row in self.old for c, s in enumerate(row) if s is DOWN})          # 아래로 합친 칸이 있는 열
        self.looks = Counter(self.look(row) for row in self.old)          # 옆으로 합친 꼴마다 줄 수
        self.new = [self.shaped(n, row, want) for n, row in enumerate(want)]
        self.kept = {}          # {(새 줄, 열): 옛 줄}. '='로 적어 그대로 둔 칸
        self.keep()
        self.mates, self.drawn = self.pair_up(), []

    def look(self, row):
        return frozenset(c for c, s in enumerate(row) if s is SIDE)

    def shaped(self, n, row, want):
        """null이 옆 칸에 합친 자리인지, 위 칸에 이어진 자리인지, 빈칸인지 가린다."""
        gaps = {c for c, s in enumerate(row) if s is None}
        down = {c for c in gaps if n and (c in self.groups or c == 0) and (c == 0 or row[0] is None or 0 not in self.groups)}          # 바깥 묶음이 새로 시작하는 줄이면 다른 칸도 위에 이어질 수 없다
        some = [x for x in self.looks if x <= gaps]
        if not some:
            raise Problem(f"{self.at}: 새줄 {n}번째(0부터) '{(row[0] or row[1] or '')[:20]}'의 칸을 합친 꼴이 이 표에 없습니다. 작년 줄에서 옆으로 합친 자리는 null로 적으세요.")
        side = min(some, key=lambda x: (len(gaps-x-down), -len(x-down), -self.looks[x]))
        return [s if s is not None else SIDE if c in side else DOWN if c in down else '' for c, s in enumerate(row)]

    def keep(self):
        """'='를 이름이 같은 옛 줄의 그 칸 글로 바꾼다."""
        was, now, order = carried(self.old), carried(self.new), {}

        def name(row, seen):
            """줄의 이름. 묶음 열이 아닌 첫 글과 묶음 이름들. '소계'처럼 묶음 열부터 옆으로 합쳐 적은 줄은 그 글이 이름이다"""
            some = [c for c, s in enumerate(row) if isinstance(s, str) and s.strip() and s != '=' and number(s) is None]
            c = next((c for c in some if c not in self.groups), some[-1] if some else None)
            return (c, plain(row[c])) if c is not None else (None, ''), tuple(plain(seen[k]) if seen[k] != '=' else '' for k in self.groups if c is None or k < c)
        olds, news = [name(*t) for t in zip(self.old, was, strict=True)], [name(*t) for t in zip(self.new, now, strict=True)]
        for n, row in enumerate(self.new):
            if '=' not in row:
                continue
            mine, group = news[n]
            hits = [m for m, (x, _) in enumerate(olds) if x == mine and mine[1]]
            if len(hits) > 1:
                hits = [m for m in hits if olds[m][1] == group] or hits
            if len(hits) > 1:          # '소계'처럼 이름이 같은 줄이 여럿이면 몇 번째인지로 맞춘다
                twins = [k for k, x in enumerate(news) if x[0] == mine and (x[1] == group or len({olds[m][1] for m in hits}) > 1)]
                hits = [hits[twins.index(n)]] if len(twins) == len(hits) else []
            if not mine[1] and len(self.old) == len(self.new):
                hits = [n]
            if len(hits) != 1:
                raise Problem(f"{self.at}: 새줄 {n}번째(0부터) '{mine[1][:20]}'의 '='를 어느 줄에서 가져올지 알 수 없습니다. 작년 표에 이름이 같은 줄이 {'여럿입니다' if hits else '없습니다'}. 그대로 둘 글을 직접 적으세요.")
            for c, s in enumerate(row):
                if s == '=':
                    row[c], self.kept[n, c] = was[hits[0]][c], hits[0]
                    order[n] = hits[0]
        self.order = order

    def pair_up(self):
        """고쳐 쓸 옛 줄의 짝 {새 줄: 옛 줄}. 차례를 지키며, 이름이 같은 줄끼리 먼저 잇는다."""
        was, now = carried(self.old), carried(self.new)
        lead = lambda seen: next((s for c, s in enumerate(seen) if c not in self.groups and s.strip() and number(s) is None), '')

        def likely(m, n):
            if self.look(self.old[m]) != self.look(self.new[n]):
                return -1
            s, outer = same(lead(was[m]), lead(now[n])), [same(was[m][c], now[n][c]) for c in self.groups]
            return .1+(3 if s == 1 else s if s > .6 else .2*s)+.5*(sum(outer)/len(outer) if outer else 0)
        score, step = [[0]*(len(now)+1) for _ in range(len(was)+1)], {}
        for m in range(len(was)-1, -1, -1):
            for n in range(len(now)-1, -1, -1):
                ways = [(score[m+1][n], 0), (score[m][n+1], 1)]
                if (x := likely(m, n)) >= 0:
                    ways.append((x+score[m+1][n+1], 2))
                score[m][n], step[m, n] = max(ways)
        out, m, n = {}, 0, 0
        while m < len(was) and n < len(now):
            if step[m, n] == 2:
                out[n] = m
            m, n = m+(step[m, n] != 1), n+(step[m, n] != 0)
        return out

    def recount(self, g):
        """'='로 둔 합계를 새 줄에 맞춰 다시 센다. (셈과 어긋나는 것, 다시 세지 못한 것)"""
        rules, cols = learn(g), columns_of(g)
        now = lambda: Grid(self.at, {**{o: x for o, x in g.cells.items() if o[0] < self.head}, **framed(self.new, self.head)})
        wrong, stale, changed = [], {}, {n for n in range(len(self.new)) if any(isinstance(s, str) and ((n, c) not in self.kept) and (n not in self.mates or s != self.old[self.mates[n]][c]) for c, s in enumerate(self.new[n]))}
        counted = [(n, c, (self.head+n, c), (self.head+m, c)) for (n, c), m in self.kept.items() if (self.head+m, c) in g.cells and isinstance(self.new[n][c], str) and number(g.cells[self.head+m, c][0]) is not None
                   and c >= g.names and (self.head+m in g.sums or cols.get(g.lead[c], ('',))[0] in ('계', '군', '증감'))]
        ways = {was: next((x for x in rules.get(was, []) if x.ok), (rules.get(was) or [None])[0]) for *_, was in counted}

        def cells_for(new, o, was):
            cells = parts(new, o, ways[was].way) if ways[was] else None
            return cells if cells and all(number(new.cells[q][0]) is not None for q, _ in cells) else None

        new, was_ = now(), {q: s for q, (s, _, _) in g.cells.items()}
        while more := {o: f"{o[0]},{o[1]} '{self.new[n][c].strip()}'" for n, c, o, was in counted if o not in stale and (          # 셀 수 없는 칸과, 거기에 기댄 칸
                changed & ({*range(n)} if was[0] in g.sums else {n}) if (cells := cells_for(new, o, was)) is None else not ways[was].ok and not near(ways[was], was_, was) or any(q in stale for q, _ in cells))}:
            stale.update(more)
        for _ in range(12):
            again, new = False, now()
            for n, c, o, was in counted:
                if o in stale or (cells := cells_for(new, o, was)) is None:
                    continue
                way = ways[was]
                value = way.more+sum(k*number(new.cells[q][0]) for q, k in cells)
                if abs((number(self.new[n][c]) or 0)-value) > .01:
                    if not way.ok:
                        wrong.append(f"{o[0]},{o[1]} '{self.new[n][c].strip()}' → '{value:g}': 작년 표에서도 셈과 맞지 않던 칸입니다. 셈한 값을 적었으니 맞는지 보세요")
                    self.new[n][c], again = spelled(value, g, was), True
            if not again:
                break
        new = now()
        names = {plain(' '.join(g.left(r, g.names))): r for r in range(self.head, g.height)}
        for o in sorted(new.cells):          # 직접 적은 합계가 셈과 맞는지
            n, c = o[0]-self.head, o[1]
            if n < 0 or c < g.names or (n, c) in self.kept or number(new.cells[o][0]) is None or not new.cells[o][0].strip():
                continue
            m = names.get(plain(' '.join(new.left(o[0], g.names))), next((r for r in range(self.head, g.height) if r not in g.sums), None) if o[0] not in new.sums else None)
            way = next((x for x in rules.get((m, c), []) if x.ok and x.way[0] != '차이'), None)
            if way and (cells := parts(new, o, way.way)) and all(number(new.cells[q][0]) is not None for q, _ in cells) and abs(number(new.cells[o][0])-sum(k*number(new.cells[q][0]) for q, k in cells)) > .01:
                wrong.append(f"{o[0]},{o[1]} '{new.cells[o][0].strip()}': {way.name}으로 세면 {sum(k*number(new.cells[q][0]) for q, k in cells):g}")
        return list(dict.fromkeys(wrong)), [stale[o] for o in sorted(stale)]

    def build(self, tbl):
        """표의 줄과 칸을 새 꼴로 짠다. 고쳐 쓰는 칸에는 옛 글이 남아 있고, 본떠 만든 칸은 비어 있다. {칸: 새 글} 가운데 지금과 다른 것을 돌려준다."""
        head, grid, trs, want = self.head, cells_of(tbl), tbl.findall(P+'tr'), framed(self.new)
        span, high = lambda tc, k: int(tc.find(P+'cellSpan').get(k)), lambda tc: int(tc.find(P+'cellSz').get('height'))
        tall = {r: max((high(tc) for (a, _), tc in grid.items() if a == r and span(tc, 'rowSpan') == 1), default=max(high(tc)//span(tc, 'rowSpan') for (a, _), tc in grid.items() if a <= r < a+span(tc, 'rowSpan'))) for r in range(len(trs))}
        like = {}          # 새 줄마다 본뜰 옛 줄. 짝이 있으면 그 줄, 없으면 앞줄의 짝과 가까운 같은 꼴의 줄
        for n, row in enumerate(self.new):
            near = max((self.mates[k] for k in self.mates if k < n), default=0)
            like[n] = self.mates[n] if n in self.mates else min((m for m, x in enumerate(self.old) if self.look(x) == self.look(row)), key=lambda m: (abs(m-near), m))
        self.like = like
        edge = lambda o, h: (o[0] == 0, o[0]+h == len(self.old))          # 표의 첫 줄에서 시작하는 칸인가, 마지막 줄까지 닿는 칸인가
        free, made, fixes = {o: tc for o, tc in grid.items() if o[0] >= head}, defaultdict(list), {}
        chosen = {}
        for (n, c), (s, h, w) in want.items():          # 옛 칸을 그대로 쓸 자리부터 정한다
            seat = (head+self.mates[n], c) if n in self.mates else None
            twin = next((o for o, tc in free.items() if o[1] == c and span(tc, 'colSpan') == w and same(self.g.cells[o][0], s) == 1), None) if c in self.groups else None          # 묶음 이름이 같은 칸은 줄이 달라도 그 칸을 쓴다
            seat = twin if twin and (seat not in free or same(self.g.cells[seat][0], s) < 1) else seat
            if seat in free and span(free[seat], 'colSpan') == w:
                chosen[n, c] = seat, free.pop(seat)
        for (n, c), (s, h, w) in want.items():
            if (n, c) in chosen:
                was, tc = chosen[n, c]
                old = self.g.cells[was][0]
            else:
                was = min((o for o, tc in grid.items() if o[0] >= head and o[1] == c and span(tc, 'colSpan') == w), key=lambda o: abs(o[0]-head-like[n]), default=None)
                if was is None:
                    raise Problem(f"{self.at}: 새줄 {n}번째(0부터)의 {c}번째 칸을 본뜰 칸이 없습니다.")
                tc, old = copy.deepcopy(grid[was]), ''
                for q in tc.iter(P+'p'):          # 메모와 계산식은 본뜨지 않는다
                    for f in [*q.iter(P+'fieldBegin'), *q.iter(P+'fieldEnd')]:
                        f.getparent().getparent().remove(f.getparent())
                set_cell(tc, '')
                tc.set('header', '0')
            if edge((was[0]-head, c), self.g.cells[was][1]) != (now_ := (n == 0, n+h == len(self.new))):          # 제목 바로 아래의 두 줄 선과 마지막 줄의 굵은 선은 그 자리에만
                other = min((o for o, x in grid.items() if o[0] >= head and o[1] == c and span(x, 'colSpan') == w and edge((o[0]-head, c), self.g.cells[o][1]) == now_), key=lambda o: abs(o[0]-was[0]), default=None)
                if other:
                    tc.set('borderFillIDRef', self.borders.setdefault(other, grid[other].get('borderFillIDRef')))
            tc.find(P+'cellAddr').set('rowAddr', str(head+n))
            tc.find(P+'cellSpan').set('rowSpan', str(h))
            tc.find(P+'cellSz').set('height', str(sum(tall[head+like[k]] for k in range(n, n+h))))
            made[n].append((c, tc))
            if old.strip() != s.strip():
                fixes[head+n, c] = s
                if drawn := [x for run in tc.iter(P+'run') for x in run if x.tag not in (P+'t', P+'ctrl', P+'fieldBegin', P+'fieldEnd', P+'linesegarray')]:          # 작년 도표가 그림으로 든 칸
                    for x in drawn:
                        if x.getparent() is not None:
                            x.getparent().remove(x)
                    self.drawn.append(f'{head+n},{c}')
        rows = []
        for n in range(len(self.new)):
            tr = trs[head+self.mates[n]] if n in self.mates else ET.Element(P+'tr', dict(trs[head+like[n]].attrib))
            for x in list(tr):
                tr.remove(x)
            tr.extend(tc for _, tc in sorted(made[n], key=lambda t: t[0]))
            rows.append(tr)
        place = tbl.index(trs[head])
        for tr in trs[head:]:
            if tr.getparent() is tbl:
                tbl.remove(tr)
        for k, tr in enumerate(rows):
            tbl.insert(place+k, tr)
        back = {m: n for n, m in self.mates.items()}
        for z in tbl.iter(P+'cellzone'):
            for k, way in (('startRowAddr', 1), ('endRowAddr', -1)):
                r = int(z.get(k))
                if r >= head:
                    z.set(k, str(head+(len(rows)-1 if way < 0 and r == len(trs)-1 else next((back[m] for m in range(r-head, len(self.old) if way > 0 else -1, way) if m in back), 0 if way > 0 else len(rows)-1))))
        tbl.set('rowCnt', str(head+len(rows)))
        size = tbl.find(P+'sz')
        if size is not None:
            size.set('height', str(max(0, int(size.get('height'))+sum(tall[head+like[n]] for n in range(len(rows)))-sum(tall[r] for r in range(head, len(trs))))))
        return fixes

    @cached_property
    def borders(self):
        """고치기 전 칸들의 테두리"""
        return {}

    def told(self):
        more, less = len(self.new)-len(self.mates), len(self.old)-len(self.mates)
        return f'{len(self.old)}줄을 {len(self.new)}줄로'+(f'(더한 줄 {more}, 뺀 줄 {less})' if more or less else '')

    def pictures(self):
        return f'\n      작년 그림이나 도표가 들어 있던 칸이라 그림을 빼고 글을 적었습니다 {some_of(self.drawn)}' if self.drawn else ''


def untouched(g, new):
    """여러 해를 적은 시수표에서 한 칸도 바뀌지 않은 해. {해: 칸 수}. 표를 한 해 밀면 다음 해 계획 칸에는 작년 값이 남는데, 새 계획처럼 읽힌다."""
    old, now = ({(x.year, x.grade, x.half, x.path): number(x.text) for x in known(t)} for t in (g, new))
    years = {k[0] for k in now}
    same_ = {y: sum(k[0] == y for k in now) for y in years if y and all(old.get(k) == v for k, v in now.items() if k[0] == y)}
    return same_ if len(years) > 1 and len(same_) < len(years) else {}


def fill(book, jobs, base, own, color):
    """채우기 목록대로 고친다. (기록, 표마다의 알림). 다 고친 표를 다시 읽어, 바라던 것과 한 칸이라도 다르면 멈춘다."""
    given, rebuilt, told, wanted, fixes, extra, loose, sizes, done = defaultdict(dict), {}, [], {}, [], [], {}, char_heights(book.head), []
    tables = {name: (tbl, from_table(name, tbl, above)) for name, tbl, above in tables_in(book, {j.get('표') for j in jobs})}
    if lost := [j.get('표') for j in jobs if j.get('표') not in tables]:
        raise Problem(f"계획서에 없는 표 주소입니다. {', '.join(map(str, lost[:5]))} (예 2/131#0. --list로 찾으세요)")
    reasons, off, blanks = {j['표']: j.get('왜', '') for j in jobs}, {j['표'] for j in jobs if j.get('셈') is False}, defaultdict(list)
    for j in jobs:
        name, g = j['표'], tables[j['표']][1]
        if '새줄' in j:
            if name in rebuilt:
                raise Problem(f'{name}: 새줄을 두 번 적었습니다. 한 표의 새줄은 한 번에 모두 적으세요.')
            rebuilt[name] = Rows(j, g)
        elif '처음' in j:
            for o, (s, where, mine) in pairs(j, g, base, own).items():
                if where and j.get('이름') is not False and mine and (odd := differ(key(g, *o), mine)):
                    raise Problem(f"{name}의 {o[0]},{o[1]}은(는) {odd[0][0]} 자리인데 자료의 {where}은(는) {odd[0][1]}입니다. '처음'과 '곳'의 줄을 맞추세요. 이름을 달리 적었을 뿐이면 \"이름\": false를 적습니다.")
                if where and not s and g.cells[o][0].strip() not in NOTHING:          # 자료의 빈칸이 계획서에 있던 글을 말없이 지우지 않게
                    if number(g.cells[o][0]) is None:
                        blanks[name].append(f"{o[0]},{o[1]} '{' '.join(g.cells[o][0].split())[:16]}'")
                        continue
                    told.append(f"[{name}] 자료가 빈칸이라 {o[0]},{o[1]}의 '{g.cells[o][0].strip()}'을(를) 지웠습니다.")
                given[name][o] = s
        elif '값' in j:
            for at, s in j['값'].items():
                o = tuple(map(int, at.split(',')))
                if g.at.get(o) != o:
                    raise Problem(f"{name}에 {at} 칸이 없거나 다른 칸에 합쳐져 있습니다. --show {name}로 보세요.")
                if s is not None:          # null은 건너뛴다
                    given[name][o] = str(s)
        else:
            raise Problem(f"{name}: '값', '처음', '새줄' 가운데 하나를 적으세요.")
    if both := set(given) & set(rebuilt):
        raise Problem(f"{', '.join(both)}: 새줄을 적은 표에는 값을 따로 적지 않습니다. 새줄에 함께 적으세요.")

    def edit(name, changed):
        fixes.extend({'작업': '칸', '위치': f'{name}:{r},{c}', '지금': '', '바꿀': s, '갈래': '학교', '왜': reasons[name] or '받은 자료', '확인': '승인', '사업': ''} for (r, c), s in changed.items())

    def log(name, did, wrong, stale):
        left = [*(w for j in jobs if j['표'] == name for w in j.get('남은것') or []), *wrong, *([f'다시 세지 못해 작년 값이 남은 합계나 증감 {some_of(stale)}'] if stale else []), *(f'{y}학년도 칸 {n}개는 작년 값 그대로' for y, n in sorted(untouched(tables[name][1], Grid(name, wanted[name], tables[name][1].above)).items()))]
        done.append({'표': (tables[name][1].above or [''])[0][:60], '주소': name, '자료': reasons[name] or '받은 자료', '한 일': did, '남은 것': '\n'.join(left)})
        return ''.join(f"\n      {x}입니다. 새 계획으로 읽히지 않게 선생님께 알리세요." for x in left if x.endswith('그대로'))

    def notes(wrong, stale):
        return ''.join(f'\n      셈이 맞지 않는 칸 {s}' for s in wrong[:12])+(f'\n      셈이 맞지 않는 칸이 {len(wrong)-12}개 더 있습니다' if len(wrong) > 12 else '')+(f"\n      다시 세지 못해 작년 값이 남은 합계나 증감 {some_of(stale)}. 맞는 값을 적으세요." if stale else '')
    for name, put in given.items():
        tbl, g = tables[name]
        more, wrong, stale = recount(g, put) if name not in off else ({}, [], [])
        real = {o: s for o, s in put.items() if s.strip() != g.cells[o][0].strip()}
        was, pitch, rate = looseness(tbl, g.head if g.head < g.height else 0, sizes)
        loose[name] = was, lambda r: r, {r for r, _ in real}, pitch, rate
        edit(name, {**real, **more})
        wanted[name] = {o: ({**put, **more}.get(o, s), h, w) for o, (s, h, w) in g.cells.items()}
        told.append(f"[{name}] {(g.above or [''])[0][:40]}: 칸 {len(real)}개를 바꿨습니다."+f" 합계 {len(more)}개를 다시 셌습니다."*bool(more)+notes(wrong, stale)+log(name, f'칸 {len(real)}개를 바꿈'+f', 합계 {len(more)}개를 다시 셈'*bool(more), wrong, stale)+(f'\n      자료가 빈칸이라 그대로 둔 글 {some_of(blanks[name], 6)}' if blanks[name] else ''))
    for name, rows in rebuilt.items():
        tbl, g = tables[name]
        wrong, stale = rows.recount(g) if name not in off else ([], [])
        was, pitch, rate = looseness(tbl, rows.head, sizes)
        edit(name, changed := rows.build(tbl))
        loose[name] = was, lambda r, x=rows: x.head+x.like[r-x.head], {r for r, _ in changed}, pitch, rate
        wanted[name] = {**{o: x for o, x in g.cells.items() if o[0] < rows.head}, **framed(rows.new, rows.head)}
        extra += [{'작업': '행 넣기', '위치': f'{name}:{rows.head+n-1}', '바꿀': ' | '.join(s for s in row if isinstance(s, str)), '왜': reasons[name] or '받은 자료'} for n, row in enumerate(rows.new) if n not in rows.mates]
        told.append(f"[{name}] {(g.above or [''])[0][:40]}: {rows.told()} 바꾸고 칸 {len(changed)}개를 새로 적었습니다."+rows.pictures()+notes(wrong, stale)+log(name, f'{rows.told()} 바꾸고 칸 {len(changed)}개를 새로 적음', wrong, stale))
    _, failed, record = apply.apply(book, {'부서': [], '사업': [], '고침': [{**r, '순번': n} for n, r in enumerate(fixes, 1)]}, True, color)
    if failed:
        raise Problem('채우지 못한 것이 있어 파일을 만들지 않았습니다.\n'+'\n'.join(f"  {r['작업']} {r['위치']}: {why.strip()}" for r, why in failed[:20]))
    lines = lambda s: [' '.join(x.split()) for x in s.strip().split('\n')]
    sizes = char_heights(book.head)          # 새 색의 글자 모양이 더해졌다
    for name, tbl, _ in tables_in(book, set(wanted)):
        was, like, changed, pitch, rate = loose[name]
        lower(tbl, was, like, changed, pitch, rate, sizes)
        got = from_table(name, tbl).cells
        if odd := [o for o in sorted({*got, *wanted[name]}) if o not in got or o not in wanted[name] or got[o][1:] != wanted[name][o][1:] or lines(got[o][0]) != lines(wanted[name][o][0])]:
            show_ = lambda some: f"'{some[odd[0]][0][:20]}'({some[odd[0]][1]}줄 {some[odd[0]][2]}칸)" if odd[0] in some else '없음'
            raise Problem(f'{name}을(를) 채운 결과가 적으신 것과 {len(odd)}칸 달라 파일을 만들지 않았습니다. 첫 칸 {odd[0][0]},{odd[0][1]}: 바라던 것 {show_(wanted[name])}, 나온 것 {show_(got)}. 이 표는 한글에서 직접 고치세요.')
    record['고침'] = [*record['고침'], *extra]          # 넣은 줄이 두 쪽으로 갈라지는지 hwp.py fit이 본다
    record['채운표'] = done          # 선생님 엑셀에 무엇을 채웠는지 싣는다
    return record, told


def used(tc, tbl):
    """칸의 글이 차지하던 높이. 여러 쪽에 걸친 칸은 쪽마다 줄의 자리가 0부터 다시 적혀 있어 줄 높이를 더한다."""
    lines = [s for q in tc.findall(P+'subList/'+P+'p') for s in q.findall(P+'linesegarray/'+P+'lineseg')]
    if not any(int(b.get('vertpos')) < int(a.get('vertpos')) for a, b in pairwise(lines)):
        return apply.written_height(tc, tbl)
    return sum(int(s.get('vertsize'))+int(s.get('spacing') or 0) for s in lines)


def looseness(tbl, head, sizes):
    """고치기 전 표의 줄마다 (줄 높이, 글이 차지하고 남은 높이). 남은 높이를 모르면 None. 줄 간격과, 어림한 높이에 견준 실제 높이도 함께"""
    rows, pitch = defaultdict(list), Counter(int(s.get('vertsize'))+int(s.get('spacing') or 0) for s in tbl.iter(P+'lineseg')).most_common(1)
    pitch = pitch[0][0] if pitch else 0
    for (r, _), tc in cells_of(tbl).items():
        if r >= head and tc.find(P+'cellSpan').get('rowSpan') == '1':
            rows[r].append((tc, used(tc, tbl)))
    out = {r: (tall := max(int(tc.find(P+'cellSz').get('height')) for tc, _ in cells), min(max(0, tall-max(h for _, h in cells)), 4*pitch) if any(h for _, h in cells) else None) for r, cells in rows.items()}
    real = sorted(h/apply.needed_height(tc, tbl, sizes, pitch) for cells in rows.values() for tc, h in cells if h > 3*pitch)
    return out, pitch, min(1, max(.6, real[len(real)//2])) if real and pitch else 1


def lower(tbl, was, like, changed, pitch, rate, sizes):
    """글이 짧아진 줄의 높이를 낮춘다. 작년의 긴 글에 맞춰 늘어난 높이가 남으면 표가 다음 쪽으로 밀려 거의 빈 쪽이 생긴다. 낮춘 것이 모자라면 hwp.py fit이 늘린다."""
    grid, cut = cells_of(tbl), {}
    for r in changed:
        cells = [tc for (a, _), tc in grid.items() if a == r and tc.find(P+'cellSpan').get('rowSpan') == '1']
        tall, spare = was.get(like(r), (0, None))
        if not cells or spare is None:
            continue
        need = int(rate*max(apply.needed_height(tc, tbl, sizes, pitch) for tc in cells))+spare
        if need < .8*tall:
            cut[r] = tall-need
    for (r, c), tc in grid.items():
        h = int(tc.find(P+'cellSpan').get('rowSpan'))
        if less := sum(cut.get(k, 0) for k in range(r, r+h)):
            size = tc.find(P+'cellSz')
            size.set('height', str(max(int(size.get('height'))-less, apply.needed_height(tc, tbl, sizes, pitch) if h > 1 else 300)))
    size = tbl.find(P+'sz')
    if cut and size is not None:
        size.set('height', str(max(300, int(size.get('height'))-sum(cut.values()))))
    return len(cut)


def show(a):
    if a.book.lower().endswith('.xlsx'):
        some = grids(a.book)
        for name in a.show or some:
            if name not in some:
                raise Problem(f"그런 시트가 없습니다. 있는 시트: {', '.join(some)}")
            g = some[name]
            print(f'── {name} {g.height}줄 {g.width}칸')
            for r in range(g.height):
                if row := [f"{letters(o[1])}={' / '.join(filter(None, map(str.strip, g.cells[o][0].split(chr(10)))))[:40]}"+f'↓{g.cells[o][1]}'*(g.cells[o][1] > 1)+f'→{g.cells[o][2]}'*(g.cells[o][2] > 1) for o in g.row(r) if o[0] == r and g.cells[o][0].strip()]:
                    print(f"{r+1}행  {' | '.join(row)}")
        return
    book = Book(a.book)
    if not a.show:
        raise Problem("볼 표의 주소를 적으세요. 예 --show 2/131#0. 주소는 --list로 찾습니다.")
    for at in a.show:
        _, tbl, _ = resolve(book, at)
        if tbl is None:
            raise Problem(f'{at}은(는) 표 주소가 아닙니다. 예 2/131#0')
        name, _, above = next(t for t in tables_in(book, {at}))
        g = from_table(name, tbl, above)
        rules = learn(g)
        print(f"── {at} {g.height}줄 {g.width}칸. 위의 글: {(above or [''])[0][:60]}")
        for r in range(g.height):
            print(f'{r:>3}  '+' | '.join(f"{o[1]}={' / '.join(filter(None, map(str.strip, g.cells[o][0].split(chr(10)))))[:60]}"+f'↓{g.cells[o][1]}'*(g.cells[o][1] > 1)+f'→{g.cells[o][2]}'*(g.cells[o][2] > 1)+'●'*(o in rules) for o in g.row(r) if o[0] == r))
        if rules:
            print(f'     ● {len(rules)}칸은 다른 칸을 바꾸면 저절로 다시 센다')


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('book')
    ap.add_argument('rest', nargs='*')
    ap.add_argument('--list', nargs='*', metavar='말')
    ap.add_argument('--show', nargs='*', metavar='표나 시트')
    ap.add_argument('--match', metavar='자료')
    ap.add_argument('--year', type=int, help='새 학년도')
    ap.add_argument('--last', metavar='작년계획서.hwpx')
    ap.add_argument('--out')
    ap.add_argument('--color', choices=list(MARKS), default='빨간', help='바뀐 글의 색')
    a = ap.parse_args(argv)
    if a.show is not None:
        return show(a)
    if a.list is not None:
        n = 0
        for name, tbl, above in tables_in(Book(a.book)):
            g = from_table(name, tbl, above)
            all_ = squeeze(' '.join([*(s for s, _, _ in g.cells.values()), *above[:1]]))[0]
            if g.height*g.width > 3 and (not a.list or any(squeeze(w)[0] in all_ for w in a.list)):
                n += 1
                print(f"{name}  {g.height}줄 {g.width}칸  위의 글: {(above or [''])[0][:44]}  첫 줄: {' | '.join(' '.join(g.cells[o][0].split())[:14] for o in g.row(0))[:90]}")
        if not n:
            print(f"{', '.join(a.list)}이(가) 든 표가 없습니다. 더 짧은 말로 찾아보세요.")
        return
    if a.match:
        if not a.year or not a.out:
            raise Problem('--match에는 --year 2027과 --out 채우기.json을 함께 적으세요.')
        return match(a)
    if len(a.rest) != 2:
        raise Problem('쓰는 법은 python fill.py --help 로 보세요.')
    book, jobs = Book(a.book), load_json(a.rest[0])
    if not isinstance(jobs, list) or not jobs:
        raise Problem('채우기.json은 [{"표": "2/131#0", …}] 꼴의 목록입니다.')
    out = new_path(a.rest[1])
    record, told = fill(book, jobs, Path(a.rest[0]).parent, a.book, MARKS[a.color])
    book.save(out)
    save_json(out.with_suffix('.기록.json'), record)          # hwp.py fit이 읽는다
    print('\n'.join(told))
    print(f"{out.name} 저장. 바뀐 글은 {a.color} 글씨입니다. 다음은 칸 높이를 맞춘다. hwp.py fit {out.name} 새이름.hwpx --before {Path(a.book).name}")


if __name__ == '__main__':
    cli(main)
