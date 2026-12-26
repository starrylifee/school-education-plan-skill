"""HWPX 읽기·고치기·저장에 함께 쓰는 바탕 코드. 직접 실행하지 않는다.

주소 쓰는 법 (모두 0부터, 고치기 전 문서 기준)
  3/25          3구역 25번째 최상위 문단
  3/25-3/40     25번부터 40번 문단까지(끝 포함). 구역을 넘으면 1/787-1/967,2/0-2/8 처럼 쉼표로 잇는다
  3/25#0:1,2    25번 문단의 첫 표, 1행 2열. 3/25#0:1 은 그 행 전체. 표 안의 표는 #0.1 처럼 적는다
"""
from collections import Counter, defaultdict
import copy
from difflib import SequenceMatcher
import errno
from functools import lru_cache
from itertools import count
import json
import os
from pathlib import Path
import re
import sys
import zipfile
import zlib

from lxml import etree as ET

P = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
H = '{http://www.hancom.co.kr/hwpml/2011/head}'
HEAD, HPF = 'Contents/header.xml', 'Contents/content.hpf'
SECTION = re.compile(r'Contents/section(\d+)\.xml')
MARKS = {'빨간': '#FF0001', '파란': '#0000FE'}      # 이 도구가 칠한 색. 원래 있던 빨간 글씨(#FF0000)와 가려낸다
SKIP = {P + t for t in ('header', 'footer', 'masterPage', 'fieldBegin', 'footNote', 'endNote', 'hiddenComment')}


class Problem(Exception):
    """사용자에게 그대로 보여 줄 수 있는 문제."""


def parse(data):
    return ET.fromstring(data, ET.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))


def ser(node):
    return ET.tostring(node, xml_declaration=True, encoding='UTF-8', standalone=True)


def cli(main):
    """명령으로 부를 때. 흔한 실수에는 오류 글 대신 할 일을 알려 준다."""
    for out in (sys.stdout, sys.stderr):
        out.reconfigure(encoding='utf-8')
    try:
        main()
        sys.stdout.flush()
    except Problem as e:
        sys.exit(f'멈춤: {e}')
    except FileNotFoundError as e:
        sys.exit(f'멈춤: 파일이나 폴더가 없습니다. {e.filename}')
    except PermissionError as e:
        sys.exit(f'멈춤: 파일을 읽거나 쓸 수 없습니다. 한글이나 엑셀에서 열려 있으면 닫고 다시 하세요. {e.filename}')
    except OSError as e:
        if e.errno not in (errno.EINVAL, errno.EPIPE):
            raise
        os.dup2(os.open(os.devnull, os.O_WRONLY), sys.stdout.fileno())      # 출력의 앞부분만 보고 끊은 것은 잘못이 아니다


def load_json(path):
    path = Path(path)
    try:
        return json.loads(path.read_text(encoding='utf-8-sig'))
    except json.JSONDecodeError as e:
        near = e.doc.splitlines()[max(0, e.lineno-2):e.lineno]
        raise Problem(f'{path.name} {e.lineno}줄 근처의 쉼표, 따옴표, 괄호가 맞지 않습니다.\n'+'\n'.join('  '+x.strip()[:120] for x in near)) from None


def load_table(path):
    """사업표를 읽는다. '고침'의 사업 칸에 이름이나 '번호 이름'을 적었어도 번호로 맞춘다."""
    table = load_json(path)
    for key in ('부서', '사업', '고침', '정할것', '살필것'):
        table.setdefault(key, [])
    codes = {x['번호'] for x in table['사업']}
    names = {}
    for x in table['사업']:
        for word in (x['이름'], f"{x['번호']} {x['이름']}"):
            names[re.sub(r'\s', '', word)] = x['번호']
    for r in table['고침']:
        if r.get('사업') and r['사업'] not in codes:
            r['사업'] = names.get(re.sub(r'\s', '', r['사업']), r['사업'])
    return table


def save_json(path, value):
    Path(path).write_text(json.dumps(value, ensure_ascii=False, indent=1), encoding='utf-8')


def new_path(path):
    path = Path(path)
    if path.exists():
        raise Problem(f'이미 있는 파일은 덮어쓰지 않습니다. 새 이름을 쓰세요. {path.name}')
    return path


def tool_part(path, tool):
    """도구가 판정 파일을 적을 자리. 전에 같은 도구가 만든 파일이면 다시 적어도 되고, 손으로 고친 줄이 있으면 멈춘다."""
    path = Path(path)
    if path.exists():
        old = load_json(path)
        if not isinstance(old, dict) or old.get('_만든 도구') != tool:
            raise Problem(f'{path}은(는) 이미 있는 판정 파일입니다. 새 이름을 쓰거나, 전에 이 도구로 만든 것이면 지우고 다시 하세요.')
        if old.get('_지문') != stamp({k: v for k, v in old.items() if not k.startswith('_')}):
            raise Problem(f'{path.name}에 손으로 고친 줄이 있어 다시 적지 않았습니다. 그 줄을 다른 판정 파일로 옮기고 이 파일을 지운 다음 다시 부르세요.')
    return path


def stamp(rows):
    return zlib.crc32(json.dumps(rows, ensure_ascii=False, sort_keys=True).encode())


def save_part(path, tool, rows):
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    save_json(path, {'_만든 도구': tool, '_지문': stamp({'고침': rows}), '고침': rows})


OTHER = {'.hwp': 'HWP는 먼저 hwp.py convert로 바꾸세요.', '.pdf': "PDF는 outline.py 파일.pdf --read 읽기로 글을 읽습니다. 표에 채울 값은 채우기.json의 '줄'이나 '새줄'에 적으세요.",
         '.xls': '옛 엑셀 파일입니다. 엑셀이나 한셀에서 .xlsx로 저장하거나, pip install xlrd로 읽어 .xlsx로 옮긴 다음 그 파일을 쓰세요.', '.csv': '.xlsx로 저장한 다음 쓰세요.',
         '.doc': '워드 파일은 한글에서 열어 HWPX로 저장한 다음 쓰세요.', '.docx': '워드 파일은 한글에서 열어 HWPX로 저장한 다음 쓰세요.'}


def load_workbook(path, **how):
    """받은 엑셀. 이름만 .xlsx인 옛 엑셀이나 암호가 걸린 파일이면 어떻게 할지 알린다."""
    import openpyxl
    try:
        return openpyxl.load_workbook(path, **how)
    except (zipfile.BadZipFile, KeyError, openpyxl.utils.exceptions.InvalidFileException):
        raise Problem(f'엑셀로 열 수 없습니다. 암호를 걸었거나 옛 엑셀(.xls)의 이름만 바꾼 파일이면, 엑셀에서 열어 .xlsx로 다시 저장한 것을 쓰세요. {Path(path).name}') from None


class Book:
    def __init__(self, path):
        self.path = Path(path)
        if self.path.suffix.lower() != '.hwpx':
            raise Problem(f"HWPX만 읽습니다. {OTHER.get(self.path.suffix.lower(), 'HWP는 먼저 hwp.py convert로 바꾸세요.')} {self.path.name}")
        try:
            with zipfile.ZipFile(path) as z:
                self.data = {n: z.read(n) for n in z.namelist()}
        except zipfile.BadZipFile:
            raise Problem(f'HWPX가 아닙니다. 이름만 바꾼 HWP면 이름을 .hwp로 되돌리고 hwp.py convert로 바꾸세요. {self.path.name}') from None
        self.known = None            # people이 찾은 이름
        try:
            self.head, self.sections = parse(self.data[HEAD]), {int(m[1]): parse(self.data[n]) for n in self.data if (m := SECTION.fullmatch(n))}
        except (KeyError, ET.XMLSyntaxError):
            raise Problem(f'글을 읽을 수 없습니다. 암호를 걸었거나 배포용으로 저장한 문서입니다. 그렇게 저장하지 않은 원본을 달라고 하세요. {self.path.name}') from None

    def tops(self, sec):
        if sec not in self.sections:
            raise Problem(f'{sec}구역이 없습니다. 구역은 0부터 {max(self.sections)}까지입니다.')
        return self.sections[sec].findall(P+'p')

    def save(self, dst):
        data = dict(self.data)
        data[HEAD] = ser(self.head)
        for i, root in self.sections.items():
            data[f'Contents/section{i}.xml'] = ser(root)
        pack(dst, data)


def pack(path, entries):
    # mimetype은 첫 항목이면서 압축하지 않아야 한글이 연다.
    with zipfile.ZipFile(new_path(path), 'x', zipfile.ZIP_DEFLATED) as z:
        z.writestr('mimetype', entries['mimetype'], compress_type=zipfile.ZIP_STORED)
        for name, data in entries.items():
            if name != 'mimetype':
                z.writestr(name, data)


# ── 글 읽기 ─────────────────────────────────────────────
def skipped(node):
    return any(a.tag in SKIP for a in node.iterancestors())


def text(node):
    return ''.join(''.join(t.itertext()) for t in node.iter(P+'t') if not skipped(t)).strip()


def own_text(p):
    return ''.join(''.join(t.itertext()) for t in p.findall(P+'run/'+P+'t')).strip()


def outer_tables(p):
    return [t for t in p.iter(P+'tbl') if next(t.iterancestors(P+'tbl'), None) is None and not skipped(t)]


def cell_text(tc, sep=' / '):
    return sep.join(s for s in (own_text(q) for q in tc.iter(P+'p') if not skipped(q)) if s)


def shown(p):
    """문단의 글. 문단 안에서 줄을 바꾼 자리는 ↵로 보여 준다."""
    out = []
    for t in p.findall(P+'run/'+P+'t'):
        out.append(t.text or '')
        for mark in t:
            out += ['↵' if mark.tag == P+'lineBreak' else ' ' if mark.tag in (P+'tab', P+'nbSpace', P+'fwSpace') else '', mark.tail or '']
    return ''.join(out).strip()


def readable(sec, i, p, columns=False):
    """문단 하나를 사람이 읽는 줄로 바꾼다. 표는 행마다 한 줄이다. 칸은 |, 칸 안의 문단은 /, 줄바꿈은 ↵로 나눈다.
    columns면 세다가 틀리기 쉬운 칸 앞에 ⟨2열⟩처럼 열 번호를 적는다. 네 열이 넘는 표의 첫 행, 빈칸 바로 뒤, 합친 칸 때문에 밀린 칸이다. 열은 0부터 센다."""
    here, lines = f'{sec}/{i}', []
    if shown(p):
        lines.append(f'[{here}] {shown(p)}')
    for box in p.iter(P+'drawText'):
        if next(box.iterancestors(P+'tbl'), None) is None and text(box):
            lines.append(f'[{here} 글상자] ' + ' '.join(s for s in (shown(q) for q in box.iter(P+'p')) if s))
    for cap in p.iter(P+'caption'):
        if text(cap):
            lines.append(f'[{here} 표 제목] {text(cap)}')
    for n, tbl in enumerate(outer_tables(p)):
        wide = columns and max((c for _, c in cells_of(tbl)), default=0) > 2
        for r, tr in enumerate(tbl.findall(P+'tr')):
            cells, due, gap = [], 0, False
            for tc in tr.findall(P+'tc'):
                at, said = int(tc.find(P+'cellAddr').get('colAddr')), ' / '.join(s for s in (shown(q) for q in tc.iter(P+'p') if not skipped(q)) if s)
                cells.append(f'⟨{at}열⟩'*(columns and said != '' and (at != due or gap or wide and r == 0))+said)
                due, gap = due+1 if at != due and not said else at+1, said == ''         # 밀린 첫 칸이 비었으면 표시는 그다음 글이 있는 칸에 단다
            if any(cells):
                lines.append(f'[{here}#{n}:{r}] ' + ' | '.join(cells))
    if not lines and next(p.iter(P+'pic'), None) is not None:
        lines.append(f'[{here}] (그림)')
    return lines


def spelled(q):
    """엑셀이나 기록에 적을 문단의 글. 표가 있으면 칸을 |로 나눈다. 칸을 붙여 적으면 제목과 담당 이름이 한 낱말이 된다."""
    return ' '.join(s.split('] ', 1)[1] for s in readable(0, 0, q)) if q.tag == P+'p' and outer_tables(q) else text(q).strip()


# ── 주소 ───────────────────────────────────────────────
ADDRESS = re.compile(r'(\d+)/(\d+)(?:#(\d+(?:\.\d+)*)(?::(\d+)(?:,(\d+))?)?)?')


def address(value):
    m = ADDRESS.fullmatch(str(value).strip())
    if not m:
        raise Problem(f'주소를 읽을 수 없습니다. {value!r} (예 3/25 또는 3/25#0:1,2)')
    sec, top, tbl, row, col = m.groups()
    return int(sec), int(top), tbl, None if row is None else int(row), None if col is None else int(col)


def span(value):
    """'3/25-3/40' 또는 '3/25'를 (구역, 시작, 끝+1)로 읽는다."""
    a, _, b = str(value).partition('-')
    sec, lo, *_ = address(a)
    sec2, hi, *_ = address(b or a)
    if sec != sec2 or hi < lo:
        raise Problem(f'범위는 같은 구역 안에서 앞에서 뒤로 적으세요. {value}')
    return sec, lo, hi+1


def spans(value):
    """범위를 [(구역, 시작, 끝+1)]로 읽는다. 구역을 넘는 범위는 쉼표로 이어져 있다."""
    return [span(v) for v in str(value or '').split(',') if v.strip()]


def joined(ranges):
    return ','.join(f'{s}/{lo}-{s}/{hi-1}' for s, lo, hi in ranges)


def between(book, start, end):
    """start(구역, 문단)부터 end 앞까지를 구역마다 나눈 범위."""
    out = []
    for s in sorted(book.sections):
        lo, hi = (start[1] if s == start[0] else 0), (end[1] if s == end[0] else len(book.tops(s)))
        if start[0] <= s <= end[0] and lo < hi:
            out.append((s, lo, hi))
    return out


def stretch(book, value):
    """--range. '1/787-5/3146'처럼 구역을 넘어도 되고, 끝이 문서보다 길면 문서 끝까지로 본다."""
    if not value or ',' in value:
        return [r for part in value.split(',') for r in stretch(book, part)] if value else []
    a, _, b = value.partition('-')
    start, end = address(a)[:2], address(b or a)[:2]
    if end < start:
        raise Problem(f'범위는 앞에서 뒤로 적으세요. {value}')
    return between(book, start, (end[0], min(end[1]+1, len(book.tops(end[0])))))


def covers(value, sec, top):
    return any(s == sec and lo <= top < hi for s, lo, hi in spans(value))


def tables_of(p):
    """문단 안 표를 '0', '0.1' 같은 경로로 찾는다."""
    paths, counts = {}, Counter()
    for tbl in p.iter(P+'tbl'):
        if skipped(tbl):
            continue
        parent = next(tbl.iterancestors(P+'tbl'), None)
        head = paths[parent]+'.' if parent is not None else ''
        paths[tbl] = head + str(counts[parent])
        counts[parent] += 1
    return {v: k for k, v in paths.items()}


def cells_of(tbl):
    out = {}
    for tr in tbl.findall(P+'tr'):
        for tc in tr.findall(P+'tc'):
            a = tc.find(P+'cellAddr')
            out[int(a.get('rowAddr')), int(a.get('colAddr'))] = tc
    return out


def resolve(book, value, tops=None):
    """주소가 가리키는 (최상위 문단, 표, 칸)을 돌려준다. 병합된 칸은 그 안의 어느 주소로도 찾는다.
    tops는 고치기 전에 적어 둔 문단 목록이다. 문단이 늘거나 옮겨져도 처음 주소로 찾게 한다."""
    sec, top, path, row, col = address(value)
    tops = tops[sec] if tops and sec in tops else book.tops(sec)
    if top >= len(tops):
        raise Problem(f'{sec}구역에는 문단이 {len(tops)}개입니다. {value}')
    p, tbl, tc = tops[top], None, None
    if path is not None:
        tbl = tables_of(p).get(path)
        if tbl is None:
            raise Problem(f'{value}에 표가 없습니다.')
        if col is not None:
            grid = cells_of(tbl)
            tc = grid.get((row, col))
            if tc is None:
                for (r, c), cand in grid.items():
                    s = cand.find(P+'cellSpan')
                    if r <= row < r+int(s.get('rowSpan')) and c <= col < c+int(s.get('colSpan')):
                        tc = cand
            if tc is None:
                raise Problem(f'{value}에 칸이 없습니다.')
    return p, tbl, tc


def nodes_at(book, value, tops=None):
    """위치가 가리키는 문단들. 문단, 범위, 칸(#0:1,2), 행(#0:1), 표(#0)를 모두 받는다."""
    if '#' not in str(value):
        out = []
        for sec, lo, hi in spans(value):
            found = (tops[sec] if tops and sec in tops else book.tops(sec))[lo:hi]
            if len(found) != hi-lo:
                raise Problem(f'범위가 문서를 벗어납니다. {value}')
            out += found
        return out
    _, tbl, tc = resolve(book, value, tops)
    row = address(value)[3]
    cells = [tc] if tc is not None else [c for (r, _), c in sorted(cells_of(tbl).items()) if row in (None, r)]
    if not cells:
        raise Problem(f'{value}에 행이 없습니다.')
    return [q for c in cells for q in c.findall(P+'subList/'+P+'p')]


def where_is(sec, i, top, para):
    """문단이 있는 자리의 주소. 칸 안이면 3/25#0:1,2, 아니면 3/25."""
    tc = next(para.iterancestors(P+'tc'), None)
    if tc is None:
        return f'{sec}/{i}'
    tbl, a = next(tc.iterancestors(P+'tbl')), tc.find(P+'cellAddr')
    path = next(k for k, t in tables_of(top).items() if t is tbl)
    return f"{sec}/{i}#{path}:{a.get('rowAddr')},{a.get('colAddr')}"


# ── 글자 모양 ───────────────────────────────────────────
def colourless(c):
    """번호와 글자색을 뺀 글자 모양"""
    c = copy.deepcopy(c)
    c.attrib.pop('id', None)
    c.attrib.pop('textColor', None)
    return ser(c)


class Colors:
    """원래 글자 모양을 두고 색만 다른 사본을 목록 맨 끝에 붙인다. 한글은 번호를 목록 순서로 읽는다."""

    def __init__(self, head, color=MARKS['빨간']):
        self.props = head.find('.//'+H+'charProperties')
        self.color, self.ids, self.thin, self.inks = color, {}, {}, defaultdict(set)

    def marked(self, cid):
        if cid not in self.ids:
            item = copy.deepcopy(self.props[int(cid)])
            self.ids[cid] = str(len(self.props))
            item.set('id', self.ids[cid])
            item.set('textColor', self.color)
            self.props.append(item)
            self.props.set('itemCnt', str(len(self.props)))
        return self.ids[cid]

    def narrowed(self, cid, rate, small=1):
        """너비를 rate배로 좁히고 크기를 small배로 줄인 글자 모양. 줄일 너비의 반은 자간에서, 나머지는 장평에서 뺀다. 칠한 글이면 칠하지 않은 사본도 목록에 둔다. 그래야 unmark가 원래 색을 안다."""
        if (plain := next((was for was, now in self.ids.items() if now == cid), None)) is not None:
            return self.marked(self.narrowed(plain, rate, small))
        look = self.props[int(cid)]
        if look.get('textColor') in MARKS.values():          # 전에 칠해 둔 파일이다. 색만 다른 모양이 하나면 그것이 칠하기 전 모양이다
            like = colourless(look)
            plains = {c.get('textColor', '#000000'): str(i) for i, c in enumerate(self.props) if c.get('textColor') not in MARKS.values() and colourless(c) == like}
            if len(plains) == 1:
                self.ids.setdefault(*plains.values(), cid)
                return self.marked(self.narrowed(*plains.values(), rate, small))
            if plains:          # 처음 색을 모르면 좁히지 않는다. 좁힌 모양에는 짝이 없어 unmark가 검정으로 되돌린다
                return cid
        if (cid, rate, small) not in self.thin:
            item = copy.deepcopy(look)
            ratio, gap = (item.find(H+name) for name in ('ratio', 'spacing'))
            apart = int(gap.get('hangul'))
            closer = min(apart, max(-12, round(apart-50*(1-rate))))
            for k, v in ratio.items():          # 자간은 장평을 매긴 너비에 곱해진다
                ratio.set(k, str(max(50, int(int(v)*min(1, rate*(100+apart)/(100+closer))))))
            for k, v in gap.items():
                gap.set(k, str(max(-50, int(v)+closer-apart)))
            item.set('height', str(int(int(item.get('height', '1000'))*small)))
            for c in self.props if not self.inks else ():
                self.inks[colourless(c)].add(c.get('textColor', '#000000'))
            ink = item.get('textColor', '#000000')
            while self.inks[colourless(item)]-{ink, *MARKS.values()}:          # 색만 다른 모양이 이미 있으면 unmark가 어느 색이었는지 모른다. 쓰지 않는 글자(사용자 정의 문자)의 자간을 달리해 가른다
                gap.set('user', str(int(gap.get('user') or 0)-1))
            self.inks[colourless(item)].add(ink)
            self.thin[cid, rate, small] = str(len(self.props))
            item.set('id', self.thin[cid, rate, small])
            self.props.append(item)
            self.props.set('itemCnt', str(len(self.props)))
        return self.thin[cid, rate, small]


def unmark(book):
    """이 도구가 칠한 색을 원래 색으로 되돌린다. 색만 다른 글자 모양이 하나면 그 색이다. 여럿이면 같은 문단의 가까운 글을 따르고,
    문단의 글이 모두 바뀌었으면 바탕이 같은 칸(칸 밖이면 본문)에서 같은 글자 모양에 가장 많이 쓴 색으로 한다. 알 수 없으면 검정이다."""
    def written():      # 문단마다 (놓인 칸의 바탕, 글이 있는 조각과 그 글자 모양)
        for root in book.sections.values():
            for p in root.iter(P+'p'):
                yield (next((tc.get('borderFillIDRef') for tc in p.iterancestors(P+'tc')), ''),
                       [(r, r.get('charPrIDRef', '0')) for r in p.findall(P+'run') if any(''.join(t.itertext()).strip() for t in r.findall(P+'t'))])

    props, black, twins, made = book.head.find('.//'+H+'charProperties'), '#000000', {}, {}
    ink, kind = {c.get('id'): c.get('textColor', black) for c in props}, {c.get('id'): colourless(c) for c in props}
    for i, colour in ink.items():
        twins.setdefault(kind[i], set()).add(colour)
    marked = {i: twins[kind[i]]-set(MARKS.values()) for i, colour in ink.items() if colour in MARKS.values()}       # 칠한 글자 모양 -> 원래 색일 수 있는 색들
    for i, colours in marked.items():
        props[int(i)].set('textColor', next(iter(colours)) if len(colours) == 1 else black)
    used = Counter((ground, kind.get(i), ink.get(i)) for ground, runs in written() for _, i in runs)
    for ground, runs in written():
        for n, (r, i) in enumerate(runs):
            if len(colours := marked.get(i, {black})) != 1:
                near = [(abs(n-m), ink[j]) for m, (_, j) in enumerate(runs) if j in ink and j not in marked and (ink[j] in colours or not colours)]
                colour = min(near)[1] if near else max(colours | {black}, key=lambda c: (used[ground, kind[i], c], c == black, c))
                if colour != black:
                    r.set('charPrIDRef', made.setdefault(colour, Colors(book.head, colour)).marked(i))
    return len(marked)


def blank(p):
    """글도 개체도 없는 빈 문단인가. 쪽을 맞추려고 넣은 빈 줄을 찾는 데 쓴다."""
    return not any(c.tag != P+'t' or (c.text or '').strip() or len(c) for r in p.findall(P+'run') for c in r)


def silent(p):
    """글도 개체도 없이 머리말이나 쪽 번호 같은 쪽 설정만 든 문단인가."""
    kinds = {P+t for t in ('header', 'footer', 'newNum', 'pageNum', 'pageHiding')}
    return not any(c.tag == P+'ctrl' and {x.tag for x in c}-kinds or c.tag not in (P+'t', P+'ctrl') or c.tag == P+'t' and ((c.text or '').strip() or len(c))
                   for r in p.findall(P+'run') for c in r)


def drop_lines(p):
    """줄 위치 정보를 지운다. 한글이 열 때 정확히 다시 계산하므로 어림값을 넣지 않는다."""
    for a in p.findall(P+'linesegarray'):
        p.remove(a)


# ── 문장 찾기와 바꾸기 ───────────────────────────────────
class Passage:
    """한 문단에서 탭·줄바꿈·개체로 끊기지 않고 이어진 글."""

    def __init__(self, para, slots):
        self.para, self.slots = para, slots
        self.text = ''.join(getattr(n, a) for n, a in slots)

    def shapes(self, a, b):
        """[a, b)에 쓰인 글자 모양들."""
        out, end = set(), 0
        for node, attr in self.slots:
            start, end = end, end+len(getattr(node, attr))
            if start < b and a < end:
                out.add(next(node.iterancestors(P+'run')).get('charPrIDRef', '0'))
        return out


HIDDEN = {P+t for t in ('pageHiding', 'pageNum', 'newNum', 'header', 'footer', 'bookmark')}      # 글 가운데 있어도 보이지 않는 조판 부호


def passages(node, hidden=False):
    for para in ([node] if node.tag == P+'p' else []) + [q for q in node.iter(P+'p') if q is not node]:
        if skipped(para) and not hidden:        # hidden이면 머리말이나 각주 안의 글
            continue
        slots = []
        for run in para.findall(P+'run'):
            for child in run:
                if child.tag != P+'t':
                    if slots and not (child.tag == P+'ctrl' and all(c.tag in HIDDEN for c in child)):
                        yield Passage(para, slots)
                        slots = []
                    continue
                if child.text:
                    slots.append((child, 'text'))
                for mark in child:
                    if slots:
                        yield Passage(para, slots)
                        slots = []
                    if mark.tail:
                        slots.append((mark, 'tail'))
        if slots:
            yield Passage(para, slots)


DOTS = str.maketrans({c: '·' for c in 'ㆍ․‧・•∙⋅･'} | {'～': '~', '∼': '~', '–': '-', '—': '-', '－': '-',
                     '“': '"', '”': '"', '‘': "'", '’': "'"})


# 부서나 사업 끝에 손으로 적으라고 둔 쪽의 제목. squeeze한 글과 견준다
NOTE_PAGE = re.compile(r'memo|메모|수정[·,및]?보완사항|수정보완사항', re.I)


def in_charge(dept, who):
    """담당으로 적힌 이름이 이 부서의 것인가. 교무기획부의 일을 '교무부장'으로, 생활안전부의 일을 '생활부'로 줄여 적기도 한다."""
    dept, who = squeeze(dept)[0], squeeze(who)[0]
    short = [w for s in re.split('[/·,()]', who) if re.search('(부|팀|실)장?$', s) and len(w := re.sub('(부|팀|실)장?$', '', s)) > 1]
    return any(w.removesuffix('부') in who for w in re.split('[/·]', dept) if w) or any(w in dept for w in short)


# 성씨로 시작하는 세 글자 낱말만 든 칸. 표의 담당자 이름은 알아볼 말로 쓰지 않는다
PERSON = re.compile(r'(?:[김이박최정강조윤장임한오서신권황안송전홍유고문양손배백허남심노하곽성차주우구민류나진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국은편용예경봉사]'
                    r'[가-힣]{2}[\s,/·]*)+')


# 성씨로 시작하지만 이름이 아닌 말. 여러 학교 계획서의 괄호 안에 되풀이해 나온 것들이다
ORDINARY = set('전교생 전학년 고학년 방과후 도서관 도서실 위원회 신입생 여학생 남학생 전입생 유치원 주무관 기간제 조리사 조리원 전담사 봉사자 원어민 전문가 도우미 지킴이 선생님 '
               '변호사 경찰관 조사관 상담사 강사비 인건비 봉사료 사용료 방송실 방송부 방송반 전산실 조리실 성찰실 연구실 인쇄실 연수실 문예체 예체능 육상부 연구부 양궁부 배구부 정보부 전체형 '
               '하반기 신학기 우천시 전일제 연계형 선택형 공모형 서울시 지원청 지원팀 위센터 장애인 외국인 사회성 전년도 차년도 도움반 사랑반 나래반 문화관 소강당 민간인 학부모 '
               '공로상 구성원 위원장 지부장 구청장 여강사 남강사 전교사 이면지 양호실 서무실 경비실 '
               '전람회 공청회 공제회 박람회 강연회 송별회 송년회 신년회 이사회 장학회 봉사회 여성회 사은회 문학회 경연회 기념회 연합회 조찬회 오찬회 만찬회 반상회 '
               '이용자 이수자 이동식 이메일 박물관 최우수 정규직 정기적 정서적 정회원 강사진 조리장 조사자 장학사 장학관 장학금 임시직 임원진 한부모 한국어 한국사 한글날 한의사 오전반 오후반 서비스 신청자 신청서 신규자 '
               '권역별 안내자 안내장 안내문 안전망 전담자 전임자 전문의 전학생 전시실 전시회 전출생 전산원 홍보물 유공자 문서함 문화원 문화재 양육자 배식원 배움터 백일장 심사자 심사원 심의회 심리사 노인회 노동자 '
               '하교후 하굣길 성교육 성평등 성폭력 성희롱 성과급 차상위 차시별 주말반 주관자 주민회 주방장 주차장 우수교 우수자 우체국 구급차 구급대 민원실 민원인 나머지 진행자 지도자 지역민 지원금 지원자 채용자 원격지 '
               '방문자 방문객 방학중 방학식 공무원 공연장 공동체 공휴일 여교사 여행사 추진자 추천자 도서반 도예가 소방관 소방서 소방차 소모임 소감문 선수단 선거일 설명회 설문지 연구자 연구원 연구회 연주회 연락처 '
               '위생사 위탁자 표창장 기획사 기능직 기관장 반주자 금요일 육상반 인솔자 인력풀 인터넷 인원수 제출자 제작자 모둠장 국악반 은행원 편집자 용역사 예술가 예절실 경찰서 경비원 사회자 사무원 사무실 사서실 '
               '사진사 사업자 '
               '사이버 사회적 반드시 사고력 기르기 나이스 정보화 기자재 이야기 제헌절 우리는 사람들 주제별 유연성 문해력 배려의 경제적 강사료 현충일 전환기 정원외 구입비 사춘기 소모품 사교육 인프라 기록물 지역사 소규모 유인물 마스크 서답형 민방위 '
               '사용자 모둠별 노트북 성탄절 전출입 인증서 마무리 나만의 사업의 전직원 공무직 지자체 모니터 제증명 노동절 지속형 기록지 국경일 지원실 임명장 전교원 연락망 설연휴 서버실 지원서 기준안 정례화 이벤트 설명서 주의보 도시락 배당표 인증제 '
               '예술제 한국인 나눔이 기념식 정수기 선다형 공연을 예약제 기수별 연결성 유가족 기안문 공놀이 예시안 전교실 신발장 우수상 전광판 예술로 구령대 지전가 위촉장 전학급 원고료 지방의 선진형 마니또 국내산 남교사 봉사직 소나무 조회대 '
               '유권자 소주제 사회정 공부방 공공선 노원구 지정일 지휘자 구급낭 노란색 예비비 강낭콩 위생복 안정실 원마커 반일제 반성문 문진표 선관위 연면적 위촉직 장려상 성북구 고구마 옥수수 예술실 모둠북 여행지 은평구 마당을 기사문 사회봉 선포식 '
               '전과목 정보관 전출자 위생모 도메인 강의형 안심벨 소고춤 편지글 장애학 유희실 강북구 용산구 모듬북 위생화 진달래 예비기 국악실 도담실 전기실 도라지 추석연 오케스 도시형 마중물 공사비 정보실 전교어 방향제 모듈러 고추장 진위형 '
               '고정급 전기문 장영실 도담터 여직원 유레카 오르프 기독교 전지역 조정실 문제행 도담관 연구사 양변기 기본료 구학년 한울채 공급처 반출조 표현실 신청교 도담채 하늘채 지하실 배움실 백목련 지체장 지혜숲 정정대 사안시 남부청 '
               '구지정 남직원 지원중 지급용 오름터 연번제 연결형 도보권 도담방 신체적 성매매 이수증 추천서 이름표 마이크 예결산 지도비 노인정 기울임 구급약 기간별 기관용 이력서 원아워'.split())
MASK = '○○○'
AFTER = r'(?![가-힣])|(?:은|는|이|가|을|를|과|와|의|도|만|께|께서|에게|님|선생님|선생|교사|부장|교감|교장)+(?![가-힣])'         # 이름 뒤에 올 수 있는 말. '정지원부', '이수현황'은 이름이 아니다
POST = re.compile('담당(?:자|교사|교원|자명|자성명)?|성명|이름|교사(?:명|이름|성명)|책임자|작성자|업무담당(?:자)?')          # 사람 이름을 적는 열의 머리글. '담당 업무', '담당 구역'은 아니다


# '무엇 : 이름'에서 사람을 가리키는 말. 뒤에 '(2명)'이 붙기도 한다
DUTY = re.compile(r'(?:교장|교감|교사|강사|[부팀실원단회반의대]장|위원장?|간사|총무|서기|감사|담임|담당(?:자|관)?|책임자?|보안관|지킴이|도우미|봉사자?|상담사|복지사|영양사|조리사|사서|주무관|실무사|행정사|전담사|돌봄사|지도사?|'
                  r'관리자|운영자|인솔자?|진행자?|사회자?|발표자?|작성자?|당직자?|대표자?|코치|감독|코디|코디네이터|튜터|서포터즈?|미화원?|경비원?|(?:행정|급식|교무|보건|도서|준비|상담)실|확인|성명|이름)\s*(?:[(（][^()（）]{1,12}[)）])?\s*$')
LISTED = r'[가-힣]{3}(?![가-힣])(?:\s*[(（][^()（）]{1,12}[)）])?'


def old_marks(roots, head, color='빨간파란'):
    """바뀐 곳 표시와 헷갈릴 만한, 원래부터 빨갛거나 파란 글이 몇 곳인지 센다."""
    def vivid(c):
        r, g, b = (int(c[k:k+2], 16) for k in (1, 3, 5))
        return c not in MARKS.values() and g < 90 and ('빨간' in color and r > 190 and b < 90 or '파란' in color and b > 190 and r < 90)

    ids = {c.get('id') for c in head.iter(H+'charPr') if len(c.get('textColor', '')) == 7 and vivid(c.get('textColor'))}
    return sum(1 for root in roots for r in root.iter(P+'run') if r.get('charPrIDRef') in ids
               and any((t.text or '').strip() for t in r.findall(P+'t')))


def named_people(s):
    """이름만 늘어놓은 글이면 그 이름들."""
    words = [w for w in re.split(r'[\s,/·]+', s.strip()) if w]
    return words if words and all(len(w) == 3 and PERSON.fullmatch(w) and w not in ORDINARY and w[-1] not in '부팀반단과' for w in words) else []


def people(book):
    """계획서에 적힌 담당자 이름. 한 번 찾은 것은 그 문서에 적어 둔다. 따로 모아 두면 다 쓴 문서가 수백 MB씩 메모리에 남는다."""
    if book.known is None:
        book.known = find_people(book)
    return book.known


def find_people(book):
    """한 줄 표로 된 제목의 칸, 머리글이 '담당'인 칸, 부서나 직무 뒤의 괄호에서 이름을 찾는다."""
    names = set()
    for p in (p for sec in book.sections for p in book.tops(sec)):
        for tbl in outer_tables(p):
            grid = cells_of(tbl)
            one, heads = len(tbl.findall(P+'tr')) == 1, {c: squeeze(cell_text(tc, ''))[0] for (r, c), tc in grid.items() if r == 0}
            mine = {n for (r, c), tc in grid.items() if c and one or r and POST.fullmatch(heads.get(c, '')) for n in named_people(cell_text(tc, ' '))}
            names |= mine | {n for s in (cell_text(tc, ' ') for tc in grid.values() if len(mine) > 2) for m in re.finditer(r'[(（]([^()（）]{3,60})[)）]', s) for n in named_people(m[1])}          # 업무분장표는 '디벗 관리(이름)'처럼도 적는다
        for m in re.finditer(r'(?<=[부실팀반장사원감])\s*[(（]([가-힣\s,/·]{3,60})[)）]', text(p)):
            names.update(named_people(m[1]))
        for s in (own_text(q) for q in p.iter(P+'p') if not skipped(q)):          # 신청서 예시의 '이름(5-2)'까지. 표의 글을 이어 붙이면 앞 칸의 글이 이름에 붙으므로 문단마다 본다. '장학생(6학년 2명)'은 이름이 아니다
            names.update(n for m in re.finditer(r'(?<![가-힣])([가-힣]{3})\s?[(（]\s*\d\s*(?:-|학년)\s*\d+(?!\s*명|\d)', s) for n in named_people(m[1]))
            for m in re.finditer(rf'([^:：,/]{{1,30}})[:：]\s*({LISTED}(?:\s*[,·/、]\s*{LISTED})*)(?=\s*(?:$|[,/·、.;]))', s):          # '학교보안관 : 김하늘, 이바다'처럼 직무 뒤에 이름만 적은 곳
                if DUTY.search(m[1]):
                    names.update(n for w in re.split('[,·/、]', re.sub('[(（][^()（）]*[)）]', '', m[2])) for n in named_people(w))
    return names


def masked(s, names):
    """글에서 담당자 이름을 ○○○으로 가린다."""
    return re.sub(rf"(?<![가-힣])(?:{'|'.join(sorted(names))})(?={AFTER})", MASK, s) if names else s


def veil(wb, names):
    """엑셀에 적힌 담당자 이름을 모두 가린다. 엑셀은 여러 사람이 돌려 본다."""
    for c in (c for ws in wb for row in ws.iter_rows() for c in row if isinstance(c.value, str)):
        if (s := masked(c.value, names)) != c.value:
            c.value, c.data_type = s, 's'         # 값을 다시 넣으면 '='로 시작하는 글이 수식이 된다


def unveil(said, shown, real):
    """엑셀에서 고쳐 주신 글(said)의 ○○○을 이름으로 되돌린다. shown은 적혀 나온 글, real은 그 처음 글. 수가 달라 누구인지 알 수 없으면 None."""
    names = [real[m.start():m.end()] for m in re.finditer(MASK, shown)] if len(shown) == len(real) else []
    if said.count(MASK) != len(names):
        return None
    return re.sub(MASK, lambda _, rest=iter(names): next(rest), said)


JOBS = re.compile('(?:학교|전문|초등|교내|순회)*(상담|보건|영양|사서|특수)')          # 부서와 따로 맡은 사람이 있는 직무


def elsewhere(who, dept, depts, jobs=False):
    """담당으로 적힌 이름이 다른 부서나 팀의 것인가. '보건교사'처럼 직무만 적힌 것은 어느 부서의 일인지 알 수 없어, jobs일 때만 본다."""
    if not who or in_charge(dept, who):
        return False
    said = squeeze(who)[0]
    return bool(any(in_charge(d, who) for d in depts if d and d != dept) or re.search(r'팀|센터|실장|행정실|지원\d|(?<![학년\d])부장', said)
                or jobs and (m := JOBS.match(said)) and m[1] not in squeeze(dept)[0])


def squeeze(s):
    """공백과 눈에 보이지 않는 문자를 빼고 비슷한 기호를 하나로 맞춘 글과, 글자마다의 원래 위치."""
    return (_squeezed if len(s) < 2000 else _squeezed.__wrapped__)(s)           # 같은 문단을 고침마다 되풀이해 찾으므로 한 번 셈한 것을 적어 둔다


@lru_cache(maxsize=2**16)
def _squeezed(s):
    keep = [(c, i) for i, c in enumerate(s.translate(DOTS)) if c.isprintable() and c != ' ']       # PDF 글에는 글머리표마다 제어 문자가 끼어 있다
    return ''.join(c for c, _ in keep), [i for _, i in keep]


def flat(s):
    """두 글이 같은지 견줄 때. 띄어쓰기와, 보여 줄 때 넣는 칸(|), 문단(/), 줄바꿈(↵) 기호를 뺀다."""
    return squeeze(re.sub('[↵|/]', '', s))[0]


def alike(s, target):
    """띄어쓰기와 가운뎃점이 달라도 target과 같은 곳의 (시작, 끝)을 모두 찾는다."""
    a, where = squeeze(s)
    b, _ = squeeze(target)
    return [(where[m.start()], where[m.end()-1]+1) for m in re.finditer(re.escape(b), a)] if b else []


def plain_code(x):
    """계획서에 적힌 사업 번호. name_codes가 붙인 부서 이름과 순번을 뗀다. '숲부 1-1-2(1)'이면 1-1-2다."""
    return re.sub(r'\(\d+\)$', '', x['번호']).split(' ')[-1]


def spots(s, target):
    """글에서 target이 나오는 (시작, 끝)을 모두 찾는다. 똑같은 곳이 없으면 띄어쓰기와 가운뎃점 차이는 넘어간다."""
    return [m.span() for m in re.finditer(re.escape(target), s)] or alike(s, target)


def starts_word(s, a):
    """a에서 시작하는 말이 낱말의 머리이거나 합친 말의 뒷부분인가. '윤독도서' 안의 '독도', '식생활지도' 안의 '생활지도'처럼 앞에 한 글자만 있으면 다른 낱말이다."""
    return len(re.search('[가-힣]*$', s[:a])[0]) != 1


def in_number(s, a, b):
    """[a, b)가 더 긴 번호나 수의 일부인가. '1-1-3' 안의 '1-1'과 '12시간' 안의 '2시간'은 다른 것이다."""
    return bool(s[a:a+1].isdigit() and re.search(r'\d[-.]?$', s[:a]) or s[b-1:b].isdigit() and re.match(r'[-.]?\d', s[b:]))


# 이름이 끝난 자리: 글의 끝, 빈칸, 부호, 조사
CLOSED = re.compile(r'$|\W|(?:은|는|이|가|을|를|과|와|의|에|도|만|나|로|으로|이나|에서|에게|까지|부터|보다|처럼|마다|이며|이고|이다|입니다)+(?![가-힣])')


def named(s, old, new):
    """이름 old를 new로 바꿀 곳의 (시작, 끝, 그 이름이 맞는가, 그 이름이 든 낱말).
    띄어쓰기가 다르고 뒤에 다른 말이 이어지면 다른 말일 수 있다('생활부'와 '생활 부적응'). 붙여 썼으면 더 긴 말('생활부장')도 그 이름으로 본다.
    번호는 앞뒤가 숫자로 이어지면 다른 번호이고, 하이픈만 이어지면 알 수 없다."""
    if not (found := alike(s, old)):
        return []
    plain, out = s.translate(DOTS), []
    exact = [m.span() for m in re.finditer(re.escape(old.translate(DOTS)), plain)]
    # 이미 새 이름인 곳. 띄어쓰기를 고치려는 것이면 새 이름과 똑같은 곳만이다
    done = [m.span() for m in re.finditer(re.escape(new), s)] if squeeze(old)[0] == squeeze(new)[0] else alike(s, new)
    for a, b in sorted(exact+[(a, b) for a, b in found if all(b <= x or y <= a for x, y in exact)]):
        if in_number(s, a, b) or any(x <= a and b <= y for x, y in done):
            continue
        more = next(k for k in range(len(s)-b+1) if CLOSED.match(plain[b+k:]))         # 뒤에 이어진 말의 길이
        dash = s[a].isdigit() and plain[a-1:a] == '-' or s[b-1].isdigit() and plain[b:b+1] == '-'       # '1-1-1-가'는 더 긴 번호일 수 있다
        out.append((a, b, not dash and (not more or (a, b) in exact), re.search(r'\w*$', s[:a])[0]+s[a:b+more]))
    return out


def rename(s, picked):
    """[(시작, 끝, 새 이름)]을 한 번에 바꾼 글. 뒤에 붙은 조사도 맞춘다."""
    made, end = '', 0
    for a, b, new in sorted(picked):
        right, size = particle(new, s[b:])
        made, end = made+s[end:a]+new+right, b+size
    return made+s[end:]


def trace(old, new, a, b):
    """고치기 전 글 old의 [a, b)가 고친 글 new에서는 어디인지. 앞뒤에 그대로 남은 글 사이를 그 자리로 본다."""
    lo = 0
    for i, k, n in SequenceMatcher(None, old, new, False).get_matching_blocks():
        if i < a:
            lo = k+min(n, a-i)
        if i+n > b:
            return lo, k+max(0, b-i)
    return lo, len(new)


def loosen(para):
    """고정폭 빈칸과 묶음 빈칸을 보통 빈칸으로 바꾼다. 화면에는 똑같이 보이므로 글을 고칠 문단에서만 바꿔 준다."""
    for m in [m for t in para.findall(P+'run/'+P+'t') for m in t if m.tag in (P+'fwSpace', P+'nbSpace')]:
        before, t = m.getprevious(), m.getparent()
        if before is None:
            t.text = (t.text or '')+' '+(m.tail or '')
        else:
            before.tail = (before.tail or '')+' '+(m.tail or '')
        t.remove(m)


def loosen_near(node, target):
    """target이 든 문단의 빈칸만 loosen으로 바꾼다. 빈칸에서 나뉜 글을 놓치지 않게 찾기 전에 부른다."""
    for q in {next(m.iterancestors(P+'p')) for m in node.iter(P+'fwSpace', P+'nbSpace')}:
        if squeeze(target)[0] in squeeze(own_text(q))[0]:
            loosen(q)


def find_all(nodes, target):
    """target이 있는 (이어진 글, 시작, 끝) 모두. 숫자 번호의 일부만 맞은 것은 다른 번호로 본다."""
    for node in nodes:
        loosen_near(node, target)
    return [(part, a, b) for node in nodes for part in passages(node) for a, b in spots(part.text, target) if not in_number(part.text, a, b)]


def apart_from(nodes, want):
    """글을 못 찾았을 때 어디서부터 다른지. 따옴표 하나나 조사 하나가 다른 때가 많다."""
    best = (0, 0, '')
    for part in (part for node in nodes for part in passages(node)):
        s, lo, hi = squeeze(part.text)[0], 0, len(want)
        while lo < hi:          # 앞에서부터 몇 글자까지 그대로 있나
            mid = (lo+hi+1)//2
            lo, hi = (mid, hi) if want[:mid] in s else (lo, mid-1)
        best = max(best, (lo, s.find(want[:lo])+lo, s))
    same, at, s = best
    return f' 앞의 {same}글자까지는 같고 그다음이 다릅니다. 문서는 "{s[max(0, at-8):at]}[{s[at:at+10]}]", 적은 글은 "{want[max(0, same-8):same]}[{want[same:same+10]}]".' if same >= 6 else ''


def find_once(nodes, target, label):
    """여러 문단에서 정확히 한 곳만 찾는다."""
    hits = find_all(nodes, target)
    if not hits:
        want, why = flat(target), 'outline.py --show로 원문을 그대로 옮기세요.'
        if want and want in flat(''.join(text(n) for n in nodes)):
            why = '칸(|), 문단(/), 줄바꿈(↵)이나 탭을 사이에 두고 나뉜 글입니다. 나뉜 앞뒤를 따로 적으세요.'
            groups = {}
            for part in (part for node in nodes for part in passages(node)):
                groups.setdefault(part.para, []).append(part.text.strip())
            for para, parts in groups.items():
                if want in flat(''.join(parts)):
                    near = [s for s in parts if s and (squeeze(s)[0] in want or want[:4] in squeeze(s)[0] or want[-4:] in squeeze(s)[0])]
                    why += ' 이렇게 나뉘어 있습니다. '+' '.join(f'"{s[-40:]}"' for s in near[:5])
        else:
            why += apart_from(nodes, want)
        raise Problem(f'{label} 지금 문장을 찾지 못했습니다. "{target[:30]}" {why}')
    if len(hits) > 1:
        raise Problem(f'{label} 같은 문장이 {len(hits)}곳에 있습니다. 위치를 더 좁히거나 문장을 길게 적으세요. "{target[:30]}"')
    return hits[0]


def strips(paras):
    """문단들의 이어진 글과, 글을 모두 이었을 때 저마다 시작하는 자리."""
    out, at = [], 0
    for part in (part for p in paras for part in passages(p) if part.para is p):
        out.append((at, part))
        at += len(part.text)
    return out


def widest(parts, a, b):
    """strips에서 [a, b)를 가장 많이 담은 (이어진 글, 시작, 끝)."""
    at, part = max(parts, key=lambda t: min(b, t[0]+len(t[1].text))-max(a, t[0]))
    return part, max(a-at, 0), min(b-at, len(part.text))


def find_note(nodes, target):
    """메모를 달 (문단, 시작, 끝). 자리는 그 문단의 글을 모두 이어서 센다. 없거나 여러 곳이면 find_once처럼 멈춘다.
    계산식이나 탭, 한 칸의 여러 문단으로 나뉜 글이면 가장 긴 조각에, 한 칸에 똑같은 줄이 되풀이되면 더 좁혀 적을 길이 없으므로 첫 줄에 단다."""
    def cell(q):
        return next(q.iterancestors(P+'tc'), q)

    hits, groups = find_all(nodes, target), {}
    if not hits:
        for q in (q for n in nodes for q in n.iter(P+'p') if not skipped(q)):
            groups.setdefault(cell(q), []).append(q)
        for parts in map(strips, groups.values()):
            s = ''.join(part.text for _, part in parts)
            hits += [widest(parts, a, b) for a, b in alike(s, target.replace('↵', '')) if not in_number(s, a, b)]
    elif len({cell(part.para) for part, _, _ in hits}) == 1 and all(squeeze(own_text(part.para))[0] == squeeze(target)[0] for part, _, _ in hits):
        hits = hits[:1]
    if len(hits) != 1:
        find_once(nodes, target, '')          # 까닭을 알리며 멈춘다
    return in_para(*hits[0])


def in_para(part, a, b):
    """이어진 글에서 센 [a, b)를 (문단, 시작, 끝)으로. 자리는 그 문단의 글을 모두 이어서 센다."""
    at = next(at for at, q in strips([part.para]) if q.slots[0][0] is part.slots[0][0])
    return part.para, at+a, at+b


def words(s):
    return re.findall(r'\s+|\S+', s)


LABEL = re.compile(r'\s*(?:\S*\d[.)\]>]?|[(\[<]?[가-하A-Za-z][.)\]>]|[Ⅰ-Ⅻ①-⑳][.)\]>]?|[^\s:：]+\s?[:：])\s*')          # '1-1-1', '가.', 'Ⅴ-1', '특색1', '사업명:'


def respace(p, more):
    """'이름        부서'처럼 빈칸으로 벌려 적은 글의 가장 긴 빈칸을 more개 늘린다. 음수면 줄이되 두 개는 남긴다. '1-1-1    이름'처럼 번호나 머리말 뒤에 띄운 것은 건드리지 않는다."""
    gaps = [(part, m) for part in passages(p) for m in re.finditer(r'(?<=\S)\s{3,}(?=\S)', part.text) if not LABEL.fullmatch(part.text[:m.start()])]
    if not gaps or not more:
        return
    part, gap = max(gaps, key=lambda g: len(g[1][0]))
    more, at = max(2, len(gap[0])+more)-len(gap[0]), gap.start()
    for node, attr in part.slots:          # 빈칸에는 색을 입힐 것이 없으니 글자를 바로 더하고 뺀다
        s = getattr(node, attr)
        if at < len(s):
            here = len(s[at:])-len(s[at:].lstrip())
            put = max(0, here+more)
            setattr(node, attr, s[:at]+' '*put+s[at+here:])
            more -= put-here
            if not more or at+here < len(s):
                break
            at = 0          # 빈칸이 다음 조각으로 이어진다
        else:
            at -= len(s)
    drop_lines(p)


def rewrite(part, a, b, new, colors):
    """part의 [a, b)를 new로 바꾼다. 바뀐 낱말만 색을 입히고 나머지 글자 모양은 지킨다."""
    old = part.text[a:b]
    pieces = {i: [] for i in range(len(part.slots))}
    starts, pos = [], 0
    for n, attr in part.slots:
        starts.append(pos)
        pos += len(getattr(n, attr))
    total = pos

    def owner(i):
        return max(k for k, s in enumerate(starts) if s <= min(i, total-1))

    def keep(lo, hi):
        while lo < hi:
            k = owner(lo)
            stop = min(hi, starts[k+1] if k+1 < len(starts) else total)
            pieces[k].append((part.text[lo:stop], False))
            lo = stop

    keep(0, a)
    x, y = words(old), words(new)
    pos = a
    for op, i, j, k, m in SequenceMatcher(None, x, y, autojunk=False).get_opcodes():
        size = len(''.join(x[i:j]))
        if op == 'equal':
            keep(pos, pos+size)
        elif m > k:
            pieces[owner(pos)].append((''.join(y[k:m]), True))
        pos += size
    keep(b, total)
    for k in reversed(range(len(part.slots))):
        _place(part.slots[k], pieces[k], colors)
    drop_lines(part.para)


def _place(slot, pieces, colors):
    """조각을 글자 모양별 run으로 나눠 넣는다. 같은 hp:t에 있던 탭·줄바꿈은 순서대로 지킨다."""
    node, attr = slot
    if not any(mark for _, mark in pieces):
        setattr(node, attr, ''.join(s for s, _ in pieces))
        return
    t = node if attr == 'text' else node.getparent()
    run = t.getparent()
    rest = list(run)[run.index(t)+1:]
    for child in rest:
        run.remove(child)
    cut = 0 if attr == 'text' else list(t).index(node)+1
    if cut < len(t):
        tail = ET.Element(P+'t', dict(t.attrib))
        tail.extend(list(t)[cut:])
        rest.insert(0, tail)
    if attr == 'text':
        run.remove(t)
    else:
        node.tail = None
    base, current = run.get('charPrIDRef', '0'), run
    for s, mark in [(s, m) for s, m in pieces if s] + ([(None, False)] if rest else []):
        cid = colors.marked(base) if mark and colors else base
        if current.get('charPrIDRef', '0') != cid:
            other = ET.Element(P+'run', dict(run.attrib), charPrIDRef=cid)
            current.addnext(other)
            current = other
        if s is None:
            current.extend(rest)
        else:
            ET.SubElement(current, P+'t', dict(t.attrib)).text = s
    if not len(run):
        run.getparent().remove(run)


def make_paragraph(like, value, colors):
    """like 문단의 문단 모양, 첫 글자 모양, 앞쪽 빈칸(들여쓰기)을 따르는 새 문단을 만든다."""
    before = ''.join(''.join(t.itertext()) for t in like.findall(P+'run/'+P+'t'))
    if not value[:1].isspace():
        value = before[:len(before)-len(before.lstrip())] + value
    p = ET.Element(P+'p', dict(like.attrib))
    p.set('id', '0')
    p.set('pageBreak', '0')
    p.set('columnBreak', '0')
    runs = [r for r in like.findall(P+'run') if any((t.text or '').strip() for t in r.findall(P+'t'))]
    runs = runs or like.findall(P+'run')
    said = Counter()          # 앞의 두어 글자만 굵은 문단을 본떠 모두 굵게 만들지 않게, 가장 많이 쓰인 모양을 따른다
    for r in runs:
        said[r.get('charPrIDRef', '0')] += len(''.join(''.join(t.itertext()) for t in r.findall(P+'t')).strip())
    cid = max(said, key=said.get, default='0')
    run = ET.SubElement(p, P+'run', charPrIDRef=colors.marked(cid) if colors else cid)
    ET.SubElement(run, P+'t').text = value
    return p


def bullet(s):
    """줄 앞의 글머리. '◆', '-', '1.', '가.', '①'. 없으면 빈 글"""
    m = re.match(r'\s*(?:([^\w\s가-힣(\[「『"\'“‘<])|(\d{1,2}[.)])|([가-하][.)])|([Ⅰ-Ⅻ])|([①-⑳]))', s)
    return next((v if n == 0 else '1가Ⅰ①'[n-1] for n, v in enumerate(m.groups()) if v), '') if m else ''


def likes(paras, lines):
    """새 줄마다 본뜰 옛 문단. 줄 수가 같으면 차례대로, 다르면 글이 비슷한 줄을 먼저 짝짓는다. 새로 끼어든 줄은 글머리가 같은 줄을, 글머리가 없으면 본문 줄을 따른다. 소제목의 굵은 글씨가 본문에 번지지 않게 한다."""
    if len(paras) == len(lines) or len(paras) < 2:
        return [paras[min(i, len(paras)-1)] for i in range(len(lines))]
    out, at = [], 0
    marked = {id(q): bullet(own_text(q)) for q in paras}
    look = lambda q: (q.get('paraPrIDRef'), next((r.get('charPrIDRef') for r in q.findall(P+'run') if any((t.text or '').strip() for t in r.findall(P+'t'))), None))
    plain = [q for q in paras if not marked[id(q)] and own_text(q)]
    most = Counter(map(look, plain)).most_common(1)
    body = next((q for q in plain if look(q) == most[0][0]), None) if most else None
    for s in lines:
        rate, k = max(((SequenceMatcher(None, squeeze(own_text(q))[0], squeeze(s)[0], False).ratio(), -i) for i, q in enumerate(paras) if i >= at), default=(0, 0))
        if rate >= .6:
            out.append(paras[-k])
            at = 1-k
        else:
            mark = bullet(s)
            same = next((q for q in paras if mark and marked[id(q)] == mark), None if mark else body) if s.strip() else None
            out.append(same if same is not None else out[-1] if out else paras[0])
    return out


def set_cell(tc, value, colors=None):
    """칸의 글을 통째로 바꾼다. 합계 계산식(FORMULA)은 남기고 보이는 값만 고친다."""
    paras = tc.findall(P+'subList/'+P+'p')
    lines = str(value).split('\n')
    if any(n.tag not in (P+'t', P+'ctrl') for q in paras for n in q.findall(P+'run/*')):
        raise Problem('칸 안에 그림이나 다른 표가 있어 통째로 바꿀 수 없습니다.')
    fields = [f for q in paras for f in q.iter(P+'fieldBegin')]
    if fields:
        if len(paras) != 1 or len(lines) != 1 or any(f.get('type') != 'FORMULA' for f in fields):
            raise Problem('메모나 링크가 있는 칸입니다. 바꾸기로 문장만 고치세요.')
        inside, slots = False, []
        for node in paras[0].iter():
            inside = True if node.tag == P+'fieldBegin' else False if node.tag == P+'fieldEnd' else inside
            if node.tag == P+'t' and not skipped(node):
                slots.append((inside, node))
        target = next((n for inn, n in slots if inn), None)
        if target is None:
            raise Problem('계산식 칸의 값을 찾지 못했습니다. 한글에서 직접 고치세요.')
        for _, node in slots:
            for child in list(node):
                node.remove(child)
            node.text = lines[0] if node is target else ''
        if colors:
            run = target.getparent()
            run.set('charPrIDRef', colors.marked(run.get('charPrIDRef', '0')))
        drop_lines(paras[0])
        return
    made, kept = [], set()
    for like, s in zip(likes(paras, lines), lines, strict=True):
        parts = list(passages(like)) if like not in kept and squeeze(s)[0] else []
        if len(parts) == 1 and SequenceMatcher(None, squeeze(parts[0].text)[0], squeeze(s)[0], False).ratio() >= .6:         # 그대로인 줄은 두고, 조금 고친 줄은 고친 말만 칠한다
            kept.add(like)
            if parts[0].text.strip() != s.strip():
                rewrite(parts[0], 0, len(parts[0].text), s if s[:1].isspace() else parts[0].text[:len(parts[0].text)-len(parts[0].text.lstrip())]+s, colors)
            made.append(like)
        else:
            made.append(make_paragraph(like, s, colors))
    parent = paras[0].getparent()
    at = parent.index(paras[0])
    for q in paras:
        parent.remove(q)
    for i, q in enumerate(made):
        parent.insert(at+i, q)


def folded(q, heights, room):
    """낱말째 줄을 바꿀 때의 줄 수. 좁은 칸에서는 너비를 나눈 것보다 많아진다."""
    lines, used, word = 1, 0, 0
    for run in [*q.findall(P+'run'), None]:
        for c in ' ' if run is None else ''.join(''.join(t.itertext()) for t in run.findall(P+'t')):
            wide = 0 if run is None else heights.get(run.get('charPrIDRef'), 1000)*(1 if ord(c) > 0x2e80 else .52)
            if c != ' ':
                word += wide
                continue
            if used and used+word > room:
                lines, used = lines+1, 0
            used += word
            while used > room:
                lines, used = lines+1, used-room
            used, word = used+wide, 0
    return lines+sum(1 for _ in q.iter(P+'lineBreak'))


def text_width(q, heights):
    """문단의 글을 한 줄로 늘어놓은 어림 너비. 한글은 글자 크기만큼, 영문·숫자·빈칸은 그 절반쯤이다."""
    return sum(heights.get(run.get('charPrIDRef'), 1000)*(1 if ord(c) > 0x2e80 else .52)
               for run in q.findall(P+'run') for t in run.findall(P+'t') for c in ''.join(t.itertext()))


def room_in(tc):
    """칸에서 글이 들어가는 너비"""
    m = tc.find(P+'cellMargin')
    return max(1, int(tc.find(P+'cellSz').get('width'))-(int(m.get('left'))+int(m.get('right')) if m is not None else 1000))


def crowding(tc, heights):
    """칸 너비에 견준 가장 긴 문단의 길이. '한 줄로 입력' 칸이면 1.25를 넘을 때부터 글자가 겹쳐 보인다."""
    return max((text_width(q, heights) for q in tc.findall(P+'subList/'+P+'p')), default=0)/room_in(tc)


def char_heights(head):
    return {c.get('id'): int(c.get('height', '1000')) for c in head.iter(H+'charPr')}


def particle(word, tail):
    """word 뒤에 붙은 조사를 받침에 맞춘다. (맞는 조사, 지금 붙은 조사의 길이). 조사가 없으면 ('', 0)."""
    m = re.match('(은|는|이|가|을|를|과|와)(?![가-힣])|(으?로)(?![가-힣])', tail)
    last = word.rstrip()[-1:].translate(dict(zip(map(ord, '0123456789'), '영일이삼사오육칠팔구', strict=True)))
    if not m or not '가' <= last <= '힣':
        return '', 0
    k = (ord(last)-0xAC00) % 28
    if m[2]:
        return '로' if k in (0, 8) else '으로', m.end()
    return next(pair for pair in ('은는', '이가', '을를', '과와') if m[1] in pair)[k == 0], 1


# ── 메모 ───────────────────────────────────────────────
def drop_memos(node):
    """베낀 문단에 딸려 온 메모를 뺀다. 본보기에 달아 둔 물음이 새 글에까지 따라가지 않게 한다."""
    ids = {f.get('id') for f in node.iter(P+'fieldBegin') if f.get('type') == 'MEMO'}
    for f in [f for f in node.iter(P+'fieldBegin', P+'fieldEnd') if f.get('id' if f.tag == P+'fieldBegin' else 'beginIDRef') in ids]:
        ctrl = f.getparent()
        ctrl.getparent().remove(ctrl)


class Memos:
    def __init__(self, book):
        fields = [f for r in book.sections.values() for f in r.iter(P+'fieldBegin')]
        used = {f.get('id') for f in fields}
        self.ids = (str(n) for n in count(1) if str(n) not in used)
        self.numbers = count(1 + max([0, *(int(n.text) for f in fields for n in f.iter(P+'integerParam')
                                           if n.get('name') == 'Number' and (n.text or '').isdigit())]))

    def add(self, part, a, b, note):
        """[a, b) 글에 한글 메모를 단다. 본문은 그대로다.
        옛 줄 정보를 남기면 안 된다. 표 칸의 여러 줄 문단이면 한글이 그 자리에서 문서 읽기를 멈춘다."""
        drop_lines(part.para)
        key, number = next(self.ids), str(next(self.numbers))
        kind = str(int.from_bytes(b'%%me', 'big'))
        left, right = ET.Element(P+'ctrl'), ET.Element(P+'ctrl')
        f = ET.SubElement(left, P+'fieldBegin', id=key, type='MEMO', name='', editable='1', dirty='0',
                          zorder=number, fieldid=kind, metaTag='')
        ET.SubElement(right, P+'fieldEnd', beginIDRef=key, fieldid=kind)
        params = ET.SubElement(f, P+'parameters', cnt='5', name='')
        for name, value in [('Prop', '0'), ('Command', f'MEMO/65535/{number}/0/0//\\;;'), ('ID', 'memo'+number),
                            ('Number', number), ('MemoShapeIDRef', '65535')]:
            tag = 'integerParam' if name in ('Prop', 'Number') else 'stringParam'
            ET.SubElement(params, P+tag, name=name).text = value
        body = ET.SubElement(f, P+'subList', id='', textDirection='HORIZONTAL', lineWrap='BREAK', vertAlign='TOP',
                             linkListIDRef='0', linkListNextIDRef='0', textWidth='0', textHeight='0',
                             hasTextRef='0', hasNumRef='0')
        for line in str(note).strip().splitlines() or ['']:          # 한 문단에 줄바꿈 글자를 그대로 넣으면 한글에서 줄이 나뉘지 않는다
            q = ET.SubElement(body, P+'p', id='0', paraPrIDRef='0', styleIDRef='0', pageBreak='0', columnBreak='0', merged='0')
            ET.SubElement(ET.SubElement(q, P+'run', charPrIDRef='0'), P+'t').text = line
        self._put(part, b, right)
        self._put(part, a, left)

    @staticmethod
    def _put(part, offset, ctrl):
        pos = 0
        for node, attr in part.slots:
            s = getattr(node, attr) or ''
            if offset <= pos+len(s):
                break
            pos += len(s)
        cut = offset-pos
        t = node if attr == 'text' else node.getparent()
        run = t.getparent()
        tail = ET.Element(P+'t', dict(t.attrib))
        tail.text = s[cut:]
        moved = list(t) if attr == 'text' else list(t)[list(t).index(node)+1:]
        tail.extend(moved)
        setattr(node, attr, s[:cut])
        at = run.index(t)
        run.insert(at+1, ctrl)
        run.insert(at+2, tail)


# ── 표 높이 ─────────────────────────────────────────────
def grow_row(tbl, row, extra):
    """row를 지나는 칸과 표 높이를 함께 늘린다."""
    for (r, _), tc in cells_of(tbl).items():
        if r <= row < r+int(tc.find(P+'cellSpan').get('rowSpan')):
            size = tc.find(P+'cellSz')
            size.set('height', str(int(size.get('height'))+extra))
    size = tbl.find(P+'sz')
    if size is not None:
        size.set('height', str(int(size.get('height'))+extra))


# ── 부서 파일 만들기 ──────────────────────────────────────
def on_top(paras):
    """그 문단들까지 와서 걸려 있는 머리말과 꼬리말. {(꼴, 홀수 쪽이나 짝수 쪽): (나온 차례, ctrl)}. 뒤에 나온 것이 앞의 것을 갈고, 양쪽 것은 홀수 쪽과 짝수 쪽을 모두 간다."""
    on = {}
    for n, h in enumerate(h for p in paras for h in p.iterfind(P+'run/'+P+'ctrl/*') if h.tag in (P+'header', P+'footer')):
        on.update({(h.tag, side): (n, h.getparent()) for side in ('ODD', 'EVEN') if h.get('applyPageType', 'BOTH') in ('BOTH', side)})
    return on


def clip(book, ranges, trim=True):
    """[(구역, 시작, 끝+1)]의 문단만 담은 구역들을 만든다. 용지 설정과 거기까지 걸려 있던 머리말, 꼬리말은 원래 구역 것을 옮긴다. trim이면 구역 끝의 빈 줄을 뺀다."""
    made, tops = {}, {}
    for sec, lo, hi in ranges:
        src = book.sections[sec]
        if sec not in made:
            made[sec] = ET.Element(src.tag, attrib=src.attrib, nsmap=src.nsmap)
            tops[sec] = on_top([p for s in sorted(book.sections) if s < sec for p in book.tops(s)]+book.tops(sec)[:lo])          # 구역이 바뀌어도 이어진다
        made[sec].extend(copy.deepcopy(p) for p in book.tops(sec)[lo:hi])
    for sec, root in made.items():
        first, origin = root[0], book.tops(sec)[0]
        sp = origin.find(P+'run/'+P+'secPr')
        if first.find(P+'run/'+P+'secPr') is None and sp is not None:
            run = ET.Element(P+'run', charPrIDRef=sp.getparent().get('charPrIDRef', '0'))
            run.append(copy.deepcopy(sp))
            # 단 설정은 반드시 구역 설정과 같은 run에 둔다. 갈라지면 한글이 HWPX로 저장하다가 꺼진다.
            col = first.find(P+'run/'+P+'ctrl/'+P+'colPr')
            if col is not None:
                ctrl, holder = col.getparent(), col.getparent().getparent()
                holder.remove(ctrl)
                if not len(holder):
                    first.remove(holder)
            else:
                col = origin.find(P+'run/'+P+'ctrl/'+P+'colPr')
                ctrl = copy.deepcopy(col.getparent()) if col is not None else None
            if ctrl is not None:
                run.append(ctrl)
            first.insert(0, run)
            drop_lines(first)
        # 앞 부서의 자리에 걸어 둔 머리말은 그 문단이 빠지면 사라진다. 쪽에 꼭 찬 부서 표지의 표와 한 문단에 넣으면 표가 다음 쪽으로 밀리므로, 표가 없는 첫 문단에 건다
        k = next((k for k, p in enumerate(root[:20]) if p.find(P+'run') is not None and not any(next(p.iter(P+t), None) is not None for t in ('tbl', 'pic', 'rect', 'container'))), None)
        mine = on_top(root[:k+1]) if k is not None else {}
        if k is not None and (above := [ctrl for _, ctrl in sorted({n: (n, ctrl) for key, (n, ctrl) in tops[sec].items() if key not in mine}.values(), key=lambda t: t[0])]):
            holder = next((r for r in root[k].findall(P+'run') if r.find(P+'secPr') is not None), None)
            run = ET.Element(P+'run', charPrIDRef=root[k].find(P+'run').get('charPrIDRef', '0'))
            run.extend(copy.deepcopy(ctrl) for ctrl in above)
            root[k].insert(0 if holder is None else root[k].index(holder)+1, run)
            drop_lines(root[k])
        first.set('pageBreak', '0')
        while trim and len(root) > 1 and not text(root[-1]) and not any(
                next(root[-1].iter(P+t), None) is not None for t in ('pic', 'tbl', 'container', 'rect')):
            root.remove(root[-1])
    return [made[k] for k in sorted(made)]


def save_clip(book, roots, dst):
    """자른 구역과 거기서 쓰는 그림만 담는다. 미리보기·바탕쪽·문서 정보는 넣지 않는다."""
    head = copy.deepcopy(book.head)
    head.set('secCnt', str(len(roots)))
    for root in roots:
        for sp in root.iter(P+'secPr'):
            for m in sp.findall(P+'masterPage'):
                sp.remove(m)
            if 'masterPageCnt' in sp.attrib:
                sp.set('masterPageCnt', '0')
    used = _pictures(head, roots)
    names = [f'Contents/section{i}.xml' for i in range(len(roots))]
    data = {n: book.data[n] for n in ('mimetype', 'version.xml') if n in book.data}
    data[HEAD] = ser(head)
    data.update((n, ser(r)) for n, r in zip(names, roots, strict=True))
    hpf = parse(book.data[HPF])
    for e in hpf.findall('.//{*}metadata/*'):
        if ET.QName(e).localname != 'language':
            e.text = ''
    gone = set()
    for item in hpf.findall('.//{*}manifest/{*}item'):
        href = item.get('href', '')
        if href in (HEAD, 'settings.xml', *names):
            continue
        if item.get('id') in used and href in book.data:
            data[href] = book.data[href]
            used.discard(item.get('id'))
        else:
            gone.add(item.get('id'))
            item.getparent().remove(item)
    if used:
        raise Problem(f'그림 파일을 찾지 못했습니다. {", ".join(sorted(used))}')
    for ref in hpf.findall('.//{*}spine/{*}itemref'):
        if ref.get('idref') in gone:
            ref.getparent().remove(ref)
    data[HPF] = ser(hpf)
    if 'settings.xml' in book.data:
        s = parse(book.data['settings.xml'])
        for pos in s.iter('{*}CaretPosition'):
            pos.attrib.update(dict(listIDRef='0', paraIDRef='0', pos='0'))
        data['settings.xml'] = ser(s)
    for name in ('META-INF/container.rdf', 'META-INF/container.xml', 'META-INF/manifest.xml'):
        if name in book.data:
            tree = parse(book.data[name])
            for node in reversed(list(tree.iterdescendants())):
                if node.getparent() is not None and any(
                        re.match(r'(?i)(preview/|bindata/|contents/(section|masterpage))', v.lstrip('./'))
                        and v.lstrip('./') not in data for v in node.attrib.values()):
                    up = node.getparent()
                    up.remove(node)
                    if ET.QName(node).localname == 'hasPart' and not len(up) and up.getparent() is not None:
                        up.getparent().remove(up)
            data[name] = ser(tree)
    pack(dst, data)


def _pictures(head, roots):
    """실제로 쓰는 그림 번호. 쓰지 않는 배경 그림과 그림 글머리표는 참조를 끊는다."""
    nodes = [n for r in roots for n in r.iter()]
    fills = {n.get('borderFillIDRef') for n in nodes}
    bullets = set()
    for tag, attr in (('charPr', 'charPrIDRef'), ('paraPr', 'paraPrIDRef')):
        ids = {n.get(attr) for n in nodes}
        for item in head.iter(H+tag):
            if item.get('id') in ids:
                fills.update(n.get('borderFillIDRef') for n in item.iter())
                bullets.update(n.get('idRef') for n in item.iter(H+'heading') if n.get('type') == 'BULLET')
    for f in head.iter(H+'borderFill'):
        if f.get('id') not in fills:
            for brush in f.findall('{*}fillBrush'):
                if brush.find('.//{*}img') is not None:
                    f.remove(brush)
    for b in head.iter(H+'bullet'):
        if b.get('id') not in bullets and b.get('binaryItemIDRef'):
            b.set('binaryItemIDRef', '')
            b.set('useImage', '0')
    return {n.get('binaryItemIDRef') for tree in (head, *roots) for n in tree.iter() if n.get('binaryItemIDRef')}
