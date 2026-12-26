"""계획서에서 부서와 사업을 찾는다. 본문을 다 읽지 않고 제목의 생김새로 묶어 본다.

  python outline.py 계획서.hwpx                         생김새별 묶음과 차례를 짧게 보여 준다
  python outline.py 계획서.hwpx --range 2/87-2/2950      부서 계획이 있는 곳만 다시 묶는다. 앞장과 부록이 빠져 뚜렷해진다
  python outline.py 계획서.hwpx --list 1,11             고른 묶음의 제목을 주소와 함께 모두 보여 준다
  python outline.py 계획서.hwpx --show 3/2465-3/2490    그 범위의 글과 표를 읽는다. 0/2060-2/2처럼 구역을 넘어도 된다
  python outline.py 계획서.hwpx --show 3/2470#0         표의 칸마다 주소를 붙여 보여 준다
  python outline.py 계획서.hwpx --find "업무분장"         글이 있는 주소를 찾는다
  python outline.py 계획서.hwpx --pictures 그림          예산안, 업무분장표처럼 그림으로 붙인 것을 파일로 꺼낸다. 글로 찾으면 없는 것처럼 보인다
  python outline.py 계획서.hwpx --range 2/87-2/2950 --map 부서=1 사업=4 --out 사업표.json
                                                      부서와 사업의 범위를 담은 사업표 뼈대를 만든다
  python outline.py 계획서.hwpx --table 사업표.json --read 읽기   부서별 본문을 2만 자씩 글 파일로 쪼갠다
  python outline.py 계획서.hwpx --table 사업표.json --overlap      재분배 후보. 부서별 사업 수, 글이 겹치는 사업, 표와 부서가 다른 사업
  python outline.py 계획서.hwpx --table 사업표.json --overlap 5/3229-5/3231
                                                      그 주소의 업무분장표까지 견준다. 사업이 없는 일, 다른 부서의 사업에 있는 일.
                                                      따로 받은 업무분장표면 주소 대신 파일(HWPX, 엑셀)을 적는다. 예 --overlap 2027업무분장.xlsx
                                                      떨어져 있는 표는 쉼표로 잇는다. 예 --overlap 5/3229,5/3240
묶음 번호는 --range를 준 대로 매긴다. --list와 --map에도 같은 --range를 붙인다.
  python outline.py 계획서.hwpx --tables 3              새 사업에 본보기로 쓸 3칸짜리 표를 칸 너비와 함께 보여 준다
묶음에 들지 못한 제목은 주소로 더하고, 잘못 든 제목은 빼기로 뺀다. 예 사업=4,3/554 묶음제목=2,3/660 빼기=3/12
부서 표지가 그림이거나 이름이 길게 잡히면 이름도 적어 준다. 예 부서=1,2/87:교무기획부. 묶음에 든 표지면 그 이름만 바뀐다
제목 옆의 부서를 잘못 읽었으면 이름 뒤에 |로 적는다. 예 "사업=4,4/655:학생 참여형 수업|교육연구부"
부서 계획이 --range보다 먼저 끝나거나 뒤로 이어지면 끝=주소를 준다. 부서 계획이 끝난 다음 첫 문단(부록 표지)의 주소다
  python outline.py 협의록.hwpx --read 읽기, 설문.xlsx --read 읽기   학교 자료도 같은 방법으로 읽는다. --find도 된다
  python outline.py 계획서.hwpx --against 서울2027        기준표의 의무와 바뀐 것마다 계획서의 어디에 적혀 있는지. 없는 것도 알려 준다
  python outline.py 주요업무.pdf                          과제 번호, 이름, 시작하는 쪽을 모두 보여 준다. '서울2027'이라고 적으면 스킬에 든 기준표다
  python outline.py 주요업무.pdf --show 36-38,90          그 쪽의 글을 읽는다. 사업표의 '원문'은 여기서 그대로 옮긴다
  python outline.py 주요업무.pdf --find 돌봄 방과후         말이 나오는 쪽과 줄을 찾는다
  python outline.py 주요업무.pdf --read 읽기               모든 쪽을 2만 자씩 글 파일로 쪼갠다
"""
import argparse
from collections import Counter, defaultdict
from difflib import SequenceMatcher
from io import BytesIO
from itertools import combinations
from pathlib import Path
import re

import duties
from hwpx import (DOTS, H, HPF, NOTE_PAGE, P, Book, Problem, address, between, cell_text, cells_of, cli, joined, load_json, load_table, load_workbook, masked, new_path,
                  outer_tables, own_text, parse, passages, people, readable, resolve, save_json, skipped, spans, spots, squeeze, stamp, starts_word, stretch,
                  text, where_is, plain_code)
from lines import rooms
import review
from review import COMMON, GENERIC, KIND, around
from standard import pages_of, policy

NUMBERS = [(r'\d+(?:[-—–]\d+){3,}', '1-1-1-1'), (r'\d+(?:[-—–]\d+){2}', '1-1-1'), (r'\d+[-—–]\d+', '1-1'),
           (r'[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]', 'Ⅰ'), (r'\d+\s*[.)]', '1.'), (r'[가-하]\s*[.)]', '가.'), (r'\d+(?=\s|$)', '1')]


def numbering(s):
    return next((k for p, k in NUMBERS if re.match(p, s.strip())), '')


def clean(s):
    return re.sub(r'\s+', ' ', s).strip()


def features(p, heights):
    """문단이 제목처럼 생겼으면 ((종류, 칸 수, 글자 크기, 번호 꼴), 글)을 돌려준다.
    묶음 제목과 사업 제목이 한 문단에 나란히 든 계획서가 있어, 한 줄 표가 여럿이면 하나씩 돌려준다."""
    def size(node):
        found = [heights[int(r.get('charPrIDRef', '0'))] for r in node.iter(P+'run')
                 if any(''.join(t.itertext()).strip() for t in r.findall(P+'t'))]
        return max(found, default=0)

    own, tables = own_text(p), outer_tables(p)
    if len(tables) > 1 and not own and 0 < len(text(tables[0])) <= 40 and any(len(t.findall(P+'tr')) > 1 for t in tables[1:]):
        tables = tables[:1]             # 이름 표와 사업 목록 표가 한 문단에 든 부서 표지
    if len(tables) == 1 and len(tables[0].findall(P+'tr')) > 1 and not own:      # 글자가 큰 여러 줄 표는 부서 표지일 수 있다
        big = size(tables[0])
        s = clean(' '.join(''.join(''.join(t.itertext()) for t in r.findall(P+'t')) for r in tables[0].iter(P+'run')
                           if heights[int(r.get('charPrIDRef', '0'))] == big))
        return [(('여러 줄 표', 0, big, numbering(s)), s)] if s and len(s) <= 40 else []
    if tables:
        out = []
        for t in tables:
            rows = t.findall(P+'tr')
            cells = [clean(cell_text(tc, ' ')) for tc in rows[0].findall(P+'tc')] if len(rows) == 1 else []
            if not (1 <= len(cells) <= 5 and any(cells) and len(' '.join(cells)) <= 160):
                return []
            out.append((('한 줄 표', len(cells), size(t), numbering(cells[0])), ' | '.join(cells)))
        return out
    boxes = [b for b in p.iter(P+'drawText') if not skipped(b)]
    if boxes and not own:
        s = clean(' '.join(text(b) for b in boxes))
        return [(('글상자', 0, max(size(b) for b in boxes), numbering(s)), s)] if s and len(s) <= 160 else []
    return [(('글', 0, size(p), numbering(own)), clean(own))] if own and len(own) <= 60 else []


def titles(book, where=None):
    """제목처럼 생긴 문단 전부와 본문 글자 크기. where를 주면 그 범위만 본다."""
    heights = [int(c.get('height'))//100 for c in book.head.find('.//'+H+'charProperties')]
    found, amount = [], defaultdict(int)
    only = stretch(book, where)
    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            if only and not any(s == sec and lo <= i < hi for s, lo, hi in only):
                continue
            for r in p.findall(P+'run'):
                amount[heights[int(r.get('charPrIDRef', '0'))]] += sum(len(t.text or '') for t in r.findall(P+'t'))
            found += [(sec, i, *f) for f in features(p, heights)]
    return found, max(amount, key=amount.get, default=10)


def shapes(book, where=None):
    """생김새별 묶음을 글자가 큰 순서로 돌려준다. 한 번만 나오는 것과 본문 크기의 평범한 글은 뺀다."""
    found, body = titles(book, where)
    groups = defaultdict(list)
    for sec, i, key, s in found:
        groups[key].append((sec, i, s))
    ranked = sorted(groups.items(), key=lambda kv: (-kv[0][2], -len(kv[1])))
    return [(k, v) for k, v in ranked if len(v) >= 2 and k[2] > {'글': body, '여러 줄 표': body+4}.get(k[0], 0)], body


def label(k):
    kind, cells, pt, num = k
    return f"{kind}{f' {cells}칸' if cells else ''} {pt}pt{f' 번호 {num}' if num else ''}"


def contents(book):
    """차례. '제목 … 쪽수' 꼴의 줄이 앞쪽에 모여 있는 곳."""
    out = []
    for sec in sorted(book.sections)[:2]:
        for i, p in enumerate(book.tops(sec)[:140]):
            for line in ([own_text(p)] if own_text(p) else []) + [cell_text(tc, ' ') for t in outer_tables(p)
                                                                 for tc in t.iter(P+'tc')]:
                s = clean(line)
                if (4 <= len(s) <= 70 and re.search(r'[가-힣)\s…·]\d{1,3}$', s) and len(re.findall('[가-힣]', s)) >= 3
                        and not re.search(r'[다요]\.?\s*\d*$', s)):
                    out.append((sec, i, s))
    return out


UNIT = '(?:[가-힣·]+부|행정실|교무실|보건실|상담실|도서실|급식실|지원실|팀|센터|돌봄|늘봄)'      # '은실' 같은 이름은 부서가 아니다


def parts_of(title):
    """제목을 번호, 이름, 옆에 적힌 부서로 나눈다. 옆에 적힌 사람 이름은 버린다. 부서가 둘이면('교육연구부, 학년부') 둘 다 적는다."""
    cells = [c.strip() for c in title.split(' | ')]
    m = re.match(r'(\d+(?:[-—–]\d+)+|\d+(?=[.)\s]|$))\s*[.)]?\s*(.*)', cells[0])      # '1학생 1스포츠'의 1은 번호가 아니다
    words = [w for w in ([m[2]] if m else [cells[0]])+cells[1:] if re.search(r'[가-힣A-Za-z]', w)] or [title]
    beside = next((w for w in words[1:] if len(w) <= 20 and re.search(UNIT+'$', w)), '')
    name = words[0] if m else max([w for w in words if w != beside] or words, key=len)
    beside = beside or next((w for w in words if w != name and len(w) <= 20 and re.search(UNIT+'$', w)), '')       # [부서 | 사업]으로 적은 제목
    some = '((?:[가-힣·]{0,12}'+UNIT+r'\s*[,/]\s*|[가-힣·]{1,6}/)*[가-힣·]{0,12}'+UNIT+')'          # '교육연구부, 학년부', '보건/영양부'
    if not beside and (tail := re.fullmatch(r'(.+?)\s*(?:[\[〔【]\s*'+some+r'\s*[\]〕】]|'+some+r'\s*\([^)]*\)[^가-힣]{0,3})', name.translate(DOTS))):          # 괄호가 하나 더 붙은 '○○부(담당)○)'도 있다
        name, beside = name[:tail.end(1)], tail[2] or tail[3]
    elif not beside and (tail := re.fullmatch(r'(.+?)\s*[(（]\s*([가-힣·/, ]{1,18}(?:부|팀|센터|행정실|보건실|상담실))\s*[)）]', name)):          # '돌봄교실 운영(늘봄)'의 괄호는 부서가 아니다
        name, beside = tail[1], tail[2]
    return re.sub('[—–]', '-', m[1]) if m else '', name, beside.translate(DOTS)


def first_of(beside):
    """부서가 둘 적혀 있으면 앞의 것. '보건/영양부'처럼 앞말이 부서 이름으로 끝나지 않으면 한 부서의 이름이다."""
    each = re.split(r'\s*[,/]\s*', beside)
    return each[0] if all(re.search(UNIT+'$', w) for w in each) else beside


# 표지에 적은 번호. '04 인성안전부', '인성안전부 04'. 번호와 이름이 한 상자의 다른 문단이면 '04인성안전부'로 붙어 있다
COVER = re.compile(r'(\d{1,2}(?=[\s.)]|$)|\d\d(?=[가-힣](?<![월일년시명])))[\s.)|]*(.*)|(.*?)[\s|]+([01]\d)')


def cover_number(t):
    m = COVER.fullmatch(t)
    return int(m[1] or m[4]) if m else 0


def dept_name(t):
    """표지에서 읽은 글이 길면 그 안의 부서 이름만 쓴다."""
    m = COVER.fullmatch(t)
    t = m and (m[2] or m[3]) or t
    m = re.search(r'(?<![가-힣])([가-힣·/]{1,12}(?:부|실|팀))(?![가-힣])', t) if len(t) > 20 else None
    return m[1] if m else t


def on_top(p):
    """저장된 줄 위치로 보아 쪽 맨 위에서 시작하는 문단인가."""
    seg = p.find(P+'linesegarray/'+P+'lineseg')
    return seg is not None and seg.get('vertpos') == '0' or p.get('pageBreak') == '1'


def page_start(book, sec, i):
    """부서 표지 위에 그림이나 빈 줄이 먼저 오면 거기부터가 그 부서의 쪽이다."""
    tops, k = book.tops(sec), i
    while not on_top(tops[k]):
        if k == 0 or i-k >= 6 or text(tops[k-1]).strip():
            return sec, i
        k -= 1
    return sec, k


def lost_covers(book, depts, numbers, seen, taken, size, start):
    """번호를 붙인 부서 표지에서 건너뛴 번호와, 그 사이에서 표지로 보이는 곳. numbers는 {표지의 자리: 번호}, seen은 {자리: (생김새, 제목)}, taken은 이미 고르거나 뺀 자리다.
    번호를 모르는 표지(이름만 적어 준 그림)가 그 사이에 있으면 빠진 번호의 것으로 본다."""
    out, prev, last, bare = [], '', 0, 0
    for s, i, name in depts if 2*len(numbers) > len(depts) > 1 else ():
        if (s, i) not in numbers:
            bare += 1
            continue
        n = numbers[s, i]
        lost, area, here = range(last+1, n), between(book, start, (s, i)), f'{n} {name}[{s}/{i}]'
        if len(lost) > bare and (area or not prev):
            sure, big, drawn = [], [], []           # 빠진 번호가 적힌 것, 사업 제목보다 큰 제목, 그림
            for a, k, p in [(a, k, p) for a, lo, hi in area for k, p in enumerate(book.tops(a)[lo:hi], lo) if (a, k) not in taken]:
                look, t = seen.get((a, k), (None, clean(text(p))))
                right = cover_number(t) in lost and (not look or look[2] >= size)
                if look and (right or look[2] > size):
                    (sure if right else big).append((not re.search(UNIT+'$', dept_name(t)), -look[2], a, k, f"{a}/{k} '{t[:30]}'({look[0]} {look[2]}pt)"))
                elif not look and (right and not own_text(p) or not t and next(p.iter(P+'pic'), None) is not None) and on_top(book.tops(a)[page_start(book, a, k)[1]]):
                    (sure if right else drawn).append((False, 0, a, k, f"{a}/{k} '{t[:30]}'" if t else f'{a}/{k} 그림(부서={a}/{k}:이름)'))
            near = [x[-1] for x in (sorted(sure)+sorted(big))[:4]+(drawn[:4] if len(sure) < len(lost)-bare else [])]
            out.append(f"부서 표지 {', '.join(map(str, lost))}번"+(f' 가운데 {len(lost)-bare}개가' if bare else '이')+f" 없습니다. {f'{prev}와 {here} 사이' if prev else f'{here} 앞'}"
                       + (f'({joined(area)})에 있는지 보세요. ' if area else '에 있는지 보세요. 있으면 --range를 거기서 시작합니다.')
                       + (f"표지로 보이는 곳: {', '.join(near)}. 맞으면 부서=1,3/610처럼 주소로 더합니다." if near else '큰 제목이나 그림이 없으니 그 안을 --range로 다시 묶어 봅니다.'*bool(area)))
        start, prev, last, bare = (s, i+1), here, n, 0
    return out


def parse_map(book, groups, items, stop, where=None):
    """'부서=1 사업=11'처럼 고른 묶음으로 부서와 사업의 범위를 정한다."""
    pick, named, every = {}, {}, titles(book, where)[0]
    for item in items:
        name, _, nums = item.partition('=')
        if name == '끝':
            stop = nums
            continue
        if name not in ('부서', '묶음제목', '사업', '빼기') or not re.fullmatch(r'\d+(/\d+(:[^,]+)?)?(,\d+(/\d+(:[^,]+)?)?)*', nums):
            raise Problem('--map은 부서=1 묶음제목=4 사업=5,3/554 빼기=3/12 꼴로 적으세요. 묶음 번호나 주소를 쉼표로 잇고, 이름이 길게 잡히면 3/554:이름, 제목의 부서까지 틀리게 읽혔으면 "3/554:이름|부서"로 적습니다.')
        pick.setdefault(name, [])
        for n in nums.split(','):
            n, _, given = n.partition(':')
            if '/' in n:
                (top, *_), at = resolve(book, n), address(n)[:2]
                here = [(s, k, t) for s, k, _, t in every if (s, k) == at] or [(*at, clean(text(top)))]
                if given:
                    named[(name, *at)] = given.strip(), here[-1 if name == '사업' else 0][2]
                else:
                    pick[name].append(here[-1 if name == '사업' else 0])
            elif 1 <= int(n) <= len(groups):
                pick[name] += groups[int(n)-1][1]
            else:
                raise Problem(f'{n}번 묶음은 없습니다. 묶음은 {len(groups)}개입니다. --range를 똑같이 붙였는지 보세요.')
    for (name, *at), (given, there) in named.items():           # 이름을 적어 준 자리는 묶음에서 온 같은 자리를 대신한다. 사업이면 제목에 적힌 번호와 부서는 남긴다
        given, _, dept = (s.strip() for s in given.partition('|'))
        same = squeeze(given)[0] in squeeze(parts_of(there)[1])[0]           # 부서 표지 안에 적힌 사업이면 표지의 번호를 가져오지 않는다
        old = [t for s, i, t in pick[name] if [s, i] == at] or [there]*same
        if old and name == '사업':
            code, _, beside = parts_of(old[-1])
            beside = dept or beside
            given = f"{'' if parts_of(given)[0] else code} {given}".strip()+f' | {beside}'*bool(beside)
        elif dept:
            given = f'{given} | {dept}'
        pick[name] = [x for x in pick[name] if [*x[:2]] != at]+[(*at, given)]
    pick = {k: sorted(set(v)) for k, v in pick.items()}      # 묶음에도 들고 주소로도 준 제목은 한 번만 센다
    if not pick.get('사업'):
        raise Problem('사업 제목 묶음을 하나 이상 고르세요. 예 --map 부서=1 사업=11')
    out_ = {x[:2] for x in pick.pop('빼기', [])}
    pick = {k: [x for x in v if x[:2] not in out_] for k, v in pick.items()}
    if where and not stop:
        sec, _, hi = stretch(book, where)[-1]
        end = sec, hi
    else:
        end = address(stop)[:2] if stop else (max(book.sections), len(book.tops(max(book.sections))))
    covers = [(page_start(book, s, i), s, i, t) for s, i, t in sorted(pick.get('부서', []), key=lambda x: ('부서', *x[:2]) in named) if (s, i) < end]
    depts = sorted((*at, t) for at, t in {at: dept_name(t) for at, *_, t in covers}.items())         # 한 쪽에서 둘이 잡히면 이름을 적어 준 것을 쓴다
    first = depts[0][:2] if depts else (0, 0)
    chosen, seen = {x[:2] for v in pick.values() for x in v}, {(s, i): (k, t) for s, i, k, t in every}
    numbers = {at: n for at, s, i, t in covers for n in [cover_number(t) or cover_number(clean(text(book.tops(s)[i])))] if n}          # 이름을 적어 준 표지도 제자리에 적힌 번호를 읽는다
    size = max((seen[x[:2]][0][2] for x in pick['사업'] if x[:2] in seen), default=0)          # 표지는 사업 제목보다 글자가 크다
    missing = lost_covers(book, depts, numbers, seen, chosen | out_, size, stretch(book, where)[0][:2] if where else (0, 0))
    # 'MEMO'나 '수정·보완 사항' 쪽은 사업의 글이 아니다. 부서에는 남기되 사업 범위에서는 뺀다.
    notes = {(s, i) for s in book.sections for i, p in enumerate(book.tops(s)) if first <= (s, i) < end and NOTE_PAGE.fullmatch(squeeze(text(p))[0])}
    marks = sorted({x[:2] for v in pick.values() for x in v} | {d[:2] for d in depts} | notes | {end})

    def until(pos, among):
        return next((m for m in among if m > pos), end)

    def area(a, b):
        return joined(between(book, a, b))

    borders = [d[:2] for d in depts] + [end]
    out = {'부서': [{'이름': t, '범위': area((s, i), until((s, i), borders))} for s, i, t in depts], '사업': []}
    for s, i, t in pick['사업']:
        if not first <= (s, i) < end:
            continue
        code, name, beside = parts_of(t)
        owner = next((d[2] for d in reversed(depts) if d[:2] <= (s, i)), '' if depts else first_of(beside))          # 부서가 둘 적혀 있으면 앞의 것이 맡는다
        out['사업'].append({'번호': code, '이름': name, '부서': owner, '범위': area((s, i), until((s, i), marks)),
                          '담당': beside, '과제': [], '판정': '', '새부서': '', '이유': '', '의견': '', '확인': ''})
        heads = [h for h in pick.get('묶음제목', []) if h[:2] <= (s, i) and h[0] == s]
        if heads and not any(heads[-1][:2] < d[:2] <= (s, i) for d in depts):
            out['사업'][-1]['제목묶음'] = f'{heads[-1][0]}/{heads[-1][1]}'
    if not depts:           # '방과후·돌봄부'와 '방과후돌봄부'는 같은 부서다. 많이 적힌 쪽으로 맞춘다
        spelt = defaultdict(Counter)
        for x in out['사업']:
            spelt[re.sub(r'\W', '', x['부서'])][x['부서']] += 1
        for x in out['사업']:
            x['부서'] = max(spelt[re.sub(r'\W', '', x['부서'])].items(), key=lambda t: (t[1], len(t[0])))[0]
    out['빠진번호'] = missing+gaps(out)
    name_codes(out['사업'])
    kinds = {groups[int(n)-1][0][3] for item in items if item.startswith(('사업=', '묶음제목='))
             for n in item.split('=')[1].split(',') if '/' not in n} - {''}
    out.update(고침=[], 정할것=[])
    return out, [(s, i, t) for s, i, k, t in every
                 if k[3] in kinds and k[0] != '글' and (s, i) not in chosen and first <= (s, i) < end]


def pour(folder, name, blocks, gap='\n\n', limit=20000):
    """글 덩어리들을 한 번에 읽히는 크기의 파일로 나눠 담는다. 덩어리 하나가 너무 길 때만 그 안을 자른다."""
    pieces = []
    for b in blocks:
        while len(b) > limit:
            cut = b.rfind('\n', 0, limit)
            pieces.append(b[:cut if cut > 0 else limit])
            b = b[cut if cut > 0 else limit:].lstrip('\n')
        pieces.append(b)
    files = [[]]
    for b in pieces:
        if files[-1] and sum(map(len, files[-1]))+len(b) > limit:
            files.append([])
        files[-1].append(b)
    for n, part in enumerate(files, 1):
        path = Path(folder)/(name+(f' {n}' if len(files) > 1 else '')+'.txt')
        if path.exists():
            raise Problem(f'{path.name}이(가) 이미 있습니다. 전에 읽은 글 파일을 지우거나 --read에 새 폴더 이름을 적으세요.')
        path.write_text(gap.join(part), encoding='utf-8')
        print(f'{path}  {sum(map(len, part)):,}자')


def source_name(a):
    """학교 자료를 담을 글 파일의 이름. 협의록은 이름 끝의 학년만 다를 때가 많아, 긴 이름은 가운데를 줄인다. 이미 쓴 이름이면 번호를 붙인다."""
    stem, have, n = Path(a.book).stem, [f.stem for f in Path(a.read).glob('*.txt')], 1
    name = stem = stem if len(stem) <= 40 else f'{stem[:20].strip()}~{stem[-19:].strip()}'
    while any(re.fullmatch(re.escape(name)+r'( \d+)*', s, re.I) for s in have):
        n += 1
        name = f'{stem}({n})'
    if n > 1:
        print(f"이름이 같은 글 파일이 있어 '{name}'(으)로 적습니다. 같은 자료를 다시 읽은 것이면 앞의 것을 지우세요.")
    return name


def read_book(book, a):
    """부서별로 본문을 빈 줄 없이, 줄마다 주소를 붙여 쪼갠다."""
    def block(title, where):
        rows = [clean(s) for sec, lo, hi in spans(where) for i, p in enumerate(book.tops(sec)[lo:hi], lo) for s in readable(sec, i, p, True)]
        return '\n'.join([title]*bool(title)+[s for s in rows if re.search(r'\][\s|]*[^\s|]', s)])

    def start(where):
        return spans(where)[0][:2]

    Path(a.read).mkdir(parents=True, exist_ok=True)
    if not a.table:
        name = source_name(a)
        for sec in sorted(book.sections):
            mine = [r for r in stretch(book, a.range or f'{sec}/0-{sec}/{len(book.tops(sec))-1}') if r[0] == sec]
            if mine:
                pour(a.read, f'{name} {sec}', block('', joined(mine)).split('\n'), '\n')
        return
    t = load_table(a.table)
    programs, heads = [x for x in t['사업'] if x.get('범위')], defaultdict(list)          # 새로 넣을 사업은 아직 읽을 글이 없다
    for x in programs:
        heads[x.get('제목묶음')].append(start(x['범위']))
    own, left = {(sec, i) for x in programs for sec, lo, hi in spans(x['범위']) for i in range(lo, hi)}, rooms(book, programs)
    for n, dept in enumerate(dict.fromkeys([d['이름'] for d in t['부서'] if d.get('범위')]+[x['부서'] for x in programs]), 1):
        mine = [x for x in programs if x['부서'] == dept]
        blocks = [(start(x['범위']), block(f"── {x['번호']} {x['이름']} ({x['범위']})"+(f' · 쪽을 넘기지 않고 {left[k]}줄 더 넣을 수 있음' if (k := x['번호'] or x['이름']) in left else ''),
                                         x['범위'])) for x in mine]
        # 사업에 들지 않은 글도 읽어야 한다. 부서 표지와 앞쪽 표, 묶음 제목과 그 아래의 추진 방향. 표지가 없는 계획서면 묶음 제목부터 그 첫 사업까지다
        cover = [r for d in t['부서'] if d['이름'] == dept for r in spans(d.get('범위'))]
        lead = [r for h in dict.fromkeys(x.get('제목묶음') for x in mine) if h for r in between(book, start(h), min(heads[h]))]
        loose = []
        for sec, i in [(sec, i) for sec, lo, hi in cover or lead for i in range(lo, hi) if (sec, i) not in own]:
            if loose and loose[-1][::2] == [sec, i]:
                loose[-1][2] = i+1
            else:
                loose.append([sec, i, i+1])
        for sec, lo, hi in loose:
            where, title = joined([(sec, lo, hi)]), '사업 밖의 글'
            if cover and all((sec, lo) < at for at, _ in blocks):
                title = f'{dept} 앞쪽'
            elif any(f'{sec}/{i}' in heads for i in range(lo, hi)):
                title = '묶음 제목'
            if block('', where):
                blocks.append(((sec, lo), block(f'── {title} ({where})', where)))
        pour(a.read, f"{n:02d} {re.sub(r'[^0-9A-Za-z가-힣·]+', ' ', dept).strip() or '부서 미정'}", [b for _, b in sorted(blocks)])


def lines_with(s, word):
    """그 말이 든 줄들. 줄 끝에서 꺾인 말이면 걸친 줄을 이어서 돌려준다."""
    (flat, at), out = squeeze(s), []
    for a, b in spots(flat, squeeze(word)[0]):
        lo, hi = s.rfind('\n', 0, at[a])+1, s.find('\n', at[b-1])
        out.append(clean(s[lo:hi if hi > 0 else len(s)]))
    return list(dict.fromkeys(out))


def seen(line, word):
    """--show의 한 줄에 그 말이 있는가. 칸이 좁아 줄(↵)이나 문단( / )을 나눈 자리는 이어서 본다. 칸은 넘지 않는다."""
    whole, word_ = (re.sub('↵| / ', ' ', s) for s in (line, word))
    return spots(line, word) or spots(whole, word_)


def read_pdf(a):
    pages = [s.strip() for s in pages_of(a.book, True)]
    if a.read:
        Path(a.read).mkdir(parents=True, exist_ok=True)
        pour(a.read, source_name(a), [f'===== {n}쪽 =====\n'+re.sub(r'[ \t]*\n\s*', '\n', s) for n, s in enumerate(pages, 1) if s])
    elif a.show:
        for part in ','.join(a.show).split(','):
            lo, _, hi = part.partition('-')
            for n in range(int(lo), min(int(hi or lo), len(pages))+1):
                print(f'===== {n}쪽 =====\n{pages[n-1]}')
    elif a.find:
        for word in a.find:
            hits = [(n, line) for n, s in enumerate(pages, 1) for line in lines_with(s, word)]
            print(f'"{word}" {len({n for n, _ in hits})}쪽')
            print('\n'.join(f'  {n}쪽  {line[:160]}' for n, line in hits[:60]))
    else:
        from table import read_pdf as tasks_in, task_pages
        flat, tasks = tasks_in(a.book)
        where = task_pages(flat, tasks)
        print(f'{len(pages)}쪽. ' + (f'과제 {sum(c.count("-") == 2 for c in tasks)}개' if tasks else '과제 차례를 찾지 못했습니다. --show 1-10으로 차례를 보세요.'))
        for c, name in sorted(tasks.items(), key=lambda t: tuple(map(int, t[0].split('-')))):
            at = next((n for k, (n, _) in where.items() if k == c or k.startswith(c+'-')), None)
            print(f"{'  '*c.count('-')}{c} {clean(name)}" + (f' ({at}쪽)' if at else ''))
    if not any(pages):
        print('글자가 없는 PDF입니다. 쪽을 그림으로 보거나 글자 인식을 거치세요.')


def read_xlsx(a):
    """설문 정리나 학사일정 엑셀을 줄마다 이어 붙여 읽는다. 빈칸도 자리를 남겨 요일이나 문항 칸과 맞춰 볼 수 있게 한다."""
    sheets = []
    for ws in load_workbook(a.book, data_only=True, read_only=True):
        ws.reset_dimensions()           # 시트 범위를 A1로만 적어 내보내는 시스템이 있다
        rows = [' | '.join('' if v is None else clean(str(v)) for v in r).rstrip(' |') for r in ws.iter_rows(values_only=True)]
        sheets.append((ws.title, [f'{n}: {s}' for n, s in enumerate(rows, 1) if s]))
    whole = '\n'.join(s for title, rows in sheets for s in (f'── {title}', *rows))
    if a.read:
        Path(a.read).mkdir(parents=True, exist_ok=True)
        pour(a.read, source_name(a), whole.split('\n'), '\n')
    elif a.find:
        for word in a.find:
            hits = [f'  {title} {s[:200]}' for title, rows in sheets for s in rows if spots(s, word)]
            print(f'"{word}" {len(hits)}줄')
            print('\n'.join(hits[:60]))
    elif len(whole) > 15000:
        print(whole[:15000].rsplit('\n', 1)[0])
        print(f'… 모두 {len(whole):,}자인데 앞의 15,000자만 보였습니다. --read 읽기로 모두 담거나 --find 말로 찾으세요.')
    else:
        print(whole)


def tables_like(book, columns, where):
    """새 사업에 본보기로 쓸 표. 칸이 합쳐지지 않은 줄이 있고 칸 안에 그림이나 표가 없는 것을 모양별로 하나씩."""
    seen = {}
    for sec, lo, hi in stretch(book, where) if where else [(s, 0, len(book.tops(s))) for s in sorted(book.sections)]:
        for i, p in enumerate(book.tops(sec)[lo:hi], lo):
            tables = outer_tables(p)
            if len(tables) != 1 or int(tables[0].get('colCnt')) != columns:
                continue
            rows = [tr.findall(P+'tc') for tr in tables[0].findall(P+'tr')]
            plain = [r for r in rows if len(r) == columns and all(tc.find(P+'cellSpan').get(k) == '1' for tc in r for k in ('rowSpan', 'colSpan'))]
            if len(plain) < 2 or next(tables[0].iter(P+'pic'), None) is not None or any(tc.find('.//'+P+'tbl') is not None for r in rows for tc in r):
                continue
            wide = [int(tc.find(P+'cellSz').get('width')) for tc in plain[0]]
            shape = tuple(round(100*w/sum(wide)) for w in wide)
            seen.setdefault((tuple(round(s/8) for s in shape)), f"[{sec}/{i}] {len(rows)}줄, 칸 너비 {'·'.join(map(str, shape))}%  " +
                            ' | '.join(clean(cell_text(tc, ' '))[:12] for tc in plain[0]))
    return list(seen.values())


def name_codes(programs):
    """번호가 없거나 부서마다 1부터 다시 매기면 '고침'에서 사업을 가리킬 수 없다. '교육과정부 3'처럼 부서 이름을 붙인다.
    한 부서 안에서 겹친 번호에는 '1-1-1-2(1)', '1-1-1-2(2)'처럼 순번을 붙인다."""
    size, bare = Counter(x['부서'] for x in programs), Counter(x['부서'] for x in programs if not x['번호'])
    for x in programs:          # 사업에 번호를 적지 않는 부서에서 '6. 특수학급 교육과정'의 6은 장의 번호다. 그대로 두면 여섯째 사업과 겹친다
        if x['번호'].isdigit() and 2*bare[x['부서']] > size[x['부서']]:
            x['번호'] = ''
    homes, count = defaultdict(set), Counter()
    for x in programs:
        homes[x['번호']].add(x['부서'])
    same = [x for x in programs if not x['번호'] or len(homes[x['번호']]) > 1]
    many = len(same) > len(programs)/5
    for x in programs:
        count[x['부서']] += 1
        if many or x in same:            # 몇 개만 겹치면 그것에만 부서 이름을 붙인다
            x['번호'] = f"{x['부서'] or '사업'} {x['번호'] or count[x['부서']]}"
    times, order = Counter(x['번호'] for x in programs), Counter()
    for x in programs:
        if times[code := x['번호']] > 1:
            order[code] += 1
            x['번호'] = f'{code}({order[code]})'


def overlaps(book, table):
    """글이 겹치는 사업 짝. 문단에서 네 글자 조각을 뽑아, 여러 사업에 흔한 조각은 빼고 견준다."""
    lines = {}
    for x in table['사업']:
        found = {}
        for sec, lo, hi in spans(x['범위']):
            for p in book.tops(sec)[lo+1:hi]:
                for q in [p]+[q for q in p.iter(P+'p') if q is not p]:
                    key = squeeze(re.sub(r'\d+', '#', own_text(q)))[0]
                    if len(re.findall('[가-힣]', key)) >= 8 and not re.fullmatch(r'(\s*[가-힣]{2,4}\s*[,·/])+\s*[가-힣]{2,4}\s*', own_text(q)):      # 이름만 늘어선 줄은 뺀다
                        found[key] = clean(own_text(q))
        lines[id(x)] = found
    often = Counter(k for v in lines.values() for k in v)
    bits = {k: {s[i:i+4] for s in v if often[s] <= 4 for i in range(len(s)-3)} for k, v in lines.items()}
    common = Counter(b for v in bits.values() for b in v)
    bits = {k: {b for b in v if common[b] <= 6} for k, v in bits.items()}
    out = []
    for x, y in combinations(table['사업'], 2):
        a, b = bits[id(x)], bits[id(y)]
        if min(len(a), len(b)) >= 40 and (rate := len(a & b)/min(len(a), len(b))) >= .15:
            out.append((rate, x, y, sorted((lines[id(x)][k] for k in lines[id(x)].keys() & lines[id(y)].keys()), key=len)[-2:]))
    return sorted(out, key=lambda t: -t[0])


def shared_names(book, table):
    """부서가 다른 사업에 같이 나오는 연수·교육·주간·위원회. 한 가지 일을 두 부서가 따로 적은 곳을 찾는 데 쓴다. (한 줄 요약, 곳마다의 문장)"""
    seen = defaultdict(dict)
    # 장 표지와 한 문단에 든 제목은 뺀다. 표지의 차례에는 다른 사업의 이름이 모두 적혀 있다
    body = {id(x): [(sec, i, p, words) for sec, lo, hi in spans(x['범위']) for i, p in enumerate(book.tops(sec)[lo:hi], lo)
                    if len(words := squeeze(text(p))[0]) < 120 or (sec, i) != spans(x['범위'])[0][:2]] for x in table['사업']}
    for x in table['사업']:
        for sec, i, p, _ in body[id(x)]:
            for part in passages(p):
                words = [re.sub(r'(은|는|이|가|을|를|의|에|에서|와|과|로|으로|도|및|등)$', '', w)
                         for w in re.findall(r'[가-힣A-Za-z·]+', part.text)]
                for n, w in enumerate(words):
                    core = words[n-1] if n and re.fullmatch(KIND, w) else re.sub(f'({KIND})$', '', w)
                    if core == w or COMMON.match(core) or len(core) < 3:
                        continue
                    key = core if len(core) >= 4 else core+(w if re.fullmatch(KIND, w) else w[len(core):])
                    if len(key) >= 5 or len(core) >= 4:
                        seen[key].setdefault(id(x), (x, f'{sec}/{i}'))
    # 한 번 뽑힌 이름은 '심폐소생술 및 응급처치 연수'처럼 떨어져 적힌 곳까지 다시 찾는다
    out = []
    for key in sorted((k for k, v in seen.items() if len(v) <= 4 and len({x['부서'] for x, _ in v.values()}) > 1), key=lambda k: -len(k)):
        core = re.sub(f'({KIND})$', '', key)
        found = []
        for x in table['사업']:
            lines = [(where_is(sec, i, p, part.para), around(part.text, core)) for sec, i, p, whole in body[id(x)]
                     if core in whole for part in passages(p) if any(starts_word(part.text, a) for a, _ in spots(part.text, core))]
            if lines:
                found.append((x, lines))
        if len(found) <= 8 and not GENERIC.search(core):
            out.append((f"{core}: "+' ↔ '.join(f"{x['부서']} {x['번호']} {x['이름'][:16]}[{lines[0][0]}]" for x, lines in found),
                        [f"{x['부서']} {x['번호']} [{at}] {words}" for x, lines in found for at, words in lines[:3]]))
    return out


def table_owners(book, table):
    """앞쪽 표에 적힌 부서와 본문의 부서가 다른 사업. 표의 한 줄에 사업 이름과 부서 하나가 함께 있는 것만 본다."""
    depts = {squeeze(x['부서'])[0]: x['부서'] for x in table['사업'] if x['부서']}
    names, same = [(x, squeeze(x['이름'])[0]) for x in table['사업'] if len(squeeze(x['이름'])[0]) >= 5], defaultdict(list)
    for x, name in names:               # 이름이 같은 사업이 여럿이면 표의 줄이 그 가운데 하나와 맞으면 된다
        same[name].append(x)

    def titled(line, name):             # 번호와 글머리를 뗀 줄이 사업 이름과 통째로 같은가. '○○ 및 평화교육 활성화' 같은 과제 이름에 든 것은 아니다
        line = re.sub(r'^[^가-힣A-Za-z「『‘\'"(]*[\d\-.)]*', '', line).strip('▸▪•·-')
        return line == name or line not in same and SequenceMatcher(None, line, name, False).ratio() >= .9
    out = []
    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            for n, tbl in enumerate(outer_tables(p)):
                rows = defaultdict(list)            # 줄마다 그 줄에 걸친 칸의 (글, 글의 줄들)
                for (k, _), tc in cells_of(tbl).items():
                    cell = squeeze(cell_text(tc))[0], [squeeze(part.text)[0] for part in passages(tc)]
                    for r in range(k, k+int(tc.find(P+'cellSpan').get('rowSpan'))):
                        rows[r].append(cell)
                for r in range(max(rows)+1 if len(rows) > 2 else 0):
                    words, lines = [w for w, _ in rows[r]], [s for _, some in rows[r] for s in some]
                    owner = [depts[w] for w in words if w in depts]
                    coded = [(s, code[1]) for s in lines if (code := re.match(r'(\d+(?:-\d+){2,})(?![\d-])', s))]
                    for x, name in names if coded else ():
                        for s, code in coded:
                            if '-' in x['번호'] and code not in map(plain_code, same[name]) and titled(s, name):
                                out.append(f"{x['번호']} {x['이름'][:30]}: 표[{sec}/{i}#{n}:{r}]에는 번호가 {code}로 적혀 있다")
                    if len(owner) == 1:
                        for x, name in names:
                            if all(y['부서'] != owner[0] for y in same[name]) and any(titled(s, name) for s in lines):
                                # 표에 적힌 번호가 다른 사업의 것이고 부서도 그 사업과 같으면, 부서가 아니라 이름이 바뀐 것이다
                                twin = next((y for y in table['사업'] if '-' in y['번호'] and plain_code(y) != plain_code(x) and y['부서'] == owner[0]
                                             and any(re.match(re.escape(plain_code(y))+r'(?![\d-])', w) for w in words)), None)
                                out.append(f"{x['번호']} {x['이름'][:30]}: 본문은 {x['부서']}, 표[{sec}/{i}#{n}:{r}]는 {owner[0]}"
                                           + (f". 표의 번호 {plain_code(twin)}은 본문에서 '{twin['이름'][:20]}'({twin['부서']})이라, 부서가 아니라 표의 이름이나 번호가 서로 바뀐 것일 수 있다" if twin else ''))
    return list(dict.fromkeys(out))


def show_overlap(book, table):
    size = Counter()
    for x in table['사업']:
        size[x['부서']] += sum(len(text(p)) for sec, lo, hi in spans(x['범위']) for p in book.tops(sec)[lo:hi])
    count = Counter(x['부서'] for x in table['사업'])
    print('── 부서별 사업 수와 글의 양')
    print(' ∥ '.join(f"{d or '(미정)'} {n}개 {size[d]:,}자" for d, n in count.most_common()))
    twins = overlaps(book, table)
    print(f'── 글이 겹치는 사업 {len(twins)}쌍 (비율은 짧은 쪽 기준)')
    for rate, x, y, same in twins[:20]:
        print(f"{rate:.0%}  {x['번호']} {x['이름'][:30]}({x['부서']}) ↔ {y['번호']} {y['이름'][:30]}({y['부서']})")
        print(''.join(f'      {s[:90]}\n' for s in same), end='')
    names = shared_names(book, table)
    print(f'── 부서가 다른 사업에 같이 나오는 연수·교육·주간·위원회 {len(names)}개')
    for line, places in names[:35]:
        print(line.split(':')[0]+'\n'+'\n'.join('      '+s for s in places))
    wrong = table_owners(book, table)
    print(f'── 앞쪽 표와 본문의 부서나 번호가 다른 사업 {len(wrong)}개')
    print('\n'.join(wrong))
    # 크게 겹치는 것과 부서가 어긋난 것은 하나하나 매듭짓도록 사업표에 남긴다
    return ([f"{x['번호']} {x['이름'][:40]}({x['부서']})과 {y['번호']} {y['이름'][:40]}({y['부서']})의 글이 {rate:.0%} 겹침" for rate, x, y, _ in twins if rate >= .25]
            + wrong + ['여러 부서에 나오는 '+line for line, _ in names[:15]])


def hollow(book, table):
    """제목만 있고 본문이 없는 사업. 옆에 있던 'MEMO' 상자나 표지의 주소를 잘못 적으면 이렇게 되고, 진짜 사업의 글은 앞 사업에 붙는다."""
    out = []
    for x in table['사업']:
        nodes = [p for sec, lo, hi in spans(x['범위']) for p in book.tops(sec)[lo:hi]]
        if sum(bool(text(p).strip()) or next(p.iter(P+'pic'), None) is not None for p in nodes) < 2 or NOTE_PAGE.match(squeeze(text(nodes[0]))[0]):
            out.append(f"{x['번호']} {x['이름'][:24]} [{x['범위']}]".strip())
    return out


def untitled(book, table):
    """표지는 있는데 사업이 하나도 잡히지 않은 부서와, 부서 전체를 사업 하나로 적을 때 쓸 주소"""
    out = []
    for d in table['부서']:
        if not any(x['부서'] == d['이름'] for x in table['사업']):
            sec, lo, hi = spans(d['범위'])[0]
            first = next((k for k in range(lo+1, hi) if text(book.tops(sec)[k]).strip()), None)
            out.append(f"{d['이름']}: "+(f"{sec}/{first}:{d['이름']} 운영" if first else '표지뿐입니다'))
    return out


def odd_groups(book, table):
    """1-1-3-5 사업에 붙은 묶음 제목에 1-1-3이 없으면 묶음 제목 하나를 놓친 것이다."""
    out = []
    for x in table['사업']:
        code = plain_code(x)
        if x.get('제목묶음') and code.count('-') >= 2:
            want, sec, i = code.rsplit('-', 1)[0], *spans(x['제목묶음'])[0][:2]
            if want not in squeeze(text(book.tops(sec)[i]))[0]:
                out.append(f"{x['번호']} {x['이름'][:24]} · 붙은 묶음 제목 {x['제목묶음']}")
    return out


def bare(s):
    """목록의 한 줄에서 번호, 쪽수, 기호를 뗀 이름"""
    s = re.sub(r'^[\s\-–▸▪•◦○●□■◆※*·☞]*(?:\d+(?:[-–.]\d+)*\s*[.)]?|[가-하]\s*[.)]|[ⅠⅡⅢⅣⅤⅥ]\s*[.)]?)?\s*', '', clean(s))
    return re.sub(r'[^0-9A-Za-z가-힣]', '', re.sub(r'[\s./…·]*\d{1,3}$', '', s))


def same_name(a, b):
    return a == b or min(len(a), len(b)) >= 6 and (a in b or b in a or SequenceMatcher(None, a, b).ratio() > .72)


def whole_lines(words):
    """칸에 줄마다 적은 이름들. 글머리로 시작하는 목록에서 글머리 없는 줄은 앞줄에서 이어진 이름이다."""
    bullet, number = (re.compile(s) for s in (r'\s*(?:[^\w\s(（「『‘“\'"<\[〈《]|\d+(?:[-–]\d+)+(?:[.)\s]|$))', r'\s*(?:\d{1,2}[.)]\s|[가-하][.)]\s)'))
    dotted = any(map(bullet.match, words))          # '1. 과제' 아래에 글머리 없이 사업을 적은 칸이면 줄마다 다른 이름이다
    marked, out = [bool(bullet.match(w) or dotted and number.match(w)) for w in words], []
    for w, new in zip(words, marked, strict=True):
        if any(marked) and not new and out and w.strip():
            out[-1] += ' '+w.strip()
        else:
            out.append(w)
    return out


def listings(book, skip=()):
    """이름이 늘어선 묶음마다 ((구역, 문단), 이름들, 머리글). 표는 '과제명'과 '사업'이 다른 열에 있으므로 열마다 나눈다"""
    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            if (sec, i) in skip:
                continue
            inside = {q for tbl in outer_tables(p) for q in tbl.iter(P+'p')}
            some = [([own_text(q) for q in p.iter(P+'p') if q is not p and q not in inside], ())]
            for tbl in outer_tables(p):
                columns, grid = defaultdict(list), cells_of(tbl)
                top = {c: bare(cell_text(tc, ' ')) for (r, c), tc in grid.items() if r == 0}
                headed = 2*sum(len(s) <= 8 and bool(HEADS.search(s)) for s in top.values()) >= max(2, len(top)) and max(r for r, _ in grid) > 0          # 맨 위 행이 제목인 표. '아침 독서 활동'처럼 이름 하나가 그렇게 끝날 수 있다
                for (_, c), tc in grid.items():
                    columns[c] += whole_lines([own_text(q) for q in tc.iter(P+'p')])
                some += [(words, {top[c]} if headed and c in top else set()) for c, words in columns.items()]
            for words, heads in some:
                if entries := [e for e in map(bare, words) if 4 <= len(e) <= 40]:
                    yield (sec, i), entries, heads


HEADS = re.compile('번호|구분|부서|담당|항목|과제명?$|내용$|사업명?$|활동명?$|계획명?$|방법$|장소$|시기|방향|비고|쪽수?$|대상$')          # 표의 제목 칸
LOOSE = re.compile('번호|구분|부서|담당|항목|과제명?$|내용$|사업명$|활동명$|계획명$|장소$|시기|방향|비고|쪽수?$|대상$')          # 어느 줄이 제목인지 모르는 목록에서 뺄 말. '학생 자치 활동'은 사업 이름이다


def unlisted(book, table):
    """글의 절반쯤이 사업 이름인 목록(차례, 부서 표지, 앞쪽 표)에서 사업으로 잡히지 않은 이름을 찾는다."""
    names = {bare(x['이름']) for x in table['사업']}-{''}
    own = {spans(x['범위'])[0][:2] for x in table['사업']} | {spans(x['제목묶음'])[0][:2] for x in table['사업'] if x.get('제목묶음')}
    depts = {squeeze(d['이름'])[0] for d in table['부서']} | {squeeze(x['부서'])[0] for x in table['사업']}
    groups = ' '.join(re.sub(r'[^0-9A-Za-z가-힣]', '', text(book.tops(s)[i])) for s, i in own)
    out = defaultdict(list)
    for (sec, i), entries, heads in listings(book, own):
        left = [e for e in entries if e not in heads and not any(same_name(e, n) for n in names)]
        if len(entries)-len(left) >= max(3, .45*len(entries)):
            for e in dict.fromkeys(left):
                if e not in depts and e not in groups and len(re.findall('[가-힣]', e)) >= 4 and not (len(e) <= 8 and not heads and LOOSE.search(e)):          # 글상자의 목록에는 머리글인지 알 표시가 없다
                    out[e].append(f'{sec}/{i}')
    return [f'[{at[0]}] {e}' for e, at in out.items() if len(at) < 3]      # 여러 목록에 되풀이되면 머리글이다


def left_out(book, table):
    """앞쪽 총괄표에 빠졌거나 다른 이름으로 적힌 사업. 사업을 절반 넘게 늘어놓은 이어진 표들을 총괄표로 본다. [(처음 주소, 끝 주소, [(사업, 비슷한 이름)])]"""
    def bits(s):
        return {s[k:k+2] for k in range(len(s)-1)}

    names = {bare(x['이름']): x for x in table['사업'] if x.get('범위') and len(bare(x['이름'])) >= 4}
    first = min((spans(d['범위'])[0][:2] for d in table['부서'] if d.get('범위')), default=(10**6, 0))
    runs = []           # [처음, 끝, 나온 사업 이름들, 사업이 아닌 이름들]
    for at, entries, heads in listings(book):
        if at >= first:
            break
        entries = [e for e in entries if e not in heads]
        hits = {e: {n for n in names if same_name(e, n)} for e in entries}
        if sum(map(bool, hits.values())) < max(3, .45*len(entries)):
            continue
        if not runs or runs[-1][1][0] != at[0] or at[1]-runs[-1][1][1] > 12:
            runs.append([at, at, set(), {}])
        runs[-1][1] = at
        runs[-1][2].update(*hits.values())
        runs[-1][3].update((e, None) for e, found in hits.items() if not found)
    out = []
    for a, b, found, others in runs:
        gone = [n for n in names if n not in found]
        if .5*len(names) < len(found) and gone:
            near = {n: max(others, key=lambda e: len(bits(e) & bits(n))/len(bits(n)), default='') for n in gone}
            out.append((a, b, [(names[n], near[n] if near[n] and len(bits(near[n]) & bits(n)) >= max(3, .4*len(bits(n))) else '') for n in gone]))
    return out


TWIN = ' ⇒ 같은 글이 이미 있는 사업: '


def outside(book, table):
    """부서 계획 밖(앞장, 부록)에 있는, 사업 제목과 생김새가 같은 제목. 특색사업처럼 앞장에만 본문이 있으면 담당 부서가 모르고 지나간다."""
    own = {spans(x['범위'])[0][:2] for x in table['사업']}
    every = titles(book, None)[0]
    kinds = Counter(k for s, i, k, _ in every if (s, i) in own)
    held = [r for x in table['사업'] for r in spans(x['범위'])]
    inside = [r for d in table['부서'] for r in spans(d['범위'])] or [(s, min(lo for t, lo, _ in held if t == s), max(hi for t, _, hi in held if t == s)) for s in {r[0] for r in held}]          # 부서 표지가 없으면 첫 사업부터 마지막 사업까지
    away = [(s, i, t) for s, i, k, t in every if inside and kinds[k] >= 3 and not any(a == s and lo <= i < hi for a, lo, hi in inside)]
    stops = {(s, i) for s, i, k, _ in every if kinds[k] >= 3}

    def bits(ranges):       # 네 글자 조각
        whole = squeeze(''.join(text(p) for s, lo, hi in ranges for p in book.tops(s)[lo:hi]))[0]
        return {whole[k:k+4] for k in range(len(whole)-3)}

    programs, out = [(x, bits(spans(x['범위']))) for x in table['사업'] if x.get('범위')] if away else [], []
    for s, i, t in away:            # 부서 계획에 같은 글이 이미 있으면 베껴 넣지 않아도 된다
        end = next((k for k in range(i+1, min(i+60, len(book.tops(s)))) if (s, k) in stops), min(i+60, len(book.tops(s))))
        mine = bits([(s, i+1, end)])
        rate, x = max(((len(mine & b)/len(mine), x) for x, b in programs), key=lambda v: v[0], default=(0, None)) if len(mine) > 40 else (0, None)
        out.append(f'[{s}/{i}] {t[:60]}'+(f"{TWIN}{x['번호']} {x['이름'][:24]}({rate:.0%})" if rate >= .5 else ''))
    return out


def strange_departments(book, table):
    """지금 부서 목록에 없는 '○○부'. 줄임말(교무부→교무기획부)과 정부 부처, 장부 이름은 뺀다."""
    names = {squeeze(d['이름'])[0] for d in table['부서']} | {squeeze(x['부서'])[0] for x in table['사업']}-{''}
    if not names:
        return []
    word = re.compile(r'(?<![가-힣·])([가-힣]{2,10}부)(?=장|원|에서|와|가|는|의|로|,|\s|$|[()\]·/])')
    topic = re.compile('교무|교육|연구|수업|생활|인성|안전|과학|정보|체육|예술|진로|복지|방과후|돌봄|문예|문화|기획|자치|창의|혁신|학사|늘봄')
    other = re.compile(r'(기록|명|석|장|여|처리|상황|출근|학년|담당|축구|야구|방송|활동|가족|관광|복지|행정안전|과학기술|인적자원)부$|^교육부$|교육과학|기술정보')
    seen = defaultdict(list)
    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            for part in passages(p):
                for m in word.finditer(part.text):
                    w = m[1]
                    if topic.search(w) and not other.search(w) and '부장' not in w and not any(w[:-1] in n for n in names):
                        seen[w].append(f'{sec}/{i}')
    return [f"{w} {len(at)}곳 [{', '.join(dict.fromkeys(at[:6]))}]" for w, at in sorted(seen.items(), key=lambda kv: -len(kv[1]))]


def gaps(table):
    """부서마다 사업 번호가 1부터 이어지는지 본다. 건너뛴 번호는 생김새가 다른 제목일 수 있다."""
    out, last = [], 0
    for dept in dict.fromkeys(x['부서'] for x in table['사업']):
        nums = [int(x['번호']) for x in table['사업'] if x['부서'] == dept and x['번호'].isdigit()]
        start = last+1 if last and nums and min(nums) == last+1 else 1      # 앞 부서에서 이어지는 번호
        lost = sorted(set(range(start, max(nums, default=0)+1))-set(nums))
        last = max(nums, default=0)
        if lost:
            out.append(f"{dept or '(부서 미정)'}: {', '.join(map(str, lost[:12]))}번이 없습니다.")
    groups = defaultdict(set)           # 4-1-6-1, 4-1-6-2, 4-1-6-4가 있으면 4-1-6-3을 찾는다
    for x in table['사업']:
        if m := re.search(r'(\d+(?:-\d+)+)-(\d+)$', x['번호']):
            groups[m[1]].add(int(m[2]))
    usual = Counter(k.count('-') for k, have in groups.items() for _ in have).most_common(1)
    lost = [f'{k}-{n}' for k, have in sorted(groups.items()) for n in range(1, max(have)) if n not in have and k.count('-') == usual[0][0]]          # 번호가 한 마디 짧은 사업이 섞이면 빠진 번호가 아니다
    if lost:
        out.append(f"{', '.join(lost[:20])}이(가) 없습니다. 앞쪽 표에 있는데 본문이 없는 사업이거나 번호를 건너뛴 것입니다.")
    return out


def against(book, path):
    """기준표에서 의무이거나 바뀐 것, 새로 생긴 것마다 계획서에 적힌 곳. 수가 적힌 줄부터 셋까지 보인다."""
    if not policy(path).endswith('.json'):
        raise Problem("--against는 스킬에 든 기준표('서울2027')로만 볼 수 있습니다. PDF는 --read로 읽고 --find로 찾으세요.")
    t, rows, out, none = load_json(policy(path)), review.units(book), [], 0
    for x in t['과제']:
        some = [i for i in x['항목'] if i['갈래'] in ('의무', '바뀜') or i.get('신규') and i['갈래'] == '학교']
        if not x['번호'][0].isdigit():          # 비전과 정책방향은 이름이 바뀐 것만. 앞장의 그림에 옛것이 남기 쉽다
            some = [i for i in some if x['번호'] == '방향' and i['갈래'] == '바뀜']
        if some:
            out.append(f"\n{x['번호']} {x['이름']} ({x['쪽']}쪽)")
        for i in some:
            found = {}
            for w in i.get('찾을말') or []:
                for at, said, key in rows:
                    if squeeze(w)[0] in key and spots(said, w):
                        found.setdefault(at, []).append(around(said, w))
            best = [(at, said[0]) for at, said in sorted(found.items(), key=lambda t: (-len(t[1]), not review.AMOUNT.search(t[1][0])))[:3]]          # 찾을 말이 여럿 든 줄, 수가 적힌 줄부터
            none += not found
            out.append(f"  {i['쪽']}쪽 [{i['갈래']}{' 신규' if i.get('신규') else ''} · {i['대상']}] {i['글']}")
            out.append('      '+(' / '.join(f'[{at}] {said}' for at, said in best)+(f' … 모두 {len(found)}곳' if len(found) > 3 else '') if found else f"계획서에 없음(찾은 말: {', '.join(i.get('찾을말') or [])})"))
    print('\n'.join(out).strip())
    print(f"\n찾을 말이 계획서에 하나도 없는 것 {none}개. 말이 같다고 같은 일은 아니니 대상과 횟수를 견준다. 없는 것은 다른 이름으로 적혀 있는지 한 번 더 본다.")


def drawn(t):
    """뽑은 부서와 사업의 지문. 사업표에 함께 적어 두면 그 뒤에 손으로 고쳤는지 안다."""
    return stamp({k: t.get(k) for k in ('부서', '사업')})


def undone(path, result):
    """사업표에서 손으로 맞춘 부서나 사업 이름 가운데, 새로 뽑으면 되돌아갈 것"""
    try:
        old = load_json(path)['사업']
    except (Problem, OSError, ValueError, KeyError, TypeError):
        return []
    now, out = {x['범위'].split('-')[0]: x for x in result['사업']}, []
    for x in old:
        at = str(x.get('범위') or '').split('-')[0]
        out += [f"[{at}] {k} '{x.get(k) or ''}' → '{now[at][k]}'" for k in ('이름', '부서') if at in now and (x.get(k) or '') != now[at][k]]
    return out


def untouched(path):
    """--map이 만든 뒤 아무것도 적거나 고치지 않은 사업표인가. 범위를 고쳐 다시 뽑을 때 이름을 바꾸라고 하지 않는다."""
    try:
        t = load_json(path)
    except (Problem, OSError, ValueError):
        return False
    return isinstance(t, dict) and t.get('_지문') == drawn(t) and not t.get('고침') and not t.get('정할것') and not any(c.get('결정') for c in t.get('살필것') or []) and not any(x.get(k) for x in t.get('사업') or [] for k in ('판정', '새부서', '확인', '판정파일'))


def figures(book):
    """표나 글을 큰 그림으로 붙인 자리. [(구역, 차례, 그림들, 그 제목)]. 쪽 전체에 깐 바탕, 작은 꾸밈, 설명하는 글에 딸린 그림은 뺀다."""
    out, names = [], people(book)
    for sec in sorted(book.sections):
        lead, page = '', next(book.sections[sec].iter(P+'pagePr'), None)
        sides = (59528, 0) if page is None else (int(page.get('width')), int(page.get('height')))
        most = (max(sides) if page is not None and page.get('landscape') == 'NARROWLY' else sides[0])-500          # 가로 쪽은 너비와 높이가 바뀌어 적혀 있을 수 있다

        def large(pic, most=most):
            size = next((z for k in ('curSz', 'sz', 'orgSz') if (z := pic.find(P+k)) is not None and int(z.get('width') or 0)), None)          # 묶은 개체 안의 그림에는 sz가 없다
            return size is not None and 28000 < int(size.get('width')) < most and int(size.get('height') or 0) > 14000

        for i, p in enumerate(book.tops(sec)):
            said, some = ' '.join(' '.join(part.text for part in passages(p)).split()), [pic for pic in p.iter(P+'pic') if large(pic)]
            title = 2 < len(said) <= 60 and bool(re.search('[가-힣]', said)) and not (some and re.search(r'[다요]\.?$', said))
            lead = masked(said, names)[:40] if title else lead
            if some and (title or len(said) <= 10):          # 제목이나 그림 설명이 그림과 한 문단에 있기도 하다
                out.append((sec, i, some, lead))
    return out


def told_figures(book):
    return ', '.join(f"[{sec}/{i}] '{lead}'"+f' {len(some)}장'*(len(some) > 1) for sec, i, some, lead in figures(book))


def save_figures(book, folder):
    """figures의 그림을 폴더에 담는다. AI가 읽지 못하는 꼴(BMP, TIF)은 PNG로 바꾼다."""
    files, found = {n.get('id'): n.get('href') for n in parse(book.data[HPF]).iter('{*}item')}, figures(book)
    if not found:
        print('큰 그림으로 붙인 곳이 없습니다.')
        return
    Path(folder).mkdir(parents=True, exist_ok=True)
    for sec, i, some, lead in found:
        for n, pic in enumerate(some, 1):
            href = files.get(next((x.get('binaryItemIDRef') for x in pic.iter('{*}img')), None))
            data = book.data.get(href) or book.data.get(f'Contents/{href}')
            if data is None:
                print(f"[{sec}/{i}] '{lead}': 그림이 파일에 들어 있지 않아 담지 못했습니다. 한글에서 열어 보거나 원본 그림을 받으세요.")
                continue
            name, end = f'{sec}-{i}'+f'-{n}'*(len(some) > 1), Path(href).suffix.lower()
            if end not in ('.png', '.jpg', '.jpeg', '.gif'):
                from PIL import Image
                try:
                    Image.open(BytesIO(data)).convert('RGB').save(made := BytesIO(), 'PNG')
                    data, end = made.getvalue(), '.png'
                except (OSError, ValueError, TypeError, Image.DecompressionBombError):
                    print(f'{name}{end}: 바꿀 수 없는 그림이라 그대로 담았습니다. 한글에서 여세요.')
            path = new_path(Path(folder)/f'{name}{end}')
            path.write_bytes(data)
            print(f"{path}  '{lead}'")


def show_at(book, item):
    """그 주소의 글과 표를 보여 준다."""
    some = re.fullmatch(r'(\d+/\d+#[\d.]+):(\d+)\s*-\s*(?:\1:)?(\d+)', item)          # 표의 몇째 줄부터 몇째 줄까지
    if '#' in item:
        item, low, high = (some[1], int(some[2]), int(some[3])) if some else (item, 0, 10**6)
        _, tbl, _ = resolve(book, item)
        for (r, c), tc in sorted(cells_of(tbl).items()):
            if address(item)[3] in (None, r) and low <= r <= high:
                down, across = (int(tc.find(P+'cellSpan').get(k)) for k in ('rowSpan', 'colSpan'))
                joint = ', '.join([f'아래로 {down}줄']*(down > 1)+[f'옆으로 {across}칸']*(across > 1))
                print(f"{item.split(':')[0]}:{r},{c}{f' ({joint} 합침)' if joint else ''}  {cell_text(tc)}")
        return
    for part in filter(None, item.split(',')):
        resolve(book, part.partition('-')[0])           # 문서보다 뒤의 주소면 문단이 몇 개인지 알리며 멈춘다
        for sec, lo, hi in stretch(book, part):
            for i, p in enumerate(book.tops(sec)[lo:hi], lo):
                print('\n'.join(readable(sec, i, p, True)) or f'[{sec}/{i}]')


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('book')
    ap.add_argument('--list')
    ap.add_argument('--show', nargs='+')
    ap.add_argument('--find', nargs='+')
    ap.add_argument('--against', metavar='서울2027', help='기준표의 의무와 바뀐 것이 계획서의 어디에 있는지 본다')
    ap.add_argument('--map', nargs='+')
    ap.add_argument('--range')
    ap.add_argument('--out')
    ap.add_argument('--table')
    ap.add_argument('--read')
    ap.add_argument('--overlap', nargs='?', const='-')
    ap.add_argument('--tables', type=int)
    ap.add_argument('--pictures', metavar='폴더')
    a = ap.parse_args(argv)
    if policy(a.book):
        a.book = policy(a.book)
        return read_pdf(a)
    if a.book.lower().endswith('.xlsx'):
        return read_xlsx(a)
    book = Book(a.book)
    if a.read:
        return read_book(book, a)
    if a.pictures:
        return save_figures(book, a.pictures)
    if a.against:
        return against(book, a.against)
    if a.overlap:
        table = load_table(a.table)
        have = {c['무엇'] for c in table['살필것']}
        found = [('겹침·부서 대조', s) for s in show_overlap(book, table)]
        if a.overlap != '-':
            for s in (more := duties.rows(book, table, a.overlap)):
                print('  '+s)
            found += [('업무분장표' if s.startswith('업무분장표') else '담당 표', s) for s in more]
        if away := duties.events(book, table):
            found.append(('학사일정', s := f"학사일정에는 있는데 부서 계획에 본문이 없는 행사 {len(away)}개. 맡은 부서와 할 일이 정해졌는지 묻는다: {', '.join(away[:30])}"))
            print('  '+s)
        twins = review.echoes(book, table['사업'])
        for s in review.told_echoes(twins, {x['번호'] or x['이름']: x['부서'] for x in table['사업']}):
            found.append(('겹침·부서 대조', s))
            print('  '+s)
        new = [{'무엇': s, '어디서': where, '결정': ''} for where, s in found if s not in have]
        table['살필것'] += new
        import table as sheet          # table.py가 이 파일을 부르므로 여기서 부른다
        sheet.unsettled(table, todo := Path(a.table).with_name(sheet.ASKED))
        save_json(a.table, table)
        print(f"크게 겹치거나 부서가 어긋난 {len(new)}건을 사업표의 '살필것'에 적었습니다. {todo.name}에서 하나씩 '결정'을 채워 판정 파일과 함께 합치세요."
              + (" 업무분장표가 있으면 그 표의 주소나 파일을 함께 주세요(--overlap 5/3229-5/3231). 줄마다 사업에 이어 봅니다." if a.overlap == '-' else ''))
        return
    if a.tables:
        found = tables_like(book, a.tables, a.range)
        print('\n'.join(found[:40]) or f'{a.tables}칸짜리 표 가운데 본보기로 쓸 만한 것이 없습니다.')
        return
    if a.show:
        for item in a.show:          # 주소 하나가 틀려도 나머지는 보여 준다
            try:
                show_at(book, item)
            except Problem as e:
                if len(a.show) == 1:
                    raise
                print(f'[{item}] {e}')
        return
    if a.find:
        rows = [line for sec in sorted(book.sections) for i, p in enumerate(book.tops(sec)) for line in readable(sec, i, p)]
        for word in a.find:
            hits = [line for line in rows if seen(line.split('] ', 1)[1], word)]
            print(f'"{word}" {len(hits)}곳')
            print('\n'.join(clean(line)[:200] for line in hits[:40]))
        return
    groups, body = shapes(book, a.range)
    if a.map and a.out and Path(a.out).exists() and untouched(a.out):
        print(f'{a.out}은(는) 판정을 적지 않은 뼈대라 새로 뽑아 바꿉니다.')
    elif a.map and a.out and Path(a.out).exists():
        back = undone(a.out, parse_map(book, groups, a.map, None, a.range)[0])
        raise Problem(f'{a.out}이(가) 이미 있습니다. 다시 뽑는 것이면 옛 파일의 이름을 바꾸거나 지우고 다시 하세요. 판정은 판정 파일에 남아 있으니 새로 뽑은 사업표에 다시 합치면 됩니다.'
                      + (f" 사업표에서 손으로 맞춘 {len(back)}곳은 새로 뽑으면 되돌아가니, 뽑은 뒤 다시 맞추거나 \"사업=0/3:이름|부서\"처럼 적어 뽑으세요.\n"+'\n'.join('  '+s for s in back[:20]) if back else ''))
    if a.map:
        result, similar = parse_map(book, groups, a.map, None, a.range)
        lost = result.pop('빠진번호')
        result = {'계획서': book.path.name, '주요업무': '', **result}
        names = [d['이름'] for d in result['부서']] or list(dict.fromkeys(x['부서'] for x in result['사업']))
        for name in names:
            where = next((d['범위'] for d in result['부서'] if d['이름'] == name), '')
            print(name or '(부서 미정)', where, f"사업 {sum(x['부서'] == name for x in result['사업'])}개")
        if '' in names and result['부서']:
            print("이름이 빈 부서가 있습니다. 표지가 그림이면 '부서=주소:이름'으로 주세요.")
        print(f"부서 {len(names)}개, 사업 {len(result['사업'])}개. 차례와 맞는지 확인하세요.")
        for line in lost:
            print('빠진 번호 ·', line)
        noted = '. 여기서 풀지 못한 것은 살필것에 적어 두었다'*bool(a.out)
        twice = [f"{x['번호']} {x['이름'][:30]} [{x['범위'].split('-')[0]}]" for x in result['사업'] if x['번호'].endswith(')')]
        missing = [f"{x['번호']} {x['이름'][:24]}"+(f' (표에는 {w}?)' if w else '')+f' [{lo[0]}/{lo[1]}~{hi[1]}]'*(k == 0) for lo, hi, some in left_out(book, result) for k, (x, w) in enumerate(some)]
        for title, rows in (('제목만 있고 본문이 없는 사업. 옆에 있던 MEMO 상자나 표지의 주소를 적은 것은 아닌지 보고, 맞는 제목의 주소로 바꾼다', hollow(book, result)),
                            ('사업이 하나도 없는 부서. 제목이 따로 없으면 부서 전체를 사업 하나로 적는다. 아래를 사업=에 쉼표로 잇는다', untitled(book, result)),
                            ('한 부서 안에서 번호가 겹쳐 순번을 붙인 사업. 번호를 잘못 적은 것이면 고침에 넣고, 이어지는 쪽의 제목이 또 잡힌 것이면 빼기=주소로 뺀다', twice),
                            ('묶음 제목의 번호가 사업 번호와 맞지 않는 사업. 묶음 제목 하나를 놓쳤으면 묶음제목=4,3/660처럼 주소로 더한다', odd_groups(book, result)),
                            ('차례·표지·앞쪽 표에는 있는데 사업으로 잡히지 않은 이름. 본문이 있으면 사업=5,3/554처럼 주소로 더하고, 본문이 없으면 지금도 하는 일인지 부서에 묻는다'+noted, unlisted(book, result)),
                            ('앞쪽 총괄표에 없거나 다른 이름으로 적힌 사업. 줄을 더하거나 이름을 맞춘다'+noted, missing),
                            ('부서 계획 밖에 있는 사업 제목. 특색사업이면 맡은 부서 계획에도 '+("베끼기 고침으로 싣고" if result['부서'] else "사업=주소:이름|부서로 목록에 넣고")+', 맡은 부서가 적혀 있지 않으면 누가 맡을지 정할것에 올린다'+noted, outside(book, result)),
                            ('부서 목록에 없는 부서 이름. 빠진 부서이거나, 조직이 바뀐 뒤에도 남은 옛 이름이다'+noted, strange_departments(book, result))):
            if rows:
                print(f'── {title} {len(rows)}개')
                print('\n'.join('  '+r for r in rows[:40]))
        if said := told_figures(book):
            print(f"큰 그림으로 붙인 곳: {said}. 글로 찾으면 없는 것처럼 보입니다. '--pictures 그림'으로 한 번 꺼내 읽으세요. 예산안과 업무분장표는 사업과 견주고, 교육청 방향은 지난 것인지 봅니다. 꾸밈이면 지나칩니다.")
        if similar:
            print(f'번호 꼴은 같은데 생김새가 다른 제목 {len(similar)}개. 숨은 사업이나 묶음 제목이면 사업=5,3/554처럼 주소로 더하세요.')
            print('\n'.join(f'  {s}/{i}  {t}' for s, i, t in similar[:30]))
        if a.out:       # 앞장에만 본문이 있는 특색사업은 하나마다 결정을 남겨야 한다. 제목 칸의 담당 이름은 적지 않는다
            away = outside(book, result)
            alike = [' '.join(s.partition(TWIN)[0].split(' | ')[:2])+f' = {s.partition(TWIN)[2]}' for s in away if TWIN in s]
            result.setdefault('살필것', []).extend({'무엇': f'앞쪽 총괄표에 없거나 다른 이름으로 적힌 사업 {len(missing)}개: '+' / '.join(missing), '어디서': '앞장', '결정': ''} for _ in missing[:1])
            result['살필것'].extend({'무엇': '부서 계획 밖에 본문이 있는 사업: '+' '.join(s.split(' | ')[:2]), '어디서': '앞장', '결정': ''} for s in away if TWIN not in s)
            for title, rows in (('차례나 앞쪽 표에는 있는데 본문이 없는 사업 이름', unlisted(book, result)), ('부서 목록에 없는 부서 이름', strange_departments(book, result))):
                if rows:
                    result['살필것'].append({'무엇': f'{title} {len(rows)}개. {"지금도 하는 일이면 맡은 부서에 묻고, 아니면 표에서 뺀다" if "본문" in title else "옛 부서 이름이면 지금 부서로 고친다"}: '+' / '.join(rows[:20]), '어디서': '앞장', '결정': ''})
            if alike:           # 베껴 넣을 것은 없지만, 부서 계획만 고치면 앞장이 옛 글로 남는다
                result['살필것'].append({'무엇': f'앞장과 부서 계획에 같은 글이 있는 사업 {len(alike)}개. 부서 계획을 고치면 앞장도 같게 고친다: '+' / '.join(alike), '어디서': '앞장', '결정': ''})
            if Path(a.out).exists():          # 위에서 빈 뼈대인 것을 보았다
                Path(a.out).unlink()
            save_json(new_path(a.out), {**result, '_지문': drawn(result)})
        return
    if a.list:
        for n in a.list.split(','):
            k, v = groups[int(n)-1]
            print(f'── {n}. {label(k)} · {len(v)}개')
            print('\n'.join(f'{s}/{i}  {t}' for s, i, t in v))
        return
    print(f'{book.path.name} · 구역 {len(book.sections)}개 · 본문 글자 {body}pt')
    print('── 생김새별 묶음 (번호. 생김새 ×개수 [처음~끝] 예시. 열다섯 개까지는 모두 보여 준다)')
    for n, (k, v) in enumerate(groups, 1):
        if n > 45:
            print(f'… 나머지 {len(groups)-45}묶음은 글자가 작아 줄였습니다. --list 번호로 볼 수 있습니다.')
            break
        words = list(dict.fromkeys(x[2] for x in v))
        if len(words) == 1 and len(v) > 2:
            sample = [f'{words[0][:30]} (모두 같은 글)']
        elif len(v) <= 15:
            sample = [w[:24] for w in words]
        else:
            sample = dict.fromkeys(words[len(words)*k//6][:36] for k in range(6))
        print(f'{n}. {label(k)} ×{len(v)} [{v[0][0]}/{v[0][1]}~{v[-1][0]}/{v[-1][1]}] ' + ' ∥ '.join(sample))
    listed = {x[:2] for _, v in groups for x in v}
    rare = [(sec, i, k, t) for sec, i, k, t in titles(book, a.range)[0] if (sec, i) not in listed and k[2] >= body+3]
    if rare:
        print(f'── 한 번만 나오는 큰 제목 {len(rare)}개. 빠진 부서나 사업일 수 있다')
        print('\n'.join(f'{sec}/{i}  {label(k)}  {t[:60]}' for sec, i, k, t in rare[:30]))
    toc = contents(book) if not a.range else []
    if toc:
        print(f'── 차례로 보이는 줄 {len(toc)}개')
        print(' ∥ '.join(t for _, _, t in toc)[:2500])


if __name__ == '__main__':
    cli(main)
