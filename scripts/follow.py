"""부서를 옮기거나 합치거나 새로 넣은 사업을 따라 함께 고칠 곳을 찾아 판정 파일로 적는다.

  python follow.py 사업표.json 계획서.hwpx "판정/따라 고치기.json"

옮길 부서를 적은 판정 파일을 사업표에 합친 뒤에 부르고, 만든 파일도 함께 합친다. 옮길 사업이 바뀌면 합치고 다시 부른다. 같은 파일에 새로 적는다.
이 파일은 손으로 고치지 않는다. '직접 볼 곳'은 다른 판정 파일에 적는다.

적어 주는 것
  앞쪽 표에서 옮긴 사업의 부서 칸, 합친 사업의 줄 빼기, 새 사업의 줄 넣기
  부서 표지의 사업 목록에서 나간 사업의 줄 빼기, 들어온 사업의 줄 넣기
  번호를 부서마다 1부터 매긴 계획서면 밀린 제목 번호와 목록의 번호
이미 고침을 적은 칸과 행은 건너뛴다. 모양이 달라 적지 못한 곳은 주소와 까닭을 알려 준다.
"""
import argparse
from collections import Counter, defaultdict
import copy
from difflib import SequenceMatcher
from itertools import pairwise
from pathlib import Path
import re

import apply
from hwpx import P, Book, Problem, address, blank, cell_text, cells_of, cli, covers, find_once, in_charge, load_table, named_people, nodes_at, outer_tables, own_text, particle, passages, resolve, save_part, spans, spots, squeeze, text, tool_part
from outline import plain_code
from review import KIND

BLANKED = re.compile('담당|쪽|페이지|비고|예산')          # 옮겨 온 줄에서 비워 둘 칸의 제목. 새 부서가 채운다
GROUP = re.compile('과제|정책|방향|영역|목표|분야|구분')          # 여러 사업을 묶는 칸의 제목
HELPERS = re.compile('협조|협력|관련|지원|연계')          # 주관이 아닌 부서를 적는 칸의 제목
WHEN = re.compile(r'\d{1,2}월|\d{1,2}[./]\d{1,2}')          # 줄 앞에 때를 적은 표. 사업이 아니라 행사를 늘어놓은 일정표다
PLAIN = re.compile('(?:운영|계획|추진|활동|실시|활성화|내실화|강화|프로그램|사업|학교|본교|우리|및|의)*')          # 사업 이름 앞뒤에 붙어도 같은 사업인 말
ENDS = re.compile(f'({KIND})(?:운영|계획|추진|활동|실시|활성화|내실화|강화)*$')
SIDES = re.compile('봄|여름|가을|겨울|저학년|고학년|학부모|학생|교(?=사|원|직원)')          # 이것이 다르면 나머지가 같아도 다른 사업이다
NUMBERS = re.compile(r'번호|연번|순번|^순$|^no\.?$', re.I)
TASK = re.compile(r'(\d+(?:-\d+)+)([.)]?\s*)')          # 과제 칸의 '2-1-5. 학습환경 조성'에서 번호와 그 뒤의 꼴
HEAD = re.compile(r'([\s\-–▸▹▪▫•◦○●□■◆◇▶▷※*·ㆍ☞→◾◼‣]*)(?:(\d+(?:-\d+)+)([.)]?\s*)|(\d{1,2})([.)]\s*|\s+(?=[가-힣])))?')          # 목록 한 줄의 글머리, 사업 번호, 차례 번호. '1학기'의 1은 번호가 아니다


def tall(tc):
    return int(tc.find(P+'cellSpan').get('rowSpan'))


def lines(tc):
    return [s for s in (own_text(q) for q in tc.iter(P+'p')) if s]


def key_of(x):
    return x['번호'] or x['이름']


def stem(s):
    """목록의 번호와 글머리, 기호를 뗀 이름. 이름에 든 수는 남긴다."""
    s = s[HEAD.match(s).end():]
    return re.sub(r'[^0-9A-Za-z가-힣]', '', re.sub(r'^(?:[가-하][.)]|[Ⅰ-Ⅻ][.)]?)\s*', '', s))


class Name:
    """목록의 줄과 견줄 사업 이름 하나"""
    def __init__(self, x):
        self.x, self.stem = x, stem(x['이름'])
        self.digits, self.pair = re.findall(r'\d+', self.stem), SequenceMatcher(None, '', self.stem)

    def like(self, line, digits):
        """줄이 이 이름과 얼마나 같은가. 똑같으면 2, '운영 계획'처럼 뜻 없는 말만 더 붙었으면 1, 비슷하면 1보다 작은 수, 다르면 0. '1학기 상담'과 '2학기 상담', '예방 교육'과 '예방 연수'는 다르다."""
        if line == self.stem:
            return 2
        short, long = sorted((len(line), len(self.stem)))
        if short < 6 or long > 1.6*short+2 or digits and self.digits and digits != self.digits:          # 이름을 품은 긴 줄에는 다른 일도 적혀 있다
            return 0
        inside = line in self.stem or self.stem in line
        if inside and PLAIN.fullmatch(max(line, self.stem, key=len).replace(min(line, self.stem, key=len), '', 1)):
            return 1
        self.pair.set_seq1(line)
        if not inside and min(self.pair.real_quick_ratio(), self.pair.quick_ratio()) <= .72:
            return 0
        if (mine := set(SIDES.findall(self.stem))) and (other := set(SIDES.findall(line))) and mine != other:
            return 0
        rate, a, b = min(self.pair.ratio(), .99), ENDS.search(line), ENDS.search(self.stem)
        return max(rate, .75) if inside else rate*(rate > .72 and not (a and b and a[1] != b[1]))


def renumbered(now, old, new):
    """글 맨 앞의 번호 old를 new로. '03'처럼 자릿수를 맞춰 적었으면 그대로 맞춘다."""
    return re.sub(rf'0*{old}', lambda m: str(new).zfill(len(m[0])) if m[0].startswith('0') else str(new), now, count=1)


OTHER = object()          # 이름 칸에 있는데 어느 사업인지 모르는 줄


def josa(word, tail):
    """받침에 맞는 조사를 붙인 말. 부서가 그대로 읽는 까닭에 쓴다."""
    return word+(particle(word, tail)[0] or {'을': '을(를)', '으로': '(으)로'}[tail])


class Listing:
    """사업이 적힌 표 하나. entries는 [(행, 열, 몇째 줄, 사업)], owner는 {이름 칸: [줄마다 딸린 사업, 모르는 줄이면 OTHER]}다."""
    def __init__(self, match, at, tbl, homes, dept=''):
        self.at, self.tbl, self.grid, self.homes = at, tbl, cells_of(tbl), homes
        self.lines, self.rows = {k: lines(tc) for k, tc in self.grid.items()}, {}          # rows는 {행: 그 행을 지나는 칸들}
        self.said = {k: squeeze(''.join(v))[0] for k, v in self.lines.items()}
        for (r, c), tc in self.grid.items():
            for k in range(r, r+tall(tc)):
                self.rows.setdefault(k, []).append((r, c))
        self.unsure, self.heads, found = [], {}, defaultdict(dict)          # found는 {(행, 사업): {(열, 줄들): 닮은 정도}}
        for (r, c), said in self.lines.items():
            near = {dept} if dept else {homes[s] for k in self.rows[r] for s in ([self.said[k]] if self.said[k] in homes else [squeeze(w)[0] for w in self.lines[k] if len(w) < 30]) if s in homes}
            whole = match(''.join(said), near) if 1 < len(said) < 4 else (None, ())
            each = [match(s, near) for s in said]
            if whole[0] is not None and whole[1] > max((rate for x, rate in each if x is not None), default=0):          # 이름 하나를 두 줄에 나눠 적은 칸
                found[r, id(whole[0])][c, tuple(range(len(said)))] = whole
                continue
            for k, (x, rate) in enumerate(each):
                if x is not None:
                    found[r, id(x)][c, (k,)] = x, rate
                elif rate:
                    self.unsure.append((r, c, k, rate))
        votes = Counter(c for some in found.values() for c, _ in some)          # 과제 이름이 사업 이름과 비슷하기도 하다. 사업이 많이 적힌 열이 이름 칸이다
        self.entries, self.rates, held = [], {}, defaultdict(dict)          # rates는 {(행, 열, 사업의 id): 닮은 정도}
        for (r, _), some in found.items():
            (c, ks), (x, rate) = max(some.items(), key=lambda t: (t[1][1] == 2, votes[t[0][0]], t[1][1]))
            self.entries.append((r, c, ks[0], x))
            self.rates[r, c, id(x)] = rate
            held[r, c].update({k: x for (cc, more), (_, much) in some.items() if cc == c and (much >= 1 or more == ks) for k in more})          # 한 칸에 같은 이름을 두 번 적었어도 모두 그 사업의 줄이다. 비슷하기만 한 다른 줄은 아니다
        self.entries.sort(key=lambda e: e[:3])
        self.names = {c for _, c, _, _ in self.entries}
        marks = Counter(HEAD.match(self.lines[r, c][k])[1].strip() for r, c, k, _ in self.entries)
        self.mark = marks.most_common(1)[0][0] if marks else ''
        self.owner = {}
        for r, c in self.grid:
            if c in self.names and (r, c) in held or c in self.names and self.lines[r, c] and self.entries and r >= self.entries[0][0]:
                out, heads = [], {HEAD.match(self.lines[r, c][k])[1].strip() for k in held[r, c]} or {self.mark}          # 칸마다 다른 글머리를 쓰기도 한다
                for k, s in enumerate(self.lines[r, c]):
                    mark = HEAD.match(s)[1].strip()
                    below = out and out[-1] is not OTHER and k not in held[r, c] and (mark not in heads and mark or re.match(r'\s*[(※*]', s))          # '- 협력강사 운영'처럼 글머리가 다르면 앞 사업에 딸린 줄이다
                    out.append(held[r, c].get(k) or (out[-1] if below else OTHER))
                self.owner[r, c] = out

    def heading(self, c):
        """그 열의 제목. 맨 위 행에서 읽고, 맨 위 행이 모두 합친 칸 하나에 적은 표 이름이면 그 아래 행에서 읽는다."""
        if c not in self.heads:
            top = 1 if len(self.rows[0]) == 1 and len(self.rows.get(1, ())) > 1 else 0
            cells = [(k, int(self.grid[r, k].find(P+'cellSpan').get('colSpan'))) for r, k in self.rows[top] if r == top]
            under = [k for k, wide in cells if k <= c < k+wide]
            self.heads[c] = self.said[top, under[0]] if under and self.entries and self.entries[0][0] > top else ''
        return self.heads[c]

    def sure(self, r, c, x):
        """줄을 빼도 될 만큼 같은 이름인가. 똑같거나, 번호까지 같거나, '운영 계획'만 더 붙었으면 그렇다."""
        return self.rates.get((r, c, id(x)), 0) >= 1

    def one_dept(self, k):
        """부서 하나만 적은 칸인가. 좁은 칸에는 '과학' / '정보부'처럼 이름 하나를 두 줄에 나눠 적기도 한다. 사업마다 적은 것이 아니다."""
        said = self.said[k].removesuffix('장')
        return said in self.homes or said+'부' in self.homes and not all(squeeze(s)[0]+'부' in self.homes for s in self.lines[k])

    def beside(self, r, c):
        """이름 칸의 줄마다 부서나 담당, 쪽을 나란히 적은 같은 행의 칸들. 줄 수만 같은 과제나 운영 내용 칸은 아니다."""
        n = len(self.lines[r, c])
        return [k for k in self.rows[r] if k[0] == r and k[1] not in self.names and len(self.lines[k]) == n > 1 and tall(self.grid[k]) == tall(self.grid[r, c]) and not self.one_dept(k)
                and (all(squeeze(s)[0] in self.homes for s in self.lines[k]) or re.search('담당|쪽|페이지|부서', self.heading(k[1])))]

    def shared(self, r, c):
        """사업이 하나뿐인 이름 칸과 나란한 담당과 쪽의 칸들. 이름 칸에 새 사업의 줄을 더하면 그 사업의 담당과 쪽으로도 읽힌다."""
        return [k for k in self.rows[r] if k[0] == r and k[1] not in self.names and self.lines[k] and len(self.lines[r, c]) == 1 and tall(self.grid[k]) == tall(self.grid[r, c]) and re.search('담당|쪽|페이지', self.heading(k[1]))]

    def calendar(self):
        """때를 앞 칸에 적은 일정표인가. 사업을 합쳐도 그 행사는 그대로 열리기도 한다."""
        left = [any(WHEN.match(self.said[k]) for k in self.rows[r] if k[1] < c) for r, c, _, _ in self.entries]
        return 2*sum(left) > len(left)

    def number_at(self, r, c, k):
        """이 사업의 차례 번호가 적힌 자리와 그 수. 이름 앞에 붙어 있거나((행, 열, 줄), 수), 왼쪽의 번호 칸에 있다((행, 열, None), 수)."""
        if m := HEAD.match(self.lines[r, c][k])[4]:
            return (r, c, k), int(m)
        rows = [e[0] for e in self.entries if e[1] == c]
        for n in range(c-1, -1, -1):
            if n in self.names:
                break
            cells = [self.said.get((a, n), '') for a in rows]
            if self.said.get((r, n)) and re.fullmatch(r'\d{1,2}[.)]?', self.said[r, n]) and (NUMBERS.search(self.heading(n)) or not BLANKED.search(self.heading(n)) and len(rows) > 1
                                                                                     and [re.sub(r'\D', '', s).lstrip('0') for s in cells] == [str(k) for k in range(1, len(rows)+1)]):
                return (r, n, None), int(re.sub(r'\D', '', self.said[r, n]))
        return None, None


class Follow:
    def __init__(self, table, book, order, names=None):
        """order는 고친 뒤에 부서마다 놓인 {부서: [사업]}, names는 이번에 이름을 고친 사업의 {id: 새 이름}이다. table의 '사업'에 든 것과 같은 것이어야 한다."""
        self.table, self.book, self.rows, self.left, self.names = table, book, [], [], names or {}
        self.home = {id(x): dept for dept, some in order.items() for x in some}
        self.programs = [x for x in table['사업'] if x.get('범위')]
        self.stems = [Name(x) for x in self.programs]
        self.homes = {squeeze(n)[0]: n for n in (*(d['이름'] for d in table['부서']), *(x['부서'] for x in table['사업']), *order) if n}
        self.known, self.found, self.mixed = {}, {}, set()         # 교육청 과제의 번호 -> 이름, 목록의 줄 -> 사업, 사업 둘이 함께 적힌 줄
        self.fixes = [r for r in table.get('고침', []) if apply.approved(r, True)]
        self.cut = [str(r['위치']) for r in self.fixes if r.get('작업') == '지우기' and '#' not in str(r.get('위치'))]
        self.parted = [x for x in self.programs if any(covers(at, *spans(x['범위'])[0][:2]) for at in self.cut) and id(x) not in self.home]         # 제목까지 지운 사업
        self.moved = [x for x in self.programs if x not in self.parted and self.goal(x) != x['부서']]
        self.born = [x for x in table['사업'] if not x.get('범위') and any(r.get('작업') == '새 사업' and r.get('사업') == x['번호'] for r in self.fixes)]
        self.order = {dept: [x for x in some if not any(x is y for y in self.parted)] for dept, some in order.items()}
        self.gone, self.away = {id(x) for x in self.parted}, {id(x) for x in self.moved}
        self.built = set()          # edit가 줄마다 새로 적은 부서 칸 (표, 행, 열). dept_cells가 또 고치지 않는다
        self.busy, self.cut_rows = {}, {}          # 이미 고침이 있는 칸 -> 그 고침, 이미 빼기로 한 (표, 행) -> 그 고침
        self.reach, self.seen = {}, {}          # 고침(id) -> 그 고침이 닿는 칸이나 (표, 행), 표의 주소 -> 읽은 목록
        for r in self.fixes:
            at = str(r.get('위치') or '')
            try:
                if r.get('작업') == '바꾸기':          # 행이나 문단의 주소로 적었어도 그 글이 든 칸만 고치는 것이다
                    tc = next(find_once(nodes_at(book, at), r['지금'], '')[0].para.iterancestors(P+'tc'), None)
                    if tc is not None:
                        self.busy.setdefault(tc, r)
                        self.reach[id(r)] = tc
                elif '#' in at and r.get('작업') in ('칸', '지우기', '행 지우기', '넣기', '행 넣기'):
                    _, tbl, tc = resolve(book, at)
                    self.reach[id(r)] = (tbl, address(at)[3]) if tc is None else tc
                    if r['작업'] == '행 지우기':
                        self.cut_rows.setdefault((tbl, address(at)[3]), r)
                    elif tc is not None and r['작업'] != '넣기':
                        self.busy.setdefault(tc, r)
            except (Problem, KeyError):
                continue

    def goal(self, x):
        """결국 맡을 부서. '옮기기' 고침으로 직접 옮긴 사업은 놓인 자리의 부서다."""
        return self.home.get(id(x)) or (x['새부서'] if x.get('새부서') and apply.approved(x, True) else x['부서'])

    def name(self, x):
        return self.names.get(id(x)) or x['이름']

    def likes(self, words):
        """목록의 한 줄과 이름이 같거나 비슷한 사업들. [(번호가 같은가, 닮은 정도, 사업)]"""
        if words not in self.found:
            line, code, out = stem(words), HEAD.match(words)[2], []
            digits, whole = re.findall(r'\d+', line), {n.stem for n in self.stems if len(n.stem) > 3 and n.stem in line}
            if len([s for s in whole if not any(s != z and s in z for z in whole)]) > 1:          # '텃밭 가꾸기, 숲길 걷기'처럼 한 줄에 사업 둘을 적었다
                self.mixed.add(words)
                line = ''
            for name in self.stems if line else ():
                rate, own = name.like(line, digits), plain_code(name.x)
                same = bool(code) and code == own
                if not rate or code and not same and (rate != 2 or '-' in own and code.count('-') != own.count('-')):          # '1-1-2. 과제 이름'은 사업이 아니고, 번호가 다르면 이름이 비슷해도 다른 사업이다
                    continue
                out.append((same, rate, name.x))
            self.found[words] = out
        return self.found[words]

    def match(self, words, near=()):
        """목록의 한 줄이 가리키는 (사업, 닮은 정도). 어느 것인지 가리지 못하면 (None, 후보들), 사업이 아니면 (None, ()). near는 그 표나 줄에 적힌 부서들이다."""
        rated = [((same, x['부서'] in near, rate == 2), rate, x) for same, rate, x in self.likes(words)]
        if not rated:
            return None, ()
        best = max(rated, key=lambda t: t[:2])
        rivals = [x for sure, rate, x in rated if sure == best[0] and best[1]-rate < .06]
        if len(rivals) != 1:
            return None, tuple(rivals)
        return best[2], best[1]+(best[0][0] and best[1] < 1)          # 번호까지 같으면 이름이 조금 달라도 그 사업이다

    def add(self, x, work, where, now, new, why, by=None):
        self.rows.append({'사업': key_of(x), '작업': work, '위치': where, '지금': now, '바꿀': new, '갈래': '옮김', '왜': why, '쪽': '', '원문': '', '중요': '권장',
                          '따라': ','.join(dict.fromkeys(f"{key_of(y)}→{'합침' if id(y) in self.gone else self.goal(y)}" for y in by or [x]))})          # 이 결정이 바뀌면 함께 고쳐야 한다

    def tell(self, at, words):
        if (said := f'[{at}] {words}' if at else words) not in self.left:
            self.left.append(said)

    def touched(self, seen, r, c=None):
        """이 칸을 이미 고치거나 이 행을 이미 빼는 고침. 열을 주지 않으면 그 행의 어느 칸이든 본다."""
        if c is not None:
            return self.busy.get(seen.grid[r, c]) or self.cut_rows.get((seen.tbl, r))
        return self.cut_rows.get((seen.tbl, r)) or next((self.busy[tc] for (a, _), tc in seen.grid.items() if a == r and tc in self.busy), None)

    def dept_word(self, dept):
        """'모두 바꾸기'로 부서 이름을 바꾸는 중이면 새 이름. 새로 적는 글에는 그 고침이 미치지 않는다."""
        return next((str(r['바꿀']) for r in self.fixes if r.get('작업') == '모두 바꾸기' and squeeze(str(r.get('지금') or ''))[0] == squeeze(dept)[0]), dept)

    def tasks_of(self, x):
        """사업이 딸린 교육청 과제의 {번호: 이름}. 묶음 제목이나, 새 사업이면 본문에 적은 묶음 제목에서 읽는다."""
        if x.get('제목묶음'):
            s, i, _ = spans(x['제목묶음'])[0]
            groups = [[lines(tc) for _, tc in sorted(cells_of(tbl).items(), key=lambda t: t[0])] for tbl in outer_tables(self.book.tops(s)[i])]
        else:
            groups = [[re.split(r'\n| / ', c.strip()) for c in s.split('|')] for r in self.fixes if r.get('작업') == '새 사업' and r.get('사업') == x['번호'] for _, s in (r.get('본문') or [])[:2] if isinstance(s, str)]
        out = {}
        for cells in groups:
            for codes, names in pairwise(cells):
                if codes and len(codes) == len(names) and all(re.fullmatch(r'\d+(?:-\d+)+[.)]?', c.strip()) for c in codes):
                    out.update({code: n.strip() for c, n in zip(codes, names, strict=True) for code in [c.strip().rstrip('.)')] if code != plain_code(x)})          # 묶음 제목 없이 쓴 새 사업의 첫 줄은 과제가 아니라 제 이름이다
        steps = plain_code(x).split('-')          # 묶음 제목 없이 넣은 새 사업은 번호가 같은 과제의 이름을 빌린다
        return {**{c: self.known[c] for c in ('-'.join(steps[:n]) for n in range(2, len(steps))) if c in self.known}, **out}

    def named_anew(self, s):
        """이름이 바뀐 과제를 '모두 바꾸기'로 고치는 중이면, 새로 넣는 줄에는 새 이름을 적는다."""
        for r in self.fixes:
            if r.get('작업') == '모두 바꾸기' and len(re.findall('[가-힣]', str(r.get('지금') or ''))) >= 4:
                s = re.sub(r'\s*'.join(map(re.escape, squeeze(r['지금'])[0])), lambda _, new=str(r.get('바꿀') or ''): new, s)
        return s

    def coming(self, tc):
        """이번 고침을 넣은 뒤에 그 칸에 적힐 글"""
        now, fix = cell_text(tc, ' '), self.busy.get(tc) or {}
        if fix.get('작업') == '칸':
            now = ' '.join(str(fix.get('바꿀') or '').split())
        elif fix.get('작업') == '바꾸기' and (at := spots(now, str(fix['지금']))):
            now = now[:at[0][0]]+str(fix.get('바꿀') or '')+now[at[0][1]:]
        return self.named_anew(now)

    def as_listed(self, seen, r, k, task, x):
        """새 줄에 적을 과제 이름(task)을 그 표의 같은 열에 적힌 말로. 앞쪽 표와 묶음 제목의 말이 조금 달라도 같은 과제의 칸이 둘 생기지 않게 한다. 번호만 같고 이름이 다르면 그대로 두고 알린다."""
        (code, _), name, same = TASK.match(task).groups(), stem(task), []
        for (a, j), tc in seen.grid.items():
            said = self.coming(tc) if j == k and sum(bool(TASK.match(s)) for s in seen.lines[a, j]) == 1 else ''
            if (m := TASK.match(said)) and m[1] == code:
                same.append((not a <= r < a+tall(tc), abs(a-r), said, cell_text(tc, ' ')))          # 새 줄 바로 위의 칸, 가까운 칸의 차례로
        for *_, said, was in sorted(same):          # 그 칸의 이름을 이번에 고치는 중이면 고치기 전 이름이 묶음 제목과 같다
            if any(n in name or name in n or SequenceMatcher(None, n, name, False).ratio() >= .8 for n in map(stem, (said, was))):
                return said
        if same:
            self.tell(f'{seen.at}:{r}', f"아래에 넣는 '{self.name(x)[:24]}'의 과제를 '{task[:30]}'(으)로 적었습니다. 이 표에는 같은 번호의 과제가 '{min(same)[2][:30]}'(으)로 적혀 있으니, 어느 이름이 맞는지 보고 하나로 맞추세요.")
        return task

    def read(self, at, tbl, dept=''):
        seen = self.seen[at] = Listing(self.match, at, tbl, self.homes, dept)
        for r, c, k, some in seen.unsure:
            if any(id(x) in self.away | self.gone for x in some):
                self.tell(f'{at}:{r},{c}', f"'{seen.lines[r, c][k][:30]}'이(가) 이름이 같거나 비슷한 사업 {len(some)}개({', '.join(key_of(x) for x in some[:4])}) 가운데 어느 것인지 알 수 없습니다. 옮기거나 합친 사업이면 직접 고치세요.")
        return seen

    # ── 앞쪽 표 ──
    def front(self):
        """부서 계획 밖에 있는 표에서 옮긴 사업의 부서 칸을 새 부서로 바꾸고, 합친 사업의 줄을 빼고, 새 사업의 줄을 넣는다."""
        overview, homes, rest = [], [d['범위'] for d in self.table['부서'] if d.get('범위')], defaultdict(list)
        inside = {(s, i) for w in (*homes, *(x['범위'] for x in self.programs)) for s, lo, hi in spans(w) for i in range(lo, hi)}
        start = min(inside, default=(0, 0))
        for s in sorted(self.book.sections):
            for i, p in enumerate(self.book.tops(s)):
                if (s, i) in inside:
                    continue
                self.boxed(f'{s}/{i}', p)
                for n, tbl in enumerate(outer_tables(p)):
                    seen = self.read(f'{s}/{i}#{n}', tbl)
                    if (s, i) < start and len(seen.entries) > 1 and not seen.calendar() and (any(v in self.homes or len(some) > 1 and all(squeeze(s)[0] in self.homes for s in some) for v, some in zip(seen.said.values(), seen.lines.values(), strict=True)) or self.short_names(seen)):          # 앞쪽에서 사업마다 부서를 적은 표가 총괄표다. 교육청 과제만 늘어놓은 표와 부록의 업무분장표는 아니다
                        overview.append(seen)
                        self.born_cells(seen)
                        self.edit(seen, self.gone, self.seats(seen), '앞쪽 표')
                    else:
                        for x in {id(e[3]): e[3] for e in seen.entries if id(e[3]) in self.gone}.values():
                            rest[id(x)].append(seen.at)
                    self.dept_cells(seen)
                    self.shared_cells(seen)
        for x in self.parted:
            if at := rest[id(x)]:
                self.tell('', f"합치거나 없앤 '{x['이름']}'이(가) 적힌 다른 표: {', '.join(f'[{a}]' for a in at[:6])}. 빼거나 고칠지 보세요.")
        for x in (*self.moved, *self.parted):          # 이름을 달리 적은 줄은 찾지 못한다. 말없이 넘기지 않는다
            peers = [y for y in self.programs if y['부서'] == x['부서'] and y is not x]
            here = [y for y in peers if any(e[3] is y for seen in overview for e in seen.entries)]
            if overview and 2*len(here) >= len(peers) and not any(e[3] is x for seen in overview for e in seen.entries):
                self.missed(x, overview, '앞쪽 총괄표')
        placed = {id(x) for seen in overview for x, _ in self.seats(seen)} | {id(x) for seen in overview for x in self.born if self.listed(seen, x)}
        if some := [x for x in self.born if id(x) not in placed]:
            self.tell('', f"앞쪽 총괄표에서 새 사업의 자리를 정하지 못했습니다: {', '.join(self.name(x) for x in some)}."
                      + (f" 사업과 부서를 적은 표는 {', '.join(f'[{seen.at}]' for seen in overview[:8])}입니다. 실어야 하는 표에 '행 넣기'로 적으세요." if overview else ''))
        elif plain := [seen.at for seen in overview if self.born and not any(HEAD.match(seen.lines[r, c][k])[2] for r, c, k, _ in seen.entries)]:
            self.tell('', f"사업 번호 없이 사업과 부서를 골라 적은 앞쪽 표 {', '.join(f'[{at}]' for at in plain[:8])}에도 새 사업을 실을지 보세요.")

    def missed(self, x, tables, where):
        """옮기거나 합친 사업의 줄을 찾지 못한 것을 알린다. 번호가 같은 줄이 있으면 그 자리도 적는다."""
        code = plain_code(x)
        near = next((f"[{seen.at}:{r},{c}]에 번호가 같은 '{s[:30]}'이(가) 있습니다" for seen in tables for (r, c), some in seen.lines.items() for s in some if '-' in code and HEAD.match(s)[2] == code), '')
        self.tell('', f"{where}에서 {'합치거나 없앤' if id(x) in self.gone else self.goal(x)+'(으)로 옮긴'} '{x['이름'][:24]}'의 줄을 찾지 못했습니다. {near or '이름을 달리 적었거나 다른 사업과 한 줄에 적었을 수 있습니다'}. 직접 보고 고치세요.")

    def boxed(self, at, p):
        """장 표지의 글상자에 늘어놓은 사업 목록. 크기가 고정이라 고치지 않고 알린다."""
        words = [own_text(q) for box in p.iter(P+'drawText') for q in box.iter(P+'p')]
        found = [x for w in words if w for x in [self.match(w)[0]] if x is not None]
        if len({id(x) for x in found}) < 3:
            return
        for x in {id(x): x for x in found if id(x) in self.gone}.values():
            self.tell(at, f"글상자의 사업 목록에 합치거나 없앤 '{x['이름'][:24]}'이(가) 남아 있습니다. 빼세요.")
        for x in self.born:
            where = next((str(r.get('위치') or '') for r in self.fixes if r.get('작업') == '새 사업' and r.get('사업') == x['번호']), '')
            if (m := re.match(r'(\d+)/(\d+)', where)) and any(covers(y['범위'], int(m[1]), int(m[2])) for y in found) and not any(stem(self.name(x)) in stem(w) for w in words):
                self.tell(at, f"글상자의 사업 목록에 새 사업 '{self.name(x)[:24]}'이(가) 없습니다. 글상자는 저절로 커지지 않으니, 줄이 남지 않으면 옆 사업과 한 줄에 적으세요.")

    def listed(self, seen, x):
        """그 표에 이미 이 사업의 줄이 있나. 본문 없이 표에만 있던 사업의 본문을 새로 넣기도 한다."""
        names, code = {stem(self.name(x)), stem(x['이름'])}, plain_code(x)
        alone = '-' in code and sum(plain_code(y) == code for y in self.table['사업']) == 1          # 부서마다 같은 번호를 쓰기도 한다
        told = [s for r in self.fixes if str(r.get('위치') or '').startswith(seen.at+':') for s in re.split(r'[|\n]', str(r.get('바꿀') or ''))]
        return any(stem(s) in names or alone and HEAD.match(s)[2] == code for s in (*told, *(s for v in seen.lines.values() for s in v)))

    def born_cells(self, seen):
        """표에만 있던 일의 본문을 새로 넣을 때, 그 줄의 부서 칸이 맡을 부서와 다르면 알린다. '늘봄학교'처럼 부서 목록에 없는 말이 적혀 있기도 하다."""
        full = {c for (_, c), said in seen.said.items() if said in self.homes}
        for x in self.born:
            names, code, to = {stem(self.name(x)), stem(x['이름'])}, plain_code(x), self.dept_word(self.goal(x))
            alone = '-' in code and sum(plain_code(y) == code for y in self.table['사업']) == 1          # 부서마다 같은 번호를 쓰면 번호로는 알 수 없다
            for (r, c), some in seen.lines.items():
                if any(stem(s) in names or alone and HEAD.match(s)[2] == code for s in some):
                    for a, k in seen.rows[r]:
                        said = seen.said[a, k]
                        if k in full and k != c and said and said != squeeze(to)[0] and not HELPERS.search(seen.heading(k)) and not self.touched(seen, a, k):
                            self.tell(f'{seen.at}:{a},{k}', f"새 사업 '{self.name(x)[:24]}'의 부서가 '{cell_text(seen.grid[a, k], ' ')[:20]}'(으)로 적혀 있습니다. {to}(으)로 고치세요.")

    def top_row(self, seen, e):
        """e가 표의 첫 사업이고 바로 위가 제목 행이면 그 제목 행의 번호. 그 행 아래에 넣으면 첫 사업의 위에 놓인다. 아니면 None이다."""
        r = e[0]
        if r < 1 or e is not seen.entries[0] or any(a < r < a+tall(tc) for (a, _), tc in seen.grid.items()) or any(TASK.match(s) or HEAD.match(s)[2] for (a, _), some in seen.lines.items() if a < r for s in some if s):
            return None
        return r-1

    def leading(self, seen, stay, inserts, dept):
        """목록의 첫 사업보다 앞에 올 사업들의 id. 앞쪽 표에서는 번호로, 부서 표지의 목록에서는 문서에 놓인 차례로 안다."""
        if not stay:          # 첫 사업이 나가고 그 자리에 들어오는 것도 첫 줄이다
            return set()
        first, rank = stay[0], {id(x): n for n, x in enumerate(self.order.get(dept, []))}
        return {id(x) for x, _ in inserts if (rank.get(id(x), 0) < rank.get(id(first[3]), -1) if dept else self.earlier(x, first[3]))
                and (self.joins(seen, x, first[3], *first[:2]) or self.top_row(seen, seen.entries[0]) is not None)}

    def seats(self, seen):
        """새 사업마다 총괄표에서 바로 위에 올 줄. 사업 번호가 적힌 표에서 번호 차례로 찾는다. [(새 사업, 위 줄)]"""
        def steps(x):
            return [int(n) for n in plain_code(x).split('-')] if re.fullmatch(r'\d+(?:-\d+){2,}', plain_code(x)) else []

        coded = [(steps(e[3]), e) for e in seen.entries if steps(e[3]) and id(e[3]) not in self.gone and HEAD.match(seen.lines[e[0], e[1]][e[2]])[2]]
        out = []
        for x in self.born:
            mine = steps(x)
            same = [t for t in coded if mine and len(t[0]) == len(mine) and t[0][0] == mine[0]]
            above = [t for t in same if t[0] < mine] or [t for t in same if t[0] == min(same, key=lambda t: t[0])[0] and self.top_row(seen, t[1]) is not None]          # 번호가 가장 앞이면 첫 줄. edit가 그 위에 넣는다
            stray = len(same) == 1 and 2*max(Counter(t[0][0] for t in coded).values()) > len(coded) > 3          # 다른 정책방향의 표에 끼어 있는 한 줄
            if above and not stray and not self.listed(seen, x):
                out.append((x, max(above, key=lambda t: t[0])[1]))
        return sorted(out, key=lambda t: steps(t[0]))          # 같은 줄 아래에 둘이 들어가면 번호가 앞선 것부터

    def dept_cells(self, seen):
        """옮긴 사업이 적힌 줄의 부서 칸을 새 부서로. 다른 사업이나 모르는 일이 함께 걸려 있으면 알리기만 한다."""
        full = {c for (r, c), said in seen.said.items() if said in self.homes or len(seen.lines[r, c]) > 1 and all(squeeze(s)[0] in self.homes for s in seen.lines[r, c])}
        calls = {} if full-seen.names else self.short_names(seen)
        jobs = defaultdict(list)
        exact = {id(e[3]) for e in seen.entries if seen.sure(e[0], e[1], e[3])}
        for e in seen.entries:
            if id(e[3]) in self.away:
                if id(e[3]) in exact and not seen.sure(e[0], e[1], e[3]):          # 같은 이름의 줄이 따로 있으면 이 줄은 다른 일이다
                    self.tell(f'{seen.at}:{e[0]},{e[1]}', f"'{seen.lines[e[0], e[1]][e[2]][:30]}'은(는) {self.goal(e[3])}(으)로 옮긴 '{e[3]['이름'][:20]}'과(와) 비슷하지만 이름이 같지 않아 부서를 그대로 두었습니다. 함께 옮기는 일이면 직접 고치세요.")
                    continue
                if e[1] in full:          # 부서와 사업을 한 열에 늘어놓은 차례. 줄을 새 부서 아래로 옮겨야 한다
                    over = next((seen.said[a, e[1]] for a in range(e[0]-1, -1, -1) if seen.said.get((a, e[1])) in self.homes), '')
                    if over and self.homes[over] != self.goal(e[3]):
                        self.tell(f'{seen.at}:{e[0]},{e[1]}', f"차례에서 '{e[3]['이름'][:24]}'이(가) {self.homes[over]} 아래에 있습니다. {self.goal(e[3])} 아래로 옮기세요.")
                for a, c in dict.fromkeys(k for r in range(e[0], e[0]+tall(seen.grid[e[0], e[1]])) for k in seen.rows[r]):          # 이름 칸이 여러 줄에 걸치고 세부 활동마다 부서를 적은 표도 있다
                    if c not in seen.names and (c in full or c in calls):
                        jobs[a, c].append(e)
        for (a, c), some in jobs.items():
            if (seen.tbl, a, c) in self.built:
                continue
            at, tc, said, now = f'{seen.at}:{a},{c}', seen.grid[a, c], seen.said[a, c], seen.lines[a, c]
            movers = [e[3] for e in some]
            to, was = {self.goal(x) for x in movers}, {x['부서'] for x in movers}
            wanted = {squeeze(d)[0] for d in was} if full else {calls[c][d] for d in was if d in calls[c]}
            names = ', '.join(x['이름'][:20] for x in movers)
            if fix := self.touched(seen, a, c):
                if fix['작업'] != '행 지우기' and not any(w and spots(str(fix.get('바꿀') or ''), w) for d in to for w in (d, self.called(seen, c, d) if full else calls[c].get(d))):
                    self.tell(at, f"{names}을(를) {', '.join(sorted(to))}(으)로 옮긴 것에 맞게 부서 칸도 고쳐야 하는데, 고침 {fix.get('순번', '')}이(가) 이 칸을 이미 고칩니다. 그 고침에 합쳐 적으세요.")
                continue
            if len(now) > 1 and said not in self.homes and all(e[0] == a and len(seen.lines[e[0], e[1]]) == len(now) for e in some):          # 사업과 부서를 한 칸에 줄마다 나란히 적은 표
                new = now[:]
                for _, _, k, x in some:
                    if squeeze(now[k])[0] == squeeze(x['부서'])[0]:
                        new[k] = self.dept_word(self.goal(x))
                if new != now:
                    self.add(movers[0], '칸', at, '\n'.join(now), '\n'.join(new), self.why(movers, '앞쪽 표의 부서를 맞춘다'), movers)
                    continue
            if said not in wanted and any(k[1] in full and k[1] != c and seen.said[k] in wanted for e in some for k in seen.rows[e[0]]):          # 협조 부서 칸
                continue
            if said and to and said in ({squeeze(d)[0] for d in to} if full else {calls[c].get(d) for d in to}):
                continue            # 이미 새 부서로 적혀 있다
            rows = range(a, a+tall(tc))
            inside = [e for e in seen.entries if e[0] < a+tall(tc) and a < e[0]+tall(seen.grid[e[0], e[1]])]
            mixed = any(self.goal(e[3]) not in to for e in inside) or any(not any(e[0] <= r < e[0]+tall(seen.grid[e[0], e[1]]) for e in inside) for r in rows) or any(
                OTHER in v for (r, _), v in seen.owner.items() if r in rows)
            if len(to) > 1 or len(was) > 1 or said not in wanted or mixed:
                why = ('칸이 옮기기 전의 부서와 다릅니다' if said not in wanted else '칸이 여러 줄에 걸쳐 있습니다' if tall(tc) > 1 else '칸의 줄에 다른 일이 함께 적혀 있습니다')
                self.tell(at, f"'{cell_text(tc, ' ')}' {why}. {names}을(를) {', '.join(sorted(to))}(으)로 옮긴 것이 드러나게 직접 고치세요.")
                continue
            new = next(iter(to))
            told = self.called(seen, c, new) if full else calls[c].get(new) or (new.removesuffix('부') if squeeze(next(iter(was)))[0] == said+'부' else '')
            if told:
                self.add(movers[0], '칸', at, cell_text(tc, ' '), told, self.why(movers, '앞쪽 표의 부서를 맞춘다'), movers)
            else:
                self.tell(at, f"'{cell_text(tc, ' ')}'을(를) {new}에 맞게 고치세요. {names}을(를) 옮겼습니다. 이 표에서는 부서를 줄여 적어 무엇이라고 적을지 정하지 못했습니다.")

    def called(self, seen, c, dept):
        """이 표의 그 열에서 dept를 어떻게 적는가. '영양/보건'을 '보건'이라고 적은 표에는 그대로 '보건'이라고 적는다. '숲부, 바다부'처럼 다른 부서와 함께 적은 칸에서는 배우지 않는다."""
        if (new := self.dept_word(dept)) != dept:
            return new
        words, same = set(re.findall('[가-힣]{2,}', dept)), squeeze(dept)[0]
        others = set(self.homes)-{same}

        def once(k):         # 사업마다 줄을 나눠 '숲부 / 숲부'라고 적은 칸이면 한 번만. 줄마다 말이 다르면 부서 하나를 부르는 말이 아니다
            return next(iter(some)) if len(some := {' '.join(s.split()) for s in seen.lines[k]}) == 1 else dept if seen.said[k] == same else ''

        said = Counter(once(k) for e in seen.entries if e[3]['부서'] == dept and id(e[3]) not in self.away for k in seen.rows[e[0]]
                       if k[1] == c and words & set(re.findall('[가-힣]{2,}', cell_text(seen.grid[k], ' '))) and not any(o in seen.said[k].replace(same, '¦') for o in others) and once(k))
        return said.most_common(1)[0][0] if said else next((once(k) for k, q in seen.grid.items() if k[1] == c and seen.said[k] == same), dept)

    def short_names(self, seen):
        """부서를 '교무', '과학정보'처럼 줄여 적은 열마다 {부서: 그 열에서 부르는 말}. 제목이 부서나 담당인 열만 본다."""
        out = {}
        for c in {c for _, c in seen.grid}-seen.names:
            if not re.search('부서|담당|주관', seen.heading(c)):
                continue
            called = defaultdict(Counter)
            for r, _, _, x in seen.entries:
                for a, k in seen.rows[r]:
                    whole, said = squeeze(x['부서'])[0], seen.said[a, k]
                    if k == c and len(said) > 1 and said in whole:
                        called[x['부서']][said] += 1
            if len(called) > 1 and len({v.most_common(1)[0][0] for v in called.values()}) == len(called):
                out[c] = {d: v.most_common(1)[0][0] for d, v in called.items()}
        return out

    def shared_cells(self, seen):
        """업무분장표처럼 옮기거나 합친 사업의 이름이 다른 일과 한 줄이나 한 칸에 섞여 적힌 부서의 줄. 고치지 않고 알린다."""
        for (r, c), said in seen.lines.items():
            if len(squeeze(''.join(said))[0]) > 400:
                continue
            for name, x in ((n.stem, n.x) for n in self.stems):
                if id(x) in self.away | self.gone and len(name) > 5 and not any(e[3] is x and e[0] == r for e in seen.entries):
                    for s in said:
                        if name in (whole := stem(s)) and whole != name and any(squeeze(x['부서'])[0] == seen.said[k] for k in seen.rows[r]):
                            self.tell(f'{seen.at}:{r},{c}', f"{x['부서']}의 줄에 '{x['이름'][:24]}'이(가) 다른 일과 함께 적혀 있습니다. {'다른 사업에 합친' if id(x) in self.gone else self.goal(x)+'(으)로 옮긴'} 것에 맞게 직접 고치세요.")

    def why(self, some, what):
        """부서가 읽을 까닭. 어디로 갔는지까지 적는다."""
        to = ', '.join(dict.fromkeys(self.goal(x) for x in some if id(x) in self.away))
        return f"{josa('·'.join(dict.fromkeys(x['이름'] for x in some)), '을')} {josa(to, '으로')+' 옮겨' if to else '다른 사업에 합치거나 없애'} {what}."

    # ── 목록 고치기 ──
    def covers(self):
        """부서 표지의 사업 목록을 부서가 바뀐 뒤에 맞춘다."""
        for d in self.table['부서']:
            if not d.get('범위') or any(covers(at, *spans(d['범위'])[0][:2]) for at in self.cut):          # 표지까지 지우는 부서
                continue
            s, lo, hi = spans(d['범위'])[0]
            order = self.order.get(d['이름'], [])
            mine = [x for x in self.programs if x['부서'] == d['이름']]
            leaving = [x for x in mine if id(x) in self.away | self.gone]
            coming = [x for x in order if x['부서'] != d['이름'] or not x.get('범위')]
            if not leaving and not coming:
                continue
            end = min((spans(x.get('제목묶음') or x['범위'])[0][1] for x in mine if spans(x['범위'])[0][0] == s), default=hi)
            tables = [self.lists[at] for i in range(lo, end) for at in self.lists if at.startswith(f'{s}/{i}#')]
            some = [seen for seen in tables if len(seen.entries) >= min(2, len(mine)) and seen.entries]
            if not some:
                self.told_list(d['이름'], s, lo, end, leaving, coming, tables)
                continue
            main = max(some, key=lambda seen: (len(seen.entries), bool(re.search('담당|쪽|사업|활동|방법', ''.join(map(seen.heading, {c for _, c in seen.grid}))))))          # 표지에 월별 일정표가 함께 있기도 하다
            for x in leaving:
                if not any(e[3] is x for seen in some for e in seen.entries):
                    self.missed(x, some, f"{d['이름']} 표지의 사업 목록")
            run = None          # 목록을 표 둘로 나눠 적었으면 앞 표의 끝 번호 (고치기 전, 고친 뒤)
            for seen in some:
                run = self.edit(seen, self.away | self.gone, self.after(seen, coming, order) if seen is main else [], f"{d['이름']} 표지의 사업 목록", d['이름'], run)
                if seen is not main and coming:
                    self.tell(seen.at, f"{d['이름']} 표지의 다른 표입니다. 들어온 {', '.join(self.name(x)[:20] for x in coming)}을(를) 여기에도 적을지 보세요.")

    def told_list(self, dept, s, lo, end, leaving, coming, tables):
        """표가 아니라 글로 적은 목록은 고치지 않고 알린다."""
        found = [(i, x) for i, p in enumerate(self.book.tops(s)[lo:end], lo) for q in [p, *p.iter(P+'p')] if q is p or not any(True for _ in q.iterancestors(P+'tc')) for x in [self.match(own_text(q), {dept})[0]] if x is not None and x['부서'] == dept]
        if len({id(x) for _, x in found}) < 2:
            if any(seen.entries for seen in tables):
                self.tell(tables[0].at, f"{dept} 표지의 표에서 사업 목록을 알아보지 못했습니다. "+' '.join(filter(None, (
                    f"나간 {', '.join(x['이름'][:20] for x in leaving)}을(를) 빼고" if leaving else '', f"들어온 {', '.join(self.name(x)[:20] for x in coming)}을(를) 넣고" if coming else '')))+' 번호를 직접 맞추세요.')
            return
        for i, x in found:
            if any(x is y for y in leaving):
                self.tell(f'{s}/{i}', f"{dept} 표지의 목록(글)에 나간 '{x['이름']}'이(가) 남습니다. 직접 빼고 번호를 맞추세요.")
        for x in coming:
            self.tell(f'{s}/{found[-1][0]}', f"{dept} 표지의 목록(글)에 들어온 '{self.name(x)}'을(를) 직접 넣으세요.")

    def after(self, seen, coming, order):
        """들어온 사업마다 목록에서 바로 위에 올 줄. 문서에서 앞에 오는 사업의 줄인데, 그것이 다른 과제이고 목록에 같은 과제의 줄이 있으면 그 가운데 마지막 것이다."""
        def kin(x, e):
            a, b = plain_code(x).rsplit('-', 1), plain_code(e[3]).rsplit('-', 1)
            return len(a) == len(b) == 2 and a[0] == b[0]

        rank, out = {id(x): k for k, x in enumerate(order)}, []
        stay = [e for e in seen.entries if id(e[3]) not in self.away | self.gone]
        for x in coming:
            if self.listed(seen, x):
                continue
            if not stay:
                self.tell(seen.at, f"목록에 '{self.name(x)}'의 줄을 넣을 자리를 찾지 못했습니다. 직접 넣으세요.")
                continue
            before = [e for e in stay if rank.get(id(e[3]), -1) < rank[id(x)]]
            above = max(before, key=lambda e: rank.get(id(e[3]), -1)) if before else max(stay, key=lambda e: e[0])
            same = [e for e in stay if kin(x, e)]
            out.append((x, above if not same or kin(x, above) else max(same, key=lambda e: rank.get(id(e[3]), -1))))
        return out

    def edit(self, seen, leaving, inserts, what, dept='', run=None):
        """목록에서 leaving의 줄을 빼고 inserts([(사업, 바로 위에 올 줄)])를 넣고, 차례로 매긴 번호를 다시 잇는다. 목록의 끝 번호 (고치기 전, 고친 뒤)를 돌려준다."""
        side = {}          # 사업과 나란히 줄마다 적은 칸 -> 그 이름 칸
        drafts, gone, by_cell, by_row = {}, set(), defaultdict(list), {}          # drafts는 {고쳐 적을 칸: [(고치기 전 몇째 줄인가, 글)]}, gone은 지울 행
        cells = sorted({(r, c) for r, c, _, x in seen.entries if id(x) in leaving})
        stay = [e for e in seen.entries if id(e[3]) not in leaving or not seen.sure(e[0], e[1], e[3])]          # 비슷하기만 한 줄은 빼지 않으니 번호도 그대로 센다
        if cells and not stay and not inserts:
            self.tell(seen.at, f"{what}에서 나간 사업의 줄을 빼면 남는 줄이 없습니다. "+('이 부서에 남은 사업의 이름으로 바꾸세요.' if self.order.get(dept) or not dept else "부서가 없어지는 것이면 표지까지 '지우기'로 적으세요."))
            return None

        lead = self.leading(seen, stay, inserts, dept)
        inserts = [*((x, stay[0]) for x, _ in inserts if id(x) in lead), *((x, e) for x, e in inserts if id(x) not in lead)]

        def draft(k):
            return drafts.setdefault(k, list(enumerate(seen.lines[k])))

        for r, c in cells:
            own, now = seen.owner[r, c], seen.lines[r, c]
            some = list({id(x): x for x in own if x is not OTHER and id(x) in leaving}.values())
            if doubt := [x for x in some if not seen.sure(r, c, x)]:          # 비슷하기만 한 줄을 빼면 다른 일이 사라진다
                said = ', '.join(now[k][:30] for r_, c_, k, x in seen.entries if (r_, c_) == (r, c) and any(x is y for y in doubt))
                self.tell(f'{seen.at}:{r},{c}', f"{what}의 '{said}'은(는) {', '.join(x['이름'][:20] for x in doubt)}과(와) 비슷하지만 이름이 같지 않아 빼지 않았습니다. 같은 사업이면 직접 빼세요.")
                some = [x for x in some if x not in doubt]
            if not some:
                continue
            out = set(map(id, some))
            names, keep = ', '.join(x['이름'][:20] for x in some), [k for k, x in enumerate(own) if x is OTHER or id(x) not in out]
            others = [k for k in seen.owner if k[0] == r and k[1] != c]
            free = tall(seen.grid[r, c]) == 1 and all(x is not OTHER and id(x) in leaving and seen.sure(*k, x) for k in others for x in seen.owner[k])
            if fix := self.touched(seen, r, *(() if not keep and free else (c,))):
                mine = self.busy.get(seen.grid[r, c])
                if fix['작업'] == '행 지우기':
                    gone.add(r)
                elif not (mine and mine['작업'] in ('칸', '지우기') and not spots(str(mine.get('바꿀') or ''), some[0]['이름'])):          # 이미 그 칸에 다른 사업을 적었으면 된 것이다
                    self.tell(f'{seen.at}:{r}', f"{what}에서 {names}의 줄을 빼야 하는데 그 행을 고치는 고침 {fix.get('순번', '')}이(가) 있습니다. 둘 가운데 하나만 남기세요.")
                continue
            if keep:
                drafts[r, c] = [t for t in draft((r, c)) if t[0] in keep]
                by_cell[r, c] += some
                together = seen.beside(r, c)
                side.update(dict.fromkeys(together, (r, c)))
                for k in together:          # 부서, 쪽, 담당을 사업과 나란히 적은 칸
                    drafts[k] = [t for t in draft(k) if t[0] in keep]
                    by_cell[k] += some
                for k in seen.grid:
                    if k[0] == r and k[1] not in seen.names and k not in together and len(seen.lines[k]) > 1 and not seen.one_dept(k) and (BLANKED.search(seen.heading(k[1])) or len(seen.lines[k]) == len(now) and not GROUP.search(seen.heading(k[1]))):
                        self.tell(f'{seen.at}:{r},{k[1]}', f"이 칸에 여러 줄이 있습니다. {names}에 딸린 것이 남지 않았는지 보세요.")
            elif free:
                gone.add(r)
                by_row[r] = some
            else:
                why = '여러 행에 걸친 칸입니다' if tall(seen.grid[r, c]) > 1 else '한 행에 남는 사업이 함께 적혀 있습니다' if any(x is not OTHER and id(x) not in leaving for k in others for x in seen.owner[k]) else '한 행에 어느 사업인지 모르는 줄이 함께 적혀 있습니다'
                self.tell(f'{seen.at}:{r},{c}', f"{what}에서 {names}을(를) 직접 빼세요. {why}.")
        for r, some in by_row.items():
            self.add(some[0], '행 지우기', f'{seen.at}:{r}', '', '', self.why(some, f'{what}에서 뺀다'), some)
        marks, fresh, last = self.sequence(seen, stay, inserts, what, run, lead)
        ran = [x for x in (*self.moved, *self.parted, *self.born) if not dept or dept in (x['부서'], self.goal(x))]
        for (r, c, k), (old, new) in marks.items():
            if k is None and r not in gone:
                now = cell_text(seen.grid[r, c], '')
                if fix := self.touched(seen, r, c):
                    self.tell(f'{seen.at}:{r},{c}', f"번호를 {renumbered(now, old, new)}(으)로 고쳐야 하는데 고침 {fix.get('순번', '')}이(가) 이 칸을 이미 고칩니다. 그 고침에 합쳐 적으세요.")
                    continue
                self.add(next(e[3] for e in stay if e[0] == r), '칸', f'{seen.at}:{r},{c}', now, renumbered(now, old, new), '사업이 드나들어 목록의 번호를 잇는다.', ran)
        started = set()
        for x, e in inserts:
            r, c, k, y = e
            if len([1 for v in seen.owner.get((r, c), ()) if v is not OTHER]) and self.joins(seen, x, y, r, c):          # 한 칸에 사업을 줄마다 적는 목록이면 그 칸에 한 줄을 더한다
                if home := self.foreign(seen, x, r, True):
                    self.tell(f'{seen.at}:{r},{c}', f"'{self.name(x)}'을(를) 넣을 줄의 부서 칸이 {home}입니다. {self.goal(x)}의 줄을 따로 만들어 직접 넣으세요.")
                    continue
                last_line = max(n for n, v in enumerate(seen.owner[r, c]) if v is y)
                side.update(dict.fromkeys(seen.beside(r, c), (r, c)))
                shared = [q for q in seen.shared(r, c) if not in_charge(self.goal(x), said := cell_text(seen.grid[q], ' ')) or named_people(said)]          # '숲부장'처럼 부서만 적은 칸은 그대로 맞다
                for cell, line in ((r, c), self.line_of(x, seen.lines[r, c][k], fresh.get(id(x)))), *((q, self.dept_word(self.goal(x)) if all(squeeze(s)[0] in self.homes for s in seen.lines[q]) else None) for q in seen.beside(r, c)), *((q, None) for q in shared):
                    if line is None:
                        self.tell(f'{seen.at}:{r},{cell[1]}', f"'{self.name(x)}'의 줄을 새로 넣었습니다. 이 칸에도 같은 자리에 한 줄을 넣어 나란히 맞추세요.")
                        continue
                    rows = draft(cell)
                    if id(x) in lead:          # 첫 사업의 줄 위에
                        spot = next(n for n, t in enumerate(rows) if t[0] == k)
                    else:
                        spot = next(n for n, t in enumerate(rows) if t[0] == last_line)+1
                        while spot < len(rows) and rows[spot][0] is None:          # 같은 자리에 먼저 넣은 줄 다음에
                            spot += 1
                    rows.insert(spot, (None, line))
                    by_cell[cell].append(x)
                continue
            top = self.top_row(seen, seen.entries[0]) if id(x) in lead else None
            r = top if top is not None else self.group_end(seen, r+tall(seen.grid[r, c])-1, gone)
            if top is None and (home := self.foreign(seen, x, r, False)):
                self.tell(f'{seen.at}:{r}', f"아래에 '{self.name(x)}'을(를) 넣으면 {home}의 칸에 들어갑니다. {self.goal(x)}의 줄이 되게 자리를 정해 '행 넣기'로 적으세요.")
                continue
            values, blanks = self.new_row(seen, x, seen.entries[0][0] if top is not None else r, c, y, fresh.get(id(x)), started, top is not None)
            if top is None and self.earlier(x, y):
                self.tell(f'{seen.at}:{r}', f"'{self.name(x)[:24]}'은(는) 번호로는 더 위에 올 사업이지만 {'문서에 놓인 차례대로' if dept else '첫 줄 위에는 넣을 수 없어'} 이 줄 아래에 적었습니다. 번호 차례가 어긋났다는 알림은 그대로 두어도 됩니다.")
            if blanks is None:
                row = ' | '.join(cell_text(tc, ' ')[:24] for (a, _), tc in sorted(seen.grid.items(), key=lambda t: t[0]) if a == r)
                more = [cell_text(tc, ' ')[:16] for _, tc in self.cells_to_fill(seen.grid, r, True) if tall(tc) > 1]
                self.tell(f'{seen.at}:{r}', f"아래에 '{self.name(x)}'의 줄을 '행 넣기'로 적으세요. 그 행은 '{row}'이고, 같은 꼴로 적으면 '{' | '.join(values)}'입니다."
                          + (f" 앞 행의 '{', '.join(more)}'에 드는 사업이 아니면 맨 앞에 과제 이름을 한 칸 더 적습니다." if more else ' 빈칸에 과제를 적으세요.'))
                continue
            where = f"{x['부서']}에서 들여와" if x.get('범위') else '새로 넣어'
            self.add(x, '행 넣기', f'{seen.at}:{r}', '', ' | '.join(values), f"{josa(self.name(x), '을')} {where} {what}에 적는다.", ran if id(x) in fresh else None)          # 번호는 함께 드나든 사업에 따라 달라진다
            if blanks:
                self.tell(f'{seen.at}:{r}', f"아래에 넣는 '{self.name(x)}'의 줄에서 {', '.join(blanks)} 칸은 비어 있습니다. 아는 것이면 채우세요.")
        for (r, c, k), (old, new) in marks.items():
            if k is None or r in gone:
                continue
            now = seen.lines[r, c][k]
            if len(seen.lines[r, c]) > 1:
                drafts[r, c] = [(n, renumbered(s, old, new) if n == k else s) for n, s in draft((r, c))]
                by_cell[r, c] += ran
            elif not self.touched(seen, r, c):
                part = now[:HEAD.match(now).end()+6].strip()
                self.add(next(e[3] for e in stay if e[:3] == (r, c, k)), '바꾸기', f'{seen.at}:{r},{c}', part, renumbered(part, old, new), '사업이 드나들어 목록의 번호를 잇는다.', ran)
            else:
                self.tell(f'{seen.at}:{r},{c}', f"번호를 {old}에서 {new}(으)로 고쳐야 하는데 고침 {self.touched(seen, r, c).get('순번', '')}이(가) 이 칸을 이미 고칩니다. 그 고침에 합쳐 적으세요.")
        for (r, c), rows in drafts.items():
            shifted = []
            if (r, c) in side and all(squeeze(s)[0] in self.homes for s in seen.lines[r, c]):          # 부서를 줄마다 적은 칸. 옮긴 사업의 줄은 새 부서로 적는다
                own = seen.owner[side[r, c]]
                self.built.add((seen.tbl, r, c))
                for n, (k, s) in enumerate(rows):
                    if k is not None and own[k] is not OTHER and id(own[k]) in self.away and squeeze(s)[0] == squeeze(own[k]['부서'])[0]:
                        rows[n] = k, self.dept_word(self.goal(own[k]))
                        shifted.append(own[k])
            now, new = seen.lines[r, c], [s for _, s in rows]
            if new == now:
                continue
            some = list({id(x): x for x in (*by_cell[r, c], *shifted)}.values())
            here = {id(x) for x in seen.owner.get((r, c), ())}          # 이 칸에 적혀 있던 사업들. 받는 부서의 표지에서는 옮긴 사업이 빠지는 것이 아니라 들어온다
            out, came = [x for x in some if id(x) in leaving and id(x) in here], [x for x in some if any(x is y for y, _ in inserts) and id(x) not in here]
            why = ' '.join(filter(None, (self.why(out, f'{what}에서 뺀다') if out else '', f"{josa(', '.join(self.name(x) for x in came), '을')} {what}에 적는다." if came else '', self.why(shifted, '앞쪽 표의 부서를 맞춘다') if shifted else ''))) or '사업이 드나들어 목록의 번호를 잇는다.'
            if fix := self.touched(seen, r, c):
                if fix['작업'] == '바꾸기' and new[:len(now)] == now:          # 다른 줄의 글만 고치는 칸이면 끝에 줄을 더해도 된다
                    self.add(some[0], '넣기', f'{seen.at}:{r},{c}', '', '\n'.join(new[len(now):]), why, some)
                elif fix['작업'] != '행 지우기':
                    self.tell(f'{seen.at}:{r},{c}', f"{why} 그런데 고침 {fix.get('순번', '')}이(가) 이 칸을 이미 고칩니다. 그 고침에 합쳐 적으세요. 모두 고치면 '{' / '.join(new)[:120]}'입니다.")
                continue
            self.add(some[0], '칸', f'{seen.at}:{r},{c}', '\n'.join(now), '\n'.join(new), why, some)
        return last

    def foreign(self, seen, x, r, inside):
        """새 줄이 들어갈 자리의 부서 칸이 그 사업의 부서가 아니면 그 부서. inside면 그 행의 칸에 한 줄을 더하고, 아니면 그 행 아래에 새 행을 넣는다. 아래까지 걸친 칸은 새 행도 품는다."""
        for k in seen.rows[r]:
            end = k[0]+tall(seen.grid[k])
            if k[1] in seen.names or seen.said[k] not in self.homes or HELPERS.search(seen.heading(k[1])) or not inside and end-1 <= r:
                continue
            if (home := self.future(seen, k)) != self.goal(x):
                return home
        return ''

    def future(self, seen, k):
        """옮기고 난 뒤 그 부서 칸에 적힐 부서. 그 칸의 사업이 모두 한 부서로 옮겨 가면 부서 칸도 바뀐다. 부서 칸이 아니면 빈 글이다."""
        if seen.said[k] not in self.homes:
            return ''
        left = {self.goal(e[3]) for e in seen.entries if k[0] <= e[0] < k[0]+tall(seen.grid[k]) and id(e[3]) not in self.gone}
        return next(iter(left)) if len(left) == 1 else self.homes[seen.said[k]]

    def group_end(self, seen, r, gone):
        """새 행을 넣을 자리. 아래로 묶인 칸의 남은 행이 모두 지워질 것이면 그 묶음이 끝난 자리다. 묶음 가운데에 넣으면 남의 과제에 딸린다."""
        ends = [a+tall(tc)-1 for (a, _), tc in seen.grid.items() if a <= r < a+tall(tc)-1]
        return max((end for end in ends if all(n in gone for n in range(r+1, end+1)) and not any(r < a <= end < a+tall(tc)-1 for (a, _), tc in seen.grid.items())), default=r)          # 거기서 다른 묶음이 시작해 더 내려가면 그 묶음의 가운데가 된다

    def joins(self, seen, x, y, r, c):
        """새 줄을 y의 칸에 한 줄로 더하나. 한 칸에 과제마다 사업을 줄로 늘어놓은 목록에서 과제가 같거나, 한 칸짜리 목록일 때다."""
        if len(seen.rows) == 1:
            return True
        tasks = [m[1] for k in seen.rows[r] if k[1] not in seen.names for s in seen.lines[k] if (m := TASK.match(s))]
        if tasks and not any(f'{plain_code(x)}-'.startswith(t+'-') for t in tasks):          # 다른 과제의 칸이다
            return False
        if len({(e[0], e[1]) for e in seen.entries}) == 1 < len(seen.entries):          # 제목 행 아래 한 칸에 사업을 모두 늘어놓은 목록
            return True
        a, b = plain_code(x).rsplit('-', 1), plain_code(y).rsplit('-', 1)
        return any(len({id(v) for v in own if v is not OTHER}) > 1 for own in seen.owner.values()) and len(a) == len(b) == 2 and a[0] == b[0] and bool(HEAD.match(seen.lines[r, c][0])[1].strip())

    def sequence(self, seen, stay, inserts, what, run=None, lead=()):
        """목록에 적힌 차례 번호. ({번호가 적힌 자리: (옛 번호, 새 번호)}, {넣을 사업의 id: 번호}, 끝 번호의 (고치기 전, 고친 뒤)).
        번호가 이어져 있었으면 다시 잇고, 아니면 부서마다 매긴 제목의 새 번호만 따르고 나머지는 알린다. run은 목록이 앞 표에서 이어질 때 앞 표의 끝 번호, lead는 첫 줄 위에 넣을 사업들의 id다."""
        written, kept, marks, fresh = [(e, *seen.number_at(*e[:3])) for e in seen.entries], {id(e) for e in stay}, {}, {}
        if not any(at for _, at, _ in written):
            return marks, fresh, None
        count = self.count if len({e[3]['부서'] for e in seen.entries}) == 1 else {}          # 여러 부서의 사업에 이어 매긴 연번은 부서 안의 번호가 아니다
        first = written[0][2]
        if all(at for _, at, _ in written) and [n for *_, n in written] == list(range(first, first+len(written))):
            now = run[1]+1 if run and first == run[0]+1 else first
            for e, at, old in written:
                for before in (True, False):
                    if not before and id(e) in kept:
                        if (new := count.get(id(e[3]), old if self.numbered and count else now)) != old:
                            marks[at] = old, new
                        now += 1
                    for x, above in inserts:
                        if above is e and (id(x) in lead) == before:
                            fresh[id(x)] = count.get(id(x), None if self.numbered and count else now)
                            now += 1
            return marks, fresh, (written[-1][2], now-1)
        for e, at, old in written:
            if at and id(e) in kept and plain_code(e[3]) == str(old) and count.get(id(e[3]), old) != old:
                marks[at] = old, count[id(e[3])]
        if len(stay) < len(seen.entries) or inserts:
            self.tell(seen.at, f"{what}의 번호가 1부터 차례로 이어져 있지 않아 다 잇지 못했습니다. 번호를 직접 보세요.")
        return marks, {id(x): count[id(x)] for x, _ in inserts if id(x) in count}, None

    def line_of(self, x, model, number):
        """model처럼 적은 목록의 한 줄"""
        m = HEAD.match(model)
        code = f"{plain_code(x)}{m[3] or ' '}" if m[2] and '-' in plain_code(x) else f"{str(number).zfill(len(m[4]) if m[4].startswith('0') else 1)}{m[5]}" if m[4] and number else ''
        return f'{m[1]}{code}{self.name(x)}'

    @staticmethod
    def cells_to_fill(grid, r, group):
        """'행 넣기'가 r행을 본떠 새로 만드는 칸. group이면 이 행에서 끝나는 여러 행짜리 칸도 새로 시작한다."""
        return sorted(((c, tc) for (k, c), tc in grid.items() if k == r and tall(tc) == 1 or group and tall(tc) > 1 and k+tall(tc)-1 == r), key=lambda t: t[0])

    @staticmethod
    def earlier(x, y):
        """1-2-2-2처럼 마디가 있는 번호로 x가 y보다 앞에 올 사업인가"""
        a, b = ([int(n) for n in re.findall(r'\d+', plain_code(z))] for z in (x, y))
        return len(a) == len(b) > 1 and a < b

    def new_row(self, seen, x, r, c, above, number, started, top=False):
        """(새 행에 적을 글, 비워 둔 칸의 제목들). 과제를 알 수 없으면 뒤의 것이 None이다. 과제는 사업의 묶음 제목이나 옛 부서 목록의 그 줄에서 가져오고, 담당과 쪽은 비운다.
        started는 새 묶음을 시작한 행들. 같은 자리에 새 묶음을 넣었으면 그 뒤에 오는 줄은 위 묶음에 이어질 수 없으므로 제 묶음 칸을 갖는다. top이면 첫 사업의 위에 넣는 것이라 r행에서 시작하는 칸을 모두 새로 적는다."""
        old, tasks, unknown, blanks = self.where.get(id(x)), self.tasks_of(x), set(), []
        k0 = next(k for a, cc, k, y in seen.entries if y is above and cc == c)
        digits = next((at[1] for e in seen.entries if e[1] == c for at, _ in [seen.number_at(*e[:3])] if at and at[2] is None), None)

        def before(k):          # 옛 부서 목록의 같은 제목 칸
            if not old:
                return None
            was, (a0, c0) = old
            wide, wide0 = (max(j for _, j in v.grid) for v in (seen, was))
            cols = [j for j in {j for _, j in was.grid} if j not in was.names and was.heading(j) == seen.heading(k) and seen.heading(k)]
            alike = was.heading(k) == seen.heading(k) or GROUP.search(was.heading(k)) and GROUP.search(seen.heading(k))          # 부서마다 '실천과제', '정책방향'처럼 달리 적기도 한다
            cols = cols if len(cols) == 1 else [k] if wide == wide0 and k not in was.names and alike else []
            return next((was.grid[a, j] for a, j in was.rows[a0] if cols and j == cols[0]), None)

        def told(k, tc):
            now = cell_text(tc, '\n')
            if k == c:
                return self.line_of(x, seen.lines[above_at][k0], number)
            if k in seen.names:
                unknown.add(k)
                return ''
            if k == digits:
                return f"{str(number).zfill(2 if re.match('0', now) else 1)}{re.sub(chr(92)+'d', '', now)}" if number else ''
            if '\n' in now and all(squeeze(s)[0] in self.homes for s in now.split('\n') if s.strip()):          # 사업마다 줄을 나눠 부서를 적은 칸
                return self.dept_word(self.goal(x))
            if squeeze(now)[0] in self.homes or re.search('부서|주관', seen.heading(k)) and k in self.short_names(seen):
                if HELPERS.search(seen.heading(k)) or any(j < k and squeeze(cell_text(q, ''))[0] in self.homes and not HELPERS.search(seen.heading(j)) for j, q in self.cells_to_fill(seen.grid, r, True)):          # 주관 부서 칸이 따로 있으면 협조 부서다
                    blanks.append(seen.heading(k) or '협조 부서')
                    return ''
                word = self.dept_word(self.goal(x)) if squeeze(now)[0] in self.homes else self.short_names(seen)[k].get(self.goal(x), '')
                if not word:
                    blanks.append(seen.heading(k))
                return word
            if '담당' in seen.heading(k):
                peers = {' '.join(cell_text(seen.grid[a, k], ' ').split()) for a, _, _, y in seen.entries if y is not x and y['부서'] == self.goal(x) and (a, k) in seen.grid}
                if len(peers) == 1 and in_charge(self.goal(x), word := peers.pop()) and not named_people(word):          # 그 부서의 다른 줄에 모두 '숲부장'이라고 적혀 있다
                    return word
            if BLANKED.search(seen.heading(k)):
                return ''
            if (m := TASK.match(now)) and f'{plain_code(x)}-'.startswith(m[1]+'-') and m[1] not in tasks:          # 바로 위 행과 같은 과제다
                return self.coming(tc)
            if m and (code := next((v for v in tasks if v.count('-') == m[1].count('-')), '')):
                return self.as_listed(seen, r, k, self.named_anew(f'{code}{m[2] or ". "}{tasks[code]}'), x)
            if (was := before(k)) is not None:
                said = self.named_anew(cell_text(was, ' '))
                if GROUP.search(seen.heading(k)) and squeeze(said)[0] and squeeze(said)[0] not in {seen.said[at] for at in seen.said if at[1] == k}:          # 부서마다 과제 이름이 다르면 옛 부서의 것이 맞지 않는다
                    mine = list(dict.fromkeys(cell_text(tc, ' ')[:24] for (a, j), tc in sorted(seen.grid.items(), key=lambda t: t[0]) if j == k and a and cell_text(tc, '')))
                    self.tell(f'{seen.at}:{r}', f"아래에 넣는 '{self.name(x)[:24]}'의 과제 칸에 옛 부서 목록의 '{said[:24]}'을(를) 적었습니다. 이 목록의 과제({', '.join(mine[:5])})에 드는 일이면 그 이름으로 고치세요.")
                return said
            if m or tall(tc) > 1 or GROUP.search(seen.heading(k)):
                unknown.add(k)
            elif seen.heading(k) and now:
                blanks.append(seen.heading(k))
            return ''

        above_at = next((a, cc) for a, cc, _, y in seen.entries if y is above and cc == c)
        if top:
            values = [told(k, seen.grid[r, k]).replace('|', '/') for _, k in sorted(at for at in seen.grid if at[0] == r)]
            return values, None if unknown else list(dict.fromkeys(blanks))
        ends = [(k, tc) for k, tc in self.cells_to_fill(seen.grid, r, True) if tall(tc) > 1]
        group = any((v := told(k, tc)) and squeeze(v)[0] != squeeze(self.dept_word(self.future(seen, (int(tc.find(P+'cellAddr').get('rowAddr')), k))) or self.coming(tc))[0] or BLANKED.search(seen.heading(k)) and cell_text(tc, '') for k, tc in ends) or bool(ends) and r in started
        if group:
            started.add(r)
        if group:
            unknown.clear()
        blanks.clear()
        values = [told(k, tc).replace('|', '/') for k, tc in self.cells_to_fill(seen.grid, r, group)]
        return values, None if unknown else list(dict.fromkeys(blanks))

    # ── 부서마다 1부터 매긴 번호 ──
    def numbers(self):
        """사업이 드나든 부서에서 달라지는 번호. {사업의 id: 새 번호}. 부서마다 1부터 차례로 매긴 계획서만 센다."""
        own = {d: [x for x in self.programs if x['부서'] == d] for d in dict.fromkeys(x['부서'] for x in self.programs)}

        def running(some):
            return [plain_code(x) for x in some] == [str(n) for n in range(1, len(some)+1)] and sum(map(self.shows, some)) >= len(some)/2

        shown = [d for d, some in own.items() if sum(plain_code(x).isdigit() and self.shows(x) for x in some) >= len(some)/2]
        all_ = [int(plain_code(x)) for d in shown for x in own[d] if plain_code(x).isdigit()]
        self.numbered = bool(shown) and (len(shown) == 1 or any(a >= b for a, b in pairwise(all_)))
        touched = list(dict.fromkeys(d for x in (*self.moved, *self.parted, *self.born) for d in (x['부서'], self.goal(x))))
        if not self.numbered:
            if len(shown) > 1 and any(d in shown for d in touched):
                self.tell('', '사업 번호가 부서를 넘어 이어지는 계획서로 보입니다. 옮긴 뒤의 번호는 고치지 않았습니다. 새로 매길지 정할것에 올리세요.')
            return {}
        out = {}
        for dept in touched:
            if own.get(dept) and not running(own[dept]):
                self.tell('', f'{dept}의 사업 번호가 1부터 차례로 이어지지 않아 밀린 번호를 고치지 않았습니다. 제목과 표지 목록의 번호를 직접 보세요.')
                continue
            for n, x in enumerate(self.order.get(dept, []), 1):
                if not x.get('범위') or x['부서'] != dept or plain_code(x) != str(n):
                    out[id(x)] = n
        return out

    def shows(self, x):
        """제목에 번호가 적혀 있나"""
        s, i, _ = spans(x['범위'])[0]
        return bool(re.match(rf'0?{plain_code(x)}(?!\d)', text(self.book.tops(s)[i])))

    def titles(self):
        """제목에 적힌 번호를 새 번호로 바꾼다."""
        for x in self.programs:
            if id(x) not in self.count or not (old := plain_code(x)).isdigit() or str(self.count[id(x)]) == old:
                continue
            s, i, _ = spans(x['범위'])[0]
            p, new = self.book.tops(s)[i], self.count[id(x)]
            why, depts = '사업을 옮기거나 합쳐 부서 안의 번호를 잇는다.', {x['부서'], self.goal(x)}
            by = [y for y in (*self.moved, *self.parted, *self.born) if {y['부서'], self.goal(y)} & depts] or [x]
            grids = [(n, cells_of(tbl)) for n, tbl in enumerate(outer_tables(p))]
            named = {(n, r) for n, grid in grids for (r, _), tc in grid.items() if stem(x['이름']) in stem(cell_text(tc, ''))}          # 본문 표가 한 문단에 있기도 하다. 사업 이름과 같은 행에 적힌 것만 제목 번호다
            cell = max((((r, c), n, tc) for n, grid in grids for (r, c), tc in grid.items() if (n, r) in named and re.fullmatch(rf'0?{old}\s*[.)]?', cell_text(tc, ''))), key=lambda t: (t[1], t[0][0], -t[0][1]), default=None)          # 묶음 제목과 한 문단에 있으면 뒤의 것이 사업 제목이다
            if cell:
                (r, c), n, tc = cell
                at, now = f'{s}/{i}#{n}:{r},{c}', cell_text(tc, '')
                if fix := self.busy.get(tc):
                    self.tell(at, f"'{x['이름'][:24]}'의 제목 번호를 {new}(으)로 고쳐야 하는데 고침 {fix.get('순번', '')}이(가) 이 칸을 이미 고칩니다. 그 고침에 합쳐 적으세요.")
                else:
                    self.add(x, '칸', at, now, renumbered(now, old, new), why, by)
                continue
            first = next((t.text for t in passages(p) if re.match(rf'\s*0?{old}(?!\d)', t.text)), '')
            if not first:
                self.tell(f'{s}/{i}', f"'{x['이름']}'의 제목에서 번호 {old}을(를) 찾지 못했습니다. {new}(으)로 직접 고치세요.")
            elif not any(r.get('위치') == f'{s}/{i}' and re.match(rf'\s*0?{old}(?!\d)', str(r.get('지금') or '')) for r in self.fixes):
                now = first.strip()[:len(old)+8].strip()
                self.add(x, '바꾸기', f'{s}/{i}', now, renumbered(now, old, new), why, by)

    def run(self):
        for x in (*self.born, *self.programs):
            self.known |= {c: n for c, n in self.tasks_of(x).items() if c not in self.known}
        self.count = self.numbers()
        self.lists, self.where = {}, {}          # 부서 표지에 있는 표들, 사업이 적힌 (표, (행, 열))
        for d in self.table['부서']:
            for s, lo, hi in spans(d['범위'])[:1] if d.get('범위') else ():
                end = min((spans(x.get('제목묶음') or x['범위'])[0][1] for x in self.programs if x['부서'] == d['이름'] and spans(x['범위'])[0][0] == s), default=hi)
                for i in range(lo, end):
                    for n, tbl in enumerate(outer_tables(self.book.tops(s)[i])):
                        seen = self.lists[f'{s}/{i}#{n}'] = self.read(f'{s}/{i}#{n}', tbl, d['이름'])
                        seen.entries = [e for e in seen.entries if e[3]['부서'] == d['이름']]
                        for r, c, _, x in seen.entries:
                            self.where.setdefault(id(x), (seen, (r, c)))
        self.front()
        self.titles()
        self.covers()
        for x in self.born:
            title = next((str(s) for r in self.fixes if r.get('작업') == '새 사업' and r.get('사업') == x['번호'] for _, s in (r.get('본문') or [])[:3] if isinstance(s, str) and stem(x['이름'])[:6] in re.sub(r'[^0-9A-Za-z가-힣]', '', s)), '')
            if (n := self.count.get(id(x))) and (m := re.match(r'\s*(\d+)(?![\d-])', title)) and int(m[1]) != n:
                self.tell('', f"새 사업 '{x['이름']}'의 제목 번호는 {m[1]}이(가) 아니라 {n}입니다. '새 사업' 고침의 본문에서 고치세요.")
        return self.rows, [self.handled(s) for s in self.left]

    def handled(self, said):
        """직접 볼 곳 가운데, 다른 판정 파일의 고침이 이미 그 자리를 고치는 것은 그렇다고 덧붙인다. 다시 불러도 같은 말만 나오면 끝났는지 알 수 없다.
        칸을 짚은 말이면 그 칸을 고친 것만 센다. 사업 이름을 짚은 말이면 그 줄의 부서 칸을 고친 것도 센다. 같은 행의 다른 칸을 고친 것은 이 일을 한 것이 아니다."""
        if not (m := re.match(r'\[((\d+/\d+(?:#[\d.]+)?)(?::(\d+)(?:,(\d+))?)?)\]', said)):
            return said
        by_hand = [r for r in self.fixes if r.get('순번') and not r.get('따라') and r.get('작업') != '메모']
        if m[3] is None:          # 문단이나 표 전체를 짚은 말
            mine = [r for r in by_hand if re.match(re.escape(m[2])+r'(?![\d.])', str(r.get('위치') or ''))]
        else:
            (_, tbl, tc), row, seen = resolve(self.book, m[1]), int(m[3]), self.seen.get(m[2])
            near = [seen.grid[k] for k in seen.rows[row] if m[4] is None or int(m[4]) in seen.names and (k[1] in seen.names or seen.said[k] in self.homes or re.search('부서|담당|주관', seen.heading(k[1])))] if seen else []
            put = re.search("아래에|넣으세요|'행 넣기'", said)          # 새 줄을 넣으라는 말이면 거기에 넣은 줄만 센다
            mine = [r for r in by_hand if (at := self.reach.get(id(r))) is not None and (r['작업'] == '행 넣기' if put else r['작업'] != '행 넣기') and (at == (tbl, row) or not put and any(at is q for q in (tc, *near)))]
        what = '이미 이 자리를 고칩니다. 맞게 고친 것이면' if '#' not in m[2] or m[3] else '이 표를 고칩니다. 이것까지 고친 것이면'
        return said+(f" (고침 {', '.join(str(r['순번']) for r in mine[:4])}이(가) {what} 끝난 것입니다.)" if mine else '')


def tried(table, path, rows=()):
    """고침을 모두 넣어 본 (문서, 기록, 넣지 못한 고침들)"""
    trial, book = copy.deepcopy({**table, '고침': [*table['고침'], *rows]}), Book(path)
    _, failed, record = apply.apply(book, trial, True)
    ids = {id(r): n for n, r in enumerate(trial['고침'])}
    return book, record, [(ids.get(id(r)), why) for r, why in failed]


def orders(table, path):
    """고침을 모두 넣어 본 문서에서 (부서마다 사업이 놓인 차례 {부서: [사업]}, 이름을 고친 사업 {id: 새 이름})"""
    book, record, failed = tried(table, path)
    if failed:
        raise Problem(f'넣어 볼 수 없는 고침이 {len(failed)}건 있습니다. 판정 파일에서 고쳐 다시 합친 뒤 부르세요.'+''.join(
            f"\n  고침 {r.get('순번') or n+1} ({r.get('판정파일', '')} {r.get('작업')} {r.get('위치', '')}): {why.strip()[:200]}" for n, why in failed[:10] if n is not None for r in [table['고침'][n]]))
    seat = {}
    for x in record['사업']:
        at = [(s, i) for s, lo, hi in spans(x['범위']) for i in range(lo, hi) if not blank(book.tops(s)[i])]          # 빈 줄만 남은 사업은 없어진 것이다
        if at:
            seat[key_of(x)] = at[0], x['부서'], x.get('새이름')
    out, names = defaultdict(list), {}
    for x in sorted((x for x in table['사업'] if key_of(x) in seat), key=lambda x: seat[key_of(x)][0]):
        out[seat[key_of(x)][1]].append(x)
        if seat[key_of(x)][2]:
            names[id(x)] = seat[key_of(x)][2]
    return out, names


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('table', type=Path)
    ap.add_argument('book')
    ap.add_argument('out', type=Path)
    a = ap.parse_args(argv)
    out, table = tool_part(a.out, 'follow.py'), load_table(a.table)
    table['고침'] = [r for r in table['고침'] if r.get('판정파일') != a.out.name]
    work = Follow(table, Book(a.book), *orders(table, a.book))
    if not (work.moved or work.parted or work.born):
        if not out.exists():
            raise Problem('옮기거나 합치거나 새로 넣은 사업이 없습니다. 판정 파일을 table.py --merge로 먼저 합치세요.')
        save_part(out, 'follow.py', [])          # 옮기기로 한 것을 모두 거두었다. 전에 적은 것을 남기면 옮기지 않은 사업의 부서가 바뀐다
        print(f'옮기거나 합치거나 새로 넣은 사업이 이제 없어 {out.name}을(를) 비웠습니다. table.py --merge로 다시 합치세요.')
        return
    rows, left = work.run()
    while failed := tried(table, a.book, rows)[2]:          # 스스로 적은 것이 들어가지 않으면 빼고 알린다
        bad = {n-len(table['고침']): why for n, why in failed if n is not None and n >= len(table['고침'])}
        if not bad:
            raise Problem(f'함께 넣어 볼 수 없는 고침이 {len(failed)}건 있습니다. {failed[0][1]}')
        left += [f"[{rows[n]['위치']}] '{rows[n]['바꿀'][:40]}'을(를) 적지 못했습니다. {why.strip()}" for n, why in bad.items()]
        rows = [r for n, r in enumerate(rows) if n not in bad]
    if rows or out.exists():
        save_part(out, 'follow.py', rows)
    kinds = {'칸': '칸 고치기', '바꾸기': '번호 고치기', '행 지우기': '목록에서 빼기', '행 넣기': '목록에 넣기'}
    count = {k: sum(r['작업'] == k for r in rows) for k in kinds}
    print(f"옮기거나 합치거나 새로 넣은 사업 {len(work.moved)+len(work.parted)+len(work.born)}개를 따라 고칠 곳 {len(rows)}건"
          + (f" ({', '.join(f'{kinds[k]} {n}' for k, n in count.items() if n)})을 {out.name}에 적었습니다. 읽어 보고 table.py --merge로 합치세요." if rows else '. 적을 것이 없습니다.'))
    for r in rows:
        said = str(r['바꿀']).replace('\n', '↵')
        print(f"  [{r['위치']}] {r['작업']} {str(r['지금'])[:30]!r} → {said[:60]!r}" if r['작업'] != '행 지우기' else f"  [{r['위치']}] 행 지우기 ({r['따라']})")
    if left:
        print(f'직접 볼 곳 {len(left)}건\n'+'\n'.join('  '+s for s in left))


if __name__ == '__main__':
    cli(main)
