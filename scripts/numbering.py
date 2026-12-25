"""문단에 저절로 붙는 번호. 번호는 글에 들어 있지 않고 한글이 문서 차례대로 세어 보여 주므로, 글을 옮기거나 베끼면 원래 있던 곳의 번호를 이어 '1), 4), 2)'가 된다.
apply.py가 새 자리에 맞게 잇는다. 글로 적은 번호는 고치지 않고, 겹치거나 건너뛰게 된 곳을 table.py가 알린다."""
import copy
import re

from hwpx import H, P, blank, own_text

SYLLABLES = '가나다라마바사아자차카타파하거너더러머버서어저처커터퍼허'


def written(kind, n):
    """n번째 번호의 글. 모르는 꼴은 숫자로 적는다."""
    if kind == 'HANGUL_SYLLABLE':
        return SYLLABLES[(n-1) % len(SYLLABLES)]
    if kind in ('LATIN_SMALL', 'LATIN_CAPITAL'):
        return chr((97 if kind == 'LATIN_SMALL' else 65)+(n-1) % 26)
    if kind in ('ROMAN_SMALL', 'ROMAN_CAPITAL'):
        out = ''
        for size, mark in ((100, 'C'), (90, 'XC'), (50, 'L'), (40, 'XL'), (10, 'X'), (9, 'IX'), (5, 'V'), (4, 'IV'), (1, 'I')):
            out += mark*(n//size)
            n %= size
        return out if kind == 'ROMAN_CAPITAL' else out.lower()
    first, most = {'CIRCLED_DIGIT': (0x2460, 20), 'CIRCLED_HANGUL_SYLLABLE': (0x326E, 14)}.get(kind, (0, 0))
    return chr(first+n-1) if n <= most else str(n)


class Numbering:
    """header.xml의 번호 목록과, 그것을 쓰는 문단 모양."""

    def __init__(self, head):
        self.shapes, self.lists = head.find('.//'+H+'paraProperties'), head.find('.//'+H+'numberings')
        self.levels = {x.get('id'): {h.get('level'): h for h in x.iter(H+'paraHead')} for x in self.lists if x.get('id')} if self.lists is not None else {}
        self.made = {}          # (문단 모양, 목록, 수준) -> 새로 만든 문단 모양

    def of(self, p):
        """문단의 (번호 목록, 수준, 번호의 꼴). 저절로 붙는 번호가 없으면 None."""
        mark = self.shapes[int(p.get('paraPrIDRef') or 0)].find(H+'heading')
        if mark is None or mark.get('type') != 'NUMBER' or mark.get('idRef') not in self.levels:
            return None
        level = int(mark.get('level') or 0)
        look = self.levels[mark.get('idRef')].get(str(level+1))
        return mark.get('idRef'), level, (look.get('numFormat'), re.sub(r'\^\d+', '^', look.text or '')) if look is not None else None

    def give(self, p, ref, level):
        """문단이 목록 ref의 level 번호를 쓰게 한다."""
        key = p.get('paraPrIDRef') or '0', ref, level
        if key not in self.made:
            shape = copy.deepcopy(self.shapes[int(key[0])])
            self.made[key] = str(len(self.shapes))          # 한글은 번호를 목록 위치로 읽으므로 맨 끝에 붙인다
            shape.set('id', self.made[key])
            shape.find(H+'heading').set('idRef', ref)
            shape.find(H+'heading').set('level', str(level))
            self.shapes.append(shape)
            self.shapes.set('itemCnt', str(len(self.shapes)))
        p.set('paraPrIDRef', self.made[key])

    def afresh(self, ref):
        """목록 ref와 꼴이 같고 처음부터 세는 새 목록."""
        twin = copy.deepcopy(next(x for x in self.lists if x.get('id') == ref))
        new = str(max(int(x.get('id')) for x in self.lists if x.get('id'))+1)
        twin.set('id', new)
        self.lists.append(twin)
        self.lists.set('itemCnt', str(len(self.lists)))
        self.levels[new] = {h.get('level'): h for h in twin.iter(H+'paraHead')}
        return new


def counted(book, number=None):
    """저절로 번호가 붙는 문단마다 (번호 목록, 수준, 한글이 보여 주는 번호)."""
    number, counts, out = number or Numbering(book.head), {}, {}
    for sec in sorted(book.sections):
        for p in book.sections[sec].iter(P+'p'):
            if not (mine := number.of(p)):
                continue
            ref, level, _ = mine
            looks, seen = number.levels[ref], counts.setdefault(ref, {})
            for k in [k for k in seen if k > level]:
                del seen[k]
            look = looks.get(str(level+1))
            seen[level] = seen.get(level, int(look.get('start') or 1)-1 if look is not None else 0)+1
            shown = re.sub(r'\^(\d+)', lambda m: written(looks[m[1]].get('numFormat') if m[1] in looks else '', seen.get(int(m[1])-1, 1)), (look.text or '') if look is not None else '')
            out[p] = ref, level, shown
    return out


TYPED = [(r'[□■◎▣◆\[<]', -1), (r'[ⅠⅡⅢⅣⅤ]{1,2}\.', 0), (r'\d{1,2}\.', 1), (r'[가-하]\.', 2), (r'[○●◇]', 2.5), (r'\d{1,2}\)', 3), (r'[가-하]\)', 4)]
RANKS = {('ROMAN_CAPITAL', '^.'): 0, ('DIGIT', '^.'): 1, ('HANGUL_SYLLABLE', '^.'): 2, ('DIGIT', '^)'): 3, ('HANGUL_SYLLABLE', '^)'): 4}


def heading(p):
    """손으로 번호나 네모를 적은 짧은 줄의 급. 작을수록 큰 제목이고, 그런 줄이 아니면 99. 그 급이거나 그보다 아래인 번호는 처음부터 센다."""
    s = own_text(p).lstrip()
    return next((rank for look, rank in TYPED if re.match(look, s)), 99) if len(s) <= 30 else 99


def rank(look):
    return RANKS.get(look, 50)


def dress(p):
    """번호 없는 줄의 생김새. 소제목인지 견줄 때 쓴다."""
    inside = next((n.tag for n in p.iterfind(P+'run/*') if n.tag not in (P+'t', P+'ctrl', P+'secPr')), '')
    return inside, None if inside else p.get('paraPrIDRef'), next((r.get('charPrIDRef') for r in p.iter(P+'run') if any((t.text or '').strip() for t in r.findall(P+'t'))), None)


def renumber(head, nodes, before=(), after=(), home=None, written=False):
    """새 자리에 놓을 nodes의 번호를 그 자리에 맞춘다. 앞뒤 글과 같은 꼴의 번호면 이어 세고, 아니면 처음부터 센다.
    before와 after는 그 자리의 앞과 뒤에서 가까운 차례로 늘어놓은 문단. home은 {번호 목록: 그 목록을 쓰는 문단들}로, 목록을 통째로 옮겨 온 번호는 그대로 둔다.
    written이면 줄마다 본보기를 골라 새로 쓴 글이다. 본보기의 목록이 저마다 달라도 꼴이 같은 번호는 한 줄로 잇는다."""
    number = Numbering(head)
    if not number.levels:
        return
    open_, lowest, most = {}, 99, 99          # 수준 -> (이어 셀 목록, 꼴, 어느 목록에서 온 것인가)
    for p in before:
        if mine := number.of(p):
            if mine[1] < lowest and rank(mine[2]) < most:
                lowest = mine[1]
                open_[lowest] = mine[0], mine[2], None
        else:
            most = min(most, heading(p))
    coming = []                 # 제목 바로 뒤에 넣었으면 그 아래에 있던 번호의 앞에 선다
    most = 99
    for p in after:
        if mine := number.of(p):
            if (not coming or mine[1] < coming[-1][1]) and rank(mine[2]) < most:
                coming.append(mine)
        else:
            most = min(most, heading(p))
    place(number, [n for n in nodes], open_, coming, home, set(nodes) | {q for n in nodes for q in n.iter(P+'p')}, set(), written)


def place(number, nodes, open_, coming, home, mine_, torn, written=False):
    """torn은 일부를 다른 목록에 이은 목록들. 남은 번호가 끊기므로 그대로 두지 않는다."""
    here, above, leads = set(), None, {}          # 이 칸(글)에서 연 수준, 바로 앞에 있는 번호 없는 줄의 생김새, 번호 한 줄이 시작할 때 그 앞에 있던 줄의 생김새
    for p in nodes:
        cells = {}              # 한 표의 칸들은 같은 목록이면 이어 센다
        for tc in (tc for tc in p.iter(P+'tc') if next(tc.iterancestors(P+'p'), None) is p):
            cells = place(number, tc.findall(P+'subList/'+P+'p'), cells, [], home, mine_, torn, written)
        if not (now := number.of(p)):
            if (typed := heading(p)) < 99:
                open_, coming = {k: v for k, v in open_.items() if rank(v[1]) < typed}, [c for c in coming if rank(c[2]) < typed]
            above = above if blank(p) else dress(p)
            continue
        ref, level, look = now
        near = next((k for k in sorted(open_, reverse=True) if open_[k][1] == look and (open_[k][2] in (None, ref) or written and k in here and not (above and leads.get(k) == above))), None)
        ahead = next((c for c in coming if c[2] == look), None)
        if near is not None:
            to, at = open_[near][0], near
        elif ahead:
            to, at = ahead[0], ahead[1]
        elif home is not None and ref not in torn and home.get(ref, set()) <= mine_:          # 이 목록의 글을 모두 옮겼다
            to, at = ref, level
        else:
            to, at = number.afresh(ref), level
        if (to, at) != (ref, level):
            number.give(p, to, at)
            torn.add(ref)
        open_ = {k: v for k, v in open_.items() if k < at} | {at: (to, look, ref if near is None and not ahead else open_[near][2] if near is not None else None)}
        coming = [c for c in coming if c[1] >= at] if ahead else []
        if near is None:            # 소제목 아래에서 새로 시작한 번호
            leads[at] = above
        here, above = {k for k in here if k < at} | {at}, None
    return open_


KO = '가나다라마바사아자차카타파하'          # '예)', '끝.', '(월)'은 번호가 아니다
DATE = (r'\s*\d{1,2}\s*(?:\.(?!\d)|[(（]|[~∼～–-]\s*\d{1,2}\s*\.|일(?!장|\s*(?:간|동안|차|째|씩|마다|정도|이상|이내|\d)))'
        r'|\s*[(（]\s*[월화수목금토일]\s*[)）]')          # '3. 5.(금)', '3. 2~3. 6.'의 3은 달이다. '2. 4~5월 운영', '2. 3일간 운영', '2. 3.1절'의 2는 번호다
HAND = [re.compile(s) for s in (rf'(\d{{1,2}})\.(?![\d.]|{DATE})', rf'([{KO}])\.', r'(\d{1,2})\)', rf'([{KO}])\)', r'\((\d{1,2})\)', rf'\(([{KO}])\)', r'([①-⑳])', r'([㉮-㉻])')]          # 큰 것부터


def value(c):
    """'3', '다', '③', '㉰'의 차례"""
    return int(c) if c.isdecimal() else SYLLABLES.index(c)+1 if c in SYLLABLES else ord(c)-(0x245F if '①' <= c <= '⑳' else 0x326D)


def typed(book):
    """번호를 글로 적은 줄의 토막들. [[(문단, 적힌 번호, 수, 그 줄의 끝 번호)]]. 번호가 1이나 '가'로 돌아가거나 더 큰 제목이 나오면 새 토막이다. 칸마다 따로 센다.
    한 줄에 '1. … 2. …'처럼 여럿을 적었으면 끝 번호가 첫 번호와 다르다."""
    number, out = Numbering(book.head), []

    def walk(paras):
        runs = {}           # 급 -> 토막
        for p in paras:
            for tc in (tc for tc in p.iter(P+'tc') if next(tc.iterancestors(P+'p'), None) is p):
                walk(tc.findall(P+'subList/'+P+'p'))
            s, mine = own_text(p).lstrip(), number.of(p)
            deep, m = next(((k, m) for k, look in enumerate(HAND) if (m := look.match(s))), (None, None))
            if m is None or mine:           # 저절로 붙는 번호나 네모, 새 표는 그 아래 급을 처음부터 세게 한다
                big = {1: 0, 2: 1, 3: 2, 4: 3}.get(rank(mine[2])) if mine else -1 if re.match(r'[□■◎▣◆\[<Ⅰ-Ⅻ]', s) else None
                if big is not None:
                    runs = {k: v for k, v in runs.items() if k < big}
                continue
            n = last = value(m[1])
            for other in HAND[deep].finditer(s, m.end()):
                last += s[other.start()-1].isspace() and value(other[1]) == last+1
            runs = {k: v for k, v in runs.items() if k <= deep}
            if n == 1 or deep not in runs:
                out.append(runs.setdefault(deep, []) if deep not in runs else [])
                runs[deep] = out[-1]
            runs[deep].append((p, m[0], n, last))

    for sec in sorted(book.sections):
        walk(book.tops(sec))
    return out


def skipped_numbers(book):
    """토막에서 앞 번호에 이어지지 않는 줄. {문단: (토막, 토막에서의 차례)}"""
    return {run[k][0]: (run, k) for run in typed(book) for k in range(1, len(run)) if run[k][2] != run[k-1][3]+1}


def next_mark(mark, n):
    """'3)'과 같은 꼴로 적은 n번째 번호"""
    c = next(m[1] for look in HAND if (m := look.match(mark)))
    return mark.replace(c, str(n) if c.isdecimal() else SYLLABLES[(n-1) % len(SYLLABLES)] if c in SYLLABLES else chr((0x245F if '①' <= c <= '⑳' else 0x326D)+n), 1)


def restarted(book):
    """저절로 붙는 번호의 목록이 갈려 앞줄과 같은 번호로 다시 시작한 줄('가. 목적' 다음에 '가. 방침'). [(문단, 번호, 앞 글)]"""
    number, out = Numbering(book.head), []
    count = counted(book, number)

    def walk(paras):
        seen = {}           # 번호의 꼴 -> (목록, 번호, 글)
        for p in paras:
            cells, words = [tc for tc in p.iter(P+'tc') if next(tc.iterancestors(P+'p'), None) is p], own_text(p).strip()
            for tc in cells:
                walk(tc.findall(P+'subList/'+P+'p'))
            if p in count and words:
                (ref, _, shown), look = count[p], number.of(p)[2]
                if look in seen and seen[look][0] != ref and seen[look][1] == shown:
                    out.append((p, shown, seen[look][2]))
                seen = {k: v for k, v in seen.items() if rank(k) <= rank(look)} | {look: (ref, shown, words)}
            elif 0 < len(cells) <= 5:           # 제목 상자
                seen = {}
            elif words and (big := heading(p)) < 99:
                seen = {k: v for k, v in seen.items() if rank(k) < big}

    for sec in sorted(book.sections):
        walk(book.tops(sec))
    return out
