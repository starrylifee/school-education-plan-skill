"""쪽에 글이 놓인 자리를 읽고, 고침을 넣었을 때 어느 사업이 제 쪽을 넘칠지 한글 없이 어림한다. outline.py, table.py, hwp.py가 함께 쓰고, 직접 실행하지 않는다.

한글이 저장해 둔 줄 정보(줄마다의 위치와 너비)를 자로 삼는다. 글이 바뀐 문단은 늘어난 글자 너비만큼 줄을 더하거나 뺀다.
"""
from collections import Counter, defaultdict
import copy
import math
import re

from hwpx import H, P, between, blank, cells_of, char_heights, joined, outer_tables, own_text, respace, room_in, skipped, spans, text, text_width

LOOSE = .7          # hwp.py fit이 줄일 수 있는 빈 줄 높이의 비율


def lines_of(p):
    """(글에서 시작하는 자리, 쪽 안의 세로 위치, 줄 높이, 줄 사이, 줄 너비)의 목록"""
    return [tuple(int(s.get(k) or 0) for k in ('textpos', 'vertpos', 'vertsize', 'spacing', 'horzsize')) for s in p.iterfind(P+'linesegarray/'+P+'lineseg')]


def page_height(root):
    """그 구역의 한 쪽에 글이 들어가는 높이. 가로 쪽은 너비와 높이가 바뀌어 적혀 있을 수 있어 짧은 쪽을 높이로 본다. 글이 그보다 아래까지 놓여 있으면 글을 믿는다."""
    page, size = next(root.iter(P+'pagePr'), None), 65000
    if page is not None:
        high, edge = int(page.get('height')), page.find(P+'margin')
        size = (min(high, int(page.get('width'))) if page.get('landscape') == 'NARROWLY' else high)-sum(int(edge.get(k) or 0) for k in ('top', 'bottom', 'header', 'footer'))
    return max([size, *(top+tall for p in root.findall(P+'p') for _, top, tall, *_ in lines_of(p) if top)])


def tall_of(tbl, left=None):
    """표의 높이. 한글은 표가 여러 쪽으로 갈라지면 표의 높이에 첫 쪽에 놓인 몫만 적어 저장하므로, 행 높이를 더한 것이 한 줄 넘게 크면 그것을 믿는다.
    left는 적힌 높이대로일 때 표 아래에 남는 자리다. 다음 행이 들어갈 자리가 없었으면 한 줄이 안 되는 차이도 갈라진 것이다."""
    need, wide = defaultdict(int), []
    for (r, _), tc in cells_of(tbl).items():
        n, high = int(tc.find(P+'cellSpan').get('rowSpan')), int(tc.find(P+'cellSz').get('height'))
        if n == 1:
            need[r] = max(need[r], high)
        else:
            wide.append((n, r, high))
    for n, r, high in sorted(wide):
        need[r+n-1] += max(0, high-sum(need[k] for k in range(r, r+n)))
    size = tbl.find(P+'sz')
    said, rows = int(size.get('height')) if size is not None else 0, sum(need.values())
    total = more = 0
    for r in sorted(need):
        total += need[r]
        if total > said+60:
            more = need[r]          # 적힌 높이에 들지 못한 첫 행
            break
    return rows if rows-said > 1500 or left is not None and rows-said > 250 and 0 <= left < more else said


def pushing(p, full=None):
    """문단에 놓여 본문을 아래로 미는 개체('자리 차지' 표와 상자)의 높이. 문단보다 아래로 내려 놓았으면 그만큼 더한다. 본문과 나란히 놓였거나 종이에 자리를 잡은 것은 세지 않는다.
    '다. 세부실천계획'처럼 글이 함께 든 문단이면, 표가 글 아래에 놓인 것만 마지막 글줄의 윗변부터 표 끝까지로 센다. full은 한 쪽의 높이로, 주면 조금 갈라진 표까지 알아본다."""
    high, below, words, own = 0, [], False, lines_of(p) if full else []
    for o in p.iterfind(P+'run/*'):
        pos, size, edge = (o.find(P+t) for t in ('pos', 'sz', 'outMargin'))
        if pos is not None and size is not None and pos.get('treatAsChar') == '0':
            if o.get('textWrap', 'TOP_AND_BOTTOM') == 'TOP_AND_BOTTOM' and pos.get('vertRelTo', 'PARA') == 'PARA':
                around, down = int(edge.get('top') or 0)+int(edge.get('bottom') or 0) if edge is not None else 0, int(pos.get('vertOffset') or 0)
                below.append(down if down < 2**31 else down-2**32)          # 음수도 부호 없는 수로 적혀 있다
                left = full-own[-1][1]-max(below[-1], 0)-int(size.get('height'))-around if own else None
                high += (tall_of(o, left) if o.tag == P+'tbl' else int(size.get('height')))+around
        elif o.tag == P+'t' and ''.join(o.itertext()).strip():
            words = True
    if not words:
        return high+max(0, min(below, default=0))
    lines = lines_of(p)
    down = below[0]-(lines[-1][1]-lines[0][1]) if len(below) == 1 and lines else 0
    return high+down if lines and down > lines[-1][2]/2 else 0


def placed(root):
    """(한 쪽에 글이 들어가는 높이, 문단마다 줄의 [(쪽 안의 위치, 높이, 줄 사이)]).
    '글자처럼 취급'하지 않는 표가 든 문단에는 표 윗변의 한 줄만 적혀 있다. 표 높이를 더하고, 다음 쪽으로 넘어간 몫은 그 쪽 맨 위의 줄로 적는다.
    표에 밀려 그 줄이 표 아래에 놓이기도 한다. 앞 문단의 끝과 그 줄 사이가 표만큼 떨어져 있으면 표는 그 사이에 있다."""
    tops, full = root.findall(P+'p'), page_height(root)
    out = [[line[1:4] for line in lines_of(p)] for p in tops]
    for n, p in enumerate(tops):
        if not out[n] or not (high := pushing(p, full)):
            continue
        before = 0 if p.get('pageBreak') == '1' or not n or not out[n-1] else sum(out[n-1][-1])
        top = out[n][-1][0]
        if len(out[n]) == 1 and .95*high <= top-before <= 1.05*high+1800:
            out[n].insert(0, (before, top-before, 0))
            continue
        rest = high-(full-before)-top           # 앞쪽에 놓인 몫과 이 줄 위에 놓인 몫을 뺀, 사이의 쪽들에 놓인 몫
        if len(out[n]) == 1 and 300 < top < before and abs(rest-full*(between_ := max(0, round(rest/full)))) < .35*min(high, full):
            out[n][:0] = [(before, full-before, 0), *[(0, full, 0)]*between_, (0, top, 0)]
            continue
        (top, _, gap), after = out[n].pop(), None
        if n+1 < len(tops) and out[n+1] and tops[n+1].get('pageBreak') != '1':      # 이어지는 글이 놓인 자리가 표 높이보다 정확하다
            after = out[n+1][0][0]
            after = after if after > 300 else 0
        spill = (top+high)%full if top+high > full+300 else None          # 갈라졌다면 마지막 쪽에 놓일 몫
        if after is not None and after > top and (spill is None or abs(after-gap-spill) > max(2500, .1*high)):
            high = max(after-top-gap, 0)
        else:
            while top+high > full+(1500 if after == 0 else 300) or after and top:      # 0이면 표가 앞쪽에서 끝났고, 0보다 크면 표의 나머지가 그 위에 있다
                out[n].append((top, full-top, 0))
                top, high = 0, max(top+high-full, 0)
            high = max(after-gap, 0) if after else high
        out[n].append((top, high, gap))
    return full, out


def sheets(lines):
    """[(문단 차례, 위치, 높이, 줄 사이)]를 쪽마다 나눈다. 위치가 되돌아가거나 0이면 새 쪽의 첫 줄이다."""
    out = []
    for line in lines:
        if not out or not line[1] or line[1] < out[-1][-1][1]:
            out.append([])
        out[-1].append(line)
    return out


def covers(book, depts, programs, laid=True):
    """부서 표지만 있는 쪽을 사업처럼 적는다. [{'번호': '○○부 표지', '이름': '', '범위': …}]. 표지의 표에 사업이 늘면 표지만 한 쪽을 넘치기도 한다.
    첫 사업이나 그 위의 묶음 제목이 새 쪽에서 시작하지 않는 부서는 뺀다. 표지와 첫 사업 사이에 구역이 바뀌기도 한다.
    laid가 거짓이면 반영한 뒤의 문서다. 줄 정보는 고치기 전 자리라 믿을 수 없고, 쪽 맨 위의 제목에는 쪽 나눔이 걸려 있다."""
    starts, heads, out = sorted(spans(x['범위'])[0][:2] for x in programs if x.get('범위')), {}, []

    def opens(sec, i):      # 새 쪽을 시작하는 문단인가
        if sec not in heads:
            tops = book.tops(sec)
            top = {k for k, p in enumerate(tops) if (v := lines_of(p)) and not v[0][1]}
            heads[sec] = {0} | {k for k, p in enumerate(tops) if p.get('pageBreak') == '1'} | (top if laid and len(top) < len(tops)/2 else set())          # 배치가 계산되지 않은 문서는 모두 쪽 맨 위라고 적혀 있다
        return i in heads[sec]

    for d in (d for d in depts if d.get('범위')):
        mine = spans(d['범위'])
        sec, lo, _ = mine[0]
        s, first = next((at for at in starts if any(at[0] == k and a <= at[1] < b for k, a, b in mine)), (sec, lo))          # 첫 문단이 곧 사업 제목인 부서에는 표지가 없다
        end = next((i for i in range(first, max(lo if s == sec else -1, first-4), -1) if opens(s, i)), None)
        if end and s != sec and not any(text_width(q, {}) or next(q.iter(P+'tbl', P+'pic', P+'drawText'), None) is not None for q in book.tops(s)[:end]):
            end = 0             # 구역의 첫 문단이 빈 줄일 뿐이면 표지는 앞 구역에서 끝난다
        if end is not None:
            out.append({'번호': f"{d['이름']} 표지", '이름': '', '범위': joined(between(book, (sec, lo), (s, end)))})
    return out


class Ruler:
    def __init__(self, book):
        self.sizes, self.seen, self.filled, self.known = char_heights(book.head), {}, set(), set()
        self.words, self.boxes = {}, defaultdict(list)          # 표 칸과 글상자에 든 문단 -> 고치기 전의 글, 칸이나 글상자의 글자리 -> 고치기 전의 문단들
        self.fixed = {q.get('id') for q in book.head.iter(H+'paraPr') if any(gap.get('type') in ('FIXED', 'AT_LEAST') for gap in q.iter(H+'lineSpacing'))}
        wide, high = defaultdict(Counter), defaultdict(Counter)
        for root in book.sections.values():
            for p in root.iter(P+'p'):
                self.known.add(p)
                lines = lines_of(p)
                if lines:
                    self.seen[p] = lines, text_width(p, self.sizes)
                    if p.getparent() is not root:
                        self.words[p] = own_text(p)
                        self.boxes[p.getparent()].append(p)
                    if not blank(p) and lines[0][4] > 1000:       # 너비가 0으로 적힌 줄이 있다. 그것을 자로 삼으면 빈 줄 하나가 수천 줄이 된다
                        wide[p.get('paraPrIDRef')][lines[0][4]] += 1
                        high[p.get('paraPrIDRef')][lines[0][2]+lines[0][3]] += 1
            tops = root.findall(P+'p')
            heads = [n for n, p in enumerate(tops) if p in self.seen and not self.seen[p][0][0][1]]
            if len(heads) < len(tops)/2:           # 배치가 계산되지 않은 문서는 모두 쪽 맨 위라고 적혀 있다
                self.filled |= {tops[n] for n in heads if n > 2 and not blank(tops[n]) and all(map(blank, tops[n-3:n]))}       # 빈 줄로 쪽을 채워 새 쪽에서 시작하게 한 글
        self.wide, self.high = ({k: c.most_common(1)[0][0] for k, c in d.items()} for d in (wide, high))
        self.tight = {tc: rate for root in book.sections.values() for tc in root.iter(P+'tc') if (rate := max((tightness(p, tc, self.sizes) for p in tc.findall(P+'subList/'+P+'p')), default=0)) > 1}          # 고치기 전부터 낱말이 쪼개져 있던 칸

    def height(self, p):
        """문단이 차지하는 높이. 표는 행마다 칸 높이와 글 높이 가운데 큰 쪽을 더한다."""
        if tables := outer_tables(p):
            return sum(max((max(int(tc.find(P+'cellSz').get('height')), sum(self.height(q) for q in tc.findall(P+'subList/'+P+'p'))+280)
                            for tc in tr.findall(P+'tc') if tc.find(P+'cellSpan').get('rowSpan') == '1'), default=0)
                       for t in tables for tr in t.findall(P+'tr'))
        if now := lines_of(p):
            return len(now)*(now[0][2]+now[0][3])
        width = text_width(p, self.sizes)
        if p in self.seen:
            lines, old = self.seen[p]
            room, count = max(lines[0][4], 1), len(lines)
            # 마지막 줄에 남은 자리는 옛 글의 너비로 안다. 줄마다 너비를 다 채우지는 못하므로 자투리를 본다.
            last = max(0, old-(count-1)*room*.98)
            count = max(1, count+math.ceil((last+width-old)/room)-1)
            return count*(lines[0][2]+lines[0][3])
        kind = p.get('paraPrIDRef')
        return max(1, math.ceil(width/max(self.wide.get(kind, 42000), 1)))*self.high.get(kind, 1760)

    def programs(self, book, rows):
        """사업마다 (새 쪽에서 시작하나, 토막들). 토막은 사업에서 저마다 새 쪽에서 시작하는 부분이고, (같은 쪽을 함께 쓰는 묶음, 차지하는 높이,
        그 묶음의 마지막 쪽에 남은 자리, 거기서 줄일 수 있는 빈 줄, 한 줄 높이)다. 남은 자리를 알 수 없으면 None이다."""
        owner, leads, above, usual, out = {}, {}, {}, {}, {}
        for x in (x for x in rows if x.get('범위')):
            nodes, k = [p for s, lo, hi in spans(x['범위']) for p in book.tops(s)[lo:hi]], x['번호'] or x['이름']
            often = Counter(v[0][2]+v[0][3] for p in nodes if (v := lines_of(p)) and not blank(p)).most_common(1)
            usual[k], leads[nodes[0]], out[k] = often[0][0] if often else 1760, k, [False, []]
            owner.update(dict.fromkeys(nodes, k))
        for s in sorted(book.sections):
            tops, (full, spots) = book.tops(s), placed(book.sections[s])

            def turned(i):
                return not i or tops[i].get('pageBreak') == '1' or bool(spots[i]) and not spots[i][0][0]

            opens = {0: True, len(tops): True}          # 새 쪽이 시작하는 자리. 빈 줄로 채워 새 쪽이 된 자리는 거짓이다
            for i, p in enumerate(tops):
                if p in self.filled or p.get('pageBreak') == '1':
                    opens[i] = p.get('pageBreak') == '1'
                if p in leads:
                    top = i
                    while not turned(top) and tops[top-1] not in owner:         # 바로 앞의 묶음 제목이나 부서 표지가 쪽 맨 위에 있어도 새 쪽이다
                        top -= 1
                    if turned(top):
                        out[leads[p]][0] = opens[top] = True
                        above.update(dict.fromkeys(tops[top:i], leads[p]))          # 묶음 제목이 두 줄이 되면 그 아래 사업이 밀린다
            for a, b in zip(sorted(opens), sorted(opens)[1:]):
                kept = b if not opens[b] else max((i+1 for i in range(a, b) if not blank(tops[i])), default=a)          # 쪽 나눔 앞의 빈 줄은 apply.py가 뺀다
                mine, last = tops[a:kept], next((owner.get(p) for p in reversed(tops[a:kept]) if not blank(p)), None)
                empty = [p for p in mine if last and owner.get(p) == last and blank(p) and p.get('pageBreak') != '1']
                loose = LOOSE*sum(self.height(p) for p in empty if p.get('paraPrIDRef') not in self.fixed)       # 줄 간격이 고정 값이면 빈 줄을 낮출 수 없다
                room, loose = self.space(mine, spots[a:kept], full, loose, usual.get(last, 1760))
                for k in dict.fromkeys(owner[p] for p in mine if p in owner and not blank(p)):
                    out[k][1].append(((s, a), sum(self.height(p) for p in mine if k in (owner.get(p), above.get(p))), room, loose, max(usual[k], 1)))
        return {k: v for k, v in out.items() if v[1]}

    def space(self, nodes, spots, full, loose, line):
        """이어지는 글의 (마지막 쪽에 남은 자리, 거기서 줄일 수 있는 빈 줄)"""
        below = 0
        for p, lines in zip(reversed(nodes), reversed(spots), strict=True):
            if lines:
                break
            below += self.height(p)             # 줄 정보가 없는 끝 문단은 높이를 더해 자리를 어림한다
        else:
            return None, 0
        top, tall, gap = lines[-1]
        room, pages = max(0, full-top-tall-below-(gap if below else 0)), sheets([(n, *line) for n, lines in enumerate(spots) for line in lines])
        before = pages[:-1]
        loose = max(0, loose-line*len(before))          # 쪽이 바뀔 때마다 한 줄쯤은 자리가 남는다
        # 앞쪽의 표가 밀리면 그 아래 글까지 내려온다. 마지막 쪽에 그만한 자리가 없으면 표가 밀리기 전까지만 넣을 수 있다. 이미 다음 쪽으로 갈라진 표는 한 행씩 내려가므로 밀리지 않는다
        fixed = [max(0, full-top-tall)-loose for page, following in zip(pages, pages[1:]) for n, top, tall, _ in page if tall > 3000 and n != following[0][0] and page[-1][1]+page[-1][2]-top > room+loose]
        return min([room, *fixed]), loose


def rooms(book, rows):
    """쪽을 넘기지 않고 더 넣을 수 있는 줄이 열다섯이 안 되는 사업마다 그 줄 수. 빈 줄을 낮춰 당길 수 있는 몫까지 센다.
    한 쪽을 나눠 쓰는 사업은 그 쪽에 남은 자리, 쪽이 여럿인 사업은 가장 빠듯한 쪽을 말한다. 사업이 새 쪽에서 시작하지 않는 계획서면 {}."""
    found = Ruler(book).programs(book, rows)
    if sum(top for top, _ in found.values()) < .6*len(found):
        return {}
    left = {k: [None if room is None else int((room+loose)//line) for *_, room, loose, line in parts] for k, (_, parts) in found.items()}
    return {k: min(n) for k, n in left.items() if None not in n and min(n) < 15}


def spill(was, now):
    """제 쪽을 넘칠 듯한 사업마다 줄여야 할 줄 수. 빈 줄을 낮춰 당길 수 있는 것은 뺀다.
    한 쪽을 함께 쓰는 사업들은 늘어난 높이를 더해서 보고, 많이 늘어난 사업부터 늘어난 만큼까지 나눠 적는다."""
    pages, out = defaultdict(list), Counter()
    for k, (_, parts) in was.items():
        new = now[k][1] if k in now else [(0, 0)]*len(parts)
        for (page, high, room, loose, line), (_, high_now, *_) in zip(parts, new) if len(new) == len(parts) else ():       # 쪽 나눔을 지웠으면 짝을 알 수 없다
            pages[page].append((high_now-high, k, room, loose, line))
    for rows in pages.values():
        grow, (*_, room, loose, line) = sum(r[0] for r in rows), rows[0]
        over = max(1, math.ceil((grow-room-loose)/line)) if room is not None and grow > max(300, room+loose) else 0
        for more, k, *_ in sorted(rows, key=lambda r: -r[0]):
            if more > 0 and over > 0:
                out[k] += (n := min(over, max(1, math.ceil(more/line))))
                over -= n
    return dict(out)


# ── 제목 상자 ──
THIN = .7           # 글자를 이보다 더 좁히면 읽기 어렵다


def inside(q, shapes):
    """칸이나 글상자에서 문단 q의 한 줄이 놓이는 너비"""
    box = next(q.iterancestors(P+'tc', P+'drawText'))
    if box.tag == P+'tc':
        size, edge = box.find(P+'cellSz').get('width'), box.find(P+'cellMargin') if box.get('hasMargin') == '1' else next(box.iterancestors(P+'tbl')).find(P+'inMargin')
    else:
        size, edge = box.get('lastWidth') or 0, box.find(P+'textMargin')
    margin = shapes[int(q.get('paraPrIDRef') or 0)].find('.//'+H+'margin')
    unit = 1 if margin is None or margin.getparent().tag.endswith('}case') else 2          # 옛 단위로 적은 여백은 두 배로 적혀 있다
    lost = {x.tag.split('}')[1]: int(x.get('value') or 0)//unit for x in margin} if margin is not None else {}
    return int(size)-sum(int(edge.get(k) or 0) for k in ('left', 'right') if edge is not None)-lost.get('left', 0)-lost.get('right', 0)-max(0, lost.get('intent', 0))


class Gauge:
    """글자 조각의 너비를 어림하는 자. 빈칸과 기호는 한글이 만든 PDF에서 잰 값이다. 한글 한 글자가 크기보다 좁은 글꼴이 있어, 문서에 있는 꽉 찬 줄로 글꼴마다 맞춘다."""

    def __init__(self, book):
        self.looks, self.full = book.head.find('.//'+H+'charProperties'), {}
        self.faces = {x.get('id'): x.get('face') or '' for x in next((g for g in book.head.iter(H+'fontface') if g.get('lang') == 'HANGUL'), ())}
        lines = defaultdict(list)
        for p in (p for root in book.sections.values() for p in root.iter(P+'p')):
            found, runs = lines_of(p), [r for r in p.findall(P+'run') if len(r)]
            if any(int(r.get('charPrIDRef') or 0) >= len(self.looks) for r in runs):          # 목록에 없는 글자 모양
                continue
            if len(found) < 2 or found[0][4] < 8000 or any(x.tag != P+'t' or len(x) for r in runs for x in r) or len({self.face(r) for r in runs}) != 1:
                continue
            wide = [(c, self.of(r, c)) for r in runs for c in said(r)]
            for a, b in zip(found, found[1:]):
                if a[4] < 8000:          # 너비가 0으로 적힌 줄이 있다. 그림 옆의 좁은 줄도 자로 삼지 않는다
                    continue
                some = wide[a[0]:b[0]]
                while some and some[-1][0] == ' ':
                    some.pop()
                lines[self.face(runs[0])] += [sum(w for _, w in some)/a[4]]*(len(some) > 11)
        self.full = {face: min(1.25, max(.95, sorted(rates)[len(rates)//2]/.975)) for face, rates in lines.items() if len(rates) > 11}          # 낱말째 넘어가므로 줄의 97.5%쯤이 찬다

    def look(self, run):
        return self.looks[int(run.get('charPrIDRef') or 0)]

    def face(self, run):
        font = self.look(run).find(H+'fontRef')
        return self.faces.get(font.get('hangul'), '') if font is not None else ''

    def blank(self, run):
        """빈칸 하나의 너비. '글꼴에 어울리는 빈칸'이면 글꼴의 것을 쓴다."""
        return int(self.look(run).get('height', '1000'))*(.3 if self.look(run).get('useFontSpace') == '1' else .5)

    def of(self, run, words):
        look, face = self.look(run), self.face(run)
        size, wide = int(look.get('height', '1000')), re.match('HY|휴먼', face)          # 이 글꼴들은 가운뎃점과 따옴표가 한글만큼 넓다
        ratio, gap = (int(x.get('hangul') or usual) if (x := look.find(H+k)) is not None else usual for k, usual in (('ratio', 100), ('spacing', 0)))
        return ratio*(100+gap)/1e4/self.full.get(face, 1)*sum(self.blank(run) if c == ' ' else size*(1 if ord(c) > 0x2e80 or wide and c in '·‘’“”' else .57 if c.isalnum() else .35) for c in words)


def said(run):
    return ''.join(''.join(t.itertext()) for t in run.findall(P+'t'))


def snug(book, ruler, colors, titles):
    """제목 상자의 글이 이번에 길어져 줄이 늘면 글자를 조금 좁혀 전과 같은 줄 수에 넣는다. THIN보다 좁혀야 하면 줄 수를 하나씩 늘려 본다. 표의 높이는 hwp.py fit이 늘린다. 글상자는 늘어나지 않아 넘친 줄이 보이지 않으므로 글자 크기까지 줄인다.
    빈칸으로 부서 이름을 밀어 둔 제목은 빈칸부터 맞춘다. titles는 제목이 든 맨 위 문단들이고, ruler는 고치기 전에 만든 자다. 새로 만든 제목은 한 줄에 넣는다."""
    shapes, gauge = book.head.find('.//'+H+'paraProperties'), None
    for p in (p for s in sorted(book.sections) for p in book.tops(s) if p in titles):
        tables = outer_tables(p)
        boxes = [tc for t in tables if len(t.findall(P+'tr')) <= (3 if len(tables) == 1 else 1) for tc in t.findall(P+'tr/'+P+'tc')] or [*p.iter(P+'drawText')]*(not tables)
        for box, q in ((box, q) for box in boxes for q in box.findall(P+'subList/'+P+'p')) if len(text(p)) <= 120 else ():
            runs = [r for r in q.findall(P+'run') if said(r)]
            if (not changed(q, ruler) or not runs or any(int(r.get('charPrIDRef') or 0) >= len(colors.props) for r in runs) or any(x.tag not in (P+'t', P+'ctrl') or x.tag == P+'t' and len(x) for r in q.findall(P+'run') for x in r)
                    or any((look := colors.props[int(r.get('charPrIDRef') or 0)].find(H+k)) is None or not look.get('hangul') for r in runs for k in ('ratio', 'spacing'))):
                continue            # 고치지 않은 글, 탭이나 그림으로 자리를 맞춘 글
            gauge = gauge or Gauge(book)
            now, was_ = q.getparent().findall(P+'p'), ruler.boxes.get(q.getparent(), ())
            before = q if q in ruler.words else was_[now.index(q)] if len(was_) == len(now) else None          # 칸의 글을 통째로 바꾸면 문단이 새것이다. 같은 차례에 있던 문단과 견준다
            main, old, (lines, _) = max(runs, key=lambda r: len(said(r))), ruler.words.get(before, ''), ruler.seen.get(before, ([], 0))
            more = gauge.of(main, own_text(q))-gauge.of(main, old)          # 이번에 늘어난 너비
            if q in ruler.words and (pad := next((r for r in runs if '   ' in said(r)), None)) is not None:
                respace(q, math.floor(-more/gauge.of(pad, ' ')))
                more = gauge.of(main, own_text(q))-gauge.of(main, old)
            tail = said(runs[-1])[len(said(runs[-1]).rstrip(' ')):]          # 끝의 빈칸은 줄을 늘리지 않는다
            wide, was = sum(gauge.of(r, said(r)) for r in runs)-gauge.of(runs[-1], tail), max(1, len(lines))
            room = lines[0][4] if lines and lines[0][4] > 1000 else inside(q, shapes)
            tall = math.inf
            if box.tag == P+'drawText':          # 함께 든 다른 문단이 차지한 높이는 뺀다
                tall = next((int(z.get('height')) for k in ('curSz', 'sz', 'orgSz') if (z := box.getparent().find(P+k)) is not None and int(z.get('height') or 0)), 0)-sum(ruler.height(o) for o in now if o is not q)
            for n in range(was, was+3) if room > 1000 and more > 0 else ():          # 길어지지 않았으면 그대로 들어간다
                if wide <= room*(.98+.9*(n-1)):
                    break
                rate = room*(.95+.9*(n-1))/wide
                if rate >= THIN or (n+1)*1.5*int(gauge.look(main).get('height', '1000')) > tall:          # 줄을 하나 더 놓을 자리가 없으면 여기서 맞춘다
                    for r in runs:
                        r.set('charPrIDRef', colors.narrowed(r.get('charPrIDRef') or '0', round(max(rate, THIN), 2), round(max(.6, min(1, rate/THIN)), 2)))
                    break


# ── 내어쓰기 ──
LEAD = re.compile(r'\s*(?:[-‐–―·․ㆍ•∙⋅▪■□○●◦◇◆▷▶※*☞→◾◼‣]|\(?\d{1,2}[.)]|\(?[가-하][.)]|[①-⑳])\s*|\s{4,}')          # 글머리나 번호와 그 뒤의 빈칸. 빈칸 서너 개만 띄운 것은 첫 줄 들여쓰기라 내어쓰지 않는다


def leading(p):
    """글머리의 종류. '3) '과 '4) '는 같은 종류다. 글머리로 시작하지 않으면 빈 글이다."""
    words = ''.join(''.join(t.itertext()) for t in p.findall(P+'run/'+P+'t'))
    m = LEAD.match(words)
    return re.sub(r'\d+', '1', re.sub(r'[가-하](?=[.)])', '가', m[0])) if m and words[m.end():].strip() else ''


def indents(shape):
    """[(들여쓰기가 적힌 자리, 적힌 값을 몇으로 나누나)]. 내어쓰기면 값이 음수다. 옛 단위로 적은 여백은 두 배로 적혀 있다."""
    return [(x, 1 if m.getparent().tag.endswith('}case') else 2) for m in shape.iter(H+'margin') for x in m if x.tag.endswith('}intent')]


def changed(p, ruler):
    """ruler를 만든 뒤에 고쳤거나 새로 넣은 문단인가. 고친 문단은 줄 정보를 지워 둔다."""
    return p.find(P+'linesegarray') is None and (p in ruler.seen or p not in ruler.known)


def tightness(p, tc, sizes):
    """칸 너비에 견준 가장 긴 낱말의 너비"""
    words = own_text(p)
    long = max(words.split(), key=len, default='')
    return text_width(p, sizes)*len(long)/len(words)/room_in(tc) if len(long) > 3 else 0


def split_words(book, ruler):
    """고치거나 새로 넣은 글에서, 칸이 좁아 낱말 하나가 세 줄 넘게, 금액이면 두 줄로 쪼개지는 것. [(구역, 맨 위 문단의 차례, 맨 위 문단, 문단)]"""
    sizes = char_heights(book.head)
    for s in sorted(book.sections):
        for i, top in enumerate(book.tops(s)):
            for tc in top.iter(P+'tc'):
                for p in tc.findall(P+'subList/'+P+'p'):
                    words = own_text(p)
                    long = max(words.split(), key=len, default='')
                    most = 1.05 if re.fullmatch(r'[\d,.]+(?:천원|만원|원|명|회)?', long) else 2          # 금액은 두 줄로만 나뉘어도 잘못 읽는다
                    if len(long) > 3 and changed(p, ruler) and (rate := tightness(p, tc, sizes)) > most and rate > 1.1*ruler.tight.get(tc, 0):          # '7.13.'을 '7.12.'로 고친 칸은 원래부터 그랬다
                        yield s, i, top, p


def hang(book, ruler):
    """한 줄이던 글이 두 줄이 되었거나 두 줄이 넘는 글을 새로 넣었는데 내어쓰기가 없으면 글머리 뒤에 맞춰 내어쓴다. 그대로 두면 둘째 줄이 글머리보다 왼쪽으로 튀어나온다.
    ruler는 고치기 전에 만든 자다."""
    shapes, sizes, made, usual = book.head.find('.//'+H+'paraProperties'), char_heights(book.head), {}, defaultdict(Counter)

    def depth(shape):       # 적힌 들여쓰기. 없으면 None
        return next((int(x.get('value') or 0)/n for x, n in indents(shape)), None)

    def size(p):
        return max((sizes.get(r.get('charPrIDRef'), 1000) for r in p.findall(P+'run') if ''.join(''.join(t.itertext()) for t in r.findall(P+'t')).strip()), default=1000)

    def room(p):            # 글이 한 줄에 들어가는 너비
        cell = next(p.iterancestors(P+'tc'), None)
        if p in ruler.seen:
            return ruler.seen[p][0][0][4]
        return ruler.wide.get(p.get('paraPrIDRef'), 42000) if cell is None else room_in(cell)

    def loose(p):           # 이번에 두 줄이 되었는데 내어쓰기가 없는 글인가
        if not changed(p, ruler) or len(ruler.seen.get(p, [[0]])[0]) != 1 or skipped(p):          # 고치지 않았거나 원래 두 줄이던 글
            return False
        shape = shapes[int(p.get('paraPrIDRef') or 0)]
        mark, turn = shape.find(H+'heading'), shape.find(H+'align')
        return ((mark is None or mark.get('type', 'NONE') == 'NONE') and (turn is None or turn.get('horizontal') not in ('CENTER', 'RIGHT')) and (depth(shape) if depth(shape) is not None else -1) >= 0
                and bool(leading(p)) and next(p.iter(P+'tab'), None) is None and 1000 < room(p) < text_width(p, sizes))           # 탭이 든 줄은 차례다

    todo = [p for s in sorted(book.sections) for p in book.sections[s].iter(P+'p') if loose(p)]
    deep = {q.get('id'): now for q in shapes if (now := depth(q) or 0) < 0} if todo else {}
    for p in ruler.seen if todo else ():            # 이 문서가 같은 글머리에 쓰는 내어쓰기
        if p.get('paraPrIDRef') in deep and (kind := leading(p)):
            usual[kind][round(-deep[p.get('paraPrIDRef')]/size(p), 2)] += 1
    for p in todo:
        kind = leading(p)
        about = sum(1 if ord(c) > 0x2e80 or c in '※○●□■◇◆▷▶☞→' or '①' <= c <= '⑳' else .52 for c in kind)
        often, n = usual[kind].most_common(1)[0] if usual[kind] else (0, 0)
        key = p.get('paraPrIDRef') or '0', int((often if n > 2 and .6*about < often < 1.5*about else .9*about)*size(p))
        if key not in made:
            shape = copy.deepcopy(shapes[int(key[0])])
            shape.set('id', str(len(shapes)))
            for x, n in indents(shape):          # 내어쓰기는 첫 줄을 그대로 두고 둘째 줄부터 민다. 첫 줄을 들여 쓰던 모양이면 그만큼 왼쪽 여백으로 옮겨야 글머리가 제자리에 있다
                left = next((y for y in x.getparent() if y.tag.endswith('}left')), None)
                if left is not None:
                    left.set('value', str(int(left.get('value') or 0)+max(0, int(x.get('value') or 0))))
                x.set('value', str(-key[1]*n))
            shapes.append(shape)
            shapes.set('itemCnt', str(len(shapes)))
            made[key] = shape.get('id')
            for seen in (ruler.wide, ruler.high):          # 새 모양의 글도 본뜬 모양의 너비와 줄 높이로 어림한다
                if key[0] in seen:
                    seen[made[key]] = seen[key[0]]
        p.set('paraPrIDRef', made[key])
