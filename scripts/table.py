"""사업표를 검사하고 선생님이 볼 엑셀로 만든다. 엑셀에 적은 확인을 다시 사업표로 옮긴다.

  python table.py 사업표.json 계획서.hwpx 주요업무.pdf              검사만 한다. 주요업무.pdf 자리에 '서울2027'이라고 적으면 스킬에 든 기준표를 쓴다. 다른 명령도 같다
  python table.py 사업표.json 계획서.hwpx 주요업무.pdf 사업표.xlsx    검사한 뒤 엑셀을 만든다. 같은 이름이 있으면 번호를 붙인다. 연도와 날짜만 맡아 주요업무가 없으면 빼도 된다
                                                                앞서 보인 '살펴볼 것'은 한 줄로 줄인다. 다 보려면 --full
  python table.py 사업표.json --marks 사업표.xlsx                 엑셀의 '확인'과 '답', 고쳐 주신 '바꿀 글'과 '새 부서'를 사업표.json에 옮긴다. 옮기지 않은 것은 알린다
  python table.py 사업표.json --ok 전부 --no 고침3,사업1-2-3-1      말로 들은 승인과 제외를 적는다. '꼭', '고침3-9'도 된다. 번호는 엑셀의 순번이다
                                                                '전부', '꼭', 범위는 이미 제외한 것을 뒤집지 않는다. '정할것3'은 그 물음을 추천대로 정한 것이다
  python table.py 사업표.json --sure 고침12,정할것3                 짝이나 답과 어긋난다고 알린 것을, 선생님께 다시 여쭈어 그대로 하기로 하셨을 때
  python table.py 사업표.json --merge 판정/*.json                  나눠서 적은 판정을 사업표에 합친다
  python table.py 사업표.json --left 주요업무.pdf 교무기획부          그 부서 사업에 이은 과제에서 고침, 참고, 정할것 어디에도 쓰지 않은 항목. 부서를 비우면 모두
  python table.py 사업표.json --codes 계획서.hwpx                  앞쪽 표에 적힌 교육청 과제 번호를 사업에 이은 과제로 바꾸는 고침을 넣는다
  python table.py 사업표.json --names 계획서.hwpx 주요업무.pdf --add "판정/과제 이름.json"
                                                                묶음 제목과 앞쪽 표에 남은 옛 과제 이름을 찾는다. 번호가 그대로인 것은 고침으로 적고, 나뉘거나 옮겨 간 것은 비슷한 새 이름과 함께 보여 준다

판정 파일은 나눠 읽은 만큼 적는다. 사업은 번호로 찾아 적힌 칸만 채우고(빈칸은 건너뛴다), 똑같은 고침은 한 번만 넣는다. 칸 이름이 틀리거나 빠졌으면 멈추고 알려 준다.
새로 넣을 사업은 새 번호에 "이름"과 "부서"를 함께 적으면 목록에 더해진다. 새 부서는 "부서": [{"이름": "", "표지": "", "뒤에": ""}]로 적는다.
고침의 "사업"은 비워 두면 위치를 보고 채운다.
결정이 빈 살필것은 검사할 때 사업표 곁의 '살필것.json'에 적어 준다. '결정'만 채워 --merge 판정/*.json 살필것.json으로 함께 합친다.
고칠 것이 생기면 사업표가 아니라 판정 파일을 고쳐 다시 합친다. 그 파일에서 나온 고침과 정할것, 과제와 결정은 통째로 새것이 된다.
그대로인 고침은 순번과 확인이 남고, 글을 바꾼 고침은 새 순번을 받아 확인도 다시 받는다.
  {"사업": {"1-2-3-1": {"판정": "고치기", "과제": ["1-2-3"], "담당": "", "이유": "", "의견": ""}}, "고침": [...], "정할것": [...],
   "살필것": [{"무엇": "학급 도서를 늘려 달라", "어디서": "1학기 협의록 3학년", "결정": "고침"}]}

검사하는 것
  빠진 판정과 부서 이름, 모든 고침을 실제로 넣어 볼 수 있는지, 근거가 그 쪽에 정말 있는지,
  지우면 문서에서 아주 사라지는 글, 다른 곳에 남은 옛말과 옮긴 사업의 이름, 어색해지는 조사, 다음 쪽으로 넘칠 듯한 사업
"""
import argparse
from collections import Counter, defaultdict
import copy
import datetime as dt
from difflib import SequenceMatcher
import glob
from itertools import groupby, pairwise
import json
from pathlib import Path
import re
import zlib

import apply
from duties import cores
from hwpx import (H, MASK, P, Book, Problem, address, blank, cell_text, cells_of, char_heights, cli, covers, crowding, find_once, flat,
                  elsewhere, in_charge, load_json, load_table, load_workbook, masked, named_people, new_path, nodes_at, old_marks, outer_tables, own_text, passages, people, resolve,
                  save_json, save_part, spans, spelled, spots, squeeze, tables_of, text, tool_part, unveil, veil, where_is)
from lines import Ruler, covers as fronts, spill, split_words
from proof import HOURS, STAFF, TOPIC, timetable
import review
from split import DONE, EVERYONE, agreed
from standard import item_key, kinds_of, names_of, pages_of, policy

VERDICTS = ['그대로', '고치기', '옮기기', '합치기', '새로 넣기', '없애기 검토']


def numbered(table, key='고침'):
    """(순번, 줄)의 목록. 선생님은 엑셀을 보고 '고침3'이라고 하시므로, 한 번 붙은 순번은 바꾸지 않고 빠진 번호도 다시 쓰지 않는다.
    순번이 없던 옛 사업표에는 차례대로 붙는다."""
    rows, last, seen = table.get(key, []), table.setdefault('끝순번', {}), {None, 0}
    last[key] = max([last.get(key, 0), *(r.get('순번') or 0 for r in rows)])
    for r in rows:
        if r.get('순번') in seen:
            last[key] += 1
            r['순번'] = last[key]
        seen.add(r['순번'])
    return [(r['순번'], r) for r in rows]


def edit(row, key, value):
    """선생님이 고친 값을 적는다. 처음 값은 '고치기전'에 남겨, 판정 파일을 다시 합칠 때 그 칸이 그대로인지 견준다."""
    row.setdefault('고치기전', {}).setdefault(key, row.get(key) or '')
    row[key] = value


def show(title, rows, most=None, seen=()):
    """화면에 적고, 줄이지 않고 다 적은 알림을 돌려준다. seen은 앞서 다 보인 알림의 표시. 그대로인 것은 한 줄로 줄여, 새로 생긴 것이 묻히지 않게 한다."""
    full = []
    if rows:
        old = [zlib.crc32(s.encode()) in seen for s in rows]
        rows = sorted(zip(old, rows, strict=True), key=lambda t: t[0])
        print(f'── {title} {len(rows)}건'+f' (이 가운데 {sum(old)}건은 앞서 보인 것이라 뒤에 한 줄로 줄였습니다. 다시 다 보려면 --full)'*any(old))
        full = [s for had, s in rows[:most] if not had]
        rows = [' '.join(s.split())[:76]+'…'*(len(' '.join(s.split())) > 76) if had else s for had, s in rows]
        print('\n'.join('  '+s for s in rows[:most]))
    if most and len(rows) > most:
        print(f'  … 나머지 {len(rows)-most}건은 위의 것을 고치고 다시 하면 보입니다.')
    return full


FILLED = ('지우기', '행 지우기', '칸', '옮기기', '베끼기')          # 무엇이 없어지거나 옮겨 가는지 보고 승인할 수 있게 도구가 '지금'을 채워 두는 작업


def one_line(s):
    """알림에 보일 때 줄바꿈과 겹친 빈칸을 줄인 글"""
    return ' '.join(str(s or '').split())


def tag(r):
    return f"고침 {r['순번']} ({' '.join(str(r[k]) for k in ('사업', '작업', '위치') if r.get(k))})"


def read_pdf(path):
    """(쪽마다 띄어쓰기를 뺀 글, 차례에서 읽은 과제 이름 {'1-1-6': '자기조절력을 키우는 …'}). 쪽 목록의 fresh에는 '신규' 표시가 붙은 줄도 담는다."""
    raw = pages_of(path)
    ours = names_of(path)
    names = dict(ours or {})
    for page in raw if not ours else ():
        rows = re.findall(r'(?m)^\s*(\d-\d{1,2}(?:-\d{1,2})?)\.?\s+(\S[^\n]*?[가-힣][^\n]*?)[\s·․….]*\d*\s*$', page)
        order = [tuple(map(int, code.split('-'))) for code, _ in rows]
        if len(rows) >= 5 and all(a < b for a, b in pairwise(order)):       # 번호가 차례로 커지는 쪽이 차례다. 뒤쪽 담당 부서 표에는 공약 번호가 섞여 있다
            for code, name in rows:
                names.setdefault(code, name)
    def body(page):     # 쪽 번호가 첫 줄이나 끝 줄에 따로 있으면 뺀다. 붙여 읽으면 '12'와 '3회'가 '123회'가 된다
        rows = [s for s in page.split('\n') if s.strip()]
        kept = '\n'.join(s for k, s in enumerate(rows) if 1 < k < len(rows)-2 or not re.fullmatch(r'[\s–—-]*\d{1,3}[\s–—-]*', s))
        return re.sub(r'(?<=\d)[ \t]*\n[ \t]*(?=\d)', SEAM, kept)          # 앞줄 끝의 '1-1-3'과 다음 줄의 '2022 개정'이 한 수로 붙지 않게

    pages = Pages(squeeze(body(s))[0] for s in raw)
    for n, page in enumerate(raw, 1):
        rows = [re.sub(r'\s+', ' ', s).strip() for s in page.split('\n')]
        for k, s in enumerate(rows):            # 표시가 줄 끝에 붙어 있거나, 바로 다음 줄에 따로 떨어져 나온다
            if m := re.fullmatch(r'(.*?)\s*(신규|NEW)(?:,.*)?', s):
                item = m[1] if len(m[1]) > 8 else rows[k-1] if k else ''
                if len(re.findall('[가-힣]', item)) >= 8 and item.count('(') >= item.count(')'):
                    pages.fresh.append((n, item))
        pages.dues += review.dues((n, s) for s in rows)
        pages.hours += [(n, s) for s in rows if HOURS.search(s) and TOPIC.search(s) and not STAFF.search(s) and '경감' not in s]
        pages.items += [(n, s) for s in (review.itemized(page.split('\n')) if not ours else (s for s in page.split('\n') if s.startswith('– ')))]          # 기준표는 한 줄이 한 항목이다. 이어 붙이면 다음 과제의 제목이 딸려 온다
    if ours:          # 기준표에는 갈래가 적혀 있다. '반드시'나 '연 2회' 같은 말이 없어도 의무는 의무다
        pages.musts = [(i['쪽'], f"– {i['글']}", str(i.get('대상') or ''), i.get('찾을말') or []) for x in load_json(policy(path))['과제'] for i in x['항목'] if i.get('갈래') == '의무' and names.get(x['번호'])]
    return pages, names


SEAM = '‖'          # PDF에서 숫자로 끝난 줄과 숫자로 시작한 줄 사이


class Pages(list):
    """쪽마다의 글. fresh는 (쪽, '신규' 표시가 붙은 줄), dues는 (쪽, 학교가 할 횟수나 의무가 적힌 줄), hours는 그 가운데 시수표에 오르는 주제의 시간이 적힌 줄, items는 (쪽, 나뉜 줄을 이어 붙인 항목).
    musts는 기준표에 갈래가 '의무'라고 적힌 (쪽, 항목, 대상, 계획서에서 찾을 말)."""

    def __init__(self, rows=()):
        super().__init__(rows)
        self.fresh, self.dues, self.hours, self.items, self.musts = [], [], [], [], []


def task_pages(pages, tasks):
    """{과제 번호: (첫 쪽, 끝 쪽)}. 차례에 적힌 순서대로 본문에서 제목이 나오는 쪽을 찾는다."""
    codes = sorted((c for c in tasks if c.count('-') == 2), key=lambda c: tuple(map(int, c.split('-'))))
    keys = {c: squeeze(tasks[c])[0] for c in codes}
    toc = [n for n, s in enumerate(pages, 1) if sum(k in s for k in keys.values()) >= (5 if len(keys) >= 10 else 3)]
    at, begin = {}, min(toc, default=1)
    for c in codes:
        n = next((n for n in range(begin, len(pages)+1) if n not in toc and keys[c] in pages[n-1]), None)
        if n:
            at[c] = begin = n
    order = list(at.items())
    return {c: (n, max(n, nxt-1)) for (c, n), (_, nxt) in zip(order, order[1:]+[('', order[-1][1]+2)])} if order else {}


OTHER_SCHOOLS = re.compile('유치원|유아|중학|고교|고등|고1|중1|직업계|특성화|마이스터|사학|청사|교육청|지원단|추진단|센터|기관|학교 밖|'
                           '설립|건립|개관|플랫폼|시스템|투자|전담인력|시범|상설|오케스트라|행정|웹진')      # 다른 학교급의 일이나 교육청이 하는 일


def unused_news(table, pages, tasks):
    """우리 사업에 이은 과제의 쪽에서 '신규'라고 적혔는데 어디에도 쓰지 않은 줄."""
    def bits(s):
        s = re.sub('[^가-힣A-Za-z0-9]', '', s)
        return {s[i:i+2] for i in range(len(s)-1)}

    where, linked = task_pages(pages, tasks), {c for x in table['사업'] for c in x.get('과제', [])}
    near = {n for c in linked & set(where) for n in range(where[c][0], where[c][1]+1)}
    told = [bits(f"{r.get('원문', '')}{r.get('바꿀', '')}{r.get('왜', '')}") for r in table.get('고침', [])]
    told += [bits(' '.join(map(str, q.values()))) for key in ('정할것', '살필것') for q in table.get(key, [])]
    left = []
    for n, s in getattr(pages, 'fresh', []):
        want = bits(s)
        if n in near and ('초' in s or not OTHER_SCHOOLS.search(s)) and not any(len(want & have) > .45*len(want) for have in told):
            left.append(f'{n}쪽 {s[:70]}')
    return [f"우리 사업에 이은 과제에서 '신규' 표시가 붙었는데 쓰지 않은 줄 {len(left)}개. 우리 학교에 맞으면 고침이나 참고로 넣으세요. 표시가 없는 항목까지 보려면 --left를 씁니다.\n" +
            '\n'.join('      '+s for s in left[:40])] if left else []


def quoted(quote, pages, n):
    """원문이 n쪽에 있으면 n, 다른 쪽에 있으면 그 쪽, 없으면 0."""
    q = squeeze(quote)[0]
    if not q:
        return 0
    whole = (r'(?<!\d)' if q[0].isdigit() else '')+re.escape(q)+(r'(?!\d)' if q[-1].isdigit() else '')      # '50시간'은 '150시간'이 아니다
    hits = [i for i, s in enumerate(pages, 1) if re.search(whole, s) or SEAM in s and re.search(whole, s.replace(SEAM, ''))]
    return n if n in hits else hits[0] if hits else 0


def goal(x):
    """결국 맡을 부서. 선생님이 옮기지 않기로 하셨으면 지금 부서다."""
    return x['새부서'] if x.get('새부서') and apply.approved(x, True) else x['부서']


def verify(table, book, pages, tasks):
    """(막는 문제, 살펴볼 것, 함께 고칠 곳, {사업: 고침을 모두 넣어 본 문서에서 놓인 부서})를 돌려준다."""
    stop, look, also, after = [], [], [], {}
    numbered(table), numbered(table, '정할것')
    asked = squeeze(' '.join(str(v) for q in table.get('정할것', []) for v in q.values()))[0]
    depts = {d['이름'] for d in table.get('부서', [])}      # 부서 표지가 없는 계획서는 비어 있다
    fresh = {r.get('사업'): r.get('위치') for r in table.get('고침', []) if r.get('작업') == '새 사업'}
    handled = {str(r.get('위치')) for r in table.get('고침', [])}
    rows_ = {h.split(',')[0] for h in handled if '#' in h}         # 표에서는 같은 줄의 어느 칸이든 고쳤으면 본 것이다
    codes = Counter(x['번호'] or x['이름'] for x in table['사업'])
    twice = [k for k, n in codes.items() if n > 1]
    if twice:
        stop.append(f"번호가 겹치는 사업이 있어 고침을 이을 수 없습니다. 다르게 적으세요. {', '.join(twice[:20])}")
    for d in table.get('부서', []):
        if not d.get('범위') and not (d.get('표지') and d.get('뒤에') in depts):
            stop.append(f"부서 {d['이름']}: 새로 만들 부서에는 베낄 '표지' 주소와 '뒤에'(부서 이름)를 적으세요.")
    for x in table['사업']:
        name = f"{x['번호']} {x['이름']}".strip()
        if x.get('판정') not in VERDICTS:
            stop.append(f"{name}: 판정이 비었거나 다릅니다. ({' / '.join(VERDICTS)})")
        elif x['판정'] != '그대로' and not x.get('이유'):
            stop.append(f'{name}: 이유가 비었습니다.')
        new = x.get('새부서')
        if new and depts and new not in depts:
            stop.append(f"{name}: 새부서 '{new}'이(가) 부서 목록에 없습니다.")
        if not x['부서'] or depts and x['부서'] not in depts:
            stop.append(f"{name}: 부서 '{x['부서']}'이(가) 비었거나 부서 목록에 없습니다.")
        if not x.get('범위') and x['번호'] not in fresh:
            stop.append(f"{name}: 범위가 없습니다. 새로 넣을 사업이면 '고침'에 같은 번호로 '새 사업'을 적으세요.")
        if (at := fresh.get(x['번호'])) in depts and at != (new or x['부서']):
            stop.append(f"{name}: 사업의 부서는 '{new or x['부서']}'인데 '새 사업' 고침의 위치는 '{at}'입니다. 문서에는 위치에 적은 부서에 들어가니 둘을 맞추세요.")
        if x.get('판정') == '옮기기' and new in ('', None, x['부서']):
            stop.append(f'{name}: 옮길 부서를 새부서에 적으세요.')
        if x.get('판정') == '그대로' and new not in ('', None, x['부서']):
            stop.append(f'{name}: 부서를 옮기는데 판정이 그대로입니다.')
        if goal(x) != x['부서']:
            key = x['이름'][:18]
            for s in sorted(book.sections):
                for i, p in enumerate(book.tops(s)):
                    if covers(x.get('범위'), s, i):
                        continue
                    for part in passages(p):
                        if spots(part.text, key) and not {at := where_is(s, i, p, part.para), at.split(',')[0]} & handled and at.split(',')[0] not in rows_:
                            also.append(f'{name}: [{at}] {part.text.strip()[:40]}')
        if x.get('판정') == '새로 넣기' and not any(w and w in asked for w in (x['번호'], squeeze(x['이름'])[0][:6])) and sum(len(w) > 2 or .5 for w in cores(x['이름']) if w in asked) < 1:
            look.append(f'{name}: 새로 넣는 사업은 부서에 일을 주는 결정입니다. 정할것에 이 사업의 이름이나 번호를 적어 물으세요.')
        note = x.get('이유', '')+x.get('의견', '')
        asked = squeeze(' '.join(str(v) for q in table.get('정할것', []) for v in q.values()))[0]
        if re.search('정할 ?것', note) and squeeze(x['이름'])[0][:6] not in asked and (x['번호'] or '-') not in asked:
            look.append(f"{name}: 이유에 '정할 것'이라고 적었는데 정할것 목록에 이 사업이 없습니다. 물음이나 이유에 사업 번호를 적으세요.")
    named = same_department(table, book)
    stop += twins(table, book)
    gone, joints, cut = before_change(table, book)
    for r in table.get('고침', []):          # 엑셀에서 어느 줄을 고치는지 알아볼 수 있게 한다. 제외하신 사업이 적힌 줄을 찾을 때도 본다
        r['_어디'] = place_words(book, r.get('위치'))
        if r.get('작업') in ('옮기기', '베끼기') and re.match(r'\d+/\d+', at := str(r.get('뒤에') or '')):
            home = next((f"{x['번호']} {x['이름']}".strip() for x in table['사업'] if covers(x.get('범위'), *map(int, re.findall(r'\d+', at)[:2]))), '')
            near = place_words(book, at)[:24]
            r['_어디'] += f" → {' '.join(filter(None, (home, near and repr(near)))) or at} 뒤로"
    book = Book(book.path)          # 위에서 찾느라 묶음 빈칸을 풀었다. 반영할 때처럼 새로 연 책에 넣어 본다
    trial, origin = copy.deepcopy(table), {p: (s, i) for s in book.sections for i, p in enumerate(book.tops(s))}
    was_at = {tr: f'{s}/{i}#{n}:{r}' for p, (s, i) in origin.items() for n, tbl in enumerate(outer_tables(p)) for r, tr in enumerate(tbl.findall(P+'tr'))} | {p: f'{s}/{i}' for p, (s, i) in origin.items()}          # 알림에는 고치기 전 문서의 주소를 적는다
    near = review.beside(table)
    fixes, was_said = numbered(table), {at: text(p) for p, at in origin.items() if at in near}         # 고치기 전에 읽어 둘 글
    early = review.denied(table, book)+review.pictured(table, book)+review.long_copies(table, book)+review.repeated(table, book)+review.twin_rows(table, book)+review.splits_pair(fixes, book)
    red, blue = (old_marks(book.sections.values(), book.head, color) for color in ('빨간', '파란'))
    if red > 20 and blue*3 < red:
        early.append(f"계획서에 원래 빨간 글씨가 {red}곳 있습니다. 반영할 때 --color 파란을 붙여야 바뀐 글이 가려집니다. again.py에도 붙입니다.")
    ruler, over, record = Ruler(book), {}, {}
    serial = review.serials(book)
    was, rows_in_order, marks = ruler.programs(book, [*table['사업'], *fronts(book, table.get('부서', []), table['사업'])]), review.code_order(book), review.uneven(book)
    try:
        _, failed, record = apply.apply(book, trial, True, ruler=ruler)
        over = spill(was, ruler.programs(book, [*record['사업'], *record['표지']])) if not failed else {}
        after = {x['번호'] or x['이름']: x['부서'] for x in record['사업'] if not all(blank(p) for s, lo, hi in spans(x['범위']) for p in book.tops(s)[lo:hi])}
        for r, why in failed:
            stop.append(f'{tag(r)}: {why.strip()}')
        look += [f"[{where_is(*origin.get(top, (s, i)), top, p)}{'' if top in origin else ' 새 글'}] 칸이 좁아 낱말이 세로로 쪼개집니다. 글을 줄이거나, 새로 넣는 표면 칸이 넓은 표를 본뜨세요. \"{own_text(p)[:40]}\""
                 for s, i, top, p in split_words(book, ruler)][:20]
        look += review.out_of_order(rows_in_order, review.code_order(book), origin)+review.renumbered(book, marks, origin, fixes)+review.unserial(serial, review.serials(book), origin)
    except Problem as e:
        stop.append(str(e).strip())
    look += early+named+too_long(over)+too_much(table)+joints+loose_ends(table)+odd_sentences(table, book, origin)+unused_news(table, pages, tasks)+review.called_new([*((tag(r), r) for r in table.get('고침', [])), *((f'정할것 {n}', q) for n, q in numbered(table, '정할것'))], pages)+baseless(table)+addressed(table)+after_refusal(table)+against(table)+swayed(table)+unwritten(table)+unread_cells(table)+proper_names(table, pages)+asked_and_written(table)+strayed(table, book, origin)+borrowed(table, book)+unproved(table)+thin(table)+misjudged(table, after)+group_codes(table, tasks, origin)+by_task(table, tasks)+after_change(table, book, gone, origin, record)+narrow_tables(table, book) if not stop else []
    if not stop:
        plan_hours = timetable(book, was_at)
        sure, maybe = review.vanished_duties(cut, fixes, book, plan_hours[0], origin)
        stop, look = stop+sure, look+maybe
        look += review.look(table, book, fixes, was_said, origin, record, pages, tasks and task_pages(pages, tasks), Counter(goal(x) for x in table['사업']), OTHER_SCHOOLS, was_at)+review.short_hours(plan_hours[0], getattr(pages, 'hours', []), plan_hours[2])
    for n, q in numbered(table, '정할것'):
        if q.get('원문') and pages and not any(quoted(q['원문'], pages, int(m)) == int(m) for m in re.findall(r'\d+', str(q.get('쪽') or ''))):
            real = quoted(q['원문'], pages, 0)
            stop.append(f"정할것 {n}: 근거는 {q.get('쪽') or '(쪽이 빔)'}쪽이 아니라 {real}쪽에 있습니다." if real else f"정할것 {n}: 근거가 {q.get('쪽') or '(쪽이 빔)'}쪽에 없습니다. 주요업무의 그 쪽에서 그대로 옮기세요. \"{str(q['원문'])[:30]}\"")
    look += [f"{r['번호']} {r['이름']}: 제목에서 옛 부서 이름을 찾지 못해 '{r['새부서']}'(으)로 바꾸지 못합니다. {r['글']}" for r in record.get('못바꾼제목', [])] if not stop else []
    # 앞쪽 표를 고친 것에는 '중점과제표'처럼 적어도 된다. 사업 안의 글인데 목록에 없는 이름이면 잘못 적은 것이다.
    def inside(r):
        at = str(r.get('위치', ''))
        try:
            sec, top = address(at if '#' in at else at.split(',')[0].split('-')[0])[:2]
        except Problem:
            return False
        return any(covers(x.get('범위'), sec, top) for x in table['사업'])
    lost = [str(n) for n, r in numbered(table) if r.get('사업') and r['사업'] not in codes and (inside(r) or r.get('작업') == '참고' and r['사업'] not in dept_names(table))]
    if lost:
        look.append(f"사업 칸의 번호가 목록에 없는 고침 {len(lost)}건: {', '.join(lost[:20])}. 참고라면 모든 부서에 실립니다. 한 부서에만 알리려면 사업 칸에 부서 이름을 적으세요.")
    for _, r in numbered(table):
        if not r.get('왜'):
            stop.append(f'{tag(r)}: 왜 바꾸는지 적으세요.')
        if r.get('작업') == '바꾸기' and str(r.get('지금', '')).strip() == str(r.get('바꿀', '')).strip():
            stop.append(f'{tag(r)}: 지금 글과 바꿀 글이 같습니다.')
        if r.get('원문') and not r.get('쪽'):
            stop.append(f"{tag(r)}: 원문을 적었으면 PDF 쪽도 적으세요. 우리 학교 자료면 '왜'에 자료 이름과 함께 적습니다.")
        if r.get('쪽') and pages:
            wanted = [int(n) for n in re.findall(r'\d+', str(r['쪽']))]
            found = [quoted(r.get('원문', ''), pages, n) for n in wanted]
            if not any(found):
                stop.append(f"{tag(r)}: 근거가 주요업무에 없습니다. {r['쪽']}쪽에서 그대로 옮기세요. \"{str(r.get('원문', ''))[:30]}\"")
            elif not any(f == n for f, n in zip(found, wanted, strict=True)):
                stop.append(f"{tag(r)}: 근거는 {r['쪽']}쪽이 아니라 {found[0]}쪽에 있습니다.")
            if re.match(r'\s*(담당|문의)', str(r.get('원문', ''))) and r.get('갈래') != '이름' or len(squeeze(r.get('원문', ''))[0]) < 6:          # 바뀐 기관 이름은 담당 줄에만 나오기도 한다
                look.append(f'{tag(r)}: 원문이 너무 짧거나 담당 부서 줄입니다. 바뀐 내용이 드러나는 문장을 옮기세요.')
        if len(str(r.get('바꿀', ''))) > 160 and r.get('작업') == '바꾸기':
            look.append(f"{tag(r)}: 바꿀 글이 {len(r['바꿀'])}자입니다. 칸이나 줄이 넘칠 수 있습니다.")
    return stop, look, also, after


AMOUNT = re.compile(r'\d[\d,.]*\s*(?:회|시간|차시|명|천원|만원|원|주|학급|교시|개월)')
SCOPE = re.compile(r'\d\s*[~∼～]\s*\d\s*학년|(?:전|모든)\s?학년|전교생')          # 교육청이 넓힌 대상을 우리 학교의 것으로 적기 쉽다


def amounts(s):
    return [re.sub(r'\s', '', m) for m in AMOUNT.findall(str(s or ''))]


def hers(q):
    """선생님이 정하실 물음인가. 부서에 '전체'라고 적은 것은, 정하신 것을 모든 부서에 알린다는 뜻이다."""
    return squeeze(q.get('부서') or '')[0] in ('', *EVERYONE)


GO = '(?:네|넵|넹|예|응|좋아요|좋습니다|좋겠습니다|좋네요|승인|반영|동의|찬성|그렇게|그대로진행|맞습니다|맞아요|오케이|ok|ㅇㅇ|ㅇㅋ|ㅇ|○)'
SOFT = '(?:합니다|함|해요|할게요|하겠습니다|해주세요|해주십시오|하세요|하시죠|하죠|합시다|이요|요|부탁드립니다|부탁드려요|감사합니다|진행|추천대로)'
NAY = re.compile('말고|말아|말죠|말지요|맙시|마세요|마십시오|말자|말기로|말 것|않|(?<![가-힣0-9])안(?: (?=[가-힣])|(?=하|해|합|됩|돼|되|된|됨|옮|넣|늘|줄|바꾸|바꿔|바꿉|세우|세워|빼|없애))|(?<![가-힣])못|(?<=[지진질도는은])\\s?못|(?:필요|수)(?:가|는|도)? ?없|반대|싫|어렵|어려|곤란|힘들|(?<!마)무리|아니(?!면)|하지만|그런데|다만'
                 '|그대로 ?(?:두|둔|둬|둡|놔|유지)|^그대로[.!]*$|(?:지금|올해|작년|예년)처럼|현행|유지|보류|나중|미루|미룹|다음에|취소|제외|빼(?:고| ?주|세)|대신|남[겨기긴]|살[려리립]')          # 추천과 다르다는 말. '연못'과 '잘못'의 못은 아니다
KEEP = re.compile('그대로|(?:지금|올해|작년|예년)처럼|현행|유지|따로|계속')          # 그 가운데 하던 대로 두자는 말
LATER = re.compile('나중|미[루룹룬룰]|보류')
HEDGE = re.compile(r'\?|의논|상의|논의|회의|협의|고민|검토|글쎄|모르|몰라|일단|우선|만약|전에|봅시다|생각해|여쭤|물어')          # 아직 정하지 않으셨다는 말
DOES = {'옮김': '옮(?:기|긴|겨|김|깁|길)', '합침': '합(?:치|친|쳐|침|칩|칠)|통합', '넣음': '넣|신설', '세움': '세(?:우|운|워|웁|울)', '만듦': '만(?:드|든|들|듭|듦)', '늘림': '늘(?:리|린|려|림|립|릴)', '줄임': '줄(?:이|인|여|임|입|일)', '바꿈': '바(?:꾸|꾼|꿔|꿈|꿉|꿀)',
        '둠': '(?<!그만)(?:둔다|두(?:고|세|자|지|기|겠|어)|둬|둡)', '뺌': '빼|뺀|뺍|없애|없앤|없앱|그만(?:두|둔|둡|둘|둬)', '맡음': '맡'}
# 하자는 말에 쓰는 낱말. 이것과 추천에 나온 말로만 된 답이라야 따르신 것으로 읽는다
TAIL = ('(?:으|다|요|고|자|죠|지요|시죠|시지요|기로|도록|게|는|은|기|길|면|도|어|아|여|워|겨|야|해|하|되|돼|시다|읍시다|니다|습니다|세요|십시오|어요|아요|해요|합니다|하세요|합시다|하죠|하시죠|하기로|하겠습니다|겠습니다|할게요|게요|'
        '주세요|주십시오|주시면|주셔도|됩니다|돼요|좋겠습니다|좋겠어요|좋습니다|좋아요|부탁드립니다|부탁드려요)*')
EASY = ('(?:주세요|주십시오|주시면|주셔도|주시기|주시길|바랍니다|좋겠습니다|좋겠어요|좋겠네요|좋습니다|좋아요|좋을|좋은|생각입니다|같습니다|같아요|같네요|것|것이|것으로|게|데|걸로|쪽으로|쪽이|편이|낫겠습니다|낫겠어요|나을|됩니다|돼요|하세요|하십시오|하시죠|하죠|합시다|갑시다|해요|합니다|함|'
        '하겠습니다|할게요|해주세요|해|해도|하는|하면|하기로|한다|할까요?|진행|진행해|진행하세요|진행합시다|진행합니다|처리해|반영해|반영하세요|부탁|부탁드립니다|부탁드려요|부탁해요|부탁합니다|감사합니다|고맙습니다|이대로|하나로|모두|다|전부|'
        '추천|추천대로|추천하신|말씀하신|적어주신|제안하신|제안대로|대로|저도|생각합니다|생각해요)')
CUT = r"[\s.,!~…/()·:;'\"‘’“”]+"
LINK = '(?:으로|로|을|를|은|는|이|가|의|에|에서|와|과|도|부터|까지)$'
FACT = re.compile(r'[가-힣·]{2,}?(?:부|실|팀|센터)(?=$|[^가-힣]|에|으로|로|가|이|의|와|과|는|은|도)|(?<!\d)[1-6]\s?학년|\d+\s?(?:회|번|시간|차시|월|일|주|명|학기|개|학급|천원|만원|원)')          # '2027학년도'는 학년이 아니고 '4학년도'는 학년이다
MANY = re.compile(r'(?:가운데|중에서?|\s중)\s+(?:어느|어떤|어디|무엇|무슨|뭐|누|언제|몇|하나|고르|골라)|또는|혹은|아니면')          # 여럿 가운데 고르라는 물음
NEXT = re.compile(r'(?:20\d\d|새)\s?(?:학년도|년|해)(?:에는|에도|에|부터|은|는)?(?=\s)')          # '새해에는'. 어느 쪽을 고르신 말이 아니다


def facts(s):
    """글에 나온 부서와 날짜, 횟수"""
    return {squeeze(w)[0] for w in FACT.findall(s)}


def sort_of(w):
    return re.sub(r'^\d+', '', w) if w[0].isdigit() else '부서'


def acts(s):
    """글에 나온 일을 (하자는 것, 하지 말자는 것)으로. '합치지 않는다'는 합치지 말자는 것이다."""
    does, dont = set(), set()
    for k, look in DOES.items():
        for m in re.finditer(look, s):
            no = re.match(r'[가-힣]{0,2}지?(?:는|도|를)?\s?[않말마맙못]' if m[0].endswith('지') else r'[가-힣]{0,2}지(?:는|도|를)?\s?[않말마맙못]', s[m.end():]) or re.search(r'(?:^|[^가-힣])[안못]\s?$', s[:m.start()])
            (dont if no else does).add(k)
    return does, dont


def stems(s):
    """'옮긴다, 만들까요, 세우고'의 줄기 옮기, 만드, 세우. 받침 ㄴ과 ㄹ을 뗀 꼴이다. '한다'는 무엇을 하자는 말인지 알려 주지 않으므로 뺀다."""
    def bare(w):
        return w[:-1]+chr(ord(w[-1])-(ord(w[-1])-0xAC00) % 28) if w and (ord(w[-1])-0xAC00) % 28 in (4, 8) else w

    out = {bare(re.sub('(?<=.)[는을]$', '', m[1])) for m in re.finditer(r'([가-힣]+?)(?:다|까요?|고)(?=[\s,.?!]|$)', s)}
    return {w for w in out if w and not re.search('(?:않|말|못하|습니|입니)$', w) and w not in ('하', '이', '되', '있', '없')}


def same_verb(w, some):
    """w가 줄기 some 가운데 하나를 달리 활용한 말인가. '꾸민다'와 '꾸며', '연다'와 '엽시다'는 같은 말이다."""
    def first(c, n):          # 첫소리, 또는 첫소리와 가운뎃소리
        return (ord(c)-0xAC00)//(588 if n else 28)

    return any(len(w) >= len(k) and w[:len(k)-1] == k[:-1] and first(w[len(k)-1], len(k) > 1) == first(k[-1], len(k) > 1) and (len(k) > 1 or len(w) > 1) and re.fullmatch(TAIL, w[len(k):])
               for k in some if re.fullmatch('[가-힣]+', w))


def name_in(said):
    """'방학에도 저녁 돌봄'에서 저녁 돌봄. 앞에 붙은 때나 자리, 꾸미는 말은 이름이 아니다."""
    these = re.sub(r'^\s*(?:과|와|을|를|은|는|이|가|의|에|도)\s+', '', said).split()
    return ' '.join(these[max((k+1 for k, w in enumerate(these[:-1]) if len(w) > 1 and re.search('(?:에|에서|으로|로|을|를|은|는|이|가|도|와|과|의|부터|까지|마다|만)$', w)), default=0):])


def called(ask, programs=()):
    """물음이 다루는 일의 이름과 번호. '별빛 관찰(1-1)', '○○'처럼 번호나 따옴표가 붙은 말이고, 없으면 처음으로 '을, 를'이 붙은 말이다. 답에서 다시 부르신 이름은 다른 쪽을 고르신 말이 아니다."""
    out = [[x['이름'], *([x['번호']] if re.search('[-가-힣]', x['번호']) else [])] for x in programs]
    out += [[name_in(m[1]), m[2]*('-' in m[2])] for m in re.finditer(r'([^()（）,.?!:;]+?)\s*[(（][^()（）\d]*(\d+(?:-\d+)*)[^()（）]*[)）]', ask)]+[[m[1]] for m in re.finditer(r'[\'‘"“「『]([^\'’"”」』]{2,30})[\'’"”」』]', ask)]
    if not out and (m := re.match(r'([^,.?!]*?[가-힣]{2,})[을를](?=\s)', ask)) and (not weighs(ask) or not re.search('[가-힣]{2,}[을를](?=\\s)', ask[m.end():])):
        out = [[name_in(m[1])]]
    return [[w for w in group if w] for group in out]


def weighs(ask):
    """여럿 가운데 고르라는 물음인가. '1학기에 할까요, 2학기에 할까요?'"""
    return bool(MANY.search(ask)) or len(re.findall(r'까요?(?=[\s,?]|$)|[나가]요(?=[\s,?]|$)', ask)) > 1


def sides(ask, said):
    """'대면으로 할까요, 비대면으로 할까요?'의 어느 쪽을 말했나. 쪽마다 거기에만 있는 낱말로 안다."""
    parts = [{re.sub(LINK, '', w) for w in re.split(CUT, part)} for part in re.split(r'까요?[\s,?]', ask+' ') if part.strip()]
    spoken = {re.sub(LINK, '', w) for w in re.split(CUT, said)}-{''}
    return {n for n, part in enumerate(parts) if spoken & part-set().union(*(other for k, other in enumerate(parts) if k != n))}


def without(s, names):
    """이름을 뺀 글. '연못 가꾸기는 옮겨 주세요'의 연못에는 '못'이 있다."""
    for w in sorted(names, key=len, reverse=True):
        for a, b in reversed(spots(s, w)) if not w[0].isdigit() else [m.span() for m in re.finditer(rf'(?<![\d-]){re.escape(w)}(?![\d-])', s)][::-1]:
            s = f'{s[:a]} {s[b:]}'
    return s


def lead(tip):
    """추천의 첫 문장. 할지 말지는 여기에 적혀 있다. '옮긴다. 예산은 하늘부에 그대로 둔다.'의 뒤 문장은 덧붙인 말이다."""
    return re.split(r'(?<=다)[.]', tip.strip())[0]


def meant(ask, tip, pick):
    """추천이 물음 그대로 하자는 것이면 그 물음. '하늘부에서 숲부로 옮길까요?'에 '옮긴다'라고 추천했으면 '숲부로 옮겨 주세요'는 따르신 답이다. 고르는 물음(pick)이거나 추천이 달리 하자는 것이면 빈 글이다."""
    asked, head = ' '.join(re.findall(r'[^.?!\n]*\?', ask)) or ask, lead(tip)
    (does, dont), (want, _) = acts(head), acts(asked)

    def content(s):
        return [w for w in re.split(CUT, s) if w and not re.fullmatch(f'(?:{GO}{SOFT}*)+|{EASY}|[두세네]|둘|사업을?|새로', w) and not same_verb(w, stems(s))]

    def role(w):          # '저녁에만'과 '아침에도'는 같은 자리에 놓이는 말이다
        return (re.search('(으로|로|에|을|를|이|가)(?:서|만|도|는)?$', w) or ('', ''))[1].removeprefix('으')

    new = [w for w in content(head) if not any(z in asked for z in (w, re.sub(LINK, '', w)) if len(z) > 1)]
    if pick or want & dont or not (want & does or stems(head) & stems(asked) or not new and not NAY.search(head)):
        return ''
    asked, taken = re.sub(r'\S+에서(?=\s)', ' ', asked), {role(w) for w in new}-{''}          # '저녁에만 한다'고 추천했으면 물음의 '아침에도'는 추천과 다른 쪽이다
    return ' '.join(w for w in asked.split() if role(w) not in taken or w in head)


def reading(said, tip, about='', other='', short=False):
    """적으신 말을 낱말마다 추천과 견준 결과. 모두 하자는 말이면 '예', 추천하지 않은 쪽의 말뿐이면 '다른 쪽', 그 말과 추천의 말이 함께 있으면 '섞임', 모르는 낱말이 있으면 빈 글이다. '옮기기 어렵습니다'와 '합치기 전에 봅시다'에도 추천의 낱말이 들어 있다.
    about은 나와도 되는 말, other는 물음의 글이다. short면 '2학기'처럼 추천의 낱말만 적으신 것도 하자는 말로 본다."""
    def words_of(s):
        return {z for w in re.split(CUT, s) if w for z in (w, re.sub(LINK, '', w))}

    known, verbs, whole, rest = squeeze(f'{tip} {about}')[0], stems(f'{tip} {about}'), words_of(f'{tip} {about}'), words_of(other)
    clear, strange, hit, odd = False, False, False, False
    for w in filter(None, re.split(CUT, said)):
        if w == '그대로':          # '그대로 진행하세요'와 '그대로 두세요'에 모두 쓴다. 뒤의 말로 안다
            clear, odd = clear or w in lead(tip), odd or w not in lead(tip) and not re.search('진행|추천|제안|반영|승인', said)
            continue
        if w in ('모두', '전부', '다') and w not in tip and re.search(r'[가-힣]만(?=\s)|\d\s?학년', tip):          # 담임만 하자는 추천에 '모두 합시다'
            odd = True
            continue
        if re.fullmatch(f'(?:{GO}{SOFT}*)+|{EASY}', w, re.I) or same_verb(w, verbs) or re.match('[않말맙마]', w) and re.search('지 ?[않말]', lead(tip)) or any(re.fullmatch(f'(?:{look}){TAIL}', w) for look in DOES.values() if re.search(look, tip)):
            clear = True
            continue
        root = re.sub(LINK, '', w)
        parts = [z for z in (w, root, re.sub(f'(?:하|되)?{TAIL}$', '', root)) if z]
        if any(z in whole or len(z) > 1 and squeeze(z)[0] in known for z in parts):
            z = root if len(root) > 1 else w
            hit |= len(z) > 1 and z in tip and (short or z not in other) and other.count(z) <= tip.count(z)          # '고운말 주간과 욕설없는 주간 가운데'의 주간은 어느 쪽인지 알려 주지 않는다
        elif re.fullmatch(LINK, w):
            continue
        elif any(z in rest or len(z) > 1 and z in other for z in parts) or same_verb(w, stems(other)):
            strange = True
        else:
            odd = True
    if strange:
        return '섞임' if hit or odd else '다른 쪽'
    return '' if odd else '예' if clear or hit or FACT.search(said) else ''


def assents(said, tip, about=''):
    """적으신 말이 모두 추천대로 하자는 말인가. 모르는 낱말이 하나라도 있으면 아니다."""
    return reading(said, tip, about) == '예'


def stance(q, programs=()):
    """적으신 답이 추천을 '따름', '다름'인가. 도구가 뜻을 읽지 못하면 '모름', 아직 답이 없으면 빈 글. '네, 그대로 두세요'는 옮기자는 추천과 다른 답이고, '숲부로 옮겨 주세요'는 '숲부로 옮긴다'를 따른 것이다.
    programs는 물음에 나온 사업들이다. 없으면 물음의 글에서 이름을 찾는다."""
    said, tip, ask = (str(q.get(k) or '').strip() for k in ('답', '추천', '물음'))
    bare, whole = (re.sub('[^0-9A-Za-z가-힣ㅇㅋ]', '', s) for s in (said, tip))
    if not said:
        return ''
    head = lead(tip)
    push = bool(re.search('지 ?[않말]|안 한다', head) and re.search('합시다|하죠|하시죠|해주|하세요|합니다', bare) and re.fullmatch(f'(?:{GO}|{SOFT})+', bare) and not re.search('그렇게|추천|그대로|이대로', bare))          # 하지 말자는 추천에 '네, 합시다'
    if agreed(said) or bare == whole or not push and re.fullmatch(f'(?:{GO}{SOFT}*)+', bare, re.I):
        return '따름'
    if LATER.search(said) and not re.search('지 ?[않말맙마]', said) and (LATER.search(tip) or '언제' in ask and re.search('뒤|후에|다음|나오면|되면|지면', tip)):
        return '따름'
    said, tip, ask, head = (NEXT.sub(' ', re.sub(r'(?<!\d)(\d)(?=\s?[,·]\s?\d\s?학년)', r'\1학년', s+' ')).strip() for s in (said, tip, ask, head))          # '3, 5학년'은 두 학년이다
    names, pick = called(ask, programs), weighs(ask) and not re.search('둘 다|모두|두 사업', head)
    left = [group for group in names if not any(spots(tip, w) for w in group)] if pick else []          # 둘 가운데 고르는 물음에서 추천이 고르지 않은 쪽
    left = left if len(left) < len(names) else []
    plain, advice, scope, head = (without(s, [w for group in names*(not left) for w in group]) for s in (said, tip, ask, head))
    plain = re.sub(r'(\S*[^지\s])\s?(?:말고|대신|아니라|아니고)\s+(?=\S)', lambda m: m[0] if squeeze(re.sub(LINK, '', m[1]))[0] in squeeze(tip)[0] else ' ', plain)          # '하늘부 말고 숲부로'는 숲부로 옮기자는 추천을 따른 것이다
    (did, didnt), (does, dont) = acts(plain), acts(head)
    these = plain.split()          # 추천에 적힌 말을 빼고 본다. '뺀다'에 '빼세요', '검토한다'에 '검토합시다'는 따르신 것이다
    rest = ' '.join(w for k, w in enumerate(these) if k and these[k-1] in ('안', '못') or w not in head and not same_verb(w.strip('.,!~'), stems(head)))
    agree, no = meant(scope, advice, pick), NAY.search(plain) if not LATER.search(plain) else None
    never = bool(re.fullmatch('아니[요오]|아뇨', bare))
    refused = {m[1] for m in re.finditer(r'([가-힣]+)지(?:는|도|를)?\s?[않말못]', head)}
    if did & dont-does or refused and not no and any(same_verb(w, refused) for w in re.split(CUT, plain)):          # 합치지 말자는 추천에 '합쳐 주세요'
        return '다름'
    mine, tips = facts(plain), facts(head)
    extra = {w for w in mine-tips if w not in squeeze(agree)[0] and not (w in facts(tip) and did & does and not re.search(re.escape(w)+'에서', squeeze(ask)[0]))}          # 덧붙인 문장에만 나온 부서는, 하자는 말을 함께 적으셨을 때만 따르신 것이다
    if re.search(r'(?<![가-힣])하지\s?[않말]|(?<![가-힣])안\s?한다', head) and not does | dont:          # '학예회를 할까요?'에 하지 말자고 추천했다
        return '모름' if extra or LATER.search(plain) else '따름' if no else '다름' if re.search('(?<![가-힣])(?:합|하|해|할)', plain) else '모름'
    if dont and not does-{'둠'} and not extra and (never or (no or KEEP.search(plain)) and (didnt & dont or KEEP.search(plain) and did <= {'둠'})):          # 하지 말자는 추천에 '하지 마세요', '그대로 두세요'
        return '따름'
    if NAY.search(rest if not didnt & does else plain) and not NAY.search(head):
        return '모름' if re.search('[나가]요', ask) and '까' not in ask and not (didnt & does or did or extra) else '다름'          # '정해졌나요?'에 '아직 안 정해졌습니다'는 거절이 아니다
    if extra:
        return '모름' if {sort_of(w) for w in extra} <= {sort_of(w) for w in mine & tips}-{'부서'} else '다름'          # '1학기는 바쁘니 2학기에 합시다'
    if HEDGE.search(' '.join(w for w in rest.split() if w not in advice)):
        return '모름'
    if KEEP.search(head) and not tips and KEEP.search(plain) and not did-{'둠'} and all(KEEP.search(w) or re.fullmatch(f"(?:{DOES['둠']}){TAIL}|{EASY}|(?:{GO}{SOFT}*)+", w) for w in re.split(CUT, plain) if w):          # 지금처럼 하자는 추천에 '그대로 두세요'
        return '따름'
    read = reading(plain, advice, agree, scope, pick or bool(agree))
    part = any(k in ('학년', '월', '학기') and 0 < sum(sort_of(w) == k for w in mine) < sum(sort_of(w) == k for w in tips) for k in map(sort_of, mine))          # 추천은 두 학년인데 한 학년만 적으셨다
    part |= any((a in plain) != (b in plain) for a, b in re.findall(r'([가-힣]{2,})(?:와|과|하고)\s+([가-힣]{2,}?)(?:이|가|은|는|을|를|에|에서|으로|로|도|의)?(?=\s)', head))          # '담임과 전담이 함께 한다'에 '담임이 합시다'
    few = len(programs) > 1 and not pick and '합침' not in does and 0 < sum(any(spots(said, w) for w in group) for group in names[:len(programs)]) < len(programs)          # 두 사업을 옮길지 여쭈었는데 하나만 부르셨다
    if read in ('다른 쪽', '섞임'):
        return '다름' if read == '다른 쪽' else '모름'
    ours, theirs = (sides(scope, s) if pick else set() for s in (head, plain))
    if ours and theirs and theirs != ours:          # '비대면으로 한다'에 '대면으로 합시다', 때에 따라 둘 다 하자는 추천에 한쪽만
        return '모름' if ours & theirs else '다름'
    push |= bool(did and does) and not did & does          # '줄인다. 대신 협의 시간을 늘린다'에 '늘립시다'
    return '따름' if not (part or few or push or never) and (read or re.match(f'{GO}{SOFT}*(?![가-힣])', said, re.I) and not NAY.search(plain) and not did-does-acts(scope)[0]) else '모름'          # '승인합니다. 이름만 바꿔 주세요'는 하나를 더 부탁하신 것이다


def follows(q, programs=()):
    """추천을 따르신 답인가. '네', '승인', '좋습니다'라고만 하시거나 추천을 조금 달리 적기도 하신다."""
    return stance(q, programs) == '따름'


def nameless(table, q):
    """옮기거나 합치자면서 어느 사업인지 적지 않은 물음인가"""
    tip = str(q.get('추천') or '')
    return bool(re.search('옮긴다|옮깁|옮기자|합친다|합칩|합치자', tip) and not re.search('그대로|지금처럼|둔다|두고', tip) and not named_in(table, q)
                and not any(squeeze(d['이름'])[0] in squeeze(f"{q['물음']} {tip}")[0] for d in table.get('부서', []) if not d.get('범위')))


def loose_ends(table):
    """적어 놓고 매듭짓지 않은 것."""
    out, fixed = [], {r.get('사업') for r in table.get('고침', [])}
    asked = squeeze(' '.join(str(v) for q in table.get('정할것', []) for v in q.values()))[0]

    def open_(x):       # 옮기지도 묻지도 않았나
        return x.get('새부서') in ('', None, x['부서']) and squeeze(x['이름'])[0][:6] not in asked and (x['번호'] or '-') not in asked

    def group(title, rows):
        if rows:
            out.append(f"{title} {len(rows)}건: {', '.join(rows[:25])}")

    def team(x):            # 계획서의 부서가 아닌 팀이나 직무. '교육지원1'과 '교육지원2'는 한 팀이다
        who = re.sub(r'\(.*|\d.*', '', str(x.get('담당') or '')).strip()
        return who if who and table.get('부서') and not any(in_charge(d['이름'], x['담당']) for d in table['부서']) else None

    told = {who for x in table['사업'] if goal(x) == x['부서'] and (who := team(x)) and squeeze(who)[0] in squeeze(x.get('이유') or '')[0] and re.search('둔다|두고|두기|둠', x['이유'])}          # 한 사업에 그 팀의 자리를 두는 까닭을 적었으면 다른 사업에는 되묻지 않는다
    others = defaultdict(list)
    for x in table['사업']:
        if (open_(x) and elsewhere(x.get('담당'), x['부서'], [d['이름'] for d in table.get('부서', [])] or dept_names(table))
                and not re.search('담당|둔다|두고', x.get('이유', '')) and team(x) not in told):
            others[x['담당'][:14], x['부서']].append(x['번호'] or x['이름'])
    # 부서가 아닌 팀이나 직무의 사업이 여기저기 흩어져 있으면, 그대로 두더라도 한 번은 물어야 한다
    spread = defaultdict(list)
    for x in table['사업']:
        who = re.sub(r'\(.*', '', x.get('담당', '')).strip()
        if who and table.get('부서') and not any(in_charge(d['이름'], who) for d in table['부서']) and team(x) not in told:
            spread[who].append(x)
    for who, xs in spread.items():
        count = Counter(x['부서'] for x in xs)
        if any(squeeze(who)[0] in (s := squeeze(q.get('물음') or '')[0]) and re.search('맡|자리|부서|팀|둘까|옮', s.replace(squeeze(who)[0], '')) for q in table.get('정할것', [])) or 2*sum(bool('-' in x['번호'] and re.search(rf"(?<![\d-]){re.escape(x['번호'])}(?![\d-])", asked)) or squeeze(x['이름'])[0][:8] in asked for x in xs) > len(xs):          # 그 이름이 다른 물음에 한 번 나온 것은 물은 것이 아니다
            continue
        if len(count) == 1 and len(xs) > 3:
            out.append(f"'{who}'이(가) 실제로 맡은 사업 {len(xs)}개가 모두 {xs[0]['부서']}에 있습니다. 그대로 두면 한 사업의 이유에 그 이름과 함께 '자리를 둔다'고 적고, 자리를 옮길 만하면 정할것 하나로 물으세요.")
        if len(xs) >= 3 and len(count) > 1:
            out.append(f"'{who}'이(가) 실제로 맡은 사업 {len(xs)}개가 {', '.join(f'{d} {n}개' for d, n in count.items())}에 있습니다. 여러 부서 일을 돕는 팀이면 자리를 두고 한 사업의 이유에 팀 이름과 함께 '자리를 둔다'고 적으세요. 맡은 일을 통째로 하는 곳이면 자리를 어떻게 할지 정할것 하나로 물으세요.")
    known = {squeeze(n)[0] for n in dept_names(table)} | {'', *EVERYONE}
    group('정할것의 부서 칸에 부서 목록에 없는 이름(여러 부서에 물으려면 이름을 쉼표로 잇는다. 비우면 선생님께 묻는 것이 되어 부서에는 가지 않는다)', [
        f'{n}({w.strip()})' for n, q in numbered(table, '정할것') for w in str(q.get('부서', '')).split(',') if squeeze(w)[0] not in known])
    group("고침의 '알릴부서'에 부서 목록에 없는 이름(쉼표로 잇고, 모두에게 알리려면 '전체'라고 적는다)", [
        f'{n}({w.strip()})' for n, r in numbered(table) for w in str(r.get('알릴부서') or '').split(',') if squeeze(w)[0] not in known])
    group('실제 담당이 지금 부서와 다른데 결정이 없는 것. 옮기거나, 둘 까닭을 이유에 적거나, 정할것에 넣는다.', [
        f"{who}가 {dept}에 {len(rows)}개({', '.join(rows[:6])}{' …' if len(rows) > 6 else ''})" for (who, dept), rows in others.items()])
    group('학교 의견은 적었는데 고침도 정할것도 없는 사업(하지 않기로 했으면 이유에 적는다)', [
        x['번호'] or x['이름'] for x in table['사업'] if x.get('의견') and x['번호'] not in fixed and open_(x) and x.get('판정') == '그대로'
        and not x.get('이유')])
    for n, q in numbered(table, '정할것'):
        both = len(set(re.findall(r'(?<![\d-])\d+(?:-\d+){2,}(?![\d-])', q['물음']))) > 1 and hers(q) and not re.search('새 ?부서|부서를|합치|합칠|하나로|가운데|중에|어느 (?:쪽|것|사업)|함께|나란히', q['물음'])          # 새 부서와 거기 넣을 사업, 합칠 두 사업, 둘 가운데 하나를 고르는 것은 한 물음이다
        if len(q['물음']) > 170 or q['물음'].count('?') > 2 or both:
            out.append(f'정할것 {n}: 한 물음에 결정이 여럿 묶였습니다. 답을 따로 적을 수 있게 나누세요.')
    if long_ := [str(n) for n, q in numbered(table, '정할것') if len(str(q.get('이유') or '')) > 160]:
        out.append(f"이유가 긴 정할것 {', '.join(long_)}. 선생님이 한눈에 읽게 두 문장쯤으로 줄이고, 근거를 늘어놓은 것은 살필것의 결정이나 고침의 '왜'에 두세요.")
    if tucked := [str(n) for n, q in numbered(table, '정할것') if re.search('(?:함께|같이|더|따로) ?(?:정할|정해|여쭐|여쭙|물을) ?(?:것|일|주)', f"{q.get('이유') or ''} {q.get('추천') or ''}")]:
        out.append(f"이유나 추천에 다른 결정을 끼워 넣은 정할것 {', '.join(tucked)}. 답을 적을 칸이 없습니다. 물음을 나누거나, 부서가 답할 것이면 그 부서로 돌리세요.")
    if bare := [str(n) for n, q in numbered(table, '정할것') if hers(q) and not str(q.get('추천', '')).strip() and not q.get('답')]:
        out.append(f"추천이 빈 정할것 {', '.join(bare)}. 선생님이 정할 것에는 추천과 까닭을 적고, 부서가 답할 것이면 '부서'를 적고, 인원이나 예산을 적어 달라는 부탁은 메모로 돌리세요.")
    if vague := [str(n) for n, q in numbered(table, '정할것') if hers(q) and nameless(table, q)]:
        out.append(f"옮기거나 합치자는데 어느 사업인지 적지 않은 물음 {', '.join(vague)}. 사업 번호나 이름을 그대로 적으세요. 그래야 추천과 다르게 정하셨을 때 남은 옮기기를 찾을 수 있습니다.")
    if later := [str(n) for n, q in numbered(table, '정할것') if hers(q) and re.match(r'\s*(이번에는|올해는)?\s*그대로 (?:둔|두)', str(q.get('추천', '')))]:
        out.append(f"추천이 '그대로 둔다'인 물음 {', '.join(later)}. 지금 정하지 않아도 되는 것이면 빼고 살필것에 까닭을 적으세요.")
    if (mine := sum(map(hers, table.get('정할것', [])))) > 8:
        out.append(f"선생님이 정할 것이 {mine}개입니다. 일곱 개 안팎이 알맞습니다. 자료로 답이 나오는 것은 빼고, 부서가 답할 것은 '부서' 칸을 채우고, 새 부서와 거기에 넣을 사업처럼 함께 정할 것은 한 물음으로 묶으세요.")
    copied = []
    for n, r in numbered(table):
        if r.get('작업') not in ('바꾸기', '칸', '넣기', '행 넣기'):
            continue
        lost = [a for a in amounts(r.get('지금')) if re.sub(r'[\d,.]', '', a) not in [re.sub(r'[\d,.]', '', b) for b in amounts(r.get('바꿀'))]]
        if lost and r['작업'] == '바꾸기':
            out.append(f"고침 {n}: 바꾸면 사라지는 수 {', '.join(lost)}. 의무 시간이나 횟수면 남기세요.")
        if not re.search('협의|우리 학교|정했|확인했', r.get('왜', '')) and not (r.get('갈래') == '의무' and re.search('모든 (?:초등)?학교|전체 학교|모든 초|전 ?초등|학교별|학교마다|의무', str(r.get('원문') or ''))):
            copied += [f'{n}({a})' for a in amounts(r.get('바꿀')) if a in amounts(r.get('원문')) and a not in amounts(r.get('지금'))]
            copied += [f'{n}({a})' for a in SCOPE.findall(str(r.get('바꿀') or '')) if a not in str(r.get('지금') or '') and r.get('쪽')]
    group("교육청 문서의 수를 그대로 옮긴 고침(우리 학교도 그런지 확인해 '왜'에 적고, 모르면 메모로 물으세요)", copied)
    return out


def by_task(table, tasks):
    """주요업무의 과제 쪽에서 본다. 없는 번호, 여러 부서에 흩어진 과제, 어느 사업에도 잇지 않은 과제."""
    owners = defaultdict(list)
    for x in table['사업']:
        for c in x.get('과제', []):
            owners[c].append(goal(x))
    out = []
    if wrong := [f"{x['번호'] or x['이름']}({c})" for x in table['사업'] for c in x.get('과제', []) if tasks and c not in tasks]:
        out.append(f"주요업무 차례에 없는 과제 번호를 이은 사업 {len(wrong)}건: {', '.join(wrong[:20])}")
    def shares(x, c):       # 사업 이름과 과제 이름에 함께 든 가장 긴 낱말의 길이
        return max((len(w) for w in cores(x['이름']) if w in squeeze(tasks.get(c, ''))[0]), default=0)

    far = [f"{x['번호']} {x['이름'][:20]}: {x['과제'][0]} {tasks.get(x['과제'][0], '')[:20]} → {best} {tasks[best][:24]}" for x in table['사업'] if len(x.get('과제') or []) > 1
           and shares(x, best := max(x['과제'], key=lambda c, x=x: shares(x, c))) > max(2, shares(x, x['과제'][0]))]
    if far:
        out.append("과제의 첫째보다 이름이 더 가까운 과제가 있는 사업. 앞쪽 표와 부서 파일에는 첫째 번호가 쓰이니 차례를 보세요. 차례를 바꾸면 --codes를 다시 돌립니다.\n"+'\n'.join('      '+s for s in far[:12]))
    for c, names in owners.items():
        if len(names := list(dict.fromkeys(names))) > 2:
            out.append(f"과제 {c} {tasks.get(c, '')}을(를) 부서 {len(names)}곳이 나눠 맡고 있습니다({', '.join(names)}). 주관 부서와 겹치는 연수·주간을 보세요.")
    return out


ASKED = '살필것.json'         # 결정이 빈 살필것을 판정 파일 꼴로 적어 두는 파일. 사업표 곁에 만든다


def unseal(table):
    """고침이 있어 도구가 저절로 닫아 둔 살필것을 다시 연다. 그 고침이 빠지거나 제외되었을 수 있으니 검사할 때마다 새로 본다."""
    for c in table.get('살필것', []):
        if c.pop('저절로', None):
            c['결정'] = ''


def unsettled(table, path):
    """재분배 후보와 학교 의견 가운데 결정이 빈 것. path에 판정 파일 꼴로 적어 두어 '결정'만 채워 합칠 수 있게 한다. 이미 채워 둔 결정은 지우지 않는다."""
    done = defaultdict(list)          # 표의 줄 -> 그 줄의 부서나 이름을 고치는 고침. 제외하신 것, 메모, 과제 번호만 맞춘 것은 세지 않는다
    for r in table.get('고침', []):
        if r.get('작업') in ('칸', '바꾸기', '행 지우기') and apply.approved(r, True) and CODES not in (r.get('판정파일') or '').split('/'):
            done[re.sub(r',.*', '', str(r.get('위치') or ''))].append(r)

    def answers(r, what):       # 어긋났다고 한 부서나 번호를 고치는가
        m = re.search(r'(?:본문은 (.+?), )?표\[[^\]]*\](?:는 ([^.]+)|에는 번호가 (\S+?)로)', what)
        return r['작업'] == '행 지우기' or any(spots(str(r.get(k) or ''), w) for k in ('지금', '바꿀') for w in (m.groups() if m else ()) if w)

    unseal(table)
    for c in table.get('살필것', []):           # 표의 그 줄을 고치는 고침이 이미 있으면 다시 적지 않아도 된다
        if not str(c.get('결정', '')).strip() and (rows := re.findall(r'표\[(\d+/\d+#[\d.]+:\d+)', c.get('무엇', ''))) and all(any(answers(r, c['무엇']) for r in done[w]) for w in rows):
            c['결정'], c['저절로'] = '고침: 앞쪽 표의 그 줄을 고침', True
    left = [(n, c) for n, c in enumerate(table.get('살필것', []), 1) if not str(c.get('결정', '')).strip()]
    if not left:
        return []
    if path.exists() and (wrong := read_part(path)[1]):
        raise Problem('\n'.join(wrong))
    data = load_json(path) if path.exists() else {'_설명': "'결정'에 옮김, 고침, 메모, 참고, 정할것, 두기로 함(까닭) 가운데 하나를 적어 판정 파일과 함께 합친다."}
    kept = [c for c in data.get('살필것') or [] if str(c.get('결정') or '').strip()]
    have = {squeeze(c['무엇'])[0] for c in kept}
    blank = [{'무엇': c['무엇'], '어디서': c.get('어디서', ''), '결정': ''} for _, c in left if squeeze(c['무엇'])[0] not in have]
    save_json(path, {**data, '살필것': kept+blank})
    return [f"결정이 빈 살필것 {len(left)}건. 모두 {path.name}에 옮겨 적었습니다. 하나마다 '결정'에 옮김, 고침, 메모, 참고, 정할것, 두기로 함(까닭) 가운데 하나를 채워 판정 파일과 함께 --merge 하세요."
            + f' 그 가운데 {len(left)-len(blank)}건은 채워 두었으니 합치기만 하면 됩니다.'*(len(blank) < len(left))
            + ''.join(f"\n      {n}. {c['무엇']}" for n, c in left[:10])+f'\n      … 나머지 {len(left)-10}건은 그 파일에 있습니다.'*(len(left) > 10)]


LAWFUL = re.compile('장애인식|장애인권|아동학대|성희롱|성폭력|성매매|가정폭력|학교폭력|생명존중|자살|응급처치|심폐소생|개인정보|청렴')          # 법에 이름이 있는 교육


def old_words(table, pages, tasks):
    """'○○교육'이라는 이름이 주요업무에 한 번도 나오지 않는 사업. 과제의 말이 바뀌었을 수 있다."""
    whole, out = ''.join(pages), []
    for x in table['사업']:
        for w in re.findall(r'[가-힣A-Za-z·]{2,}교육', x['이름']):
            key = squeeze(w)[0]
            if len(key) >= 5 and key not in whole and key.removesuffix('교육') not in whole and not LAWFUL.search(key):
                near = ', '.join(f'{c} {tasks[c]}' for c in x.get('과제', []) if c in tasks)
                out.append(f"{x['번호']} {x['이름']}: '{w}'이라는 말이 새 주요업무에 없다. 새 과제의 말로 이름을 바꿀지 맡은 부서에 묻는다".strip()+f" (이은 과제: {near})"*bool(near))
    return list(dict.fromkeys(out)) if pages else []


# 초등학교 계획서에 자리가 없어도 되는 과제
NOT_OURS = re.compile('유치원|유아|중학교|고교|고등|특성화|마이스터|사학|공무원|노사|평생|학원|비영리|농촌유학|홍보|행정서비스|학급당|재구조화|공간 전환|'
                      '정책 연구|정책에 참여|유보통합|특수학교|학교 조성|복합시설|교육공무직|신청사')


def homeless(table, tasks):
    """이은 사업이 하나도 없는 초등 과제."""
    owned = {c for x in table['사업'] for c in x.get('과제', [])}
    return [f'이은 사업이 없는 과제: {c} {name}' for c, name in tasks.items() if owned and c.count('-') == 2 and c not in owned and not NOT_OURS.search(name)]


AUTO = review.AUTO


SUBJECT = re.compile(r'((?:[가-힣A-Za-z]+\s?[·,]\s?)*[가-힣A-Za-z]+)\s?(?:예방\s?)?(?:교육|수업|예방|인식)')          # 과제 이름에서 무엇을 가르치라는 말인가


def subjects_of(name):
    """과제 이름에 든 교육의 주제. '체험 중심 평화·통일, 독도, 해양영토교육 확대'면 평화, 통일, 독도, 해양영토다."""
    out = [re.sub('의$', '', w.removeprefix('학교') if len(w) > 3 else w) for part in re.split(r'\s및\s|(?<=[가-힣])[와과]\s', name) if (m := SUBJECT.search(part)) for w in re.split(r'\s?[·,]\s?', m[1])]
    return [w for w in dict.fromkeys(out) if len(w) > 1 and not re.search('는$|된$|(?<!북)한$', w) and not re.fullmatch('서울|학교|초등학교|공|평생|의무|필수|맞춤형|현장|특색|기초|기반|미래|중심|교원|학생|유아|직업|대안|외국어', w)]


def unmet(table, tasks, book):
    """과제는 이었는데 과제 이름에 든 주제가 이은 사업의 글에도 고침에도 없는 것. 이름이 두 가지를 묶은 과제에서 하나를 놓치기 쉽다."""
    whole = {}
    for x in table['사업']:
        k = x['번호'] or x['이름']
        whole[k] = squeeze(x['이름']+' '.join(text(p) for s, lo, hi in spans(x.get('범위')) for p in book.tops(s)[lo:hi]))[0]
    for r in table['고침']:
        if r.get('사업') in whole and apply.approved(r, True):
            whole[r['사업']] += squeeze(f"{review.new_text(r)} {r.get('원문', '') if r.get('작업') == '참고' else ''}")[0]
    asked, out = squeeze(' '.join(str(v) for key in ('정할것', '고침') for q in table.get(key, []) if key == '정할것' or not q.get('사업') for v in q.values()))[0], []
    for c, name in tasks.items():
        mine = [x['번호'] or x['이름'] for x in table['사업'] if c in x.get('과제', [])]
        for w in subjects_of(name) if c.count('-') == 2 and mine else ():
            if not any(w in whole[k] for k in mine) and w not in asked:
                other = [k for k in whole if w in whole[k]]
                out.append(f"과제 {c} {name}: '{w}'이(가) 이은 사업({', '.join(mine[:4])})의 글에도 참고에도 없다"+(f". {', '.join(other[:3])}에는 나온다" if other else ''))
    return out


def suggest(table, pages, tasks, book=None):
    """그냥 지나치기 쉬운 것을 살필것에 한 줄씩 적는다. 풀린 것은 결정이 비어 있을 때만 뺀다."""
    def key(s):         # 뒤에 붙인 이은 과제나 계획서의 주소가 달라져도 같은 물음이다
        return squeeze(re.sub(r"\s*\(이은 과제: .*\)$|'이\(가\) 이은 사업.*$| \(대상: .*$| ← 계획서.*$", '', s))[0]

    where = tasks and task_pages(pages, tasks)
    dues = [f'횟수나 의무가 적혔는데 쓰지 않은 줄: {s}' for s in (review.unused_dues(table, pages, where, OTHER_SCHOOLS, book) if where and any(x.get('과제') for x in table['사업']) else [])]
    found = {key(s): s for s in old_words(table, pages, tasks)+homeless(table, tasks)+(unmet(table, tasks, book) if book else [])+dues}
    table['살필것'] = [c for c in table.get('살필것', []) if c.get('어디서') != AUTO or c.get('결정') or key(c['무엇']) in found]
    have = {key(c['무엇']) for c in table['살필것']}
    table['살필것'] += [{'무엇': s, '어디서': AUTO, '결정': ''} for k, s in found.items() if k not in have]


def too_long(over):
    """한 쪽에 맞춘 사업이 글을 넣어 넘치면 표가 다음 쪽으로 밀린다. 반영하기 전에 줄일 수 있게 어림해 준다."""
    few = [f'{k}({n}줄)' for k, n in over.items() if n <= 12]
    return [f"다음 쪽으로 넘칠 듯한 사업 {len(few)}개(어림이다). 넣은 글을 괄호만큼 줄이거나 있는 문장에 합쳐 두면, 반영한 뒤 되돌아와 고치는 일이 준다. {', '.join(few)}"] if few else []


WAY = re.compile('강화|확대|활성화|내실|늘[리려린인]|맞춤형?|다양[한하]|적극|지속|넓[혀히힌]|꾸준|중심|활용|개발|연계|체계')          # 방향을 말하는 낱말
DEFINITE = re.compile(r'\d|매[년월주일회]|학기|분기|월(?![가-힣])|주간|전교생|모두|모든|전체|담임|부장|희망|직원|학부모|가정통신문|때(?:마다|에|는)|뒤에|전에')


def too_much(table):
    """본문은 꼭 바뀌어야 하는 것만 고친다. 많이 고칠수록 선생님이 볼 것이 묻힌다."""
    old = [x for x in table['사업'] if x.get('범위')]
    body = [r for r in table.get('고침', []) if r.get('작업') not in ('메모', '참고')]
    body = [r for r in body if not only_dates(r) and r.get('갈래') not in ('이름', '오류', '옮김')]          # 틀린 것을 바로잡는 고침은 많아도 된다
    changed, must = {r.get('사업') for r in body} & {x['번호'] or x['이름'] for x in old}, sum(r.get('중요') == '꼭' for r in body)
    out = []
    if len(old) >= 20 and len(changed) > .6*len(old):
        soft = [str(n) for n, r in numbered(table) if r.get('작업') in ('넣기', '바꾸기') and r.get('중요') != '꼭' and r.get('쪽')]
        out.append(f"사업 {len(old)}개 가운데 {len(changed)}개의 본문을 고칩니다. '권장' 가운데 대상·횟수·시기·방법·이름이 바뀐 것이 아니면 빼거나 '참고'로 돌리세요."
                   + (f" 먼저 볼 것(교육청 근거로 넣은 권장): 고침 {', '.join(soft[:40])}" if soft else ''))
    kinds = defaultdict(list)
    for n, r in numbered(table):
        if any(r is o for o in body) and r.get('작업') in ('바꾸기', '넣기', '칸', '행 넣기') and r.get('사업') in changed and r.get('갈래') in ('새 과제', '방법'):          # 교육청이 바꾼 대상·횟수·시기는 권장이어도 본문을 고친다
            kinds[r['사업']].append((n, r))
    if soft := {k: some for k, v in kinds.items() if (some := [t for t in v if t[1].get('중요') != '꼭'])}:
        out.append(f"교육청이 권장하는 새 과제나 방법을 본문에 바로 넣는 사업 {len(soft)}개. 본문은 두고, 넣을 문장을 적은 메모로 그 자리에서 할지 물으세요. 우리 학교가 하기로 정한 것이면 갈래를 '학교'로 하고 '왜'에 정한 자리를 적습니다. "
                   + ', '.join(f"{k}(고침 {' '.join(str(n) for n, _ in v)} {'·'.join(dict.fromkeys(str(r.get('갈래')) for _, r in v))})" for k, v in list(soft.items())[:40]))
    if wish := [str(n) for n, r in numbered(table) if any(r is o for o in body) and r.get('갈래') == '학교' and re.search('필요하|부족|아쉽|아쉬|건의|바란다|바람|좋겠|희망함', str(r.get('왜') or ''))
                and not re.search('기로|늘린다|늘릴|확대|정함|정했|정한|결정|예정|강화', str(r['왜']))]:
        out.append(f"학교가 정한 것이 아니라 누가 낸 의견으로 보이는 고침: {', '.join(wish[:20])}. 정할것이나 메모로 묻거나, 하기로 정한 자리를 '왜'에 적으세요.")
    vague = [f"{n} '{one_line(said)[:34]}'" for n, r in numbered(table) if any(r is o for o in body) and r.get('갈래') == '학교' and r.get('작업') in ('바꾸기', '넣기', '칸', '행 넣기') and not r.get('따라')
             and WAY.search(squeeze(said := str(r.get('바꿀') or ''))[0]) and not DEFINITE.search(said)]
    if vague:
        out.append(f"학교가 정했다고 넣는 문장 가운데 누가, 언제, 몇 번이 없고 방향만 있는 것 {len(vague)}건: {', '.join(vague[:20])}. 부서가 할 일이 달라지지 않는 글이면 본문은 두고, 무엇을 어떻게 할지 메모로 물으세요.")
    if maybe := [str(n) for n, r in numbered(table) if r.get('작업') not in ('메모', '참고') and re.search('검토한다|검토함|신청할 수 있다', str(r.get('바꿀', '')))]:
        out.append(f"본문에 '검토한다'고 적는 고침 {len(maybe)}건({', '.join(maybe[:20])}). 신청하면 쓸 수 있는 지원은 '참고'로 부서에만 알리고, 하기로 답을 받은 것만 본문에 넣으세요.")
    if len(body) >= 40 and must > .5*len(body):
        out.append(f"고침 {len(body)}건 가운데 {must}건이 '꼭'입니다. '꼭'은 그대로 두면 틀리거나 어기게 되는 것(의무, 교육청이 바꾼 이름·대상·횟수·시기, 뚜렷한 오류)에만 붙여야 선생님이 먼저 볼 것을 가릴 수 있습니다.")
    return out


CODES = '(과제 번호)'          # --codes가 넣은 고침의 '판정파일'. 사업에 이은 과제가 곧 근거다


def baseless(table):
    """갈래와 근거가 맞지 않는 고침."""
    school = '평가|협의|설문|의견|업무분장|부서|조직|학사일정|정할 ?것|특색|중점|총괄표|시수표|교육과정|발전 ?계획|선생님|학교장'
    rows = [(n, r) for n, r in numbered(table) if r.get('작업') not in ('메모', '참고') and CODES not in (r.get('판정파일') or '').split('/')]
    away = [str(n) for n, r in rows if r.get('갈래') in KINDS[:8] and not r.get('쪽') and not re.fullmatch(r'[\d\s,.·~-]+', str(r.get('바꿀') or '-')) and not re.search('자료 밖 지식|'+school, r.get('왜', ''))]
    home = [str(n) for n, r in rows if r.get('갈래') == '학교' and not re.search(school, r.get('왜', ''))]
    return ([f"의무나 과제가 생겼거나 대상·횟수·시기·방법·금액·이름이 바뀌었다는데 근거가 없는 고침 {', '.join(away[:30])}. PDF 쪽과 원문을 적으세요. 우리 학교 자료가 근거면 쪽은 비우고 '왜'에 그 자료의 이름(학사일정, 2학기 협의록)을, 자료에 없이 아는 사실이면 '자료 밖 지식, 담당 확인'이라고 적습니다."] if away else []) + (
        [f"갈래가 '학교'인데 어느 자료에서 정한 것인지 적지 않은 고침 {', '.join(home[:30])}."] if home else [])


def group_codes(table, tasks, origin):
    """다 고친 뒤의 묶음 제목이 새 주요업무의 과제인데, 그 아래 사업에 이은 과제와 다른 것."""
    out, here = [], {'{}/{}'.format(*at): p for p, at in origin.items()}
    for x in table['사업']:
        p = here.get(str(x.get('제목묶음')))
        title = squeeze(text(p))[0] if p is not None and p.getparent() is not None else ''
        code = next((c for c, name in tasks.items() if c.count('-') == 2 and squeeze(name)[0] in title and re.search(rf'(?<![\d-]){c}(?![\d-])', text(p))), '') if title else ''
        if code and x.get('과제') and code not in x['과제']:
            out.append(f"{x['번호']} {x['이름'][:24]}: 묶음 제목은 {code} {tasks[code]}인데 이은 과제는 {', '.join(x['과제'])}입니다. 과제를 다시 보거나, 번호 체계를 어떻게 할지 정할것에 넣으세요.")
    return out


def place_words(book, where):
    """그 주소를 알아볼 말. 표면 그 줄의 앞쪽 칸, 문단이면 앞머리."""
    where = str(where or '')
    try:
        if '#' in where:
            _, tbl, tc = resolve(book, where)
            (_, _, _, r, c), grid = address(where), cells_of(tbl)
            r = r or 0
            row = [cell_text(q, ' ') for (k, j), q in sorted(grid.items(), key=lambda g: (g[0][0] != r, g[0][1])) if k <= r < k+int(q.find(P+'cellSpan').get('rowSpan'))]          # 이 줄에서 시작하는 칸부터, 위에서 걸쳐 내려온 칸은 뒤에
            words = [masked(s, people(book))[:24] for s in row if s and not named_people(s)]
            head = next((cell_text(q, ' ') for (k, j), q in sorted(grid.items()) if k == 0 < r and c is not None and j <= c < j+int(q.find(P+'cellSpan').get('colSpan'))), '')
            if tc is not None and head and not re.search('[가-힣A-Za-z]', cell_text(tc, '')):            # 수만 적힌 칸은 줄 이름과 열 제목으로 부른다
                return '표 · '+' | '.join(s for s in words if re.search('[가-힣A-Za-z]', s))[:50]+f' · {masked(head, people(book))[:16]}'
            return '표 · '+' | '.join(words)[:70]
        return masked(spelled(nodes_at(book, where)[0]), people(book))[:50] if re.match(r'\d+/\d+', where) else where
    except (Problem, KeyError, IndexError):
        return ''


def twins(table, book):
    """같은 자리를 두 번 고치는 고침. 같은 행을 두 번 지우면 남겨야 할 다음 행까지 지워지고, '칸'은 그 칸을 고친 '바꾸기'를 덮는다."""
    places = defaultdict(list)
    for n, r in numbered(table):
        work, where = r.get('작업'), str(r.get('위치', ''))
        at = r.get('사업') if work == '새 사업' else (where, *(str(r.get(k)) for k in ('지금', '바꿀', '뒤에')))
        if work in ('행 지우기', '칸'):
            try:
                _, tbl, tc = resolve(book, where)
            except Problem:
                continue        # 없는 자리는 따로 알린다
            at = tc if work == '칸' else (tbl, address(where)[3])
        if work != '참고' and apply.approved(r, True):
            places[work, at].append(str(n))
    out = [f"고침 {', '.join(ns)}: 같은 자리의 '{work}'을(를) {len(ns)}번 적었습니다. 하나만 남기세요." for (work, _), ns in places.items() if len(ns) > 1]
    whole = {tc: ns for (work, tc), ns in places.items() if work == '칸'}
    for n, r in numbered(table):
        if not whole or r.get('작업') != '바꾸기' or not apply.approved(r, True):
            continue
        try:
            para = find_once(nodes_at(book, r['위치']), r['지금'], '')[0].para
        except (Problem, KeyError):
            continue
        out += [f"고침 {n}('바꾸기')과(와) {', '.join(whole[tc])}('칸'): 같은 칸을 따로 고칩니다. '칸'이 글을 통째로 갈아 '바꾸기'가 사라지니, '칸'의 '바꿀'에 합쳐 적고 '바꾸기'는 빼세요."
                for tc in para.iterancestors(P+'tc') if tc in whole]
    return out


def clipped(s, most=1500):
    """엑셀에 보일 지울 글. 너무 길면 얼마나 줄였는지 적는다."""
    return s if len(s) <= most else f'{s[:most]} …(모두 {len(s):,}자)'


def before_change(table, book):
    """고치기 전에만 알 수 있는 것. 지울 글, 바꾼 말 뒤에 붙은 조사가 어색해지는 곳."""
    def ends(s):        # 받침이 있으면 True, ㄹ 받침이면 'ㄹ'
        k = (ord(s[-1])-0xAC00) % 28 if s and '가' <= s[-1] <= '힣' else None
        return None if k is None else 'ㄹ' if k == 8 else k > 0

    pairs = {'은': True, '는': False, '이': True, '가': False, '을': True, '를': False, '과': True, '와': False}
    gone, joints, cut = {}, [], {}
    for n, r in numbered(table):
        try:
            nodes = nodes_at(book, r['위치']) if r.get('작업') in ('바꾸기', *FILLED) else []
            now, said = ('\n' if r.get('작업') == '칸' else ' ').join(filter(None, map(spelled, nodes))), flat(re.sub(r' …\(모두 [\d,]+자\)$', '', str(r.get('지금') or '')))
            if r.get('작업') in FILLED and (not said or said == flat(now) or len(said) > 900 and flat(now).startswith(said)):         # 칸을 붙여 적은 글도 칸마다 나눠 적는다
                r.update({'_채운지금': True} if r['작업'] == '칸' and not said else {})
                r['지금'] = clipped(now) or ('(빈 줄)' if all(map(blank, nodes)) else '(그림)')*(r['작업'] not in ('칸', '행 지우기'))
            if r['작업'] == '바꾸기':
                part, _, b = find_once(nodes, r['지금'], '')
                m = re.match('(은|는|이|가|을|를|과|와)(?![가-힣])|(으?로)(?=[\\s,.])', part.text[b:])
                last = ends(r['바꿀'].rstrip())
                bad = m and last is not None and (pairs[m[1]] != bool(last) if m[1] else (m[2] == '으로') != (last is True))
                if bad:
                    joints.append(f"고침 {n}: 바꾼 말 뒤의 조사가 맞지 않습니다. '{r['바꿀'].split()[-1]}{m[0]}'. 조사까지 함께 바꾸세요.")
            elif r['작업'] in ('지우기', '행 지우기'):
                gone[n] = [s for q in nodes for z in q.iter(P+'p') for s in [own_text(z)] if len(re.findall('[가-힣]', s)) >= 8]
            if r['작업'] in ('지우기', '행 지우기', '바꾸기', '칸'):
                cut[n] = review.cut_lines(book, r, nodes)
        except (Problem, KeyError):
            continue            # 자리를 못 찾은 것은 따로 알린다
    return gone, joints, cut


def odd_sentences(table, book, origin):
    """본문에 어울리지 않는 문장과 자리."""
    out, margins = [], {q.get('id'): max((int(m.get('value', 0)) for m in q.iter() if m.tag.endswith('}left')), default=0) for q in book.head.iter(H+'paraPr')}

    def indent(p):
        s = ''.join(''.join(t.itertext()) for t in p.findall(P+'run/'+P+'t'))
        return margins.get(p.get('paraPrIDRef'), 0)+500*(len(s)-len(s.lstrip()))

    first = {v: p for p, v in origin.items()}
    for n, r in numbered(table):
        new, quote = str(r.get('바꿀', '')), str(r.get('원문', ''))
        if r.get('작업') in ('바꾸기', '넣기', '칸', '행 넣기') and re.search('(뒤에?|면) 적는다|따로 있던|합쳐 (적|넣)|옮겨 적|여기에는|위에 적은|수정함|삭제함', new):
            out.append(f'고침 {n}: 본문이 아니라 작업 설명처럼 읽힙니다. 부서에 남길 말은 메모로 쓰세요. "{new[:50]}"')
        if (r.get('작업') in ('바꾸기', '넣기') and re.search('보급|구축|양성|개발|예정', quote) and not re.search('학교\\s?(단위|별|마다|내)|단위\\s?학교|교내', quote) and re.search(r'(한다|둔다|쓴다)\.?$', new)
                and not re.search('되면|오면|나오면|받으면|배치|안내|신청|활용|참고|연계', new)):
            out.append(f"고침 {n}: 교육청이 앞으로 만들거나 나눠 줄 것을 이미 하는 일처럼 적었습니다. '보급되면'처럼 조건을 붙이세요. \"{new[:50]}\"")
        if r.get('작업') == '넣기' and '#' not in str(r.get('위치')) and '-' not in str(r.get('위치')):
            sec, top = address(r['위치'])[:2]
            p, below = first.get((sec, top)), first.get((sec, top+1))
            if p is not None and below is not None and own_text(p) and own_text(below) and not r.get('모양') and indent(below) > indent(p)+300:
                out.append(f"고침 {n}: {r['위치']} 바로 뒤에는 그 아래 항목이 이어집니다. 새 문장이 끼어들면 아래 항목이 새 문장에 딸립니다. 마지막 아래 항목 뒤에 넣고 '모양'에 {r['위치']}을 적으세요.")
    return out


def narrow_tables(table, book):
    """새 사업에 고른 본보기 표의 칸이 좁아 글이 세로로 길게 쪼개지는 것."""
    out, sizes = [], char_heights(book.head)
    for n, r in numbered(table):
        for where, value in r.get('본문', []) if r.get('작업') == '새 사업' else ():
            if not isinstance(value, list):
                continue
            for tbl in book.sections[address(where)[0]].iter(P+'tbl'):
                if tbl.get('rowCnt') == str(len(value)) and [cell_text(tc, ' ') for tc in tbl.findall(P+'tr')[0].findall(P+'tc')] == [str(v).strip() for v in value[0]]:
                    if (most := max(crowding(tc, sizes) for tc in tbl.iter(P+'tc'))) > 6:
                        out.append(f"고침 {n}: 본보기로 고른 표 {where}의 칸이 좁아 글이 {int(most)+1}줄로 쪼개집니다. "
                                   f"outline.py --tables {len(value[0])}로 칸이 넓은 표를 고르세요.")
                    break
    return out


def plainly(s):
    """선생님이 읽는 글에서 '[3/236#0:1,2]' 같은 문단 주소를 뺀다."""
    return re.sub(r'\s*\[\d+/\d+[^\]\n]*\]', '', str(s or ''))


def addressed(table):
    """부서가 읽는 칸(왜, 메모, 물음)에 적힌 '3/236' 같은 문단 주소"""
    where = re.compile(r'(?<![\d./~-])\d{1,2}/(?:\d+#\d|\d{3,})')
    out = [f"고침 {n}" for n, r in numbered(table) if where.search(f"{r.get('왜') or ''} {r.get('바꿀') or '' if r.get('작업') in ('메모', '참고') else ''}")]
    out += [f"정할것 {n}" for n, q in numbered(table, '정할것') if where.search(' '.join(str(q.get(k) or '') for k in ('물음', '추천', '이유')))]
    out += [f"{x['번호']} {x['이름'][:12]}".strip() for x in table['사업'] if where.search(str(x.get('이유') or ''))]
    said = [f"부서와 선생님이 읽는 칸에 문단 주소가 적혀 있습니다. '앞쪽 총괄표'처럼 알아볼 말로 바꾸세요. {', '.join(out[:40])}"] if out else []
    inside = re.compile('살필 ?것|정할 ?것에 |판정 ?파일|사업표|고침 ?\\d+|참고로 (?:돌|내려|알린)|메모로 (?:돌|묻)')          # 우리끼리 쓰는 말
    jargon = [f"고침 {n}" for n, r in numbered(table) if inside.search(f"{r.get('왜') or ''} {r.get('바꿀') or '' if r.get('작업') in ('메모', '참고') else ''}")]
    jargon += [f"{x['번호']} {x['이름'][:12]}".strip() for x in table['사업'] if inside.search(str(x.get('이유') or ''))]
    return said+([f"부서가 그대로 읽는 '왜', 메모, 사업의 '이유'에 '살필것', '정할것에 넣음'처럼 일하면서 쓰는 말이 있습니다. 무엇을 왜 바꾸는지로 고치세요. {', '.join(jargon[:40])}"] if jargon else [])


def unread_cells(table):
    """'지금'을 비워 도구가 채운 칸 고침. 열을 하나 잘못 세면 옆 칸이 말없이 바뀐다."""
    rows = [f"고침 {n} '{one_line(r.get('지금'))[:18]}' → '{one_line(r.get('바꿀'))[:18]}'" for n, r in numbered(table)
            if r.get('_채운지금') and str(r.get('지금') or '').strip() and not r.get('따라') and CODES not in (r.get('판정파일') or '').split('/')]
    return [f"'지금'을 적지 않아 도구가 채운 칸 고침 {len(rows)}건. 옆 칸을 고치는 것은 아닌지 견주어 보세요. {' / '.join(rows[:40])}"] if rows else []


def proper_names(table, pages):
    """「○○ 사업」처럼 묶어 적은 정식 이름 안의 낱말만 갈아 끼운 고침. 그 이름이 정말 그렇게 바뀌었는지는 알 수 없다."""
    shape, out, whole = re.compile('「([^」]{4,40})」'), [], ''.join(pages or [])
    for n, r in numbered(table):
        if r.get('작업') not in ('바꾸기', '칸') or not pages:
            continue
        old, new = ({squeeze(m)[0]: m for m in shape.findall(str(r.get(k) or ''))} for k in ('지금', '바꿀'))
        for key, name in new.items():
            if key not in old and key not in whole and any(SequenceMatcher(None, key, was, False).ratio() >= .5 for was in old):
                out.append(f"{n}(「{name}」)")
    return [f"「」로 묶인 정식 이름의 낱말을 바꿨는데 주요업무에 그 이름이 없는 고침: {', '.join(out[:12])}. 이름이 정말 바뀌었는지 모르면 그대로 두고 메모로 물으세요."] if out else []


def asked_and_written(table):
    """부서에 묻고 있는 일을 답도 받기 전에 본문에 적은 고침. 부서는 이미 정해진 일로 읽는다."""
    from review import WRITES
    names, out = ' '.join({squeeze(n)[0] for x in table['사업'] for n in (x['이름'], x['부서'], goal(x))} | {squeeze(d['이름'])[0] for d in table.get('부서', [])}), []
    for i, q in numbered(table, '정할것'):
        if hers(q) or q.get('답'):
            continue
        words = {re.sub('(?:을|를|이|가|은|는|의|에|로|과|와|도)$', '', w) for w in re.findall('[가-힣A-Za-z]{5,}', re.sub(r'[(（].*?[)）]', ' ', str(q.get('물음') or '')))
                 if not re.search('(?:까요?|나요|합니다|습니다|에서|으로|부터|까지|지만|는데|하고|하며|하는|있는|없는|라고)$', w)}
        words = {w for w in words if len(w) > 4 and w not in names}
        for n, r in numbered(table):
            if r.get('작업') in WRITES and r.get('사업') and r.get('확인') != '제외' and not r.get('따라'):
                new, old = squeeze(str(r.get('바꿀') or ''))[0], squeeze(str(r.get('지금') or ''))[0]
                if some := [w for w in words if w in new and w not in old]:
                    out.append(f"정할것 {i} '{some[0]}' ← 고침 {n}")
    return [f"부서에 묻고 있는 일을 본문에 벌써 적은 고침 {len(out)}건: {', '.join(out[:20])}. 답에 따라 달라지는 글이면 빼고, 넣을 문장은 그 자리의 메모에 적으세요."] if out else []


def strayed(table, book, origin):
    """앞쪽 총괄표에서 사업에 이은 과제가 아닌 다른 과제 아래에 놓인 줄. 과제를 다시 이은 사업의 줄이 옛 자리에 남는다.
    표의 과제 번호가 거의 다 다르면 학교가 옛 틀을 그대로 쓰기로 한 표이므로 알리지 않는다."""
    import follow
    ranges = [w for w in (*(d.get('범위') for d in table.get('부서', [])), *(x.get('범위') for x in table['사업'])) if w]
    start, reader, shape = min(((s, lo) for w in ranges for s, lo, _ in spans(w)), default=(0, 0)), None, re.compile(r'(?<![\d-])\d-\d{1,2}-\d{1,2}(?![\d-])')
    out, total = [], 0
    for sec in sorted(book.sections):
        for i, top in enumerate(book.tops(sec)):
            if (origin.get(top) or start) >= start:
                continue
            for n, tbl in enumerate(outer_tables(top)):
                reader = reader or follow.Follow({**table, '고침': []}, book, {})
                seen = follow.Listing(reader.match, f'{sec}/{i}#{n}', tbl, reader.homes)
                if len(seen.entries) < 2 or seen.calendar():
                    continue
                for r, c, _, x in seen.entries:
                    codes = {k for a, j in seen.rows[r] if j != c for k in shape.findall(cell_text(seen.grid[a, j], ' '))}
                    if follow.plain_code(x) in codes:          # 세 마디로 매긴 우리 학교의 사업 번호다
                        continue
                    total += bool(codes and x.get('과제'))
                    if codes and x.get('과제') and not codes & set(x['과제']):
                        out.append(f"[{origin[top][0]}/{origin[top][1]}#{n}] {x['번호']} {x['이름'][:18]}: 표에는 {', '.join(sorted(codes))}, 사업에 이은 과제는 {', '.join(x['과제'][:3])}")
    return [f"앞쪽 총괄표에서 사업에 이은 과제와 다른 과제 아래에 있는 줄 {len(out)}곳. 과제를 다시 이은 사업이면 그 과제 아래로 줄을 옮기고, 잘못 이은 것이면 사업의 '과제'를 고치세요.\n"
            + '\n'.join('      '+s for s in out[:20])] if out and 3*len(out) <= total else []


def borrowed(table, book):
    """새 사업의 제목을 다른 부서의 것으로 본뜬 것. 부서마다 제목 상자의 색을 다르게 쓰는 계획서가 많다."""
    out = []
    for n, r in numbered(table):
        lines_ = r.get('본문') if r.get('작업') == '새 사업' else None
        at = re.match(r'(\d+)/(\d+)', str(lines_[0][0])) if lines_ and isinstance(lines_[0], (list, tuple)) else None
        to = next((goal(x) for x in table['사업'] if x['번호'] == r.get('사업')), '')
        like = next((d['이름'] for d in table.get('부서', []) if at and covers(d.get('범위'), int(at[1]), int(at[2]))), '')
        if like and to and like != to and any(goal(x) == to and x.get('범위') and x['부서'] == to for x in table['사업']):
            out.append(f'{n}({to}의 사업인데 {like}의 제목을 본뜸)')
    return [f"새 사업의 제목은 맡을 부서의 사업에서 본뜨세요. 부서마다 제목 상자의 색이 다르기도 합니다: 고침 {', '.join(out)}"] if out else []


def unproved(table):
    """사업의 이유에 '시수표와 맞는다'고만 적고 견준 값을 적지 않은 것"""
    out = [x['번호'] or x['이름'] for x in table['사업'] if re.search(r'(?:시수표|편제표|시수|횟수|차시|시간)[^.]{0,20}(?:맞는다|맞다|맞음|같다|같음|일치)', str(x.get('이유') or '')) and not re.search(r'\d+\s*(?:회|시간|차시)', str(x['이유']))]
    return [f"횟수나 시간이 맞는다고 적은 사업 {len(out)}개: {', '.join(out[:20])}. 견준 두 곳의 값(본문 2차시, 시수표 2차시)을 함께 적으세요. 적어 보면 다른 때가 있습니다."] if out else []


def after_change(table, book, gone, origin, record):
    """다 반영한 문서에서 살필 것. 지워서 아주 사라지는 글, 다른 곳에 남은 옛말. 주소는 고치기 전 문서의 것으로 적는다."""
    out, places = [], [((s, i, p, part.para), part.text) for s in sorted(book.sections) for i, p in enumerate(book.tops(s)) for part in passages(p)]

    def at(spot):       # 주소는 찾은 곳만 셈한다. 큰 문서에는 문단이 몇만 개다
        s, i, p, para = spot
        return where_is(*origin.get(p, (s, i)), p, para)+('' if p in origin else '(새 글)')

    whole, fixes = squeeze('\n'.join(t for _, t in places))[0], dict(numbered(table))
    flat = [(spot, squeeze(t)[0]) for spot, t in places]

    def left_over(s):       # 글자 한두 개만 다른 줄이 남아 있거나, 같은 번호의 줄이 이름만 바뀌어 남아 있나
        w = squeeze(s)[0]
        code = re.match(r'(\d+(?:-\d+){2,})(?![\d-]|학년|교시|월|차시)', w)          # '1-2학년 …'의 1-2는 번호가 아니다
        near = (t for _, t in flat if abs(len(t)-len(w)) <= .2*len(w) and any(bit in t for bit in (w[:6], w[len(w)//2-3:len(w)//2+3], w[-6:])))
        return w in whole or code and any(re.match(re.escape(code[1])+r'(?![\d-])', t) for _, t in flat) or any(
            re.findall(r'\d+', t) == re.findall(r'\d+', w) and SequenceMatcher(None, w, t, False).ratio() >= .85 for t in near)          # 학년이나 횟수가 다르면 다른 줄이다

    lost = {n: some for n, rows in gone.items() if (some := [s for s in rows if not left_over(s)])}
    said = [n for n in lost if re.search('옮(기|김|겨|긴|겼)|합(치|침|쳐|친|쳤)', fixes[n].get('왜', ''))]
    for title, some in (("'왜'에는 옮겼거나 합쳤다고 적었는데 문서 어디에도 없는 글이 있는 고침 {}건. 옮겨 적었는지 보세요.", said),
                        ('지우면 문서에서 아주 사라지는 글이 있는 고침 {}건. 필요한 것은 남길 곳에 먼저 옮기세요.', [n for n in lost if n not in said])):
        if some:
            out.append(title.format(len(some))+''.join(f'\n      고침 {n}: "{s[:70]}"' for n in some for s in lost[n][:6]))
    known = [squeeze(d['이름'])[0] for d in table.get('부서', []) if d.get('범위')]
    for d in table.get('부서', []):
        if not d.get('범위'):       # 새 부서: 부서 이름을 늘어놓은 상자와 표에도 넣어야 한다
            for s in sorted(book.sections):
                for i, p in enumerate(book.tops(s)):
                    words = squeeze(text(p))[0]
                    here = [words.count(k) for k in known if k in words]            # 사업마다 담당 부서를 적은 총괄표에는 부서 이름이 여러 번 되풀이된다
                    if len(here) >= max(4, len(known)-2) and sum(here) <= 2.5*len(here) and squeeze(d['이름'])[0] not in words:
                        out.append(f"[{'{}/{}'.format(*origin.get(p, (s, i)))}] 부서를 늘어놓은 곳에 새 부서 '{d['이름']}'이(가) 없습니다. {text(p)[:40]}")
    done, seen, twins_ = {r.get('순번'): r for r in record.get('고침', [])}, set(), set()
    for n, r in numbered(table):
        kept = done.get(n, {})
        if kept.get('남긴곳'):
            out.append(f"고침 {n}: '{r['지금']}'인지 알 수 없어 바꾸지 않을 곳 {len(kept['남긴곳'])}곳. 맞으면 그 자리만 바꾸기로 적으세요."+''.join('\n      '+s for s in kept['남긴곳'][:6]))
        if kept.get('붙은말'):
            out.append(f"고침 {n}: '{r['지금']}'이(가) 든 더 긴 말도 바뀝니다: {', '.join(kept['붙은말'][:12])}. 뜻이 다른 말이면 그 자리를 '빼고'에 적으세요.")
        put = {a for o in done.values() if o is not kept and spots(str(o.get('바꿀') or ''), r.get('지금') or '') for a in o.get('곳', [])}         # 다른 줄이 새 이름으로 적은 곳
        if r.get('작업') == '모두 바꾸기' and not kept.get('남긴곳') and re.search('[가-힣A-Za-z]', str(r['지금'])) and (left := [a for spot, t in places if spots(t, r['지금']) and not spots(t, r['바꿀']) and (a := at(spot)).split('#')[0] not in put]):
            out.append(f"고침 {n}: 범위 밖에 '{r['지금']}'이(가) {len(left)}곳 남았습니다. [{', '.join(left[:8])}]")
        old = squeeze(r.get('지금', ''))[0]
        own = str(r.get('위치', '')).split('-')[0]
        named = r.get('갈래') in ('이름', '오류', '옮김') and len(re.findall('[가-힣]', old)) >= 7 and old not in squeeze(r.get('바꿀', ''))[0]          # 이름을 바로잡았으면 짧아도 본다
        if r.get('작업') in ('바꾸기', '칸') and (len(old) >= 16 or named) and old not in twins_ and (same := [a for spot, t in flat if old in t and (a := at(spot)) != own]) and (len(old) >= 16 or len(same) < 7):
            twins_.add(old)
            out.append(f"고침 {n}: 고친 글과 똑같은 글이 다른 곳에도 있습니다. 함께 고칠지 보세요. \"{r['지금'][:36]}\" [{', '.join(same[:6])}]")
        if r.get('작업') != '바꾸기' or len(r.get('지금', '')) > 30:      # 긴 문장을 고친 것은 이름 바꾸기가 아니다
            continue
        for w in re.findall(r'[가-힣A-Za-z·]{4,}', r['지금']):
            if not re.search('(평가|국가|문가|회의|협의|합의|건의|강의|논의|동의|진로|경로|효과|성과|제도|지도|정도|태도|놀이)$', w):
                w = re.sub('(에서|에게|으로|에)?(은|는|이|가|을|를|의|에|에서|와|과|로|으로|도)$', '', w)
            if len(w) < 4 or w in seen or re.search('(적인?|하는|되는|있는|한다|하고|하여|도록|으로써|부터)$', w) or squeeze(w)[0] in squeeze(r.get('바꿀', ''))[0]:
                continue
            seen.add(w)
            left = [spot for spot, t in places if w in t]
            if 1 <= len(left) <= 6:
                out.append(f"'{w}'이(가) {len(left)}곳에 남았습니다. 같은 뜻이면 함께 고치세요. [{', '.join(map(at, left))}]")
    return out


def drafted(rows):
    """새로 쓰는 글을 이어서 보인다. 표는 줄마다 |로 잇는다."""
    return '\n'.join(v if isinstance(v, str) else '\n'.join(' | '.join(map(str, row)) for row in v) for _, v in rows)


def words(r):
    """엑셀에 보일 바꿀 글. 새 사업은 본문을 이어서 보여 준다."""
    return drafted(r.get('본문', [])) if r.get('작업') == '새 사업' else str(r.get('바꿀') or '')


TITLED = re.compile(r"제목을 '.*?'\(으\)로 바꿔서: ")


def copied(r):
    """엑셀의 '실을 글'. 앞장의 글 앞에, 바꿔 달 제목이 있으면 그것도 적는다. 돌려받은 엑셀에서 줄을 찾을 때도 이 글과 견준다."""
    return f"제목을 '{one_line(r.get('바꿀'))}'(으)로 바꿔서: "*bool(str(r.get('바꿀') or '').strip())+str(r.get('지금') or '')[:200]


def only_dates(r):
    """날짜, 요일, 연도만 바뀌었나. '연 2회'를 '연 3회'로, '4월 1회'를 '4월 2회'로 고친 것은 내용이 바뀐 것이다."""
    day = re.compile(r"(?:20\d\d|['’‘]\d\d)\s*(?:[.년/-]\s*|(?=학년도))|\d{1,2}\s*[.월/]\s*\d{1,2}(?:\s*[.일]|(?!\d|\s*(?!부터|까지|에)[가-힣%]))|\(\s*[월화수목금토일](?:요일)?\s*\)|[월화수목금토일]요일")
    old, new = str(r.get('지금') or ''), str(r.get('바꿀') or '')
    return r.get('작업') in ('바꾸기', '칸', '모두 바꾸기') and bool(day.search(old)) and squeeze(day.sub('', old))[0] == squeeze(day.sub('', new))[0]


def dept_names(table):
    """계획서의 부서와, 새부서로 적힌 이름까지."""
    return list(dict.fromkeys(filter(None, [*(d['이름'] for d in table.get('부서', [])), *(x.get(k) for k in ('부서', '새부서') for x in table['사업'])])))


def by_dept(table, after=None):
    """부서마다 [부서, 지금 사업 수, 나가거나 합쳐짐, 들어옴, 새로 넣음, 바꾼 뒤, 고칠 문장, 확인할 것]. after는 verify가 고침을 모두 넣어 보고 센 {사업: 부서}다."""
    after = {x['번호'] or x['이름']: goal(x) for x in table['사업']} if after is None else after
    trips = [(x['부서'] if x.get('범위') else '', after.get(x['번호'] or x['이름'], '')) for x in table['사업']]        # (지금 부서, 바꾼 뒤의 부서). 문서에 없으면 빈칸
    trips += [('', dept) for k, dept in after.items() if k not in {x['번호'] or x['이름'] for x in table['사업']}]          # 앞장에서 베껴 온 사업
    fixes = Counter(apply.owner_of(r, table, [x for x in table['사업'] if goal(x) != x['부서']]) for r in table.get('고침', []) if apply.approved(r, True) and r.get('작업') not in ('메모', '참고'))
    notes = Counter(apply.owner_of(r, table, [x for x in table['사업'] if goal(x) != x['부서']]) for r in table.get('고침', []) if apply.approved(r, True) and r.get('작업') == '메모')          # 부서 안내문의 '확인할 것'도 메모까지 센다
    rows = []
    for name in dept_names(table):
        asks = sum(name in [w.strip() for w in str(q.get('부서', '')).split(',')] and not q.get('답') for q in table.get('정할것', []))+notes[name]
        rows.append([name, sum(a == name for a, _ in trips), sum(a == name != b for a, b in trips), sum(b == name != a != '' for a, b in trips),
                     sum(b == name and not a for a, b in trips), sum(b == name for _, b in trips), fixes[name], asks])
    rows.append(['앞쪽 표(공통)', 0, 0, 0, 0, 0, fixes['공통'], 0])
    return [*rows, ['합계', *(sum(r[i] for r in rows) for i in range(1, 8))]]


def in_turn(table, fresh=False):
    """정할것을 엑셀에 놓을 차례로. 선생님이 정할 것부터, 부서가 답할 것은 부서끼리 모아서. 번호를 새로 매길 때(fresh)는 다른 물음을 좌우하는 업무분장을 맨 앞에 둔다"""
    return sorted(numbered(table, '정할것'), key=lambda t: (not hers(t[1]), fresh and hers(t[1]) and '업무분장' not in squeeze(t[1]['물음'])[0], '' if hers(t[1]) else str(t[1]['부서']), t[0]))


def renumber(table):
    """첫 엑셀을 드리기 전에 정할것의 번호를 보이는 차례대로 다시 매긴다. 드린 뒤에는 말씀하신 번호가 달라지지 않게 그대로 둔다. 판정 파일에 '나중에 정함'이라고 미리 적어 둔 답은 드린 뒤에 받은 답이 아니다."""
    if UNSEEN not in table and not any(q.get('답') and '답' in q.get('고치기전', {}) for q in table.get('정할것', [])):
        rows = [q for _, q in in_turn(table, True)]
        for n, q in enumerate(rows, 1):
            q['순번'] = n
        table['끝순번']['정할것'] = len(rows)


KEPT = '2-4 앞장에서 실을 사업'
PLAIN = '3-1 틀린 글자와 이름'          # 내용은 그대로이고 글자, 번호, 이름만 바로잡는 고침. 많을 때만 따로 둔다
NEW = '(새 사업)'
FIRST = '처음 값'          # 엑셀을 만들 때의 값을 모두 베껴 두는 숨은 시트. 선생님이 손대신 칸을 이것과 견주어 안다


def workbook(table, path, tasks, after=None, hidden=(), filled=()):
    from openpyxl import Workbook
    from openpyxl.worksheet.datavalidation import DataValidation
    from split import sheet
    wb = Workbook()
    wb.remove(wb.active)
    change = lambda x: x.get('새부서') not in ('', None, x['부서'])
    sheet(wb, '0 부서별로 한눈에', ['부서', '지금 사업', '나가거나 합쳐지는 사업', '들어오는 사업', '새로 넣는 사업', '바꾼 뒤', '고칠 문장', '부서가 답할 것'],
          by_dept(table, after), (22, 12, 14, 14, 14, 12, 12, 14))
    asks = in_turn(table)
    sheet(wb, '1 정할 것', ['번호', '답할 사람', '물음', '추천', '이유', '답', 'PDF 쪽', '근거'],
          [[i, '선생님'+'(모든 부서에 알림)'*bool(q.get('부서')) if hers(q) else q['부서'], q['물음'], q.get('추천', ''), q.get('이유', ''), q.get('답', ''), q.get('쪽') or '', q.get('원문') or ''] for i, q in asks], (6, 14, 50, 40, 60, 30, 8, 36))
    # 새로 넣는 사업도 부서에 일을 주는 결정이므로 옮길 사업과 함께 보인다
    made = {r.get('사업'): r for r in table.get('고침', []) if r.get('작업') == '새 사업'}
    sheet(wb, '2 옮기거나 새로 넣을 사업', ['번호', '사업', '지금 부서', '새 부서', '실제 담당', '이유', '확인', '처음 부서', '넣을 글'],
          [[x['번호'], x['이름'], x['부서'], x['새부서'], x.get('담당', ''), x.get('이유', ''), x.get('확인', ''), x['새부서'], ''] for x in table['사업'] if change(x)] +
          [[x['번호'], x['이름'], NEW, x['부서'], x.get('담당', ''), x.get('이유', ''), made[x['번호']].get('확인', ''), x['부서'], words(made[x['번호']])]
           for x in table['사업'] if x['번호'] in made], (12, 36, 14, 14, 16, 60, 10, 0, 0))
    if less := [x for x in table['사업'] if x.get('판정') in PARTING]:       # 사업 하나가 없어지는 결정도 한눈에 보여야 한다
        sheet(wb, '2-2 합치거나 없앨 사업', ['번호', '사업', '부서', '판정', '이유', '함께 승인하거나 뺄 고침(순번)'],
              [[x['번호'], x['이름'], x['부서'], x['판정'], x.get('이유', ''), ', '.join(str(r['순번']) for r in parting(table, x))] for x in less], (12, 36, 14, 12, 70, 24))
    if born := [d for d in table['부서'] if not d.get('범위')]:       # 표지에 새로 쓰는 목적과 방침도 보시고 승인하셔야 한다
        sheet(wb, '2-3 새 부서', ['부서', '어느 부서 뒤에', '맡을 사업', '표지에 적을 글'],
              [[d['이름'], d.get('뒤에', ''), '\n'.join(f"{x['번호']} {x['이름']}".strip() for x in table['사업'] if goal(x) == d['이름']),
                drafted(d['표지']) if isinstance(d.get('표지'), list) else f"{d.get('표지', '')}의 표지를 본떠 부서 이름만 바꿉니다."] for d in born], (16, 16, 40, 80))
    if table.get('살필것'):       # 옮기지 않은 까닭과 받아들이지 않은 의견도 선생님이 볼 수 있게 한다
        sheet(wb, '2-1 살핀 것', ['번호', '겹친 일·학교 의견', '어디서', '결정'],
              [[n, plainly(c['무엇']), c.get('어디서', ''), plainly(c.get('결정', ''))] for n, c in enumerate(table['살필것'], 1)], (6, 80, 26, 60))
    home, moving = {x['번호'] or x['이름']: x for x in table['사업']}, [x for x in table['사업'] if goal(x) != x['부서']]
    fixes = sorted(numbered(table), key=lambda t: (t[1].get('중요') != '꼭', t[1].get('갈래') == '오류'))          # 틀린 글자와 번호는 맨 뒤에 모은다
    tips, fixes = [t for t in fixes if t[1].get('작업') == '참고'], [t for t in fixes if t[1].get('작업') != '참고']
    # 앞쪽 총괄표의 고침과 날짜만 바뀐 고침은 수가 많아 따로 둔다. 섞으면 정작 볼 문장이 묻힌다.
    side = [t for t in fixes if t[1].get('사업') not in home or t[1].get('따라') or CODES in (t[1].get('판정파일') or '').split('/') or only_dates(t[1])]
    if kept := [t for t in fixes if t[1].get('작업') == '베끼기']:          # 앞장에만 있던 특색사업을 부서 계획에도 싣는 것. 사업 목록에 없어 다른 시트에서는 보이지 않는다
        sheet(wb, KEPT, ['순번', '실을 글', '맡을 부서', '어디로', '왜', '확인'],
              [[i, copied(r), apply.owner_of(r, table, moving), r.get('_어디', ''), r.get('왜', ''), r.get('확인', '')] for i, r in kept], (6, 50, 16, 44, 60, 10))
    main = [t for t in fixes if t not in side]
    plain = [t for t in main if t[1].get('갈래') in ('오류', '이름') and t[1].get('중요') != '꼭']
    plain = plain if len(plain) >= 10 else []          # 내용이 바뀌는 문장이 그 사이에 묻히지 않게 한다
    for title, rows in (('3 고칠 문장', [t for t in main if t not in plain]), *([(PLAIN, plain)] if plain else []), ('5 앞쪽 표와 날짜', side)):
        sheet(wb, title, ['순번', '중요', '갈래', '부서', '사업', '어디', '작업', '지금', '바꿀 글', '왜', 'PDF 쪽', '근거', '확인', '위치'],
              [[i, r.get('중요', ''), r.get('갈래', ''), apply.owner_of(r, table, moving),
                f"{r.get('사업', '')} {home.get(r.get('사업', ''), {}).get('이름', '')}".strip(), r.get('_어디', ''), DONE.get(r.get('작업'), ''), r.get('지금', ''),
                words(r), r.get('왜', ''), r.get('쪽') or '', r.get('원문', ''), r.get('확인', ''), spot_of(r)] for i, r in rows],
              (6, 7, 7, 13, 24, 26, 12, 44, 44, 36, 8, 36, 10, 0))
    sheet(wb, '4 사업 전체', ['번호', '사업', '지금 부서', '새 부서', '실제 담당', '서울교육 과제', '판정', '이유', '학교 의견', '처음 부서'],
          [[x['번호'], x['이름'], x['부서'], goal(x), x.get('담당', ''), '\n'.join(f"{c} {tasks.get(c, '')}".strip() for c in x.get('과제', [])),
            x.get('판정', ''), x.get('이유', ''), x.get('의견', ''), goal(x)] for x in table['사업']], (12, 36, 14, 14, 16, 34, 12, 50, 50, 0))
    wb.move_sheet('5 앞쪽 표와 날짜', 1)
    if tips:        # 본문은 그대로 두고 부서에 알리기만 하는 것
        sheet(wb, '7 부서에 알릴 참고', ['순번', '부서', '사업', '알릴 것', '왜', 'PDF 쪽', '근거'],
              [[i, apply.owner_of(r, table, moving) if r.get('사업') in home else r['사업'] if r.get('사업') in dept_names(table) else '모든 부서',
                f"{r.get('사업', '')} {home.get(r.get('사업', ''), {}).get('이름', '')}".strip(), r.get('바꿀', ''),
                r.get('왜', ''), r.get('쪽') or '', r.get('원문', '')] for i, r in tips], (6, 13, 26, 60, 40, 8, 50))
    if tasks:       # 주요업무에서 빠뜨린 과제가 없는지 선생님이 거꾸로 볼 수 있게 한다
        sheet(wb, '6 서울교육 과제별', ['번호', '과제', '이은 사업'], [
            [c, name, '\n'.join([*(f"{x['번호']} {x['이름']} ({goal(x)}, {x.get('판정', '')})".strip() for x in table['사업'] if c in x.get('과제', [])),
                                 *(f"{one_line(r['지금'])[:60]} ({apply.owner_of(r, table, moving)}, 앞장에서 실음)" for _, r in fixes if r.get('작업') == '베끼기' and '#' not in str(r.get('위치')) and r.get('확인') != '제외'
                                   and re.search(rf'(?<![\d-]){re.escape(c)}(?![\d-])', str(r.get('지금') or '')[:80]) and any(w in squeeze(name)[0] for w in cores(str(r['지금'])[:80])))])]
            for c, name in tasks.items() if c.count('-') == 2], (10, 50, 90))
    if filled:          # 받은 시수 편제와 학교평가로 채운 앞장의 표. 고침 목록에는 없어 따로 알린다
        sheet(wb, '8 받은 자료로 채운 표', ['표', '자료', '한 일', '남은 것'], [[r.get(k, '') for k in ('표', '자료', '한 일', '남은 것')] for r in filled], (44, 36, 36, 70))
    for title, col in (('2 옮기거나 새로 넣을 사업', 'G'), ('3 고칠 문장', 'M'), *([(PLAIN, 'M')] if plain else []), ('5 앞쪽 표와 날짜', 'M'), *([(KEPT, 'F')] if kept else [])):
        dv = DataValidation(type='list', formula1='"승인,제외"', allow_blank=True, showErrorMessage=True,
                            errorTitle='확인', error='승인이나 제외를 고르세요. 비워 두면 반영하지 않습니다.')
        wb[title].add_data_validation(dv)
        dv.add(f'{col}2:{col}{max(2, wb[title].max_row)}')
    veil(wb, hidden)
    kept = wb.create_sheet(FIRST)
    kept.sheet_state = 'hidden'
    for ws in wb.worksheets[:-1]:
        for row in ws.iter_rows(values_only=True):
            kept.append([ws.title, *row])
    for c in (c for row in kept for c in row if isinstance(c.value, str)):
        c.data_type = 's'
    path, n = Path(path), 1
    first = path
    while path.exists():        # 선생님이 적어 넣은 엑셀일 수 있으니 덮어쓰지 않는다
        n += 1
        path = first.with_stem(f'{first.stem}_{n}')
    wb.save(new_path(path))
    return path


YES, NO = {'승인', '승인함', '반영', '예', '네', '넵', 'o', 'ok', '○', 'ㅇ', 'ㅇㅇ'}, {'제외', '아니요', '아니오', '보류', '안함', 'x', '×', '삭제'}


def yes(said, x):
    """합치거나 없앨 사업 x의 줄 옆에 적으신 말이 그대로 하라는 뜻인가. '합치기 어렵습니다'나 뜻을 알 수 없는 말은 아니다."""
    return stance({'추천': '합치고 없앤다.', '물음': f"{x['번호']} {x['이름']} {x['부서']}", '답': said}, [x]) == '따름'


def typed(cell):
    """칸에 보이는 글. 엑셀은 '5월 3일', '17:00', '80%', '30,000'이라고 적으면 날짜나 숫자로 바꿔 저장하므로 보이던 꼴로 되돌린다."""
    v, look = cell.value, cell.number_format.lower()
    if isinstance(v, (dt.date, dt.time)):
        day = clock = ''
        if isinstance(v, dt.date):      # 연도 없이 적으면 엑셀이 올해를 붙인다. 연도까지 적은 날짜에만 연도를 남긴다
            day = (f'{v.year}년 ' if 'y' in look and 'h' not in look else '')+f'{v.month}월'+(f' {v.day}일' if 'd' in look else '')
        if isinstance(v, dt.time) or (getattr(v, 'hour', 0), getattr(v, 'minute', 0)) != (0, 0):
            clock = f'{v.hour}:{v.minute:02}'
        return f'{day} {clock}'.strip()
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    if isinstance(v, (int, float)) and not isinstance(v, bool) and re.search('[%,]', look):
        return f'{v*100:g}%' if '%' in look else f'{v:,}'
    return '' if v is None else str(v).strip()


# 적으신 것을 사업표로 옮기는 시트: (줄을 찾는 칸, 옮기는 칸)
CARRIED = {'1 정할 것': (('번호', '물음'), ('답',)), '2 옮기거나 새로 넣을 사업': (('번호', '사업', '지금 부서'), ('새 부서', '확인')), '4 사업 전체': (('번호', '사업', '지금 부서'), ('새 부서',)),
           '3 고칠 문장': (('순번', '작업', '지금'), ('바꿀 글', '확인')), PLAIN: (('순번', '작업', '지금'), ('바꿀 글', '확인')), '5 앞쪽 표와 날짜': (('순번', '작업', '지금'), ('바꿀 글', '확인')), KEPT: (('순번', '실을 글'), ('확인',))}


def opened(wb):
    """돌려받은 엑셀. ({시트: [(줄, 처음 줄, 줄 옆이나 메모에 적으신 말이 있나)]}, {시트: 지우신 줄}, 사업표로 옮기지 않는 자리에 적으신 것)
    줄은 번호로 짝지으므로 정렬해도 된다. '처음 값'이 없는 옛 엑셀이면 처음 줄은 None이다."""
    first, pages, cut, notes = {}, {}, {}, []
    for title, group in groupby(wb[FIRST].iter_rows() if FIRST in wb.sheetnames else (), lambda cells: typed(cells[0])):
        head, *body = ([typed(c) for c in cells[1:]] for cells in group)
        first[title] = [k for k in head if k], [{k: v for k, v in zip(head, row, strict=True) if k} for row in body]
    notes += [f"'{title}' 시트가 없어 읽지 못했습니다." for title in {**CARRIED, **first} if title not in wb.sheetnames and (title not in (KEPT, PLAIN) or title in first)]          # 실을 것이 없으면 만들지 않는 시트다
    for ws in wb:
        title, (top, *body), (find, carry) = ws.title, [*ws.iter_rows()] or [()], CARRIED.get(ws.title, ((), ()))
        names, (head, left) = [typed(c) for c in top], first.get(title, ([], []))
        if title == FIRST:
            continue
        if first and not head:
            if told := ' | '.join(filter(None, (typed(c) for cells in (top, *body) for c in cells))):
                notes.append(f"새로 만드신 '{title}' 시트: {clipped(told)}")
            continue
        if lack := [k for k in (*(find or head[:1]), *carry) if k not in names]:
            notes.append(f"'{title}' 시트에 {', '.join(lack)} 칸이 없어 읽지 못했습니다.")
            continue
        notes += [f'{title}의 머리글 옆에 적으신 글: {k}' for k in names if k and head and k not in head]
        pages[title] = []
        for cells in (top, *body):
            row, line = {k: typed(c) for k, c in zip(names, cells, strict=True) if k}, f"{title} {'머리글' if cells is top else typed(cells[0])+'번 줄'}"
            aside = [note.strip() for k, c in zip(names, cells, strict=True) if (note := c.comment.text if c.comment else '' if k else typed(c))]
            notes += [f'{line}에 따로 적으신 글: {note}' for note in aside]
            if cells is top or not any(v for k, v in row.items() if k != '확인'):          # 표 아래 빈 줄까지 '승인'을 끌어 내리기도 하신다
                continue
            near = [w for w in left if w[head[0]] == row[head[0]]]
            was = next(iter([w for w in near if w.get('사업') == row.get('사업')] or near), None)
            if was:
                left.remove(was)
                notes += [f"{line}의 '{k}' 칸: "+(f"'{v}'(으)로 고치셨습니다." if v else f"'{was[k][:60]}'을(를) 지우셨습니다.") for k, v in row.items()
                          if k not in (*carry, '처음 부서', '위치', '넣을 글') and v != was.get(k, '') and (k in was or v not in was.values())]
            elif head:
                notes.append(f"{title}에 새로 적으셨거나 번호를 고치신 줄: {' | '.join(v[:100] for v in row.values() if v)}")
            if was or not head:
                pages[title].append((row, was, ' '.join(aside)))
        cut[title] = left
    return pages, cut, notes


def equal(a, b):
    """띄어쓰기와 비슷한 기호만 다른 것은 같은 글로 본다. 엑셀에서 이름을 가린 ○○○은 어느 이름과도 같다."""
    a, b = squeeze(str(a or ''))[0], squeeze(str(b or ''))[0]
    return a == b or MASK in a+b and len(a) == len(b) and all(x == y or MASK[0] in (x, y) for x, y in zip(a, b, strict=True))


def turned(old, new):
    """무엇에서 무엇으로 바뀌었는지. 긴 글이면 처음으로 달라지는 곳부터 보인다."""
    at = 0 if max(len(old), len(new)) <= 60 else max(0, next((k for k, (a, b) in enumerate(zip(old, new)) if a != b), min(len(old), len(new)))-15)
    a, b = ('…'*(at > 0)+s[at:at+60].replace('\n', ' / ')+'…'*(len(s) > at+60) for s in (old, new))
    return f"'{a}'에서 '{b}'(으)로"


def spot_of(r):
    """엑셀의 숨은 '위치' 칸. 옮기거나 베끼는 고침은 갈 곳까지 적어, 그 사이에 갈 곳이 바뀌면 다른 고침으로 본다."""
    return ' → '.join(filter(None, (str(r.get('위치') or ''), str(r.get('뒤에') or '')*(r.get('작업') in ('옮기기', '베끼기')))))


def row_of(table, v):
    """엑셀의 줄이 가리키는 사업표의 (글이나 부서를 적을 줄, 확인을 적을 줄). 없으면 (None, None).
    순번과 글이 모두 맞는 것, 글까지 같은 하나뿐인 것, 순번과 자리가 맞는 것 차례로 찾는다. 사업표를 새로 만들면 순번이 달라진다."""
    if '실을 글' in v:
        r = next((r for n, r in numbered(table) if str(n) == v['순번'] and r.get('작업') == '베끼기' and equal(TITLED.sub('', copied(r), 1), TITLED.sub('', v['실을 글'], 1))), None)
        return r, r
    if '지금 부서' in v:
        new = next((r for r in table['고침'] if (r.get('작업'), r.get('사업')) == ('새 사업', v['번호'])), None)
        x = next((x for x in table['사업'] if x['번호'] == v['번호'] and equal(x['이름'], v['사업']) and (new or equal(x['부서'], v['지금 부서']))), None)
        return x, x and (new or x)
    key, n = ('정할것', v['번호']) if '물음' in v else ('고침', v['순번'])

    def there(x):       # 같은 물음인가. 같은 자리의 같은 글을 고치는 고침인가
        if key == '정할것':
            return equal(x['물음'], v['물음'])
        return (DONE.get(x.get('작업'), '') == v['작업'] and v.get('위치') in (None, spot_of(x), x.get('고치기전', {}).get('위치'))
                and (equal(x.get('지금'), v['지금']) or not x.get('지금') and x['작업'] in FILLED))

    near = [(str(k), x) for k, x in numbered(table, key) if there(x)]
    full = [(k, x) for k, x in near if key == '정할것' or any(equal(s, v['바꿀 글']) for s in (words(x), x.get('고치기전', {}).get('바꿀', words(x))))]
    ways = [x for k, x in full if k == n], [x for _, x in full], [x for k, x in near if k == n and v.get('위치') is not None]       # 위치 칸이 없던 옛 엑셀은 순번만 믿지 않는다
    return next(((way[0], way[0]) for way in ways if len(way) == 1), (None, None))


class Returned:
    """선생님이 돌려주신 엑셀에서 손대신 칸을 사업표로 옮긴다. 정렬하셨어도, 그 사이에 판정 파일을 다시 합쳤어도 된다.
    적혀 나온 그대로인 확인과 답은 사업표가 빈 곳만 채우므로 두 분이 따로 적으신 엑셀이 서로 덮지 않는다. 확인은 보신 글이 지금 사업표의 글과 같을 때만 옮긴다."""
    LABEL = {'답': '답', '새부서': '선생님이 바꾼 부서', '부서': '선생님이 바꾼 부서', '바꿀': '선생님이 고친 글', '확인': '확인'}

    def __init__(self, table, path):
        self.table, self.depts, self.count = table, dept_names(table), Counter()
        self.over = []          # 전에 적거나 승인하신 것을 이번에 적으신 것으로 바꾼 것
        self.doubt = set()      # 여쭐 것이 남은 줄(id). 함께 '전부 승인'이라고 하셔도 건너뛴다
        self.words = {}         # 줄의 id -> 옆에 적으신 말
        self.gone = []          # 적혀 나온 확인이나 답이 있는데 지금 사업표에 없는 줄
        self.known = set()      # 이 엑셀에 있던 줄(id)
        self.wiped = []         # 전에 지우신 확인이나 답이 그대로 적혀 있는 줄
        self.wishes = {}        # (줄의 id, 칸) -> 적으신 것들. 새 사업의 부서와 확인은 두 시트에 있다
        pages, cut, self.lost = opened(load_workbook(path, data_only=True))         # lost는 옮기지 못한 것
        for title in CARRIED:
            for row, was, aside in pages.get(title, ()):
                x, mark = row_of(table, was or row)             # 물음이나 이름까지 고치셨을 수 있으니 처음 값으로 찾는다
                if title[0] != '4':
                    self.known |= {id(x), id(mark)}
                if title[0] == '1' and x and was and not row['답'] and not equal(was.get('추천'), x.get('추천')):          # 답을 비워 두셨는데 그 뒤 추천이 바뀌었다
                    self.hold(x, f"정할것 {x['순번']}", f"엑셀을 만든 뒤 추천이 {turned(was.get('추천', ''), str(x.get('추천') or ''))} 바뀌었습니다. 다시 여쭈세요.")
                if aside and mark and not (row.get('확인') or row.get('답')):          # 확인 대신 '이건 빼 주세요'라고 적기도 하신다
                    self.doubt.add(id(mark))
                    self.words[id(mark)] = aside
                if x is None:
                    self.missing(title, row, was)
                elif title == KEPT:
                    self.read_mark(title, x, tag(x), row, was, '' if equal((was or row)['실을 글'], copied(x)) else '바꿔 달 제목이')
                elif title[0] == '1':
                    self.read_answer(title, x, row, was)
                elif title[0] in '24':
                    self.read_dept(title, x, mark, row, was)
                else:
                    self.read_text(title, x, row, was)
        beside = {row['번호']: (said, row) for row, was, aside in pages.get('2-2 합치거나 없앨 사업', ()) if (said := aside or (row['판정'] or '지우심')*(was is not None and row['판정'] != was['판정']))}
        for x in table['사업']:          # 확인 칸이 없는 시트라 옆에 '승인'이라고 적기도 하신다. 짝이 되는 고침을 한꺼번에 승인하신 것이다
            if x['번호'] in beside and yes(beside[x['번호']][0], x):
                for r in parting(table, x):
                    if f"고침{r['순번']}" in table.get(UNSEEN, []):
                        self.hold(r, tag(r), f"'{x['이름']}'을(를) {x['판정']}로 승인하셨는데, 짝이 되는 이 고침은 엑셀을 드린 뒤에 바뀌어 보신 적이 없습니다. 이것만 다시 보이고 여쭈세요.")
                        continue
                    self.wish(r, r, '확인', '승인', '', beside[x['번호']][1], tag(r), '2-2 합치거나 없앨 사업')
        self.settle()
        for x in table['사업']:          # 사업을 두자고 하셨으면 그 사업을 지우고 옮기는 고침도 함께 여쭌다
            said = beside.get(x['번호'], ('',))[0]
            for r in parting(table, x) if said and not yes(said, x) or x.get('확인') == '제외' else ():
                if r.get('확인') != '제외':
                    self.hold(r, tag(r), (f"옆에 '{said[:40]}'(이)라고 적으셨습니다. " if said else '')+f"'{x['이름']}'을(를) 두자는 뜻이면 이 고침은 그 사업을 {x['판정']}로 빼니 함께 뺄지 여쭈세요.", said or '(사업을 제외하심)')
        for title, rows in cut.items():
            if rows:
                self.lost.append(f"{title}에서 지우신 줄 {len(rows)}개({next(iter(rows[0]))} {', '.join(next(iter(v.values())) for v in rows[:30])}). 빼자는 뜻인지 여쭈세요.")
                for mark in (row_of(table, v)[1] for v in rows if title in CARRIED):
                    self.doubt.add(id(mark))
                    self.words.setdefault(id(mark), '(줄을 지우심)')
        if self.wiped:
            self.lost.append(f"전에 지우신 확인이나 답이 이 엑셀에는 적혀 나온 그대로입니다: {', '.join(self.wiped[:30])}. 비워 둔 채로 두었습니다. 다시 승인하신 것이면 --ok에 번호를 적으세요.")
        if self.gone:
            self.lost.append(f"적혀 나온 확인이나 답이 있는데 지금 사업표에 없는 줄 {len(self.gone)}개: {', '.join(self.gone[:30])}. 엑셀을 만든 뒤 판정 파일에서 바뀌거나 빠졌습니다.")

    def hold(self, x, name, why, said=''):
        """다시 여쭐 줄. said는 선생님이 적으신 말이나, 괄호로 묶어 적은 하신 일이다. 있으면 번호로 말씀하실 때까지 초안에도 넣지 않는다. 엑셀을 만든 뒤에 바뀌기만 한 줄에는 없다."""
        self.lost.append(f'{name}: {why}')
        self.doubt.add(id(x))
        if said:
            self.words.setdefault(id(x), said)

    def wish(self, *said):
        self.wishes.setdefault((id(said[0]), said[2]), []).append(said)

    def missing(self, title, row, was):
        what, one = ('정할 것', '정할것') if title[0] == '1' else ('고칠 문장', '고침') if '순번' in row else ('옮기거나 새로 넣을 사업', '사업')
        if was is None or any(row[k] != was[k] for k in CARRIED[title][1]):
            self.lost.append(f"{what}: 판정 파일이 바뀌어 지금 사업표에 없거나, 번호나 이름을 고치셨습니다. {' | '.join(s[:100] for s in row.values() if s)}")
        elif row.get('확인') or row.get('답'):
            self.gone.append(f'{one} {next(iter(row.values()))}')

    def read_answer(self, title, q, row, was):
        name, now, tip = f"정할것 {q['순번']}", str(q.get('답') or ''), str(q.get('추천') or '')
        new, first, seen = row['답'], was['답'] if was else '', (was or row).get('추천', '')
        stale = '' if equal(seen, tip) else f'엑셀을 만든 뒤 추천이 {turned(seen, tip)} 바뀌'
        if first and now and not new:
            if now == first:
                edit(q, '답', '')
                q.setdefault('지우신것', {})['답'] = first
            self.hold(q, name, f"적혀 있던 답 '{first}'을(를) 지우셨습니다. "+('답을 비워 두었으니 다시 여쭈세요.' if now == first else f"그 뒤에 적은 답 '{now}'은(는) 그대로 두었습니다."), f"(답 '{first}'을(를) 지우심)")
        elif new and new == first and not now and q.get('지우신것', {}).get('답') == new:          # 다른 분이 지우신 것이다
            self.wiped.append(name)
        elif new and new != now and not (new == first and now):
            if agreed(new) and row.get('추천') not in (None, '', seen):         # 추천을 고치고 '추천대로'라고 하셨다
                new = row['추천']
            elif agreed(new) and stale:
                return self.hold(q, name, f"{stale}어 답 '{new}'을(를) 옮기지 않았습니다. 다시 여쭈세요.")
            elif stale:
                self.lost.append(f"{name}: 답 '{new}'은(는) 옮겼지만 {stale}었습니다. 뜻이 맞는지 보세요.")
            self.wish(q, q, '답', new, first, row, name, title)

    def read_dept(self, title, x, mark, row, was):
        """새 부서. 4번 시트에서는 옮기자고 하지 않은 사업의 부서도 고치신다."""
        name, key = f"{x['번호']} {x['이름']}".strip(), '새부서' if x is mark else '부서'
        new, now, first = row['새 부서'], x.get(key) or '', was['새 부서'] if was else row.get('처음 부서')         # 처음 부서는 '처음 값'이 없던 엑셀의 숨은 칸
        if title[0] == '4' and first in (None, new):
            return
        first = now if first is None else first
        if MASK in first+new:         # 이름을 가린 부서 이름은 본디 이름으로 읽는다
            new, first = (next((d for d in (now, *self.depts) if equal(d, s)), s) for s in (new, first))
        if new != first:
            if new not in self.depts:
                return self.hold(mark, name, f"새 부서 '{new}'이(가) 부서 목록에 없어 확인과 함께 옮기지 않았습니다. 옮기지 않으려면 확인에 '제외'를 고릅니다.", f"(새 부서를 '{new}'(으)로 적으심)")
            self.wish(x, mark, key, new, first, row, name, title)
        if title[0] == '2':
            body = (was or row).get('넣을 글', words(mark))
            self.read_mark(title, mark, name, row, was, f'새 부서가 {turned(first, now)}' if new == first != now else '' if equal(body, words(mark)) else f'넣을 글이 {turned(body, words(mark))}')

    def read_text(self, title, r, row, was):
        name, new, now = tag(r), row['바꿀 글'], words(r).strip()
        first = was['바꿀 글'] if was else now
        if new != first and MASK in new+first:
            if (named := unveil(new, first, now)) is None:
                return self.hold(r, name, f"고쳐 주신 글에 이름을 가린 {MASK}의 수가 달라 누구인지 알 수 없습니다. 확인도 옮기지 않았습니다. 적으신 글: {new[:80]}", new)
            new, first = named, now if equal(first, now) else first
        if new != first:
            if not new:
                return self.hold(r, name, f"바꿀 글 '{now[:40]}'을(를) 지우셨습니다. 빼자는 뜻인지, 그대로 두자는 뜻인지 여쭈세요. 확인도 옮기지 않았습니다.", '(바꿀 글을 지우심)')
            if '바꿀' not in NEEDS.get(r['작업'], ''):
                return self.hold(r, name, f"'{new}'라고 적으셨지만 '{r['작업']}'에는 옮길 수 없습니다. 판정 파일에서 "+("'본문'을" if r['작업'] == '새 사업' else "'바꾸기'로")+' 고치세요. 확인도 옮기지 않았습니다.', new)
            self.wish(r, r, '바꿀', new, first, row, name, title)
        stale = '' if new != first or equal(first, now) else f'바꿀 글이 {turned(first, now)}'
        for x in self.table['사업'] if r['작업'] == '새 사업' and was else ():
            if x['번호'] == r['사업'] and not equal(was['부서'], goal(x)) and (id(x), '부서') not in self.wishes:
                stale = f"새 부서가 {turned(was['부서'], goal(x))}"
        self.read_mark(title, r, name, row, was, stale)

    def read_mark(self, title, x, name, row, was, stale):
        """확인 칸. stale은 엑셀을 만든 뒤에 바뀌어 선생님이 보지 못하신 것."""
        word, first, now = row['확인'], was['확인'] if was else '', x.get('확인') or ''
        key = word.lower().replace(' ', '')
        new = '승인' if key in YES else '제외' if key in NO else ''
        if first and now and not word:
            x['확인'] = '' if now == first else now
            x.setdefault('지우신것', {})['확인'] = first
            self.hold(x, name, f"적혀 있던 확인 '{first}'을(를) 지우셨습니다. "+('반영하지 않게 비워 두었으니 빼자는 뜻인지 여쭈세요.' if now == first else f"그 뒤에 말씀하신 '{now}'은(는) 그대로 두었습니다."), f"(확인 '{first}'을(를) 지우심)")
        elif not word and not now and stale and x.get('새부서', '-'):          # 말로 '전부 승인'이라고 하셔도, 보신 것과 달라진 줄은 여쭌다
            self.hold(x, name, f"엑셀을 만든 뒤 {stale} 바뀌었습니다. 보신 것과 다르니 다시 여쭈세요.")
        elif word and word == first and not now and x.get('지우신것', {}).get('확인') == word:          # 다른 분이 지우신 것이다
            self.wiped.append(name)
        elif word and not (word == first and now):          # 빈칸은 아직 안 적으신 것이다
            if not new:
                self.hold(x, name, f"확인 칸의 '{word}'을(를) 승인이나 제외로 읽을 수 없습니다.", word)
            elif stale:
                self.hold(x, name, f"엑셀을 만든 뒤 {stale} 바뀌어 확인 '{word}'을(를) 옮기지 않았습니다.", word*(new == '제외'))
            else:
                self.wish(x, x, '확인', new, first, row, name, title)

    def settle(self):
        """모은 것을 사업표에 적는다."""
        for said in self.wishes.values():
            x, mark, key, new, first, row, name, _ = said[0]
            old, kept = str(x.get(key) or ''), key != '확인' and mark.get('확인') == '승인' and not row.get('확인')
            if key == '확인' and id(mark) in self.doubt:
                continue
            if len({t[3] for t in said}) > 1:
                self.hold(mark, name, ('확인 칸을 시트마다 다르게 적으셔서' if key == '확인' else '새 부서 칸을 시트마다 다르게 적으셔서 확인도')+' 옮기지 않았습니다. 어느 쪽인지 여쭈세요. '+', '.join(f"'{t[-1]}'에는 {t[3]}" for t in said), f"(시트마다 {' / '.join(t[3] for t in said)}(으)로 다르게 적으심)")
            elif new != old:
                if kept or old not in ('', first) and (key in ('답', '확인') or key in x.get('고치기전', {})):
                    self.over.append(f"{name}: {self.LABEL[key].split()[-1]} {turned(old, new)}"+' 고치셨습니다. 전에 받은 승인은 그대로 두었습니다.'*kept)
                if key == '부서' and mark.get('위치') == old:           # 부서 끝에 넣기로 한 새 사업
                    edit(mark, '위치', new)
                if key == '확인':
                    x['확인'] = new
                else:
                    edit(x, key, new)
                self.count[self.LABEL[key]] += 1
                if key in ('바꿀', '새부서') and mark.get('확인') == '제외' and (id(mark), '확인') not in self.wishes:
                    self.hold(mark, name, f"'제외'로 적힌 줄의 {self.LABEL[key].split()[-1]}을(를) '{new}'(으)로 고치셨습니다. 이렇게 반영하자는 뜻인지 여쭈세요. 아직 '제외'로 두었습니다.")


# 판정 파일에 적는 칸. 첫 칸이 꼭 있어야 하고, 고침은 작업마다 꼭 채울 칸이 다르다
COLUMNS = {'부서': '이름 표지 뒤에 범위', '사업': '번호 이름 부서 범위 제목묶음 담당 과제 판정 새부서 이유 의견 확인',
           '고침': '작업 사업 위치 지금 바꿀 갈래 왜 쪽 원문 중요 확인 모양 빼고 뒤에 본문 알릴부서 남는자리 따라', '정할것': '물음 추천 이유 부서 답 쪽 원문', '살필것': '무엇 어디서 결정'}
# 본문을 고칠 까닭. 여기에 들지 않는 고침은 하지 않는다
KINDS = ('의무', '새 과제', '대상', '횟수', '시기', '방법', '금액', '이름', '학교', '오류', '옮김')
NEEDS = {'바꾸기': '위치 지금 바꿀', '넣기': '위치 바꿀', '칸': '위치 바꿀', '모두 바꾸기': '위치 지금 바꿀', '행 넣기': '위치 바꿀', '행 지우기': '위치', '지우기': '위치',
         '옮기기': '위치 뒤에', '베끼기': '위치 뒤에', '메모': '위치 지금 바꿀', '참고': '바꿀', '새 사업': '사업 위치 본문'}


def twice(path):
    """한 묶음 { }에 두 번 적은 이름. 그대로 읽으면 앞의 것이 말없이 사라진다."""
    found = []

    def pairs(items):
        found.extend(k for k, n in Counter(k for k, _ in items).items() if n > 1 and not k.startswith('_'))
        return dict(items)

    json.loads(path.read_text(encoding='utf-8-sig'), object_pairs_hook=pairs)
    return found


def read_part(path):
    """판정 파일을 읽어 (내용, 잘못 적은 곳)을 돌려준다. 칸 이름이 틀리거나 빠진 것을 그냥 넘기면 문장이 말없이 지워진다."""
    part, data = {}, load_json(path)
    wrong = [f"{path.name}: '{k}'을(를) 두 번 적었습니다. 하나로 합치세요. 그대로 두면 앞의 것이 사라집니다." for k in twice(path)]
    if not isinstance(data, dict):
        return part, [f'{path.name}: {{"사업": {{…}}, "고침": […]}} 꼴로 적으세요.']
    for key, rows in data.items():
        if key.startswith('_') or rows is None:         # _로 시작하는 것은 설명이다
            continue
        if key not in COLUMNS:
            wrong.append(f"{path.name}: 모르는 이름 '{key}'. {', '.join(COLUMNS)} 가운데서 적으세요.")
            continue
        if not isinstance(rows, dict if key == '사업' else list):
            wrong.append(f"{path.name}: '{key}'은(는) " + ('{"1-2-3-1": {"판정": "고치기"}}처럼 번호마다' if key == '사업' else '[{…}, {…}]처럼 목록으로')+' 적으세요.')
            continue
        part[key], known = type(rows)(), COLUMNS[key].split()
        for n, row in rows.items() if key == '사업' else enumerate(rows, 1):
            at = f"{path.name}의 {key} {n}"+'번째'*(key != '사업')
            if not isinstance(row, dict):
                wrong.append(f'{at}: {{"칸": "글"}} 꼴로 적으세요.')
                continue
            row = {k: v if k == '쪽' or isinstance(v, (list, dict)) else str(v) for k, v in row.items() if v is not None and not k.startswith('_')}      # null은 빈칸과 같다
            if extra := [k for k in row if k not in known]:
                wrong.append(f"{at}: 모르는 칸 {', '.join(extra)}. 쓸 수 있는 칸은 {', '.join(known)}입니다.")
            if odd := [k for k, v in row.items() if k not in ('표지', '모양') and isinstance(v, (list, dict)) != (k in ('과제', '본문'))]:
                wrong.append(f"{at}: {', '.join(odd)} 칸의 꼴이 다릅니다. 과제와 본문은 목록으로, 나머지는 글로 적으세요.")
            need = [] if key == '사업' else known[:1]+NEEDS.get(row.get('작업'), '').split()
            if key == '고침' and row.get('작업') not in NEEDS:
                wrong.append(f"{at}: 작업 '{row.get('작업', '')}'. {', '.join(NEEDS)} 가운데서 적으세요.")
            elif lost := [k for k in need if not str(row.get(k) or '').strip() and not (row.get('작업') == '칸' and k == '바꿀' and k in row)]:      # 표의 칸은 비우기도 한다
                wrong.append(f"{at}: {', '.join(lost)} 칸이 비었습니다." + (" 글을 빼려면 '지우기'를 쓰거나, 남길 앞뒤 말까지 지금과 바꿀에 적으세요." if '바꿀' in lost else ''))
            if key == '고침' and row.get('갈래'):         # '새 의무', '의무(신규)'처럼 말을 붙여 적기도 한다
                row['갈래'] = next((k for k in KINDS if squeeze(k)[0] in squeeze(row['갈래'])[0]), row['갈래'])
            if key == '고침' and row.get('작업') == '지우기' and not str(row.get('갈래') or '').strip() and '빈 줄' in f"{row.get('지금')}{row.get('왜')}":          # 쪽을 맞추려고 빼는 빈 줄에는 따로 댈 까닭이 없다
                row['갈래'] = '오류'
            if key == '고침' and row.get('작업') in NEEDS and row['작업'] not in ('메모', '참고') and row.get('갈래') not in KINDS:
                wrong.append(f"{at}: 갈래 '{row.get('갈래', '')}'. {', '.join(KINDS)} 가운데 고칠 까닭 하나를 적으세요. 댈 수 없으면 '참고'로 돌리거나 빼세요.")
            if key == '사업':
                part[key][n] = row
            else:
                part[key].append(row)
    return part, wrong


PER_FILE = ('과제', '판정', '이유', '담당', '의견')          # 사업의 칸 가운데 파일마다 다르게 적을 수 있는 것
BLANK = {'사업': {'번호': '', '이름': '', '부서': '', '범위': '', '제목묶음': '', '담당': '', '과제': [], '판정': '', '새부서': '', '이유': '', '의견': '', '확인': ''},
         '고침': dict.fromkeys(('사업', '위치', '지금', '바꿀', '쪽', '원문', '중요', '확인'), ''), '정할것': {'부서': '', '답': ''}, '살필것': {'결정': ''}, '부서': {}}


def likeness(key, r):
    """다시 합칠 때 같은 줄인지 견주는 값. 도구가 채워 넣은 '지금'은 판정 파일에 없는 글이라 견주지 않는다."""
    if key != '고침':
        return squeeze(r[COLUMNS[key].split()[0]])[0]           # 부서는 이름, 정할것은 물음, 살필것은 무엇
    return tuple(str(r.get(k) or '') for k in ('사업', '작업', '위치', '바꿀', '본문', '뒤에', '지금') if k != '지금' or r.get('작업') not in FILLED)


def replace(table, parts):
    """[(판정 파일 이름, 내용)]을 사업표에 넣고, 이어 가지 못한 선생님의 결정을 돌려준다.
    전에 그 파일에서 나온 것은 통째로 갈아 끼우되, 같은 고침과 물음은 순번과 확인과 선생님이 고친 값을 잇는다.
    여러 파일에 있는 줄은 '판정파일'에 /로 이어 적어, 한 파일만 다시 합쳐도 다른 파일이 적은 것은 남는다."""
    unseal(table)
    names, lists, told = {name for name, _ in parts}, ('부서', '고침', '정할것', '살필것'), []
    before = {key: [dict(r) for _, r in numbered(table, key)] for key in ('고침', '정할것')}
    last = table['끝순번']['고침']

    def index(key):     # 선생님이 고친 줄은 고치기 전의 글로도 찾는다
        return {likeness(key, v): r for r in table[key] for v in (r, {**r, **r.get('고치기전', {})})}

    def rest(files):
        return '/'.join(f for f in files.split('/') if f not in names)

    def join(files, name):
        return '/'.join(sorted({*filter(None, files.split('/')), name}))

    def stays(r):       # 이번에 합치는 파일에서만 나온 줄은 빠진다. 계획서에서 뽑았거나 손으로 적은 줄은 남는다
        if not r.get('판정파일'):
            return True
        r['판정파일'] = rest(r['판정파일'])
        return bool(r['판정파일'])

    def home_file(r):
        return (r.get('판정파일') or '').split('/')[0]

    def latest(x, key):
        files = x['적은파일'][key]
        x[key] = files[max(files)] if files else type(x[key])()

    def give(x, key, name, value):      # 과제, 판정, 결정 같은 것은 적은 파일마다 기억해 둔다. 여러 곳에 적혔으면 이름이 맨 뒤인 파일을 따른다
        x.setdefault('적은파일', {}).setdefault(key, {'': x[key]} if x.get(key) else {})[name] = value
        latest(x, key)

    def owner(r):       # 비워 두면 위치로 알고, 이름으로 적었으면 번호로 맞춘다
        if r['사업'] in codes:
            return r['사업']
        if not r['사업']:
            at = re.match(r'(\d+)/(\d+)', str(r.get('위치', '')))
            return next((k for k, x in codes.items() if at and covers(x.get('범위'), int(at[1]), int(at[2]))), '')
        said = squeeze(r['사업'])[0]
        return next((k for k, x in codes.items() if said in (squeeze(x['이름'])[0], squeeze(x['번호']+x['이름'])[0])), r['사업'])

    were = {id(x): dict(x) for x in table['사업']}
    for x in table['사업']:       # 선생님이 고친 값은 잠시 걷어 두고, 판정 파일이 적은 값끼리 견준다
        x.update(x.pop('고치기전', {}))
        if x.get('새부서파일'):
            x['새부서파일'] = rest(x['새부서파일'])
            x['새부서'] = x['새부서'] if x['새부서파일'] else ''       # 옮기라고 적은 파일이 모두 다시 합쳐진다. 새부서가 빠졌으면 옮기기를 취소한 것이다
    for x in (*table['사업'], *table['살필것']):
        for key, files in x.get('적은파일', {}).items():        # 이번에 합치는 파일이 적었던 것은 거두고 새로 적은 것을 받는다
            if names & set(files):
                x['적은파일'][key] = {f: v for f, v in files.items() if f not in names}
                latest(x, key)
    waiting = [x for x in table['사업'] if not stays(x)]          # 새로 넣을 사업. 이번에 다시 나오지 않으면 빠진다
    old = {key: index(key) for key in lists}
    for key in lists:
        table[key] = [r for r in table[key] if stays(r)]
    codes, have = {x['번호'] or x['이름']: x for x in table['사업']}, {key: index(key) for key in lists}
    for name, part in parts:
        for code, values in part.get('사업', {}).items():
            x = codes.get(code)
            if x is None or x in waiting:
                if not (values.get('이름') and values.get('부서')):
                    raise Problem(f"{name}: 사업 '{code}'이(가) 사업표에 없습니다. 번호를 그대로 적으세요. 새로 넣을 사업이면 이름과 부서도 적으세요.")
                if x is None:
                    x = codes[code] = {**BLANK['사업'], '번호': code, '판정': '새로 넣기'}
                    table['사업'].append(x)
                else:
                    waiting.remove(x)
                x.update(이름=values['이름'], 부서=values['부서'], 판정파일=name)
            elif any(values.get(k) and x[k] and squeeze(values[k])[0] != squeeze(x[k])[0] for k in ('이름', '부서')):
                raise Problem(f"{name}: 번호 '{code}'은(는) 이미 '{x['이름']}'({', '.join(filter(None, (x['부서'], x.get('판정파일'))))})의 것입니다. "
                              "새로 넣을 사업이면 쓰지 않은 번호를 적고, 부서를 옮기려면 '새부서'에 적으세요.")
            elif x.get('판정파일') and values.get('이름'):
                x['판정파일'] = join(x['판정파일'], name)
            if new := values.get('새부서'):
                x['새부서파일'] = join(x.get('새부서파일', '') if x.get('새부서') == new else '', name)
            for k in PER_FILE:
                if values.get(k):
                    give(x, k, name, values[k])
            if values.get('확인') and x.get('확인') and values['확인'] != x['확인']:
                told.append(f"사업 {code} {x['이름']}: 판정 파일의 확인 '{values['확인']}'이(가) 사업표의 '{x['확인']}'과(와) 다릅니다. 사업표의 것을 두었으니 --ok나 --no로 적으세요.")
            x.update({k: v for k, v in values.items() if v and k not in PER_FILE and not (k in ('번호', '이름', '부서', '확인') and x.get(k))})      # 빈칸은 아직 모르는 것이다. 이미 있는 값을 지우지 않는다
        for key in lists:
            for r in part.get(key, []):
                r = {**BLANK[key], **r}
                if key == '고침':
                    r['사업'] = owner(r)
                same = likeness(key, r)
                if one := have[key].get(same):          # 다른 파일에도 있는 줄이면 빈칸만 채운다. 같은 물음은 적힌 부서 모두에 묻고, 한쪽이라도 비웠으면 모든 부서에 묻는다
                    if key == '정할것':
                        r['부서'] = one['부서'] = ', '.join(dict.fromkeys(w.strip() for w in f"{one['부서']},{r['부서']}".split(','))) if one.get('부서') and r['부서'] else ''
                    if key == '살필것' and r['결정']:
                        give(one, '결정', name, r['결정'])
                    one.update({k: v for k, v in r.items() if v and not one.get(k)})
                    if one.get('판정파일'):
                        one['판정파일'] = join(one['판정파일'], name)
                        if home_file(one) == name:      # 같은 자리에 넣는 글은 파일에 적은 차례대로 들어간다
                            table[key].remove(one)
                            table[key].append(one)
                    continue
                was = old[key].get(same, {})
                wrote, r['적은것'] = was.get('적은것', {}), {k: r[k] for k in ('지금', '답', '확인') if r.get(k)}           # 판정 파일이 적은 값. 비워서 다시 합치면 거둔 것이다
                carried = [k for k in ('순번', '확인', '지금', '답', '결정', '적은파일', '지우신것', '_어디') if was.get(k) and (k == '확인' or not r.get(k)) and not (not r.get(k) and wrote.get(k) == was[k] and k != '확인')]
                if r.get('확인') and r['확인'] == wrote.get('확인') and not was.get('확인') and was.get('지우신것', {}).get('확인'):          # 판정 파일은 그대로인데 선생님이 엑셀에서 지우신 것이다
                    told.append(f"{key} {was['순번']}: 선생님이 확인 '{r['확인']}'을(를) 지우셨으므로 판정 파일에 남은 것을 따르지 않고 비워 두었습니다.")
                    r['확인'] = ''
                if r.get('확인') and was.get('확인') and r['확인'] != was['확인']:
                    fresh = r['확인'] != wrote.get('확인')
                    told.append(f"{key} {was['순번']}: 판정 파일의 확인 '{r['확인']}'이(가) 사업표의 '{was['확인']}'과(와) 다릅니다. "+('이번에 새로 적은 판정 파일을 따랐습니다.' if fresh else '사업표의 것을 두었습니다.'))
                    carried = [k for k in carried if k != '확인' or not fresh]
                for k, v in was.get('고치기전', {}).items():
                    if (r.get(k) or '') in ('', v):         # 판정 파일이 그 칸을 그대로 두었으면 선생님이 고친 값이 남는다
                        edit(r, k, was[k])
                    elif r[k] != was[k]:
                        told.append(f"{key} {was['순번']}: 선생님이 적은 {k} '{was[k]}' 대신 판정 파일이 새로 적은 '{r[k]}'을(를) 따랐습니다.")
                if key == '살필것' and (mine := r['결정']):
                    r.update({'결정': '', **{k: was[k] for k in ('결정', '적은파일') if k in was}})
                    give(r, '결정', name, mine)
                r.update({k: was[k] for k in carried if k == '확인' or not r.get(k)}, 판정파일=name)
                have[key][same] = r
                table[key].append(r)
    table['사업'] = [x for x in table['사업'] if x not in waiting]
    for x in table['사업']:
        was, k = were.get(id(x), x), '새부서' if x.get('범위') else '부서'          # 새로 넣을 사업은 선생님이 부서를 고치신다
        mine, new = was.get('고치기전', {}), x.get(k) or ''
        if new == (mine.get(k, was.get(k)) or ''):
            if k in mine:
                edit(x, k, was[k])
                for r in table['고침']:         # 글을 고쳐 새 순번을 받은 '새 사업'도 선생님이 고르신 부서에 넣는다
                    if (r.get('작업'), r.get('사업'), r.get('위치')) == ('새 사업', x['번호'], new):
                        edit(r, '위치', was[k])
        elif new != was.get(k):         # 옮길 곳이 바뀌었으면 확인을 다시 받는다
            r = x if k == '새부서' else next((r for r in table['고침'] if (r['작업'], r['사업']) == ('새 사업', x['번호'])), x)
            if r.get('확인') and (new or r['확인'] != '제외') or k in mine:        # 옮기지 말라고 하신 것이 빠진 것은 뜻대로 된 것이다
                told.append(f"사업 {x['번호']} {x['이름']}: 선생님이 확인한 새 부서 '{was[k]}'({r.get('확인') or '확인 전'})을(를) 판정 파일이 " + (f"'{new}'(으)로 바꿔 확인을 비웠습니다." if new else '빼서 옮기기를 취소했습니다.'))
            r['확인'] = ''
    for key in lists[1:]:       # 한 파일만 다시 합쳐도 모두 합쳤을 때와 차례가 같다
        table[key].sort(key=home_file)
    told += [f"살필것 '{c['무엇'][:40]}': 결정이 "+', '.join(f"{f or '사업표'}에는 '{v[:40]}'" for f, v in sorted(files.items()))+'로 서로 다릅니다. 맨 뒤의 것을 따랐습니다.'
             for c in table['살필것'] if len(set((files := c.get('적은파일', {}).get('결정', {})).values())) > 1 and names & set(files)]
    now = {key: dict(numbered(table, key)) for key in before}
    for r in before['고침']:
        new = next((n for n, x in now['고침'].items() if n > last and all((x.get(k) or '') == (r.get(k) or '') for k in ('사업', '작업', '위치'))), 0)
        if r['순번'] not in now['고침'] and (r.get('확인') or r.get('고치기전')) and (new or r.get('확인') != '제외'):       # 제외한 고침이 빠진 것은 뜻대로 된 것이다
            told.append(f"{tag(r)} '{(words(r) or str(r.get('지금') or ''))[:40]}'({r.get('확인') or '확인 전'}): 판정 파일에서 " + (f'바뀌어 고침 {new}이(가) 되었습니다.' if new else '빠졌습니다.'))
    for q in before['정할것']:
        name, new = f"정할것 {q['순번']}", now['정할것'].get(q['순번'])
        if q.get('답') and new is None:
            told.append(f"{name} '{q['물음'][:30]}'의 답 '{q['답']}': 판정 파일에서 물음이 바뀌거나 빠졌습니다.")
        elif q.get('답') and not new.get('답'):
            told.append(f"{name} '{q['물음'][:30]}'의 답 '{q['답']}': 판정 파일에서 답이 빠져 비웠습니다. 선생님이 정하신 것이면 판정 파일의 '답'에 다시 적으세요.")
        elif q.get('답') and new.get('답') == q['답'] and not equal(q.get('추천'), new.get('추천')):
            change = turned(q.get('추천') or '', new.get('추천') or '')
            if agreed(q['답']) and q.get('추천'):          # 답하실 때 보신 추천이 답이다
                edit(new, '답', q['추천'])
                told.append(f"{name}: '{q['답']}'라고 답하신 뒤 추천이 바뀌어, 답을 그때의 추천 '{q['추천']}'(으)로 적었습니다.")
            elif not equal(q['답'], new.get('추천')):
                told.append(f"{name}: '{q['답']}'라고 답하신 뒤 추천이 {change} 바뀌었습니다. 답은 그대로 두었으니 뜻이 맞는지 보세요.")
    return told


def orphans(table, paths, folder):
    """판정 파일은 없는데 거기서 온 것이 사업표에 남은 것. 파일을 지우거나 이름을 바꾸면, 빼려던 고침까지 그대로 반영된다."""
    left = defaultdict(Counter)
    for key in ('고침', '정할것', '살필것', '사업'):
        for r in table[key]:
            left[r.get('판정파일') or '']['새 사업' if key == '사업' else key] += 1
            left[r.get('새부서파일') or '']['옮기기'] += 1
    return [f"{name}: {', '.join(f'{k} {n}건' for k, n in count.items())}. 지웠거나 이름을 바꾼 파일이면 같은 이름으로 {{}}만 적어 만들고 함께 합치세요. 그래야 사업표에서도 빠집니다."
            for name, count in left.items() if name.endswith('.json') and '/' not in name and not any((d/name).exists() for d in {folder, *(p.parent for p in paths)})]


def merge(table, paths, folder):
    read = [read_part(path) for path in paths]
    if wrong := [w for _, bad in read for w in bad]:
        raise Problem(f'판정 파일에서 고칠 곳 {len(wrong)}곳. 고친 뒤 다시 합치세요. 아직 아무것도 합치지 않았습니다.\n'+'\n'.join('  '+w for w in wrong[:40]))
    for path, (part, _) in zip(paths, read, strict=True):
        if path.name == ASKED:          # 결정이 빈 줄은 사업표의 것을 베껴 둔 것이라 합칠 것이 없다
            part['살필것'] = [c for c in part.get('살필것', []) if c.get('결정', '').strip()]
    told = replace(table, [(path.name, part) for path, (part, _) in zip(paths, read, strict=True)])
    empty = [x['번호'] or x['이름'] for x in table['사업'] if not x.get('판정')]
    print(f"판정 파일 {len(paths)}개를 합쳤습니다. 고침 {len(table['고침'])}건, 정할 것 {len(table['정할것'])}건.",
          f"아직 판정이 없는 사업 {len(empty)}개: {', '.join(empty[:20])}" if empty else '모든 사업에 판정이 있습니다.')
    show('판정 파일이 바뀌어 선생님께 다시 확인받을 것', told)
    show('지금은 없는 판정 파일에서 온 것이 사업표에 남아 있습니다', orphans(table, paths, folder))


def code_cells(table, book):
    """앞쪽 표에서 사업 이름과 교육청 과제 번호가 한 줄에 있는 칸. (사업에 이은 과제의 번호로 바꾸는 고침, 사업이나 과제를 찾지 못한 줄, 건너뛴 표).
    우리 사업과 이어진 번호 칸이 셋에 하나도 안 되면 교육청 과제를 늘어놓은 표다. 이름이 우연히 같은 줄만 바꾸면 그 표의 번호가 뒤섞인다."""
    from outline import plain_code
    names, shape = [(squeeze(x['이름'])[0], x) for x in table['사업'] if len(squeeze(x['이름'])[0]) >= 4], re.compile(r'\d-\d{1,2}-\d{1,2}')
    own, out, left, passed, homes = {plain_code(x) for x in table['사업']}, [], [], [], {squeeze(n)[0] for n in dept_names(table)}
    titles = {x.get('제목묶음') for x in table['사업']}          # 묶음 제목의 번호는 --names가 맞춘다
    mine_ = [(w.strip(), r) for r in table['고침'] for w in apply.several(r.get('위치')) if r.get('작업') in ('칸', '바꾸기', '모두 바꾸기', '행 지우기') and apply.approved(r, True)]

    def fixed(at, code):          # 그 번호 칸을 고치거나 그 행을 빼는 고침이 있나. 같은 행의 부서 칸만 고친 것은 아니다
        row = at.split(',')[0]
        return any(w == at or w == row and (r['작업'] == '행 지우기' or code in squeeze(str(r.get('지금') or ''))[0]) for w, r in mine_)


    def task_name(row, heads, c, x):         # 그 줄에 과제 이름이 따로 적혀 있나. 번호만 바꾸면 어느 해에도 없는 번호와 이름의 짝이 된다
        name = squeeze(x['이름'])[0]
        return next((s for k, s in row.items() if k != c and (abs(k-c) == 1 or re.search('과제|정책|방향|주요업무', squeeze(heads.get(k, ''))[0])) and len(re.findall('[가-힣]', s)) >= 4
                     and not re.search(r'부장|교사|담당|학기|학년|연중|수시|\d\s*회|\d\s*월', s) and not ((w := squeeze(s)[0]) in name or name in w or w in homes or in_charge_of(w))), '')

    def in_charge_of(w):
        return any(len(w) < len(h)+6 and h in w for h in homes)

    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            if f'{sec}/{i}' in titles or any(covers(x.get('범위'), sec, i) for x in table['사업']):
                continue
            for n, tbl in enumerate(outer_tables(p)):
                cells, rows, heads = defaultdict(dict), [], {}
                for (r, c), tc in cells_of(tbl).items():            # 여러 줄에 걸친 칸은 똑같이 걸친 칸끼리 한 줄로 본다
                    cells[r, tc.find(P+'cellSpan').get('rowSpan')][c] = cell_text(tc, ' ').strip()
                    heads.update({c: cell_text(tc, '')} if r == 0 else {})
                for (r, tall), row in cells.items():
                    words = {c: squeeze(s)[0] for c, s in row.items()}
                    if not (codes := {c: w for c, w in words.items() if shape.fullmatch(w) and not re.search(r'\d\s+\d', row[c])}):          # 체육관 시간표의 '1-1 1-2'는 학급이다
                        continue
                    found = ([x for name, x in names if name in words.values()]          # 비고에 다른 사업의 이름이 적힌 줄도 있다. 이름이 똑같은 칸을 먼저 본다
                             or [x for name, x in names if tall == '1' and len(name) >= 6 and any(name in w or len(w) >= 6 and w in name for w in words.values())])
                    line = ' '.join(words.values())           # 이름을 줄여 적은 줄도 네 마디인 사업 번호가 있으면 우리 사업이다
                    linked = len(found) == 1 or own & {*re.findall(r'\d+(?:-\d+){3,}', line)} or found and all(squeeze(x['이름'])[0] in line for x in found)
                    rows.append((r, row, codes, found, bool(linked)))
                same = Counter((c, k == plain_code(found[0])) for _, _, codes, found, _ in rows if len(found) == 1 for c, k in codes.items())
                mine = {c for c, ok in same if ok and same[c, True] >= same[c, False]}          # 학교의 사업 번호를 적은 열. 세 마디면 과제 번호와 꼴이 같다
                new, lost, every, ours = [], [], [], 0
                for r, row, codes, found, linked in rows:
                    line = ' | '.join(s[:30] for s in row.values() if s)
                    every, ours = every+[line]*max(1, len(codes.keys()-mine)), ours+linked
                    codes = [c for c, k in codes.items() if (k != plain_code(found[0]) if len(found) == 1 else k not in own or same[c, False] and c not in mine)]
                    tasks = [c for c in codes if c not in mine]
                    sure = tasks if len(tasks) == len(found) == 1 and found[0].get('과제') else []
                    if sure and (beside := task_name(row, heads, sure[0], found[0])):
                        sure = []
                        line += f" (옆 칸 '{beside[:24]}'이(가) 작년 과제 이름일 수 있습니다. 올해 과제 {found[0]['과제'][0]}의 번호와 이름으로 함께 고치세요)"
                    new += [{'사업': found[0]['번호'] or found[0]['이름'], '작업': '칸', '위치': f'{sec}/{i}#{n}:{r},{c}', '지금': row[c],
                             '바꿀': found[0]['과제'][0], '왜': '앞쪽 표의 교육청 과제 번호를 이 사업에 이은 올해 과제로 맞춤', '쪽': '', '원문': '',
                             '갈래': '이름', '중요': '권장', '확인': '', '판정파일': '(과제 번호)'} for c in sure if squeeze(row[c])[0] not in found[0]['과제']]
                    right = {k for x in found for k in x.get('과제') or ()}          # 이미 올해 번호다
                    if codes := [c for c in codes if c not in sure and squeeze(row[c])[0] not in right and not fixed(f'{sec}/{i}#{n}:{r},{c}', squeeze(row[c])[0])]:
                        what = f"본문의 번호는 {plain_code(found[0])}" if len(found) == 1 else '본문에서 이 사업을 찾지 못함'
                        lost.append(f'{sec}/{i}#{n}:{r},{codes[0]}  {line}'+f' (사업 번호 열. {what})'*(codes[0] in mine))
                if ours*3 >= len(every):
                    out, left = out+new, left+lost
                elif new or lost:
                    passed.append(f'{sec}/{i}#{n}  번호 칸 {len(every)}곳 가운데 우리 사업과 이어진 것은 {ours}곳이다. 첫 줄 "{every[0][:60]}"')
    return out, left, passed


def same_department(table, book):
    """새로 세울 부서가 조직도나 업무분장표에 다른 이름으로 이미 있나."""
    out = []
    for name in [d['이름'] for d in table.get('부서', []) if not d.get('범위')]:
        key, seen = squeeze(name)[0], {}
        for sec in sorted(book.sections):
            for i, p in enumerate(book.tops(sec)):
                for said in (*(part.text for part in passages(p)), *(s for box in p.iter(P+'tc', P+'drawText') if len(s := ''.join(own_text(q) for q in box.findall(P+'subList/'+P+'p') or box.findall(P+'p'))) < 24)):          # 조직도에는 이름이 여러 줄로 나뉘어 있다
                    for w in re.findall(r'[가-힣·/]{2,14}(?:부|실|팀)(?![가-힣])', squeeze(said)[0]):
                        if w != key and SequenceMatcher(None, re.sub('[·/]', '', w), re.sub('[·/]', '', key), False).ratio() >= .7:
                            seen.setdefault(w, f'{sec}/{i}')
        if seen and not spots('\n'.join(text(p) for root in book.sections.values() for p in root), name):
            out.append(f"새 부서 '{name}'은(는) 계획서에 {', '.join(f'{w}[{at}]' for w, at in list(seen.items())[:4])}(으)로 적혀 있습니다. 같은 곳이면 이미 있는 이름을 쓰세요.")
    return out


def old_tasks(table, book, pages, tasks):
    """묶음 제목과 표에 적힌 과제 이름 가운데 새 주요업무와 다른 것. [{'이름', '곳'(문서에 나온 수), '번호', '새이름'(번호가 같은 새 과제), '비슷'(가장 비슷한 새 과제), '같은과제'(이름만 바뀌었나), '자리'}]
    번호가 그대로이고 이름이 조금 달라진 것만 이름이 바뀐 과제로 본다. 둘로 나뉘거나 번호가 옮겨 간 것은 사람이 정한다. 이름까지 그대로인 과제의 수를 함께 돌려준다."""
    def like(a, b):
        return SequenceMatcher(None, squeeze(a)[0], squeeze(b)[0], False).ratio()

    whole, depts, ours = '\n'.join(pages), {squeeze(x['부서'])[0] for x in table['사업']}, {squeeze(x['이름'])[0] for x in table['사업']}
    names, out, kept = {}, [], 0
    head = re.compile(r'\s*(\d+(?:-\d+)+)(?:[.)]\s*|\s+|(?=[가-힣]{4}))(\S.*)', re.S)
    new_line = re.compile(r'\s*(?:\d+(?:-\d+)+(?:[.)\s]|$|[가-힣]{4})|[^\w\s(（「『‘“\[〔【<])')
    tail = re.compile(r'\s*(?:[(（\[〔【<][^()（）\[\]〔〕【】<>]*[)）\]〕】>]|[★☆※◎●◆].*|[·․….]{3,}.*)\s*$', re.S)          # 이름 뒤에 덧붙인 부서, 표시, 쪽 번호. '인공지능(AI) …'의 괄호는 이름이다

    def trimmed(name):          # 덧붙인 부서, 표시, 쪽 번호만 뗀다. '(7대 영역)'처럼 이름에 든 괄호를 떼고 바꾸면 괄호가 두 번 남는다
        short = tail.sub('', name).strip()
        rest = squeeze(name)[0][len(squeeze(short)[0]):]
        return short if rest and (rest[0] in '★☆※◎●◆·….' or office(rest.strip('()（）[]〔〕【】<>'))) else name

    def office(s):
        return s in depts or bool(re.fullmatch('.{1,10}(부|실|팀|센터)|(담당|주관).*|신규|중점', s))

    def mine(name):         # 좁은 표에는 사업 이름을 줄여 적기도 한다
        w = squeeze(name)[0]
        return any(s in w or len(w) >= 5 and w in s or SequenceMatcher(None, w, s, False).ratio() >= .6 for s in ours if s)

    def note(name, code, at, titled=False):
        name = name if squeeze(name)[0] == squeeze(tasks.get(code, ''))[0] else trimmed(name)
        key = squeeze(name)[0]
        if len(re.findall('[가-힣]', key)) >= 5 and key not in depts and (titled or key in names or key not in ours):          # 묶음 제목에 적힌 이름이면 우리 사업과 이름이 같아도 과제다
            told = names.setdefault(key, (name, Counter(), {}))
            told[1][code] += 1
            told[2][at] = None

    def lines_in(node):         # 칸이나 문단마다 (주소에 쓸 문단, 이어 붙인 글, 한 조각으로 적혔나)
        for _, parts in groupby(passages(node), lambda part: next(part.para.iterancestors(P+'tc'), part.para)):
            some = []
            for part in (part for part in parts if part.text.strip()):
                if some and part.para is not some[-1].para and new_line.match(part.text):          # 한 칸에 과제를 여럿 적었거나, 이름 아래에 세부 항목을 적었다
                    yield some[0].para, ' '.join(q.text.strip() for q in some), len(some) == 1
                    some = []
                some.append(part)
            if some:
                yield some[0].para, ' '.join(q.text.strip() for q in some), len(some) == 1

    broken = set()
    for where in dict.fromkeys([*(x['제목묶음'] for x in table['사업'] if x.get('제목묶음')), *(m[0] for r in table.get('고침', []) if r.get('작업') == '베끼기' and '#' not in str(r.get('위치')) and (m := re.match(r'\d+/\d+', str(r['위치']))))]):          # 앞장에서 베껴 실을 특색사업의 묶음 제목도
        try:
            p = nodes_at(book, where)[0]
        except Problem:
            if any(x.get('제목묶음') == where for x in table['사업']):          # 사업표를 뽑은 계획서가 아니다
                raise
            continue            # '베끼기'에 잘못 적은 주소는 검사할 때 고침의 번호와 함께 알린다
        spot = address(where)[:2]
        parts = [(para, part.text.strip()) for part in passages((outer_tables(p) or [p])[0]) if part.text.strip() for para in [part.para]]
        codes, words = [w for _, w in parts if re.fullmatch(r'\d+(?:-\d+)+[.)]?', w)], [(q, w) for q, w in parts if re.search('[가-힣]', w) and squeeze(w)[0] not in depts]
        for n, (q, w) in enumerate(words if len(parts) <= 8 else []):          # 사업 이름을 늘어놓은 장 표지에는 교육청 과제 이름이 없다
            m = head.fullmatch(w)
            note(m[2] if m else re.sub(r'^\d+[.)]\s+', '', w), m[1] if m else codes[n].rstrip('.)') if len(codes) == len(words) else '', where_is(*spot, p, q), True)
    for sec in sorted(book.sections):           # 앞쪽 표에는 '1-1-1. 과제 이름'으로, 또는 번호와 이름이 옆 칸으로 나뉘어 적혀 있다
        for i, top in enumerate(book.tops(sec)):
            found, apart, before = [], [], ('', None)
            for q, said, single in lines_in(top):
                row = next(q.iterancestors(P+'tr'), None)
                if (m := head.fullmatch(said)) and m[1].count('-') == 2 and 5 <= len(m[2]) <= 61:
                    found.append((m[2], m[1], q, single))
                elif row is not None and before[1] is row and re.fullmatch(r'\d+-\d+-\d+[.)]?', before[0].strip()) and 5 <= len(said) <= 61:
                    apart.append((said, before[0].strip().rstrip('.)'), q, single))
                before = said, row
            sure = len(apart) >= 5 and 3*sum(mine(n) for n, *_ in apart) < len(apart)          # 우리 사업을 늘어놓은 표가 아니다
            for name, code, q, single in found+apart*sure:
                note(name.strip(), code, where_is(sec, i, top, q))
                if not single:          # 두 줄로 나뉜 이름은 한 번에 바꿀 수 없다. 보여 주기만 한다
                    broken |= {squeeze(tail.sub('', name))[0], squeeze(trimmed(name))[0]}
    text_ = '\n'.join(squeeze(text(p))[0] for root in book.sections.values() for p in root)
    for key, (name, codes, places) in names.items():
        sure = [c for c, _ in codes.most_common() if c]
        code = sure[0] if sure else ''
        same, best = tasks.get(code, ''), max(tasks, key=lambda c: (like(name, tasks[c]), c == code), default='')
        stem = squeeze(re.sub('(을|를)? ?[가-힣]+습니다$', '', same))[0]           # '○○를 키우겠습니다'를 '○○ 키우기'로 적은 것은 같은 이름이다
        if same and key.startswith(squeeze(same)[0]) and ((rest := key[len(squeeze(same)[0]):]) == '' or office(rest.strip('()'))) or not same and key in whole or same.endswith('다') and stem and key.startswith(stem):          # 이름 뒤에 부서를 덧붙인 것도 그대로인 과제다
            kept += bool(same)
            continue
        out.append({'이름': name, '곳': text_.count(key), '번호': code, '새이름': same, '비슷': f'{best} {tasks[best]}' if best and best != code and like(name, tasks[best]) >= .6 else '',
                    '같은과제': bool(same) and len(sure) == 1 and best == code and key not in broken and not same.endswith('다') and like(name, same) >= .5, '자리': list(places)})
    return out, kept


def renamed(rows, tasks, pages):
    """이름만 바뀐 과제를 '모두 바꾸기' 고침으로. 그 이름을 본 자리에서만 바꾼다."""
    at = {c: n for c, (n, _) in task_pages(pages, tasks).items()}
    at.update({c: n for c in {r['번호'] for r in rows}-at.keys() if (n := quoted(tasks.get(c, ''), pages, 0))})          # 본문에서 제목을 찾지 못한 과제는 차례의 쪽을 적는다
    return [{'작업': '모두 바꾸기', '위치': ','.join(w if '#' in w else f'{w}-{w}' for w in r['자리']), '지금': r['이름'], '바꿀': r['새이름'], '왜': f"올해 주요업무에는 과제 {r['번호']}의 이름이 '{r['새이름']}'(으)로 적혀 있다.", '갈래': '이름',
             '중요': '꼭', '쪽': str(at[r['번호']]) if r['번호'] in at else '', '원문': r['새이름'] if r['번호'] in at else ''} for r in rows if r['같은과제']]


def plain_name(said):
    """'다양한 공교육으로 미래역량을 키우겠습니다'처럼 문장으로 적힌 과제를 표와 제목에 적는 꼴로. '다양한 공교육으로 미래역량 키우기'"""
    m = re.fullmatch(r'(.+?)(?:을|를)?\s+([가-힣]+?)(하)?겠습니다', said.strip())
    return said if not m else f"{m[1]} {m[2]}{'' if m[3] else '기'}"


def by_programs(table, book, rows, tasks, pages):
    """번호의 뜻이 바뀌었거나 이름이 크게 달라진 과제를, 그 묶음 제목이나 표의 줄에 딸린 사업에 이은 과제로 고친다. (고침, {(번호, 이름): [(자리, {과제: 딸린 사업들})]}: 정하지 못한 것)"""
    import follow
    reader, seen, heads, at_page = follow.Follow(table, book, {}), {}, defaultdict(list), {c: n for c, (n, _) in task_pages(pages, tasks).items()}
    for x in table['사업']:
        if x.get('제목묶음'):
            heads[x['제목묶음']].append(x)

    def under(at, old):         # 그 자리에 딸린 사업. 한 칸에 과제를 여럿 적었으면 옛 번호로 시작하는 사업만
        top, _, rest = at.partition('#')
        some = heads.get(top, [])
        if not some and rest:
            sec, i, n, r, c = address(at)
            if (key := f'{top}#{n}') not in seen:
                seen[key] = reader.read(key, tables_of(book.tops(sec)[i])[n], next((q['이름'] for q in table['부서'] if covers(q.get('범위'), sec, i)), ''))
            v = seen[key]
            some = [e[3] for e in v.entries if r <= e[0] < r+follow.tall(v.grid[r, c])] if (r, c) in v.grid else []
            told = {k for e in v.entries for k in range(e[0], e[0]+follow.tall(v.grid[e[0], e[1]]))}
            if some and any(k not in told and any(v.lines.get((k, z)) for z in v.names) for k in range(r, r+follow.tall(v.grid[r, c]))):          # 이름을 달리 적어 어느 사업인지 모르는 줄이 함께 있다
                return []
        mine = [x for x in some if old and follow.plain_code(x).startswith(old+'-')]
        return list({id(x): x for x in mine or some}.values())

    def fixes(at, r, code):
        part, a, b = find_once(nodes_at(book, at), r['이름'], '')
        name, m = plain_name(tasks[code]), re.search(r'(\d+(?:-\d+)+)([.)]?\s*)$', part.text[:a])
        why = f"올해 주요업무에는 과제 {code}의 이름이 '{tasks[code]}'(으)로 적혀 있다."+(f" 작년의 {r['번호']}은(는) 올해 다른 과제를 가리킨다." if r['번호'] and r['번호'] != code else '')
        cell = next(part.para.iterancestors(P+'tc'), None)
        if any(squeeze(name)[0] in squeeze(own_text(q))[0] for q in (cell if cell is not None else part.para).iter(P+'p')):          # 같은 칸에 이미 그 과제가 있다
            raise Problem('')
        base = {'사업': '', '작업': '바꾸기', '왜': why, '갈래': '이름', '중요': '꼭', '쪽': str(at_page.get(code, '')), '원문': tasks[code] if code in at_page else ''}
        if m:
            return [{**base, '위치': at, '지금': part.text[m.start():b], '바꿀': code+m[2]+name}]
        out = [{**base, '위치': at, '지금': r['이름'], '바꿀': name}]
        if r['번호'] and r['번호'] != code:          # 번호가 옆 칸에 있다
            sec, i, n, row, col = address(at)
            left = [k for k, tc in cells_of(tables_of(book.tops(sec)[i])[n]).items() if k[1] < (col or 0) and k[0] <= (row or 0) < k[0]+follow.tall(tc) and any(own_text(q).strip().rstrip('.)') == r['번호'] for q in tc.iter(P+'p'))]          # 같은 번호가 여러 줄에 적힌 표가 많다. 그 줄을 지나는 칸만 본다
            if not left:
                raise Problem('')
            spot = max(left, key=lambda k: k[1])
            out.append({**base, '위치': f'{sec}/{i}#{n}:{spot[0]},{spot[1]}', '지금': r['번호'], '바꿀': code})
        return out

    made, open_ = [], defaultdict(list)
    for r in (r for r in rows if not r['같은과제']):
        steps = r['번호'].count('-')+1 if r['번호'] else 3
        for at in r['자리']:
            want = defaultdict(list)
            for x in under(at, r['번호']):
                if x.get('과제'):
                    want['-'.join(x['과제'][0].split('-')[:steps])].append(x['번호'] or x['이름'])
            try:
                if len(want) != 1 or (code := next(iter(want))) not in tasks or not r['번호'] and (re.search('특색|중점|역점|우리 ?학교', r['이름']) or not any(w in squeeze(tasks[code])[0] for w in cores(r['이름']) if len(w) > 1)) or any(q['위치'] == at and spots(q['바꿀'], plain_name(tasks[code])) for q in made):          # 한 칸의 두 과제가 하나로 합쳐졌으면 사람이 줄을 뺀다
                    raise Problem('')
                made += fixes(at, r, code)
            except Problem:
                open_[r['번호'], r['이름']].append((at, dict(want)))
    return made, open_


def approve(table, said, mark, doubt=(), fresh=()):
    """'전부', '꼭', '고침3', '고침3-9', '사업1-2-3-1', '정할것3'이 가리키는 줄. (줄들, 알릴 말)을 돌려주고 적지는 않는다.
    뭉뚱그려 승인하신 말로는 이미 제외하신 줄과 여쭐 것이 남은 줄(doubt)을 뒤집지 않는다. 번호를 하나만 말씀하시면 그 줄은 바꾼다.
    보신 적이 없는 줄(fresh)은 '전부'와 '꼭'으로는 승인하지 않고, 번호나 범위로 적어야 한다."""
    fixes, asks = dict(numbered(table)), dict(numbered(table, '정할것'))
    moving = {x['번호'] or x['이름']: x for x in table['사업'] if x.get('새부서') not in ('', None, x['부서'])}
    moving.update((r['사업'], r) for r in fixes.values() if r.get('작업') == '새 사업')         # 2번 시트에 함께 보이는 새 사업
    leaving = {x['번호'] or x['이름']: (x, rows) for x in table['사업'] if (rows := parting(table, x))}         # 2-2 시트의 사업은 짝이 되는 고침을 한꺼번에
    sure, wide, ranged, shown, named = [], [], set(), [], set()          # 콕 집어 말씀하신 줄, 뭉뚱그려 말씀하신 줄, 그 가운데 번호의 범위로 말씀하신 것, 알릴 말, 사업을 집어 말씀하신 짝(id)
    for w in (w.strip() for w in said.split(',')):
        if w == '전부':
            wide += [*fixes.values(), *moving.values()]
        elif w.replace(' ', '') in ('정할것', '정할것전부', '추천대로'):
            if mark != '승인':
                raise Problem(f"{w}: 추천과 다르게 정하셨으면 --no 대신 판정 파일의 '답'에 정하신 말을 적어 다시 합치세요.")
            wide += [q for q in asks.values() if hers(q) and q.get('추천') and not str(q.get('답') or '').strip()]
        elif w.replace(' ', '') == '바뀐것' and mark == '승인':          # 엑셀을 드린 뒤에 바뀐 줄만 따로 보여 드리고 승인받았다
            some = [x for x in (*fixes.values(), *moving.values()) if id(x) in fresh]
            if not some:
                open_ = [f"고침{n}" for n, r in fixes.items() if r.get('작업') != '참고' and not said_of(r)]
                shown.append("마지막으로 엑셀을 만든 뒤에 바뀐 것이 없습니다."+(f" 그 엑셀을 선생님께 보이고 승인받았으면 번호로 적으세요. 확인이 빈 것: {', '.join(open_[:30])}" if open_ else ''))
            wide, ranged, some = wide+some, ranged | set(map(id, some)), [x for x in some if id(x) not in doubt]
            shown += [f"{tag(x)} {words(x)[:40]}" if '작업' in x else f"사업 {x['번호']} {x['이름']}: {x['부서']} → {x['새부서']}" for x in some]
        elif w == '꼭':
            wide += [r for r in fixes.values() if r.get('중요') == '꼭']
        elif m := re.fullmatch(r'(고침|정할 ?것)\s*(\d+)(?:-(\d+))?', w):
            key, lo, hi = m[1].replace(' ', ''), int(m[2]), int(m[3] or m[2])
            rows, last = fixes if key == '고침' else asks, table['끝순번'][key]
            if not 1 <= lo <= hi <= last:
                raise Problem(f'{key}은 1부터 {last}까지입니다. {w}')
            if rows is asks and mark != '승인':
                raise Problem(f"{w}: 추천과 다르게 정하셨으면 --no 대신 판정 파일의 '답'에 정하신 말을 적어 다시 합치세요.")
            some, gone = [rows[n] for n in range(lo, hi+1) if n in rows], [str(n) for n in range(lo, hi+1) if n not in rows]
            if gone:
                shown.append(f"{key} {', '.join(gone)}: 지금은 없는 번호입니다. 판정 파일을 고치면서 빠졌거나 새 번호를 받았습니다.")
            if not some:
                raise Problem(shown[-1])
            for x in some:
                if rows is fixes:
                    shown.append(f"{tag(x)} {str(x.get('지금') or '')[:30]} → {words(x)[:40]}")
                elif lo < hi and x.get('답'):          # 범위로 말씀하셨으면 이미 적은 답은 둔다
                    continue
                elif not x.get('추천'):
                    shown.append(f"정할것 {x['순번']}: 추천이 비어 있어 답을 적지 못했습니다. 정하신 말을 판정 파일의 '답'에 적어 다시 합치세요.")
                    continue
                else:
                    old = str(x.get('답') or '')
                    shown.append(f"정할것 {x['순번']} {x['물음'][:30]} → {x['추천'][:40]}"+f" (전에 적은 답 '{old[:30]}' 대신)"*(old != '' and not agreed(old)))
                (sure if lo == hi else wide).append(x)
                ranged |= {id(x)} if rows is fixes else set()          # 정할것은 추천이 바뀌어도 번호가 그대로다. 범위로 말씀하셨으면 바뀐 추천은 보신 적이 없는 것이다
        elif w.startswith('사업') and w[2:].strip() in moving:
            sure.append(x := moving[w[2:].strip()])
            sure += leaving.get(w[2:].strip(), (x, []))[1] if mark == '제외' else []          # 합치면서 새부서도 적은 사업
            shown.append(f"{tag(x)} {words(x)[:40]}" if '작업' in x else f"사업 {x['번호']} {x['이름']}: {x['부서']} → {x['새부서']}")
        elif w.startswith('사업') and w[2:].strip() in leaving:
            x, rows = leaving[w[2:].strip()]
            (sure if mark == '제외' else wide).extend(rows)          # 승인은 이미 제외하신 고침을 뒤집지 않는다
            ranged |= set(map(id, rows))
            named |= set(map(id, rows))
            shown.append(f"사업 {x['번호']} {x['이름']}: {x['판정']}의 고침 {', '.join(str(r['순번']) for r in rows)}")
        elif mark == '제외' and (new := next((d['이름'] for d in table['부서'] if not d.get('범위') and squeeze(d['이름'])[0] == squeeze(w.removeprefix('부서'))[0]), '')):          # 새 부서를 세우지 않는다
            into = [k for x in table['사업'] if (x.get('새부서') or x['부서']) == new for k in [x['번호'] or x['이름']] if k in moving]
            sure += [moving[k] for k in into]
            shown.append(f"새 부서 {new}: 거기로 옮기거나 새로 넣을 사업 {', '.join(into) or '없음'}")
        else:
            raise Problem(f"'{w}'을(를) 알 수 없습니다. 전부, 꼭, 바뀐것(엑셀을 드린 뒤에 바뀐 것만), 고침3, 고침3-9, 정할것(추천대로 모두), 정할것3, 사업번호(옮기거나 새로 넣거나 합칠 사업), 새 부서의 이름(--no에만) 가운데서 적으세요.")
    kept = {id(x): f"고침{x['순번']}" if '작업' in x else f"정할것{x['순번']}" if '물음' in x else f"사업{x['번호'] or x['이름']}" for x in wide if mark == '승인' and (x.get('확인') == '제외' or id(x) in doubt and id(x) not in named or id(x) in fresh and id(x) not in ranged)}
    for x in sure:
        kept.pop(id(x), None)
    if new := [v for k, v in kept.items() if k in fresh and k not in doubt]:
        shown.append(f"엑셀을 드린 뒤에 바뀌었거나 새로 생겨 승인하지 않은 것: {', '.join(new)}. 선생님께 이것만 다시 보이고 승인받았으면 --ok 바뀐것, 몇 개만이면 '고침3-9'처럼 번호로 적으세요.")
    if refused := [v for k, v in kept.items() if k not in doubt and k not in fresh]:
        shown.append(f"이미 제외하셔서 그대로 둔 것: {', '.join(refused)}. 승인으로 바꾸려면 번호를 하나씩 적으세요.")
    if open_ := [v+(f"('{why[:40]}')" if (why := table.get(HELD, {}).get(v, '')) and why[0] != '(' else '') for k, v in kept.items() if k in doubt]:
        shown.append(f"여쭐 것이 남아 승인하지 않은 것: {', '.join(open_)}. 위에 적은 까닭이나 옆에 적으신 말을 보고 다시 여쭈세요. 하기로 하셨으면 번호를 하나씩 적습니다.")
    return list({id(x): x for x in (*wide, *sure) if id(x) not in kept}.values()), shown


TOLD = '본알림'          # 검사가 앞서 보인 '살펴볼 것'의 표시
HELD = '여쭐줄'          # 사업표에 남겨 두는, 다시 여쭐 줄 {이름: 적으신 말}. 번호를 콕 집어 말씀하실 때까지 다른 승인에 휩쓸리지 않는다. 적으신 말이 없는 줄은 엑셀을 새로 만들어 보여 드리면 푼다
UNSEEN = '보신적없음'          # 사업표에 남겨 두는, 엑셀을 만든 뒤 새로 생기거나 바뀌어 아직 선생님이 보시지 않은 줄들. 엑셀을 새로 만들면 비운다


def lines_of(table):
    """{선생님이 확인하실 줄의 이름: 그 줄}. 부서를 옮기는 사업은 옮길 곳까지가 이름이다."""
    rows = {f'{key}{n}': r for key in ('고침', '정할것') for n, r in numbered(table, key) if r.get('작업') != '참고'}
    return rows | {f"사업{x['번호'] or x['이름']}→{x['새부서']}": x for x in table['사업'] if x.get('새부서') not in ('', None, x['부서'])}


def said_of(r):
    return str(r.get('답' if '물음' in r else '확인') or '').strip()


def shown_of(r):
    """선생님이 엑셀에서 보시는 알맹이. 같은 번호라도 이것이 달라졌으면 보신 적이 없는 것이다."""
    return [r.get(k) or '' for k in (('물음', '추천') if '물음' in r else ('작업', '바꿀', '본문', '뒤에'))]


def unseen(table, before, seen=None):
    """합치기 전(before)에 없던 줄, 글이나 추천이 달라진 줄, 앞서 돌렸을 때 새로 생긴 줄(seen) 가운데 아직 확인이 빈 것의 이름. 한 번도 합친 적 없는 사업표면 비어 있다.
    엑셀을 드린 적이 있으면(seen이 있으면) 그때 확인하실 줄이 하나도 없었더라도 새로 생긴 것은 보신 적이 없다."""
    return [k for k, r in lines_of(table).items() if (before or seen is not None) and (k not in before or k in (seen or ()) or shown_of(before[k]) != shown_of(r)) and not said_of(r)]


def keep_unseen(table, before):
    """사업표에 고침을 더한 뒤에 부른다. 엑셀을 드린 뒤에 바뀌거나 새로 생긴 것은 '--ok 전부'가 휩쓸지 않는다. before는 더하기 전의 lines_of를 베껴 둔 것이다."""
    if UNSEEN in table:
        table[UNSEEN] = unseen(table, before, table[UNSEEN])


def accept(table, ok, no, doubt=()):
    """말로 들은 승인(ok)과 제외(no)를 적는다. 하나라도 잘못 적었으면 아무것도 적지 않고 멈춘다. doubt는 여쭐 것이 남은 줄(id)이다. 보신 적이 없는 줄은 '전부'로 승인하지 않는다."""
    fresh = {id(r) for k, r in lines_of(table).items() if k in table.get(UNSEEN, [])}
    doubt = {*doubt, *(id(r) for k, r in lines_of(table).items() if k in table.get(HELD, {}))}
    for mark, rows, shown in [(mark, *approve(table, said, mark, doubt, fresh)) for said, mark in ((ok, '승인'), (no, '제외')) if said]:
        for x in rows:
            if '물음' in x:
                edit(x, '답', '추천대로')
            else:
                x['확인'] = mark
        asked = sum('물음' in x for x in rows)
        print(', '.join([f'{mark} {len(rows)-asked}건']*(len(rows) > asked)+[f'추천대로 정한 것 {asked}건']*(asked > 0)) or '적은 것이 없습니다.', *shown[:60], sep='\n  ')
    if UNSEEN in table:
        table[UNSEEN] = [k for k, r in lines_of(table).items() if k in table[UNSEEN] and not said_of(r)]
    if HELD in table and not (left := {k: table[HELD][k] for k, r in lines_of(table).items() if k in table[HELD] and not said_of(r)}):
        del table[HELD]
    elif HELD in table:
        table[HELD] = left


def asking(table):
    """'이건 하지 말죠'처럼 옆에 적으시기만 하고 아직 번호로 정하지 않으신 줄. {이름: (그 줄, 적으신 말)}"""
    held = table.get(HELD, {})
    return {k: (r, held[k]) for k, r in lines_of(table).items() if held.get(k) and not said_of(r)}


def still(table):
    """적으신 말이 있어 다시 여쭐 줄을 화면에 보이는 말로"""
    return [f"{tag(r) if '작업' in r else k}: "+(one_line(why)[:80] if why[0] == '(' else f"'{one_line(why)[:60]}'") for k, (r, why) in asking(table).items()]


STILL = '옆에 말씀을 적으셔서 다시 여쭐 것. 번호로 말씀하실 때까지 초안에도 다른 승인에도 넣지 않습니다'


def waiting(table):
    """확인이 비어 있어 반영할 때 빠질 고침과 옮길 사업"""
    return [f'{tag(r)} {words(r)[:50]}' for _, r in numbered(table) if r.get('작업') != '참고' and not str(r.get('확인') or '').strip()] + [
        f"사업 {x['번호']} {x['이름']}: {x['부서']} → {x['새부서']}" for x in table['사업'] if x.get('새부서') not in ('', None, x['부서']) and not str(x.get('확인') or '').strip()]


def settled(table, loose=True):
    """{사업: 고침을 반영하면 맡을 부서}. 합치거나 없애거나 넣지 않으면 '합침'이다. loose면 확인이 빈 것도 승인된 것으로 본다."""
    fixes = [r for r in table['고침'] if apply.approved(r, loose)]
    whole = [r for r in fixes if re.match(r'\d+/\d+(?![^,]*#)', str(r.get('위치') or ''))]
    added, out = {r.get('사업') for r in fixes if r.get('작업') == '새 사업'}, {}
    anew = {str(r['위치']) for r in whole if r['작업'] == '넣기'}
    for x in table['사업']:
        to = x['새부서'] if x.get('새부서') and apply.approved(x, loose) else x['부서']
        if x.get('범위'):
            head = spans(x['범위'])[0][:2]
            if any(r['작업'] == '지우기' and covers(r['위치'], *head) for r in whole) and '{}/{}'.format(*head) not in anew:          # 제목을 지우고 그 자리에 새로 적은 사업은 남는다
                to = '합침'
            for r in whole:          # '새부서' 대신 '옮기기'로 직접 옮긴 사업
                if r['작업'] == '옮기기' and covers(r['위치'], *head) and (m := re.match(r'(\d+)/(\d+)', str(r.get('뒤에') or ''))):
                    to = next((q['이름'] for q in table['부서'] if q.get('범위') and covers(q['범위'], int(m[1]), int(m[2]))), to)
        elif x['번호'] not in added:
            to = '합침'
        out[x['번호'] or x['이름']] = to
    return out


def followed(r):
    """follow.py가 적은 고침이 맞춘 {사업: 그때 정한 부서}. 부서를 적지 않은 옛 판정 파일이면 None이다."""
    return {k: to or None for w in str(r.get('따라') or '').split(',') for k, _, to in [w.strip().partition('→')] if k}


def out_of_step(table):
    """옮기거나 합치기로 한 결정이 바뀌었거나 아직 승인되지 않았는데, 그것에 맞춘 '따라 고치기'만 승인된 것. {까닭: [고침]}"""
    programs, out, told = {x['번호'] or x['이름']: x for x in table['사업']}, defaultdict(list), set()
    for loose in (True, False):
        now = settled(table, loose)
        for _, r in numbered(table):
            if id(r) in told or not r.get('따라') or not apply.approved(r, loose):
                continue
            why = []
            for k, to in followed(r).items():
                x = programs.get(k)
                here = '합침' if x is None or not x.get('범위') else x['부서']          # 아무것도 하지 않았을 때
                if x is None or now[k] != to if to else now.get(k, here) == here:
                    name = f"{k} {(x or {}).get('이름', '')[:20]}".strip()
                    why.append(f"{name}({to or '옮길 곳'}에서 {now[k]}(으)로 바뀜)" if x is not None and now[k] != here else f"{name}({'옮기거나 합치거나 넣지 않기로 하심' if loose else '아직 승인하지 않으심'})")
            if why:
                out[', '.join(why)].append(r)
                told.add(id(r))
    return out


def named_in(table, q):
    """물음과 추천에 번호나 이름이 나오는 사업들. '하늘부 17'처럼 부서 이름을 붙인 번호도 찾는다."""
    said = f"{q.get('물음', '')} {q.get('추천', '')}"
    return [x for x in table['사업'] if len(squeeze(x['이름'])[0]) > 3 and squeeze(x['이름'])[0] in squeeze(said)[0] or '-' in x['번호'] and re.search(rf"(?<![\d-]){re.escape(x['번호'])}(?![\d-])", said)
            or re.match('[가-힣].*\\d', x['번호']) and re.search(re.escape(squeeze(x['번호'])[0])+r'(?!\d)', squeeze(said)[0])]


def terms(s):
    """글에서 무엇을 어떻게 하자는 말인지 알려 주는 낱말과 수. '학교 예산으로 한다'의 예산, '2학기에 한다'의 2학기."""
    return {squeeze(a)[0] for a in amounts(s)} | facts(s) | {w for w in cores(s) if not re.fullmatch(f'{EASY}|(?:{GO}{SOFT}*)+', w)}


def leaning(table, q, now):
    """추천에 맞춰 적어 둔 것 가운데, 이 물음이 정하는데 답과 어긋난 것. [(그 줄들, 부를 말)]. 답에 적으신 부서로 옮기게 이미 고쳐 두었으면 뺀다. now는 settled(table)"""
    said, about = squeeze(str(q.get('답') or ''))[0], f"{q.get('물음', '')} {q.get('추천', '')}"

    def wanted(dept):           # '숲부 말고 바다부로'의 바다부. 추천한 부서라면 '숲부로 옮기지 말고'나 '숲부는 일이 많으니'처럼 거절하시며 부르기도 하신다
        if squeeze(dept)[0] in squeeze(str(q.get('추천') or ''))[0]:
            return any(squeeze(dept)[0] in squeeze(part)[0] and not NAY.search(part) and assents(part, f'{dept}로 옮긴다. 맡는다. 둔다.', str(q.get('물음') or ''))
                       for part in re.split(r'[,.;!\n]|(?<=말고)|(?<=지만)|(?<=으니)|(?<=니까)|(?<=아니라)|(?<=아니고)', str(q.get('답') or '')))
        return any(not re.match('(?:은|는|이|가|을|를|으로|로)?(?:말고|아니|빼고|대신)', said[b:]) for _, b in spots(said, dept))

    some, fixes, programs = [], [r for _, r in numbered(table)], named_in(table, q)
    for x in programs:
        k = x['번호'] or x['이름']
        to, name = now[k], f"{x['번호']} {x['이름'][:20]}".strip()
        if not x.get('범위'):
            if to != '합침' and re.search('새로|새 ?사업|넣|신설|만들|세[우운]', about):
                some.append(([r for r in fixes if (r.get('작업'), r.get('사업')) == ('새 사업', k)], f'{name}(새로 넣음)'))
        elif to == '합침':
            if re.search('합[치친쳐칠]|통합|하나로|없애|없앤|빼|뺀', about):
                some.append((parting(table, x) or [r for r in fixes if (r.get('작업'), r.get('사업')) == ('지우기', k)], f'{name}(합침)'))
        elif to != x['부서'] and re.search('옮|맡|부서|보[내낼]|넘[기길겨]|이관|주관|담당|자리', about) and not wanted(to):
            some.append(([x] if x.get('새부서') == to else [r for r in fixes if (r.get('작업'), r.get('사업')) == ('옮기기', k)], f"{name}({x['부서']} → {to})"))
    words_ = squeeze(about)[0]
    for d in table['부서']:          # 들어갈 사업이 없는 새 부서는 만들지 않는다
        if not d.get('범위') and squeeze(d['이름'])[0] in words_ and d['이름'] in now.values() and not wanted(d['이름']):
            into = {x['번호'] or x['이름'] for x in table['사업'] if now[x['번호'] or x['이름']] == d['이름']}
            some.append(([x for x in table['사업'] if x.get('새부서') == d['이름']]+[r for r in fixes if r.get('작업') == '새 사업' and r.get('사업') in into], f"새 부서 {d['이름']}"))
    some += [([r], f"고침 {r['순번']}(베끼기)") for r in fixes if r.get('작업') == '베끼기' and apply.approved(r, True) and any(len(w) > 3 and w in words_ for w in cores(str(r.get('지금') or r.get('_어디') or '')[:40]))]
    tip, theirs = squeeze(str(q.get('추천') or ''))[0], terms(q.get('추천') or '')
    named, mine = {w for group in called(str(q.get('물음') or ''), programs) for w in terms(' '.join(group))}, terms(q.get('답') or '')-theirs
    for r, _ in tied(table, q):         # 추천에 적은 수나 말로 고쳤는데 답에는 그 말이 없다. 답에 적으신 말로 고쳐 둔 것은 뺀다
        fresh = {squeeze(a)[0] for a in amounts(words(r))}-{squeeze(a)[0] for a in amounts(r.get('지금'))}
        hit = next((a for a in sorted(fresh) if a in tip and a not in said), '')
        if not hit and not (mine and all(w in squeeze(words(r))[0] for w in mine)):
            new, old = terms(words(r)), terms(r.get('지금') or '')
            hit = next((w for w in sorted(theirs-named) if w not in said and any(z.startswith(w) for z in new) and not any(z.startswith(w) for z in old)), '')          # '간식비는 학교 예산이다'의 예산
        if hit:
            some.append(([r], f"고침 {r['순번']}('{hit}'(으)로 고침)"))
    return some


def tied(table, q):
    """물음과 이어진 듯한 문장과 표의 고침. [(고침, 함께 나온 낱말과 수의 개수)]"""
    asked = f"{q.get('물음', '')} {q.get('추천', '')}"
    about, mine, out = {*cores(asked), *(squeeze(a)[0] for a in amounts(asked))}, {x['번호'] or x['이름'] for x in named_in(table, q)}, []
    for _, r in numbered(table):
        if r.get('작업') in ('메모', '참고', '새 사업', '옮기기', '베끼기') or r.get('따라') or not apply.approved(r, True) or r.get('갈래') in ('오류', '이름'):
            continue
        same = about & {*cores(' '.join(str(v or '') for v in (words(r), r.get('지금'), r.get('왜'), r.get('_어디')))), *(squeeze(a)[0] for a in amounts(words(r)))}
        if len(same) > (r.get('사업') not in mine):
            out.append((r, len(same)))
    return sorted(out, key=lambda t: -t[1])


def conflicts(table, every=False):
    """추천과 다르게 정하셨거나 나중에 정하기로 하신 물음인데 추천에 맞춰 적어 둔 것이 그대로 남은 것. [(정할것의 순번, 알릴 말, 남은 줄들)]. 다시 여쭈어 그대로 하기로 하신 것은 every일 때만 넣는다."""
    out, now = [], settled(table)
    for n, q in numbered(table, '정할것'):
        if str(q.get('추천') or '').strip() and stance(q, named_in(table, q)) == '다름' and (some := leaning(table, q, now)):
            out.append((n, f"정할것 {n}에 추천과 다르게 '{str(q['답']).strip()[:40]}'(이)라고 정하셨습니다. 추천에 맞춰 적어 둔 {', '.join(w for _, w in some[:6])}이(가) 남아 있으니, 답과 맞지 않으면 --no로 빼거나 판정 파일에서 고치세요.", [r for rows, _ in some for r in rows]))
    return [t for t in out if every or not insisted(table, t[1])]


def backing(table, q):
    """추천대로 되게 적어 둔 줄들. 제외하신 것까지 찾는다."""
    bare = {**table, **{key: [{**r, '확인': ''} for r in table[key]] for key in ('고침', '사업')}}
    same = {id(new): r for key in ('고침', '사업') for new, r in zip(bare[key], table[key], strict=True)}
    return [same[id(r)] for rows, _ in leaning(bare, {**q, '답': '아니요'}, settled(bare)) for r in rows]


def drafted_as(table):
    """확인을 기다리지 않고 만드는 초안의 사업표와, 초안에 넣지 않은 것. 확인이 빈 줄을 승인으로, 답이 빈 물음을 추천대로 적은 사본이다.
    추천과 다르게 답하신 물음에 맞춰 적어 둔 줄과, 옆에 말씀을 적으셔서 다시 여쭐 줄은 비워 둔다. 추천대로 되지 않은 물음에는 정했다고 적지 않는다."""
    t = copy.deepcopy(table)
    asks, name = dict(numbered(t, '정할것')), {id(r): k for k, r in lines_of(t).items()}
    out = {id(r): f"정할것 {n}에 '{one_line(asks[n]['답'])[:40]}'(이)라고 답하심" for n, _, rows in conflicts(t) for r in rows if not said_of(r)}
    out |= {id(r): one_line(why)[:60] if why[0] == '(' else f"옆에 '{one_line(why)[:40]}'(이)라고 적으심" for r, why in asking(t).values()}
    for x in (*t['고침'], *t['사업']):
        if ('작업' in x or x.get('새부서') not in ('', None, x['부서'])) and not said_of(x) and id(x) not in out:
            x['확인'] = '승인'
    now, idle = settled(t, False), []
    for n, q in asks.items():
        tip = str(q.get('추천') or '').strip()
        if hers(q) and not said_of(q) and tip and id(q) not in out:
            if any(not apply.approved(r, False) for r in backing(t, q)) or doing(str(q.get('물음') or ''), lead(tip)) and not nameless(t, q) and not carried(t, q, lead(tip), now):
                idle.append(f"정할것 {n}: 추천대로 하는 고침이나 옮기기가 초안에 없어 '이렇게 정함'으로 싣지 않습니다. {one_line(q['물음'])[:50]}")
            else:
                q['답'], q['초안답'] = '추천대로', True          # 선생님이 정하신 것이 아니다. split.py가 부서에 그렇게 알린다
    return t, [f"{name.get(k, '')}: {why}" for k, why in out.items() if k in name]+idle


def against(table):
    return [said for _, said, _ in conflicts(table)]


def swayed(table):
    """추천과 다르게 정하신 물음과 이어진 듯한 고침, 답의 뜻을 도구가 읽지 못한 물음. 알리기만 한다."""
    out, now, sure = [], settled(table), {n for n, *_ in conflicts(table, True)}
    for n, q in numbered(table, '정할것'):
        if not str(q.get('추천') or '').strip():          # 추천을 적지 않은 물음에는 맞춰 둔 것이 없다
            continue
        kind, said = stance(q, named_in(table, q)), str(q.get('답') or '').strip()[:40]
        mine = facts(said)-facts(str(q['추천']))          # 답에만 있는 부서와 날짜, 횟수
        if kind == '다름' and n not in sure and (some := [t for t in tied(table, q) if not mine or not all(w in squeeze(words(t[0]))[0] for w in mine)]):          # 답대로 고쳐 둔 것은 뺀다
            out.append(f"정할것 {n}에 추천과 다르게 '{said}'(이)라고 정하셨습니다. 추천에 맞춰 적은 고침이 남았는지 보고, 남았으면 --no로 빼세요: "+', '.join(f"고침 {r['순번']} '{words(r)[:30] or str(r.get('지금') or '')[:30]}'" for r, _ in some[:6]))
        elif kind == '모름' and hers(q) and (some := [w for _, w in leaning(table, q, now)] or [f"고침 {r['순번']}" for r, _ in tied(table, q)[:6]]):
            out.append(f"정할것 {n}의 답 '{said}'이(가) 추천과 같은 뜻인지 도구가 읽지 못했습니다. 적어 둔 {', '.join(some[:6])}이(가) 답과 맞는지 보세요.")
    return out


ACTS = re.compile('옮긴|옮기|옮겨|옮깁|합친|합치|합쳐|합칩|넣는|넣어|넣자|넣읍|넣습|세운|세우|세워|세웁|만든|만들|만듭|뺀다|빼고|지운|고친|바꾼|바꾸|바꿔|바꿉|베낀|싣는|줄인|줄여|늘린|늘려')
WAIT = re.compile(r'그대로(?! ?(?:베껴|옮겨|싣|실|넣))|둔다|두고|않는다|않고|말고|나중|이번에는|한꺼번에|한 번에|(?:온|은|한|진|준|본|인|난|된) (?:뒤|다음|후)|[가-힣]면(?=[\s,])|(?:받는|되는|오는) 대로')          # 지금 고칠 일이 아니라는 말


def doing(ask, say):
    """본문이나 부서를 바꾸자는 말인가. '연다, 둔다, 시작한다'는 새로 하자는 물음일 때만 그렇다."""
    return bool(ACTS.search(say) and not WAIT.search(say) or '새로' in ask and re.search('연다|둔다|시작한|시작하|엽시다|둡시다|합시다$', say) and not re.search('그대로|처럼|않|말고|[가-힣]면(?=[\\s,])', say)) and '언제' not in ask


AROUND = re.compile('앞장|뒷장|본문|본교|부서|계획서?|파일|사업|이름|내용|그림|올해|내년|새해|새로|하나|있는|없는|가지')          # 무엇을 물었는지 알려 주지 않는 말


def carried(table, q, say, now):
    """그 말(say)대로 되게 적어 둔 고침, 옮기기, 새 부서가 있나. 제외하신 것은 세지 않는다. now는 settled(table)"""
    live = [r for _, r in numbered(table) if r.get('작업') not in ('메모', '참고') and apply.approved(r, True)]
    fixed, ask, some = {r.get('사업') for r in live}, str(q.get('물음') or ''), named_in(table, q)

    def ready(x):         # 추천이 옮기자는 것이면 다른 문장을 고친 것으로는 안 된다
        k = x['번호'] or x['이름']
        if not x.get('범위'):           # 새로 넣을 사업
            return now[k] != '합침'
        if re.search('옮(?:긴|기|겨|깁)', say):
            return now[k] not in (x['부서'], '합침') or any(r.get('작업') in ('옮기기', '베끼기') and r.get('사업') == k for r in live)
        if re.search('합(?:친|치|쳐|칩)', say):
            return now[k] == '합침'
        return now[k] != x['부서'] or k in fixed

    if any(not d.get('범위') and d['이름'] in now.values() and squeeze(d['이름'])[0] in squeeze(f"{ask}{q.get('추천')}")[0] for d in table.get('부서', [])):          # 새 부서와 거기 넣을 사업을 함께 물었다
        return True
    if some:
        return any(map(ready, some))
    if '앞장' in ask and re.search('넣|싣|실', say) and any(r['작업'] == '베끼기' for r in live):          # 앞장의 특색사업을 부서 계획에도 실을까요?
        return True
    # 사업을 대지 않은 물음이면, 물음에서 다루는 것의 이름을 새로 적거나 옮기는 줄이 있는지 본다
    m, about = re.match(r'(.*?[가-힣0-9)）])[을를](?=\s)', ask), set()
    for s in (name_in(m[1]) if m else '', ask):          # 처음으로 '을, 를'이 붙은 말이 물음에서 다루는 것이다
        about = about or {w for z in terms(s) if len(w := re.sub(LINK, '', z)) > 1 and not AROUND.fullmatch(w)}
    said = [' '.join(terms(words(r))-terms(r.get('지금') or '')) if r.get('작업') not in ('옮기기', '베끼기') else f"{r.get('지금')} {r.get('왜')} {r.get('_어디')}" for r in live]
    said += [x['이름'] for x in table['사업'] if now[x['번호'] or x['이름']] not in (x['부서'], '합침') or not x.get('범위') and now[x['번호'] or x['이름']] != '합침']
    return any(any(len(w) > 3 and w in s for w in about) or 2*sum(len(w) for w in about if w in s) >= sum(map(len, about)) for s in map(lambda s: squeeze(s)[0], said))


def unwritten(table, told=False):
    """추천대로 정하시면 옮기거나 고칠 것이 생기는데, 그것을 아직 고침이나 새부서로 적어 두지 않은 물음. '--ok 정할것'은 답만 적으므로 그대로 두면 아무것도 바뀌지 않는다. 추천과 다르게 정하신 답도 본다. told면 답을 받은 물음만."""
    now, out, other = settled(table), [], []
    for n, q in numbered(table, '정할것'):
        said, tip, some = str(q.get('답') or '').strip(), str(q.get('추천') or ''), named_in(table, q)
        if told and not said:
            continue
        kind = stance(q, some) if hers(q) and tip.strip() else '모름'
        say = lead(tip) if kind in ('', '따름') else said if kind == '다름' and (acts(said)[0]-{'둠'} or not NAY.search(said)) else ''
        if not doing(str(q.get('물음') or ''), say) or nameless(table, q) or carried(table, q, say, now):          # 어느 사업인지 적지 않은 물음은 따로 알린다
            continue
        names = ', '.join(x['번호'] or x['이름'][:12] for x in some[:4]) or one_line(q['물음'])[:24]+'…'*(len(one_line(q['물음'])) > 24)
        (other if kind == '다름' else out).append(f'{n}({names})'+f" '{said[:30]}'"*(kind == '다름'))
    return ([f"추천대로 정하셔도 적어 둔 고침이 없어 아무것도 바뀌지 않는 물음: 정할것 {', '.join(out)}. '--ok 정할것'은 답만 적습니다. 추천대로 되면 할 고침과 옮기기를 판정 파일에 미리 적으세요."] if out else [])+(
        [f"추천과 다르게 정하셨는데 그 말씀대로 고친 것이 없는 물음: 정할것 {', '.join(other)}. 답만 적혀 있고 계획서는 바뀌지 않습니다. 말씀대로 할 고침과 옮기기를 판정 파일에 적으세요."] if other else [])


def thin(table):
    """판정과 이은 과제, 담당이 비거나 사실과 다른 것. 비어 있으면 부서를 가리는 검사가 말없이 아무것도 찾지 않는다."""
    old, out = [x for x in table['사업'] if x.get('범위')], []
    said = {r.get('사업') for r in table['고침'] if r.get('작업') not in ('메모', '참고', '옮기기') and r.get('갈래') not in ('오류', '이름', '옮김') and not only_dates(r) and apply.approved(r, True)}
    if same := [f"{x['번호']} {x['이름'][:14]}".strip() for x in old if x.get('판정') == '그대로' and (x['번호'] or x['이름']) in said]:
        out.append(f"판정은 '그대로'인데 본문을 고치는 사업 {len(same)}개: {', '.join(same[:20])}. 판정을 '고치기'로 바꾸세요. 선생님께 보이는 수가 달라집니다.")
    for key, what in (('담당', '업무분장표에서 맡은 부서나 팀이 다른 사업'), ('과제', '이은 사업이 없는 과제와 아직 쓰지 않은 항목')):
        empty = [x['번호'] or x['이름'] for x in old if not x.get(key)]
        if len(empty) > .3*len(old) and any(x.get('판정') for x in old):
            out.append(f"'{key}'이(가) 빈 사업 {len(empty)}개. "+(f"{', '.join(empty[:12])}{' …' if len(empty) > 12 else ''}. '그대로'인 사업에도 적어야 {what}을(를) 찾을 수 있습니다." if key != '담당' else
                                                                "업무분장표나 앞쪽 표, 제목 옆에 적힌 부서나 직무를 적어야 "+what+"을 찾을 수 있습니다. 어디에도 적혀 있지 않으면 비워 두어도 됩니다."))
    return out


def misjudged(table, after):
    """없어지는 사업과 '합치기'라는 판정이 어긋난 것. 판정은 없어지는 사업에 적어야 엑셀의 '2-2 합치거나 없앨 사업'에 실린다. after는 고침을 모두 넣어 본 문서에 남은 {사업: 부서}다."""
    old = [(x, x['번호'] or x['이름']) for x in table['사업'] if x.get('범위')]
    gone, stay = [k for x, k in old if k not in after and x.get('판정') not in PARTING], [k for x, k in old if k in after and x.get('판정') in PARTING]
    return ([f"글을 모두 지우는데 판정이 '합치기'나 '없애기 검토'가 아닌 사업: {', '.join(gone[:12])}. 그대로 두면 엑셀의 '합치거나 없앨 사업'에 나오지 않습니다."] if gone else []) + (
        [f"판정은 '합치기'나 '없애기 검토'인데 글이 남는 사업: {', '.join(stay[:12])}. 이 판정은 없어지는 사업에 적고, 글을 받는 사업은 '고치기'로 적으세요."] if stay else [])


def after_refusal(table):
    """결정과 어긋난 고침을 알리는 말 모두"""
    return [said for _, said, _ in mismatched(table)]


def blocking(table):
    """그 가운데 이대로 반영하면 글이 사라지거나 없는 사업과 부서가 표에 실리는 것. 선생님께 다시 여쭈어 번호로 한 번 더 적었으면 뺀다."""
    return [said for _, said, sure in mismatched(table) if sure]


SURE = '그대로하심'          # 사업표에 남겨 두는, 어긋난다고 알린 뒤에도 그대로 하겠다고 하신 알림의 표시. 알림의 글이 달라지면 다시 여쭌다
AGAIN = "선생님께 다시 여쭈어 그대로 하기로 하셨으면 --sure 고침12처럼 적습니다. 그러면 그대로 반영합니다."


def insisted(table, said):
    return zlib.crc32(said.encode()) in table.get(SURE, [])


def insist(table, which):
    """'고침12,정할것3'처럼, 다시 여쭈어 그대로 하기로 하신 것을 적는다. 그 줄에 걸린 알림 모두를 확인하신 것으로 본다. 같은 명령을 되풀이한 것과 가리려고 --ok와 따로 받는다."""
    found = []
    for w in (w.strip() for w in which.split(',')):
        if not (m := re.fullmatch(r'(고침|정할 ?것)\s*(\d+)', w)):
            raise Problem(f"--sure에는 고침12나 정할것3처럼 번호를 하나씩 적습니다. '{w}'")
        n = int(m[2])
        rows = [said for some, said, _ in mismatched(table, True) if any(r.get('순번') == n for r in some)] if m[1] == '고침' else [said for k, said, _ in conflicts(table, True) if k == n]
        print(f'{w}: '+(f'알림 {len(rows)}건을 확인하신 것으로 적었습니다.' if rows else '지금은 어긋난다고 알린 것이 없습니다.'))
        found += rows
    table[SURE] = sorted({*table.get(SURE, []), *(zlib.crc32(s.encode()) for s in found)})


def mismatched(table, every=False):
    """제외하신 새 사업의 이름이나 옮기기의 새 부서를 적는 고침, 짝이 어긋난 고침. [(고침들, 알릴 말, 그대로 넣으면 틀리나)]. 다시 여쭈어 그대로 하기로 하신 것은 every일 때만 넣는다.
    본문의 문장에 그 부서 이름이 나오기만 한 것('숲부와 함께 운영한다')은 틀린 것이 아닐 수 있어 알리기만 한다."""
    late = out_of_step(table)
    known = {id(r) for some in late.values() for r in some}
    live = [(r, str(r.get('바꿀') or ''), str(r.get('지금') or '')) for _, r in numbered(table) if apply.approved(r, True) and r.get('작업') not in ('메모', '참고', '새 사업') and id(r) not in known]
    refused, out = {r.get('사업') for r in table['고침'] if r.get('작업') == '새 사업' and not apply.approved(r, True)}, []
    for x in table['사업']:
        new, key = x.get('새부서'), squeeze(x['이름'])[0][:12]
        if x['번호'] in refused and not x.get('범위'):
            out += [(r, f"넣지 않기로 한 새 사업 '{x['이름']}'") for r, made, _ in live if spots(made, x['이름'])]
        elif new not in ('', None, x['부서']) and not apply.approved(x, True):
            out += [(r, f"옮기지 않기로 한 '{x['이름']}'의 새 부서 '{new}'") for r, made, old in live if spots(made, new) and not spots(old, new)
                    and (r.get('사업') == (x['번호'] or x['이름']) or key in squeeze(f"{made}{old}{r.get('왜')}{r.get('_어디')}")[0])]
    homes = {goal(x) for x in table['사업'] if x.get('범위') or x['번호'] not in refused}
    for d in table['부서']:
        if not d.get('범위') and d['이름'] not in homes:
            out += [(r, f"들어갈 사업이 없어진 새 부서 '{d['이름']}'") for r, made, old in live if spots(made, d['이름']) and not spots(old, d['이름'])]
    rows = [(some, f"고침 {', '.join(str(r['순번']) for r in some)}: 결정과 어긋난 따라 고치기입니다. {why}에 맞춘 것입니다. follow.py를 다시 불러 합치면 맞는 것만 남습니다. "
             "짝이 되는 옮기기나 새 사업을 승인하시거나, 이 고침까지 제외하셔도 됩니다.", True) for why, some in late.items()]
    rows += [([r], f"{tag(r)} {words(r)[:40]}: {what}을(를) 적습니다. 함께 뺄지 보세요.", '#' in str(r.get('위치')) or r.get('갈래') == '옮김') for r, what in out]
    rows += [(some, said, True) for some, said in halves(table)]
    return [t for t in rows if every or not insisted(table, t[1])]


PARTING = ('합치기', '없애기 검토')
ADDS = ('넣기', '옮기기', '베끼기', '칸', '행 넣기', '바꾸기', '새 사업')         # 다른 곳에 글을 두는 작업


def saves(put, cut):
    """지울 글(cut)을 다른 곳에 옮기거나 새로 적어 두는 고침인가. 조금 다듬어 적었어도 네 글자씩 견주어 절반 넘게 같으면 그렇다."""
    if put is cut or put.get('작업') not in ADDS:
        return False

    def bits(s):
        whole = squeeze(s)[0]
        return {whole[k:k+4] for k in range(len(whole)-3)}

    kept = str(put.get('지금') or '') if put['작업'] in ('옮기기', '베끼기') else words(put)
    mine, gone = bits(kept)-(bits(str(put.get('지금') or '')) if put['작업'] in ('칸', '바꾸기') else set()), squeeze(str(cut.get('지금') or ''))[0]          # 새로 적은 글만
    about = [w for w in cores(kept) if not re.search('마다$|^매|한다$|하는$', w)]
    return len(mine) > 4 and len(mine & bits(gone)) > len(mine)/2 and 2*sum(w in gone for w in about) >= len(about)          # '…주간을 학기마다 한 주씩 운영한다'처럼 틀만 같은 문장은 짝이 아니다


def parting(table, x):
    """사업 하나를 합치거나 없앨 때 함께 움직일 고침들. 글을 빼는 것, 그 글을 다른 곳에 두는 것, 앞쪽 표에서 그 줄이나 이름을 빼는 것이다."""
    fixes = [r for _, r in numbered(table)]
    cuts = [r for r in fixes if r.get('작업') == '지우기' and r.get('사업') == (x['번호'] or x['이름'])] if x.get('판정') in PARTING else []

    def unlists(r):
        return r.get('작업') in ('행 지우기', '칸', '바꾸기') and spots(str(r.get('지금') or ''), x['이름']) and not spots(words(r), x['이름'])

    return [r for r in fixes if cuts and (r in cuts or unlists(r) or any(saves(r, c) for c in cuts))]


def halves(table):
    """짝으로 적은 고침 가운데 하나만 제외하신 것. 그대로 반영하면 글이 사라지거나 두 번 나온다. [([고침], 알릴 말)]"""
    def ok(r):
        return apply.approved(r, True)

    def sure(r):
        return apply.approved(r, False)

    fixes, out = [r for _, r in numbered(table)], {}
    cuts = [r for r in fixes if r.get('작업') == '지우기' and r.get('위치')]
    for cut in cuts:
        for put in (r for r in fixes if (ok(r), sure(r)) != (ok(cut), sure(cut)) and saves(r, cut)):
            if ok(r := put) == ok(cut):
                if sure(cut):
                    out[id(cut)] = f"{tag(cut)}: 지우기는 승인하셨는데 이 글을 살려 두는 고침 {put['순번']}은(는) 아직 승인하지 않으셨습니다. 이대로 반영하면 '{(words(put) or str(put.get('지금') or ''))[:40]}'이(가) 문서에서 사라집니다. 함께 승인하실지 여쭈세요."
            elif ok(cut):
                out[id(cut)] = f"{tag(cut)}: 이 글을 살려 두는 고침 {put['순번']}을(를) 제외하셔서, 지우면 '{(words(put) or str(put.get('지금') or ''))[:40]}'이(가) 문서에서 사라집니다. 함께 뺄지 여쭈세요."
            elif put['작업'] != '옮기기':
                out[id(put)] = f"{tag(put)}: 원래 글을 지우는 고침 {cut['순번']}을(를) 제외하셔서 같은 글이 두 곳에 남습니다. 함께 뺄지 여쭈세요."
    for x in table['사업']:
        rows = parting(table, x)
        if rows and not any(ok(r) for r in rows if r.get('작업') == '지우기'):
            for r in rows:
                if ok(r):
                    out.setdefault(id(r), f"{tag(r)}: 그대로 두기로 한 '{x['이름']}'의 {'줄을 앞쪽 표에서 뺍니다' if r['작업'] in ('행 지우기', '칸', '바꾸기') else '글을 옮깁니다'}. 함께 뺄지 여쭈세요.")
    gone, moved = (','.join(str(r['위치']) for r in fixes if r.get('작업') == work and ok(r) and '#' not in str(r['위치'])) for work in ('지우기', '옮기기'))
    for d in table['부서']:         # 남는 사업이 있는데 표지를 지우면 그 사업이 앞 부서의 것이 된다
        if d.get('범위') and covers(gone, *spans(d['범위'])[0][:2]):
            if stay := [x['이름'] for x in table['사업'] if x.get('범위') and goal(x) == d['이름'] and not covers(f'{gone},{moved}', *spans(x['범위'])[0][:2])]:
                out[d['이름']] = f"'{d['이름']}'의 표지를 지우기로 했는데 그 부서에 남는 사업이 있습니다: {', '.join(stay[:5])}. 표지를 지우는 고침도 함께 뺄지 여쭈세요."
    rows = {id(r): [r] for r in fixes}
    rows |= {d['이름']: [r for r in cuts if ok(r) and covers(str(r['위치']), *spans(d['범위'])[0][:2])] for d in table['부서'] if d['이름'] in out}
    return [(rows.get(k, []), said) for k, said in out.items()]


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('table', type=Path)
    ap.add_argument('rest', nargs='*')
    ap.add_argument('--marks')
    ap.add_argument('--ok')
    ap.add_argument('--no')
    ap.add_argument('--sure')
    ap.add_argument('--merge', nargs='+')
    ap.add_argument('--codes')
    ap.add_argument('--names', nargs=2)
    ap.add_argument('--left', nargs='+')
    ap.add_argument('--add')
    ap.add_argument('--full', action='store_true')
    a = ap.parse_args(argv)
    table = load_table(a.table)
    if a.add and not a.names:
        raise Problem('--add는 --names와 함께 씁니다. --codes가 찾은 고침은 사업표에 바로 들어가고, 판정 파일을 다시 합쳐도 남습니다.')
    if a.codes:
        new, left, passed = code_cells(table, Book(a.codes))
        was = copy.deepcopy(lines_of(table))
        lost = replace(table, [(CODES, {'고침': new})])            # 다시 돌려도 선생님의 확인은 남는다
        keep_unseen(table, was)
        save_json(a.table, table)
        print(f'앞쪽 표의 과제 번호를 바꾸는 고침 {len(new)}건을 넣었습니다. 사업에 과제가 여럿이면 첫째 것을 썼습니다.')
        if left:
            print(f'사업이나 과제와 잇지 못한 번호 칸 {len(left)}곳은 이름을 읽고 직접 적으세요.\n'+'\n'.join('  '+s for s in left))
        show("건너뛴 표. 우리 사업의 이름과 이어지지 않는 번호가 많아 바꾸지 않았다. 교육청 과제를 늘어놓은 표나, 활동마다 관련 과제를 적은 표다. 작년 방향이면 정할것에 적는다. 우리 사업이나 실천과제를 적은 표면 옛 번호마다 '모두 바꾸기' 고침을 하나씩(위치는 그 표가 든 문단의 주소) 적는다", passed)
        show('이어 가지 못한 확인', lost)
        return
    if a.left:
        pdf, *wanted = a.left
        pages, tasks = read_pdf(pdf)
        if strange := [w for w in wanted if w not in dept_names(table)]:
            raise Problem(f"부서 목록에 없는 이름입니다. {', '.join(strange)}. 있는 부서: {', '.join(dept_names(table))}")
        if not (where := task_pages(pages, tasks)):
            raise Problem('이 PDF의 차례에서 과제 번호와 쪽을 읽지 못해 항목을 가려낼 수 없습니다. 0개라는 뜻이 아니니 --read로 읽은 글을 직접 보세요.')
        rows, kinds = review.unused_items(table, pages, where, OTHER_SCHOOLS), kinds_of(pdf)
        bare = {dept: [x['번호'] or x['이름'] for x in table['사업'] if goal(x) == dept and not x.get('과제')] for dept in wanted or dept_names(table)}
        if all(len(v) == sum(goal(x) == dept for x in table['사업']) for dept, v in bare.items()):
            raise Problem("사업에 이은 과제가 하나도 없어 볼 수 없습니다. 쓰지 않은 항목이 0개라는 뜻이 아닙니다. 판정 파일의 '과제'를 채워 --merge로 합친 다음 부르세요.")
        for dept in wanted or dept_names(table):
            mine = {c: [x for x in table['사업'] if goal(x) == dept and c in x.get('과제', [])] for c in rows}
            some = {c: v for c, v in mine.items() if v}
            print(f"── {dept}: 이은 과제에서 아직 쓰지 않은 항목 {sum(len(rows[c]) for c in some)}개")
            if bare[dept]:
                print(f"  과제가 빈 사업 {len(bare[dept])}개는 빼고 보았습니다: {', '.join(bare[dept][:10])}")
            for c, xs in some.items():
                what = {s: kinds.get(item_key(re.sub(r'^\((?:몇 학교만|교육지원청이)[^()]*\) ', '', s)), '') for _, s in rows[c]}
                aid = [f'{n}쪽 {s[:40]}' for n, s in rows[c] if what[s] == '도움']          # 교육청이 해 주는 일은 한 줄로 모은다
                print(f"{c} {tasks.get(c, '')} ← {', '.join((x['번호']+' '+x['이름'][:16]).strip() for x in xs)}\n"+'\n'.join([*(f"  {n}쪽 {f'[{what[s]}] ' if what[s] else ''}{s[:200]}" for n, s in sorted(rows[c], key=lambda t: ('의무', '바뀜', '학교', '신청', '').index(what[t[1]]) if what[t[1]] != '도움' else 9) if what[s] != '도움'), *([f"  [도움] {len(aid)}개: {' / '.join(aid)}"] if aid else [])]))
        print("학생, 보호자, 교원에게 닿는데 부서가 모르고 지나갈 것이면 '참고'로, 우리 학교가 하는 일이면 '고침'으로 적습니다. 교육청이 하는 일은 두어도 됩니다.")
        return
    if a.names:
        pages, tasks = read_pdf(a.names[1])
        rows, kept = old_tasks(table, Book(a.names[0]), pages, tasks)
        print(f'묶음 제목과 표에 적힌 과제 이름 가운데 새 주요업무와 다른 것 {len(rows)}종')
        show('번호는 그대로이고 이름만 바뀐 것. '+(f'{a.add}에 고침으로 적었습니다. 과제가 둘로 나뉜 것이면 그 줄을 빼고 직접 적으세요' if a.add else "--add '판정/과제 이름.json'을 붙이면 고침으로 적어 줍니다"),
             [f"{r['번호']} {r['이름']} → {r['새이름']}" for r in rows if r['같은과제']])
        same = kept > 0 or any(r['같은과제'] for r in rows)
        moved, open_ = by_programs(table, Book(a.names[0]), rows, tasks, pages) if same else ([], {})
        show('번호의 뜻이 바뀌었거나 이름이 크게 달라져, 그 제목이나 줄에 딸린 사업에 이은 과제로 맞춘 것. '+('함께 적었습니다' if a.add else '--add를 붙이면 함께 적습니다'), [f"[{r['위치']}] {r['지금']} → {r['바꿀']}" for r in moved])

        def told(r):          # 딸린 사업이 갈렸으면 어떻게 갈렸는지
            return ''.join(f"\n      [{at}] "+(' / '.join(f"{c} {tasks.get(c, '')[:20]}: 사업 {', '.join(v[:6])}" for c, v in want.items()) if want else '딸린 사업을 찾지 못함') for at, want in open_.get((r['번호'], r['이름']), []))

        show('정하지 못한 것. 딸린 사업이 두 과제로 갈렸으면 제목 칸에 두 과제를 나란히 적고(칸), 표에서는 줄을 나눈다. 딸린 사업이 없으면 어느 과제인지 읽어 보고 정한다' if same else '번호가 그대로인 과제가 하나도 없으니 체계가 통째로 바뀐 것이다. 언제 맞출지 정할것 하나로 묻는다',
             [f"{r['번호']} {r['이름']} ({r['곳']}곳)".strip()+''.join(f' → {what}: {v}' for what, v in (('번호가 같은 새 과제', r['새이름']*same), ('비슷한 새 이름', r['비슷'])) if v)+told(r) for r in rows if not r['같은과제'] and (not same or (r['번호'], r['이름']) in open_)])
        if a.add:
            save_part(tool_part(a.add, 'table.py --names'), 'table.py --names', [*renamed(rows, tasks, pages), *moved])
            print(f'{a.add}에 고침 {len(renamed(rows, tasks, pages))+len(moved)}건을 적었습니다. --merge 판정/*.json으로 합친 다음 검사하세요.')
        return
    if a.merge:
        paths = [Path(f) for w in a.merge for f in (sorted(glob.glob(w)) or [w])]
        was = copy.deepcopy(lines_of(table))
        merge(table, paths, a.table.parent)
        keep_unseen(table, was)
        save_json(a.table, table)
        return
    if a.marks or a.ok or a.no or a.sure:            # 엑셀과 말씀을 함께 주셨으면 말씀이 나중이다
        doubt = set()
        if a.marks:
            back = Returned(table, a.marks)
            save_json(a.table, table)
            print(', '.join(f'{k} {n}건' for k, n in back.count.items()) + '을 옮겼습니다.' if back.count else '옮길 것이 없습니다.')
            show('옮기지 못한 것', back.lost)
            show('전에 적거나 승인하신 것을 이번에 적으신 것으로 바꾼 것', back.over)
            doubt = back.doubt
            left = {k for k, r in lines_of(table).items() if id(r) in back.doubt and not said_of(r)}          # 다시 여쭈라고 한 줄은 다음 명령의 '전부'로도 승인하지 않는다
            if held := {k: back.words.get(id(r), '') for k, r in lines_of(table).items() if k in left}:
                table[HELD] = {**table.get(HELD, {}), **held}
            if UNSEEN in table or left:            # 이 엑셀에 있던 줄은 보셨다
                table[UNSEEN] = [k for k, r in lines_of(table).items() if k in left or k in table.get(UNSEEN, []) and id(r) not in back.known]
            fresh = [r for r in (*(r for r in table['고침'] if r.get('작업') != '참고'), *(x for x in table['사업'] if x.get('새부서') not in ('', None, x['부서']))) if id(r) not in back.known and not r.get('확인')]
            fresh += [q for q in table['정할것'] if id(q) not in back.known and hers(q) and not str(q.get('답') or '').strip()]
            if a.ok and fresh:
                show('이 엑셀에 없던 것. 엑셀을 드린 뒤 바뀌었거나 새로 넣은 것이라 선생님이 보신 적이 없다', [f'{tag(r)} {words(r)[:50]}' if '작업' in r else f"정할것 {r['순번']} {r['물음'][:50]}" if '물음' in r else f"사업 {r['번호']} {r['이름']}: {r['부서']} → {r['새부서']}" for r in fresh])
                doubt |= set(map(id, fresh))
        accept(table, a.ok, a.no, doubt)
        if a.sure:
            insist(table, a.sure)
        save_json(a.table, table)
        show('짝이 어긋난 고침. 제외하신 것과 이어졌거나, 짝이 되는 고침이 아직 승인되지 않았다', after_refusal(table))
        if blocking(table):
            print('  '+AGAIN)
        show('추천과 다르게 정하셨거나 미루셨는데 그대로 남은 것', against(table)+swayed(table))
        show('정하셨는데 바뀌는 것이 없는 물음', unwritten(table, True))
        left = [str(n) for n, q in numbered(table, '정할것') if hers(q) and not str(q.get('답') or '').strip()]
        if left and '전부' in re.split(r'\s*,\s*', (a.ok or '').strip()):
            print(f"답이 빈 정할것 {len(left)}개({', '.join(left)}). 모두 추천대로면 --ok 정할것, 하나씩이면 --ok 정할것{left[0]}처럼 적고, 다르게 정하신 것은 판정 파일의 '답'에 적어 다시 합치세요.")
        return
    known, xlsx = next((w for w in a.rest[1:] if policy(w)), ''), next((w for w in a.rest[1:] if w.lower().endswith('.xlsx')), '')
    if not a.rest or len(a.rest) != 1+bool(known)+bool(xlsx):
        raise Problem('쓰는 법은 python table.py --help 로 보세요.')
    book, (pages, tasks) = Book(a.rest[0]), read_pdf(known) if known else (Pages(), {})
    if not known:
        print('주요업무 없이 검사합니다. 근거와 쪽, 이은 과제는 확인하지 못합니다.')
    suggest(table, pages, tasks, book)
    left = unsettled(table, a.table.with_name(ASKED))
    renumber(table)
    save_json(a.table, table)           # 검사만 하더라도 도구가 찾은 살필것이 사업표에 있어야 판정 파일에 적은 결정이 이어진다
    kept = copy.deepcopy(table)          # 검사하며 채운 '지금'은 엑셀을 드릴 때만 남긴다. 남기면 연도를 올린 작업본으로 바꿀 때 옛 글과 견주어 막힌다
    stop, look, also, after = verify(table, book, pages, tasks)
    for r, one in zip(table['고침'], kept['고침'], strict=True):          # 그 고침이 어디의 것인지는 다음 명령에서 짝과 답을 견줄 때도 쓴다
        one.update({'_어디': r['_어디']} if r.get('_어디') else {})
    if xlsx and not stop:       # 결정이 빈 채로 선생님께 드리지 않는다
        stop = left
    else:
        look = left+look
    kinds = Counter(x.get('판정') or '미정' for x in table['사업'])
    print('사업', len(table['사업']), '개 ·', ' '.join(f'{k} {v}' for k, v in kinds.items()), '· 고침', len(table.get('고침', [])),
          '· 정할 것', len(table.get('정할것', [])))
    told, printed = set(table.get(TOLD, [])), []
    for title, rows in (('고쳐야 넘어갈 수 있는 것', stop), ('살펴볼 것', look), ('옮긴 사업의 이름이 적힌 다른 곳. 부서 칸도 함께 고친다. follow.py가 표지 목록과 총괄표를 적어 준다', also)):
        printed += show(title, rows, 60, told if rows is not stop and not a.full else ())
    now = {zlib.crc32(s.encode()) for s in (*look, *also)}
    table[TOLD] = kept[TOLD] = sorted((told if stop else told & now) | now & {zlib.crc32(s.encode()) for s in printed})          # 정말 찍은 것만 앞서 보인 것이다. 막힌 판에는 알림이 거의 나오지 않으니 지난 표시를 둔다
    save_json(a.table, kept)
    if stop:
        raise Problem(f"{len(stop)}건을 고친 뒤 다시 하세요. '살펴볼 것'은 막는 것이 없을 때 온전히 나옵니다.")
    if xlsx:
        if moved := [f'{r[0]} {r[1]}→{r[5]}' for r in by_dept(table, after)[:-2] if r[1] != r[5]]:
            print('사업 수가 달라지는 부서:', ', '.join(moved))
        notes = Path(book.path).with_suffix('.기록.json')
        saved = workbook(table, xlsx, tasks, after, people(book), load_json(notes).get('채운표', ()) if notes.is_file() else ())
        table[HELD] = {k: why for k, (_, why) in asking(table).items()}
        if not table[HELD]:
            del table[HELD]
        table[UNSEEN] = []                  # 이제부터 바뀌는 것은 선생님이 보신 적이 없는 것이다. 엑셀을 만들지 못했으면 비우지 않는다
        save_json(a.table, table)           # 지울 글을 채워 두었다. 엑셀에 적은 확인을 다시 옮길 때 같은 글로 찾는다
        show(STILL, still(table))
        print(f'{saved} 저장. 선생님께는 1번과 2번 시트부터 보여 주세요.')
        if saved != Path(xlsx):
            print(f'{Path(xlsx).name}은(는) 이미 있어 그대로 두었습니다. 아무도 적지 않은 것이면 지워도 됩니다.')


if __name__ == '__main__':
    cli(main)
