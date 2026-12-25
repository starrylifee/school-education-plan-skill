"""무작위로 만든 계획서에 무작위 고침과 재분배를 넣고, 모든 글이 있어야 할 부서 파일에 꼭 한 번 있는지 센다.

문단과 칸마다 고유한 표지(T12x)를 붙여 두고, 고친 뒤 그 표지가 어디에 몇 번 있는지 본다. 씨앗이 고정되어 있어 늘 같은 시험이다.
"""
from collections import Counter
import copy
from itertools import count, product
import random
import re

import pytest

import apply
from conftest import box, first, p, put_on_pages, table, tbl, write
from hwpx import P, Book, blank, cell_text, cells_of, outer_tables, own_text, spans, text
import split
from test_core import ask, noted

TOKEN = re.compile(r'T\d+x')
NAMES = ['하늘부', '숲부', '물부', '땅부']
NOTE = '수정·보완 사항'


def make_plan(rnd, path, one_paragraph, covers, notes=False, grouped=True):
    """부서 2~4개, 부서마다 묶음 1~2개, 묶음마다 사업 1~3개. notes면 끝에 쪽지 쪽이 있는 부서도 있고, grouped가 아니면 묶음 제목이 없다. (사업표, 문단 종류)를 돌려준다."""
    body, kinds, depts, programs, count = [], [], [], [], iter(range(1, 10**6))

    def tok():
        return f'T{next(count)}x'

    def add(kind, node):
        body.append(node)
        kinds.append(kind)
        return len(body)-1

    add('앞', first('머리말'))
    add('앞', p('차례 '+tok()))
    for name in NAMES[:rnd.randint(2, 4)]:
        start = len(body)
        if covers:
            add('제목', box(name))
        for g in rnd.sample(['1-1', '2-1', '3-1'], rnd.randint(1, 2)):
            group, together = tbl([[g, '과제 '+g, name]], 3), one_paragraph and rnd.random() < .5
            head = None if together or not grouped else add('제목', p(raw=group))
            for j in range(rnd.randint(1, 3)):
                code = f'{g}-{len(programs)+1}'
                title = tbl([[code, '사업'+tok(), '담당']], 1)
                at = add('제목', p(raw=group+title if together and j == 0 else title))
                head = at if head is None else head
                for _ in range(rnd.randint(0, 4)):
                    r = rnd.random()
                    if r < .25:
                        add('표', table([['구분', '때', '몇']]+[[tok(), tok(), tok()] for _ in range(3)]))
                    else:
                        add(*(('빈 줄', p('')) if r < .4 else ('글', p(f'{tok()} 을 한다'))))
                programs.append({'번호': code, '이름': f'사업{len(programs)+1}', '부서': name, '범위': f'0/{at}-0/{len(body)-1}',
                                 '제목묶음': f'0/{head}'*grouped, '새부서': ''})
        if notes and rnd.random() < .6:
            add('쪽지', p(NOTE))
            add('쪽지', table([['날짜', '고칠 것'], ['', '']]))
        depts.append({'이름': name, '범위': f'0/{start}-0/{len(body)-1}'})
    add('뒤', p('부록 '+tok()))
    write(path, [body])
    return {'부서': depts, '사업': programs, '고침': [], '정할것': []}, kinds


def make_fixes(rnd, table_, kinds, works):
    """서로 겹치지 않는 고침을 고른다. (지운 문단, 직접 옮긴 문단, 베낀 문단, 넣은 표지, 새 사업의 표지와 부서)도 돌려준다."""
    ranges = [spans(x['범위'])[0][1:] for x in table_['사업']]
    heads = {int(x['제목묶음'].split('/')[1]) for x in table_['사업'] if x['제목묶음']}
    free = {i for i, k in enumerate(kinds) if k in ('글', '표', '빈 줄')}
    dead, moved, copied, added, fresh = set(), set(), Counter(), [], []
    for n in range(rnd.randint(1, 7)):
        work, mark = rnd.choice(works), f'N{n}y'
        texts, tables = ([i for i in sorted(free) if kinds[i] == k] for k in ('글', '표'))
        two = rnd.sample(sorted(free), 2) if len(free) > 1 else None
        if work == '바꾸기' and texts:
            i = rnd.choice(texts)
            row, used = {'위치': f'0/{i}', '지금': '을 한다', '바꿀': f'를 C{n}z 한다'}, {i}
        elif work == '넣기' and free:
            i = rnd.choice(sorted(free))
            row, used = {'위치': f'0/{i}', '바꿀': mark+' 새 글', '모양': '0/1'}, {i}
            added.append(mark)
        elif work == '행 넣기' and tables:
            i = rnd.choice(tables)
            row, used = {'위치': f'0/{i}#0:{rnd.randint(1, 3)}', '바꿀': mark+' | 나 | 다'}, {i}
            added.append(mark)
        elif work in ('옮기기', '베끼기') and two:
            row, used = {'위치': f'0/{two[0]}', '뒤에': f'0/{two[1]}'}, set(two)
            (moved.add if work == '옮기기' else copied.update)(two[0] if work == '옮기기' else [two[0]])
        elif work == '새 사업' and texts:       # 앞 사업의 마지막 문단 바로 뒤에도 넣어 본다
            x = rnd.choice([x for x in table_['사업'] if x['범위']])
            last = spans(x['범위'])[0][2]-1
            i = rnd.choice(texts)
            code = f'새{n}'
            row, used = {'사업': code, '위치': f'0/{last}', '본문': [[f'0/{i}', mark+' 새 사업'], [f'0/{i}', '내용이다.']]}, {last}
            if not used <= free:
                continue
            table_['사업'].append({'번호': code, '이름': code, '부서': x['부서'], '범위': '', '새부서': ''})
            fresh.append((mark, x['부서']))
        elif work == '지우기':
            lo, hi = rnd.choice(ranges)
            whole = lo not in heads and rnd.random() < .4          # 사업을 통째로 지우기도 한다
            lo = lo if whole else rnd.randint(lo+1, hi) if hi-lo > 1 else hi
            used = set(range(lo, hi))
            if not used or not used-{lo} <= free or not (whole or lo in free):
                continue
            row = {'위치': f'0/{lo}-0/{hi-1}'}
            dead |= used
        else:
            continue
        free -= used
        table_['고침'].append({'작업': work, **row})
    rnd.shuffle(table_['고침'])
    return dead, moved, copied, added, fresh


BASIC = ['바꾸기', '넣기', '행 넣기', '베끼기', '새 사업']


@pytest.mark.parametrize('seed', range(30))
@pytest.mark.parametrize('kind', ['기본', '지우기', '옮기기', '새 부서', '제목이 한 문단에', '부서 표지 없음', '부서 목록 없음', '모두 섞기'])
def test_every_sentence_lands_in_the_right_file_once(tmp_path, kind, seed):
    rnd = random.Random(f'{kind}{seed}')
    path = tmp_path/'계획서.hwpx'
    t, kinds = make_plan(rnd, path, kind in ('제목이 한 문단에', '부서 표지 없음', '모두 섞기'), kind != '부서 표지 없음')
    names, before = [d['이름'] for d in t['부서']], [TOKEN.findall(text(q)) for q in Book(path).tops(0)]
    dead, moved, copied, added, fresh = make_fixes(rnd, t, kinds, ['옮기기', '옮기기', '지우기', '바꾸기', '새 사업'] if kind == '모두 섞기' else BASIC+[kind]*(kind in ('지우기', '옮기기')))
    old = [x for x in t['사업'] if x['범위']]
    choices = names+['새로운부']*(kind in ('새 부서', '모두 섞기'))
    for x in rnd.sample(old, min(len(old), rnd.randint(1, 4))):
        lo, hi = spans(x['범위'])[0][1:]
        if not set(range(lo, hi)) <= dead:
            x['새부서'] = rnd.choice([d for d in choices if d != x['부서']])
    if '새로운부' in choices:
        t['부서'].append({'이름': '새로운부', '표지': t['부서'][0]['범위'].split('-')[0], '뒤에': rnd.choice(names)})
    if kind == '부서 목록 없음':
        t['부서'] = []
    asked = [(f'0/{i}', z) for i, k in enumerate(kinds) if k in ('글', '표') and i not in dead for z in before[i]]
    asked = random.Random(seed).sample(asked, min(len(asked), 3))
    t['고침'] += [ask(where, z) for where, z in asked]

    book = Book(path)
    _, failed, record = apply.apply(book, copy.deepcopy(t), True)
    assert not failed and sorted(noted(book)) == sorted(z for _, z in asked)        # 글이 옮겨 가도 메모는 제 글에 하나씩 달려 있다
    after = [text(q) for q in book.tops(0)]
    files = {d: ' '.join(after[i] for _, lo, hi in where for i in range(lo, hi)) for d, where in split.ranges_by_dept(record).items()}

    count = Counter(TOKEN.findall(' '.join(after)))
    for i, tokens in enumerate(before):
        for z in tokens:
            assert count[z] == (i not in dead)+copied[i], f'{z}의 수가 다르다'
    assert all(' '.join(after).count(z) == 1 and any(z in s for s in files.values()) for z in added)
    for z, dept in fresh:       # 새 사업은 앞 사업이 다른 부서로 가도 적어 둔 부서에 한 번만 있다
        assert [d for d, s in files.items() if z in s] == [dept] and ' '.join(after).count(z) == 1
    for x in old:
        want = x['새부서'] or x['부서']
        lo, hi = spans(x['범위'])[0][1:]
        for i in set(range(lo, hi))-dead-moved:
            for z in before[i]:
                assert z in files.get(want, ''), f"{x['번호']}의 글 {z}이(가) {want} 파일에 없다"
                assert sum(s.count(z) for s in files.values()) <= 1+copied[i], f'{z}이(가) 여러 부서에 있다'
        if t['부서'] and lo not in dead:
            assert '과제 '+x['번호'].rsplit('-', 1)[0]+want in files[want], f"{x['번호']}의 묶음 제목이 {want} 파일에 없다"
    assert all(own_text(q) or len(q) for q in book.tops(0)) and all(len(t_.findall(P+'tr')) == int(t_.get('rowCnt'))
                                                                    for q in book.tops(0) for t_ in outer_tables(q))


@pytest.mark.parametrize('seed', range(30))
def test_every_name_changes_once(tmp_path, seed):
    """이름을 모두 한 칸씩 밀어 바꾼다. 줄을 어떤 차례로 적어도 낱말마다 고치기 전 이름의 새 이름이 된다."""
    rnd = random.Random(f'이름{seed}')
    names = ['연구부', '교육과정부', '생활부', '1-1-1', '1-1-2', '1-1-3', '1-1-10', '늘봄교실', '방과후 늘봄교실', '숲길 걷기']
    shift = rnd.randint(1, len(names)-1)
    new = {name: names[(n+shift) % len(names)] for n, name in enumerate(names)}
    lines = [[rnd.choice(names) for _ in range(rnd.randint(1, 6))] for _ in range(6)]
    path = write(tmp_path/'글.hwpx', [[first('앞'), *(p(', '.join(words)) for words in lines[:3]), table([[', '.join(words)] for words in lines[3:]])]])
    fixes = [{'작업': '모두 바꾸기', '위치': '전체', '지금': name, '바꿀': new[name]} for name in {w for words in lines for w in words}]
    rnd.shuffle(fixes)
    book = Book(path)
    _, failed, record = apply.apply(book, {'부서': [], '사업': [], '고침': fixes}, True)
    want = [', '.join(new[w] for w in words) for words in lines]
    assert not failed and [text(q) for q in book.tops(0)[1:]] == [*want[:3], ''.join(want[3:])]
    assert Counter({r['지금']: len(r['곳']) for r in record['고침']}) == Counter(w for words in lines for w in words)


@pytest.mark.parametrize('seed', range(30))
def test_front_text_and_note_pages(tmp_path, seed):
    """앞장의 글을 어느 사업 끝에 베끼거나 옮기고 사업을 다시 나눈다. 그 글은 넣은 부서에 남고, 부서 끝의 쪽지 쪽 뒤에는 아무 글도 오지 않는다."""
    rnd = random.Random(f'쪽지{seed}')
    path = tmp_path/'계획서.hwpx'
    t, _ = make_plan(rnd, path, seed % 2, True, notes=True)
    before = [TOKEN.findall(text(q)) for q in Book(path).tops(0)]
    x = rnd.choice(t['사업'])
    last = max(i for i in range(*spans(x['범위'])[0][1:]) if before[i])
    t['고침'].append({'작업': rnd.choice(['베끼기', '옮기기']), '위치': '0/1', '뒤에': f'0/{last}'})
    for y in rnd.sample(t['사업'], rnd.randint(1, len(t['사업']))):
        y['새부서'] = rnd.choice([d['이름'] for d in t['부서'] if d['이름'] != y['부서']])
    book = Book(path)
    _, failed, record = apply.apply(book, copy.deepcopy(t), True)
    assert not failed
    after = [text(q) for q in book.tops(0)]
    files = {d: ' '.join(after[i] for _, lo, hi in where for i in range(lo, hi)) for d, where in split.ranges_by_dept(record).items()}
    assert [d for d, s in files.items() if before[1][0] in s] == [x['부서']]
    assert not any(TOKEN.search(s.partition(NOTE)[2]) for s in files.values())


@pytest.mark.parametrize('grouped', [True, False])
@pytest.mark.parametrize('seed', range(40))
def test_titles_keep_their_page_starts(tmp_path, seed, grouped):
    """새 쪽에서 시작하던 사업은 어디로 가든 새 쪽에서 시작하고, 부서 표지와 묶음 제목은 한 쪽에 혼자 남지 않는다. 묶음 제목이 없는 계획서도 그렇다."""
    rnd = random.Random(f'쪽{seed}')
    path = tmp_path/'계획서.hwpx'
    t, kinds = make_plan(rnd, path, grouped and seed % 2, True, grouped=grouped)
    names, tops = [text(q) for q in Book(path).tops(0)], {0, 1, len(kinds)-1}
    for i, kind in enumerate(kinds):
        if kind == '제목' and (names[i] in NAMES or kinds[i-1] != '제목' and (seed % 4 < 2 or rnd.random() < .6)):      # 표지, 묶음 제목, 사업 제목이 잇달아 오면 한 쪽이다
            tops.add(i)
    put_on_pages(path, tops)

    def starts(nodes, at, breaks):      # 앞에 잇달아 오는 제목까지 보아 쪽의 처음인가
        while not breaks(at) and at and (blank(nodes[at-1]) or not own_text(nodes[at-1]).strip() and 'T' not in text(nodes[at-1])):
            at -= 1
        return breaks(at)

    nodes = Book(path).tops(0)
    fresh = {TOKEN.findall(names[lo])[0] for x in t['사업'] for lo in [spans(x['범위'])[0][1]] if starts(nodes, lo, lambda i: i in tops)}
    make_fixes(rnd, t, kinds, ['지우기', '옮기기', '넣기', '바꾸기'])
    for x in rnd.sample(t['사업'], min(len(t['사업']), rnd.randint(1, 4))):
        x['새부서'] = rnd.choice([d['이름'] for d in t['부서'] if d['이름'] != x['부서']])
    book = Book(path)
    try:
        _, failed, _ = apply.apply(book, copy.deepcopy(t), True)
    except apply.Problem:               # 모두 지운 사업을 옮기라고 한 표
        return
    assert not failed
    after = book.tops(0)
    for i, q in enumerate(after):
        if (z := TOKEN.findall(text(q))) and '사업' in text(q) and z[0] in fresh:
            assert starts(after, i, lambda n: after[n].get('pageBreak') == '1' or n == 0), f'{text(q)}이(가) 쪽 가운데에서 시작한다'
        if text(q).startswith(('1-1과제', '2-1과제', '3-1과제')) and '사업' not in text(q):
            follow = next(n for n in after[i+1:] if not blank(n))
            assert follow.get('pageBreak') != '1', f'{text(q)}만 한 쪽에 남는다'
        if text(q) in NAMES and (follow := next(n for n in after[i+1:] if not blank(n))) is not None and '사업' in text(follow):
            assert follow.get('pageBreak') != '1', f'{text(q)} 표지만 한 쪽에 남는다'


@pytest.mark.parametrize('seed', range(8))
def test_rows_in_tables_with_merged_cells(tmp_path, seed):
    """합친 칸이 무작위로 든 표에 행을 넣고 지워도 칸이 겹치거나 비지 않고, 지우지 않은 칸의 글이 남고, 새 행의 글은 고치기 전 표에서 센 열에 들어간다."""
    from follow import Follow, tall
    for n in range(12):
        rnd = random.Random(seed*100+n)
        high, wide, spans = rnd.randint(3, 9), rnd.randint(2, 5), {}
        rows = [[f'글{r}칸{c}' for c in range(wide)] for r in range(high)]
        for c in range(rnd.randint(0, wide-1)):
            r = 1
            while r < high:
                size = min(rnd.randint(1, 3), high-r)
                if size > 1:
                    spans[r, c] = size
                    for k in range(r+1, r+size):
                        rows[k][c] = None
                r += size
        src = write(tmp_path/f'{n}.hwpx', [[first('앞'), table(rows, spans=spans), p('끝')]])
        grid = cells_of(outer_tables(Book(src).tops(0)[1])[0])
        gone, fixes, made = set(rnd.sample(range(1, high), rnd.randint(0, high-2))), [], []
        for r in rnd.sample(range(high), rnd.randint(0, 3)):          # 지울 행 아래에 넣기도 한다
            group = rnd.random() < .5
            cells = Follow.cells_to_fill(grid, r, group)
            for q in range(rnd.randint(1, 2) if cells else 0):
                made.append([f'묶음{r}칸{c}' if tall(tc) > 1 else f'새{r}번{q}칸{c}' for c, tc in cells])
                fixes.append({'작업': '행 넣기', '위치': f'0/1#0:{r}', '바꿀': ' | '.join(made[-1])})
        book = Book(src)
        _, failed, _ = apply.apply(book, {'부서': [], '사업': [], '고침': fixes+[{'작업': '행 지우기', '위치': f'0/1#0:{r}'} for r in gone]}, True)
        assert not failed, (seed, n, failed)
        after = outer_tables(book.tops(0)[1])[0]
        seats = [(int(tc.find(P+'cellAddr').get('rowAddr'))+k, tc.find(P+'cellAddr').get('colAddr')) for tc in after.iter(P+'tc') for k in range(int(tc.find(P+'cellSpan').get('rowSpan')))]
        assert len(seats) == len(set(seats)) == (high-len(gone)+len(made))*wide == int(after.get('rowCnt'))*wide, (seed, n)
        words = {cell_text(tc) for tc in after.iter(P+'tc')}
        kept = {rows[r][c] for (r, c), tc in grid.items() if any(k not in gone for k in range(r, r+int(tc.find(P+'cellSpan').get('rowSpan'))))}
        assert kept <= words and {w for m in made for w in m} <= words, (seed, n)
        assert all(w[-1] == str(c) for (_, c), tc in cells_of(after).items() if '칸' in (w := cell_text(tc))), (seed, n)


@pytest.mark.parametrize('seed', range(8))
def test_lists_and_numbers_follow_random_moves(tmp_path, seed):
    """번호를 부서마다 1부터 매긴 계획서에서 사업을 마구 옮기고 합쳐도, follow.py가 적은 고침을 넣으면 총괄표의 부서와 표지의 목록, 번호가 문서와 맞는다."""
    import follow
    things = ['별빛', '구름', '숲길', '새소리', '물길', '텃밭', '바람', '노을', '이슬', '단풍', '눈꽃', '파도', '조약돌', '무지개', '갈대', '도토리', '민들레', '돌담']
    for n in range(6):
        rnd = random.Random(seed*50+n)
        names, depts = rnd.sample(things, len(things)), ['하늘부', '숲부', '바다부']
        plan = {d: [f'{names.pop()} {rnd.choice(["관찰하기", "기록하기", "지키기"])}' for _ in range(rnd.randint(2, 5))] for d in depts}
        body = [first('앞'), table([['사업', '부서']]+[[x, d] for d in depts for x in plan[d]])]
        t = {'부서': [], '사업': [], '고침': [], '정할것': [], '살필것': []}
        for d in depts:
            start, tasks = len(body), [rnd.choice(['자라는 학교', '걷는 학교']) for _ in plan[d]]
            heads = [k for k, w in enumerate(tasks) if k == 0 or tasks[k-1] != w]
            sizes = {k: next((j for j in heads if j > k), len(tasks))-k for k in heads}
            listing = table([['과제명', '번호', '실행 방법', '담당자', '쪽']]+[[tasks[k] if k in heads else None, f'{k+1}.', x, '○○○', '9'] for k, x in enumerate(plan[d])],
                            spans={(k+1, 0): v for k, v in sizes.items() if v > 1})
            body += [box(d), listing]
            for k, x in enumerate(plan[d], 1):
                t['사업'].append({'번호': f'{d} {k}', '이름': x, '부서': d, '범위': f'0/{len(body)}-0/{len(body)+1}', '판정': '그대로'})
                body += [table([[str(k), x, '담당']], 1), p('한다.')]
            t['부서'].append({'이름': d, '범위': f'0/{start}-0/{len(body)-1}'})
        src = write(tmp_path/f'{n}.hwpx', [[*body, p('부록', 2)]])
        for x in rnd.sample(t['사업'], rnd.randint(1, 4)):
            if rnd.random() < .7:
                x.update(판정='옮기기', 새부서=rnd.choice([d for d in depts if d != x['부서']]))
            else:
                x['판정'] = '합치기'
                t['고침'].append({'순번': len(t['고침'])+1, '작업': '지우기', '사업': x['번호'], '위치': x['범위'], '왜': '합친다'})
        rows, left = follow.Follow(t, Book(src), *follow.orders(t, src)).run()
        book = Book(src)
        _, failed, record = apply.apply(book, {**t, '고침': t['고침']+rows}, True)
        assert not failed, (seed, n, failed)
        tops, told = book.tops(0), ' '.join(left)
        home = {x['이름']: x['부서'] for x in record['사업']}
        front = [[cell_text(tc) for tc in tr.findall(P+'tc')] for tr in outer_tables(tops[1])[0].findall(P+'tr')][1:]
        assert dict(front) == home, (seed, n)
        for d in record['부서']:
            lo = int(d['범위'].split('-')[0].split('/')[1])
            mine = [x for x in sorted(record['사업'], key=lambda x: int(x['범위'].split('-')[0].split('/')[1])) if x['부서'] == d['이름']]
            assert [cell_text(next(outer_tables(tops[int(x['범위'].split('-')[0].split('/')[1])])[0].iter(P+'tc'))) for x in mine] == [str(k) for k in range(1, len(mine)+1)], (seed, n)
            if d['이름'] not in told and not any(x['이름'] in told for x in mine):
                grid = cells_of(outer_tables(tops[lo+1])[0])
                assert [(cell_text(grid[r, 1]), cell_text(grid[r, 2])) for r in range(1, 1+max(r for r, _ in grid))] == [(f'{k}.', x['이름']) for k, x in enumerate(mine, 1)], (seed, n)


def covering(tbl):
    """표의 (행, 열)마다 그 자리를 덮는 칸들"""
    out = {}
    for (r, c), tc in cells_of(tbl).items():
        size = tc.find(P+'cellSpan')
        for at in product(range(r, r+int(size.get('rowSpan'))), range(c, c+int(size.get('colSpan')))):
            out.setdefault(at, []).append(tc)
    return out


@pytest.mark.parametrize('seed', range(120))
def test_rows_put_into_grouped_tables(tmp_path, seed):
    """묶음이 한두 겹이고 왼쪽에 연번 열이 있기도 한 표에 줄을 마구 넣는다. 칸이 겹치거나 비지 않고, 원래 줄은 제 묶음에 그대로 있고, 같은 과제가 두 칸에 나오지 않는다."""
    g, rows, spans, serial = random.Random(seed), [], {}, count(1)
    deep, left = g.choice([1, 2]), g.choice([0, 0, 1])          # 묶음의 겹 수, 연번 열이 있나
    rows.append([*['연번']*left, *['큰 과제', '과제'][2-deep:], '사업', '부서'])
    for x in range(1, g.randint(2, 4)):
        start = len(rows)
        for y in range(1, g.randint(2, 4)):
            top, tall = len(rows), g.randint(1, 3)
            rows += [[*[str(len(rows)+z)]*left, *[f'{x}. 갈래' if len(rows)+z == start else None][:deep-1], f'{x}-{y}. 과제' if not z else None, f'사업{next(serial)}', '하늘부'] for z in range(tall)]
            spans[top, left+deep-1] = tall
        if deep == 2:
            spans[start, left] = len(rows)-start
    path = write(tmp_path/'글.hwpx', [[first('앞'), table(rows, spans=spans)]])
    was, fixes, name = {at: cell_text(tcs[0], '') for at, tcs in covering(outer_tables(Book(path).tops(0)[1])[0]).items()}, [], left+deep
    for _ in range(g.randint(1, 4)):
        if fixes and g.random() < .4:          # 바로 앞에 넣은 줄과 같은 과제의 줄을 하나 더
            before = fixes[-1]
            fixes.append({**before, '바꿀': before['바꿀'].replace('새 사업', f'새 사업{next(serial)}-')})
            continue
        r = g.randrange(len(rows))
        full = [c for c in range(left, name) if not r or was.get((r+1, c)) != was[r, c]]          # 이 행에서 끝나는 묶음 칸들
        like = r if r and g.random() < .5 else r+1 if r+1 < len(rows) and g.random() < .6 else None          # 위나 아래 줄과 같은 과제, 아니면 새 과제
        heads = [was[like, c] if like else ['9. 새 갈래', f'9-{next(serial)}. 새 과제'][c-left+2-deep] for c in full]
        fixes.append({'작업': '행 넣기', '위치': f'0/1#0:{r}', '바꿀': ' | '.join([*[g.choice(['', '7'])]*left, *heads, f'새 사업{next(serial)}', '숲부'])})
    book = Book(path)
    _, failed, _ = apply.apply(book, {'부서': [], '사업': [], '정할것': [], '살필것': [], '고침': fixes}, True)
    tbl = outer_tables(book.tops(0)[1])[0]
    now, high = covering(tbl), len(tbl.findall(P+'tr'))
    assert high == len(rows)+len(fixes)-len(failed) and now.keys() == {*product(range(high), range(name+2))} and all(len(tcs) == 1 for tcs in now.values())
    said = {at: cell_text(tcs[0], '') for at, tcs in now.items()}
    assert [said[r, name] for r in range(high) if not said[r, name].startswith('새')] == [row[name] for row in rows]
    for r in range(1, high):
        old = next((k for k in range(1, len(rows)) if was[k, name] == said[r, name]), None)
        assert old is None or [said[r, c] for c in range(name)] == [was[old, c] for c in range(name)]
        for c in range(left, name) if r > 1 and not failed else ():
            if [said[r, k] for k in range(left, c+1)] == [said[r-1, k] for k in range(left, c+1)]:
                assert now[r, c][0] is now[r-1, c][0], (r, c, said[r, c], fixes)
