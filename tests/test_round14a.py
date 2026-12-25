"""열네 번째 검토에서 나온 것 가운데 반영, 따라 고치기, 번호, 사업 목록의 것. 모두 가상 계획서다."""
from itertools import count
import random
import re

import pytest
from conftest import box, first, p, table, tbl, write
from test_round10 import files, followed, laid, lay, new_program, pages, plan, program, put, rows_of, title

import apply
import follow
from hwpx import P, Book, Colors, Problem, cell_text, cells_of, load_json, outer_tables, passages, save_json, spans, text
import outline
import proof
import review
import split

HIDE = p(raw='<hp:ctrl><hp:pageHiding hideHeader="1"/></hp:ctrl>')          # 쪽 감추기만 든 문단


def turn(s):
    """새 쪽에서 시작하는 문단"""
    return s.replace('pageBreak="0"', 'pageBreak="1"', 1)


def tall(tbl_, col, skip=1):
    """그 열의 칸마다 (글, 걸친 줄 수). 제목 행(skip)은 뺀다."""
    return [(cell_text(tc, ' '), int(tc.find(P+'cellSpan').get('rowSpan'))) for (r, c), tc in sorted(cells_of(tbl_).items()) if c == col and r >= skip]


# ── 표에 줄 넣기 ──
MONTHS = [['월', '행사', '대상'], ['3', '입학식', '1학년'], [None, '학부모 총회', '학부모'], ['4', '과학 주간', '전교생'], [None, '상담 주간', '학부모']], {(1, 0): 2, (3, 0): 2}
TASKS = [['연번', '과제', '사업', '부서'], ['1', '1-1. 하늘', '별빛 관찰', '하늘부'], [None, None, '달빛 산책', '하늘부'], ['2', '1-2. 땅', '숲길 걷기', '숲부'], ['3', '1-4. 물', '갯벌 살피기', '숲부']], {(1, 0): 2, (1, 1): 2}
DEEP = [['연번', '방향', '과제', '사업'], ['1', '1. 살피는 학교', '1-1. 하늘', '별빛 관찰'], [None, None, None, '달빛 산책'], ['2', None, '1-2. 땅', '숲길 걷기'], ['3', '2. 걷는 학교', '2-1. 길', '나무 심기'], [None, None, None, '길 가꾸기']], {(1, 0): 2, (1, 1): 3, (1, 2): 2, (4, 0): 2, (4, 1): 2, (4, 2): 2}


@pytest.mark.parametrize('rows, at, new, cells', [
    (MONTHS, 2, '4 | 장애 공감 주간 | 전교생', [('3', 2), ('4', 3)]), (MONTHS, 2, '3 | 봄 소풍 | 전교생', [('3', 3), ('4', 2)]), (MONTHS, 4, '5 | 운동회 | 전교생', [('3', 2), ('4', 2), ('5', 1)]),
    (TASKS, 4, '4 | 1-5. 바다 | 물 아껴 쓰기 | 바다부', [('1', 2), ('2', 1), ('3', 1), ('4', 1)]),
    (TASKS, 3, ' | 1-2. 땅 | 텃밭 가꾸기 | 숲부', [('1', 2), ('2', 2), ('3', 1)]),          # 번호를 비워 두었으면 같은 과제의 번호에 잇는다
    (TASKS, 2, ' | 1-2. 땅 | 텃밭 가꾸기 | 숲부', [('1', 2), ('2', 2), ('3', 1)]),
    (DEEP, 3, '7 | 1. 살피는 학교 | 1-3. 바람 | 바람 재기', [('1', 2), ('2', 1), ('7', 1), ('3', 2)])],
    ids=['below', 'above', 'last', 'task', 'blank above', 'blank below', 'inside'])
def test_a_number_written_in_a_group_cell_is_kept(tmp_path, rows, at, new, cells):
    """월이나 연번을 묶음마다 한 칸에 적은 표. 새 줄에 적은 수가 위 줄의 칸에 묻혀 사라지면, 4월 행사가 3월 행사로 읽힌다."""
    book, failed = put(tmp_path, [first('앞'), table(rows[0], spans=rows[1])], {'작업': '행 넣기', '위치': f'0/1#0:{at}', '바꿀': new})
    t = outer_tables(book.tops(0)[1])[0]
    said, row = [s.strip() for s in new.split('|')], rows_of(t)[at+1]
    assert not failed and tall(t, 0) == cells and row[1:] == said[1:] and row[0] == (said[0] or '2')
    for c in range(1, len(said)-2):          # 번호가 달라도 여러 과제를 묶은 칸은 이어지고, 같은 과제가 두 칸에 나오지 않는다
        names = [s for s, _ in tall(t, c)]
        assert len(names) == len(set(names))


def test_every_value_of_new_rows_is_kept(tmp_path):
    """제목이 한두 줄이고 번호가 과제마다나 줄마다 있는 표에 줄을 마구 넣는다. 적은 글은 모두 제 열에 남고 원래 줄은 그대로다."""
    for seed in range(60):
        g, serial, spans = random.Random(seed), count(1), {}
        joined, heads = g.random() < .7, g.choice([1, 2])          # 번호를 과제마다 한 칸에 적나, 제목이 몇 줄인가
        full = [['번호', '과제', '사업', '담당'], ['번호', '과제', '사업', '부장']][:heads]
        rows = [full[0][:], [None, None, None, '부장']][:heads]
        spans.update({(0, c): 2 for c in range(3)} if heads == 2 else {})
        for n in range(1, g.randint(3, 5)):
            top, many = len(rows), g.randint(1, 3)
            for k in range(many):
                full.append([str(n if joined else len(rows)), f'1-{n}. 과제', f'사업 {next(serial)}', g.choice('가나')])
                rows.append([*(full[-1][:2] if not k else [None if joined else full[-1][0], None]), *full[-1][2:]])
            spans.update({(top, c): many for c in ((0, 1) if joined else (1,))})
        fixes, want = [], full[:]
        for r in sorted(g.sample(range(heads-1, len(full)), 2), reverse=True):
            over = r+1 < len(full) and r >= heads and full[r][1] == full[r+1][1]          # 과제의 가운데면 과제 칸은 적지 않는다
            like = full[r] if over or r >= heads and g.random() < .4 else full[r+1] if r+1 < len(full) and g.random() < .4 else ['80', f'8-{next(serial)}. 새 과제']
            new = [like[0] if joined else str(g.randint(70, 79)), like[1], f'새 사업 {next(serial)}', '다']
            fixes.append({'작업': '행 넣기', '위치': f'0/1#0:{r}', '바꿀': ' | '.join(new if not over else new[2:] if joined else [new[0], *new[2:]])})
            want.insert(r+1, new)
        book, failed = put(tmp_path, [first('앞'), table(rows, spans=spans)], *fixes)
        assert not failed and rows_of(outer_tables(book.tops(0)[1])[0]) == want, (seed, fixes)


def test_a_number_in_a_list_with_a_two_line_heading(tmp_path):
    """제목이 두 줄인 부서 목록에 옮겨 온 사업을 넣으면 번호가 1, 2, 3이 된다. '번호' 제목 칸이 두 줄에 걸쳤다고 번호들이 한 묶음인 것은 아니다."""
    rows = [['번호', '교육 활동', '담당', '쪽'], [None, None, '부장', None], ['1', '별빛 관찰하기', '가', '9'], ['2', '구름 기록하기', '나', '11']]
    body = [first('앞'), box('하늘부'), table(rows, spans={(0, 0): 2, (0, 1): 2, (0, 3): 2}), title('1', '별빛 관찰하기'), p('본다.'), title('2', '구름 기록하기'), p('적는다.'),
            box('숲부'), title('1', '숲길 걷기'), p('걷는다.'), title('2', '텃밭 가꾸기'), p('가꾼다.'), p('부록', 2)]
    programs = [program('하늘부 1', '별빛 관찰하기', '하늘부', '0/3-0/4'), program('하늘부 2', '구름 기록하기', '하늘부', '0/5-0/6'), program('숲부 1', '숲길 걷기', '숲부', '0/8-0/9', '하늘부'), program('숲부 2', '텃밭 가꾸기', '숲부', '0/10-0/11')]
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/1-0/6'), ('숲부', '0/7-0/11')], programs)
    assert [r[:2] for r in tables[0][2:]] == [['1', '별빛 관찰하기'], ['2', '구름 기록하기'], ['3', '숲길 걷기']]


@pytest.mark.parametrize('at, new, ok', [(2, '겨울 | 눈꽃 보기 | 5학년 | 1', False), (0, '겨울 | 눈꽃 보기 | 5학년 | 1', False), (2, '겨울 | 눈꽃 보기 | 5학년 | 1 | 5', True)], ids=['above total', 'below heading', 'all'])
def test_a_missing_cell_above_the_total_is_told(tmp_path, at, new, ok):
    """칸 하나를 빠뜨리고 적었는데 바로 아래가 옆으로 합친 '계' 줄이면, 그 줄의 꼴로 넣어 글이 한 칸씩 밀렸다."""
    rows = [['때', '활동', '대상', '횟수', '예산'], ['봄', '별빛 관찰', '3학년', '1', '10'], ['가을', '숲길 걷기', '4학년', '2', '20'], ['계', None, '', '3', '30']]
    rows = rows if at else [rows[0], rows[3]]
    last = len(rows)-1
    s = table(rows).replace(f'colAddr="0" rowAddr="{last}"/><hp:cellSpan colSpan="1"', f'colAddr="0" rowAddr="{last}"/><hp:cellSpan colSpan="2"')
    book, failed = put(tmp_path, [first('앞'), s], {'작업': '행 넣기', '위치': f'0/1#0:{at}', '바꿀': new})
    assert ('5개' in failed[0] and '4개' in failed[0]) if not ok else not failed and rows_of(outer_tables(book.tops(0)[1])[0])[at+1] == [w.strip() for w in new.split('|')]
    s = table([['활동', '1학기', '2학기'], ['별빛 관찰', '연중', None], ['숲길 걷기', '봄', '가을']]).replace('colAddr="1" rowAddr="1"/><hp:cellSpan colSpan="1"', 'colAddr="1" rowAddr="1"/><hp:cellSpan colSpan="2"')
    book, failed = put(tmp_path, [first('앞'), s], {'작업': '행 넣기', '위치': '0/1#0:0', '바꿀': '구름 기록 | 연중'})          # 본문 첫 행의 꼴로 적은 것은 넣는다
    assert not failed and rows_of(outer_tables(book.tops(0)[1])[0])[1] == ['구름 기록', '연중']


FRONT = [['과제', '사업', '부서'], ['1-1-1. 하늘을 살피는 학교', '1-1-1-1. 별빛 관찰하기', '하늘부'], [None, '1-1-1-2. 구름 기록하기', '하늘부'], ['1-1-2. 땅을 살피는 학교', '1-1-2-1. 돌멩이 모으기', '숲부']]


@pytest.mark.parametrize('work, at, said', [
    ('모두 바꾸기', '전체', '하늘과 우주를 살피는 학교'), ('모두 바꾸기', '전체', '하늘을 살피는 학교'), ('바꾸기', '0/1#0:1', '하늘과 우주를 살피는 학교'), ('바꾸기', '0/1', '하늘과 우주를 살피는 학교')], ids=['new', 'old', 'row', 'paragraph'])
def test_a_new_row_joins_a_task_that_is_being_renamed(tmp_path, work, at, said):
    """과제 이름을 이번에 바꾸는 중이면, 새 이름으로 적은 줄도 그 과제의 칸에 이어진다. '모두 바꾸기'로 바꾸는 이름이면 옛 이름으로 적은 줄도 그렇다."""
    book, failed = put(tmp_path, [first('앞'), table(FRONT, spans={(1, 0): 2})], {'작업': work, '위치': at, '지금': '하늘을 살피는 학교', '바꿀': '하늘과 우주를 살피는 학교', '갈래': '이름'},
                       {'작업': '행 넣기', '위치': '0/1#0:2', '바꿀': f'1-1-1. {said} | 1-1-1-3. 바람 재기 | 하늘부'})
    assert not failed and tall(outer_tables(book.tops(0)[1])[0], 0) == [('1-1-1. 하늘과 우주를 살피는 학교', 3), ('1-1-2. 땅을 살피는 학교', 1)]


@pytest.mark.parametrize('group, fixes, cells, told', [
    ('하늘을 살피는 학교', [{'작업': '모두 바꾸기', '위치': '전체', '지금': '하늘을 살피는 학교', '바꿀': '하늘과 우주를 살피는 학교', '갈래': '이름'}], [('1-1-1. 하늘과 우주를 살피는 학교', 3)], ''),
    ('하늘을 살피는 학교', [{'작업': '칸', '위치': '0/1#0:1,0', '바꿀': '1-1-1. 하늘과 우주를 살피는 학교', '갈래': '이름'}], [('1-1-1. 하늘과 우주를 살피는 학교', 3)], ''),
    ('하늘을 살피는 학교 만들기', [], [('1-1-1. 하늘을 살피는 학교', 3)], ''),
    ('서로 돕는 마을', [], [('1-1-1. 하늘을 살피는 학교', 2), ('1-1-1. 서로 돕는 마을', 1)], '하나로 맞추세요')], ids=['every', 'cell', 'wording', 'another'])
def test_a_new_program_goes_into_the_cell_of_its_task(tmp_path, group, fixes, cells, told):
    """앞쪽 총괄표와 묶음 제목의 과제 이름이 조금 달라도 같은 번호의 과제 칸이 둘 생기지 않는다. 번호만 같고 이름이 아주 다르면 알린다."""
    body = [first('앞'), table(FRONT, spans={(1, 0): 2}), box('하늘부'), title('1-1-1', group, '하늘부', 3), title('1-1-1-1', '별빛 관찰하기'), p('본다.'), title('1-1-1-2', '구름 기록하기'), p('적는다.'),
            box('숲부'), title('1-1-2', '땅을 살피는 학교', '숲부', 3), title('1-1-2-1', '돌멩이 모으기'), p('모은다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰하기', '하늘부', '0/4-0/5', 제목묶음='0/3'), program('1-1-1-2', '구름 기록하기', '하늘부', '0/6-0/7', 제목묶음='0/3'), program('1-1-2-1', '돌멩이 모으기', '숲부', '0/10-0/11', 제목묶음='0/9'), program('1-1-1-3', '바람 재기', '하늘부', '')]
    src = write(tmp_path/'글.hwpx', [body])
    t = plan([('하늘부', '0/2-0/7'), ('숲부', '0/8-0/11')], programs, [new_program('1-1-1-3', '바람 재기', '0/7'), *fixes])
    made, left = follow.Follow(t, Book(src), *follow.orders(t, src)).run()
    _, failed, _ = apply.apply(book := Book(src), {**t, '고침': [*t['고침'], *made]}, True)
    assert not failed and tall(outer_tables(book.tops(0)[1])[0], 0) == [*cells, ('1-1-2. 땅을 살피는 학교', 1)] and (told in ' '.join(left) if told else not left)


# ── 넣기 ──
def end_of_program(tmp_path, *fixes, where='0/3-0/7', to=''):
    """다음 장의 표지 쪽이 '쪽 감추기, 빈 줄, 표지'로 시작하는 계획서. 사업 2의 범위는 그 빈 줄까지다."""
    body = [first('앞'), title('1', '별빛 관찰', '하늘부'), p('본다.'), title('2', '구름 기록', '숲부'), p('적는다.'), p('모은다.'), turn(HIDE), p(), box('마음이 자라는 학교'), title('3', '숲길 걷기', '하늘부'), p('걷는다.'), p('부록', 2)]
    laid(Book(write(tmp_path/'글.hwpx', [body])), (0, 1, 3, 6, 9, 11)).save(tmp_path/'계획서.hwpx')
    t = plan([], [program('1', '별빛 관찰', '하늘부', '0/1-0/2'), program('2', '구름 기록', '숲부', where, to), program('3', '숲길 걷기', '하늘부', '0/9-0/10')], [{'작업': '넣기', **r} for r in fixes])
    return files(tmp_path/'계획서.hwpx', t, tmp_path)[0], pages(Book(tmp_path/'결과.hwpx'))


@pytest.mark.parametrize('to', ['', '하늘부'], ids=['stay', 'move'])
def test_a_line_put_at_the_end_goes_with_its_program(tmp_path, to):
    """사업 범위의 끝 주소에 넣은 글이 다음 표지의 쪽에 놓이면 맡은 부서의 파일에서 빠진다. 앞 문단에 넣은 글보다는 뒤에 온다."""
    out, page = end_of_program(tmp_path, {'위치': '0/7', '바꿀': '비가 오면 실내에서 한다.'}, {'위치': '0/5', '바꿀': '날마다 모은다.'}, to=to)
    assert '비가 오면' in out[to or '숲부'] and not any('비가 오면' in s for k, s in out.items() if k != (to or '숲부'))
    assert next(w for w in page if '구름 기록' in w).endswith('모은다. 날마다 모은다. 비가 오면 실내에서 한다.') and '마음이 자라는 학교' in page
    (tmp_path/'둘').mkdir()          # 어느 사업의 범위도 아닌 표지 쪽의 빈 줄에 넣은 글은 표지의 것이다. 앞 사업으로 끌고 가지 않는다
    out, page = end_of_program(tmp_path/'둘', {'위치': '0/7', '바꿀': '함께 돌보는 마음'}, where='0/3-0/5')
    assert '함께 돌보는 마음 마음이 자라는 학교' in page and '함께' not in out['숲부']


@pytest.mark.parametrize('with_new', [False, True], ids=['copies', 'with new'])
def test_two_copies_put_before_a_cover_are_both_programs(tmp_path, with_new):
    """앞장의 특색사업 둘을 마지막 사업의 끝(다음 표지의 쪽에 놓인 빈 줄)에 베끼면 저마다 사업이다. 둘째가 첫째의 글로 묻히거나, 새 사업이 함께 들어온다고 둘 다 목록에서 빠지지 않는다."""
    body = [first('앞'), title('8-1', '숲속 학교'), p('배운다.'), title('8-2', '들판 학교'), p('뛴다.'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), turn(HIDE), p(), p('부록', 2), p('연혁'), p('규정')]
    book = laid(Book(write(tmp_path/'글.hwpx', [body])), (0, 5, 10))
    fixes = [{'작업': '베끼기', '위치': '0/1-0/2', '뒤에': '0/11'}, {'작업': '베끼기', '위치': '0/3-0/4', '뒤에': '0/11'}, {'작업': '넣기', '위치': '0/11', '바꿀': '날마다 적는다.'}]
    new = {'사업': '3', '작업': '새 사업', '위치': '0/11', '본문': [['0/8', '3 | 바람 재기 | 담당'], ['0/9', '잰다.']]}
    programs = [program('1', '별빛 관찰', '하늘부', '0/6-0/7'), program('2', '구름 기록', '하늘부', '0/8-0/11'), *([program('3', '바람 재기', '하늘부', '')] if with_new else [])]
    _, failed, record = apply.apply(book, plan([('하늘부', '0/5-0/11')], programs, [*fixes, *([new] if with_new else [])]), True)
    tops = book.tops(0)
    said = {x['이름']: ' '.join(filter(None, (text(tops[i]) for s, lo, hi in spans(x['범위']) for i in range(lo, hi)))) for x in record['사업']}
    assert not failed and said == {'별빛 관찰': '1별빛 관찰담당 본다.', '구름 기록': '2구름 기록담당 적는다. 날마다 적는다.', '숲속 학교': '8-1숲속 학교담당 배운다.', '들판 학교': '8-2들판 학교담당 뛴다.', **({'바람 재기': '3바람 재기담당 잰다.'} if with_new else {})}


# ── 옮긴 사업의 제목 ──
def boxed(*some):
    return f'<hp:rect><hp:drawText><hp:subList>{"".join(p(s, 1) for s in some)}</hp:subList></hp:drawText></hp:rect>'


INNER = tbl([['활동', '협조 부서'], ['간식 나누기', '하늘부']])          # 제목과 한 문단에 든 본문의 표


@pytest.mark.parametrize('covers', [True, False], ids=['covers', 'no covers'])
@pytest.mark.parametrize('old, new, head, want', [
    ('방과후돌봄부', '돌봄부', tbl([['1', '저녁 배움 교실', '방과후돌봄부']], 1), '돌봄부'), ('과학정보부', '정보부', tbl([['1', '저녁 배움 교실', '과학정보부장']], 1), '정보부장'),
    ('하늘부', '숲부', tbl([['1']], 1)+tbl([['저녁 배움 교실', '하늘부']], 1)+INNER, '숲부'), ('하늘부', '숲부', tbl([['1', '저녁 배움 교실']], 1)+tbl([['하늘부']], 1)+INNER, '숲부'),
    ('하늘부', '숲부', boxed('1. 저녁 배움 교실 (하늘부)')+INNER, '1. 저녁 배움 교실 (숲부)'), ('하늘부', '숲부', boxed('1. 저녁 배움 교실 (숲부, 하늘부)')+INNER, '1. 저녁 배움 교실 (숲부)'),
    ('하늘부', '숲부', tbl([['1', '저녁 배움 교실', '하늘부 (하늘부장)']], 1), '숲부 (숲부장)'), ('하늘부', '숲부', tbl([['1', '저녁 배움 교실', '하늘부, 늘봄숲부']], 1), '숲부, 늘봄숲부')],
    ids=['inside', 'head', 'two boxes', 'own box', 'text box', 'both', 'twice', 'longer'])
def test_the_department_in_a_moved_title(tmp_path, covers, old, new, head, want):
    """새 부서의 이름이 옛 이름 안에 들어 있거나 제목이 첫 표에 없어도, 제목의 부서만 새 부서로 바뀐다. 본문 표의 협조 부서는 그대로다."""
    body = [first('앞'), box(old), p(raw=head), p('함께 배운다.'), title('2', '구름 기록'), p('적는다.'), box(new), title('3', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [program('1', '저녁 배움 교실', old, '0/2-0/3', new), program('2', '구름 기록', old, '0/4-0/5'), program('3', '숲길 걷기', new, '0/7-0/8')]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    was = [part.text for part in passages(book.tops(0)[2])]
    _, failed, record = apply.apply(book, plan([(old, '0/1-0/5'), (new, '0/6-0/8')] if covers else [], programs), True)
    now = [part.text for part in passages(next(q for q in book.tops(0) if '저녁 배움 교실' in text(q)))]
    assert not failed and not record['못바꾼제목'] and [(a, b) for a, b in zip(was, now, strict=True) if a != b] == [(next(s for s in was if old in s), want)]


@pytest.mark.parametrize('covers', [True, False], ids=['covers', 'no covers'])
def test_a_name_with_a_department_in_it_is_kept(tmp_path, covers):
    """사업 이름에 든 부서 이름은 이번에 이름을 고쳤어도 그대로 둔다. 새 부서가 이름에만 있으면 함께 적힌 것이 아니다."""
    names = ['숲부와 함께하는 저녁', '하늘부 살림', '별빛 관찰']
    body = [first('앞'), box('하늘부'), *(z for n, s in enumerate(names, 1) for z in (table([[f'{n} {s} (하늘부)' if n < 3 else f'{n} {s}']], 1) if n < 3 else p(raw=tbl([['3', s, '담당']], 1)+INNER), p('한다.'))), box('숲부'), title('4', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [*(program(str(n), s, '하늘부', f'0/{2*n}-0/{2*n+1}', '숲부') for n, s in enumerate(names, 1)), program('4', '숲길 걷기', '숲부', '0/9-0/10')]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    _, failed, record = apply.apply(book, plan([('하늘부', '0/1-0/7'), ('숲부', '0/8-0/10')] if covers else [], programs, [{'작업': '바꾸기', '위치': '0/4', '지금': '하늘부 살림', '바꿀': '하늘부 새살림'}]), True)
    said = [text(q) for q in book.tops(0) if outer_tables(q)]
    assert not failed and '1 숲부와 함께하는 저녁 (숲부)' in said and '2 하늘부 새살림 (숲부)' in said
    assert any(s.endswith('간식 나누기하늘부') for s in said) and [r['번호'] for r in record['못바꾼제목']] == ['3']          # 본문의 표에만 옛 부서가 적혀 있으면 알린다


def test_only_the_department_is_marked(tmp_path):
    """제목 한 칸에 부서가 두 번 적혀 있어도 모두 바꾼다. 부서만 칠하고 함께 적힌 담당 이름은 칠하지 않는다."""
    body = [first('앞'), p('안내'), p('1. 별빛 관찰 하늘부(하늘부장 김하늘)'), p('본다.'), title('2', '숲길 걷기', '숲부'), p('걷는다.')]
    programs = [program('1', '별빛 관찰', '하늘부', '0/2-0/3', '숲부'), program('2', '숲길 걷기', '숲부', '0/4-0/5')]
    _, failed, _ = apply.apply(book := Book(write(tmp_path/'글.hwpx', [body])), plan([], programs), True)
    runs = [(r.get('charPrIDRef') != '0', t.text) for r in book.tops(0)[2].findall(P+'run') for t in r.findall(P+'t') if t.text]
    assert not failed and [s for marked, s in runs if marked] == ['숲부', '숲부'] and ''.join(s for _, s in runs) == '1. 별빛 관찰 숲부(숲부장 김하늘)'


OWN = tbl([['1', '별빛 관찰', '하늘부']], 1)


@pytest.mark.parametrize('covers', [True, False], ids=['covers', 'no covers'])
@pytest.mark.parametrize('name, head, want', [
    ('별빛 관찰', boxed('1. 별빛 관찰  하늘부', '2. 구름 기록  하늘부')+boxed('1. 별빛 관찰     하늘부'), ['1. 별빛 관찰  숲부', '2. 구름 기록  하늘부', '1. 별빛 관찰     숲부']),
    ('별빛 관찰', boxed('1. 별빛 관찰  하늘부', '2. 구름 기록  하늘부')+OWN, ['1. 별빛 관찰  숲부', '2. 구름 기록  하늘부', '1', '별빛 관찰', '숲부']),
    ('별빛 관찰', tbl([['사업', '맡음'], ['구름 기록', '하늘부']])+OWN, ['사업', '맡음', '구름 기록', '하늘부', '1', '별빛 관찰', '숲부']),
    ('별빛과 달빛', tbl([['1', '구름 기록 이어 별빛 보기', '하늘부']], 1), ['1', '구름 기록 이어 별빛 보기', '숲부'])], ids=['text boxes', 'text box', 'table', 'another name'])
def test_a_list_on_the_page_of_a_title(tmp_path, covers, name, head, want):
    """장의 차례와 첫 사업의 제목이 한 문단에 있어도 옮긴 사업의 부서만 바꾼다. 사업표의 이름이 제목과 달라도 제목이 하나뿐이면 바꾼다."""
    body = [first('앞'), box('하늘부'), p(raw=head), p('본다.'), title('2', '구름 기록', '하늘부'), p('적는다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [program('1', name, '하늘부', '0/2-0/3', '숲부'), program('2', '구름 기록', '하늘부', '0/4-0/5'), program('3', '숲길 걷기', '숲부', '0/7-0/8')]
    _, failed, record = apply.apply(book := Book(write(tmp_path/'글.hwpx', [body])), plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')] if covers else [], programs), True)
    tops = book.tops(0)
    assert not failed and not record['못바꾼제목'] and [part.text for part in passages(tops[next(i for i, q in enumerate(tops) if text(q) == '본다.')-1])] == want


@pytest.mark.parametrize('group', [tbl([['1-1', '자라는 배움', '하늘부']], 1), boxed('1-1. 자라는 배움 (하늘부)')], ids=['table', 'text box'])
@pytest.mark.parametrize('both, want', [(False, ['하늘부', '숲부', '하늘부']), (True, ['숲부', '숲부', '숲부'])], ids=['first', 'both'])
def test_a_group_title_before_the_title(tmp_path, group, both, want):
    """묶음 제목과 첫 사업의 제목이 한 문단에 있으면, 묶음에 남는 사업이 있을 때 묶음 제목의 부서는 그대로다."""
    body = [first('앞'), p(raw=group+OWN), p('본다.'), title('2', '구름 기록', '하늘부'), p('적는다.'), title('3', '숲길 걷기', '숲부'), p('걷는다.')]
    programs = [program('1', '별빛 관찰', '하늘부', '0/1-0/2', '숲부', 제목묶음='0/1'), program('2', '구름 기록', '하늘부', '0/3-0/4', '숲부' if both else '', 제목묶음='0/1'), program('3', '숲길 걷기', '숲부', '0/5-0/6')]
    _, failed, record = apply.apply(book := Book(write(tmp_path/'글.hwpx', [body])), plan([], programs), True)
    said = [part.text for q in book.tops(0) for part in passages(q)]
    assert not failed and not record['못바꾼제목'] and [('숲부' if '숲부' in s else '하늘부') for s in said if '하늘부' in s or '숲부' in s] == [*want, '숲부']


def test_a_program_moved_by_hand_tells_its_new_department(tmp_path):
    """'옮기기'로 옮긴 사업의 제목에서 옛 부서를 찾지 못했으면 옮겨 간 부서를 함께 알린다."""
    body = [first('앞'), box('하늘부'), p(raw=tbl([['1', '별빛 관찰', '담당']], 1)+INNER), p('본다.'), title('2', '구름 기록'), p('적는다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '구름 기록', '하늘부', '0/4-0/5'), program('3', '숲길 걷기', '숲부', '0/7-0/8')]
    _, failed, record = apply.apply(Book(write(tmp_path/'글.hwpx', [body])), plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')], programs, [{'작업': '옮기기', '위치': '0/2-0/3', '뒤에': '0/8'}]), True)
    assert not failed and [(r['번호'], r['새부서']) for r in record['못바꾼제목']] == [('1', '숲부')]


def test_programs_that_leave_for_two_departments(tmp_path):
    """먼저 바꾼 제목의 새 부서를 옛 부서로 알고 다음 제목에서 지우지 않는다."""
    body = [first('앞'), p('안내'), title('1', '별빛 관찰', '하늘부'), p('본다.'), title('2', '구름 기록', '숲부장·하늘부, 바다부'), p('적는다.'), title('3', '숲길 걷기', '숲부'), p('걷는다.'), title('4', '갯벌 살피기', '바다부'), p('살핀다.')]
    programs = [program('1', '별빛 관찰', '하늘부', '0/2-0/3', '바다부'), program('2', '구름 기록', '하늘부', '0/4-0/5', '숲부'), program('3', '숲길 걷기', '숲부', '0/6-0/7'), program('4', '갯벌 살피기', '바다부', '0/8-0/9')]
    apply.apply(book := Book(write(tmp_path/'글.hwpx', [body])), plan([], programs), True)
    assert [rows_of(outer_tables(q)[0])[0][2] for q in book.tops(0) if outer_tables(q)] == ['바다부', '숲부장·바다부', '숲부', '바다부']


# ── 베끼기 ──
def copied(tmp_path, front, said='', numbers=()):
    """앞장의 글(front)을 하늘부의 '구름 기록' 끝에 베껴 실은 (실린 문단들, 기록, 넣지 못한 까닭)"""
    n = len(front)
    body = [first('앞'), *front, box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), p('부록', 2)]
    book = Book(write(tmp_path/'글.hwpx', [body], numbers=numbers))
    programs = [program('1', '별빛 관찰', '하늘부', f'0/{n+2}-0/{n+3}'), program('2', '구름 기록', '하늘부', f'0/{n+4}-0/{n+5}')]
    _, failed, record = apply.apply(book, plan([('하늘부', f'0/{n+1}-0/{n+5}')], programs, [{'작업': '베끼기', '위치': f'0/1-0/{n}', '뒤에': f'0/{n+5}', '바꿀': said}]), True)
    return book.tops(0)[n+6:-1], record, ' '.join(w for _, w in failed)


def words_in(q):
    return ' | '.join(cell_text(tc, ' ') for t in outer_tables(q) for tc in t.iter(P+'tc')) or text(q)


@pytest.mark.parametrize('front, said, want', [
    ([p('6. 특수학급 교육과정 운영', 1), p('해마다 두 번 배운다.')], '2. 특수학급 운영', ['2. 특수학급 운영', '해마다 두 번 배운다.']),
    ([title('6', '특수학급 교육과정 운영'), p('해마다 두 번 배운다.')], '2 | 특수학급 운영 | 담당 확인\n해마다 네 번 배운다.', ['2 | 특수학급 운영 | 담당 확인', '해마다 네 번 배운다.']),
    ([p('숲속 학교', 1, para=1), p('배운다.'), p('나눈다.')], '2. 들판 학교\n\n함께 나눈다.', ['들판 학교', '배운다.', '함께 나눈다.'])], ids=['text', 'second line', 'skip'])
def test_lines_given_for_a_copy_are_written(tmp_path, front, said, want):
    """베낀 글의 제목과 문장이 표가 아니라 글 문단이어도 '바꿀'에 적은 새 글로 바뀐다. 비운 줄의 문단은 그대로 두고, 저절로 붙는 번호와 겹치는 번호는 뗀다."""
    made, _, failed = copied(tmp_path, front, said)
    assert not failed and [words_in(q) for q in made] == want


def test_a_copy_does_not_lose_what_it_cannot_write(tmp_path):
    """적은 줄이 문단보다 많거나 글 사이에 그림이 있어 바꿀 수 없으면 알린다. 제목 옆의 그림은 그대로 실린다."""
    picture = '<hp:pic/>'
    assert '3줄' in copied(tmp_path, [p('6. 숲속 학교', 1), p('배운다.')], '2. 들판 학교\n가\n나')[2]
    assert '그림' in copied(tmp_path, [p(raw=f'<hp:t>6. 숲속</hp:t>{picture}<hp:t> 학교</hp:t>', char=1), p('배운다.')], '2. 들판 학교')[2]
    made, record, _ = copied(tmp_path, [p(raw=f'<hp:t>6. 숲속 학교</hp:t>{picture}', char=1), p('배운다.')], '2. 들판 학교')
    assert text(made[0]) == '2. 들판 학교' and made[0].find('.//'+P+'pic') is not None and [x['이름'] for x in record['사업'] if x.get('들여옴')] == ['2. 들판 학교']


@pytest.mark.parametrize('front, names', [
    ([table([['영역', '시간'], ['교통', '11'], ['재난', '6']]), p('위 시간을 지킨다.')], []), ([p('안전교육은 한 해에 51시간 이상 한다.'), p('학기마다 나누어 한다.')], []),
    ([table([['안전교육은 한 해에 51시간 이상 한다.']]), p('학기마다 나누어 한다.')], []), ([p('안전교육 시수 기준'), table([['교통', '11'], ['재난', '6']])], []),
    ([table([['특색교육 숲속 학교']], 1), p('배운다.')], ['특색교육 숲속 학교']), ([p('특수학급 교육과정 운영', 3), p('배운다.')], ['특수학급 교육과정 운영']),
    ([p('특수학급 교육과정 운영', 3), title('1-1', '운영 방침'), p('배운다.'), title('1-2', '세부 추진 계획'), p('나눈다.')], ['특수학급 교육과정 운영']),          # 안에 든 것은 소제목이다
    ([p('특색 교육활동', 3), title('1-1', '숲속 학교'), p('배운다.'), title('1-2', '들판 학교'), p('뛴다.')], ['숲속 학교', '들판 학교'])],
    ids=['table', 'sentences', 'framed', 'caption', 'box', 'big', 'sections', 'programs'])
def test_only_a_title_opens_a_copied_program(tmp_path, front, names):
    """앞장의 시수표나 문장 몇 줄을 어느 사업의 끝에 베꼈으면 그 사업을 고친 것이다. 새 사업이 생겼다고 부서에 알리지 않는다."""
    _, record, failed = copied(tmp_path, front)
    split.locate(record)
    assert not failed and [x['이름'] for x in record['사업'] if x.get('들여옴')] == names and (names or record['고침'][0]['고친사업'] == ['2'])


# ── 빈칸으로 벌려 적은 제목 ──
def spaced(*runs, boxed_=True):
    """글자 모양이 다른 조각들로 된 제목"""
    q = '<hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'+''.join(f'<hp:run charPrIDRef="{c}"><hp:t>{s}</hp:t></hp:run>' for c, s in runs)+'</hp:p>'
    return p(raw=f'<hp:rect><hp:drawText><hp:subList>{q}</hp:subList></hp:drawText></hp:rect>') if boxed_ else q


@pytest.mark.parametrize('like, said, gap', [
    (spaced((1, '1.  별빛 관찰'+' '*10+'하늘부')), '4.  바람 재기 | 숲부', 12), (spaced((1, '1. 별빛  관찰'+' '*10+'하늘부(담당)')), '4. 바람 재기 | 숲부(담당)', 13),
    (spaced((1, '1. 별빛 관'), (1, '찰'+' '*10+'하늘부')), '4. 바람 재기 | 숲부', 12), (spaced((1, '1. 별빛 '), (0, '관찰'+' '*10+'하늘부')), '4. 바람 재기 | 숲부', 12),
    (spaced((1, '1. 별빛 관찰'+' '*4), (0, ' '*6+'하늘부')), '4. 바람과 구름 재기 | 숲부', 5), (spaced((1, '1. 별빛 관찰'+' '*10+'하늘부'), boxed_=False), '4. 바람 재기 | 숲부', 12)],
    ids=['two blanks', 'in name', 'cut', 'cut by shape', 'gap in two', 'paragraph'])
def test_a_spaced_title_is_filled_as_written(tmp_path, like, said, gap):
    """번호 뒤나 이름 가운데에 빈칸이 둘이어도, 글이 여러 조각으로 나뉘어 있어도 적은 글 그대로 들어가고 사이의 빈칸만 맞춰진다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), like]]))
    made = ''.join(part.text for part in passages(apply.fill(book.tops(0)[1], said, Colors(book.head))))
    name, dept = said.split(' | ')
    assert made == name+' '*gap+dept


# ── 글로 적은 번호 ──
@pytest.mark.parametrize('second', ['4~5월 운영', '4 ~ 5월 운영', '3일간 집중 운영', '3.1절 계기교육'])
def test_a_line_after_a_number_may_begin_with_a_month(tmp_path, second):
    """'2. 4~5월 운영'의 2는 번호다. 날짜로 보아 건너뛰면 멀쩡한 목록이 어긋났다고 하고, 줄을 넣은 뒤에는 2번이 둘인 줄 모른다."""
    book = lay(tmp_path, *map(p, ('1. 3월 준비', f'2. {second}', '3. 6월 나눔', '4. 7월 평가')))
    was, origin = review.uneven(book), {q: (0, i) for i, q in enumerate(book.tops(0))}
    assert not proof.misnumbered(book)
    apply.apply(book, plan([], [], [{'작업': '넣기', '위치': '0/1', '바꿀': '2. 3월 말 안내'}]), True)
    assert re.findall(r'(\d)\. → (\d)\.', ' '.join(review.renumbered(book, was, origin))) == [('2', '3'), ('3', '4'), ('4', '5')]


# ── 사업 목록과 직접 볼 곳 ──
def test_departments_matched_by_hand_outlive_a_new_map(tmp_path, capsys):
    """안내서대로 부서 이름을 손으로 맞춘 사업표를 '빈 뼈대'로 보고 새로 뽑으면 옛 이름으로 되돌아간다. 멈추고, 되돌아갈 곳을 알린다."""
    body = [first('앞'), title('1', '별빛 관찰', '교육연구부'), p('본다.'), title('2', '구름 기록', '연구부'), p('적는다.'), title('3', '숲길 걷기', '생활안전부'), p('걷는다.')]
    src, out = write(tmp_path/'글.hwpx', [body]), tmp_path/'표.json'
    draw = lambda where: outline.main([str(src), '--map', f'사업={where}', '--out', str(out)])
    draw('0/1,0/3')
    outline.main([str(src), '--table', str(out), '--overlap'])          # 도구가 살필것을 적은 것은 손댄 것이 아니다
    draw('0/1,0/3,0/5')
    t = load_json(out)
    assert len(t['사업']) == 3
    t['사업'][1]['부서'] = '교육연구부'
    save_json(out, t)
    with pytest.raises(Problem, match="이미 있습니다") as e:
        draw('0/1,0/3,0/5')
    assert "[0/3] 부서 '교육연구부' → '연구부'" in str(e.value) and load_json(out)['사업'][1]['부서'] == '교육연구부'


@pytest.mark.parametrize('at, what, done', [('0/1#0:2,0', '1-1. 큰 하늘', False), ('0/1#0:2,2', '숲부', True), ('0/1#0:2,1', '별빛 관찰하기 두 주간', True), ('0/1#0:1,0', '1-1. 큰 하늘', False)], ids=['task', 'department', 'name', 'another row'])
def test_only_the_place_that_was_told_counts_as_done(tmp_path, at, what, done):
    """직접 볼 곳의 같은 행에서 과제 이름 칸만 고쳤는데 '이미 이 자리를 고칩니다. 끝난 것입니다'라고 하면 부서 칸을 빠뜨린다."""
    rows = [['과제', '사업', '부서'], ['1-1. 하늘', '별빛 관찰하기', '하늘부'], ['1-1. 하늘', '별빛 관찰하기 주간', '하늘부'], ['1-2. 땅', '구름 기록하기', '하늘부'], ['2-1. 숲', '숲길 걷기 활동', '숲부']]
    body = [first('앞'), table(rows), box('하늘부'), title('1-1-1-1', '별빛 관찰하기'), p('본다.'), title('1-1-1-2', '구름 기록하기'), p('적는다.'), box('숲부'), title('2-1-1-1', '숲길 걷기 활동'), p('걷는다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰하기', '하늘부', '0/3-0/4', '숲부'), program('1-1-1-2', '구름 기록하기', '하늘부', '0/5-0/6'), program('2-1-1-1', '숲길 걷기 활동', '숲부', '0/8-0/9')]
    src, t = write(tmp_path/'글.hwpx', [body]), plan([('하늘부', '0/2-0/6'), ('숲부', '0/7-0/9')], programs, [{'작업': '칸', '위치': at, '바꿀': what, '갈래': '이름'}])
    said = next(s for s in follow.Follow(t, Book(src), *follow.orders(t, src)).run()[1] if s.startswith('[0/1#0:2,1]'))
    assert ('끝난 것입니다' in said) == done


# ── 쪽을 통째로 지울 때 ──
@pytest.mark.parametrize('cut', [['0/6-0/7'], ['0/7', '0/6']], ids=['range', 'one by one'])
@pytest.mark.parametrize('after', [[], [turn(p('부록'))]], ids=['end', 'appendix'])
def test_a_cut_page_at_the_end_of_a_section_leaves_nothing(tmp_path, cut, after):
    """구역의 마지막 쪽이거나 한 쪽의 글을 여러 줄로 나눠 지웠어도, 그 쪽을 열던 '쪽 감추기' 문단만 든 빈 쪽이 남지 않는다."""
    body = [first('앞'), turn(box('하늘부')), turn(title('1', '별빛 관찰')), p('본다.'), p('적는다.'), turn(HIDE), p('MEMO'), p('적을 곳'), *after]
    book = laid(Book(write(tmp_path/'글.hwpx', [body, [first(), box('숲부'), turn(title('1', '숲길 걷기')), *map(p, '가나다라')]])), (0, 1, 2, 5, 8))
    for q, at in zip(book.tops(1), '0901234', strict=True):
        q.find(P+'linesegarray/'+P+'lineseg').set('vertpos', at)
    t = plan([('하늘부', '0/1-0/7'), ('숲부', '1/0-1/6')], [program('1', '별빛 관찰', '하늘부', '0/2-0/4'), program('2', '숲길 걷기', '숲부', '1/2-1/6')], [{'작업': '지우기', '위치': at} for at in cut])
    _, failed, _ = apply.apply(book, t, True)
    assert not failed and pages(book) == ['앞', '하늘부', '1별빛 관찰담당 본다. 적는다.', *(['부록'] if after else [])]
