"""열여섯 번째 검토에서 나온 것 가운데 반영과 따라 고치기의 것. 모두 가상 계획서다."""
import pytest
from conftest import box, first, p, table, write
from test_round10 import cell, files, followed, laid, new_program, plan, program, rows_of, title
from test_round14a import HIDE, copied, turn

import apply
from hwpx import P, Book, cell_text, cells_of, outer_tables, passages, text


# ── 사업의 끝에 넣은 글 ──
def at_the_end(tmp_path, *fixes, gap=(p(),)):
    """숲부 표지의 쪽이 '쪽 감추기, 빈 줄, 표지'로 시작하는 계획서. 하늘부의 마지막 사업 '구름 기록'의 범위는 그 빈 줄(0/9)까지다. gap은 마지막 글 뒤의 빈 줄이다. {부서: 글}을 돌려준다."""
    body, n = [first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), p('모아 전시한다.'), *gap, turn(HIDE), p(), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p('쉰다.'), p('부록', 2), p('연혁'), p('규정')], len(gap)
    laid(Book(write(tmp_path/'글.hwpx', [body])), (0, 1, 2, 4, n+7, n+10, n+13)).save(tmp_path/'계획서.hwpx')
    programs = [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '구름 기록', '하늘부', f'0/4-0/{n+8}'), program('3', '숲길 걷기', '숲부', f'0/{n+10}-0/{n+12}')]
    out, _ = files(tmp_path/'계획서.hwpx', plan([('하늘부', f'0/1-0/{n+8}'), ('숲부', f'0/{n+9}-0/{n+12}')], programs, fixes), tmp_path)
    return {k: ' '.join(s.split()) for k, s in out.items()}


PUT = {'작업': '넣기', '위치': '0/9', '바꿀': '비가 오면 실내에서 한다.'}


@pytest.mark.parametrize('work, what, sky, wood', [
    ('옮기기', '0/6', '적는다. 비가 오면 실내에서 한다.', '쉰다. 모아 전시한다.'), ('베끼기', '0/6', '적는다. 모아 전시한다. 비가 오면 실내에서 한다.', '쉰다. 모아 전시한다.'), ('옮기기', '0/5-0/6', '2구름 기록담당 비가 오면 실내에서 한다.', '쉰다. 적는다. 모아 전시한다.'),
    ('옮기기', '0/4-0/6', '본다.', '쉰다. 2구름 기록담당 적는다. 모아 전시한다. 비가 오면 실내에서 한다.')], ids=['last', 'copy', 'body', 'whole'])
def test_a_line_put_at_the_end_does_not_leave_with_the_last_paragraph(tmp_path, work, what, sky, wood):
    """사업의 끝에 적은 글을 도구가 마지막 문단에 당겨 붙였다. 그 문단만 다른 부서로 보내거나 베꼈으면 따라가지 않고, 사업을 제목부터 옮겼으면 따라간다."""
    out = at_the_end(tmp_path, {'작업': work, '위치': what, '뒤에': '0/13'}, PUT)
    assert out['하늘부'].endswith(sky) and out['숲부'].endswith(wood)


def test_a_paragraph_moved_to_the_end_stays_there(tmp_path):
    """사업의 끝으로 옮겨 온 글도, 거기에 있던 마지막 문단이 떠날 때 딸려 가지 않는다."""
    out = at_the_end(tmp_path, {'작업': '옮기기', '위치': '0/11', '뒤에': '0/8'}, {'작업': '옮기기', '위치': '0/6', '뒤에': '0/12'}, gap=())
    assert out['하늘부'].endswith('적는다. 걷는다.') and out['숲부'].endswith('쉰다. 모아 전시한다.')


def test_lines_put_on_the_blank_lines_keep_their_order(tmp_path):
    """사업 끝의 빈 줄들에 나눠 넣은 글은 적은 자리의 차례로 놓인다."""
    out = at_the_end(tmp_path, PUT, {'작업': '넣기', '위치': '0/8', '바꿀': '날마다 바꾼다.'}, {'작업': '넣기', '위치': '0/7', '바꿀': '복도에 건다.'})
    assert out['하늘부'].endswith('모아 전시한다. 복도에 건다. 날마다 바꾼다. 비가 오면 실내에서 한다.')


# ── 줄을 나눠 적은 부서 이름 ──
def lines(*some, how):
    return cell(*some) if how == 'paragraphs' else p(raw=f'<hp:t>{"<hp:lineBreak/>".join(some)}</hp:t>')


def moved_title(tmp_path, who, old, new, covers, cover=None, theirs=None):
    """old의 '별빛 관찰'을 new로 옮긴 뒤 (그 제목의 부서 칸, 옮기지 않은 제목의 부서 칸의 줄들, 못 바꾼 제목)"""
    body = [first('앞'), box(old), title('1', '별빛 관찰', who), p('본다.'), title('2', '구름 기록', who), p('적는다.'), cover or box(new), title('3', '숲길 걷기', theirs or new), p('걷는다.'), p('부록', 2)]
    programs = [program('1', '별빛 관찰', old, '0/2-0/3', new), program('2', '구름 기록', old, '0/4-0/5'), program('3', '숲길 걷기', new, '0/7-0/8')]
    _, failed, record = apply.apply(book := Book(write(tmp_path/'글.hwpx', [body])), plan([(old, '0/1-0/5'), (new, '0/6-0/8')] if covers else [], programs), True)
    said = {name: [part.text for part in passages(next(q for q in book.tops(0) if name in text(q)))][2:] for name in ('별빛 관찰', '구름 기록')}
    assert not failed
    return said['별빛 관찰'], said['구름 기록'], [r['번호'] for r in record['못바꾼제목']]


@pytest.mark.parametrize('covers', [True, False], ids=['covers', 'no covers'])
@pytest.mark.parametrize('how', ['paragraphs', 'line break'])
@pytest.mark.parametrize('some, want', [(('하늘', '바다부'), ['숲부']), (('하늘바', '다부장 김하늘'), ['숲부장 김하늘']), (('담당: 하늘', '바', '다부'), ['담당: 숲부']), (('땅부', '하늘', '바다부', '김하늘'), ['땅부', '숲부', '김하늘'])], ids=['two', 'chief', 'three', 'among others'])
def test_a_department_name_wrapped_in_a_title(tmp_path, covers, how, some, want):
    """좁은 칸에 '하늘' / '바다부'처럼 줄을 나눠 적은 이름의 둘째 줄만 바꾸면 '하늘숲부'가 된다. 앞줄까지 부서 이름 하나로 읽는다. 옮기지 않은 제목은 나뉜 그대로다."""
    assert moved_title(tmp_path, lines(*some, how=how), '하늘바다부', '숲부', covers) == (want, list(some), [])


@pytest.mark.parametrize('covers', [True, False], ids=['covers', 'no covers'])
def test_the_name_of_a_department_that_wraps_its_name(tmp_path, covers):
    """받는 부서의 표지와 제목에 이름이 두 줄로 나뉘어 있어도, 옮겨 온 제목에는 이름 전체를 적는다."""
    cover = p(raw=f'<hp:rect><hp:drawText><hp:subList>{p("하늘", 2)}{p("바다부", 2)}</hp:subList></hp:drawText></hp:rect>')
    assert moved_title(tmp_path, '숲부', '숲부', '하늘바다부', covers, cover, cell('하늘', '바다부'))[0] == ['하늘바다부']


@pytest.mark.parametrize('covers', [True, False], ids=['covers', 'no covers'])
def test_a_name_that_may_be_wrapped_is_told(tmp_path, covers):
    """앞줄에 다른 말이 있으면 부서 이름이 나뉜 것인지 알 수 없다. 바꾸지 않고 알린다."""
    assert moved_title(tmp_path, cell('맑은 하늘', '바다부'), '하늘바다부', '숲부', covers) == (['맑은 하늘', '바다부'], ['맑은 하늘', '바다부'], ['1'])


def test_a_wrapped_name_in_a_group_title_and_a_new_cover(tmp_path):
    """옮긴 사업을 따라 베낀 묶음 제목과, 새 부서를 만들며 베낀 표지에서도 나뉜 이름 전체를 바꾼다."""
    cover = p(raw=f'<hp:rect><hp:drawText><hp:subList>{p("하늘", 2)}{p("바다부", 2)}</hp:subList></hp:drawText></hp:rect>')
    body = [first('앞'), cover, title('1-1', '함께 자라는 교실', cell('하늘', '바다부'), 3), title('1-1-1', '별빛 관찰'), p('본다.'), title('1-1-2', '구름 기록'), p('적는다.'), box('숲부'), title('2-1', '몸이 튼튼한 우리', '숲부', 3), title('2-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [program('1-1-1', '별빛 관찰', '하늘바다부', '0/3-0/4', '숲부', 제목묶음='0/2'), program('1-1-2', '구름 기록', '하늘바다부', '0/5-0/6', '땅부', 제목묶음='0/2'), program('2-1-1', '숲길 걷기', '숲부', '0/9-0/10', 제목묶음='0/8')]
    t = plan([('하늘바다부', '0/1-0/6'), ('숲부', '0/7-0/10')], programs)
    t['부서'].append({'이름': '땅부', '표지': '0/1', '뒤에': '숲부'})
    _, failed, _ = apply.apply(book := Book(write(tmp_path/'글.hwpx', [body])), t, True)
    said = ['|'.join(part.text for part in passages(q)) for q in book.tops(0)]
    assert not failed and [s for s in said if '함께 자라는' in s] == ['1-1|함께 자라는 교실|숲부', '1-1|함께 자라는 교실|땅부'] and '땅부' in said and '하늘|바다부' in said


@pytest.mark.parametrize('listed, new, want', [('바다부/하늘바다부', '바다부', '바다부'), ('유치원/바다부', '유치원', '유치원'), ('유치원/바다부', '바다부', '바다부')], ids=['inside', 'no suffix', 'after it'])
def test_only_the_name_is_taken_from_a_title_with_two_departments(tmp_path, listed, new, want):
    """부서 표지가 없는 계획서. 새 부서의 첫 제목에 부서가 둘 적혀 있으면 그 부서의 이름만 옮겨 적는다."""
    body = [first('앞'), p('안내'), title('1', '별빛 관찰', listed), p('본다.'), title('2', '구름 기록', '숲부'), p('적는다.'), title('3', '숲길 걷기', listed.split('/')[1]), p('걷는다.'), title('4', '텃밭 가꾸기', listed.split('/')[0]), p('가꾼다.')]
    programs = [program('1', '별빛 관찰', new, '0/2-0/3'), program('2', '구름 기록', '숲부', '0/4-0/5', new), program('3', '숲길 걷기', listed.split('/')[1], '0/6-0/7'), program('4', '텃밭 가꾸기', listed.split('/')[0], '0/8-0/9')]
    _, failed, _ = apply.apply(book := Book(write(tmp_path/'글.hwpx', [body])), plan([], programs), True)
    assert not failed and rows_of(outer_tables(book.tops(0)[4])[0]) == [['2', '구름 기록', want]]


# ── 베끼기와 행 넣기 ──
@pytest.mark.parametrize('said, want', [('\n2. 들판 학교', ['함께하는 배움', '', '2. 들판 학교', '배운다.']), ('\n\n뛴다.\n', ['함께하는 배움', '', '6. 숲속 학교', '뛴다.']), ('나누는 배움\n', ['나누는 배움', '', '6. 숲속 학교', '배운다.'])], ids=['second', 'third', 'first'])
def test_a_first_line_left_blank_keeps_the_first_paragraph(tmp_path, said, want):
    """'바꿀'의 첫 줄을 비워 둔 것은 첫 문단을 그대로 두라는 뜻이다. 범위 안의 빈 문단은 세지 않는다."""
    made, _, failed = copied(tmp_path, [p('함께하는 배움', 3), p(), p('6. 숲속 학교', 1), p('배운다.')], said)
    assert not failed and [text(q) for q in made] == want


def test_a_new_row_does_not_join_a_wider_cell(tmp_path):
    """바로 아래의 묶음 칸과 글이 같아도 옆으로 합친 너비가 다르면 한 칸이 될 수 없다. 합치면 칸이 겹친 표가 된다."""
    s = table([['영역', None, '시간'], ['자율', '적응 활동', '10'], [None, '행사 활동', '8'], ['동아리', None, '20']], spans={(1, 0): 2})
    for r in (0, 3):
        s = s.replace(f'colAddr="0" rowAddr="{r}"/><hp:cellSpan colSpan="1"', f'colAddr="0" rowAddr="{r}"/><hp:cellSpan colSpan="2"')
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), s]]))
    _, failed, _ = apply.apply(book, plan([], [], [{'작업': '행 넣기', '위치': '0/1#0:2', '바꿀': '동아리 | 별 보기 모임 | 6'}]), True)
    grid = cells_of(outer_tables(book.tops(0)[1])[0])
    seats = [(r+k, c+n) for (r, c), tc in grid.items() for sp in [tc.find(P+'cellSpan')] for k in range(int(sp.get('rowSpan'))) for n in range(int(sp.get('colSpan')))]
    assert not failed and sorted(seats) == [(r, c) for r in range(5) for c in range(3)] and [cell_text(grid[k]) for k in ((3, 0), (3, 1), (3, 2), (4, 0), (4, 2))] == ['동아리', '별 보기 모임', '6', '동아리', '20']


# ── 따라 고치기 ──
def overview(tmp_path, who, fixes=(), extra=(), head='부서'):
    """'별빛 관찰하기'와 '구름 기록하기'를 한 칸에 적은 총괄표. (표의 첫 사업 줄, 직접 볼 곳)"""
    rows = [['과제', '사업', head], ['1-1-1. 함께 자라는 교실', cell('▸1-1-1-1. 별빛 관찰하기', '▸1-1-1-2. 구름 기록하기'), cell(*who)], ['1-1-2. 몸이 튼튼한 우리', cell('▸1-1-2-1. 숲길 나누기', '▸1-1-2-2. 텃밭 가꾸기'), '숲부']]
    body = [first('앞'), table(rows), box('하늘바다부'), title('1-1-1-1', '별빛 관찰하기'), p('본다.'), title('1-1-1-2', '구름 기록하기'), p('적는다.'), box('숲부'), title('1-1-2-1', '숲길 나누기'), p('나눈다.'), title('1-1-2-2', '텃밭 가꾸기'), p('가꾼다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰하기', '하늘바다부', '0/3-0/4'), program('1-1-1-2', '구름 기록하기', '하늘바다부', '0/5-0/6'), program('1-1-2-1', '숲길 나누기', '숲부', '0/8-0/9'), program('1-1-2-2', '텃밭 가꾸기', '숲부', '0/10-0/11'), *extra]
    tables, _, left = followed(tmp_path, body, [('하늘바다부', '0/2-0/6'), ('숲부', '0/7-0/11')], programs, fixes)
    return tables[0][1], left


@pytest.mark.parametrize('head, who', [('부서', ('하늘', '바다부')), ('담당', ('하늘', '바다부장')), ('부서', ('하늘', '바다'))], ids=['name', 'chief', 'short'])
def test_a_wrapped_department_cell_is_one_department(tmp_path, head, who):
    """사업이 둘인 줄의 좁은 부서 칸에 이름 하나를 두 줄로 나눠 적었다. 사업마다 적은 것으로 알고 한 줄을 빼면 '바다부'만 남는다."""
    row, left = overview(tmp_path, who, [{'사업': '1-1-1-1', '작업': '지우기', '위치': '0/3-0/4'}], head=head)
    assert row[1:] == ['▸1-1-1-2. 구름 기록하기', '/'.join(who)] and '0/1#0:1' not in left
    (tmp_path/'새').mkdir()
    row, left = overview(tmp_path/'새', who, [new_program('1-1-1-3', '바람 재기', '0/6')], [program('1-1-1-3', '바람 재기', '하늘바다부', '')], head)
    assert row[1].endswith('/▸1-1-1-3. 바람 재기') and row[2] == '/'.join(who) and '0/1#0:1' not in left


def test_the_name_is_not_learned_from_a_cell_with_two_departments(tmp_path):
    """사업마다 줄을 나눠 '바다부 / 하늘바다부'라고 적은 칸의 글 전체는 부서 하나를 부르는 말이 아니다."""
    rows = [['과제', '사업', '부서'], ['1-1-1. 함께 자라는 교실', '▸1-1-1-1. 별빛 관찰하기', '숲부'], ['1-1-2. 몸이 튼튼한 우리', cell('▸1-1-2-1. 구름 기록하기', '▸1-1-2-2. 숲길 나누기'), cell('바다부', '하늘바다부')]]
    body = [first('앞'), table(rows), box('하늘바다부'), title('1-1-2-2', '숲길 나누기'), p('나눈다.'), box('바다부'), title('1-1-2-1', '구름 기록하기'), p('적는다.'), box('숲부'), title('1-1-1-1', '별빛 관찰하기'), p('본다.'), p('부록', 2)]
    programs = [program('1-1-2-2', '숲길 나누기', '하늘바다부', '0/3-0/4'), program('1-1-2-1', '구름 기록하기', '바다부', '0/6-0/7'), program('1-1-1-1', '별빛 관찰하기', '숲부', '0/9-0/10', '하늘바다부')]
    tables, _, _ = followed(tmp_path, body, [('하늘바다부', '0/2-0/4'), ('바다부', '0/5-0/7'), ('숲부', '0/8-0/10')], programs)
    assert [r[2] for r in tables[0]] == ['부서', '하늘바다부', '바다부/하늘바다부']


@pytest.mark.parametrize('who, told', [('김하늘', True), ('하늘부장', False)], ids=['person', 'department'])
def test_a_line_added_beside_one_program_is_told(tmp_path, who, told):
    """사업이 하나뿐이던 칸에 새 사업의 줄을 더하면, 나란한 담당자와 쪽이 새 사업의 것으로도 읽힌다."""
    rows = [['과제', '교육 활동', '담당자', '쪽'], ['1-1-1. 함께 자라는 교실', '▸1-1-1-1. 별빛 관찰하기', who, '12'], ['1-1-2. 몸이 튼튼한 우리', cell('▸1-1-2-1. 숲길 나누기', '▸1-1-2-2. 텃밭 가꾸기'), cell('이바다', '박구름'), cell('14', '16')]]
    body = [first('앞'), box('하늘부'), table(rows), title('1-1-1-1', '별빛 관찰하기'), p('본다.'), title('1-1-2-1', '숲길 나누기'), p('나눈다.'), title('1-1-2-2', '텃밭 가꾸기'), p('가꾼다.'), box('숲부'), title('2-1-1-1', '새소리 듣기'), p('듣는다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰하기', '하늘부', '0/3-0/4'), program('1-1-2-1', '숲길 나누기', '하늘부', '0/5-0/6'), program('1-1-2-2', '텃밭 가꾸기', '하늘부', '0/7-0/8'), program('2-1-1-1', '새소리 듣기', '숲부', '0/10-0/11'), program('1-1-1-2', '구름 기록하기', '하늘부', '')]
    tables, _, left = followed(tmp_path, body, [('하늘부', '0/1-0/8'), ('숲부', '0/9-0/11')], programs, [new_program('1-1-1-2', '구름 기록하기', '0/4')])
    assert tables[0][1] == ['1-1-1. 함께 자라는 교실', '▸1-1-1-1. 별빛 관찰하기/▸1-1-1-2. 구름 기록하기', who, '12']
    assert ('[0/2#0:1,2]' in left) == told and '[0/2#0:1,3]' in left
