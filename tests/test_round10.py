"""여덟 번째 검토와 10회전 시험에서 나온 것. 모두 가상 계획서다."""
import copy
import json

from lxml import etree as ET
import pytest
from conftest import box, first, p, table, tbl, write

import apply
import duties
import follow
import hwp
from hwpx import P, Book, Problem, blank, cell_text, cells_of, outer_tables, readable, save_json, silent, text
from lines import placed
import outline
import proof
import review
import split
import table as sheet


def program(code, name, dept, where, new='', **more):
    return {'번호': code, '이름': name, '부서': dept, '범위': where, '새부서': new, '판정': '고치기' if where else '새로 넣기', '과제': [], '담당': dept, '이유': '', '의견': '', '확인': '승인' if new else '', **more}


def plan(depts, programs, fixes=(), asks=()):
    """부서는 (이름, 범위), 고침은 승인된 것으로 채운다."""
    blanks = {'사업': '', '지금': '', '바꿀': '', '갈래': '학교', '왜': '협의록', '쪽': '', '원문': '', '중요': '권장', '확인': '승인'}
    return {'부서': [{'이름': n, '범위': at} for n, at in depts], '사업': programs, '고침': [{**blanks, '순번': n, **r} for n, r in enumerate(fixes, 1)],
            '정할것': [{'추천': '', '이유': '', '부서': '', '답': '', '순번': n, **q} for n, q in enumerate(asks, 1)], '살필것': []}


def title(code, name, who='담당', char=1):
    return table([[code, name, who]], char)


def laid(book, tops):
    """문단마다 쪽에서의 높이를 적는다. tops는 쪽 맨 위에서 시작하는 문단의 차례들"""
    for i, q in enumerate(book.tops(0)):
        for seg in q.findall(P+'linesegarray/'+P+'lineseg'):
            seg.set('vertpos', '0' if i in tops else str(1000*(i+1)))
    return book


def pages(book):
    """쪽 나눔으로 끊은 쪽마다의 글"""
    out = []
    for q in book.tops(0):
        if q.get('pageBreak') == '1' or not out:
            out.append('')
        out[-1] += ' '+' '.join(text(q).split())
    return [' '.join(w.split()) for w in out]


def files(src, t, tmp_path, name='결과'):
    """반영하고 나눈 뒤 {부서: 그 파일의 글}과 기록"""
    save_json(tmp_path/f'{name}.json', t)
    apply.main([str(src), str(tmp_path/f'{name}.json'), str(tmp_path/f'{name}.hwpx')])
    split.main([str(tmp_path/f'{name}.hwpx'), str(tmp_path/f'{name}_부서')])
    out = {f.parent.name: '\n'.join(text(q) for q in Book(f).tops(0)) for f in (tmp_path/f'{name}_부서').rglob('*.hwpx')}
    return out, json.loads((tmp_path/f'{name}.기록.json').read_text(encoding='utf-8'))


# ── 반영과 나누기 ──
def test_a_page_left_blank_on_purpose_stays(tmp_path):
    """표지 뒤를 양면 인쇄로 비워 둔 계획서. 쪽을 채우던 빈 줄은 빼도 빈 쪽은 남긴다."""
    book = laid(Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), p(), p(), p(), p(), title('1-1-1-1', '별빛 관찰'), p('본다.'), p(), title('1-1-1-2', '구름 기록'), p('적는다.')]])), (0, 1, 3, 6, 9))
    apply.apply(book, plan([('하늘부', '0/1-0/10')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/6-0/8'), program('1-1-1-2', '구름 기록', '하늘부', '0/9-0/10')]), True)
    assert [w[:7] for w in pages(book)] == ['앞', '하늘부', '', '1-1-1-1', '1-1-1-2'] and sum(map(blank, book.tops(0))) == 1


def test_a_program_with_a_new_title_still_moves(tmp_path):
    """제목 문단을 지우고 새로 적었어도 합친 사업이 아니다. 새 부서로 옮기고 새 쪽에서 시작한다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), p('그린다.'), title('2', '구름 기록'), p('적는다.'), p('모은다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p('쉰다.')]])
    laid(Book(src), (0, 1, 2, 5, 8)).save(src := tmp_path/'계획서.hwpx')
    t = plan([('하늘부', '0/1-0/7'), ('숲부', '0/8-0/11')], [program('1', '별빛 관찰', '하늘부', '0/2-0/4'), program('2', '구름 기록', '하늘부', '0/5-0/7', '숲부'), program('3', '숲길 걷기', '숲부', '0/9-0/11')],
             [{'사업': '2', '작업': '지우기', '위치': '0/5'}, {'사업': '2', '작업': '넣기', '위치': '0/5', '바꿀': '2 구름 살피기\n담당: 숲부장'}])
    out, record = files(src, t, tmp_path)
    assert '구름 살피기' in out['숲부'] and '적는다.' in out['숲부'] and '구름' not in out['하늘부'] and [x['번호'] for x in record['옮긴사업']] == ['2'] and not record['합친사업']
    assert any(w.startswith('2 구름 살피기') for w in pages(Book(tmp_path/'결과.hwpx')))


def test_a_copied_front_plan_stays_with_its_department(tmp_path):
    """MEMO 쪽 앞이 쪽 감추기만 든 문단이어도, 사업 끝에 베낀 앞장의 글은 그 사업과 함께 떠나지 않는다."""
    hide = p(raw='<hp:ctrl><hp:pageHiding hideHeader="1"/></hp:ctrl>')
    src = write(tmp_path/'글.hwpx', [[first('앞'), title('2-1-8', '책 읽는 저녁'), p('저녁마다 읽는다.'), box('하늘부'), title('1-1', '별빛 관찰'), p('본다.'), title('1-2', '구름 기록'), p('적는다.'), hide, p('MEMO'), box('숲부'), title('2-1', '숲길 걷기'), p('걷는다.')]])
    laid(book := Book(src), (0, 1, 3, 4, 6, 8, 10, 11)).save(src := tmp_path/'계획서.hwpx')
    t = plan([('하늘부', '0/3-0/9'), ('숲부', '0/10-0/12')], [program('1-1', '별빛 관찰', '하늘부', '0/4-0/5'), program('1-2', '구름 기록', '하늘부', '0/6-0/8', '숲부'), program('2-1', '숲길 걷기', '숲부', '0/11-0/12')],
             [{'작업': '베끼기', '위치': '0/1-0/2', '뒤에': '0/7'}])
    assert silent(book.tops(0)[8]) and not blank(book.tops(0)[8])
    out, record = files(src, t, tmp_path)
    assert '저녁마다 읽는다.' in out['하늘부'] and '저녁마다' not in out['숲부'] and '적는다.' in out['숲부']
    assert [(x['이름'], x['부서']) for x in record['사업'] if x.get('들여옴')] == [('책 읽는 저녁', '하늘부')]


@pytest.mark.parametrize('work', ['새 사업', '재분배', '합치기'])
def test_the_appendix_keeps_its_own_page(tmp_path, work):
    """부록 쪽이 쪽 감추기만 든 문단으로 시작해도, 마지막 부서에 무엇을 넣거나 빼든 부록은 제 쪽에서 시작한다."""
    hide = p(raw='<hp:ctrl><hp:pageHiding hideHeader="1"/></hp:ctrl>')
    book = laid(Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p(), hide, p('부록'), p('학교 연혁')]])), (0, 1, 4, 6, 10))
    programs = [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '구름 기록', '하늘부', '0/4-0/5', '숲부' if work == '재분배' else ''), program('3', '숲길 걷기', '숲부', '0/7-0/10')]
    fixes = {'새 사업': [{'사업': '9', '작업': '새 사업', '위치': '숲부', '본문': [['0/7', '9 | 텃밭 가꾸기 | 담당'], ['0/8', '가꾼다.']]}], '재분배': [], '합치기': [{'사업': '3', '작업': '지우기', '위치': '0/8-0/10'}]}[work]
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/10')], programs+[program('9', '텃밭 가꾸기', '숲부', '')]*(work == '새 사업'), fixes), True)
    assert not failed and pages(book)[-1] == '부록 학교 연혁'


def test_a_moved_program_goes_under_its_own_group(tmp_path):
    """같은 묶음의 끝에 새 묶음을 단 새 사업을 넣었으면, 옮겨 온 사업은 그 앞에 놓인다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1', '탐구하는 학교', '하늘부', 3), title('1-1-1', '별빛 관찰'), p('본다.'), title('1-2', '자라는 학교', '하늘부', 3), title('1-2-1', '구름 기록'), p('적는다.'),
                                            box('숲부'), title('1-2', '자라는 학교', '숲부', 3), title('1-2-2', '나무 이름표'), p('단다.')]]))
    t = plan([('하늘부', '0/1-0/7'), ('숲부', '0/8-0/11')], [program('1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', 제목묶음='0/2'), program('1-2-1', '구름 기록', '하늘부', '0/6-0/7', 제목묶음='0/5'), program('1-2-2', '나무 이름표', '숲부', '0/10-0/11', '하늘부', 제목묶음='0/9'), program('1-3-1', '텃밭 가꾸기', '하늘부', '')],
             [{'사업': '1-3-1', '작업': '새 사업', '위치': '0/7', '본문': [['0/5', '1-3 | 가꾸는 학교 | 하늘부'], ['0/6', '1-3-1 | 텃밭 가꾸기 | 담당'], ['0/7', '가꾼다.']]}])
    _, failed, _ = apply.apply(book, t, True)
    said = [' '.join(text(q).split())[:5] for q in book.tops(0) if outer_tables(q)]
    assert not failed and [w for w in said if w[:3] in ('1-2', '1-3')] == ['1-2자라', '1-2-1', '1-2-2', '1-3가꾸', '1-3-1']


def test_rows_put_in_an_emptied_table_look_like_the_old_rows(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([[p('달', 2), p('일', 2)], [p('3월', 0), p('씨앗', 0)], [p('4월', 0), p('물', 0)]])]]))
    _, failed, _ = apply.apply(book, plan([], [], [{'작업': '행 지우기', '위치': '0/1#0:1'}, {'작업': '행 지우기', '위치': '0/1#0:2'}, {'작업': '행 넣기', '위치': '0/1#0:0', '바꿀': '5월 | 거두기'}]), True)
    grid = cells_of(outer_tables(book.tops(0)[1])[0])
    heights = {c.get('id'): c.get('height') for c in book.head.iter() if c.tag.endswith('}charPr')}
    assert not failed and [cell_text(grid[1, c]) for c in (0, 1)] == ['5월', '거두기'] and {heights[r.get('charPrIDRef')] for r in grid[1, 0].iter(P+'run')} == {'1100'}


def test_a_two_step_code_tells_the_department_that_lost_its_program(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('2-2', '별빛 관찰'), p('본다.'), title('2-3', '구름 기록 전시'), p('적는다.'), box('숲부'), title('3-1', '숲길 걷기'), p('걷는다.')]])
    t = plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')], [program('2-2', '별빛 관찰', '하늘부', '0/2-0/3'), program('2-3', '구름 기록 전시', '하늘부', '0/4-0/5', 판정='합치기'), program('3-1', '숲길 걷기', '숲부', '0/7-0/8')],
             [{'사업': '2-3', '작업': '지우기', '위치': '0/4-0/5'}, {'사업': '3-1', '작업': '넣기', '위치': '0/8', '바꿀': '구름을 적어 전시한다.'}], [{'물음': '2-3 구름 전시를 3-1 숲길 걷기에 합칠까요?', '추천': '합친다', '답': '추천대로'}])
    files(src, t, tmp_path)
    from openpyxl import load_workbook
    for dept in ('하늘부', '숲부'):
        assert [r[0] for r in load_workbook(tmp_path/'결과_부서'/dept/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2, values_only=True)] == ['이렇게 정함'], dept


# ── 따라 고치기 ──
def cell(*lines):
    return ''.join(p(s) for s in lines)


def rows_of(tbl_):
    """표를 줄마다. 위에서 걸쳐 내려온 칸도 글을 채운다."""
    out = {}
    for (r, c), tc in cells_of(tbl_).items():
        for k in range(r, r+int(tc.find(P+'cellSpan').get('rowSpan'))):
            out.setdefault(k, {})[c] = cell_text(tc, '/')
    return [[out[r][c] for c in sorted(out[r])] for r in sorted(out)]


def followed(tmp_path, body, depts, programs, fixes=()):
    """따라 고치기를 적어 모두 넣어 본 문서의 (여러 줄 표들, 한 줄 표의 첫 두 칸, 직접 볼 곳). 옮기는 사업은 programs의 new로, 나머지는 fixes로 준다."""
    src, t = write(tmp_path/'글.hwpx', [body]), plan(depts, programs, fixes)
    rows, left = follow.Follow(t, Book(src), *follow.orders(t, src)).run()
    book = Book(src)
    _, failed, _ = apply.apply(book, copy.deepcopy({**t, '고침': [*t['고침'], *rows]}), True)
    assert not failed, failed
    every = [rows_of(z) for q in book.tops(0) for z in outer_tables(q)]
    return [g for g in every if len(g) > 1], [g[0][:2] for g in every if len(g) == 1], '\n'.join(left)


def new_program(code, name, at, like='담당 확인', text_='한다.'):
    s, i = map(int, at.split('/'))
    return {'사업': code, '작업': '새 사업', '위치': at, '본문': [[f'{s}/{i-1}', f'{code} | {name} | {like}'], [at, text_]]}


def test_only_cells_side_by_side_lose_a_line(tmp_path):
    """줄 수가 우연히 같은 과제 칸과 운영 내용 칸은 그대로 둔다."""
    lst = table([['과제', '교육 활동', '운영 내용', '담당자'], [cell('1-1-1.', '책 읽는 학교'), cell('▸별빛 관찰', '▸구름 기록하기'), cell('주제를 정해 운영한다.', '학기마다 결과를 나눈다.'), cell('가', '나')], ['2-1-2.', '▸새소리 듣기', '봄에 한다.', '다']])
    body = [first('앞'), box('하늘부'), lst, title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록하기'), p('적는다.'), title('2-1-2-1', '새소리 듣기'), p('듣는다.'), box('숲부'), title('3-1-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    tables, _, left = followed(tmp_path, body, [('하늘부', '0/1-0/8'), ('숲부', '0/9-0/11')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', '숲부'), program('1-1-1-2', '구름 기록하기', '하늘부', '0/5-0/6'), program('2-1-2-1', '새소리 듣기', '하늘부', '0/7-0/8'), program('3-1-1-1', '숲길 걷기', '숲부', '0/10-0/11')])
    assert tables[0][1] == ['1-1-1./책 읽는 학교', '▸구름 기록하기', '주제를 정해 운영한다./학기마다 결과를 나눈다.', '나'] and '별빛 관찰에 딸린 것' in left


def test_a_line_put_in_a_cell_keeps_the_cells_beside_it_in_step(tmp_path):
    front = table([['방향', '사업', '부서'], ['1-1', '▸1-1-1-1. 별빛 관찰', '하늘부'], ['2-1', cell('▸2-1-1-1. 숲길 걷기', '▸2-1-1-2. 텃밭 가꾸기', '▸2-1-2-1. 물 아껴 쓰기'), cell('숲부', '숲부', '바다부')]])
    body = [first('앞'), front, box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), box('숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.'), title('2-1-1-2', '텃밭 가꾸기'), p('가꾼다.'), box('바다부'), title('2-1-2-1', '물 아껴 쓰기'), p('아낀다.'), p('부록', 2)]
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/2-0/4'), ('숲부', '0/5-0/9'), ('바다부', '0/10-0/12')],
                            [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4'), program('2-1-1-1', '숲길 걷기', '숲부', '0/6-0/7'), program('2-1-1-2', '텃밭 가꾸기', '숲부', '0/8-0/9'), program('2-1-2-1', '물 아껴 쓰기', '바다부', '0/11-0/12'), program('2-1-1-3', '나무 이름표 달기', '숲부', '')],
                            [new_program('2-1-1-3', '나무 이름표 달기', '0/9')])
    assert tables[0][2][1:] == ['▸2-1-1-1. 숲길 걷기/▸2-1-1-2. 텃밭 가꾸기/▸2-1-1-3. 나무 이름표 달기/▸2-1-2-1. 물 아껴 쓰기', '숲부/숲부/숲부/바다부']


def test_rows_with_other_work_are_left_alone(tmp_path):
    """한 줄에 사업 둘을 적은 행, 번호가 다른 비슷한 이름, 행사 일정표의 행은 지우지 않고 알린다."""
    two = '학교 텃밭 가꾸기 활동, 숲길 걷기'
    front = table([['과제', '사업', '부서'], ['1-1-1', '별빛 관찰', '하늘부'], ['2-1-1', two, '하늘부'], ['3-1-1', '물 아껴 쓰기', '숲부']])
    lst = table([['과제', '교육 활동', '담당자'], ['1-1-1', '별빛 관찰', '○○○'], ['2-1-1', two, '○○○']])
    body = [first('앞'), front, box('하늘부'), lst, title('1-1-1-1', '별빛 관찰'), p('본다.'), title('2-1-1-1', '학교 텃밭 가꾸기 활동'), p('가꾼다.'), title('2-1-1-2', '숲길 걷기'), p('걷는다.'), box('숲부'), title('3-1-1-1', '물 아껴 쓰기'), p('아낀다.'), p('부록', 2)]
    tables, _, left = followed(tmp_path, body, [('하늘부', '0/2-0/9'), ('숲부', '0/10-0/12')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/4-0/5'), program('2-1-1-1', '학교 텃밭 가꾸기 활동', '하늘부', '0/6-0/7', '숲부'), program('2-1-1-2', '숲길 걷기', '하늘부', '0/8-0/9'), program('3-1-1-1', '물 아껴 쓰기', '숲부', '0/11-0/12')])
    assert tables[0][2][1:] == [two, '하늘부'] and tables[1][2][1] == two and '숲부(으)로 옮긴 \'학교 텃밭 가꾸기 활동\'의 줄을 찾지 못했습니다' in left


def test_a_similar_name_with_another_code_is_another_program(tmp_path):
    cut = {'사업': '2-1-3-1', '작업': '지우기', '위치': '0/4-0/5'}
    front = table([['사업', '부서'], ['2-1-3-1. 학생 상담 주간 운영', '하늘부'], ['2-1-3-2. 학부모 상담 주간 운영', '하늘부'], ['3-1-1-1. 숲길 걷기', '숲부']])
    events = table([['월', '행사', '담당 부서'], ['4월', '학생 상담 주간 운영', '하늘부'], ['5월', '숲길 걷기', '숲부']])
    body = [first('앞'), front, events, box('하늘부'), title('2-1-3-1', '학생 상담 주간 운영'), p('상담한다.'), title('2-1-3-3', '또래 상담 동아리'), p('모인다.'), box('숲부'), title('3-1-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    tables, _, left = followed(tmp_path, body, [('하늘부', '0/3-0/7'), ('숲부', '0/8-0/10')], [program('2-1-3-1', '학생 상담 주간 운영', '하늘부', '0/4-0/5', 판정='합치기'), program('2-1-3-3', '또래 상담 동아리', '하늘부', '0/6-0/7'), program('3-1-1-1', '숲길 걷기', '숲부', '0/9-0/10')], [cut])
    assert [r[0] for r in tables[0][1:]] == ['2-1-3-2. 학부모 상담 주간 운영', '3-1-1-1. 숲길 걷기'] and [r[0] for r in tables[1][1:]] == ['4월', '5월'] and '[0/2#0]' in left


def test_fixes_already_written_do_not_silence_the_tool(tmp_path):
    """목록 칸의 다른 줄을 고치는 '바꾸기'가 있어도 들어온 사업을 끝에 더하고, 행 주소로 적은 이름 고침은 옆의 부서 칸을 막지 않는다."""
    front = table([['사업', '부서'], ['별빛 관찰', '하늘부'], ['단풍잎 모으기', '하늘부'], ['숲길 걷기', '숲부']])
    body = [first('앞'), front, box('하늘부'), table([['과제', '교육 활동'], ['1-1-1', '▸별빛 관찰'], ['2-1-1', '▸단풍잎 모으기']]), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('2-1-1-3', '단풍잎 모으기'), p('모은다.'),
            box('숲부'), table([['과제', '교육 활동'], ['2-1-1', cell('▸숲길 걷기', '▸텃밭 가꾸기')]]), title('2-1-1-1', '숲길 걷기'), p('걷는다.'), title('2-1-1-2', '텃밭 가꾸기'), p('가꾼다.'), p('부록', 2)]
    name = {'작업': '바꾸기', '갈래': '이름'}
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/2-0/7'), ('숲부', '0/8-0/13')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/4-0/5'), program('2-1-1-3', '단풍잎 모으기', '하늘부', '0/6-0/7', '숲부'), program('2-1-1-1', '숲길 걷기', '숲부', '0/10-0/11'), program('2-1-1-2', '텃밭 가꾸기', '숲부', '0/12-0/13')],
                            [{**name, '사업': '2-1-1-1', '위치': '0/9#0:1,1', '지금': '숲길 걷기', '바꿀': '숲길 산책'}, {**name, '사업': '2-1-1-3', '위치': '0/1#0:2', '지금': '단풍잎', '바꿀': '단풍 잎'}])
    assert tables[0][2] == ['단풍 잎 모으기', '숲부'] and tables[2][1][1] == '▸숲길 산책/▸텃밭 가꾸기/▸단풍잎 모으기'


def test_an_arriving_program_starts_its_own_group(tmp_path):
    """묶음의 마지막 사업이 나가는 자리에 다른 과제의 사업이 들어오면 새 묶음을 연다."""
    sky = table([['과제', '교육 활동'], ['1-1-1. 읽는 학교', '별빛 관찰'], ['2-1-2. 듣는 학교', '새소리 듣기'], [None, '바람 소리 모으기']], spans={(2, 0): 2})
    wood = table([['과제', '교육 활동'], ['3-1-1. 걷는 학교', '숲길 걷기'], ['3-1-2. 가꾸는 학교', '텃밭 가꾸기']])
    g = lambda code, name, dept: title(code, name, dept, 3)
    body = [first('앞'), box('하늘부'), sky, g('1-1-1', '읽는 학교', '하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), g('2-1-2', '듣는 학교', '하늘부'), title('2-1-2-1', '새소리 듣기'), p('듣는다.'), title('2-1-2-2', '바람 소리 모으기'), p('모은다.'),
            box('숲부'), wood, g('3-1-1', '걷는 학교', '숲부'), title('3-1-1-1', '숲길 걷기'), p('걷는다.'), g('3-1-2', '가꾸는 학교', '숲부'), title('3-1-2-1', '텃밭 가꾸기'), p('가꾼다.'), p('부록', 2)]
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/1-0/10'), ('숲부', '0/11-0/18')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/4-0/5', 제목묶음='0/3'), program('2-1-2-1', '새소리 듣기', '하늘부', '0/7-0/8', 제목묶음='0/6'), program('2-1-2-2', '바람 소리 모으기', '하늘부', '0/9-0/10', '숲부', 제목묶음='0/6'),
                            program('3-1-1-1', '숲길 걷기', '숲부', '0/14-0/15', 제목묶음='0/13'), program('3-1-2-1', '텃밭 가꾸기', '숲부', '0/17-0/18', '하늘부', 제목묶음='0/16')])
    assert tables[0][3] == ['3-1-2. 가꾸는 학교', '텃밭 가꾸기'] and [r[1] for r in tables[1][1:]] == ['숲길 걷기', '바람 소리 모으기']


@pytest.mark.parametrize('head, rows, want', [
    (['사업', '활동', '부서'], [['1-1-1-1. 별빛 관찰', '관측', '하늘부'], [None, '그리기', '하늘부'], ['1-1-1-2. 구름 기록하기', '전시', '하늘부'], ['2-1-1-1. 숲길 걷기', '걷기', '숲부'], ['3-1-1-1. 물 아껴 쓰기', '지도', '바다부']], ['숲부', '숲부']),          # 이름 칸이 두 행에 걸쳤다
    (['사업', '부서'], [['1-1-1-1. 별빛 관찰', '하늘부'], ['1-1-1-2. 구름 기록하기', '하늘부'], ['2-1-1-1. 숲길 걷기', '숲부, 바다부'], ['3-1-1-1. 물 아껴 쓰기', '바다부']], ['숲부'])])          # 다른 사업을 두 부서가 함께 맡았다
def test_the_department_cell_of_a_moved_program(tmp_path, head, rows, want):
    front = table([head, *rows], spans={(1, 0): 2} if rows[1][0] is None else None)
    body = [first('앞'), front, box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록하기'), p('적는다.'), box('숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.'), box('바다부'), title('3-1-1-1', '물 아껴 쓰기'), p('아낀다.'), p('부록', 2)]
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/2-0/6'), ('숲부', '0/7-0/9'), ('바다부', '0/10-0/12')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', '숲부'), program('1-1-1-2', '구름 기록하기', '하늘부', '0/5-0/6'), program('2-1-1-1', '숲길 걷기', '숲부', '0/8-0/9'), program('3-1-1-1', '물 아껴 쓰기', '바다부', '0/11-0/12')])
    assert [r[-1] for r in tables[0] if '별빛 관찰' in r[0]] == want


def test_a_new_row_leaves_the_helping_department_empty_and_uses_the_new_department_name(tmp_path):
    front = table([['사업', '주관 부서', '협조 부서'], ['1-1-1-1. 별빛 관찰', '하늘부', '숲부'], ['2-1-1-1. 숲길 걷기', '숲부', '하늘부']])
    body = [first('앞'), front, box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), box('숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    tables, _, left = followed(tmp_path, body, [('하늘부', '0/2-0/4'), ('숲부', '0/5-0/7')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4'), program('2-1-1-1', '숲길 걷기', '숲부', '0/6-0/7'), program('2-1-1-2', '나무 이름표 달기', '숲부', '')],
                               [new_program('2-1-1-2', '나무 이름표 달기', '0/7'), {'작업': '모두 바꾸기', '위치': '전체', '지금': '숲부', '바꿀': '숲생태부', '갈래': '이름'}])
    assert tables[0][3] == ['2-1-1-2. 나무 이름표 달기', '숲생태부', ''] and '협조부서 칸은 비어 있습니다' in left


def test_numbers_that_run_over_departments_stay(tmp_path):
    """여러 부서에 걸친 연번은 부서 안의 번호로 바꾸지 않고, 묶음 제목과 한 문단에 있으면 사업 제목의 번호만 고친다."""
    front = table([['연번', '사업명', '부서'], ['1', '별빛 관찰', '하늘부'], ['2', '구름 기록하기', '하늘부'], ['3', '숲길 걷기', '숲부'], ['4', '텃밭 가꾸기', '숲부']])
    pair = lambda *cells: p(raw=tbl([['1', cells[0], cells[1]]], 3)+tbl([['1', cells[2], '담당']], 1))
    body = [first('앞'), front, box('하늘부'), pair('자라는 배움', '하늘부', '별빛 관찰'), p('본다.'), title('2', '구름 기록하기'), p('적는다.'), box('숲부'), pair('걷는 배움', '숲부', '숲길 걷기'), p('걷는다.'), title('2', '텃밭 가꾸기'), p('가꾼다.'), p('부록', 2)]
    tables, heads, _ = followed(tmp_path, body, [('하늘부', '0/2-0/6'), ('숲부', '0/7-0/11')], [program('하늘부 1', '별빛 관찰', '하늘부', '0/3-0/4', '숲부', 제목묶음='0/3'), program('하늘부 2', '구름 기록하기', '하늘부', '0/5-0/6', 제목묶음='0/3'), program('숲부 1', '숲길 걷기', '숲부', '0/8-0/9', 제목묶음='0/8'), program('숲부 2', '텃밭 가꾸기', '숲부', '0/10-0/11', 제목묶음='0/8')])
    assert [r[0] for r in tables[0][1:]] == ['1', '2', '3', '4'] and {n: k for k, n in heads if n in ('별빛 관찰', '구름 기록하기', '자라는 배움')} == {'자라는 배움': '1', '별빛 관찰': '3', '구름 기록하기': '1'}


def test_a_list_split_in_two_tables_keeps_counting(tmp_path):
    part = lambda k, *names: table([['번호', '실행 방법'], *[[f'{n}.', s] for n, s in enumerate(names, k)]])
    body = [first('앞'), box('하늘부'), part(1, '별빛 관찰', '구름 기록하기'), part(3, '새소리 듣기', '바람 지도 만들기')]+[z for s in ('별빛 관찰', '구름 기록하기', '새소리 듣기', '바람 지도 만들기') for z in (title('', s), p('한다.'))]+[box('숲부'), title('', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/1-0/11'), ('숲부', '0/12-0/14')], [program(f'하늘부 {n+1}', s, '하늘부', f'0/{4+2*n}-0/{5+2*n}', '숲부' if n == 0 else '') for n, s in enumerate(('별빛 관찰', '구름 기록하기', '새소리 듣기', '바람 지도 만들기'))]+[program('숲부 1', '숲길 걷기', '숲부', '0/13-0/14')])
    assert [r[0] for z in tables[:2] for r in z[1:]] == ['1.', '2.', '3.']


def test_programs_numbered_only_in_the_tables_and_named_otherwise(tmp_path):
    """제목에는 번호가 없고 표에만 있어도 이름이 똑같으면 찾는다. 이름을 달리 적은 줄은 찾지 못했다고 알린다."""
    rows = [['1-1-1. 별빛 관찰', '하늘부'], ['1-1-2. 구름 기록하기', '하늘부'], ['1-1-3. 새소리 듣기', '하늘부'], ['2-1-1. 숲길 걷기', '숲부']]
    body = [first('앞'), table([['사업', '부서'], *rows]), box('하늘부'), table([['교육 활동', '담당자'], *[[a, '○'] for a, b in rows if b == '하늘부']]), title('', '별빛 관찰'), p('본다.'), title('', '구름 기록하기'), p('적는다.'), title('', '새소리 듣기'), p('듣는다.'), box('숲부'), title('', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [program('하늘부 1', '별빛 관찰', '하늘부', '0/4-0/5', '숲부'), program('하늘부 2', '구름 기록하기', '하늘부', '0/6-0/7'), program('하늘부 3', '새소리 듣기', '하늘부', '0/8-0/9'), program('숲부 1', '숲길 걷기', '숲부', '0/11-0/12')]
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/2-0/9'), ('숲부', '0/10-0/12')], programs)
    assert tables[0][1] == ['1-1-1. 별빛 관찰', '숲부'] and [r[0] for r in tables[1][1:]] == ['1-1-2. 구름 기록하기', '1-1-3. 새소리 듣기']
    body[1] = table([['사업', '부서'], ['1-1-1. 하늘 보기', '하늘부'], *rows[1:]])
    (tmp_path/'글.hwpx').unlink()
    _, _, left = followed(tmp_path, body, [('하늘부', '0/2-0/9'), ('숲부', '0/10-0/12')], programs)
    assert "앞쪽 총괄표에서 숲부(으)로 옮긴 '별빛 관찰'의 줄을 찾지 못했습니다" in left


def test_calling_off_every_move_empties_the_file(tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['사업', '부서'], ['1. 별빛 관찰', '하늘부'], ['2. 숲길 걷기', '숲부']]), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), box('숲부'), title('1', '숲길 걷기'), p('걷는다.')]])
    programs = [program('하늘부 1', '별빛 관찰', '하늘부', '0/3-0/4', '숲부'), program('하늘부 2', '구름 기록', '하늘부', '0/5-0/6'), program('숲부 1', '숲길 걷기', '숲부', '0/8-0/9')]
    save_json(tmp_path/'표.json', plan([('하늘부', '0/2-0/6'), ('숲부', '0/7-0/9')], programs))
    follow.main([str(tmp_path/'표.json'), str(src), str(tmp_path/'따라.json')])
    assert json.loads((tmp_path/'따라.json').read_text(encoding='utf-8'))['고침']
    programs[0]['새부서'] = ''
    save_json(tmp_path/'표.json', plan([('하늘부', '0/2-0/6'), ('숲부', '0/7-0/9')], programs))
    follow.main([str(tmp_path/'표.json'), str(src), str(tmp_path/'따라.json')])
    assert not json.loads((tmp_path/'따라.json').read_text(encoding='utf-8'))['고침'] and '비웠습니다' in capsys.readouterr().out


# ── 검사와 승인 ──
def test_duties_nobody_decided_on_stay_open():
    """검사가 스스로 적은 줄은 결정을 채우기 전까지 쓴 것이 아니다. 검사를 되풀이해도 사라지지 않는다."""
    pages = sheet.Pages(['', '도박 예방교육을 학기별 1회 이상 실시한다'])
    pages.dues, pages.items = [(2, '– 학생 도박 예방교육 실시(학생 대상 연 2회)')], [(2, '– 학생 도박 예방교육 실시(학생 대상 연 2회)')]
    t = plan([], [program('5-2-5-1', '안전한 학교', '생활부', '0/1-0/2', 과제=['5-2-5'])])
    where = {'5-2-5': (2, 2)}
    open_ = {'무엇': '횟수나 의무가 적혔는데 쓰지 않은 줄: 2쪽 – 학생 도박 예방교육 실시(학생 대상 연 2회)', '어디서': '주요업무 대조', '결정': ''}
    for rows, left in (([], 1), ([open_], 1), ([{**open_, '결정': '참고'}], 0)):
        t['살필것'] = rows
        assert len(review.unused_dues(t, pages, where, sheet.OTHER_SCHOOLS)) == left == len(review.unused_items(t, pages, where, sheet.OTHER_SCHOOLS))


def test_two_duties_on_one_line_are_told_apart(tmp_path):
    both = '아동학대 예방교육(연 4시간 이상)과 장애이해교육(연 2시간 이상)을 한다.'
    assert [(sorted(a), v) for a, _, v in review.dues_in(both)] == [(['아동학대'], '4시간'), (['장애인식'], '2시간')]
    assert [v for a, _, v in review.dues_in('교직원은 연 1회 1시간 이상 장애인식개선교육을 받는다.') if '장애인식' in a] == ['1회', '1시간']
    apart = Book(write(tmp_path/'따로.hwpx', [[first('앞'), p('아동학대 예방교육을 연 4시간 이상 한다.'), p('장애이해교육을 연 2시간 이상 한다.')]]))
    assert review.vanished_duties({1: [(both, both)]}, [(1, {'작업': '지우기'})], apart) == ([], [])
    left = Book(write(tmp_path/'하나.hwpx', [[first('앞'), p('아동학대 예방교육을 연 4시간 이상 한다.')]]))
    cut = {'작업': '바꾸기', '바꿀': '아동학대 예방교육을 연 4시간 이상 한다.'}
    assert '2시간' in review.vanished_duties({1: [(both, both)]}, [(1, cut)], left)[0][0]
    there = {q: (0, i) for i, q in enumerate(apart.tops(0))}
    for why, blocked in (({'왜': '장애이해교육 2시간은 다른 표에 그대로 있다'}, True), ({'남는자리': '0/1'}, True), ({'왜': '2시간은 이제 의무가 아니다'}, False)):          # 있다고 적기만 한 것은 믿지 않는다
        assert bool(review.vanished_duties({1: [(both, both)]}, [(1, {**cut, **why})], left, None, {q: (0, i) for i, q in enumerate(left.tops(0))})[0]) == blocked, why
    for hours, blocked in ((3, True), (4, False)):          # 0/1에는 4시간이 있다. 도구가 다른 말로 읽은 자리라도 그 수가 정말 있으면 지나간다
        assert bool(review.vanished_duties({1: [(f'장애이해교육을 연 {hours}시간 이상 한다.',)*2]}, [(1, {'작업': '지우기', '남는자리': '0/1'})], apart, None, there)[0]) == blocked
    grid = Book(write(tmp_path/'표.hwpx', [[first('앞'), table([['구분', '내용'], ['자치', '학급회의 월 1회, 대의원회 월 2회']])]]))
    new = {'작업': '넣기', '갈래': '횟수', '바꿀': '학급회의를 월 2회, 대의원회를 월 2회 연다.'}
    assert len(said := review.other_counts([(1, new)], grid)) == 1 and '학급회의' in said[0] and "'대의원회" not in said[0]


def test_words_that_only_modify_are_not_topics():
    assert sheet.subjects_of('깊이 있는 학습을 위한 수업·평가 혁신') == [] == sheet.subjects_of('중단 없는 교육 기회 제공') and '독도' in sheet.subjects_of('평화·통일, 독도교육 확대')


@pytest.mark.parametrize('said, same', [('네', True), ('네, 옮겨 주세요', False), ('네, 승인합니다', True), ('좋습니다', True), ('연구부로 옮긴다.', True), ('추천대로', True), ('네, 하지만 2학기에', False), ('나중에 정함', False), ('옮기지 않는다', False)])
def test_answers_that_follow_the_advice(said, same):
    assert sheet.follows({'추천': '연구부로 옮긴다', '답': said}) is same


def test_decisions_that_contradict_what_is_written_are_told():
    """다르게 정하셨거나 미루셨는데 추천에 맞춘 고침이 남은 것, 추천대로 정하셔도 적어 둔 고침이 없는 것"""
    t = plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')], [program('1-1-1-1', '별빛 관찰하기', '하늘부', '0/2-0/3', '숲부'), program('1-1-1-2', '구름 기록하기', '하늘부', '0/4-0/5'), program('2-1-1-1', '숲길 걷기', '숲부', '0/7-0/8')], (),
             [{'물음': '별빛 관찰하기를 숲부로 옮길까요?', '추천': '옮긴다', '답': '나중에 정함'}, {'물음': '구름 기록하기를 숲부로 옮길까요?', '추천': '옮긴다', '답': '추천대로'}])
    assert '하늘부 → 숲부' in sheet.against(t)[0] and len(sheet.against(t)) == 1 and '정할것 2(1-1-1-2)' in sheet.unwritten(t)[0]
    t['정할것'][0]['답'], t['사업'][1]['새부서'], t['사업'][1]['확인'] = '네', '숲부', '승인'
    assert not sheet.against(t) and not sheet.unwritten(t)


def test_rows_to_ask_again_are_not_swept_up_by_the_next_approval(tmp_path):
    t = plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3')], [{'작업': '바꾸기', '위치': '0/3', '지금': '가', '바꿀': '나', '확인': ''}, {'작업': '바꾸기', '위치': '0/3', '지금': '다', '바꿀': '라', '확인': ''}])
    t[sheet.UNSEEN] = ['고침2']
    sheet.accept(t, '전부', '')
    assert [r['확인'] for r in t['고침']] == ['승인', ''] and t[sheet.UNSEEN] == ['고침2']
    sheet.accept(t, '고침2', '')
    assert t['고침'][1]['확인'] == '승인'


def test_questions_are_numbered_as_she_sees_them():
    t = plan([], [], (), [{'물음': '몇 회 할까요?', '부서': '숲부'}, {'물음': '새 사업을 넣을까요?'}, {'물음': '업무분장이 정해졌나요?'}])
    sheet.renumber(t)
    assert [(n, q['물음'][:4]) for n, q in sheet.in_turn(t)] == [(1, '업무분장'), (2, '새 사업'), (3, '몇 회 ')] and t['끝순번']['정할것'] == 3
    t[sheet.UNSEEN] = []
    t['정할것'].append({'물음': '업무분장을 다시 볼까요?', '추천': '', '부서': '', '답': ''})
    sheet.renumber(t)
    assert t['정할것'][2]['순번'] == 1 and dict(sheet.numbered(t, '정할것'))[4]['물음'].endswith('볼까요?')          # 엑셀을 드린 뒤에는 말씀하신 번호가 달라지지 않는다


def test_the_verdict_goes_on_the_program_that_disappears():
    t = plan([], [program('1', '별빛 관찰', '하늘부', '0/1-0/2', 판정='합치기'), program('2', '구름 기록', '하늘부', '0/3-0/4')])
    said = ' '.join(sheet.misjudged(t, {'1': '하늘부'}))
    assert '판정이' in said and ': 2.' in said and '글이 남는 사업: 1.' in said
    t['사업'][0]['판정'], t['사업'][1]['판정'] = '고치기', '합치기'
    assert not sheet.misjudged(t, {'1': '하늘부'})


def test_memos_name_the_right_day_without_an_address(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['행사', '날'], ['졸업식 예행연습', '졸업식 예행연습 12. 30.(목)'], ['졸업식', '졸업식 12. 31.(금)']])]]))
    assert proof.scheduled(book, 2027, lambda day: False) == {'졸업식': ['12. 31.(금)']}


def test_hours_and_dates_in_a_grid_are_not_months(tmp_path):
    off = lambda day: day.month in (1, 2)
    rows = [['월', '9', '10', '11', '12', '1', '2'], ['주제', '가', '나', '다', '라', '마', '바']]
    clock = [['시각', '9', '10', '11', '12', '1', '2'], ['일', '가', '나', '다', '라', '마', '바']]
    days = [['11', '12', '1', '2', '3'], ['월', '주', '날', '날', '날']]
    found = [proof.idle_months(Book(write(tmp_path/f'{n}.hwpx', [[first('앞'), table(z)]])), 2027, off)[1] for n, z in enumerate((rows, clock, days))]
    assert [len(f) > 0 for f in found] == [True, False, False]


def test_a_second_look_at_part_of_the_plan_keeps_the_rest(tmp_path, capsys):
    """문서 전체를 본 뒤 부서 범위만 다시 돌려도 앞장에서 찾은 것은 남는다."""
    src = write(tmp_path/'글.hwpx', [[first('2027학년도 앞'), p('조회 4. 6.(월)'), p('회의 5. 13.(수)')]])
    for more in ((), ('--range', '0/2-0/2')):
        proof.main([str(src), '--year', '2027', '--add', str(tmp_path/'날짜.json'), *more])
    assert [r['위치'] for r in json.loads((tmp_path/'날짜.json').read_text(encoding='utf-8'))['고침']] == ['0/1', '0/2'] and '그대로 두었습니다' in capsys.readouterr().out


# ── 사업 목록과 업무분장표 ──
def lay(tmp_path, *body, name='글'):
    return Book(write(tmp_path/f'{name}.hwpx', [[first('앞'), *body]]))


@pytest.mark.parametrize('said, name, dept', [('학생 참여형 수업 (교육연구부)', '학생 참여형 수업', '교육연구부'), ('학생건강체력평가제(PAPS)', '학생건강체력평가제(PAPS)', ''), ('맞춤형교실 운영(돌봄)', '맞춤형교실 운영(돌봄)', ''), ('독서 교육 [문예체부]', '독서 교육', '문예체부')])
def test_a_department_in_round_brackets(said, name, dept):
    assert outline.parts_of(said)[1:] == (name, dept)


def test_names_and_details_in_turn_in_one_cell(tmp_path):
    """번호로 시작하는 줄은 앞줄에 이어지지 않는다. 표의 제목 행은 사업 이름이 아니고, 짧아도 줄에 적힌 이름은 이름이다."""
    assert outline.whole_lines(['1-1-1. 별빛 관찰', '- 달마다 한 번', '1-1-2. 구름 기록', '- 날마다 적기', '이어진 글']) == ['1-1-1. 별빛 관찰', '- 달마다 한 번', '1-1-2. 구름 기록', '- 날마다 적기 이어진 글']
    rows = [['세부 추진 계획', '담당'], ['별빛 관찰', '가'], ['구름 기록', '나'], ['숲길 걷기', '다'], ['교육복지사업', '라']]
    book = lay(tmp_path, table(rows), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), title('3', '숲길 걷기'), p('걷는다.'))
    t = plan([('하늘부', '0/2-0/8')], [program('1', '별빛 관찰', '하늘부', '0/3-0/4'), program('2', '구름 기록', '하늘부', '0/5-0/6'), program('3', '숲길 걷기', '하늘부', '0/7-0/8')])
    assert outline.unlisted(book, t) == ['[0/1] 교육복지사업']


def test_a_program_without_a_body_and_a_department_without_titles(tmp_path):
    book = lay(tmp_path, box('하늘부'), title('1', '별빛 관찰'), p('본다.'), box('MEMO'), box('행정실'), p('시설을 돌본다.'), p('예산을 쓴다.'))
    t = plan([('하늘부', '0/1-0/4'), ('행정실', '0/5-0/7')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', 'MEMO', '하늘부', '0/4')])
    assert outline.hollow(book, t) == ['2 MEMO [0/4]'] and outline.untitled(book, t) == ['행정실: 0/6:행정실 운영']


def test_columns_are_shown_where_merged_cells_shift_them(tmp_path):
    book = lay(tmp_path, table([['과제', '사업', '부서'], [None, '구름 기록', '숲부']], spans={(0, 0): 2}))
    assert readable(0, 1, book.tops(0)[1], True)[1] == '[0/1#0:1] ⟨1열⟩구름 기록 | 숲부' and readable(0, 1, book.tops(0)[1])[1] == '[0/1#0:1] 구름 기록 | 숲부'


@pytest.mark.parametrize('rows', [
    [['시기', '연수 이름', '담당 부서'], ['4월', '숲길 걷기 연수', '하늘부'], ['5월', '별빛 관찰 연수', '하늘부']],          # 부서가 일의 오른쪽에 있다
    [['내용', '부서', '내용', '부서'], ['별빛 관찰 연수', '하늘부', '숲길 걷기 연수', '하늘부'], ['별빛 관찰 안내', '하늘부', '숲길 걷기 안내', '하늘부']],          # 두 단으로 나란하다
    [['부서', '업무'], ['하늘부', '숲길 걷기 연수, 별빛 관찰 연수, 별빛 관찰 안내'], ['숲부', '구름 기록']]])
def test_the_department_may_stand_on_either_side(tmp_path, rows):
    book = lay(tmp_path, table(rows), title('1', '별빛 관찰'), p('본다.'), title('2', '숲길 걷기'), p('걷는다.'))
    t = plan([], [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '숲길 걷기', '숲부', '0/4-0/5')])
    _, other, _ = duties.compare(book, t, '0/1')
    assert list(other) == ['하늘부'] and all('숲길 걷기' in s for s in other['하늘부'])


@pytest.mark.parametrize('kind', ['hwpx', 'xlsx'])
def test_a_duty_chart_in_its_own_file(tmp_path, kind, capsys):
    from openpyxl import Workbook
    rows = [['연번', '업무', '담당 부서'], ['1', '숲길 걷기 운영', '하늘부'], ['2', '별빛 관찰 운영', '하늘부']]
    if kind == 'hwpx':
        write(tmp_path/'분장.hwpx', [[first('업무분장'), table(rows)]])
    else:
        wb = Workbook()
        for row in [['2027 업무분장(안)'], *rows]:
            wb.active.append(row)
        wb.save(tmp_path/'분장.xlsx')
    book = lay(tmp_path, title('1', '별빛 관찰'), p('본다.'), title('2', '숲길 걷기'), p('걷는다.'))
    t = plan([], [program('1', '별빛 관찰', '하늘부', '0/1-0/2'), program('2', '숲길 걷기', '숲부', '0/3-0/4')])
    said = duties.rows(book, t, str(tmp_path/f'분장.{kind}'))
    assert len(said) == 1 and '하늘부의 일인데 다른 부서의 사업인 것 1개: 숲길 걷기 운영' in said[0]


# ── 고침 넣기 ──
def put(tmp_path, body, *fixes, programs=(), depts=()):
    book = Book(write(tmp_path/f'넣기{len(list(tmp_path.iterdir()))}.hwpx', [body]))
    log, failed, _ = apply.apply(book, plan(depts, list(programs), fixes), True)
    return book, [w for _, w in failed]


def test_a_replacement_may_carry_new_lines(tmp_path):
    """바꿀 말이 문단 끝까지면 나머지 줄은 바로 아래에 같은 모양으로 들어간다. 뒤에 글이 더 있으면 멈추고 방법을 알린다."""
    body = [first('앞'), p('1) 별을 본다.', 1), p('2) 구름을 본다.'), table([[cell('가. 봄', '나. 가을'), '끝']])]
    book, failed = put(tmp_path, body, {'작업': '바꾸기', '위치': '0/1', '지금': '별을 본다.', '바꿀': '별을 본다.\n- 달마다 한 번'}, {'작업': '바꾸기', '위치': '0/3#0:0,0', '지금': '가. 봄', '바꿀': '가. 봄\n- 3월'})
    assert not failed and [text(q) for q in book.tops(0)][1:4] == ['1) 별을 본다.', '- 달마다 한 번', '2) 구름을 본다.'] and cell_text(cells_of(outer_tables(book.tops(0)[4])[0])[0, 0]) == '가. 봄 / - 3월 / 나. 가을'
    _, failed = put(tmp_path, body, {'작업': '바꾸기', '위치': '0/1', '지금': '별', '바꿀': '별\n달'})
    assert "뒤에 글이 더 있어" in failed[0]


def test_a_bar_in_a_plain_title_is_not_printed(tmp_path):
    """이름과 부서의 크기가 다른 글 제목은 토막마다 제 크기를 따르고, 크기가 하나뿐이면 알린다."""
    two = p('이슬 줍기', 1).replace('</hp:run>', '</hp:run><hp:run charPrIDRef="0"><hp:t> (하늘부)</hp:t></hp:run>', 1)
    body = [first('앞'), two, p('줍는다.')]
    new = {'사업': '2', '작업': '새 사업', '위치': '0/2', '본문': [['0/1', '별빛 관찰 | (숲부)'], ['0/2', '본다.']]}
    book, failed = put(tmp_path, body, new, programs=[program('1', '이슬 줍기', '하늘부', '0/1-0/2'), program('2', '별빛 관찰', '하늘부', '')])
    high = {c.get('id'): c.get('height') for c in book.head.iter() if c.tag.endswith('}charPr')}
    sizes = {high[r.get('charPrIDRef')]: ''.join(''.join(z.itertext()) for z in book.tops(0)[3].findall(P+'run') if high[z.get('charPrIDRef')] == high[r.get('charPrIDRef')]).strip() for r in book.tops(0)[3].findall(P+'run')}
    assert not failed and sizes == {'1400': '별빛 관찰', '1100': '(숲부)'}
    _, failed = put(tmp_path, body, {**new, '본문': [['0/2', '별빛 관찰 | 숲부']]}, programs=[program('1', '이슬 줍기', '하늘부', '0/1-0/2'), program('2', '별빛 관찰', '하늘부', '')])
    assert "'|'가 그대로 찍힙니다" in failed[0]


def test_a_full_table_gives_up_spare_height_for_a_new_row(tmp_path):
    """쪽에 꼭 맞춘 표에 줄을 넣으면 글보다 넉넉하던 행을 낮춰 원래 높이에 둔다. 넉넉하지 않은 표와 자리가 남은 표는 그대로다."""
    def full(height, after):
        body = [first('앞'), table([['과제', '사업'], *[[f'{n}', f'사업 {n}'] for n in range(9)]], height=height), p('끝', 2)]
        book = Book(write(tmp_path/f'{height}_{after}.hwpx', [body]))
        root = book.sections[0]
        tbl_ = outer_tables(book.tops(0)[1])[0]
        ET.SubElement(tbl_, P+'pos', treatAsChar='0', vertRelTo='PARA', vertOffset='0')
        laid(book, (0, 1, 2))
        page = placed(root)[0]
        for q in range(12):          # 배치가 계산된 문서로 보이게 본문을 붙인다
            root.append(ET.fromstring(ET.tostring(book.tops(0)[0])))
            root[-1].find(P+'linesegarray/'+P+'lineseg').set('vertpos', str(3000+1000*q))
        for tc in tbl_.iter(P+'tc'):
            tc.find('.//'+P+'lineseg').set('vertsize', '1000')
        tbl_.find(P+'sz').set('height', str(page-after))
        rows = tbl_.findall(P+'tr')
        for tc in tbl_.iter(P+'tc'):
            tc.find(P+'cellSz').set('height', str((page-after)//len(rows)))
        t = plan([], [program('1', '끝', '하늘부', '0/2')], [{'작업': '행 넣기', '위치': '0/1#0:3', '바꿀': '새 | 줄'}])
        _, failed, _ = apply.apply(book, t, True)
        assert not failed
        return page, int(outer_tables(book.tops(0)[1])[0].find(P+'sz').get('height'))

    page, high = full(5000, 100)
    assert high <= page
    page, high = full(5000, 20000)
    assert high > page-20000


def test_old_task_names_follow_the_programs_beneath_them(tmp_path):
    """번호의 뜻이 바뀐 과제는 그 제목과 줄에 딸린 사업에 이은 과제로 고친다. 사업이 두 과제로 갈렸으면 갈린 모양을 알리고 고치지 않는다."""
    book = lay(tmp_path, table([['과제', '사업', '부서'], ['1-1-2. 옛 하늘 배움', '1-1-2-1. 별빛 관찰', '하늘부'], ['1-2-1. 옛 땅 배움', cell('▸1-2-1-1. 숲길 걷기', '▸1-2-1-2. 텃밭 가꾸기'), '숲부']]),
               box('하늘부'), title('1-1-2', '옛 하늘 배움', '하늘부', 3), title('1-1-2-1', '별빛 관찰'), p('본다.'), box('숲부'), title('1-2-1-1', '숲길 걷기'), p('걷는다.'), title('1-2-1-2', '텃밭 가꾸기'), p('가꾼다.'))
    t = plan([('하늘부', '0/2-0/5'), ('숲부', '0/6-0/10')], [program('1-1-2-1', '별빛 관찰', '하늘부', '0/4-0/5', 과제=['1-1-3'], 제목묶음='0/3'), program('1-2-1-1', '숲길 걷기', '숲부', '0/7-0/8', 과제=['1-2-1']), program('1-2-1-2', '텃밭 가꾸기', '숲부', '0/9-0/10', 과제=['1-2-2'])])
    tasks = {'1-1-2': '전혀 다른 과제', '1-1-3': '우주를 살피는 탐구', '1-2-1': '걷는 생활', '1-2-2': '가꾸는 생활'}
    rows = [{'번호': '1-1-2', '이름': '옛 하늘 배움', '자리': ['0/3#0:0,1', '0/1#0:1,0'], '같은과제': False}, {'번호': '1-2-1', '이름': '옛 땅 배움', '자리': ['0/1#0:2,0'], '같은과제': False}]
    made, left = sheet.by_programs(t, book, rows, tasks, sheet.Pages(['']))
    assert [(r['위치'], r['지금'], r['바꿀']) for r in made] == [('0/3#0:0,1', '옛 하늘 배움', '우주를 살피는 탐구'), ('0/3#0:0,0', '1-1-2', '1-1-3'), ('0/1#0:1,0', '1-1-2. 옛 하늘 배움', '1-1-3. 우주를 살피는 탐구')]
    assert left == {('1-2-1', '옛 땅 배움'): [('0/1#0:2,0', {'1-2-1': ['1-2-1-1'], '1-2-2': ['1-2-1-2']})]} and sheet.plain_name('다양한 공교육으로 미래역량을 키우겠습니다') == '다양한 공교육으로 미래역량 키우기'


def test_only_real_mismatches_stop_the_plan(tmp_path):
    """옮기기를 제외하시고 대신 '숲부와 함께'라고 적거나, 문장의 틀만 같은 고침은 짝이 아니다. 진짜 짝도 번호로 한 번 더 말씀하시면 그대로 간다."""
    depts = [('하늘부', '0/1-0/4'), ('숲부', '0/5-0/7')]
    talk = program('1', '상담 운영', '하늘부', '0/2-0/4', '숲부', 확인='제외')
    t = plan(depts, [talk, program('2', '과학 체험', '숲부', '0/6-0/7')], [{'사업': '1', '작업': '넣기', '위치': '0/4', '바꿀': '숲부와 함께 운영한다.'},
             {'사업': '1', '작업': '지우기', '위치': '0/3', '지금': '학부모 상담주간을 학기마다 한 주씩 운영한다.'}, {'사업': '2', '작업': '넣기', '위치': '0/7', '바꿀': '과학 체험주간을 학기마다 한 주씩 운영한다.', '확인': '제외'}])
    assert not sheet.blocking(t) and len(sheet.after_refusal(t)) == 1
    t['고침'][2] = {**t['고침'][2], '바꿀': '학부모 상담주간을 학기마다 한 주씩 연다.'}
    assert len(sheet.blocking(t)) == 1 and '문서에서 사라집니다' in sheet.blocking(t)[0]
    sheet.accept(t, '전부', '')
    assert sheet.blocking(t)
    sheet.insist(t, '고침2')
    assert not sheet.blocking(t) and t['고침'][1]['확인'] == '승인'


# ── 한글로 맞춘 뒤의 알림 ──
def test_a_page_that_stood_alone_before_is_not_new(tmp_path):
    """한글이 줄을 다시 계산하면 원본에서 혼자 있던 쪽이 앞 쪽에 붙기도 한다. 저장된 배치에 있던 쪽이면 새로 생긴 쪽이 아니다."""
    body = [first('앞'), p('긴 글'), p('〈부록 생략〉'), p(), p('이어지는 글이 마흔 자를 넘도록 길게 적힌 쪽이다. 하늘과 구름과 숲과 바다를 살피고 날마다 적는다.'), p('끝'), p('끝')]
    laid(Book(write(tmp_path/'글.hwpx', [body])), (0, 2, 4)).save(tmp_path/'원본.hwpx')
    assert hwp.thin_pages(tmp_path/'원본.hwpx') == {'앞긴글', '〈부록생략〉'}
    laid(Book(write(tmp_path/'글2.hwpx', [body])), range(7)).save(tmp_path/'미계산.hwpx')
    assert hwp.thin_pages(tmp_path/'미계산.hwpx') == set()


def test_the_fixes_that_made_a_program_longer_are_named():
    """제 쪽을 넘친 사업에는 글을 늘린 고침의 번호를, 많이 늘린 것부터 알린다."""
    record = {'사업': [{'번호': '1', '이름': '별빛 관찰', '처음범위': '0/4-0/9', '제목묶음': '0/2'}], '표지': [{'번호': '하늘부 표지', '이름': '', '처음범위': '0/1-0/1'}],
              '고침': [{'순번': n, **r} for n, r in enumerate([{'작업': '넣기', '위치': '0/5', '바꿀': '별을 본다.'}, {'작업': '바꾸기', '위치': '0/2', '지금': '관찰', '바꿀': '관찰과 탐구와 기록과 발표와 나눔'},
                     {'작업': '바꾸기', '위치': '0/6', '지금': '월요일', '바꿀': '화요일'}, {'작업': '행 넣기', '위치': '0/1#0:2', '바꿀': '1 | 새 사업'}, {'작업': '모두 바꾸기', '위치': '전체', '지금': '꿈', '바꿀': '꿈길', '곳': ['0/4', '0/7', '0/30']},
                     {'작업': '옮기기', '위치': '0/20', '사업': '1', '지금': '여기로 옮겨 온 긴 문장이다. 하늘을 본다.'}, {'작업': '지우기', '위치': '0/8', '지금': '지운 글'}], 1)]}
    assert hwp.lengthened(record, '1') == [6, 2, 1, 5] and hwp.lengthened(record, '하늘부 표지') == [4] and hwp.lengthened(record, '없는 사업') == []


def test_a_line_put_among_hand_typed_numbers_tells_what_follows(tmp_path):
    """글로 적은 번호 가운데에 줄을 넣으면 뒤의 번호를 무엇으로 고칠지 알린다. 원본부터 건너뛰던 곳과 한 줄에 여럿을 적은 곳은 알리지 않는다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('1) 별을 본다.'), p('2) 구름을 본다.'), p('3) 적는다.'), p('5) 모은다.'), p('가. 봄   나. 여름'), p('다. 가을')]]))
    was, origin = review.uneven(book), {q: (0, i) for i, q in enumerate(book.tops(0))}
    assert was == {('3) 적는다.', '5) 모은다.')}
    t = plan([('하늘부', '0/1-0/8')], [program('1', '별빛 관찰', '하늘부', '0/2-0/8')], [{'사업': '1', '작업': '넣기', '위치': '0/4', '바꿀': '3) 바람을 잰다.'}, {'사업': '1', '작업': '바꾸기', '위치': '0/7', '지금': '여름', '바꿀': '한여름'}])
    apply.apply(book, t, True)
    said = review.renumbered(book, was, origin)
    assert len(said) == 1 and '3) → 4)' in said[0] and '[0/5]' in said[0] and '5)' not in said[0].split('이으세요.')[1]


def test_numbers_that_were_wrong_from_the_start_are_told(tmp_path):
    """원본부터 번호가 되풀이되거나 건너뛰던 곳은 계산으로 찾아 알린다. 큰 제목 아래에서 다시 시작한 번호는 맞는 것이다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('가. 목적'), p('1) 본다.'), p('나. 방침'), p('1) 적는다.'), p('2) 모은다.'), p('2) 나눈다.'), table([['① 봄', '① 여름'], ['② 가을', '③ 겨울']])]]))
    assert proof.misnumbered(book) == [('0/6', '2) 모은다.', '2) 나눈다.')] and proof.misnumbered(book, '0/1-0/5') == []


def test_one_department_with_the_same_program_twice_is_told(tmp_path):
    """같은 부서에도 같은 사업이 두 벌 있을 수 있다. 위원 이름을 늘어놓은 줄이 같은 것은 겹침이 아니다."""
    same = [f'{w} 하늘과 구름을 살피며 날마다 {n}가지씩 적고 나눈다.' for n, w in enumerate(('봄에는', '여름에는', '가을에는', '겨울에는'), 1)]
    names = [p('김하늘, 이구름, 박바람, 최별빛'), p('김하늘, 이구름, 박바람, 정노을'), p('김하늘, 이구름, 박바람, 강나무'), p('김하늘, 이구름, 박바람, 조바다')]
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), title('1', '하늘 살피기'), *map(p, same), title('2', '구름 살피기'), *map(p, same), title('3', '위원회'), *names, title('4', '협의회'), *names]]))
    rows = [program('1', '하늘 살피기', '하늘부', '0/1-0/5'), program('2', '구름 살피기', '하늘부', '0/6-0/10'), program('3', '위원회', '하늘부', '0/11-0/15'), program('4', '협의회', '숲부', '0/16-0/20')]
    found = review.echoes(book, rows)
    assert list(found) == [('1', '2')] and len(found['1', '2']) == 4 and '두 벌인지' in review.told_echoes(found, {x['번호']: x['부서'] for x in rows})[0]


def test_a_note_that_points_at_the_plan_of_the_office_needs_a_page():
    rows = [(1, {'작업': '메모', '왜': '사업 이름은 부서가 정한다.', '바꿀': '올해 주요업무에는 새 이름으로 적혀 있습니다.'}), (2, {'작업': '메모', '왜': '', '바꿀': '올해 주요업무 62쪽에 새 이름으로 적혀 있습니다.'}),
            (3, {'작업': '메모', '왜': '금액은 주요업무에 나오지 않는다.', '바꿀': '금액을 적어 주세요.'}), (4, {'작업': '참고', '왜': '주요업무에 나온다.', '바꿀': '알림', '쪽': '12'})]
    assert len(review.unpaged(rows)) == 1 and '고침 1.' in review.unpaged(rows)[0]


def test_last_year_left_in_a_sentence_fixed_by_the_new_plan(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('2031학년도 계획'), p('2031학년도 하늘 살피기'), p('2030학년도 결과')]]))
    rows = [(1, {'작업': '바꾸기', '쪽': '3', '바꿀': '2030학년도부터 학기마다 연다.'}), (2, {'작업': '바꾸기', '쪽': '', '바꿀': '2030학년도 결과'}), (3, {'작업': '넣기', '쪽': '4', '바꿀': '2031학년도에 연다.'})]
    assert '1(2030학년도)' in review.old_years(rows, book)[0] and '2(' not in review.old_years(rows, book)[0] and '3(' not in review.old_years(rows, book)[0]


def test_only_code_cells_that_still_need_a_hand_are_told(tmp_path):
    """이미 올해 번호인 칸, 다른 고침이 맞춘 줄, 묶음 제목, 학급을 적은 시간표는 '직접 적으세요'에 올리지 않는다."""
    front = table([['사업', '과제'], ['별빛 관찰', '1-1-1'], ['구름 기록', '9-9-9'], ['숲길 걷기', '1-1-3']])
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), front, table([['1교시', '1-1 1-2'], ['2교시', '2-1 2-2']]), box('하늘부'), title('1-1-9', '옛 묶음', char=3), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), title('3', '숲길 걷기'), p('걷는다.')]]))
    t = plan([('하늘부', '0/3-0/10')], [program('1', '별빛 관찰', '하늘부', '0/5-0/6', 과제=['1-1-2', '1-1-1'], 제목묶음='0/4'), program('2', '구름 기록', '하늘부', '0/7-0/8'), program('3', '숲길 걷기', '하늘부', '0/9-0/10', 과제=['1-1-2'])],
             [{'사업': '', '작업': '칸', '위치': '0/1#0:2,1', '지금': '9-9-9', '바꿀': '1-1-2'}])
    new, left, passed = sheet.code_cells(t, book)
    assert [(r['위치'], r['바꿀']) for r in new] == [('0/1#0:3,1', '1-1-2')] and not left and not passed


def test_copied_programs_have_their_own_sheet(tmp_path):
    """앞장에만 있던 특색사업을 부서 계획에 싣는 것은 사업 목록에 없어 다른 시트에서 보이지 않는다. 과제 번호만 맞춘 고침은 앞쪽 표 시트로 간다."""
    from openpyxl import load_workbook
    t = plan([('하늘부', '0/2-0/5')], [program('1', '별빛 관찰', '하늘부', '0/3-0/5')], [{'사업': '1', '작업': '베끼기', '위치': '0/1-0/1', '뒤에': '0/5', '지금': '무지개 특색사업', '왜': '앞장에만 있다'},
             {'사업': '1', '작업': '칸', '위치': '0/0#0:0,0', '지금': '1-1-1', '바꿀': '1-1-2', '판정파일': sheet.CODES}])
    wb = load_workbook(sheet.workbook(t, tmp_path/'표.xlsx', {}))
    assert [c.value for c in wb['2-4 앞장에서 실을 사업'][2]][:3] == [1, '무지개 특색사업', '하늘부'] and wb['5 앞쪽 표와 날짜'].max_row == 2 and wb['3 고칠 문장'].max_row == 2


def test_optional_wording_alone_does_not_change_a_program():
    """교육청이 권장하는 새 과제나 방법은 본문을 두고 메모로 묻는다. 다른 까닭으로 고치는 사업에 끼워 넣지도 않는다."""
    old = [program(str(n), f'사업 {n}', '하늘부', f'0/{n}-0/{n}') for n in range(1, 7)]
    fixes = [{'사업': str(n), '작업': '넣기', '위치': f'0/{n}', '바꿀': '새 문장', '갈래': '새 과제', '쪽': '3'} for n in range(1, 5)]
    t = plan([('하늘부', '0/1-0/6')], old, [*fixes, {'사업': '4', '작업': '바꾸기', '위치': '0/4', '지금': 'ㄱ', '바꿀': 'ㄴ', '갈래': '횟수', '중요': '꼭'}, {'사업': '5', '작업': '넣기', '위치': '0/5', '바꿀': '글', '갈래': '학교', '왜': '협의록: 안내가 부족하다고 함'},
                                           {'사업': '6', '작업': '넣기', '위치': '0/6', '바꿀': '글', '갈래': '학교', '왜': '협의록: 안내가 부족해 두 번 하기로 함'}])
    said = ' '.join(sheet.too_much(t))
    assert '사업 4개' in said and '의견으로 보이는 고침: 6.' in said


def test_a_code_that_now_comes_twice_in_a_row_is_told(tmp_path):
    """과제 번호를 올해 것으로 바꾸면 두 줄이 같은 과제가 되기도 한다. 원래부터 같은 번호가 잇달아 있던 열은 알리지 않는다."""
    rows = [['1-1-1', '1-1-1'], ['1-1-2', '1-1-1'], ['1-1-3', '1-1-2'], ['1-1-4', '1-1-3']]
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table(rows)]]))
    was, origin = review.code_order(book), {q: (0, i) for i, q in enumerate(book.tops(0))}
    apply.apply(book, plan([], [], [{'작업': '칸', '위치': '0/1#0:1,0', '바꿀': '1-1-1'}, {'작업': '칸', '위치': '0/1#0:3,0', '바꿀': '1-1-2'}]), True)
    said = review.out_of_order(was, review.code_order(book), origin)
    assert len(said) == 2 and '1-1-3 다음에 1-1-2' in said[0] and '1-1-1 다음에 1-1-1' in said[1]


# ── 아홉 번째 검토: 안내서를 따라 해 보고 나온 것 ──
@pytest.mark.parametrize('who, want', [('하늘부장', '숲부장'), ('하늘부', '숲부'), ('하늘부 부장', '숲부 부장'), ('상담교사', '상담교사')])
def test_a_moved_title_names_the_new_department(tmp_path, who, want):
    """부서 표지가 있는 계획서에서 옮긴 사업의 제목에 옛 부서장이 남으면, 받는 부서가 제 일인지 헷갈린다. 사업 이름에 든 부서 이름은 두고, 옮기지 않은 사업은 건드리지 않는다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '하늘부 살림', who), p('하늘부가 본다.'), title('2', '구름 기록', '하늘부장'), p('적는다.'), box('숲부'), title('3', '숲길 걷기', '숲부장'), p('걷는다.')]]))
    apply.apply(book, plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')], [program('1', '하늘부 살림', '하늘부', '0/2-0/3', '숲부'), program('2', '구름 기록', '하늘부', '0/4-0/5'), program('3', '숲길 걷기', '숲부', '0/7-0/8')]), True)
    whole = [' '.join(cell_text(tc, ' ').strip() for tc in q.iter(P+'tc')) or text(q) for q in book.tops(0)]
    assert f'1 하늘부 살림 {want}' in whole and '2 구름 기록 하늘부장' in whole and '하늘부가 본다.' in whole


def test_a_new_list_row_takes_the_one_name_the_others_share(tmp_path):
    """새 부서의 목록에 넣는 줄은, 그 부서의 다른 줄에 모두 같은 부서장이 적혀 있으면 그 말을 쓴다. 사람 이름이면 비운다."""
    def listing(rows):
        return table([['사업', '담당'], *rows])

    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), listing([['1. 별빛 관찰', '하늘부장'], ['2. 구름 기록', '하늘부장']]), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'),
                                          box('숲부'), listing([['3. 숲길 걷기', '숲부장'], ['4. 나무 심기', '숲부장']]), title('3', '숲길 걷기'), p('걷는다.'), title('4', '나무 심기'), p('심는다.')]]))
    t = plan([('하늘부', '0/1-0/6'), ('숲부', '0/7-0/12')], [program('1', '별빛 관찰', '하늘부', '0/3-0/4', '숲부'), program('2', '구름 기록', '하늘부', '0/5-0/6'), program('3', '숲길 걷기', '숲부', '0/9-0/10'), program('4', '나무 심기', '숲부', '0/11-0/12')])
    made = [r for r in follow.Follow(t, book, *follow.orders(t, book.path)).run()[0] if r['작업'] == '행 넣기']
    assert made and made[0]['바꿀'].endswith('| 숲부장')


def test_answers_against_the_advice_point_at_what_was_written(tmp_path):
    """추천과 다르게 정하시면 추천에 맞춰 적은 문장 고침도 짚어 준다. 추천이 옮기자는 것인데 새부서를 적지 않았으면 다른 고침이 있어도 알린다."""
    t = plan([('하늘부', '0/1-0/4'), ('숲부', '0/5-0/6')], [program('1-1', '상담주간 운영', '하늘부', '0/2-0/4'), program('1-2', '숲길 걷기', '숲부', '0/6-0/6')],
             [{'사업': '1-1', '작업': '바꾸기', '위치': '0/3', '지금': '학기마다 1회 운영한다.', '바꿀': '학기마다 2회 운영한다.', '왜': '상담주간을 늘린다'}, {'사업': '1-2', '작업': '바꾸기', '위치': '0/6', '지금': '걷는다', '바꿀': '산책한다', '왜': '말'}],
             [{'물음': '상담주간을 학기마다 2회로 늘릴까요?', '추천': '늘린다.', '답': '올해처럼 1회만 합니다'}, {'물음': '숲길 걷기(1-2)를 하늘부로 옮길까요?', '추천': '옮긴다.'}, {'물음': '안전 업무를 어느 부서가 맡을까요?', '추천': '숲부로 옮긴다.'}])
    assert '고침 1' in sheet.against(t)[0] and '고침 2' not in sheet.against(t)[0] and len(sheet.against(t)) == 1
    assert '2(1-2)' in sheet.unwritten(t)[0]
    assert any('적지 않은 물음 3' in s for s in sheet.loose_ends(t))
    t['사업'][1]['새부서'] = '하늘부'
    assert not sheet.unwritten(t)


def test_a_new_department_can_be_refused_by_its_name():
    """새 부서를 세울지 나중에 정하겠다고 하시면 그 이름으로 뺀다. 들어갈 사업이 없으면 부서도 만들지 않으므로 더 막지 않는다."""
    t = plan([('하늘부', '0/1-0/4')], [program('1', '저녁 돌봄', '하늘부', '0/2-0/4', '돌봄부', 확인='')], [], [{'물음': '돌봄부를 새로 세우고 저녁 돌봄을 맡길까요?', '추천': '세운다.', '답': '나중에 정함'}])
    t['부서'].append({'이름': '돌봄부', '표지': '0/1-0/1', '뒤에': '하늘부'})
    assert sheet.against(t)
    sheet.accept(t, '', '돌봄부')
    assert t['사업'][0]['확인'] == '제외' and not sheet.against(t)


def test_rows_of_serial_numbers_and_renumbered_lines_are_told(tmp_path):
    """표에 줄을 넣어 순번이 겹치면 알린다. 합치기를 빼셨는데 그 때문에 이은 번호가 남았으면 뒤의 번호가 아니라 그 고침을 빼라고 한다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['순', '일'], ['1', '가'], ['2', '나'], ['3', '다']]), p('1) 본다.'), p('2) 적는다.'), p('3) 모은다.')]]))
    was, marks, origin = review.serials(book), review.uneven(book), {q: (0, i) for i, q in enumerate(book.tops(0))}
    t = plan([], [], [{'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': '2 | 라'}, {'작업': '바꾸기', '위치': '0/4', '지금': '3) 모은다.', '바꿀': '4) 모은다.'}])
    apply.apply(book, t, True)
    assert '2 다음에 2' in review.unserial(was, review.serials(book), origin)[0]
    said = review.renumbered(book, marks, origin, sheet.numbered(t))
    assert len(said) == 1 and '고침 2' in said[0] and '--no' in said[0]


def test_two_tasks_in_a_short_cell_are_two():
    assert duties.items('교원 연수 운영, 독서 행사 운영') == ['교원 연수 운영', '독서 행사 운영'] and duties.items('통합, 특수교육') == ['통합, 특수교육'] and duties.items('1, 2학년 상담') == ['1, 2학년 상담']


def test_sums_in_sentences_and_weeks_with_a_long_holiday(tmp_path):
    """문장에 적은 산출식도 셈한다. 한 주짜리 행사를 옮길 주에 명절이 끼어 등교일이 이틀이면 옮기지 않고 묻는다."""
    import datetime as dt
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('강사비: 30,000원 × 5회 = 120,000원'), p('강사비: 30,000원 × 5회 = 150천원'), p('상담주간: 9월 14일(월)~9월 18일(금)')]]))
    assert [(w[0], w[2]) for w in proof.slips(book, None)] == [('0/1', '30,000원 × 5회 = 120,000원')]
    off = {dt.date(2027, 9, n) for n in (14, 15, 16)}
    asked = [f for f in proof.dates(book, 2027, lambda d: d in off, None) if f[5]]
    assert asked and '등교일이 2일뿐' in asked[0][4]


# ── 아홉 번째 검토: 코드 ──
@pytest.mark.parametrize('tip, said, want', [
    ('숲부로 옮긴다.', '네, 그대로 두세요', '다름'), ('숲부로 옮긴다.', '숲부로 옮겨 주세요', '다름'), ('숲부로 옮긴다.', '숲부로 옮긴다', '따름'), ('숲부로 옮긴다.', '승인', '따름'), ('숲부로 옮긴다.', '숲부 말고 바다부로', '다름'), ('숲부로 옮긴다.', '바다부로 옮겨 주세요', '다름'),
    ('연 3회로 늘린다.', '늘리지 말고 연 2회로 둡니다', '다름'), ('5월에 한다.', '9월에 합니다', '다름'), ('그대로 둔다.', '네, 그대로 두세요', '다름'), ('세운다.', '나중에 정함', '다름'), ('합친다.', '교감선생님과 의논', '다름'), ('합친다.', '', '')])
def test_only_a_plain_yes_is_read_as_a_yes(tip, said, want):
    assert sheet.stance({'추천': tip, '답': said}) == want


def test_a_repeated_command_does_not_count_as_a_second_word(tmp_path, capsys):
    """짝이 어긋나 멈춘 명령을 그대로 되풀이한 것은 확인하신 것이 아니다. 다시 여쭌 뒤에는 --sure로 적고, 그 줄에 걸린 알림을 모두 푼다. 다시 합쳐도 남는다."""
    fixes = [{'사업': '1', '작업': '지우기', '위치': '0/3', '지금': '학부모 상담주간을 한 주씩 운영한다.', '왜': '협의록', '갈래': '학교', '중요': '권장'},
             {'사업': '2', '작업': '넣기', '위치': '0/6', '바꿀': '학부모 상담주간을 한 주씩 연다.', '왜': '협의록', '갈래': '학교', '중요': '권장'}]
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3'), ('숲부', '0/4-0/6')], [program('1', '상담 운영', '하늘부', '0/2-0/3'), program('2', '체험 운영', '숲부', '0/5-0/6')]))
    save_json(tmp_path/'01.json', {'고침': fixes})

    def blocked(*said):
        sheet.main([str(tmp_path/'표.json'), *said])
        return sheet.blocking(json.loads((tmp_path/'표.json').read_text(encoding='utf-8')))

    blocked('--merge', str(tmp_path/'01.json'))
    assert blocked('--ok', '고침1', '--no', '고침2') and blocked('--ok', '고침1') and not blocked('--sure', '고침1') and not blocked('--merge', str(tmp_path/'01.json'))
    assert '알림이 없습니다' not in capsys.readouterr().out
    with pytest.raises(Problem):
        blocked('--sure', '전부')


# ── 11회전에서 나온 것 ──
@pytest.mark.parametrize('at, new, want', [
    ('0/1#0:2', '1-1. 하늘 | 구름 기록 | 하늘부', [('1-1. 하늘', 3), ('1-2. 땅', 2)]),          # 위 줄과 같은 과제
    ('0/1#0:2', '1-2. 땅 | 나무 심기 | 숲부', [('1-1. 하늘', 2), ('1-2. 땅', 3)]),          # 아래 줄과 같은 과제
    ('0/1#0:2', '1-3. 바다 | 물 아끼기 | 숲부', [('1-1. 하늘', 2), ('1-3. 바다', 1), ('1-2. 땅', 2)])])
def test_a_new_row_joins_the_task_it_belongs_to(tmp_path, at, new, want):
    """총괄표에 줄을 넣을 때 과제 이름이 위나 아래 묶음과 같으면 그 칸을 늘린다. 같은 과제 이름이 두 칸에 나오지 않는다."""
    rows = [['과제', '사업', '부서'], ['1-1. 하늘', '별빛 관찰', '하늘부'], [None, '달빛 산책', '하늘부'], ['1-2. 땅', '숲길 걷기', '숲부'], [None, '텃밭 가꾸기', '숲부']]
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table(rows, spans={(1, 0): 2, (3, 0): 2})]]))
    _, failed, _ = apply.apply(book, plan([], [], [{'작업': '행 넣기', '위치': at, '바꿀': new}]), True)
    grid = cells_of(outer_tables(book.tops(0)[1])[0])
    assert not failed and [(cell_text(tc, ''), int(tc.find(P+'cellSpan').get('rowSpan'))) for (r, c), tc in sorted(grid.items()) if c == 0 and r] == want
    assert len({r for r, _ in grid}) == 6 and all(sum(r <= k < r+int(tc.find(P+'cellSpan').get('rowSpan')) for (r, c), tc in grid.items() if c == 0) == 1 for k in range(6))


def test_cells_filled_by_the_tool_are_shown_side_by_side(tmp_path):
    """'지금'을 비우면 도구가 채운다. 열을 하나 잘못 세어 옆 해의 칸을 고치기 쉬우므로 지금 글과 바꿀 글을 나란히 보인다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['구분', '가', '나', '다'], ['목표', '2027', '2028', '2030']])]]))
    t = plan([], [], [{'작업': '칸', '위치': '0/1#0:1,2', '바꿀': '2029'}, {'작업': '칸', '위치': '0/1#0:1,3', '지금': '2030', '바꿀': '2031'}])
    sheet.before_change(t, book)
    said = sheet.unread_cells(t)
    assert len(said) == 1 and "'2028' → '2029'" in said[0] and '2031' not in said[0]


def test_a_new_program_borrows_its_title_from_its_own_department():
    t = plan([('하늘부', '0/1-0/3'), ('숲부', '0/4-0/6')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '숲길 걷기', '숲부', '0/5-0/6'), program('3', '달빛 산책', '숲부', '')],
             [{'사업': '3', '작업': '새 사업', '위치': '숲부', '본문': [['0/2', '3 | 달빛 산책 | 담당 확인']]}])
    assert '하늘부의 제목을 본뜸' in sheet.borrowed(t, None)[0]
    t['고침'][0]['본문'][0][0] = '0/5'
    assert not sheet.borrowed(t, None)


def test_reasons_carry_values_and_no_inside_words():
    t = plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', 이유='어울림 차시가 시수표와 맞는다.'), program('2', '달빛 산책', '하늘부', '0/3-0/3', 이유='본문 2차시, 시수표 2차시로 같다.')], [{'작업': '바꾸기', '위치': '0/2', '왜': '정할것에 올린 대로 고친다'}])
    assert '1개: 1.' in sheet.unproved(t)[0] and '고침 1' in sheet.addressed(t)[-1]


def test_only_what_changed_after_the_workbook_can_be_approved_at_once():
    """엑셀을 드린 뒤에 바뀐 줄만 다시 보여 드리고 승인받았으면 번호를 하나씩 찾지 않고 적는다."""
    t = plan([], [], [{'작업': '바꾸기', '위치': '0/1', '바꿀': 'ㄱ', '확인': ''}, {'작업': '바꾸기', '위치': '0/2', '바꿀': 'ㄴ', '확인': ''}, {'작업': '바꾸기', '위치': '0/3', '바꿀': 'ㄷ', '확인': '제외'}])
    t[sheet.UNSEEN] = ['고침2']
    sheet.accept(t, '바뀐것', '')
    assert [r['확인'] for r in t['고침']] == ['', '승인', '제외'] and not t[sheet.UNSEEN]


def test_a_program_that_was_only_in_the_table_gets_its_department_told(tmp_path):
    front = table([['사업', '부서'], ['2-1-1-1. 저녁 돌봄', '늘봄학교'], ['1-1-1-1. 별빛 관찰', '하늘부'], ['1-1-1-2. 구름 기록', '하늘부']])
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), front, box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.')]]))
    t = plan([('하늘부', '0/2-0/6')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4'), program('1-1-1-2', '구름 기록', '하늘부', '0/5-0/6'), program('2-1-1-1', '저녁 돌봄', '하늘부', '')],
             [{'사업': '2-1-1-1', '작업': '새 사업', '위치': '하늘부', '본문': [['0/5', '2-1-1-1 | 저녁 돌봄 | 담당 확인'], ['0/6', '돌본다.']]}])
    left = follow.Follow(t, book, *follow.orders(t, book.path)).run()[1]
    assert any('늘봄학교' in s and '하늘부(으)로 고치세요' in s for s in left)


def test_a_day_tied_to_a_ceremony_is_asked(tmp_path):
    """개학식 날에 함께 하는 일은 요일만 맞춰 옮기면 개학식과 어긋난다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('2027학년도'), p('2학기 개학식: 8. 26.(목)'), p('2학기 임명장 수여: 8. 26.(수)'), p('도서 정리: 8. 26.(수)')]]))
    known = proof.scheduled(book, 2027, lambda d: False)
    fix = [f for f in proof.dates(book, 2027, lambda d: False, None) if not f[5]]
    assert [bool(proof.beside_event(f, known)) for f in fix] == [True, False] and '8. 26.(목)' in proof.beside_event(fix[0], known)


def test_read_files_number_the_cells_that_are_easy_to_miscount(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['구분', '2026', '2027', '2028'], ['목표', '', '', '늘린다'], ['과제', '가', '나', '다']])]]))
    assert readable(0, 1, book.tops(0)[1], True) == ['[0/1#0:0] ⟨0열⟩구분 | ⟨1열⟩2026 | ⟨2열⟩2027 | ⟨3열⟩2028', '[0/1#0:1] 목표 |  |  | ⟨3열⟩늘린다', '[0/1#0:2] 과제 | 가 | 나 | 다']


def test_a_row_left_under_its_old_task_is_told(tmp_path):
    """과제를 다시 이은 사업의 줄이 총괄표에서는 옛 과제 아래에 남는다. 표가 통째로 옛 틀이면 알리지 않는다."""
    rows = [['과제', '사업', '부서'], ['1-1-1. 하늘', '별빛 관찰', '하늘부'], [None, '구름 기록', '하늘부'], ['1-1-2. 땅', '숲길 걷기', '숲부'], [None, '텃밭 가꾸기', '숲부']]
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table(rows, spans={(1, 0): 2, (3, 0): 2}), box('하늘부'), p('글'), box('숲부'), p('글')]]))
    origin = {q: (0, i) for i, q in enumerate(book.tops(0))}
    some = [program('1', '별빛 관찰', '하늘부', '0/3-0/3', 과제=['1-1-1']), program('2', '구름 기록', '하늘부', '0/3-0/3', 과제=['1-1-1']), program('3', '숲길 걷기', '숲부', '0/5-0/5', 과제=['1-1-2']), program('4', '텃밭 가꾸기', '숲부', '0/5-0/5', 과제=['1-1-1', '1-1-3'])]
    t = plan([('하늘부', '0/2-0/3'), ('숲부', '0/4-0/5')], some)
    said = sheet.strayed(t, book, origin)
    assert len(said) == 1 and '1곳' in said[0] and '[0/1#0] 4 텃밭 가꾸기: 표에는 1-1-2, 사업에 이은 과제는 1-1-1, 1-1-3' in said[0]
    for x in some:
        x['과제'] = ['2-1-1']
    assert not sheet.strayed(t, book, origin)


def test_work_still_being_asked_is_not_written_yet():
    """부서에 묻는 일을 본문에 벌써 적었으면 알린다. 선생님이 정하실 것은 추천대로 넣어 두고 여쭙는 것이라 괜찮다."""
    ask = {'물음': '무지개보호교육을 어느 달에 할까요?', '부서': '하늘부'}
    t = plan([('하늘부', '0/1-0/2')], [program('1', '별빛 관찰', '하늘부', '0/1-0/2')], [{'사업': '1', '작업': '넣기', '위치': '0/2', '바꿀': '무지개보호교육을 학기마다 한다.'}], [ask])
    assert '정할것 1' in sheet.asked_and_written(t)[0] and '고침 1' in sheet.asked_and_written(t)[0]
    t['정할것'] = [{**ask, '부서': ''}]
    assert not sheet.asked_and_written(t)
    t['정할것'] = [{**ask, '답': '6월'}]
    assert not sheet.asked_and_written(t)


def test_a_school_decision_that_only_points_a_way_is_told():
    """'맞춤형 수업을 늘린다'처럼 방향만 있는 말은 부서가 할 일이 달라지지 않는다."""
    fixes = [{'사업': '1', '작업': '넣기', '위치': '0/1', '바꿀': s, '갈래': '학교', '왜': '평가서에서 하기로 함'} for s in ('학생 맞춤형 수업을 늘린다.', '맞춤형 수업을 학기마다 두 번 한다.', '티볼 대회에 나간다.')]
    said = ' '.join(sheet.too_much(plan([('하늘부', '0/1-0/2')], [program('1', '별빛 관찰', '하늘부', '0/1-0/2')], fixes)))
    assert '방향만 있는 것 1건' in said and "1 '학생 맞춤형" in said


def test_a_program_copied_from_the_front_is_listed_by_task(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['1-1-1', '독서 토론 교육']], 1), p('읽는다.'), box('하늘부'), title('1', '별빛 관찰'), p('본다.')]]))
    t = plan([('하늘부', '0/3-0/5')], [program('1', '별빛 관찰', '하늘부', '0/4-0/5', 과제=['1-1-2'])], [{'작업': '베끼기', '위치': '0/1-0/2', '지금': '1-1-1 | 독서 토론 교육 읽는다.', '뒤에': '0/5', '왜': '앞장에만 있음', '사업': ''}])
    path = sheet.workbook(t, tmp_path/'표.xlsx', {'1-1-1': '독서·인문학 교육 활성화', '1-1-2': '별 보기'})
    from openpyxl import load_workbook
    rows = {r[0]: r[2] for r in load_workbook(path)['6 서울교육 과제별'].iter_rows(values_only=True)}
    assert '앞장에서 실음' in rows['1-1-1'] and '앞장' not in rows['1-1-2'] and book


@pytest.mark.parametrize('first_cell', [['과제', '교육 활동', '담당'], ['정책 방향', None, '교육 활동', '담당']])
def test_a_program_that_comes_first_goes_above_the_first_row(tmp_path, first_cell):
    """문서에서 부서의 첫 사업이 될 것은 표지 목록에서도 첫 줄이다. 제목 칸이 두 열을 합쳤어도 본문 첫 행의 꼴로 넣는다."""
    wide = len(first_cell) == 4
    rows = [['2-1. 땅', '2-1-1. 걷기', '▸숲길 걷기', ''], ['3-1. 물', '3-1-1. 아끼기', '▸물 아껴 쓰기', '']]
    front = table([first_cell, *(r if wide else [r[1], *r[2:]] for r in rows)])
    if wide:          # 제목 칸 하나가 두 열을 차지한다
        front = front.replace('colSpan="1"', 'colSpan="2"', 1)
    group = table([[p('1-2')+p('1-2-2'), p('나누는 교육')+p('돌보는 학교'), '하늘부']], 3)
    body = [first('앞'), box('하늘부'), front, group, title('1-2-2-1', '별빛 관찰'), p('본다.'), title('2-1-1', '걷기', '하늘부', 3), title('2-1-1-1', '숲길 걷기'), p('걷는다.'), title('3-1-1', '아끼기', '하늘부', 3), title('3-1-1-1', '물 아껴 쓰기'), p('아낀다.'), p('부록', 2)]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    t = plan([('하늘부', '0/1-0/11')], [program('1-2-2-1', '별빛 관찰', '하늘부', '0/4-0/5', 제목묶음='0/3'), program('2-1-1-1', '숲길 걷기', '하늘부', '0/7-0/8', 제목묶음='0/6'), program('3-1-1-1', '물 아껴 쓰기', '하늘부', '0/10-0/11', 제목묶음='0/9'), program('1-2-2-2', '구름 기록', '하늘부', '')],
             [{'사업': '1-2-2-2', '작업': '새 사업', '위치': '0/5', '본문': [['0/4', '1-2-2-2 | 구름 기록 | 담당 확인'], ['0/5', '적는다.']]}])
    rows_, left = follow.Follow(t, book, *follow.orders(t, book.path)).run()
    done = Book(book.path)
    _, failed, _ = apply.apply(done, {**t, '고침': t['고침']+rows_}, True)
    seen = [[cell_text(tc, '') for (a, _), tc in sorted(cells_of(outer_tables(done.tops(0)[2])[0]).items()) if a == r] for r in range(4)]
    assert not failed and '1-2-2. 돌보는 학교' in seen[1] and (not wide or seen[1][0] == '1-2. 나누는 교육') and any('구름 기록' in s for s in seen[1]) and '숲길' in ''.join(seen[2]) and '물 아껴' in ''.join(seen[3]), (seen, left)


def test_work_the_office_takes_over_is_not_hidden():
    """'교복 업무 지원, 입학준비금 지급'처럼 학교 일을 덜어 주는 줄은 '행정'이라는 말이 있어도 보인다."""
    lines_ = ['(교육활동 지원) 현장체험학습 지원, 생존수영교육 행정지원, 방송장비 컨설팅', '교육행정지원시스템을 활용한 업무 지원으로 행정오류 예방', '교육지원청별 특성을 반영한 사업 추진으로 학교 지원 역량 강화']
    assert [review.helping(s) for s in lines_] == [True, False, False]
    pages = sheet.Pages([''])
    pages.items = [(1, s) for s in lines_]
    t = plan([('하늘부', '0/1-0/2')], [program('1', '별빛 관찰', '하늘부', '0/1-0/2', 과제=['5-1-6'])], [])
    (n, said), = review.unused_items(t, pages, {'5-1-6': (1, 1)}, sheet.OTHER_SCHOOLS)['5-1-6']
    assert n == 1 and '맡을 부서에 참고로' in said and '현장체험학습' in said


def test_a_duty_with_its_own_person_is_shown_to_the_department(tmp_path):
    """부서 안에 있어도 상담, 사서처럼 맡은 사람이 따로 있는 일은 그 부서가 안다."""
    from hwpx import elsewhere
    assert elsewhere('상담', '하늘부', ['하늘부', '숲부'], True) and not elsewhere('상담', '하늘부', ['하늘부', '숲부']) and not elsewhere('보건', '영양/보건', ['영양/보건'], True) and not elsewhere('하늘부장', '하늘부', ['하늘부'], True)
    some = [program(str(n), f'마음 {n}', '하늘부', f'0/{n}-0/{n}', 담당='상담') for n in range(1, 6)]
    t = plan([('하늘부', '0/1-0/5')], some, [], [{'물음': '점검표를 상담 때 쓸까요?', '부서': ''}])
    assert any("'상담'이(가) 실제로 맡은 사업 5개" in s for s in sheet.loose_ends(t))          # 그 낱말이 다른 물음에 한 번 나온 것은 물은 것이 아니다
    some[0]['이유'] = '상담이 맡지만 자리를 둔다.'
    assert not any('실제로 맡은' in s for s in sheet.loose_ends(t))


def test_a_new_department_already_in_the_chart_is_found(tmp_path):
    """조직도 칸에는 부서 이름이 여러 줄로 나뉘어 있다."""
    chart = table([[p('방과후')+p('돌봄')+p('교육부'), '하늘부']])
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), chart, box('하늘부'), p('글')]]))
    t = plan([('하늘부', '0/2-0/3')], [program('1', '별빛 관찰', '하늘부', '0/3-0/3')], [])
    t['부서'].append({'이름': '방과후·돌봄부', '표지': '0/2', '뒤에': '하늘부'})
    assert '방과후돌봄교육부' in sheet.same_department(t, book)[0]


def test_a_proper_name_is_not_patched_word_by_word():
    pages = ['「이주배경학생멘토링」을운영한다']
    row = lambda old, new: plan([], [], [{'작업': '바꾸기', '위치': '0/1', '지금': old, '바꿀': new}])
    assert '「이주배경학생 어울림 사업」' in sheet.proper_names(row('「다문화학생 어울림 사업」을 신청한다', '「이주배경학생 어울림 사업」을 신청한다'), pages)[0]
    assert not sheet.proper_names(row('「다문화학생 멘토링」을 신청한다', '「이주배경학생 멘토링」을 신청한다'), pages)          # 주요업무에 그 이름이 있다


def test_another_decision_tucked_into_a_reason_is_told():
    ask = {'물음': '숲부를 세울까요?', '추천': '세운다', '이유': '일이 많다. 함께 정할 것: 청소 구역을 옮길지', '부서': ''}
    assert any('끼워 넣은 정할것 1' in s for s in sheet.loose_ends(plan([('하늘부', '0/1-0/2')], [program('1', '별빛 관찰', '하늘부', '0/1-0/2')], [], [ask])))


def test_a_cell_cut_in_two_by_a_page_is_found(tmp_path):
    name = '1-1-1-3. 함께 만들어가는 나눔과 배려'
    rows = [['과제', '사업'], ['1-1. 하늘', '별빛 관찰하고 기록하기'], ['1-2. 땅과 물', name], ['1-3. 바람', '바람 소리 모아서 듣기']]
    path = write(tmp_path/'글.hwpx', [[first('앞'), table(rows)]])
    record = {'고침': [{'작업': '행 넣기', '바꿀': f'1-2. 땅과 물 | {name}'}]}
    pages = ['과제 사업 1-1. 하늘 별빛 관찰하고 기록하기 1-2. 땅과 물 1-1-1-3. 함께 만들어가는', '나눔과 배려 1-3. 바람 바람 소리 모아서 듣기']
    assert [*hwp.cut_cells(path, pages, record).values()] == [*hwp.cut_cells(path, pages).values()] == [1] and not hwp.cut_cells(path, [' '.join(pages)], record) and not hwp.cut_cells(path, pages, {})


def test_a_blank_line_needs_no_reason(tmp_path):
    """쪽을 맞추려고 빼는 빈 줄에 댈 갈래가 없어 합치기가 멈추던 것."""
    part = tmp_path/'판정.json'
    save_json(part, {'고침': [{'작업': '지우기', '위치': '0/3', '왜': '쪽을 맞추려고 빈 줄을 뺀다'}]})
    assert sheet.read_part(part)[0]['고침'][0]['갈래'] == '오류'
    save_json(part, {'고침': [{'작업': '지우기', '위치': '0/3', '왜': '필요 없다'}]})
    assert '갈래' in sheet.read_part(part)[1][0]


def test_a_page_with_only_a_few_lines_left_is_told():
    """앞 사업이 넘친 몇 줄 뒤에 다음 사업이 이어지던 쪽에서, 다음 사업이 새 쪽으로 가면 몇 줄만 남는다."""
    tail, after = '가정에서도 함께 별을 보고 하늘의 모습을 글과 그림으로 기록하여 봄과 가을에 전시하고 서로 나눈다'.replace(' ', ''), '숲길을걷고나무의이름을알아본다'*20
    old, new = ['가'*700, tail+after, '소요예산'*20], ['가'*700, tail, after, '소요예산'*20]
    assert hwp.newly_short(old, new) == [2] and hwp.newly_short(new, new) == [] and hwp.newly_short(old, old) == []


@pytest.mark.parametrize('rows, new, want', [
    ([['1-1. 하늘', '별빛 관찰'], ['1-2. 땅', '숲길 걷기']], '1-1. 하늘 | 구름 기록', [('1-1. 하늘', 2), ('1-2. 땅', 1)]),          # 과제마다 사업이 하나라 합친 칸이 없다
    ([['1-1. 하늘', '별빛 관찰'], ['1-2. 땅', '숲길 걷기']], '1-2. 땅 | 나무 심기', [('1-1. 하늘', 1), ('1-2. 땅', 2)]),
    ([['1-1. 하늘', '별빛 관찰'], ['1-1. 하늘', '달빛 산책']], '1-1. 하늘 | 구름 기록', [('1-1. 하늘', 1)]*3),          # 같은 이름을 줄마다 되풀이해 적는 표
    ([['봄', '별빛 관찰'], ['여름', '숲길 걷기']], '봄 | 구름 기록', [('봄', 1), ('봄', 1), ('여름', 1)])])          # 과제 번호가 없으면 묶음인지 알 수 없다
def test_a_task_with_one_row_is_joined_too(tmp_path, rows, new, want):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['과제', '사업'], *rows])]]))
    _, failed, _ = apply.apply(book, plan([], [], [{'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': new}]), True)
    grid = cells_of(outer_tables(book.tops(0)[1])[0])
    assert not failed and [(cell_text(tc, ''), int(tc.find(P+'cellSpan').get('rowSpan'))) for (r, c), tc in sorted(grid.items()) if c == 0 and r] == want
