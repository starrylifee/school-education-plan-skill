"""아홉 번째 검토에서 코드를 보고 찾은 것. 모두 가상 계획서다."""
from argparse import Namespace
from contextlib import nullcontext
import json
from pathlib import Path

from openpyxl import load_workbook
import pytest
from conftest import box, first, p, table, tbl, write
from test_round10 import cell, files, followed, laid, lay, new_program, pages, plan, program, put, rows_of, title
from test_tools import added, fitted, lay as paged, turned

import again
import apply
import duties
import follow
import hwp
from hwpx import P, Book, Problem, cell_text, cells_of, outer_tables, readable, save_json, text
import outline
import proof
import review
import split
import table as sheet


HIDE = p(raw='<hp:ctrl><hp:pageHiding hideHeader="1"/></hp:ctrl>')          # 쪽 감추기만 든 문단
TURN = p().replace('pageBreak="0"', 'pageBreak="1"')          # 쪽 나눔이 걸린 빈 줄


# ── 답과 승인 ──
@pytest.mark.parametrize('ask, tip, said, to, left', [
    ('별빛 관찰하기를 숲부로 옮길까요?', '숲부로 옮긴다.', '네, 그대로 두세요', '숲부', '하늘부 → 숲부'),
    ('별빛 관찰하기를 연 3회로 늘릴까요?', '연 3회로 늘린다.', '늘리지 말고 지금처럼 연 2회로 둡니다', '', '고침 1'),
    ('별빛 관찰하기를 숲부로 옮길까요?', '숲부로 옮긴다.', '숲부 말고 바다부로 옮긴다', '바다부', '찾지 못함'),          # 답대로 고쳐 두었다
    ('별빛 관찰하기를 몇 월에 할까요?', '5월에 한다.', '9월에 합니다', '숲부', '찾지 못함')])          # 옮기기를 여쭌 물음이 아니다
def test_what_was_written_for_the_advice_is_shown_with_the_answer(ask, tip, said, to, left):
    """풀어 적으신 답은 물음, 추천과 나란히 보여 주고, 추천에 맞춰 적어 둔 것이 남았으면 짚어 준다. 읽고 맞춰 보았다고 적으면 더 묻지 않고, 답이 달라지면 다시 묻는다."""
    fixes = [{'사업': '1-1', '작업': '바꾸기', '위치': '0/3', '지금': '연 2회', '바꿀': '연 3회'}]*(not to)
    t = plan([('하늘부', '0/1-0/3'), ('숲부', '0/4-0/5'), ('바다부', '0/6-0/7')], [program('1-1', '별빛 관찰하기', '하늘부', '0/2-0/3', to)], fixes, [{'물음': ask, '추천': tip, '답': said}])
    shown, = sheet.against(t)
    assert left in shown.split('적어 둔 듯한 것:')[1] and all(s in shown for s in (ask, tip, said))
    sheet.insist(t, '정할것1')
    assert not sheet.against(t)
    t['정할것'][0]['답'] = '다시 생각해 보니 겨울에'
    assert sheet.against(t)


def test_go_does_not_carry_on_against_the_answer(tmp_path, monkeypatch):
    """--go는 확인이 빈 것을 빼고 만들어 볼 때 쓴다. 답과 어긋난 것까지 넘기지 않고, 다시 여쭌 다음 --sure 정할것1이라고 적어야 지나간다."""
    monkeypatch.setattr(sheet, 'main', lambda argv: None)          # 합치기와 엑셀은 여기서 보지 않는다
    asks = [{'물음': '별빛 관찰하기를 숲부로 옮길까요?', '추천': '숲부로 옮긴다.', '답': '그대로 두세요'}]
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3'), ('숲부', '0/4-0/5')], [program('1-1', '별빛 관찰하기', '하늘부', '0/2-0/3', '숲부')], (), asks))
    said = Namespace(table=tmp_path/'표.json', book='', policy='', ok='', no='', sure='', go=True)
    with pytest.raises(Problem, match='--sure'):
        again.judged(said, [], '', lambda *_: None)
    said.sure = '정할것1'
    again.judged(said, [], '', lambda *_: None)


@pytest.mark.parametrize('lead, column, word, work', [('2-4', 6, '제외', '베끼기'), ('2-2', 4, '그대로', '지우기')], ids=['copied', 'merged'])
def test_a_no_on_the_small_sheets_is_not_swept_up(tmp_path, lead, column, word, work):
    """'앞장에서 실을 사업'의 끝 칸에 '제외', '합칠 사업'의 판정에 '그대로'라고 적으셨으면 '나머지는 다 승인'이라고 하셔도 그 고침은 승인하지 않는다."""
    fixes = [{'작업': '베끼기', '위치': '0/1', '뒤에': '0/5', '지금': '책 읽는 저녁'}, {'사업': '2', '작업': '지우기', '위치': '0/4-0/5', '지금': '구름을 적는다.'}, {'사업': '1', '작업': '바꾸기', '위치': '0/3', '지금': '가', '바꿀': '나'}]
    t = plan([('하늘부', '0/2-0/5')], [program('1', '별빛 관찰', '하늘부', '0/3-0/3'), program('2', '구름 기록', '하늘부', '0/4-0/5', 판정='합치기')], [{**r, '확인': ''} for r in fixes])
    save_json(tmp_path/'표.json', t)
    wb = load_workbook(sheet.workbook(t, tmp_path/'표.xlsx', {}))
    next(ws for ws in wb if ws.title.startswith(lead)).cell(2, column).value = word
    wb.save(tmp_path/'적으심.xlsx')
    sheet.main([str(tmp_path/'표.json'), '--marks', str(tmp_path/'적으심.xlsx'), '--ok', '전부'])
    marks = {r['작업']: r['확인'] for r in json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['고침']}
    assert marks.pop(work) != '승인' and set(marks.values()) == {'승인'}


# ── 과제 번호와 이름 ──
TASKS = {'1-1-2': '마음을 돌보는 관계교육 강화', '1-1-3': '우주를 배우는 과학교육 지원', '1-2-1': '온 가족이 함께하는 독서교육 활성화'}


def renames(book, programs, old, *spots, code='1-1-2'):
    """작년 과제 이름 old가 적힌 자리(spots)를 --names가 고친 {자리: 바꿀 글}"""
    rows = [{'번호': code, '이름': old, '자리': list(spots), '같은과제': False}]
    return {r['위치']: r['바꿀'] for r in sheet.by_programs(plan([], programs), book, rows, TASKS, sheet.Pages(['']))[0]}


def test_the_code_beside_the_name_is_the_one_in_the_same_row(tmp_path):
    """번호를 줄마다 되풀이해 적은 총괄표에서는 그 줄의 번호를 고친다. 어느 사업인지 모르는 줄이 함께 걸린 과제 칸은 정하지 않는다."""
    old = '과학실을 채우는 실험 지원'
    book = lay(tmp_path, table([['번호', '과제', '사업'], ['1-1-2', old, '구름 기록하기'], ['1-1-2', old, '또래 상담 동아리']]),
               table([['과제', '사업'], [f'1-1-2. {old}', '구름 기록하기'], [None, '등굣길 뜀뛰기']], spans={(1, 0): 2}), title('1', '구름 기록하기'), p('적는다.'), title('2', '또래 상담 동아리'), p('모인다.'))
    programs = [program('1', '구름 기록하기', '하늘부', '0/3-0/4', 과제=['1-1-3']), program('2', '또래 상담 동아리', '하늘부', '0/5-0/6', 과제=['1-1-2'])]
    assert renames(book, programs, old, '0/1#0:1,1', '0/1#0:2,1') == {'0/1#0:1,1': TASKS['1-1-3'], '0/1#0:1,0': '1-1-3', '0/1#0:2,1': TASKS['1-1-2']}
    assert renames(book, programs, old, '0/2#0:1,0') == {}


def test_a_group_title_the_school_made_up_is_kept(tmp_path):
    """번호 없이 학교가 지은 묶음 제목은 과제 이름으로 바꾸지 않는다. 번호가 적힌 제목은 표 안의 표에 있어도 고친다."""
    framed = table([[p(raw=tbl([['1-1-2', '과학실을 채우는 실험 지원', '하늘부']], 3))]])
    book = lay(tmp_path, title('특색', '우리 학교 특색교육', '하늘부', 3), title('1', '책 읽는 저녁'), p('읽는다.'), framed, title('2', '구름 기록하기'), p('적는다.'))
    programs = [program('1', '책 읽는 저녁', '하늘부', '0/2-0/3', 제목묶음='0/1', 과제=['1-2-1']), program('2', '구름 기록하기', '하늘부', '0/5-0/6', 제목묶음='0/4', 과제=['1-1-3'])]
    assert renames(book, programs, '우리 학교 특색교육', '0/1#0:0,1', code='') == {}
    assert renames(book, programs, '과학실을 채우는 실험 지원', '0/4#0.0:0,1') == {'0/4#0.0:0,1': TASKS['1-1-3'], '0/4#0.0:0,0': '1-1-3'}


def test_a_row_whose_department_was_fixed_still_shows_its_old_code(tmp_path):
    """옮긴 사업의 줄은 부서 칸만 고쳤어도 과제 번호가 작년 것이면 직접 고칠 곳으로 알린다."""
    front = table([['과제', '번호', '사업', '부서'], ['과학실을 채우는 실험 지원', '1-1-2', '구름 기록하기', '하늘부'], ['숲을 가꾸는 생태 확대', '1-2-3', '숲길 걷기', '숲부']])
    book = lay(tmp_path, front, box('하늘부'), title('1', '구름 기록하기'), p('적는다.'), box('숲부'), title('2', '숲길 걷기'), p('걷는다.'))
    t = plan([('하늘부', '0/2-0/4'), ('숲부', '0/5-0/7')], [program('1', '구름 기록하기', '하늘부', '0/3-0/4', '숲부', 과제=['1-1-3']), program('2', '숲길 걷기', '숲부', '0/6-0/7', 과제=['1-2-3'])],
             [{'사업': '1', '작업': '칸', '위치': '0/1#0:1,3', '지금': '하늘부', '바꿀': '숲부'}])
    assert [s.split()[0] for s in sheet.code_cells(t, book)[1]] == ['0/1#0:1,1']
    t['고침'][0].update(위치='0/1#0:1,1', 지금='1-1-2', 바꿀='1-1-3')          # 번호 칸을 고쳤으면 알릴 것이 없다
    assert not sheet.code_cells(t, book)[1]


# ── 의무와 번호 ──
@pytest.mark.parametrize('how', ['결정', '참고'])
def test_settling_one_duty_leaves_the_similar_ones_open(how):
    """의무를 적은 줄은 주제만 빼고 똑같기도 하다. 도박 예방교육 하나만 다루었으면 흡연과 약물의 줄은 계속 결정을 묻는다."""
    policy, topics = sheet.Pages(['']), ('도박', '흡연', '약물 오남용')
    policy.dues = [(1, f'- 학생 {w} 예방교육 실시(학생 대상 연 2회)') for w in topics]
    t = plan([], [program('1', '안전한 학교', '하늘부', '0/1-0/2', 과제=['1-2-1'])], [{'작업': '참고', '바꿀': '자료를 신청할 수 있다.', '쪽': 1, '원문': '학생 도박 예방교육 실시(학생 대상 연 2회)'}]*(how == '참고'))
    t['살필것'] = [{'무엇': f'횟수나 의무가 적혔는데 쓰지 않은 줄: 1쪽 {s}', '어디서': '주요업무 대조', '결정': '두기로 함: 연수에서 다룬다'*('도박' in s and how == '결정')} for _, s in policy.dues]
    left = review.unused_dues(t, policy, {'1-2-1': (1, 1)}, sheet.OTHER_SCHOOLS)
    assert [w for w in topics if any(w in s for s in left)] == ['흡연', '약물 오남용']


@pytest.mark.parametrize('old, new, lost', [
    ('성폭력 예방교육 연 1시간 이상, 성희롱 예방교육 연 1시간 이상을 받는다.', '성폭력 예방교육 연 1시간 이상을 받는다.', '1시간'),
    ('흡연 예방교육을 연 2회, 감염병 예방교육을 연 2회 한다.', '흡연 예방교육을 연 2회 한다.', '2회'),
    ('학기별 1회 이상 학교폭력 예방교육과 연 4시간 이상 아동학대 예방교육을 한다.', '', '')])          # 두 의무 모두 다른 줄에 남아 있다. 수를 이름 앞에 적은 줄이다
def test_a_duty_that_is_not_on_the_list_of_topics_is_missed_too(tmp_path, old, new, lost):
    """'성희롱 예방교육'처럼 주제 목록에 없는 의무도, 다른 예방교육이 남았다고 말없이 지나가지 않는다."""
    book = lay(tmp_path, p(new), p('학교폭력 예방교육을 학기별 1회 이상 한다.'), p('아동학대 예방교육을 연 4시간 이상 한다.'))
    said = str(review.vanished_duties({1: [(old, old)]}, [(1, {'작업': '바꾸기' if new else '지우기', '바꿀': new})], book))
    assert f'고침 1: {lost} ←' in said if lost else '고침 1' not in said


DAYS = ['3. 2.(화) 입학식', '3. 5.(금) 학부모 총회', '4. 6.(화) 상담 주간', '5. 7.(금) 공개수업']


@pytest.mark.parametrize('fix', [{'작업': '넣기', '위치': '0/2', '바꿀': '3. 19.(금) 학부모 연수'}, {'작업': '바꾸기', '위치': '0/2', '지금': '3. 5.(금)', '바꿀': '3. 4.(목)'}, {'작업': '지우기', '위치': '0/3'}], ids=['put', 'change', 'cut'])
def test_lines_that_begin_with_a_date_are_not_a_numbered_list(tmp_path, fix):
    """'3. 5.(금)'의 3을 번호로 읽으면, 날짜를 바로잡은 뒤 멀쩡한 날짜의 달을 하나씩 올리라고 알리게 된다."""
    book = lay(tmp_path, *map(p, DAYS))
    was, origin = review.uneven(book), {q: (0, i) for i, q in enumerate(book.tops(0))}
    apply.apply(book, plan([], [], [fix]), True)
    assert not was and review.renumbered(book, was, origin) == []


def test_only_real_numbers_are_told_as_repeated(tmp_path):
    """날짜와 '예)', '(월)', '끝.'으로 시작하는 줄은 번호가 아니다. 진짜로 되풀이된 번호는 계속 찾는다."""
    plain = ['가. 목적', '예) 봄에는 심는다.', '예) 가을에는 거둔다.', '나. 방침', '(월) 1~2교시', '(수) 3~4교시', '(목) 5교시', '끝.']
    book = lay(tmp_path, *map(p, [*DAYS, *plain, '1) 본다.', '2) 적는다.', '2) 나눈다.']))
    assert proof.misnumbered(book) == [('0/15', '2) 적는다.', '2) 나눈다.')]


# ── 반영과 나누기 ──
@pytest.mark.parametrize('opener, to', [(TURN, '하늘부'), (HIDE, '바다부')], ids=['blank', 'hidden'])
def test_what_opens_the_next_page_is_not_part_of_a_moved_program(tmp_path, opener, to):
    """MEMO 쪽을 여는 문단은 사업이 옮겨 가도 제자리에 남는다. 그것까지 사업의 글로 세면 다음에 옮기는 사업이 엉뚱한 부서에 들어가고 기록의 부서도 틀린다."""
    names, body, depts, programs = {'하늘부': ('별빛 관찰', '구름 기록'), '숲부': ('숲길 걷기', '텃밭 가꾸기'), '바다부': ('물 아껴 쓰기', '갯벌 살피기')}, [first('앞')], [], []
    for n, (dept, (one, two)) in enumerate(names.items(), 1):
        at = len(body)
        body += [box(dept), title(f'{n}-1', one), p('한다.'), p('나눈다.'), title(f'{n}-2', two), p(f'{two}를 한다.'), p('적는다.'), p('모은다.'), opener, p('MEMO')]
        depts.append((dept, f'0/{at}-0/{at+9}'))
        programs += [program(f'{n}-1', one, dept, f'0/{at+1}-0/{at+3}'), program(f'{n}-2', two, dept, f'0/{at+4}-0/{at+8}', to if dept != to else '')]
    laid(Book(write(tmp_path/'글.hwpx', [body])), {0, *(at+k for at in (1, 11, 21) for k in (0, 1, 4, 8))}).save(tmp_path/'계획서.hwpx')
    out, record = files(tmp_path/'계획서.hwpx', plan(depts, programs), tmp_path)
    assert all(f'{two}를 한다.' in out[to] for _, two in names.values()) and {x['부서'] for x in record['사업'] if x['번호'].endswith('-2')} == {to}


@pytest.mark.parametrize('one, two', [
    (('별빛 관찰을 연 2회 운영한다.', '별빛 관찰을 연 3회 운영한다.'), ('운영한다.', '운영한다.\n- 학기마다 나누어 한다.')),
    (('연 2회 운영한다.', '연 3회 운영한다.'), ('연 2회 운영한다.', '연 3회 운영한다.\n- 학기마다 나누어 한다.'))], ids=['inside', 'same'])
@pytest.mark.parametrize('at', ['0/1', '0/2#0:0,0'], ids=['line', 'cell'])
def test_a_new_line_is_not_lost_when_another_fix_came_first(tmp_path, one, two, at):
    """줄을 더하는 '바꾸기'의 자리를 앞의 고침이 먼저 바꾸었으면, 새 줄을 넣거나 못 넣었다고 알린다. 반영했다고 하고 빠뜨리지 않는다."""
    line = '별빛 관찰을 연 2회 운영한다.'
    book, failed = put(tmp_path, [first('앞'), p(line), table([[line]])], *({'작업': '바꾸기', '위치': at, '지금': old, '바꿀': new} for old, new in (one, two)))
    assert failed or '학기마다 나누어 한다.' in ' '.join(map(text, book.tops(0)))


def test_a_memo_page_that_was_approved_for_removal_goes_whole(tmp_path):
    """부서 표지가 없는 계획서의 MEMO 제목도, 쪽 감추기로 여는 MEMO 쪽도 지우기로 하셨으면 모두 지운다. 제목이나 빈 쪽이 남지 않는다."""
    memo = [p('MEMO'), p('적을 곳')]
    book = laid(lay(tmp_path, title('1', '별빛 관찰', '하늘부'), p('본다.'), p('적는다.'), *memo, title('2', '구름 기록', '숲부'), p('적는다.'), p('모은다.'), *memo), (0, 1, 4, 6, 9))
    _, failed, _ = apply.apply(book, plan([], [program('1', '별빛 관찰', '하늘부', '0/1-0/3'), program('2', '구름 기록', '숲부', '0/6-0/8')], [{'작업': '지우기', '위치': '0/4-0/5'}, {'작업': '지우기', '위치': '0/9-0/10'}]), True)
    assert not failed and [w[:3] for w in pages(book)] == ['앞', '1별빛', '2구름']
    book = laid(lay(tmp_path, box('하늘부'), title('1', '별빛 관찰'), p('본다.'), p('적는다.'), p('모은다.'), HIDE, *memo, box('숲부'), title('2', '숲길 걷기'), p('걷는다.'), p('쉰다.'), name='둘'), (0, 1, 2, 6, 9, 10))
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/8'), ('숲부', '0/9-0/12')], [program('1', '별빛 관찰', '하늘부', '0/2-0/6'), program('2', '숲길 걷기', '숲부', '0/10-0/12')], [{'작업': '지우기', '위치': '0/6-0/8'}]), True)
    assert not failed and [w[:3] for w in pages(book)] == ['앞', '하늘부', '1별빛', '숲부', '2숲길']


@pytest.mark.parametrize('to', ['하늘부', '숲부'], ids=['memo', 'appendix'])
def test_a_page_led_by_a_hidden_mark_keeps_it_when_programs_come_in(tmp_path, to):
    """쪽 감추기 문단으로 시작하는 MEMO와 부록 앞에 새 사업이나 옮긴 사업이 와도, 그 쪽은 감추기 문단과 함께 제 쪽에서 시작하고 빈 쪽이 생기지 않는다."""
    body = [box('하늘부'), title('1-1', '탐구하는 학교', '하늘부', 3), title('1-1-1', '별빛 관찰'), p('본다.'), p('적는다.'), title('1-1-2', '구름 기록'), p('본다.'), p('적는다.'), HIDE, p('MEMO'),
            box('숲부'), title('1-1', '탐구하는 학교', '숲부', 3), title('1-1-3', '숲길 걷기'), p('걷는다.'), p('쉰다.'), title('1-1-4', '텃밭 가꾸기'), p('심는다.'), p('거둔다.'), HIDE, p('부록', 2)]
    book = laid(lay(tmp_path, *body), (0, 1, 3, 6, 9, 11, 13, 16, 19))
    programs = [program('1-1-1', '별빛 관찰', '하늘부', '0/3-0/5', to, 제목묶음='0/2'), program('1-1-2', '구름 기록', '하늘부', '0/6-0/9', 제목묶음='0/2'), program('1-1-3', '숲길 걷기', '숲부', '0/13-0/15', 제목묶음='0/12'),
                program('1-1-4', '텃밭 가꾸기', '숲부', '0/16-0/19', to, 제목묶음='0/12'), program('1-1-5', '바람 재기', to, '')]
    new = {'사업': '1-1-5', '작업': '새 사업', '위치': to, '본문': [['0/3', '1-1-5 | 바람 재기 | 담당'], ['0/4', '잰다.']]}
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/10'), ('숲부', '0/11-0/19')], programs, [new]), True)
    assert not failed and '' not in pages(book) and [w for w in pages(book) if w in ('MEMO', '부록')] == ['MEMO', '부록']


def test_a_full_table_keeps_room_for_merged_cells_and_inner_tables(tmp_path):
    """쪽에 꼭 맞춘 표의 행을 낮출 때, 아래로 합친 칸의 글과 칸 안에 놓인 표가 들어갈 높이는 남긴다. 고치지도 않은 칸의 글이 잘리면 부서가 알아채기 어렵다."""
    def tall(q, *at):          # 한글이 적어 둔 줄의 자리
        return q.replace('<hp:lineseg textpos="0" vertpos="0" vertsize="1000"/>', ''.join(f'<hp:lineseg textpos="0" vertpos="{y}" vertsize="1000"/>' for y in at))

    inner = tbl([['월', '별 보기'], ['화', '구름 보기'], ['수', '바람 재기']], height=1500).replace('<hp:inMargin', '<hp:pos treatAsChar="0" vertOffset="0"/><hp:inMargin')
    rows = [['과제', '사업'], [tall(p('하늘을 살피는 학교'), *range(0, 14000, 1700)), '별빛 관찰'], [None, '구름 기록'], [None, '노을 그리기'], ['주간 활동', p(raw=inner)], *[['걷는 학교', f'숲길 {n}'] for n in range(4)]]
    book = lay(tmp_path, table(rows, spans={(1, 0): 3}, height=5000))
    ed, z = apply.Editor(book, plan([], []), '빨간'), outer_tables(book.tops(0)[1])[0]
    ed.grown[z] = [45000-5000, 0]          # 한 행을 넣어 5000이 늘었고 쪽에는 남은 자리가 없었다
    ed.slim()
    high = {at: int(tc.find(P+'cellSz').get('height')) for at, tc in cells_of(z).items()}
    assert int(z.find(P+'sz').get('height')) < 45000-5000 and high[1, 0] >= 8*1700+1000 and high[4, 1] >= 4500 and high[1, 0] == sum(high[r, 1] for r in (1, 2, 3))


def test_an_empty_first_cell_does_not_hide_the_column_number(tmp_path):
    """위에서 합쳐 내려온 칸 때문에 밀린 줄은, 첫 칸이 비었어도 그다음 글 앞에 열 번호를 적는다. 없으면 하나씩 잘못 세어 옆 칸을 고친다."""
    rows = [['과제', '사업', '횟수', '부서'], ['탐구하는 학교', '별빛 관찰', '3회', '하늘부'], [None, '', '5회', '바다부'], [None, '', '', '숲부']]
    said = readable(0, 1, lay(tmp_path, table(rows, spans={(1, 0): 3})).tops(0)[1], True)
    assert '⟨2열⟩5회' in said[2] and '⟨3열⟩숲부' in said[3]


def test_the_fixes_named_for_an_overflow_are_the_ones_that_made_it_longer(tmp_path):
    """넘친 사업에는 글을 내보낸 고침이 아니라 받은 고침을, 바로 위 묶음 제목을 늘린 고침까지 알린다. 엉뚱한 고침을 줄이면 쪽이 돌아오지 않는다."""
    book = lay(tmp_path, box('하늘부'), title('1-1', '탐구하는 학교', '하늘부', 3), title('1', '별빛 관찰'), p('밤하늘을 살핀 것을 기록장에 적는다.'), p('본다.'), title('2', '구름 기록'), p('적는다.'))
    fixes = [{'사업': '1', '작업': '옮기기', '위치': '0/4', '뒤에': '0/7'}, {'사업': '1', '작업': '넣기', '위치': '0/5', '바꿀': '별자리 이름을 찾는다.'}, {'사업': '1', '작업': '바꾸기', '위치': '0/2', '지금': '탐구', '바꿀': '묻고 탐구'}]
    _, failed, record = apply.apply(book, plan([('하늘부', '0/1-0/7')], [program('1', '별빛 관찰', '하늘부', '0/3-0/5', 제목묶음='0/2'), program('2', '구름 기록', '하늘부', '0/6-0/7')], fixes), True)
    assert not failed and hwp.lengthened(record, '1') == [2, 3] and hwp.lengthened(record, '2') == [1]


def test_only_the_fixes_on_the_page_that_overflowed_are_named(tmp_path, monkeypatch, capsys):
    """두 쪽짜리 사업의 둘째 쪽이 넘쳤으면 그 쪽에 든 고침만 알린다. 자리가 남는 첫 쪽의 고침을 줄여도 넘친 쪽은 그대로다."""
    monkeypatch.setattr(hwp, 'hangul', lambda job, *args, seconds=180: paged(*args))          # 한글 대신 한 쪽에 11줄씩 나눈다
    body = [turned(title('1', '별빛 관찰')), *map(p, '가나다'), turned(p('세부 계획')), *map(p, '가나다라마바사아자차')]
    said, *_ = fitted(tmp_path, capsys, body, {'1': '0/2-0/16'}, [{**added('0/4', 3), '순번': 1}, {**added('0/16', 2), '순번': 2}])
    assert '글을 늘린 고침은 2번입니다.' in said


@pytest.fixture
def carry_on(tmp_path, monkeypatch):
    """칸 맞추기까지 마친 자리에서 again.py를 이어 부르는 함수. 한글로 한 일들을 돌려주고, stop에서는 한글이 뜨지 않는다."""
    for name in ('표.json', '판정.json', 'v02_반영.hwpx', 'v02_칸맞춤.hwpx', 'v02_칸맞춤.기록.json'):
        save_json(tmp_path/name, {})
    monkeypatch.setattr(split, 'main', lambda argv: Path(argv[1]).mkdir())

    def go(*more, stop=''):
        done = []

        def hangul(argv):
            done.append(argv[0])
            if argv[0] == 'image':
                Path(argv[3]).mkdir(exist_ok=True)          # 진짜 도구도 한글을 부르기 전에 폴더부터 만든다
            if argv[0] == stop:
                raise hwp.NoHangul('한글이 뜨지 않습니다.')

        monkeypatch.setattr(hwp, 'main', hangul)
        with pytest.raises(hwp.NoHangul) if stop else nullcontext():
            again.main([str(tmp_path/'표.json'), '계획서.hwpx', '주요업무.pdf', '--to', str(tmp_path/'v02'), '--parts', str(tmp_path/'판정.json'), '--go', *more])
        return done
    return go


def test_a_command_that_stopped_goes_on_from_that_step(carry_on, tmp_path):
    """한글이 뜨지 않아 멈춘 명령을 그대로 다시 하면 그 단계부터 잇는다. 그림 폴더가 있다고 다 뽑은 것이 아니고, 새로 나눈 부서 파일은 다시 열어 본다."""
    assert carry_on('--image', stop='image') == ['check', 'image'] and carry_on('--image') == ['image']
    with pytest.raises(Problem, match='이미 있습니다'):          # 다 된 것을 또 하지는 않는다
        carry_on('--image')
    (tmp_path/'v02_부서파일').rmdir()
    assert carry_on(stop='check') == ['check'] and carry_on() == ['check']


# ── 따라 고치기 ──
SKY, WOOD = ['별빛 관찰하기', '구름 기록하기', '새소리 듣기'], ['숲길 걷기 활동', '텃밭 가꾸기 활동', '나무 이름표 달기']
HEAD = ['과제', '사업', '부서']


def listed(code, names):
    """한 칸에 줄마다 적은 사업들"""
    return cell(*(f'▸{code}-{n}. {s}' for n, s in enumerate(names, 1)))


def front_after(tmp_path, front, move='', cut='', born=()):
    """하늘부와 숲부에 사업이 셋씩인 계획서에서 move는 숲부로 옮기고, cut은 다른 사업에 합치고, born(번호, 이름, 부서)은 새로 넣었을 때의 (앞쪽 표의 줄들, 직접 볼 곳)"""
    body, programs, fixes = [first('앞'), table([HEAD, *front])], [], []
    for dept, code, names in (('하늘부', '1-1-1', SKY), ('숲부', '2-1-1', WOOD)):
        body.append(box(dept))
        for n, s in enumerate(names, 1):
            where = f'0/{len(body)}-0/{len(body)+1}'
            programs.append(program(f'{code}-{n}', s, dept, where, '숲부'*(s == move)))
            fixes += [{'사업': f'{code}-{n}', '작업': '지우기', '위치': where}]*(s == cut)
            body += [title(f'{code}-{n}', s), p('한다.')]
    if born:
        programs.append(program(*born, ''))
        fixes.append(new_program(*born[:2], {'하늘부': '0/4', '숲부': '0/11'}[born[2]]))
    src, t = write(tmp_path/'글.hwpx', [[*body, p('부록', 2)]]), plan([('하늘부', '0/2-0/8'), ('숲부', '0/9-0/15')], programs, fixes)
    made, left = follow.Follow(t, Book(src), *follow.orders(t, src)).run()
    assert len({r['위치'] for r in made}) == len(made)          # 한 칸을 두 번 고치라고 적으면 뒤의 것이 이긴다
    _, failed, _ = apply.apply(book := Book(src), {**t, '고침': [*t['고침'], *made]}, True)
    assert not failed
    return rows_of(outer_tables(book.tops(0)[1])[0])[1:], ' '.join(left)


TOGETHER = [['1-1-1. 살피는 학교', listed('1-1-1', SKY), '하늘부'], ['2-1-1. 걷는 학교', listed('2-1-1', WOOD), '숲부']]          # 한 칸에 사업을 줄마다, 부서는 한 번만
BY_LINE = [['1-1-1. 살피는 학교', listed('1-1-1', SKY), cell(*['하늘부']*3)], ['2-1-1. 걷는 학교', f'▸2-1-1-1. {WOOD[0]}', '숲부'], ['2-1-1. 가꾸는 학교', cell(f'▸2-1-1-2. {WOOD[1]}', f'▸2-1-1-3. {WOOD[2]}'), cell('숲부', '숲부')]]          # 부서도 줄마다
MIXED = [*([f'1-1-{n}. 과제 {n}', f'▸1-1-1-{n}. {s}', '하늘부'] for n, s in enumerate(SKY, 1)), ['2-1-1. 걷는 학교', listed('2-1-1', WOOD), cell(*['숲부']*3)]]          # 사업이 여럿인 행만 부서를 줄마다


@pytest.mark.parametrize('front', [TOGETHER, [TOGETHER[0], *([f'2-1-1. {w} 학교', f'▸2-1-1-{n}. {s}', '숲부'] for n, (w, s) in enumerate(zip(('걷는', '가꾸는', '돌보는'), WOOD), 1))]], ids=['line', 'row'])
def test_a_new_program_is_not_seated_below_a_line_that_goes_away(tmp_path, front):
    """합치거나 없앤 사업의 줄을 새 사업의 바로 위 줄로 삼으면 함께 사라진다. 앞쪽 표에 남거나, 자리를 정하지 못했다고 알린다."""
    rows, left = front_after(tmp_path, front, cut=WOOD[2], born=('2-1-1-4', '맨발 산책 동아리', '숲부'))
    assert '맨발 산책 동아리' in str(rows)+left and WOOD[2] not in str(rows)


@pytest.mark.parametrize('front, change, row, want', [
    (BY_LINE, dict(move=SKY[2], cut=SKY[1]), 0, '하늘부/숲부'),
    (BY_LINE, dict(move=SKY[2], cut=SKY[1], born=('1-1-1-4', '하늘 살피기 동아리', '하늘부')), 0, '하늘부/숲부/하늘부'),
    (BY_LINE, dict(move=SKY[2], born=('1-1-1-4', '하늘 살피기 동아리', '하늘부')), 0, '하늘부/하늘부/숲부/하늘부'),
    (MIXED, dict(move=SKY[2]), 2, '숲부')])
def test_departments_written_line_by_line_follow_their_programs(tmp_path, front, change, row, want):
    """사업과 부서를 줄마다 나란히 적은 칸에서 사업이 빠지고 옮기고 들어와도, 줄마다 그 사업이 결국 맡을 부서가 적힌다."""
    rows, _ = front_after(tmp_path, front, **change)
    assert rows[row][2] == want and rows[row][1].count('/') == want.count('/')


@pytest.mark.parametrize('front', [
    table([HEAD, ['1-1-1. 살피는 학교', cell('▸1-1-1-1. 별빛 관찰하기', '▸1-1-1-3. 새소리 듣기'), '하늘부'], ['2-1-1. 걷는 학교', '▸2-1-1-1. 숲길 걷기 활동', '숲부']]),
    table([HEAD, ['1-1-1. 살피는 학교', '1-1-1-1. 별빛 관찰하기', '하늘부'], [None, '1-1-1-3. 새소리 듣기', None], ['2-1-1. 걷는 학교', '2-1-1-1. 숲길 걷기 활동', '숲부']], spans={(1, 0): 2, (1, 2): 2})], ids=['line', 'row'])
def test_a_new_program_is_not_written_beside_another_department(tmp_path, front):
    """새 사업이 들어갈 줄의 부서 칸이 다른 부서의 것이면, 한 줄을 더하든 행을 넣든 그 칸에 넣지 않고 직접 볼 곳에 알린다."""
    body = [first('앞'), front, box('하늘부'), title('1-1-1-1', '별빛 관찰하기'), p('본다.'), title('1-1-1-3', '새소리 듣기'), p('듣는다.'), box('숲부'), title('2-1-1-1', '숲길 걷기 활동'), p('걷는다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰하기', '하늘부', '0/3-0/4'), program('1-1-1-3', '새소리 듣기', '하늘부', '0/5-0/6'), program('2-1-1-1', '숲길 걷기 활동', '숲부', '0/8-0/9'), program('1-1-1-2', '숲속 별자리 이야기', '숲부', '')]
    tables, _, left = followed(tmp_path, body, [('하늘부', '0/2-0/6'), ('숲부', '0/7-0/9')], programs, [new_program('1-1-1-2', '숲속 별자리 이야기', '0/9')])
    assert '숲속 별자리 이야기' not in str(tables[0]) and '숲속 별자리 이야기' in left


@pytest.mark.parametrize('one', [
    lambda n, name: p(raw=tbl([[f'{n}', name]], 1)+tbl([['때', '횟수'], ['봄', f'{n}']])),          # 제목 표와 본문 표가 한 문단에
    lambda n, name: table([[p(f'{n}', 3), p(name, 3)], ['연간 횟수', f'{n}']])], ids=['paragraph', 'table'])          # 사업마다 표 하나, 첫 행이 제목
def test_only_the_number_in_the_title_is_renumbered(tmp_path, one):
    """부서마다 1부터 매긴 번호를 이을 때 제목의 번호만 고친다. 제목과 함께 놓인 본문 표의 '횟수 1'은 번호가 아니다."""
    body = [first('앞'), box('하늘부'), one(1, '별빛 관찰하기'), p('본다.'), one(2, '구름 기록하기'), p('적는다.'), box('숲부'), one(1, '숲길 걷기 활동'), p('걷는다.'), p('부록', 2)]
    programs = [program('하늘부 1', '별빛 관찰하기', '하늘부', '0/2-0/3', '숲부'), program('하늘부 2', '구름 기록하기', '하늘부', '0/4-0/5'), program('숲부 1', '숲길 걷기 활동', '숲부', '0/7-0/8')]
    tables, heads, _ = followed(tmp_path, body, [('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')], programs)
    assert (heads or [g[0] for g in tables]) == [['1', '구름 기록하기'], ['1', '숲길 걷기 활동'], ['2', '별빛 관찰하기']] and [g[-1][1] for g in tables] == ['2', '1', '1']


def similar(tmp_path, front, listing, names, move):
    """하늘부 표지에 목록(listing)이 있는 계획서에서 move를 숲부로 옮긴 뒤의 (앞쪽 표, 목록, 직접 볼 곳)"""
    body = [first('앞'), table([['사업', '부서'], *[[s, '하늘부'] for s in front], ['숲길 걷기 활동', '숲부']]), box('하늘부'), table(listing), *(q for s in names for q in (title('', s), p('한다.'))), box('숲부'), title('', '숲길 걷기 활동'), p('걷는다.'), p('부록', 2)]
    at = 4+2*len(names)
    programs = [program(f'하늘부 {n}', s, '하늘부', f'0/{2+2*n}-0/{3+2*n}', '숲부'*(s == move)) for n, s in enumerate(names, 1)]+[program('숲부 1', '숲길 걷기 활동', '숲부', f'0/{at+1}-0/{at+2}')]
    tables, _, left = followed(tmp_path, body, [('하늘부', f'0/2-0/{at-1}'), ('숲부', f'0/{at}-0/{at+2}')], programs)
    return tables[0], tables[1], left


def test_a_line_that_is_only_similar_is_left_and_counted(tmp_path):
    """'○○교육'을 옮겨도 표에만 있는 '○○교육 주간'은 다른 일이라 지우거나 부서를 바꾸지 않는다. 빼지 않고 알린 줄을 번호에서 빼면 목록이 1, 2, 2가 된다."""
    names, near = ['우산 쓰기 안전교육', '또래 상담 운영', '별빛 관찰하기'], '우산 쓰기 안전교육 주간'
    front, listing, _ = similar(tmp_path, [names[0], near, *names[1:]], [['과제', '교육 활동'], ['생활', cell('▸'+names[0], '▸'+near, '▸'+names[1])], ['탐구', '▸'+names[2]]], names, names[0])
    assert front[1:3] == [[names[0], '숲부'], [near, '하늘부']] and listing[1][1] == f'▸{near}/▸{names[1]}'
    names, near = ['별빛 관찰하기', '학생 자율 동아리 지원', '구름 기록하기'], '학생 자율 동아리 활동 지원'
    (tmp_path/'글.hwpx').unlink()
    _, listing, left = similar(tmp_path, names, [['번호', '교육 활동'], ['1', names[0]], ['2', near], ['3', names[2]]], names, names[1])
    assert [r[0] for r in listing[1:]] == ['1', '2', '3'] and near in left


# ── 찾아 주는 것 ──
@pytest.mark.parametrize('extra', [[], [p('1) 본다.'), p('2) 적는다.'), p('2) 나눈다.')]], ids=['even', 'uneven'])
def test_a_range_may_run_over_several_sections(tmp_path, capsys, extra):
    """부서마다 구역이 다른 계획서도 '--range 1/0-2/1'로 끝까지 본다. 같은 파일에 다시 적을 수 있고, 범위 밖에서 전에 찾은 것은 남는다."""
    src = write(tmp_path/'글.hwpx', [[first('2027학년도 앞'), p('조회 3. 8.(화)')], [first('하늘부'), p('별빛 관찰 4. 6.(월)'), *extra], [first('숲부'), p('숲길 걷기 5. 13.(수)')]])
    for more in ((), ('--range', '1/0-2/1'), ('--range', '1/0-2/1')):
        proof.main([str(src), '--year', '2027', '--add', str(tmp_path/'날짜.json'), *more])
        said = capsys.readouterr().out
    assert [r['위치'] for r in json.loads((tmp_path/'날짜.json').read_text(encoding='utf-8'))['고침']] == ['0/1', '1/1', '2/1'] and ("다음에 '2) 나눈다.'" in said) == bool(extra)


def chart_says(tmp_path, chart, sheets=False):
    """업무분장표(chart)를 별빛 관찰(하늘부)과 숲길 걷기(숲부)에 견준 말. sheets면 따로 받은 엑셀이다."""
    from openpyxl import Workbook
    wb, t = Workbook(), plan([], [program('1', '별빛 관찰', '하늘부', '0/1-0/2'), program('2', '숲길 걷기', '숲부', '0/3-0/4')])
    for row in chart:
        wb.active.append(row)
    wb.save(tmp_path/'분장.xlsx')
    book = lay(tmp_path, title('1', '별빛 관찰'), p('본다.'), title('2', '숲길 걷기'), p('걷는다.'), *([] if sheets else [table(chart)]))
    return ' '.join(duties.rows(book, t, str(tmp_path/'분장.xlsx') if sheets else '0/5'))


OTHERS = '다른 부서의 사업인 것'


@pytest.mark.parametrize('sheets, chart, seen, unseen', [
    (False, [['담당자', '업무 내용', '협조 부서'], ['부장', '별빛 관찰 운영', '숲부'], ['계원', '숲길 걷기 운영', '하늘부']], [], [OTHERS]),
    (False, [['시기', '영역', '연수 이름', '담당 부서'], ['3월', '별빛 관찰', '망원경 다루기 실습 연수', '숲부'], ['4월', '숲길 걷기', '나무 도감 만들기 연수', '하늘부']], [], [OTHERS]),
    (True, [['연번', '부서', '담당자', '담당 업무'], ['1', '하늘부', '김하늘', '별빛 관찰 운영'], ['2', None, '이바다', '숲길 걷기 운영'], ['3', None, '김하늘', '공문서 관리 김하늘'], ['4', '숲부', '이바다', '소화기 점검']],
     [f'하늘부의 일인데 {OTHERS} 1개: 숲길 걷기 운영', '공문서 관리', '소화기 점검'], ['김하늘'])], ids=['helper', 'label', 'sheet'])
def test_a_duty_chart_is_read_as_it_was_written(tmp_path, sheets, chart, seen, unseen):
    """협조 부서와 영역 이름표만 보고 멀쩡한 사업을 다른 부서의 것이라고 하지 않는다. 부서를 첫 줄에만 적은 엑셀도 끝줄까지 읽고, '공문서'나 '소화기'가 아니라 사람 이름만 가린다."""
    said = chart_says(tmp_path, chart, sheets)
    assert all(w in said for w in seen) and not any(w in said for w in unseen)


def missed(tmp_path, front, names, lost=(), file='글'):
    """앞쪽(front) 다음에 하늘부의 사업 names가 이어지는 계획서에서 (사업으로 잡히지 않았다고 알린 이름, 앞쪽 표에 없다고 알린 사업). lost는 제목 모양이 달라 사업으로 잡히지 않은 것이다."""
    at, body, programs = len(front)+1, [*front, box('하늘부')], []
    for s in names:
        if s not in lost:
            programs.append(program('', s, '하늘부', f'0/{len(body)+1}-0/{len(body)+2}'))
        body += [p(s, 1) if s in lost else title('', s), p('한다.')]
    book, t = lay(tmp_path, *body, name=file), plan([('하늘부', f'0/{at}-0/{len(body)}')], programs)
    return outline.unlisted(book, t), [x['이름'] for *_, some in outline.left_out(book, t) for x, _ in some]


NAMES = ['별빛 관찰하기', '구름 기록하기', '학생 자치 활동', '새소리 듣기', '안전교육 계획', '숲길 걷기 교실']


def test_only_programs_the_map_missed_are_told(tmp_path):
    """표지 글상자의 이름이 '활동', '계획'으로 끝나도, 앞쪽 표의 '1. 과제' 아래에 글머리 없이 적혀 있어도 사업으로 잡히지 않은 것은 알린다. 제목 행이 없는 표의 첫 행은 표에 있는 사업이다."""
    boxed = p(raw='<hp:rect><hp:drawText><hp:subList>'+cell(*(f'▸ {s}' for s in NAMES))+'</hp:subList></hp:drawText></hp:rect>')
    assert missed(tmp_path, [boxed], NAMES, (NAMES[2], NAMES[4]))[0] == ['[0/1] 학생자치활동', '[0/1] 안전교육계획']
    front = table([['정책 방향', '추진 과제와 세부 사업'], ['방향 1', cell('1. 살피는 학교', *NAMES[:3])], ['방향 2', cell('2. 걷는 학교', *NAMES[3:])]])
    assert '[0/1] 새소리듣기' in missed(tmp_path, [front], NAMES, [NAMES[3]], '둘')[0]
    groups = [['아침 독서 활동', '도서관 이용 교육', '작가와의 만남', '시 낭송 교실'], ['학생 자치 활동', '또래 상담 동아리', '친구사랑 주간', '숲속 음악회']]
    assert missed(tmp_path, [table([[s, '하늘부', '9'] for s in some]) for some in groups], sum(groups, []), file='셋')[1] == []


# ── 답을 읽는 말 ──
ANSWERS = {
    '따름': '네|넵!|예 좋습니다|승인|승인합니다|좋아요|OK|ㅇㅇ|추천대로|네, 추천대로 해 주세요|동의합니다|찬성|네 그대로 진행해 주세요|네, 그렇게 합시다|바다부로 옮긴다',
    '다름': '옮겨 주세요|바다부로 옮겨주세요|네, 바다부로 옮겨 주세요. 감사합니다|옮깁시다|안 옮깁니다|못 옮깁니다|옮길 필요 없습니다|옮기는 것은 반대입니다|옮기기 어렵습니다|싫습니다|그대로 둡니다|네, 그대로 두세요|지금처럼 하늘부|하늘부에 두세요|옮기지 마세요'
            '|바다부 말고 하늘부로|이번에는 빼 주세요|네, 그런데 3월부터|그대로|합시다|네, 합시다|네, 하던 대로 합시다|네, 원래대로 합시다|네, 지금 부서에서 합시다|교감선생님과 의논|글쎄요|일단 바다부로 옮겨 봅시다|바다부로 옮길까요?|네?|나중에 정함|바다부 부장님이 좋다고 하면 옮겨요'}


@pytest.mark.parametrize('want, said', [(want, s) for want, some in ANSWERS.items() for s in some.split('|')])
def test_a_refusal_is_never_read_as_a_yes(want, said):
    """'옮기기 어렵습니다'에도 추천의 낱말이 들어 있고, '네, 하던 대로 합시다'도 '네'로 시작한다. 승낙하는 말로만 된 답이라야 따르신 것으로 읽고, 나머지는 AI가 읽게 한다."""
    assert sheet.stance({'물음': '별빛 관찰하기(1-1)를 바다부로 옮길까요?', '추천': '바다부로 옮긴다.', '답': said}) == want


@pytest.mark.parametrize('said, agreed', [
    *((s, True) for s in '승인|네|좋습니다|동의합니다|반영|승인합니다|○'.split('|')),
    *((s, False) for s in '합쳐 주세요|합칩시다|없애 주세요|숲부에서 합시다|숲부에서 진행해 주세요|이 사업은 합시다|없애지 못합니다|합치는 것 반대|합치기 어렵습니다|합치기 전에 한 번 더 봅시다|살려 주세요|합치지 말고 두세요|빼 주세요|이건 남겨 주세요|고민 중|합칠까요?|안전부와 의논|합치면 안 됩니다|없애면 곤란합니다|합치자는 말이 있었나요|부장회의에서 정함|그대로|그대로 두기|나중에 봅시다|음…'.split('|'))])
def test_words_beside_a_program_to_merge(said, agreed):
    assert sheet.nods(said) == agreed


# ── 쪽을 통째로 지울 때 ──
def test_what_follows_a_removed_page_still_starts_its_own_page(tmp_path):
    """마지막 사업 뒤의 MEMO 쪽을 지워도 부록은 전처럼 새 쪽에서 시작한다. 쪽의 일부만 지웠으면 쪽 나눔을 넣지 않는다."""
    body = [title('1', '별빛 관찰', '하늘부'), p('본다.'), p('적는다.'), p('MEMO'), p('적을 곳'), p('부록', 2), p('연혁'), p('규정')]
    programs = [program('1', '별빛 관찰', '하늘부', '0/1-0/3')]
    book = laid(lay(tmp_path, *body), (0, 1, 4, 6))
    apply.apply(book, plan([], programs, [{'작업': '지우기', '위치': '0/4-0/5'}]), True)
    assert [w[:4] for w in pages(book)] == ['앞', '1별빛 ', '부록 연']
    book = laid(lay(tmp_path, *body, name='둘'), (0, 1, 4, 6))
    apply.apply(book, plan([], programs, [{'작업': '지우기', '위치': '0/7'}]), True)
    assert next(q for q in book.tops(0) if text(q) == '규정').get('pageBreak') == '0'


def test_a_hidden_mark_goes_with_the_page_it_opened(tmp_path):
    """쪽 감추기 문단은 읽기 파일에 나오지 않는다. 눈에 보이는 글과 표만 지우라고 적어도 감추기만 든 빈 쪽이 남지 않는다."""
    book = laid(lay(tmp_path, box('하늘부'), title('1', '별빛 관찰'), p('본다.'), p('적는다.'), p('모은다.'), HIDE, p('MEMO'), p('적을 곳'), box('숲부'), title('2', '숲길 걷기'), p('걷는다.'), p('쉰다.')), (0, 1, 2, 6, 9, 10))
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/8'), ('숲부', '0/9-0/12')], [program('1', '별빛 관찰', '하늘부', '0/2-0/6'), program('2', '숲길 걷기', '숲부', '0/10-0/12')], [{'작업': '지우기', '위치': '0/7-0/8'}]), True)
    assert not failed and [w[:3] for w in pages(book)] == ['앞', '하늘부', '1별빛', '숲부', '2숲길']


# ── 옮기면서 더 찾은 것 ──
def test_a_span_with_a_dot_only_at_its_end_is_not_a_number(tmp_path):
    assert not proof.misnumbered(lay(tmp_path, p('3. 2~3. 6. 적응 주간'), p('3. 9~3. 13. 상담 주간'))) and proof.misnumbered(lay(tmp_path, p('1. 2~3학년 체험'), p('3. 4~6학년 체험'), name='둘'))


@pytest.mark.parametrize('head', ['협조 부서', '협력 부서', '연계 부서'])
def test_a_helping_department_in_the_chart_does_not_own_the_work(tmp_path, head):
    said = chart_says(tmp_path, [['담당자', '업무 내용', head], ['부장', '별빛 관찰 운영', '숲부'], ['계원', '숲길 걷기 운영', '하늘부']])
    assert '다른 부서의 사업인 것' not in said


def test_a_front_table_with_departments_line_by_line_is_followed(tmp_path):
    rows, left = front_after(tmp_path, [['1-1-1. 살피는 학교', listed('1-1-1', SKY), cell(*['하늘부']*3)], ['2-1-1. 걷는 학교', listed('2-1-1', WOOD), cell(*['숲부']*3)]], cut=SKY[1])
    assert SKY[1] not in rows[0][1] and SKY[0] in rows[0][1] and rows[0][2].count('하늘부') == 2 and not left


def test_names_written_after_the_work_in_a_chart_file_are_hidden(tmp_path):
    """담당자 열 없이 일 뒤에 이름을 붙여 적은 엑셀. 한 줄뿐이면 '정수기'나 '안내문'일 수 있어 가리지 않는다."""
    rows = [['부서', '담당 업무'], ['하늘부', '유실물 보관함 관리 이바다'], ['하늘부', '교실 열쇠 관리 김하늘'], ['숲부', '화단 가꾸기 박구름'], ['숲부', '복도 정수기']]
    said = chart_says(tmp_path, rows, True)
    assert '이바다' not in said and '유실물 보관함 관리' in said


# ── 열 번째 검토 ──
@pytest.mark.parametrize('ask, said, to, told', [
    ('옮길까요', '바다부로 옮기지 말고 하늘부에 두세요', '바다부', True), ('옮길까요', '바다부는 이미 일이 많으니 하늘부에 두세요', '바다부', True), ('옮길까요', '바다부에서 맡기 어렵다고 합니다', '바다부', True),
    ('보낼까요', '아니요', '바다부', True), ('넘길까요', '나중에 정함', '바다부', True), ('옮길까요', '바다부 말고 안전부로', '안전부', False), ('옮길까요', '안전부로 옮겨 주세요', '안전부', False)])
def test_naming_the_department_while_saying_no_is_still_a_no(ask, said, to, told):
    """'숲부로 옮기지 말고'에도 숲부가 나온다. 답에 맞춰 이미 다른 부서로 고쳐 둔 것은 막지 않는다."""
    t = plan([('하늘부', '0/1-0/3'), ('바다부', '0/4-0/5'), ('안전부', '0/6-0/7')], [program('1-1-1-1', '별빛 관찰하기', '하늘부', '0/2-0/3', to)], [], [{'물음': f'별빛 관찰하기(1-1-1-1)를 바다부로 {ask}?', '추천': '바다부로 옮긴다.', '답': said}])
    assert (f'하늘부 → {to}' in sheet.against(t)[0]) == told


def test_words_written_beside_a_row_outlive_the_next_merge(tmp_path, capsys):
    """'이건 하지 말죠'라고 적으신 줄은, 다른 줄을 고쳐 다시 합친 뒤 바뀐 것만 승인하실 때 휩쓸리지 않는다. 번호로 콕 집어 말씀하시면 풀린다."""
    t = plan([('하늘부', '0/1-0/4')], [program('1', '별빛 관찰', '하늘부', '0/2-0/4')], [{'사업': '1', '작업': '바꾸기', '위치': f'0/{n}', '지금': f'옛 글 {n}.', '바꿀': f'새 글 {n}.', '왜': '협의록', '갈래': '학교', '확인': ''} for n in (3, 4)])
    save_json(tmp_path/'표.json', t)
    wb = load_workbook(sheet.workbook(t, tmp_path/'표.xlsx', {}))
    ws = next(ws for ws in wb if ws.title.startswith('3'))
    ws.cell(2, 16).value, ws.cell(3, 13).value = '이건 하지 말죠', '승인'
    wb.save(tmp_path/'적으심.xlsx')
    call = lambda *said: sheet.main([str(tmp_path/'표.json'), *said])
    marks = lambda: [r['확인'] for r in json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['고침']]
    call('--marks', str(tmp_path/'적으심.xlsx'))
    save_json(tmp_path/'02.json', {'고침': [{'사업': '1', '작업': '넣기', '위치': '0/4', '바꿀': '더 넣는 글.', '왜': '협의록', '갈래': '학교'}]})
    save_json(tmp_path/'01.json', {'고침': [{k: v for k, v in r.items() if k not in ('확인', '순번')} for r in t['고침']]})
    call('--merge', str(tmp_path/'01.json'), str(tmp_path/'02.json'))
    call('--ok', '바뀐것')
    assert marks() == ['', '승인', '승인'] and '이건 하지 말죠' in capsys.readouterr().out
    call('--ok', '전부')
    assert marks()[0] == ''
    call('--ok', '고침1')
    assert marks() == ['승인']*3 and sheet.HELD not in json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))


@pytest.mark.parametrize('rows, spans, moved', [
    ([['하늘부', '1-1-1-2. 구름 기록하기'], ['숲부', '2-1-1-1. 숲길 걷기'], [None, '2-1-1-2. 나무 이름표 달기']], {(2, 0): 2}, ['1-1-1-2']),
    ([['하늘부', '1-1-1-1. 별빛 관찰'], [None, '1-1-1-2. 구름 기록하기'], ['숲부', '2-1-1-1. 숲길 걷기'], [None, '2-1-1-2. 나무 이름표 달기']], {(1, 0): 2, (3, 0): 2}, ['1-1-1-1', '1-1-1-2'])], ids=['one', 'two'])
def test_a_new_row_does_not_join_a_department_cell_that_is_changing(tmp_path, rows, spans, moved):
    """그 칸의 사업이 모두 옮겨 가 부서 칸이 바뀌면, 옛 부서의 새 사업은 그 칸에 이어지지 않고 제 칸을 갖는다."""
    body = [first('앞'), table([['부서', '사업'], *rows], spans=spans), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록하기'), p('적는다.'), box('숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.'), title('2-1-1-2', '나무 이름표 달기'), p('단다.'), p('부록', 2)]
    programs = [program(c, n, d, w, '숲부' if c in moved else '') for c, n, d, w in (('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4'), ('1-1-1-2', '구름 기록하기', '하늘부', '0/5-0/6'), ('2-1-1-1', '숲길 걷기', '숲부', '0/8-0/9'), ('2-1-1-2', '나무 이름표 달기', '숲부', '0/10-0/11'), ('1-1-1-3', '바람 지도 그리기', '하늘부', ''))]
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/2-0/6'), ('숲부', '0/7-0/11')], programs, [new_program('1-1-1-3', '바람 지도 그리기', '0/6')])
    home = ''
    for dept, name in tables[0][1:]:
        home = dept or home
        assert home == ('하늘부' if '바람 지도' in name else '숲부'), tables[0]


@pytest.mark.parametrize('old, new, moved, blocked', [
    ('다문화 이해교육을 연 2회 이상 실시한다.', '상호문화 이해교육을 연 2회 이상 실시한다.', '', False),          # 이름만 바꿨다
    ('다문화 이해교육을 연 2회 이상 실시한다.', '다문화 이해교육을 실시한다.', '', True),
    ('성희롱 예방교육을 연 1회 이상 한다.', '', '성희롱예방교육을 연 1회 이상 한다.', False),          # 띄어쓰기만 다르게 옮겨 적었다
    ('교직원 장애인식개선교육을 1시간 이상 한다.', '', '장애인식개선교육은 연 1회, 장애인학대 신고의무자 교육은 1시간 이상', True),          # 한 줄에 있는 다른 교육의 1시간이다
    ('장애이해교육 연 2시간 이상, 인권교육 연 2시간 이상을 한다.', '장애이해교육 연 2시간 이상을 한다.', '', True)])          # 같은 수라도 하나는 사라진다
def test_a_duty_under_a_new_name_has_not_vanished(tmp_path, old, new, moved, blocked):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p(new or '숲을 걷는다.'), p(moved or '별을 본다.')]]))
    row = {'작업': '바꾸기' if new else '지우기', '지금': old, '바꿀': new}
    assert bool(review.vanished_duties({1: [(old, old)]}, [(1, row)], book)[0]) == blocked


def test_an_approval_beside_a_merger_leaves_what_changed_since(tmp_path, capsys):
    """2-2 시트의 줄 옆에 '승인'이라고 적으셨어도, 엑셀을 드린 뒤에 바뀐 짝은 보신 적이 없는 글이다."""
    fixes = [{'사업': '1', '작업': '넣기', '위치': '0/3', '바꿀': '걸으며 나무마다 이름표를 만들어 단다.', '왜': '합친다', '갈래': '옮김', '확인': ''}, {'사업': '2', '작업': '지우기', '위치': '0/4-0/5', '지금': '나무마다 이름표를 만들어 단다.', '왜': '합친다', '갈래': '옮김', '확인': ''}]
    t = plan([('하늘부', '0/1-0/5')], [program('1', '숲길 걷기', '하늘부', '0/2-0/3'), program('2', '나무 이름표', '하늘부', '0/4-0/5', 판정='합치기')], fixes)
    save_json(tmp_path/'표.json', t)
    wb = load_workbook(sheet.workbook(t, tmp_path/'표.xlsx', {}))
    next(ws for ws in wb if ws.title.startswith('2-2')).cell(2, 8).value = '승인'
    wb.save(tmp_path/'적으심.xlsx')
    save_json(tmp_path/'표.json', {**t, sheet.UNSEEN: ['고침1']})
    sheet.main([str(tmp_path/'표.json'), '--marks', str(tmp_path/'적으심.xlsx')])
    assert [r['확인'] for r in json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['고침']] == ['', '승인'] and '보신 적이 없습니다' in capsys.readouterr().out


def test_a_moved_program_stays_out_of_the_next_cover_page(tmp_path):
    """다음 부서의 표지 쪽이 '쪽 감추기, 빈 줄, 표지'로 시작해도 옮겨 온 사업은 그 쪽 앞에 놓인다. 그 줄들은 앞 사업의 범위에 들어 있다."""
    top = lambda s: s.replace('pageBreak="0"', 'pageBreak="1"', 1)
    opener = [top(HIDE), p(), p()]
    body = [*opener, box('하늘부'), top(title('1', '별빛 관찰')), p('본다.'), top(title('2', '구름 기록')), p('적는다.'), *opener, box('숲부'), top(title('3', '숲길 걷기')), p('걷는다.'), *opener, box('바다부'), top(title('4', '물 아껴 쓰기')), p('아낀다.'), top(p('부록', 2)), p('연혁')]
    book = laid(lay(tmp_path, *body), (0, 1, 5, 7, 9, 13, 15, 19, 21))
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/4-0/11'), ('숲부', '0/12-0/17'), ('바다부', '0/18-0/20')],
                                          [program('1', '별빛 관찰', '하늘부', '0/5-0/6'), program('2', '구름 기록', '하늘부', '0/7-0/11', '숲부'), program('3', '숲길 걷기', '숲부', '0/13-0/17'), program('4', '물 아껴 쓰기', '바다부', '0/19-0/20')]), True)
    assert not failed and [w.strip()[:4] for w in pages(book)] == ['앞', '하늘부', '1별빛 ', '숲부', '3숲길 ', '2구름 ', '바다부', '4물 아', '부록 연']


def test_a_half_linked_list_says_which_number_is_left(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), *map(p, ('1) 본다.', '2) 적는다.', '3) 모은다.', '4) 나눈다.', '5) 전시한다.'))]]))
    before, origin = review.neighbors(book) if hasattr(review, 'neighbors') else {(a, b) for a, b in zip(*[[text(q) for q in book.tops(0)][k:] for k in (0, 1)], strict=False)}, {q: (0, i) for i, q in enumerate(book.tops(0))}
    fixes = [{'작업': '넣기', '위치': '0/2', '바꿀': '3) 그린다.'}, {'작업': '바꾸기', '위치': '0/3', '지금': '3) 모은다.', '바꿀': '4) 모은다.'}, {'작업': '바꾸기', '위치': '0/4', '지금': '4) 나눈다.', '바꿀': '5) 나눈다.'}]
    apply.apply(book, t := plan([], [], fixes), True)
    said, = review.renumbered(book, before, origin, sheet.numbered(t))
    assert '[0/5] 5) → 6)' in said and '고침 2, 3' in said


def test_a_question_without_a_tip_has_nothing_to_go_against():
    """추천이 없던 물음에 답하신 것을 '추천과 다르게'라고 하지 않는다. 답대로 고쳐 둔 고침도 빼라고 하지 않는다."""
    row = {'사업': '1', '작업': '바꾸기', '위치': '0/3', '지금': '학부모 상담주간을 5월에 연다.', '바꿀': '학부모 상담주간을 6월 둘째 주에 연다.', '확인': '승인', '갈래': '학교'}
    for tip in ('', '5월에 한다.'):
        t = plan([('하늘부', '0/1-0/3')], [program('1', '학부모 상담', '하늘부', '0/2-0/3')], [row], [{'물음': '학부모 상담주간을 몇 월에 할까요?', '추천': tip, '답': '6월 둘째 주'}])
        assert '찾지 못함' in sheet.against(t)[0] if tip else not sheet.against(t)
    t['고침'][0]['바꿀'] = '학부모 상담주간을 5월 첫째 주에 연다.'
    assert '고침 1' in sheet.against(t)[0]


def test_three_part_program_numbers_are_not_office_tasks(tmp_path):
    codes, tasks = ['1-1-1', '1-1-2', '1-2-1', '1-2-2'], ['1-1-1', '1-1-2', '1-2-1', '1-3-1']
    names = ['별빛 관찰', '구름 기록', '숲길 걷기', '나무 이름표']
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['번호', '사업', '부서'], *([c, n, '하늘부'] for c, n in zip(codes, names, strict=True))]), box('하늘부'), *(w for c, n in zip(codes, names, strict=True) for w in (title(c, n), p('한다.')))]]))
    t = plan([('하늘부', '0/2-0/10')], [program(c, n, '하늘부', f'0/{3+2*k}-0/{4+2*k}', 과제=[z]) for k, (c, n, z) in enumerate(zip(codes, names, tasks, strict=True))])
    assert not sheet.strayed(t, book, {q: (0, i) for i, q in enumerate(book.tops(0))})


def test_small_words_are_read_with_their_neighbors():
    from hwpx import elsewhere
    assert not sheet.unproved({'사업': [{'번호': '1', '이름': '별빛 관찰', '이유': '업무분장표와 앞쪽 표의 담당이 모두 하늘부로 같다.'}]})
    assert all(elsewhere(w, '생활안전부', ['생활안전부'], True) for w in ('전문상담교사', '초등보건교사', '학교 사서')) and not elsewhere('생활안전부 상담 담당', '생활안전부', ['생활안전부'], True)
    kept = {'고침': [{'사업': '하늘부 1', '작업': '바꾸기', '바꿀': '밤하늘을 두 번 본다.', '왜': '협의록'}]}
    asked = lambda said: review.closed({**kept, '살필것': [{'무엇': '도서관 책장을 새로 놓아 달라', '어디서': '협의록', '결정': said}]})
    assert asked('고침(하늘부 12에 한 줄 넣음)') and not asked('고침(하늘부 1에 한 줄 넣음)')


@pytest.mark.parametrize('one_cell', [False, True])
def test_the_first_program_may_be_replaced_by_a_new_first(tmp_path, one_cell):
    """부서의 첫 사업이 나가고 새 사업이 그 자리에 들어오면 표지 목록에서도 첫 줄이다."""
    names = ['1. 별빛 관찰하기', '2. 구름 기록하기', '3. 새소리 듣기']
    front = table([['사업', '담당'], [cell(*names), '가']]) if one_cell else table([['사업', '담당'], *([n, '가'] for n in names)])
    body = [first('앞'), box('하늘부'), front, title('1', '별빛 관찰하기'), p('본다.'), title('2', '구름 기록하기'), p('적는다.'), title('3', '새소리 듣기'), p('듣는다.'), box('숲부'), title('1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [program('하늘부 1', '별빛 관찰하기', '하늘부', '0/3-0/4', '숲부'), program('하늘부 2', '구름 기록하기', '하늘부', '0/5-0/6'), program('하늘부 3', '새소리 듣기', '하늘부', '0/7-0/8'), program('숲부 1', '숲길 걷기', '숲부', '0/10-0/11'), program('하늘부 4', '바람 지도 그리기', '하늘부', '')]
    new = {'사업': '하늘부 4', '작업': '새 사업', '위치': '0/2', '본문': [['0/5', '1 | 바람 지도 그리기 | 담당 확인'], ['0/6', '그린다.']]}
    tables, _, _ = followed(tmp_path, body, [('하늘부', '0/1-0/8'), ('숲부', '0/9-0/11')], programs, [new])
    said = tables[0][1][0].split('/') if one_cell else [r[0] for r in tables[0][1:]]
    assert said == ['1. 바람 지도 그리기', '2. 구름 기록하기', '3. 새소리 듣기']


# ── 12회전에서 나온 것 ──
def test_a_copied_program_takes_the_number_of_its_new_place(tmp_path):
    """앞장의 특색사업을 부서 계획에 베껴 실을 때, 제목의 번호와 담당을 받는 부서의 것으로 적는다. 앞장의 글은 그대로다."""
    body = [first('앞'), title('8', '숲속 학교', '앞장 담당'), p('숲에서 배운다.'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), p('부록', 2)]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/3-0/5')], [program('1', '별빛 관찰', '하늘부', '0/4-0/5')], [{'사업': '', '작업': '베끼기', '위치': '0/1-0/2', '뒤에': '0/5', '바꿀': '2 | 숲속 학교 | 담당 확인'}]), True)
    assert not failed and [' '.join(cell_text(tc, '') for tc in q.iter(P+'tc')) or text(q) for q in book.tops(0)] == ['앞', '8 숲속 학교 앞장 담당', '숲에서 배운다.', '하늘부', '1 별빛 관찰 담당', '본다.', '2 숲속 학교 담당 확인', '숲에서 배운다.', '부록']


def test_one_wrong_address_does_not_hide_the_rest(tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('숲을 걷는다.'), table([['가', '나'], ['다', '라']])]])
    outline.main([str(src), '--show', '0/1#0', '0/2#0:1', '0/1'])
    out = capsys.readouterr().out
    assert '표가 없습니다' in out and '0/2#0:1,0  다' in out and '숲을 걷는다.' in out
    with pytest.raises(Problem):
        outline.main([str(src), '--show', '0/1#0'])


def test_nothing_changed_since_the_last_workbook_is_said(tmp_path, capsys):
    save_json(tmp_path/'표.json', {**plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3')], [{'사업': '1', '작업': '바꾸기', '위치': '0/3', '지금': '본다.', '바꿀': '함께 본다.', '갈래': '학교', '확인': ''}]), sheet.UNSEEN: []})
    sheet.main([str(tmp_path/'표.json'), '--ok', '바뀐것'])
    out = capsys.readouterr().out
    assert '바뀐 것이 없습니다' in out and '확인이 빈 것: 고침1' in out


def test_a_task_name_from_the_old_department_is_told(tmp_path):
    """부서마다 과제 이름이 다른 학교에서, 옮긴 사업의 줄에 옛 부서의 과제 이름을 적었으면 알린다."""
    sky, wood = table([['과제명', '실행 방법'], ['하늘을 여는 교육', '별빛 관찰하기'], [None, '구름 기록하기']], spans={(1, 0): 2}), table([['과제명', '실행 방법'], ['숲을 걷는 교육', '숲길 걷기']])
    body = [first('앞'), box('하늘부'), sky, title('1', '별빛 관찰하기'), p('본다.'), title('2', '구름 기록하기'), p('적는다.'), box('숲부'), wood, title('1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    _, _, left = followed(tmp_path, body, [('하늘부', '0/1-0/6'), ('숲부', '0/7-0/10')], [program('하늘부 1', '별빛 관찰하기', '하늘부', '0/3-0/4'), program('하늘부 2', '구름 기록하기', '하늘부', '0/5-0/6', '숲부'), program('숲부 1', '숲길 걷기', '숲부', '0/9-0/10')])
    assert "옛 부서 목록의 '하늘을 여는 교육'" in left and '숲을 걷는 교육' in left


# ── 열 번째 검토의 나머지 ──
def test_names_beside_other_words_in_a_chart_file_are_hidden(tmp_path):
    rows = [['부서', '담당 업무'], ['하늘부', '유실물 관리: 정노을'], ['하늘부', '교무 박구름'], ['숲부', '김하늘 외 2명'], ['숲부', '화단 가꾸기 이바다(3-1)'], ['숲부', '복도 정수기 관리']]
    said = chart_says(tmp_path, rows, True)
    assert not any(n in said for n in ('정노을', '박구름', '김하늘', '이바다'))


@pytest.mark.parametrize('rows', [
    [['협의 내용', '관련 부서'], ['숲길 걷기 운영', '하늘부'], ['별빛 관찰 운영', '하늘부'], ['텃밭 가꾸기 지도', '숲부']],          # 부서를 적은 열이 그것뿐이다
    [['연수 이름', '연수 내용', '담당 부서'], ['숲길 걷기 연수', '나무와 풀을 살피며 관찰 일지를 쓰는 방법 익히기', '하늘부'], ['별빛 관찰 연수', '망원경을 다루고 별자리를 찾는 방법 익히기', '하늘부']]], ids=['only', 'named'])
def test_other_charts_of_work_are_read(tmp_path, rows):
    said = chart_says(tmp_path, rows)
    assert '다른 부서의 사업인 것' in said and '숲길 걷기' in said


def test_a_product_inside_a_sum_is_not_a_wrong_price(tmp_path):
    right = ['강사비: 첫 시간 100,000원 + 초과 50,000원 × 2시간 = 200,000원', '강사비 40,000원 × 2시간 + 30,000원 × 3시간 = 170,000원', '남는 예산: 1,500,000원 - 30,000원 × 5회 = 1,350,000원']
    assert [w[0] for w in proof.slips(lay(tmp_path, *map(p, right), p('간식비 2,000원 × 25명 × 2회 = 90,000원')), None)] == ['0/4']


@pytest.mark.parametrize('who, rename, want', [
    ('하늘부장', {}, '숲부장'), ('하늘부장', {'숲부': '숲생태부'}, '숲생태부장'), ('하늘부장', {'하늘부': '하늘연구부'}, '숲부장'), ('하늘부, 숲부', {}, '숲부'), ('숲부·하늘부', {}, '숲부')])
def test_the_title_of_a_moved_program_names_its_new_department(tmp_path, who, rename, want):
    """이름을 이번에 바꾸는 부서면 바뀐 이름을 적는다. 두 부서를 함께 적은 칸에서는 옛 부서만 뺀다. 제목과 한 문단에 든 본문의 표는 건드리지 않는다."""
    head = p(raw=tbl([['1', '별빛 관찰', who]], 1)+tbl([['활동', '주관', '협조'], ['별자리 찾기', '숲부', '하늘부']]))
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), head, p('본다.'), title('2', '구름 기록', '하늘부장'), p('적는다.'), box('숲부'), title('3', '숲길 걷기', '숲부장'), p('걷는다.')]]))
    fixes = [{'작업': '모두 바꾸기', '위치': '0/1' if a == '하늘부' else '0/6', '지금': a, '바꿀': b, '갈래': '이름'} for a, b in rename.items()] if rename else []
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', '숲부'), program('2', '구름 기록', '하늘부', '0/4-0/5'), program('3', '숲길 걷기', '숲부', '0/7-0/8')], [{**f, '위치': '전체'} for f in fixes]), True)
    moved = next(q for q in book.tops(0) if '별빛 관찰' in text(q))
    first_, second = outer_tables(moved)
    assert not failed and rows_of(first_)[0][2] == want
    assert rename or rows_of(second)[1] == ['별자리 찾기', '숲부', '하늘부']


def test_a_new_row_gets_one_department_even_if_the_cells_list_many(tmp_path):
    """부서를 줄마다 적은 총괄표에 새 과제의 줄을 넣을 때, 다른 줄의 부서들을 이어 적지 않는다."""
    rows, _ = front_after(tmp_path, [['1-1-1. 살피는 학교', listed('1-1-1', SKY), cell(*['하늘부']*3)], ['2-1-1. 걷는 학교', listed('2-1-1', WOOD), cell(*['숲부']*3)]], born=('1-1-2-1', '바람 지도 그리기', '하늘부'))
    assert [r[2] for r in rows if '바람 지도' in r[1]] in ([], ['하늘부']), rows


# ── 표지가 없는 학교에서 나온 것 ──
@pytest.mark.parametrize('name, gap', [('숲', 11), ('학교 숲길 걷기', 1)])
def test_a_title_spaced_with_blanks_keeps_its_width(tmp_path, name, gap):
    """'이름        부서'처럼 빈칸으로 벌려 적은 제목. 이름이 길어진 만큼 빈칸을 줄여 부서 이름이 상자 밖으로 밀리지 않게 한다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('별빛 관찰        하늘부(담당)')]]))
    q = apply.fill(book.tops(0)[1], f'{name} | 하늘부(담당)', None)
    said = text(q)
    assert said.startswith(name) and said.endswith('하늘부(담당)') and said.count(' ')-name.count(' ') == max(2, 8+9-sum(2 if c > '⺀' else 1 for c in name)), (said, gap)


def test_a_bare_skeleton_is_drawn_again(tmp_path, capsys):
    """범위를 고쳐 다시 뽑을 때, 아무것도 적지 않은 사업표면 이름을 바꾸라며 멈추지 않는다. 판정을 적은 것은 지킨다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.')]])
    again_ = lambda: outline.main([str(src), '--map', '부서=0/1', '사업=0/2,0/4', '--out', str(tmp_path/'표.json')])
    again_()
    again_()
    assert '새로 뽑아 바꿉니다' in capsys.readouterr().out
    t = json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))
    t['사업'][0]['판정'] = '그대로'
    save_json(tmp_path/'표.json', t)
    with pytest.raises(Problem, match='이미 있습니다'):
        again_()


def test_one_letter_in_a_tall_cell_is_not_searched_alone(tmp_path):
    """세로로 쓴 칸은 한 글자가 한 문단이다. 그 글자만으로 찾으면 거의 모든 쪽이 바뀐 쪽이 된다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([[cell('교', '육', '연', '구', '부'), '결재']]), p('교육')]]))
    apply.apply(book, plan([], [], [{'작업': '칸', '위치': '0/1#0:0,0', '바꿀': '교\n무\n자\n치\n부'}]), True)
    book.save(tmp_path/'결과.hwpx')
    words = hwp.red_words(tmp_path/'결과.hwpx')
    assert words and all(len(w) >= 4 for some in words for w in some)


def test_places_already_handled_by_hand_say_so(tmp_path):
    """'직접 볼 곳'을 다른 판정 파일에서 고친 뒤 다시 불러도 같은 말만 나오면 끝났는지 알 수 없다."""
    front = p(raw=f'<hp:rect><hp:drawText><hp:subList>{p("별빛 관찰하기")}{p("구름 기록하기")}{p("숲길 걷기")}</hp:subList></hp:drawText></hp:rect>')
    body = [first('앞'), front, box('하늘부'), title('1', '별빛 관찰하기'), p('본다.'), title('2', '구름 기록하기'), p('적는다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    programs = [program('1', '별빛 관찰하기', '하늘부', '0/3-0/4'), program('2', '구름 기록하기', '하늘부', '0/5-0/6', 판정='합치기'), program('3', '숲길 걷기', '숲부', '0/8-0/9')]
    cut = {'사업': '2', '작업': '지우기', '위치': '0/5-0/6', '갈래': '옮김'}
    left = lambda *fixes: (t := plan([('하늘부', '0/2-0/6'), ('숲부', '0/7-0/9')], programs, fixes), sheet.numbered(t), src := write(tmp_path/f'글{len(fixes)}.hwpx', [body]), follow.Follow(t, Book(src), *follow.orders(t, src)).run()[1])[-1]
    before, after = left(cut), left(cut, {'사업': '', '작업': '바꾸기', '위치': '0/1', '지금': '구름 기록하기', '바꿀': '', '갈래': '옮김'})
    assert any(s.startswith('[0/1]') and '이미 이 자리를' not in s for s in before) and all('이미 이 자리를' in s for s in after if s.startswith('[0/1]'))


# ── 12회전 채점에서 나온 것 ──
def test_twice_a_term_is_not_two_hours(tmp_path):
    """시수표의 '학기당 2회 이상'에서 2를 시간으로 보면 본문의 '연 2차시'가 맞는 것이 된다."""
    grades = ['5']*6
    rows = [['주제', '기준', *(f'{n}학년' for n in range(1, 7))], ['약물 오남용 예방(5)', '연 5시간 이상 (학기당 2회 이상)', *grades], ['교통안전(11)', '연 11시간', *['11']*6],
            ['재난안전(6)', '연 6시간', *['6']*6], ['생활안전(12)', '연 12시간', *['12']*6], ['통일교육(5)', '5시간 이상', *grades]]
    src = write(tmp_path/'글.hwpx', [[first('앞'), table(rows), p('가) 약물 오·남용 예방교육을 한다(연 2차시 실시)'), p('나) 통일교육을 5시간 이상 한다.')]])
    assert [(w, len(body)) for w, _, body in proof.hours(Book(src))] == [('약물', 1)]


def test_an_answer_that_changes_nothing_is_told():
    """'3학년과 5학년이 한다'고 정하셨는데 본문은 옛 학년 그대로였다."""
    ask = {'물음': '학교자율시간(하늘부 1)을 어느 학년이 할까요?', '추천': '3학년과 5학년이 한다.', '답': '추천대로'}
    t = {**plan([('하늘부', '0/1-0/3')], [program('하늘부 1', '학교자율시간', '하늘부', '0/1-0/3')], []), '정할것': [ask]}
    assert '정할것 1' in review.idle_answers(t)[0]
    put = {'사업': '하늘부 1', '작업': '바꾸기', '위치': '0/2', '지금': '3~6학년', '바꿀': '3·5학년', '갈래': '학교', '왜': '정하신 답'}
    assert not review.idle_answers({**t, '고침': [put]}) and not review.idle_answers({**t, '정할것': [{**ask, '답': ''}]})
    assert not review.idle_answers({**t, '정할것': [{**ask, '물음': '업무분장이 정해졌나요?', '추천': '2026학년도 기준으로 두고, 정해지면 담당만 맞춘다.'}]})


def test_words_dropped_from_a_list_are_told():
    """1~2학년의 하교 방법만 바꾸면서 나머지 학년의 '교문까지 인솔'이 말없이 사라졌다."""
    r = {'작업': '바꾸기', '갈래': '학교', '지금': '하교 지도(교문까지 인솔, 교통지도)', '바꿀': '하교 지도(1~2학년은 보호자에게 인계, 교통지도)', '왜': '협의에서 정했다.'}
    assert '교문까지 인솔' in review.dropped([(1, r)])[0]
    assert not review.dropped([(1, {**r, '왜': '교문까지 인솔하던 것을 바꾸기로 했다.'})]) and not review.dropped([(1, {**r, '갈래': '오류'})])


def test_a_direction_drawn_as_a_picture_is_told(tmp_path):
    """앞장의 '서울교육 방향'이 그림이면 글이 없어 지난해 것인 줄 모르고 지나친다."""
    picture = p(raw='<hp:pic/>')
    body = [first('앞'), p('3. 서울교육 방향'), p(''), picture, box('하늘부'), title('1', '별빛 관찰'), p('본다.')]
    book, t = Book(write(tmp_path/'글.hwpx', [body])), plan([('하늘부', '0/4-0/6')], [program('1', '별빛 관찰', '하늘부', '0/5-0/6')], [])
    assert '[0/1] 3. 서울교육 방향' in review.pictured(t, book)[0]
    assert not review.pictured({**t, '정할것': [{'물음': '앞장의 교육 방향은 언제 맞출까요?', '추천': '나중에'}]}, book)


def test_closing_without_a_change_is_told():
    """교육청 과제를 '고침(하늘부 1)'으로 닫았는데 그 사업에 그 과제를 근거로 든 고침이 없다."""
    fix = {'사업': '하늘부 1', '작업': '바꾸기', '위치': '0/2', '지금': '세 영역', '바꿀': '네 영역', '갈래': '오류', '왜': '셈이 틀렸다.'}
    t = {**plan([('하늘부', '0/1-0/3')], [program('하늘부 1', '별빛 관찰', '하늘부', '0/1-0/3')], [fix]), '살필것': [{'무엇': '핵심과제 수업 혁신', '어디서': '2027 주요업무 17쪽', '결정': '고침(하늘부 1)'}]}
    assert "근거로 든 고침이 없는 살필것 1건" in review.closed(t)[0]
    t['살필것'][0]['결정'] = '고침(하늘부 1에 관찰 수업 두 시간을 적음)'
    assert not review.closed(t)
    t['살필것'][0]['결정'], t['고침'][0]['쪽'] = '고침(하늘부 1)', 45
    assert not review.closed(t)


def test_twin_programs_kept_without_asking_are_told():
    programs = [program('하늘부 1', '학생 상담', '하늘부', '0/1-0/3'), program('하늘부 2', '상담실 운영', '하늘부', '0/4-0/6')]
    t = {**plan([('하늘부', '0/1-0/6')], programs, []), '살필것': [{'무엇': '하늘부 1 학생 상담(하늘부)과 하늘부 2 상담실 운영(하늘부)의 글이 69% 겹침', '어디서': '겹침·부서 대조', '결정': '두기로 함: 장소가 다르다'}]}
    assert '두기로 닫은 살필것 1건' in review.kept_twins(t)[0]
    assert not review.kept_twins({**t, '정할것': [{'물음': '학생 상담(하늘부 1)과 상담실 운영(하늘부 2)을 합칠까요?', '추천': '합치지 않는다.'}]})


def test_a_long_front_text_is_asked_before_copying(tmp_path):
    long_ = [p('특수학급 교육과정 운영 계획'), *(p(f'{n}) 하늘을 본다.') for n in range(60))]
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), *long_, box('하늘부'), title('1', '별빛 관찰'), p('본다.')]]))
    t = plan([('하늘부', '0/62-0/64')], [program('1', '별빛 관찰', '하늘부', '0/63-0/64')], [{'작업': '베끼기', '위치': '0/1-0/61', '뒤에': '0/64', '갈래': '학교', '왜': '앞장에만 있다.'}])
    t['정할것'] = [{'물음': '교육과정부가 맡을까요?', '추천': '맡는다.'}]
    assert '특수학급 교육과정' in review.long_copies(t, book)[0]
    assert not review.long_copies({**t, '정할것': [{'물음': '앞장의 특수학급 교육과정을 다 실을까요?', '추천': '요약만 싣는다.'}]}, book)
    t['고침'][0]['위치'] = '0/1-0/9'
    assert not review.long_copies(t, book)


def test_a_chapter_number_is_not_a_program_number():
    """제목에 번호를 적지 않는 부서에서 '6. 특수학급 교육과정'의 6을 사업 번호로 읽으면 여섯째 사업과 겹친다."""
    programs = [{'번호': '6' if n == 1 else '', '이름': f'일 {n}', '부서': '하늘부'} for n in range(7)]
    outline.name_codes(programs)
    assert [x['번호'] for x in programs] == [f'하늘부 {n}' for n in range(1, 8)]


def test_the_table_is_called_by_its_own_name(tmp_path, capsys):
    """업무분장표가 없는 계획서에서 협의사항 표로 견주었는데 '업무분장표에는'이라고 적었다."""
    def body(head):
        return [first('앞'), p(head), table([['부서', '하는 일'], ['하늘부', '구름 기록하기'], ['하늘부', '별빛 관찰하기'], ['숲부', '바람개비 만들기'], ['숲부', '숲길 걷기']]), p(''), p(''), p(''),
                box('하늘부'), title('1', '별빛 관찰하기'), p('본다.'), box('숲부'), title('2', '구름 기록하기'), p('적는다.'), title('3', '숲길 걷기'), p('걷는다.')]
    t = plan([('하늘부', '0/6-0/8'), ('숲부', '0/9-0/13')], [program('1', '별빛 관찰하기', '하늘부', '0/7-0/8'), program('2', '구름 기록하기', '숲부', '0/10-0/11'), program('3', '숲길 걷기', '숲부', '0/12-0/13')], [])
    for n, (head, name) in enumerate((('부서별 협의사항', '담당을 적은 표[0/2]'), ('2027 업무 분장표', '업무분장표'))):
        some = duties.rows(Book(write(tmp_path/f'글{n}.hwpx', [body(head)])), t, '0/2')
        assert some and all(s.startswith(name) for s in some), some


def test_many_letter_fixes_get_their_own_sheet(tmp_path):
    """글자와 이름만 바로잡는 고침이 많으면 따로 모아, 내용이 바뀌는 문장이 묻히지 않게 한다. 답과 확인은 그 시트에서도 읽는다."""
    fixes = [{'사업': '1', '작업': '바꾸기', '위치': f'0/{n+3}', '지금': f'{n}번 하느을', '바꿀': f'{n}번 하늘을', '갈래': '오류', '왜': '글자가 틀렸다.'} for n in range(10)]
    fixes.append({'사업': '1', '작업': '바꾸기', '위치': '0/13', '지금': '두 번', '바꿀': '세 번', '갈래': '횟수', '왜': '늘었다.', '쪽': 3})
    t = plan([('하늘부', '0/1-0/13')], [program('1', '별빛 관찰', '하늘부', '0/2-0/13')], fixes)
    sheet.numbered(t)
    wb = load_workbook(sheet.workbook(t, tmp_path/'표.xlsx', {}))
    assert wb['3 고칠 문장'].max_row == 2 and wb[sheet.PLAIN].max_row == 11
    wb[sheet.PLAIN]['M2'] = '승인'
    wb.save(tmp_path/'표.xlsx')
    pages, cut, notes = sheet.opened(load_workbook(tmp_path/'표.xlsx'))
    assert pages[sheet.PLAIN][0][0]['확인'] == '승인' and not notes and not any(cut.values())
    t['고침'] = t['고침'][8:]
    wb = load_workbook(sheet.workbook(t, tmp_path/'표2.xlsx', {}))
    assert sheet.PLAIN not in wb.sheetnames and wb['3 고칠 문장'].max_row == 4 and not sheet.opened(wb)[2]


def test_questions_keep_their_number_order_once_given(tmp_path):
    """엑셀을 드린 뒤에 더한 업무분장 물음이 맨 앞에 와서 번호가 14, 2, 3으로 뒤섞였다."""
    t = {**plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3')], []), '정할것': [{'물음': '옮길까요?', '추천': '옮긴다.', '순번': 2}, {'물음': '업무분장이 정해졌나요?', '추천': '그대로', '순번': 14}, {'물음': '몇 번 할까요?', '추천': '한 번', '부서': '하늘부', '순번': 8}]}
    assert [n for n, _ in sheet.in_turn(t)] == [2, 14, 8] and [n for n, _ in sheet.in_turn(t, True)] == [14, 2, 8]


def test_two_new_programs_under_one_task_go_in_number_order(tmp_path):
    """두 새 사업이 총괄표의 같은 줄 아래로 가면, 사업표에 적힌 차례가 아니라 번호 차례로 들어간다."""
    front = table([['과제', '사업', '부서'], ['1-1-1. 하늘 관찰', '1-1-1-1. 별빛 관찰', '하늘부'], [None, '1-1-1-2. 구름 기록하기', None], ['1-1-2. 땅 살피기', '1-1-2-1. 돌멩이 모으기', '숲부']], spans={(1, 0): 2, (1, 2): 2})
    body = [first('앞'), front, box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록하기'), p('적는다.'), box('숲부'), title('1-1-2-1', '돌멩이 모으기'), p('모은다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4'), program('1-1-1-2', '구름 기록하기', '하늘부', '0/5-0/6'), program('1-1-2-1', '돌멩이 모으기', '숲부', '0/8-0/9'),
                program('1-1-1-4', '무지개 그리기', '하늘부', ''), program('1-1-1-3', '바람 재기', '하늘부', '')]
    tables, _, left = followed(tmp_path, body, [('하늘부', '0/2-0/6'), ('숲부', '0/7-0/9')], programs, [new_program('1-1-1-4', '무지개 그리기', '0/6'), new_program('1-1-1-3', '바람 재기', '0/6')])
    assert [row[1][:7] for row in tables[0][1:]] == ['1-1-1-1', '1-1-1-2', '1-1-1-3', '1-1-1-4', '1-1-2-1'] and [row[0] for row in tables[0][1:5]] == ['1-1-1. 하늘 관찰']*4 and not left
