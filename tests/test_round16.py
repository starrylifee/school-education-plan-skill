"""마지막 검토에서 나온 것: 시수표를 잘못 읽고 말없이 채우던 꼴들. 모두 가상 계획서다."""
from openpyxl import Workbook
import pytest
from conftest import first, p, write
from test_fill import tall as spread

import fill
from hwpx import Book, cell_text, cells_of, load_json, save_json


def tall(rows, spans=()):
    return spread(rows, dict(spans))


def filled(tmp_path, capsys, body, sheet, last=None, grade='4학년'):
    """계획서 body를 편제 sheet로 채운다. (화면에 나온 말, {표 주소: {(행, 열): 글}})"""
    src, wb = write(tmp_path/'글.hwpx', [[first('앞'), *body]]), Workbook()
    wb.active.title = grade
    for row in sheet:
        wb.active.append(row)
    wb.save(tmp_path/'편제.xlsx')
    if last:
        write(tmp_path/'작년.hwpx', [[first('앞'), *last]])
    fill.main([str(src), '--match', str(tmp_path/'편제.xlsx'), '--year', '2027', *(['--last', str(tmp_path/'작년.hwpx')] if last else []), '--out', str(tmp_path/'채우기.json')])
    if load_json(tmp_path/'채우기.json'):
        fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
        src = tmp_path/'결과.hwpx'
    return capsys.readouterr().out, {name: {o: s for o, (s, _, _) in fill.from_table(name, tbl, above).cells.items()} for name, tbl, above in fill.tables_in(Book(src))}


HALVES = ['교과', '1학기', '2학기', '계']
WAS = [HALVES, ['국어', '102', '102', '204'], ['수학', '68', '68', '136'], ['체육', '51', '51', '102'], ['영어', '34', '34', '68']]
NEW = [['교과', '1학기', '2학기'], ['국어', 98, 105], ['수학', 66, 71], ['체육', 52, 50], ['영어', 36, 33]]


@pytest.mark.parametrize('areas', [[['창의적 체험활동', 60, 47]], [['자율활동', 30, 20], ['동아리활동', 20, 17], ['진로활동', 10, 10]]], ids=['한 줄', '세 영역'])
def test_one_line_for_all_the_activities_is_filled(tmp_path, capsys, areas):
    """'창의적 체험활동' 한 줄뿐인 표. 말없이 작년 값을 두면 총계까지 틀린다. 자료가 세 영역으로 나뉘어 있으면 더한다."""
    said, now = filled(tmp_path, capsys, [p('라. 4학년'), tall([*WAS, ['창의적 체험활동', '51', '51', '102'], ['총계', '306', '306', '612']])], [*NEW, *areas])
    now = now['0/2#0']
    assert [now[5, c] for c in (1, 2, 3)] == ['60', '47', '107'] and [now[6, c] for c in (1, 2, 3)] == ['312', '306', '618']


def test_standard_rows_and_gap_rows_are_not_hours(tmp_path, capsys):
    """'기준시수 / 이수시수 / 증감'이 줄인 표. 이수 줄만 채우고 증감은 다시 세고 기준은 그대로 둔다."""
    head = [['학년', '구분', '국어', '수학', '체육', '영어', '계'], ['4학년', '기준시수', '204', '136', '102', '68', '510'], [None, '이수시수', '204', '138', '102', '68', '512'], [None, '증감', '0', '+2', '0', '0', '+2']]
    said, now = filled(tmp_path, capsys, [p('다. 학년별 시수'), tall(head, {(1, 0): (3, 1)})], NEW)
    now = now['0/2#0']
    assert [now[1, c] for c in range(2, 7)] == ['204', '136', '102', '68', '510'] and [now[2, c] for c in range(2, 7)] == ['203', '137', '102', '69', '511'] and [now[3, c] for c in range(2, 7)] == ['-1', '+1', '0', '+1', '+1']


def test_hours_a_week_are_left_and_told(tmp_path, capsys):
    rows = [['교과', '주당 시수', '1학기', '2학기', '계'], ['국어', '6', '102', '102', '204'], ['수학', '4', '68', '68', '136'], ['체육', '3', '51', '51', '102'], ['영어', '2', '34', '34', '68']]
    said, now = filled(tmp_path, capsys, [p('라. 4학년'), tall(rows)], NEW)
    assert [now['0/2#0'][r, 1] for r in range(1, 5)] == ['6', '4', '3', '2'] and now['0/2#0'][1, 2] == '98' and "1,1 '6'(국어)" in said


def test_a_wrong_gap_of_last_year_is_not_carried_on(tmp_path, capsys):
    """작년에 틀리게 적은 증감은 기준과 계로 다시 세어 적고 알린다. 비워 둔 증감은 0인지 알 수 없으니 그대로 두고 알린다."""
    head = ['교과', '기준', '1학기', '2학기', '계', '증감']
    rows = [head, ['국어', '204', '102', '102', '204', '0'], ['수학', '136', '68', '68', '136', '-3'], ['체육', '102', '51', '52', '103', '+1'], ['영어', '68', '34', '35', '69', '+1']]
    said, now = filled(tmp_path, capsys, [p('라. 4학년'), tall(rows)], NEW)
    assert [now['0/2#0'][r, 5] for r in range(1, 5)] == ['-1', '+1', '0', '+1'] and "2,5 '-3' → '+1'" in said
    shared = [head, ['국어', '204', '102', '102', '204', '0'], ['수학', '204', '68', '68', '136', '-1'], ['체육', None, '34', '33', '67', ''], ['영어', '68', '34', '35', '69', '+1']]
    (tmp_path/'둘').mkdir()
    said, now = filled(tmp_path/'둘', capsys, [p('라. 4학년'), tall(shared, {(2, 1): (2, 1)})], [*NEW[:3], ['체육', 36, 33], NEW[4]])
    assert now['0/2#0'][3, 5] == '' and '증감이 비어 있어 그대로 둔 칸 3,5' in said


def test_last_years_grade_is_not_the_sum_of_this_years_terms(tmp_path, capsys):
    """지난해 학년을 '소계' 한 열로만 적은 표. 작년에 두 학년의 시수가 같았다고 올해 두 학기의 합으로 덮지 않는다."""
    def rows(first_, second):
        return [['교과', '5학년(2026)', '6학년(2027)', None, None], [None, '소계', '1학기', '2학기', '소계'], *([s, str(a), str(b), str(c), str(b+c)] for s, a, b, c in zip(('국어', '수학', '체육', '영어'), first_, *second, strict=True))]
    was = rows((204, 136, 102, 102), ((102, 68, 51, 51), (102, 68, 51, 51)))
    said, now = filled(tmp_path, capsys, [p('바. 6학년'), tall(was, {(0, 0): (2, 1), (0, 2): (1, 3)})], [['교과', '1학기', '2학기'], ['국어', 98, 105], ['수학', 66, 71], ['체육', 52, 50], ['영어', 50, 53]], grade='6학년')
    now = now['0/2#0']
    assert [now[r, 1] for r in range(2, 6)] == ['204', '136', '102', '102'] and [now[r, 4] for r in range(2, 6)] == ['203', '137', '102', '103']


@pytest.mark.parametrize('title', ['마. 특수학급', '※ 4학년에서 모자란 시수를 채운다.'])
def test_a_table_under_another_title_is_not_read_as_the_grade_before(tmp_path, capsys, title):
    """'라. 4학년' 다음에 나오는 '마. 특수학급'의 표에 4학년 시수를 넣지 않는다. 사이의 문장은 제목이 아니다."""
    said, now = filled(tmp_path, capsys, [p('라. 4학년'), tall(WAS), p(title), tall(WAS)], NEW)
    assert now['0/2#0'][1, 1] == '98' and now['0/4#0'][1, 1] == ('102' if '특수' in title else '98')


def test_the_same_grade_in_two_years_is_told(tmp_path, capsys):
    """'2학년' 표에 두 학년도를 나란히 적었으면 앞 해의 칸은 그 아이들이 1학년일 때의 것일 수 있다. 채우지 않고 알린다."""
    rows = [['교과', '2026학년도', None, '2027학년도', None], [None, '1학기', '2학기', '1학기', '2학기'], *([s, a, b, a, b] for s, a, b, _ in WAS[1:])]
    last = [p('라. 4학년'), tall([HALVES, ['국어', '99', '99', '198'], *WAS[2:]])]
    said, now = filled(tmp_path, capsys, [p('라. 4학년'), tall(rows, {(0, 0): (2, 1), (0, 1): (1, 2), (0, 3): (1, 2)})], NEW, last)
    assert [now['0/2#0'][2, c] for c in range(1, 5)] == ['102', '102', '98', '105'] and '몇 학년 때의 시수인지' in said


def test_a_value_far_from_last_year_is_not_put(tmp_path, capsys):
    """작년 값과 크게 다르면 다른 것을 적은 칸일 수 있다. 넣지 않고 두 값을 나란히 알린다."""
    said, now = filled(tmp_path, capsys, [p('라. 4학년'), tall(WAS)], [*NEW[:4], ['영어', 136, 33]])
    assert now['0/2#0'][4, 1] == '34' and "4,1 '34' → 136(영어)" in said and now['0/2#0'][1, 1] == '98'


def test_a_total_row_alone_in_its_grade_is_read(tmp_path, capsys):
    """교과가 열이고 학년마다 '계' 한 줄뿐인 총괄표. 그 줄은 위의 줄을 더한 것이 아니다."""
    head = ['학년', '구분', '국어', '수학', '체육', '영어', '합계']
    rows = [head, ['3학년', '계', '204', '136', '102', '68', '510'], ['4학년', '계', '204', '136', '102', '68', '510'], ['5학년', '계', '204', '136', '102', '102', '544']]
    said, now = filled(tmp_path, capsys, [p('다. 학년별 시수'), tall(rows)], NEW)
    assert [now['0/2#0'][2, c] for c in range(2, 7)] == ['203', '137', '102', '69', '511'] and now['0/2#0'][1, 2] == '204' == now['0/2#0'][3, 2]


def test_the_double_line_under_the_heading_stays_there(tmp_path, capsys):
    """제목 바로 아래 줄의 두 줄 선이, 새줄로 다시 짠 표의 가운데로 따라가지 않는다."""
    grid = tall([['영역', '내용'], ['자치', '모인다'], ['안전', '살핀다'], ['독서', '읽는다']]).replace('borderFillIDRef="1"><hp:subList><hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>자치', 'borderFillIDRef="2"><hp:subList><hp:p id="0" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0"><hp:run charPrIDRef="0"><hp:t>자치', 1)
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('평가 결과'), grid]])
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', '머리': 1, '새줄': [['안전', '함께 살핀다'], ['자치', '달마다 모인다'], ['독서', '날마다 읽는다']], '왜': '평가서'}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    tbl = next(t for name, t, _ in fill.tables_in(Book(tmp_path/'결과.hwpx')))
    lines = {(r, c): tc.get('borderFillIDRef') for (r, c), tc in cells_of(tbl).items()}
    assert lines[1, 0] == '2' and lines[2, 0] == lines[3, 0] == '1' and cell_text(cells_of(tbl)[2, 0], '') == '자치'
