"""받은 시수 편제와 학교평가를 그 학교 표에 채우는 fill.py, 스킬에 든 기준표, 확인 전 초안의 시험"""
import random
import shutil
import subprocess
import zipfile

from openpyxl import Workbook, load_workbook
import pytest
from conftest import box, first, p, table, write
from test_round10 import plan, program, rows_of, title

import again
import fill
import hwp
from hwpx import MARKS, P, Book, Problem, cells_of, clip, load_json, outer_tables, save_json, set_cell, text
import lines
import outline
import proof
import split
import standard
import table as sheet
import year

HOURS = [['구 분', None, '기준 시수', '2027학년도', None, None, None, '2028학년도(예정)', None, None, '학년군 이수시수', '증감'], [None, None, None, '1-1', '1-2', '계', '증감', '2-1', '2-2', '계', None, None],
         ['교과', '국어', '482', '119', '122', '241', '0', '121', '120', '241', '482', '0'], [None, '수학', '256', '62', '66', '128', '0', '64', '64', '128', '256', '0'],
         [None, '바른 생활', '144', '34', '38', '72', '0', '36', '36', '72', '144', '0'], ['소계', None, '882', '215', '226', '441', '0', '221', '220', '441', '882', '0'],
         ['창체', '자율 활동', '238', '75', '36', '111', '', '55', '55', '110', '238', '0'], [None, '진로 활동', None, '4', '4', '8', '', '5', '4', '9', None, None],
         ['소계', None, None, '79', '40', '119', '0', '60', '59', '119', None, None], ['총 계', None, '1,120', '294', '266', '560', '0', '281', '279', '560', '1,120', '0']]
MERGED = {(0, 0): (2, 2), (0, 2): 2, (0, 3): (1, 4), (0, 7): (1, 3), (0, 10): 2, (0, 11): 2, (2, 0): 3, (5, 0): (1, 2), (6, 0): 2, (6, 2): 3, (6, 10): 3, (6, 11): 3, (8, 0): (1, 2), (9, 0): (1, 2)}


def tall(rows, spans):
    """가로로도 합친 칸이 있는 표. spans는 {(행, 열): 행 수나 (행 수, 열 수)}"""
    spans = {at: s if isinstance(s, tuple) else (s, 1) for at, s in spans.items()}
    made = ''
    for r, row in enumerate(rows):
        made += '<hp:tr>'
        for c, s in enumerate(row):
            if s is None:
                continue
            h, w = spans.get((r, c), (1, 1))
            made += (f'<hp:tc header="0" borderFillIDRef="1"><hp:subList>{"".join(p(x) for x in s.split(chr(10)))}</hp:subList><hp:cellAddr colAddr="{c}" rowAddr="{r}"/>'
                     f'<hp:cellSpan colSpan="{w}" rowSpan="{h}"/><hp:cellSz width="{3000*w}" height="{1000*h}"/><hp:cellMargin left="100" right="100" top="50" bottom="50"/></hp:tc>')
        made += '</hp:tr>'
    return p(raw=f'<hp:tbl rowCnt="{len(rows)}" colCnt="{len(rows[0])}" borderFillIDRef="1"><hp:sz width="{3000*len(rows[0])}" height="{1000*len(rows)}"/><hp:pos treatAsChar="1"/>{made}</hp:tbl>')


def hours_book(tmp_path, name='계획서'):
    return write(tmp_path/f'{name}.hwpx', [[first('앞'), p('가. 1학년'), tall(HOURS, MERGED), p('끝')]])


def seen(path, at='0/2#0'):
    name, tbl, above = next(fill.tables_in(Book(path), {at}))
    return fill.from_table(name, tbl, above)


def covered(path, at='0/2#0'):
    """모든 자리가 꼭 한 칸에 덮이는가"""
    g = seen(path, at)
    seats = [(r+i, c+k) for (r, c), (_, h, w) in g.cells.items() for i in range(h) for k in range(w)]
    return len(seats) == len(set(seats)) == g.height*g.width


def test_sums_are_learned_from_last_year(tmp_path):
    """소계는 두 학기의 합, 증감은 그해의 계에서 기준의 절반을 뺀 것, 총계는 소계의 합이다. 국가기준 시수는 셈하지 않는다."""
    g = seen(hours_book(tmp_path))
    rules = fill.learn(g)
    parts = lambda at, name: {q: k for x in rules[at] if x.name == name for q, k in x.cells}
    assert parts((2, 5), '합') == {(2, 3): 1, (2, 4): 1} and parts((2, 6), '증감') == {(2, 5): 1, (2, 2): -.5} and parts((2, 10), '합') == {(2, 5): 1, (2, 9): 1}
    assert parts((9, 3), '줄의 합') == {(5, 3): 1, (8, 3): 1} and (2, 2) not in rules and (2, 3) not in rules


def test_new_hours_recount_every_sum(tmp_path):
    src = hours_book(tmp_path)
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', '처음': '2,3', '줄': [['120', '125'], ['60', None]], '왜': '2027 시수 편제'}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    g = seen(tmp_path/'결과.hwpx')
    assert [g.say(2, c) for c in (3, 4, 5, 6, 10, 11)] == ['120', '125', '245', '4', '486', '4'] and [g.say(3, c) for c in (3, 4, 5, 6)] == ['60', '66', '126', '-2']
    assert [g.say(5, c) for c in (3, 4, 5, 6)] == ['214', '229', '443', '2'] and [g.say(9, c) for c in (3, 5, 10, 11)] == ['293', '562', '1,122', '2'] and g.say(2, 2) == '482'
    book = Book(tmp_path/'결과.hwpx')
    red = {c.get('id') for c in book.head.iter('{http://www.hancom.co.kr/hwpml/2011/head}charPr') if c.get('textColor') == MARKS['빨간']}
    grid = cells_of(outer_tables(book.tops(0)[2])[0])
    painted = lambda at: any(r.get('charPrIDRef') in red for r in grid[at].iter(P+'run'))
    assert painted((2, 3)) and painted((2, 5)) and not painted((4, 3))


def test_a_gap_follows_its_total_when_the_base_is_shared(tmp_path):
    """기준 272시간을 도덕과 사회에 함께 적은 표. 도덕의 증감은 작년 표의 '계-증감'(34)을 기준으로 다시 센다."""
    rows = [['구 분', '기준 시수', '2027학년도', None, None, None], [None, None, '3-1', '3-2', '계', '증감'], ['도덕', '272', '14', '16', '30', '-4'], ['사회', None, '47', '51', '98', '-4'],
            ['수학', '272', '64', '68', '132', '-4'], ['과학', '204', '49', '49', '98', '-4'], ['소계', '748', '174', '184', '358', '-16']]
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('3학년'), tall(rows, {(0, 0): 2, (0, 1): 2, (0, 2): (1, 4), (2, 1): 2})]])
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', '값': {'2,2': '17', '3,3': '53', '4,2': '68'}}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    g = seen(tmp_path/'결과.hwpx')
    assert [g.say(r, 5) for r in range(2, 7)] == ['-1', '-2', '0', '-4', '-7'] and g.say(6, 4) == '367'


@pytest.mark.parametrize('across', [True, False], ids=['교과가 줄', '교과가 열'])
def test_hours_are_matched_by_name(tmp_path, capsys, across):
    """꼴이 다른 엑셀이어도 학년, 학기, 교과가 같은 칸에 들어간다."""
    src, wb = hours_book(tmp_path), Workbook()
    ws, new = wb.active, {'국어': (120, 125), '수학': (60, 66), '바생': (36, 35), '자율·자치활동': (70, 40), '진로활동': (6, 4)}
    ws.title = '2027 편제'
    if across:
        rows = [['교과', '1-1', '1-2'], *([k, *v] for k, v in new.items())]
    else:
        rows = [['학년', '학기', *new], ['1학년', '1학기', *(v[0] for v in new.values())], ['1학년', '2학기', *(v[1] for v in new.values())]]
    for row in rows:
        ws.append(row)
    wb.save(tmp_path/'편제.xlsx')
    fill.main([str(src), '--match', str(tmp_path/'편제.xlsx'), '--year', '2027', '--out', str(tmp_path/'채우기.json')])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    g = seen(tmp_path/'결과.hwpx')
    assert [[g.say(r, c) for c in (3, 4, 5)] for r in (2, 3, 4, 6, 7, 9)] == [['120', '125', '245'], ['60', '66', '126'], ['36', '35', '71'], ['70', '40', '110'], ['6', '4', '10'], ['292', '270', '562']]
    assert [g.say(2, c) for c in (7, 8, 9)] == ['121', '120', '241']          # 2028년 칸은 자료에 없으니 그대로다
    with pytest.raises(Problem, match='2027입니다'):
        fill.main([str(src), '--match', str(tmp_path/'편제.xlsx'), '--year', '2026', '--out', str(tmp_path/'없음.json')])


def test_marks_for_nothing_are_not_names(tmp_path):
    """빈칸 대신 '⋅'을 적은 표. 점을 교과 이름으로 읽으면 한 칸도 맞추지 못한다."""
    rows = [['교과', '기준', '증감', '1-1', '1-2', '계'], ['국어', '482', '⋅', '122', '123', '245'], ['수학', '256', '⋅', '61', '61', '122'], ['바른생활', '144', '⋅', '36', '35', '71'], ['계', '882', '⋅', '219', '219', '438']]
    g = seen(write(tmp_path/'글.hwpx', [[first('앞'), p('1학년'), table(rows)]]))
    assert fill.key(g, 1, 3) == (1, 1, '국어', None) and len([k for k in fill.known(g) if k[1] in (1, 2)]) == 6 and fill.number('⋅') == 0


def test_weekly_tables_are_left_alone(tmp_path, capsys):
    """전담 시간 배정표의 주당 시수에 한 해 시수를 넣지 않는다."""
    weekly = [['교과', '1-1', '1-2', '비고'], ['국어', '7', '7', ''], ['수학', '4', '4', ''], ['바른 생활', '2', '2', ''], ['자율 활동', '2', '1', '']]
    src, wb = write(tmp_path/'글.hwpx', [[first('앞'), p('주당 시수'), table(weekly)]]), Workbook()
    for row in (['교과', '1-1', '1-2'], ['국어', 120, 125], ['수학', 60, 66], ['바생', 36, 35], ['자율활동', 70, 40]):
        wb.active.append(row)
    wb.save(tmp_path/'편제.xlsx')
    fill.main([str(src), '--match', str(tmp_path/'편제.xlsx'), '--year', '2027', '--out', str(tmp_path/'채우기.json')])
    assert load_json(tmp_path/'채우기.json') == [] and '주당 시수나 시간표' in capsys.readouterr().out


def test_a_shifted_block_stops(tmp_path):
    """한 줄 어긋나게 붙이면 국어 자리에 수학이 들어간다. 이름을 견주어 멈춘다."""
    src, wb = hours_book(tmp_path), Workbook()
    for row in (['교과', '1-1', '1-2'], ['국어', 120, 125], ['수학', 60, 66], ['바생', 36, 35]):
        wb.active.append(row)
    wb.save(tmp_path/'편제.xlsx')
    job = {'표': '0/2#0', '처음': '2,3', '자료': '편제.xlsx', '곳': 'B3:C4'}
    save_json(tmp_path/'채우기.json', [job])
    with pytest.raises(Problem, match='국어 자리인데 자료의 .*수학'):
        fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    save_json(tmp_path/'채우기2.json', [{**job, '곳': 'B2:C4'}])
    fill.main([str(src), str(tmp_path/'채우기2.json'), str(tmp_path/'결과.hwpx')])
    assert [seen(tmp_path/'결과.hwpx').say(r, 3) for r in (2, 3, 4)] == ['120', '60', '36']


# ── 말없이 틀린 값을 넣던 자리들 ──
def matched(tmp_path, plan_, data, merges=(), above='가. 1학년', spans=(), sheet_name='2027 편제'):
    """표(plan_)에 엑셀(data)을 맞춰 채운다. (결과 표, 화면에 나온 말은 capsys로)"""
    src, wb = write(tmp_path/'글.hwpx', [[first('앞'), p(above), tall(plan_, dict(spans))]]), Workbook()
    wb.active.title = sheet_name
    for row in data:
        wb.active.append(row)
    for m in merges:
        wb.active.merge_cells(m)
    wb.save(tmp_path/'편제.xlsx')
    fill.main([str(src), '--match', str(tmp_path/'편제.xlsx'), '--year', '2027', '--out', str(tmp_path/'채우기.json')])
    if load_json(tmp_path/'채우기.json'):
        fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
        return seen(tmp_path/'결과.hwpx')
    return seen(src)


def put(tmp_path, rows, job, spans=(), above='라. 4학년'):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p(above), tall(rows, dict(spans))]])
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', **job}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    return seen(tmp_path/'결과.hwpx')


def test_the_term_may_stand_above_the_grade(tmp_path):
    """'1학기, 2학기' 아래에 학년이 있는 표. 학년만 보고 한 해의 계로 읽어 2학기 칸에 1학기 시수를 넣었다."""
    head = [['교과', '1학기', None, '2학기', None], [None, '1학년', '2학년', '1학년', '2학년']]
    old = [['국어', '119', '121', '122', '120'], ['수학', '62', '64', '66', '64'], ['바른생활', '34', '36', '38', '36'], ['즐거운생활', '98', '100', '102', '100']]
    new = [['국어', 124, 122, 120, 117], ['수학', 60, 69, 66, 65], ['바른생활', 36, 37, 35, 34], ['즐거운생활', 101, 99, 97, 103]]
    g = matched(tmp_path, head+old, head+new, ['A1:A2', 'B1:C1', 'D1:E1'], '1~2학년군 교과 시수', {(0, 0): 2, (0, 1): (1, 2), (0, 3): (1, 2)})
    assert [[g.say(r, c) for c in range(1, 5)] for r in range(2, 6)] == [[str(x) for x in row[1:]] for row in new]


def test_a_two_year_sum_is_not_one_grade(tmp_path):
    """두 해의 합을 적는 '편성' 열에 한 학년의 계를 넣지 않는다. 증감이 모두 점이던 표도 새로 센다."""
    base = {'국어': (482, 122, 123, 119, 118), '수학': (256, 61, 61, 68, 66), '바른생활': (144, 36, 35, 37, 36), '즐거운생활': (400, 100, 100, 101, 99)}
    rows = [['교과', '기준', '편성', '증감', '2027학년도', None, None, '2028학년도', None, None], [None, None, None, None, '1-1', '1-2', '계', '2-1', '2-2', '계'],
            *([k, str(b), str(a+c+x+y), '·', str(a), str(c), str(a+c), str(x), str(y), str(x+y)] for k, (b, a, c, x, y) in base.items())]
    g = matched(tmp_path, rows, [['교과', '1학기', '2학기', '계'], ['국어', 126, 124, 250], ['수학', 60, 66, 126], ['바른생활', 36, 36, 72], ['즐거운생활', 100, 104, 204]], spans={(0, 0): 2, (0, 1): 2, (0, 2): 2, (0, 3): 2, (0, 4): (1, 3), (0, 7): (1, 3)}, sheet_name='1학년')
    assert [g.say(2, c) for c in (2, 3, 4, 5, 6, 9)] == ['487', '5', '126', '124', '250', '237'] and [g.say(3, c) for c in (2, 3)] == ['260', '4']


def test_words_in_a_timetable_stay(tmp_path, capsys):
    """기초시간표의 교과 이름과 전담 배정표의 '영어 6'을 시수로 덮지 않는다."""
    time = [['요일', '교시', '3학년', None, None], [None, None, '1', '2', '3'], ['월', '1', '국어', '수학', '국어'], [None, '2', '수학', '국어', '사회'], [None, '3', '체육', '사회', '과학'], ['화', '1', '국어', '국어', '영어'], [None, '2', '과학', '체육', '국어']]
    data = [['교과', '1학기', '2학기', '계'], *([k, 50+n, 48+n, 98+2*n] for n, k in enumerate(('국어', '사회', '수학', '과학', '체육', '영어')))]
    g = matched(tmp_path, time, data, above='다. 3학년 기초시간표', spans={(0, 0): 2, (0, 1): 2, (0, 2): (1, 3), (2, 0): 3, (5, 0): 2}, sheet_name='3학년')
    assert [[g.say(r, c) for c in (2, 3, 4)] for r in range(2, 7)] == [row[2:] for row in time[2:]]


@pytest.mark.parametrize('ours, theirs, want', [
    ({'국어': (105, 87), '자율시간': (0, 12), '자율·자치활동': (39, 44)}, {'국어': (92, 99), '자율·자치활동': (54, 41)}, {'자율시간': ('0', '12'), '자율·자치활동': ('54', '41')}),
    ({'국어': (105, 87), '학교자율시간': (0, 12), '자율·자치활동': (39, 44)}, {'국어': (92, 99), '자율시간': (17, 16), '자율·자치활동': (54, 41)}, {'학교자율시간': ('17', '16'), '자율·자치활동': ('54', '41')}),
    ({'국어': (90, 99), '(국)학교자율': (15, 0), '(사)학교자율': (15, 0)}, {'국어': (92, 97), '(국)학교자율': (12, 0), '(사)학교자율': (0, 18)}, {'(국)학교자율': ('12', '0'), '(사)학교자율': ('0', '18')}),
    ({'국어': (100, 102), '독서인문': (19, 0), '사회/도덕': (65, 68)}, {'국어': (98, 103), '독서인문': (25, 0), '사회/도덕': (60, 70)}, {'독서인문': ('25', '0'), '사회/도덕': ('60', '70')})],
    ids=['계획서만 자율시간', '자료가 줄여 적음', '두 줄', '목록에 없는 이름'])
def test_names_that_look_alike(tmp_path, capsys, ours, theirs, want):
    """교과 시수를 덜어 쓰는 학교자율시간과 창체의 자율활동은 다르다. 양쪽에 똑같이 적힌 이름은 교과 목록에 없어도 넣는다."""
    more = {'수학': (68, 68), '과학': (50, 52)}
    g = matched(tmp_path, [['교과', '4-1', '4-2'], *([k, str(a), str(b)] for k, (a, b) in {**ours, **more}.items())], [['교과', '4-1', '4-2'], *([k, a, b] for k, (a, b) in {**theirs, '수학': (67, 69), '과학': (51, 51)}.items())], above='라. 4학년')
    got = {g.say(r, 0): (g.say(r, 1), g.say(r, 2)) for r in range(1, g.height)}
    assert {k: got[k] for k in want} == want and got['수학'] == ('67', '69')
    assert '자율시간' not in ours or '3학년' not in capsys.readouterr().out


def test_the_next_year_is_told(tmp_path, capsys):
    """두 해를 적은 표. 자료에 다음 해도 있으면 다음 해끼리 맞추고, 없으면 작년 값이 남았다고 알린다."""
    head = [['교과', '2027학년도', None, None, '2028학년도(예정)', None, None], [None, '1-1', '1-2', '계', '2-1', '2-2', '계']]
    old = [['국어', '119', '122', '241', '121', '120', '241'], ['수학', '62', '66', '128', '64', '64', '128'], ['바른생활', '34', '38', '72', '36', '36', '72'], ['즐거운생활', '98', '102', '200', '100', '100', '200']]
    new = [['국어', 120, 125, 245, 130, 107, 237], ['수학', 60, 66, 126, 70, 60, 130], ['바른생활', 36, 36, 72, 34, 38, 72], ['즐거운생활', 101, 99, 200, 96, 104, 200]]
    spans, merges = {(0, 0): 2, (0, 1): (1, 3), (0, 4): (1, 3)}, ['A1:A2', 'B1:D1', 'E1:G1']
    g = matched(tmp_path, head+old, head+new, merges, spans=spans)
    assert [[g.say(r, c) for c in range(1, 7)] for r in range(2, 6)] == [[str(x) for x in row[1:]] for row in new]
    (tmp_path/'둘').mkdir()
    capsys.readouterr()
    g = matched(tmp_path/'둘', head+old, [['교과', '1-1', '1-2'], *([row[0], *row[1:3]] for row in new)], spans=spans)
    assert g.say(2, 4) == '121' and '2028학년도 칸도 8개가 자료에 없어' in capsys.readouterr().out


def test_a_total_that_holds_the_subtotal_row(tmp_path):
    """이수시수 칸이 자율, 동아리, 진로와 그 소계 줄까지 한 칸이다. 소계를 한 번 더 더하면 두 배가 된다."""
    rows = [['교과', '1학기', '2학기', '계', '이수시수'], ['국어', '119', '122', '241', '241'], ['수학', '62', '66', '128', '128'], ['즐거운생활', '98', '102', '200', '200'], ['소계', '279', '290', '569', '569'],
            ['자율활동', '75', '41', '116', '134'], ['동아리활동', '5', '5', '10', None], ['진로활동', '4', '4', '8', None], ['소계', '84', '50', '134', None], ['총계', '363', '340', '703', '703']]
    g = put(tmp_path, rows, {'값': {'5,1': '80'}}, {(5, 4): 4})
    assert [g.say(5, 3), g.say(5, 4), g.say(8, 1), g.say(8, 3), g.say(9, 3), g.say(9, 4)] == ['121', '139', '89', '139', '708', '708']


def test_a_wrong_total_of_last_year_does_not_hide_the_rest(tmp_path, capsys):
    """6학년 소계를 작년에 잘못 더해 두었어도 5학년 소계는 다시 센다. 작년에 틀렸던 칸을 고쳤거나 다시 세지 못했으면 알린다."""
    rows = [['교과', '5-1', '5-2', '계', '6-1', '6-2', '계'], ['국어', '93', '102', '195', '102', '102', '204'], ['사회', '56', '66', '122', '69', '69', '138'], ['수학', '67', '67', '134', '68', '68', '136'], ['과학', '43', '51', '94', '51', '51', '102'], ['소계', '259', '286', '545', '209', '209', '418'],
            ['자율활동', '51', '38', '89', '51', '36', '87'], ['진로활동', '5', '5', '10', '5', '5', '10'], ['소계', '56', '43', '99', '56', '41', '97'], ['총계', '315', '329', '644', '346', '331', '677']]
    g = put(tmp_path, rows, {'값': {'1,1': '100', '3,1': '70', '1,4': '103'}})
    said = capsys.readouterr().out
    assert [g.say(5, 1), g.say(5, 3), g.say(9, 1), g.say(9, 3), g.say(5, 4)] == ['269', '555', '325', '654', '209'] and "5,4 '209'" in said and '다시 세지 못해' in said


def test_blank_cells_of_the_workbook_do_not_erase(tmp_path, capsys):
    """비고가 빈 엑셀의 네모를 붙여도 계획서의 비고는 남는다. '값'의 null은 건너뛴다."""
    rows, wb = [['교과', '1-1', '1-2', '비고'], ['국어', '119', '122', '한글 책임교육'], ['수학', '62', '66', '놀이 수학']], Workbook()
    for row in (['교과', '1-1', '1-2', '비고'], ['국어', 120, 125, None], ['수학', 60, 66, None]):
        wb.active.append(row)
    wb.save(tmp_path/'편제.xlsx')
    g = put(tmp_path, rows, {'처음': '1,1', '자료': '편제.xlsx', '곳': 'B2:D3'}, above='1학년')
    assert [g.say(1, c) for c in (1, 2, 3)] == ['120', '125', '한글 책임교육'] and '그대로 둔 글' in capsys.readouterr().out
    (tmp_path/'둘').mkdir()
    assert put(tmp_path/'둘', rows, {'값': {'1,1': '120', '1,3': None}}, above='1학년').say(1, 3) == '한글 책임교육'


def test_numbers_in_headings(tmp_path):
    """'2-1. 1학년 편제'는 2학년 1학기가 아니고, '2022 개정 교육과정'은 자료의 학년도가 아니다."""
    rows = [['교과', '1학기', '2학기'], ['국어', '119', '122'], ['수학', '62', '66'], ['바른생활', '34', '38']]
    data = [['2022 개정 교육과정 학년별 시수', None, None, None, None], ['교과', '1-1', '1-2', '2-1', '2-2'], ['국어', 120, 125, 118, 119], ['수학', 60, 65, 63, 64], ['바른생활', 36, 35, 37, 34]]
    g = matched(tmp_path, rows, data, ['A1:E1'], '2-1. 1학년 편제', sheet_name='편제')
    assert [[g.say(r, c) for c in (1, 2)] for r in (1, 2, 3)] == [['120', '125'], ['60', '65'], ['36', '35']]


def test_same_as_last_year_means_the_row_of_that_name(tmp_path):
    """새줄의 '='. 짝지어진 줄이 아니라 이름이 같은 작년 줄의 칸을 지킨다. 그런 줄이 없으면 멈춘다."""
    rows = [['교과', '3-1', '3-2', '비고'], ['국어', '86', '99', '한글 책임교육'], ['독서인문', '19', '0', '학교자율시간'], ['사회', '49', '51', '지역화 자료'], ['수학', '68', '68', '놀이 수학']]
    new = [['국어', '92', '99', '='], ['사회', '=', '=', '='], ['디지털 소양', '0', '17', '학교자율시간'], ['수학', '=', '=', '=']]
    g = put(tmp_path, rows, {'머리': 1, '새줄': new})
    assert [g.say(2, c) for c in range(4)] == rows[3] and g.say(1, 3) == '한글 책임교육' and g.say(4, 3) == '놀이 수학'
    (tmp_path/'둘').mkdir()
    with pytest.raises(Problem, match='이름이 같은 줄이 없습니다'):
        put(tmp_path/'둘', rows, {'머리': 1, '새줄': [*new, ['체육', '=', '=', '수영']]})


def test_shared_numbers_beside_separate_names(tmp_path, capsys):
    """자율, 동아리, 진로가 이름은 따로이고 기준과 이수시수 칸은 하나인 표. null을 위 칸에 이어진 자리로 읽어야 한다."""
    rows = [['교과', '기준', '1학기', '2학기', '계', '이수시수'], ['국어', '204', '102', '102', '204', '204'], ['수학', '136', '68', '68', '136', '136'], ['자율활동', '102', '40', '42', '82', '102'], ['동아리활동', None, '5', '5', '10', None], ['진로활동', None, '5', '5', '10', None]]
    new = [*rows[1:3], ['자율활동', '102', '44', '42', '=', '='], ['진로활동', None, '5', '5', '=', None]]
    g = put(tmp_path, rows, {'머리': 1, '새줄': new}, {(3, 1): 3, (3, 5): 3})
    assert g.cells[3, 1] == ('102', 2, 1) and g.cells[3, 5] == ('96', 2, 1) and g.say(3, 4) == '86' and '셈이 맞지' not in capsys.readouterr().out


def test_a_shorter_text_lowers_the_row(tmp_path):
    """작년의 긴 글에 맞춰 늘어난 줄은 새 글이 짧으면 낮춘다. 높이가 남으면 표가 다음 쪽으로 밀려 거의 빈 쪽이 생긴다."""
    long, line = '별빛을 보고 적는다. '*12, '</hp:t></hp:run><hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000"/>'
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('평가'), tall([['영역', '잘된 점'], ['Ⅰ. 자치', long], ['Ⅱ. 수업', long]], {})]])
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = next(n for n in parts if 'section0' in n)
    body = parts[name].decode()
    assert body.count(long+line) == 2
    body = body.replace(long+line, long+line.replace('vertpos="0" vertsize="1000"', 'vertpos="7200" vertsize="1000" spacing="600"'))
    with zipfile.ZipFile(src, 'w') as z:
        for n, data in parts.items():
            z.writestr(n, body.replace('height="1000"/><hp:cellMargin', 'height="8300"/><hp:cellMargin').encode() if n == name else data)
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', '값': {'1,1': '별빛을 본다.'}}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    tall_ = lambda r: int(cells_of(outer_tables(Book(tmp_path/'결과.hwpx').tops(0)[2])[0])[r, 1].find(P+'cellSz').get('height'))
    assert tall_(1) < 5000 and tall_(2) == 8300


def test_subtitles_do_not_spread(tmp_path):
    """소제목은 굵고 본문은 보통인 칸에 줄 수가 다른 글을 넣는다. 소제목은 소제목을, 본문은 본문을 본뜬다."""
    cell = lambda *rows: ''.join(p(s, char) for s, char in rows)
    tbl_ = table([['Ⅰ. 자치', '별']]).replace(p('별'), cell(('◆ 소통', 2), ('별빛을 함께 본다.', 0), ('달마다 나눈다.', 0), ('◆ 참여', 2), ('구름을 적는다.', 0)))
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('평가'), tbl_]])
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', '값': {'0,1': '새 바람이 분다.\n◆ 책임교육\n숲을 걷는다.\n물길을 살핀다.\n◆ 나눔\n숲길을 알린다.\n모두 함께 한다.'}}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    book = Book(tmp_path/'결과.hwpx')
    base = {c.get('id'): c.get('height') for c in book.head.iter('{http://www.hancom.co.kr/hwpml/2011/head}charPr')}
    rows = cells_of(outer_tables(book.tops(0)[2])[0])[0, 1].findall(P+'subList/'+P+'p')
    big = [base[q.find(P+'run').get('charPrIDRef')] for q in rows]
    assert [text(q)[:1] == '◆' for q in rows] == [x == big[1] for x in big] and len(set(big)) == 2


def test_cells_that_were_always_narrow_are_not_reported(tmp_path):
    """원래부터 낱말이 쪼개져 있던 칸에서 날짜 숫자만 바꾸면 알리지 않는다. 더 긴 말을 넣었을 때만 알린다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), tall([['7.13.~7.17.별빛주간', '가']], {})]]))
    ruler, tc = lines.Ruler(book), cells_of(outer_tables(book.tops(0)[1])[0])[0, 0]
    set_cell(tc, '7.12.~7.16.별빛주간')
    assert not list(lines.split_words(book, ruler))
    set_cell(tc, '7.12.~7.16.별빛구름관찰주간운영')
    assert len(list(lines.split_words(book, ruler))) == 1


def test_finding_tables_by_any_word(tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('별빛 시수'), table([['가', '나'], ['1', '2']]), p('구름 평가'), table([['다', '라'], ['3', '4']])]])
    fill.main([str(src), '--list', '시수', '평가'])
    assert len(capsys.readouterr().out.splitlines()) == 2
    fill.main([str(src), '--list', '바람'])
    assert '든 표가 없습니다' in capsys.readouterr().out


def test_missing_hours_are_noticed(tmp_path, capsys):
    """받은 편제에 학교자율시간이 빠졌으면 합이 그만큼 적다. 어느 학년인지 알린다."""
    rows = [['교과', '1학기', '2학기'], ['국어', '86', '99'], ['학교자율시간', '29', '0'], ['수학', '68', '68'], ['사회', '51', '51']]
    matched(tmp_path, rows, [['교과', '1학기', '2학기'], ['국어', 87, 99], ['수학', 68, 68], ['사회', 51, 51]], above='다. 3학년', sheet_name='3학년')
    said = capsys.readouterr().out
    assert '3학년 424(작년 452)' in said and '2,1(3학년 1학기 학교자율시간)' in said


def grown(rng, level):
    """영역 > 세부 영역 > 지표로 묶인 평가표. ([영역, 세부 영역, 지표, 점수] 줄들, 합친 칸)"""
    rows, spans = [], {}
    for a in rng.sample('가나다라마', rng.randint(2, 4)):
        top = len(rows)
        for b in range(rng.randint(1, 3) if level > 1 else 1):
            start = len(rows)
            for k in range(rng.randint(1, 3)):
                rows.append([f'{a} 영역' if len(rows) == top else None, *([f'{a}-{b}' if k == 0 else None] if level > 1 else []), f'{a}{b} 지표 {rng.randint(1, 9)}', str(rng.randint(40, 99))])
            if level > 1 and len(rows)-start > 1:
                spans[start+1, 1] = len(rows)-start
        if len(rows)-top > 1:
            spans[top+1, 0] = len(rows)-top
    return rows, spans


@pytest.mark.parametrize('seed', range(24))
def test_any_table_becomes_any_other(tmp_path, seed):
    """평가표를 전혀 다른 짜임으로 바꿔도 칸마다 적은 글이 제자리에 있다. 두 겹 묶음에서 말없이 틀리거나 멈추던 것이다."""
    rng = random.Random(seed)
    level = 1+seed % 2
    (old, spans), (new, after) = grown(rng, level), grown(rng, level)
    g = put(tmp_path, [['영역', '세부 영역', '지표', '점수'][:1 if level == 1 else 2]+['지표', '점수'], *old], {'머리': 1, '새줄': new}, spans, '평가지표')
    assert covered(tmp_path/'결과.hwpx') and {o: x for o, x in g.cells.items() if o[0]} == {(r+1, c): (s, after.get((r+1, c), 1), 1) for r, row in enumerate(new) for c, s in enumerate(row) if s is not None}


@pytest.mark.parametrize('seed', range(20))
def test_totals_follow_new_rows(tmp_path, seed):
    """시수표에 교과를 더하고 빼고 고친다. 합계는 '='로만 적는다. 소계, 총계, 계, 증감이 모두 참값이다."""
    rng, names, extra = random.Random(seed), ['국어', '사회', '수학', '과학', '체육', '음악'], ['학교자율시간', '실과', '영어']
    grouped = seed % 2 == 0
    val = lambda: (rng.randint(30, 70), rng.randint(30, 70), rng.choice([68, 102, 136]))
    old = {'교과': {n: val() for n in rng.sample(names, 4)}, '창체': {n: val() for n in ('자율활동', '동아리활동', '진로활동')}}
    new = {g: dict(x) for g, x in old.items()}
    new['교과'].pop(rng.choice([*new['교과']]))
    new['교과'][extra[seed % 3]] = val()
    n = rng.choice([*new['창체']])
    new['창체'][n] = val()

    def rows_of_(world, was=None):
        out, tops, whole = [], {}, [0, 0, 0]
        line = lambda label, group, t, keep: [*([group] if grouped else []), label, *(['='] * 5 if keep == 2 else [str(t[2]), str(t[0]), str(t[1]), *(['='] * 2 if keep else [str(t[0]+t[1]), str(t[0]+t[1]-t[2])])])]
        for g, some in world.items():
            tops[len(out)+1, 0] = len(some)
            for k, (name, t) in enumerate(some.items()):
                out.append(line(name, g if k == 0 else None, t, was is not None and name in was[g]))
            tot = [sum(t[i] for t in some.values()) for i in range(3)]
            whole = [a+b for a, b in zip(whole, tot, strict=True)]
            out.append(line(None if grouped else '소계', '소계', tot, 2*(was is not None)))
        out.append(line(None if grouped else '총계', '총계', whole, 2*(was is not None)))
        return out, {**({at: h for at, h in tops.items()} if grouped else {}), **({(r+1, 0): (1, 2) for r, row in enumerate(out) if row[0] in ('소계', '총계')} if grouped else {})}
    was, spans = rows_of_(old)
    want, _ = rows_of_(new)
    head = [*(['영역'] if grouped else []), '교과', '기준', '1학기', '2학기', '계', '증감']
    g = put(tmp_path, [head, *was], {'머리': 1, '새줄': rows_of_(new, old)[0]}, spans)
    assert [[g.cells[r+1, c][0] if (r+1, c) in g.cells else None for c in range(g.width)] for r in range(len(want))] == want


def test_the_result_is_read_again(tmp_path, monkeypatch):
    """채운 표를 다시 읽어 한 칸이라도 바라던 것과 다르면 파일을 만들지 않는다."""
    real = fill.apply.apply
    monkeypatch.setattr(fill.apply, 'apply', lambda book, t, *a: real(book, {**t, '고침': t['고침'][:-1]}, *a))
    with pytest.raises(Problem, match='적으신 것과 1칸 달라'):
        put(tmp_path, [['교과', '1학기', '2학기'], ['국어', '99', '98'], ['수학', '68', '68']], {'값': {'1,1': '100', '2,2': '70'}})
    assert not (tmp_path/'결과.hwpx').exists()


RESULT = [['영역', '평가 결과', None], [None, '잘된 점', '고칠 점'], ['Ⅰ. 학교자치', '소통이 잘 된다', '회의를 줄인다'], ['Ⅱ. 수업', '나눔이 있다', '평가를 알린다'], ['종합의견', '두루 좋았다', None]]


@pytest.mark.parametrize('rows', [RESULT[2:4], [['Ⅰ. 학교자치', '새 말', '새 일'], ['Ⅱ. 교육과정', '가', '나\n다'], ['Ⅲ. 안전', '라', '마'], ['Ⅳ. 디지털', '바', '사'], ['종합의견', '끝', None]]], ids=['줄어듦', '늘어남'])
def test_evaluation_rows_follow_the_school_form(tmp_path, rows):
    """줄이 늘거나 줄어도 그 학교 표의 칸 모양을 본뜬다. 두 칸을 합친 '종합의견' 줄은 합친 줄에만 맞춘다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('학교평가 결과'), tall(RESULT, {(0, 0): 2, (0, 1): (1, 2), (4, 1): (1, 2)})]])
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', '머리': 2, '새줄': rows}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    g = seen(tmp_path/'결과.hwpx')
    assert covered(tmp_path/'결과.hwpx') and g.height == 2+len(rows) and [[g.cells[at][0] if (at := (r, c)) in g.cells else None for c in range(3)] for r in range(2, g.height)] == rows


@pytest.mark.parametrize('rows', [
    [['Ⅰ. 자치', 'Ⅰ-1', '90'], [None, 'Ⅰ-2', '80'], [None, 'Ⅰ-3', '70'], ['Ⅱ. 수업', 'Ⅱ-1', '60']],
    [['Ⅰ. 자치', 'Ⅰ-2', '80'], ['새 영역', '새-1', '55'], [None, '새-2', '54'], ['Ⅱ. 수업', 'Ⅱ-1', '60'], [None, 'Ⅱ-2', '61'], [None, 'Ⅱ-3', '62']],
    [['Ⅱ. 수업', 'Ⅱ-1', '60'], [None, 'Ⅱ-2', '50']]], ids=['묶음 안에서', '새 묶음', '묶음이 빠짐'])
def test_grouped_rows_are_rebuilt(tmp_path, rows):
    """영역마다 아래로 합친 칸이 있는 평가지표 표. 묶음이 늘고 줄고 새로 생겨도 합친 칸이 맞는다."""
    old = [['영역', '지표', '점수'], ['Ⅰ. 자치', 'Ⅰ-1', '91'], [None, 'Ⅰ-2', '82'], ['Ⅱ. 수업', 'Ⅱ-1', '73'], [None, 'Ⅱ-2', '64']]
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('평가지표'), table(old, spans={(1, 0): 2, (3, 0): 2})]])
    save_json(tmp_path/'채우기.json', [{'표': '0/2#0', '머리': 1, '새줄': rows}])
    fill.main([str(src), str(tmp_path/'채우기.json'), str(tmp_path/'결과.hwpx')])
    g, name, want = seen(tmp_path/'결과.hwpx'), '', []
    for row in rows:
        name = row[0] or name
        want.append([name, *row[1:]])
    assert covered(tmp_path/'결과.hwpx') and rows_of(outer_tables(Book(tmp_path/'결과.hwpx').tops(0)[2])[0])[1:] == want
    assert sum(at[1] == 0 for at in g.cells) == 1+sum(row[0] is not None for row in rows)


def test_wrong_shapes_are_explained(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('학교평가 결과'), tall(RESULT, {(0, 0): 2, (0, 1): (1, 2), (4, 1): (1, 2)})]])
    for n, (job, word) in enumerate((({'새줄': [['Ⅰ', '가']]}, '칸 수가 다릅니다'), ({'처음': '9,0', '줄': [['가']]}, '칸이 없습니다'), ({'처음': '4,1', '줄': [['가', '나']]}, '합친 칸입니다'), ({'값': {'0,2': '가'}}, '합쳐져 있습니다'), ({}, "'값', '처음', '새줄'"))):
        save_json(tmp_path/f'{n}.json', [{'표': '0/2#0', **job}])
        with pytest.raises(Problem, match=word):
            fill.main([str(src), str(tmp_path/f'{n}.json'), str(tmp_path/'결과.hwpx')])


# ── 스킬에 든 기준표 ──
STANDARD = {'이름': '시험 기준표', '쪽수': 12, '묶음': {'1-1': '하늘을 살피는 교육'}, '과제': [
    {'번호': f'1-1-{n}', '이름': name, '쪽': 5+n, '한줄': '하늘을 본다.', '항목': [{'쪽': 5+n, '글': said, '갈래': '의무', '대상': '모든 학년', '신규': n == 2, '부서': ['과학정보'], '찾을말': ['별빛']}]}
    for n, (name, said) in enumerate((('별빛 관찰 교육 강화', '별빛 관찰 교육을 모든 학년이 연 2회 이상 한다'), ('구름 기록 문화 확산', '구름 기록 주간을 학기마다 연다'), ('바람 재기 활성화', '바람 재기 자료를 나눠 준다'), ('물길 지키기 실천', '물길 살피기를 5학년이 한다'), ('숲길 걷기 내실화', '숲길 걷기를 봄가을에 한다')), 1)]}


def test_the_built_in_standard_reads_like_the_pdf(tmp_path, monkeypatch, capsys):
    """PDF 자리에 '서울2027'이라고 적으면 스킬에 든 기준표로 같은 검사를 한다."""
    save_json(tmp_path/'기준표.json', STANDARD)
    monkeypatch.setattr(standard, 'STANDARD', tmp_path/'기준표.json')
    pages, tasks = sheet.read_pdf('서울2027')
    assert tasks['1-1-2'] == '구름 기록 문화 확산' and sheet.task_pages(pages, tasks) == {'1-1-1': (6, 6), '1-1-2': (7, 7), '1-1-3': (8, 8), '1-1-4': (9, 9), '1-1-5': (10, 11)}
    assert sheet.quoted('별빛 관찰 교육을 모든 학년이 연 2회 이상 한다', pages, 6) == 6 and pages.fresh == [(7, '– 구름 기록 주간을 학기마다 연다')]
    outline.main(['서울2027'])
    outline.main(['서울2027', '--show', '6'])
    said = capsys.readouterr().out
    assert '과제 5개' in said and '1-1-1 별빛 관찰 교육 강화 (6쪽)' in said and '(의무 · 모든 학년 · 과학정보 · 찾기 별빛)' in said
    assert standard.policy('주요업무.pdf') == '주요업무.pdf' and not standard.policy('사업표.xlsx')


def test_duties_are_looked_up_in_the_plan(tmp_path, monkeypatch, capsys):
    """기준표의 의무마다 계획서의 어디에 어떤 횟수로 적혀 있는지 먼저 보여 준다. 없으면 없다고 한다."""
    save_json(tmp_path/'기준표.json', {**STANDARD, '과제': [{**x, '항목': [{**x['항목'][0], '찾을말': [w]}]} for x, w in zip(STANDARD['과제'], ('별빛', '구름', '바람', '물길', '숲길'), strict=True)]})
    monkeypatch.setattr(standard, 'STANDARD', tmp_path/'기준표.json')
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('별빛을 좋아한다.'), p('별빛 관찰 교육을 연 1회 한다.'), table([['구름 기록', '학기마다']])]])
    outline.main([str(src), '--against', '서울2027'])
    said = capsys.readouterr().out
    assert said.index('[0/2]') < said.index('[0/1]') and '[0/3#0:0] 구름 기록' in said and '계획서에 없음(찾은 말: 바람)' in said and '하나도 없는 것 3개' in said
    with pytest.raises(Problem, match='기준표'):
        outline.main([str(src), '--against', str(src)])


@pytest.mark.parametrize('name, said', [('편제.xls', 'xlsx로 저장'), ('평가.hwp', 'hwp.py convert'), ('평가.docx', '한글에서 열어'), ('평가.pdf', '--read'), ('깨진.xlsx', '다시 저장')])
def test_files_a_school_may_hand_over(tmp_path, name, said):
    """받은 자료가 옛 엑셀, HWP, 워드, PDF일 때. 모두 'HWP는 바꾸세요'라고 하면 어떻게 할지 모른다."""
    (tmp_path/name).write_bytes(b'x')
    with pytest.raises(Problem, match=said):
        fill.main([str(tmp_path/name), '--show'])


@pytest.mark.parametrize('flags, said', [(3, '암호가 걸린'), (5, '배포용으로'), (1, None)])
def test_a_locked_document_is_told_before_opening(tmp_path, monkeypatch, flags, said):
    """암호를 건 HWP를 그대로 열면 암호를 묻는 창이 떠서 끝나지 않는다."""
    pythoncom = pytest.importorskip('pythoncom')
    from win32com import storagecon as c
    how = c.STGM_CREATE | c.STGM_READWRITE | c.STGM_SHARE_EXCLUSIVE
    disk = pythoncom.StgCreateDocfile(str(tmp_path/'계획서.hwp'), how, 0)
    head = disk.CreateStream('FileHeader', how, 0, 0)
    head.Write(b'HWP Document File'.ljust(32, b'\0')+bytes([0, 1, 1, 5])+bytes([flags, 0, 0, 0])+bytes(216))
    head.Commit(0)
    disk.Commit(0)
    del head, disk
    monkeypatch.setattr(hwp, 'hangul', lambda *a, **k: 1)
    ask = [str(x) for x in ('convert', tmp_path/'계획서.hwp', tmp_path/'v01.hwpx')]
    if not said:
        return hwp.main(ask)
    with pytest.raises(Problem, match=said):
        hwp.main(ask)


def test_an_encrypted_hwpx_is_told(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('하늘')]])
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    with zipfile.ZipFile(tmp_path/'암호.hwpx', 'w') as z:
        for n, data in parts.items():
            z.writestr(n, bytes(range(256)) if 'section' in n else data)
    with pytest.raises(Problem, match='암호를 걸었거나'):
        Book(tmp_path/'암호.hwpx')


def test_a_report_in_pdf_is_read(tmp_path, capsys):
    """학교평가서를 PDF로 받으면 글로 읽는다. 종이를 뜬 그림뿐이거나 깨진 파일이면 그렇게 말한다."""
    fitz = pytest.importorskip('pymupdf')
    with fitz.open() as d:
        d.new_page().insert_text((60, 80), '학부모 만족도 94.2%', fontname='korea')
        d.save(tmp_path/'평가.pdf')
    with fitz.open() as d:
        d.new_page()
        d.save(tmp_path/'그림.pdf')
    (tmp_path/'깨진.pdf').write_bytes(b'%PDF-1.4')
    outline.main([str(tmp_path/'평가.pdf'), '--read', str(tmp_path/'읽기')])
    assert '94.2%' in (tmp_path/'읽기'/'평가.txt').read_text(encoding='utf-8')
    for name, said in (('그림', '글이 없습니다'), ('깨진', '열 수 없습니다')):
        with pytest.raises(Problem, match=said):
            outline.main([str(tmp_path/f'{name}.pdf'), '--read', str(tmp_path/'읽기')])


def test_the_shipped_standard_is_sound():
    """배포하는 기준표. 과제 71개가 차례대로 있고, 항목마다 쪽과 갈래가 있고, 사람 이름이 없다."""
    t = load_json(standard.STANDARD)
    codes = [x['번호'] for x in t['과제'] if x['번호'][0].isdigit()]
    assert len(codes) == 71 and codes == sorted(codes, key=lambda c: tuple(map(int, c.split('-')))) and sum(len(x['항목']) for x in t['과제']) > 150
    for x in t['과제']:
        assert x['항목'] or x.get('해당없음'), x['번호']
        for item in x['항목']:
            assert item['갈래'] in ('의무', '바뀜', '학교', '신청', '도움') and (not x['번호'][0].isdigit() or x['쪽'] <= item['쪽'] <= x['쪽']+4) and 8 <= len(item['글']) <= 160 and item['부서'], (x['번호'], item)
    pages, tasks = sheet.read_pdf('서울2027')
    assert len(sheet.task_pages(pages, tasks)) == 71


def test_nothing_the_skill_needs_is_left_out_of_the_repository():
    """학교 자료를 막으려고 적은 .gitignore가 기준표까지 막으면, 내 컴퓨터에서는 되는데 받아 간 학교에서는 안 된다."""
    root = standard.STANDARD.parent.parent
    if not shutil.which('git') or not (root/'.git').exists():
        pytest.skip('깃 저장소가 아니다')
    git = lambda *a, **k: subprocess.run(['git', '-C', str(root), '-c', 'core.quotepath=false', *a], capture_output=True, encoding='utf-8', check=False, **k).stdout.split('\n')
    needed = [f.relative_to(root).as_posix() for d in ('자료', 'examples', 'references', 'scripts') for f in (root/d).iterdir() if f.is_file() and f.suffix != '.pyc']
    assert not [f for f in needed if f not in git('ls-files', '-co', '--exclude-standard')] and '자료/2027 서울교육 기준표.json' in needed


# ── 연도 ──
def scanned(tmp_path, *body):
    src = write(tmp_path/'글.hwpx', [[first('앞'), *body]])
    year.main(['scan', str(src), str(tmp_path/'연도.json'), '--from', '2026'])
    return [(r['위치'], r['제안']) for r in load_json(tmp_path/'연도.json')['연도']]


def test_school_events_are_not_laws(tmp_path):
    """날짜 뒤에 '시행', '개정'이 나와도 요일까지 적힌 것은 학교 일정이다. 법과 규정의 날짜는 그대로 둔다."""
    rows = ['별빛 관찰 진단: 2026. 3. 10.(화) 전학년 시행', '2026. 4. 10.(금) 생활규정 개정 심의', '교육부훈령 제12호(2026. 2. 12.)에 따른다.', '이 규정은 2026년 3월 1일부터 시행한다.', '[시행 2026. 1. 22.]', '별빛지침(2026.3.1.시행)', '2026. 3. 1. 개정']
    assert [x for _, x in scanned(tmp_path, *map(p, rows))] == ['날짜 확인', '날짜 확인', '그대로', '그대로', '그대로', '그대로', '그대로']


def test_titles_of_last_years_contents_are_asked(tmp_path, capsys):
    """예산서, 업무분장, 학사일정은 제목만 올리면 작년 내용이 새것으로 읽힌다. 지난해 일을 적은 표는 날짜와 제목을 한꺼번에 묻는다."""
    past = table([['때', '한 일'], ['2025. 11월', '2025 별빛 설문'], ['2025. 12월', '2026 교육과정 편성 설문'], ['2026. 1월', '2026 계획 협의']])
    got = scanned(tmp_path, p('2026학년도 세입예산명세서'), p('2026학년도 업무분장'), p('2026학년도 학사일정'), p('2026학년도에는 별빛을 본다.'), past)
    assert [x for at, x in got if at != '0/5'] == ['정하기', '정하기', '정하기', '+1'] and {x for at, x in got if at == '0/5'} == {'정하기'} and "'그대로' 둡니다" in capsys.readouterr().out
    year.main(['set', str(tmp_path/'연도.json'), '그대로', '--at', '0/5#0'])
    assert sum(r['할일'] == '그대로' for r in load_json(tmp_path/'연도.json')['연도']) == 6
    for more in (['--at', '표 다섯'], ['--no', '첫째']):
        with pytest.raises(Problem, match='읽을 수 없습니다'):
            year.main(['set', str(tmp_path/'연도.json'), '그대로', *more])


def test_years_in_headers_are_raised(tmp_path, capsys):
    """쪽마다 찍히는 머리말의 '2026 하늘초 교육계획'. 본문이 아니라 찾지 못했고, 있다고 알리지도 않았다."""
    head = p(raw='<hp:ctrl><hp:header id="1" applyPageType="BOTH"><hp:subList><hp:p id="0" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t>20</hp:t></hp:run><hp:run charPrIDRef="1"><hp:t>26 하늘초 교육계획</hp:t></hp:run></hp:p></hp:subList></hp:header></hp:ctrl><hp:t>본문은 2026학년도다.</hp:t>')
    assert scanned(tmp_path, head) == [('0/1', '+1'), ('0/1', '+1')]
    year.main(['accept', str(tmp_path/'연도.json')])
    year.main(['apply', str(tmp_path/'글.hwpx'), str(tmp_path/'연도.json'), str(tmp_path/'새.hwpx')])
    q = Book(tmp_path/'새.hwpx').tops(0)[1]
    assert ''.join(t.text for t in next(q.iter(P+'header')).iter(P+'t')) == '2027 하늘초 교육계획' and text(q) == '본문은 2027학년도다.'


def test_a_state_of_affairs_keeps_its_date(tmp_path):
    """'2026. 3. 1. 기준' 학생 현황은 해만 올리면 작년 수가 올해 수로 읽힌다."""
    assert [x for _, x in scanned(tmp_path, p('학생 수(2026. 3. 1. 현재)'), p('2026년 4월 기준 현황'))] == ['정하기', '정하기']


def test_headers_follow_into_the_department_file(tmp_path):
    """앞 부서의 문단에 걸어 둔 머리말은 뒤 부서의 쪽에도 찍힌다. 부서 파일로 떼어 낼 때 함께 옮긴다. 제 것이 있으면 제 것을 쓴다."""
    head = lambda said, side: p(raw=f'<hp:ctrl><hp:header id="1" applyPageType="{side}"><hp:subList><hp:p id="0" paraPrIDRef="0" styleIDRef="0"><hp:run charPrIDRef="0"><hp:t>{said}</hp:t></hp:run></hp:p></hp:subList></hp:header></hp:ctrl><hp:t>{said}을 건 줄</hp:t>')
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), head('옛 별', 'BOTH'), head('짝수 별', 'EVEN'), head('홀수 별', 'ODD'), p('하늘'), p('바다'), head('새 별', 'ODD'), p('숲')]]))
    seen_ = lambda lo, hi: [(h.get('applyPageType'), ''.join(t.text for t in h.iter(P+'t'))) for h in clip(book, [(0, lo, hi)])[0][0].iter(P+'header')]
    assert seen_(4, 6) == [('EVEN', '짝수 별'), ('ODD', '홀수 별')] and seen_(6, 8) == [('EVEN', '짝수 별'), ('ODD', '새 별')] and seen_(2, 3) == [('BOTH', '옛 별'), ('EVEN', '짝수 별')] and seen_(0, 1) == []
    assert clip(book, [(0, 4, 6)])[0][0].findall(P+'run')[0].find(P+'secPr') is not None
    two = Book(write(tmp_path/'둘.hwpx', [[first('앞'), head('옛 별', 'BOTH')], [first('둘째 구역'), box('바다부'), p('하늘')]]))
    cover, plain = clip(two, [(1, 1, 3)])[0]
    assert next(cover.iter(P+'header'), None) is None and next(plain.iter(P+'header'), None) is not None          # 쪽에 꼭 찬 표지의 표를 밀지 않게 다음 문단에 건다
    assert [''.join(t.text for t in h.iter(P+'t')) for h in clip(two, [(1, 2, 3)])[0][0].iter(P+'header')] == ['옛 별']          # 구역이 바뀌어도 이어진다


@pytest.mark.parametrize('said, want', [
    ('별빛 주간: 4.6~4.10', '4.5~4.9'), ('별빛 주간: 4.6.~10.', '4.5.~9.'), ('구름 교실 10.19.~10.30.', '10.18.~10.29.'), ('측정 기간(3-6학년, 4.6-4.24)', '4.5-4.23'), ('바람 주간 6.29~7.3', '6.28~7.2'), ('숲 주간 8.31.~9.4.', '8.30.~9.3.'),
    ('별빛 만족도 4.6~4.10', None), ('높이 4.6~4.10', None), ('별빛 활동 2.1~2.3절', None), ('구름 관찰 4.6.~4.', None), ('별빛 활동 2월 4~5주', None)], ids=lambda x: str(x))
def test_ranges_without_weekdays(tmp_path, said, want):
    """요일 없이 적은 기간. 작년에 월요일에 시작해 금요일에 끝났으면 올해도 그렇게 옮긴다. 점을 빠뜨리거나 뒤의 달을 줄여 적은 것도 읽고, 점수나 절 번호는 건드리지 않는다."""
    got = [(old, new) for _, _, old, new, _, ask, _ in proof.dates(Book(write(tmp_path/'글.hwpx', [[first('앞'), p(said)]])), 2027, proof.calendar(2027, None) if hasattr(proof, 'calendar') else lambda z: False, None) if not ask]
    assert [new for _, new in got] == ([want] if want else [])


def test_departments_know_the_quotes_are_condensed(tmp_path):
    """기준표로 만들면 근거 칸의 글은 책의 문장이 아니다. 부서가 책에서 그 문장을 찾다가 없다고 하지 않게 알린다."""
    said = next(i['글'] for x in load_json(standard.STANDARD)['과제'] for i in x['항목'] if len(i['글']) > 30)
    assert standard.retold([{'원문': said}, {'원문': ''}]) and not standard.retold([{'원문': '별빛 관찰 교육을 달마다 한 번 넘게 한다는 문장'}]) and not standard.retold([])


# ── 확인 전 초안 ──
def test_a_draft_goes_in_without_marks(tmp_path, monkeypatch, capsys):
    """선생님이 보시기 전에 추천대로 넣은 초안을 만든다. 사업표와 엑셀의 확인 칸은 비어 있고, 제외하신 것은 빠진다. 안내문에 초안이라고 적힌다."""
    body = [first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('달마다 본다.'), p('밤에 본다.'), box('숲부'), title('2', '숲길 걷기'), p('걷는다.')]
    src = write(tmp_path/'계획서.hwpx', [body])
    fixes = [{'사업': '1', '작업': '바꾸기', '위치': '0/3', '지금': '달마다', '바꿀': '주마다'}, {'사업': '1', '작업': '바꾸기', '위치': '0/4', '지금': '밤에', '바꿀': '새벽에'}]
    t = {**plan([('하늘부', '0/1-0/4'), ('숲부', '0/5-0/7')], [program('1', '별빛 관찰', '하늘부', '0/2-0/4', 판정='고치기'), program('2', '숲길 걷기', '숲부', '0/6-0/7', 판정='그대로')], fixes)}
    for r, mark in zip(t['고침'], ('', '제외'), strict=True):
        r['확인'] = mark
    for x in t['사업']:
        x['이유'] = '협의록에서 정했다.'
    t['정할것'] = [{'물음': '별빛 관찰(1)을 주마다 할까요?', '추천': '주마다 한다.', '이유': '협의록', '부서': '', '답': ''}]
    save_json(tmp_path/'사업표.json', t)
    (tmp_path/'판정').mkdir()
    save_json(tmp_path/'판정'/'00.json', {'고침': []})
    monkeypatch.setattr(hwp, 'main', lambda argv: __import__('shutil').copyfile(argv[1], argv[2]) and __import__('shutil').copyfile(argv[1].replace('.hwpx', '.기록.json'), argv[2].replace('.hwpx', '.기록.json')) and 0 if argv[0] == 'fit' else 0)
    monkeypatch.setattr(sheet, 'unsettled', lambda *a, **k: [])
    again.main([str(tmp_path/'사업표.json'), str(src), str(pdf_like(tmp_path)), '--to', str(tmp_path/'초안'), '--draft'])
    made = Book(tmp_path/'초안_부서파일'/'하늘부'/'하늘부.hwpx')
    whole = ' '.join(text(q) for q in made.tops(0))
    assert '주마다 본다' in whole and '밤에 본다' in whole and '초안입니다' in (tmp_path/'초안_부서파일'/'하늘부'/'안내.txt').read_text(encoding='utf-8-sig')
    kept = load_json(tmp_path/'사업표.json')
    assert [r['확인'] for r in kept['고침']] == ['', '제외'] and kept['정할것'][0]['답'] == '' and not (tmp_path/'초안_초안표.json').exists()
    wb = load_workbook(tmp_path/'초안_사업표.xlsx')
    assert wb['1 정할 것']['F2'].value in (None, '')
    with pytest.raises(Problem, match='확인을 적지 않고'):
        again.main([str(tmp_path/'사업표.json'), str(src), '서울2027', '--to', str(tmp_path/'둘'), '--draft', '--ok', '전부'])


def test_drafts_do_not_call_it_decided(tmp_path):
    """확인 전에 추천대로 넣어 둔 것을 부서 엑셀에 '이렇게 정함'이라고 적으면 부서는 정해진 줄 안다. 모든 부서가 할 일은 맨 위에 두고 안내문에도 적는다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('달마다 본다.'), p('끝', 2)]]))
    asks = [{'물음': '별빛 관찰(1)을 하늘부가 이어 맡을까요?', '추천': '하늘부가 맡는다.', '이유': '협의록', '부서': '', '답': '추천대로', '초안답': True}, {'물음': '하늘부 이름을 바꿀까요?', '추천': '둔다.', '이유': '', '부서': '', '답': '나중에 정함'},
            {'물음': '지난해 결과 칸을 새로 적어 주시겠어요?', '추천': '새로 적는다.', '이유': '', '부서': '전체', '답': '추천대로', '초안답': True}, {'물음': '별빛 관찰(1)을 몇 명이 할까요?', '추천': '열 명', '이유': '', '부서': '하늘부', '답': ''}]
    for draft in (True, False):
        t = {**plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', 판정='그대로')]), '정할것': [dict(q) for q in asks]}
        if not draft:
            for q in t['정할것']:
                q.pop('초안답', None)
        _, failed, record = fill.apply.apply(Book(book.path), t, True)
        name = tmp_path/f'결과{draft}.hwpx'
        book.save(name)
        save_json(name.with_suffix('.기록.json'), {**record, '초안': draft, '채운표': [{'표': '시수표', '자료': '편제.xlsx', '한 일': '칸 3개를 바꿈', '남은 것': ''}]})
        split.main([str(name), str(tmp_path/f'부서{draft}')])
        ws = load_workbook(tmp_path/f'부서{draft}'/'하늘부'/'바뀐 내용.xlsx')['확인할 것']
        assert [r[0] for r in ws.iter_rows(min_row=2, values_only=True)] == (['모든 부서가 할 일(선생님 확인 전)', '답해 주세요', '초안에 이렇게 넣음(선생님 확인 전)', '나중에 정하기로 함'] if draft else ['모든 부서가 할 일', '답해 주세요', '이렇게 정함', '나중에 정하기로 함'])
        assert '모든 부서가 할 일: 지난해 결과 칸을 새로 적어 주시겠어요? → 새로 적는다.' in (tmp_path/f'부서{draft}'/'하늘부'/'안내.txt').read_text(encoding='utf-8-sig')
        assert load_workbook(tmp_path/f'부서{draft}'/'앞장과 부록'/'바뀐 내용.xlsx')['받은 자료로 채운 표']['A2'].value == '시수표'


def pdf_like(tmp_path):
    save_json(tmp_path/'시험 기준표.json', STANDARD)
    return tmp_path/'시험 기준표.json'


# ── 연도 ──
def test_more_years_are_settled_by_the_tool(tmp_path, capsys):
    """날짜만 적힌 일정, 표지의 '2 0 2 6', 사업마다 되풀이된 지난해 결과, 규정의 시행일을 사람이 하나하나 정하지 않게 한다."""
    import year
    plans = table([['순', '할 일', '때'], ['1', '구성', '2026.3.3.'], ['2', '선출', '2026. 3. 18.(수)'], ['3', '정리', '2027.2.']])
    story = table([['때', '한 일'], ['2025. 3월', '협의'], ['2025. 9월', '설문'], ['2026. 1월', '심의']])
    past = table([['해', '한 일'], ['2019. 3. 1.', '개교'], ['2026. 3. 1.', '증축']])
    body = [first('앞'), p('2 0 2 6'), plans, story, past, *(p('2025 운영 결과 및 시사점') for _ in range(5)), p('① 이 규정은 2026년 3월 1일부터 시행한다.'), p('&lt;개정 2026. 1. 21.&gt;'), p('2026학년도 운영 계획')]
    src = write(tmp_path/'글.hwpx', [body])
    year.main(['scan', str(src), str(tmp_path/'연도.json'), '--from', '2026'])
    assert '사업마다 되풀이된 지난해 결과 5곳' in capsys.readouterr().out
    got = {}
    for r in load_json(tmp_path/'연도.json')['연도']:
        got.setdefault(r['위치'], []).append(r['제안'])
    assert got['0/1'] == ['+1'] and got['0/2'] == ['+1', '날짜 확인', '+1'] and got['0/3'] == ['정하기']*3 and '+1' not in got['0/4']
    assert [got[f'0/{n}'] for n in range(5, 10)] == [['날짜 확인']]*5 and got['0/10'] == ['그대로'] and got['0/11'] == ['그대로'] and got['0/12'] == ['+1']
    year.main(['set', str(tmp_path/'연도.json'), '그대로', '--at', '0/3-0/4'])
    assert '5곳에' in capsys.readouterr().out
    year.main(['accept', str(tmp_path/'연도.json')])
    year.main(['apply', str(src), str(tmp_path/'연도.json'), str(tmp_path/'새.hwpx')])
    made = [text(q) for q in Book(tmp_path/'새.hwpx').tops(0)]
    assert made[1] == '2 0 2 7' and '2027. 3. 18.(수)' in made[2] and '2028.2.' in made[2] and '2025. 3월' in made[3] and made[5] == '2026 운영 결과 및 시사점' and '2026년 3월 1일부터' in made[10]
    with pytest.raises(Problem, match='고를 것을 적으세요'):
        year.main(['set', str(tmp_path/'연도.json'), '+1'])
