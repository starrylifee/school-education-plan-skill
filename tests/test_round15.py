"""열네 번째 회전의 채점과 마지막 검토에서 나온 것: 받은 자료로 채운 표, 지원의 갈래, 제목 상자, 새로 나온 일, 부록의 제목. 모두 가상 계획서다."""
import datetime as dt
from itertools import groupby

from openpyxl import load_workbook
import pytest
from conftest import box, first, p, picture, table, write
from test_fill import STANDARD
from test_round10 import plan, program, title

import apply
import follow
import hwp
from hwpx import P, Book, cells_of, load_json, save_json, set_cell, text
import outline
import proof
import review
import split
import standard
import table as sheet
import year

FILLED = [{'표': '시간 배당 기준', '자료': '편제.xlsx', '한 일': '칸 3개를 바꿈', '남은 것': '2028학년도 칸'}]


def small(tmp_path, tail=()):
    return write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('달마다 본다.'), p('끝', 2), *tail]])


def test_tables_filled_from_received_files_are_in_the_workbook(tmp_path):
    """시수 편제와 학교평가로 채운 앞장의 표는 고침 목록에 없다. 엑셀과 '앞장과 부록' 파일에 따로 알리고, 반영한 뒤에도 기록이 이어진다."""
    src = small(tmp_path)
    save_json(src.with_suffix('.기록.json'), {'채운표': FILLED})
    fix = {'사업': '1', '작업': '바꾸기', '위치': '0/3', '지금': '달마다', '바꿀': '주마다'}
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', 이유='협의록')], [fix]))
    sheet.main([str(tmp_path/'표.json'), str(src), str(tmp_path/'표.xlsx')])
    rows = list(load_workbook(tmp_path/'표.xlsx')['8 받은 자료로 채운 표'].iter_rows(values_only=True))
    assert rows[0] == ('표', '자료', '한 일', '남은 것') and rows[1] == tuple(FILLED[0].values())
    apply.main([str(src), str(tmp_path/'표.json'), str(tmp_path/'결과.hwpx')])
    assert load_json(tmp_path/'결과.기록.json')['채운표'] == FILLED
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    assert load_workbook(tmp_path/'부서'/'앞장과 부록'/'바뀐 내용.xlsx')['받은 자료로 채운 표']['A2'].value == '시간 배당 기준'
    assert '받은 자료로 채운 표' not in load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx').sheetnames


def test_no_such_sheet_without_received_files(tmp_path):
    src = small(tmp_path)
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', 판정='그대로')]))
    sheet.main([str(tmp_path/'표.json'), str(src), str(tmp_path/'표.xlsx')])
    assert not [n for n in load_workbook(tmp_path/'표.xlsx').sheetnames if '받은 자료' in n]


def test_unused_items_show_what_kind_they_are(tmp_path, monkeypatch, capsys):
    """쓰지 않은 항목은 의무부터 갈래와 함께 보여 주고, 교육청이 해 주는 일은 한 줄로 모은다. 갈래가 없으면 부서마다 백 줄씩 읽어야 한다."""
    items = [{'글': '별빛을 처음 보는 학생에게 관찰 자료를 나눠 준다', '갈래': '도움'}, {'글': '망원경 안전 교육을 모든 학년이 연 2회 한다', '갈래': '의무'}, {'글': '별자리 길잡이와 활동지를 만들어 보내 준다', '갈래': '도움'}]
    save_json(tmp_path/'기준표.json', {**STANDARD, '과제': [{**STANDARD['과제'][0], '항목': [{**STANDARD['과제'][0]['항목'][0], **i} for i in items]}, *STANDARD['과제'][1:]]})
    monkeypatch.setattr(standard, 'STANDARD', tmp_path/'기준표.json')
    src = small(tmp_path)
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', 과제=[STANDARD['과제'][0]['번호']])]))
    sheet.main([str(tmp_path/'표.json'), '--left', '서울2027', '하늘부'])
    said = capsys.readouterr().out
    lines = [s.strip() for s in said.splitlines()]
    assert '[의무]' in said, said
    must, aid = next(k for k, s in enumerate(lines) if '[의무]' in s and '연 2회' in s), next(k for k, s in enumerate(lines) if '자료를 나눠' in s)
    assert must < aid and '길잡이' in lines[aid] and src.exists()


def test_every_item_of_the_standard_keeps_its_own_line_and_kind():
    """스킬에 든 기준표. 항목에 다음 과제의 제목이 딸려 오면 갈래를 찾지 못하고, 쓰지 않은 항목 목록이 지저분해진다."""
    pages, kinds = sheet.read_pdf('서울2027')[0], standard.kinds_of('서울2027')
    assert len(pages.items) == len(kinds) > 600 and all(kinds[standard.item_key(s)] for _, s in pages.items)
    assert standard.retold([{'원문': pages.items[7][1]}]) and not standard.retold([{'원문': '책에서 그대로 옮긴 다른 문장이다'}])


@pytest.mark.parametrize('said, want', [('1 | 별빛 관찰 | 하늘부 | 담당 확인', '1별빛 관찰하늘부담당 확인'), ('1 | 별빛 관찰 | 하늘부', None)])
def test_a_title_box_with_two_rows_takes_one_line(tmp_path, said, want):
    """담당부서와 담당자를 두 줄로 적은 제목 상자. 칸 차례대로 | 로 나눠 적으면 채운다. 수가 다르면 칸을 보여 준다."""
    head = table([['8', '숲속 학교', '숲부'], [None, None, '김하늘']], 1, {(0, 0): 2, (0, 1): 2})
    b = Book(write(tmp_path/'글.hwpx', [[first('앞'), head, p('숲에서 배운다.'), box('하늘부'), title('2', '구름 기록'), p('적는다.'), p('부록', 2)]]))
    t = plan([('하늘부', '0/3-0/5')], [program('2', '구름 기록', '하늘부', '0/4-0/5')], [{'작업': '베끼기', '위치': '0/1-0/2', '뒤에': '0/5', '바꿀': said}])
    if want is None:
        assert '칸 4개' in str(apply.apply(b, t, True)[1])
        return
    apply.apply(b, t, True)
    assert want in [text(q).replace('\n', '') for q in b.tops(0)]


def test_called_new_only_with_the_mark(tmp_path):
    """까닭에 '새로 나온'이라고 적으려면 원문에 신규 표시가 있어야 한다. 있던 일을 넓힌 것을 새 일이라고 적으면 부서가 잘못 안다."""
    class Pages(list):
        fresh = [(5, '– 별빛 관찰 나눔터를 연다')]
    rows = [('고침 1', {'원문': '별빛 관찰 나눔터를 연다', '왜': '새로 나온 일이다.'}), ('고침 2', {'원문': '구름 기록을 넓힌다', '왜': '올해 새로 생긴 일이다.'}), ('고침 3', {'원문': '구름 기록을 넓힌다', '왜': '대상이 넓어졌다.'})]
    said = review.called_new(rows, Pages())
    assert len(said) == 1 and '고침 2' in said[0] and '고침 1' not in said[0] and '고침 3' not in said[0]


def test_titles_in_the_appendix_are_told_without_covers(tmp_path):
    """부서 표지가 없는 계획서도, 부록에 같은 생김새의 제목이 있으면 알린다. 말없이 빠지면 맡은 부서가 모른다."""
    body = [first('앞'), title('1', '나들이 준비', '하늘부'), p('적는다.'), title('1', '별빛 관찰', '하늘부'), p('본다.'), title('2', '구름 기록', '숲부'), p('적는다.'), title('3', '숲길 걷기', '숲부'), p('걷는다.'),
            p('부록', 2), title('4', '교구 설비', '하늘부'), p('갖춘다.')]
    b = Book(write(tmp_path/'글.hwpx', [body]))
    t = plan([], [program('1', '별빛 관찰', '하늘부', '0/3-0/4'), program('2', '구름 기록', '숲부', '0/5-0/6'), program('3', '숲길 걷기', '숲부', '0/7-0/8')])
    away = outline.outside(b, t)
    assert [s.split(']')[0] for s in away] == ['[0/1', '[0/10'] and '교구 설비' in away[1]


# ── 마지막 검토에서 나온 것 ──
@pytest.mark.parametrize('gone, left, blocked', [
    ('교직원 성희롱 예방교육을 연 1회 실시한다.', '학생 성희롱 예방교육을 연 1회 실시한다.', True), ('교직원 성희롱 예방교육을 연 1회 실시한다.', '교사 성희롱 예방교육을 연 1회 실시한다.', False),
    ('교직원 성희롱 예방교육을 연 1회 실시한다.', '성희롱 예방교육을 연 1회 실시한다.', False), ('교통안전교육을 학기별 2회 실시한다.', '재난안전교육을 학기별 2회 실시한다.', True), ('교통안전교육을 학기별 2회 실시한다.', '안전교육(교통, 재난)을 학기별 2회 실시한다.', False)])
def test_a_duty_left_for_someone_else_is_not_kept(tmp_path, gone, left, blocked):
    """학생의 예방교육이 같은 횟수로 남았다고 교직원의 의무가 남은 것은 아니다. '○○안전교육'은 안전교육이라는 말만 같다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p(left), p('별을 본다.')]]))
    assert bool(review.vanished_duties({1: [(gone, gone)]}, [(1, {'작업': '지우기', '왜': '겹치는 글을 줄인다'})], book)[0]) == blocked


def test_every_item_of_the_standard_is_listed_until_used(tmp_path, capsys):
    """기준표는 초등학교의 일만 모은 것이다. PDF에서 교육청 일을 어림으로 걸러 내던 말이 들었다고 말없이 빼지 않는다."""
    small(tmp_path)
    tasks = [x for x in load_json(standard.STANDARD)['과제'] if x['번호'].count('-') == 2]
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', 과제=[x['번호'] for x in tasks])]))
    sheet.main([str(tmp_path/'표.json'), '--left', '서울2027', '하늘부'])
    said = capsys.readouterr().out
    assert not [i['글'] for x in tasks for i in x['항목'] if i['갈래'] != '도움' and i['글'][:180] not in said]


@pytest.mark.parametrize('line, want', [('상담 주간: 6. 1.(월)~5.(금)', '5. 31.(월)~6. 4.(금)'), ('상담 주간: 6월 1일~5일', '5월 31일~6월 4일'), ('상담 주간: 6. 8.(월)~12.(금)', '6. 7.(월)~11.(금)')])
def test_a_shortened_month_is_written_when_the_first_day_moves_back(tmp_path, line, want):
    """'6. 1.~5.'의 첫날이 5월로 옮겨 가면 끝날의 달을 적는다. 적지 않으면 '5. 31.~4.'가 된다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p(line)]]))
    assert [f[3] for f in proof.dates(book, 2027, proof.known_holiday, None) if not f[5]] == [want]


@pytest.mark.parametrize('line, want', [('2027. 3. 1. ~ 2028. 2. 28.', ['2027. 3. 1. ~ 2028. 2. 29.']), ('학부모회 임원 선출 2. 20.(금)', ['2. 19.(금)']), ('졸업 앨범 편집 2. 19.(금)', ['2. 18.(금)']), ('임원 모임 2027. 2. 20.(금)', ['2027. 2. 19.(금)'])])
def test_the_last_day_of_february_and_february_before_the_school_year(tmp_path, line, want):
    """2028년 2월의 말일은 29일이다. 2026학년도 계획서의 '2. 20.(금)'은 2026년 2월, '2. 19.(금)'은 2027년 2월이다. 앞의 것은 새 학년도를 준비하는 2월이므로 2027년으로 옮긴다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p(line)]]))
    assert [f[3] for f in proof.dates(book, 2027, proof.known_holiday, None) if not f[5]] == want


def test_a_leap_year_is_told_when_years_go_up(tmp_path, capsys):
    """'2027. 2. 28.'의 해만 올리면 '2028. 2. 28.'이 된다. 말일을 적은 것인지 보라고 알린다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('학년도의 마지막 날은 2027년 2월 28일이다.'), p('2026학년도 계획')]])
    year.main(['scan', str(src), str(tmp_path/'연도.json'), '--from', '2026'])
    year.main(['set', str(tmp_path/'연도.json'), '+1', '--word', '20'])
    year.main(['apply', str(src), str(tmp_path/'연도.json'), str(tmp_path/'새.hwpx')])
    assert "윤년이라" in (said := capsys.readouterr().out) and '0/1' in said and '2028년 2월 28일' in text(Book(tmp_path/'새.hwpx').tops(0)[1])


def test_pictures_lying_on_text_are_pointed_at(tmp_path):
    """글 위에 얹어 둔 그림은 줄이 움직여도 제자리에 있다. 글을 고친 사업에 그런 그림이 있으면 알린다."""
    over, under = (p(raw=f'<hp:rect textWrap="{way}"><hp:pos treatAsChar="{n}"/></hp:rect>') for way, n in (('IN_FRONT_OF_TEXT', 0), ('TOP_AND_BOTTOM', 1)))
    src = write(tmp_path/'글.hwpx', [[first('앞'), title('1', '별빛 관찰'), p('본다.'), over, title('2', '구름 기록'), p('적는다.'), under, title('3', '숲길 걷기'), over]])
    programs = [program('1', '별빛 관찰', '하늘부', '0/1-0/3'), program('2', '구름 기록', '하늘부', '0/4-0/6'), program('3', '숲길 걷기', '숲부', '0/7-0/8')]
    record = {'사업': programs, '고침': [{'사업': '1', '작업': '넣기'}, {'사업': '2', '작업': '넣기'}, {'사업': '3', '작업': '메모'}]}
    assert hwp.covering(src, record) == ['1 별빛 관찰(1개)']


def test_the_days_off_of_2027_add_up_to_the_official_count():
    """2027년 월력요항은 주 5일제로 쉬는 날이 119일, 사흘 넘는 연휴가 열 번이라고 한다. 설날은 중국 달력보다 하루 늦은 2월 7일이다."""
    days = [dt.date(2027, 1, 1)+dt.timedelta(k) for k in range(365)]
    off = [d.weekday() > 4 or proof.known_holiday(d) for d in days]
    runs = [len(list(some)) for rest, some in groupby(off) if rest]
    assert sum(off) == 119 and sum(n >= 3 for n in runs) == 10 and proof.known_holiday(dt.date(2028, 1, 27)) and not proof.known_holiday(dt.date(2025, 7, 17))


def test_numbers_in_neighbouring_cells_are_not_read_as_a_year(tmp_path):
    """쪽수 203과 다음 줄의 번호 4를 붙여 '2034년'이라고 안내문에 적었다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['3', '별빛', '203'], ['4', '구름', '205']]), p('2027학년도와 2026학년도')]]))
    said = split.hints(book.sections.values())[1]
    assert '2027년 1곳' in said and '2026년 1곳' in said and '2034' not in said


def test_what_is_still_last_years_is_listed_for_the_teacher(tmp_path):
    """앞장과 부록에서 해마다 새로 적는 표와 그림인데 이번에 고치지 않은 것. 교육과정부장이 계획을 마무리할 때 채울 곳이다. 고친 표, 부서 계획의 표, 학칙의 표는 넣지 않는다."""
    grid = [['학년', '학생 수', '비고'], ['1학년', '20', ''], ['2학년', '21', '2026. 3. 1.']]
    body = [first('앞'), p('2. 학사 일정'), table([['행사', '날짜'], ['개학', '3. 2.'], ['방학', '7. 20.']]), p('3. 서울교육 방향'), picture('image1'), p('가. 학칙'), table(grid), p('4. 시수표'), table([['교과', '시수'], ['국어', '204'], ['수학', '136']]),
            box('하늘부'), title('1', '별빛 관찰'), table(grid), p('부록', 2), p('1. 학생 현황'), table(grid)]
    src = write(tmp_path/'글.hwpx', [body])
    save_json(tmp_path/'표.json', plan([('하늘부', '0/9-0/11')], [program('1', '별빛 관찰', '하늘부', '0/10-0/11')], [{'작업': '칸', '위치': '0/8#0:1,1', '지금': '204', '바꿀': '203', '사업': ''}]))
    apply.main([str(src), str(tmp_path/'표.json'), str(tmp_path/'결과.hwpx')])
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    rows = list(load_workbook(tmp_path/'부서'/'앞장과 부록'/'바뀐 내용.xlsx')['아직 작년 것인 곳'].iter_rows(min_row=2, values_only=True))
    assert [r[:3] for r in rows] == [('2. 학사 일정', '표 1개', None), ('3. 서울교육 방향', '그림 1개', None), ('1. 학생 현황', '표 1개', '2026')]
    assert '3곳' in (tmp_path/'부서'/'앞장과 부록'/'안내.txt').read_text(encoding='utf-8-sig') and '아직 작년 것인 곳' not in load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx').sheetnames


def test_text_modelled_on_a_bold_label_is_not_all_bold(tmp_path):
    """'잘된 점: 소통이 잘 된다'처럼 앞의 말만 굵은 칸에 새 글을 채우면, 가장 많이 쓰인 모양을 따른다."""
    mixed = p('잘된 점', 1).replace('</hp:run>', '</hp:run><hp:run charPrIDRef="0"><hp:t>: 소통이 잘 되고 서로 돕는다</hp:t></hp:run>', 1)
    b = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['영역', '내용'], ['자치', mixed]])]]))
    cell = next(tc for at, tc in cells_of(next(b.tops(0)[1].iter(P+'tbl'))).items() if at == (1, 1))
    set_cell(cell, '달마다 모여 함께 정한다')
    assert {r.get('charPrIDRef') for r in cell.iter(P+'run') if ''.join(r.itertext()).strip()} == {'0'}


def test_a_page_with_only_a_picture_is_not_empty(tmp_path):
    """제목 한 줄과 그림만 있는 쪽을 거의 빈 쪽이라고 알리지 않는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('사안 처리 단계별 할 일'), picture('image1'), p('별을 본다.'), p('달을 본다.'), p('해를 본다.'), p('빈 쪽의 제목')]])
    assert hwp.drawn(src, ['사안처리단계별할일', '빈쪽의제목']) == {'사안처리단계별할일'}


def test_the_receiving_list_says_the_program_came_in(tmp_path):
    """옮겨 온 사업을 적는 부서 표지의 까닭에 '목록에서 뺀다'고 적지 않는다. 부서가 그대로 읽는 글이라 조사도 받침에 맞춘다."""
    def listing(*names):
        return table([['사업'], [''.join(p(s) for s in names)]])
    body = [first('앞'), box('하늘부'), listing('1. 별빛 관찰', '2. 구름 기록', '3. 바람 재기'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), title('3', '바람 재기'), p('잰다.'), box('숲부'), listing('4. 숲길 걷기', '5. 나무 심기'), title('4', '숲길 걷기'), p('걷는다.'), title('5', '나무 심기'), p('심는다.')]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    t = plan([('하늘부', '0/1-0/8'), ('숲부', '0/9-0/14')], [program('1', '별빛 관찰', '하늘부', '0/3-0/4'), program('2', '구름 기록', '하늘부', '0/5-0/6', '숲부'), program('3', '바람 재기', '하늘부', '0/7-0/8'), program('4', '숲길 걷기', '숲부', '0/11-0/12'), program('5', '나무 심기', '숲부', '0/13-0/14')])
    why = {r['위치'].split('#')[0]: r['왜'] for r in follow.Follow(t, book, *follow.orders(t, book.path)).run()[0] if '목록' in r['왜']}
    assert why['0/2'] == '구름 기록을 숲부로 옮겨 하늘부 표지의 사업 목록에서 뺀다.' and '뺀다' not in why['0/10'] and why['0/10'].endswith('구름 기록을 숲부 표지의 사업 목록에 적는다.')


def test_programs_taken_out_of_the_front_matter_are_told(tmp_path):
    """부서 표지가 없는 계획서에서 앞장의 특색사업을 사업으로 적으면 그 글은 부서 파일로 가고 앞장에는 제목만 남는다. 모을 때 빠뜨리지 않게 알린다."""
    body = [first('앞'), p('4. 특색 교육'), title('', '숲속 학교', '숲부'), p('숲에서 배운다.'), p('5. 학사 일정'), p('3월에 연다.'), title('1', '별빛 관찰', '하늘부'), p('본다.'), title('2', '구름 기록', '하늘부'), p('적는다.'), title('3', '숲길 걷기', '숲부'), p('걷는다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    save_json(tmp_path/'표.json', plan([], [program('특색 1', '숲속 학교', '숲부', '0/2-0/3', 판정='그대로'), program('1', '별빛 관찰', '하늘부', '0/6-0/7', 판정='그대로'), program('2', '구름 기록', '하늘부', '0/8-0/9', 판정='그대로'), program('3', '숲길 걷기', '숲부', '0/10-0/11', 판정='그대로')]))
    apply.main([str(src), str(tmp_path/'표.json'), str(tmp_path/'결과.hwpx')])
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    said = (tmp_path/'부서'/'앞장과 부록'/'안내.txt').read_text(encoding='utf-8-sig')
    assert '사업 1개(숲속 학교 → 숲부)' in said and '제자리에' in said


def test_a_broken_record_of_filled_tables_is_told(tmp_path, capsys):
    """채운 뒤에 파일을 따로 고쳐 이름이 달라지면 무엇을 채웠는지가 엑셀에서 말없이 빠졌다."""
    src = small(tmp_path)
    save_json(tmp_path/'v03_채움.기록.json', {'채운표': FILLED})
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3', 판정='그대로')]))
    sheet.main([str(tmp_path/'표.json'), str(src), str(tmp_path/'표.xlsx')])
    assert 'v03_채움.기록.json에 있습니다' in capsys.readouterr().out


def test_years_in_footnotes_go_up_too(tmp_path, capsys):
    note = p('2026학년도 관찰 계획', extra='<hp:run charPrIDRef="0"><hp:ctrl><hp:footNote><hp:subList>'+p('2026학년도 협의 결과')+'</hp:subList></hp:footNote></hp:ctrl></hp:run>')
    src = write(tmp_path/'글.hwpx', [[first('앞'), note]])
    year.main(['scan', str(src), str(tmp_path/'연도.json'), '--from', '2026'])
    assert len(load_json(tmp_path/'연도.json')['연도']) == 2
    year.main(['set', str(tmp_path/'연도.json'), '+1', '--word', '20'])
    year.main(['apply', str(src), str(tmp_path/'연도.json'), str(tmp_path/'새.hwpx')])
    assert [t.text for t in Book(tmp_path/'새.hwpx').tops(0)[1].iter(P+'t')] == ['2027학년도 협의 결과', '2027학년도 관찰 계획']


def test_a_new_task_the_teacher_is_asked_about_may_be_written(tmp_path):
    """안내서는 새 협의체를 만들자고 추천하면 넣을 글까지 고침으로 적으라고 하는데, 검사는 새 과제를 본문에 바로 넣지 말라고 했다. 선생님께 여쭌 것은 뺀다."""
    fix = {'사업': '1', '작업': '넣기', '위치': '0/3', '바꿀': '학교자치협의회를 분기마다 한 번 연다.', '갈래': '새 과제', '왜': '학교자치협의회를 새로 만든다', '쪽': 69, '원문': '학교자치협의회를 운영한다'}
    t = plan([('하늘부', '0/1-0/3')], [program('1', '학교 자치', '하늘부', '0/2-0/3')], [fix])
    assert any('본문에 바로 넣는 사업 1개' in s for s in sheet.too_much(t))
    t['정할것'] = [{'물음': '학교자치협의회를 새로 만들까요?', '추천': '만든다.', '이유': '', '부서': '', '답': '', '순번': 1}]
    assert not any('본문에 바로 넣는 사업' in s for s in sheet.too_much(t))
