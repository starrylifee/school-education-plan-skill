"""열네 번째 회전의 채점에서 나온 것: 받은 자료로 채운 표, 지원의 갈래, 제목 상자, 새로 나온 일, 부록의 제목. 모두 가상 계획서다."""
from openpyxl import load_workbook
import pytest
from conftest import box, first, p, table, write
from test_fill import STANDARD
from test_round10 import plan, program, title

import apply
from hwpx import Book, load_json, save_json, text
import outline
import review
import split
import standard
import table as sheet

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
