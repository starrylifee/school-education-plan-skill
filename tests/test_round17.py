"""한 학교의 계획을 끝까지 만들어 쓰면서 나온 것. 모두 가상 계획서다."""
import io
import re

from lxml import etree as ET
from openpyxl import load_workbook
import pytest
from conftest import box, first, p, put_on_pages, table, write
from test_round10 import files, plan, program, title

import apply
from hwpx import MARKS, H, P, Book, cell_text, outer_tables, own_text, text, unmark
from lines import Gauge
import outline
import split
import table as sheet

GROUP = '1-2 | 기록하는 학교 | 하늘부'


def group(code, name, dept='하늘부'):
    return title(code, name, dept, 3)


def school(tmp_path, *front, pages_=False):
    """하늘부에 묶음 하나와 사업 둘, 숲부에 묶음 하나와 사업 하나가 있는 계획서"""
    body = [first('앞'), *front, box('하늘부'), group('1-1', '탐구하는 학교'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.'), box('숲부'), group('2-1', '걷는 학교', '숲부'),
            title('2-1-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    path, n = write(tmp_path/'글.hwpx', [body]), len(front)
    if pages_:
        put_on_pages(path, {0, n+1, n+5, n+7, n+11})
    at = lambda a, b=None: f'0/{a+n}-0/{(b or a)+n}'
    keep = {'판정': '그대로', '이유': '맞는 과제 없음'}
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', at(3, 4), 제목묶음=f'0/{n+2}', **keep), program('1-1-1-2', '구름 기록', '하늘부', at(5, 6), 제목묶음=f'0/{n+2}', **keep),
                program('2-1-1-1', '숲길 걷기', '숲부', at(9, 10), 제목묶음=f'0/{n+8}', **keep)]
    return path, [('하늘부', at(1, 6)), ('숲부', at(7, 10))], programs


# ── 묶음 제목만 베끼기 ──
def test_a_copied_heading_is_not_a_new_program(tmp_path):
    """과제가 다른 사업 위에 묶음 제목을 새로 달았으면 사업 수는 그대로다. 부서에는 과제 제목을 달았다고 알리고, 제목은 그 아래 사업과 한 쪽에 놓인다."""
    path, depts, programs = school(tmp_path, pages_=True)
    record = files(path, plan(depts, programs, [{'작업': '베끼기', '위치': '0/2', '뒤에': '0/4', '바꿀': GROUP, '왜': '과제가 다르다'}]), tmp_path)[1]
    book, folder = Book(tmp_path/'결과.hwpx'), tmp_path/'결과_부서'
    tops = [(text(q), q.get('pageBreak')) for q in book.tops(0)]
    assert tops[5:7] == [('1-2기록하는 학교하늘부', '1'), ('1-1-1-2구름 기록담당', '0')]
    assert [x['번호'] for x in record['사업']] == ['1-1-1-1', '1-1-1-2', '2-1-1-1'] and not any(x.get('들여옴') for x in record['사업'])
    wb, said = load_workbook(folder/'하늘부'/'바뀐 내용.xlsx'), (folder/'하늘부'/'안내.txt').read_text(encoding='utf-8-sig')
    assert [(r[0].value, r[2].value) for r in wb['우리 부서 사업'].iter_rows(min_row=2)] == [('1-1-1-1', '그대로'), ('1-1-1-2', '위에 과제 제목을 닮')]
    assert [c.value for c in wb['바뀐 문장'][2]][:2] == ['1-1-1-2 구름 기록', '과제 제목 넣음']
    assert '새로 넣은 사업 0개' in said and '새로 단 과제 제목 1곳' in said and '앞장에서 옮겨 실은' not in said


def test_the_master_workbook_does_not_count_a_copied_heading(tmp_path):
    """'부서별로 한눈에'의 사업 수에도, '앞장에서 실을 사업' 시트에도 들지 않는다."""
    path, depts, programs = school(tmp_path)
    t = plan(depts, programs, [{'작업': '베끼기', '위치': '0/2', '뒤에': '0/4', '바꿀': GROUP, '왜': '협의록: 과제가 다르다'}])
    t['끝순번'] = {'고침': 1, '정할것': 0}
    stop, look, _, after = sheet.verify(t, Book(path), sheet.Pages(), {})
    assert t['고침'][0].get('_제목만') and after == {'1-1-1-1': '하늘부', '1-1-1-2': '하늘부', '2-1-1-1': '숲부'} and not any('묶음 제목 아래에 사업이 없습니다' in s for s in look)
    wb = load_workbook(sheet.workbook(t, tmp_path/'표.xlsx', {}, after))
    assert [c.value for c in wb['0 부서별로 한눈에'][2]][:6] == ['하늘부', '2', '0', '0', '0', '2'] or [c.value for c in wb['0 부서별로 한눈에'][2]][:6] == ['하늘부', 2, 0, 0, 0, 2]
    assert sheet.KEPT not in wb.sheetnames and '과제 제목 넣음' in [c.value for ws in wb for row in ws for c in row]
    row = {'순번': '1', '작업': '과제 제목 넣음', '지금': t['고침'][0]['지금'], '위치': sheet.spot_of(t['고침'][0]), '바꿀 글': GROUP}
    assert sheet.row_of(t, row)[0] is sheet.row_of(t, {**row, '작업': '베껴 넣음'})[0] is t['고침'][0]          # 전에 드린 엑셀에는 '베껴 넣음'이라고 적혀 있다


@pytest.mark.parametrize('front, count', [
    ([group('3-2', '나누는 학교')], 0), ([group('3-2', '나누는 학교'), p('')], 0),          # 앞장에 있는, 사업표에 묶음 제목으로 적히지 않은 제목
    ([title('3-2-1-1', '책 읽는 저녁'), p('달마다 읽는다.')], 1), ([group('3-2', '나누는 학교'), title('3-2-1-1', '책 읽는 저녁'), p('달마다 읽는다.')], 1), ([title('3-2-1-1', '책 읽는 저녁')], 1)],
    ids=['heading', 'heading and blank', 'program', 'heading and program', 'title of a program'])
def test_only_a_shallower_title_alone_is_a_heading(tmp_path, front, count):
    path, depts, programs = school(tmp_path, *front)
    n = len(front)
    _, failed, record = apply.apply(Book(path), plan(depts, programs, [{'작업': '베끼기', '위치': f'0/1-0/{n}', '뒤에': f'0/{n+4}'}]), True)
    assert not failed and sum(bool(x.get('들여옴')) for x in record['사업']) == count and bool(record['고침'][0].get('_제목만')) == (not count)


def test_a_heading_with_nothing_below_is_told(tmp_path):
    path, depts, programs = school(tmp_path)
    t = plan(depts, programs, [{'작업': '베끼기', '위치': '0/2', '뒤에': '0/6', '바꿀': GROUP}])
    t['끝순번'] = {'고침': 1, '정할것': 0}
    assert any('묶음 제목 아래에 사업이 없습니다' in s for s in sheet.verify(t, Book(path), sheet.Pages(), {})[1])


# ── 메모의 줄 ──
def test_each_line_of_a_memo_is_a_paragraph(tmp_path):
    """줄바꿈 글자를 한 문단에 그대로 넣으면 한글에서 한 줄로 붙는다."""
    path, depts, programs = school(tmp_path)
    book = Book(path)
    apply.apply(book, plan(depts, programs, [{'사업': '1-1-1-1', '작업': '메모', '위치': '0/4', '지금': '본다.', '바꿀': '"두 번 본다."\n이 문장을 넣을까요?\n'}]), True)
    memo = next(f for f in book.sections[0].iter(P+'fieldBegin') if f.get('type') == 'MEMO')
    assert [own_text(q) for q in memo.iter(P+'p')] == ['"두 번 본다."', '이 문장을 넣을까요?'] and not any('\n' in (t.text or '') for t in memo.iter(P+'t'))


# ── 길어진 제목 ──
def shaped(path, colours=()):
    """글자 모양마다 장평과 자간을 적은 계획서. 진짜 파일에는 늘 있다. colours는 {글자 모양: 색}"""
    book = Book(path)
    for c in book.head.iter(H+'charPr'):
        for name, value in (('ratio', '100'), ('spacing', '0')):
            ET.SubElement(c, H+name, dict.fromkeys(('hangul', 'latin', 'hanja', 'japanese', 'other', 'symbol', 'user'), value))
        c.set('textColor', dict(colours).get(c.get('id'), c.get('textColor')))
    path.unlink()
    book.save(path)
    return path


def look_of(book, run):
    c = book.head.find('.//'+H+'charProperties')[int(run.get('charPrIDRef'))]
    return int(c.get('height')), int(c.find(H+'ratio').get('hangul')), int(c.find(H+'spacing').get('hangul')), c.get('textColor')


def renamed_title(tmp_path, made, name, new, colours=(), at='0/2'):
    """제목의 이름을 바꾼 (문서, 이름이 든 문단)"""
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), made, p('본다.'), p('부록', 2)]]), colours)
    book = Book(path)
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/3')], [program('1-1-1-1', name, '하늘부', '0/2-0/3')], [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': at, '지금': name, '바꿀': new}]), True)
    assert not failed
    return book, next(q for q in book.tops(0)[2].iter(P+'p') if new.split()[0] in own_text(q) and not len(outer_tables(q)))


def runs_of(q):
    return [r for r in q.findall(P+'run') if any((t.text or '').strip() for t in r.findall(P+'t'))]


def test_a_longer_title_stays_on_one_line(tmp_path):
    """너비 8,800인 칸에 14pt 글자 여섯이 들어간다. 여덟 글자쯤으로 길어지면 장평과 자간을 줄이고, 반으로 줄여야 하면 두 줄로 둔다. 길어지지 않았으면 그대로다."""
    want = {'별빛 산책': (100, 0), '별빛과 달빛 산책': None, '별빛과 달빛과 구름 보기': (100, 0)}
    for n, (new, look) in enumerate(want.items()):
        (tmp_path/str(n)).mkdir()
        book, q = renamed_title(tmp_path/str(n), title('1-1-1-1', '별빛 관찰'), '별빛 관찰', new)
        shapes = {look_of(book, r)[1:3] for r in runs_of(q)}
        assert shapes == {look} if look else all(75 <= ratio < 100 and -12 <= gap < 0 for ratio, gap in shapes), new
        assert {look_of(book, r)[0] for r in runs_of(q)} == {1400}


def test_a_title_in_a_fixed_box_shrinks_instead_of_wrapping(tmp_path):
    """글상자는 늘어나지 않아 둘째 줄이 보이지 않는다. 글자 크기까지 줄여 한 줄에 넣는다."""
    made = p(raw='<hp:rect><hp:sz width="9000" height="2000"/><hp:drawText lastWidth="9000"><hp:textMargin left="100" right="100" top="0" bottom="0"/>'
                 f'<hp:subList>{p("1-1-1-1 별빛", 1)}</hp:subList></hp:drawText></hp:rect>')
    book, q = renamed_title(tmp_path, made, '별빛', '별빛과 달빛과 구름 살피기')
    assert {look_of(book, r)[0] < 1400 for r in runs_of(q)} == {True}
    gauge = Gauge(book)
    assert sum(gauge.of(r, ''.join(''.join(t.itertext()) for t in r.findall(P+'t'))) for r in q.findall(P+'run')) <= 8800 or look_of(book, runs_of(q)[0])[0] == 840


def test_the_gap_before_the_department_gives_way_first(tmp_path):
    """'이름        부서'처럼 빈칸으로 벌려 적은 제목은 이름이 길어진 만큼 빈칸부터 줄인다."""
    made = table([[p('별빛 관찰'+' '*20+'하늘부', 0)]], 0)
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), made, p('본다.'), p('부록', 2)]]))
    book = Book(path)
    for tc in book.tops(0)[2].iter(P+'tc'):
        tc.find(P+'cellSz').set('width', '20000')
    path.unlink()
    book.save(path)
    book = Book(path)
    apply.apply(book, plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3')], [{'사업': '1', '작업': '바꾸기', '위치': '0/2', '지금': '별빛 관찰', '바꿀': '별빛과 달빛 관찰'}]), True)
    said = cell_text(next(book.tops(0)[2].iter(P+'tc')), '')
    assert re.fullmatch(r'별빛과 달빛 관찰 {12,14}하늘부', said), said          # 세 글자와 빈칸 하나가 늘었다. 빈칸 둘이 한 글자다


def test_narrowed_titles_get_their_colours_back(tmp_path):
    """색을 되돌리면 좁힌 제목도 원래 색이다. 색만 다른 두 제목을 같은 만큼 좁혀도 섞이지 않는다."""
    made = [first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰', char=1), p('본다.'), title('1-1-1-2', '구름 관찰', char=3), p('적는다.'), p('부록', 2)]
    path = write(tmp_path/'글.hwpx', [made])
    book = Book(path)
    for c in book.head.iter(H+'charPr'):
        if c.get('id') == '3':
            c.set('height', '1400')
    path.unlink()
    book.save(path)
    book = Book(shaped(path, {'1': '#FFFFFF', '3': '#000000'}))
    apply.apply(book, plan([('하늘부', '0/1-0/5')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/3'), program('1-1-1-2', '구름 관찰', '하늘부', '0/4-0/5')],
                           [{'작업': '바꾸기', '위치': '0/2', '지금': '별빛 관찰', '바꿀': '햇빛과 달빛 산책'}, {'작업': '바꾸기', '위치': '0/4', '지금': '구름 관찰', '바꿀': '안개와 이슬 산책'}]), True)
    def colours():
        return [{look_of(book, r) for q in book.tops(0)[i].iter(P+'p') if len(own_text(q)) > 8 for r in runs_of(q)} for i in (2, 4)]
    assert all(ratio < 100 for some in colours() for _, ratio, _, _ in some) and MARKS['빨간'] in {c for some in colours() for *_, c in some}
    unmark(book)
    assert [{c for *_, c in some} for some in colours()] == [{'#FFFFFF'}, {'#000000'}]


def test_the_gauge_learns_narrow_fonts_from_full_lines(tmp_path):
    """한글이 크기보다 좁은 글꼴은 꽉 찬 줄에 글자가 더 많이 들어 있다. 가운뎃점은 HY와 휴먼 글꼴에서만 한글만큼 넓다."""
    def gauge(face, letters):
        path = tmp_path/f'{face}{letters}.hwpx'
        write(path, [[first('앞'), *(p('가'*(letters*2)) for _ in range(14))]], fonts=(face, '표체'))
        book = Book(shaped(path))
        for q in book.tops(0)[1:]:
            lines = q.find(P+'linesegarray')
            lines.clear()
            for at in (0, letters):
                ET.SubElement(lines, P+'lineseg', textpos=str(at), vertpos='0', vertsize='1100', horzsize='33000')
        return Gauge(book), book.tops(0)[1].find(P+'run')
    plain, run = gauge('가상체', 30)
    slim, thin = gauge('좁은체', 34)
    assert 1 < plain.of(run, '가')/1100*1.05 < 1.1 and slim.of(thin, '가') < .9*plain.of(run, '가')
    wide, dot = gauge('HY가상', 30)
    assert wide.of(dot, '·') > 2*plain.of(run, '·')


# ── 다른 부서 파일의 메모, 이름 ──
def test_a_memo_in_another_file_says_which(tmp_path):
    """알릴부서로 전한 메모를 '한글 파일의 메모'라고만 적으면 제 파일에서 찾게 된다."""
    path, depts, programs = school(tmp_path)
    files(path, plan(depts, programs, [{'사업': '1-1-1-1', '작업': '메모', '위치': '0/4', '지금': '본다.', '바꿀': '언제 보나요?', '알릴부서': '숲부'}]), tmp_path)
    folder = tmp_path/'결과_부서'
    kinds = {name: [r[0].value for r in load_workbook(folder/name/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2)] for name in ('하늘부', '숲부')}
    assert kinds == {'하늘부': ['한글 파일의 메모'], '숲부': ['하늘부 파일의 메모']}


def test_names_beside_a_title_are_hidden_in_the_leftover_list(tmp_path):
    """'앞장과 부록'의 '아직 작년 것인 곳'에서, 제목 칸 옆의 담당 이름이 제목에 붙어 가려지지 않았다."""
    front = [title('7', '예산 현황', '김하늘'), table([['항목', '금액'], ['교구', '10'], ['책', '20']])]
    path, depts, programs = school(tmp_path, *front)
    files(path, plan(depts, programs, [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '본다.', '바꿀': '두 번 본다.'}]), tmp_path)
    where = [r[0].value for r in load_workbook(tmp_path/'결과_부서'/split.REST/'바뀐 내용.xlsx')['아직 작년 것인 곳'].iter_rows(min_row=2)]
    assert where and '예산 현황' in where[0] and '김하늘' not in ' '.join(where)


# ── 그림으로 붙인 표 ──
def picture(name, width, height, words=''):
    return p(raw=f'<hp:t>{words}</hp:t><hp:pic><hp:sz width="{width}" height="{height}"/><hc:img binaryItemIDRef="{name}"/></hp:pic>')


def test_tables_pasted_as_pictures_are_listed_and_saved(tmp_path, capsys):
    """예산안을 그림으로 붙이면 글로는 찾을 수 없다. 쪽 전체의 바탕 그림, 작은 꾸밈, 글이 함께 있는 그림은 뺀다."""
    from PIL import Image
    path = write(tmp_path/'글.hwpx', [[first('앞'), p('17. 학교 예산안'), picture('image1', 42000, 60000), picture('image2', 59528, 84188), picture('image1', 5000, 5000), picture('image1', 42000, 60000, '이 그림은 우리 학교의 교육과정 얼개를 나타낸다.')]], pictures=('image1', 'image2'))
    book = Book(path)
    Image.new('RGB', (8, 8), 'white').save(made := io.BytesIO(), 'BMP')
    book.data['BinData/image1.png'] = made.getvalue()
    assert [(s, i, len(some), lead) for s, i, some, lead in outline.figures(book)] == [(0, 2, 1, '17. 학교 예산안')]
    outline.save_figures(book, tmp_path/'그림')
    assert [f.name for f in (tmp_path/'그림').iterdir()] == ['0-2.png'] and "'17. 학교 예산안'" in capsys.readouterr().out
    book.data = {k.replace('image1.png', 'image1.bmp'): v.replace(b'image1.png', b'image1.bmp') if k.endswith('.hpf') else v for k, v in book.data.items()}
    outline.save_figures(book, tmp_path/'그림2')
    assert (tmp_path/'그림2'/'0-2.png').read_bytes()[:4] == b'\x89PNG'


# ── 새 코드 검토에서 나온 것 ──
def heading_after(tmp_path, where, *, programs=None, more=(), body=None, depts=None, tops=(), copied_=('0/2',)):
    """묶음 제목을 where 뒤에 단 (문서, 기록)"""
    if body is None:
        path, depts, programs = school(tmp_path)
    else:
        path = write(tmp_path/'글.hwpx', [body])
    if tops:
        put_on_pages(path, set(tops))
    book = Book(path)
    _, failed, record = apply.apply(book, plan(depts, programs, [*({'작업': '베끼기', '위치': at, '뒤에': where, '바꿀': GROUP if n == 0 else '1-3 | 살피는 학교 | 하늘부'} for n, at in enumerate(copied_)), *more]), True)
    assert not failed
    return book, record


def names_and_pages(book):
    return [(text(q).split('|')[0][:12], q.get('pageBreak') == '1') for q in book.tops(0)]


def test_a_heading_after_a_cover_page_takes_its_program_to_the_next_page(tmp_path):
    """표지만 있는 쪽 뒤에 달면 표지는 제 쪽에 혼자 남고, 제목이 첫 사업과 함께 새 쪽에서 시작한다. 제목을 둘 달아도 맨 앞의 것이 새 쪽을 연다."""
    body = [first('앞'), p('ㄱ.'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.'), box('숲부'), group('2-1', '걷는 학교', '숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.')]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/5'), program('1-1-1-2', '구름 기록', '하늘부', '0/6-0/7'), program('2-1-1-1', '숲길 걷기', '숲부', '0/10-0/11', 제목묶음='0/9')]
    for n, copies in enumerate((('0/9',), ('0/9', '0/9'))):
        (tmp_path/str(n)).mkdir()
        book, _ = heading_after(tmp_path/str(n), '0/2', programs=programs, body=body, depts=[('하늘부', '0/2-0/7'), ('숲부', '0/8-0/11')], tops=(0, 2, 3, 6, 8, 9), copied_=copies)
        got = names_and_pages(book)
        assert got[2] == ('하늘부', True) and got[3][1] and not any(turned for _, turned in got[4:4+len(copies)]), got


def test_a_heading_in_a_running_document_does_not_turn_the_page(tmp_path):
    """사업이 이어 붙은 계획서에서는, 본보기 제목이 쪽 맨 위에 있었어도 새 제목은 앞 사업에 이어 놓인다."""
    book, _ = heading_after(tmp_path, '0/4', tops=(0, 1, 7, 11))
    assert names_and_pages(book)[5] == ('1-2기록하는 학교하늘', False)


def test_a_heading_copied_with_a_blank_line_knows_its_program(tmp_path):
    body = [first('앞'), box('하늘부'), group('1-1', '탐구하는 학교'), p(''), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/4-0/5', 제목묶음='0/2'), program('1-1-1-2', '구름 기록', '하늘부', '0/6-0/7', 제목묶음='0/2')]
    _, record = heading_after(tmp_path, '0/5', programs=programs, body=body, depts=[('하늘부', '0/1-0/7')], tops=(0, 1, 6, 8), copied_=('0/2-0/3',))
    assert record['고침'][0]['놓인사업'] == '1-1-1-2'


@pytest.mark.parametrize('front, dept', [
    ([group('1-1', '탐구하는 학교'), p('1-1-1-1 별빛 관찰', 1), p('본다.')], '하늘부'), ([title('3-2', '책 읽는 저녁'), table([['1. 목적']]), table([['2. 방침']])], '')], ids=['title in words', 'boxes inside'])
def test_a_whole_program_is_still_counted(tmp_path, front, dept):
    """사업 제목이 표가 아니라 글이거나, 본문이 번호 붙은 소제목 상자뿐이어도 통째로 베끼면 사업이다."""
    n = len(front)
    if dept:            # 하늘부의 사업을 묶음 제목째 숲부에도 싣는다
        body, depts = [first('앞'), box('하늘부'), *front, box('숲부'), p('2-1-1-1 숲길 걷기', 1), p('걷는다.')], [('하늘부', '0/1-0/4'), ('숲부', '0/5-0/7')]
        programs, at, after = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', 제목묶음='0/2'), program('2-1-1-1', '숲길 걷기', '숲부', '0/6-0/7')], '0/2-0/4', '0/7'
        path = write(tmp_path/'글.hwpx', [body])
    else:
        path, depts, programs = school(tmp_path, *front)
        at, after = f'0/1-0/{n}', f'0/{n+4}'
    _, failed, record = apply.apply(Book(path), plan(depts, programs, [{'작업': '베끼기', '위치': at, '뒤에': after}]), True)
    assert not failed and sum(bool(x.get('들여옴')) for x in record['사업']) == 1 and not record['고침'][0].get('_제목만')


def test_a_new_program_written_at_the_same_place_stays_in_the_old_group(tmp_path):
    """새 사업의 자리에는 같은 묶음의 마지막 문단을 적는다. 거기에 새 묶음 제목도 달면 새 사업이 제목보다 앞이다."""
    path, depts, programs = school(tmp_path)
    programs.insert(2, program('1-1-1-3', '달빛 산책', '하늘부', ''))
    new = {'사업': '1-1-1-3', '작업': '새 사업', '위치': '0/4', '본문': [['0/3', '1-1-1-3 | 달빛 산책 | 담당'], ['0/4', '걷는다.']]}
    head = {'작업': '베끼기', '위치': '0/2', '뒤에': '0/4', '바꿀': GROUP}
    for fixes in ([new, head], [head, new]):
        book = Book(path)
        _, failed, record = apply.apply(book, plan(depts, programs, fixes), True)
        assert not failed and [text(q)[:7] for q in book.tops(0)[3:9]] == ['1-1-1-1', '본다.', '1-1-1-3', '걷는다.', '1-2기록하는', '1-1-1-2']


def test_a_program_moved_in_does_not_land_under_the_new_heading(tmp_path):
    body = [first('앞'), box('하늘부'), group('1-1', '탐구하는 학교'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.'), box('숲부'), group('1-1', '탐구하는 학교', '숲부'), title('1-1-2-1', '이슬 살피기'), p('살핀다.'),
            title('1-1-2-2', '나무 보기'), p('본다.')]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', 제목묶음='0/2'), program('1-1-1-2', '구름 기록', '하늘부', '0/5-0/6', 제목묶음='0/2'),
                program('1-1-2-1', '이슬 살피기', '숲부', '0/9-0/10', '하늘부', 제목묶음='0/8'), program('1-1-2-2', '나무 보기', '숲부', '0/11-0/12', 제목묶음='0/8')]
    book, _ = heading_after(tmp_path, '0/4', programs=programs, body=body, depts=[('하늘부', '0/1-0/6'), ('숲부', '0/7-0/12')])
    assert [text(q)[:7] for q in book.tops(0)[2:9]] == ['1-1탐구하는', '1-1-1-1', '본다.', '1-1-2-1', '살핀다.', '1-2기록하는', '1-1-1-2']


def test_a_heading_belongs_to_no_department_without_covers(tmp_path):
    """부서 표지가 없는 계획서의 묶음 제목은 부서 파일에 들지 않는다. 새로 단 것이 앞 사업을 맡은 부서의 파일 끝에 붙으면 안 된다."""
    body = [first('앞'), table([['1-1', '탐구하는 학교']], 3), title('1-1-1-1', '별빛 관찰', '하늘부'), p('본다.'), title('1-1-1-2', '구름 기록', '숲부'), p('적는다.'), p('부록', 2)]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/3', 제목묶음='0/1'), program('1-1-1-2', '구름 기록', '숲부', '0/4-0/5', 제목묶음='0/1')]
    out, record = files(write(tmp_path/'글.hwpx', [body]), plan([], programs, [{'작업': '베끼기', '위치': '0/1', '뒤에': '0/3', '바꿀': '1-2 | 기록하는 학교'}]), tmp_path)
    assert '기록하는' not in out['하늘부']+out['숲부'] and '기록하는' in out[split.REST] and (record['고침'][0]['부서'], record['고침'][0]['놓인사업']) == ('공통', '1-1-1-2')


def test_both_departments_hear_of_a_heading_that_moved(tmp_path):
    body = [first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), group('1-2', '기록하는 학교'), title('1-2-1-1', '구름 기록'), p('적는다.'), box('숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.')]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/3'), program('1-2-1-1', '구름 기록', '하늘부', '0/5-0/6', 제목묶음='0/4'), program('2-1-1-1', '숲길 걷기', '숲부', '0/8-0/9')]
    files(write(tmp_path/'글.hwpx', [body]), plan([('하늘부', '0/1-0/6'), ('숲부', '0/7-0/9')], programs, [{'작업': '옮기기', '위치': '0/4', '뒤에': '0/7'}]), tmp_path)
    kinds = {name: [r[1].value for r in load_workbook(tmp_path/'결과_부서'/name/'바뀐 내용.xlsx')['바뀐 문장'].iter_rows(min_row=2)] for name in ('하늘부', '숲부')}
    assert kinds == {'하늘부': ['숲부(으)로 글을 보냄'], '숲부': ['하늘부에서 글이 옴']}


def test_the_notice_about_a_heading_goes_away_once_it_is_added(tmp_path):
    path, depts, programs = school(tmp_path)
    programs[0]['과제'], programs[1]['과제'] = ['1-1-1'], ['1-2-1']
    tasks = {'1-1-1': '탐구하는 학교', '1-2-1': '기록하는 학교'}
    body = Book(path)
    for part in body.tops(0)[2].iter(P+'t'):
        part.text = part.text.replace('1-1', '1-1-1') if part.text == '1-1' else part.text
    path.unlink()
    body.save(path)
    said = []
    for fixes in ([], [{'작업': '베끼기', '위치': '0/2', '뒤에': '0/4', '바꿀': '1-2-1 | 기록하는 학교 | 하늘부', '왜': '협의록'}]):
        t = plan(depts, programs, fixes)
        t['끝순번'] = {'고침': len(fixes), '정할것': 0}
        said.append([s for s in sheet.verify(t, Book(path), sheet.Pages(), tasks)[1] if '묶음 제목은' in s])
    assert len(said[0]) == 1 and '1-1-1-2 구름 기록' in said[0][0] and not said[1]


def test_an_excluded_heading_is_not_reported(tmp_path):
    path, depts, programs = school(tmp_path)
    t = plan(depts, programs, [{'작업': '베끼기', '위치': '0/2', '뒤에': '0/4', '바꿀': GROUP, '확인': '제외', '_제목만': True}])
    t['끝순번'] = {'고침': 1, '정할것': 0}
    assert not any('묶음 제목 아래에' in s for s in sheet.verify(t, Book(path), sheet.Pages(), {})[1]) and t['고침'][0]['_제목만']


def test_the_gap_after_a_number_is_left_alone(tmp_path):
    """'1-1-1-1    별빛 관찰'의 빈칸은 부서 이름을 밀어 둔 것이 아니다."""
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([[p('1-1-1-1    별빛 관찰', 0)]], 0), p('본다.')]]))
    book = Book(path)
    apply.apply(book, plan([('하늘부', '0/1-0/3')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/3')], [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/2', '지금': '별빛 관찰', '바꿀': '별빛'}]), True)
    assert cell_text(next(book.tops(0)[2].iter(P+'tc')), '') == '1-1-1-1    별빛'


def with_lines(path, at, sizes):
    """맨 위 문단 at에서 이름이 든 문단에, 줄마다의 너비를 적는다."""
    book = Book(path)
    q = max(book.tops(0)[at].iter(P+'p'), key=lambda q: len(re.findall('[가-힣]', own_text(q))))
    if (lines := q.find(P+'linesegarray')) is None:
        lines = ET.SubElement(q, P+'linesegarray')
    lines.clear()
    for n, size in enumerate(sizes):
        ET.SubElement(lines, P+'lineseg', textpos=str(n*len(own_text(q))//len(sizes)), vertpos=str(n*2000), vertsize='1400', horzsize=str(size))
    path.unlink()
    book.save(path)
    return path


def test_a_two_line_title_replaced_by_a_shorter_one_keeps_its_letters(tmp_path):
    """'칸'으로 통째로 바꾸면 문단이 새것이 된다. 그래도 같은 칸에 있던 글과 견준다."""
    name = '별빛 관찰과 천문 동아리'
    path = with_lines(shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1-1-1', name), p('본다.')]])), 2, (8800, 8800))
    book = Book(path)
    apply.apply(book, plan([('하늘부', '0/1-0/3')], [program('1-1-1-1', name, '하늘부', '0/2-0/3')], [{'사업': '1-1-1-1', '작업': '칸', '위치': '0/2#0:0,1', '바꿀': '숲길 생태 걷기'}]), True)
    assert {look_of(book, r)[1:3] for q in book.tops(0)[2].iter(P+'p') if '숲길' in own_text(q) and not outer_tables(q) for r in runs_of(q)} == {(100, 0)}


def test_only_the_title_of_a_new_program_is_narrowed(tmp_path):
    """본문의 '1. 기간 | …' 표도 제목처럼 생겼지만 좁히지 않는다."""
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), table([['1. 기간', '4월 1일']]), p('본다.')]]))
    book = Book(path)
    new = {'사업': '1-1-1-2', '작업': '새 사업', '위치': '하늘부', '본문': [['0/2', '1-1-1-2 | 별빛과 달빛 산책 | 담당'], ['0/3', '1. 기간 | 4월부터 10월까지 날마다']]}
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/4')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/4'), program('1-1-1-2', '별빛과 달빛 산책', '하늘부', '')], [new]), True)
    ratio = {word: {look_of(book, r)[1] for top in book.tops(0) for q in top.iter(P+'p') if word in own_text(q) and not outer_tables(q) for r in runs_of(q)} for word in ('달빛 산책', '10월까지')}
    assert not failed and max(ratio['달빛 산책']) < 100 and ratio['10월까지'] == {100}


def test_odd_lines_elsewhere_do_not_stop_a_title(tmp_path):
    """너비가 0으로 적힌 줄, 목록에 없는 글자 모양이 본문에 있어도 제목을 고칠 수 있다."""
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다. '*30), p('적는다. '*30)]]))
    with_lines(path, 3, (33000, 0, 33000))
    with_lines(path, 4, (33000, 33000, 33000))
    book = Book(path)
    book.tops(0)[4].find(P+'run').set('charPrIDRef', '4294967295')
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/4')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/4')], [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/2', '지금': '별빛 관찰', '바꿀': '별빛과 달빛 산책'}]), True)
    assert not failed


def test_spaces_at_the_end_of_a_title_do_not_count(tmp_path):
    book, q = renamed_title(tmp_path, title('1-1-1-1', '별 관찰'+' '*4), '별 관찰', '별빛 관찰')
    assert {look_of(book, r)[1:3] for r in runs_of(q)} == {(100, 0)}


def test_other_paragraphs_in_the_box_take_room(tmp_path):
    """글상자에 번호와 이름이 두 문단으로 있으면, 번호가 차지한 높이를 빼고 본다."""
    made = p(raw='<hp:rect><hp:sz width="9000" height="4200"/><hp:drawText lastWidth="9000"><hp:textMargin left="100" right="100" top="0" bottom="0"/>'
                 f'<hp:subList>{p("1-1-1-1", 1)}{p("별빛", 1)}</hp:subList></hp:drawText></hp:rect>')
    book, q = renamed_title(tmp_path, made, '별빛', '별빛과 달빛과 구름 살피기')
    assert all(look_of(book, r)[0] < 1400 for r in runs_of(q))


def test_titles_narrowed_in_a_painted_file_get_their_colour_back(tmp_path):
    """전에 반영해 빨간 글이 남은 파일의 제목을 다시 길게 고쳐도, 색을 되돌리면 처음 색이다."""
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.')]]), {'1': '#FFFFFF'})
    for n, (was, now) in enumerate((('별빛 관찰', '달빛구름안개'), ('달빛구름안개', '햇살바람이슬나무'))):
        book = Book(path)
        _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/3')], [program('1-1-1-1', was, '하늘부', '0/2-0/3')], [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/2', '지금': was, '바꿀': now}]), True)
        assert not failed
        book.save(path := tmp_path/f'{n}.hwpx')
        with_lines(path, 2, (8800,))          # 한글에서 열어 저장한 파일에는 줄 정보가 있다
    unmark(book)
    looks = {look_of(book, r) for q in book.tops(0)[2].iter(P+'p') if '이슬' in own_text(q) and not outer_tables(q) for r in runs_of(q)}
    assert {c for *_, c in looks} == {'#FFFFFF'} and all(ratio < 100 for _, ratio, *_ in looks)


def test_spaced_out_titles_stay_in_the_leftover_list(tmp_path):
    """'업 무 분 장'처럼 벌려 적은 제목 아래의 표도 해마다 새로 적는 표다."""
    front = [box('업<hp:fwSpace/>무<hp:fwSpace/>분<hp:fwSpace/>장', 3), table([['부서', '일'], ['하늘부', '관찰'], ['숲부', '산책']])]
    path, depts, programs = school(tmp_path, *front)
    files(path, plan(depts, programs, [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '본다.', '바꿀': '두 번 본다.'}]), tmp_path)
    assert [r[0].value for r in load_workbook(tmp_path/'결과_부서'/split.REST/'바뀐 내용.xlsx')['아직 작년 것인 곳'].iter_rows(min_row=2)] == ['업 무 분 장']


@pytest.mark.parametrize('body, lead', [
    ([p('17. 학교 예산안'), p(raw='<hp:container><hp:pic><hp:curSz width="42000" height="60000"/><hc:img binaryItemIDRef="image1"/></hp:pic></hp:container>')], '17. 학교 예산안'),
    ([p('앞의 다른 제목'), picture('image1', 42000, 60000, '17. 2026학년도 학교 예산안')], '17. 2026학년도 학교 예산안'), ([p('업무분장표'), picture('image1', 72000, 40000)], '업무분장표')], ids=['group', 'title beside', 'landscape'])
def test_pictures_in_other_shapes_are_found(tmp_path, body, lead):
    path = write(tmp_path/'글.hwpx', [[first('앞'), *body]])
    book = Book(path)
    if lead == '업무분장표':
        next(book.sections[0].iter(P+'pagePr')).set('landscape', 'NARROWLY')
    assert [(len(some), said) for _, _, some, said in outline.figures(book)] == [(1, lead)]


def test_pictures_that_cannot_be_saved_are_told(tmp_path, capsys):
    path = write(tmp_path/'글.hwpx', [[first('앞'), p('업무분장표'), picture('image1', 42000, 60000)]])
    book = Book(path)
    del book.data['BinData/image1.png']
    outline.save_figures(book, tmp_path/'그림')
    assert '담지 못했습니다' in capsys.readouterr().out
    outline.save_figures(Book(write(tmp_path/'빈.hwpx', [[first('앞'), p('글')]])), tmp_path/'없음')
    assert '큰 그림으로 붙인 곳이 없습니다' in capsys.readouterr().out and not (tmp_path/'없음').exists()


# ── 두 번째 검토에서 나온 것 ──
def order(book, start=0, stop=None):
    return [text(q)[:7] for q in book.tops(0)[start:stop]]


def test_the_old_heading_stays_when_another_is_added_under_it(tmp_path):
    """묶음의 첫 사업 위에 제목을 하나 더 달아도 원래 묶음 제목은 남는다."""
    book, record = heading_after(tmp_path, '0/2')
    assert order(book, 1, 6) == ['하늘부', '1-1탐구하는', '1-2기록하는', '1-1-1-1', '본다.'] and record['고침'][0]['놓인사업'] == '1-1-1-1'


def test_a_program_moved_to_the_same_place_comes_before_the_new_heading(tmp_path):
    """묶음 제목은 제 사업의 바로 위에 붙는다. 같은 문단 뒤로 옮긴 사업은 앞 묶음의 것이다."""
    path, depts, programs = school(tmp_path)
    head, move = {'작업': '베끼기', '위치': '0/2', '뒤에': '0/4', '바꿀': GROUP}, {'사업': '2-1-1-1', '작업': '옮기기', '위치': '0/9-0/10', '뒤에': '0/4'}
    for fixes in ([head, move], [move, head]):
        book = Book(path)
        _, failed, _ = apply.apply(book, plan(depts, programs, fixes), True)
        assert not failed and order(book, 3, 9) == ['1-1-1-1', '본다.', '2-1-1-1', '걷는다.', '1-2기록하는', '1-1-1-2']


def test_a_group_whose_title_shares_a_paragraph_is_still_found(tmp_path):
    """묶음 제목과 첫 사업 제목이 한 문단인 묶음도, 새부서로 온 사업이 제 묶음 뒤에 놓인다. 앞의 다른 묶음에 새 제목을 달았어도 그렇다."""
    def table_of(code, name, who, char):
        return re.search(r'<hp:tbl.*</hp:tbl>', table([[code, name, who]], char), re.S)[0]

    def both(code, name, dept, lead):
        return p(raw=table_of(code, name, dept, 3)+table_of(*lead, '담당', 1))

    body = [first('앞'), box('하늘부'), group('1-1', '탐구하는 학교'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.'), both('1-2', '자라는 학교', '하늘부', ('1-2-1-1', '텃밭 가꾸기')), p('가꾼다.'),
            group('1-3', '나누는 학교'), title('1-3-1-1', '나눔 장터'), p('나눈다.'), box('숲부'), both('1-2', '자라는 학교', '숲부', ('1-2-2-1', '나무 이름표')), p('단다.'), title('1-2-2-2', '숲길 걷기'), p('걷는다.')]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', 제목묶음='0/2'), program('1-1-1-2', '구름 기록', '하늘부', '0/5-0/6', 제목묶음='0/2'), program('1-2-1-1', '텃밭 가꾸기', '하늘부', '0/7-0/8', 제목묶음='0/7'),
                program('1-3-1-1', '나눔 장터', '하늘부', '0/10-0/11', 제목묶음='0/9'), program('1-2-2-1', '나무 이름표', '숲부', '0/13-0/14', '하늘부', 제목묶음='0/13'), program('1-2-2-2', '숲길 걷기', '숲부', '0/15-0/16', 제목묶음='0/13')]
    book, _ = heading_after(tmp_path, '0/4', programs=programs, body=body, depts=[('하늘부', '0/1-0/11'), ('숲부', '0/12-0/16')])
    said = [text(q) for q in book.tops(0)]
    at = {word: next(i for i, s in enumerate(said) if word in s) for word in ('텃밭', '나무 이름표', '나눔 장터')}
    assert at['텃밭'] < at['나무 이름표'] < at['나눔 장터'] and sum('자라는 학교하늘부' in s for s in said) == 1


def test_numbered_boxes_after_a_title_are_its_text(tmp_path):
    """제목 아래가 '1. 아침 독서 | …' 같은 한 줄 표뿐이어도 사업이다. 번호가 아래로 이어지는 제목('3', '3-2')만 묶음 제목이 잇달은 것이다."""
    for n, (front, count) in enumerate((([title('7', '책 읽는 학교'), table([['1. 아침 독서', '날마다 10분']]), table([['2. 독서 마라톤', '학기마다 다섯 권']])], 1), ([title('3', '나누는 학교', '', 3), title('3-2', '함께 나누는 배움', '', 3)], 0))):
        (tmp_path/str(n)).mkdir()
        path, depts, programs = school(tmp_path/str(n), *front)
        _, failed, record = apply.apply(Book(path), plan(depts, programs, [{'작업': '베끼기', '위치': f'0/1-0/{len(front)}', '뒤에': f'0/{len(front)+4}'}]), True)
        assert not failed and sum(bool(x.get('들여옴')) for x in record['사업']) == count


def test_a_heading_opens_the_page_of_a_program_with_a_new_title(tmp_path):
    """제목 문단을 지우고 새로 적은 사업 위에 달아도 제목이 새 쪽을 연다."""
    book, _ = heading_after(tmp_path, '0/4', tops=(0, 1, 5, 7, 11), more=[{'사업': '1-1-1-2', '작업': '지우기', '위치': '0/5'}, {'사업': '1-1-1-2', '작업': '넣기', '위치': '0/5', '바꿀': '1-1-1-2 구름 살피기'}])
    assert names_and_pages(book)[5:7] == [('1-2기록하는 학교하늘', True), ('1-1-1-2 구름 살', False)]


def test_a_heading_stays_when_the_program_before_it_leaves(tmp_path):
    """부서 표지가 없는 계획서에서 앞 사업을 옮겨도, 새 제목은 제 사업 위에 남는다."""
    body = [first('앞'), table([['1-1', '탐구하는 학교']], 3), title('1-1-1-1', '별빛 관찰', '하늘부'), p('본다.'), title('1-1-1-2', '구름 기록', '숲부'), p('적는다.'), title('1-1-1-3', '달빛 산책', '숲부'), p('걷는다.'), p('부록', 2)]
    programs = [program(f'1-1-1-{n}', name, dept, f'0/{2*n}-0/{2*n+1}', 제목묶음='0/1') for n, name, dept in ((1, '별빛 관찰', '하늘부'), (2, '구름 기록', '숲부'), (3, '달빛 산책', '숲부'))]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    _, failed, _ = apply.apply(book, plan([], programs, [{'작업': '베끼기', '위치': '0/1', '뒤에': '0/3', '바꿀': '1-2 | 기록하는 학교'}, {'사업': '1-1-1-1', '작업': '옮기기', '위치': '0/2-0/3', '뒤에': '0/7'}]), True)
    said = order(book)
    assert not failed and said.index('1-2기록하는')+1 == said.index('1-1-1-2')


def test_only_the_receiving_side_counts_a_new_heading(tmp_path):
    """제목이 옮겨 간 것은 새로 단 것이 아니다. 보낸 부서와 받은 부서의 안내문에 '새로 단 과제 제목'이라고 적지 않는다."""
    body = [first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), group('1-2', '기록하는 학교'), title('1-2-1-1', '구름 기록'), p('적는다.'), box('숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.')]
    programs = [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/3'), program('1-2-1-1', '구름 기록', '하늘부', '0/5-0/6', 제목묶음='0/4'), program('2-1-1-1', '숲길 걷기', '숲부', '0/8-0/9')]
    files(write(tmp_path/'글.hwpx', [body]), plan([('하늘부', '0/1-0/6'), ('숲부', '0/7-0/9')], programs, [{'작업': '옮기기', '위치': '0/4', '뒤에': '0/7'}]), tmp_path)
    assert not any('새로 단 과제 제목' in (tmp_path/'결과_부서'/name/'안내.txt').read_text(encoding='utf-8-sig') for name in ('하늘부', '숲부'))


def test_a_new_program_between_does_not_bring_the_notice_back():
    """새 제목 아래에 새 사업이 끼어도, 그 뒤의 사업은 여전히 새 제목 아래다."""
    keep = {'제목묶음': '0/2', '부서': '하늘부'}
    rows = [{'번호': '1-1-1-2', '이름': '구름 기록', '범위': '0/6-0/7', **keep}, {'번호': '1-1-1-4', '이름': '안개 그리기', '범위': '0/8-0/9', '제목묶음': '', '부서': '하늘부'}, {'번호': '1-1-1-3', '이름': '달빛 산책', '범위': '0/10-0/11', **keep}]
    record = {'사업': rows, '고침': [{'작업': '베끼기', '_제목만': True, '놓인사업': '1-1-1-2', '옮긴글': '1-2-1 | 기록하는 학교 | 하늘부'}]}
    assert sheet.group_codes({'사업': [{**x, '과제': ['1-2-1']} for x in rows]}, {'1-1-1': '탐구하는 학교', '1-2-1': '기록하는 학교'}, {}, record) == []


def test_a_title_whose_first_colour_is_unknown_is_not_narrowed(tmp_path):
    """전에 칠한 파일에서 처음 색이 둘 가운데 어느 것인지 모르면 좁히지 않는다. 좁히면 색을 되돌릴 때 검정이 된다."""
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.', 3)]]), {'1': '#FFFFFF', '3': '#000000'})
    book = Book(path)
    for c in book.head.iter(H+'charPr'):
        if c.get('id') == '3':
            c.set('height', '1400')
    path.unlink()
    book.save(path)
    for n, (was, now) in enumerate((('별빛 관찰', '달빛구름안개'), ('달빛구름안개', '햇살바람이슬나무'))):
        book = Book(path)
        apply.apply(book, plan([('하늘부', '0/1-0/3')], [program('1-1-1-1', was, '하늘부', '0/2-0/3')], [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/2', '지금': was, '바꿀': now}]), True)
        book.save(path := tmp_path/f'{n}.hwpx')
        with_lines(path, 2, (8800,))
    unmark(book)
    assert {look_of(book, r)[3] for q in book.tops(0)[2].iter(P+'p') if '이슬' in own_text(q) and not outer_tables(q) for r in runs_of(q)} == {'#FFFFFF'}


def test_tables_inside_a_moved_program_keep_their_letters(tmp_path):
    """옮긴 사업의 본문에 있는 '1. 기간 | …' 표는 제목이 아니다."""
    body = [first('앞'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), table([['1. 기간', '4월 1일']]), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.')]
    book = Book(shaped(write(tmp_path/'글.hwpx', [body])))
    _, failed, _ = apply.apply(book, plan([('하늘부', '0/1-0/6')], [program('1-1-1-1', '별빛 관찰', '하늘부', '0/2-0/4'), program('1-1-1-2', '구름 기록', '하늘부', '0/5-0/6')],
                                          [{'사업': '1-1-1-1', '작업': '옮기기', '위치': '0/2-0/4', '뒤에': '0/6'}, {'사업': '1-1-1-1', '작업': '칸', '위치': '0/3#0:0,1', '바꿀': '4월부터 10월 끝까지'}]), True)
    assert not failed and {look_of(book, r)[1:3] for top in book.tops(0) for q in top.iter(P+'p') if '10월' in own_text(q) and not outer_tables(q) for r in runs_of(q)} == {(100, 0)}


@pytest.mark.parametrize('mark', ['Ⅴ-1', '가.', '(가)', '특색1', '사업명:'])
def test_the_gap_after_other_marks_is_left_alone(tmp_path, mark):
    path = shaped(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([[p(f'{mark}    별빛 관찰', 0)]], 0), p('본다.')]]))
    book = Book(path)
    apply.apply(book, plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3')], [{'사업': '1', '작업': '바꾸기', '위치': '0/2', '지금': '별빛 관찰', '바꿀': '별빛'}]), True)
    assert cell_text(next(book.tops(0)[2].iter(P+'tc')), '') == f'{mark}    별빛'
