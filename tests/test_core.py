from itertools import permutations
import json
import re
import zipfile

from openpyxl import load_workbook
import pytest

import apply
from conftest import COL, SEC, box, first, p, picture, put_on_pages, table, tbl, write
from hwpx import (H, P, Book, Colors, Problem, address, cell_text, cells_of, clip, find_once, outer_tables, own_text,
                  particle, readable, resolve, rewrite, save_clip, set_cell, span, spans, spots, squeeze, text)
from numbering import counted
import outline
import proof
import split
import table as sheet


def skeleton(path):
    book = Book(path)
    groups, _ = outline.shapes(book)
    pick = {k: n for n, (key, _) in enumerate(groups, 1) for k, want in
            (('부서', ('글상자', 24)), ('묶음제목', ('한 줄 표', 16)), ('사업', ('한 줄 표', 14))) if (key[0], key[2]) == want}
    table_, similar = outline.parse_map(book, groups, [f'{k}={v}' for k, v in pick.items()] + ['끝=0/17'], None)
    return table_, similar


def run(path, tmp_path, table_, name='결과.hwpx', everything=True):
    src, out = tmp_path/'표.json', tmp_path/name
    src.write_text(json.dumps(table_, ensure_ascii=False), encoding='utf-8')
    apply.main([str(path), str(src), str(out)] + (['--all'] if everything else []))
    return Book(out), json.loads(out.with_suffix('.기록.json').read_text(encoding='utf-8'))


# ── 주소와 찾기 ──
def test_address_and_span():
    assert address('3/25#0.1:2,3') == (3, 25, '0.1', 2, 3)
    assert span('3/25-3/40') == (3, 25, 41)
    for bad in ('3', '3/25#', 'a/b', '3/40-3/25'):
        with pytest.raises(Problem):
            span(bad)


def test_spots_forgive_spacing_and_dots():
    s = '문화ㆍ예술  교육을 한다'
    assert [s[a:b] for a, b in spots(s, '문화·예술 교육')] == ['문화ㆍ예술  교육']


def test_number_is_not_found_inside_longer_number(tmp_path):
    book = Book(write(tmp_path/'a.hwpx', [[first(), p('1-1-3 과제를 12시간 운영')]]))
    for wrong in ('1-1', '2시간'):
        with pytest.raises(Problem, match='찾지 못했'):
            find_once([book.tops(0)[1]], wrong, '')


def test_rewrite_marks_only_changed_words(tmp_path):
    book = Book(write(tmp_path/'a.hwpx', [[first(), p('숲길을 봄에 걷는다.')]]))
    para = book.tops(0)[1]
    rewrite(*find_once([para], '숲길을 봄에 걷는다.', ''), '숲길을 가을에 걷는다.', Colors(book.head))
    assert own_text(para) == '숲길을 가을에 걷는다.'
    red = [r.find(P+'t').text for r in para.findall(P+'run') if r.get('charPrIDRef') == '4']
    assert red == ['가을에']
    assert para.find(P+'linesegarray') is None      # 줄 정보는 한글이 다시 계산하게 지운다


def test_rewrite_keeps_tab_after_text(tmp_path):
    raw = '<hp:t>가나<hp:tab width="100"/>다라</hp:t>'
    book = Book(write(tmp_path/'a.hwpx', [[first(), p(raw=raw)]]))
    para = book.tops(0)[1]
    rewrite(*find_once([para], '가나', ''), '바사', Colors(book.head))
    assert own_text(para) == '바사다라' and len(list(para.iter(P+'tab'))) == 1


def test_changed_total_is_marked_too(tmp_path):
    field = ('<hp:ctrl><hp:fieldBegin id="7" type="FORMULA" name=""/></hp:ctrl><hp:t>100</hp:t><hp:ctrl><hp:fieldEnd beginIDRef="7"/></hp:ctrl>')
    path = write(tmp_path/'a.hwpx', [[first(), table([['계', p(raw=field)]])]])
    out, _ = run(path, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '칸', '위치': '0/1#0:0,1', '바꿀': '250'}]})
    cell = cells_of(outer_tables(out.tops(0)[1])[0])[0, 1]
    ink = {c.get('id'): c.get('textColor') for c in out.head.iter(H+'charPr')}
    assert cell_text(cell) == '250' and '#FF0001' in {ink[r.get('charPrIDRef')] for r in cell.iter(P+'run')}


def test_formula_cell_keeps_formula(tmp_path):
    cell = p(raw='<hp:ctrl><hp:fieldBegin id="7" type="FORMULA"><hp:parameters/></hp:fieldBegin></hp:ctrl><hp:t>10</hp:t>'
                 '<hp:ctrl><hp:fieldEnd beginIDRef="7"/></hp:ctrl>')
    book = Book(write(tmp_path/'a.hwpx', [[first(), table([['계', cell]])]]))
    tc = resolve(book, '0/1#0:0,1')[2]
    set_cell(tc, 25)
    assert cell_text(tc) == '25' and len(list(tc.iter(P+'fieldBegin'))) == len(list(tc.iter(P+'fieldEnd'))) == 1


def test_existing_file_is_never_overwritten(school, tmp_path):
    with pytest.raises(Problem, match='덮어쓰지'):
        Book(school).save(school)


# ── 제목 찾기 ──
def test_map_finds_departments_programs_and_groups(school):
    t, similar = skeleton(school)
    assert [(d['이름'], d['범위']) for d in t['부서']] == [('하늘부', '0/2-0/8'), ('숲부', '0/9-0/16')]
    assert [(x['번호'], x['이름'], x['부서'], x['범위'], x['제목묶음']) for x in t['사업']] == [
        ('1-1-1-1', '별빛 관찰', '하늘부', '0/4-0/6', '0/3'), ('1-1-1-2', '구름 기록', '하늘부', '0/7-0/8', '0/3'),
        ('2-1-1-1', '숲길 걷기', '숲부', '0/11-0/13', '0/10'), ('1-1-2-1', '나무 이름표', '숲부', '0/15-0/16', '0/14')]
    assert similar == []


def test_title_given_by_group_and_address_counts_once(school):
    book = Book(school)
    groups, _ = outline.shapes(book)
    n = next(n for n, (k, _) in enumerate(groups, 1) if (k[0], k[2]) == ('한 줄 표', 14))
    first_one = groups[n-1][1][0]
    t, _ = outline.parse_map(book, groups, [f'사업={n},{first_one[0]}/{first_one[1]}'], None)
    assert len(t['사업']) == len(groups[n-1][1])


def test_map_reports_titles_that_look_different(tmp_path):
    rows = [first(), table([['1-1-1-1', '별', '가']], 1), table([['1-1-1-2', '달', '나']], 1), table([['1-1-1-3', '해', '다']], 3), p('끝')]
    book = Book(write(tmp_path/'a.hwpx', [rows]))
    groups, _ = outline.shapes(book)
    _, similar = outline.parse_map(book, groups, ['사업=1'], None)
    assert [x[2] for x in similar] == ['1-1-1-3 | 해 | 다']


def test_group_and_program_titles_in_one_paragraph(tmp_path):
    both = p(raw=tbl([['1-1', '탐구하는 학교', '하늘부']], 3)+tbl([['1-1-1-1', '별빛 관찰', '담당']], 1))
    path = write(tmp_path/'a.hwpx', [[first(), box('하늘부'), both, p('관찰한다.'), table([['1-1-1-2', '구름 기록', '담당']], 1),
                                      table([['1-1-1-3', '달 기록', '담당']], 1), table([['2-2', '걷는 학교', '하늘부']], 3), box('숲부'), p('끝')]])
    book = Book(path)
    groups, _ = outline.shapes(book)
    pick = {k: n for n, (key, _) in enumerate(groups, 1) for k, want in
            (('부서', ('글상자', 24)), ('묶음제목', ('한 줄 표', 16)), ('사업', ('한 줄 표', 14))) if (key[0], key[2]) == want}
    t, _ = outline.parse_map(book, groups, [f'{k}={v}' for k, v in pick.items()], None)
    assert [(x['번호'], x['범위'], x['제목묶음']) for x in t['사업']][0] == ('1-1-1-1', '0/2-0/3', '0/2')
    t['사업'][0]['새부서'] = '숲부'
    out, record = run(path, tmp_path, t)
    names = [text(q) for q in out.tops(0)]
    assert names[1:4] == ['하늘부', '1-1탐구하는 학교하늘부', '1-1-1-2구름 기록담당']       # 남은 사업의 묶음 제목은 그대로
    assert names[names.index('숲부'):][-3:] == ['1-1탐구하는 학교숲부', '1-1-1-1별빛 관찰담당', '관찰한다.']


def test_title_split_keeps_page_settings_in_the_first_paragraph(tmp_path):
    both = first().replace('<hp:linesegarray>', '<hp:run charPrIDRef="0">'+tbl([['1-1', '탐구하는 학교', '하늘부']], 3)
                           + tbl([['1-1-1-1', '별빛 관찰', '담당']], 1)+'</hp:run><hp:linesegarray>', 1)
    path = write(tmp_path/'a.hwpx', [[both, p('관찰한다.'), table([['1-1-1-2', '구름 기록', '담당']], 1), p('적는다.'), box('숲부'), p('끝')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/0-0/3'}, {'이름': '숲부', '범위': '0/4-0/5'}], '고침': [], '사업': [
        {'번호': '1-1-1-1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/0-0/1', '제목묶음': '0/0'},
        {'번호': '1-1-1-2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/2-0/3', '제목묶음': '0/0', '새부서': '숲부'}]}
    out, _ = run(path, tmp_path, t)
    tops = out.tops(0)
    assert len(list(out.sections[0].iter(P+'secPr'))) == 1 and tops[0].find('.//'+P+'secPr') is not None
    assert [text(q) for q in tops[:3]] == ['1-1탐구하는 학교하늘부', '1-1-1-1별빛 관찰담당', '관찰한다.']


@pytest.mark.parametrize('title, want', [
    ('1-2-3-1 | 별빛 관찰 운영 계획 | 김하늘', ('1-2-3-1', '별빛 관찰 운영 계획', '')),        # 담당자 이름은 옮기지 않는다
    ('3. 별빛 관찰 | 김하늘', ('3', '별빛 관찰', '')), ('3 | 별빛 | 생활인성부', ('3', '별빛', '생활인성부')),
    ('2-1-4-1 2-1-6-1 | 별빛 관찰 | 김하늘', ('2-1-4-1', '별빛 관찰', '')),
    ('별빛 관찰 운영 계획 | 방과후·돌봄', ('', '별빛 관찰 운영 계획', '방과후·돌봄')), ('별빛 관찰', ('', '별빛 관찰', ''))])
def test_title_is_split_without_people(title, want):
    assert outline.parts_of(title) == want


def test_picture_cover_gets_a_name_and_repeated_numbers_get_departments(tmp_path):
    def title(s):
        return box(s, 1)
    path = write(tmp_path/'a.hwpx', [[first(), picture('image1'), title('1. 별빛 관찰'), p('본문'), title('2. 구름 기록'), p('본문'),
                                      picture('image1'), title('1. 숲길 걷기'), p('본문'), title('2. 나무 이름표'), p('본문')]])
    book = Book(path)
    groups, _ = outline.shapes(book)
    n = next(n for n, (k, _) in enumerate(groups, 1) if k[0] == '글상자')
    t, _ = outline.parse_map(book, groups, ['부서=0/1:하늘부,0/6:숲 돌봄부', f'사업={n}'], None)
    assert [d['이름'] for d in t['부서']] == ['하늘부', '숲 돌봄부']
    assert [x['번호'] for x in t['사업']] == ['하늘부 1', '하늘부 2', '숲 돌봄부 1', '숲 돌봄부 2']


def test_missing_numbers_are_reported():
    rows = [{'번호': n, '부서': d} for n, d in (('1', '가부'), ('2', '가부'), ('4', '가부'), ('1', '나부'))]
    assert outline.gaps({'사업': rows}) == ['가부: 3번이 없습니다.']


def test_range_limits_groups_and_rare_big_titles_are_shown(school, capsys):
    outline.main([str(school), '--range', '0/2-0/16'])
    out = capsys.readouterr().out
    assert '하늘부 ∥ 숲부' in out and '부록' not in out
    outline.main([str(school)])
    assert '한 번만 나오는 큰 제목' in capsys.readouterr().out


# ── 반영 ──
def test_addresses_stay_with_the_original_document(school, tmp_path):
    t, _ = skeleton(school)
    t['고침'] = [
        {'작업': '넣기', '위치': '0/5', '바꿀': '망원경을 빌려 쓴다.\n날씨를 먼저 살핀다.'},
        {'작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회'},
        {'작업': '바꾸기', '위치': '0/12', '지금': '숲길을 걷는다.', '바꿀': '숲길을 천천히 걷는다.'}]
    book, record = run(school, tmp_path, t)
    body = [own_text(q) for q in book.tops(0) if own_text(q)]
    assert body[1:5] == ['밤하늘을 관찰한다.', '망원경을 빌려 쓴다.', '날씨를 먼저 살핀다.', '연 3회 운영한다.']
    assert book.tops(0)[6].get('paraPrIDRef') == '1'        # 앞 문단의 자동 번호 모양을 잇는다
    assert '숲길을 천천히 걷는다.' in body
    assert record['부서'] == [{'이름': '하늘부', '범위': '0/2-0/10'}, {'이름': '숲부', '범위': '0/11-0/18'}]


def test_program_moves_under_the_same_task_group(school, tmp_path):
    t, _ = skeleton(school)
    t['사업'][1]['새부서'] = '숲부'
    book, record = run(school, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    assert names.index('1-1-1-2구름 기록담당') == names.index('나무에 이름표를 단다.')+1
    assert sum('탐구하는 학교' in n for n in names) == 2     # 이미 있는 묶음 제목 아래로 들어가므로 새로 만들지 않는다
    assert [x['부서'] for x in record['사업']] == ['하늘부', '숲부', '숲부', '숲부']
    assert record['부서'][0]['범위'] == '0/2-0/6' and record['부서'][1]['범위'] == '0/7-0/16'


def test_program_moves_with_a_copied_group_title(school, tmp_path):
    t, _ = skeleton(school)
    t['사업'][2]['새부서'] = '하늘부'
    book, record = run(school, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    at = names.index('2-1-1-1숲길 걷기담당')
    assert names[at-1] == '2-1걷는 학교하늘부' and at < names.index('숲부')
    assert not any(n == '2-1걷는 학교숲부' for n in names)      # 사업이 모두 나간 묶음 제목은 남기지 않는다


def test_new_department_gets_a_place(school, tmp_path):
    t, _ = skeleton(school)
    t['부서'].append({'이름': '돌봄부', '표지': '0/2', '뒤에': '하늘부'})
    t['사업'][3]['새부서'] = '돌봄부'
    book, record = run(school, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    assert [d['이름'] for d in record['부서']] == ['하늘부', '돌봄부', '숲부']
    a, b = (names.index(x) for x in ('돌봄부', '숲부'))
    assert names[a:b] == ['돌봄부', '1-1탐구하는 학교돌봄부', '1-1-2-1나무 이름표담당', '나무에 이름표를 단다.']


def test_new_sentence_follows_typed_indent(tmp_path):
    path = write(tmp_path/'a.hwpx', [[first(), p('   나) 별을 본다.'), p('끝')]])
    out, _ = run(path, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '넣기', '위치': '0/1', '바꿀': '다) 달을 본다.\n  라) 해를 본다.'}]})
    raw = [''.join(t.text or '' for t in q.iter(P+'t')) for q in out.tops(0)]
    assert raw[2:4] == ['   다) 달을 본다.', '  라) 해를 본다.']        # 스스로 넣은 빈칸은 그대로 둔다


def test_copied_block_follows_the_numbers_of_its_place(school, tmp_path):
    out, _ = run(school, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '베끼기', '위치': '0/5-0/6', '뒤에': '0/12'}]})
    assert [(own_text(q), shown) for q, (*_, shown) in counted(out).items()][3:6] == [('숲길을 걷는다.', '4.'), ('밤하늘을 관찰한다.', '5.'), ('연 2회 운영한다.', '6.')]


def test_group_title_is_never_left_alone_on_a_page(school, tmp_path):
    book = Book(school)
    for i in (3, 7, 11):                                     # 묶음 제목과, 둘째 사업부터의 제목에서 쪽이 나뉜다
        book.tops(0)[i].set('pageBreak', '1')
    book.save(tmp_path/'쪽.hwpx')
    t, _ = skeleton(school)
    t['사업'][0]['새부서'] = '숲부'                             # 묶음 제목 바로 뒤 사업이 나간다
    t['사업'][2]['새부서'] = '하늘부'                           # 쪽 나눔이 있는 사업이 새 묶음 제목과 함께 온다
    out, _ = run(tmp_path/'쪽.hwpx', tmp_path, t)
    seen = {text(q): q.get('pageBreak') for q in out.tops(0)}
    assert seen['1-1탐구하는 학교하늘부'] == '1' and seen['1-1-1-2구름 기록담당'] == '0'
    assert seen['2-1걷는 학교하늘부'] == '1' and seen['2-1-1-1숲길 걷기담당'] == '0'


def labelled(tmp_path):
    """부서 표지 없이 제목에 부서와 담당이 적히고, 사업 하나가 구역을 넘는 계획서."""
    return write(tmp_path/'목표별.hwpx', [
        [first(), box('별빛 관찰 하늘부(김담당)', 1), p('관찰한다.')], [first('이어지는 글'), p('둘째 구역 글')],
        [first('셋째 구역 앞'), box('숲길 걷기 숲부(이담당)', 1), p('걷는다.'), box('1학생 1악기 숲부(박담당)', 1), p('연주한다.')]])


def test_program_may_cross_sections_and_departments_may_be_labels(tmp_path):
    path = labelled(tmp_path)
    book = Book(path)
    groups, _ = outline.shapes(book)
    t, _ = outline.parse_map(book, groups, [f"사업={next(n for n, (k, _) in enumerate(groups, 1) if k[0] == '글상자')}"], None)
    assert [(x['이름'], x['부서'], x['범위']) for x in t['사업']] == [
        ('별빛 관찰', '하늘부', '0/1-0/2,1/0-1/1,2/0-2/0'), ('숲길 걷기', '숲부', '2/1-2/2'), ('1학생 1악기', '숲부', '2/3-2/4')]
    t['사업'][0]['새부서'] = '숲부'                      # 자리는 두고 이름표만 바꾼다
    out, record = run(path, tmp_path, t)
    assert text(out.tops(0)[1]) == '별빛 관찰 숲부(김담당)' and {x['부서'] for x in record['사업']} == {'숲부'}
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    made = Book(tmp_path/'부서'/'숲부'/'숲부.hwpx')
    words = ''.join(text(q) for s in made.sections for q in made.tops(s))
    assert all(w in words for w in ('관찰한다.', '둘째 구역 글', '셋째 구역 앞', '연주한다.'))      # 구역을 넘은 글이 빠지지 않는다


def test_new_program_borrows_shapes(school, tmp_path):
    t, _ = skeleton(school)
    t['사업'].append({'번호': '1-1-1-9', '이름': '달빛 산책', '부서': '하늘부', '범위': ''})
    t['고침'] = [{'사업': '1-1-1-9', '작업': '새 사업', '위치': '0/8', '본문': [
        ['0/4', '1-1-1-9 | 달빛 산책 | 담당'], ['0/5', '달빛 아래를 걷는다.'], ['0/13', [['시기', '내용', '횟수'], ['9월', '산책', '2회']]]]}]
    out, record = run(school, tmp_path, t)
    names = [text(q) for q in out.tops(0)]
    at = names.index('1-1-1-9달빛 산책담당')
    assert at == 9 and names[at+1:at+3] == ['달빛 아래를 걷는다.', '시기내용횟수9월산책2회']
    assert outer_tables(out.tops(0)[at+2])[0].get('rowCnt') == '2' and names[13+3] == '구분시기횟수봄4월1회가을10월1회'      # 본보기는 그대로
    assert [(x['번호'], x['부서'], x['범위']) for x in record['사업']][-1] == ('1-1-1-9', '하늘부', '0/9-0/11')
    assert record['고침'][0]['부서'] == '하늘부' and record['부서'][0]['범위'] == '0/2-0/11'


def test_new_department_with_its_own_front(school, tmp_path):
    t, _ = skeleton(school)
    t['부서'].append({'이름': '돌봄부', '표지': [['0/2', '돌봄부'], ['0/12', '돌봄을 맡는다.']], '뒤에': '하늘부'})
    t['사업'].append({'번호': '9', '이름': '저녁 돌봄', '부서': '돌봄부', '범위': ''})
    t['고침'] = [{'사업': '9', '작업': '새 사업', '위치': '돌봄부', '본문': [['0/4', '9 | 저녁 돌봄 | 담당']]}]
    out, record = run(school, tmp_path, t)
    names = [text(q) for q in out.tops(0)]
    a = names.index('돌봄부')
    assert names[a:a+4] == ['돌봄부', '돌봄을 맡는다.', '9저녁 돌봄담당', '숲부'] and record['부서'][1]['범위'] == f'0/{a}-0/{a+2}'


@pytest.mark.parametrize('body, why', [
    ([['0/4', '제목만']], '칸이 3개'), ([['0/13', '글']], '행 목록'), ([['0/13', [['하나']]]], '칸은 3개'), ([['0/13', ['봄날이', '숲길을', '걷는다']]], '행마다 [ ]'), ('글', '목록으로'), ([['0/2-0/3', '글']], '주소')])
def test_new_program_explains_mistakes(school, tmp_path, capsys, body, why):
    t, _ = skeleton(school)
    t['고침'] = [{'사업': '', '작업': '새 사업', '위치': '0/8', '본문': body}]
    with pytest.raises(Problem, match='만들지 않았'):
        run(school, tmp_path, t)
    assert why in capsys.readouterr().out


def test_titles_stay_on_top_of_the_page(school, tmp_path):
    book = Book(school)
    tops = book.tops(0)
    for i, q in enumerate(tops):
        q.find(P+'linesegarray/'+P+'lineseg').set('vertpos', '0' if i in (0, 2, 7) else '9000')
    filler = tops[6]                                       # 쪽을 채우려고 넣은 빈 줄
    for x in list(filler):
        filler.remove(x)
    book.save(tmp_path/'쪽.hwpx')
    t, _ = skeleton(school)
    out, record = run(tmp_path/'쪽.hwpx', tmp_path, t)
    at = {text(q): q.get('pageBreak') for q in out.tops(0)}
    assert at['1-1-1-2구름 기록담당'] == at['하늘부'] == '1' and at['2-1-1-1숲길 걷기담당'] == '0'
    assert len(out.tops(0)) == len(tops)-1 and record['사업'][0]['범위'] == '0/4-0/5'


def test_insert_and_delete_at_the_same_place(school, tmp_path):
    out, record = run(school, tmp_path, {'부서': [], '사업': [], '고침': [
        {'작업': '지우기', '위치': '0/6'}, {'작업': '넣기', '위치': '0/6', '바꿀': '연 3회로 늘린다.'}]})
    names = [text(q) for q in out.tops(0)]
    assert names[5:8] == ['밤하늘을 관찰한다.', '연 3회로 늘린다.', '1-1-1-2구름 기록담당']


def test_program_stays_in_the_record_when_its_end_is_deleted(school, tmp_path):
    t, _ = skeleton(school)
    t['고침'] = [{'작업': '지우기', '위치': '0/8'}]
    _, record = run(school, tmp_path, t)
    assert [(x['번호'], x['범위']) for x in record['사업']][1] == ('1-1-1-2', '0/7-0/7') and record['부서'][0]['범위'] == '0/2-0/7'


def test_row_address_narrows_the_search_and_memo_goes_into_a_cell(school, tmp_path):
    out, _ = run(school, tmp_path, {'부서': [], '사업': [], '고침': [
        {'작업': '바꾸기', '위치': '0/13#0:2', '지금': '1회', '바꿀': '3회'}, {'작업': '메모', '위치': '0/13#0:1,2', '지금': '1회', '바꿀': '횟수를 정해 주세요'}]})
    grid = cells_of(outer_tables(out.tops(0)[13])[0])
    assert cell_text(grid[2, 2]) == '3회' and next(grid[1, 2].iter(P+'fieldBegin'), None) is not None


def test_merged_cell_height_follows_rows(tmp_path):
    rows = [['계절', '달'], ['봄', '3월'], [None, '4월'], ['가을', '9월']]
    path = write(tmp_path/'a.hwpx', [[first(), table(rows, spans={(1, 0): 2})]])

    def merged(work):
        out, _ = run(path, tmp_path, {'부서': [], '사업': [], '고침': [work]}, f"{work['작업']}.hwpx")
        return cells_of(outer_tables(out.tops(0)[1])[0])[1, 0].find(P+'cellSz').get('height')
    assert merged({'작업': '행 넣기', '위치': '0/1#0:2', '바꿀': '5월'}) == '3000'
    assert merged({'작업': '행 지우기', '위치': '0/1#0:2'}) == '1000'


def test_marks_go_back_to_the_old_colour(school, tmp_path):
    run(school, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회'}]})
    apply.main([str(tmp_path/'결과.hwpx'), '--plain', str(tmp_path/'완성.hwpx')])
    a, b = Book(tmp_path/'결과.hwpx'), Book(tmp_path/'완성.hwpx')
    colours = [[c.get('textColor') for c in x.head.iter(H+'charPr')] for x in (a, b)]
    assert '#FF0001' in colours[0] and set(colours[1]) == {'#000000'} and text(b.tops(0)[6]) == '연 3회 운영한다.'


def test_hint_when_text_is_split_by_a_mark(tmp_path, capsys):
    broken = p(raw='<hp:t>멘토링<hp:lineBreak/>운영</hp:t>')
    path = write(tmp_path/'a.hwpx', [[first(), broken]])
    assert readable(0, 1, Book(path).tops(0)[1]) == ['[0/1] 멘토링↵운영']
    with pytest.raises(Problem):
        run(path, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '바꾸기', '위치': '0/1', '지금': '멘토링운영', '바꿀': '상담'}]})
    assert '나뉜 앞뒤를 따로' in capsys.readouterr().out


def test_missing_programs_and_old_departments_are_reported(tmp_path):
    front = table([['1. 별빛 관찰'], ['2. 구름 기록'], ['3. 숲길 걷기'], ['4. 나무 이름표']])
    path = write(tmp_path/'a.hwpx', [[first(), box('교무하늘부'), front, box('1. 별빛 관찰', 1), p('담당은 옛연구부장이다.'), box('2. 구름 기록', 1),
                                      p('교무부가 돕는다.'), box('3. 숲길 걷기', 1), p('끝')]])
    book = Book(path)
    groups, _ = outline.shapes(book)
    t, _ = outline.parse_map(book, groups, ['부서=0/1', '사업=1'], None)
    assert outline.unlisted(book, t) == ['[0/2] 나무이름표']
    assert outline.strange_departments(book, t) == ['옛연구부 1곳 [0/4]']       # '교무부'는 교무하늘부의 줄임말로 본다


def test_overlap_and_owner_hints(tmp_path, capsys):
    same = [p(s) for s in ('학생이 스스로 책을 고르고 친구와 생각을 나누며 기록장을 꾸준히 적는다.', '도서관 사서와 함께 달마다 주제 도서를 정해 교실에 둔다.',
                           '가정에서도 이어 읽도록 읽은 쪽수를 알림장에 표시한다.')]
    front = table([['사업', '부서'], ['아침 독서 운동', '숲부'], ['구름 기록 활동', '하늘부']])
    path = write(tmp_path/'a.hwpx', [[first(), front, box('하늘부'), box('아침 독서 운동', 1), *same, box('구름 기록 활동', 1), p('구름을 날마다 살피고 모양과 높이를 표로 적는다.'),
                                      box('숲부'), box('책 읽는 저녁', 1), *same]])
    book = Book(path)
    groups, _ = outline.shapes(book)
    kinds = {(k[0], k[2]): n for n, (k, _) in enumerate(groups, 1)}
    t, _ = outline.parse_map(book, groups, [f"부서={kinds['글상자', 24]}", f"사업={kinds['글상자', 14]}"], None)
    twins = outline.overlaps(book, t)
    assert [(x['이름'], y['이름']) for _, x, y, _ in twins] == [('아침 독서 운동', '책 읽는 저녁')] and twins[0][0] > .9
    assert [w.split(':')[0] for w in outline.table_owners(book, t)] == ['하늘부 1 아침 독서 운동']


def test_same_training_in_two_departments(tmp_path):
    path = write(tmp_path/'a.hwpx', [[first(), box('하늘부'), box('학교 안전 교실', 1), p('교직원 심폐소생술 연수를 연다.'),
                                      box('숲부'), box('응급 환자 관리', 1), p('전 직원이 심폐소생술 교육을 받는다. 관련 연수를 안내한다.')]])
    book = Book(path)
    groups, _ = outline.shapes(book)
    kinds = {k[2]: n for n, (k, _) in enumerate(groups, 1)}
    t, _ = outline.parse_map(book, groups, [f'부서={kinds[24]}', f'사업={kinds[14]}'], None)
    rows = outline.shared_names(book, t)
    assert len(rows) == 1 and rows[0][0].startswith('심폐소생술: 하늘부')
    assert [w.split(']')[1].strip()[:8] for w in rows[0][1]] == ['교직원 심폐소생', '전 직원이 심폐']            # 대상이 같은지 견줄 수 있게 문장을 함께 보인다


def only(fixes):
    return {'부서': [], '사업': [], '고침': fixes}


def test_paragraph_is_rescued_before_the_rest_is_deleted(school, tmp_path):
    out, _ = run(school, tmp_path, only([{'작업': '지우기', '위치': '0/5-0/6'}, {'작업': '옮기기', '위치': '0/6', '뒤에': '0/12'}]))
    names = [text(q) for q in out.tops(0)]
    assert '밤하늘을 관찰한다.' not in names and names[names.index('숲길을 걷는다.')+1] == '연 2회 운영한다.'


def test_rows_keep_their_order_and_cells_keep_their_place(tmp_path):
    path = write(tmp_path/'a.hwpx', [[first(), table([['달', '일'], ['3월', '심기'], ['9월', '줍기']])]])
    out, _ = run(path, tmp_path, only([{'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': f'{m}월 | 돌보기'} for m in (4, 5, 6)]
                                      + [{'작업': '넣기', '위치': '0/1#0:2,1', '바꿀': '모으기'}]))
    grid = {k: cell_text(v) for k, v in cells_of(outer_tables(out.tops(0)[1])[0]).items()}
    assert [grid[r, 0] for r in range(6)] == ['달', '3월', '4월', '5월', '6월', '9월'] and grid[5, 1] == '줍기 / 모으기'


def test_group_title_stays_when_its_first_program_is_deleted(tmp_path):
    both = p(raw=tbl([['1-1', '탐구하는 학교', '하늘부']], 3)+tbl([['1-1-1-1', '별빛 관찰', '담당']], 1))
    path = write(tmp_path/'a.hwpx', [[first(), box('하늘부'), both, p('관찰한다.'), table([['1-1-1-2', '구름 기록', '담당']], 1), p('적는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/5'}], '고침': [{'작업': '지우기', '위치': '0/2-0/3'}], '사업': [
        {'번호': c, '이름': n, '부서': '하늘부', '범위': r, '제목묶음': '0/2'} for c, n, r in (('1-1-1-1', '별빛 관찰', '0/2-0/3'), ('1-1-1-2', '구름 기록', '0/4-0/5'))]}
    out, _ = run(path, tmp_path, t)
    assert [text(q) for q in out.tops(0)] == ['', '하늘부', '1-1탐구하는 학교하늘부', '1-1-1-2구름 기록담당', '적는다.']


def test_new_department_waits_for_approval_and_reads_numbered_covers(tmp_path):
    path = write(tmp_path/'a.hwpx', [[first(), box('01 하늘부'), box('1. 별빛 관찰', 1), p('본다.'), box('02 숲부'), box('1. 숲길 걷기', 1), p('걷는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}, {'이름': '숲부', '범위': '0/4-0/6'}, {'이름': '돌봄부', '표지': '0/1', '뒤에': '숲부'}], '고침': [],
         '사업': [{'번호': 'ㄱ', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3'}, {'번호': 'ㄴ', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/5-0/6', '새부서': '돌봄부'}]}
    out, record = run(path, tmp_path, t, '아직.hwpx', everything=False)
    assert [d['이름'] for d in record['부서']] == ['하늘부', '숲부'] and not any('돌봄부' in text(q) for q in out.tops(0))
    t['사업'][1]['확인'] = '승인'
    out, record = run(path, tmp_path, t, '승인.hwpx', everything=False)
    assert [text(q) for q in out.tops(0)][4:] == ['02 숲부', '01 돌봄부', '1. 숲길 걷기', '걷는다.']


def test_group_titles_with_an_empty_cell_are_told_apart():
    from hwpx import parse
    make = lambda *cells: parse(('<r xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph">'+table([list(cells)])+'</r>').encode())[0]
    assert apply.heading_key(make('1', '', '별을 본다'), '하늘부') != apply.heading_key(make('1', '', '숲을 걷는다'), '하늘부')
    assert apply.heading_key(make('1-1', '별을 본다', '하늘부'), '하늘부') == apply.heading_key(make('1-1', '별을 본다', '숲부'), '숲부')


def test_first_paragraph_of_a_department_may_move_away(tmp_path):
    """부서 표지 없이 사업 제목부터 시작하는 부서에서 그 첫 사업을 옮긴다."""
    path = write(tmp_path/'a.hwpx', [[first('앞'), box('1. 별빛 관찰', 1), p('관찰한다.'), box('2. 구름 기록', 1), p('적는다.'), box('1. 숲길 걷기', 1), p('걷는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/4'}, {'이름': '숲부', '범위': '0/5-0/6'}], '고침': [], '사업': [
        {'번호': 'ㄱ', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/1-0/2', '새부서': '숲부'},
        {'번호': 'ㄴ', '이름': '구름 기록', '부서': '하늘부', '범위': '0/3-0/4'}, {'번호': 'ㄷ', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/5-0/6'}]}
    out, record = run(path, tmp_path, t)
    assert [text(q) for q in out.tops(0)] == ['앞', '2. 구름 기록', '적는다.', '1. 숲길 걷기', '걷는다.', '1. 별빛 관찰', '관찰한다.']
    assert [d['범위'] for d in record['부서']] == ['0/1-0/2', '0/3-0/6']


def test_explicit_move_with_the_group_title(school, tmp_path):
    t, _ = skeleton(school)
    t['사업'][3]['새부서'] = '하늘부'
    t['고침'] = [{'사업': '1-1-2-1', '작업': '옮기기', '위치': '0/14-0/16', '뒤에': '0/6'}]
    out, record = run(school, tmp_path, t)
    names = [text(q) for q in out.tops(0)]
    assert names[7:10] == ['1-1탐구하는 학교숲부', '1-1-2-1나무 이름표담당', '나무에 이름표를 단다.']
    assert {x['번호']: x['부서'] for x in record['사업']}['1-1-2-1'] == '하늘부' and record['고침'][0]['부서'] == '하늘부'


def test_rows_are_added_and_removed_with_merged_cells(tmp_path):
    rows = [['계절', '달', '일'], ['봄', '3월', '걷기'], [None, '4월', '심기'], ['가을', '9월', '줍기']]
    path = write(tmp_path/'a.hwpx', [[first(), table(rows, spans={(1, 0): 2}), p('끝')]])
    book, _ = run(path, tmp_path, {'부서': [], '사업': [], '고침': [
        {'작업': '행 넣기', '위치': '0/1#0:2', '바꿀': '5월 | 가꾸기'}, {'작업': '행 지우기', '위치': '0/1#0:3'},
        {'작업': '칸', '위치': '0/1#0:1,2', '바꿀': '함께 걷기'}]})
    tbl = outer_tables(book.tops(0)[1])[0]
    grid = {k: cell_text(v) for k, v in cells_of(tbl).items()}
    assert tbl.get('rowCnt') == '4' and grid[3, 1] == '5월' and grid[1, 2] == '함께 걷기' and '9월' not in grid.values()
    assert cells_of(tbl)[1, 0].find(P+'cellSpan').get('rowSpan') == '3'


def test_row_added_below_where_a_merged_label_starts(tmp_path):
    path = write(tmp_path/'a.hwpx', [[first(), table([['구분', '내용'], ['봄', '심기'], [None, '물 주기'], ['가을', '거두기']], spans={(1, 0): 2})]])
    row = {'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': '북돋우기'}       # '봄' 칸은 새 행까지 저절로 늘어난다
    out, _ = run(path, tmp_path, {'부서': [], '사업': [], '고침': [row]})
    t = outer_tables(out.tops(0)[1])[0]
    seen = [(int(tc.find(P+'cellAddr').get('rowAddr'))+k, int(tc.find(P+'cellAddr').get('colAddr')))
            for tc in t.iter(P+'tc') for k in range(int(tc.find(P+'cellSpan').get('rowSpan')))]
    assert len(seen) == len(set(seen)) == 5*2                           # 겹치거나 빈 자리가 없다
    assert [cell_text(tc) for tc in t.findall(P+'tr')[2].findall(P+'tc')] == ['북돋우기']


@pytest.mark.parametrize('gone', [(1,), (1, 2), (2,), (1, 2, 3), (3, 4), (1, 4, 5)])
def test_a_row_where_merged_cells_start_can_be_removed(tmp_path, gone):
    """과제 이름이 여러 행에 걸친 목록에서 첫 행을 지우면, 걸친 칸은 다음 행이 넘겨받는다."""
    rows = [['과제', '번호', '사업', '쪽'], ['함께 배우는 학교', '1', '별빛 관찰', '3'], [None, '2', '구름 기록', '5'], [None, '3', '비 재기', None], ['튼튼한 학교', '4', '숲길 걷기', '9'], [None, '5', '달빛 산책', '11']]
    path = write(tmp_path/'a.hwpx', [[first(), table(rows, spans={(1, 0): 3, (2, 3): 2, (4, 0): 2}), p('끝')]])
    out, record = run(path, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '행 지우기', '위치': f'0/1#0:{r}'} for r in gone]})
    t = outer_tables(out.tops(0)[1])[0]
    seen = [(int(tc.find(P+'cellAddr').get('rowAddr'))+k, int(tc.find(P+'cellAddr').get('colAddr'))) for tc in t.iter(P+'tc') for k in range(int(tc.find(P+'cellSpan').get('rowSpan')))]
    assert len(seen) == len(set(seen)) == (6-len(gone))*4 and t.get('rowCnt') == str(6-len(gone))          # 겹치거나 빈 자리가 없다
    for tr in t.findall(P+'tr'):
        assert [int(tc.find(P+'cellAddr').get('colAddr')) for tc in tr.findall(P+'tc')] == sorted(int(tc.find(P+'cellAddr').get('colAddr')) for tc in tr.findall(P+'tc'))
    whole = text(out.tops(0)[1])
    assert [r for r in range(1, 6) if rows[r][2] in whole] == [r for r in range(1, 6) if r not in gone]
    assert ('함께 배우는 학교' in whole) == (not {1, 2, 3} <= set(gone)) and ('튼튼한 학교' in whole) == (not {4, 5} <= set(gone))
    assert all('함께 배우는' not in r['지금'] for r in record['고침']) or {1, 2, 3} <= set(gone)          # 넘겨준 칸은 지운 글이 아니다


def test_rows_added_together_share_their_group_cell(tmp_path):
    """같은 자리에 넣은 두 행의 묶음 이름이 같으면 묶음 칸 하나가 두 행에 걸친다. 행의 높이는 본뜬 행을 따른다."""
    rows = [['과제', '번호', '사업'], ['함께 배우는 학교', '1', '별빛 관찰'], [None, '2', '구름 기록']]
    path = write(tmp_path/'a.hwpx', [[first(), table(rows, spans={(1, 0): 2}, height=2800), p('끝')]])
    more = [{'작업': '행 넣기', '위치': '0/1#0:2', '바꿀': f'{task} | {n} | {name}'} for task, n, name in (('튼튼한 학교', 3, '숲길 걷기'), ('튼튼한 학교', 4, '달빛 산책'), ('밝은 학교', 5, '새소리 듣기'))]
    out, _ = run(path, tmp_path, {'부서': [], '사업': [], '고침': more})
    t = outer_tables(out.tops(0)[1])[0]
    seen = [(int(tc.find(P+'cellAddr').get('rowAddr'))+k, int(tc.find(P+'cellAddr').get('colAddr'))) for tc in t.iter(P+'tc') for k in range(int(tc.find(P+'cellSpan').get('rowSpan')))]
    assert len(seen) == len(set(seen)) == 6*3
    assert [(cell_text(tc), tc.find(P+'cellSpan').get('rowSpan')) for (r, c), tc in sorted(cells_of(t).items()) if c == 0] == [('과제', '1'), ('함께 배우는 학교', '2'), ('튼튼한 학교', '2'), ('밝은 학교', '1')]
    assert {tc.find(P+'cellSz').get('height') for (r, c), tc in cells_of(t).items() if c == 1} == {'2800'} and cells_of(t)[3, 0].find(P+'cellSz').get('height') == '5600'


def test_last_row_of_a_table_is_not_removed(tmp_path, capsys):
    path = write(tmp_path/'a.hwpx', [[first(), table([['하나뿐인 행', '글']])]])
    with pytest.raises(Problem, match='만들지 않았'):
        run(path, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '행 지우기', '위치': '0/1#0:0'}]})
    assert '행이 하나 남은 표' in capsys.readouterr().out


def test_nothing_is_written_when_one_edit_fails(school, tmp_path):
    t, _ = skeleton(school)
    t['고침'] = [{'작업': '바꾸기', '위치': '0/6', '지금': '없는 글', '바꿀': '새 글'}]
    with pytest.raises(Problem, match='만들지 않았'):
        run(school, tmp_path, t)
    assert not (tmp_path/'결과.hwpx').exists()


def test_only_approved_rows_are_applied(school, tmp_path):
    t, _ = skeleton(school)
    t['고침'] = [{'작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '확인': '승인'},
               {'작업': '바꾸기', '위치': '0/12', '지금': '걷는다', '바꿀': '뛴다', '확인': ''}]
    book, record = run(school, tmp_path, t, everything=False)
    whole = ''.join(own_text(q) for q in book.tops(0))
    assert '연 3회' in whole and '숲길을 걷는다.' in whole and len(record['고침']) == 1


def test_memo_has_one_pair_and_keeps_text(school, tmp_path):
    book, _ = run(school, tmp_path, {'부서': [], '사업': [], '고침': [
        {'작업': '메모', '위치': '0/5', '지금': '밤하늘', '바꿀': '시간을 확인해 주세요.'}]})
    q = book.tops(0)[5]
    assert own_text(q) == '밤하늘을 관찰한다.'
    assert len(list(q.iter(P+'fieldBegin'))) == len(list(q.iter(P+'fieldEnd'))) == 1


def settings(book, sec):
    """구역마다 용지·단 설정이 첫 문단의 한 run에 한 벌만 있어야 한다."""
    root = book.sections[sec]
    assert [len(list(root.iter(P+t))) for t in ('secPr', 'colPr')] == [1, 1]
    run_ = root[0].find(P+'run')
    return sorted(c.tag.split('}')[1] for c in run_) == ['ctrl', 'secPr'] and root[0].get('pageBreak') == '0'


def test_first_paragraph_can_be_deleted(school, tmp_path):
    book, _ = run(school, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '지우기', '위치': '0/0-0/1'}]})
    assert text(book.tops(0)[0]) == '하늘부' and settings(book, 0)


@pytest.mark.parametrize('only', [False, True])
def test_program_at_the_start_of_a_section_can_move(tmp_path, only):
    """구역의 첫 문단이 곧 사업 제목인 계획서가 있다. 용지 설정은 두고 사업만 옮긴다."""
    title = [p(extra=f'<hp:run charPrIDRef="0">{SEC}{COL}</hp:run>', raw=tbl([['1', '별빛 관찰', '담당']], 1)), p('밤하늘을 관찰한다.')]
    rest = [] if only else [table([['2', '구름 기록', '담당']], 1), p('구름을 적는다.')]
    src = write(tmp_path/'글.hwpx', [[first('가상 계획'), box('숲부'), table([['3', '숲길 걷기', '담당']], 1), p('걷는다.'), box('하늘부')], title+rest])
    t = {'부서': [{'이름': '숲부', '범위': '0/1-0/3'}, {'이름': '하늘부', '범위': f'0/4-0/4,1/0-1/{1 if only else 3}'}], '고침': [],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '1/0-1/1', '새부서': '숲부'},
                 {'번호': '3', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/2-0/3', '새부서': ''}]}
    book, record = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)] == ['가상 계획', '숲부', '3숲길 걷기담당', '걷는다.', '1별빛 관찰담당', '밤하늘을 관찰한다.', '하늘부']
    assert [text(q) for q in book.tops(1)] == ([''] if only else ['2구름 기록담당', '구름을 적는다.'])
    assert settings(book, 0) and settings(book, 1) and book.tops(0)[4].get('pageBreak') == '1'
    assert next(x['범위'] for x in record['사업'] if x['번호'] == '1') == '0/4-0/5'


# ── 부서 파일 ──
def test_section_and_column_settings_share_one_run(tmp_path):
    """갈라지면 한글이 HWPX로 저장하다가 꺼진다. 실제 부서 파일에서 있었던 일이다."""
    own = p('하늘부', 2, extra=f'<hp:run charPrIDRef="0">{COL}</hp:run><hp:run charPrIDRef="1"/>')
    book = Book(write(tmp_path/'a.hwpx', [[first('앞'), own, p('본문')]]))
    top = clip(book, [(0, 1, 3)])[0][0]
    run_ = top.find(P+'run/'+P+'secPr').getparent()
    assert [c.tag.split('}')[1] for c in run_] == ['secPr', 'ctrl']
    assert len(list(top.iter(P+'colPr'))) == 1


def test_clip_carries_only_its_own_pictures_and_no_preview(tmp_path):
    path = write(tmp_path/'a.hwpx', [[first('앞'), picture('image1'), p('가'), picture('image2'), p('나')]], ('image1', 'image2'))
    book, out = Book(path), tmp_path/'부서.hwpx'
    save_clip(book, clip(book, [(0, 3, 5)]), out)
    with zipfile.ZipFile(out) as z:
        names, hpf = z.namelist(), z.read('Contents/content.hpf').decode()
    assert names[0] == 'mimetype' and 'BinData/image2.png' in names and 'BinData/image1.png' not in names
    assert not any('Preview' in n for n in names) and '비밀 제목' not in hpf


def test_scattered_ranges_are_joined(school):
    book = Book(school)
    root, = clip(book, [(0, 4, 7), (0, 15, 17)])
    assert [text(q) for q in root][1:] == ['밤하늘을 관찰한다.', '연 2회 운영한다.', '1-1-2-1나무 이름표담당', '나무에 이름표를 단다.']


def test_textbox_title_is_found(tmp_path):
    book = Book(write(tmp_path/'a.hwpx', [[first(), box('가부'), p('글'), box('나부')]]))
    (key, found), *_ = outline.shapes(book)[0]
    assert key[:3] == ('글상자', 0, 24) and [f[2] for f in found] == ['가부', '나부']


def test_sentence_with_special_spaces_can_be_edited(tmp_path):
    """화면에는 보통 빈칸과 똑같이 보이는 고정폭·묶음 빈칸이 문장 가운데 흔하다."""
    line = '<hp:t>봄<hp:fwSpace/>소풍을<hp:nbSpace/>연 2회 간다.</hp:t>'
    src = write(tmp_path/'글.hwpx', [[first('가상 계획'), p(raw=line), p(raw=line), p(raw='<hp:t>합계<hp:tab/>30명</hp:t>')]])
    fix = {'작업': '바꾸기', '위치': '0/1', '지금': '봄 소풍을 연 2회 간다.', '바꿀': '봄 소풍을 연 3회 간다.'}
    book, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': [fix]})
    edited, other = book.tops(0)[1:3]
    assert text(edited) == '봄 소풍을 연 3회 간다.' and next(edited.iter(P+'fwSpace'), None) is None
    assert next(other.iter(P+'fwSpace'), None) is not None and next(other.iter(P+'nbSpace'), None) is not None      # 고치지 않은 문단은 그대로
    with pytest.raises(Problem, match='"합계" "30명"'):         # 어디서 나뉘었는지 알려 준다
        find_once(book.tops(0)[3:], '합계 30명', '')


@pytest.mark.parametrize('at, words', [('0/13#0:1,1', '4월'), ('0/5', '밤하늘')])
def test_memo_drops_stale_line_positions(school, tmp_path, at, words):
    """메모를 달면 글자 위치가 밀린다. 표 칸에 옛 줄 정보가 남으면 한글이 그 뒤를 모두 버린다(실제 한글에서 확인)."""
    book, _ = run(school, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '메모', '위치': at, '지금': words, '바꿀': '확인해 주세요.'}]})
    noted = [q for q in book.sections[0].iter(P+'p') if q.find(P+'run/'+P+'ctrl/'+P+'fieldBegin') is not None]
    assert len(noted) == 1 and noted[0].find(P+'linesegarray') is None


def test_hidden_marks_do_not_split_text(tmp_path):
    """'쪽 번호 감추기' 같은 부호가 부서 이름 가운데 들어 있는 표지가 있다."""
    hide = '<hp:ctrl><hp:pageHiding hidePageNum="1"/></hp:ctrl>'
    cover = p(raw=f'<hp:t>01 하</hp:t>{hide}<hp:t>늘부</hp:t>')
    src = write(tmp_path/'글.hwpx', [[first('가상 계획'), cover, table([['1', '별빛 관찰', '담당']], 1), p('관찰한다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}, {'이름': '숲부', '표지': '0/1', '뒤에': '하늘부'}],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '새부서': '숲부'}], '고침': []}
    book, _ = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)][1:3] == ['01 하늘부', '01 숲부'] and len(list(book.sections[0].iter(P+'pageHiding'))) == 2


def test_cover_after_a_page_breaking_blank_line_keeps_its_page(tmp_path):
    """표지 앞의 '쪽 나눔이 걸린 빈 줄'이 앞 부서의 마지막 사업에 딸려 옮겨 가면, 표지가 앞쪽 가운데로 올라붙었다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), table([['2', '구름 기록', '담당']], 1),
                                    p('적는다.'), p(''), box('숲부'), table([['3', '숲길 걷기', '담당']], 1), p('걷는다.'), p(''), p('부록', 2), p('규정')]])
    put_on_pages(src, {0, 1, 6, 11})
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/6'}, {'이름': '숲부', '범위': '0/7-0/10'}], '고침': [],
         '사업': [{'번호': str(n), '이름': name, '부서': dept, '범위': where, '새부서': new} for n, name, dept, where, new in (
             (1, '별빛 관찰', '하늘부', '0/2-0/3', ''), (2, '구름 기록', '하늘부', '0/4-0/6', '숲부'), (3, '숲길 걷기', '숲부', '0/8-0/10', ''))]}
    book, _ = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)] == ['앞', '하늘부', '1별빛 관찰담당', '본다.', '숲부', '3숲길 걷기담당', '걷는다.', '2구름 기록담당', '적는다.', '부록', '규정']
    assert [text(q) for q in book.tops(0) if q.get('pageBreak') == '1'] == ['하늘부', '숲부', '부록']      # 마지막 부서 뒤의 부록도 제 쪽에서


@pytest.mark.parametrize('new', [False, True])
def test_programs_go_before_the_memo_page(tmp_path, new):
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), box('숲부'),
                                    table([['3', '숲길 걷기', '담당']], 1), p('걷는다.'), box('MEMO'), p(''), p(''), p('부록', 2)]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}, {'이름': '숲부', '범위': '0/4-0/9'}], '고침': [],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '새부서': '' if new else '숲부'},
                 {'번호': '3', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/5-0/6', '새부서': ''}]}
    if new:
        t['사업'].append({'번호': '4', '이름': '별빛 관찰', '부서': '숲부', '범위': ''})
        t['고침'] = [{'사업': '4', '작업': '새 사업', '위치': '숲부', '본문': [['0/5', '4 | 별빛 관찰 | 담당']]}]
    book, _ = run(src, tmp_path, t)
    names = [text(q) for q in book.tops(0) if text(q)]
    assert names.index('걷는다.') < next(i for i, s in enumerate(names) if '별빛 관찰' in s and i > names.index('숲부')) < names.index('MEMO')
    assert next(q for q in book.tops(0) if text(q) == 'MEMO').get('pageBreak') == '1'


def test_new_program_details(school, tmp_path):
    """빈 줄을 넣을 수 있고, 본보기에 달아 둔 메모는 따라오지 않으며, 높은 본보기 행은 글에 맞춰 낮아진다."""
    book = Book(school)
    for size in book.tops(0)[13].iter(P+'cellSz'):
        size.set('height', '9000')
    school.unlink()
    book.save(school)
    t, _ = skeleton(school)
    t['사업'].append({'번호': '9', '이름': '달빛 산책', '부서': '하늘부', '범위': ''})
    t['고침'] = [{'작업': '메모', '위치': '0/13#0:1,1', '지금': '4월', '바꿀': '언제인가요?'},
               {'사업': '9', '작업': '새 사업', '위치': '0/8', '본문': [['0/4', '9 | 달빛 산책 | 담당'], ['0/5', ''], ['0/13', [['시기', '내용', '횟수'], ['9월', '산책', '2회']]]]}]
    out, _ = run(school, tmp_path, t)
    tops = out.tops(0)
    at = next(i for i, q in enumerate(tops) if '달빛 산책' in text(q))
    assert text(tops[at+1]) == '' and text(tops[at+2]) == '시기내용횟수9월산책2회'
    assert not list(tops[at+2].iter(P+'fieldBegin')) and len(list(out.sections[0].iter(P+'fieldBegin'))) == 1
    tbl_ = outer_tables(tops[at+2])[0]
    heights = {int(z.get('height')) for z in tbl_.iter(P+'cellSz')}
    assert max(heights) < 3000 and int(tbl_.find(P+'sz').get('height')) == sum(int(tr.find(P+'tc/'+P+'cellSz').get('height')) for tr in tbl_.findall(P+'tr'))


@pytest.mark.parametrize('words, wrap', [('가을과 겨울에 두 번씩 나누어 운영하는 달빛 아래 긴 산책 행사', 'BREAK'), ('5월', 'SQUEEZE')])
def test_squeezed_cell_opens_up_for_longer_text(school, tmp_path, words, wrap):
    book = Book(school)
    for sub in book.tops(0)[13].iter(P+'subList'):
        sub.set('lineWrap', 'SQUEEZE')
    school.unlink()
    book.save(school)
    out, _ = run(school, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '칸', '위치': '0/13#0:1,1', '바꿀': words}]})
    grid = cells_of(outer_tables(out.tops(0)[13])[0])
    assert grid[1, 1].find(P+'subList').get('lineWrap') == wrap and grid[1, 0].find(P+'subList').get('lineWrap') == 'SQUEEZE'


def test_replace_everywhere(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('늘봄교실 안내'), p('늘봄교실을 연다. 늘봄교실은 무료다.'), table([['구분', '때'], ['늘봄교실', '4월']]), p('늘봄교실로 간다.'),
                                    p('늘봄교실 규정')]])
    fix = {'작업': '모두 바꾸기', '위치': '0/1-0/4', '빼고': '0/4', '지금': '늘봄교실', '바꿀': '방과후 프로그램 나누기'}
    book, record = run(src, tmp_path, {'부서': [], '사업': [], '고침': [fix]})
    assert [text(q) for q in book.tops(0)] == ['늘봄교실 안내', '방과후 프로그램 나누기를 연다. 방과후 프로그램 나누기는 무료다.', '구분때방과후 프로그램 나누기4월',
                                               '방과후 프로그램 나누기로 간다.', '늘봄교실 규정']
    assert record['고침'][0]['곳'] == ['0/1', '0/1', '0/2', '0/3']
    out, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': [{**fix, '위치': '전체', '빼고': '', '바꿀': '늘봄교실 교육'}]}, '또.hwpx')
    assert text(out.tops(0)[1]) == '늘봄교실 교육을 연다. 늘봄교실 교육은 무료다.'
    with pytest.raises(Problem):
        run(src, tmp_path, {'부서': [], '사업': [], '고침': [{**fix, '지금': '없는 말'}]}, '없음.hwpx')


@pytest.mark.parametrize('word, tail, right', [('나누기', '을 연다', ('를', 1)), ('교실', '를', ('을', 1)), ('교실', '으로 간다', ('로', 2)), ('학급', '로', ('으로', 1)),
                                               ('나무', '이름', ('', 0)), ('ABC', '은', ('', 0)), ('학교', ' 은', ('', 0)), ('1-1-3', '를', ('을', 1)), ('1-1-2', '은', ('는', 1)), ('1-1-1', '으로', ('로', 2))])
def test_particles_follow_the_last_syllable(word, tail, right):
    assert particle(word, tail) == right


def test_memo_on_text_split_by_a_field(tmp_path):
    """합계 칸은 숫자가 계산식 안에, '원'이 밖에 있어 '30,000원'을 통째로 찾을 수 없다."""
    cell = ('<hp:ctrl><hp:fieldBegin id="7" type="FORMULA"/></hp:ctrl><hp:t>30,000</hp:t><hp:ctrl><hp:fieldEnd beginIDRef="7"/></hp:ctrl><hp:t>원</hp:t>')
    src = write(tmp_path/'글.hwpx', [[first('앞'), p(raw=cell)]])
    book, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '메모', '위치': '0/1', '지금': '30,000원', '바꿀': '합계가 맞나요?'}]})
    q = book.tops(0)[1]
    assert text(q) == '30,000원' and [f.get('type') for f in q.iter(P+'fieldBegin')] == ['FORMULA', 'MEMO']


def test_padding_blanks_do_not_travel_with_a_program(tmp_path):
    """사업 끝의 빈 줄은 쪽을 채우려고 둔 것이다. 쪽 나눔이 걸린 빈 줄까지 따라가면 옮긴 곳에 빈 쪽이 생긴다."""
    breaking = re.sub('<hp:linesegarray>.*?</hp:linesegarray>', '', p('')).replace('pageBreak="0"', 'pageBreak="1"')
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), p(''), p(''), breaking, box('숲부'),
                                    table([['3', '숲길 걷기', '담당']], 1), p('걷는다.'), p(''), p(''), box('물부'), table([['4', '물놀이', '담당']], 1), p('논다.')]])
    put_on_pages(src, {0, 1, 12})
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/6'}, {'이름': '숲부', '범위': '0/7-0/11'}, {'이름': '물부', '범위': '0/12-0/14'}], '고침': [],
         '사업': [{'번호': str(n), '이름': name, '부서': dept, '범위': where, '새부서': new} for n, name, dept, where, new in (
             (1, '별빛 관찰', '하늘부', '0/2-0/6', '물부'), (3, '숲길 걷기', '숲부', '0/8-0/11', ''), (4, '물놀이', '물부', '0/13-0/14', ''))]}
    book, _ = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)] == ['앞', '하늘부', '숲부', '3숲길 걷기담당', '걷는다.', '물부', '4물놀이담당', '논다.', '1별빛 관찰담당', '본다.']
    assert [text(q) for q in book.tops(0) if q.get('pageBreak') == '1'] == ['하늘부', '숲부', '물부', '1별빛 관찰담당']      # 쪽 맨 위의 표지에 이어지던 사업은 옮긴 곳에서도 새 쪽에서


def test_padding_before_a_page_break_inside_a_program(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), p(''), p(''), p('둘째 쪽').replace('pageBreak="0"', 'pageBreak="1"'),
                                    p(''), p('끝.')]])
    put_on_pages(src, {0, 1, 6})
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/8'}], '고침': [{'작업': '넣기', '위치': '0/3', '바꿀': '한 줄 더 넣는다.'}],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/8', '새부서': ''}]}
    book, record = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)] == ['앞', '하늘부', '1별빛 관찰담당', '본다.', '한 줄 더 넣는다.', '둘째 쪽', '', '끝.'] and record['사업'][0]['범위'] == '0/2-0/7'


def test_tidied_blank_line_does_not_swallow_the_next_program(tmp_path):
    """옮겨 둔 빈 줄이 새 부서 표지 바로 앞에 오면 정리되는데, 그 뒤에 붙을 사업까지 없어지면 안 된다."""
    body = [first('앞'), box('하늘부'), table([['1-1', '탐구', '하늘부']], 3), table([['1-1-1', '별빛 관찰', '담당']], 1), p('본다.'), p(''), p('적는다.'),
            box('물부'), table([['1-1', '탐구', '물부']], 3), table([['1-1-2', '물놀이', '담당']], 1), p('논다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/6'}, {'이름': '물부', '범위': '0/7-0/10'}, {'이름': '새부', '표지': '0/1', '뒤에': '물부'}],
         '사업': [{'번호': '1-1-1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/3-0/6', '제목묶음': '0/2', '새부서': '물부'},
                 {'번호': '1-1-2', '이름': '물놀이', '부서': '물부', '범위': '0/9-0/10', '제목묶음': '0/8', '새부서': ''},
                 {'번호': '1-1-3', '이름': '숲길', '부서': '새부', '범위': ''}],
         '고침': [{'작업': '옮기기', '위치': '0/5', '뒤에': '0/10'}, {'사업': '1-1-3', '작업': '새 사업', '위치': '새부', '본문': [['0/3', '1-1-3 | 숲길 | 담당']]}]}
    book, _ = run(src, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    assert names.count('본다.') == names.count('적는다.') == names.count('1-1-1별빛 관찰담당') == 1 and names.index('물부') < names.index('본다.') < names.index('새부')


@pytest.mark.parametrize('joined', [True, False])
@pytest.mark.parametrize('how', ['지우기', '옮기기', '재분배'])
def test_programs_and_group_titles_keep_their_page_starts(tmp_path, joined, how):
    """묶음 제목은 한 쪽에 혼자 남지 않고, 옮긴 사업은 옮긴 곳에서도 새 쪽에서 시작한다."""
    def head(dept, code, name):
        a, b = ['3-1', '자치', dept], [code, name, '담당']
        return [p(raw=tbl([a], 3)+tbl([b], 1))] if joined else [table([a], 3), table([b], 1)]

    path = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), *head('하늘부', '3-1-1', '토론'), p('토론한다.'), table([['3-1-2', '선거', '담당']], 1), p('뽑는다.'),
                                     box('숲부'), *head('숲부', '3-1-3', '축제'), p('논다.'), p('부록', 2)]])
    names = [text(q) for q in Book(path).tops(0)]
    put_on_pages(path, {i for i, s in enumerate(names) if i == 0 or s == '부록' or s.startswith(('3-1-2', '3-1자치'))})
    at = {code: next(i for i, s in enumerate(names) if code in s) for code in ('3-1-1', '3-1-2', '3-1-3')}
    up = 0 if joined else 1
    t = {'부서': [{'이름': '하늘부', '범위': f"0/1-0/{at['3-1-2']+1}"}, {'이름': '숲부', '범위': f"0/{at['3-1-2']+2}-0/{at['3-1-3']+1}"}], '고침': [],
         '사업': [{'번호': c, '이름': n, '부서': dept, '범위': f'0/{at[c]}-0/{at[c]+1}', '제목묶음': f'0/{at[g]-up}', '새부서': ''}
                 for c, n, dept, g in (('3-1-1', '토론', '하늘부', '3-1-1'), ('3-1-2', '선거', '하늘부', '3-1-1'), ('3-1-3', '축제', '숲부', '3-1-3'))]}
    where = f"0/{at['3-1-1']}-0/{at['3-1-1']+1}"
    if how == '재분배':
        t['사업'][0]['새부서'] = '숲부'
    else:
        t['고침'] = [{'작업': how, '위치': where, '뒤에': f"0/{at['3-1-3']+1}"}]
    book, _ = run(path, tmp_path, t)
    starts = {text(q): q.get('pageBreak') for q in book.tops(0)}
    assert starts['3-1자치하늘부'] == '1' and starts['3-1-2선거담당'] == '0' and starts['부록'] == '1'
    assert starts.get('3-1-1토론담당') == (None if how == '지우기' else '1')


def paged(tmp_path, *more):
    """부서마다 '묶음 제목 + 사업'이 한 쪽을 이루는 계획서. 하늘부는 3-1 묶음과 4-1 묶음, 숲부는 3-1 묶음."""
    path = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), p('부서 방침'), table([['3-1', '자치', '하늘부']], 3), table([['3-1-1', '토론', '담당']], 1), p('토론한다.'),
                                     table([['4-1', '안전', '하늘부']], 3), table([['4-1-1', '대피', '담당']], 1), p('대피한다.'),
                                     box('숲부'), p('부서 방침'), table([['3-1', '자치', '숲부']], 3), table([['3-1-2', '축제', '담당']], 1), p('논다.'), p('부록', 2)]])
    put_on_pages(path, {0, 1, 3, 6, 9, 11, 14})
    row = [('3-1-1', '토론', '하늘부', 4), ('4-1-1', '대피', '하늘부', 7), ('3-1-2', '축제', '숲부', 12)]
    return path, {'부서': [{'이름': '하늘부', '범위': '0/1-0/8'}, {'이름': '숲부', '범위': '0/9-0/13'}], '고침': list(more),
                  '사업': [{'번호': c, '이름': n, '부서': dept, '범위': f'0/{i}-0/{i+1}', '제목묶음': f'0/{i-1}', '새부서': ''} for c, n, dept, i in row]}


def test_group_title_without_programs_is_removed(tmp_path):
    path, t = paged(tmp_path, {'작업': '지우기', '위치': '0/4-0/5'})
    book, _ = run(path, tmp_path, t)
    assert '3-1자치하늘부' not in [text(q) for q in book.tops(0)]
    path, t = paged(tmp_path, {'작업': '지우기', '위치': '0/4-0/5'}, {'작업': '넣기', '위치': '0/3', '바꿀': '올해는 쉰다.'})
    book, _ = run(path, tmp_path, t, '둘째.hwpx')
    names = [text(q) for q in book.tops(0)]
    assert names[names.index('3-1자치하늘부')+1] == '올해는 쉰다.'           # 다른 글을 넣어 두었으면 남긴다


def test_new_program_starts_on_its_own_page(tmp_path):
    path, t = paged(tmp_path, {'사업': '3-1-9', '작업': '새 사업', '위치': '숲부', '본문': [['0/4', '3-1-9 | 회의 | 담당'], ['0/5', '모인다.']]})
    t['사업'].append({'번호': '3-1-9', '이름': '회의', '부서': '숲부', '범위': ''})
    book, _ = run(path, tmp_path, t)
    seen = {text(q): q.get('pageBreak') for q in book.tops(0)}
    assert seen['3-1-9회의담당'] == '1' and seen['3-1-2축제담당'] == '0' and seen['부록'] == '1'


def test_new_group_can_start_below_a_merged_cell(tmp_path):
    """총괄표처럼 과제 칸이 여러 줄에 걸친 표. 걸친 칸이 끝나는 줄 아래에는 새 묶음을 시작할 수 있다."""
    grid = tbl([['과제', '사업', '부서'], ['1-1 배움', '별빛 관찰', '하늘부'], [None, '구름 기록', '하늘부'], ['1-2 돌봄', '숲길 걷기', '숲부']], spans={(1, 0): 2})
    path = write(tmp_path/'글.hwpx', [[first('앞'), p(raw=grid), p('끝')]])

    def insert(at, value, name):
        book, _ = run(path, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '행 넣기', '위치': f'0/1#0:{at}', '바꿀': value}]}, name)
        t = outer_tables(book.tops(0)[1])[0]
        return {k: (cell_text(tc), tc.find(P+'cellSpan').get('rowSpan')) for k, tc in cells_of(t).items()}

    joined = insert(2, '바람 재기 | 하늘부', 'ㄱ.hwpx')
    assert joined[1, 0] == ('1-1 배움', '3') and joined[3, 1] == ('바람 재기', '1') and (3, 0) not in joined
    apart = insert(2, '1-3 안전 | 대피 | 물부', 'ㄴ.hwpx')
    assert apart[1, 0] == ('1-1 배움', '2') and apart[3, 0] == ('1-3 안전', '1') and apart[3, 2][0] == '물부' and apart[4, 0][0] == '1-2 돌봄'
    with pytest.raises(Problem, match='반영하지 못해'):          # 걸친 칸 가운데에서는 새 묶음을 시작할 수 없다
        insert(1, '1-3 안전 | 대피 | 물부', 'ㄷ.hwpx')


@pytest.mark.parametrize('a, b, same', [
    ('4-1-4건강하고평화로운학교만들기학생건강관리지원', '4-1-4건강하고평화로운학교조성학생건강관리지원', True), ('1-1독서교육운영', '1-1영어교육운영', False),
    ('1-1탐구하는학교', '1-2탐구하는학교', False), ('자치활동', '자치활동', True), ('자치활동하기', '자치활동함', False)])
def test_same_task_group_with_slightly_different_names(a, b, same):
    assert apply.same_group(a, b) == same


def test_invisible_characters_do_not_hide_a_quote():
    page = squeeze('1\x07학생맞춤통합지원\n\u200b협의체를 운영한다. ①\x07디지털 성범죄')[0]
    assert squeeze('학생맞춤통합지원 협의체를 운영한다.')[0] in page and squeeze('① 디지털 성범죄')[0] in page
    where = squeeze('가\x07 나')[1]
    assert where == [0, 3]


def test_rows_added_below_a_repeating_header_do_not_repeat(tmp_path):
    path = write(tmp_path/'글.hwpx', [[first('앞'), table([['때', '일'], ['봄', '심기']]), p('끝')]])
    book = Book(path)
    for tc in outer_tables(book.tops(0)[1])[0].findall(P+'tr')[0].findall(P+'tc'):
        tc.set('header', '1')                   # 쪽이 바뀔 때마다 되풀이되는 제목 행
    path.unlink()
    book.save(path)
    t = {'부서': [], '사업': [{'번호': '1', '이름': '새것', '부서': '하늘부', '범위': ''}],
         '고침': [{'작업': '행 넣기', '위치': '0/1#0:0', '바꿀': '겨울 | 쉬기'},
                {'사업': '1', '작업': '새 사업', '위치': '0/2', '본문': [['0/1', [['달', '일'], ['3월', '씨앗'], ['4월', '물']]]]}]}
    out, _ = run(path, tmp_path, t)
    tables = [[[tc.get('header') for tc in tr.findall(P+'tc')] for tr in t_.findall(P+'tr')] for q in out.tops(0) for t_ in outer_tables(q)]
    assert [[set(row) for row in rows] for rows in tables] == [[{'1'}, {'0'}, {None}], [{'1'}, {'0'}, {'0'}]]
def program(code, name, dept, where, new='', **more):
    return {'번호': code, '이름': name, '부서': dept, '범위': where, '새부서': new, **more}


def title(code, name):
    return table([[code, name, '담당']], 1)


def group(code, name, dept):
    return table([[code, name, dept]], 3)


def lands(path, tmp_path, t, *words, name='결과'):
    """반영하고 부서별로 나눈 뒤, 낱말마다 (전체 문서에 나온 수, 실린 부서 파일들)."""
    def whole(book):
        return ' '.join(text(q) for s in sorted(book.sections) for q in book.tops(s))

    book, _ = run(path, tmp_path, t, name+'.hwpx')
    split.main([str(tmp_path/(name+'.hwpx')), str(tmp_path/(name+' 부서'))])
    files = {f.stem: whole(Book(f)) for f in (tmp_path/(name+' 부서')).glob('*/*.hwpx') if f.stem != split.REST}
    return {w: (whole(book).count(w), sorted(d for d, s in files.items() for _ in range(s.count(w)))) for w in words}


@pytest.mark.parametrize('pages', [{0, 1, 8, 11, 17}, {0, 1, 8, 11, 13, 17}])
def test_program_follows_one_whose_padding_was_tidied(tmp_path, pages):
    """먼저 옮긴 사업의 끝 빈 줄이 다음 사업을 놓을 때 정리되면, 그 빈 줄 뒤에 붙인 셋째 사업이 글째 사라졌다."""
    body = [first('앞'), box('하늘부'), group('1-1', '탐구', '하늘부'), title('1-1-1', '별빛 관찰'), p('별을 본다.'), p(''), title('1-1-4', '해 그리기'), p('해를 그린다.'),
            group('2-1', '걷기', '하늘부'), title('2-1-1', '숲길 걷기'), p('숲길을 걷는다.'), box('숲부'), group('1-1', '탐구', '숲부'), title('1-1-2', '구름 기록'),
            p('구름을 적는다.'), title('1-1-3', '바람 세기'), p('바람을 잰다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    put_on_pages(src, pages)
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/10'}, {'이름': '숲부', '범위': '0/11-0/16'}, {'이름': '돌봄부', '표지': '0/1', '뒤에': '숲부'}], '고침': [],
         '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/3-0/5', '돌봄부', 제목묶음='0/2'), program('1-1-4', '해 그리기', '하늘부', '0/6-0/7', 제목묶음='0/2'),
                 program('2-1-1', '숲길 걷기', '하늘부', '0/9-0/10', '돌봄부', 제목묶음='0/8'), program('1-1-2', '구름 기록', '숲부', '0/13-0/14', '돌봄부', 제목묶음='0/12'),
                 program('1-1-3', '바람 세기', '숲부', '0/15-0/16', 제목묶음='0/12')]}
    moved = ('별빛 관찰', '별을 본다.', '숲길 걷기', '숲길을 걷는다.', '구름 기록', '구름을 적는다.')
    assert lands(src, tmp_path, t, *moved) == {w: (1, ['돌봄부']) for w in moved}


def test_nothing_is_saved_when_a_sentence_goes_missing(school, tmp_path, monkeypatch):
    """도구가 글을 흘리면 '반영'했다고 하지 말고, 어느 글인지 알리고 멈춘다."""
    def careless(ed):
        ed.tops[0][12].getparent().remove(ed.tops[0][12])
    monkeypatch.setattr(apply.Editor, 'settle', careless)
    t, _ = skeleton(school)
    with pytest.raises(Problem, match='빠져 멈췄습니다(.|\n)*숲길을 걷는다'):
        run(school, tmp_path, t)
    assert not (tmp_path/'결과.hwpx').exists()
    t['고침'] = [{'작업': '지우기', '위치': '0/12'}]            # 지우라고 한 글은 세지 않는다
    monkeypatch.undo()
    run(school, tmp_path, t)


def new_program(where, shape, code='9', name='달빛 산책', text_='0/2'):
    return {'사업': code, '작업': '새 사업', '위치': where, '본문': [[shape, f'{code} | {name} | 담당'], [text_, f'{name} 하며 걷는다.']]}


@pytest.mark.parametrize('fixes, pages, dept', [
    ([new_program('0/4', '0/7')], {0, 1, 5}, '하늘부'),                                  # 앞 사업의 끝이 쪽을 채우던 빈 줄이라 정리된다
    ([new_program('0/4', '0/1')], {0, 1, 5}, '하늘부'),
    ([{'작업': '지우기', '위치': '0/1-0/4'}, new_program('0/4', '0/7')], None, '하늘부'),        # 옛 사업을 지운 자리
    ([new_program('0/2', '0/7')], None, '하늘부'), ([new_program('0/2', '0/7')], None, '숲부')])     # 뒤에 앞 사업의 빈 줄이 남는다
def test_new_program_lands_once_without_covers(tmp_path, fixes, pages, dept):
    src = write(tmp_path/'글.hwpx', [[first('앞'), title('1', '별빛 관찰'), p('별을 본다.'), p(''), p(''), title('2', '구름 기록'), p('구름을 적는다.'),
                                    title('3', '숲길 걷기'), p('걷는다.'), p('부록', 2)]])
    if pages:
        put_on_pages(src, pages)
    t = {'부서': [], '고침': fixes, '사업': [program('1', '별빛 관찰', '하늘부', '0/1-0/4'), program('2', '구름 기록', '숲부', '0/5-0/6'),
                                         program('3', '숲길 걷기', '숲부', '0/7-0/8'), program('9', '달빛 산책', dept, '')]}
    assert lands(src, tmp_path, t, '9달빛 산책', '달빛 산책 하며') == {w: (1, [dept]) for w in ('9달빛 산책', '달빛 산책 하며')}
    record = json.loads((tmp_path/'결과.기록.json').read_text(encoding='utf-8'))
    taken = [(s, i) for x in record['사업'] for s, lo, hi in spans(x['범위']) for i in range(lo, hi)]
    assert len(taken) == len(set(taken))                    # 사업의 범위가 겹치지 않는다


def test_new_programs_stay_where_they_were_put(tmp_path):
    """부서 표지가 있는 계획서. 앞 사업의 끝 빈 줄이 정리되거나 앞 사업이 떠나도, 새 사업은 제 묶음 아래에 적은 차례대로 있다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), group('1-1', '탐구', '하늘부'), title('1-1-1', '별빛 관찰'), p('별을 본다.'), p(''), p(''),
                                    group('2-1', '걷기', '하늘부'), title('2-1-1', '숲길 걷기'), p('걷는다.'), box('숲부'), title('3', '나무 돌보기'), p('물을 준다.'), p('부록', 2)]])
    put_on_pages(src, {0, 1, 7, 10, 13})
    def plan(*moved):
        return {'부서': [{'이름': '하늘부', '범위': '0/1-0/9'}, {'이름': '숲부', '범위': '0/10-0/12'}],
                '고침': [new_program('0/6', '0/8', '1-1-2', '달빛 산책', '0/4'), new_program('0/6', '0/8', '1-1-3', '해 그리기', '0/4')],
                '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/3-0/6', *moved, 제목묶음='0/2'), program('2-1-1', '숲길 걷기', '하늘부', '0/8-0/9', 제목묶음='0/7'),
                       program('3', '나무 돌보기', '숲부', '0/11-0/12'), program('1-1-2', '달빛 산책', '하늘부', ''), program('1-1-3', '해 그리기', '하늘부', '')]}

    new = ['1-1-2달빛 산책담당', '달빛 산책 하며 걷는다.', '1-1-3해 그리기담당', '해 그리기 하며 걷는다.', '2-1걷기하늘부']
    stay = [text(q) for q in run(src, tmp_path, plan())[0].tops(0)]
    assert stay[2:10] == ['1-1탐구하늘부', '1-1-1별빛 관찰담당', '별을 본다.', *new]
    book, record = run(src, tmp_path, plan('숲부'), '앞 사업은 숲부로.hwpx')
    assert [text(q) for q in book.tops(0)][2:8] == ['1-1탐구하늘부', *new]
    t = plan('숲부')
    t['사업'][3]['부서'] = t['사업'][4]['부서'] = '숲부'         # 제 부서로 옮겨 간 앞 사업은 따라간다
    names = [text(q) for q in run(src, tmp_path, t, '함께 숲부로.hwpx')[0].tops(0)]
    assert names[names.index('1-1-1별빛 관찰담당'):] == ['1-1-1별빛 관찰담당', '별을 본다.', *new[:4], '부록']


def test_new_program_in_a_department_split_by_a_wide_page(tmp_path):
    """가로 쪽 때문에 구역이 셋으로 나뉜 부서에서도 적은 문단 바로 다음에 들어간다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), group('1-1', '탐구', '하늘부'), title('1-1-1', '별빛 관찰'), p('별을 본다.'), group('2-1', '걷기', '하늘부'),
                                     title('2-1-1', '숲길 걷기'), p('걷는다.')], [first('가로로 넓은 표')], [first('이어지는 글'), p('부록', 2)]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/7,1/0-1/0,2/0-2/0'}], '고침': [new_program('0/4', '0/3', '1-1-2', text_='0/4')],
         '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', 제목묶음='0/2'),
                program('2-1-1', '숲길 걷기', '하늘부', '0/6-0/7,1/0-1/0,2/0-2/0', 제목묶음='0/5'), program('1-1-2', '달빛 산책', '하늘부', '')]}
    _, record = run(src, tmp_path, t)
    assert {x['번호']: x['범위'] for x in record['사업']} == {'1-1-1': '0/3-0/4', '2-1-1': '0/8-0/9,1/0-1/0,2/0-2/0', '1-1-2': '0/5-0/6'}


def test_new_program_before_a_page_inside_a_program(tmp_path):
    """사업 안에서 새 쪽을 시작하는 문단 앞의 빈 줄을 정리해도 새 사업의 자리는 남는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), title('1', '별빛 관찰'), p('별을 본다.'), p(''), p('둘째 쪽').replace('pageBreak="0"', 'pageBreak="1"'), p('끝')]])
    put_on_pages(src, {0, 1, 4})
    t = {'부서': [], '고침': [new_program('0/3', '0/1')], '사업': [program('1', '별빛 관찰', '하늘부', '0/1-0/4'), program('9', '달빛 산책', '하늘부', '')]}
    book, record = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)] == ['앞', '1별빛 관찰담당', '별을 본다.', '9달빛 산책담당', '달빛 산책 하며 걷는다.', '둘째 쪽', '끝']
    assert [x['범위'] for x in record['사업']] == ['0/1-0/2,0/5-0/5', '0/3-0/4']


def swap(where, *lines):
    """여러 줄로 갈아 끼울 때의 적기. '바꿀'에는 줄바꿈을 쓸 수 없다."""
    return [{'작업': '지우기', '위치': where}, {'작업': '넣기', '위치': where, '바꿀': '\n'.join(lines)}]


@pytest.mark.parametrize('new', ['', '숲부'])
def test_text_put_in_place_of_the_last_line_stays_with_its_program(tmp_path, new):
    """사업의 끝 문단을 지우고 그 자리에 넣은 글은 그 사업의 글이다. 사업이 옮겨 가면 함께 가고, 그 부서 파일에 실린다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('별을 본다.'), title('2', '구름 기록'), p('구름을 연 2회 적는다.'),
                                    box('숲부'), title('3', '나무 돌보기'), p('물을 준다.'), p('부록', 2)]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/5'}, {'이름': '숲부', '범위': '0/6-0/8'}], '고침': swap('0/5', '구름을 달마다 살핀다.', '모양을 적는다.')+swap('0/8', '비 오는 날은 쉰다.'),
         '사업': [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '구름 기록', '하늘부', '0/4-0/5', new), program('3', '나무 돌보기', '숲부', '0/7-0/8')]}
    book, record = run(src, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    at = names.index('2구름 기록담당')
    assert names[at:at+3] == ['2구름 기록담당', '구름을 달마다 살핀다.', '모양을 적는다.'] and names[names.index('3나무 돌보기담당')+1] == '비 오는 날은 쉰다.'
    assert next(x['범위'] for x in record['사업'] if x['번호'] == '2') == f'0/{at}-0/{at+2}' and names[1:4] == ['하늘부', '1별빛 관찰담당', '별을 본다.']
    assert lands(src, tmp_path, t, '달마다', name='나눔') == {'달마다': (1, [new or '하늘부'])}
    t['부서'] = []                                      # 부서 표지가 없는 계획서는 사업의 범위로만 나눈다
    assert lands(src, tmp_path, t, '달마다', '비 오는 날', name='표지 없음') == {'달마다': (1, [new or '하늘부']), '비 오는 날': (1, ['숲부'])}


def test_text_added_to_a_moved_paragraph_travels_with_it(school, tmp_path):
    """먼저 옮긴 문단 뒤에 또 옮겨 붙인 글도, 그 사업이 부서를 옮기면 함께 간다."""
    t, _ = skeleton(school)
    t['사업'][3]['새부서'] = '하늘부'
    t['고침'] = [{'작업': '옮기기', '위치': '0/5', '뒤에': '0/16'}, {'작업': '옮기기', '위치': '0/6', '뒤에': '0/5'}, {'작업': '넣기', '위치': '0/6', '바꿀': '함께 간다.'}]
    book, record = run(school, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    at = names.index('1-1-2-1나무 이름표담당')
    assert names[at:at+6] == ['1-1-2-1나무 이름표담당', '나무에 이름표를 단다.', '밤하늘을 관찰한다.', '연 2회 운영한다.', '함께 간다.', '숲부']
    assert record['사업'][3]['범위'] == f'0/{at}-0/{at+4}' and record['사업'][0]['범위'] == '0/4-0/4'


@pytest.mark.parametrize('work', ['옮기기', '베끼기'])
def test_text_brought_into_a_department_is_in_its_file(tmp_path, work):
    """앞장의 특색사업이나 부록의 글을 부서 계획에 넣으면 그 부서 파일에도 실리고, 부서 사이의 장 표지에 붙인 글은 실리지 않는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('달마다 저녁에 책을 읽는다.'), box('하늘부'), title('1', '별빛 관찰'), p('별을 본다.'), p('둘째 마당', 3),
                                    box('숲부'), title('2', '숲길 걷기'), p('숲길을 걷는다.'), p('부록', 2), p('도서관 이용 규정')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/4'}, {'이름': '숲부', '범위': '0/6-0/8'}],
         '사업': [program('1', '별빛 관찰', '하늘부', '0/3-0/4'), program('2', '숲길 걷기', '숲부', '0/7-0/8')],
         '고침': [{'작업': work, '위치': '0/1', '뒤에': '0/4'}, {'작업': work, '위치': '0/10', '뒤에': '0/8'}, {'작업': '넣기', '위치': '0/5', '바꿀': '마당을 여는 글'}]}
    n = 1 if work == '옮기기' else 2
    assert lands(src, tmp_path, t, '달마다 저녁에', '도서관 이용', '둘째 마당', '마당을 여는 글', '별을 본다.') == {
        '달마다 저녁에': (n, ['하늘부']), '도서관 이용': (n, ['숲부']), '둘째 마당': (1, []), '마당을 여는 글': (1, []), '별을 본다.': (1, ['하늘부'])}


def test_new_department_takes_the_group_title_along(tmp_path):
    """새 부서로 사업이 모두 가면 묶음 제목이 새 표지 앞에 혼자 남지 않고, 새 표지도 한 쪽에 혼자 있지 않는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), group('1-1', '탐구', '하늘부'), title('1-1-1', '별빛 관찰'), p('별을 본다.'),
                                    box('숲부'), group('2-1', '걷기', '숲부'), title('2-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]])
    put_on_pages(src, {0, 1, 5, 9})
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/4'}, {'이름': '숲부', '범위': '0/5-0/8'}, {'이름': '돌봄부', '표지': '0/5', '뒤에': '하늘부'}], '고침': [],
         '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/3-0/4', '돌봄부', 제목묶음='0/2'), program('2-1-1', '숲길 걷기', '숲부', '0/7-0/8', 제목묶음='0/6')]}
    book, _ = run(src, tmp_path, t)
    assert [(text(q), q.get('pageBreak')) for q in book.tops(0)][1:6] == [
        ('하늘부', '1'), ('돌봄부', '1'), ('1-1탐구돌봄부', '0'), ('1-1-1별빛 관찰담당', '0'), ('별을 본다.', '0')]


def test_page_settings_stay_in_the_first_paragraph(tmp_path):
    """새 구역 첫머리의 사업이 나가고 다른 사업이 그 앞에 들어와도, 용지 설정은 구역의 첫 문단에 있다."""
    wide = p(extra=f'<hp:run charPrIDRef="0">{SEC}{COL}</hp:run>', raw=tbl([['2', '구름 기록', '담당']], 1))
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.')], [wide, box('숲부'), title('3', '숲길 걷기'), p('걷는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/3,1/0-1/0'}, {'이름': '숲부', '범위': '1/1-1/3'}], '고침': [],
         '사업': [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '구름 기록', '하늘부', '1/0-1/0', '숲부'), program('3', '숲길 걷기', '숲부', '1/2-1/3', '하늘부')]}
    book, record = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(1)] == ['3숲길 걷기담당', '걷는다.', '숲부', '2구름 기록담당']
    assert settings(book, 0) and settings(book, 1) and book.tops(1)[2].get('pageBreak') == '1'
    assert {x['번호']: x['부서'] for x in record['사업']} == {'1': '하늘부', '2': '숲부', '3': '하늘부'}


def test_new_program_can_borrow_a_shape_that_goes_away(tmp_path):
    """본보기로 고른 문단을 같은 때에 지우거나 고쳐도, 새 사업은 고치기 전 문서의 모양을 따른다."""
    both = p(raw=tbl([['1-1', '탐구', '하늘부']], 3)+tbl([['1-1-1', '별빛 관찰', '담당']], 1))
    src = write(tmp_path/'글.hwpx', [[first('앞'), both, table([['때', '곳'], ['봄', '숲']]), title('1-1-2', '구름 기록'), p('적는다.')]])
    t = {'부서': [], '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/1-0/2', 제목묶음='0/1'), program('1-1-2', '구름 기록', '하늘부', '0/3-0/4', 제목묶음='0/1'),
                          program('9', '달빛 산책', '하늘부', '')],
         '고침': [{'작업': '행 넣기', '위치': '0/2#0:1', '바꿀': '가을 | 들'}, {'작업': '지우기', '위치': '0/1-0/2'},
                {'사업': '9', '작업': '새 사업', '위치': '0/4', '본문': [['0/1', '2-1 | 걷기 | 하늘부 | 9 | 달빛 산책 | 담당'], ['0/2', [['때', '곳'], ['밤', '들']]]]}]}
    book, _ = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)] == ['앞', '1-1탐구하늘부', '1-1-2구름 기록담당', '적는다.', '2-1걷기하늘부9달빛 산책담당', '때곳밤들']


def rename(old, new, where='전체', **more):
    return {'작업': '모두 바꾸기', '위치': where, '지금': old, '바꿀': new, **more}


def renaming(tmp_path, to, *fixes):
    """생활부의 '구름 기록'을 to로 보내는 계획서. 돌봄부는 생활부의 표지를 베껴 연구부 뒤에 세운다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('생활부'), group('1-1', '탐구', '생활부'), title('1-1-1', '별빛 관찰'), p('별을 본다.'), title('1-1-2', '구름 기록'),
                                    p('구름을 적는다.'), box('연구부'), group('3-1', '돌봄', '연구부'), title('3-1-1', '나무 돌보기'), p('물을 준다.'), p('부록', 2)]])
    return src, {'부서': [{'이름': '생활부', '범위': '0/1-0/6'}, {'이름': '연구부', '범위': '0/7-0/10'}, {'이름': '돌봄부', '표지': '0/1', '뒤에': '연구부'}], '고침': list(fixes),
                 '사업': [program('1-1-1', '별빛 관찰', '생활부', '0/3-0/4', 제목묶음='0/2'), program('1-1-2', '구름 기록', '생활부', '0/5-0/6', to, 제목묶음='0/2'),
                        program('3-1-1', '나무 돌보기', '연구부', '0/9-0/10', 제목묶음='0/8')]}


def test_new_program_brings_its_new_department(tmp_path):
    """새 부서에 넣을 새 사업의 위치를 부서 이름이 아니라 문단 주소로 적어도, 그 부서가 생기고 그 부서 파일에 실린다."""
    src, t = renaming(tmp_path, '', new_program('0/10', '0/9', '9', '저녁 돌봄', '0/10'))
    t['사업'].append(program('9', '저녁 돌봄', '돌봄부', ''))
    assert lands(src, tmp_path, t, '저녁 돌봄 하며', '물을 준다.') == {'저녁 돌봄 하며': (1, ['돌봄부']), '물을 준다.': (1, ['연구부'])}


@pytest.mark.parametrize('to, now, cover, heading', [
    ('연구부', '인성상담부', '교육연구부', '1-1탐구교육연구부'), ('돌봄부', '인성상담부', '돌봄부', '1-1탐구돌봄부'), ('돌봄부', '학교생활부', '돌봄부', '1-1탐구돌봄부')])
def test_departments_renamed_while_programs_move(tmp_path, to, now, cover, heading):
    """'모두 바꾸기'로 부서 이름을 바꾸면서 사업을 옮기거나 그 표지로 새 부서를 세워도, 표지와 묶음 제목에 맞는 이름이 적힌다."""
    src, t = renaming(tmp_path, to, rename('생활부', now), rename('연구부', '교육연구부'))
    book, record = run(src, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    assert names[names.index('1-1-2구름 기록담당')-1] == heading and names.count(cover) == 1 and names[1:3] == [now, '1-1탐구'+now]
    assert {x['번호']: x['부서'] for x in record['사업']}['1-1-2'] == to


def test_label_shows_the_department_by_its_new_name(tmp_path):
    """부서 표지가 없는 계획서. 이름을 바꾼 부서로 보내면 제목에 새 이름이 적힌다."""
    t = {'부서': [], '사업': [program('1', '별빛 관찰', '하늘부', '0/1-0/2', '숲부'), program('2', '숲길 걷기', '숲부', '2/1-2/2')], '고침': [rename('하늘부', '푸른하늘부'), rename('숲부', '초록숲부')]}
    book, _ = run(labelled(tmp_path), tmp_path, t)
    assert text(book.tops(0)[1]) == '별빛 관찰 초록숲부(김담당)' and text(book.tops(2)[1]) == '숲길 걷기 초록숲부(이담당)'


@pytest.mark.parametrize('old, new, before, after, left', [
    ('생활부', '생활안전부', '생활부가 맡는다. 학교생활 부적응 학생을 돕는다.', '생활안전부가 맡는다. 학교생활 부적응 학생을 돕는다.', '학교생활 부적응 학생을'),
    ('과학부', '과학정보부', '과학 부에서는 과학 부ㆍ체육부와 과학 부스를 연다.', '과학정보부에서는 과학정보부ㆍ체육부와 과학 부스를 연다.', '과학 부스를 연다.'),
    ('1-1-1', '1-1-2', '과제 1-1-1에 잇는 1-1-1-3, 2-1-1-1, 1-1-10', '과제 1-1-2에 잇는 1-1-1-3, 2-1-1-1, 1-1-10', None),
    ('1-1-1', '1-1-2', '1-1-1-가 활동은 과제 1-1-1에 잇는다.', '1-1-1-가 활동은 과제 1-1-2에 잇는다.', '1-1-1-가 활동은'),
    ('기초학력', '기초학력 보장', '기초 학력 진단과 기초학력보장 주간', '기초학력 보장 진단과 기초학력보장 주간', None),
    ('늘봄 교실', '방과후 나누기', '늘봄 교실을 연다. 늘봄교실은 무료다.', '방과후 나누기를 연다. 방과후 나누기는 무료다.', None),
    ('늘봄 교실', '늘봄교실', '늘봄 교실과 늘봄교실', '늘봄교실과 늘봄교실', None)])           # 띄어쓰기만 고치는 것
def test_replace_everywhere_knows_the_name(tmp_path, capsys, old, new, before, after, left):
    """세 글자 안팎의 이름은 띄어쓰기를 무시하면 다른 말 속에서도 나온다. 그 이름인 곳은 빠짐없이 바꾸고, 알 수 없는 곳은 두고 알린다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p(before)]])
    book, record = run(src, tmp_path, only([rename(old, new)]))
    said = capsys.readouterr().out
    assert text(book.tops(0)[1]) == after and ('바꾸지 않은 1곳' in said) == ('남긴곳' in record['고침'][0]) == bool(left)
    assert not left or record['고침'][0]['남긴곳'][0].startswith('[0/1] ') and left in record['고침'][0]['남긴곳'][0] and left in said


def test_replace_everywhere_with_only_lookalikes_stops(tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('학교생활 부적응 학생을 돕는다.')]])
    with pytest.raises(Problem, match='만들지 않았'):
        run(src, tmp_path, only([rename('생활부', '생활안전부')]))
    assert '그 범위에 없습니다' in (said := capsys.readouterr().out) and '[0/1] 학교생활 부적응' in said


def test_replace_everywhere_sees_special_blanks_and_broken_lines(tmp_path):
    """묶음 빈칸은 풀어서 바꾸고, 줄바꿈이나 문단으로 나뉜 이름은 알린다. 그 이름이 없는 문단은 건드리지 않는다."""
    cell = p('기초학력')+p('보장')
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('기초학력<hp:nbSpace/>보장 주간'), p('다른<hp:nbSpace/>말'), table([['기초학력<hp:lineBreak/>보장', '기초학력'], ['보장', cell]])]])
    book, record = run(src, tmp_path, only([rename('기초학력 보장', '배움 성장')]))
    assert text(book.tops(0)[1]) == '배움 성장 주간' and len(list(book.sections[0].iter(P+'nbSpace'))) == 1
    assert record['고침'][0]['곳'] == ['0/1'] and record['고침'][0]['남긴곳'] == ['[0/3#0:0,0] 기초학력↵보장', '[0/3#0:1,1] 기초학력↵보장']


@pytest.mark.parametrize('where, skip, changed', [
    ('0/1#0:1', '', [(1, 1)]), ('0/1#0:2,0', '', [(2, 0)]), ('0/1#0:1,1,0/1#0:2,0', '', [(1, 1), (2, 0)]), ('0/1', '0/1#0:2', [(1, 1)]), ('전체', '0/1#0:1,1,0/2', [(2, 0), (2, 1)])])
def test_replace_everywhere_stays_in_the_given_row(tmp_path, where, skip, changed):
    """위치나 '빼고'가 행이나 칸이면 그 안만 본다. 표의 다른 행에는 연혁처럼 옛 이름을 둘 곳이 있다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['구분', '내용'], ['봄', '숲길 걷기'], ['숲길 걷기', '2024 숲길 걷기 시작']]), p('숲길 걷기')]])
    book, _ = run(src, tmp_path, only([rename('숲길 걷기', '숲길 산책', where, 빼고=skip)]))
    grid = cells_of(outer_tables(book.tops(0)[1])[0])
    assert [k for k, tc in sorted(grid.items()) if '산책' in cell_text(tc)] == changed and text(book.tops(0)[2]) == '숲길 걷기'


def test_plain_follows_the_words_around(tmp_path):
    """본문과 크기와 글꼴이 같은 흰 글(짙은 칸)과 빨간 글(강조)이 있어도, 고친 글은 제자리의 색으로 돌아온다."""
    dark = table([['운영 횟수', '때', '곳']], 4).replace('hasMargin="0" borderFillIDRef="1"', 'hasMargin="0" borderFillIDRef="2"')
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('연 2회 운영한다.'), p('꼭 연 2회 한다.', char=5), dark, table([['봄', '4월', '숲']]), p('별을 본다.'), p('끝')]])
    book = Book(src)
    for colour in ('#FFFFFF', '#FF0000'):
        Colors(book.head, colour).marked('0')               # 글자 모양 4와 5: 본문(0)과 색만 다르다
    src.unlink()
    book.save(src)
    run(src, tmp_path, only([{'작업': '바꾸기', '위치': '0/1', '지금': '연 2회', '바꿀': '연 3회'}, {'작업': '바꾸기', '위치': '0/2', '지금': '연 2회', '바꿀': '연 3회'},
                             {'작업': '바꾸기', '위치': '0/3#0:0,0', '지금': '횟수', '바꿀': '시기'}, {'작업': '칸', '위치': '0/3#0:0,1', '바꿀': '달'},
                             {'작업': '칸', '위치': '0/4#0:0,1', '바꿀': '5월'}, {'작업': '넣기', '위치': '0/5', '바꿀': '달을 본다.'},
                             {'작업': '새 사업', '위치': '0/5', '본문': [['0/3', '걷는 횟수 | 날 | 길'], ['0/1', '함께 걷는다.']]}]))
    apply.main([str(tmp_path/'결과.hwpx'), '--plain', str(tmp_path/'완성.hwpx')])
    out = Book(tmp_path/'완성.hwpx')
    ink = {c.get('id'): c.get('textColor') for c in out.head.iter(H+'charPr')}
    seen = [(text(q), {ink[r.get('charPrIDRef')] for r in q.iter(P+'run') if r.find(P+'t') is not None}) for q in out.tops(0)[1:9]]
    assert seen == [('연 3회 운영한다.', {'#000000'}), ('꼭 연 3회 한다.', {'#FF0000'}), ('운영 시기달곳', {'#FFFFFF'}), ('봄5월숲', {'#000000'}), ('별을 본다.', {'#000000'}),
                    ('달을 본다.', {'#000000'}), ('걷는 횟수날길', {'#FFFFFF'}), ('함께 걷는다.', {'#000000'})]
    assert not {'#FF0001', '#0000FE'} & set(ink.values()) and list(ink) == [str(n) for n in range(len(ink))]


def ask(where, words):
    return {'작업': '메모', '위치': where, '지금': words, '바꿀': '확인해 주세요.'}


def change(where, old, new):
    return {'작업': '바꾸기', '위치': where, '지금': old, '바꿀': new}


def noted(book):
    """메모가 감싼 글."""
    out = []
    for f in (f for root in book.sections.values() for f in root.iter(P+'fieldBegin') if f.get('type') == 'MEMO'):
        inside, words = False, ''
        for n in (n for r in next(f.iterancestors(P+'p')).findall(P+'run') for n in r):
            inside = f in n or inside and not any(e.get('beginIDRef') == f.get('id') for e in n)
            words += ''.join(n.itertext())*(n.tag == P+'t' and inside)
        out.append(words)
    return out


SEASONS = [['구분', '시기', '횟수'], ['봄', '4월', '1회'], ['가을', '10월', '1회']]


@pytest.mark.parametrize('fixes, wrapped', [
    ([rename('늘봄교실', '방과후 나누기'), ask('0/1', '늘봄교실을 매일 연다.')], ['방과후 나누기를 매일 연다.']),             # 이름과 조사가 바뀐 문장
    ([change('0/2', '밤하늘을 연 2회 관찰한다.', '밤하늘을 연 3회 관찰한다.'), ask('0/2', '연 2회')], ['연 3회']),        # 문장째 바꾼 글의 일부
    ([change('0/1', '매일', '날마다'), ask('0/3', '학부모 상담을 매일 연다.'), change('0/3', '학부모', '보호자')], ['보호자 상담을 매일 연다.']),     # 다른 문단의 짧은 바꾸기
    ([{'작업': '칸', '위치': '0/4#0:1,1', '바꿀': '5월'}, ask('0/4#0:1,1', '4월')], ['5월']),
    ([change('0/2', '연 2회 ', ''), ask('0/2', '2회')], ['밤하늘을 관찰한다.']),                                 # 물은 말만 뺐으면 문단에
    ([ask('0/3', '학부모'), ask('0/3', '매일'), change('0/3', '상담을', '회의를')], ['학부모', '매일']),
    ([ask('0/3', '연다.'), change('0/3', '학부모 상담을', '연다. 학부모'), change('0/3', '매일', '연다. 회의를 연다. 봄')], ['연다.']),          # 고친 글에 같은 말이 여럿 생겼다
    ([ask('0/5', '4월'), change('0/5', '4월', '5월'), change('0/5', '10월', '4월')], ['5월'])])                   # 같은 말이 다른 자리에 새로 생겼다
def test_memo_goes_to_the_words_it_asks_about(tmp_path, fixes, wrapped):
    """메모의 '지금'은 고치기 전 글이다. 같은 문단이나 칸을 함께 고쳤으면 고친 글에 달린다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('늘봄교실을 매일 연다.'), p('밤하늘을 연 2회 관찰한다.'), p('학부모 상담을 매일 연다.'), table(SEASONS), p('봄은 4월, 가을은 10월에 연다.')]])
    book, _ = run(src, tmp_path, only(fixes))
    assert noted(book) == wrapped


@pytest.mark.parametrize('at, words, why', [('0/1', '1회', '같은 문장이 2곳'), ('0/3', '1회', '같은 문장이 2곳'), ('0/4', '1회', '같은 문장이 2곳'), ('0/1-0/2', '망원경 담당 교사', '찾지 못했습니다'), ('0/1', '10월 봄', '찾지 못했습니다')])
def test_memo_stops_when_its_words_are_unclear(tmp_path, capsys, at, words, why):
    """같은 글이 둘이거나 없으면 아무 데나 달지 않고 바꾸기처럼 멈춘다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table(SEASONS), title('1', '별빛 관찰'), p('봄 3<hp:tab/>1회, 가을 1회'), p('봄<hp:tab/>1회<hp:tab/>가을<hp:tab/>1회')]])
    with pytest.raises(Problem, match='만들지 않았'):
        run(src, tmp_path, only([ask(at, words)]))
    assert why in capsys.readouterr().out


def test_record_counts_paragraphs_before_and_after(tmp_path):
    """hwp.py가 --before에 받은 문서와 결과 문서가 이 기록의 것인지 가려내는 데 쓴다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('별을 본다.')], [first('뒤')]])
    _, record = run(src, tmp_path, only([{'작업': '넣기', '위치': '0/1', '바꿀': '달을 본다.\n해를 본다.'}]))
    assert record['처음문단수'] == {'0': 2, '1': 1} and record['문단수'] == {'0': 4, '1': 1}


@pytest.mark.parametrize('other', ['봄<hp:fwSpace/>소풍을 연 2회 간다.', '봄 소풍을 연 2회 간다.'])
def test_same_sentence_with_special_blanks_is_counted(tmp_path, capsys, other):
    """특수 빈칸이 든 문장도 세어, 같은 문장이 둘이면 앞의 것만 바꾸지 않고 멈춘다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('봄<hp:fwSpace/>소풍을 연 2회 간다.'), p(other)]])
    with pytest.raises(Problem, match='만들지 않았'):
        run(src, tmp_path, only([change('0/1-0/2', '봄 소풍을 연 2회 간다.', '봄 소풍을 연 3회 간다.')]))
    assert '같은 문장이 2곳' in capsys.readouterr().out


def test_deleting_a_cell_leaves_an_empty_cell(tmp_path, capsys):
    """칸 주소로 지우면 글만 비운다. 문단이 하나도 없는 칸은 남기지 않는다. 행과 표, 칸에서 옮기기는 쓸 작업을 알려 준다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table(SEASONS), p('끝')]])
    book, record = run(src, tmp_path, only([{'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': '여름 | 7월 | 1회'}, {'작업': '지우기', '위치': '0/1#0:2,1'}]))
    grid = cells_of(outer_tables(book.tops(0)[1])[0])
    assert [cell_text(grid[r, 1]) for r in range(4)] == ['시기', '4월', '7월', ''] and len(grid[3, 1].findall(P+'subList/'+P+'p')) == 1
    assert next(r['지금'] for r in record['고침'] if r['작업'] == '지우기') == '10월'
    for fix, why in (({'작업': '지우기', '위치': '0/1#0:2'}, '행 지우기'), ({'작업': '옮기기', '위치': '0/1#0:2,1', '뒤에': '0/2'}, '옮길 수 없습니다')):
        with pytest.raises(Problem, match='만들지 않았'):
            run(src, tmp_path, only([fix]), '멈춤.hwpx')
        assert why in capsys.readouterr().out


CHAPTER = f'<hp:rect><hp:drawText><hp:subList>{p("제1장 배우는 학교", 3)}</hp:subList></hp:drawText></hp:rect>'
STARS = tbl([['1', '별빛 관찰', '하늘부']], 1)


@pytest.mark.parametrize('first_title, star', [
    (p(raw=CHAPTER+STARS), '1별빛 관찰하늘부'), (p(raw=CHAPTER+CHAPTER.replace('제1장 배우는 학교', '1 별빛 관찰')), '1 별빛 관찰'), (p(raw=CHAPTER+'<hp:t>1 별빛 관찰</hp:t>'), '1 별빛 관찰'),
    (p(raw='<hp:t>제1장 배우는 학교</hp:t>'+STARS), '1별빛 관찰하늘부'), (p(raw=CHAPTER.replace('제1장 배우는 학교', '')+tbl([['제1장', '배우는 학교']], 3)+STARS), '1별빛 관찰하늘부')],
    ids=['글상자와 표', '글상자 둘', '글상자와 글', '글과 표', '빈 글상자와 표 둘'])
def test_chapter_title_and_program_title_in_one_paragraph(tmp_path, first_title, star):
    """장 표지가 글상자나 글이어도, 같은 문단에서 시작하는 첫 사업만 빼거나 옮긴다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), first_title, p('본다.'), title('2', '구름'), p('적는다.'), title('3', '숲길'), p('걷는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/4'}, {'이름': '숲부', '범위': '0/5-0/6'}], '고침': [],
         '사업': [program('1', '별빛 관찰', '하늘부', '0/1-0/2', 제목묶음='0/1'), program('2', '구름', '하늘부', '0/3-0/4', 제목묶음='0/1'), program('3', '숲길', '숲부', '0/5-0/6')]}
    names = [text(q) for q in run(src, tmp_path, {**t, '고침': [{'작업': '지우기', '위치': '0/1-0/2'}]}, '지움.hwpx')[0].tops(0)]
    assert [s.replace(' ', '') for s in names[1:3]] == ['제1장배우는학교', '2구름담당'] and star not in ''.join(names)
    t['사업'][0]['새부서'] = '숲부'
    names = [text(q) for q in run(src, tmp_path, t)[0].tops(0)]
    assert [s.replace(' ', '') for s in names[1:3]] == ['제1장배우는학교', '2구름담당'] and names[-2:] == [star.replace('하늘부', '숲부'), '본다.']          # 제목에 적힌 부서도 새 부서로


def test_titles_that_share_one_box_cannot_be_split(tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('제1장 배우는 학교 1 별빛 관찰'), p('본다.'), title('2', '구름')]])
    t = {'부서': [], '사업': [program('1', '별빛 관찰', '하늘부', '0/1-0/2', 제목묶음='0/1'), program('2', '구름', '하늘부', '0/3-0/3', 제목묶음='0/1')], '고침': [{'작업': '지우기', '위치': '0/1-0/2'}]}
    with pytest.raises(Problem, match='만들지 않았'):
        run(src, tmp_path, t)
    assert '한 글상자에 함께 있어 나눌 수 없습니다' in capsys.readouterr().out


def test_replace_everywhere_reads_past_a_header_inside_a_name(tmp_path):
    """표지에는 머리말이나 '쪽 번호 감추기' 부호가 부서 이름 가운데 들어 있기도 하다."""
    cover = p(raw=f'<hp:t>01 하</hp:t><hp:ctrl><hp:header><hp:subList>{p("머리말")}</hp:subList></hp:header></hp:ctrl><hp:t>늘부</hp:t>')
    book, _ = run(write(tmp_path/'글.hwpx', [[first('앞'), cover]]), tmp_path, only([rename('하늘부', '푸른하늘부')]))
    assert text(book.tops(0)[1]) == '01 푸른하늘부' and len(list(book.sections[0].iter(P+'header'))) == 1


def test_replace_everywhere_tells_which_longer_words_changed(tmp_path, capsys):
    """붙여 쓴 이름은 더 긴 말 속에 있어도 바꾼다. '생활부장'은 맞지만 '학교생활부적응'은 아니므로, 바뀐 말을 알려 가려내게 한다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('생활부장이 학교생활부적응 학생을 돕고, 생활부에서는 생활부ㆍ연구부 회의를 연다. 생활부장은 적는다.')]])
    _, record = run(src, tmp_path, only([rename('생활부', '생활안전부')]))
    assert record['고침'][0]['붙은말'] == ['생활부장', '학교생활부적응'] and '더 긴 말도 바꿨습니다: 생활부장, 학교생활부적응.' in capsys.readouterr().out


@pytest.mark.parametrize('words, wrapped', [('2,000원*3권=7,000원', '2,000원*3권'), ('3.18.(수)', '3.18.(수)'), ('합계 30명', '30명')])
def test_memo_on_words_that_cannot_be_narrowed(tmp_path, words, wrapped):
    """proof.py는 한 칸의 두 줄에 걸친 식이나, 한 칸에 되풀이된 똑같은 줄에도 묻는다. 더 좁혀 적을 길이 없으니 멈추지 않고 가장 긴 조각이나 첫 줄에 단다."""
    cell = ''.join(map(p, ('2,000원*3권', '=7,000원', '풀 7,000원*1개=7,000원', '3.18.(수)', '3.18.(수)', '계 7,000원', '합계<hp:tab/>30명')))
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['산출', cell]])]])
    book, _ = run(src, tmp_path, only([ask('0/1#0:0,1', words)]))
    assert noted(book) == [wrapped]


def test_memo_on_a_title_is_not_doubled(tmp_path):
    """표지와 묶음 제목을 베껴 새 자리를 만들 때, 거기에 단 메모까지 베끼면 같은 번호의 메모가 둘이 된다."""
    src, t = renaming(tmp_path, '돌봄부', ask('0/1', '생활부'), ask('0/2', '탐구'), ask('0/6', '구름을'))
    book, _ = run(src, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    assert noted(book) == ['생활부', '탐구', '구름을'] and '1-1탐구돌봄부' in names and '돌봄부' in names


def test_typed_bullets_are_dropped_on_automatic_ones(tmp_path):
    """자동 번호가 붙는 문단(문단 모양 1)을 본떠 '- '나 '1)'로 시작하는 글을 넣으면 글머리가 겹친다."""
    path = write(tmp_path/'글.hwpx', [[first('앞'), p('별을 본다.', para=1), p('- 달을 본다.'), p('끝')]])
    book, _ = run(path, tmp_path, only([{'작업': '넣기', '위치': '0/1', '바꿀': '- 해를 본다.\n2) 구름을 본다.'}, {'작업': '넣기', '위치': '0/2', '바꿀': '- 비를 본다.'}]))
    assert [text(q) for q in book.tops(0)] == ['앞', '별을 본다.', '해를 본다.', '구름을 본다.', '- 달을 본다.', '- 비를 본다.', '끝']


# ── 적은 '지금'과 그 자리의 글 ──
COUNSEL = '학부모 상담주간을 학기마다 한 주씩 운영한다. 희망하는 학급은 저녁 상담을 한다.'


def stated(tmp_path):
    rows = [['구분', '시기', '횟수'], ['봄', '4월', '1회'], [None, p('5월')+p('둘째 주'), '2회'], ['겨울', '12월', '']]
    return write(tmp_path/'글.hwpx', [[first('앞'), table(rows, spans={(1, 0): 2}), p(COUNSEL), p(''), picture('image1'), p(raw=tbl([['때', '곳']])+'<hp:t>표 뒤의 글</hp:t>'),
                                      p('별을 본다. '*300), p('끝')]])


@pytest.mark.parametrize('work, where, now, says', [
    ('칸', '0/1#0:2,1', '4월', '그 자리의 글은 "5월 / 둘째 주"입니다'), ('칸', '0/1#0:2,1', '5월', "'칸'은 칸 전체를 바꿉니다"), ('칸', '0/1#0:3,2', '1회', '그 자리에는 글이 없으니'),
    ('칸', '0/1#0:2,1', '5월 둘째 주', ''), ('칸', '0/1#0:3,2', '(빈칸)', ''), ('칸', '0/1#0:2', '5월', '칸 주소가 필요합니다'),
    ('행 지우기', '0/1#0:3', '봄 | 4월 | 1회', '그 자리의 글은 "겨울 | 12월 | "입니다'), ('행 지우기', '0/1#0:2', '4월 | 2회', "'지금'과 다르니"), ('행 지우기', '0/1#0:2', '봄 | 5월 / 둘째 주 | 2회', ''),
    ('행 지우기', '0/1#0:2', '2회', ''), ('행 지우기', '0/1#0:4', '', '행은 0부터 3까지입니다'), ('지우기', '0/2', COUNSEL[:26], "'지우기'는 문단을 통째로 지웁니다"), ('지우기', '0/2-0/3', '저녁 돌봄을 한다.', '그 자리의 글은 "학부모 상담주간을'),
    ('지우기', '0/1#0:2,1', '둘째 주', "'지우기'는 칸을 통째로"), ('지우기', '0/2-0/3', COUNSEL, ''), ('지우기', '0/5', '표 뒤의 글 때 | 곳', ''), ('지우기', '0/6', '별을 본다. 별을 본다.', ' …(모두 2,099자)"')])
def test_stated_text_must_be_what_is_there(tmp_path, capsys, work, where, now, says):
    """주소만 보고 고치는 작업이다. 행 번호를 하나 잘못 세거나 문단의 한 문장만 적으면, 선생님은 '4월'을 보고 승인하시는데 다른 글이 없어진다."""
    fix, src = {'작업': work, '위치': where, '지금': now, '바꿀': '6월' if work == '칸' else ''}, stated(tmp_path)
    if not says:
        run(src, tmp_path, only([fix]))
        return
    with pytest.raises(Problem, match='만들지 않았'):
        run(src, tmp_path, only([fix]))
    assert says in capsys.readouterr().out


def test_text_filled_in_by_the_tool_is_accepted(tmp_path):
    """비워 둔 '지금'은 table.py가 채워 저장한다. 긴 글은 앞부분만, 빈 줄과 그림은 그렇다고 적는다. 반영할 때 그 글을 다르다고 하면 풀 길이 없다."""
    src = stated(tmp_path)
    works = [('칸', '0/1#0:2,1'), ('칸', '0/1#0:3,2'), ('행 지우기', '0/1#0:3'), ('지우기', '0/1#0:1,1'), *(('지우기', f'0/{i}') for i in range(2, 7))]
    t = only([{'작업': work, '위치': where, '바꿀': '6월' if work == '칸' else ''} for work, where in works])
    sheet.before_change(t, Book(src))
    now = [r['지금'] for r in t['고침']]
    assert now[:3] == ['5월\n둘째 주', '', '겨울 12월'] and now[5:7] == ['(빈 줄)', '(그림)'] and now[8].endswith(' …(모두 2,099자)')
    book, _ = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0)] == ['앞', '구분시기횟수봄1회6월2회', '끝']


# ── 한 문단을 여러 번 고칠 때 ──
MEETING = '학부모총회를 3. 18.(수)에 열고 상담을 연 2회 한다.'
MOVED_DAY, TWICE = change('0/1', '3. 18.(수)', '3. 17.(수)'), change('0/1', MEETING, MEETING.replace('연 2회', '연 3회'))


def cell(old, new, work='바꾸기'):
    return {**change('0/1#0:0,1', old, new), '작업': work}


@pytest.mark.parametrize('body, fixes, want', [
    (MEETING, [TWICE, MOVED_DAY], '학부모총회를 3. 17.(수)에 열고 상담을 연 3회 한다.'),
    (MEETING, [change('0/1', MEETING, '상담을 연 3회 하고 총회는 3. 17.(수)에 연다.'), MOVED_DAY], '상담을 연 3회 하고 총회는 3. 17.(수)에 연다.'),         # 문장째 고치며 날짜도 고쳤다
    ('봄은 5월에, 가을은 6월에 연다.', [change('0/1', '5월', '6월'), change('0/1', '6월', '7월')], '봄은 6월에, 가을은 7월에 연다.'),
    ('별을 보고 구름을 적고 숲을 걷는다.', [change('0/1', '별을 보고 구름을', '별과 구름을'), change('0/1', '구름을 적고 숲을', '구름을 그리고 숲을')], '별과 구름을 그리고 숲을 걷는다.'),
    ('가 나 다 라 마', [change('0/1', '나', '너'), change('0/1', '가 나 다 라 마', '가 나 다 라 바'), change('0/1', '나 다', '나 더')], '가 너 더 라 바'),
    ('연 2회 운영한다.', [change('0/1', '연 2회', '연 3회'), change('0/1', '연 3회 운영', '연 3회 넘게 운영')], '연 3회 넘게 운영한다.'),          # 앞의 고침이 만든 글
    ('별 관찰을 한다.', [change('0/1', '별 관찰을 한다.', '별빛 관찰을 매일 한다.'), change('0/1', '별', '별빛')], '별빛 관찰을 매일 한다.'),
    ('가을에 3회, 봄에 2회 운영한다.', [change('0/1', '봄에 2회 운영한다', '봄에 4회 운영한다'), change('0/1', '2회', '3회')], None),        # 서로 다르게 고친다
    ('함께 별을 본다.', [change('0/1', '함께 별을 본다.', '함께 별을 보고 함께 걷는다.'), change('0/1', '함께 ', '')], None),
    (table([['행사', '3. 18.(수) 총회']]), [cell('', '3. 18.(수) 총회와 상담', '칸'), cell('3. 18.(수)', '3. 17.(수)')], '행사3. 17.(수) 총회와 상담'),
    (table([['행사', '3. 18.(수) 총회']]), [cell('', '', '지우기'), cell('3. 18.(수)', '3. 17.(수)')], '행사'),
    (table([['행사', '3. 18.(수) 총회']]), [cell('', '총회와 상담', '칸'), cell('3. 18.(수)', '3. 17.(수)')], None)],
    ids=['문장과 날짜', '문장에서 날짜까지', '한 칸씩 밀림', '걸침', '세 겹', '앞의 고침이 만든 글', '이미 된 것', '다른 답', '둘이 된 글', '칸과 날짜', '비운 칸', '칸에서 뺀 날짜'])
def test_fixes_in_one_paragraph_do_not_block_each_other(tmp_path, capsys, body, fixes, want):
    """'지금'은 모두 고치기 전 글이다. 어떤 차례로 적어도 결과가 같고, 정말 어긋나면 원문을 다시 옮기라고 하지 않고 어느 고침과 겹치는지 알린다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), body if body.startswith('<') else p(body), p('끝')]])
    for n, rows in enumerate(permutations({**r, '순번': k} for k, r in enumerate(fixes, 1))):
        if want:
            assert text(run(src, tmp_path, only(rows), f'{n}.hwpx')[0].tops(0)[1]) == want
            continue
        with pytest.raises(Problem, match='만들지 않았'):
            run(src, tmp_path, only(rows), f'{n}.hwpx')
        assert re.search('✗ 고침 2 .+: 고침 1 ".+"이\\(가\\) 이 글을 먼저 바꿉니다', capsys.readouterr().out)


def test_repeated_words_stop_in_any_order(tmp_path, capsys):
    """고치기 전에 두 곳에 있던 말은 어디인지 알 수 없다. 다른 고침이 한 곳을 바꿔 하나만 남아도 그것이라고 짐작하지 않는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('봄에 2회, 가을에 2회 연다.')]])
    for n, rows in enumerate(permutations([change('0/1', '봄에 2회', '봄에 3회'), change('0/1', '2회', '4회')])):
        with pytest.raises(Problem, match='만들지 않았'):
            run(src, tmp_path, only(rows), f'{n}.hwpx')
        assert '같은 문장이 2곳' in capsys.readouterr().out


def test_dates_found_by_the_tool_and_sentences_go_in_together(tmp_path):
    """안내문의 차례대로 하면 '00 날짜와 예산.json'의 날짜 고침이 문장째 고친 것보다 먼저 온다. 부서 엑셀에는 처음 글과 마지막 글만 한 줄로 보인다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1-1', '별빛 관찰'), p(MEETING), p('부록', 2)]])
    (tmp_path/'판정').mkdir()
    save = lambda path, value: path.write_text(json.dumps(value, ensure_ascii=False), encoding='utf-8')
    save(tmp_path/'사업표.json', {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}], '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/2-0/3')], '고침': []})
    save(tmp_path/'판정'/'01 하늘부.json', {'고침': [{**TWICE, '위치': '0/3', '갈래': '학교', '왜': '협의회에서 정했다'}]})
    proof.main([str(src), '--year', '2027', '--add', str(tmp_path/'판정'/'00 날짜와 예산.json')])
    sheet.main([str(tmp_path/'사업표.json'), '--merge', str(tmp_path/'판정'/'*.json')])
    t = json.loads((tmp_path/'사업표.json').read_text(encoding='utf-8'))
    assert [r['지금'] for r in t['고침']] == ['3. 18.(수)', MEETING]
    book, _ = run(src, tmp_path, t)
    want = '학부모총회를 3. 17.(수)에 열고 상담을 연 3회 한다.'
    assert text(book.tops(0)[3]) == want
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    rows = [*load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx')['바뀐 문장'].iter_rows(min_row=2, values_only=True)]
    assert [r[3:5] for r in rows] == [(MEETING, want)]


# ── 이름을 여럿 바꿀 때 ──
@pytest.mark.parametrize('body, names, want', [
    (['과제 1-1-1에 따라 살핀다.', '과제 1-1-2에 따라 읽는다.', '1-1-3 수학'], {'1-1-1': '1-1-2', '1-1-2': '1-1-3', '1-1-3': '1-1-4'}, ['과제 1-1-2에 따라 살핀다.', '과제 1-1-3에 따라 읽는다.', '1-1-4 수학']),
    (['연구부는 연수를, 교육과정부는 시수를 맡는다.'], {'연구부': '교육과정부', '교육과정부': '연구부'}, ['교육과정부는 연수를, 연구부는 시수를 맡는다.']),
    (['방과후 늘봄교실과 늘봄교실을 연다.'], {'늘봄교실': '돌봄', '방과후 늘봄교실': '방과후 나누기'}, ['방과후 나누기와 돌봄을 연다.']),
    (['방과후 늘봄교실을 연다.'], {'늘봄교실': '돌봄', '방과후 늘봄교실': '방과후 나누기'}, ['방과후 나누기를 연다.']),
    (['욕설없는 주간을 연다.', '욕설없는주간 행사'], {'욕설없는 주간': '고운 말 주간', '욕설없는주간': '고운 말 주간'}, ['고운 말 주간을 연다.', '고운 말 주간 행사']),
    (['욕설없는 주간을 연다.'], {'욕설없는 주간': '고운 말 주간', '욕설없는주간': '고운말 주간'}, ['고운 말 주간을 연다.'])],          # 띄어쓰기만 다른 두 줄 가운데 하나가 모두 바꿨다
    ids=['번호가 밀림', '맞바꿈', '긴 이름부터', '긴 이름이 모두 맡음', '띄어쓰기가 다른 두 이름', '하나가 모두 맡음'])
def test_names_are_replaced_all_at_once(tmp_path, body, names, want):
    """'지금'은 고치기 전 이름이다. 하나씩 바꾸면 세 과제가 모두 1-1-4가 되고, 합쳐진 번호는 되돌릴 수 없다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), *map(p, body)]])
    for n, rows in enumerate(permutations(rename(*pair) for pair in names.items())):
        book, record = run(src, tmp_path, only(rows), f'{n}.hwpx')
        assert [text(q) for q in book.tops(0)[1:]] == want
        assert sum(len(r.get('곳', [])) for r in record['고침']) == sum(s.count(new) for s in want for new in {*names.values()}) and not any(r.get('남긴곳') for r in record['고침'])


def test_old_names_written_on_purpose_stay(tmp_path, capsys):
    """승인받은 새 글은 적은 대로 넣는다. 새 이름 없이 옛 이름만 적은 곳은 잘못 적은 것일 수 있어 알려 준다. 고치지 않은 말은 이름을 바꾼다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('늘봄학교를 운영한다.'), p('늘봄학교를 연 2회 연다.'), p('늘봄학교를 알린다.'), table([['때', '4월']])]])
    fixes = [change('0/1', '늘봄학교를 운영한다.', '방과후·돌봄(옛 늘봄학교)을 운영한다.'), change('0/2', '연 2회', '연 3회'), change('0/3', '늘봄학교를 알린다.', '늘봄학교는 달마다 알린다.'),
             {'작업': '칸', '위치': '0/4#0:0,1', '바꿀': '늘봄학교 5월'}, rename('늘봄학교', '방과후·돌봄')]
    book, record = run(src, tmp_path, only(fixes))
    assert [text(q) for q in book.tops(0)[1:]] == ['방과후·돌봄(옛 늘봄학교)을 운영한다.', '방과후·돌봄을 연 3회 연다.', '늘봄학교는 달마다 알린다.', '때늘봄학교 5월']
    assert record['고침'][-1]['곳'] == ['0/2'] and record['고침'][-1]['남긴곳'] == ['[0/3] 늘봄학교는 달마다 알린다. (이번에 새로 적은 글)', '[0/4#0:0,1] 늘봄학교 5월 (이번에 새로 적은 글)']
    assert '이번에 새로 적은 글' in capsys.readouterr().out
    book, record = run(src, tmp_path, only([change('0/1', '늘봄학교를 운영한다.', '방과후·돌봄을 운영한다.'), rename('늘봄학교', '방과후·돌봄', '0/1')]), '모두 고침.hwpx')
    assert text(book.tops(0)[1]) == '방과후·돌봄을 운영한다.' and '곳' not in record['고침'][-1]             # 다른 고침이 모두 맡아 할 일이 없다
    src = write(tmp_path/'번호.hwpx', [[first('앞'), p('과제 1-1-1을 본다.'), p('과제 1-1-2를 읽는다.')]])
    book, record = run(src, tmp_path, only([change('0/1', '1-1-1을 본다.', '1-1-2에 잇는다.'), rename('1-1-1', '1-1-2'), rename('1-1-2', '1-1-3')]), '새 번호.hwpx')
    assert [text(q) for q in book.tops(0)[1:]] == ['과제 1-1-2에 잇는다.', '과제 1-1-3을 읽는다.'] and not any('남긴곳' in r for r in record['고침'])        # 새 번호로 적은 글을 또 밀지 않는다


def test_narrow_places_win_and_opposite_names_stop(tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('생활부 회의'), p('생활부 상담'), p('생활부 연수')]])
    for n, rows in enumerate(permutations([rename('생활부', '생활안전부'), rename('생활부', '상담부', '0/2')])):       # 한 곳만 다르게 바꾼다
        assert [text(q) for q in run(src, tmp_path, only(rows), f'{n}.hwpx')[0].tops(0)[1:]] == ['생활안전부 회의', '상담부 상담', '생활안전부 연수']
    with pytest.raises(Problem, match='만들지 않았'):
        run(src, tmp_path, only([{**rename('생활부', '생활안전부'), '순번': 7}, rename('생활부', '인성부')]))
    assert '고침 7 "생활부"과(와) 같은 자리를 다르게 바꿉니다' in capsys.readouterr().out


# ── 제목에 적힌 부서 이름 ──
@pytest.mark.parametrize('title_, dept, to, want', [
    ('별빛 관찰 교무부(김담당)', '교무기획부', '연구부', '별빛 관찰 연구부(김담당)'), ('별빛 관찰 [교무부]', '교무기획부', '연구부', '별빛 관찰 [연구부]'),
    ('별빛 관찰 교무부장', '교무기획부', '연구부', '별빛 관찰 연구부장'), ('별빛 관찰 교육연구부(김담당)', '연구부', '교무기획부', '별빛 관찰 교무기획부(김담당)'),           # 사업표에 짧은 이름을 적었다
    ('상담실 운영', '상담부', '연구부', ''), ('별빛 관찰 생활안전부(김담당)', '생활부', '연구부', ''), ('별빛 관찰', '교무기획부', '연구부', '')])
def test_moved_titles_show_the_new_department(tmp_path, capsys, title_, dept, to, want):
    """표지 없는 계획서에서는 제목의 부서가 바뀌는 것이 옮기기의 전부다. 줄여 적은 이름도 바꾸고, 못 찾으면 '1개 반영'이라고만 하지 않고 어디인지 알린다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p(title_, 1), p('본다.'), p(f'숲길 걷기 {to}(박담당)', 1), p('걷는다.'), p('구름 기록 생활안전부(이담당)', 1), p('적는다.')]])
    book, record = run(src, tmp_path, {'부서': [], '고침': [], '사업': [program('1', '별빛 관찰', dept, '0/1-0/2', to), program('2', '숲길 걷기', to, '0/3-0/4'), program('3', '구름 기록', '생활안전부', '0/5-0/6')]})
    assert text(book.tops(0)[1]) == (want or title_) and [r['위치'] for r in record['못바꾼제목']] == ([] if want else ['0/1'])
    assert (f'[0/1] 1 별빛 관찰 → {to}: {title_}' in capsys.readouterr().out) != bool(want)


@pytest.mark.parametrize('label, want, left', [('교무부', '교육연구부', []), ('하늘부', '하늘부', ['1-1 | 탐구 | 하늘부']), ('김담당', '김담당', [])])
def test_copied_group_title_shows_the_new_department(tmp_path, label, want, left):
    """표지에는 '교무기획부', 묶음 제목에는 '교무부'로 적은 계획서. 다른 부서 이름이 적혀 있으면 알리고, 부서를 적지 않은 제목은 그대로 둔다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('교무기획부'), group('1-1', '탐구', label), title('1-1-1', '별빛 관찰'), p('본다.'), title('1-1-2', '구름 기록'), p('적는다.'),
                                    box('교육연구부'), group('2-1', '걷기', '연구부'), title('2-1-1', '숲길 걷기'), p('걷는다.'), box('하늘부'), p('난다.'), p('부록', 2)]])
    t = {'부서': [{'이름': '교무기획부', '범위': '0/1-0/6'}, {'이름': '교육연구부', '범위': '0/7-0/10'}, {'이름': '하늘부', '범위': '0/11-0/12'}], '고침': [],
         '사업': [program('1-1-1', '별빛 관찰', '교무기획부', '0/3-0/4', '교육연구부', 제목묶음='0/2'), program('1-1-2', '구름 기록', '교무기획부', '0/5-0/6', 제목묶음='0/2'),
                program('2-1-1', '숲길 걷기', '교육연구부', '0/9-0/10', 제목묶음='0/8')]}
    book, record = run(src, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    at = names.index('1-1-1별빛 관찰담당')-1
    assert names[at] == '1-1탐구'+want and names[2] == '1-1탐구'+label
    assert [(r['위치'], r['글']) for r in record['못바꾼제목']] == [(f'0/{at}', s) for s in left]


def test_new_program_needs_an_address_without_covers(tmp_path, capsys):
    """표지 없는 계획서에서 '위치'에 부서 이름을 적으면, 까닭을 알 수 없는 오류 대신 어느 주소를 적으면 되는지 알려 준다."""
    t = {'부서': [], '사업': [program('1', '별빛 관찰', '하늘부', '0/1-0/2'), program('2', '숲길 걷기', '숲부', '2/1-2/2'), program('9', '달빛 산책', '숲부', '')],
         '고침': [{'사업': '9', '작업': '새 사업', '위치': '숲부', '본문': [['2/1', '달빛 산책 숲부(담당)']]}]}
    with pytest.raises(Problem, match='만들지 않았'):
        run(labelled(tmp_path), tmp_path, t)
    assert "'위치'에 앞에 올 사업의 마지막 문단 주소를 적으세요. '숲부'의 마지막 사업은 2/2에서 끝납니다" in capsys.readouterr().out


# ── 따로 서는 글과 부서 끝의 쪽지 ──
@pytest.mark.parametrize('work, where, covers, dept', [('베끼기', '0/7', True, '하늘부'), ('옮기기', '0/7', True, '하늘부'), ('베끼기', '0/6', True, '숲부'), ('베끼기', '0/7', False, '숲부')],
                         ids=['끝에 베낌', '끝에 옮김', '사업 가운데', '표지 없음'])
def test_front_program_stays_where_it_was_put(tmp_path, work, where, covers, dept):
    """앞장의 특색사업을 맡은 부서 끝에 넣었으면, 그 부서의 마지막 사업이 옮겨 가도 그 부서에 남는다. 사업 가운데 넣은 글은 그 사업을 따라간다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), title('2-1-8', '책 읽는 저녁'), p('달마다 저녁에 읽는다.'), box('하늘부'), title('1-1-1', '별빛 관찰'), p('별을 본다.'), title('1-1-2', '구름 기록'),
                                    p('적는다.'), p(''), box('숲부'), title('2-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/3-0/8'}, {'이름': '숲부', '범위': '0/9-0/11'}]*covers, '고침': [{'작업': work, '위치': '0/1-0/2', '뒤에': where}, {'작업': '넣기', '위치': '0/7', '바꿀': '날마다 적는다.'}],
         '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/4-0/5'), program('1-1-2', '구름 기록', '하늘부', '0/6-0/8', '숲부'), program('2-1-1', '숲길 걷기', '숲부', '0/10-0/11')]}
    n = 1 if work == '옮기기' else 2
    assert lands(src, tmp_path, t, '책 읽는 저녁', '달마다 저녁에', '적는다.', '날마다 적는다.', '별을 본다.') == {
        '책 읽는 저녁': (n, [dept]), '달마다 저녁에': (n, [dept]), '적는다.': (2, ['숲부', '숲부']), '날마다 적는다.': (1, ['숲부']), '별을 본다.': (1, ['하늘부'])}
    record = json.loads((tmp_path/'결과.기록.json').read_text(encoding='utf-8'))
    assert {r['작업']: r['부서'] for r in record['고침']} == {work: dept, '넣기': '숲부'}            # 부서 엑셀에도 그 부서의 일로 적힌다
    assert apply.owner_of({**t['고침'][0], '뒤에': '0/8'}, t, t['사업'][1:2]) == ('하늘부' if covers else '숲부')


def test_copied_program_starts_on_its_own_page(tmp_path):
    """새 쪽에서 시작하던 사업을 통째로 베끼면 베낀 것도 새 쪽에서 시작하고, 사업의 범위는 끊기지 않는다."""
    path, t = paged(tmp_path, {'작업': '베끼기', '위치': '0/3-0/5', '뒤에': '0/13'})
    book, record = run(path, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    at = names.index('논다.')
    assert names[at+1:at+4] == ['3-1자치하늘부', '3-1-1토론담당', '토론한다.'] and [q.get('pageBreak') for q in book.tops(0)[at+1:at+4]] == ['1', '0', '0']
    assert next(x['범위'] for x in record['사업'] if x['번호'] == '3-1-2') == f'0/{at-1}-0/{at}'


@pytest.mark.parametrize('new', [False, True])
@pytest.mark.parametrize('word, rest', [('수정·보완 사항', [p('')]), ('수정 보완 사항', [table([['', ''], ['', '']]), p('')]), ('메모', [table([['날짜', '고칠 것'], ['', '']]), p('')]), ('Memo', [])])
def test_programs_go_before_the_note_page(tmp_path, word, rest, new):
    """부서 끝에 고칠 것을 손으로 적으라고 둔 쪽은 그 부서의 마지막 쪽이다. 빈 표가 딸려 있어도 옮겨 온 사업과 새 사업은 그 앞에 온다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p(word, 1), *rest, p('부록', 2)]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}, {'이름': '숲부', '범위': f'0/4-0/{7+len(rest)}'}], '고침': [],
         '사업': [program('1', '별빛 관찰', '하늘부', '0/2-0/3', '' if new else '숲부'), program('3', '숲길 걷기', '숲부', '0/5-0/6')]}
    if new:
        t['사업'].append(program('4', '달빛 산책', '숲부', ''))
        t['고침'] = [new_program('숲부', '0/5', '4', text_='0/6')]
    book, _ = run(src, tmp_path, t)
    names = [text(q) for q in book.tops(0)]
    assert names[names.index('걷는다.')+1:] == [*(['4달빛 산책담당', '달빛 산책 하며 걷는다.'] if new else ['1별빛 관찰담당', '본다.']), word, *(text(q) for q in Book(src).tops(0)[8:])]
    assert book.tops(0)[names.index(word)].get('pageBreak') == '1'


def test_group_title_does_not_stay_above_a_note_page(tmp_path):
    """묶음의 사업이 모두 나가면 묶음 제목도 뺀다. 바로 뒤가 쪽지 쪽이나 부록, 따로 베껴 넣은 글이어도 그렇다."""
    body = [first('앞'), p('책 읽는 저녁'), box('하늘부'), group('1-1', '탐구', '하늘부'), title('1-1-1', '별빛 관찰'), p('본다.'), p('MEMO', 1), box('숲부'), group('2-1', '걷기', '숲부'), title('2-1-1', '숲길 걷기'),
            p('걷는다.'), p('부록', 2)]
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/6'}, {'이름': '숲부', '범위': '0/7-0/10'}], '고침': [{'작업': '베끼기', '위치': '0/1', '뒤에': '0/10'}],
         '사업': [program('1-1-1', '별빛 관찰', '하늘부', '0/4-0/5', '숲부', 제목묶음='0/3'), program('2-1-1', '숲길 걷기', '숲부', '0/9-0/10', '하늘부', 제목묶음='0/8')]}
    book, _ = run(write(tmp_path/'글.hwpx', [body]), tmp_path, t)
    assert [text(q) for q in book.tops(0)][2:] == ['하늘부', '2-1걷기하늘부', '2-1-1숲길 걷기담당', '걷는다.', 'MEMO', '숲부', '책 읽는 저녁', '1-1탐구숲부', '1-1-1별빛 관찰담당', '본다.', '부록']


def test_cover_is_not_left_alone_without_group_titles(tmp_path):
    """묶음 제목이 없는 계획서. 표지와 한 쪽에 있던 첫 사업이 옮겨 가면 다음 사업이 표지 쪽으로 올라오고, 옮긴 사업은 새 쪽에서 시작한다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('별을 본다.'), title('2', '구름 기록'), p('적는다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p('부록', 2)]])
    put_on_pages(src, {0, 1, 4, 6, 9})
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/5'}, {'이름': '숲부', '범위': '0/6-0/8'}], '고침': [],
         '사업': [program('1', '별빛 관찰', '하늘부', '0/2-0/3', '숲부'), program('2', '구름 기록', '하늘부', '0/4-0/5'), program('3', '숲길 걷기', '숲부', '0/7-0/8')]}
    book, _ = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0) if q.get('pageBreak') == '1'] == ['하늘부', '숲부', '1별빛 관찰담당', '부록']


def leaving(tmp_path, *fixes, **moved):
    """물부를 없애는 계획서. moved는 {사업 번호: 새 부서}."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('별을 본다.'), box('물부'), title('3', '구름 기록'), p('구름을 적는다.'), p(''), box('숲부'), title('2', '숲길 걷기'), p('걷는다.'),
                                    p('부록', 2)]])
    rows = [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('3', '구름 기록', '물부', '0/5-0/7'), program('2', '숲길 걷기', '숲부', '0/9-0/10')]
    return src, {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}, {'이름': '물부', '범위': '0/4-0/7'}, {'이름': '숲부', '범위': '0/8-0/10'}], '고침': list(fixes),
                 '사업': [{**x, '새부서': moved.get('n'+x['번호'], '')} for x in rows]}


@pytest.mark.parametrize('fixes, moved, dept', [
    ([{'작업': '넣기', '위치': '0/3', '바꿀': '구름을 적는다.', '모양': '0/6'}, {'작업': '지우기', '위치': '0/4-0/7'}], {}, '하늘부'), ([{'작업': '지우기', '위치': '0/4'}], {'n3': '숲부'}, '숲부'),
    ([{'작업': '옮기기', '위치': '0/5-0/6', '뒤에': '0/3'}, {'작업': '지우기', '위치': '0/4'}], {}, '하늘부')], ids=['합치고 모두 지움', '재분배하고 표지를 지움', '옮기고 표지를 지움'])
def test_department_can_go_away(tmp_path, fixes, moved, dept):
    """부서의 사업을 모두 합치거나 옮기고 표지까지 지우면 그 부서는 없어진다. 부서 파일도 만들지 않는다."""
    src, t = leaving(tmp_path, *fixes, **moved)
    assert lands(src, tmp_path, t, '구름을 적는다.', '별을 본다.', '걷는다.', '물부') == {'구름을 적는다.': (1, [dept]), '별을 본다.': (1, ['하늘부']), '걷는다.': (1, ['숲부']), '물부': (0, [])}
    assert sorted(f.name for f in (tmp_path/'결과 부서').iterdir()) == sorted(['숲부', '하늘부', split.REST])
    assert not sheet.verify({'정할것': [], **t, '고침': [{**r, '왜': '물부를 없앤다', '사업': ''} for r in t['고침']], '사업': [{**x, '판정': '옮기기' if x['새부서'] else '그대로', '이유': '업무분장', '과제': []} for x in t['사업']]}, Book(src), [], {})[0]


@pytest.mark.parametrize('extra, why', [
    ({'고침': [new_program('물부', '0/9', '9', text_='0/10')], '사업': [program('9', '달빛 산책', '물부', '')]}, '새 사업 9'), ({'부서': [{'이름': '돌봄부', '표지': '0/1', '뒤에': '물부'}], '사업': [program('4', '저녁 돌봄', '하늘부', '0/3-0/3', '돌봄부')]}, "새 부서 '돌봄부'"),
    ({'사업': [program('4', '별 보기', '하늘부', '0/3-0/3', '물부')]}, '4 별 보기')], ids=['새 사업', '새 부서', '옮겨 올 사업'])
def test_nothing_goes_into_a_deleted_department(tmp_path, extra, why):
    """없애기로 한 부서에 무엇을 넣으라고 했으면 무엇을 고쳐 적을지 알린다."""
    src, t = leaving(tmp_path, {'작업': '지우기', '위치': '0/4-0/7'})
    t['사업'][0]['범위'] = '0/2-0/2'
    for key, rows in extra.items():
        t[key] = t[key]+rows
    with pytest.raises(Problem, match=f"'물부'은\\(는\\) 표지까지 모두 지우기로 한 부서라 {why}.*남는 부서로 바꿔 적으세요"):
        run(src, tmp_path, t)


# ── 넣을 글의 모양 ──
def shapes_of(book, where):
    """[(앞의 빈칸까지 그대로인 글, 바탕이 된 글자 크기)]. 새 글의 글자 모양은 색만 다른 사본이다."""
    size = {c.get('id'): c.get('height') for c in book.head.iter(H+'charPr')}
    nodes = book.tops(0) if '#' not in where else resolve(book, where)[2].findall(P+'subList/'+P+'p')
    return [(''.join(t.text or '' for t in q.iter(P+'t')), size[q.find(P+'run').get('charPrIDRef')]) for q in nodes]


@pytest.mark.parametrize('models', ['0/1,0/2,0/2', ['0/1', '0/2', '0/2'], '0/1, 0/3#0:0,1 ,0/2'])
def test_each_new_line_follows_its_own_model(tmp_path, models):
    """제목 줄과 그 아래 항목을 함께 넣는다. 모양이 하나뿐이면 '다.' 제목이 '2)'의 들여쓰기로 들어간다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('나. 운영', 1), p('   2) 걷는다.'), table([['때', p('   1) 봄')+p('')]]), p('끝')]])
    lines = {'위치': '0/2', '바꿀': '다. 평가\n1) 적는다.\n\n2) 나눈다.', '모양': models}
    book, _ = run(src, tmp_path, only([{'작업': '넣기', **lines}]))
    assert shapes_of(book, '0')[3:6] == [('다. 평가', '1400'), ('   1) 적는다.', '1100'), ('   2) 나눈다.', '1100')]
    book, _ = run(src, tmp_path, only([{'작업': '넣기', **lines, '위치': '0/3#0:0,1'}]), '칸.hwpx')
    assert shapes_of(book, '0/3#0:0,1')[2:] == [('다. 평가', '1400'), ('   1) 적는다.', '1100'), ('   2) 나눈다.', '1100')]


@pytest.mark.parametrize('models, why', [('0/1,0/2', "3줄인데 '모양'에는 주소를 2개"), ('0/1,0/2,0/2,0/2', '주소를 4개'), ('0/3', '모양을 찾지 못했습니다'), ('0/1,0/3,0/2', '모양을 찾지 못했습니다')])
def test_models_must_match_the_lines(tmp_path, capsys, models, why):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('나. 운영', 1), p('   2) 걷는다.'), table([['때', '봄']]), p('끝')]])
    with pytest.raises(Problem, match='만들지 않았'):
        run(src, tmp_path, only([{'작업': '넣기', '위치': '0/2', '바꿀': '다. 평가\n1) 적는다.\n2) 나눈다.', '모양': models}]))
    assert why in capsys.readouterr().out


def test_cover_moves_to_the_page_of_the_next_program(tmp_path):
    """표지가 쪽 가운데에 있는 계획서. 표지와 묶음 제목이 다음 사업과 함께 새 쪽으로 가고, 표지만 앞쪽 끝에 남지 않는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), group('1-1', '탐구', '하늘부'), title('1', '별빛 관찰'), p('별을 본다.'), title('2', '구름 기록'), p('적는다.'),
                                    box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), p('부록', 2)]])
    put_on_pages(src, {0, 5, 7, 10})
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/6'}, {'이름': '숲부', '범위': '0/7-0/9'}], '고침': [{'작업': '지우기', '위치': '0/3-0/4'}],
         '사업': [program('1', '별빛 관찰', '하늘부', '0/3-0/4', 제목묶음='0/2'), program('2', '구름 기록', '하늘부', '0/5-0/6', 제목묶음='0/2'), program('3', '숲길 걷기', '숲부', '0/8-0/9')]}
    book, _ = run(src, tmp_path, t)
    assert [text(q) for q in book.tops(0) if q.get('pageBreak') == '1'] == ['하늘부', '숲부', '부록']


# ── 저절로 붙는 번호 ──
@pytest.fixture
def numbered_plan(tmp_path):
    """사업마다, 제목마다 번호 목록이 따로 있는 계획서. '가. 1) 2) 나. 1) 2)' 두 벌이다."""
    lists = [(10, 2), (11, 3), (12, 3), (20, 2), (21, 3), (22, 3)]          # 문단 모양 2~7
    body = [first('앞'), table([['1', '별빛', '담당']], 1), p('목적', para=2), p('별을 본다', para=3), p('달을 본다', para=3), p('방침', para=2), p('밤에 연다', para=4), p('모여서 연다', para=4),
            table([['2', '구름', '담당']], 1), p('목적', para=5), p('구름을 센다', para=6), p('방침', para=5), p('낮에 연다', para=7), p('끝', 2)]
    table_ = {'부서': [], '사업': [{'번호': '1', '이름': '별빛', '부서': '하늘부', '범위': '0/1-0/7'}, {'번호': '2', '이름': '구름', '부서': '하늘부', '범위': '0/8-0/12'}]}
    return write(tmp_path/'번호.hwpx', [body], numbers=lists), table_


def listed(out):
    return [f'{shown} {own_text(q)}' for q, (*_, shown) in counted(out).items()]


def test_numbers_are_counted_as_hangul_counts_them(numbered_plan):
    assert listed(Book(numbered_plan[0])) == ['가. 목적', '1) 별을 본다', '2) 달을 본다', '나. 방침', '1) 밤에 연다', '2) 모여서 연다', '가. 목적', '1) 구름을 센다', '나. 방침', '1) 낮에 연다']


@pytest.mark.parametrize('row, want', [
    ({'작업': '옮기기', '위치': '0/4', '뒤에': '0/10'}, ['가. 목적', '1) 별을 본다', '나. 방침', '1) 밤에 연다', '2) 모여서 연다', '가. 목적', '1) 구름을 센다', '2) 달을 본다', '나. 방침', '1) 낮에 연다']),
    ({'작업': '옮기기', '위치': '0/4', '뒤에': '0/9'}, ['가. 목적', '1) 별을 본다', '나. 방침', '1) 밤에 연다', '2) 모여서 연다', '가. 목적', '1) 달을 본다', '2) 구름을 센다', '나. 방침', '1) 낮에 연다']),
    ({'작업': '옮기기', '위치': '0/5-0/7', '뒤에': '0/12'}, ['가. 목적', '1) 별을 본다', '2) 달을 본다', '가. 목적', '1) 구름을 센다', '나. 방침', '1) 낮에 연다', '다. 방침', '1) 밤에 연다', '2) 모여서 연다']),
    ({'작업': '넣기', '위치': '0/6', '바꿀': '모임을 알린다'}, ['가. 목적', '1) 별을 본다', '2) 달을 본다', '나. 방침', '1) 밤에 연다', '2) 모임을 알린다', '3) 모여서 연다', '가. 목적', '1) 구름을 센다', '나. 방침', '1) 낮에 연다']),
    ({'작업': '넣기', '위치': '0/12', '모양': '0/2,0/3,0/3', '바꿀': '예산\n간식비\n교통비'},
     ['가. 목적', '1) 별을 본다', '2) 달을 본다', '나. 방침', '1) 밤에 연다', '2) 모여서 연다', '가. 목적', '1) 구름을 센다', '나. 방침', '1) 낮에 연다', '다. 예산', '1) 간식비', '2) 교통비']),
    ({'작업': '베끼기', '위치': '0/9-0/10', '뒤에': '0/7'}, ['가. 목적', '1) 별을 본다', '2) 달을 본다', '나. 방침', '1) 밤에 연다', '2) 모여서 연다', '다. 목적', '1) 구름을 센다', '가. 목적', '1) 구름을 센다', '나. 방침', '1) 낮에 연다']),
    ({'작업': '새 사업', '사업': '3', '위치': '0/12', '본문': [['0/8', '3 | 바람 | 담당'], ['0/9', '목적'], ['0/10', '바람을 잰다'], ['0/10', '바람을 적는다'], ['0/9', '방침'], ['0/10', '날마다 한다']]},
     ['가. 목적', '1) 별을 본다', '2) 달을 본다', '나. 방침', '1) 밤에 연다', '2) 모여서 연다', '가. 목적', '1) 구름을 센다', '나. 방침', '1) 낮에 연다', '가. 목적', '1) 바람을 잰다', '2) 바람을 적는다', '나. 방침', '1) 날마다 한다'])])
def test_numbers_follow_the_place_a_text_is_put(numbered_plan, tmp_path, row, want):
    src, t = numbered_plan
    more = [{'번호': '3', '이름': '바람', '부서': '하늘부', '범위': ''}] if row['작업'] == '새 사업' else []
    out, _ = run(src, tmp_path, {**t, '사업': t['사업']+more, '고침': [row]})
    assert listed(out) == want
    shapes = out.head.find('.//'+H+'paraProperties')
    assert [x.get('id') for x in shapes] == [str(i) for i in range(int(shapes.get('itemCnt')))]


def test_a_text_may_land_where_another_was_erased(school, tmp_path):
    """'뒤에'에 적은 문단을 함께 지우면 그 앞에 남은 문단 뒤에 붙인다. 베낄 글의 일부를 지우는 고침은 먼저 하므로 이런 일이 생긴다."""
    row = {'사업': '1-1-1-1', '왜': '협의록'}
    fixes = [{**row, '작업': '베끼기', '위치': '0/5-0/6', '뒤에': '0/8'}, {**row, '작업': '옮기기', '위치': '0/5', '뒤에': '0/6'}, {**row, '작업': '지우기', '위치': '0/6'}]
    out, _ = run(school, tmp_path, {**skeleton(school)[0], '고침': fixes})
    names = [text(q) for q in out.tops(0)]
    assert names[4:10] == ['1-1-1-1별빛 관찰담당', '밤하늘을 관찰한다.', '1-1-1-2구름 기록담당', '구름을 날마다 기록한다.', '밤하늘을 관찰한다.', '숲부']


# ── 네 번째 검토: 옮기기와 번호 ──
def programs_in(tmp_path, *names):
    """번호와 이름만 있는 사업들. 하늘부에 둘, 숲부에 둘이고 앞장에 특색사업이 하나 있다."""
    def title(code, name):
        return table([[code, name, '담당']], 1)

    body = [first('앞'), title('9', '책 읽는 저녁'), p('달마다 읽는다.'), p('함께 나눈다.'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '구름 기록'), p('적는다.'), p('모은다.'),
            box('숲부'), title('3', '숲길 걷기'), p('걷는다.'), title('4', '물놀이'), p('논다.'), p('부록', 2)]
    t = {'부서': [{'이름': '하늘부', '범위': '0/4-0/9'}, {'이름': '숲부', '범위': '0/10-0/14'}], '사업': [
        {'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/5-0/6'}, {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/7-0/9'},
        {'번호': '3', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/11-0/12'}, {'번호': '4', '이름': '물놀이', '부서': '숲부', '범위': '0/13-0/14'}]}
    return write(tmp_path/'사업들.hwpx', [body]), t


def by_department(out, record):
    return {d['이름']: [text(q) for s, lo, hi in spans(d['범위']) for q in out.tops(s)[lo:hi]] for d in record['부서']}


def test_a_line_added_to_moved_text_goes_with_it(tmp_path):
    src, t = programs_in(tmp_path)
    out, record = run(src, tmp_path, {**t, '고침': [{'작업': '옮기기', '위치': '0/1-0/3', '뒤에': '0/9'}, {'작업': '넣기', '위치': '0/2', '바꿀': '올해는 도서관에서 한다.'}]})
    assert by_department(out, record)['하늘부'][-4:] == ['9책 읽는 저녁담당', '달마다 읽는다.', '올해는 도서관에서 한다.', '함께 나눈다.']
    rows = [{'작업': '옮기기', '사업': '2', '위치': '0/7-0/9', '뒤에': '0/12'}, {'작업': '넣기', '사업': '2', '위치': '0/8', '바꿀': '날마다 적는다.'}]
    moving = [{**x, '새부서': '하늘부'} if x['번호'] == '4' else x for x in t['사업']]
    out, record = run(src, tmp_path, {**t, '사업': moving, '고침': rows}, '둘.hwpx')
    assert by_department(out, record) == {'하늘부': ['하늘부', '1별빛 관찰담당', '본다.', '4물놀이담당', '논다.'],
                                          '숲부': ['숲부', '3숲길 걷기담당', '걷는다.', '2구름 기록담당', '적는다.', '날마다 적는다.', '모은다.']}


def test_two_programs_may_trade_places(tmp_path):
    src, t = programs_in(tmp_path)
    out, record = run(src, tmp_path, {**t, '고침': [{'작업': '옮기기', '위치': '0/7-0/9', '뒤에': '0/14'}, {'작업': '옮기기', '위치': '0/13-0/14', '뒤에': '0/9'}]})
    assert by_department(out, record) == {'하늘부': ['하늘부', '1별빛 관찰담당', '본다.', '4물놀이담당', '논다.'], '숲부': ['숲부', '3숲길 걷기담당', '걷는다.', '2구름 기록담당', '적는다.', '모은다.']}


def test_typed_lines_do_not_restart_the_headings_above_them(tmp_path):
    """'가. 나.'는 저절로 붙고 그 아래 '1)'은 손으로 적은 계획서. 손으로 적은 줄은 저보다 큰 제목의 번호를 끊지 않는다."""
    body = [first('앞'), table([['1', '별빛', '담당']], 1), p('목적', para=2), p('1) 별을 본다.'), p('방침', para=2), p('1) 밤에 연다.'), table([['2', '구름', '담당']], 1), p('목적', para=3), p('1) 센다.'), p('끝', 2)]
    src = write(tmp_path/'글.hwpx', [body], numbers=[(10, 2), (20, 2)])
    t = {'부서': [], '사업': [{'번호': '1', '이름': '별빛', '부서': '하늘부', '범위': '0/1-0/5'}, {'번호': '2', '이름': '구름', '부서': '하늘부', '범위': '0/6-0/8'}, {'번호': '3', '이름': '바람', '부서': '하늘부', '범위': ''}]}
    new = {'작업': '새 사업', '사업': '3', '위치': '0/8', '본문': [['0/6', '3 | 바람 | 담당'], *(pair for name in ('목적', '방침', '예산') for pair in (['0/2', name], ['0/3', '1) 잰다.']))]}
    out, _ = run(src, tmp_path, {**t, '고침': [new, {'작업': '넣기', '위치': '0/5', '모양': '0/2,0/3', '바꿀': '예산\n1) 간식비'}]})
    assert listed(out) == ['가. 목적', '나. 방침', '다. 예산', '가. 목적', '가. 목적', '나. 방침', '다. 예산']


def test_numbered_cells_of_a_copied_table_keep_counting(tmp_path):
    rows = table([[p('봄', para=2), '걷기'], [p('여름', para=2), '보기'], [p('가을', para=2), '적기']])
    src = write(tmp_path/'글.hwpx', [[first('앞'), rows, p('사이'), p('끝')]], numbers=[(10, 0)])
    out, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '베끼기', '위치': '0/1', '뒤에': '0/2'}]})
    assert listed(out) == ['1. 봄', '2. 여름', '3. 가을']*2


def test_names_side_by_side_in_a_footnote(tmp_path):
    """각주 한 줄에 바꿀 이름이 둘 있어도 되고, '빼고'에 적은 자리는 각주까지 그대로 둔다."""
    def noted(body, note):
        return p(raw=f'<hp:t>{body}</hp:t><hp:ctrl><hp:footNote number="1"><hp:subList>{p(note)}</hp:subList></hp:footNote></hp:ctrl>')

    src = write(tmp_path/'글.hwpx', [[first('앞'), noted('상담을 한다.', '생활부와 연구부가 함께 적는다.'), noted('2010년 생활부를 두었다.', '그때 생활부는 두 명이었다.')]])
    fixes = [{'작업': '모두 바꾸기', '위치': '전체', '빼고': '0/2', '지금': a, '바꿀': b} for a, b in (('생활부', '생활안전부'), ('연구부', '교육연구부'))]
    out, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': fixes})
    assert [''.join(q.itertext()) for q in out.tops(0)[1:]] == ['상담을 한다.생활안전부와 교육연구부가 함께 적는다.', '2010년 생활부를 두었다.그때 생활부는 두 명이었다.']


def test_a_memo_leaves_with_the_refused_program(tmp_path):
    src, t = programs_in(tmp_path)
    t['사업'].append({'번호': '5', '이름': '바람 재기', '부서': '숲부', '범위': ''})
    t['고침'] = [{'작업': '바꾸기', '위치': '0/6', '지금': '본다', '바꿀': '날마다 본다', '확인': '승인'}, {'작업': '새 사업', '사업': '5', '위치': '숲부', '본문': [['0/11', '5 | 바람 재기 | 담당'], ['0/12', '바람을 잰다.']], '확인': '제외'},
               {'작업': '메모', '사업': '5', '위치': '5', '지금': '바람', '바꿀': '몇 명인가요?', '확인': '승인'}]
    out, _ = run(src, tmp_path, t, everything=False)
    assert [text(q) for q in out.tops(0)][6] == '날마다 본다.'


def test_the_text_a_tool_filled_in_is_never_called_wrong(tmp_path):
    """표 뒤에 글이 이어지는 문단이 든 긴 글. 비워 둔 '지금'은 도구가 채우고, 그 글로 저를 막지 않는다."""
    mixed = p(raw=tbl([['때', '할 일'], ['봄', '책을 고른다']])+'<hp:t>표 아래에 이어 적은 글이다.</hp:t>')
    src = write(tmp_path/'글.hwpx', [[first('앞'), mixed, *(p(f'{n}째 주에는 서로 다른 책을 읽고 생각을 나누며 기록장에 적는다.') for n in range(60)), p('끝')]])
    for work in ('지우기', '베끼기', '옮기기'):
        t = {'부서': [], '정할것': [], '사업': [], '고침': [{'작업': work, '위치': '0/1-0/60', '뒤에': '0/62', '왜': '협의록', '갈래': '학교'}]}
        sheet.before_change(t, Book(src))
        assert '…(모두' in t['고침'][0]['지금'] and not apply.apply(Book(src), t, True)[1]

