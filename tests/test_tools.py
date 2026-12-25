import ast
import copy
import datetime as dt
import gc
import io
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import time
import tokenize
import weakref
import zipfile
from unittest.mock import MagicMock

import pymupdf as fitz
from lxml import etree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
import pytest

from conftest import box, first, p, picture, table, tbl, write
import apply
import hwp
import lines
from hwpx import H, P, Book, Problem, blank, cell_text, cells_of, char_heights, clip, outer_tables, own_text, resolve, save_clip, tables_of, text
import import_tables
import outline
import proof
import restyle
import split
import table as sheet
import weekly
import year
from test_core import run, skeleton


def dump(path, value):
    if not isinstance(value.get('사업') if isinstance(value, dict) else [], list) or isinstance(value, dict) and '사업' not in value:      # 판정 파일의 고침에는 갈래가 꼭 있어야 한다
        for r in value.get('고침') or []:
            isinstance(r, dict) and r.setdefault('갈래', '오류')
    path.write_text(json.dumps(value, ensure_ascii=False), encoding='utf-8')
    return path


@pytest.fixture
def plan_pdf(tmp_path):
    doc = fitz.open()
    for words in ('cover', 'Star watching three times a year', 'Forest walk'):
        doc.new_page().insert_text((72, 72), words)
    doc.save(tmp_path/'주요업무.pdf')
    return tmp_path/'주요업무.pdf'


def filled(school):
    t, _ = skeleton(school)
    for x in t['사업']:
        x.update(판정='그대로')
    return t


# ── 사업표 검사 ──
def test_good_table_passes_and_makes_a_workbook(school, plan_pdf, tmp_path):
    t = filled(school)
    t['사업'][0].update(판정='고치기', 이유='횟수가 늘었다')
    t['고침'] = [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '왜': '횟수가 늘었다',
                '쪽': 2, '원문': 'three times a year', '중요': '꼭', '확인': ''}]
    t['정할것'] = [{'물음': '언제 하나', '추천': '4월', '이유': '날씨', '부서': '하늘부'}]
    src, out = dump(tmp_path/'표.json', t), tmp_path/'표.xlsx'
    sheet.main([str(src), str(school), str(plan_pdf), str(out)])
    wb = load_workbook(out)
    assert [(ws.title, ws.sheet_state) for ws in wb] == [(s, 'visible') for s in ('0 부서별로 한눈에', '1 정할 것', '2 옮기거나 새로 넣을 사업', '3 고칠 문장', '4 사업 전체', '5 앞쪽 표와 날짜')]+[('처음 값', 'hidden')]
    rows = {c.value: c.column for c in wb['3 고칠 문장'][1]}
    wb['3 고칠 문장'].cell(2, rows['확인']).value = '승인'
    wb['1 정할 것'].cell(2, 6).value = '5월로'
    wb.save(out)
    sheet.main([str(src), '--marks', str(out)])
    back = json.loads(src.read_text(encoding='utf-8'))
    assert back['고침'][0]['확인'] == '승인' and back['정할것'][0]['답'] == '5월로'


EXAMPLE = Path(__file__).parents[1]/'examples'/'판정.json'


def with_example(school, tmp_path):
    """가상 계획서의 뼈대에 예시 판정 파일을 합친 사업표."""
    path = dump(tmp_path/'사업표.json', skeleton(school)[0])
    sheet.main([str(path), '--merge', str(EXAMPLE)])
    return path


def test_example_table_really_works(school, tmp_path, capsys):
    """스킬에 넣은 예시가 도구와 어긋나지 않게, 가상 계획서에 실제로 넣어 본다."""
    example = with_example(school, tmp_path)
    doc = fitz.open()
    for words in ('cover', '별빛 관찰을 연 3회 운영\n천체투영관 무료 관람 지원(4월 신청)\n숲길 걷기를 숲길 산책으로 바꾸어 운영\n기상청 앱을 활용한 구름 관찰 권장'):
        doc.new_page().insert_text((72, 72), words, fontname='korea')
    doc.save(tmp_path/'주요업무.pdf')
    sheet.main([str(example), str(school), str(tmp_path/'주요업무.pdf'), str(tmp_path/'사업표.xlsx')])
    out = capsys.readouterr().out
    assert '고쳐야' not in out and '살펴볼' not in out, out
    book, record = run(school, tmp_path, json.loads(example.read_text(encoding='utf-8')))
    names = [text(q) for q in book.tops(0)]
    at = names.index('돌봄부')
    assert [re.sub(r'\s', '', s) for s in names[at+1:at+4]] == ['수업이끝난뒤에도안전하게배우고쉬게한다.', '3-1-1-1저녁돌봄담당확인', '희망학생에게저녁돌봄을운영한다.']
    assert [d['이름'] for d in record['부서']] == ['하늘부', '숲부', '돌봄부'] and '우천 시에는 실내에서 걷는다.' in names
    table_ = json.loads(example.read_text(encoding='utf-8'))
    rest = json.loads(EXAMPLE.read_text(encoding='utf-8'))['_나머지 작업은 이렇게 적는다']
    assert {r['작업'] for r in rest+table_['고침']} == set(apply.ORDER)        # 예시에 빠진 작업이 없다
    for n, r in enumerate(rest):
        _, record = run(school, tmp_path, {**table_, '고침': [r]}, f'하나씩{n}.hwpx')
        assert len(record['고침']) == 1


def test_example_of_joining_two_programs_works(school, plan_pdf, tmp_path, capsys):
    """예시대로 적으면 내용은 남는 사업으로 가고, 없어지는 사업은 엑셀의 '합치거나 없앨 사업'에 실린다."""
    both = json.loads(EXAMPLE.read_text(encoding='utf-8'))['_두 사업을 합칠 때는 이렇게 적는다']
    t = filled(school)
    for x in t['사업']:
        x.update(both['사업'].get(x['번호'], {}))
    src = dump(tmp_path/'표.json', {**t, '고침': both['고침'], '정할것': both['정할것']})
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    out = capsys.readouterr().out
    assert '고쳐야' not in out and "'합치기'" not in out, out
    assert load_workbook(tmp_path/'표.xlsx')['2-2 합치거나 없앨 사업']['A2'].value == '1-1-2-1'
    book, record = run(school, tmp_path, json.loads(src.read_text(encoding='utf-8')))
    whole = [' '.join(text(q).split()) for q in book.tops(0)]
    assert '걸으며 나무에 이름표를 단다.' in whole and not any('1-1-2-1' in s for s in whole) and [x['번호'] for x in record['합친사업']] == ['1-1-2-1']


def test_marks_survive_sorting_in_excel(school, plan_pdf, tmp_path):
    t = filled(school)
    t['고침'] = [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '왜': '늘었다', '중요': '권장'},
               {'사업': '2-1-1-1', '작업': '바꾸기', '위치': '0/12', '지금': '걷는다', '바꿀': '뛴다', '왜': '틀렸다', '중요': '꼭'}]
    t['정할것'] = [{'물음': '첫째', '부서': ''}, {'물음': '둘째', '부서': ''}]
    src, out = dump(tmp_path/'표.json', t), tmp_path/'표.xlsx'
    sheet.main([str(src), str(school), str(plan_pdf), str(out)])
    wb = load_workbook(out)
    fixes, asks = wb['3 고칠 문장'], wb['1 정할 것']
    assert [fixes.cell(r, 2).value for r in (2, 3)] == ['꼭', '권장']          # 급한 것이 위로 온다
    assert [fixes.cell(r, 6).value for r in (2, 3)] == ['숲길을 걷는다.', '연 2회 운영한다.']      # 어느 줄인지 알아볼 수 있다
    fixes.cell(2, 13).value, fixes.cell(3, 13).value = '승인', '제외'
    asks['A2'], asks['C2'], asks['F2'], asks['A3'], asks['C3'], asks['F3'] = 2, '둘째', '나', 1, '첫째', '가'
    wb.save(out)
    sheet.main([str(src), '--marks', str(out)])
    back = json.loads(src.read_text(encoding='utf-8'))
    assert [r['확인'] for r in back['고침']] == ['제외', '승인'] and [q['답'] for q in back['정할것']] == ['가', '나']
    sheet.main([str(src), '--ok', '전부,고침1'])                 # 그 뒤 대화로 받은 승인이
    for cell in (fixes['M2'], fixes['M3']):
        cell.value = None
    fixes['I2'] = '천천히 뛴다'                                 # 예전 엑셀의 빈칸 때문에 지워지지 않고, 선생님이 고친 글은 옮긴다
    wb.save(out)
    sheet.main([str(src), '--marks', str(out)])
    back = json.loads(src.read_text(encoding='utf-8'))
    assert [(r['확인'], r['바꿀']) for r in back['고침']] == [('승인', '연 3회'), ('승인', '천천히 뛴다')]


@pytest.mark.parametrize('change, message', [
    ({'쪽': 3}, '3쪽이 아니라 2쪽'), ({'원문': 'nowhere'}, '주요업무에 없습니다'), ({'지금': '없는 글'}, '찾지 못했'), ({'왜': ''}, '왜 바꾸는지'),
    ({'바꿀': '연 2회'}, '같습니다')])
def test_weak_evidence_stops(school, plan_pdf, tmp_path, capsys, change, message):
    t = filled(school)
    t['고침'] = [{'작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '왜': '늘었다', '쪽': 2, '원문': 'three times', **change}]
    with pytest.raises(Problem):
        sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
    assert message in capsys.readouterr().out


def test_parts_are_merged_once(school, tmp_path, capsys):
    t, _ = skeleton(school)
    src = dump(tmp_path/'표.json', t)
    fix = {'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '왜': '늘었다'}
    dump(tmp_path/'판정1.json', {'사업': {'1-1-1-1': {'판정': '고치기', '이유': '늘었다'}, '1-1-1-2': {'판정': '그대로'}}, '고침': [fix],
                               '정할것': [{'물음': '언제 하나?'}]})
    dump(tmp_path/'판정2.json', {'사업': {'2-1-1-1': {'판정': '그대로'}}, '고침': [fix], '정할것': [{'물음': '언제  하나?'}]})
    sheet.main([str(src), '--merge', str(tmp_path/'판정*.json')])
    assert '아직 판정이 없는 사업 1개: 1-1-2-1' in capsys.readouterr().out
    back = json.loads(src.read_text(encoding='utf-8'))
    assert len(back['고침']) == len(back['정할것']) == 1 and back['사업'][0]['판정'] == '고치기' and back['사업'][0]['범위'].startswith('0/')
    with pytest.raises(Problem, match='사업표에 없습니다'):
        sheet.main([str(src), '--merge', str(dump(tmp_path/'판정3.json', {'사업': {'9-9': {'판정': '그대로'}}}))])


def test_spoken_approval(school, tmp_path):
    t = filled(school)
    t['사업'][1].update(판정='옮기기', 새부서='숲부', 이유='실제 담당')
    t['고침'] = [{'작업': '바꾸기', '위치': '0/6', '지금': 'ㄱ', '바꿀': 'ㄴ', '왜': 'ㄷ', '중요': m} for m in ('꼭', '권장', '꼭')]
    src = dump(tmp_path/'표.json', t)

    def marks(*words):
        sheet.main([str(src), *words])
        back = json.loads(src.read_text(encoding='utf-8'))
        return [r.get('확인') for r in back['고침']]+[back['사업'][1]['확인']]
    assert marks('--ok', '꼭') == ['승인', None, '승인', '']
    assert marks('--ok', '전부', '--no', '고침2-3,사업1-1-1-2') == ['승인', '제외', '제외', '제외']
    with pytest.raises(Problem, match='고침은 1부터 3까지'):
        marks('--ok', '고침9')


def test_moved_program_name_left_elsewhere_is_reported(school, plan_pdf, tmp_path, capsys):
    t = filled(school)
    t['사업'][0].update(판정='옮기기', 새부서='숲부', 이유='실제 담당이 숲부다')
    sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
    assert '[0/1#0:1,0] 별빛 관찰' in capsys.readouterr().out
    t['고침'] = [{'작업': '칸', '위치': '0/1#0:1,0', '바꿀': '별빛 관찰(숲부)', '왜': '부서가 바뀌었다'}]
    sheet.main([str(dump(tmp_path/'표2.json', t)), str(school), str(plan_pdf)])
    assert '다른 곳' not in capsys.readouterr().out                    # 이미 고치기로 한 자리는 다시 알리지 않는다


def test_checks_look_at_the_finished_document(school, plan_pdf, tmp_path, capsys):
    t = filled(school)
    t['사업'][0].update(판정='고치기', 이유='담당은 정할 것으로 넘긴다')
    t['고침'] = [{'사업': '1-1-1-1', '작업': '지우기', '위치': '0/5-0/6', '왜': '겹친다'},                      # 다른 곳에 없는 글
               {'사업': '2-1-1-1', '작업': '바꾸기', '위치': '0/11', '지금': '숲길 걷기', '바꿀': '숲길 산책', '왜': '이름'},
               {'사업': '1-1-2-1', '작업': '바꾸기', '위치': '0/16', '지금': '이름표', '바꿀': '설명판', '왜': '이름'}]
    sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
    out = capsys.readouterr().out
    assert "정할것 목록에 이 사업이 없습니다" in out and '아주 사라지는 글이 있는 고침 1건' in out and "'설명판를'" in out


@pytest.mark.parametrize('old, new, dates', [
    ('2027. 3. 6.(금)', '2027. 3. 5.(금)', True), ('일시: 5월 4일(월) 강당', '일시: 5월 3일(월) 강당', True), ('2026학년도 계획', '2027학년도 계획', True),
    ('연 2회 운영', '연 3회 운영', False), ('3월 2일 입학식', '3월 2일 시업식', False), ('15시간', '17시간', False),
    ('4월 1회, 9월 1회 운영', '4월 2회, 9월 2회 운영', False), ('6월 20명', '6월 30명', False), ('5월 3차시', '5월 4차시', False), ('주 1.5시간', '주 2.5시간', False), ('4월 3학년', '4월 4학년', False),
    ('3.2부터 3.5까지', '3.3부터 3.6까지', True), ('4/5, 9. 6(월)', '4/6, 9. 7(화)', True)])
def test_date_changes_are_told_from_content(old, new, dates):
    assert all(sheet.only_dates({'작업': job, '지금': old, '바꿀': new}) is dates for job in ('바꾸기', '모두 바꾸기'))


@pytest.mark.parametrize('args, says', [
    (['table.py', '없는.json', '--ok', '전부'], '파일이나 폴더가 없습니다. 없는.json'),
    (['table.py', '깨진.json', '--ok', '전부'], '깨진.json 2줄 근처'),
    (['outline.py', '가짜.hwpx'], 'HWPX가 아닙니다'),
    (['outline.py', '계획서.hwp'], 'hwp.py convert')])
def test_common_mistakes_get_plain_advice(tmp_path, args, says):
    (tmp_path/'깨진.json').write_text('{"사업": [],\n "고침": [}', encoding='utf-8')
    (tmp_path/'가짜.hwpx').write_text('HWP')
    env = {k: v for k, v in os.environ.items() if k not in ('PYTHONUTF8', 'PYTHONIOENCODING')}
    done = subprocess.run([sys.executable, '-B', Path(sheet.__file__).with_name(args[0]), *args[1:]], cwd=tmp_path, capture_output=True, env=env)
    out = done.stderr.decode('utf-8')
    assert done.returncode == 1 and out.startswith('멈춤: ') and says in out and 'Traceback' not in out


def test_reading_only_the_first_lines_is_not_an_error(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞')]+[p(f'{n}번째 줄을 길게 적는다. '*20) for n in range(400)]])
    run_ = subprocess.Popen([sys.executable, '-B', Path(sheet.__file__).with_name('outline.py'), str(src), '--show', '0/0-0/400'], stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    run_.stdout.read(50)
    run_.stdout.close()
    assert b'Error' not in run_.stderr.read() and run_.wait() == 0


def test_task_names_come_from_the_contents_page(school, tmp_path, capsys):
    contents = [f'{code} \x07{name}\n{n}' for n, (code, name) in enumerate([
        ('1-1', '배움을 넓히는 교육'), ('1-1-1', '별빛 관찰 확대'), ('1-1-2', '구름 기록 지원'), ('1-2', '몸을 움직이는 교육'), ('1-2-1', '숲길 걷기 확대')], 3)]
    doc = fitz.open()
    doc.new_page().insert_text((72, 72), '\n'.join(contents), fontname='korea')
    doc.new_page().insert_text((72, 72), '별빛 관찰을 연 3회 운영\n공약 9-9-9\n1-2-1 숲과\n1-1-1 하늘과\n1-1-1 별과\n1-1-2 구름과\n1-1-2 비과', fontname='korea')
    doc.save(tmp_path/'주요업무.pdf')
    _, tasks = sheet.read_pdf(tmp_path/'주요업무.pdf')
    assert {k: v.strip('\x07') for k, v in tasks.items()} == {
        '1-1': '배움을 넓히는 교육', '1-1-1': '별빛 관찰 확대', '1-1-2': '구름 기록 지원', '1-2': '몸을 움직이는 교육', '1-2-1': '숲길 걷기 확대'}
    t = {'사업': [{'번호': '가', '이름': '가', '부서': d, '과제': ['1-1-1']+['7-7-7']*(d == '하늘부')} for d in ('하늘부', '숲부', '물부', '숲부')]}
    full = skeleton(school)[0]
    full['사업'][0].update(과제=['1-1-1'], 판정='그대로')
    sheet.workbook(full, tmp_path/'표.xlsx', tasks)
    rows = [[c.value or '' for c in r] for r in load_workbook(tmp_path/'표.xlsx')['6 서울교육 과제별'].iter_rows(min_row=2)]
    assert [r[0] for r in rows] == ['1-1-1', '1-1-2', '1-2-1'] and full['사업'][0]['이름'] in rows[0][2] and not rows[1][2]
    (wrong, spread), left = sheet.by_task(t, tasks), ' '.join(sheet.homeless(t, tasks))
    assert '1-1-1 별빛 관찰 확대' in spread and '부서 3곳' in spread and '하늘부, 숲부, 물부' in spread
    assert '가(7-7-7)' in wrong and '1-1-2' in left and '숲길 걷기 확대' in left and '1-1-1' not in left and '몸을 움직이는' not in left
    assert not sheet.by_task({'사업': [{'번호': '가', '이름': '가', '부서': '하늘부', '과제': ['1-1-1']}]}, {})


def test_unknown_program_labels_matter_only_inside_a_program(school, plan_pdf, tmp_path, capsys):
    t, _ = skeleton(school)
    for x in t['사업']:
        x['판정'] = '그대로'
    why = {'왜': '어긋나 있다', '중요': '꼭', '확인': ''}
    t['고침'] = [{'사업': '실천계획표', '작업': '칸', '위치': '0/1#0:1,1', '바꿀': '7', **why},             # 앞쪽 표
                {'사업': '9-9-9-9', '작업': '지우기', '위치': '0/5-0/5', **why}, {'사업': '없는 사업', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', **why}]
    sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
    assert '목록에 없는 고침 2건: 2, 3' in capsys.readouterr().out


def test_summary_by_department_adds_up(school, tmp_path):
    t = json.loads(with_example(school, tmp_path).read_text(encoding='utf-8'))
    rows = {r[0]: r[1:] for r in sheet.by_dept(t)}
    assert rows['하늘부'][:5] == [2, 1, 0, 0, 1] and rows['숲부'][:5] == [2, 0, 1, 0, 3] and rows['돌봄부'][:5] == [0, 0, 0, 1, 1]
    assert rows['합계'][:5] == [4, 1, 1, 1, 5] and rows['합계'][5] == sum(r['작업'] not in ('메모', '참고') for r in t['고침']) and rows['돌봄부'][6] == 2          # 물음 하나와 메모 하나. test_summary_by_department_adds_up


def test_loose_ends_are_listed():
    t = {'부서': [], '정할것': [{'물음': '몇 명인가? 언제인가? 누가 하나?'}], '사업': [
        {'번호': '1', '이름': '방송 동아리', '부서': '하늘부', '담당': '지원팀', '판정': '그대로', '이유': ''},
        {'번호': '2', '이름': '별빛 관찰', '부서': '하늘부', '담당': '하늘부 부장', '판정': '그대로', '의견': '늘리자', '이유': ''}],
         '고침': [{'사업': '3', '작업': '바꾸기', '지금': '연간 6시간 한다', '바꿀': '5학년이 17차시 한다', '원문': '초5 17차시 이상'}]}
    out = ' / '.join(sheet.loose_ends(t))
    assert all(w in out for w in ('지원팀가 하늘부에 1개(1)', '정할것도 없는 사업', '결정이 여럿', '6시간', '1(17차시)'))


def test_new_department_missing_from_lists(tmp_path, plan_pdf, capsys):
    names = ['하늘부', '숲부', '바다부', '들판부']
    rows = [first(), p('부서: '+', '.join(names))]
    for n in names:
        rows += [box(n), box(f'{n} 이야기 나누기', 1), p(f'{n}가 맡은 일을 적는다.')]
    path = write(tmp_path/'a.hwpx', [rows])
    book = Book(path)
    groups, _ = outline.shapes(book)
    kinds = {k[2]: n for n, (k, _) in enumerate(groups, 1)}
    t, _ = outline.parse_map(book, groups, [f'부서={kinds[24]}', f'사업={kinds[14]}'], None)
    for x in t['사업']:
        x.update(판정='그대로')
    t['부서'].append({'이름': '돌봄부', '표지': '0/2', '뒤에': '들판부'})
    sheet.main([str(dump(tmp_path/'표.json', t)), str(path), str(plan_pdf)])
    assert "[0/1] 부서를 늘어놓은 곳에 새 부서 '돌봄부'" in capsys.readouterr().out


def test_other_departments_hear_about_themselves(school, tmp_path):
    t = filled(school)
    t['고침'] = [{'사업': '1-1-1-1', '작업': '넣기', '위치': '0/6', '바꿀': '숲부와 함께 걷는다.', '왜': '연계'}]
    t['정할것'] = [{'물음': '언제 하나', '부서': '숲부', '답': '4월'}, {'물음': '몇 명인가', '부서': '숲부'}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    rows = [[c.value for c in r] for r in load_workbook(tmp_path/'부서'/'숲부'/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2)]
    assert [r[0] for r in rows] == ['답해 주세요', '다른 부서 계획에 우리 부서가 적힘', '이렇게 정함'] and rows[2][4] == '4월'


def test_department_report_shows_what_was_removed(school, tmp_path):
    t = filled(school)
    t['고침'] = [{'사업': '1-1-1-1', '작업': '지우기', '위치': '0/6', '왜': '끝난 일'}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    row = [c.value for c in load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx')['바뀐 문장'][2]]
    assert [row[1], row[3]] == ['글 뺌', '연 2회 운영한다.']


# ── 읽기 파일 ──
def test_plan_is_poured_into_readable_files(school, tmp_path):
    src = dump(tmp_path/'표.json', filled(school))
    outline.main([str(school), '--table', str(src), '--read', str(tmp_path/'읽기')])
    files = sorted(f.name for f in (tmp_path/'읽기').iterdir())
    assert files == ['01 하늘부.txt', '02 숲부.txt']
    words = (tmp_path/'읽기'/'01 하늘부.txt').read_text(encoding='utf-8')
    assert '── 1-1-1-1 별빛 관찰 (0/' in words and '[0/6] ' in words and words.startswith('── 하늘부 앞쪽')
    assert not any(line.endswith('] ') or line.endswith(']') for line in words.split('\n'))        # 빈 줄은 뺀다


def test_other_papers_are_read_without_blank_lines(tmp_path):
    src = write(tmp_path/'협의록.hwpx', [[first('앞'), p('숲길을 더 걷자.'), p(''), table([['물음', '답'], ['언제', '봄']]), p('끝')]])
    outline.main([str(src), '--read', str(tmp_path/'읽기')])
    lines_ = next((tmp_path/'읽기').glob('*.txt')).read_text(encoding='utf-8').split('\n')
    assert all(lines_) and len(lines_) == 5


def test_long_text_is_cut_at_line_ends(tmp_path, capsys):
    outline.pour(tmp_path, '글', ['가\n'*40, '나\n'*10, '다'*30], limit=50)
    parts = [f.read_text(encoding='utf-8') for f in sorted(tmp_path.glob('글*.txt'))]
    assert all(len(s) <= 52 for s in parts) and ''.join(parts).replace('\n', '') == '가'*40+'나'*10+'다'*30


def test_cells_are_shown_with_addresses(tmp_path, capsys):
    path = write(tmp_path/'a.hwpx', [[first(), table([['계절', '달'], ['봄', '3월'], [None, '4월']], spans={(1, 0): 2})]])
    outline.main([str(path), '--show', '0/1#0'])
    assert '0/1#0:2,1  4월' in capsys.readouterr().out
    outline.main([str(path), '--show', '0/1#0:1'])
    assert capsys.readouterr().out.split('\n')[:2] == ['0/1#0:1,0 (아래로 2줄 합침)  봄', '0/1#0:1,1  3월']


# ── 부서 파일 ──
def test_split_writes_file_changes_and_guide(school, tmp_path):
    t = filled(school)
    t['사업'][0].update(판정='옮기기', 새부서='숲부', 이유='실제 담당')
    t['고침'] = [{'사업': '2-1-1-1', '작업': '바꾸기', '위치': '0/12', '지금': '걷는다', '바꿀': '뛴다', '왜': '까닭', '쪽': 3, '원문': '근거'}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서'), '--deadline', '1.15.(금)'])
    folder = tmp_path/'부서'/'숲부'
    wb = load_workbook(folder/'바뀐 내용.xlsx')
    assert [c.value or '' for c in wb['바뀐 문장'][2]][:7] == ['2-1-1-1 숲길 걷기', '문장 고침', '', '숲길을 걷는다.', '숲길을 뛴다.', '까닭', 3]      # 문장 전체
    assert wb['옮긴 사업']['C2'].value == '별빛 관찰'
    assert '1.15.(금)까지' in (folder/'안내.txt').read_text(encoding='utf-8-sig')
    whole = ' '.join(text(q) for q in Book(folder/'숲부.hwpx').tops(0))
    assert '별빛 관찰' in whole and '구름 기록' not in whole
    assert '별빛 관찰' not in ' '.join(text(q) for q in Book(tmp_path/'부서'/'하늘부'/'하늘부.hwpx').tops(0))


# ── 연도 ──
@pytest.mark.parametrize('before, raw, after, want', [
    ('', '2030', '학년도 운영', '+1'), ('제', '2030', '-33호', '그대로'), ('', '2019', '년 표창', '그대로'), ('', '2029', '학년도', '정하기'),
    ('', '2030', '. 3. 4.(월)', '날짜 확인'), ('', '2035', '년까지', '정하기'), ('', '2030', '학년도 학교평가 결과', '정하기')])
def test_year_suggestions(before, raw, after, want):
    assert year.suggest(raw, before, after, 2030) == want


def test_two_years_in_one_sentence_keep_the_text(tmp_path):
    """요일 붙은 날짜와 학년도가 한 문장에 있으면 뒤쪽 글이 말없이 지워지던 일이 있었다."""
    lines = ['2030학년도 1학기 시업식 : 2030. 3. 4.(월) 강당', '2030. 4. 1.(월) ~ 2030. 4. 5.(금) 상담 주간']
    src = write(tmp_path/'a.hwpx', [[first(), *map(p, lines)]])
    plan, out = tmp_path/'연도.json', tmp_path/'b.hwpx'
    for job in (['scan', str(src), str(plan), '--from', '2030'], ['accept', str(plan)], ['apply', str(src), str(plan), str(out)]):
        year.main(job)
    assert [own_text(q) for q in Book(out).tops(0)[1:]] == [s.replace('2030', '2031') for s in lines]


@pytest.mark.parametrize('line', ['11.23-2030.2.26. 방학', '1.2030학년도 계획', '´30. 3월 시작', '30년 3월 개학'])
def test_unclear_years_are_asked(tmp_path, line):
    src, plan = write(tmp_path/'a.hwpx', [[first(), p(line)]]), tmp_path/'연도.json'
    year.main(['scan', str(src), str(plan), '--from', '2030'])
    assert [r['제안'] for r in json.loads(plan.read_text(encoding='utf-8'))['연도']] == ['정하기']


def test_year_refuses_until_everything_is_decided(tmp_path):
    split_run = '<hp:t>2</hp:t></hp:run><hp:run charPrIDRef="1"><hp:t>030학년도 운영</hp:t>'
    src = write(tmp_path/'a.hwpx', [[first(), p(raw=split_run), p('2029학년도 기록'), p('2030. 3. 4.(월) 시작')]])
    plan, out = tmp_path/'연도.json', tmp_path/'b.hwpx'
    year.main(['scan', str(src), str(plan), '--from', '2030'])
    year.main(['accept', str(plan)])
    with pytest.raises(Problem, match='정하지 않은'):
        year.main(['apply', str(src), str(plan), str(out)])
    assert not out.exists()
    rows = json.loads(plan.read_text(encoding='utf-8'))
    next(r for r in rows['연도'] if r['연도'] == '2029')['할일'] = '그대로'
    year.main(['apply', str(src), str(dump(plan, rows)), str(out)])
    body = Book(out).tops(0)
    assert [own_text(q) for q in body[1:]] == ['2031학년도 운영', '2029학년도 기록', '2031. 3. 4.(월) 시작']
    assert [r.get('charPrIDRef') for r in body[1].findall(P+'run')] == ['0', '1']      # 나뉜 글자 모양을 지킨다


# ── 계산으로 찾는 오류 ──
@pytest.mark.parametrize('line, want', [
    ('2027.6.8.(월) ~ 6.12.(금)', '2027.6.7.(월) ~ 6.11.(금)'),                 # 연도까지 붙여 쓴 기간
    ('3.30.(월)~4.03(금)', '3.29.(월)~4.02(금)'), ('3.23.(월)~27.(금)', '3.22.(월)~26.(금)'),
    ('3.31.(화)~4.1.(수)', '3.30.(화)~3.31.(수)'), ('6.7.(월)~6.11.(목)', '6.7.(월)~6.11.(금)'),       # 한쪽만 틀리면 요일을 고친다
    ('6.14.(월)~6.26.(금)', '6.14.(월)~6.25.(금)'), ('6.15.(월)~6.18.(금)', '6.14.(월)~6.18.(금)'),       # 월~금 일정이면 날짜를 고친다
    ('12.27.(월)~12.31.(목)', '12.27.(월)~12.31.(금)'), ('7.5.(월)~7.31.(금)', '7.5.(월)~7.31.(토)'),       # 말일은 날짜가 맞다
    ('10.9.(금)', '10.9.(토)'),                                                     # 날짜가 정해진 공휴일
    ('9월 7일 월요일', '9월 6일 월요일'), ('상담주간 8.31.~9.4.', '8.30.~9.3.'), ('3. 9.~3. 13., 9. 7.~9. 11.', '3. 8.~3. 12., 9. 6.~9. 10.')])           # 요일이 없어도 작년에 월~금 한 주였으면 그 주로
def test_dates_are_fixed_as_one_piece(line, want):
    found = proof.judge(line, line, 2027, lambda day: False)
    fixes = [x for x in found if '고침' in x['판정']]
    assert fixes and not [x for x in found if x['판정'] == '물음']
    assert next(iter(proof.dates(FakeBook(line), 2027, lambda day: False, None)))[3] in want


@pytest.mark.parametrize('line, why', [
    ('졸업식 2028. 1. 7.(목)', '학사일정에서 확인'), ('회의 5.6.(수)', '쉬는 날'), ('6.31.(수)', '달력에 없는'),
    ('9월 6일(금)', '무엇이 맞는지'), ('2027.9.7.(화)~9.2.(목)', '처음이 끝보다 늦다'),
    ('9.7.(화)~9.9.(수)', '무엇이 맞는지'), ('9.6.(월)~9.18.(목)', '무엇이 맞는지'),       # 어느 쪽이 틀렸는지 알 수 없는 기간
    ('상담 8.31.~9.5.', '작년과 같은 요일로 옮기면 8. 30.~9. 4.'), ('캠프 9.6.~9.11.(월~금)', '요일이 없는 기간'), ('권한 2027. 3. 1.~2027. 2. 28.', '처음이 끝보다 늦다')])
def test_dates_that_people_must_decide(line, why):
    rows = list(proof.dates(FakeBook(line), 2027, lambda day: (day.month, day.day) == (5, 5), None))
    assert rows and all(r[5] for r in rows) and why in rows[0][4]


@pytest.mark.parametrize('line', ['개교기념 재량휴업 5.5.(수)', '작년 실적 2026. 9. 7.(월) ~ 9. 11.(금)', '여름방학 7.24.~8.16.', '7.5.(월)~7.9.(금)',
                                  '23주 9.5.~9.11.', '15주 7.5.~7.11.', '운영 기간 2027. 3. 2.(화)~2028. 2. 25.(금), 신입생은 3월 4일(목)부터'])
def test_right_dates_are_left_alone(line):
    assert not list(proof.dates(FakeBook(line), 2027, lambda day: (day.month, day.day) == (5, 5), None))


class FakeBook:
    """문단 하나짜리 문서."""
    def __init__(self, line):
        self.p = ET.Element(P+'p')
        ET.SubElement(ET.SubElement(self.p, P+'run'), P+'t').text = line
        self.sections = {0: None}

    def tops(self, sec):
        return [self.p]


def test_same_date_twice_in_a_cell_can_still_be_applied(tmp_path):
    cell = p('1회 6.15.(화) 강당')+p('2회 6.16.(수) 교실, 보강 6.15.(화)')
    src = write(tmp_path/'a.hwpx', [[first(), table([['회의', cell]])]])
    plan = dump(tmp_path/'표.json', {'부서': [], '사업': [], '고침': [], '정할것': []})
    proof.main([str(src), '--year', '2028', '--add', str(plan)])
    out, _ = run(src, tmp_path, json.loads(plan.read_text(encoding='utf-8')))
    assert cell_text(resolve(out, '0/1#0:0,1')[2]) == '1회 6.13.(화) 강당 / 2회 6.14.(수) 교실, 보강 6.13.(화)'


def test_formulas_in_many_shapes(tmp_path):
    rows = [['간식', '1,000원*20명=', '25,000원'], ['인쇄', '2,000원*3권\n=7,000원\n풀 500원*2개=1,000원', ''], ['수수료', '100,000원*3%', '3,000원'],
            ['강사', '3백만원*2회', '6,000,000원']]
    book = Book(write(tmp_path/'a.hwpx', [[first(), table([[a, ''.join(p(s) for s in b.split('\n')), c] for a, b, c in rows])]]))
    assert [(r[0], r[2], r[3]) for r in proof.sums(book, None)] == [
        ('0/1#0:0,2', '25,000원', '1,000원*20명 = 20,000인데 25,000원'), ('0/1#0:1,1', '7,000원', '2,000원*3권 = 6,000인데 7,000원')]


def test_totals_and_products(tmp_path):
    rows = [['항목', '산출식', '금액'], ['책', '10,000원*3권', '30,000원'], ['간식', '1,000원*20명', '25,000원'], ['합계', '', '50,000원']]
    classes = [['교사', '1학년', '계'], ['가', '과학 3×4', '18'], ['나', '영어 3×6', '23'], ['계', '', '41']]
    book = Book(write(tmp_path/'a.hwpx', [[first(), table(rows), table(classes)]]))
    assert [r[0] for r in proof.sums(book, None)] == ['0/1#0:2,2']         # 시수표의 곱셈은 돈이 아니다
    assert [(r[0], r[2]) for r in proof.totals(book, None)] == [('0/1#0:3,2', '50,000원')]


def test_weekday_and_day_off(tmp_path, capsys):
    rows = [first(), p('일시 : 2027. 3. 6.(금)'), p('회의 5.14.(목)'), table([['1학기', '3.26(목)/4.9.(목)']]), p('맞음 2027. 3. 5.(금)'),
            table([['간식', '1,000원*20명', '25,000원']])]
    src = write(tmp_path/'a.hwpx', [rows])
    plan = dump(tmp_path/'표.json', {'부서': [], '사업': [], '고침': [], '정할것': []})
    proof.main([str(src), '--year', '2027', '--off', str(dump(tmp_path/'off.json', ['2027-05-13'])), '--add', str(plan)])
    t = json.loads(plan.read_text(encoding='utf-8'))
    assert [(r['위치'], r['바꿀']) for r in t['고침'] if r['작업'] == '바꾸기'] == [
        ('0/1', '2027. 3. 5.(금)'), ('0/3#0:0,1', '3.25(목)/4.8.(목)')]
    # 셈만으로 못 정하는 것은 정할것에 몰아넣지 않고 그 자리에 메모로 묻는다
    assert [(r['위치'], r['지금']) for r in t['고침'] if r['작업'] == '메모'] == [('0/2', '5.14.(목)'), ('0/5#0:0,2', '25,000원')] and not t['정할것']
    book, _ = run(src, tmp_path, t)
    assert cell_text(resolve(book, '0/3#0:0,1')[2]) == '3.25(목)/4.8.(목)' and len(list(book.sections[0].iter(P+'fieldBegin'))) == 2


def test_hours_in_the_table_and_in_the_text(tmp_path, capsys):
    rows = [['주제', '시간', '1학년', '2학년', '3학년', '4학년']]+[[name, f'연 {n}시간 이상', *'0112'] for name, n in (
        ('통일교육', 5), ('아동학대 예방', 4), ('교통안전', 11), ('보건교육', 16), ('다문화교육', 2), ('흡연 예방', 3))]
    src = write(tmp_path/'a.hwpx', [[first(), table(rows), p('아동학대 예방교육을 연 8시간 이상 한다.'), p('통일교육은 5시간 이상으로 한다.'), p('교직원 흡연 예방 연수 2시간'),
                                     p('인성교육 3차시와 교육 환경 9시간'), table([['보건교육', '한 학년에 17차시를 둔다.']]),
                                     table([[f'{w} 8시간', '글', '글', '글'] for w in ('통일교육', '아동학대', '교통안전', '다문화교육', '흡연 예방')])]])
    assert [(w, len(body)) for w, _, body in proof.hours(Book(src))] == [
        ('통일', 1), ('아동학대', 2), ('교통안전', 1), ('보건교육', 1), ('다문화', 1), ('흡연', 1)]        # 설명만 적힌 표는 본문처럼 견준다
    proof.main([str(src), '--year', '2027'])
    out = capsys.readouterr().out
    assert '아동학대: 시수표 [0/1#0:2]' in out and '[0/2] 아동학대 예방교육을 연 8시간' in out and '[0/6#0:0] 보건교육 한 학년에 17차시' in out


def test_arithmetic():
    assert proof.product('250,000원*2회') == 500000
    assert proof.product('5,9천원*200명') == 1180000
    assert proof.product('강사비 35,000원×2시간×3학급') == 210000
    assert proof.product('3학년*4반 운영') is None or proof.product('2,000원') is None


# ── 서식, 표 가져오기, 한글 도구의 계산 ──
def test_restyle_needs_a_font_the_document_has(tmp_path):
    src = write(tmp_path/'a.hwpx', [[first(), p('본문'), table([['작은 글']])]])
    args = ['--range', '0/1-0/2', '--body', '11', '--table', '9', '--line', '160', '--table-line', '130']
    with pytest.raises(Problem, match='글꼴 목록에'):
        restyle.main([str(src), str(tmp_path/'b.hwpx'), '--font', '없는체', *args])
    restyle.main([str(src), str(tmp_path/'c.hwpx'), '--font', '표체', *args])
    book = Book(tmp_path/'c.hwpx')
    size = {c.get('id'): c.get('height') for c in book.head.iter('{http://www.hancom.co.kr/hwpml/2011/head}charPr')}
    run_ = next(r for r in outer_tables(book.tops(0)[2])[0].iter(P+'run'))
    assert size[run_.get('charPrIDRef')] == '900'


def test_imported_table_brings_its_own_picture(tmp_path):
    write(tmp_path/'평가서.hwpx', [[first(), table([[picture('image1'), '결과']])]])
    src = write(tmp_path/'계획.hwpx', [[first(), p('제목'), table([['옛 표']])]])
    cfg = dump(tmp_path/'가져오기.json', {'작업': [{'자리': '0/2#0', '문서': '평가서.hwpx', '표': 0}]})
    import_tables.main([str(src), str(tmp_path/'새.hwpx'), str(cfg)])
    book = Book(tmp_path/'새.hwpx')
    ref = next(e.get('binaryItemIDRef') for e in book.tops(0)[2].iter() if e.get('binaryItemIDRef'))
    assert ref == 'image2' and 'BinData/image2.png' in book.data and '결과' in text(book.tops(0)[2])


@pytest.mark.skipif(sys.version_info < (3, 12), reason='3.12부터 f문자열을 조각으로 나눠 볼 수 있다')
def test_scripts_start_on_older_python():
    """f문자열 안에서 바깥과 같은 따옴표를 또 쓰면 3.11까지는 도구가 시작도 못 한다."""
    for f in sorted((Path(__file__).parents[1]).glob('*/*.py')):
        ast.parse(f.read_text(encoding='utf-8'), feature_version=(3, 10))
        quotes = []
        for t in tokenize.generate_tokens(io.StringIO(f.read_text(encoding='utf-8')).readline):
            mark = re.match(r'[A-Za-z]*("""|\'\'\'|"|\')', t.string)
            if t.type == tokenize.FSTRING_START:
                assert mark[1] not in quotes, f'{f.name}:{t.start[0]}'
                quotes.append(mark[1])
            elif t.type == tokenize.FSTRING_END:
                quotes.pop()
            elif t.type == tokenize.STRING and quotes:
                assert mark[1] not in quotes and '\\' not in t.string, f'{f.name}:{t.start[0]}'


def test_page_numbers():
    assert hwp.numbers('1,3-5') == [1, 3, 4, 5]


def test_only_newly_tight_cells_are_reported():
    before = {'tight': {(0, 1, '0', 0, 0): (300, '원래 좁은 칸')}}
    after = {'tight': {(0, 2, '0', 0, 0): (300, '원래 좁은 칸'), (0, 3, '0', 0, 1): (900, '길어진 제목')}}
    assert [v[1] for v in hwp.new_tight(after, before).values()] == ['길어진 제목']


# ── 주별 시수표 ──
def make_weeks(tmp_path, days=(4, 5)):
    wb = Workbook()
    ws = wb.active
    ws.title = '주별'
    ws.append(['학기', '월', '주', '기간', '수업일', '1학년', '행사'])
    ws.append(['1학기', '3월', 1, '3.10. ~ 3.14.', days[0], 20, '봄맞이'])
    ws.append([None, '3월', 2, '3.17. ~ 3.21.', days[1], 25, ''])
    ws.append(['1학기 계', None, None, None, sum(days), 45, None])
    wb.save(tmp_path/'일정.xlsx')
    head = ['월', '주', '월', '화', '수', '목', '금', '토', '일수', '시수', '월계', '행사']
    rows = [head, ['2', '9'] + ['']*10, ['', '10'] + ['']*10, ['계', ''] + ['']*10]
    src = write(tmp_path/'a.hwpx', [[first(), table(rows)]])
    cfg = {'sheet': '주별', 'first_row': 2, 'grades': 1, 'start': '2031-03-10', 'end': '2031-03-21', 'sem2_start': '2031-08-20',
           'vacations': [], 'off': ['2031-03-12'], 'columns': {'month': 0, 'week': 1, 'day0': 2, 'grade0': 8, 'month_days': 10, 'event': 11},
           'tables': [{'at': '0/1#0', 'sem': 1, 'header_rows': 1, 'tmpl_start': 1, 'tmpl_cont': 2, 'total_rows': [3], 'total_labels': ['1학기 계']}]}
    return src, tmp_path/'일정.xlsx', cfg


def test_weekly_table_is_rebuilt(tmp_path):
    src, xlsx, cfg = make_weeks(tmp_path)
    weekly.main([str(src), str(tmp_path/'b.hwpx'), str(xlsx), str(dump(tmp_path/'c.json', cfg))])
    grid = {k: cell_text(v) for k, v in cells_of(resolve(Book(tmp_path/'b.hwpx'), '0/1#0')[1]).items()}
    assert (grid[1, 0], grid[1, 10], grid[1, 2], grid[2, 1], grid[3, 9], grid[1, 11]) == ('3', '9', '10', '2', '45', '봄맞이')


def test_weekly_stops_when_calendar_and_sheet_differ(tmp_path):
    src, xlsx, cfg = make_weeks(tmp_path)
    with pytest.raises(Problem, match='달력으로는 5일'):
        weekly.main([str(src), str(tmp_path/'b.hwpx'), str(xlsx), str(dump(tmp_path/'c.json', {**cfg, 'off': []}))])


def test_weekly_skips_vacation_but_not_a_missing_week(tmp_path):
    src, xlsx, cfg = make_weeks(tmp_path)
    wb = load_workbook(xlsx)
    wb['주별']['B3'], wb['주별']['D3'] = '4월', '3.31. ~ 4.4.'      # 두 주 사이가 방학이다
    wb.save(xlsx)
    cfg['end'] = '2031-04-04'

    def go(name, **more):
        weekly.main([str(src), str(tmp_path/f'{name}.hwpx'), str(xlsx), str(dump(tmp_path/f'{name}.json', {**cfg, **more}))])
    go('방학', vacations=[['2031-03-15', '2031-03-30']])
    with pytest.raises(Problem, match='다음 주가 빠졌'):
        go('빠짐')
    with pytest.raises(Problem, match='주를 더하면'):            # 첫 주를 건너뛰고 읽은 경우
        go('첫주', vacations=[['2031-03-15', '2031-03-30']], first_row=3)


def test_weekly_marks_days_off(tmp_path):
    src, xlsx, cfg = make_weeks(tmp_path)
    book = Book(src)
    for (r, c), tc in cells_of(resolve(book, '0/1#0')[1]).items():
        if c == 7 and r in (1, 2):
            tc.set('borderFillIDRef', '9')                   # 작년 표의 토요일 칸은 회색이다
    book.save(tmp_path/'회색.hwpx')
    weekly.main([str(tmp_path/'회색.hwpx'), str(tmp_path/'b.hwpx'), str(xlsx), str(dump(tmp_path/'c.json', cfg))])
    grid = cells_of(resolve(Book(tmp_path/'b.hwpx'), '0/1#0')[1])
    assert [grid[1, c].get('borderFillIDRef') for c in range(2, 8)] == ['1', '1', '9', '1', '1', '9']      # 3.12.(수)가 휴업일


def test_imported_tables_keep_order_and_bullets(tmp_path):
    write(tmp_path/'평가서.hwpx', [[first(), table([[p('첫째', para=1)]]), table([['둘째']])]])
    src = write(tmp_path/'계획.hwpx', [[first(), p('제목'), p('끝')]])
    cfg = dump(tmp_path/'가져오기.json', {'작업': [{'뒤에': '0/1', '문서': '평가서.hwpx', '표': n} for n in (0, 1)]})
    import_tables.main([str(src), str(tmp_path/'새.hwpx'), str(cfg)])
    book = Book(tmp_path/'새.hwpx')
    assert [text(q) for q in book.tops(0)] == ['', '제목', '첫째', '둘째', '끝']
    inner = next(q for q in book.tops(0)[2].iter(P+'p') if own_text(q))
    mark = book.head.find('.//'+H+'paraProperties')[int(inner.get('paraPrIDRef'))].find(H+'heading')
    assert mark.get('type') == 'NUMBER' and mark.get('idRef') == '2'              # 자동 번호 목록까지 따라온다


# ── 도움말 ──
@pytest.mark.parametrize('tool', [hwp, import_tables, proof, restyle, split, sheet, weekly, year])
def test_help_is_readable(tool, capsys):
    with pytest.raises(SystemExit) as stop:
        tool.main(['--help'])
    assert stop.value.code == 0 and 'python' in capsys.readouterr().out


# ── 부서와 사업 찾기의 예외 ──
def test_only_colliding_codes_get_a_department_name():
    def names(codes):
        rows = [{'번호': c, '부서': d} for c, d in codes]
        outline.name_codes(rows)
        return [r['번호'] for r in rows]

    many = [(f'1-1-1-{n}', '하늘부') for n in range(1, 10)]
    assert names(many+[('2-3-2-1', '하늘부'), ('2-3-2-1', '숲부')])[-3:] == ['1-1-1-9', '하늘부 2-3-2-1', '숲부 2-3-2-1']
    assert names([('1', '하늘부'), ('2', '하늘부'), ('1', '숲부'), ('2', '숲부'), ('3', '숲부')]) == ['하늘부 1', '하늘부 2', '숲부 1', '숲부 2', '숲부 3']
    assert names([('', '하늘부'), ('', '숲부')]) == ['하늘부 1', '숲부 1']


def plan_with_covers(path):
    """표지 위에 그림이 먼저 오고, 부서 끝에 MEMO 쪽이 있고, 표지 글이 긴 계획서."""
    title = [table([[f'{n}', name, '담당']], 1) for n, name in ((1, '별빛 관찰'), (2, '구름 기록'), (3, '숲길 걷기'))]
    body = [first('앞'), box('01 하늘부'), title[0], p('본다.'), title[1], p('적는다.'), box('MEMO'), p(''), picture('image1'), p('02 숲부 과제명 실행 방법 담당자 쪽 이름 여럿', 2),
            title[2], p('걷는다.'), p('부록', 2)]
    book = Book(write(path, [body]))
    for i, q in enumerate(book.tops(0)):
        q.find(P+'linesegarray/'+P+'lineseg').set('vertpos', '0' if i in (0, 1, 6, 8) else str(1000*(i+1)))
    path.unlink()
    book.save(path)
    return book


def test_cover_picture_and_memo_page(tmp_path):
    book = plan_with_covers(tmp_path/'글.hwpx')
    groups, _ = outline.shapes(book)
    titles_ = next(n for n, (k, v) in enumerate(groups, 1) if any(t.startswith('1') and '별빛' in t for *_, t in v))
    t, _ = outline.parse_map(book, groups, ['부서=0/1,0/9', f'사업={titles_}', '끝=0/12'], None)
    assert [(x['이름'], x['범위']) for x in t['부서']] == [('하늘부', '0/1-0/7'), ('숲부', '0/8-0/11')]          # 그림부터가 숲부의 쪽
    assert [(x['이름'], x['부서'], x['범위']) for x in t['사업']] == [('별빛 관찰', '하늘부', '0/2-0/3'), ('구름 기록', '하늘부', '0/4-0/5'), ('숲길 걷기', '숲부', '0/10-0/11')]
    t['부서'].append({'이름': '물부', '표지': '0/8', '뒤에': '숲부'})             # 그림에서 시작하는 표지로도 새 부서를 만든다
    t['사업'][0]['새부서'] = '물부'
    out, record = run(tmp_path/'글.hwpx', tmp_path, t)
    tops = [text(q) for q in out.tops(0)]
    at = next(i for i, s in enumerate(tops) if s.startswith('02 물부'))
    assert out.tops(0)[at-1].find(P+'run/'+P+'pic') is not None and '별빛 관찰' in tops[at+1]
    t, _ = outline.parse_map(book, groups, ['부서=0/1,0/9:나무부', f'사업={titles_}', '빼기=0/4', '끝=0/12'], None)
    assert [x['이름'] for x in t['사업']] == ['별빛 관찰', '숲길 걷기'] and t['부서'][1]['이름'] == '나무부' and t['사업'][0]['범위'] == '0/2-0/5'


def test_unlisted_names_are_read_by_column(tmp_path):
    """과제명 열의 글 조각은 사업이 아니다. 사업 이름이 늘어선 열에서만 빠진 이름을 찾는다."""
    listed = table([['과제', '사업', '담당']]+[[a, b, '하늘부'] for a, b in (('탐구하는', '별빛 관찰'), ('학교를 위한', '구름 기록'), ('즐거운 배움', '숲길 걷기'), ('자라는 우리', '달빛 산책'))])
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), listed]+[q for n in ('별빛 관찰', '구름 기록', '숲길 걷기') for q in (table([[n, '담당']], 1), p('한다.'))]]))
    t = {'부서': [], '사업': [{'번호': '', '이름': n, '부서': '하늘부', '범위': f'0/{i}-0/{i+1}'} for n, i in (('별빛 관찰', 2), ('구름 기록', 4), ('숲길 걷기', 6))]}
    assert outline.unlisted(book, t) == ['[0/1] 달빛산책']


def test_reading_other_school_files(school, plan_pdf, tmp_path, capsys):
    wb = Workbook()
    wb.active.title = '주관식'
    wb.active.append(['번호', '의견'])
    wb.active.append([1, '비 오는 날 활동이\n필요하다'])
    wb.save(tmp_path/'설문.xlsx')
    outline.main([str(tmp_path/'설문.xlsx')])
    assert '2: 1 | 비 오는 날 활동이 필요하다' in capsys.readouterr().out
    outline.main([str(tmp_path/'설문.xlsx'), '--read', str(tmp_path/'읽기')])
    outline.main([str(school), '--read', str(tmp_path/'읽기')])
    assert {f.name for f in (tmp_path/'읽기').iterdir()} == {'설문.txt', '계획서 0.txt'}
    capsys.readouterr()
    outline.main([str(school), '--tables', '3'])
    out = capsys.readouterr().out
    assert '[0/13] 3줄, 칸 너비 33·33·33%  구분 | 시기 | 횟수' in out and '0/4' not in out       # 한 줄짜리 제목 표는 본보기가 못 된다


# ── 판정을 다시 합치기, 후보 매듭짓기, 부서 엑셀 ──
def test_merging_again_replaces_what_came_from_that_file(school, tmp_path, capsys):
    t = filled(school)
    src = dump(tmp_path/'표.json', t)
    row = {'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '왜': '늘었다', '중요': '꼭'}
    first_, other = dump(tmp_path/'01 하늘부.json', {'고침': [row, {**row, '지금': '운영한다', '바꿀': '연다'}], '정할것': [{'물음': '언제 하나', '부서': ''}]}), dump(
        tmp_path/'02 숲부.json', {'고침': [{**row, '사업': '2-1-1-1', '위치': '0/12', '지금': '숲길을', '바꿀': '오솔길을'}]})
    sheet.main([str(src), '--merge', str(first_), str(other)])
    sheet.main([str(src), '--ok', '전부'])
    dump(first_, {'고침': [row], '정할것': [{'물음': '언제 하나', '부서': ''}]})       # 고침 하나를 빼고 다시 합친다
    sheet.main([str(src), '--merge', str(first_)])
    t = json.loads(src.read_text(encoding='utf-8'))
    assert sorted((r['지금'], r['확인']) for r in t['고침']) == [('숲길을', '승인'), ('연 2회', '승인')] and len(t['정할것']) == 1


def test_candidates_must_be_settled(school, plan_pdf, tmp_path, capsys):
    t = filled(school)
    same = '별을 보고 구름을 적고 숲길을 걸으며 하루를 돌아보는 활동을 달마다 한 번씩 한다. 학년마다 장소와 시간을 다르게 정하고 보호자에게 미리 알린다.'
    book = Book(school)
    for i in (5, 12):
        book.tops(0)[i].find(P+'run/'+P+'t').text = same
    school.unlink()
    book.save(school)
    src = dump(tmp_path/'표.json', t)
    outline.main([str(school), '--table', str(src), '--overlap'])
    kept = json.loads(src.read_text(encoding='utf-8'))
    assert len(kept['살필것']) == 1 and '1-1-1-1' in kept['살필것'][0]['무엇'] and '2-1-1-1' in kept['살필것'][0]['무엇']
    sheet.main([str(src), str(school), str(plan_pdf)])
    assert '결정이 빈 살필것 1건' in capsys.readouterr().out
    kept['살필것'][0]['결정'] = '두기로 함: 학년이 다르다'
    dump(src, kept)
    outline.main([str(school), '--table', str(src), '--overlap'])             # 다시 돌려도 적은 결정은 남는다
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    assert '결정이 빈' not in capsys.readouterr().out and load_workbook(tmp_path/'표.xlsx')['2-1 살핀 것']['D2'].value == '두기로 함: 학년이 다르다'


def test_claimed_moves_and_repeated_text_are_checked(tmp_path):
    line = '모둠마다 관찰 일지를 적어 학기 말에 함께 나눈다.'
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('상담 결과를 부서끼리 함께 살핀다.'), p(line), p('다음 글'), p(line)]])
    t = {'부서': [], '사업': [], '정할것': [], '고침': [{'작업': '지우기', '위치': '0/1', '왜': '다른 사업으로 옮김'},
                                              {'작업': '바꾸기', '위치': '0/2', '지금': '모둠마다 관찰 일지를 적어 학기 말에 함께 나눈다', '바꿀': '모둠마다 관찰 일지를 적어 달마다 발표한다', '왜': '바뀌었다'}]}
    out = ' / '.join(sheet.verify(t, Book(src), [], {})[1])
    assert "'왜'에는 옮겼거나 합쳤다고 적었는데" in out and '고침 1: "상담 결과를 부서끼리' in out
    assert '고침 2: 고친 글과 똑같은 글이 다른 곳에도' in out and '[0/4]' in out


def test_department_workbook_is_easy_to_read(school, tmp_path):
    t, _ = skeleton(school)
    row = {'사업': '1-1-1-1', '왜': '까닭', '중요': '권장', '확인': ''}
    t['사업'][1]['새부서'] = '숲부'
    t['고침'] = [{**row, '작업': '바꾸기', '위치': '0/5', '지금': '밤하늘', '바꿀': '새벽하늘'}, {**row, '작업': '바꾸기', '위치': '0/5', '지금': '관찰한다', '바꿀': '살핀다', '왜': '또 다른 까닭'},
               {**row, '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '중요': '꼭'}, {**row, '작업': '메모', '위치': '0/6', '지금': '운영', '바꿀': '몇 학년인가요?'},
               {'사업': '', '작업': '칸', '위치': '0/1#0:1,1', '바꿀': '하늘부', '왜': '표를 맞춤', '중요': '꼭'}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서'), '--dates-later'])
    wb = load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx')
    rows = [[c.value or '' for c in r] for r in wb['바뀐 문장'].iter_rows(min_row=2)]
    assert [(r[3], r[4]) for r in rows] == [('연 2회 운영한다.', '연 3회 운영한다.'), ('밤하늘을 관찰한다.', '새벽하늘을 살핀다.')] and rows[1][5] == '까닭\n또 다른 까닭'
    asks = [[c.value or '' for c in r] for r in wb['확인할 것'].iter_rows(min_row=2)]
    assert [r[0] for r in asks] == ['한글 파일의 메모'] and '몇 학년인가요?' in asks[0][1]            # 앞쪽 표의 부서 칸은 알리지 않는다
    came = [[c.value or '' for c in r] for r in load_workbook(tmp_path/'부서'/'숲부'/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2)]
    assert came[0][0] == '옮겨 온 사업' and '담당 이름' in came[0][1]
    guide = (tmp_path/'부서'/'하늘부'/'안내.txt').read_text(encoding='utf-8-sig')
    assert '바뀐 문장 2건' in guide and '나중에 한꺼번에' in guide and '돌려주세요' not in guide


def test_tips_reach_the_department_without_touching_the_plan(school, plan_pdf, tmp_path):
    t = filled(school)
    t['사업'][0].update(새부서='숲부', 판정='옮기기', 이유='담당이 다르다')
    t['고침'] = [{'사업': '1-1-1-1', '작업': '참고', '위치': '', '바꿀': '체험 버스를 신청할 수 있다.', '왜': '쓸 수 있는 지원', '쪽': 2, '원문': 'three times a year', '확인': ''},
               {'사업': '2-1-1-1', '작업': '지우기', '위치': '0/12', '왜': '끝난 활동', '중요': '권장', '확인': ''}]
    src = dump(tmp_path/'표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    wb = load_workbook(tmp_path/'표.xlsx')
    assert wb['7 부서에 알릴 참고']['B2'].value == '숲부' and wb['3 고칠 문장'].max_row == 2 and wb['3 고칠 문장']['H2'].value == '숲길을 걷는다.'      # 지울 글이 보인다
    sheet.main([str(src), '--ok', '사업1-1-1-1'])
    book, record = run(school, tmp_path, json.loads(src.read_text(encoding='utf-8')), everything=False)
    assert '숲길을 걷는다.' in [text(q) for q in book.tops(0)] and [r['작업'] for r in record['고침']] == ['참고']       # 승인하지 않은 지우기는 빠지고 참고는 실린다
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    assert load_workbook(tmp_path/'부서'/'숲부'/'바뀐 내용.xlsx')['참고할 지원']['B2'].value == '체험 버스를 신청할 수 있다.'
    assert '참고할 지원' in (tmp_path/'부서'/'숲부'/'안내.txt').read_text(encoding='utf-8-sig')


def test_programs_outside_the_departments_are_reported(tmp_path, capsys):
    names = [('1', '별빛 관찰'), ('2', '구름 기록'), ('3', '숲길 걷기')]
    body = [first('앞'), table([['9', '책 읽는 학교', '담당']], 1), p('책을 읽는다.'), box('하늘부')]+[q for c, n in names for q in (table([[c, n, '담당']], 1), p('한다.'))]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    t = {'부서': [{'이름': '하늘부', '범위': '0/3-0/9'}], '사업': [{'번호': c, '이름': n, '부서': '하늘부', '범위': f'0/{4+2*k}-0/{5+2*k}'} for k, (c, n) in enumerate(names)]}
    assert [s.split(']')[0] for s in outline.outside(book, t)] == ['[0/1']


def test_too_many_edits_and_outdated_words():
    old = [{'번호': f'1-1-1-{n}', '이름': name, '부서': '하늘부', '범위': f'0/{n}-0/{n}', '과제': ['1-1-2'], '제목묶음': '0/0'} for n, name in enumerate(['정보통신윤리교육', '독서교육 운영']+['사업']*20, 1)]
    row = {'작업': '바꾸기', '위치': '0/1', '지금': 'ㄱ', '바꿀': 'ㄴ', '왜': '', '중요': '꼭'}
    t = {'사업': old, '고침': [{**row, '사업': x['번호']} for x in old]*2}
    assert '22개 가운데 22개' in sheet.too_much(t)[0] and '44건이 \'꼭\'' in sheet.too_much(t)[1]
    assert not sheet.too_much({'사업': old, '고침': [{**row, '사업': old[0]['번호']}]})
    assert [w.split(':')[0] for w in sheet.old_words(t, ['디지털시민성교육과독서교육을한다'], {})] == ['1-1-1-1 정보통신윤리교육']


def test_new_programs_are_shown_and_approved_with_the_moves(school, plan_pdf, tmp_path, capsys):
    t = filled(school)
    t['사업'].append({'번호': '9', '이름': '달빛 산책', '부서': '숲부', '범위': '', '담당': '', '과제': [], '판정': '새로 넣기', '새부서': '', '이유': '자리가 없다', '의견': '', '확인': ''})
    t['고침'] = [{'사업': '9', '작업': '새 사업', '위치': '숲부', '본문': [['0/4', '9 | 달빛 산책 | 담당'], ['0/5', '걷는다.']], '왜': '자리가 없다', '중요': '꼭', '확인': ''},
               {'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회 운영한다', '바꿀': '신청을 검토한다', '왜': '늘었다', '중요': '권장', '확인': ''}]
    src, out = dump(tmp_path/'표.json', t), tmp_path/'표.xlsx'
    sheet.main([str(src), str(school), str(plan_pdf), str(out)])
    said = capsys.readouterr().out
    assert '새로 넣는 사업은 부서에 일을 주는 결정' in said and "'검토한다'고 적는 고침 1건(2)" in said
    wb = load_workbook(out)
    ws = wb['2 옮기거나 새로 넣을 사업']
    assert [c.value for c in ws[2]][:4] == ['9', '달빛 산책', '(새 사업)', '숲부']
    ws['G2'] = '승인'
    wb.save(out)
    sheet.main([str(src), '--marks', str(out)])
    assert [r['확인'] for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == ['승인', '']


def test_only_newly_blank_pages_are_reported(monkeypatch, tmp_path, capsys):
    def look(pages):
        return dict(pages=pages, tight={}, lengths={}, breaks={}, clipped={}, torn={}, tables=1, kept=1, last=True, cut='')

    full = [f'{n}쪽의 글이 가득 차 있어서 마흔 글자를 넘는다고 치자. 그러니 거의 빈 쪽이 아니다. 정말로 {n}쪽이다.' for n in range(6)]
    old, new = [full[0], '', full[1], full[2]], [full[3], '', full[4], '', full[2], '두 줄']
    monkeypatch.setattr(hwp, 'both', lambda a, *_: (look(new), look(old)))
    monkeypatch.setattr(hwp, 'squeezed', lambda path: {})
    src = write(tmp_path/'글.hwpx', [[first('앞')]])
    hwp.main(['check', str(src), '--before', str(src)])
    out = capsys.readouterr().out
    assert '거의 빈 쪽이 새로 2개' in out and out.count('글 없음') == 1 and '6쪽(두 줄)' in out
    notes = {'사업': [], '고침': [{'순번': 7, '작업': '바꾸기', '위치': '0/0', '바꿀': '2쪽의 글이 가득 차'}, {'순번': 8, '작업': '메모', '위치': '0/0', '바꿀': '2쪽의 글이 가득 차'}]}
    dump(src.with_suffix('.기록.json'), notes)
    hwp.main(['check', str(src), '--before', str(src)])
    out = capsys.readouterr().out
    assert '6쪽(두 줄, 고침 7)' in out and '고침 8' not in out            # 바로 앞 쪽에서 바뀐 고침이 줄을 늘렸을 수 있다


def test_page_pulling_shrinks_blanks_and_gives_up_cleanly(school):
    """한글 대신 정해 둔 길이로 시험한다. 당겨진 사업만 비율이 남는다."""
    was = {k: hwp.Length(1, 0, 0, 1760, n) for n, k in enumerate('가나다')}
    now = {'가': hwp.Length(2, 1000, 5000, 1760, 0), '나': hwp.Length(2, 1000, 5000, 1760, 2), '다': hwp.Length(2, 9000, 0, 1760, 4)}
    seen = []

    def measure(ratios):
        seen.append(dict(ratios))
        return {**now, '가': was['가']}

    pulled = hwp.pull(now, was, measure)
    assert pulled == {'가': .8}
    assert seen == [{'가': .8, '나': .8}, {'가': .8, '나': .49}, {'가': .8, '나': hwp.LEAST}]      # 고르게 줄여 보고, 모자라면 다시 셈해 보고, 끝까지 줄여 본다
    says = hwp.grown(hwp.longer({**now, '가': was['가']}, was), now, {'나': '이름', '다': '긴 사업'}, True)
    assert '1줄을 줄이면' in says[0] and '6줄을 줄이면' in says[1]
    book = Book(school)
    for i in (5, 12):
        book.tops(0)[i].find(P+'run/'+P+'t').text = ''
    hwp.shrink_blanks(book, {'가': '0/4-0/6', '나': '0/11-0/13'}, pulled)
    sizes = {c.get('id'): c.get('height') for c in book.head.iter(H+'charPr')}
    assert [sizes[book.tops(0)[i].find(P+'run').get('charPrIDRef')] for i in (5, 6, 12)] == ['880', '1100', '1100']


def test_new_marks_in_the_plan_must_be_looked_at(tmp_path):
    doc = fitz.open()
    pages = ['1-1 배움\n3\n1-1-1 별빛 관찰 확대\n3\n1-1-2 구름 기록 지원\n4\n1-1-3 숲길 걷기\n5\n1-1-4 달빛 산책\n6', '별빛 관찰 확대\n1-1-1\n– 망원경 나눔 활동 운영\n신규\n– 유치원 별빛 놀이 운영\n신규',
             '별빛 관찰 확대\n– 별자리 지도 만들기 활동 신규', '구름 기록 지원\n– 구름 사진 모으기 활동 신규', '숲길 걷기', '달빛 산책']
    for s in pages:
        doc.new_page().insert_text((72, 72), s, fontname='korea')
    doc.save(tmp_path/'주요업무.pdf')
    flat, tasks = sheet.read_pdf(tmp_path/'주요업무.pdf')
    assert sheet.task_pages(flat, tasks) == {'1-1-1': (2, 3), '1-1-2': (4, 4), '1-1-3': (5, 5), '1-1-4': (6, 7)}
    t = {'사업': [{'번호': '1', '이름': '별빛', '부서': '하늘부', '과제': ['1-1-1']}], '정할것': [], '살필것': [], '고침': []}
    said = sheet.unused_news(t, flat, tasks)[0]
    assert '2쪽 – 망원경 나눔 활동 운영' in said and '3쪽 – 별자리 지도' in said and '구름' not in said and '유치원' not in said      # 잇지 않은 과제와 유치원 것은 뺀다
    t['고침'] = [{'원문': '망원경 나눔 활동 운영', '바꿀': ''}, {'작업': '참고', '바꿀': '별자리 지도 만들기 활동이 있다'}]
    assert not sheet.unused_news(t, flat, tasks)


def test_sentences_that_do_not_belong_in_a_plan(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('1) 관찰을 한다.'), p('   가) 망원경을 쓴다.'), p('2) 기록을 한다.'), p('3) 발표를 한다.')]])
    row = {'사업': '', '왜': '까닭', '중요': '권장'}
    t = {'부서': [], '사업': [], '정할것': [], '고침': [
        {**row, '작업': '넣기', '위치': '0/1', '바꿀': '1-1) 달을 본다.'}, {**row, '작업': '넣기', '위치': '0/3', '바꿀': '따로 있던 활동을 합쳐 적는다.'},
        {**row, '작업': '넣기', '위치': '0/4', '바꿀': '별빛 교재로 수업을 운영한다.', '원문': '별빛 교재 개발·보급', '쪽': ''}]}
    out = ' / '.join(sheet.verify(t, Book(src), [], {})[1])
    assert '고침 1: 0/1 바로 뒤에는 그 아래 항목이' in out and '고침 2: 본문이 아니라 작업 설명' in out and "고침 3: 교육청이 앞으로" in out
    assert '고침 2: 0/3' not in out


def test_scattered_work_is_asked_once_and_told_to_the_departments(school, tmp_path):
    t, _ = skeleton(school)
    for x in t['사업'][:3]:
        x.update(담당='업무지원팀(실무사)', 이유='하는 일이 같다')
    assert "'업무지원팀'이(가) 실제로 맡은 사업 3개가 하늘부 2개, 숲부 1개에" in ' '.join(sheet.loose_ends(t))
    t['정할것'] = [{'물음': '업무지원팀의 사업을 어느 부서에 둘까요?', '추천': '지금 자리에 둔다', '이유': '', '부서': '하늘부', '답': '추천대로'}]
    assert '실제로 맡은 사업' not in ' '.join(sheet.loose_ends(t))
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    rows = [[c.value or '' for c in r] for r in load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2)]
    assert [r[0] for r in rows] == ['실제 담당이 다름', '이렇게 정함'] and rows[1][4] == '지금 자리에 둔다'         # '추천대로'만 적으면 무엇인지 모른다
    assert '별빛 관찰' in rows[0][1] and '구름 기록' in rows[0][1]         # 같은 곳이 맡은 사업은 한 줄에 모은다


def test_task_codes_in_front_tables(tmp_path, capsys):
    rows = [['사업', '과제', '부서'], ['별빛 관찰', '2-1-7', '하늘부'], ['구름 기록 활동', '2-1-9', '하늘부'], ['비 오는 날', '3-1-1', '숲부']]
    src = write(tmp_path/'글.hwpx', [[first('앞'), table(rows), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), table([['별빛 관찰', '2-1-7']]*2), table([['2', '구름 기록 활동', '담당']], 1), p('적는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/6'}], '정할것': [], '고침': [{'작업': '칸', '위치': '0/1#0:1,1', '바꿀': '옛것', '판정파일': '(과제 번호)'}],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/3-0/4', '과제': ['1-1-1', '1-1-2']}, {'번호': '2', '이름': '구름 기록 활동', '부서': '하늘부', '범위': '0/5-0/6', '과제': ['2-1-9']}]}
    plan = dump(tmp_path/'표.json', t)
    sheet.main([str(plan), '--codes', str(src)])
    out = capsys.readouterr().out
    fixes = json.loads(plan.read_text(encoding='utf-8'))['고침']
    assert [(r['위치'], r['지금'], r['바꿀']) for r in fixes] == [('0/1#0:1,1', '2-1-7', '1-1-1')]            # 이미 맞는 줄과 사업 본문의 표는 두고, 전에 만든 것은 갈아 끼운다
    assert '잇지 못한 번호 칸 1곳' in out and '0/1#0:3,1  비 오는 날' in out


def test_new_programs_can_come_from_a_judgment_file(school, tmp_path):
    src = dump(tmp_path/'표.json', filled(school))
    part = {'사업': {'9': {'이름': '달빛 산책', '부서': '숲부', '이유': '자리가 없다', '과제': ['1-1-1']}, '1-1-1-1': {'판정': '그대로'}},
            '고침': [{'사업': '9', '작업': '새 사업', '위치': '숲부', '본문': [['0/4', '9 | 달빛 산책 | 담당']], '왜': '자리가 없다'}]}
    file = dump(tmp_path/'05 숲부.json', part)
    for _ in range(2):              # 다시 합쳐도 한 줄이다
        sheet.main([str(src), '--merge', str(file)])
    t = json.loads(src.read_text(encoding='utf-8'))
    new = [x for x in t['사업'] if x['번호'] == '9']
    assert len(new) == 1 and (new[0]['판정'], new[0]['범위'], new[0]['담당']) == ('새로 넣기', '', '') and len(t['고침']) == 1
    book, _ = run(school, tmp_path, t)
    assert '9달빛 산책담당' in [text(q) for q in book.tops(0)]
    for bad in ({'9-9': {'판정': '그대로'}}, {'1-1-1-1': {'결정': '그대로'}}):
        with pytest.raises(Problem):
            sheet.main([str(src), '--merge', str(dump(tmp_path/'나쁨.json', {'사업': bad}))])


def test_common_words_are_not_reported_as_old_names(tmp_path):
    body = [first('앞'), p('각 학년에서는 하늘관측소를 쓴다.'), p('5학년에서 하늘관측소를 연다.'), p('6학년에서 본다.')]
    t = {'부서': [], '사업': [], '정할것': [], '고침': [{'작업': '바꾸기', '위치': '0/1', '지금': '각 학년에서는 하늘관측소를', '바꿀': '모두 별누리관을', '왜': '이름'}]}
    out = '\n'.join(sheet.verify(t, Book(write(tmp_path/'글.hwpx', [body])), [], {})[1])
    assert "'하늘관측소'이(가) 1곳" in out and '학년에서' not in out


def test_marked_workbook_is_never_overwritten(school, plan_pdf, tmp_path, capsys):
    src, sheet_file = dump(tmp_path/'표.json', filled(school)), tmp_path/'사업표.xlsx'
    sheet.main([str(src), str(school), str(plan_pdf), str(sheet_file)])
    before = sheet_file.read_bytes()
    for _ in range(2):
        sheet.main([str(src), str(school), str(plan_pdf), str(sheet_file)])
    assert sheet_file.read_bytes() == before and sorted(f.name for f in tmp_path.glob('*.xlsx')) == ['사업표.xlsx', '사업표_2.xlsx', '사업표_3.xlsx']
    assert '사업표_3.xlsx 저장' in capsys.readouterr().out


def test_settled_questions_go_only_to_those_concerned(school, tmp_path, capsys):
    t = filled(school)
    t['정할것'] = [{'물음': '새 업무분장이 나왔나요?', '추천': '지금 표로 한다', '이유': '', '부서': '', '답': '추천대로'}, {'물음': '모두가 알 것인가요?', '추천': '그렇다', '이유': '', '부서': '전체', '답': '추천대로'},
                 {'물음': '숲부의 숲길 걷기를 봄에만 할까요?', '추천': '봄에만', '이유': '', '부서': '', '답': '추천대로'},
                 {'물음': '두 번 적힌 1-1-1-1을 하나로 할까요?', '추천': '하나로', '이유': '', '부서': '', '답': '추천대로'},
                 {'물음': '날짜를 언제 정하나요?', '추천': '', '이유': '숲부', '부서': '', '답': ''}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    asked = {d: [r[1].value[:6] for r in load_workbook(tmp_path/'부서'/d/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2)] for d in ('하늘부', '숲부')}
    assert asked == {'하늘부': ['모두가 알 ', '두 번 적힌'], '숲부': ['모두가 알 ', '숲부의 숲길']}         # 어느 부서의 것인지 모를 결정과, 선생님이 아직 답하지 않으신 물음은 싣지 않는다
    assert '답이 빈 것 1개(5)' in capsys.readouterr().out


def filled_page(tmp_path, bottom):
    """한 쪽에 맞춘 사업 하나와 새 쪽에서 시작하는 다음 사업. 끝 문단이 bottom에서 시작한다."""
    path = write(tmp_path/f'글{bottom}.hwpx', [[first('앞'), table([['1', '별빛 관찰', '담당']], 1), p('별을 본다.'), p('끝낸다.'), table([['2', '구름 기록', '담당']], 1), p('적는다.')]])
    book = Book(path)
    for i, q in enumerate(book.tops(0)):
        seg = q.find(P+'linesegarray/'+P+'lineseg')
        for k, v in dict(vertpos={0: 0, 1: 0, 2: 3000, 3: bottom, 4: 0, 5: 3000}[i], vertsize=1100, spacing=660, horzsize=22000).items():
            seg.set(k, str(v))
    path.unlink()
    book.save(path)
    return path


@pytest.mark.parametrize('bottom, text_, want', [
    (80000, '별을 보고 적는다.', {}), (82000, '별을 보고 적는다.', {'1': 1}), (82000, '별을 보고 '+'그림으로 남긴다. '*4, {'1': 2}),
    (60000, '별을 보고 '+'그림으로 남긴다. '*4, {}), (82000, '별을 보고\n그린다.', {'1': 2})])
def test_overflow_is_guessed_without_hangul(tmp_path, bottom, text_, want):
    path = filled_page(tmp_path, bottom)
    t = {'부서': [], '정할것': [], '고침': [{'사업': '1', '작업': '넣기', '위치': '0/2', '바꿀': text_, '왜': '바뀌었다'}],
         '사업': [{'번호': str(n), '이름': name, '부서': '하늘부', '범위': f'0/{i}-0/{i+hi}', '판정': '그대로'} for n, name, i, hi in ((1, '별빛 관찰', 1, 2), (2, '구름 기록', 4, 1))]}
    book = Book(path)
    ruler = lines.Ruler(book)
    was = ruler.programs(book, t['사업'])
    _, failed, record = apply.apply(book, json.loads(json.dumps(t)), True)
    assert not failed and lines.spill(was, ruler.programs(book, record['사업'])) == want
    said = [s for s in sheet.verify(t, Book(path), [], {})[1] if '넘칠 듯한' in s]
    assert bool(said) == bool(want) and all('1(' in s for s in said)


def test_files_hangul_never_opened_are_not_called_broken(tmp_path, monkeypatch, capsys):
    for name in ('하늘부', '숲부', '물부'):
        write(tmp_path/f'{name}.hwpx', [[first('앞')]])
    late, tries = (False, '한글이 뜨지 않습니다. 2~3분 뒤에 다시 하세요.'), []

    def fake(job, items, seconds=180):
        tries.append([Path(f).stem for f, _ in items])
        return [late if '숲부' in f or '물부' in f and len(tries) < 3 else (True, ['1쪽']) for f, _ in items]

    monkeypatch.setattr(hwp, 'ROOM', 1)
    monkeypatch.setattr(hwp, 'hangul_all', fake)
    monkeypatch.setattr(hwp, 'whole', lambda f, out, pages: {'tables': 0})
    monkeypatch.setattr(hwp, 'broken', lambda r: '')
    with pytest.raises(Problem, match='^1개는 한글이 뜨지 않아 확인하지 못했습니다'):
        tries.append([])
        hwp.main(['check', str(tmp_path)])
    out = capsys.readouterr().out
    assert sorted(tries[-1]) == ['물부', '숲부'] and '?  숲부' in out and '정상  물부' in out and '✗' not in out


def test_found_errors_become_a_judgment_file(school, tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p('2027. 5. 13.(수)에 연다.'), p('끝')]])
    plan = dump(tmp_path/'표.json', {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}], '정할것': [], '고침': [],
                                   '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '판정': '그대로'}]})
    part = tmp_path/'판정'/'00 날짜와 예산.json'
    proof.main([str(src), '--year', '2027', '--add', str(part)])
    row = json.loads(part.read_text(encoding='utf-8'))['고침'][0]
    assert row['위치'] == '0/3' and row['사업'] == ''
    proof.main([str(src), '--year', '2027', '--add', str(part)])          # 도구가 만든 파일이면 다시 적는다
    kept = json.loads(part.read_text(encoding='utf-8'))
    part.write_text(json.dumps({**kept, '고침': [{**row, '왜': '손으로 고쳤다'}]}, ensure_ascii=False), encoding='utf-8')
    with pytest.raises(Problem, match='손으로 고친 줄'):
        proof.main([str(src), '--year', '2027', '--add', str(part)])
    part.write_text(json.dumps(kept, ensure_ascii=False), encoding='utf-8')
    sheet.main([str(plan), '--merge', str(part)])
    t = json.loads(plan.read_text(encoding='utf-8'))
    assert [(r['사업'], r['판정파일']) for r in t['고침']] == [('1', '00 날짜와 예산.json')]          # 빈 사업 칸은 위치를 보고 채운다


def test_swapped_codes_in_a_front_table_are_not_a_move(tmp_path):
    rows = [['과제', '사업', '부서'], ['2-4', '2-4-1. 세계 시민 교육', '하늘부'], ['2-4', '2-4-2. 평화 통일 교육', '숲부']]
    swapped = [rows[0], ['2-4', '2-4-1.', '평화 통일 교육', '하늘부'], ['2-4', '2-4-2.', '세계 시민 교육', '숲부']]
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['과제', '번호', '사업', '부서']]+swapped[1:]), p('본문')]])
    t = {'사업': [{'번호': '2-4-1', '이름': '세계 시민 교육', '부서': '하늘부', '범위': ''}, {'번호': '2-4-2', '이름': '평화 통일 교육', '부서': '숲부', '범위': ''}]}
    out = outline.table_owners(Book(src), t)
    assert len(out) == 2 and all('서로 바뀐 것일 수 있다' in s for s in out)


def test_questions_for_departments_do_not_count_as_the_teachers():
    ask = [{'물음': f'{n}번을 할까요?', '부서': '숲부' if n % 2 else ''} for n in range(14)]
    assert not any('정할 것이' in s for s in sheet.loose_ends({'사업': [], '정할것': ask}))
    assert any('선생님이 정할 것이 14개' in s for s in sheet.loose_ends({'사업': [], '정할것': [{**q, '부서': ''} for q in ask]}))
    who = [{'번호': '1', '이름': '손 씻기 교육', '부서': '영양/보건', '담당': '보건교사', '이유': ''}]
    assert not sheet.loose_ends({'사업': who, '정할것': []})


def test_missing_numbers_in_long_codes():
    rows = [{'번호': c, '부서': d} for c, d in (('4-1-6-1', '하늘부'), ('4-1-6-2', '숲부'), ('4-1-6-4', '숲부'), ('2-1-3-2', '하늘부'), ('숲부 3-1-1', '숲부'))]
    assert outline.gaps({'사업': rows}) == ['2-1-3-1, 4-1-6-3이(가) 없습니다. 앞쪽 표에 있는데 본문이 없는 사업이거나 번호를 건너뛴 것입니다.']


def test_front_matter_gets_its_own_file(school, tmp_path):
    t = filled(school)
    t['고침'] = [{'사업': '', '작업': '칸', '위치': '0/1#0:1,1', '바꿀': '7', '왜': '쪽이 바뀌었다'},
               {'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '왜': '횟수'}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    whole = [text(q) for q in Book(tmp_path/'결과.hwpx').tops(0)]
    front = [text(q) for q in Book(tmp_path/'부서'/split.REST/f'{split.REST}.hwpx').tops(0)]
    files = [text(q) for d in ('하늘부', '숲부') for q in Book(tmp_path/'부서'/d/f'{d}.hwpx').tops(0)]
    assert sorted(s for s in front+files if s) == sorted(s for s in whole if s) and '하늘부' not in front       # 모든 글이 어느 한 파일에 있다
    rows = load_workbook(tmp_path/'부서'/split.REST/'바뀐 내용.xlsx')['바뀐 문장']
    assert rows.max_row == 2 and rows['E2'].value == '7'
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'하나'), '--only', '숲부'])
    assert [f.name for f in (tmp_path/'하나').iterdir()] == ['숲부']


def test_outdated_task_names_are_listed_with_the_closest_new_name(school):
    t, book = filled(school), Book(school)
    found = {r['이름']: r for r in sheet.old_tasks(t, book, ['탐구하는우리학교', '바르게걷기'], {'1-1': '탐구하는 우리 학교', '2-1': '바르게 걷기'})[0]}
    assert found['탐구하는 학교']['새이름'] == '탐구하는 우리 학교' and found['탐구하는 학교']['곳'] >= 1 and '하늘부' not in found
    assert not sheet.old_tasks(t, book, ['탐구하는학교', '걷는학교'], {})[0]


def test_new_department_uses_the_name_already_in_the_plan(tmp_path):
    path = write(tmp_path/'글.hwpx', [[first('앞'), table([['조직', '맡은 일'], ['방과후돌봄교육부', '돌봄'], ['하늘부', '관찰']]), box('하늘부'), p('본다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/3'}, {'이름': '방과후·돌봄부', '표지': '0/2', '뒤에': '하늘부'}], '사업': []}
    assert '방과후돌봄교육부[0/1]' in sheet.same_department(t, Book(path))[0]
    t['부서'][1]['이름'] = '방과후돌봄교육부'
    assert not sheet.same_department(t, Book(path))
    t['부서'][1]['이름'] = '바람부'
    assert not sheet.same_department(t, Book(path))


def test_front_table_is_matched_by_whole_names(tmp_path):
    """과제 이름 칸에 사업 이름이 들어 있다고 그 줄의 부서를 가져오지 않고, 이름은 같은데 번호가 다르면 알린다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['과제', '사업', '부서'], ['2-4-4. 세계 시민 교육 및 평화 교육 활성화', '2-4-4-1. 세계 시민 교육', '하늘부'],
                                                    ['2-4-4. 세계 시민 교육 및 평화 교육 활성화', '2-4-4-2. 평화 통일 교육', '숲부']]), p('본문')]])
    t = {'사업': [{'번호': '2-4-4-2', '이름': '세계 시민 교육', '부서': '하늘부', '범위': ''}, {'번호': '2-4-4-1', '이름': '평화 통일 교육', '부서': '숲부', '범위': ''}]}
    out = outline.table_owners(Book(src), t)
    assert out == ['2-4-4-2 세계 시민 교육: 표[0/1#0:1]에는 번호가 2-4-4-1로 적혀 있다', '2-4-4-1 평화 통일 교육: 표[0/1#0:2]에는 번호가 2-4-4-2로 적혀 있다']
# ── 판정 파일을 여러 번 합치고, 선생님이 말과 엑셀로 고칠 때 ──
def merged(src, *files):
    """판정 파일을 합친 뒤의 사업표."""
    sheet.main([str(src), '--merge', *map(str, files)])
    return json.loads(src.read_text(encoding='utf-8'))


GOOD = {'사업': '1-1-1-2', '작업': '바꾸기', '위치': '0/8', '지금': '날마다', '바꿀': '주마다', '왜': '협의록', '중요': '권장'}


@pytest.mark.parametrize('part, says', [
    ({'고침': [{k+' 글'*(k == '바꿀'): v for k, v in GOOD.items()}]}, '고침 1번째: 모르는 칸 바꿀 글'),           # 엑셀 머리글처럼 적었다
    ({'고침': [GOOD, {k: v for k, v in GOOD.items() if k != '바꿀'}]}, '고침 2번째: 바꿀 칸이 비었습니다'),
    ({'고침': [{**GOOD, '작업': '고치기'}]}, "고침 1번째: 작업 '고치기'"), ({'고침': [{'작업': '옮기기', '위치': '0/8'}]}, '고침 1번째: 뒤에 칸이'),
    ({'고칠것': [GOOD]}, "모르는 이름 '고칠것'"), ({'사업': [{'번호': '1-1-1-1', '판정': '그대로'}]}, "'사업'은"),
    ({'사업': {'1-1-1-1': {'과제': '1-1-1'}}}, '사업 1-1-1-1: 과제 칸의 꼴'), ({'정할것': [{'추천': '4월'}]}, '정할것 1번째: 물음 칸이')])
def test_badly_written_judgment_files_stop_the_merge(school, tmp_path, part, says):
    src = dump(tmp_path/'표.json', filled(school))
    before = src.read_bytes()
    with pytest.raises(Problem) as stop:
        merged(src, dump(tmp_path/'01 하늘부.json', part), dump(tmp_path/'02 숲부.json', {'고침': [{**GOOD, '지금': ''}]}))
    assert '01 하늘부.json' in str(stop.value) and says in str(stop.value) and '02 숲부.json의 고침 1번째: 지금' in str(stop.value)     # 두 파일의 잘못을 한 번에 알린다
    assert src.read_bytes() == before


def test_blanks_in_a_judgment_file_erase_nothing(school, tmp_path):
    t = filled(school)
    known = dict(담당='숲부', 의견='협의록: 횟수를 늘리자', 과제=['1-1-1'])
    t['사업'][0].update(known)
    part = {'_설명': '글', '사업': {'1-1-1-1': {'판정': '고치기', '담당': '', '의견': None, '과제': [], '이유': '늘었다'}},
            '고침': [{**GOOD, '쪽': None}, {'작업': '칸', '위치': '0/13#0:1,1', '바꿀': '', '왜': '비워 둔다'}]}          # 칸은 비우기도 한다
    t = merged(dump(tmp_path/'표.json', t), dump(tmp_path/'01.json', part))
    assert {k: t['사업'][0][k] for k in known} == known and t['사업'][0]['판정'] == '고치기' and [r['쪽'] for r in t['고침']] == ['', '']
    assert set(sheet.NEEDS) == set(apply.ORDER)


STAR = {**GOOD, '사업': '1-1-1-1', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회'}
WALK = {**GOOD, '사업': '2-1-1-1', '위치': '0/12', '지금': '걷는다', '바꿀': '뛴다'}


def numbers(t):
    return {r['바꿀']: r['순번'] for r in t['고침']}


def test_a_fix_keeps_its_number_when_files_are_merged_again(school, plan_pdf, tmp_path, capsys):
    """선생님은 처음 받은 엑셀을 보고 '고침3'이라고 하신다."""
    src, one, two = dump(tmp_path/'표.json', filled(school)), tmp_path/'01 하늘부.json', dump(tmp_path/'02 숲부.json', {'고침': [WALK]})
    more, other = ({**GOOD, '작업': '넣기', '바꿀': s} for s in ('누리집에 올린다.', '달마다 모은다.'))
    first_ = {'연 3회': 1, '주마다': 2, '뛴다': 3}
    assert numbers(merged(src, dump(one, {'고침': [STAR, GOOD]}), two)) == first_
    dump(one, {'고침': [{**STAR, '왜': '1학기 협의록'}, more, GOOD]})                  # 까닭을 고치고 하나를 더했다
    assert numbers(merged(src, one)) == numbers(merged(src, one, two)) == {**first_, '누리집에 올린다.': 4}
    sheet.main([str(src), '--ok', '전부', '--no', '고침3'])
    assert '고침 3 (2-1-1-1 바꾸기 0/12) 걷는다 → 뛴다' in capsys.readouterr().out            # 무엇을 찍었는지 보인다
    assert {r['바꿀']: r['확인'] for r in json.loads(src.read_text(encoding='utf-8'))['고침']} == {'연 3회': '승인', '누리집에 올린다.': '승인', '주마다': '승인', '뛴다': '제외'}
    merged(src, dump(one, {'고침': [STAR, GOOD]}))
    assert numbers(merged(src, dump(one, {'고침': [STAR, other, GOOD]}))) == {**first_, '달마다 모은다.': 5}      # 빠진 4번은 다시 쓰지 않는다
    with pytest.raises(Problem, match='고침 4: 지금은 없는 번호'):
        sheet.main([str(src), '--ok', '고침4'])
    sheet.main([str(src), '--no', '고침4-5'])
    assert '고침 4: 지금은 없는' in capsys.readouterr().out and [r['순번'] for r in json.loads(src.read_text(encoding='utf-8'))['고침'] if r['확인'] == '제외'] == [5, 3]
    merged(src, dump(one, {}), dump(two, {'고침': [{**WALK, '왜': ''}]}))
    with pytest.raises(Problem):
        sheet.main([str(src), str(school), str(plan_pdf)])
    assert '고침 3 (2-1-1-1 바꾸기 0/12): 왜 바꾸는지' in capsys.readouterr().out           # 검사가 말하는 번호도 같다


def test_a_marked_workbook_fits_after_merging_again(school, plan_pdf, tmp_path):
    """'지금'이 같은 고침이 여럿이어도, 엑셀을 만든 뒤에 순서가 바뀌었어도 그 고침에 옮긴다."""
    src, book, one = dump(tmp_path/'표.json', filled(school)), tmp_path/'표.xlsx', tmp_path/'01.json'
    rows = [{**STAR, '위치': '0/5', '지금': '한다', '바꿀': '하자'}, {**GOOD, '지금': '한다', '바꿀': '하였다'}]
    merged(src, dump(one, {'고침': rows[:1], '정할것': [{'물음': '언제 하나?'}]}), dump(tmp_path/'02.json', {'고침': rows[1:], '정할것': [{'물음': '누가 하나?'}]}))
    sheet.main([str(src), str(school), str(plan_pdf), str(book)])
    merged(src, one)
    wb = load_workbook(book)
    ws = wb['3 고칠 문장']
    assert (ws['A2'].value, ws['N2'].value, ws.column_dimensions['N'].hidden) == (1, '0/5', True)
    ws['M2'], wb['1 정할 것']['F3'] = '승인', '학년 부장'
    wb.save(book)
    sheet.main([str(src), '--marks', str(book)])
    t = json.loads(src.read_text(encoding='utf-8'))
    assert {r['바꿀']: r['확인'] for r in t['고침']} == {'하자': '승인', '하였다': ''} and {q['물음']: (q['순번'], q['답']) for q in t['정할것']} == {
        '언제 하나?': (1, ''), '누가 하나?': (2, '학년 부장')}


def test_a_row_is_deleted_only_once(school, plan_pdf, tmp_path, capsys):
    """엑셀을 만들 때 도구가 '지금'을 채워도, 다시 합치면 같은 고침이고 승인도 남는다."""
    src, one, two = dump(tmp_path/'사업표.json', filled(school)), tmp_path/'01.json', tmp_path/'02.json'
    row = {'사업': '', '작업': '행 지우기', '위치': '0/1#0:1', '왜': '빠진 사업', '중요': '권장'}
    three = [row, {**row, '작업': '칸', '위치': '0/13#0:1,1', '바꿀': '5월'}, {**row, '작업': '지우기', '위치': '0/8'}]
    merged(src, dump(one, {'고침': three}), dump(two, {'고침': [row, WALK]}))           # 두 부서의 파일이 같은 줄을 빼라고 했다
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    sheet.main([str(src), '--ok', '전부'])
    merged(src, dump(two, {'고침': [row, {**WALK, '바꿀': '달린다'}]}))
    t = merged(src, one)
    assert sorted((r['작업'], r['확인']) for r in t['고침']) == [('바꾸기', ''), ('지우기', '승인'), ('칸', '승인'), ('행 지우기', '승인')]
    book, _ = run(school, tmp_path, t, everything=False)
    assert [text(tr) for tr in outer_tables(book.tops(0)[1])[0].findall(P+'tr')] == ['차례쪽', '숲길 걷기5']
    t['고침'] += [{**row, '사업': '실천계획표', '위치': '0/1#0:1,0'}, {**STAR, '위치': '0/5-0/6'}, {**row, '작업': '새 사업', '사업': '9', '위치': '숲부', '본문': []}]
    capsys.readouterr()
    with pytest.raises(Problem):
        sheet.main([str(dump(src, t)), str(school), str(plan_pdf)])
    assert "고침 1, 6: 같은 자리의 '행 지우기'을(를) 2번" in capsys.readouterr().out                    # 사업 칸을 다르게 적은 같은 줄도 막는다
    t['고침'][-3]['확인'] = '제외'
    assert not sheet.twins(t, Book(school))


def new_program(code, name, dept, line):
    return {'사업': {code: {'이름': name, '부서': dept, '이유': '새 과제'}}, '정할것': [{'물음': f'{name}을 새로 넣을까요?'}],
            '고침': [{'사업': code, '작업': '새 사업', '위치': dept, '본문': [['0/11', f'{code} | {name} | 담당'], ['0/12', line]], '왜': '새 과제', '중요': '꼭'}]}


def test_two_new_programs_in_one_department(school, plan_pdf, tmp_path, capsys):
    a, b = new_program('9', '달빛 산책', '숲부', '달빛을 보며 걷는다.'), new_program('10', '바람 놀이', '숲부', '바람개비를 돌린다.')
    src = dump(tmp_path/'사업표.json', filled(school))
    t = merged(src, dump(tmp_path/'02 숲부.json', {'사업': {**a['사업'], **b['사업']}, '고침': a['고침']+b['고침'], '정할것': a['정할것']+b['정할것']}))
    assert [r['사업'] for r in t['고침']] == ['9', '10']                 # 위치가 둘 다 '숲부'여도 다른 고침이다
    sheet.main([str(src), str(school), str(plan_pdf)])
    book, _ = run(school, tmp_path, t)
    assert {'달빛을 보며 걷는다.', '바람개비를 돌린다.'} <= {text(q) for q in book.tops(0)}


def test_a_new_number_used_twice_stops(school, tmp_path):
    src, one = dump(tmp_path/'표.json', filled(school)), dump(tmp_path/'01 하늘부.json', new_program('5', '달빛 산책', '하늘부', '걷는다.'))
    two = dump(tmp_path/'02 숲부.json', new_program('5', '바람 놀이', '숲부', '돌린다.'))
    before = src.read_bytes()
    with pytest.raises(Problem, match="02 숲부.json: 번호 '5'은.* 이미 '달빛 산책'.하늘부, 01 하늘부.json."):
        merged(src, one, two)
    assert src.read_bytes() == before
    with pytest.raises(Problem, match="번호 '1-1-1-1'은.* 이미 '별빛 관찰'.하늘부."):          # 계획서에 있는 번호도 마찬가지다
        merged(src, dump(two, new_program('1-1-1-1', '바람 놀이', '숲부', '돌린다.')))
    merged(src, one)
    t = merged(src, dump(one, new_program('5', '달빛 걷기', '숲부', '걷는다.')), dump(two, {'사업': {'5': {'담당': '숲부 부장'}, '1-1-1-1': {'이름': '별빛  관찰', '판정': '그대로'}}}))
    x = t['사업'][-1]
    assert (x['번호'], x['이름'], x['부서'], x['담당'], len(t['사업'])) == ('5', '달빛 걷기', '숲부', '숲부 부장', 5) and t['사업'][0]['이름'] == '별빛 관찰'     # 제 파일에서는 이름을 고칠 수 있다
    assert len(merged(src, dump(one, {}))['사업']) == 4


def test_the_same_question_goes_to_every_department_that_asked(school, tmp_path):
    src, files = dump(tmp_path/'사업표.json', filled(school)), {}
    for name, dept, code in (('01', '하늘부', '1-1-1-1'), ('02', '숲부', '2-1-1-1')):
        files[name] = dump(tmp_path/f'{name}.json', {
            '고침': [{'사업': code, '작업': '참고', '위치': '', '바꿀': '체험 버스를 신청할 수 있다.', '왜': '쓸 수 있는 지원'}], '부서': [{'이름': '숲부', '뒤에': '하늘부'}],
            '정할것': [{'물음': '내년 예산은 얼마인가요?', '이유': '부서만 안다', '부서': dept}, {'물음': '언제 하나요?', '부서': dept*(name == '01')}]})
    merged(src, *files.values())
    for again in files.values():        # 한 파일만 다시 합쳐도 다른 부서의 몫은 남고, 물음의 차례도 그대로다
        t = merged(src, again)
        assert [(q['순번'], q['물음'], set(filter(None, q['부서'].split(', ')))) for q in t['정할것']] == [(1, '내년 예산은 얼마인가요?', {'하늘부', '숲부'}), (2, '언제 하나요?', set())]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    for dept in ('하늘부', '숲부'):
        wb = load_workbook(tmp_path/'부서'/dept/'바뀐 내용.xlsx')
        assert [r[1].value for r in wb['확인할 것'].iter_rows(min_row=2)] == ['내년 예산은 얼마인가요?'] and wb['참고할 지원'].max_row == 2          # 부서를 비운 물음은 선생님께 여쭙는 것이다
    t = merged(src, dump(files['01'], {}))
    assert [q['물음'] for q in t['정할것']] == ['내년 예산은 얼마인가요?', '언제 하나요?'] and [r['사업'] for r in t['고침']] == ['2-1-1-1'] and len(t['부서']) == 2


def test_sentences_for_one_place_keep_the_order_of_the_file(school, tmp_path):
    """두 파일에 함께 적힌 고침이 섞여 있어도, 한 파일만 다시 합쳐도 넣는 차례는 같다."""
    src, one, two = dump(tmp_path/'표.json', filled(school)), tmp_path/'01.json', tmp_path/'02.json'
    a, b, c = ({**GOOD, '작업': '넣기', '바꿀': s} for s in ('첫째 줄이다.', '둘째 줄이다.', '셋째 줄이다.'))
    dump(one, {'고침': [a, b, c]}), dump(two, {'고침': [WALK, b]})
    for again in ((one, two), (one,), (two,), (one,)):
        assert numbers(merged(src, *again)) == {'첫째 줄이다.': 1, '둘째 줄이다.': 2, '셋째 줄이다.': 3, '뛴다': 4}
        assert [r['순번'] for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == [1, 2, 3, 4]


def test_what_the_teacher_changed_survives_another_merge(school, plan_pdf, tmp_path, capsys):
    """엑셀에서 고친 글, 부서, 답은 판정 파일의 옛 값보다 앞선다."""
    src, book, one = dump(tmp_path/'사업표.json', filled(school)), tmp_path/'표.xlsx', tmp_path/'01 하늘부.json'
    part = {'부서': [{'이름': '돌봄부', '표지': '0/2', '뒤에': '숲부'}], '사업': {'1-1-1-1': {'판정': '옮기기', '새부서': '숲부', '이유': '실제 담당'}},
            '고침': [{**STAR, '중요': '꼭'}], '정할것': [{'물음': '언제 하나?', '추천': '4월'}]}
    merged(src, dump(one, part))
    sheet.main([str(src), str(school), str(plan_pdf), str(book)])
    wb = load_workbook(book)
    moves, fixes = wb['2 옮기거나 새로 넣을 사업'], wb['3 고칠 문장']
    moves['D2'], moves['G2'], fixes['I2'], fixes['M2'], wb['1 정할 것']['F2'] = '돌봄부', '승인', '연 4회', '승인', '5월'
    wb.save(book)
    sheet.main([str(src), '--marks', str(book)])

    def state(t):
        x, r = t['사업'][0], t['고침'][0]
        return x['새부서'], x['확인'], r['바꿀'], r['확인'], r['순번'], t['정할것'][0]['답']
    want = ('돌봄부', '승인', '연 4회', '승인', 1, '5월')
    capsys.readouterr()
    dump(one, {**part, '고침': part['고침']+[GOOD]})                                      # 다른 고침을 하나 더하고
    assert state(merged(src, one)) == want == state(merged(src, one))                     # 몇 번을 다시 합쳐도 그대로다
    out, _ = run(school, tmp_path, json.loads(src.read_text(encoding='utf-8')), everything=False)
    names = [text(q) for q in out.tops(0)]
    assert names.index('돌봄부') < names.index('1-1-1-1별빛 관찰담당') < names.index('연 4회 운영한다.')
    synced = {**part, '사업': {'1-1-1-1': {'새부서': '돌봄부'}}, '고침': [{**STAR, '바꿀': '연 4회'}]}
    assert state(merged(src, dump(one, synced))) == want and '다시 확인받을' not in capsys.readouterr().out          # 선생님 뜻대로 파일을 고친 것이다
    t = merged(src, dump(one, {**synced, '고침': [{**STAR, '바꿀': '연 6회'}], '사업': {'1-1-1-1': {'새부서': '숲부'}}, '정할것': [{'물음': '몇 월에 하나?'}]}))
    said = capsys.readouterr().out
    assert state(t) == ('숲부', '', '연 6회', '', 3, '') and '다시 확인받을 것 3건' in said
    assert "고침 1 (1-1-1-1 바꾸기 0/6) '연 4회'(승인): 판정 파일에서 바뀌어 고침 3이" in said and "'돌봄부'(승인)을(를) 판정 파일이 '숲부'" in said and "'언제 하나?'의 답 '5월'" in said


def test_a_withdrawn_move_is_cancelled(school, tmp_path, capsys):
    src, one, other = dump(tmp_path/'표.json', filled(school)), tmp_path/'01.json', dump(tmp_path/'02.json', {'사업': {'1-1-1-1': {'담당': '숲부 부장', '새부서': ''}}})
    move = {'사업': {'1-1-1-1': {'판정': '옮기기', '새부서': '숲부', '이유': '실제 담당'}}}
    merged(src, dump(one, move), other)
    sheet.main([str(src), '--ok', '전부'])
    x = merged(src, other)['사업'][0]
    assert (x['새부서'], x['확인'], x['담당']) == ('숲부', '승인', '숲부 부장')              # 옮기라고 적은 적이 없는 파일의 빈칸은 취소가 아니다
    capsys.readouterr()
    stay = dump(tmp_path/'고침.json', {'사업': {'1-1-1-1': {'판정': '고치기', '이유': '부서는 둔다'}}}).read_text(encoding='utf-8')
    one.write_text(stay, encoding='utf-8')
    x = merged(src, one)['사업'][0]
    assert (x['새부서'], x['확인'], x['판정']) == ('', '', '고치기') and '별빛 관찰' in (said := capsys.readouterr().out) and '옮기기를 취소했습니다' in said
    merged(src, dump(one, move))
    sheet.main([str(src), '--no', '사업1-1-1-1'])
    one.write_text(stay, encoding='utf-8')
    capsys.readouterr()
    assert merged(src, one)['사업'][0]['확인'] == '' and '다시 확인받을' not in capsys.readouterr().out          # 옮기지 말라고 하신 대로 뺀 것이다


@pytest.mark.parametrize('value, look, want', [
    (dt.datetime(2026, 5, 3), 'mm"월" dd"일"', '5월 3일'), (dt.datetime(2027, 5, 3), 'yyyy-mm-dd', '2027년 5월 3일'), (dt.datetime(2027, 5, 1), 'yyyy"년" m"월"', '2027년 5월'),
    (dt.datetime(2026, 5, 3, 17, 5), 'yyyy-mm-dd h:mm', '5월 3일 17:05'), (dt.time(17, 0), 'h:mm', '17:00'), (.8, '0%', '80%'), (.125, '0.00%', '12.5%'), (30000, '#,##0', '30,000'),
    (3.0, 'General', '3'), (2.5, 'General', '2.5'), ('  연 3회 ', '@', '연 3회'), (None, 'General', '')])
def test_values_excel_converted_read_as_they_look(value, look, want):
    cell = Workbook().active['A1']
    cell.value, cell.number_format = value, look
    assert sheet.typed(cell) == want


def marked(src, school, plan_pdf, tmp_path, change, name='엑셀.xlsx'):
    """엑셀을 만들어 선생님이 고친 것처럼 바꾼 다음 옮긴다. 옮긴 뒤의 사업표를 돌려준다."""
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/name)])
    wb = load_workbook(tmp_path/name)
    change(wb)
    wb.save(tmp_path/name)
    sheet.main([str(src), '--marks', str(tmp_path/name)])
    return json.loads(src.read_text(encoding='utf-8'))


def test_everything_written_in_the_workbook_is_carried_or_told(school, plan_pdf, tmp_path, capsys):
    t = filled(school)
    t['고침'] = [{**WALK, '작업': '넣기', '바꿀': '우천 시에는 실내에서 걷는다.'}, {**WALK, '작업': '칸', '위치': '0/13#0:1,1', '지금': '4월', '바꿀': '5월'}, {**STAR, '작업': '지우기', '지금': '', '바꿀': ''}, GOOD]
    t['정할것'] = [{'물음': f'{n}번째 물음', '부서': ''} for n in range(4)]

    def change(wb):
        ws, asks = wb['3 고칠 문장'], wb['1 정할 것']
        assert ws['I2'].number_format == asks['F2'].number_format == '@'                # 적은 대로 남는 글자 칸이다
        at = {c.value: c.row for c in ws['A']}           # 틀린 글자를 고친 것은 맨 뒤에 모이므로 순번으로 찾는다
        for n, words in enumerate(('비가 오면 강당에서 걷는다.', dt.datetime(2026, 5, 3), '연 1회 운영한다.', None), 1):
            ws[f'I{at[n]}'], ws[f'M{at[n]}'] = words, '승인'
        for n, (value, look) in enumerate(((dt.datetime(2026, 4, 5), 'm"월" d"일"'), (dt.time(17, 0), 'h:mm'), (.8, '0%'), (30000, '#,##0')), 2):
            asks[f'F{n}'].value, asks[f'F{n}'].number_format = value, look
        ws[f'O{at[2]}'], asks['C3'].comment = '봄에만 하면 좋겠어요', Comment('학년마다 다릅니다', '교사')
        asks['C6'] = '돌봄도 넣어 주세요'
        wb.create_sheet('빈 시트')
    t = marked(dump(tmp_path/'사업표.json', t), school, plan_pdf, tmp_path, change)
    assert [(r['바꿀'], r.get('확인', '')) for r in t['고침']] == [('비가 오면 강당에서 걷는다.', '승인'), ('5월 3일', '승인'), ('', ''), ('주마다', '')]
    assert [q['답'] for q in t['정할것']] == ['4월 5일', '17:00', '80%', '30,000']
    said = capsys.readouterr().out
    assert '옮기지 못한 것 5건' in said and all(s in said for s in (
        "고침 3 (1-1-1-1 지우기 0/6): '연 1회 운영한다.'라고 적으셨지만", "고침 4 (1-1-1-2 바꾸기 0/8): 바꿀 글 '주마다'을(를) 지우셨습니다", '2번 줄에 따로 적으신 글: 봄에만', '2번 줄에 따로 적으신 글: 학년마다',
        '돌봄도 넣어 주세요'))
    book, _ = run(school, tmp_path, t, everything=False)
    names = [text(q) for q in book.tops(0)]
    assert '비가 오면 강당에서 걷는다.' in names and '연 2회 운영한다.' in names and '구분시기횟수봄5월 3일1회가을10월1회' in names


def test_a_new_program_goes_where_the_teacher_puts_it(school, plan_pdf, tmp_path, capsys):
    src, one = dump(tmp_path/'사업표.json', filled(school)), dump(tmp_path/'01.json', new_program('9', '달빛 산책', '숲부', '달빛을 보며 걷는다.'))
    merged(src, one)

    def change(wb):
        ws = wb['2 옮기거나 새로 넣을 사업']
        assert (ws['D2'].value, ws['H2'].value, ws.column_dimensions['H'].hidden) == ('숲부', '숲부', True)
        ws['D2'], ws['G2'] = '하늘부', '승인'
        wb['4 사업 전체']['D4'] = '하늘부'                       # 제안하지 않은 사업(숲길 걷기)도 옮기라고 하신다
        wb['4 사업 전체']['D5'] = '바다부'                       # 없는 부서
    marked(src, school, plan_pdf, tmp_path, change)
    said = capsys.readouterr().out
    assert '선생님이 바꾼 부서 2건, 확인 1건' in said and "1-1-2-1 나무 이름표: 새 부서 '바다부'이(가) 부서 목록에 없어" in said
    t = merged(src, one)                                       # 다시 합쳐도 그 부서다
    assert (t['사업'][4]['부서'], t['고침'][0]['위치'], t['고침'][0]['확인'], t['사업'][2]['새부서']) == ('하늘부', '하늘부', '승인', '하늘부')
    book, _ = run(school, tmp_path, t, everything=False)
    names = [text(q) for q in book.tops(0)]
    assert names.index('9달빛 산책담당') < names.index('숲부')
    t = merged(src, dump(one, new_program('9', '달빛 산책', '하늘부', '달빛을 보며 걷는다.')))
    assert (t['사업'][4]['부서'], t['고침'][0]['확인'], t['고침'][0]['순번']) == ('하늘부', '승인', 1)          # 선생님 뜻대로 판정 파일을 고쳤다


def test_an_old_workbook_does_not_bring_back_a_changed_move(school, plan_pdf, tmp_path, capsys):
    """엑셀을 드린 뒤 판정 파일이 바뀌었으면, 손대지 않은 칸은 두고 확인은 옮기지 않은 채 알린다."""
    src, one, book = dump(tmp_path/'표.json', filled(school)), tmp_path/'01.json', tmp_path/'엑셀.xlsx'
    part = {'사업': {'1-1-1-1': {'판정': '옮기기', '새부서': '숲부', '이유': '담당'}, '2-1-1-1': {'판정': '옮기기', '새부서': '하늘부', '이유': '담당'}}, '고침': [STAR, GOOD]}
    merged(src, dump(one, part))
    sheet.main([str(src), str(school), str(plan_pdf), str(book)])
    merged(src, dump(one, {'사업': {k: {'판정': '그대로', '이유': '둔다'} for k in part['사업']}, '고침': [{**STAR, '바꿀': '연 5회'}, GOOD]}))
    wb = load_workbook(book)
    wb['2 옮기거나 새로 넣을 사업']['G2'], wb['3 고칠 문장']['M2'], wb['3 고칠 문장']['M3'] = '승인', '승인', '승인'
    wb.save(book)
    capsys.readouterr()
    sheet.main([str(src), '--marks', str(book)])
    said, t = capsys.readouterr().out, json.loads(src.read_text(encoding='utf-8'))
    assert [(x['새부서'], x['확인']) for x in t['사업'][:3]] == [('', '')]*3 and [(r['바꿀'], r['확인']) for r in t['고침']] == [('연 5회', ''), ('주마다', '승인')]
    assert '옮기지 못한 것 2건' in said and "'숲부'에서 ''(으)로 바뀌어 확인 '승인'을(를) 옮기지 않았습니다" in said and '고칠 문장: 판정 파일이 바뀌어' in said and '연 3회 | ' in said


def dept_rows(tmp_path, dept, title):
    wb = load_workbook(tmp_path/'부서'/dept/'바뀐 내용.xlsx')
    rows = [[c.value or '' for c in r] for r in wb[title].iter_rows(min_row=2)] if title in wb.sheetnames else []
    return [r[:2]+r[3:] for r in rows] if title == '바뀐 문장' else rows           # '어디' 칸은 따로 본다


def test_departments_are_told_what_was_really_decided(school, plan_pdf, tmp_path, capsys):
    t, tip = filled(school), {'작업': '참고', '위치': '', '왜': '쓸 수 있는 지원'}
    answers = ['추천대로', '추천 말고 숲부로 옮긴다', '추천대로 하되 5월부터는 숲부가 맡는다', '봄에 한다']
    t['정할것'] = [{'물음': f'{n}. 어디에 둘까요?', '추천': '하늘부에 둔다', '부서': '하늘부', '답': a} for n, a in enumerate(answers)]
    t['고침'] = [{**WALK, '위치': '0/13#0:1,1', '지금': '4월', '바꿀': '10월'}, {**WALK, '위치': '0/13#0:2,1', '지금': '10월', '바꿀': '11월'},          # 앞 고침의 바꾼 글이 뒤 고침의 처음 글과 같다
               *({**tip, '사업': s, '바꿀': w} for s, w in (('', '모두에게'), ('하늘부', '하늘부에만'), ('9-9', '번호가 틀림'), ('2-1-1-1', '숲부 사업')))]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    assert '목록에 없는 고침 1건: 5. ' in capsys.readouterr().out
    assert [r[1].value for r in load_workbook(tmp_path/'표.xlsx')['7 부서에 알릴 참고'].iter_rows(min_row=2)] == ['모든 부서', '하늘부', '모든 부서', '숲부']
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    assert [r[4] for r in dept_rows(tmp_path, '하늘부', '확인할 것')] == ['하늘부에 둔다', *answers[1:]]
    assert [r[2] for r in dept_rows(tmp_path, '하늘부', '확인할 것')] == ['', '하늘부에 둔다', '하늘부에 둔다', '']          # '추천 말고'만 읽어서는 무엇을 말고인지 모른다
    assert [(r[2], r[3]) for r in dept_rows(tmp_path, '숲부', '바뀐 문장')] == [('4월', '10월'), ('10월', '11월')]
    assert [[r[1] for r in dept_rows(tmp_path, d, '참고할 지원')] for d in ('하늘부', '숲부')] == [['모두에게', '하늘부에만', '번호가 틀림'], ['모두에게', '번호가 틀림', '숲부 사업']]


def test_an_agreed_suggestion_stays_what_it_was(school, tmp_path, capsys):
    """'추천대로'라고 답하신 뒤에 추천을 고치면, 하지 않은 결정을 하신 것이 된다."""
    src, one, ask = dump(tmp_path/'표.json', filled(school)), tmp_path/'01.json', {'물음': '언제 하나요?', '추천': '4월에 한다', '부서': ''}
    t = merged(src, dump(one, {'정할것': [ask]}))
    t['정할것'][0]['답'] = '추천대로'
    dump(src, t)
    assert merged(src, one)['정할것'][0]['답'] == '추천대로' and '다시 확인받을' not in capsys.readouterr().out
    for _ in range(2):
        q = merged(src, dump(one, {'정할것': [{**ask, '추천': '9월에 한다'}]}))['정할것'][0]
        assert (q['추천'], q['답']) == ('9월에 한다', '4월에 한다')
    assert "정할것 1: '추천대로'라고 답하신 뒤 추천이 바뀌어" in capsys.readouterr().out


def test_numbers_by_department_match_the_finished_plan(school, plan_pdf, tmp_path):
    """'바꾼 뒤'는 만들어질 문서와 같아야 한다. 합쳐 없앤 사업은 빠지고, 선생님이 옮기지 말라고 한 사업은 제자리다."""
    def after(t, name):
        src, out = dump(tmp_path/f'{name}.json', t), tmp_path/f'{name}.xlsx'
        sheet.main([str(src), str(school), str(plan_pdf), str(out)])
        rows = load_workbook(out)['0 부서별로 한눈에'].iter_rows(min_row=2, values_only=True)
        return {r[0]: (r[1], r[5]) for r in rows if r[0] in ('하늘부', '숲부', '합계')}

    t = filled(school)
    t['사업'][0].update(판정='옮기기', 새부서='숲부', 이유='담당이 숲부다')
    assert after(t, '옮김') == {'하늘부': (2, 1), '숲부': (2, 3), '합계': (4, 4)}
    t['사업'][0]['확인'] = '제외'
    assert after(t, '두기로') == {'하늘부': (2, 2), '숲부': (2, 2), '합계': (4, 4)}
    t = filled(school)
    t['사업'][1].update(판정='합치기', 이유='별빛 관찰과 겹친다')
    t['고침'] = [{'사업': '1-1-1-2', '작업': '지우기', '위치': t['사업'][1]['범위'], '왜': '별빛 관찰에 합친다'}]
    assert after(t, '합침') == {'하늘부': (2, 1), '숲부': (2, 2), '합계': (4, 3)}


def test_decisions_are_required_before_the_workbook(school, plan_pdf, tmp_path, capsys, monkeypatch):
    """이은 사업이 없는 과제와 옛말이 든 이름은 살필것에 저절로 적히고, 결정이 비면 엑셀이 나오지 않는다."""
    real = sheet.read_pdf
    monkeypatch.setattr(sheet, 'read_pdf', lambda path: (real(path)[0], {'1-1-1': '별빛 관찰', '1-1-2': '숲길 놀이', '1-1-3': '유치원 놀이 지원'}))
    t = filled(school)
    t['사업'][0]['과제'] = ['1-1-1']
    src, out = dump(tmp_path/'표.json', t), tmp_path/'표.xlsx'
    sheet.main([str(src), str(school), str(plan_pdf)])                          # 검사만 하면 알려 주기만 한다
    assert '결정이 빈 살필것 1건' in capsys.readouterr().out
    with pytest.raises(Problem):
        sheet.main([str(src), str(school), str(plan_pdf), str(out)])
    assert not out.exists()
    part = dump(tmp_path/'01.json', {'살필것': [{'무엇': '이은 사업이 없는 과제: 1-1-2 숲길 놀이', '결정': '두기로 함: 학교에 숲이 없다'}]})
    sheet.main([str(src), '--merge', str(part)])
    sheet.main([str(src), str(school), str(plan_pdf), str(out)])
    rows = list(load_workbook(out)['2-1 살핀 것'].iter_rows(min_row=2, values_only=True))
    assert [(r[1], r[3]) for r in rows] == [('이은 사업이 없는 과제: 1-1-2 숲길 놀이', '두기로 함: 학교에 숲이 없다')]


def test_every_fix_needs_a_kind_and_a_matching_reason(tmp_path, school):
    src = dump(tmp_path/'표.json', filled(school))
    part = tmp_path/'01.json'
    row = {'작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', '왜': '늘었다'}
    part.write_text(json.dumps({'고침': [row]}, ensure_ascii=False), encoding='utf-8')
    with pytest.raises(Problem, match='갈래'):
        sheet.main([str(src), '--merge', str(part)])
    said = sheet.baseless({'고침': [{**row, '갈래': '횟수'}, {**row, '갈래': '횟수', '쪽': 2}, {**row, '갈래': '학교'}, {**row, '갈래': '학교', '왜': '2학기 협의'}, {**row, '갈래': '오류'},
                                   {**row, '갈래': '이름', '왜': '자료 밖 지식, 담당 확인'}]})
    assert '고침 1.' in said[0] and '고침 3.' in said[1]


def test_heading_and_linked_task_must_agree(school, tmp_path):
    t, book = filled(school), Book(school)
    origin = {p: (0, i) for i, p in enumerate(book.tops(0))}
    t['사업'][0]['과제'], t['사업'][1]['과제'] = ['1-1-5'], ['1-1-1']
    head = resolve(book, t['사업'][0]['제목묶음'])[0]
    next(q for q in head.iter(P+'t') if q.text).text = '1-1-1 '
    assert [s.split(':')[0] for s in sheet.group_codes(t, {'1-1-1': '탐구하는 학교', '1-1-5': '다른 과제'}, origin)] == ['1-1-1-1 별빛 관찰']


def test_department_overview_and_notices(school, plan_pdf, tmp_path):
    t = filled(school)
    t['사업'][0].update(판정='합치기', 이유='구름 기록과 겹친다', 담당='하늘부 부장')
    t['고침'] = [{'사업': '1-1-1-2', '작업': '바꾸기', '위치': t['사업'][1]['범위'].split('-')[1], '지금': '기록', '바꿀': '그림', '갈래': '방법', '왜': '협의'},
               {'사업': '1-1-1-1', '작업': '지우기', '위치': t['사업'][0]['범위'], '갈래': '옮김', '왜': '구름 기록에 합친다'},
               {'사업': '', '작업': '칸', '위치': '0/1#0:1,1', '바꿀': '7', '갈래': '오류', '왜': '쪽', '알릴부서': '숲부'}]
    out = tmp_path/'표.xlsx'
    sheet.main([str(dump(tmp_path/'표0.json', t)), str(school), str(plan_pdf), str(out)])
    rows = [r for r in load_workbook(out)['2-2 합치거나 없앨 사업'].iter_rows(min_row=2, values_only=True)]
    assert [(r[1], r[3], r[5]) for r in rows] == [('별빛 관찰', '합치기', '2')]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    books = {d: load_workbook(tmp_path/'부서'/d/'바뀐 내용.xlsx') for d in ('하늘부', '숲부')}
    assert [r[1:3] for r in books['하늘부']['우리 부서 사업'].iter_rows(min_row=2, values_only=True)] == [('구름 기록', '1곳 고침'), ('별빛 관찰', '합쳐서 뺌')]          # 없어진 사업도 맡던 부서는 안다
    assert [r[2] for r in books['숲부']['우리 부서 사업'].iter_rows(min_row=2, values_only=True)] == ['그대로', '그대로']
    assert '7' in [r[4] for r in books['숲부']['바뀐 문장'].iter_rows(min_row=2, values_only=True)]            # 앞쪽 표를 고친 것도 알릴 부서는 안다
# ── 날짜: 옮길 수 없는 날 ──
def looked(book, *off):
    """[(지금 글, 바꿀 글)]. 물어야 하는 곳은 바꿀 글이 비어 있다."""
    return [(r[2], r[3]) for r in proof.dates(book, 2027, lambda day: (day.month, day.day) in {*proof.SOLAR, *off}, None)]


@pytest.mark.parametrize('line, want', [
    ('4.20.(월) 장애인의 날 계기교육', '4.20.(화)'), ('개교기념일 5.1.(금)', '5.1.(토)'), ('6.25.(목) 6·25 전쟁일', '6.25.(금)'), ('구름의 날: 4.13.(월)', '4.13.(화)'),
    ('독도의 날 계기교육 10.23.(금)', '10.22.(금)'), ('장애인의 날 주간 4.20.(월)~4.24.(금)', '4.19.(월)~4.23.(금)'), ('수업 공개의 날 4.15.(수)', '4.14.(수)'),        # 그 무렵에 따로 잡은 행사는 요일을 지킨다
    ('추석 연휴 9.24.(목)', ''), ('부처님오신날 5.24.(일)', ''), ('서해수호의 날 3.27.(금)', ''), ('대체공휴일 5.25.(월)', ''), ('어린이날 기념 놀이마당 5.6.(수)', '')])      # 해마다 바뀌는 날은 묻는다
def test_days_the_calendar_decides_are_not_moved(line, want):
    assert looked(FakeBook(line)) == [(re.search(r'\d.*\)', line)[0], want)]


@pytest.mark.parametrize('line', [
    '5.5.(화) 어린이날, 5.6.(수) 현장체험학습', '어린이날 5.5.(화), 현장체험학습 5.6.(수)', '5.5.(화) 어린이날 5.6.(수) 현장체험학습', '어린이날(5.5.(화)) 현장체험학습(5.6.(수))',
    '학교에서는 5.5.(화) 어린이날에 쉬고, 현장체험학습은 5.6.(수)에 간다'])
def test_a_day_off_explains_only_the_date_beside_it(line):
    assert looked(FakeBook(line)) == [('5.5.(화)', '5.5.(수)'), ('5.6.(수)', '')]


def test_names_are_read_from_the_cells_beside(tmp_path):
    def many(*rows):
        return ''.join(map(p, rows))

    rows = [['5.5.(수)', '어린이날', '10.4.(월)', '학부모 상담'], ['재량휴업일', '10.4.(월)', '1학기', '10.5.(화)'], ['4.20.(월)', '1교시', '장애인의 날', '전교생'],
            [many('5.5.(수)', '10.4.(월)'), many('어린이날', '구름 관찰'), '', ''], [many('5.5.(수)', '어린이날'), many('10.4.(월)', '구름 관찰'), '', '']]
    book = Book(write(tmp_path/'a.hwpx', [[first(), table(rows)]]))
    found = [(r[0], r[2], r[3]) for r in proof.dates(book, 2027, lambda day: (day.month, day.day) in {(5, 5), (10, 4), (10, 5)}, None)]
    assert found == [('0/1#0:0,2', '10.4.(월)', ''), ('0/1#0:2,0', '4.20.(월)', '4.20.(화)'), ('0/1#0:3,0', '10.4.(월)', ''), ('0/1#0:4,1', '10.4.(월)', '')]


@pytest.mark.parametrize('line', [
    '학교평가 설문은 2026년 11월 3일(화)부터 11월 6일(금)까지 했다.', '협의회 실적: 2026. 9. 7.(월), 9. 9.(수), 9. 11.(금)', '2026학년도 1학기 상담주간 9. 7.(월)~9. 11.(금) 실적',
    '2026학년도 상담주간 9. 7.~9. 11.', "'26학년도 협의 9. 7.(월)", '설문 26. 11. 3.(화), 11. 6.(금)', '2026. 12. 28.(월) 협의, 1. 4.(월) 정리', '2026. 9. 7. 시작, 9. 11.(금) 끝'])
def test_records_of_last_year_are_left_alone(line):
    assert looked(FakeBook(line)) == []


@pytest.mark.parametrize('line, want', [
    ('2027학년도 계획 9. 7.(월)', '9. 6.(월)'), ('2026학년도 평가를 바탕으로 2027학년도에는 9. 7.(월)부터 한다', '9. 6.(월)'), ('2028학년도 신입생 예비소집 1. 5.(화)', '1. 4.(화)'),
    ('2027. 12. 28.(화) 협의, 1. 5.(화) 정리', '1. 4.(화)'), ('3월 4일(수)부터 6일(금)까지', '3월 3일(수)부터 5일(금)')])
def test_dates_of_the_new_year_are_still_checked(line, want):
    assert [new for _, new in looked(FakeBook(line))] == [want]


def test_a_year_is_carried_over_hard_blanks_and_line_breaks(tmp_path):
    lines_ = ['작년 총회는 2026.<hp:nbSpace/>9. 7.(월)에 열었다.', '2026. 9. 7.(월)<hp:lineBreak/>9. 9.(수)', '올해는 2027.<hp:nbSpace/>9.<hp:nbSpace/>7.(월)에 연다.']
    cells = [''.join(map(p, rows)) for rows in (('1차 2026. 9. 7.(월)', '2차 9. 9.(수)'), ('근거: 운영 규칙(2026. 3. 1.)', '일시: 9. 7.(월)'))]
    src = write(tmp_path/'a.hwpx', [[first(), *[p(raw=f'<hp:t>{s}</hp:t>') for s in lines_], table([['협의회', *cells]])]])
    assert looked(Book(src)) == [('2027. 9. 7.(월)', '2027. 9. 6.(월)'), ('9. 7.(월)', '9. 6.(월)')]          # 날짜만 이어 적은 칸이 아니면 앞 문단의 연도는 잇지 않는다
    plan = dump(tmp_path/'표.json', {'부서': [], '사업': [], '고침': [], '정할것': []})
    proof.main([str(src), '--year', '2027', '--add', str(plan)])
    book, _ = run(src, tmp_path, json.loads(plan.read_text(encoding='utf-8')))
    assert text(book.tops(0)[3]) == '올해는 2027. 9. 6.(월)에 연다.' and '2026.9. 7.(월)' in text(book.tops(0)[1])


def test_found_errors_are_replaced_when_run_again(tmp_path, capsys):
    rows = [['행사', '일시'], ['학부모 상담', '10.19.(월)'], ['구름 관찰', '9.22.(화)'], ['달빛 산책', '4.20.(월)'], ['숲길 걷기', '9.14.(월)']]
    src, plan = write(tmp_path/'a.hwpx', [[first(), table(rows)]]), tmp_path/'표.json'
    own = {'작업': '참고', '바꿀': '별빛 버스를 신청할 수 있다.', '왜': '지원'}                         # 위치가 없는 줄이 있어도 된다
    dump(plan, {'부서': [], '사업': [], '정할것': [], '고침': [own]})
    proof.main([str(src), '--year', '2027', '--add', str(plan)])
    t = json.loads(plan.read_text(encoding='utf-8'))
    assert [r['바꿀'] for r in t['고침'][1:]] == ['10.18.(월)', '9.21.(화)', '4.19.(월)', '9.13.(월)']
    for r in t['고침'][1:]:
        r['확인'] = '승인'
    t['고침'][4]['바꿀'] = '9.20.(월)'                                                          # 선생님이 엑셀에서 고친 날짜
    dump(plan, t)
    off = dump(tmp_path/'off.json', ['2027-10-18', '2027-09-21', ['2027-09-13', '2027-09-16']])
    for _ in range(2):              # 몇 번을 돌려도 같다
        proof.main([str(src), '--year', '2027', '--off', str(off), '--add', str(plan)])
        t = json.loads(plan.read_text(encoding='utf-8'))
        assert [(r['작업'], r.get('위치', ''), r.get('확인', '')) for r in t['고침']] == [
            ('참고', '', ''), ('바꾸기', '0/1#0:4,1', '승인'), ('바꾸기', '0/1#0:3,1', '승인'), ('메모', '0/1#0:1,1', ''), ('메모', '0/1#0:2,1', '')]
    assert t['고침'][1]['바꿀'] == '9.20.(월)' and {r.get('판정파일') for r in t['고침'][1:]} == {'(계산)'}
    part = tmp_path/'00 날짜.json'
    proof.main([str(src), '--year', '2027', '--add', str(part)])
    assert not any('판정파일' in r for r in json.loads(part.read_text(encoding='utf-8'))['고침'])            # 새 판정 파일에는 표시하지 않는다


# ── 예산과 작은 수의 식: 맞는 것은 조용히 ──
def money(tmp_path, rows, spans=None):
    """[(칸 주소, 까닭)]. 산출식과 합계가 맞지 않는 곳."""
    book = Book(write(tmp_path/'a.hwpx', [[first(), table(rows, spans=spans)]]))
    return [(r[0], r[3]) for r in proof.sums(book, None)+proof.totals(book, None)]


@pytest.mark.parametrize('rows, spans', [
    ([['항목', '예산(천원)'], ['강사비', '1,200'], ['재료비', '1,500'], ['간식비', '500'], ['계', '3,200']], None),                           # 쉼표가 없는 작은 금액
    ([['항목', '금액'], ['강사비 1학기', '100,000원'], ['강사비 2학기', '200,000원'], ['강사비 소계', '300,000원'], ['재료비 풀', '50,000원'], ['재료비 종이', '70,000원'],
      ['재료비 소계', '120,000원'], ['합계', '420,000원']], None),                                                                 # 이름이 붙은 소계
    ([['항목', '산출식', '금액'], ['강사비', '50,000원*2회', '250,000원'], ['재료비', '5,000원*30명', None]], {(1, 2): 2}),                    # 두 줄에 걸친 금액
    ([['응답', '비율'], ['매우 만족', '45.5%'], ['만족', '34%'], ['보통', '15%'], ['불만족', '5.5%'], ['계', '100%']], None),
    ([['응답', '비율'], ['그렇다', '45%'], ['조금 그렇다', '35%'], ['아니다', '20%'], ['긍정 응답 합계', '80%']], None),
    ([['항목', '재원', '금액'], ['강사비', '학교', '60,000원'], ['강사비', '교육청', '100,000원'], ['재료비', '학교', '40,000원'], ['재료비', '교육청', '100,000원'],
      ['계', '학교', '100,000원'], ['계', '교육청', '200,000원']], None),                                                          # 재원마다 따로 낸 계
    ([['항목', '산출식', '학교', '교육청'], ['강사비', '50,000원*2시간', '60,000원', '40,000원']], None),
    ([['항목', '금액'], ['강사비', '300,000원'], ['- 1학기', '100,000원'], ['- 2학기', '200,000원'], ['재료비', '50,000원'], ['계', '350,000원']], None),      # 세부가 아래에 딸린 표
    ([['항목', '금액'], ['강사비', '300,000원'], ['재료비', '200,000원'], ['반납', '△100,000원'], ['계', '400,000원']], None),
    ([['항목', '산출식', '횟수', '금액'], ['강사비', '50,000원*2시간', '3', '300,000원'], ['간식비', '5,000원*20명', '1', '0원']], None),                 # 옆 칸은 횟수다. 0원은 쓰지 않은 것이다
    ([['항목', '산출식', '예산(천원)'], ['간식비', '500원*25명', '12'], ['재료비', '3,000원*30명', '90'], ['계', '', '103']], None),                     # 천원 아래를 버리고 적은 표
    ([['항목', '금액'], ['버스', '10,000원'], ['간식', '20,000원'], ['합계', '30,000원'], ['총계(부가세 포함)', '33,000원']], None),
    ([['항목', '산출식', '단가', '금액'], ['강사비', '2명*3시간', '50,000원', '300,000원']], None),
    ([['항목', '예산 집행률'], ['강사비', '95'], ['재료비', '85'], ['계', '90']], None)])
def test_right_budgets_are_left_alone(tmp_path, rows, spans):
    assert not money(tmp_path, rows, spans)


@pytest.mark.parametrize('rows, want', [
    ([['항목', '예산(천원)'], ['강사비', '1,200'], ['재료비', '1,500'], ['간식비', '500'], ['계', '3,700']], ('0/1#0:4,1', '위 금액의 합은 3,200인데 3,700')),
    ([['항목', '금액'], ['강사비 1학기', '100,000원'], ['강사비 2학기', '200,000원'], ['강사비 소계', '310,000원'], ['합계', '300,000원']], ('0/1#0:3,1', '위 금액의 합은 300,000인데 310,000')),
    ([['항목', '금액'], ['강사비', '300,000원'], ['재료비', '50,000원'], ['간식', '20,000원'], ['계', '350,000원']], ('0/1#0:4,1', '위 금액의 합은 370,000인데 350,000')),      # 줄을 더하고 계는 두었다
    ([['영역', '비율'], ['수행', '60%'], ['지필', '30%'], ['계', '100%']], ('0/1#0:3,1', '위 비율의 합은 90인데 100')),
    ([['항목', '산출식'], ['강사비', '100,000원*2회=100,000원']], ('0/1#0:1,1', '100,000원*2회 = 200,000인데 100,000원')),
    ([['항목', '산출식', '예산(천원)'], ['간식비', '3,000원*25명', '85'], ['재료비', '3,000원*30명', '90']], ('0/1#0:1,2', '3,000원*25명 = 75,000인데 85')),      # 쉼표 없는 작은 금액
    ([['항목', '예산(천원)'], ['간식비', '75'], ['재료비', '90'], ['계', '185']], ('0/1#0:3,1', '위 금액의 합은 165인데 185'))])
def test_wrong_budgets_are_still_found(tmp_path, rows, want):
    assert money(tmp_path, rows) == [want]


@pytest.mark.parametrize('line', ['겨울방학 2027. 12. 31.~1. 31.', '매년 1.1.~12.31.', '회계연도 2027. 3. 1.~2. 29.', '집중 기간 5. 1.~5. 31.', '상담주간 5. 3.~5. 7.', '상담주간 10. 4.~10. 8.'])
def test_periods_without_weekdays_may_touch_a_day_off(line):
    assert looked(FakeBook(line), (10, 4), (5, 5)) == []


@pytest.mark.parametrize('line, why', [
    ('전담 수업 3×8=32시간', '3×8 = 24인데 32'), ('수업일 29-8=22', '29-8 = 21인데 22'), ('- 3시간×8학급=32시간', '3시간×8학급 = 24인데 32'), ('1) 96+95 = 190일', '96+95 = 191인데 190')])
def test_small_sums_are_checked(line, why):
    assert [r[3] for r in proof.slips(FakeBook(line), None)] == [why]


@pytest.mark.parametrize('line', [
    '3×8=24, 29-8=21', '6-2=3명', '2-1=23명', '10-12=3시간', '5점×4=25점', '60%+30%=100%', '2시간×3회=360분', '1시간+20분=80분', '2×3+4=11', '3×8×2=48', '3×8=24×2', '1.5×4=6', '1/2×40=20',
    '25명÷4=7모둠', '30×4=100여 명', '500원×3=1500원', '1,000×2=2,000', 'A4×5=20'])
def test_numbers_that_only_look_like_sums_are_left_alone(line):
    assert proof.slips(FakeBook(line), None) == []


def test_small_sums_are_asked_in_the_plan(tmp_path):
    src = write(tmp_path/'a.hwpx', [[first(), table([['교사', '시수'], ['가', '과학 3×8=32']])]])
    plan = dump(tmp_path/'표.json', {'부서': [], '사업': [], '고침': [], '정할것': []})
    proof.main([str(src), '--year', '2027', '--add', str(plan)])
    memo, = json.loads(plan.read_text(encoding='utf-8'))['고침']
    assert (memo['작업'], memo['위치'], memo['지금']) == ('메모', '0/1#0:1,1', '3×8=32') and memo['바꿀'].startswith('3×8 = 24인데 32.')


# ── 계산으로 넣은 줄은 apply.py가 모두 받을 수 있어야 한다 ──
def applied(tmp_path, *body, have=()):
    """계산으로 찾은 것을 사업표에 넣고 모두 반영한다. ([(작업, 위치, 지금, 바꿀)], 문단마다의 글, 메모가 붙은 글)."""
    src = write(tmp_path/'a.hwpx', [[first(), *body]])
    plan = dump(tmp_path/'표.json', {'부서': [], '사업': [], '고침': [*have], '정할것': []})
    proof.main([str(src), '--year', '2027', '--add', str(plan)])
    t = json.loads(plan.read_text(encoding='utf-8'))
    rows = [(r['작업'], r['위치'], r['지금'], r['바꿀']) for r in t['고침'][len(have):]]
    book, _ = run(src, tmp_path, t)
    noted = []
    for f in book.sections[0].iter(P+'fieldBegin'):
        inside = False
        for n in next(f.iterancestors(P+'p')).findall(P+'run/*'):
            inside = (inside or n.find(P+'fieldBegin') is f) and n.find(P+'fieldEnd') is None
            if inside and n.tag == P+'t':
                noted.append(n.text)
    return rows, [' '.join(own_text(q) for q in top.iter(P+'p') if own_text(q) and not q.xpath('ancestor::*[local-name()="fieldBegin"]')) for top in book.tops(0)[1:]], noted


def many(*rows):
    return ''.join(map(p, rows))


def test_the_same_date_twice_in_a_sentence_is_asked_once(tmp_path):
    rows, _, noted = applied(tmp_path, p('종업식 12. 31.(목), 졸업식 12. 31.(목)'))
    assert len(rows) == 1 and rows[0][:2] == ('메모', '0/1') and noted == ['종업식 12. 31.(목), 졸업식 12. 31.(목)']


def test_both_ends_of_a_period_are_asked_in_one_memo(tmp_path):
    rows, _, noted = applied(tmp_path, p('추석 연휴 9.24.(목)~9.26.(토), 상담 9.7.(월)'))
    assert [r[:3] for r in rows] == [('바꾸기', '0/1', '9.7.(월)'), ('메모', '0/1', '9.24.(목)~9.26.(토)')] and noted == ['9.24.(목)~9.26.(토)']
    assert '9월 24일은 금요일' in rows[1][3] and '9월 26일은 일요일' in rows[1][3]


def test_a_wrong_answer_that_is_also_in_the_formula(tmp_path):
    rows, _, noted = applied(tmp_path, table([['강사비', '100,000원*2회=100,000원'], ['간식', many('2,000원*3권', '=7,000원', '풀 7,000원*1개=7,000원')]]))
    assert [r[:2] for r in rows] == [('메모', '0/1#0:0,1'), ('메모', '0/1#0:1,1')] and noted == ['100,000원*2회=100,000원', '2,000원*3권']      # 식과 답이 두 줄이면 식에 단다


def test_dates_repeated_line_by_line_are_fixed_together(tmp_path):
    rows, body, _ = applied(tmp_path, table([[many('3.18.(수)', '3.18.(수)', '3.25.(수)'), many('학부모총회', '공개수업', '상담')], ['3.18.(수)', '연수']]))
    assert ('모두 바꾸기', '0/1', '3.18.(수)', '3.17.(수)') in rows and body == ['3.17.(수) 3.17.(수) 3.24.(수) 학부모총회 공개수업 상담 3.17.(수) 연수']


def test_repeated_dates_are_asked_when_another_must_be_decided(tmp_path):
    """표 전체를 바꾸면 학사일정에서 정할 개학일까지 말없이 바뀐다."""
    rows, body, noted = applied(tmp_path, table([[many('3.18.(수)', '3.18.(수)'), many('학부모총회', '공개수업')], ['3.18.(수)', '개학']]))
    assert {r[:2] for r in rows} == {('메모', '0/1#0:0,0'), ('메모', '0/1#0:1,0')} and body == ['3.18.(수) 3.18.(수) 학부모총회 공개수업 3.18.(수) 개학'] and len(noted) == 2
    assert any('"3.17.(수)"(으)로 고쳐 주세요.' in r[3] for r in rows)


def test_repeated_questions_are_asked_even_when_another_row_changes(tmp_path, capsys):
    """같은 글을 다른 줄에서 고쳐도, 되풀이된 글에 달 메모는 첫 자리에 달린다."""
    rows, body, _ = applied(tmp_path, table([['12. 31.(목)', '대청소'], [many('12. 31.(목)', '12. 31.(목)'), many('졸업식', '종업식')]]))
    assert [r[:3] for r in rows] == [('바꾸기', '0/1#0:0,0', '12. 31.(목)'), ('메모', '0/1#0:1,0', '12. 31.(목)')] and '넣지 못한 것' not in capsys.readouterr().out


def test_what_the_table_already_changes_is_not_added_again(tmp_path):
    have = [{'사업': '', '작업': '바꾸기', '위치': '0/1', '지금': '상담 10.5.(월)', '바꿀': '상담 10.6.(수)', '왜': '협의'}, {'사업': '', '작업': '칸', '위치': '0/2#0:0,1', '바꿀': '20,000원', '왜': '협의'}]
    rows, body, _ = applied(tmp_path, p('학부모 상담 10.5.(월)'), table([['1,000원*20명', '25,000원']]), have=have)
    assert not rows and body == ['학부모 상담 10.6.(수)', '1,000원*20명 20,000원']


# ── 자료 읽기와 찾기 ──
def test_workbook_cells_keep_their_places(tmp_path, capsys):
    """행사가 없는 요일의 빈칸을 지우면 화요일 개학식이 월요일로 읽힌다. 시트 범위를 A1로만 적은 파일도 끝까지 읽는다."""
    wb = Workbook()
    for r in (['주', '월', '화', '수'], ['1주', None, '개학식', None], [None, None, None, None], ['3주', ' ', None, '학부모총회']):
        wb.active.append(r)
    wb.save(tmp_path/'일정.xlsx')
    with zipfile.ZipFile(tmp_path/'일정.xlsx') as a, zipfile.ZipFile(tmp_path/'받은 일정.xlsx', 'w') as b:
        for n in a.namelist():
            b.writestr(n, re.sub(rb'<dimension ref="[^"]*"', b'<dimension ref="A1"', a.read(n)))
    for name in ('일정', '받은 일정'):
        outline.main([str(tmp_path/f'{name}.xlsx')])
        assert capsys.readouterr().out.split('\n')[1:] == ['1: 주 | 월 | 화 | 수', '2: 1주 |  | 개학식', '4: 3주 |  |  | 학부모총회', '']


def test_long_workbooks_say_they_were_cut(tmp_path, capsys):
    wb = Workbook()
    wb.active.title = '의견'
    for n in range(1, 602):
        wb.active.append([n, '숲길에 그늘이 없어 덥다는 의견을 적었다' if n < 601 else '돌봄 교실을 늘려 주세요'])
    wb.save(tmp_path/'설문.xlsx')
    outline.main([str(tmp_path/'설문.xlsx')])
    out = capsys.readouterr().out
    assert '601: ' not in out and '앞의 15,000자만' in out and '--read' in out
    outline.main([str(tmp_path/'설문.xlsx'), '--find', '돌봄교실'])
    assert capsys.readouterr().out == '"돌봄교실" 1줄\n  의견 601: 601 | 돌봄 교실을 늘려 주세요\n'


def test_words_split_inside_a_cell_are_found(tmp_path, capsys):
    """'학교폭력↵예방교육'을 0곳이라고 하면 없는 줄 알고 같은 말을 또 넣는다. 칸은 넘지 않는다."""
    src = write(tmp_path/'a.hwpx', [[first(), table([['사업', '부서'], [p(raw='<hp:t>구름관찰<hp:lineBreak/>기록교육</hp:t>'), many('하늘', '생활부')], ['달빛', '산책']]), p('구름 관찰 기록 교육을 한다. 가/나 / 다')]])
    for word, want in (('구름관찰기록교육', 2), ('구름관찰↵기록교육', 2), ('하늘 / 생활부', 1), ('하늘생활부', 1), ('달빛산책', 0), ('가/나 / 다', 1), ('0/1', 0)):
        outline.main([str(src), '--find', word])
        assert f'"{word}" {want}곳' in capsys.readouterr().out


def test_words_split_at_the_end_of_a_pdf_line_are_found(tmp_path, capsys):
    doc = fitz.open()
    doc.new_page().insert_text((72, 72), '숲길 걷기를 넓히는 맞춤\n형 배움 지원과 방과후\n돌봄을 늘린다', fontname='korea')
    doc.new_page().insert_text((72, 72), '방과후 돌봄 교실\n맞춤형 배움', fontname='korea')
    doc.save(tmp_path/'주요업무.pdf')
    outline.main([str(tmp_path/'주요업무.pdf'), '--find', '맞춤형 배움', '방과후돌봄', '없는 말'])
    assert capsys.readouterr().out.split('\n')[:-2] == ['"맞춤형 배움" 2쪽', '  1쪽  숲길 걷기를 넓히는 맞춤 형 배움 지원과 방과후', '  2쪽  맞춤형 배움',
                                                       '"방과후돌봄" 2쪽', '  1쪽  형 배움 지원과 방과후 돌봄을 늘린다', '  2쪽  방과후 돌봄 교실', '"없는 말" 0쪽']


def test_everything_in_a_department_is_poured(tmp_path, capsys):
    """묶음 제목 아래의 추진 방향, 사업이 하나도 없는 묶음과 부서의 글도 읽기 파일에 담는다. 새로 넣을 사업이 있어도 멈추지 않는다."""
    def title(code, name, char=1):
        return table([[code, name, '담당']], char)

    body = [first('앞'), box('하늘부'), p('부서 방침'), title('1-1', '탐구', 3), title('1-1-1-1', '별빛 관찰'), p('본다'), title('1-2', '걷기', 3), p('안전요원을 둔다'), table([['구분', '목표'], ['걷기', '주 2회']]),
            title('1-2-1-1', '숲길 걷기'), p('걷는다'), title('1-3', '쉬기', 3), p('쉬는 때를 둔다'), box('물부'), p('물을 아낀다'), p('부록', 2)]
    src = write(tmp_path/'a.hwpx', [body])
    outline.main([str(src), '--map', '부서=0/1,0/13', '묶음제목=0/3,0/6,0/11', '사업=0/4,0/9', '끝=0/15', '--out', str(tmp_path/'표.json')])
    t = json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))
    t['사업'].append({**t['사업'][0], '번호': '1-9-9-9', '이름': '저녁 돌봄', '범위': '', '제목묶음': ''})
    outline.main([str(src), '--table', str(dump(tmp_path/'표.json', t)), '--read', str(tmp_path/'읽기')])
    sky, water = (f.read_text(encoding='utf-8') for f in sorted((tmp_path/'읽기').iterdir()))
    assert [s for s in sky.split('\n') if s.startswith('──')] == [
        '── 하늘부 앞쪽 (0/1-0/3)', '── 1-1-1-1 별빛 관찰 (0/4-0/5)', '── 묶음 제목 (0/6-0/8)', '── 1-2-1-1 숲길 걷기 (0/9-0/10)', '── 사업 밖의 글 (0/11-0/12)']
    assert '안전요원' in sky and '주 2회' in sky and '쉬는 때를' in sky and '물을 아낀다' in water


def test_group_text_without_covers_goes_to_each_department(tmp_path):
    def title(*cells, char=1):
        return table([[*cells]], char)

    src = write(tmp_path/'a.hwpx', [[first('앞'), title('1-1', '탐구', '모두', char=3), p('함께 살핀다'), title('1-1-1-1', '별빛 관찰', '하늘부'), p('본다'), title('1-1-1-2', '숲길 걷기', '숲부'), p('걷는다')]])
    outline.main([str(src), '--map', '묶음제목=0/1', '사업=0/3,0/5', '--out', str(tmp_path/'표.json')])
    outline.main([str(src), '--table', str(tmp_path/'표.json'), '--read', str(tmp_path/'읽기')])
    files = [f.read_text(encoding='utf-8') for f in sorted((tmp_path/'읽기').iterdir())]
    assert len(files) == 2 and all(s.startswith('── 묶음 제목 (0/1-0/2)') and '함께 살핀다' in s for s in files) and '본다' not in files[1]


# ── 부서와 사업 목록: 이름을 적어 준 자리, 겹친 번호, 번호 없는 제목 ──
def mapped(tmp_path, body, *items):
    src, out = write(tmp_path/'a.hwpx', [body]), tmp_path/'표.json'
    outline.main([str(src), '--map', *items, '--out', str(out)])
    t = json.loads(out.read_text(encoding='utf-8'))
    return [(d['이름'], d['범위']) for d in t['부서']], [(x['번호'], x['이름'], x['부서'], x['담당']) for x in t['사업']]


def test_a_given_name_replaces_the_title_found_there(tmp_path):
    """안내대로 '부서=1,0/1:하늘부'로 긴 이름을 줄였을 때 같은 부서가 둘이 되면 안 된다."""
    def title(*cells):
        return table([[*cells]], 1)

    body = [first('앞'), box('하늘을 살피는 부서의 업무 추진 계획'), title('1-1-1-1', '별빛을 함께 관찰하고 기록하기', '과학팀'), p('본다'), box('숲부'), title('2-1-1-1', '숲길 걷기', '담당'), p('걷는다')]
    depts, rows = mapped(tmp_path, body, '부서=1,0/1:하늘부', '사업=2,0/2:별빛 관찰')
    assert depts == [('하늘부', '0/1-0/3'), ('숲부', '0/4-0/6')]
    assert rows == [('1-1-1-1', '별빛 관찰', '하늘부', '과학팀'), ('2-1-1-1', '숲길 걷기', '숲부', '')]          # 제목에 적힌 번호와 담당은 남는다


def test_a_program_named_inside_a_cover_does_not_take_its_number(tmp_path):
    """표지와 첫 사업 제목이 한 문단에 있으면 이름을 붙여 더한다. 표지에 적힌 번호는 그 사업의 번호가 아니다."""
    body = [first('앞'), box('2 스스로 배우는 교육'), p('참여형 수업을 한다'), table([['2-1', '숲길 걷기', '하늘부']], 1), p('걷는다')]
    _, rows = mapped(tmp_path, body, '사업=0/1:참여형 수업,0/3')
    assert rows == [('사업 1', '참여형 수업', '', ''), ('하늘부 2-1', '숲길 걷기', '하늘부', '하늘부')]
    with pytest.raises(Problem, match='문단이 5개'):
        outline.main([str(tmp_path/'a.hwpx'), '--map', '사업=0/9:없는 자리'])


def test_a_name_given_to_the_cover_picture(tmp_path):
    def titled(name, code):
        return [table([[code, name, '담당']], 1), p('한다')]

    book = Book(write(tmp_path/'처음.hwpx', [[first('앞'), picture('image1'), box('01'), *titled('별빛 관찰', '1-1'), picture('image1'), box('02'), *titled('숲길 걷기', '2-1')]]))
    for i, q in enumerate(book.tops(0)):
        q.find(P+'linesegarray/'+P+'lineseg').set('vertpos', '0' if i in (0, 1, 5) else '1000')
    groups, _ = outline.shapes(book)
    t, _ = outline.parse_map(book, groups, ['부서=1,0/1:하늘부,0/5:숲부', '사업=2'], None)
    assert [(d['이름'], d['범위']) for d in t['부서']] == [('하늘부', '0/1-0/4'), ('숲부', '0/5-0/8')]


def test_only_the_repeated_code_is_marked(tmp_path, capsys):
    codes = ['1-1-1-1', '1-1-1-2', '1-1-1-2', '1-1-1-4', '1-2-1-1', '1-2-1-2']
    body = [first('앞'), box('하늘부')]+[q for n, c in enumerate(codes) for q in (table([[c, f'별빛 {n}', '담당']], 1), p('한다'))]
    _, rows = mapped(tmp_path, body, '부서=0/1', '사업=1')
    assert [r[0] for r in rows] == ['1-1-1-1', '1-1-1-2(1)', '1-1-1-2(2)', '1-1-1-4', '1-2-1-1', '1-2-1-2']
    assert '번호가 겹쳐 순번을 붙인 사업' in (out := capsys.readouterr().out) and '1-1-1-2(2) 별빛 2 [0/6]' in out
    both = [{'번호': c, '부서': d} for c, d in (('1', '하늘부'), ('1', '하늘부'), ('1', '숲부'))]
    outline.name_codes(both)
    assert [x['번호'] for x in both] == ['하늘부 1(1)', '하늘부 1(2)', '숲부 1']


@pytest.mark.parametrize('title, want', [
    ('독서교육 | 교육과정부', ('', '독서교육', '교육과정부')), ('방과후 돌봄 | 돌봄지원부', ('', '방과후 돌봄', '돌봄지원부')), ('하늘부 | 별빛 관찰 활동', ('', '별빛 관찰 활동', '하늘부')),
    ('별빛 공부 | 담당', ('', '별빛 공부', '')), ('방과후 돌봄', ('', '방과후 돌봄', '')), ('1-1-1-1 | 독서교육 | 교육과정부 | 연구부', ('1-1-1-1', '독서교육', '교육과정부'))])
def test_the_department_beside_a_title_is_not_its_name(title, want):
    assert outline.parts_of(title) == want
def test_text_added_to_an_already_tight_cell_is_reported(tmp_path):
    words = '별빛 관찰 동아리 학생이 망원경으로 달과 행성을 보고 기록장에 그림과 글로 남긴 내용을 친구들과 나누며 다음 관찰을 준비한다.'

    def cell(value, bottom):
        return table([[p(value).replace('vertsize="1000"', f'vertsize="{bottom}"')]])

    def look(name, *body):
        return {'tight': hwp.tight_cells(write(tmp_path/name, [[first('앞'), *body]]))}

    before = look('앞.hwpx', cell(words, 1300), cell('넉넉한 칸의 글', 900), cell('원래 많이 좁은 칸', 4000), cell('2026. 3. 2.(월)', 1500))
    after = look('뒤.hwpx', cell(words+' 끝에 더한 문장이다.', 2900), p('새로 넣은 줄'), cell('넉넉한 칸에 글을 더 넣었다', 2000), cell('원래 많이 좁은 칸', 4000), cell('2027. 3. 2.(화)', 1500))
    # 한 줄이 늘어, 글을 더 넣은 칸(0/3)이 직전본에서 더 좁던 다른 칸의 주소와 겹친다. 날짜만 고친 칸은 원래만큼만 좁다
    assert sorted(hwp.new_tight(after, before)) == [(0, 1, '0', 0, 0), (0, 3, '0', 0, 0)]


def lay(src, dst, marks=()):
    """한글 대신 쪽을 나누는 작은 흉내. 한 쪽은 20000이고, 문단은 글자 크기만 한 한 줄, 표는 적힌 높이만큼 차지한다.
    '글자처럼 취급'을 끈 표는 쪽 끝에 걸리면 두 쪽으로 갈라지고, 줄 정보에는 표 윗변의 한 줄만 남는다."""
    book, pages, at = Book(src), [''], []
    sizes = char_heights(book.head)
    keep = {q.get('id') for q in book.head.iter(H+'paraPr') if any(rule.get('keepWithNext') == '1' for rule in q.iter(H+'breakSetting'))}

    def tall(q):            # (차지하는 높이, 줄에 적히는 높이, 줄 사이)
        tables = outer_tables(q)
        size = sum(int(t.find(P+'sz').get('height')) for t in tables) or sizes[q.find(P+'run').get('charPrIDRef')]
        return size, 1000 if any(pos.get('treatAsChar') == '0' for t in tables for pos in t.findall(P+'pos')) else size, 770 if tables else size*7//10

    def room(tops, i):      # 이 쪽에 놓이려면 있어야 할 자리. '다음 문단과 함께'면 다음 문단의 첫 줄까지다
        size, line, gap = tall(tops[i])
        return size+gap+room(tops, i+1) if tops[i].get('paraPrIDRef') in keep and i+1 < len(tops) else line

    for sec in sorted(book.sections):
        y, tops = 0, book.tops(sec)
        pages += ['']*bool(at)
        for edge in book.sections[sec].iter(P+'margin'):
            edge.set('bottom', str(84188-20000))
        for i, q in enumerate(tops):
            size, line, gap = tall(q)
            if y and (q.get('pageBreak') == '1' or y+line > 20000 or 20000-y < room(tops, i) <= 20000):
                pages.append('')
                y = 0
            for old in q.findall(P+'linesegarray'):
                q.remove(old)
            ET.SubElement(ET.SubElement(q, P+'linesegarray'), P+'lineseg', vertpos=str(y), vertsize=str(line), spacing=str(gap), horzsize='42000')
            pages[-1] += re.sub(r'\s', '', text(q))
            at.append(len(pages)-1)         # 한글의 CurrentPage는 0부터 센다
            y += size+gap
            if y-gap > 20000:           # 쪽 끝에서 갈라진 표의 나머지
                pages.append('')
                y -= 20000
    book.save(dst)
    return (pages, [at[n] for n in marks]) if marks else pages


@pytest.fixture
def paper(monkeypatch):
    """hwp.py가 한글 대신 위의 흉내로 쪽을 나눈다."""
    monkeypatch.setattr(hwp, 'hangul', lambda job, *args, seconds=180: lay(*args))


def test_fit_needs_the_plan_before_and_says_when_the_record_is_missing(paper, school, tmp_path, capsys):
    out = tmp_path/'맞춤.hwpx'
    with pytest.raises(Problem, match='--before'):
        hwp.main(['fit', str(school), str(out)])
    assert not out.exists()
    for args in (['check', str(school)], ['fit', str(school), str(out)]):
        hwp.main([*args, '--before', str(school)])
        assert '계획서.기록.json이 곁에 없어' in capsys.readouterr().out


def test_record_must_belong_to_both_files(paper, school, tmp_path, capsys):
    t = filled(school)
    t['고침'] = [{'작업': '넣기', '위치': '0/5', '바꿀': '새 줄이다.\n또 새 줄이다.'}]
    book, record = run(school, tmp_path, t)
    made, notes = tmp_path/'결과.hwpx', tmp_path/'결과.기록.json'
    dump(notes, {**record, '처음문단수': {'0': len(Book(school).tops(0))}})
    hwp.main(['check', str(made), '--before', str(school)])
    with pytest.raises(Problem, match='사업표를 만든 계획서'):       # 바로 앞 파일을 주면 기록의 처음 주소가 가리키는 글이 다르다
        hwp.main(['check', str(made), '--before', str(made)])
    record.pop('처음문단수', None)
    record['사업'][0]['처음범위'] = '0/4-0/60'
    dump(notes, record)
    with pytest.raises(Problem, match='사업표를 만든 계획서'):       # 문단 수를 적지 않던 때의 기록
        hwp.main(['check', str(made), '--before', str(school)])
    assert '달라졌습니다' not in capsys.readouterr().out
    run(school, tmp_path, t, '다시.hwpx')
    book = Book(tmp_path/'다시.hwpx')
    book.sections[0].remove(book.tops(0)[6])                       # 선생님이 한글에서 한 줄을 지웠다
    (tmp_path/'다시.hwpx').unlink()
    book.save(tmp_path/'다시.hwpx')
    hwp.main(['check', str(tmp_path/'다시.hwpx'), '--before', str(school)])
    out = capsys.readouterr().out
    assert '문단 수가 달라졌습니다' in out and '열기·저장 정상' in out


def turned(s):
    """쪽 나눔을 건 문단"""
    return s.replace('pageBreak="0"', 'pageBreak="1"', 1)


def rows(n, gaps=0):
    """한 줄짜리 문단 n개. 앞의 gaps개 뒤에는 빈 줄을 하나씩 둔다."""
    return [x for k in range(n) for x in [p('활동을 적는다.')]+[p('')]*(k < gaps)]


def fitted(tmp_path, capsys, body, programs, edits, *sections):
    """가상 계획서를 고치고 fit까지 돌린다. 한 쪽에 11줄이 들어간다. (fit이 한 말, 쪽마다의 글, 빈 줄마다의 글자 크기)를 돌려준다."""
    plan, out = tmp_path/'계획서.hwpx', tmp_path/'맞춤.hwpx'
    lay(write(tmp_path/'처음.hwpx', [[first('가상 교육계획'), box('하늘부'), *body, turned(p('부록', 2))], *sections]), plan)
    run(plan, tmp_path, {'부서': [{'이름': '하늘부', '범위': f'0/1-0/{len(body)+1}'}], '고침': edits,
                         '사업': [{'번호': k, '이름': '가상 사업', '부서': '하늘부', '범위': v} for k, v in programs.items()]})
    capsys.readouterr()
    hwp.main(['fit', str(tmp_path/'결과.hwpx'), str(out), '--before', str(plan)])
    book = Book(out)
    sizes = char_heights(book.head)
    return capsys.readouterr().out, lay(out, tmp_path/'잰것.hwpx'), [sizes[q.find(P+'run').get('charPrIDRef')] for q in book.tops(0) if blank(q)]


def added(at, n=1, who='1'):
    return {'사업': who, '작업': '넣기', '위치': at, '바꿀': '\n'.join(['새 줄이다.']*n)}


TITLE = turned(table([['1', '별빛 관찰', '담당']], 1))
TURNED = [TITLE, *rows(6, 4), turned(p('세부 계획')), *rows(6, 4)]                   # 쪽 나눔으로 나눈 두 쪽
FILLED = [TITLE, *rows(5, 1), *[p('')]*4, p('세부 계획'), *rows(6, 4)]              # 빈 줄로 채워 나눈 두 쪽
CUT = {'사업': '1', '작업': '지우기', '위치': '0/3'}


@pytest.mark.parametrize('body, edits, sizes', [
    (TURNED, [added('0/14')], [1100]*4+[847]*4),
    (FILLED, [added('0/14')], [1100]*5+[847]*4),
    (FILLED, [added('0/3')], [891]*5+[1100]*4),
    (FILLED, [CUT], [1100]*9),
    (FILLED, [CUT, added('0/14')], [1100]*5+[847]*4)])
def test_only_the_page_that_overflowed_is_pulled(paper, tmp_path, capsys, body, edits, sizes):
    said, pages, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/23'}, edits)
    assert blanks == sizes and len(pages) == 4 and pages[2].startswith('세부계획')         # 둘째 쪽 제목은 제자리에 있다
    assert ('당겼습니다. 1' in said) == (edits != [CUT]) and '쪽이 늘어난' not in said


def test_heading_that_only_happens_to_start_a_page_may_move(paper, tmp_path, capsys):
    """빈 줄 둘을 띄운 제목이 우연히 쪽 맨 위에 온 계획서. 글이 흐르는 대로 두고, 사업의 쪽 수가 그대로면 말하지 않는다."""
    body = [TITLE, *rows(8), p(), p(), p('세부 계획'), *rows(4)]
    said, _, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/17'}, [added('0/3', 3)])
    assert blanks == [1100]*2 and '쪽이 늘어난' not in said


@pytest.mark.parametrize('n, says', [(2, '1 가상 사업: 2줄을 줄이면 제 쪽에 들어갑니다.'), (14, '1 가상 사업: 많이 늘었으니 그대로 두어도 됩니다.')])
def test_advice_is_about_the_page_that_overflowed(paper, tmp_path, capsys, n, says):
    body = [TITLE, *rows(10), turned(p('세부 계획')), *rows(6, 4)]
    said, _, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/23'}, [added('0/3', n)])
    assert says in said and blanks == [1100]*4


def test_fit_claims_only_what_the_finished_file_shows(paper, tmp_path, capsys):
    """앞 사업은 끝내 못 당기고, 뒤 사업은 앞 사업의 둘째 쪽을 함께 쓴다."""
    body = [TITLE, *rows(6, 4), turned(p('세부 계획')), *[p('')]*4, p('마무리'), table([['2', '구름 기록', '담당']], 1), *rows(1, 1), p(''), *rows(1)]
    said, pages, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/18', '2': '0/19-0/23'}, [added('0/3', 6), added('0/20', who='2')])
    assert '당겼습니다. 2\n' in said and '1 가상 사업: 4줄을 줄이면' in said
    assert blanks == [1100]*8+[627]*2 and len(pages) == 5


@pytest.mark.parametrize('args, says', [
    (['check', '계획서.hwpx', '계획서.hwpx'], '하나만 주세요. 견줄 계획서는 --before 뒤에'),
    (['check', '계획서.hwpx', '--before', '작년.hwp'], 'hwp.py convert'),
    (['check', '이름만.hwpx'], 'hwp.py convert'),
    (['fit', '계획서.hwpx', '새.hwpx', '계획서.hwpx'], '--before로 고치기 전 계획서를'),
    (['fit', '계획서.hwpx', '없는폴더/새.hwpx', '--before', '계획서.hwpx'], '저장할 폴더가 없습니다'),
    (['convert', '작년.hwp', '작업본.hwp'], '.hwpx로 끝나게'),
    (['image', '계획서.hwpx', '3쪽', '그림'], '1,3-5처럼'),
    (['image', '계획서.hwpx', '5-3', '그림'], '1,3-5처럼')])
def test_wrong_arguments_are_explained_before_hangul_starts(school, tmp_path, monkeypatch, args, says):
    for name in ('작년.hwp', '이름만.hwpx'):
        (tmp_path/name).write_bytes(b'\xd0\xcf\x11\xe0')          # HWP 파일의 앞머리
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(hwp, 'hangul_all', lambda *_: pytest.fail('한글을 띄웠다'))
    with pytest.raises(Problem, match=re.escape(says)):
        hwp.main(args)


def test_missing_pages_and_unsaved_pdf_are_reported(school, tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(hwp, 'hangul_all', lambda *_: [(True, (2, [], [], []))])
    with pytest.raises(Problem, match='1개는 그림을'):
        hwp.main(['image', str(school), '7~9', str(tmp_path/'그림')])
    assert '✗ 계획서: 이 문서는 2쪽까지입니다.\n' in capsys.readouterr().out
    monkeypatch.setattr(hwp, '_open', lambda *_: None)
    with pytest.raises(RuntimeError, match='PDF로 저장하지 못했습니다'):
        hwp._pdf(MagicMock(), school, tmp_path/'결과.pdf')           # 한글은 저장에 실패해도 오류를 내지 않는다


FULL = '의 글이 가득하다. '*9


@pytest.mark.parametrize('old, new, found', [
    (['별빛'+FULL, '', '세부'+FULL], ['별빛'+FULL+'새 줄', '', '', '세부'+FULL], ['3쪽(글 없음)']),                        # 원래 빈 쪽 옆에 하나 더
    (['별빛'+FULL, '세부'+FULL, '', '숲부'], ['별빛'+FULL+'새 줄', '', '세부'+FULL+'새 줄', '숲부'], ['2쪽(글 없음)']),          # 빈 쪽 하나가 없어지고 다른 데 생김
    (['별빛'+FULL, '숲부', '숲길'+FULL], ['별빛'+FULL+'새 줄', '숲부', '숲길 산책'+FULL], []),                              # 표지 앞뒤의 글만 바뀜
    (['별빛'+FULL, '숲부 계획'], ['별빛'+FULL, '숲길부 계획'], []),                                                      # 표지의 이름만 바뀜
    (['세부 추진 계획과 준비물을 적은 표'+FULL], ['세부 추진 계획과 준비물을 적은 표', '구분'+FULL], ['1쪽(세부 추진 계획과 준비물을'])])     # 표가 밀려 제목만 남음
def test_new_blank_pages_are_found_by_lining_up_the_pages(monkeypatch, tmp_path, capsys, old, new, found):
    look = [dict(pages=pages, tight={}, lengths={}, breaks={}, clipped={}, torn={}, tables=1, kept=1, last=True, cut='') for pages in (new, old)]
    monkeypatch.setattr(hwp, 'both', lambda *_: look)
    src = str(write(tmp_path/'글.hwpx', [[first('앞')]]))
    hwp.main(['check', src, '--before', src])
    out = capsys.readouterr().out
    assert all(w in out for w in found) and ('거의 빈 쪽이 새로 1개' in out) == bool(found)


def test_running_head_is_not_taken_for_the_end_of_the_document(paper, tmp_path, capsys):
    """마지막 구역이 머리말과 그림뿐인 문서. 한글의 쪽 글에는 머리말이 들지 않는다."""
    head = p(raw=f"<hp:ctrl><hp:header><hp:subList>{p('가상초등학교 교육계획')}</hp:subList></hp:header></hp:ctrl>")
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('별빛을 관찰한다.')], [first(), head, picture('image1')]])
    hwp.main(['check', str(src)])
    assert '열기·저장 정상' in capsys.readouterr().out


def test_where_hangul_stopped_is_shown_with_its_words(tmp_path, monkeypatch):
    body = [first('앞'), p('새로 넣은 줄이다.'), table([['구분', '내용'], ['관찰', '달을 본다.']]), p('규정을 적는다.')]
    monkeypatch.setattr(hwp, 'hangul', lambda job, src, dst, *_, seconds=180: write(dst, [[*body[:2], p()]]) and ['앞새로넣은줄이다.'])
    with pytest.raises(Problem, match=re.escape('0/2 문단(구분 내용 관찰 달을 본다.)까지만')):
        hwp.main(['check', str(write(tmp_path/'글.hwpx', [body]))])


def test_only_the_pages_to_measure_are_cut_out(tmp_path):
    """넘친 사업만 떼어 잴 때, 같은 쪽을 쓰는 묶음 제목과 앞 사업, 뒤에 이어져 함께 밀리는 사업까지 담고 범위는 새 문서의 것으로 옮긴다."""
    body = [first('앞'), p('묶음 하나', 3), p('사업 가', 1), p('본다.'), p('사업 나', 1), p('적는다.'), p(''), p('사업 다', 1), p('걷는다.'), p('사업 라', 1), p('논다.'), p(''), p('')]
    path = write(tmp_path/'글.hwpx', [body, [first('둘째 구역'), p('사업 마', 1), p('쉰다.')]])
    book = Book(path)
    for i in (1, 7, 9):
        book.tops(0)[i].set('pageBreak', '1')
    parts = {'가': '0/2-0/3', '나': '0/4-0/6', '다': '0/7-0/8', '라': '0/9-0/12', '마': '1/1-1/2'}
    assert hwp.corner(book, parts, ['나']) == [(0, 1, 7)]                      # 앞 사업과 묶음 제목이 있는 쪽의 처음부터
    runs = hwp.corner(book, parts, ['가', '라', '마'])
    assert runs == [(0, 1, 7), (0, 9, 13), (1, 0, 3)]
    where = hwp.replaced(parts, runs)
    assert where == {'가': '0/1-0/2', '나': '0/3-0/5', '라': '0/6-0/9', '마': '1/1-1/2'} and [hwp.back(runs, *at) for at in ((0, 0), (0, 5), (0, 6), (0, 9), (1, 2))] == [(0, 1), (0, 6), (0, 9), (0, 12), (1, 2)]
    save_clip(book, clip(book, runs, False), tmp_path/'떼어 낸 것.hwpx')         # 끝의 빈 줄도 담아야 범위가 맞는다
    small = Book(tmp_path/'떼어 낸 것.hwpx')
    assert [text(small.tops(int(v[0]))[int(v.split('-')[0].split('/')[1])]) for v in where.values()] == ['사업 가', '사업 나', '사업 라', '사업 마'] and len(small.tops(0)) == 10


def test_reading_files_tell_how_many_lines_fit(tmp_path):
    path = filled_page(tmp_path, 60000)
    plan = dump(tmp_path/'표.json', {'부서': [], '고침': [], '정할것': [], '사업': [{'번호': str(n), '이름': name, '부서': '하늘부', '범위': f'0/{i}-0/{i+hi}'} for n, name, i, hi in ((1, '별빛 관찰', 1, 2), (2, '구름 기록', 4, 1))]})
    outline.main([str(path), '--table', str(plan), '--read', str(tmp_path/'읽기')])
    heads = [s for s in next((tmp_path/'읽기').glob('*.txt')).read_text(encoding='utf-8').split('\n') if s.startswith('── ')]
    assert heads[0].endswith('쪽을 넘기지 않고 13줄 더 넣을 수 있음') and lines.rooms(Book(path), json.loads(plan.read_text(encoding='utf-8'))['사업'])['1'] == 13


def test_programs_only_in_the_front_need_a_decision(tmp_path):
    def title(code, name):
        return table([[code, name, '김하늘']], 1)

    src = write(tmp_path/'글.hwpx', [[first('앞'), title('2-1-8-1', '생각 키움 독서'), p('읽는다.'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), title('1-1-1-2', '구름 기록'), p('적는다.'),
                                    title('1-1-1-3', '비 재기'), p('잰다.'), p('부록', 2)]])
    outline.main([str(src), '--map', '부서=0/3', '사업=0/4,0/6,0/8', '끝=0/10', '--out', str(tmp_path/'표.json')])
    rows = json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['살필것']
    assert [(r['무엇'], r['결정']) for r in rows] == [('부서 계획 밖에 본문이 있는 사업: [0/1] 2-1-8-1 생각 키움 독서', '')]          # 담당 이름은 옮기지 않는다


def test_names_left_by_replace_everywhere_are_told_before_applying(tmp_path):
    """이름인지 알 수 없어 남길 곳과, 이름이 든 더 긴 말은 반영하기 전에 알려야 사업표에서 바로잡는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('학교생활 부적응 학생을 돕는다.'), p('학교 생활 부적응자를 찾는다.'), p('학교생활부적응위원회를 연다.')]])
    t = {'부서': [], '사업': [], '정할것': [], '고침': [{'사업': '', '작업': '모두 바꾸기', '위치': '0/1-0/3', '지금': '학교생활 부적응', '바꿀': '학교 적응', '갈래': '이름', '왜': '이름이 바뀌었다'}]}
    stop, look, *_ = sheet.verify(t, Book(src), [], {})
    out = '\n'.join(look)
    assert not stop and '고침 1: ' in out and ('바꾸지 않을 곳' in out or '더 긴 말도 바뀝니다' in out)


def test_a_sentence_across_two_pages_shows_both(tmp_path, monkeypatch):
    pages = ['앞쪽 글 관찰한 날마다 하늘빛과 구름의', '모양을 색연필로 칠해 남긴다. 다음 글', '관계없는 쪽']

    class Fake:
        PageCount = len(pages)

        def GetPageText(self, i, option):
            return pages[i]

        def CreatePageImage(self, path, i, *rest):
            return True

    monkeypatch.setattr(hwp, '_open', lambda h, src: None)
    words = [(re.sub(r'\s', '', '관찰한 날마다 하늘빛과 구름의 모양을 색연필로 칠해 남긴다.'),)]
    assert [n for n, _ in hwp._images(Fake(), 'x', [], words, str(tmp_path))[1]] == [1, 2]
    assert [n for n, _ in hwp._images(Fake(), 'x', [], [('관계없는쪽',)], str(tmp_path))[1]] == [3]


def test_short_names_of_the_person_in_charge_are_understood():
    """교무기획부의 일을 '교무부장'이라고 적은 업무분장이 많다. 다른 부서로 보고 물으면 부서가 답할 것이 늘어난다."""
    from hwpx import in_charge
    assert in_charge('교무기획부', '교무부장') and in_charge('생활안전부', '생활부') and in_charge('방과후·돌봄부', '돌봄전담사') and in_charge('숲부', '숲부')
    assert not in_charge('교무기획부', '교육과정부장') and not in_charge('하늘부', '숲부') and not in_charge('하늘부', '교감')


def test_task_numbers_follow_the_name_in_the_row(tmp_path, capsys):
    """학교 사업 번호가 과제 번호와 같은 꼴이어도, 비고에 다른 사업의 이름이 있어도 그 줄의 사업을 찾는다. 다시 돌려도 확인은 남는다."""
    rows = [['사업', '서울교육 과제', '비고'], ['별빛 관찰', '2-1-7', ''], ['구름 기록', '1-1-1', ''], ['과학 축제', '2-1-9', '별빛 관찰 교실과 함께 운영'], ['별빛 관찰 교실', '1-1-4', '']]
    src = write(tmp_path/'글.hwpx', [[first('앞'), table(rows), p('본문')]])
    plan = dump(tmp_path/'표.json', {'부서': [], '정할것': [], '고침': [], '사업': [{'번호': c, '이름': n, '부서': '하늘부', '범위': '', '과제': t} for c, n, t in (
        ('1-1-1', '별빛 관찰', ['3-2-1']), ('1-1-2', '구름 기록', ['3-2-2']), ('1-1-3', '과학 축제', []), ('1-1-4', '별빛 관찰 교실', ['3-2-4']))]})
    sheet.main([str(plan), '--codes', str(src)])
    out, t = capsys.readouterr().out, json.loads(plan.read_text(encoding='utf-8'))
    assert [(r['위치'], r['지금'], r['바꿀']) for r in t['고침']] == [('0/1#0:1,1', '2-1-7', '3-2-1'), ('0/1#0:2,1', '1-1-1', '3-2-2')]
    assert '1곳은 이름을 읽고' in out and '0/1#0:3,1' in out           # 과제를 잇지 않은 줄은 알린다. 마지막 줄은 학교의 사업 번호다
    sheet.main([str(plan), '--ok', '전부'])
    sheet.main([str(plan), '--codes', str(src)])
    assert [r['확인'] for r in json.loads(plan.read_text(encoding='utf-8'))['고침']] == ['승인', '승인']


def test_page_numbers_do_not_stick_to_the_first_words(tmp_path):
    import pymupdf as fitz
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 40), '12', fontname='korea')
    page.insert_text((72, 80), '3회 이상 별빛 관찰 운영', fontname='korea')
    page.insert_text((72, 110), '참여 인원', fontname='korea')
    page.insert_text((72, 140), '45', fontname='korea')
    page.insert_text((72, 170), '모둠별 활동', fontname='korea')
    page.insert_text((72, 200), '끝맺는 글', fontname='korea')
    doc.save(tmp_path/'계획.pdf')
    pages, _ = sheet.read_pdf(tmp_path/'계획.pdf')
    assert sheet.quoted('3회 이상 별빛 관찰 운영', pages, 1) == 1 and '참여인원45모둠별활동' in pages[0]


def test_marks_and_words_can_come_together(school, plan_pdf, tmp_path):
    t, src = filled(school), tmp_path/'표.json'
    row = {'왜': '까닭', '갈래': '학교', '중요': '권장', '확인': ''}
    t['고침'] = [{'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/5', '지금': '밤하늘', '바꿀': '새벽하늘', **row}, {'사업': '1-1-1-1', '작업': '바꾸기', '위치': '0/6', '지금': '연 2회', '바꿀': '연 3회', **row}]
    dump(src, t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    wb = load_workbook(tmp_path/'표.xlsx')
    ws = wb['3 고칠 문장']
    ws.cell(2, [c.value for c in ws[1]].index('확인')+1).value = '승인'
    wb.save(tmp_path/'표.xlsx')
    sheet.main([str(src), '--marks', str(tmp_path/'표.xlsx'), '--no', '고침2'])
    assert [r['확인'] for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == ['승인', '제외']


def test_titles_clipped_or_torn_from_the_start_are_found_and_fixed(paper, tmp_path, monkeypatch, capsys):
    """원래부터 글자가 잘리던 제목 상자와 두 쪽에 걸쳐 갈라진 제목 상자는 직전본과 견주어서는 보이지 않는다."""
    body = [first('앞'), table([['1-1', '탐구하는 학교', '하늘부']], 3), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), table([['1-2', '걷는 학교', '하늘부']], 3), table([['2', '숲길 걷기', '담당']], 1), p('걷는다.'), p('더 걷는다.')]
    src = write(tmp_path/'계획서.hwpx', [[s.replace('<hp:inMargin', '<hp:pos treatAsChar="0"/><hp:inMargin') for s in body]])
    plan = dump(tmp_path/'표.json', {'부서': [], '정할것': [], '사업': [{'번호': n, '이름': name, '부서': '하늘부', '범위': f'0/{i}-0/{j}', '제목묶음': f'0/{i-1}'} for n, name, i, j in (('1', '별빛 관찰', 2, 3), ('2', '숲길 걷기', 5, 7))],
                                     '고침': [{'사업': '2', '작업': '바꾸기', '위치': '0/7', '지금': '더 걷는다', '바꿀': '오래 걷는다', '왜': '까닭'}]})
    apply.main([str(src), str(plan), str(tmp_path/'v02.hwpx'), '--all'])

    def spoiled(job, a, b, *rest, seconds=180):
        out = lay(a, b, *rest)
        book = Book(b)
        for i, q in enumerate(book.tops(0)):
            if text(q).startswith('1-1') and tables_of(q)['0'].find('.//'+P+'cellSz').get('height') < '3000':
                ET.SubElement(ET.SubElement(q.find('.//'+P+'subList/'+P+'p'), P+'linesegarray'), P+'lineseg', vertpos='0', vertsize='2400', spacing='600')     # 두 줄이 된 제목
            if text(q).startswith('1-2') and q.get('pageBreak') != '1':
                q.find(P+'linesegarray/'+P+'lineseg').set('vertpos', '19000')
                book.tops(0)[i+1].find(P+'linesegarray/'+P+'lineseg').set('vertpos', '1500')
        Path(b).unlink()
        book.save(b)
        return out

    monkeypatch.setattr(hwp, 'hangul', spoiled)
    hwp.main(['check', str(tmp_path/'v02.hwpx'), '--before', str(src)])
    assert '두 쪽에 걸쳐 갈라진 제목 상자 2곳' in capsys.readouterr().out
    hwp.main(['fit', str(tmp_path/'v02.hwpx'), str(tmp_path/'v03.hwpx'), '--before', str(src)])
    out, tops = capsys.readouterr().out, Book(tmp_path/'v03.hwpx').tops(0)
    assert '제목 상자 1곳의 높이도 늘렸습니다' in out and '갈라진 제목 상자 1곳은' in out
    assert tops[4].get('pageBreak') == '1' and tops[1].get('pageBreak') != '1' and '두 쪽에' not in out.split('시작하게 했습니다')[1]


def test_a_day_moved_off_a_holiday_keeps_its_date():
    """월요일이 쉬는 날이라 화요일로 늦춘 일정에 요일만 옛것이 남았다."""
    line = '10. 5.(월)~10. 8.(금)'
    off = lambda day: (day.month, day.day) == (10, 4)          # noqa: E731
    assert next(iter(proof.dates(FakeBook(line), 2027, off, None)))[3] in '10. 5.(화)~10. 8.(금)'
    assert next(iter(proof.dates(FakeBook(line), 2027, proof.known_holiday, None)))[3] in '10. 5.(화)~10. 8.(금)'          # 개천절이 일요일이라 4일이 대체공휴일이다
    assert [d for d in (dt.date(2027, 1, 1)+dt.timedelta(k) for k in range(365)) if proof.known_holiday(d) and (d.month, d.day) not in proof.SOLAR and d not in proof.LUNAR] == [
        dt.date(2027, 5, 3), dt.date(2027, 7, 19), dt.date(2027, 8, 16), dt.date(2027, 10, 4), dt.date(2027, 10, 11), dt.date(2027, 12, 27)]
    assert next(iter(proof.dates(FakeBook('3. 9.(월)~2028. 2. 4.(금)'), 2027, off, None)))[5]          # 한 해 내내 하는 일이면 묻는다


# ── 선생님의 결정은 말없이 바뀌거나 사라지지 않는다 ──
def test_a_cell_rewritten_whole_does_not_hide_a_smaller_fix(school, plan_pdf, tmp_path, capsys):
    """요일을 고친 '바꾸기'가 든 칸을 다른 판정이 '칸'으로 통째로 갈면, 고쳤다고 적히는데 문서에는 남지 않는다."""
    small, whole = {**WALK, '지금': '4월', '바꿀': '5월'}, {**WALK, '작업': '칸', '위치': '0/13#0:1,1', '지금': '', '바꿀': '4월 셋째 주'}
    for where in ('0/13', '0/13#0:1', '0/13#0:1,1'):
        t = {**filled(school), '고침': [{**small, '위치': where}, dict(whole)]}
        with pytest.raises(Problem):
            sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
        assert "고침 1('바꾸기')과(와) 2('칸'): 같은 칸을 따로" in capsys.readouterr().out
    t['고침'][0]['확인'] = '제외'
    assert not sheet.twins(t, Book(school))
    t['고침'][0] = {**small, '위치': '0/13#0:2,1', '지금': '10월'}         # 다른 칸이다
    assert not sheet.twins(t, Book(school))


def test_a_new_program_stays_in_the_chosen_department_when_its_text_changes(school, plan_pdf, tmp_path, capsys):
    src, one = dump(tmp_path/'사업표.json', filled(school)), tmp_path/'01.json'
    merged(src, dump(one, new_program('9', '달빛 산책', '숲부', '달빛을 보며 날마다 걷고 간식을 먹는다.')))

    def change(wb):
        wb['2 옮기거나 새로 넣을 사업']['D2'], wb['2 옮기거나 새로 넣을 사업']['G2'] = '하늘부', '승인'
    marked(src, school, plan_pdf, tmp_path, change)
    dump(one, new_program('9', '달빛 산책', '숲부', '달빛을 보며 걷는다.'))                   # 쪽이 넘쳐 글을 줄였다
    for _ in range(3):
        t = merged(src, one)
        assert [t['사업'][4]['부서'], t['고침'][0]['위치'], t['고침'][0]['확인'], t['고침'][0]['순번']] == ['하늘부', '하늘부', '', 2]
    assert '(승인): 판정 파일에서 바뀌어 고침 2이(가) 되었습니다' in capsys.readouterr().out
    names = [text(q) for q in run(school, tmp_path, t)[0].tops(0)]
    assert names.index('9달빛 산책담당') < names.index('숲부')
    part = new_program('9', '달빛 산책', '하늘부', '달빛을 보며 걷는다.')
    part['고침'][0]['위치'] = '숲부'
    merged(src, dump(one, {**part, '고침': [{**part['고침'][0], '본문': [['0/11', '9 | 달빛 산책 | 담당']]}]}))
    with pytest.raises(Problem):
        sheet.main([str(src), str(school), str(plan_pdf)])
    assert "9 달빛 산책: 사업의 부서는 '하늘부'인데 '새 사업' 고침의 위치는 '숲부'입니다" in capsys.readouterr().out


def test_names_replaced_everywhere_are_told_where_they_changed(school, tmp_path):
    """이름이 부서 안에만 있거나 앞쪽 표에만 있어도 모든 폴더가 나오고, '앞장과 부록'에는 부서 밖에서 바뀐 것만 실린다."""
    row = {'사업': '', '작업': '모두 바꾸기', '위치': '전체', '왜': '이름이 바뀌었다', '중요': '꼭'}
    t = filled(school)
    t['고침'] = [{**row, '지금': '나무', '바꿀': '큰키나무'}, {**row, '위치': '0/1', '지금': '별빛 관찰', '바꿀': '별빛 보기', '알릴부서': '하늘부'}, {**row, '지금': '숲길 걷기', '바꿀': '숲길 산책'},
               {'사업': '', '작업': '참고', '위치': '', '바꿀': '체험 버스를 신청할 수 있다.', '왜': '쓸 수 있는 지원'}]
    t['정할것'] = [{'물음': '언제 하나요?', '추천': '4월', '부서': '', '답': ''}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    told = {d: sorted((r[1], r[3]) for r in dept_rows(tmp_path, d, '바뀐 문장')) for d in ('하늘부', '숲부', split.REST)}
    assert told == {'하늘부': [('이름 바꿈', '별빛 보기')], '숲부': [('이름 바꿈 1곳', '숲길 산책'), ('이름 바꿈 2곳', '큰키나무')], split.REST: [('이름 바꿈 1곳', '별빛 보기'), ('이름 바꿈 1곳', '숲길 산책')]}
    assert not dept_rows(tmp_path, split.REST, '확인할 것') and not dept_rows(tmp_path, split.REST, '참고할 지원')
@pytest.mark.parametrize('line, want', [
    ('과학의 달 4. 1.(수)~4. 30.(목)', '4. 1.(목)~4. 30.(금)'), ('4월 1일(수)부터 30일(목)까지', '4월 1일(목)부터 30일(금)'), ('2. 1.(월)~2. 28.(일)', '2. 1.(화)~2. 29.(화)'),
    ('운영 기간 2027. 3. 1.(일) ~ 2028. 2. 28.(일)', '2027. 3. 1.(월) ~ 2028. 2. 29.(화)'), ('운영 기간 2027. 3. 3.(화) ~ 2028. 2. 28.(일)', '2027. 3. 2.(화) ~ 2028. 2. 29.(화)'),
    ('상담 4. 20.(월)~4. 30.(목)', '4. 19.(월)~4. 29.(목)')])         # 한쪽만 말일이면 요일을 보고 잡은 기간이다
def test_a_whole_month_or_school_year_keeps_its_dates(line, want):
    """연도를 올리면 '4. 1.(수)~4. 30.(목)'은 양쪽 요일이 다 틀린다. 날짜를 옮기면 3. 31.~4. 29.가 된다."""
    (old, new), = looked(FakeBook(line))
    assert new == want and looked(FakeBook(line.replace(old, new))) == []          # 3월 1일이 쉬는 날이라고 다시 묻지 않는다


@pytest.mark.parametrize('line, want', [
    ('기간 2027. 3. ~ 2028. 2. (발표회 11. 4.(수))', ['11. 3.(수)']), ('운영 2027. 3. 2.(화)~2028. 2. 25.(금), 신입생은 4월 8일(수)부터', ['4월 7일(수)']),
    ('운영 2027. 3. 2. ~ 2028. 2. 28., 상담주간 9. 6. ~ 9. 10.', ['2027. 3. 2. ~ 2028. 2. 29.']), ('졸업식 2028. 1. 7.(금), 입학식 3. 2.(목)', []), ('2028. 2. 1.(월)~3. 31.(목)', ['2028. 2. 1.(화)~3. 31.(금)'])])
def test_a_year_at_the_end_of_the_school_year_is_not_carried_further(line, want):
    """학년도 끝의 '2028. 2.' 뒤에 적은 11월은 2027년이다. 요일이 이듬해와 맞거나 그 기간의 끝이면 이듬해다."""
    assert [new for _, new in looked(FakeBook(line))] == want


def across(rows, wide):
    """가로로 합친 칸이 있는 표. wide는 {(행, 열): 합친 칸 수}이고 가려진 칸은 None으로 둔다."""
    s = table(rows)
    for (r, c), n in wide.items():
        at = f'<hp:cellAddr colAddr="{c}" rowAddr="{r}"/><hp:cellSpan colSpan="'
        s = s.replace(at+'1"', f'{at}{n}"')
    return s


FUNDS = [['항목', '학교예산', '교육청'], ['강사비', '100,000원', '200,000원'], ['교재', '50,000원', '70,000원']]


@pytest.mark.parametrize('rows, wide', [
    ([*FUNDS, ['계', '420,000원', None]], {(3, 1): 2}), ([*FUNDS, ['소계', '150,000원', '270,000원'], ['총계', '420,000원', None]], {(4, 1): 2}),       # 재원 두 열을 한 칸에 더한 총계
    ([*FUNDS[:2], ['교재', '50,000원', ''], ['계', '350,000원', None]], {(3, 1): 2}), ([*FUNDS[:2], ['교재', '50,000원', '70,000원(예정)'], ['계', '420,000원', None]], {(3, 1): 2}),
    ([['항목', '금액']*2, ['강사비', '100,000원', '간식비', '50,000원'], ['재료비', '200,000원', '인쇄비', '70,000원'], ['계', None, None, '420,000원']], {(3, 0): 3}),       # 나란히 두 번 늘어놓은 표
    ([['항목', '예산액', '집행액', '집행률'], ['강사비', '1,000,000원', '950,000원', '95%'], ['재료비', '500,000원', '400,000원', '80%'], ['계', '1,500,000원', '1,350,000원', '90%']], {}),
    ([['항목', '집행률'], ['강사비', '100%'], ['재료비', '99.8%'], ['계', '100%']], {}), ([['대상', '만족', '불만족'], ['학생', '85.2%', '14.8%'], ['학부모', '78.4%', '21.6%'], ['계', '82.1%', '17.9%']], {}),
    ([['응답(여럿 고름)', '비율'], ['급식', '45%'], ['시설', '60%'], ['수업', '70%'], ['계', '100%']], {}),
    ([['월', '금액', '누계'], ['3월', '100,000원', '100,000원'], ['4월', '200,000원', '300,000원'], ['5월', '300,000원', '600,000원'], ['계', '600,000원', '600,000원']], {})])
def test_right_totals_of_columns_rates_and_running_sums_are_left_alone(tmp_path, rows, wide):
    assert proof.totals(Book(write(tmp_path/'a.hwpx', [[first(), across(rows, wide)]])), None) == []


@pytest.mark.parametrize('rows, wide, want', [
    ([*FUNDS, ['계', '430,000원', None]], {(3, 1): 2}, [('3,1', '위 금액의 합은 420,000인데 430,000')]), ([*FUNDS, ['계', '150,000원', '280,000원']], {}, [('3,2', '위 금액의 합은 270,000인데 280,000')]),
    ([['항목', '단가', '인원', '금액'], ['강사비', '50,000원', '2명', '100,000원'], ['간식비', '5,000원', '30명', '150,000원'], ['계', '300,000원', None, None]], {(3, 1): 3}, [('3,1', '위 금액의 합은 250,000인데 300,000')]),
    ([['항목', '산출식', '금액'], ['책', '10,000원*3권', '30,000원'], ['간식', '1,000원*20명', '20,000원'], ['계', '60,000원', None]], {(3, 1): 2}, [('3,1', '위 금액의 합은 50,000인데 60,000')]),
    ([['항목', '금액'], ['강사비', '100,000원'], ['교재', '200,000원'], ['버스', '300,000원'], ['계', '300,000원']], {}, [('4,1', '위 금액의 합은 600,000인데 300,000')]),          # 줄을 더하고 계는 두었다. 누계 열이 아니면 끝줄과 같아도 틀린 것이다
    ([['영역', '비율'], ['수행', '60%'], ['지필', '60%'], ['계', '100%']], {}, [('3,1', '위 비율의 합은 120인데 100')])])
def test_wrong_totals_over_columns_are_found(tmp_path, rows, wide, want):
    assert [(r[0].split(':')[1], r[3]) for r in proof.totals(Book(write(tmp_path/'a.hwpx', [[first(), across(rows, wide)]])), None)] == want


@pytest.mark.parametrize('programs, names', [
    ([('1-1-1', '별빛 관찰하기', '하늘부'), ('1-1-2', '구름 기록하기', '하늘부'), ('1-1-2', '바람 세기 재기', '하늘부'), ('2-1-1', '숲길 걷기 활동', '숲부')], ['1-1-1', '1-1-2(1)', '1-1-2(2)', '2-1-1']),
    ([('1-1-1', '별빛 관찰하기', '하늘부'), ('1-1-2', '구름 기록하기', '하늘부'), ('1-1-1', '숲길 걷기 활동', '숲부')], ['하늘부 1-1-1', '하늘부 1-1-2', '숲부 1-1-1'])])
def test_front_tables_that_match_the_plan_are_left_alone(tmp_path, programs, names):
    """겹친 번호에 도구가 붙인 '(1)'과 부서 이름은 계획서에 없는 글이다. 떼고 견주어야 맞는 표를 틀렸다고 하거나 사업 번호를 과제 번호로 바꾸지 않는다."""
    body = [first('앞'), table([['번호와 사업', '부서']]+[[f'{c} {n}', d] for c, n, d in programs]),
            table([['번호', '사업', '과제', '부서']]+[[c, n, f'2-9-{k}', d] for k, (c, n, d) in enumerate(programs, 1)])]
    at = {'부서': [], '사업': []}
    for k, (code, name, dept) in enumerate(programs):
        if dept not in [d for *_, d in programs[:k]]:
            at['부서'].append(f'0/{len(body)}')
            body.append(box(dept))
        at['사업'].append(f'0/{len(body)}')
        body += [table([[code, name, '담당']], 1), p('한다.')]
    src, plan = write(tmp_path/'글.hwpx', [[*body, p('부록', 2)]]), tmp_path/'표.json'
    outline.main([str(src), '--map', *(f"{k}={','.join(v)}" for k, v in at.items()), f'끝=0/{len(body)}', '--out', str(plan)])
    outline.main([str(src), '--table', str(plan), '--overlap'])
    t = json.loads(plan.read_text(encoding='utf-8'))
    assert [x['번호'] for x in t['사업']] == names and t['살필것'] == []
    for k, x in enumerate(t['사업'], 1):
        x['과제'] = [f'3-1-{k}']
    sheet.main([str(dump(plan, t)), '--codes', str(src)])
    assert [(r['위치'], r['지금'], r['바꿀']) for r in json.loads(plan.read_text(encoding='utf-8'))['고침']] == [
        (f'0/2#0:{k},2', f'2-9-{k}', f'3-1-{k}') for k in range(1, len(names)+1)]          # 과제 번호 칸만 바꾼다


def owners(tmp_path, programs, rows):
    t = {'사업': [{'번호': c, '이름': n, '부서': d, '범위': ''} for c, n, d in programs]}
    outline.name_codes(t['사업'])
    return outline.table_owners(Book(write(tmp_path/'글.hwpx', [[first('앞'), table(rows)]])), t)


def test_a_row_may_belong_to_another_program_with_the_same_name(tmp_path):
    programs = [('1-1-1', '학교 안전 교육', '하늘부'), ('2-1-1', '학교 안전 교육', '숲부'), ('1-1-2', '별빛 관찰하기(1학기)', '하늘부'), ('1-1-3', '별빛 관찰하기(2학기)', '하늘부')]
    assert owners(tmp_path, programs, [['번호와 사업', '부서']]+[[f'{c} {n}', d] for c, n, d in programs]) == []


def test_a_shared_code_is_not_taken_for_a_swap(tmp_path):
    """부서마다 번호가 되풀이되면 표의 번호가 다른 부서의 것과도 같다. 이름과 번호가 함께 바뀐 줄에만 '서로 바뀐 것일 수 있다'고 한다."""
    out = owners(tmp_path, [('1-1-1', '별빛 관찰하기', '하늘부'), ('1-1-2', '구름 기록하기', '하늘부'), ('1-1-1', '숲길 걷기 활동', '숲부'), ('1-1-2', '나무 이름표 달기', '숲부')],
                 [['번호', '사업', '부서'], ['1-1-2', '구름 기록하기', '숲부'], ['1-1-2', '별빛 관찰하기', '숲부']])
    assert out[0] == '하늘부 1-1-2 구름 기록하기: 본문은 하늘부, 표[0/1#0:1]는 숲부' and "표의 번호 1-1-2은 본문에서 '나무 이름표 달기'(숲부)" in out[1] and len(out) == 2


@pytest.mark.parametrize('places, want', [
    ([(0, 3000, 66000), (68000, 71000, 81000)], {'1': 1, '2': 1}), ([(0, 3000, 40000), (42000, 45000, 60000), (62000, 65000, 81000)], {'1': 1, '2': 1, '3': 1}),
    ([(0, 3000, 66000), (68000, 71000, 74000)], {'1': 5, '2': 5}), ([(0, 3000, 81000), (0, 3000, 66000)], {'1': 1, '2': 9}),
    ([(0, 3000, 66000), (68000, 71000, 2000)], {})])            # 아래 사업이 다음 쪽까지 이어져 자리가 넉넉하다
def test_programs_on_one_page_share_its_room(tmp_path, places, want):
    """한 쪽을 나눠 쓰는 앞 사업에 글을 넣으면 아래 사업이 밀린다. 앞 사업의 끝부터 쪽 끝까지를 빈자리로 세면 안 된다."""
    places = [*places, *[(0, 3000, 40000)]*4]           # 나머지는 저마다 제 쪽에 있고 자리가 넉넉하다
    path = write(tmp_path/'글.hwpx', [[first('앞')]+[q for n in range(len(places)) for q in (table([[str(n+1), '가상 사업', '담당']], 1), p('첫 줄'), p('끝 줄'))]])
    book = Book(path)
    for q, at in zip(book.tops(0)[1:], (at for row in places for at in row), strict=True):
        q.find(P+'linesegarray/'+P+'lineseg').attrib.update({'vertpos': str(at), 'vertsize': '1100', 'spacing': '660', 'horzsize': '22000'})
    assert lines.rooms(book, [{'번호': str(n+1), '이름': '가상 사업', '범위': f'0/{3*n+1}-0/{3*n+3}'} for n in range(len(places))]) == want
def test_a_program_may_end_with_a_blank_page(paper, tmp_path, capsys):
    """사업 뒤에 '쪽 나눔이 걸린 빈 줄 + MEMO' 쪽이 있으면 사업이 그 빈 줄로 끝난다. 떼어 잴 때 끝의 빈 줄을 버리면 범위가 어긋난다."""
    said, pages, blanks = fitted(tmp_path, capsys, [TITLE, *rows(6, 4), turned(p()), p('MEMO')], {'1': '0/2-0/13'}, [added('0/3')])
    assert '당겼습니다. 1\n' in said and blanks == [869]*4+[1100] and [t[:4] for t in pages] == ['가상교육', '1별빛관', 'MEMO', '부록']


@pytest.mark.parametrize('job', [['check'], ['fit', '맞춤.hwpx']])
def test_where_hangul_stopped_is_told_before_counting_pages(school, tmp_path, monkeypatch, job):
    """줄 정보를 지운 사본에서 읽기가 끊기면, 그 뒤 사업의 쪽을 세다가 파이썬 오류로 끝나지 않고 끊긴 자리를 알린다."""
    def stops(_, src, dst, *marks, seconds=180):
        out, book = lay(src, dst, *marks), Book(dst)
        for q in book.tops(0)[7:] if '새줄이다' in ''.join(out[0] if marks and marks[0] else out) else ():
            q.getparent().remove(q)
        Path(dst).unlink()
        book.save(dst)
        return out

    monkeypatch.setattr(hwp, 'hangul', stops)
    monkeypatch.chdir(tmp_path)
    run(school, tmp_path, {**filled(school), '고침': [{'작업': '넣기', '위치': '0/5', '바꿀': '새 줄이다.'}]})
    with pytest.raises(Problem, match=re.escape('결과.hwpx: 한글이 읽은 표가 3개입니다')+'.*'+re.escape('0/6 문단(새 줄이다.)까지만')):
        hwp.main([job[0], '결과.hwpx', *job[1:], '--before', str(school)])


# ── 처음 보는 AI가 헤맨 곳 ──
def test_missing_words_say_where_they_differ(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('학부모 상담주간을 학기마다 한 주씩 “저녁 상담”과 함께 운영한다.')]]))
    from hwpx import find_once
    with pytest.raises(Problem, match='그다음이 다릅니다') as e:
        find_once(book.tops(0)[1:], '학부모 상담주간을 학기마다 한 번씩 운영한다.', '')
    assert '[주씩' in str(e.value) and '[번씩' in str(e.value)
    with pytest.raises(Problem) as e:
        find_once(book.tops(0)[1:], '전혀 다른 문장이다.', '')
    assert '다릅니다' not in str(e.value)


def test_a_wrongly_read_department_can_be_given_with_the_name(tmp_path):
    """표지 없이 영역별로 짠 계획서에서는 제목 옆 부서를 잘못 읽을 때가 있다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['학생 참여형', '수업 교육 연구']], 1), p('본다.'), table([['별빛 관찰', '하늘부']], 1), p('적는다.'), p('부록', 2)]])
    outline.main([str(src), '--map', '사업=0/1:학생 참여형 수업|교육연구부,0/3', '끝=0/5', '--out', str(tmp_path/'표.json')])
    rows = json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['사업']
    assert (rows[0]['이름'], rows[0]['부서']) == ('학생 참여형 수업', '교육연구부') and rows[1]['부서'] == '하늘부'


def test_only_other_departments_and_teams_are_asked_about():
    """'보건교사'나 '사서교사'라고 적힌 담당은 어느 부서의 일인지 알 수 없다. 사업마다 묻지 않는다."""
    from hwpx import elsewhere
    depts = ['하늘부', '교무기획부', '인성생활부']
    assert elsewhere('교무부장', '하늘부', depts) and elsewhere('교육지원팀', '하늘부', depts) and elsewhere('늘봄지원실장', '하늘부', depts)
    assert not any(elsewhere(who, '하늘부', depts) for who in ('보건교사(보건교육)', '사서교사', '3학년 부장', '하늘부 부장', ''))
    assert not elsewhere('생활부장', '인성생활부', depts)


def test_reasons_may_be_written_in_other_words(tmp_path):
    part = dump(tmp_path/'01.json', {'고침': [{'작업': '넣기', '위치': '0/1', '바꿀': '한 줄', '갈래': k, '왜': '까닭'} for k in ('새 의무', '의무(신규)', '새과제', '금액')]})
    got, wrong = sheet.read_part(part)
    assert not wrong and [r['갈래'] for r in got['고침']] == ['의무', '의무', '새 과제', '금액']


def test_a_title_is_not_excused_by_another_title():
    """제목마다 담당 이름을 오른쪽으로 밀려고 빈칸을 잔뜩 넣는다. 빈칸이 같다고 다른 제목의 옛 흠을 이 제목의 것으로 보면 안 된다."""
    before = {'tight': {(0, 1, '글상자 1'): (1500, '꿈과 끼를 키우는 방과후'+' '*30+'돌봄부(가나다)')}}
    after = {'tight': {(0, 1, '글상자 1'): (1500, '꿈과 끼를 키우는 방과후'+' '*28+'방과후·돌봄부(가나다)'), (0, 9, '글상자 1'): (1500, '내실 있고 안전한 저녁교실'+' '*28+'방과후·돌봄부(라마바)')}}
    assert list(hwp.new_tight(after, before)) == [(0, 9, '글상자 1')]


def test_rows_of_a_new_table_follow_the_model(tmp_path):
    """제목 아래 첫 행과 끝 행의 테두리는 가운데 행과 다르다. 새 표도 그 차례를 따른다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['구분', '시기'], ['봄', '4월'], ['여름', '7월'], ['가을', '10월']])]])
    book = Book(src)
    rows = outer_tables(book.tops(0)[1])[0].findall(P+'tr')
    for n, tr in enumerate(rows):
        for tc in tr.findall(P+'tc'):
            tc.set('borderFillIDRef', str(10+n))
    apply.refill(outer_tables(book.tops(0)[1])[0], [['구분', '시기'], *[[str(k), '3월'] for k in range(5)]], apply.Editor(book, {'부서': [], '사업': [], '고침': []}, '#FF0000').colors)
    assert [tr.find(P+'tc').get('borderFillIDRef') for tr in outer_tables(book.tops(0)[1])[0].findall(P+'tr')] == ['10', '11', '12', '12', '12', '13']


# ── 엑셀에서 손대신 칸만 옮기고, 보지 못하신 것은 승인으로 치지 않는다 ──
def workbook_of(src, school, plan_pdf, name='엑셀.xlsx'):
    sheet.main([str(src), str(school), str(plan_pdf), str(src.with_name(name))])
    return src.with_name(name)


def written(path, *cells, name=None):
    """엑셀에 (시트 앞 글자, 순번이나 번호, 머리글, 글)을 적는다. name을 주면 사본에 적는다."""
    wb = load_workbook(path)
    for lead, n, head, value in cells:
        ws = next(ws for ws in wb if ws.title.startswith(lead))
        names = [c.value for c in ws[1]]
        next(r for r in ws.iter_rows(min_row=2) if str(r[0].value) == str(n))[names.index(head)].value = value
    path = path.with_name(name or path.name)
    wb.save(path)
    return path


def back(src, path, *more):
    """엑셀을 읽은 뒤의 사업표."""
    sheet.main([str(src), '--marks', str(path), *more])
    return json.loads(src.read_text(encoding='utf-8'))


def nods(t):
    return [(r['바꿀'], r['확인']) for r in t['고침']]


def test_two_people_may_mark_their_own_copies(school, plan_pdf, tmp_path, capsys):
    """손대지 않은 칸은 고친 것이 아니다. 뒤에 온 엑셀이 먼저 고친 글을 되돌리지 않는다."""
    src = dump(tmp_path/'사업표.json', filled(school))
    merged(src, dump(tmp_path/'01.json', {'고침': [STAR, GOOD]}))
    book = workbook_of(src, school, plan_pdf)
    first_, second, third = (written(book, *cells, name=f'{n}.xlsx') for n, cells in enumerate((
        [('3', 1, '바꿀 글', '연 4회'), ('3', 1, '확인', '승인')], [('3', 2, '확인', '승인')], [('3', 1, '확인', '승인'), ('3', 2, '확인', '제외')])))
    assert nods(back(src, first_)) == [('연 4회', '승인'), ('주마다', '')]
    capsys.readouterr()
    assert nods(back(src, second)) == [('연 4회', '승인'), ('주마다', '승인')] and capsys.readouterr().out == '확인 1건을 옮겼습니다.\n'
    sheet.main([str(src), '--no', '고침1'])
    assert nods(back(src, third)) == [('연 4회', '제외'), ('주마다', '제외')]             # '연 3회'를 보고 하신 승인은 옮기지 않는다
    said = capsys.readouterr().out
    assert "바꿀 글이 '연 3회'에서 '연 4회'(으)로 바뀌어 확인 '승인'을(를) 옮기지 않았습니다" in said and "적으신 것으로 바꾼 것 1건\n  고침 2 (1-1-1-2 바꾸기 0/8): 확인 '승인'에서 '제외'(으)로" in said
    sheet.main([str(src), '--ok', '고침2'])
    assert nods(back(src, written(book, ('3', 2, '바꿀 글', '날마다 한 번'), name='넷째.xlsx'))) == [('연 4회', '제외'), ('날마다 한 번', '승인')]
    assert "글 '주마다'에서 '날마다 한 번'(으)로 고치셨습니다. 전에 받은 승인은 그대로" in capsys.readouterr().out


def test_what_changed_after_the_workbook_is_not_approved(school, plan_pdf, tmp_path, capsys):
    """엑셀을 드린 뒤 추천이나 새 사업의 글을 고쳤으면, 옛 엑셀의 '추천대로'와 승인은 다른 것을 보고 하신 말씀이다."""
    src, one = dump(tmp_path/'사업표.json', filled(school)), tmp_path/'01.json'
    part = new_program('9', '달빛 산책', '숲부', '저녁 7시까지 걷는다.')
    part['정할것'] = [{'물음': s, '추천': '4월에 한다'} for s in ('언제 하나요?', '며칠 하나요?', '어디서 하나요?')]
    merged(src, dump(one, part))
    book = written(workbook_of(src, school, plan_pdf), ('1', 1, '답', '추천대로 해 주세요'), ('1', 2, '답', '사흘'), ('1', 3, '추천', '운동장'), ('1', 3, '답', '추천대로'), ('2', 9, '확인', '승인'))
    part['고침'][0]['본문'][1][1] = '저녁 9시까지 걷는다.'
    t = merged(src, dump(one, {**part, '정할것': [{**q, '추천': '9월에 한다'} for q in part['정할것']]}))
    capsys.readouterr()
    t, said = back(src, book), capsys.readouterr().out
    assert [q['답'] for q in t['정할것']] == ['', '사흘', '운동장'] and t['고침'][0]['확인'] == ''
    assert "정할것 1: 엑셀을 만든 뒤 추천이 '4월에 한다'에서 '9월에 한다'(으)로 바뀌어 답 '추천대로 해 주세요'을(를) 옮기지 않았습니다" in said
    assert "정할것 2: 답 '사흘'은(는) 옮겼지만" in said and '저녁 7시까지' in said and '저녁 9시까지' in said and '답 2건을 옮겼습니다' in said


def test_a_workbook_fits_a_table_made_again(school, plan_pdf, tmp_path):
    """빠진 사업을 더하느라 사업표를 새로 만들면 순번이 달라진다. 같은 문단의 다른 고침에 승인이 붙으면 안 되고, 적혀 나온 승인도 이어진다."""
    src, one = dump(tmp_path/'사업표.json', filled(school)), tmp_path/'01.json'
    merged(src, dump(one, {'고침': [STAR, GOOD, WALK]}))
    sheet.main([str(src), '--ok', '고침2', '--no', '고침3'])
    book = written(workbook_of(src, school, plan_pdf), ('3', 1, '확인', '승인'))
    fresh = dump(tmp_path/'새 사업표.json', filled(school))
    merged(fresh, dump(one, {'고침': [{**STAR, '지금': '운영한다', '바꿀': '실시한다'}, WALK, GOOD, STAR]}))
    assert nods(back(fresh, book)) == [('실시한다', ''), ('뛴다', '제외'), ('주마다', '승인'), ('연 3회', '승인')]


@pytest.mark.parametrize('said, want', [
    *((s, True) for s in ('추천대로', '추천', '추천안대로.', '추천대로 해 주세요', '네, 추천대로요', '추천대로 진행해 주세요!', '추천대로 부탁드립니다.', '좋아요. 추천대로 합시다')),
    *((s, False) for s in ('추천 말고 5월', '추천대로 하되 5월부터는 숲부가', '추천대로 하지 마세요', '추천해 주세요', '추천대로 하면 안 됩니다', '추천대로?', '네', '', None))])
def test_agreement_comes_in_many_words(said, want):
    assert split.agreed(said) is want


def test_a_changed_suggestion_is_told_whatever_the_answer(school, tmp_path, capsys):
    src, one = dump(tmp_path/'표.json', filled(school)), tmp_path/'01.json'
    asks = [{'물음': f'{n}. 언제 하나요?', '추천': '4월에 한다'} for n in range(4)]
    t = merged(src, dump(one, {'정할것': asks}))
    for q, a in zip(t['정할것'], ('네, 추천대로 해 주세요', '비가 안 오는 날', '9월에 한다', ''), strict=True):
        q['답'] = a
    dump(src, t)
    capsys.readouterr()
    later = [{**q, '추천': '9월에 한다'} for q in asks]
    for again in (True, False):
        t = merged(src, dump(one, {'정할것': later}))
        assert [q['답'] for q in t['정할것']] == ['4월에 한다', '비가 안 오는 날', '9월에 한다', '']
        said = capsys.readouterr().out
        assert ('다시 확인받을 것 2건' in said and "'비가 안 오는 날'라고 답하신 뒤 추천이 '4월에 한다'에서 '9월에 한다'(으)로 바뀌었습니다" in said) is again


def test_changes_outside_the_answer_cells_are_told(school, plan_pdf, tmp_path, capsys):
    """옮기지 않는 칸을 고치신 것, 적혀 나온 승인을 지우신 것, 줄을 지우신 것을 모두 알린다. 정렬과 열 너비는 고친 것이 아니다."""
    t = filled(school)
    t['사업'][2].update(담당='하늘부 부장', 이유='자리는 둔다')
    t.update(고침=[STAR, GOOD, WALK, {**GOOD, '작업': '참고', '위치': '', '지금': '', '바꿀': '버스를 신청할 수 있다.'}], 살필것=[{'무엇': '도구를 갖추자', '어디서': '협의록', '결정': '두기로 함'}],
             정할것=[{'물음': '몇 명인가요?', '추천': '스무 명', '부서': ''}, {'물음': '어디로 가나요?', '추천': '숲', '부서': '', '답': '운동장'}])
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), '--ok', '고침1-2'])
    sheet.main([str(src), '--sure', '정할것2'])          # '운동장'은 읽고 맞춰 두었다
    book = workbook_of(src, school, plan_pdf)
    wb = load_workbook(book)
    ws = wb['3 고칠 문장']
    rows = [[c.value for c in r] for r in ws.iter_rows(min_row=2)]
    for r, values in enumerate(reversed(rows), 2):           # 거꾸로 정렬하고 열을 넓혔다
        for c, v in enumerate(values, 1):
            ws.cell(r, c).value = v
    ws.column_dimensions['H'].width = 80
    ws['M20'] = '승인'                                        # 표 아래 빈 줄까지 끌어 내렸다
    wb.save(book)
    before = json.loads(src.read_text(encoding='utf-8'))
    capsys.readouterr()
    assert back(src, book) == before and capsys.readouterr().out == '옮길 것이 없습니다.\n'
    edits = [('2-1', 1, '결정', '예산이 나왔으니 넣어 주세요'), ('1', 1, '추천', '서른 명'), ('1', 1, '답할 사람', '숲부'), ('4', '2-1-1-1', '실제 담당', '숲부 부장'), ('7', 4, '알릴 것', '버스는 5월까지다')]
    book = written(book, *edits, ('3', 1, '확인', None), ('3', 3, '왜', None), ('1', 2, '답', None))
    wb = load_workbook(book)
    ws = wb['3 고칠 문장']
    ws.delete_rows(next(r[0].row for r in ws.iter_rows(min_row=2) if r[0].value == 2))
    wb.save(book)
    t, said = back(src, book, '--ok', '전부'), capsys.readouterr().out
    assert all(value in said for *_, value in edits) and "고침 1 (1-1-1-1 바꾸기 0/6): 적혀 있던 확인 '승인'을(를) 지우셨습니다" in said and "'협의록'을(를) 지우셨습니다" in said
    assert "적혀 있던 답 '운동장'을(를) 지우셨습니다" in said and '3 고칠 문장에서 지우신 줄 1개(순번 2)' in said and '승인하지 않은 것: 고침1, 고침2. 위에' in said
    assert [r['확인'] for r in t['고침']] == ['', '승인', '승인', '승인'] and [q.get('답', '') for q in t['정할것']] == ['', '']         # 지우신 것은 반영하지 않게 비우고, 줄만 지우신 것은 그대로 둔 채 여쭙는다


def test_erasing_an_old_mark_keeps_what_was_said_later(school, plan_pdf, tmp_path, capsys):
    """엑셀에 '승인'과 '운동장'이 적혀 나간 뒤 말로 '제외'와 '강당'이라고 하셨다. 엑셀의 옛 글자를 지우셨다고 나중 말씀까지 지우면 안 된다."""
    src = dump(tmp_path/'사업표.json', filled(school))
    ask = {'물음': '어디서 하나요?', '추천': '숲'}
    merged(src, dump(tmp_path/'01.json', {'고침': [STAR, GOOD], '정할것': [{**ask, '답': '운동장'}]}))
    sheet.main([str(src), '--ok', '전부'])
    book = written(workbook_of(src, school, plan_pdf), ('3', 1, '확인', None), ('3', 2, '확인', None), ('1', 1, '답', None))
    sheet.main([str(src), '--no', '고침1'])
    merged(src, dump(tmp_path/'01.json', {'고침': [STAR, GOOD], '정할것': [{**ask, '답': '강당'}]}))
    capsys.readouterr()
    t, said = back(src, book), capsys.readouterr().out
    assert nods(t) == [('연 3회', '제외'), ('주마다', '')] and t['정할것'][0]['답'] == '강당'
    assert "그 뒤에 말씀하신 '제외'은(는) 그대로" in said and "그 뒤에 적은 답 '강당'은(는) 그대로" in said and '고침 2 (1-1-1-2 바꾸기 0/8): 적혀 있던 확인' in said


def test_a_workbook_without_the_hidden_sheet_is_still_read(school, plan_pdf, tmp_path, capsys):
    """예전에 만든 엑셀에는 처음 값이 없다. 확인, 답, 고친 글과 부서는 그래도 옮긴다."""
    src = dump(tmp_path/'사업표.json', {**filled(school), '정할것': [{'물음': '언제 하나요?', '추천': '4월', '부서': ''}]})
    merged(src, dump(tmp_path/'01.json', {'고침': [STAR, GOOD], '사업': {'1-1-1-1': {'판정': '옮기기', '새부서': '숲부', '이유': '담당'}}}))
    book = written(workbook_of(src, school, plan_pdf), ('3', 1, '바꿀 글', '연 4회'), ('3', 1, '확인', '승인'), ('1', 1, '답', '5월'), ('2', '1-1-1-1', '확인', '제외'), ('4', '2-1-1-1', '새 부서', '하늘부'))
    wb = load_workbook(book)
    wb.remove(wb['처음 값'])
    wb.save(book)
    capsys.readouterr()
    t = back(src, book)
    assert nods(t) == [('연 4회', '승인'), ('주마다', '')] and t['정할것'][0]['답'] == '5월' and (t['사업'][0]['확인'], t['사업'][2]['새부서']) == ('제외', '하늘부')
    assert '옮기지 못한' not in capsys.readouterr().out


# ── 말로 하신 승인과 제외 ──
def test_approving_everything_keeps_what_was_refused(school, plan_pdf, tmp_path, capsys):
    """'뺄 것은 엑셀에 적었어요. 나머지는 다 승인이에요.' 이미 제외하신 것은 번호를 콕 집어 말씀하실 때만 뒤집는다."""
    src = dump(tmp_path/'사업표.json', filled(school))
    merged(src, dump(tmp_path/'01.json', {'고침': [STAR, GOOD, {**WALK, '중요': '꼭'}], '사업': {'1-1-1-2': {'판정': '옮기기', '새부서': '숲부', '이유': '담당'}}}))
    t = back(src, written(workbook_of(src, school, plan_pdf), ('3', 3, '확인', '제외'), ('2', '1-1-1-2', '확인', '제외')), '--ok', '전부')
    assert [r['확인'] for r in t['고침']] == ['승인', '승인', '제외'] and t['사업'][1]['확인'] == '제외'
    said = capsys.readouterr().out
    assert '승인 2건' in said and '그대로 둔 것: 고침3, 사업1-1-1-2. 승인으로' in said

    def after(*words_):
        sheet.main([str(src), *words_])
        return [r['확인'] for r in json.loads(src.read_text(encoding='utf-8'))['고침']]
    assert after('--ok', '꼭') == after('--ok', '고침1-3') == ['승인', '승인', '제외']
    assert after('--ok', '전부,고침3') == ['승인']*3 and after('--ok', '전부', '--no', '고침2-3') == ['승인', '제외', '제외']


def test_two_sheets_that_disagree_are_asked(school, plan_pdf, tmp_path, capsys):
    """새 사업의 확인은 2번과 3번 시트에, 부서는 2번과 4번 시트에 있다. 서로 다르면 어느 쪽인지 도구가 고르지 않는다."""
    src, part = dump(tmp_path/'사업표.json', filled(school)), new_program('9', '달빛 산책', '숲부', '걷는다.')
    part['부서'] = [{'이름': '돌봄부', '표지': '0/2', '뒤에': '숲부'}]
    part['사업']['1-1-1-1'] = {'판정': '옮기기', '새부서': '숲부', '이유': '담당'}
    merged(src, dump(tmp_path/'01.json', {**part, '고침': [*part['고침'], GOOD]}))
    book = workbook_of(src, school, plan_pdf)
    t = back(src, written(book, ('2', 9, '확인', '제외'), ('3', 1, '확인', '승인'), ('3', 2, '확인', '승인'), ('2', '1-1-1-1', '새 부서', '돌봄부'), ('2', '1-1-1-1', '확인', '승인'), ('4', '1-1-1-1', '새 부서', '하늘부')), '--ok', '전부')
    said = capsys.readouterr().out
    assert [r['확인'] for r in t['고침']] == ['', '승인'] and (t['사업'][0]['새부서'], t['사업'][0]['확인']) == ('숲부', '')
    assert "9 달빛 산책: 확인 칸을 시트마다 다르게" in said and "1-1-1-1 별빛 관찰: 새 부서 칸을 시트마다 다르게 적으셔서 확인도" in said and '승인하지 않은 것: 고침1, 사업1-1-1-1. 위에' in said
    book = workbook_of(src, school, plan_pdf, '새 엑셀.xlsx')
    late = written(book, ('3', 1, '확인', '승인'), name='늦게.xlsx')
    t = back(src, written(book, ('2', 9, '확인', '제외'), ('2', 9, '새 부서', '하늘부')))
    assert (t['고침'][0]['확인'], t['사업'][-1]['부서']) == ('제외', '하늘부')                # 한쪽에만 적으셨으면 그것이다
    capsys.readouterr()
    assert back(src, late)['고침'][0]['확인'] == '제외' and "새 부서가 '숲부'에서 '하늘부'(으)로 바뀌어 확인 '승인'을(를) 옮기지 않았습니다" in capsys.readouterr().out


def test_what_was_refused_may_still_be_in_the_front_table(school, plan_pdf, tmp_path, capsys):
    """새 사업과 옮기기를 제외해도, 그것 때문에 앞쪽 표에 넣기로 한 줄과 부서는 저절로 빠지지 않는다."""
    src, part, row = dump(tmp_path/'사업표.json', filled(school)), new_program('9', '달빛 산책', '돌봄부', '걷는다.'), {'사업': '', '왜': '표를 맞춤', '갈래': '옮김', '중요': '권장'}
    part['부서'] = [{'이름': '돌봄부', '표지': '0/2', '뒤에': '숲부'}]
    part['사업']['1-1-1-1'] = {'판정': '옮기기', '새부서': '숲부', '이유': '담당'}
    part['고침'] += [{**row, '작업': '행 넣기', '위치': '0/1#0:2', '바꿀': '달빛 산책 | 9'}, {**row, '작업': '칸', '위치': '0/1#0:1,1', '바꿀': '숲부'}, {**row, '작업': '칸', '위치': '0/1#0:0,0', '바꿀': '차례(돌봄부까지)'},
                   {**row, '작업': '칸', '위치': '0/1#0:2,1', '바꿀': '숲부'}]
    merged(src, dump(tmp_path/'01.json', part))
    workbook_of(src, school, plan_pdf)
    assert '함께 뺄지' not in capsys.readouterr().out
    sheet.main([str(src), '--ok', '전부', '--no', '사업9,사업1-1-1-1'])
    said = capsys.readouterr().out
    assert [r['확인'] for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == ['제외']+['승인']*4
    want = ["고침 2 (행 넣기 0/1#0:2) 달빛 산책 | 9: 넣지 않기로 한 새 사업 '달빛 산책'", "고침 3 (칸 0/1#0:1,1) 숲부: 옮기지 않기로 한 '별빛 관찰'의 새 부서 '숲부'", "고침 4 (칸 0/1#0:0,0) 차례(돌봄부까지): 들어갈 사업이 없어진 새 부서 '돌봄부'"]
    assert '승인되지 않았다 3건' in said and all(s in said for s in want)          # 5번은 숲길 걷기의 줄이라 상관없다
    sheet.main([str(src), str(school), str(plan_pdf)])
    assert all(s in capsys.readouterr().out for s in want[:1])
    sheet.main([str(src), '--no', '고침2-4'])
    assert '함께 뺄지' not in capsys.readouterr().out


def test_nothing_is_saved_when_one_word_is_wrong(school, tmp_path, capsys):
    src = dump(tmp_path/'사업표.json', filled(school))
    merged(src, dump(tmp_path/'01.json', {'고침': [STAR]}))
    before = src.read_bytes()
    capsys.readouterr()
    with pytest.raises(Problem, match="'사업9'을.* 알 수 없습니다"):
        sheet.main([str(src), '--ok', '전부', '--no', '사업9'])
    assert src.read_bytes() == before and '승인' not in capsys.readouterr().out


def test_a_question_can_be_settled_by_its_number(school, tmp_path, capsys):
    """'3번은 추천대로 해 주세요'라고 하시면 답에 적는다. 부서가 답할 것은 비어 있는 것이 맞다."""
    src = dump(tmp_path/'사업표.json', filled(school))
    asks = [{'물음': '언제 하나요?', '추천': '4월에 한다'}, {'물음': '누가 하나요?'}, {'물음': '몇 명인가요?', '추천': '스무 명', '부서': '숲부'}, {'물음': '어디서 하나요?', '추천': '숲', '답': '운동장'}, {'물음': '왜 하나요?', '추천': '협의록'}]
    merged(src, dump(tmp_path/'01.json', {'고침': [STAR], '정할것': asks}))
    capsys.readouterr()

    def after(*words_):
        sheet.main([str(src), *words_])
        return [q.get('답') for q in json.loads(src.read_text(encoding='utf-8'))['정할것']]
    assert after('--ok', '전부') == ['', '', '', '운동장', ''] and '답이 빈 정할것 3개(1, 2, 5)' in capsys.readouterr().out
    assert after('--ok', '정할것1-4') == ['추천대로', '', '추천대로', '운동장', '']
    said = capsys.readouterr().out
    assert '추천대로 정한 것 2건' in said and '정할것 1 언제 하나요? → 4월에 한다' in said and '정할것 2: 추천이 비어 있어' in said and '승인' not in said
    assert after('--ok', '전부,정할것4') == ['추천대로', '', '추천대로', '추천대로', '']
    said = capsys.readouterr().out
    assert "(전에 적은 답 '운동장' 대신)" in said and '승인 1건, 추천대로 정한 것 1건' in said and '답이 빈 정할것 2개(2, 5)' in said
    for wrong, says in ((['--no', '정할것5'], "판정 파일의 '답'에"), (['--ok', '정할것9'], '정할것은 1부터 5까지')):
        with pytest.raises(Problem, match=says):
            sheet.main([str(src), *wrong])
    dump(src, {**filled(school), '정할것': [{'물음': '언제 하나요?', '추천': '4월에 한다'}, {'물음': '누가 하나요?'}]})          # 손으로 적어 답 칸이 없는 줄
    assert after('--ok', '정할것2')[0] is None and '적은 것이 없습니다.\n  정할것 2: 추천이' in capsys.readouterr().out and after('--ok', '정할것1')[0] == '추천대로'


# ── 판정 파일을 지우거나 고쳐 다시 합칠 때 ──
def test_fixes_from_a_vanished_file_are_told(school, tmp_path, capsys):
    """이름을 바꿔 다시 적은 판정 파일에서 뺀 고침이, 옛 이름으로 사업표에 남아 문서에 들어간다."""
    src, folder = dump(tmp_path/'사업표.json', filled(school)), tmp_path/'판정'
    folder.mkdir()
    two = dump(folder/'02 숲부.json', {**new_program('9', '달빛 산책', '숲부', '걷는다.'), '고침': [WALK, GOOD]})
    merged(src, dump(folder/'01 하늘부.json', {'고침': [STAR, GOOD]}), two)
    merged(src, folder/'01 하늘부.json')
    assert '지금은 없는' not in capsys.readouterr().out                 # 이번에 주지 않았을 뿐 폴더에 있다
    two.rename(folder/'02 숲부 고침.json')
    dump(folder/'02 숲부 고침.json', {'고침': [{**WALK, '바꿀': '달린다'}]})
    t = merged(src, folder/'*.json')
    said = capsys.readouterr().out
    assert '02 숲부.json: 고침 1건, 정할것 1건, 새 사업 1건. 지웠거나' in said and '01 하늘부' not in said and len(t['고침']) == 4
    dump(two, {})
    t = merged(src, folder/'*.json')
    assert '지금은 없는' not in capsys.readouterr().out and sorted(numbers(t)) == ['달린다', '연 3회', '주마다'] and len(t['사업']) == 4


def test_a_decision_follows_the_file_that_gave_it(school, tmp_path, capsys):
    """도구가 적은 살필것에 판정 파일이 준 결정은, 파일을 고쳐 다시 합치면 바뀌고 빼면 다시 빈다."""
    items = [{'무엇': f'겹친 연수 {n}', '어디서': '겹침·부서 대조', '결정': d} for n, d in enumerate(('', '', '사업표에 적음'))]
    src, one, two = dump(tmp_path/'사업표.json', {**filled(school), '살필것': items}), tmp_path/'01.json', tmp_path/'02.json'

    def after(first_, second=(), *files):
        dump(one, {'살필것': [{'무엇': f'겹친 연수 {n}', '결정': d} for n, d in first_]})
        dump(two, {'살필것': [{'무엇': f'겹친  연수 {n}', '결정': d} for n, d in second]})
        return [c['결정'] for c in merged(src, *files or (one, two))['살필것']]
    assert after([(0, '정할것에 넣음')]) == ['정할것에 넣음', '', '사업표에 적음']
    assert after([(0, '숲부가 맡음'), (1, '두기로 함')]) == ['숲부가 맡음', '두기로 함', '사업표에 적음'] and '서로 다릅니다' not in capsys.readouterr().out
    assert after([(1, '두기로 함')]) == ['', '두기로 함', '사업표에 적음']
    assert after([(1, '두기로 함'), (2, '고침')], [(1, '메모')]) == ['', '메모', '고침']
    said = capsys.readouterr().out
    assert "살필것 '겹친 연수 1': 결정이 01.json에는 '두기로 함', 02.json에는 '메모'로 서로 다릅니다" in said and "'겹친 연수 2': 결정이 사업표에는 '사업표에 적음', 01.json에는 '고침'로" in said
    assert after([(1, '옮김')], [(1, '메모')], one) == ['', '메모', '사업표에 적음']          # 한 파일만 다시 합쳐도 모두 합쳤을 때와 같다


def test_undecided_items_are_handed_over_in_a_file(school, plan_pdf, tmp_path, capsys, monkeypatch):
    """예순 줄이 넘는 살필것의 '무엇'을 판정 파일에 옮겨 적는 일은 도구가 한다. 검사만 해도 만들고, 채워 둔 결정은 지우지 않는다."""
    real = sheet.read_pdf
    monkeypatch.setattr(sheet, 'read_pdf', lambda path: (real(path)[0], {'1-1-1': '별빛 관찰', '1-1-2': '숲길 놀이', '1-1-3': '구름 그리기'}))
    long, t = '여러 부서에 나온 연수: '+'심폐소생술 '*40+'끝', filled(school)
    t['사업'][0]['과제'] = ['1-1-1']
    t['살필것'] = [{'무엇': long, '어디서': '겹침·부서 대조', '결정': ''}, {'무엇': '도구를 갖추자', '어디서': '협의록', '결정': '두기로 함'}]
    (tmp_path/'판정').mkdir()
    src, part, own = dump(tmp_path/'사업표.json', t), tmp_path/'살필것.json', dump(tmp_path/'판정'/'01.json', {'살필것': [{'무엇': '쉼터를 늘리자', '어디서': '설문', '결정': ''}]})
    merged(src, own)
    sheet.main([str(src), str(school), str(plan_pdf)])
    said, rows = capsys.readouterr().out, json.loads(part.read_text(encoding='utf-8'))['살필것']
    assert '결정이 빈 살필것 4건. 모두 살필것.json에' in said and long in said
    assert [r['무엇'] for r in rows] == [long, '쉼터를 늘리자', '이은 사업이 없는 과제: 1-1-2 숲길 놀이', '이은 사업이 없는 과제: 1-1-3 구름 그리기'] and not any(r['결정'] for r in rows)
    assert len(json.loads(src.read_text(encoding='utf-8'))['살필것']) == 5                     # 도구가 찾은 것이 사업표에도 남는다
    rows[0]['결정'], rows[2]['결정'] = '두기로 함: 대상이 다르다', '고침'
    dump(part, {'살필것': rows, '정할것': [{'물음': '언제 하나요?', '추천': '4월'}]})
    sheet.main([str(src), str(school), str(plan_pdf)])
    kept = json.loads(part.read_text(encoding='utf-8'))
    assert '2건은 채워 두었으니' in capsys.readouterr().out and [r['결정'] for r in kept['살필것']] == ['두기로 함: 대상이 다르다', '고침', '', ''] and kept['정할것']
    t = merged(src, own, part)
    assert '지금은 없는' not in capsys.readouterr().out and [c['결정'] for c in t['살필것'] if c['무엇'] != '도구를 갖추자'].count('') == 2 and len(t['살필것']) == 5
    dump(own, {})
    assert '쉼터를 늘리자' not in [c['무엇'] for c in merged(src, own, part)['살필것']]           # 베껴 둔 빈 줄이 뺀 의견을 붙들지 않는다
    dump(part, {'살필것': [{**r, '결정': r['결정'] or '두기로 함'} for r in kept['살필것'] if r['무엇'] != '쉼터를 늘리자']})
    merged(src, part)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    assert (tmp_path/'표.xlsx').exists() and '결정이 빈' not in capsys.readouterr().out


def test_a_task_taken_out_of_the_file_leaves_the_table(school, tmp_path):
    """잘못 이은 과제를 판정 파일에서 빼면 사업표에서도 빠진다. 다른 파일이 이은 과제와 손으로 적은 과제는 남는다."""
    t = filled(school)
    t['사업'][3]['과제'] = ['9-9-9']
    src, one, two = dump(tmp_path/'사업표.json', t), tmp_path/'01.json', dump(tmp_path/'02.json', {'사업': {'1-1-1-1': {'담당': '숲부'}, '2-1-1-1': {'과제': ['2-2-2']}}})

    def after(**tasks):
        dump(one, {'사업': {k: {'판정': '그대로', '과제': v} for k, v in {'1-1-1-1': [], '1-1-1-2': [], '2-1-1-1': [], '1-1-2-1': [], **tasks}.items()}})
        return [x['과제'] for x in merged(src, one)['사업']]
    merged(src, two)
    assert after(**{'1-1-1-1': ['1-1-1', '1-1-2'], '1-1-1-2': ['1-1-2'], '2-1-1-1': ['1-1-3']}) == [['1-1-1', '1-1-2'], ['1-1-2'], ['2-2-2'], ['9-9-9']]
    assert after(**{'1-1-1-1': ['1-1-1']}) == [['1-1-1'], [], ['2-2-2'], ['9-9-9']]
    dump(two, {})
    assert [x['과제'] for x in merged(src, two)['사업']] == [['1-1-1'], [], [], ['9-9-9']]


def test_a_name_written_twice_in_a_file_stops_the_merge(school, tmp_path):
    """'고침'을 위와 아래에 두 번 적으면 앞의 것이 말없이 사라진다."""
    src, one = dump(tmp_path/'사업표.json', filled(school)), tmp_path/'01.json'
    first_, second = (json.dumps([r], ensure_ascii=False) for r in (STAR, GOOD))
    one.write_text(f'{{"_설명": "가", "_설명": "나", "고침": {first_},\n "사업": {{"1-1-1-1": {{"판정": "그대로"}}, "1-1-1-1": {{"담당": "숲부"}}}}, "고침": {second}}}', encoding='utf-8')
    with pytest.raises(Problem) as stop:
        merged(src, one)
    assert "01.json: '고침'을(를) 두 번" in str(stop.value) and "'1-1-1-1'을(를) 두 번" in str(stop.value) and '_설명' not in str(stop.value)


def test_task_numbers_need_no_other_reason(tmp_path, capsys):
    """--codes가 넣은 고침이 많으면, 정말 근거가 없는 고침이 그 사이에 묻힌다."""
    names = [f'{a}{b} 활동' for a in ('별빛', '구름', '숲길', '나무') for b in ('보기', '적기', '걷기', '심기', '재기', '그리기', '찾기', '듣기')]
    body = [first('앞'), table([['사업', '과제'], *([n, f'2-1-{k%20+1}'] for k, n in enumerate(names))]), box('하늘부'), *(q for n in names for q in (table([[n, '담당']], 1), p('한다.')))]
    src, plan = write(tmp_path/'글.hwpx', [body]), dump(tmp_path/'사업표.json', {'부서': [{'이름': '하늘부', '범위': f'0/2-0/{2+2*len(names)}'}], '사업': [
        {'번호': str(k+1), '이름': n, '부서': '하늘부', '범위': f'0/{3+2*k}-0/{4+2*k}', '과제': [f'3-1-{k%20+1}'], '판정': '그대로', '새부서': ''} for k, n in enumerate(names)]})
    row = {'사업': '1', '작업': '바꾸기', '위치': '0/4', '지금': '한다', '바꿀': '연 5회 한다', '왜': '늘었다', '갈래': '횟수', '중요': '권장'}
    merged(plan, dump(tmp_path/'01.json', {'고침': [row]}))
    sheet.main([str(plan), '--codes', str(src)])
    t = json.loads(plan.read_text(encoding='utf-8'))
    said = sheet.baseless(t)
    assert len(t['고침']) == 33 and len(said) == 1 and f"근거가 없는 고침 {next(r['순번'] for r in t['고침'] if r['작업'] == '바꾸기')}." in said[0]


# ── 부서에 보내는 엑셀은 문서와 맞아야 한다 ──
def shared(school, tmp_path, t, noted=False):
    """승인한 것만 반영해 부서별로 나눈다. noted면 기록의 사업에 판정과 처음 부서도 적혀 있다."""
    run(school, tmp_path, t, everything=False)
    notes, first_ = tmp_path/'결과.기록.json', {x['번호']: x for x in t['사업']}
    record = json.loads(notes.read_text(encoding='utf-8'))
    for x in record['사업'] if noted else ():
        x.update(판정=first_[x['번호']]['판정'], 처음부서=first_[x['번호']]['부서'])
    dump(notes, record)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])


def test_refused_proposals_leave_no_reason_behind(school, tmp_path):
    """제외하신 고침과 옮기기의 까닭이 '그대로' 옆에 실리면, 하지 않은 일을 한 것처럼 읽힌다."""
    t = filled(school)
    t['사업'][0].update(판정='고치기', 이유='횟수를 늘리고 장소를 바꿨다')
    t['사업'][1].update(판정='옮기기', 새부서='숲부', 담당='숲부 부장', 이유='숲부로 옮긴다', 확인='제외')
    t['사업'][2].update(판정='고치기', 이유='뛰기로 했다')
    t['고침'] = [{**STAR, '왜': '횟수가 늘었다', '확인': '제외'}, {**STAR, '위치': '0/5', '지금': '밤하늘', '바꿀': '새벽하늘', '왜': '새벽에 보기로 했다', '확인': '승인'}, {**WALK, '확인': '제외'}]
    shared(school, tmp_path, t)
    assert [r[2:] for r in dept_rows(tmp_path, '하늘부', '우리 부서 사업')] == [['1곳 고침', '', '새벽에 보기로 했다'], ['그대로', '숲부 부장', '']]
    assert [r[2:] for r in dept_rows(tmp_path, '숲부', '우리 부서 사업')] == [['그대로', '', '']]*2
    assert [(r[0], r[3]) for r in dept_rows(tmp_path, '하늘부', '확인할 것')] == [('실제 담당이 다름', '')]


def test_reasons_for_leaving_a_program_alone_are_told(school, tmp_path):
    """기록에 판정이 있으면, 그대로 두기로 한 까닭은 싣는다."""
    t = filled(school)
    t['사업'][1].update(담당='숲부 부장', 이유='두 부서가 함께 하므로 둔다')
    shared(school, tmp_path, t, noted=True)
    assert dept_rows(tmp_path, '하늘부', '우리 부서 사업')[1][2:] == ['그대로', '숲부 부장', '두 부서가 함께 하므로 둔다'] and dept_rows(tmp_path, '하늘부', '확인할 것')[0][3] == '두 부서가 함께 하므로 둔다'


def test_both_departments_know_of_a_sentence_that_moved(school, plan_pdf, tmp_path):
    """글을 보낸 부서도 알아야 한다. 이름을 모두 바꾸거나 글이 드나든 사업은 '그대로'가 아니다."""
    t, row = filled(school), {'왜': '협의록', '갈래': '옮김', '중요': '권장', '확인': '승인'}
    t['고침'] = [{**row, '사업': '1-1-1-1', '작업': '옮기기', '위치': '0/5', '뒤에': '0/12'}, {**row, '사업': '2-1-1-1', '작업': '옮기기', '위치': '0/12', '뒤에': '0/13'},
               {**row, '사업': '', '작업': '옮기기', '위치': '0/18', '뒤에': '0/8'}, {**row, '사업': '1-1-1-2', '작업': '베끼기', '위치': '0/8', '뒤에': '0/6'},
               {**row, '사업': '', '작업': '모두 바꾸기', '위치': '전체', '지금': '이름표', '바꿀': '설명판', '갈래': '이름'}]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    ws = load_workbook(tmp_path/'표.xlsx')['3 고칠 문장']
    first_ = next(r for r in ws.iter_rows(min_row=2, values_only=True) if r[0] == 1)
    assert first_[5:8] == ("밤하늘을 관찰한다. → 2-1-1-1 숲길 걷기 '숲길을 걷는다.' 뒤로", '자리 옮김', '밤하늘을 관찰한다.')         # 무엇이 어디로 가는지 보고 승인하신다
    shared(school, tmp_path, json.loads(src.read_text(encoding='utf-8')))
    told = {d: sorted(tuple(r[:4]) for r in dept_rows(tmp_path, d, '바뀐 문장')) for d in ('하늘부', '숲부', split.REST)}
    assert told['하늘부'] == [('1-1-1-1 별빛 관찰', '베껴 넣음', '', '구름을 날마다 기록한다.'), ('1-1-1-1 별빛 관찰', '숲부(으)로 글을 보냄', '밤하늘을 관찰한다.', ''), ('1-1-1-2 구름 기록', '앞장에서 글이 옴', '', '규정')]
    assert told['숲부'] == [('', '이름 바꿈 2곳', '이름표', '설명판'), ('2-1-1-1 숲길 걷기', '자리 옮김', '숲길을 걷는다.', '숲길을 걷는다.'), ('2-1-1-1 숲길 걷기', '하늘부에서 글이 옴', '', '밤하늘을 관찰한다.')]
    assert told[split.REST] == [('', '하늘부(으)로 글을 보냄', '규정', '')]
    assert {d: [r[2] for r in dept_rows(tmp_path, d, '우리 부서 사업')] for d in ('하늘부', '숲부')} == {'하늘부': ['1곳 고침, 글 1곳 보냄', '1곳 고침'], '숲부': ['2곳 고침', '2곳 고침']}


def test_a_program_emptied_sentence_by_sentence_is_told_to_its_department(school, tmp_path):
    t, row = filled(school), {'왜': '합친다', '갈래': '옮김', '확인': '승인'}
    t['고침'] = [{**row, '사업': '1-1-1-2', '작업': '옮기기', '위치': '0/8', '뒤에': '0/12', '지금': '구름을 날마다 기록한다.'}, {**row, '사업': '1-1-1-2', '작업': '지우기', '위치': '0/7'}]
    shared(school, tmp_path, t)
    assert [r[1] for r in dept_rows(tmp_path, '하늘부', '바뀐 문장')] == ['숲부(으)로 글을 보냄', '글 뺌'] and [(r[1], r[2] == '뺌') for r in dept_rows(tmp_path, '하늘부', '우리 부서 사업')] == [('별빛 관찰', False), ('구름 기록', True)]


def test_a_program_moved_whole_by_hand_is_told_to_its_old_department(school, tmp_path):
    """'새부서' 대신 '옮기기'로 사업을 통째로 옮겼으면 지금 놓인 부서만으로는 어디서 왔는지 모른다. 기록에 처음 부서가 있으면 안다."""
    t = filled(school)
    t['고침'] = [{'사업': '1-1-1-2', '작업': '옮기기', '위치': '0/7-0/8', '뒤에': '0/13', '왜': '담당이 숲부다', '확인': '승인'}, {'사업': '', '작업': '바꾸기', '위치': '0/5', '지금': '밤하늘', '바꿀': '새벽하늘', '왜': '까닭', '확인': '승인'}]
    shared(school, tmp_path, t, noted=True)
    assert sorted(r[1] for r in dept_rows(tmp_path, '하늘부', '바뀐 문장')) == ['문장 고침', '숲부(으)로 글을 보냄'] and [r[1] for r in dept_rows(tmp_path, '숲부', '바뀐 문장')] == ['하늘부에서 글이 옴']
    assert [(r[1], r[2]) for r in dept_rows(tmp_path, '숲부', '우리 부서 사업')] == [('구름 기록', '옮겨 옴'), ('숲길 걷기', '그대로'), ('나무 이름표', '그대로')]


def test_answers_reach_the_department_that_runs_the_program(school, tmp_path):
    """물음에 다른 부서의 이름이 나와도, 정작 그 사업을 맡은 부서가 답을 받아야 한다."""
    t, asks = filled(school), {'별빛 관찰을 숲부와 함께 할까요?': ['하늘부', '숲부'], '구름 기록을 줄일까요? 숲부 의견입니다.': ['하늘부', '숲부'], '나무  이름표를 하늘부도 달까요?': ['하늘부', '숲부'], '하늘부의 별빛 관찰을 줄일까요?': ['하늘부'], '별빛 관찰을 봄에 할까요?': ['하늘부']}
    t['정할것'] = [{'물음': s, '추천': '그렇게 한다', '이유': '', '부서': '', '답': '네, 추천대로 해 주세요'} for s in asks]
    shared(school, tmp_path, t)
    got = {d: {r[1]: r[4] for r in dept_rows(tmp_path, d, '확인할 것')} for d in ('하늘부', '숲부')}
    assert {s: [d for d in got if s in got[d]] for s in asks} == asks and set(got['하늘부'].values()) == {'그렇게 한다'}


def test_the_departments_to_tell_are_checked(school, plan_pdf, tmp_path, capsys):
    t, row = filled(school), {'사업': '', '작업': '칸', '왜': '학사일정', '확인': '승인'}
    t['고침'] = [{**row, '위치': '0/1#0:1,1', '바꿀': '7', '알릴부서': '전체'}, {**row, '위치': '0/1#0:2,1', '바꿀': '9', '알릴부서': '숲 부, 바다부'}]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf)])
    said = capsys.readouterr().out
    assert "고침의 '알릴부서'에 부서 목록에 없는 이름" in said and '1건: 2(바다부)' in said
    shared(school, tmp_path, t)
    assert {d: [r[3] for r in dept_rows(tmp_path, d, '바뀐 문장')] for d in ('하늘부', '숲부')} == {'하늘부': ['7'], '숲부': ['7', '9']}


# ── 업무분장표를 한 줄씩 사업에 잇기 ──
def test_duties_are_matched_line_by_line(tmp_path, capsys):
    """한 표를 두 단으로 나눠 적은 업무분장표에서도 부서를 바로 읽고, 사업이 없는 일과 다른 부서의 사업에 있는 일을 가린다."""
    duty = table([['부서', '업무 내용', '부서', '업무 내용'],
                  ['하늘 부', '◾별빛 관찰 계획 및 운영 ◾신입생 예비소집 운영', '숲부', '1. 숲길 걷기 2. 구름 기록 지도 3. 급식 모니터링'],
                  [None, '날씨 방송, 방송실 관리(방송부), 별빛 행사', None, '상담교사(가나다)']], spans={(1, 0): 2, (1, 2): 2})
    body = [first('앞'), table([['1', '별빛 관찰']], 1), p('밤에 본다. 날씨 방송을 한다.'), table([['2', '구름 기록']], 1), p('적는다.'), table([['3', '숲길 걷기']], 1), p('걷는다.'), p('업무분장', 1), duty]
    src = write(tmp_path/'글.hwpx', [body])
    plan = dump(tmp_path/'표.json', {'부서': [], '정할것': [], '고침': [], '사업': [{'번호': n, '이름': name, '부서': dept, '범위': f'0/{i}-0/{i+1}', '담당': ''} for n, name, dept, i in (
        ('1', '별빛 관찰', '하늘부', 1), ('2', '구름 기록', '하늘부', 3), ('3', '숲길 걷기', '숲부', 5))]})
    outline.main([str(src), '--table', str(plan), '--overlap'])
    assert '그 표의 주소나 파일을 함께' in capsys.readouterr().out
    for _ in range(2):          # 두 번 돌려도 한 번만 적는다
        outline.main([str(src), '--table', str(plan), '--overlap', '0/8'])
    rows = [r['무엇'] for r in json.loads(plan.read_text(encoding='utf-8'))['살필것'] if r['어디서'] == '업무분장표']
    assert rows == ['업무분장표에는 하늘부의 일인데 사업을 찾지 못한 것 2개: 신입생 예비소집 운영, 방송실 관리(방송부)', '업무분장표에는 숲부의 일인데 사업을 찾지 못한 것 1개: 급식 모니터링',
                    '업무분장표에는 숲부의 일인데 다른 부서의 사업인 것 1개: 구름 기록 지도 → 2 구름 기록(하늘부)']


def test_names_are_found_where_the_plan_writes_them(tmp_path):
    """제목 칸, 담당 칸, 부서 뒤의 괄호에 적힌 이름만 찾는다. 세 글자 낱말이 모두 이름은 아니다."""
    from hwpx import masked, people, unveil
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '별빛 관찰', '박구름']], 1), p('저녁교실은 돌봄부(김하늘, 이바다)가 맡고 상담교사 ( 한마음 )가 돕는다.'),
                                    table([['행사', '담당'], ['사회정서교육 주간', '조나무 문바람'], ['음악회', '방과후'], ['걷기', '방송부'], ['표창', '공로상']]),
                                    p('틈새 돌봄부(방과후), 방송실 관리부(방송부), 학생자치부(전교생), 운영비(2,000원)')]])
    names = people(Book(src))
    assert names == {'박구름', '김하늘', '이바다', '한마음', '조나무', '문바람'}
    assert masked('돌봄부(김하늘)와 방과후', names) == '돌봄부(○○○)와 방과후' and masked('김하늘', set()) == '김하늘'
    assert unveil('○○○과 ○○○이 새로 함께', '○○○과 ○○○이 함께', '박구름과 김하늘이 함께') == '박구름과 김하늘이 새로 함께' and unveil('○○○이 함께', '○○○과 ○○○이 함께', '박구름과 김하늘이 함께') is None


# ── 채점하는 AI가 되풀이해 짚은 것 ──
def test_what_people_overlook_is_pointed_out(tmp_path):
    import review
    row = {'사업': '1', '작업': '바꾸기', '위치': '0/2', '갈래': '대상', '왜': '바뀌었다'}
    # 닫았는데 넣지 않은 의견
    t = {'고침': [{**row, '지금': '연 2회 본다.', '바꿀': '연 3회 본다.'}], '살필것': [{'무엇': '관찰 도구를 학급마다 갖추자', '어디서': '협의록', '결정': '고침(별빛 관찰)'}, {'무엇': '비 오는 날 활동', '어디서': '협의록', '결정': '두기로 함'}]}
    assert '관찰 도구를' in review.closed(t)[0] and '비 오는 날' not in review.closed(t)[0]
    t['고침'][0]['바꿀'] = '관찰도구를 학급마다 하나씩 갖춘다.'
    assert not review.closed(t)
    # 같은 사업에 남은 옛 값
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '별빛 관찰']], 1), p('별빛관찰은 4~6학년이 한다.'), p('대상: 별빛관찰 4~6학년'), p('걷기 4~6학년'), p('부록', 2)]]))
    rows = [(1, {**row, '지금': '4~6학년', '바꿀': '3~6학년', '앞뒤': ['별빛관찰은 4~6학년이 한다.', '별빛관찰은 3~6학년이 한다.']})]
    left = review.leftovers(rows, book, {'1': {'범위': '0/1-0/4'}}, {q: (0, i) for i, q in enumerate(book.tops(0))})
    assert len(left) == 2 and '[0/3]' in left[1] and '걷기' not in ''.join(left)
    # 셈, 출처, 빠진 항목, 쏠림
    assert review.odd_counts([(3, {'바꿀': '11차시 이상 운영한다(사회정서 17차시 포함)'})]) and not review.odd_counts([(3, {'바꿀': '21차시 이상(17차시 포함)'})])
    book = Book(write(tmp_path/'출처.hwpx', [[first('앞'), p('위원회라고 부르지 않아도 된다.'), p('(별빛 지원 가이드북-학교용, 5쪽)'), p('다음 글')]]))
    at = {(0, i): text(q) for i, q in enumerate(book.tops(0))}
    assert review.sourced([(1, {**row, '위치': '0/1', '바꿀': '지원팀으로 부른다.'})], at) and not review.sourced([(1, {**row, '위치': '0/3', '바꿀': '바뀐 글'})], at)
    gone = review.dropped([(1, {'작업': '칸', '지금': '1. 별빛 관찰\n2. 숲길 걷기\n3. 구름 기록', '바꿀': '1. 별빛 관찰\n2. 구름 기록'})])
    assert '숲길 걷기' in gone[0] and '구름' not in gone[0]
    counts = {'하늘부': 20, '숲부': 3, '바다부': 4, '돌봄부': 2}
    assert '20개인 하늘부' in review.lopsided(counts, ['업무분장이 정해졌나요?'])[0] and not review.lopsided(counts, ['하늘부 사업 20개를 나눌까요?']) and not review.lopsided({**counts, '하늘부': 6}, [])
    # 이은 과제의 의무 횟수
    pages = sheet.Pages(['', ''])
    pages.dues = review.dues([(1, '별빛 관찰을 학급마다 연 2회 이상 운영'), (1, '교육지원청 합동 점검(연 2회)'), (2, '숲길 걷기를 월 1회 운영한다')])
    t = {'사업': [{'과제': ['1-1-1']}], '고침': []}
    assert review.unused_dues(t, pages, {'1-1-1': (1, 1)}, sheet.OTHER_SCHOOLS) == ['1쪽 별빛 관찰을 학급마다 연 2회 이상 운영']


def test_topics_in_a_linked_task_are_not_dropped(tmp_path):
    """과제 이름이 두 가지를 묶었는데 하나만 계획서에 있으면 살필것에 적는다. 결정을 채우면 이은 과제의 차례를 바꿔도 다시 묻지 않는다."""
    assert sheet.subjects_of('체험·참여 중심 평화·통일, 독도, 해양영토교육 확대') == ['평화', '통일', '독도', '해양영토'] or set(sheet.subjects_of('체험·참여 중심 평화·통일, 독도, 해양영토교육 확대')) >= {'독도', '해양영토'}
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '숲 지키기', '담당']], 1), p('숲 교육을 한다.'), table([['2', '물 아끼기', '담당']], 1), p('물을 아낀다.')]]))
    t = {'사업': [{'번호': '1', '이름': '숲 지키기', '부서': '하늘부', '범위': '0/1-0/2', '과제': ['1-1-1']}, {'번호': '2', '이름': '물 아끼기', '부서': '하늘부', '범위': '0/3-0/4', '과제': []}], '고침': [], '정할것': [], '살필것': []}
    tasks = {'1-1-1': '숲속 인식 제고 및 물길 예방교육 강화'}
    sheet.suggest(t, sheet.Pages([]), tasks, book)
    assert [("'숲속'" in c['무엇'], "'물길'" in c['무엇']) for c in t['살필것']] == [(True, False), (False, True)]
    t['살필것'][1]['결정'] = '참고(물길 안전 자료)'
    t['고침'].append({'사업': '1', '작업': '참고', '바꿀': '숲속 자료를 신청할 수 있다', '원문': ''})
    sheet.suggest(t, sheet.Pages([]), tasks, book)
    assert [c['결정'] for c in t['살필것']] == ['참고(물길 안전 자료)']


def test_new_counts_are_compared_with_the_rest_of_the_plan(tmp_path):
    """새로 넣은 횟수가 시수표와 다르면 알린다. 예산 항목 뒤에 넣은 운영 내용도 알린다."""
    import review
    body = [first('앞'), table([['학급회의', '월 2회 이상'], ['숲길 걷기', '연 1회']]), p('1. 운영'), p('학급회의를 월 1회 이상 연다.'), p('2. 소요 예산'), p('100천원'), p('학생에게 알린다.')]
    book = Book(write(tmp_path/'글.hwpx', [body]))
    rows = [(1, {'작업': '넣기', '갈래': '횟수', '위치': '0/2', '바꿀': '학급회의를 월 1회 이상 연다.'}), (2, {'작업': '넣기', '갈래': '학교', '위치': '0/5', '바꿀': '학생에게 알린다.'})]
    said = review.other_counts(rows, book)
    assert len(said) == 1 and '고침 1' in said[0] and '월 2회' in said[0] and not review.other_counts(rows[1:], book)
    late = review.after_budget({'사업': [{'범위': f'0/1-0/{len(book.tops(0))-1}'}]}, rows, {(0, i): q for i, q in enumerate(book.tops(0))})
    assert len(late) == 1 and "2('2. 소요 예산'" in late[0] and '1(' not in late[0]


def test_a_moved_program_asks_for_a_new_name(tmp_path):
    """옮겨 온 사업의 제목에 옛 담당 이름이 남아 있으면 그 이름에 메모를 단다. 부서가 한글 파일만 열어도 안다."""
    src, t = moving_school(tmp_path)
    book = Book(src)
    for n, name in ((10, '김하늘'), (5, '이바다')):
        next(tc for tc in outer_tables(book.tops(0)[n])[0].iter(P+'tc') if cell_text(tc) == '담당').find('.//'+P+'t').text = name
    named = tmp_path/'이름.hwpx'
    book.save(named)
    book, record = run(named, tmp_path, t)
    memos = [''.join(z.text or '' for z in f.iter(P+'t')) for q in book.tops(0) for f in q.iter(P+'fieldBegin') if f.get('type') == 'MEMO']
    assert record['옮긴사업'] and memos.count('하늘부에서 옮겨 온 사업입니다. 담당 이름을 고쳐 주세요.') == 1


def test_a_list_in_a_text_box_is_told(tmp_path):
    """장 표지의 글상자에 늘어놓은 사업 목록은 고치지 않고 알린다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p(raw='<hp:rect><hp:drawText><hp:subList>'+p('1. 별빛 관찰')+p('2. 구름 기록하기')+p('3. 새소리 듣기')+'</hp:subList></hp:drawText></hp:rect>'),
                                               *(q for n, s in enumerate(('별빛 관찰', '구름 기록하기', '새소리 듣기'), 1) for q in (table([[str(n), s, '하늘부']], 1), p('한다.')))]]))
    t = {'부서': [], '정할것': [], '살필것': [], '사업': [{'번호': f'하늘부 {n}', '이름': s, '부서': '하늘부', '범위': f'0/{2*n}-0/{2*n+1}', '판정': '그대로'} for n, s in enumerate(('별빛 관찰', '구름 기록하기', '새소리 듣기'), 1)],
         '고침': [{'순번': 1, '작업': '지우기', '사업': '하늘부 2', '위치': '0/4-0/5', '갈래': '학교', '왜': '합친다'}, {'순번': 2, '작업': '새 사업', '사업': '하늘부 4', '위치': '0/7', '본문': [['0/6', '4 | 바람 듣기 | 하늘부'], ['0/7', '듣는다.']], '왜': '협의록', '갈래': '학교'}]}
    t['사업'][1]['판정'] = '합치기'
    t['사업'].append({'번호': '하늘부 4', '이름': '바람 듣기', '부서': '하늘부', '범위': '', '판정': '새로 넣기'})
    import follow
    _, left = follow.Follow(t, book, {'하늘부': [t['사업'][0], t['사업'][2], t['사업'][3]]}).run()
    assert any("글상자의 사업 목록에 합치거나 없앤 '구름 기록하기'" in s for s in left) and any("글상자의 사업 목록에 새 사업 '바람 듣기'" in s for s in left)


# ── 검토에서 나온 작은 것 ──
def test_dates_are_not_added_to_a_judgment_file(tmp_path):
    """사업마다의 판정을 적은 파일이면 사업표로 읽다가 까닭을 알 수 없는 오류가 났다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('2027. 5. 13.(수)에 연다.')]])
    for n, value in enumerate(({'사업': {'1-1-1': {'판정': '그대로'}}, '고침': []}, {'고침': []}, ['2027-05-05'])):
        part = tmp_path/f'0{n}.json'
        part.write_text(json.dumps(value, ensure_ascii=False), encoding='utf-8')
        with pytest.raises(Problem, match='이미 있는 판정 파일입니다. 새 이름을 쓰거나'):
            proof.main([str(src), '--year', '2027', '--add', str(part)])
        assert json.loads(part.read_text(encoding='utf-8')) == value


def test_papers_with_like_names_are_all_read(school, tmp_path, capsys):
    """학년마다 받은 협의록은 긴 이름의 끝만 다르고, 설문은 엑셀과 한글의 이름이 같다. 이름을 도구가 정하므로 저마다 다른 이름으로 담아야 한다."""
    long, folder = '2026학년도 2학기 교육과정 운영 평가회 및 2027학년도 교육과정 수립 협의록', tmp_path/'읽기'
    for grade in ('1학년', '2학년'):
        outline.main([str(write(tmp_path/f'{long}({grade}).hwpx', [[first('앞'), p(f'{grade} 의견')]])), '--read', str(folder)])
    assert sorted(f.name[-14:] for f in folder.iterdir()) == ['협의록(1학년) 0.txt', '협의록(2학년) 0.txt']
    wb = Workbook()
    wb.active.append(['도서를 늘리자'])
    wb.save(tmp_path/'설문.xlsx')
    write(tmp_path/'설문.hwpx', [[first('앞'), p('숲길을 걷자')]])
    capsys.readouterr()
    for name in ('설문.xlsx', '설문.hwpx', '설문.hwpx'):
        outline.main([str(tmp_path/name), '--read', str(folder)])
    assert {f.name: words for f in folder.glob('설문*') for words in ('도서를 늘리자', '숲길을 걷자') if words in f.read_text(encoding='utf-8')} == {
        '설문.txt': '도서를 늘리자', '설문(2) 0.txt': '숲길을 걷자', '설문(3) 0.txt': '숲길을 걷자'}
    assert capsys.readouterr().out.count('이름이 같은 글 파일이 있어') == 2
    plan = dump(tmp_path/'표.json', filled(school))
    outline.main([str(school), '--table', str(plan), '--read', str(folder)])
    with pytest.raises(Problem, match='01 하늘부.txt이.* 새 폴더 이름'):          # 부서별 글은 옛것과 섞이면 안 된다
        outline.main([str(school), '--table', str(plan), '--read', str(folder)])


def test_show_takes_a_range_over_sections(tmp_path, capsys):
    """--range처럼 받는다. 부서 계획이 구역 끝에 걸치면 0/2060-2/2 같은 범위를 읽게 된다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('별빛'), p('구름')], [first('바람')], [first('숲길'), p('나무'), p('뒤')]])
    outline.main([str(src), '--show', '0/2-2/1', '0/1,2/2-2/99'])
    assert capsys.readouterr().out.split('\n')[:-1] == ['[0/2] 구름', '[1/0] 바람', '[2/0] 숲길', '[2/1] 나무', '[0/1] 별빛', '[2/2] 뒤']
    with pytest.raises(Problem, match='2구역에는 문단이 3개'):
        outline.main([str(src), '--show', '2/7'])
    with pytest.raises(Problem, match='앞에서 뒤로'):
        outline.main([str(src), '--show', '2/1-0/2'])


def codes_in(tmp_path, capsys, programs, *tables):
    """앞쪽 표를 넣은 계획서에 --codes를 돌린 (고침의 위치와 글, 화면)."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), *tables]])
    plan = dump(tmp_path/'표.json', {'부서': [], '정할것': [], '고침': [], '사업': [{'번호': c, '이름': n, '부서': '하늘부', '범위': '', '과제': k} for c, n, k in programs]})
    sheet.main([str(plan), '--codes', str(src)])
    return [(r['위치'], r['지금'], r['바꿀']) for r in json.loads(plan.read_text(encoding='utf-8'))['고침']], capsys.readouterr().out


STARS = [('1-1-1', '별빛 관찰 활동', ['3-1-1']), ('1-1-2', '구름 기록하기', ['3-1-2']), ('1-1-3', '숲길 걷기 활동', ['3-1-3'])]


@pytest.mark.parametrize('code', ['{}', '{}-1'])          # 학교의 사업 번호가 세 마디일 때와 네 마디일 때
def test_a_list_of_last_years_tasks_keeps_its_codes(tmp_path, capsys, code):
    """교육청 방향표에는 우리 사업과 이름이 같은 과제가 몇 개 섞여 있다. 그 줄만 올해 번호로 바꾸면 표가 뒤섞인다."""
    tasks = [['1-1-1', '바다 지키기'], ['1-1-2', '별빛 관찰 활동'], ['1-1-3', '마음 돌보기'], ['1-2-1', '숲길 걷기 활동 넓히기'], ['1-2-2', '몸 튼튼 교실'], ['1-2-3', '함께 읽기'], ['1-2-4', '바른 식생활']]
    ours = [['과제', '사업', '부서'], ['1-1-2', '별빛 관찰 활동', '하늘부'], ['1-2-5', '구름 기록하기', '하늘부'], ['1-2-6', '본문에 없는 사업', '숲부']]
    got, out = codes_in(tmp_path, capsys, [(code.format(c), n, k) for c, n, k in STARS], table([['번호', '과제'], *tasks]), table([a+b for a, b in zip(tasks[:3], tasks[4:])]), table(ours))
    assert got == [('0/3#0:1,0', '1-1-2', '3-1-1'), ('0/3#0:2,0', '1-2-5', '3-1-2')] and '잇지 못한 번호 칸 1곳' in out
    assert '건너뛴 표' in out and '0/1#0  번호 칸 7곳 가운데 우리 사업과 이어진 것은 2곳이다. 첫 줄 "1-1-1 | 바다 지키기"' in out and '0/2#0  번호 칸 6곳' in out


def test_short_names_with_program_numbers_are_still_ours(tmp_path, capsys):
    """총괄표에 사업 이름을 줄여 적어 이름으로는 거의 잇지 못해도, 사업 번호가 있으면 교육청 방향표가 아니다."""
    programs = [(f'1-1-{n}-1', f'{name} 활동 운영', [f'3-1-{n}']) for n, name in enumerate(('별빛 관찰', '구름 기록', '숲길 걷기', '달빛 산책', '노을 그리기'), 1)]
    rows = [['1-1-1-1', '별빛 관찰 활동 운영', '2-1-1']]+[[f'1-1-{n}-1 {short}', '', f'2-1-{n}'] for n, short in ((2, '구름'), (3, '숲길'), (4, '달빛'), (5, '노을'))]
    got, out = codes_in(tmp_path, capsys, programs, table(rows))
    assert got == [('0/1#0:0,2', '2-1-1', '3-1-1')] and '잇지 못한 번호 칸 4곳' in out and '건너뛴' not in out


def test_every_code_left_alone_is_listed(tmp_path, capsys):
    """잇지 못한 줄은 많아도 자르지 않는다. 과제 칸이 둘인 줄, 다른 사업의 번호와 우연히 같은 줄도 빠뜨리지 않는다."""
    programs = [(f'9-9-{n}', f'가상 사업 {n:02}', [f'3-1-{n}']) for n in range(1, 41)]
    rows = [[f'가상 사업 {n:02}', f'1-1-{n}', ''] for n in range(1, 41)]+[['과제가 둘인 줄', '1-2-1', '1-2-2'], ['본문에 없는 사업', '9-9-3', '']]+[[f'없는 사업 {n:02}', f'2-1-{n}', ''] for n in range(1, 71)]
    got, out = codes_in(tmp_path, capsys, programs, table(rows))
    assert got == [(f'0/1#0:{n-1},1', f'1-1-{n}', f'3-1-{n}') for n in range(1, 41)]
    assert '번호 칸 72곳은' in out and '0/1#0:40,1  과제가 둘인 줄' in out and '0/1#0:41,1  본문에 없는 사업' in out and '0/1#0:111,1  없는 사업 70' in out and '건너뛴' not in out


def test_program_numbers_and_tall_cells_in_front_tables(tmp_path, capsys):
    """사업 번호를 적은 열이면 번호가 틀렸어도 과제 번호로 바꾸지 않고 알리기만 한다. 이름과 함께 여러 줄에 걸친 번호 칸은 바꾼다."""
    got, out = codes_in(tmp_path, capsys, STARS, table([['번호', '사업'], ['1-1-1', '별빛 관찰 활동'], ['1-1-2', '구름 기록하기'], ['1-1-9', '숲길 걷기 활동'], ['1-1-7', '없어진 사업']]),
                        table([['과제', '사업', '시기'], ['1-2-1', '별빛 관찰 활동', '4월'], [None, None, '10월'], ['1–2–2', '구름 기록하기', '날마다']], spans={(1, 0): 2, (1, 1): 2}),
                        table([['과제', '사업'], ['1-2-1', '별빛 관찰 활동'], [None, '구름 기록하기']], spans={(1, 0): 2}))
    assert got == [('0/2#0:1,0', '1-2-1', '3-1-1'), ('0/2#0:3,0', '1–2–2', '3-1-2')]
    assert '잇지 못한 번호 칸 2곳' in out and '0/1#0:3,0  1-1-9 | 숲길 걷기 활동 (사업 번호 열. 본문의 번호는 1-1-3)' in out and '0/1#0:4,0  1-1-7 | 없어진 사업 (사업 번호 열' in out
    assert '0/3#0  번호 칸 1곳 가운데 우리 사업과 이어진 것은 0곳' in out          # 여러 사업에 걸친 과제 번호는 어느 사업을 따를지 알 수 없다


def after_map(tmp_path, capsys, covers, *pick):
    """표지마다 사업 두 개가 딸린 계획서에 --map을 돌린 화면."""
    body = [first('앞')]+[q for n, c in enumerate(covers, 1) for q in (c, table([[f'{n}-1', f'별빛 관찰 {n}', '담당']], 1), p('본다.'), table([[f'{n}-2', f'구름 기록 {n}', '담당']], 1), p('5. 운영 방침'))]
    src = write(tmp_path/f'글{len(list(tmp_path.iterdir()))}.hwpx', [body+[p('부록', 2)]])
    outline.main([str(src), '--map', *pick, f'끝=0/{len(body)}'])
    return capsys.readouterr().out


def long_cover(number, name):
    """번호와 이름과 사업 목록이 한 상자의 다른 문단에 든 표지. 글이 길어 제목 묶음에는 들지 않는다."""
    lines_ = p(number, 2)+p(name, 2)+''.join(p(f'{k}. 별빛과 구름을 함께 관찰하고 기록하며 나누는 활동 {k}') for k in range(1, 9))
    return p(raw=f'<hp:rect><hp:drawText><hp:subList>{lines_}</hp:subList></hp:drawText></hp:rect>')


def test_a_missed_cover_between_numbered_covers_is_told(tmp_path, capsys):
    """'04 인성안전부' 다음이 '06 학교운동부'이면 05의 사업이 모두 앞 부서의 것이 된다. 어느 번호가 없고 어디를 볼지 알린다."""
    named, told = [box('01 하늘부'), box('02 숲부'), box('04 바람부')], '빠진 번호 · 부서 표지 3번이 없습니다. 2 숲부[0/6]와 4 바람부[0/16] 사이(0/7-0/15)에 있는지 보세요. '
    for cover, near in ((table([['03', '물부']], 2), "표지로 보이는 곳: 0/11 '03 | 물부'(한 줄 표 24pt)"), (picture('image1'), '표지로 보이는 곳: 0/11 그림(부서=0/11:이름)'), (p('표지 없음'), '큰 제목이나 그림이 없으니')):
        covers = [*named[:2], cover, named[2]]
        assert told+near in after_map(tmp_path, capsys, covers, '부서=1', '사업=2')
        assert '부서 표지' not in after_map(tmp_path, capsys, covers, '부서=1,0/11:물부', '사업=2')         # 주소로 더하면 풀린다. 이름만 적어도 된다
    listed = [long_cover(f'0{n}', name) for n, name in enumerate(('하늘부', '숲부', '물부', '바람부'), 1)]
    assert told+"표지로 보이는 곳: 0/11 '03물부1. 별빛" in after_map(tmp_path, capsys, listed, '부서=0/1:하늘부,0/6:숲부,0/16:바람부', '사업=1')          # 이름을 적어 줘도 제자리의 번호를 읽는다
    assert '부서 표지 1번이 없습니다. 2 숲부[0/6] 앞(0/0-0/5)에 있는지' in after_map(tmp_path, capsys, [picture('image1'), *named[1:2], box('03 물부')], '부서=1', '사업=2')
    assert '부서 표지' not in after_map(tmp_path, capsys, [box('하늘부'), table([['숲부', '계획']], 2), box('물부')], '부서=1', '사업=2')          # 번호를 붙이지 않는 계획서


def test_numbers_are_taken_off_the_name_of_a_cover(tmp_path, capsys):
    both = p(raw=f"<hp:rect><hp:drawText><hp:subList>{p('03', 2)}{p('물부', 2)}</hp:subList></hp:drawText></hp:rect>")          # 번호와 이름이 한 상자의 두 문단
    out = after_map(tmp_path, capsys, [table([['01', '하늘부']], 2), box('02. 숲부'), both, box('바람부 04')], '부서=0/1,0/6,0/11,0/16', '사업=0/2,0/7,0/12,0/17')
    assert [s.split(' 0/')[0] for s in out.split('\n')[:4]] == ['하늘부', '숲부', '물부', '바람부'] and '부서 표지' not in out
    assert [outline.dept_name(s) for s in ('하늘부 2 팀', '12월 행사부', '01')] == ['하늘부 2 팀', '12월 행사부', '01']


def test_the_first_days_of_a_school_year_stay_in_it():
    """2028년에는 3월 2일이 목요일이다. 작년의 화요일을 지키면 2월 29일이 되어 앞 학년도로 넘어간다."""
    (where, line, old, new, why, ask, _), = proof.dates(FakeBook('적응 활동 3. 2.(화)부터'), 2028, proof.known_holiday, None)
    assert ask and new == '' and '학사일정에서 확인' in why
    assert [r[3] for r in proof.dates(FakeBook('적응 활동 3. 9.(화)부터'), 2028, proof.known_holiday, None)] == ['3. 7.(화)']


def test_departments_see_where_it_changed(school, tmp_path):
    """앞장에서 바뀐 것과 우리 파일에서 바뀐 것을 가리고, 한 표에서 같은 까닭으로 고친 여러 칸은 한 줄로 묶는다."""
    t, row = filled(school), {'왜': '시수를 맞춤', '확인': '승인'}
    t['고침'] = [{**row, '사업': '', '작업': '칸', '위치': f'0/1#0:{r},1', '바꿀': '17', '알릴부서': '숲부', '_어디': f'표 · 줄 {r}'} for r in (1, 2)]
    t['고침'] += [{**row, '사업': '2-1-1-1', '작업': '칸', '위치': f'0/13#0:{r},2', '바꿀': '3회', '_어디': f'표 · 돌봄부 | 줄 {r}'} for r in (1, 2)]
    shared(school, tmp_path, t)
    rows = [[c.value or '' for c in r] for r in load_workbook(tmp_path/'부서'/'숲부'/'바뀐 내용.xlsx')['바뀐 문장'].iter_rows(min_row=2)]
    assert [(r[1], r[2]) for r in rows] == [('표 칸 고침', '앞장이나 부록(우리 파일에는 없음) · 표 · 줄 1'), ('표 칸 고침', '앞장이나 부록(우리 파일에는 없음) · 표 · 줄 2'), ('표 칸 고침 2곳', '표 · 돌봄부 | 줄 1')]
    said = (tmp_path/'부서'/'숲부'/'안내.txt').read_text(encoding='utf-8-sig')
    assert '바뀐 문장 3건(이 가운데 2건은 앞장이나 다른 부서 파일에서 바뀐 것)' in said and '새로 넣은 사업 0개' in said
# ── 두 번째 검토: 쪽 맞추기 ──
def floating(s):
    """'글자처럼 취급'을 끈 표"""
    return s.replace('<hp:inMargin', '<hp:pos treatAsChar="0"/><hp:inMargin')


MONTHS = [first('월별 활동 계획'), p('별자리를 정한다.')]


@pytest.mark.parametrize('gap, says, count', [(0, "1 가상 사업('월별 활동 계획'부터): 1줄을 줄이면 제 쪽에 들어갑니다.", 5), (1, '당겼습니다. 1\n', 4)])
def test_a_page_is_as_high_as_the_paper_says(paper, tmp_path, capsys, gap, says, count):
    """표 한 쪽만 든 구역에서 표가 다음 쪽으로 밀리면 남은 글은 두어 줄뿐이다. 그것을 한 쪽의 높이로 보면 '많이 늘었으니 그대로 두어도 됩니다'가 된다."""
    said, pages, _ = fitted(tmp_path, capsys, [TITLE, *rows(3)], {'1': f'0/2-0/5,1/0-1/{2+gap}'}, [added('1/0')], [*MONTHS, *[p('')]*gap, table([['월', '활동'], ['3월', '달을 본다.']], height=7900-1100*gap)])
    assert says in said and '그대로 두어도' not in said and len(pages) == count


@pytest.mark.parametrize('page, lowest, want', [
    ('width="59528" height="84188" landscape="WIDELY"', 0, 74188), ('width="59528" height="84188" landscape="NARROWLY"', 0, 49528),
    ('width="84188" height="59528" landscape="NARROWLY"', 0, 49528), ('width="59528" height="84188" landscape="NARROWLY"', 70000, 71000)])
def test_the_height_of_a_page_turned_sideways(tmp_path, page, lowest, want):
    """가로 쪽은 너비와 높이가 바뀌어 적혀 있을 때도 있고 아닐 때도 있다. 글이 그보다 아래에 있으면 글을 믿는다."""
    root = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('뒤').replace('vertpos="0"', f'vertpos="{lowest}"')]])).sections[0]
    old = root.find('.//'+P+'pagePr')
    old.getparent().replace(old, ET.fromstring(f'<hp:pagePr xmlns:hp="{P[1:-1]}" {page}><hp:margin header="1000" footer="2000" top="3000" bottom="4000"/></hp:pagePr>'))
    assert lines.page_height(root) == want


BUDGET = [['구분', '금액'], *[['재료비', '1,000원']]*4]


def test_a_floating_table_reaches_below_its_line(paper, tmp_path, capsys):
    """글자처럼 취급하지 않는 표는 줄 정보에 윗변만 있다. 표가 다음 쪽으로 넘어가도 한글은 표가 시작한 쪽만 알려 준다."""
    body = [TITLE, *rows(6, 2), floating(table(BUDGET, height=600))]
    said, pages, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/11'}, [added('0/3')])
    assert '당겼습니다. 1\n' in said and len(pages) == 3 and blanks == [616]*2
    (tmp_path/'꽉 찬 쪽').mkdir()
    said, pages, _ = fitted(tmp_path/'꽉 찬 쪽', capsys, [TITLE, *rows(8), floating(table(BUDGET, height=600))], {'1': '0/2-0/11'}, [added('0/3', 3)])
    assert '1 가상 사업: 3줄을 줄이면' in said
    assert lines.rooms(Book(tmp_path/'꽉 찬 쪽'/'계획서.hwpx'), [{'번호': '1', '이름': '가상 사업', '범위': '0/2-0/11'}]) == {'1': 0}


def test_only_tables_that_push_the_text_are_added(tmp_path):
    """본문과 나란히 놓인 표와 종이에 자리를 잡은 표는 글을 밀지 않는다. 표 다음에 글이 이어지면 그 글이 놓인 자리를 믿는다."""
    def spots(s, *after):
        root = Book(write(tmp_path/f'{len(list(tmp_path.iterdir()))}.hwpx', [[first('앞'), s.replace('vertpos="0"', 'vertpos="15000"'), *after]])).sections[0]
        root.find('.//'+P+'margin').set('bottom', str(84188-20000))
        return lines.placed(root)[1][1]

    near, own = floating(table(BUDGET, height=2000)), '<hp:pos treatAsChar="0"'
    assert spots(near) == [(15000, 5000, 0), (0, 5000, 0)]
    assert spots(near.replace(own, own+' vertRelTo="PAPER"')) == spots(near.replace('<hp:tbl id', '<hp:tbl textWrap="SQUARE" id')) == [(15000, 1000, 0)]
    assert spots(near.replace('height="10000"/>', 'height="10000"/><hp:outMargin top="500" bottom="500"/>', 1)) == [(15000, 5000, 0), (0, 6000, 0)]
    assert spots(near, p('이어진다.').replace('vertpos="0"', 'vertpos="7000"')) == [(15000, 5000, 0), (0, 7000, 0)]           # 행이 갈라지지 않아 조금 더 내려온다
    assert spots(near, p('이어진다.').replace('vertpos="0"', 'vertpos="17000"')) == [(15000, 2000, 0)]


def spread(tmp_path, body, *programs):
    """배치가 계산된 가상 계획서와 사업 목록. programs는 사업마다 (첫 문단, 끝 문단)이다."""
    lay(write(tmp_path/'처음.hwpx', [[first('앞'), *body]]), tmp_path/'계획서.hwpx')
    return tmp_path/'계획서.hwpx', [{'번호': str(n), '이름': f'가상 사업 {n}', '부서': '하늘부', '범위': f'0/{a}-0/{b}', '판정': '그대로'} for n, (a, b) in enumerate(programs, 1)]


def test_lines_left_are_those_of_the_tightest_page(tmp_path):
    """한 쪽을 나눠 쓰는 사업은 아래 사업까지 놓고 남은 자리를, 쪽이 여럿인 사업은 가장 빠듯한 쪽의 자리를 말한다."""
    second = table([['2', '구름 기록', '담당']], 1)
    path, programs = spread(tmp_path, [TITLE, *rows(4), second, *rows(3), TITLE, *rows(9), turned(p('세부 계획')), *rows(3)], (1, 5), (6, 9), (10, 23))
    assert lines.rooms(Book(path), programs) == {'1': 2, '2': 2, '3': 1}

    def warned(*edits):
        t = {'부서': [], '정할것': [], '사업': programs, '고침': [{**r, '왜': '바뀌었다'} for r in edits]}
        return [s.split('준다. ')[1] for s in sheet.verify(t, Book(path), [], {})[1] if '넘칠 듯한' in s]

    assert warned(added('0/3', 2)) == [] and warned(added('0/3', 4)) == ['1(2줄)']            # 아래 사업이 넘치지만, 글을 넣은 사업에 말한다
    assert warned(added('0/3', 3), added('0/8', 2, '2')) == ['1(3줄)'] and warned(added('0/3', 2), added('0/8', 3, '2')) == ['2(3줄)']
    assert warned(added('0/3', 4), added('0/8', 4, '2')) == ['1(4줄), 2(2줄)']
    assert warned(added('0/12', 3, '3')) == ['3(2줄)'] and warned(added('0/21', 3, '3')) == []


@pytest.mark.parametrize('after, n', [(8, 2), (5, 7)])
def test_a_table_pushed_from_the_first_page_needs_its_own_room(paper, tmp_path, capsys, after, n):
    """첫 쪽의 표가 밀리면 표와 그 아래 글이 모두 다음 쪽으로 간다. 마지막 쪽에 그만한 자리가 없으면 표가 밀리기 전까지만 넣을 수 있다."""
    body = [TITLE, *rows(5), table(BUDGET, height=1000), *rows(1+after)]
    path, programs = spread(tmp_path, body, (1, len(body)))
    assert lines.rooms(Book(path), programs) == {'1': n}
    for more in (0, 1):
        (tmp_path/str(more)).mkdir()
        _, pages, _ = fitted(tmp_path/str(more), capsys, body, {'1': f'0/2-0/{len(body)+1}'}, [added('0/3', n+more)])
        assert len(pages) == 4+more


@pytest.mark.parametrize('body, edits, says', [
    ([TITLE, *rows(9), p(''), turned(table([['시기'], ['4. 15.(수)']])), *rows(5)], [added('0/3', 3)], ['1 가상 사업: 2줄을 줄이면']),
    ([TITLE, *rows(5), p(''), turned(table([['시기'], ['4. 15.(수)']])), *rows(5)], [added('0/9')], [])])
def test_pages_are_matched_even_when_their_first_words_changed(paper, tmp_path, capsys, body, edits, says):
    """둘째 쪽 맨 위 표의 요일을 바로잡고, 그 앞의 빈 줄은 apply.py가 뺀다. 그래도 첫 쪽은 첫 쪽끼리 견준다."""
    at = body.index(next(s for s in body if '4. 15.' in s))+2
    said, *_ = fitted(tmp_path, capsys, body, {'1': f'0/2-0/{len(body)+1}'}, [*edits, {'사업': '1', '작업': '바꾸기', '위치': f'0/{at}', '지금': '4. 15.(수)', '바꿀': '4. 15.(목)'}])
    assert ('쪽이 늘어난' in said) == bool(says) and all(w in said for w in says)


def second(code='2', height=1000):
    return table([[code, '구름 기록', '담당']], 1, height=height)


@pytest.mark.parametrize('n', [1, 2])
def test_a_page_with_only_the_title_is_not_counted(paper, tmp_path, capsys, n):
    """제목 상자가 앞쪽 끝에 걸쳐 갈라진 짧은 사업. 제목만 걸친 쪽까지 두 쪽으로 세면, 새 쪽에서 시작하게 한 뒤 한 줄이 남아도 '당겼습니다'라고 한다."""
    body = [TITLE, *rows(9), floating(second(height=3000)), *rows(7, 2)]
    said, pages, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/11', '2': '0/12-0/21'}, [added('0/14', n, '2')])
    assert '갈라진 제목 상자 1곳은 다음 쪽에서 시작' in said and pages[2].startswith('2구름기록담당')
    if n == 1:
        assert '당겼습니다. 2\n' in said and len(pages) == 4 and blanks[0] < 1100
    else:           # 빈 줄로는 모자란다
        assert '당겼습니다' not in said and '2 가상 사업: 1줄을 줄이면' in said and blanks == [1100]*2


def test_the_title_above_goes_along_and_later_titles_are_seen(paper, tmp_path, capsys):
    """갈라진 제목을 다음 쪽으로 보내면 바로 위의 묶음 제목도 함께 가고, 그 때문에 밀려 새로 갈라진 뒤의 제목도 고친다."""
    group = table([['1-2', '기록하는 학교', '하늘부']], 3)
    body = [TITLE, *rows(7), p(''), group, floating(second(height=2000)), *rows(7), floating(second('3', 3000)), *rows(2)]
    said, pages, _ = fitted(tmp_path, capsys, body, {'1': '0/2-0/10', '2': '0/12-0/19', '3': '0/20-0/22'}, [added('0/21', who='3')])
    assert '갈라진 제목 상자 2곳은' in said and '아직' not in said
    assert [t[:7] for t in pages[2:4]] == ['1-2기록하는', '3구름기록담당'] and '1-2' not in pages[1]


def test_titles_are_not_enlarged_when_the_page_is_full(paper, tmp_path, monkeypatch, capsys):
    """원래 글자가 잘리던 제목 상자를 늘려서 사업이 두 쪽이 되면, 그 제목은 그대로 두고 까닭을 말한다. 고침이 없는 사업에 '넣은 글을 줄이라'고 하지 않는다."""
    def cramped(job, a, b, *rest, seconds=180):         # 이름이 긴 제목은 두 줄이 된다
        out, book = lay(a, b, *rest), Book(b)
        for q in (q for top in book.tops(0) for q in top.iter(P+'p') if len(own_text(q)) > 20):
            ET.SubElement(ET.SubElement(q, P+'linesegarray'), P+'lineseg', vertpos='0', vertsize='2400', spacing='600')
        Path(b).unlink()
        book.save(b)
        return out

    def title(code, name):
        return turned(table([[code, name+' 기록을 함께하는 학년별 생태 전환 교육', '담당']], 1))

    monkeypatch.setattr(hwp, 'hangul', cramped)
    body = [title('1', '별빛 관찰과 구름'), *rows(10), title('2', '숲길 걷기와 나무'), *rows(5), title('3', '바람 재기와 물결'), *rows(8, 2)]
    said, pages, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/12', '2': '0/13-0/18', '3': '0/19-0/29'}, [added('0/14', who='2')])
    assert '제목 상자 2곳의 높이도 늘렸습니다. "숲길 걷기와' in said and re.search('제목 상자 1곳은 그대로 두었습니다.*"별빛 관찰과', said)
    assert '당겼습니다. 3\n' in said and '쪽이 늘어난' not in said and len(pages) == 5 and blanks[0] < 1100


def test_a_program_that_was_pushed_names_the_one_that_pushed(paper, tmp_path, capsys):
    said, pages, _ = fitted(tmp_path, capsys, [TITLE, *rows(3), second(), *rows(5)], {'1': '0/2-0/5', '2': '0/6-0/11'}, [added('0/3', 3)])
    assert '쪽이 늘어난 사업 1개.\n  2 가상 사업: 앞에 있는 1 가상 사업의 글에 밀렸습니다. 거기서 2줄을 줄이면' in said and len(pages) == 4


COST = [p('4. 예산'), table(BUDGET, height=600)]          # 3770 + 1870


@pytest.mark.parametrize('body, edit, stays, held', [
    ([*rows(7), *COST, p('5. 기대 효과'), *rows(2)], added('0/3'), '4. 예산', True),                                                         # 줄을 더해 표만 밀렸다
    ([*rows(7), *COST, p('5. 기대 효과'), *rows(8)], added('0/3'), '4. 예산', False),                                                        # 함께 넘기면 끝이 다음 쪽으로 넘친다
    ([*rows(9), p(''), p('5. 기대 효과'), p('가. 월별 계획'), *COST[1:], *rows(2)], {**CUT, '위치': '0/3-0/4'}, '가. 월별 계획', True)])      # 줄을 빼서 제목이 딸려 올라왔다
def test_a_heading_left_alone_at_the_bottom_goes_with_its_table(paper, tmp_path, capsys, body, edit, stays, held):
    """사업의 쪽 수는 그대로인데 제목만 쪽 끝에 남고 표는 다음 쪽으로 간 것을 알리고, 제목에 '다음 문단과 함께'를 켠다."""
    body = [TITLE, *body]
    said, pages, _ = fitted(tmp_path, capsys, body, {'1': f'0/2-0/{len(body)+1}'}, [edit])
    hwp.main(['check', str(tmp_path/'결과.hwpx'), '--before', str(tmp_path/'계획서.hwpx')])
    assert f"쪽 끝에 제목만 남은 곳 1곳. hwp.py fit이 제목도 아래 글과 함께 넘깁니다.\n  1 가상 사업: '{stays}'만 남고 그 아래의 표는" in capsys.readouterr().out
    assert ('제목도 아래 글과 함께 다음 쪽으로 보냈습니다' in said) == held and (f"'{stays}'만 남고" in said) == (not held)
    assert re.sub(r'\s', '', stays) in pages[2 if held else 1] and len(pages) == 4 and ('5.기대효과가.월별계획' in pages[2] or '가.' not in stays)
    book = Book(tmp_path/'맞춤.hwpx')
    shapes, new = book.head.find('.//'+H+'paraProperties'), Book(tmp_path/'결과.hwpx').head.find('.//'+H+'paraProperties')
    assert len(shapes) == int(shapes.get('itemCnt')) == len(new)+held and [q.get('id') for q in shapes] == [str(n) for n in range(len(shapes))]


def test_the_end_of_a_floating_table_counts_as_the_program(paper, tmp_path, capsys):
    """끝의 빈 줄 뒤에 자리 차지 예산표가 있는 사업. 표의 윗변만 제 쪽에 들여 놓고 '당겼습니다'라고 하지 않는다. 당기지 못하면 빈 줄은 그대로 두고 표 제목을 표와 함께 넘긴다."""
    body = [TITLE, *rows(5, 1), p('4. 예산'), p(''), floating(table(BUDGET, height=600))]
    said, pages, blanks = fitted(tmp_path, capsys, body, {'1': '0/2-0/11'}, [added('0/3', 3)])
    assert '당겼습니다' not in said and '1 가상 사업: 2줄을 줄이면' in said and blanks == [1100]*2
    assert pages[2].startswith('4.예산구분') and '제목도 아래 글과 함께 다음 쪽으로 보냈습니다. "4. 예산"' in said and len(pages) == 4


def test_a_heading_that_was_always_alone_is_not_told(paper, tmp_path, capsys):
    body = [TITLE, *rows(7), *COST, p('5. 기대 효과'), *rows(2)]
    said, *_ = fitted(tmp_path, capsys, body, {'1': '0/2-0/14'}, [{'사업': '1', '작업': '바꾸기', '위치': '0/3', '지금': '활동을', '바꿀': '활동과 준비물을'}])
    assert '제목만' not in said and '넘긴' not in said


@pytest.mark.parametrize('lines_, below, want', [
    ('4. 예산', table(BUDGET), True), ('&lt; 월별 운영 계획 &gt;', table(BUDGET), True), ('(단위: 천원)', table(BUDGET), True), ('나. 세부 계획', p('- 3월에 모집한다.'), True),
    ('나. 세부 계획', p('1) 모집'), True), ('□ 운영 방침', p('자치회가 이끈다.'), True),
    ('- 학교 운동장', p('- 때: 3월'), False), ('나. 자치 활동 활성화', p('다. 안전 교육 강화'), False), ('나. 자치 활동 활성화', p('5. 예산'), False),        # 같은 단계나 윗단계의 글이 이어진다
    ('가. 학생 참여를 확대한다.', table(BUDGET), False), ('○ 대상: 전교생', table(BUDGET), False), ('※ 비가 오면 미룸', table(BUDGET), False), ('운영 방침', p('자치회가 이끈다.'), False)])
def test_what_counts_as_a_heading(tmp_path, lines_, below, want):
    """번호로 시작하고 아래 단계의 글이 이어지거나, 바로 아래가 표인 짧은 글만 제목으로 본다. 틀리게 알리느니 놓친다."""
    all_ = hwp.rows_of(write(tmp_path/'글.hwpx', [[first('앞'), *map(p, ('1. 목적', '가. 별을 본다.', '1) 달을 본다.')), p(lines_), below]]))
    order = {mark: n for n, mark in enumerate(dict.fromkeys(row.mark for row in all_))}
    assert hwp.heads(all_[4], all_[5], order) == want


@pytest.mark.parametrize('gaps, pages_', [(2, 3), (0, 4)])
def test_a_line_or_two_left_on_a_new_page_is_told_or_pulled(paper, tmp_path, capsys, gaps, pages_):
    """글을 줄였더니 둘째 쪽에 한 줄만 남았다. 쪽 수는 그대로라 늘어난 사업으로는 보이지 않는다."""
    body = [TITLE, *rows(13-gaps, gaps)]
    said, pages, _ = fitted(tmp_path, capsys, body, {'1': '0/2-0/15'}, [{**CUT, '위치': '0/14-0/15'}])
    hwp.main(['check', str(tmp_path/'결과.hwpx'), '--before', str(tmp_path/'계획서.hwpx')])
    assert '끝의 한두 줄만 새 쪽에 남은 사업 1개.' in (seen := capsys.readouterr().out) and '1 가상 사업: 끝의 1줄이 새 쪽에 있습니다. ' in seen
    assert len(pages) == pages_ and ('당겼습니다. 1\n' in said) == bool(gaps) and ('끝의 1줄이 새 쪽에 있습니다. 1줄을 줄이면' in said) == (not gaps)


def test_blanks_of_fixed_height_cannot_be_lowered(paper, tmp_path, capsys):
    """줄 간격이 고정 값이면 빈 줄의 글자를 줄여도 높이가 그대로다. 줄일 수 있다고 셈하면 몇 줄이 넘쳐도 '1줄'이라고 한다."""
    plan = tmp_path/'처음.hwpx'
    write(plan, [[first('가상 교육계획'), box('하늘부'), TITLE, *rows(6, 4), turned(p('부록', 2))]])
    book = Book(plan)
    for gap in book.head.iter(H+'lineSpacing'):
        gap.set('type', 'FIXED')
    plan.unlink()
    book.save(plan)
    lay(plan, tmp_path/'계획서.hwpx')
    programs = [{'번호': '1', '이름': '가상 사업', '부서': '하늘부', '범위': '0/2-0/12'}]
    assert lines.rooms(Book(tmp_path/'계획서.hwpx'), programs) == {'1': 0}
    run(tmp_path/'계획서.hwpx', tmp_path, {'부서': [{'이름': '하늘부', '범위': '0/1-0/12'}], '고침': [added('0/3', 3)], '사업': programs})
    hwp.main(['fit', str(tmp_path/'결과.hwpx'), str(tmp_path/'맞춤.hwpx'), '--before', str(tmp_path/'계획서.hwpx')])
    assert '1 가상 사업: 3줄을 줄이면' in capsys.readouterr().out


def test_pulled_programs_open_as_they_were_measured(paper, tmp_path, monkeypatch, capsys):
    """한글은 문단에 남아 있는 옛 줄 정보를 그대로 쓴다. 글꼴이 다른 PC에서 계산한 줄이면 잰 것보다 길 수 있으니, 당긴 사업에서는 지우고 그대로 연 파일도 세어 본다."""
    body, programs, edits = [TITLE, *rows(6, 4)], {'1': '0/2-0/12'}, [added('0/3')]
    said, *_ = fitted(tmp_path, capsys, body, programs, edits)
    tops = Book(tmp_path/'맞춤.hwpx').tops(0)
    assert '당겼습니다. 1\n' in said and not any(next(q.iter(P+'lineseg'), None) is not None for q in tops[2:14]) and next(tops[1].iter(P+'lineseg'), None) is not None

    def longer_when_opened(job, src, dst, *marks, seconds=180):
        pages, where = lay(src, dst, *marks) if marks and marks[0] else (lay(src, dst), None)
        return (pages, [*where[:-1], where[-1]+(Path(src).name == '맞춤.hwpx')]) if where else pages

    monkeypatch.setattr(hwp, 'hangul', longer_when_opened)
    (tmp_path/'다시').mkdir()
    said, *_ = fitted(tmp_path/'다시', capsys, body, programs, edits)
    assert '당겼습니다' not in said and '아직 다음 쪽까지 가는 사업 1개. 그림으로 보고 글을 한두 줄 줄이세요. 1\n' in said


@pytest.mark.parametrize('pages, words, want', [
    (['앞쪽글관찰한날마다하늘빛과구름의모양을칠해', '운영한다.다음글', '관찰한날마다'], '관찰한날마다하늘빛과구름의모양을칠해운영한다.', [1, 2]),           # 끝의 다섯 글자만 넘어갔다
    (['앞쪽글새줄을', '적는다.다음글', '적는다.'], '새줄을적는다.', [1, 2]),                                                        # 짧은 문장이 나뉘었다
    (['관찰한날마다하늘빛과구름의구분금액', '모양을칠해남긴다.다음글', '끝'], '관찰한날마다하늘빛과구름의모양을칠해남긴다.', [1, 2]),                   # 표의 글은 본문 뒤에 적혀 있다
    (['앞쪽글', '적는다.다음글', '새줄을'], '새줄을적는다.', [])])
def test_words_on_two_pages_are_found_however_they_are_split(pages, words, want):
    assert sorted(n+1 for n in hwp._places(pages, words)) == want


def test_a_short_cell_is_looked_for_with_its_row(paper, tmp_path, monkeypatch, capsys):
    """표 칸의 '3회'를 '4회'로 고쳤다. '4회'만으로 찾으면 상관없는 쪽까지 모두 뽑는다. 끝내 찾지 못한 글은 몇 곳인지 알린다."""
    body = [TITLE, p('모임은 한 해에 4회 연다.'), turned(p('세부 계획')), table([['구분', '횟수'], ['나눔', '3회']]), p('별빛을 본다.')]
    fixes = [{'사업': '1', '작업': '칸', '위치': '0/5#0:1,1', '바꿀': '4회'}, {'사업': '1', '작업': '바꾸기', '위치': '0/6', '지금': '별빛을 본다.', '바꿀': '달을 관찰한다.'}]
    _, texts, _ = fitted(tmp_path, capsys, body, {'1': '0/2-0/6'}, fixes)
    assert hwp.red_words(tmp_path/'맞춤.hwpx') == [('나눔4회', '4회'), ('달을관찰한다.',)]

    class Fake:
        PageCount = len(texts)

        def GetPageText(self, i, option):
            return texts[i].replace('달을', '')

        def CreatePageImage(self, path, i, *rest):
            return Path(path).write_bytes(b'') is not None

    monkeypatch.setattr(hwp, '_open', lambda *_: None)
    monkeypatch.setattr(hwp, 'pairs', lambda made, folder: [Path(f) for _, f in made])
    monkeypatch.setattr(hwp, 'hangul_all', lambda job, items, seconds: [(True, job(Fake(), *args)) for args in items])
    hwp.main(['image', str(tmp_path/'맞춤.hwpx'), '바뀐곳', str(tmp_path/'그림')])
    said = capsys.readouterr().out
    assert '쪽 가운데 1쪽.' in said and '003.bmp' in said and '바뀐 글 1곳은 어느 쪽에 있는지 찾지 못했습니다' in said and '수백 쪽' not in said


def test_a_layout_that_fitted_once_is_not_thrown_away():
    """빈 줄로 당겨 제 쪽에 들어간 뒤, 제목만 남은 곳까지 고치려다 다시 넘쳤으면 당겨 둔 모양으로 돌아간다."""
    def size(pages):
        return hwp.Length(pages, 900, 5000, 1760, 1, '맨 위', 0)

    job, title = object.__new__(hwp.Fitting), ('소요예산', '1', [(0, 5)], False)
    job.now, job.before = {'1': '0/1-0/9'}, {'lengths': {'1': size(1)}}
    job.held, job.titles, job.small, job.stuck, job.turned, job.sent = {}, {}, {(0, 1, '0', 0, 1): (700, '긴 제목')}, set(), {(0, 7): ('방침', False)}, {'1'}
    job.tried = [({'1': .7}, {}, {}, {'1': size(2)}, {}), ({'1': .5}, {}, dict(job.small), {'1': size(1)}, {}), ({'1': .5}, {(0, 5): title}, dict(job.small), {'1': size(2)}, dict(job.turned))]
    ratios = {}
    assert job.recall('1', ratios) and ratios == {'1': .5} and not job.held and job.titles and not job.small and not job.turned and not job.sent
    job.tried = job.tried[:1]
    assert not job.recall('1', {})


def test_duties_of_a_unit_without_a_cover(tmp_path):
    """계획서에 표지가 없는 '늘봄'의 일을 왼쪽 부서의 것으로 읽지 않는다. '보건' 칸의 일은 '영양/보건'의 것이다."""
    duty = table([['학년부', '1', '입학 업무, 예비소집, 1학년 적응 활동을 맡는다', '늘봄', '실장', '교육복지일반학교사업(교육비, 통신비)'],
                  [None, '2', '디벗 관리', None, '실무사', '악기 관리'],
                  ['체육교육부', '보건', '미세먼지 업무, 감염병 업무, 별빛 걷기 대회', '하늘부', '부장', '숲길 걷기 운영']], spans={(0, 0): 2, (0, 3): 2})
    body = [first('앞'), table([['1', '서울형 교육복지사업의 내실화']], 1), p('돕는다.'), table([['2', '미세먼지 예방교육']], 1), p('막는다.'), duty]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [], '사업': [{'번호': '1', '이름': '서울형 교육복지사업의 내실화', '부서': '하늘부', '범위': '0/1-0/2'}, {'번호': '2', '이름': '미세먼지 예방교육', '부서': '체육교육부', '범위': '0/3-0/4'},
                              {'번호': '3', '이름': '급식', '부서': '영양/보건', '범위': ''}]}
    none, other, _ = sheet_duties(src, t)
    assert other == {'늘봄(계획서에 없는 부서)': ['교육복지일반학교사업(교육비, 통신비) → 1 서울형 교육복지사업의 내실화(하늘부)'], '영양/보건': ['미세먼지 업무 → 2 미세먼지 예방교육(체육교육부)']}
    assert '악기 관리' in none['늘봄'] and '디벗 관리' in none['학년부'] and '감염병 업무' in none['영양/보건'] and '숲길 걷기 운영' in none['하늘부']


def sheet_duties(src, t):
    import duties
    return duties.compare(Book(src), t, '0/5')


# ── 작년 자료로 해 본 AI가 막힌 곳 ──
def test_numbers_at_line_ends_do_not_hide_a_quote(tmp_path):
    import pymupdf as fitz
    doc = fitz.open()
    page = doc.new_page()
    for k, line in enumerate(('주요업무', '별빛 나라', '과제 1-1-3', '2022 개정 교육과정 적용 확대', '참여 학급 150', '시간을 늘린다', '끝에서 둘째 줄', '끝줄')):
        page.insert_text((72, 60+40*k), line, fontname='korea')
    doc.save(tmp_path/'계획.pdf')
    pages, _ = sheet.read_pdf(tmp_path/'계획.pdf')
    assert sheet.quoted('2022 개정 교육과정 적용', pages, 1) == 1 and sheet.quoted('1-1-3 2022 개정', pages, 1) == 1 and not sheet.quoted('50 시간을', pages, 1)


def test_front_programs_that_are_already_in_a_department_are_told(tmp_path):
    def title(code, name):
        return table([[code, name, '담당']], 1)

    same = [p('아침마다 책을 읽고 서로의 생각을 나누며 독서 기록장을 꾸준히 쓴다.'), p('한 달에 한 번 도서관에서 작가와 만나는 시간을 갖는다.')]
    src = write(tmp_path/'글.hwpx', [[first('앞'), title('2-1-8-1', '생각 키움 독서'), *same, title('2-1-8-2', '별빛 음악회'), p('마을 사람들과 함께 노래하며 별을 보는 저녁 음악회를 강당에서 연다. 악기를 배운 학생이 무대에 선다.'),
                                    box('하늘부'), title('1-1-1-1', '책 읽는 학교'), *same, title('1-1-1-2', '구름 기록'), p('적는다.'), title('1-1-1-3', '비 재기'), p('잰다.'), p('부록', 2)]])
    outline.main([str(src), '--map', '부서=0/6', '사업=0/7,0/10,0/12', '끝=0/14', '--out', str(tmp_path/'표.json')])
    rows = [r['무엇'] for r in json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['살필것']]
    assert rows == ['부서 계획 밖에 본문이 있는 사업: [0/4] 2-1-8-2 별빛 음악회', '앞장과 부서 계획에 같은 글이 있는 사업 1개. 부서 계획을 고치면 앞장도 같게 고친다: [0/1] 2-1-8-1 생각 키움 독서 = 1-1-1-1 책 읽는 학교(100%)']


def test_required_hours_are_compared_with_the_timetable():
    import review
    rows = {'사회정서': [('[0/9#0:3] 사회정서 | 1 | 1 | 1 | 6', {'1', '6'})], '독도': [('[0/9#0:4] 독도 | 2 | 10', {'2', '10'})], '보건교육': [('[0/9#0:5] 보건교육 | 17', {'17'})]}
    said = review.short_hours(rows, [(16, '학년별 15차시 이상 사회정서교육 운영'), (62, '독도교육 실시(10시간 이상 권장)'), (95, '초·중·고 1개 학년 16차시 보건교육')])
    assert '2개' in said[0] and '16쪽' in said[0] and '95쪽' in said[0] and '독도' not in said[0]
    rows = {'사회정서': [('[0/8#0:3] 사회정서 | 3 (8)', {'3', '8'}), ('[0/9#0:3] 사회정서 | 15시간 이상 | 15 | 29', {'15', '29'})]}
    said = review.short_hours(rows, [(16, '모든 학년 17차시 이상 사회정서교육 운영')], {'사회정서': {'15'}})          # 한 학년만 29시간이어도 기준은 15시간이다
    assert '1개' in said[0] and '[0/9#0:3]' in said[0] and not review.short_hours(rows, [(16, '15차시 이상 사회정서교육 운영')], {'사회정서': {'15'}})


def test_lines_of_a_cell_keep_their_own_shape(tmp_path):
    """칸의 줄 수가 달라져도 그대로인 줄은 제 글머리와 들여쓰기를 지킨다. 번호 없이 끼어든 줄은 번호 붙은 줄이 아니라 본문 줄을 따른다."""
    from hwpx import set_cell
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['1. 별빛 관찰']])]]))
    tc = next(book.tops(0)[1].iter(P+'tc'))
    paras = tc.find(P+'subList')
    for k, words in ((1, '구름 기록하기'), (2, '비의 양 재기')):
        q = copy.deepcopy(paras[0])
        q.find('.//'+P+'t').text = words
        q.set('paraPrIDRef', str(k))
        paras.append(q)
    set_cell(tc, '1. 별빛 관찰\n새로 적는 줄\n구름 기록하기\n비의 양 재기')
    assert [q.get('paraPrIDRef') for q in tc.findall(P+'subList/'+P+'p')] == ['0', '1', '1', '2']


def test_removed_titles_do_not_show_the_teacher(tmp_path, plan_pdf):
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '별빛 관찰', '박구름']], 1), p('본다.'), p('끝')]])
    t = {'부서': [], '정할것': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/1-0/2', '판정': '없애기 검토', '이유': '끝났다'}], '고침': [{'사업': '1', '작업': '지우기', '위치': '0/1-0/2', '왜': '끝났다', '갈래': '학교'}]}
    book = tmp_path/'표.json'
    dump(book, t)
    sheet.main([str(book), str(src), str(plan_pdf), str(tmp_path/'표.xlsx')])
    wb = load_workbook(tmp_path/'표.xlsx')
    assert [r[7] for r in wb['3 고칠 문장'].iter_rows(min_row=2, values_only=True)] == ['1 | 별빛 관찰 | ○○○ 본다.'] and '박구름' not in str([r for ws in wb for r in ws.iter_rows(values_only=True)])
    wb['3 고칠 문장']['M2'] = '승인'
    wb.save(tmp_path/'표.xlsx')
    sheet.main([str(book), '--marks', str(tmp_path/'표.xlsx')])
    assert (done := json.loads(book.read_text(encoding='utf-8')))['고침'][0]['확인'] == '승인' and not apply.apply(Book(src), done)[1]


def test_a_teacher_may_edit_a_text_with_a_hidden_name(tmp_path, plan_pdf):
    """가린 이름이 든 글을 고쳐 주셔도 문서에는 이름이 그대로 들어간다. 누구인지 알 수 없게 고치셨으면 여쭙는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '별빛 관찰', '박구름']], 1), p('돌봄부(박구름, 김하늘)가 별을 본다.'), p('끝')]])
    for n, (said, want) in enumerate((('돌봄부(○○○, ○○○)가 달과 별을 본다.', '돌봄부(박구름, 김하늘)가 달과 별을 본다.'), ('돌봄부(○○○)가 달을 본다.', None))):
        book = dump(tmp_path/'표.json', {'부서': [], '정할것': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/1-0/2', '판정': '고치기', '이유': '협의록'}], '고침': [
            {'사업': '1', '작업': '바꾸기', '위치': '0/2', '지금': '돌봄부(박구름, 김하늘)가 별을 본다.', '바꿀': '돌봄부(박구름, 김하늘)가 달을 본다.', '왜': '협의록', '갈래': '학교'}]})
        path = tmp_path/f'표{n}.xlsx'
        sheet.main([str(book), str(src), str(plan_pdf), str(path)])
        wb = load_workbook(path)
        assert wb['3 고칠 문장']['I2'].value == '돌봄부(○○○, ○○○)가 달을 본다.'
        wb['3 고칠 문장']['I2'], wb['3 고칠 문장']['M2'] = said, '승인'
        wb.save(path)
        sheet.main([str(book), '--marks', str(path)])
        r = json.loads(book.read_text(encoding='utf-8'))['고침'][0]
        assert (r['바꿀'], r.get('확인', '')) == ((want, '승인') if want else ('돌봄부(박구름, 김하늘)가 달을 본다.', ''))


# ── 세 번째 검토 ──
JOIN = {'왜': '협의록: 별빛 관찰에 합치기로 함', '갈래': '옮김', '중요': '권장'}


def joining(school):
    """구름 기록을 별빛 관찰에 합치는 사업표. 남길 글을 넣고, 사업을 지우고, 앞쪽 표의 줄을 뺀다."""
    t = filled(school)
    t['사업'][1].update(판정='합치기', 이유='겹친다')
    t['고침'] = [{**JOIN, '사업': '1-1-1-1', '작업': '넣기', '위치': '0/6', '바꿀': '구름을 날마다 기록한다.'}, {**JOIN, '사업': '1-1-1-2', '작업': '지우기', '위치': '0/7-0/8', '지금': '구름 기록 구름을 날마다 기록한다.'},
               {**JOIN, '사업': '2-1-1-1', '작업': '바꾸기', '위치': '0/12', '지금': '걷는다', '바꿀': '맨발로 걷는다'}]
    return t


@pytest.mark.parametrize('said, marks, says', [
    (['--no', '고침1'], ['제외', '승인', '승인'], '문서에서 사라집니다'), (['--no', '고침2'], ['승인', '제외', '승인'], '같은 글이 두 곳에 남습니다'), (['--no', '사업1-1-1-2'], ['제외', '제외', '승인'], '합치기의 고침 1, 2')])
def test_refusing_half_of_a_pair_is_told(school, tmp_path, capsys, said, marks, says):
    src = dump(tmp_path/'사업표.json', joining(school))
    sheet.main([str(src), '--ok', '전부', *said])
    assert says in capsys.readouterr().out and [r['확인'] for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == marks


def test_a_cover_removed_while_a_program_stays_is_told(school, tmp_path, capsys):
    t = filled(school)
    for x in t['사업'][2:]:
        x.update(판정='옮기기', 새부서='하늘부', 이유='숲부를 없앤다')
    t['고침'] = [{'사업': '', '작업': '지우기', '위치': '0/9', '왜': '협의록', '갈래': '학교'}]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), '--ok', '전부'])
    assert '표지를 지우기로' not in capsys.readouterr().out
    sheet.main([str(src), '--no', f"사업{t['사업'][3]['번호']}"])
    assert '남는 사업이 있습니다: 나무 이름표' in capsys.readouterr().out


def test_a_new_destination_needs_a_new_approval(school, plan_pdf, tmp_path, capsys):
    """엑셀을 드린 뒤 옮길 곳이 바뀌면 옛 엑셀의 승인을 새 자리에 붙이지 않는다."""
    row = {**JOIN, '사업': '1-1-1-1', '작업': '옮기기', '위치': '0/5', '뒤에': '0/8'}
    t = filled(school)
    t['고침'] = [dict(row)]

    def change(wb):
        ws = next(ws for ws in wb if ws.title[0] in '35' and ws.max_row > 1)
        ws.cell(2, [c.value for c in ws[1]].index('확인')+1).value = '승인'
        src.write_text(json.dumps({**t, '고침': [{**row, '뒤에': '0/12'}]}, ensure_ascii=False), encoding='utf-8')

    src = dump(tmp_path/'사업표.json', t)
    assert not marked(src, school, plan_pdf, tmp_path, change)['고침'][0].get('확인') and '판정 파일이 바뀌어' in capsys.readouterr().out


def test_words_beside_a_row_and_rows_she_never_saw_are_not_swept_up(school, plan_pdf, tmp_path, capsys):
    """엑셀과 함께 '나머지는 다 승인'이라고 하셔도, 줄 옆에 말을 적으신 것과 그 엑셀에 없던 것은 여쭙는다."""
    t = filled(school)
    t['고침'], t['정할것'] = [dict(GOOD), {**GOOD, '사업': '2-1-1-1', '위치': '0/12', '지금': '걷는다', '바꿀': '맨발로 걷는다'}], [{'물음': f'{w}을 언제 할까요?', '추천': '4월', '부서': '', '답': ''} for w in ('별', '숲', '산')]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    wb = load_workbook(tmp_path/'표.xlsx')
    wb['3 고칠 문장']['Q2'] = '이건 빼 주세요'
    wb['1 정할 것']['F3'] = '추천대로'
    wb.save(tmp_path/'표.xlsx')
    now = json.loads(src.read_text(encoding='utf-8'))
    now['정할것'][1]['추천'] = '9월'
    now['고침'].append({**GOOD, '사업': '1-1-2-1', '위치': '0/16', '지금': '단다', '바꿀': '만들어 단다', '순번': 3})
    dump(src, now)
    sheet.main([str(src), '--marks', str(tmp_path/'표.xlsx'), '--ok', '고침1-2,정할것1-3'])
    done, out = json.loads(src.read_text(encoding='utf-8')), capsys.readouterr().out
    assert '이 엑셀에 없던 것' in out and [q['답'] for q in done['정할것']] == ['추천대로', '', '추천대로'] and '정할것2' in out
    sheet.main([str(src), '--marks', str(tmp_path/'표.xlsx'), '--ok', '전부'])
    done = json.loads(src.read_text(encoding='utf-8'))
    assert not done['고침'][2].get('확인') and done['고침'][1]['확인'] == '승인'


def test_what_one_teacher_wiped_is_not_brought_back_by_another(school, plan_pdf, tmp_path, capsys):
    t = filled(school)
    t['고침'], t['정할것'] = [{**GOOD, '확인': '승인'}], [{'물음': '어디서 할까요?', '추천': '도서관', '부서': '', '답': '강당'}]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'교감.xlsx')])
    wb = load_workbook(tmp_path/'교감.xlsx')
    wb['3 고칠 문장']['M2'] = wb['1 정할 것']['F2'] = None
    wb.save(tmp_path/'부장.xlsx')
    for name in ('부장', '교감'):
        sheet.main([str(src), '--marks', str(tmp_path/f'{name}.xlsx')])
    done = json.loads(src.read_text(encoding='utf-8'))
    assert (done['고침'][0]['확인'], done['정할것'][0]['답']) == ('', '') and '전에 지우신 확인이나 답' in capsys.readouterr().out


def test_a_refused_row_she_rewrote_is_asked_again(school, plan_pdf, tmp_path, capsys):
    t = filled(school)
    t['고침'] = [{**GOOD, '확인': '제외'}]
    done = marked(dump(tmp_path/'사업표.json', t), school, plan_pdf, tmp_path, lambda wb: wb['3 고칠 문장'].__setitem__('I2', '달마다'))
    assert (done['고침'][0]['바꿀'], done['고침'][0]['확인']) == ('달마다', '제외') and '이렇게 반영하자는 뜻인지' in capsys.readouterr().out


def test_what_a_part_file_takes_back_is_taken_back(school, tmp_path, capsys):
    """판정 파일에서 비운 '지금'과 답은 거둔 것이다. 도구나 선생님이 적은 것만 이어 간다. 파일마다 다른 판정은 한 파일만 다시 합쳐도 남는다."""
    src, cell, ask = dump(tmp_path/'사업표.json', filled(school)), {**GOOD, '사업': '2-1-1-1', '작업': '칸', '위치': '0/13#0:1,1', '지금': '3월', '바꿀': '5월'}, {'물음': '어디서 할까요?', '추천': '도서관', '답': '강당'}
    one, two = tmp_path/'01.json', dump(tmp_path/'02.json', {'사업': {'1-1-1-1': {'판정': '옮기기', '새부서': '숲부', '이유': '담당이 숲부다', '담당': '숲부 부장'}}})
    dump(one, {'고침': [cell, GOOD], '정할것': [ask], '사업': {'1-1-1-1': {'판정': '고치기', '이유': '횟수가 늘었다', '담당': '하늘부 부장'}}})
    merged(src, one, two)
    sheet.main([str(src), '--ok', '고침2'])
    dump(one, {'고침': [{**cell, '지금': ''}, {**GOOD, '확인': '제외'}], '정할것': [{**ask, '답': ''}], '사업': {'1-1-1-1': {'판정': '고치기', '이유': '횟수가 늘었다', '담당': '하늘부 부장'}}})
    capsys.readouterr()
    done = merged(src, one)
    x = done['사업'][0]
    assert (done['고침'][0]['지금'], done['정할것'][0]['답'], done['고침'][1]['확인']) == ('', '', '제외') and '이번에 새로 적은 판정 파일을 따랐습니다' in capsys.readouterr().out
    assert (x['판정'], x['이유'], x['담당'], x['새부서']) == ('옮기기', '담당이 숲부다', '숲부 부장', '숲부')


def test_words_of_a_new_cover_are_shown_to_everyone(school, tmp_path):
    src, words = with_example(school, tmp_path), '수업이 끝난 뒤에도 안전하게 배우고 쉬게 한다.'
    t = json.loads(src.read_text(encoding='utf-8'))
    wb = load_workbook(sheet.workbook(t, tmp_path/'표.xlsx', {}))
    assert words in str([r for r in wb['2-3 새 부서'].iter_rows(values_only=True)])
    sheet.main([str(src), '--ok', '전부'])
    shared(school, tmp_path, json.loads(src.read_text(encoding='utf-8')))
    assert [r[:2] for r in dept_rows(tmp_path, '돌봄부', '바뀐 문장') if words in r[3]] == [['', '새 부서 표지']]


def test_two_changes_in_a_long_paragraph_are_both_shown(tmp_path):
    long = '별빛 관찰을 연 2회 운영하고 참여 관찰은 5월에 한 번 연다. '+'학생은 관찰한 것을 기록장에 적고 모둠별로 나누며 다음에 살필 것을 스스로 정한다. '*8
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p(long), p('부록', 2)]])
    row = {'사업': '1', '작업': '바꾸기', '위치': '0/3', '확인': '승인'}
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}], '정할것': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '판정': '고치기'}],
         '고침': [{**row, '지금': '5월에 한 번', '바꿀': '9월에 두 번', '왜': '학사일정'}, {**row, '지금': '연 2회', '바꿀': '연 3회', '왜': '협의록'}]}
    shared(src, tmp_path, t)
    assert sorted((r[2], r[3]) for r in dept_rows(tmp_path, '하늘부', '바뀐 문장')) == [('5월에 한 번', '9월에 두 번'), ('연 2회', '연 3회')]


def test_changes_go_where_the_moved_text_went(school, tmp_path):
    """옮긴 문단에서 고친 것과 메모의 물음은 글을 받은 부서에 알린다. 온 글은 고친 뒤의 글이다."""
    t, row = filled(school), {'왜': '협의록', '확인': '승인', '사업': '1-1-1-1', '위치': '0/6'}
    t['고침'] = [{**row, '작업': '옮기기', '뒤에': '0/12'}, {**row, '작업': '바꾸기', '지금': '연 2회', '바꿀': '연 3회'}, {**row, '작업': '메모', '지금': '운영한다', '바꿀': '강사비는 얼마인가요?'}]
    shared(school, tmp_path, t)
    told = {d: [tuple(r[1:4]) for r in dept_rows(tmp_path, d, '바뀐 문장')] for d in ('하늘부', '숲부')}
    assert told['하늘부'] == [('숲부(으)로 글을 보냄', '연 2회 운영한다.', '')] and ('하늘부에서 글이 옴', '', '연 3회 운영한다.') in told['숲부'] and ('문장 고침', '연 2회 운영한다.', '연 3회 운영한다.') in told['숲부']
    assert not dept_rows(tmp_path, '하늘부', '확인할 것') and '강사비' in dept_rows(tmp_path, '숲부', '확인할 것')[0][1]


def test_a_copied_front_program_is_listed_as_a_program(tmp_path):
    """앞장의 특색사업을 베껴 넣으면 받은 부서의 사업 목록과 새 사업 수에 든다. 붙인 자리의 사업이 옮겨 가도 남고, 앞장에서 지우고 넣은 것도 따라온다."""
    def title(code, name):
        return table([[code, name, '담당']], 1)

    src = write(tmp_path/'글.hwpx', [[first('앞'), title('2-1-8-1', '생각 키움 독서'), p('달마다 책을 읽는다.'), p('작년에는 학부모 120명이 함께했다.'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'),
                                    title('1-1-1-2', '구름 기록'), p('적는다.'), box('숲부'), title('2-1-1-1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]])
    t = {'정할것': [], '부서': [{'이름': '하늘부', '범위': '0/4-0/8'}, {'이름': '숲부', '범위': '0/9-0/11'}], '사업': [
        {'번호': c, '이름': n, '부서': d, '범위': f'0/{a}-0/{a+1}', '판정': '그대로'} for c, n, d, a in (('1-1-1-1', '별빛 관찰', '하늘부', 5), ('1-1-1-2', '구름 기록', '하늘부', 7), ('2-1-1-1', '숲길 걷기', '숲부', 10))]}
    row = {'사업': '', '왜': '업무분장표의 담당이 하늘부다', '확인': '승인'}
    t['고침'] = [{**row, '작업': '베끼기', '위치': '0/1-0/3', '뒤에': '0/8'}, {**row, '작업': '지우기', '위치': '0/3'}, {**row, '작업': '넣기', '위치': '0/2', '바꿀': '올해는 학부모도 고른다.'}, {**row, '작업': '옮기기', '위치': '0/7-0/8', '뒤에': '0/11'}]
    shared(src, tmp_path, t)
    assert [r[:3] for r in dept_rows(tmp_path, '하늘부', '우리 부서 사업')] == [['1-1-1-1', '별빛 관찰', '그대로'], ['2-1-8-1', '생각 키움 독서', '앞장의 글을 베껴 새로 넣음']]
    assert '새로 넣은 사업 1개(2-1-8-1 생각 키움 독서)' in (tmp_path/'부서'/'하늘부'/'안내.txt').read_text(encoding='utf-8-sig')
    assert [text(q) for q in Book(tmp_path/'부서'/'하늘부'/'하늘부.hwpx').tops(0)][-3:] == ['2-1-8-1생각 키움 독서담당', '달마다 책을 읽는다.', '올해는 학부모도 고른다.']


def test_a_department_moved_whole_keeps_its_file(school, tmp_path):
    t = filled(school)
    t['고침'] = [{'사업': '', '작업': '옮기기', '위치': '0/2-0/8', '뒤에': '0/16', '왜': '부서 차례를 바꾼다', '확인': '승인'}]
    shared(school, tmp_path, t)
    names = [text(q) for q in Book(tmp_path/'부서'/'숲부'/'숲부.hwpx').tops(0)]
    assert (tmp_path/'부서'/'하늘부'/'하늘부.hwpx').is_file() and '하늘부' not in names and names[0] == '숲부'


@pytest.mark.parametrize('work', ['옮기기', '베끼기', '지우기'])
def test_a_wrong_address_stops_when_the_text_differs(school, work):
    row = {'사업': '1-1-1-1', '작업': work, '위치': '0/5', '지금': '연 2회 운영한다.', '뒤에': '0/12', '왜': '협의록'}
    assert '그 자리의 글은 "밤하늘을 관찰한다."입니다' in apply.apply(Book(school), {**filled(school), '고침': [row]}, True)[1][0][1]
    if work != '지우기':          # 긴 범위의 첫 줄만 적어도 된다
        assert not apply.apply(Book(school), {**filled(school), '고침': [{**row, '위치': '0/5-0/6', '지금': '밤하늘을 관찰한다.'}]}, True)[1]


def test_an_emptied_department_leaves_no_memo_page(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), p('MEMO', 1), p(''), box('물부'), table([['2', '구름 기록', '담당']], 1), p('적는다.'), p('MEMO', 1), p(''), p('부록', 2)]])
    t = {'정할것': [], '부서': [{'이름': '하늘부', '범위': '0/1-0/5'}, {'이름': '물부', '범위': '0/6-0/10'}], '사업': [
        {'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '판정': '그대로'}, {'번호': '2', '이름': '구름 기록', '부서': '물부', '범위': '0/7-0/8', '새부서': '하늘부', '판정': '옮기기', '확인': '승인'}],
        '고침': [{'사업': '', '작업': '지우기', '위치': '0/6', '왜': '물부를 없앤다', '확인': '승인'}]}
    out, record = run(src, tmp_path, t, everything=False)
    assert [d['이름'] for d in record['부서']] == ['하늘부'] and [text(q) for q in out.tops(0)].count('MEMO') == 1


def test_renaming_everywhere_reaches_headers_and_footnotes(tmp_path):
    from conftest import COL, SEC
    head = f'<hp:run charPrIDRef="0">{SEC}{COL}<hp:ctrl><hp:header id="1"><hp:subList>{p("부서별 계획 · 생활부")}</hp:subList></hp:header></hp:ctrl></hp:run>'
    note = f'<hp:t>상담을 한다.</hp:t><hp:ctrl><hp:footNote number="1"><hp:subList>{p("생활부 기록장에 적는다.")}</hp:subList></hp:footNote></hp:ctrl>'
    src = write(tmp_path/'글.hwpx', [[p('', extra=head), p('생활부가 맡는다.'), p(raw=note)]])
    out, record = run(src, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '모두 바꾸기', '위치': '전체', '지금': '생활부', '바꿀': '생활안전부'}]})
    said = ''.join(out.sections[0].itertext())
    assert said.count('생활안전부') == 3 and '생활부' not in said and len(record['고침'][0]['곳']) == 3


def test_a_typed_name_keeps_the_number_in_the_document(tmp_path):
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1-1-1-1', '별빛 관찰']], 1), p('본다.'), p('1-1-1-2 달빛 산책 (담당 가나다)', 3), p('걷는다.'), table([['1-1-1-3', '바람 재기']], 1), p('잰다.')]])
    outline.main([str(src), '--map', '사업=0/1,0/3:달빛 산책,0/5', '--out', str(tmp_path/'표.json')])
    assert [(x['번호'], x['이름']) for x in json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['사업']] == [('1-1-1-1', '별빛 관찰'), ('1-1-1-2', '달빛 산책'), ('1-1-1-3', '바람 재기')]


def test_codes_beside_an_old_task_name_are_left_to_people(school, tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['번호', '서울교육 과제', '우리 학교 사업', '부서'], ['1-1-1', '바다 지키기 교육', '별빛 관찰 활동', '하늘부'], ['1-1-2', '마음 돌보기 확대', '구름 기록하기', '하늘부']]), box('하늘부'),
                                    table([['가-1', '별빛 관찰 활동']], 1), p('본다.'), table([['가-2', '구름 기록하기']], 1), p('적는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/6'}], '정할것': [], '고침': [], '사업': [
        {'번호': c, '이름': n, '부서': '하늘부', '범위': f'0/{a}-0/{a+1}', '과제': [k], '판정': '그대로'} for c, n, a, k in (('가-1', '별빛 관찰 활동', 3, '1-1-2'), ('가-2', '구름 기록하기', 5, '1-2-1'))]}
    sheet.main([str(dump(tmp_path/'표.json', t)), '--codes', str(src)])
    out = capsys.readouterr().out
    assert '고침 0건' in out and "옆 칸 '바다 지키기 교육'이(가) 작년 과제 이름일 수 있습니다" in out


@pytest.mark.parametrize('cell, want', [
    ('신입생 예비소집\n학생 기기 관리\n도서관 운영', ['신입생 예비소집', '학생 기기 관리', '도서관 운영']), ('교육과정·평가 연수, 신입생 예비소집, 도서관 운영', ['교육과정·평가 연수', '신입생 예비소집', '도서관 운영']),
    ('◾방과후 강사 채용 ◾원어민 교사 배치', ['', '방과후 강사 채용', '원어민 교사 배치']), ('디벗\n관리', ['디벗 관리']), ('· 급식 - 배식', ['', '급식', '배식'])])
def test_duties_are_split_where_people_split_them(cell, want):
    import duties
    assert duties.items(cell) == want


# ── 5회전에서 AI가 막힌 곳 ──
def test_a_new_row_is_as_tall_as_its_words(tmp_path):
    """여러 줄짜리 행 아래에 짧은 행을 넣으면 새 행은 한 줄 높이다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['가', '나'], ['긴 글', '긴 글']], height=12000)]])
    out, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': '짧은 글 | 짧은 글'}]})
    heights = [int(tc.find(P+'cellSz').get('height')) for tc in out.tops(0)[1].iter(P+'tc')]
    assert heights[:4] == [12000]*4 and heights[4] == heights[5] < 3000


def test_a_table_joined_downwards_can_be_a_model(tmp_path):
    """부서 목록처럼 첫 칸이 여러 줄에 걸친 표도 새 부서 표지나 새 사업의 본보기가 된다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '별빛 관찰', '담당']], 1), table([['생활', '별을 본다', '봄'], [None, '달을 본다', '여름']], spans={(0, 0): 2}), p('끝')]])
    t = {'부서': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/1-0/2'}, {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': ''}],
         '고침': [{'작업': '새 사업', '사업': '2', '위치': '0/2', '본문': [['0/1', '2 | 구름 기록 | 담당'], ['0/2', [['구분', '내용', '때'], ['기록', '구름을 적는다', '가을'], ['나눔', '함께 본다', '겨울']]]]}]}
    out, _ = run(src, tmp_path, t)
    made = outer_tables(out.tops(0)[4])[0]
    assert [[cell_text(tc) for tc in tr.findall(P+'tc')] for tr in made.findall(P+'tr')] == [['구분', '내용', '때'], ['기록', '구름을 적는다', '가을'], ['나눔', '함께 본다', '겨울']]


def test_a_memo_may_ask_about_a_new_program(school, tmp_path):
    t, row = filled(school), {'왜': '업무분장표', '확인': '승인', '사업': '2-1-1-9'}
    t['사업'].append({'번호': '2-1-1-9', '이름': '바람 재기', '부서': '숲부', '범위': '', '판정': '새로 넣기'})
    t['고침'] = [{**row, '작업': '메모', '위치': '2-1-1-9', '지금': '학생', '바꿀': '인원은 몇 명인가요?'}, {**row, '작업': '새 사업', '위치': '숲부', '본문': [['0/11', '2-1-1-9 | 바람 재기 | 담당'], ['0/12', '희망 학생이 바람을 잰다.']]}]
    shared(school, tmp_path, t)
    assert [r[1] for r in dept_rows(tmp_path, '숲부', '확인할 것') if r[0] == '한글 파일의 메모'] == ['2-1-1-9 바람 재기: "학생" 인원은 몇 명인가요?']
    assert [r[2] for r in dept_rows(tmp_path, '숲부', '우리 부서 사업') if r[1] == '바람 재기'] == ['새로 넣음, 메모 1개']


def test_every_question_may_be_settled_as_suggested(school, tmp_path, capsys):
    t = filled(school)
    t['정할것'] = [{'물음': '언제 할까요?', '추천': '4월', '부서': '', '답': ''}, {'물음': '어디서 할까요?', '추천': '', '부서': '', '답': ''}, {'물음': '몇 명인가요?', '추천': '20명', '부서': '하늘부', '답': ''}, {'물음': '누가 할까요?', '추천': '담임', '부서': '', '답': '사서'}]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), '--ok', '정할것'])
    assert [q['답'] for q in json.loads(src.read_text(encoding='utf-8'))['정할것']] == ['추천대로', '', '', '사서'] and '추천대로 정한 것 1건' in capsys.readouterr().out
    with pytest.raises(Problem, match='판정 파일의'):
        sheet.main([str(src), '--no', '정할것'])


def test_blank_lines_go_even_behind_a_page_setting(school, tmp_path):
    """새 쪽 앞에 머리말 설정만 든 문단이 있어도 그 앞의 빈 줄을 뺀다. 표가 길어지면 빈 줄이 넘쳐 빈 쪽이 생긴다."""
    setting = p(raw='<hp:ctrl><hp:pageHiding hideHeader="1"/></hp:ctrl><hp:t/>')
    title = table([['1', '별빛 관찰', '담당']], 1).replace('pageBreak="0"', 'pageBreak="1"', 1)
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['차례', '부서'], ['1', '하늘부']]), p(''), p(''), setting, title, p('본다.')]])
    book = Book(src)
    for i, q in enumerate(book.tops(0)):
        q.find(P+'linesegarray/'+P+'lineseg').set('vertpos', '0' if i in (0, 5) else str(i*1000))
    src.unlink()
    book.save(src)
    out, _ = run(src, tmp_path, {'부서': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/5-0/6'}], '고침': [{'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': '2 | 숲부'}]})
    assert [bool(text(q)) for q in out.tops(0)] == [True, True, False, True, True] and next(out.tops(0)[2].iter(P+'pageHiding'), None) is not None


def test_one_added_line_does_not_colour_the_whole_cell(tmp_path):
    from hwpx import MARKS
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([[p('별을 본다.')+p('연 2회 모여 기록한다.')]])]])
    out, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '칸', '위치': '0/1#0:0,0', '바꿀': '별을 본다.\n연 3회 모여 기록한다.\n결과를 나눈다.'}]})
    red = {c.get('id') for c in out.head.iter(H+'charPr') if c.get('textColor') == MARKS['빨간']}
    lines = [[(''.join(t.text or '' for t in r.findall(P+'t')), r.get('charPrIDRef') in red) for r in q.findall(P+'run')] for q in out.tops(0)[1].iter(P+'tc').__next__().iter(P+'p')]
    assert lines == [[('별을 본다.', False)], [('연 ', False), ('3회', True), (' 모여 기록한다.', False)], [('결과를 나눈다.', True)]]


# ── 5회전을 채점한 AI가 짚은 것 ──
def test_plain_oversights_are_pointed_out():
    import review
    row = {'작업': '바꾸기', '위치': '0/5', '왜': '주요업무'}
    assert '1(80교)' in review.scaled([(1, {**row, '원문': '자율사업 운영(80교)', '바꿀': '자율사업을 운영한다'}), (2, {**row, '원문': '자율사업 운영(80교)', '바꿀': '선정되면 자율사업을 운영한다'}), (3, {**row, '원문': '학교마다 연 1회', '바꿀': '연 1회'})])[0]
    said = [(1, {**row, '바꿀': '댄스를 대신할 활동'}), (2, {**row, '위치': '0/7', '바꿀': '추후 안내하는 활동'}), (3, {'작업': '메모', '위치': '0/7', '바꿀': '언제 알리나요?'}), (4, {**row, '바꿀': '검사 후 추후관리를 한다'})]
    assert [w.split(':')[0] for w in review.held({'정할것': []}, said)] == ['고침 1'] and not review.held({'정할것': [{'물음': '댄스를 무엇으로 바꿀까요?'}]}, [(1, {**row, '바꿀': '댄스활동을 대신할 것'})])
    pages = ['앞', '「별빛 도움」 통역 지원', '「구름 나눔」 상담']
    assert [w.split(':')[0] for w in review.misplaced([(1, {**row, '쪽': 2, '바꿀': '「별빛 도움」과 「구름나눔」을 신청할 수 있다'}), (2, {**row, '쪽': '', '바꿀': '「구름 나눔」'})], pages)] == ['고침 1'] and '3쪽에' in review.misplaced([(1, {**row, '쪽': 2, '바꿀': '「구름 나눔」'})], pages)[0]
    ask = {'정할것': [{'순번': 7, '물음': '임원 선거를 12월에 할까요?', '부서': '하늘부'}, {'순번': 8, '물음': '임원 선거를 12월에 할까요?', '부서': ''}]}
    assert [w[:5] for w in review.asked_twice(ask, [(3, {'작업': '메모', '위치': '0/5', '바꿀': '임원 선거를 언제 하나요?'})])] == ['정할것 7']


def test_near_identical_lines_of_two_departments(tmp_path, capsys):
    def title(code, name):
        return table([[code, name, '담당']], 1)

    lines_ = ['학생이 능동적으로 수업에 참여하도록 돕는다.', '학습 내용을 삶의 맥락에서 활용하는 수업을 한다.', '성장을 위한 놀이와 신체 활동 기회를 준다.']
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '참여 수업'), *map(p, lines_), box('숲부'), title('2', '놀이 수업'), *(p('가) '+s.replace('돕는다', '도움').replace('한다', '함').replace('준다', '줌')) for s in lines_), p('부록', 2)]])
    outline.main([str(src), '--map', '부서=0/1,0/6', '사업=0/2,0/7', '끝=0/11', '--out', str(tmp_path/'표.json')])
    outline.main([str(src), '--table', str(tmp_path/'표.json'), '--overlap'])
    assert '1(하늘부)와 2(숲부)에 거의 같은 줄 3개' in capsys.readouterr().out
    assert any('거의 같은 줄 3개' in c['무엇'] for c in json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['살필것'])


def test_a_cover_list_misses_the_program_that_came(tmp_path):
    import review
    cover = table([['번호', '사업'], ['1', '별빛 관찰'], ['2', '구름 기록']])
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), cover, table([['1', '별빛 관찰', '담당']], 1), p('본다.'), table([['2', '구름 기록', '담당']], 1), p('적는다.'), box('숲부'), table([['3', '숲길 걷기', '담당']], 1), p('걷는다.'), p('부록', 2)]])
    t = {'정할것': [], '고침': [], '부서': [{'이름': '하늘부', '범위': '0/1-0/6'}, {'이름': '숲부', '범위': '0/7-0/9'}], '사업': [
        {'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/3-0/4'}, {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/5-0/6', '새부서': '숲부', '판정': '옮기기'},
        {'번호': '3', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/8-0/9', '새부서': '하늘부', '판정': '옮기기'}]}
    book = Book(src)
    _, _, record = apply.apply(book, t, True)
    said = review.uncovered(t, record, book)
    assert len(said) == 2 and "'칸'으로 더하세요: 3 숲길 걷기" in said[0] and '나간 사업이 남아 있습니다. 빼세요: 2 구름 기록' in said[1]


def test_renaming_the_schools_own_focus_is_asked_first(tmp_path):
    import review
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('교육중점과제 실천 계획', 1), p('가. 프로그램'), table([['영역', '사업'], ['디지털 시민', '별빛 관찰']]), p('서울교육 정책방향', 1), table([['과제', '사업'], ['디지털 시민', '별빛 관찰']]), p('끝')]])
    book = Book(src)
    origin = {q: (0, i) for i, q in enumerate(book.tops(0))}
    _, _, record = apply.apply(book, {'부서': [], '사업': [], '고침': [{'순번': 4, '작업': '모두 바꾸기', '위치': '전체', '지금': '디지털 시민', '바꿀': '디지털 시민성', '갈래': '이름'}]}, True)
    from hwpx import char_heights
    assert review.ours(record, origin, char_heights(book.head)) == ['중점과제나 특색사업이 적힌 곳의 이름을 바꾸는 고침: 4(0/3). 학교가 정한 이름이면 바꾸기 전에 정할것으로 여쭈세요.']


def test_school_events_without_a_plan_are_listed(tmp_path):
    import duties
    days = [[str(n), '삼일절' if n == 1 else '가을 운동회(9.17.)' if n == 17 else '별빛 관찰 시작' if n == 20 else '대체공휴일' if n == 3 else ''] for n in range(1, 31)]
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['3월', '행사'], *days]), table([['1', '별빛 관찰', '담당']], 1), p('별빛을 본다.')]])
    assert duties.events(Book(src), {'사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3'}]}) == ['가을 운동회']


def test_the_role_of_the_teacher_in_a_title_is_told(tmp_path):
    """업무분장표와 부서가 다른 사업이면 제목에 적힌 사람의 직책도 알린다. 이름은 적지 않는다."""
    import duties
    names = ['박구름', '김하늘', '이바다', '최나무', '조가을', '정겨울', '한마음', '문바람']
    roles = ['교무부장', '연구부장', '생활부장', '과학부장', '체육부장', '안전부장', '진로부장', '교육지원2']
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '영재 교육 계획', '최나무']], 1), p('가르친다.'), table([roles, names]), table([['교육지원2팀', '영재 교육 운영']])]])
    t = {'부서': [], '사업': [{'번호': '1', '이름': '영재 교육 계획', '부서': '과학부', '범위': '0/1-0/2'}]}
    said = ' '.join(duties.rows(Book(src), t, '0/4'))
    assert '1 영재 교육 계획(과학부. 제목의 담당은 과학부장)' in said and '최나무' not in said


def test_pictures_of_a_very_long_plan_come_through_a_pdf(school, tmp_path, monkeypatch, capsys):
    """수백 쪽 문서에서는 한글이 쪽 그림을 만들지 못한다. PDF로 바꿔 뽑는다."""
    def pdf(job, src, out, seconds):
        assert job is hwp._pdf
        with fitz.open() as doc:
            for n in range(1, 4):
                doc.new_page(width=200, height=300).insert_text((20, 40), f'page {n}')
            doc.save(out)
        return 3

    monkeypatch.setattr(hwp, 'hangul_all', lambda job, items, seconds: [(True, (300, [], [], [2, 3]))])
    monkeypatch.setattr(hwp, 'hangul', pdf)
    hwp.main(['image', str(school), '2-3', str(tmp_path/'그림')])
    out = capsys.readouterr().out
    assert '300쪽이라 PDF로 바꿔 뽑습니다' in out and '300쪽 가운데 2쪽.' in out and [f.name for f in (tmp_path/'그림').iterdir()] == ['002-003쪽.png']


# ── 네 번째 검토: 엑셀과 검사 ──
@pytest.mark.parametrize('old, new', [('18', '1'), ('9', '19'), ('435', '437'), ('1,009', '1,012')])
def test_a_cell_may_change_without_a_colour(tmp_path, old, new):
    """주별 시수표는 바뀐 곳을 칠하지 않는다. 작년 숫자와 비슷한 새 숫자도 그대로 들어간다."""
    from hwpx import set_cell
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([[old]])]]))
    tc = next(book.tops(0)[1].iter(P+'tc'))
    set_cell(tc, new)
    assert cell_text(tc) == new


def test_words_that_hold_a_name_are_not_hidden(tmp_path):
    from hwpx import masked, people
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '심리정서지원', '서지원']], 1), p('돌봄교실(방학중)을 연다. 행정실(정지원)에 알린다.'), table([['행사', '담당'], ['합동 훈련', '소방서'], ['걷기', '이수현']]),
                                    table([['구역', '담당 구역'], ['1', '강당앞']])]])
    names = people(Book(src))
    assert names == {'서지원', '정지원', '이수현'}
    assert masked('심리정서지원을 행정지원부가 맡고 이수현황은 정지원이 적는다. 서지원 선생님께', names) == '심리정서지원을 행정지원부가 맡고 이수현황은 ○○○이 적는다. ○○○ 선생님께'


def test_moves_and_questions_she_never_saw_wait(school, plan_pdf, tmp_path, capsys):
    """엑셀을 드린 뒤에 생긴 옮기기와 물음, 그 사이 추천이나 옮길 부서가 바뀐 것은 '나머지는 다 승인'에 들지 않는다."""
    t = filled(school)
    t['사업'][1].update(판정='옮기기', 새부서='숲부', 이유='담당이 숲부다')
    t['정할것'] = [{'물음': '언제 할까요?', '추천': '4월에 한다', '부서': '', '답': ''}]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    now = json.loads(src.read_text(encoding='utf-8'))
    now['부서'].append({'이름': '돌봄부', '표지': '0/2', '뒤에': '숲부'})
    now['사업'][1]['새부서'] = '돌봄부'
    now['사업'][0].update(판정='옮기기', 새부서='숲부', 이유='담당이 숲부다')
    now['정할것'][0]['추천'] = '하지 않는다'
    now['정할것'].append({'물음': '없앨까요?', '추천': '없앤다', '부서': '', '답': '', '순번': 2})
    dump(src, now)
    sheet.main([str(src), '--marks', str(tmp_path/'표.xlsx'), '--ok', '전부,정할것'])
    done = json.loads(src.read_text(encoding='utf-8'))
    assert [x.get('확인') for x in done['사업'][:2]] == ['', ''] and [q['답'] for q in done['정할것']] == ['', '']
    assert '다시 여쭈세요' in (out := capsys.readouterr().out) and '정할것 2 없앨까요?' in out


def test_text_that_starts_with_an_equal_sign_stays_text(school, plan_pdf, tmp_path):
    t = filled(school)
    t['고침'] = [{**GOOD, '작업': '칸', '위치': '0/13#0:1,2', '지금': '1회', '바꿀': '=800,000원', '사업': '2-1-1-1'}]
    done = marked(dump(tmp_path/'사업표.json', t), school, plan_pdf, tmp_path, lambda wb: next(ws for ws in wb if ws.title[0] in '35' and ws.max_row > 1).__setitem__('M2', '승인'))
    assert done['고침'][0]['확인'] == '승인' and done['고침'][0]['바꿀'] == '=800,000원'
    with zipfile.ZipFile(tmp_path/'엑셀.xlsx') as z:
        assert not any(b'<f>' in z.read(n) for n in z.namelist() if 'worksheets' in n)


def test_a_program_she_keeps_keeps_its_text(school, plan_pdf, tmp_path, capsys):
    """합칠 사업의 줄 옆에 '그대로 두세요'라고 적으시면 짝이 되는 고침을 모두 여쭙는다. 사업을 승인하셔도 따로 제외하신 고침은 제외로 남는다."""
    t = joining(school)
    t['고침'][1]['지금'] = ''
    t['정할것'] = [{'물음': '구름 기록을 합칠까요?', '추천': '합친다', '부서': '', '답': ''}]
    src = dump(tmp_path/'사업표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    wb = load_workbook(tmp_path/'표.xlsx')
    wb['2-2 합치거나 없앨 사업']['H2'] = '합치지 말고 그대로 두세요'
    wb.save(tmp_path/'표.xlsx')
    sheet.main([str(src), '--marks', str(tmp_path/'표.xlsx'), '--ok', '전부'])
    assert [r.get('확인') or '' for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == ['', '', '승인'] and '두자는 뜻이면' in capsys.readouterr().out
    sheet.main([str(src), '--no', '고침1'])
    sheet.main([str(src), '--ok', '사업1-1-1-2'])
    assert [r.get('확인') or '' for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == ['제외', '승인', '승인'] and '문서에서 사라집니다' in capsys.readouterr().out


def test_half_a_pair_still_waiting_is_told(school, tmp_path, capsys):
    src = dump(tmp_path/'사업표.json', joining(school))
    sheet.main([str(src), '--ok', '고침2'])
    assert '아직 승인하지 않으셨습니다' in capsys.readouterr().out


def test_a_wiped_mark_stays_wiped_after_merging_again(school, tmp_path, capsys):
    src, part = dump(tmp_path/'사업표.json', filled(school)), dump(tmp_path/'01.json', {'고침': [{**GOOD, '확인': '승인'}], '정할것': [{'물음': '언제 할까요?', '추천': '4월', '답': '5월'}]})
    t = merged(src, part)
    t['고침'][0].update(확인='', 지우신것={'확인': '승인'})
    dump(src, t)
    dump(part, {'고침': [{**GOOD, '확인': '승인'}], '정할것': [{'물음': '언제 할까요?', '추천': '4월'}]})
    capsys.readouterr()
    done, out = merged(src, part), capsys.readouterr().out
    assert (done['고침'][0]['확인'], done['정할것'][0]['답']) == ('', '') and '지우셨으므로' in out and '답이 빠져 비웠습니다' in out


@pytest.mark.parametrize('head, row, moved', [
    (['서울교육 주요업무', '번호', '우리 학교 사업', '부서'], ['바다 지키기 교육', '1-1-1', '별빛 관찰 활동', '하늘부'], False),
    (['번호', '우리 학교 사업', '담당', '시기'], ['1-1-1', '별빛 관찰 활동', '교무부장', '학기별 1회'], True),
    (['우리 학교 사업', '번호', '담당'], ['별빛 관찰 활동', '1-1-1', '교무부장'], True)])
def test_codes_move_only_when_no_task_name_stands_beside(tmp_path, capsys, head, row, moved):
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([head, row]), box('하늘부'), table([['가-1', '별빛 관찰 활동']], 1), p('본다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/4'}], '정할것': [], '고침': [], '사업': [{'번호': '가-1', '이름': '별빛 관찰 활동', '부서': '하늘부', '범위': '0/3-0/4', '과제': ['1-1-2'], '판정': '그대로'}]}
    sheet.main([str(dump(tmp_path/'표.json', t)), '--codes', str(src)])
    assert (f'고침 {int(moved)}건' in capsys.readouterr().out)


@pytest.mark.parametrize('line, want', [
    ('1차 상담 주간 5. 11.~5. 15., 2차 상담 10. 14.(수)', '1차 상담 주간 5. 10.~5. 14., 2차 상담 10. 13.(수)'),
    ('총회 3. 18.(수), 상담 주간 5. 11.~5. 15. 운영, 발표회 10. 14.(수) 강당', '총회 3. 17.(수), 상담 주간 5. 10.~5. 14. 운영, 발표회 10. 13.(수) 강당')])
def test_weeks_and_days_in_one_line_are_fixed_in_their_order(line, want):
    assert next(iter(proof.dates(FakeBook(line), 2027, lambda day: False, None)))[6] == (line, want)


def test_short_duties_beside_a_long_name_are_read(tmp_path):
    import duties
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['부서', '업무', '담당자'], ['하늘부', '학적', '김하늘'], ['하늘부', '상담', '전문상담교사 정겨울'], ['하늘부', '도서관 운영', '정 이바다, 부 한마음'], ['숲부', '숲길 걷기', '박구름']])]])
    t = {'부서': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/0-0/0'}, {'번호': '2', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/0-0/0'}]}
    assert duties.compare(Book(src), t, '0/1')[0] == {'하늘부': ['학적', '상담', '도서관 운영']}
    assert duties.items('신입생 예비소집\n학교교육계획 수립\n도서관 운영') == ['신입생 예비소집', '학교교육계획 수립', '도서관 운영']


def test_a_name_above_a_name_is_not_a_role(tmp_path):
    import duties
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['한마음(부장)', '김하늘', '이바다', '최나무'], ['박구름', '조가을', '정겨울', '문바람'], ['강바위', '송이슬', '임봄날', '오여름'], ['부장 한마음', '서강물', '남파도', '노을빛']])]])
    assert not duties.roster(Book(src))


# ── 네 번째 검토: 쪽 맞추기 ──
def test_lines_to_cut_are_counted_where_they_were_added(paper, tmp_path, capsys):
    """앞쪽에서 낱말만 고치고 뒤쪽에 넣은 사업. 줄일 줄 수는 줄을 넣은 쪽에서 센다."""
    wide = table([['때', '할 일'], ['봄', '걷기']], height=6000)
    said, pages, _ = fitted(tmp_path, capsys, [TITLE, *rows(5), wide, *rows(3)], {'1': '0/2-0/11'},
                            [{'사업': '1', '작업': '바꾸기', '위치': '0/3', '지금': '적는다', '바꿀': '쓴다'}, added('0/11', 2)])
    assert '1줄을 줄이면 제 쪽에 들어갑니다' in said, (said, pages)


def test_a_lone_title_is_sent_on_when_no_page_is_added(paper, tmp_path, capsys):
    """앞 사업에 밀려 제목만 쪽 끝에 남았으면 다음 쪽으로 보낸다. 제목만 있던 쪽이 없어지므로 쪽 수는 그대로다."""
    second = [table([['2', '구름 기록', '담당']], 1), *rows(4)]
    said, pages, _ = fitted(tmp_path, capsys, [TITLE, *rows(6), *second], {'1': '0/2-0/8', '2': '0/9-0/13'}, [{**added('0/4'), '바꿀': '새 줄이다.\n또 한 줄이다.'}])
    assert any('구름기록' in page and page.count('활동을') >= 4 for page in pages), (said, pages)


def test_a_name_glued_to_a_title_is_still_hidden(tmp_path, plan_pdf):
    """지울 사업의 '지금'에 제목과 담당 이름을 붙여 적어도 칸마다 나눠 적어서 이름이 가려진다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰 운영', '김하늘']], 1), p('목적'), table([['2', '구름 기록', '이바다']], 1), p('적는다.'), p('부록')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/5'}], '정할것': [], '고침': [{'작업': '지우기', '사업': '1', '위치': '0/2-0/3', '지금': '1별빛 관찰 운영김하늘 목적', '바꿀': '', '왜': '협의록', '갈래': '학교', '쪽': ''}],
         '사업': [{'번호': '1', '이름': '별빛 관찰 운영', '부서': '하늘부', '범위': '0/2-0/3', '판정': '없애기 검토', '이유': '협의록', '과제': [], '담당': '김하늘'}, {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/4-0/5', '판정': '그대로', '이유': '', '과제': [], '담당': '이바다'}]}
    sheet.main([str(dump(tmp_path/'사업표.json', t)), str(src), str(plan_pdf), str(tmp_path/'표.xlsx')])
    assert '김하늘' not in str([row for ws in load_workbook(tmp_path/'표.xlsx') for row in ws.iter_rows(values_only=True)])
    _, record = run(src, tmp_path, t)
    assert record['고침'][0]['지금'] == '1 | 별빛 관찰 운영 | 김하늘 목적'


# ── 부서 표지 ──
LIST = table([['번호', '사업'], ['1', '별빛 관찰']], height=2000)


@pytest.mark.parametrize('blanks, pulled', [(3, True), (0, False)])
def test_a_cover_that_overflowed_is_pulled_or_named(paper, tmp_path, capsys, blanks, pulled):
    """부서 표지의 표에 사업 하나를 더 적어 표지가 한 쪽을 넘치면 표지의 빈 줄을 낮추고, 낮출 빈 줄이 없으면 어느 부서의 표지인지 알린다."""
    front = [*rows(6-blanks, blanks), LIST]
    at = len(front)+1
    more = [{'작업': '행 넣기', '위치': f'0/{at}#0:1', '바꿀': f'2 | {name}'} for name in ('구름 기록', '바람 재기')]
    said, pages, _ = fitted(tmp_path, capsys, [*front, TITLE, *rows(6, 4)], {'1': f'0/{at+1}-0/{at+11}'}, more)
    assert ('구름기록' in pages[0]) == pulled, (said, pages)
    assert '하늘부 표지' in said and ('줄을 줄이면' in said) != pulled, said


def test_covers_are_the_pages_before_the_first_program(tmp_path):
    from lines import covers
    title, group = table([['1', '별빛 관찰', '담당']], 1), table([['1-1', '과제', '하늘부']], 1)
    body = [first('앞'), box('하늘부'), p('목적'), turned(group), title, p('본다.'), box('숲부'), p('목적'), title, p('걷는다.')]
    far = [box('바람부'), p('목적')], [first(''), p('사업 목록')], [first(''), group, title, p('분다.')]          # 표지와 첫 사업 사이에 구역이 바뀐다
    programs = [{'번호': '1', '범위': '0/4-0/5'}, {'번호': '2', '범위': '0/8-0/9'}]
    depts = [{'이름': '하늘부', '범위': '0/1-0/5'}, {'이름': '숲부', '범위': '0/6-0/9'}, {'이름': '새부', '범위': ''}, {'이름': '바다부', '범위': '0/4-0/9'}]          # 바다부는 표지 없이 첫 사업의 제목에서 시작한다
    book = Book(write(tmp_path/'글.hwpx', [[*body, *far[0]], *far[1:]]))
    found = covers(book, [*depts, {'이름': '바람부', '범위': '0/10-0/11,1/0-1/1,2/0-2/3'}], [*programs, {'번호': '3', '범위': '2/2-2/3'}])
    assert [(x['번호'], x['범위']) for x in found] == [('하늘부 표지', '0/1-0/2'), ('바람부 표지', '0/10-0/11,1/0-1/1')]          # 숲부는 표지와 첫 사업이 한 쪽을 쓴다


def test_a_longer_group_title_counts_toward_the_program_below(tmp_path):
    """묶음 제목이 두 줄이 되면 그 아래 사업이 밀린다. 반영하기 전의 어림에도 든다."""
    from hwpx import set_cell
    from lines import Ruler
    group, title = table([['1-1', '짧은 과제', '하늘부']], 1), table([['1', '별빛 관찰', '담당']], 1)
    lay(write(tmp_path/'처음.hwpx', [[first('앞'), turned(group), title, p('본다.')]]), tmp_path/'글.hwpx')
    book = Book(tmp_path/'글.hwpx')
    rows_ = [{'번호': '1', '이름': '별빛 관찰', '범위': '0/2-0/3'}]
    ruler = Ruler(book)
    before = ruler.programs(book, rows_)['1'][1][0][1]
    set_cell(list(book.tops(0)[1].iter(P+'tc'))[1], '아주 긴 과제 이름 '*30)
    assert ruler.programs(book, rows_)['1'][1][0][1] > before+1000


# ── 6회전에서 헛경고로 나온 것 ──
def test_a_line_that_survives_almost_as_is_is_not_lost(school, plan_pdf, tmp_path, capsys):
    """글자 한두 개만 다른 줄이 다른 부서에 남아 있으면 사라지는 글이 아니다. 정말 사라지는 줄은 알린다."""
    body = [first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), p('안정과 성장을 위한 놀이 및 실제 활동 기회를 충분히 제공한다.'), p('밤하늘 관찰 기록장을 학급마다 만들어 돌려 읽는다.'),
            table([['2', '구름 기록', '담당']], 1), p('안정과 성장을 위한 놀이 및 실체 활동 기회를 충분히 제공함.'), p('끝')]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/6'}], '정할것': [], '고침': [{'작업': '지우기', '사업': '1', '위치': at, '지금': '', '바꿀': '', '왜': '협의록', '갈래': '학교', '쪽': ''} for at in ('0/3', '0/4')],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/4', '판정': '고치기', '이유': '협의록', '과제': []}, {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/5-0/6', '판정': '그대로', '이유': '', '과제': []}]}
    sheet.main([str(dump(tmp_path/'표.json', t)), str(src), str(plan_pdf)])
    out = capsys.readouterr().out
    assert '지우면 문서에서 아주 사라지는 글이 있는 고침 1건' in out and '고침 2: "' in out and '고침 1: "' not in out


def test_only_changes_of_content_count_as_too_many():
    t = {'사업': [{'번호': str(n), '이름': f'사업 {n}', '부서': '하늘부', '범위': f'0/{n}-0/{n}'} for n in range(30)],
         '고침': [{'작업': '바꾸기', '사업': str(n), '위치': f'0/{n}', '지금': '가', '바꿀': '나', '갈래': kind, '쪽': 3} for n, kind in enumerate(['이름']*21+['대상']*4)]}
    assert not sheet.too_much(t)
    for r in t['고침']:
        r['갈래'] = '대상'
    assert '본문을 고칩니다' in sheet.too_much(t)[0]


@pytest.mark.parametrize('asked, quiet', [('달빛 산책 활동을 새로 넣을까요?', True), ('9-1을 숲부에 새로 넣을까요?', True), ('산책로를 고칠까요?', False)])
def test_a_new_program_counts_as_asked_by_its_name_or_number(school, plan_pdf, tmp_path, capsys, asked, quiet):
    t = filled(school)
    t['사업'].append({'번호': '9-1', '이름': '새롭게 여는 달빛 산책 활동', '부서': '숲부', '범위': '', '판정': '새로 넣기', '이유': '협의록', '과제': []})
    t['고침'].append({'작업': '새 사업', '사업': '9-1', '위치': '숲부', '본문': [['0/11', '9-1 | 새롭게 여는 달빛 산책 활동 | 담당']], '왜': '협의록', '갈래': '학교', '쪽': ''})
    t['정할것'] = [{'물음': asked, '추천': '넣는다', '부서': '', '답': ''}]
    sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
    assert ('이름이나 번호를 적어 물으세요' not in capsys.readouterr().out) == quiet


# ── 빈 줄만 넘친 쪽 ──
@pytest.mark.parametrize('lines, blanks', [(7, 2), (6, 3)])
def test_blank_lines_alone_do_not_open_a_page(paper, tmp_path, capsys, lines, blanks):
    """사업 끝의 빈 줄만 다음 쪽으로 넘쳐도 빈 쪽이 생긴다. 뒤에 한 쪽짜리 '수정 보완 사항' 상자가 오는 계획서에 흔하다."""
    sheet_ = table([['수정 보완 사항']], height=19000)
    body = [TITLE, *rows(lines), *[p('')]*blanks, sheet_]
    said, pages, _ = fitted(tmp_path, capsys, body, {'1': f'0/2-0/{2+lines+blanks}'}, [added('0/4')])
    assert len(pages) == 4 and all(pages), (said, pages)


def test_a_nearly_empty_page_is_named_after_its_program(paper, tmp_path, capsys):
    """fit으로 당길 수 없는 빈 쪽이면 어느 사업의 것인지 알린다."""
    body = [TITLE, *rows(8), table([['가']], height=1500), turned(p('다음 쪽'))]
    said, pages, _ = fitted(tmp_path, capsys, body, {'1': '0/2-0/11'}, [added('0/4')])
    line = next((s for s in said.split('\n') if s.startswith('거의 빈 쪽이 새로')), '')
    assert '1 가상 사업' in line, (said, pages)


def test_two_pages_on_a_sheet_are_printed_one_by_one(tmp_path):
    """'모아찍기'로 저장된 문서도 PDF의 쪽 번호가 문서의 쪽 번호와 같아야 한다."""
    src = write(tmp_path/'글.hwpx', [[first('앞')]])
    xml = '<s><config-item name="PrintMethod" type="short">{}</config-item><config-item name="ZoomX" type="short">98</config-item></s>'
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(tmp_path/'모아.hwpx', 'w') as out:
        for item in z.infolist():
            if item.filename != 'settings.xml':
                out.writestr(item, z.read(item))
        out.writestr('settings.xml', xml.format(4))
    made = hwp.one_a_sheet(tmp_path/'모아.hwpx', tmp_path/'낱장.hwpx')
    with zipfile.ZipFile(made) as z:
        assert z.read('settings.xml').decode() == xml.format(0) and z.namelist()[0] == 'mimetype'
    assert hwp.one_a_sheet(made, tmp_path/'또.hwpx') == made and hwp.one_a_sheet(__file__, tmp_path/'또.hwpx') == str(__file__)


# ── 부서가 제목 옆에 적힌 계획서 ──
@pytest.mark.parametrize('title, want', [
    ('학교자율시간 교육연구부, 학년부(김하늘, 3~6학년 부장)', ('', '학교자율시간', '교육연구부, 학년부')),
    ('꿈과 끼를 키우는 방과후․돌봄 방과후․돌봄(김하늘)', ('', '꿈과 끼를 키우는 방과후․돌봄', '방과후·돌봄')),
    ('급식관리 업무추진활동 문예체부(김하늘)○)', ('', '급식관리 업무추진활동', '문예체부')),
    ('3. 별빛 관찰 【하늘부】', ('3', '별빛 관찰', '하늘부'))])
def test_departments_beside_a_title(title, want):
    import outline
    assert outline.parts_of(title) == want


def test_one_department_spelled_two_ways_is_one(tmp_path, capsys):
    import outline
    titles = [('별빛 관찰', '하늘·바다부'), ('구름 기록', '하늘바다부'), ('숲길 걷기', '하늘․바다부'), ('바람 재기', '숲부, 하늘·바다부')]
    src = write(tmp_path/'글.hwpx', [[first('앞'), *(x for name, dept in titles for x in (p(f'{name} {dept}(김하늘)', 3), p('적는다.')))]])
    outline.main([str(src), '--range', '0/1-0/8', '--map', '사업=0/1,0/3,0/5,0/7', '--out', str(tmp_path/'표.json')])
    t = json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))
    assert [x['부서'] for x in t['사업']] == ['하늘·바다부']*3+['숲부'] and t['사업'][3]['담당'] == '숲부, 하늘·바다부'


# ── 내어쓰기 ──
def indented(book, *values):
    """문단 모양 0, 1, …에 들여쓰기를 적는다. 한글이 저장한 파일처럼 새 단위와 옛 단위(두 배)로 두 번 적힌다."""
    from lxml import etree as ET
    for q, (value, left) in zip(book.head.iter(H+'paraPr'), values):
        box = '<hh:margin><hc:intent value="{}"/><hc:left value="{}"/></hh:margin>'
        q.append(ET.fromstring(f'<hp:switch xmlns:hp="{P[1:-1]}" xmlns:hh="{H[1:-1]}" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core"><hp:case>{box.format(value, left)}</hp:case>'
                               f'<hp:default>{box.format(2*value, 2*left)}</hp:default></hp:switch>'))


def test_a_line_that_wraps_hangs_after_its_bullet(tmp_path):
    from lines import Ruler, hang, indents
    from hwpx import drop_lines, set_cell
    long = '학생이 스스로 관찰한 것을 기록장에 적고 친구들과 함께 이야기를 나누며 다음 관찰을 준비한다. '*2
    lay(write(tmp_path/'처음.hwpx', [[first('앞'), p('  - 짧은 줄'), p('  - 고칠 줄'), p('  - '+long), p('  첫 줄만 띄운 글'), p('1) 이미 내어쓴 줄', para=1), table([['· 짧은 칸']]), p('- 차례')]]), tmp_path/'글.hwpx')
    book = Book(tmp_path/'글.hwpx')
    indented(book, (0, 700), (-1500, 0))
    for q in book.sections[0].iter(P+'lineseg'):
        q.set('horzsize', '42000')
    ruler, tops = Ruler(book), book.tops(0)
    ruler.seen[tops[3]] = [ruler.seen[tops[3]][0][0]]*2, 0           # 원래 두 줄이던 글
    for n, new in ((2, '  - '+long), (3, '  - '+long+'그리고'), (4, '  '+long), (5, '1) '+long)):
        next(tops[n].iter(P+'t')).text = new
        drop_lines(tops[n])
    cell = next(tops[6].iter(P+'tc'))
    set_cell(cell, '· '+long)
    hang(book, ruler)
    shapes = book.head.find('.//'+H+'paraProperties')

    def told(q):
        return [int(x.get('value')) for x, _ in indents(shapes[int(q.get('paraPrIDRef'))])]

    assert [told(tops[n]) for n in (1, 3, 4, 5, 7)] == [[0, 0], [0, 0], [0, 0], [-1500, -3000], [0, 0]]
    for q in (tops[2], next(cell.iter(P+'p'))):
        now, old = told(q)
        assert now < -400 and old == 2*now
        assert {x.get('value') for x in shapes[int(q.get('paraPrIDRef'))].iter() if x.tag.endswith('}left')} == {'700', '1400'}          # 첫 줄은 제자리다
    assert shapes.get('itemCnt') == str(len(shapes)) and [q.get('id') for q in shapes] == [str(n) for n in range(len(shapes))]


def test_new_lines_hang_when_the_plan_is_changed(tmp_path):
    long = '학생이 스스로 관찰한 것을 기록장에 적고 친구들과 함께 이야기를 나누며 다음 관찰을 준비한다. '*2
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('- 본다.'), p('끝')]]))
    indented(book, (0, 0))
    book.save(tmp_path/'들여.hwpx')
    out, _ = run(tmp_path/'들여.hwpx', tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '넣기', '위치': '0/1', '바꿀': '- '+long+'\n- 짧다.'}]})
    shapes = list(out.head.iter(H+'paraPr'))
    assert ['-' in next(x.get('value') for x in shapes[int(q.get('paraPrIDRef'))].iter() if x.tag.endswith('}intent')) for q in out.tops(0)] == [False, False, True, False, False]


@pytest.mark.parametrize('words, told', [('학교운영위원회', True), ('위원회의', False), ('1,250,000원', True), ('2회', False)])
def test_a_word_split_down_a_narrow_cell_is_told(school, plan_pdf, tmp_path, capsys, words, told):
    """좁은 칸에 긴 낱말을 넣으면 글자가 세로로 쪼개진다. 금액은 두 줄로만 나뉘어도 잘못 읽는다. 원래 그런 칸은 알리지 않는다."""
    book = Book(school)
    cells = list(book.tops(0)[13].iter(P+'tc'))
    for tc in cells:
        tc.find(P+'cellSz').set('width', '3000')
    from hwpx import set_cell
    set_cell(cells[0], '원래긴낱말이든칸')
    for q in cells[0].iter(P+'p'):          # 한글이 저장한 문서에는 줄 정보가 있다
        q.append(copy.deepcopy(next(book.tops(0)[1].iter(P+'linesegarray'))))
    book.save(tmp_path/'좁은.hwpx')
    t = filled(school)
    t['고침'] = [{**GOOD, '작업': '칸', '위치': '0/13#0:1,2', '지금': '1회', '바꿀': words, '사업': '2-1-1-1'}]
    sheet.main([str(dump(tmp_path/'표.json', t)), str(tmp_path/'좁은.hwpx'), str(plan_pdf)])
    out = capsys.readouterr().out
    assert ('[0/13#0:1,2] 칸이 좁아' in out) == told and '원래긴낱말' not in out


def test_constitution_day_is_a_holiday_from_2026():
    import datetime as dt
    assert [proof.known_holiday(dt.date(year, 7, 17)) for year in (2025, 2026, 2027)] == [False, True, True]
    assert proof.known_holiday(dt.date(2027, 7, 19))          # 2027년 7월 17일은 토요일이라 월요일에 대신 쉰다
    assert not proof.known_holiday(dt.date(2022, 7, 18))      # 일요일이었지만 쉬는 날이 아니었다


def test_a_decision_for_every_department_is_still_hers(school, plan_pdf, tmp_path, capsys):
    """부서에 '전체'라고 적은 것은 선생님이 정하실 물음이다. '모두 추천대로'에 들고, 부서가 답할 물음은 들지 않는다."""
    t = filled(school)
    t['정할것'] = [{'물음': '새 부서를 세울까요?', '추천': '세운다', '부서': '전체', '답': ''}, {'물음': '몇 명인가요?', '추천': '20명', '부서': '숲부', '답': ''}]
    src = dump(tmp_path/'표.json', t)
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    rows_ = list(load_workbook(tmp_path/'표.xlsx')['1 정할 것'].iter_rows(min_row=2, values_only=True))
    assert [r[1] for r in rows_] == ['선생님(모든 부서에 알림)', '숲부']
    sheet.main([str(src), '--ok', '정할것'])
    assert [q['답'] for q in json.loads(src.read_text(encoding='utf-8'))['정할것']] == ['추천대로', '']


def test_names_of_things_in_a_duty_table_are_not_duties(tmp_path):
    """'학교 급식 | 영양 | 학교급식 운영, …'의 첫 칸은 일의 이름표다. 사무를 돕는 분들의 일은 한 줄로 묶는다."""
    import duties
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['부서', '구분', '담당', '할 일'], ['하늘부', '기획', '부장', '별빛 관찰, 구름 기록'], ['하늘부', '학교 급식', '영양', '식단 작성, 조리실 위생 점검'],
                                                       ['교무실무사', '', '', '상장 인쇄, 문서철 관리'], ['전산실무사', '', '', '컴퓨터실 청소']])]])
    t = {'부서': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/0-0/0'}, {'번호': '2', '이름': '급식 영양', '부서': '영양부', '범위': '0/0-0/0'}]}
    none, other, _ = duties.compare(Book(src), t, '0/1')
    assert not any('학교 급식' in s for v in (*none.values(), *other.values()) for s in v)
    lines_ = duties.rows(Book(src), t, '0/1')
    assert sum('실무사' in s for s in lines_) == 1 and '사무와 수업을 돕는 분들의 일인데 사업을 찾지 못한 것 2개' in ' '.join(lines_)


def test_renamed_tasks_become_fixes_and_moved_ones_are_shown(tmp_path, monkeypatch, capsys):
    """번호가 그대로인 과제의 바뀐 이름은 '모두 바꾸기'로 적고, 번호가 옮겨 간 것은 보여 주기만 한다."""
    group = [table([[p('1-1')+p(code), p('함께 자라는 학교')+p(name), '하늘부']], 3) for code, name in (('1-1-1', '다문화교육 및 다문화학생 지원'), ('1-1-2', '디지털 시민성 교육 강화'))]
    title = [table([[f'1-1-{n}-1', name, '담당']], 1) for n, name in ((1, '별빛 관찰'), (2, '구름 기록'))]
    front = table([['1-1-1. 다문화교육 및 다문화학생 지원', '1-1-1-1. 별빛 관찰'], ['1-1-3. 친환경 급식 추진', '1-1-3-1. 텃밭']])
    src = write(tmp_path/'글.hwpx', [[first('앞'), front, box('하늘부'), group[0], title[0], p('다문화교육 및 다문화학생 지원 사업을 작년에 했다.'), group[1], title[1], p('적는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/8'}], '정할것': [], '고침': [], '사업': [
        {'번호': '1-1-1-1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/4-0/5', '제목묶음': '0/3', '판정': '그대로', '과제': []}, {'번호': '1-1-2-1', '이름': '구름 기록', '부서': '하늘부', '범위': '0/7-0/8', '제목묶음': '0/6', '판정': '그대로', '과제': []}]}
    tasks = {'1-1': '함께 자라는 학교를 만들겠습니다', '1-1-1': '다문화교육 및 이주배경학생 맞춤형 지원', '1-1-2': '새로 생긴 다른 과제', '1-1-3': '기후위기 시대 친환경 급식 추진', '1-1-4': '디지털 시민성 교육 확대'}
    pages = ['\n'.join(v.replace(' ', '') for v in tasks.values()), *(v.replace(' ', '') for v in tasks.values())]
    monkeypatch.setattr(sheet, 'read_pdf', lambda _: (pages, tasks))
    sheet.main([str(dump(tmp_path/'표.json', t)), '--names', str(src), '주요업무.pdf', '--add', str(tmp_path/'판정'/'과제 이름.json')])
    rows_, out = json.loads((tmp_path/'판정'/'과제 이름.json').read_text(encoding='utf-8'))['고침'], capsys.readouterr().out
    assert [(r['지금'], r['바꿀'], r['위치']) for r in rows_] == [('다문화교육 및 다문화학생 지원', tasks['1-1-1'], '0/3#0:0,1,0/1#0:0,0'), ('친환경 급식 추진', tasks['1-1-3'], '0/1#0:1,0')]
    assert '1-1-2 디지털 시민성 교육 강화' in out and '비슷한 새 이름: 1-1-4 디지털 시민성 교육 확대' in out and '함께 자라는' not in out
    done, _ = run(src, tmp_path, {**t, '고침': rows_})
    whole = '\n'.join(text(q) for q in done.tops(0))
    assert '1-1-1. 다문화교육 및 이주배경학생 맞춤형 지원' in whole and '다문화학생 지원 사업을 작년에 했다' in whole


def test_required_hours_written_two_ways_are_told(tmp_path):
    """시수표에는 '연 4시간 이상', 다른 표에는 '연간 8시간 이상'이면 배정한 시간이 8시간이라도 알린다. 신고의무자 교육은 학생 교육이 아니다."""
    rows_ = [['주제', '근거', '1', '2', '3', '4']]+[[w, f'연 {n}시간 이상', *['8']*4] for w, n in (('아동학대예방교육', 4), ('생활안전', 12), ('교통안전', 11), ('재난안전', 6), ('직업안전', 2), ('응급처치', 2))]
    body = [first('앞'), table(rows_), table([['아동학대예방교육', '학생: 연간 8시간 이상'], ['생활안전', '연 12시간 이상']]), p('아동학대 신고의무자 교육을 연 1시간 이상 한다.')]
    out = proof.hours(Book(write(tmp_path/'글.hwpx', [body])))
    assert [(w, len(v)) for w, _, v in out] == [('아동학대', 1)] and '8시간' in out[0][2][0]


# ── 부서 엑셀이 한글 파일과 같은 말을 쓰나 ──
def renumbered(tmp_path):
    """앞장에 특색사업 둘이 이어져 있고, 하늘부 사업의 제목 번호를 고치는 계획서"""
    def title(code, name):
        return table([[code, name, '담당']], 1)

    body = [first('앞'), p(''), title('2-1-8-1', '책 읽는 저녁'), p('읽는다.'), title('2-1-8-2', '도서관 가꾸기'), p('가꾼다.'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), box('숲부'), title('1-1-1-2', '숲길 걷기'), p('걷는다.'), p('부록')]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/6-0/8'}, {'이름': '숲부', '범위': '0/9-0/11'}], '정할것': [], '사업': [
            {'번호': '1-1-1-1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/7-0/8', '판정': '고치기', '이유': '번호', '과제': []}, {'번호': '1-1-1-2', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/10-0/11', '판정': '그대로', '이유': '', '과제': []}],
         '고침': [{'작업': '바꾸기', '사업': '1-1-1-1', '위치': '0/7#0:0,0', '지금': '1-1-1-1', '바꿀': '1-1-1-3', '왜': '앞쪽 표와 다르다', '갈래': '오류', '쪽': ''},
                 {'작업': '베끼기', '사업': '', '위치': '0/1-0/5', '뒤에': '0/11', '왜': '앞장에만 있다', '갈래': '학교', '쪽': ''}]}
    return src, t


def test_two_programs_copied_together_are_counted_as_two(tmp_path, plan_pdf, capsys):
    src, t = renumbered(tmp_path)
    _, record = run(src, tmp_path, t)
    assert [(x['번호'], x['범위']) for x in record['사업'] if x.get('들여옴')] == [('2-1-8-1', '0/13-0/14'), ('2-1-8-2', '0/15-0/16')]
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    rows_ = list(load_workbook(tmp_path/'부서'/'숲부'/'바뀐 내용.xlsx')['우리 부서 사업'].iter_rows(min_row=2, values_only=True))
    assert [(r[0], r[2]) for r in rows_] == [('1-1-1-2', '그대로'), ('2-1-8-1', '앞장의 글을 베껴 새로 넣음'), ('2-1-8-2', '앞장의 글을 베껴 새로 넣음')]
    assert '도서관 가꾸기' in (tmp_path/'부서'/'숲부'/'안내.txt').read_text(encoding='utf-8-sig')
    sheet.main([str(dump(tmp_path/'표.json', t)), str(src), str(plan_pdf), str(tmp_path/'표.xlsx')])
    counts = {r[0]: r[1:6] for r in load_workbook(tmp_path/'표.xlsx')['0 부서별로 한눈에'].iter_rows(min_row=2, values_only=True)}
    assert counts['숲부'] == (1, 0, 0, 2, 3) and counts['합계'] == (2, 0, 0, 2, 4)


def test_department_workbook_shows_the_number_in_the_file(tmp_path):
    src, t = renumbered(tmp_path)
    _, record = run(src, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    wb = load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx')
    assert wb['우리 부서 사업']['A2'].value == '1-1-1-3(전에는 1-1-1-1)' and wb['바뀐 문장']['A2'].value == '1-1-1-3 별빛 관찰(전에는 1-1-1-1)'
    assert '새번호' not in next(x for x in record['사업'] if x['번호'] == '1-1-1-2')


# ── 채점자가 짚은 것을 도구가 먼저 알린다 ──
def test_rows_put_in_the_wrong_place_are_told(tmp_path):
    """차례로 적힌 표에 행을 엉뚱한 자리에 넣으면 알린다. 원래 차례가 없던 표는 두고, 제자리에 넣은 것도 알리지 않는다."""
    import review
    sorted_ = [['번호', '사업'], *([f'1-1-{n}', f'사업 {n}'] for n in (1, 2, 4, 5))]
    mixed = [['번호', '사업'], *([f'1-1-{n}', f'사업 {n}'] for n in (4, 1, 5, 2))]
    src = write(tmp_path/'글.hwpx', [[first('앞'), table(sorted_), table(mixed), p('끝')]])
    for at, told in (('0/1#0:4', True), ('0/1#0:2', False), ('0/2#0:1', False)):
        book = Book(src)
        before, origin = review.code_order(book), {q: (0, i) for i, q in enumerate(book.tops(0))}
        apply.apply(book, {'부서': [], '사업': [], '고침': [{'작업': '행 넣기', '위치': at, '바꿀': '1-1-3 | 새 사업', '왜': '넣는다'}]}, True)
        out = review.out_of_order(before, review.code_order(book), origin)
        assert bool(out) == told and (not told or '1-1-5 다음에 1-1-3' in out[0])


@pytest.mark.parametrize('line, told', [
    ('학교폭력 예방교육을 11차시 이상 한다.(사이버폭력 2~3차시, 사회정서교육 17차시 포함)', True),
    ('학교폭력 예방교육을 20차시 이상 한다.(사이버폭력 2~3차시, 사회정서교육 17차시 포함)', False),
    ('안전교육을 11시간 한다.(교통안전 17차시 포함)', False)])
def test_a_part_larger_than_the_whole_is_told(line, told):
    import review
    assert bool(review.contained([(1, {'앞뒤': ['', line]})])) == told


def test_programs_changed_only_by_choice_are_listed():
    t = {'사업': [{'번호': str(n), '이름': f'사업 {n}', '부서': '하늘부', '범위': f'0/{n}-0/{n}'} for n in range(9)],
         '고침': [{'작업': '넣기', '사업': str(n), '위치': f'0/{n}', '바꿀': '나', '갈래': '새 과제', '중요': '꼭' if n == 8 else '권장'} for n in range(3, 9)]}
    out = sheet.too_much(t)
    assert len(out) == 1 and '사업 5개' in out[0] and '3(고침 1 새 과제)' in out[0] and '8(' not in out[0]
    t['고침'] = [t['고침'][-1], {**t['고침'][0], '갈래': '학교', '왜': '협의록: 두 번 하기로 함'}]
    assert not sheet.too_much(t)


def test_an_old_name_left_elsewhere_is_told_once(tmp_path, plan_pdf, capsys):
    group = table([['1-1', '예체능 교육활동 강화', '하늘부']], 3)
    src = write(tmp_path/'글.hwpx', [[first('앞'), group, box('하늘부'), group, table([['1', '별빛 관찰', '담당']], 1), p('본다.'), group, table([['2', '구름 기록', '담당']], 1), p('적는다.')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/8'}], '정할것': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/4-0/5', '제목묶음': '0/3', '판정': '그대로', '이유': '', '과제': []},
            {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/7-0/8', '제목묶음': '0/6', '판정': '그대로', '이유': '', '과제': []}],
         '고침': [{'작업': '바꾸기', '사업': '', '위치': f'{at}#0:0,1', '지금': '예체능 교육활동 강화', '바꿀': '다양한 공교육', '왜': '다른 부서와 다르다', '갈래': '오류', '쪽': ''} for at in ('0/3', '0/6')]}
    sheet.main([str(dump(tmp_path/'표.json', t)), str(src), str(plan_pdf)])
    lines_ = [s for s in capsys.readouterr().out.split('\n') if '똑같은 글이' in s]
    assert len(lines_) == 1 and '[0/1#0:0,1]' in lines_[0]


def test_names_in_a_sample_form_are_hidden(tmp_path):
    from hwpx import masked, people
    names = people(Book(write(tmp_path/'글.hwpx', [[first('앞'), p('신청자: 김하늘(5-2), 이바다 (3학년 1반), 학년부(3-1), 도서관(1-2), 사회과(5-1)'), table([['신청자', '박구름(6-1)'], ['장학생', '문바람(6학년 2명)']])]])))
    assert names == {'김하늘', '이바다', '박구름'} and masked('김하늘(5-2)', names) == '○○○(5-2)'


def test_dates_left_for_later_must_be_asked(tmp_path, capsys):
    src, t = renumbered(tmp_path)
    run(src, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서'), '--dates-later'])
    assert '새 학사일정을 받으면' in capsys.readouterr().out
    run(src, tmp_path, {**t, '정할것': [{'물음': '새 학사일정을 언제 주시나요?', '추천': '1월에 받는다', '부서': '', '답': ''}]}, '둘.hwpx')
    capsys.readouterr()
    split.main([str(tmp_path/'둘.hwpx'), str(tmp_path/'부서2'), '--dates-later'])
    assert '새 학사일정을 받으면' not in capsys.readouterr().out


def test_typo_fixes_come_last_in_the_workbook(school, plan_pdf, tmp_path):
    t = filled(school)
    t['고침'] = [{**STAR, '갈래': '오류', '중요': '권장'}, {**WALK, '갈래': '학교', '중요': '권장'}, {**GOOD, '중요': '꼭'}]
    sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    assert [r[0] for r in load_workbook(tmp_path/'표.xlsx')['3 고칠 문장'].iter_rows(min_row=2, values_only=True)] == [3, 2, 1]


# ── 한 번에 다시 만들기 ──
@pytest.fixture
def rebuild(monkeypatch, school, plan_pdf, tmp_path):
    """again.py를 부르는 함수와, 거기서 한글로 한 일의 목록. 한글 대신 파일만 베낀다. left에 무엇이든 있으면 fit이 고칠 것이 남았다고 하고, 오류를 넣으면 그 오류로 멈춘다."""
    import again
    import shutil
    done, left = [], []

    def fake(argv):
        done.append(argv[0])
        if left and isinstance(left[0], Exception):
            raise left.pop()
        if argv[0] == 'fit':
            for ext in ('.hwpx', '.기록.json'):
                shutil.copyfile(Path(argv[1]).with_suffix(ext), Path(argv[2]).with_suffix(ext))
            return bool(left)

    monkeypatch.setattr(again.hwp, 'main', fake)
    (tmp_path/'일').mkdir()
    dump(tmp_path/'일'/'사업표.json', filled(school))
    (tmp_path/'일'/'판정').mkdir()
    dump(tmp_path/'일'/'판정'/'01.json', {'고침': [GOOD]})
    return lambda *more, to='v04': again.main([str(tmp_path/'일'/'사업표.json'), str(school), str(plan_pdf), '--to', str(tmp_path/'일'/to), *more]), done, left


def test_everything_is_rebuilt_with_one_command(rebuild, tmp_path, capsys):
    go, done, _ = rebuild
    go('--ok', '전부', '--image')
    made = {f.name for f in (tmp_path/'일').iterdir()}
    assert done == ['fit', 'check', 'image'] and {'v04_사업표.xlsx', 'v04_반영.hwpx', 'v04_칸맞춤.hwpx', 'v04_부서파일'} <= made
    assert GOOD['바꿀'] in '\n'.join(text(q) for q in Book(tmp_path/'일'/'v04_칸맞춤.hwpx').tops(0))
    assert (tmp_path/'일'/'v04_부서파일'/'하늘부'/'안내.txt').is_file() and load_workbook(tmp_path/'일'/'v04_사업표.xlsx')['3 고칠 문장']['M2'].value == '승인'
    with pytest.raises(Problem, match='이미 있습니다'):
        go()


def test_rebuilding_goes_on_from_where_it_stopped(rebuild, tmp_path):
    """넘친 사업을 그대로 두기로 했으면 --go로, 한글이 뜨지 않아 멈췄으면 같은 명령으로 이어 간다. 그 사이에 판정을 고쳤으면 새로 해야 한다."""
    go, done, left = rebuild
    left.append(1)
    with pytest.raises(Problem, match='--go'):
        go('--ok', '전부')
    assert done == ['fit'] and not (tmp_path/'일'/'v04_부서파일').exists()
    with pytest.raises(Problem, match='까지 만들고 멈춘 것'):
        go()
    go('--go')
    assert done == ['fit', 'check'] and (tmp_path/'일'/'v04_부서파일').is_dir()
    left[:] = [Problem('한글 작업이 실패했습니다')]
    with pytest.raises(Problem, match='한글 작업이'):
        go(to='v05')
    go('--go', to='v05')
    assert done[2:] == ['fit', 'fit', 'check'] and (tmp_path/'일'/'v05_부서파일').is_dir()
    left[:] = [Problem('한글 작업이 실패했습니다')]
    with pytest.raises(Problem, match='한글 작업이'):
        go(to='v06')
    time.sleep(.05)
    dump(tmp_path/'일'/'판정'/'01.json', {'고침': [{**GOOD, '바꿀': '연 4회 운영한다.'}]})
    with pytest.raises(Problem, match='바뀌었습니다'):
        go(to='v06')


def test_what_she_never_saw_is_not_approved_while_rebuilding(rebuild, tmp_path, capsys):
    """'전부 승인'은 이번에 새로 생겼거나 글이 바뀐 고침과 물음에 미치지 않는다. 번호로 적으면 된다. 제외하신 것도 뒤집지 않는다."""
    go, done, _ = rebuild
    part, src = tmp_path/'일'/'판정'/'01.json', tmp_path/'일'/'사업표.json'
    dump(part, {'고침': [GOOD, WALK]})
    with pytest.raises(Problem, match='선생님께 보이고'):
        go(to='v03')
    sheet.main([str(src), '--ok', '전부', '--no', '고침2'])
    dump(part, {'고침': [GOOD, {**WALK, '바꿀': '주마다 두 번'}, {**STAR, '바꿀': '별을 두 번 본다.'}], '정할것': [{'물음': '언제 할까요?', '추천': '4월', '부서': '', '답': ''}]})
    capsys.readouterr()
    with pytest.raises(Problem, match='선생님께 보이고'):
        go('--ok', '전부,정할것', to='v04')
    t = json.loads(src.read_text(encoding='utf-8'))
    assert [r.get('확인') or '' for r in t['고침']] == ['승인', '', ''] and t['정할것'][0]['답'] == '' and not done
    assert '확인이 비어 있어 빠질 것 2건' in capsys.readouterr().out
    with pytest.raises(Problem, match='없는 번호|1부터'):
        go('--ok', '전부', '--no', '고침99', to='v05')
    assert [r.get('확인') or '' for r in json.loads(src.read_text(encoding='utf-8'))['고침']] == ['승인', '', '']
    go('--ok', f"고침{t['고침'][1]['순번']},고침{t['고침'][2]['순번']}", to='v06')
    assert done == ['fit', 'check'] and '두 번' in '\n'.join(text(q) for q in Book(tmp_path/'일'/'v06_칸맞춤.hwpx').tops(0))


def test_rebuilding_stops_before_a_joined_program_is_lost(rebuild, school, tmp_path, capsys):
    """합치기에서 살릴 글을 넣는 고침만 빠지면 그 사업의 글이 문서에서 사라진다."""
    go, done, _ = rebuild
    t = joining(school)
    t['고침'][1]['지금'] = ''
    asks = [{'물음': '구름 기록을 합칠까요?', '추천': '합친다', '부서': '', '답': ''}]
    dump(tmp_path/'일'/'사업표.json', {**t, '고침': []})
    dump(tmp_path/'일'/'판정'/'01.json', {'고침': t['고침'], '정할것': asks})
    with pytest.raises(Problem, match='선생님께 보이고'):
        go('--ok', '전부', '--no', '고침1')
    assert not done and '사라집니다' in capsys.readouterr().out


def test_rebuilding_needs_something_to_merge(rebuild, tmp_path):
    go, done, _ = rebuild
    (tmp_path/'일'/'판정'/'01.json').unlink()
    with pytest.raises(Problem, match='합칠 판정 파일이 없습니다'):
        go()
    assert not done


def test_fitting_says_whether_anything_is_left(paper, tmp_path, capsys):
    """fit이 돌려주는 값을 보고 부서 파일까지 갈지 정한다. 빈 줄로 당겨지면 남은 것이 없다."""
    for n, (body, left) in enumerate(((TURNED, False), ([TITLE, *rows(9)], True))):
        plan = tmp_path/f'계획서{n}.hwpx'
        lay(write(tmp_path/f'처음{n}.hwpx', [[first('가상 교육계획'), box('하늘부'), *body, turned(p('부록', 2))]]), plan)
        t = {'부서': [{'이름': '하늘부', '범위': f'0/1-0/{len(body)+1}'}], '사업': [{'번호': '1', '이름': '가상 사업', '부서': '하늘부', '범위': f'0/2-0/{len(body)+1}'}], '고침': [added('0/4', 1 if left is False else 2)]}
        run(plan, tmp_path, t, f'결과{n}.hwpx')
        assert bool(hwp.main(['fit', str(tmp_path/f'결과{n}.hwpx'), str(tmp_path/f'맞춤{n}.hwpx'), '--before', str(plan)])) == left, capsys.readouterr().out


@pytest.mark.parametrize('head, spans_', [(['정책 방향', '담당'], ['2', '1']), (['방향', '과제', '담당'], ['1', '1', '1'])])
def test_a_merged_header_row_is_copied_as_it_is(tmp_path, head, spans_):
    """부서 표지의 사업 목록은 머리줄의 칸이 옆으로 합쳐진 것이 많다. 보이는 칸 수대로 적으면 합친 모양을 따르고, 칸 수대로 다 적으면 풀어서 만든다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['방향', '', '담당'], ['1-1', '별빛', '하늘부'], ['1-2', '구름', '숲부']]), p('끝')]]))
    tr = outer_tables(book.tops(0)[1])[0].find(P+'tr')
    a, b, _ = tr.findall(P+'tc')
    a.find(P+'cellSpan').set('colSpan', '2')
    a.find(P+'cellSz').set('width', '18000')
    tr.remove(b)
    tbl_ = outer_tables(book.tops(0)[1])[0]
    colors = apply.Editor(book, {'부서': [], '사업': [], '고침': []}, '#FF0000').colors
    apply.refill(tbl_, [head, ['2-1', '바람', '숲부'], ['2-2', '물결', '하늘부'], ['2-3', '바위', '하늘부']], colors)
    made = tbl_.findall(P+'tr')
    assert [tc.find(P+'cellSpan').get('colSpan') for tc in made[0].findall(P+'tc')] == spans_ and [cell_text(tc) for tc in made[0].findall(P+'tc')] == head
    assert [[tc.find(P+'cellAddr').get(k) for k in ('rowAddr', 'colAddr')] for tc in made[0].findall(P+'tc')] == [['0', '0'], ['0', '2']] if len(head) == 2 else True
    assert all(len(row.findall(P+'tc')) == 3 for row in made[1:]) and tbl_.get('rowCnt') == '4'
    with pytest.raises(Problem, match='보이는 칸 수대로 2개' if len(head) == 2 else '표의 칸은'):
        apply.refill(outer_tables(Book(tmp_path/'글.hwpx').tops(0)[1])[0] if len(head) == 3 else tbl_, [['하나']], colors)


def test_a_merged_cell_is_as_tall_as_the_rows_it_covers(tmp_path):
    """아래로 합친 칸에는 높이가 한 줄 몫만 적혀 있기도 하다. 걸친 줄들을 더한 만큼은 보인다."""
    body = table([['긴 글이 든 합친 칸', '가'], [None, '나'], [None, '다']], spans={(0, 0): 3}, height=1300)
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), body]]))
    cell = next(book.tops(0)[1].iter(P+'tc'))
    cell.find(P+'cellSz').set('height', '1300')
    line = next(cell.iter(P+'lineseg'))
    for tall, told in ((3000, False), (4500, True)):
        line.set('vertsize', str(tall))
        book.save(tmp_path/f'{tall}.hwpx')
        assert bool(hwp.tight_cells(tmp_path/f'{tall}.hwpx')) == told


# ── 다섯 번째 검토: 과제 이름, 사라진 줄, 업무분장표 ──
def outdated(tmp_path, front, tasks, groups=(), names=('별빛 관찰',)):
    """앞쪽 표와 묶음 제목만 있는 계획서에서 old_tasks가 읽은 것 [(번호, 이름, 이름만 바뀌었나)]와 그대로인 과제의 수"""
    title = [q for n, name in enumerate(names) for q in (table([[p('1-1')+p(groups[n][0]), p('함께 자라는 학교')+p(groups[n][1]), '하늘부']], 3), table([[f'9-{n}', name, '담당']], 1), p('본다.'))] if groups else []
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table(front), box('하늘부'), *title]]))
    t = {'사업': [{'번호': f'9-{n}', '이름': name, '부서': '하늘부', '범위': f'0/{4+3*n}-0/{5+3*n}' if groups else '', **({'제목묶음': f'0/{3+3*n}'} if groups else {})} for n, name in enumerate(names)]}
    rows_, kept = sheet.old_tasks(t, book, ['\n'.join(v.replace(' ', '') for v in tasks.values())], tasks)
    return [(r['번호'], r['이름'], r['같은과제']) for r in rows_], kept


def test_tasks_that_only_moved_down_one_number_are_not_renamed(tmp_path):
    """새 과제 하나가 맨 앞에 생겨 번호가 밀린 해. 끝말이 비슷한 이웃 과제와 짝짓지 않는다."""
    old = ['독서교육 활성화', '토론교육 활성화', '학교체육 활성화']
    front = [[f'1-1-{n}. {s}', '사업'] for n, s in enumerate(old, 1)]
    tasks = {f'1-1-{n}': s for n, s in enumerate(['인공지능교육 활성화', *old], 1)}
    rows_, kept = outdated(tmp_path, front, tasks)
    assert [r[2] for r in rows_] == [False]*3 and kept == 0


def test_a_year_with_one_new_task_is_not_a_new_system(tmp_path):
    front = [[f'1-1-{n}. {s}', '사업'] for n, s in enumerate(['독서교육 활성화', '토론교육 활성화', '학부모 상담주간 운영'], 1)]
    rows_, kept = outdated(tmp_path, front, {'1-1-1': '독서교육 활성화', '1-1-2': '토론교육 활성화', '1-1-3': '새로 생긴 과제'})
    assert rows_ == [('1-1-3', '학부모 상담주간 운영', False)] and kept == 2


@pytest.mark.parametrize('cell', ['1-1-1. 인공지능(AI) 교육 활성화', '1-1-1. 인공지능(AI) 교육 활성화(하늘부)', '1-1-1. 인공지능(AI) 교육 활성화 ★', '1-1-1. 인공지능(AI) 교육 활성화 ······ 12', '1-1-1. 인공지능(AI) 교육 활성화 하늘부',
                                  p('1-1-1. 인공지능(AI) 교육')+p('활성화')])
def test_a_task_name_that_did_not_change_is_left_alone(tmp_path, cell):
    """이름 뒤에 부서나 쪽 번호를 덧붙였거나 좁은 칸에서 두 줄로 나눠 적은 것은 바뀐 이름이 아니다."""
    assert outdated(tmp_path, [[cell, '사업']], {'1-1-1': '인공지능(AI) 교육 활성화'}) == ([], 1)


def test_task_names_that_start_with_a_year_are_read_whole(tmp_path):
    front, groups = [['1-1-3. 2022 개정 교육과정 안착 지원', '사업']], [('1-1-3', '2022 개정 교육과정 안착 지원')]
    assert outdated(tmp_path, front, {'1-1': '함께 자라는 학교', '1-1-3': '2022 개정 교육과정 안착 지원'}, groups)[0] == []
    assert outdated(tmp_path, front, {'1-1': '함께 자라는 학교', '1-1-3': '2022 개정 교육과정 현장 안착 지원'}, groups)[0] == [('1-1-3', '2022 개정 교육과정 안착 지원', True)]


def test_our_own_programs_are_not_taken_for_tasks(tmp_path):
    """사업 번호가 세 마디인 계획서의 '1-1-1. 독서교육 활성화'는 우리 사업이다."""
    assert outdated(tmp_path, [['1-1-1. 독서교육 활성화', '하늘부']], {'1-1-1': '토론교육 활성화'}, names=('독서교육 활성화',)) == ([], 0)


def test_lines_that_differ_in_a_number_are_different_lines(tmp_path, plan_pdf, capsys):
    """'3학년 …'을 지웠는데 '4학년 …'이 남아 있거나, '1-2학년 …' 줄이 다른 곳에 있다고 남은 글로 보지 않는다."""
    gone = ['1-2학년은 봄에 텃밭을 가꾸고 관찰 기록장을 쓴다.', '3학년 생존수영을 10차시 운영하고 안전 요원을 둔다.']
    kept = ['1-2학년은 도서관에서 책을 빌린다.', '4학년 생존수영을 10차시 운영하고 안전 요원을 둔다.']
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), *map(p, gone+kept), p('끝')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/7'}], '정할것': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/7', '판정': '고치기', '이유': '협의록', '과제': []}],
         '고침': [{'작업': '지우기', '사업': '1', '위치': f'0/{n}', '지금': '', '바꿀': '', '왜': '협의록', '갈래': '학교', '쪽': ''} for n in (3, 4)]}
    sheet.main([str(dump(tmp_path/'표.json', t)), str(src), str(plan_pdf)])
    out = capsys.readouterr().out
    assert '지우면 문서에서 아주 사라지는 글이 있는 고침 2건' in out and all(f'고침 {n}: "' in out for n in (1, 2))


def test_a_line_dropped_from_a_cell_is_told(tmp_path, plan_pdf, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), table([['활동', p('별자리 찾기')+p('숲길 이름표 달기')+p('기록장 쓰기')]]), p('끝')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/3'}], '정할것': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '판정': '고치기', '이유': '협의록', '과제': []}],
         '고침': [{'작업': '칸', '사업': '1', '위치': '0/3#0:0,1', '지금': '', '바꿀': '별자리 찾기\n기록장 두 번 쓰기', '왜': '협의록', '갈래': '학교', '쪽': ''}]}
    sheet.main([str(dump(tmp_path/'표.json', t)), str(src), str(plan_pdf)])
    assert '숲길 이름표 달기' in next(s for s in capsys.readouterr().out.split('\n') if '빠지는 것이 있습니다' in s)


@pytest.mark.parametrize('rows_, want', [
    ([['부서', '담당 업무', '담당자', '비고'], ['하늘부', '신입생 예비소집', '김하늘', '1월에 안내장을 먼저 보내고 접수한다'], ['하늘부', '학생 기기 관리', '이바다', '고장 난 기기는 업체에 바로 맡긴다']], ['신입생 예비소집', '학생 기기 관리']),
    ([['부서', '업무', '담당자', '업무', '담당자'], ['하늘부', '도서관 운영', '김하늘', '학생 자치회 조직과 임원 선거 관리', '이바다']], ['도서관 운영', '학생 자치회 조직과 임원 선거 관리'])])
def test_short_duties_are_kept_beside_longer_notes(tmp_path, rows_, want):
    import duties
    src = write(tmp_path/'글.hwpx', [[first('앞'), table(rows_)]])
    t = {'부서': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/0-0/0'}]}
    assert [s for s in duties.compare(Book(src), t, '0/1')[0].get('하늘부', []) if s in want] == want


@pytest.mark.parametrize('beside, dept', [('보건/영양부', '보건/영양부'), ('교육연구부/학년부', '교육연구부'), ('교육연구부, 학년부', '교육연구부')])
def test_a_slash_inside_one_department_name(tmp_path, beside, dept):
    import outline
    src = write(tmp_path/'글.hwpx', [[first('앞'), p(f'별빛 관찰 {beside}(김하늘)', 3), p('본다.')]])
    outline.main([str(src), '--range', '0/1-0/2', '--map', '사업=0/1', '--out', str(tmp_path/'표.json')])
    assert json.loads((tmp_path/'표.json').read_text(encoding='utf-8'))['사업'][0]['부서'] == dept


def test_moving_to_the_second_department_in_the_title(tmp_path):
    """제목에 부서 둘이 적힌 사업을 둘째 부서로 옮기면 앞의 이름만 빠진다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('학교자율시간 교육연구부, 학년부(김하늘)', 3), p('운영한다.'), p('숲길 걷기 학년부(이바다)', 3), p('걷는다.')]])
    t = {'부서': [], '고침': [], '사업': [{'번호': '', '이름': '학교자율시간', '부서': '교육연구부', '새부서': '학년부', '범위': '0/1-0/2'}, {'번호': '', '이름': '숲길 걷기', '부서': '학년부', '범위': '0/3-0/4'}]}
    out, _ = run(src, tmp_path, t)
    assert text(out.tops(0)[1]) == '학교자율시간 학년부(김하늘)'


# ── 다섯 번째 검토: 내어쓰기, 이름, 베껴 온 사업 ──
def test_names_only_in_removed_text_are_hidden_too(tmp_path):
    """지우거나 바꾼 글에만 있던 담당 이름도 부서 엑셀에서 가린다. 반영한 문서에는 그 이름이 남아 있지 않다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), table([['1', '별빛 관찰', '김하늘']], 1), p('본다.'), table([['2', '구름 기록', '이바다']], 1), p('적는다.'), p('부록')]])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/5'}], '정할것': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '판정': '없애기 검토', '이유': '', '과제': []},
            {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/4-0/5', '판정': '고치기', '이유': '', '과제': []}],
         '고침': [{'작업': '지우기', '사업': '1', '위치': '0/2-0/3', '지금': '', '바꿀': '', '왜': '협의록'}, {'작업': '바꾸기', '사업': '2', '위치': '0/4#0:0,2', '지금': '이바다', '바꿀': '하늘부장', '왜': '담당이 바뀌었다'}]}
    run(src, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    whole = str([row for ws in load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx') for row in ws.iter_rows(values_only=True)])
    assert '김하늘' not in whole and '이바다' not in whole and '별빛 관찰 | ○○○' in whole


def test_a_cut_text_says_how_long_it_was(tmp_path):
    long = [p(f'{n}번째 줄에는 학생이 스스로 관찰한 것을 적고 다음 활동을 준비한다고 쓴다.') for n in range(60)]
    src = write(tmp_path/'글.hwpx', [[first('앞'), *long, p('끝')]])
    t = {'부서': [], '정할것': [], '사업': [], '고침': [{'작업': '지우기', '위치': '0/1-0/60', '지금': '', '바꿀': '', '왜': '협의록'}]}
    sheet.before_change(t, Book(src))
    _, record = run(src, tmp_path, t)
    assert re.search(r' …\(모두 [\d,]+자\)$', record['고침'][0]['지금'])


def test_a_bullet_with_a_first_line_indent_stays_in_place(tmp_path):
    """첫 줄을 들여 쓰던 글머리 줄이 두 줄이 되면, 들여 쓰던 만큼 왼쪽 여백으로 옮겨 글머리를 제자리에 둔다."""
    from lines import Ruler, hang
    from hwpx import drop_lines
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('- 구름을 적는다.')]]))
    indented(book, (1500, 300))
    line = book.tops(0)[1]
    next(line.iter(P+'lineseg')).set('horzsize', '42000')
    ruler = Ruler(book)
    next(line.iter(P+'t')).text = '- '+'구름을 적고 함께 이야기한다. '*6
    drop_lines(line)
    hang(book, ruler)
    shape = book.head.find('.//'+H+'paraProperties')[int(line.get('paraPrIDRef'))]
    left, deep = ([int(x.get('value')) for x in shape.iter() if x.tag.endswith(name)] for name in ('}left', '}intent'))
    assert left == [1800, 3600] and deep[0] < 0 and deep[1] == 2*deep[0]
    assert line.get('paraPrIDRef') in ruler.wide          # 새 모양의 글도 본뜬 모양의 너비로 어림한다


def test_small_heading_boxes_inside_a_copied_program_are_not_programs(tmp_path):
    """제목이 '1 | 책 읽는 저녁'이고 안에 '1. 목적' 같은 작은 상자가 있는 특색사업은 하나로 센다."""
    body = [first('앞'), table([['1', '책 읽는 저녁', '담당']], 1), table([['1. 목적']]), p('읽는다.'), table([['2. 방침']]), p('나눈다.'), box('하늘부'), table([['3', '별빛 관찰', '담당']], 1), p('본다.'), p('부록')]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/6-0/8'}], '정할것': [], '사업': [{'번호': '3', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/7-0/8'}], '고침': [{'작업': '베끼기', '위치': '0/1-0/5', '뒤에': '0/8', '왜': '앞장에만 있다'}]}
    _, record = run(src, tmp_path, t)
    assert [(x['번호'], x['이름']) for x in record['사업'] if x.get('들여옴')] == [('1', '책 읽는 저녁')]


# ── 다섯 번째 검토: 쪽 맞추기 ──
def test_a_new_department_cover_is_not_an_empty_page(paper, tmp_path, capsys):
    """일부러 세운 새 부서의 짧은 표지는 '거의 빈 쪽'이 아니다. 앞 사업의 쪽이라고도 하지 않는다."""
    body = [first('가상 교육계획'), box('하늘부'), TITLE, *rows(4), turned(p('부록', 2))]
    plan = tmp_path/'계획서.hwpx'
    lay(write(tmp_path/'처음.hwpx', [body]), plan)
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/6'}, {'이름': '돌봄부', '표지': [['0/1', '돌봄부'], ['0/3', '저녁 돌봄을 맡는다.']], '뒤에': '하늘부'}],
         '사업': [{'번호': '1', '이름': '가상 사업', '부서': '하늘부', '범위': '0/2-0/6'}, {'번호': '2', '이름': '저녁 돌봄', '부서': '돌봄부', '범위': ''}],
         '고침': [{'작업': '새 사업', '사업': '2', '위치': '돌봄부', '본문': [['0/2', '2 | 저녁 돌봄 | 담당'], *[['0/3', '저녁에 함께 책을 읽고 놀이를 한다.']]*4], '왜': '협의록'}]}
    run(plan, tmp_path, t)
    left = hwp.main(['fit', str(tmp_path/'결과.hwpx'), str(tmp_path/'맞춤.hwpx'), '--before', str(plan)])
    out = capsys.readouterr().out
    assert not left and '거의 빈 쪽이 새로' not in out, out


def test_filler_lines_do_not_hide_what_was_added(paper, tmp_path, capsys):
    """빈 줄로 쪽을 채운 계획서에서 글을 넣어 넘친 사업. 반영할 때 채움 빈 줄이 빠지므로 글의 높이만 견주어야 늘어난 것을 안다."""
    body = [TITLE, *rows(5), *[p('')]*5, turned(table([['2', '구름 기록', '담당']], 1)), *rows(3)]
    said, pages, _ = fitted(tmp_path, capsys, body, {'1': '0/2-0/12', '2': '0/13-0/16'}, [added('0/4', 7)])
    assert '줄을 줄이면' in said and '넣은 글은 없는데' not in said, (said, pages)


def test_a_memo_page_keeps_its_own_page(paper, tmp_path, capsys):
    """사업 뒤에 빈 줄로 밀어 놓은 'MEMO' 쪽이 있으면, 글이 제 쪽에 다 들어가는 한 줄이라고 하지 않는다."""
    body = [TITLE, *rows(2), *[p('')]*7, p('MEMO'), turned(table([['2', '구름 기록', '담당']], 1)), *rows(3)]
    said, pages, _ = fitted(tmp_path, capsys, body, {'1': '0/2-0/11', '2': '0/13-0/16'}, [added('0/4', 6)])
    assert '줄이면' not in said and any(page == 'MEMO' for page in pages), (said, pages)


# ── 일곱 번째 시험에서 나온 불편 ──
def test_a_cover_whose_name_and_list_share_a_paragraph(tmp_path):
    """부서 표지의 이름 표와 사업 목록 표가 한 문단에 들어 있어도 제목으로 찾는다."""
    listed = p(raw=tbl([['05', '하늘부']], 2)+tbl([['과제명', '담당', '쪽'], ['별빛 관찰', '담당', '12'], ['구름 기록', '담당', '14']]))
    found = outline.titles(Book(write(tmp_path/'글.hwpx', [[first('앞'), listed, p('본다.')]])))[0]
    assert [x[3] for x in found if x[1] == 1] == ['05 | 하늘부']


def test_some_rows_of_a_long_table_are_shown(tmp_path, capsys):
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['때', '일'], *[[f'{n}월', f'일 {n}'] for n in range(1, 7)]])]])
    for how in ('0/1#0:2-3', '0/1#0:2-0/1#0:3'):
        outline.main([str(src), '--show', how])
        out = capsys.readouterr().out
        assert '일 2' in out and '일 3' in out and '일 1' not in out and '일 4' not in out, (how, out)


def test_a_word_inside_another_word_is_not_the_same_work(tmp_path):
    """'윤독도서'는 독도교육이 아니고 '식생활지도'는 생활지도가 아니다."""
    import duties
    from hwpx import starts_word
    assert [starts_word(s, s.index(w)) for s, w in (('윤독도서 관리', '독도'), ('식생활지도', '생활지도'), ('학교생활지도', '생활지도'), ('독도교육 주간', '독도'), ('제3독도', '독도'))] == [False, False, True, True, True]
    assert duties.shared('생활지도', '바른 식생활지도 교육') == 0 and duties.shared('생활지도', '학교 생활 지도') == 4
    body = [first('앞'), table([['1', '별빛 관찰', '담당']], 1), p('10월에 독도교육 주간을 운영한다.'), table([['2', '숲길 걷기', '담당']], 1), p('윤독도서를 돌려 읽는다.'), table([['3', '바람 놀이', '담당']], 1), p('독도교육 연수를 연다.')]
    t = {'사업': [{'번호': str(n), '이름': name, '부서': dept, '범위': f'0/{2*n-1}-0/{2*n+1}'} for n, name, dept in ((1, '별빛 관찰', '하늘부'), (2, '숲길 걷기', '숲부'), (3, '바람 놀이', '바람부'))]}
    said = ' '.join(s for s, _ in outline.shared_names(Book(write(tmp_path/'글.hwpx', [body])), t))
    assert '독도' in said and '숲부' not in said


@pytest.mark.parametrize('line, names', [
    ('학교보안관 : 김하늘, 이바다', '김하늘 이바다'), ('- 당직: 박구름', '박구름'), ('위원장 : 김하늘, 부위원장 : 이바다', '김하늘 이바다'), ('동아리활동 지도교사 : 김하늘(오전), 이바다(오후).', '김하늘 이바다'),
    ('방과후코디, 학습준비실: 정겨울', '정겨울'), ('행정실: 김하늘, 이산', '김하늘'), ('장소: 장미홀', ''), ('4학년 : 서울숲', ''), ('평가 유형 : 서술형', ''), ('제출 서류 : 신고서', ''), ('예산 : 사업비', ''), ('게시물 : 현수막', ''),
    ('강사 : 한가람 선생님이 정한다.', '')])
def test_names_after_a_role_and_a_colon_are_hidden(tmp_path, line, names):
    """'직무 : 이름' 줄의 이름을 모두 찾고, 직무가 아닌 말 뒤의 세 글자 낱말은 이름으로 보지 않는다."""
    from hwpx import people
    assert people(Book(write(tmp_path/'글.hwpx', [[first('앞'), p(line)]]))) == set(names.split())


def test_addresses_do_not_go_out_to_departments(school, plan_pdf, tmp_path, capsys):
    """부서가 읽는 칸에 '3/236' 같은 문단 주소를 적으면 알린다. 날짜와 분수는 주소가 아니다."""
    t = filled(school)
    t['고침'] = [{**GOOD, '왜': '앞쪽 0/236의 표와 맞춘다'}, {**STAR, '왜': '2026/12/25 협의록, 3/4 이상 찬성'}, {'사업': '2-1-1-1', '작업': '메모', '위치': '0/12', '지금': '숲길을 걷는다.', '바꿀': '3/1009#1의 번호를 봐 주세요.', '왜': '협의'}]
    t['정할것'] = [{'물음': '1/45 표를 지울까요?', '추천': '둔다', '부서': '', '답': ''}, {'물음': '2/1234의 표를 지울까요?', '추천': '둔다', '부서': '', '답': ''}]
    sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
    line = next(s for s in capsys.readouterr().out.split('\n') if '문단 주소가 적혀' in s)
    assert line.endswith('고침 1, 고침 3, 정할것 2'), line


def test_adding_needs_names(school, plan_pdf, tmp_path):
    with pytest.raises(Problem, match='--names와 함께'):
        sheet.main([str(dump(tmp_path/'표.json', filled(school))), '--codes', str(school), '--add', str(tmp_path/'이름.json')])


def test_a_new_number_needs_no_evidence():
    """번호만 바꾼 고침에는 PDF 근거가 없어도 된다. 부서가 없어져 바뀐 이름은 우리 학교 자료가 근거다."""
    row = {'작업': '바꾸기', '갈래': '이름', '왜': '차례가 바뀌었다', '순번': 1}
    assert not sheet.baseless({'고침': [{**row, '바꿀': '2-1-3'}]}) and sheet.baseless({'고침': [{**row, '바꿀': '새 이름'}]})
    assert not sheet.baseless({'고침': [{**row, '바꿀': '숲부', '왜': '없어진 부서의 이름이 남아 있다'}]})


def test_names_in_the_law_are_not_old_words():
    t = {'사업': [{'번호': '1', '이름': '장애인식개선교육'}, {'번호': '2', '이름': '정보통신윤리교육'}]}
    assert [w.split(':')[0] for w in sheet.old_words(t, ['디지털시민성교육을한다'], {})] == ['2 정보통신윤리교육']


def test_a_week_that_starts_on_a_holiday_begins_on_the_next_school_day(tmp_path):
    """작년 월~금 한 주를 올해로 옮기면 월요일이 대체공휴일이다. 틀린 요일을 남기지 않고 등교하는 첫날로 적는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('인권 주간 : 3.30.(월) ~ 4.03.(금) / 10.12.(월) ~ 10.16.(금)')]])
    rows = list(proof.dates(Book(src), 2027, proof.known_holiday, None))
    assert [r[3] for r in rows if not r[5]] == ['3.29.(월) ~ 4.02.(금) / 10.12.(화) ~ 10.15.(금)'] and not [r for r in rows if r[5]]


def test_months_written_as_bare_numbers_are_seen(tmp_path):
    """3부터 2까지 달을 수로만 늘어놓은 표에서도 등교일이 없는 달을 찾는다. '월화수목금' 시간표의 1과 2는 달이 아니다."""
    months = [str(n) for n in (*range(3, 13), 1, 2)]
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['월', '지도 내용'], *[[m, f'인사 {m}'] for m in months]]), table([['월', '화', '수'], ['1', '2', '3'], ['4', '5', '6']])]])
    idle, rows = proof.idle_months(Book(src), 2027, lambda day: day.year == 2028)
    assert idle == [1, 2] and [where for where, _ in rows] == ['0/1#0:11,0', '0/1#0:12,0']


def test_an_appendix_cover_stays_on_its_own_page(tmp_path):
    """빈 줄로 쪽을 채워 부록 표지를 새 쪽에 둔 계획서에서, 마지막 사업 끝에 새 사업을 넣어도 표지는 제 쪽에서 시작한다. 쪽 설정이 든 문단도 표지와 함께 간다."""
    def title(code, name):
        return table([[code, name, '하늘부']], 1)

    setting = p(raw='<hp:ctrl><hp:pageHiding hideHeader="1"/></hp:ctrl>')
    body = [first('앞'), title('1', '별빛 관찰'), p('별을 본다.'), title('2', '숲길 걷기'), p('걷는다.'), p(''), setting, p('부   록', 2), p('학교 연혁')]
    src = tmp_path/'글.hwpx'
    book = Book(write(tmp_path/'처음.hwpx', [body]))
    for n, q in enumerate(book.tops(0)):
        q.find(P+'linesegarray/'+P+'lineseg').set('vertpos', '0' if n in (0, 1, 6) else str(1000*(n+1)))
    book.save(src)
    t = {'부서': [{'이름': '하늘부', '범위': ''}], '정할것': [], '사업': [
        {'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/1-0/2', '판정': '그대로'}, {'번호': '2', '이름': '숲길 걷기', '부서': '하늘부', '범위': '0/3-0/6', '판정': '그대로'},
        {'번호': '3', '이름': '바람 듣기', '부서': '하늘부', '범위': '', '판정': '새로 넣기'}],
        '고침': [{'순번': 1, '작업': '새 사업', '사업': '3', '위치': '0/6', '갈래': '학교', '왜': '협의록', '본문': [['0/3', '3 | 바람 듣기 | 하늘부'], ['0/4', '바람을 듣는다.']]}]}
    book, _ = run(src, tmp_path, t)
    tops = book.tops(0)
    said = [text(q) for q in tops]
    at = said.index('바람을 듣는다.')
    assert said[at:at+3] == ['바람을 듣는다.', '', '부   록'] and tops[at+1].get('pageBreak') == '1' and next(tops[at+1].iter(P+'pageHiding'), None) is not None


def test_a_near_empty_page_that_only_moved_is_not_new():
    """앞의 글이 늘어 빈 쪽의 자리가 밀렸을 뿐이면 새로 생긴 것이 아니다."""
    full = [f'{n}쪽의 글을 이만큼 길게 적어 두어 거의 빈 쪽으로 보이지 않게 한다. 활동을 적는다.' for n in range(8)]
    old = [full[0], '교가', full[1], full[2], '', full[3]]
    assert hwp.newly_empty(old, [full[0], full[4], '교가', full[1], full[2], '', full[3]]) == []
    assert hwp.newly_empty(old, [full[4], full[5], full[6], '교가', full[7], '', full[3]]) == []
    assert hwp.newly_empty(old, [full[0], '교가', full[1], '숲길을 걷는다.', full[2], '', full[3]]) == [4]


@pytest.mark.parametrize('fails, ok', [(1, True), (2, True), (3, False)])
def test_hangul_that_failed_to_start_is_tried_again(monkeypatch, fails, ok):
    """'서버 실행이 실패했습니다'는 앞의 한글이 닫히는 중이거나 컴퓨터가 바쁠 때 나온다. 세 번까지 띄워 보고, 그래도 안 되면 남은 파일마다 되풀이하지 않는다."""
    import contextlib
    import queue
    import threading
    tries = []

    class Worker(threading.Thread):
        def terminate(self):
            pass

    def start(pids, starting, box):
        tries.append(1)
        if len(tries) <= fails:
            raise OSError(-2146959355)
        pids[:] = [0]
        box.put(('pid', 0))
        return type('한글', (), {'Clear': lambda *_: None, 'Quit': lambda *_: None})()

    for name, value in (('Process', Worker), ('Queue', queue.Queue), ('_watch', lambda *_: None), ('_close', lambda *_: None), ('_start', start), ('REST', 0),
                        ('_turn', lambda _: contextlib.nullcontext()), ('_sweep', lambda since: None), ('_hidden', lambda: {7: 0.0})):
        monkeypatch.setattr(hwp, name, value)
    done = hwp.hangul_all(lambda h, x: x, [('하나',), ('둘',)])
    assert [good for good, _ in done] == [ok, ok] and len(tries) == min(fails+1, 3)
    if not ok:
        assert all('한글이 뜨지 않습니다' in why and '번호 7' in why for _, why in done)
        with pytest.raises(hwp.NoHangul):
            tries.clear()
            hwp.hangul(lambda h, x: x, '하나')


@pytest.mark.skipif(sys.platform != 'win32', reason='한글은 Windows에서만 뜬다')
def test_a_call_cut_off_halfway_is_cleaned_up_first(tmp_path, monkeypatch):
    """앞서 한글을 부르던 명령이 도중에 끊겼으면, 그때부터 뜬 한글만 닫고 부른다. 그 전에 떠 있던 한글은 건드리지 않는다."""
    closed, turn = [], tmp_path/'차례.lock'
    for name, value in (('TURN', turn), ('_close', closed.append), ('_hidden', lambda: {1: 100.0, 2: 205.0})):
        monkeypatch.setattr(hwp, name, value)
    with hwp._turn(None):
        assert not closed and turn.read_text()
    assert not turn.read_text()
    turn.write_text('200')
    with hwp._turn(None):
        assert closed == [2]


def test_only_the_number_changed_is_not_a_new_name(tmp_path):
    """앞장 중점과제 표에서 번호만 바꾼 고침까지 '이름을 바꾸는 고침'이라고 하지 않는다."""
    import review
    book = Book(write(tmp_path/'글.hwpx', [[p('학교 중점과제', 2), p('1-1 별빛 교육')]]))
    origin = {q: (0, i) for i, q in enumerate(book.tops(0))}
    row = {'순번': 1, '작업': '바꾸기', '갈래': '이름', '위치': '0/1', '부서': '공통'}
    assert not review.ours({'고침': [{**row, '바꿀': '1-2'}]}, origin, {'0': 1100, '2': 2400}) and review.ours({'고침': [{**row, '바꿀': '달빛 교육'}]}, origin, {'0': 1100, '2': 2400})


@pytest.mark.parametrize('line, want', [
    ('2027.03.09.~03.13. 2027.08.31.~09.04.', '2027.03.08.~03.12. 2027.08.30.~09.03.'),             # 한 칸에 이어 적은 두 기간
    ('3. 9.~3. 13. 8. 31.~9. 4.', '3. 8.~3. 12. 8. 30.~9. 3.'),
    ('4. 21. ~ 4. 25.', '4. 19. ~ 4. 23.'),                                                         # 작년에 고치지 않아 재작년(2025) 요일이 남은 주간
    ('4. 20. ~ 4. 24.', '4. 19. ~ 4. 23.')])
def test_weeks_without_weekdays_move_together(line, want):
    assert next(iter(proof.dates(FakeBook('독서 주간 '+line), 2027, proof.known_holiday, None)))[3] == want


def test_months_without_school_days_are_listed(tmp_path, capsys):
    """종업식이 12월이면 1월과 2월에 하던 지도와 행사가 갈 곳을 잃는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['달', '지도'], ['12월', '성탄절'], ['1월', '새해 인사'], ['2월', '졸업']]), p('다음 해 2월 말일까지로 한다.'), p('11월과 12월에 연다.'), p('1월 이상 근무한 사람')]])
    off = dump(tmp_path/'휴업일.json', [['2028-01-01', '2028-02-29']])
    proof.main([str(src), '--year', '2027', '--off', str(off)])
    out = capsys.readouterr().out
    assert '등교일이 없는 달(1월, 2월)이 적힌 곳 2곳' in out and '새해 인사' in out and '성탄절' not in out
    proof.main([str(src), '--year', '2027'])
    assert '등교일이 없는 달' not in capsys.readouterr().out


def test_task_names_beside_their_numbers_are_read(tmp_path):
    """번호와 이름이 옆 칸으로 나뉜 교육청 과제 표도 읽는다. 우리 학교 사업을 그렇게 늘어놓은 표는 과제가 아니다."""
    names = ['기초학력을 다지는 학교', '예술교육을 넓히는 학교', '체육활동을 돕는 학교', '독서교육을 가꾸는 학교', '생태전환을 배우는 학교']
    tasks = {f'1-1-{n}': name for n, name in enumerate(['기초학력을 다지는 배움터', *names[1:]], 1)}
    listed = table([['방향', '번호', '과제'], *[['가', f'1-1-{n}', name] for n, name in enumerate(names, 1)]], spans={(1, 0): 5})
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), listed]]))
    pages = ['\n'.join(v.replace(' ', '') for v in tasks.values())]
    found, kept = sheet.old_tasks({'부서': [], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부'}]}, book, pages, tasks)
    assert [(r['번호'], r['이름'], r['새이름'], r['자리']) for r in found] == [('1-1-1', names[0], tasks['1-1-1'], ['0/1#0:1,2'])] and kept == 4
    ours = [{'번호': f'1-1-{n}', '이름': name, '부서': '하늘부'} for n, name in enumerate(names, 1)]
    assert sheet.old_tasks({'부서': [], '사업': ours}, book, pages, {'1-1-1': '다른 과제의 이름이다'}) == ([], 0)


def test_a_helping_team_is_explained_once():
    """여러 부서 일을 돕는 팀은 자리를 두고 담당에만 적는다. 까닭을 한 사업에 적었으면 다른 사업에는 되묻지 않는다."""
    t = {'부서': [{'이름': '하늘부'}, {'이름': '숲부'}], '고침': [], '정할것': [], '살필것': [], '사업': [
        {'번호': str(n), '이름': f'사업 {n}', '부서': '하늘부' if n < 3 else '숲부', '담당': f'교육지원{n % 2+1}', '판정': '그대로', '이유': ''} for n in range(1, 5)]}
    said = '\n'.join(sheet.loose_ends(t))
    assert '자리를 두고 그 까닭을 한 사업의 이유에' in said or '실제 담당이 지금 부서와 다른데' in said
    t['사업'][0]['이유'] = '교육지원팀은 여러 부서 일을 돕는 팀이라 자리는 하늘부에 둔다.'
    said = '\n'.join(sheet.loose_ends(t))
    assert '교육지원' not in said, said
    t['사업'][3]['담당'] = '하늘부장'
    assert '하늘부장가 숲부에' in '\n'.join(sheet.loose_ends(t))


@pytest.mark.parametrize('cover', ['0/1-0/4', [['0/1', '돌봄부'], ['0/2', '목적'], ['0/3', '방침'], ['0/4', '세부실천계획']]])
def test_a_new_cover_counts_on_even_if_its_model_was_broken(tmp_path, cover):
    """본보기 표지의 번호가 원래 두 목록으로 나뉘어 '가, 가, 나'였어도 새 부서의 표지는 '가, 나, 다'로 센다."""
    from numbering import counted
    body = [first('앞'), box('하늘부'), p('목적', para=2), p('방침', para=3), p('세부실천계획', para=3), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body], numbers=((1, 2), (2, 2)))
    was = [v[2] for v in counted(Book(src)).values()]
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/6'}, {'이름': '돌봄부', '표지': cover, '뒤에': '하늘부'}],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/5-0/6'}, {'번호': '2', '이름': '저녁 돌봄', '부서': '돌봄부', '범위': ''}],
         '고침': [{'작업': '새 사업', '사업': '2', '위치': '돌봄부', '본문': [['0/5', '2 | 저녁 돌봄 | 담당'], ['0/6', '함께 논다.']], '왜': '협의록'}]}
    book, _ = run(src, tmp_path, t)
    shown = [(text(q), v[2]) for q, v in counted(book).items()]
    assert was == ['가.', '가.', '나.'] and [n for _, n in shown] == ['가.', '가.', '나.', '가.', '나.', '다.'], shown


def test_programs_missing_from_the_front_table_are_told(tmp_path, capsys):
    """앞쪽 총괄표에 줄이 없는 사업과 다른 이름으로 적힌 사업을 알린다. 표에 모두 있으면 말하지 않는다."""
    names = ['별빛 관찰 활동', '구름 기록하기', '숲길 걷기 활동', '바람 놀이 한마당', '수업나눔으로 자라는 장학', '달빛 산책 교실']
    programs = [q for n, name in enumerate(names, 1) for q in (table([[f'1-{n}', name, '담당']], 1), p('활동을 적는다.'))]

    def told(listed, name):
        src = write(tmp_path/name, [[first('앞'), table([['과제명', '부서'], *[[w, '하늘부'] for w in listed]]), box('하늘부'), *programs]])
        rows_ = outline.left_out(Book(src), {'부서': [{'이름': '하늘부', '범위': '0/2-0/14'}], '사업': [{'번호': f'1-{n}', '이름': w, '부서': '하늘부', '범위': f'0/{2*n+1}-0/{2*n+2}'} for n, w in enumerate(names, 1)]})
        return [(x['이름'], w) for _, _, some in rows_ for x, w in some]

    assert told([*names[:4], '수업나눔 중심 교내장학 활성화'], '빠짐.hwpx') == [('수업나눔으로 자라는 장학', '수업나눔중심교내장학활성화'), ('달빛 산책 교실', '')]
    assert told(names, '모두.hwpx') == [] and told(names[:2], '조금.hwpx') == []


def test_claims_that_something_is_missing_are_checked(school):
    """'계획서에 없다'고 적은 것이 실제로는 어디엔가 있으면 그 자리를 보여 준다. 어디에 있는지 알고 적었으면 말하지 않는다."""
    import review
    book, t = Book(school), filled(school)
    t['사업'][0]['이유'] = '2027 주요업무가 숲길 산책을 요구하는데 계획서에 없다.'
    assert not review.denied(t, book)
    t['고침'] = [{**GOOD, '왜': '별빛 관찰이 계획서에 없다'}, {**STAR, '왜': '앞쪽 표에는 별빛 관찰이 있는데 본문에 없다'}]
    said = '\n'.join(review.denied(t, book))
    assert '고침 1' in said and '고침 2' not in said and '0/' in said


def test_new_work_that_another_program_already_has_is_told(tmp_path):
    """새로 넣는 연수가 다른 부서에 이미 있으면 횟수까지 나란히 보여 준다."""
    import review
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '별빛 관찰', '담당']], 1), p('별을 본다.'), table([['2', '숲길 걷기', '담당']], 1), p('학부모 청렴 연수를 연 2회 이상 한다.')]])
    t = {'사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/1-0/2'}, {'번호': '2', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/3-0/4'}],
         '고침': [{'사업': '1', '작업': '넣기', '위치': '0/2', '바꿀': '학부모 청렴 연수를 연 1회 이상 한다.', '갈래': '새 의무'}]}
    said = '\n'.join(review.repeated(t, Book(src)))
    assert '숲부 2 [0/4]' in said and '연 2회 이상' in said and '연 1회 이상' in said
    t['고침'][0].update(사업='2', 위치='0/4')
    assert not review.repeated(t, Book(src))


@pytest.mark.parametrize('formula, cost, why', [
    ('35,000원*31시간*5학급(155시간+40,000)', '5,465,000', []), ('35,000원*31시간*4학급(124시간+40,000)', '4,400,000', ['4,380,000인데 4,400,000']),
    ('35,000원*31시간*8학급(5,6G)(216시간+140,000)', '8,820,000', ['248시간인데 216시간']), ('35,000원*22시간*9학급(3,4G)=(198시간+90,000)', '7,020,000', []),
    ('6,000원*452명', '2,710,000', []), ('3,800원*600개', '2,276,000', ['2,280,000인데 2,276,000']), ('약 33.2만원 × 9팀', '2,990,000', [])])
def test_hourly_pay_with_the_hours_in_brackets(tmp_path, formula, cost, why):
    """'단가*시간*학급(모두 몇 시간+보험료)'도 셈한다. 만원 아래를 버리거나 올린 금액은 두고, 그 밖의 어긋남은 알린다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['산출 근거', '금액(원)'], [formula, cost], ['다른 것', '10,000']])]]))
    found = [r[3] for r in proof.sums(book, None)]
    assert len(found) == len(why) and all(w in f for w, f in zip(why, found)), found


def test_items_split_over_lines_are_joined():
    import review
    page = ['IV 정책방향별 주요업무', '01', '01	 학생참여 내실화', '–	학교운영위원회 학생생활 안건에 대한 학생 의견 ', '수렴 및 학생대표 참여 지원', '신규', '●	 민주적 학교문화 조성', ' 글머리표가 빈칸으로 뽑힌 항목', '중점']
    assert review.itemized(page) == ['01 학생참여 내실화', '– 학교운영위원회 학생생활 안건에 대한 학생 의견 수렴 및 학생대표 참여 지원 [신규]', '● 민주적 학교문화 조성', '글머리표가 빈칸으로 뽑힌 항목']


def test_unused_items_are_listed_by_department(tmp_path, monkeypatch, capsys):
    """이은 과제의 항목 가운데 아직 쓰지 않은 것만, 그 과제를 맡은 부서 아래에 보여 준다. 교육청이 하는 일과 다른 학교급의 일은 뺀다."""
    tasks = {'1-1-1': '학생자치 활성화', '1-1-2': '숲길 걷기 확대'}
    pages = sheet.Pages(['학생자치활성화'])
    pages.items = [(1, '– 학생대표 당선증 수여 및 공약 이행계획·결과 공유'), (1, '– 학교장과의 정담회를 학기마다 한 번 이상 연다'), (1, '– 학생자치 우수 사례 발굴·확산'), (1, '– 고등학교 학생회 연합 활동을 함께 운영한다'), (9, '– 이어지지 않은 쪽의 항목은 보여 주지 않는다')]
    monkeypatch.setattr(sheet, 'read_pdf', lambda _: (pages, tasks))
    monkeypatch.setattr(sheet, 'task_pages', lambda *_: {'1-1-1': (1, 1), '1-1-2': (2, 2)})
    t = {'부서': [{'이름': '하늘부'}, {'이름': '숲부'}], '정할것': [], '살필것': [], '사업': [{'번호': '1', '이름': '학생회', '부서': '하늘부', '과제': ['1-1-1']}, {'번호': '2', '이름': '숲길', '부서': '숲부', '과제': ['1-1-2']}],
         '고침': [{'작업': '넣기', '사업': '1', '위치': '0/1', '바꿀': '학교장과의 정담회를 학기마다 한 번 이상 연다.'}]}
    src = str(dump(tmp_path/'표.json', t))
    sheet.main([src, '--left', '주요업무.pdf'])
    out = capsys.readouterr().out
    assert '하늘부: 이은 과제에서 아직 쓰지 않은 항목 1개' in out and '당선증' in out and '숲부: 이은 과제에서 아직 쓰지 않은 항목 0개' in out
    assert not any(w in out for w in ('정담회', '우수 사례', '연합 활동', '이어지지 않은'))
    with pytest.raises(Problem, match='부서 목록에 없는'):
        sheet.main([src, '--left', '주요업무.pdf', '바람부'])


def test_a_changed_audience_must_be_written():
    import review
    row = {'작업': '넣기', '갈래': '대상', '사업': '1'}
    assert review.valueless([(1, {**row, '바꿀': '(3) 진단검사를 계획에 따라 한다.'})]) and not review.valueless([(1, {**row, '바꿀': '(3) 1~6학년이 진단검사를 한다.'})])
    assert review.valueless([(2, {**row, '갈래': '횟수', '바꿀': '점검을 더 자주 한다.'})]) and not review.valueless([(2, {**row, '갈래': '횟수', '바꿀': '학기마다 점검한다.'})])


def test_the_first_task_should_be_the_closest():
    """앞쪽 표에는 첫째 과제의 번호가 들어간다. 이름이 더 가까운 과제가 뒤에 있으면 알린다."""
    tasks = {'4-1-2': '다문화교육 지원', '2-3-4': '세계시민교육 실천력 제고'}
    t = {'사업': [{'번호': '1', '이름': '공존과 상생의 세계시민교육', '부서': '하늘부', '과제': ['4-1-2', '2-3-4']}]}
    assert '2-3-4 세계시민교육' in '\n'.join(sheet.by_task(t, tasks))
    t['사업'][0]['과제'].reverse()
    assert '첫째보다' not in '\n'.join(sheet.by_task(t, tasks))


def test_a_week_without_school_days_is_asked_about(tmp_path, capsys):
    """'9월 3주'가 통째로 쉬는 주면 묻는다. 방학 가운데의 주는 방학에 하는 일일 수 있어 두고, '3주간'은 기간이다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('동료 장학을 9월 3주에 한다.'), p('동료 장학을 9월 넷째 주에 한다.'), p('캠프를 8월 1주에 한다.'), p('9월 3주간 연습한다.'), p('9월 마지막 주에 모인다.')]])
    off = dump(tmp_path/'휴업일.json', [['2027-07-24', '2027-08-16'], ['2027-09-13', '2027-09-17']])
    proof.main([str(src), '--year', '2027', '--off', str(off)])
    out = capsys.readouterr().out
    assert '[0/1] 9월 3주  (그 주(9. 13.~9. 17.)에 등교일이 없다)' in out and '새로 정해야 하는 곳 1곳' in out


def test_text_already_red_or_blue_is_counted_apart(tmp_path):
    """계획서에 원래 빨간 글씨가 많으면 바뀐 글이 묻힌다. 어느 색이 많은지 따로 센다."""
    from hwpx import old_marks
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), *[p('활동을 적는다.', 1)]*5, *[p('준비물을 적는다.', 2)]*2, p('', 1)]]))
    shapes = book.head.findall('.//'+H+'charPr')
    shapes[1].set('textColor', '#FF0000')
    shapes[2].set('textColor', '#0000FF')
    assert [old_marks(book.sections.values(), book.head, *c) for c in (('빨간',), ('파란',), ())] == [5, 2, 7]


def test_the_note_names_the_programs_that_moved(school, tmp_path):
    """옮겨 온 사업과 보낸 사업은 수만이 아니라 이름과 받은 부서까지 안내문에 적는다."""
    t = filled(school)
    t['사업'][1].update(판정='옮기기', 새부서='숲부', 이유='담당이 숲부다', 확인='승인')
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    said = {d: (tmp_path/'부서'/d/'안내.txt').read_text(encoding='utf-8-sig') for d in ('하늘부', '숲부')}
    name = t['사업'][1]['이름']
    assert f'보낸 사업 1개({name}→숲부)' in said['하늘부'] and f'옮겨 온 사업 1개({name})' in said['숲부'] and '보낸 사업 0개,' in said['숲부']


def test_a_fixed_row_closes_its_question(tmp_path):
    """앞쪽 표의 부서가 다르다는 살필것은, 그 줄을 고치는 고침이 있으면 결정을 따로 적지 않아도 닫힌다."""
    row = {'작업': '칸', '위치': '0/2#0:3,4', '지금': '숲부', '바꿀': '하늘부'}
    t = {'고침': [row], '살필것': [{'무엇': '별빛 관찰: 본문은 하늘부, 표[0/2#0:3]는 숲부', '어디서': '겹침·부서 대조', '결정': ''},
                                 {'무엇': '구름 기록: 본문은 하늘부, 표[0/2#0:13]는 숲부', '어디서': '겹침·부서 대조', '결정': ''}]}
    left = sheet.unsettled(t, tmp_path/'살필것.json')
    assert '결정이 빈 살필것 1건' in left[0] and t['살필것'][0]['결정'].startswith('고침') and not t['살필것'][1]['결정']
    # 같은 줄이라도 과제 번호만 고쳤거나, 그 고침을 제외하셨거나 뺐으면 다시 연다
    for fixes in ([{**row, '위치': '0/2#0:3,1', '지금': '1-1-9', '바꿀': '1-1-1', '판정파일': sheet.CODES}], [{**row, '확인': '제외'}], []):
        t['고침'] = fixes
        assert '결정이 빈 살필것 2건' in sheet.unsettled(t, tmp_path/'살필것.json')[0]


# ── 여섯 번째 검토: 다시 만들기 ──
def answers(folder):
    t = json.loads((folder/'일'/'사업표.json').read_text(encoding='utf-8'))
    return [r.get('확인') or '' for r in t['고침']], [q.get('답') or '' for q in t['정할것']], {x['번호']: x.get('확인') or '' for x in t['사업'] if x.get('새부서') not in ('', None, x['부서'])}


def test_a_move_she_never_saw_waits_too(rebuild, tmp_path):
    """부서를 옮기는 사업도 새로 적은 것이면 '전부'로 승인되지 않는다. 검사에 걸려 멈춘 뒤 같은 명령을 다시 해도 그렇다. 번호로 적으면 된다."""
    go, done, _ = rebuild
    part = tmp_path/'일'/'판정'/'01.json'
    go('--ok', '전부', to='v03')
    move = {'사업': {'2-1-1-1': {'판정': '옮기기', '새부서': '하늘부', '이유': '담당이 하늘부다'}}, '정할것': [{'물음': '언제 할까요?', '추천': '4월', '부서': '', '답': ''}]}
    dump(part, {**move, '고침': [GOOD, STAR, {**WALK, '지금': '계획서에 없는 글'}]})
    with pytest.raises(Problem, match='1건을 고친 뒤'):
        go('--ok', '전부,정할것')
    dump(part, {**move, '고침': [GOOD, STAR]})
    for _ in range(2):
        with pytest.raises(Problem, match='선생님께 보이고'):
            go('--ok', '전부,정할것')
        assert answers(tmp_path) == (['승인', ''], [''], {'2-1-1-1': ''})
    go('--ok', '전부,고침2,사업2-1-1-1,정할것1', to='v05')
    assert answers(tmp_path)[0] == ['승인', '승인'] and answers(tmp_path)[2] == {'2-1-1-1': '승인'} and done == ['fit', 'check']*2


def test_a_new_workbook_lets_everything_be_approved_at_once(rebuild, school, plan_pdf, tmp_path):
    """새 엑셀을 드린 다음에 '전부 좋다'고 하셨으면 새로 생긴 것까지 승인하신 것이다."""
    go, _, _ = rebuild
    src = str(tmp_path/'일'/'사업표.json')
    go('--ok', '전부', to='v03')
    dump(tmp_path/'일'/'판정'/'01.json', {'고침': [GOOD, STAR]})
    with pytest.raises(Problem, match='선생님께 보이고'):
        go('--ok', '전부')
    sheet.main([src, '--ok', '전부'])
    assert answers(tmp_path)[0] == ['승인', '']
    sheet.main([src, str(school), str(plan_pdf), str(tmp_path/'새 엑셀.xlsx')])
    sheet.main([src, '--ok', '전부'])
    assert answers(tmp_path)[0] == ['승인', '승인']


def test_new_words_are_not_dropped_when_going_on(rebuild, tmp_path):
    """이미 만든 파일 뒤부터 이어 갈 때 새로 하신 말씀(--no 고침1)을 버리지 않고, 새 이름으로 다시 만들라고 한다. 같은 말씀이면 그대로 잇는다."""
    go, done, left = rebuild
    left.append(1)
    with pytest.raises(Problem, match='--go'):
        go('--ok', '전부')
    with pytest.raises(Problem, match='듣기 전에 만든 것'):
        go('--no', '고침1', '--go')
    assert answers(tmp_path)[0] == ['승인'] and not (tmp_path/'일'/'v04_부서파일').exists()
    go('--ok', '전부', '--go')
    assert (tmp_path/'일'/'v04_부서파일').is_dir()


def test_a_broken_pair_never_passes(rebuild, school, tmp_path):
    """살릴 글을 넣는 고침이 빠졌는데 지우는 고침만 남았으면 --go를 붙여도 넘어가지 않는다."""
    go, done, _ = rebuild
    t = joining(school)
    t['고침'][1]['지금'] = ''
    dump(tmp_path/'일'/'사업표.json', {**t, '고침': []})
    dump(tmp_path/'일'/'판정'/'01.json', {'고침': t['고침'], '정할것': [{'물음': '구름 기록을 합칠까요?', '추천': '합친다', '부서': '', '답': ''}]})
    with pytest.raises(Problem, match='짝이 어긋난 채로'):
        go('--ok', '전부', '--no', '고침1', '--go')
    assert not done


def test_a_missing_part_stops_the_merge(rebuild, tmp_path):
    go, done, _ = rebuild
    with pytest.raises(Problem, match='숲부.json'):
        go('--parts', str(tmp_path/'일'/'판정'/'01.json'), str(tmp_path/'일'/'판정'/'숲부.json'))
    assert not done


def test_a_file_that_was_not_checked_is_not_left_behind(paper, monkeypatch, tmp_path):
    """맞춘 파일을 다시 열어 보다가 한글이 뜨지 않으면 그 파일을 남기지 않는다. 남기면 다 맞춘 것으로 안다."""
    plan = tmp_path/'계획서.hwpx'
    lay(write(tmp_path/'처음.hwpx', [[first('앞'), box('하늘부'), TITLE, *rows(5), turned(p('부록', 2))]]), plan)
    run(plan, tmp_path, {'부서': [{'이름': '하늘부', '범위': '0/1-0/7'}], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/7'}], '고침': [added('0/4')]})
    real = hwp.inspect
    monkeypatch.setattr(hwp, 'inspect', lambda path, *a: (_ for _ in ()).throw(Problem('한글이 뜨지 않습니다')) if Path(path).name == '맞춤.hwpx' else real(path, *a))
    with pytest.raises(Problem, match='뜨지 않습니다'):
        hwp.main(['fit', str(tmp_path/'결과.hwpx'), str(tmp_path/'맞춤.hwpx'), '--before', str(plan)])
    assert not (tmp_path/'맞춤.hwpx').exists() and not (tmp_path/'맞춤.기록.json').exists()


def test_the_last_lines_of_a_new_program_stop_the_work(paper, tmp_path, capsys):
    """새로 넣은 사업의 끝 줄만 새 쪽에 남은 것도 고칠 것이다. 어느 사업인지도 알린다."""
    plan = tmp_path/'계획서.hwpx'
    lay(write(tmp_path/'처음.hwpx', [[first('앞'), box('하늘부'), TITLE, *rows(5), turned(p('부록', 2))]]), plan)
    new = {'작업': '새 사업', '사업': '9', '위치': '하늘부', '왜': '협의록', '본문': [['0/2', '9 | 텃밭 가꾸기 | 담당'], *[['0/3', f'텃밭을 {k}번째로 가꾼다.'] for k in range(11)]]}
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/7'}], '고침': [new], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/7'}, {'번호': '9', '이름': '텃밭 가꾸기', '부서': '하늘부', '범위': ''}]}
    run(plan, tmp_path, t)
    left = hwp.main(['fit', str(tmp_path/'결과.hwpx'), str(tmp_path/'맞춤.hwpx'), '--before', str(plan)])
    out = capsys.readouterr().out
    assert left and '9 텃밭 가꾸기' in next(s for s in out.split('\n') if s.startswith('거의 빈 쪽이 새로')), out


@pytest.mark.parametrize('formula, cost', [('35,000원*2명*10시간*5학급(100시간)', '3,500,000'), ('40,000원*2시간*3회*5학급(30시간)', '1,200,000'), ('30,000원*4차시*2명*6학급(48시간)', '1,440,000')])
def test_hours_multiplied_by_people_or_times_are_right(tmp_path, formula, cost):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['산출 근거', '금액(원)'], [formula, cost], ['다른 것', '10,000']])]]))
    assert not list(proof.sums(book, None))


# ── 여섯 번째 검토: 사업표 ──
def test_our_programs_in_a_front_table_are_not_tasks(tmp_path):
    """[교육청 과제 | 우리 학교 사업 | 부서] 표에 사업 이름을 줄여 적었어도 교육청 과제로 읽지 않는다."""
    ours = [('기초학력을 다지는 맞춤형 수업', '기초학력을 다지는 맞춤형 수업'), ('책으로 자라는 독서인문교육 운영', '독서인문교육'), ('꿈을 키우는 문화예술교육 운영', '문화예술교육'),
            ('함께 뛰는 학교체육 한마당 운영', '학교체육 한마당'), ('지구를 살리는 생태전환교육 실천 활동', '생태전환교육 실천'), ('학교 텃밭에서 함께 자라는 우리', '텃밭 가꾸기')]
    front = table([['교육청 과제', '우리 학교 사업', '부서'], *[[f'1-1-{n}', short, '하늘부'] for n, (_, short) in enumerate(ours, 1)]])
    tasks = {f'1-1-{n}': w for n, w in enumerate(['기초학력 보장 지원', '독서·인문교육 활성화', '학교 문화예술교육 활성화', '학교체육 활성화', '생태전환교육 활성화', '다른 과제'], 1)}
    book, t = Book(write(tmp_path/'글.hwpx', [[first('앞'), front]])), {'부서': [], '사업': [{'번호': str(n), '이름': name, '부서': '하늘부'} for n, (name, _) in enumerate(ours, 1)]}
    assert sheet.old_tasks(t, book, ['\n'.join(v.replace(' ', '') for v in tasks.values())], tasks) == ([], 0)


@pytest.mark.parametrize('cells, tasks, want', [
    ([p('1-1-1. 기초학력을 다지는 학교')+p('1-1-2. 독서교육 활성화'), p('1-2-1. 학교체육 활성화')], {'1-1-1': '기초학력을 다지는 배움터', '1-1-2': '독서·인문교육 활성화', '1-2-1': '학교체육 활성화'},
     [('1-1-1', '기초학력을 다지는 학교', True), ('1-1-2', '독서교육 활성화', True)]),                                                  # 한 칸에 과제를 여럿 적은 표
    ([p('1-1-1. 기초학력을 다지는 학교')+p('- 진단검사를 봄과 가을에 한다')+p('- 느린 학습자를 돕는 보충 시간을 둔다')], {'1-1-1': '기초학력을 다지는 배움터'}, [('1-1-1', '기초학력을 다지는 학교', True)]),          # 이름 아래에 세부 항목
    (['1-1-1. 학교 안전교육 강화(7대 영역)'], {'1-1-1': '학교 안전교육 강화(7대 표준안)'}, [('1-1-1', '학교 안전교육 강화(7대 영역)', True)]),                              # 이름에 든 괄호
    (['1-1-1. 학생맞춤통합지원 체계 구축 및 운영'], {'1-1-1': '학생맞춤통합지원 체계 구축'}, [('1-1-1', '학생맞춤통합지원 체계 구축 및 운영', True)])])                      # 뒷말이 빠졌다
def test_task_names_are_cut_where_they_end(tmp_path, cells, tasks, want):
    assert outdated(tmp_path, [[cell, '사업'] for cell in cells], tasks)[0] == want


def test_a_task_named_like_our_program_is_still_read(tmp_path):
    """묶음 제목에 적힌 옛 과제 이름은 그 아래 사업의 이름과 같아도 과제다."""
    rows_, _ = outdated(tmp_path, [['앞', '표']], {'1-1-1': '독서·인문교육 활성화'}, [('1-1-1', '독서교육 활성화')], ['독서교육 활성화'])
    assert ('1-1-1', '독서교육 활성화', True) in rows_


def test_checks_call_a_fix_by_its_number(tmp_path, plan_pdf):
    """다시 합치면 고침의 순번이 목록의 차례와 달라진다. 새 검사들도 엑셀에 적힌 순번으로 불러야 엉뚱한 것을 빼지 않는다."""
    import review
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([['1', '별빛 관찰', '담당']], 1), p('별을 본다.'), table([['2', '숲길 걷기', '담당']], 1), p('학부모 청렴 연수를 연 2회 한다.')]])
    t = {'사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/1-0/2'}, {'번호': '2', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/3-0/4'}],
         '고침': [{'순번': 7, '사업': '1', '작업': '넣기', '위치': '0/2', '바꿀': '학부모 청렴 연수를 연 1회 한다.', '갈래': '새 의무', '왜': '청렴 연수가 계획서에 없다'}]}
    assert '고침 7' in ''.join(review.repeated(t, Book(src))) and '고침 7' in ''.join(review.denied(t, Book(src)))


@pytest.mark.parametrize('body', [[['0/4', '2-1-1-2', '나무 이름표', '담당']], ['2-1-1-2 | 나무 이름표 | 담당']])
def test_a_misshapen_new_program_is_explained(school, plan_pdf, tmp_path, capsys, body):
    t = filled(school)
    t['사업'].append({**t['사업'][0], '번호': '2-1-1-2', '이름': '나무 이름표', '부서': '숲부', '범위': '', '판정': '새로 넣기', '이유': '협의록', '제목묶음': ''})
    t['고침'] = [{'사업': '2-1-1-2', '작업': '새 사업', '위치': '숲부', '본문': body, '왜': '협의록', '갈래': '학교'}]
    with pytest.raises(Problem):
        sheet.main([str(dump(tmp_path/'표.json', t)), str(school), str(plan_pdf)])
    assert '[주소, 글]의 목록' in capsys.readouterr().out


@pytest.mark.parametrize('why, quiet', [('강사 담당자의 연락처가 바뀌어 고친다.', False), ('학생 안전에 중점을 두고 고친다.', False), ('늘봄지원실은 여러 부서 일을 돕는 곳이라 자리는 그대로 둔다.', True)])
def test_only_a_reason_about_the_place_closes_the_question(why, quiet):
    t = {'부서': [{'이름': '하늘부'}, {'이름': '숲부'}], '고침': [], '정할것': [], '살필것': [], '사업': [
        {'번호': str(n), '이름': f'사업 {n}', '부서': '하늘부' if n < 3 else '숲부', '담당': '늘봄지원실', '판정': '그대로', '이유': ''} for n in range(1, 5)]}
    t['사업'][0].update(판정='고치기', 이유=why)
    assert ('늘봄지원실' not in '\n'.join(sheet.loose_ends(t))) == quiet


def test_unused_items_survive_other_bullets_and_long_lists(monkeypatch, tmp_path, capsys):
    """글머리가 ㅇ, ①, 가.인 PDF에서도 항목을 읽고, 긴 살필것 한 줄에 흔한 말이 겹친다고 쓴 것으로 보지 않는다. 과제를 읽지 못했으면 0개라고 하지 않는다."""
    import review
    lines_ = ['학부모 대상 자녀 교육 역량 강화 연수 및 상담 프로그램 운영', '학생 자치회와 함께하는 학교폭력 예방 활동을 학기마다 운영', '느린 학습자를 위한 보충 시간을 주마다 운영']
    for marks in ('ㅇㅇㅇ', '①②③', ('가.', '나.', '다.'), ('1)', '2)', '3)'), '●●●'):
        items = review.itemized([f'{m} {s}' for m, s in zip(marks, lines_)])
        assert len(items) == 3, marks
        pages = sheet.Pages([''])
        pages.items = [(1, s) for s in items]
        t = {'사업': [{'번호': '1', '과제': ['1-1-1']}], '고침': [], '정할것': [], '살필것': [{'무엇': '업무분장표의 일: 학부모 연수, 학생 상담, 교육 활동, 자치회, 학교폭력, 프로그램 운영, 예방 교육, 자녀 상담, 역량 강화 연수, 학습자 보충, 대상 확대, 시간 운영', '어디서': '업무분장표', '결정': ''}]}
        assert len(review.unused_items(t, pages, {'1-1-1': (1, 1)}, sheet.OTHER_SCHOOLS).get('1-1-1', [])) == 3, marks
    monkeypatch.setattr(sheet, 'read_pdf', lambda _: (sheet.Pages(['글']), {}))
    src = str(dump(tmp_path/'표.json', {'부서': [{'이름': '하늘부'}], '사업': [], '고침': [], '정할것': [], '살필것': []}))
    with pytest.raises(Problem, match='0개라는 뜻이 아니니'):
        sheet.main([src, '--left', '주요업무.pdf'])


# ── 여섯 번째 검토: 반영과 나누기 ──
@pytest.mark.parametrize('heads', [(p('목적', 1), p('방침', 1)), (table([['목적']], 1), table([['방침']], 1)), (box('목적', 1), box('방침', 1))])
def test_numbers_start_again_under_each_heading(tmp_path, heads):
    """번호 없는 소제목 아래마다 1)부터 세는 계획서를 본떠 새 사업을 만들면, 새 사업도 소제목마다 처음부터 센다."""
    from numbering import counted
    body = [first('앞'), box('하늘부'), table([['1', '별빛 관찰', '담당']], 1), heads[0], p('별을 본다', para=2), p('달을 본다', para=2), heads[1], p('밤에 연다', para=3), p('모여서 연다', para=3), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body], numbers=((10, 3), (11, 3)))
    new = [['0/2', '2 | 바람 재기 | 담당'], ['0/3', '목적'], ['0/4', '바람을 잰다'], ['0/5', '바람을 적는다'], ['0/6', '방침'], ['0/7', '낮에 한다'], ['0/8', '함께 한다']]
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/8'}], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/8'}, {'번호': '2', '이름': '바람 재기', '부서': '하늘부', '범위': ''}],
         '고침': [{'작업': '새 사업', '사업': '2', '위치': '하늘부', '왜': '협의록', '본문': new}]}
    book, _ = run(src, tmp_path, t)
    assert [shown+own_text(q) for q, (*_, shown) in counted(book).items()][4:] == ['1)바람을 잰다', '2)바람을 적는다', '1)낮에 한다', '2)함께 한다']


def test_numbers_in_the_next_cell_start_again(tmp_path):
    """표지를 베낄 때 옆 칸의 번호까지 이어 세지 않는다."""
    from numbering import counted
    grid = table([['자율 활동', '동아리 활동'], [p('별을 본다', para=2)+p('달을 본다', para=2), p('숲을 걷는다', para=3)+p('책을 읽는다', para=3)]])
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), grid, table([['1', '별빛 관찰', '담당']], 1), p('본다.'), p('부록', 2)]], numbers=((12, 3), (13, 3)))
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/4'}, {'이름': '돌봄부', '표지': '0/1-0/2', '뒤에': '하늘부'}],
         '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/3-0/4'}, {'번호': '2', '이름': '저녁 돌봄', '부서': '돌봄부', '범위': ''}],
         '고침': [{'작업': '새 사업', '사업': '2', '위치': '돌봄부', '왜': '협의록', '본문': [['0/3', '2 | 저녁 돌봄 | 담당'], ['0/4', '함께 논다.']]}]}
    book, _ = run(src, tmp_path, t)
    assert [shown for *_, shown in counted(book).values()] == ['1)', '2)']*4


@pytest.mark.parametrize('words, told', [('다친 학생은 보건교사에게 바로 인계한다.', True), ('보건교사를 먼저 부른다.', True), ('약은 보건실에 맡긴다.', True), ('보건부장에게 알린다.', True), ('보건과 함께 한다.', True),
                                         ('감염병이 돌면 보건 당국의 안내를 따른다.', False), ('관찰을 마치면 영양 간식을 나눈다.', False)])
def test_a_merged_department_hears_of_work_given_to_half_of_it(school, tmp_path, words, told):
    t = json.loads(json.dumps(filled(school)).replace(json.dumps('숲부')[1:-1], json.dumps('영양/보건')[1:-1]))
    t['고침'] = [{'사업': '1-1-1-1', '작업': '넣기', '위치': '0/6', '바꿀': words, '왜': '협의록', '확인': '승인'}]
    run(school, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    rows_ = [r[0] for r in load_workbook(tmp_path/'부서'/'영양·보건'/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2, values_only=True)] if '확인할 것' in load_workbook(tmp_path/'부서'/'영양·보건'/'바뀐 내용.xlsx').sheetnames else []
    assert ('다른 부서 계획에 우리 부서가 적힘' in rows_) == told


def test_a_cover_did_not_grow_when_its_first_program_left(paper, tmp_path, capsys):
    """묶음 제목 아래의 첫 사업을 다른 부서로 옮겨도, 그대로인 부서 표지가 늘었다고 하지 않는다."""
    line = '학생이 스스로 관찰한 것을 기록장에 적는다.'
    body = [first('앞'), turned(box('하늘부')), p('목적'), p(line), turned(table([['1-1', '탐구하는 학교', '하늘부']], 3)), table([['1', '별빛 관찰', '담당']], 1), p(line), p(line), turned(table([['2', '구름 기록', '담당']], 1)), p(line),
            turned(box('숲부')), p('목적'), turned(table([['3', '숲길 걷기', '담당']], 1)), p(line), turned(p('부록', 2))]
    plan = tmp_path/'계획서.hwpx'
    lay(write(tmp_path/'처음.hwpx', [body]), plan)
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/9'}, {'이름': '숲부', '범위': '0/10-0/13'}], '고침': [], '사업': [
        {'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '새부서': '숲부', '확인': '승인', '범위': '0/5-0/7', '제목묶음': '0/4'}, {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': '0/8-0/9', '제목묶음': '0/4'},
        {'번호': '3', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/12-0/13'}]}
    run(plan, tmp_path, t)
    left = hwp.main(['fit', str(tmp_path/'결과.hwpx'), str(tmp_path/'맞춤.hwpx'), '--before', str(plan)])
    out = capsys.readouterr().out
    assert not left and '하늘부 표지' not in out, out


@pytest.mark.parametrize('gap', [[turned(p('MEMO')), p('')], [turned(p('')), p('MEMO'), p('')]])
@pytest.mark.parametrize('leaves', [True, False])
def test_a_memo_page_stays_when_the_last_program_goes(paper, tmp_path, gap, leaves):
    """'쪽 나눔이 걸린 빈 줄 + MEMO'에서 마지막 사업이 옮겨 가거나 합쳐져도 MEMO는 제 쪽에 남는다."""
    body = [first('앞'), turned(box('하늘부')), table([['1', '별빛 관찰', '담당']], 1), p('본다.'), turned(table([['2', '구름 기록', '담당']], 1)), p('적는다.'), *gap, turned(box('숲부')), table([['3', '숲길 걷기', '담당']], 1), p('걷는다.'), turned(p('부록', 2))]
    plan, k = tmp_path/'계획서.hwpx', 6+len(gap)
    lay(write(tmp_path/'처음.hwpx', [body]), plan)
    own = '0/4-0/6' if len(gap) == 3 else '0/4-0/5'          # outline.py는 MEMO 앞의 빈 줄까지를 사업으로 잡는다
    t = {'부서': [{'이름': '하늘부', '범위': f'0/1-0/{k-1}'}, {'이름': '숲부', '범위': f'0/{k}-0/{k+2}'}], '사업': [{'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3'},
         {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': own, **({'새부서': '숲부', '확인': '승인'} if leaves else {})}, {'번호': '3', '이름': '숲길 걷기', '부서': '숲부', '범위': f'0/{k+1}-0/{k+2}'}],
         '고침': [] if leaves else [{'작업': '지우기', '위치': own, '사업': '2', '왜': '별빛 관찰에 합침'}]}
    run(plan, tmp_path, t)
    assert 'MEMO' in lay(tmp_path/'결과.hwpx', tmp_path/'끝.hwpx')


def test_no_name_is_defined_twice_in_a_file():
    """맨 위의 이름을 두 번 정의하면 앞의 것이 말없이 바뀐다."""
    from collections import Counter
    for f in (Path(__file__).parents[1]/'scripts').glob('*.py'):
        names = Counter(name for n in ast.parse(f.read_text(encoding='utf-8')).body
                        for name in ([n.name] if isinstance(n, (ast.FunctionDef, ast.ClassDef)) else [t.id for t in n.targets if isinstance(t, ast.Name)] if isinstance(n, ast.Assign) else []))
        assert not [k for k, v in names.items() if v > 1], f.name


@pytest.mark.parametrize('how, left', [('옮김', False), ('지움', False), ('둘 가운데 하나만 옮김', True), ('아래에 새 사업', False), ('아래에 글이 있음', True)])
def test_a_group_title_does_not_stay_alone(tmp_path, how, left):
    """묶음의 사업이 모두 떠나 아래에 아무 글도 없는 묶음 제목은 빼고, 사업이나 글이 남아 있으면 둔다."""
    head, other = table([['1-1', '탐구하는 학교', '하늘부']], 3), table([['1-2', '자라는 학교', '하늘부']], 3)
    extra = [p('묶음에 딸린 안내 글이다.')] if how == '아래에 글이 있음' else []
    body = [first('앞'), box('하늘부'), head, *extra, table([['1', '별빛 관찰', '담당']], 1), p('본다.'), *([table([['4', '달빛 산책', '담당']], 1), p('달을 본다.')] if how.startswith('둘') else []),
            other, table([['2', '구름 기록', '담당']], 1), p('적는다.'), box('숲부'), table([['1-3', '걷는 학교', '숲부']], 3), table([['3', '숲길 걷기', '담당']], 1), p('걷는다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    tops = [text(q) for q in Book(src).tops(0)]
    at = {n: next(i for i, s in enumerate(tops) if s.startswith(f'{n}{name}')) for n, name in ((1, '별빛'), (2, '구름'), (3, '숲길'))}
    one = f'0/{at[1]}-0/{at[1]+1}'
    more = [{'번호': '4', '이름': '달빛 산책', '부서': '하늘부', '범위': f'0/{at[1]+2}-0/{at[1]+3}', '제목묶음': '0/2'}] if how.startswith('둘') else []
    t = {'부서': [{'이름': '하늘부', '범위': f'0/1-0/{at[2]+1}'}, {'이름': '숲부', '범위': f'0/{at[2]+2}-0/{at[3]+1}'}], '고침': [{'작업': '지우기', '위치': one, '사업': '1', '왜': '그만둠'}] if how == '지움' else [], '사업': [
        {'번호': '1', '이름': '별빛 관찰', '부서': '하늘부', **({} if how == '지움' else {'새부서': '숲부', '확인': '승인'}), '범위': one, '제목묶음': '0/2'}, *more,
        {'번호': '2', '이름': '구름 기록', '부서': '하늘부', '범위': f'0/{at[2]}-0/{at[2]+1}', '제목묶음': f'0/{at[2]-1}'}, {'번호': '3', '이름': '숲길 걷기', '부서': '숲부', '범위': f'0/{at[3]}-0/{at[3]+1}', '제목묶음': f'0/{at[3]-1}'}]}
    if how == '아래에 새 사업':
        t['사업'].append({'번호': '9', '이름': '텃밭', '부서': '하늘부', '범위': ''})
        t['고침'] = [{'작업': '새 사업', '사업': '9', '위치': f'0/{at[1]+1}', '왜': '협의록', '본문': [[f'0/{at[2]-1}', '1-5 | 가꾸는 학교 | 하늘부'], [f'0/{at[1]}', '9 | 텃밭 | 담당'], [f'0/{at[1]+1}', '가꾼다.']]}]
    run(src, tmp_path, t)
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    ours = '\n'.join(text(q) for q in Book(tmp_path/'부서'/'하늘부'/'하늘부.hwpx').tops(0))
    assert ('탐구하는 학교' in ours) == left, ours
    if how not in ('지움',):
        assert '탐구하는 학교' in '\n'.join(text(q) for q in Book(tmp_path/'부서'/'숲부'/'숲부.hwpx').tops(0))          # 옮긴 곳에서는 같은 제목을 단다


def test_required_hours_of_a_topic_called_by_other_names(tmp_path):
    """부르는 말이나 띄어쓰기가 달라도 같은 주제로 견주고, 묶음 이름과 학기마다의 시간은 견주지 않는다."""
    rows_ = [['주제', '근거', '1', '2', '3', '4', '5', '6', '비고'], ['정보(SW, AI) 교육', '34시간 이상', *['']*4, '17', '17', '-실과']]+[[w, n, *'112211', note] for w, n, note in (
        ('폭력예방 및 신변보호(8)', '연 8시간 (학기당 2회 이상)', '-성폭력 및 아동학대 예방'), ('아동학대 예방(4)', '4시간 이상 (6개월에 1회 이상)', ''),
        ('사회정서교육(15)', '15시간 이상', ''), ('생명존중 및 자살예방교육(6)', '6시간 (분기별 1회 이상)', ''), ('인권 교육', '4시간 (학기당 2시간)', ''), ('장애인식 개선교육', '2시간', ''))]
    body = [first('앞'), table(rows_), p('5, 6학년 실과에 17시간 이상 SW교육을 편성한다.'), p('아동학대 예방교육을 연간 8시간 이상 한다.'), p('성폭력 및 아동학대 예방교육: 6개월에 1회 이상(연간 8시간 이상)'),
            p('사회정서교육 중심의 생명존중 교육을 연간 6차시 이상 한다.'), p('인권교육은 학기당 2시간 이상 한다.'), p('장애이해교육을 3시간 한다.')]
    out = proof.hours(Book(write(tmp_path/'글.hwpx', [body])))
    assert {w: [s.split(']')[0] for s in v] for w, _, v in out} == {'정보(SW·AI)교육': ['[0/2'], '아동학대': ['[0/3'], '장애인식': ['[0/7']}
    rows_[1][0] = '정보 교육 | 정보통신윤리 활용 교육'
    out = proof.hours(Book(write(tmp_path/'글2.hwpx', [body[:1]+[table(rows_), p('정보교육을 연간 34시간 이상 한다.')]])))
    assert out == []


def test_changes_after_the_workbook_are_not_swept_in(school, plan_pdf, tmp_path, capsys):
    """엑셀을 드린 뒤 판정을 고쳐 손으로 합쳐도, '전부 승인'은 보신 것까지만이다."""
    src, one = dump(tmp_path/'표.json', filled(school)), tmp_path/'01 하늘부.json'
    merged(src, dump(one, {'고침': [STAR, GOOD]}))
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표.xlsx')])
    merged(src, dump(one, {'고침': [STAR, {**GOOD, '바꿀': '달마다 다시 모은다.', '작업': '넣기'}]}))
    merged(src, one)                    # 한 번 더 합쳐도 아직 보신 적이 없다
    sheet.main([str(src), '--ok', '전부'])
    said = {r['바꿀']: r.get('확인', '') for r in json.loads(src.read_text(encoding='utf-8'))['고침']}
    assert said[STAR['바꿀']] == '승인' and said['달마다 다시 모은다.'] == ''
    sheet.main([str(src), str(school), str(plan_pdf), str(tmp_path/'표2.xlsx')])         # 새 엑셀을 드렸다
    sheet.main([str(src), '--ok', '전부'])
    assert {r.get('확인') for r in json.loads(src.read_text(encoding='utf-8'))['고침']} == {'승인'}


# ── 옮긴 사업을 따라 고칠 곳 ──
def moving_school(tmp_path):
    """앞쪽 총괄표, 부서 표지의 사업 목록, 묶음 제목이 있는 계획서. 하늘부의 2-1-2-1을 숲부로 옮기고 새 사업 하나를 바다부에 넣는다."""
    def title(code, name):
        return table([[code, name, '담당']], 1)

    def group(codes, names, dept):
        lines = [''.join(p(s, 3) for s in v) for v in (codes, names)]
        return table([[*lines, dept]], 3)

    def listing(*rows, spans=None):
        return table([['정책 방향', '과제', '교육 활동', '담당자'], *rows], spans=spans)

    front = table([['과제', '사업', '부서'], ['1-1-1. 책 읽는 학교', '1-1-1-1. 별빛 관찰', '하늘부'], [None, '1-1-1-2. 구름 기록하기', '하늘부'], ['2-1-1. 걷는 학교', '2-1-1-1. 숲길 걷기', '숲부'],
                   ['2-1-2. 듣는 학교', '2-1-2-1. 새소리 듣기', '하늘부'], ['2-1-3. 지키는 학교', '2-1-3-1. 물 아껴 쓰기', '바다부']], spans={(1, 0): 2})
    body = [first('앞'), front,                                                                                                                           # 0, 1
            box('하늘부'), listing(['1-1. 자라는 배움', '1-1-1. 책 읽는 학교', p('▸별빛 관찰')+p('▸구름 기록하기')+p('- 달마다 한 번'), '○○○'], ['2-1. 함께 하는 배움', '2-1-2. 듣는 학교', '▸새소리 듣기', '○○○']),     # 2, 3
            group(('1-1', '1-1-1'), ('자라는 배움', '책 읽는 학교'), '하늘부'), title('1-1-1-1', '별빛 관찰'), p('별을 본다.'), title('1-1-1-2', '구름 기록하기'), p('구름을 적는다.'),        # 4..8
            group(('2-1', '2-1-2'), ('함께 하는 배움', '듣는 학교'), '하늘부'), title('2-1-2-1', '새소리 듣기'), p('새소리를 듣는다.'),                                             # 9..11
            box('숲부'), listing(['2-1. 함께 하는 배움', '2-1-1. 걷는 학교', '▸숲길 걷기', '○○○']), group(('2-1', '2-1-1'), ('함께 하는 배움', '걷는 학교'), '숲부'), title('2-1-1-1', '숲길 걷기'), p('숲을 걷는다.'),       # 12..16
            box('바다부'), listing(['2-1. 함께 하는 배움', '2-1-3. 지키는 학교', '▸물 아껴 쓰기', '○○○']), group(('2-1', '2-1-3'), ('함께 하는 배움', '지키는 학교'), '바다부'), title('2-1-3-1', '물 아껴 쓰기'), p('물을 아낀다.'), p('부록', 2)]     # 17..22
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/2-0/11'}, {'이름': '숲부', '범위': '0/12-0/16'}, {'이름': '바다부', '범위': '0/17-0/21'}], '정할것': [], '살필것': [], '사업': [
        {'번호': '1-1-1-1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/5-0/6', '제목묶음': '0/4', '판정': '그대로'}, {'번호': '1-1-1-2', '이름': '구름 기록하기', '부서': '하늘부', '범위': '0/7-0/8', '제목묶음': '0/4', '판정': '그대로'},
        {'번호': '2-1-2-1', '이름': '새소리 듣기', '부서': '하늘부', '범위': '0/10-0/11', '제목묶음': '0/9', '판정': '옮기기', '새부서': '숲부', '이유': '협의록'},
        {'번호': '2-1-1-1', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/15-0/16', '제목묶음': '0/14', '판정': '그대로'}, {'번호': '2-1-3-1', '이름': '물 아껴 쓰기', '부서': '바다부', '범위': '0/20-0/21', '제목묶음': '0/19', '판정': '그대로'},
        {'번호': '2-1-3-2', '이름': '텃밭 가꾸기', '부서': '바다부', '범위': '', '판정': '새로 넣기', '이유': '협의록'}],
        '고침': [{'순번': 1, '작업': '새 사업', '사업': '2-1-3-2', '위치': '0/21', '갈래': '학교', '왜': '협의록', '본문': [['0/20', '2-1-3-2 | 텃밭 가꾸기 | 담당'], ['0/21', '텃밭을 가꾼다.']]}]}
    return src, t


def followed(src, t, tmp_path, name='따라 고치기.json'):
    import follow
    follow.main([str(dump(tmp_path/'표.json', t)), str(src), str(tmp_path/'판정'/name)])
    return json.loads((tmp_path/'판정'/name).read_text(encoding='utf-8'))['고침']


def test_what_follows_a_moved_program_is_written_down(tmp_path, capsys):
    """부서를 옮기면 앞쪽 총괄표의 부서 칸, 두 부서 표지의 목록이 함께 바뀐다. 새 사업은 총괄표와 표지에 줄을 넣는다."""
    src, t = moving_school(tmp_path)
    rows = followed(src, t, tmp_path)
    assert {(r['작업'], r['위치'], r['바꿀']) for r in rows} == {
        ('칸', '0/1#0:4,2', '숲부'), ('행 지우기', '0/3#0:2', ''), ('행 넣기', '0/13#0:1', '2-1. 함께 하는 배움 | 2-1-2. 듣는 학교 | ▸새소리 듣기 | '),
        ('행 넣기', '0/1#0:5', '2-1-3. 지키는 학교 | 2-1-3-2. 텃밭 가꾸기 | 바다부'), ('행 넣기', '0/18#0:1', '2-1. 함께 하는 배움 | 2-1-3. 지키는 학교 | ▸텃밭 가꾸기 | ')}
    assert all(r['갈래'] == '옮김' and r['따라'] in ('2-1-2-1→숲부', '2-1-3-2→바다부') for r in rows) and '직접 볼 곳' not in capsys.readouterr().out
    book, record = run(src, tmp_path, {**t, '고침': t['고침']+rows})
    import review
    assert not review.uncovered(t, record, book) and record['고침']


def test_a_line_leaves_a_cell_that_lists_several_programs(tmp_path):
    """한 칸에 여러 사업이 적혔으면 그 줄과 거기 딸린 줄만 뺀다."""
    src, t = moving_school(tmp_path)
    t['사업'][2] |= {'판정': '그대로', '새부서': ''}
    t['사업'][1] |= {'판정': '옮기기', '새부서': '숲부', '이유': '협의록'}
    rows = {r['위치']: r for r in followed(src, t, tmp_path) if r['따라'] == '1-1-1-2→숲부'}
    assert rows['0/3#0:1,2']['작업'] == '칸' and rows['0/3#0:1,2']['바꿀'] == '▸별빛 관찰' and rows['0/1#0:2,2']['바꿀'] == '숲부'


def test_cells_already_fixed_are_left_alone(tmp_path, capsys):
    src, t = moving_school(tmp_path)
    t['고침'] += [{'순번': 2, '작업': '칸', '사업': '', '위치': '0/1#0:4,2', '바꿀': '숲부', '갈래': '옮김', '왜': '옮김'}, {'순번': 3, '작업': '바꾸기', '사업': '', '위치': '0/3#0:2,1', '지금': '듣는 학교', '바꿀': '귀 기울이는 학교', '갈래': '이름', '왜': '이름'}]
    rows = followed(src, t, tmp_path)
    assert not {'0/1#0:4,2', '0/3#0:2'} & {r['위치'] for r in rows}
    assert '고침 3이(가) 있습니다' in capsys.readouterr().out


def test_a_refused_move_takes_its_followers_along(tmp_path):
    """옮기지 않기로 하시면, 따라 고치기로 한 것도 함께 뺄지 여쭌다."""
    src, t = moving_school(tmp_path)
    rows = followed(src, t, tmp_path)
    t['고침'] += [{**r, '순번': n} for n, r in enumerate(rows, 2)]
    assert not sheet.after_refusal(t)
    t['사업'][2]['확인'] = '제외'
    said = sheet.after_refusal(t)
    ours = [str(r['순번']) for r in t['고침'] if '2-1-2-1' in str(r.get('따라'))]
    assert len(said) == 1 and said[0].startswith(f"고침 {', '.join(ours)}:") and '새소리 듣기(옮기거나 합치거나 넣지 않기로 하심)' in said[0]
    t['사업'][2]['확인'] = ''
    for r in t['고침'][1:]:
        r['확인'] = '승인'          # 따라 고친 것만 승인하시고 옮기는 것은 비워 두셨다
    assert '새소리 듣기(아직 승인하지 않으심)' in ' '.join(sheet.after_refusal(t))
    t['고침'][0]['확인'] = t['사업'][2]['확인'] = '승인'
    assert not sheet.after_refusal(t)


@pytest.mark.parametrize('numbered', [True, False])
def test_numbers_are_closed_up_when_each_department_counts_from_one(tmp_path, numbered):
    """번호를 부서마다 1부터 매긴 계획서에서 하나를 옮기고 하나를 합치면, 제목과 목록의 번호가 다시 이어진다. 번호가 제목에 없는 계획서면 목록의 번호만 잇는다."""
    def title(n, name):
        return table([[str(n), name, '담당']], 1) if numbered else table([[name, '담당']], 1)

    def listing(task, *names):
        rows = [[task if k == 0 else None, f'{k+1}.', n, '○○○', '3'] for k, n in enumerate(names)]
        return table([['과제명', '번호', '실행 방법', '담당자', '쪽'], *rows], spans={(1, 0): len(names)})

    sky, wood = ['별빛 관찰', '구름 기록하기', '새소리 듣기', '비의 양 재기'], ['숲길 걷기', '나무 이름표']
    body = [first('앞'), box('하늘부'), listing('자라는 학교', *sky), *(x for n, s in enumerate(sky, 1) for x in (title(n, s), p(f'{s}를 한다.'))),
            box('숲부'), listing('걷는 학교', *wood), *(x for n, s in enumerate(wood, 1) for x in (title(n, s), p(f'{s}를 한다.'))), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/10'}, {'이름': '숲부', '범위': '0/11-0/16'}], '정할것': [], '살필것': [], '사업': [
        *({'번호': f'하늘부 {n}', '이름': s, '부서': '하늘부', '범위': f'0/{1+2*n}-0/{2+2*n}', '판정': '그대로'} for n, s in enumerate(sky, 1)),
        *({'번호': f'숲부 {n}', '이름': s, '부서': '숲부', '범위': f'0/{11+2*n}-0/{12+2*n}', '판정': '그대로'} for n, s in enumerate(wood, 1))],
        '고침': [{'순번': 1, '작업': '지우기', '사업': '하늘부 3', '위치': '0/7-0/8', '갈래': '학교', '왜': '구름 기록하기에 합친다'}]}
    t['사업'][0] |= {'판정': '옮기기', '새부서': '숲부', '이유': '협의록'}
    t['사업'][2] |= {'판정': '합치기', '이유': '같은 일'}
    rows = followed(src, t, tmp_path)
    count = {(r['작업'], r['위치']): r['바꿀'] for r in rows}
    lists = {('행 지우기', '0/2#0:1'): '', ('행 지우기', '0/2#0:3'): '', ('행 넣기', '0/12#0:2'): '자라는 학교 | 3. | 별빛 관찰 |  | ', ('칸', '0/2#0:2,1'): '1.', ('칸', '0/2#0:4,1'): '2.'}
    assert count == lists | ({('칸', '0/3#0:0,0'): '3', ('칸', '0/5#0:0,0'): '1', ('칸', '0/9#0:0,0'): '2'} if numbered else {})
    book, _ = run(src, tmp_path, {**t, '고침': t['고침']+rows})
    said = [cell_text(tc, ' ') for q in book.tops(0) for tbl in outer_tables(q) if len(tbl.findall(P+'tr')) > 1 for tr in tbl.findall(P+'tr') for tc in tr.findall(P+'tc')]
    assert said == ['과제명', '번호', '실행 방법', '담당자', '쪽', '자라는 학교', '1.', '구름 기록하기', '○○○', '3', '2.', '비의 양 재기', '○○○', '3',
                    '과제명', '번호', '실행 방법', '담당자', '쪽', '걷는 학교', '1.', '숲길 걷기', '○○○', '3', '2.', '나무 이름표', '○○○', '3', '자라는 학교', '3.', '별빛 관찰', '', '']


def test_nothing_to_follow_stops(tmp_path):
    src, t = moving_school(tmp_path)
    t['사업'] = t['사업'][:5]
    t['사업'][2] |= {'판정': '그대로', '새부서': ''}
    with pytest.raises(Problem, match='옮기거나 합치거나 새로 넣은 사업이 없습니다'):
        followed(src, {**t, '고침': []}, tmp_path)


# ── 8회전 채점에서 나온 확인 ──
def test_duties_that_vanish_are_told(tmp_path):
    """지우거나 바꾼 글의 의무 시간이 다른 곳에 남아 있지 않으면 알린다. 시간을 고친 것은 사라진 것이 아니다."""
    import review
    after = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('별빛안전교육을 연 2회 이상 한다.'), table([['구름안전교육', '3시간 이상'], ['비 교육', '1회']])]]))
    gone = {n: [(s, s)] for n, s in ((1, '교직원 별빛안전교육을 1시간 이상 한다.'), (2, '구름안전교육을 3시간 이상 한다.'), (3, '별빛을 본다.'), (4, '별빛안전교육 15시간 이상'), (5, '숲안전교육을 연 4회 이상 한다'))}
    rows = [(1, {'작업': '지우기'}), (2, {'작업': '지우기'}), (3, {'작업': '지우기'}), (4, {'작업': '바꾸기', '지금': '별빛안전교육 15시간 이상', '바꿀': '별빛안전교육 17시간 이상'}),
            (5, {'작업': '바꾸기', '지금': '숲안전교육을 연 4회 이상 한다', '바꿀': '숲안전교육을 한다'})]
    (said,), _ = review.vanished_duties(gone, rows, after)
    assert '2건' in said and '고침 1: 1시간' in said and '고침 5: 4회' in said


def test_words_of_the_source_are_kept(tmp_path):
    """권장을 필수로 바꿔 적거나, 원문을 문장 중간에서 끊거나, 부탁하는 말을 본문에 적으면 알린다."""
    import review
    assert '1' in review.must_or_may([(1, {'작업': '참고', '원문': '7시간 이상 편성 권장', '바꿀': '7시간을 필수로 한다.'}), (2, {'작업': '참고', '원문': '7시간 이상 편성 권장', '바꿀': '7시간을 권한다.'})])[0]
    pages = sheet.Pages(['', '', ''])
    pages.items = [(3, '학생 건강검진을 건강보험공단에 위탁하여 실시'), (3, '가을 하늘의 별빛 관찰을 학급마다 운영')]
    rows = [(n, {'작업': '바꾸기', '쪽': '3', '원문': s}) for n, s in enumerate(('학생 건강검진을 건강보험공단에', '학생 건강검진을 건강보험공단에 위탁하여 실시', '가을 하늘의 별빛 관찰을 학급마다', '가을 하늘의 별빛 관찰을 학급마'), 1)]
    said = review.cut_quotes(rows, pages)[0]
    assert '고침 1' in said and '위탁하여 실시' in said and '고침 4' in said and '고침 2' not in said and '고침 3' not in said
    assert "1('담당이 적는다')" in review.notes_in_text([(1, {'작업': '행 넣기', '바꿀': '방학 | 담당이 적는다'}), (2, {'작업': '메모', '바꿀': '담당이 적는다'}), (3, {'작업': '넣기', '바꿀': '담당 부서에서 정한다'})])[0]


def test_same_row_in_another_table_is_told(tmp_path):
    """앞장과 부서 계획에 같은 시수표가 있으면 한쪽만 고친 것을 알린다. 표 안의 표도 본다."""
    import review
    row = ['4학년', '3×8=32', '영어(2×8=16)']
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['학년', '시수', '과목'], row]), table([[tbl([['학년', '시수', '과목'], row]) and p(raw=tbl([['학년', '시수', '과목'], row])), '설명']])]]))
    fix = {'순번': 5, '작업': '바꾸기', '위치': '0/2#0.0:1,1', '지금': '=32', '바꿀': '=24', '갈래': '오류'}
    assert '고침 5 [0/2#0.0:1] = [0/1#0:1]' in review.twin_rows({'고침': [fix]}, book)[0]
    assert not review.twin_rows({'고침': [fix, {**fix, '순번': 6, '위치': '0/1#0:1,1'}]}, book)


def test_a_line_between_a_pair_is_told(tmp_path):
    import review
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('· 학생 : 한 번'), p('· 교직원 : 두 번'), p('끝')]]))
    rows = [(1, {'작업': '넣기', '위치': '0/1', '바꿀': '코피가 나면 보건실로 온다'}), (2, {'작업': '넣기', '위치': '0/2', '바꿀': '코피가 나면 보건실로 온다'}), (3, {'작업': '넣기', '위치': '0/1', '바꿀': '· 학부모 : 한 번'})]
    said = review.splits_pair(rows, book)
    assert '1건' in said[0] and '고침 1' in said[0]


def test_an_unused_duty_shows_where_the_plan_has_it(tmp_path):
    import review
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['8', '인성교육', '교원', '1시간 이상'], ['9', '별빛교육', '교원', '2시간']])]]))
    pages = sheet.Pages([''])
    pages.dues = [(1, '교원의 인성교육 연수 이수(연간 1시간 이상)'), (1, '별빛교육을 연 3회 이상 운영')]
    said = review.unused_dues({'사업': [{'과제': ['1-1-1']}], '고침': []}, pages, {'1-1-1': (1, 1)}, sheet.OTHER_SCHOOLS, book)[0]
    assert '1시간 이상) ← 계획서 [0/1#0:0] 8 | 인성교육 | 교원 | 1시간 이상' in said and '3회 이상 운영 ←' not in said


def test_warnings_already_shown_are_shortened(capsys):
    import zlib
    old, new = '오래된 알림 '*20, '새 알림 '*20
    sheet.show('살펴볼 것', [old, new], 60, {zlib.crc32(old.encode())})
    out = capsys.readouterr().out
    assert out.index('새 알림') < out.index('오래된') and new in out and old not in out and '1건은 앞서 보인 것' in out


def test_a_number_cell_is_named_by_its_row_and_column(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), table([['주제', '3학년', '4학년'], ['사회정서교육', '6', '6'], [None, '7', '8']], spans={(1, 0): 2})]]))
    assert sheet.place_words(book, '0/1#0:2,2') == '표 · 사회정서교육 · 4학년' and sheet.place_words(book, '0/1#0:1,0') == '표 · 사회정서교육 | 6 | 6' and sheet.place_words(book, '0/1#0').startswith('표')


def test_a_row_below_the_heading_looks_like_the_rows(tmp_path):
    """제목 행 바로 아래에 넣은 행이 제목 행의 바탕색과 글자 크기를 따라가면 제목이 두 줄로 보인다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), table([[p('과제', 2), p('사업', 2)], [p('걷기', 0), p('숲길', 0)]])]])
    out, _ = run(src, tmp_path, {'부서': [], '사업': [], '고침': [{'작업': '행 넣기', '위치': '0/1#0:0', '바꿀': '보기 | 별빛'}, {'작업': '행 넣기', '위치': '0/1#0:1', '바꿀': '듣기 | 새소리'}]})
    rows_ = [[(cell_text(tc), {r.get('charPrIDRef') for r in tc.iter(P+'run')}) for tc in tr.findall(P+'tc')] for tr in outer_tables(out.tops(0)[1])[0].findall(P+'tr')]
    marked = rows_[3][0][1]             # 본문 행을 본떠 색만 칠한 모양
    assert [r[0][0] for r in rows_] == ['과제', '보기', '걷기', '듣기'] and rows_[1][0][1] == marked != rows_[0][0][1]


def test_a_merged_program_is_told_to_its_own_department(tmp_path):
    """합쳐서 없어진 사업은 원래 맡던 부서의 안내문과 엑셀에 적고, 그 결정도 그 부서에 싣는다. 글상자로 된 제목도 새 번호를 읽는다."""
    def title(n, name):
        return p(raw=''.join(f'<hp:rect><hp:drawText><hp:subList>{p(s, 1)}</hp:subList></hp:drawText></hp:rect>' for s in (n, name)))

    body = [first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), title('2', '위기 학생을 함께 돕는 별빛 상담 운영 체계'), p('살핀다.'), p('목적이 같다.'), title('3', '구름 기록'), p('적는다.'), box('숲부'), title('1', '숲길 걷기'), p('걷는다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    row = {'왜': '같은 일', '갈래': '학교', '쪽': ''}
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/8'}, {'이름': '숲부', '범위': '0/9-0/11'}], '사업': [
        {'번호': '하늘부 1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/2-0/3', '판정': '그대로'}, {'번호': '하늘부 2', '이름': '위기 학생을 함께 돕는 별빛 상담 운영 체계', '부서': '하늘부', '범위': '0/4-0/6', '판정': '합치기', '이유': '목적이 같다'},
        {'번호': '하늘부 3', '이름': '구름 기록', '부서': '하늘부', '범위': '0/7-0/8', '판정': '그대로'}, {'번호': '숲부 1', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/10-0/11', '판정': '그대로'}],
        '고침': [{**row, '작업': '옮기기', '사업': '하늘부 2', '위치': '0/5', '뒤에': '0/3'}, {**row, '작업': '지우기', '사업': '하늘부 2', '위치': '0/4-0/6'}, {**row, '작업': '바꾸기', '사업': '하늘부 3', '위치': '0/7', '지금': '3', '바꿀': '2', '갈래': '옮김'}],
        '정할것': [{'순번': 1, '물음': '위기 학생을 함께 돕는 상담을 별빛 관찰에 합칠까요? 숲부와 이름이 헷갈립니다.', '추천': '합친다', '이유': '목적이 같다', '부서': '', '답': '추천대로'}]}
    _, record = run(src, tmp_path, t)
    assert [(x['번호'], x['받은사업']) for x in record['합친사업']] == [('하늘부 2', ['하늘부 1'])] and next(x for x in record['사업'] if x['번호'] == '하늘부 3')['새번호'] == '2'
    split.main([str(tmp_path/'결과.hwpx'), str(tmp_path/'부서')])
    note = (tmp_path/'부서'/'하늘부'/'안내.txt').read_text(encoding='utf-8-sig')
    assert '합치거나 뺀 사업 1개(위기 학생을 함께 돕는 별빛 상담 운영 체계→하늘부 1 별빛 관찰)' in note
    wb = load_workbook(tmp_path/'부서'/'하늘부'/'바뀐 내용.xlsx')
    cells = {ws.title: [[str(v or '') for v in r] for r in ws.iter_rows(values_only=True)] for ws in wb}
    assert ['하늘부 2', '위기 학생을 함께 돕는 별빛 상담 운영 체계', '하늘부 1 별빛 관찰에 합침'] in [r[:3] for r in cells['우리 부서 사업']] and ['2(전에는 하늘부 3)', '구름 기록'] in [r[:2] for r in cells['우리 부서 사업']]
    assert any(r[0] == '합침' for r in cells['옮긴 사업']) and any('위기 학생을' in r[1] for r in cells['확인할 것'])
    assert '합치거나' not in (tmp_path/'부서'/'숲부'/'안내.txt').read_text(encoding='utf-8-sig')


def test_two_programs_copied_together_under_a_group_title_are_both_counted(tmp_path):
    """앞장의 특색사업 둘을 한꺼번에 베끼면, 첫 제목이 더 큰 묶음 제목과 한 문단에 있어도 사업 둘로 센다."""
    def title(code, name):
        return table([[code, name, '담당']], 1)

    both = p(raw=tbl([['2-1', '함께 하는 배움', '하늘부']], 3)+tbl([['2-1-8-1', '생각 키움 독서', '담당']], 1))
    body = [first('앞'), both, p('책을 읽는다.'), title('2-1-8-2', '도서관 운영'), p('도서관을 연다.'), box('하늘부'), title('1-1-1-1', '별빛 관찰'), p('본다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/5-0/7'}], '정할것': [], '사업': [{'번호': '1-1-1-1', '이름': '별빛 관찰', '부서': '하늘부', '범위': '0/6-0/7'}],
         '고침': [{'작업': '베끼기', '사업': '', '위치': '0/1-0/4', '뒤에': '0/7', '왜': '앞장에만 있다', '갈래': '학교', '쪽': ''}]}
    _, record = run(src, tmp_path, t)
    assert [x['번호'] for x in record['사업'] if x.get('들여옴')] == ['2-1-8-1', '2-1-8-2']


def test_a_merged_program_leaves_the_front_table(tmp_path):
    """합친 사업은 앞쪽 총괄표와 부서 표지에서 줄을 뺀다. 지우기 고침의 사업 칸이 비었어도 안다."""
    src, t = moving_school(tmp_path)
    t['사업'][2] |= {'판정': '합치기', '새부서': '', '이유': '같은 일'}
    t['고침'] += [{'순번': 2, '작업': '지우기', '사업': '', '위치': '0/9-0/11', '갈래': '학교', '왜': '숲길 걷기에 합친다'}]
    rows = {(r['작업'], r['위치']) for r in followed(src, t, tmp_path) if r['따라'] == '2-1-2-1→합침'}
    assert rows == {('행 지우기', '0/1#0:4'), ('행 지우기', '0/3#0:2')}


def test_a_program_moved_by_hand_is_followed_too(tmp_path):
    """새부서 칸 대신 '옮기기' 고침으로 옮긴 사업도 놓인 자리를 보고 따라간다."""
    src, t = moving_school(tmp_path)
    t['사업'][2] |= {'판정': '고치기', '새부서': ''}
    t['고침'] += [{'순번': 2, '작업': '옮기기', '사업': '2-1-2-1', '위치': '0/9-0/11', '뒤에': '0/16', '갈래': '옮김', '왜': '협의록'}]
    rows = {(r['작업'], r['위치'], r['바꿀']) for r in followed(src, t, tmp_path) if r['따라'] == '2-1-2-1→숲부'}
    assert {('칸', '0/1#0:4,2', '숲부'), ('행 지우기', '0/3#0:2', '')} <= rows and any(w == '행 넣기' and at == '0/13#0:1' for w, at, _ in rows)


def test_a_table_with_short_department_names(tmp_path, capsys):
    """앞쪽 표에서 '하늘', '숲'처럼 줄여 적었으면 다른 줄에서 부르는 말을 배워 맞춘다. 모르면 알려 준다."""
    src, t = moving_school(tmp_path)
    body = Book(src)
    for tc in body.tops(0)[1].iter(P+'tc'):
        for q in tc.iter(P+'t'):
            q.text = {'하늘부': '하늘', '숲부': '숲길', '바다부': '바다'}.get(q.text, q.text)
    t['부서'][1]['이름'], t['사업'][3]['부서'], t['사업'][2]['새부서'] = ['숲길부']*3
    for q in body.tops(0)[12].iter(P+'t'):
        q.text = '숲길부'
    other = tmp_path/'줄임.hwpx'
    body.save(other)
    rows = {r['위치']: r['바꿀'] for r in followed(other, t, tmp_path) if r['따라'] == '2-1-2-1→숲길부'}
    assert rows['0/1#0:4,2'] == '숲길'


def test_numbers_that_do_not_run_on_are_left_to_people(tmp_path, capsys):
    """부서 안의 번호가 원래 건너뛰었으면 새로 매기지 않고 알린다."""
    def title(n, name):
        return table([[str(n), name, '담당']], 1)

    body = [first('앞'), box('하늘부'), title(1, '별빛 관찰'), p('본다.'), title(3, '구름 기록하기'), p('적는다.'), title(4, '비의 양 재기'), p('잰다.'), box('숲부'), title(1, '숲길 걷기'), p('걷는다.'), title(2, '나무 이름표'), p('단다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/7'}, {'이름': '숲부', '범위': '0/8-0/12'}], '정할것': [], '고침': [], '사업': [
        {'번호': f'{dept} {n}', '이름': name, '부서': dept, '범위': f'0/{i}-0/{i+1}', '판정': '그대로'} for dept, n, name, i in (('하늘부', 1, '별빛 관찰', 2), ('하늘부', 3, '구름 기록하기', 4), ('하늘부', 4, '비의 양 재기', 6), ('숲부', 1, '숲길 걷기', 9), ('숲부', 2, '나무 이름표', 11))]}
    t['사업'][0] |= {'판정': '옮기기', '새부서': '숲부', '이유': '협의록'}
    rows = followed(src, t, tmp_path)
    assert [(r['위치'], r['바꿀']) for r in rows] == [('0/2#0:0,0', '3')] and '하늘부의 사업 번호가 1부터 차례로 이어지지 않아' in capsys.readouterr().out


def test_a_new_program_finds_its_seat_in_one_table_for_all_directions(tmp_path):
    """정책방향이 넷인 사업을 표 하나에 모두 적은 총괄표에서도, 번호가 바로 앞인 줄 아래에 새 사업을 넣는다."""
    def title(code, name):
        return table([[code, name, '담당']], 1)

    codes = [('1-1-1-1', '별빛 관찰'), ('2-1-1-1', '숲길 걷기'), ('2-1-1-2', '새소리 듣기'), ('3-1-1-1', '물 아껴 쓰기'), ('4-1-1-1', '텃밭 가꾸기'), ('4-1-1-2', '단풍 그리기')]
    front = table([['과제', '사업', '부서']]+[[f'{c[:5]}. 과제 {c[0]}', f'{c}. {n}', '하늘부'] for c, n in codes])
    body = [first('앞'), front, box('하늘부'), *(x for c, n in codes for x in (title(c, n), p(f'{n}를 한다.'))), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': f'0/2-0/{2+2*len(codes)}'}], '정할것': [], '살필것': [], '사업': [
        *({'번호': c, '이름': n, '부서': '하늘부', '범위': f'0/{3+2*k}-0/{4+2*k}', '판정': '그대로'} for k, (c, n) in enumerate(codes)), {'번호': '3-1-1-2', '이름': '바람 듣기', '부서': '하늘부', '범위': '', '판정': '새로 넣기'}],
        '고침': [{'순번': 1, '작업': '새 사업', '사업': '3-1-1-2', '위치': '0/10', '갈래': '학교', '왜': '협의록', '본문': [['0/9', '3-1-1-2 | 바람 듣기 | 담당'], ['0/10', '바람을 듣는다.']]}]}
    assert [(r['위치'], r['바꿀']) for r in followed(src, t, tmp_path)] == [('0/1#0:4', '3-1-1. 과제 3 | 3-1-1-2. 바람 듣기 | 하늘부')]


def test_a_row_that_lists_two_programs_is_left_to_people(tmp_path, capsys):
    """표지 목록 한 행에 두 사업이 나란히 적혔으면, 하나를 옮길 때 행을 지우지 않고 알린다."""
    src, t = moving_school(tmp_path)
    book = Book(src)
    grid = cells_of(outer_tables(book.tops(0)[3])[0])
    for at, words in (((2, 2), '▸별빛 관찰'), ((2, 3), '▸새소리 듣기')):
        next(grid[at].iter(P+'t')).text = words
    other = tmp_path/'나란히.hwpx'
    book.save(other)
    rows = followed(other, t, tmp_path)
    assert not any(r['작업'] == '행 지우기' for r in rows) and '한 행에 남는 사업이 함께 적혀 있습니다' in capsys.readouterr().out


def test_padded_numbers_and_page_numbers(tmp_path):
    """'03.'처럼 적은 번호는 자릿수를 지키고, 쪽 칸의 같은 수는 건드리지 않는다."""
    from follow import renumbered
    assert [renumbered(*v) for v in (('03.', '3', 2), ('9)', '9', 10), ('09', '9', 10), ('3. 구름', '3', 2))] == ['02.', '10)', '10', '2. 구름']
    names = ['별빛 관찰', '구름 기록하기', '새소리 듣기']
    listing = table([['쪽', '번호', '실행 방법'], *([str(k), f'0{k}', n] for k, n in enumerate(names, 1))])
    body = [first('앞'), box('하늘부'), listing, *(x for k, n in enumerate(names, 1) for x in (table([[f'0{k}', n, '담당']], 1), p('한다.'))), box('숲부'), table([['01', '숲길 걷기', '담당']], 1), p('걷는다.'), table([['02', '물 아껴 쓰기', '담당']], 1), p('아낀다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    t = {'부서': [{'이름': '하늘부', '범위': '0/1-0/8'}, {'이름': '숲부', '범위': '0/9-0/13'}], '정할것': [], '고침': [], '사업': [
        *({'번호': f'하늘부 {k}', '이름': n, '부서': '하늘부', '범위': f'0/{1+2*k}-0/{2+2*k}', '판정': '그대로'} for k, n in enumerate(names, 1)),
        {'번호': '숲부 1', '이름': '숲길 걷기', '부서': '숲부', '범위': '0/10-0/11', '판정': '그대로'}, {'번호': '숲부 2', '이름': '물 아껴 쓰기', '부서': '숲부', '범위': '0/12-0/13', '판정': '그대로'}]}
    t['사업'][0] |= {'판정': '옮기기', '새부서': '숲부', '이유': '협의록'}
    rows = {r['위치']: r['바꿀'] for r in followed(src, t, tmp_path) if r['작업'] == '칸'}
    assert rows == {'0/3#0:0,0': '03', '0/5#0:0,0': '01', '0/7#0:0,0': '02', '0/2#0:2,1': '01', '0/2#0:3,1': '02'}


def test_lines_wrapped_by_the_pdf_are_joined():
    """칸이 모자라 저절로 바뀐 줄(끝에 빈칸이 남는다)은 잇고, 새 항목과 제목, 숫자로 이어지는 줄은 잇지 않는다."""
    import review
    page = ('–\t각급학교 학생 건강검진을 건강보험공단에 \n위탁하여\xa0실시\n–\t보건교사 연수\xa0운영\n목표\n02\t 학생 질병 예방\xa0지원\n'
            '–\t별빛 관찰을 학급마다 해마다 두 번 운영하고 1-1-3 \n2027 서울교육 주요업무\n짧은 줄 \n다음 줄\n–\t구름 기록을 모든 학년이 함께 하도록 안내하는 \n– 다른 항목')
    assert review.unwrap(page).split('\n') == [
        '–\t각급학교 학생 건강검진을 건강보험공단에 위탁하여\xa0실시', '–\t보건교사 연수\xa0운영', '목표', '02\t 학생 질병 예방\xa0지원', '–\t별빛 관찰을 학급마다 해마다 두 번 운영하고 1-1-3',
        '2027 서울교육 주요업무', '짧은 줄', '다음 줄', '–\t구름 기록을 모든 학년이 함께 하도록 안내하는', '– 다른 항목']


def test_followers_of_an_older_decision_are_told(tmp_path):
    """따라 고치기를 뽑은 뒤 옮길 부서를 바꾸면, 예전 부서에 맞춘 고침이 남은 것을 알린다."""
    src, t = moving_school(tmp_path)
    t['고침'] += [{**r, '순번': n} for n, r in enumerate(followed(src, t, tmp_path), 2)]
    assert not sheet.after_refusal(t)
    t['사업'][2]['새부서'] = '바다부'
    said = sheet.after_refusal(t)
    assert len(said) == 1 and '새소리 듣기(숲부에서 바다부(으)로 바뀜)' in said[0] and 'follow.py' in said[0]


@pytest.mark.parametrize('down, high, want', [(1220, 40000, [(27000, 41220, 660)]), (1220, 45000, [(27000, 41000, 0), (0, 5220, 660)]), (0, 40000, [(27000, 1100, 660)]), (4294966296, 40000, [(27000, 1100, 660)])])
def test_a_table_under_words_in_one_paragraph_takes_its_height(tmp_path, down, high, want):
    """'다. 세부실천계획'과 그 아래의 표가 한 문단에 들었으면 표 끝까지가 그 문단의 높이다. 세지 않으면 표지가 두 쪽이 되어도 모른다. 글 위에 놓인 표는 세지 않는다."""
    import lines as laid
    box_ = tbl([['정책 방향', '교육 활동']]).replace('<hp:tbl id="1"', '<hp:tbl id="1" textWrap="TOP_AND_BOTTOM"').replace('<hp:inMargin', f'<hp:pos treatAsChar="0" vertRelTo="PARA" vertOffset="{down}"/><hp:inMargin', 1).replace('height="1000"/><hp:pos', f'height="{high}"/><hp:pos')
    src = write(tmp_path/'글.hwpx', [[first('앞'), p(raw=f'<hp:t>다. 세부실천계획</hp:t>{box_}'), p('다음 사업')]])
    book = Book(src)
    _, q, after = book.tops(0)
    for one, top, size, gap in ((q, 27000, 1100, 660), (after, 0, 1100, 660)):
        seg = one.find(P+'linesegarray/'+P+'lineseg')
        for k, v in dict(vertpos=top, vertsize=size, spacing=gap).items():
            seg.set(k, str(v))
    after.set('pageBreak', '1')
    page = next(book.sections[0].iter(P+'pagePr'))
    page.set('height', '68000')
    full, spots = laid.placed(book.sections[0])
    assert full == 68000 and spots[1] == want


@pytest.mark.parametrize('after, held, want', [
    (27660, False, [(5000, 63000, 0), (0, 27000, 660)]),           # 표의 나머지가 커서 이어지는 글이 표 윗변보다 아래에 있다. 같은 쪽으로 보면 안 된다
    (0, True, [(27000, 41000, 0), (0, 4000, 660)]),                # 다음 사업이 쪽 나눔으로 시작한다
    (0, False, [(27000, 41000, 0), (0, 4000, 660)]),               # 다음 글이 저절로 새 쪽에서 시작한다
    (5000, False, [(27000, 41000, 0), (0, 4340, 660)])])           # 표의 나머지 바로 아래에 이어진다
def test_a_split_table_is_measured_by_its_rows(tmp_path, after, held, want):
    """한글은 쪽에서 갈라진 표의 높이에 첫 쪽에 놓인 몫만 적는다. 행 높이를 더해야 몇 쪽인지 안다."""
    import lines as laid
    top = want[0][0]
    row = 5000 if top == 27000 else 10000
    words = tbl([['정책 방향', '교육 활동']]*9, height=row).replace('<hp:tbl id="1"', '<hp:tbl id="1" textWrap="TOP_AND_BOTTOM"').replace(f'height="{9*row}"/>', 'height="40700"/><hp:pos treatAsChar="0" vertRelTo="PARA" vertOffset="0"/>')
    src = write(tmp_path/'글.hwpx', [[first('앞'), p(raw=words), p('다음 글')]])
    book = Book(src)
    _, q, following = book.tops(0)
    assert outer_tables(q)[0].find(P+'sz').get('height') == '40700' and laid.tall_of(outer_tables(q)[0]) == 9*row
    for one, y in ((q, top), (following, after)):
        seg = one.find(P+'linesegarray/'+P+'lineseg')
        for k, v in dict(vertpos=y, vertsize=1100, spacing=660).items():
            seg.set(k, str(v))
    following.set('pageBreak', str(int(held)))
    next(book.sections[0].iter(P+'pagePr')).set('height', '68000')
    assert laid.placed(book.sections[0])[1][1] == want


@pytest.mark.parametrize('before, top, high, want', [
    (56000, 65600, 8000, [(57660, 7940, 0), (65600, 1100, 660)]),                                        # 표가 앞 문단과 이 줄 사이에 있다
    (50000, 9400, 25000, [(51660, 16340, 0), (0, 9400, 0), (9400, 1100, 660)]),                         # 표가 두 쪽에 걸치고 이 줄은 나머지 아래에 있다
    (50000, 9400, 93000, [(51660, 16340, 0), (0, 68000, 0), (0, 9400, 0), (9400, 1100, 660)])])         # 가운데 한 쪽을 통째로 차지했다
def test_a_line_pushed_below_its_table(tmp_path, before, top, high, want):
    """표에 밀려 문단의 줄이 표 아래에 놓이기도 한다. 표를 그 줄 아래에 또 더하면 한 쪽이 더 있는 것으로 센다."""
    import lines as laid
    words = tbl([['항목', '산출 내역']], height=high).replace('<hp:tbl id="1"', '<hp:tbl id="1" textWrap="TOP_AND_BOTTOM"').replace(f'height="{high}"/><hp:inMargin', f'height="{high}"/><hp:pos treatAsChar="0" vertRelTo="PARA" vertOffset="215"/><hp:inMargin')
    src = write(tmp_path/'글.hwpx', [[first('앞'), p('라. 소요예산'), p(raw=words), p('다음 사업')]])
    book = Book(src)
    _, over, q, following = book.tops(0)
    for one, y, size in ((over, before, 1000), (q, top, 1100), (following, 0, 1100)):
        seg = one.find(P+'linesegarray/'+P+'lineseg')
        for k, v in dict(vertpos=y, vertsize=size, spacing=660).items():
            seg.set(k, str(v))
    following.set('pageBreak', '1')
    next(book.sections[0].iter(P+'pagePr')).set('height', '68000')
    assert laid.placed(book.sections[0])[1][2] == want


def test_found_names_do_not_keep_a_document_in_memory(tmp_path):
    from hwpx import people

    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('안전부장(김하늘)')]]))
    assert people(book) == {'김하늘'} and people(book) is people(book)
    seen = weakref.ref(book)
    del book
    gc.collect()
    assert seen() is None
