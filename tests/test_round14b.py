"""열네 번째 검토에서 나온 것: 답 읽기, 초안, 옆에 적으신 말, 사라진 의무, 담당 표, 산출식, 선거일. 모두 가상 계획서다."""
import os
from pathlib import Path
import shutil
import subprocess
import sys

from openpyxl import Workbook, load_workbook
import pytest
from conftest import box, first, p, picture, table, write
from test_round10 import cell, plan, program, title

import again
import duties
import hwp
from hwpx import Book, Problem, load_json, save_json, text
import proof
import review
import table as sheet

BASE = {'갈래': '학교', '왜': '협의록에서 정했다.', '중요': '권장'}


def column(ws, name):
    return next(c.column for c in ws[1] if c.value == name)


# ── 엑셀에 적으신 확인 ──
@pytest.mark.parametrize('mark, more, want', [('제외', ['--ok', '전부'], '제외'), ('승인', [], '승인')])
def test_a_mark_on_a_retitled_copy_is_carried(tmp_path, mark, more, want):
    """앞장의 특색사업을 제목을 바꿔 실을 때도, '2-4' 시트에 적으신 확인이 옮겨진다. 엑셀을 드린 뒤에 바꿔 달 제목이 달라졌으면 다시 여쭌다."""
    body = [first('앞'), title('8', '숲속 학교', '앞장 담당'), p('숲에서 배운다.'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), p('부록', 2)]
    src = write(tmp_path/'글.hwpx', [body])
    fixes = [{'작업': '베끼기', '위치': '0/1-0/2', '뒤에': '0/5', '바꿀': '2 | 숲속 학교 | 담당 확인', '확인': ''}, {'사업': '1', '작업': '바꾸기', '위치': '0/5', '지금': '본다.', '바꿀': '함께 본다.', '확인': ''}]
    save_json(tmp_path/'표.json', plan([('하늘부', '0/3-0/5')], [program('1', '별빛 관찰', '하늘부', '0/4-0/5', 이유='협의록', 판정='고치기')], fixes))
    sheet.main([str(tmp_path/'표.json'), str(src), str(tmp_path/'표.xlsx')])
    wb = load_workbook(tmp_path/'표.xlsx')
    wb[sheet.KEPT].cell(2, column(wb[sheet.KEPT], '확인')).value = mark
    wb.save(tmp_path/'적으심.xlsx')
    t = load_json(tmp_path/'표.json')
    sheet.main([str(tmp_path/'표.json'), '--marks', str(tmp_path/'적으심.xlsx'), *more])
    assert next(r['확인'] for r in load_json(tmp_path/'표.json')['고침'] if r['작업'] == '베끼기') == want
    t['고침'][0]['바꿀'] = '3 | 숲속 학교 | 담당 확인'
    save_json(tmp_path/'표.json', t)
    sheet.main([str(tmp_path/'표.json'), '--marks', str(tmp_path/'적으심.xlsx'), '--ok', '전부'])
    assert load_json(tmp_path/'표.json')['고침'][0]['확인'] == ''


def test_the_first_workbook_asks_about_duties_first():
    """받지 못한 자료를 '나중에 정함'이라고 미리 적어 두어도, 첫 엑셀의 맨 앞은 업무분장이다. 선생님이 답하신 뒤에는 번호를 바꾸지 않는다."""
    asks = [{'물음': '받지 못한 자료는 언제 맞출까요?', '추천': '받으면 맞춘다.', '답': '나중에 정함'}, {'물음': '별빛 관찰을 할까요?', '추천': '한다.'}, {'물음': '내년 업무분장이 정해졌나요?', '추천': '올해 기준으로 둔다.'}]
    t = plan([], [], (), asks)
    sheet.numbered(t, '정할것')
    sheet.renumber(t)
    assert '업무분장' in sheet.in_turn(t)[0][1]['물음']
    t = plan([], [], (), [{**q, '답': ''} for q in asks])
    sheet.numbered(t, '정할것')
    sheet.edit(t['정할것'][1], '답', '추천대로')
    sheet.renumber(t)
    assert '업무분장' not in sheet.in_turn(t)[0][1]['물음']


# ── 답을 읽는 말 ──
CHOICE = '학교자율시간(1-1)을 1학기에 할까요, 2학기에 할까요?'
TOPIC = '주간 이름을 고운말쓰기 주간과 욕설없는 주간 가운데 어느 것으로 할까요?'
SPLIT = '학교 예산으로 할까요, 수익자 부담으로 할까요?'
MERGE = '학생 상담(1-1)과 상담실 운영(1-2)을 합칠까요?'
READ = [
    (CHOICE, '2학기에 한다.', '다름', '1학기에 합시다|1학기|네, 1학기에 합시다|1학기로 해 주세요'), (CHOICE, '2학기에 한다.', '따름', '2학기에 합시다|2학기|학교자율시간은 2학기에 합시다|1학기 말고 2학기에 합시다'),
    ('방학에도 저녁 돌봄(1-1)을 할까요?', '학기 중에만 한다.', '다름', '방학에도 합니다|네, 방학에도 합니다'), ('방학에도 저녁 돌봄(1-1)을 할까요?', '학기 중에만 한다.', '따름', '학기 중에만 합시다|저녁 돌봄은 학기 중에만 해 주세요'),
    (TOPIC, '고운말쓰기 주간으로 한다.', '다름', '욕설없는 주간으로 해 주세요|욕설없는 주간'), (TOPIC, '고운말쓰기 주간으로 한다.', '따름', '고운말쓰기 주간|고운말쓰기로 합시다'),
    (SPLIT, '학교 예산으로 한다.', '다름', '수익자 부담으로 합니다'), (SPLIT, '학교 예산으로 한다.', '따름', '학교 예산으로 해 주세요'),
    ('대면으로 할까요, 비대면으로 할까요?', '비대면으로 한다.', '다름', '대면으로 합시다'), ('숲부가 맡을까요, 하늘부가 맡을까요?', '하늘부가 맡는다.', '다름', '숲부가 맡아 주세요'),
    (MERGE, '합치지 않는다.', '다름', '합쳐 주세요|합칩시다|아니요, 합쳐 주세요'), (MERGE, '합치지 않는다.', '따름', '합치지 마세요|따로 둡시다|그대로 두세요|네'), (MERGE, '합치지 않는다.', '모름', '네, 합시다'),
    ('연못 가꾸기(1-1)를 숲부로 옮길까요?', '숲부로 옮긴다.', '따름', '네, 연못 가꾸기는 숲부로 옮겨 주세요|하늘부 말고 숲부로 옮겨 주세요|숲부로 옮겨 주시기 바랍니다'), ('연못 가꾸기(1-1)를 숲부로 옮길까요?', '숲부로 옮긴다.', '다름', '못 옮깁니다|옮기지 말죠|연못 가꾸기는 그대로 두세요'),
    ('방송반(2-1)을 하늘부에서 숲부로 옮길까요?', '옮긴다. 장비는 하늘부에 그대로 둔다.', '따름', '숲부로 옮겨 주세요|옮깁시다'), ('방송반(2-1)을 하늘부에서 숲부로 옮길까요?', '옮긴다. 장비는 하늘부에 그대로 둔다.', '다름', '그대로 둡시다|하늘부에 두세요'),
    ('별빛 관찰을 5월에서 9월로 옮길까요?', '10월로 옮긴다.', '다름', '9월로 옮겨 주세요'), ('별빛 관찰을 연 2회에서 3회로 늘릴까요?', '늘린다.', '따름', '연 3회로 해 주세요'), ('별빛 관찰을 연 2회에서 3회로 늘릴까요?', '늘린다.', '다름', '연 2회로 합시다'),
    ('어느 학년이 할까요?', '3학년과 5학년이 한다.', '모름', '3학년이 합시다|모두 합시다'), ('어느 학년이 할까요?', '3학년과 5학년이 한다.', '따름', '3, 5학년으로 해 주세요'),
    ('급식 지도를 담임이 할까요?', '담임과 전담이 함께 한다.', '모름', '담임이 합시다|전담이 합시다'), ('급식 지도를 담임이 할까요?', '담임과 전담이 함께 한다.', '따름', '담임과 전담이 함께 합시다|함께 해 주세요'),
    ('별빛 관찰을 숲부로 옮길까요?', '숲부로 옮긴다.', '모름', '승인합니다. 이름만 바꿔 주세요'), ('연수를 줄일까요?', '줄인다. 대신 협의 시간을 늘린다.', '모름', '늘립시다'), ('연수를 줄일까요?', '줄인다. 대신 협의 시간을 늘린다.', '따름', '줄입시다|네, 줄이고 협의 시간을 늘려 주세요'),
    ('운동회를 봄에 할까요?', '가을에 한다.', '다름', '봄에 합시다|네, 봄에 합시다'), ('협의회를 새로 만들까요?', '만든다.', '따름', '만들어 주세요|만듭시다'), ('업무분장이 정해졌나요?', '지금 기준으로 둔다.', '모름', '아직 정해지지 않았습니다'),
    ('학예회를 할까요?', '하지 않는다.', '다름', '합시다|네, 합시다'), ('학예회를 할까요?', '하지 않는다.', '따름', '하지 맙시다|아니요'), ('지난 표를 언제 맞출까요?', '자료를 받은 뒤 맞춘다.', '따름', '나중에 정함')]


@pytest.mark.parametrize('ask, tip, want, said', [(ask, tip, want, s) for ask, tip, want, some in READ for s in some.split('|')])
def test_the_other_choice_is_not_a_yes(ask, tip, want, said):
    """물음에 나온 다른 쪽을 고르신 답에 '합시다'만 붙어도 추천을 따르신 것으로 읽었다. 여기 적은 뜻(want)을 규칙으로 가리려다 거듭 틀려, 풀어 적으신 답은 모두 AI가 읽는다."""
    assert sheet.stance({'물음': ask, '추천': tip, '답': said}) == ('따름' if said in ('네', '나중에 정함') else '다름'), want


@pytest.mark.parametrize('ask, tip, said, old, new, stopped', [
    (CHOICE, '2학기에 한다.', '1학기에 합시다', '1학기에 운영한다.', '2학기에 운영한다.', True),
    ('간식비(1-1)를 '+SPLIT, '학교 예산으로 한다.', '수익자 부담으로 합니다', '간식비는 수익자 부담이다.', '간식비는 학교 예산이다.', True),
    ('학부모 상담(1-1)을 몇 월에 할까요?', '5월에 학부모 상담을 한다.', '9월에 합니다', '상담한다.', '학부모 상담을 9월에 한다.', False)])          # 답대로 고쳐 두었다
def test_a_line_written_for_the_other_choice_is_pointed_at(ask, tip, said, old, new, stopped):
    t = plan([('하늘부', '0/1-0/3')], [program('1-1', '학교자율시간', '하늘부', '0/2-0/3')], [{'사업': '1-1', '작업': '바꾸기', '위치': '0/3', '지금': old, '바꿀': new, '왜': '협의록'}], [{'물음': ask, '추천': tip, '답': said}])
    assert ('고침 1' in sheet.against(t)[0]) == stopped


# ── 정하셔도 바뀌는 것이 없는 물음 ──
NEW = {'사업': '1-2', '작업': '넣기', '위치': '0/5', '바꿀': '학교자치협의체를 만들어 학기마다 한 번 연다.', '왜': '협의록'}
MAKE = '학교자치협의체를 새로 만들까요?'


@pytest.mark.parametrize('ask, tip, said, fixes, told', [
    (MAKE, '만든다.', '', [], '추천대로 정하셔도'), (MAKE, '만든다.', '네', [], '추천대로 정하셔도'), (MAKE, '만든다.', '', [{**NEW, '확인': '제외'}], '추천대로 정하셔도'), (MAKE, '만든다.', '', [{**NEW, '작업': '메모', '지금': '연다.'}], '추천대로 정하셔도'),
    (MAKE, '만든다.', '', [NEW], ''), (MAKE, '만들지 않는다.', '', [], ''), (MAKE, '만든다.', '만들지 맙시다', [], ''), (MAKE, '예산을 받으면 만든다.', '', [], ''), (MAKE, '만들지 않는다.', '만들어 주세요', [], ''),
    ('교내 운동 모임을 새로 시작할까요?', '시작한다.', '', [], '추천대로 정하셔도'), ('가을 운동회를 새해에도 열까요?', '연다.', '', [], ''), ('앞장의 그림을 언제 바꿀까요?', '부서 글이 돌아온 뒤 바꾼다.', '', [], ''),
    ('앞장의 특색활동 1, 2를 두 부서 계획에도 넣을까요?', '그렇게 넣는다.', '', [], '추천대로 정하셔도'), ('앞장의 특색활동 1, 2를 두 부서 계획에도 넣을까요?', '그렇게 넣는다.', '', [{'작업': '베끼기', '위치': '0/1', '뒤에': '0/5', '지금': '숲속 학교'}], ''),
    ('별빛 관찰하기(1-1)와 구름 기록하기(1-2)를 합칠까요?', '합치지 않는다.', '합쳐 주세요', [], '')])
def test_a_yes_that_changes_nothing_is_told(ask, tip, said, fixes, told):
    """'협의체를 만들까요?'에 만들자고 추천하고 넣을 글은 적지 않으면, 승인하셔도 계획서에는 아무것도 들어가지 않는다."""
    programs = [program('1-1', '별빛 관찰하기', '하늘부', '0/2-0/3'), program('1-2', '구름 기록하기', '하늘부', '0/4-0/5')]
    t = plan([('하늘부', '0/1-0/5')], programs, fixes, [{'물음': ask, '추천': tip, '답': said}])
    found = ' '.join(sheet.unwritten(t))
    assert told in found if told else not found
    assert not sheet.unwritten({**t, '정할것': [{**t['정할것'][0], '부서': '하늘부'}]})          # 부서가 답할 물음은 보지 않는다


def test_an_empty_yes_is_told_when_it_is_written_down(tmp_path, capsys):
    save_json(tmp_path/'표.json', plan([('하늘부', '0/1-0/3')], [program('1-2', '구름 기록하기', '하늘부', '0/2-0/3')], [], [{'물음': MAKE, '추천': '만든다.'}]))
    sheet.main([str(tmp_path/'표.json'), '--ok', '전부,정할것'])
    assert '아무것도 바뀌지 않는 물음: 정할것 1' in capsys.readouterr().out


# ── 초안 ──
STANDARD = {'이름': '시험 기준표', '쪽수': 12, '묶음': {'1-1': '하늘을 살피는 교육'}, '과제': [
    {'번호': f'1-1-{n}', '이름': name, '쪽': 5+n, '항목': [{'쪽': 5+n, '글': said, '갈래': '학교', '대상': '모든 학년', '부서': ['과학정보'], '찾을말': ['별빛']}]}
    for n, (name, said) in enumerate((('별빛 관찰 교육 강화', '별빛 관찰 교육을 넓힌다'), ('구름 기록 문화 확산', '구름 기록 주간을 연다'), ('바람 재기 활성화', '바람 재기 자료를 나눠 준다'), ('물길 지키기 실천', '물길을 살핀다'), ('숲길 걷기 내실화', '숲길을 걷는다')), 1)]}


@pytest.fixture
def school2(tmp_path, monkeypatch):
    """두 부서의 작은 계획서와, 별빛 관찰을 숲부로 옮기자는 물음, 고침 둘이 든 작업 폴더"""
    def fake(argv):
        for ext in ('.hwpx', '.기록.json') if argv[0] == 'fit' else ():
            shutil.copyfile(Path(argv[1]).with_suffix(ext), Path(argv[2]).with_suffix(ext))
        return 0

    monkeypatch.setattr(hwp, 'main', fake)
    monkeypatch.setattr(sheet, 'unsettled', lambda *a, **k: [])
    body = [first('앞'), box('하늘부'), title('1', '별빛 관찰하기'), p('밤마다 본다.'), title('2', '구름 기록하기'), p('구름을 적는다.'), box('숲부'), title('3', '숲길 걷기'), p('걷는다.')]
    src = write(tmp_path/'계획서.hwpx', [body])
    programs = [program('1', '별빛 관찰하기', '하늘부', '0/2-0/3', '숲부', 판정='옮기기', 이유='담당이 숲부다.', 확인=''), program('2', '구름 기록하기', '하늘부', '0/4-0/5', 판정='고치기', 이유='협의록'), program('3', '숲길 걷기', '숲부', '0/7-0/8', 판정='고치기', 이유='협의록')]
    save_json(tmp_path/'시험 기준표.json', STANDARD)
    save_json(tmp_path/'사업표.json', {**plan([('하늘부', '0/1-0/5'), ('숲부', '0/6-0/8')], programs), '고침': []})
    part = {'고침': [{'사업': '2', '작업': '바꾸기', '위치': '0/5', '지금': '구름을 적는다.', '바꿀': '구름을 날마다 적는다.', **BASE}, {'사업': '3', '작업': '바꾸기', '위치': '0/8', '지금': '걷는다.', '바꿀': '함께 걷는다.', **BASE}],
            '정할것': [{'물음': '별빛 관찰하기를 숲부로 옮길까요?', '추천': '숲부로 옮긴다.', '이유': '담당이 숲부다.', '부서': '', '답': ''}]}
    (tmp_path/'판정').mkdir()
    save_json(tmp_path/'판정'/'01.json', part)

    class School:
        table = tmp_path/'사업표.json'

        def go(self, to, *more):
            again.main([str(self.table), str(src), str(tmp_path/'시험 기준표.json'), '--to', str(tmp_path/to), *more])

        def said(self, to, dept):
            return ' / '.join(' '.join(text(q).split()) for q in Book(tmp_path/f'{to}_부서파일'/dept/f'{dept}.hwpx').tops(0))

        def told(self, to, dept):          # 부서 엑셀에 '이렇게 정함'으로 실린 답
            return [r[4] for r in load_workbook(tmp_path/f'{to}_부서파일'/dept/'바뀐 내용.xlsx')['확인할 것'].iter_rows(min_row=2, values_only=True) if r[0] in ('이렇게 정함', '초안에 이렇게 넣음(선생님 확인 전)')]

        def write(self, to, *marks):          # 초안의 엑셀에 적어 돌려주신다. (시트 이름의 앞, 줄을 찾을 글, 칸이나 열, 적으신 말)
            wb = load_workbook(tmp_path/f'{to}_사업표.xlsx')
            for lead, find, where, word in marks:
                ws = next(ws for ws in wb if ws.title.startswith(lead))
                r = next(r for r in range(2, ws.max_row+1) if any(find in str(c.value) for c in ws[r]))
                ws.cell(r, where if isinstance(where, int) else column(ws, where)).value = word
            wb.save(tmp_path/'적으심.xlsx')
            sheet.main([str(self.table), '--marks', str(tmp_path/'적으심.xlsx')])
    return School()


def test_an_answer_in_other_words_waits_until_it_is_read(school2, capsys):
    """'옮기지 말고 두세요', '네, 하던 대로 합시다'처럼 풀어 적으신 답이 있으면, 읽고 맞춰 보았다고 적기 전에는 초안도 확정본도 만들지 않는다. 물음과 추천, 답, 남은 옮기기를 나란히 보여 준다."""
    school2.go('초안', '--draft')
    assert '별빛' in school2.said('초안', '숲부') and school2.told('초안', '하늘부') == ['숲부로 옮긴다.']
    for said in ('옮기지 말고 하늘부에 두세요', '네, 하던 대로 합시다'):
        school2.write('초안', ('1', '별빛', '답', said))
        capsys.readouterr()
        with pytest.raises(Problem, match='맞춰 보았다고 적지 않았습니다'):
            school2.go('초안2', '--draft')
        assert said in (out := capsys.readouterr().out) and '하늘부 → 숲부' in out and '--sure' in out
        with pytest.raises(Problem, match='정하신 것과 반대로'):
            school2.go('v02', '--ok', '전부', '--go')
    sheet.main([str(school2.table), '--no', '사업1'])
    sheet.main([str(school2.table), '--sure', '정할것1'])
    school2.go('초안2', '--draft')
    assert '별빛' in school2.said('초안2', '하늘부') and '별빛' not in school2.said('초안2', '숲부') and '날마다' in school2.said('초안2', '하늘부') and school2.told('초안2', '하늘부') == ['네, 하던 대로 합시다']


def test_a_yes_in_other_words_is_written_down_as_a_yes(school2):
    """'숲부로 옮겨 주세요'는 읽고 --ok 정할것1로 적으면 추천대로가 된다. 말씀을 함께 전하면서 한 번에 적어도 된다."""
    school2.go('초안', '--draft')
    school2.write('초안', ('1', '별빛', '답', '숲부로 옮겨 주세요'))
    school2.go('v02', '--ok', '전부,정할것1')
    assert '별빛' in school2.said('v02', '숲부') and load_json(school2.table)['정할것'][0]['답'] == '추천대로'


def test_a_no_to_something_new_does_not_slip_in(tmp_path):
    """새 일을 '만들지 맙시다'라고 하셨는데, 물음과 이어진 줄을 도구가 찾지 못해 그 일을 넣는 고침이 말없이 들어갔다. 찾지 못해도 멈춘다."""
    t = plan([('하늘부', '0/1-0/3')], [program('1', '별빛 관찰하기', '하늘부', '0/2-0/3')], [{'사업': '1', '작업': '넣기', '위치': '0/3', '바꿀': '학기마다 한 번 모인다.', '왜': '협의록'}], [{'물음': '또래 모둠 대항전을 새로 시작할까요?', '추천': '시작한다.', '답': '만들지 맙시다'}])
    assert '찾지 못함' in sheet.against(t)[0]
    t['정할것'][0]['답'] = '나중에 정함'
    assert not sheet.against(t)          # 미루신 것은 추천에 맞춰 적어 둔 것이 있을 때만 알린다


def test_a_draft_does_not_say_what_was_refused(school2):
    """옮기기를 제외하시고 답 칸은 비워 두셨으면 '이렇게 정함: 옮긴다'라고 적지 않는다."""
    school2.go('초안', '--draft')
    school2.write('초안', ('2 ', '별빛', '확인', '제외'))
    school2.go('초안2', '--draft')
    assert '별빛' in school2.said('초안2', '하늘부') and not school2.told('초안2', '하늘부') and not school2.told('초안2', '숲부')


@pytest.mark.parametrize('where, word', [(16, '이건 하지 말죠'), ('확인', '글쎄요')], ids=['beside', 'in the cell'])
def test_a_remark_outlives_the_next_workbook(school2, capsys, where, word):
    """줄 옆에 적으신 말은 번호로 정하실 때까지 남는다. 초안에도, 뭉뚱그린 승인에도 들어가지 않는다."""
    school2.go('초안', '--draft')
    school2.write('초안', ('3 고칠', '날마다', where, word))
    school2.go('초안2', '--draft')
    assert '날마다' not in school2.said('초안2', '하늘부') and '함께' in school2.said('초안2', '숲부') and word in capsys.readouterr().out
    mark = lambda: [r['확인'] for r in load_json(school2.table)['고침'] if '날마다' in r['바꿀']]
    sheet.main([str(school2.table), '--ok', '전부'])
    assert mark() == ['']
    with pytest.raises(Problem):
        school2.go('v02')          # 확인이 빈 것이 있어 멈춘다
    for many in ('바뀐것', '전부', '꼭'):
        sheet.main([str(school2.table), '--ok', many])
    assert mark() == [''] and word in capsys.readouterr().out
    number = next(r['순번'] for r in load_json(school2.table)['고침'] if '날마다' in r['바꿀'])
    school2.go('v02', '--ok', f'고침{number}')
    assert mark() == ['승인'] and '날마다' in school2.said('v02', '하늘부') and sheet.HELD not in load_json(school2.table)


def test_a_new_department_put_off_stays_out_of_the_draft():
    """새 부서를 세울지 나중에 정하시겠다고 하셨으면 거기로 가는 옮기기와 새 사업을 초안에 넣지 않는다."""
    t = plan([('하늘부', '0/1-0/4')], [program('1', '저녁 돌봄', '하늘부', '0/2-0/4', '돌봄부', 확인=''), program('2', '아침 돌봄', '돌봄부', '')], [{'사업': '2', '작업': '새 사업', '위치': '돌봄부', '본문': [['0/2', '2 | 아침 돌봄 | 담당 확인']], '확인': ''}],
             [{'물음': '돌봄부를 새로 세우고 저녁 돌봄을 맡길까요?', '추천': '세운다.', '답': '나중에 정함'}])
    t['부서'].append({'이름': '돌봄부', '표지': '0/1', '뒤에': '하늘부'})
    d, out = sheet.drafted_as(t)
    assert (d['사업'][0]['확인'], d['고침'][0]['확인']) == ('', '') and len(out) == 2
    t['정할것'][0]['답'] = ''
    d, out = sheet.drafted_as(t)
    assert (d['사업'][0]['확인'], d['고침'][0]['확인'], d['정할것'][0]['답'], out) == ('승인', '승인', '추천대로', []) and t['사업'][0]['확인'] == ''


# ── 사라지는 의무 ──
@pytest.mark.parametrize('old, new, blocked, seen', [
    ('교통안전교육 연 1회, 약물 오남용 예방교육 연 2회 실시', '교통안전교육 연 2회 실시', True, True),          # 횟수만 고치려다 하나를 빠뜨렸다
    ('흡연 예방교육을 연 2회, 약물 오남용 예방교육을 연 2회 한다.', '흡연 예방교육을 연 2회, 도박 예방교육을 연 2회 한다.', True, True),
    ('학교폭력 예방교육을 학기별 1회 이상 실시한다.', '과의존 예방교육을 학기별 1회 이상 실시한다.', True, True),
    ('다문화 이해교육을 연 2회 한다.', '상호문화 이해교육을 연 2회 한다.', False, False), ('자살 예방교육을 연 2회 한다.', '생명존중교육을 연 2회 한다.', False, False),          # 이름만 바꿨다
    ('숲 체험교육을 연 2회 한다.', '별빛 관찰교육을 연 2회 한다.', False, True), ('독도교육을 연 2회 한다.', '우리 땅 사랑교육을 연 2회 한다.', False, True)])          # 이름을 바꾼 것인지 갈아 끼운 것인지 모른다
def test_a_duty_swapped_for_another_is_told(tmp_path, old, new, blocked, seen):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p(new), p('별을 본다.')]]))
    sure, maybe = review.vanished_duties({1: [(old, old)]}, [(1, {'작업': '바꾸기', '지금': old, '바꿀': new, '왜': '협의록'})], book)
    assert bool(sure) == blocked and bool(sure or maybe) == seen


# ── 정하신 답이 본문에 들어갔나 ──
YEARS = {'물음': '학교자율시간(1-2)을 어느 학년이 할까요?', '추천': '3학년과 5학년이 한다.'}
TIMES = {'물음': '별빛 관찰하기(1-1)를 연 3회로 늘릴까요?', '추천': '연 3회로 늘린다.'}
PUT = {'사업': '1-2', '작업': '바꾸기', '위치': '0/5', '지금': '3~6학년', '바꿀': '3·5학년', '왜': '협의록'}


@pytest.mark.parametrize('ask, fixes, told', [
    ({**YEARS, '답': '추천대로'}, [], True), ({**YEARS, '답': '추천대로 해 주세요'}, [], True), ({**YEARS, '답': '추천대로', '부서': '전체'}, [], True), ({**YEARS, '답': '추천대로'}, [{**PUT, '확인': '제외'}], True), ({**YEARS, '답': '4학년만 합시다'}, [], True),
    ({**YEARS, '답': '추천대로'}, [PUT], False), ({**YEARS, '답': '3~6학년 모두 합시다'}, [], False), ({**YEARS, '답': '추천대로', '부서': '하늘부'}, [], False), ({**YEARS, '답': '나중에 정함'}, [], False),
    ({**TIMES, '답': '늘리지 말고 지금처럼 연 2회로 합니다'}, [], False), ({**TIMES, '답': '추천대로'}, [], True), ({**TIMES, '답': '추천대로'}, [{'사업': '', '작업': '모두 바꾸기', '위치': '전체', '지금': '연 2회', '바꿀': '연 3회', '왜': '협의록'}], False)])
def test_an_answer_is_looked_for_in_the_text(tmp_path, ask, fixes, told):
    """답을 적으신 꼴과 상관없이 그 학년과 횟수가 본문에 없으면 알리고, 본문이 이미 그대로면 알리지 않는다."""
    src = write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1-1', '별빛 관찰하기'), p('별빛 관찰을 연 2회 운영한다.'), title('1-2', '학교자율시간'), p('학교자율시간을 3~6학년이 한다.'), p('부록', 2)]])
    programs = [program('1-1', '별빛 관찰하기', '하늘부', '0/2-0/3', 이유='협의록', 판정='고치기'), program('1-2', '학교자율시간', '하늘부', '0/4-0/5', 이유='협의록', 판정='고치기')]
    stop, look, *_ = sheet.verify(plan([('하늘부', '0/1-0/5')], programs, fixes, [ask]), Book(src), sheet.Pages(), {})
    assert not stop and any('본문에 들어가지 않은 정할것' in s for s in look) == told


def test_values_are_read_as_people_write_them():
    assert review.values('3~6학년과 전교생') == ([frozenset({3, 4, 5, 6}), frozenset(range(1, 7))], set()) and review.values('1, 2학년이 연 두 번, 4차시씩') == ([frozenset({1, 2})], {'2회', '4차시'})
    assert review.values('2027학년도에 한 번에 맞춘다') == ([], set())


# ── 담당 표 ──
CHART = [['업무명', '세부 업무', '근거 법령', '담당 부서'], ['학적', '취학 유예 심사, 전입학 관리, 생활기록부 점검', '교육법 제25조, 시행령 제3조', '하늘부'], ['행사', '숲길 걷기 대회 운영, 입학식 준비, 바자회 운영', '', '하늘부'], ['시설', '급식실 안전 점검, 소방 훈련 실시, 화단 관리', '', '숲부']]
PANEL = [['통합위원회명', '추진 역할', '위원 구성', '업무 담당'], ['학교 교육과정 위원회', cell('-교육과정위원회', '-학업성적관리위원회', '-교과협의회'), cell('위원장(교장)', '교감, 부장'), '하늘부'], ['학교 안전 위원회', cell('-학교폭력전담기구', '-생활규정개정위원회'), '각 학년 1인', '숲부']]


@pytest.mark.parametrize('chart, want, never', [
    (CHART, [('하늘부', '취학 유예 심사'), ('하늘부', '숲길 걷기 대회 운영'), ('숲부', '소방 훈련 실시')], ('교육법', '시행령', '학적', '세부 업무')),
    (PANEL, [('하늘부', '학업성적관리위원회'), ('숲부', '학교폭력전담기구'), ('숲부', '생활규정개정위원회')], ('위원장', '각 학년', '추진 역할', '통합위원회명')),
    ([['연수 이름', '연수 내용', '담당 부서'], ['숲길 걷기 연수', '나무 살피기, 풀 살피기, 일지 쓰기', '하늘부']], [('하늘부', '숲길 걷기 연수')], ('나무 살피기',)),
    ([['사업명', '세부 내용', '담당 부서'], ['별빛 축제', '망원경 관리, 천체 사진 전시, 별자리 지도 배부', '하늘부']], [('하늘부', '별빛 축제'), ('하늘부', '망원경 관리')], ())], ids=['업무명', '위원회명', '연수', '사업명'])
def test_works_beside_their_name_are_read(tmp_path, chart, want, never):
    """부서가 오른쪽에 있는 표에서, 이름 옆의 열에 일을 늘어놓았으면 그 일들을 읽는다. 근거와 위원, 연수의 내용은 일이 아니다."""
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('업무분장표'), table(chart)]]))
    got = [(home, item) for home, _, item in duties.lines(book, '0/2', ['하늘부', '숲부'])]
    assert all(w in got for w in want) and not any(word in item for word in never for _, item in got), got


def test_ordinary_words_in_a_chart_file_are_not_names(tmp_path):
    """'전람회'와 '유지함'도 성씨로 시작하는 세 글자다. 진짜 이름은 그대로 가린다."""
    def says(*rows):
        wb = Workbook()
        for r in (['부서', '담당 업무'], *rows):
            wb.active.append(r)
        wb.save(tmp_path/'분장.xlsx')
        return ' '.join(duties.rows(book, t, str(tmp_path/'분장.xlsx')))

    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), box('숲부'), title('2', '숲길 걷기'), p('걷는다.')]]))
    t = plan([('하늘부', '0/1-0/3'), ('숲부', '0/4-0/6')], [program('1', '별빛 관찰', '하늘부', '0/2-0/3'), program('2', '숲길 걷기', '숲부', '0/5-0/6')])
    said = says(['하늘부', '과학 전람회'], ['하늘부', '학생 전람회 지도'], ['숲부', '안전 공제회'], ['숲부', '공제회'], ['숲부', '화단 가꾸기: 이바다'])
    assert '전람회' in said and '공제회' in said and '이바다' not in said and '○○○' in said
    said = says(['하늘부', '열쇠를 부서별로 관리하도록 조정함'], ['하늘부', '지도를 학기마다 강화함'], ['숲부', '인력을 마련함'], ['숲부', '당직을 지금처럼 유지함'])
    assert all(w in said for w in ('조정함', '강화함', '마련함', '유지함')) and '○○○' not in said
    said = says(['하늘부', '유실물 관리 김다회'], ['하늘부', '교실 열쇠 관리 김하늘'], ['숲부', '화단 관리 박구름'], ['숲부', '전람회 이바다'])
    assert '전람회' in said and not any(n in said for n in ('김다회', '김하늘', '박구름', '이바다'))


def test_departments_are_read_in_the_same_order_every_time(tmp_path):
    """길이가 같은 부서 이름이 한 칸에 여럿이면 돌릴 때마다 다른 부서의 일로 읽었다."""
    depts = ['하늘부', '바다부', '노을부', '구름부', '안개부']
    rows = [['부서', '하는 일'], *([', '.join(depts[k:]+depts[:k]), f'{name} 준비'] for k, name in enumerate(('망원경', '돋보기', '나침반', '우산', '장화')))]
    book = write(tmp_path/'글.hwpx', [[first('앞'), table(rows), *(w for d in depts for w in (box(d), title(d, f'{d} 살림'), p('한다.')))]])
    save_json(tmp_path/'표.json', plan([(d, f'0/{2+3*k}-0/{4+3*k}') for k, d in enumerate(depts)], [program(d, f'{d} 살림', d, f'0/{3+3*k}-0/{4+3*k}') for k, d in enumerate(depts)]))
    code = f"import sys; sys.path.insert(0, {str(Path(duties.__file__).parent)!r}); import duties, hwpx; print(ascii(duties.compare(hwpx.Book({str(book)!r}), hwpx.load_json({str(tmp_path/'표.json')!r}), '0/1')[0]))"
    said = {subprocess.run([sys.executable, '-c', code], env={**os.environ, 'PYTHONHASHSEED': str(n)}, capture_output=True, text=True, check=True).stdout for n in (1, 2, 3)}
    assert len(said) == 1 and ascii('구름부')[1:-1] in said.pop()


# ── 산출식과 선거일 ──
def test_a_bullet_is_not_a_minus(tmp_path):
    wrong = ['- 강사비 50,000원 × 2시간 = 120,000원', '– 간식비 2,000원 × 25명 × 2회 = 90,000원', '1) - 강사비 50,000원 × 2시간 = 120,000원', '(4학년) – 강사비 50,000원 × 2시간 = 120,000원', '강사비 - 50,000원 × 2시간 = 120,000원']
    right = ['남는 예산: 1,500,000원 - 30,000원 × 5회 = 1,350,000원', '예산 잔액 – 강사 30,000원 × 5회 = 1,350,000원', '강사비 40,000원 × 2시간 + 30,000원 × 3시간 = 170,000원', '- 첫 시간 100,000원 + 그 뒤 추가 50,000원 × 2시간 = 200,000원']
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), *map(p, wrong+right)]]))
    assert [w[0] for w in proof.slips(book, None)] == [f'0/{n}' for n in range(1, len(wrong)+1)]


@pytest.mark.parametrize('line, moved', [
    ('지방선거일 2027. 6. 3.(수)', None), ('6.3.(수) 지방선거일', None), ('국회의원 선거 4. 10.(금)', None), ('선거일 6. 3.(수) 임시휴업', None), ('지방선거 계기 민주시민교육 5. 27.(수)', None),
    ('전교 임원 선거 3. 6.(금)', '3. 5.(금)'), ('학생회 보궐선거 9. 4.(금)', '9. 3.(금)'), ('학부모회 임원 선거일 3. 18.(수)', '3. 17.(수)'), ('선거일 3. 6.(금)', '3. 5.(금)'), ('공직선거법 연수 4. 8.(수)', '4. 7.(수)'), ('모의 대통령 선거 체험 5. 20.(수)', '5. 19.(수)')])
def test_a_public_election_is_not_moved_to_the_same_weekday(tmp_path, line, moved):
    """지난해 선거일을 새해의 같은 요일로 옮기면 없는 선거일이 생긴다. 메모로 묻는다. 학교 안의 선거는 지금처럼 옮긴다."""
    found = list(proof.dates(Book(write(tmp_path/'글.hwpx', [[first('앞'), p(line)]])), 2027, proof.known_holiday, None))
    assert len(found) == 1 and (found[0][3] == moved if moved else found[0][5] and '새해에 이 선거가 있는지' in found[0][4])


def test_an_election_that_fits_the_calendar_is_left_alone(tmp_path):
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), p('대통령선거일 2027. 3. 3.(수)'), table([['현충일', '6. 6.(일)'], ['지방선거일', '6. 3.(수)'], ['학급 임원 선거', '3. 12.(금)']])]]))
    assert [(f[0], f[5]) for f in proof.dates(book, 2027, lambda d: (d.month, d.day) == (3, 3), None)] == [('0/2#0:1,1', True)]


# ── 기준표의 의무 ──
def test_every_duty_of_the_standard_is_told_once(tmp_path):
    """기준표에 '의무'라고 적힌 항목은 '반드시'나 '연 2회' 같은 말이 없어도, 과제를 잇지 않았어도 한 번씩 알린다. 우리 학교에 있는 일인지 보게 대상을 적는다."""
    items = [('자율시간을 3~6학년이 꼭 편성한다', '의무', '3~6학년', '자율시간'), ('별빛 관찰 교육을 연 2회 한다', '의무', '학생', '별빛 관찰'), ('운동부 지도자에게 청렴 교육을 한다', '의무', '운동부가 있는 학교', '운동부'), ('구름 기록 주간을 연 1회 연다', '학교', '학생', '구름'), ('숲길을 걷는다', '도움', '학생', '숲길')]
    tasks = [{**x, '항목': [{**x['항목'][0], '글': said, '갈래': kind, '대상': who, '찾을말': [word]}]} for x, (said, kind, who, word) in zip(STANDARD['과제'], items, strict=True)]
    save_json(tmp_path/'시험 기준표.json', {**STANDARD, '과제': tasks})
    book = Book(write(tmp_path/'글.hwpx', [[first('앞'), box('하늘부'), title('1', '교육과정 운영'), p('자율시간을 둔다.'), p('부록', 2)]]))
    t = plan([('하늘부', '0/1-0/3')], [program('1', '교육과정 운영', '하늘부', '0/2-0/3', 과제=['1-1-1'])])
    pages, names = sheet.read_pdf(str(tmp_path/'시험 기준표.json'))
    sheet.suggest(t, pages, names, book)
    told = [c['무엇'] for c in t['살필것'] if '쓰지 않은 줄' in c['무엇']]
    assert len(told) == 3 and [sum(w in s for s in told) for w in ('자율시간', '별빛 관찰', '운동부 지도자')] == [1, 1, 1]
    assert '(대상: 3~6학년) ← 계획서 [0/3]' in told[0] and '(대상: 운동부가 있는 학교) ← 계획서에 없는 말' in told[2]
    for c in t['살필것']:
        c['결정'] = '두기로 함: 이미 한다'
    moved = Book(write(tmp_path/'둘.hwpx', [[first('앞'), p('새 줄'), box('하늘부'), title('1', '교육과정 운영'), p('운동부가 자율시간을 둔다.'), p('부록', 2)]]))
    was = len(t['살필것'])
    sheet.suggest(t, pages, names, moved)          # 계획서의 주소가 바뀌어도 이미 매듭지은 것을 다시 적지 않는다
    assert len(t['살필것']) == was
    t['살필것'], t['고침'] = [], [{'사업': '1', '작업': '넣기', '위치': '0/3', '바꿀': '자율시간을 3학년부터 6학년까지 편성한다.', '원문': '자율시간을 3~6학년이 꼭 편성한다', '쪽': 6, '왜': '의무'}]
    sheet.suggest(t, pages, names, book)
    assert not any('자율시간' in c['무엇'] for c in t['살필것'])


# ── 검사가 멈추거나 놓치던 것 ──
@pytest.mark.parametrize('work, where', [('베끼기', '0/1~0/2'), ('베끼기', '3/1-3/2'), ('베끼기', '0/2-0/1'), ('바꾸기', '0/5~0/6'), ('바꾸기', '0/5;0/6')])
def test_a_wrong_address_does_not_hide_the_other_errors(tmp_path, capsys, work, where):
    src = write(tmp_path/'글.hwpx', [[first('앞'), title('8', '숲속 학교', '앞장 담당'), p('숲에서 배운다.'), box('하늘부'), title('1', '별빛 관찰'), p('본다.'), p('부록', 2)]])
    fixes = [{'작업': work, '위치': where, '뒤에': '0/5', '지금': '본다.', '바꿀': '함께 본다.'}, {'사업': '1', '작업': '바꾸기', '위치': '0/5', '지금': '없는 글', '바꿀': '살핀다.'}]
    save_json(tmp_path/'표.json', plan([('하늘부', '0/3-0/5')], [program('1', '별빛 관찰', '하늘부', '0/4-0/5', 이유='협의록')], fixes))
    with pytest.raises(Problem):
        sheet.main([str(tmp_path/'표.json'), str(src)])
    out = capsys.readouterr().out
    assert f'고침 1 ({work}' in out and '고침 2 (1 바꾸기 0/5)' in out


@pytest.mark.parametrize('name, told', [('2. 본교 교육 방향', False), ('Ⅱ. 별빛교육의 방향', False), ('우리 학교 교육 방향', False), ('3. 서울교육 방향', True), ('서울교육 방향의 본교 추진 과제', True), ('4. 동부교육 방향', True)])
def test_the_schools_own_direction_is_not_the_offices(tmp_path, name, told):
    book = Book(write(tmp_path/'글.hwpx', [[first('서울별빛초등학교 교육계획'), p(name), picture('image1'), box('하늘부'), title('1', '별빛 관찰'), p('본다.')]]))
    assert bool(review.pictured(plan([('하늘부', '0/3-0/5')], [program('1', '별빛 관찰', '하늘부', '0/4-0/5')]), book)) == told


@pytest.mark.parametrize('old, new, gone', [
    ('방과후 체육 활동(수영, 축구, 농구)을 운영한다.', '방과후 체육 활동(축구, 배드민턴)을 운영한다.', '수영, 농구'), ('학생 상담, 학부모 상담, 교사 연수를 한다.', '학생 상담, 교사 연수를 한다.', '학부모 상담'), ('국어, 수학, 영어 보충 지도를 한다.', '국어, 수학 보충 지도를 한다.', '영어'),
    ('학생 상담, 학부모 상담을 한다.', '학생·학부모 상담을 한다.', ''), ('수영, 축구, 농구를 배운다.', '축구, 수영, 농구, 탁구를 배운다.', ''), ('수영, 축구, 농구를 배운다.', '여러 운동을 배운다.', ''), ('기초학력 프로그램을 기획·운영한다.', '기초학력 프로그램을 운영한다.', '')])
def test_short_words_dropped_from_a_list_are_told(old, new, gone):
    said = review.dropped([(1, {'작업': '바꾸기', '갈래': '학교', '지금': old, '바꿀': new, '왜': '협의에서 정했다.'})])
    assert gone in said[0] if gone else not said
