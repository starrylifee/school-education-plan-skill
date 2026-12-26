"""확인받은 고침과 재분배를 계획서에 반영한다. 원본은 그대로 두고 새 파일을 만든다.

  python apply.py 계획서.hwpx 사업표.json 결과.hwpx          확인 칸이 '승인'인 것만 반영
  python apply.py 계획서.hwpx 사업표.json 시험.hwpx --all    확인 전에 모두 넣어 보는 시험본
  python apply.py 모은것.hwpx --plain 완성.hwpx              이 도구가 칠한 빨간 글씨를 원래 색으로 되돌린다

사업표의 '고침' 작업과 쓰는 칸 (위치는 모두 고치기 전 문서의 주소)
  바꾸기     위치(문단·칸·행·범위)에서 지금 → 바꿀
  넣기       위치 문단 뒤에 바꿀 글을 새 문단으로. 칸 주소면 칸 끝에. 모양을 따를 문단은 '모양'에. 줄마다 다르면 '3/20,3/25,3/25'처럼 줄 수만큼 차례로 잇는다
  칸         위치 칸의 글 전체를 바꿀 글로
  모두 바꾸기  위치(범위·행·칸, 문서 전체면 '전체')에서 지금 → 바꿀을 있는 대로. 과제·기관 이름이 바뀌었을 때. 조사도 맞춘다. 뺄 곳은 '빼고'에.
             띄어쓰기가 달라 다른 말일 수 있는 곳('생활부'와 '생활 부적응')과 이번에 새로 적은 글은 두고 알려 준다.
             여러 줄을 한 번에 바꾸므로 번호가 한 칸씩 밀리거나 이름을 맞바꿔도 된다
  행 넣기    위치 '3/25#0:2' 행 아래에. 바꿀 '첫 칸 | 둘째 칸'. 여러 행에 걸친 칸은 빼고 적는다. 걸친 칸이 끝나는 행이면 모두 적어 새 묶음을 시작한다
  행 지우기  위치 행
  지우기     위치 범위. 칸 주소면 칸의 글을 비운다
  옮기기     위치 범위를 '뒤에' 문단 다음으로
  베끼기     위치 범위를 '뒤에' 문단 다음에 한 벌 더. 앞장의 특색사업을 어느 사업의 마지막 문단 뒤에 넣으면, 그 사업이 옮겨 가도 넣은 부서에 남는다.
             '사업'은 비워 둔다. 받는 부서의 번호로 바꿀 제목은 '바꿀'에 '12. | 특수학급 운영 | 담당 확인'처럼 적는다(맨 앞 문단부터 한 줄씩. 그대로 둘 문단의 줄은 비우고, 범위 안의 빈 문단은 세지 않는다)
             과제가 다른 사업 위에 묶음 제목을 새로 달 때도 쓴다. 묶음 제목 문단만 베끼고 '뒤에'에 그 사업의 제목 바로 앞 문단을 적는다(앞 사업의 마지막 문단. 부서의 첫 사업이면 앞 부서가 아니라 그 부서 표지의 마지막 문단). 사업으로 세지 않는다
  메모       위치에서 '지금' 글에 바꿀 글을 한글 메모로. 부서만 아는 것을 물을 때 쓴다. '지금'에는 고치기 전 글을 적는다. 함께 고친 글이면 고친 글에 달린다.
             새 사업의 글에 달려면 위치에 새 사업의 번호를, '지금'에 새로 쓴 글을 적는다
  참고       본문은 두고 부서 엑셀에만 알린다. 신청하면 쓸 수 있는 지원, 자료 안내. 위치는 비운다
  새 사업    '본문'대로 문단을 만들어 위치 문단 다음에. 부서 표지가 있는 계획서면 위치에 부서 이름을 적어 그 부서 끝에 넣을 수 있다
줄을 나눠 적을 때(\\n)  넣기, 칸, 메모는 언제나 된다. 바꾸기는 바꿀 말이 문단 끝까지일 때만 된다. 행 넣기는 칸 안에서 나눈다
주소에 적을 수 있는 것  바꾸기·모두 바꾸기·메모는 문단·칸·행·범위, 넣기는 문단·칸, 칸은 칸, 행 넣기·행 지우기는 행, 지우기는 문단·범위·칸, 옮기기·베끼기는 문단·범위
'지금'에는 모두 고치기 전 글을 적는다. 한 문단을 여러 줄로 고쳐도 적은 차례는 상관없고, 서로 어긋나면 어느 고침과 겹치는지 알려 준다.
칸, 행 지우기, 지우기, 옮기기, 베끼기의 '지금'은 비워 두면 도구가 채운다. 적으면 그 자리의 글 전체와 같아야 하고(행은 몇 칸만, 옮기거나 베낄 범위는 한 줄만 적어도 된다), 다르면 멈춘다.
옮기거나 베낀 글의 자동 번호는 새 자리의 번호에 잇는다.

새 사업의 '본문'은 [모양을 베낄 문단 주소, 새 글]의 목록이다. 한 줄짜리 표와 글상자는 '칸 | 칸', 여러 줄 표는 행 목록으로 적는다.
  "본문": [["3/1655", "4-1-5-9 | 별빛 돌봄 | 담당"], ["3/1656", "목적"], ["3/1657", "…한다."],
           ["3/1660", [["시기", "내용"], ["3월", "모집"]]]]

사업의 '새부서'가 지금 부서와 다르면 사업 전체를 새 부서로 옮긴다. 부서 표지가 없는 계획서에서는 제목 옆 부서 이름을 바꾼다.
계획서에 없던 부서는 '부서'에 {"이름": "돌봄부", "표지": "2/87", "뒤에": "교육과정부"} 꼴로 적는다.
표지 다음의 목적·방침까지 새로 쓰려면 '표지'에 새 사업의 '본문'처럼 목록을 적는다. 부서를 없애려면 사업을 모두 옮기거나 합치고 표지까지 '지우기'로 적는다.
쪽 맨 위에서 시작하던 제목은 고친 뒤에도 쪽 맨 위에서 시작한다.
"""
import argparse
from collections import Counter, defaultdict
import copy
from difflib import SequenceMatcher
from itertools import chain, groupby, pairwise, takewhile
from pathlib import Path
import re

from lxml import etree as ET

from hwpx import (DOTS, H, MARKS, NOTE_PAGE, P, Book, Colors, Memos, Passage, Problem, address, alike, blank, cell_text, cells_of, char_heights, cli,
                  covers, crowding, drop_lines, drop_memos, find_all, find_note, find_once, flat, folded, in_charge, in_number, in_para, joined, load_json, load_table,
                  loosen_near, make_paragraph, named, new_path, nodes_at, outer_tables, own_text, passages, people, readable, rename, resolve, respace, room_in,
                  rewrite, save_json, set_cell, silent, skipped, spans, spelled, spots, squeeze, strips, text, text_width, trace, unmark, where_is, widest, plain_code)
from lines import Ruler, covers as fronts, hang, placed, snug
from numbering import counted, renumber

APPROVED = {'승인', '반영', 'O', 'o', '○', '예'}
FRONT = 7           # 부서의 표지와 이름이 있는, 부서 첫머리의 문단 수
LABEL = re.compile(r'[가-힣][가-힣·/]*?(?:부|실|팀|센터)(?=장?(?![가-힣]))')        # 부서 이름처럼 생긴 말. 뒤에 '장'이 붙기도 한다. '숲부/하늘부'는 이름 둘이다
ASIDE = re.compile(r'장?\s*(?:$|[\n()\[\]〔〕【】])')         # 제목에서 부서를 적는 자리(칸이나 줄의 끝, 담당 앞)에 있을 때 그 뒤에 오는 것


def approved(row, everything):
    mark = str(row.get('확인', '')).strip()
    if mark in ('제외', 'X', 'x', '아니요', '보류'):
        return False
    return everything or mark in APPROVED


SERIAL = re.compile(r'\s*\d*\s*[.)]?\s*')          # 연번 칸의 글
TOTAL = re.compile('[소합총누]?계(?![가-힣])')          # 합계 줄의 첫 칸
SECTION = re.compile(r'(?:(?:운영|추진|세부|실천|중점|기본|교육|활동|지도|기대|소요|주요|및)[\s·,]*)*(?:(?:목적|목표|방침|방향|계획|내용|방법|개요|근거|배경|일정|시기|대상|예산|효과|평가|환류|조직|현황|필요성|절차|체계)[\s·,및]*)+')          # 사업 안의 소제목


class Editor:
    def __init__(self, book, table, color):
        self.book, self.table = book, table
        self.colors, self.memos, self.sizes = Colors(book.head, color), Memos(book), char_heights(book.head)
        self.tops = {s: book.tops(s) for s in book.sections}
        self.spot = {p: (s, i) for s, tops in self.tops.items() for i, p in enumerate(tops)}       # 최상위 문단 -> 고치기 전의 (구역, 차례)
        self.host = {}      # 넣거나 옮겨 온 문단 -> 그 글을 붙인 문단
        self.owner = {p: x for x in table.get('사업', []) if x.get('범위') for p in self.block(x['범위'])}      # 문단 -> 그 글이 든 사업
        self.leads = {self.block(x['범위'])[0] for x in table.get('사업', []) if x.get('범위')}       # 사업의 제목 문단
        self.alone = set()  # 사업 사이에 따로 세운 글. 붙인 자리의 사업을 따라가지 않는다
        self.loads = {}     # 옮기기, 베끼기(id) -> 옮기거나 베낀 문단들
        self.rows = set()   # 새로 넣은 행의 칸들
        self.guests = []    # 앞장의 특색사업처럼 사업표에 없던 자리에서 통째로 들여온 사업
        self.covered = {}   # 새 부서 -> 표지 문단들
        self.away = set()   # 지우거나 따로 옮긴 문단
        self.cut = set()    # 사업표대로 지웠거나, 딸린 사업이 없어 뺀 문단
        self.gaps = {}      # 지운 문단 -> 그 자리 바로 앞에 남은 문단
        self.left = {}      # 따로 세워 옮긴 문단 -> 떠난 자리 바로 앞에 남은 문단
        self.titles = {}    # 사업 제목 문단 -> 거기서 떼어 낸 묶음 제목 문단
        self.opens, self.ends, self.seats = {}, {}, {}      # 부서의 처음과 끝, 새 사업(id)의 자리에 잠깐 꽂아 두는 표시
        self.marks = set()  # 그 표시 모두
        self.drafts = {}    # 새 사업(id) -> 만들어 둔 문단
        self.anchors = {}   # 바꾸기, 칸, 메모(id) -> 고치기 전에 찾아 둔 글(문단, 칸, 문단의 글, 시작, 끝). 칸을 통째로 고치는 것이면 문단은 None이고 칸의 글이다
        self.edits = {}     # 문단 -> '바꾸기'로 고친 곳들(처음 글에서의 시작, 끝, 늘어난 길이)
        self.pulled = set()        # 적은 주소보다 앞에 붙일 넣기(id)
        self.drawn = {}     # 적은 자리보다 앞에 당겨 붙인 글 -> 적은 자리의 문단. 어느 문단에 붙을지는 도구가 골랐다
        self.renames, self.replaced = {}, {}       # 모두 바꾸기(id) -> 바꿀 이름, 한 번에 바꾼 결과
        self.log = []
        self.first = {root[0] for root in book.sections.values()}
        self.breaks = {p: p.get('pageBreak') for p in self.spot}       # 고치기 전의 쪽 나눔
        self.lists = {}     # 번호 목록 -> 그것을 쓰는 문단들. 글을 옮길 때만 센다
        self.notes = []     # 쪽 맨 위에서 시작하던 쪽지 쪽의 제목. 앞의 '쪽 나눔이 걸린 빈 줄' 덕에 새 쪽이던 것까지
        self.tails = set()  # 사업 바로 뒤에 오는 표지가 있는 쪽의 첫 문단
        self.turns = set()  # 고치기 전에 쪽의 처음에 있던 문단
        self.empty = set()  # 원래 글이 하나도 없던 쪽을 여는 빈 줄. 양면 인쇄로 비워 둔 뒷면일 수 있어 없애지 않는다
        self.heads = self.page_tops()
        for p in self.tails:            # 다음 표지의 쪽을 여는 문단과 표지까지의 빈 줄은 앞 사업의 글이 아니다. 사업이 옮겨 가도 제자리에 남고, 옮겨 온 사업은 그 앞에 놓인다
            self.owner.pop(p, None)
            while p is not None and silent(p):
                self.owner.pop(p, None)
                p = p.getnext()
        self.groups = {}    # 묶음 제목 문단 -> 그 묶음에 든 사업들의 첫 문단
        for x in table.get('사업', []):
            if x.get('범위') and x.get('제목묶음'):
                self.groups.setdefault(self.at(x['제목묶음'])[0], []).append(self.block(x['범위'])[0])
        self.covers = [p for d in table.get('부서', []) if d.get('범위') for p in self.at(d['범위'].split('-')[0])[:1] if p not in self.groups and p not in self.leads]
        self.joined = {h for h in [*self.covers, *self.groups] if h in self.groups.get(h, ())        # 바로 뒤의 글과 한 쪽에 있던 제목
                       or (p := self.follow(h)) is not None and p not in self.heads and p.get('pageBreak') != '1'}
        self.copies, self.fresh, self.titled = set(), set(), set()      # 베껴 넣은 묶음 제목, 새 사업의 문단, 새 사업이 달고 온 묶음 제목
        self.hung = []      # 그 가운데 고침('베끼기')으로 단 묶음 제목
        self.hats = set()   # 그 제목과, 함께 베낀 빈 줄. 같은 자리에 오는 다른 글은 그 앞에 놓는다
        self.signs = set()  # 옮기거나 베껴 온 글 가운데 사업 제목과 묶음 제목
        self.grouped, self.starts = {}, {}          # 표 -> 같은 과제의 줄을 한 칸으로 묶는 열들, 표 -> {열: 본문의 칸이 시작하는 행들}
        self.waiting = []          # 위 줄의 묶음에 이어질지 아직 정하지 않은 행 넣기들
        self.was_called = {}       # 행을 넣을 표의 칸 -> '모두 바꾸기'를 하기 전의 글
        self.joins, self.rows_at = {}, {}          # 행 넣기(id) -> 위 줄의 묶음에 이어질 열들, (표, 행) -> 그 아래에 차례로 넣을 줄마다의 이어질 열들
        self.plans = {}     # 행 넣기(id) -> 새 행에 만들 열들과 그 칸마다 본뜰 칸
        self.values = {}    # 행 넣기(id) -> 새 행의 칸마다 적을 글
        self.laid = {}      # 구역 -> (한 쪽의 높이, 문단마다 줄이 놓인 자리). 고치기 전의 것
        self.grown = {}     # 고칠 표 -> [고치기 전의 높이, 그때 그 쪽에 남아 있던 자리]
        self.fills = {f.get('id'): next((b.get('faceColor') for b in f.iter() if b.tag.endswith('}winBrush')), '') for f in book.head.iter(H+'borderFill')}          # 칸의 바탕색
        names = [*(d['이름'] for d in table.get('부서', [])), *(x.get(k) or '' for x in table.get('사업', []) for k in ('부서', '새부서'))]
        self.depts = {squeeze(n)[0] for n in names}-{''}
        fronts = [p for d in table.get('부서', []) if d.get('범위') for p in self.block(d['범위'])[:FRONT]]
        self.said = {p: saying(p, self.depts) for p in dict.fromkeys([*self.groups, *self.leads, *fronts])}       # 부서 이름이 적힌 표지와 제목의 고치기 전 글
        self.unsigned = []  # 부서 이름을 바꾸지 못한 (제목 문단, 사업)
        self.ranged = any(d.get('범위') for d in table.get('부서', []))      # 부서마다 범위가 있나. 부서 표지가 없는 계획서는 사업에 든 글만 부서 파일에 실린다

    # 주소를 실제 문단으로 미리 바꿔 두므로 앞의 수정 때문에 뒤의 위치가 밀리지 않는다.
    def block(self, value):
        return nodes_at(self.book, value, self.tops)

    def at(self, value):
        return resolve(self.book, value, self.tops)

    def within(self, value):
        """적은 곳의 문단 모두. '전체'면 문서 전체이고, 쉼표로 여러 곳을 이을 수 있다."""
        if value == '전체':
            return [p for tops in self.tops.values() for p in tops]
        return [p for v in several(value) for p in self.block(v)]

    def page_tops(self):
        """쪽 맨 위에서 시작하는 제목. 빈 줄로 쪽을 맞춘 계획서가 많아 한 줄만 늘어도 제목이 쪽 가운데로 밀린다."""
        def line(p):
            seg = p.find(P+'linesegarray/'+P+'lineseg')
            return None if seg is None else seg.get('vertpos')

        def top(p):
            """쪽의 처음인가. 쪽 나눔이 걸린 빈 줄 다음에 제목이 오는 계획서도 있다."""
            while line(p) != '0' and p.get('pageBreak') != '1' and (q := p.getprevious()) is not None and blank(q):
                p = q
            return line(p) == '0' or p.get('pageBreak') == '1'

        def lead(p):
            """p가 빈 줄 말고는 그 쪽의 처음이면 그 쪽의 첫 문단. 쪽 번호나 머리말 설정만 든 문단일 수도 있어, 거기서 끊어야 설정이 앞쪽에 남지 않는다."""
            while line(p) != '0' and p.get('pageBreak') != '1' and (q := p.getprevious()) is not None and silent(q):
                p = q
            return p if line(p) == '0' or p.get('pageBreak') == '1' else None

        every = [line(p) for tops in self.tops.values() for p in tops]
        if every.count('0') > len(every)/2:       # 배치가 계산되지 않은 문서
            return []
        for tops in self.tops.values():
            starts = [n for n, p in enumerate(tops) if line(p) == '0' or p.get('pageBreak') == '1']
            self.turns |= {tops[n] for n in starts}
            self.empty |= {tops[lo] for lo, hi in pairwise(starts) if lo and all(map(silent, tops[lo:hi]))}
        starts = [v for x in self.table.get('사업', []) for v in (x.get('제목묶음'), x.get('범위'))]
        starts += [d['범위'] for d in self.table.get('부서', []) if d.get('범위')]
        titles = [self.at(v.split('-')[0])[0] for v in dict.fromkeys(filter(None, starts))]
        for d in self.table.get('부서', []):          # 마지막 부서 바로 뒤의 부록 표지도 제 쪽에서 시작해야 한다
            for sec, _, hi in spans(d['범위'])[-1:] if d.get('범위') else ():
                titles += [p for p in self.tops[sec][hi:hi+12] if not blank(p)][:1]
        inside = {p for d in self.table.get('부서', []) if d.get('범위') for p in self.block(d['범위'])} if any(d.get('범위') for d in self.table.get('부서', [])) else set()
        titles += [p for tops in self.tops.values() for p in tops if p in inside and '0' in (line(p), p.get('pageBreak') == '1' and '0') and NOTE_PAGE.fullmatch(squeeze(text(p))[0])]
        self.notes = [p for p in inside if NOTE_PAGE.fullmatch(squeeze(text(p))[0]) and top(p)]
        heads = [p for p in dict.fromkeys(titles) if top(p) and p not in self.first]
        for x in self.table.get('사업', []):          # 사업 바로 뒤에 오는 장 표지나 부록 표지. 그 앞에 새 사업을 넣어도 제 쪽에서 시작해야 한다
            for sec, _, hi in spans(x.get('범위'))[-1:]:
                after = next((p for p in self.tops[sec][hi:hi+12] if not silent(p)), None)
                if after is not None and after not in heads and (p := lead(after)) is not None and p not in self.first and p not in heads:
                    self.tails.add(p)
        return [*heads, *(p for p in self.tails if p.get('pageBreak') != '1')]          # 이미 쪽 나눔이 걸려 있으면 그대로 둔다

    def hold_pages(self):
        """쪽 맨 위 제목에 쪽 나눔을 넣고, 그 앞에 쪽을 채우려고 둔 빈 줄을 뺀다. 빈 줄로 조금 내려 둔 제목은 그만큼 올라간다."""
        self.heads = [q for p in self.heads if (q := self.heir(p)) is not None]
        for p in self.heads:
            p.set('pageBreak', '1')
            self.tidy(p)
        for x in self.table.get('사업', []):          # 사업 안에서 새 쪽을 시작하는 자리도 앞의 빈 줄이 밀리면 빈 쪽이 된다
            for p in self.block(x['범위'])[1:] if x.get('범위') else ():
                if not blank(p):
                    self.tidy(p, True)

    def heir(self, p):
        """지우고 그 자리에 새로 적은 글의 첫 문단. 제목을 갈아 끼웠으면 새 제목이다. 지우지 않았으면 그 문단이고, 지우기만 했으면 없다."""
        return p if p.getparent() is not None else next((q for q in self.now() if self.host.get(q) is p and q not in self.alone), None)

    def tidy(self, p, inside=False):
        """새 쪽에서 시작하는 문단 바로 앞의 빈 줄을 뺀다. 쪽을 채우려고 둔 것이라 남으면 빈 쪽이 생긴다. 사업 안의 문단이면 쪽 나눔이 걸린 빈 줄은 둔다."""
        q = p.getprevious() if p.get('pageBreak') == '1' else None
        while q is not None and (q in self.marks or silent(q) and q not in self.first and not (inside and q.get('pageBreak') == '1')):
            before = q.getprevious()
            if q in self.empty:
                q.set('pageBreak', '1')
            elif q not in self.marks and blank(q):            # 머리말 설정이 든 문단은 두고 그 앞의 빈 줄을 뺀다
                self.drop(q)
            q = before

    def drop(self, q):
        """빈 줄을 뺀다. 자리는 늘 문서에 남은 문단에서 찾으므로 뺀 빈 줄을 기억해 둔 곳이 없다."""
        q.getparent().remove(q)
        self.away.add(q)

    def hosts(self, p):
        """p를 붙인 문단, 그 문단을 붙인 문단 … 의 차례."""
        while p in self.host:
            apart, p = p in self.alone, self.host[p]
            yield p
            if apart:           # 따로 세운 글은 붙인 자리에 남으므로 그 문단이 간 곳까지 따라가지 않는다
                return

    def root(self, p):
        """넣거나 옮겨 온 문단이면, 그 자리에 처음부터 있던 문단. 따로 세운 글은 붙인 문단이 다른 곳으로 가도 붙인 자리의 것이다."""
        for q in (p, *self.hosts(p)):
            if q in self.alone and q in self.host:
                return self.host[q]
        return q

    def now(self):
        """지금 문서에 놓인 차례대로의 문단."""
        return [p for sec in sorted(self.book.sections) for p in self.book.tops(sec)]

    def own(self, x):
        """그 사업의 글. 새로 넣은 글도 들고, 다른 곳으로 옮긴 글은 빠진다."""
        return [p for p in self.now() if self.owner.get(p) is x]

    def held(self, value):
        """범위에 남은 문단과 거기에 붙인 글. 지운 문단 자리에 넣은 글도 든다."""
        nodes = set(self.block(value))
        return [p for p in self.now() if self.root(p) in nodes]

    def need(self, dept, what):
        """표지까지 모두 지운 부서에는 아무것도 넣을 수 없다."""
        if dept not in self.ends and any(d['이름'] == dept and d.get('범위') for d in self.table.get('부서', [])):
            raise Problem(f"'{dept}'은(는) 표지까지 모두 지우기로 한 부서라 {what} 넣을 곳이 없습니다. 부서를 남기려면 표지를 '지우기'에서 빼고, 없애려면 남는 부서로 바꿔 적으세요.")

    def called(self, p, dept, short=True):
        """고치기 전 p에 dept라고 적혀 있던 자리에 지금 적힌 이름. '모두 바꾸기'로 부서 이름을 바꿨을 수 있다. 적혀 있지 않았으면 빈 글.
        short면 '교무기획부'를 '교무부'로 줄여 적은 것도 찾는다."""
        now, same = saying(p, self.depts), squeeze(dept)[0]
        plain = (old := self.said.get(p, now)).translate(DOTS)
        words = {m.span(): m[0] for m in LABEL.finditer(plain)}
        mine = [t for t, w in words.items() if in_charge(dept, w) and w not in self.depts-{same}]          # 비슷한 이름의 다른 부서는 뺀다
        # '교육연구부' 안의 '연구부'면 그 말 전체. '유치원/돌봄지원팀'처럼 다른 부서와 함께 적은 것이면 그 이름만
        found = [next((t for t in words if t[0] <= a and b <= t[1] and not self.depts & {*re.split('[·/]', plain[t[0]:a]), *re.split('[·/]', plain[b:t[1]])}), (a, b)) for a, b in spots(old, dept) if '\n' not in old[a:b]]
        found = [t for t in found if t in mine or t not in words] or [t for t in mine if short and words[t][-1] == same[-1] and ASIDE.match(old, t[1]) and not torn(p, dept, self.depts)]
        # 이름만 적힌 칸이 있으면 그 칸, 없으면 맨 뒤에 적힌 것
        spot = max(found, key=lambda t: (old[:t[0]][-1:] in ('', '\n') and old[t[1]:][:1] in ('', '\n'), t), default=None)
        return now[slice(*trace(old, now, *spot))].strip() if spot else ''

    def name_of(self, dept):
        """그 부서를 지금 문서에서 부르는 이름."""
        fronts = [p for d in self.table.get('부서', []) if d['이름'] == dept and d.get('범위') for p in self.block(d['범위'])[:FRONT]]
        nodes = fronts or [self.block(x['범위'])[0] for x in self.table.get('사업', []) if x['부서'] == dept and x.get('범위')]
        names = (name for short in (False, True) for p in nodes if (name := self.called(p, dept, short)) and name in saying(p))          # 줄을 나눠 적은 이름에서는 띄어쓰기를 알 수 없다
        return next(names, dept)

    def sign(self, p, was, now, x):
        """사업 x를 옮기며 제목 p에 적힌 부서 이름 was를 now로 바꾼다. 못 찾았으면 알릴 수 있게 남긴다. 부서를 적지 않는 묶음 제목은 그대로 두면 된다."""
        found = [part for part in lines_of(p, self.depts) if was and was in part.text]
        if found:
            part = unwrapped(next((q for q in found if q.text.strip() == was), found[-1]))
            old, new = re.escape(was), re.escape(now)          # '교육연구부, 학년부'에서 학년부로 옮기면 앞의 이름만 뺀다
            if m := re.search(rf'{old}\s*[,/]\s*(?={new})|(?<={new})\s*[,/]\s*{old}', part.text):
                rewrite(part, *m.span(), '', self.colors)
                return
            rewrite(part, at := part.text.rindex(was), at+len(was), now, self.colors)
            return
        s = saying(p, self.depts)
        names = [m[0] for m in LABEL.finditer(s) if ASIDE.match(s, m.end()) and any(in_charge(d, m[0]) for d in self.depts)]
        if (names or p in self.leads or p in self.host) and not any(in_charge(x['새부서'], w) and w not in self.depts-{squeeze(x['새부서'])[0]} for w in names):          # '과학정보부'는 '정보부'가 아니다
            self.unsigned.append((p, x))

    def home(self, row):
        """새 사업이 들어갈 부서. 위치에 부서 이름을 적었으면 그 부서, 아니면 사업표에 적은 부서."""
        if row.get('위치') in {d['이름'] for d in self.table.get('부서', [])}:
            return row['위치']
        return next((x.get('새부서') or x['부서'] for x in self.table.get('사업', []) if x['번호'] == row.get('사업') and not x.get('범위')), None)

    def beyond(self, p, same=False):
        """p와, 바로 뒤에 꽂아 둔 새 사업의 자리까지 지난 곳. same이면 제 묶음 제목을 달고 온 새 사업 앞에서 멈춘다."""
        others = {s for k, s in self.seats.items() if same and any(q in self.titled for q in self.drafts.get(k, ()))}
        while p.getnext() in self.seats.values() and p.getnext() not in others:
            p = p.getnext()
        return p

    def reserve(self, row):
        """새 사업을 만들어 두고 들어갈 자리를 표시한다. 글을 고치기 전에 하므로 본보기나 앞 문단을 고치고 지우고 옮겨도 된다."""
        seat, where = ET.Element(P+'p'), str(row.get('위치', ''))
        if not re.match(r'\s*\d+/', where) and not self.ranged:
            last = max((s for x in self.table.get('사업', []) if where == (x.get('새부서') or x['부서']) for s in spans(x.get('범위'))), default=None)
            raise Problem("부서 표지가 없는 계획서라 부서 이름으로는 자리를 알 수 없습니다. '위치'에 앞에 올 사업의 마지막 문단 주소를 적으세요."
                          + (f" '{where}'의 마지막 사업은 {last[0]}/{last[2]-1}에서 끝납니다." if last else ''))
        if where != self.home(row):
            self.beyond(self.ahead_of_cover(self.at(where)[0])).addnext(seat)
        self.marks.add(seat)
        self.seats[id(row)], self.drafts[id(row)] = seat, self.compose(row.get('본문'))
        if self.begins_page(self.at(row['본문'][0][0])[0]):        # 본보기로 고른 사업이 새 쪽에서 시작했으면 새 사업도 그렇게
            self.drafts[id(row)][0].set('pageBreak', '1')

    def touched(self, row):
        """고침이 닿은 맨 바깥 문단."""
        para = self.anchors.get(id(row), (None,))[0]
        found = [q for q in [para, *para.iterancestors(P+'p')] if q in self.spot] if para is not None else []
        return found[0] if found else self.block(str(row['위치']).split('#')[0])[0]

    def places(self):
        """지금 문단마다 (문단, (구역, 차례), 놓인 부서). 꽂아 둔 표시도 나오지만 차례에는 세지 않는다."""
        here, opens = [], {m: name for name, m in self.opens.items()}
        for sec in sorted(self.book.sections):
            i = 0
            for p in self.book.tops(sec):
                here += [opens[p]] if p in opens else []
                yield p, (sec, i), here[-1] if here else None
                here = [name for name in here if self.ends[name] is not p]
                i += p not in self.marks

    def dept_of(self, node):
        return next((dept for p, _, dept in self.places() if p is node), None)

    def stand(self, nodes, target):
        """옮기거나 베낄 글이 '뒤에' 자리의 사업에 딸리지 않고 따로 서면 붙일 문단, 아니면 None.
        사업 제목부터 통째로 가져온 글과, 앞장의 특색사업처럼 사업 밖에서 가져와 사업 끝에 붙이는 글이 그렇다. 사업 끝이면 쪽을 채우던 빈 줄 뒤에 붙인다."""
        x = self.owner.get(target)
        body = self.block(x['범위']) if x else []
        end = self.ahead_of_cover(body[-1]) if target in body and all(map(silent, body[body.index(target)+1:])) else None
        if any(n in self.leads for n in nodes):
            return target if end is None else end
        return end if self.ranged and self.owner.get(nodes[0]) is None else None

    def after(self, target, nodes, apart=False, at=None):
        """target과 거기에 먼저 붙인 글 다음에 붙인다. 따로 서는 글이 아니면 target이 든 사업의 글이 되고, 먼저 붙인 따로 서는 글보다 앞에 온다. at은 적은 자리의 문단이다."""
        self.drawn.update(dict.fromkeys(nodes, at) if at is not None and at is not target and not apart else {})
        spot = target
        while target in self.hosts(spot.getnext()) and (apart or spot.getnext() not in self.alone) and spot.getnext() not in self.hats:
            spot = spot.getnext()
        if apart:
            self.alone.update(nodes)
        for n in nodes:
            spot.addnext(n)
            self.host[n] = target           # 옮긴 글에 넣은 줄도 새 자리의 것이다
            if not apart:
                self.owner[n] = self.owner.get(target)
            spot = n

    def strays(self, p, nodes):
        """당겨 붙인 글 p가, 붙은 문단이 든 nodes를 옮기거나 베낄 때 따라가지 않나. 사업의 끝에 적은 글이므로, 적은 자리까지 가져가거나 그 사업을 제목부터 가져갈 때만 따라간다."""
        if p not in self.drawn or self.drawn[p] in nodes:
            return False
        x = self.owner.get(p)
        lead = self.block(x['범위'])[0] if x and x.get('범위') else None
        return lead not in nodes and (lead not in self.away or lead in self.cut)          # 제목을 먼저 옮겼으면 남은 글과 함께 간다

    def lost(self):
        """지우라고 하지 않았는데 문서에서 빠진 글. 빈 줄은 빼고 센다."""
        here, every = set(self.now()), [*(p for tops in self.tops.values() for p in tops), *self.host, *self.fresh]
        return [p for p in dict.fromkeys(every) if p not in here and p not in self.cut and not blank(p)]

    def styles(self, row, lines, like):
        """새 줄마다 따를 문단. '모양'에 주소를 하나 적었으면 모두 그것을, 여럿 적었으면 줄마다 차례로 따른다. 비워 두었으면 like를 따른다."""
        def look(value):        # 칸 주소면 그 칸의 마지막 글
            p, _, tc = self.at(value)
            return next((q for q in ([p] if tc is None else reversed(tc.findall(P+'subList/'+P+'p'))) if own_text(q)), None)

        likes = [*map(look, several(row.get('모양')))] or [like]
        if len(likes) not in (1, len(lines)):
            raise Problem(f"넣을 글은 {len(lines)}줄인데 '모양'에는 주소를 {len(likes)}개 적었습니다. 하나만 적거나 줄마다 하나씩 적으세요.")
        if None in likes:
            raise Problem("새 글이 따를 모양을 찾지 못했습니다. '모양'에 비슷한 문단 주소를 적으세요.")
        return likes if len(likes) == len(lines) else likes*len(lines)

    def compare(self, row):
        """주소만 보고 고치는 작업에 적은 '지금'을 고치기 전 그 자리의 글과 견준다. 문단이나 행 번호를 하나 잘못 세면 승인받지 않은 글이 없어지거나 다른 부서로 간다."""
        said, cut = re.subn(r' …\(모두 [\d,]+자\)$', '', str(row.get('지금') or ''))        # 도구가 긴 글을 채울 때는 앞부분만 적는다
        said, work, where, ends = flat(said), row['작업'], str(row['위치']), {0}
        tc = self.at(where)[2] if work != '행 지우기' and '#' in where else None
        if tc is not None:
            self.anchors[id(row)] = None, tc, cell_text(tc, ' '), 0, 10**9
        if not said and work in ('옮기기', '베끼기'):
            row['지금'] = ' '.join(filter(None, map(spelled, self.block(where))))[:1500]        # 보낸 부서에는 고치기 전의 글로 알린다
        if not said or tc is None and work != '행 지우기' and (work == '칸' or '#' in where):       # 비워 두었으면 도구가 채운다. 칸 주소가 아니면 작업이 알린다
            return
        if work == '행 지우기':          # 몇 칸만 적거나, 위에서 내려온 칸까지 적기도 한다
            tbl, r = self._row(where)
            cells = sorted((c, rr, tc) for (rr, c), tc in cells_of(tbl).items() if rr <= r < rr+int(tc.find(P+'cellSpan').get('rowSpan')))
            nodes, parts = [tc for _, rr, tc in cells if rr == r], [cell_text(tc) for *_, tc in cells]
            now = ' | '.join(map(cell_text, nodes))
        elif tc is not None:
            nodes, parts = [tc], [now := cell_text(tc)]
        else:                           # 표나 글상자가 든 문단은 --show가 보여 주는 차례로 적었을 수 있다
            nodes = self.block(where)
            now, parts = ' '.join(filter(None, map(text, nodes))), [''.join(s.split('] ', 1)[1] for n in nodes for s in readable(0, 0, n))]
        for s in map(flat, parts):
            ends |= {k+len(s) for k in ends if said.startswith(s, k)}
        whole = flat(''.join(map(text, nodes)))
        if len(said) in ends or said == whole or cut and any(s.startswith(said) for s in (whole, flat(''.join(parts)))) or not whole and re.fullmatch(r'\(?(빈줄|빈칸|그림)\)?', said):
            if whole and tc is None and work != '행 지우기':          # 칸을 붙여 적었으면 나눠 적는다. 붙은 채로 두면 담당 이름이 가려지지 않는다
                whole_ = ' '.join(filter(None, map(spelled, nodes)))
                row['지금'] = whole_ if len(whole_) <= 1500 else f'{whole_[:1500]} …(모두 {len(whole_):,}자)'          # 줄였으면 줄였다고 적는다
            return
        now = now if len(now) <= 150 else f'{now[:150]} …(모두 {len(now):,}자)'
        if work == '행 지우기' or said not in whole:
            raise Problem((f'그 자리의 글은 "{now}"입니다. \'지금\'과 다르니' if whole else '그 자리에는 글이 없으니')+' 주소를 다시 보세요.')
        if work in ('옮기기', '베끼기'):        # 긴 범위의 첫 줄만 적기도 한다
            return
        raise Problem(("'칸'은 칸 전체를 바꿉니다. 일부만 고치려면 '바꾸기'를 쓰고, 모두 바꾸려면" if work == '칸' else
                       f"'지우기'는 {'칸을' if '#' in where else '문단을'} 통째로 지웁니다. 한 문장만 빼려면 '바꾸기'로 남을 글을 적고, 모두 지우려면")+f' \'지금\'에 이렇게 적으세요. "{now}"')

    def anchor(self, row):
        """바꾸거나 메모를 달 글을 고치기 전에 찾아 둔다. '바꾸기'의 글이 처음 문서에 없으면 앞의 고침이 만든 글일 수 있어 나중에 찾고, 여러 곳이면 어디인지 알 수 없어 멈춘다."""
        draft = next((self.drafts[id(r)] for r in self.table['고침'] if id(r) in self.drafts and str(row['위치']).strip() == r.get('사업')), None)          # 새 사업의 번호를 적으면 새로 쓴 글에 단다
        nodes = draft or self.block(row['위치'])
        if row['작업'] == '바꾸기' and not find_all(nodes, row['지금']):
            return
        para, a, b = find_note(nodes, row['지금']) if row['작업'] == '메모' else in_para(*find_once(nodes, row['지금'], ''))
        self.anchors[id(row)] = para, next(para.iterancestors(P+'tc'), None), ''.join(part.text for _, part in strips([para])), a, b

    def beside(self, r, row):
        """두 고침이 찾아 둔 글이 한 문단에 있나. 칸을 통째로 고치는 r은 그 칸의 모든 글과 한자리다."""
        mine, other = self.anchors[id(row)], self.anchors.get(id(r))
        return other is not None and other[1] is mine[1] and (other[0] is None or other[0] is mine[0])

    def turn(self, row, todo):
        """고침을 넣을 차례. 글을 먼저 고치고 자리를 바꾼다. 문장을 고친 다음에도 그 안의 날짜는 찾을 수 있지만 거꾸로는 안 되므로, 제 글을 품은 고침이 있으면 그 뒤에 넣는다.
        행 작업은 아래 행부터 해야 위 행의 주소가 밀리지 않는다."""
        work = row['작업']
        if work != '메모' and id(row) in self.anchors:
            *_, a, b = self.anchors[id(row)]
            around = [n for n, r in enumerate(todo) if r['작업'] != '메모' and self.beside(r, row) and (t := self.anchors[id(r)])[3] <= a and b <= t[4]]
            return ORDER.index('바꾸기'), max(around), len(around)
        if work == '바꾸기':              # 처음 글에 없던 것은 맨 나중에, 적은 차례로
            return ORDER.index(work), len(todo), 0
        if work.startswith('행 '):
            return ORDER.index('행 넣기'), -(address(row['위치'])[3] or 0), work == '행 지우기'
        if '#' in str(row['위치']):
            return ORDER.index('메모' if work == '넣기' else work), 0, 0            # 칸 주소는 행이 늘기 전에 써야 한다
        if work == '지우기' and any(r['작업'] in ('옮기기', '베끼기') and '#' not in str(r['위치']) and {*self.block(row['위치'])} < {*self.block(r['위치'])} for r in todo):
            return ORDER.index('넣기'), 1, 0            # 옮기거나 베낄 글의 일부를 빼는 것이면 먼저 뺀다. 범위가 더 넓으면 건질 글을 먼저 옮긴 뒤에 지운다
        if id(row) in self.pulled:          # 앞으로 당겨 붙일 글은, 그 앞 문단에 넣는 다른 글 다음에 온다. 저희끼리는 적은 자리의 차례다
            return ORDER.index(work), .5, self.spot[self.at(row['위치'])[0]]
        if work == '옮기기':            # 앞장 글처럼 따로 서는 글을 먼저 붙여야, 붙인 자리의 사업이 옮겨 가도 제자리에 남는다
            nodes = self.block(row['위치'])
            return ORDER.index(work), any(n in self.leads for n in nodes) or self.stand(nodes, self.at(row['뒤에'])[0]) is None, 0
        return ORDER.index(work), 0, 0

    # ── 작업 ──
    def 바꾸기(self, row):
        """바꿀 글에 줄바꿈이 있으면 첫 줄은 그 자리에, 나머지는 바로 아래에 같은 모양의 문단으로 넣는다. 바꿀 말이 문단 끝까지일 때만 된다."""
        whole = row['바꿀']
        row['바꿀'], *more = whole.split('\n')
        try:
            spot = self.locate(row) if id(row) in self.anchors else find_once(self.block(row['위치']), row['지금'], '')
        finally:
            row['바꿀'], first = whole, row['바꿀']
        if not spot:
            if any(s.strip() for s in more):
                raise Problem("앞의 고침이 이 글을 먼저 바꿔 새 줄을 넣을 자리를 정할 수 없습니다. 두 고침을 하나로 합치거나, 새 줄은 '넣기'로 따로 적으세요.")
            return
        part, a, b = spot
        if more and not squeeze(own_text(part.para))[0].endswith(squeeze(part.text[a:b])[0]):
            raise Problem("바꿀 글에 줄바꿈이 있는데 바꿀 말 뒤에 글이 더 있어 줄을 나눌 수 없습니다. '지금'에 문단 끝까지 적거나, 새 줄은 '넣기'로 따로 적으세요.")
        row['앞뒤'] = [part.text.strip(), (part.text[:a]+whole+part.text[b:]).strip()]      # 부서에는 문장 전체로 보여 준다
        made = [make_paragraph(part.para, self.unmarked(part.para, s), self.colors) for s in more if s.strip()]
        rewrite(part, a, b, first, self.colors)
        if made and part.para in self.spot:
            self.after(part.para, made)
        else:
            for q in reversed(made):
                part.para.addnext(q)

    def locate(self, row):
        """처음 문서에서 찾아 둔 글이 지금 있는 (이어진 글, 시작, 끝). 앞쪽을 먼저 고쳤으면 그만큼 밀린 자리이고, 먼저 고친 것이 그 글을 품었으면 새로 적은 글 안에서 찾는다.
        거기에 바꿀 글이 새로 생겼거나 글이 모두 없어졌으면 할 일이 없다. 둘 다 아니면 어느 고침과 겹치는지 알린다."""
        para, cell, was, a, b = self.anchors[id(row)]
        old, new, edits = row['지금'], row['바꿀'], self.edits.setdefault(para, [])
        first = next((r for r in self.log if self.beside(r, row) and (t := self.anchors[id(r)])[3] < b and a < t[4]), None)
        over = [t for t in edits if t[0] < b and a < t[1]]
        lo, hi, grown = min([a, *(t[0] for t in over)]), max([b, *(t[1] for t in over)]), sum(t[2] for t in over)
        at = lo+sum(n for _, y, n in edits if y <= lo)
        parts, end, rest = strips([para]), at+hi-lo+grown, was[lo:a]+'\n'+was[b:hi]         # rest는 바꿀 글이 전부터 있었는지 볼, 그 말을 뺀 처음 글
        if first and self.anchors[id(first)][0] is None:        # 칸을 통째로 새로 적었다
            parts, at, end, rest = strips(cell.findall(P+'subList/'+P+'p')), 0, 10**9, self.anchors[id(first)][2].replace(was[a:b], '\n', 1)
        around = [(part, max(0, at-n), max(0, end-n)) for n, part in parts]
        there = [(part, x+i, x+j) for part, x, y in around for i, j in spots(part.text[x:y], old)
                 if not in_number(part.text, x+i, x+j) and not any(m.start() <= x+i and x+j <= m.end() for m in re.finditer(re.escape(new), part.text))]
        if first is None or len(there) == 1:
            part, x, y = there[0] if first else widest(parts, at, end)
            edits[:] = [t for t in edits if t not in over]+[(lo, hi, grown+len(new)-y+x)]
            return part, x, y
        left = [part.text[x:y] for part, x, y in around]
        if there or ''.join(left).strip() and squeeze(new)[0] and sum(tally(s, new) for s in left) <= tally(rest, new):
            raise Problem(f"고침 {first.get('순번', '')} \"{str(first.get('지금') or first.get('바꿀'))[:40]}\"이(가) 이 글을 먼저 바꿉니다. 둘을 고침 하나로 합치세요.")
        if '앞뒤' in first and first['위치'] == row['위치']:
            row['앞뒤'] = [widest(parts, at, end)[0].text.strip() if parts else '']*2          # 부서 엑셀에서 먼저 바꾼 고침과 한 줄로 이어진다

    def unmarked(self, like, value):
        """자동 번호나 글머리표가 붙는 문단을 본떴으면 손으로 적은 글머리를 뗀다. 그대로 두면 '- - …'처럼 겹친다."""
        shapes = self.book.head.find('.//'+H+'paraProperties')
        mark = shapes[int(like.get('paraPrIDRef', 0))].find(H+'heading')
        if mark is None or mark.get('type', 'NONE') == 'NONE':
            return value
        return re.sub(r'^\s*(?:[-–▪▸•·∙○●◦◇◆□■]|\d{1,2}[.)]|[가-하][.)]|[①-⑳])\s+', '', value)

    def 넣기(self, row):
        p, _, tc = self.at(row['위치'])
        paras = None if tc is None else tc.findall(P+'subList/'+P+'p')
        near = chain([p], p.itersiblings(preceding=True)) if tc is None else reversed(paras)          # 비워 두면 가까운 앞 문단의 모양
        like = next((q for q in near if own_text(q)), None if tc is None else paras[-1])
        lines = [s for s in str(row['바꿀']).split('\n') if s.strip()]
        made = [make_paragraph(q, self.unmarked(q, s), self.colors) for q, s in zip(self.styles(row, lines, like), lines, strict=True)]
        if tc is None:
            self.after(self.foothold(p), made, at=p)
            return self.number(made)
        for q in reversed(made):
            paras[-1].addnext(q)
        renumber(self.book.head, made, reversed(paras))

    def number(self, nodes, home=None):
        """새 자리에 놓은 글의 자동 번호를 그 사업의 앞뒤 글에 잇는다. 사업을 통째로 가져왔으면 그 안에서만 센다."""
        def near(p, step):
            p = step(p)
            while p is not None and p not in self.leads:
                if p not in self.marks:
                    yield p
                p = step(p)

        lead = next((n for n in nodes if not blank(n)), None)
        whole = any(n in self.leads or n in self.alone for n in nodes) or lead is not None and title_cells(lead) is not None
        renumber(self.book.head, nodes, () if whole else near(nodes[0], lambda p: p.getprevious()), () if whole else near(nodes[-1], lambda p: p.getnext()), home)

    def 칸(self, row):
        _, _, tc = self.at(row['위치'])
        if tc is None:
            raise Problem("칸 주소가 필요합니다. 예 3/25#0:1,2. 행을 빼려면 '행 지우기', 표를 빼려면 표가 든 문단의 주소로 '지우기'를 쓰세요.")
        row['지금'] = row.get('지금') or cell_text(tc, ' ')[:300]        # 무엇이 바뀌었는지 엑셀에서 견줄 수 있게
        set_cell(tc, row['바꿀'], self.colors)

    def _row(self, value):
        _, tbl, _ = self.at(value)
        r = address(value)[3]
        if tbl is None or r is None:
            raise Problem('행 주소가 필요합니다. 예 3/25#0:2')
        if r >= (size := len(tbl.findall(P+'tr'))):
            raise Problem(f'그 행이 없습니다. 이 표는 {size}줄이고, 행은 0부터 {size-1}까지입니다.')
        return tbl, r

    def names_in(self, tc):
        """칸에 적힌 글. 이번에 '모두 바꾸기'로 이름을 바꿨으면 바꾸기 전의 글도 함께 돌려준다. 새 줄에는 어느 이름으로든 적을 수 있다."""
        now = cell_text(tc, '')
        return {squeeze(s)[0] for s in (now, self.was_called.get(tc, now))}

    def join_rows(self):
        """새 행마다 위 줄의 묶음 칸에 이어질 열을 정한다. 칸의 글을 바꾸는 고침을 모두 넣은 뒤, 첫 행을 넣기 전에 한다. 옮긴 사업의 부서 칸을 새 부서로 고쳤으면 옛 부서로 적은 새 줄은 그 칸에 이어지지 않는다."""
        last = {}           # (표, 행) -> 그 아래에 바로 앞서 넣을 줄의 {열: 글}
        for row, tbl, r, cells, values, through in self.waiting:
            cols, groups = [c for c, _ in cells], self.grouped[tbl]
            values = self.values[id(row)] = self.number_groups(tbl, cols, values, [last.get((tbl, r), {}), self.said_at(tbl, r), self.said_at(tbl, r+1)])
            last[tbl, r] = {c: (v, {squeeze(v)[0]}) for c, v in zip(cols, values, strict=True)}
            same, other = set(), set()          # 위 줄에 이어질 묶음 열, 위 줄과 번호가 다른 묶음 열
            for (c, tc), value in zip(cells, values, strict=True):          # 왼쪽부터 견준다. 줄마다 매긴 연번은 묶음과 상관없지만, 묶음의 연번이나 월이 다르면 그 안은 다른 묶음이다
                alike_ = bool(value) and squeeze(value)[0] in self.names_in(tc)
                if any(self.holds(tbl, d, c) for d in other) or not alike_ and not SERIAL.fullmatch(value):
                    break
                if c in groups and (value or cell_text(tc, '')):
                    (same if alike_ else other).add(c)
            above = self.rows_at.setdefault((tbl, r), [])          # 같은 행 아래에 이 줄보다 위에 올 줄들. 그 가운데 새 묶음을 여는 줄이 있으면 위 묶음에 이어질 수 없다
            self.joins[id(row)] = same.intersection(*above) if above else same
            above.append(self.joins[id(row)] | through)
        self.waiting.clear()

    def said_at(self, tbl, r):
        """그 행을 지나는 칸들의 {열: (글, 견줄 글들)}"""
        return {c: (cell_text(tc, ''), self.names_in(tc)) for (rr, c), tc in cells_of(tbl).items() if rr <= r < rr+int(tc.find(P+'cellSpan').get('rowSpan'))}

    def number_groups(self, tbl, cols, values, nears):
        """묶음마다 하나인 연번이나 월을 비워 둔 새 줄에, 같은 묶음(과제)인 곁의 줄의 번호를 적는다. 빈 채로 두면 번호 칸이 하나 더 생기고 과제 칸까지 갈라진다. nears는 바로 앞에 넣을 줄과 위아래 줄이다."""
        values, groups, starts = [s.strip() for s in values], self.grouped[tbl], self.starts[tbl]
        for n, c in enumerate(cols):
            kin = [(d, squeeze(v)[0]) for d, v in zip(cols, values, strict=True) if d != c and d in groups and starts[d] <= starts[c]]          # 이 번호의 줄들을 품은 묶음들
            if c in groups and not values[n] and any(starts[d] == starts[c] for d, _ in kin):
                values[n] = next((near[c][0] for near in nears if c in near and SERIAL.fullmatch(near[c][0]) and all(d in near and v in near[d][1] for d, v in kin)), '')
        return values

    def holds(self, tbl, d, c):
        """d열의 번호가 달라지면 c열의 묶음도 갈라지나. 합친 칸이 시작하는 줄로 안다. 연번은 맨 왼쪽에 있어도 과제마다 하나일 때가 많아, 연번이 다르다고 여러 과제를 묶은 큰 과제까지 갈라지지는 않는다."""
        return not self.starts[tbl][c] < self.starts[tbl][d]

    def group_columns(self, tbl):
        """같은 과제나 갈래의 줄을 한 칸으로 묶는 열. 고치기 전의 표에서 정한다. 본문에 합친 칸이 있는 열, 그리고 과제 번호('1-2-2. 이름')가 적힌 열과 그 왼쪽이다.
        과제마다 줄이 하나뿐이면 합친 칸이 없다. 같은 이름을 줄마다 되풀이해 적은 열은 묶지 않는다."""
        if tbl not in self.grouped:
            grid, body = cells_of(tbl), headless(tbl)[0]
            merged = {c for (_, c), tc in body.items() if tc.find(P+'cellSpan').get('rowSpan') != '1'}
            coded = max((c for (r, c), tc in grid.items() if r and re.match(r'\s*\d+(?:-\d+)+[.)]?\s*[가-힣A-Za-z]', cell_text(tc, ' '))), default=-1)
            again = {c for (r, c), tc in grid.items() if r and (above := grid.get((r-1, c))) is not None and (said := squeeze(cell_text(tc, ''))[0]) and said == squeeze(cell_text(above, ''))[0]}
            plain = {c for _, c in grid if all(SERIAL.fullmatch(cell_text(tc, ' ')) for (_, k), tc in body.items() if k == c and tc.find(P+'cellSpan').get('colSpan') == '1')}          # 연번 열. 줄 전체를 합친 소제목은 빼고 본다
            self.grouped[tbl] = merged | {c for _, c in grid if c <= coded}-again-plain
            self.starts[tbl] = {c: {r for (r, k), tc in body.items() if k == c and tc.find(P+'cellSpan').get('colSpan') != tbl.get('colCnt')} for _, c in grid}
        return self.grouped[tbl]

    def plan_row(self, row):
        """새 행에 만들 칸을 고치기 전의 표로 정해 둔다. 아래 행을 먼저 넣거나 지우면 걸친 칸의 길이가 달라져, 적은 글이 옆 칸으로 밀린다.
        여러 행에 걸친 칸은 새 행까지 늘어나므로 새로 만들지 않는다. 그 칸들이 이 행에서 끝나고 글을 칸 수대로 다 적었으면 새 묶음을 시작한다."""
        tbl, r = self._row(row['위치'])
        across = sorted((c, rr, rr+int(tc.find(P+'cellSpan').get('rowSpan'))-1, tc) for (rr, c), tc in cells_of(tbl).items())
        source = [(c, tc) for c, top, end, tc in across if top == end == r]
        closing = [(c, tc) for c, top, end, tc in across if top < end == r]
        values, body = str(row['바꿀']).split('|'), [(c, tc) for c, top, _, tc in across if top == r+1]
        few = len(body) <= len(source)+len(closing) and (r >= headless(tbl)[1] or bool(body) and TOTAL.match(squeeze(cell_text(body[0][1], ''))[0]))          # 옆으로 합친 '계' 줄처럼 칸이 적은 줄. 그 꼴로 넣으면 칸 하나를 빠뜨린 글이 옆 칸으로 밀린다
        if not few and len(values) not in (len(source), len(source)+len(closing)) and len(values) == len(body) and all(end <= r for _, top, end, _ in across if top <= r):          # 두 열을 합친 제목 칸 아래에는 본문 첫 행의 꼴로 넣는다
            self.plans[id(row)], self.joins[id(row)] = (None, None, {c: copy.deepcopy(tc) for c, tc in body}), set()
            self.group_columns(tbl)
            return
        group = bool(closing) and len(values) == len(source)+len(closing)           # 바깥 묶음은 이어지고 안쪽 묶음만 끝나는 자리도 있다
        if len(values) != len(source) and not group:
            names = ' | '.join(cell_text(tc, ' ')[:12] or '빈칸' for _, tc in source)
            raise Problem(f'새 행에 적을 칸은 {len(source)}개({names})인데 글은 {len(values)}개입니다. '
                          '여러 행에 걸친 칸은 빼고 | 로 나눠 맞추세요.'
                          + (f" 새 묶음을 시작하려면 이 행에서 끝나는 칸({', '.join(cell_text(tc, ' ')[:12] or '빈칸' for _, tc in closing)})까지 {len(source)+len(closing)}개를 적으세요." if closing else ''))
        if not source and not group:
            raise Problem('이 행의 칸은 모두 여러 행에 걸쳐 있어 베낄 수 없습니다. 다른 행 아래에 넣으세요.')
        cells = sorted([*source, *(closing if group else [])], key=lambda t: t[0])
        self.group_columns(tbl)
        self.waiting.append((row, tbl, r, cells, values, {c for c, _ in closing} if not group else set()))
        self.plans[id(row)] = {c for c, _ in source}, {c for c, _ in closing} if group else set(), {c: copy.deepcopy(tc) for c, tc in self.looks(cells_of(tbl), r, cells).items()}

    def room_below(self, p):
        """고치기 전에, 표가 든 문단 p가 놓인 쪽에 남아 있던 자리. 표가 쪽을 넘어 갈라졌거나 배치를 알 수 없으면 None이다."""
        sec, i = self.spot[p]
        if not self.heads:
            return None
        if sec not in self.laid:
            self.laid[sec] = placed(self.book.sections[sec])
        (full, spots), tops = self.laid[sec], self.tops[sec]
        if len(spots[i]) != 1:
            return None
        end = sum(spots[i][0][:2])
        for q, lines in zip(tops[i+1:], spots[i+1:]):
            if q.get('pageBreak') == '1' or not lines or lines[0][0] <= spots[i][0][0]:          # 위로 되돌아가면 다음 쪽이다
                break
            end = end if blank(q) else sum(lines[-1][:2])
        return full-end

    def slim(self):
        """줄을 넣거나 칸을 고쳐 제 쪽을 넘치게 된 표는, 글보다 넉넉하던 행 높이를 고르게 낮춰 원래 쪽에 둔다. 앞쪽 총괄표나 부서 표지의 표가 한 쪽에 꼭 맞춰져 있으면 한 줄만 늘어도 제목만 남은 쪽이 생긴다."""
        for tbl, (was, room) in self.grown.items():
            if room is None:
                continue
            rows, pitch = defaultdict(list), Counter(int(s.get('vertsize'))+int(s.get('spacing') or 0) for s in tbl.iter(P+'lineseg')).most_common(1)
            for (r, _), tc in cells_of(tbl).items():
                if tc.find(P+'cellSpan').get('rowSpan') == '1':
                    rows[r].append(tc)
            high = {r: max(int(tc.find(P+'cellSz').get('height')) for tc in cells) for r, cells in rows.items()}
            want = {r: max(written_height(tc, tbl) or needed_height(tc, tbl, self.sizes, pitch[0][0] if pitch else 0) for tc in cells) for r, cells in rows.items()}
            need = sum(max(high[r], want[r]) for r in rows)-was-room+300          # 글이 칸보다 높으면 한글이 열 때 행을 늘린다
            spare = {r: max(0, high[r]-max(1.1*want[r], .6*high[r])) if r else 0 for r in rows}
            for (r, _), tc in cells_of(tbl).items():          # 아래로 합친 칸의 글이 들어갈 높이도 남긴다
                over = [k for k in range(r, r+int(tc.find(P+'cellSpan').get('rowSpan'))) if k in spare]
                if len(over) > 1 and (sure := sum(spare[k] for k in over)):
                    left = sum(high[k] for k in over)-1.05*(written_height(tc, tbl) or needed_height(tc, tbl, self.sizes, pitch[0][0] if pitch else 0))
                    spare.update({k: spare[k]*max(0, left)/sure for k in over if left < sure})
            if need <= 300 or sum(max(high[r], want[r]) for r in rows) <= was or sum(spare.values()) < need:
                continue
            cut = {r: int(n*need/sum(spare.values())) for r, n in spare.items()}
            for (r, _), tc in cells_of(tbl).items():
                size, n = tc.find(P+'cellSz'), int(tc.find(P+'cellSpan').get('rowSpan'))
                size.set('height', str(max(1, int(size.get('height'))-sum(cut.get(k, 0) for k in range(r, r+n)))))
            if (size := tbl.find(P+'sz')) is not None:
                size.set('height', str(int(size.get('height'))-sum(cut.values())))

    def watch(self, row):
        """고칠 표마다 고치기 전의 높이와, 그 쪽에 남아 있던 자리를 적어 둔다."""
        p, tbl, _ = self.at(row['위치'])
        if tbl is not None and tbl not in self.grown and p in self.spot:
            rows = defaultdict(int)
            for (r, _), tc in cells_of(tbl).items():
                if tc.find(P+'cellSpan').get('rowSpan') == '1':
                    rows[r] = max(rows[r], int(tc.find(P+'cellSz').get('height')))
            self.grown[tbl] = [sum(rows.values()), self.room_below(p)]

    def looks(self, grid, r, source):
        """새 행의 칸마다 본뜰 칸. 제목 행 바로 아래면 본문 행을 따르고, 그림이나 표가 든 칸은 본뜨지 않는다."""
        rows = defaultdict(dict)
        for (k, c), tc in grid.items():
            rows[k][c] = tc

        def face(k):            # 그 행에 가장 많은 (바탕, 글자 크기)
            return Counter((self.fills.get(tc.get('borderFillIDRef'), ''), max((self.sizes.get(run.get('charPrIDRef'), 0) for run in tc.iter(P+'run')), default=0)) for tc in rows[k].values()).most_common(1)[0][0] if rows.get(k) else None

        def heading(k):
            alone = k == 1 and len(rows[0]) == 1          # 맨 위 행에 표 이름만 적은 표
            return k == 0 or alone or all(tc.get('header') == '1' for tc in rows[k].values()) or heading(k-1) and face(k) == face(k-1) != face(k+1)

        def plain(tc):
            return all(n.tag in (P+'t', P+'ctrl') for q in tc.findall(P+'subList/'+P+'p') for n in q.findall(P+'run/*'))

        def fits(k):
            return all(c in rows[k] and rows[k][c].find(P+'cellSpan').get('colSpan') == tc.find(P+'cellSpan').get('colSpan') and plain(rows[k][c]) for c, tc in source)

        if not heading(r) and all(plain(tc) for _, tc in source):
            return dict(source)
        near = [*range(r+1, max(rows, default=0)+1), *(k for k in range(r-1, 0, -1) if not heading(k))]
        return next(({c: rows[k][c] for c, _ in source} for k in near if fits(k)), dict(source))

    def 행넣기(self, row):
        self.join_rows()
        tbl, r = self._row(row['위치'])
        (single, closing, models), trs, grid = self.plans[id(row)], tbl.findall(P+'tr'), cells_of(tbl)
        values = self.values.get(id(row)) or [s.strip() for s in str(row['바꿀']).split('|')]
        across = {c: (rr, tc) for (rr, c), tc in grid.items() if rr <= r < rr+int(tc.find(P+'cellSpan').get('rowSpan'))}
        whole = single is None          # 제목 행과 칸이 다른 본문 첫 행의 위에 넣는다
        source = [(c, grid[r+1, c]) for c in sorted(models)] if whole else [(c, across[c][1]) for c in sorted(single | closing)]
        merged = self.grouped[tbl]
        same = self.joins[id(row)]          # 위 줄과 같은 묶음이면 칸을 새로 만들지 않고 늘린다. 같은 과제 이름이 두 칸에 나오지 않게 한다
        source, values = [t for t in source if t[0] not in same], [v for t, v in zip(source, values, strict=True) if t[0] not in same]
        together = all(across[c][0]+int(across[c][1].find(P+'cellSpan').get('rowSpan'))-1 > r for c in same)          # 위의 묶음이 아래 행까지 이어지면 그 안의 작은 묶음은 아래 줄과 같을 수 있다
        if not whole and any(across[c][0]+int(tc.find(P+'cellSpan').get('rowSpan'))-1 > r for c, tc in source):
            raise Problem('같은 행 아래에 넣는 다른 줄이 위의 묶음에 이어집니다. 그 줄에도 묶음 칸의 글을 적으세요.')
        longer = []
        for (rr, c), tc in grid.items():
            addr, sp = tc.find(P+'cellAddr'), tc.find(P+'cellSpan')
            if rr > r:
                addr.set('rowAddr', str(rr+1))
            elif not whole and rr+int(sp.get('rowSpan'))-1 >= r and c not in {k for k, _ in source}:
                sp.set('rowSpan', str(int(sp.get('rowSpan'))+1))
                longer.append(tc.find(P+'cellSz'))
        made, joining, other = ET.Element(P+'tr', dict(trs[r].attrib)), [], set()
        height, tall = 0, max((cell_height(tc, self.sizes) for _, tc in source if tc.find(P+'cellSpan').get('rowSpan') == '1'), default=0)
        for (c, _), value in zip(source, values, strict=True):
            cell = copy.deepcopy(models[c])
            sp = cell.find(P+'cellSpan')
            size = cell.find(P+'cellSz')
            size.set('height', str(int(size.get('height'))//int(sp.get('rowSpan'))))
            height = max(height, int(size.get('height')))
            sp.set('rowSpan', '1')
            cell.set('header', '0')         # 쪽마다 되풀이되는 제목 행을 본떴어도 새 행은 되풀이하지 않는다
            cell.find(P+'cellAddr').set('rowAddr', str(r+1))
            for q in cell.iter(P+'p'):
                for f in list(q.iter(P+'fieldBegin'))+list(q.iter(P+'fieldEnd')):
                    f.getparent().getparent().remove(f.getparent())
            set_cell(cell, value, self.colors)
            made.append(cell)
            below = grid.get((r+1, c))          # 바로 아래 행과 묶음이 같으면 묶음 칸 하나로 합친다. 왼쪽 묶음이 다르면 예산이나 횟수가 같아도 다른 칸이다
            alike_ = below is not None and bool(value) and below.find(P+'cellSpan').get('colSpan') == sp.get('colSpan') and squeeze(cell_text(cell, ''))[0] in self.names_in(below)          # 옆으로 합친 너비가 다르면 글이 같아도 한 칸이 될 수 없다
            if together and alike_ and (c in merged or closing and c in closing and below in self.rows) and not any(self.holds(tbl, d, c) for d in other):
                joining.append((cell, below))
            elif not alike_ and not SERIAL.fullmatch(value):
                together = False
            elif not alike_ and c in merged and (value or below is not None and below not in self.rows and cell_text(below, '')):          # 번호가 다른 묶음
                other.add(c)
        need = max((cell_height(tc, self.sizes) for tc in made if all(tc is not a for a, _ in joining)), default=0)
        same = height-(tall-need if tall > 1.4*need else 0)          # 옆 행과 높이를 맞추되, 본뜬 행이 여러 줄이면 그만큼 낮춘다. 모자라면 hwp.py fit이 늘린다
        height = max(min(height, need), same if same <= 2*need else need)
        for tc in made:
            tc.find(P+'cellSz').set('height', str(height))
        for cell, below in joining:
            span, size = 1+int(below.find(P+'cellSpan').get('rowSpan')), height+int(below.find(P+'cellSz').get('height'))
            below.getparent().remove(below)
            if below not in self.rows:          # 처음부터 있던 묶음 칸은 글과 모양 그대로 새 행으로 끌어올린다
                made.replace(cell, below)
                below.find(P+'cellAddr').set('rowAddr', str(r+1))
                cell = below
            cell.find(P+'cellSpan').set('rowSpan', str(span))
            cell.find(P+'cellSz').set('height', str(size))
        self.rows.update(tc for tc in made if all(tc is not b for _, b in joining))
        for size in longer:
            size.set('height', str(int(size.get('height'))+height))
        for z in tbl.iter(P+'cellzone'):
            a, b = int(z.get('startRowAddr')), int(z.get('endRowAddr'))
            z.set('startRowAddr', str(a+(a > r)))
            z.set('endRowAddr', str(b+(b > r or b == len(trs)-1)))
        trs[r].addnext(made)
        tbl.set('rowCnt', str(int(tbl.get('rowCnt'))+1))
        size = tbl.find(P+'sz')
        if size is not None:
            size.set('height', str(int(size.get('height'))+height))

    def 행지우기(self, row):
        tbl, r = self._row(row['위치'])
        grid = cells_of(tbl)
        if len(tbl.findall(P+'tr')) == 1:
            raise Problem("행이 하나 남은 표입니다. 표를 없애려면 '지우기'로 문단을 지우세요.")
        heirs = [(c, tc) for (rr, c), tc in grid.items() if rr == r and tc.find(P+'cellSpan').get('rowSpan') != '1']       # 여러 행에 걸친 칸이 시작되는 행이면 그 칸은 다음 행이 넘겨받는다
        through = [int(tc.find(P+'cellSz').get('height'))//int(tc.find(P+'cellSpan').get('rowSpan')) for (rr, _), tc in grid.items()
                   if rr < r <= rr+int(tc.find(P+'cellSpan').get('rowSpan'))-1]       # 위에서 내려온 칸뿐인 행도 있다
        height = max((int(tc.find(P+'cellSz').get('height')) for (rr, _), tc in grid.items() if rr == r and tc not in [q for _, q in heirs]), default=min(through, default=0))
        for (rr, _), tc in grid.items():
            addr, sp = tc.find(P+'cellAddr'), tc.find(P+'cellSpan')
            if rr > r:
                addr.set('rowAddr', str(rr-1))
            elif rr <= r <= rr+int(sp.get('rowSpan'))-1 and sp.get('rowSpan') != '1':
                sp.set('rowSpan', str(int(sp.get('rowSpan'))-1))
                size = tc.find(P+'cellSz')
                size.set('height', str(max(0, int(size.get('height'))-height)))
        for z in tbl.iter(P+'cellzone'):
            a, b = int(z.get('startRowAddr')), int(z.get('endRowAddr'))
            z.set('startRowAddr', str(a-(a > r)))
            z.set('endRowAddr', str(max(0, b-(b >= r))))
        gone = tbl.findall(P+'tr')[r]
        for c, tc in heirs:
            below = tbl.findall(P+'tr')[r+1]
            gone.remove(tc)
            below.insert(next((k for k, q in enumerate(below) if int(q.find(P+'cellAddr').get('colAddr')) > c), len(below)), tc)
        row['지금'] = row.get('지금') or ' | '.join(cell_text(tc) for tc in gone.findall(P+'tc'))
        tbl.remove(gone)
        tbl.set('rowCnt', str(int(tbl.get('rowCnt'))-1))
        size = tbl.find(P+'sz')
        if size is not None:
            size.set('height', str(max(0, int(size.get('height'))-height)))

    def opens_next(self, p, gone):
        """글이 없는 문단 p가, 함께 지우지 않아 남는 표지의 쪽을 여는가. 표지 글 자신이나, 표지까지 지울 때의 여는 문단은 지운다."""
        if p not in self.tails or not silent(p):
            return False
        sec, i = self.spot[p]
        after = next((q for q in self.tops[sec][i+1:] if not silent(q)), None)
        return after is not None and after not in gone and after not in self.cut

    def whole_page(self, nodes):
        """지울 글이 쪽을 통째로 차지하던 것이면 (그 쪽을 열던 '쪽 감추기' 문단과 빈 줄, 다음 쪽의 첫 문단). 구역의 마지막 쪽이면 다음 쪽은 None이다. 아니면 ([], None).
        감추기 문단은 읽기 파일에 나오지 않아 지울 범위에서 빠지기 쉽다. 남으면 그것만 든 빈 쪽이 된다."""
        spots = sorted(self.spot[n] for n in nodes if n in self.spot)
        if not spots or spots[0][0] != spots[-1][0]:
            return [], None
        tops, lo, hi = self.tops[spots[0][0]], spots[0][1], spots[-1][1]+1
        while lo and tops[lo] not in self.turns and tops[lo-1] in self.cut:          # 한 쪽의 글을 여러 줄로 나눠 지우기도 한다
            lo -= 1
        while hi < len(tops) and tops[hi] not in self.turns and tops[hi] in self.cut:
            hi += 1
        top, low = lo, hi
        while top and tops[top] not in self.turns and silent(tops[top-1]):
            top -= 1
        while low < len(tops) and tops[low] not in self.turns and silent(tops[low]):
            low += 1
        if tops[top] not in self.turns or low < len(tops) and tops[low] not in self.turns:
            return [], None
        return [p for p in tops[top:lo] if {x.tag for c in p.iter(P+'ctrl') for x in c} <= {P+'pageHiding'}], tops[low] if low < len(tops) else None

    def 지우기(self, row):
        if '#' in str(row['위치']):              # 칸에는 문단이 하나는 있어야 하므로 글만 비운다
            row['바꿀'] = ''
            return self.칸(row)
        nodes = self.block(row['위치'])
        self.keep_title(nodes)
        nodes = [n for n in nodes if n not in self.away and not self.opens_next(n, nodes)]      # 다른 곳으로 먼저 옮긴 문단과, 남는 표지의 쪽을 여는 문단은 남긴다
        openers, after = self.whole_page(nodes)
        self.free(nodes)
        row['지금'] = row.get('지금') or ' '.join(filter(None, map(spelled, nodes)))[:300]     # 무엇을 뺐는지 부서가 알 수 있게
        for n in nodes:             # 같은 자리에 새로 넣은 글은 남긴다
            if n.getparent() is not None:
                self.gaps[n] = n.getprevious()
                n.getparent().remove(n)
        self.away.update(nodes)
        self.cut.update(nodes)
        for q in openers:
            if q.getparent() is not None and q not in self.first:
                self.drop(q)
                self.cut.add(q)
        if after is not None and after.getparent() is not None and after not in self.first and after not in self.owner:          # 쪽을 통째로 뺐으면 그다음 글은 전처럼 새 쪽에서 시작한다
            after.set('pageBreak', '1')
            self.tidy(after)

    def 옮기기(self, row):
        if '#' in str(row['위치']):
            raise Problem("칸 안의 글은 옮길 수 없습니다. 받을 곳에 '넣기'로 적고, 있던 칸은 '칸'으로 고치세요.")
        nodes, target = self.block(row['위치']), self.spot_after(row['뒤에'])
        row['떠난부서'] = next((d['이름'] for d in self.table.get('부서', []) if covers(d.get('범위'), *self.spot[nodes[0]])), '')          # 사업에 들지 않은 글(묶음 제목)도 어느 부서에서 왔는지 알린다
        self.keep_title(nodes)
        roots = {n for n in nodes if n not in self.away or n in self.cut}          # 지운 줄 자리에 넣은 글도 데려간다
        nodes = [n for n in nodes if n not in self.away]      # 먼저 옮긴 문단은 옮긴 곳에 둔다

        def rides(q):       # 거기에 붙인 글까지. 따로 세운 글과, 도구가 거기에 당겨 붙인 글은 따라가지 않는다
            up = [q, *self.hosts(q)]
            if q in self.drawn and up[-1] in self.spot and silent(up[-1]):          # 사업 끝의 빈 줄에 붙었으면 그 앞의 글을 본다
                sec, i = self.spot[up[-1]]
                up += [z for z in self.tops[sec][:i] if not silent(z)][-1:]
            return next((z in roots for z in up if z in roots or z in self.alone or self.strays(z, roots)), False)

        moved = [q for up in dict.fromkeys(n.getparent() for n in nodes) for q in up if rides(q)]
        if target in moved and target is not self.at(row['뒤에'])[0]:         # 뒤에 적은 문단을 먼저 지워, 그 앞에 남은 것이 옮길 글 자신이다
            target = moved[0].getprevious()
        if not nodes or target in moved:
            raise Problem('옮길 범위 안으로는 옮길 수 없습니다.' if nodes else '이미 다른 곳으로 옮긴 문단입니다.')
        for x in self.table.get('사업', []):          # 사업을 통째로 옮기면 옮긴 곳에서도 새 쪽에서 시작한다
            if x.get('범위') and x.get('제목묶음') and self.block(x['범위'])[0] is nodes[0]:
                head = self.titles.get(nodes[0]) if nodes[0] in self.titles else self.at(x['제목묶음'])[0]
                if head not in nodes and self.begins_page(nodes[0]):
                    self.heads.append(nodes[0])
        while target in self.left and (any(n in self.leads for n in nodes) or self.owner.get(nodes[0]) is None):          # 두 사업을 맞바꾸면 떠난 사업이 있던 자리에 놓는다
            target = self.left[target]
        spot = self.stand(nodes, target)
        self.left.update(dict.fromkeys(moved, moved[0].getprevious()) if spot is not None else {})
        self.pull(moved)
        self.away.update(nodes)
        for q in [q for q in self.drawn if self.host.get(q) in moved and q not in moved]:          # 붙어 있던 문단이 떠났으면 그 앞에 남은 글에 붙인다
            p = q.getprevious()
            while p in self.marks or p in self.drawn:
                p = p.getprevious()
            self.host[q] = self.root(p)
        self.after(target if spot is None else spot, moved, spot is not None, self.at(row['뒤에'])[0])
        for p, (ref, *_) in counted(self.book).items() if not self.lists else ():
            self.lists.setdefault(ref, set()).add(p)
        self.number(moved, self.lists)
        self.land(row, moved, spot is not None)
        for n in nodes if any(n in self.covers for n in nodes) else ():         # 부서를 표지까지 통째로 옮겼으면 자리만 바뀐 것이다
            self.host.pop(n, None)

    def ahead_of_cover(self, p):
        """사업의 마지막 문단이 다음 표지의 쪽에 놓인 빈 줄이면, 그 앞 문단. 거기에 붙여야 표지가 제 쪽에서 시작한다. 거기에 먼저 붙인 글이나 새 사업의 자리가 있으면 그것을 붙인 문단이다."""
        q = p
        while q is not None and silent(q) and q not in self.tails:
            q = q.getprevious()
        if q not in self.tails or not silent(q):
            return p
        q = q.getprevious()
        while q is not None and q in self.marks:
            q = q.getprevious()
        return p if q is None else self.root(q)

    def foothold(self, p):
        """'넣기'의 글을 붙일 문단. 적은 주소가 어느 사업 범위의 끝이어도 그 빈 줄이 다음 표지의 쪽에 놓여 있으면, 앞쪽에 있는 그 사업의 마지막 글이다. 표지의 쪽에 두면 맡은 부서의 파일에서 빠진다."""
        inside = any(covers(x.get('범위'), *self.spot[p]) for x in self.table.get('사업', []))
        q = self.ahead_of_cover(p) if inside else p
        while q is not p and blank(q) and q not in self.leads and q.getprevious() is not None and self.host.get(q.getnext()) is not q:          # 쪽을 채우려고 둔 빈 줄. 거기에 먼저 넣은 글이 있으면 그 글 다음이다
            q = q.getprevious()
        return q

    def aim(self, row):
        """'넣기'의 자리를 고치기 전에 본다. 앞으로 당겨 붙일 것이면 적어 둔다."""
        p, _, tc = self.at(row['위치'])
        if tc is None and self.foothold(p) is not p:
            self.pulled.add(id(row))

    def spot_after(self, value):
        """'뒤에'의 문단. 먼저 지운 문단이면 그 앞에 남은 문단이다."""
        p = self.ahead_of_cover(self.at(value)[0])
        while p in self.gaps and p.getparent() is None:
            p = self.gaps[p]
        if p is None:
            raise Problem(f"'뒤에'에 적은 {value}까지 앞의 글을 모두 지우기로 했습니다. 남는 문단의 주소를 적으세요.")
        return p

    def headings(self, nodes, sources, named):
        """사업 없이 온 묶음 제목들. 사업이 함께 왔으면 빈 목록이다. sources는 nodes마다의 베끼기 전 문단이고, named는 번호가 붙은 제목들이다."""
        groups = [n for n, q in zip(nodes, sources, strict=True) if q in self.groups and q not in self.leads]
        if any(q in self.leads or q in self.owner and q not in self.groups and not blank(q) for q in sources):          # 제목이 표가 아닌 사업은 named에 없다
            return []
        if groups:
            return [] if any(n not in groups for n in named) else groups
        steps = min((n for x in self.table.get('사업', []) if (n := plain_code(x).count('-'))), default=0)          # 사업표에 묶음 제목으로 적히지 않은 것은 번호의 마디로 안다
        codes = [found[0] for found in named.values()]          # 묶음 제목이 잇달면 뒤의 번호는 앞의 아래 번호다('3'과 '3-2'). '1. 목적', '2. 아침 독서' 같은 소제목 상자는 본문이다
        alone = all(blank(n) or n in named for n in nodes) and all(b.startswith(a+'-') for a, b in pairwise(codes)) and not any(SECTION.fullmatch(found[1]) for found in [*named.values()][1:])
        return [*named] if alone and all(found[0].count('-') < steps for found in named.values()) else []

    def below(self, p):
        """묶음 제목 p의 바로 아래에 오는 사업. 제목이 잇달아 있으면 지나친다. 없으면 None"""
        above, q = {*self.copies, *self.titles.values(), *(h for h in self.groups if h not in self.leads)}, self.follow(p)
        while q in above:
            q = self.follow(q)
        return self.owner.get(q)

    def under_hung(self, p):
        """p가 고침으로 새로 단 묶음 제목 아래에 있나"""
        heads = {*self.groups, *self.titles.values(), *self.copies, *self.covers}
        return p not in self.groups and next((q for q in p.itersiblings(preceding=True) if q in heads), None) in self.hung

    def land(self, row, nodes, apart, sources=None):
        """옮기거나 베낀 글을 적어 두고, 받은 부서가 알아보게 칠한다. 앞장의 특색사업처럼 사업표에 없던 사업이 통째로 왔으면 그 부서의 사업으로 적는다. 묶음 제목만 왔으면 사업이 아니다. sources는 베끼기 전의 문단들이다."""
        self.loads[id(row)], sources = nodes, sources or nodes
        real, whole = [n for n in nodes if not blank(n)], any(n in self.leads for n in nodes)
        named = {n: found for n in real if (found := title_cells(n) or boxed_title(n))} if not whole else {}
        hung = [] if whole else self.headings(nodes, sources, named)
        row.pop('_제목만', None)
        if hung:
            row['_제목만'] = True
            new = [(n, q) for n, q in zip(nodes, sources, strict=True) if n in hung and n not in self.groups]
            self.hung += [n for n, _ in new]
            self.copies.update(n for n, _ in new)
            self.joined.update(n for n, q in new if q in self.joined or q not in self.groups)
            for n in (n for n, _ in new if n in self.joined):          # 아래 사업이 새 쪽에서 시작하던 것이면 settle이 그 쪽 나눔을 제목으로 올린다
                n.set('pageBreak', '0')
        apart = apart and not hung
        titles = named if apart else {}

        tall = self.title_size
        usual = {tall(q) for q in self.leads}
        titles = {n: found for n, found in titles.items() if tall(n) in usual} or titles          # 안에 든 소제목 상자에 '1-1 운영 방침'처럼 번호가 붙기도 한다
        deep = max((found[0].count('-') for found in titles.values()), default=0)          # 장 제목이나 묶음 제목부터 베꼈으면 번호의 마디가 가장 많은 것이 사업 제목이다
        model = next((n for n, found in titles.items() if found[0].count('-') == deep and (deep or n is real[0])), None)
        titles = {n: found for n, found in titles.items() if model is not None and found[0].count('-') == deep and tall(n) == tall(model)}
        if (all(SECTION.fullmatch(found[1]) for found in titles.values()) and real and real[0] not in titles and apart and len(real) > 1 and row['작업'] == '베끼기'
                and not any(p in self.owner for p in self.block(row['위치'])) and (name := self.headline(real))):          # 번호 없는 제목으로 시작하는 앞장의 특색교육이나 특수학급 계획. 안에 '1-1 운영 방침' 같은 소제목 상자가 있기도 하다
            model, titles = real[0], {real[0]: ('', name)}
        if titles:          # 특색사업 둘을 이어서 베꼈으면 같은 단계의 번호가 붙은 제목마다 사업 하나로 센다
            guest = None
            for n in nodes:
                if guest is None or n in titles and n is not model:
                    found = titles[model if guest is None else n]
                    if found[0] and found[0] in {x['번호'] for x in (*self.table.get('사업', []), *self.guests)}:         # 같은 번호가 있으면 이름으로 가린다
                        found = '', ' '.join(found)
                    guest = {'번호': found[0], '이름': found[1], '부서': '', '범위': '', '이유': row.get('왜', ''), '판정': row['작업'], '담당': '', '들여옴': True}
                    self.guests.append(guest)
                self.owner[n] = guest
        self.signs.update(hung, titles, takewhile(lambda n: n not in titles, named) if titles else [n for n in real[:1] if '-' in named.get(n, ('',))[0]])          # 본문의 '1. 기간 | …' 같은 표는 제목이 아니다
        for n in () if whole else real if len(real) <= 6 else titles or real[:1]:         # 길면 제목만
            for run in (r for q in [n, *n.iter(P+'p')] for r in q.findall(P+'run') if any((t.text or '').strip() for t in r.findall(P+'t'))):
                if run.get('charPrIDRef') not in self.colors.ids.values():
                    run.set('charPrIDRef', self.colors.marked(run.get('charPrIDRef', '0')))

    def size_of(self, run):
        """글자 크기. 이번에 칠한 글이면 칠하기 전 모양의 크기다."""
        key = run.get('charPrIDRef', '0')
        return self.sizes.get(next((was for was, now in self.colors.ids.items() if now == key), key), 1000)

    def title_size(self, n):
        """제목의 글자 크기. 사업 안의 '1. 목적' 같은 소제목 상자는 사업 제목보다 작고, 한 문단에 앞서 놓인 묶음 제목은 더 크다."""
        return max((self.size_of(r) for r in (outer_tables(n) or [n])[-1].iter(P+'run') if any((t.text or '').strip() for t in r.findall(P+'t'))), default=0)

    def headline(self, real):
        """베껴 온 글(real)이 번호 없는 제목으로 시작하면 그 이름, 아니면 빈 글. 제목은 한 줄 표나 글상자이거나 본문보다 큰 글자다. 시수표나 문장 몇 줄만 베꼈으면 붙인 자리의 사업에 딸린 글이다."""
        boxes, count = outer_tables(real[0]), Counter()          # count는 본문의 {글자 크기: 글자 수}
        cells = [s for t in boxes for tc in t.iter(P+'tc') if (s := cell_text(tc, ' ').strip())]
        name = re.sub(r'(?<=[가-힣])\d+$', '', ' '.join((' '.join(cells) if boxes else text(real[0])).split()))
        if any(len(t.findall(P+'tr')) > 1 for t in boxes) or not 1 < len(name) <= 60 or re.search(r'[가-힣]\.$', name):          # 여러 줄 표와 문장
            return ''
        for nodes in (real[1:], [q for tops in self.tops.values() for q in tops]):          # 뒤에 이어지는 글과 견준다. 표만 이어지면 문서의 본문과 견준다
            if not sum(count.values()):
                for r in (r for n in nodes for r in n.findall(P+'run')):
                    count[self.size_of(r)] += sum(len(t.text or '') for t in r.findall(P+'t'))
        big = self.title_size(real[0]) > max(count, key=count.get, default=0)
        boxed = 0 < len(cells) < 3 or not boxes and next(real[0].iter(P+'drawText'), None) is not None
        return name if big or boxed and not re.search('[다요]$', name) else ''

    def split_title(self, p):
        """묶음 제목과 사업 제목이 한 문단에 있으면 묶음 제목을 앞 문단으로 떼어 낸다. 보이는 모양은 같다."""
        if p not in self.titles:
            x = next((x for x in self.table.get('사업', []) if x.get('범위') and self.block(x['범위'])[0] is p), None)
            title, cut = copy.deepcopy(p), title_end(p, Title(self, x, p).nodes() if x else ())
            for q, part in ((title, slice(cut, None)), (p, slice(cut))):
                for n in [n for run in q.findall(P+'run') for n in run][part]:
                    n.getparent().remove(n)
                drop_lines(q)
            drop_page_settings(p)
            if p in self.first:
                self.first = self.first-{p} | {title}
            p.addprevious(title)
            p.set('pageBreak', '0')
            self.heads = [title if q is p else q for q in self.heads]
            was, n = self.said[p].split('\n'), len(lines_of(title, self.depts))          # 부서는 묶음 제목과 사업 제목에 모두 적혀 있기도 하다
            self.titles[p], self.said[title], self.said[p] = title, '\n'.join(was[:n]), '\n'.join(was[n:])
        return self.titles[p]

    def follow(self, p):
        """바로 뒤에 오는, 빈 줄이 아닌 문단."""
        q = p.getnext()
        while q is not None and (q in self.marks or blank(q)):
            q = q.getnext()
        return q

    def begins_page(self, p):
        """새 쪽에서 시작하는 제목인가. 쪽 맨 위의 부서 표지나 묶음 제목에 바로 이어지는 제목도 그렇다."""
        above = {*(h for h in self.covers if h in self.joined), *self.copies, *self.titles.values(), *(h for h, starts in self.groups.items() if h not in starts)}
        q = p
        while q is not None and (q is p or q in self.marks or q in above or blank(q)):
            if q.get('pageBreak') == '1' or q in self.heads or q in self.first:
                return True
            q = q.getprevious()
        return False

    def settle(self):
        """사업이 드나든 뒤에 남은 제목을 정리한다. 딸린 사업이 없어진 묶음 제목은 빼고, 제목만 한 쪽에 남지 않게 다음 사업을 끌어올린다."""
        heads = {self.titles.get(h, h): h for h, starts in self.groups.items() if h in self.titles or h not in starts}
        titles = {*heads, *self.copies, *self.fresh, *(p for starts in self.groups.values() for p in starts)}
        for head in [h for h in heads if h.getparent() is not None]:
            if self.deserted(head, heads):
                self.pull([head])
                self.cut.add(head)
        titles |= {q for p in self.leads if (q := self.heir(p)) is not None}          # 갈아 끼운 제목도 사업의 제목이다
        for h in [*heads.values(), *self.covers, *(q for q in reversed(self.now()) if q in self.hung)]:          # 잇달아 단 제목은 아래 것부터 보아야 쪽 나눔이 맨 앞 제목까지 올라간다
            head = self.titles.get(h, h)
            p = self.follow(head) if h in self.joined and head.getparent() is not None else None
            if (p in titles or p in self.leads or p in self.alone) and p.get('pageBreak') == '1':
                p.set('pageBreak', '0')
                if not self.begins_page(head):
                    head.set('pageBreak', '1')
        for root in self.book.sections.values():        # 구역 맨 앞에 다른 사업이 들어왔으면 용지 설정도 맨 앞으로 옮긴다
            top = next(q for q in root if q not in self.marks)
            for p in [q for q in root if q in self.first and q is not top]:
                self.hand_over(p, top)
        for p in (p for p in self.notes if p.getparent() is not None):          # 마지막 사업이 쪽 나눔이 걸린 빈 줄까지 데리고 나갔으면 쪽지가 앞 사업의 쪽에 붙는다
            q = p
            while q.get('pageBreak') != '1' and q not in self.first and (b := q.getprevious()) is not None and (b in self.marks or blank(b)):
                q = b
            if q.get('pageBreak') != '1' and q not in self.first:
                p.set('pageBreak', '1')
        for s, root in self.book.sections.items():          # 구역의 첫 문단이 빈 줄이면 그 뒤의 글은 이미 새 쪽에 있다
            top, was = next(q for q in root if q not in self.marks), next((q for q in self.tops[s][1:] if not blank(q)), None)
            p = self.follow(top) if bare(top) else None
            if p is not None and p.get('pageBreak') == '1' and was is not None and self.breaks.get(was) != '1':
                p.set('pageBreak', '0')

    def deserted(self, head, heads):
        """딸린 사업이 없어진 묶음 제목인가. 다음 묶음 제목이나 표지가 나올 때까지 이 묶음의 사업도, 제 묶음 제목 없이 들어온 사업도 없으면 그렇다."""
        group, starts = heads[head], self.groups[heads[head]]
        first, last = self.spot[group], min(self.spot[q] for q in starts)
        nested = {h for h in self.hung if (at := self.spot.get(self.root(h))) and first <= at < last}          # 이 제목 바로 아래, 첫 사업 위에 하나 더 단 제목은 지나쳐 본다
        others = {*heads, *(h for h in self.groups if h is not group and h not in self.titles), *self.copies, *self.covers}-nested
        p, under = self.follow(head), []
        while p is not None and p not in others:
            if p in starts:
                return False
            if p not in nested and (p not in self.alone or p in self.leads):          # 따로 세운 글은 이 묶음의 사업이 아니다
                under.append(p)
            p = self.follow(p)
        if not under or under[0] in self.titled:
            return True
        first, last = under[0], max(self.spot[q] for q in starts)
        if first in self.fresh or first in self.host or self.owner.get(first) is not None:          # 새 사업이나 들어온 사업
            return False
        return self.spot.get(first, last) > last or first in self.heads         # 이 묶음 뒤에 있던 쪽지나 부록

    def keep_title(self, nodes):
        """사업을 지우거나 옮길 때, 같은 묶음의 다른 사업이 남으면 묶음 제목은 제자리에 둔다."""
        for p in nodes:
            group = [x for x in self.table.get('사업', []) if x.get('제목묶음') and self.at(x['제목묶음'])[0] is p]
            starts = [self.block(x['범위'])[0] for x in group if x.get('범위')]
            if p in starts and any(q not in nodes for q in starts):
                self.split_title(p)

    def pull(self, nodes, name=''):
        """옮길 글을 지금 자리에서 뺀다."""
        if len({n.getparent() for n in nodes}) > 1:
            raise Problem(f'{name}옮길 글이 구역(용지 설정)을 넘습니다. 한글에서 옮기세요.')
        self.free(nodes)
        for n in nodes:
            n.getparent().remove(n)

    def each_on_its_page(self):
        """사업마다 새 쪽에서 시작하는 계획서인가"""
        starts = [self.block(x['범위'])[0] for x in self.table.get('사업', []) if x.get('범위')]
        return len(starts) > 2 and sum(map(self.begins_page, starts)) >= .6*len(starts)

    def 베끼기(self, row):
        mine, target = self.block(row['위치']), self.spot_after(row['뒤에'])
        nodes = [n for n in self.held(row['위치']) if n not in self.alone and not self.strays(n, mine)]          # 그 자리에서 지우거나 넣은 것도 함께 베낀다
        if not nodes:
            raise Problem('베낄 글이 모두 지워졌습니다.')
        twins, spot = [copy.deepcopy(n) for n in nodes], self.stand(nodes, target) if self.ranged else None
        if spot is not None and (self.begins_page(nodes[0]) or self.each_on_its_page()):
            twins[0].set('pageBreak', '1')
        for n in twins:
            drop_page_settings(n)
            drop_memos(n)
        if (said := str(row.get('바꿀') or '')).strip():          # 받는 부서의 번호와 이름으로 바꿔 적을 제목. 줄마다 앞에서부터 한 문단씩이고, 빈 줄이면 그 문단은 그대로 둔다
            heads, lines = [n for n in twins if not silent(n)], said.rstrip().split('\n')          # 맨 앞의 빈 줄도 첫 문단의 몫이다
            if len(lines) > len(heads):
                raise Problem(f"'바꿀'에 {len(lines)}줄을 적었는데 베낄 글은 {len(heads)}문단입니다. 맨 앞 문단부터 한 줄씩 적고, 더 넣을 글은 '넣기'로 적으세요.")
            for n, line in zip(heads, lines, strict=False):
                if line.strip():
                    twins[twins.index(n)] = self.reword(n, line)
        self.after(target if spot is None else spot, twins, spot is not None, self.at(row['뒤에'])[0])
        self.number(twins)
        self.land(row, twins, spot is not None, nodes)
        if row.get('_제목만'):
            self.seat_heading(twins)

    def seat_heading(self, nodes):
        """베껴 온 묶음 제목을 제 사업의 바로 위에 둔다. 같은 문단 뒤에 적은 새 사업과 먼저 단 제목은 그 앞에 온다."""
        def past(p):
            while p.getnext() in self.hats:
                p = p.getnext()
            return p

        near = past(nodes[-1])
        far = past(self.beyond(near))
        spot = far if self.follow(far) in self.leads else near
        self.hats.update(nodes)
        self.alone.update(nodes)          # 앞 사업을 옮겨도 따라가지 않는다
        if spot is not nodes[-1]:
            for n in reversed(nodes):
                n.getparent().remove(n)
                spot.addnext(n)

    def reword(self, p, line):
        """베낀 문단의 글을 새 글로 바꾼 문단. 글과 함께 놓인 그림이나 각주는 남긴다."""
        if outer_tables(p) or next(p.iter(P+'drawText'), None) is not None:
            return fill(p, line, self.colors)
        line, parts = self.unmarked(p, line), [part for part in passages(p) if part.text.strip()]
        if len(parts) == 1 and '|' not in line:
            part = parts[0]
            rewrite(part, len(part.text)-len(part.text.lstrip()), len(part.text.rstrip()), line.strip(), self.colors)
            return p
        if any(c.tag != P+'t' and not (c.tag == P+'ctrl' and {x.tag for x in c} <= {P+'pageHiding', P+'bookmark'}) for r in p.findall(P+'run') for c in r):
            raise Problem(f'글 사이에 그림이나 각주가 있는 문단이라 새 글로 바꿀 수 없습니다. \'바꿀\'의 그 줄을 비우고, 옮겨 실은 뒤에 한글에서 고치세요. "{own_text(p)[:30]}"')
        made = fill(p, line, self.colors)
        for k in ('pageBreak', 'columnBreak'):
            made.set(k, p.get(k, '0'))
        return made

    def 메모(self, row):
        """찾아 둔 글에 단다. 그 글을 이번에 고쳤으면 고친 글에 달린다."""
        para, cell, old, a, b = self.anchors[id(row)]
        if para.getparent() is None and cell is not None:            # '칸'은 문단까지 새로 만든다. 새 사업의 글은 아직 문서에 넣지 않았다
            para = max(cell.findall(P+'subList/'+P+'p'), key=lambda q: SequenceMatcher(None, old, own_text(q)).ratio())
        parts = strips([para])
        now = ''.join(part.text for _, part in parts)
        at = a+sum(n for _, y, n in self.edits.get(para, ()) if y <= a)
        if now[at:at+b-a] == old[a:b]:          # 앞쪽만 고쳤으면 그만큼 밀린 자리다
            a, b = at, at+b-a
        else:
            lo, hi = trace(old, now, a, b)
            same = [t for t in alike(now, old[a:b]) if t[0] < hi and lo < t[1]]         # 고치지 않은 말이면 딱 그 말에
            a, b = same[0] if len(same) == 1 else (lo, hi)
        a, b = (a, b) if now[a:b].strip() else (0, len(now))        # 그 말만 뺐으면 문단에 단다
        a, b = b-len(now[a:b].lstrip()), a+len(now[a:b].rstrip())
        if a >= b:
            raise Problem('메모를 달 글이 이번 고침으로 모두 없어졌습니다. 메모를 빼거나 다른 글에 다세요.')
        row['단글'] = now[a:b]          # 고친 글에 달렸으면 부서 엑셀에도 고친 글로 적어야 한글 파일에서 찾는다
        self.memos.add(*widest(parts, a, b), row['바꿀'])

    def seek(self, row):
        """'모두 바꾸기'의 이름이 고치기 전 그 범위에 있는지 본다. 바꾸는 것은 모아서 한 번에 한다."""
        rule = self.renames[id(row)] = Rename(row, self.within(row['위치']), self.within(row.get('빼고')))
        (places, left, *_), = self.rename_all([rule], False)
        rule.sure = bool(places)
        if not places and not left:
            del self.renames[id(row)]
            raise Problem(f'"{rule.old[:30]}"이(가) 그 범위에 없습니다.')

    def 모두바꾸기(self, row):
        """범위 안에 있는 대로 모두 바꾼다. 과제, 기관, 부서 이름이 바뀌었을 때 쓴다. 그 이름인지 알 수 없는 곳은 두고 '남긴곳'에 적는다.
        고치기 전에는 있었는데 다른 고침이 모두 맡아 바꿨으면 할 일이 없다."""
        if not self.replaced:
            self.was_called = {tc: cell_text(tc, '') for tbl in self.grouped for tc in cells_of(tbl).values()}
            self.replaced = dict(zip(self.renames, self.rename_all([*self.renames.values()]), strict=True))
        rule, (places, left, glued, rivals) = self.renames[id(row)], self.replaced[id(row)]
        if rivals and not places:
            raise Problem(f"고침 {rivals[0].get('순번', '')} \"{rivals[0]['지금'][:30]}\"과(와) 같은 자리를 다르게 바꿉니다. 하나만 남기세요.")
        if left and not places and not rule.sure:
            raise Problem(f'"{rule.old[:30]}"이(가) 그 범위에 없습니다. 비슷한 곳은 직접 고치세요. '+' / '.join(left[:5]))
        row.update({k: v for k, v in (('곳', places), ('남긴곳', left), ('붙은말', sorted(glued))) if v})

    def rename_all(self, rules, change=True):
        """'모두 바꾸기' 여럿을 한 번에 하고, 저마다 (바꾼 곳, 알 수 없어 둔 곳, 함께 바뀐 더 긴 말, 같은 자리를 다르게 바꾼 줄)을 돌려준다.
        하나씩 하면 앞의 것이 바꾼 글을 뒤의 것이 또 바꿔, 한 칸씩 밀린 번호나 서로 맞바꾼 이름이 하나로 합쳐진다.
        한 자리에 여럿이 걸리면 긴 이름, 좁은 범위, 띄어쓰기까지 같은 것의 차례로 고른다. 이번에 새로 적은 글에 든 옛 이름은 일부러 적은 것일 수 있어 둔다."""
        fresh, out = set(self.colors.ids.values()), [([], [], set(), []) for _ in rules]
        for top in sorted({p for rule in rules for p in rule.homes}, key=self.spot.get):
            plain = ''.join(''.join(top.itertext()).translate(DOTS).split())
            broken = next(top.iter(P+'header', P+'footer'), None) is not None          # 글 가운데 든 머리말은 이름을 갈라놓은 것처럼 보인다
            near = [(n, rule) for n, rule in enumerate(rules) if top in rule.homes and (broken or squeeze(rule.old)[0] in plain)]      # 거의 모든 문단에는 없으므로 빨리 넘어간다
            for node, rule in ((node, rule) for _, rule in near for node in rule.homes[top]):
                loosen_near(node, rule.old)
            for _, parts in groupby(list(passages(top)) if near else (), lambda part: next(part.para.iterancestors(P+'tc'), part.para)):      # 칸이나 문단마다
                parts, hits, unsure = list(parts), defaultdict(list), []
                for n, rule in near:
                    mine = [part for part in parts if rule.covers(top, part.para)]
                    whole = '↵'.join(part.text for part in mine)
                    if not (every := alike(whole.replace('↵', ' '), rule.old)):
                        continue
                    unsure += [(n, None, a, b, whole, '') for a, b in every if '↵' in whole[a:b]]       # 줄이 나뉜 이름
                    for part, (a, b, sure, word) in ((part, found) for part in mine for found in named(part.text, rule.old, rule.new)):
                        if not sure:
                            unsure.append((n, part, a, b, part.text, ''))
                        elif not part.shapes(a, b) <= fresh:
                            hits[part].append((a-b, rule.size, part.text[a:b] != rule.old, n, a, b, word))
                        elif not alike(part.text, rule.new) and not any(alike(r.new, rule.old) for r in rules if r is not rule):
                            unsure.append((n, part, a, b, part.text, ' (이번에 새로 적은 글)'))         # 새 이름과 함께 적었거나 다른 줄의 새 이름이면 묻지 않는다
                for part, found in hits.items():
                    picked = []
                    for *_, n, a, b, word in sorted(found):
                        if over := [(x, y, m) for x, y, m in picked if a < y and x < b]:
                            out[n][3].extend(rules[m].row for x, y, m in over if (x, y) == (a, b) and squeeze(rules[m].new)[0] != squeeze(rules[n].new)[0])
                            continue
                        picked.append((a, b, n))
                        out[n][0].append('{}/{}'.format(*self.spot[top]))
                        out[n][2].update({word}-{part.text[a:b]})
                    unsure = [t for t in unsure if t[1] is not part or all(t[3] <= x or y <= t[2] for x, y, _ in picked)]
                    if change:
                        rewrite(part, 0, len(part.text), rename(part.text, [(a, b, rules[n].new) for a, b, n in picked]), self.colors)
                for n, _, a, b, s, why in unsure:
                    out[n][1].append(f'[{where_is(*self.spot[top], top, parts[0].para)}] {s[max(0, a-12):b+12].strip()}{why}')
            for part in [part for box in top.iter(P+'header', P+'footer', P+'footNote', P+'endNote') for part in passages(box, True)] if near else ():          # 문서 전체면 머리말과 각주도 바꾼다
                up, picked = {part.para, *part.para.iterancestors()}, []
                for _, n, a, b in sorted((a-b, n, a, b) for n, rule in near if self.renames and rule.row['위치'] == '전체' and not up & rule.skip for a, b, sure, _ in named(part.text, rule.old, rule.new) if sure):
                    if all(b <= x or y <= a for x, y, _ in picked):
                        picked.append((a, b, rules[n].new))
                        out[n][0].append('{}/{}'.format(*self.spot[top]))
                if picked and change:
                    rewrite(part, 0, len(part.text), rename(part.text, picked), self.colors)
        return out

    def 새사업(self, row):
        nodes, seat = self.drafts[id(row)], self.seats[id(row)]
        mine = next((x for x in self.table.get('사업', []) if row.get('사업') and x['번호'] == row['사업']), None)
        for n in nodes:
            seat.addprevious(n)
            self.owner[n] = mine
        self.fresh.update(nodes)
        self.tidy(nodes[0])
        row['바꿀'] = row.get('바꿀') or '\n'.join(filter(None, map(spelled, nodes)))

    def 참고(self, row):
        """본문은 그대로다. 기록에 남아 부서 엑셀에 실린다."""

    def compose(self, items):
        """[모양을 베낄 문단 주소, 새 글]을 차례로 문단으로 만든다."""
        if not items or any(not isinstance(i, (list, tuple)) or len(i) != 2 for i in items):
            raise Problem('본문은 [["3/1655", "제목 | 담당"], ["3/1656", "목적"]]처럼 [주소, 글]의 목록으로 적으세요.')
        sources = [self.at(where)[0] for where, _ in items]
        made = []
        for source, (where, value) in zip(sources, items, strict=True):
            twin = copy.deepcopy(source)
            drop_memos(twin)
            try:
                made.append(fill(twin, self.unmarked(source, value) if isinstance(value, str) and not outer_tables(source) else value, self.colors))
            except Problem as e:
                raise Problem(f'본문의 {where}: {e}') from e
            drop_page_settings(made[-1])
            made[-1].set('pageBreak', '0')
        renumber(self.book.head, made, written=True)
        # 쪽 맨 위에서 시작하던 제목을 베꼈으면 새 사업도 새 쪽에서 시작한다.
        lead = next((n for n, q in enumerate(sources) if not blank(q)), 0)
        if sources[lead] in self.groups:
            self.titled.add(made[lead])          # 제 묶음 제목을 달고 온 새 사업
        lead = next((n for n, q in enumerate(sources) if own_text(q)), len(sources))
        if any(q in self.heads or q.get('pageBreak') == '1' for q in sources[:lead]):
            made[0].set('pageBreak', '1')
        return made

    def free(self, nodes):
        """빼낼 문단에 구역의 용지 설정이 들어 있으면, 그 구역에 남는 다음 문단에 넘겨준다. 구역 맨 앞에서 시작하는 사업이 있다."""
        for p in [n for n in nodes if n in self.first]:
            heir = p.getnext()
            while heir is not None and (heir in nodes or heir in self.marks):
                heir = heir.getnext()
            if heir is None:            # 구역의 글이 모두 빠지면 빈 문단이 설정을 갖는다
                heir = ET.SubElement(p.getparent(), P+'p', dict(p.attrib))
            self.hand_over(p, heir)

    def hand_over(self, p, heir):
        run = ET.Element(P+'run', charPrIDRef=p.find(P+'run').get('charPrIDRef', '0'))
        mine = [c for c in settings_of(heir) if c.find(P+'colPr') is not None]       # 단 설정은 구역 설정과 같은 run에 하나만 둔다
        run.extend([c for c in settings_of(p) if not mine or c.find(P+'colPr') is None]+mine)
        heir.insert(0, run)
        drop_page_settings(p)
        for q in (p, heir):
            drop_lines(q)
            for r in q.findall(P+'run')[1:]:
                if not len(r):
                    q.remove(r)
        heir.set('pageBreak', '0')
        p.set('pageBreak', '1')     # 구역의 처음은 늘 새 쪽이다. 옮긴 곳에서도 새 쪽에서 시작한다
        self.first = self.first-{p} | {heir}


class Rename:
    """'모두 바꾸기' 한 줄. homes는 {최상위 문단: 그 안에서 볼 문단과 칸}이고, 큰 문서에서 그 문단들만 본다."""

    def __init__(self, row, nodes, skip):
        self.row, self.old, self.new, self.homes = row, row['지금'], row['바꿀'], defaultdict(set)
        for p in nodes:
            self.homes[[p, *p.iterancestors(P+'p')][-1]].add(next(p.iterancestors(P+'tc'), p))
        self.skip, self.size = {next(p.iterancestors(P+'tc'), p) for p in skip}, sum(map(len, self.homes.values()))

    def covers(self, top, para):
        up = {para, *para.iterancestors()}
        return bool(up & self.homes[top]) and not up & self.skip


ORDER = ['바꾸기', '칸', '모두 바꾸기', '메모', '행 넣기', '행 지우기', '넣기', '베끼기', '옮기기', '지우기', '참고', '새 사업']


def several(value):
    """쉼표로 이은 주소나 주소의 목록을 하나씩. 칸 주소 안의 쉼표에서는 나누지 않는다."""
    return [v.strip() for v in (map(str, value) if isinstance(value, list) else re.split(r',(?=\s*\d+/)', str(value or ''))) if v.strip()]


def tally(s, words):
    """글에 words가 나온 정도. 고치기 전보다 늘었으면 그 글이 새로 생긴 것이다. 띄어쓰기만 바로잡은 것도 알 수 있게 똑같은 곳은 둘로 센다."""
    return sum(1+(s[a:b] == words) for a, b in alike(s, words) if not in_number(s, a, b))


def fill(p, value, colors):
    """베낀 문단의 글을 새 글로 바꾼다. 표 제목(캡션)은 뺀다."""
    tables = outer_tables(p)
    for t in tables:
        for cap in t.findall(P+'caption'):
            t.remove(cap)
        drop_lines(p)
    if isinstance(value, (list, tuple)):
        if len(tables) != 1:
            raise Problem('행 목록은 표가 하나 있는 문단에만 쓸 수 있습니다.')
        if not value or not all(isinstance(row, (list, tuple)) for row in value):
            raise Problem('표에 넣을 글은 [["시기", "내용"], ["3월", "모집"]]처럼 행마다 [ ]로 묶어 적으세요.')
        refill(tables[0], value, colors)
        return p
    if not tables and next(p.iter(P+'drawText'), None) is None:
        if not str(value).strip():
            return make_paragraph(p, '', None)          # 사이에 두는 빈 줄
        if not own_text(p):
            raise Problem('글이 있는 문단이나 표를 모양으로 고르세요. 빈 줄이면 글을 비워 두세요.')
        if '|' in str(value) and '|' not in own_text(p):          # '이름 | 부서'로 적은 제목. 글 문단에는 칸이 없다
            values = [v.strip() for v in str(value).split('|')]
            if spread(p, values, colors):
                return p
            if len(values) != len(styled(p)):
                raise Problem("본보기가 글 문단이라 '|'가 그대로 찍힙니다. '|' 없이 이어 적으세요."+(f" 글자 크기가 달라지는 자리가 {len(styled(p))}곳이니 {len(styled(p))}토막으로 나눠 적어도 됩니다." if len(styled(p)) > 1 else ''))
            for k in reversed(range(len(values))):
                rewrite(*styled(p)[k], values[k], colors)
            drop_lines(p)
            return p
        return make_paragraph(p, str(value), colors)
    values = [v.strip() for v in str(value).split('|')]
    if (tall := sum(len(t.findall(P+'tr')) for t in tables)) > len(tables) and (tall > 3 or len(values) != (seats := sum(len(t.findall(P+'tr/'+P+'tc')) for t in tables))):          # 담당부서와 담당자를 두 줄로 적은 제목 상자는 칸 차례대로 채운다
        raise Problem('여러 줄 표에는 글을 행 목록으로 적으세요.'+(f" 제목 상자면 칸 {seats}개({' | '.join(cell_text(tc, ' ')[:10] or '빈칸' for t in tables for tc in t.findall(P+'tr/'+P+'tc'))})에 맞춰 | 로 나눠 적습니다." if tall <= 3 else ''))
    if tables:
        slots = [tc for t in tables for tc in t.findall(P+'tr/'+P+'tc')]
        names = [cell_text(tc, ' ') for tc in slots]
    else:
        slots = [q for q in passages(p) if q.text.strip()]
        names = [q.text for q in slots]
        if spread(p, values, colors):
            return p
        if len(values) == len(styled(p)) != len(slots):         # 한 줄 안에서 글자 크기가 달라지는 제목. '이름 | 부서'로 적으면 저마다 제 크기를 따른다
            old = [part.text[a:b] for part, a, b in styled(p)]
            for k in reversed(range(len(values))):
                part, a, b = styled(p)[k]
                rewrite(part, a, b, values[k], colors)
            regap(p, old, values)
            return p
    if len(values) != len(slots):
        raise Problem(f"칸이 {len(slots)}개({' | '.join(n[:12] or '빈칸' for n in names)})인데 글은 {len(values)}개입니다. | 로 나눠 맞추세요.")
    for slot, v in zip(slots, values, strict=True):
        if tables:
            set_cell(slot, v, colors)
        else:
            rewrite(slot, len(slot.text)-len(slot.text.lstrip()), len(slot.text.rstrip()), v, colors)      # 앞뒤 빈칸은 글자 자리를 맞춘 것이다
    return p


def spread(p, values, colors):
    """'이름        부서'처럼 빈칸으로 벌려 적은 제목이면 토막마다 새 글을 적고 사이의 빈칸을 맞춘다. 토막 수가 다르면 그대로 두고 거짓을 돌려준다."""
    def pieces():
        return [(part, *m.span()) for part in passages(p) for m in re.finditer(r'\S+(?:\s{1,2}\S+)*', part.text)]

    old = [part.text[a:b] for part, a, b in pieces()]
    if not 1 < len(values) == len(old) or sum(bool(part.text.strip()) for part in passages(p)) != 1:
        return False
    for k in reversed(range(len(values))):
        rewrite(*pieces()[k], values[k], colors)
    regap(p, old, values)
    return True


def regap(p, old, new):
    """빈칸으로 벌려 적은 제목에서, 글이 길어지거나 짧아진 만큼 빈칸을 줄이거나 늘린다. 그대로 두면 부서 이름이 상자 밖으로 밀리거나 안쪽으로 들어온다."""
    def wide(s):          # 한글은 빈칸 두 개쯤의 너비다
        return sum(2 if ord(c) > 0x2e80 else 1 for c in s)

    respace(p, wide(''.join(old))-wide(''.join(new)))


def styled(p):
    """문단의 글을 글자 모양이 바뀌는 자리에서 나눈 (이어진 글, 처음, 끝). 앞뒤 빈칸은 뺀다."""
    out = []
    for part in passages(p):
        at = 0
        for _, some in groupby(part.slots, lambda slot: next(slot[0].iterancestors(P+'run')).get('charPrIDRef')):          # 모양은 같은데 조각만 나뉜 글도 있다
            s = ''.join(getattr(node, attr) for node, attr in some)
            if s.strip():
                out.append((part, at+len(s)-len(s.lstrip()), at+len(s.rstrip())))
            at += len(s)
    return out


def refill(tbl, rows, colors):
    """표의 모양만 빌려 새 행을 채운다. 첫 행은 첫 줄의 모양, 나머지는 칸이 합쳐지지 않은 다음 줄의 모양을 따른다."""
    def simple(tr):
        return all(tc.find(P+'cellSpan').get(k) == '1' for tc in tr.findall(P+'tc') for k in ('rowSpan', 'colSpan'))

    trs, width = tbl.findall(P+'tr'), int(tbl.get('colCnt'))
    good = [tr for tr in trs if simple(tr) and len(tr.findall(P+'tc')) == width] or level_rows(tbl, width)
    if not good:
        raise Problem('옆으로 합친 칸이 없는 줄이 한 줄은 있는 표를 모양으로 고르세요.')
    head, rest = good[0] if good[0] is trs[0] or good[0].getparent() is None else good[-1], good[1:] or good
    top = [tc.find(P+'cellSpan') for tc in trs[0].findall(P+'tc')]
    if rows and len(rows[0]) == len(top) != width and all(sp.get('rowSpan') == '1' for sp in top):          # 옆으로 합친 머리줄은 칸 수대로 적으면 합친 모양을 그대로 본뜬다
        head, rest = trs[0], good
    # 제목 바로 아래 행에는 두 줄 테두리가, 끝 행에는 굵은 테두리가 있을 때가 많다. 가운데 행은 가운데 행을 본뜬다
    bodies = [rest[0], *[rest[1] if len(rest) > 2 else rest[0]]*max(0, len(rows)-3), rest[-1]][-max(1, len(rows)-1):] if len(rows) > 2 else rest[:1]
    at, made, total, sizes = tbl.index(trs[0]), [], 0, {c.get('id'): int(c.get('height', '1000')) for c in colors.props}
    for r, row in enumerate(rows):
        tr = copy.deepcopy(bodies[r-1] if r else head)
        if len(row) != len(tr.findall(P+'tc')):
            raise Problem(f"표의 칸은 {width}개인데 {r+1}번째 행에는 {len(row)}개를 적었습니다. 새 표에는 합친 칸이 없으니 빈칸은 ''로 적어 {width}개를 맞추세요."
                          + (f' 합친 칸이 있는 머리줄은 보이는 칸 수대로 {len(top)}개를 적어도 됩니다.' if not r and len(top) != width else ''))
        for tc, v in zip(tr.findall(P+'tc'), row, strict=True):
            if r:
                tc.set('header', '0')
            tc.find(P+'cellAddr').set('rowAddr', str(r))
            set_cell(tc, str(v), colors)
        # 본보기 행이 여러 줄짜리면 짧은 글에는 너무 높다. 새 글의 줄 수에 맞춰 낮추고, 모자라면 hwp.py fit이 늘린다.
        cells = [tc.find(P+'cellSz') for tc in tr.findall(P+'tc')]
        height = min(max(int(c.get('height')) for c in cells), max(cell_height(tc, sizes) for tc in tr.findall(P+'tc')))
        for c in cells:
            c.set('height', str(height))
        total += height
        made.append(tr)
    for tr in trs:
        tbl.remove(tr)
    for n, tr in enumerate(made):
        tbl.insert(at+n, tr)
    tbl.set('rowCnt', str(len(rows)))
    for z in tbl.iter(P+'cellzone'):
        z.set('endRowAddr', str(len(rows)-1 if int(z.get('endRowAddr')) == len(trs)-1 else min(int(z.get('endRowAddr')), len(rows)-1)))
    size = tbl.find(P+'sz')
    if size is not None:
        size.set('height', str(total))


def level_rows(tbl, width):
    """아래로 합친 칸만 있는 표에서, 걸친 칸까지 한 줄에 늘어놓은 행. 부서 목록처럼 첫 칸이 여러 줄에 걸친 표를 본뜰 때 쓴다."""
    grid, out = cells_of(tbl), []
    for r in range(len(tbl.findall(P+'tr'))):
        here = sorted((c, tc) for (rr, c), tc in grid.items() if rr <= r < rr+int(tc.find(P+'cellSpan').get('rowSpan')))
        if len(here) != width or any(tc.find(P+'cellSpan').get('colSpan') != '1' for _, tc in here):
            continue
        row = ET.Element(P+'tr')
        for _, tc in here:
            twin = copy.deepcopy(tc)
            size, sp = twin.find(P+'cellSz'), twin.find(P+'cellSpan')
            size.set('height', str(int(size.get('height'))//int(sp.get('rowSpan'))))
            sp.set('rowSpan', '1')
            row.append(twin)
        out.append(row)
    return out


def headless(tbl):
    """(표에서 제목 칸을 뺀 칸들, 제목 행의 수). 맨 위 행이 제목이고, 거기에 표 이름만 적었으면 그다음 행까지다. 제목 칸이 두 줄에 걸쳤다고 그 열의 줄들이 묶이는 것은 아니다.
    앞 표에서 이어져 제목 행이 없는 표는 맨 위 칸에 과제 번호나 수가 적혀 있거나, 그 칸이 표의 끝까지 걸쳐 있다."""
    grid, high = cells_of(tbl), len(tbl.findall(P+'tr'))
    top = int(sum(not r for r, _ in grid) == 1)
    heads = {(r, c): end for (r, c), tc in grid.items() if r <= top and (end := r+int(tc.find(P+'cellSpan').get('rowSpan'))) < high
             and not re.match(r'\s*\d+(?:(?:-\d+)+|\s*[.)]?\s*$)', cell_text(tc, ' '))}
    return {at: tc for at, tc in grid.items() if at not in heads}, max(heads.values(), default=0)


def cell_height(tc, sizes):
    """칸에 든 글을 줄 간격 160%로 적을 때의 어림 높이."""
    wide = max(int(tc.find(P+'cellSz').get('width'))-1000, 1000)
    lines = [(max(1, -int(-text_width(q, sizes)//wide)), max((sizes.get(r.get('charPrIDRef'), 1000) for r in q.findall(P+'run')), default=1000))
             for q in tc.findall(P+'subList/'+P+'p')]
    return int(sum(n*h*1.6 for n, h in lines))+300


def written_height(tc, tbl):
    """칸에 든 글이 차지하던 높이. 한글이 적어 둔 줄의 자리로 안다. 이번에 고쳐 줄 정보가 없는 칸이면 0이다."""
    rows = [(int(s.get('vertpos')), int(s.get('vertsize'))) for q in tc.findall(P+'subList/'+P+'p') for s in q.findall(P+'linesegarray/'+P+'lineseg')[-1:]]
    if not rows or len(rows) < len(tc.findall(P+'subList/'+P+'p')) or not rows[-1][1]:
        return 0
    edge = tc.find(P+'cellMargin') if tc.get('hasMargin') == '1' else tbl.find(P+'inMargin')
    return max(sum(max(rows)), *(at+tall for at, tall in inner(tc)))+(int(edge.get('top') or 0)+int(edge.get('bottom') or 0) if edge is not None else 0)


def inner(tc):
    """칸 안에 놓인 표와 그림의 (칸에서의 자리, 높이). '자리 차지'로 놓였으면 줄 높이에 들지 않는다."""
    out = [(0, 0)]
    for q in tc.findall(P+'subList/'+P+'p'):
        top = next((int(s.get('vertpos') or 0) for s in q.iter(P+'lineseg')), 0)
        for box in (n for run in q.findall(P+'run') for n in run if n.find(P+'sz') is not None and n.find(P+'pos') is not None):
            out.append((top+int(box.find(P+'pos').get('vertOffset') or 0) if box.find(P+'pos').get('treatAsChar') != '1' else top, int(box.find(P+'sz').get('height') or 0)))
    return out


def needed_height(tc, tbl, sizes, pitch):
    """이번에 고치거나 새로 넣은 칸의 글이 차지할 높이. pitch는 그 표에 가장 많은 줄 간격이다. 표마다 줄 간격이 다르므로 160%로 어림하면 어긋난다."""
    if not pitch:
        return cell_height(tc, sizes)
    paras = tc.findall(P+'subList/'+P+'p')
    count = sum(folded(q, sizes, max(room_in(tc), 1000)/1.03) for q in paras)
    size = max((sizes.get(r.get('charPrIDRef'), 1000) for q in paras for r in q.findall(P+'run')), default=1000)
    edge = tc.find(P+'cellMargin') if tc.get('hasMargin') == '1' else tbl.find(P+'inMargin')
    return size+(count-1)*pitch+sum(tall for _, tall in inner(tc))+(int(edge.get('top') or 0)+int(edge.get('bottom') or 0) if edge is not None else 0)


def same_group(a, b):
    """'4-1-4 … 만들기'와 '4-1-4 … 조성'처럼 부서마다 조금 다르게 적은 묶음 제목도 같은 묶음으로 본다. 번호만 같은 것은 아니다."""
    code = re.compile(r'\d+(?:-\d+)+')
    names = [code.sub('', s) for s in (a, b)]
    return a == b or bool(found := code.findall(a)) and found == code.findall(b) and SequenceMatcher(None, *names, False).ratio() >= .8


def heading_key(node, dept):
    """같은 과제 묶음인지 견줄 글. 표 제목은 부서가 적힌 마지막 칸을 빼고, 나머지는 부서 이름을 뺀다."""
    tables = outer_tables(node)
    if tables and len(cells := tables[0].findall(P+'tr/'+P+'tc')) >= 3:
        words = [cell_text(tc, '') for tc in cells]
        # 마지막 칸이 부서가 아니라 제목인 [번호 | 빈칸 | 제목] 꼴도 있다.
        return squeeze(''.join(words[:-1] if sum(map(bool, words[:-1])) >= 2 else words))[0]
    return squeeze(text(node))[0].replace(squeeze(dept)[0], '')


def saying(p, depts=()):
    """문단의 글. 칸과 탭에서 나뉜 자리는 줄바꿈으로 둔다. depts를 주면 줄을 나눠 적은 부서 이름은 한 줄로 잇는다."""
    return '\n'.join(part.text for part in lines_of(p, depts))


class Wrapped(Passage):
    """좁은 칸에 '과학' / '정보부'처럼 줄을 나눠 적은 부서 이름. 둘째 줄만 보면 다른 부서다."""

    def __init__(self, some):
        super().__init__(some[0].para, [slot for part in some for slot in part.slots])
        self.some = some


def lines_of(p, depts):
    """문단의 이어진 글들. 줄을 나눠 적은 부서 이름(depts)은 이어진 글 하나로 본다."""
    out = []
    for _, some in groupby(passages(p), lambda part: part.para.getparent()):          # 칸이나 글상자마다
        some = list(some)
        while some:
            n = next((n for n in (3, 2) if len(some) >= n and one_name(some[:n], depts)), 1)
            out.append(some[0] if n == 1 else Wrapped(some[:n]))
            some = some[n:]
    return out


def one_name(some, depts):
    """잇단 줄들에 걸쳐 부서 이름 하나를 적었나. 이름 앞에 번호나 '담당:', 괄호 말고 다른 말이 있으면 알 수 없다."""
    s = '\n'.join(part.text for part in some).translate(DOTS)
    for dept in (d for d in depts if d in squeeze(s)[0]):
        found = re.finditer(r'(?:^[\W\d]*|[(\[〔【:,/·]\s*|(?:담당|주관|부서)\s*)('+r'\s*'.join(map(re.escape, dept))+')장?(?![가-힣])', s)
        if any(s.count('\n', *m.span(1)) == len(some)-1 for m in found):
            return all({n.tag for n in between(a, b)} <= {P+'lineBreak'} for a, b in pairwise(some))
    return False


def between(a, b):
    """이어진 글 a와 b 사이에 놓인 것들. 바로 아랫줄이면 줄바꿈뿐이고, 문단이 다르면 없다."""
    nodes = [*a.para.iter(), *(b.para.iter() if b.para is a.para.getnext() else ())]
    after, end = nodes.index(a.slots[-1][0])+1, nodes.index(b.slots[0][0])+(b.slots[0][1] == 'tail') if b.para in nodes else None
    return [n for n in nodes[after:end] if n.tag not in (P+'p', P+'run', P+'t', P+'linesegarray', P+'lineseg')] if end is not None else [b.para]


def unwrapped(part):
    """줄을 나눠 적은 이름이면 문서에서 한 줄로 이어 붙이고, 그 이어진 글을 돌려준다. 둘째 줄만 고치면 '과학숲부'가 된다."""
    if isinstance(part, Wrapped):
        for mark in [n for a, b in pairwise(part.some) for n in between(a, b)]:
            before, t = mark.getprevious(), mark.getparent()
            if before is None:
                t.text = (t.text or '')+(mark.tail or '')
            else:
                before.tail = (before.tail or '')+(mark.tail or '')
            t.remove(mark)
        for para in dict.fromkeys(q.para for q in part.some if q.para is not part.para):
            part.para.extend(para.findall(P+'run'))
            para.getparent().remove(para)
        drop_lines(part.para)
    return next(q for q in passages(part.para) if q.slots[0] == part.slots[0])


def torn(p, dept, depts):
    """부서 이름이 두 줄에 걸쳐 있는 듯한데, 앞줄에 다른 말이 있어 알 수 없나. '재미있는 과학' / '정보부'"""
    for _, some in groupby(lines_of(p, depts), lambda part: part.para.getparent()):
        s = '\n'.join(part.text for part in some)
        if any('\n' in s[a:b] for a, b in alike(s, dept)):
            return True
    return False


def boxed_title(p):
    """글상자에 적은 사업 제목이면 (번호, 이름)."""
    if next(p.iter(P+'drawText'), None) is None or outer_tables(p):
        return None
    said = [s for t in passages(p) if (s := t.text.strip())]
    # 이름 뒤에 담당이나 부서가 따로 적혀 있기도 하고, 번호와 이름이 글상자 둘로 나뉘어 있기도 하다
    m = next((m for k in reversed(range(len(said))) if (m := re.match(r'(\d+(?:[-–—]\d+)+)[.)]?\s*(.*)', said[k] if re.search('[가-힣]', said[k]) else ' '.join(said[k:k+2])))), None)
    return (re.sub('[–—]', '-', m[1]), m[2]) if m and re.search('[가-힣]', m[2]) else None


def title_cells(p):
    """번호가 붙은 한 줄 표로 된 사업 제목이면 (번호, 이름)."""
    tables = outer_tables(p)
    cells = [s for tc in tables[-1].iter(P+'tc') if (s := cell_text(tc, ' ').strip())] if tables and all(len(t.findall(P+'tr')) == 1 for t in tables) else []
    m = re.match(r'(\d+(?:[-–—]\d+)+|\d+(?=[.)\s]|$))[.)]?\s*(.*)', cells[0]) if cells else None
    name = m and (m[2] or next((s for s in cells[1:] if re.search('[가-힣]', s)), ''))
    return (re.sub('[–—]', '-', m[1]), name) if name else None


def renamed(x, old, now):
    """고친 제목에서 읽은 사업의 새 번호와 새 이름. 고치기 전 제목에서 사업표의 번호와 이름이 있던 자리가 어떻게 되었는지만 본다. 그 자리를 찾지 못하면 적지 않는다."""
    out, names, code = {}, spots(old, x['이름']) if x['이름'] else [], plain_code(x)
    name = names[-1] if names else None          # 묶음 제목과 한 문단에 있으면 사업 제목이 뒤다
    marks = [m.span() for m in re.finditer(rf'(?<![\d-])0?{re.escape(code)}(?![\d-])', old) if name is None or m.end() <= name[0]] if code else []
    for key, at in (('새번호', marks[-1] if marks else None), ('새이름', name)):
        if at is None or old == now:
            continue
        lo, hi = trace(old, now, *at)
        said = now[lo:hi].strip()
        fits = re.fullmatch(r'\d+(?:-\d+)*', said) if key == '새번호' else re.search('[가-힣A-Za-z]{2}', said) and '\n' not in said
        if fits and squeeze(said)[0] != squeeze(old[slice(*at)])[0]:
            out[key] = said
    return out


def title_end(p, named=()):
    """묶음 제목과 사업 제목이 한 문단에 있을 때, 사업 제목이 시작하는 차례. 제목은 표, 글상자, 글 가운데 무엇이든 된다. named는 사업 이름이 적힌 개체들이다. 제목과 본문의 표가 한 문단에 있으면 둘째 표가 본문이기도 하다."""
    nodes = [n for run in p.findall(P+'run') for n in run]
    said = [k for k, n in enumerate(nodes) if text(n)]
    tables = [k for k in said if nodes[k].tag == P+'tbl']
    cut = tables[1] if len(tables) > 1 else next((k for k in said[1:] if not nodes[said[0]].tag == nodes[k].tag == P+'t'), None)
    if cut is not None and not any(n in named for n in nodes[cut:]) and (hits := [k for k in said[1:] if nodes[k] in named]):
        cut = hits[-1]
        while (k := said.index(cut)) > 1 and not re.search('[A-Za-z가-힣]', text(nodes[said[k-1]])):          # 번호만 따로 적은 상자
            cut = said[k-1]
    if cut is None:
        raise Problem(f'묶음 제목과 사업 제목이 한 표나 한 글상자에 함께 있어 나눌 수 없습니다. 한글에서 문단을 둘로 나눈 뒤 다시 하세요. "{text(p)[:40]}"')
    return cut


def bare(p):
    """용지와 단 설정만 들고 글도 개체도 없는 문단인가. 구역의 첫 문단이 그럴 때가 있다."""
    return all(c.tag in (P+'secPr', P+'ctrl') or c.tag == P+'t' and not (c.text or '').strip() and not len(c) for r in p.findall(P+'run') for c in r)


def settings_of(p):
    """문단에 든 용지·단 설정, 머리말, 쪽 번호. 그 문단이 아니라 구역 전체에 걸리는 것들이다."""
    kids = {P+t for t in ('colPr', 'pageNum', 'newNum', 'header', 'footer')}
    return [c for run in p.findall(P+'run') for c in run if c.tag == P+'secPr' or c.tag == P+'ctrl' and any(k.tag in kids for k in c)]


def drop_page_settings(p):
    """구역 전체에 걸리는 설정을 뺀다. 베낀 문단에 남으면 설정이 두 벌이 되어 쪽이 엉키거나 한글이 꺼진다."""
    for s in settings_of(p):
        s.getparent().remove(s)


def open_places(ed, wanted):
    """부서마다 처음과 끝에 표시를 꽂고, 없던 부서는 표지를 베껴 자리를 만든다. 표시는 저장하기 전에 지운다."""
    def fence(name, nodes):
        ed.opens[name], ed.ends[name] = ET.Element(P+'p'), ET.Element(P+'p')
        ed.marks |= {ed.opens[name], ed.ends[name]}
        nodes[0].addprevious(ed.opens[name])      # 부서의 첫 문단이 곧 사업 제목이면 그 사업과 함께 옮겨 갈 수 있다
        ed.beyond(nodes[-1]).addnext(ed.ends[name])

    names = [d['이름'] for d in ed.table.get('부서', []) if d.get('범위')]
    for d in ed.table.get('부서', []):
        if d.get('범위') and (nodes := ed.held(d['범위'])):          # 사업을 모두 합치거나 옮기고 표지까지 지운 부서는 없어진다
            fence(d['이름'], nodes)
    for d in ed.table.get('부서', []):
        if d.get('범위') or d['이름'] not in wanted:        # 들어갈 사업이 승인되지 않은 새 부서는 만들지 않는다
            continue
        ed.need(d.get('뒤에'), f"새 부서 '{d['이름']}'을(를)")
        if not d.get('표지') or d.get('뒤에') not in ed.ends:
            raise Problem(f"새 부서 '{d['이름']}'에는 베낄 '표지'와 놓을 자리 '뒤에'(부서 이름)를 적으세요.")
        if isinstance(d['표지'], list):
            like, cover = ed.at(d['표지'][0][0])[0], ed.compose(d['표지'])
        else:
            (sec, _, hi), source, was = spans(d['표지'])[-1], ed.block(d['표지']), ''
            for n in [*ed.tops[sec][hi:][:FRONT], None]:         # 표지 위에 그림이 먼저 오면 이름이 적힌 데까지가 표지다
                was = max((ed.called(q, x) for q in source for x in names), key=len)        # '02 교육과정부'처럼 번호가 붙은 표지도 있다
                if was or n is None or len(source) == FRONT:
                    break
                source.append(n)
            if not was:
                raise Problem(f"표지 {d['표지']}에서 부서 이름을 찾지 못했습니다. 부서 이름이 글로 적힌 표지를 고르세요.")
            like, cover = source[0], [copy.deepcopy(n) for n in source]
            for part in [unwrapped(part) for n in cover for part in lines_of(n, ed.depts) if was in part.text]:
                rewrite(part, 0, len(part.text), part.text.replace(was, d['이름']), ed.colors)
            renumber(ed.book.head, cover, written=True)          # 본보기 표지의 번호가 '가, 가, 나'로 끊겨 있어도 새 표지는 이어 센다
            for n in cover:
                drop_page_settings(n)
                drop_memos(n)
        cover[0].set('pageBreak', '1')
        for n in reversed(cover):
            ed.ends[d['뒤에']].addnext(n)
        fence(d['이름'], cover)
        ed.covers.append(cover[0])
        ed.covered[d['이름']] = cover
        ed.joined |= {cover[0]} if like in ed.joined else set()       # 본보기 표지가 다음 제목과 한 쪽에 있었으면 새 표지도 그렇게
        ed.tidy(cover[0])


def retitle(ed, table, placed):
    """부서 표지가 있는 계획서에서, 옮겨 온 사업의 제목에 적힌 옛 부서 이름을 새 부서로 고친다. '교무기획부장'이면 '장'은 남는다. 사람 이름은 고칠 수 없어 메모로 묻는다."""
    home = {z['처음범위']: z['부서'] for z in placed if z['처음범위']}
    moved = [x for x in table.get('사업', []) if home.get(x.get('범위'), x['부서']) != x['부서']]
    names = {d: ed.name_of(d) for x in moved for d in (x['부서'], home[x['범위']])}          # 부서 이름을 이번에 '모두 바꾸기'로 바꿨으면 바뀐 이름이다
    for x in moved:
        if (title := ed.heir(ed.block(x['범위'])[0])) is not None and hand_title(ed, title, x, names[x['부서']], names[home[x['범위']]])[1]:
            ed.unsigned.append((title, {**x, '새부서': home[x['범위']]}))          # '옮기기'로 옮긴 사업에는 새 부서가 적혀 있지 않다


def hand_title(ed, title, x, old, new, stays=False):
    """옮긴 사업의 제목에 적힌 옛 부서를 새 부서로 바꾼다. (바꿨나, 제목인지 알 수 없는 곳에만 옛 부서가 적혀 있어 그대로 두었나). old와 new는 두 부서를 지금 부르는 이름이다.
    stays면 앞에 붙은 묶음 제목은 그대로 둔다."""
    short = ed.called(ed.block(x['범위'])[0], x['부서'])          # '교무기획부'를 '교무부'로 줄여 적기도 한다
    olds, box = {x['부서'], old, *([short] if LABEL.fullmatch(short) and in_charge(x['부서'], short) else [])}-{new}, Title(ed, x, title)
    parts, listed, rest = box.parts({*olds, new}, stays)
    edits = [(part, some) for part in (*parts, *listed) if (some := handed_over(part.text, olds, new, box.own[part]))]
    done = any(part in parts for part, _ in edits)
    for part, some in edits:
        unwrapped(part)
        k = next(k for k, q in enumerate(passages(part.para)) if q.slots[0] == part.slots[0])
        for a, b, said in some:          # 한 곳을 고치면 글 조각이 나뉘니 그때마다 다시 읽는다
            rewrite([*passages(part.para)][k], a, b, said, ed.colors)
    return done, not done and (torn(title, x['부서'], ed.depts) or not any(written_at(part.text, new) for part in parts) and any(handed_over(part.text, olds, new, box.own[part]) for part in rest))


class Title:
    """사업 x의 제목 문단 p에 든 글. 제목과 한 문단에 묶음 제목이나 장의 차례 상자, 본문의 표가 들어 있기도 하다."""

    def __init__(self, ed, x, p):
        self.p, self.names = p, [s for s in (x['이름'], renamed(x, ed.said[ed.block(x['범위'])[0]], saying(p, ed.depts)).get('새이름', '')) if s]          # 이번에 고친 이름도 사업 이름이다
        self.others = [y['이름'] for y in ed.table.get('사업', []) if y is not x and len(squeeze(y['이름'])[0]) > 3]
        order, self.units = {n: k for k, n in enumerate(p.iter())}, {}          # units는 {바깥 표나 글상자, 문단에 바로 적은 글이면 p: 거기 든 글들}
        for part in sorted(lines_of(p, ed.depts), key=lambda part: order[part.slots[0][0]]):
            self.units.setdefault(([a for a in part.para.iterancestors() if a.tag in (P+'tbl', P+'drawText')] or [p])[-1], []).append(part)
        self.named, self.lists, self.own = [], set(), {}          # 이름이 제목으로 적힌 곳들, 사업을 여럿 늘어놓은 차례들, {글: 이 사업의 이름이 적힌 자리들}
        for u, some in self.units.items():
            said, cells = '', defaultdict(list)
            for part in some:          # 이름을 여러 칸에 나눠 적기도 한다
                self.own[part], said = len(said), said+part.text+' '
                if part.text.strip():
                    cells[part.para.getparent() if one_line(u) else u].append(self.held(part.text))
            found = [at for name in self.names for at in spots(said, name)]
            for part in some:
                k, size = self.own[part], len(part.text)
                self.own[part] = [(max(a-k, 0), min(b-k, size)) for a, b in found if a < k+size and k < b]
            here = self.held(said if one_line(u) else ' '.join(part.text for part in some if u.find(P+'tr') in part.para.iterancestors()))[0]          # 여러 줄 표면 첫 줄에 적혀 있어야 제목이다
            if any(len(z) > 1 and any(other for _, other in z) for z in cells.values()) and (one_line(u) or not here):          # 한 칸에 여러 줄을 적었는데 다른 사업의 이름이 있다
                self.lists.add(u)
            elif here:
                self.named.append(u)

    def held(self, s):
        """글에 (이 사업의 이름이 있나, 다른 사업의 이름이 있나). '별빛 관찰 발표회' 안의 '별빛 관찰'은 세지 않는다."""
        found = {at: name in self.names for name in (*self.others, *self.names) for at in spots(s, name)}
        some = [own for (a, b), own in found.items() if not any((c, d) != (a, b) and c <= a and b <= d for c, d in found)]
        return any(some), not all(some)

    def nodes(self):
        """문단에 바로 든 개체 가운데 이름이 제목으로 적힌 것들"""
        some = [u if u is not self.p else next(part.slots[0][0] for part in self.units[u] if self.own[part]) for u in self.named]
        return {n if n.getparent().getparent() is self.p else next(a for a in n.iterancestors() if a.getparent().getparent() is self.p) for n in some}

    def parts(self, depts, stays):
        """문단의 글을 (제목에 드는 것들, 차례 상자에서 이 사업을 적은 줄들, 제목인지 알 수 없는 것들)로 나눈다. 번호나 부서(depts)만 적은 표와 글상자가 제목과 따로 놓이기도 한다.
        stays면 제목보다 앞에 적힌 글은 묶음 제목으로 보고 뺀다."""
        label = re.compile('|'.join([*map(re.escape, sorted(depts, key=len, reverse=True)), '부?장', '담당']))
        seat, lone = {u: k for k, u in enumerate(self.units)}, [u for u in self.units if one_line(u) and u not in self.lists]
        home = max(self.named, key=lambda u: (one_line(u), seat[u] if one_line(u) else -seat[u]), default=None)          # 묶음 제목과 한 문단에 있으면 뒤의 것이 사업 제목이다
        if home is None and (stays or not lone):          # 사업표의 이름이 제목과 다르다
            home = lone[-1] if lone else next((u for u in self.units if u not in self.lists), None)
        every = [(u, part) for u, some in self.units.items() for part in some]
        at, start = [k for k, (u, _) in enumerate(every) if u is home], 0
        if stays:
            start = at[0] if at and (len(at) == 1 or home.tag == P+'tbl' and one_line(home)) else next((k for k in at if self.own[every[k][1]]), len(every))
        mine, listed, rest = [], [], []
        for k, (u, part) in enumerate(every):
            said, ahead = ' ¦ '.join(q.text for q in self.units[u]), home is None or seat[u] < seat[home]
            if u in self.lists:
                if u.tag != P+'tbl' and self.held(part.text) == (True, False):
                    listed.append(part)
                elif home is None:
                    rest.append(part)
            elif k >= start and (u is home or one_line(u) and (ahead or u.tag != P+'tbl' and not self.held(said)[1]) or not re.search('[0-9A-Za-z가-힣]', label.sub('', said))):
                mine.append(part)
            else:
                rest.append(part)
        return mine, listed, rest


def one_line(u):
    """여러 줄 표가 아닌가"""
    return u.tag != P+'tbl' or len(u.findall(P+'tr')) == 1


def written_at(s, dept):
    """글에 부서 이름으로 적힌 자리들. 뒤에 '장'이 붙기도 한다. '과학정보부' 안의 '정보부'처럼 더 긴 이름의 일부는 아니다."""
    return [(a, b) for a, b in spots(s, dept) if not re.search('[가-힣]$', s[:a]) and re.match('장?(?![가-힣])', s[b:])]


def handed_over(s, olds, new, titles):
    """제목의 글에서 옛 부서를 새 부서로 바꿀 곳들 [(시작, 끝, 적을 글)]. 뒤의 것부터 차례로 바꾼다. '하늘부, 숲부'처럼 새 부서가 함께 적혀 있으면 옛 부서만 뺀다. 사업 이름의 자리(titles)에 든 부서 이름은 둔다."""
    def apart(at, some):
        return all(at[1] <= a or b <= at[0] for a, b in some)

    found = {at for old in olds for at in written_at(s, old) if apart(at, titles)}
    found = [(a, b) for a, b in sorted(found) if not any((c, d) != (a, b) and c <= a and b <= d for c, d in found)]
    after = max((b for _, b in titles), default=0)
    found = [at for at in found if at[0] >= after] or found          # 이름의 앞뒤에 모두 적혀 있으면 뒤의 것이 담당이다
    both, out = any(apart(at, [*titles, *found]) for at in written_at(s, new)), []
    for a, b in reversed(found):
        if both:
            b += s[b:b+1] == '장'
            lead, rest = re.search(r'\s*([,·/]?)\s*$', s[:a]), re.match(r'\s*([,·/]?)\s*', s[b:])
            a, b = (a, b+rest.end()) if rest[1] or not lead[1] and s[b+rest.end():] else (lead.start(), b)
        out.append((a, b, '' if both else new))
        s = s[:a]+out[-1][2]+s[b:]
    return out


def relabel(ed, rows):
    """부서 표지가 없는 계획서. 자리는 두고 제목에 적힌 부서 이름만 바꾼다. 나눌 때는 기록의 부서를 따른다."""
    names, goal = {d: ed.name_of(d) for x in rows for d in (x['부서'], x['새부서'])}, {ed.block(x['범위'])[0]: x['새부서'] for x in rows}
    for x in rows:
        if (title := ed.heir(first := ed.block(x['범위'])[0])) is None:
            continue
        stays = title is first and any(goal.get(q) != x['새부서'] and ed.heir(q) is not None for q in ed.groups.get(first, ()))          # 묶음 제목과 한 문단에 있고, 그 묶음에 남는 사업이 있다
        done, stray = hand_title(ed, title, x, names[x['부서']], names[x['새부서']], stays)
        if stray:
            ed.unsigned.append((title, x))
        elif not done:
            ed.sign(title, '', names[x['새부서']], x)          # 옛 부서를 찾지 못했으면 알린다


def foot(ed, end):
    """부서 끝에 붙일 자리. 끝에 'MEMO'나 '수정·보완 사항' 쪽이 있으면 그 앞이다. 그 쪽의 빈 줄과 표는 어느 사업의 글도 아니다."""
    q = end.getprevious()
    while q is not None and (q in ed.seats.values() or q not in ed.marks):
        if q in ed.tails:
            return q
        said = squeeze(text(q))[0]
        if NOTE_PAGE.fullmatch(said):
            up = q.getprevious()
            while up is not None and up not in ed.marks and up not in ed.tails and silent(up):          # 쪽 감추기만 든 문단이 그 쪽을 열기도 한다
                up = up.getprevious()
            if up is not None and up in ed.tails:
                return up
            q.set('pageBreak', '1')
            return q
        if said and ed.owner.get(q) is not None:
            break
        q = q.getprevious()
    return end


def relocate(ed, rows):
    """새부서가 정해진 사업을 새 부서의 같은 과제 묶음 뒤, 없으면 부서 끝으로 옮긴다."""
    programs = [x for x in ed.table['사업'] if x.get('범위')]
    heads = {id(x): ed.block(x['제목묶음'])[0] if x.get('제목묶음') else None for x in programs}
    for x in programs:
        # 묶음 제목과 사업 제목이 한 문단에 있으면 둘로 나눈 뒤에 옮긴다. 보이는 모양은 같다.
        p, group = heads[id(x)], [y for y in programs if heads[id(y)] is heads[id(x)]]
        if p is not None and p is ed.block(x['범위'])[0] and (p in ed.titles or any(y in rows for y in group)):
            title = ed.split_title(p)
            heads.update({id(y): title for y in group})
    key = {id(x): heading_key(h, ed.called(h, x['부서']) or x['부서']) if (h := heads[id(x)]) is not None else '' for x in programs}
    here = {}       # 부서 -> 거기 있는, 묶음 제목이 있는 사업들. 옮겨 온 사업은 맨 뒤에 더한다
    for x in programs:
        if key[id(x)] and x not in rows and ed.block(x['범위'])[0] not in ed.host:
            here.setdefault(x['부서'], []).append(x)
    for x in rows:
        new = x['새부서']
        ed.need(new, f"{x['번호']} {x['이름']}을(를)")
        if new not in ed.ends:
            raise Problem(f"'{new}'은(는) 부서 목록에 없습니다. 새로 만들 부서면 '부서'에 표지와 뒤에를 적어 넣으세요.")
        nodes, head = [q for q in ed.own(x) if q not in ed.tails], heads[id(x)]
        fresh = ed.begins_page(nodes[0])
        tail = nodes[max(n for n, q in enumerate(nodes) if n == 0 or not blank(q))+1:]
        if any(q.get('pageBreak') == '1' for q in [nodes[0], *([head] if head is not None else []), *tail]):       # 쪽을 채우던 뒤쪽 빈 줄은 두고 간다
            nodes = nodes[:len(nodes)-len(tail)]
            for q in tail:
                ed.drop(q)
        ed.pull(nodes, f"{x['번호']} {x['이름']}: ")
        if fresh:           # 쪽 맨 위의 표지나 묶음 제목 바로 뒤에 있던 사업도 옮긴 곳에서는 새 쪽에서 시작한다
            nodes[0].set('pageBreak', '1')
        # 같은 묶음의 마지막 사업 뒤. 자리를 기억해 두면 그 사이 정리한 빈 줄일 수 있으므로 넣을 때마다 문서에서 찾는다.
        spot = next((body[-1] for y in reversed(here.get(new, [])) if same_group(key[id(y)], key[id(x)]) and (body := ed.own(y)) and not ed.under_hung(body[0])), None)
        here.setdefault(new, []).append(x)
        if spot is None:
            if head is not None:
                title = copy.deepcopy(head)
                ed.copies.add(title)
                drop_page_settings(title)
                drop_memos(title)
                ed.sign(title, ed.called(head, x['부서']), ed.name_of(new), x)
                # 묶음 제목과 사업 제목이 다른 쪽으로 갈라지지 않게, 쪽 나눔은 앞에 오는 묶음 제목이 갖는다.
                title.set('pageBreak', '1' if fresh else '0')
                nodes[0].set('pageBreak', '0')
                nodes = [title, *nodes]
            anchor = foot(ed, ed.ends[new])
            for n in nodes:
                anchor.addprevious(n)
        else:
            spot = ed.beyond(spot, True)
            for n in reversed(nodes):
                spot.addnext(n)
        ed.tidy(nodes[0])


def seat_programs(ed, rows):
    """새 사업의 자리를 정한다. 표시해 둔 자리가 제 부서에 있으면 거기, 아니면 제 부서로 옮겨 간 앞 사업 뒤, 그것도 없으면 부서 끝이다."""
    for r in rows:
        seat, home = ed.seats[id(r)], ed.home(r)
        ed.need(home, f"새 사업 {r.get('사업', '')}을(를)")
        if home not in ed.ends or ed.dept_of(seat) == home:
            continue
        ahead = None if r['위치'] == home else ed.owner.get(ed.at(r['위치'])[0])
        body = ed.own(ahead) if ahead else []
        if body and ed.dept_of(body[-1]) == home:
            ed.beyond(body[-1]).addnext(seat)
        else:
            foot(ed, ed.ends[home]).addprevious(seat)


def unsqueeze(ed):
    """'한 줄로 입력' 칸에 칸보다 긴 글을 넣으면 글자가 눌려 겹친다. 이번에 글을 넣은 칸만 줄이 바뀌게 한다."""
    marked, heights, shapes = set(ed.colors.ids.values()), char_heights(ed.book.head), ed.book.head.find('.//'+H+'paraProperties')
    narrow, loose = {q.get('id'): q for q in shapes if any(b.get('lineWrap') == 'SQUEEZE' for b in q.iter(H+'breakSetting'))}, {}
    for root in ed.book.sections.values():
        for tc in root.iter(P+'tc'):
            sub = tc.find(P+'subList')
            tight = [q for q in sub.findall(P+'p') if q.get('paraPrIDRef') in narrow] if sub is not None else []
            if (sub is not None and (sub.get('lineWrap') == 'SQUEEZE' or tight) and any(r.get('charPrIDRef') in marked for r in sub.iter(P+'run'))
                    and crowding(tc, heights) > 1.25):
                sub.set('lineWrap', 'BREAK')
                for q in tight:          # 칸이 아니라 문단 모양에 걸려 있기도 하다. 같은 모양을 쓰는 다른 글이 바뀌지 않게 사본을 쓴다
                    if (old := q.get('paraPrIDRef')) not in loose:
                        twin = copy.deepcopy(narrow[old])
                        twin.set('id', str(len(shapes)))
                        for b in twin.iter(H+'breakSetting'):
                            b.set('lineWrap', 'BREAK')
                        shapes.append(twin)
                        shapes.set('itemCnt', str(len(shapes)))
                        loose[old] = twin.get('id')
                    q.set('paraPrIDRef', loose[old])


def owner_of(row, table, moving):
    """고친 자리가 결국 어느 부서 파일에 들어가는지 찾는다."""
    if row['작업'] == '모두 바꾸기':
        return '공통'
    if row['작업'] == '참고':
        return next((x['새부서'] if x in moving else x['부서'] for x in table.get('사업', []) if x['번호'] == row.get('사업')), '공통')
    where, programs, alone = str(row.get('위치', '')), table.get('사업', []), False
    if row['작업'] == '새 사업' or row['작업'] == '메모' and not re.match(r'\d+/', where):
        return next((x.get('새부서') or x['부서'] for x in programs if x['번호'] == row.get('사업')), where)
    if row['작업'] in ('옮기기', '베끼기'):       # 사업 밖에서 가져와 사업 끝에 붙인 글은 그 사업이 옮겨 가도 남는다
        alone, where = bool(table.get('부서')) and not any(covers(x.get('범위'), *address(where.split('-')[0])[:2]) for x in programs), str(row.get('뒤에', where))
    sec, top = address(where.split(',')[0].split('-')[0] if '#' not in where else where)[:2]
    for x in programs:
        if covers(x.get('범위'), sec, top):
            return x['새부서'] if x in moving and not (alone and top == spans(x['범위'])[-1][2]-1) else x['부서']
    return next((d['이름'] for d in table.get('부서', []) if covers(d.get('범위'), sec, top)), '공통')


def runs(places):
    """(구역, 문단)들을 이어진 것끼리 묶어 '0/4-0/6,0/9-0/9'처럼 적는다."""
    out = []
    for sec, i in places:
        if out and out[-1][0] == sec and out[-1][2] == i:
            out[-1][2] = i+1
        else:
            out.append([sec, i, i+1])
    return joined(out)


def sweep(ed):
    """사업이 모두 나가고 표지까지 지운 부서에 남은 빈 줄과 'MEMO' 쪽을 뺀다. 두면 그것만 든 부서 파일이 나온다."""
    for name in ed.opens:
        nodes = [p for p, _, dept in ed.places() if dept == name and p not in ed.marks]
        if nodes and all(not text(p).strip() and next(p.iter(P+'pic'), None) is None or NOTE_PAGE.fullmatch(squeeze(text(p))[0]) for p in nodes) and not any(p in ed.first for p in nodes):
            for p in nodes:
                p.getparent().remove(p)
            ed.cut.update(nodes)


def record_places(ed, moving):
    """고친 뒤의 부서와 사업 범위. 부서별 파일을 만들 때 쓴다. 꽂아 둔 표시를 빼기 전에 부른다."""
    known = [n for d in ed.table.get('부서', []) if d.get('범위') for n in ed.block(d['범위'])]
    outside = {p for tops in ed.tops.values() for p in tops}-set(known)       # 처음부터 부서 밖인 문단. 부서 안으로 옮겨 온 글은 그 부서의 것이다
    depts, mine, homes, before, said, alive = {}, {}, {}, None, set(), set()
    for p, place, dept in ed.places():
        if p in ed.marks:
            continue
        x = ed.owner.get(p)
        before = x if x is None or before is None or not blank(p) else before       # 새 사업 바로 뒤에 남은 앞 사업의 빈 줄은 새 사업의 것으로 센다
        mine.setdefault(id(before), []).append(place)
        homes.setdefault(id(before), dept)
        alive |= set() if silent(p) else {id(before)}
        if dept and ed.root(p) not in outside:
            depts.setdefault(dept, []).append(place)
            said |= set() if blank(p) else {dept}
    def retitled(x):        # 이번에 고친 제목의 번호와 이름. 부서 엑셀에는 한글 파일에 보이는 번호로 적는다
        p = ed.block(x['범위'])[0] if x.get('범위') else None
        return renamed(x, ed.said[p], saying(q, ed.depts)) if p in ed.said and (q := ed.heir(p)) is not None else {}

    return [{'이름': name, '범위': runs(at)} for name, at in depts.items() if name in said], [         # 빈 줄만 남은 부서는 없어진 것이다
        {'번호': x.get('번호', ''), '이름': x['이름'], '부서': homes[id(x)] or (x['새부서'] if x in moving else x['부서']),      # 직접 옮긴 사업까지, 지금 놓인 자리의 부서
         '범위': runs(mine[id(x)]), '처음범위': x.get('범위', ''), '담당': x.get('담당', ''), '이유': x.get('이유', ''),
         '판정': x.get('판정', ''), '처음부서': x['부서'], '제목묶음': x.get('제목묶음') or '', **({'들여옴': True} if x.get('들여옴') else {}), **retitled(x)}
        for x in (*ed.table.get('사업', []), *ed.guests) if id(x) in alive]          # 빈 줄만 남은 사업도 없어진 것이다


def apply(book, table, everything=False, color=MARKS['빨간'], ruler=None):
    ed, ruler = Editor(book, table, color), ruler or Ruler(book)
    known = sorted(people(book))            # 고치기 전에 적혀 있던 이름. 지우거나 바꾼 글에만 있던 이름도 부서 엑셀에서 가린다
    programs = [x for x in table.get('사업', []) if x.get('범위')]
    front = {x['번호']: x['범위'] for x in fronts(book, table.get('부서', []), programs)}          # 부서 표지만 있는 쪽
    todo = [r for r in table.get('고침', []) if approved(r, everything) or r.get('작업') == '참고' and r.get('확인') != '제외']
    for r in todo:
        if r.get('작업', '') not in ORDER:
            raise Problem(f"작업 이름을 확인하세요. {r.get('작업')!r} (쓸 수 있는 것 {', '.join(ORDER)})")
    failed, ranked, fresh = [], [], [r for r in todo if r['작업'] == '새 사업']
    absent = {x['번호'] for x in table.get('사업', []) if not x.get('범위')}-{r.get('사업') for r in fresh}
    todo = [r for r in todo if not (r['작업'] == '메모' and str(r.get('위치', '')).strip() in absent)]            # 넣지 않기로 한 새 사업에 단 물음은 함께 빠진다

    def attempt(work, r):       # 안 되는 고침은 까닭을 모아 한꺼번에 알린다
        try:
            work(r)
            return True
        except KeyError as e:
            failed.append((r, f'{e} 칸이 비었습니다.'))
        except Problem as e:
            failed.append((r, str(e)))
        except (IndexError, TypeError, ValueError, AttributeError) as e:
            failed.append((r, f'적은 모양이 다릅니다. ({type(e).__name__}: {e})'))

    early = {'새 사업': ed.reserve, '행 넣기': ed.plan_row, '넣기': ed.aim, '메모': ed.anchor, '바꾸기': ed.anchor, '모두 바꾸기': ed.seek,         # 글을 고치기 전에 할 일
             **dict.fromkeys(('칸', '지우기', '행 지우기', '옮기기', '베끼기'), ed.compare)}
    for r in todo:          # 표를 고치기 전에 그 높이와 쪽에 남은 자리를 적어 둔다
        if '#' in str(r.get('위치') or '') and r['작업'] in ('행 넣기', '칸', '바꾸기', '넣기'):
            try:
                ed.watch(r)
            except Problem:
                continue            # 자리가 틀린 고침은 아래에서 알린다
    ready = {id(r) for r in sorted(todo, key=lambda r: r['작업'] != '새 사업') if r['작업'] not in early or attempt(early[r['작업']], r)}
    todo = [r for r in todo if id(r) in ready]
    for n, r in enumerate(todo):
        try:            # 같은 행 아래에 여러 행을 넣으면 뒤의 것부터 넣어야 적은 순서가 된다
            ranked.append((ed.turn(r, todo), -n if r['작업'] == '행 넣기' else n, r))
        except (KeyError, Problem) as e:
            failed.append((r, f'위치를 읽을 수 없습니다. {e}'))
    for *_, r in sorted(ranked, key=lambda t: t[:2]):
        if r['작업'] != '새 사업' and attempt(getattr(ed, r['작업'].replace(' ', '')), r):
            ed.log.append(r)
    moving = [x for x in programs if x.get('새부서') and x['새부서'] != x['부서'] and approved(x, everything) and not all(map(silent, ed.own(x)))]          # 새 부서를 적었어도 글을 모두 지운 사업은 합친 것이다. 제목만 갈아 끼운 사업은 옮긴다
    if not failed:
        ed.slim()
        ed.hold_pages()
        if ed.ranged:
            open_places(ed, {x['새부서'] for x in moving} | {ed.home(r) for r in fresh})
            relocate(ed, [x for x in moving if ed.block(x['범위'])[0] not in ed.host and ed.own(x)])       # 직접 적은 옮기기를 따른다
        else:
            relabel(ed, moving)
        seat_programs(ed, fresh)
        ed.log += [r for r in fresh if attempt(ed.새사업, r)]
        ed.settle()
        sweep(ed)
        if lost := ed.lost():
            raise Problem(f'지우라고 하지 않은 글 {len(lost)}곳이 반영하다가 빠져 멈췄습니다. 이 글이 든 사업의 옮기기와 고침을 나눠서 다시 해 보세요.'
                          + ''.join(f'\n  "{text(p)[:60]}"' for p in lost[:5]))
    for h in ed.hung if not ed.ranged else ():          # 부서 표지가 없는 계획서에서는 원래 있던 묶음 제목처럼 어느 사업의 글도 아니다. 두면 앞 사업을 맡은 부서의 파일 끝에 붙는다
        ed.owner.pop(h, None)
    depts, placed = record_places(ed, moving) if not failed else ([], [])
    there, moved = {p: dept for p, _, dept in ed.places() if dept}, {p for r in ed.log if r['작업'] == '옮기기' for p in ed.loads[id(r)] if p in ed.spot}

    def settled(p):         # 부서 표지가 없으면 그 글이 든 사업의 부서
        x = ed.owner.get(p) if not ed.ranged else None
        return there.get(p) or (x['새부서'] if x in moving else x['부서'] if x else '') or '공통'

    for r in ed.log:            # 옮기거나 베낀 글과, 옮겨 간 문단에서 고친 글은 정말 놓인 부서에 알린다
        if load := ed.loads.get(id(r)):
            if load[0] in there:
                r['부서'] = there[load[0]]
            r.update({'놓인사업': x['번호'] or x['이름']} if (x := ed.owner.get(load[0])) else {}, 통째로=any(n in ed.leads for n in load))
            if r.get('_제목만'):          # 앞 사업의 끝에 붙였어도, 바로 아래에 오는 사업의 제목이다
                r['놓인사업'] = (x['번호'] or x['이름']) if (x := ed.below(next((n for n in reversed(load) if n.getparent() is not None), load[-1]))) else ''          # 함께 베낀 빈 줄은 쪽을 맞추며 빠지기도 한다
                r.update({} if ed.ranged else {'부서': '공통'})
            r['옮긴글'] = ' '.join(filter(None, (spelled(n) for n in (ed.block(r['위치']) if r['작업'] == '옮기기' else load) if n.getparent() is not None)))[:1500]        # 거기에 따로 붙인 글은 제 줄이 있다
        elif r['작업'] in ('바꾸기', '칸', '넣기', '메모', '행 넣기', '행 지우기') and re.match(r'\d+/', str(r['위치'])) and ed.touched(r) in moved:
            r['부서'] = settled(ed.touched(r))
    kept = {x['처음범위'] for x in placed}
    parted = [{**{k: x.get(k, '') for k in ('번호', '이름', '부서', '판정', '이유')}, '받은사업': list(dict.fromkeys(r['놓인사업'] for r in ed.log if r['작업'] == '옮기기' and r.get('놓인사업') and covers(x['범위'], *address(str(r['위치']).split('-')[0])[:2])))}
              for x in programs if not failed and x['범위'] not in kept and ed.block(x['범위'])[0] in ed.cut]          # 제목까지 지워 없어진 사업
    for m in ed.marks:
        if m.getparent() is not None:
            m.getparent().remove(m)
    if not failed and ed.ranged:
        retitle(ed, table, placed)
    unsqueeze(ed)
    if not failed:
        named = {*ed.signs}
        for nodes in ed.drafts.values():          # 새 사업은 제목만. 본문의 '1. 기간 | …' 같은 표도 제목처럼 생겼다
            named |= {*[n for n in nodes if n in ed.titled], *[n for n in nodes if n not in ed.titled and (title_cells(n) or boxed_title(n))][:1]}
        snug(book, ruler, ed.colors, {*named, *ed.copies, *ed.titles.values(), *(q for p in (*ed.groups, *ed.leads) if (q := ed.heir(p)) is not None)})
    hang(book, ruler)
    for r in ed.log:
        r.setdefault('부서', owner_of(r, table, moving))
        if r.get('곳'):             # 모두 바꾸기: 부서마다 몇 곳인지
            r['부서별'] = dict(Counter(settled(p) if (p := ed.block(at)[0]) in moved else owner_of({'작업': '바꾸기', '위치': at}, table, moving) for at in r['곳']))
    now = {p: f'{s}/{i}' for s in book.sections for i, p in enumerate(book.tops(s))} if ed.unsigned else {}
    unsigned = [{'번호': x['번호'], '이름': x['이름'], '새부서': x['새부서'], '위치': now[p], '글': saying(p).replace('\n', ' | ')[:80]} for p, x in ed.unsigned if p in now]
    noted = {ed.touched(r) for r in ed.log if r['작업'] == '메모' and re.match(r'\d+/', str(r.get('위치')))}
    for x in table.get('사업', []) if not failed else ():          # 옮겨 온 사업의 제목에는 옛 담당 이름이 남는다. 부서가 한글 파일만 열어도 알게 한다
        now, title = next((z for z in placed if z['처음범위'] and z['처음범위'] == x.get('범위')), None), ed.block(x['범위'])[0] if x.get('범위') else None
        if now and now['부서'] != x['부서'] and title not in noted and (p := ed.heir(title)) is not None:
            old = [name for name in known if name in ed.said.get(title, saying(title))]          # 새 담당으로 이미 고친 이름은 묻지 않는다
            for parts in (strips([q]) for q in p.iter(P+'p') if not skipped(q)):
                if parts and (at := next((m.span() for name in old if (m := re.search(re.escape(name), ''.join(part.text for _, part in parts)))), None)):
                    ed.memos.add(*widest(parts, *at), f"{x['부서']}에서 옮겨 온 사업입니다. 담당 이름을 고쳐 주세요.")
                    break
    return ed.log, failed, {'부서': depts, '사업': placed, '표지': [{**x, '처음범위': front[x['번호']]} for x in fronts(book, depts, placed, False) if x['번호'] in front], '고침': ed.log, '옮긴사업': moving, '합친사업': parted, '정할것': table.get('정할것', []),
                            '새부서표지': {name: '\n'.join(filter(None, map(spelled, nodes))) for name, nodes in ed.covered.items()},
                            '옮긴자리': {'{}/{}'.format(*ed.spot[p]): x['번호'] or x['이름'] if (x := ed.owner.get(p)) else '' for p in moved},
                            '못바꾼제목': unsigned, '처음문단수': {str(s): len(tops) for s, tops in ed.tops.items()}, '문단수': {str(s): len(book.tops(s)) for s in book.sections},
                            '색': next((k for k, v in MARKS.items() if v == color), '빨간'), '가릴이름': known}


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('book')
    ap.add_argument('rest', nargs='*')
    ap.add_argument('--all', action='store_true', help='확인하지 않은 것도 넣어 본다(시험본)')
    ap.add_argument('--color', choices=list(MARKS), default='빨간', help='바뀐 글의 색')
    ap.add_argument('--plain', help='칠한 색을 원래대로 되돌린 새 파일')
    a = ap.parse_args(argv)
    book = Book(a.book)
    if a.plain:
        n = unmark(book)
        book.save(new_path(a.plain))
        print(f'표시한 글자 모양 {n}개를 원래 색으로 되돌렸습니다. {a.plain}')
        return
    if len(a.rest) != 2:
        raise Problem('쓰는 법은 python apply.py --help 로 보세요.')
    table, out = load_table(a.rest[0]), new_path(a.rest[1])
    if not a.all:
        import table as sheet          # table.py가 이 파일을 부르므로 여기서 부른다
        if odd := sheet.blocking(table):
            raise Problem('짝이 어긋난 고침이 있습니다. 그대로 반영하면 글이 사라지거나 없는 사업이 앞쪽 표에 실립니다. 선생님께 보이고 짝을 맞춘 다음 하세요. '+sheet.AGAIN+'\n'+'\n'.join('  '+s for s in odd[:20]))
    log, failed, record = apply(book, table, a.all, MARKS[a.color])
    if failed:
        for r, why in failed:
            name = f"{r.get('사업', '')} {r['작업']} {r.get('위치', '')}".strip()
            print(f"✗ 고침 {r['순번']} ({name}): {why.strip()}" if r.get('순번') else f'✗ {name}: {why.strip()}')          # '고침 4와 합치세요'라고 할 때 이쪽도 몇 번인지 알게
        raise Problem(f'{len(failed)}건을 반영하지 못해 파일을 만들지 않았습니다. 판정 파일에서 고쳐 다시 합친 뒤 하세요.')
    book.save(out)
    notes = out.with_suffix('.기록.json')
    if (was := Path(a.book).with_suffix('.기록.json')).is_file() and (rows := load_json(was).get('채운표')):          # fill.py가 앞장에 채운 표. 엑셀에 이어 싣는다
        record['채운표'] = rows
    save_json(notes, record)
    moving = [x for x in table.get('사업', []) if x.get('새부서') not in ('', None, x['부서'])]
    waiting, stay = (0 if a.all else sum(not str(r.get('확인') or '').strip() and r.get('작업') != '참고' for r in rows) for rows in (table.get('고침', []), moving))
    for r in log:
        if r.get('남긴곳'):
            print(f"'{r['지금']}'인지 알 수 없어 바꾸지 않은 {len(r['남긴곳'])}곳. 띄어쓰기가 다르고 뒤에 말이 이어지거나, 줄이 나뉘었거나, 번호 앞뒤에 하이픈이 있거나, 이번에 새로 적은 글입니다. "
                  '맞으면 따로 고치세요.\n'+'\n'.join('  '+s for s in r['남긴곳'][:20]))
        if r.get('붙은말'):
            print(f"'{r['지금']}'이(가) 든 더 긴 말도 바꿨습니다: {', '.join(r['붙은말'][:20])}. 뜻이 다른 말이면 그 자리를 '빼고'에 적으세요.")
    if rows := record['못바꾼제목']:
        print(f"옮긴 사업의 제목에서 옛 부서 이름을 찾지 못해 그대로 둔 {len(rows)}곳. 결과 문서의 주소입니다. 한글에서 새 부서 이름으로 고치거나, 사업 제목이면 '바꾸기'로 적어 다시 반영하세요.\n"
              + '\n'.join(f"  [{r['위치']}] {r['번호']} {r['이름']} → {r['새부서']}: {r['글']}" for r in rows))
    print(f"고침 {len(log)}건, 부서를 옮긴 사업 {len(record['옮긴사업'])}개 반영. 확인을 기다리는 고침 {waiting}건, 옮길 사업 {stay}개.")
    print(f'{out.name}, {notes.name} 저장. 다음은 hwp.py fit으로 칸과 쪽을 맞추고 확인합니다.')


if __name__ == '__main__':
    cli(main)
