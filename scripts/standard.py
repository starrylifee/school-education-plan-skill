"""교육청 주요업무를 쪽마다의 글로 읽는다. 받은 PDF도 되고 스킬에 든 기준표도 된다. outline.py, table.py, again.py가 함께 쓰고, 직접 실행하지 않는다.

명령에서 주요업무 PDF를 적는 자리에 '서울2027'이라고 적으면 스킬의 '자료' 폴더에 든 기준표를 읽는다.
기준표는 「2027 서울교육 주요업무」에서 초등학교가 할 일만 뽑아 우리말로 새로 쓴 것이다. 쪽수는 그 책의 쪽이다.
"""
from pathlib import Path
import re

from hwpx import Problem, load_json, squeeze

STANDARD = Path(__file__).parent.parent/'자료'/'2027 서울교육 기준표.json'
CALLED = {'서울2027', '2027서울', '기준표', '서울'}


def policy(word):
    """명령에 적은 주요업무의 파일. '서울2027'이면 스킬에 든 기준표다. 주요업무가 아니면 빈 글"""
    word = str(word or '')
    if squeeze(word)[0] in CALLED:
        return str(STANDARD)
    return word if word.lower().endswith('.pdf') or word.endswith('기준표.json') else ''


def pages_of(path, rich=False):
    """쪽마다의 글. rich면 읽는 이를 위해 항목 아래에 (갈래 · 대상 · 맡을 만한 부서 · 계획서에서 찾을 말)을 적는다. 견주는 도구에는 항목의 글만 준다."""
    path = policy(path) or str(path)
    if path.lower().endswith('.pdf'):
        if not Path(path).is_file():
            raise Problem(f'주요업무 PDF가 없습니다. {path}')
        import pymupdf as fitz
        from review import unwrap
        fitz.TOOLS.mupdf_display_errors(False)          # 글꼴 경고가 수천 줄 나오는 PDF가 있다
        try:
            with fitz.open(path) as doc:
                pages = [unwrap(p.get_text()) for p in doc]
        except (fitz.FileDataError, fitz.EmptyFileError, ValueError) as e:          # 깨졌거나 암호가 걸린 파일
            raise Problem(f'PDF를 열 수 없습니다. 암호가 걸렸거나 깨진 파일인지 보세요. {Path(path).name} ({e})') from None
        if pages and not any(re.search('[가-힣A-Za-z]{2}', s) for s in pages):
            raise Problem(f'{Path(path).name}에는 글이 없습니다. 종이를 그림으로 뜬 PDF입니다. Read 도구로 쪽을 그림으로 보거나, 글이 든 파일을 달라고 하세요.')
        return pages
    t = load_json(path)
    if not isinstance(t, dict) or '과제' not in t:
        raise Problem(f'{Path(path).name}은(는) 기준표가 아닙니다. 주요업무 PDF나 서울2027을 적으세요.')
    pages = [[] for _ in range(int(t.get('쪽수') or max(x['쪽'] for x in t['과제'])+5))]
    for x in t['과제']:
        pages[x['쪽']-1] += [x['번호'], x['이름'], *([f"  한 줄로: {x['한줄']}"] if rich and x.get('한줄') else [])]
        for item in x['항목']:
            here = pages[item['쪽']-1]
            here.append(f"– {item['글']}")
            if item.get('신규'):
                here.append('신규')
            if rich:
                more = [item.get('갈래'), item.get('대상'), ', '.join(item.get('부서') or []), '찾기 '+', '.join(item.get('찾을말') or []), item.get('풀이') and '풀이 '+item['풀이']]
                here.append('    ('+' · '.join(filter(None, more))+')')
        if rich and x.get('해당없음'):
            pages[x['쪽']-1].append(f"  초등학교에 해당하는 것 없음: {x['해당없음']}")
    return ['\n'.join(rows) for rows in pages]


def item_key(s):
    """견줄 때 쓰는 항목의 글. 띄어쓰기와 앞의 줄표, 끝의 마침표를 뺀다."""
    return squeeze(s)[0].strip('–-.')


def kinds_of(path):
    """기준표의 {항목의 글: 갈래}. PDF면 빈 것이다."""
    path = policy(path) or str(path)
    return {} if path.lower().endswith('.pdf') else {item_key(i['글']): i.get('갈래', '') for x in load_json(path)['과제'] for i in x['항목']}


def retold(rows):
    """근거로 적은 글이 책의 문장이 아니라 스킬에 든 기준표의 글인가. 책에서 그 문장을 찾으면 나오지 않으니 받는 사람에게 알린다."""
    said = {item_key(r.get('원문') or '') for r in rows}-{''}
    if not said or not STANDARD.is_file():
        return False
    items = [squeeze(i['글'])[0] for x in load_json(STANDARD)['과제'] for i in x['항목']]
    return sum(any(s in i or i in s for i in items) for s in said)*2 > len(said)


def names_in(t):
    """{과제 번호: 이름}. 번호가 없는 핵심과제는 뺀다."""
    codes = {**t.get('묶음', {}), **{x['번호']: x['이름'] for x in t['과제']}}
    return dict(sorted(((c, name) for c, name in codes.items() if re.fullmatch(r'\d-\d{1,2}(?:-\d{1,2})?', c)), key=lambda t: tuple(map(int, t[0].split('-')))))


def names_of(path):
    """기준표에 적힌 과제 이름. PDF면 None이고, 차례에서 찾아야 한다."""
    path = policy(path) or str(path)
    return None if path.lower().endswith('.pdf') else names_in(load_json(path))
