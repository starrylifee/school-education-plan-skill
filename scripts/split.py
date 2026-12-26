"""반영을 마친 계획서를 부서별 파일로 나눈다. 전송하는 기능은 없다.

  python split.py 결과.hwpx 부서파일                     선생님이 돌려받을 날을 정해 주셨으면 --deadline "날짜"를 붙인다
  python split.py 결과.hwpx 부서파일 --dates-later       연도와 날짜는 나중에 고치기로 했으면. 안내문이 그에 맞게 바뀐다

부서마다 폴더를 만들고 세 가지를 넣는다.
  부서명.hwpx       그 부서가 맡은 부분
  바뀐 내용.xlsx    우리 부서 사업, 무엇을 왜 바꿨는지와 주요업무 쪽수, 옮겨 오거나 보낸 사업, 확인할 것
  안내.txt          확인하고 고치는 방법
부서에 들지 않은 앞쪽 표, 특색사업, 부록은 '앞장과 부록' 폴더에 따로 나온다. 교육과정부가 바뀐 곳을 볼 때 쓰고 부서에는 보내지 않는다.
apply.py가 결과 옆에 만든 '결과.기록.json'을 함께 읽는다. 부서가 차례로 묶여 있지 않은 계획서는 사업의 '부서'를 따라 흩어진 부분을 모은다.
"""
import argparse
from collections import Counter, defaultdict
from pathlib import Path
import re

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.properties import PageSetupProperties

from hwpx import (CLOSED, H, MARKS, P, Book, Problem, address, cell_text, cli, clip, elsewhere, load_json, masked, new_path, old_marks, outer_tables, own_text, particle, passages, people, save_clip,
                  spans, squeeze, veil)
from standard import retold


def sheet(wb, title, header, rows, widths):
    ws = wb.create_sheet(title)
    ws.append(header)
    for row in rows:
        ws.append([v if isinstance(v, int) else ILLEGAL_CHARACTERS_RE.sub('', str(v or '')) for v in row])     # PDF에서 옮긴 글에 섞인 제어 문자
    line = Side(style='thin', color='C8CED6')
    write = {i for i, h in enumerate(header) if h in ('답', '확인')}         # 선생님이 적는 칸은 노란색
    plain = {i for i, h in enumerate(header) if h in ('답', '정한 답', '초안에 넣은 안', '바꿀 글', '새 부서')}      # '5월 3일'을 엑셀이 날짜로 바꾸지 않게 글자 칸으로
    for i, w in enumerate(widths):      # 너비 0은 도구만 보는 숨은 칸
        ws.column_dimensions[chr(65+i)].width, ws.column_dimensions[chr(65+i)].hidden = w or 10, not w
    for n, r in enumerate(ws.iter_rows()):
        for i, c in enumerate(r):
            c.alignment = Alignment(wrap_text=True, vertical='top')
            c.border = Border(left=line, right=line, top=line, bottom=line)
            if n == 0:
                c.font, c.fill = Font(bold=True), PatternFill('solid', fgColor='DDE7F0')
            elif i in write:
                c.fill = PatternFill('solid', fgColor='FFF8D6')
            if n and i in plain:
                c.number_format = '@'
            if isinstance(c.value, str):
                c.data_type = 's'
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions
    ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 'landscape', 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    return ws


def ranges_by_dept(where):
    """부서 표지가 있으면 부서 범위를, 없으면 사업 범위를 부서별로 모은다."""
    if where.get('부서'):
        return {d['이름']: spans(d['범위']) for d in where['부서']}
    out = {}
    for x in where['사업']:
        if not x['부서']:
            raise Problem(f"사업 '{x['이름']}'의 부서가 비어 있습니다. 사업표를 채우세요.")
        out.setdefault(x['부서'], []).extend(spans(x['범위']))
    return {k: sorted(v) for k, v in out.items()}


DONE = {'바꾸기': '문장 고침', '모두 바꾸기': '이름 바꿈', '넣기': '문장 넣음', '칸': '표 칸 고침', '행 넣기': '표에 줄 넣음', '행 지우기': '표에서 줄 뺌',
        '지우기': '글 뺌', '옮기기': '자리 옮김', '베끼기': '베껴 넣음', '메모': '확인 부탁(메모)', '참고': '참고', '새 사업': '새 사업 넣음'}



def done_word(r):
    """엑셀의 '작업' 칸에 적는 말. 묶음 제목만 베낀 것은 앞장의 사업을 실은 것과 갈라 적는다."""
    return '과제 제목 넣음' if r.get('_제목만') and r.get('작업') == '베끼기' else DONE.get(r.get('작업'), '')


EVERYONE = {'전체', '공통'}          # 부서 칸에 이렇게 적으면 모든 부서다
AGREED = re.compile('(네|넵|예|응|좋아요|좋습니다|그럼|모두|전부|다)*추천(안|하신|해주신)*((대로|으로)(진행|반영|처리|결정|승인|동의|찬성)?'
                    '(요|함|한다|해요?|해?주세요|해?주십시오|하세요|하십시오|하시죠|하죠|하면(됩니다|돼요)|합니다|합시다|할게요|하겠습니다|하기로(함|해요|합니다|했습니다)|'
                    '부탁(드립니다|드려요|해요|합니다)?|좋(아요|습니다|겠습니다|겠어요)|감사합니다)*)?')


def agreed(answer):
    """'추천대로', '네, 추천대로 해 주세요'처럼 추천을 따른다는 말인가. '추천 말고 …'나 '추천대로 하되 …'는 다른 결정이다."""
    said = str(answer or '')
    return '?' not in said and bool(AGREED.fullmatch(re.sub('[^0-9A-Za-z가-힣]', '', said)))


def locate(record):
    """고침마다 글이 바뀐 사업(고친사업)과, '옮기기'로 글이 빠져나간 사업과 부서(보낸사업, 보낸부서)를 적는다. 부서 밖의 글이면 '공통'이다."""
    seats = {(s, i): x['번호'] or x['이름'] for x in record['사업'] for s, lo, hi in spans(x.get('처음범위')) for i in range(lo, hi)}

    went = record.get('옮긴자리', {})

    def seat(at, now=True):       # 고치기 전 주소의 글이 든 사업. now면 '옮기기'로 옮겨 간 문단은 지금 든 사업이다
        try:
            sec, top = address(at if '#' in at else re.split('[,-]', at)[0])[:2]
        except Problem:
            return ''
        return went[f'{sec}/{top}'] if now and f'{sec}/{top}' in went else seats.get((sec, top), '')

    homes = {r['사업']: [r.get('부서')] for r in record['고침'] if r.get('사업') and r['작업'] in ('바꾸기', '넣기', '칸', '지우기')}        # 글이 모두 빠져 목록에 없는 사업은 함께 적은 고침에서 안다
    homes.update((x['번호'] or x['이름'], [x['부서'], x.get('처음부서') or x['부서']]) for x in record['사업'])          # 사업을 통째로 '옮기기' 했으면 지금 부서는 받은 부서다
    for r in record['고침']:
        r['고친사업'] = [seat(at) for at in r.get('곳') or ()] or [r['놓인사업'] if '놓인사업' in r else r.get('사업', '') if r['작업'] == '새 사업' or r['작업'] == '메모' and '/' not in str(r['위치']) else seat(str(r.get('뒤에' if r['작업'] in ('옮기기', '베끼기') else '위치') or ''))]
        if r['작업'] == '옮기기':
            r['보낸사업'] = seat(str(r['위치']), False)
            depts = homes.get(r['보낸사업'] or r.get('사업'), [r.get('떠난부서') or '공통'])
            r['보낸부서'] = next((d for d in depts if d != r.get('부서')), depts[0])


LONG = 300          # 이보다 긴 문단은 문장 전체 대신 바꾼 말만 보인다


def reaches(r, dept):
    """그 부서의 글이 바뀌었나. 옮긴 글은 보낸 부서와 받은 부서가 모두 안다."""
    return dept in (r.get('부서별') or [r.get('부서')]) or r.get('보낸부서') == dept


def label(x):
    """사업을 부르는 말. 이번에 제목의 번호나 이름을 고쳤으면 한글 파일에 보이는 대로 적고 옛 번호를 괄호에 둔다."""
    return f"{x.get('새번호') or x['번호']} {x.get('새이름') or x['이름']}".strip()+f"(전에는 {x['번호']})"*bool(x.get('새번호') and x['번호'])


def report(folder, dept, record, hidden=()):
    home = {x['번호'] or x['이름']: x['부서'] for x in record['사업']}
    names = {x['번호'] or x['이름']: label(x) for x in record['사업']}

    def pair(r):        # 낱말만 바꾼 고침도 문장 전체를 보여 준다. 너무 긴 문단이면 바꾼 말만.
        long = r.get('앞뒤') and max(map(len, r['앞뒤'])) <= LONG
        return [str(s or '') for s in (r['앞뒤'] if long else [r.get('지금', ''), r.get('바꿀', '')])]

    def empty(r):       # 쪽을 맞추려고 뺀 빈 줄은 알릴 것이 없다
        return r['작업'] == '지우기' and not re.search('[가-힣A-Za-z0-9]', str(r.get('지금', '')).replace('빈 줄', ''))

    depts = {squeeze(n)[0] for n in (*home.values(), *(d['이름'] for d in record.get('부서', [])))}-{''}

    def hears(r):       # 사업이 비었거나 목록에 없는 참고는 모든 부서에, 사업 칸에 부서 이름을 적은 참고는 그 부서에 알린다
        to = squeeze(r.get('사업', ''))[0]
        return r['작업'] == '참고' and r.get('부서') == '공통' and (to == squeeze(dept)[0] or to not in depts)

    def told(r):        # 앞쪽 시수표처럼 부서 밖을 고친 것도 '알릴부서'에 적은 부서는 안다
        return not {squeeze(dept)[0], *EVERYONE}.isdisjoint(squeeze(w)[0] for w in str(r.get('알릴부서', '')).split(','))

    mine_ = [r for r in record['고침'] if (reaches(r, dept) or hears(r) or told(r)) and not empty(r)]
    memos, tips, done = [r for r in mine_ if r['작업'] == '메모'], [r for r in mine_ if r['작업'] == '참고'], []
    for r in mine_:             # 한 자리의 문장을 여러 번 고쳤으면 처음 글과 마지막 글만 한 줄로 보인다. 4월→5월과 5월→6월은 자리가 다르면 다른 고침이고, 긴 문단은 고침마다 바꾼 말만 보인다
        before = next((m for m in done if r.get('앞뒤') and m.get('앞뒤') and m['위치'] == r['위치'] and m['앞뒤'][1] == r['앞뒤'][0]
                       and max(map(len, (*m['앞뒤'], *r['앞뒤']))) <= LONG), None)
        if before:
            before.update(앞뒤=[before['앞뒤'][0], r['앞뒤'][1]], 왜='\n'.join(dict.fromkeys(filter(None, (before.get('왜'), r.get('왜'))))),
                          쪽=before.get('쪽') or r.get('쪽'), 원문=before.get('원문') or r.get('원문', ''))
        elif r['작업'] not in ('메모', '참고'):
            done.append(dict(r))
    done.sort(key=lambda r: r.get('중요') != '꼭')
    came = [x for x in record['옮긴사업'] if x['새부서'] == dept]
    gone = [x for x in record['옮긴사업'] if x['부서'] == dept]
    parted = [x for x in record.get('합친사업', []) if x['부서'] == dept]

    def into(x):        # 합친 사업의 글이 간 사업들
        return ', '.join(names.get(k, k) for k in x.get('받은사업', []))

    def about(q):       # 부서 칸이 비었거나 '전체'면 모든 부서에 묻는다
        names_ = {squeeze(w)[0] for w in str(q.get('부서', '')).split(',')}-{''}
        return not names_ or squeeze(dept)[0] in names_ or bool(names_ & EVERYONE)

    def concerns(q):    # 이미 정한 것은 부서 이름이나 사업 번호, 사업 이름이 나오는 부서만 알면 된다
        said, named = ' '.join(str(q.get(k, '')) for k in ('물음', '추천', '이유', '답')), set()
        for name in {*home.values(), *(x['새부서'] for x in record['옮긴사업'])}-{''}:
            if any(len(w) > 1 and w in squeeze(said)[0] for w in re.split('[/·]', squeeze(name)[0])):
                named.add(name)
        for code in filter(None, home):
            if '-' in code and re.search(rf'(?<![\d-]){re.escape(code)}(?![\d-])', said):
                named |= {home[code], *(x['새부서'] for x in record['옮긴사업'] if x['번호'] == code)}
        named |= {dept for x in (*record['사업'], *record['옮긴사업'], *record.get('합친사업', [])) if dept in (x['부서'], x.get('새부서')) and squeeze(x['이름'])[0] in squeeze(said)[0]}
        named |= {dept for x in parted if ('-' in x['번호'] or len(x['번호']) > 3) and re.search(rf'(?<![\d-]){re.escape(squeeze(x["번호"])[0])}(?![\d-])', squeeze(said)[0])}          # 없어진 사업의 부서가 까닭을 모르면 안 된다. 2-1-1은 2-1-12가 아니다
        return q.get('부서') or not q.get('답') or dept in named            # 어느 부서의 것인지 적지 않은 결정은 싣지 않는다. 모두가 알아야 하면 부서에 '전체'라고 적는다

    draft = bool(record.get('초안'))

    def settled(q):     # (구분, 정한 답). 초안에서 추천대로 넣어 둔 것을 정해진 일로 적으면 부서가 확정으로 읽는다
        if re.match('나중에', str(q['답']).strip()):
            return '나중에 정하기로 함', q['답']
        said = q.get('추천') if q.get('추천') and agreed(q['답']) else q['답']
        return ('초안에 이렇게 넣음(선생님 확인 전)' if draft and q.get('초안답', squeeze(q['답'])[0] == '추천대로') else '이렇게 정함'), said

    mine = [q for q in record['정할것'] if about(q) and concerns(q) and (q.get('답') or squeeze(q.get('부서') or '')[0] not in ('', *EVERYONE))]          # 답이 빈 선생님의 물음은 부서에 보내지 않는다
    ask = [q for q in mine if not q.get('답')]
    # 다른 부서 계획에 우리 부서 이름을 새로 적었으면 우리 부서도 알아야 한다. 앞쪽 표의 부서 칸은 뺀다.
    def rest(s):        # 부서 이름을 뺀 글. 부서 이름만 바로잡은 고침은 답할 것이 없다
        return re.sub('|'.join(sorted((re.escape(squeeze(n)[0]) for n in {*home.values(), dept} if n), key=len, reverse=True)), '', squeeze(s)[0])

    def told(s):        # '영양/보건'처럼 합친 부서는 한쪽 이름만 적히기도 한다. '보건교육'은 부서 이름이 아니다
        return dept in s or '/' in dept and any(re.search(rf'(?<![가-힣]){re.escape(w)}(?:\s?(?:부장?|부서|실|교사|선생님|담당)(?:께(?![가-힣])|{CLOSED.pattern})|(?! )(?:{CLOSED.pattern}))', s) for w in dept.split('/') if len(w) > 1)

    other = [r for r in record['고침'] if r not in mine_ and r.get('부서') != '공통' and told(str(r.get('바꿀', ''))) and not told(str(r.get('지금', '')))
             and rest(r['바꿀']) != rest(r.get('지금', '')) and len(rest(r['바꿀'])) > 4]
    # 업무분장에는 다른 팀이나 직무의 일인데 우리 부서 계획에 있는 사업
    others = {x['부서'] for x in record['사업']}
    strays = defaultdict(list)
    for x in record['사업']:
        if x['부서'] == dept and x['번호'] not in {c['번호'] for c in came} and elsewhere(x.get('담당'), dept, others, True):
            strays[re.sub(r'\s*\(.*', '', x['담당'])].append(x)

    def kept_here(x):       # 자리를 두는 까닭. 하지 않은 제안의 이유는 싣지 않는다
        return str(x.get('이유') or '').strip() if x.get('판정') == '그대로' else ' '.join(s.strip() for s in re.findall(r'[^.\n]*자리를 (?:둔다|두고)[^.\n]*\.?', str(x.get('이유') or '')))
    wb = Workbook()
    wb.remove(wb.active)
    hits = defaultdict(list)            # (사업, 어떻게) -> 고침들. '모두 바꾸기'는 바뀐 곳마다 하나씩 센다
    for r in (*done, *memos):
        for key in r['고친사업'] if not r.get('통째로') else ():          # 사업을 통째로 옮긴 것은 고친 것이 아니다
            hits[key, r['작업'] if r['작업'] in ('메모', '새 사업') else '제목' if r.get('_제목만') else '고침'].append(r)
        if r.get('보낸사업') and r['보낸사업'] not in r['고친사업'] and r['보낸부서'] == home.get(r['보낸사업']):
            hits[r['보낸사업'], '보냄'].append(r)

    def fate(x):        # (이 사업이 어떻게 되었나, 까닭). 제외하신 제안의 '이유'를 실으면 하지 않은 일을 한 것처럼 읽히므로 반영한 것의 까닭만 적는다
        if x.get('들여옴'):
            return f"앞장의 글을 {'베껴' if x['판정'] == '베끼기' else '옮겨'} 새로 넣음", x.get('이유', '')
        new, fixed, sent, memo, hung = (hits[x['번호'] or x['이름'], k] for k in ('새 사업', '고침', '보냄', '메모', '제목'))
        moved = not new and (x['번호'] in {c['번호'] for c in came} or x.get('처음부서', dept) != dept)
        what = ['새로 넣음']*bool(new)+['옮겨 옴']*moved+[f'{len(fixed)}곳 고침']*bool(fixed)+['위에 과제 제목을 닮']*bool(hung)+[f'글 {len(sent)}곳 보냄']*bool(sent)+[f'메모 {len(memo)}개']*bool(memo)
        days = [r for r in fixed if re.search('달력|요일|윤년', r.get('왜') or '')]          # 날짜와 다듬은 말의 까닭까지 모두 이어 붙이면 정작 볼 것이 묻힌다. '바뀐 문장' 시트에 모두 있다
        rest = [r for r in fixed if all(r is not q for q in days)]
        why = [*dict.fromkeys(filter(None, [x.get('이유', '')]*bool(new or moved or x.get('판정') == '그대로')+[r.get('왜', '') for r in (*sorted(rest, key=lambda r: r.get('중요') != '꼭'), *sent, *hung, *memo)]))]
        return ', '.join(what) or '그대로', '\n'.join([*why[:5], *[f"그 밖의 까닭 {len(why)-5}개는 '바뀐 문장'과 '확인할 것'에"]*(len(why) > 5), *[f'날짜 {len(days)}곳을 새 달력에 맞춤']*bool(days)])

    def line(r):        # 바뀐 문장 한 줄의 (사업, 작업, 바꾸기 전, 바꾼 뒤)
        here, work, said = r.get('사업', ''), done_word(r) or r['작업'], r.get('지금', '')
        if r['작업'] == '모두 바꾸기' and not re.search('[가-힣A-Za-z]', f"{said}{r.get('바꿀', '')}"):
            work = '수 고침'
        if r['작업'] not in ('옮기기', '베끼기'):
            return [names.get(here, here), work+(f" {r['부서별'][dept]}곳" if dept in r.get('부서별', {}) else ''), *pair(r)]
        out, to, got, now = r.get('보낸부서'), r.get('부서'), names.get(r['고친사업'][0], ''), r.get('옮긴글') or said          # 받은 부서에는 함께 고친 글을 보인다
        if out in (None, to):
            return [got, work, said if out else '', now]
        return ([names.get(r['보낸사업'], here), f"{'앞장' if to == '공통' else to}(으)로 글을 보냄", said, ''] if dept == out else
                [got, f"{'앞장' if out == '공통' else out}에서 글이 옴", '', now])

    if ours := [x for x in record['사업'] if x['부서'] == dept]:
        sheet(wb, '우리 부서 사업', ['번호', '사업', '바뀐 것', '담당', '까닭'],
              [[f"{x['새번호']}(전에는 {x['번호']})" if x.get('새번호') else x['번호'], x.get('새이름') or x['이름'], now[0], x.get('담당', ''), now[1]] for x in ours for now in [fate(x)]] +
              [[x['번호'], x['이름'], (f'{into(x)}에 합침' if into(x) else '합쳐서 뺌') if x.get('판정') == '합치기' else '뺌', '', x.get('이유', '')] for x in parted], (12, 40, 22, 20, 70))
    def spot(r):        # 표의 어느 줄인가. 우리 파일에 없는 글이면 어디에서 바뀌었는지
        far = '' if dept == '공통' or reaches(r, dept) else '앞장이나 부록(우리 파일에는 없음)' if r.get('부서') == '공통' else f"{r.get('부서')} 파일"
        at = str(r.get('_어디') or '')
        return ' · '.join(filter(None, (far, at if far or at.startswith('표') else '')))

    rows, same, far, quote = [], {}, 0, '근거(책을 줄여 쓴 글)' if record.get('_줄여씀') else '근거'
    if cover := record.get('새부서표지', {}).get(dept):
        rows.append([['', '새 부서 표지', '', '', cover, '새로 만든 부서입니다. 표지의 글이 맞는지 보아 주세요.', '', ''], 1])
    for r in done:              # 한 표에서 같은 까닭으로 같은 글을 여러 칸 고쳤으면 한 줄로 묶는다
        key, where = (*line(r), r.get('왜', '')), spot(r)
        if '#' in str(r.get('위치')) and key in same:
            same[key][1] += 1
            continue
        same[key] = row = [[key[0], key[1], where, *key[2:4], r.get('왜', ''), r.get('쪽') or '', r.get('원문', '')], 1]
        rows.append(row)
        far += dept != '공통' and not reaches(r, dept)
    for row, n in rows:
        row[1] += f' {n}곳'*(n > 1)
    sheet(wb, '바뀐 문장', ['사업', '작업', '어디', '바꾸기 전', '바꾼 뒤', '왜 바꿨나', '주요업무 쪽', quote], [row for row, _ in rows], (24, 14, 26, 46, 46, 36, 12, 36))
    sheet(wb, '옮긴 사업', ['구분', '번호', '사업', '보낸 부서', '맡을 부서', '이유'],
          [['옮겨 옴', x['번호'], x['이름'], x['부서'], dept, x.get('이유', '')] for x in came] +
          [['보냄', x['번호'], x['이름'], dept, x['새부서'], x.get('이유', '')] for x in gone] +
          [['합침' if x.get('판정') == '합치기' else '뺌', x['번호'], x['이름'], dept, into(x), x.get('이유', '')] for x in parted], (10, 12, 34, 16, 16, 50))
    every = [q for q in mine if q.get('답') and squeeze(q.get('부서') or '')[0] in EVERYONE]          # 모든 부서가 할 일. 맨 위에 두고 안내문에도 적는다
    sheet(wb, '확인할 것', ['구분', '물음', '추천', '이유', '초안에 넣은 안' if draft else '정한 답', '주요업무 쪽', quote],
          [[*row, *['']*(7-len(row))] for row in [['모든 부서가 할 일'+'(선생님 확인 전)'*(draft and settled(q)[0].startswith('초안')), q['물음'], '', q.get('이유', ''), settled(q)[1]] for q in every] + [['답해 주세요', q['물음'], q.get('추천', ''), q.get('이유', ''), '', q.get('쪽') or '', q.get('원문') or ''] for q in ask] +
          [['한글 파일의 메모' if reaches(r, dept) else f"{'앞장이나 부록' if r.get('부서') == '공통' else str(r.get('부서'))+' 파일'}의 메모", f"{names.get(r.get('사업', ''), '')}: \"{r.get('단글') or r.get('지금', '')}\" {r['바꿀']}".strip(': '), '', r.get('왜', ''), '', r.get('쪽') or '', r.get('원문', '')] for r in memos] +
          [['옮겨 온 사업', f"{names.get(x['번호'] or x['이름'], x['이름'])}: 우리 부서가 맡을 수 있는지 답해 주세요. 맡게 되면 제목의 담당 이름을 고쳐 주세요.{' 사업 번호는 그대로 둡니다.' if '-' in x['번호'] else ''}", '', x.get('이유', ''), '']
           for x in came] +
          [['다른 부서 계획에 우리 부서가 적힘', f"{r.get('부서', '')} {r.get('사업', '')}: {r['바꿀']}", '', r.get('왜', ''), ''] for r in other] +
          [['실제 담당이 다름', f"{', '.join(map(label, some))}: 실제 담당은 {who}{particle(who, '으로')[0] or '(으)로'} 보입니다. 우리 부서 계획에 그대로 두었으니 맞는지 함께 확인해 주세요.", '', '\n'.join(dict.fromkeys(filter(None, map(kept_here, some)))), '']
           for who, some in strays.items()] +
          [[settled(q)[0], q['물음'], q.get('추천', '') if '추천' in str(q['답']) and not agreed(q['답']) else '', q.get('이유', ''), settled(q)[1]] for q in mine if q.get('답') and q not in every]], (20, 60, 36, 44, 36, 12, 40))
    if tips:
        sheet(wb, '참고할 지원', ['사업', '알릴 것', '왜', '주요업무 쪽', quote],
              [[names.get(r.get('사업', ''), ''), r['바꿀'], r.get('왜', ''), r.get('쪽') or '', r.get('원문', '')] for r in tips], (26, 60, 40, 12, 50))
    if dept == '공통' and record.get('_남은곳'):
        sheet(wb, '아직 작년 것인 곳', ['자리', '무엇', '적힌 해', '새 내용(누가, 언제)'], [[*row, ''] for row in record['_남은곳']], (70, 16, 26, 40))
    if dept == '공통' and record.get('채운표'):          # 받은 시수 편제와 학교평가로 채운 앞장의 표. 고침 목록에는 없다
        sheet(wb, '받은 자료로 채운 표', ['표', '자료', '한 일', '남은 것'], [[r.get(k, '') for k in ('표', '자료', '한 일', '남은 것')] for r in record['채운표']], (44, 36, 36, 60))
    veil(wb, hidden)
    wb.save(folder/'바뀐 내용.xlsx')
    return dict(done=len(rows), far=far, hung=sum(bool(r.get('_제목만')) and r['작업'] == '베끼기' for r in done), came=[x['이름'] for x in came], gone=[f"{x['이름']}→{x['새부서']}" for x in gone], parted=[x['이름']+f'→{into(x)}'*bool(into(x)) for x in parted], ask=len(ask)+len(memos)+len(came)+len(other)+len(strays), tips=len(tips),
                brought=[names[x['번호'] or x['이름']] for x in ours if x.get('들여옴')], every=[f"{' '.join(str(q['물음']).split())} → {settled(q)[1]}" for q in every if not str(q['답']).startswith('나중에')],
                new=[names.get(r['사업'], r['사업']) for r in done if r['작업'] == '새 사업' and home.get(r['사업'], dept) == dept]+[names[x['번호'] or x['이름']] for x in ours if x.get('들여옴')])


GUIDE = """{dept} 교육계획 {title}
{draft}
1. '{dept}.hwpx'에서 {color} 글씨가 이번에 바뀐 부분입니다.{brought} 뺀 글과 이유, 주요업무 쪽수{pages}는 '바뀐 내용.xlsx'에 있습니다.{retold}{old}
2. 바뀐 문장 {done}건{far}, 새로 넣은 사업 {new}, 옮겨 온 사업 {came}, 보낸 사업 {gone}{parted}, 확인할 것 {ask}건입니다.{tips}
3. 우리 부서 사정과 다르면 한글 파일에서 바로 고쳐 주세요. 줄이나 표의 행을 늘려도 됩니다.{memo}{every}
4. {check} 쪽 번호와 차례는 마지막에 한꺼번에 맞춥니다.{years}
{deadline}"""


REST = '앞장과 부록'


def outside(book, taken):
    """어느 부서에도 들지 않은 문단의 범위."""
    out = []
    for sec in sorted(book.sections):
        for i in range(len(book.tops(sec))):
            if (sec, i) not in taken:
                if out and out[-1][0] == sec and out[-1][2] == i:
                    out[-1] = (sec, out[-1][1], i+1)
                else:
                    out.append((sec, i, i+1))
    return out


LEFT = re.compile('시수|수업 ?일수|학사 ?일정|월별|일정|행사|현황|결과|설문|만족도|SWOT|강점|약점|예산|세입|세출|업무 ?분장|조직|시간표|배정|배당|편제|편성|발전 ?계획|반영|협의|정책 ?방향|교육 ?방향')          # 해마다 새로 적는 표
RULE = re.compile('학칙|규정|규칙|조례|법률|법적|상징|교가|교표')
HEAD = re.compile(r'\s*(?:([Ⅰ-Ⅻ]|제\s?\d+\s?장)|(\d{1,2})\.(?![\d.])|([가-하])\.|(\d{1,2})\)|([가-하])\)|\((\d{1,2})\)|([①-⑳]))\s*\S')          # 큰 제목부터


def left_over(book, rest):
    """부서에 들지 않은 앞장과 부록에서, 해마다 새로 적는 표와 그림인데 이번에 글을 고치지 않은 것. [[자리, 무엇, 적힌 해]]. 선생님이 계획을 마무리하며 채우실 곳이다."""
    marked, out = {c.get('id') for c in book.head.iter(H+'charPr') if (c.get('textColor') or '').upper() in {v.upper() for v in MARKS.values()}}, {}
    for sec, lo, hi in rest:
        path = {}          # {제목의 단계: 제목}
        for p in book.tops(sec)[lo:hi]:
            said, tables = ' '.join(' '.join(part.text for part in passages(p)).split()), outer_tables(p)          # 칸을 붙여 읽으면 제목 옆의 담당 이름을 알아보지 못해 가리지 못한다
            big, title = [t for t in tables if len(t.findall(P+'tr')) > 2], None
            if not big and 1 < len(said) <= 60 and not re.search(r'[다요]\.?$', said):
                title = m.lastindex if (m := HEAD.match(said)) else 0 if tables or next(p.iter(P+'drawText'), None) is not None else None
                if title is not None:
                    path = {**{k: v for k, v in path.items() if k < title}, title: said[:44]}
            pictures = 0 if big or title is not None else sum(1 for _ in p.iter(P+'pic'))          # 제목 옆의 그림은 꾸밈이다
            where, top = ' > '.join([*path.values()][-2:]), ' '.join(' '.join(cell_text(tc, ' ').split()) for t in big for tc in t.findall(P+'tr')[0].findall(P+'tc'))
            key = re.sub(r'(?<=(?<!\S)[가-힣]) (?=[가-힣](?!\S))', '', where)          # '업 무 분 장'처럼 벌려 적은 제목
            if not (big or pictures) or RULE.search(key) or not LEFT.search(f'{key} {top[:80]}') or any(r.get('charPrIDRef') in marked for r in p.iter(P+'run')):
                continue
            row = out.setdefault(where or top[:40], [0, 0, set()])
            row[0], row[1] = row[0]+len(big), row[1]+pictures
            row[2] |= set(re.findall(r'(?<!\d)20[12]\d(?!\d)', ' '.join(own_text(q) for q in p.iter(P+'p'))))
    return [[where, ', '.join([f'표 {n}개']*bool(n)+[f'그림 {k}개']*bool(k)), ', '.join(sorted(years)[-4:])] for where, (n, k, years) in out.items()]


def taken_out(record, rest):
    """앞장의 글 사이에 있다가 부서 파일로 나간 사업들. 부서 표지가 없는 계획서에서 앞장의 특색사업이나 특수학급 계획을 사업으로 적으면, 그 글이 '앞장과 부록'에서 빠져 제목만 남는다."""
    away, out, some = {(s, i) for s, lo, hi in rest for i in range(lo, hi)}, [], []
    rows = sorted((spans(x['범위'])[0], spans(x['범위'])[-1], n) for n, x in enumerate(record['사업']) if x.get('범위'))
    for k, (_, end, n) in enumerate(rows):
        some.append(record['사업'][n])
        if k+1 < len(rows) and rows[k+1][0][:2] == (end[0], end[2]):          # 다음 사업이 바로 이어진다
            continue
        sec, lo, _ = spans(some[0]['범위'])[0]
        out += some if len(some) < 6 and 2*len(some) < len(rows) and (sec, lo-1) in away and (end[0], end[2]) in away else []
        some = []
    return out


def hints(roots):
    """안내문에 넣을 메모 수와, 섞여 있는 연도."""
    memos = sum(1 for root in roots for f in root.iter(P+'fieldBegin') if f.get('type') == 'MEMO')
    years = Counter(re.findall(r'(?<!\d)20[2-3]\d(?!\d)', ' '.join(own_text(q) for root in roots for q in root.iter(P+'p'))))
    seen = ', '.join(f'{y}년 {n}곳' for y, n in sorted(years.items()))
    return (f'\n   물어볼 것을 적은 메모가 {memos}개 있습니다. 답을 본문에 적고 메모는 지워 주세요.' if memos else '',
            f'\n   이 파일에 적힌 연도는 {seen}입니다. 연도만 바꾼 곳은 칠하지 않았습니다. 작년 것이 남아 있으면 알려 주세요.' if len(years) > 1 else '')


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    for name in ('book', 'out'):
        ap.add_argument(name)
    ap.add_argument('--only', help='이 부서만. 쉼표로 여럿')
    ap.add_argument('--deadline', default='', help='돌려받을 날. 선생님이 정해 준 날짜가 있을 때만 붙인다')
    ap.add_argument('--dates-later', action='store_true', help='연도와 날짜는 나중에 한꺼번에 고치기로 했을 때')
    a = ap.parse_args(argv)
    out = new_path(a.out)
    notes = Path(a.book).with_suffix('.기록.json')
    if not notes.is_file():
        raise Problem(f'{notes.name}이 없습니다. apply.py로 만든 파일을 쓰세요. 고친 것이 없어도 apply.py를 한 번 거치면 됩니다.')
    book, record = Book(a.book), load_json(notes)
    locate(record)
    parts = ranges_by_dept(record)
    now = {str(s): len(book.tops(s)) for s in book.sections}
    taken = {}
    for dept, ranges in parts.items():
        for sec, lo, hi in ranges:
            for i in range(lo, hi):
                if taken.setdefault((sec, i), dept) != dept:
                    raise Problem(f'{sec}/{i} 문단이 {taken[sec, i]}와 {dept} 두 부서에 들어갑니다. 사업표의 범위가 겹치는지 보세요.')
    if record.get('문단수', now) != now:
        raise Problem('apply.py로 만든 뒤에 문서를 고쳐 문단 수가 달라졌습니다. 이대로 나누면 부서의 끝이 잘립니다. '
                      "고친 것을 사업표의 '고침'에 넣어 apply.py를 다시 하거나, 나눈 뒤 부서 파일에서 고치세요.")
    if a.only:
        wanted = {squeeze(re.sub(r'[\\/:*?"<>|]', '·', w))[0] for w in a.only.split(',')}
        parts = {k: v for k, v in parts.items() if squeeze(re.sub(r'[\\/:*?"<>|]', '·', k))[0] in wanted}
        if len(parts) != len(wanted):
            raise Problem(f"--only의 부서 이름을 확인하세요. 있는 부서: {', '.join(ranges_by_dept(record))}")
    out.mkdir(parents=True)
    known = people(book) | set(record.get('가릴이름') or ())
    record['_줄여씀'] = retold([*record['고침'], *record.get('정할것', [])])
    for dept, ranges in parts.items():
        name = re.sub(r'[\\/:*?"<>|]', '·', dept)
        folder = out/name
        folder.mkdir()
        roots = clip(book, ranges)
        save_clip(book, roots, folder/f'{name}.hwpx')
        old = old_marks(roots, book.head)
        memo, years = hints(roots)
        n = report(folder, dept, record, known)
        (folder/'안내.txt').write_text(masked(GUIDE.format(
            check='담당자 이름과 예산은 다시 확인해 주세요. 연도와 날짜는 나중에 한꺼번에 고치니 지금은 두셔도 됩니다.' if a.dates_later else
            '날짜, 담당자 이름, 예산은 다시 확인해 주세요.', dept=name, color=record.get('색', '빨간'), **{k: n[k] for k in ('done', 'ask')}, **{k: f"{len(n[k])}개"+f"({', '.join(n[k])})"*bool(n[k]) for k in ('new', 'came', 'gone')},
            title='초안 안내' if record.get('초안') else '확인 안내',
            draft='\n아직 확인하지 않은 초안입니다. 바꾸자고 제안한 것이 모두 들어 있으니, 맞지 않는 것은 빼거나 고쳐 쓰세요.\n' if record.get('초안') else '',
            brought=f" 앞장에서 옮겨 실은 사업({', '.join(n['brought'])})은 글이 길면 제목만 칠했습니다." if n['brought'] else '',
            pages='' if record['_줄여씀'] else '(PDF 파일의 쪽)', retold=" '근거'는 「2027 서울교육 주요업무」를 줄여 쓴 글이니, 정확한 문장은 적힌 쪽에서 보세요." if record['_줄여씀'] else '',
            parted=(f", 합치거나 뺀 사업 {len(n['parted'])}개({', '.join(n['parted'])})" if n['parted'] else '')+f", 새로 단 과제 제목 {n['hung']}곳"*bool(n['hung']),
            far=f"(이 가운데 {n['far']}건은 앞장이나 다른 부서 파일에서 바뀐 것)" if n['far'] else '',
            every=''.join(f'\n   모든 부서가 할 일: {w}' for w in n['every']), old=f'\n   원래부터 빨갛거나 파란 글씨도 {old}곳 있으니 헷갈리면 엑셀을 보세요.' if old else '', memo=memo,
            tips=f" 본문은 그대로 두었지만 쓸 만한 지원 {n['tips']}건을 '참고할 지원'에 적었습니다." if n['tips'] else '', years='' if a.dates_later else years,
            deadline=f"5. {a.deadline.strip().removesuffix('까지').strip()}까지 교육과정 담당 부서로 돌려주세요.\n" if a.deadline else ''), known), encoding='utf-8-sig')
        print(f"{name}: 바뀐 문장 {n['done']}, 새 사업 {len(n['new'])}, 옮겨 온 사업 {len(n['came'])}, 보낸 사업 {len(n['gone'])}, 확인할 것 {n['ask']}")
    if rest := [] if a.only else outside(book, taken):       # 부서에 들지 않은 곳도 떼어 두면 앞쪽 표를 그림으로 볼 수 있다. 전체 문서는 길어서 그림이 나오지 않는다
        (out/REST).mkdir()
        save_clip(book, clip(book, rest), out/REST/f'{REST}.hwpx')
        # 부서 밖에서 바뀐 것만 싣는다. '모두 바꾸기'는 늘 공통으로 적히므로 바뀐 곳을 본다
        away = [r for r in record['고침'] if r['작업'] != '참고' and reaches(r, '공통')]
        left = left_over(book, rest)
        done = report(out/REST, '공통', {**record, '고침': away, '정할것': [], '_남은곳': left}, known)['done']
        lent = taken_out(record, rest)
        (out/REST/'안내.txt').write_text('부서에 보내지 않는 파일입니다. 앞쪽 표, 특색사업, 부록에서 바뀐 곳을 교육과정 담당 부서가 확인할 때 씁니다.\n'+f"해마다 새로 적는 표와 그림 가운데 이번에 글을 고치지 않은 {len(left)}곳을 '바뀐 내용.xlsx'의 '아직 작년 것인 곳'에 적었습니다. 새 자료가 나오는 대로 채우면 계획이 마무리됩니다.\n"*bool(left)
                                              +f"앞장의 글 사이에 있던 사업 {len(lent)}개({', '.join(masked(x['이름'], known)[:20]+' → '+x['부서'] for x in lent)})의 글은 부서 파일에만 있고 여기에는 앞뒤 글만 남아 있습니다. 모을 때 제자리에 넣어 주세요.\n"*bool(lent), encoding='utf-8-sig')
        print(f'{REST}: 바뀐 문장 {done}. 부서에 보내지 않고 교육과정 담당 부서가 봅니다.')
        if left:
            print(f"아직 작년 것인 표와 그림 {len(left)}곳을 '{REST}/바뀐 내용.xlsx'의 '아직 작년 것인 곳'에 적었습니다. 선생님께 드리는 말에서 채우실 것으로 묶어 알리세요. {', '.join(row[0].split(' > ')[-1][:22] for row in left[:14])}{' …' if len(left) > 14 else ''}")
    if open_ := [str(q.get('순번', n)) for n, q in enumerate(record.get('정할것', []), 1) if not q.get('답') and squeeze(q.get('부서') or '')[0] in ('', *EVERYONE)]:
        print(f"선생님이 정하실 물음 가운데 답이 빈 것 {len(open_)}개({', '.join(open_)})는 부서에 싣지 않았습니다. 답을 받아 적거나, 미루셨으면 '답'에 나중에 정함이라고 적어 다시 만드세요.")
    if a.dates_later and not re.search('학사일정|날짜', ' '.join(str(v) for q in record.get('정할것', []) for v in q.values())):
        print('연도와 날짜를 나중에 고치기로 했는데 정할것에 그 말이 없습니다. 새 학사일정을 받으면 고친다는 것을 선생님께 알리세요.')
    print(f'부서 {len(parts)}곳을 {out}에 나눴습니다. 보내기 전에 hwp.py check로 파일마다 확인하세요.')


if __name__ == '__main__':
    cli(main)
