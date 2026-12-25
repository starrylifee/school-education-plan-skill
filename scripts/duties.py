"""업무분장표를 한 줄씩 사업에 이어 본다. outline.py --overlap이 쓰고, 직접 실행하지 않는다.

부서와 할 일이 함께 적힌 표면 된다. 업무분장표가 없으면 부서별 협의사항 표나 연수 일정 표를 쓴다. 따로 받은 한글이나 엑셀 파일도 된다.
"""
from collections import defaultdict
import re

from hwpx import P, Book, cell_text, cells_of, in_charge, load_workbook, masked, named_people, outer_tables, people, spans, spots, squeeze, starts_word, text

TAIL = '교육|업무|관리|운영|활동|계획|지도|행사|연수|지원|총괄|담당|추진|실시|수립|편성|작성|조직|구성|제작|선정|선출|개정|배정|안내|발급|정정|보고|협의|조사|사업|주간|방안|방법|및|등'
PLAIN = re.compile(f'({TAIL}|부장|교사|학교|학생|학부모|교직원|학년|학급|각종|기타|전체|부서|협조|공문|기안|처리|현황|자료|결과|대상|관련|일정|제반|연간|월별|이하|이상|방학)+')
MARK = re.compile(r'[◾◼▪▫•‣●○◦□■◆◇※☞]\s*|(?:(?<=\s)|^)(?:[·-]\s*(?=\D)|\d{1,2}[.)]\s*|[①-⑳]\s*)')          # '교육과정·평가'의 가운뎃점은 글머리가 아니다
WHO = re.compile(r'[^()]{0,8}(교사|부장|실장|교감|교장|실무사|코치|강사|지도사|전담사|담임|사서|주무관|보안관)(?![가-힣])[\s()가-힣,]{0,14}')
UNIT = re.compile('.{1,10}(부|실|팀|센터|늘봄|돌봄|사서|실무사|지원사|지도사)|늘봄|돌봄|사서|코디|튜터|행정실')          # 계획서에 표지가 없어도 부서나 직무로 보는 칸
HOME = re.compile('(?<!학년)(부|실|팀|센터)$|늘봄|돌봄')          # 그 가운데 사업을 통째로 맡을 만한 곳
ROLE = re.compile(r'부장|실장|지원\d|상담|보건|사서|영양|늘봄|돌봄|전담')
ASIDE = re.compile('비고|참고|협조|예산|시기|일정|기간|대상|장소|강사|인원|일시|날짜|^월$|^때$')          # 일을 풀어 적은 칸이 아니라 덧붙인 말을 적는 열의 머리글
HELPER = re.compile('실무사|지원사|튜터|코디|도우미|행정실')          # 부서가 아니라 사무와 수업을 돕는 사람들
DETAIL = re.compile('업무|역할|기능|직무|추진|할일|하는일|세부|사업|과제|활동|행사')          # '업무명 | 세부 업무'처럼 이름 옆에 그 아래의 일을 늘어놓은 열의 머리글
ABOUT = re.compile('근거|법령|규정|지침|공문|목적|취지|항목|구성|위원$|정수|시간|시수|횟수|이수|방법|방식|효과')          # 일이 아니라 그 이름을 풀어 적은 열의 머리글


class Sheets:
    """따로 받은 업무분장표 엑셀. 시트마다 표 하나로 본다."""
    def __init__(self, path):
        self.grids, self.known = [], None
        for ws in load_workbook(path, data_only=True):
            tall = {(m.min_row, m.min_col): m.max_row-m.min_row+1 for m in ws.merged_cells.ranges}
            top = next((n for n, row in enumerate(ws.iter_rows(values_only=True), 1) if sum(v is not None for v in row) > 1), 1)          # 맨 위의 제목 줄은 뺀다
            self.grids.append([(c.row-top, c.column-1, tall.get((c.row, c.column), 1), str(c.value).strip()) for row in ws.iter_rows(min_row=top) for c in row if c.value is not None])


WORK = '운영|관리|교육|지도|업무|연수|계획|조직|지원|점검|안내|추진|행사|평가|대회|활동|상담|훈련|구성|편성|실시|협의|작성|배부|담당|위원회|봉사'


def grids(book, where):
    """표마다 [(행, 열, 걸친 줄 수, 글)]"""
    if isinstance(book, Sheets):
        yield from book.grids
        return
    for sec, lo, hi in spans(where):
        for tbl in (t for p in book.tops(sec)[lo:hi] for t in outer_tables(p)):
            yield [(r, c, int(tc.find(P+'cellSpan').get('rowSpan')), cell_text(tc, '\n')) for (r, c), tc in sorted(cells_of(tbl).items())]


def items(cell):
    """칸 하나에 적힌 일들. 글머리, 번호, 줄, 쉼표로 나눈다. 줄이 바뀐 이름 하나('디벗/관리')는 나누지 않는다."""
    rows_ = [s for s in cell.split('\n') if s.strip()]
    parts = MARK.split(cell) if MARK.search(cell) else rows_ if len(rows_) > 2 or len(cell) > 40 or all(map(cores, rows_)) else [cell]
    def split(part):
        some = re.split(r',(?![^(]*\))', part)          # 괄호 안의 쉼표는 두고 나눈다
        return some if len(some) > 2 or len(part) > 40 or len(some) == 2 and all(len(re.findall('[가-힣]', s)) > 3 and re.search(f'(?:{WORK})$', s.strip()) for s in some) else [part]          # '교원 연수 운영, 독서 행사 운영'은 두 가지 일이고 '통합, 특수교육'은 하나다

    return [' '.join(s.split()) for part in parts for s in split(part)]


def cores(item):
    """그 일을 알아볼 낱말. '영양교육'은 '영양', '녹색학부모회 조직 및 운영'은 '녹색학부모회'다."""
    out = []
    for w in re.findall(r'[가-힣]{2,}|[A-Za-z]{2,}', re.sub(r'[(（].*?[)）]', ' ', item)):
        w = re.sub('(?<=[가-힣]{2})으로$', '', w)
        w = re.sub('(?<=[가-힣]{3})(은|는|을|를|의|에|에서|에게|와|과|으로|로|도|하고|하는|한다|된다)$', '', w)
        while (short := re.sub(f'({TAIL})$', '', w)) != w and len(short) >= 2:
            w = short
        if len(w) >= 2 and not PLAIN.fullmatch(w):
            out.append(w)
    return list(dict.fromkeys(out))


# 성씨로 시작하는 세 글자지만 이름이 아닌 말. '회'로 끝나는 이름은 있으므로 모임과 행사의 이름만 하나씩 적는다
THING = re.compile('(?:전람|공제|공청|강연|박람|송별|송년|신년|이사|장학|봉사|정기|임시|전체|연합|기념|유족|여성|사은|사친|원우|한인|문학|경연|경로|국제|지역|추모|진학|조합|조찬|오찬|만찬|반상)회|'
                   '[가-힣]{2}[함됨]|[가-힣][치누으키르추꾸]기|채우기|지우기|배우기')


def persons(s):
    """이름만 늘어놓은 글이면 그 이름들. 업무분장표에는 '과학 전람회', '인력을 마련함'처럼도 적혀 있다."""
    names = named_people(s)
    real = [n for n in names if not THING.fullmatch(n)]
    return [n for n in real if len(real) == len(names) or not re.search('(?<![가노])을$|를$', n)]          # '마련함' 앞의 '인력을'은 이름이 아니다. '정노을'은 이름이다


def someone(s, only=False):
    """담당자를 적은 칸인가. '정 김하늘, 부 이바다', '전문상담교사 정겨울'. only면 사람 말고 다른 말은 없는 칸인가."""
    names = [bool(persons(w)) for w in re.split(r'[\s,/·:()（）]+', s) if w and not (only and (WHO.fullmatch(w) or w in ('정', '부', '담당', '주무')))]
    return bool(WHO.fullmatch(s.strip()) or (all(names) and any(names) if only else any(names)))


def listing(name, head, said):
    """이름을 적은 열(name은 그 머리글)의 옆 열에 그 아래의 일을 늘어놓았나. '업무명 | 세부 업무'는 그렇고, '연수 이름 | 연수 내용'의 내용과 '근거 법령'은 그 이름의 풀이다."""
    if ABOUT.search(head) or re.search('(?:연수|교육|강좌|프로그램)(?:이름|명|명칭|제목)$', name):
        return False
    return bool(DETAIL.search(head)) and '내용' not in head or 2*sum(len(items(s)) > 1 or bool(re.search(r'\S\s*[,\n]\s*\S', s)) and not re.search('다[.]?$', s.strip()) for s in said) >= len(said)


def lines(book, where, known):
    """표의 줄마다 (그 일을 맡은 부서, 표에 적힌 이름, 일). 한 표를 두 단으로 나눠 부서가 가운데에도 적힌 업무분장표가 많다.
    연수 일정표처럼 부서를 일의 오른쪽에 적은 표면 오른쪽에서 찾는다."""
    def plain(s):       # '방과후·돌봄 운영부'와 '방과후돌봄운영부'는 같은 부서다
        return re.sub(r'\W', '', s)

    parts = {plain(w): d for d in known for w in re.split('[/,]', d) if len(plain(w)) > 1}          # '영양/보건'의 일은 '보건' 칸에 적혀 있다

    def dept(s):
        key = plain(s)
        return parts.get(plain(re.sub(r'[(（⁀].*', '', s, flags=re.S))) or next((d for d in known if len(key) < len(d)+14 and plain(d) in key), '')

    def unit(s):
        return dept(s) or UNIT.fullmatch(squeeze(s)[0])

    for cells in grids(book, where):
        heads, columns = {c: squeeze(s)[0] for r, c, _, s in cells if r == 0}, defaultdict(list)
        for r, c, _, s in cells:
            if r and s.strip():
                columns[c].append(s)
        homes = {c for c, said in columns.items() if 2*sum(map(bool, map(unit, said))) >= len(said)}
        own = {c for c in homes if not re.search('협조|협력|관련|연계|지원 ?부서', heads.get(c, ''))}
        homes = own or (set() if any(re.search('담당|성명|책임', h) for c, h in heads.items() if c not in homes) else homes)          # 담당자를 따로 적지 않은 '협의 내용 | 관련 부서'는 그 부서의 일이다.
        # 부서를 적은 열. 협조 부서가 맡은 일은 아니다
        homes |= {c for c, said in columns.items() if heads.get(c) and heads[c] in {heads.get(k) for k in homes} and all(len(s) <= 14 for s in said)}          # 머리글이 같으면 두 단으로 나눈 표의 부서 열이다
        works = {c: sum(len(w) for s in said for w in cores(s)) for c, said in columns.items() if c not in homes and not ASIDE.search(heads.get(c, ''))}
        most = max(works, key=works.get, default=0)          # 일을 적은 열. 두 단이면 머리글이 같은 열이 또 있다
        behind = bool(homes) and min(c for c in works or [0] if c == most or heads.get(c) and heads.get(c) == heads.get(most)) < min(homes)          # 부서가 일의 오른쪽에 있다
        named = next((c for c in works if behind and re.search('(?:이름|명|명칭|제목)$', heads.get(c, '')) and not re.search('담당|성명|부서|강사|교사', heads[c])), None)          # '연수 이름 | 연수 내용 | 담당 부서'면 이름이 일이고 내용은 그 풀이다
        below = {c for c in works if named is not None and c > named and listing(heads[named], heads.get(c, ''), columns[c])}          # '업무명 | 세부 업무 | 담당 부서'의 세부 업무. 이름은 그 일들의 묶음이다
        if isinstance(book, Sheets):          # 엑셀에서는 부서를 첫 줄에만 적고 합치지 않은 채 비워 두기도 한다
            filled = {(rr+k, cc): s for rr, cc, n, s in cells for k in range(n)}
            for c in homes:
                above = ''
                for r in range(1, max(rr for rr, *_ in cells)+1):
                    if (r, c) in filled:
                        above = filled[r, c]
                    elif above and any((r, k) in filled for k in columns):
                        cells.append((r, c, 1, above))
        for r, c, _, s in cells:
            if c in homes and r or behind and ASIDE.search(heads.get(c, '')) or named is not None and (r == 0 or c != named and c not in below and heads.get(c) != heads[named]):
                continue
            left = sorted(((cc, words) for rr, cc, n, words in cells if cc < c and rr <= r < rr+n), reverse=True)
            after = [(cc, words) for cc, words in sorted((cc, words) for rr, cc, n, words in cells if cc > c and rr <= r < rr+n)]
            if behind:
                left = after
            after = after[:next((n for n, (cc, _) in enumerate(after) if cc in homes), None)]           # 옆 단의 부서 앞까지
            right = '' if c in below else next((words for cc, words in after if cc in below and words.strip() and re.search('업무|위원회|분야|영역|부문', heads[named])), '') if named is not None else next((words for cc, words in after if words.strip() and not ASIDE.search(heads.get(cc, '')) and heads.get(cc) != heads.get(c, '?') and not unit(words) and not someone(words, True) and not ROLE.fullmatch(squeeze(words)[0])), '')          # 담당자 칸은 건너뛰고 본다
            if not left or dept(s) or someone(s, True) and not re.search(f'({TAIL}|채용|배치|수업)$', s) or r == 0 and re.search('업무|협의|내용|주제|담당|성명|이름|부서|비고|번호|연번|^순$', s) and len(s) < 20 or len(s) < 15 and len(right) > len(s):          # 일의 이름표('학교 급식 | 영양 | 학교급식 운영, …')
                continue
            who, home = '부서 모름' if named_people(left[-1][1]) or not re.search('[가-힣]', left[-1][1]) else re.sub(r'\W', '', left[-1][1])[:12] or '부서 모름', ''
            for cc, words in left:           # 가까운 칸부터. 계획서의 부서거나, 계획서에는 없는 부서나 직무의 칸
                if re.search('[가-힣]', words) and (cc in homes or unit(words)):
                    home = dept(words) or cc in homes and next((d for d in known if plain(words) and (plain(d).startswith(plain(words)) or in_charge(d, words))), '')          # '숲부'를 '숲'으로 줄여 적기도 한다
                    who = home or re.sub(r'\W', '', words)[:12]
                    break
            for item in items(s):
                if (names := persons(item)) and len(names) < len(named_people(item)):          # '전람회 이바다'는 일 뒤에 이름을 붙여 적은 것이다
                    item, names = masked(item, {*names}), []
                if item and not (WHO.fullmatch(item) and not re.search(f'({TAIL}|채용|배치|수업)$', item)) and not names:          # '원어민 교사 배치'는 일이고 '원어민 교사'는 사람이다
                    yield home, who, item


def shared(w, name):
    """사업 이름에 그 낱말이 얼마나 들어 있나. '교육복지일반학교'처럼 긴 말은 앞의 네 글자가 넘게 같으면 그만큼만 센다."""
    def inside(part):
        return any(starts_word(name, a) for a, _ in spots(name, part))

    return len(w) if inside(w) else next((n for n in range(len(w)-1, 3, -1) if inside(w[:n])), 0) if len(w) > 5 else 0


def roster(book):
    """{이름: 부장 명단 같은 표에서 바로 위 칸에 적힌 직책들}"""
    out = defaultdict(set)
    for tbl in (t for sec in book.sections for p in book.tops(sec) for t in outer_tables(p)):
        words = {at: cell_text(tc, ' ').strip() for at, tc in cells_of(tbl).items()}
        if sum(bool(named_people(s)) for s in words.values()) < 8:
            continue
        for (r, c), s in words.items():
            up = squeeze(words.get((r-1, c), ''))[0]
            if any(named_people(w) for w in re.split(r'[\s,/·()（）]+', words.get((r-1, c), '')) if w):          # 위 칸도 사람이면 직책이 아니다
                continue
            if len(up) <= 16 and ROLE.search(up) and not re.search(r'\d학년', up):
                for name in named_people(s):
                    out[name].add(up)
    return out


def in_title(book, x, roles):
    """사업 제목에 적힌 사람의 직책. 이름은 옮기지 않는다."""
    sec, lo, _ = spans(x['범위'])[0]
    names = [n for tc in book.tops(sec)[lo].iter(P+'tc') for n in named_people(cell_text(tc, ' '))]
    return '. 제목의 담당은 '+(', '.join(sorted({r for n in names for r in roles.get(n, ())})) or '부장 명단에 없는 교사') if names and roles else ''


HOLIDAY, SCHOOL = re.compile('삼일절|3·1절|현충일|개천절|한글날'), re.compile('방학|개학|종업|졸업식|입학식|시업|휴업|공휴|절$|어린이날|현충일|한글날|추석|설날|성탄|기독탄신|신정|부처님|노동절|근로자|선거일|토요|수업일|학기|재량|대체|분반|시수|요일별|날짜|일정$|일수$')


def events(book, table):
    """학사일정에는 있는데 부서 계획에 본문이 없는 행사. 달력처럼 날짜 칸이 많고 국경일이 적힌 표를 본다."""
    programs = [x for x in table['사업'] if x.get('범위')]
    inside = {(sec, i) for x in programs for sec, lo, hi in spans(x['범위']) for i in range(lo, hi)}
    tops = {sec: book.tops(sec) for sec in book.sections}
    bodies, found = '\n'.join(squeeze(text(tops[sec][i]))[0] for sec, i in sorted(inside)), {}
    for tbl in (t for sec in book.sections for i, p in enumerate(tops[sec]) if (sec, i) not in inside for t in outer_tables(p)):
        words = [cell_text(tc, '\n') for tc in tbl.iter(P+'tc')]
        if sum(bool(re.fullmatch(r'\s*\d{1,2}\s*(?:\(?[월화수목금토일]\)?)?\s*', s)) for s in words) < 25 or not any(HOLIDAY.search(s) for s in words):
            continue
        for s in (s for words_ in words for s in re.split(r'[\n,/·∙•‣▸]|(?<=\))\s', words_)):
            name = re.sub(' ?(?:시작|종료|종강|기간|신청)$', '', ' '.join(re.sub(r'\([^)]*\)|\d[\d.~\-월일:]*|[^가-힣A-Za-z ]', ' ', s).split()))
            name = re.sub(r'\s(?:기|차|[A-Za-z])$', '', name)          # '방과후교실(1기)'에서 남은 말
            if 4 <= len(re.findall('[가-힣]', name)) <= 14 and not SCHOOL.search(name) and (keys := cores(name)):
                if not any(len(w) > 2 and w in bodies for w in keys) and not all(w in bodies for w in keys):
                    found[squeeze(name)[0]] = name
    return list(found.values())


def compare(book, table, where, chart=None):
    """({부서: 사업을 찾지 못한 일}, {부서: 다른 부서의 사업에 있는 일}, 이은 일의 수). chart는 업무분장표가 계획서와 다른 파일일 때 그 문서다."""
    known = sorted({d['이름'] for d in table.get('부서', [])} | {x['부서'] for x in table['사업']}-{''}, key=lambda d: (-len(d), d))          # 길이가 같으면 이름 차례로 본다. 모음에서 꺼내는 차례는 돌릴 때마다 다르다
    names = [(x, x['이름']) for x in table['사업'] if x.get('범위')]
    bodies = '\n'.join(squeeze(text(p))[0] for x, _ in names for sec, lo, hi in spans(x['범위']) for p in book.tops(sec)[lo:hi])
    none, other, fine, roles = defaultdict(list), defaultdict(list), 0, roster(book)
    for dept, who, item in lines(chart or book, where, known):
        if not (words := cores(item)):
            continue
        whole = sum(map(len, words))
        found = [x for x, name in names if 2*sum(shared(w, name) for w in words) >= whole]         # '방학 스포츠교실'은 '방학생활 교육'이 아니다
        if found and (dept or HOME.search(who)) and all(dept not in (x['부서'], x.get('새부서') or x['부서']) for x in found):
            other[who if dept else f'{who}(계획서에 없는 부서)'].append(f"{item[:24]} → {found[0]['번호']} {found[0]['이름'][:18]}({found[0]['부서']}{in_title(book, found[0], roles)})")
        elif not found and not any(len(w) >= 3 and w in bodies for w in words) and not all(w in bodies for w in words):
            none[who].append(item[:30])
        else:
            fine += 1
    return *({k: list(dict.fromkeys(v)) for k, v in d.items()} for d in (none, other)), fine


def opened(path):
    """따로 받은 업무분장표. (문서, 표가 있는 범위)"""
    if path.lower().endswith('.xlsx'):
        return Sheets(path), ''
    chart = Book(path)
    return chart, ','.join(f'{s}/0-{s}/{len(chart.tops(s))-1}' for s in sorted(chart.sections))


def roll(chart):
    """따로 받은 엑셀에 적힌 사람 이름. 담당자나 성명 열과, 이름만 적힌 칸에서 모은다. '공문서', '소화기'도 성씨로 시작하는 세 글자다."""
    out = set()
    for cells in chart.grids:
        heads = {c: s for r, c, _, s in cells if r == 0}
        for r, c, _, s in cells:
            if r and (re.search(r'담당자|성명|담당 ?교사|^\s*(?:교사|교직원|강사|담당)?\s*이름', heads.get(c, '')) or someone(s, True)):
                out |= {n for w in re.split(r'[\s,/·()（）]+', s) for n in persons(w)}
        for _, _, _, s in cells:          # '김하늘 외 2명', '이바다(3-1)', '교무 박구름', '운동회 준비: 정노을'
            out |= {n for look in (r'([가-힣]{3})\s*외\s*\d+\s*명', r'(?<![가-힣])([가-힣]{3})\s?[(（]\s*\d\s*(?:-|학년)\s*\d+(?!\s*명|\d)', r'(?:교무|연구|과학|체육|정보|윤리|생활|안전|부장|담임|교사|계원|담당|강사|실무사|주무관|교감|실장)\s+([가-힣]{3})\s*$', r'[:：]\s*([가-힣]{3})\s*$')
                    for line in s.split('\n') for w in re.findall(look, line) for n in persons(w)}
        for c in heads:          # 담당자 열 없이 '유실물 관리 김하늘'처럼 일 뒤에 이름을 붙여 적은 열. 한둘뿐이면 '정수기'나 '안내문'일 수 있다
            items = [line for r, k, _, s in cells if r and k == c for line in s.split('\n') if line.strip()]
            tails = [n for line in items if (m := re.search(r'[가-힣)]\s+([가-힣]{3})\s*$', line)) for n in persons(m[1])]
            if len(tails) > 2 and 2*len(tails) >= len(items):
                out |= {*tails}
    return out


def divided(book, where):
    """그 자리의 표가 업무분장표인가. 표나 바로 위 세 문단에 그렇게 적혀 있다."""
    return any(re.search('(?:업무|사무|직무)분[장담]', squeeze(text(p))[0]) for s, lo, hi in spans(where) for p in book.tops(s)[max(0, lo-3):hi])


def rows(book, table, where):
    """살필것에 적을 줄. 부서마다 한 줄로 묶는다. 낱낱이 결정하지 않고, 계획서에 넣을 것만 골라 적으면 된다. where는 표의 주소거나 따로 받은 업무분장표 파일이다."""
    chart, where = opened(where) if re.search(r'\.(?:hwpx?|xlsx)$', where, re.I) else (None, where)
    named = '업무분장표' if chart or divided(book, where) else f'담당을 적은 표[{where}]'          # 업무분장표가 없는 계획서에 있다고 적지 않는다
    none, other, fine = compare(book, table, where, chart)
    hidden = people(book) | (roll(chart) if isinstance(chart, Sheets) else people(chart) if chart else set())

    def hide(s):        # 일 뒤의 괄호에 적힌 이름은 뺀다
        return masked(re.sub(r'\s*[(（]([^()]*)[)）]', lambda m: '' if persons(m[1]) else m[0], s), hidden)

    none, other = ({hide(who): [hide(s) for s in v] for who, v in found.items()} for found in (none, other))
    if not fine and not none and not other:
        print(f'── {named}와 견줌. 그 자리에서 부서와 일이 적힌 표를 찾지 못했습니다. 표가 든 문단의 주소를 적으세요.')
        return []
    print(f"── {named}와 견줌. 사업에 이어진 일 {fine}개, 사업을 찾지 못한 일 {sum(map(len, none.values()))}개, 다른 부서의 사업에 있는 일 {sum(map(len, other.values()))}개")
    helpers = {who: none.pop(who) for who in list(none) if HELPER.search(who)}
    chores = '; '.join(f"{who} - {', '.join(v)}" for who, v in helpers.items())
    return [f"{named}에는 {who}의 일인데 사업을 찾지 못한 것 {len(v)}개: {', '.join(v)}" for who, v in none.items()] + \
           [f"{named}에서 사무와 수업을 돕는 분들의 일인데 사업을 찾지 못한 것 {sum(map(len, helpers.values()))}개. 늘 하는 사무면 한꺼번에 두기로 한다: {chores}"]*bool(helpers) + \
           [f"{named}에는 {who}의 일인데 다른 부서의 사업인 것 {len(v)}개: {', '.join(v)}" for who, v in other.items()]
