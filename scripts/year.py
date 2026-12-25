"""작년 계획서의 연도를 올해 것으로 바꾼다. 하나라도 정하지 않은 연도가 있으면 바꾸지 않는다.

  python year.py scan 계획서.hwpx 연도.json --from 2026      연도를 모두 찾아 제안을 적는다(작년 학년도를 --from에)
  python year.py show 연도.json 정하기                       제안이 '정하기'인 것만 본다(그대로, +1, 날짜 확인도 가능)
  python year.py set 연도.json +1 --no 8-35,83              그 번호들의 '할일'을 한꺼번에 적는다. --at 2/131-2/161(주소 범위)이나 --word '운영 결과'(글에 든 말)로도 고른다
  python year.py accept 연도.json                          빈 '할일'을 제안대로 채운다. '정하기'는 채우지 않는다
  python year.py apply 계획서.hwpx 연도.json 결과.hwpx       '할일'대로 바꾼다

할일에 쓰는 말
  +1         한 해 올린다            그대로     두고 넘어간다
  날짜 확인   한 해 올리고 빨간색으로 표시한다(요일이 붙은 날짜)
  2029       그 연도로 바꾼다(두 자리로 적힌 곳은 두 자리로 바뀐다)
"""
import argparse
import calendar
from collections import Counter, defaultdict
import hashlib
from pathlib import Path
import re

from hwpx import P, Book, Colors, Problem, cell_text, cli, load_json, new_path, passages, rewrite, save_json, text

GAP = r'[^\S\r\n]?'
# more는 연도인지 뚜렷하지 않은 꼴이다. 11.23-2027.2.26., 1.2026학년도, 27.2.13., 26년 3월. 늘 '정하기'로 넘긴다.
YEAR = re.compile(rf"(?<![\d.\-])2{GAP}0{GAP}[1-4]{GAP}\d(?!\d)|(?<=['’‘])[2-4]\d(?=\s?(?:학년|[.~년]))|(?<!\d)[2-4]\d(?=학년도)|"
                  r"(?P<more>(?<=[\d.]-)20[1-4]\d(?=\s?[.년학])|(?<=\.)20[1-4]\d(?=학년도)|(?<=['’‘`´′])[2-4]\d(?!\d)|"
                  r"(?<![\d.,])[2-4]\d(?=\s?년\s?\d{1,2}\s?월|\.\s?\d{1,2}\.\s?\d|\.\s?\d{1,2}\s?월))")
RECORD = re.compile(r'고시|훈령|예규|조례|규칙|규정|지침 제|제\s?\d+호|시행|개정|제정|공포|선정|지정|준공|개교|'
                    r'졸업생|부임|취임|실적|전년도|지난해')
HISTORY = re.compile('표창|수상|연혁')
RESULT = re.compile(r'평가 결과|추진 성과|만족도|설문 결과|주요\s?업무|실행\s?계획|부터 시작|까지 적용')
WEEKDAY = re.compile(r'^\s?[.년]\s?\d{1,2}\s?[.월]\s?\d{1,2}\s?[.일]?\s?\(?[월화수목금토일][)요]')


LAW = re.compile(r'(?:개정|시행|제정|공포|훈령|고시|예규)\s*(?:제\s?[\d-]+\s?호)?[^가-힣\d]{0,6}$')          # '개정 2026. 1. 21.', '[시행 2026. 3. 1.]', '훈령 제12호(2026. 2. 1.)'
SINCE = re.compile(r'\s?[.년]\s?\d{1,2}\s?[.월]\s?\d{1,2}\s?[.일]{0,2}\s?(?:부터)*[\s\])]*(?:개정|시행|제정|공포)')          # '2026. 3. 1. 시행', '2026년 3월 1일부터 시행한다'
RULES = re.compile(r'법률|[가-힣]법[」\s\])]|시행령|시행규칙|조례|훈령|고시|예규|규정|규칙|지침')
KEPT = re.compile(r'예산\s?(?:명세서?|총칙|서)|세입|세출|업무\s?분장|학사\s?(?:일정|력)')          # 제목만 올리면 작년 내용이 새것으로 읽히는 표
AGAIN = re.compile(r'(?:운영|평가|추진|실행)\s?(?:결과|성과|실적)|시사점|반성')          # 사업마다 되풀이해 적은 지난해 결과


def value(raw):
    d = re.sub(r'\D', '', raw)
    return int(d) if len(d) == 4 else 2000+int(d)


def suggest(raw, before, after, old, row='', around=(), often=0, mixed=False):
    """old는 작년 학년도, row는 같은 줄의 글, around는 같은 표에 적힌 연도들, often은 같은 글이 되풀이된 수, mixed는 같은 표에 그 전해의 날짜가 섞여 있는가. 확실하지 않으면 '정하기'로 넘긴다. 틀린 제안보다 한 번 더 묻는 편이 낫다."""
    y = value(raw)
    if re.fullmatch(r'\d(?:\s\d){3}', raw.strip()) and not (before+after).strip():          # 장 표지에 띄어 적은 '2 0 2 6'
        return '+1' if y == old else '정하기'
    if y == old-1 and often >= 5 and AGAIN.search(after):          # 사업마다 있는 '2025 운영 결과 및 시사점'. 내용은 부서가 새로 적어야 하므로 빨갛게 표시한다
        return '날짜 확인'
    if y == old and not WEEKDAY.match(after) and (LAW.search(before[-16:]) and re.match(r'\s?[.년]\s?\d{1,2}\s?[.월]\s?\d', after) or SINCE.match(after) and (RULES.search(before+after) or not re.sub('개정|시행|제정|공포|일부|전부|[^가-힣]', '', before+after))):          # 법과 규정의 날짜. 요일까지 적은 것은 학교 일정이다
        return '그대로'
    if mixed and y in (old, old+1):          # 지난해 3월부터 올해 2월까지의 일을 적은 표는 한꺼번에 정한다. 날짜만 묻고 제목을 올리면 절반만 바뀐다
        return '정하기'
    if y == old and (not re.match(r'\s?[.년]\s?\d', after) and KEPT.search(before[-12:]+after[:24]) or re.match(r'\s?[.년]\s?\d{1,2}\s?[.월]?\s?(?:\d{1,2}\s?[.일]?)?\s*(?:현재|기준)', after)):          # '2026. 3. 1. 현재'의 수도 해만 올리면 작년 것이 올해 것으로 읽힌다
        return '정하기'
    if around and set(around) <= {old, old+1} and y in (old, old+1) and re.match(r'\s?[.년]\s?\d', after) and not HISTORY.search(row) and not RECORD.search(before[-14:]+raw+after[:16]):          # 날짜만 적힌 칸. 표에 더 오래된 해가 없으면 새 학년도의 일정이다
        return '날짜 확인' if WEEKDAY.match(after) else '+1'
    if y == old and WEEKDAY.match(after) and not HISTORY.search(before+after+row):          # 요일까지 적은 올해 날짜는 학교 일정이다. '생활규정 개정 심의'도 그렇다
        return '날짜 확인'
    if y < old-1 or re.search(r'(?<![가-힣])제\s?$', before) and re.match(r'\s?-', after) or re.match(r'\s?-\s?\d+호', after):
        return '그대로'
    if HISTORY.search(before+after+row) or RECORD.search(before[-14:]+raw+after[:16]):
        return '그대로' if y < old else '정하기'
    if not re.search('[가-힣]', before+after):      # 연도만 적힌 칸
        return '정하기'
    if y == old-1 or y > old+1 or RESULT.search(before[-10:]+raw+after[:26]):
        return '정하기'
    return '날짜 확인' if WEEKDAY.match(after) else '+1'


def years(book):
    n = 0
    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            for part in [*passages(p), *(q for h in p.iter(P+'header', P+'footer', P+'footNote', P+'endNote') for q in passages(h, hidden=True))]:          # 쪽마다 찍히는 머리말과 꼬리말, 각주도
                for m in YEAR.finditer(part.text):
                    yield n, f'{sec}/{i}', part, m
                    n += 1


def digest(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()[:16]


def scan(a):
    rows = []
    book = Book(a.files[0])
    said, near_years, past = Counter(), {}, Counter()
    for _, _, part, m in years(book):
        said[re.sub(r'\s', '', part.text)] += 1
        if (tbl := next(part.para.iterancestors(P+'tbl'), None)) is not None:
            near_years.setdefault(tbl, set()).add(value(m.group()))
            past[tbl] += value(m.group()) == a.old-1 and bool(re.match(r'\s?[.년]\s?\d', part.text[m.end():]))
    for n, where, part, m in years(book):
        t, tr = part.text, next(part.para.iterancestors(P+'tr'), None)
        tbl = next(part.para.iterancestors(P+'tbl'), None)
        around, often = near_years.get(tbl, ()), said[re.sub(r'\s', '', t)]
        row = ' | '.join(cell_text(tc, ' ') for tc in tr.findall(P+'tc')) if tr is not None else ''
        near = t[max(0, m.start()-28):m.end()+34].strip()
        rows.append({'번호': n, '위치': where, '연도': m.group(), '글': near if re.search('[가-힣]{2}', near) or not row else f'{near}  ({row[:70]})',
                     '제안': '정하기' if m['more'] and not (around and set(around) <= {a.old, a.old+1}) else suggest(m.group(), t[:m.start()], t[m.end():], a.old, row, around, often, past[tbl] > 1), '할일': ''})
    save_json(new_path(a.files[1]), {'계획서': digest(a.files[0]), '작년': a.old, '연도': rows})
    print(f'연도 {len(rows)}곳.', ' '.join(f'{k} {v}' for k, v in Counter(r['제안'] for r in rows).items()))
    if results := Counter(re.sub(r'\s+', ' ', r['글'])[:40] for r in rows if r['제안'] == '날짜 확인' and AGAIN.search(r['글']) and value(r['연도']) == a.old-1):
        print(f"사업마다 되풀이된 지난해 결과 {sum(results.values())}곳({', '.join(list(results)[:2])}). 제목의 해만 올리고 빨갛게 표시합니다. 내용은 부서가 새로 적어야 하니 모든 부서에 묻는 정할것으로 적으세요.")
    if kept := sum(r['제안'] == '정하기' and value(r['연도']) == a.old and bool(KEPT.search(r['글'])) for r in rows):
        print(f"예산서, 업무분장, 학사일정처럼 내용이 바뀌어야 제목도 바뀌는 곳 {kept}곳은 '정하기'로 남겼습니다. 새 자료로 표를 바꾸기 전에는 '그대로' 둡니다.")
    print("제안을 훑어보고 틀린 것은 '할일'에 직접 적은 뒤 accept로 나머지를 채우세요.")
    found = sorted({m for n, d in book.data.items() if 'masterpage' in n.lower() for m in re.findall(r'20[1-4]\d', re.sub('<[^>]+>', ' ', d.decode('utf-8', 'ignore')))})
    if found:
        print(f"바탕쪽에도 연도가 있습니다({', '.join(found)}). 이 도구는 고치지 않으니 한글에서 바꾸세요.")


def show(a):
    want = a.files[1] if len(a.files) > 1 else '정하기'
    for r in load_json(a.files[0])['연도']:
        if (r['할일'] or r['제안']) == want:
            print(f"{r['번호']}  [{r['위치']}] {r['연도']}  {r['글']}")


def put(a):
    data, do = load_json(a.files[0]), a.files[1]
    if do not in ('+1', '그대로', '날짜 확인') and not re.fullmatch(r'20\d\d', do):
        raise Problem(f"할일 '{do}'을(를) 알 수 없습니다. +1, 그대로, 날짜 확인, 2029 꼴로 적으세요.")
    if not (a.no or a.at or a.word):
        raise Problem('--no 8-35,83이나 --at 2/131-2/161, --word 말로 고를 것을 적으세요.')
    picked = set()
    for part in filter(None, (a.no or '').split(',')):
        lo, _, hi = part.partition('-')
        if not lo.strip().isdigit() or hi and not hi.strip().isdigit():
            raise Problem(f"--no의 번호를 읽을 수 없습니다. {part!r} (예 8-35,83)")
        picked |= {*range(int(lo), int(hi or lo)+1)}
    def spot(s):
        if not (m := re.fullmatch(r'\s*(\d+)/(\d+)(?:#[\d.:,]*)?\s*', s)):
            raise Problem(f"--at의 주소를 읽을 수 없습니다. {s!r} (예 2/131-2/161. 표는 2/135#0처럼 적어도 됩니다)")
        return int(m[1]), int(m[2])
    ranges = [(spot(lo), spot(hi or lo)) for part in filter(None, (a.at or '').split(',')) for lo, _, hi in [part.strip().partition('-')]]
    some = [r for r in data['연도'] if (not a.no or r['번호'] in picked) and (not a.at or any(lo <= spot(r['위치']) <= hi for lo, hi in ranges)) and (not a.word or a.word in r['글'])]
    for r in some:
        r['할일'] = do
    save_json(a.files[0], data)
    print(f"{len(some)}곳에 '{do}'을(를) 적었습니다. 아직 정하지 않은 연도 {sum(not r['할일'] and r['제안'] == '정하기' for r in data['연도'])}곳")


def accept(a):
    data = load_json(a.files[0])
    for r in data['연도']:
        if not r['할일'] and r['제안'] != '정하기':
            r['할일'] = r['제안']
    save_json(a.files[0], data)
    left = [r for r in data['연도'] if not r['할일']]
    print(f'아직 정하지 않은 연도 {len(left)}곳')
    for r in left:
        print(f"{r['번호']}  [{r['위치']}] {r['연도']}  {r['글']}")


def apply(a):
    data, out = load_json(a.files[1]), new_path(a.files[2])
    if data['계획서'] != digest(a.files[0]):
        raise Problem('scan한 파일과 다른 파일입니다. 이 파일로 다시 scan하세요.')
    left = [r['번호'] for r in data['연도'] if not r['할일']]
    if left:
        raise Problem(f'아직 정하지 않은 연도가 {len(left)}곳 있습니다. 번호 {left[:12]}. 문서를 만들지 않았습니다.')
    book, plan, todo = Book(a.files[0]), {r['번호']: r for r in data['연도']}, defaultdict(list)
    red = Colors(book.head)
    for n, _, part, m in years(book):
        r = plan[n]
        do = str(r['할일']).strip()
        if do == '그대로':
            continue
        if do in ('+1', '날짜 확인'):
            new = str(value(m.group())+1)
        elif re.fullmatch(r'20\d\d', do):
            new = do
        else:
            raise Problem(f"{n}번의 할일 '{do}'을(를) 알 수 없습니다. +1, 그대로, 날짜 확인, 2029 꼴로 적으세요.")
        digits = iter(new[-len(re.sub(r'\D', '', m.group())):])
        todo[part].append((m.start(), m.end(), re.sub(r'\d', lambda _: next(digits), m.group()), do == '날짜 확인'))
    def own(para):
        return [q for q in passages(para, hidden=True) if q.para is para]

    turn = {part: next(k for k, q in enumerate(own(part.para)) if q.slots[0] == part.slots[0]) for part in todo}
    for part, items in todo.items():
        for start, stop, new, mark in items:        # 길이가 같으므로 뒤쪽 위치는 밀리지 않는다
            now = own(part.para)[turn[part]]        # rewrite가 글 조각을 새로 만들므로 고칠 때마다 다시 읽는다
            if mark:
                rewrite(now, start, stop, new, red)
                continue
            pos = 0
            for node, attr in now.slots:
                s = getattr(node, attr) or ''
                lo, hi = max(start, pos), min(stop, pos+len(s))
                if lo < hi:
                    setattr(node, attr, s[:lo-pos]+new[lo-start:hi-start]+s[hi-pos:])
                pos += len(s)
    book.save(out)
    print(f"{sum(len(v) for v in todo.values())}곳을 바꿔 {out.name}에 저장했습니다. 다음은 hwp.py check로 확인합니다.")
    if late := sorted({plan[n]['위치'] for n, _, part, _ in years(book) if part.para in {q.para for q in todo} for m in re.finditer(r'(20\d\d)\s?[.년]\s?0?2\s?[.월]\s?28(?!\d)', text(part.para)) if calendar.isleap(int(m[1]))}):
        print(f"윤년이라 2월의 말일이 29일입니다. '2. 28.'로 적힌 {len(late)}곳({', '.join(late[:12])})이 말일을 적은 것인지 보세요. 기간의 끝이면 proof.py가 29일로 고칩니다.")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('job', choices=['scan', 'show', 'set', 'accept', 'apply'])
    ap.add_argument('files', nargs='+')
    ap.add_argument('--from', dest='old', type=int, help='작년 학년도')
    ap.add_argument('--no', help='set에서 고를 번호')
    ap.add_argument('--at', help='set에서 고를 주소 범위')
    ap.add_argument('--word', help='set에서 고를 글에 든 말')
    a = ap.parse_args(argv)
    if a.job == 'scan' and not a.old:
        raise Problem('작년 학년도를 --from 2026처럼 적으세요.')
    if len(a.files) < {'scan': 2, 'show': 1, 'set': 2, 'accept': 1, 'apply': 3}[a.job]:
        raise Problem('쓰는 법은 python year.py --help 로 보세요.')
    {'scan': scan, 'show': show, 'set': put, 'accept': accept, 'apply': apply}[a.job](a)


if __name__ == '__main__':
    cli(main)
