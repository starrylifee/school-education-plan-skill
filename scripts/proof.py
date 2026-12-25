"""사람이 놓치기 쉬운 오류를 계산으로 찾는다. 문서는 고치지 않는다.

  python proof.py 계획서.hwpx --year 2027                                요일이 틀린 날짜, 맞지 않는 산출식과 합계, 시수표와 다른 시간
  python proof.py 계획서.hwpx --year 2027 --off 휴업일.json               방학·공휴일에 잡힌 일정까지
  python proof.py 계획서.hwpx --year 2027 --range 3/141-3/3265            부서 계획만
  python proof.py 계획서.hwpx --year 2027 --off 휴업일.json --add "판정/00 날짜와 예산.json"
                                                                    찾은 것을 판정 파일로 적는다. 살펴 고친 뒤 table.py --merge로 합친다
  python proof.py 계획서.hwpx --year 2027 --off 휴업일.json --add 사업표.json   있는 사업표를 주면 '고침'에 바로 넣는다. 다시 돌리면 갈아 끼운다

작년 달력의 요일이 남은 날짜는 요일을 지켜 가까운 날로 옮긴다. 기념일과 공휴일, 1일부터 말일까지 적은 기간은 날짜를 두고 요일을 고친다.
한쪽만 틀린 기간은 월~금 일정이나 말일처럼 답이 뚜렷할 때만 고치고 나머지는 묻는다.
학사일정이나 음력이 정하는 날, 쉬는 날에 걸리는 날, 맞지 않는 예산과 셈(3×8=32)은 고치지 않고 그 자리에 메모로 묻는다.
연도를 나중에 올리기로 했으면 --no-dates를 붙인다. 날짜는 보지 않고 산출식, 합계, 시수표와 다른 시간만 찾아 --add로 적는다.

--year는 새 학년도다. 연도가 없는 날짜는 3~12월을 그 해, 1~2월을 다음 해로 본다.
휴업일.json  ["2027-05-05", ["2027-07-24", "2027-08-16"]]   하루 또는 [시작, 끝]
"""
import argparse
from collections import Counter, defaultdict
import copy
import datetime as dt
from itertools import accumulate
import math
from pathlib import Path
import re

import apply
from hwpx import (P, Book, Problem, cell_text, cells_of, cli, covers, find_once, load_json, load_table, loosen, nodes_at, outer_tables, own_text,
                  passages, save_json, save_part, shown, skipped, spots, squeeze, stretch, text, tool_part, where_is)
from numbering import restarted, skipped_numbers

WEEK = '월화수목금토일'
NAME = r"(?:[\(（\[]\s?([월화수목금토일])(?:요일)?\s?[\)）\],~]|\s?([월화수목금토일])요일)"
DAY = re.compile(r"(?:(20\d\d|['’‘]?\d\d)\s{0,2}[.년/-]\s{0,2}(?=\d{1,2}\s?[.월/]\s{0,2}\d{1,2})|(?<![\d.]))"
                 r"(\d{1,2})\s?[.월/]\s{0,2}(\d{1,2})\s?[.일]?\s?"+NAME)
MORE = re.compile(r"\s?[.]?\s?(?:[~∼～\-–,·]|부터)\s?(\d{1,2})\s?[.일]?\s?"+NAME)      # 3.23.(월)~27.(금)의 뒤쪽
BARE = re.compile(r"(?:(20\d\d)\s?[.년]\s{0,2}|(?<![\d.]))(\d{1,2})\s?[.월]\s{0,2}(\d{1,2})(?!\d)\s?[.일]?\s{0,2}[~∼～–-]\s{0,2}"
                  r"(?:(20\d\d)\s?[.년]\s{0,2})?(?:(\d{1,2})\s?[.월]\s{0,2})?(\d{1,2})(?!\d)(?:\s?[.일])?"
                  r"(?!\s?(?!20\d\d\s?[.년]|\d{1,2}\s?[.월]\s?\d{1,2}\s?[.일])\d)(?!\s?[\(（]\s?[월화수목금토일]\s?[요\)）])")      # 바로 뒤에 다음 날짜가 이어지기도 한다
TIMES = re.compile(r'기간|주간|시기|일시|일정|기한|접수|신청|방학|휴일|행사|대회|캠프|체험|교실|교육|활동|운영|상담|연수|측정|조사|수업|\d\s?기(?![가-힣])')
SCORES = re.compile(r'점수|평점|만족도|평균|비율|시력|배점|\d\s?점|%|℃|㎝|㎏|cm|kg')
JOIN = re.compile(r'[\s.,)\]]*(?:[~∼～\-–]|부터)\s*')
YEAR = re.compile(r"(20\d\d|['’‘]\d\d|(?<![\d.])\d\d(?=\.\s?\d{1,2}\.\s?\d{1,2}\.?\s?\())\s{0,2}"
                  r"(?:(학년도)|년\s{0,2}(?=(\d{1,2})\s?월)|[./-]\s{0,2}(?=(\d{1,2})(?!\d))|년)")      # 날짜보다 앞에 적은 연도. 2026학년도, 2026년 11월, 2026. 9., 2026년
RED = re.compile('휴업|방학(?!식)|연휴|휴일|공휴|제헌절|어린이날|현충일|개천절|한글날|성탄|기독탄신|광복절|삼일절|3·1|신정(?![가-힣])|부처님|석가탄|추석|한가위|설날')      # 쉬는 날을 적은 말
MOVING = re.compile(r'추석|한가위|설날|설\s?연휴|부처님|석가탄|서해수호|성년의\s?날')      # 해마다 날짜가 바뀌는 날
KNOWN = {(3, 22): '(?<!동)물의날', (4, 5): '식목일', (4, 16): '세월호|국민안전의날', (4, 19): '4[·.]19', (4, 20): '장애인의날', (4, 21): '과학의날', (4, 22): '지구의날',
         (4, 23): '책의날', (5, 8): '어버이날', (5, 15): '스승의날', (5, 18): '5[·.]18', (6, 5): '환경의날', (6, 25): '6[·.]25', (10, 1): '국군의날', (10, 25): '독도의날',
         (11, 3): '학생의날|학생독립', (12, 3): '세계장애인의날'}
PINNED = re.compile('(?<!회)(?<!공개|개방|체험|상담|소통|대화|수업)의날(?!씨|짜|개)|기념일|추념일|계기교육|계기수업')      # 그 밖의 정해진 날. '수업 공개의 날'은 학교가 정한다
ASIDE = re.compile(r'\d+\s?[가-힣]{1,2}(?![가-힣])|학년도|일시|날짜|기간|시기|일정|부터|까지')      # 날짜 옆에 있어도 이름이 아닌 말. 5월, 1차, 3교시
CIVIC = re.compile(r'(?<!모의)(?<!모의\s)(?:지방|대통령|국회의원|교육감|공직|전국\s?동시)\s?선거(?!법)')      # 나라에서 치르는 선거. 해마다 있지 않고 날짜도 그때마다 다르다
POLLS = re.compile(r'선거일(?![정시])|보궐\s?선거|총선|대선(?![가-힣])|사전\s?투표'), re.compile('학생|어린이|전교|학급|임원|회장|반장|자치|대의원|대표|학부모|위원|동아리')      # 어느 선거인지 적지 않은 말과, 학교 안의 선거임을 알려 주는 말
FIXED = re.compile(r'입학식|개학|방학식|종업식|졸업식|시업식|재량휴업|방학\s*[:(]?\s*\d')      # 학사일정이 정하는 날
SOLAR = {(1, 1), (3, 1), (5, 1), (5, 5), (6, 6), (7, 17), (8, 15), (10, 3), (10, 9), (12, 25)}      # 날짜가 늘 같은 공휴일
SHIFTED = {(3, 1), (5, 1), (5, 5), (7, 17), (8, 15), (10, 3), (10, 9), (12, 25)}      # 토·일요일과 겹치면 다음 월요일이 쉬는 날이 되는 공휴일
LUNAR = {dt.date(y, *map(int, w.split('.'))) for y, days in ((2026, '2.16 2.17 2.18 5.24 5.25 9.24 9.25 9.26'), (2027, '2.6 2.7 2.8 2.9 5.13 9.14 9.15 9.16'), (2028, '1.26 1.27 1.28 5.2 10.2 10.3 10.4 10.5')) for w in days.split()}      # 설날, 부처님오신날, 추석과 그 대체공휴일
WON = '천원|천 원|백만원|백만 원|만원|만 원|원|%'
MONEY = re.compile(rf'\s*=?\s*(\d[\d,]*(?:\.\d+)?)\s*({WON})?\s*')
TERM = re.compile(rf'^\s*(?:[^\d=]*?)(\d[\d,.]*)\s*({WON})?')
COST = re.compile(r'(?s)(?!.*[%율률])(?=.*(?:금액|예산|경비|비용|소요액|[천만]\s?원|\(원\)))')         # 금액을 적은 열의 이름. '예산 집행률'은 아니다
UNIT = {'천원': 1000, '천 원': 1000, '만원': 10000, '만 원': 10000, '백만원': 10**6, '백만 원': 10**6, '%': .01}
TOTAL = re.compile(r'(.*?)(?:[총합소누\s]+|^)계')      # 계, 합 계, 강사비 소계. '연계'와 '설계'는 아니다
RUNNING = re.compile('누계|누적|잔액')      # 줄마다 앞의 것까지 셈해 적는 열의 이름. '계'에는 마지막 값을 적는다


def lines(book, where):
    every = [(s, 0, len(book.tops(s))) for s in sorted(book.sections)]
    for sec, lo, hi in stretch(book, where) if where else every:
        for i, p in enumerate(book.tops(sec)[lo:hi], lo):
            yield sec, i, p


def real_day(year, y, m, d):
    """y가 비었으면 year 학년도의 날이다."""
    try:
        return dt.date(y or year+(m < 3), m, d)
    except ValueError:
        return None


def full(y):
    return 2000+int(y[-2:]) if y else None


def year_of(s, at, month, year):
    """연도 없이 적은 날짜가 잇는 앞쪽 연도. 새 학년도 이야기거나 앞에 연도가 없으면 None이다."""
    *_, m = [None, *YEAR.finditer(s, 0, at)]
    if m and (since := m[3] or m[4]):
        return full(m[1])+(month < 3 <= int(since))         # 2026. 12. 28.(월), 1. 4.(월)의 뒤쪽은 이듬해다
    if m and full(m[1]) < year:
        return full(m[1])+(month < 3 and m[2] is not None)


def near(day, name):
    """같은 요일 가운데 가장 가까운 날."""
    want = WEEK.index(name)
    return min((day+dt.timedelta(k) for k in range(-3, 4)), key=lambda x: (x.weekday() != want, abs((x-day).days)))


def mentions(s, year=0, said=''):
    """글에 적힌 날짜를 차례로 돌려준다. 월을 생략한 뒤쪽 날짜는 '월자리'가 None이다. said는 같은 문단에서 s보다 앞에 적힌 글이다."""
    last = None
    for m in DAY.finditer(s):
        y, month, day, given = full(m[1]), int(m[2]), int(m[3]), bool(m[1])
        if not y and last and last['연'] and JOIN.fullmatch(s[last['끝']:m.start()]):       # 기간의 끝. 처음에 적은 해를 잇는다
            y, given = last['연']+(month < last['월']), last['적은해']
        elif not y:
            y = year_of(said+s, len(said)+m.start(), month, year)
        if s[m.end()-1] in '~,' and re.search(r'[~∼～\-–]\s*$', s[:m.start()]):
            continue            # '10.25.~10.29.(월~금)'. 요일이 기간 전체에 붙은 것은 BARE에서 본다
        last = dict(연=y, 적은해=given, 월=month, 일=day, 요일=m[4] or m[5], 월자리=m.span(2), 일자리=m.span(3),
                    요일자리=m.span(4 if m[4] else 5), 처음=m.start(), 끝=m.end())
        yield last
        end = m.end()
        while k := MORE.match(s, end):
            if int(k[1]) < day:             # 달을 넘겼다
                y, month = y and y+(month == 12), month % 12+1
            day, end = int(k[1]), k.end()
            yield dict(연=y, 적은해=given, 월=month, 일=day, 요일=k[2] or k[3], 월자리=None, 일자리=k.span(1),
                       요일자리=k.span(2 if k[2] else 3), 처음=k.start(1), 끝=end)


def named(s):
    """행사 이름이 될 만한 말이 있는가."""
    return re.search('[가-힣A-Za-z]{2}', ASIDE.sub(' ', s))


def beside(line):
    """{날짜 글: 바로 옆에 적힌 말}. 잇달아 적은 날짜는 한 덩이다. 한 덩이뿐이면 줄의 나머지가 모두 그 말이고, 여럿이면 쉼표나 칸, 앞뒤 날짜까지만 본다."""
    bunches, gaps, at = [], [], 0
    for a, b in sorted([(x['처음'], x['끝']) for x in mentions(line)]+[m.span() for m in BARE.finditer(line)]):
        if not bunches or named(line[at:a]):
            bunches.append([])
            gaps.append(re.split('[,/;|↵]', line[at:a]))
        bunches[-1].append(line[a:b])
        at = b
    gaps.append(re.split('[,/;|↵]', line[at:]))
    ahead, out = any(map(named, gaps[0])), {}           # 이름을 날짜 앞에 적은 줄인가
    for k, days in enumerate(bunches):
        before, after = gaps[k], gaps[k+1]
        own = [before[-1]]*(ahead or len(before) > 1)+[after[0]]*(not ahead or len(after) > 1 or k+1 == len(bunches))
        if len(bunches) == 1:
            own = before+after
        elif not any(map(named, own)):                  # 날짜만 적은 칸이면 이름은 옆 칸에 있다
            own = [w for w in (before[::-1] if ahead else after) if named(w)][:1]
        for d in days:
            out[d] = ' '.join([out.get(d, ''), *own])
    return out


def pinned(x):
    """기념일처럼 날짜가 정해진 날인가. 이름은 기념일인데 날짜가 다르면 그 무렵에 따로 잡은 행사다(독도의 날 계기교육 10.23.)."""
    words = squeeze(x['말'])[0]
    known = [day for day, name in KNOWN.items() if re.search(name, words)]
    return (x['월'], x['일']) in known if known else PINNED.search(words)


VOTE = '공직 선거일은 같은 요일로 옮길 수 없다. 새해에 이 선거가 있는지 보고, 없으면 지우고 그날을 등교일로 셀지 정한다'


def civic(words, line):
    """공직 선거일의 이야기인가. 어느 선거인지 적지 않았으면 쉬는 날이라고 적힌 줄에서만 그렇게 본다. 학생회 임원 선거는 학교가 날짜를 정한다."""
    return bool(CIVIC.search(words) or POLLS[0].search(words) and not POLLS[1].search(line) and re.search('휴업|휴무|휴강|공휴|휴일|등교', line))


def known_holiday(day):
    """공휴일과 그 대체공휴일. 음력 명절은 2028년까지만 안다. 그 뒤의 것은 휴업일로 받는다."""
    if (day.month, day.day) in ((5, 1), (7, 17)):
        return day.year > 2025          # 노동절과 제헌절은 2026년부터 공휴일이다
    before = [day-dt.timedelta(k) for k in (1, 2)]
    return day in LUNAR or (day.month, day.day) in SOLAR or day.weekday() == 0 and any((z.month, z.day) in SHIFTED and known_holiday(z) for z in before)


LEAP = '윤년이라 2월의 말일은 29일이다'


def month_end(day, strict=False):
    """말일인가. strict가 아니면 2월 28일은 윤년에도 말일로 적은 것으로 본다."""
    return (day+dt.timedelta(1)).day == 1 or not strict and (day.month, day.day) == (2, 28)


def dated(s, m, line):
    """BARE가 찾은 것이 정말 날짜의 기간인가. '4.6.~4.10.'은 틀림없지만 점을 빠뜨린 '4.6~4.10'은 점수나 크기일 수 있어 둘레의 말을 본다."""
    dotted = [bool(re.match(r'\s?[.일]', s[m.end(k):])) for k in (3, 6)]
    if not (1 <= int(m[2]) <= 12 and 1 <= int(m[5] or m[2]) <= 12 and int(m[3]) and int(m[6])) or not m[5] and int(m[6]) <= int(m[3]) or re.match(r'\s?(?:주(?!간)|교시|학년|반|회|차|명|개|박|일간|시간|분|시(?!작))', s[m.end():]):          # '2월 4~5주'
        return False
    return all(dotted) or bool(TIMES.search(line)) and not SCORES.search(line)


def in_weeks(days):
    """월요일에 시작해 금요일에 끝나는, 몇 주짜리 기간인가."""
    a, b = days
    return bool(a and b) and a.weekday() == 0 and b.weekday() == 4 and 0 < (b-a).days < 60


def is_week(days):
    """월요일부터 금요일까지 한 주인가."""
    a, b = days
    return bool(a and b) and a.weekday() == 0 and (b-a).days == 4


def idle_months(book, year, holiday, where=None):
    """평일이 모두 쉬는 날인 1월과 2월이 적힌 곳. 종업식을 12월에 하면 그달에 하던 지도와 행사를 다른 달로 옮기거나 빼야 한다. (쉬는 달, [(주소, 글)])"""
    idle = [m for m in (1, 2) if all(z.weekday() > 4 or holiday(z) for z in (dt.date(year+1, m, 1)+dt.timedelta(k) for k in range(28)))]
    said = re.compile(rf"(?<![\d.])0?[{''.join(map(str, idle)) or 'x'}]\s*월(?!\s*(?:\d|말일|이상|이내|미만))")
    found = {}
    for sec, i, p in lines(book, where):
        for part in passages(p):
            if said.search(part.text):
                found.setdefault((sec, i, row_text(part.para, part.text)), where_is(sec, i, p, part.para))          # 한 줄에 1월과 2월이 나란하면 한 번만
        for n, tbl in enumerate(outer_tables(p) if idle else ()):          # 달을 수로만 늘어놓은 표. 11, 12 다음의 1과 2가 이듬해의 달이다
            grid = {k: cell_text(tc, ' ').strip() for k, tc in cells_of(tbl).items()}
            for axis in (0, 1):
                for at in {k[axis] for k in grid}:
                    run = sorted((k for k in grid if k[axis] == at), key=lambda k: k[1-axis])
                    months, named_ = [k for k in run if re.fullmatch('0?[1-9]|1[0-2]', grid[k])], any(re.search('월|시기', grid[k]) and len(grid[k]) < 9 for k in run)
                    for j, k in enumerate(months):
                        before = [int(grid[q]) for q in months[:j]]          # 달력의 '11월 12주 1일'이나 시각표의 11시, 12시, 1시는 달이 아니다
                        if int(grid[k]) in idle and before[-3:] in ([10, 11, 12], [11, 12, 1]) and (named_ or [3, 4, 5] == before[:3]):
                            found.setdefault((sec, i, ' | '.join(v for (r, _), v in sorted(grid.items()) if r == k[0])), f'{sec}/{i}#{n}:{k[0]},{k[1]}')
    return idle, [(where_, line) for (_, _, line), where_ in found.items()]


def one_side(a, b, x, year, holiday):
    """a에서 b까지의 기간에서 x가 달력과 다를 때 (판정, 새날). 날짜와 요일 가운데 무엇이 틀렸는지 알 수 있을 때만 고친다."""
    day = real_day(year, x['연'], x['월'], x['일'])
    start, end = (day if q is x else q['새날'] for q in (a, b))
    if (x['월'], x['일']) in SOLAR or day.day == 1 or month_end(day) or start.weekday() == 0 and (end-start).days == 4:
        return '요일 고침', day             # 날짜가 정해진 날, 달의 첫날과 말일, 요일만 고치면 월~금 한 주가 되는 것
    if a['요일'] == '월' and b['요일'] == '금' and (end-start).days < 60:        # 월요일에 시작해 금요일에 끝나는 일정. 그날이 쉬는 날이면 날짜를 일부러 옮기고 요일을 잊은 것이다
        moved = near(day, x['요일'])
        return ('요일 고침', day) if holiday(moved) else ('날짜 고침', moved)
    return '물음', day


def judge(s, line, year, holiday, said=''):
    """문단 하나의 날짜마다 (맞음 / 날짜 고침 / 요일 고침 / 물음)과 까닭을 정한다. 요일 없는 기간은 물을 것만 돌려준다."""
    found, words, days = [], beside(line), list(mentions(s, year, said))
    ranged = [x for a, b in zip(days, days[1:]) if JOIN.fullmatch(s[a['끝']:b['처음']]) for x in (a, b)]
    for x in days:
        if not (1 <= x['월'] <= 12 and 1 <= x['일'] <= 31):
            continue
        day, plain = (real_day(year, y, x['월'], x['일']) for y in (x['연'], None))
        if day and plain and not x['적은해'] and WEEK[day.weekday()] != x['요일'] and (day > plain or WEEK[plain.weekday()] == x['요일']):
            day, x['연'] = plain, None         # '…~2028. 2. 25.(금), 발표회 11. 4.(수)'. 앞에 적은 해를 이으면 새 학년도를 벗어나거나 요일이 어긋난다
        if day is None:
            found.append({**x, '판정': '물음', '까닭': '달력에 없는 날짜'})
            continue
        if not year <= day.year <= year+1:
            continue
        x.update(판정='맞음', 새날=day, 까닭='', 말=words.get(s[x['처음']:x['끝']], line))
        if WEEK[day.weekday()] != x['요일']:
            before, after = (real_day(year, day.year+k, x['월'], x['일']) for k in (-1, 1))
            same = [n for n, z in (('작년', before), ('이듬해', after)) if z and WEEK[z.weekday()] == x['요일']]
            early = real_day(year, year, x['월'], x['일']) if x['월'] < 3 and not x['적은해'] and '작년' not in same else None          # 학부모회 구성이나 새 학년 준비처럼 학년도가 시작하기 전의 2월
            early = early if early and (z := real_day(year-1, year-1, x['월'], x['일'])) and WEEK[z.weekday()] == x['요일'] else None
            x['까닭'] = f"{x['월']}월 {x['일']}일은 {WEEK[day.weekday()]}요일"
            if (x['월'], x['일']) in SOLAR or x not in ranged and pinned(x):
                x['판정'] = '요일 고침'         # 날짜가 정해진 날
            elif early:
                x.update(판정='날짜 고침', 연=year, 새날=near(early, x['요일']), 까닭=f"요일이 학년도가 시작하기 전의 {x['월']}월과 맞던 날짜다. {year}년 달력에 맞춰 같은 요일로 옮긴다")
            elif '작년' in same:
                x.update(판정='날짜 고침', 새날=near(day, x['요일']))
                x['까닭'] += ', 새 학년도 달력에 맞춰 같은 요일로 옮긴다'
            else:
                x['판정'] = '물음'
                x['까닭'] += ', 이듬해 일정이면 그대로 둔다' if same else ', 날짜와 요일 가운데 무엇이 맞는지'
        found.append(x)
    for a, b in zip(found, found[1:]):
        if JOIN.fullmatch(s[a['끝']:b['처음']]) and '새날' in a and '새날' in b:
            start, end = (real_day(year, x['연'], x['월'], x['일']) for x in (a, b))
            wrong, edge = [x for x in (a, b) if x['판정'] != '맞음'], [a]*(start.day == 1)+[b]*month_end(end)
            a['통째'] = b['통째'] = whole = len(edge) == 2         # 달이나 학년도를 통째로 적은 기간
            if len(wrong) == 2 and not whole:       # 둘 다 작년 요일이면 날짜를 옮긴다. '3. 3.(화)~2. 28.(일)'처럼 긴 기간을 맺은 토·일요일 말일은 요일을 보고 잡은 날이 아니다
                wrong = [x for x in edge if x['요일'] in '토일' and (end-start).days > 45]
            for x in wrong:
                verdict, day = one_side(a, b, x, year, holiday)
                x.update(판정=verdict, 새날=day, 까닭=x['까닭'].split(',')[0]+', 날짜와 요일 가운데 무엇이 맞는지'*(verdict == '물음'))
            if a['요일'] == '월' and b['요일'] == '금' and (b['새날']-a['새날']).days == 4 and '날짜 고침' in (a['판정'], b['판정']):          # 월~금 한 주로 옮겼는데 그 주의 처음이나 끝이 쉬는 날이면 등교하는 첫날과 끝날로 적는다
                week = [d for k in range(5) if not holiday(d := a['새날']+dt.timedelta(k))]
                if len(week) < 3:           # 명절이 낀 주다. 이틀만 하고 끝낼 일인지 사람이 정한다
                    for x in (a, b):
                        x.update(판정='물음', 까닭=x['까닭']+f". 같은 요일로 옮기면 {a['새날'].month}. {a['새날'].day}.~{b['새날'].month}. {b['새날'].day}.인데 그 주의 등교일이 {len(week)}일뿐이다")
                    continue
                for x, d in ((a, week[0]), (b, week[-1])) if len(week) > 1 else ():
                    if d != x['새날']:
                        x.update(새날=d, 판정='날짜 고침', 까닭=x['까닭']+f", 그 주의 {x['요일']}요일은 쉬는 날")
            if b['새날'].month == 2 and b['새날'].day == 28 and not month_end(b['새날'], True) and (whole or (b['새날']-a['새날']).days > 45):
                b.update(판정='날짜 고침', 새날=b['새날']+dt.timedelta(1), 까닭=LEAP)
            if a['새날'] > b['새날']:
                for x in (a, b):
                    x.update(판정='물음', 까닭=x['까닭'] or '기간의 처음이 끝보다 늦다')
    for x in found:
        if x['판정'] == '물음':
            continue
        vote = civic(x['말'], line)
        red, away = vote or RED.search(x['말']), len({(z.year, z.month < 3) for z in (x['새날'], real_day(year, x['연'], x['월'], x['일']))}) > 1        # 옮기면 해나 학년도가 바뀐다
        if x['판정'] != '맞음' and vote:
            x.update(판정='물음', 까닭=f"{x['까닭'].split(',')[0]}, {VOTE}")
        elif x['판정'] != '맞음' and (FIXED.search(line) or MOVING.search(x['말']) or red and x['판정'] == '날짜 고침' or away):       # 쉬는 날은 요일로 옮길 수 없다
            x.update(판정='물음', 까닭=x['까닭']+', 학사일정에서 확인')
        elif holiday(x['새날']) and not red and not x.get('통째') and not (x['판정'] == '요일 고침' and x not in ranged and pinned(x)):          # 개교기념일은 쉬는 날이어도 그날이다
            x.update(판정='물음', 까닭=(x['까닭']+', ' if x['까닭'] else '')+f"{x['새날'].month}월 {x['새날'].day}일은 쉬는 날")
    for m in BARE.finditer(s):
        if not dated(s, m, line):
            continue
        a, plain = (real_day(year, y, int(m[2]), int(m[3])) for y in (full(m[1]) or year_of(said+s, len(said)+m.start(), int(m[2]), year), None))
        if a and plain and a > plain and not m[1]:          # 앞에 적은 해를 이으면 새 학년도를 벗어난다
            a = plain
        last = m[2], m[3], m[5] or m[2], m[6]          # '4. 6.~10.'처럼 뒤에 달을 줄여 적기도 한다
        b = a and real_day(year, full(m[4]) or a.year+(int(last[2]) < int(m[2])), int(last[2]), int(m[6]))      # 12. 31.~1. 31.의 끝은 이듬해다
        if not a or not b or not (year <= a.year <= year+1 and year <= b.year <= year+1):
            continue
        # 월요일부터 금요일까지나 일요일부터 토요일까지 한 주는 쉬는 날이 걸려도 보통의 주간이고, 1일부터 말일까지는 달이나 해를 통째로 적은 것이다
        week = not re.match(r'\s?[(（]\s?[월화수목금토일]', s[m.end():]) and (b.weekday(), (b-a).days) in {(5, 6), (6, 6), (5, 5)}
        whole = a.weekday() == 0 and (b-a).days == 4 or week or a.day == 1 and month_end(b)
        why = ('기간의 처음이 끝보다 늦다' if a > b else '' if whole or (b-a).days > 45 or RED.search(words.get(m.group(), line)) else
               '요일이 없는 기간의 처음이나 끝이 쉬는 날' if any(z.weekday() > 4 or holiday(z) for z in (a, b)) else '')
        if not why and b.month == 2 and b.day == 28 and not month_end(b, True) and (whole or (b-a).days > 45):
            found.append(dict(처음=m.start(), 끝=m.end(), 판정='날짜 고침', 까닭=LEAP, 월=2, 일=28, 월자리=m.span(5) if m[5] else None, 일자리=m.span(6), 새날=b+dt.timedelta(1)))
        if not why:
            continue
        ago = 2 if is_week(real_day(year-2, None, int(last[k]), int(last[k+1])) for k in (0, 2)) else 1            # 작년에 고치지 않아 재작년 날짜가 남은 것도 있다
        was = [real_day(year-ago, None, int(last[k]), int(last[k+1])) for k in (0, 2)]            # 그해의 요일
        if civic(words.get(m.group(), line), line):
            why += f'. {VOTE}'
        elif all(was) and why.startswith('요일이 없는') and not (FIXED.search(line) or MOVING.search(words.get(m.group(), line))):
            new = [z+dt.timedelta(364*ago) for z in was]
            if in_weeks(was) and not any(map(holiday, new)) and all(year <= z.year <= year+1 for z in new):          # 월요일에 시작해 금요일에 끝났으면 올해도 그 주로 옮긴다
                found += [dict(처음=m.start(), 끝=m.end(), 판정='날짜 고침', 까닭=f"{'작년' if ago == 1 else '재작년'}에 월요일부터 금요일까지였던 {'한 주' if is_week(was) else '기간이'}라 같은 요일로 옮긴다. 학사일정이 나오면 다시 본다", 월=int(m[k] or m[2]), 일=int(m[k+1]), 월자리=m.span(k) if m[k] else None, 일자리=m.span(k+1), 새날=z) for k, z in zip((2, 5), new, strict=True)]
                continue
            why += f". 작년과 같은 요일로 옮기면 {new[0].month}. {new[0].day}.~{new[1].month}. {new[1].day}."
        found.append(dict(처음=m.start(), 끝=m.end(), 판정='물음', 까닭=why))
    return found


def row_text(para, s):
    """날짜 s가 든 줄의 글. 날짜만 늘어놓은 칸이면 옆 칸에서는 나란한 줄만 잇는다."""
    row = next(para.iterancestors(P+'tr'), None)
    if row is None:
        return shown(para)
    tcs = row.findall(P+'tc')
    cells = [[z for q in tc.iter(P+'p') if not skipped(q) for z in shown(q).split('↵') if z.strip()] for tc in tcs]
    mine = cells[tcs.index(next(para.iterancestors(P+'tc')))]
    k = next((k for k, z in enumerate(mine) if s.strip() in z), 0)
    even = len(mine) > 1 and all(DAY.search(z) or BARE.search(z) for z in mine)
    return ' | '.join(c[k] if even and len(c) == len(mine) else ' ↵ '.join(c) for c in cells)


EVENTS = r'입학식|개학식?|방학식|종업식|졸업식|시업식'


def scheduled(book, year, holiday):
    """학사일정이 정하는 날이 맞는 요일로 적힌 곳. {'졸업식': ['12. 31.(금)']}. '졸업식 예행연습'이나 '입학식 물품 신청'은 그날이 아니다."""
    out = defaultdict(list)
    for sec, i, top in lines(book, None):
        for part in passages(top):
            if FIXED.search(part.text) and DAY.search(part.text):
                days = [x for x in judge(part.text, part.text, year, holiday) if '새날' in x]
                if len(days) == 1 and days[0]['판정'] == '맞음':
                    for w in re.findall(rf'(?:{EVENTS})(?!\s*(?:예행|연습|준비|사전|안내|신청|물품|자료|계획|협의|전|후|다음|이후|이전|당일 전))', part.text):
                        if (day := part.text[days[0]['처음']:days[0]['끝']]) not in out[w]:
                            out[w].append(day)
    return out


TIED = re.compile('임명|수여|시상|첫날|첫 ?등교|마지막 ?날')          # 개학식이나 방학식 날에 함께 하는 일


def beside_event(f, known):
    """요일을 맞춰 옮긴 날이 개학식, 방학식, 졸업식에서 사흘 안쪽이고 그날 함께 하는 일로 보이면 알릴 말. 작년에 그 식과 같은 날이었을 수 있어 사람이 정한다."""
    if not TIED.search(f[1]) or not (m := re.search(r'(\d{1,2})\s?[.월]\s*(\d{1,2})', re.sub(r'(?:19|20)\d\d\s*[.년]\s*', '', f[3]))):
        return ''
    for name, days in known.items():
        for day in days:
            if (d := re.search(r'(\d{1,2})\s?[.월]\s*(\d{1,2})', re.sub(r'(?:19|20)\d\d\s*[.년]\s*', '', day))) and int(d[1]) == int(m[1]) and 0 < abs(int(d[2])-int(m[2])) <= 3:
                return f"그대로 옮기면 {f[3].strip()}인데 {name}이(가) {day}이다. 같은 날에 하는 일인지"
    return ''


def dates(book, year, holiday, where):
    """(자리, 줄 전체, 지금 글, 바꿀 글, 까닭, 물어야 하는가, 문단 전체의 지금과 바꿀 글)을 문단마다 돌려준다."""
    for sec, i, top in lines(book, where):
        for q in top.iter(P+'p'):
            loosen(q)               # 묶음 빈칸에서 글이 끊기면 앞에 적은 연도를 놓친다. 저장하지 않으니 문서는 그대로다
        para, cell, upto = None, None, ''
        for part in passages(top):
            s, tc = part.text, next(part.para.iterancestors(P+'tc'), part.para)
            # 연도는 같은 문단에서 잇는다. 날짜만 줄줄이 적은 칸이면 앞 문단의 것도 잇는다.
            said = upto if part.para is para or tc is cell and not named(DAY.sub('', upto+own_text(part.para))) else ''
            para, cell, upto = part.para, tc, said+s+' '
            if not (DAY.search(s) or BARE.search(s)):
                continue
            line = row_text(part.para, s)
            found = sorted(judge(s, line, year, holiday, said), key=lambda x: x['처음'])          # 요일 없는 기간은 뒤에 붙어 오므로 적힌 차례로 놓는다
            fixes, edits = [x for x in found if '고침' in x['판정']], []
            wide = '02' if re.search(r'(?<![\d.,:])0\d\s?[.월/]|[.월/]\s?0\d(?![\d:])', s) else ''          # '09.04.'처럼 두 자리로 맞춰 적은 날짜면 새 날짜도 그렇게
            lead = None          # 앞에 달을 적은 날짜. 기간의 끝날은 '6. 1.~5.'처럼 달을 줄여 적기도 한다
            for x in found:
                lead, before = x if x.get('월자리') else lead, lead
                if x not in fixes:
                    continue
                if x['판정'] == '요일 고침':
                    edits.append((x['요일자리'], WEEK[x['새날'].weekday()]))
                    continue
                if x['월자리'] and x['새날'].month != x['월']:
                    edits.append((x['월자리'], f"{x['새날'].month:{wide}}"))
                shown = x['월'] if x['월자리'] or not before else before['새날'].month if before in fixes else before['월']          # 고친 뒤에 줄여 적은 날의 달로 읽힐 달
                gone = '' if x['월자리'] or x['새날'].month == shown else f"{x['새날'].month:{wide}}{s[before['월자리'][1]:before['일자리'][0]] if before else '.'}"
                if x['월자리'] is None or (x['새날'].month, x['새날'].day) != (x['월'], x['일']):
                    edits.append((x['일자리'], f"{gone}{x['새날'].day:{wide}}"))
                if x.get('요일') and WEEK[x['새날'].weekday()] != x['요일']:
                    edits.append((x['요일자리'], WEEK[x['새날'].weekday()]))
            if fixes:
                lo, hi = fixes[0]['처음'], fixes[-1]['끝']
                new, at = '', lo
                for (a, b), word in sorted(edits):
                    new, at = new+s[at:a]+word, b
                yield (where_is(sec, i, top, part.para), line, s[lo:hi].rstrip(',~'), (new+s[at:hi]).rstrip(',~'),
                       '. '.join(dict.fromkeys(x['까닭'] for x in fixes)), False, (s.strip(), (s[:lo]+new+s[at:]).strip()))
            asks = []
            for x in found:
                if x['판정'] == '물음' and asks and JOIN.fullmatch(s[asks[-1]['끝']:x['처음']]):         # 기간의 처음과 끝은 한 번에 묻는다
                    asks[-1] = {**asks[-1], '끝': x['끝'], '까닭': '. '.join(dict.fromkeys((asks[-1]['까닭'], x['까닭'])))}
                elif x['판정'] == '물음':
                    asks.append(x)
            for x in asks:
                yield where_is(sec, i, top, part.para), line, s[x['처음']:x['끝']].rstrip(',~'), '', x['까닭'], True, (s.strip(), '')


WEEKLY = re.compile(r'(?<!\d)(1[0-2]|[1-9])\s*월\s*(?:([1-5])|(첫|둘|셋|넷|다섯|마지막))\s*(?:째|번째)?\s*주(?!\s*(?:간|년|[~∼～-]))')


def weeks(book, year, holiday, where):
    """'9월 3주'처럼 주로 적은 일정 가운데 그 주가 통째로 쉬는 것. dates와 같은 꼴로 돌려준다. 방학에 하는 일일 수 있으니 앞뒤 주에 등교일이 있을 때만 본다."""
    def monday(m, k):
        first = dt.date(year+(m < 3), m, 1)
        start = first-dt.timedelta(first.weekday()) if first.weekday() < 5 else first+dt.timedelta(7-first.weekday())
        if k != '마지막':
            return start+dt.timedelta(7*(k-1))
        last = (first+dt.timedelta(31)).replace(day=1)-dt.timedelta(1)
        return last-dt.timedelta(last.weekday())

    def off(start):
        return all(holiday(start+dt.timedelta(k)) for k in range(5))

    for sec, i, top in lines(book, where):
        for part in passages(top):
            for m in WEEKLY.finditer(part.text):
                start = monday(int(m[1]), '마지막' if m[3] == '마지막' else int(m[2]) if m[2] else '첫둘셋넷다섯'.index(m[3])+1 if m[3] != '다섯' else 5)
                if off(start) and not off(start-dt.timedelta(7)) and not off(start+dt.timedelta(7)):
                    end = start+dt.timedelta(4)
                    yield (where_is(sec, i, top, part.para), row_text(part.para, part.text), m[0], '', f'그 주({start.month}. {start.day}.~{end.month}. {end.day}.)에 등교일이 없다', True, (part.text.strip(), ''))


def amount(num, unit):
    num = re.sub(r'^(\d{1,3}),(\d{1,2})$', r'\1.\2', num)      # '5,9천원'은 5.9천원을 잘못 적은 것이다.
    return float(num.replace(',', ''))*UNIT.get(unit or '', 1)


def product(s):
    """'25,000원*20명*2회' 꼴을 곱한다. 셈이 분명하지 않으면 None."""
    parts = re.split(r'\s*[*×xX✕]\s*', s.strip())
    if len(parts) < 2:
        return None
    total = 1.0
    for n, part in enumerate(parts):
        m = TERM.match(part) if n == 0 else re.match(rf'(\d[\d,.]*)\s*({WON})?', part)
        if not m or len(re.findall(r'\d[\d,.]*', part if n else part[m.start(1):])) != 1 or m[1].count('.') > 1:
            return None
        total *= amount(m[1].rstrip('.,'), m[2])
    return round(total, 2)


def cash(v):
    """돈이라고 볼 수 있게 적은 수인가. 천 단위 쉼표나 단위가 있어야 한다."""
    return (m := MONEY.fullmatch(v)) and (m[2] or re.search(r'\d,\d{3}', v))


def paid(grid):
    """금액을 적은 열. 열 이름이 금액이거나 돈으로 적은 수가 있다. 천원 단위 표의 500은 금액이고, 횟수를 적은 열의 3은 아니다."""
    return {c for (r, c), tc in grid.items() if cash(t := cell_text(tc, '\n')) or r < 2 and COST.match(t) and tc.find(P+'cellSpan').get('colSpan') == '1'}


HOURLY = re.compile(r'(.*?\d\s*학급)\s*(?:\([^()]*(?:G|학년)\))?\s*=?\s*\((\d+)\s*시간(?:\s*\+\s*([\d,]+)\s*원?)?\)\s*')      # '35,000원*31시간*5학급(155시간+40,000)'


def sums(book, where):
    """산출식이 든 칸과 같은 행의 금액이 다른 곳."""
    out = []
    for sec, i, p in lines(book, where):
        for n, tbl in enumerate(outer_tables(p)):
            columns = paid(cells_of(tbl))
            for tr in tbl.findall(P+'tr'):
                tcs = tr.findall(P+'tc')
                cells = [re.sub(r'\n\s*=', '=', cell_text(tc, '\n')) for tc in tcs]
                spot = [[int(tc.find(P+'cellAddr').get(z)) for z in ('rowAddr', 'colAddr')] for tc in tcs]
                tall = [tc.find(P+'cellSpan').get('rowSpan') for tc in tcs]
                for k, s in [(k, s) for k, c in enumerate(cells) for s in c.split('\n')]:
                    hourly = HOURLY.fullmatch(s)          # 뒤의 괄호에 모두 몇 시간인지와 보험료처럼 더하는 돈을 적은 식
                    formula = hourly[1] if hourly else s.split('=')[0]
                    want, given, at = product(formula), [] if hourly else [x for x in s.split('=')[1:] if x.strip()][:1], k
                    if hourly and want is not None:
                        want += amount(hourly[3] or '0', '')
                        formula += f' + {hourly[3]}'*bool(hourly[3])
                        times = re.split(r'\s*[*×xX✕]\s*', hourly[1].strip())[1:]         # 단가 뒤의 수들. '2명*10시간*5학급'이면 모두 곱해 100시간이다
                        many = [int(m[1]) for w in times if (m := re.match(r'(\d+)', w))]
                        h, c = re.search(r'(\d+)\s*(?:시간|차시)', hourly[1]), re.search(r'(\d+)\s*학급', hourly[1])
                        if h and c and len(many) == len(times) and int(hourly[2]) not in (int(h[1])*int(c[1]), math.prod(many)):
                            out.append((f'{sec}/{i}#{n}:{spot[k][0]},{spot[k][1]}', ' | '.join(c_.replace('\n', ' / ') for c_ in cells), f'{hourly[2]}시간', f"{' × '.join(times)} = {math.prod(many)}시간인데 {hourly[2]}시간", s))
                    # 한 줄 칸은 오른쪽 금액과, 여러 줄 칸은 '식=금액'이 다 있는 줄만 그 줄 안에서 견준다. 두 줄에 걸친 금액은 다른 식까지 더한 것이다.
                    if not given and '\n' not in cells[k] and tall[k:k+2] == tall[k:k+1]*2:
                        beside = [c for c, (_, col) in zip(cells, spot, strict=True) if col > spot[k][1] and col in columns and MONEY.fullmatch(c) and re.search('[1-9]', c)]
                        given, at = beside if beside[:1] == cells[k+1:k+2] else [], k+1
                    found = [MONEY.fullmatch(x) for x in given]
                    if want is None or not found or None in found or not re.search(r'원|\d,\d{3}|\d{4}', s):
                        continue            # 시수표의 '과학 3×4'나 단가 앞에 적은 '2명*3시간'은 돈이 아니다
                    values = [amount(m[1], m[2]) for m in found]
                    values.append(sum(values))              # 재원별로 나눠 적었으면 더한 것과 견준다
                    if not any(abs(want-v) < max((10**4 if v % 10**4 == 0 and want % 10**4 else 0) if step == 1 and want % 1000 == 0 else want*.005, step) for x in values for v, step in ((x, UNIT.get(found[0][2], 1)), (x*1000, 1000))):      # 천원이나 만원 아래는 버리고 적는다
                        out.append((f'{sec}/{i}#{n}:{spot[at][0]},{spot[at][1]}', ' | '.join(c.replace('\n', ' / ') for c in cells), given[0].strip(),
                                    f'{formula.strip()} = {want:,.0f}인데 {given[0].strip()}', s if at == k else given[0]))
    return out


SIGN = '×✕xX*÷+−–-'
SLIP = re.compile(rf'([\d)]\s*[가-힣]{{0,3}}\s*[~/{SIGN}]\s*)?(?<![\dA-Za-z.,])(\d{{1,3}})\s*([가-힣]{{0,3}})\s*([{SIGN}])\s*(\d{{1,3}})\s*([가-힣]{{0,3}})\s*=\s*'
                  rf'(\d{{1,5}})(?!\d|[.,]\d|\s*[~/{SIGN}]\s*\(?\d)([가-힣%]{{0,3}})')


PRICED = re.compile(rf'(?<![\d,.×✕xX*])(\d[\d,]*\s*(?:{WON})?(?:\s*[가-힣]{{0,3}}\s*[×✕xX*]\s*\d[\d,]*\s*(?:{WON}|[가-힣]{{0,3}}))+)\s*=\s*(\d[\d,]*)\s*(천원|천 원|만원|만 원|원)')          # 문장에 적은 '30,000원 × 5회 = 150,000원'


PLUS = re.compile(r'(?:\S\s*[+＋]|(?:원|\d,\d{3}|[×✕xX*]\s*\d[\d,]*\s*[가-힣]{0,3}|총액|예산|잔액|합계|금액)\s*[)）]?\s*[−–-])\s*(?:[가-힣]+\s*){0,4}$')          # 더하거나 빼는 식의 앞 토막. 줄 앞의 글머리 '-'와 '강사비 - '의 줄표 앞에는 돈이 없다


def slips(book, where):
    """글이나 칸에 적은 작은 수의 식 가운데 답이 틀린 곳. '3×8=32', '29-8=22'. 표에 적은 돈의 식은 sums가 본다."""
    out = []
    for sec, i, top in lines(book, where):
        for part in passages(top):
            for m in PRICED.finditer(part.text) if next(part.para.iterancestors(P+'tc'), None) is None else ():
                if PLUS.search(part.text[:m.start()]):          # '첫 시간 100,000원 + 50,000원 × 2시간 = 200,000원'은 더하는 식의 한 토막이다
                    continue
                want, given = product(m[1]), amount(m[2], m[3])
                if '원' in m[1] and want is not None and abs(want-given) >= max(want*.005, UNIT.get(m[3], 1)):          # 천원 아래는 버리고 적기도 한다
                    out.append((where_is(sec, i, top, part.para), part.text.strip(), m.group().strip(), f'{m[1].strip()} = {want:,.0f}인데 {m[2]}{m[3]}', part.text.strip()))
            for m in SLIP.finditer(part.text):
                x, y, z, sign, units = int(m[2]), int(m[5]), int(m[7]), m[4], {m[3], m[6]}-{''}
                right = x+y if sign == '+' else x/max(y, 1) if sign == '÷' else x*y if sign in '×✕xX*' else x-y
                if m[1] or abs(right-z) < 1 or re.search('[점%여원]', m[3]+m[6]+m[8]):
                    continue            # 더 긴 식의 한 토막, 맞는 식, 점수와 비율
                if max(x, y, z) < 10 or sign in '−–-' and not y < x > z:
                    continue            # '6-2=3명'(6학년 2반)이나 '10-12=3시간'(10시부터)처럼 번호나 기간일 수 있다
                if units and m[8] and m[8] not in units or len(units) > 1 and sign in '+−–-':
                    continue            # 단위가 바뀌는 식. '2시간×3회=360분'
                words = m.group().strip()
                out.append((where_is(sec, i, top, part.para), row_text(part.para, words), words, f'{words.split("=")[0].strip()} = {right:.12g}인데 {z}',
                            part.text.strip()))
    return out


def total_name(v):
    """합계 칸에 붙은 이름. '강사비 소계'면 '강사비', '합 계'면 ''. 합계 칸이 아니면 None이다."""
    m = TOTAL.fullmatch(re.sub(r'\([^)]*\)|\s', ' ', v).strip())
    return m and m[1]


def misfit(rows, ends, r, cols, m):
    """r행에 적힌 합계 m이 cols열의 금액과 맞지 않는 까닭. 열이 여럿이면 줄마다 더해서 본다. 맞게 읽을 길이 하나라도 있으면 '', 셈할 수 없으면 None."""
    titles = [rows[k].get(c, '') for k in (0, 1) if k in rows for c in cols]
    cost = any(map(COST.match, titles))          # 열 이름이 금액이면 쉼표가 없는 작은 수도 돈이다
    column = {(k, c): row[c] for k, row in rows.items() for c in cols if row.get(c) and not re.fullmatch(r'20\d\d', row[c])}
    found = {at: z for at, v in column.items() if (z := MONEY.fullmatch(v))}
    units = {z[2] for z in (m, *found.values())}
    if (len(units) > 2 and None in units or len({k for k, c in found if k < r and k not in ends and (cost or cash(column[k, c]))}) < 2
            or any(at[0] > min(rows) and re.search(r'\d', re.sub(r'20\d\d|\d+\s?(?:학년|학기|월)', '', v)) for at, v in column.items() if at not in found)
            or any(re.search('부가세|포함|제외|절사', v) for v in rows[r].values())):
        return None                 # 단위를 빠뜨린 칸, '500(예정)'이나 '△1,000', 두 금액을 적은 칸이 섞였다. '총계(부가세 포함)'
    unit = max(units-{None}, default='')
    worth = {at: amount(z[1], z[2] or unit) for at, z in found.items()}
    total = [amount(m[1], m[2])] if m[2] else [amount(m[1], unit), amount(m[1], ''), amount(m[1], '')*1000]
    before, after = max((k for k in ends if k < r), default=-1), min((k for k in ends if k > r), default=len(rows)+r)
    name = squeeze(next(filter(None, (total_name(v) for v in rows[r].values())), ''))[0]            # '강사비 소계'의 강사비
    mine = {k for k, row in rows.items() if name and name in squeeze(''.join(row.values()))[0]}-{*ends}
    fits = []
    for every in (False, True):             # 천원 단위 표의 500을 빼고, 넣고
        value = Counter()
        for (k, c), v in worth.items():
            value[k] += v*(every or k in ends or bool(cash(column[k, c])))
        items = [k for k in value if value[k] and k not in ends]
        heads = {k for n, k in enumerate(items) if value[k] in [*accumulate(value[z] for z in items[n+1:])][1:]}      # 바로 아래 세부를 더해 적은 줄
        for some in ([k for k in items if k not in heads], items):
            part, whole, below, rest, subs = (sum(value[k] for k in ks) for ks in (
                [k for k in some if before < k < r], [k for k in some if k < r], [k for k in some if r < k < after], [k for k in some if k > r],
                [k for k in value if k in ends and k < r]))
            same = [k for k in some if k in mine or any(v and not MONEY.fullmatch(v) and rows[k].get(z) == v for z, v in rows[r].items())]      # 재원마다 따로 낸 계
            fits += [part, whole, below, rest, subs, subs+part, sum(value[k] for k in same)]
        fits += [value[k] for k in items if k < r][-1:] if any(map(RUNNING.search, titles)) else []
    if any(abs(t-v) <= (.005*len(found) if unit == '%' else UNIT.get(m[2] or unit, 1)) for t in total for v in fits):       # 반올림해 적은 표는 1쯤 어긋난다
        return ''
    added = part or whole
    if unit == '%' and (total[0] != 1 or added > 1.5 or len(cols) > 1 or name and not mine):
        return None                 # 집행률, 만족도, 복수 응답은 더하는 값이 아니다. 100%를 나눈 비율만 본다. '긍정 응답 합계'는 어느 줄을 더한 것인지 알 수 없다
    scale, word = (100, '비율') if unit == '%' else (1, '금액')
    return f'위 {word}의 합은 {added*scale:,.12g}인데 {total[0]*scale:,.12g}'


def totals(book, where):
    """'계' 행의 금액이 위에 적힌 금액을 더한 것과 다른 곳. 돈이나 비율을 적은 열만 본다."""
    out = []
    for sec, i, p in lines(book, where):
        for n, tbl in enumerate(outer_tables(p)):
            grid, rows = cells_of(tbl), {}
            for (r, c), tc in sorted(grid.items()):
                rows.setdefault(r, {})[c] = cell_text(tc, '\n').strip()
            ends = [r for r, row in rows.items() if any(total_name(v) is not None for v in row.values())]
            money = paid({at: tc for at, tc in grid.items() if at[0] < 2 or at[0] not in ends})         # 합계 줄에만 돈이 있는 열은 산출식 열이다
            money -= {c for k, row in rows.items() for c, v in row.items() if '단가' in v and k < 2 or v.endswith('%')}
            for r in ends:
                for c, v in rows[r].items():
                    if m := MONEY.fullmatch(v):
                        span = range(c, c+int(grid[r, c].find(P+'cellSpan').get('colSpan')))
                        cols = [k for k in span if k in money] or [*span]
                        # 여러 열에 걸쳐 적었으면 한 열만 더했거나 재원마다 나눈 열을 모두 더한 것이다. 항목과 금액을 나란히 두 번 늘어놓은 표면 '계'가 빈 열까지 더한다
                        ways = [*([k] for k in cols), {*cols, *(k for k in money if not rows[r].get(k))}, cols]
                        why = [misfit(rows, ends, r, z, m) for z in ways]
                        if '' not in why and why[-1]:
                            out.append((f'{sec}/{i}#{n}:{r},{c}', ' | '.join(x.replace('\n', ' / ') for x in rows[r].values() if x), v, why[-1], v))
    return out


TOPIC = re.compile(r'통일|독도|세계시민|사회정서|정보통신윤리|사이버폭력|아동학대|가정폭력|실종|유괴|한자|진로\s?(?:교육|활동)|성폭력|(?<!인)성교육|양성평등|학교폭력|생명존중|자살|'
                   r'흡연|음주|약물|마약|도박|교통안전|재난안전|생활안전|직업안전|응급처치|심폐소생|장애이해|장애인식|다문화|(?<!장애)인권\s?교육|생태전환|'
                   r'환경\s?교육|독서\s?(?:교육|인문)|(?<!안전·)보건\s?교육|민주시민|헌법|경제\s?교육|금융|저출생|저출산|노동|과의존|미세먼지|수영|스포츠클럽|'
                   r'(?:정보|SW|AI|소프트웨어|인공지능)\s?(?:\([^()]{2,14}\)\s?)?(?:[·,/]\s?(?:SW|AI|소프트웨어|인공지능)\s?)*교육')
STAFF = re.compile('교직원|교원|연수|강사|운영비|종사자|신고의무자|원\\s*[*×]')       # 학생 교육 시간이 아닌 줄
HOURS = re.compile(r'(\d+)\s*(?:시간|차시)')
LENGTH = re.compile(r'(?<![\d./])\d+(?!\d|\s?(?:회|개|월|일|주|학년|학기|교시|분|급|명|%|[./]\s?\d))')          # 시수표의 줄에서 시간으로 볼 수. '학기당 2회 이상'의 2를 시간으로 보면 본문의 '연 2차시'가 맞는 것이 된다


def topics(s):
    """글에 나오는 범교과 주제. 띄어쓰기와 부르는 말이 달라도 같은 주제로 본다."""
    same = {'장애이해': '장애인식', '저출산': '저출생'}
    words = {re.sub(r'\s', '', w) for w in TOPIC.findall(s)}
    if '정보통신윤리' in words:          # '정보 교육 | 정보통신윤리 활용 교육'의 앞말은 묶음 이름이다
        words.discard('정보교육')
    return {'정보(SW·AI)교육' if re.match('정보교육|정보[(]|SW|AI|소프트웨어|인공지능', w) else same.get(w, w) for w in words}


def at_least(s):
    """지켜야 할 한 해 시간으로 적은 수. '연 4시간 이상', '5시간 이상'은 넣고 '학기당 2시간 이상', '1회 2시간 이상'은 뺀다."""
    return {m[2] for m in re.finditer(r'((?:학기|분기|반기|개월|월|주|일|회|학년(?=\s?[별마당]))\s?(?:당|별|마다|에)?\s*)?(\d+)\s*(?:시간|차시)\s*이상', s) if not m[1]}


def timetable(book, was=None):
    """범교과 시수표의 줄. ({주제: [(줄, 적힌 수들)]}, 시수표가 있는 문단들, {주제: '○시간 이상'으로 적힌 기준 시간들}). was는 {행: 고치기 전 주소}"""
    rows, tables, want = {}, set(), defaultdict(set)
    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            for n, tbl in enumerate(outer_tables(p)):
                found = []
                for r, tr in enumerate(tbl.findall(P+'tr')):
                    cells = [cell_text(tc, ' ') for tc in tr.findall(P+'tc')]
                    label, line = ' '.join(c for c in cells if not re.fullmatch(r'[\d\s.,]*', c))[:60], ' | '.join(cells)
                    grades = [k for k, c in enumerate(cells) if k and re.fullmatch(r'[\d\s.,()]+', c)]       # 학년·학기마다 숫자만 적힌 칸이 있어야 시수표의 줄이다. 맨 앞의 수는 줄 번호다
                    if grades and HOURS.search(line) and (words := topics(label)):
                        ahead = ' '.join(cells[:grades[0]])          # 비고에 적힌 시간은 다른 주제의 것이기도 하다
                        found += [(w, f"[{was.get(tr, '새 줄') if was else f'{sec}/{i}#{n}:{r}'}] {line[:90]}", set(LENGTH.findall(line)), at_least(ahead), len(grades) >= 4) for w in words]
                if len({w for w, *_, full in found if full}) >= 5:            # 주제가 다섯 넘게 늘어선 표가 시수표다
                    tables.add((sec, i))
                    for w, line, nums, least, _ in found:          # 정보교육처럼 두 학년만 하는 주제의 줄도 넣는다
                        rows.setdefault(w, []).append((line, nums))
                        want[w] |= least
    return rows, tables, want


def standard(rows, want, w):
    """주제 w의 시수표 줄 가운데 기준 시간이 적힌 줄, 없으면 첫 줄"""
    return min(rows[w], key=lambda row: not at_least(row[0]) & want.get(w, set()))[0]


def hours(book):
    """범교과 시수표에 적힌 시간과 본문에 적힌 시간이 다른 주제. 시수표의 '연 4시간 이상'과 본문의 '연 8시간 이상'처럼 지켜야 할 시간이 다르게 적힌 것도 본다. (주제, 시수표 줄, 본문 줄들)"""
    (rows, tables, want), said = timetable(book), {}
    for sec in sorted(book.sections):
        for i, p in enumerate(book.tops(sec)):
            if (sec, i) in tables:
                continue
            units = [(f'{sec}/{i}', s) for s in re.split(r'(?<=[.다])\s+(?![(（])|\s+[-–·•※*]\s+', own_text(p))]
            for n, tbl in enumerate(outer_tables(p)):
                for r, tr in enumerate(tbl.findall(P+'tr')):
                    cells = [cell_text(tc, '\n') for tc in tr.findall(P+'tc')]
                    label = next((c for c in cells if c and len(c) <= 20), '')        # 주제는 앞 칸에, 시간은 뒤 칸에 있기도 하다
                    units += [(f'{sec}/{i}#{n}:{r}', s if TOPIC.search(s) else f'{label} {s}') for c in cells for s in c.split('\n') if HOURS.search(s)]
            for at, s in units:
                nums = set(HOURS.findall(s))
                least, about = at_least(s), topics(s) & set(rows)
                if not nums or STAFF.search(s) or len(least) == 1 and any(least & (want[w] or set().union(*(have for _, have in rows[w]))) for w in about):
                    continue            # '사회정서교육 중심의 생명존중교육 6차시 이상'은 둘 가운데 하나와 맞으면 된다
                for w in about:
                    if not any(nums & have for _, have in rows[w]) or least and want[w] and not least & want[w]:
                        said.setdefault(w, []).append(f'[{at}] {s.strip()[:90]}')
    return [(w, standard(rows, want, w), list(dict.fromkeys(said[w]))) for w in rows if w in said]


def inside(book, where):
    """--range 안의 문단인지 보는 함수. 범위는 구역을 넘어도 된다."""
    rows = stretch(book, where)
    return lambda sec, top: not rows or any(s == sec and lo <= top < hi for s, lo, hi in rows)


def misnumbered(book, where=None):
    """번호가 앞줄과 같거나 건너뛰는 곳. [(주소, 앞줄, 이 줄)]"""
    rows = [(p, f'{mark} {was}', f'{mark} {own_text(p).strip()}') for p, mark, was in restarted(book)]
    rows += [(p, own_text(run[k-1][0]).strip(), own_text(p).strip()) for p, (run, k) in skipped_numbers(book).items()]
    spot, out, here = {p: (s, i) for s in book.sections for i, p in enumerate(book.tops(s))}, [], inside(book, where)
    for p, was, now in rows:
        top = next(a for a in (p, *p.iterancestors(P+'p')) if a in spot)
        if here(*spot[top]):
            out.append((spot[top], where_is(*spot[top], top, p), was[:30], now[:30]))
    return [row[1:] for row in sorted(out, key=lambda row: row[0])]


MINE = '(계산)'          # 사업표에 바로 넣은 줄의 '판정파일'


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('book')
    ap.add_argument('--year', type=int, required=True)
    ap.add_argument('--off')
    ap.add_argument('--range')
    ap.add_argument('--add')
    ap.add_argument('--no-dates', action='store_true', help='날짜는 보지 않고 산출식, 합계, 시간만 본다')
    a = ap.parse_args(argv)
    new_file = not (a.add and Path(a.add).exists() and isinstance(old := load_json(a.add), dict) and isinstance(old.get('사업'), list))         # 사업표에서만 '사업'이 목록이다
    if a.add and new_file:
        tool_part(a.add, 'proof.py')
    spans = [(x, x) if isinstance(x, str) else tuple(x) for x in (load_json(a.off) if a.off else [])]
    spans = [(dt.date.fromisoformat(x), dt.date.fromisoformat(y)) for x, y in spans]

    def holiday(day):
        return known_holiday(day) or any(x <= day <= y for x, y in spans)

    book = Book(a.book)
    years = Counter(re.findall(r'(20\d\d)\s?학년도', ' '.join(text(p) for s in book.sections for p in book.tops(s))))
    if not a.no_dates and (last := years[str(a.year-1)]) > max(5, 2*years[str(a.year)]):
        why = (f"이 문서에는 '{a.year-1}학년도'가 {last}곳, '{a.year}학년도'가 {years[str(a.year)]}곳입니다. 아직 연도를 올리지 않은 계획서로 보입니다. "
               "연도를 나중에 바꾸기로 했으면 --no-dates를 붙여 예산과 시간만 보고, 지금 바꾸려면 year.py부터 하세요.")
        if a.add:
            raise Problem(why)
        print(why)
    found = [*dates(book, a.year, holiday, a.range), *weeks(book, a.year, holiday, a.range)] if not a.no_dates else []
    fix, ask = [f for f in found if not f[5]], [f for f in found if f[5]]
    known = scheduled(book, a.year, holiday) if any(FIXED.search(f[1]) for f in ask) or any(TIED.search(f[1]) for f in fix) else {}
    fix, moved = [f for f in fix if not (day := beside_event(f, known))], [(*f[:3], '', f"{f[4]}. {day}", True, f[6]) for f in fix if (day := beside_event(f, known))]
    ask += moved
    if any(FIXED.search(f[1]) for f in ask):
        ask = [(*f[:4], f[4]+''.join(f", 계획서의 다른 곳에 적힌 {w}은 {', '.join(known[w][:2])}" for w in dict.fromkeys(re.findall(EVENTS, f[1])) if known.get(w)), *f[5:]) for f in ask]
    print(f'── 요일이 틀린 날짜 {len(fix)}곳')
    for where, line, old, new, why, *_ in fix:
        print(f'[{where}] {old} → {new}  ({why})\n      {line.strip()[:110]}')
    print(f'── 날짜를 새로 정해야 하는 곳 {len(ask)}곳')
    for where, line, old, _, why, *_ in ask:
        print(f'[{where}] {old}  ({why})\n      {line.strip()[:110]}')
    wrong, small, short = sums(book, a.range), slips(book, a.range), totals(book, a.range)
    print(f'── 맞지 않는 산출식 {len(wrong+small)}곳, 합계 {len(short)}곳. 단가, 인원, 금액 가운데 무엇이 틀렸는지 확인한다')
    for where, line, _, why, _ in wrong+small+short:
        print(f'[{where}] {line[:130]}\n      {why}')
    apart = hours(book)
    print(f'── 시수표와 본문의 시간이 다른 주제 {len(apart)}개. 의무 시간이 맞는 쪽으로 맞춘다')
    for topic, row, body in apart:
        print(f'{topic}: 시수표 {row}\n'+'\n'.join('      본문 '+x for x in body[:3]))
    idle, said = idle_months(book, a.year, holiday, a.range) if not a.no_dates else ((), ())
    if said:
        print(f"── 등교일이 없는 달({', '.join(f'{m}월' for m in idle)})이 적힌 곳 {len(said)}곳. 그달에 하던 지도와 행사를 다른 달로 옮기거나 뺀다")
        print('\n'.join(f'[{where}] {line.strip()[:110]}' for where, line in said[:40]))
    if off := misnumbered(book, a.range):
        print(f'── 번호가 되풀이되거나 건너뛰는 곳 {len(off)}곳. 원본부터 그런 것이다. 부서에 알려 한글에서 고친다')
        print('\n'.join(f"[{where}] '{was}' 다음에 '{now}'" for where, was, now in off[:20])+f'\n  … 외 {len(off)-20}곳'*(len(off) > 20))
    if not a.off and not a.no_dates:
        print('방학과 재량휴업일에 잡힌 일정은 --off로 휴업일을 주면 함께 찾습니다. 공휴일과 대체공휴일은 도구가 압니다(음력 명절은 2028년까지).')
    if a.add:
        import table as sheet          # table.py가 이 파일을 부르므로 여기서 부른다
        table = {'고침': []} if new_file else load_table(a.add)
        if new_file and a.range and Path(a.add).exists():          # 전에 문서 전체로 찾아 둔 것 가운데 이번 범위 밖의 것은 남긴다
            here = inside(book, a.range)
            table['고침'] = [r for r in load_json(a.add)['고침'] if not here(*map(int, re.match(r'(\d+)/(\d+)', r['위치']).groups()))]
            if table['고침']:
                print(f"{Path(a.add).name}에 있던, 이번 범위 밖의 {len(table['고침'])}건은 그대로 두었습니다.")
        seen = copy.deepcopy(sheet.lines_of(table)) if not new_file else {}
        # 전에 계산으로 넣은 줄은 갈아 끼운다. 선생님이 엑셀에서 글을 고친 줄은 그대로 둔다.
        old_rows = [r for r in table['고침'] if r.get('판정파일') == MINE and r['바꿀'] == r.get('계산', r['바꿀'])]
        table['고침'] = [r for r in table['고침'] if r not in old_rows]
        # 셈이나 달력만으로 못 정하는 것은 그 자리에 메모로 묻는다. 부서마다 자기 것에만 답하면 된다.
        ask_ = [(where, words, whole[0], f'{why}. 맞는 날짜로 고쳐 주세요.') for where, _, words, _, why, _, whole in ask]
        ask_ += [(where, words, whole, f'{why}. 단가, 인원, 금액 가운데 틀린 것을 고쳐 주세요.') for where, _, words, why, whole in wrong+short]
        ask_ += [(where, words, whole, f'{why}. 식의 수와 답 가운데 틀린 것을 고쳐 주세요.') for where, _, words, why, whole in small]
        new, left = rows_of(book, table, fix, ask_)
        marks = {(r['작업'], r['위치'], r['지금'], r['바꿀']): r for r in old_rows}
        for r in new if not new_file else ():
            was = marks.get((r['작업'], r['위치'], r['지금'], r['바꿀']), {})
            r.update(확인=was.get('확인', ''), 판정파일=MINE, 계산=r['바꿀'], **({'순번': was['순번']} if was.get('순번') else {}))          # 같은 줄이 새 번호를 받으면 보신 적이 없는 것이 된다
        table['고침'] += new
        if new_file:
            save_part(a.add, 'proof.py', table['고침'])
        else:
            sheet.keep_unseen(table, seen)
            save_json(a.add, table)
        memos = sum(r['작업'] == '메모' for r in new)
        print(f"고침 {len(new)-memos}건과 메모 {memos}건을 {a.add}에 {'적었습니다. table.py --merge로 합치세요.' if new_file else '넣었습니다.'}"
              + (f' 전에 계산으로 넣은 {len(old_rows)}건은 뺐습니다.' if old_rows else ''))
        if left:
            print(f"같은 글이 되풀이되거나 다른 고침과 겹쳐 넣지 못한 것 {len(left)}건. 위를 보고 직접 적으세요.\n"
                  + '\n'.join(f"  [{r['위치']}] {r['지금']}" for r in left))


def rows_of(book, table, fix, ask):
    """찾은 것을 '고침'의 줄로 적는다. (넣을 줄, 넣지 못하는 줄). apply.py는 그 자리에 하나뿐인 글만 받으므로, 같은 글이 여럿이면 문단 전체를 적는다."""
    def only(where, *tries):
        for words in tries:
            try:
                find_once(nodes_at(book, where), words, '')
                return words
            except Problem:
                continue

    def row(where, job, old, new, why):
        return {'사업': owner(table, where), '작업': job, '위치': where, '지금': old, '바꿀': new, '갈래': '오류' if job == '바꾸기' else '', '왜': why,
                '쪽': '', '원문': '', '중요': '꼭', '확인': ''}

    def settled(where, words):
        """사업표에 이미 그 글을 고치거나 묻는 줄이 있는가."""
        return any(r.get('위치') == where and (r.get('지금') == words or r.get('작업') in ('바꾸기', '칸') and words not in str(r.get('바꿀', ''))
                   and (r['작업'] == '칸' or words in str(r.get('지금', '')))) for r in table['고침'])

    made, notes = {}, {}
    for where, _, old, new, why, _, whole in fix:
        words, job, top = only(where, old, whole[0]), '바꾸기', where.split('#')[0]
        if words != old:
            old, new = whole
        if words is None:           # 문단까지 똑같은 글이 되풀이된다. 이 문단과 표에 있는 것을 모두 이렇게 고칠 때만 한꺼번에 바꾼다
            twins = sum(bool(spots(part.text, old)) for q in nodes_at(book, top) for part in passages(q))
            if twins != sum(f[0].split('#')[0] == top and f[6] == whole for f in fix):
                ask = [*ask, (where, old, old, f'{why}. "{new}"(으)로 고쳐 주세요. 되풀이된 같은 날짜도 함께 보세요.')]
                continue
            where, job = top, '모두 바꾸기'
        made[where, old] = row(where, job, old, new, why)
    for where, words, whole, say in ask:
        notes.setdefault((where, only(where, words, whole) or whole), []).append(say)       # 같은 글에 물을 것은 메모 하나로 합친다
    rows = [r for key, r in made.items() if not settled(*key)]
    rows += [row(at, '메모', words, ' '.join(dict.fromkeys(says)), '계산으로 찾았다') for (at, words), says in notes.items() if not settled(at, words)]
    # 실제로 넣어 보고 apply.py가 받지 않는 줄은 뺀다. 하나라도 있으면 다른 고침까지 막힌다
    others = [r for r in table['고침'] if r.get('작업') in ('바꾸기', '칸', '모두 바꾸기', '메모')]
    trial = [dict(r) for r in others+rows]
    failed = {id(r) for r, _ in apply.apply(Book(book.path), {'고침': trial}, True)[1]}
    left = [r for r, t in zip(rows, trial[len(others):], strict=True) if id(t) in failed]
    return [r for r in rows if r not in left], left


def owner(table, where):
    sec, top = (int(x) for x in re.match(r'(\d+)/(\d+)', where).groups())
    return next((x['번호'] for x in table.get('사업', []) if covers(x.get('범위'), sec, top)), '')


if __name__ == '__main__':
    cli(main)
