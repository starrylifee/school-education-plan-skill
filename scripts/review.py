"""고침을 넣기 전에 사람이 놓치기 쉬운 것을 짚는다. table.py가 검사할 때 쓰고, 직접 실행하지 않는다."""
from collections import Counter, defaultdict
from difflib import SequenceMatcher
import re

from duties import cores
from hwpx import P, Problem, address, cell_text, cells_of, char_heights, nodes_at, outer_tables, own_text, passages, spans, spots, squeeze, tables_of, text, where_is
from numbering import HAND, next_mark, skipped_numbers
from proof import TOPIC, standard, topics

AMOUNT = re.compile(r'\d[\d,.~∼～·-]*\s*(?:학년|차시|시간|회|명|교시|주간|개월|천원|만원|원)')
SOURCE = re.compile(r'출처|(?:가이드북|지침|매뉴얼|안내서|조례|시행령|법률?)[^.\n]{0,30}?(?:\d+\s*쪽|제\s*\d+\s*조)')
OFFICE = re.compile('지원청|교육감|합동|정책|자문|발행|회의|브리핑|소식지|업무 담당자|담당자 대상|전담교사|관리자|CCTV|시설물|취학|심의 신청|직무연수|공직자|건축물|교육시설|강사풀|선도교사|급식 관계자|안내$')       # 횟수가 적혔어도 교육청이 하는 일
DUE = re.compile(r'(?:연|월|매월|학기별?|분기별?|주)\s*\d+\s*회|\d+\s*(?:차시|시간|회)\s*이상|매일\s*\d+\s*시간|의무|반드시|필수')
SCALE = re.compile(r'\d[\d,.]*\s*(?:만\s*)?(?:여\s*)?(?:명|개?교|개?\s*학급|팀|개\s*기관|곳|개소)(?![가-힣])')          # 교육청 전체의 규모
CHOSEN = re.compile('대상이 되면|선정되면|받으면|신청|희망|지정되면|배정|선정된|운영교')
HELD = re.compile(r'대신할|추후\s*(?:안내|결정|협의|공지|확정|정하)|미정(?![가-힣])|정해지면|확정되면')
OURS = re.compile(r'중점\s*과제|특색\s*사업|역점\s*(?:과제|사업)')
KIND = '교육|연수|주간|위원회|캠페인|대회|검사|훈련|협의회|캠프|상담|점검|체험|발표회|챌린지|조사'
COMMON = re.compile('^(위한|관련|대한|이상|각종|교원|교사|학생|학부모|학년|학급|교내|중심|연계|이용|활용|만족|사전|선정|관리|안전|자체|정기)?$')
GENERIC = re.compile('^(정기적인|역량강화|학교교육과정|혁신미래|자체평가|학업성적관리|민주시민|창의적체험활동|학교생활|동학년|학생안전|부장|전교직원|교과별|학년별)$')


def around(s, word, wide=22):
    """글에서 word가 나온 곳의 앞뒤. 같은 일인지, 대상이 누구인지 견주어 볼 수 있게 한다."""
    s = re.sub(r'\s+', ' ', s).strip()
    a, b = next(iter(spots(s, word)), (0, len(word)))
    return ('…' if a > wide else '')+s[max(0, a-wide):b+wide].strip()+('…' if len(s) > b+wide else '')


def words_of(r):
    """고침 하나의 새 글과 까닭"""
    return squeeze(' '.join(str(r.get(k) or '') for k in ('바꿀', '본문', '왜')))[0]


def closed(table):
    """살필것을 '고침'으로 닫았는데 그 말이 어느 고침에도 없는 것. 사업만 적고 닫은 교육청 과제는 그 사업에 교육청 문서를 근거로 든 고침이 있는지도 본다."""
    whole, left, bare = '\n'.join(map(words_of, table.get('고침', []))), [], []
    for n, c in enumerate(table.get('살필것', []), 1):
        if re.match(r'\s*(고침|메모|참고)', str(c.get('결정', ''))) and not c.get('어디서') == '겹침·부서 대조':
            keys, done = cores(c['무엇']), {r.get('사업') for r in table.get('고침', [])}-{'', None}
            named = [k for k in done if ('-' in k or ' ' in k) and re.search(rf'(?<![\d-]){re.escape(k)}(?![\d-]|\(\d)', str(c['결정']))]
            if named:          # 어느 사업에 넣었는지 적었고 그 사업에 고침이 있다
                inside = re.match(r'\s*고침\s*\(([^()]*(?:\([^()]*\)[^()]*)*)\)', c['결정'])          # '고침(4-1-7-1에 2시간을 적음)'처럼 무엇을 했는지 적은 것은 묻지 않는다
                just = inside and not re.sub('|'.join(map(re.escape, sorted(named, key=len, reverse=True)))+r'|[\s,·]|[과와및]', '', inside[1])
                if just and '주요업무' in str(c.get('어디서')) and not any(r.get('사업') in named and r.get('쪽') and r['작업'] not in ('메모', '참고') for r in table['고침']):
                    bare.append(f"{n}. {c['무엇'][:50]} → {c['결정'][:40]}")
                continue
            if keys and not any(k in whole for k in keys if len(k) > 2) and not sum(k in whole for k in keys) > 1:
                left.append(f"{n}. {c['무엇'][:50]} → {c['결정'][:40]}")
    return [f"'고침'이나 '메모'로 닫았는데 고침 어디에도 그 말이 없는 살필것 {len(left)}건. 정말 넣었는지 보세요.\n"+'\n'.join('      '+s for s in left[:20])]*bool(left)+[f"교육청 과제를 '고침(사업)'으로 닫았는데 그 사업에 주요업무 쪽을 근거로 든 고침이 없는 살필것 {len(bare)}건. 무엇을 고쳤는지 적거나, 고친 것이 없으면 '참고'나 '두기로 함'으로 바꾸세요.\n"+'\n'.join('      '+s for s in bare[:20])]*bool(bare)


def kept_twins(table):
    """한 부서에서 글이 절반 넘게 같은 두 사업을 묻지 않고 두기로 닫은 것"""
    asked, out = [f"{q.get('물음')} {q.get('추천')}" for _, q in called(table, '정할것')], []
    for n, c in enumerate(table.get('살필것', []), 1):
        m = re.fullmatch(r'(.+)\((.+?)\)[과와] (.+)\((.+?)\)의 글이 (\d+)% 겹침', c['무엇'])
        if m and m[2] == m[4] and int(m[5]) >= 50 and re.match(r'\s*두기', str(c.get('결정', ''))):
            some = [x for x in table['사업'] if x['부서'] == m[2] and any(who.startswith(x['번호']+' ') and x['이름'][:20] in who for who in (m[1], m[3]))]
            if not any(all(str(x['번호']) in s or x['이름'] in s for x in some) for s in asked):
                out.append(f"{n}. {c['무엇'][:90]} → {c['결정'][:40]}")
    return [f"한 부서에서 글이 절반 넘게 같은 두 사업을 묻지 않고 두기로 닫은 살필것 {len(out)}건. 합칠지는 선생님이 정하실 일이니 추천을 붙여 정할것으로 물으세요.\n"+'\n'.join('      '+s for s in out[:10])] if out else []


REGION = '서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충청|충북|충남|전라|전북|전남|경상|경북|경남|제주'
OFFICIAL = re.compile(f'(?:{REGION})[가-힣]{{0,6}}\\s?교육|교육(?:지원)?청|정책\\s?방향')


def school_name(book):
    """계획서에 가장 많이 적힌 '○○초등학교'의 ○○. '동부'처럼 교육지원청 이름과 같으면 가릴 수 없어 비운다."""
    names = Counter(re.sub(f'^(?:{REGION})', '', w) for sec in book.sections for p in book.tops(sec) for w in re.findall('([가-힣]{2,8})초등학교', text(p)))
    return re.sub('^[동서남북중]부$', '', max(names, key=names.get, default=''))


def pictured(table, book):
    """앞장의 교육청 방향이 그림인데 아무 데서도 다루지 않은 것. 글이 없어 지난해 것인지 도구도 사람도 지나치기 쉽다."""
    starts = [spans(x['범위'])[0][:2] for x in table['사업'] if x.get('범위')]
    said = [(key, squeeze(' '.join(str(v) for k, v in r.items() if k in ('물음', '추천', '바꿀', '왜', '지금', '무엇', '결정')))[0]) for key in ('정할것', '고침', '살필것') for r in table.get(key) or []]
    said = [t for key, t in said if re.search('교육(?:청|지원청)?의?(?:정책)?방향|정책방향', t) and (key != '고침' or re.search('그림|표어|이미지', t))]          # 본문의 한 줄을 고친 것은 그림을 본 것이 아니다
    out = []
    for s in sorted(book.sections):
        tops = book.tops(s)
        for i, p in enumerate(tops):
            title = ' '.join(text(p).split())
            if starts and (s, i) >= min(starts) or len(title) > 24 or not re.search(r'교육(?:청|지원청)?의?\s?(?:정책\s?)?방향', title):
                continue
            if not OFFICIAL.search(title) and (re.search('본교|우리|학교', title) or (name := school_name(book)) and name in title):          # '본교 교육 방향'이나 학교 이름을 붙인 '별빛교육의 방향'은 학교가 정한 것이다
                continue
            if next((q for q in tops[i:i+3] if next(q.iter(P+'pic'), None) is not None and len(squeeze(text(q))[0]) < 40), None) is not None and not said:
                out.append(f'[{s}/{i}] {title}')
    return [f"앞장의 교육청 방향이 그림인 곳 {len(out)}곳: {', '.join(out)}. 그림을 보고 지난 방향이면 언제 맞출지 정할것에 함께 적으세요."] if out else []


def long_copies(table, book):
    """앞장의 긴 글을 묻지 않고 부서 계획에 통째로 싣는 고침. 같은 글을 두 곳에서 고치게 되고 부서 파일이 열 쪽 넘게 늘기도 한다."""
    asked, out = squeeze(' '.join(f"{q.get('물음')} {q.get('추천')}" for _, q in called(table, '정할것')))[0], []
    for n, r in called(table, '고침'):
        if r.get('작업') != '베끼기' or '#' in str(r.get('위치')) or r.get('확인') == '제외':
            continue
        try:
            said = [s for p in nodes_at(book, r['위치']) if (s := ' '.join(text(p).split()))]
        except Problem:
            continue            # 잘못 적은 주소는 넣어 볼 때 고침의 번호와 함께 알린다
        if (len(said) > 45 or sum(map(len, said)) > 4500) and not any(len(w) > 3 and w in asked for w in cores(said[0][:60]) if not re.match('교육과정|교육활동|운영', w)):          # '교육과정'은 부서 이름에도 들어 있다
            out.append(f"{n}({len(said)}문단) \"{said[0][:40]}\"")
    return [f"앞장의 긴 글을 묻지 않고 그대로 싣는 고침 {', '.join(out)}. 같은 글을 두 곳에서 고치게 됩니다. 다 실을지 요약만 둘지 정할것으로 물으세요."] if out else []


def values(s):
    """글에 적힌 학년과 횟수. ([나란히 적은 학년들], {'2회', '3차시'}). '3·5학년'과 '3학년과 5학년'은 같은 말이고, '3~6학년'은 네 학년이다. '두 번'은 2회다."""
    s = re.sub(r'(?<![가-힣\d])([한두세네])\s?(?:번|차례)(?!\s?(?:에|째|더|씩|쯤|만에))', lambda m: f"{'한두세네'.index(m[1])+1}회", s)
    years = []
    for m in re.finditer(r'(?<![\d-])([1-6](?:\s?(?:학년)?\s?(?:[·,~∼～]|[과와]|및)\s?[1-6])*)\s?학년', s):
        some, last = [], ''
        for n, link in re.findall(r'([1-6])(?:\s?학년)?\s?([~∼～]?)', m[1]):
            some += range(some[-1]+1 if last else int(n), int(n)+1)
            last = link
        years.append(frozenset(some))
    years += [frozenset(range(1, 7))]*bool(re.search(r'(?:전|모든)\s?학년(?!도)|전교생', s))
    return years, {f"{m[1]}{'회' if m[2] == '번' else m[2]}" for m in re.finditer(r'(\d+)\s*(회|번(?!째|에|지)|차시|시간)', s)}


def holds(lines_, years, counts):
    """그 줄들에 정하신 학년과 횟수가 모두 적혀 있나. '3~6학년'이라고 적힌 줄은 '3학년과 5학년'을 적은 것이 아니다."""
    seen = [values(s) for s in lines_]
    return set().union(*(g for groups, _ in seen for g in groups if g <= years)) >= years and counts <= set().union(*(c for _, c in seen))


def idle_answers(table, book=None, programs=None):
    """학년이나 횟수를 정하신 답이 본문에 들어가지 않은 정할것. book과 programs는 고침을 모두 넣어 본 문서와 거기서의 사업들이다. 없으면 고침만 본다."""
    import table as sheet          # table.py가 이 파일을 부르므로 여기서 부른다
    out = []
    for n, q in called(table, '정할것'):
        answer, tip = str(q.get('답') or '').strip(), str(q.get('추천') or '')
        if not sheet.hers(q) or not answer:
            continue
        about = sheet.named_in(table, q)
        told = tip if tip and sheet.follows(q) else answer
        groups, counts = values(told)
        years, mine = frozenset().union(*groups), {x['번호'] or x['이름'] for x in about}
        if not (years or counts) or re.search('나중|뒤에|미[루룬]|보류' if book else '그대로|나중|뒤에|미룬|보류|않는다', told):
            continue
        topic = [w for w in cores(str(q.get('물음') or '')) if len(w) > 1 and not COMMON.match(w)]
        put = [r for r in table.get('고침', []) if r.get('작업') in (*WRITES, '모두 바꾸기') and r.get('확인') != '제외' and (not mine or r.get('사업') in mine or not r.get('사업') and any(w in squeeze(f"{r.get('왜')}{r.get('_어디')}{r.get('지금')}{r.get('바꿀')}")[0] for w in topic))]
        if any(counts & said or any(g <= years for g in some) for some, said in (values(new_text(r)) for r in put)):
            continue
        if book:          # 본문이 이미 정하신 대로면 알릴 것이 없다. 그 이야기를 하는 줄에서 먼저 찾고, 없으면 그 사업의 수가 적힌 줄에서 찾는다
            rows = [part.text for k in mine if (x := (programs or {}).get(k)) and x.get('범위') for s, lo, hi in spans(x['범위']) for p in book.tops(s)[lo:hi] for part in passages(p)] if mine else [said for _, said, _ in units(book)]
            rows = [s for s in rows if any(values(s))]
            near = [s for s in rows if any(w in squeeze(s)[0] for w in topic)]
            if holds(near or rows*bool(mine), years, counts):
                continue
        out.append(f"      정할것 {n}: \"{told[:60]}\"")
    return [f"정하신 답이 본문에 들어가지 않은 정할것 {len(out)}건. 답에 맞춰 바꿀 문장을 고침으로 적으세요.\n"+'\n'.join(out[:10])] if out else []


def leftovers(rows, book, programs, origin):
    """대상이나 횟수를 바꿨는데 같은 사업의 같은 이야기에 옛 값이 남은 곳. book은 고침을 모두 넣어 본 문서다."""
    out = []
    for n, r in rows:
        old, new = str(r.get('지금') or ''), str(r.get('바꿀') or '')
        gone = {squeeze(m)[0] for m in AMOUNT.findall(old)}-{squeeze(m)[0] for m in AMOUNT.findall(new)}
        x = programs.get(r.get('사업'))
        if r.get('작업') not in ('바꾸기', '칸') or not gone or not x:
            continue
        about = [w for w in cores((r.get('앞뒤') or [old])[0]) if len(w) > 2]
        for s, lo, hi in spans(x['범위']):
            for i, p in enumerate(book.tops(s)[lo:hi], lo):
                for part in passages(p):
                    key = squeeze(part.text)[0]
                    hit = [g for g in gone if re.search(rf'(?<!\d){re.escape(g)}', key)]
                    if hit and any(w in key for w in about) and squeeze(new)[0] not in key:
                        out.append(f"고침 {n}: '{hit[0]}'을(를) 바꿨는데 같은 사업에 옛 값이 남았습니다. [{where_is(*origin.get(p, (s, i)), p, part.para)}] {part.text.strip()[:60]}")
    return out


def odd_counts(rows):
    """'11차시 이상(17차시 포함)'처럼 셈이 맞지 않는 새 글."""
    out = []
    for n, r in rows:
        for m in re.finditer(r'(\d+)\s*(차시|시간|회)\s*이상[^.\n]{0,40}?(\d+)\s*\2[^.\n]{0,8}포함', str(r.get('바꿀') or '')):
            if int(m[3]) > int(m[1]):
                out.append(f"고침 {n}: {m[1]}{m[2]} 이상에 {m[3]}{m[2]}가 들어 있다고 적었습니다. 함께 고치세요.")
    return out


COUNTED = re.compile(r'([가-힣A-Za-z·]{2,}(?:\s[가-힣]{2,8})?)[^가-힣\d\n]{0,4}(연간?|학기당|학기별|학기|월|주당|주|매월|매주)\s?(\d+)\s?(회|시간|차시)')


def other_counts(rows, book, was=None):
    """새로 적은 횟수가 계획서의 다른 곳과 다른 것. '학급회의 월 1회'를 넣었는데 시수표에는 '월 2회'인 때다. book은 고침을 모두 넣어 본 문서다."""
    claims = {}
    for n, r in rows:
        if r.get('작업') not in WRITES or r.get('갈래') in ('오류', '옮김', '이름'):
            continue
        for m in COUNTED.finditer(new_text(r)):
            word, old = re.sub(ENDING, '', m[1].split()[-1]).strip('·'), squeeze(str(r.get('지금') or ''))[0]
            if re.fullmatch(f'(?:예방|안전|인식|실천)?(?:{KIND})', word):          # '도박 예방교육 연 2회'의 '예방교육'만 견주면 다른 교육의 횟수와 어긋난다
                word = squeeze(re.sub(ENDING, '', m[1]))[0].strip('·')
            if len(word) > 2 and not COMMON.match(word) and not GENERIC.search(word) and squeeze(m[0])[0] not in old:
                claims.setdefault((squeeze(word)[0], m[2][0], m[4]), []).append((n, m[3], ' '.join(m[0].split())))
    if not claims:
        return []
    out, whole = [], [(at, said, [(squeeze(m[1])[0], m[2][0], m[4], m[3]) for m in COUNTED.finditer(said.replace(' | ', ' '))]) for at, said, _ in units(book, was)]
    for (word, per, kind), some in claims.items():
        there = [(at, said) for at, said, counts in whole if (mine := {n for name, p, k, n in counts if word in name and (p, k) == (per, kind)}) and not mine & {k for _, k, _ in some}]          # 한 줄에 횟수가 둘일 수 있으니 그 말에 딸린 수만 본다
        if 0 < len(there) <= 4:
            out.append(f"      고침 {', '.join(str(n) for n, *_ in some)}: '{some[0][2]}' ↔ "+' / '.join(f'[{at}] {around(said, word, 30)}' for at, said in there[:3]))
    return [f"새로 적은 횟수나 시간이 계획서의 다른 곳과 다른 것 {len(out)}건. 같은 일이면 맞추고, 다른 일이면 두세요.\n"+'\n'.join(out[:15])] if out else []


HEADING = re.compile(r'\s*(?:\d{1,2}|[가-하]|[Ⅰ-Ⅻ])\s*[.)]\s*\S.{0,24}$')


def after_budget(table, rows, before):
    """예산 항목 뒤에 넣는 운영 내용. before는 {(구역, 문단): 고치기 전의 문단}. 앞 사업의 예산까지 거슬러 올라가지 않게 그 사업 안에서만 본다."""
    out, homes = [], [t for x in table['사업'] for t in spans(x.get('범위'))]
    for n, r in rows:
        if r.get('작업') != '넣기' or not re.fullmatch(r'\d+/\d+', at := str(r.get('위치') or '')) or re.search(r'예산|경비|\d\s?원|천원', str(r.get('바꿀'))):
            continue
        s, i = address(at)[:2]
        start = next((lo for sec, lo, hi in homes if sec == s and lo <= i < hi), i+1)
        title = next((own_text(before[s, k]) for k in range(i, start-1, -1) if (s, k) in before and HEADING.match(own_text(before[s, k]))), '')
        if re.search('예산|소요 ?경비', title):
            out.append(f"{n}('{title.strip()[:16]}' 아래)")
    return [f"예산 항목 뒤에 넣는 글: 고침 {', '.join(out[:20])}. 운영 내용이면 예산 앞, 같은 이야기를 하는 줄 다음에 넣으세요."] if out else []


def beside(table):
    """출처가 있는지 볼 자리. 고친 문단과 바로 다음 문단의 주소"""
    at = [tuple(map(int, m.groups())) for r in table.get('고침', []) if r.get('작업') == '바꾸기' and (m := re.match(r'(\d+)/(\d+)', str(r.get('위치'))))]
    return {(s, i+k) for s, i in at for k in (0, 1)}


def sourced(rows, said):
    """출처가 적힌 글의 뜻을 바꾼 것. said는 {(구역, 문단): 고치기 전의 글}"""
    out = []
    for n, r in rows:
        if r.get('작업') != '바꾸기' or r.get('갈래') in ('오류', '옮김'):
            continue
        s, i = address(str(r['위치']).split('-')[0])[:2]
        near = [said.get(k, '') for k in ((s, i), (s, i+1))]
        if any(len(t) < 400 and SOURCE.search(t) for t in near):
            out.append(f"고침 {n}: 출처가 적힌 글입니다. 바꾼 뜻도 그 출처에 있는지 보고, 아니면 출처도 함께 고치거나 빼세요. \"{str(r.get('바꿀'))[:40]}\"")
    return out


def lopsided(counts, asks):
    """사업이 한 부서에 쏠렸는데 정할것에 묻지 않은 것. counts는 {부서: 고친 뒤 사업 수}, asks는 정할것마다의 글"""
    if len(counts) < 4:
        return []
    most, least = max(counts, key=counts.get), min(counts, key=counts.get)
    if counts[most] <= 2*sum(counts.values())/len(counts) or any(squeeze(most)[0] in squeeze(q)[0] and re.search(r'쏠|몰려|나누|나눌|덜어|\d+개', q) for q in asks):
        return []
    return [f"사업이 {counts[most]}개인 {most}와 {counts[least]}개인 {least}가 함께 있습니다. {most}에서 옮길 만한 사업 두세 개를 '둘 때와 옮길 때'로 견주어 정할것 하나로 물으세요."]


ACTION = re.compile('(?:운영|실시|추진|시행|관리|활용|지정|선정|구성|편성|기획|계획|수립|작성|점검|평가|지원|안내|참여|제공|배부|확인|협의|보고|홍보|조성|강화|확대|개선|조사|분석)(?:한다|하고|하며|하여|하는|함)?')          # '기획·운영한다'의 앞말. 늘어놓은 일이 아니라 한 일을 나눠 부른 것이다


def picked(old, new, rest):
    """나란히 늘어놓은 말(수영, 축구, 농구) 가운데 새 글과 까닭(rest)에 없는 것. 글을 다시 쓰지 않고 나란한 말이 하나라도 남아 있을 때만 본다. '학생 상담, 학부모 상담'처럼 뒷말이 같으면 앞말로 견준다."""
    out, was = [], pairs(old)
    for part in re.split(r'[()（）\[\]\n|:;]|(?<=다)\.\s', old) if 2*len(was & pairs(new)) >= len(was) else ():
        some, words = re.split(r'\s*([,·/、]|(?<=\S)\s및\s)\s*', part.strip()), []
        items, marks = some[::2], some[1::2]
        if len(items) < 2 or any(re.search(r'\d|(?:하며|하고|하여|되며|되고|되어|으며|하면|도록|에서|에게|으로)$|[을를이가]\s\S+[고며서]$', s) for s in items[:-1]) or re.search(r'\d', items[-1]):          # 수는 다른 검사가 보고, 쉼표로 이은 문장은 늘어놓은 것이 아니다
            continue
        for n, item in enumerate(items):          # 첫 말의 앞과 끝 말의 뒤에는 문장의 다른 토막이 붙어 있다
            these = re.findall('[가-힣A-Za-z]+', item)
            ends = [k for k, w in enumerate(these) if re.search('^위해$|^통해$|..(?:을|를|은|는|이|가|의|에|에서|으로|로|와|과|하여|하고|위해|통해|한|된|적)$', w)]
            these = these[max([k+1 for k in ends if k < len(these)-1], default=0):] if n == 0 else these[:min(max(map(len, words)) if marks[-1].strip() != '·' else 1, min(ends, default=len(these)-1)+1)] if n == len(items)-1 else these
            words.append([re.sub('(?<=[가-힣]{2})(?:을|를|은|는|의|에|에서|으로|로)$', '', w) for w in these])
        times = Counter(w for these in words for w in set(these))
        own = [[w for w in these if len(w) > 1 and w != '기타' and times[w] == 1] for these in words]
        gone = [' '.join(these) for these, mine in zip(words, own, strict=True) if mine and len(these) < 4 and not all(map(ACTION.fullmatch, mine)) and not any(w[:2] in rest for w in mine)]
        out += gone*(len(gone) < sum(map(bool, own)))
    return out


def dropped(rows):
    """칸을 통째로 바꾸면서 빠진 항목. 한 줄을 고치면서 늘어놓은 것 가운데 하나가 까닭 없이 빠진 것."""
    out = []
    for n, r in rows:
        if r.get('작업') == '바꾸기' and not r.get('따라') and r.get('갈래') not in ('오류', '이름', '옮김'):
            rest = squeeze(f"{r.get('바꿀')} {r.get('왜')}")[0]
            items = [s.strip() for s in re.split(r'[,/()·\n]|(?<=\S)\s및\s', str(r.get('지금') or '')) if len(s.strip()) > 2]
            gone = [s for s in items if (k := cores(s)) and not any(w[:2] in rest for w in k) and not AMOUNT.search(s) and not re.search('다[.]?$', s)]          # 말끝까지 든 토막은 문장을 다시 쓴 것이다
            gone = (gone if len(gone) < len(items) else [])+[s for s in picked(str(r.get('지금') or ''), str(r.get('바꿀') or ''), rest) if not any(s in w or w in s for w in gone)]
            if gone:
                out.append(f"고침 {n}: 바꾸면서 빠지는 말이 있습니다. {', '.join(gone[:4])[:100]}. 한 학년만 다르게 하기로 한 것이면 나머지가 하던 일은 남기고, 뺄 것이면 '왜'에 적으세요.")
        if r.get('작업') == '칸':
            olds = [s.strip() for s in re.split(r'[\n/,·•◾▪‣]|\s{2,}|(?<=\s)\d[.)]', str(r.get('지금') or '')) if len(s.strip()) > 3]
            new = squeeze(str(r.get('바꿀') or ''))[0]
            gone = [s for s in olds if (k := cores(s)) and not any(w in new for w in k)]
            if len(olds) > 2 and gone and len(gone) < len(olds):
                out.append(f"고침 {n}: 칸을 바꾸면서 빠지는 것이 있습니다. {', '.join(gone[:6])[:120]}. 뺄 것이면 '왜'에 적고, 아니면 바꿀 글에 남기세요.")
    return out


def dues(rows):
    """PDF의 (쪽, 줄)에서 학교가 할 횟수나 의무가 적힌 줄"""
    return [(n, s) for n, s in rows if DUE.search(s) and not OFFICE.search(s) and len(re.findall('[가-힣]', s)) >= 8]


def row_text(tr):
    return ' | '.join(filter(None, (cell_text(tc, ' ') for tc in tr.findall(P+'tc'))))


def units(book, was=None):
    """문서의 글을 줄마다. 표는 한 행을 한 줄로 본다. [(주소, 글, 빈칸을 뺀 글)]. was는 {문단이나 행: 고치기 전 주소}"""
    out = []
    for s in sorted(book.sections):
        for i, p in enumerate(book.tops(s)):
            if said := own_text(p):
                out.append((was.get(p, '새 글') if was else f'{s}/{i}', said, squeeze(said)[0]))
            for n, tbl in enumerate(outer_tables(p)):
                for r, tr in enumerate(tbl.findall(P+'tr')):
                    if said := row_text(tr):
                        out.append((was.get(tr, '새 줄') if was else f'{s}/{i}#{n}:{r}', said, squeeze(said)[0]))
    return out


def cut_lines(book, r, nodes):
    """고침이 지우거나 바꾸는 글을 [(지울 글, 그 글이 든 줄)]로. 표는 한 행을 한 줄로 본다. 연수 이름과 시간이 다른 칸에 있기도 하다."""
    if r['작업'] == '행 지우기':
        return [(line := ' | '.join(filter(None, map(own_text, nodes))), line)]
    if r['작업'] == '지우기' and '#' not in str(r['위치']):
        return [(s, s) for p in nodes for s in (own_text(p), *(row_text(tr) for tbl in outer_tables(p) for tr in tbl.findall(P+'tr'))) if s]
    tr = next((t for t in nodes[0].iterancestors(P+'tr')), None) if nodes else None
    return [(str(r.get('지금') or ''), row_text(tr) if tr is not None else ' '.join(map(own_text, nodes)))]


AUTO = '주요업무 대조'          # 검사가 스스로 적은 살필것의 '어디서'


def settled_asks(table):
    """이미 다룬 것으로 볼 정할것과 살필것. 검사가 적어 두었지만 아직 결정을 채우지 않은 줄은 다룬 것이 아니다. 제가 적은 줄을 보고 풀렸다고 하면 다음 검사에서 말없이 사라진다."""
    return [*table.get('정할것', []), *(q for q in table.get('살필것', []) if q.get('어디서') != AUTO or str(q.get('결정') or '').strip())]


def unused_dues(table, pages, where, others, book=None):
    """이은 과제의 쪽에서 횟수나 의무가 적혔는데 어디에도 쓰지 않은 줄. where는 {과제: (첫 쪽, 끝 쪽)}, others는 다른 학교급의 일을 가리는 정규식.
    기준표에 의무라고 적힌 항목은 과제를 이었든 아니든 모두 본다. 학교운동부처럼 우리 학교에는 없는 것도 있어 대상을 함께 적는다."""
    def bits(s):
        s = re.sub('[^가-힣A-Za-z0-9]', '', s)
        return {s[i:i+2] for i in range(len(s)-1)}

    def theme(s):       # '학생 도박 예방교육 실시(학생 대상 연 2회)'의 '도박'. 의무를 적은 줄은 주제만 빼고 똑같기도 하다
        return [w for w in cores(s) if len(w) > 1 and not re.fullmatch('예방|안전|인식|실천|대상|이상|의무|매년|연간|초등|초중고|학교별|운영|강화', w)][:4]

    near = {n for x in table['사업'] for c in x.get('과제', []) if c in where for n in range(where[c][0], where[c][1]+1)}
    told = [f"{r.get('원문', '')} {r.get('바꿀', '')} {r.get('왜', '')}" for r in table.get('고침', [])]+[' '.join(map(str, q.values())) for q in settled_asks(table)]
    told = [(bits(s), squeeze(s)[0]) for s in told]

    def used(s):
        want, about = bits(s), theme(s)
        return any(len(want & have) > .4*len(want) and (not about or 2*sum(w in said for w in about) >= len(about) and about[0] in said) for have, said in told)

    musts = {(n, s): (who, words) for n, s, who, words in getattr(pages, 'musts', [])}
    left = [k for k in musts if not used(k[1])]
    left += [(n, s) for n, s in getattr(pages, 'dues', []) if (n, s) not in musts and n in near and ('초' in s or not others.search(s)) and not used(s)]
    whole = units(book) if left and book else []

    def there(s):       # 이미 있는 일을 빠진 것으로 알고 한 번 더 넣지 않게, 같은 주제에 같은 횟수나 시간이 적힌 줄을 함께 보인다
        about = {squeeze(w)[0] for w in (*TOPIC.findall(s), *(core+kind for core, kind in works(s) if len(core) > 1))}
        value = {f'{m[1] or m[3]}{m[2] or m[4]}' for m in DUTY.finditer(s)}
        found = [(at, said) for at, said, line in whole if about and value and any(w in line for w in about) and any(re.search(rf'(?<!\d){v}', line) for v in value)]
        return f" ← 계획서 [{found[0][0]}] {found[0][1][:44]}"+f' 등 {len(found)}곳'*(len(found) > 1) if found else ''

    def seat(words):       # 같은 횟수로 적힌 줄이 없을 때, 기준표에 적힌 찾을 말이 나오는 줄. 앞에 적힌 말일수록 그 일에 가깝다. 말이 여럿 나오거나 수가 적힌 줄을 먼저 본다
        for w in words:
            if some := [(sum(squeeze(z)[0] in line for z in words), bool(AMOUNT.search(said)), at, said) for at, said, line in whole if squeeze(w)[0] in line]:
                *_, at, said = max(some, key=lambda t: t[:2])
                return f' ← 계획서 [{at}] {around(said, w)[:44]}'
        return ' ← 계획서에 없는 말'*bool(whole and words)

    return [f'{n}쪽 {s} (대상: {musts[n, s][0]}){there(s) or seat(musts[n, s][1])}' if (n, s) in musts else f'{n}쪽 {s[:80]}{there(s)}' for n, s in left]


START = re.compile(r'\s|[ㅇ①-⑳]|(?:\d{1,2}|[가-하])[.)]\s|[^\w\s(（「『‘“\'"<\[〈《)\]’”,.:;%~]|0\d\s')          # 항목의 첫 줄. 글머리표가 글로 뽑히지 않고 빈칸만 남는 PDF도 있다
OFFICE_WORK = re.compile(r'개발|보급|발굴|확산|구축|모델|선도학교|연구학교|실천학교|중점학교|시범|거점|지원단|컨설팅단|인력풀|양성|네트워크|플랫폼|시스템|정책|제도 개선|협약|공모|위탁 운영|센터 운영|'
                         r'개소|신설|증설|채용|예산 지원|자료 제작|콘텐츠|포럼|성과|환류|거버넌스|추진단|고도화|체계화|확충|경감|행정|기반 조성|공사|시설|교육감|지원청')          # 교육청이 하는 일
def helping(s):
    """'현장체험학습 지원, 교복 업무 지원, 입학준비금 지급'처럼 교육(지원)청이 학교 일을 돕거나 넘겨받는 것을 늘어놓은 줄인가"""
    return len(re.findall('지원(?!청|단|관|과|금|센터|시스템)|지급|대행', s)) > 1 and ',' in s


FEW = re.compile(r'\d[\d,]*\s*(?:교|팀|명|개교|학급|기관|곳|개원|과정|단|개소)(?![가-힣])')          # 몇 학교만 하는 일


def unwrap(page):
    """PDF 한 쪽의 글에서, 칸이 모자라 저절로 바뀐 줄을 잇는다. 그런 줄은 끝에 빈칸이 남아 있다. 잇지 않으면 첫 줄만 근거로 옮겨 적어 무엇을 하라는 말인지 알 수 없다."""
    out, soft = [], False
    for line in page.split('\n'):
        s = re.sub(r'[\x00-\x08\x0b-\x1f\x7f-\x9f\u200b]', '', line)
        if soft and re.search('[가-힣A-Za-z0-9]', s) and not START.match(s) and not (re.search(r'\d\s*$', out[-1]) and re.match(r'\s*\d', s)):
            out[-1] = f'{out[-1].rstrip()} {s.strip()}'
        else:
            out.append(line.rstrip())
        soft = bool(re.search(r'\S $', s)) and len(s.strip()) >= 18
    return '\n'.join(out)


def itemized(rows):
    """한 쪽의 줄들을 글머리표가 붙은 항목으로 이어 붙인다."""
    out = []
    for line in rows:
        s = re.sub(r'\s+', ' ', re.sub(r'[\x00-\x1f\x7f-\x9f\u200b]', ' ', line)).strip()
        if re.fullmatch(r'신규|NEW', s) and out:
            out[-1] += ' [신규]'
        elif len(re.findall('[가-힣]', s)) < 2 or re.fullmatch(r'중점|목표|담당\s.*과(?:,.*)?', s):
            continue
        elif START.match(line):
            out.append(s)
        elif out and len(out[-1]) < 260:
            out[-1] += ' '+s
    return out


def pairs(s):
    s = re.sub('[^가-힣A-Za-z0-9]', '', s)
    return {s[i:i+2] for i in range(len(s)-1)}


LISTS = ('업무분장표', '담당 표', '학사일정', '앞장', '겹침·부서 대조')          # 도구가 일이나 사업을 줄줄이 적어 둔 살필것


def unused_items(table, pages, where, others):
    """이은 과제의 쪽에 적힌 항목 가운데 고침, 참고, 정할것, 살필것 어디에도 쓰지 않은 것. {과제: [(쪽, 항목)]}"""
    said = [str(s or '') for r in table.get('고침', []) for s in (r.get('원문'), new_text(r), r.get('왜'))]
    said += [str(s) for q in settled_asks(table) if q.get('어디서') not in LISTS for s in q.values()]
    told = [pairs(s) for w in said for s in ([w] if len(w) <= 200 else re.split(r'[\n;]|(?<=다)\.', w))]          # 긴 글을 통째로 견주면 흔한 말만 겹쳐도 쓴 것이 된다
    items, kinds = getattr(pages, 'items', []), getattr(pages, 'kinds', {})          # 기준표는 초등학교의 일만 갈래를 붙여 모은 것이라, 교육청이 하는 일을 어림으로 걸러 내지 않는다
    heads = r'0\d\s' if 2*sum(bool(re.match('[●◆]', s)) for _, s in items) > len(items) else r'[●◆]|0\d\s'          # ●를 항목마다 붙인 PDF도 있다
    linked, out = {c for x in table['사업'] for c in x.get('과제', [])}, {}
    for c in sorted(linked & set(where), key=lambda c: tuple(map(int, c.split('-')))):
        out[c] = []
        for n, s in items:
            if where[c][0] <= n <= where[c][1] and not re.match(heads, s) and (kinds or len(re.findall('[가-힣]', s)) >= 12) and (kinds or helping(s) or ('초' in s or not others.search(s)) and ('초' in s or not FEW.search(s)) and not OFFICE_WORK.search(re.sub(r'\([^()]*\)', '', s))):          # 괄호 안의 '지원시스템'은 도구의 이름이지 하는 일이 아니다
                want = pairs(s)
                if not any(len(want & have) > .45*len(want) for have in told):
                    out[c].append((n, ('(교육지원청이 돕는 일. 토막마다 맡을 부서에 참고로 알린다) ' if helping(s) else '(몇 학교만. 신청하면 쓸 수 있는지) '*bool(FEW.search(s)))+s))
    return {c: v for c, v in out.items() if v}


def called_new(rows, pages):
    """까닭에 '새로 나온', '새로 생긴'이라고 적었는데 원문에 신규 표시가 없는 것. rows는 (이름, 고침이나 정할것)"""
    fresh = [squeeze(s)[0].strip('–-.') for _, s in getattr(pages, 'fresh', ())]
    out = [f"{name} \"{m[0]}\"" for name, r in rows if r.get('원문') and (m := re.search('새로 (?:나온|생긴|들어온|도입된)|신규', f"{r.get('왜') or ''} {r.get('이유') or ''}")) and not any((q := squeeze(r['원문'])[0].strip('–-.')) in s or s in q for s in fresh)]
    return [f"원문에 신규 표시가 없는데 새로 생긴 일이라고 적은 것 {', '.join(out[:12])}. 있던 일을 강화한다는 말일 수 있으니 원문에 맞춰 고치세요."] if fresh and out else []


def short_hours(rows, lines, base=None):
    """주요업무에 적힌 의무 시간과 학교 시수표가 다른 주제. rows는 {주제: [(시수표 줄, 적힌 수들)]}, lines는 주요업무의 (쪽, 줄), base는 시수표에 적힌 {주제: 기준 시간들}"""
    out = {}
    for n, s in lines:
        want = max(int(m) for m in re.findall(r'(\d+)\s*(?:시간|차시)', s))
        about = topics(s)
        for w in [w for w in rows if w in about]:
            have = {int(x) for x in '이상' in s and (base or {}).get(w) or {x for _, nums in rows[w] for x in nums}}          # 한 학년만 더 하는 시간이 아니라 기준과 견준다
            if (max(have, default=0) < want) if '이상' in s else want not in have:
                line = standard(rows, base or {}, w)
                out.setdefault(line, f"      {n}쪽 '{s.strip(' –-·')[:70]}' ↔ 시수표 {line}")
    return [f"주요업무에 적힌 시간과 우리 시수표가 다른 주제 {len(out)}개. 우리 학년에 해당하면 시수표와 본문을 함께 고치세요.\n"+'\n'.join(out.values())] if out else []


def new_text(r):
    """고침이 새로 적는 글"""
    if r.get('작업') != '새 사업':
        return str(r.get('바꿀') or '')
    said = [i[1] for i in r.get('본문') or [] if isinstance(i, (list, tuple)) and len(i) == 2]          # 꼴이 틀린 줄은 넣어 볼 때 알린다
    return '\n'.join(v if isinstance(v, str) else '\n'.join(' | '.join(map(str, row)) for row in v if isinstance(row, (list, tuple))) for v in said if isinstance(v, (str, list)))


WRITES = ('바꾸기', '칸', '넣기', '행 넣기', '새 사업')


VALUE = {'대상': r'\d|학년|전교생|모든|전체|교직원|교원|교사|학부모|보호자|가족|희망', '횟수': r'\d|매[년월주일회]|해마다|달마다|분기|학기마다|상시|수시',
         '시기': r'\d|월|학기|방학|주간|상시|수시|매[년월주일]|까지|전에|뒤에'}


def unpaged(rows, asks=()):
    """주요업무에 적혀 있다면서 몇 쪽인지 적지 않은 메모와 참고. '주요업무에 나오지 않는다'고만 한 것은 아니다."""
    said = [(n, f"{r.get('왜') or ''} {r.get('바꿀') or ''}") for n, r in rows if r.get('작업') in ('메모', '참고') and not r.get('쪽')]
    said += [(f'정할것 {n}', f"{q.get('물음') or ''} {q.get('이유') or ''}") for n, q in asks if q.get('부서') and not q.get('쪽')]
    out = [str(n) for n, s in said if re.search(r'주요\s?업무', s) and re.search(r'적혀 있|나옵니다|나온다|되어 있|바뀌', s) and not re.search(r'\d\s?쪽', s)]
    return [f"주요업무에 적혀 있다면서 쪽이 없는 메모와 참고, 물음: 고침 {', '.join(out[:20])}. 부서가 그 대목을 찾아볼 수 있게 쪽과 원문을 적으세요."] if out else []


def old_years(rows, book):
    """교육청 문서를 보고 고친 문장에 남은 지난 학년도"""
    years = Counter(y for s in book.sections for p in book.tops(s) for y in re.findall(r'(20\d\d)\s?학년도', text(p)))
    now = max(years, key=years.get, default='')
    out = [f"{n}({m[0]})" for n, r in rows if r.get('작업') in WRITES and r.get('쪽') and (m := re.search(r'(20\d\d)\s?(?:학년도|년)', new_text(r))) and m[1] < now]
    return [f"{now}학년도 계획서인데 교육청 문서를 보고 고친 글에 지난해가 적힌 고침: {', '.join(out[:20])}. 올해 것으로 고치세요."] if out else []


def valueless(rows):
    """대상이나 횟수, 시기가 바뀌었다면서 새 글에 그 값을 적지 않은 것"""
    out = [f"{n}({r['갈래']})" for n, r in rows if r.get('작업') in WRITES and r.get('갈래') in VALUE
           and not re.search(VALUE[r['갈래']], re.sub(r'(?m)^\s*(?:[(（]?\d+[)）.]|[가-하][.)])\s*', '', new_text(r)))]
    return [f"대상, 횟수, 시기가 바뀌었다고 적었는데 새 글에 그 값이 없는 고침: {', '.join(out[:20])}. 몇 학년, 몇 회, 언제인지 글에 적으세요."] if out else []


def scaled(rows):
    """원문에 '31교', '7만 명'처럼 교육청 전체의 규모가 적혔는데, 우리 학교가 하는 일처럼 적은 것"""
    out = [f'{n}({m[0]})' for n, r in rows if r.get('작업') in WRITES and (m := SCALE.search(str(r.get('원문') or ''))) and not CHOSEN.search(new_text(r))
           and not re.search('우리 학교|확인|협의', str(r.get('왜') or ''))]
    return [f"원문에 몇 교, 몇 명처럼 교육청 전체의 규모가 적힌 고침 {len(out)}건: {', '.join(out[:20])}. 우리 학교가 대상인지 모르면 '대상이 되면'을 붙이거나 메모로 물으세요."] if out else []


def held(table, rows):
    """정하지 않은 말로 자리를 채우고 아무에게도 묻지 않은 것"""
    memos = [str(r.get('위치')).split(',')[0] for _, r in rows if r.get('작업') == '메모']
    asks = squeeze(' '.join(str(v) for q in table.get('정할것', []) for v in q.values()))[0]
    return [f"고침 {n}: 정하지 않은 말('{m[0]}')로 자리를 채웠습니다. 무엇으로 할지 그 자리에 메모로 묻거나 정할것에 넣으세요. {new_text(r)[max(0, m.start()-15):m.end()+15].strip()}"
            for n, r in rows if r.get('작업') in WRITES and (m := HELD.search(new_text(r))) and not HELD.search(str(r.get('지금') or ''))
            and str(r.get('위치')).split(',')[0] not in memos and not any(k in asks for k in cores(new_text(r)[max(0, m.start()-20):m.end()+20]) if k not in m[0])]


def misplaced(rows, pages):
    """「」로 묶은 이름이 적어 둔 쪽에 없는 것. 지원 여럿을 한 줄에 묶어 적으면 쪽이 어긋난다."""
    whole, out = [squeeze(s)[0] for s in pages], []
    for n, r in rows:
        if not str(r.get('쪽') or '').isdigit():
            continue
        for name in re.findall('[「『]([^」』]{2,30})[」』]', new_text(r)):
            at = [i for i, s in enumerate(whole, 1) if squeeze(name)[0] in s]
            if at and int(r['쪽']) not in at:
                out.append(f"고침 {n}: '{name}'은(는) {r['쪽']}쪽이 아니라 {', '.join(map(str, at[:4]))}쪽에 있습니다. 지원 하나에 한 줄씩 적으면 쪽이 어긋나지 않습니다.")
    return out


def asked_twice(table, rows):
    """부서에 정할것으로도, 한글 메모로도 묻는 것"""
    out = []
    for q in table.get('정할것', []):
        mine = set(cores(q['물음'])) if q.get('부서') else set()
        for n, r in rows:
            same = mine & set(cores(str(r.get('바꿀') or ''))) if r.get('작업') == '메모' else ()
            if len(same) > 1 and 2*len(same) >= min(len(mine), len(set(cores(str(r['바꿀']))))):
                out.append(f"정할것 {q.get('순번', '')}과(와) 고침 {n}(메모)이 같은 것을 묻는 듯합니다. 하나만 두세요. {q['물음'][:40]}")
    return out


def echoes(book, programs):
    """두 사업에 거의 같은 줄. {(번호, 번호): [(줄, 줄)]}. 부서가 다르면 세 줄, 같으면 네 줄부터 적는다."""
    lines, bits, found = {}, defaultdict(set), defaultdict(list)
    for x in (x for x in programs if x.get('범위')):
        for s, lo, hi in spans(x['범위']):
            for part in (part for p in book.tops(s)[lo:hi] for part in passages(p)):
                w = re.sub('^[^가-힣A-Za-z]+', '', squeeze(part.text)[0])
                if len(re.findall('[가-힣]', w)) >= 12 and not re.fullmatch(r'(?:[가-힣]{2,4}\s*[,·/]\s*){2,}[가-힣]{2,4}', part.text.strip()):          # 위원 이름을 늘어놓은 줄은 같은 일이 아니다
                    lines[k := (x['번호'] or x['이름'], len(lines))] = w, part.text.strip()
                    for j in range(len(w)-7):
                        bits[w[j:j+8]].add(k)
    home = {x['번호'] or x['이름']: x['부서'] for x in programs}
    near = {(a, b) for some in bits.values() if 1 < len(some) < 5 for a in some for b in some if a[1] < b[1] and a[0] != b[0]}           # 여덟 글자가 같은 줄끼리만 견준다
    for a, b in sorted(near, key=lambda t: (t[0][1], t[1][1])):
        if SequenceMatcher(None, lines[a][0], lines[b][0], False).ratio() >= .75:
            found[a[0], b[0]].append((lines[a][1], lines[b][1]))
    return {(a, b): v for (a, b), v in found.items() if len(v) > (2 if home[a] != home[b] else 3)}


def told_echoes(found, home):
    return [f"{a}({home[a]})와 {b}({home[b]})에 거의 같은 줄 {len(v)}개. "+("한쪽에만 두고 다른 쪽은 '어느 부서 계획에 따른다'로 줄이거나, 둘 다 둘 까닭을 적는다: " if home[a] != home[b] else
            "한 부서에 같은 사업이 두 벌인지 보고, 그러면 합칠지 정할것으로 묻는다: ")+' / '.join(f"{x[:34]} = {y[:34]}" for x, y in v[:4]) for (a, b), v in found.items()]


def uncovered(table, record, book):
    """부서 표지에 사업 목록이 있는데, 새로 들어온 사업이 빠졌거나 나간 사업이 남은 것"""
    out, now = [], {x['번호'] or x['이름']: x for x in record.get('사업', [])}
    for d in record.get('부서', []):
        s, lo, _ = spans(d['범위'])[0]
        mine = [x for x in now.values() if x['부서'] == d['이름'] and spans(x['범위'])[0][0] == s]
        cover = squeeze(' '.join(text(p) for p in book.tops(s)[lo:min((spans(x['범위'])[0][1] for x in mine), default=lo)]))[0]

        rows = [squeeze(part.text)[0] for p in book.tops(s)[lo:min((spans(x['범위'])[0][1] for x in mine), default=lo)] for part in passages(p)]

        def listed(x, cover=cover):
            return squeeze(x['이름'])[0][:9] in cover

        def shortened(x, rows=rows, mine=mine):          # 좁은 표에는 이름을 줄여 적기도 한다. '독서교육 운영' 줄은 '환경교육 운영'을 줄인 것이 아니다
            def close(w, y):
                return 1 if w in (name := squeeze(y['이름'])[0]) else SequenceMatcher(None, w, name, False).ratio()

            return any(len(w) >= 5 and (rate := close(w, x)) >= .6 and rate > max((close(w, y) for y in mine if y is not x), default=0) for w in rows)

        old = [x for x in table['사업'] if x['부서'] == d['이름'] and x.get('범위')]
        if sum(map(listed, old)) < 2:
            continue
        came = [x for x in mine if (x.get('들여옴') or not x.get('처음범위') or x.get('처음부서') != d['이름']) and not listed(x) and not shortened(x)]
        left = [x for x in old if listed(x) and now.get(x['번호'] or x['이름'], {}).get('부서') != d['이름']]
        for what, some in (("새로 들어온 사업이 없습니다. '행 넣기'나 '칸'으로 더하세요", came), ('나간 사업이 남아 있습니다. 빼세요', left)):
            if some:
                out.append(f"{d['이름']} 표지의 사업 목록에 {what}: {', '.join((x['번호']+' '+x['이름'][:20]).strip() for x in some[:8])}")
    return out


def code_order(book):
    """{(표가 든 문단, 표의 차례, 열): 그 열에 위에서부터 적힌 번호들}. 번호가 넷 넘는 열만 본다."""
    out = {}
    for p in (p for sec in book.sections for p in book.tops(sec)):
        for n, tbl in enumerate(outer_tables(p)):
            found = defaultdict(list)
            for (_, c), tc in sorted(cells_of(tbl).items()):
                if m := re.match(r'\s*(?:[※·•▸▶]\s*)?(\d+(?:-\d+){1,3})(?=[.)\s]|$)', cell_text(tc, '\n')):
                    found[c].append(tuple(map(int, m[1].split('-'))))
            out.update({(p, n, c): codes for c, codes in found.items() if len(codes) > 3})
    return out


def out_of_order(before, after, origin):
    """고치기 전에는 번호가 차례로 적혀 있던 표에서 차례가 어긋나거나 같은 번호가 잇달아 나오게 된 곳. 행을 넣거나 과제를 바꾸면 생긴다."""
    def pairs_(codes, wrong):
        return [f"{'-'.join(map(str, a))} 다음에 {'-'.join(map(str, b))}" for a, b in zip(codes, codes[1:]) if len(a) == len(b) and wrong(a, b)]

    out = []
    for (p, n, c), codes in after.items():
        if p not in origin or (p, n, c) not in before:
            continue
        for wrong, what in ((lambda a, b: b < a, '표의 번호 차례가 어긋났습니다. 행의 자리를 보세요(번호의 뜻이 바뀐 과제에 새 사업을 넣은 것이면 그대로 둡니다)'), (lambda a, b: a == b, '표에 같은 번호가 잇달아 나옵니다. 한 줄로 합칠지 보세요')):
            if not pairs_(before[p, n, c], wrong) and (new := pairs_(codes, wrong)):
                out.append(f"[{'{}/{}'.format(*origin[p])}#{n}] {what}. {', '.join(new[:4])}")
    return out


def serials(book):
    """{(표가 든 문단, 표의 차례, 열): 위에서부터 적힌 순번들}. 1부터 하나씩 커지는 수가 셋 넘게 적힌 열만 본다."""
    out = {}
    for p in (p for sec in book.sections for p in book.tops(sec)):
        for n, tbl in enumerate(outer_tables(p)):
            found = defaultdict(list)
            for (_, c), tc in sorted(cells_of(tbl).items()):
                if m := re.fullmatch(r'\s*(\d{1,3})\.?\s*', cell_text(tc, '\n')):
                    found[c].append(int(m[1]))
            out.update({(p, n, c): rows for c, rows in found.items() if len(rows) > 2})
    return out


def unserial(before, after, origin):
    """행을 넣거나 빼서 '순' 칸의 번호가 겹치거나 건너뛰게 된 표"""
    def even(rows):
        return rows[0] == 1 and all(b in (a+1, 1) for a, b in zip(rows, rows[1:]))

    return [f"[{'{}/{}'.format(*origin[p])}#{n}] 표의 순번이 이어지지 않습니다. {a} 다음에 {b}. 뒤의 순번도 '칸'으로 이으세요."
            for (p, n, c), rows in after.items() if p in origin and (p, n, c) in before and even(before[p, n, c]) and not even(rows) for a, b in [next((a, b) for a, b in zip([0, *rows], rows) if b not in (a+1, 1))]]


def uneven(book):
    """글로 적은 번호가 앞 번호에 이어지지 않는 곳. {(앞 글, 이 글)}"""
    return {(own_text(run[k-1][0]), own_text(p)) for p, (run, k) in skipped_numbers(book).items()}


def only_mark(r):
    """번호만 다시 매긴 고침인가. '3) 갈등을 …' → '4) 갈등을 …'"""
    old, new = str(r.get('지금') or '').strip(), str(r.get('바꿀') or '').strip()
    return any((a := look.match(old)) and (b := look.match(new)) and old[a.end():].strip() == new[b.end():].strip() for look in HAND)


def renumbered(book, before, origin, rows=()):
    """줄을 넣거나 빼서, 글로 적은 번호가 겹치거나 건너뛰게 된 곳. 어느 번호를 무엇으로 고치면 되는지 함께 알린다. 저절로 붙는 번호는 apply.py가 잇는다."""
    spot, out, told = {p: (s, i) for s in book.sections for i, p in enumerate(book.tops(s))}, [], set()
    remarked = {str(r.get('위치')): n for n, r in rows if r.get('작업') in ('바꾸기', '칸') and only_mark(r)}
    for p, (run, k) in skipped_numbers(book).items():
        if (own_text(run[k-1][0]), own_text(p)) in before or id(run) in told:
            continue
        told.add(id(run))
        tops = [(q, next(a for a in (q, *q.iterancestors(P+'p')) if a in spot)) for q, *_ in run]
        mine = [str(n) for q, top in tops if top in origin and (n := remarked.get(where_is(*origin[top], top, q)))]          # 합치기를 빼셨는데 그 때문에 이은 번호만 남기도 한다
        now, todo = run[k-1][3], []
        for j, (q, mark, n, last) in enumerate(run[k:], k):
            now = n if j > k and (own_text(run[j-1][0]), own_text(q)) in before else now+1          # 원래부터 건너뛰던 자리는 그대로 둔다
            if n != now:
                top = next(a for a in (q, *q.iterancestors(P+'p')) if a in spot)
                todo.append(f"[{where_is(*origin.get(top, spot[top]), top, q)}{'' if top in origin else ' 새 글'}] {mark} → {next_mark(mark, now)}")
            now += last-n
        out.append(f"글로 적은 번호가 이어지지 않습니다. '{own_text(run[k-1][0]).strip()[:24]}' 다음이 '{own_text(p).strip()[:24]}'입니다. 뒤의 번호도 바꾸기로 이으세요. {', '.join(todo[:12])}{f' 외 {len(todo)-12}곳' if len(todo) > 12 else ''}")
        if mine:
            out[-1] += f" 이 목록의 번호를 바꾼 고침 {', '.join(mine)}이(가) 이미 있습니다. 그 까닭이 된 고침을 빼셨으면 뒤를 잇지 말고 그것도 --no로 함께 빼세요."
    return out


def contained(rows):
    """'11차시 이상 …(○○교육 17차시 포함)'처럼 안에 든 수가 전체보다 큰 문장"""
    out = []
    for n, r in rows:
        for m in re.finditer(r'(\d+)\s*(시간|차시)[^()（）]{0,30}[(（]([^()（）]*포함[^()（）]*)[)）]', str((r.get('앞뒤') or ('', ''))[1])):
            if (most := max(map(int, re.findall(rf'(\d+)\s*{m[2]}', m[3])), default=0)) > int(m[1]):
                out.append(f"고침 {n}: 앞에는 {m[1]}{m[2]}인데 괄호 안에 {most}{m[2]}가 들어 있습니다. 함께 고칠지 보세요. \"{m[0][:60]}\"")
    return out


def ours(record, origin, sizes):
    """중점과제나 특색사업이 적힌 앞장의 이름을 바꾸는 것. 먼저 여쭤야 한다."""
    at, out = {spot: p for p, spot in origin.items()}, []

    def named(s, i):        # 중점과제나 특색사업이라는 제목 아래에 있나. 그 제목만큼 큰 다른 제목을 지나면 다른 절이다
        tallest = 0
        for p in (at[s, k] for k in range(i, max(-1, i-40), -1) if (s, k) in at):
            words, size = text(p).strip(), max((sizes.get(r.get('charPrIDRef'), 0) for r in p.iter(P+'run') if any((t.text or '').strip() for t in r.findall(P+'t'))), default=0)
            if OURS.search(words[:60]) and size > tallest:
                return True
            tallest = max(tallest, size if 0 < len(words) <= 60 else 0)
        return False

    for r in record.get('고침', []):
        if not (r.get('작업') == '모두 바꾸기' or r.get('갈래') == '이름' and r.get('작업') in ('바꾸기', '칸')) or not re.search('[가-힣A-Za-z]', str(r.get('바꿀') or '')):
            continue            # 번호만 바꾼 것은 이름을 바꾼 것이 아니다
        spots_ = [str(v).split('#')[0] for v in (r.get('곳') or [r.get('위치')]) if re.match(r'\d+/\d+$', str(v).split('#')[0])]
        hits = [f'{s}/{i}' for s, i in dict.fromkeys(tuple(map(int, v.split('/'))) for v in spots_)
                if r.get('부서') in (None, '공통') and named(s, i)]
        if hits:
            out.append(f"{r.get('순번', '')}({', '.join(hits[:4])})")
    return [f"중점과제나 특색사업이 적힌 곳의 이름을 바꾸는 고침: {', '.join(out[:12])}. 학교가 정한 이름이면 바꾸기 전에 정할것으로 여쭈세요."] if out else []


ABSENT = re.compile(r"([^.\n]*?)(?:계획서|부서 계획|본문)(?:의)?\s*(?:어디)?에(?:는|도)?[^.\n]{0,16}(?:없(?:다|고|어|는|음|습|으)|빠(?:져|졌|짐)|적혀 있지 않|보이지 않|(?<![줄곳번개회건])(?:만|뿐)\s?(?:이다|이고|있(?:다|고|습|음)))")
KNOWN = re.compile(r'(?:표|일정|앞장)[가-힣]*에[^.]{0,30}있(?:는데|고|지만|으나)|표에만|앞장에만')          # 어디에 있는지 알고 적은 말
VAGUE = re.compile('자리|본문|내용|사업|계획|기록|칸|줄|행|일|것|부분|말|이름|수|때|곳|학교|학생|학부모|교원|교사|교직원|과제|주요업무|의무|횟수|대상|시기|방법|주체|대표|결정|학교평가|부서|협의')
BROAD = f'(?:{KIND}|운영|지원|관리|프로그램|안내|제도|체계|계획|활동)'
ENDING = '(은|는|이|가|을|를|의|에|에서|와|과|로|으로|도|및|등)$'


def missing(s):
    """'없다'고 한 것의 이름. '없다' 바로 앞의 '~이/가/은/는/도'가 붙은 말"""
    out = ''
    for m in re.finditer(r'(?:([가-힣A-Za-z·]+)\s+)?([가-힣A-Za-z·]{2,}?)(?:이|가|은|는|도|을|를)(?=\s|$)', s):
        name = '' if re.search('(?:[는한할된될던]|적인)$', m[1] or '') else m[1] or ''          # '맡을 만한 사업이 없다'의 '만한'은 이름이 아니다
        word = name+m[2] if len(m[2]) < 3 or re.fullmatch(BROAD, m[2]) else m[2]
        if not VAGUE.fullmatch(m[2]) and len(re.findall('[가-힣]', word)) >= 3:
            out = squeeze(word)[0]
    short = re.sub('[과와]$', '', re.sub(f'{BROAD}$', '', out))
    return '' if re.fullmatch(BROAD, short) else short if len(short) > 1 else out


def called(table, key):
    """(엑셀에 적히는 순번, 줄)의 목록. 다시 합치면 순번은 목록의 차례와 다르다."""
    return [(r.get('순번') or n, r) for n, r in enumerate(table.get(key, []), 1)]


def denied(table, book):
    """'계획서에 없다'고 적었는데 계획서에 나오는 말. book은 고치기 전의 문서다."""
    said = [(f'고침 {n}', words, str(r.get('위치') or '')) for n, r in called(table, '고침') for words in (r.get('왜'), r.get('바꿀') if r.get('작업') in ('메모', '참고') else '')]
    said += [(f'정할것 {n}', q.get(k), '') for n, q in called(table, '정할것') for k in ('물음', '추천', '이유')]
    said += [(f"사업 {x['번호'] or x['이름']}", x.get('이유'), '') for x in table['사업']]
    claims = {(who, key): at for who, s, at in said for m in ABSENT.finditer(str(s or '')) if not KNOWN.search(m[0]) and (key := missing(m[1]))}
    hits = defaultdict(list)
    plans = {(s, i) for x in table['사업'] if x.get('범위') for s, lo, hi in spans(x['범위']) for i in range(lo, hi)}          # 앞장의 협의 결과나 주요업무 요약에 나온 말은 부서가 하고 있다는 뜻이 아니다. 시수표나 학사일정처럼 표에 짧게 적힌 이름은 하고 있는 일이다
    for s in sorted(book.sections) if claims else ():
        for i, p in enumerate(book.tops(s)):
            for part in passages(p):
                line = squeeze(part.text)[0]
                if plans and (s, i) not in plans and (len(line) > 30 or next(part.para.iterancestors(P+'tc'), None) is None):
                    continue
                for key in {k for _, k in claims}:
                    if key in line:
                        hits[key].append((f'{s}/{i}', p, part))
    out, told = [], set()
    for (who, key), at in claims.items():
        some = [h for h in hits[key] if h[0] != re.split('[#-]', at)[0]]
        if 0 < len(some) <= 6 and key not in told:
            told.add(key)
            out.append(f"      {who}: '{key}' "+' / '.join(f"[{where_is(*map(int, a.split('/')), p, part.para)}] {around(part.text, key)}" for a, p, part in some[:3]))
    return [f"계획서에 없다고 적었는데 계획서에 나오는 말 {len(out)}건. 그 자리를 읽고, 이미 있는 일이면 이유와 고침을 고치세요.\n"+'\n'.join(out[:15])] if out else []


def only_line(table, book):
    """'본문은 한 줄뿐이다'라고 적었는데 부서 계획에 그 말이 더 나오는 것. 있는 줄을 못 보고 새로 넣기 쉽다."""
    said = [(f'정할것 {n}', f"{q.get('물음', '')} {q.get('추천', '')}", q.get('이유')) for n, q in called(table, '정할것')]
    said += [(f"사업 {x['번호'] or x['이름']}", x['이름'], x.get('이유')) for x in table['사업']]
    out = []
    for who, about, why in said:
        if not re.search(r'(?:한|두|[12])\s?(?:줄|곳|문장|마디|군데|번)\s?(?:뿐|만\s?(?:있|적|나)|밖에)', str(why or '')):
            continue
        for w in sorted({w for w in cores(about) if len(w) > 3}, key=len, reverse=True)[:1]:
            hits = [f'[{s}/{i}] {around(part.text, w)}' for x in table['사업'] if x.get('범위') for s, lo, hi in spans(x['범위']) for i, p in enumerate(book.tops(s)[lo:hi], lo) for part in passages(p) if w in squeeze(part.text)[0]]
            if len(hits) > 2:
                out.append(f"{who}: 계획서에 한두 줄뿐이라고 적었는데 '{w}'이(가) 부서 계획 {len(hits)}곳에 나옵니다. 이미 있는 표나 사업이 아닌지 보세요. {' / '.join(hits[:3])}")
    return out


def works(s):
    """글에 나오는 교육·연수·검사·협의회의 (알맹이, 종류)"""
    words, out = [re.sub(ENDING, '', w) for w in re.findall(r'[가-힣A-Za-z·]+', s)], []
    for n, w in enumerate(words):
        core = words[n-1] if n and re.fullmatch(KIND, w) else re.sub(f'({KIND})$', '', w)
        if core != w and re.fullmatch('예방|안전|인식|인식개선|실천|이해', core) and (k := n-1-bool(re.fullmatch(KIND, w))) >= 0 and not COMMON.match(words[k]) and not re.search('하고|하여|하는|한다|한$', words[k]):
            core = f'{words[k]} {core}'          # '성희롱 예방교육'과 '성매매 예방교육'은 다른 교육이다
        if core != w and len(core) > 1 and not COMMON.match(core) and not GENERIC.search(core):
            out.append((core, w if re.fullmatch(KIND, w) else w[len(core):]))
    return list(dict.fromkeys(out))


AIMED = {'교직원': '교직원|교원|교사|직원', '학생': '학생|(?<!\\d)[1-6]\\s?학년|어린이', '학부모': '학부모|보호자'}


def aimed(s):
    """글에 적힌 대상"""
    return {who for who, look in AIMED.items() if re.search(look, s)}


WHOM = re.compile('학부모|교직원|교원|교사|학생|지도자|선수|운동부|학교장|강사|운영위원|[1-6]학년')


def repeated(table, book):
    """새로 넣는 교육·연수·검사가 다른 사업에 이미 있는 것. 횟수와 맡은 부서가 어긋나기 쉽다. book은 고치기 전의 문서다."""
    new = {}
    for n, r in called(table, '고침'):
        if r.get('작업') in WRITES and r.get('갈래') not in ('오류', '옮김', '이름'):
            old = squeeze(r.get('지금') or '')[0]
            for core, kind in works(new_text(r)):
                if squeeze(core)[0] not in old:
                    new.setdefault((r.get('사업'), core, kind), (n, r))
    if not new:
        return []
    found = defaultdict(dict)
    looks = {(core, kind): re.compile(r'\s*'.join(map(re.escape, core.split()))+r'\s*'+('(?:교육|연수)' if kind in ('교육', '연수') else kind)) for _, core, kind in new}
    for x in table['사업']:
        for s, lo, hi in spans(x['범위']) if x.get('범위') else ():
            for i, p in enumerate(book.tops(s)[lo:hi], lo):
                for part in passages(p):
                    for k, look_ in looks.items():
                        if k[0].split()[0] in part.text and look_.search(part.text):
                            found[k].setdefault(x['번호'] or x['이름'], []).append((x, s, i, p, part))
    out = []
    for (mine, core, kind), (n, r) in new.items():
        there, who = found[core, kind], set(WHOM.findall(new_text(r)))
        if 0 < len(there) <= 3 and mine not in there:
            best = [max(some, key=lambda h: (len(who & set(WHOM.findall(h[-1].text))), bool(AMOUNT.search(h[-1].text)))) for some in there.values()]          # 그 사업의 여러 줄 가운데 대상이 같고 횟수가 적힌 줄
            out.append(f"      고침 {n}: \"{around(new_text(r), core, 30)}\" ↔ "+' / '.join(f"{x['부서']} {x['번호'] if x['부서'] not in x['번호'] else x['번호'].removeprefix(x['부서']).strip()} [{where_is(s, i, p, part.para)}] {around(part.text, core, 26)}" for x, s, i, p, part in best))
    return [f"새로 넣는 교육·연수·검사가 다른 사업에 이미 있는 것 {len(out)}건. 같은 일이면 한쪽에만 두고, 둘 다 두면 횟수와 대상을 맞추세요.\n"+'\n'.join(out[:20])] if out else []


DUTY = re.compile(r'(\d+)\s*(시간|차시|회)\s*이상|(?:연|매년|학기별?|학기당|분기별?|월)\s*(\d+)\s*(회|시간|차시)')


def subjects(s):
    """글이 말하는 교육·연수·검사. (범교과 주제, 그 밖의 이름). '아동학대 예방교육'은 주제로, '특수교육 연수'는 이름으로 본다."""
    return topics(s) | ({'안전교육'} if re.search(r'안전\s?교육', s) else set()), {squeeze(core+kind)[0] for core, kind in works(s)}


def dues_in(s, shape=DUTY):
    """글에 적힌 의무를 (범교과 주제, 그 밖의 이름, '4시간')으로. 한 줄에 '아동학대 예방교육(연 4시간)과 장애이해교육(연 2시간)'처럼 둘을 적었으면 저마다의 이름에 잇는다."""
    found, at, out = list(shape.finditer(s)), 0, []
    if len(found) < 2:
        return [(*subjects(s), ''.join(w for w in m.groups() if w)) for m in found]
    gaps = [s[a.end():b.start()] for a, b in zip(found, found[1:])]+[s[found[-1].end():]]
    ahead = not any(subjects(s[:found[0].start()])) and all(any(subjects(g)) for g in gaps)          # '학기별 1회 이상 학교폭력 예방교육과 연 4시간 이상 아동학대 예방교육'. 수를 이름 앞에 적은 줄
    for n, m in enumerate(found):
        about = subjects(gaps[n]) if ahead else subjects(s[at:m.start()])
        if not any(about):          # '학기별 1회 이상, 연 4시간 이상'의 뒤엣것은 앞의 이름을, '연 1회 1시간 이상 ○○교육'처럼 이름보다 먼저 적은 수는 뒤의 이름을 따른다
            about = out[-1][:2] if out and any(out[-1][:2]) else next((w for gap in gaps[n:] if any(w := subjects(gap))), about)
        out.append((*about, ''.join(w for w in m.groups() if w)))
        at = m.end()
    return out


TIMES = re.compile(r'(\d+)\s*(시간|차시|회)')
ALIKE = {'약물', '마약'}, {'자살', '생명존중'}          # 이름만 다르게 적는 같은 의무


SAFETY = {'안전교육'}


def alike(about, names, also, others):
    """두 글이 같은 의무를 말하나. '교통안전교육'과 '재난안전교육'은 안전교육이라는 말만 같다."""
    same = (about | names) & (also | others)
    return bool(same) and not (same == SAFETY and names-SAFETY and others-SAFETY)


def vanished_duties(cut, rows, book, plan=None, origin=None):
    """지우거나 바꾸면서 문서에서 사라지는 의무 시간과 횟수. (매듭짓지 않은 것, '남는자리'나 까닭을 적은 것). origin은 {최상위 문단: 고치기 전의 (구역, 차례)}다. cut은 {고침 순번: [(지울 글, 그 글이 든 줄)]}, book은 고침을 모두 넣어 본 문서, plan은 시수표의 {주제: [(줄, 적힌 수들)]}다."""
    def parts(s):
        return re.split(r'[\n•▪※]|(?:^|\s)·\s|(?<=다)\.(?!\s*\()', s)

    def bits(words):          # 이름에서 '예방교육'처럼 어디에나 붙는 말을 뺀 두 글자 토막
        return {w[k:k+2] for name in words for w in re.split('교육|연수|예방|이해|인식|안전|활동|운영', name) for k in range(len(w)-1)}

    claims, out, swapped = [], {}, []
    for n, r in rows:
        made = [due for part in parts(new_text(r)) for due in dues_in(part)]
        before = [a or b for old, _ in cut.get(n, ()) for part in parts(old) for a, b, _ in dues_in(part)]
        fresh = [(a, b, v) for a, b, v in made if not any((a | b) & was for was in before)]          # 새 글에만 있는 이름의 의무. 횟수만 바꾼 의무는 넣지 않는다
        for old, line in cut.get(n, ()):
            for part in parts(old):
                for about, names, v in dues_in(part):
                    mine = about or names
                    if made and (not mine or any(alike(about, names, a, b) and not (aimed(part) and (who := aimed(new_text(r))) and not aimed(part) & who) for a, b, _ in made)):          # 15시간을 17시간으로 고친 것이나 시간 칸만 고친 것은 사라진 것이 아니다
                        continue
                    mark, twin = bits(about | names), [t for t in fresh if t[2] == v and any(about | t[0] <= same for same in ALIKE if about and t[0])]
                    if some := twin or [t for t in fresh if t[2] == v and not (about and t[0])]:          # 이름을 바꿔 적은 것이다. 둘 다 정해 둔 주제면 '약물'을 '도박'으로 갈아 끼운 것이다
                        fresh.remove(new := max(some, key=lambda t: len(mark & bits(t[0] | t[1]))))
                        if not twin and new[0] | new[1] and not mark & bits(new[0] | new[1]):
                            swapped.append((n, mine, v, new[0] | new[1]))
                        continue
                    claims.append((n, part.strip() if mine else line, v, *((about, names) if mine else subjects(line))))
    held_ = [(a | b, v, squeeze(said)[0], aimed(said)) for _, said, _ in units(book) for a, b, v in dues_in(said, TIMES)] if claims or swapped else []

    def kept(w, v, loose=False, who=frozenset()):          # loose면 띄어쓰기만 다르게 옮겨 적은 것도 본다. 정해 둔 주제 이름은 한 줄에 다른 주제와 함께 나오기도 해 그렇게 보지 않는다. who는 지운 글의 대상. 학생의 교육이 남았다고 교직원의 의무가 남은 것은 아니다
        core = m[1] if (m := re.fullmatch('(.+)안전(?:교육)?', squeeze(w)[0])) else ''          # '교통안전교육'은 '안전교육(교통, 재난)'으로 적기도 한다
        return any(v == have and not (who and whom and not who & whom) and (w in names or loose and len(squeeze(w)[0]) > 2 and squeeze(w)[0] in said or core and core in said and '안전' in said) for names, have, said, whom in held_) or any(int(re.match(r'\d+', v)[0]) in map(int, have) for _, have in (plan or {}).get(w, ()) if not v.endswith('회'))

    for n, line, v, about, names in claims:
        who, own_ = aimed(line), names-SAFETY if about == SAFETY else set()          # 안전교육은 이름이 저마다 달라 이름으로 찾는다
        lost = [w for w in sorted(about) if not kept(w, v, who=who)] if about and not own_ else sorted(own_ or names) if (own_ or names) and not any(kept(w, v, True, who) for w in own_ or names) else []
        if lost:
            out.setdefault((n, line), []).append(v)
    given, tops = {n: r for n, r in rows}, {at: p for p, at in (origin or {}).items()}

    def standing(p):          # 그 문단과, 이번에 그 뒤에 새로 넣은 글
        said, q = [text(p)], p.getnext()
        while q is not None and q not in (origin or {}):
            said, q = [*said, text(q)], q.getnext()
        return ' '.join(said)

    def settled(n, some):          # 그 수가 정말 있는 자리를 댔거나, 이제 의무가 아니라고 적었다
        why, at = squeeze(str(given[n].get('왜') or ''))[0], re.findall(r'(\d+)/(\d+)', str(given[n].get('남는자리') or ''))
        there = [squeeze(standing(tops[int(s), int(i)]))[0] for s, i in at if (int(s), int(i)) in tops and any(tops[int(s), int(i)] is q for q in book.tops(int(s)))]
        return all(any(re.search(rf"(?<!\d){re.escape(re.sub('이상$', '', w))}", s) for s in there) or re.sub('이상$', '', w) in why and re.search('의무가?아니|의무에서빠|없어진의무|폐지|더는', why) for w in some)

    told = {k: v for k, v in out.items() if settled(k[0], v)}

    def listed(some, what):
        return [f"{what} {len(some)}건.\n"+'\n'.join(f"      고침 {n}: {', '.join(v)} ← {line[:90]}" for (n, line), v in list(some.items())[:15])] if some else []

    return (listed({k: v for k, v in out.items() if k not in told}, "지우거나 바꾸면서 의무 시간이나 횟수가 문서에서 사라집니다. 남는 사업에 옮겨 적으세요. 이미 다른 자리에 있으면 그 고침의 '남는자리'에 주소(3/25#0:1,2)를 적으세요. 그 수가 거기 있는지 도구가 봅니다. 이제 의무가 아니면 '왜'에 그 수와 함께 '의무가 아니다'라고 적으세요."),
            listed(told, "의무 시간이나 횟수를 빼면서 남는 자리나 까닭을 적은 것. 대상까지 같은지 보세요.")+(
                [f"같은 횟수를 두고 이름이 전혀 다르게 바뀐 교육이나 연수 {len(other)}건. 이름만 바꾼 것인지, 하나를 빼고 다른 것을 넣은 것인지 보세요.\n"+'\n'.join(other[:15])] if (
                    other := [f"      고침 {n}: {', '.join(sorted(was))} {v} → {', '.join(sorted(new))}" for n, was, v, new in swapped if not any(kept(w, v, True) for w in was)]) else []))


def must_or_may(rows):
    """원문은 권장인데 필수라고 적은 것"""
    out = [str(n) for n, r in rows if '권장' in str(r.get('원문') or '') and not re.search('의무|필수', str(r.get('원문') or ''))
           and re.search('의무|필수|반드시|해야 (?:한다|합니다)', f"{new_text(r)} {'' if '권장' in str(r.get('왜') or '') else r.get('왜') or ''}")]          # '의무로 적었는데 올해는 권장이다'라는 까닭은 맞게 읽은 것이다
    return [f"원문에는 '권장'이라고 했는데 의무나 필수로 적은 고침: {', '.join(out[:20])}. 원문대로 적으세요."] if out else []


def cut_quotes(rows, pages):
    """문장 중간에서 끊긴 근거. 부서가 그 줄만 읽으면 무엇을 하라는지 모른다."""
    items, out = [(n, s, *squeeze(s)) for n, s in getattr(pages, 'items', [])], []
    for n, r in rows:
        quote = squeeze(str(r.get('원문') or ''))[0]
        if len(quote) < 10 or not re.fullmatch(r'\d+', str(r.get('쪽') or '').strip()):
            continue
        for page, whole, line, at in items:
            k = line.find(quote)
            if page != int(r['쪽']) or k < 0 or k+len(quote) >= len(line):
                continue
            end, after = at[k+len(quote)-1], line[k+len(quote)]
            word = re.search(r'\S*$', whole[:end+1])[0]
            if at[k+len(quote)] == end+1 and re.match('[가-힣]', after) or re.search(r'(?:및|[가-힣](?:와|과|의|을|를|에|로|한|하는|위해|위한|따른|대한|통한)|[·,])$', word):
                out.append(f"      고침 {n}: '…{str(r['원문'])[-24:]}' 뒤에 '{whole[end+1:end+31].strip()}'이(가) 이어집니다.")
            break
    return [f"문장 중간에서 끊긴 근거 {len(out)}건. 부서가 무엇을 하라는 말인지 알 수 있게 끝까지 옮기세요.\n"+'\n'.join(out[:15])] if out else []


def twin_rows(table, book):
    """고칠 표의 줄과 똑같은 줄이 다른 표에도 있는데 그쪽은 고치지 않는 것. 앞장과 부서 계획에 같은 시수표나 예산표가 두 번 실리기도 한다. book은 고치기 전의 문서다."""
    seats, line_at, touched = defaultdict(list), {}, set()
    for s in sorted(book.sections):
        for i, p in enumerate(book.tops(s)):
            for n, tbl in tables_of(p).items():          # 표 안의 표까지
                grid = defaultdict(list)
                for (r, _), tc in cells_of(tbl).items():
                    grid[r].append(squeeze(cell_text(tc, ''))[0])
                for r, cells in grid.items():
                    if sum(map(bool, cells)) >= 3 and len(''.join(cells)) >= 10 and any(re.search(r'\d', c) for c in cells):
                        line_at[f'{s}/{i}#{n}:{r}'] = key = '|'.join(cells)
                        seats[key].append(f'{s}/{i}#{n}:{r}')
    for _, r in called(table, '고침'):
        if r.get('작업') in ('칸', '바꾸기', '행 지우기', '지우기', '모두 바꾸기'):
            touched |= {at.split(',')[0] if '#' in at else at for at in re.findall(r'\d+/\d+(?:#[\d.]+:\d+(?:,\d+)?)?', str(r.get('위치') or ''))}
    out = []
    for n, r in called(table, '고침'):
        at = str(r.get('위치') or '').split(',')[0]
        if r.get('작업') in ('칸', '바꾸기') and r.get('갈래') != '옮김' and (key := line_at.get(at)):
            if rest := [w for w in seats[key] if w != at and w not in touched and w.split('#')[0] not in touched]:
                out.append(f"      고침 {n} [{at}] = {', '.join(f'[{w}]' for w in rest[:4])}  {key.replace('|', ' | ')[:80]}")
    return [f"고치는 줄과 똑같은 줄이 다른 표에도 있는 것 {len(out)}건. 같은 표가 두 곳에 실린 것이면 함께 고치세요.\n"+'\n'.join(dict.fromkeys(out[:15]))] if out else []


def notes_in_text(rows):
    """계획서 본문에 들어갈 글인데 부서에 부탁하는 말인 것"""
    out = [f"{n}('{m[0]}')" for n, r in rows if r.get('작업') in WRITES and (m := re.search(r'(?:담당|부서|담임)(?:자|교사|에서|선생님)?(?:이|가|은|는)?\s*(?:적는다|적습니다|적어 |채운다|채웁니다|기입)|(?:추후|나중에)\s*(?:기입|작성|적)|작성 ?요망|확인 ?필요', new_text(r)))]
    return [f"부서에 부탁하는 말이 계획서 본문에 들어가는 고침: {', '.join(out[:15])}. 칸은 비워 두고 '메모'로 물으세요."] if out else []


def splits_pair(rows, book):
    """'학생 : …', '교직원 : …'처럼 짝을 이루는 두 줄 사이에 다른 꼴의 글을 넣는 것. book은 고치기 전의 문서다."""
    label, out = re.compile(r'\s*([^\w\s]?)\s*([가-힣·]{2,8})\s*[:：]'), []
    for n, r in rows:
        at = str(r.get('위치') or '')
        if r.get('작업') != '넣기' or not re.fullmatch(r'\d+/\d+', at):
            continue
        s, i = map(int, at.split('/'))
        tops = book.tops(s) if s in book.sections else []
        after = next((own_text(p) for p in tops[i+1:i+4] if own_text(p)), '') if i < len(tops) else ''
        a, b, c = label.match(own_text(tops[i])) if i < len(tops) else None, label.match(after), label.match(new_text(r))
        if a and b and a[1] == b[1] and a[2] != b[2] and not (c and c[1] == a[1]):
            out.append(f"      고침 {n}: '{a[0].strip()}' 줄과 '{b[0].strip()}' 줄 사이에 \"{new_text(r)[:40]}\"")
    return [f"짝을 이루는 두 줄 사이에 다른 글을 넣는 것 {len(out)}건. 두 줄 뒤로 옮기세요.\n"+'\n'.join(out[:10])] if out else []


def look(table, book, rows, said, origin, record, pages, where, counts, others, was_at=None):
    """살펴볼 것에 더할 줄. book과 record는 고침을 모두 넣어 본 문서와 기록이다."""
    done = {r.get('순번'): r.get('앞뒤') for r in record.get('고침', [])}
    programs = {x['번호'] or x['이름']: x for x in record.get('사업', [])}
    asks = [' '.join(str(v) for v in q.values()) for q in table.get('정할것', [])]
    home = {k: x['부서'] for k, x in programs.items()}
    settled = {c['무엇'].split('에 거의 같은 줄')[0] for c in table.get('살필것', []) if re.match(r'\s*(?:두기|메모|정할)', str(c.get('결정', '')))}          # 까닭을 적어 매듭지은 짝은 검사 때마다 다시 보이지 않는다. '고침'으로 닫았는데 아직 같은 줄이 남은 것은 보인다
    return (closed(table)+kept_twins(table)+idle_answers(table, book, programs)+odd_counts(rows)+other_counts(rows, book, was_at)+after_budget(table, rows, {at: p for p, at in origin.items()})+sourced(rows, said)+lopsided(counts, asks)+dropped(rows)
            + scaled(rows)+unpaged(rows, called(table, '정할것'))+old_years(rows, book)+valueless(rows)+must_or_may(rows)+cut_quotes(rows, pages)+notes_in_text(rows)+contained([(n, {'앞뒤': done.get(n)}) for n, _ in rows])+held(table, rows)+misplaced(rows, pages)+asked_twice(table, rows)+[s for s in told_echoes(echoes(book, record.get('사업', [])), home) if s.split('에 거의 같은 줄')[0] not in settled]+uncovered(table, record, book)+ours(record, origin, char_heights(book.head))
            + leftovers([(n, {**r, '앞뒤': done.get(n)}) for n, r in rows], book, programs, origin)+only_line(table, book))
