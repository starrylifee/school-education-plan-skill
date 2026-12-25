"""학사일정 계산기 엑셀로 '주별 수업 시수표'를 다시 짠다. 주 수가 달라져도 행과 월 병합을 새로 만든다.

  python weekly.py 계획서.hwpx 결과.hwpx 학사일정.xlsx 시수표.json     (예시는 examples/시수표.json)

엑셀 주별 시트의 열: 학기 | 월 | 주 | 기간(m.d. ~ m.d.) | 수업일 | 학년별 시수 | 주요 일정. 합계 행은 '1학기 계' 꼴.
날짜 칸이 월~토 6칸이고 학년마다 일수와 시수 두 칸이 있는 표를 다시 짠다. 쉬는 날은 작년 표의 토요일 칸 모양으로 표시한다.
달력으로 센 수업일이 엑셀과 다르거나 빠진 주가 있으면 멈춘다. 합계 칸의 계산식은 남기고 값만 고친다.
"""
import argparse
from collections import Counter
import copy
import datetime as dt
from itertools import groupby

from hwpx import P, Book, Problem, cell_text, cli, load_json, load_workbook, new_path, resolve, set_cell

DATE = dt.date.fromisoformat


def read_weeks(path, cfg):
    start, end, grades = DATE(cfg['start']), DATE(cfg['end']), cfg.get('grades', 6)
    off = {DATE(d) for d in cfg['off']}
    breaks = [(DATE(a), DATE(b)) for a, b in cfg['vacations']]

    def school(d):
        return d.weekday() < 5 and start <= d <= end and d not in off and not any(a <= d <= b for a, b in breaks)

    weeks, totals, sem = {1: [], 2: []}, {}, 1
    for r in load_workbook(path, data_only=True)[cfg['sheet']].iter_rows(min_row=cfg.get('first_row', 4), values_only=True):
        if r[0] and str(r[0]).endswith('계'):
            totals[str(r[0])] = r[4], list(r[5:5+grades])
            continue
        if not r[3]:
            continue
        sem = 2 if r[0] == '2학기' else sem
        m, d = map(int, str(r[3]).split('~')[0].strip(' .').split('.'))
        monday = dt.date(start.year+(sem == 2 and m < start.month), m, d)
        weeks[sem].append(dict(month=int(str(r[1]).rstrip('월')), no=r[2], monday=monday, days=r[4],
                               hours=list(r[5:5+grades]), event=r[5+grades] or ''))
    for z in cfg.get('zero_weeks', []):
        weeks[z['sem']].append(dict(month=z['month'], no='', monday=DATE(z['mon']), days=0, hours=[0]*grades, event=z['ev']))
    for s, rows in weeks.items():
        rows.sort(key=lambda w: w['monday'])
        for w in rows:
            n = sum(school(w['monday']+dt.timedelta(i)) for i in range(5))
            if n != w['days']:
                raise Problem(f"{w['monday']:%m.%d.} 주의 수업일이 달력으로는 {n}일, 엑셀에는 {w['days']}일입니다. off와 vacations를 확인하세요.")
        for a, b in zip(rows, rows[1:]):
            gap = (b['monday']-a['monday']).days
            lost = [a['monday']+dt.timedelta(n) for n in range(7, gap) if n % 7 < 5]
            if gap < 7 or any(not any(x <= d <= y for x, y in breaks) for d in lost):
                raise Problem(f"{s}학기 {a['monday']:%m.%d.} 다음 주가 빠졌습니다. 수업이 없는 주는 zero_weeks에 넣으세요.")
    second = DATE(cfg['sem2_start'])
    for t in cfg['tables']:
        a, b = (start, second-dt.timedelta(1)) if t['sem'] == 1 else (second, end)
        whole, read = sum(school(a+dt.timedelta(n)) for n in range((b-a).days+1)), sum(w['days'] for w in weeks[t['sem']])
        if whole != read:
            raise Problem(f"{t['sem']}학기 수업일이 달력으로는 {whole}일인데 엑셀의 주를 더하면 {read}일입니다. first_row와 첫 주, 마지막 주를 확인하세요.")
    return weeks, totals, school


def rebuild(tbl, t, cfg, weeks, totals, school):
    col, grades, sem = cfg['columns'], cfg.get('grades', 6), t['sem']
    end, second = DATE(cfg['end']), DATE(cfg['sem2_start'])
    trs, head = tbl.findall(P+'tr'), t.get('header_rows', 3)
    first, rest = copy.deepcopy(trs[t['tmpl_start']]), copy.deepcopy(trs[t['tmpl_cont']])
    total_rows = [trs[i] for i in t['total_rows']]
    known = {*range(col['day0'], col['day0']+6), *range(col['grade0'], col['grade0']+2*grades), col['week'], col['event']}
    have = {int(c.find(P+'cellAddr').get('colAddr')): c for c in rest.findall(P+'tc')}
    if known-set(have):
        raise Problem(f"{t['at']} 본보기 행에 {sorted(known-set(have))}열이 없습니다. 날짜는 월~토 6칸, 학년마다 일수와 시수 두 칸이 있는 표만 다시 짤 수 있습니다.")
    more = [n for n, c in have.items() if n not in known | {col['month'], col['month_days']} and cell_text(c)]
    if more:
        raise Problem(f"{t['at']} {more}열은 설정에 없어 본보기 행의 글이 모든 주에 들어갑니다. 이 표는 직접 고치세요.")

    def height(tr):
        return min((int(c.find(P+'cellSz').get('height')) for c in tr.findall(P+'tc')
                    if c.find(P+'cellSpan').get('rowSpan') == '1'), default=0)

    def cells(tr, r):
        for c in tr.findall(P+'tc'):
            c.find(P+'cellAddr').set('rowAddr', str(r))
        return {int(c.find(P+'cellAddr').get('colAddr')): c for c in tr.findall(P+'tc')}

    looks = [Counter() for _ in range(6)]
    for tr in trs[head:min(t['total_rows'])]:
        for c in tr.findall(P+'tc'):
            i = int(c.find(P+'cellAddr').get('colAddr'))-col['day0']
            if 0 <= i < 6:
                looks[i][c.get('borderFillIDRef'), next(c.iter(P+'run')).get('charPrIDRef')] += 1
    looks = [x.most_common(1)[0][0] for x in looks]      # 다섯은 수업하는 날, 마지막(토요일)은 쉬는 날 모양
    extra = trs[max(t['total_rows'])+1:]
    zones = [z for z in tbl.findall(P+'cellzoneList/'+P+'cellzone') if int(z.get('endRowAddr')) == len(trs)-1]
    top = int(tbl.find(P+'sz').get('height'))-sum(map(height, trs[head:]))
    for tr in trs[head:]:
        tbl.remove(tr)
    unit, r = height(rest), head
    weekdays = {s: [sum(school(w['monday']+dt.timedelta(i)) for w in weeks[s]) for i in range(5)] for s in (1, 2)}
    alone = {d.month for w in weeks[sem] for d in (w['monday']+dt.timedelta(i) for i in range(5)) if school(d)}-{w['month'] for w in weeks[sem]}
    if alone:
        raise Problem(f"{sorted(alone)}월에는 수업일이 있는데 그 달로 적힌 주가 없습니다. 엑셀에서 그 주의 월을 어느 달로 할지 정해 고치세요.")
    for month, group in groupby(weeks[sem], key=lambda w: w['month']):
        group = list(group)
        for k, w in enumerate(group):
            tr = copy.deepcopy(first if k == 0 else rest)
            tbl.append(tr)
            c = cells(tr, r)
            if k == 0:
                days = sum(school(w['monday']+dt.timedelta(i)) for w in weeks[sem] for i in range(5)
                           if (w['monday']+dt.timedelta(i)).month == month)
                for key, value in (('month', month), ('month_days', days)):
                    c[col[key]].find(P+'cellSpan').set('rowSpan', str(len(group)))
                    c[col[key]].find(P+'cellSz').set('height', str(unit*len(group)))
                    set_cell(c[col[key]], value)
            set_cell(c[col['week']], w['no'])
            for i in range(6):
                d = w['monday']+dt.timedelta(i)
                day, (fill, char) = c[col['day0']+i], looks[i if school(d) else 5]
                set_cell(day, '' if d > end or sem == 2 and d < second else d.day)
                day.set('borderFillIDRef', fill)
                for run in day.iter(P+'run'):
                    run.set('charPrIDRef', char)
            for g in range(grades):
                set_cell(c[col['grade0']+2*g], w['days'])
                set_cell(c[col['grade0']+2*g+1], w['hours'][g])
            set_cell(c[col['event']], w['event'])
            r += 1
    for tr, name in zip(total_rows, t['total_labels'], strict=True):
        if name not in totals:
            raise Problem(f"엑셀에 합계 행 '{name}'이(가) 없습니다. 있는 것 {', '.join(totals)}")
        tbl.append(tr)
        c, (days, hours) = cells(tr, r), totals[name]
        use = [1] if name.startswith('1') else [2] if name.startswith('2') else [1, 2]
        for i in range(6):
            set_cell(c[col['day0']+i], sum(weekdays[s][i] for s in use) if i < 5 else 0)
        for g in range(grades):
            set_cell(c[col['grade0']+2*g], days)
            set_cell(c[col['grade0']+2*g+1], f'{hours[g]:,}')
        if col['month_days'] in c and cell_text(c[col['month_days']]):
            set_cell(c[col['month_days']], days)
        if name not in cfg.get('notes', {}) and cell_text(c[col['event']]):
            print(f"확인 필요. '{name}' 행에 작년 글이 남았습니다. notes에 새 글을 적으세요. {cell_text(c[col['event']])}")
        if name in cfg.get('notes', {}):
            set_cell(c[col['event']], cfg['notes'][name])
        r += 1
    if extra:
        print(f'합계 행 아래 {len(extra)}행은 작년 숫자 그대로 두었습니다. 직접 고치세요.')
    for tr in extra:
        tbl.append(tr)
        cells(tr, r)
        r += 1
    for z in zones:
        z.set('endRowAddr', str(r-1))
    tbl.set('rowCnt', str(r))
    tbl.find(P+'sz').set('height', str(top+unit*len(weeks[sem])+sum(map(height, total_rows+extra))))
    return r


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    for name in ('src', 'out', 'xlsx', 'cfg'):
        ap.add_argument(name)
    a = ap.parse_args(argv)
    out, cfg, book = new_path(a.out), load_json(a.cfg), Book(a.src)
    weeks, totals, school = read_weeks(a.xlsx, cfg)
    for t in cfg['tables']:
        tbl = resolve(book, t['at'])[1]
        if tbl is None:
            raise Problem(f"표 주소를 3/25#0 꼴로 적으세요. {t['at']}")
        n = rebuild(tbl, t, cfg, weeks, totals, school)
        months = Counter((w['monday']+dt.timedelta(i)).month for w in weeks[t['sem']] for i in range(5)
                         if school(w['monday']+dt.timedelta(i)))
        print(f"{t['sem']}학기 표 {n}행. 월별 수업일 " + ' '.join(f'{m}월 {d}' for m, d in months.items()))
    book.save(out)
    print(f'{out.name} 저장. 다음은 hwp.py check로 확인합니다.')


if __name__ == '__main__':
    cli(main)
