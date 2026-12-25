"""실제 계획서와 실제 한글로 하는 시험. 가짜 문서로는 한글이 꺼지는 문제를 찾을 수 없다.

  python tests/real_hangul.py 계획서.hwpx --range 2/87-2/2950 --map 부서=1 묶음제목=4 사업=5
임시 폴더에서 사업을 무작위로 옮기고, 새 부서와 새 사업을 만들고, 고침 작업을 종류마다 무작위로 넣은 다음
전체 문서와 부서 파일을 한글로 열고 저장해 본다. 계획서는 고치지 않는다.
"""
import argparse
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
import json
from pathlib import Path
import random
import re
import subprocess
import sys
import tempfile

sys.path.insert(0, str(Path(__file__).parents[1]/'scripts'))
import apply
import hwp
from hwpx import P, Book, Problem, cells_of, cli, outer_tables, own_text, passages, spans, text
import outline


def make_changes(book, t, rnd):
    names = [d['이름'] for d in t['부서']]
    if names:
        t['부서'].append({'이름': '새시험부', '표지': spans(t['부서'][0]['범위'])[0][:2], '뒤에': names[0]})
        t['부서'][-1]['표지'] = '{}/{}'.format(*t['부서'][-1]['표지'])
    else:                                              # 부서 표지가 없는 계획서: 부서를 못 읽은 사업은 세 부서로 나눠 본다
        for n, x in enumerate(t['사업']):
            x['부서'] = x['부서'] or f'시험{n % 3+1}부'
        names = list(dict.fromkeys(x['부서'] for x in t['사업']))
    for x in rnd.sample(t['사업'], min(8, len(t['사업']))):
        x['새부서'] = rnd.choice([n for n in names+(['새시험부'] if t['부서'] else []) if n != x['부서']])
    like = next(x for x in rnd.sample(t['사업'], len(t['사업'])) if ',' not in x['범위'])
    sec, lo, hi = spans(like['범위'])[0]
    top = book.tops(sec)[lo]
    holes = [tc for tbl in outer_tables(top)[-1:] for tc in cells_of(tbl).values()] or list(top.iter(P+'drawText'))       # 표 제목이나 글상자 제목
    title = ' | '.join(['새 사업 시험']*max(1, sum(bool(text(h).strip()) for h in holes)))
    lines = [i for i in range(lo+1, hi) if len(own_text(book.tops(sec)[i])) > 8 and not outer_tables(book.tops(sec)[i])][:4]
    t['사업'].append({'번호': '시험', '이름': '새 사업 시험', '부서': like['부서'], '범위': ''})
    t['고침'].append({'사업': '시험', '작업': '새 사업', '위치': f'{sec}/{hi-1}',
                    '본문': [[f'{sec}/{lo}', title]]+[[f'{sec}/{i}', '새 사업에 넣은 시험 문장이다.'] for i in lines]})
    real = [x for x in t['사업'] if x['범위']]
    for x in rnd.sample(real, min(12, len(real))):
        sec, lo, hi = spans(x['범위'])[0]
        rows = [(i, p) for i, p in enumerate(book.tops(sec)[lo:hi], lo)]
        words = [(i, own_text(p)) for i, p in rows if 12 <= len(own_text(p)) <= 60]
        if words:
            i, s = rnd.choice(words)
            t['고침'].append({'작업': '넣기', '위치': f'{sec}/{i}', '바꿀': '시험으로 넣은 문장이다.\n두 번째 문장도 넣는다.'})
            last = s.split()[-1]
            if s.count(last) == 1 and len(last) > 2:
                t['고침'].append({'작업': '바꾸기', '위치': f'{sec}/{i}', '지금': last, '바꿀': '길게 늘여 쓴 시험 문장으로 바꾼다. '*3})
        common = Counter(w for i, p in rows for w in re.findall('[가-힣]{3,6}', text(p))).most_common(1)
        if common and rnd.random() < .4:
            t['고침'].append({'작업': '모두 바꾸기', '위치': x['범위'], '지금': common[0][0], '바꿀': '시험용이름'})
        # 글이 든 본문 문단과 표를 골라 나머지 작업을 하나씩 넣어 본다. 자리가 맞지 않는 것은 main()이 뺀다.
        body = [i for i, p in rows[1:-1] if own_text(p)]
        if len(body) > 3:
            a, b, c, d = rnd.sample(body, 4)
            t['고침'] += rnd.sample([{'작업': '지우기', '위치': f'{sec}/{a}'}, {'작업': '옮기기', '위치': f'{sec}/{b}', '뒤에': f'{sec}/{c}'},
                                   {'작업': '베끼기', '위치': f'{sec}/{d}', '뒤에': f'{sec}/{c}'}], 2)
        for i, p in rows:
            for n, tbl in enumerate(outer_tables(p)):
                at, grid = f'{sec}/{i}#{n}', cells_of(tbl)
                last = max((r for r, _ in grid), default=0)
                own = [c for (r, c), tc in grid.items() if r == last]
                if last >= 2 and own and rnd.random() < .5:
                    t['고침'].append({'작업': '행 넣기', '위치': f'{at}:{last}', '바꿀': ' | '.join('시험' for _ in own)})
                if last >= 3 and rnd.random() < .3:
                    t['고침'].append({'작업': '행 지우기', '위치': f'{at}:{rnd.randint(1, last-1)}'})
                for (r, c), tc in rnd.sample(sorted(grid.items(), key=lambda g: g[0]), min(3, len(grid))):
                    words = [part.text.strip() for part in passages(tc) if len(part.text.strip()) > 3]
                    work = rnd.choice(['메모', '메모', '칸', '넣기', '바꾸기'])        # 표 칸의 메모는 한글이 문서를 끊어 읽던 자리다
                    if words or work in ('칸', '넣기'):
                        t['고침'].append({'작업': work, '위치': f'{at}:{r},{c}', '지금': rnd.choice(words or ['']), '바꿀': '시험으로 적은 글이다.'})


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('book', type=Path)
    ap.add_argument('--map', nargs='+', required=True)
    ap.add_argument('--range')
    ap.add_argument('--seed', type=int, default=1)
    a = ap.parse_args()
    rnd, book = random.Random(a.seed), Book(a.book)
    t, _ = outline.parse_map(book, outline.shapes(book, a.range)[0], a.map, None, a.range)
    make_changes(book, t, rnd)
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        tmp = Path(tmp)
        for _ in range(3):      # 무작위로 고른 자리가 맞지 않으면 그 작업만 빼고 다시 한다
            _, failed, _ = apply.apply(Book(a.book), json.loads(json.dumps(t)), True)
            t['고침'] = [r for r in t['고침'] if r not in [f for f, _ in failed]]
            if not failed:
                break
        (tmp/'표.json').write_text(json.dumps(t, ensure_ascii=False), encoding='utf-8')
        apply.main([str(a.book), str(tmp/'표.json'), str(tmp/'결과.hwpx'), '--all'])
        # 전체 문서와 부서 파일은 서로 상관이 없으므로 두 갈래로 동시에 본다.
        whole, parts, fixed = str(tmp/'결과.hwpx'), str(tmp/'부서'), str(tmp/'맞춤.hwpx')
        with ThreadPoolExecutor(2) as pool:
            for log in pool.map(chain, [
                    [('hwp', 'fit', whole, fixed, '--before', str(a.book)), ('hwp', 'check', fixed, '--before', str(a.book))],
                    [('split', whole, parts), ('hwp', 'check', parts)]]):
                print(log)


def chain(steps):
    """도구를 차례로 돌린다. 하나라도 걸리면 멈춘다."""
    out = []
    for name, *rest in steps:
        r = subprocess.run([sys.executable, '-X', 'utf8', str(Path(hwp.__file__).with_name(name+'.py')), *rest],
                           capture_output=True, encoding='utf-8')
        out.append((r.stdout+r.stderr).rstrip())
        if r.returncode:
            raise Problem('\n'.join(out))
    return '\n'.join(out)


if __name__ == '__main__':
    cli(main)
