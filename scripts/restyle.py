"""글꼴·크기·줄 간격을 살펴보고, 정한 기준으로 맞춘다. 기준은 그 학교 문서에서 정한다.

  python restyle.py 계획서.hwpx                                     지금 서식의 비중을 보여 준다
  python restyle.py 계획서.hwpx 결과.hwpx --range 3/0-3/40 --font 굴림 --body 11 --table 9 --line 160 --table-line 130
제목(--keep pt 이상, 기본 14)과 글상자, 머리말은 건드리지 않는다. 표가 있는 한 쪽부터 시험한다.
제목 상자 안의 작은 글씨(번호, 부서, 담당)까지 지키려면 --keep 12처럼 낮춘다.
"""
import argparse
from collections import Counter
import copy

from hwpx import H, P, Book, Problem, cli, drop_lines, new_path, own_text, skipped, span


def survey(book):
    fonts = {f.get('id'): f.get('face') for g in book.head.iter(H+'fontface') if g.get('lang') == 'HANGUL' for f in g}
    chars = list(book.head.find('.//'+H+'charProperties'))
    paras = list(book.head.find('.//'+H+'paraProperties'))
    count = {k: Counter() for k in ('본문 글꼴', '본문 크기', '본문 줄 간격', '표 글꼴', '표 크기', '표 줄 간격')}
    for root in book.sections.values():
        for p in root.iter(P+'p'):
            if skipped(p) or not own_text(p):
                continue
            kind = '표' if any(a.tag == P+'tbl' for a in p.iterancestors()) else '본문'
            space = paras[int(p.get('paraPrIDRef', '0'))].find('.//'+H+'lineSpacing')
            for r in p.findall(P+'run'):
                n = sum(len(''.join(t.itertext())) for t in r.findall(P+'t'))
                c = chars[int(r.get('charPrIDRef', '0'))]
                count[kind+' 글꼴'][fonts.get(c.find(H+'fontRef').get('hangul'))] += n
                count[kind+' 크기'][f"{int(c.get('height'))/100:g}pt"] += n
                if space is not None:
                    count[kind+' 줄 간격'][space.get('value') + ('%' if space.get('type') == 'PERCENT' else '')] += n
    for k, v in count.items():
        total = sum(v.values()) or 1
        print(k, ' · '.join(f'{a} {b*100/total:.0f}%' for a, b in v.most_common(5)))


def restyle(book, a):
    ids = {}
    for group in book.head.iter(H+'fontface'):
        ids.update({group.get('lang').lower(): f.get('id') for f in group if f.get('face') == a.font})
    if 'hangul' not in ids:
        raise Problem(f"이 문서의 글꼴 목록에 '{a.font}'이(가) 없습니다. 인수 없이 실행해 쓰는 글꼴을 보세요.")
    chars, paras = book.head.find('.//'+H+'charProperties'), book.head.find('.//'+H+'paraProperties')
    made, changed = {}, 0

    def variant(group, old, key, edit):
        if (group, old, key) not in made:
            item = copy.deepcopy(group[int(old)])
            if not edit(item):
                made[group, old, key] = old
            else:
                item.set('id', str(len(group)))
                group.append(item)
                group.set('itemCnt', str(len(group)))
                made[group, old, key] = item.get('id')
        return made[group, old, key]

    sec, lo, hi = span(a.range)
    for top in book.tops(sec)[lo:hi]:
        for p in top.iter(P+'p'):
            if skipped(p) or any(x.tag == P+'drawText' for x in p.iterancestors()):
                continue
            table = any(x.tag == P+'tbl' for x in p.iterancestors())
            runs = [r for r in p.findall(P+'run') if any(''.join(t.itertext()).strip() for t in r.findall(P+'t'))]
            if not runs or any(int(chars[int(r.get('charPrIDRef', '0'))].get('height')) >= a.keep*100 for r in runs):
                continue
            size, line, before = (a.table, a.table_line, changed) if table else (a.body, a.line, changed)

            def letters(item):
                # 표의 작은 글씨는 키우지 않고, 본문은 기준과 비슷한 크기만 맞춘다. 일부러 다르게 쓴 글씨를 지킨다.
                ref, now, goal = item.find(H+'fontRef'), int(item.get('height')), int(size*100)
                goal = goal if (now > goal if table else abs(now-goal) <= 150) else now
                same = all(ref.get(k) == v for k, v in ids.items()) and now == goal
                for k, v in ids.items():
                    ref.set(k, v)
                item.set('height', str(goal))
                return not same

            def spacing(item):
                moved = False
                for s in item.iter(H+'lineSpacing'):
                    now = int(s.get('value'))
                    if s.get('type') == 'PERCENT' and (now > line if table else now != line):
                        s.set('value', str(line))
                        moved = True
                return moved

            for r in runs:
                new = variant(chars, r.get('charPrIDRef', '0'), (table, size), letters)
                changed += new != r.get('charPrIDRef', '0')
                r.set('charPrIDRef', new)
            new = variant(paras, p.get('paraPrIDRef', '0'), (table, line), spacing)
            changed += new != p.get('paraPrIDRef', '0')
            p.set('paraPrIDRef', new)
            if changed != before:
                drop_lines(p)
    if not changed:
        raise Problem('바뀐 곳이 없습니다. 범위와 기준을 확인하세요.')
    return changed


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src')
    ap.add_argument('out', nargs='?')
    ap.add_argument('--range')
    ap.add_argument('--font')
    for name in ('--body', '--table', '--keep'):
        ap.add_argument(name, type=float, default=14 if name == '--keep' else None)
    ap.add_argument('--line', type=int)
    ap.add_argument('--table-line', type=int)
    a = ap.parse_args(argv)
    book = Book(a.src)
    if not a.out:
        return survey(book)
    if not all((a.range, a.font, a.body, a.table, a.line, a.table_line)):
        raise Problem('--range --font --body --table --line --table-line을 모두 적으세요.')
    out = new_path(a.out)
    n = restyle(book, a)
    book.save(out)
    print(f'{n}곳의 서식을 맞춰 {out.name}에 저장했습니다. hwp.py check와 그림으로 확인하세요.')


if __name__ == '__main__':
    cli(main)
