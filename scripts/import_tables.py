"""학교평가서나 설문 보고서의 표를 계획서의 옛 표 자리에 통째로 가져온다.

  python import_tables.py 계획서.hwpx --list 평가서.hwpx               가져올 표의 번호와 첫 줄을 본다
  python import_tables.py 계획서.hwpx 결과.hwpx 가져오기.json

가져오기.json  {"글꼴": "굴림", "크기": 9, "줄간격": 130, "작업": [
    {"자리": "0/172#0", "문서": "평가서.hwpx", "표": 3},                        옛 표를 바꾼다
    {"뒤에": "0/172", "제목": "영역별 평가 결과", "모양": "0/171", "문서": "평가서.hwpx", "표": 4}]}   새 제목과 표를 넣는다
글꼴·크기·줄간격을 빼면 가져온 문서의 서식을 그대로 쓴다. 그림이 든 표는 그림까지 가져온다.
"""
import argparse
import copy
from pathlib import Path

from lxml import etree as ET

from hwpx import (H, HPF, P, Book, Problem, cell_text, cli, drop_lines, load_json, make_paragraph, new_path, outer_tables,
                  parse, resolve, ser)


class Source:
    """가져올 문서의 서식을 계획서 목록 맨 끝에 옮기고 번호를 다시 단다."""

    def __init__(self, path, book, style):
        self.src, self.book, self.style, self.maps = Book(path), book, style, {}
        self.tables = [t for s in sorted(self.src.sections) for p in self.src.tops(s) for t in outer_tables(p)]

    def lists(self, name):
        return tuple(b.head.find('.//'+H+name) for b in (self.src, self.book))

    def bring(self, kind, name, old, edit=None):
        """목록 하나에서 항목을 옮긴다. borderFill 번호만 1부터 시작한다."""
        if (kind, old) not in self.maps:
            mine, theirs = self.lists(name)
            item = copy.deepcopy(next(x for x in mine if x.get('id') == old))
            if edit:
                edit(item)
            item.set('id', str(len(theirs)+(kind in ('fill', 'BULLET', 'NUMBER'))))
            theirs.append(item)
            theirs.set('itemCnt', str(len(theirs)))
            self.maps[kind, old] = item.get('id')
        return self.maps[kind, old]

    def fill(self, old):
        def edit(item):
            for img in item.iter('{*}img'):
                img.set('binaryItemIDRef', self.picture(img.get('binaryItemIDRef')))
        return self.bring('fill', 'borderFills', old, edit)

    def font(self, item):
        ref = item.find(H+'fontRef')
        for group in self.book.head.iter(H+'fontface'):
            lang = group.get('lang').lower()
            want = self.style.get('글꼴') or next((f.get('face') for g in self.src.head.iter(H+'fontface')
                                                if g.get('lang').lower() == lang for f in g if f.get('id') == ref.get(lang)), '')
            hit = next((f for f in group if f.get('face') == want), None)
            if hit is None and lang == 'hangul' and self.style.get('글꼴'):
                raise Problem(f"계획서의 글꼴 목록에 '{want}'이(가) 없습니다. 계획서에서 쓰는 글꼴 이름을 적으세요.")
            if hit is None and want and not self.style.get('글꼴'):      # 계획서에 없는 글꼴은 목록 끝에 더한다
                hit = copy.deepcopy(next(f for g in self.src.head.iter(H+'fontface') if g.get('lang').lower() == lang
                                         for f in g if f.get('face') == want))
                hit.set('id', str(len(group)))
                group.append(hit)
                group.set('fontCnt', str(len(group)))
            ref.set(lang, hit.get('id') if hit is not None else '0')

    def char(self, old):
        def edit(item):
            self.font(item)
            if self.style.get('크기') and 950 <= int(item.get('height')) <= 1300:
                item.set('height', str(int(self.style['크기']*100)))
            if item.get('borderFillIDRef'):
                item.set('borderFillIDRef', self.fill(item.get('borderFillIDRef')))
        return self.bring('char', 'charProperties', old, edit)

    def para(self, old):
        def edit(item):
            item.set('tabPrIDRef', '0')
            for head in item.iter(H+'heading'):
                self.mark(head)
            for b in item.iter(H+'border'):
                b.set('borderFillIDRef', self.fill(b.get('borderFillIDRef')))
            for s in item.iter(H+'lineSpacing'):
                if self.style.get('줄간격') and s.get('type') == 'PERCENT':
                    s.set('value', str(min(int(s.get('value')), self.style['줄간격'])))
        return self.bring('para', 'paraProperties', old, edit)

    def mark(self, head):
        """칸 안의 자동 글머리표와 번호도 함께 옮긴다. 빼면 '•', '1.' 같은 표시가 말없이 사라진다."""
        kind = head.get('type')
        name = {'BULLET': 'bullets', 'NUMBER': 'numberings'}.get(kind)
        if not name or self.lists(name)[1] is None:
            head.attrib.update({'type': 'NONE', 'idRef': '0', 'level': '0'})
            return

        def edit(item):
            for h in item.iter(H+'paraHead'):
                if h.get('charPrIDRef', '4294967295') != '4294967295':
                    h.set('charPrIDRef', self.char(h.get('charPrIDRef')))
            for img in item.iter('{*}img'):
                if img.get('binaryItemIDRef'):
                    img.set('binaryItemIDRef', self.picture(img.get('binaryItemIDRef')))
        head.set('idRef', self.bring(kind, name, head.get('idRef'), edit))

    def picture(self, old):
        """그림 파일을 새 이름으로 함께 옮긴다. 번호만 옮기면 계획서의 엉뚱한 그림이 나온다."""
        if ('pic', old) not in self.maps:
            item = next(i for i in parse(self.src.data[HPF]).iter('{*}item') if i.get('id') == old)
            hpf = parse(self.book.data[HPF])
            used = {i.get('id') for i in hpf.iter('{*}item')}
            new = next(f'image{n}' for n in range(1, 10**5) if f'image{n}' not in used)
            made = copy.deepcopy(item)
            made.attrib.update({'id': new, 'href': f"BinData/{new}{Path(item.get('href')).suffix}"})
            hpf.find('.//{*}manifest').append(made)
            self.book.data[made.get('href')] = self.src.data[item.get('href')]
            self.book.data[HPF] = ser(hpf)
            self.maps['pic', old] = new
        return self.maps['pic', old]

    def table(self, n, new_id):
        if not 0 <= n < len(self.tables):
            raise Problem(f'{self.src.path.name}에는 표가 {len(self.tables)}개입니다. 번호 {n}을(를) 확인하세요.')
        t = copy.deepcopy(self.tables[n])
        for e in t.iter():
            if e.get('borderFillIDRef'):
                e.set('borderFillIDRef', self.fill(e.get('borderFillIDRef')))
            if e.get('charPrIDRef') and e.tag == P+'run':
                e.set('charPrIDRef', self.char(e.get('charPrIDRef')))
            if e.tag == P+'charPr' and e.get('prIDRef', '4294967295') != '4294967295':
                e.set('prIDRef', self.char(e.get('prIDRef')))
            if e.tag == P+'p':
                e.set('paraPrIDRef', self.para(e.get('paraPrIDRef', '0')))
                e.set('styleIDRef', '0')
            if e.get('binaryItemIDRef'):
                e.set('binaryItemIDRef', self.picture(e.get('binaryItemIDRef')))
        for q in t.iter(P+'p'):
            drop_lines(q)
        for tc in t.iter(P+'tc'):
            m, wide = tc.find(P+'cellMargin'), min(510, int(tc.find(P+'cellSz').get('width'))//12)
            if tc.get('hasMargin') != '1':
                m.attrib.update(next(tc.iterancestors(P+'tbl')).find(P+'inMargin').attrib)
                tc.set('hasMargin', '1')
            for side in ('left', 'right'):
                if int(m.get(side)) < min(200, wide):
                    m.set(side, str(wide))      # 여백이 없으면 글자가 칸 선에 붙는다. 좁은 칸은 조금만 넓힌다.
        t.set('id', str(new_id))
        return t


def plain(book, old):
    """표만 담을 문단 모양. 자동 번호와 들여쓰기를 뺀 사본을 목록 끝에 붙인다."""
    group = book.head.find('.//'+H+'paraProperties')
    item = copy.deepcopy(group[int(old)])
    item.set('id', str(len(group)))
    for head in item.iter(H+'heading'):
        head.attrib.update({'type': 'NONE', 'idRef': '0', 'level': '0'})
    for margin in item.iter(H+'margin'):
        for side in margin:
            side.set('value', '0')
    group.append(item)
    group.set('itemCnt', str(len(group)))
    return item.get('id')


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('src')
    ap.add_argument('rest', nargs='*')
    ap.add_argument('--list')
    a = ap.parse_args(argv)
    if a.list:
        src = Book(a.list)
        tables = [t for s in sorted(src.sections) for p in src.tops(s) for t in outer_tables(p)]
        for n, t in enumerate(tables):
            first = ' | '.join(cell_text(c, ' ')[:24] for c in t.find(P+'tr').findall(P+'tc'))
            print(f"{n}  {t.get('rowCnt')}행 {t.get('colCnt')}열{' 그림' if next(t.iter(P+'pic'), None) is not None else ''}  {first[:110]}")
        return
    if len(a.rest) != 2:
        raise Problem('쓰는 법은 python import_tables.py --help 로 보세요.')
    out, cfg, book = new_path(a.rest[0]), load_json(a.rest[1]), Book(a.src)
    home, sources = Path(a.rest[1]).parent, {}
    tops, tail = {s: book.tops(s) for s in book.sections}, {}
    for n, job in enumerate(cfg['작업']):
        path = home/job['문서']
        if job['문서'] not in sources:
            sources[job['문서']] = Source(path, book, cfg)
        t = sources[job['문서']].table(job['표'], 1900000001+n)
        if '자리' in job:
            _, old, _ = resolve(book, job['자리'], tops)
            if old is None:
                raise Problem(f"옛 표 주소를 0/172#0 꼴로 적으세요. {job['자리']}")
            owner = next(old.iterancestors(P+'p'))
            old.getparent().replace(old, t)
            drop_lines(owner)
        else:
            spot = resolve(book, job['뒤에'], tops)[0]
            holder = ET.Element(P+'p', dict(spot.attrib), id='0', pageBreak='0',
                                paraPrIDRef=plain(book, spot.get('paraPrIDRef', '0')))
            ET.SubElement(holder, P+'run', charPrIDRef='0').append(t)
            last = tail.get(spot, spot)
            last.addnext(holder)
            tail[spot] = holder
            if job.get('제목'):
                last.addnext(make_paragraph(resolve(book, job['모양'], tops)[0], job['제목'], None))
        print(f"{job.get('자리') or job['뒤에']} ← {job['문서']} {job['표']}번 표")
    book.save(out)
    print(f'{out.name} 저장. 칸 너비와 쪽 넘김은 그림으로 확인하세요.')


if __name__ == '__main__':
    cli(main)
