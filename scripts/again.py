"""판정 파일을 고친 뒤, 합치기부터 부서 파일까지 한 번에 다시 한다. 걸리는 것이 있으면 거기서 멈춘다.

  python again.py 사업표.json 계획서.hwpx 주요업무.pdf --to v04                      확인받은 고침만 넣어 v04_반영, v04_칸맞춤, v04_부서파일을 만든다
  python again.py 사업표.json 계획서.hwpx 주요업무.pdf --to v04 --ok 고침301,고침302    선생님께 말로 들은 승인과 제외(--no)도 함께 적는다
  python again.py 사업표.json 계획서.hwpx 서울2027 --to 초안 --draft                선생님이 보시기 전에, 추천대로 모두 넣은 초안을 만든다. 사업표의 확인 칸은 비워 둔다
주요업무.pdf 자리에 '서울2027'이라고 적으면 스킬에 든 기준표를 쓴다.

하는 차례: 판정 합치기 → 사업표 검사와 엑셀 → 반영 → 칸과 쪽 맞추기 → 부서별 파일 → 열기·저장 확인. 저마다 table.py, apply.py, hwp.py, split.py를 부른다.
합치는 것은 사업표 곁의 '판정' 폴더에 든 JSON 모두와 '살필것.json'이다. 다른 곳에 있으면 --parts로 준다.

멈추는 때와 잇는 법
  확인이 빈 고침이나 짝이 어긋난 고침이 있을 때. 글을 고친 고침은 확인이 비워진다. 이번에 바뀌었거나 새로 생긴 것은 '--ok 전부'로도 승인되지 않으니, 선생님께 보이고 번호로 적는다.
  '네, 하던 대로 합시다'처럼 풀어 적으신 답을 읽고 맞췄다고 적지 않았을 때(초안도). 추천대로면 --ok 정할것3, 다르게 정하신 것이면 고침을 맞춘 다음 --sure 정할것3으로 적는다.
  쪽을 넘긴 사업이나 새로 생긴 빈 쪽이 남았을 때. 판정 파일을 고치고 --to에 새 이름을 준다.
  한글이 뜨지 않을 때. 부서 파일은 칸을 맞추기 전 것으로 '…_부서파일_칸맞춤전'에 만들어 둔다. 한글이 뜨면 같은 명령을 그대로 다시 한다.
  그대로 두기로 했으면 같은 명령에 --go를 붙인다. 짝이 어긋난 고침은 글이 사라지므로 --go로 넘어가지 않고, 선생님께 다시 여쭈어 그 번호를 --sure로 적어야 한다. 한글이 뜨지 않아 멈췄으면 같은 명령을 그대로 다시 한다. 이미 만든 파일 다음부터 이어 간다.
"""
import argparse
import glob
from pathlib import Path

import apply
import hwp
from hwpx import Problem, cli, load_json, load_table, save_json
import split
from standard import policy
import table


def judged(a, parts, sheet, step):
    """판정을 합치고 들은 확인을 적은 다음 검사한다. 선생님이 보신 적 없는 것이 섞여 있으면 멈춘다."""
    was = load_table(a.table)            # 합치기 전에 있던 줄. 선생님이 보셨을 수 있는 것은 이것뿐이다
    step(1, '판정 합치기')
    table.main([str(a.table), '--merge', *parts])
    t = load_table(a.table)
    t[table.UNSEEN] = table.unseen(t, table.lines_of(was), was.get(table.UNSEEN))
    save_json(a.table, t)            # 여기서 멈추더라도 다음에 '전부'가 휩쓸지 않게 남겨 둔다
    if a.ok or a.no:
        table.accept(t, a.ok, a.no)
        save_json(a.table, t)
    new, held = t[table.UNSEEN], t.get(table.HELD)
    step(2, '사업표 검사')            # 확인을 적은 다음에 만들어야 엑셀에 승인하신 것이 보인다
    table.main([str(a.table), a.book, a.policy, sheet])
    t = load_table(a.table)
    if a.sure:          # 어긋난 까닭은 검사하면서 읽은 자리의 글로 안다
        table.insist(t, a.sure)
    if held:            # 옆에 적으신 말은 선생님이 번호로 정하실 때까지 남긴다
        t[table.HELD] = held
    save_json(a.table, {**t, table.UNSEEN: new})
    waiting, odd = table.waiting(t), table.blocking(t)
    table.show('확인이 비어 있어 빠질 것', waiting, 60)
    table.show('짝이 어긋난 고침', odd)
    table.show('제외하신 것의 이름이 나오는 고침. 함께 뺄지 보세요', [s for s in table.after_refusal(t) if s not in odd])
    if odd:
        raise Problem("짝이 어긋난 채로 반영하면 위에 적은 대로 글이 사라지거나 두 번 나옵니다. 선생님께 보이고 '--ok 고침12'나 '--no 고침12'처럼 번호로 짝을 맞춘 다음 다시 하세요. "+table.AGAIN+' --go로는 넘어가지 않습니다.')
    clash = table.against(t)
    table.show(table.HEAR, clash)
    table.show('정하셨는데 바뀌는 것이 없는 물음', table.unwritten(t, True))
    if clash:
        raise Problem(f'풀어 적으신 답 {len(clash)}개를 맞춰 보았다고 적지 않았습니다. 이대로 반영하면 정하신 것과 반대로 될 수 있습니다. 위에 적은 대로 하나씩 읽고 맞춘 다음, 추천대로면 --ok 정할것3, 다르게 정하신 것이면 --sure 정할것3을 붙여 다시 하세요. --go로는 넘어가지 않습니다.')
    if waiting and not a.go:
        raise Problem("위의 것을 선생님께 보이고 '--ok 고침12,고침15'나 '--no 고침12'처럼 번호로 적어 다시 하세요. 그것을 빼고 만들어 보려면 --go를 붙입니다.")


def drafted(a, parts, sheet, step, draft):
    """판정을 합치고 검사한 다음, 확인이 빈 것을 추천대로 넣은 사본을 만든다. 사업표에는 승인을 적지 않는다. 선생님이 제외하셨거나 다르게 답하신 것, 옆에 '하지 말죠'처럼 적으신 것은 넣지 않고 알린다."""
    step(1, '판정 합치기')
    table.main([str(a.table), '--merge', *parts])
    step(2, '사업표 검사')
    table.main([str(a.table), a.book, a.policy, sheet])
    t = load_table(a.table)
    if clash := [said for n, said, _ in table.conflicts(t) if not table.puts_off(dict(table.numbered(t, '정할것'))[n])]:
        table.show(table.HEAR, clash)
        raise Problem(f'풀어 적으신 답 {len(clash)}개를 맞춰 보았다고 적지 않았습니다. 위에 적은 대로 하나씩 읽고 맞춘 다음, table.py {a.table.name}에 --ok나 --sure로 적고 같은 명령을 다시 하세요.')
    t, out = table.drafted_as(t)
    for key in (table.UNSEEN, table.HELD):
        t.pop(key, None)
    table.show('초안에 넣지 않은 것. 뺄 것이면 --no 고침12,사업1-2-3-1처럼 사업표에도 적으세요', out)
    if odd := table.blocking(t):
        table.show('짝이 어긋난 고침', odd)
        raise Problem("제외하신 것과 짝이 맞지 않는 고침이 있습니다. 위에 적은 대로 '--no 고침12'처럼 짝까지 빼거나 판정 파일에서 고친 다음 다시 하세요.")
    save_json(draft, t)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('table', type=Path)
    ap.add_argument('book')
    ap.add_argument('policy')
    ap.add_argument('--to', required=True, help="새로 만들 것의 이름 앞에 붙일 말. '02 작업본/v04'처럼 폴더까지 적어도 된다")
    ap.add_argument('--parts', nargs='+', help='합칠 판정 파일들')
    ap.add_argument('--ok')
    ap.add_argument('--no')
    ap.add_argument('--sure', help='풀어 적으신 답을 읽고 고침을 맞췄을 때(정할것3). 짝이 어긋난다고 알린 것을 다시 여쭈어 그대로 하기로 하셨을 때(고침12)')
    ap.add_argument('--draft', action='store_true', help='확인을 기다리지 않고 추천대로 모두 넣은 초안을 만든다. 부서 안내문에도 초안이라고 적힌다')
    ap.add_argument('--go', action='store_true', help='멈춘 까닭을 보았고 그대로 이어 갈 때')
    ap.add_argument('--color', choices=['빨간', '파란'], default='빨간', help='바뀐 글의 색. 계획서에 원래 빨간 글씨가 많으면 파란')
    ap.add_argument('--image', action='store_true', help='바뀐 쪽의 그림까지 뽑는다')
    ap.add_argument('--deadline')
    ap.add_argument('--dates-later', action='store_true')
    ap.add_argument('--seconds', type=int, default=180, help='한글이 파일 하나를 다루는 시간 제한')
    a = ap.parse_args(argv)
    a.policy = policy(a.policy) or a.policy
    if a.draft and (a.ok or a.no or a.sure):
        raise Problem('--draft는 확인을 적지 않고 만드는 초안입니다. 들으신 승인과 제외는 table.py --ok, --no로 먼저 적거나, --draft를 빼고 하세요.')
    parts = a.parts or [*map(str, sorted((a.table.parent/'판정').glob('*.json'))), *(str(f) for f in [a.table.parent/table.ASKED] if f.is_file())]
    parts = [f for w in parts for f in (sorted(glob.glob(w)) or [w])]
    if gone := [f for f in parts if not Path(f).is_file()]:
        raise Problem(f"--parts에 적은 판정 파일이 없습니다. {', '.join(gone)}")
    if not parts:
        raise Problem(f"합칠 판정 파일이 없습니다. {a.table.parent/'판정'}에 두거나 --parts로 주세요.")
    sheet, plain, fitted, depts, shots = (f'{a.to}_{name}' for name in ('사업표.xlsx', '반영.hwpx', '칸맞춤.hwpx', '부서파일', '그림'))
    done, slow = [f for f in (plain, fitted, depts) if Path(f).exists()], ['--seconds', str(a.seconds)]
    later = [*(['--deadline', a.deadline] if a.deadline else []), *['--dates-later']*a.dates_later]
    notes = Path(fitted).with_suffix('.기록.json')          # 부서 파일을 다 만들었는지, 열리는지까지 보았는지 적어 둔다
    so_far = load_json(notes) if depts in done and notes.is_file() else {}
    if so_far.get('그림' if a.image else '열림확인'):
        raise Problem(f'이미 있습니다. --to에 새 이름을 주세요. {Path(shots if a.image else depts).name}')
    if a.image and Path(shots).exists() and not so_far:          # 이 도구가 만들던 것이 아니다
        raise Problem(f'이미 있습니다. --to에 새 이름을 주세요. {Path(shots).name}')
    if depts in done and not so_far.get('나눔'):
        raise Problem(f'{Path(depts).name}은(는) 만들다가 끊긴 폴더입니다. 지우고 같은 명령을 다시 하거나 --to에 새 이름을 주세요.')
    if done and any(Path(f).stat().st_mtime > Path(done[-1]).stat().st_mtime for f in (a.table, *parts) if Path(f).name != table.ASKED):
        raise Problem(f'{Path(done[-1]).name}을(를) 만든 뒤에 판정 파일이나 사업표가 바뀌었습니다. --to에 새 이름을 주세요.')
    if done and (a.ok or a.no):          # 이어 가면 확인을 다시 읽지 않는다. 이미 적은 말씀이면 그대로 잇고, 새 말씀이면 처음부터 다시 만들어야 한다
        t = load_table(a.table)
        was = [*map(table.said_of, table.lines_of(t).values())]
        table.accept(t, a.ok, a.no)
        if was != [*map(table.said_of, table.lines_of(t).values())]:
            raise Problem(f'{Path(done[-1]).name}은(는) 이번 --ok와 --no를 듣기 전에 만든 것이라 이어 갈 수 없습니다. --to에 새 이름을 주세요.')
    if fitted in done and depts not in done and not a.go:
        raise Problem(f'{Path(fitted).name}까지 만들고 멈춘 것입니다. 그대로 부서 파일을 만들려면 --go를 붙이고, 판정 파일을 고쳤으면 --to에 새 이름을 주세요.')

    def step(n, name):
        print(f'\n━━ {n}. {name}', flush=True)

    if not done:
        draft = f'{a.to}_초안표.json'
        if a.draft:
            drafted(a, parts, sheet, step, draft)
        else:
            judged(a, parts, sheet, step)
        step(3, '반영')
        apply.main([a.book, draft if a.draft else str(a.table), plain, '--color', a.color])
        if a.draft:
            notes_ = Path(plain).with_suffix('.기록.json')          # 부서 안내문에 초안이라고 적는다
            save_json(notes_, {**load_json(notes_), '초안': True})
            Path(draft).unlink()
    if fitted not in done:
        step(4, '칸과 쪽 맞추기')
        try:
            rough = hwp.main(['fit', plain, fitted, '--before', a.book, *slow])
        except hwp.NoHangul as e:
            early = f'{depts}_칸맞춤전'
            if not Path(early).exists():
                step(5, '부서별 파일(칸을 맞추기 전)')
                split.main([plain, early, *later])
            raise Problem(f"{e}\n부서 파일은 칸을 맞추기 전 것으로 {Path(early).name}에 만들어 두었습니다. 글이 잘리거나 쪽이 넘칠 수 있으니 아직 부서에 보내지 마세요. 한글이 뜨면 같은 명령을 그대로 다시 하세요. 칸 맞추기부터 이어 갑니다.") from e
        if rough and not a.go:
            raise Problem('위의 것을 판정 파일에서 고치고 --to에 새 이름을 주어 다시 하세요. 그대로 두기로 했으면 같은 명령에 --go를 붙입니다. 부서 파일부터 이어 갑니다.')
    if depts not in done:
        step(5, '부서별 파일')
        split.main([fitted, depts, *later])
        so_far = {'나눔': True, '열림확인': False, '그림': False}          # 새로 나눈 파일은 아직 열어 보지 않았다
        save_json(notes, {**load_json(notes), **so_far})
    if not so_far.get('열림확인'):
        step(6, '열기와 저장 확인')
        hwp.main(['check', depts, *slow])
        save_json(notes, {**load_json(notes), '열림확인': True})
    if a.image:
        step(7, '바뀐 쪽 그림')
        hwp.main(['image', depts, '바뀐곳', shots, *slow])
        save_json(notes, {**load_json(notes), '그림': True})


if __name__ == '__main__':
    cli(main)
