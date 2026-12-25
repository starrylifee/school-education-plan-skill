"""한글 프로그램으로 바꾸고, 확인하고, 쪽을 그림으로 뽑는다. Windows에 한컴오피스 한글이 있어야 한다.

  python hwp.py convert 작년계획.hwp 작업본.hwpx            HWP를 HWPX로 바꾼다
  python hwp.py check 결과.hwpx [--before 계획서.hwpx]      열리고 저장되는지, 글이 잘린 칸이 있는지 본다
  python hwp.py check 부서파일                              폴더 안의 HWPX를 모두 본다
  python hwp.py fit 결과.hwpx 고친본.hwpx --before 계획서.hwpx  잘린 칸의 높이를 늘리고, 다음 쪽으로 넘친 사업을 당기고, 쪽 끝에 걸린 제목을 넘긴 새 파일을 만든다. check까지 한다
  python hwp.py image 파일.hwpx 1,3-5 그림폴더               쪽을 두 쪽씩 붙인 그림(PNG)으로 뽑는다
  python hwp.py image 부서파일 바뀐곳 그림폴더                바뀐 글이 있는 쪽만 뽑는다. 폴더를 주면 부서마다 뽑는다
  python hwp.py pdf 파일.hwpx 결과.pdf                      PDF로 내보낸다. 300쪽이면 몇 분 걸린다

--before에는 고치기 전 문서를 준다. apply.py로 만든 파일이면 apply.py에 준 계획서이고, 곁에 있는 '결과.기록.json'을 함께 읽는다.
파일을 한글에 직접 열게 하지 않고 내용을 넘겨서, 파일 접근 확인 창과 사용자가 열어 둔 창을 건드리지 않는다.
명령을 중간에 끊지 않는다. 문서가 크면 fit은 3~6분, pdf는 4~10분 걸리니 시간 제한을 넉넉히 주거나 배경에서 돌린다.
한글은 한 번에 하나씩 부른다. 다른 창에서 부르는 중이면 차례를 기다리고, 뜨지 않으면 쉬었다가 세 번까지 다시 부른다.
"""
import argparse
import base64
from bisect import bisect_left
from collections import Counter, defaultdict
from contextlib import contextmanager
import copy
import ctypes
from concurrent.futures import ThreadPoolExecutor
import datetime as dt
from difflib import SequenceMatcher
from itertools import pairwise
import math
from multiprocessing import Process, Queue, parent_process
import os
from pathlib import Path
import queue
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from typing import NamedTuple
import zipfile

from hwpx import (H, HEAD, MARKS, NOTE_PAGE, P, SECTION, Book, Problem, blank, cell_text, cells_of, char_heights, cli, clip, covers, crowding,
                  drop_lines, grow_row, joined, load_json, new_path, outer_tables, own_text, parse, save_clip, ser, skipped, spans, squeeze, tables_of, text)
from lines import placed, pushing, sheets


def _open(h, path):
    if not h.SetTextFile(base64.b64encode(Path(path).read_bytes()).decode('ascii'), 'HWP', ''):
        raise RuntimeError(f'한글이 {Path(path).name}을(를) 열지 못했습니다.')


def _save(h, path, fmt):
    h.PageCount         # 쪽 수를 세어야 한글이 배치를 계산한다. 열자마자 저장하면 줄 정보가 비어 있다.
    _saved(path, fmt, h.SaveAs(str(Path(path).absolute()), fmt, ''))


def _saved(path, fmt, ok=True):
    if not ok or not Path(path).exists():
        raise RuntimeError(f'한글이 {fmt}로 저장하지 못했습니다. 파일 접근 확인 창이 떠 있으면 허용하고 다시 하세요.')


LEAST = .3       # 쪽을 당길 때 빈 줄을 이보다 작게 줄이지 않는다
TRIES, REST = 3, 10        # 한글을 불러 보는 횟수와, 실패했을 때 다시 부르기까지 쉬는 시간(초)
START = 420      # 한글이 뜨기를 기다리는 가장 긴 시간(초). 윈도가 120초 만에 스스로 포기하므로 넉넉히 둔다. 뜨는 도중에 끊으면 주인 없이 뒤늦게 뜬 한글이 설정 잠금을 쥐고 남아, 닫을 때까지 다른 한글이 하나도 뜨지 못한다
TURN = Path(tempfile.gettempdir())/'hwp_start.lock'          # 한글을 부르는 차례. 부르는 동안에는 부른 때가 적혀 있다
STUCK = '한글이 뜨지 않습니다.'
ABSENT = (-2147221005, -2147221164)          # 등록되지 않은 프로그램을 불렀을 때 윈도가 주는 번호


class NoHangul(Problem):
    """한글을 띄우지 못했다. 문서나 고침의 잘못이 아니다."""


def _close(pid):
    """이 도구가 띄운 한글만 닫는다. 그 사이 번호가 다른 프로그램에 넘어갔으면 건드리지 않는다."""
    found = subprocess.run(['tasklist', '/FI', f'PID eq {pid}', '/FO', 'CSV', '/NH'], capture_output=True)
    if b'Hwp' in found.stdout:
        subprocess.run(['taskkill', '/PID', str(pid), '/F'], capture_output=True)


def _watch(pids, starting):
    """시간 제한 따위로 부모가 먼저 끊기면, 띄운 한글을 닫고 끝낸다. 뜨는 중이면 다 뜬 뒤에 닫는다."""
    parent_process().join()
    for _ in range(START*2):
        if not starting.is_set():
            break
        time.sleep(.5)
    for pid in pids:
        _close(pid)
    os._exit(1)


def _start(pids, starting, box):
    import pythoncom
    from win32com.client import dynamic
    import win32process
    starting.set()
    try:        # 사용자가 쓰는 한글에 붙지 않도록 새 한글을 따로 띄운다.
        h = dynamic.Dispatch(pythoncom.CoCreateInstance('HWPFrame.HwpObject', None, pythoncom.CLSCTX_LOCAL_SERVER,
                                                        pythoncom.IID_IDispatch))
        pids[:] = [win32process.GetWindowThreadProcessId(h.XHwpWindows.Item(0).WindowHandle)[1]]
    finally:
        starting.clear()
    box.put(('pid', pids[0]))
    h.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModule')
    h.SetMessageBoxMode(0x20000)
    return h


def _hidden():
    """프로그램이 불러서 뜬 한글 {번호: 뜬 때(초)}. 사람이 연 한글은 들어 있지 않다."""
    from win32com.client import dynamic
    rows = dynamic.Dispatch('WbemScripting.SWbemLocator').ConnectServer('.', 'root\\cimv2').ExecQuery("SELECT ProcessId, CommandLine, CreationDate FROM Win32_Process WHERE Name='Hwp.exe'")
    return {int(p.ProcessId): dt.datetime.strptime(str(p.CreationDate)[:14], '%Y%m%d%H%M%S').timestamp() for p in rows if '-embedding' in str(p.CommandLine or '').lower()}


def _sweep(since):
    """이 도구가 한글을 부르기 시작한 때(since)부터 기다릴 만큼의 사이에 뜬 한글을 닫는다. 부른 쪽이 끊긴 뒤에 뜬 한글은 아무도 쓰지 못하면서 다음 한글을 막는다.
    그보다 늦게 뜬 것은 다른 프로그램이 부른 것이다."""
    for pid, at in _hidden().items():
        if since-2 <= at <= since+START:
            _close(pid)


@contextmanager
def _turn(box):
    """한글을 부르는 차례를 기다린다. 여럿이 함께 부르면 요청이 밀려 서로 막으므로, 이 컴퓨터에서 한 번에 하나씩만 부른다."""
    import msvcrt
    f = os.open(TURN, os.O_RDWR | os.O_CREAT)

    def note(s):
        os.ftruncate(f, 0)
        os.lseek(f, 0, 0)
        os.write(f, s.encode())

    try:
        while True:
            os.lseek(f, 1000, 0)
            try:
                msvcrt.locking(f, msvcrt.LK_NBLCK, 1)
                break
            except OSError:
                box.put(('again',))
                time.sleep(2)
        os.lseek(f, 0, 0)
        if left := os.read(f, 40).decode('ascii', 'ignore').strip():          # 앞서 부르던 명령이 도중에 끊겼다
            _sweep(float(left))
        note(str(time.time()))
        try:
            yield
        finally:
            note('')
            os.lseek(f, 1000, 0)
            msvcrt.locking(f, msvcrt.LK_UNLCK, 1)
    finally:
        os.close(f)


def _start_again(pids, starting, box):
    """한글을 띄운다. 실패하면 뒤늦게 떠서 남은 것을 닫고 다시 부른다."""
    with _turn(box):
        for n in range(TRIES):
            since = time.time()
            try:
                return _start(pids, starting, box)
            except Exception as e:
                pids.clear()
                if e.args and e.args[0] in ABSENT:
                    raise RuntimeError(f'{STUCK} 이 컴퓨터에 한컴오피스 한글이 없거나 제대로 설치되어 있지 않습니다.') from e
                _sweep(since)
                if n == TRIES-1:
                    others = ', '.join(map(str, _hidden()))
                    raise RuntimeError(f'{STUCK} {TRIES}번 불렀습니다({e}). '+(
                        f'화면에 보이지 않는 한글이 남아 막고 있을 수 있습니다(작업 관리자의 번호 {others}). 다른 프로그램이 쓰는 것이 아닌지 선생님께 여쭙고 끝낸 다음 다시 하세요. 컴퓨터를 다시 켜도 풀립니다.'
                        if others else '컴퓨터가 바쁘면 다른 일이 끝난 뒤에 다시 하세요.')) from e
                box.put(('again',))
                time.sleep(REST)


def _child(job, items, box):
    pids, starting, h = [], threading.Event(), None
    threading.Thread(target=_watch, args=(pids, starting), daemon=True).start()
    for k, (n, args) in enumerate(items):
        try:
            h = h or _start_again(pids, starting, box)
        except Exception as e:          # 한글을 띄우지 못하면 남은 파일도 볼 수 없다
            why = f'{STUCK} 한컴오피스 한글이 있는 Windows와 pywin32가 있어야 합니다({e}).' if isinstance(e, ImportError) else str(e)
            for m, _ in items[k:]:
                box.put((m, False, why))
            break
        try:
            box.put((n, True, job(h, *args)))
        except Exception as e:
            box.put((n, False, f'{type(e).__name__} {e}'))
            h = None            # 한글이 꺼졌을 수 있다. 다음 파일은 새 한글로 본다.
            for pid in pids:
                _close(pid)
    if h is not None:
        try:
            h.Clear(1)
            h.Quit()
        except Exception:
            pass
    box.put(('end',))


def _free_gb():
    class Status(ctypes.Structure):
        _fields_ = [('size', ctypes.c_ulong), ('load', ctypes.c_ulong)]+[(n, ctypes.c_ulonglong) for n in (
            'total', 'free', 'page', 'page_free', 'virtual', 'virtual_free', 'extended')]
    now = Status(size=ctypes.sizeof(Status))
    ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(now))
    return now.free/2**30


ROOM = max(1, min(3, int(_free_gb()/1.3))) if sys.platform == 'win32' else 1      # 남은 메모리에 맞춘 한글 수
SLOTS = threading.BoundedSemaphore(ROOM)


def hangul_all(job, items, seconds=180):
    """한글 하나로 여러 일을 차례로 하고 [(됐는가, 결과)]를 돌려준다. 한글은 한 번에 하나씩만 뜨고 몇 초가 걸리므로
    파일마다 새로 띄우지 않는다. 꺼지거나 멈추면 그 파일만 실패로 적고 나머지는 새 한글로 이어 간다."""
    done, left = {}, list(enumerate(items))
    with SLOTS:
        while left:
            box, pid, limit = Queue(), None, START
            worker = Process(target=_child, args=(job, left, box))
            worker.start()
            try:
                while True:
                    until = time.time()+limit
                    while box.empty() and worker.is_alive() and time.time() < until:
                        time.sleep(.1)
                    kind, *rest = box.get(timeout=1)        # 도우미가 먼저 죽었으면 기다리지 않는다
                    if kind == 'end':
                        left = []
                        break
                    if kind in ('pid', 'again'):
                        pid, limit = (rest[0], seconds) if kind == 'pid' else (None, START)
                        continue
                    done[kind], limit = tuple(rest), seconds if rest[0] else START
                    left = [(n, a) for n, a in left if n != kind]
            except queue.Empty:
                stuck = left[:1] if pid else left
                why = f'{limit}초 안에 끝나지 않았습니다. --seconds로 시간을 늘리세요.' if pid else f'{STUCK} 컴퓨터가 바쁘거나 앞서 끊긴 한글이 막고 있습니다. 다른 일이 끝난 뒤에 다시 하세요.'
                done.update({n: (False, why) for n, _ in stuck})
                left = left[len(stuck):]
            worker.join(8)
            if worker.is_alive():
                worker.terminate()
            if pid:
                _close(pid)
    return [done[n] for n in range(len(items))]


def hangul(job, *args, seconds=180):
    ok, value = hangul_all(job, [args], seconds)[0]
    if not ok:
        raise (NoHangul if STUCK in value else Problem)(f'한글 작업이 실패했습니다. {value}')
    return value


# ── 한글 안에서 하는 일 ──
def _convert(h, src, dst):
    _open(h, src)
    _save(h, dst, 'HWPX')
    return h.PageCount


def locked(path):
    """암호를 건 HWP면 '암호', 배포용이면 '배포용'. 그대로 한글에 넘기면 암호를 묻는 창이 떠서 끝나지 않는다."""
    try:
        import pythoncom
        from win32com import storagecon as c
    except ImportError:
        return ''
    try:
        disk = pythoncom.StgOpenStorage(str(path), None, c.STGM_READ | c.STGM_SHARE_DENY_WRITE, None, 0)          # 이름을 붙여 두지 않으면 바로 닫혀 읽지 못한다
        head = disk.OpenStream('FileHeader', None, c.STGM_READ | c.STGM_SHARE_EXCLUSIVE, 0).Read(40)
    except pythoncom.com_error:          # 옛 한글(3.0)이거나 HWP가 아니다
        return ''
    flags = int.from_bytes(head[36:40], 'little')
    return '암호' if flags & 2 else '배포용' if flags & 4 else ''


def _reread(h, src, dst, marks=()):
    """쪽마다 글을 읽고 HWPX로 다시 저장해 본다. marks의 문단이 몇 번째 쪽에 있는지도 묻는다."""
    _open(h, src)
    pages = [re.sub(r'\s', '', h.GetPageText(i, 7) or '') for i in range(h.PageCount)]
    info, where = h.XHwpDocuments.Item(0).XHwpDocumentInfo, []
    for n in marks:
        h.SetPos(0, n, 0)           # 한글은 구역이 바뀌어도 본문 문단을 이어서 센다
        h.HAction.Run('MoveParaEnd')
        where.append(info.CurrentPage)
    _save(h, dst, 'HWPX')
    return (pages, where) if marks else pages


def _places(texts, words):
    """쪽마다의 글에서 words가 있는 쪽들. 두 쪽에 걸친 문장이면 두 쪽 모두다. 한글은 표와 글상자의 글을 본문 뒤에 적기도 해서, 앞쪽에서는 끝이 아니어도 본다."""
    found, turns = {i for i, t in enumerate(texts) if words in t}, [*zip(texts, texts[1:])]
    for i, (a, b) in enumerate(turns):
        if any(b.startswith(words[k:]) and (a.endswith(words[:k]) or k > 5 and words[:k] in a) for k in range(1, len(words))):
            found |= {i, i+1}
    return found or {n for i, (a, b) in enumerate(turns) if len(words) >= 16 and words[:8] in a and words[-8:] in b for n in (i, i+1)}


def _images(h, src, pages, words, folder):
    """쪽을 그림으로 뽑는다. words가 있으면 그 글이 있는 쪽을 찾아 뽑는다. (전체 쪽 수, [(쪽, 그림)], 찾지 못한 글들, 뽑으려던 쪽들)"""
    _open(h, src)
    total, made, lost = h.PageCount, [], []
    if words:
        texts = [re.sub(r'\s', '', h.GetPageText(i, 7) or '') for i in range(total)]
        spots = [next(filter(None, (_places(texts, w) for w in options)), set()) for options in words]
        pages, lost = [i+1 for i in sorted(set().union(*spots))], [options[-1] for options, found in zip(words, spots, strict=True) if not found]
    pages = [n for n in pages if 1 <= n <= total]
    for n in pages if total <= 200 else ():         # 수백 쪽 문서에서는 이 방법으로 그림이 나오지 않는다. PDF로 바꿔 뽑는다
        f = Path(folder).absolute()/f'{n:03d}.bmp'
        if h.CreatePageImage(str(f), n-1, 110, 24, 'bmp'):
            made.append((n, str(f)))
    return total, made, lost, pages


def _pdf(h, src, dst):
    _open(h, src)
    s = h.HParameterSet.HFileOpenSave
    h.HAction.GetDefault('FileSaveAs_S', s.HSet)
    s.filename, s.Format = str(Path(dst).absolute()), 'PDF'
    h.HAction.Execute('FileSaveAs_S', s.HSet)
    _saved(dst, 'PDF')
    return h.PageCount


# ── 결과 살피기 ──
def each_section(path):
    """구역을 하나씩만 메모리에 올린다. 수백 쪽 문서를 여러 벌 통째로 올리면 1GB가 넘는다."""
    with zipfile.ZipFile(path) as z:
        for n, name in sorted((int(m[1]), name) for name in z.namelist() if (m := SECTION.fullmatch(name))):
            yield n, parse(z.read(name))


def without_lines(src, dst):
    """줄 정보를 지운 사본. 한글이 배치를 새로 계산하게 한다."""
    with zipfile.ZipFile(src) as z, zipfile.ZipFile(dst, 'w') as out:
        for item in z.infolist():
            data = z.read(item)
            if SECTION.fullmatch(item.filename):
                root = parse(data)
                for a in list(root.iter(P+'linesegarray')):
                    a.getparent().remove(a)
                data = ser(root)
            out.writestr(item, data)


def tight_cells(path):
    """한글이 계산한 줄 높이로, 글이 칸보다 높은 칸과 글이 넘치는 글상자를 찾는다.
    (구역, 문단, 표, 행, 열) 또는 (구역, 문단, '글상자 n') -> (모자란 높이, 글). 배치가 계산되지 않은 파일이면 None."""
    def height(paras):
        return max((int(s.get('vertpos'))+int(s.get('vertsize')) for q in paras for s in q.findall(P+'linesegarray/'+P+'lineseg')), default=0)

    out, laid = {}, False
    for sec, root in each_section(path):
        laid = laid or next(root.iter(P+'lineseg'), None) is not None
        for i, p in enumerate(root.findall(P+'p')):
            for key, tbl in tables_of(p).items():
                rows = defaultdict(int)         # 줄마다의 높이. 아래로 합친 칸은 걸친 줄들을 더한 만큼 높다
                for (r, _), tc in (cells := cells_of(tbl)).items():
                    if tc.find(P+'cellSpan').get('rowSpan') == '1':
                        rows[r] = max(rows[r], int(tc.find(P+'cellSz').get('height')))
                for (r, c), tc in cells.items():
                    need = height(tc.findall(P+'subList/'+P+'p'))
                    m = tc.find(P+'cellMargin') if tc.get('hasMargin') == '1' else tbl.find(P+'inMargin')
                    edge = int(m.get('top'))+int(m.get('bottom')) if m is not None else 0
                    lack = need+edge-max(int(tc.find(P+'cellSz').get('height')), sum(rows[r+k] for k in range(int(tc.find(P+'cellSpan').get('rowSpan')))))
                    if need and lack > 100:
                        out[sec, i, key, r, c] = lack, cell_text(tc, ' ')
            for n, box in enumerate(p.iter(P+'drawText')):
                size = next((z for t in ('curSz', 'sz', 'orgSz') if (z := box.getparent().find(P+t)) is not None and int(z.get('height'))), None)
                lack = height(box.findall(P+'subList/'+P+'p'))-(int(size.get('height')) if size is not None else 10**9)
                if lack > 0:
                    out[sec, i, f'글상자 {n+1}'] = lack, text(box)
    return out if laid else None


def said(p):
    """제목 상자의 글. 칸 사이를 띄우고, 담당 이름을 오른쪽으로 밀려고 넣은 빈칸은 줄인다."""
    return ' '.join((' '.join(cell_text(tc, ' ') for t in outer_tables(p) for tc in cells_of(t).values()) or text(p)).split())


def bad_titles(path, tight):
    """한 줄짜리 작은 표로 만든 제목 가운데 (글자가 잘린 칸, 쪽 끝에 걸려 두 쪽으로 갈라진 것). 원래부터 그런 계획서가 많다."""
    clipped, torn = {}, {}
    for sec, root in each_section(path):
        tops = root.findall(P+'p')
        for i, p in enumerate(tops):
            boxes = tables_of(p)
            if len(boxes) != 1 or len(boxes['0'].findall(P+'tr')) != 1 or len(text(p)) > 120:
                continue
            clipped.update({k: v for k, v in tight.items() if k[:3] == (sec, i, '0') and v[0] >= 400})
            here, after = ([int(s.get('vertpos')) for s in q.iterfind(P+'linesegarray/'+P+'lineseg')][:1] for q in (p, tops[min(i+1, len(tops)-1)]))
            floats = next((pos.get('treatAsChar') == '0' for pos in boxes['0'].findall(P+'pos')), False)          # 글자처럼 다루는 표는 갈라지지 않는다
            if floats and here and after and 300 < after[0] < here[0] and tops[i+1].get('pageBreak') != '1':
                torn[sec, i] = said(p)          # 다음 글이 새 쪽의 중간에서 시작한다. 그 위에 상자의 아랫부분이 있다
    return clipped, torn


def whole(path, saved, pages):
    """한글이 다시 저장한 파일과 읽은 글로, 표와 문서 끝이 온전한지 본다. 끊겼으면 어디까지 읽었는지도 찾는다."""
    kept = {sec: (len(root.findall(P+'p')), sum(1 for _ in root.iter(P+'tbl'))) for sec, root in each_section(saved)}
    tables, tail, cut = 0, [], ''
    for sec, root in each_section(path):
        tops, count = root.findall(P+'p'), sum(1 for _ in root.iter(P+'tbl'))
        tables += count
        if not cut and (kept.get(sec, (0, 0))[0] < len(tops) or kept[sec][1] < count):
            read = tops[:max(kept.get(sec, (0, 0))[0], 1)]
            cut = f"{sec}/{len(read)-1} 문단({cell_text(read[-1], ' ')[:40] or '글 없음'})"
        words = [t for q in root.iter(P+'p') if len(t := re.sub(r'\s', '', own_text(q))) >= 4 and not skipped(q)]       # 쪽의 글에는 머리말, 꼬리말, 메모가 들지 않는다
        tail = words[-8:] or tail
    seen = ''.join(pages)
    return dict(tables=tables, kept=sum(n for _, n in kept.values()), last=not tail or any(t in seen for t in tail), cut=cut)


def broken(found):
    """온전하지 않으면 까닭을, 온전하면 빈 문자열을 돌려준다."""
    why = []
    if found['kept'] != found['tables']:
        why.append(f"한글이 읽은 표가 {found['kept']}개입니다. 파일에는 {found['tables']}개 있습니다.")
    if not found['last']:
        why.append('문서 끝부분이 한글에서 보이지 않습니다.')
    if why and found['cut']:
        why.append(f"한글이 이 파일의 {found['cut']}까지만 읽었습니다. 이 글에 넣은 고침을 판정 파일에서 빼고 다시 반영해 보세요. 앞에 줄이 늘거나 줄었으면 사업표의 주소와 다릅니다.")
    return ' '.join(why)


def squeezed(path):
    """글자가 눌려 겹쳐 보일 칸. '한 줄로 입력'인데 글이 칸보다 많이 긴 곳이다. {글: 주소}"""
    with zipfile.ZipFile(path) as z:
        head = parse(z.read(HEAD))
    heights, out = char_heights(head), {}
    narrow = {q.get('id') for q in head.iter(H+'paraPr') if any(b.get('lineWrap') == 'SQUEEZE' for b in q.iter(H+'breakSetting'))}
    for sec, root in each_section(path):
        for i, p in enumerate(root.findall(P+'p')):
            for key, tbl in tables_of(p).items():
                for (r, c), tc in cells_of(tbl).items():
                    sub = tc.find(P+'subList')
                    if ((sub.get('lineWrap') == 'SQUEEZE' or any(q.get('paraPrIDRef') in narrow for q in sub.findall(P+'p')))
                            and crowding(tc, heights) > 1.5):
                        out[cell_text(tc)] = f'{sec}/{i}#{key}:{r},{c}'
    return out


def inspect(path, seconds, trial=True, ranges=None):
    """줄 정보를 지운 사본으로 잘린 글을 찾는다. trial이면 파일을 그대로 저장해 보는 시험도 동시에 한다.
    ranges가 {사업: 범위}면 사업마다 어떻게 놓였는지도 읽는다(read_pages). opened는 그대로 연 파일에서 더 길어진 사업이다. 전에 계산해 둔 줄이 남아 있으면 그럴 수 있다.
    한글이 끝까지 읽지 못한 문서면 까닭(broken)만 알 수 있고 나머지는 비어 있다."""
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp, ThreadPoolExecutor(2) as pool:
        bare, laid, saved = (str(Path(tmp)/n) for n in ('줄정보없음.hwpx', '줄높이.hwpx', '저장시험.hwpx'))
        without_lines(path, bare)
        ends, opened = first_and_last(path, ranges or {}), set()
        marks = [n for pair in ends.values() for n in pair]
        layout = pool.submit(hangul, _reread, bare, laid, marks, seconds=seconds)
        real = pool.submit(hangul, _reread, str(path), saved, marks, seconds=seconds) if trial else None
        pages, where = layout.result() if marks else (layout.result(), [])       # 앞뒤 문서를 같은 배치 계산으로 견준다
        found = whole(path, laid, pages)
        if trial and not broken(found):
            seen, there = real.result() if marks else (real.result(), [])
            found, opened = whole(path, saved, seen), {k for n, k in enumerate(ends) if there[2*n+1]-there[2*n] > where[2*n+1]-where[2*n]}
        if broken(found):
            return dict(pages=pages, tight={}, clipped={}, torn={}, lengths={}, breaks={}, above={}, opened=opened, **found)
        tight = tight_cells(laid)
        if tight is None:
            raise Problem('한글이 배치를 계산하지 않아 잘린 글을 확인하지 못했습니다. 다시 하세요.')
        clipped, torn = bad_titles(laid, tight)
        return dict(pages=pages, tight=tight, clipped=clipped, torn=torn, opened=opened, **read_pages(laid, ends, where), **found)


def both(a, trial=True, now=None, was=None):
    """직전본과 새 파일을 동시에 살핀다. 한글이 끝까지 읽지 못한 것이 있으면 견줄 수 없으므로 멈춘다."""
    with ThreadPoolExecutor(2) as pool:
        after = pool.submit(inspect, a.src, a.seconds, trial, now)
        before = pool.submit(inspect, a.before, a.seconds, False, was) if a.before else None
        after, before = after.result(), before.result() if before else None
    for path, found in ((a.src, after), (a.before, before)):
        if found and (why := broken(found)):
            raise Problem(f'문서가 온전하지 않습니다. {path.name}: {why}')
    return after, before


def new_tight(after, before):
    """직전본에도 있던 좁은 칸은 원래 모양이므로 뺀다. 글을 더 넣어 모자란 높이가 뚜렷이 커진 칸은 남긴다."""
    now, same, edited = {words for _, words in after['tight'].values()}, {}, {}
    for k, (lack, words) in (before['tight'] if before else {}).items():
        if words in now:
            same[words] = max(lack, same.get(words, 0))
        else:               # 글을 고친 칸. 앞에 줄이 늘면 문단 번호는 밀리지만 표 안의 자리는 그대로다
            edited.setdefault(k[2:], []).append((lack, words))

    def origin(k, words):
        """짝이 되는 칸이 직전본에서 모자라던 높이. 짝이 없으면 None"""
        if words in same:
            return same[words]
        plain = ''.join(words.split())[:100]            # 제목에는 담당 이름을 오른쪽으로 밀려고 넣은 빈칸이 많다. 빈칸까지 견주면 다른 제목이 짝이 된다
        close = ((SequenceMatcher(None, ''.join(old.split())[:100], plain, False).ratio(), lack) for lack, old in edited.get(k[2:], []))
        return max((c for c in close if c[0] >= .6), default=(0, None))[1]

    return {k: v for k, v in after['tight'].items() if (lack := origin(k, v[1])) is None or v[0] > lack+100}


def check(a):
    now, was, names, edited = parts_of(a)
    after, before = both(a, True, now, was)
    tell(a.src, a.before, names, after, before, edited, spots=was)


def newly_empty(old, new):
    """새로 생긴 거의 빈 쪽의 번호. 두 문서를 쪽의 첫머리로 줄 세우고, 같은 자리에 비슷한 빈 쪽이 있었으면 뺀다."""
    def alike(a, b, least=.5):
        return SequenceMatcher(None, a, b, False).ratio() >= least

    out, rest = [], []
    for _, i, j, k, m in SequenceMatcher(lambda head: not head, *([t[:20] for t in pages] for pages in (old, new)), False).get_opcodes():
        spare = [n for n in range(i, j) if len(old[n]) < 40]
        for n in range(k, m):
            if len(new[n]) < 40:
                twin = next((o for o in spare if alike(old[o], new[n])), None)
                if twin is None:
                    out.append(n)
                else:
                    spare.remove(twin)
        rest += spare

    def moved(o, n):        # 앞뒤가 밀려 다른 자리와 짝지어졌을 뿐, 글이 같거나 옆 쪽이 그대로인 빈 쪽인가
        return new[n] and old[o] == new[n] or alike(old[o], new[n]) and any(
            0 <= o+d < len(old) and 0 <= n+d < len(new) and old[o+d] and alike(old[o+d][:12], new[n+d][:12], .85) for d in (-1, 1))

    found = []
    for n in out:
        if (twin := next((o for o in rest if moved(o, n)), None)) is None:
            found.append(n+1)
        else:
            rest.remove(twin)
    return found


def newly_short(old, new):
    """앞 쪽에서 넘친 몇 줄만 있게 된 쪽의 번호. 전에는 그 줄 뒤에 다음 사업이 이어져 있어 눈에 띄지 않던 것이다."""
    short = [t for t in old if len(t) < 120]
    return [n for n, s in enumerate(new, 1) if 40 <= len(s) < 120 and not any(SequenceMatcher(None, t, s, False).ratio() > .6 for t in short)
            and any(len(t) > 3*len(s) and (s[:16] in t or s[-16:] in t) for t in old[max(0, n-20):n+20])]


def thin_pages(path):
    """저장된 배치대로 나눈 쪽 가운데 글이 거의 없던 쪽의 글. 한글이 줄을 다시 계산하면 한 줄 차이로 앞 쪽에 붙어, 원래 있던 쪽이 새로 생긴 것처럼 보인다."""
    rows = [row for some in paragraphs(path).values() for row in some]
    if sum(top for *_, top in rows) >= len(rows)/2:         # 배치가 계산되지 않은 문서
        return set()
    pages = ['']
    for words, _, turn, top in rows:
        if turn or top:
            pages.append('')
        pages[-1] += re.sub(r'\s', '', words)
    return {t for t in pages if 0 < len(t) < 40}


def drawn(path, said):
    """글이 거의 없는 쪽의 글 said 가운데, 곁에 그림이 있어 빈 쪽이 아닌 것"""
    out = set()
    for _, root in each_section(path) if said else ():
        tops = root.findall(P+'p')
        for i, p in enumerate(tops):
            if (t := re.sub(r'\s', '', text(p))) and (hit := [s for s in said if s.startswith(t[:14]) or t.startswith(s[:14])]) and any(next(q.iter(P+'pic'), None) is not None for q in tops[max(0, i-2):i+3]):
                out.update(hit)
    return out


def quoted(titles):
    return ', '.join(f'"{" ".join(s.split())[:24]}"' for s in list(titles)[:12])


def cut_cells(path, pages, record=None):
    """행을 넣은 표에서 글이 두 쪽으로 갈라진 칸 {글: 쪽}. 사업 이름의 앞줄은 이 쪽에, 뒷줄은 다음 쪽에 있어 읽을 수 없다. record가 없으면 모든 표에서 본다."""
    rows = [re.sub(r'\s', '', s) for r in record.get('고침', []) if r.get('작업') == '행 넣기' for s in re.split(r'[|\n]', str(r.get('바꿀') or '')) if len(re.findall('[가-힣]', s)) > 5] if record is not None else ['']
    pages, out = [re.sub(r'\s', '', s) for s in pages], {}
    ends = [(n, a[-400:], b[:400]) for n, (a, b) in enumerate(pairwise(pages), 1)]
    for _, root in each_section(path) if rows else ():
        for tbl in (tbl for p in root.findall(P+'p') for tbl in outer_tables(p)):
            cells = [t for tc in cells_of(tbl).values() if len(t := re.sub(r'\s', '', cell_text(tc, ''))) >= 10]
            if len(tbl.findall(P+'tr')) < 4 or not any(s in t for s in rows for t in cells):
                continue
            for t in cells:
                if len(t) < 60 and not any(t in page for page in pages):
                    at = next((n for n, a, b in ends if any(t[:k] in a and t[k:] in b for k in range(4, len(t)-3))), None)
                    out.update({t: at} if at else {})
    return out


def covering(path, record):
    """글을 고친 사업 가운데, 글 위에 그림이나 도형을 얹어 둔 것. 줄 수가 달라지면 글만 움직이고 그림은 제자리에 있어 글을 가린다. 글의 자리만으로는 가렸는지 알 수 없어 눈으로 볼 곳을 알린다."""
    fixed, out = {r.get('사업') for r in record.get('고침', []) if r.get('작업') not in ('메모', '참고', '모두 바꾸기')}, Counter()
    for sec, root in each_section(path) if fixed-{'', None} else ():
        tops = root.findall(P+'p')
        for x in record.get('사업', []):
            if (x['번호'] or x['이름']) in fixed:
                out[f"{x['번호']} {x['이름'][:16]}".strip()] += sum(o.tag != P+'tbl' and o.get('textWrap') == 'IN_FRONT_OF_TEXT' and pos.get('treatAsChar') == '0' for s, lo, hi in spans(x.get('범위')) if s == sec
                                                                     for p in tops[lo:hi] for pos in p.iter(P+'pos') for o in [pos.getparent()])
    return [f'{name}({n}개)' for name, n in out.items() if n]


def tell(path, old_path, names, after, before, edited, fitted=False, sent=(), spots=None):
    """살핀 것을 알린다. path는 새 문서, old_path는 직전 문서. edited는 글이 바뀐 토막들(처음 바뀐 문단). fitted면 fit이 고칠 수 있는 것은 이미 고친 문서고, sent는 거기서 새 쪽으로 보낸 토막들이다.
    spots는 토막마다의 고치기 전 범위다. 사람이 고쳐야 할 것이 남았으면 참을 돌려준다."""
    if why := broken(after):
        raise Problem(f'문서가 온전하지 않습니다. {why}')
    print(f"열기·저장 정상. {len(after['pages'])}쪽, 표 {after['tables']}개" + (f" (직전 {len(before['pages'])}쪽, 표 {before['tables']}개)" if before else ''))
    unfinished = False
    if before:
        old, new = before['pages'], after['pages']
        moved = [i+1 for i in range(len(new)) if i >= len(old) or old[i] != new[i]]
        print(f'글이 달라졌거나 밀린 쪽 {len(moved)}개' + (f' (첫 쪽 {moved[0]})' if moved else ''))
        notes = Path(path).with_suffix('.기록.json')
        record = load_json(notes) if notes.is_file() else {}
        if some := covering(path, record):
            print(f"글 위에 그림이나 도형을 얹어 둔 사업 가운데 글을 고친 것 {len(some)}개. 줄이 움직여 그림이 글을 가리지 않는지 그 쪽을 눈으로 보세요. {', '.join(some[:15])}")
        covers_ = [squeeze(v)[0] for v in record.get('새부서표지', {}).values()]          # 일부러 세운 새 부서의 표지
        fresh = [(f"{x['번호']} {x['이름']}".strip(), spans(x['범위'])) for x in record.get('사업', []) if x.get('범위') and not x.get('처음범위')]          # 새로 넣은 사업은 견줄 앞 모양이 없어 lengths에 없다
        empty = [n for n in newly_empty(old, new) if not (new[n-1] and any(squeeze(new[n-1])[0] in c or c in squeeze(new[n-1])[0] for c in covers_ if c))]
        thin = thin_pages(old_path) if any(new[n-1] for n in empty) else set()
        if empty := [n for n in empty if new[n-1] not in thin]:
            made = {}
            for sec, root in each_section(path) if fresh else ():
                for name, where in fresh:
                    made[name] = made.get(name, '')+''.join(re.sub(r'\s', '', text(p)) for s, lo, hi in where if s == sec for p in root.findall(P+'p')[lo:hi])

            def whose(n):           # 그 쪽에 놓인 사업. 없으면 바로 앞 쪽에서 끝난 사업, 그것도 아니면 그 글이 든 새 사업
                return next((names[k] for at in (n-1, n-2) for k, v in after['lengths'].items() if v.first <= at < v.first+v.pages),
                            next((name for name, words in made.items() if any(t and t in words for t in (new[n-1], new[n-2][-20:] if n > 1 else ''))), ''))

            def pushed(n):          # 그 쪽 바로 앞의 세 쪽에서 글이 바뀐 고침. 줄이 늘어 표를 밀어냈을 수 있다
                pages, hits = [re.sub(r'\s', '', page) for page in new[max(0, n-4):n]], {}
                for r in record.get('고침', []):
                    parts = [re.sub(r'\s', '', s)[:24] for s in re.split(r'[|\n]', str(r.get('바꿀') or ''))] if r.get('순번') and r.get('작업') not in ('메모', '참고', '새 사업') else []
                    if best := max((len(s) for s in parts if len(re.findall('[가-힣]', s)) > 3 and any(s in page for page in pages)), default=0):          # '10'은 '10월'에도 맞는다
                        hits[f"고침 {r['순번']}"] = best
                return sorted(hits, key=hits.get, reverse=True)[:5]

            print(f"거의 빈 쪽이 새로 {len(empty)}개 생겼습니다. 그림으로 보세요. " + ', '.join(f"{n}쪽({', '.join(filter(None, (whose(n)[:30], new[n-1][:16] or '글 없음', *([] if whose(n) else pushed(n)))))})" for n in empty[:30]))
        if fitted and (short := newly_short(old, new)):
            print(f"앞에서 넘친 몇 줄만 있는 쪽이 새로 {len(short)}개 생겼습니다. 전에는 뒤 사업이 이어져 있던 자리입니다. 그대로 두어도 되고, 앞의 글이나 빈 줄을 줄이면 없어집니다. "+', '.join(f"{n}쪽 '{new[n-1][:14]}'" for n in short[:12]))
        if fitted and (halves := cut_cells(path, new, record)) and (halves := {t: n for t, n in halves.items() if t not in cut_cells(old_path, old)}):          # 원래부터 갈라져 있던 칸은 뺀다
            print(f"행을 넣은 표에서 한 칸의 글이 두 쪽으로 갈라진 곳 {len(halves)}곳. 한글에서 그 행을 마우스로 조금 높여 다음 쪽으로 넘기거나, 위의 행을 조금 낮춰 당기세요. 표 속성의 '셀 단위로 나눔'은 묶은 칸이 통째로 넘어가 제목 행만 남기도 합니다. "
                  + ', '.join(f"{n}쪽 '{t[:24]}'" for t, n in [*halves.items()][:8]))
        long, added = longer(after['lengths'], before['lengths'], sent), {k: n for k, n in edited.items() if grew(after, before, k)}
        for what, rows in (('쪽이 늘어난 사업', {k: v for k, v in long.items() if v[0] > 0}), ('끝의 한두 줄만 새 쪽에 남은 사업', {k: v for k, v in long.items() if v[0] < 1})):
            if rows:
                todo = ('hwp.py fit이 빈 줄로 당길 수 있는 만큼은 당깁니다.' if not fitted else
                        '판정 파일에서 넣은 글을 줄이거나 있는 문장에 합치고 다시 반영하세요.' if added.keys() & {*rows} and what.startswith('쪽') else '')
                print(f"{what} {len({k.partition('#')[0] for k in rows})}개. {todo}".rstrip())
                print('\n'.join(grown(rows, after['lengths'], names, fitted, added, lambda k: lengthened(record, k, (spots or {}).get(k, '')))))
        if not fitted and (late := [names[k] for k in after.get('opened', ()) if k in edited and k not in long]):
            print(f"파일을 열면 끝의 몇 줄이 다음 쪽으로 가는 사업 {len(late)}개. hwp.py fit이 고칩니다. {', '.join(late[:20])}")
        unfinished = any(whose(n) for n in empty) or any(near(*v) for v in long.values())          # 앞장과 부록의 빈 쪽은 알리기만 한다
        if alone := [spot for spot in stranded(after, before) if fitted or spot[0] not in long]:
            print(f"쪽 끝에 제목만 남은 곳 {len(alone)}곳. "+('앞의 글을 한두 줄 줄이거나 늘려 보세요.' if fitted else 'hwp.py fit이 제목도 아래 글과 함께 넘깁니다.'))
            unfinished = True
            print('\n'.join(f"  {names[k]}: '{words[:40]}'만 남고 그 아래의 {'표는' if below == '표' else '글은' if below == '글' else '그림은'} 다음 쪽으로 갔습니다." for k, words, _, _, below in alone))
        if fitted and (old := stranded(after, before, True)):
            print(f"원래부터 쪽 끝에 제목만 남아 있던 곳 {len(old)}곳은 그대로 두었습니다. "+', '.join(f"{names[k][:20]} '{words[:20]}'" for k, words, *_ in old[:8]))
    tight = new_tight(after, before)
    cells = [(k, v) for k, v in tight.items() if len(k) == 5]
    boxes = [(k, v) for k, v in tight.items() if len(k) == 3]
    if cells:
        print(f"글이 잘려 보일 수 있는 칸 {len(cells)}곳{'' if before else '(원래 좁던 칸까지 센 수)'}. "+('한글에서 보고 늘리거나 글을 줄이세요.' if fitted else 'hwp.py fit으로 칸 높이를 늘릴 수 있습니다.'))
        print('\n'.join(f'  {s}/{i}#{t}:{r},{c}  {words[:50]}' for (s, i, t, r, c), (_, words) in cells[:15]))
    if boxes:
        print(f'글이 넘치는 글상자 {len(boxes)}곳. 글상자는 저절로 커지지 않으니 글을 줄이세요.')
        print('\n'.join(f'  {s}/{i} {n}  {words[:50]}' for (s, i, n), (_, words) in boxes[:15]))
    if not fitted and before and (bad := [*(v[1] for k, v in after['clipped'].items() if k not in tight), *after['torn'].values()]):
        print(f"글자가 잘리거나 두 쪽에 걸쳐 갈라진 제목 상자 {len(bad)}곳. 원래부터 그런 것도 있습니다. hwp.py fit이 함께 고칩니다. " + quoted(bad))
    if fitted and after['torn']:
        print(f"두 쪽에 걸쳐 갈라진 제목 상자가 아직 {len(after['torn'])}곳 있습니다. 이 파일로 fit을 한 번 더 하면 다음 쪽에서 시작하게 합니다. " + quoted(after['torn'].values()))
    was = set(squeezed(old_path)) if old_path else set()
    if pressed := {t: at for t, at in squeezed(path).items() if t not in was}:
        print(f"글자가 눌려 겹쳐 보일 칸 {len(pressed)}곳. 칸이 넓은 표를 본보기로 고르거나 글을 줄이세요.")
        print('\n'.join(f'  {at}  {t[:50]}' for t, at in list(pressed.items())[:15]))
    return unfinished or bool(cells or boxes)


def shares(items, n):
    """일거리를 n묶음으로 나눈다. 큰 파일이 한쪽에 몰리지 않게 크기 순서로 번갈아 담는다."""
    ranked = sorted(items, key=lambda f: -Path(f).stat().st_size)
    return [ranked[k::n] for k in range(min(n, len(ranked)))]


def check_folder(a):
    """폴더 안의 HWPX가 열리고 저장되는지 본다. 잘린 칸은 나누기 전 전체 문서에서 이미 보았다."""
    files, bad, unseen = sorted(a.src.rglob('*.hwpx')), 0, 0
    if not files:
        raise Problem(f'{a.src}에 HWPX가 없습니다.')
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp, ThreadPoolExecutor(2) as pool:
        out = {f: str(Path(tmp)/f'{n}.hwpx') for n, f in enumerate(files)}
        parts = shares(files, min(2, ROOM))
        jobs = [pool.submit(hangul_all, _reread, [(str(f), out[f]) for f in part], a.seconds) for part in parts]
        done = {f: r for part, job in zip(parts, jobs, strict=True) for f, r in zip(part, job.result(), strict=True)}
        # 한글이 제때 뜨지 않은 것은 파일 탓이 아니다. 하나씩 차례로 한 번 더 본다.
        if (again := [f for f in files if not done[f][0]]) and not all(STUCK in str(done[f][1]) for f in files):
            done.update(zip(again, hangul_all(_reread, [(str(f), out[f]) for f in again], a.seconds), strict=True))
        for f in files:
            ok, value = done[f]
            r = whole(f, out[f], value) if ok else None
            if r and not broken(r):
                bare = [] if f.stem == '앞장과 부록' else [(n, s) for n, s in enumerate(value, 1) if 1 < n < len(value) and len(s) < 40 and (s or n > 2) and not NOTE_PAGE.fullmatch(squeeze(s)[0])]
                full = drawn(f, [s for _, s in bare if s])
                thin = [f"{n}쪽('{s[:14]}')" for n, s in bare if s not in full]
                print(f"정상  {f.stem}  {len(value)}쪽, 표 {r['tables']}개"+f". 거의 빈 쪽 {', '.join(thin[:20])}{f' 외 {len(thin)-20}쪽' if len(thin) > 20 else ''}: 표나 글이 길어져 밀린 것이면 앞의 빈 줄을 빼세요."*bool(thin))
            elif not ok and STUCK in str(value):
                print(f'?  {f.stem}: 한글이 뜨지 않아 보지 못했습니다.')
                unseen += 1
            else:
                print(f'✗ {f.stem}: {broken(r) if r else value}')
                bad += 1
    late = f'{unseen}개는 한글이 뜨지 않아 확인하지 못했습니다. {next(str(v) for ok, v in done.values() if not ok and STUCK in str(v))}' if unseen else ''
    if bad or unseen:
        raise (Problem if bad else NoHangul)(' '.join(filter(None, (f'{len(files)}개 가운데 {bad}개를 보내면 안 됩니다.' if bad else '', late))))


# ── 쪽 당기기 ──
def paragraphs(path):
    """구역마다 문단의 (글, 빈 줄인가, 쪽 나눔이 걸렸나, 저장된 배치에서 쪽 맨 위인가)"""
    out = {}
    for sec, root in each_section(path):
        tops = [(p, p.find(P+'linesegarray/'+P+'lineseg')) for p in root.findall(P+'p')]
        out[sec] = [(text(p), blank(p), p.get('pageBreak') == '1', seg is not None and seg.get('vertpos') == '0') for p, seg in tops]
    return out


def programs_of(a):
    """기록에 남은 사업 가운데 고친 뒤와 앞의 범위를 함께 갖는 것과, 앞뒤 문서의 문단. 기록이 없거나 문서와 맞지 않으면 알리고 사업은 보지 않는다."""
    notes, nothing = a.src.with_suffix('.기록.json'), ([], {}, {})
    if not a.before:
        return nothing
    if not notes.is_file():
        print(f'{notes.name}이 곁에 없어 쪽이 늘어난 사업을 찾거나 당기지 못합니다. apply.py로 만든 파일이면 기록도 같은 이름으로 같은 폴더에 두고 다시 하세요.')
        return nothing
    record, old, new = load_json(notes), paragraphs(a.before), paragraphs(a.src)
    was, now = ({str(s): len(rows) for s, rows in doc.items()} for doc in (old, new))
    programs = [x for x in (*record.get('사업', []), *record.get('표지', [])) if x.get('처음범위')]          # 부서 표지도 제 쪽을 넘치는지 본다
    if record.get('처음문단수', was) != was or any(hi > was.get(str(s), 0) for x in programs for s, _, hi in spans(x['처음범위'])):
        raise Problem(f'--before에는 사업표를 만든 계획서(apply.py에 준 파일)를 주세요. 문단 수가 그 계획서와 다릅니다. {a.before.name}')
    if record.get('문단수', now) != now:
        print('apply.py로 만든 뒤에 글을 고쳐 문단 수가 달라졌습니다. 쪽이 늘어난 사업을 찾거나 당기지 못합니다.')
        return nothing
    return programs, old, new


def same_turns(old, new, turns, turned):
    """고치기 전 문서에서 쪽이 바뀌는 자리마다 고친 문서의 같은 자리. 그대로 남은 글을 표지로 삼아,
    두 표지 사이에서 쪽이 바뀌는 자리의 수가 앞뒤 같을 때만 차례로 짝짓는다."""
    was, now = ([n for n, row in enumerate(side) if row[0]] for side in (old, new))       # 빈 줄은 견주지 않는다
    same = [(was[i+n], now[k+n]) for i, k, size in SequenceMatcher(None, [old[n][0] for n in was], [new[n][0] for n in now], False).get_matching_blocks() for n in range(size)]
    between = defaultdict(lambda: ([], []))
    for side, spots in enumerate((turns, turned)):
        for n in spots:
            between[bisect_left(same, n, key=lambda pair: pair[side])][side].append(n)
    return {n: m for before, after in between.values() if len(before) == len(after) for n, m in zip(before, after, strict=True)}


def parts_of(a):
    """사업을 저마다 제 쪽이 있는 토막으로 나눈다. 쪽 나눔이나 새 구역, 빈 줄로 쪽을 채워 쪽 맨 위에 오게 한 글에서 자른다.
    고친 문서에서 같은 자리를 찾지 못하면 자르지 않는다.
    ({토막: 고친 뒤 범위}, {토막: 고치기 전 범위}, {토막: 부를 이름}, {글이 바뀐 토막: 거기서 처음 바뀐 문단의 차례}). 토막의 이름은 사업 번호이고, 둘째부터는 '1#1', '1#2'처럼 붙인다."""
    (programs, old, new), now, was, names, edited = programs_of(a), {}, {}, {}, {}
    tops = [top for rows in old.values() for *_, top in rows]
    laid = sum(tops) < len(tops)/2              # 배치가 계산되지 않은 문서는 모두 쪽 맨 위라고 적혀 있다

    def area(spots):
        return joined((s, min(i for k, i in spots if k == s), max(i for k, i in spots if k == s)+1) for s in sorted({k for k, _ in spots}))

    def turns(rows, spots, top=lambda row: True):       # 빈 줄이 한둘이면 우연히 쪽 맨 위에 온 글일 수 있다
        return [n for n in range(1, len(rows)) if spots[n][0] != spots[n-1][0] or rows[n][2]
                or n > 2 and top(rows[n]) and not rows[n][1] and all(empty for _, empty, *_ in rows[n-3:n])]

    for x in sorted(programs, key=lambda x: spans(x['범위'])[0]):
        first, last = ([(s, i) for s, lo, hi in spans(x[k]) for i in range(lo, hi)] for k in ('처음범위', '범위'))
        s, i = first[-1]
        if i+1 < len(old[s]) and not (old[s][i+1][2] or laid and old[s][i+1][3]):           # 뒤쪽 빈 줄은 뺀다. 바로 뒤의 글이 새 쪽에서 시작하면 넣는다. 빈 줄만 넘쳐도 빈 쪽이 생긴다
            for doc, spots in ((old, first), (new, last)):
                while len(spots) > 1 and doc[spots[-1][0]][spots[-1][1]][1]:
                    spots.pop()
        rows, made = [old[s][i] for s, i in first], [new[s][i] for s, i in last]
        cuts, twin = turns(rows, first, lambda row: laid and row[3]), same_turns(rows, made, turns(rows, first), turns(made, last))
        edges = [(0, 0), *((n, twin[n]) for n in cuts if n in twin), (len(rows), len(made))]
        for n, ((i, k), (j, m)) in enumerate(zip(edges, edges[1:])):
            part, head = x['번호'] or x['이름'], next((words for words, *_ in made[k:m] if words), '')
            part += f'#{n}' if n else ''
            was[part], now[part] = area(first[i:j]), area(last[k:m])
            if [words for words, *_ in rows[i:j] if words] != [words for words, *_ in made[k:m] if words]:
                edited[part] = [a for op, *_, a, b in SequenceMatcher(None, [row[0] for row in rows[i:j]], [row[0] for row in made[k:m]], False).get_opcodes() if op != 'equal' and b > a] or [0]
            names[part] = f"{x['번호']} {x['이름']}".strip()+(f"('{head[:16]}'부터)" if n else '')
    return now, was, names, edited


def next_part(key):
    """같은 사업에서 바로 뒤에 이어지는 토막의 이름"""
    name, _, n = key.partition('#')
    return f'{name}#{int(n or 0)+1}'


def first_and_last(path, ranges):
    """토막마다 첫 문단과 마지막 문단. 문서 전체에서 몇 번째 문단인지로 센다."""
    base, count = {}, 0
    for sec, root in each_section(path):
        base[sec], count = count, count+len(root.findall(P+'p'))
    return {key: (base[found[0][0]]+found[0][1], base[found[-1][0]]+found[-1][2]-1) for key, value in ranges.items() for found in [spans(value)]}


# ── 쪽 배치 읽기 ──
class Row(NamedTuple):
    """한글이 배치를 계산한 문서의 본문 문단 하나"""
    at: tuple           # (구역, 문단)
    lines: list         # 줄마다 (쪽 안의 위치, 높이, 줄 사이)
    full: int           # 한 쪽에 글이 들어가는 높이
    held: bool          # 쪽 나눔이 걸렸나
    kind: str           # 글이나 개체가 없으면 '', 아니면 '글', '상자'(한 줄짜리 작은 표나 글상자), '표', '그림'
    words: str
    mark: str           # 글이 시작하는 번호나 글머리의 종류
    soft: bool          # 높이를 줄일 수 있는 빈 줄인가
    over: bool          # 자리 차지 개체가 들었나. 한글은 그것이 시작한 쪽만 알려 준다


class Length(NamedTuple):
    """토막 하나가 쪽에 놓인 모양"""
    pages: int          # 몇 쪽에 걸쳐 있나
    need: int           # 한 쪽 줄이려면 낮춰야 할 높이
    loose: int          # 줄일 수 있는 빈 줄 높이
    line: int           # 본문 한 줄의 높이
    first: int          # 첫 쪽
    start: str = ''     # 쪽의 처음에서 시작하면 '맨 위', 앞의 글에 이어 시작하고 그 쪽에 제목만 있으면 '제목만'
    tail: int = 0       # 끝의 한두 줄만 새 쪽에 있으면 그 줄 수. 줄 위치로 쪽을 셀 수 없는 글(단을 나눈 글 따위)이면 -1
    stack: tuple = ()   # 줄마다 (높이, 줄 사이, 줄일 수 있는 빈 줄인가, 새 쪽을 여나, 자리 차지 표인가, 몇 번째 문단인가)
    top: int = 0        # 첫 줄이 놓인 자리
    full: int = 65000   # 한 쪽에 글이 들어가는 높이

    def high(self):         # 자리 차지 표는 쪽에서 갈라진 모양에 따라 적힌 줄이 달라지므로 표의 높이로 센다
        return sum(size+gap for size, gap, soft, _, over, _ in self.stack if not over and not soft)+sum({at: over for *_, over, at in self.stack}.values())

    def repaged(self, ratio=1., cut=0, spot=0):
        """빈 줄을 ratio로 낮추고 spot째 문단에서 cut만큼 줄였을 때의 쪽 수. 쪽에 꼭 맞던 표는 한 줄만 늘어도 통째로 밀리므로 줄을 다시 쌓아 본다."""
        y, n, left = self.top, 1, cut
        for size, gap, soft, new, over, at in self.stack:
            size, gap = (size*ratio, gap*ratio) if soft else (size, gap)
            if new:
                n, y = n+1, 0
            if left and at >= spot:
                y, left = y-left, 0
            if not new and not over and y > 0 and y+size > self.full:
                n, y = n+1, 0
            y += size+gap
            while over and y-gap > self.full:
                n, y = n+1, y-self.full
        return n

    def sure(self):
        """다시 쌓아 본 쪽 수가 잰 것과 같은가. 단을 나눈 글처럼 쌓을 수 없는 것은 어림으로 셈한다."""
        return bool(self.stack) and self.repaged() == self.pages


NUMBERED = re.compile(r'(\(?)(?:(\d{1,2}(?:-\d{1,2})*)|([가나다라마바사아자차카타파하])|([Ⅰ-Ⅻ]|[IVX]{1,4}))([.)])(?!\d)')
FIRM = re.compile('[(1가Ⅰ①■□▣◆◇◈●○◎◉◯〇❍❑❏▶▷]|NUMBER|OUTLINE')           # 제목에 쓰는 번호와 글머리. '-'와 '·'는 내용에 쓴다
ENDED = re.compile(r'([.!?,;]|다|함|됨|것|[있없같않많]음|(?<![모책담선위게레라타])임|를|및|며|하고|하여|되어|에서|으로|위해|통해|있는|하는|되는)$')


def mark_of(words):
    """'1.'과 '2.'처럼 같은 종류의 번호나 글머리는 같은 글로 돌려준다."""
    if m := NUMBERED.match(words):
        return m[1]+(re.sub(r'\d+', '1', m[2]) if m[2] else '가' if m[3] else 'Ⅰ')+m[5]
    first = '①' if '①' <= words[:1] <= '⑳' else '○' if re.match(r'[ㅇo]\s', words) else words[:1]
    return first if first == '①' or not first.isalnum() and first not in '(<[{〈《「『【〔"\'“‘' else ''


def rows_of(laid):
    """배치가 계산된 문서의 본문 문단들. 구역을 넘어 이어서 센다."""
    with zipfile.ZipFile(laid) as z:
        shapes = list(parse(z.read(HEAD)).iter(H+'paraPr'))
    auto = {q.get('id'): m.get('type')+m.get('level', '0') for q in shapes if (m := q.find(H+'heading')) is not None and m.get('type', 'NONE') != 'NONE'}
    fixed = {q.get('id') for q in shapes if any(gap.get('type') in ('FIXED', 'AT_LEAST') for gap in q.iter(H+'lineSpacing'))}       # 글자를 줄여도 줄 높이가 그대로다
    out = []
    for sec, root in each_section(laid):
        full, spots = placed(root)
        for i, (p, lines) in enumerate(zip(root.findall(P+'p'), spots, strict=True)):
            words, held, shape = text(p), p.get('pageBreak') == '1', p.get('paraPrIDRef')
            if all(c.tag in (P+'t', P+'ctrl', P+'secPr') for c in p.iterfind(P+'run/*')):
                kind = '글' if words else ''
            else:
                kind = '표' if any(len(t.findall(P+'tr')) > 1 for t in outer_tables(p)) else '상자' if 0 < len(words) <= 120 and not own_text(p) else '그림'
            out.append(Row((sec, i), lines, full, held, kind, said(p) if kind == '상자' else words, auto.get(shape) or mark_of(words), blank(p) and not held and shape not in fixed, pushing(p)))
    return out


def opens(rows, n):
    """n번째 문단이 새 쪽의 첫 글인가"""
    if not n or rows[n].held or rows[n].at[0] != rows[n-1].at[0]:
        return True
    return bool(rows[n].lines and rows[n-1].lines) and (not rows[n].lines[0][0] or rows[n].lines[0][0] < rows[n-1].lines[-1][0])


def group_title(rows, owned, n):
    """사업 제목 바로 위에 묶음 제목 상자가 있으면 그 차례, 없으면 제목의 차례"""
    top = n
    for i in range(n-1, -1, -1):
        if i in owned or rows[i+1].held or rows[i].at[0] != rows[n].at[0] or rows[i].kind not in ('', '상자'):
            break
        top = i if rows[i].kind else top
    return top


def heads(a, b, order):
    """문단 a가 그다음 글 b의 제목인가. 짧고 문장으로 끝나지 않으며, 바로 뒤가 표이거나, 번호로 시작하고 뒤의 글이 그 아래 단계다. 잘못 알리느니 놓치는 쪽을 고른다."""
    if a.kind != '글' or len(a.words) > (40 if a.mark else 24) or ENDED.search(a.words) or a.mark in tuple('※*☞★☆'):         # 번호 없이 길면 앞줄에서 이어진 글이다
        return False
    if a.words[0] not in '(<[〈【' and re.search(r':\s*\S', a.words):            # '대상: 전교생'은 제목이 아니라 내용이다
        return False
    return b.kind == '표' or bool(FIRM.match(a.mark)) and (b.kind == '그림' or b.kind == '글' and (not FIRM.match(b.mark) or order[b.mark] > order[a.mark]))


def length_of(rows, owned, lo, hi, first, last):
    """문단 lo~hi가 놓인 모양. owned는 사업에 든 문단들, first와 last는 첫 문단과 마지막 문단이 있는 쪽이다."""
    body, pages = rows[lo:hi+1], sheets([(i, *line) for i in range(lo, hi+1) for line in rows[i].lines]) or [[(lo, 0, 0, 0)]]
    usual = Counter(sum(row.lines[-1][1:]) for row in body if row.kind == '글' and row.lines).most_common(1)
    line, end = usual[0][0] if usual else 1760, pages[-1][-1]
    left = rows[pages[-2][-1][0]].full-sum(pages[-2][-1][1:]) if len(pages) > 1 else -line/2           # 앞쪽 끝에 남은 자리
    loose = sum(size+gap for row in body if row.soft for _, size, gap in row.lines)-end[3]*rows[end[0]].soft        # 맨 끝 빈 줄의 줄 사이는 쪽을 넘어도 된다
    count = max(last-first+1, len(pages)*bool(rows[hi].over))
    top = lo
    while not opens(rows, top) and top-1 not in owned and rows[top-1].kind in ('', '상자'):
        top -= 1
    alone = {i for i, *_ in pages[0] if rows[i].kind} <= {lo} and any(row.kind for row in body[1:])
    start = '맨 위' if opens(rows, top) else '제목만' if len(pages) > 1 and alone else ''
    texts, tail = [i for i, *_ in pages[-1] if rows[i].kind], -1
    if count == len(pages):
        after = next((i for i in range(hi+1, len(rows)) if rows[i].kind), len(rows))         # 뒤의 글이 같은 쪽에 이어지면 몇 줄만 남은 쪽이 아니다
        few = count > 1 and len(texts) < 3 and all(rows[i].kind == '글' for i in texts) and (after == len(rows) or any(opens(rows, i) for i in range(hi+1, after+1)))
        tail = len(texts) if few else 0
    stack = tuple((size, gap, row.soft, n > 0 and not k and (row.held or row.at[0] != body[n-1].at[0]), row.over, n) for n, row in enumerate(body) for k, (_, size, gap) in enumerate(row.lines))
    return Length(count, max(300, end[1]+end[2]-left), loose, line, first, start, tail, stack, pages[0][0][1], rows[hi].full)


def breaks_of(rows, top, lo, hi, order, fresh):
    """글이 흘러 쪽이 바뀐 자리마다 (앞쪽 끝에 남은 글, 그것이 다음 쪽의 제목이면 고치는 법, 함께 넘길 문단들, 다음 쪽 첫 글의 종류).
    top~lo는 묶음 제목과 사업 제목이고, fresh면 그 제목이 쪽의 처음에 있다. 제목이 아니면 고치는 법이 비어 있다."""
    def leads(i, j):
        return i <= lo or heads(rows[i], rows[j], order)

    out, pages = [], sheets([(i, *line) for i in range(top, hi+1) for line in rows[i].lines])
    for page, following in zip(pages, pages[1:]):
        here, there = ([i for i in dict.fromkeys(i for i, *_ in lines) if rows[i].kind] for lines in (page, following))
        if not here or not there or here[-1] == there[0] or any(row.held for row in rows[here[-1]+1:there[0]+1]):
            continue
        x, y, how, spots = here[-1], there[0], '', ()
        if leads(x, y):
            for i in reversed(here[:-1]):           # 제목 위의 제목까지 함께 넘긴다
                if not leads(i, x):
                    break
                x = i
            alone = fresh if x <= lo else x == here[0]           # 쪽에 제목뿐이면 넘겨도 같은 모양이다
            how = '그대로' if alone else '쪽 나눔' if x <= lo else '함께'
            spots = () if alone else (rows[top].at,) if x <= lo else tuple(row.at for row in rows[x:y])
        out.append((rows[here[-1]].words, how, spots, rows[y].kind))
    return out


def read_pages(laid, ends, where):
    """배치가 계산된 문서에서 토막마다 놓인 모양(lengths), 글이 흘러 쪽이 바뀐 자리(breaks), 사업 제목마다 바로 위의 묶음 제목(above)을 읽는다.
    ends는 토막마다 첫 문단과 마지막 문단, where는 그 문단들이 있는 쪽이다."""
    rows, owned = rows_of(laid) if ends else [], {i for lo, hi in ends.values() for i in range(lo, hi+1)}
    found = dict(lengths={}, breaks={}, above={})
    for n, (key, (lo, hi)) in enumerate(ends.items()):
        name, _, later = key.partition('#')
        top = lo if later else group_title(rows, owned, lo)
        length = length_of(rows, owned, lo, hi, *where[2*n:2*n+2])
        found['lengths'][key], found['above'][rows[lo].at] = length, rows[top].at
        if length.tail >= 0:
            marks = dict.fromkeys(row.mark for row in rows[ends.get(name, (lo, hi))[0]:hi+1])          # 먼저 나온 번호가 윗단계다
            found['breaks'][key] = breaks_of(rows, top, lo-bool(later), hi, {mark: k for k, mark in enumerate(marks)}, length.start == '맨 위')
    return found


def shrink_blanks(book, programs, ratios):
    """토막 안의 빈 줄을 비율만큼 낮춘다. 지우지 않고 글자 크기만 줄이면 간격이 고르고 문단 주소도 밀리지 않는다.
    바로 이어지는 토막은 쪽 나눔으로 붙들어, 빈 줄로 쪽을 채워 둔 제목이 앞쪽으로 딸려 올라오지 않게 한다."""
    props, made = book.head.find('.//'+H+'charProperties'), {}
    for key, ratio in ratios.items():
        for sec, lo, hi in spans(programs[key]) if ratio != 1 else ():
            for p in book.tops(sec)[lo:hi]:
                if not blank(p) or p.get('pageBreak') == '1':
                    continue
                for run in p.findall(P+'run'):
                    cid = run.get('charPrIDRef', '0')
                    if (cid, ratio) not in made:
                        item = copy.deepcopy(props[int(cid)])
                        item.set('id', str(len(props)))
                        item.set('height', str(max(100, int(int(item.get('height'))*ratio))))
                        made[cid, ratio] = item.get('id')
                        props.append(item)
                        props.set('itemCnt', str(len(props)))
                    run.set('charPrIDRef', made[cid, ratio])
                drop_lines(p)
        sec, _, end = spans(programs[key])[-1]
        if (sec, end) in [r[:2] for r in spans(programs.get(next_part(key)))]:
            book.tops(sec)[end].set('pageBreak', '1')


def meets_next(lengths, key):
    """같은 사업의 다음 토막이, 이 토막이 끝나는 쪽에서 시작하는가"""
    after = lengths.get(next_part(key))
    return after is not None and after[4] == lengths[key][4]+lengths[key][0]-1


def loosened(now, was):
    """글이 줄어 다음 토막이 제 쪽에서 딸려 올라온 토막들"""
    return [k for k in now if now[k][0] <= was[k][0] and meets_next(now, k) and not meets_next(was, k)]


def longer(now, was, sent=()):
    """제 쪽을 넘친 토막마다 (늘어난 쪽 수, 낮춰야 할 높이, 줄일 수 있는 빈 줄, 한 줄 높이). 쪽 수가 그대로여도 끝의 한두 줄만 새 쪽에 남게 된 것은 넘친 것이다.
    글이 줄어 앞쪽에 딸려 올라가 두 쪽에 걸친 것은 뺀다. 고치기 전에 제목만 앞쪽 끝에 있던 사업이 새 쪽에서 시작하게 되었으면 그 앞쪽은 세지 않는다.
    sent는 fit이 새 쪽으로 보낸 토막들이다. 앞쪽에 있던 몇 줄까지 새 쪽에 들어야 한다."""
    risen, out = {next_part(k) for k in loosened(now, was)}, {}
    for k, v in now.items():
        extra = v.pages-was[k].pages+(v.start == '맨 위' and (was[k].start != '맨 위' if k in sent else was[k].start == '제목만'))
        if k not in risen and (extra > 0 or v.tail > 0 and not was[k].tail):
            out[k] = (min(extra, 1) if v.tail > 0 else extra, v.need, v.loose, v.line)
    return out


def near(extra, need, room, line):
    """몇 줄만 넘쳤나. 한 쪽이 더 있어야 할 만큼 늘었으면 거짓이다."""
    return extra < 2 and need-(1-LEAST)*room <= 12*line


def sharing(now, key):
    """토막 key와, 그 앞에서 한 쪽을 이어 나눠 쓰는 토막들. 가까운 것부터다."""
    order, out = list(now), [key]
    for k in reversed(order[:order.index(key)]):
        if now[out[-1]].start == '맨 위' or now[k].first+now[k].pages-1 != now[out[-1]].first:
            break
        out.append(k)
    return out


def stranded(after, before, old=False):
    """새로 생긴, 제목만 쪽 끝에 남고 그 아래의 표나 글은 다음 쪽으로 간 자리 [(토막, 제목, 고치는 법, 함께 넘길 문단들, 넘어간 것)].
    고치기 전에도 그 글 다음에 쪽이 바뀌었으면 뺀다. old면 거꾸로 원래부터 그렇던 자리만 돌려준다."""
    def same(a, b):
        return SequenceMatcher(None, *(''.join(words.split()) for words in (a, b)), False).ratio() >= .8

    return [(k, *spot) for k, spots in after['breaks'].items() if k in before['breaks']
            for spot in spots if spot[1] and any(same(spot[0], words) for words, *_ in before['breaks'][k]) == old]


def pull(now, was, measure, other=lambda failed, waiting: ((), False), sent=()):
    """제 쪽을 넘친 토막의 빈 줄을 얼마나 낮추면 돌아오는지 찾는다. now와 was는 고친 뒤와 앞에 놓인 모양이고, measure({토막: 비율})는 그렇게 낮춰 다시 잰 모양이다.
    other(당길 수 없는 토막들, 아직 당겨 볼 토막들)는 빈 줄 말고 손볼 것을 손보고 (다시 당겨 볼 토막들, 다시 재야 하나)를 돌려준다. sent는 other가 새 쪽으로 보낸 토막들이다.
    한 번 재는 데 몇십 초가 걸리므로 네 번까지만 잰다."""
    tried, times, lost = dict.fromkeys(loosened(now, was), 1), Counter(), set()
    for turn in range(4):
        new, busy, failed, long = {}, None, [], longer(now, was, sent)            # busy: 이번에 당길 토막이 끝나는 쪽
        for k, (extra, need, room, line) in long.items():
            end, size = now[k].first+now[k].pages-1, tried.get(k, 1)
            if now[k].first == busy:            # 앞 토막을 당기면 따라 올라오므로 기다린다
                busy = end
                continue
            need += times[k]*line/2             # 어림으로 모자랐으면 여유를 더 두고 다시 셈한다
            sure = now[k].sure()
            fits = next((r/100 for r in range(99, int(100*LEAST/size)-1, -1) if now[k].repaged(r/100, -times[k]*line/2) < now[k].pages), None) if sure else 1-need/room if room else None
            if k in lost or times[k] > 2 or extra > 1 or not room or size == LEAST or fits is None or not sure and need-room*(1-LEAST/size) > line/2:
                failed += [k]*(k not in lost)
                lost.add(k)                     # 당길 수 없는 토막의 빈 줄은 건드리지 않는다
                tried.pop(k, None)
                continue
            new[k] = LEAST if times[k] == 2 else max(LEAST, int(100*size*fits)/100)
            times[k], busy = times[k]+1, end
        again, more = other(failed, long.keys()-lost)
        for k in again:
            lost.discard(k)
            times[k] = 0
        if not new and not more and (turn or not tried):
            break
        tried.update(new)
        now = measure(tried)
    left = longer(now, was, sent)
    return {k: ratio for k, ratio in tried.items() if k not in left}


def corner(book, parts, wanted):
    """재어 볼 사업이 든 쪽들만의 문단 범위. 300쪽을 다시 펼치면 한 번에 몇십 초가 걸리지만 넘친 사업만 떼면 몇 초면 된다.
    묶음 제목이나 앞 사업과 한 쪽을 쓰면 배치가 달라지고, 뒤에 이어지는 사업은 함께 밀린다. 앞뒤로 쪽 나눔이 있는 곳까지 담는다."""
    need, runs = {k.partition('#')[0] for k in wanted}, []
    turned = {sec: [0, *(i for i, p in enumerate(book.tops(sec)) if p.get('pageBreak') == '1'), len(book.tops(sec))] for sec in book.sections}
    for sec, lo, hi in sorted(r for k, v in parts.items() if k.partition('#')[0] in need for r in spans(v)):
        lo, hi = max(i for i in turned[sec] if i <= lo), min(i for i in turned[sec] if i >= hi)
        if runs and runs[-1][0] == sec and lo <= runs[-1][2]:
            runs[-1] = (sec, runs[-1][1], max(hi, runs[-1][2]))
        else:
            runs.append((sec, lo, hi))
    return runs


def replaced(parts, runs):
    """{토막: 떼어 낸 문서에서의 범위}. 구역은 0부터 다시 센다."""
    out, new = {}, {sec: n for n, sec in enumerate(sorted({sec for sec, *_ in runs}))}
    for k, value in parts.items():
        found = []
        for sec, lo, hi in spans(value):
            ahead = 0
            for s, a, b in runs:
                if s == sec and a <= lo and hi <= b:
                    found.append((new[sec], ahead+lo-a, ahead+hi-a))
                ahead += (b-a)*(s == sec)
        if len(found) == len(spans(value)):
            out[k] = joined(found)
    return out


def back(runs, sec, i):
    """떼어 낸 문서의 문단이 원래 문서에서 있던 자리"""
    sec = sorted({s for s, *_ in runs})[sec]
    for _, lo, hi in (r for r in runs if r[0] == sec):
        if i < hi-lo:
            return sec, lo+i
        i -= hi-lo


def grew(after, before, k):
    """글이 반 줄 넘게 늘어난 토막인가. 요일이나 낱말만 고친 것은 아니다."""
    a, b = after['lengths'].get(k), before['lengths'].get(k)
    return a is None or b is None or a.high()-b.high() > a.line/2


def lengthened(record, part, where=''):
    """그 토막의 글을 늘린 고침의 순번. 많이 늘린 것부터. 바로 위의 묶음 제목이 두 줄이 되어도 아래 사업이 밀린다. where는 그 토막의 고치기 전 범위. 없으면 사업 전체다."""
    key, _, later = part.partition('#')
    x = next((x for x in (*record.get('사업', []), *record.get('표지', [])) if key == (x['번호'] or x['이름'])), {})
    mine, more = ','.join(filter(None, (where or x.get('처음범위'), not later and x.get('제목묶음') and f"{x['제목묶음']}-{x['제목묶음']}"))), {}
    for r in (r for r in record.get('고침', []) if r.get('순번') and r.get('작업') in ('넣기', '행 넣기', '칸', '바꾸기', '모두 바꾸기', '옮기기', '베끼기')):
        made, old = (len(re.sub(r'\s', '', str(r.get(k) or ''))) for k in ('바꿀', '지금'))
        places = [m for at in r.get('곳') or [str(r.get('위치') or '')] if (m := re.match(r'(\d+)/(\d+)', at))] if r['작업'] not in ('옮기기', '베끼기') else []
        count = sum(covers(mine, int(m[1]), int(m[2])) for m in places) if mine else 0
        count = count or (r['작업'] in ('옮기기', '베끼기') and not later and r.get('놓인사업', r.get('사업')) == key)          # 글을 내보낸 사업이 아니라 받은 사업
        if (n := count*(made-old if places and r['작업'] not in ('넣기', '행 넣기') else made or old)) > 0:
            more[r['순번']] = n
    return sorted(more, key=more.get, reverse=True)


def grown(long, now, names, fitted, edited=None, because=lambda k: ()):
    """제 쪽을 넘친 토막마다 몇 줄을 줄이면 제 쪽에 들어가는지. 빈 줄을 낮춰 당길 수 있는 몫은 뺀다. edited({넣은 글이 있는 토막: 처음 바뀐 문단})를 주면, 넣은 글이 없는 사업에는 무엇에 밀렸는지 말한다."""
    out, pushed = [], {next_part(k) for k in long if meets_next(now, k)}        # 앞 토막에 밀린 것은 앞 토막을 줄이면 따라 돌아온다
    for k, v in long.items():
        if k in pushed:
            continue
        extra, need, room, line = v
        cut, far, by = math.ceil((need-(1-LEAST)*room)/line), not near(*v), k
        if extra < 2 and now[k].sure():            # 빈 줄을 다 낮추고도 몇 줄을 더 줄여야 한 쪽이 주나
            fewer = next((n for n in range(13) if any(now[k].repaged(LEAST, n*line, spot) < now[k].pages for spot in (edited or {}).get(k, [0]))), None)
            cut, far = (cut, True) if fewer is None else (fewer, False)
        says = ('많이 늘었으니 그대로 두어도 됩니다.' if far else
                f'{max(cut, 1)}줄을 줄이면 제 쪽에 들어갑니다.'+' 빈 줄은 이미 낮췄으니 글이 있는 줄을 줄이세요.'*fitted if cut > 0 or fitted else '빈 줄을 낮추면 제 쪽에 들어갑니다.')
        if fitted and edited is not None and k not in edited and extra > 0:          # 글을 줄여 끝의 한두 줄만 남은 것은 밀린 것이 아니다
            by = next((j for j in sharing(now, k) if j in edited), None)
            says = (f'앞에 있는 {names[by]}의 글에 밀렸습니다. '+'거기서 '*(not far) if by else '넣은 글은 없는데 앞의 글이나 제목 상자가 바뀌어 밀렸습니다. ')+says
        if by and not far and (some := because(by)):
            says += f" 글을 늘린 고침은 {', '.join(map(str, some[:8]))}번입니다."
        out.append((extra, cut, f'  {names[k]}: '+(f'끝의 {now[k].tail}줄이 새 쪽에 있습니다. ' if extra < 1 else '')+says))
    return [says for *_, says in sorted(out)]


def keep_next(book, places):
    """문단들에 '다음 문단과 함께'를 켠다. 문단 모양을 베껴 목록 맨 끝에 붙인다."""
    shapes, made = book.head.find('.//'+H+'paraProperties'), {}
    for sec, i in places:
        p = book.tops(sec)[i]
        if (old := p.get('paraPrIDRef')) not in made:
            shape = copy.deepcopy(shapes[int(old)])
            shape.set('id', str(len(shapes)))
            rule = shape.find(H+'breakSetting')
            if rule is None:
                shape.insert(1, rule := shape.makeelement(H+'breakSetting', breakLatinWord='KEEP_WORD', breakNonLatinWord='BREAK_WORD', widowOrphan='0', keepLines='0', pageBreakBefore='0', lineWrap='BREAK'))
            rule.set('keepWithNext', '1')
            shapes.append(shape)
            shapes.set('itemCnt', str(len(shapes)))
            made[old] = shape.get('id')
        p.set('paraPrIDRef', made[old])


class Fitting:
    """새 파일에서 바꿀 것을 적어 두고, 넘친 사업만 떼어 재어 보며 고르고, 다 정하면 한 번에 만든다."""

    def __init__(self, a):
        self.a = a
        self.now, self.was, self.names, self.edited = parts_of(a)
        self.after, self.before = both(a, False, self.now, self.was)
        self.cells = {k: v for k, v in new_tight(self.after, self.before).items() if len(k) == 5}           # 글을 고쳐서 잘리게 된 칸
        clipped, self.tops = {k: v for k, v in self.after['clipped'].items() if k not in self.cells}, {*self.after['above'].values()}          # tops는 사업 바로 위의 묶음 제목들
        self.titles = {k: v for k, v in clipped.items() if not self.now or k[:2] in self.tops or any(covers(where, *k[:2]) for where in self.now.values())}          # 원래부터 글자가 잘리던 제목 상자
        self.outside = {k: v for k, v in clipped.items() if k not in self.titles}           # 사업 밖(앞장, 부록)의 것. 늘렸다가 그 쪽이 넘쳐도 알 수 없어 그대로 둔다
        self.turned, self.held = {}, {}             # 새 쪽에서 시작하게 할 제목 {자리: (글, 갈라졌나)}, 아래 글과 함께 넘길 제목 {자리: (글, 토막, 문단들, 그때 이미 넘쳤나)}
        self.small, self.stuck, self.sent = {}, set(), set()          # 늘리려다 만 제목 상자, 넘기려다 만 제목의 자리, 새 쪽으로 보낸 토막
        self.alone = {}         # 제목만 앞쪽에 있을 때 그 토막의 쪽 수
        self.tried = []         # 잴 때마다의 [빈 줄 비율, 함께 넘긴 제목, 늘린 제목 상자, 잰 모양, 새 쪽으로 보낸 제목]
        self.seen, self.fresh = self.after, bool(self.cells or self.titles)         # 마지막으로 잰 것, 아직 재지 않은 것이 있나
        long = self.first = longer(self.after['lengths'], self.before['lengths'])           # 고치기만 했는데 벌써 넘친 토막. 나머지가 넘치면 fit이 한 일 때문이다
        self.touched = {*long, *loosened(self.after['lengths'], self.before['lengths']), *(self.owner(*k[:2]) for k in (*self.cells, *self.titles))}
        self.look(long)

    def owner(self, sec, i):
        """그 문단이 든 토막. 묶음 제목이면 바로 뒤에 오는 토막"""
        return min(((lo, k) for k, where in self.now.items() for s, lo, hi in spans(where) if s == sec and hi > i), default=(0, None))[1]

    def look(self, waiting):
        """마지막으로 잰 문서에서 두 쪽에 갈라진 제목 상자와 제목만 쪽 끝에 남은 자리를 찾아, 다음 쪽으로 보낼 것에 적는다.
        아직 당겨 볼 토막(waiting)은 당기면 풀릴 수 있으니 둔다."""
        long, measured = longer(self.seen['lengths'], self.before['lengths'], self.sent), not self.fresh
        sent = {self.seen['above'].get(at, at): (words, True) for at, words in self.seen['torn'].items()}
        if self.seen is self.after and (self.cells or self.titles):         # 칸을 늘리면 쪽이 달라진다. 늘려서 다시 잰 모양을 보고 정한다. 앞장과 부록은 다시 재지 않으므로 바로 정한다
            self.turned.update({at: v for at, v in sent.items() if at not in self.tops and not any(covers(where, *at) for where in self.now.values())})
            self.touched = {*self.touched, *(self.owner(*at) for at in sent), *(k for k, *_ in stranded(self.seen, self.before))}-{None}
            return
        for k, words, how, ats, _ in stranded(self.seen, self.before):
            if k in waiting or not ats or ats[0] in self.stuck:
                continue
            if how == '쪽 나눔':
                sent[ats[0]] = words, False
                self.alone[ats[0]] = self.seen['lengths'][k].pages
            elif ats[0] in self.held:
                if measured:            # 켜고 다시 쟀는데도 그대로 남아 있다
                    del self.held[ats[0]]
                    self.stuck.add(ats[0])
            else:
                self.held[ats[0]] = words, k, ats, k in long
                self.fresh = True
        new = {at: v for at, v in sent.items() if at not in self.turned and (v[1] or at not in self.stuck)}
        self.turned.update(new)
        self.sent |= self.owners(new)
        self.fresh |= bool(new)
        self.touched = {*self.touched, *(self.owner(*at) for at in (*new, *self.held))}-{None}

    def undo(self, k):
        """토막 k가 몇 줄 넘쳤을 때, 하지 않아도 되는 일을 되돌린다. 원래 잘리던 제목 상자를 늘린 것과 제목을 다음 쪽으로 넘긴 것이다. 되돌린 것이 있으면 참"""
        parts = sharing(self.seen['lengths'], k)            # 한 쪽을 나눠 쓰는 앞 사업에서 늘린 것도 뒤를 민다
        titles = {at: v for at, v in self.titles.items() if self.owner(*at[:2]) in parts}
        held = [at for at, (_, part, _, over) in self.held.items() if part in parts and not over]
        self.small.update(titles)
        self.stuck.update(held)
        self.titles = {at: v for at, v in self.titles.items() if at not in titles}
        self.held = {at: v for at, v in self.held.items() if at not in held}
        turned = {at for at, (_, torn) in self.turned.items() if not torn and (j := self.owner(*at)) in parts and self.seen['lengths'][j].pages >= self.alone.get(at, 0)}
        self.leave(turned)
        self.stuck |= turned
        self.fresh |= bool(titles or held or turned)
        return bool(titles or held or turned)

    def leave(self, spots):
        """새 쪽으로 보내려던 제목을 제자리에 둔다."""
        self.turned = {at: v for at, v in self.turned.items() if at not in spots}
        self.sent &= self.owners(self.turned)

    def owners(self, turned):
        """쪽 끝에 남은 제목을 새 쪽으로 보낸 토막들. 갈라진 제목 상자는 어차피 새 쪽에서 시작해야 하므로 넘쳤는지 따지지 않는다."""
        return {self.owner(*at) for at, (_, torn) in turned.items() if not torn}

    def other(self, failed, waiting):
        """빈 줄을 낮추는 것 말고 할 일을 한다. 당길 수 없는 토막에서는 되돌릴 것을 되돌려 다시 당겨 보고, 되돌릴 것이 없으면 처음 모양 그대로 두고 제목만 손본다."""
        long = longer(self.seen['lengths'], self.before['lengths'], self.sent)
        again = {k for k in failed if (near(*long[k]) or k not in self.first) and self.undo(k)}
        if not self.cells and not self.titles:
            self.seen['breaks'].update({k: self.after['breaks'][k] for k in {*failed}-again if k in self.after['breaks']})          # 낮춰 보던 빈 줄을 되돌리므로 처음 잰 것이 맞다
        self.look(waiting | again)
        return again, self.fresh

    def settle(self):
        """바꿀 것을 다 정하고, 당길 토막마다 빈 줄을 낮출 비율을 돌려준다."""
        was = self.before['lengths']
        ratios = pull(self.after['lengths'], was, self.measure, self.other, self.sent) if self.touched else {}
        for k, v in longer(self.seen['lengths'], was, self.sent).items():          # 끝내 넘친 것
            if (near(*v) or k not in self.first) and not self.recall(k, ratios):
                self.undo(k)
        return ratios

    def recall(self, k, ratios):
        """전에 재었을 때 제 쪽에 들어갔던 모양이 있으면 그리로 돌아간다. 제목만 남은 곳까지 고치려다 다시 넘쳤으면 당겨 둔 것이라도 지킨다."""
        for sizes, held, titles, seen, turned in reversed(self.tried):
            parts, long = sharing(seen, k), longer(seen, self.before['lengths'], self.owners(turned))
            if long.keys() & {*parts}:
                continue
            mine = {at for at, v in {**self.held, **held}.items() if v[1] in parts}
            self.stuck |= mine-{*held}
            self.held = {**{at: v for at, v in self.held.items() if at not in mine}, **{at: held[at] for at in mine if at in held}}
            boxes = {at: v for at, v in {**self.titles, **self.small}.items() if self.owner(*at[:2]) in parts}
            self.small = {**{at: v for at, v in self.small.items() if at not in boxes}, **{at: v for at, v in boxes.items() if at not in titles}}
            self.titles = {**{at: v for at, v in self.titles.items() if at not in boxes}, **{at: v for at, v in boxes.items() if at in titles}}
            self.leave({at for at, (_, torn) in self.turned.items() if not torn and at not in turned and self.owner(*at) in parts})
            for j in parts:
                ratios.pop(j, None)
                if j in sizes:
                    ratios[j] = sizes[j]
            return True
        return False

    def build(self, ratios, dst, full=True):            # 수백 쪽 문서를 붙들고 있지 않도록 만들 때마다 읽고 바로 놓는다
        book, rows = Book(self.a.src), {}
        for (s, i, t, r, c), (lack, _) in {**self.cells, **self.titles}.items():
            span = int(cells_of(tables_of(book.tops(s)[i])[t])[r, c].find(P+'cellSpan').get('rowSpan'))
            rows[s, i, t, r+span-1] = max(rows.get((s, i, t, r+span-1), 0), lack)
        for (s, i, t, r), lack in rows.items():
            grow_row(tables_of(book.tops(s)[i])[t], r, lack+280)      # 딱 맞추면 굵은 선이 글자를 덮는다. 1mm쯤 여유를 둔다
        for s, i in self.turned:
            book.tops(s)[i].set('pageBreak', '1')
        keep_next(book, [at for _, _, ats, _ in self.held.values() for at in ats])
        shrink_blanks(book, self.now, ratios)
        for sec, lo, hi in (r for k in {j for k in (*ratios, *self.edited) for j in sharing(self.seen['lengths'], k)} for r in spans(self.now[k])):
            for q in (q for p in book.tops(sec)[lo:hi] if next(p.iter(P+'pic'), None) is None for q in p.iter(P+'p')):
                drop_lines(q)           # 고친 사업에 전에 계산해 둔 줄이 남아 있으면, 잰 것과 달리 끝의 한두 줄이 다음 쪽으로 갈 수 있다
        if full:
            return book.save(dst)
        save_clip(book, clip(book, runs := corner(book, self.now, self.touched), False), dst)       # 끝의 빈 줄까지 재므로 범위가 어긋나지 않는다
        return runs

    def measure(self, ratios):
        """달라질 사업만 떼어 재고, 나머지는 처음 잰 값을 쓴다."""
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
            path = str(Path(tmp)/'재기.hwpx')
            runs = self.build(ratios, path, False)
            seen = inspect(path, self.a.seconds, False, replaced(self.now, runs))
        self.fresh, self.seen = False, dict(
            lengths={**self.after['lengths'], **seen['lengths']}, torn={back(runs, *at): words for at, words in seen['torn'].items()},
            above={back(runs, *at): back(runs, *top) for at, top in seen['above'].items()},
            breaks={k: [(words, how, tuple(back(runs, *at) for at in ats), below) for words, how, ats, below in spots] for k, spots in seen['breaks'].items()})
        self.tried.append((dict(ratios), dict(self.held), dict(self.titles), self.seen['lengths'], dict(self.turned)))
        return self.seen['lengths']


def fit(a):
    out, notes, job = a.out, a.src.with_suffix('.기록.json'), Fitting(a)
    ratios = job.settle()
    job.build(ratios, out)
    if notes.is_file():
        shutil.copyfile(notes, out.with_suffix('.기록.json'))      # split.py가 이어서 읽는다
    try:
        after = inspect(out, a.seconds, True, job.now)          # 되었다는 말은 다 만든 파일을 다시 재어 보고 한다
    except BaseException:           # 확인하지 못한 파일을 남기면 again.py가 다 맞춘 것으로 안다
        for f in (out, out.with_suffix('.기록.json')):
            f.unlink(missing_ok=True)
        raise
    alone, left = {spot[:2] for spot in stranded(after, job.before)}, {k.partition('#')[0] for k in longer(after['lengths'], job.before['lengths'], job.sent)}

    def say(what, rows, names=quoted):
        if rows:
            print(what.format(len(rows)), names(rows))

    print(f'칸 {len(job.cells)}곳의 높이를 늘렸습니다. {out.name}')
    say('원래부터 글자가 잘리던 제목 상자 {}곳의 높이도 늘렸습니다.', [words for _, words in job.titles.values()])
    say('원래부터 글자가 잘리던 제목 상자 {}곳은 그대로 두었습니다. 쪽이 꽉 차 있어 늘리면 끝의 줄이 다음 쪽으로 넘어갑니다. '
        '그 사업의 글을 한두 줄 줄이고 다시 하면 늘립니다.', [words for _, words in job.small.values()])
    say('앞장이나 부록에 있는, 원래부터 글자가 잘리던 제목 상자 {}곳은 그대로 두었습니다. 한글에서 보고 늘리세요.', [words for _, words in job.outside.values()])
    say('두 쪽에 걸쳐 갈라진 제목 상자 {}곳은 다음 쪽에서 시작하게 했습니다.', [words for words, torn in job.turned.values() if torn])
    say('쪽 끝에 제목만 남던 {}곳은 제목도 아래 글과 함께 다음 쪽으로 보냈습니다.',
        [words for words, torn in job.turned.values() if not torn]+[words for words, k, *_ in job.held.values() if (k, words) not in alone])
    pulled = [k for k in dict.fromkeys(k.partition('#')[0] for k, ratio in ratios.items() if ratio < 1) if k not in left]
    unsure = [*dict.fromkeys(k.partition('#')[0] for k in after['opened'] if k in ratios or k in job.edited)]
    say('다음 쪽으로 몇 줄 넘친 사업 {}개를 빈 줄 높이를 줄여 제 쪽으로 당겼습니다.', [k for k in pulled if k not in unsure], ', '.join)
    say('빈 줄 높이를 줄였는데 파일을 열어 보니 아직 다음 쪽까지 가는 사업 {}개. 그림으로 보고 글을 한두 줄 줄이세요.', [k for k in unsure if k in pulled], ', '.join)
    say('파일을 열어 보니 끝의 몇 줄이 다음 쪽으로 가는 사업 {}개. 그림으로 보고 글을 한두 줄 줄이세요.', [k for k in unsure if k not in pulled], ', '.join)
    return tell(out, a.before, job.names, after, job.before, job.edited, True, job.sent, job.was) or bool(unsure)


def red_words(path):
    """apply.py가 칠한 글마다 쪽에서 찾을 글들. 앞의 것으로 찾아보고 없으면 뒤의 것으로 찾는다.
    '3회'처럼 짧은 말은 여러 쪽에 있으므로 앞뒤 여섯 글자를 붙이고, 그래도 짧은 표 칸이면 같은 행의 글까지 붙인다."""
    def tight(q):
        return [re.sub(r'\s', '', ''.join(''.join(t.itertext()) for t in r.findall(P+'t'))) for r in q.findall(P+'run')]

    book, found = Book(path), set()
    red = {c.get('id') for c in book.head.iter(H+'charPr') if c.get('textColor', '').upper() in MARKS.values()}
    for p in (p for root in book.sections.values() for p in root.iter(P+'p')):
        marks = [r.get('charPrIDRef') in red for r in p.findall(P+'run')]
        if not any(marks) or skipped(p):            # 쪽의 글에는 머리말과 꼬리말이 들지 않는다
            continue
        spots, whole, row = [], '', next(p.iterancestors(P+'tr'), None)
        for s, marked in zip(tight(p), marks, strict=True):
            if s and marked:            # 빈칸만 사이에 둔 조각은 이어서 찾는다
                spots += [] if spots and spots[-1][1] == len(whole) else [[len(whole), 0]]
                spots[-1][1] = len(whole+s)
            whole += s
        cells = [q for q in row.iter(P+'p') if not skipped(q)] if row is not None else [p]
        ahead, behind = (''.join(s for q in side for s in tight(q)) for side in (cells[:cells.index(p)], cells[cells.index(p)+1:]))
        for a, b in spots:
            near = whole[a:b] if b-a >= 6 else whole[max(0, a-6):b+6]
            if len(near) < 4:          # 세로로 쓴 칸은 한 글자가 한 문단이다. 그 글자는 거의 모든 쪽에 있다
                cell = ''.join(s for q in next(p.iterancestors(P+'tc'), p).iter(P+'p') for s in tight(q))
                found.add((ahead[-12:]+near+behind[:12], *([cell] if len(cell) > 1 else [])) if ahead+behind else (near,))
                continue
            found.add((ahead[-12:]+near+behind[:12], near) if len(near) < 8 and ahead+behind else (near,))
    return sorted(found)


def one_a_sheet(src, dst):
    """인쇄 설정이 '모아찍기'인 문서는 PDF 한 장에 두 쪽이 들어가 쪽 번호가 어긋난다. 한 장에 한 쪽씩 나오게 한 사본을 만들어 돌려준다."""
    if zipfile.is_zipfile(src):
        with zipfile.ZipFile(src) as z:
            old = z.read('settings.xml') if 'settings.xml' in z.namelist() else b''
            new = re.sub(rb'(name="PrintMethod"[^>]*>)\d+(?=<)', rb'\g<1>0', old)
            if new != old:
                with zipfile.ZipFile(dst, 'w') as out:
                    for item in z.infolist():
                        out.writestr(item, new if item.filename == 'settings.xml' else z.read(item))
                return str(dst)
    return str(src)


def through_pdf(src, pages, folder, seconds):
    """수백 쪽 문서의 쪽들을 PDF를 거쳐 그림으로 만든다. [(쪽, 그림)]"""
    import pymupdf as fitz
    made = []
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        pdf = str(Path(tmp)/'전체.pdf')
        hangul(_pdf, one_a_sheet(src, Path(tmp)/'낱장.hwpx'), pdf, seconds=max(seconds, 600))
        with fitz.open(pdf) as doc:
            for n in pages:
                f = Path(folder)/f'{n:03d}.png'
                doc[n-1].get_pixmap(dpi=110).save(f)
                made.append((n, str(f)))
    return made


def pairs(made, folder):
    """두 쪽씩 붙여 한 장으로 만든다. 한 번에 더 많이 볼 수 있다."""
    from PIL import Image
    out = []
    for k in range(0, len(made), 2):
        two = [(n, Image.open(f).convert('RGB')) for n, f in made[k:k+2]]
        sheet = Image.new('RGB', (sum(i.width for _, i in two)+16*(len(two)-1), max(i.height for _, i in two)), 'gray')
        x = 0
        for _, im in two:
            sheet.paste(im, (x, 0))
            x += im.width+16
        out.append(folder/('-'.join(f'{n:03d}' for n, _ in two)+'쪽.png'))
        sheet.save(out[-1])
    for _, f in made:
        Path(f).unlink()
    return out


def numbers(value):
    out = []
    try:
        for part in value.replace('~', '-').split(','):
            a, _, b = part.partition('-')
            out.extend(range(int(a), int(b or a)+1))
    except ValueError:
        out = []
    if not out:
        raise Problem(f"쪽은 1,3-5처럼 적으세요. 바뀐 글이 있는 쪽만 뽑으려면 바뀐곳이라고 적으세요. {value}")
    return out


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('job', choices=['convert', 'check', 'fit', 'image', 'pdf'])
    ap.add_argument('src', type=Path)
    ap.add_argument('rest', nargs='*')
    ap.add_argument('--before', type=Path)
    ap.add_argument('--seconds', type=int, default=180)
    a = ap.parse_args(argv)
    for f in filter(None, (a.src, a.before)):
        if not f.exists():
            raise Problem(f'파일이 없습니다. {f}')
        if a.job in ('check', 'fit') and f.is_file() and (f.suffix.lower() != '.hwpx' or not zipfile.is_zipfile(f)):
            raise Problem(f'HWPX만 봅니다. HWP는 먼저 hwp.py convert로 바꾸세요. {f.name}')
    if a.job == 'check':
        if a.rest:
            raise Problem('check에는 파일이나 폴더를 하나만 주세요. 견줄 계획서는 --before 뒤에 적고, 파일이 여럿이면 폴더를 주세요.')
        return check_folder(a) if a.src.is_dir() else check(a)
    if a.job == 'fit' and not a.before:
        raise Problem('fit에는 --before로 고치기 전 계획서를 함께 주세요. 견줄 문서가 없으면 원래 좁던 칸까지 늘려 표가 다음 쪽으로 밀립니다.')
    if len(a.rest) != (2 if a.job == 'image' else 1):
        raise Problem('쓰는 법은 python hwp.py --help 로 보세요.')
    if a.job == 'image':
        files = sorted(a.src.rglob('*.hwpx')) if a.src.is_dir() else [a.src]
        items, places, pages = [], {}, [] if a.rest[0] == '바뀐곳' else numbers(a.rest[0])
        for f in files:
            words = None if pages else red_words(f)
            if words == []:
                print(f'{f.stem}: 바뀐 글이 없습니다.')
                continue
            places[f] = Path(a.rest[1])/(f.stem if a.src.is_dir() else '')
            places[f].mkdir(parents=True, exist_ok=True)
            items.append((str(f), pages, words, str(places[f])))
        failed = 0
        for f, (ok, value) in zip(places, hangul_all(_images, items, a.seconds), strict=True):
            total, made, lost, wanted = value if ok else (0, [], [], [])
            if wanted and not made and total > 200:
                print(f'{f.stem}: {total}쪽이라 PDF로 바꿔 뽑습니다. 1~3분 걸립니다.')
                made = through_pdf(f, wanted, places[f], a.seconds)
            failed += not made
            why = (value if not ok else f'이 문서는 {total}쪽까지입니다.' if max(pages, default=0) > total else
                   f"바뀐 글 {len(lost)}곳은 어느 쪽에 있는지 찾지 못했습니다. 쪽 번호를 적어 뽑으세요. {quoted(lost)}" if lost else
                   '' if made else '그림이 나오지 않았습니다. 다시 해 보세요.')
            print(f"{f.stem}: {total}쪽 가운데 {len(made)}쪽. {places[f]}: {', '.join(p.name for p in pairs(made, places[f]))} {why}".rstrip() if made else f'✗ {f.stem}: {why}')
        if failed:
            raise Problem(f'{failed}개는 그림을 뽑지 못했습니다.')
        return
    out = a.out = new_path(a.rest[0])
    if not out.parent.is_dir():
        raise Problem(f'저장할 폴더가 없습니다. {out.parent}')
    if out.suffix.lower() != (kind := '.pdf' if a.job == 'pdf' else '.hwpx'):
        raise Problem(f'새 파일 이름은 {kind}로 끝나게 적으세요. {out.name}')
    if a.job == 'fit':
        return fit(a)
    if a.job == 'convert' and (lock := locked(a.src)):
        raise Problem(f"{'암호가 걸린' if lock == '암호' else '배포용으로 저장한'} 문서라 바꿀 수 없습니다. {'암호를 풀고 저장한 것' if lock == '암호' else '배포용으로 저장하기 전의 원본'}을 달라고 하세요. {a.src.name}")
    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as tmp:
        pages = hangul(_convert, str(a.src), str(out), seconds=a.seconds) if a.job == 'convert' else hangul(_pdf, one_a_sheet(a.src, Path(tmp)/'낱장.hwpx'), str(out), seconds=a.seconds)
    print(f'{out.name} 저장. {pages}쪽')


if __name__ == '__main__':
    cli(main)
