# -*- coding: utf-8 -*-
"""vbam_turbo_book.py - ブック 1 冊の UserForm を、写しの上でまとめて HTML の窓（VBA ターボ）に替える（2026-12-29）

turbo-book [元のブック] [--out 写し]
  1 枚ずつ turbo-from-userform を撃つと、撃っている間に人が別のブックを前に出した所で相手が入れ替わる。
  ここは元のファイルを写し、道具が自分で起こした Excel の中だけで、全部のフォームを替える → 呼び出し元を書き換える →
  窓のモジュールを 1 本にまとめて元の UserForm を外す → 全体コンパイル → 保存 → 全部の窓を写真 1 枚に、までを 1 回で済ませる。
  元のブックと、人が使っている Excel には何も書かない。

turbo-merge [変換済みのブック] [--out 写し] [--join まとめ先=元,元]
  変換済みのブックの TB_… を 1 本（TB_フォーム）にまとめる。--join で人のマクロのモジュールもまとめる。これも写しの上だけ。
"""
import contextlib
import io
import os
import re
import shutil
import subprocess
import tempfile
import threading
import time
from types import SimpleNamespace

import vbam_turbo as vt
from vbam_core import get_workbook, pinned_workbook
from vbam_turbo_merge import merge_in_book

_TELL = ('コンパイル通過のため', 'HTML の窓に当たる物が無く', '動かないイベント', '画面に写せなかった物', '手で直す所', '呼び出し元の書き換え: 戻しました', '全体コンパイル: NG', 'エラー')


def leftovers(text):
    """turbo-from-userform の返事から、人の手が要る行だけを拾う（フォームどうしの呼び出しは、まとめて替えるので数えない）"""
    out, on = [], False
    for ln in text.splitlines():
        if ln.startswith('手で直す所'):
            rest = [x for x in ln.split(': ', 1)[-1].split('／') if not x.endswith('（UserForm の中の呼び出し）')]
            on = False
            if rest:
                out.append('手で直す所: ' + '／'.join(rest))
        elif ln.startswith(_TELL):
            on = True
            out.append(ln)
        elif on and ln.startswith('  '):
            out.append(ln)
        else:
            on = False
    return out


@contextlib.contextmanager
def own_excel():
    """人の Excel とは別の 1 台を起こし、終わったらその 1 台だけを畳む → (Excel, PID)"""
    from vbam_rehearse import _quit, _start_own
    xl, pid = _start_own()
    try:
        xl.EnableEvents = False          # 開いたときの自動マクロは動かさない
        xl.AutomationSecurity = 1        # 変換の途中で TurboWV2 の手を使うので、マクロは有効にしておく
        yield xl, pid
    finally:
        with contextlib.suppress(Exception):
            for b in list(xl.Workbooks):
                b.Close(False)
        xl = None
        _quit(pid)
        if pid:
            subprocess.run(['taskkill', '/F', '/FI', f'PID eq {pid}', '/FI', 'IMAGENAME eq EXCEL.EXE'], capture_output=True, check=False)


@contextlib.contextmanager
def _answering(pid, said):
    """窓を開いたときに出る知らせ（MsgBox など）で止まらないよう、道具の Excel の知らせだけを閉じて、字を控える"""
    import win32gui
    import win32process
    stop = threading.Event()

    def look(h, _):
        if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == '#32770' and win32process.GetWindowThreadProcessId(h)[1] == pid:
            words = []
            with contextlib.suppress(Exception):
                win32gui.EnumChildWindows(h, lambda c, _a: words.append(win32gui.GetWindowText(c)), None)
            said.append(' '.join(x for x in words if x)[:80])
            for cmd in (2, 7, 1):        # キャンセル・いいえ・OK
                win32gui.PostMessage(h, 0x111, cmd, 0)
        return True

    def work():
        while not stop.wait(.15):
            with contextlib.suppress(Exception):
                win32gui.EnumWindows(look, None)

    th = threading.Thread(target=work, daemon=True)
    th.start()
    try:
        yield
    finally:
        stop.set()
        th.join(2)


def contact_sheet(files, out, width=1500, gap=14):
    """写真を大きさはそのままで並べ、1 枚にする"""
    from PIL import Image
    pics = [Image.open(f).convert('RGB') for f in files]
    spots, x, y, tall = [], gap, gap, 0
    for p in pics:
        if x > gap and x + p.width + gap > width:
            x, y, tall = gap, y + tall + gap, 0
        spots.append((x, y))
        x, tall = x + p.width + gap, max(tall, p.height)
    sheet = Image.new('RGB', (max([width] + [s[0] + p.width + gap for s, p in zip(spots, pics)]), y + tall + gap), '#dfe3e8')
    for s, p in zip(spots, pics):
        sheet.paste(p, s)
    sheet.save(out)


def _photos(xl, wb, pid, forms, out):
    """替えた窓を 1 枚ずつ本物で開いて撮り、1 枚に並べる → (撮れた数, 気づき)"""
    notes, files = [], []
    folder = tempfile.mkdtemp(prefix='turbo_book_')
    try:
        xl.Visible = True
        for k, n in enumerate(forms):
            said, png = [], os.path.join(folder, f'{k:03d}.png')
            with _answering(pid, said):
                rep = vt._drive_live_turbo_session(xl, wb, vt._resolve_turbo_macro(wb, n), out_png=png, actions=(), measure_reuse=False)
            clipped = (rep.get('audit') or {}).get('clipped') or []
            if clipped:
                notes.append(f'{n}: はみ出し ' + '・'.join(str(c.get('name')) for c in clipped[:6]))
            if said:
                notes.append(f'{n}: 開くと知らせが出ます「{said[0]}」')
            if os.path.exists(png):
                files.append(png)
            elif not said:
                notes.append(f"{n}: 写真が撮れませんでした（{str(rep.get('error') or '窓が出ない')[:80]}）")
        if files:
            contact_sheet(files, out)
    finally:
        shutil.rmtree(folder, ignore_errors=True)
    return len(files), notes


def _copy_for(args, tail):
    """元のブックを写す → (元, 写し)。写せなければ訳を出して None"""
    pos = list(args.posargs or [])
    src = os.path.abspath(pos[0]) if pos else str(get_workbook(None)[1].FullName)
    if not os.path.isfile(src):
        print(f'エラー: {src} がありません（開いているブックなら、先に保存してください）')
        return None
    stem, ext = os.path.splitext(src)
    out = os.path.abspath(getattr(args, 'out_opt', None) or f'{stem}_{tail}{ext}')
    if os.path.normcase(out) == os.path.normcase(src):
        print('エラー: 写しの名前が元のブックと同じです（--out で別の名前にしてください）')
        return None
    if os.path.exists(out) and not getattr(args, 'overwrite', False):
        print(f'エラー: {out} が既にあります（作り直すなら --overwrite）')
        return None
    shutil.copy2(src, out)
    return src, out


def _merge_on(xl, wb, join=()):
    """写しの上で部品をまとめて保存する。通らなければ、まとめる前に戻す → (ブック, うまくいったか, 返事の行)"""
    try:
        with pinned_workbook(wb):
            ok, said = merge_in_book(xl, wb, join)
            if ok:
                wb.Save()
                return wb, True, said
    except Exception as e:
        said = [str(e)]
    path = str(wb.FullName)
    wb.Close(False)
    return xl.Workbooks.Open(path, 0, False), False, ['モジュールのまとめ: 戻しました（' + '・'.join(said) + '）']


def parse_join(text):
    """'まとめ先=元,元;まとめ先=元' → [(まとめ先, [元…])]"""
    out = []
    for part in filter(None, (x.strip() for x in (text or '').split(';'))):
        new, _, olds = part.partition('=')
        olds = [x.strip() for x in olds.split(',') if x.strip() and x.strip().lower() != new.strip().lower()]
        if not new.strip() or not olds:
            raise ValueError(f'--join は「まとめ先=元のモジュール,元のモジュール」の形で書いてください: {part}')
        out.append((new.strip(), olds))
    return out


def cmd_turbo_merge(args):
    """変換済みのブックの標準モジュールを、写しの上で減らす（元のブックと、人の Excel には何も書かない）"""
    t0 = time.time()
    try:
        join = parse_join(getattr(args, 'join', None))
    except ValueError as e:
        print(f'エラー: {e}')
        return False
    pair = _copy_for(args, 'まとめ')
    if not pair:
        return False
    src, out = pair
    shots, notes, sheet = 0, [], os.path.splitext(out)[0] + '_画面.png'
    with own_excel() as (xl, pid):
        wb, ok, said = _merge_on(xl, xl.Workbooks.Open(out, 0, False), join)
        if ok and not getattr(args, 'no_png', False):
            forms = [n for c in wb.VBProject.VBComponents if int(c.Type) == 1 for n in re.findall(r'(?m)^Public Sub (\w+)をターボで開く\(', vt._comp_code(c))]
            if forms:
                with pinned_workbook(wb):
                    shots, notes = _photos(xl, wb, pid, forms, sheet)
        wb = None
    print(f'===== turbo-merge: {os.path.basename(src)}（{time.time() - t0:.0f} 秒）=====')
    if not ok:
        os.remove(out)
        print('エラー: ' + '\n'.join(said))
        return False
    print(f'できたブック: {out}')
    if shots:
        said.append(f'写真（{shots} 枚を 1 枚に）: {sheet}')
    print('\n'.join(said + [f'  ・{x}' for x in notes] + ['元のブックには何も書いていません。']))
    return True


def cmd_turbo_book(args):
    """ブック 1 冊の UserForm を、写しの上で全部 HTML の窓に替える（元のブックと、人の Excel には何も書かない）"""
    t0 = time.time()
    pair = _copy_for(args, 'ターボ')
    if not pair:
        return False
    src, out = pair
    left, notes, done, calls, shots, merged, sheet = [], [], 0, 0, 0, [], os.path.splitext(out)[0] + '_画面.png'
    with own_excel() as (xl, pid):
        wb = xl.Workbooks.Open(out, 0, False)
        forms = [str(c.Name) for c in wb.VBProject.VBComponents if int(c.Type) == 3]
        with pinned_workbook(wb):
            for n in forms:
                buf = io.StringIO()
                with contextlib.redirect_stdout(buf):
                    ok = vt.cmd_turbo_from_userform(SimpleNamespace(
                        posargs=[n], name=None, theme=getattr(args, 'theme', None), resident=False, with_modules=False, embed=True, folder=None,
                        overwrite=True, png=False, test_flag=False, keep_callers=False, clean_text=None,
                        align=bool(getattr(args, 'align', False)), pad=0, font_up=getattr(args, 'font_up', 0) or 0))
                done += bool(ok)
                m = re.search(r'呼び出し元を (\d+) か所', buf.getvalue())
                calls += int(m.group(1)) if m else 0
                left += [f'［{n}］{x.strip()}' for x in leftovers(buf.getvalue())]
            wb.Save()
        if done > 1 and done == len(forms) and not getattr(args, 'keep_modules', False):
            wb, _ok, merged = _merge_on(xl, wb)
        if forms and not getattr(args, 'no_png', False):
            with pinned_workbook(wb):
                shots, notes = _photos(xl, wb, pid, forms, sheet)
        wb = None
    if not forms:
        os.remove(out)
        print('このブックに UserForm はありません（何も作っていません）')
        return False
    print(f'===== turbo-book: {os.path.basename(src)}（{time.time() - t0:.0f} 秒）=====')
    print(f'できたブック: {out}')
    print(f'フォーム: {done}/{len(forms)} 枚・呼び出し元 {calls} か所を書き換え')
    for x in merged:
        print(x)
    print('手で直す所: なし' if not left else f'手で直す所・知らせ（{len(left)} 件）:\n  ' + '\n  '.join(left))
    if shots:
        print(f'写真（{shots} 枚を 1 枚に）: {sheet}')
    for x in notes:
        print(f'  ・{x}')
    print('元のブックには何も書いていません。')
    return done == len(forms) and not left
