# -*- coding: utf-8 -*-
r"""book-fix: 閉じているブックを写しの上で直し、動かして試し、全部通ったときだけ本物に入れる（台本の JSON 1 つ）。

使う人の Excel には触らない（自分の Excel を別に起こし、終わったら閉じる）。本物に入れるのは "apply": true のときだけで、
控えを取り、試したのと同じファイルを入れる。1 つでも外れれば本物はそのまま。開いているブックは vba_fix で直す。

  py vba_manager.py book-fix 直し.json          # 試すだけ
  py vba_manager.py book-fix 直し.json --apply  # 通ったら本物に入れる

{"book": "C:/…/本.xlsm",
 "edits": [
   {"proc": "集計", "old": "今の行", "new": "直した行"},         # 変える行だけ（module は同じ名前が 2 つあるときに書く）
   {"proc": "集計", "code": "Sub 集計() … End Sub"},             # 手続きを丸ごと
   {"module": "道具", "add": "Sub 新しい() … End Sub"},          # 足す（モジュールが無ければ作る）
   {"module": "道具", "top": "Private 控え As Object"}],         # 宣言の所に足す
 "sheets": [{"sheet": "下書き", "new": true, "after": "設定", "cells": {"A4": [["作る", "宛先"]], "B5": "x"}, "widths": {"A": 8}}],
 "files": {"in/1.eml": "C:/…/見本.eml", "out/": null},           # 試しの置き場（写しのブックの隣）に写す物（null は空のフォルダ）
 "test_code": {"道具": "Function 試し() … End Function"},        # Private の手続きを試すための物（試しの写しにだけ入る）
 "before": true,                                                 # 直す前のブックでも同じ試しを回して、見比べる
 "tests": [
   {"name": "長いメール", "set": {"設定!A2": "{work}\\in"}, "run": "道具.集計", "args": [1, "あ"],
    "is": "返り値", "dialog": "ok|yes|no|cancel", "input": ["InputBox に入れる値"], "says": "知らせの窓に出る文の一部",
    "error": "出るはずの誤りの一部", "cells": {"メール!A1": "値", "メール!A2": {"has": "一部"}, "メール!A3": null},
    "made": ["out/*.pdf"], "sec": 60}]}

{work} は試しの置き場に替わる。試しは上から順に、同じ写しの上で続けて動く。
止められないのは、ブックの外への働き（別の場所のファイルを消す・メールを送る）。設定のセルを {work} に向けてから動かす。
ほかに macro-try の "books"・"swap"・"do"・"see"・"window"・"on" も書ける（直さずに動かして見るだけなら macro-try）。
"""
import contextlib
import datetime
import difflib
import glob
import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import time

from vbam_core import _find_invalid_procedure_names, check_vba_identifier, make_backup

EDIT_KEYS = {'proc', 'module', 'old', 'new', 'code', 'add', 'top'}
TEST_KEYS = {'name', 'set', 'run', 'args', 'is', 'dialog', 'input', 'says', 'error', 'cells', 'made', 'sec', 'on', 'do', 'see', 'window'}
DIALOGS = ('ok', 'yes', 'no', 'cancel')
SAMPLE = [['番号', '氏名', '課', '金額'], [1, '山田', '総務', 100], [2, '佐藤', '税務', 200], [3, '鈴木', '総務', 300], [4, '高橋', '福祉', 400]]
TRY_DOC = r"""macro-try: ブックの写しを別の Excel で開き、マクロを動かして、何が変わったかを見る（直さない・本物と使う人の Excel には触らない）。

  py vba_manager.py macro-try C:/…/本.xlsm マクロ名 [マクロ名…]   # そのブックの上で、書いた順に続けて動かす
  py vba_manager.py macro-try C:/…/本.xlam マクロ名 --table       # 見本の表（5 行 4 列）を前に出して動かす。--table C:/…/実物.xlsx ならその写し
  py vba_manager.py macro-try 試し.json                           # 答え合わせまでする

出る物: 変わったセル（前 → 後）・増えたシート・出来たファイル・知らせの窓の文・開いた窓の写真・かかった秒。
開いているブックも試せる（最後に保存した形の写し）。デスクトップへの書き出しと SaveSetting の設定は、試し用の置き場に向け替えて動かす。

{"book": "C:/…/本.xlsm",
 "books": {"台.xlsx": {"表": {"A1": [["氏名", "金額"], ["山田", 100]]}},   # マクロを撃つ相手の表を作る（先頭の 1 冊を前に出す）
           "見本.xlsx": "sample", "実物.xlsx": "C:/…/実物.xlsx"},         # "sample"＝見本の表・道を書けばその写し
 "swap": {"Shell \"印刷\"": "Debug.Print \"印刷\""},                      # 外へ出る文を、試しの写しの中だけで差し替える（コードの行の一部 → 替わり）
 "tests": [
   {"name": "行を下へ", "on": "台.xlsx", "do": "Range(\"B2\").Select", "run": "行を下に移動",   # do＝動かす前に撃つ VBA（並べるなら [ ]）
    "cells": {"表!B2": "佐藤", "[台.xlsx]表!B3": "山田"},
    "see": {"Selection.Address": "$B$3", "Application.DisplayFormulaBar": true}},             # 動かした後に見る VBA の式
   {"run": "一覧を開く", "window": true},                                 # 窓が開くはず。写真を撮って閉じる（"auto"＝開いたときだけ）
   {"run": "取り込み", "dialog": ["yes", "ok"], "input": ["33"], "says": "終わりました"}]}        # 出た順に答える

set・run・args・is・dialog・input・says・error・cells・made・sec・files・test_code は book-fix と同じ（{work} は試しの置き場）。
止められないのは、上のほかのブックの外への働き（メールを送る・別の場所のファイルを消す）。"swap" で差し替えてから動かす。
窓の中のボタンまで押して確かめるのは turbo-try。直して本物に入れるのは book-fix。"""
HARNESS = '写し直しの台'
_DECL = r'^[ \t]*(?:(?:Public|Private|Friend)[ \t]+)?(?:Static[ \t]+)?(Sub|Function|Property)[ \t]+(?:(?:Get|Let|Set)[ \t]+)?'


def proc_span(lines, name):
    """手続きの (宣言の行, End の行) を 0 から数えて返す（無ければ None）"""
    pat = re.compile(_DECL + re.escape(name) + r'(?![\w])', re.I)
    for i, ln in enumerate(lines):
        m = pat.match(ln)
        if not m:
            continue
        if re.search(r':\s*End\s+' + m.group(1) + r'\s*(?:\'.*)?$', ln, re.I):
            return i, i
        end = re.compile(r'^\s*End\s+' + m.group(1) + r'\b', re.I)
        return next(((i, k) for k in range(i + 1, len(lines)) if end.match(lines[k])), None)
    return None


def proc_names(text):
    return [m.group(2) for m in re.finditer(_DECL + r'(\w+)', text, re.I | re.M)]


def _lines(text):
    return text.replace('\r\n', '\n').strip('\n').split('\n')


def plan_edits(mods, edits):
    """{モジュール: 本文} に直しを当てた形を返す（純 Python）。外れは全部まとめて ValueError。→ (新しい {モジュール: 行}, 足すモジュール)"""
    out = {m: t.replace('\r\n', '\n').split('\n') for m, t in mods.items()}
    made, bad = [], []
    for n, e in enumerate(edits, 1):
        try:
            _plan_one(out, made, e)
        except ValueError as ex:
            bad.append(f'{n} 本目: {ex}')
    if bad:
        raise ValueError('\n'.join(bad))
    return out, made


def _plan_one(out, made, e):
    from vbam_vba import _vba_tolerant_pattern
    extra = set(e) - EDIT_KEYS
    if extra:
        raise ValueError(f'読めない項目: {"・".join(sorted(extra))}')
    body = e.get('code') or e.get('add') or e.get('top') or e.get('new') or ''
    try:
        body.encode('cp932')
    except UnicodeEncodeError as ex:
        raise ValueError(f'VBA に入れられない文字があります: {ex.object[ex.start:ex.end]!r}') from None
    wrong = [why for _n, _nm, why in _find_invalid_procedure_names(body)] + ([check_vba_identifier(e['module'])] if e.get('module') else [])
    if any(wrong):
        raise ValueError('・'.join(w for w in wrong if w))
    mod = e.get('module')
    if 'add' in e or 'top' in e:
        if not mod:
            raise ValueError('"module" を書いてください')
        if mod not in out:
            out[mod] = ['Option Explicit'] if re.search(r'^\s*Option Explicit', '\n'.join(sum(out.values(), [])), re.I | re.M) else []
            made.append(mod)
        if 'add' in e:
            have = {p.lower() for p in proc_names('\n'.join(out[mod]))}
            twice = [p for p in proc_names(body) if p.lower() in have]
            if twice:
                raise ValueError(f'{mod} に同じ名前があります（差し替えは "code"）: {"・".join(twice)}')
            while out[mod] and not out[mod][-1].strip():
                out[mod].pop()
            out[mod] += ([''] if out[mod] else []) + _lines(body)
        else:
            at = next((i for i, ln in enumerate(out[mod]) if re.match(_DECL, ln, re.I)), len(out[mod]))
            while at and (not out[mod][at - 1].strip() or out[mod][at - 1].lstrip().startswith("'")):
                at -= 1
            out[mod][at:at] = _lines(body)
        return
    name = e.get('proc')
    if not name or not ('code' in e or e.get('old')):
        raise ValueError('"proc" と "old"/"new"（か "code"）、または "module" と "add"/"top" を書いてください')
    found = [(m, proc_span(ls, name)) for m, ls in out.items() if mod in (None, m)]
    found = [(m, s) for m, s in found if s]
    if len(found) != 1:
        raise ValueError(f'{name} ' + ('がありません' if not found else f'が {len(found)} か所にあります（"module" を書いてください）: {"・".join(m for m, _ in found)}'))
    m, (a, b) = found[0]
    ls = out[m]
    if 'code' in e:
        new = _lines(e['code'])
        if not proc_span(new, name):
            raise ValueError(f'"code" に {name} の全文（宣言から End まで）がありません')
        if new[0].lstrip().startswith("'"):                  # 頭の説明ごと差し替える
            while a and ls[a - 1].lstrip().startswith("'"):
                a -= 1
        ls[a:b + 1] = new
        return
    text, old, new = '\n'.join(ls[a:b + 1]), e['old'].replace('\r\n', '\n').strip('\n'), (e.get('new') or '').replace('\r\n', '\n').strip('\n')
    spots = [(i.start(), i.end()) for i in re.finditer(re.escape(old), text)]
    if not spots:
        # 空白と大小文字は VBE が揃えてしまうので、違っていても当てる（前後の改行は巻き込まない）
        spots = [(i.start() + len(i.group()) - len(i.group().lstrip()), i.end() - len(i.group()) + len(i.group().rstrip()))
                 for i in _vba_tolerant_pattern(old.strip()).finditer(text)]
        new = new.strip()
    if len(spots) != 1:
        raise ValueError(f'{m}.{name} の中で "old" が ' + ('見つかりません' if not spots else f'{len(spots)} か所に当たります') + f': {old.splitlines()[0].strip()[:60]}')
    s, t = spots[0]
    ls[a:b + 1] = (text[:s] + new + text[t:]).split('\n')


def line_ops(old, new):
    """行の差 → 下から順に当てる [('replace'|'delete'|'insert', 行番号(1〜), 行の並び)]。
    同じ行数なら 1 行ずつ替える（宣言の行を消さない＝ショートカットの印が残る）"""
    ops = []
    for tag, a, b, c, d in difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if tag == 'equal':
            continue
        k = min(b - a, d - c)
        ops += [('replace', a + i + 1, [new[c + i]]) for i in range(k)]
        if b - a > k:
            ops.append(('delete', a + k + 1, old[a + k:b]))
        if d - c > k:
            ops.append(('insert', a + k + 1, new[c + k:d]))
    return ops[::-1]


def case_changes(planned, actual):
    """頼んでいない行の大小文字が変わった所（[(モジュール, 前, 後)]）。VBE は足した名前に合わせてブック全体の綴りを替える"""
    out = []
    for m, want in planned.items():
        for w, g in zip(want, actual.get(m, [])):
            if w != g and re.sub(r'\s', '', w).lower() == re.sub(r'\s', '', g).lower() and re.sub(r'\s', '', w) != re.sub(r'\s', '', g):
                out.append((m, w.strip(), g.strip()))
    return out


def vba_literal(v):
    if v is None:
        return 'Empty'
    if isinstance(v, bool):
        return 'True' if v else 'False'
    if isinstance(v, (int, float)):
        return repr(v)
    parts = re.split(r'(\r\n|\n|\t)', str(v))
    names = {'\r\n': 'vbCrLf', '\n': 'vbLf', '\t': 'vbTab'}
    return ' & '.join(names.get(p) or '"' + p.replace('"', '""') + '"' for p in parts if p) or '""'


def _items(v):
    return v if isinstance(v, list) else [v] if v else []


def harness(tests, apps=()):
    """試しの台: 名前を直に呼び、実行時エラーを窓にせず文字で持ち帰る。apps＝終わりに消す試し用の設定の名前"""
    out = []
    if apps:
        out += ['Public Sub 設定を消す()', '    On Error Resume Next', *(f'    DeleteSetting {vba_literal(a)}' for a in apps), 'End Sub', '']
    for n, t in enumerate(tests, 1):
        if t.get('do'):
            out += [f'Public Function 用意{n}() As String', '    On Error GoTo eh', *('    ' + ln for d in _items(t['do']) for ln in _lines(d)),
                    '    Exit Function', 'eh:', f'    用意{n} = Err.Number & " " & Err.Description', 'End Function', '']
        for k, expr in enumerate(t.get('see') or {}, 1):
            out += [f'Public Function 見る{n}_{k}() As Variant', '    On Error GoTo eh', f'    見る{n}_{k} = {expr}', '    Exit Function',
                    'eh:', f'    見る{n}_{k} = "ERR|" & Err.Number & " " & Err.Description', 'End Function', '']
        args = ', '.join(vba_literal(a) for a in t.get('args') or [])
        call = f'r = {t["run"]}({args})' if 'is' in t else f'{t["run"]} {args}'.rstrip()
        out += [f'Public Function 撃つ{n}() As String', '    Dim r As Variant', '    On Error GoTo eh', f'    {call}',
                f'    撃つ{n} = "OK|" & r', '    Exit Function', 'eh:',
                f'    撃つ{n} = "ERR|" & Err.Number & " " & Err.Description', 'End Function', '']
    return '\r\n'.join(out)


def load_script(data):
    """台本を読んで確かめる（外れは Excel を起こす前に言う）"""
    if not isinstance(data, dict):
        with open(data, encoding='utf-8-sig') as f:
            data = json.load(f)
    book = os.path.abspath(data.get('book') or '')
    if not os.path.isfile(book):
        raise ValueError(f'ブックがありません: {book}')
    if not (data.get('edits') or data.get('sheets') or data.get('tests')):
        raise ValueError('"edits"・"sheets"・"tests" のどれかを書いてください')
    if os.path.splitext(book)[1].lower() not in ('.xlsm', '.xlsb', '.xls', '.xlam'):
        raise ValueError(f'マクロの入るブックではありません: {os.path.basename(book)}')
    for n, t in enumerate(data.get('tests') or [], 1):
        extra = set(t) - TEST_KEYS
        if extra or not t.get('run'):
            raise ValueError(f'試し {n} が読めません: ' + ('"run" がありません' if not t.get('run') else '・'.join(sorted(extra))))
        for at in [*(t.get('set') or {}), *(t.get('cells') or {})]:
            if '!' not in at:
                raise ValueError(f'試し {n}: セルは「シート!A1」で書いてください: {at}')
        if any(d not in DIALOGS for d in _items(t.get('dialog'))):
            raise ValueError(f'試し {n}: "dialog" は {"・".join(DIALOGS)} のどれか（出た順に並べるなら [ ]）: {t["dialog"]}')
        if t.get('on') and t['on'] not in (data.get('books') or {}) and t['on'] != os.path.basename(book):
            raise ValueError(f'試し {n}: "on" のブックが "books" にありません: {t["on"]}')
    for name, what in (data.get('books') or {}).items():
        if os.path.basename(name) != name or os.path.splitext(name)[1].lower() not in ('.xlsx', '.xlsm') or name.lower() == os.path.basename(book).lower():
            raise ValueError(f'"books" の名前は「台.xlsx」の形で（マクロのブックと同じ名前は不可）: {name}')
        if not (isinstance(what, dict) or what == 'sample' or (isinstance(what, str) and os.path.isfile(what))):
            raise ValueError(f'"books" の中身は {{シート: {{"A1": [[…]]}}}}・"sample"・ブックの道のどれかで: {name}')
    for name, src in (data.get('files') or {}).items():
        here = name.endswith('/') if not src else os.path.isfile(src)      # 「out/」: null は空のフォルダを作る
        if os.path.isabs(name) or '..' in re.split(r'[\\/]', name) or not here:
            raise ValueError(f'写す物がありません（置き場の外も不可）: {name} ← {src}')
    return {**data, 'book': book}


def _sha(path):
    with open(path, 'rb') as f:
        return hashlib.sha256(f.read()).hexdigest()


def is_open(path):
    """ほかの Excel が開いているか（書き込みで開けるかで見る。中身は触らない）"""
    try:
        with open(path, 'r+b'):
            return False
    except PermissionError:
        return True


def _copy(src, dst):
    os.makedirs(os.path.dirname(dst), exist_ok=True)
    shutil.copyfile(src, dst)
    return dst


def _read_modules(wb):
    return {c.Name: (c.CodeModule.Lines(1, c.CodeModule.CountOfLines) if c.CodeModule.CountOfLines else '') for c in wb.VBProject.VBComponents}


def _shortcuts(wb, work):
    """ショートカットの印（書き出した .bas の VB_ProcData の行）"""
    found, tmp = set(), os.path.join(work, '_印.bas')
    for c in wb.VBProject.VBComponents:
        if c.Type == 1:
            c.Export(tmp)
            with open(tmp, encoding='cp932', errors='replace') as f:
                found |= {ln.strip() for ln in f if re.search(r'VB_ProcData|VB_Description', ln)}
            os.remove(tmp)
    return found


class _Xl:
    """自分の Excel。with を出ると必ず閉じる（止まっていれば、この台だけを落とす）"""

    def __enter__(self):
        import win32com.client as wc
        import win32process
        from vbam_core import is_fresh_instance
        self.app = wc.DispatchEx('Excel.Application')
        if not is_fresh_instance(self.app):                  # 人の Excel につながったら触らない（閉じる段でブックを閉じてしまう）
            self.app = None
            raise ValueError('別の Excel を起こせず、使っている Excel につながったので、触らずに止めました')
        self.pid = win32process.GetWindowThreadProcessId(self.app.Hwnd)[1]
        self.app.DisplayAlerts = False
        return self

    def guard(self, sec):
        from vbam_rehearse import _watchdog
        timer, self.fired = _watchdog(self.pid, sec)
        timer.start()
        return timer

    def open(self, path):
        self.app.EnableEvents = False
        timer = self.guard(120)
        try:
            return self.app.Workbooks.Open(path, 0)
        finally:
            timer.cancel()
            with contextlib.suppress(Exception):
                self.app.EnableEvents = True

    def __exit__(self, *_):
        import gc
        from vbam_turbo_try import _pid_alive
        timer = self.guard(20)
        with contextlib.suppress(Exception):
            for b in list(self.app.Workbooks):
                b.Close(False)
        with contextlib.suppress(Exception):
            self.app.Quit()
        self.app = None
        gc.collect()
        t0 = time.time()
        while _pid_alive(self.pid) and time.time() - t0 < 5:
            time.sleep(0.1)
        timer.cancel()
        if _pid_alive(self.pid):
            subprocess.run(['taskkill', '/PID', str(self.pid), '/F'], capture_output=True, timeout=20)


def _compile(xl, wb):
    from vbam_vba import _compile_vbproject
    timer = xl.guard(90)
    try:
        return _compile_vbproject(xl.app, wb) or {}
    finally:
        timer.cancel()


def fix_copy(xl, sc, path, work):
    """写しを直して保存する → 見せる行。外れは ValueError"""
    wb = xl.open(path)
    try:
        if wb.VBProject.Protection:
            raise ValueError('VBA にパスワードが掛かっていて直せません')
        before = _read_modules(wb)
        marks = _shortcuts(wb, work)
        planned, made = plan_edits(before, sc.get('edits') or [])
        changed = [m for m in planned if m in made or '\n'.join(planned[m]) != before[m].replace('\r\n', '\n')]
        for m in changed:
            if m in made:
                wb.VBProject.VBComponents.Add(1).Name = m
            cm = wb.VBProject.VBComponents(m).CodeModule
            now = cm.Lines(1, cm.CountOfLines).split('\r\n') if cm.CountOfLines else []
            if m in made and now:                            # 「変数の宣言を強制する」の設定で勝手に入る行
                cm.DeleteLines(1, cm.CountOfLines)
                now = []
            for kind, at, ls in line_ops(now, planned[m]):
                if kind == 'replace':
                    cm.ReplaceLine(at, ls[0])
                elif kind == 'delete':
                    cm.DeleteLines(at, len(ls))
                else:
                    cm.InsertLines(at, '\r\n'.join(ls))
        actual = {m: t.split('\r\n') for m, t in _read_modules(wb).items()}
        case = case_changes({m: t.replace('\r\n', '\n').split('\n') for m, t in before.items() if m not in changed}, actual)
        kept = {ln for m in changed if m in before for ln in before[m].replace('\r\n', '\n').split('\n')}
        case += [c for c in case_changes({m: planned[m] for m in changed}, actual) if any(k.strip() == c[1] for k in kept)]
        note = ([f'気づき: 足した名前に合わせて、VBE がほかの行の大小文字を替えました（動きは同じ・{len(case)} 行）: ' + ' / '.join(f'{a[:50]} → {b[:50]}' for _m, a, b in case[:3])]
                if case else [])
        lost = marks - _shortcuts(wb, work)
        if lost:
            raise ValueError('ショートカットの印が消えます: ' + ' / '.join(sorted(lost)))
        lines = [f'マクロ: {m}' + ('（新しいモジュール）' if m in made else f'（{len(before[m].splitlines())} → {len(actual[m])} 行）') for m in changed] + note
        for s in sc.get('sheets') or []:
            names = [x.Name for x in wb.Sheets]
            if s.get('new'):
                if s['sheet'] in names:
                    raise ValueError(f'同じ名前のシートがあります: {s["sheet"]}')
                front = wb.ActiveSheet.Name
                wb.Sheets.Add(None, wb.Sheets(s.get('after') or names[-1])).Name = s['sheet']
                wb.Sheets(front).Activate()
            elif s['sheet'] not in names:
                raise ValueError(f'シートがありません: {s["sheet"]}')
            ws = wb.Sheets(s['sheet'])
            _put(ws, s.get('cells'))
            for col, w in (s.get('widths') or {}).items():
                ws.Columns(col).ColumnWidth = w
            lines.append(f'シート: {s["sheet"]}' + ('（新しいシート）' if s.get('new') else '') + f' {"・".join(s.get("cells") or {})}')
        if changed:
            res = _compile(xl, wb)
            if res.get('ok') is False:
                raise ValueError(f'コンパイルが通りません: {res.get("detail")}')
            lines.append('コンパイル: ' + ('OK' if res.get('state') != 'unavailable' else f'見られませんでした（{res.get("detail")}）'))
        wb.Save()
        return lines
    finally:
        with contextlib.suppress(Exception):
            wb.Close(False)


def _same(got, text, want):
    if want is None or want == '':
        return got in (None, '')
    if isinstance(want, dict):
        return str(want.get('has', '')) in str(text if got is None or not isinstance(got, str) else got)
    if isinstance(want, (int, float)) and not isinstance(want, bool) and isinstance(got, (int, float)):
        return abs(got - want) < 1e-9
    return str(want) in (str(got), text)


def _cell(xl, wb, target, at):
    """「シート!A1」か「[本.xlsx]シート!A1」→ セル。本を書いていなければ、撃つ相手のブック → マクロのブックの順に探す"""
    sh, cell = at.rsplit('!', 1)
    m = re.match(r'\[(.+?)\](.+)$', sh)
    if m:
        return xl.app.Workbooks(m.group(1)).Sheets(m.group(2)).Range(cell)
    return (target if sh in {x.Name for x in target.Sheets} else wb).Sheets(sh).Range(cell)


def _put(ws, cells):
    for at, v in (cells or {}).items():
        if isinstance(v, list):
            rows = [x if isinstance(x, list) else [x] for x in v]
            wide = max(len(x) for x in rows)
            at = ws.Range(at)
            ws.Range(at.Cells(1, 1), at.Cells(len(rows), wide)).Value = tuple(tuple(x + [None] * (wide - len(x))) for x in rows)
        else:
            ws.Range(at).Value = v


def _make_books(xl, books, work):
    """マクロを撃つ相手のブックを置き場に作って開く（道が書いてあれば、その写し）"""
    for name, what in books.items():
        path = os.path.join(work, name)
        if isinstance(what, str) and what != 'sample':
            xl.open(_copy(what, path))
            continue
        b = xl.app.Workbooks.Add(-4167)                      # シート 1 枚
        for k, (sheet, cells) in enumerate(({'表': {'A1': SAMPLE}} if what == 'sample' else what).items()):
            ws = b.Worksheets(1) if not k else b.Worksheets.Add(None, b.Worksheets(k))
            ws.Name = sheet
            _put(ws, cells)
        b.Worksheets(1).Activate()
        b.SaveAs(path, 52 if name.lower().endswith('.xlsm') else 51)


_DESK = [(re.compile(r'CreateObject\("WScript\.Shell"\)\.SpecialFolders(?:\.Item)?\(\s*"Desktop"\s*\)', re.I), '"{desk}"'),
         (re.compile(r'Environ\$?\(\s*"USERPROFILE"\s*\)\s*&\s*"\\Desktop(?=["\\])', re.I), '"{desk}')]
_SETTING = re.compile(r'\b((?:Save|Get|Delete)Setting|GetAllSettings)(\s*\(?\s*)"([^"]+)"', re.I)
_SETTING_VAR = re.compile(r'\b(?:Save|Delete)Setting\s*\(?\s*(?!")\w', re.I)


def redirect_lines(lines, desk, swap, safe):
    """試しの写しの行を、外へ出ない形に替える（純 Python）→ ({行番号(1〜): 新しい行}, {数えた物}, 試し用の設定の名前)"""
    new, seen, apps = {}, {}, set()

    def count(key, n):
        if n:
            seen[key] = seen.get(key, 0) + n
    for i, ln in enumerate(lines, 1):
        if ln.lstrip().startswith("'"):
            continue
        now = ln
        for a, b in swap.items():
            count(a, now.count(a))
            now = now.replace(a, b)
        if safe:
            for pat, to in _DESK:
                now, n = pat.subn(lambda m, to=to: to.replace('{desk}', desk), now)
                count('デスクトップ', n)
            apps |= {m.group(3) + TRY_MARK for m in _SETTING.finditer(now)}
            now, n = _SETTING.subn(lambda m: f'{m.group(1)}{m.group(2)}"{m.group(3)}{TRY_MARK}"', now)
            count('設定', n)
            count('設定（名前が変数）', len(_SETTING_VAR.findall(now)))
        if now != ln:
            new[i] = now
    return new, seen, apps


TRY_MARK = '_試し'


def _redirect(wb, sc, work):
    """試しの写しのコードを向け替える → (見せる行, 試し用の設定の名前)。差し替える文が無ければ ValueError"""
    desk, total, apps = os.path.join(work, 'デスクトップ'), {}, set()
    swap = {a: b.replace('{work}', work) for a, b in (sc.get('swap') or {}).items()}
    for c in wb.VBProject.VBComponents:
        cm = c.CodeModule
        if not cm.CountOfLines:
            continue
        new, seen, more = redirect_lines(cm.Lines(1, cm.CountOfLines).split('\r\n'), desk, swap, sc.get('safe'))
        for at, ln in new.items():
            cm.ReplaceLine(at, ln)
        for k, n in seen.items():
            total[k] = total.get(k, 0) + n
        apps |= more
    miss = [a for a in swap if not total.get(a)]
    if miss:
        raise ValueError('"swap" の文がコードにありません: ' + ' / '.join(miss))
    if total.get('デスクトップ'):
        os.makedirs(desk, exist_ok=True)
    told = [f'{k} {n} か所' for k, n in total.items() if k != '設定（名前が変数）']
    return ([f'試し用に向け替え: {"・".join(told)}'] if told else []) + (
        [f'気づき: 設定の名前が変数で書かれた SaveSetting / DeleteSetting が {total["設定（名前が変数）"]} か所あり、向け替えていません（本物の設定が変わることがある）']
        if total.get('設定（名前が変数）') else []), apps


class _Shots:
    """動かしているあいだに開いた窓（UserForm・ターボの窓）の写真を撮って閉じる"""

    def __init__(self, pid, stem, wait=2.0):
        self.pid, self.stem, self.wait, self.shots, self.titles = pid, stem, wait, [], []
        self._end = threading.Event()
        self._th = threading.Thread(target=self._loop, daemon=True)
        self._th.start()

    def _now(self):
        import win32gui
        import win32process
        found = []

        def see(h, _):
            with contextlib.suppress(Exception):
                if (win32gui.IsWindowVisible(h) and win32gui.GetClassName(h).startswith(('TurboWV2', 'Thunder'))
                        and win32process.GetWindowThreadProcessId(h)[1] == self.pid):
                    found.append(h)
        with contextlib.suppress(Exception):
            win32gui.EnumWindows(see, None)
        return found

    def _loop(self):
        import win32con
        import win32gui
        from vbam_turbo import _capture_hwnd_png
        seen, sent = {}, {}
        while not self._end.wait(0.2):
            for h in self._now():
                t = time.time()
                if t - seen.setdefault(h, t) < self.wait or t - sent.get(h, 0) < 3:
                    continue
                with contextlib.suppress(Exception):
                    if h not in sent:
                        png = f'{self.stem}{"_" + str(len(self.shots) + 1) if self.shots else ""}.png'
                        self.titles.append(win32gui.GetWindowText(h) or '（題なし）')
                        if _capture_hwnd_png(h, png)[0]:
                            self.shots.append(png)
                    sent[h] = t
                    if win32gui.GetClassName(h).startswith('Turbo'):
                        self._press_x(h)                     # ターボの窓は WM_CLOSE では閉じない
                    else:
                        win32gui.PostMessage(h, win32con.WM_CLOSE, 0, 0)

    def _press_x(self, h):
        """题の帯の右端の × を押す（閉じるまで戻らないマクロの窓は、これで閉じて先へ進む）"""
        import ctypes
        import win32api
        import win32gui
        from vbam_turbo import _restore_thread_dpi, _with_per_monitor_dpi
        kids = []
        win32gui.EnumChildWindows(h, lambda c, _: kids.append(c) if win32gui.GetClassName(c) == 'Chrome_RenderWidgetHostHWND' else None, None)
        prev = _with_per_monitor_dpi()
        try:
            _l, top, right, _b = win32gui.GetWindowRect(h)
            off = round(16 * ctypes.windll.user32.GetDpiForWindow(h) / 96)
            at = win32api.MAKELONG(*win32gui.ScreenToClient(kids[0], (right - off, top + off)))
            for msg, key in ((0x200, 0), (0x201, 1), (0x202, 0)):
                win32gui.PostMessage(kids[0], msg, key, at)
                time.sleep(0.06)
        finally:
            _restore_thread_dpi(prev)

    def stop(self, must, clean=None):
        """開いたまま戻るマクロの窓も待つ（must＝窓が開くはず）。clean＝写真の後に残ったターボの窓を片付ける手"""
        t0 = time.time()
        while time.time() - t0 < 8:
            now = self._now()
            if not now and (self.titles or (not must and time.time() - t0 > 1.5)):       # 窓は、マクロが戻った少し後に出ることがある
                break
            if clean and now and len(self.titles) >= len(now):
                break
            time.sleep(0.1)
        self._end.set()
        self._th.join(3)
        if clean and self.titles:
            with contextlib.suppress(Exception):
                clean()


def _values(book):
    """{シート: {(行, 列): 値}}（2 万マスを超えるシートは None）"""
    out = {}
    for ws in book.Worksheets:
        u = ws.UsedRange
        if u.CountLarge > 20000:
            out[ws.Name] = None
            continue
        v, top, left = u.Value, u.Row, u.Column
        v = v if isinstance(v, tuple) else ((v,),)
        out[ws.Name] = {(top + i, left + k): x for i, row in enumerate(v) for k, x in enumerate(row) if x is not None}
    return out


def _show(v):
    if v is None:
        return '空'
    if isinstance(v, datetime.datetime):
        return v.strftime('%Y/%m/%d' if (v.hour, v.minute, v.second) == (0, 0, 0) else '%Y/%m/%d %H:%M:%S')
    return repr(v[:30] + '…' if isinstance(v, str) and len(v) > 30 else int(v) if isinstance(v, float) and v.is_integer() else v)


def changes(a, b, most=6):
    """前後の値の違いを短い言葉で（純 Python）"""
    def at(rc):
        n, s = rc[1], ''
        while n:
            n, k = divmod(n - 1, 26)
            s = chr(65 + k) + s
        return f'{s}{rc[0]}'
    out = [f'増えたシート {n}（{len(b[n] or {})} マス）' for n in b if n not in a] + [f'消えたシート {n}' for n in a if n not in b]
    for n in b:
        if n not in a:
            continue
        if a[n] is None or b[n] is None:
            out.append(f'{n}: 大きいので比べていません')
            continue
        diff = sorted(k for k in {*a[n], *b[n]} if a[n].get(k) != b[n].get(k))
        if diff:
            out.append(f'{n} {len(diff)} マス（' + '・'.join(f'{at(k)} {_show(a[n].get(k))}→{_show(b[n].get(k))}' for k in diff[:most])
                       + (' …' if len(diff) > most else '') + '）')
    return out


@contextlib.contextmanager
def _keep_clipboard():
    """クリップボードの文字を控え、変わっていたら戻す（絵やファイルは戻せないので触らない）"""
    import win32clipboard as cb

    def read():
        for _ in range(10):
            try:
                cb.OpenClipboard()
            except Exception:
                time.sleep(0.05)
                continue
            try:
                return cb.GetClipboardData(13) if cb.IsClipboardFormatAvailable(13) else None
            except Exception:       # ほかのプログラム（同時に走る試しも）が横から閉じた
                time.sleep(0.05)
                continue
            finally:
                with contextlib.suppress(Exception):
                    cb.CloseClipboard()
        return None
    was = read()
    try:
        yield
    finally:
        if was and read() != was:
            with contextlib.suppress(Exception):
                cb.OpenClipboard()
                try:
                    cb.EmptyClipboard()
                    cb.SetClipboardText(was, 13)
                finally:
                    cb.CloseClipboard()


def _tree(work):
    return {os.path.relpath(p, work).replace('\\', '/') for p in glob.glob(os.path.join(work, '**', '*'), recursive=True) if os.path.isfile(p)}


def run_tests(xl, sc, path, work, before=False):
    """写しの上で試しを順に動かす → [(通ったか, 名前, 見せる言葉)]。before＝直す前のブック（まだ無いマクロの試しは飛ばす）"""
    from vbam_vba import _start_dialog_watcher
    tests = json.loads(json.dumps(sc.get('tests') or [], ensure_ascii=False).replace('{work}', work.replace('\\', '/').replace('/', '\\\\')))
    for name, src in (sc.get('files') or {}).items():
        if src:
            _copy(src, os.path.join(work, name))
        else:
            os.makedirs(os.path.join(work, name), exist_ok=True)
    out, books, apps = [], sc.get('books') or {}, set()
    wb = xl.open(path)

    try:
        told = []
        if sc.get('safe') or sc.get('swap'):
            if wb.VBProject.Protection:
                raise ValueError('VBA にパスワードが掛かっていて試せません')
            told, apps = _redirect(wb, sc, work)
        sc.setdefault('told', []).extend(x for x in told if x not in sc.get('told', []))
        extra = sc.get('test_code') or {}
        if before:
            extra, have = {}, {p.lower() for t in _read_modules(wb).values() for p in proc_names(t)}
            out = [(False, t.get('name') or t['run'], '直す前には無いマクロ') for t in tests if t['run'].split('.')[-1].lower() not in have]
            tests = [t for t in tests if t['run'].split('.')[-1].lower() in have]
        for m, code in extra.items():
            cm = wb.VBProject.VBComponents(m).CodeModule
            cm.InsertLines(cm.CountOfLines + 1, '\r\n'.join(_lines(code)))
        have = {p.lower(): p for t in _read_modules(wb).values() for p in proc_names(t)}
        lost = [t['run'] for t in tests if t['run'].split('.')[-1].lower() not in have]
        if lost:
            return [(False, x, 'そのマクロはありません' + (f'（もしかして: {"・".join(near)}）' if (near := [have[c] for c in difflib.get_close_matches(x.split('.')[-1].lower(), have, 3)]) else ''))
                    for x in lost]
        h = wb.VBProject.VBComponents.Add(1)
        h.Name = HARNESS
        if h.CodeModule.CountOfLines:
            h.CodeModule.DeleteLines(1, h.CodeModule.CountOfLines)
        h.CodeModule.AddFromString(harness(tests, sorted(apps)))
        res = _compile(xl, wb)
        if res.get('ok') is False:
            return [(False, '試しの準備', f'試しの呼び方でコンパイルが通りません: {res.get("detail")}')]
        _make_books(xl, books, work)
        for n, t in enumerate(tests, 1):
            name, bad = t.get('name') or t['run'], []
            on = t.get('on') or next(iter(books), wb.Name)
            try:
                target = wb if on == wb.Name else xl.app.Workbooks(on)
            except Exception:
                out.append((False, name, f'撃つ相手のブック {on} が閉じられています'))
                continue
            with contextlib.suppress(Exception):
                target.Activate()
                target.Windows(1).Activate()                     # 前の試しがほかの本を前に出していても、使う人と同じ所から（wb.Activate だけでは、マクロからは前の本のまま）
            for at, v in (t.get('set') or {}).items():
                _cell(xl, wb, target, at).Value = v
            if t.get('do'):
                timer = xl.guard(60)
                try:
                    wrong = str(xl.app.Run(f"'{wb.Name}'!{HARNESS}.用意{n}") or '')
                finally:
                    timer.cancel()
                if wrong:
                    out.append((False, name, f'"do" で止まりました: {wrong}'))
                    continue
            was = _values(target) if sc.get('safe') else {}
            files, t0 = _tree(work), time.time()
            watcher = _start_dialog_watcher(xl.app, t.get('dialog'), t.get('input'))
            shots = _Shots(xl.pid, os.path.join(work, f'写真_{n}')) if t.get('window') else None
            sec = float(t.get('sec') or 60)
            timer = xl.guard(sec)
            try:
                got = str(xl.app.Run(f"'{wb.Name}'!{HARNESS}.撃つ{n}") or '')
            except Exception as ex:
                got = '' if '-2146788248' in str(ex) else f'ERR|{ex}'      # End を実行した
            finally:
                took = time.time() - t0
                if shots:
                    shots.stop(t['window'] is True and not xl.fired['hit'],
                               (lambda: xl.app.Run(f"'{wb.Name}'!TurboWV2.完全に片付ける")) if '完全に片付ける' in have else None)
                timer.cancel()
                watcher.stop()
            if xl.fired['hit']:
                out.append((False, name, f'{sec:g} 秒で終わらず止めました（終わらない繰り返しか、押されるのを待つ窓）。続きの試しは動かしていません'))
                return out
            said = ' ／ '.join(getattr(watcher, 'texts', None) or []) or str(getattr(watcher, 'last_text', '') or '')
            err = got[4:] if got.startswith('ERR|') else ''
            if t.get('error'):
                if t['error'] not in err:
                    bad.append(f'誤り「{t["error"]}」が出るはずが、' + (err or '出ませんでした'))
            elif err:
                bad.append(f'止まりました: {err}')
            elif not got:
                bad.append('途中で終わりました（End か、誤りの窓）')
            elif 'is' in t and got[3:] != ('' if t['is'] is None else str(t['is'])):
                bad.append(f'返り値: {got[3:]!r}（はず: {t["is"]!r}）')
            if t.get('says') and t['says'] not in said:
                bad.append(f'窓の文「{t["says"]}」が出ません（出た文: {said or "なし"}）')
            for at, want in (t.get('cells') or {}).items():
                try:
                    c = _cell(xl, wb, target, at)
                    v, text = c.Value, str(c.Text)
                except Exception:
                    bad.append(f'{at} が読めません')
                    continue
                if not _same(v, text, want):
                    bad.append(f'{at}: {v!r}（はず: {want!r}）')
            for k, (expr, want) in enumerate((t.get('see') or {}).items(), 1):
                v = xl.app.Run(f"'{wb.Name}'!{HARNESS}.見る{n}_{k}")
                if not _same(v, '' if v is None else str(v), want):
                    bad.append(f'{expr}: {_show(v)}（はず: {want!r}）')
            if shots and t['window'] is True and not shots.titles:
                bad.append('窓が開きません')
            fresh = sorted(p for p in _tree(work) - files if not os.path.basename(p).startswith(('写真_', '~$')))
            bad += [f'出来るはずのファイルがありません: {p}' for p in t.get('made') or []
                    if not glob.glob(os.path.join(work, p), recursive=True)]
            note = [f'{took:.1f} 秒'] + ([f'出来た物 {"・".join(fresh[:6])}' + (f' ほか {len(fresh) - 6}' if len(fresh) > 6 else '')] if fresh else [])
            if said:
                note.append(f'窓: {said[:160]}')
            if shots and shots.titles:
                note.append(f'開いた窓: {"・".join(shots.titles)}（写真 {"・".join(shots.shots) or "なし"}）')
            if sc.get('safe'):
                try:
                    note += changes(was, _values(target)) or ['セルの値は変わっていません']
                except Exception:
                    note.append(f'{on} が閉じられました')
            left = [b.Name for b in xl.app.Workbooks if b.Name != wb.Name and b.Name not in books]
            if left:
                note.append(f'開いたままのブック: {"・".join(left)}')
            out.append((not bad, name, ' / '.join(bad + note)))
        return out
    finally:
        if not getattr(xl, 'fired', {}).get('hit'):
            if apps:
                with contextlib.suppress(Exception):
                    xl.app.Run(f"'{wb.Name}'!{HARNESS}.設定を消す")
            with contextlib.suppress(Exception):
                wb.Close(False)
            with contextlib.suppress(Exception):
                for b in list(xl.app.Workbooks):
                    b.Close(False)


def book_fix(sc, apply=False):
    """→ {'ok', 'lines', 'work', 'applied'}"""
    book, name, t0 = sc['book'], os.path.basename(sc['book']), time.time()
    lines, sc = [], dict(sc)
    if is_open(book) and not apply and not sc.get('edits') and not sc.get('sheets'):
        lines.append('開いているブックなので、最後に保存した形の写しで試します（保存していない直しは入らない）')
    elif is_open(book):
        return {'ok': False, 'lines': ['このブックは開いています（か、読み取り専用です）。開いたまま直すなら vba_fix、こちらを使うなら閉じてから'], 'applied': False}
    first = _sha(book)
    for old in glob.glob(os.path.join(tempfile.gettempdir(), 'book_fix_*')):      # 3 日より前の置き場は片付ける
        with contextlib.suppress(OSError):
            if time.time() - os.path.getmtime(old) > 3 * 86400:
                shutil.rmtree(old, ignore_errors=True)
    root = tempfile.mkdtemp(prefix='book_fix_')
    res = {'ok': False, 'lines': lines, 'work': root, 'applied': False}
    fixed = _copy(book, os.path.join(root, '直した写し', name))
    try:
        with _keep_clipboard(), _Xl() as xl:
            if not sc.get('safe'):                           # 見るだけ（macro-try）なら直す段は要らない
                lines += fix_copy(xl, sc, fixed, root)
            good = []
            for label, src in ([('直す前', book)] if sc.get('before') else []) + [('写し' if sc.get('safe') else '直した後', fixed)]:
                if not sc.get('tests'):
                    break
                if xl.app is None or getattr(xl, 'fired', {}).get('hit'):
                    xl.__exit__()                            # 直す前のブックで止まった台は捨てて、起こし直す
                    xl.__enter__()
                work = os.path.join(root, '試し_' + label)
                good = run_tests(xl, sc, _copy(src, os.path.join(work, name)), work, before=label == '直す前')
                lines += sc.pop('told', [])
                lines.append(f'試し（{label}）: {sum(g[0] for g in good)}/{len(sc["tests"])} 通過')
                lines += [f'  {"✓" if ok else "✗"} {nm}: {why}' for ok, nm, why in good]
    except ValueError as ex:
        lines.append(f'✗ {ex}')
        return res
    except Exception as ex:
        lines.append(f'✗ 途中で止まりました: {str(ex)[:300]}')
        return res
    res['ok'] = len(good) == len(sc.get('tests') or []) and all(g[0] for g in good)
    lines.append(f'置き場: {root}（' + ('試しで出来た物' if sc.get('safe') else '直した写し・試しで出来た物') + '）')
    if not res['ok'] or not apply:
        lines.append('本物は触っていません' + ('（入れるなら --apply）' if res['ok'] and not sc.get('safe') else ''))
    elif not sc.get('tests'):
        res['ok'] = False
        lines.append('✗ "tests" が無いので本物には入れていません（動かして確かめる試しを 1 つは書いてください）')
    elif is_open(book) or _sha(book) != first:
        res['ok'] = False
        lines.append('✗ 試しているあいだに本物が開かれたか変わったので、入れていません')
    else:
        keep = make_backup(book, 'book-fix', quiet=True)
        if not keep or _sha(keep) != first:
            res['ok'] = False
            lines.append('✗ 控えが取れないので、入れていません')
        else:
            try:
                shutil.copyfile(fixed, book)
                res['applied'] = _sha(book) == _sha(fixed)
            finally:
                if not res['applied']:
                    shutil.copyfile(keep, book)
            res['ok'] = res['applied']
            lines.append((f'本物に入れました（試したのと同じファイル）: {book}' if res['applied'] else '✗ 入れられず、元に戻しました') + f'\n控え: {keep}')
    lines.append(f'{time.time() - t0:.0f} 秒')
    return res


def cmd_book_fix(args):
    """閉じているブックを写しで直し、動かして試し、通ったら本物に入れる: book-fix 直し.json [--apply]"""
    pos = list(args.posargs or [])
    if not pos:
        print(__doc__)
        return False
    try:
        sc = load_script(pos[0])
    except (ValueError, OSError) as ex:
        print(f'✗ 台本: {ex}')
        return False
    rep = book_fix(sc, apply=bool(getattr(args, 'apply', False) or sc.get('apply')))
    print(f"===== book-fix: {os.path.basename(sc['book'])} =====")
    print('\n'.join(rep['lines']))
    print('✓ book-fix PASS' if rep['ok'] else '✗ book-fix FAIL')
    return rep['ok']


def quick_script(book, macros, table=None):
    """macro-try ブック マクロ名… の短い撃ち方 → 台本。table＝'sample' か実物の表の道"""
    books = {'試しの表.xlsx': 'sample'} if table == 'sample' else {os.path.basename(table): os.path.abspath(table)} if table else {}
    return {'book': book, 'books': books, 'tests': [{'run': m, 'window': 'auto'} for m in macros]}


def cmd_macro_try(args):
    """ブックの写しを別の Excel で開き、マクロを動かして、変わった所を見る: macro-try ブック マクロ名… [--table] ／ macro-try 試し.json"""
    pos, table = list(args.posargs or []), getattr(args, 'table', None)
    if not pos:
        print(TRY_DOC)
        return False
    try:
        if pos[0].lower().endswith('.json'):
            sc = load_script(pos[0])
        elif len(pos) < 2:
            raise ValueError('動かすマクロの名前を書いてください（名前の一覧: list-file ブック）')
        else:
            sc = load_script(quick_script(pos[0], pos[1:], table))
        if sc.get('edits') or sc.get('sheets') or sc.get('apply'):
            raise ValueError('直す台本（"edits"・"sheets"・"apply"）は book-fix で撃ってください。macro-try は動かして見るだけ')
        if not sc.get('tests'):
            raise ValueError('"tests" を書いてください')
    except (ValueError, OSError) as ex:
        print(f'✗ 台本: {ex}')
        return False
    rep = book_fix({**sc, 'safe': True, 'before': False})
    print(f"===== macro-try: {os.path.basename(sc['book'])} =====")
    print('\n'.join(rep['lines']))
    print('✓ macro-try PASS' if rep['ok'] else '✗ macro-try FAIL')
    return rep['ok']
