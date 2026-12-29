# -*- coding: utf-8 -*-
"""turbo-apply — 直した道具を開いているブックへ 1 手で入れて、全部の画面を 1 枚の写真にする（2026-12-29）

控え → TurboWV2 の入れ替え → 全体コンパイル → 保存 → 写真。窓は 1 つも出さない:
写真はブックのモジュールに持たせた HTML を読んで組み立て、Edge の裏の画面で撮る。
（これまでは毎回、写しを作って窓を開いて撮る台本と、本体へ入れる台本を手で書いていた）
"""
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
from pathlib import Path

import vbam_turbo as vt
from vbam_core import SCRIPT_DIR, get_workbook, make_backup

SCREENS_FILE = os.path.join(SCRIPT_DIR, '_turbo_screens.png')
_TOKEN = re.compile(r'\s*&?\s*(?:"((?:[^"]|"")*)"|([\w.$]+)(?:\(((?:"(?:[^"]|"")*"|[^()"])*)\))?)')
_ARG = re.compile(r'"((?:[^"]|"")*)"|(-?\d+)')
_WORDS = {'vbLf': '\n', 'vbCrLf': '\r\n', 'vbCr': '\r', 'vbTab': '\t'}


def _module_functions(code):
    """{関数名: 「文 = 文 & …」の右辺の並び}"""
    text = re.sub(r' _\r?\n\s*', ' ', code)
    out = {}
    for m in re.finditer(r'(?ms)^(?:Private |Public )?Function (TB_画面\w*)\(\) As String\r?$(.*?)^End Function', text):
        out[m.group(1)] = re.findall(r'(?m)^\s*文 = (?:文 & )?(.*?)\r?$', m.group(2))
    return out


def _text_of(name, funcs):
    out = []
    for expr in funcs.get(name, []):
        pos = 0
        while True:
            m = _TOKEN.match(expr, pos)
            if not m:
                break
            pos = m.end()
            if m.group(1) is not None:
                out.append(m.group(1).replace('""', '"'))
                continue
            word = m.group(2).split('.')[-1]
            args = [a.replace('""', '"') or n for a, n in _ARG.findall(m.group(3) or '')]
            if word in _WORDS:
                out.append(_WORDS[word])
            elif word == '画面の様式':
                out.append(vt._screen_css_common().replace('@BG@', args[0]).replace('@W@', args[1]).replace('@H@', args[2]))
            elif word == '画面の色':
                css = vt._TURBO_TINT_CSS
                for key, colour in zip(vt._TINT_KEYS, args):
                    css = css.replace(key, colour)
                out.append(css)
            elif word == '画面の動き':
                out.append(vt._TURBO_JS)
            elif word in ('ChrW', 'ChrW$') and args:
                out.append(chr(int(args[0]) % 65536))
            elif word in funcs:
                out.append(_text_of(word, funcs))
    return ''.join(out)


def screen_pages(code, tone=''):
    """モジュールの中の画面（TB_画面_名前）を、窓に出るのと同じ形に組み立てる → [(名前, 幅, 高さ, HTML)]（純 Python）"""
    funcs = _module_functions(code)
    out = []
    for name in funcs:
        if not name.startswith('TB_画面_'):
            continue
        html = _text_of(name, funcs)
        size = re.search(r'data-width="(\d+)" data-height="(\d+)"', html)
        if not size:
            continue
        title = re.search(r'<title>(.*?)</title>', html)
        head = ('<head><script>window.chrome=window.chrome||{};window.chrome.webview={postMessage(){},addEventListener(){}};'
                "window.__turboNonce='shot';window.__turboModal=1;window.__turboTitle0=" + json.dumps(title.group(1) if title else '')
                + ';window.__turboTones=' + vt.turbo_tone_table() + ';window.__turboTone0=' + json.dumps(tone) + ';</script>'
                + vt._TURBO_BAND.replace('@F@', '12'))
        out.append((name[len('TB_画面_'):], int(size.group(1)), int(size.group(2)), html.replace('<head>', head, 1)))
    return out


def _band_height():
    m = re.search(r'TB_帯の高さ(?: As \w+)? = (\d+)', vt.turbo_runtime_source())
    return int(m.group(1)) if m else 32


def _saved_tone():
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\VB and VBA Program Settings\TurboWV2\画面') as k:
            return str(winreg.QueryValueEx(k, '配色')[0])
    except OSError:
        return ''


def _browser():
    for p in (r'%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe', r'%ProgramFiles%\Microsoft\Edge\Application\msedge.exe',
              r'%ProgramFiles%\Google\Chrome\Application\chrome.exe'):
        p = os.path.expandvars(p)
        if os.path.exists(p):
            return p
    return None


def _render(pages, out, width=1400, scale=1.0):
    """画面を 1 枚の紙に並べて、裏の画面で 1 回だけ撮る"""
    exe = _browser()
    if not exe:
        return False
    tmp = tempfile.mkdtemp(prefix='tb_screens_')
    try:
        band, x, y, row, cells = _band_height(), 10, 10, 0, []
        for i, (name, w, h, html) in enumerate(pages):
            Path(tmp, f'p{i}.html').write_text(html, encoding='utf-8')
            if x > 10 and x + w > width - 10:
                x, y, row = 10, y + row + 10, 0
            cells.append(f'<iframe src="p{i}.html" style="position:absolute;left:{x}px;top:{y}px;width:{w}px;height:{h + band}px;border:0"></iframe>')
            x, row = x + w + 10, max(row, h + band)
        Path(tmp, 'index.html').write_text('<!DOCTYPE html><meta charset="utf-8"><body style="margin:0;background:#666">' + ''.join(cells), encoding='utf-8')
        if os.path.exists(out):
            os.remove(out)
        subprocess.run([exe, '--headless=new', '--disable-gpu', '--no-first-run', '--hide-scrollbars', f'--force-device-scale-factor={scale:g}', f'--user-data-dir={tmp}\\prof',
                        f'--window-size={width},{y + row + 110}', '--virtual-time-budget=1500', f'--screenshot={out}',
                        Path(tmp, 'index.html').as_uri()], capture_output=True, timeout=60)
        return os.path.exists(out)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def shoot_screens(wb, out=SCREENS_FILE):
    """ブックの全部の画面を 1 枚に撮る → 撮った画面の名前の並び（撮れなければ空）"""
    pages, tone = [], _saved_tone()
    for c in wb.VBProject.VBComponents:
        cm = c.CodeModule
        if c.Type != 1 or not cm.CountOfLines:
            continue
        code = cm.Lines(1, cm.CountOfLines)
        if 'TB_画面_' in code:
            pages += screen_pages(code, tone)
    try:                                                 # 窓と同じ字の幅になるよう、Excel の画面の拡大率で撮る
        import ctypes
        scale = (ctypes.windll.user32.GetDpiForWindow(int(wb.Application.Hwnd)) or 96) / 96
    except Exception:
        scale = 1.0
    return [p[0] for p in pages] if pages and _render(pages, out, scale=scale) else []


def _open_windows(xl):
    """この Excel が出している窓（本体と VBE は除く）。あれば入れない＝開いているフォームを勝手に閉じない"""
    import win32gui
    import win32process
    pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
    found = []

    def each(h, _):
        if win32gui.IsWindowVisible(h) and win32process.GetWindowThreadProcessId(h)[1] == pid:
            cls = win32gui.GetClassName(h)
            if cls not in ('XLMAIN', 'wndclass_desked_gsk'):
                found.append(win32gui.GetWindowText(h) or cls)
        return True

    win32gui.EnumWindows(each, None)
    return found


def cmd_turbo_apply(args):
    """直した TurboWV2 を開いているブックへ 1 手で入れる: 控え → 部品 → 全体コンパイル → 保存 → 全部の画面の写真"""
    t0 = time.time()
    pos = list(args.posargs or [])
    xl, wb = get_workbook(pos[0] if pos else None)
    if getattr(args, 'if_turbo', False) and not any(c.Name == 'TurboWV2' for c in wb.VBProject.VBComponents):
        print(f'{wb.Name}: ターボのブックではないので何もしません')
        return True
    if not getattr(args, 'shot_only', False):
        busy = _open_windows(xl)
        if busy:
            print(f"✗ 窓が開いているので入れません（閉じてからもう一度）: {'・'.join(busy)}")
            return False
        if not str(wb.Path or '') or wb.ReadOnly:
            print(f'✗ {wb.Name}: 保存先の無いブック・読み取り専用のブックには入れません')
            return False
        was_saved = bool(wb.Saved)
        bak = make_backup(wb.FullName, 'turbo-apply', quiet=True)
        if not bak:
            print('✗ 控えが取れないので入れません')
            return False
        st = vt.ensure_turbo_runtime(wb)
        if st == 'failed':
            print('✗ TurboWV2 を入れられませんでした')
            return False
        from vbam_vba import _compile_vbproject
        res = _compile_vbproject(xl, wb)
        if res['state'] == 'error':
            print(f"✗ 全体コンパイルが通りません（保存していません）: {res['detail']}")
            return False
        keep = getattr(args, 'no_save', False)
        if not keep:
            wb.Save()
        elif was_saved and st == 'same':
            wb.Saved = True
        words = {'same': '最新のまま', 'added': '新しく入れた', 'updated': '入れ替えた'}
        done = '保存していません' if keep else ('保存済み' if was_saved else '保存済み（前からの未保存の変更も一緒）')
        print(f"✓ {wb.Name}: TurboWV2 は{words[st]}・全体コンパイル {res['state']}・{done}（控え backups/{os.path.basename(bak)}）")
    names = shoot_screens(wb)
    if names:
        print(f"✓ 画面の写真（{len(names)} 枚を 1 枚に・{'／'.join(names)}）: {SCREENS_FILE}")
    else:
        print('画面の写真: 撮る画面がありません（モジュールに画面を持たせたブックだけ撮れます）')
    print(f'ここまで {time.time() - t0:.1f} 秒')
    return True
