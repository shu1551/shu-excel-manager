"""turbo-try: 閉じているターボのブックを、別の Excel で開いて窓を実際に動かす（短い台本の JSON 1 つ・読み取り専用で開く）。

turbo-test は「いま開いているブックの、部品の名前で押す」試し。こちらは画面を自分で作り込んだブック用で、
使う人の Excel には触らずに、マウス・キー・投げ込み・待ち・写真を順に撃ち、出来た別ブックの中身まで返す。
（PDFコンボで毎回 3,000〜9,000 字の台本を手書きしていたので、道具にした・2027-01-01）

台本（JSON）:
  {"book": "C:/…/PDFコンボ.xlsm", "macro": "PDFコンボを開く", "settings": "PDFコンボ",
   "out": "C:/tmp/x", "files": {"a.pdf": "C:/…/見本.pdf"}, "defs": "const f=()=>1;", "ready": "#pick",
   "steps": [{"js": "send('最近',{__u:'{out}/a.pdf'})"}, {"wait": "now===0", "sec": 15}, {"key": "F2"}, {"click": "#pd_ocr"},
             {"click": [500, 300]}, {"click": {"js": "[x, y] を返す式"}}, {"key": "Control+a"}, {"type": "25"}, {"shot": "a"}, {"expect": "E.dirty"}, {"drop": "{out}/a.pdf"}]}
"""
import ctypes
import glob
import json
import os
import shutil
import subprocess
import tempfile
import threading
import time
import winreg
from pathlib import Path

import vbam_turbo as vt
from vbam_htmlform import _free_port

SETTINGS_ROOT = r'Software\VB and VBA Program Settings'
STEP_KINDS = ('js', 'wait', 'expect', 'click', 'dblclick', 'move', 'drag', 'wheel', 'type', 'key', 'drop', 'shot', 'sleep', 'close')
MODS = {'alt': 1, 'control': 2, 'ctrl': 2, 'shift': 8}
KEYS = {'enter': ('Enter', 13), 'escape': ('Escape', 27), 'esc': ('Escape', 27), 'tab': ('Tab', 9), 'backspace': ('Backspace', 8),
        'delete': ('Delete', 46), 'home': ('Home', 36), 'end': ('End', 35), 'pageup': ('PageUp', 33), 'pagedown': ('PageDown', 34),
        'arrowleft': ('ArrowLeft', 37), 'arrowup': ('ArrowUp', 38), 'arrowright': ('ArrowRight', 39), 'arrowdown': ('ArrowDown', 40),
        'space': (' ', 32), **{f'f{n}': (f'F{n}', 111 + n) for n in range(1, 13)}}


def parse_key(spec):
    """'Control+Shift+s' → (key, 仮想キー番号, 修飾の印)"""
    *mods, last = spec.split('+') if spec != '+' else ['+']
    bits = 0
    for m in mods:
        if m.lower() not in MODS:
            raise ValueError(f'分からない修飾キー: {m}（Control・Shift・Alt）')
        bits |= MODS[m.lower()]
    if last.lower() in KEYS:
        key, code = KEYS[last.lower()]
    elif len(last) == 1:
        key, code = last, ord(last.upper())
    else:
        raise ValueError(f'分からないキー: {last}')
    return key, code, bits


def load_script(data):
    """台本を確かめて、{out} を置き場に置き換えた形で返す（外れは Excel を起こす前に言う）"""
    if not isinstance(data, dict):
        data = json.loads(Path(data).read_text(encoding='utf-8-sig'))
    book = os.path.abspath(data.get('book') or '')
    if not os.path.isfile(book):
        raise ValueError(f'ブックがありません: {book}')
    if not data.get('macro'):
        raise ValueError('"macro"（窓を開くマクロの名前）を書いてください')
    out = os.path.abspath(data.get('out') or os.path.join(tempfile.gettempdir(), 'turbo_try'))
    steps = json.loads(json.dumps(data.get('steps') or [], ensure_ascii=False).replace('{out}', out.replace('\\', '/')))
    for n, st in enumerate(steps, 1):
        kinds = [k for k in STEP_KINDS if k in st] if isinstance(st, dict) else []
        if len(kinds) != 1:
            raise ValueError(f'{n} 手目が読めません（{"・".join(STEP_KINDS)} のどれか 1 つ）: {st}')
        if 'key' in st:
            parse_key(st['key'])
    files = {}
    for name, src in (data.get('files') or {}).items():
        if os.path.basename(name) != name or not os.path.isfile(src):
            raise ValueError(f'写す物がありません: {name} ← {src}')
        files[name] = os.path.abspath(src)
    settings = data.get('settings', Path(book).stem)
    if settings and ('\\' in settings or '/' in settings):
        raise ValueError('"settings" は SaveSetting の 1 つ目の名前だけです')
    return {'book': book, 'macro': data['macro'], 'out': out, 'steps': steps, 'files': files, 'settings': settings,
            'defs': data.get('defs') or '', 'ready': data.get('ready') or '', 'limit': float(data.get('limit') or 120)}


def _read_settings(name):
    """SaveSetting の中身を {区分: {名前: 値}} で控える（無ければ None）"""
    if not name:
        return None
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, SETTINGS_ROOT + '\\' + name) as k:
            out = {}
            for i in range(winreg.QueryInfoKey(k)[0]):
                sec = winreg.EnumKey(k, i)
                with winreg.OpenKey(k, sec) as s:
                    out[sec] = {n: (v, t) for n, v, t in (winreg.EnumValue(s, j) for j in range(winreg.QueryInfoKey(s)[1]))}
            return out
    except FileNotFoundError:
        return None


def _restore_settings(name, before):
    """試しで変わった設定を控えのとおりに戻す。もとと同じなら触らない"""
    if not name or _read_settings(name) == before:
        return False
    path = SETTINGS_ROOT + '\\' + name
    for sec in (_read_settings(name) or {}):
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path + '\\' + sec)
    if before is None:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, path)
        return True
    for sec, vals in before.items():
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path + '\\' + sec) as s:
            for n, (v, t) in vals.items():
                winreg.SetValueEx(s, n, 0, t, v)
    return True


class _Page:
    """窓の画面を、Chrome と同じ口（CDP）で動かす"""

    def __init__(self, ws):
        self.ws = ws

    def js(self, code, arg_wait=True):
        r = self.ws.call('Runtime.evaluate', {'expression': code, 'returnByValue': True, 'awaitPromise': arg_wait, 'userGesture': True})
        res = r.get('result', {})
        if 'exceptionDetails' in res:
            d = res['exceptionDetails']
            raise RuntimeError(((d.get('exception') or {}).get('description') or d.get('text') or 'JS の誤り').splitlines()[0][:300])
        return res.get('result', {}).get('value')

    def spot(self, where):
        """押す所: [x, y] か、{"js": [x, y] を返す式} か、CSS の選び方（見えていて、上に別の物が重なっていない事まで見る）"""
        if isinstance(where, dict):
            got = self.js(where.get('js') or 'null')
            if not isinstance(got, list) or len(got) != 2:
                raise RuntimeError(f'{where}: [x, y] が返りません（{got}）')
            time.sleep(0.15)      # 式の中で送った（スクロールした）後の描き直しを待つ
            where = got
        if isinstance(where, list):
            return float(where[0]), float(where[1])
        r = self.js("(q=>{const e=document.querySelector(q);if(!e)return '見つからない';e.scrollIntoView({block:'nearest',inline:'nearest'});"
                    "const r=e.getBoundingClientRect();if(!r.width||!r.height)return '見えていない';if(e.disabled)return '押せない状態';"
                    "const x=r.left+r.width/2,y=r.top+r.height/2,h=document.elementFromPoint(x,y);"
                    "return h&&(e.contains(h)||h.contains(e))?[x,y]:'上に別の物が重なっている'})(" + json.dumps(where) + ')')
        if isinstance(r, str) or not r:
            raise RuntimeError(f'{where}: {r}')
        return r[0], r[1]

    def mouse(self, kind, x, y, **more):
        self.ws.call('Input.dispatchMouseEvent', {'type': kind, 'x': x, 'y': y, **more})

    def click(self, x, y, count=1):
        self.mouse('mouseMoved', x, y)
        time.sleep(0.05)
        for n in range(1, count + 1):
            for k in ('mousePressed', 'mouseReleased'):
                self.mouse(k, x, y, button='left', clickCount=n)

    def key(self, spec):
        key, code, bits = parse_key(spec)
        base = {'key': key, 'windowsVirtualKeyCode': code, 'modifiers': bits, 'code': f'Key{key.upper()}' if len(key) == 1 and key.isalpha() else key}
        if spec.lower() in ('control+a', 'ctrl+a'):
            base['commands'] = ['selectAll']
        text = '\r' if key == 'Enter' else (key if len(key) == 1 and not bits & 3 else '')
        self.ws.call('Input.dispatchKeyEvent', {'type': 'keyDown' if text else 'rawKeyDown', **base, **({'text': text} if text else {})})
        self.ws.call('Input.dispatchKeyEvent', {'type': 'keyUp', **base})

    def until(self, code, sec):
        t0 = time.time()
        while True:
            if self.js(f'Boolean({code})'):
                return round(time.time() - t0, 1)
            if time.time() - t0 > sec:
                raise TimeoutError(f'{sec} 秒待っても {code} になりません')
            time.sleep(0.05)

    def shot(self, path):
        import base64
        r = self.ws.call('Page.captureScreenshot', {'format': 'png'})
        Path(path).write_bytes(base64.b64decode(r['result']['data']))


def run_step(pg, st, out):
    """1 手を撃って、見せる言葉を返す"""
    if 'js' in st:
        return pg.js(st['js'])
    if 'wait' in st:
        return f"{pg.until(st['wait'], float(st.get('sec', 15)))} 秒で"
    if 'expect' in st:
        got = pg.js(st['expect'])
        want = st.get('is', True)
        if (got != want) if 'is' in st else not got:
            raise AssertionError(f"{st['expect']} → {json.dumps(got, ensure_ascii=False)}" + (f'（求めた値 {json.dumps(want, ensure_ascii=False)}）' if 'is' in st else ''))
        return got
    if 'click' in st or 'dblclick' in st:
        pg.click(*pg.spot(st.get('click', st.get('dblclick'))), count=2 if 'dblclick' in st else 1)
    elif 'move' in st:
        pg.mouse('mouseMoved', *pg.spot(st['move']))
    elif 'drag' in st:
        x1, y1, x2, y2 = st['drag']
        pg.mouse('mouseMoved', x1, y1)
        pg.mouse('mousePressed', x1, y1, button='left', clickCount=1)
        for i in range(1, 9):
            pg.mouse('mouseMoved', x1 + (x2 - x1) * i / 8, y1 + (y2 - y1) * i / 8, button='left', buttons=1)
        pg.mouse('mouseReleased', x2, y2, button='left', clickCount=1)
    elif 'wheel' in st:
        x, y, dy = st['wheel']
        pg.mouse('mouseWheel', x, y, deltaX=0, deltaY=dy, modifiers=MODS.get(str(st.get('mod', '')).lower(), 0))
    elif 'type' in st:
        pg.ws.call('Input.insertText', {'text': str(st['type'])})
    elif 'key' in st:
        pg.key(st['key'])
    elif 'drop' in st:
        files = [os.path.abspath(f) for f in ([st['drop']] if isinstance(st['drop'], str) else st['drop'])]
        x, y = st.get('at') or (400, 300)
        for k in ('dragEnter', 'dragOver', 'drop'):
            pg.ws.call('Input.dispatchDragEvent', {'type': k, 'x': x, 'y': y, 'data': {'items': [], 'files': files, 'dragOperationsMask': 1}})
    elif 'shot' in st:
        path = os.path.join(out, os.path.basename(str(st['shot'])) + '.png')
        pg.shot(path)
        return path
    elif 'sleep' in st:
        time.sleep(min(30.0, float(st['sleep'])))
        return None
    elif 'close' in st:
        pg.js("window.__turboSend('__close',{})")
        return None
    time.sleep(0.12)
    return None


def _book_lines(wb, rows=40):
    """窓から出来た別のブックの中身（シートごとに、値の行と結合の数）"""
    out = []
    for s in wb.Worksheets:
        v = s.UsedRange.Value
        v = v if isinstance(v, tuple) else ((v,),)
        out.append(f'  [{s.Name}] {s.UsedRange.Address.replace("$", "")}')
        out += ['    ' + ' | '.join('' if c is None else str(c) for c in r) for r in v[:rows]]
        if len(v) > rows:
            out.append(f'    …ほか {len(v) - rows} 行')
    return out


def _excel_side(sc, box):
    """別の糸で: 自分の Excel を起こす → ブックを読み取り専用で開く → 窓を出す（閉じるまで戻らない）→ 出来た本を読む → 終わる"""
    import pythoncom
    import win32com.client as wc
    import win32process
    pythoncom.CoInitialize()
    xl = None
    try:
        xl = wc.DispatchEx('Excel.Application')
        box['pid'] = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
        xl.DisplayAlerts = False
        xl.Visible = True
        wb = xl.Workbooks.Open(sc['book'], 0, True)
        ref = vt._book_ref(wb)
        box['opened'] = True
        xl.Run(sc['macro'] if '!' in sc['macro'] else ref + sc['macro'])
        try:
            xl.Run(f'{ref}{vt.TURBO_RUNTIME_NAME}.完全に片付ける')
        except Exception:
            pass
        n = 0
        for b in list(xl.Workbooks):
            if b.Name == wb.Name:
                continue
            n += 1
            path = os.path.join(sc['out'], f'本{n}.xlsx')
            box['books'].append(f'{b.Name} → {path}')
            box['books'] += _book_lines(b)
            b.SaveCopyAs(path)
            b.Close(False)
        wb.Close(False)
        wb = None
    except Exception as ex:
        box['error'] = str(ex)[:400]
    finally:
        try:
            if xl is not None:
                xl.Quit()
        except Exception:
            pass
        xl = None
        pythoncom.CoUninitialize()
        box['done'] = True


def _pid_alive(pid):
    h = ctypes.windll.kernel32.OpenProcess(0x1000, False, pid)
    if not h:
        return False
    code = ctypes.c_ulong()
    ctypes.windll.kernel32.GetExitCodeProcess(h, ctypes.byref(code))
    ctypes.windll.kernel32.CloseHandle(h)
    return code.value == 259


def _connect(port, box, sec=40):
    import urllib.request
    t0 = time.time()
    while time.time() - t0 < sec and not box.get('done'):
        try:
            ts = json.loads(urllib.request.urlopen(f'http://127.0.0.1:{port}/json/list', timeout=1.5).read().decode())
            url = vt._pick_turbo_page(ts)
            if url:
                return vt._MiniWs(url, timeout=45.0)
        except Exception:
            pass
        time.sleep(0.1)
    raise TimeoutError(box.get('error') or f'{sec} 秒待っても窓が出ません')


def try_book(sc):
    """台本を通す。{'ok', 'lines', 'errors', ...} を返す。設定・受け渡しのファイル・Excel は必ず片付ける"""
    os.makedirs(sc['out'], exist_ok=True)
    for name, src in sc['files'].items():
        shutil.copyfile(src, os.path.join(sc['out'], name))
    tt = os.path.join(os.environ['TEMP'], 'turbo_test')
    os.makedirs(tt, exist_ok=True)
    port, prof = _free_port(), tempfile.mkdtemp(prefix='tb_wv2_test_')
    marks = [Path(tt, 'Port.txt'), Path(tt, 'Profile.txt')]
    if any(m.exists() and time.time() - m.stat().st_mtime < 60 for m in marks):
        shutil.rmtree(prof, ignore_errors=True)
        return {'ok': False, 'lines': ['✗ 別の窓の試しが動いています（1 つずつ撃つ）'], 'errors': []}
    before = _read_settings(sc['settings'])
    box, lines, errors, ok = {'books': []}, [], [], True
    t0 = time.time()
    ws = None
    marks[0].write_text(str(port), encoding='ascii')
    marks[1].write_text(prof, encoding='utf-8')
    th = threading.Thread(target=_excel_side, args=(sc, box), daemon=True)
    th.start()
    try:
        ws = _connect(port, box)
        for m in marks:
            m.unlink(missing_ok=True)
        pg = _Page(ws)
        pg.until("document.readyState==='complete'&&!!window.__turboSend", 15)
        pg.js("window.__tryErr=[];addEventListener('error',e=>__tryErr.push(String(e.message).slice(0,300)));"
              "addEventListener('unhandledrejection',e=>__tryErr.push(String(e.reason).slice(0,300)));"
              "(o=>{console.error=(...a)=>{__tryErr.push(a.map(String).join(' ').slice(0,300));o(...a)}})(console.error);0")
        if sc['ready']:
            pg.until(f"document.querySelector({json.dumps(sc['ready'])})", 15)
        if sc['defs']:
            pg.js(sc['defs'] + '\n;0')
        lines.append(f'窓が出た（{time.time() - t0:.1f} 秒）')
        for n, st in enumerate(sc['steps'], 1):
            if time.time() - t0 > sc['limit']:
                raise TimeoutError(f"{sc['limit']:.0f} 秒を超えたので止めました（\"limit\" で延ばせる）")
            kind = next(k for k in STEP_KINDS if k in st)
            label = st.get('as') or f'{kind} {json.dumps(st[kind], ensure_ascii=False)}'[:90]
            t = time.time()
            try:
                got = run_step(pg, st, sc['out'])
            except Exception as ex:
                ok = False
                lines.append(f'✗ {n}. {label}: {ex}')
                if not isinstance(ex, AssertionError):        # 食い違いは続ける。撃てない・来ないは、そこで写真を撮って止める
                    try:
                        pg.shot(os.path.join(sc['out'], '止まった所.png'))
                        lines.append(f"  止まった所の写真: {os.path.join(sc['out'], '止まった所.png')}")
                    except Exception:
                        pass
                    break
                continue
            if got is not None or 'as' in st:
                txt = got if isinstance(got, str) else json.dumps(got, ensure_ascii=False)
                lines.append(f'  {n}. {label}' + (f' → {txt[:600]}' if got is not None else '') + f'（{time.time() - t:.1f} 秒）')
        errors = pg.js('window.__tryErr') or []
        if not any('close' in st for st in sc['steps'][-1:]) and not box.get('done'):
            pg.js("window.__turboSend('__close',{})")
    except Exception as ex:
        ok = False
        lines.append(f'✗ {ex}')
        try:
            _Page(ws).js("window.__turboSend('__close',{})") if ws else None
        except Exception:
            pass
    finally:
        for m in marks:
            m.unlink(missing_ok=True)
        if ws:
            ws.close()
        th.join(timeout=25 if ok else 6)
        pid = box.get('pid')
        t = time.time()
        while pid and _pid_alive(pid) and time.time() - t < (10 if ok else 2):
            time.sleep(0.2)
        if pid and _pid_alive(pid):                   # この試しのために自分で起こした Excel だけを止める
            subprocess.run(['taskkill', '/PID', str(pid), '/T', '/F'], capture_output=True)
            lines.append('✗ 窓が閉じ切らなかったので、試しの Excel を止めました（「保存しますか」などの問いが残っていないか）')
            ok = False
        if _restore_settings(sc['settings'], before):
            lines.append(f"  使う人の設定（{sc['settings']}）は、試す前に戻しました")
        shutil.rmtree(prof, ignore_errors=True)
    if box.get('error'):
        ok = False
        lines.append(f"✗ Excel: {box['error']}")
    return {'ok': ok and not errors, 'lines': lines, 'errors': errors, 'books': box['books'], 'sec': round(time.time() - t0, 1)}


def cmd_turbo_try(args):
    """閉じているターボのブックを別の Excel で開き、台本（JSON）のとおりに窓を動かして確かめる（使う人の Excel には触らない）"""
    pos = list(args.posargs or [])
    if not pos:
        print(__doc__)
        return False
    try:
        sc = load_script(pos[0])
    except (ValueError, OSError) as ex:
        print(f'✗ 台本: {ex}')
        return False
    rep = try_book(sc)
    print(f"===== turbo-try: {os.path.basename(sc['book'])}（{rep.get('sec', 0)} 秒）=====")
    print('\n'.join(rep['lines']))
    if rep.get('books'):
        print('窓から出来たブック:')
        print('\n'.join(rep['books']))
    print('画面の誤り: ' + ('なし' if not rep['errors'] else ' / '.join(rep['errors'])))
    made = sorted(os.path.basename(f) for f in glob.glob(os.path.join(sc['out'], '*')))
    print(f"置き場 {sc['out']}: {'・'.join(made)}")
    print('✓ turbo-try PASS' if rep['ok'] else '✗ turbo-try FAIL')
    return rep['ok']
