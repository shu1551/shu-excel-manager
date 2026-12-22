"""vbam_turbo.py - VBA ターボ・エンジン（WebView2 専用・汎用 UserForm 変換器＆実機検証ツール）（2026-12-20）

既存の Edge (--app) 版（vbam_htmlform.py）とは完全に独立。
WebView2（TurboWV2 ランタイム: postMessage + ExecuteScript メモリ直結）を前提に、
元の UserForm の見た目と挙動を忠実に再現する汎用ツール。

設計原則:
  1. すべてのボタン・イベントは「開いたまま VBA を呼ぶ」のが標準（submit / ask の事前決め打ち不要）
  2. 窓が閉じるのは、VBA コードが Unload Me / Me.Hide を実行した瞬間（または × / Esc）だけ
  3. クリップボード・一時ファイル・150ms ポーリング・遅延リサイズ・待ち表示（「Excel に頼んでいます…」）は一切無し
  4. 100% 等倍サイズ（InsideWidth / InsideHeight × 4/3 px + TurboWV2 側の DPI・TextScaleFactor 完全補正）＋ 同期 READY
  5. ListBox / ComboBox は単列・複数列・入力可コンボ対応、ListIndex 代入時の _Click 自動発火（初期化・再入ガード付き）
  6. 動的コントロール吸収・コントロール変数エイリアス・MSForms 定数展開・他ブック依存モジュール自動解決・全体コンパイル検証内蔵

コマンド（vba_manager.py から呼ばれる）:
  turbo-module                          TurboWV2 ランタイムをブックに入れる・更新する（更新前に完全解放）
  turbo-from-userform <フォーム名>      UserForm を VBA ターボ（HTML + TB_<名前> モジュール）へ変換する
  turbo-shot <フォーム名|マクロ名>      本物の WebView2 ネイティブ窓を描画・撮影し、はみ出し・DPI整合を実測検査する
  turbo-test <マクロ名>                 本物の WebView2 窓で実機テスト（CDP 操作・2回目再利用速度・クリップボード保護検証）
  turbo-check <フォーム名>              変換 → 全体コンパイル → 実窓撮影・はみ出し検査 → 実機動作・再利用速度検証を一括実行
"""
import base64
import ctypes
import ctypes.wintypes as wt
import html as _html
import json
import os
import re
import shutil
import socket
import struct
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
from datetime import date
from pathlib import Path
from types import SimpleNamespace

from vbam_core import BACKUP_DIR, SCRIPT_DIR, check_vba_identifier, get_workbook
from vbam_turbo_wv2 import TURBO_RUNTIME_NAME, TURBO_RUNTIME_VERSION, turbo_runtime_source, turbo_runtime_version

PT_TO_PX = 4.0 / 3.0
TURBO_SHOT_FILE = os.path.join(SCRIPT_DIR, '_last_turbo.png')

_SYS_COLORS = {
    0x00: '#c8c8c8', 0x01: '#000000', 0x02: '#99b4d1', 0x03: '#bfcddb',
    0x04: '#f0f0f0', 0x05: '#ffffff', 0x06: '#646464', 0x07: '#000000',
    0x08: '#000000', 0x09: '#000000', 0x0A: '#b4b4b4', 0x0B: '#f4f7fc',
    0x0C: '#ababab', 0x0D: '#0078d4', 0x0E: '#ffffff', 0x0F: '#f0f0f0',
    0x10: '#a0a0a0', 0x11: '#6d6d6d', 0x12: '#000000', 0x13: '#000000',
    0x14: '#ffffff', 0x15: '#696969', 0x16: '#e3e3e3', 0x17: '#000000',
    0x18: '#ffffe1',
}

_CTL_TYPES = (
    'CommandButton', 'Label', 'TextBox', 'ListBox', 'ComboBox',
    'CheckBox', 'OptionButton', 'ToggleButton', 'MultiPage',
    'TabStrip', 'Frame', 'SpinButton',
)

_VB_KEYS = {
    'vbkeyreturn': 13, 'vbkeyenter': 13, 'vbkeyescape': 27, 'vbkeytab': 9,
    'vbkeyback': 8, 'vbkeyspace': 32, 'vbkeydelete': 46, 'vbkeyinsert': 45,
    'vbkeyhome': 36, 'vbkeyend': 35, 'vbkeypageup': 33, 'vbkeypagedown': 34,
    'vbkeyleft': 37, 'vbkeyup': 38, 'vbkeyright': 39, 'vbkeydown': 40,
    'vbkeyf1': 112, 'vbkeyf2': 113, 'vbkeyf3': 114, 'vbkeyf4': 115,
    'vbkeyf5': 116, 'vbkeyf6': 117, 'vbkeyf7': 118, 'vbkeyf8': 119,
    'vbkeyf9': 120, 'vbkeyf10': 121, 'vbkeyf11': 122, 'vbkeyf12': 123,
}

# MSForms 参照なしでもコンパイルが通るよう厳密一致で整数展開する定数辞書
_MSFORMS_CONSTS = {
    'fmimemodenocontrol': '0', 'fmimemodeon': '1', 'fmimemodeoff': '2',
    'fmimemodedisable': '3', 'fmimemodehiragana': '4', 'fmimemodekatakana': '5',
    'fmimemodekatakanahalf': '6', 'fmimemodealphafull': '7', 'fmimemodealpha': '8',
    'fmstyledropdowncombo': '0', 'fmstyledropdownlist': '2',
    'fmtabstyletabs': '0', 'fmtabstylebuttons': '1', 'fmtabstylenone': '2',
    'fmtextalignleft': '1', 'fmtextaligncenter': '2', 'fmtextalignright': '3',
    'fmbackstyletransparent': '0', 'fmbackstyleopaque': '1',
    'fmborderstylenone': '0', 'fmborderstylesingle': '1',
    'fmspecialeffectflat': '0', 'fmspecialeffectraised': '1',
    'fmspecialeffectsunken': '2', 'fmspecialeffectetched': '3', 'fmspecialeffectbump': '6',
    'fmmultiselectsingle': '0', 'fmmultiselectmulti': '1', 'fmmultiselectextended': '2',
    'fmliststyleplain': '0', 'fmliststyleoption': '1',
    'fmscrollbarsnone': '0', 'fmscrollbarshorizontal': '1',
    'fmscrollbarsvertical': '2', 'fmscrollbarsboth': '3',
    'fmenterfieldbehaviorselectall': '0', 'fmenterfieldbehaviorrecallselection': '1',
    'fmdropbuttonstyleplain': '0', 'fmdropbuttonstylearrow': '1',
    'fmdropbuttonstyleellipsis': '2', 'fmdropbuttonstylereduce': '3',
    'vbformcontrolmenu': '0', 'vbformcode': '1', 'vbformwindows': '2', 'vbformmdiform': '3',
    'vbmodeless': '0', 'vbmodal': '1',
}
_MSFORMS_CONST_RX = re.compile(
    r'(?<![\w.])(?:' + '|'.join(sorted(_MSFORMS_CONSTS.keys(), key=len, reverse=True)) + r')(?!\w)',
    re.I
)

_IDENT_BAD = re.compile(r'[^0-9A-Za-z_ぁ-ゖァ-ヺー一-鿿々]')
_TURBO_GEN_MARK = "' VBA ターボ・エンジン（WebView2 専用）が UserForm「"
_TURBO_COPY_MARK = "' turbo-from-userform がフォームの依存モジュールとして "


# ============================================================
#  色・識別子・複数行安全な VBA 文字列ユーティリティ
# ============================================================

def ole_to_hex(val):
    """OLE カラー (Long) → ('#rrggbb', is_system)"""
    try:
        v = int(val)
    except Exception:
        return None, True
    if v < 0:
        v = v & 0xFFFFFFFF
    if v & 0x80000000:
        idx = v & 0xFF
        try:
            c = ctypes.windll.user32.GetSysColor(idx)
            if c is not None:
                return f'#{c & 0xFF:02x}{(c >> 8) & 0xFF:02x}{(c >> 16) & 0xFF:02x}', True
        except Exception:
            pass
        return _SYS_COLORS.get(idx, '#f0f0f0'), True
    r = v & 0xFF
    g = (v >> 8) & 0xFF
    b = (v >> 16) & 0xFF
    return f'#{r:02x}{g:02x}{b:02x}', False


def _esc(text, quote=True):
    return _html.escape(str(text or ''), quote=quote)


def _px(pt):
    try:
        return round(float(pt or 0) * PT_TO_PX)
    except Exception:
        return 0


def _vb_quote_flat(s):
    return '"' + str(s).replace('"', '""') + '"'


def _vb_str(text):
    """1行以内の安全な VBA 文字列式（改行を含む場合は vbCrLf で連結）"""
    raw = str(text or '').replace('\r\n', '\n').replace('\r', '\n')
    parts = raw.split('\n')
    return ' & vbCrLf & '.join(_vb_quote_flat(p) for p in parts)


def _vb_assign_lines(lhs, text, indent='    '):
    """改行や長文（祝日一覧など数百行）でも VBA の行長・行継続上限に絶対当たらない代入行リストを生成"""
    raw = str(text or '').replace('\r\n', '\n').replace('\r', '\n')
    lines_in = raw.split('\n')
    atoms = []
    for li, seg in enumerate(lines_in):
        if li > 0:
            atoms.append('vbCrLf')
        if seg == '':
            if len(lines_in) == 1:
                atoms.append('""')
        else:
            for pos in range(0, len(seg), 140):
                atoms.append(_vb_quote_flat(seg[pos:pos + 140]))
    if not atoms:
        return [f'{indent}{lhs} = ""']
    stmts = []
    cur = []
    base_bytes = len(f'{indent}{lhs} = {lhs} & '.encode('cp932', errors='replace'))
    cur_bytes = base_bytes
    for a in atoms:
        a_bytes = len(a.encode('cp932', errors='replace'))
        if cur and (cur_bytes + a_bytes + 3 > 820 or len(cur) >= 10):
            expr = ' & '.join(cur)
            if not stmts:
                stmts.append(f'{indent}{lhs} = {expr}')
            else:
                stmts.append(f'{indent}{lhs} = {lhs} & {expr}')
            cur = [a]
            cur_bytes = base_bytes + a_bytes
        else:
            cur.append(a)
            cur_bytes += a_bytes + 3
    if cur:
        expr = ' & '.join(cur)
        if not stmts:
            stmts.append(f'{indent}{lhs} = {expr}')
        else:
            stmts.append(f'{indent}{lhs} = {lhs} & {expr}')
    return stmts


def turbo_ident(text, fallback='フォーム'):
    s = _IDENT_BAD.sub('_', str(text or '')).strip('_')
    if not s or s[0].isdigit():
        s = fallback + '_' + s if s else fallback
    return s


def _html_filename(base):
    s = re.sub(r'[\\/:*?"<>|\s]+', '_', str(base or '')).strip('_') or 'フォーム'
    return s + '.html'


def _parse_col_widths_px(raw):
    """MSForms ColumnWidths ('120 pt;56 pt' / '80;0') → px 数値のカンマ区切り文字列"""
    if not raw:
        return ''
    vals = []
    for part in re.split(r'[;,]', str(raw)):
        s = part.strip().lower()
        if not s:
            vals.append('')
            continue
        m = re.match(r'^(-?\d+(?:\.\d+)?)\s*(pt|px|cm|mm|in)?$', s)
        if not m:
            vals.append('')
            continue
        num = float(m.group(1))
        unit = m.group(2) or 'pt'
        if unit == 'px':
            px = round(num)
        elif unit == 'cm':
            px = round(num * 96.0 / 2.54)
        elif unit == 'mm':
            px = round(num * 96.0 / 25.4)
        elif unit == 'in':
            px = round(num * 96.0)
        else:
            px = _px(num)
        vals.append(str(max(0, px)))
    return ','.join(vals) if any(vals) else ''


# ============================================================
#  UserForm 情報・コントロールの完全読み取り
# ============================================================

def enrich_form_and_controls(comp, info, controls):
    """form_inspect の結果に、フォーム背景色（システム色含む）・外寸・各コントロール詳細属性を完全補完する"""
    info = dict(info or {})
    controls = [dict(c) for c in (controls or [])]

    for prop_name, key in (('Caption', 'caption'), ('Width', 'width'), ('Height', 'height'), ('ShowModal', 'show_modal')):
        if info.get(key) is None:
            try:
                info[key] = comp.Properties(prop_name).Value
            except Exception:
                pass

    try:
        des = comp.Designer
    except Exception:
        des = None

    if des is not None:
        try:
            # 0x80000003 (#bfcddb 青灰) 等のシステム背景色も捨てずにそのまま反映する
            h, _is_sys = ole_to_hex(des.BackColor)
            if h:
                info['back_color'] = h
        except Exception:
            pass
        for attr, key in (('InsideWidth', 'inside_width'), ('InsideHeight', 'inside_height'),
                          ('Width', 'width'), ('Height', 'height')):
            if not info.get(key):
                try:
                    info[key] = float(getattr(des, attr))
                except Exception:
                    pass

    iw = float(info.get('inside_width') or info.get('width') or 300.0)
    ih = float(info.get('inside_height') or info.get('height') or 200.0)
    info['inside_width'] = iw
    info['inside_height'] = ih
    if not info.get('width'):
        info['width'] = iw + 11.0
    if not info.get('height'):
        info['height'] = ih + 28.5
    info.setdefault('show_modal', True)

    if des is None:
        return info, controls

    by_name = {}

    def _walk(container):
        try:
            items = list(container.Controls)
        except Exception:
            return
        for obj in items:
            try:
                nm = str(obj.Name)
                by_name[nm.lower()] = obj
            except Exception:
                continue
            try:
                for pg in obj.Pages:
                    _walk(pg)
            except Exception:
                pass
            try:
                _walk(obj)
            except Exception:
                pass

    _walk(des)

    for c in controls:
        obj = by_name.get(str(c.get('name', '')).lower())
        if obj is None:
            continue
        for attr, key in (
            ('Visible', 'visible'), ('Enabled', 'enabled'), ('Locked', 'locked'),
            ('Tag', 'tag'), ('TextAlign', 'text_align'), ('Style', 'style'),
            ('BackStyle', 'back_style'), ('BorderStyle', 'border_style'),
            ('SpecialEffect', 'special_effect'), ('ColumnCount', 'column_count'),
            ('ColumnWidths', 'column_widths'), ('RowSource', 'row_source'),
            ('GroupName', 'group_name'), ('Value', 'value'),
            ('Min', 'min'), ('Max', 'max'), ('SmallChange', 'small_change'),
            ('PasswordChar', 'password_char'), ('IMEMode', 'ime_mode'),
            ('MultiLine', 'multiline'), ('Accelerator', 'accel'),
        ):
            try:
                c[key] = getattr(obj, attr)
            except Exception:
                pass
        if c.get('type') == 'TabStrip' and not c.get('tabs'):
            try:
                c['tabs'] = [{'name': str(t.Name), 'caption': str(t.Caption)} for t in obj.Tabs]
            except Exception:
                pass
        try:
            bc, is_sys = ole_to_hex(obj.BackColor)
            if bc:
                c['back_color'] = bc
                c['back_sys'] = is_sys
        except Exception:
            pass
        try:
            fc, is_sys = ole_to_hex(obj.ForeColor)
            if fc and not is_sys:
                c['fore_color'] = fc
        except Exception:
            pass
        try:
            c['bold'] = bool(obj.Font.Bold)
            c['italic'] = bool(obj.Font.Italic)
            c['font_name'] = str(obj.Font.Name or '')
            if not c.get('font_size') and obj.Font.Size:
                c['font_size'] = float(obj.Font.Size)
        except Exception:
            pass
    return info, controls


# ============================================================
#  VBA ソース解析・動的コントロール吸収・引数特殊化
# ============================================================

_PROC_HEAD = re.compile(
    r'^\s*(?:(Private|Public|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)\s*\((.*)\)(.*)$',
    re.I
)
_PROC_END = re.compile(r'^\s*End\s+(?:Sub|Function|Property)\b', re.I)


def _mask_strings(line):
    """文字列リテラルを __TBSTR0__、コメントを __TBCMT0__ へ退避する"""
    strs = []
    out = []
    i, n = 0, len(line)
    while i < n:
        ch = line[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if line[j] == '"':
                    if j + 1 < n and line[j + 1] == '"':
                        j += 2
                    else:
                        j += 1
                        break
                else:
                    j += 1
            idx = len(strs)
            strs.append(line[i:j])
            out.append(f'__TBSTR{idx}__')
            i = j
        elif ch == "'":
            idx = len(strs)
            strs.append(line[i:])
            out.append(f'__TBCMT{idx}__')
            break
        else:
            out.append(ch)
            i += 1
    return ''.join(out), strs


def _unmask_strings(text, strs):
    def _rep(m):
        return strs[int(m.group(1))]
    text = re.sub(r'__TBCMT(\d+)__', _rep, text)
    text = re.sub(r'__TBSTR(\d+)__', _rep, text)
    return text


def _split_code_comment(masked):
    m = re.search(r'__TBCMT\d+__', masked)
    if m:
        return masked[:m.start()], masked[m.start():]
    return masked, ''


def _join_logical_lines(lines):
    """行継続 '_' を結合した論理行リストを返す"""
    out = []
    buf = ''
    for raw in lines:
        ln = raw.rstrip('\r\n')
        if buf:
            ln = buf + ' ' + ln.lstrip()
            buf = ''
        m_masked, _ = _mask_strings(ln)
        code_part, _ = _split_code_comment(m_masked)
        if re.search(r'(?:^|\s)_\s*$', code_part):
            buf = re.sub(r'\s*_\s*$', '', ln)
        else:
            out.append(ln)
    if buf:
        out.append(buf)
    return out


def _split_top_sep(code, sep):
    """括弧の外にある区切り文字 sep で分割（':=' は ':' として割らない）"""
    if sep == ':' and re.fullmatch(r'\s*[A-Za-z_ぁ-ゖァ-ヺー一-鿿々][0-9A-Za-z_ぁ-ゖァ-ヺー一-鿿々]*:\s*', code):
        return [code]
    parts, cur, depth = [], [], 0
    i, n = 0, len(code)
    while i < n:
        ch = code[i]
        if ch == '(':
            depth += 1
            cur.append(ch)
        elif ch == ')':
            depth = max(0, depth - 1)
            cur.append(ch)
        elif ch == sep and depth == 0 and not (sep == ':' and i + 1 < n and code[i + 1] == '='):
            parts.append(''.join(cur))
            cur = []
        else:
            cur.append(ch)
        i += 1
    parts.append(''.join(cur))
    return parts


def _split_top_colons(code):
    return _split_top_sep(code, ':')


def _paren_end(code, open_idx):
    depth = 0
    for k in range(open_idx, len(code)):
        if code[k] == '(':
            depth += 1
        elif code[k] == ')':
            depth -= 1
            if depth == 0:
                return k
    return -1


def _extract_option_compare(code):
    """ソース先頭の Option Compare Text / Binary を抽出する（無ければ空文字）"""
    for ln in (code or '').splitlines():
        m = re.match(r'^\s*Option\s+Compare\s+(Text|Binary)\b', ln, re.I)
        if m:
            return f'Option Compare {m.group(1).capitalize()}'
    return ''


def _replace_paren_call(expr, head_rx, handler, tail_rx=None):
    """ネスト括弧対応で head_rx(...)[tail_rx] を安全に置換する"""
    rx = re.compile(head_rx, re.I)
    trx = re.compile(tail_rx, re.I) if tail_rx else None
    out = []
    pos = 0
    while pos < len(expr):
        m = rx.search(expr, pos)
        if not m:
            out.append(expr[pos:])
            break
        open_idx = m.end() - 1
        close_idx = _paren_end(expr, open_idx)
        if close_idx < 0:
            out.append(expr[pos:m.end()])
            pos = m.end()
            continue
        end_idx = close_idx + 1
        tm = None
        if trx is not None:
            tm = trx.match(expr, end_idx)
            if not tm:
                out.append(expr[pos:m.end()])
                pos = m.end()
                continue
            end_idx = tm.end()
        rep = handler(m, expr[open_idx + 1:close_idx], tm)
        if rep is None:
            out.append(expr[pos:m.end()])
            pos = m.end()
            continue
        out.append(expr[pos:m.start()])
        out.append(rep)
        pos = end_idx
    return ''.join(out)


def parse_form_code(code):
    """UserForm のコード → (decls: [str], procs: {name: {'vis','kind','params','ret','body'}}, has_option_explicit: bool)"""
    logical = _join_logical_lines((code or '').splitlines())
    decls = []
    procs = {}
    has_oe = False
    cur_name = None
    for ln in logical:
        if cur_name is None:
            m = _PROC_HEAD.match(ln)
            if m:
                vis, kind, name, params, ret = m.groups()
                cur_name = name
                procs[name] = {
                    'vis': vis or 'Private',
                    'kind': kind,
                    'params': params.strip(),
                    'ret': ret.strip(),
                    'body': [],
                }
            else:
                s = ln.strip()
                if re.match(r'(?i)^Option\s+Explicit\b', s):
                    has_oe = True
                elif s and not s.lower().startswith('option ') and not s.lower().startswith('attribute '):
                    decls.append(ln)
        else:
            if _PROC_END.match(ln):
                cur_name = None
            else:
                procs[cur_name]['body'].append(ln)
    return decls, procs, has_oe


def _absorb_dynamic_controls(procs, controls):
    """実行時に Controls.Add で作る定数ラベル・ボタンや MultiLine = True、偽のタブ（タブ作成）を吸収する"""
    controls = [dict(c) for c in controls]
    have = {c['name'].lower(): c for c in controls if c.get('name')}
    mp_names = {c['name'].lower() for c in controls if c.get('type') in ('MultiPage', 'TabStrip')}

    # 1. Excelコンボフォーム等の「実行中にラベルを並べて MultiPage.Value を切り替えるだけの偽タブ」を HTML の本物タブに任せる
    add_dyn_rx = re.compile(r'Controls\s*\.\s*Add\s*\(\s*"Forms\.Label\.1"\s*,\s*(?!"[^"]*"\s*\))', re.I)
    makers = [n for n, p in procs.items() if p['kind'].lower() == 'function' and any(add_dyn_rx.search(ln) for ln in p['body'])]
    if makers and mp_names:
        for mk in makers:
            call_rx = re.compile(r'Set\s+(\w+)\s*=\s*' + re.escape(mk) + r'\s*\([^()]*\)', re.I)
            sites = []
            for pn, p in procs.items():
                for i, ln in enumerate(p['body']):
                    cd, _ = _split_code_comment(_mask_strings(ln)[0])
                    for mm in call_rx.finditer(cd):
                        sites.append((pn, i, mm.group(1)))
            vars_ = [v for _, _, v in sites]
            handlers = {v: next((n for n in procs if n.lower() == v.lower() + '_click'), None) for v in vars_}
            if not vars_ or not all(handlers.values()):
                continue
            ok = True
            for h in handlers.values():
                for ln in procs[h]['body']:
                    cd = _split_code_comment(_mask_strings(ln)[0])[0].strip()
                    if not cd:
                        continue
                    m_mp = re.fullmatch(r'(?:Me\s*\.\s*)?(\w+)\s*\.\s*Value\s*=\s*\d+', cd, re.I)
                    if not (m_mp and m_mp.group(1).lower() in mp_names):
                        ok = False
                        break
            if not ok:
                continue
            drop_set = {mk} | set(handlers.values())
            procs = {n: dict(p) for n, p in procs.items() if n not in drop_set}
            for pn, p in procs.items():
                new_b = []
                for ln in p['body']:
                    masked, strs = _mask_strings(ln)
                    cd, cmt = _split_code_comment(masked)
                    replaced = call_rx.sub('', cd)
                    if replaced == cd:
                        new_b.append(ln)
                    else:
                        rem = [x.strip() for x in _split_top_colons(replaced) if x.strip()]
                        if not rem:
                            pad = ln[:len(ln) - len(ln.lstrip())]
                            new_b.append(f"{pad}' [Turbo] 偽タブ生成（{mk}）は HTML MultiPage 本来のタブ帯で表示")
                        else:
                            pad = ln[:len(ln) - len(ln.lstrip())]
                            new_b.append(_unmask_strings(pad + ': '.join(rem) + cmt, strs))
                p['body'] = new_b

    # 2. With Me.Controls.Add("Forms.Label.1", "名前") ... End With の定数コントロールを HTML へ吸収
    add_head_rx = re.compile(r'^\s*With\s+(?:Me\s*\.\s*)?Controls\s*\.\s*Add\s*\(\s*"Forms\.(Label|CommandButton)\.1"\s*,\s*"(\w+)"\s*\)\s*$', re.I)
    for pn, p in procs.items():
        body = p['body']
        new_b = []
        i = 0
        while i < len(body):
            masked, strs = _mask_strings(body[i])
            cd, _ = _split_code_comment(masked)
            unm = _unmask_strings(cd, strs).strip()
            m = add_head_rx.match(unm)
            if m and m.group(2).lower() not in have:
                end_j = next((j for j in range(i + 1, len(body))
                              if re.fullmatch(r'\s*End\s+With\s*', _split_code_comment(_mask_strings(body[j])[0])[0], re.I)), None)
                if end_j is not None:
                    kind = 'Label' if m.group(1).lower() == 'label' else 'CommandButton'
                    cname = m.group(2)
                    cdict = {'name': cname, 'type': kind, 'left': 0.0, 'top': 0.0, 'width': 60.0, 'height': 16.0, 'caption': ''}
                    ok = True
                    for sub_ln in body[i + 1:end_j]:
                        sm, sstrs = _mask_strings(sub_ln)
                        scd, _ = _split_code_comment(sm)
                        for st in _split_top_colons(scd):
                            st_u = _unmask_strings(st, sstrs).strip()
                            if not st_u:
                                continue
                            pm = re.match(r'^\.\s*([\w.]+)\s*=\s*(.+)$', st_u)
                            if not pm:
                                ok = False
                                break
                            pk, pv = pm.group(1).lower(), pm.group(2).strip()
                            if pk in ('left', 'top', 'width', 'height') and re.fullmatch(r'-?\d+(?:\.\d+)?', pv):
                                cdict[pk] = float(pv)
                            elif pk == 'caption' and re.fullmatch(r'"[^"]*"', pv):
                                cdict['caption'] = pv[1:-1].replace('""', '"')
                            elif pk == 'font.size' and re.fullmatch(r'-?\d+(?:\.\d+)?', pv):
                                cdict['font_size'] = float(pv)
                            elif pk == 'font.bold' and pv.lower() in ('true', 'false'):
                                cdict['bold'] = (pv.lower() == 'true')
                            elif pk == 'textalign' and pv in ('1', '2', '3', 'fmTextAlignLeft', 'fmTextAlignCenter', 'fmTextAlignRight'):
                                cdict['text_align'] = {'1': 1, '2': 2, '3': 3, 'fmtextalignleft': 1, 'fmtextaligncenter': 2, 'fmtextalignright': 3}[pv.lower()]
                            elif pk == 'backstyle' and pv in ('0', '1', 'fmBackStyleTransparent', 'fmBackStyleOpaque'):
                                cdict['back_style'] = 0 if pv.lower() in ('0', 'fmbackstyletransparent') else 1
                            elif pk in ('forecolor', 'backcolor'):
                                mrgb = re.fullmatch(r'RGB\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)', pv, re.I)
                                if mrgb:
                                    r_, g_, b_ = (max(0, min(255, int(x))) for x in mrgb.groups())
                                    cdict['fore_color' if pk == 'forecolor' else 'back_color'] = f'#{r_:02x}{g_:02x}{b_:02x}'
                                    if pk == 'backcolor':
                                        cdict['back_sys'] = False
                                else:
                                    ok = False
                            else:
                                ok = False
                    if ok:
                        controls.append(cdict)
                        have[cname.lower()] = cdict
                        pad = body[i][:len(body[i]) - len(body[i].lstrip())]
                        new_b.append(f"{pad}' [Turbo] 動的生成コントロール {cname} を HTML に配置済み")
                        i = end_j + 1
                        continue
            new_b.append(body[i])
            i += 1
        p['body'] = new_b

    # 3. コード内の ctl.MultiLine = True を吸収して最初から <textarea> にする（また偽タブ削除済みの mpMain.Style = 2 を無視）
    ml_rx = re.compile(r'^(?:Me\s*\.\s*)?(\w+)\s*\.\s*MultiLine\s*=\s*True$', re.I)
    mp_style_rx = re.compile(r'^(?:Me\s*\.\s*)?(\w+)\s*\.\s*Style\s*=\s*(?:2|fmTabStyleNone)$', re.I)
    for pn, p in procs.items():
        new_b = []
        for ln in p['body']:
            masked, strs = _mask_strings(ln)
            cd, cmt = _split_code_comment(masked)
            parts = _split_top_colons(cd)
            kept_parts = []
            changed = False
            for pt in parts:
                s = pt.strip()
                m_ml = ml_rx.match(s)
                if m_ml and m_ml.group(1).lower() in have and have[m_ml.group(1).lower()].get('type') == 'TextBox':
                    have[m_ml.group(1).lower()]['multiline'] = True
                    changed = True
                    continue
                m_ms = mp_style_rx.match(s)
                if m_ms and m_ms.group(1).lower() in mp_names:
                    changed = True
                    continue
                kept_parts.append(pt)
            if not changed:
                new_b.append(ln)
            elif any(x.strip() for x in kept_parts):
                pad = ln[:len(ln) - len(ln.lstrip())]
                new_b.append(_unmask_strings(pad + ': '.join(x.strip() for x in kept_parts if x.strip()) + cmt, strs))
            else:
                pad = ln[:len(ln) - len(ln.lstrip())]
                new_b.append(f"{pad}' [Turbo] HTML 初期定義へ吸収済み: {_unmask_strings(cd.strip(), strs)}")
        p['body'] = new_b

    return procs, controls


def _specialize_control_param_procs(procs, canon):
    """MSForms コントロールを引数に取る補助手続き（例: Private Sub 選択を戻す(ByVal lb As MSForms.ListBox, ...)
    および ByVal lb As Object で実コントロールのみ渡される補助手続き）を呼び出し元の実コントロールごとに特殊化展開する"""
    ctl_type_rx = re.compile(r'\bAs\s+(?:MSForms\s*\.\s*)?(?:ListBox|ComboBox|TextBox|Label|CommandButton|CheckBox|OptionButton|ToggleButton|MultiPage|TabStrip|Frame|SpinButton|Control)\b', re.I)
    obj_type_rx = re.compile(r'\bAs\s+(?:Object|Variant)\b', re.I)
    ctl_use_tpl = r'(?<![\w.]){nm}\s*\.\s*(?:ListCount|ListIndex|List\s*\(|AddItem|RemoveItem|Clear|Selected\s*\(|SetFocus|SelStart|SelLength|Caption|Text|Value|Enabled|Visible|BackColor|ForeColor)\b'
    for pn, p in list(procs.items()):
        raw_params = _split_top_sep(p['params'], ',')
        if not raw_params or not any(x.strip() for x in raw_params):
            continue
        body_code = '\n'.join(_split_code_comment(_mask_strings(ln)[0])[0] for ln in p['body'])
        ctl_indices = []
        param_names = []
        for i, prm in enumerate(raw_params):
            if ctl_type_rx.search(prm):
                m_nm = re.search(r'(\w+)\s+As\b', prm, re.I)
                if m_nm:
                    ctl_indices.append(i)
                    param_names.append(m_nm.group(1))
            elif obj_type_rx.search(prm):
                m_nm = re.search(r'(\w+)\s+As\b', prm, re.I)
                if m_nm and re.search(ctl_use_tpl.format(nm=re.escape(m_nm.group(1))), body_code, re.I):
                    ctl_indices.append(i)
                    param_names.append(m_nm.group(1))
        if not ctl_indices:
            continue
        ok = True

        call_rx = re.compile(r'(?<![\w.])' + re.escape(pn) + r'(?!\w)', re.I)
        sites = []
        for qn, q in procs.items():
            for li, ln in enumerate(q['body']):
                masked, _ = _mask_strings(ln)
                cd, _ = _split_code_comment(masked)
                for mm in call_rx.finditer(cd):
                    if qn.lower() == pn.lower():
                        ok = False
                        break
                    rest = cd[mm.end():]
                    if rest.lstrip().startswith('('):
                        j = mm.end() + rest.index('(')
                        e = _paren_end(cd, j)
                        args = _split_top_sep(cd[j + 1:e], ',') if e > 0 else None
                        span = (mm.start(), e + 1) if e > 0 else None
                        paren = True
                    else:
                        seg = _split_top_colons(rest)[0]
                        args = _split_top_sep(seg, ',') if seg.strip() else []
                        span = (mm.start(), mm.end() + len(seg))
                        paren = False
                    if args is None or len(args) != len(raw_params):
                        ok = False
                        break
                    picked = []
                    for ci in ctl_indices:
                        a_clean = re.sub(r'(?i)^Me\s*\.\s*', '', args[ci].strip())
                        c_real = canon.get(a_clean.lower())
                        if not c_real:
                            ok = False
                            break
                        picked.append(c_real)
                    if not ok:
                        break
                    rest_args = [args[idx].strip() for idx in range(len(args)) if idx not in ctl_indices]
                    sites.append((qn, li, span, picked, rest_args, paren))
        if not ok or not sites:
            continue

        # 呼び出し箇所を特殊化名へ置換
        for qn, li, span, picked, rest_args, paren in sorted(sites, key=lambda x: (x[0], x[1], -x[2][0])):
            ln = procs[qn]['body'][li]
            masked, strs = _mask_strings(ln)
            cd, cmt = _split_code_comment(masked)
            spec_name = f"{pn}_{'_'.join(picked)}"
            if paren:
                rep = f"{spec_name}({', '.join(rest_args)})"
            else:
                rep = f"{spec_name}" + (f" {', '.join(rest_args)}" if rest_args else '')
            new_cd = cd[:span[0]] + rep + cd[span[1]:]
            procs[qn]['body'][li] = _unmask_strings(new_cd + cmt, strs)

        # 特殊化した手続きを生成
        made = {}
        keep_params = ', '.join(raw_params[idx].strip() for idx in range(len(raw_params)) if idx not in ctl_indices)
        for _qn, _li, _span, picked, _ra, _pr in sites:
            key = '_'.join(picked)
            spec_name = f'{pn}_{key}'
            if spec_name in made:
                continue
            new_body = []
            for ln in p['body']:
                masked, strs = _mask_strings(ln)
                cd, cmt = _split_code_comment(masked)
                for pnm, cname in zip(param_names, picked):
                    cd = re.sub(r'(?<![\w.])' + re.escape(pnm) + r'(?!\w)', cname, cd, flags=re.I)
                new_body.append(_unmask_strings(cd + cmt, strs))
            made[spec_name] = {
                'vis': 'Private',
                'kind': p['kind'],
                'params': keep_params,
                'ret': p['ret'],
                'body': new_body,
            }
        del procs[pn]
        procs.update(made)
    return procs


def _detect_keys_in_body(body):
    """KeyDown / KeyPress 本文から対象キーコードを抽出（特定できなければ '*'）"""
    text = '\n'.join(body)
    codes = set()
    for m in re.finditer(r'\b(vbKey\w+)\b', text, re.I):
        k = _VB_KEYS.get(m.group(1).lower())
        if k is not None:
            codes.add(k)
    for m in re.finditer(r'\b(?:Case|KeyCode\s*=|KeyAscii\s*=)\s*(\d+)\b', text, re.I):
        num = int(m.group(1))
        if num > 0:
            codes.add(num)
    if not codes:
        return '*'
    return ','.join(str(x) for x in sorted(codes))


def _is_skippable_mousemove(body):
    cleaned = []
    for ln in body:
        m, _ = _mask_strings(ln)
        c, _ = _split_code_comment(m)
        s = c.strip()
        if not s or re.match(r'(?i)^on\s+error\b', s):
            continue
        cleaned.append(s)
    if not cleaned:
        return True
    return all(re.search(r'(ホイール|scroll|imemode)', s, re.I) for s in cleaned)


def _classify_listbox_arrow_keydown(body):
    """ListBox の KeyDown 本文を解析し、↑↓(38/40) キーの扱いを返す。
    - 'nav_only': ↑↓分岐内が上端/下端の KeyCode=0 抑制のみ（JS 側で選択移動 + Click 発火して return、不要な VBA 往復なし）
    - 'custom_with_move': ↑↓分岐内に独自処理（ListIndex= 代入や ListMove 等の呼び出し）がある（JS は移動せず VBA へ委譲し二重移動を防ぐ）
    """
    arrow_stmts = []
    mode = None  # 'arrow' / 'other' / None
    for ln in body:
        m, _ = _mask_strings(ln)
        c, _ = _split_code_comment(m)
        s = c.strip()
        if not s or re.match(r'(?i)^(on\s+error|dim\s+|select\s+case\b)', s):
            continue
        if re.match(r'(?i)^(end\s+if|end\s+select)\b', s):
            mode = None
            continue
        if re.match(r'(?i)^case\s+', s):
            is_arrow = bool(re.search(r'(?i)\b(vbkeyup|vbkeydown|38|40)\b', s))
            mode = 'arrow' if is_arrow else 'other'
            continue
        if re.match(r'(?i)^(else)?if\b', s):
            is_arrow = bool(re.search(r'(?i)\b(vbkeyup|vbkeydown|38|40)\b', s))
            mode = 'arrow' if is_arrow else 'other'
            m_then = re.search(r'(?i)\bthen\b\s*(.*)$', s)
            tail = (m_then.group(1) if m_then else '').strip()
            if tail:
                if mode == 'arrow':
                    for sub in _split_top_colons(tail):
                        if sub.strip():
                            arrow_stmts.append(sub.strip())
                mode = None
            continue
        if re.match(r'(?i)^else\s*$', s):
            mode = 'other'
            continue
        if mode == 'arrow':
            for sub in _split_top_colons(s):
                if sub.strip():
                    arrow_stmts.append(sub.strip())
    non_guard = [
        st for st in arrow_stmts
        if not re.match(r'(?i)^keycode\s*=\s*0\s*$', st) and not re.match(r'(?i)^exit\s+sub\s*$', st)
    ]
    return 'custom_with_move' if non_guard else 'nav_only'


_KEY_NAME_MAP = {
    'left': 37, 'arrowleft': 37, 'vbkeyleft': 37,
    'up': 38, 'arrowup': 38, 'vbkeyup': 38,
    'right': 39, 'arrowright': 39, 'vbkeyright': 39,
    'down': 40, 'arrowdown': 40, 'vbkeydown': 40,
    'enter': 13, 'return': 13, 'vbkeyreturn': 13,
    'esc': 27, 'escape': 27, 'vbkeyescape': 27,
    'tab': 9, 'vbkeytab': 9,
    'space': 32, 'vbkeyspace': 32,
    'home': 36, 'end': 35, 'pgup': 33, 'pageup': 33, 'pgdn': 34, 'pagedown': 34,
    'bs': 8, 'backspace': 8, 'del': 46, 'delete': 46,
}


def _resolve_key_code(spec):
    """キー表記（'40' / 'ArrowDown' / 'Esc' / 'vbKeyUp' 等）を数値キーコードへ変換する"""
    s = str(spec).strip()
    if s.isdigit():
        return int(s)
    low = s.lower()
    if low in _KEY_NAME_MAP:
        return _KEY_NAME_MAP[low]
    raise ValueError(f'未知のキー指定です: {spec}')


def _check_turbo_expect_state(actual_state, expected_dict):
    """__turboState() の結果が期待値辞書と一致するか検証し、(ok, mismatches) を返す"""
    actual = actual_state or {}
    mismatches = []
    for k, exp in (expected_dict or {}).items():
        if k not in actual:
            mismatches.append(f'{k}: 未取得(期待={exp!r})')
            continue
        act_v = actual[k]
        if str(act_v) != str(exp):
            mismatches.append(f'{k}: 期待={exp!r}, 実際={act_v!r}')
    return (len(mismatches) == 0), mismatches


def _is_trivial_textarea_keydown(body):
    """MSForms 複数行 TextBox の上下端フォーカス抜け防止用（CurLine / LineCount + KeyCode = 0）だけの KeyDown か判定。
    HTML の <textarea> は最初から上下矢印・PageUp/Down でフォーカスが抜けず自然にスクロールするため不要。"""
    text = '\n'.join(_split_code_comment(_mask_strings(ln)[0])[0] for ln in body)
    if not re.search(r'\b(?:CurLine|LineCount)\b', text, re.I):
        return False
    if re.search(r'\b(?:Unload|Hide|MsgBox|Application\.Run)\b', text, re.I):
        return False
    return True


# ============================================================
#  HTML / CSS / JS 生成（WebView2 専用・本物 UserForm 忠実再現）
# ============================================================

_TURBO_CSS = r'''<style>
* { box-sizing: border-box; }
html, body {
  margin: 0; padding: 0; overflow: clip;
  width: 100%; height: 100%;
  font-family: "Yu Gothic UI", "Meiryo UI", "MS UI Gothic", sans-serif;
  font-size: 12px; color: #000; background: @BG@;
  user-select: none;
}
.tb-form {
  position: relative; width: 100%; height: 100%;
  background: @BG@; overflow: clip;
}
.tb-ctl { position: absolute; font-family: inherit; font-size: 12px; }
.tb-lbl {
  display: flex; align-items: center; white-space: pre-wrap;
  overflow: hidden; line-height: 1.22;
}
.tb-lbl.multiline { align-items: flex-start; padding-top: 1px; }
.tb-txt {
  border: 1px solid #7a7a7a; background: #fff; color: #000;
  padding: 1px 4px; font-family: inherit; outline: none;
  box-shadow: inset 1px 1px 1px rgba(0,0,0,0.08);
  user-select: text;
}
.tb-txt:focus { border-color: #0078d7; box-shadow: inset 0 0 0 1px #0078d7; }
textarea.tb-txt { resize: none; line-height: 1.3; padding: 3px 5px; }
.tb-btn {
  border: 1px solid #707070; border-radius: 2px;
  background: linear-gradient(180deg, #f9f9f9 0%, #dcdcdc 100%);
  box-shadow: inset 0 1px 0 #ffffff, 0 1px 1px rgba(0,0,0,0.12);
  color: #000; cursor: pointer; padding: 0 3px;
  display: flex; align-items: center; justify-content: center;
  text-align: center; line-height: 1.15;
  overflow: hidden; white-space: pre-wrap;
}
.tb-btn.default-btn { border: 1.5px solid #0078d7; }
.tb-btn:hover:not(:disabled) { border-color: #0078d7; background: linear-gradient(180deg, #ffffff 0%, #e5f1fb 100%); }
.tb-btn:active:not(:disabled) { background: #cce4f7; box-shadow: inset 1px 1px 2px rgba(0,0,0,0.25); }
.tb-btn:disabled { opacity: 0.55; cursor: default; }
.tb-btn.tb-tgl[aria-pressed="true"] {
  background: #f5f7fa; border-color: #606060;
  box-shadow: inset 1px 1px 2px rgba(0,0,0,0.24);
}
.tb-lb {
  border: 1px solid #7a7a7a; background: #fff; color: #000;
  overflow-y: auto; overflow-x: hidden; outline: none;
  box-shadow: inset 1px 1px 1px rgba(0,0,0,0.08);
}
.tb-lb:focus { border-color: #0078d7; }
.tb-lb-row {
  display: flex; align-items: center; padding: 0 4px; cursor: default;
  white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  line-height: 1.28; min-height: 1.28em;
}
.tb-lb-row.sel { background: #0078d7; color: #fff; }
.tb-lb-cell { flex: 1 1 auto; overflow: hidden; text-overflow: ellipsis; padding-right: 6px; }
.tb-lb-cell:last-child { padding-right: 0; }
.tb-cmb {
  border: 1px solid #7a7a7a; background: #fff; color: #000;
  padding: 0 3px; font-family: inherit; outline: none;
}
.tb-cmb:focus { border-color: #0078d7; }
.tb-cmb-edit {
  display: flex; border: 1px solid #7a7a7a; background: #fff;
}
.tb-cmb-edit:focus-within { border-color: #0078d7; box-shadow: inset 0 0 0 1px #0078d7; }
.tb-cmb-inp {
  flex: 1 1 auto; width: 100%; min-width: 0; border: 0; outline: none;
  padding: 1px 4px; font: inherit; color: inherit; background: transparent;
  user-select: text;
}
.tb-cmb-arrow {
  flex: 0 0 17px; width: 17px; border: 0; border-left: 1px solid #c8c8c8;
  background: linear-gradient(180deg, #f8f8f8 0%, #dfdfdf 100%);
  font-size: 9px; line-height: 1; cursor: pointer; color: #333; padding: 0;
}
.tb-cmb-arrow:hover { background: #e5f1fb; }
.tb-cmb-pop {
  position: fixed; z-index: 9999; background: #fff; border: 1px solid #707070;
  box-shadow: 0 3px 8px rgba(0,0,0,0.22); max-height: 180px; overflow-y: auto;
  display: none;
}
.tb-cmb-opt {
  padding: 2px 6px; cursor: pointer; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
}
.tb-cmb-opt:hover, .tb-cmb-opt.sel { background: #0078d7; color: #fff; }
.tb-chk, .tb-opt {
  display: flex; align-items: center; gap: 4px; cursor: pointer; overflow: hidden; white-space: nowrap;
}
.tb-chk input, .tb-opt input { margin: 0; flex: 0 0 auto; }
.tb-frm {
  border: 1px solid #a0a0a0; margin: 0; padding: 0;
  position: absolute; background: transparent;
}
.tb-frm-cap {
  position: absolute; top: -0.7em; left: 7px; padding: 0 3px;
  font-size: 11px; line-height: 1.1; background: @BG@;
}
.tb-mp { position: absolute; border: 1px solid #9c9c9c; overflow: hidden; background: rgba(255,255,255,0.22); }
.tb-mp.notabs { border: 1px solid rgba(130,140,155,0.35); background: rgba(235,238,242,0.75); }
.tb-mp-tabs {
  display: flex; background: transparent; border-bottom: 1px solid #9c9c9c;
  height: 22px; gap: 1px; padding-top: 1px;
}
.tb-mp-tab {
  border: 1px solid #9c9c9c; border-bottom: 0; border-radius: 2px 2px 0 0;
  background: linear-gradient(180deg, #f4f4f4 0%, #dcdcdc 100%);
  padding: 1px 9px; font-size: 11px; cursor: pointer; font-family: inherit;
}
.tb-mp-tab.active { background: #ffffff; font-weight: 600; position: relative; top: 1px; padding-bottom: 2px; }
.tb-mp-body { position: relative; width: 100%; height: 100%; }
.tb-mp:not(.notabs) .tb-mp-body { height: calc(100% - 22px); }
.tb-mp-page { position: absolute; inset: 0; display: none; }
.tb-mp-page.active { display: block; }
.tb-ts {
  position: absolute; border: 1px solid #a0a0a0; background: rgba(255,255,255,0.18);
  pointer-events: none;
}
.tb-ts-bar {
  display: flex; align-items: flex-end; height: 22px; border-bottom: 1px solid #a0a0a0;
  padding-left: 2px; gap: 1px; pointer-events: auto;
}
.tb-ts-tab {
  border: 1px solid #9c9c9c; border-bottom: 0; border-radius: 2px 2px 0 0;
  background: linear-gradient(180deg, #f4f4f4 0%, #dcdcdc 100%);
  padding: 1px 8px; cursor: pointer; font-size: 11px; font-family: inherit; height: 20px;
}
.tb-ts-tab.active { background: #fff; font-weight: 600; height: 21px; position: relative; top: 1px; }
.tb-spin { display: flex; flex-direction: column; gap: 1px; }
.tb-spin.horiz { flex-direction: row; }
.tb-spin button {
  flex: 1; padding: 0; font-size: 8px; line-height: 1;
  border: 1px solid #707070; background: linear-gradient(180deg, #f8f8f8, #dcdcdc); cursor: pointer;
}
</style>'''

# テーマ定義（全テーマのアクセント・アクティブタブ・選択行で WCAG AA 4.5:1 以上を保証）
_TURBO_TINT_CSS = '''
  body, .tb-form { background: @BG@; color: #0f172a; }
  .tb-txt, .tb-lb, .tb-cmb, .tb-cmb-edit { border: 1px solid @LINE@; border-radius: 5px; background: #fff; color: #0f172a; }
  .tb-txt:focus, .tb-lb:focus, .tb-cmb:focus, .tb-cmb-edit:focus-within { border-color: @ACC@; box-shadow: inset 0 0 0 1px @ACC@; }
  .tb-btn {
    border: 1px solid @LINE@; border-radius: 6px; font-weight: 700; color: #0f172a;
    background: linear-gradient(180deg, #f4f6f9 0%, #d4dae3 100%);
    box-shadow: 0 2px 0 @SHADE@, inset 0 1px 0 rgba(255,255,255,0.85);
  }
  .tb-btn:hover:not(:disabled) { border-color: @ACC@; background: linear-gradient(180deg, #ffffff 0%, @HOVER@ 100%); }
  .tb-btn:active:not(:disabled) { background: @HOVER@; box-shadow: inset 0 2px 3px rgba(15,23,42,0.22); }
  .tb-btn.default-btn { border: 1.5px solid @DARK@; background: linear-gradient(180deg, @ACC@ 0%, @DARK@ 100%); color: #fff; }
  .tb-btn.tb-tgl[aria-pressed="true"]:not([data-dyn-bg="1"]) { background: @ACC@; border-color: @DARK@; color: #fff; box-shadow: inset 0 1px 3px rgba(0,0,0,0.32); }
  .tb-lb-row.sel, .tb-cmb-opt:hover, .tb-cmb-opt.sel { background: @ACC@; color: #fff; }
  .tb-cmb-arrow { border-left-color: @LINE@; background: linear-gradient(180deg, #f8f9fa 0%, @TAB@ 100%); color: #0f172a; }
  .tb-cmb-pop { border-color: @LINE@; background: #fff; color: #0f172a; }
  .tb-frm { border-color: @LINE@; border-radius: 6px; }
  .tb-frm-cap { background: @BG@; color: #0f172a; }
  .tb-mp, .tb-ts { border-color: @LINE@; background: rgba(255,255,255,0.28); }
  .tb-mp.notabs { border-color: @LINE@; background: rgba(255,255,255,0.55); }
  .tb-mp-tabs, .tb-ts-bar { border-bottom-color: @LINE@; }
  .tb-mp-tab, .tb-ts-tab { border-color: @LINE@; border-radius: 5px 5px 0 0; background: @TAB@; color: #0f172a; }
  .tb-mp-tab.active, .tb-ts-tab.active { background: @ACC@; border-color: @DARK@; color: #fff; font-weight: 700; }
  .tb-lbl, .tb-chk, .tb-opt { color: #0f172a; }
'''


def _make_tint_theme(bg, line, shade, tab, acc, dark, hover):
    css = _TURBO_TINT_CSS
    for k, v in (('@BG@', bg), ('@LINE@', line), ('@SHADE@', shade), ('@TAB@', tab),
                 ('@ACC@', acc), ('@DARK@', dark), ('@HOVER@', hover)):
        css = css.replace(k, v)
    return {'css': css, 'meta': {'bg': bg, 'acc': acc, 'dark': dark, 'fg': '#fff', 'tab': tab, 'tab_fg': '#0f172a'}}


_TURBO_THEMES = {
    'standard': {'css': '', 'meta': {}},
    'compact': {
        'css': '''
  body, .tb-form { background: #fff; font-size: 11px; color: #0f172a; }
  .tb-ctl { font-size: 11px; }
  .tb-txt, .tb-lb, .tb-cmb, .tb-cmb-edit { border-color: #9ca3af; border-radius: 2px; }
  .tb-btn { border-radius: 2px; border-color: #9ca3af; background: #f3f4f6; font-weight: 600; color: #0f172a; }
  .tb-btn.default-btn { background: #1d4ed8; border-color: #1e3a8a; color: #fff; }
  .tb-btn.tb-tgl[aria-pressed="true"]:not([data-dyn-bg="1"]) { background: #1d4ed8; border-color: #1e3a8a; color: #fff; }
  .tb-lb-row.sel, .tb-cmb-opt:hover, .tb-cmb-opt.sel { background: #1d4ed8; color: #fff; }
  .tb-frm { border-color: #9ca3af; border-radius: 2px; }
  .tb-frm-cap { background: #fff; }
  .tb-mp, .tb-ts { border-color: #9ca3af; }
  .tb-mp-tab, .tb-ts-tab { border-color: #9ca3af; background: #f3f4f6; color: #0f172a; border-radius: 2px 2px 0 0; }
  .tb-mp-tab.active, .tb-ts-tab.active { background: #1d4ed8; border-color: #1e3a8a; color: #fff; }
''',
        'meta': {'bg': '#ffffff', 'acc': '#1d4ed8', 'dark': '#1e3a8a', 'fg': '#fff', 'tab': '#f3f4f6', 'tab_fg': '#0f172a'},
    },
    'calm': _make_tint_theme('#f6f4ef', '#a8a29e', '#d6d3d1', '#e7e5e4', '#0f766e', '#115e59', '#ccfbf1'),
    'modern': _make_tint_theme('#d9e1ee', '#64748b', '#94a3b8', '#b8c4d9', '#4f46e5', '#312e81', '#dbe4ff'),
    'blue': _make_tint_theme('#d3e2f3', '#4f6d8f', '#8aa6c4', '#b0c8e4', '#1d5fb4', '#0f3b7a', '#dbeafe'),
    'wine': _make_tint_theme('#ead9dd', '#7f5a64', '#a98891', '#cfb0b8', '#8b1e3f', '#5b0f2a', '#f6dde4'),
    'green': _make_tint_theme('#d5e8da', '#4f7a5c', '#8fb59b', '#b3d2bc', '#1f7a4a', '#0f4d2d', '#dcf5e4'),
    'purple': _make_tint_theme('#e4daf0', '#6e5a8a', '#a493bf', '#c9bbdf', '#7e22ce', '#4c1285', '#efe4fa'),
    'brown': _make_tint_theme('#e3d3c2', '#7a5c44', '#a88a70', '#c9b09a', '#6f4e37', '#432c1b', '#f3e3d2'),
    'cream': _make_tint_theme('#f1e8cf', '#8a7a4f', '#b8a874', '#dccf9f', '#8f5910', '#5e3807', '#fbefc9'),
    'dark': {
        'css': '''
  body, .tb-form { background: #1b2433; color: #f1f5f9; color-scheme: dark; }
  .tb-txt, .tb-lb, .tb-cmb, .tb-cmb-edit { border: 1px solid #7b8ba5; border-radius: 5px; background: #0d131d; color: #f8fafc; }
  .tb-txt:focus, .tb-lb:focus, .tb-cmb:focus, .tb-cmb-edit:focus-within { border-color: #38bdf8; box-shadow: inset 0 0 0 1px #38bdf8; }
  .tb-cmb-inp { color: #f8fafc; }
  .tb-cmb-arrow { border-left-color: #7b8ba5; background: linear-gradient(180deg, #475569 0%, #364152 100%); color: #f8fafc; }
  .tb-cmb-pop { border-color: #7b8ba5; background: #0d131d; color: #f8fafc; }
  .tb-btn {
    border: 1px solid #94a3b8; border-radius: 6px; font-weight: 700; color: #f8fafc;
    background: linear-gradient(180deg, #475569 0%, #364152 100%);
    box-shadow: 0 1px 3px rgba(0,0,0,0.55), inset 0 1px 0 rgba(255,255,255,0.16);
  }
  .tb-btn:hover:not(:disabled) { border-color: #38bdf8; background: linear-gradient(180deg, #56667d 0%, #435068 100%); }
  .tb-btn:active:not(:disabled) { background: #2a3445; box-shadow: inset 0 1px 3px rgba(0,0,0,0.6); }
  .tb-btn.default-btn { border: 1px solid #7dd3fc; background: linear-gradient(180deg, #38bdf8 0%, #0ea5e9 100%); color: #06202e; }
  .tb-btn.tb-tgl[aria-pressed="true"]:not([data-dyn-bg="1"]) { background: #38bdf8; border-color: #7dd3fc; color: #06202e; }
  .tb-lb-row.sel, .tb-cmb-opt:hover, .tb-cmb-opt.sel { background: #38bdf8; color: #06202e; font-weight: 700; }
  .tb-frm { border-color: #7b8ba5; border-radius: 6px; }
  .tb-frm-cap { background: #1b2433; color: #f1f5f9; }
  .tb-mp, .tb-ts { border-color: #7b8ba5; background: rgba(15,23,42,0.35); }
  .tb-mp.notabs { border-color: #7b8ba5; background: rgba(13,19,29,0.55); }
  .tb-mp-tabs, .tb-ts-bar { border-bottom-color: #7b8ba5; }
  .tb-mp-tab, .tb-ts-tab { border-color: #7b8ba5; border-radius: 5px 5px 0 0; background: #2f3b4e; color: #f1f5f9; }
  .tb-mp-tab.active, .tb-ts-tab.active { background: #38bdf8; border-color: #7dd3fc; color: #06202e; font-weight: 700; }
  .tb-lbl, .tb-chk, .tb-opt { color: #f1f5f9; }
  .tb-spin button { border-color: #94a3b8; background: linear-gradient(180deg, #475569, #364152); color: #f8fafc; }
''',
        'meta': {'bg': '#1b2433', 'acc': '#38bdf8', 'dark': '#0ea5e9', 'fg': '#06202e', 'tab': '#2f3b4e', 'tab_fg': '#f1f5f9'},
    },
}
_TURBO_THEME_WORDS = ' / '.join(_TURBO_THEMES.keys())

_TURBO_JS = r'''<script>
(() => {
  'use strict';
  const SEP = '\x1f';
  const hash = new URLSearchParams(location.hash.replace(/^#/, ''));
  const nonce = hash.get('nonce') || '';
  const hasWv2 = !!(window.chrome && window.chrome.webview && typeof window.chrome.webview.postMessage === 'function');

  function post(msg) {
    if (hasWv2) window.chrome.webview.postMessage(msg);
  }

  function byName(name) {
    return document.querySelector('[data-ctl="' + CSS.escape(name) + '"]');
  }

  function parseAnyRgb(str) {
    const s = String(str || '').trim();
    const hm = s.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i);
    if (hm) {
      let h = hm[1];
      if (h.length === 3) h = h[0] + h[0] + h[1] + h[1] + h[2] + h[2];
      return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16), 1];
    }
    const rm = s.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([0-9.]+))?\)/i);
    if (rm) return [Number(rm[1]), Number(rm[2]), Number(rm[3]), rm[4] === undefined ? 1 : Number(rm[4])];
    return null;
  }

  function relLum(rgb) {
    const ch = (v) => { const x = v / 255; return x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); };
    return 0.2126 * ch(rgb[0]) + 0.7152 * ch(rgb[1]) + 0.0722 * ch(rgb[2]);
  }

  function autoContrast(el, bgStr) {
    const theme = document.body.dataset.theme || 'standard';
    if (theme === 'standard' || !el) return;
    if (el.dataset.dynFg === '1') return;
    const rgb = parseAnyRgb(bgStr);
    if (!rgb || rgb[3] <= 0.1) return;
    el.style.color = relLum(rgb) > 0.42 ? '#0f172a' : '#ffffff';
  }

  function collectState() {
    const pairs = [];
    const optGroups = new Map();
    for (const el of document.querySelectorAll('[data-ctl]')) {
      const name = el.dataset.ctl;
      const kind = el.dataset.kind;
      if (kind === 'TextBox') {
        pairs.push([name, el.value]);
      } else if (kind === 'ListBox') {
        pairs.push([name + '.__idx', String(el.dataset.idx ?? '-1')]);
        pairs.push([name, el.dataset.val ?? '']);
      } else if (kind === 'ComboBox') {
        if (el.tagName === 'SELECT') {
          pairs.push([name + '.__idx', String(el.selectedIndex)]);
          pairs.push([name, el.value]);
        } else {
          const inp = el.querySelector('.tb-cmb-inp');
          pairs.push([name + '.__idx', String(el.dataset.idx ?? '-1')]);
          pairs.push([name, inp ? inp.value : '']);
        }
      } else if (kind === 'CheckBox') {
        const inp = el.querySelector('input');
        pairs.push([name, inp && inp.checked ? '1' : '0']);
      } else if (kind === 'ToggleButton') {
        pairs.push([name, el.getAttribute('aria-pressed') === 'true' ? '1' : '0']);
      } else if (kind === 'OptionButton') {
        const grp = el.dataset.group || name;
        if (!optGroups.has(grp)) optGroups.set(grp, '');
        const inp = el.querySelector('input');
        if (inp && inp.checked) optGroups.set(grp, name);
      } else if (kind === 'MultiPage' || kind === 'TabStrip') {
        pairs.push([name, String(el.dataset.page ?? '0')]);
      } else if (kind === 'SpinButton') {
        pairs.push([name, String(el.dataset.val ?? '0')]);
      }
    }
    for (const [grp, val] of optGroups.entries()) {
      pairs.push([grp, val]);
    }
    return pairs;
  }

  const pendingChanges = new Map();

  function _postEventNow(evName, extra) {
    const lines = ['TURBO:' + nonce + ':EV', evName];
    if (extra) {
      for (const [k, v] of Object.entries(extra)) {
        lines.push(k + '\t' + String(v).replace(/\t/g, '\x1e').replace(/\r?\n/g, SEP));
      }
    }
    for (const [k, v] of collectState()) {
      lines.push(k + '\t' + String(v).replace(/\t/g, '\x1e').replace(/\r?\n/g, SEP));
    }
    post(lines.join('\n'));
  }

  function scheduleChange(el, evName, ms) {
    const prev = pendingChanges.get(el);
    if (prev) clearTimeout(prev.tm);
    const tm = setTimeout(() => {
      pendingChanges.delete(el);
      _postEventNow(evName);
    }, ms);
    pendingChanges.set(el, { tm, evName });
  }

  function sendEvent(evName, extra) {
    // 80ms デバウンス中の Change があればボタン押下等より先に確定送信し、遅延逆転を防ぐ
    for (const [el, item] of Array.from(pendingChanges.entries())) {
      clearTimeout(item.tm);
      pendingChanges.delete(el);
      if (item.evName !== evName) _postEventNow(item.evName);
    }
    _postEventNow(evName, extra);
  }

  function renderListBox(el, items) {
    el._items = Array.isArray(items) ? items : [];
    el.innerHTML = '';
    const idx = parseInt(el.dataset.idx ?? '-1', 10);
    const colW = (el.dataset.colwidths || '').split(',').map(s => s ? parseInt(s, 10) : null);
    el._items.forEach((raw, i) => {
      const row = document.createElement('div');
      row.className = 'tb-lb-row' + (i === idx ? ' sel' : '');
      row.dataset.i = String(i);
      const cols = String(raw).split('\t');
      if (cols.length > 1) {
        cols.forEach((c, ci) => {
          const sp = document.createElement('span');
          sp.className = 'tb-lb-cell';
          const w = colW[ci];
          if (w !== null && !Number.isNaN(w)) {
            if (w === 0) sp.style.display = 'none';
            else sp.style.flex = '0 0 ' + w + 'px';
          }
          sp.textContent = c;
          row.appendChild(sp);
        });
      } else {
        row.textContent = cols[0];
      }
      row.addEventListener('click', () => selectListBox(el, i, true));
      row.addEventListener('dblclick', () => {
        selectListBox(el, i, false);
        if (el.dataset.dbl) sendEvent(el.dataset.dbl);
      });
      row.addEventListener('contextmenu', e => {
        if (el.dataset.rclick || el.dataset.mouseup || el.dataset.mousedown) {
          e.preventDefault();
          selectListBox(el, i, false);
          const sh = (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
          const r = el.getBoundingClientRect();
          const ev = el.dataset.rclick || el.dataset.mouseup || el.dataset.mousedown;
          sendEvent(ev, { __button: 2, __shift: sh, __x: Math.round((e.clientX - r.left) * 0.75), __y: Math.round((e.clientY - r.top) * 0.75) });
        }
      });
      el.appendChild(row);
    });
    updateListBoxVal(el, idx);
  }

  function updateListBoxVal(el, idx) {
    const items = el._items || [];
    if (idx >= 0 && idx < items.length) {
      el.dataset.idx = String(idx);
      el.dataset.val = String(items[idx]).split('\t')[0];
    } else {
      el.dataset.idx = '-1';
      el.dataset.val = '';
    }
    const rows = el.querySelectorAll('.tb-lb-row');
    rows.forEach((r, i) => {
      const on = i === idx;
      r.classList.toggle('sel', on);
      // 親の html/body/.tb-form を絶対にスクロールさせず、ListBox 内部のみスクロールさせる
      if (on && el.clientHeight > 0) {
        const top = r.offsetTop;
        const bot = top + r.offsetHeight;
        if (top < el.scrollTop) el.scrollTop = top;
        else if (bot > el.scrollTop + el.clientHeight) el.scrollTop = bot - el.clientHeight;
      }
    });
  }

  function selectListBox(el, idx, fire) {
    updateListBoxVal(el, idx);
    el.focus();
    if (fire && el.dataset.click) sendEvent(el.dataset.click);
  }

  // 編集可能 ComboBox ポップアップ（1個を共有し画面外クリップを防ぐ）
  const cmbPop = document.createElement('div');
  cmbPop.className = 'tb-cmb-pop';
  document.body.appendChild(cmbPop);
  let activeCmb = null;

  function closeCmbPop() {
    cmbPop.style.display = 'none';
    activeCmb = null;
  }

  function openCmbPop(el) {
    const items = el._items || [];
    if (!items.length) { closeCmbPop(); return; }
    cmbPop.innerHTML = '';
    const inp = el.querySelector('.tb-cmb-inp');
    const curVal = inp ? inp.value : '';
    items.forEach((item, i) => {
      const text = String(item).split('\t')[0];
      const d = document.createElement('div');
      d.className = 'tb-cmb-opt' + (text === curVal ? ' sel' : '');
      d.textContent = text;
      d.addEventListener('mousedown', e => {
        e.preventDefault();
        if (inp) inp.value = text;
        el.dataset.idx = String(i);
        closeCmbPop();
        if (el.dataset.click) sendEvent(el.dataset.click);
        if (el.dataset.change && el.dataset.change !== el.dataset.click) sendEvent(el.dataset.change);
      });
      cmbPop.appendChild(d);
    });
    const r = el.getBoundingClientRect();
    cmbPop.style.left = Math.max(0, r.left) + 'px';
    cmbPop.style.width = Math.max(60, r.width) + 'px';
    const spaceBelow = window.innerHeight - r.bottom;
    if (spaceBelow >= 90 || spaceBelow >= r.top) {
      cmbPop.style.top = r.bottom + 'px';
      cmbPop.style.bottom = 'auto';
      cmbPop.style.maxHeight = Math.max(60, Math.min(180, spaceBelow - 4)) + 'px';
    } else {
      cmbPop.style.top = 'auto';
      cmbPop.style.bottom = (window.innerHeight - r.top) + 'px';
      cmbPop.style.maxHeight = Math.max(60, Math.min(180, r.top - 4)) + 'px';
    }
    cmbPop.style.display = 'block';
    activeCmb = el;
  }

  document.addEventListener('mousedown', e => {
    if (activeCmb && !activeCmb.contains(e.target) && !cmbPop.contains(e.target)) closeCmbPop();
  });

  function renderComboList(el, items) {
    const arr = Array.isArray(items) ? items : [];
    el._items = arr;
    if (el.tagName === 'SELECT') {
      const prev = el.value;
      el.innerHTML = '';
      arr.forEach(item => {
        const o = document.createElement('option');
        o.value = o.textContent = String(item).split('\t')[0];
        el.appendChild(o);
      });
      if (prev && arr.some(x => String(x).split('\t')[0] === prev)) el.value = prev;
      else el.selectedIndex = -1;
    } else {
      const inp = el.querySelector('.tb-cmb-inp');
      const cur = inp ? inp.value : '';
      const idx = arr.findIndex(x => String(x).split('\t')[0] === cur);
      el.dataset.idx = String(idx);
      if (activeCmb === el || el._wantPop) {
        el._wantPop = false;
        openCmbPop(el);
      }
    }
  }

  function setMultiPage(el, pageIdx) {
    const p = Math.max(0, parseInt(pageIdx, 10) || 0);
    el.dataset.page = String(p);
    el.querySelectorAll(':scope > .tb-mp-tabs > .tb-mp-tab').forEach((t, i) => t.classList.toggle('active', i === p));
    el.querySelectorAll(':scope > .tb-mp-body > .tb-mp-page').forEach((pg, i) => pg.classList.toggle('active', i === p));
  }

  function setTabStrip(el, pageIdx) {
    const p = Math.max(0, parseInt(pageIdx, 10) || 0);
    el.dataset.page = String(p);
    el.querySelectorAll(':scope > .tb-ts-bar > .tb-ts-tab').forEach((t, i) => t.classList.toggle('active', i === p));
  }

  function renderTabs(el, captions) {
    const caps = Array.isArray(captions) ? captions : [];
    const cur = parseInt(el.dataset.page ?? '0', 10) || 0;
    if (el.dataset.kind === 'TabStrip') {
      const bar = el.querySelector(':scope > .tb-ts-bar');
      if (!bar) return;
      bar.innerHTML = '';
      caps.forEach((cap, i) => {
        const b = document.createElement('button');
        b.type = 'button';
        b.className = 'tb-ts-tab' + (i === cur ? ' active' : '');
        b.textContent = String(cap);
        b.addEventListener('click', () => {
          setTabStrip(el, i);
          if (el.dataset.change) sendEvent(el.dataset.change);
        });
        bar.appendChild(b);
      });
    } else if (el.dataset.kind === 'MultiPage') {
      const bar = el.querySelector(':scope > .tb-mp-tabs');
      const body = el.querySelector(':scope > .tb-mp-body');
      if (bar) {
        const btns = bar.querySelectorAll('.tb-mp-tab');
        if (btns.length === caps.length) {
          caps.forEach((cap, i) => { btns[i].textContent = String(cap); });
        } else {
          bar.innerHTML = '';
          caps.forEach((cap, i) => {
            const b = document.createElement('button');
            b.type = 'button';
            b.className = 'tb-mp-tab' + (i === cur ? ' active' : '');
            b.textContent = String(cap);
            b.addEventListener('click', () => {
              setMultiPage(el, i);
              if (el.dataset.change) sendEvent(el.dataset.change);
            });
            bar.appendChild(b);
          });
        }
      }
      if (body) {
        const pgs = body.querySelectorAll(':scope > .tb-mp-page');
        for (let i = pgs.length; i < caps.length; i++) {
          const pg = document.createElement('div');
          pg.className = 'tb-mp-page' + (i === cur ? ' active' : '');
          pg.dataset.page = String(i);
          body.appendChild(pg);
        }
      }
    }
  }

  function applyProp(el, prop, val) {
    if (!el) return;
    const p = prop.toLowerCase();
    const s = String(val ?? '');
    if (p === 'caption') {
      if (el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton') {
        const sp = el.querySelector('span'); if (sp) sp.textContent = s;
      } else if (el.dataset.kind === 'Frame') {
        let lg = el.querySelector(':scope > .tb-frm-cap');
        if (!lg && s) {
          lg = document.createElement('span');
          lg.className = 'tb-frm-cap';
          el.prepend(lg);
        }
        if (lg) { lg.textContent = s; lg.style.display = s ? '' : 'none'; }
      } else if (el.dataset.kind === 'Label' || el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton') {
        el.textContent = s;
      }
    } else if (p === 'visible') {
      el.style.display = (s === '0' || s.toLowerCase() === 'false') ? 'none' : '';
    } else if (p === 'enabled') {
      const dis = (s === '0' || s.toLowerCase() === 'false');
      el.disabled = dis;
      el.setAttribute('aria-disabled', dis ? 'true' : 'false');
      if (el.dataset.kind === 'ListBox') el.tabIndex = dis ? -1 : 0;
      el.querySelectorAll('input,button,select,textarea').forEach(x => { x.disabled = dis; });
      el.style.pointerEvents = dis ? 'none' : '';
      el.style.opacity = dis ? '0.55' : '';
    } else if (p === 'locked') {
      const lk = (s === '1' || s.toLowerCase() === 'true');
      if ('readOnly' in el) el.readOnly = lk;
      const inp = el.querySelector('.tb-cmb-inp'); if (inp) inp.readOnly = lk;
    } else if (p === 'backcolor') {
      el.style.background = s || '';
      el.dataset.dynBg = s ? '1' : '';
      if (s && (el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton' || el.dataset.kind === 'Label')) {
        autoContrast(el, s);
      }
    } else if (p === 'forecolor') {
      el.style.color = s || '';
      el.dataset.dynFg = s ? '1' : '';
    } else if (p === 'font.bold') {
      el.style.fontWeight = (s === '1' || s.toLowerCase() === 'true') ? '700' : '400';
    } else if (p === 'font.italic') {
      el.style.fontStyle = (s === '1' || s.toLowerCase() === 'true') ? 'italic' : 'normal';
    } else if (p === 'font.size') {
      const n = parseFloat(s); if (n > 0) el.style.fontSize = Math.round(n * 4 / 3) + 'px';
    } else if (p === 'font.name') {
      if (s) el.style.fontFamily = s;
    } else if (p === 'left' || p === 'top' || p === 'width' || p === 'height') {
      const n = parseFloat(s); if (!Number.isNaN(n)) el.style[p] = Math.round(n * 4 / 3) + 'px';
    }
  }

  window.__turboApply = function (patch) {
    if (!patch || typeof patch !== 'object') return;
    // 1. 先に __list と __tabs を反映
    for (const [k, v] of Object.entries(patch)) {
      if (k.endsWith('.__list')) {
        const el = byName(k.slice(0, -7));
        if (!el) continue;
        if (el.dataset.kind === 'ListBox') renderListBox(el, v);
        else if (el.dataset.kind === 'ComboBox') renderComboList(el, v);
      } else if (k.endsWith('.__tabs')) {
        const el = byName(k.slice(0, -7));
        if (el) renderTabs(el, v);
      }
    }
    // 2. __idx と通常値・プロパティ
    for (const [k, v] of Object.entries(patch)) {
      if (k.startsWith('__') || k.endsWith('.__list') || k.endsWith('.__tabs')) continue;
      if (k.endsWith('.__idx')) {
        const el = byName(k.slice(0, -6));
        if (!el) continue;
        const idx = parseInt(v, 10);
        const safeIdx = Number.isNaN(idx) ? -1 : idx;
        if (el.dataset.kind === 'ListBox') {
          updateListBoxVal(el, safeIdx);
        } else if (el.dataset.kind === 'ComboBox') {
          if (el.tagName === 'SELECT') {
            el.selectedIndex = safeIdx;
          } else {
            el.dataset.idx = String(safeIdx);
            const items = el._items || [];
            const inp = el.querySelector('.tb-cmb-inp');
            if (inp) inp.value = (safeIdx >= 0 && safeIdx < items.length) ? String(items[safeIdx]).split('\t')[0] : '';
          }
        }
        continue;
      }
      const dot = k.indexOf('.');
      if (dot > 0) {
        applyProp(byName(k.slice(0, dot)), k.slice(dot + 1), v);
        continue;
      }
      const el = byName(k);
      if (!el) {
        const sv = String(v ?? '');
        if (sv === '') {
          document.querySelectorAll('[data-kind="OptionButton"][data-group="' + CSS.escape(k) + '"] input').forEach(r => { r.checked = false; });
        } else {
          const opt = document.querySelector('[data-kind="OptionButton"][data-group="' + CSS.escape(k) + '"][data-ctl="' + CSS.escape(sv) + '"] input');
          if (opt) opt.checked = true;
        }
        continue;
      }
      const kind = el.dataset.kind;
      if (kind === 'TextBox') {
        el.value = String(v ?? '');
      } else if (kind === 'ComboBox') {
        const sv = String(v ?? '');
        if (el.tagName === 'SELECT') {
          el.value = sv;
        } else {
          const inp = el.querySelector('.tb-cmb-inp');
          if (inp) inp.value = sv;
          const idx = (el._items || []).findIndex(x => String(x).split('\t')[0] === sv);
          el.dataset.idx = String(idx);
        }
      } else if (kind === 'CheckBox') {
        const inp = el.querySelector('input'); if (inp) inp.checked = (String(v) === '1' || String(v).toLowerCase() === 'true');
      } else if (kind === 'ToggleButton') {
        el.setAttribute('aria-pressed', (String(v) === '1' || String(v).toLowerCase() === 'true') ? 'true' : 'false');
      } else if (kind === 'MultiPage') {
        setMultiPage(el, v);
      } else if (kind === 'TabStrip') {
        setTabStrip(el, v);
      } else if (kind === 'SpinButton') {
        el.dataset.val = String(v ?? '0');
      } else if (kind === 'Label') {
        el.textContent = String(v ?? '');
      }
    }
    if (patch.__caption) document.title = String(patch.__caption);
    if (patch.__focus) {
      const f = byName(String(patch.__focus));
      if (f) {
        const inp = f.dataset.kind === 'ComboBox' && f.tagName !== 'SELECT' ? f.querySelector('.tb-cmb-inp') : f;
        if (inp) inp.focus();
      }
    }
    if (patch.__sel) {
      let f = byName(String(patch.__sel));
      if (f && f.dataset.kind === 'ComboBox' && f.tagName !== 'SELECT') f = f.querySelector('.tb-cmb-inp');
      if (f && typeof f.setSelectionRange === 'function') {
        const st = parseInt(patch.__selstart ?? '0', 10) || 0;
        const ln = parseInt(patch.__sellength ?? '0', 10) || 0;
        f.setSelectionRange(st, st + ln);
      }
    }
  };

  // イベント配線
  const formEl = document.querySelector('.tb-form');
  if (formEl && formEl.dataset.dbl) {
    formEl.addEventListener('dblclick', e => {
      if (e.target === formEl) sendEvent(formEl.dataset.dbl);
    });
  }
  for (const el of document.querySelectorAll('[data-ctl]')) {
    const kind = el.dataset.kind;
    if (kind === 'CommandButton') {
      el.addEventListener('click', () => { if (el.dataset.click) sendEvent(el.dataset.click); });
      if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));
    } else if (kind === 'ToggleButton') {
      el.addEventListener('click', () => {
        const cur = el.getAttribute('aria-pressed') === 'true';
        el.setAttribute('aria-pressed', cur ? 'false' : 'true');
        if (el.dataset.click) sendEvent(el.dataset.click);
        else if (el.dataset.change) sendEvent(el.dataset.change);
      });
    } else if (kind === 'TextBox') {
      if (el.dataset.change) {
        el.addEventListener('input', e => {
          if (e.isComposing) return;
          scheduleChange(el, el.dataset.change, 80);
        });
        el.addEventListener('compositionend', () => {
          scheduleChange(el, el.dataset.change, 40);
        });
      }
    } else if (kind === 'ComboBox') {
      if (el.tagName === 'SELECT') {
        if (el.dataset.change) el.addEventListener('change', () => sendEvent(el.dataset.change));
        if (el.dataset.click && el.dataset.click !== el.dataset.change) el.addEventListener('change', () => sendEvent(el.dataset.click));
      } else {
        const inp = el.querySelector('.tb-cmb-inp');
        const btn = el.querySelector('.tb-cmb-arrow');
        if (inp) {
          inp.addEventListener('input', e => {
            if (e.isComposing) return;
            const idx = (el._items || []).findIndex(x => String(x).split('\t')[0] === inp.value);
            el.dataset.idx = String(idx);
            if (el.dataset.change) scheduleChange(el, el.dataset.change, 80);
          });
          inp.addEventListener('compositionend', () => {
            const idx = (el._items || []).findIndex(x => String(x).split('\t')[0] === inp.value);
            el.dataset.idx = String(idx);
            if (el.dataset.change) scheduleChange(el, el.dataset.change, 40);
          });
        }
        if (btn) {
          btn.addEventListener('click', () => {
            if (activeCmb === el) {
              closeCmbPop();
            } else {
              if (el.dataset.drop) {
                el._wantPop = true;
                sendEvent(el.dataset.drop);
                if ((el._items || []).length) openCmbPop(el);
              } else {
                openCmbPop(el);
              }
            }
          });
        }
      }
    } else if (kind === 'CheckBox' || kind === 'OptionButton') {
      const inp = el.querySelector('input');
      const ev = el.dataset.click || el.dataset.change;
      if (inp && ev) inp.addEventListener('change', () => sendEvent(ev));
    } else if (kind === 'Label') {
      if (el.dataset.click) el.addEventListener('click', () => sendEvent(el.dataset.click));
      if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));
    } else if (kind === 'MultiPage') {
      el.querySelectorAll(':scope > .tb-mp-tabs > .tb-mp-tab').forEach((t, i) => {
        t.addEventListener('click', () => {
          setMultiPage(el, i);
          if (el.dataset.change) sendEvent(el.dataset.change);
        });
      });
    } else if (kind === 'TabStrip') {
      el.querySelectorAll(':scope > .tb-ts-bar > .tb-ts-tab').forEach((t, i) => {
        t.addEventListener('click', () => {
          setTabStrip(el, i);
          if (el.dataset.change) sendEvent(el.dataset.change);
        });
      });
    } else if (kind === 'SpinButton') {
      const up = el.querySelector('[data-spin="up"]');
      const dn = el.querySelector('[data-spin="dn"]');
      const step = (d) => {
        const mn = parseFloat(el.dataset.min ?? '0');
        const mx = parseFloat(el.dataset.max ?? '100');
        const sc = parseFloat(el.dataset.step ?? '1') || 1;
        let cur = parseFloat(el.dataset.val ?? '0') || 0;
        cur = Math.min(Number.isNaN(mx) ? 1e9 : mx, Math.max(Number.isNaN(mn) ? -1e9 : mn, cur + d * sc));
        el.dataset.val = String(cur);
        if (d > 0 && el.dataset.spinup) sendEvent(el.dataset.spinup);
        else if (d < 0 && el.dataset.spindown) sendEvent(el.dataset.spindown);
        if (el.dataset.change) sendEvent(el.dataset.change);
      };
      if (up) up.addEventListener('click', () => step(1));
      if (dn) dn.addEventListener('click', () => step(-1));
    }

    // KeyDown / KeyPress
    const keyTarget = (kind === 'ComboBox' && el.tagName !== 'SELECT') ? (el.querySelector('.tb-cmb-inp') || el) : el;
    if (el.dataset.keydown) {
      const want = el.dataset.keydown === '*' ? null : el.dataset.keydown.split(',').map(Number);
      keyTarget.addEventListener('keydown', e => {
        if (e.isComposing || e.keyCode === 229) return;
        if (el.disabled || el.getAttribute('aria-disabled') === 'true') return;
        if (kind === 'ListBox' && (e.keyCode === 38 || e.keyCode === 40)) {
          e.preventDefault();
          e.stopPropagation();
          const arrowMode = (want && !want.includes(e.keyCode)) ? 'nav_only' : (el.dataset.keydownArrow || 'nav_only');
          const sh = (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
          const n = (el._items || []).length;
          if (arrowMode === 'custom_with_move') {
            sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });
            return;
          }
          if (n > 0) {
            const cur = parseInt(el.dataset.idx ?? '-1', 10);
            const nxt = e.keyCode === 40 ? Math.min(n - 1, cur + 1) : Math.max(0, cur - 1);
            if (nxt !== cur) selectListBox(el, nxt, arrowMode === 'nav_only');
          }
          if (arrowMode === 'custom_no_move') {
            sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });
          }
          return;
        }
        if (kind === 'ListBox' && (!want || !want.includes(e.keyCode)) && (e.keyCode === 33 || e.keyCode === 34 || e.keyCode === 35 || e.keyCode === 36)) {
          const n = (el._items || []).length;
          if (n > 0) {
            e.preventDefault();
            e.stopPropagation();
            const cur = parseInt(el.dataset.idx ?? '-1', 10);
            const rowEl = el.querySelector('.tb-lb-row');
            const pageStep = Math.max(1, Math.floor((el.clientHeight || 120) / ((rowEl && rowEl.offsetHeight) || 18)));
            let nxt = cur;
            if (e.keyCode === 36) nxt = 0;
            else if (e.keyCode === 35) nxt = n - 1;
            else if (e.keyCode === 33) nxt = Math.max(0, cur - pageStep);
            else if (e.keyCode === 34) nxt = Math.min(n - 1, cur + pageStep);
            if (nxt !== cur) selectListBox(el, nxt, true);
          }
          return;
        }
        if (want && !want.includes(e.keyCode)) return;
        e.preventDefault();
        e.stopPropagation();
        const sh = (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
        sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });
      });
    } else if (kind === 'ListBox') {
      el.addEventListener('keydown', e => {
        if (el.disabled || el.getAttribute('aria-disabled') === 'true') return;
        if (e.keyCode === 38 || e.keyCode === 40 || e.keyCode === 33 || e.keyCode === 34 || e.keyCode === 35 || e.keyCode === 36) {
          e.preventDefault();
          const n = (el._items || []).length;
          if (!n) return;
          const rowEl = el.querySelector('.tb-lb-row');
          const pageStep = Math.max(1, Math.floor((el.clientHeight || 120) / ((rowEl && rowEl.offsetHeight) || 18)));
          let cur = parseInt(el.dataset.idx ?? '-1', 10);
          if (e.keyCode === 40) cur = Math.min(n - 1, cur + 1);
          else if (e.keyCode === 38) cur = Math.max(0, cur - 1);
          else if (e.keyCode === 36) cur = 0;
          else if (e.keyCode === 35) cur = n - 1;
          else if (e.keyCode === 33) cur = Math.max(0, cur - pageStep);
          else if (e.keyCode === 34) cur = Math.min(n - 1, cur + pageStep);
          selectListBox(el, cur, true);
        }
      });
    }
    if (el.dataset.keypress) {
      keyTarget.addEventListener('keypress', e => {
        if (e.isComposing) return;
        e.preventDefault();
        sendEvent(el.dataset.keypressev, { __key: e.charCode || e.keyCode });
      });
    }
    if (el.dataset.rclick && kind !== 'ListBox') {
      el.addEventListener('contextmenu', e => {
        e.preventDefault();
        const sh = (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
        const r = el.getBoundingClientRect();
        sendEvent(el.dataset.rclick, { __button: 2, __shift: sh, __x: Math.round((e.clientX - r.left) * 0.75), __y: Math.round((e.clientY - r.top) * 0.75) });
      });
    }
    if (el.dataset.mouseup) {
      el.addEventListener('mouseup', e => {
        const btn = e.button === 2 ? 2 : (e.button === 1 ? 4 : 1);
        const sh = (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
        const r = el.getBoundingClientRect();
        sendEvent(el.dataset.mouseup, { __button: btn, __shift: sh, __x: Math.round((e.clientX - r.left) * 0.75), __y: Math.round((e.clientY - r.top) * 0.75) });
      });
    }
    if (el.dataset.mousedown) {
      el.addEventListener('mousedown', e => {
        const btn = e.button === 2 ? 2 : (e.button === 1 ? 4 : 1);
        const sh = (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
        const r = el.getBoundingClientRect();
        sendEvent(el.dataset.mousedown, { __button: btn, __shift: sh, __x: Math.round((e.clientX - r.left) * 0.75), __y: Math.round((e.clientY - r.top) * 0.75) });
      });
    }
    if (el.dataset.exit) {
      keyTarget.addEventListener('blur', () => sendEvent(el.dataset.exit));
    }
    if (el.dataset.enter) {
      keyTarget.addEventListener('focus', () => sendEvent(el.dataset.enter));
    }
    if (el.dataset.afterupdate) {
      keyTarget.addEventListener('change', () => sendEvent(el.dataset.afterupdate));
    }
    if (el.dataset.beforeupdate) {
      keyTarget.addEventListener('change', () => sendEvent(el.dataset.beforeupdate));
    }
  }

  // Enter（Default ボタンがあれば押す・textarea 以外） / Esc（Cancel ボタンまたは CLOSE）
  document.addEventListener('keydown', e => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') {
      if (activeCmb) { closeCmbPop(); return; }
      const cancelBtn = document.querySelector('[data-cancel="1"]');
      if (cancelBtn && cancelBtn.dataset.click && !cancelBtn.disabled && cancelBtn.offsetParent !== null) sendEvent(cancelBtn.dataset.click);
      else post('TURBO:' + nonce + ':CLOSE');
    } else if (e.key === 'Enter' && (!e.target || e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON')) {
      const defBtn = document.querySelector('[data-default="1"]');
      if (defBtn && defBtn.dataset.click && !defBtn.disabled && defBtn.offsetParent !== null) {
        e.preventDefault();
        sendEvent(defBtn.dataset.click);
      }
    }
  });

  // テスト・検査用フック（CDP から状態確認・レイアウト検証・操作が可能）
  window.__turboState = () => Object.fromEntries(collectState());
  window.__turboSend = sendEvent;
  window.__turboAudit = () => {
    const vw = window.innerWidth, vh = window.innerHeight;
    const isVis = (el) => {
      let cur = el;
      while (cur && cur !== document.body) {
        const cs = getComputedStyle(cur);
        if (cs.display === 'none' || cs.visibility === 'hidden') return false;
        cur = cur.parentElement;
      }
      return true;
    };
    const parseRgb = (s) => {
      const m = String(s || '').match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([0-9.]+))?\)/);
      if (!m) return null;
      return [Number(m[1]), Number(m[2]), Number(m[3]), m[4] === undefined ? 1 : Number(m[4])];
    };
    const lum = (rgb) => {
      const ch = (v) => { const x = v / 255; return x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); };
      return 0.2126 * ch(rgb[0]) + 0.7152 * ch(rgb[1]) + 0.0722 * ch(rgb[2]);
    };
    const effBg = (el) => {
      let cur = el;
      while (cur) {
        const cs = getComputedStyle(cur);
        const c = parseRgb(cs.backgroundColor);
        if (c && c[3] > 0.1) return c;
        const bi = cs.backgroundImage || '';
        if (bi && bi !== 'none') {
          const matches = bi.match(/rgba?\([^)]+\)/g);
          if (matches && matches.length) {
            let sr = 0, sg = 0, sb = 0, cnt = 0;
            for (const m of matches) {
              const gc = parseRgb(m);
              if (gc && gc[3] > 0.1) { sr += gc[0]; sg += gc[1]; sb += gc[2]; cnt++; }
            }
            if (cnt > 0) return [Math.round(sr / cnt), Math.round(sg / cnt), Math.round(sb / cnt), 1];
          }
        }
        cur = cur.parentElement;
      }
      return [240, 240, 240, 1];
    };
    const contrast = (c1, c2) => {
      const l1 = lum(c1), l2 = lum(c2);
      return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
    };

    const clipped = [];
    const text_clipped = [];
    const low_contrast = [];
    const byParent = new Map();
    const btns = [];
    const accels = new Map();

    for (const el of document.querySelectorAll('.tb-form > [data-ctl]')) {
      if (!isVis(el)) continue;
      if (el.dataset.kind === 'Label' && !el.textContent.trim()) continue;
      const r = el.getBoundingClientRect();
      if (r.width <= 0 || r.height <= 0) continue;
      if (r.left < -2 || r.top < -2 || r.right > vw + 3 || r.bottom > vh + 3) {
        clipped.push({
          name: el.dataset.ctl,
          rect: [Math.round(r.left), Math.round(r.top), Math.round(r.right), Math.round(r.bottom)],
        });
      }
    }

    for (const el of document.querySelectorAll('[data-ctl]')) {
      if (!isVis(el)) continue;
      const kind = el.dataset.kind || '';
      const r = el.getBoundingClientRect();
      if (r.width <= 0 || r.height <= 0) continue;
      const par = el.parentElement;
      if (!byParent.has(par)) byParent.set(par, []);
      byParent.get(par).push({ name: el.dataset.ctl, kind, r });

      if (kind === 'CommandButton') {
        btns.push({ name: el.dataset.ctl, top: r.top, h: Math.round(r.height), cy: r.top + r.height / 2 });
        const acc = (el.getAttribute('accesskey') || el.dataset.accel || '').toUpperCase();
        if (acc) {
          if (!accels.has(acc)) accels.set(acc, []);
          accels.get(acc).push(el.dataset.ctl);
        }
      }
      if (kind === 'Label' || kind === 'CommandButton' || kind === 'ToggleButton' || kind === 'CheckBox' || kind === 'OptionButton') {
        const txt = (el.textContent || '').trim();
        if (txt) {
          if (el.scrollWidth > el.clientWidth + 2 || el.scrollHeight > el.clientHeight + 3) {
            text_clipped.push({
              name: el.dataset.ctl,
              text: txt.slice(0, 20),
              sw: el.scrollWidth, cw: el.clientWidth,
              sh: el.scrollHeight, ch: el.clientHeight,
            });
          }
          if (!el.disabled && el.getAttribute('aria-disabled') !== 'true') {
            const fg = parseRgb(getComputedStyle(el).color);
            const bg = effBg(el);
            if (fg && bg) {
              const cr = contrast(fg, bg);
              if (cr < 4.5) {
                low_contrast.push({ name: el.dataset.ctl, ratio: Math.round(cr * 100) / 100 });
              }
            }
          }
        }
      }
    }

    // タブ見出し・ListBox 選択行のコントラスト監査（白飛び・同色化の自動検出）
    for (const tabEl of document.querySelectorAll('.tb-mp-tab, .tb-ts-tab')) {
      if (!isVis(tabEl)) continue;
      const txt = (tabEl.textContent || '').trim();
      if (!txt) continue;
      const fg = parseRgb(getComputedStyle(tabEl).color);
      const bg = effBg(tabEl);
      if (fg && bg) {
        const cr = contrast(fg, bg);
        if (cr < 4.5) {
          const par = tabEl.closest('[data-ctl]');
          low_contrast.push({ name: (par ? par.dataset.ctl : 'tab') + ':' + txt, ratio: Math.round(cr * 100) / 100 });
        }
      }
    }
    for (const selRow of document.querySelectorAll('.tb-lb-row.sel')) {
      if (!isVis(selRow)) continue;
      const fg = parseRgb(getComputedStyle(selRow).color);
      const bg = effBg(selRow);
      if (fg && bg) {
        const cr = contrast(fg, bg);
        if (cr < 4.5) {
          const par = selRow.closest('[data-ctl]');
          low_contrast.push({ name: (par ? par.dataset.ctl : 'list') + ':selected', ratio: Math.round(cr * 100) / 100 });
        }
      }
    }

    const OVERLAP_EPS = 3;
    const overlaps = [];
    for (const items of byParent.values()) {
      for (let i = 0; i < items.length; i++) {
        for (let j = i + 1; j < items.length; j++) {
          const a = items[i], b = items[j];
          const ox = Math.min(a.r.right, b.r.right) - Math.max(a.r.left, b.r.left);
          const oy = Math.min(a.r.bottom, b.r.bottom) - Math.max(a.r.top, b.r.top);
          if (ox > OVERLAP_EPS && oy > OVERLAP_EPS) {
            overlaps.push({ a: a.name, b: b.name, ox: Math.round(ox), oy: Math.round(oy) });
          }
        }
      }
    }

    const dup_accel = [];
    for (const [k, names] of accels.entries()) {
      if (names.length > 1) dup_accel.push({ key: k, names });
    }

    const btn_height_mismatch = [];
    const bands = new Map();
    for (const b of btns) {
      const band = Math.round(b.cy / 18);
      if (!bands.has(band)) bands.set(band, []);
      bands.get(band).push(b);
    }
    for (const bs of bands.values()) {
      if (bs.length < 2) continue;
      const hs = Array.from(new Set(bs.map(x => x.h))).sort((x, y) => x - y);
      if (hs.length > 1 && hs[hs.length - 1] - hs[0] >= 3) {
        btn_height_mismatch.push({ heights: hs, names: bs.map(x => x.name) });
      }
    }

    const ae = document.activeElement;
    const focused = ae ? { tag: ae.tagName, ctl: ae.dataset ? (ae.dataset.ctl || '') : '', kind: ae.dataset ? (ae.dataset.kind || '') : '' } : null;

    return {
      innerW: vw, innerH: vh, dpr: window.devicePixelRatio,
      scrollTop: document.documentElement.scrollTop + document.body.scrollTop,
      clipped,
      overlaps,
      text_clipped,
      low_contrast,
      has_cancel: Boolean(document.querySelector('[data-cancel="1"]')),
      dup_accel,
      btn_height_mismatch,
      focused,
    };
  };
  if (document.body.dataset.theme && document.body.dataset.theme !== 'standard') {
    for (const el of document.querySelectorAll('.tb-btn, .tb-lbl')) {
      if (el.style.background && !el.style.color) {
        el.dataset.dynBg = '1';
        autoContrast(el, el.style.background);
      } else if (el.style.color) {
        el.dataset.dynFg = '1';
      }
    }
  }
  window.__turboReady = true;

  // 同期 READY 通知（ビューポート実寸を添えて送り、表示前に DPI/TextScaleFactor を完全一致させる）
  if (nonce && hasWv2) {
    post('TURBO:' + nonce + ':READY\t' + window.innerWidth + '\t' + window.innerHeight + '\t' + window.devicePixelRatio);
  }
})();
</script>'''


def _ctl_style(c):
    kind = c.get('type') or 'Label'
    st = [
        f"left:{_px(c.get('left'))}px",
        f"top:{_px(c.get('top'))}px",
        f"width:{max(6, _px(c.get('width')))}px",
        f"height:{max(6, _px(c.get('height')))}px",
    ]
    fs = c.get('font_size')
    if fs:
        st.append(f"font-size:{max(9, round(float(fs) * PT_TO_PX))}px")
    if c.get('bold'):
        st.append('font-weight:700')
    if c.get('italic'):
        st.append('font-style:italic')
    if c.get('fore_color') and kind not in ('MultiPage', 'TabStrip', 'Frame'):
        st.append(f"color:{c['fore_color']}")
    bc = c.get('back_color')
    bsys = c.get('back_sys', True)
    if kind == 'Label':
        ta = c.get('text_align')
        if ta == 2:
            st.append('justify-content:center;text-align:center')
        elif ta == 3:
            st.append('justify-content:flex-end;text-align:right')
        if c.get('back_style') == 1 and bc and not bsys:
            st.append(f'background:{bc}')
        if c.get('border_style') == 1 or c.get('special_effect') in (1, 2, 3, 6):
            st.append('border:1px solid #8a8a8a;padding:0 3px')
    elif kind == 'TextBox':
        ta = c.get('text_align')
        if ta == 2:
            st.append('text-align:center')
        elif ta == 3:
            st.append('text-align:right')
        if bc and not bsys:
            st.append(f'background:{bc}')
    elif kind in ('CommandButton', 'ToggleButton'):
        if bc and not bsys:
            st.append(f'background:{bc}')
    elif kind in ('ListBox', 'ComboBox', 'Frame'):
        if bc and not bsys:
            st.append(f'background:{bc}')
    elif kind == 'MultiPage':
        if bc and not bsys:
            st.append(f'background:{bc}')
    if c.get('visible') is False:
        st.append('display:none')
    if c.get('enabled') is False and kind in ('ListBox', 'SpinButton', 'CheckBox', 'OptionButton', 'Frame', 'ComboBox'):
        st.append('opacity:0.55;pointer-events:none')
    return ';'.join(st)


def build_turbo_html(title, info, controls, event_meta, theme=None):
    """WebView2 専用・100% 等倍のクリーン HTML を生成する"""
    w = max(120, _px(info.get('inside_width') or info.get('width') or 300))
    h = max(60, _px(info.get('inside_height') or info.get('height') or 200))
    bg = info.get('back_color') or '#f0f0f0'
    t_key = (theme or 'standard').strip().lower()
    if t_key not in _TURBO_THEMES:
        t_key = 'standard'
    t_css = _TURBO_THEMES[t_key]['css']

    children_of = {}
    top_level = []
    container_names = set()
    for c in controls:
        t = c.get('type')
        if t == 'Frame':
            container_names.add(c['name'])
        elif t == 'MultiPage':
            for pg in (c.get('pages') or []):
                container_names.add(pg['name'])
    for c in controls:
        par = c.get('parent')
        if par in container_names:
            children_of.setdefault(par, []).append(c)
        else:
            top_level.append(c)

    def _ev_attrs(name):
        meta = event_meta.get(name.lower(), {})
        a = []
        if meta.get('click'):
            a.append(f'data-click="{_esc(meta["click"])}"')
        if meta.get('change'):
            a.append(f'data-change="{_esc(meta["change"])}"')
        if meta.get('dbl'):
            a.append(f'data-dbl="{_esc(meta["dbl"])}"')
        if meta.get('keydown'):
            kd = f'data-keydown="{_esc(meta["keydown_keys"])}" data-keydownev="{_esc(meta["keydown"])}"'
            if meta.get('keydown_arrow'):
                kd += f' data-keydown-arrow="{_esc(meta["keydown_arrow"])}"'
            a.append(kd)
        if meta.get('keypress'):
            a.append(f'data-keypress="1" data-keypressev="{_esc(meta["keypress"])}"')
        if meta.get('spinup'):
            a.append(f'data-spinup="{_esc(meta["spinup"])}"')
        if meta.get('spindown'):
            a.append(f'data-spindown="{_esc(meta["spindown"])}"')
        if meta.get('rclick'):
            a.append(f'data-rclick="{_esc(meta["rclick"])}"')
        if meta.get('mouseup'):
            a.append(f'data-mouseup="{_esc(meta["mouseup"])}"')
        if meta.get('mousedown'):
            a.append(f'data-mousedown="{_esc(meta["mousedown"])}"')
        if meta.get('drop'):
            a.append(f'data-drop="{_esc(meta["drop"])}"')
        if meta.get('exit'):
            a.append(f'data-exit="{_esc(meta["exit"])}"')
        if meta.get('enter'):
            a.append(f'data-enter="{_esc(meta["enter"])}"')
        if meta.get('beforeupdate'):
            a.append(f'data-beforeupdate="{_esc(meta["beforeupdate"])}"')
        if meta.get('afterupdate'):
            a.append(f'data-afterupdate="{_esc(meta["afterupdate"])}"')
        return (' ' + ' '.join(a)) if a else ''

    def _render_ctl(c):
        name = c['name']
        kind = c.get('type') or 'Label'
        style = _ctl_style(c)
        ev = _ev_attrs(name)
        dis = ' disabled' if c.get('enabled') is False else ''
        ro = ' readonly' if c.get('locked') is True else ''
        acc = str(c.get('accel') or '').strip()[:1]
        ak = f' accesskey="{_esc(acc.lower())}"' if acc else ''

        if kind == 'CommandButton':
            cn = ' data-cancel="1"' if c.get('cancel') else ''
            df = ' data-default="1"' if c.get('default') and not c.get('cancel') else ''
            cls = 'tb-ctl tb-btn default-btn' if df else 'tb-ctl tb-btn'
            cap = _esc(c.get('caption') or '', quote=False)
            return f'<button type="button" class="{cls}" data-ctl="{_esc(name)}" data-kind="CommandButton"{ev}{cn}{df}{ak}{dis} style="{style}">{cap}</button>'
        if kind == 'ToggleButton':
            on = 'true' if c.get('value') in (True, 1, -1, '1', 'True') else 'false'
            cap = _esc(c.get('caption') or '', quote=False)
            return f'<button type="button" class="tb-ctl tb-btn tb-tgl" aria-pressed="{on}" data-ctl="{_esc(name)}" data-kind="ToggleButton"{ev}{ak}{dis} style="{style}">{cap}</button>'
        if kind == 'Label':
            cap_raw = str(c.get('caption') or '')
            ml_cls = ' multiline' if ('\n' in cap_raw or float(c.get('height') or 0) >= 26) else ''
            cap = _esc(cap_raw, quote=False)
            return f'<div class="tb-ctl tb-lbl{ml_cls}" data-ctl="{_esc(name)}" data-kind="Label"{ev} style="{style}">{cap}</div>'
        if kind == 'TextBox':
            val = _esc(c.get('value') or '')
            if c.get('multiline'):
                return f'<textarea class="tb-ctl tb-txt" data-ctl="{_esc(name)}" data-kind="TextBox"{ev}{dis}{ro} style="{style}">{_esc(c.get("value") or "", False)}</textarea>'
            tp = 'password' if c.get('password_char') else 'text'
            return f'<input type="{tp}" class="tb-ctl tb-txt" data-ctl="{_esc(name)}" data-kind="TextBox" value="{val}"{ev}{dis}{ro} style="{style}">'
        if kind == 'ListBox':
            cw = _parse_col_widths_px(c.get('column_widths'))
            cwa = f' data-colwidths="{_esc(cw)}"' if cw else ''
            lb_dis = ' aria-disabled="true"' if c.get('enabled') is False else ''
            lb_ti = '-1' if c.get('enabled') is False else '0'
            return f'<div class="tb-ctl tb-lb" tabindex="{lb_ti}" role="listbox" data-ctl="{_esc(name)}" data-kind="ListBox" data-idx="-1" data-val=""{cwa}{lb_dis}{ev} style="{style}"></div>'
        if kind == 'ComboBox':
            if c.get('style') == 2:
                return f'<select class="tb-ctl tb-cmb" data-ctl="{_esc(name)}" data-kind="ComboBox"{ev}{dis} style="{style}"></select>'
            val = _esc(c.get('value') or '')
            return (
                f'<div class="tb-ctl tb-cmb-edit" data-ctl="{_esc(name)}" data-kind="ComboBox" data-idx="-1"{ev} style="{style}">'
                f'<input type="text" class="tb-cmb-inp" value="{val}"{dis}{ro}>'
                f'<button type="button" class="tb-cmb-arrow" tabindex="-1"{dis}>▼</button></div>'
            )
        if kind == 'CheckBox':
            chk = ' checked' if c.get('value') in (True, 1, -1, '1', 'True') else ''
            cap = _esc(c.get('caption') or '', quote=False)
            return f'<label class="tb-ctl tb-chk" data-ctl="{_esc(name)}" data-kind="CheckBox"{ev}{ak} style="{style}"><input type="checkbox"{chk}{dis}><span>{cap}</span></label>'
        if kind == 'OptionButton':
            grp = c.get('group_name') or c.get('parent') or 'opt'
            chk = ' checked' if c.get('value') in (True, 1, -1, '1', 'True') else ''
            cap = _esc(c.get('caption') or '', quote=False)
            return f'<label class="tb-ctl tb-opt" data-ctl="{_esc(name)}" data-kind="OptionButton" data-group="{_esc(grp)}"{ev}{ak} style="{style}"><input type="radio" name="{_esc(grp)}"{chk}{dis}><span>{cap}</span></label>'
        if kind == 'SpinButton':
            horiz = float(c.get('width') or 0) > float(c.get('height') or 0)
            cls = 'tb-ctl tb-spin horiz' if horiz else 'tb-ctl tb-spin'
            mn = c.get('min') if c.get('min') is not None else 0
            mx = c.get('max') if c.get('max') is not None else 100
            sc = c.get('small_change') if c.get('small_change') is not None else 1
            vl = c.get('value') if c.get('value') is not None else 0
            b1, b2 = ('◀', '▶') if horiz else ('▲', '▼')
            s1, s2 = ('dn', 'up') if horiz else ('up', 'dn')
            return (
                f'<div class="{cls}" data-ctl="{_esc(name)}" data-kind="SpinButton" data-val="{vl}" '
                f'data-min="{mn}" data-max="{mx}" data-step="{sc}"{ev} style="{style}">'
                f'<button type="button" data-spin="{s1}" tabindex="-1"{dis}>{b1}</button>'
                f'<button type="button" data-spin="{s2}" tabindex="-1"{dis}>{b2}</button></div>'
            )
        if kind == 'Frame':
            # <fieldset>/<legend> は子要素の絶対座標原点をずらすため、座標原点が完全一致する div + span にする
            cap = _esc(c.get('caption') or '', quote=False)
            cap_html = f'<span class="tb-frm-cap">{cap}</span>' if cap else ''
            inner = '\n'.join(_render_ctl(ch) for ch in children_of.get(name, []))
            return f'<div class="tb-ctl tb-frm" data-ctl="{_esc(name)}" data-kind="Frame" style="{style}">{cap_html}{inner}</div>'
        if kind == 'MultiPage':
            pages = c.get('pages') or [{'name': 'Page1', 'caption': 'Page1'}]
            # MSForms MultiPage のタブ非表示は Style == 2 (fmTabStyleNone)
            notabs = (c.get('style') == 2 or c.get('tab_style') == 2)
            try:
                init_p = max(0, int(c.get('value') or 0))
            except Exception:
                init_p = 0
            if init_p >= len(pages):
                init_p = 0
            cls = 'tb-ctl tb-mp notabs' if notabs else 'tb-ctl tb-mp'
            tabs_html = ''
            if not notabs:
                tbs = ''.join(
                    f'<button type="button" class="tb-mp-tab{" active" if i == init_p else ""}">{_esc(pg.get("caption") or pg["name"], False)}</button>'
                    for i, pg in enumerate(pages)
                )
                tabs_html = f'<div class="tb-mp-tabs">{tbs}</div>'
            pgs_html = ''
            for i, pg in enumerate(pages):
                inner = '\n'.join(_render_ctl(ch) for ch in children_of.get(pg['name'], []))
                pgs_html += f'<div class="tb-mp-page{" active" if i == init_p else ""}" data-page="{i}">{inner}</div>'
            return f'<div class="{cls}" data-ctl="{_esc(name)}" data-kind="MultiPage" data-page="{init_p}"{ev} style="{style}">{tabs_html}<div class="tb-mp-body">{pgs_html}</div></div>'
        if kind == 'TabStrip':
            tabs = c.get('tabs') or c.get('pages') or [{'caption': 'Tab1'}]
            try:
                init_p = max(0, int(c.get('value') or 0))
            except Exception:
                init_p = 0
            tbs = ''.join(
                f'<button type="button" class="tb-ts-tab{" active" if i == init_p else ""}">{_esc(tb.get("caption") or tb.get("name") or f"Tab{i+1}", False)}</button>'
                for i, tb in enumerate(tabs)
            )
            return f'<div class="tb-ctl tb-ts" data-ctl="{_esc(name)}" data-kind="TabStrip" data-page="{init_p}"{ev} style="{style}"><div class="tb-ts-bar">{tbs}</div></div>'
        return ''

    body_html = '\n'.join(filter(None, (_render_ctl(c) for c in top_level)))
    css = _TURBO_CSS.replace('@BG@', bg).replace('@W@', str(w)).replace('@H@', str(h))
    if t_css:
        css = css.replace('</style>', f'/* テーマ: {t_key} */\n{t_css}\n</style>')
    theme_attr = f' data-theme="{_esc(t_key)}"' if t_key != 'standard' else ''
    form_dbl = event_meta.get('__form__', {}).get('dbl')
    form_attr = f' data-dbl="{_esc(form_dbl)}"' if form_dbl else ''
    return (
        '<!DOCTYPE html>\n<html lang="ja">\n<head>\n<meta charset="UTF-8">\n'
        f'<title>{_esc(title, False)}</title>\n{css}\n</head>\n'
        f'<body data-width="{w}" data-height="{h}"{theme_attr}>\n'
        f'<div class="tb-form"{form_attr}>\n{body_html}\n</div>\n{_TURBO_JS}\n</body>\n</html>\n'
    ), w, h


# ============================================================
#  VBA コード変換器（WebView2 統一イベントモデル）
# ============================================================

_PROP_NAMES = ('Caption', 'Tag', 'Enabled', 'Visible', 'Locked', 'BackColor', 'ForeColor',
               'Left', 'Top', 'Width', 'Height', 'Font.Bold', 'Font.Italic', 'Font.Size', 'Font.Name')
_PROP_RX = r'(Caption|Tag|Enabled|Visible|Locked|BackColor|ForeColor|Left|Top|Width|Height|Font\s*\.\s*(?:Bold|Italic|Size|Name))'
_DYN_PROP_RX = rf'(Value|Text|{_PROP_RX})'


def _norm_prop(raw):
    low = re.sub(r'\s+', '', raw).lower()
    for p in _PROP_NAMES:
        if p.lower() == low:
            return p
    return raw


def _replace_msforms_consts(expr):
    return _MSFORMS_CONST_RX.sub(lambda m: _MSFORMS_CONSTS[m.group(0).lower()], expr)


def _translate_stmt(stmt, ctx):
    """単一 VBA ステートメント（文字列・コメント退避済み）を VBA ターボ形式へ変換"""
    lead = stmt[:len(stmt) - len(stmt.lstrip())]
    s = stmt.strip()
    if not s:
        return stmt

    form_pre = rf'(?:Me|{re.escape(ctx["form"])})'

    # 0. 単一行 If cond Then stmt (Else stmt)（コロン連結の途中に現れた単一行 If も確実に変換する）
    m_if_sub = re.match(r'^If\s+(.+?)\s+Then\s+(.+)$', s, re.I)
    if m_if_sub and not re.search(r'(?i)\bThen\s*$', s):
        cond_t = _translate_expr(m_if_sub.group(1), ctx)
        rest_if = m_if_sub.group(2)
        m_else_sub = re.split(r'(?i)(\s+Else\s+)', rest_if, maxsplit=1)
        if len(m_else_sub) == 3:
            b1 = _translate_stmt(m_else_sub[0].strip(), ctx).strip()
            b2 = _translate_stmt(m_else_sub[2].strip(), ctx).strip()
            if b1.startswith("'"):
                b1 = ''
            if b2.startswith("'"):
                b2 = ''
            if not b1 and not b2:
                return lead + "' [Turbo省略] " + s
            return lead + f'If {cond_t} Then {b1}' + (f'{m_else_sub[1]}{b2}' if b2 else '')
        b1 = _translate_stmt(rest_if.strip(), ctx).strip()
        if not b1 or b1.startswith("'"):
            return lead + "' [Turbo省略] " + s
        return lead + f'If {cond_t} Then {b1}'

    # 1. Unload Me / Me.Hide / Me.Repaint / Me.Show / 他フォーム.Show
    if re.fullmatch(rf'(?i)Unload\s+{form_pre}', s):
        return lead + 'TB_閉じる = True: If Not TB_初期化中 Then TurboWV2.窓を即隠す'
    if re.fullmatch(rf'(?i){form_pre}\s*\.\s*Hide', s):
        return lead + 'TB_隠すのみ = True: TB_閉じる = True: If Not TB_初期化中 Then TurboWV2.窓を即隠す'
    if re.fullmatch(rf'(?i){form_pre}\s*\.\s*Repaint', s):
        return lead + 'DoEvents'
    if re.match(rf'(?i)^{form_pre}\s*\.\s*Show\b', s):
        return lead + "' [Turbo] 入口マクロで表示"

    # 子フォームの .Show / Unload 呼び出し置換
    if ctx.get('child_forms'):
        for cfn_low, cinfo in ctx['child_forms'].items():
            if re.match(rf'(?i)^{re.escape(cinfo["name"])}\s*\.\s*Show\b', s):
                ctx['used_children'].add(cinfo['name'])
                return lead + f'{cinfo["module"]}.{cinfo["macro"]}'
            if re.fullmatch(rf'(?i)Unload\s+{re.escape(cinfo["name"])}', s):
                return lead + f"' [Turbo] {cinfo['name']} は閉じた時点で解放済み"

    # 2. Me.Caption / Me.Width / Me.Height / Me.InsideWidth / Me.InsideHeight / Me.Left / Me.Top 代入
    m_fprop = re.match(rf'(?i)^{form_pre}\s*\.\s*(Caption|Width|Height|InsideWidth|InsideHeight|Left|Top|StartUpPosition)\s*=\s*(.+)$', s)
    if m_fprop:
        fp = m_fprop.group(1).lower()
        rhs = _translate_expr(m_fprop.group(2), ctx)
        if fp == 'caption':
            return lead + f'TB_性質書く "__caption", CStr({rhs})'
        if fp in ('width', 'insidewidth'):
            dw = round(float(ctx['width']) - float(ctx['inside_width']), 2)
            if fp == 'width':
                return lead + f'TB_窓幅設定 CDbl({rhs}), {dw}'
            return lead + f'TB_窓幅設定 CDbl({rhs}) + {dw}, {dw}'
        if fp in ('height', 'insideheight'):
            dh = round(float(ctx['height']) - float(ctx['inside_height']), 2)
            if fp == 'height':
                return lead + f'TB_窓高設定 CDbl({rhs}), {dh}'
            return lead + f'TB_窓高設定 CDbl({rhs}) + {dh}, {dh}'
        return lead + f"' [Turbo] フォーム位置 ({m_fprop.group(1)}) は親 Excel 中央に自動配置"

    # 3. Set var = Me.Controls(expr) （コントロール変数エイリアス: F_Calendar の Set btn = Me.Controls("btnDate" & i) 等）
    m_set_ctl = re.match(rf'(?i)^Set\s+(\w+)\s*=\s*(?:{form_pre}\s*\.\s*)?Controls\s*\((.+)\)\s*$', s)
    if m_set_ctl:
        vname = m_set_ctl.group(1)
        ex = _translate_expr(m_set_ctl.group(2).strip(), ctx)
        ctx['aliases'].add(vname.lower())
        return lead + f'{vname} = CStr({ex})'

    # 4. Me.Controls(expr).Prop / .SetFocus または エイリアス変数.Prop / .SetFocus（ネスト括弧・Value / Text 対応）
    m_dyn_hd = re.match(rf'(?i)^(?:{form_pre}\s*\.\s*)?Controls\s*\(', s)
    if m_dyn_hd:
        op = m_dyn_hd.end() - 1
        cp = _paren_end(s, op)
        if cp > op:
            after_c = s[cp + 1:]
            if re.fullmatch(r'(?i)\s*\.\s*SetFocus\s*', after_c):
                nm_ex = _translate_expr(s[op + 1:cp].strip(), ctx)
                return lead + f'TB_差分("__focus") = CStr({nm_ex})'
            m_dp = re.match(rf'(?i)^\s*\.\s*{_DYN_PROP_RX}\s*=\s*(.+)$', after_c)
            if m_dp:
                nm_ex = _translate_expr(s[op + 1:cp].strip(), ctx)
                pn = _norm_prop(m_dp.group(1))
                rhs = _translate_expr(m_dp.group(3).strip(), ctx)
                return lead + _emit_dyn_prop_write(f'CStr({nm_ex})', pn, rhs)

    m_al_sf = re.match(r'(?i)^(\w+)\s*\.\s*SetFocus\s*$', s)
    if m_al_sf and m_al_sf.group(1).lower() in ctx['aliases']:
        return lead + f'TB_差分("__focus") = CStr({m_al_sf.group(1)})'

    m_al = re.match(rf'(?i)^(\w+)\s*\.\s*{_DYN_PROP_RX}\s*=\s*(.+)$', s)
    if m_al and m_al.group(1).lower() in ctx['aliases']:
        vname = m_al.group(1)
        pn = _norm_prop(m_al.group(2))
        rhs = _translate_expr(m_al.group(4).strip(), ctx)
        return lead + _emit_dyn_prop_write(f'CStr({vname})', pn, rhs)

    # Dim x As MSForms.xxx → Dim x As Variant（エイリアス文字列もオブジェクトも受けられるよう Variant にする）
    if re.match(r'(?i)^(?:Dim|Private|Public|Static)\b', s):
        s = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', s)
        return lead + _replace_msforms_consts(s)

    # 5. コントロール先頭の文（代入・メソッド呼び出し）
    names_alt = ctx['names_alt']
    if names_alt:
        m_ctl = re.match(rf'(?i)^(?:{form_pre}\s*\.\s*)?({names_alt})\b(.*)$', s)
        if m_ctl:
            name = ctx['canon'][m_ctl.group(1).lower()]
            kind = ctx['kinds'][name]
            rest = m_ctl.group(2).strip()

            if re.fullmatch(r'(?i)\.\s*SetFocus', rest):
                return lead + f'TB_差分("__focus") = "{name}"'

            m_ime = re.match(r'(?i)^\.\s*IMEMode\s*=\s*(.+)$', rest)
            if m_ime:
                rhs = _translate_expr(m_ime.group(1), ctx)
                return lead + f'TB_差分("__ime") = TB_IME文字({rhs})'

            m_sel = re.match(r'(?i)^\.\s*(SelStart|SelLength)\s*=\s*(.+)$', rest)
            if m_sel:
                rhs = _translate_expr(m_sel.group(2), ctx)
                k = '__selstart' if m_sel.group(1).lower() == 'selstart' else '__sellength'
                return lead + f'TB_差分("__sel") = "{name}": TB_差分("{k}") = CStr({rhs})'

            if re.match(r'(?i)^\.\s*(CurLine|SelText)\s*=', rest):
                return lead + f"' [Turbo省略] {s}"

            # MultiPage / TabStrip の Pages / Tabs コレクション操作
            if kind in ('MultiPage', 'TabStrip'):
                m_tclr = re.fullmatch(r'(?i)\.\s*(?:Tabs|Pages)\s*\.\s*Clear', rest)
                if m_tclr:
                    ctx['use_pages'].add(name)
                    return lead + f'{name}_頁名 = Array(): {name}_頁題 = Array(): TB_差分("{name}.__tabs") = {name}_頁題'
                m_tadd = re.match(r'(?i)^\.\s*(?:Tabs|Pages)\s*\.\s*Add\b\s*(.*)$', rest)
                if m_tadd:
                    ctx['use_pages'].add(name)
                    raw_a = m_tadd.group(1).strip()
                    if raw_a.startswith('(') and _paren_end(raw_a, 0) == len(raw_a) - 1:
                        raw_a = raw_a[1:-1]
                    args = [x.strip() for x in _split_top_sep(raw_a, ',') if x.strip()]
                    nm_a = _translate_expr(args[0], ctx) if args else '""'
                    cp_a = _translate_expr(args[1], ctx) if len(args) >= 2 else nm_a
                    return lead + f'TB_頁を足す {name}_頁名, {name}_頁題, CStr({nm_a}), CStr({cp_a}): TB_差分("{name}.__tabs") = {name}_頁題'
                m_tcap = re.match(r'(?i)^\.\s*(?:Tabs|Pages)\s*\((.+)\)\s*\.\s*Caption\s*=\s*(.+)$', rest)
                if m_tcap:
                    ctx['use_pages'].add(name)
                    k_ex = _translate_expr(m_tcap.group(1).strip(), ctx)
                    v_ex = _translate_expr(m_tcap.group(2).strip(), ctx)
                    return lead + f'TB_頁題書く {name}_頁名, {name}_頁題, {k_ex}, CStr({v_ex}): TB_差分("{name}.__tabs") = {name}_頁題'

            # ListBox / ComboBox 専用メソッド
            if kind in ('ListBox', 'ComboBox'):
                if re.fullmatch(r'(?i)\.\s*Clear', rest):
                    return lead + f'{name}_並び = Array(): {name}_選び = -1: TB_差分("{name}.__list") = Array(): TB_差分("{name}.__idx") = "-1"'
                m_add = re.match(r'(?i)^\.\s*AddItem\s+(.+)$', rest)
                if m_add:
                    raw_arg = m_add.group(1).strip()
                    if raw_arg.startswith('(') and _paren_end(raw_arg, 0) == len(raw_arg) - 1:
                        raw_arg = raw_arg[1:-1]
                    add_parts = _split_top_sep(raw_arg, ',')
                    arg0 = _translate_expr(add_parts[0].strip(), ctx)
                    if len(add_parts) >= 2 and add_parts[1].strip():
                        arg1 = _translate_expr(add_parts[1].strip(), ctx)
                        return lead + f'{name}_並び = TB_足す({name}_並び, {arg0}, {arg1}): TB_差分("{name}.__list") = {name}_並び'
                    return lead + f'{name}_並び = TB_足す({name}_並び, {arg0}): TB_差分("{name}.__list") = {name}_並び'
                m_rem = re.match(r'(?i)^\.\s*RemoveItem\s+(.+)$', rest)
                if m_rem:
                    arg = _translate_expr(m_rem.group(1), ctx)
                    return lead + f'TB_行を外す {name}_並び, {name}_選び, {arg}, "{name}"'
                m_list_head = re.match(r'(?i)^\.\s*List\s*\(', rest)
                if m_list_head:
                    open_p = m_list_head.end() - 1
                    close_p = _paren_end(rest, open_p)
                    if close_p > open_p:
                        after_p = rest[close_p + 1:].strip()
                        m_eq = re.match(r'^=\s*(.+)$', after_p)
                        if m_eq:
                            l_args = _split_top_sep(rest[open_p + 1:close_p], ',')
                            v_ex = _translate_expr(m_eq.group(1).strip(), ctx)
                            if len(l_args) == 2:
                                r_ex = _translate_expr(l_args[0].strip(), ctx)
                                c_ex = _translate_expr(l_args[1].strip(), ctx)
                                return lead + f'TB_列を置く {name}_並び, {r_ex}, {c_ex}, {v_ex}: TB_差分("{name}.__list") = {name}_並び'
                            if len(l_args) == 1:
                                r_ex = _translate_expr(l_args[0].strip(), ctx)
                                return lead + f'TB_列を置く {name}_並び, {r_ex}, 0, {v_ex}: TB_差分("{name}.__list") = {name}_並び'
                m_list_all = re.match(r'(?i)^\.\s*List\s*=\s*(.+)$', rest)
                if m_list_all:
                    rhs = _translate_expr(m_list_all.group(1).strip(), ctx)
                    return lead + f'{name}_並び = TB_配列化({rhs}): TB_差分("{name}.__list") = {name}_並び'
                m_idx = re.match(r'(?i)^\.\s*ListIndex\s*=\s*(.+)$', rest)
                if m_idx:
                    rhs = _translate_expr(m_idx.group(1), ctx)
                    return lead + f'TB_選択設定 "{name}", {name}_選び, {rhs}'
                m_seli = re.match(r'(?i)^\.\s*Selected\s*\((.+)\)\s*=\s*(.+)$', rest)
                if m_seli:
                    idx_ex = _translate_expr(m_seli.group(1), ctx)
                    val_ex = _translate_expr(m_seli.group(2), ctx)
                    return lead + f'If CBool({val_ex}) Then TB_選択設定 "{name}", {name}_選び, {idx_ex}'

            # 共通プロパティへの代入
            m_prop = re.match(rf'(?i)^\.\s*{_PROP_RX}\s*=\s*(.+)$', rest)
            if m_prop:
                pn = _norm_prop(m_prop.group(1))
                rhs = _translate_expr(m_prop.group(2), ctx)
                return lead + _emit_static_prop_write(name, pn, rhs)

            # Value / Text / 既定プロパティへの代入
            m_val = re.match(r'(?i)^(?:\.\s*(?:Value|Text))?\s*=\s*(.+)$', rest)
            if m_val:
                rhs = _translate_expr(m_val.group(1), ctx)
                if kind == 'ListBox':
                    return lead + f'TB_選択設定 "{name}", {name}_選び, TB_位置({name}_並び, CStr({rhs}))'
                if kind == 'ComboBox':
                    return lead + f'TB_値書く "{name}", CStr({rhs}): {name}_選び = TB_位置({name}_並び, CStr({rhs}))'
                if kind == 'TextBox':
                    return lead + f'TB_値書く "{name}", CStr({rhs})'
                if kind in ('CheckBox', 'ToggleButton'):
                    return lead + f'TB_値書く "{name}", IIf({rhs}, "1", "0")'
                if kind == 'OptionButton':
                    grp = ctx['groups'][name]
                    return lead + f'TB_択一書く "{grp}", "{name}", CBool({rhs})'
                if kind in ('MultiPage', 'TabStrip', 'SpinButton'):
                    if kind in ('MultiPage', 'TabStrip') and name in ctx.get('page_change_procs', ()):
                        return lead + f'TB_頁切替 "{name}", CStr({rhs})'
                    return lead + f'TB_値書く "{name}", CStr({rhs})'
                if kind == 'Label':
                    return lead + f'TB_性質書く "{name}.Caption", CStr({rhs})'

            # HTML では不要な表示補助プロパティ代入は無害化
            if re.match(r'(?i)^\.\s*(IntegralHeight|ScrollBars|ListWidth|ListRows|MultiLine|WordWrap|ColumnCount|ColumnWidths|TabStyle|Style|TextAlign|BackStyle|BorderStyle|BorderColor|SpecialEffect|EnterFieldBehavior|DropButtonStyle|PasswordChar|MultiSelect|ListStyle|MatchEntry|AutoSize|TabIndex|TabStop|ControlTipText|MousePointer)\s*=', rest):
                return lead + "' [Turbo省略] " + s

    return lead + _translate_expr(s, ctx)


def _emit_static_prop_write(name, pn, rhs):
    if pn in ('BackColor', 'ForeColor'):
        return f'TB_性質書く "{name}.{pn}", TB_色文字({rhs})'
    if pn in ('Enabled', 'Visible', 'Locked', 'Font.Bold', 'Font.Italic'):
        return f'TB_性質書く "{name}.{pn}", IIf({rhs}, "1", "0")'
    return f'TB_性質書く "{name}.{pn}", CStr({rhs})'


def _emit_dyn_prop_write(name_expr, pn, rhs):
    if pn.lower() in ('value', 'text'):
        return f'TB_動的値書く {name_expr}, ({rhs})'
    if pn in ('BackColor', 'ForeColor'):
        return f'TB_性質書く {name_expr} & ".{pn}", TB_色文字({rhs})'
    if pn in ('Enabled', 'Visible', 'Locked', 'Font.Bold', 'Font.Italic'):
        return f'TB_性質書く {name_expr} & ".{pn}", IIf({rhs}, "1", "0")'
    return f'TB_性質書く {name_expr} & ".{pn}", CStr({rhs})'


def _translate_expr(expr, ctx):
    """式の中のコントロール参照・フォーム参照・MSForms定数を VBA ターボ形式へ置換"""
    expr = _replace_msforms_consts(expr)
    form_pre = rf'(?:Me|{re.escape(ctx["form"])})'
    names_alt = ctx['names_alt']

    # 子フォームの Public 変数参照（ChildForm.VarName → TB_ChildForm.VarName）
    if ctx.get('child_forms'):
        for cinfo in ctx['child_forms'].values():
            if cinfo.get('pubs'):
                pubs_alt = '|'.join(re.escape(p) for p in sorted(cinfo['pubs'], key=len, reverse=True))
                def _rep_cpub(m, mod=cinfo['module'], cname=cinfo['name']):
                    ctx['used_children'].add(cname)
                    return f'{mod}.{m.group(1)}'
                expr = re.sub(rf'(?i)(?<![\w.]){re.escape(cinfo["name"])}\s*\.\s*({pubs_alt})\b', _rep_cpub, expr)

    if names_alt:
        # 1. List(r, c) / List(r) / Selected(i)（ネスト括弧対応）
        def _rep_list(m, arg_str, _tm):
            name = ctx['canon'][m.group(1).lower()]
            if ctx['kinds'][name] not in ('ListBox', 'ComboBox'):
                return None
            parts = _split_top_sep(arg_str, ',')
            if len(parts) == 2:
                r = _translate_expr(parts[0].strip(), ctx)
                c = _translate_expr(parts[1].strip(), ctx)
                return f'TB_列を読む({name}_並び, {r}, {c})'
            if len(parts) == 1:
                r = _translate_expr(parts[0].strip(), ctx)
                return f'TB_列を読む({name}_並び, {r}, 0)'
            return None

        def _rep_sel(m, arg_str, _tm):
            name = ctx['canon'][m.group(1).lower()]
            if ctx['kinds'][name] not in ('ListBox', 'ComboBox'):
                return None
            idx = _translate_expr(arg_str.strip(), ctx)
            return f'({name}_選び = ({idx}))'

        expr = _replace_paren_call(expr, rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*List\s*\(', _rep_list)
        expr = _replace_paren_call(expr, rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*Selected\s*\(', _rep_sel)

        # 2. MultiPage / TabStrip の Pages / Tabs 読み取り（.Count / (k).Index / (k).Caption / (k).Name・ネスト括弧対応）
        def _rep_pg_cnt(m):
            name = ctx['canon'][m.group(1).lower()]
            if ctx['kinds'][name] not in ('MultiPage', 'TabStrip'):
                return m.group(0)
            ctx['use_pages'].add(name)
            return f'TB_件数({name}_頁名)'

        def _rep_pg_prop(m, arg_str, tm):
            name = ctx['canon'][m.group(1).lower()]
            if ctx['kinds'][name] not in ('MultiPage', 'TabStrip'):
                return None
            ctx['use_pages'].add(name)
            arg = _translate_expr(arg_str.strip(), ctx)
            tail = tm.group(1).lower()
            if tail == 'index':
                return f'TB_頁番号({name}_頁名, {arg})'
            if tail == 'name':
                return f'TB_頁名読む({name}_頁名, {arg})'
            return f'TB_頁題読む({name}_頁名, {name}_頁題, {arg})'

        expr = re.sub(rf'(?i)(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*(?:Pages|Tabs)\s*\.\s*Count\b', _rep_pg_cnt, expr)
        expr = _replace_paren_call(
            expr,
            rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*(?:Pages|Tabs)\s*\(',
            _rep_pg_prop,
            tail_rx=r'\s*\.\s*(Index|Caption|Name)\b',
        )

    # 3. Me.Caption / Me.Width / Me.Height / Me.InsideWidth / Me.InsideHeight / Me.Left / Me.Top
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Caption\b', 'TB_性質読む("__caption")', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Left\b', '0', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Top\b', '0', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*InsideWidth\b', 'CDbl(Val(TB_性質読む("_form.InsideWidth")))', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*InsideHeight\b', 'CDbl(Val(TB_性質読む("_form.InsideHeight")))', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Width\b', 'CDbl(Val(TB_性質読む("_form.Width")))', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Height\b', 'CDbl(Val(TB_性質読む("_form.Height")))', expr)

    # 4. Me.Controls(expr).Prop および エイリアス変数.Prop（ネスト括弧対応・読み取り・Value/Text 対応）
    def _rep_dyn_prop(_m, arg_str, tm):
        nm_ex = _translate_expr(arg_str.strip(), ctx)
        pn = _norm_prop(tm.group(1))
        if pn.lower() in ('value', 'text'):
            return f'TB_文字(CStr({nm_ex}))'
        if pn in ('Enabled', 'Visible', 'Locked', 'Font.Bold', 'Font.Italic'):
            return f'(TB_性質読む(CStr({nm_ex}) & ".{pn}") = "1")'
        if pn in ('Left', 'Top', 'Width', 'Height', 'Font.Size'):
            return f'CDbl(Val(TB_性質読む(CStr({nm_ex}) & ".{pn}")))'
        return f'TB_性質読む(CStr({nm_ex}) & ".{pn}")'

    expr = _replace_paren_call(
        expr,
        rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?Controls\s*\(',
        _rep_dyn_prop,
        tail_rx=rf'\s*\.\s*{_DYN_PROP_RX}\b',
    )

    if ctx['aliases']:
        al_alt = '|'.join(re.escape(a) for a in sorted(ctx['aliases'], key=len, reverse=True))
        def _rep_al_prop(m):
            vname = m.group(1)
            pn = _norm_prop(m.group(2))
            if pn.lower() in ('value', 'text'):
                return f'TB_文字(CStr({vname}))'
            if pn in ('Enabled', 'Visible', 'Locked', 'Font.Bold', 'Font.Italic'):
                return f'(TB_性質読む(CStr({vname}) & ".{pn}") = "1")'
            if pn in ('Left', 'Top', 'Width', 'Height', 'Font.Size'):
                return f'CDbl(Val(TB_性質読む(CStr({vname}) & ".{pn}")))'
            return f'TB_性質読む(CStr({vname}) & ".{pn}")'
        expr = re.sub(rf'(?i)(?<![\w.])({al_alt})\s*\.\s*{_DYN_PROP_RX}\b', _rep_al_prop, expr)

    if not names_alt:
        return expr

    # 5. コントロール.プロパティ（読み取り）
    def _rep_prop(m):
        name = ctx['canon'][m.group(1).lower()]
        kind = ctx['kinds'][name]
        prop = re.sub(r'\s+', '', m.group(2) or '').lower()
        if kind in ('ListBox', 'ComboBox'):
            if prop == 'listcount':
                return f'TB_件数({name}_並び)'
            if prop == 'listindex':
                return f'{name}_選び'
            if prop == 'list':
                return f'{name}_並び'
        if prop in ('value', 'text', ''):
            if kind == 'ListBox':
                return f'TB_列を読む({name}_並び, {name}_選び, 0)'
            if kind in ('TextBox', 'ComboBox'):
                return f'TB_文字("{name}")'
            if kind in ('CheckBox', 'ToggleButton'):
                return f'(TB_文字("{name}") = "1")'
            if kind == 'OptionButton':
                return f'(TB_文字("{ctx["groups"][name]}") = "{name}")'
            if kind in ('MultiPage', 'TabStrip', 'SpinButton'):
                return f'CLng(Val(TB_文字("{name}")))'
            if kind == 'Label':
                return f'TB_性質読む("{name}.Caption")'
            return f'TB_文字("{name}")'
        if prop == 'textlength':
            return f'Len(TB_文字("{name}"))'
        if prop in ('curline', 'selstart', 'sellength', 'imemode'):
            return '0'
        if prop == 'linecount':
            return '1'
        if prop == 'seltext':
            return '""'
        pn = _norm_prop(prop)
        if pn in _PROP_NAMES:
            if pn in ('Enabled', 'Visible', 'Locked', 'Font.Bold', 'Font.Italic'):
                return f'(TB_性質読む("{name}.{pn}") = "1")'
            if pn in ('Left', 'Top', 'Width', 'Height', 'Font.Size'):
                return f'CDbl(Val(TB_性質読む("{name}.{pn}")))'
            return f'TB_性質読む("{name}.{pn}")'
        return m.group(0)

    expr = re.sub(
        rf'(?i)(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*(ListCount|ListIndex|List|Value|Text|TextLength|CurLine|LineCount|SelStart|SelLength|SelText|IMEMode|{_PROP_RX})\b',
        _rep_prop, expr
    )
    # プロパティ省略の裸のコントロール参照（例: MsgBox txtName / If chkFlag Then / Me.txtName）
    def _rep_bare(m):
        has_qual = bool(m.group(1))
        raw_nm = m.group(2)
        if not has_qual and raw_nm.lower() in ctx.get('local_vars', ()):
            return m.group(0)
        name = ctx['canon'][raw_nm.lower()]
        kind = ctx['kinds'][name]
        if kind in ('TextBox', 'ComboBox'):
            return f'TB_文字("{name}")'
        if kind in ('CheckBox', 'ToggleButton'):
            return f'(TB_文字("{name}") = "1")'
        if kind == 'OptionButton':
            return f'(TB_文字("{ctx["groups"][name]}") = "{name}")'
        if kind == 'ListBox':
            return f'TB_列を読む({name}_並び, {name}_選び, 0)'
        if kind in ('MultiPage', 'TabStrip', 'SpinButton'):
            return f'CLng(Val(TB_文字("{name}")))'
        if kind == 'Label':
            return f'TB_性質読む("{name}.Caption")'
        return m.group(0)

    expr = re.sub(
        rf'(?i)(?<![\w."])({form_pre}\s*\.\s*)?({names_alt})(?![\w."])(?!\s*:=)',
        _rep_bare, expr
    )
    return expr


def _translate_inline_if(indent, cond_raw, then_kw, rest_raw, ctx):
    """単一行 If cond Then B1 (Else B2) を安全に変換（内側 If によるダングリング Else や Then 省略時はブロック If へ展開）"""
    def _join_if_branch(seg):
        tr = [_translate_stmt(x, ctx).strip() for x in _split_top_colons(seg) if x.strip()]
        code_only = [t for t in tr if t and not t.startswith("'")]
        return ': '.join(code_only) if code_only else ''

    cond_t = _translate_expr(cond_raw, ctx)
    m_else = re.split(r'(?i)(\s+Else\s+)', rest_raw, maxsplit=1)
    if len(m_else) == 3:
        b1 = _join_if_branch(m_else[0])
        b2 = _join_if_branch(m_else[2])
        if not b1 and not b2:
            return indent + "' [Turbo省略]", False
        if not b1:
            blk = f"{indent}If {cond_t} Then\r\n{indent}Else\r\n{indent}    {b2}\r\n{indent}End If"
            return blk, True
        if b2 and re.search(r'(?i)\bIf\b.+\bThen\b', b1):
            blk = f"{indent}If {cond_t} Then\r\n{indent}    {b1}\r\n{indent}Else\r\n{indent}    {b2}\r\n{indent}End If"
            return blk, True
        return indent + f'If {cond_t}{then_kw}{b1}' + (m_else[1] + b2 if b2 else ''), False
    b1 = _join_if_branch(rest_raw)
    if not b1:
        return indent + "' [Turbo省略] If " + cond_raw.strip() + " Then " + rest_raw.strip(), False
    return indent + f'If {cond_t}{then_kw}{b1}', False


def _translate_line(raw_line, ctx):
    """論理行 1 本を文字列保護のうえで文単位に変換"""
    masked, strs = _mask_strings(raw_line)
    code, cmt = _split_code_comment(masked)
    if not code.strip():
        return raw_line

    lead = code[:len(code) - len(code.lstrip())]
    m_if1 = re.match(r'^\s*If\s+(.+?)(\s+Then\s+)(.+)$', code, re.I)
    if m_if1 and not re.search(r'(?i)\bThen\s*$', code):
        res, is_blk = _translate_inline_if(lead, m_if1.group(1), m_if1.group(2), m_if1.group(3), ctx)
        if is_blk:
            lines_blk = [_wrap_long_vba_line(_unmask_strings(l, strs)) for l in res.split('\r\n')]
            if cmt:
                lines_blk[0] = lines_blk[0] + _unmask_strings(cmt, strs)
            return '\r\n'.join(lines_blk)
        return _wrap_long_vba_line(_unmask_strings(res + cmt, strs))

    parts = _split_top_colons(code)
    if len(parts) == 1:
        res = _translate_stmt(parts[0], ctx)
        return _wrap_long_vba_line(_unmask_strings(res + cmt, strs))

    # コロン連結の途中に単一行 If が現れた場合、VBA 文法通りそれ以降のコロンはすべてその If の内部として束ねる
    if_idx = None
    for idx, p in enumerate(parts):
        if re.match(r'^\s*If\s+.+?\s+Then\s+.+$', p, re.I) and not re.search(r'(?i)\bThen\s*$', p):
            if_idx = idx
            break

    if if_idx is not None:
        pre_tr = [_translate_stmt(p, ctx).strip() for p in parts[:if_idx] if p.strip()]
        pre_code = [t for t in pre_tr if t and not t.startswith("'")]
        tail_if = ':'.join(parts[if_idx:])
        m_ti = re.match(r'^\s*If\s+(.+?)(\s+Then\s+)(.+)$', tail_if, re.I)
        if_res, is_blk = _translate_inline_if(lead, m_ti.group(1), m_ti.group(2), m_ti.group(3), ctx)
        if is_blk:
            out_lns = []
            if pre_code:
                out_lns.append(_wrap_long_vba_line(_unmask_strings(lead + ': '.join(pre_code) + cmt, strs)))
                cmt = ''
            blk_lns = [_wrap_long_vba_line(_unmask_strings(l, strs)) for l in if_res.split('\r\n')]
            if cmt:
                blk_lns[0] = blk_lns[0] + _unmask_strings(cmt, strs)
            out_lns.extend(blk_lns)
            return '\r\n'.join(out_lns)
        if_trim = if_res.strip()
        if if_trim.startswith("'"):
            res = (lead + ': '.join(pre_code)) if pre_code else (lead + if_trim)
        else:
            res = lead + ': '.join(pre_code + [if_trim])
        return _wrap_long_vba_line(_unmask_strings(res + cmt, strs))

    translated = [_translate_stmt(p, ctx).strip() for p in parts if p.strip()]
    code_only = [t for t in translated if t and not t.startswith("'")]
    omitted = [t for t in translated if t.startswith("'")]
    if code_only:
        res = lead + ': '.join(code_only)
    else:
        res = lead + (omitted[0] if omitted else '')
    return _wrap_long_vba_line(_unmask_strings(res + cmt, strs))


def _wrap_long_vba_line(line, max_bytes=820):
    """VBE の物理 1 行上限（1023 バイト）を超えないよう、文字列外の ' & ' や ', ' で安全に行継続分割する"""
    if len(line.encode('cp932', errors='replace')) <= max_bytes:
        return line
    masked, strs = _mask_strings(line)
    code, cmt = _split_code_comment(masked)
    lead = line[:len(line) - len(line.lstrip())] + '    '
    tokens = re.split(r'(\s+&\s+|,\s+|\s+\+\s+|\s+Or\s+|\s+And\s+)', code)
    if len(tokens) <= 1:
        return line
    out_lines = []
    cur = ''
    cont_count = 0
    for tok in tokens:
        piece = _unmask_strings(tok, strs)
        cand = cur + piece
        if cur and len(cand.encode('cp932', errors='replace')) > max_bytes and cont_count < 22:
            out_lines.append(cur.rstrip() + ' _')
            cur = lead + piece.lstrip()
            cont_count += 1
        else:
            cur = cand
    if cmt:
        cur += _unmask_strings(cmt, strs)
    out_lines.append(cur)
    return '\r\n'.join(out_lines)


def _expand_with_control(body, ctx):
    """With Me / With 自フォーム / With 子フォーム / With Me.ctl / With ctl / With Me.Controls(...) ブロックを安全に展開する"""
    out = []
    stack = []
    names_alt = ctx['names_alt']
    form_pre = rf'(?:Me|{re.escape(ctx["form"])})'
    child_forms = ctx.get('child_forms') or {}
    child_alt = '|'.join(re.escape(c['name']) for c in sorted(child_forms.values(), key=lambda x: len(x['name']), reverse=True))
    for ln in body:
        masked, strs = _mask_strings(ln)
        code, cmt = _split_code_comment(masked)
        s = code.strip()
        if re.fullmatch(rf'(?i)With\s+{form_pre}', s):
            stack.append('Me')
            continue
        if child_alt:
            m_wc = re.fullmatch(rf'(?i)With\s+({child_alt})', s)
            if m_wc:
                cinfo = child_forms[m_wc.group(1).lower()]
                stack.append(cinfo['name'])
                continue
        m_wf = re.match(rf'(?i)^With\s+(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*Font\s*$', s) if names_alt else None
        if m_wf:
            stack.append(ctx['canon'][m_wf.group(1).lower()] + '.Font')
            continue
        m_w = re.match(rf'(?i)^With\s+(?:{form_pre}\s*\.\s*)?({names_alt})\s*$', s) if names_alt else None
        if m_w:
            stack.append(ctx['canon'][m_w.group(1).lower()])
            continue
        m_wdyn = re.match(rf'(?i)^With\s+(?:{form_pre}\s*\.\s*)?(Controls\s*\(.+\))\s*$', s)
        if m_wdyn:
            stack.append('Me.' + _unmask_strings(m_wdyn.group(1), strs))
            continue
        if re.match(r'(?i)^With\b', s):
            stack.append(None)
            out.append(ln)
            continue
        if re.match(r'(?i)^End\s+With\b', s):
            top = stack.pop() if stack else None
            if top is None:
                out.append(ln)
            continue
        if stack and stack[-1] is not None:
            target = stack[-1]
            code = re.sub(r'(?<![0-9A-Za-z_ぁ-ゖァ-ヺー一-鿿々\)])\.([A-Za-z_ぁ-ゖァ-ヺー一-鿿々])', rf'{target}.\1', code)
            out.append(_unmask_strings(code + cmt, strs))
        else:
            out.append(ln)
    return out


def _sanitize_params(params):
    p = re.sub(r'(?i)\bByVal\s+(\w+)\s+As\s+(?:MSForms\s*\.\s*)?ReturnInteger\b', r'ByRef \1 As Integer', params)
    p = re.sub(r'(?i)\b(\w+)\s+As\s+(?:MSForms\s*\.\s*)?ReturnInteger\b', r'\1 As Integer', p)
    p = re.sub(r'(?i)\bByVal\s+(\w+)\s+As\s+(?:MSForms\s*\.\s*)?ReturnBoolean\b', r'ByRef \1 As Boolean', p)
    p = re.sub(r'(?i)\b(\w+)\s+As\s+(?:MSForms\s*\.\s*)?ReturnBoolean\b', r'\1 As Boolean', p)
    p = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', p)
    return p


def _sanitize_decl(line, as_child=False):
    masked, _ = _mask_strings(line)
    cd, _ = _split_code_comment(masked)
    if re.search(r'(?i)\bWithEvents\b|^\s*(?:Public\s+)?Event\b|^\s*Implements\b', cd):
        return f"' [Turbo省略] {line.strip()}"
    s = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', line)
    if not as_child:
        # 複数フォームを同一ブックに変換した際の Public 変数衝突を防ぐ
        s = re.sub(r'^(\s*)(?:Public|Global)\b(?!\s+(?:Const|Type|Enum|Declare)\b)', r'\1Private', s, flags=re.I)
    return _replace_msforms_consts(s)


def build_turbo_module(module_name, open_macro, dispatch_macro, html_file, form_name, info, controls, code,
                       resident=False, child_forms=None, as_child=False):
    """VBA ターボ標準モジュール（.bas 中身・CRLF）と HTML イベントメタ情報・変換後 controls を生成"""
    decls, procs, has_oe = parse_form_code(code)
    opt_compare = _extract_option_compare(code)
    procs, controls = _absorb_dynamic_controls(procs, controls)

    canon = {c['name'].lower(): c['name'] for c in controls if c.get('name')}
    procs = _specialize_control_param_procs(procs, canon)

    kinds = {c['name']: c.get('type') or 'Label' for c in controls if c.get('name')}
    groups = {c['name']: (c.get('group_name') or c.get('parent') or 'opt')
              for c in controls if c.get('name') and kinds[c['name']] == 'OptionButton'}
    lists = [c['name'] for c in controls if c.get('name') and kinds[c['name']] in ('ListBox', 'ComboBox')]

    sorted_names = sorted(canon.values(), key=len, reverse=True)
    names_alt = '|'.join(re.escape(n) for n in sorted_names)

    iw_pt = float(info.get('inside_width') or info.get('width') or 300.0)
    ih_pt = float(info.get('inside_height') or info.get('height') or 200.0)
    w_pt = float(info.get('width') or (iw_pt + 11.0))
    h_pt = float(info.get('height') or (ih_pt + 28.5))

    ctx = {
        'form': form_name,
        'canon': canon,
        'kinds': kinds,
        'groups': groups,
        'names_alt': names_alt,
        'width': w_pt,
        'height': h_pt,
        'inside_width': iw_pt,
        'inside_height': ih_pt,
        'aliases': set(),
        'use_pages': set(),
        'child_forms': {k.lower(): v for k, v in (child_forms or {}).items()},
        'used_children': set(),
    }

    event_meta = {}
    dispatch_cases = {}
    click_procs = {}
    change_procs = {}
    has_init = has_act = has_qclose = has_term = False
    kept_procs = {}

    for pname, pinfo in procs.items():
        low = pname.lower()
        if low == 'userform_initialize':
            has_init = True
        elif low == 'userform_activate':
            has_act = True
        elif low == 'userform_queryclose':
            has_qclose = True
        elif low == 'userform_terminate':
            has_term = True
        elif low == 'userform_dblclick':
            event_meta.setdefault('__form__', {})['dbl'] = pname
            dispatch_cases[low] = (pname, 'dbl')
        else:
            m_ev = re.match(r'^(.+)_(Click|Change|DblClick|KeyDown|KeyPress|SpinUp|SpinDown|MouseMove|MouseUp|MouseDown|DropButtonClick|Exit|Enter|BeforeUpdate|AfterUpdate)$', pname, re.I)
            if m_ev and m_ev.group(1).lower() in canon:
                cname = canon[m_ev.group(1).lower()]
                ev = m_ev.group(2).lower()
                if ev == 'mousemove' and _is_skippable_mousemove(pinfo['body']):
                    continue
                if ev == 'keydown' and kinds.get(cname) == 'TextBox' and _is_trivial_textarea_keydown(pinfo['body']):
                    continue
                em = event_meta.setdefault(cname.lower(), {})
                if ev == 'click':
                    em['click'] = pname
                    click_procs[cname] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev == 'change':
                    em['change'] = pname
                    change_procs[cname] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev == 'dblclick':
                    em['dbl'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'dbl')
                elif ev == 'keydown':
                    em['keydown'] = pname
                    em['keydown_keys'] = _detect_keys_in_body(pinfo['body'])
                    if kinds.get(cname) == 'ListBox':
                        em['keydown_arrow'] = _classify_listbox_arrow_keydown(pinfo['body'])
                    dispatch_cases[pname.lower()] = (pname, 'keydown')
                elif ev == 'keypress':
                    em['keypress'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'keypress')
                elif ev == 'spinup':
                    em['spinup'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev == 'spindown':
                    em['spindown'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev in ('mouseup', 'mousedown'):
                    body_txt = '\n'.join(_split_code_comment(_mask_strings(l)[0])[0] for l in pinfo['body'])
                    # If Button = 2 専用なら右クリック(contextmenu)のみに配線（左クリック時の無駄往復を防ぐ）
                    if re.search(r'(?i)\bButton\s*=\s*2\b', body_txt) and not re.search(r'(?i)\bButton\s*=\s*1\b', body_txt):
                        em['rclick'] = pname
                    else:
                        em[ev] = pname
                    dispatch_cases[pname.lower()] = (pname, 'mouse')
                elif ev == 'dropbuttonclick':
                    em['drop'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev == 'exit':
                    em['exit'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'dbl')
                elif ev == 'enter':
                    em['enter'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev == 'beforeupdate':
                    em['beforeupdate'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'dbl')
                elif ev == 'afterupdate':
                    em['afterupdate'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
        kept_procs[pname] = pinfo

    mod_vars = set()
    decl_var_rx = re.compile(r'^\s*(?:Dim|Private|Public|Global|Static|Const|Private\s+Const|Public\s+Const)\s+(?!Sub\b|Function\b|Property\b|Type\b|Enum\b|Declare\b)(.+)$', re.I)
    ident_head_rx = re.compile(r'^\s*([A-Za-z_ぁ-ゖァ-ヺー一-鿿々][0-9A-Za-z_ぁ-ゖァ-ヺー一-鿿々]*)')
    for d in decls:
        dc = _split_code_comment(_mask_strings(d)[0])[0]
        md = decl_var_rx.match(dc)
        if md:
            for part in _split_top_sep(md.group(1), ','):
                mi = ident_head_rx.match(part)
                if mi:
                    mod_vars.add(mi.group(1).lower())

    converted_procs = {}
    for pname, pinfo in kept_procs.items():
        ctx['aliases'] = set()
        lvars = set(mod_vars) | {pname.lower()}
        if pinfo['params']:
            for prm in _split_top_sep(pinfo['params'], ','):
                ps = re.sub(r'(?i)^\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+|ParamArray\s+)?', '', prm)
                mi = ident_head_rx.match(ps)
                if mi:
                    lvars.add(mi.group(1).lower())
        for bln in pinfo['body']:
            bc = _split_code_comment(_mask_strings(bln)[0])[0]
            for seg in _split_top_colons(bc):
                md = decl_var_rx.match(seg)
                if md:
                    for part in _split_top_sep(md.group(1), ','):
                        mi = ident_head_rx.match(part)
                        if mi:
                            lvars.add(mi.group(1).lower())
        ctx['local_vars'] = lvars
        ctx['page_change_procs'] = {nm: p for nm, p in change_procs.items() if kinds.get(nm) in ('MultiPage', 'TabStrip')}
        expanded = _expand_with_control(pinfo['body'], ctx)
        new_body = [_translate_line(ln, ctx) for ln in expanded]
        ret_clean = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', pinfo['ret'])
        converted_procs[pname] = (pinfo['kind'], _sanitize_params(pinfo['params']), ret_clean, new_body)

    init_ime = ''
    for c in controls:
        im = c.get('ime_mode')
        if isinstance(im, int) and im in (1, 4, 5, 6, 7):
            init_ime = {1: 'on', 4: 'hiragana', 5: 'katakana', 6: 'katakanahalf', 7: 'alphafull'}[im]
            break

    w_px = max(120, _px(iw_pt))
    h_px = max(60, _px(ih_pt))
    title = str(info.get('caption') or form_name)
    page_ctls = [c for c in controls if c.get('name') in ctx['use_pages']]
    page_chg_map = {nm: p for nm, p in change_procs.items() if kinds.get(nm) in ('MultiPage', 'TabStrip')}

    lines = [
        f'Attribute VB_Name = {_vb_quote_flat(module_name)}',
        'Option Explicit' if has_oe else "' (元の UserForm に Option Explicit が無いため省略)",
    ]
    if opt_compare:
        lines.append(opt_compare)
    lines += [
        '',
        f"{_TURBO_GEN_MARK}{form_name}」から生成（{date.today():%Y-%m-%d}）",
        "' すべてのボタン・イベントは開いたままメモリ直結で動き、Unload Me / Me.Hide で窓を閉じます。",
        '',
        'Private TB_値 As Object',
        'Private TB_差分 As Object',
        'Private TB_性質 As Object',
        'Private TB_閉じる As Boolean',
        'Private TB_隠すのみ As Boolean',
        'Private TB_初期化中 As Boolean',
        'Private TB_実行中 As String',
        'Private TB_選択中 As String',
    ]
    for n in lists:
        lines.append(f'Private {n}_並び As Variant, {n}_選び As Long')
    for c in page_ctls:
        lines.append(f'Private {c["name"]}_頁名 As Variant, {c["name"]}_頁題 As Variant')
    if decls:
        lines.append('')
        lines.append("' --- 元のフォームのモジュール宣言 ---")
        for d in decls:
            lines.append(_sanitize_decl(d, as_child=as_child))

    # 公開入口 Sub
    lines += [
        '',
        f'Public Sub {open_macro}()',
        '    TB_初期化',
        '    TB_初期化中 = True',
    ]
    if has_init:
        lines.append('    UserForm_Initialize')
        if has_act:
            lines.append('    If TB_閉じる Then TB_初期化中 = False: Exit Sub')
    if has_act:
        lines.append('    UserForm_Activate')
    lines += [
        '    TB_初期化中 = False',
        '    If TB_閉じる Then Exit Sub',
        f'    TurboWV2.フォームを実行 ThisWorkbook.Path & {_vb_quote_flat(chr(92) + html_file)}, _',
        f'        {_vb_str(title)}, {w_px}, {h_px}, _',
        f'        "\'" & ThisWorkbook.Name & "\'!{module_name}.{dispatch_macro}", _',
        f'        TB_差分, {"True" if resident else "False"}, {_vb_quote_flat(init_ime)}',
        'End Sub',
    ]

    # 統一イベント窓口 Function
    lines += [
        '',
        f'Public Function {dispatch_macro}(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Object',
        '    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single',
        '    TB_状態を同期 状態',
        '    Set TB_差分 = CreateObject("Scripting.Dictionary"): TB_差分.CompareMode = vbTextCompare',
        '    TB_閉じる = False',
        '    TB_隠すのみ = False',
        '    TB_実行中 = LCase$(イベント名)',
        '    Select Case TB_実行中',
        '        Case "__close"',
    ]
    if has_qclose:
        lines.append('            UserForm_QueryClose 閉じ止め, 0')
        lines.append('            If 閉じ止め <> 0 Then TB_差分("__cancel_close") = "1"')
    if has_term:
        if has_qclose:
            lines.append('            If 閉じ止め = 0 Then UserForm_Terminate')
        else:
            lines.append('            UserForm_Terminate')
    for low_ev, (pname, ev_kind) in dispatch_cases.items():
        lines.append(f'        Case {_vb_quote_flat(low_ev)}')
        if ev_kind == 'simple':
            lines.append(f'            {pname}')
        elif ev_kind == 'dbl':
            lines.append(f'            {pname} 止め')
        elif ev_kind == 'keydown':
            lines.append('            キー = CInt(Val(TB_補足(補足, "__key")))')
            lines.append('            シフト = CInt(Val(TB_補足(補足, "__shift")))')
            lines.append(f'            {pname} キー, シフト')
        elif ev_kind == 'keypress':
            lines.append('            キー = CInt(Val(TB_補足(補足, "__key")))')
            lines.append(f'            {pname} キー')
        elif ev_kind == 'mouse':
            lines.append('            ボタン = CInt(Val(TB_補足(補足, "__button")))')
            lines.append('            シフト = CInt(Val(TB_補足(補足, "__shift")))')
            lines.append('            X値 = CSng(Val(TB_補足(補足, "__x")))')
            lines.append('            Y値 = CSng(Val(TB_補足(補足, "__y")))')
            lines.append(f'            {pname} ボタン, シフト, X値, Y値')
    lines += [
        '    End Select',
        '    TB_実行中 = ""',
        '    If TB_閉じる Then',
    ]
    if has_qclose or has_term:
        lines.append('        If Not TB_隠すのみ Then')
        if has_qclose:
            lines.append('            UserForm_QueryClose 閉じ止め, 1')
        if has_term:
            lines.append('            UserForm_Terminate')
        lines.append('        End If')
    lines += [
        '        TB_差分("__close") = "1"',
        '    End If',
        f'    Set {dispatch_macro} = TB_差分',
        'End Function',
    ]

    # 初期化ヘルパー（改行を含む長文 Caption / Value も _vb_assign_lines で 100% 構文エラーゼロ）
    lines += [
        '',
        'Private Sub TB_初期化()',
        '    Set TB_値 = CreateObject("Scripting.Dictionary"): TB_値.CompareMode = vbTextCompare',
        '    Set TB_差分 = CreateObject("Scripting.Dictionary"): TB_差分.CompareMode = vbTextCompare',
        '    Set TB_性質 = CreateObject("Scripting.Dictionary"): TB_性質.CompareMode = vbTextCompare',
    ]
    lines += _vb_assign_lines('TB_性質("__caption")', title, '    ')
    lines += [
        f'    TB_性質("_form.Width") = "{w_pt:g}"',
        f'    TB_性質("_form.Height") = "{h_pt:g}"',
        f'    TB_性質("_form.InsideWidth") = "{iw_pt:g}"',
        f'    TB_性質("_form.InsideHeight") = "{ih_pt:g}"',
        '    TB_閉じる = False',
        '    TB_隠すのみ = False',
        '    TB_実行中 = ""',
        '    TB_選択中 = ""',
    ]
    for n in lists:
        lines.append(f'    {n}_並び = Array(): {n}_選び = -1')
    for c in page_ctls:
        nm = c['name']
        pgs = (c.get('tabs') if kinds[nm] == 'TabStrip' else c.get('pages')) or []
        p_names = ', '.join(_vb_quote_flat(p.get('name') or f'Page{i+1}') for i, p in enumerate(pgs))
        p_caps = ', '.join(_vb_quote_flat(p.get('caption') or p.get('name') or f'Page{i+1}') for i, p in enumerate(pgs))
        lines.append(f'    {nm}_頁名 = Array({p_names})')
        lines.append(f'    {nm}_頁題 = Array({p_caps})')

    for c in controls:
        nm = c['name']
        k = kinds[nm]
        if c.get('caption') is not None:
            lines += _vb_assign_lines(f'TB_性質({_vb_quote_flat(nm + ".Caption")})', c['caption'], '    ')
        if c.get('tag'):
            lines += _vb_assign_lines(f'TB_性質({_vb_quote_flat(nm + ".Tag")})', c['tag'], '    ')
        lines.append(f'    TB_性質({_vb_quote_flat(nm + ".Enabled")}) = {"\"0\"" if c.get("enabled") is False else "\"1\""}')
        lines.append(f'    TB_性質({_vb_quote_flat(nm + ".Visible")}) = {"\"0\"" if c.get("visible") is False else "\"1\""}')
        lines.append(f'    TB_性質({_vb_quote_flat(nm + ".Locked")}) = {"\"1\"" if c.get("locked") is True else "\"0\""}')
        for pk in ('left', 'top', 'width', 'height'):
            if c.get(pk) is not None:
                lines.append(f'    TB_性質({_vb_quote_flat(nm + "." + pk.capitalize())}) = "{float(c[pk]):g}"')
        if c.get('font_size'):
            lines.append(f'    TB_性質({_vb_quote_flat(nm + ".Font.Size")}) = "{float(c["font_size"]):g}"')
        if k in ('MultiPage', 'TabStrip', 'SpinButton'):
            try:
                iv = int(c.get('value') or 0)
            except Exception:
                iv = 0
            lines.append(f'    TB_値({_vb_quote_flat(nm)}) = "{iv}"')
        elif k in ('CheckBox', 'ToggleButton'):
            on = c.get('value') in (True, 1, -1, '1', 'True')
            lines.append(f'    TB_値({_vb_quote_flat(nm)}) = {"\"1\"" if on else "\"0\""}')
        elif k == 'OptionButton':
            if c.get('value') in (True, 1, -1, '1', 'True'):
                lines.append(f'    TB_値({_vb_quote_flat(groups[nm])}) = {_vb_quote_flat(nm)}')
        elif k in ('TextBox', 'ComboBox'):
            lines += _vb_assign_lines(f'TB_値({_vb_quote_flat(nm)})', c.get('value') or '', '    ')
        if k in ('ListBox', 'ComboBox') and c.get('row_source'):
            rs = str(c['row_source'])
            lines.append(f'    On Error Resume Next: {nm}_並び = TB_配列化(Range({_vb_quote_flat(rs)}).Value): TB_差分({_vb_quote_flat(nm + ".__list")}) = {nm}_並び: On Error GoTo 0')
    lines.append('End Sub')

    # 状態同期
    lines += [
        '',
        'Private Sub TB_状態を同期(ByVal 状態 As Object)',
        '    Dim 鍵 As Variant',
        '    If 状態 Is Nothing Then Exit Sub',
        '    For Each 鍵 In 状態.Keys',
        '        TB_値(CStr(鍵)) = CStr(状態(鍵))',
        '    Next 鍵',
    ]
    for n in lists:
        lines.append(f'    If 状態.Exists({_vb_quote_flat(n + ".__idx")}) Then {n}_選び = CLng(Val(状態({_vb_quote_flat(n + ".__idx")})))')
    lines.append('End Sub')

    # ListIndex 代入時の値同期＆自動 _Click / _Change 発火（コントロール単位再入ガード付き）
    lines += [
        '',
        'Private Sub TB_選択設定(ByVal 名 As String, ByRef 選び変数 As Long, ByVal 新位置 As Long)',
        '    Dim 印 As String',
        '    印 = "|" & LCase$(名) & "|"',
        '    選び変数 = 新位置',
        '    If TB_差分.Exists(名) Then TB_差分.Remove 名',
        '    TB_差分(名 & ".__idx") = CStr(新位置)',
    ]
    if lists:
        lines.append('    Select Case LCase$(名)')
        for n in lists:
            lines.append(f'        Case {_vb_quote_flat(n.lower())}')
            lines.append(f'            If 新位置 >= 0 Then TB_値(名) = TB_列を読む({n}_並び, 新位置, 0) Else TB_値(名) = ""')
        lines.append('    End Select')
    lines += [
        '    If TB_初期化中 Or 新位置 < 0 Then Exit Sub',
        '    If InStr(1, TB_選択中, 印, vbBinaryCompare) > 0 Then Exit Sub',
        '    TB_選択中 = TB_選択中 & 印',
        '    On Error GoTo TB_選択抜',
        '    Select Case LCase$(名)',
    ]
    for cname in lists:
        p_clk = click_procs.get(cname)
        p_chg = change_procs.get(cname) if kinds.get(cname) == 'ComboBox' else None
        if p_clk or p_chg:
            lines.append(f'        Case {_vb_quote_flat(cname.lower())}')
            if p_clk:
                lines.append(f'            If TB_実行中 <> {_vb_quote_flat(p_clk.lower())} Then {p_clk}')
            if p_chg and p_chg != p_clk:
                lines.append(f'            If TB_実行中 <> {_vb_quote_flat(p_chg.lower())} Then {p_chg}')
    lines += [
        '    End Select',
        'TB_選択抜:',
        '    TB_選択中 = Replace(TB_選択中, 印, "")',
        'End Sub',
    ]

    if page_chg_map:
        lines += [
            '',
            'Private Sub TB_頁切替(ByVal 名 As String, ByVal 新頁 As String)',
            '    Dim 旧頁 As String, 印 As String',
            '    旧頁 = TB_文字(名)',
            '    TB_値書く 名, 新頁',
            '    If TB_初期化中 Or 旧頁 = 新頁 Then Exit Sub',
            '    印 = "|" & LCase$(名) & "|"',
            '    If InStr(1, TB_選択中, 印, vbBinaryCompare) > 0 Then Exit Sub',
            '    TB_選択中 = TB_選択中 & 印',
            '    On Error GoTo TB_頁抜',
            '    Select Case LCase$(名)',
        ]
        for nm, p_chg in page_chg_map.items():
            lines.append(f'        Case {_vb_quote_flat(nm.lower())}')
            lines.append(f'            If TB_実行中 <> {_vb_quote_flat(p_chg.lower())} Then {p_chg}')
        lines += [
            '    End Select',
            'TB_頁抜:',
            '    TB_選択中 = Replace(TB_選択中, 印, "")',
            'End Sub',
        ]

    # 共通ランタイムヘルパー
    lines += [
        '',
        'Private Function TB_文字(ByVal 名 As String) As String',
        '    If TB_値.Exists(名) Then TB_文字 = CStr(TB_値(名))',
        'End Function',
        '',
        'Private Sub TB_値書く(ByVal 名 As String, ByVal 値 As String)',
        '    TB_値(名) = 値',
        '    If TB_差分.Exists(名 & ".__idx") Then TB_差分.Remove 名 & ".__idx"',
        '    TB_差分(名) = 値',
        'End Sub',
        '',
        'Private Sub TB_動的値書く(ByVal 名 As String, ByVal 値 As Variant)',
        '    If VarType(値) = vbBoolean Then',
        '        TB_値書く 名, IIf(CBool(値), "1", "0")',
        '    ElseIf IsNull(値) Or IsEmpty(値) Then',
        '        TB_値書く 名, ""',
        '    Else',
        '        TB_値書く 名, CStr(値)',
        '    End If',
        'End Sub',
        '',
        'Private Sub TB_択一書く(ByVal 群 As String, ByVal 名 As String, ByVal 状態 As Boolean)',
        '    If 状態 Then',
        '        TB_値書く 群, 名',
        '    ElseIf TB_文字(群) = 名 Then',
        '        TB_値書く 群, ""',
        '    End If',
        'End Sub',
        '',
        'Private Function TB_性質読む(ByVal 鍵 As String) As String',
        '    If TB_性質.Exists(鍵) Then TB_性質読む = CStr(TB_性質(鍵))',
        'End Function',
        '',
        'Private Sub TB_性質書く(ByVal 鍵 As String, ByVal 値 As String)',
        '    TB_性質(鍵) = 値',
        '    TB_差分(鍵) = 値',
        'End Sub',
        '',
        'Private Sub TB_窓幅設定(ByVal 外幅pt As Double, ByVal 枠差pt As Double)',
        '    Dim 内pt As Double',
        '    内pt = 外幅pt - 枠差pt: If 内pt < 60# Then 内pt = 60#',
        '    TB_性質("_form.Width") = CStr(外幅pt)',
        '    TB_性質("_form.InsideWidth") = CStr(内pt)',
        '    TB_差分("__resize_w") = CStr(CLng(内pt * 4# / 3#))',
        'End Sub',
        '',
        'Private Sub TB_窓高設定(ByVal 外高pt As Double, ByVal 枠差pt As Double)',
        '    Dim 内pt As Double',
        '    内pt = 外高pt - 枠差pt: If 内pt < 40# Then 内pt = 40#',
        '    TB_性質("_form.Height") = CStr(外高pt)',
        '    TB_性質("_form.InsideHeight") = CStr(内pt)',
        '    TB_差分("__resize_h") = CStr(CLng(内pt * 4# / 3#))',
        'End Sub',
        '',
        'Private Function TB_補足(ByVal 補足 As Object, ByVal 鍵 As String) As String',
        '    If 補足 Is Nothing Then Exit Function',
        '    If 補足.Exists(鍵) Then TB_補足 = CStr(補足(鍵))',
        'End Function',
        '',
        'Private Function TB_件数(ByVal 配列 As Variant) As Long',
        '    On Error GoTo 空',
        '    If IsArray(配列) Then TB_件数 = UBound(配列) - LBound(配列) + 1',
        '空:',
        'End Function',
        '',
        'Private Function TB_配列化(ByVal 元 As Variant) As Variant',
        '    Dim 出() As Variant, r As Long, c As Long, r1 As Long, r2 As Long, c1 As Long, c2 As Long, 行文 As String',
        '    On Error GoTo 単一',
        '    If Not IsArray(元) Then TB_配列化 = Array(CStr(元)): Exit Function',
        '    c1 = LBound(元, 2): c2 = UBound(元, 2)',
        '    r1 = LBound(元, 1): r2 = UBound(元, 1)',
        '    ReDim 出(0 To r2 - r1)',
        '    For r = r1 To r2',
        '        行文 = CStr(元(r, c1) & "")',
        '        For c = c1 + 1 To c2: 行文 = 行文 & vbTab & CStr(元(r, c) & ""): Next c',
        '        出(r - r1) = 行文',
        '    Next r',
        '    TB_配列化 = 出',
        '    Exit Function',
        '単一:',
        '    On Error GoTo 空へ',
        '    r1 = LBound(元): r2 = UBound(元)',
        '    If r2 < r1 Then TB_配列化 = Array(): Exit Function',
        '    ReDim 出(0 To r2 - r1)',
        '    For r = r1 To r2: 出(r - r1) = CStr(元(r) & ""): Next r',
        '    TB_配列化 = 出',
        '    Exit Function',
        '空へ:',
        '    TB_配列化 = Array()',
        'End Function',
        '',
        'Private Function TB_足す(ByVal 配列 As Variant, ByVal 値 As Variant, Optional ByVal 挿入位置 As Long = -1) As Variant',
        '    Dim 数 As Long, 出() As Variant, 添 As Long, 先 As Long',
        '    数 = TB_件数(配列)',
        '    ReDim 出(0 To 数)',
        '    If 挿入位置 >= 0 And 挿入位置 < 数 Then',
        '        For 添 = 0 To 数 - 1',
        '            If 添 = 挿入位置 Then 出(先) = CStr(値): 先 = 先 + 1',
        '            出(先) = 配列(添): 先 = 先 + 1',
        '        Next 添',
        '    Else',
        '        For 添 = 0 To 数 - 1: 出(添) = 配列(添): Next 添',
        '        出(数) = CStr(値)',
        '    End If',
        '    TB_足す = 出',
        'End Function',
        '',
        'Private Function TB_外す(ByVal 配列 As Variant, ByVal 位置 As Long) As Variant',
        '    Dim 数 As Long, 出() As Variant, 添 As Long, 先 As Long',
        '    数 = TB_件数(配列)',
        '    If 位置 < 0 Or 位置 >= 数 Then TB_外す = 配列: Exit Function',
        '    If 数 <= 1 Then TB_外す = Array(): Exit Function',
        '    ReDim 出(0 To 数 - 2)',
        '    For 添 = 0 To 数 - 1',
        '        If 添 <> 位置 Then 出(先) = 配列(添): 先 = 先 + 1',
        '    Next 添',
        '    TB_外す = 出',
        'End Function',
        '',
        'Private Sub TB_行を外す(ByRef 配列 As Variant, ByRef 選び As Long, ByVal 位置 As Long, ByVal 名 As String)',
        '    Dim 数 As Long',
        '    数 = TB_件数(配列)',
        '    If 位置 < 0 Or 位置 >= 数 Then Exit Sub',
        '    配列 = TB_外す(配列, 位置)',
        '    If 位置 = 選び Then',
        '        選び = -1',
        '    ElseIf 位置 < 選び Then',
        '        選び = 選び - 1',
        '    End If',
        '    TB_差分(名 & ".__list") = 配列',
        '    TB_差分(名 & ".__idx") = CStr(選び)',
        'End Sub',
        '',
        'Private Sub TB_列を置く(ByRef 配列 As Variant, ByVal 行 As Long, ByVal 列 As Long, ByVal 値 As Variant)',
        '    Dim 数 As Long, 部() As String, 現 As String',
        '    数 = TB_件数(配列)',
        '    If 行 < 0 Or 行 >= 数 Or 列 < 0 Then Exit Sub',
        '    現 = CStr(配列(行))',
        '    部 = Split(現, vbTab)',
        '    If UBound(部) < 列 Then ReDim Preserve 部(0 To 列)',
        '    部(列) = CStr(値)',
        '    配列(行) = Join(部, vbTab)',
        'End Sub',
        '',
        'Private Function TB_列を読む(ByVal 配列 As Variant, ByVal 行 As Long, ByVal 列 As Long) As String',
        '    Dim 数 As Long, 部() As String',
        '    数 = TB_件数(配列)',
        '    If 行 < 0 Or 行 >= 数 Or 列 < 0 Then Exit Function',
        '    部 = Split(CStr(配列(行)), vbTab)',
        '    If 列 <= UBound(部) Then TB_列を読む = 部(列)',
        'End Function',
        '',
        'Private Function TB_位置(ByVal 配列 As Variant, ByVal 探す As String) As Long',
        '    Dim 数 As Long, 添 As Long',
        '    TB_位置 = -1',
        '    数 = TB_件数(配列)',
        '    For 添 = 0 To 数 - 1',
        '        If TB_列を読む(配列, 添, 0) = 探す Then TB_位置 = 添: Exit Function',
        '    Next 添',
        'End Function',
    ]

    if page_ctls:
        lines += [
            '',
            'Private Function TB_頁番号(ByVal 頁名 As Variant, ByVal 鍵 As Variant) As Long',
            '    Dim 数 As Long, 添 As Long',
            '    数 = TB_件数(頁名)',
            '    If VarType(鍵) <> vbString Then',
            '        TB_頁番号 = CLng(鍵)',
            '        Exit Function',
            '    End If',
            '    For 添 = 0 To 数 - 1',
            '        If StrComp(CStr(頁名(添)), CStr(鍵), vbTextCompare) = 0 Then TB_頁番号 = 添: Exit Function',
            '    Next 添',
            '    If IsNumeric(鍵) Then TB_頁番号 = CLng(鍵)',
            'End Function',
            '',
            'Private Function TB_頁名読む(ByVal 頁名 As Variant, ByVal 鍵 As Variant) As String',
            '    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)',
            '    If 番 >= 0 And 番 < TB_件数(頁名) Then TB_頁名読む = CStr(頁名(番))',
            'End Function',
            '',
            'Private Function TB_頁題読む(ByVal 頁名 As Variant, ByVal 頁題 As Variant, ByVal 鍵 As Variant) As String',
            '    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)',
            '    If 番 >= 0 And 番 < TB_件数(頁題) Then TB_頁題読む = CStr(頁題(番))',
            'End Function',
            '',
            'Private Sub TB_頁題書く(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 鍵 As Variant, ByVal 新題 As String)',
            '    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)',
            '    If 番 >= 0 And 番 < TB_件数(頁題) Then 頁題(番) = 新題',
            'End Sub',
            '',
            'Private Sub TB_頁を足す(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 名 As String, ByVal 題 As String)',
            '    頁名 = TB_足す(頁名, 名)',
            '    頁題 = TB_足す(頁題, 題)',
            'End Sub',
        ]

    lines += [
        '',
        'Private Function TB_色文字(ByVal 色 As Long) As String',
        '    Dim 赤 As Long, 緑 As Long, 青 As Long',
        '    If 色 < 0 Then',
        '        Select Case (色 And &HFF&)',
        '            Case &H2: TB_色文字 = "#99b4d1"',
        '            Case &H3: TB_色文字 = "#bfcddb"',
        '            Case &H5, &HE, &H14: TB_色文字 = "#ffffff"',
        '            Case &H8, &H7, &H12: TB_色文字 = "#000000"',
        '            Case &HD: TB_色文字 = "#0078d4"',
        '            Case &H10: TB_色文字 = "#a0a0a0"',
        '            Case &H11: TB_色文字 = "#6d6d6d"',
        '            Case &H16: TB_色文字 = "#e3e3e3"',
        '            Case Else: TB_色文字 = "#f0f0f0"',
        '        End Select',
        '        Exit Function',
        '    End If',
        '    赤 = 色 And &HFF&',
        r'    緑 = (色 \ &H100&) And &HFF&',
        r'    青 = (色 \ &H10000) And &HFF&',
        '    TB_色文字 = "#" & Right$("0" & Hex$(赤), 2) & Right$("0" & Hex$(緑), 2) & Right$("0" & Hex$(青), 2)',
        'End Function',
        '',
        'Private Function TB_IME文字(ByVal 値 As Long) As String',
        '    Select Case 値',
        '        Case 1: TB_IME文字 = "on"',
        '        Case 2, 3, 8: TB_IME文字 = "off"',
        '        Case 4: TB_IME文字 = "hiragana"',
        '        Case 5: TB_IME文字 = "katakana"',
        '        Case 6: TB_IME文字 = "katakanahalf"',
        '        Case 7: TB_IME文字 = "alphafull"',
        '    End Select',
        'End Function',
        '',
        "' --- 変換された元のイベント・手続き ---",
    ]
    for pname, (kind, params, ret, body) in converted_procs.items():
        tail = (' ' + ret) if ret else ''
        end_kw = kind.split()[0]
        lines.append(f'Private {kind} {pname}({params}){tail}')
        lines.extend(body)
        lines.append(f'End {end_kw}')
        lines.append('')

    return '\r\n'.join(lines) + '\r\n', event_meta, controls, ctx['used_children']


# ============================================================
#  ブック操作・依存モジュール解決・VBE 全体コンパイル自動保証
# ============================================================

def _import_vba_module(wb, source_crlf, name):
    """CP932 の .bas 経由で対象 Workbook の VBComponents へ直接安全に取り込む"""
    import contextlib
    import io
    tmp_dir = os.path.join(tempfile.gettempdir(), 'vba_turbo_import')
    os.makedirs(tmp_dir, exist_ok=True)
    bas = os.path.join(tmp_dir, name + '.bas')
    Path(bas).write_bytes(source_crlf.encode('cp932', errors='replace'))
    want = len([x for x in source_crlf.replace('\r\n', '\n').rstrip('\n').split('\n') if not x.startswith('Attribute VB_')])
    try:
        vbcomps = wb.VBProject.VBComponents
        old = next((c for c in vbcomps if c.Name.lower() == name.lower()), None)
        if old is not None:
            try:
                old.Name = f'_tb_del_{int(time.time() * 1000) % 100000}'[:31]
            except Exception:
                pass
            vbcomps.Remove(old)
        imported = vbcomps.Import(bas)
        if imported is not None and imported.Name.lower() != name.lower():
            imported.Name = name
        comp = next((c for c in vbcomps if c.Name.lower() == name.lower()), None)
        if comp is not None and abs(int(comp.CodeModule.CountOfLines) - want) <= 2:
            return True
    except Exception:
        pass
    try:
        from vbam_vba import cmd_import_module
        with contextlib.redirect_stdout(io.StringIO()):
            cmd_import_module(SimpleNamespace(posargs=[bas], book_opt=wb.Name, replace=True, check_only=False, yes=True))
        comp = next((c for c in wb.VBProject.VBComponents if c.Name.lower() == name.lower()), None)
        return comp is not None and abs(int(comp.CodeModule.CountOfLines) - want) <= 2
    except Exception:
        return False


def ensure_turbo_runtime(wb):
    """TurboWV2 ランタイムをブックに入れる／更新する（更新前に必ず 完全に片付ける でクラッシュ防止）"""
    found, have = False, ''
    for c in wb.VBProject.VBComponents:
        if c.Name.lower() == TURBO_RUNTIME_NAME.lower():
            found = True
            cm = c.CodeModule
            n = cm.CountOfLines
            have = turbo_runtime_version(cm.Lines(1, min(n, 30)) if n else '')
            break
    if have == TURBO_RUNTIME_VERSION:
        return 'same'
    if found:
        try:
            wb.Application.Run(f"'{wb.Name}'!{TURBO_RUNTIME_NAME}.完全に片付ける")
        except Exception:
            pass
    if not _import_vba_module(wb, turbo_runtime_source(), TURBO_RUNTIME_NAME):
        return 'failed'
    return 'updated' if found else 'added'


def _find_userform(xl, wb, form_name):
    """アクティブブック → 開いている他ブック・アドインから UserForm と所有 Workbook を探す"""
    import form_inspect
    comp, owner = form_inspect.find_component_extended(xl, wb, form_name)
    if comp is not None and int(comp.Type) == 3:
        return comp, owner
    low = form_name.lower()
    for b in xl.Workbooks:
        try:
            for c in b.VBProject.VBComponents:
                if c.Type == 3 and c.Name.lower() == low:
                    return c, b
        except Exception:
            continue
    return None, None


def _collect_child_forms(wb, owner, comp, code, active_set):
    """同一ブックまたは別ブックの UserForm を .Show などで参照している場合に、子フォーム情報を収集する"""
    if owner is None:
        return {}, {}
    child_info = {}
    child_comps = {}
    same_book = (owner.Name == wb.Name)
    here = {c.Name.lower() for c in wb.VBProject.VBComponents}
    pub_rx = re.compile(r'^\s*(?:Public|Global)\s+(?!Const\b|Enum\b|Type\b|Declare\b)(.+)$', re.I)
    for f in owner.VBProject.VBComponents:
        if f.Type != 3 or f.Name == comp.Name or f.Name in active_set:
            continue
        if (not same_book) and f.Name.lower() in here:
            continue
        if not re.search(r'(?<![\w.])' + re.escape(f.Name) + r'(?!\w)', code, re.I):
            continue
        try:
            cm = f.CodeModule
            fcode = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
        except Exception:
            continue
        pubs = set()
        for ln in fcode.splitlines():
            m = pub_rx.match(_split_code_comment(_mask_strings(ln)[0])[0])
            if m:
                for part in _split_top_sep(m.group(1), ','):
                    mt = re.match(r'\s*([A-Za-z_ぁ-ゖァ-ヺー一-鿿々][0-9A-Za-z_ぁ-ゖァ-ヺー一-鿿々]*)', part)
                    if mt:
                        pubs.add(mt.group(1))
        ident = turbo_ident(f.Name, 'フォーム')
        child_info[f.Name] = {
            'name': f.Name,
            'module': f'TB_{ident}'[:31],
            'macro': f'{ident}をターボで開く',
            'pubs': pubs,
        }
        child_comps[f.Name] = f
    return child_info, child_comps


def _resolve_cross_book_deps(owner, wb, comp, vba_src, with_modules=False):
    """元のブック（アドイン等）にだけある標準/クラスモジュール依存を検出・複写または無害化する"""
    if owner is None or owner.Name == wb.Name:
        return vba_src, [], [], []
    from vbam_htmlform import _copy_modules_from, drop_foreign, module_deps
    here = {c.Name.lower() for c in wb.VBProject.VBComponents}
    gone = [c for c in owner.VBProject.VBComponents
            if c.Type in (1, 2, 3) and c.Name.lower() not in here and c.Name != comp.Name]
    cands = {}
    for c in gone:
        cm = c.CodeModule
        cands[c.Name] = (int(c.Type), cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else '')
    deps = module_deps(vba_src, cands)
    copied = []
    pub_sym_rx = re.compile(r'^\s*(?:Public|Global)\s+(?:Const\s+)?(?!Sub\b|Function\b|Property\b|Enum\b|Type\b|Declare\b)(.+)$', re.I)
    ident_rx = re.compile(r'^\s*([A-Za-z_ぁ-ゖァ-ヺー一-鿿々][0-9A-Za-z_ぁ-ゖァ-ヺー一-鿿々]*)')

    def _collect_public_syms(mod_list):
        syms = set()
        pvars = set()
        for c in mod_list:
            if c.Type == 1:
                for ln in cands[c.Name][1].splitlines():
                    m = _PROC_HEAD.match(ln)
                    if m and (m.group(1) or '').lower() != 'private':
                        syms.add(m.group(3))
                        continue
                    cd = _split_code_comment(_mask_strings(ln)[0])[0]
                    mv = pub_sym_rx.match(cd)
                    if mv:
                        for part in _split_top_sep(mv.group(1), ','):
                            mi = ident_rx.match(part)
                            if mi:
                                pvars.add(mi.group(1))
        return syms, pvars

    if deps and with_modules:
        stay = [c for c in gone if c.Name not in deps]
        missing = {c.Name for c in stay}
        macros, missing_pvars = _collect_public_syms(stay)
        copied, _bad, _refs, _cdrop = _copy_modules_from(owner, wb, deps, missing, macros)
    else:
        stay = gone
        missing = {c.Name for c in stay}
        macros, missing_pvars = _collect_public_syms(stay)

    # 生成した Private 手続き群に対して未複写の他ブック参照をコメントアウト
    norm_text = vba_src.replace('\r\n', '\n')
    gen_procs = [m.group(3) for ln in norm_text.split('\n')
                 if (m := _PROC_HEAD.match(ln)) and (m.group(1) or '').lower() == 'private'
                 and not m.group(3).startswith('TB_')]
    cleaned, foreign = drop_foreign(norm_text, gen_procs, missing, owner.Name, macros)

    # 未複写の他ブック標準モジュールで定義された Public 変数への裸の代入行も事前無害化（VBE リトライ往復を省略）
    if missing_pvars and gen_procs:
        pv_alt = '|'.join(re.escape(v) for v in sorted(missing_pvars, key=len, reverse=True))
        pv_assign_rx = re.compile(rf'^\s*({pv_alt})\s*=\s*.+$', re.I)
        out_lns = []
        cur_p = None
        for ln in cleaned.split('\n'):
            mh = _PROC_HEAD.match(ln)
            if mh:
                cur_p = mh.group(3) if (mh.group(1) or '').lower() == 'private' and mh.group(3) in gen_procs else None
                out_lns.append(ln)
                continue
            if _PROC_END.match(ln):
                cur_p = None
                out_lns.append(ln)
                continue
            if cur_p and ln.strip() and not ln.lstrip().startswith("'"):
                cd = _split_code_comment(_mask_strings(ln)[0])[0]
                mpv = pv_assign_rx.match(cd)
                if mpv:
                    pad = ln[:len(ln) - len(ln.lstrip())]
                    out_lns.append(f"{pad}' [通らない: {owner.Name} の Public 変数 {mpv.group(1)}] {ln.strip()}")
                    foreign.append((cur_p, ln.strip(), mpv.group(1)))
                    continue
            out_lns.append(ln)
        cleaned = '\n'.join(out_lns)

    return cleaned.replace('\r\n', '\n').replace('\n', '\r\n'), deps, copied, foreign


def _compile_turbo_until_clean(xl, wb, module_name, vba_src, copied=(), limit=25):
    """VBE 全体コンパイルを実行し、万一変換先ブックに無い外部参照行が残っていれば安全にコメント化して PASS を保証"""
    from vbam_htmlform import _fix_copied_in_place, _is_copied, compile_fix
    from vbam_vba import _compile_vbproject

    norm = vba_src.replace('\r\n', '\n')
    moved = [m.group(3) for ln in norm.split('\n')
             if (m := _PROC_HEAD.match(ln)) and (m.group(1) or '').lower() == 'private'
             and not m.group(3).startswith('TB_')]
    texts = {module_name: (norm, moved)}
    dropped = []

    for _ in range(limit):
        res = _compile_vbproject(xl, wb) or {}
        if res.get('ok') is not False:
            return dropped, None
        m = res.get('module')
        if not m:
            return dropped, res.get('detail') or 'コンパイルエラー箇所を特定できません'
        if m in copied or _is_copied(wb, m):
            bad = _fix_copied_in_place(wb, m, res)
            if bad is None:
                return dropped, res.get('detail') or f'{m} のコンパイルエラーを解消できません'
            dropped.append((f"{m}.{res.get('proc')}", bad, str(res.get('detail') or '').rsplit('―', 1)[-1].strip()))
            continue
        if m not in texts:
            # 同じブック内の他の TB_* 自動生成モジュールなら同様に修復可能
            try:
                cm = wb.VBProject.VBComponents(m).CodeModule
                body = (cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else '').replace('\r\n', '\n')
            except Exception:
                body = ''
            if _TURBO_GEN_MARK not in body[:1500]:
                return dropped, res.get('detail') or f'既存モジュール {m} にコンパイルエラーがあります'
            mv = [mm.group(3) for ln in body.split('\n')
                  if (mm := _PROC_HEAD.match(ln)) and (mm.group(1) or '').lower() == 'private'
                  and not mm.group(3).startswith('TB_')]
            texts[m] = (f'Attribute VB_Name = "{m}"\n' + body, mv)
        text, mv = texts[m]
        new_text, bad = compile_fix(text, res, mv)
        if new_text is None:
            return dropped, res.get('detail') or f'{m} の行を修復できません'
        reason = str(res.get('detail') or '').rsplit('―', 1)[-1].strip()
        dropped.append((res.get('proc') if m == module_name else f"{m}.{res.get('proc')}", bad, reason))
        texts[m] = (new_text, mv)
        if not _import_vba_module(wb, new_text.replace('\r\n', '\n').replace('\n', '\r\n'), m):
            return dropped, f'{m} の再取り込みに失敗しました'
    return dropped, f'{limit} 回修復してもコンパイルが通りません'


# ============================================================
#  CDP 通信＆ネイティブ窓 PrintWindow 撮影・実機テストエンジン
# ============================================================

def _free_port():
    s = socket.socket()
    s.bind(('127.0.0.1', 0))
    port = s.getsockname()[1]
    s.close()
    return port


class _MiniWs:
    """外部パッケージ不要の軽量 WebSocket クライアント（CDP 用）"""
    def __init__(self, ws_url, timeout=6.0):
        u = urllib.parse.urlparse(ws_url)
        self.sk = socket.create_connection((u.hostname, u.port), timeout=timeout)
        key = base64.b64encode(os.urandom(16)).decode()
        req = (
            f"GET {u.path} HTTP/1.1\r\nHost: {u.hostname}:{u.port}\r\n"
            f"Upgrade: websocket\r\nConnection: Upgrade\r\n"
            f"Sec-WebSocket-Key: {key}\r\nSec-WebSocket-Version: 13\r\n\r\n"
        )
        self.sk.sendall(req.encode())
        hdr = b''
        while b'\r\n\r\n' not in hdr:
            chunk = self.sk.recv(1024)
            if not chunk:
                raise RuntimeError('WebSocket 接続が閉じられました')
            hdr += chunk
        self._id = 0

    def _recv_n(self, n):
        b = b''
        while len(b) < n:
            chunk = self.sk.recv(n - len(b))
            if not chunk:
                raise RuntimeError('WebSocket 受信切断')
            b += chunk
        return b

    def call(self, method, params=None):
        self._id += 1
        cid = self._id
        payload = json.dumps({'id': cid, 'method': method, 'params': params or {}}).encode('utf-8')
        mask = os.urandom(4)
        ln = len(payload)
        frame = bytearray([0x81])
        if ln < 126:
            frame.append(0x80 | ln)
        elif ln < 65536:
            frame.append(0x80 | 126)
            frame.extend(struct.pack('!H', ln))
        else:
            frame.append(0x80 | 127)
            frame.extend(struct.pack('!Q', ln))
        frame.extend(mask)
        frame.extend(bytes(b ^ mask[i % 4] for i, b in enumerate(payload)))
        self.sk.sendall(bytes(frame))

        frag_buf = bytearray()
        in_text_frag = False
        while True:
            b0, b1 = self._recv_n(2)
            fin = bool(b0 & 0x80)
            rln = b1 & 0x7F
            if rln == 126:
                rln = struct.unpack('!H', self._recv_n(2))[0]
            elif rln == 127:
                rln = struct.unpack('!Q', self._recv_n(8))[0]
            if b1 & 0x80:
                rmask = self._recv_n(4)
                data = bytes(x ^ rmask[i % 4] for i, x in enumerate(self._recv_n(rln)))
            else:
                data = self._recv_n(rln)
            op = b0 & 0x0F
            if op == 8:
                raise RuntimeError('WebSocket Closed')
            if op == 9:
                # Ping -> Pong（RFC 6455: クライアントはマスク付きで同一ペイロードを返す）
                pmask = os.urandom(4)
                pln = len(data)
                pong = bytearray([0x8A])
                if pln < 126:
                    pong.append(0x80 | pln)
                elif pln < 65536:
                    pong.append(0x80 | 126)
                    pong.extend(struct.pack('!H', pln))
                else:
                    pong.append(0x80 | 127)
                    pong.extend(struct.pack('!Q', pln))
                pong.extend(pmask)
                pong.extend(bytes(b ^ pmask[i % 4] for i, b in enumerate(data)))
                self.sk.sendall(bytes(pong))
                continue
            if op == 1:
                frag_buf = bytearray(data)
                in_text_frag = True
                if not fin:
                    continue
            elif op == 0 and in_text_frag:
                frag_buf.extend(data)
                if not fin:
                    continue
            else:
                continue
            in_text_frag = False
            msg = json.loads(frag_buf.decode('utf-8', errors='replace'))
            frag_buf.clear()
            if msg.get('id') == cid:
                return msg

    def eval_js(self, expression):
        res = self.call('Runtime.evaluate', {'expression': expression, 'returnByValue': True})
        return res.get('result', {}).get('result', {}).get('value')

    def close(self):
        try:
            self.sk.close()
        except Exception:
            pass


def _with_per_monitor_dpi():
    """現在のスレッドを Per-Monitor DPI Aware V2 にして物理ピクセル座標の縮小・切り落としを防ぐ"""
    user32 = ctypes.windll.user32
    try:
        user32.SetThreadDpiAwarenessContext.argtypes = [ctypes.c_void_p]
        user32.SetThreadDpiAwarenessContext.restype = ctypes.c_void_p
        return user32.SetThreadDpiAwarenessContext(ctypes.c_void_p(-4))
    except Exception:
        return None


def _restore_thread_dpi(prev):
    if prev:
        try:
            ctypes.windll.user32.SetThreadDpiAwarenessContext(prev)
        except Exception:
            pass


def _capture_hwnd_png(hwnd, out_path):
    """ネイティブ Win32 + WebView2 窓を物理 DPI 等倍で PrintWindow 撮影し、DWM 透明影枠を除いて PNG 保存する"""
    from PIL import Image
    user32 = ctypes.windll.user32
    gdi32 = ctypes.windll.gdi32
    prev_dpi = _with_per_monitor_dpi()
    try:
        rc = wt.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(rc))
        w = rc.right - rc.left
        h = rc.bottom - rc.top
        if w <= 0 or h <= 0:
            return False, (0, 0)

        vis = wt.RECT()
        has_vis = False
        try:
            if ctypes.windll.dwmapi.DwmGetWindowAttribute(hwnd, 9, ctypes.byref(vis), ctypes.sizeof(vis)) == 0:
                has_vis = (vis.right > vis.left and vis.bottom > vis.top)
        except Exception:
            pass

        hdc_wnd = user32.GetWindowDC(hwnd)
        hdc_mem = gdi32.CreateCompatibleDC(hdc_wnd)
        hbmp = gdi32.CreateCompatibleBitmap(hdc_wnd, w, h)
        old = gdi32.SelectObject(hdc_mem, hbmp)
        try:
            user32.PrintWindow(hwnd, hdc_mem, 2)  # PW_RENDERFULLCONTENT
            class BITMAPINFOHEADER(ctypes.Structure):
                _fields_ = [
                    ('biSize', wt.DWORD), ('biWidth', wt.LONG), ('biHeight', wt.LONG),
                    ('biPlanes', wt.WORD), ('biBitCount', wt.WORD), ('biCompression', wt.DWORD),
                    ('biSizeImage', wt.DWORD), ('biXPelsPerMeter', wt.LONG), ('biYPelsPerMeter', wt.LONG),
                    ('biClrUsed', wt.DWORD), ('biClrImportant', wt.DWORD),
                ]
            bmi = BITMAPINFOHEADER()
            bmi.biSize = ctypes.sizeof(BITMAPINFOHEADER)
            bmi.biWidth = w
            bmi.biHeight = -h
            bmi.biPlanes = 1
            bmi.biBitCount = 32
            bmi.biCompression = 0
            buf = ctypes.create_string_buffer(w * h * 4)
            gdi32.GetDIBits(hdc_mem, hbmp, 0, h, buf, ctypes.byref(bmi), 0)
            img = Image.frombuffer('RGBA', (w, h), buf, 'raw', 'BGRA', 0, 1).convert('RGB')
            if has_vis:
                cx1 = max(0, vis.left - rc.left)
                cy1 = max(0, vis.top - rc.top)
                cx2 = min(w, vis.right - rc.left)
                cy2 = min(h, vis.bottom - rc.top)
                if cx2 > cx1 and cy2 > cy1:
                    img = img.crop((cx1, cy1, cx2, cy2))
            os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
            img.save(out_path, 'PNG')
            return True, img.size
        finally:
            gdi32.SelectObject(hdc_mem, old)
            gdi32.DeleteObject(hbmp)
            gdi32.DeleteDC(hdc_mem)
            user32.ReleaseDC(hwnd, hdc_wnd)
    finally:
        _restore_thread_dpi(prev_dpi)


def _get_clipboard_text():
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    user32.GetClipboardData.restype = ctypes.c_void_p
    if not user32.OpenClipboard(0):
        return None
    try:
        h = user32.GetClipboardData(13)  # CF_UNICODETEXT
        if not h:
            return ''
        p = kernel32.GlobalLock(h)
        if not p:
            return ''
        try:
            return ctypes.wstring_at(p)
        finally:
            kernel32.GlobalUnlock(h)
    finally:
        user32.CloseClipboard()


def _set_clipboard_text(text):
    user32 = ctypes.windll.user32
    kernel32 = ctypes.windll.kernel32
    kernel32.GlobalAlloc.argtypes = [wt.UINT, ctypes.c_size_t]
    kernel32.GlobalAlloc.restype = ctypes.c_void_p
    kernel32.GlobalLock.argtypes = [ctypes.c_void_p]
    kernel32.GlobalLock.restype = ctypes.c_void_p
    kernel32.GlobalUnlock.argtypes = [ctypes.c_void_p]
    user32.SetClipboardData.argtypes = [wt.UINT, ctypes.c_void_p]
    user32.SetClipboardData.restype = ctypes.c_void_p
    if not user32.OpenClipboard(0):
        return False
    try:
        user32.EmptyClipboard()
        data = (str(text) + '\0').encode('utf-16-le')
        h = kernel32.GlobalAlloc(0x0042, len(data))
        if not h:
            return False
        p = kernel32.GlobalLock(h)
        ctypes.memmove(p, data, len(data))
        kernel32.GlobalUnlock(h)
        user32.SetClipboardData(13, h)
        return True
    finally:
        user32.CloseClipboard()


def _resolve_turbo_macro(wb, target):
    """フォーム名またはマクロ名から 'BookName'!Module.OpenMacro を解決する"""
    if '!' in target or '.' in target:
        return target if '!' in target else f"'{wb.Name}'!{target}"
    ident = turbo_ident(target, 'フォーム')
    mod_cand = f'TB_{ident}'[:31]
    mac_cand = f'{ident}をターボで開く'
    names = {c.Name.lower(): c.Name for c in wb.VBProject.VBComponents}
    if mod_cand.lower() in names:
        return f"'{wb.Name}'!{names[mod_cand.lower()]}.{mac_cand}"
    # マクロ名そのまま指定の場合
    for c in wb.VBProject.VBComponents:
        if c.Type == 1:
            cm = c.CodeModule
            txt = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
            if re.search(rf'(?im)^\s*Public\s+Sub\s+{re.escape(target)}\b', txt):
                return f"'{wb.Name}'!{c.Name}.{target}"
    return f"'{wb.Name}'!{target}"


def _fg_window_info():
    """現在の最前面ウィンドウ情報を返す（フォーカス飛び自動検出用）"""
    user32 = ctypes.windll.user32
    h = user32.GetForegroundWindow()
    tb = ctypes.create_unicode_buffer(256)
    cb = ctypes.create_unicode_buffer(128)
    if h:
        user32.GetWindowTextW(h, tb, 256)
        user32.GetClassNameW(h, cb, 128)
    return {'hwnd': int(h or 0), 'class': cb.value, 'title': tb.value}


def _parse_turbo_test_script(script_path_or_dict):
    """form-test 互換スタイルの turbo-test 台本（JSON/dict）を (target, actions, opts) へ展開する"""
    if isinstance(script_path_or_dict, dict):
        data = script_path_or_dict
    else:
        with open(script_path_or_dict, 'r', encoding='utf-8') as f:
            data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError('台本の最上位はオブジェクトである必要があります')
    target = data.get('form') or data.get('macro') or data.get('target') or ''
    if not target:
        raise ValueError('台本に form または macro を指定してください')
    actions = []
    for st in (data.get('steps') or []):
        if not isinstance(st, dict):
            continue
        if 'set' in st:
            v = st['set']
            if isinstance(v, dict):
                for k, val in v.items():
                    actions.append(('set', f'{k}={val}'))
            else:
                actions.append(('set', str(v)))
        elif 'click' in st:
            actions.append(('click', str(st['click'])))
        elif 'rclick' in st:
            actions.append(('rclick', str(st['rclick'])))
        elif 'key' in st:
            actions.append(('key', str(st['key'])))
        elif 'child' in st:
            c = st['child']
            if isinstance(c, dict):
                btn = str(c.get('open') or c.get('click') or '')
                cbtn = str(c.get('close') or '')
                actions.append(('child', f'{btn}:{cbtn}' if cbtn else btn))
            else:
                actions.append(('child', str(c)))
        elif 'expect_state' in st:
            actions.append(('expect_state', st['expect_state']))
        elif 'expect_cell' in st:
            actions.append(('expect_cell', st['expect_cell']))
        elif 'expect_rows' in st:
            actions.append(('expect_rows', int(st['expect_rows'])))
        elif 'expect_msg' in st:
            actions.append(('expect_msg', str(st['expect_msg'])))
        elif 'close' in st:
            actions.append(('close', str(st['close'])))
    opts = {
        'keep': bool(data.get('keep', False)),
        'expect_vbe': bool(data.get('expect_vbe', False)),
        'measure_reuse': bool(data.get('measure_reuse', True)),
        'out_png': data.get('out_png'),
        'strict': bool(data.get('strict', False)),
    }
    return target, actions, opts


def _drive_live_turbo_session(xl, wb, macro_spec, out_png=None, actions=(), measure_reuse=False, expect_vbe=False):
    """本物の Excel + TurboWV2 窓を起動し、CDP 監査・撮影・対話操作・子モーダル＆フォーカス復帰検証・2回目速度計測を行う"""
    user32 = ctypes.windll.user32
    excel_hwnd = int(getattr(xl, 'Hwnd', 0) or 0)
    tt_dir = os.path.join(os.environ['TEMP'], 'turbo_test')
    os.makedirs(tt_dir, exist_ok=True)

    # 既存の温め窓で別ポートが固定されないよう一度解放してからテスト用 CDP ポートを開く
    try:
        xl.Run(f"'{wb.Name}'!{TURBO_RUNTIME_NAME}.完全に片付ける")
    except Exception:
        pass
    if expect_vbe:
        try:
            xl.VBE.MainWindow.Visible = False
        except Exception:
            pass
    if excel_hwnd:
        try:
            user32.SetForegroundWindow(excel_hwnd)
        except Exception:
            pass

    port = _free_port()
    prof_dir = tempfile.mkdtemp(prefix='tb_wv2_test_')
    hwnd_file = os.path.join(tt_dir, 'Hwnd.txt')
    hwnd1_file = os.path.join(tt_dir, 'Hwnd_1.txt')
    res_file = os.path.join(tt_dir, 'Result.txt')
    res_mode_file = os.path.join(tt_dir, 'Resident.txt')

    def _clean_tt():
        for fn in ('Port.txt', 'Profile.txt', 'Hwnd.txt', 'Hwnd_0.txt', 'Hwnd_1.txt',
                   'Hwnd_2.txt', 'Hwnd_3.txt', 'Result.txt', 'Resident.txt'):
            p = os.path.join(tt_dir, fn)
            if os.path.exists(p):
                try:
                    os.remove(p)
                except Exception:
                    pass

    def _list_cdp_targets():
        try:
            return json.loads(urllib.request.urlopen(f'http://127.0.0.1:{port}/json/list', timeout=1.5).read().decode())
        except Exception:
            return []

    _clean_tt()
    Path(os.path.join(tt_dir, 'Port.txt')).write_text(str(port), encoding='ascii')
    Path(os.path.join(tt_dir, 'Profile.txt')).write_text(prof_dir, encoding='utf-8')

    orig_clip = _get_clipboard_text()
    sentinel = f'TURBO_CLIP_SAFE_{int(time.time() * 1000)}'
    _set_clipboard_text(sentinel)

    report = {'ok': False, 'excel_hwnd': excel_hwnd, 'child_checks': []}

    def _worker():
        prev_dpi = _with_per_monitor_dpi()
        try:
            _worker_body()
        finally:
            _restore_thread_dpi(prev_dpi)

    def _worker_body():
        t0 = time.time()
        hwnd = 0
        while time.time() - t0 < 20.0:
            if os.path.exists(hwnd_file):
                try:
                    v = int(Path(hwnd_file).read_text(encoding='ascii').strip())
                    if v and user32.IsWindowVisible(v):
                        hwnd = v
                        break
                except Exception:
                    pass
            time.sleep(0.03)
        if not hwnd:
            report['error'] = 'WebView2 窓が表示されませんでした'
            return
        report['hwnd'] = hwnd
        fg_open = _fg_window_info()
        report['fg_on_open'] = fg_open
        report['was_foreground'] = (fg_open['hwnd'] == hwnd)
        wr = wt.RECT()
        cr = wt.RECT()
        user32.GetWindowRect(hwnd, ctypes.byref(wr))
        user32.GetClientRect(hwnd, ctypes.byref(cr))
        report['win_px'] = [wr.right - wr.left, wr.bottom - wr.top]
        report['cli_px'] = [cr.right - cr.left, cr.bottom - cr.top]
        report['dpi'] = user32.GetDpiForWindow(hwnd)

        # CDP 接続して描画確定＆レイアウト監査
        ws = None
        try:
            t_cdp = time.time()
            ws_url = None
            while time.time() - t_cdp < 6.0:
                for t in _list_cdp_targets():
                    if t.get('type') == 'page' and 'about:blank' not in t.get('url', ''):
                        ws_url = t.get('webSocketDebuggerUrl')
                        break
                if ws_url:
                    break
                time.sleep(0.05)

            if ws_url:
                ws = _MiniWs(ws_url, timeout=5.0)
                for _ in range(40):
                    if ws.eval_js('Boolean(window.__turboReady)') is True:
                        break
                    time.sleep(0.05)
                ws.call('Runtime.evaluate', {
                    'expression': 'new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))',
                    'awaitPromise': True,
                })
                time.sleep(0.08)
                audit_json = ws.eval_js('JSON.stringify(window.__turboAudit())')
                if audit_json:
                    report['audit'] = json.loads(audit_json)
                state_json = ws.eval_js('JSON.stringify(window.__turboState())')
                if state_json:
                    report['initial_state'] = json.loads(state_json)

                # 指定アクションの実行（set / click / rclick / key / child）
                step_results = []
                for act_kind, act_arg in actions:
                    if not user32.IsWindowVisible(hwnd):
                        break
                    if act_kind == 'set':
                        k, v = act_arg.split('=', 1)
                        ws.eval_js(f'window.__turboApply({json.dumps({k: v})})')
                        base_k = k[:-6] if k.endswith('.__idx') else k
                        if '.' not in base_k:
                            js_fire = f"""(() => {{
                                const el = document.querySelector('[data-ctl=' + JSON.stringify({json.dumps(base_k)}) + ']');
                                if (!el) return '';
                                const kd = el.dataset.kind || '';
                                const ev = (kd === 'CheckBox' || kd === 'OptionButton' || kd === 'ToggleButton' || kd === 'ListBox')
                                    ? (el.dataset.click || el.dataset.change || '')
                                    : (el.dataset.change || '');
                                if (ev && window.__turboSend) {{ window.__turboSend(ev); return ev; }}
                                return '';
                            }})()"""
                            fired = ws.eval_js(js_fire)
                            time.sleep(0.15 if fired else 0.08)
                        else:
                            time.sleep(0.08)
                    elif act_kind == 'click':
                        js_click = f"""(() => {{
                            const el = document.querySelector('[data-ctl=' + JSON.stringify({json.dumps(act_arg)}) + ']');
                            if (!el) return 'not_found';
                            el.click();
                            return 'clicked';
                        }})()"""
                        r = ws.eval_js(js_click)
                        time.sleep(0.20)
                        step_results.append((f'click:{act_arg}', r, bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'rclick':
                        cname, row_s = (act_arg.split(':', 1) + ['0'])[:2]
                        ridx = int(row_s) if row_s.isdigit() else 0
                        js_rc = f"""(() => {{
                            const el = document.querySelector('[data-ctl=' + JSON.stringify({json.dumps(cname)}) + ']');
                            if (!el) return 'not_found';
                            const rows = el.querySelectorAll('.tb-lb-row');
                            const target = rows.length ? rows[Math.min({ridx}, rows.length - 1)] : el;
                            const rc = target.getBoundingClientRect();
                            target.dispatchEvent(new MouseEvent('contextmenu', {{
                                bubbles: true, cancelable: true, button: 2,
                                clientX: rc.left + 8, clientY: rc.top + 5
                            }}));
                            return 'rclicked';
                        }})()"""
                        r = ws.eval_js(js_rc)
                        time.sleep(0.25)
                        step_results.append((f'rclick:{act_arg}', r, bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'key':
                        cname, kspec = act_arg.split(':', 1)
                        try:
                            kc = _resolve_key_code(kspec)
                        except ValueError as ve:
                            step_results.append((f'key:{act_arg}', f'FAIL({ve})', bool(user32.IsWindowVisible(hwnd))))
                            continue
                        js_key = f"""(() => {{
                            const el = document.querySelector('[data-ctl=' + JSON.stringify({json.dumps(cname)}) + ']');
                            if (!el) return 'not_found';
                            const tgt = (el.dataset.kind === 'ComboBox' && el.tagName !== 'SELECT') ? (el.querySelector('.tb-cmb-inp') || el) : el;
                            tgt.focus();
                            tgt.dispatchEvent(new KeyboardEvent('keydown', {{keyCode: {kc}, which: {kc}, bubbles: true, cancelable: true}}));
                            return 'dispatched';
                        }})()"""
                        r = ws.eval_js(js_key)
                        time.sleep(0.18)
                        step_results.append((f'key:{act_arg}', r if r == 'dispatched' else f'FAIL({r})', bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'expect_state':
                        st_now_s = ws.eval_js('JSON.stringify(window.__turboState ? window.__turboState() : {})')
                        st_now = json.loads(st_now_s) if st_now_s else {}
                        ok_st, mm = _check_turbo_expect_state(st_now, act_arg)
                        step_results.append((f'expect_state', 'PASS' if ok_st else 'FAIL(' + '; '.join(mm) + ')', bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'expect_cell':
                        from vbam_formtest import execute_step as _ft_exec
                        ok_c, msg_c = _ft_exec({'expect_cell': act_arg}, len(step_results) + 1, wb)
                        step_results.append(('expect_cell', 'PASS' if ok_c else f'FAIL({msg_c})', bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'expect_rows':
                        from vbam_formtest import execute_step as _ft_exec
                        ok_r, msg_r = _ft_exec({'expect_rows': act_arg}, len(step_results) + 1, wb)
                        step_results.append((f'expect_rows:{act_arg}', 'PASS' if ok_r else f'FAIL({msg_r})', bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'expect_msg':
                        from vbam_formtest import execute_step as _ft_exec
                        ok_m, msg_m = _ft_exec({'expect_msg': act_arg}, len(step_results) + 1, wb)
                        step_results.append((f'expect_msg', 'PASS' if ok_m else f'FAIL({msg_m})', bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'close':
                        if user32.IsWindowVisible(hwnd):
                            user32.PostMessageW(hwnd, 0x0010, 0, 0)
                            time.sleep(0.15)
                        step_results.append((f'close:{act_arg}', 'PASS' if not user32.IsWindowVisible(hwnd) else 'FAIL(still_open)', bool(user32.IsWindowVisible(hwnd))))
                    elif act_kind == 'child':
                        btn_name, close_btn = (act_arg.split(':', 1) + [''])[:2]
                        chk = {'open_btn': btn_name, 'ok': False}
                        t_ch0 = time.perf_counter()
                        r_open = ws.eval_js(f"""(() => {{
                            const el = document.querySelector('[data-ctl=' + JSON.stringify({json.dumps(btn_name)}) + ']');
                            if (!el) return 'not_found';
                            el.click();
                            return 'clicked';
                        }})()""")
                        chk['click'] = r_open
                        ch_hwnd = 0
                        if r_open == 'clicked':
                            t_w = time.time()
                            while time.time() - t_w < 8.0:
                                if os.path.exists(hwnd1_file):
                                    try:
                                        v1 = int(Path(hwnd1_file).read_text(encoding='ascii').strip())
                                        if v1 and user32.IsWindowVisible(v1):
                                            ch_hwnd = v1
                                            break
                                    except Exception:
                                        pass
                                time.sleep(0.02)
                        chk['open_sec'] = round(time.perf_counter() - t_ch0, 3)
                        chk['child_hwnd'] = ch_hwnd
                        if ch_hwnd:
                            time.sleep(0.18)
                            chk['parent_visible'] = bool(user32.IsWindowVisible(hwnd))
                            chk['parent_locked'] = not bool(user32.IsWindowEnabled(hwnd))
                            chk['child_visible'] = bool(user32.IsWindowVisible(ch_hwnd))
                            # 子ウィンドウの CDP へ接続し、はみ出し監査と終了ボタンクリックを実行
                            ch_ws_url = None
                            t_c2 = time.time()
                            while time.time() - t_c2 < 4.0:
                                for t in _list_cdp_targets():
                                    if t.get('type') == 'page' and t.get('webSocketDebuggerUrl') != ws_url and 'about:blank' not in t.get('url', ''):
                                        ch_ws_url = t.get('webSocketDebuggerUrl')
                                        break
                                if ch_ws_url:
                                    break
                                time.sleep(0.03)
                            closed_by = 'wm_close'
                            if ch_ws_url:
                                ch_ws = _MiniWs(ch_ws_url, timeout=5.0)
                                try:
                                    for _ in range(30):
                                        if ch_ws.eval_js('Boolean(window.__turboReady)') is True:
                                            break
                                        time.sleep(0.03)
                                    caud = ch_ws.eval_js('JSON.stringify(window.__turboAudit ? window.__turboAudit() : {})')
                                    if caud:
                                        chk['child_audit'] = json.loads(caud)
                                    if close_btn:
                                        rc_btn = ch_ws.eval_js(f"""(() => {{
                                            const b = document.querySelector('[data-ctl=' + JSON.stringify({json.dumps(close_btn)}) + ']');
                                            if (!b) return 'not_found';
                                            b.click();
                                            return 'clicked:' + b.dataset.ctl;
                                        }})()""")
                                    else:
                                        rc_btn = ch_ws.eval_js("""(() => {
                                            const btns = Array.from(document.querySelectorAll('button, input[type="button"]'));
                                            const b = btns.find(el => /[終閉]/.test((el.textContent || el.value || '').replace(/\\s+/g, '')));
                                            if (!b) return 'not_found';
                                            b.click();
                                            return 'clicked:' + (b.dataset.ctl || b.textContent.trim());
                                        })()""")
                                    closed_by = rc_btn
                                finally:
                                    ch_ws.close()
                            if not str(closed_by).startswith('clicked:'):
                                user32.PostMessageW(ch_hwnd, 0x0010, 0, 0)
                            t_wc = time.time()
                            while time.time() - t_wc < 3.0 and user32.IsWindowVisible(ch_hwnd):
                                time.sleep(0.02)
                            time.sleep(0.18)
                            fg_after = _fg_window_info()
                            chk['closed_by'] = closed_by
                            chk['child_closed'] = not bool(user32.IsWindowVisible(ch_hwnd))
                            chk['parent_restored'] = bool(user32.IsWindowVisible(hwnd) and user32.IsWindowEnabled(hwnd))
                            chk['fg_after'] = fg_after
                            chk['fg_is_parent'] = (fg_after['hwnd'] == hwnd)
                            fg_child_ok = chk['fg_is_parent'] if report.get('was_foreground') else True
                            ch_clipped = (chk.get('child_audit') or {}).get('clipped') or []
                            chk['ok'] = bool(
                                chk['parent_visible'] and chk['parent_locked'] and chk['child_closed']
                                and chk['parent_restored'] and fg_child_ok and not ch_clipped
                            )
                        report['child_checks'].append(chk)
                        step_results.append((f'child:{act_arg}', 'PASS' if chk['ok'] else 'FAIL', bool(user32.IsWindowVisible(hwnd))))
                if step_results:
                    report['steps'] = step_results
                if user32.IsWindowVisible(hwnd):
                    st2 = ws.eval_js('JSON.stringify(window.__turboState())')
                    if st2:
                        report['final_state'] = json.loads(st2)
        except Exception as ex:
            report['cdp_error'] = str(ex)
        finally:
            if ws:
                ws.close()

        if out_png and user32.IsWindowVisible(hwnd):
            ok_png, sz = _capture_hwnd_png(hwnd, out_png)
            report['png'] = out_png if ok_png else None
            report['png_size'] = sz

        if user32.IsWindowVisible(hwnd):
            user32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE
        report['ok'] = True

    try:
        th = threading.Thread(target=_worker, daemon=True)
        th.start()
        t_open1 = time.perf_counter()
        xl.Run(macro_spec)
        if os.path.exists(res_mode_file):
            t_wait = time.time()
            while time.time() - t_wait < 15.0 and not os.path.exists(res_file):
                if 'pythoncom' in sys.modules:
                    sys.modules['pythoncom'].PumpWaitingMessages()
                time.sleep(0.05)
        th.join(timeout=10.0)
        report['open1_sec'] = round(time.perf_counter() - t_open1, 3)
        time.sleep(0.12)
        fg_end = _fg_window_info()
        report['fg_after_close'] = fg_end
        if expect_vbe:
            vbe_vis = False
            try:
                vbe_vis = bool(xl.VBE.MainWindow.Visible)
            except Exception:
                pass
            report['vbe_visible'] = vbe_vis
            report['fg_ok'] = bool(vbe_vis and (fg_end['class'] == 'wndclass_desked_gsk' or not report.get('was_foreground')))
        elif report.get('was_foreground'):
            report['fg_ok'] = bool(
                (excel_hwnd and fg_end['hwnd'] == excel_hwnd)
                or fg_end['class'] in ('XLMAIN', 'wndclass_desked_gsk')
            )
        else:
            report['fg_ok'] = True
            report['fg_note'] = 'bg_launch'

        # 2回目の高速再利用（SW_HIDE → SW_SHOW）実測
        if measure_reuse and report.get('ok'):
            if os.path.exists(hwnd_file):
                os.remove(hwnd_file)
            if os.path.exists(res_file):
                os.remove(res_file)
            reuse_box = {}

            def _reuse_closer():
                t0 = time.time()
                while time.time() - t0 < 10.0:
                    if os.path.exists(hwnd_file):
                        try:
                            v = int(Path(hwnd_file).read_text(encoding='ascii').strip())
                            if v and user32.IsWindowVisible(v):
                                reuse_box['shown_at'] = time.perf_counter()
                                time.sleep(0.03)
                                user32.PostMessageW(v, 0x0010, 0, 0)
                                return
                        except Exception:
                            pass
                    time.sleep(0.005)

            th2 = threading.Thread(target=_reuse_closer, daemon=True)
            th2.start()
            t_r0 = time.perf_counter()
            xl.Run(macro_spec)
            if os.path.exists(res_mode_file):
                t_w2 = time.time()
                while time.time() - t_w2 < 5.0 and not os.path.exists(res_file):
                    time.sleep(0.02)
            th2.join(timeout=5.0)
            if 'shown_at' in reuse_box:
                report['reuse_sec'] = round(reuse_box['shown_at'] - t_r0, 3)
            else:
                report['reuse_sec'] = round(time.perf_counter() - t_r0, 3)

        after_clip = _get_clipboard_text()
        report['clip_ok'] = (after_clip == sentinel)
    finally:
        if orig_clip is not None:
            _set_clipboard_text(orig_clip)
        try:
            xl.Run(f"'{wb.Name}'!{TURBO_RUNTIME_NAME}.完全に片付ける")
        except Exception:
            pass
        _clean_tt()
        shutil.rmtree(prof_dir, ignore_errors=True)

    return report


# ============================================================
#  CLI コマンド群
# ============================================================

def cmd_turbo_module(args):
    """TurboWV2 ランタイムをアクティブブックへ入れる・更新する"""
    xl, wb = get_workbook(None)
    st = ensure_turbo_runtime(wb)
    words = {'same': '最新です', 'added': '入れました', 'updated': '更新しました', 'failed': '入れられませんでした'}
    print(f'VBA ターボ基盤 {TURBO_RUNTIME_NAME}（版 {TURBO_RUNTIME_VERSION}）: {wb.Name} に{words[st]}')
    return st != 'failed'


def cmd_turbo_from_userform(args):
    """UserForm を VBA ターボ（WebView2 専用）へ変換し、VBE 全体コンパイルまで保証する"""
    import form_inspect
    t0 = time.time()
    pos = list(args.posargs or [])
    if not pos:
        print(f'使い方: turbo-from-userform <フォーム名> [--name 名前] [--theme 名前] [--resident] [--with-modules] [--overwrite] [--png] [--test]')
        return False
    theme = (getattr(args, 'theme', None) or 'standard').strip().lower()
    if theme not in _TURBO_THEMES:
        print(f'エラー: テーマ「{theme}」はありません（選べるテーマ: {_TURBO_THEME_WORDS}）')
        return False
    form_name = pos[0]
    xl, wb = get_workbook(None)
    if not wb.Path:
        print('エラー: 先にブックを保存してください（HTML を同じフォルダに置きます）')
        return False
    comp, owner = _find_userform(xl, wb, form_name)
    if comp is None:
        print(f"エラー: UserForm '{form_name}' が見つかりません")
        return False
    if comp.Designer is None:
        print(f"エラー: UserForm '{comp.Name}' が表示中またはメモリロード中のためデザイナーを読めません（閉じてから実行してください。ランタイムだけ更新するなら turbo-module で即反映できます）")
        return False
    owner_name = owner.Name if owner is not None else wb.Name

    base = getattr(args, 'name', None) or comp.Name
    ident = turbo_ident(base, 'フォーム')
    module_name = f'TB_{ident}'[:31]
    open_macro = f'{ident}をターボで開く'
    dispatch_macro = f'{ident}のターボ窓口'
    for nm in (module_name, open_macro, dispatch_macro):
        why = check_vba_identifier(nm)
        if why:
            print(f'エラー: {why}（--name で名前を変えてください）')
            return False

    html_file = _html_filename(base + '_turbo')
    html_path = os.path.join(wb.Path, html_file)
    if os.path.exists(html_path):
        if not getattr(args, 'overwrite', False):
            print(f'エラー: {html_path} が既にあります（上書きするなら --overwrite）')
            return False
        os.makedirs(BACKUP_DIR, exist_ok=True)
        bk = os.path.join(BACKUP_DIR, f'{os.path.splitext(html_file)[0]}_{time.strftime("%Y%m%d_%H%M%S")}.html')
        shutil.copy2(html_path, bk)
        print(f'前の HTML の控え: {bk}')

    info = form_inspect.get_form_info(comp)
    controls = form_inspect.collect_controls(comp)
    info, controls = enrich_form_and_controls(comp, info, controls)
    cm = comp.CodeModule
    code = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
    resident = bool(getattr(args, 'resident', False) or (info.get('show_modal') is False))
    active_set = set(getattr(args, '_active', ()) or ()) | {comp.Name}
    as_child = bool(getattr(args, '_as_child', False))

    child_forms, child_comps = _collect_child_forms(wb, owner, comp, code, active_set)

    vba_src, event_meta, controls, used_children = build_turbo_module(
        module_name, open_macro, dispatch_macro, html_file, comp.Name, info, controls, code,
        resident=resident, child_forms=child_forms, as_child=as_child
    )
    html_doc, w_px, h_px = build_turbo_html(str(info.get('caption') or base), info, controls, event_meta, theme=theme)

    # 実際に呼ばれる子フォームがあれば先に再帰変換する
    converted_children = []
    for cfn in sorted(used_children):
        cinfo = child_forms[cfn]
        have_mod = any(x.Name.lower() == cinfo['module'].lower() for x in wb.VBProject.VBComponents)
        c_html = os.path.join(wb.Path, _html_filename(cfn + '_turbo'))
        if have_mod and os.path.exists(c_html) and not getattr(args, 'overwrite', False):
            converted_children.append(f"{cfn}（変換済みを利用）")
            continue
        sub_ns = SimpleNamespace(
            posargs=[cfn], name=None, theme=theme, resident=False,
            with_modules=bool(getattr(args, 'with_modules', False)),
            overwrite=True, png=False, test_flag=False,
            _active=active_set, _as_child=True, _skip_compile=True,
        )
        if cmd_turbo_from_userform(sub_ns):
            converted_children.append(f"{cfn} → {cinfo['module']}.{cinfo['macro']}")

    with_mods = bool(getattr(args, 'with_modules', False))
    vba_src, deps, copied, foreign = _resolve_cross_book_deps(owner, wb, comp, vba_src, with_modules=with_mods)

    st = ensure_turbo_runtime(wb)
    if st == 'failed':
        print(f'エラー: {TURBO_RUNTIME_NAME} の導入に失敗しました')
        return False

    Path(html_path).write_text(html_doc, encoding='utf-8')
    if not _import_vba_module(wb, vba_src, module_name):
        print(f'エラー: 生成モジュール {module_name} の取り込みに失敗しました')
        return False

    if getattr(args, '_skip_compile', False):
        dropped, compile_err = [], None
    else:
        dropped, compile_err = _compile_turbo_until_clean(xl, wb, module_name, vba_src, copied=copied)

    dt = time.time() - t0
    print(f'===== turbo-from-userform: {comp.Name}（{owner_name}）→ VBA ターボ（{dt:.2f} 秒）=====')
    bg_disp = info.get("back_color", "#f0f0f0") if theme == 'standard' else _TURBO_THEMES[theme]['meta'].get('bg', info.get("back_color", "#f0f0f0"))
    print(f'HTML: {html_path}（{w_px}×{h_px}px / テーマ {theme} / 背景 {bg_disp} / コントロール {len(controls)} 個）')
    print(f'マクロ: {module_name}.{open_macro}（モード: {"常駐" if resident else "モーダル"}）')
    print(f'ランタイム: {TURBO_RUNTIME_NAME} {TURBO_RUNTIME_VERSION}（{st}）')
    if converted_children:
        print('一緒に変換した子フォーム: ' + '・'.join(converted_children))
    if copied:
        print(f'一緒に写した依存モジュール ({len(copied)} 個): ' + '・'.join(copied))
    if foreign:
        print(f'元ブック専用の参照行 ({len(foreign)} 本) をコメント化しました' +
              (f'（一緒に写すなら --with-modules: {"・".join(deps[:8])}）' if deps and not copied else ''))
    if dropped:
        print(f'コンパイル通過のためコメント化した行 ({len(dropped)} 本):')
        for p, ln, why in dropped[:10]:
            print(f'  - {p}: {ln} （{why}）')
    if compile_err:
        print(f'全体コンパイル: NG（{compile_err}）')
        return False
    print('全体コンパイル: PASS')

    ok = True
    if getattr(args, 'png', False):
        ok = cmd_turbo_shot(SimpleNamespace(posargs=[f'{module_name}.{open_macro}'], out_opt=None)) and ok
    if getattr(args, 'test_flag', False):
        ok = cmd_turbo_test(SimpleNamespace(posargs=[f'{module_name}.{open_macro}'], click=[], key=[], set_vals=[], keep=False)) and ok
    return ok


def cmd_turbo_shot(args):
    """本物の WebView2 ネイティブ窓を起動して PrintWindow 撮影＋DOM はみ出し・DPI 整合を検査する"""
    pos = list(args.posargs or [])
    if not pos:
        print('使い方: turbo-shot <フォーム名またはマクロ名> [--out 画像.png]')
        return False
    xl, wb = get_workbook(None)
    macro_spec = _resolve_turbo_macro(wb, pos[0])
    out_png = getattr(args, 'out_opt', None) or TURBO_SHOT_FILE
    rep = _drive_live_turbo_session(xl, wb, macro_spec, out_png=out_png, actions=(), measure_reuse=False)
    if not rep.get('ok'):
        print(f"✗ turbo-shot 失敗: {rep.get('error') or rep}")
        return False
    aud = rep.get('audit') or {}
    clipped = aud.get('clipped') or []
    print(f"===== turbo-shot: {macro_spec} =====")
    print(f"画像: {rep.get('png')}（外寸 {rep['win_px'][0]}×{rep['win_px'][1]}px / 内寸 {rep['cli_px'][0]}×{rep['cli_px'][1]}px / DPI {rep['dpi']}）")
    if aud:
        print(f"WebView2 内部: {aud.get('innerW')}×{aud.get('innerH')} CSS px / DPR {aud.get('dpr'):.3f} / スクロールずれ {aud.get('scrollTop')}px")
    if clipped:
        print(f"⚠ はみ出し検出 ({len(clipped)} 件): " + '・'.join(f"{c['name']}{c['rect']}" for c in clipped[:8]))
        return False
    print('✓ はみ出し 0 件・スクロールずれ 0px・クリップボード無汚染')
    return True


def _collect_turbo_actions(args):
    actions = []
    for sv in (getattr(args, 'set_vals', None) or []):
        if '=' in sv:
            actions.append(('set', sv))
    for ch in (getattr(args, 'child', None) or []):
        actions.append(('child', ch))
    for ky in (getattr(args, 'key', None) or []):
        if ':' in ky:
            actions.append(('key', ky))
    for rc in (getattr(args, 'rclick', None) or []):
        actions.append(('rclick', rc))
    for ck in (getattr(args, 'click', None) or []):
        actions.append(('click', ck))
    return actions


def _collect_turbo_lint_issues(aud):
    """__turboAudit() 結果から form-lint 互換の所見リストを (errors, warnings) で返す"""
    aud = aud or {}
    errors = []
    warnings = []
    clipped = aud.get('clipped') or []
    if clipped:
        errors.append('はみ出し: ' + '・'.join(f"{c['name']}{c['rect']}" for c in clipped[:8]))
    scroll_top = aud.get('scrollTop', 0) or 0
    if abs(scroll_top) > 1:
        errors.append(f'スクロールずれ: {scroll_top}px')
    for ov in (aud.get('overlaps') or [])[:8]:
        warnings.append(f"重なり: {ov['a']}×{ov['b']} ({ov['ox']}×{ov['oy']}px)")
    for tc in (aud.get('text_clipped') or [])[:8]:
        warnings.append(f"字切れ: {tc['name']} ('{tc['text']}' {tc['sw']}x{tc['sh']} > {tc['cw']}x{tc['ch']})")
    for lc in (aud.get('low_contrast') or [])[:8]:
        warnings.append(f"コントラスト比不足: {lc['name']} ({lc['ratio']} < 4.5)")
    if aud and aud.get('has_cancel') is False:
        warnings.append('Cancel(Esc) のボタンが未設定')
    for da in (aud.get('dup_accel') or []):
        warnings.append(f"Accelerator '{da['key']}' 重複: {', '.join(da['names'])}")
    for bm in (aud.get('btn_height_mismatch') or []):
        warnings.append(f"同じ行のボタン高さ不揃い: {bm['heights']} ({', '.join(bm['names'])})")
    return errors, warnings


def cmd_turbo_test(args):
    """本物の WebView2 窓で実機操作・form-lint 相当監査・子モーダル＆フォーカス復帰・2回目速度・クリップボード保護・セル復元を検証する"""
    from vbam_htmlform import diff, restore, snapshot
    pos = list(args.posargs or [])
    if not pos:
        print('使い方: turbo-test <フォーム名|マクロ名|台本.json> [--set 欄=値] [--click 欄] [--rclick 欄[:行]] [--key 欄:キー] [--child 開くボタン[:閉じるボタン]] [--expect-vbe] [--strict] [--no-reuse] [--keep]')
        return False
    xl, wb = get_workbook(None)
    keep = bool(getattr(args, 'keep', False))
    expect_vbe = bool(getattr(args, 'expect_vbe', False))
    strict = bool(getattr(args, 'strict', False))
    measure_reuse = not bool(getattr(args, 'no_reuse', False))
    out_png = getattr(args, 'out_opt', None)
    if pos[0].lower().endswith('.json') and os.path.exists(pos[0]):
        target, actions, opts = _parse_turbo_test_script(pos[0])
        keep = keep or opts['keep']
        expect_vbe = expect_vbe or opts['expect_vbe']
        strict = strict or opts.get('strict', False)
        if not opts['measure_reuse']:
            measure_reuse = False
        out_png = out_png or opts['out_png']
        actions.extend(_collect_turbo_actions(args))
    else:
        target = pos[0]
        actions = _collect_turbo_actions(args)
    macro_spec = _resolve_turbo_macro(wb, target)

    before = snapshot(wb)
    rep = _drive_live_turbo_session(
        xl, wb, macro_spec, out_png=out_png, actions=actions,
        measure_reuse=measure_reuse, expect_vbe=expect_vbe,
    )
    after = snapshot(wb)
    changes = diff(before, after)
    if changes and not keep:
        restore(wb, before, changes)

    if not rep.get('ok'):
        print(f"✗ turbo-test 失敗: {rep.get('error') or rep}")
        return False
    aud = rep.get('audit') or {}
    lint_errs, lint_warns = _collect_turbo_lint_issues(aud)
    clipped = aud.get('clipped') or []
    reuse_sec = rep.get('reuse_sec')
    clip_ok = rep.get('clip_ok', False)
    fg_ok = rep.get('fg_ok', True)
    fg_end = rep.get('fg_after_close') or {}
    child_checks = rep.get('child_checks') or []
    child_ok = all(c.get('ok') for c in child_checks)
    step_list = rep.get('steps') or []
    steps_ok = all(not str(st_res).startswith('FAIL') and st_res != 'not_found' for _, st_res, _ in step_list)
    print(f"===== turbo-test: {macro_spec} =====")
    reuse_txt = f" ／ 2回目再利用表示: {reuse_sec} 秒" if reuse_sec is not None else ""
    print(f"初回起動〜終了: {rep.get('open1_sec')} 秒{reuse_txt}")
    fg_label = 'SKIP(背面起動)' if rep.get('fg_note') == 'bg_launch' else ('PASS' if fg_ok else 'FAIL')
    print(f"クリップボード保護: {'PASS' if clip_ok else 'FAIL'} ／ はみ出し: {len(clipped)} 件 ／ 終了後フォーカス復帰: {fg_label}（{fg_end.get('class') or '-'}: {fg_end.get('title') or '-'}）")
    if lint_errs or lint_warns:
        print(f"見た目監査 (form-lint 相当): エラー {len(lint_errs)} 件 ／ 注意 {len(lint_warns)} 件")
        for msg in lint_errs:
            print(f"  [!] {msg}")
        for msg in lint_warns:
            print(f"  [△] {msg}")
    for st_name, st_res, still_open in step_list:
        print(f"  - 操作 {st_name}: {st_res}（操作後の窓状態: {'開いたまま' if still_open else '閉じた'}）")
    for ch in child_checks:
        print(f"  - 子モーダル[{ch['open_btn']}]: {'PASS' if ch['ok'] else 'FAIL'}（起動 {ch.get('open_sec')}s / 親ロック={ch.get('parent_locked')} / 終了={ch.get('closed_by')} / 親へフォーカス復帰={ch.get('fg_is_parent')}）")
    if changes:
        print(f"変更されたセル: {len(changes)} 箇所（{'保持' if keep else 'テスト後に自動復元済み'}）")
    lint_ok = (not lint_errs) and (not strict or not lint_warns)
    ok = bool(clip_ok and lint_ok and fg_ok and child_ok and steps_ok)
    print('✓ turbo-test PASS' if ok else '✗ turbo-test FAIL')
    return ok


def cmd_turbo_check(args):
    """UserForm の変換 → 全体コンパイル → 実窓撮影＆form-lint相当監査 → 実機テスト＆2回目再利用計測＆セル復元を一括実行"""
    from vbam_htmlform import diff, restore, snapshot
    pos = list(args.posargs or [])
    if not pos:
        print('使い方: turbo-check <フォーム名> [--name 名前] [--theme 名前] [--resident] [--with-modules] [--out 画像.png] [--child ボタン] [--strict] [--keep]')
        return False
    xl, wb = get_workbook(None)
    theme = getattr(args, 'theme', None)
    keep = bool(getattr(args, 'keep', False))
    strict = bool(getattr(args, 'strict', False))
    ns_conv = SimpleNamespace(
        posargs=[pos[0]],
        name=getattr(args, 'name', None),
        theme=theme,
        resident=bool(getattr(args, 'resident', False)),
        with_modules=bool(getattr(args, 'with_modules', False)),
        overwrite=True,
        png=False,
        test_flag=False,
    )
    if not cmd_turbo_from_userform(ns_conv):
        return False
    base = getattr(args, 'name', None) or pos[0]
    ident = turbo_ident(base, 'フォーム')
    macro_spec = f"'{wb.Name}'!{('TB_' + ident)[:31]}.{ident}をターボで開く"
    out_png = getattr(args, 'out_opt', None) or TURBO_SHOT_FILE
    actions = _collect_turbo_actions(args)
    expect_vbe = bool(getattr(args, 'expect_vbe', False))
    measure_reuse = not bool(getattr(args, 'no_reuse', False))

    before = snapshot(wb)
    rep = _drive_live_turbo_session(
        xl, wb, macro_spec, out_png=out_png, actions=actions,
        measure_reuse=measure_reuse, expect_vbe=expect_vbe,
    )
    after = snapshot(wb)
    changes = diff(before, after)
    if changes and not keep:
        restore(wb, before, changes)

    if not rep.get('ok'):
        print(f"✗ turbo-check 実機検証失敗: {rep.get('error') or rep}")
        return False
    aud = rep.get('audit') or {}
    lint_errs, lint_warns = _collect_turbo_lint_issues(aud)
    clipped = aud.get('clipped') or []
    clip_ok = rep.get('clip_ok', False)
    fg_ok = rep.get('fg_ok', True)
    child_checks = rep.get('child_checks') or []
    child_ok = all(c.get('ok') for c in child_checks)
    step_list = rep.get('steps') or []
    steps_ok = all(not str(st_res).startswith('FAIL') and st_res != 'not_found' for _, st_res, _ in step_list)
    scroll_top = aud.get('scrollTop', 0)
    print(f"===== turbo-check 実機検証: {base} =====")
    print(f"実窓画像: {rep.get('png')}（外寸 {rep['win_px'][0]}×{rep['win_px'][1]}px / 内寸 {rep['cli_px'][0]}×{rep['cli_px'][1]}px / DPI {rep['dpi']}）")
    if aud:
        print(f"WebView2 ビューポート: {aud.get('innerW')}×{aud.get('innerH')} CSS px / DPR {aud.get('dpr'):.3f} / スクロールずれ {scroll_top}px")
    fg_label = 'SKIP(背面起動)' if rep.get('fg_note') == 'bg_launch' else ('PASS' if fg_ok else 'FAIL')
    print(f"2回目再利用表示: {rep.get('reuse_sec')} 秒 ／ クリップボード保護: {'PASS' if clip_ok else 'FAIL'} ／ 終了後フォーカス復帰: {fg_label} ／ はみ出し: {len(clipped)} 件")
    if lint_errs or lint_warns:
        print(f"見た目監査 (form-lint 相当): エラー {len(lint_errs)} 件 ／ 注意 {len(lint_warns)} 件")
        for msg in lint_errs:
            print(f"  [!] {msg}")
        for msg in lint_warns:
            print(f"  [△] {msg}")
    for st_name, st_res, still_open in step_list:
        print(f"  - 操作 {st_name}: {st_res}（操作後の窓状態: {'開いたまま' if still_open else '閉じた'}）")
    for ch in child_checks:
        print(f"  - 子モーダル[{ch['open_btn']}]: {'PASS' if ch['ok'] else 'FAIL'}（起動 {ch.get('open_sec')}s / 親ロック={ch.get('parent_locked')} / 終了={ch.get('closed_by')} / 親へフォーカス復帰={ch.get('fg_is_parent')}）")
    if changes:
        print(f"変更されたセル: {len(changes)} 箇所（{'保持' if keep else 'テスト後に自動復元済み'}）")
    lint_ok = (not lint_errs) and (not strict or not lint_warns)
    ok = bool(clip_ok and lint_ok and fg_ok and child_ok and steps_ok)
    print('✓ turbo-check 全項目 PASS' if ok else '✗ turbo-check 要確認項目あり')
    return ok
