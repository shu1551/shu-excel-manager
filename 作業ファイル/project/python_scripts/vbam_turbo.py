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
import colorsys
import ctypes
import ctypes.wintypes as wt
import hashlib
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


def _vb_literal_parts(text):
    """1 行の文字列を VBA の文字列リテラルと ChrW の並びにする（CP932 に無い字・タブは ChrW で書く）"""
    out, buf = [], ''
    for ch in text:
        try:
            ok = ch >= ' ' and ch.encode('cp932').decode('cp932') == ch
        except UnicodeError:
            ok = False
        if ok:
            buf += '""' if ch == '"' else ch
            continue
        if buf:
            out.append(f'"{buf}"')
            buf = ''
        u = ch.encode('utf-16-le')
        out += [f'ChrW(&H{int.from_bytes(u[k:k + 2], "little"):X})' for k in range(0, len(u), 2)]
    if buf or not out:
        out.append(f'"{buf}"')
    return out


def _vb_literal(text):
    return ' & '.join(_vb_literal_parts(text))


def _vb_str(text):
    """1行以内の安全な VBA 文字列式（改行を含む場合は vbCrLf で連結）"""
    raw = str(text or '').replace('\r\n', '\n').replace('\r', '\n')
    parts = raw.split('\n')
    return ' & vbCrLf & '.join(_vb_literal(p) for p in parts)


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
                atoms.extend(_vb_literal_parts(seg[pos:pos + 140]))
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


_SHIFT_MASKS = {'fmshiftmask': 1, 'fmctrlmask': 2, 'fmaltmask': 4, 'vbshiftmask': 1, 'vbctrlmask': 2, 'vbaltmask': 4}
_NAV_KEYS = {33, 34, 35, 36, 37, 38, 39, 40}


def _detect_keys_in_body(body):
    """KeyDown / KeyPress 本文から対象キーコードを抽出（特定できなければ '*'）。
    `KeyCode = 13 And (Shift And 2) = 2` のように修飾キーと組で見ている分は '13+2'（Ctrl なしの Enter は普段の動きのまま）"""
    codes = {}
    for ln in body:
        s = _split_code_comment(_mask_strings(ln)[0])[0]
        found = [_VB_KEYS.get(m.group(1).lower()) for m in re.finditer(r'\b(vbKey\w+)\b', s, re.I)]
        found += [int(m.group(1)) for m in re.finditer(r'\b(?:KeyCode|KeyAscii)\s*(?:=|<>)\s*(\d+)\b', s, re.I)]
        m = re.match(r'\s*Case\s+(\d+(?:\s*,\s*\d+)*)\b', s, re.I)
        if m:
            found += [int(x) for x in m.group(1).split(',')]
        m = re.search(r'\bShift\s*(?:And|=)\s*(\d+|\w+Mask)\b', s, re.I)
        mask = (_SHIFT_MASKS.get(m.group(1).lower(), 0) or int(m.group(1) if m.group(1).isdigit() else 0)) if m else 0
        for k in found:
            if k:
                codes[k] = mask if k not in codes or codes[k] == mask else 0
    if not codes:
        return '*'
    return ','.join(f'{k}+{codes[k]}' if codes[k] else str(k) for k in sorted(codes))


def _textbox_keydown_keys(body):
    """TextBox の KeyDown で VBA へ送るキー。上下端の抜け止め（CurLine / LineCount）で見ている移動キーは textarea が自分でさばくので送らない"""
    keys = _detect_keys_in_body(body)
    if keys == '*' or not _uses_curline(body):
        return keys
    return ','.join(k for k in keys.split(',') if int(k.split('+')[0]) not in _NAV_KEYS)


def _uses_curline(body):
    text = '\n'.join(_split_code_comment(_mask_strings(ln)[0])[0] for ln in body)
    return bool(re.search(r'\b(?:CurLine|LineCount)\b', text, re.I))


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
    HTML の <textarea> は最初から上下矢印・PageUp/Down でフォーカスが抜けず自然にスクロールするため不要。
    同じ手の中でほかのキー（Esc・Ctrl+Enter など）も見ているなら、それは残す。"""
    text = '\n'.join(_split_code_comment(_mask_strings(ln)[0])[0] for ln in body)
    if not _uses_curline(body):
        return False
    if _textbox_keydown_keys(body) not in ('', '*'):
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
.tb-lb:focus-visible { border-color: #0078d7; outline: 2px solid #0078d7; outline-offset: 1px; }
.tb-btn:focus-visible, .tb-mp-tab:focus-visible, .tb-ts-tab:focus-visible { outline: 2px solid #0078d7; outline-offset: 1px; }
.tb-btn:focus:not(:focus-visible), .tb-mp-tab:focus:not(:focus-visible), .tb-ts-tab:focus:not(:focus-visible), .tb-lb:focus:not(:focus-visible) { outline: none; }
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
  box-shadow: 0 3px 8px rgba(0,0,0,0.22); max-height: 260px; overflow-y: auto;
  display: none;
}
.tb-cmb-opt {
  padding: 3px 8px; cursor: pointer; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
  min-height: 1.45em; line-height: 1.35; display: flex; align-items: center;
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
# ボタンの役割別色分けは行わず、すべてのボタンを Fluent 風フラットデザインで統一する
_TURBO_TINT_CSS = '''
  body, .tb-form {
    background: @BG@; color: #0f172a;
    font-variant-numeric: tabular-nums; -webkit-font-smoothing: antialiased;
  }
  .tb-txt, .tb-cmb, .tb-cmb-edit {
    border: 1px solid @LINE@; border-radius: 6px; background: #fff; color: #0f172a;
    box-shadow: inset 0 1px 2px rgba(15,23,42,0.04);
    transition: border-color 0.12s ease, box-shadow 0.12s ease;
  }
  .tb-txt:focus, .tb-cmb:focus, .tb-cmb-edit:focus-within { border-color: @ACC@; box-shadow: inset 0 0 0 1px @ACC@; }
  .tb-lb:focus-visible { border-color: @ACC@; outline: 2px solid @ACC@; outline-offset: 1px; }
  .tb-btn:focus-visible, .tb-mp-tab:focus-visible, .tb-ts-tab:focus-visible { outline: 2px solid @ACC@; outline-offset: 1px; }
  .tb-btn {
    border: 1px solid @LINE@; border-radius: 6px; color: #0f172a;
    background: #e3e6eb;
    box-shadow: 0 1px 2px rgba(15,23,42,0.18);
    gap: 4px;
    transition: background-color 0.12s ease, border-color 0.12s ease, box-shadow 0.12s ease;
  }
  .tb-btn:hover:not(:disabled) { border-color: @ACC@; background: @HOVER@; box-shadow: 0 1px 3px rgba(15,23,42,0.10); }
  .tb-btn:active:not(:disabled) { background: @TAB@; box-shadow: inset 0 1px 2px rgba(15,23,42,0.14); }
  .tb-btn.default-btn { border: 1.5px solid @ACC@; }
  .tb-btn.tb-tgl[aria-pressed="true"]:not([data-dyn-bg="1"]) { background: @ACC@; border-color: @DARK@; color: #fff; box-shadow: inset 0 1px 2px rgba(0,0,0,0.22); }
  .tb-ico { width: 12px; height: 12px; flex: 0 0 auto; display: inline-block; vertical-align: middle; opacity: 0.82; }
  .tb-btn-txt { min-width: 0; overflow: hidden; text-overflow: ellipsis; }
  .tb-lb {
    border: 1px solid @LINE@; border-radius: 6px; background: #fff; color: #0f172a;
    box-shadow: inset 0 1px 2px rgba(15,23,42,0.04);
    transition: border-color 0.12s ease, box-shadow 0.12s ease;
  }
  .tb-lb-row { border-radius: 3px; transition: background-color 0.1s ease; }
  .tb-lb-row:nth-child(even):not(.sel) { background: rgba(15,23,42,0.025); }
  .tb-lb-row:hover:not(.sel) { background: @HOVER@; }
  .tb-lb-row.sel, .tb-cmb-opt:hover, .tb-cmb-opt.sel { background: @ACC@; color: #fff; }
  .tb-cmb-edit { overflow: hidden; }
  .tb-cmb-arrow { border-left-color: @LINE@; background: #e3e6eb; color: #0f172a; transition: background-color 0.12s ease; }
  .tb-cmb-arrow:hover { background: @HOVER@; }
  .tb-cmb-pop { border-color: @LINE@; border-radius: 6px; background: #fff; color: #0f172a; padding: 4px; max-height: 260px; box-shadow: 0 4px 14px rgba(15,23,42,0.18); }
  .tb-cmb-opt { border-radius: 4px; padding: 5px 10px; line-height: 1.45; min-height: 2em; display: flex; align-items: center; }
  .tb-frm { border-color: @LINE@; border-radius: 8px; }
  .tb-frm-cap { background: @BG@; color: #0f172a; font-weight: 600; }
  .tb-mp, .tb-ts { border-color: @LINE@; border-radius: 6px; background: rgba(255,255,255,0.28); }
  .tb-mp.notabs { border-color: @LINE@; background: rgba(255,255,255,0.55); }
  .tb-mp-tabs, .tb-ts-bar { border-bottom-color: @LINE@; }
  .tb-mp-tab, .tb-ts-tab {
    border-color: @LINE@; border-radius: 6px 6px 0 0; background: @TAB@; color: #0f172a;
    transition: background-color 0.12s ease, color 0.12s ease;
  }
  .tb-mp-tab:hover:not(.active), .tb-ts-tab:hover:not(.active) { background: @HOVER@; }
  .tb-mp-tab.active, .tb-ts-tab.active { background: @ACC@; border-color: @DARK@; color: #fff; }
  .tb-lbl, .tb-chk, .tb-opt { color: #0f172a; }
  .tb-spin button { border-color: @LINE@; border-radius: 4px; background: #e3e6eb; color: #0f172a; transition: background-color 0.12s ease; }
  .tb-spin button:hover:not(:disabled) { background: @HOVER@; border-color: @ACC@; }
  ::-webkit-scrollbar { width: 7px; height: 7px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: @SHADE@; border-radius: 999px; }
  ::-webkit-scrollbar-thumb:hover { background: @LINE@; }
'''


_TINT_KEYS = ('@BG@', '@LINE@', '@SHADE@', '@TAB@', '@ACC@', '@DARK@', '@HOVER@')


def _make_tint_theme(bg, line, shade, tab, acc, dark, hover):
    colors = (bg, line, shade, tab, acc, dark, hover)
    css = _TURBO_TINT_CSS
    for k, v in zip(_TINT_KEYS, colors):
        css = css.replace(k, v)
    return {
        'css': css,
        'tint': colors,
        'meta': {
            'bg': bg, 'acc': acc, 'dark': dark, 'fg': '#fff', 'tab': tab, 'tab_fg': '#0f172a',
            'title_bg': bg, 'title_fg': '#0f172a', 'border': line,
        },
    }


_TURBO_THEMES = {
    'standard': {'css': '', 'meta': {}},
    'compact': {
        'css': '''
  body, .tb-form {
    background: #fff; font-size: 11px; color: #0f172a;
    font-variant-numeric: tabular-nums; -webkit-font-smoothing: antialiased;
  }
  .tb-ctl { font-size: 11px; }
  .tb-txt, .tb-lb, .tb-cmb, .tb-cmb-edit { border-color: #9ca3af; border-radius: 4px; transition: border-color 0.12s ease; }
  .tb-lb:focus-visible, .tb-btn:focus-visible, .tb-mp-tab:focus-visible, .tb-ts-tab:focus-visible { outline: 2px solid #1d4ed8; outline-offset: 1px; }
  .tb-btn {
    border-radius: 4px; border-color: #9ca3af; background: #f8fafc; font-weight: 600; color: #0f172a;
    box-shadow: 0 1px 1px rgba(15,23,42,0.05); gap: 3px;
    transition: background-color 0.12s ease, border-color 0.12s ease;
  }
  .tb-btn:hover:not(:disabled) { background: #eff6ff; border-color: #1d4ed8; }
  .tb-btn:active:not(:disabled) { background: #dbeafe; }
  .tb-btn.default-btn { border: 1.5px solid #1d4ed8; background: #f8fafc; color: #0f172a; font-weight: 700; }
  .tb-btn.tb-tgl[aria-pressed="true"]:not([data-dyn-bg="1"]) { background: #1d4ed8; border-color: #1e3a8a; color: #fff; }
  .tb-ico { width: 11px; height: 11px; flex: 0 0 auto; display: inline-block; vertical-align: middle; opacity: 0.82; }
  .tb-btn-txt { min-width: 0; overflow: hidden; text-overflow: ellipsis; }
  .tb-cmb-pop { border-color: #9ca3af; border-radius: 4px; background: #fff; color: #0f172a; padding: 3px; max-height: 260px; }
  .tb-cmb-opt { border-radius: 3px; padding: 4px 8px; line-height: 1.4; min-height: 1.85em; display: flex; align-items: center; }
  .tb-lb { padding: 2px; }
  .tb-lb-row { padding: 1px 5px; border-radius: 3px; transition: background-color 0.1s ease; }
  .tb-lb-row:hover:not(.sel) { background: #eff6ff; }
  .tb-lb-row.sel, .tb-cmb-opt:hover, .tb-cmb-opt.sel { background: #1d4ed8; color: #fff; }
  .tb-frm { border-color: #9ca3af; border-radius: 4px; }
  .tb-frm-cap { background: #fff; font-weight: 600; }
  .tb-mp, .tb-ts { border-color: #9ca3af; border-radius: 4px; }
  .tb-mp-tab, .tb-ts-tab { border-color: #9ca3af; background: #f3f4f6; color: #0f172a; border-radius: 4px 4px 0 0; transition: background-color 0.12s ease; }
  .tb-mp-tab:hover:not(.active), .tb-ts-tab:hover:not(.active) { background: #eff6ff; }
  .tb-mp-tab.active, .tb-ts-tab.active { background: #1d4ed8; border-color: #1e3a8a; color: #fff; }
  .tb-spin button { border-color: #9ca3af; background: #f8fafc; color: #0f172a; border-radius: 3px; }
  ::-webkit-scrollbar { width: 6px; height: 6px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: #cbd5e1; border-radius: 999px; }
  ::-webkit-scrollbar-thumb:hover { background: #94a3b8; }
''',
        'meta': {'bg': '#ffffff', 'acc': '#1d4ed8', 'dark': '#1e3a8a', 'fg': '#fff', 'tab': '#f3f4f6', 'tab_fg': '#0f172a', 'title_bg': '#f8fafc', 'title_fg': '#0f172a', 'border': '#9ca3af'},
    },
    'calm': _make_tint_theme('#f6f4ef', '#a8a29e', '#d6d3d1', '#e7e5e4', '#0f766e', '#115e59', '#ccfbf1'),
    'modern': _make_tint_theme('#d9e1ee', '#64748b', '#94a3b8', '#b8c4d9', '#4f46e5', '#312e81', '#dbe4ff'),
    'blue': _make_tint_theme('#d3e2f3', '#4f6d8f', '#8aa6c4', '#b0c8e4', '#1d5fb4', '#0f3b7a', '#dbeafe'),
    'wine': _make_tint_theme('#ead9dd', '#7f5a64', '#a98891', '#cfb0b8', '#8b1e3f', '#5b0f2a', '#f6dde4'),
    'green': _make_tint_theme('#d5e8da', '#4f7a5c', '#8fb59b', '#b3d2bc', '#1f7a4a', '#0f4d2d', '#dcf5e4'),
    'purple': _make_tint_theme('#e4daf0', '#6e5a8a', '#a493bf', '#c9bbdf', '#7e22ce', '#4c1285', '#efe4fa'),
    'brown': _make_tint_theme('#e3d3c2', '#7a5c44', '#a88a70', '#c9b09a', '#6f4e37', '#432c1b', '#f3e3d2'),
    'cream': _make_tint_theme('#f1e8cf', '#8a7a4f', '#b8a874', '#dccf9f', '#8f5910', '#5e3807', '#fbefc9'),
    'orange': _make_tint_theme('#f6e2d3', '#9a5b32', '#cfa07e', '#e8c5aa', '#b54708', '#7a2e0e', '#ffedd5'),
    'dark': {
        'css': '''
  body, .tb-form {
    background: #1b2433; color: #f1f5f9; color-scheme: dark;
    font-variant-numeric: tabular-nums; -webkit-font-smoothing: antialiased;
  }
  .tb-txt, .tb-cmb, .tb-cmb-edit {
    border: 1px solid #475569; border-radius: 6px; background: #0f172a; color: #f8fafc;
    transition: border-color 0.12s ease, box-shadow 0.12s ease;
  }
  .tb-txt { padding: 2px 6px; }
  .tb-txt:focus, .tb-cmb:focus, .tb-cmb-edit:focus-within { border-color: #38bdf8; box-shadow: inset 0 0 0 1px #38bdf8; }
  .tb-lb:focus-visible { border-color: #38bdf8; outline: 2px solid #38bdf8; outline-offset: 1px; }
  .tb-btn:focus-visible, .tb-mp-tab:focus-visible, .tb-ts-tab:focus-visible { outline: 2px solid #38bdf8; outline-offset: 1px; }
  .tb-cmb-inp { color: #f8fafc; }
  .tb-cmb-arrow { border-left-color: #475569; background: #2b3648; color: #f8fafc; transition: background-color 0.12s ease; }
  .tb-cmb-arrow:hover { background: #364459; }
  .tb-cmb-pop { border-color: #475569; border-radius: 6px; background: #0f172a; color: #f8fafc; padding: 4px; max-height: 260px; box-shadow: 0 6px 16px rgba(0,0,0,0.45); }
  .tb-cmb-opt { border-radius: 4px; padding: 5px 10px; line-height: 1.45; min-height: 2em; display: flex; align-items: center; }
  .tb-btn {
    border: 1px solid #475569; border-radius: 6px; font-weight: 600; color: #f8fafc;
    background: #2b3648;
    box-shadow: 0 1px 2px rgba(0,0,0,0.35);
    gap: 4px;
    transition: background-color 0.12s ease, border-color 0.12s ease;
  }
  .tb-btn:hover:not(:disabled) { border-color: #38bdf8; background: #364459; }
  .tb-btn:active:not(:disabled) { background: #1e293b; box-shadow: inset 0 1px 2px rgba(0,0,0,0.45); }
  .tb-btn.default-btn { border: 1.5px solid #38bdf8; background: #2b3648; color: #f8fafc; font-weight: 700; }
  .tb-btn.tb-tgl[aria-pressed="true"]:not([data-dyn-bg="1"]) { background: #38bdf8; border-color: #7dd3fc; color: #06202e; }
  .tb-ico { width: 12px; height: 12px; flex: 0 0 auto; display: inline-block; vertical-align: middle; opacity: 0.9; }
  .tb-btn-txt { min-width: 0; overflow: hidden; text-overflow: ellipsis; }
  .tb-lb {
    border: 1px solid #475569; border-radius: 6px; background: #0f172a; color: #f8fafc; padding: 3px;
    transition: border-color 0.12s ease, box-shadow 0.12s ease;
  }
  .tb-lb-row { padding: 2px 6px; border-radius: 4px; margin-bottom: 1px; line-height: 1.32; transition: background-color 0.1s ease; }
  .tb-lb-row:nth-child(even):not(.sel) { background: rgba(255,255,255,0.03); }
  .tb-lb-row:hover:not(.sel) { background: rgba(56,189,248,0.14); }
  .tb-lb-row.sel, .tb-cmb-opt:hover, .tb-cmb-opt.sel { background: #38bdf8; color: #06202e; font-weight: 700; }
  .tb-frm { border-color: #475569; border-radius: 8px; }
  .tb-frm-cap { background: #1b2433; color: #f1f5f9; font-weight: 600; }
  .tb-mp, .tb-ts { border-color: #475569; border-radius: 6px; background: rgba(15,23,42,0.35); }
  .tb-mp.notabs { border-color: #475569; background: rgba(13,19,29,0.55); }
  .tb-mp-tabs, .tb-ts-bar { border-bottom-color: #475569; gap: 3px; padding: 1px 2px 0; }
  .tb-mp-tab, .tb-ts-tab {
    border-color: #475569; border-radius: 6px 6px 0 0; background: #2f3b4e; color: #f1f5f9; font-weight: 500;
    transition: background-color 0.12s ease, color 0.12s ease;
  }
  .tb-mp-tab:hover:not(.active), .tb-ts-tab:hover:not(.active) { background: #3b4a62; }
  .tb-mp-tab.active, .tb-ts-tab.active { background: #38bdf8; border-color: #7dd3fc; color: #06202e; font-weight: 700; }
  .tb-lbl, .tb-chk, .tb-opt { color: #f1f5f9; }
  .tb-spin button { border-color: #475569; border-radius: 4px; background: #2b3648; color: #f8fafc; transition: background-color 0.12s ease; }
  .tb-spin button:hover:not(:disabled) { background: #364459; border-color: #38bdf8; }
  ::-webkit-scrollbar { width: 7px; height: 7px; }
  ::-webkit-scrollbar-track { background: transparent; }
  ::-webkit-scrollbar-thumb { background: #475569; border-radius: 999px; }
  ::-webkit-scrollbar-thumb:hover { background: #64748b; }
''',
        'meta': {'bg': '#1b2433', 'acc': '#38bdf8', 'dark': '#0ea5e9', 'fg': '#06202e', 'tab': '#2f3b4e', 'tab_fg': '#f1f5f9', 'title_bg': '#1b2433', 'title_fg': '#f1f5f9', 'border': '#475569'},
    },
}
_TURBO_THEME_WORDS = ' / '.join(_TURBO_THEMES.keys())

# 定番ボタン用の単色線画ミニ SVG アイコン（役割別色分けなし・currentColor のみ）
_BTN_SVG_PATHS = {
    'search': '<circle cx="7" cy="7" r="4.2"/><path d="m10.2 10.2 3.3 3.3"/>',
    'add': '<path d="M8 3.2v9.6M3.2 8h9.6"/>',
    'delete': '<path d="M3 4.5h10M6 4.5V3h4v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5"/>',
    'edit': '<path d="M11.2 2.8a1.4 1.4 0 0 1 2 2L5.6 12.4 2.8 13.2l.8-2.8z"/>',
    'copy': '<rect x="5.5" y="5.5" width="7.2" height="7.2" rx="1.2"/><path d="M10.5 5.5V3.9a1.1 1.1 0 0 0-1.1-1.1H3.9a1.1 1.1 0 0 0-1.1 1.1v5.5a1.1 1.1 0 0 0 1.1 1.1h1.6"/>',
    'ok': '<path d="m3.2 8.4 3.1 3.1 6.5-6.8"/>',
    'save': '<path d="M8 2.8v7.4m-3-2.9L8 10.2l3-2.9M3 12.6h10"/>',
    'close': '<path d="m4 4 8 8m0-8-8 8"/>',
    'next': '<path d="M3.2 8h9.2m-3.6-3.6L12.4 8l-3.6 3.6"/>',
    'prev': '<path d="M12.8 8H3.6m3.6-3.6L3.6 8l3.6 3.6"/>',
    'color': '<path d="M8 2.5C6.2 5 3.6 7.5 3.6 9.8a4.4 4.4 0 0 0 8.8 0c0-2.3-2.6-4.8-4.4-7.3z"/>',
    'refresh': '<path d="M12.6 8a4.6 4.6 0 1 1-1.2-3.1M12.6 2.8v2.6H10"/>',
}

_BTN_ICON_RULES = (
    (('検索', '絞込'), 'search'),
    (('追加', '新規'), 'add'),
    (('削除',), 'delete'),
    (('編集', '変更'), 'edit'),
    (('コピー', '複製'), 'copy'),
    (('確定', '実行', '決定', 'OK'), 'ok'),
    (('保存', '書出'), 'save'),
    (('終了', '閉じる', 'キャンセル'), 'close'),
    (('次へ',), 'next'),
    (('前へ',), 'prev'),
    (('タブ色', '色'), 'color'),
    (('更新', '再読込'), 'refresh'),
)


def _hex_to_rgb(h):
    s = str(h or '').strip().lstrip('#')
    if len(s) == 3:
        s = ''.join(ch * 2 for ch in s)
    if len(s) != 6:
        return None
    try:
        return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))
    except ValueError:
        return None


def _rgb_to_hex(rgb):
    r, g, b = (max(0, min(255, int(round(x)))) for x in rgb)
    return f'#{r:02x}{g:02x}{b:02x}'


def _rel_lum(rgb):
    def _ch(v):
        x = v / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * _ch(rgb[0]) + 0.7152 * _ch(rgb[1]) + 0.0722 * _ch(rgb[2])


def _contrast_ratio(rgb1, rgb2):
    l1, l2 = _rel_lum(rgb1), _rel_lum(rgb2)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def _adjust_fg_for_bg(fg_hex, bg_hex, min_ratio=4.5, target_ratio=4.8):
    """背景に対する文字色のコントラスト比が min_ratio 未満なら、色相と彩度を保ったまま明度だけを自動補正する"""
    fg_rgb = _hex_to_rgb(fg_hex)
    bg_rgb = _hex_to_rgb(bg_hex)
    if not fg_rgb or not bg_rgb:
        return fg_hex
    if _contrast_ratio(fg_rgb, bg_rgb) >= min_ratio:
        return fg_hex
    bg_lum = _rel_lum(bg_rgb)
    h, l_orig, s = colorsys.rgb_to_hls(*(v / 255.0 for v in fg_rgb))
    lighten = (bg_lum < 0.35)
    lo, hi = (l_orig, 0.96) if lighten else (0.08, l_orig)
    best = None
    for _ in range(16):
        mid = (lo + hi) / 2.0
        cand = tuple(int(round(x * 255)) for x in colorsys.hls_to_rgb(h, mid, s))
        cr = _contrast_ratio(cand, bg_rgb)
        if cr >= target_ratio:
            best = cand
            if lighten:
                hi = mid
            else:
                lo = mid
        else:
            if lighten:
                lo = mid
            else:
                hi = mid
    if best is not None:
        return _rgb_to_hex(best)
    return '#f8fafc' if lighten else '#0f172a'


def _clean_decorative_spaces(text):
    """昭和風の和文文字間スペース（例: '確　定' / 'タ ブ 色'）を詰め、数値や英語表記はそのまま残す"""
    s = str(text or '')
    if not s or '\n' in s or '\r' in s:
        return s
    st = s.strip()
    if len(st) > 12 or re.search(r'[0-9/:：]', st):
        return s
    return re.sub(r'(?<=[^\x00-\x7f])[ 　]+(?=[^\x00-\x7f])', '', st)


def _align_controls_geometry(controls, eps_pt=2.5):
    """同一親内の 1〜3pt ガタつき（top / left / 同一行ボタン高さ / 同列ボタン幅）を自動スナップ整列する"""
    out = [dict(c) for c in (controls or [])]
    by_parent = {}
    for c in out:
        by_parent.setdefault(c.get('parent') or '__root__', []).append(c)

    def _snap_clusters(items, key):
        ordered = sorted(items, key=lambda x: float(x.get(key) or 0))
        cluster = []
        for it in ordered:
            v = float(it.get(key) or 0)
            if not cluster or abs(v - float(cluster[-1].get(key) or 0)) <= eps_pt:
                cluster.append(it)
            else:
                if len(cluster) >= 2:
                    vals = sorted(float(x.get(key) or 0) for x in cluster)
                    med = round(vals[len(vals) // 2], 1)
                    for x in cluster:
                        x[key] = med
                cluster = [it]
        if len(cluster) >= 2:
            vals = sorted(float(x.get(key) or 0) for x in cluster)
            med = round(vals[len(vals) // 2], 1)
            for x in cluster:
                x[key] = med

    for items in by_parent.values():
        _snap_clusters(items, 'top')
        _snap_clusters(items, 'left')
        btns = [x for x in items if x.get('type') == 'CommandButton']
        # 同じ行帯のボタン高さを統一（差 3pt 以内）
        row_groups = {}
        for b in btns:
            row_groups.setdefault(round(float(b.get('top') or 0) / 4.0), []).append(b)
        for grp in row_groups.values():
            if len(grp) >= 2:
                hs = sorted(float(x.get('height') or 0) for x in grp)
                if hs[-1] - hs[0] <= 3.0:
                    med_h = round(hs[len(hs) // 2], 1)
                    for x in grp:
                        x['height'] = med_h
        # 同じ left 列のボタン幅を統一（差 3pt 以内）
        col_groups = {}
        for b in btns:
            col_groups.setdefault(round(float(b.get('left') or 0) / 4.0), []).append(b)
        for grp in col_groups.values():
            if len(grp) >= 2:
                ws = sorted(float(x.get('width') or 0) for x in grp)
                if ws[-1] - ws[0] <= 3.0:
                    max_w = round(ws[-1], 1)
                    for x in grp:
                        x['width'] = max_w
    return out


def _button_svg_icon(caption, btn_w_px, font_px=12.0):
    """十分な幅のある定番ボタンへ単色線画 SVG アイコンを返す（字切れ防止の幅ガード付き）"""
    raw = str(caption or '')
    norm = re.sub(r'[\s　]+', '', raw)
    if not norm or btn_w_px < 56:
        return ''
    icon_key = None
    for words, key in _BTN_ICON_RULES:
        if any(norm == w or (len(w) >= 2 and w in norm) for w in words):
            icon_key = key
            break
    if not icon_key:
        return ''
    est_w = sum(font_px if ord(ch) > 127 else font_px * 0.58 for ch in raw.strip())
    if est_w + 18 > btn_w_px - 8:
        return ''
    body = _BTN_SVG_PATHS[icon_key]
    return f'<svg class="tb-ico" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{body}</svg>'

_TURBO_JS = r'''<script>
(() => {
  'use strict';
  const SEP = '\x1f';
  const hash = new URLSearchParams(location.hash.replace(/^#/, ''));
  const nonce = hash.get('nonce') || window.__turboNonce || '';
  const hasWv2 = !!(window.chrome && window.chrome.webview && typeof window.chrome.webview.postMessage === 'function');

  // Esc の押しっぱなしは 1 回と数える（くり返しの分を送ると、閉じる途中のマクロに Esc が重なる）。
  // 押したまま閉じた窓を開き直すと、次に押した最初の Esc にも repeat が付いて来るので、この画面で押した時刻から見分ける
  let escAt = -1e9;
  window.addEventListener('keydown', e => {
    if (e.key !== 'Escape') return;
    const held = e.repeat && performance.now() - escAt < 1200;
    escAt = performance.now();
    if (held) { e.preventDefault(); e.stopImmediatePropagation(); }
  }, true);
  window.addEventListener('keyup', e => { if (e.key === 'Escape') escAt = -1e9; }, true);
  window.addEventListener('blur', () => { escAt = -1e9; });

  function post(msg) {
    if (hasWv2) window.chrome.webview.postMessage(msg);
  }

  function byName(name) {
    return document.querySelector('[data-ctl="' + CSS.escape(name) + '"]');
  }

  function cleanDecoSpaces(text) {
    const s = String(text ?? '');
    if (document.body.dataset.cleanText !== '1') return s;
    if (!s || s.includes('\n') || s.includes('\r')) return s;
    const st = s.trim();
    if (st.length > 12 || /[0-9/:：]/.test(st)) return s;
    return st.replace(/([^\x00-\x7f])[ \u3000]+(?=[^\x00-\x7f])/g, '$1');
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

  function autoFgContrast(el, fgStr) {
    const theme = document.body.dataset.theme || 'standard';
    if (theme === 'standard' || !el) return;
    const fg = parseAnyRgb(fgStr);
    if (!fg) return;
    let cur = el, bg = null;
    while (cur) {
      const c = parseAnyRgb(getComputedStyle(cur).backgroundColor);
      if (c && c[3] > 0.1) { bg = c; break; }
      cur = cur.parentElement;
    }
    if (!bg) bg = [240, 240, 240, 1];
    const ratio = (a, b) => {
      const l1 = relLum(a), l2 = relLum(b);
      return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
    };
    if (ratio(fg, bg) >= 4.5) return;
    const lighten = relLum(bg) < 0.35;
    let cand = fg.slice(0, 3);
    for (let step = 0; step < 12; step++) {
      cand = cand.map(v => lighten ? Math.min(255, Math.round(v + (255 - v) * 0.28)) : Math.max(0, Math.round(v * 0.72)));
      if (ratio(cand, bg) >= 4.6) break;
    }
    el.style.color = 'rgb(' + cand[0] + ',' + cand[1] + ',' + cand[2] + ')';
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
    const cs = getComputedStyle(el);
    const baseFs = parseFloat(cs.fontSize) || 12;
    const isStd = (document.body.dataset.theme || 'standard') === 'standard';
    cmbPop.style.fontSize = (isStd ? Math.round(baseFs) : Math.max(15, Math.round(baseFs * 1.15))) + 'px';
    cmbPop.style.fontFamily = cs.fontFamily;
    const inp = el.querySelector('.tb-cmb-inp');
    const curVal = inp ? inp.value : '';
    items.forEach((item, i) => {
      const text = String(item).split('\t')[0];
      const d = document.createElement('div');
      d.className = 'tb-cmb-opt' + (text === curVal ? ' sel' : '');
      d.textContent = text === '' ? '\u00a0' : text;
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
    const popW = Math.min(window.innerWidth - 12, Math.max(r.width, 160));
    const popLeft = Math.max(6, Math.min(r.left, window.innerWidth - popW - 6));
    cmbPop.style.left = popLeft + 'px';
    cmbPop.style.width = popW + 'px';
    const spaceBelow = window.innerHeight - r.bottom;
    if (spaceBelow >= 120 || spaceBelow >= r.top) {
      cmbPop.style.top = r.bottom + 'px';
      cmbPop.style.bottom = 'auto';
      cmbPop.style.maxHeight = Math.max(80, Math.min(260, spaceBelow - 6)) + 'px';
    } else {
      cmbPop.style.top = 'auto';
      cmbPop.style.bottom = (window.innerHeight - r.top) + 'px';
      cmbPop.style.maxHeight = Math.max(80, Math.min(260, r.top - 6)) + 'px';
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
        b.textContent = cleanDecoSpaces(cap);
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
          caps.forEach((cap, i) => { btns[i].textContent = cleanDecoSpaces(cap); });
        } else {
          bar.innerHTML = '';
          caps.forEach((cap, i) => {
            const b = document.createElement('button');
            b.type = 'button';
            b.className = 'tb-mp-tab' + (i === cur ? ' active' : '');
            b.textContent = cleanDecoSpaces(cap);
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
      const sc = cleanDecoSpaces(s);
      if (el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton') {
        const sp = el.querySelector('span'); if (sp) sp.textContent = sc;
      } else if (el.dataset.kind === 'Frame') {
        let lg = el.querySelector(':scope > .tb-frm-cap');
        if (!lg && sc) {
          lg = document.createElement('span');
          lg.className = 'tb-frm-cap';
          el.prepend(lg);
        }
        if (lg) { lg.textContent = sc; lg.style.display = sc ? '' : 'none'; }
      } else if (el.dataset.kind === 'Label' || el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton') {
        const bt = el.querySelector(':scope > .tb-btn-txt');
        if (bt) bt.textContent = sc;
        else el.textContent = sc;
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
      if (s === '#f0f0f0' && (document.body.dataset.theme || 'standard') !== 'standard') s = '';
      el.style.background = s || '';
      el.dataset.dynBg = s ? '1' : '';
      if (s && el.dataset.dynFg === '1' && el.dataset.fgRaw) el.style.color = el.dataset.fgRaw;
      if (s && (el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton' || el.dataset.kind === 'Label')) {
        autoContrast(el, s);
      }
    } else if (p === 'forecolor') {
      el.style.color = s || '';
      el.dataset.dynFg = s ? '1' : '';
      el.dataset.fgRaw = s || '';
      if (s && el.dataset.dynBg !== '1' && (el.dataset.kind === 'Label' || el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton' || el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton')) {
        autoFgContrast(el, s);
      }
    } else if (p === 'font.bold') {
      el.style.fontWeight = (s === '1' || s.toLowerCase() === 'true') ? '700' : '400';
    } else if (p === 'font.italic') {
      el.style.fontStyle = (s === '1' || s.toLowerCase() === 'true') ? 'italic' : 'normal';
    } else if (p === 'font.size') {
      const n = parseFloat(s); if (n > 0) el.style.fontSize = Math.round(n * 4 / 3) + 'px';
    } else if (p === 'font.name') {
      if (s) el.style.fontFamily = s;
    } else if (p === 'left' || p === 'top' || p === 'width' || p === 'height') {
      const n = parseFloat(s);
      if (!Number.isNaN(n)) {
        const padPx = (p === 'left' || p === 'top') && el.parentElement && el.parentElement.classList.contains('tb-form')
          ? (parseInt(document.body.dataset.pad || '0', 10) || 0) : 0;
        el.style[p] = (Math.round(n * 4 / 3) + padPx) + 'px';
      }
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
        el.textContent = cleanDecoSpaces(v ?? '');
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
    if (String(patch.__esc ?? '') === '1') pressCancel();
  };

  // ライブテーマ切替（CSS 変数＋Win32 タイトルバー/枠線色をリアルタイム連動）
  const themeMapEl = document.getElementById('tbm-themes');
  const THEME_TOKENS = themeMapEl ? JSON.parse(themeMapEl.textContent || '{}') : {};
  const THEME_VAR_MAP = [
    ['bg', '--bg'], ['surface', '--surface'], ['surface2', '--surface-2'], ['border', '--border'],
    ['text', '--text'], ['muted', '--text-muted'], ['accent', '--accent'], ['accent_dark', '--accent-dark'],
    ['accent_fg', '--accent-fg'], ['hover', '--hover'], ['danger', '--danger'], ['danger_bg', '--danger-bg'],
    ['pill_ok_bg', '--pill-ok-bg'], ['pill_ok_fg', '--pill-ok-fg'],
    ['pill_warn_bg', '--pill-warn-bg'], ['pill_warn_fg', '--pill-warn-fg'],
    ['pill_info_bg', '--pill-info-bg'], ['pill_info_fg', '--pill-info-fg'],
    ['radius', '--radius'],
  ];
  let lastLightTheme = (document.body.dataset.theme && document.body.dataset.theme !== 'dark') ? document.body.dataset.theme : 'blue';
  function applyLiveTheme(tKey) {
    const k = String(tKey || '').trim().toLowerCase();
    const tok = THEME_TOKENS[k];
    if (!tok) return false;
    const rootStyle = document.documentElement.style;
    for (const [tk, cssVar] of THEME_VAR_MAP) {
      if (tok[tk] !== undefined) rootStyle.setProperty(cssVar, tok[tk]);
    }
    if (k !== 'dark') lastLightTheme = k;
    const ds = document.body.dataset;
    ds.theme = k;
    ds.titleBg = tok.surface2 || '';
    ds.titleFg = tok.text || '';
    ds.borderColor = tok.border || '';
    const sel = document.querySelector('.tbm-theme-sel');
    if (sel && sel.value !== k) sel.value = k;
    const btn = document.querySelector('.tbm-theme-btn');
    if (btn) btn.textContent = (k === 'dark') ? '明色' : 'ダーク';
    post('TURBO:' + nonce + ':THEME\t' + k + '\t' + ds.titleBg + '\t' + ds.titleFg + '\t' + ds.borderColor);
    return true;
  }
  window.__turboSetTheme = applyLiveTheme;
  const themeSel = document.querySelector('.tbm-theme-sel');
  if (themeSel) themeSel.addEventListener('change', () => applyLiveTheme(themeSel.value));
  const themeBtn = document.querySelector('.tbm-theme-btn');
  if (themeBtn) themeBtn.addEventListener('click', () => applyLiveTheme(document.body.dataset.theme === 'dark' ? lastLightTheme : 'dark'));

  // サイドバー切替
  document.querySelectorAll('.tbm-nav-item').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = btn.dataset.sec;
      document.querySelectorAll('.tbm-nav-item').forEach(b => b.classList.toggle('active', b === btn));
      document.querySelectorAll('.tbm-section').forEach(p => p.classList.toggle('active', p.dataset.sec === idx));
    });
  });

  // ウィザード進捗＆ステップ遷移
  const stepPanels = Array.from(document.querySelectorAll('.tbm-step-panel'));
  const stepChips = Array.from(document.querySelectorAll('.tbm-step-chip'));
  const progBar = document.querySelector('.tbm-progress-bar');
  const prevBtn = document.querySelector('[data-action="prev"]');
  const nextBtn = document.querySelector('[data-action="next"]');
  const finishBtn = document.querySelector('[data-action="finish"]');
  let curStep = 0;
  function renderWizardStep(idx) {
    if (!stepPanels.length) return;
    curStep = Math.max(0, Math.min(stepPanels.length - 1, idx));
    stepPanels.forEach((p, i) => p.classList.toggle('active', i === curStep));
    stepChips.forEach((c, i) => {
      c.classList.toggle('active', i === curStep);
      c.classList.toggle('done', i < curStep);
    });
    if (progBar) progBar.style.width = Math.round(((curStep + 1) / stepPanels.length) * 100) + '%';
    if (prevBtn) prevBtn.disabled = (curStep === 0);
    if (nextBtn) nextBtn.hidden = (curStep >= stepPanels.length - 1);
    if (finishBtn) finishBtn.hidden = (curStep < stepPanels.length - 1);
  }
  if (stepPanels.length) renderWizardStep(0);

  // 列見出しクリックソート
  document.querySelectorAll('.tbm-lb-box').forEach(box => {
    const lb = box.querySelector('[data-kind="ListBox"]');
    if (!lb) return;
    box.querySelectorAll('.tbm-lb-head .tbm-lb-cell.sortable').forEach(hc => {
      hc.addEventListener('click', () => {
        const ci = parseInt(hc.dataset.col || '0', 10);
        if (lb._sortCol === ci) {
          lb._sortDir = lb._sortDir === 1 ? -1 : (lb._sortDir === -1 ? 0 : 1);
        } else {
          lb._sortCol = ci;
          lb._sortDir = 1;
        }
        applyListFilter(lb);
      });
    });
  });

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
      // '13,27' のほか、'13+2'（Ctrl と一緒のときだけ）の形がある。修飾キー: 1=Shift 2=Ctrl 4=Alt
      const keys = el.dataset.keydown === '*' ? null : el.dataset.keydown.split(',').map(s => s.split('+').map(Number));
      const want = keys && { includes: (code, sh) => keys.some(([k, m]) => k === code && (!m || (sh & m) === m)) };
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
        const sh = (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
        if (want && !want.includes(e.keyCode, sh)) return;
        if (want) {
          e.preventDefault();
          e.stopPropagation();
        }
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

  // Esc ＝ Cancel のボタンを押したのと同じ（UserForm と同じで、押せないボタンなら何も起きない）。Cancel のボタンが無い画面は閉じる
  function pressCancel() {
    const cancelBtn = document.querySelector('[data-cancel="1"]');
    if (!cancelBtn || !cancelBtn.dataset.click) { post('TURBO:' + nonce + ':CLOSE'); return; }
    if (!cancelBtn.disabled && cancelBtn.offsetParent !== null) sendEvent(cancelBtn.dataset.click, { __esc: 1 });
  }
  window.__turboEsc = pressCancel;

  // Enter（Default ボタンがあれば押す・textarea 以外） / Esc（Cancel ボタンまたは CLOSE）
  document.addEventListener('keydown', e => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') {
      if (activeCmb) { closeCmbPop(); return; }
      pressCancel();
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

  // 同期 READY 通知（ビューポート実寸＋テーマ・タイトルバー色・リサイズ可否・外枠色を添えて送り、表示前に完全一致させる）
  if (nonce && hasWv2) {
    const ds = document.body.dataset;
    post('TURBO:' + nonce + ':READY\t' + window.innerWidth + '\t' + window.innerHeight + '\t' + window.devicePixelRatio
      + '\t' + (ds.theme || 'standard') + '\t' + (ds.titleBg || '') + '\t' + (ds.titleFg || '') + '\t' + (ds.resizable || '0')
      + '\t' + (ds.borderColor || ''));
  }
})();
</script>'''


def _ctl_style(c, theme_bg=None, offset_px=0, form_bg=None):
    kind = c.get('type') or 'Label'
    st = [
        f"left:{_px(c.get('left')) + offset_px}px",
        f"top:{_px(c.get('top')) + offset_px}px",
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
    bc = c.get('back_color')
    bsys = c.get('back_sys', True)
    if theme_bg and bc and form_bg and bc.lower() == form_bg.lower():
        bsys = True     # フォームの地と同じ色で塗った部品は、地に色を当てたら一緒に変わる（四角く残らないように）
    if c.get('fore_color') and kind not in ('MultiPage', 'TabStrip', 'Frame'):
        fc = c['fore_color']
        if theme_bg:
            eff_bg = bc if (bc and not bsys and (kind != 'Label' or c.get('back_style') == 1)) else theme_bg
            fc = _adjust_fg_for_bg(fc, eff_bg)
        st.append(f"color:{fc}")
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


def build_turbo_html(title, info, controls, event_meta, theme=None, clean_text=None, align=False, pad=0):
    """WebView2 専用・100% 等倍のクリーン HTML を生成する"""
    pad_px = max(0, int(pad or 0))
    w = max(120, _px(info.get('inside_width') or info.get('width') or 300)) + pad_px * 2
    h = max(60, _px(info.get('inside_height') or info.get('height') or 200)) + pad_px * 2
    bg = info.get('back_color') or '#f0f0f0'
    t_key = (theme or 'standard').strip().lower()
    if t_key not in _TURBO_THEMES:
        t_key = 'standard'
    t_def = _TURBO_THEMES[t_key]
    t_css = t_def['css']
    t_meta = t_def.get('meta') or {}
    eff_theme_bg = t_meta.get('bg') if t_key != 'standard' else None
    bg = eff_theme_bg or bg
    do_clean = (t_key != 'standard') if clean_text is None else bool(clean_text)
    if align:
        controls = _align_controls_geometry(controls)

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

    def _fmt_cap(raw):
        return _clean_decorative_spaces(raw) if do_clean else str(raw or '')

    def _render_ctl(c, offset_px=0):
        name = c['name']
        kind = c.get('type') or 'Label'
        style = _ctl_style(c, theme_bg=eff_theme_bg, offset_px=offset_px, form_bg=info.get('back_color'))
        ev = _ev_attrs(name)
        dis = ' disabled' if c.get('enabled') is False else ''
        ro = ' readonly' if c.get('locked') is True else ''
        acc = str(c.get('accel') or '').strip()[:1]
        ak = f' accesskey="{_esc(acc.lower())}"' if acc else ''

        if kind == 'CommandButton':
            cn = ' data-cancel="1"' if c.get('cancel') else ''
            df = ' data-default="1"' if c.get('default') and not c.get('cancel') else ''
            cls = 'tb-ctl tb-btn default-btn' if df else 'tb-ctl tb-btn'
            cap_raw = _fmt_cap(c.get('caption') or '')
            cap = _esc(cap_raw, quote=False)
            ico = ''
            if t_key != 'standard' and clean_text is not False:     # 文字を元のまま（--clean-text off）なら絵も足さない
                btn_w = max(6, _px(c.get('width')))
                fs_pt = float(c.get('font_size') or (8.25 if t_key == 'compact' else 9.0))
                ico = _button_svg_icon(cap_raw, btn_w, max(9.0, fs_pt * PT_TO_PX))
            inner_html = f'{ico}<span class="tb-btn-txt">{cap}</span>' if ico else cap
            return f'<button type="button" class="{cls}" data-ctl="{_esc(name)}" data-kind="CommandButton"{ev}{cn}{df}{ak}{dis} style="{style}">{inner_html}</button>'
        if kind == 'ToggleButton':
            on = 'true' if c.get('value') in (True, 1, -1, '1', 'True') else 'false'
            cap = _esc(_fmt_cap(c.get('caption') or ''), quote=False)
            return f'<button type="button" class="tb-ctl tb-btn tb-tgl" aria-pressed="{on}" data-ctl="{_esc(name)}" data-kind="ToggleButton"{ev}{ak}{dis} style="{style}">{cap}</button>'
        if kind == 'Label':
            cap_raw = _fmt_cap(c.get('caption') or '')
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
            cap = _esc(_fmt_cap(c.get('caption') or ''), quote=False)
            return f'<label class="tb-ctl tb-chk" data-ctl="{_esc(name)}" data-kind="CheckBox"{ev}{ak} style="{style}"><input type="checkbox"{chk}{dis}><span>{cap}</span></label>'
        if kind == 'OptionButton':
            grp = c.get('group_name') or c.get('parent') or 'opt'
            chk = ' checked' if c.get('value') in (True, 1, -1, '1', 'True') else ''
            cap = _esc(_fmt_cap(c.get('caption') or ''), quote=False)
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
                    f'<button type="button" class="tb-mp-tab{" active" if i == init_p else ""}">{_esc(_fmt_cap(pg.get("caption") or pg["name"]), False)}</button>'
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
                f'<button type="button" class="tb-ts-tab{" active" if i == init_p else ""}">{_esc(_fmt_cap(tb.get("caption") or tb.get("name") or f"Tab{i+1}"), False)}</button>'
                for i, tb in enumerate(tabs)
            )
            return f'<div class="tb-ctl tb-ts" data-ctl="{_esc(name)}" data-kind="TabStrip" data-page="{init_p}"{ev} style="{style}"><div class="tb-ts-bar">{tbs}</div></div>'
        return ''

    body_html = '\n'.join(filter(None, (_render_ctl(c, offset_px=pad_px) for c in top_level)))
    css = _TURBO_CSS.replace('@BG@', bg).replace('@W@', str(w)).replace('@H@', str(h))
    if t_css:
        css = css.replace('</style>', f'/* テーマ: {t_key} */\n{t_css}\n</style>')
    body_attrs = f'data-width="{w}" data-height="{h}"'
    if pad_px > 0:
        body_attrs += f' data-pad="{pad_px}"'
    if do_clean:
        body_attrs += ' data-clean-text="1"'
    if t_key != 'standard':
        body_attrs += (
            f' data-theme="{_esc(t_key)}" data-title-bg="{_esc(t_meta.get("title_bg", ""))}"'
            f' data-title-fg="{_esc(t_meta.get("title_fg", ""))}" data-border-color="{_esc(t_meta.get("border", ""))}"'
            f' data-resizable="0"'
        )
    form_dbl = event_meta.get('__form__', {}).get('dbl')
    form_attr = f' data-dbl="{_esc(form_dbl)}"' if form_dbl else ''
    return (
        '<!DOCTYPE html>\n<html lang="ja">\n<head>\n<meta charset="UTF-8">\n'
        f'<title>{_esc(title, False)}</title>\n{css}\n</head>\n'
        f'<body {body_attrs}>\n'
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


def _show_is_modeless(arg):
    """Show の引数（vbModeless / 0 / 名前付き Modal:=）→ 'True' / 'False'"""
    a = re.sub(r'(?i)^\(?\s*(?:Modal\s*:=\s*)?', '', (arg or '').strip()).rstrip(') ')
    return 'True' if a.lower() in ('vbmodeless', '0', 'false') else 'False'


_FORM_WORD = r'[^\W\d]\w*'
_OTHER_READ_RX = rf'(ListCount|ListIndex|List|Value|Text|{_PROP_RX})'


def _translate_other_form_stmt(s, lead, cinfo, ctx):
    """別のフォームへの代入・メソッド（名前入力フォーム.lblMsg.Caption = … 等）を、そのフォームのモジュールの公開の手へ渡す文にする。
    元の UserForm の部品に書いても、開くのは HTML の窓なので届かない（2026-12-23）。当たらなければ None。"""
    m = re.match(rf'(?i)^(?:Call\s+)?{re.escape(cinfo["name"])}\s*\.\s*(.+)$', s)
    m_set = re.match(rf'(?i)^Set\s+{re.escape(cinfo["name"])}\s*\.\s*({_FORM_WORD})\s*=\s*(.+)$', s)
    mod = cinfo['module']
    pubs = {p.lower(): p for p in (cinfo.get('pubs') or ())}
    procs = {p.lower(): p for p in (cinfo.get('pub_procs') or ())}
    if m_set and m_set.group(1).lower() in pubs:
        ctx['used_children'].add(cinfo['name'])
        return lead + f'{mod}.TB_準備: Set {mod}.{pubs[m_set.group(1).lower()]} = {_translate_expr(m_set.group(2), ctx)}'
    if not m:
        return None
    rest = m.group(1).strip()

    def write(name_lit, prop, val, *pos):
        ctx['used_children'].add(cinfo['name'])
        extra = ''.join(', ' + p for p in pos)
        return lead + f'{mod}.TB_部品へ書く {name_lit}, "{prop}", {val}{extra}'

    # フォーム自身の性質
    m_f = re.match(r'(?i)^(StartUpPosition|Left|Top|Caption|Width|Height|InsideWidth|InsideHeight)\s*=\s*(.+)$', rest)
    if m_f:
        if m_f.group(1).lower() == 'startupposition':
            return lead + f"' [Turbo] {cinfo['name']} の位置 ({m_f.group(1)}) は自動配置"
        return write('""', m_f.group(1), _translate_expr(m_f.group(2), ctx))

    # 公開の変数・手続き
    m_p = re.match(rf'^({_FORM_WORD})\b\s*(.*)$', rest)
    if not m_p:
        return None
    word, tail = m_p.group(1), m_p.group(2).strip()
    if word.lower() in pubs:
        m_eq = re.match(r'^=\s*(.+)$', tail)
        if m_eq:
            ctx['used_children'].add(cinfo['name'])
            return lead + f'{mod}.TB_準備: {mod}.{pubs[word.lower()]} = {_translate_expr(m_eq.group(1), ctx)}'
        return None
    if word.lower() in procs:
        ctx['used_children'].add(cinfo['name'])
        call = 'Call ' if re.match(r'(?i)^Call\s', s) else ''
        return lead + f'{call}{mod}.{procs[word.lower()]}' + (f' {_translate_expr(tail, ctx)}' if tail else '') + f': {mod}.TB_届ける'

    # 部品（.Controls("名") も同じ扱い）
    if word.lower() == 'controls' and tail.startswith('('):
        cp = _paren_end(tail, 0)
        if cp < 0:
            return None
        name_lit, tail = f'CStr({_translate_expr(tail[1:cp].strip(), ctx)})', tail[cp + 1:].strip()
    else:
        known = cinfo.get('controls')
        if known is not None and word.lower() not in known:
            return None
        name_lit = f'"{(known or {}).get(word.lower(), word)}"'
    m_eq = re.match(r'^=\s*(.+)$', tail)
    if m_eq:
        return write(name_lit, 'Value', _translate_expr(m_eq.group(1), ctx))
    if not tail.startswith('.'):
        return None
    tail = tail[1:].strip()
    m_m = re.fullmatch(r'(?i)(SetFocus|Clear)', tail)
    if m_m:
        return write(name_lit, 'SetFocus' if m_m.group(1).lower() == 'setfocus' else 'Clear', '""')
    m_a = re.match(r'(?i)^(AddItem|RemoveItem)\b\s*(.+)$', tail)
    if m_a:
        raw = m_a.group(2).strip()
        if raw.startswith('(') and _paren_end(raw, 0) == len(raw) - 1:
            raw = raw[1:-1]
        a = [_translate_expr(x.strip(), ctx) for x in _split_top_sep(raw, ',') if x.strip()]
        return write(name_lit, 'AddItem' if m_a.group(1).lower() == 'additem' else 'RemoveItem', *a)
    m_l = re.match(r'(?i)^(List|Selected)\s*\(', tail)
    if m_l:
        cp = _paren_end(tail, m_l.end() - 1)
        m_v = re.match(r'^\s*=\s*(.+)$', tail[cp + 1:]) if cp > 0 else None
        if not m_v:
            return None
        pos = [_translate_expr(x.strip(), ctx) for x in _split_top_sep(tail[m_l.end():cp], ',')]
        return write(name_lit, m_l.group(1).capitalize(), _translate_expr(m_v.group(1), ctx), *pos)
    m_v = re.match(rf'(?i)^(ListIndex|List|Value|Text|IMEMode|{_PROP_RX})\s*=\s*(.+)$', tail)
    if m_v:
        return write(name_lit, _norm_prop(m_v.group(1)), _translate_expr(m_v.group(m_v.lastindex), ctx))
    if re.match(r'(?i)^(SelStart|SelLength|IntegralHeight|ScrollBars|ListRows|ListWidth|ColumnCount|ColumnWidths|TextAlign|MultiLine|WordWrap)\s*=', tail):
        return lead + "' [Turbo省略] " + s
    return None


def _translate_other_form_reads(expr, cinfo, ctx):
    """別のフォームの部品・題・大きさの読み取りを、そのフォームのモジュールの公開の手へ替える"""
    nm, mod = re.escape(cinfo['name']), cinfo['module']
    known = cinfo.get('controls')

    def lit(word):
        if known is not None and word.lower() not in known:
            return None
        return f'"{(known or {}).get(word.lower(), word)}"'

    def used(text):
        ctx['used_children'].add(cinfo['name'])
        return text

    def args(a):
        return ', '.join(_translate_expr(x.strip(), ctx) for x in _split_top_sep(a, ','))

    def _rep_ctl(_m, a, tm):
        return used(f'{mod}.TB_部品から読む(CStr({_translate_expr(a.strip(), ctx)}), "{_norm_prop(tm.group(1))}")')
    expr = _replace_paren_call(expr, rf'(?<![\w.]){nm}\s*\.\s*Controls\s*\(', _rep_ctl, tail_rx=rf'\s*\.\s*{_OTHER_READ_RX}\b')

    def _rep_list(m, a, _tm):
        n = lit(m.group(1))
        return None if n is None else used(f'{mod}.TB_部品から読む({n}, "{m.group(2).capitalize()}", {args(a)})')
    expr = _replace_paren_call(expr, rf'(?<![\w.]){nm}\s*\.\s*({_FORM_WORD})\s*\.\s*(List|Selected)\s*\(', _rep_list)

    def _rep_prop(m):
        n = lit(m.group(1))
        return m.group(0) if n is None else used(f'{mod}.TB_部品から読む({n}, "{_norm_prop(m.group(2))}")')
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*({_FORM_WORD})\s*\.\s*{_OTHER_READ_RX}\b', _rep_prop, expr)
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*(?:Left|Top)\b', '0', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*(Caption|InsideWidth|InsideHeight|Width|Height)\b',
                  lambda m: used(f'{mod}.TB_部品から読む("", "{m.group(1)}")'), expr)
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*Visible\b', lambda m: used(f'TurboWV2.開いているか({mod}.TB_窓口名())'), expr)
    if known:
        alt = '|'.join(re.escape(k) for k in sorted(known, key=len, reverse=True))
        expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*({alt})(?![\w.])',
                      lambda m: used(f'{mod}.TB_部品から読む({lit(m.group(1))}, "Value")'), expr)
    return expr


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
        return lead + 'TB_隠すのみ = False: TB_閉じる = True: If Not TB_初期化中 Then TurboWV2.窓を即隠す TB_窓口名()'
    if re.fullmatch(rf'(?i){form_pre}\s*\.\s*Hide', s):
        return lead + 'TB_隠すのみ = True: TB_閉じる = True: If Not TB_初期化中 Then TurboWV2.窓を即隠す TB_窓口名()'
    if re.fullmatch(rf'(?i){form_pre}\s*\.\s*Repaint', s):
        return lead + 'DoEvents'
    m_show = re.match(rf'(?i)^{form_pre}\s*\.\s*Show\b\s*(.*)$', s)
    if m_show:
        if ctx.get('proc') in ('userform_initialize', 'userform_activate'):
            return lead + "' [Turbo] 入口マクロで表示"
        return lead + f'TB_開く {_show_is_modeless(m_show.group(1))}'

    # 子フォームの .Show / Unload 呼び出し置換
    if ctx.get('child_forms'):
        # Set d = ...VBComponents("子フォーム名").Designer → TB_<子フォーム>.TB_部品値読む エイリアス登録
        m_des = re.match(r'(?i)^Set\s+(\w+)\s*=\s*.+?VBComponents\s*\(\s*(__TBSTR\d+__)\s*\)\s*\.\s*Designer\s*$', s)
        if m_des:
            vname = m_des.group(1)
            tok = m_des.group(2)
            idx_m = re.fullmatch(r'__TBSTR(\d+)__', tok)
            strs_now = ctx.get('strs') or []
            if idx_m and int(idx_m.group(1)) < len(strs_now):
                lit = strs_now[int(idx_m.group(1))]
                if len(lit) >= 2 and lit[0] == '"' and lit[-1] == '"':
                    fname = lit[1:-1].replace('""', '"')
                    cinfo = next((v for v in ctx['child_forms'].values() if v['name'].lower() == fname.lower()), None)
                    if cinfo is not None:
                        ctx.setdefault('designer_aliases', {})[vname.lower()] = cinfo
                        ctx['used_children'].add(cinfo['name'])
                        return lead + f"' [Turbo] Designer 参照を {cinfo['module']}.TB_部品値読む へ変換"
        for cfn_low, cinfo in ctx['child_forms'].items():
            m_cs = re.match(rf'(?i)^{re.escape(cinfo["name"])}\s*\.\s*Show\b\s*(.*)$', s)
            if m_cs:
                ctx['used_children'].add(cinfo['name'])
                if ctx.get('outside'):
                    return lead + f'{cinfo["module"]}.TB_開く {_show_is_modeless(m_cs.group(1))}'
                return lead + f'{cinfo["module"]}.{cinfo["macro"]}'
            m_ul = re.fullmatch(rf'(?i)(Unload|Load)\s+{re.escape(cinfo["name"])}', s)
            if m_ul:
                ctx['used_children'].add(cinfo['name'])
                return lead + f'{cinfo["module"]}.' + ('TB_解放' if m_ul.group(1).lower() == 'unload' else 'TB_準備')
            res_c = _translate_other_form_stmt(s, lead, cinfo, ctx)
            if res_c is not None:
                return res_c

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
        if fp in ('left', 'top'):
            return lead + f'TB_位置書く "{fp.capitalize()}", CDbl({rhs})'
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
                    return lead + f'{name}_並び = Array(): {name}_選び = -1: TB_差分("{name}.__list") = Array(): TB_差分("{name}.__idx") = "-1": TB_欄を空に "{name}"'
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
                has_ev = name in ctx.get('event_ctls', ())
                if kind == 'ComboBox':
                    if has_ev:
                        return lead + f'TB_欄選ぶ "{name}", {name}_選び, {name}_並び, CStr({rhs})'
                    return lead + f'TB_値書く "{name}", CStr({rhs}): {name}_選び = TB_位置({name}_並び, CStr({rhs}))'
                w_ev = 'TB_欄書く' if has_ev else 'TB_値書く'
                if kind == 'TextBox':
                    return lead + f'{w_ev} "{name}", CStr({rhs})'
                if kind in ('CheckBox', 'ToggleButton'):
                    return lead + f'{w_ev} "{name}", IIf({rhs}, "1", "0")'
                if kind == 'OptionButton':
                    grp = ctx['groups'][name]
                    return lead + f'TB_択一書く "{grp}", "{name}", CBool({rhs})'
                if kind in ('MultiPage', 'TabStrip', 'SpinButton'):
                    if kind in ('MultiPage', 'TabStrip') and name in ctx.get('page_change_procs', ()):
                        return lead + f'TB_頁切替 "{name}", CStr({rhs})'
                    return lead + f'{w_ev} "{name}", CStr({rhs})'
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

    # 子フォームの Public 変数参照（ChildForm.VarName → TB_ChildForm.VarName）および Designer.Controls(...).Text/Value 変換
    if ctx.get('child_forms'):
        des_aliases = ctx.get('designer_aliases') or {}
        if des_aliases:
            for dv_low, cinfo in list(des_aliases.items()):
                def _rep_des_ctl(_m, arg_str, _tm, mod=cinfo['module'], cname=cinfo['name']):
                    ctx['used_children'].add(cname)
                    return f'{mod}.TB_部品値読む(CStr({_translate_expr(arg_str.strip(), ctx)}))'
                expr = _replace_paren_call(
                    expr,
                    rf'(?i)(?<![\w.]){re.escape(dv_low)}\s*\.\s*Controls\s*\(',
                    _rep_des_ctl,
                    tail_rx=r'\s*\.\s*(?:Text|Value)\b',
                )
        # 1行直書き VBComponents("子フォーム名").Designer.Controls(arg).Text/Value
        strs_now = ctx.get('strs') or []
        def _rep_inline_des(m, arg_str, _tm):
            tok = m.group(1)
            idx_m = re.fullmatch(r'__TBSTR(\d+)__', tok)
            if not idx_m or int(idx_m.group(1)) >= len(strs_now):
                return None
            lit = strs_now[int(idx_m.group(1))]
            if not (len(lit) >= 2 and lit[0] == '"' and lit[-1] == '"'):
                return None
            fname = lit[1:-1].replace('""', '"')
            cinfo = next((v for v in ctx['child_forms'].values() if v['name'].lower() == fname.lower()), None)
            if cinfo is None:
                return None
            ctx['used_children'].add(cinfo['name'])
            return f'{cinfo["module"]}.TB_部品値読む(CStr({_translate_expr(arg_str.strip(), ctx)}))'
        expr = _replace_paren_call(
            expr,
            r'(?i)(?:[\w.]+\s*\.\s*)?VBComponents\s*\(\s*(__TBSTR\d+__)\s*\)\s*\.\s*Designer\s*\.\s*Controls\s*\(',
            _rep_inline_des,
            tail_rx=r'\s*\.\s*(?:Text|Value)\b',
        )
        for cinfo in ctx['child_forms'].values():
            open_names = set(cinfo.get('pubs') or ()) | set(cinfo.get('pub_procs') or ())
            if open_names:
                pubs_alt = '|'.join(re.escape(p) for p in sorted(open_names, key=len, reverse=True))
                def _rep_cpub(m, mod=cinfo['module'], cname=cinfo['name']):
                    ctx['used_children'].add(cname)
                    return f'{mod}.{m.group(1)}'
                expr = re.sub(rf'(?i)(?<![\w.]){re.escape(cinfo["name"])}\s*\.\s*({pubs_alt})\b', _rep_cpub, expr)
            expr = _translate_other_form_reads(expr, cinfo, ctx)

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
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Left\b', 'TB_位置読む("Left")', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Top\b', 'TB_位置読む("Top")', expr)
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
    ctx['strs'] = strs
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
            m_wcc = re.fullmatch(rf'(?i)With\s+({child_alt})\s*\.\s*({_FORM_WORD})', s)
            if m_wcc:
                stack.append(f'{child_forms[m_wcc.group(1).lower()]["name"]}.{m_wcc.group(2)}')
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


def _sanitize_decl(line, as_child=False, exposed=()):
    masked, _ = _mask_strings(line)
    cd, _ = _split_code_comment(masked)
    if re.search(r'(?i)\bWithEvents\b|^\s*(?:Public\s+)?Event\b|^\s*Implements\b', cd):
        return f"' [Turbo省略] {line.strip()}"
    s = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', line)
    if not as_child and not any(re.search(rf'(?i)(?<!\w){re.escape(n)}(?!\w)', cd) for n in exposed):
        # 複数フォームを同一ブックに変換した際の Public 変数衝突を防ぐ
        s = re.sub(r'^(\s*)(?:Public|Global)\b(?!\s+(?:Const|Type|Enum|Declare)\b)', r'\1Private', s, flags=re.I)
    return _replace_msforms_consts(s)


def _outside_access_lines(controls, kinds, groups, lists, page_ctls, page_chg_map, dw, dh):
    """外から部品へ書く・読む公開の手と、隠したフォームを開き直すときの差分作り直し"""
    q = _vb_quote_flat
    by = {}
    for c in controls:
        if c.get('name'):
            by.setdefault(kinds[c['name']], []).append(c['name'])

    def cases(names):
        """1 行が長くなり過ぎないよう Case の並びを分ける"""
        return [', '.join(q(n.lower()) for n in names[i:i + 12]) for i in range(0, len(names), 12)]

    out = [
        '',
        "' --- 外（標準モジュール・別のフォーム）から部品へ書く・読む（元の「フォーム.部品.性質」に当たる） ---",
        'Public Sub TB_部品へ書く(ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0)',
        '    TB_準備',
        '    If Len(名) = 0 Then',
        '        Select Case LCase$(性質)',
        '            Case "caption": TB_性質書く "__caption", CStr(値)',
        f'            Case "width": TB_窓幅設定 CDbl(値), {dw}',
        f'            Case "insidewidth": TB_窓幅設定 CDbl(値) + {dw}, {dw}',
        f'            Case "height": TB_窓高設定 CDbl(値), {dh}',
        f'            Case "insideheight": TB_窓高設定 CDbl(値) + {dh}, {dh}',
        '            Case "left", "top": TB_位置書く 性質, CDbl(値)',
        '        End Select',
        '        TB_届ける',
        '        Exit Sub',
        '    End If',
        '    Select Case LCase$(性質)',
        '        Case "setfocus": TB_差分("__focus") = 名',
        '        Case "imemode": TB_差分("__ime") = TB_IME文字(CLng(値))',
        '        Case "backcolor", "forecolor": TB_性質書く 名 & "." & 性質, TB_色文字(CLng(値))',
        '        Case "enabled", "visible", "locked", "font.bold", "font.italic": TB_性質書く 名 & "." & 性質, IIf(CBool(値), "1", "0")',
        '        Case "caption", "tag", "left", "top", "width", "height", "font.size", "font.name": TB_性質書く 名 & "." & 性質, CStr(値)',
        '        Case Else',
        '            Select Case LCase$(名)',
    ]
    for n in lists:
        out.append(f'                Case {q(n.lower())}: TB_一覧へ書く {q(n)}, {"True" if kinds[n] == "ListBox" else "False"}, {n}_並び, {n}_選び, 性質, 値, 行, 列')
    for cs in cases(by.get('CheckBox', []) + by.get('ToggleButton', [])):
        out.append(f'                Case {cs}: TB_欄書く 名, IIf(CBool(値), "1", "0")')
    for n in by.get('OptionButton', []):
        out.append(f'                Case {q(n.lower())}: TB_択一書く {q(groups[n])}, {q(n)}, CBool(値)')
    for cs in cases(by.get('Label', [])):
        out.append(f'                Case {cs}: TB_性質書く 名 & ".Caption", CStr(値)')
    for n in page_chg_map:
        out.append(f'                Case {q(n.lower())}: TB_頁切替 {q(n)}, CStr(値)')
    out += [
        '                Case Else: TB_欄書く 名, CStr(値)',
        '            End Select',
        '    End Select',
        '    TB_届ける',
        'End Sub',
        '',
        'Public Function TB_部品から読む(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant',
        '    TB_準備',
        '    If Len(名) = 0 Then',
        '        Select Case LCase$(性質)',
        '            Case "caption": TB_部品から読む = TB_性質読む("__caption")',
        '            Case "left", "top": TB_部品から読む = TB_位置読む(性質)',
        '            Case Else: TB_部品から読む = CDbl(Val(TB_性質読む("_form." & 性質)))',
        '        End Select',
        '        Exit Function',
        '    End If',
        '    Select Case LCase$(性質)',
        '        Case "enabled", "visible", "locked", "font.bold", "font.italic": TB_部品から読む = (TB_性質読む(名 & "." & 性質) = "1")',
        '        Case "left", "top", "width", "height", "font.size": TB_部品から読む = CDbl(Val(TB_性質読む(名 & "." & 性質)))',
        '        Case "caption", "tag", "backcolor", "forecolor", "font.name": TB_部品から読む = TB_性質読む(名 & "." & 性質)',
        '        Case Else',
        '            Select Case LCase$(名)',
    ]
    for n in lists:
        out.append(f'                Case {q(n.lower())}: TB_部品から読む = TB_一覧から読む({q(n)}, {"True" if kinds[n] == "ListBox" else "False"}, {n}_並び, {n}_選び, 性質, 行, 列)')
    for cs in cases(by.get('CheckBox', []) + by.get('ToggleButton', [])):
        out.append(f'                Case {cs}: TB_部品から読む = (TB_文字(名) = "1")')
    for n in by.get('OptionButton', []):
        out.append(f'                Case {q(n.lower())}: TB_部品から読む = (TB_文字({q(groups[n])}) = {q(n)})')
    for cs in cases(by.get('Label', [])):
        out.append(f'                Case {cs}: TB_部品から読む = TB_性質読む(名 & ".Caption")')
    for cs in cases(by.get('MultiPage', []) + by.get('TabStrip', []) + by.get('SpinButton', [])):
        out.append(f'                Case {cs}: TB_部品から読む = CLng(Val(TB_文字(名)))')
    out += [
        '                Case Else: TB_部品から読む = TB_文字(名)',
        '            End Select',
        '    End Select',
        'End Function',
    ]
    if lists:
        out += [
            '',
            'Private Sub TB_一覧へ書く(ByVal 名 As String, ByVal 箱か As Boolean, ByRef 並び As Variant, ByRef 選び As Long, ByVal 性質 As String, ByVal 値 As Variant, ByVal 行 As Long, ByVal 列 As Long)',
            '    Select Case LCase$(性質)',
            '        Case "additem": 並び = TB_足す(並び, 値, 行): TB_差分(名 & ".__list") = 並び',
            '        Case "removeitem": TB_行を外す 並び, 選び, CLng(値), 名',
            '        Case "clear": 並び = Array(): 選び = -1: TB_差分(名 & ".__list") = Array(): TB_差分(名 & ".__idx") = "-1": TB_欄を空に 名',
            '        Case "list"',
            '            If 行 < 0 Then 並び = TB_配列化(値) Else TB_列を置く 並び, 行, 列, 値',
            '            TB_差分(名 & ".__list") = 並び',
            '        Case "listindex": TB_選択設定 名, 選び, CLng(値)',
            '        Case "selected": If CBool(値) Then TB_選択設定 名, 選び, 行',
            '        Case Else',
            '            If 箱か Then',
            '                TB_選択設定 名, 選び, TB_位置(並び, CStr(値))',
            '            Else',
            '                TB_欄選ぶ 名, 選び, 並び, CStr(値)',
            '            End If',
            '    End Select',
            'End Sub',
            '',
            'Private Function TB_一覧から読む(ByVal 名 As String, ByVal 箱か As Boolean, ByVal 並び As Variant, ByVal 選び As Long, ByVal 性質 As String, ByVal 行 As Long, ByVal 列 As Long) As Variant',
            '    Select Case LCase$(性質)',
            '        Case "listcount": TB_一覧から読む = TB_件数(並び)',
            '        Case "listindex": TB_一覧から読む = 選び',
            '        Case "list": If 行 < 0 Then TB_一覧から読む = 並び Else TB_一覧から読む = TB_列を読む(並び, 行, 列)',
            '        Case "selected": TB_一覧から読む = (選び = 行)',
            '        Case Else: If 箱か Then TB_一覧から読む = TB_列を読む(並び, 選び, 0) Else TB_一覧から読む = TB_文字(名)',
            '    End Select',
            'End Function',
        ]
    out += [
        '',
        "' Hide したフォームをもう一度開くとき、今の中身を画面へ出し直すための差分",
        'Private Sub TB_差分を作り直す()',
        '    Dim 鍵 As Variant, 後 As Object, 点 As Double',
        '    Set 後 = TB_差分: Set TB_差分 = TB_辞書()',
        '    For Each 鍵 In TB_変えた.Keys: TB_差分(鍵) = TB_変えた(鍵): Next 鍵',
        '    If TurboWV2.窓の位置を読む(TB_窓口名(), False, 点) Then TB_差分("__left") = CStr(点)',
        '    If TurboWV2.窓の位置を読む(TB_窓口名(), True, 点) Then TB_差分("__top") = CStr(点)',
        '    For Each 鍵 In TB_値.Keys: TB_差分(鍵) = TB_値(鍵): Next 鍵',
    ]
    for n in lists:
        drop = f'If TB_差分.Exists({q(n)}) Then TB_差分.Remove {q(n)}'
        out.append(f'    TB_差分({q(n + ".__list")}) = {n}_並び')
        if kinds[n] == 'ComboBox':
            out.append(f'    If {n}_選び >= 0 Then TB_差分({q(n + ".__idx")}) = CStr({n}_選び): {drop}')
        else:
            out.append(f'    TB_差分({q(n + ".__idx")}) = CStr({n}_選び): {drop}')
    for c in page_ctls:
        if kinds[c['name']] == 'TabStrip':
            out.append(f'    TB_差分({q(c["name"] + ".__tabs")}) = {c["name"]}_頁題')
    out += [
        '    For Each 鍵 In 後.Keys: TB_差分(鍵) = 後(鍵): Next 鍵',
        'End Sub',
    ]
    return out


def build_turbo_module(module_name, open_macro, dispatch_macro, html_file, form_name, info, controls, code,
                       resident=False, child_forms=None, as_child=False, pad=0, exposed=(), settings=None):
    """VBA ターボ標準モジュール（.bas 中身・CRLF）と HTML イベントメタ情報・変換後 controls を生成。
    exposed: 元のフォームの Public のうち、外（標準モジュール・別のフォーム）から呼ばれている名前（Public のまま残す）"""
    exposed = {str(n).lower() for n in (exposed or ())}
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
                    em['keydown_keys'] = _textbox_keydown_keys(pinfo['body']) if kinds.get(cname) == 'TextBox' else _detect_keys_in_body(pinfo['body'])
                    if kinds.get(cname) == 'ListBox':
                        em['keydown_arrow'] = _classify_listbox_arrow_keydown(pinfo['body'])
                    dispatch_cases[pname.lower()] = (pname, 'keydown_esc' if '27' in em['keydown_keys'].split(',') else 'keydown')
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
    # 値がコードから変わったときに _Change / _Click を動かす部品（MSForms と同じ。2026-12-23 に本物の UserForm で実測）
    event_procs = {}
    for c in controls:
        nm = c.get('name')
        if nm and kinds.get(nm) in ('ListBox', 'ComboBox', 'TextBox', 'CheckBox', 'ToggleButton', 'OptionButton', 'SpinButton'):
            pair = (change_procs.get(nm), click_procs.get(nm))
            if pair != (None, None):
                event_procs[nm] = pair

    for pname, pinfo in kept_procs.items():
        ctx['aliases'] = set()
        ctx['designer_aliases'] = {}
        ctx['proc'] = pname.lower()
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
        ctx['event_ctls'] = set(event_procs)
        expanded = _expand_with_control(pinfo['body'], ctx)
        new_body = [_translate_line(ln, ctx) for ln in expanded]
        ret_clean = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', pinfo['ret'])
        if pname.lower() in exposed:
            new_body.insert(0, '    TB_準備')      # 外から呼ばれたら、フォームを読み込んだ形（Initialize 済み）にしてから
        converted_procs[pname] = (pinfo['kind'], _sanitize_params(pinfo['params']), ret_clean, new_body)

    init_ime = ''
    for c in controls:
        im = c.get('ime_mode')
        if isinstance(im, int) and im in (1, 4, 5, 6, 7):
            init_ime = {1: 'on', 4: 'hiragana', 5: 'katakana', 6: 'katakanahalf', 7: 'alphafull'}[im]
            break

    pad_px = max(0, int(pad or 0))
    w_px = max(120, _px(iw_pt)) + pad_px * 2
    h_px = max(60, _px(ih_pt)) + pad_px * 2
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
        'Private TB_変えた As Object',
        'Private TB_準備済 As Boolean',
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
            lines.append(_sanitize_decl(d, as_child=as_child, exposed=exposed))

    # 公開入口 Sub
    lines += [
        '',
        f'Public Sub {open_macro}()',
        f'    TB_開く {"True" if resident else "False"}',
        'End Sub',
        '',
        "' Show に当たる（常駐 = True なら vbModeless）。先に TB_準備・TB_部品へ書く で入れた値はそのまま出る",
        'Public Sub TB_開く(ByVal 常駐 As Boolean)',
        '    Dim 初め As Object',
        '    If TurboWV2.前に出す(TB_窓口名()) Then Exit Sub',
        # 自分の出来事の中で Unload した後に開き直された（マクロ一覧から、もう一度マクロ一覧を開く）＝読み込み直す
        "    If TB_閉じる And Not TB_隠すのみ Then TB_準備済 = False    ' Unload した後は読み込み直す",
        '    If TB_準備済 Then',
        '        If TB_隠すのみ Then TB_差分を作り直す',
        '        TB_閉じる = False: TB_隠すのみ = False',
        '    Else',
        '        TB_準備',
        '    End If',
        '    If Not TB_準備済 Then Exit Sub',
    ]
    if has_act:
        lines += [
            '    TB_初期化中 = True',
            '    UserForm_Activate',
            '    TB_初期化中 = False',
            '    If TB_閉じる Then TB_準備済 = TB_隠すのみ: Exit Sub',
        ]
    lines += [
        '    Set 初め = TB_差分: Set TB_差分 = TB_辞書()',
        f'    TurboWV2.フォームを実行 ThisWorkbook.Path & {_vb_quote_flat(chr(92) + html_file)}, _',
        f'        {_vb_str(title)}, {w_px}, {h_px}, _',
        f'        TB_窓口名(), 初め, 常駐, {_vb_quote_flat(init_ime)}',
        '    If Len(TurboWV2.最後の誤り) > 0 Then',
        '        TB_準備済 = False',
        '        MsgBox TurboWV2.最後の誤り, vbExclamation, ' + _vb_str(title),
        '    ElseIf Not 常駐 And Not TB_隠すのみ Then',
        '        TB_準備済 = False',
        '    End If',
        'End Sub',
        '',
        "' Load に当たる（もう読み込んであれば何もしない）。マクロの一覧に並ばないよう Function にしてある",
        'Public Function TB_準備() As Boolean',
        '    If TB_閉じる And Not TB_隠すのみ Then TB_準備済 = False',
        '    If TB_準備済 Then Exit Function',
        '    TB_準備済 = True',
        '    TB_初期化',
    ]
    if has_init:
        lines += [
            '    TB_初期化中 = True',
            '    UserForm_Initialize',
            '    TB_初期化中 = False',
            '    If TB_閉じる Then TB_準備済 = False',
        ]
    lines += [
        'End Function',
        '',
        "' Unload に当たる",
        'Public Function TB_解放() As Boolean',
        '    If Not TB_準備済 Then Exit Function',
    ]
    if has_qclose:
        lines += [
            '    Dim 閉じ止め As Integer',
            '    TB_初期化中 = True',
            '    UserForm_QueryClose 閉じ止め, 1',
            '    TB_初期化中 = False',
            '    If 閉じ止め <> 0 Then Exit Function',
        ]
    if has_term:
        lines.append('    UserForm_Terminate')
    lines += [
        '    TurboWV2.外から閉じる TB_窓口名()',
        '    TB_準備済 = False',
        'End Function',
        '',
        'Public Function TB_窓口名() As String',
        f'    TB_窓口名 = "\'" & ThisWorkbook.Name & "\'!{module_name}.{dispatch_macro}"',
        'End Function',
        '',
        'Private Function TB_辞書() As Object',
        '    Set TB_辞書 = CreateObject("Scripting.Dictionary"): TB_辞書.CompareMode = vbTextCompare',
        'End Function',
        '',
        "' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す",
        'Public Function TB_届ける() As Boolean',
        '    If TB_初期化中 Or Len(TB_実行中) > 0 Or TB_差分 Is Nothing Then Exit Function',
        '    If TB_差分.Count = 0 Then Exit Function',
        '    If TurboWV2.差分を送る(TB_窓口名(), TB_差分) Then Set TB_差分 = TB_辞書()',
        'End Function',
    ]

    # 統一イベント窓口 Function
    lines += [
        '',
        f'Public Function {dispatch_macro}(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant',   # As Object だと、中で止めてリセットしたとき Excel が黙って終わる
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
    lines.append('            If 閉じ止め = 0 Then TB_準備済 = False')
    for low_ev, (pname, ev_kind) in dispatch_cases.items():
        lines.append(f'        Case {_vb_quote_flat(low_ev)}')
        if ev_kind == 'simple':
            lines.append(f'            {pname}')
        elif ev_kind == 'dbl':
            lines.append(f'            {pname} 止め')
        elif ev_kind in ('keydown', 'keydown_esc'):
            lines.append('            キー = CInt(Val(TB_補足(補足, "__key")))')
            lines.append('            シフト = CInt(Val(TB_補足(補足, "__shift")))')
            lines.append(f'            {pname} キー, シフト')
            if ev_kind == 'keydown_esc':     # KeyCode を消さなかった Esc は、UserForm と同じで Cancel のボタンを押したことになる
                lines.append('            If キー = 27 Then TB_差分("__esc") = "1"')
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
        '        TB_準備済 = TB_隠すのみ',
        '    End If',
        f'    Set {dispatch_macro} = TB_差分',
        '    Set TB_差分 = TB_辞書()',
        'End Function',
    ]

    # 初期化ヘルパー（改行を含む長文 Caption / Value も _vb_assign_lines で 100% 構文エラーゼロ）
    lines += [
        '',
        'Private Sub TB_初期化()',
        '    Set TB_値 = TB_辞書(): Set TB_差分 = TB_辞書(): Set TB_性質 = TB_辞書(): Set TB_変えた = TB_辞書()',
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

    storage_ctls = [
        c['name'] for c in controls
        if kinds.get(c['name']) == 'TextBox' and c.get('visible') is False
        and (settings is None or c['name'] in settings)
    ]
    # 設定の欄（元のフォームが Designer に焼いて残す TextBox）は、開くたびにブックの「フォームの設定」から読む
    kept_ctls = set(storage_ctls) | {c['name'] for c in controls if c['name'] in (settings or ()) and kinds.get(c['name']) == 'TextBox'}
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
            if nm in kept_ctls:
                lines.append(f'    TB_保存値復元 {_vb_quote_flat(nm)}')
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
        '    Dim 旧位置 As Long, 旧 As String',
        '    旧位置 = 選び変数: 旧 = TB_文字(名)',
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
        '    If 旧位置 = 新位置 And 旧 = TB_文字(名) Then Exit Sub',
        '    TB_変わった 名, (新位置 >= 0)',
        'End Sub',
        '',
        "' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）",
        'Private Sub TB_変わった(ByVal 名 As String, ByVal 押しも As Boolean)',
        '    Dim 印 As String',
        '    印 = "|" & LCase$(名) & "|"',
        '    If InStr(1, TB_選択中, 印, vbBinaryCompare) > 0 Then Exit Sub',
        '    TB_選択中 = TB_選択中 & 印',
        '    On Error GoTo TB_選択抜',
        '    Select Case LCase$(名)',
    ]
    for cname, (p_chg, p_clk) in event_procs.items():
        lines.append(f'        Case {_vb_quote_flat(cname.lower())}')
        if p_chg:
            lines.append(f'            If TB_実行中 <> {_vb_quote_flat(p_chg.lower())} Then {p_chg}')
        if p_clk:
            lines.append(f'            If 押しも And TB_実行中 <> {_vb_quote_flat(p_clk.lower())} Then {p_clk}')
    lines += [
        '    End Select',
        'TB_選択抜:',
        '    TB_選択中 = Replace(TB_選択中, 印, "")',
        'End Sub',
        '',
        'Private Sub TB_欄書く(ByVal 名 As String, ByVal 値 As String)',
        '    Dim 旧 As String',
        '    旧 = TB_文字(名)',
        '    TB_値書く 名, 値',
        '    If 旧 <> 値 Then TB_変わった 名, True',
        'End Sub',
        '',
        'Private Sub TB_欄選ぶ(ByVal 名 As String, ByRef 選び変数 As Long, ByVal 並び As Variant, ByVal 値 As String)',
        '    Dim 旧 As String, 旧位置 As Long',
        '    旧 = TB_文字(名): 旧位置 = 選び変数',
        '    TB_値書く 名, 値',
        '    選び変数 = TB_位置(並び, 値)',
        '    If 旧 <> 値 Or 旧位置 <> 選び変数 Then TB_変わった 名, (選び変数 >= 0)',
        'End Sub',
        '',
        "' 一覧の Clear で、選んでいた字も消える",
        'Private Sub TB_欄を空に(ByVal 名 As String)',
        '    If TB_差分.Exists(名) Then TB_差分.Remove 名',
        '    If Len(TB_文字(名)) = 0 Then Exit Sub',
        '    TB_値(名) = ""',
        '    TB_変わった 名, False',
        'End Sub',
    ]

    if page_chg_map:
        lines += [
            '',
            'Private Sub TB_頁切替(ByVal 名 As String, ByVal 新頁 As String)',
            '    Dim 旧頁 As String, 印 As String',
            '    旧頁 = TB_文字(名)',
            '    TB_値書く 名, 新頁',
            '    If 旧頁 = 新頁 Then Exit Sub',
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
        'Public Function TB_部品値読む(ByVal 名 As String) As String',
        '    If TB_値 Is Nothing Then TB_初期化',
        '    If TB_値.Exists(名) Then TB_部品値読む = CStr(TB_値(名))',
        'End Function',
        '',
        'Private Function TB_文字(ByVal 名 As String) As String',
        '    If TB_値.Exists(名) Then TB_文字 = CStr(TB_値(名))',
        'End Function',
        '',
        'Private Sub TB_値書く(ByVal 名 As String, ByVal 値 As String)',
        '    TB_値(名) = 値',
        '    If TB_差分.Exists(名 & ".__idx") Then TB_差分.Remove 名 & ".__idx"',
        '    TB_差分(名) = 値',
    ]
    if storage_ctls:
        cases = ', '.join(_vb_quote_flat(sn.lower()) for sn in storage_ctls)
        lines += [
            '    Select Case LCase$(名)',
            f'        Case {cases}',
            f'            TurboWV2.設定を書く ThisWorkbook, {_vb_quote_flat(form_name)}, 名, 値',
            '    End Select',
        ]
    lines += [
        'End Sub',
    ]
    if kept_ctls:
        lines += [
            '',
            "' ブックに残してある設定を読み、画面にも出す（画面の初めの値で上書きされないように差分へも入れる）",
            'Private Sub TB_保存値復元(ByVal 名 As String)',
            '    Dim 保存値 As String',
            f'    If Not TurboWV2.設定を読む(ThisWorkbook, {_vb_quote_flat(form_name)}, 名, 保存値) Then Exit Sub',
            '    TB_値(名) = 保存値',
            '    TB_差分(名) = 保存値',
            'End Sub',
        ]
    lines += [
        '',
        'Private Sub TB_動的値書く(ByVal 名 As String, ByVal 値 As Variant)',
        '    If VarType(値) = vbBoolean Then',
        '        TB_欄書く 名, IIf(CBool(値), "1", "0")',
        '    ElseIf IsNull(値) Or IsEmpty(値) Then',
        '        TB_欄書く 名, ""',
        '    Else',
        '        TB_欄書く 名, CStr(値)',
        '    End If',
        'End Sub',
        '',
        'Private Sub TB_択一書く(ByVal 群 As String, ByVal 名 As String, ByVal 状態 As Boolean)',
        '    Dim 旧 As String',
        '    旧 = TB_文字(群)',
        '    If 状態 = (旧 = 名) Then Exit Sub',
        '    TB_値書く 群, IIf(状態, 名, "")',
        '    If Len(旧) > 0 And 旧 <> 名 Then TB_変わった 旧, False',
        '    TB_変わった 名, True',
        'End Sub',
        '',
        'Private Function TB_性質読む(ByVal 鍵 As String) As String',
        '    If TB_性質.Exists(鍵) Then TB_性質読む = CStr(TB_性質(鍵))',
        'End Function',
        '',
        'Private Sub TB_性質書く(ByVal 鍵 As String, ByVal 値 As String)',
        '    TB_性質(鍵) = 値',
        '    TB_差分(鍵) = 値',
        '    TB_変えた(鍵) = 値',
        'End Sub',
        '',
        'Private Sub TB_窓幅設定(ByVal 外幅pt As Double, ByVal 枠差pt As Double)',
        '    Dim 内pt As Double',
        '    内pt = 外幅pt - 枠差pt: If 内pt < 60# Then 内pt = 60#',
        '    TB_性質("_form.Width") = CStr(外幅pt)',
        '    TB_性質("_form.InsideWidth") = CStr(内pt)',
        f'    TB_差分("__resize_w") = CStr(CLng(内pt * 4# / 3#) + {pad_px * 2})',
        '    TB_変えた("__resize_w") = TB_差分("__resize_w")',
        'End Sub',
        '',
        'Private Sub TB_窓高設定(ByVal 外高pt As Double, ByVal 枠差pt As Double)',
        '    Dim 内pt As Double',
        '    内pt = 外高pt - 枠差pt: If 内pt < 40# Then 内pt = 40#',
        '    TB_性質("_form.Height") = CStr(外高pt)',
        '    TB_性質("_form.InsideHeight") = CStr(内pt)',
        f'    TB_差分("__resize_h") = CStr(CLng(内pt * 4# / 3#) + {pad_px * 2})',
        '    TB_変えた("__resize_h") = TB_差分("__resize_h")',
        'End Sub',
        '',
        "' フォームの Left / Top（ポイント）。書けばそこに出し、読めば窓が今ある所を答える",
        'Private Sub TB_位置書く(ByVal 辺 As String, ByVal 点 As Double)',
        '    辺 = LCase$(辺)',
        '    TB_性質("_form." & 辺) = CStr(点)',
        '    TB_差分("__" & 辺) = CStr(点)',
        '    TB_変えた("__" & 辺) = CStr(点)',
        'End Sub',
        '',
        'Private Function TB_位置読む(ByVal 辺 As String) As Double',
        '    Dim 点 As Double',
        '    辺 = LCase$(辺)',
        '    点 = CDbl(Val(TB_性質読む("_form." & 辺)))',
        '    If Not TB_差分.Exists("__" & 辺) Then TurboWV2.窓の位置を読む TB_窓口名(), (辺 = "top"), 点',
        '    TB_位置読む = 点',
        'End Function',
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
        '    If 選び < 0 Then TB_欄を空に 名',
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

    lines += _outside_access_lines(controls, kinds, groups, lists, page_ctls, page_chg_map,
                                   round(w_pt - iw_pt, 2), round(h_pt - ih_pt, 2))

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
        lines.append(f'{"Public" if pname.lower() in exposed else "Private"} {kind} {pname}({params}){tail}')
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
                old.Name = f'TBdel_{int(time.time() * 1000) % 100000}'   # 名前は _ で始められない
            except Exception:
                pass
            vbcomps.Remove(old)
            old = None
        # 入れた物そのものを数える（消したばかりの部品が並びに残り、並びを読むと止まることがある）
        imported = vbcomps.Import(bas)
        if imported.Name.lower() != name.lower():
            imported.Name = name
        if abs(int(imported.CodeModule.CountOfLines) - want) <= 2:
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


def _text_to_vba_functions(name, text, max_bytes=600, max_lines=250):
    """長い文字列を返す Private Function の組（1 本の大きさは VBA の 64KB に収まるように分ける）"""
    stmts = []
    lines = text.split('\n')
    for i, ln in enumerate(lines):
        tail = ' & vbLf' if i < len(lines) - 1 else ''
        if not ln:
            if tail:
                stmts.append('vbLf')
            continue
        piece, size = '', 0
        for ch in ln:
            n = 14 if ord(ch) > 0xFFFF else (2 if ord(ch) > 0x7E or ch == '"' else 1)
            if size + n > max_bytes:
                stmts.append(_vb_literal(piece))
                piece, size = '', 0
            piece += ch
            size += n
        stmts.append(_vb_literal(piece) + tail)
    groups = [stmts[i:i + max_lines] for i in range(0, len(stmts), max_lines)] or [['""']]
    out = []
    for n, g in enumerate(groups, 1):
        out += ['', f'Private Function {name}{n}() As String', '    Dim 文 As String']
        out += [f'    文 = 文 & {x}' for x in g]
        out += [f'    {name}{n} = 文', 'End Function']
    return out, ' & '.join(f'{name}{n}()' for n in range(1, len(groups) + 1))


# どの画面の頭にも入れる物: 題の帯と ×・便りを受け皿（辞書）へ足す手・常駐のとき Excel を起こす手。
# 窓や画面から VBA を直に呼ばせると、VBA が止まった・消えた瞬間に Excel ごと落ちる。だから画面の側で持つ（2026-12-24d）
_TURBO_BAND = r'''<style>
html:root { padding-top: 32px !important; }
#tbband { position: fixed; left: 0; top: 0; right: 0; height: 32px; display: flex; align-items: center; background: #f3f3f3; color: #000;
  font: @F@px "Yu Gothic UI", "Segoe UI", sans-serif; user-select: none; z-index: 99999; app-region: drag; }
#tbband.wide { app-region: no-drag; }
#tbband.off { color: #8a8a8a; } #tbband.off > div:not(:hover) { color: #8a8a8a; }
#tbband > span { flex: 1; padding: 0 8px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
#tbband > div { width: 34px; height: 100%; display: flex; align-items: center; justify-content: center; app-region: no-drag;
  font: 10px "Segoe Fluent Icons", "Segoe MDL2 Assets"; }
#tbband > div:hover { background: rgba(0,0,0,.08); } #tbband > div:last-child:hover { background: #c42b1c; color: #fff; }
.tbedge { position: fixed; right: 0; bottom: 0; z-index: 99998; touch-action: none; }
.tbedge.r { top: 32px; width: 4px; cursor: ew-resize; } .tbedge.b { left: 0; height: 4px; cursor: ns-resize; }
.tbedge.c { width: 14px; height: 14px; cursor: nwse-resize; }
</style><script>(() => {
const N = window.__turboNonce, W = window.__turboWake, modal = window.__turboModal;
const T = window.__turboT;   // 予約の時刻（過ぎた時刻・窓ごとに 1 つ）
const wv = window.chrome.webview, H = wv.hostObjects, raw = wv.postMessage.bind(wv);
const zz = t => new Promise(r => setTimeout(r, t));
// 予約の期限（今から 2 秒）。過ぎたら Excel が捨てる＝ブックを閉じた後に予約が残って開き直すことが無い
const limit = () => { const d = new Date(); return 25569 + (Math.floor(d.getTime() / 1000) + 2 - d.getTimezoneOffset() * 60) / 86400; };
let nl = 0, esc = 0, calm = 0, c = 0, q = Promise.resolve(), busy = false;
// Esc の覚えは Excel の本線にも残り、次に始まるマクロが中断される。空の便りを送ると、受け手（VBA を通らない）が本線の上で消す
const wipe = () => { try { raw(''); } catch (e) { } };
window.addEventListener('keydown', e => { if (e.key === 'Escape') { esc = performance.now(); wipe(); } }, true);
const left = k => H.tbsara.Exists(k);
async function quiet() { if (esc <= calm) return; calm = esc; wipe(); await left(''); wipe(); await zz(10); }
let last = '', done = '';   // 足し終わった最後の便り・VBA が読み終わった最後の便り
// Excel に「読みに来て」と頼む。モーダルは VBA が自分で読んでいるので、3 秒読まれないとき（VBA が消えた）だけ
async function ring() {
  if (busy) return;
  busy = true;
  try {
    while (last !== done) {
      const k = last;
      if (modal) for (let t = 0; t < 12 && await left(k); t++) await zz(250);
      if (await left(k)) {
        const l = limit();
        try { await H.tbsara.Add(N + '_L' + (++nl), l); await quiet(); await H.tbxl.OnTime(T, W, l); }
        catch (e) { await zz(200); continue; }   // セルの編集中は断られる
        const t0 = performance.now(); let gone = false;   // 問い合わせで Excel を回す。期限が切れたら頼み直す
        for (let t = 0; !(gone = !(await left(k))) && performance.now() - t0 < 3200; t++) if (t > 300) await zz(250);
        if (!gone) continue;
      }
      done = k;
    }
  } catch (e) { done = last; } finally { busy = false; }
}
// ブックが閉じられた後の画面は、もう便りを出さない。seen: 0 = まだ聞いていない / 1 = 開いていた / -1 = 聞く手が通らないので確かめない
let seen = 0;
async function send(m) {
  await quiet();
  if (!modal && seen >= 0 && !m.endsWith(':CLOSEX')) try { await H.tbwb.Name; seen = 1; } catch (e) { if (seen === 1) return; seen = -1; }
  const k = N + '_' + (++c); await H.tbsara.Add(k, m); last = k; ring();
}
const post = m => (q = q.then(() => send(m)).catch(() => { }));
wv.postMessage = post;   // 画面の動き（前に作った HTML も）は postMessage のまま、行き先だけ受け皿に替わる
const say = s => post('TURBO:' + N + ':' + s);
const band = document.createElement('div'); band.id = 'tbband';
const name = document.createElement('span'); name.textContent = window.__turboTitle0 || '';
const key = (mark, act) => { const b = document.createElement('div'); b.textContent = mark; b.addEventListener('mousedown', e => e.preventDefault()); b.addEventListener('click', act); return b; };
const x = key('\uE8BB', () => say('CLOSEX')); window.__turboClose = () => say('CLOSEX');
band.append(name, x); document.documentElement.appendChild(band);
window.__turboTitle = t => { name.textContent = t; };
window.__turboBand = (b, f) => { if (b) band.style.background = b; if (f) band.style.color = f; };
let ime = window.__turboIme, bt = 0;
window.addEventListener('focus', () => { band.classList.remove('off'); clearTimeout(bt); say('FOCUS'); if (ime) { ime = 0; setTimeout(() => say('IME'), 100); setTimeout(() => say('IME'), 600); } });
window.addEventListener('blur', () => { band.classList.add('off'); clearTimeout(bt); bt = setTimeout(() => say('BLUR'), 300); });
// 帯をつかんで動かしている間、画面には何も届かない。画面に戻った（か、そのまま打ち始めた）ときに 1 回だけ知らせる
let away = false; const root = document.documentElement, back = () => { if (away) { away = false; say('POS'); } };
root.addEventListener('mouseleave', () => { away = true; }); root.addEventListener('mouseenter', back); window.addEventListener('keydown', back, true);
window.addEventListener('keydown', e => { if (e.altKey && e.key === 'F4') { e.preventDefault(); say('CLOSEX'); } }, true);
// 大きさを変えられるフォームは、最大にするボタンと、つかんで広げる縁（右・下・角）も画面の側で持つ
document.addEventListener('DOMContentLoaded', () => {
  if (document.body.dataset.resizable !== '1') return;
  const big = key('\uE922', () => say('MAX')); band.insertBefore(big, x);
  let max = false, want = '', run = false;
  window.__turboMax = on => { max = !!on; big.textContent = max ? '\uE923' : '\uE922'; band.classList.toggle('wide', max); };
  const push = async () => {   // 行き先だけを送る。前の分が読まれるまでに動いた途中の大きさは飛ばす
    if (run) return;
    run = true;
    while (want) { const m = want; want = ''; await say(m); for (let t = 0; t < 60 && await left(last); t++) await zz(4); }
    run = false;
  };
  for (const k of ['r', 'b', 'c']) {
    const g = document.createElement('div'); g.className = 'tbedge ' + k; root.appendChild(g); let from = null;
    g.addEventListener('pointerdown', e => { if (e.button || max) return; e.preventDefault(); g.setPointerCapture(e.pointerId); from = [e.clientX, e.clientY, innerWidth, innerHeight]; });   // 左上は動かないので窓の中の位置で測る（screenX は文字の拡大の分だけ縮んで数えられる）
    g.addEventListener('pointermove', e => { if (!from) return; want = 'SIZE\t' + Math.round(from[2] + (k === 'b' ? 0 : e.clientX - from[0])) + '\t' + Math.round(from[3] + (k === 'r' ? 0 : e.clientY - from[1])); push(); });
    for (const s of ['pointerup', 'pointercancel']) g.addEventListener(s, () => { from = null; });
  }
});
})();</script>'''


def _screen_css_common():
    return _TURBO_CSS[:_TURBO_CSS.index('</style>')]


def turbo_screen_mark():
    """どの画面にも共通の様式と動きの版（中身が変わったらランタイムを入れ直すための印）"""
    return hashlib.md5((_TURBO_CSS + _TURBO_TINT_CSS + _TURBO_JS + _TURBO_BAND).encode('utf-8')).hexdigest()[:8]


def turbo_full_runtime_source():
    """ランタイム＋どの画面にも共通の様式（CSS）と動き（JavaScript）"""
    css, css_expr = _text_to_vba_functions('様式の文', _screen_css_common())
    tint, tint_expr = _text_to_vba_functions('色の文', _TURBO_TINT_CSS)
    js, js_expr = _text_to_vba_functions('動きの文', _TURBO_JS)
    band, band_expr = _text_to_vba_functions('帯の文', _TURBO_BAND)
    src = turbo_runtime_source()
    ver = f'版: {TURBO_RUNTIME_VERSION}'
    src = src.replace(ver, f'{ver}  画面: {turbo_screen_mark()}', 1)
    body = [
        '',
        "' ---- モジュールに持たせた画面（HTML）のうち、どのフォームにも共通の所 ----",
        'Public Function 画面の様式(ByVal 背景 As String, ByVal 幅 As Long, ByVal 高さ As Long) As String',
        '    画面の様式 = Replace(Replace(Replace(' + css_expr + ', "@BG@", 背景), "@W@", CStr(幅)), "@H@", CStr(高さ))',
        'End Function',
        '',
        "' フォームに当てる色（ブルーなど）。地・線・淡い線・タブ・選んだ所・濃い線・指した所 の順",
        'Public Function 画面の色(ParamArray 色() As Variant) As String',
        '    Dim 鍵 As Variant, i As Long',
        '    鍵 = Array(' + ', '.join(_vb_quote_flat(k) for k in _TINT_KEYS) + ')',
        '    画面の色 = ' + tint_expr,
        '    For i = 0 To UBound(鍵): 画面の色 = Replace(画面の色, 鍵(i), CStr(色(i))): Next i',
        'End Function',
        '',
        'Public Function 画面の動き() As String',
        '    画面の動き = ' + js_expr,
        'End Function',
        '',
        "' 題の帯と、便りを受け皿へ足す手（フォームを実行 が、どの画面の頭にも入れる）",
        'Private Function 画面の帯() As String',
        '    画面の帯 = ' + band_expr,
        'End Function',
    ] + css + tint + js + band
    return src.rstrip('\r\n') + '\r\n' + '\r\n'.join(body) + '\r\n'


def embed_turbo_screen(vba_src, html_file, html_doc, bg=None, w=0, h=0, theme=None):
    """生成モジュールに画面（HTML）そのものを持たせる＝外の HTML ファイルが要らなくなる"""
    path_expr = f'ThisWorkbook.Path & {_vb_quote_flat(chr(92) + html_file)}'
    if vba_src.count(path_expr) != 1:
        raise ValueError(f'HTML を開く行が見つかりません: {html_file}')
    parts = [html_doc]
    css = _screen_css_common().replace('@BG@', bg or '').replace('@W@', str(w)).replace('@H@', str(h))
    shared = [(css, f'TurboWV2.画面の様式({_vb_quote_flat(bg or "")}, {w}, {h})'), (_TURBO_JS, 'TurboWV2.画面の動き()')]
    t_def = _TURBO_THEMES.get(theme or '') or {}
    if t_def.get('tint'):
        shared.insert(1, (t_def['css'], 'TurboWV2.画面の色(' + ', '.join(_vb_quote_flat(c) for c in t_def['tint']) + ')'))
    for text, expr in shared:
        if html_doc.count(text) == 1:
            a, b = parts[-1].split(text, 1)
            parts[-1:] = [a, (expr,), b]
    funcs, exprs = [], []
    for n, p in enumerate(parts):
        if isinstance(p, tuple):
            exprs.append(p[0])
        elif p:
            f, e = _text_to_vba_functions('TB_画面の文' + chr(ord('A') + n) , p)
            funcs += f
            exprs.append(e)
    body = ['', "' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---", 'Private Function TB_画面() As String',
            '    TB_画面 = ' + ' & '.join(exprs), 'End Function'] + funcs
    return vba_src.replace(path_expr, 'TB_画面()').rstrip('\r\n') + '\r\n' + '\r\n'.join(body) + '\r\n'


SETTINGS_SHEET = 'フォームの設定'


def find_settings_controls(codes, controls):
    """フォームが自分の Designer に焼いて残している TextBox の名前。
    「d = ….Designer」の d.Controls(式) に渡る部品名を、式の中の変数をさかのぼって集める"""
    boxes = {c['name'].lower(): c['name'] for c in controls if c.get('type') == 'TextBox'}
    if not boxes or not any(re.search(r'(?i)\.\s*Designer\b', x) for x in codes):
        return set()
    ident = re.compile(r'(?<![\w.])[^\W\d]\w*')
    texts, shared = set(), set()

    def take(expr, strs):
        texts.update(strs[int(m.group(1))].strip('"').lower() for m in re.finditer(r'__TBSTR(\d+)__', expr))
        return {m.group(0).lower() for m in ident.finditer(re.sub(r'__TBSTR\d+__', '', expr))}

    def assigned(rows, names):
        """names のどれかへ入れている行の右辺から文字列を拾い、右辺の変数の名前を返す"""
        rx = re.compile(r'(?i)^\s*(?:For\s+Each\s+|Set\s+|Let\s+)?(?:\w+\s*\.\s*)?(' + '|'.join(map(re.escape, names)) + r')\s*(?:\([^)]*\)\s*)?(?:=|\bIn\b)(.+)$')
        more = set()
        for c0, strs in rows:
            for part in _split_top_colons(c0):
                m = rx.match(part)
                if m:
                    more |= take(m.group(2), strs)
        return more

    for code in codes:
        if not re.search(r'(?i)\.\s*Designer\b', code):
            continue
        for proc in re.split(r'(?im)^[ \t]*End[ \t]+(?:Sub|Function|Property)\b.*$', code):
            if not re.search(r'(?i)\.\s*Designer\b', proc) or not re.search(r'(?i)\.\s*Controls\s*\(', proc):
                continue
            rows = []
            for ln in _join_logical_lines(proc.splitlines()):
                masked, strs = _mask_strings(ln)
                rows.append((_split_code_comment(masked)[0], strs))
            alias = {m.group(1).lower() for c0, _ in rows for m in [re.match(r'(?i)^\s*Set\s+(\w+)\s*=.*\.\s*Designer\s*$', c0.rstrip())] if m}
            head = re.compile(r'(?i)(?:\.\s*Designer' + ''.join('|(?<![\\w.])' + re.escape(a) for a in alias) + r')\s*\.\s*Controls\s*\(')
            names = set()
            for c0, strs in rows:
                for m in head.finditer(c0):
                    end = _paren_end(c0, m.end() - 1)
                    names |= take(c0[m.end():end] if end > 0 else '', strs)
            local = {x.lower() for c0, _ in rows if re.match(r'(?i)^\s*(?:Dim|Static)\s', c0)
                     for x in re.findall(r'(?:^\s*(?:Dim|Static)\s+|,\s*)(\w+)', re.sub(r'\([^)]*\)', '', c0), re.I)}
            seen = set()
            while names - seen:
                now = names - seen
                seen |= now
                names |= assigned(rows, now)
            shared |= {x for x in seen if x not in local}
    shared -= {'split', 'array', 'vbtab', 'vbcrlf', 'vblf', 'cstr', 'trim', 'join', 'replace'}
    if shared:
        near = re.compile(r'(?i)(?<!\w)(?:' + '|'.join(map(re.escape, shared)) + r')\s*=')
        for code in codes:
            rows = []
            for ln in (code.splitlines() if near.search(code) else ()):
                if near.search(ln):
                    masked, strs = _mask_strings(ln)
                    rows.append((_split_code_comment(masked)[0], strs))
            assigned(rows, shared)
    return {boxes[n] for n in texts if n in boxes}


def store_form_settings(wb, form_name, values):
    """設定の値をブックの「フォームの設定」シートへ移す（もう入っている物は触らない）。足した名前を返す"""
    if not values:
        return []
    ws = next((x for x in wb.Worksheets if x.Name == SETTINGS_SHEET), None)
    if ws is None:
        cur = wb.ActiveSheet
        ws = wb.Worksheets.Add(None, wb.Worksheets(wb.Worksheets.Count))
        ws.Name = SETTINGS_SHEET
        ws.Range('A:C').NumberFormat = '@'
        ws.Range('A1:C1').Value = (('フォーム', '部品', '値'),)
        cur.Activate()
        ws.Visible = 2
    last = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
    have = {(str(ws.Cells(r, 1).Value or '').lower(), str(ws.Cells(r, 2).Value or '').lower()) for r in range(2, last + 1)}
    added = []
    for nm, val in values.items():
        if (form_name.lower(), nm.lower()) in have:
            continue
        last += 1
        text = str(val or '').replace('\r\n', '\n').replace('\r', '\n')
        ws.Cells(last, 1).Value = form_name
        ws.Cells(last, 2).Value = nm
        ws.Cells(last, 3).Value = ("'" + text) if text.startswith("'") else text
        added.append(nm)
    return added


def ensure_close_hook(wb):
    """ブックを閉じる前に TurboWV2 を片付ける 1 行を ThisWorkbook の Workbook_BeforeClose に入れる（あれば何もしない）。

    2026-12-23: 開いたままの常駐の窓は、ブックが閉じて VBA が消えた後も呼び戻してくる＝Excel ごと落ちた。
    → 'same' / 'added' / 'none'（ThisWorkbook が取れない）"""
    call = f'{TURBO_RUNTIME_NAME}.完全に片付ける'
    try:
        cm = wb.VBProject.VBComponents(wb.CodeName or 'ThisWorkbook').CodeModule
        lines = cm.Lines(1, cm.CountOfLines).split('\r\n') if cm.CountOfLines else []
    except Exception:
        return 'none'
    if any(call in ln and not ln.lstrip().startswith("'") for ln in lines):
        return 'same'
    line = f"    {call}   ' HTML の窓を先に片付ける（開いたまま閉じると Excel ごと落ちる）"
    for k, ln in enumerate(lines):
        if re.match(r'(?i)\s*(?:Private |Public )?Sub\s+Workbook_BeforeClose\b', ln):
            while lines[k].rstrip().endswith(' _'):
                k += 1
            cm.InsertLines(k + 2, line)
            return 'added'
    cm.InsertLines(cm.CountOfLines + 1, f'Private Sub Workbook_BeforeClose(Cancel As Boolean)\r\n{line}\r\nEnd Sub')
    return 'added'


def ensure_turbo_runtime(wb):
    """TurboWV2 ランタイムをブックに入れる／更新する（温存窓・AddressOf コールバック残存による VBE7 クラッシュを防ぐため、同版でも必ず先に完全に片付ける）"""
    found, have = False, ''
    for c in wb.VBProject.VBComponents:
        if c.Name.lower() == TURBO_RUNTIME_NAME.lower():
            found = True
            cm = c.CodeModule
            n = cm.CountOfLines
            head = cm.Lines(1, min(n, 30)) if n else ''
            have = turbo_runtime_version(head) if f'画面: {turbo_screen_mark()}' in head else ''
            break
    if found:
        try:
            wb.Application.Run(f"'{wb.Name}'!{TURBO_RUNTIME_NAME}.完全に片付ける")
        except Exception:
            pass
    if have == TURBO_RUNTIME_VERSION:
        ensure_close_hook(wb)
        return 'same'
    if not _import_vba_module(wb, turbo_full_runtime_source(), TURBO_RUNTIME_NAME):
        return 'failed'
    ensure_close_hook(wb)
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


def _public_names(fcode):
    """フォームのコード → (Public 変数の名前, Public の手続きの名前)"""
    decls, procs, _ = parse_form_code(fcode)
    pubs = set()
    for ln in decls:
        m = re.match(r'(?i)^\s*(?:Public|Global)\s+(?!Const\b|Enum\b|Type\b|Declare\b|Event\b)(?:WithEvents\s+)?(.+)$',
                     _split_code_comment(_mask_strings(ln)[0])[0])
        if m:
            for part in _split_top_sep(m.group(1), ','):
                mt = re.match(rf'\s*({_FORM_WORD})', part)
                if mt:
                    pubs.add(mt.group(1))
    return pubs, {n for n, p in procs.items() if p['vis'].lower() != 'private'}


def _comp_code(comp):
    try:
        cm = comp.CodeModule
        return cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
    except Exception:
        return ''


def _collect_child_forms(wb, owner, comp, code, active_set, active_mods=None):
    """このフォームが触っている別のフォーム（同じブックか元のブック）の情報を集める。
    active_set は変換の途中のフォーム（親）。呼び合う形でも名前は要るので情報には入れ、変換し直しはしない"""
    if owner is None:
        return {}, {}
    child_info = {}
    child_comps = {}
    same_book = (owner.Name == wb.Name)
    here = {c.Name.lower() for c in wb.VBProject.VBComponents}
    for f in owner.VBProject.VBComponents:
        if f.Type != 3 or f.Name == comp.Name:
            continue
        if (not same_book) and f.Name.lower() in here:
            continue
        if not re.search(r'(?<![\w.])' + re.escape(f.Name) + r'(?!\w)', code, re.I):
            continue
        child_info[f.Name] = form_ref_info(f, (active_mods or {}).get(f.Name))
        if f.Name not in active_set:
            child_comps[f.Name] = f
    return child_info, child_comps


def form_ref_info(f, mod_macro=None):
    """別のフォーム・標準モジュールから名指しされるフォームの情報（モジュール名・開くマクロ・公開の名前・部品の名前）"""
    ident = turbo_ident(f.Name, 'フォーム')
    pubs, pub_procs = _public_names(_comp_code(f))
    try:
        ctls = {c.Name.lower(): c.Name for c in f.Designer.Controls}
    except Exception:
        ctls = None
    module, macro = mod_macro or (f'TB_{ident}'[:31], f'{ident}をターボで開く')
    return {'name': f.Name, 'module': module, 'macro': macro, 'pubs': pubs, 'pub_procs': pub_procs, 'controls': ctls}


def _names_used_outside(owner, comp, code):
    """元のフォームの Public のうち、ほかのモジュールから呼ばれている名前"""
    pubs, pub_procs = _public_names(code)
    names = pubs | pub_procs
    found = set()
    if owner is None or not names:
        return found
    form_rx = re.compile(r'(?<![\w.])' + re.escape(comp.Name) + r'(?!\w)', re.I)
    for c in owner.VBProject.VBComponents:
        if c.Name == comp.Name or len(found) == len(names):
            continue
        other = _comp_code(c)
        if not form_rx.search(other):
            continue
        found |= {n for n in names if re.search(r'(?<=\.)' + re.escape(n) + r'(?!\w)', other, re.I)}
    return found


def _translate_designer_settings(body):
    """「Set d = ブック.VBProject.VBComponents(フォーム名).Designer」＋「d.Controls(部品名).Text」の組を、
    TurboWV2 の設定の置き場の手へ替える。(新しい行, 替えた [(前, 後)]) を返す（組になっていなければ触らない）"""
    set_rx = re.compile(r'(?i)^(\s*)Set\s+(\w+)\s*=\s*(.+?)\s*\.\s*VBProject\s*\.\s*VBComponents\s*\((.+)\)\s*\.\s*Designer\s*$')
    found = {}
    codes = []
    for ln in body:
        masked, strs = _mask_strings(ln)
        c0, cmt = _split_code_comment(masked)
        codes.append((c0, cmt, strs))
        m = set_rx.match(c0.rstrip())
        if m:
            found.setdefault(m.group(2).lower(), set()).add(_unmask_strings(m.group(4).strip(), strs))
    names = {v: next(iter(x)) for v, x in found.items() if len(x) == 1}
    names = {v: x for v, x in names.items()
             if any(re.search(r'(?i)(?<![\w.])' + re.escape(v) + r'\s*\.\s*Controls\s*\(', c) for c, _, _ in codes)}
    if not names:
        return body, []
    alt = '|'.join(map(re.escape, names))
    head = re.compile(r'(?i)(?<![\w.])(' + alt + r')\s*\.\s*Controls\s*\(')
    out, changed = [], []
    for ln, (c0, cmt, strs) in zip(body, codes):
        new = c0
        m = set_rx.match(c0.rstrip())
        if m and m.group(2).lower() in names:
            new = f'{m.group(1)}Set {m.group(2)} = TurboWV2.設定の置き場({m.group(3)}, {m.group(4).strip()})'
        else:
            pos = 0
            while True:
                m = head.search(new, pos)
                if not m:
                    break
                close = _paren_end(new, m.end() - 1)
                tail = re.match(r'(?i)\s*\.\s*(?:Text|Value)(?!\w)', new[close + 1:]) if close > 0 else None
                if not tail:
                    pos = m.end()
                    continue
                var, form = m.group(1), names[m.group(1).lower()]
                ctl = new[m.end():close].strip()
                rest = new[close + 1 + tail.end():]
                asg = re.match(r'\s*=\s*(.+)$', rest.rstrip())
                if asg and not new[:m.start()].strip():
                    new = f'{new[:m.start()]}TurboWV2.設定を書く {var}, \x01{form}\x01, {ctl}, {asg.group(1)}'
                    break
                call = f'TurboWV2.設定の値({var}, \x01{form}\x01, {ctl})'
                new = new[:m.start()] + call + rest
                pos = m.start() + len(call)
        if new != c0:
            r = _unmask_strings(new, strs).replace('\x01', '') + (_unmask_strings(cmt, strs) if cmt else '')
            changed.append((ln.strip(), r.strip()))
            out.append(r)
        else:
            out.append(ln)
    return out, changed


def translate_outside_callers(code, forms):
    """標準モジュールのコードの中の「フォーム名.～」を、変換済みフォームの公開の手へ替える。
    forms: {フォーム名: form_ref_info の形}。(新しいコード, 替えた [(手続き, 前, 後)], まだフォームを名指ししている行) を返す"""
    info = {k.lower(): v for k, v in forms.items()}
    if not info:
        return code, [], []
    name_rx = re.compile(r'(?i)(?<!\w)(' + '|'.join(re.escape(v['name']) for v in sorted(info.values(), key=lambda x: -len(x['name']))) + r')(?!\w)')
    ctx = {'form': '\x00', 'canon': {}, 'kinds': {}, 'groups': {}, 'names_alt': '', 'width': 0, 'height': 0,
           'inside_width': 0, 'inside_height': 0, 'aliases': set(), 'use_pages': set(), 'child_forms': info,
           'used_children': set(), 'local_vars': set(), 'outside': True}
    nl = '\r\n' if '\r\n' in code else '\n'
    out, changed, left = [], [], []
    body, proc = [], None

    def flush():
        moved, swaps = _translate_designer_settings(body)
        if swaps:
            body[:] = moved
            changed.extend((proc, a, b) for a, b in swaps)
        for ln in body:
            c0 = _split_code_comment(_mask_strings(ln)[0])[0]
            if re.search(r'(?i)=\s*\w+\s*\.\s*Designer\s*$', c0.rstrip()):
                left.append((proc, ln.strip()))       # 部品を変数に受けてから焼く形は、手で直す所として返す
        joined = _join_logical_lines(body)
        text = '\n'.join(_split_code_comment(_mask_strings(x)[0])[0] for x in joined)
        if not name_rx.search(text):
            out.extend(body)
            return
        ctx['aliases'], ctx['designer_aliases'], ctx['proc'] = set(), {}, (proc or '').lower()
        raw = _expand_with_control(joined, ctx)
        new = []
        for ln in raw:
            c0 = _split_code_comment(_mask_strings(ln)[0])[0]
            if name_rx.search(c0):
                r = _translate_line(ln, ctx)
                changed.append((proc, ln.strip(), r.strip()))
                new.extend(r.split('\r\n'))
                c1 = _split_code_comment(_mask_strings(r)[0])[0]
                if any(not m.group(0).startswith('TB_') for m in name_rx.finditer(re.sub(r'(?<!\w)TB_\w+', '', c1))):
                    left.append((proc, r.strip()))
            else:
                new.append(ln)
        # 触っていない行は元の改行（継続行）のまま残す
        out.extend(_restore_continuations(body, new))

    for ln in code.split(nl):
        m = _PROC_HEAD.match(ln) if proc is None else None
        if m:
            out.append(ln)
            proc, body = m.group(3), []
        elif proc is not None and _PROC_END.match(ln):
            flush()
            out.append(ln)
            proc, body = None, []
        elif proc is not None:
            body.append(ln)
        else:
            out.append(ln)
    out.extend(body)
    return nl.join(out), changed, left


def _restore_continuations(orig, new):
    """継続行（ _）をつないだ行のうち、中身が変わっていない物は元の複数行に戻す"""
    groups, buf = {}, []
    for ln in orig:
        buf.append(ln)
        if not re.search(r'\s_\s*$', ln):
            if len(buf) > 1:
                groups[_join_logical_lines(buf)[0]] = buf
            buf = []
    out = []
    for ln in new:
        out.extend(groups.get(ln, [ln]))
    return out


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


def _pick_turbo_page(targets, skip=()):
    """CDP の一覧から、ターボの画面が出ているページの口を選ぶ（モジュールから渡した画面は番地が about:blank のまま）"""
    for t in targets:
        ws_url = t.get('webSocketDebuggerUrl')
        if t.get('type') != 'page' or not ws_url or ws_url in skip:
            continue
        if 'about:blank' not in t.get('url', ''):
            return ws_url
        try:
            probe = _MiniWs(ws_url, timeout=2.0)
            try:
                if probe.eval_js('Boolean(window.__turboState)') is True:
                    return ws_url
            finally:
                probe.close()
        except Exception:
            continue
    return None


def _press_turbo_x(ws_url):
    """題の帯の × を押す（窓の受け手は Windows の物なので、WM_CLOSE を送っても閉じない）"""
    if not ws_url:
        return False
    ws = _MiniWs(ws_url, timeout=3.0)
    try:
        return ws.eval_js('Boolean(window.__turboClose) && (window.__turboClose(), true)') is True
    finally:
        ws.close()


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
                ws_url = _pick_turbo_page(_list_cdp_targets())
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
                            _press_turbo_x(ws_url)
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
                                ch_ws_url = _pick_turbo_page(_list_cdp_targets(), skip=(ws_url,))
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
                                _press_turbo_x(ch_ws_url)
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

        for _ in range(20):
            if not user32.IsWindowVisible(hwnd) or _press_turbo_x(_pick_turbo_page(_list_cdp_targets())):
                break
            time.sleep(0.1)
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
                                reuse_box.setdefault('shown_at', time.perf_counter())
                                time.sleep(0.03)
                                if _press_turbo_x(_pick_turbo_page(_list_cdp_targets())):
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

    embed = bool(getattr(args, 'embed', False))
    html_file = _html_filename(base + '_turbo')
    html_path = os.path.join(wb.Path, html_file)
    if not embed and os.path.exists(html_path):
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

    active_mods = dict(getattr(args, '_active_mods', None) or {})
    active_mods[comp.Name] = (module_name, open_macro)
    child_forms, child_comps = _collect_child_forms(wb, owner, comp, code, active_set, active_mods)

    # 設定の欄の値はブックのシートへ移し、コードにも画面にも書かない（合言葉などが写らないように）
    settings = find_settings_controls([_comp_code(c) for c in (owner or wb).VBProject.VBComponents], controls)
    moved = store_form_settings(wb, comp.Name, {c['name']: c.get('value') for c in controls if c['name'] in settings})
    for c in controls:
        if c['name'] in settings:
            c['value'] = ''

    pad_px = max(0, int(getattr(args, 'pad', 0) or 0))
    vba_src, event_meta, controls, used_children = build_turbo_module(
        module_name, open_macro, dispatch_macro, html_file, comp.Name, info, controls, code,
        resident=resident, child_forms=child_forms, as_child=as_child, pad=pad_px,
        exposed=_names_used_outside(owner, comp, code), settings=settings,
    )
    clean_text = getattr(args, 'clean_text', None)
    align_flag = bool(getattr(args, 'align', False))
    html_doc, w_px, h_px = build_turbo_html(
        str(info.get('caption') or base), info, controls, event_meta,
        theme=theme, clean_text=clean_text, align=align_flag, pad=pad_px,
    )

    # 実際に呼ばれる子フォームがあれば先に再帰変換する
    converted_children = []
    for cfn in sorted(used_children):
        if cfn not in child_comps:      # いま変換している途中の親（呼び合う形）
            continue
        cinfo = child_forms[cfn]
        have_mod = any(x.Name.lower() == cinfo['module'].lower() for x in wb.VBProject.VBComponents)
        c_html = os.path.join(wb.Path, _html_filename(cfn + '_turbo'))
        if have_mod and (embed or os.path.exists(c_html)) and not getattr(args, 'overwrite', False):
            converted_children.append(f"{cfn}（変換済みを利用）")
            continue
        sub_ns = SimpleNamespace(
            posargs=[cfn], name=None, theme=theme, resident=False,
            with_modules=bool(getattr(args, 'with_modules', False)),
            clean_text=clean_text, align=align_flag, pad=pad_px,
            overwrite=True, png=False, test_flag=False, embed=embed,
            _active=active_set, _active_mods=active_mods, _as_child=True, _skip_compile=True,
        )
        if cmd_turbo_from_userform(sub_ns):
            converted_children.append(f"{cfn} → {cinfo['module']}.{cinfo['macro']}")

    with_mods = bool(getattr(args, 'with_modules', False))
    vba_src, deps, copied, foreign = _resolve_cross_book_deps(owner, wb, comp, vba_src, with_modules=with_mods)

    st = ensure_turbo_runtime(wb)
    if st == 'failed':
        print(f'エラー: {TURBO_RUNTIME_NAME} の導入に失敗しました')
        return False

    if embed:
        vba_src = embed_turbo_screen(
            vba_src, html_file, html_doc,
            _TURBO_THEMES[theme]['meta'].get('bg') or info.get('back_color') or '#f0f0f0', w_px, h_px, theme=theme)
    else:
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
    print(f'HTML: {"モジュールの中" if embed else html_path}（{w_px}×{h_px}px / テーマ {theme} / 背景 {bg_disp} / コントロール {len(controls)} 個）')
    print(f'マクロ: {module_name}.{open_macro}（モード: {"常駐" if resident else "モーダル"}）')
    print(f'ランタイム: {TURBO_RUNTIME_NAME} {TURBO_RUNTIME_VERSION}（{st}）')
    if moved:
        print(f'設定の置き場: シート「{SETTINGS_SHEET}」（見えない状態）へ {"・".join(moved)} を移しました')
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


# ============================================================
#  テーマ一括比較シート生成（turbo-palette）
# ============================================================

def _compose_palette_image(entries, out_path, cols=3):
    """複数テーマの実窓 PNG を 1 枚の比較シート画像へ合成する"""
    from PIL import Image, ImageDraw
    valid = [e for e in entries if e.get('path') and os.path.exists(e['path'])]
    if not valid:
        return None
    cols = max(1, min(int(cols or 3), len(valid)))
    rows = (len(valid) + cols - 1) // cols
    cell_w, cell_h, hdr_h, pad = 420, 360, 34, 16
    sheet_w = pad + cols * (cell_w + pad)
    sheet_h = pad + rows * (cell_h + hdr_h + pad)
    canvas = Image.new('RGB', (sheet_w, sheet_h), (236, 240, 246))
    draw = ImageDraw.Draw(canvas)

    for idx, e in enumerate(valid):
        r, c = divmod(idx, cols)
        x = pad + c * (cell_w + pad)
        y = pad + r * (cell_h + hdr_h + pad)
        ok = (e.get('status') == 'PASS')
        band_bg = (29, 95, 180) if ok else (185, 28, 28)
        draw.rectangle([x, y, x + cell_w, y + hdr_h], fill=band_bg)
        label = f"{e.get('theme', '')}  [{e.get('status', '')}]  {e.get('note', '')}".strip()
        draw.text((x + 10, y + 10), label, fill=(255, 255, 255))
        draw.rectangle([x, y + hdr_h, x + cell_w, y + hdr_h + cell_h], fill=(255, 255, 255), outline=(180, 190, 205))
        with Image.open(e['path']) as im:
            im = im.convert('RGB')
            im.thumbnail((cell_w - 8, cell_h - 8), Image.Resampling.LANCZOS)
            ox = x + (cell_w - im.width) // 2
            oy = y + hdr_h + (cell_h - im.height) // 2
            canvas.paste(im, (ox, oy))

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    canvas.save(out_path, 'PNG')
    return out_path


def cmd_turbo_palette(args):
    """1 フォーム（または turbo-build 設計図 JSON）を複数テーマで一括撮影し、比較シート PNG と WCAG 監査表を出力する"""
    pos = list(args.posargs or [])
    if not pos:
        print('使い方: turbo-palette <フォーム名|設計図.json> [--themes blue,wine,green,purple,brown,cream,dark] [--out 画像.png] [--cols 3] [--clean-text] [--align] [--pad 0]')
        return False
    target = pos[0]
    raw_themes = getattr(args, 'themes', None) or 'blue,wine,green,purple,brown,cream,dark'
    theme_list = [t.strip().lower() for t in str(raw_themes).split(',') if t.strip()]
    bad = [t for t in theme_list if t not in _TURBO_THEMES]
    if bad:
        print(f'エラー: 未知のテーマがあります: {", ".join(bad)}（選べるテーマ: {_TURBO_THEME_WORDS}）')
        return False
    out_path = os.path.abspath(getattr(args, 'out_opt', None) or os.path.join(SCRIPT_DIR, '_turbo_palette.png'))
    cols = int(getattr(args, 'cols', 3) or 3)
    is_json = target.lower().endswith('.json') and os.path.exists(target)
    xl, wb = get_workbook(None)
    tmp_dir = tempfile.mkdtemp(prefix='tb_pal_')
    entries = []
    all_ok = True
    try:
        for t in theme_list:
            t_png = os.path.join(tmp_dir, f'{t}.png')
            if is_json:
                spec = json.loads(Path(target).read_text(encoding='utf-8'))
                base = getattr(args, 'name', None) or spec.get('name') or Path(target).stem
                ok_gen = cmd_turbo_build(SimpleNamespace(
                    posargs=[target], sample=False, name=base, theme=t,
                    resident=False, overwrite=True, png=False, test_flag=False,
                ))
            else:
                base = getattr(args, 'name', None) or target
                ok_gen = cmd_turbo_from_userform(SimpleNamespace(
                    posargs=[target], name=getattr(args, 'name', None), theme=t,
                    resident=False, with_modules=bool(getattr(args, 'with_modules', False)),
                    clean_text=getattr(args, 'clean_text', None), align=bool(getattr(args, 'align', False)),
                    pad=int(getattr(args, 'pad', 0) or 0),
                    overwrite=True, png=False, test_flag=False,
                ))
            if not ok_gen:
                entries.append({'theme': t, 'path': None, 'status': 'FAIL', 'note': 'gen_err'})
                all_ok = False
                continue
            ident = turbo_ident(base, 'フォーム')
            macro_spec = f"'{wb.Name}'!{('TB_' + ident)[:31]}.{ident}をターボで開く"
            rep = _drive_live_turbo_session(xl, wb, macro_spec, out_png=t_png, actions=(), measure_reuse=False)
            aud = rep.get('audit') or {}
            errs, warns = _collect_turbo_lint_issues(aud)
            lc_n = len(aud.get('low_contrast') or [])
            tc_n = len(aud.get('text_clipped') or [])
            ok_t = bool(rep.get('ok') and not errs and lc_n == 0)
            note = f"err:{len(errs)} lc:{lc_n} tc:{tc_n}"
            entries.append({'theme': t, 'path': rep.get('png'), 'status': 'PASS' if ok_t else 'WARN', 'note': note})
            if errs:
                all_ok = False
        sheet = _compose_palette_image(entries, out_path, cols=cols)
        print(f'===== turbo-palette: {target}（{len(theme_list)} テーマ）=====')
        for e in entries:
            print(f"  - {e['theme']:8s}: {e['status']:4s} ({e['note']})")
        print(f'比較シート: {sheet}')
        return all_ok
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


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
        clean_text=getattr(args, 'clean_text', None),
        align=bool(getattr(args, 'align', False)),
        pad=int(getattr(args, 'pad', 0) or 0),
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


# ============================================================
#  モダン HTML フォーム直接設計・生成（turbo-build）
#  Flexbox / CSS Grid 3段構造 ＋ CSS 変数デザイン・トークン ＋ 操作フィードバック
# ============================================================

_TURBO_MODERN_TOKENS = {
    'standard': {
        'bg': '#f3f4f6', 'surface': '#ffffff', 'surface2': '#e5e7eb', 'border': '#cbd5e1',
        'text': '#0f172a', 'muted': '#475569', 'accent': '#0067c0', 'accent_dark': '#004e92',
        'accent_fg': '#ffffff', 'hover': '#e8f2fc', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'compact': {
        'bg': '#f8fafc', 'surface': '#ffffff', 'surface2': '#f1f5f9', 'border': '#cbd5e1',
        'text': '#0f172a', 'muted': '#475569', 'accent': '#1d4ed8', 'accent_dark': '#1e3a8a',
        'accent_fg': '#ffffff', 'hover': '#eff6ff', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '4px',
    },
    'calm': {
        'bg': '#f6f4ef', 'surface': '#fffdf9', 'surface2': '#ede9e0', 'border': '#c7c1b8',
        'text': '#1c1917', 'muted': '#57534e', 'accent': '#0f766e', 'accent_dark': '#115e59',
        'accent_fg': '#ffffff', 'hover': '#ccfbf1', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'modern': {
        'bg': '#e2e8f0', 'surface': '#ffffff', 'surface2': '#d5dfec', 'border': '#94a3b8',
        'text': '#0f172a', 'muted': '#475569', 'accent': '#4f46e5', 'accent_dark': '#312e81',
        'accent_fg': '#ffffff', 'hover': '#e0e7ff', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'blue': {
        'bg': '#dce8f6', 'surface': '#ffffff', 'surface2': '#ccddf2', 'border': '#8aa6c4',
        'text': '#0f172a', 'muted': '#334155', 'accent': '#1d5fb4', 'accent_dark': '#0f3b7a',
        'accent_fg': '#ffffff', 'hover': '#dbeafe', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'wine': {
        'bg': '#f0e2e6', 'surface': '#ffffff', 'surface2': '#e4cfd5', 'border': '#a98891',
        'text': '#1f1216', 'muted': '#52343d', 'accent': '#8b1e3f', 'accent_dark': '#5b0f2a',
        'accent_fg': '#ffffff', 'hover': '#fce7f3', 'danger': '#991b1b', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'green': {
        'bg': '#dfeee3', 'surface': '#ffffff', 'surface2': '#cee3d4', 'border': '#8fb59b',
        'text': '#0f1f14', 'muted': '#334d3b', 'accent': '#1f7a4a', 'accent_dark': '#0f4d2d',
        'accent_fg': '#ffffff', 'hover': '#dcfce7', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'purple': {
        'bg': '#ebe3f5', 'surface': '#ffffff', 'surface2': '#ddd0ee', 'border': '#a493bf',
        'text': '#1a1026', 'muted': '#463759', 'accent': '#7e22ce', 'accent_dark': '#4c1285',
        'accent_fg': '#ffffff', 'hover': '#f3e8ff', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'brown': {
        'bg': '#eaded1', 'surface': '#ffffff', 'surface2': '#decdbb', 'border': '#a88a70',
        'text': '#1f1610', 'muted': '#4f3d30', 'accent': '#6f4e37', 'accent_dark': '#432c1b',
        'accent_fg': '#ffffff', 'hover': '#f5ebe0', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'cream': {
        'bg': '#f4edd8', 'surface': '#ffffff', 'surface2': '#e9dec0', 'border': '#b8a874',
        'text': '#1f1a10', 'muted': '#4d4430', 'accent': '#8f5910', 'accent_dark': '#5e3807',
        'accent_fg': '#ffffff', 'hover': '#fef3c7', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'orange': {
        'bg': '#fae8db', 'surface': '#ffffff', 'surface2': '#f2d5be', 'border': '#c48a62',
        'text': '#23140b', 'muted': '#5c3720', 'accent': '#b54708', 'accent_dark': '#7a2e0e',
        'accent_fg': '#ffffff', 'hover': '#ffedd5', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
        'pill_ok_bg': '#dcfce7', 'pill_ok_fg': '#14532d', 'pill_warn_bg': '#fef3c7', 'pill_warn_fg': '#78350f',
        'pill_info_bg': '#dbeafe', 'pill_info_fg': '#1e3a8a',
        'radius': '6px',
    },
    'dark': {
        'bg': '#1b2433', 'surface': '#0f172a', 'surface2': '#243044', 'border': '#475569',
        'text': '#f1f5f9', 'muted': '#cbd5e1', 'accent': '#38bdf8', 'accent_dark': '#0ea5e9',
        'accent_fg': '#06202e', 'hover': '#293850', 'danger': '#fca5a5', 'danger_bg': '#3b151a',
        'pill_ok_bg': '#14532d', 'pill_ok_fg': '#dcfce7', 'pill_warn_bg': '#78350f', 'pill_warn_fg': '#fef3c7',
        'pill_info_bg': '#1e3a8a', 'pill_info_fg': '#dbeafe',
        'radius': '6px',
    },
}

_TURBO_MODERN_CSS = r'''<style>
:root {
  --bg: @BG@;
  --surface: @SURFACE@;
  --surface-2: @SURFACE2@;
  --border: @BORDER@;
  --text: @TEXT@;
  --text-muted: @MUTED@;
  --accent: @ACCENT@;
  --accent-dark: @ACCENT_DARK@;
  --accent-fg: @ACCENT_FG@;
  --hover: @HOVER@;
  --danger: @DANGER@;
  --danger-bg: @DANGER_BG@;
  --pill-ok-bg: @PILL_OK_BG@;
  --pill-ok-fg: @PILL_OK_FG@;
  --pill-warn-bg: @PILL_WARN_BG@;
  --pill-warn-fg: @PILL_WARN_FG@;
  --pill-info-bg: @PILL_INFO_BG@;
  --pill-info-fg: @PILL_INFO_FG@;
  --radius: @RADIUS@;
}
* { box-sizing: border-box; }
html, body {
  margin: 0; padding: 0; width: 100%; height: 100%; overflow: clip;
  font-family: "Yu Gothic UI", "Segoe UI", "Meiryo UI", sans-serif;
  font-size: 13px; line-height: 1.4;
  color: var(--text); background: var(--bg);
  font-variant-numeric: tabular-nums; -webkit-font-smoothing: antialiased;
  user-select: none;
}
body[data-theme="dark"] { color-scheme: dark; }
.tbm-app {
  display: flex; flex-direction: column; width: 100%; height: 100%;
  background: var(--bg); position: relative;
}
/* ヘッダー（タブ・ライブテーマ切替・検索・件数バッジ） */
.tbm-header {
  flex: 0 0 auto; padding: 10px 16px;
  background: var(--surface-2); border-bottom: 1px solid var(--border);
  display: flex; flex-direction: column; gap: 8px;
}
.tbm-header-top {
  display: flex; align-items: center; justify-content: space-between; gap: 12px;
}
.tbm-hdr-title { font-size: 13px; font-weight: 700; color: var(--text); white-space: nowrap; }
.tbm-tabs { display: flex; flex-wrap: wrap; gap: 4px; }
.tbm-tab {
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text);
  padding: 4px 12px; font: inherit; font-size: 12px; font-weight: 600;
  cursor: pointer; transition: background-color 0.12s ease, border-color 0.12s ease, color 0.12s ease;
}
.tbm-tab:hover:not(.active) { background: var(--hover); border-color: var(--accent); }
.tbm-tab.active { background: var(--accent); border-color: var(--accent-dark); color: var(--accent-fg); }
.tbm-theme-bar { display: flex; align-items: center; gap: 6px; margin-left: auto; flex: 0 0 auto; }
.tbm-theme-sel {
  height: 26px; padding: 0 6px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; font-size: 11px; outline: none;
}
.tbm-theme-sel:focus { border-color: var(--accent); }
.tbm-theme-btn {
  height: 26px; padding: 0 8px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; font-size: 11px; font-weight: 600;
  cursor: pointer; white-space: nowrap;
  transition: background-color 0.12s ease, border-color 0.12s ease;
}
.tbm-theme-btn:hover { background: var(--hover); border-color: var(--accent); }
.tbm-search-row { display: flex; align-items: center; gap: 12px; }
.tbm-search-wrap {
  flex: 1 1 auto; position: relative; display: flex; align-items: center;
}
.tbm-search-ico {
  position: absolute; left: 10px; width: 14px; height: 14px;
  color: var(--text-muted); pointer-events: none;
}
.tbm-search-inp {
  width: 100%; height: 32px; padding: 4px 30px 4px 32px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; outline: none;
  user-select: text; transition: border-color 0.12s ease, box-shadow 0.12s ease;
}
.tbm-search-inp:focus { border-color: var(--accent); box-shadow: inset 0 0 0 1px var(--accent); }
.tbm-search-clear {
  position: absolute; right: 6px; width: 20px; height: 20px;
  border: 0; border-radius: 50%; background: transparent; color: var(--text-muted);
  display: flex; align-items: center; justify-content: center;
  cursor: pointer; font-size: 13px; line-height: 1; padding: 0;
  transition: background-color 0.12s ease, color 0.12s ease;
}
.tbm-search-clear:hover { background: var(--hover); color: var(--text); }
.tbm-search-clear[hidden] { display: none; }
.tbm-badge {
  flex: 0 0 auto; font-size: 12px; font-weight: 600; color: var(--text-muted);
  white-space: nowrap;
}
/* メイン（Flexbox / CSS Grid 8・12・16px グリッド） */
.tbm-main {
  flex: 1 1 auto; min-height: 0; padding: 16px; overflow-y: auto;
}
.tbm-main.layout-stack { display: flex; flex-direction: column; gap: 12px; }
.tbm-main.layout-grid {
  display: grid; grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 12px 16px; align-content: start;
}
.tbm-main.layout-grid .tbm-span2 { grid-column: 1 / -1; }
.tbm-main.layout-split {
  display: grid; grid-template-columns: minmax(220px, 1.15fr) minmax(200px, 1fr);
  gap: 16px; overflow: hidden;
}
.tbm-pane-left {
  display: flex; flex-direction: column; min-height: 0; gap: 8px;
}
.tbm-pane-right {
  display: flex; flex-direction: column; min-height: 0; gap: 12px; overflow-y: auto;
  padding-right: 2px;
}
/* サイドバーレイアウト */
.tbm-main.layout-sidebar {
  display: grid; grid-template-columns: 168px minmax(0, 1fr);
  gap: 16px; overflow: hidden;
}
.tbm-nav {
  display: flex; flex-direction: column; gap: 4px;
  border-right: 1px solid var(--border); padding-right: 12px; overflow-y: auto;
}
.tbm-nav-item {
  width: 100%; text-align: left;
  border: 1px solid transparent; border-radius: var(--radius);
  background: transparent; color: var(--text);
  padding: 8px 10px; font: inherit; font-size: 12px; font-weight: 600;
  cursor: pointer; transition: background-color 0.12s ease, border-color 0.12s ease, color 0.12s ease;
}
.tbm-nav-item:hover:not(.active) { background: var(--hover); border-color: var(--border); }
.tbm-nav-item.active { background: var(--accent); border-color: var(--accent-dark); color: var(--accent-fg); }
.tbm-sec-wrap { min-width: 0; min-height: 0; overflow-y: auto; }
.tbm-section {
  display: none; flex-direction: column; gap: 12px;
  background: var(--surface); border: 1px solid var(--border);
  border-radius: var(--radius); padding: 14px 16px;
}
.tbm-section.active { display: flex; }
.tbm-section-title {
  font-size: 13px; font-weight: 700; color: var(--text);
  padding-bottom: 6px; border-bottom: 1px solid var(--border);
}
/* ウィザードレイアウト */
.tbm-main.layout-wizard {
  display: flex; flex-direction: column; gap: 14px; overflow: hidden;
}
.tbm-stepper {
  flex: 0 0 auto; display: flex; align-items: center; gap: 8px;
}
.tbm-step-chip {
  flex: 1 1 0; min-width: 0; display: flex; align-items: center; gap: 6px;
  padding: 6px 10px; border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text-muted);
  font-size: 12px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
}
.tbm-step-num {
  flex: 0 0 auto; width: 20px; height: 20px; border-radius: 999px;
  display: inline-flex; align-items: center; justify-content: center;
  background: var(--surface-2); color: var(--text); font-size: 11px; font-weight: 700;
}
.tbm-step-chip.active { border-color: var(--accent); color: var(--text); background: var(--surface); }
.tbm-step-chip.active .tbm-step-num { background: var(--accent); color: var(--accent-fg); }
.tbm-step-chip.done { border-color: var(--border); color: var(--text); background: var(--surface-2); }
.tbm-step-chip.done .tbm-step-num { background: var(--accent-dark); color: var(--accent-fg); }
.tbm-progress-track {
  flex: 0 0 auto; height: 4px; border-radius: 999px; background: var(--surface-2); overflow: hidden;
}
.tbm-progress-bar {
  height: 100%; background: var(--accent); transition: width 0.2s ease;
}
.tbm-steps-wrap { flex: 1 1 auto; min-height: 0; overflow-y: auto; }
.tbm-step-panel {
  display: none; flex-direction: column; gap: 12px;
  background: var(--surface); border: 1px solid var(--border);
  border-radius: var(--radius); padding: 14px 16px;
}
.tbm-step-panel.active { display: flex; }
.tbm-step-desc { font-size: 12px; color: var(--text-muted); margin-top: -4px; }
/* フォームフィールド */
.tbm-field { display: flex; flex-direction: column; gap: 4px; min-width: 0; }
.tbm-field.grow { flex: 1 1 auto; min-height: 0; }
.tbm-label {
  font-size: 12px; font-weight: 600; color: var(--text);
  display: flex; align-items: center; gap: 4px;
}
.tbm-req { color: var(--danger); font-weight: 700; }
.tbm-input, .tbm-select, .tbm-textarea {
  width: 100%; border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; outline: none;
  padding: 6px 8px; user-select: text;
  transition: border-color 0.12s ease, box-shadow 0.12s ease, background-color 0.12s ease;
}
.tbm-input, .tbm-select { height: 32px; padding: 4px 8px; }
.tbm-textarea { resize: vertical; min-height: 68px; line-height: 1.45; }
.tbm-input:focus, .tbm-select:focus, .tbm-textarea:focus {
  border-color: var(--accent); box-shadow: inset 0 0 0 1px var(--accent);
}
.tbm-field.has-error .tbm-input,
.tbm-field.has-error .tbm-select,
.tbm-field.has-error .tbm-textarea,
.tbm-field.has-error .tbm-lb-box {
  border-color: var(--danger); background: var(--danger-bg);
  box-shadow: inset 0 0 0 1px var(--danger);
}
.tbm-err {
  font-size: 11px; font-weight: 600; color: var(--danger);
  min-height: 0; display: none;
}
.tbm-field.has-error .tbm-err { display: block; }
.tbm-chk {
  display: inline-flex; align-items: center; gap: 8px; cursor: pointer;
  font-size: 13px; color: var(--text); padding: 4px 0;
}
.tbm-chk input { margin: 0; width: 15px; height: 15px; accent-color: var(--accent); }
/* リストボックス＆ソート見出し＆状態ピル＆0件ガイド */
.tbm-lb-box {
  flex: 1 1 auto; min-height: 140px; position: relative;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); display: flex; flex-direction: column; overflow: hidden;
  transition: border-color 0.12s ease, box-shadow 0.12s ease;
}
.tbm-lb-box:has(.tbm-lb:focus-visible) { border-color: var(--accent); box-shadow: inset 0 0 0 1px var(--accent); }
.tbm-lb-head {
  flex: 0 0 auto; display: flex; padding: 6px 10px;
  background: var(--surface-2); border-bottom: 1px solid var(--border);
  font-size: 11px; font-weight: 700; color: var(--text-muted); gap: 8px;
}
.tbm-lb-head .tbm-lb-cell.sortable {
  cursor: pointer; display: flex; align-items: center; gap: 4px;
  border-radius: 3px;
}
.tbm-lb-head .tbm-lb-cell.sortable:hover { color: var(--text); }
.tbm-sort-mark { font-size: 9px; opacity: 0.85; min-width: 8px; }
.tbm-lb {
  flex: 1 1 auto; min-height: 0; overflow-y: auto; padding: 4px; outline: none;
}
.tbm-lb-row {
  display: flex; align-items: center; gap: 8px;
  padding: 6px 8px; border-radius: calc(var(--radius) - 2px); margin-bottom: 2px;
  cursor: default; transition: background-color 0.1s ease;
}
.tbm-lb-row:nth-child(even):not(.sel) { background: rgba(127,127,127,0.05); }
.tbm-lb-row:hover:not(.sel) { background: var(--hover); }
.tbm-lb-row.sel { background: var(--accent); color: var(--accent-fg); font-weight: 600; }
.tbm-lb-cell { flex: 1 1 0; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.tbm-pill {
  display: inline-flex; align-items: center; justify-content: center;
  padding: 1px 8px; border-radius: 999px; font-size: 11px; font-weight: 700;
  line-height: 1.45; white-space: nowrap;
  background: var(--pill-info-bg); color: var(--pill-info-fg);
}
.tbm-pill.tone-ok { background: var(--pill-ok-bg); color: var(--pill-ok-fg); }
.tbm-pill.tone-warn { background: var(--pill-warn-bg); color: var(--pill-warn-fg); }
.tbm-pill.tone-info { background: var(--pill-info-bg); color: var(--pill-info-fg); }
.tbm-lb-row.sel .tbm-pill { background: var(--surface); color: var(--text); border-color: transparent; }
.tbm-empty {
  position: absolute; inset: 0; display: none;
  flex-direction: column; align-items: center; justify-content: center; gap: 6px;
  color: var(--text-muted); font-size: 12px; padding: 16px; text-align: center;
  pointer-events: none;
}
.tbm-empty.show { display: flex; }
/* 右ペインプレビューカード */
.tbm-preview {
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); padding: 12px;
  display: flex; flex-direction: column; gap: 8px;
}
.tbm-preview-title {
  font-size: 12px; font-weight: 700; color: var(--text-muted);
  border-bottom: 1px solid var(--border); padding-bottom: 6px;
}
.tbm-preview-body { font-size: 13px; color: var(--text); display: flex; flex-direction: column; gap: 6px; }
.tbm-preview-empty { font-size: 12px; color: var(--text-muted); padding: 8px 0; }
.tbm-preview-kv { display: grid; grid-template-columns: 64px minmax(0, 1fr); gap: 6px; font-size: 12px; }
.tbm-preview-k { color: var(--text-muted); font-weight: 600; }
.tbm-preview-v { color: var(--text); word-break: break-word; user-select: text; }
/* フッター＆統一フラットボタン（役割別色分けなし） */
.tbm-footer {
  flex: 0 0 auto; padding: 10px 16px;
  background: var(--surface-2); border-top: 1px solid var(--border);
  display: flex; align-items: center; justify-content: space-between; gap: 12px;
}
.tbm-hint { font-size: 11px; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.tbm-actions { display: flex; align-items: center; gap: 8px; margin-left: auto; }
.tbm-btn {
  height: 32px; min-width: 76px; padding: 0 14px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text);
  font: inherit; font-size: 12px; font-weight: 600;
  display: inline-flex; align-items: center; justify-content: center; gap: 6px;
  cursor: pointer; white-space: nowrap;
  box-shadow: 0 1px 2px rgba(15,23,42,0.06);
  transition: background-color 0.12s ease, border-color 0.12s ease, box-shadow 0.12s ease;
}
.tbm-btn:hover:not(:disabled) { border-color: var(--accent); background: var(--hover); }
.tbm-btn:active:not(:disabled) { box-shadow: inset 0 1px 2px rgba(15,23,42,0.16); }
.tbm-btn:disabled { opacity: 0.55; cursor: default; }
.tbm-btn.default-btn { border: 1.5px solid var(--accent); font-weight: 700; }
.tbm-btn[hidden] { display: none; }
.tbm-btn:focus-visible, .tbm-tab:focus-visible, .tbm-nav-item:focus-visible, .tbm-theme-btn:focus-visible { outline: 2px solid var(--accent); outline-offset: 1px; }
.tbm-btn:focus:not(:focus-visible), .tbm-tab:focus:not(:focus-visible), .tbm-nav-item:focus:not(:focus-visible), .tbm-theme-btn:focus:not(:focus-visible) { outline: none; }
.tb-ico { width: 13px; height: 13px; flex: 0 0 auto; display: inline-block; opacity: 0.85; }
/* 短いトースト通知（1.5秒でフェードアウト） */
.tbm-toast {
  position: fixed; left: 50%; bottom: 58px; transform: translate(-50%, 8px);
  background: var(--accent); color: var(--accent-fg);
  padding: 7px 16px; border-radius: 999px;
  font-size: 12px; font-weight: 700;
  box-shadow: 0 6px 18px rgba(0,0,0,0.22);
  opacity: 0; pointer-events: none; z-index: 1000;
  transition: opacity 0.18s ease, transform 0.18s ease;
}
.tbm-toast.show { opacity: 1; transform: translate(-50%, 0); }
::-webkit-scrollbar { width: 7px; height: 7px; }
::-webkit-scrollbar-track { background: transparent; }
::-webkit-scrollbar-thumb { background: var(--border); border-radius: 999px; }
::-webkit-scrollbar-thumb:hover { background: var(--text-muted); }
</style>'''

_TURBO_MODERN_JS = r'''<script>
(() => {
  'use strict';
  const SEP = '\x1f';
  const hash = new URLSearchParams(location.hash.replace(/^#/, ''));
  const nonce = hash.get('nonce') || window.__turboNonce || '';
  const hasWv2 = !!(window.chrome && window.chrome.webview && typeof window.chrome.webview.postMessage === 'function');

  // Esc の押しっぱなしは 1 回と数える（くり返しの分を送ると、閉じる途中のマクロに Esc が重なる）。
  // 押したまま閉じた窓を開き直すと、次に押した最初の Esc にも repeat が付いて来るので、この画面で押した時刻から見分ける
  let escAt = -1e9;
  window.addEventListener('keydown', e => {
    if (e.key !== 'Escape') return;
    const held = e.repeat && performance.now() - escAt < 1200;
    escAt = performance.now();
    if (held) { e.preventDefault(); e.stopImmediatePropagation(); }
  }, true);
  window.addEventListener('keyup', e => { if (e.key === 'Escape') escAt = -1e9; }, true);
  window.addEventListener('blur', () => { escAt = -1e9; });

  function post(msg) {
    if (hasWv2) window.chrome.webview.postMessage(msg);
  }

  function byName(name) {
    return document.querySelector('[data-ctl="' + CSS.escape(name) + '"]');
  }

  function cleanDecoSpaces(text) {
    const s = String(text ?? '');
    if (document.body.dataset.cleanText !== '1') return s;
    if (!s || s.includes('\n') || s.includes('\r')) return s;
    const st = s.trim();
    if (st.length > 12 || /[0-9/:：]/.test(st)) return s;
    return st.replace(/([^\x00-\x7f])[ \u3000]+(?=[^\x00-\x7f])/g, '$1');
  }

  function collectState() {
    const pairs = [];
    for (const el of document.querySelectorAll('[data-ctl]')) {
      const name = el.dataset.ctl;
      const kind = el.dataset.kind;
      if (kind === 'TextBox' || kind === 'ComboBox') {
        pairs.push([name, el.value]);
      } else if (kind === 'ListBox') {
        pairs.push([name + '.__idx', String(el.dataset.idx ?? '-1')]);
        pairs.push([name, el.dataset.val ?? '']);
      } else if (kind === 'CheckBox') {
        const inp = el.querySelector('input');
        pairs.push([name, inp && inp.checked ? '1' : '0']);
      } else if (kind === 'TabStrip') {
        pairs.push([name, String(el.dataset.page ?? '0')]);
      }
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
    const tm = setTimeout(() => { pendingChanges.delete(el); _postEventNow(evName); }, ms);
    pendingChanges.set(el, { tm, evName });
  }

  function sendEvent(evName, extra) {
    for (const [el, item] of Array.from(pendingChanges.entries())) {
      clearTimeout(item.tm);
      pendingChanges.delete(el);
      if (item.evName !== evName) _postEventNow(item.evName);
    }
    _postEventNow(evName, extra);
  }

  // トースト通知（既定 1.5 秒で自動消去）
  let toastTm = null;
  const toastEl = document.querySelector('.tbm-toast');
  window.__turboToast = function (msg, ms) {
    if (!toastEl || !msg) return;
    toastEl.textContent = String(msg);
    toastEl.classList.add('show');
    if (toastTm) clearTimeout(toastTm);
    toastTm = setTimeout(() => { toastEl.classList.remove('show'); toastTm = null; }, ms || 1500);
  };

  // 入力ミス赤枠＋直下エラーメッセージ
  function setFieldError(name, msg) {
    const el = byName(name);
    const field = el ? el.closest('.tbm-field') : null;
    const errEl = document.querySelector('[data-err-for="' + CSS.escape(name) + '"]');
    const s = String(msg || '').trim();
    if (field) field.classList.toggle('has-error', Boolean(s));
    if (errEl) errEl.textContent = s;
  }

  function clearAllErrors() {
    document.querySelectorAll('.tbm-field.has-error').forEach(f => f.classList.remove('has-error'));
    document.querySelectorAll('.tbm-err').forEach(e => { e.textContent = ''; });
  }

  function validateRequired(scopeEl) {
    let firstBad = null;
    const root = scopeEl || document;
    for (const el of root.querySelectorAll('[data-ctl][data-required="1"]')) {
      const val = (el.value ?? '').trim();
      if (!val) {
        const lbl = el.dataset.label || el.dataset.ctl;
        setFieldError(el.dataset.ctl, lbl + 'を入力してください');
        if (!firstBad) firstBad = el;
      } else {
        setFieldError(el.dataset.ctl, '');
      }
    }
    if (firstBad) {
      firstBad.focus();
      return false;
    }
    return true;
  }

  function colFlex(wSpec) {
    const s = String(wSpec || '').trim().toLowerCase();
    if (!s) return '1 1 0';
    if (/^\d+(?:\.\d+)?$/.test(s)) return '0 0 ' + s + 'px';
    if (s.endsWith('px')) return '0 0 ' + s;
    const fm = s.match(/^(\d+(?:\.\d+)?)fr$/);
    if (fm) return fm[1] + ' 1 0';
    return '1 1 0';
  }

  function pillTone(txt) {
    const s = String(txt || '').trim();
    if (/完了|済|有効|稼働|正常|承認|OK/i.test(s)) return 'tone-ok';
    if (/待ち|確認|保留|注意|警告|遅延|未|停止/i.test(s)) return 'tone-warn';
    return 'tone-info';
  }

  // 右ペインプレビュー更新
  function updatePreviewFromList(lbEl) {
    const pv = document.querySelector('[data-kind="Preview"]');
    if (!pv) return;
    const body = pv.querySelector('.tbm-preview-body');
    if (!body) return;
    const origIdx = parseInt(lbEl.dataset.idx ?? '-1', 10);
    const items = lbEl._viewItems || lbEl._allItems || [];
    const vi = items.findIndex(it => it.origIdx === origIdx);
    if (vi < 0) {
      body.innerHTML = '<div class="tbm-preview-empty">' + (pv.dataset.empty || '項目を選択してください') + '</div>';
      return;
    }
    const cols = String(items[vi].raw).split('\t');
    const hdrs = (lbEl.dataset.columns || '').split('\t').filter(Boolean);
    body.innerHTML = '';
    cols.forEach((v, ci) => {
      const row = document.createElement('div');
      row.className = 'tbm-preview-kv';
      const kEl = document.createElement('div');
      kEl.className = 'tbm-preview-k';
      kEl.textContent = hdrs[ci] || ('項目' + (ci + 1));
      const vEl = document.createElement('div');
      vEl.className = 'tbm-preview-v';
      vEl.textContent = v;
      row.appendChild(kEl);
      row.appendChild(vEl);
      body.appendChild(row);
    });
  }

  function updateBadge(shown, total) {
    const b = document.querySelector('[data-role="badge"]');
    if (!b) return;
    b.textContent = shown === total ? (total + ' 件') : (shown + ' / ' + total + ' 件');
  }

  function renderListBox(el, items) {
    const all = Array.isArray(items) ? items.map((raw, origIdx) => ({ raw: String(raw), origIdx })) : [];
    el._allItems = all;
    applyListFilter(el);
  }

  function applyListFilter(el) {
    const all = el._allItems || [];
    const searchEl = document.querySelector('.tbm-search-inp');
    const q = searchEl ? searchEl.value.trim().toLowerCase() : '';
    let view = q ? all.filter(it => it.raw.toLowerCase().includes(q)) : all.slice();
    const sCol = el._sortCol;
    const sDir = el._sortDir || 0;
    if (typeof sCol === 'number' && sCol >= 0 && sDir !== 0) {
      view.sort((a, b) => {
        const ca = String(a.raw).split('\t')[sCol] || '';
        const cb = String(b.raw).split('\t')[sCol] || '';
        const cmp = ca.localeCompare(cb, 'ja', { numeric: true });
        return sDir > 0 ? cmp : -cmp;
      });
    }
    el._viewItems = view;
    el.innerHTML = '';
    const prevOrig = parseInt(el.dataset.idx ?? '-1', 10);
    let selView = view.findIndex(it => it.origIdx === prevOrig);
    if (selView < 0 && view.length > 0 && prevOrig >= 0) selView = 0;
    const colWidths = (el.dataset.colwidths || '').split('\t');
    const badgeColRaw = el.dataset.badgeCol;
    const badgeCol = (badgeColRaw !== undefined && badgeColRaw !== '') ? parseInt(badgeColRaw, 10) : -1;

    view.forEach((it, vi) => {
      const row = document.createElement('div');
      row.className = 'tbm-lb-row' + (vi === selView ? ' sel' : '');
      row.dataset.i = String(vi);
      const cols = it.raw.split('\t');
      cols.forEach((c, ci) => {
        const sp = document.createElement('span');
        sp.className = 'tbm-lb-cell';
        if (colWidths[ci]) sp.style.flex = colFlex(colWidths[ci]);
        if (ci === badgeCol && String(c).trim() !== '') {
          const pill = document.createElement('span');
          pill.className = 'tbm-pill ' + pillTone(c);
          pill.textContent = c;
          sp.appendChild(pill);
        } else {
          sp.textContent = c;
        }
        row.appendChild(sp);
      });
      row.addEventListener('click', () => selectListView(el, vi, true));
      row.addEventListener('dblclick', () => {
        selectListView(el, vi, false);
        if (el.dataset.dbl) sendEvent(el.dataset.dbl);
      });
      el.appendChild(row);
    });

    const box = el.closest('.tbm-lb-box');
    if (box) {
      box.querySelectorAll('.tbm-lb-head .tbm-lb-cell').forEach((hc, ci) => {
        const mk = hc.querySelector('.tbm-sort-mark');
        if (mk) mk.textContent = (ci === sCol && sDir !== 0) ? (sDir > 0 ? '▲' : '▼') : '';
      });
    }
    const emptyEl = box ? box.querySelector('.tbm-empty') : null;
    if (emptyEl) emptyEl.classList.toggle('show', view.length === 0);
    updateBadge(view.length, all.length);
    setListSelectionState(el, selView);
    updatePreviewFromList(el);
  }

  function setListSelectionState(el, viewIdx) {
    const view = el._viewItems || [];
    if (viewIdx >= 0 && viewIdx < view.length) {
      el.dataset.idx = String(view[viewIdx].origIdx);
      el.dataset.val = view[viewIdx].raw.split('\t')[0];
    } else {
      el.dataset.idx = '-1';
      el.dataset.val = '';
    }
    el.querySelectorAll('.tbm-lb-row').forEach((r, i) => {
      const on = i === viewIdx;
      r.classList.toggle('sel', on);
      if (on && el.clientHeight > 0) {
        const top = r.offsetTop, bot = top + r.offsetHeight;
        if (top < el.scrollTop) el.scrollTop = top;
        else if (bot > el.scrollTop + el.clientHeight) el.scrollTop = bot - el.clientHeight;
      }
    });
  }

  function selectListView(el, viewIdx, fire) {
    setListSelectionState(el, viewIdx);
    updatePreviewFromList(el);
    el.focus();
    if (fire && el.dataset.click) sendEvent(el.dataset.click);
  }

  window.__turboApply = function (patch) {
    if (!patch || typeof patch !== 'object') return;
    if (patch.__clear_errors) clearAllErrors();
    for (const [k, v] of Object.entries(patch)) {
      if (k.endsWith('.__list')) {
        const el = byName(k.slice(0, -7));
        if (el && el.dataset.kind === 'ListBox') renderListBox(el, v);
      }
    }
    for (const [k, v] of Object.entries(patch)) {
      if (k.startsWith('__') || k.endsWith('.__list')) continue;
      if (k.endsWith('.__error')) {
        setFieldError(k.slice(0, -8), v);
        continue;
      }
      if (k.endsWith('.__idx')) {
        const el = byName(k.slice(0, -6));
        if (el && el.dataset.kind === 'ListBox') {
          const wantOrig = parseInt(v, 10);
          const vi = (el._viewItems || []).findIndex(it => it.origIdx === wantOrig);
          setListSelectionState(el, vi);
          updatePreviewFromList(el);
        }
        continue;
      }
      const el = byName(k);
      if (!el) continue;
      const kind = el.dataset.kind;
      if (kind === 'TextBox' || kind === 'ComboBox') {
        el.value = String(v ?? '');
        if (el.classList.contains('tbm-search-inp')) syncSearchClear(el);
      } else if (kind === 'CheckBox') {
        const inp = el.querySelector('input');
        if (inp) inp.checked = (String(v) === '1' || String(v).toLowerCase() === 'true');
      } else if (kind === 'TabStrip') {
        const p = Math.max(0, parseInt(v, 10) || 0);
        el.dataset.page = String(p);
        el.querySelectorAll('.tbm-tab').forEach((b, i) => b.classList.toggle('active', i === p));
      } else if (kind === 'Label') {
        el.textContent = cleanDecoSpaces(v ?? '');
      } else if (kind === 'Preview') {
        const body = el.querySelector('.tbm-preview-body');
        if (body) {
          if (Array.isArray(v)) {
            body.innerHTML = '';
            v.forEach(pair => {
              const row = document.createElement('div');
              row.className = 'tbm-preview-kv';
              const parts = Array.isArray(pair) ? pair : String(pair).split('\t');
              row.innerHTML = '<div class="tbm-preview-k"></div><div class="tbm-preview-v"></div>';
              row.children[0].textContent = String(parts[0] ?? '');
              row.children[1].textContent = String(parts[1] ?? '');
              body.appendChild(row);
            });
          } else {
            body.textContent = String(v ?? '');
          }
        }
      }
    }
    if (patch.__errors && typeof patch.__errors === 'object') {
      for (const [fn, msg] of Object.entries(patch.__errors)) setFieldError(fn, msg);
    }
    if (patch.__toast) window.__turboToast(patch.__toast);
    if (patch.__caption) document.title = String(patch.__caption);
    if (patch.__focus) {
      const f = byName(String(patch.__focus));
      if (f) f.focus();
    }
  };

  function syncSearchClear(inp) {
    const wrap = inp.closest('.tbm-search-wrap');
    const btn = wrap ? wrap.querySelector('.tbm-search-clear') : null;
    if (btn) btn.hidden = !inp.value;
  }

  // ライブテーマ切替（CSS 変数＋Win32 タイトルバー/枠線色をリアルタイム連動）
  const themeMapEl = document.getElementById('tbm-themes');
  const THEME_TOKENS = themeMapEl ? JSON.parse(themeMapEl.textContent || '{}') : {};
  const THEME_VAR_MAP = [
    ['bg', '--bg'], ['surface', '--surface'], ['surface2', '--surface-2'], ['border', '--border'],
    ['text', '--text'], ['muted', '--text-muted'], ['accent', '--accent'], ['accent_dark', '--accent-dark'],
    ['accent_fg', '--accent-fg'], ['hover', '--hover'], ['danger', '--danger'], ['danger_bg', '--danger-bg'],
    ['pill_ok_bg', '--pill-ok-bg'], ['pill_ok_fg', '--pill-ok-fg'],
    ['pill_warn_bg', '--pill-warn-bg'], ['pill_warn_fg', '--pill-warn-fg'],
    ['pill_info_bg', '--pill-info-bg'], ['pill_info_fg', '--pill-info-fg'],
    ['radius', '--radius'],
  ];
  let lastLightTheme = (document.body.dataset.theme && document.body.dataset.theme !== 'dark') ? document.body.dataset.theme : 'blue';
  function applyLiveTheme(tKey) {
    const k = String(tKey || '').trim().toLowerCase();
    const tok = THEME_TOKENS[k];
    if (!tok) return false;
    const rootStyle = document.documentElement.style;
    for (const [tk, cssVar] of THEME_VAR_MAP) {
      if (tok[tk] !== undefined) rootStyle.setProperty(cssVar, tok[tk]);
    }
    if (k !== 'dark') lastLightTheme = k;
    const ds = document.body.dataset;
    ds.theme = k;
    ds.titleBg = tok.surface2 || '';
    ds.titleFg = tok.text || '';
    ds.borderColor = tok.border || '';
    const sel = document.querySelector('.tbm-theme-sel');
    if (sel && sel.value !== k) sel.value = k;
    const btn = document.querySelector('.tbm-theme-btn');
    if (btn) btn.textContent = (k === 'dark') ? '明色' : 'ダーク';
    post('TURBO:' + nonce + ':THEME\t' + k + '\t' + ds.titleBg + '\t' + ds.titleFg + '\t' + ds.borderColor);
    return true;
  }
  window.__turboSetTheme = applyLiveTheme;
  const themeSel = document.querySelector('.tbm-theme-sel');
  if (themeSel) themeSel.addEventListener('change', () => applyLiveTheme(themeSel.value));
  const themeBtn = document.querySelector('.tbm-theme-btn');
  if (themeBtn) themeBtn.addEventListener('click', () => applyLiveTheme(document.body.dataset.theme === 'dark' ? lastLightTheme : 'dark'));

  // サイドバー切替
  document.querySelectorAll('.tbm-nav-item').forEach(btn => {
    btn.addEventListener('click', () => {
      const idx = btn.dataset.sec;
      document.querySelectorAll('.tbm-nav-item').forEach(b => b.classList.toggle('active', b === btn));
      document.querySelectorAll('.tbm-section').forEach(p => p.classList.toggle('active', p.dataset.sec === idx));
    });
  });

  // ウィザード進捗＆ステップ遷移
  const stepPanels = Array.from(document.querySelectorAll('.tbm-step-panel'));
  const stepChips = Array.from(document.querySelectorAll('.tbm-step-chip'));
  const progBar = document.querySelector('.tbm-progress-bar');
  const prevBtn = document.querySelector('[data-action="prev"]');
  const nextBtn = document.querySelector('[data-action="next"]');
  const finishBtn = document.querySelector('[data-action="finish"]');
  let curStep = 0;
  function renderWizardStep(idx) {
    if (!stepPanels.length) return;
    curStep = Math.max(0, Math.min(stepPanels.length - 1, idx));
    stepPanels.forEach((p, i) => p.classList.toggle('active', i === curStep));
    stepChips.forEach((c, i) => {
      c.classList.toggle('active', i === curStep);
      c.classList.toggle('done', i < curStep);
    });
    if (progBar) progBar.style.width = Math.round(((curStep + 1) / stepPanels.length) * 100) + '%';
    if (prevBtn) prevBtn.disabled = (curStep === 0);
    if (nextBtn) nextBtn.hidden = (curStep >= stepPanels.length - 1);
    if (finishBtn) finishBtn.hidden = (curStep < stepPanels.length - 1);
  }
  if (stepPanels.length) renderWizardStep(0);

  // 列見出しクリックソート
  document.querySelectorAll('.tbm-lb-box').forEach(box => {
    const lb = box.querySelector('[data-kind="ListBox"]');
    if (!lb) return;
    box.querySelectorAll('.tbm-lb-head .tbm-lb-cell.sortable').forEach(hc => {
      hc.addEventListener('click', () => {
        const ci = parseInt(hc.dataset.col || '0', 10);
        if (lb._sortCol === ci) {
          lb._sortDir = lb._sortDir === 1 ? -1 : (lb._sortDir === -1 ? 0 : 1);
        } else {
          lb._sortCol = ci;
          lb._sortDir = 1;
        }
        applyListFilter(lb);
      });
    });
  });

  // イベント配線
  const mainLb = document.querySelector('[data-kind="ListBox"]');
  const searchInp = document.querySelector('.tbm-search-inp');
  if (searchInp) {
    const clearBtn = searchInp.closest('.tbm-search-wrap')?.querySelector('.tbm-search-clear');
    const onSearch = () => {
      syncSearchClear(searchInp);
      if (mainLb) applyListFilter(mainLb);
      if (searchInp.dataset.change) scheduleChange(searchInp, searchInp.dataset.change, 80);
    };
    searchInp.addEventListener('input', e => { if (!e.isComposing) onSearch(); });
    searchInp.addEventListener('compositionend', onSearch);
    if (clearBtn) {
      clearBtn.addEventListener('click', () => {
        searchInp.value = '';
        onSearch();
        searchInp.focus();
      });
    }
  }

  for (const el of document.querySelectorAll('[data-ctl]')) {
    const kind = el.dataset.kind;
    if (kind === 'CommandButton') {
      el.addEventListener('click', () => {
        const act = el.dataset.action || '';
        if (act === 'prev' && stepPanels.length) { renderWizardStep(curStep - 1); return; }
        if (act === 'next' && stepPanels.length) {
          if (!validateRequired(stepPanels[curStep])) return;
          renderWizardStep(curStep + 1);
          return;
        }
        if (el.dataset.validate === '1' && !validateRequired()) return;
        if (el.dataset.click) sendEvent(el.dataset.click);
      });
    } else if (kind === 'TextBox' && !el.classList.contains('tbm-search-inp')) {
      el.addEventListener('input', e => {
        setFieldError(el.dataset.ctl, '');
        if (!e.isComposing && el.dataset.change) scheduleChange(el, el.dataset.change, 80);
      });
    } else if (kind === 'ComboBox') {
      el.addEventListener('change', () => {
        setFieldError(el.dataset.ctl, '');
        if (el.dataset.change) sendEvent(el.dataset.change);
      });
    } else if (kind === 'CheckBox') {
      const inp = el.querySelector('input');
      if (inp && el.dataset.change) inp.addEventListener('change', () => sendEvent(el.dataset.change));
    } else if (kind === 'TabStrip') {
      el.querySelectorAll('.tbm-tab').forEach((b, i) => {
        b.addEventListener('click', () => {
          el.dataset.page = String(i);
          el.querySelectorAll('.tbm-tab').forEach((t, ti) => t.classList.toggle('active', ti === i));
          if (el.dataset.change) sendEvent(el.dataset.change);
        });
      });
    } else if (kind === 'ListBox') {
      el.addEventListener('keydown', e => {
        const n = (el._viewItems || []).length;
        if (!n) return;
        if (e.keyCode === 38 || e.keyCode === 40 || e.keyCode === 35 || e.keyCode === 36) {
          e.preventDefault();
          const curOrig = parseInt(el.dataset.idx ?? '-1', 10);
          let vi = (el._viewItems || []).findIndex(it => it.origIdx === curOrig);
          if (e.keyCode === 40) vi = Math.min(n - 1, vi + 1);
          else if (e.keyCode === 38) vi = Math.max(0, vi - 1);
          else if (e.keyCode === 36) vi = 0;
          else if (e.keyCode === 35) vi = n - 1;
          selectListView(el, vi, true);
        }
      });
    }
  }

  // Esc ＝ Cancel のボタンを押したのと同じ（UserForm と同じで、押せないボタンなら何も起きない）。Cancel のボタンが無い画面は閉じる
  function pressCancel() {
    const cancelBtn = document.querySelector('[data-cancel="1"]');
    if (!cancelBtn || !cancelBtn.dataset.click) { post('TURBO:' + nonce + ':CLOSE'); return; }
    if (!cancelBtn.disabled && cancelBtn.offsetParent !== null) sendEvent(cancelBtn.dataset.click, { __esc: 1 });
  }
  window.__turboEsc = pressCancel;

  document.addEventListener('keydown', e => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') {
      pressCancel();
    } else if (e.key === 'Enter' && (!e.target || (e.target.tagName !== 'TEXTAREA' && e.target.tagName !== 'BUTTON'))) {
      const defBtn = document.querySelector('[data-default="1"]');
      if (defBtn && defBtn.dataset.click && !defBtn.disabled && defBtn.offsetParent !== null) {
        e.preventDefault();
        if (defBtn.dataset.validate === '1' && !validateRequired()) return;
        sendEvent(defBtn.dataset.click);
      }
    }
  });

  window.__turboState = () => Object.fromEntries(collectState());
  window.__turboSend = sendEvent;
  window.__turboAudit = () => {
    const vw = window.innerWidth, vh = window.innerHeight;
    const parseRgb = (s) => {
      const m = String(s || '').match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([0-9.]+))?\)/);
      return m ? [Number(m[1]), Number(m[2]), Number(m[3]), m[4] === undefined ? 1 : Number(m[4])] : null;
    };
    const lum = (rgb) => {
      const ch = (v) => { const x = v / 255; return x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4); };
      return 0.2126 * ch(rgb[0]) + 0.7152 * ch(rgb[1]) + 0.0722 * ch(rgb[2]);
    };
    const effBg = (el) => {
      let cur = el;
      while (cur) {
        const c = parseRgb(getComputedStyle(cur).backgroundColor);
        if (c && c[3] > 0.1) return c;
        cur = cur.parentElement;
      }
      return [240, 240, 240, 1];
    };
    const contrast = (c1, c2) => (Math.max(lum(c1), lum(c2)) + 0.05) / (Math.min(lum(c1), lum(c2)) + 0.05);
    const clipped = [], text_clipped = [], low_contrast = [];
    for (const el of document.querySelectorAll('.tbm-btn, .tbm-tab, .tbm-label, .tbm-badge, .tbm-lb-row.sel, .tbm-pill, .tbm-nav-item, .tbm-step-chip')) {
      const r = el.getBoundingClientRect();
      if (r.width <= 0 || r.height <= 0) continue;
      if (r.left < -2 || r.top < -2 || r.right > vw + 3 || r.bottom > vh + 3) {
        clipped.push({ name: el.dataset.ctl || el.textContent.trim().slice(0, 12), rect: [Math.round(r.left), Math.round(r.top), Math.round(r.right), Math.round(r.bottom)] });
      }
      if ((el.classList.contains('tbm-btn') || el.classList.contains('tbm-tab')) && el.scrollWidth > el.clientWidth + 2) {
        text_clipped.push({ name: el.dataset.ctl || el.textContent.trim(), text: el.textContent.trim().slice(0, 20), sw: el.scrollWidth, cw: el.clientWidth, sh: el.scrollHeight, ch: el.clientHeight });
      }
      const fg = parseRgb(getComputedStyle(el).color), bg = effBg(el);
      if (fg && bg) {
        const cr = contrast(fg, bg);
        if (cr < 4.5) low_contrast.push({ name: el.dataset.ctl || el.textContent.trim().slice(0, 16), ratio: Math.round(cr * 100) / 100 });
      }
    }
    const ae = document.activeElement;
    return {
      innerW: vw, innerH: vh, dpr: window.devicePixelRatio,
      scrollTop: document.documentElement.scrollTop + document.body.scrollTop,
      clipped, overlaps: [], text_clipped, low_contrast,
      has_cancel: Boolean(document.querySelector('[data-cancel="1"]')),
      dup_accel: [], btn_height_mismatch: [],
      focused: ae ? { tag: ae.tagName, ctl: ae.dataset ? (ae.dataset.ctl || '') : '', kind: ae.dataset ? (ae.dataset.kind || '') : '' } : null,
    };
  };
  window.__turboReady = true;
  if (nonce && hasWv2) {
    const ds = document.body.dataset;
    post('TURBO:' + nonce + ':READY\t' + window.innerWidth + '\t' + window.innerHeight + '\t' + window.devicePixelRatio
      + '\t' + (ds.theme || 'standard') + '\t' + (ds.titleBg || '') + '\t' + (ds.titleFg || '') + '\t' + (ds.resizable || '0')
      + '\t' + (ds.borderColor || ''));
  }
})();
</script>'''


def _col_flex_style(w_spec):
    s = str(w_spec or '').strip().lower()
    if not s:
        return ''
    if re.fullmatch(r'\d+(?:\.\d+)?', s):
        return f'flex:0 0 {s}px'
    if s.endswith('px'):
        return f'flex:0 0 {s}'
    m = re.fullmatch(r'(\d+(?:\.\d+)?)fr', s)
    if m:
        return f'flex:{m.group(1)} 1 0'
    return ''


def _detect_badge_col(columns, explicit):
    if explicit is False:
        return -1
    if isinstance(explicit, int) and explicit >= 0:
        return explicit
    for idx, col in enumerate(columns or []):
        c = str(col or '')
        if any(k in c.lower() for k in ('状態', 'ステータス', 'status', '進捗', '区分')):
            return idx
    return -1


def _estimate_modern_items_height(items, layout='stack'):
    def _item_h(it):
        tp = str(it.get('type') or 'text').lower()
        if tp == 'textarea':
            rows = max(2, int(it.get('rows') or 3))
            return 24 + max(68, rows * 21 + 14)
        if tp == 'checkbox':
            return 30
        if tp == 'listbox':
            return 200
        if tp == 'preview':
            return 126
        return 54

    if layout == 'grid':
        total = 0
        row_h = 0
        col_used = 0
        for it in items:
            tp = str(it.get('type') or 'text').lower()
            span2 = (it.get('span') == 2 or tp in ('textarea', 'listbox', 'preview'))
            ih = _item_h(it)
            if span2:
                if col_used:
                    total += row_h + 12
                    row_h = 0
                    col_used = 0
                total += ih + 12
            else:
                row_h = max(row_h, ih)
                col_used += 1
                if col_used == 2:
                    total += row_h + 12
                    row_h = 0
                    col_used = 0
        if col_used:
            total += row_h + 12
        return max(0, total - 12)
    return sum(_item_h(it) for it in items) + max(0, len(items) - 1) * 12


def _estimate_modern_height(spec):
    raw_h = spec.get('height')
    if raw_h not in (None, '', 'auto', 0, '0'):
        return max(240, int(raw_h))
    hdr = spec.get('header') or {}
    main_cfg = spec.get('main') or {}
    layout = str(main_cfg.get('layout') or 'stack').lower()
    has_tabs = bool(hdr.get('tabs'))
    has_search = bool(hdr.get('search') or hdr.get('badge'))
    has_switcher = bool(spec.get('theme_switcher'))
    hdr_h = 0
    if has_tabs or has_switcher or has_search:
        hdr_h = 20
        if has_tabs or has_switcher:
            hdr_h += 28
        if has_search:
            hdr_h += 32
        if (has_tabs or has_switcher) and has_search:
            hdr_h += 8
        hdr_h += 1
    ftr_h = 54
    pad_v = 34
    if layout == 'split':
        items = main_cfg.get('items') or []
        right_items = [it for it in items if str(it.get('type') or '').lower() != 'listbox']
        left_h = 220
        right_h = _estimate_modern_items_height(right_items, 'stack')
        main_h = max(left_h, right_h) + 12
    elif layout == 'sidebar':
        secs = main_cfg.get('sections') or []
        max_sec = max((_estimate_modern_items_height(s.get('items') or [], 'stack') + 38 for s in secs), default=180)
        nav_h = len(secs) * 38
        main_h = max(max_sec + 30, nav_h)
    elif layout == 'wizard':
        steps = main_cfg.get('steps') or []
        max_st = max((_estimate_modern_items_height(s.get('items') or [], 'stack') + 26 for s in steps), default=180)
        main_h = 34 + 4 + 28 + max_st + 32
    else:
        main_h = _estimate_modern_items_height(main_cfg.get('items') or [], layout)
    return max(300, min(760, hdr_h + main_h + pad_v + ftr_h))


def _collect_modern_items(main_cfg):
    out = list(main_cfg.get('items') or [])
    for sec in (main_cfg.get('sections') or []):
        out.extend(sec.get('items') or [])
    for st in (main_cfg.get('steps') or []):
        out.extend(st.get('items') or [])
    return out


def sample_turbo_modern_spec(template='split'):
    """turbo-build --sample で書き出す業務向けモダン HTML フォーム設計図プリセット"""
    tpl = str(template or 'split').strip().lower()
    if tpl == 'grid':
        return {
            'name': '顧客登録フォーム',
            'title': '顧客・案件 登録',
            'width': 640,
            'height': 'auto',
            'resizable': True,
            'theme': 'blue',
            'theme_switcher': True,
            'header': {'title': '新規登録'},
            'main': {
                'layout': 'grid',
                'items': [
                    {'type': 'text', 'name': 'txtCode', 'label': '顧客コード', 'required': True, 'placeholder': '例: C-001'},
                    {'type': 'select', 'name': 'cmbRank', 'label': '区分', 'options': ['標準', '重要', '休止']},
                    {'type': 'text', 'name': 'txtName', 'label': '会社名・氏名', 'required': True, 'span': 2, 'placeholder': '例: 株式会社サンプル'},
                    {'type': 'text', 'name': 'txtOwner', 'label': '担当者', 'placeholder': '例: 山田'},
                    {'type': 'text', 'name': 'txtPhone', 'label': '電話番号', 'placeholder': '03-0000-0000'},
                    {'type': 'textarea', 'name': 'txtNote', 'label': '備考', 'rows': 3, 'placeholder': '引き継ぎ事項を入力...'},
                    {'type': 'checkbox', 'name': 'chkActive', 'label': '有効な取引先として登録', 'value': True},
                ],
            },
            'footer': {
                'hint': 'Enter で保存 ／ Esc で閉じる',
                'buttons': [
                    {'name': 'btnSave', 'caption': '保存', 'default': True, 'validate': True},
                    {'name': 'btnClose', 'caption': '閉じる', 'cancel': True},
                ],
            },
        }
    if tpl == 'stack':
        return {
            'name': 'クイックメモ',
            'title': 'クイックメモ入力',
            'width': 480,
            'height': 'auto',
            'resizable': True,
            'theme': 'calm',
            'theme_switcher': True,
            'header': {'title': 'メモ登録'},
            'main': {
                'layout': 'stack',
                'items': [
                    {'type': 'text', 'name': 'txtTitle', 'label': '見出し', 'required': True, 'placeholder': '例: 会議メモ'},
                    {'type': 'select', 'name': 'cmbCat', 'label': '分類', 'options': ['業務', '連絡', '備忘']},
                    {'type': 'textarea', 'name': 'txtBody', 'label': '内容', 'rows': 4, 'placeholder': '内容を入力...'},
                    {'type': 'checkbox', 'name': 'chkPin', 'label': '先頭に固定表示'},
                ],
            },
            'footer': {
                'hint': 'Enter で保存 ／ Esc で閉じる',
                'buttons': [
                    {'name': 'btnSave', 'caption': '保存', 'default': True, 'validate': True},
                    {'name': 'btnClose', 'caption': '閉じる', 'cancel': True},
                ],
            },
        }
    if tpl == 'sidebar':
        return {
            'name': '環境設定フォーム',
            'title': '環境設定',
            'width': 640,
            'height': 'auto',
            'resizable': True,
            'theme': 'blue',
            'theme_switcher': True,
            'header': {'title': '環境設定'},
            'main': {
                'layout': 'sidebar',
                'sections': [
                    {
                        'id': 'general', 'label': '一般', 'title': '一般設定',
                        'items': [
                            {'type': 'text', 'name': 'txtUser', 'label': '表示名', 'value': '担当者'},
                            {'type': 'select', 'name': 'cmbLang', 'label': '言語', 'options': ['日本語', 'English']},
                            {'type': 'checkbox', 'name': 'chkAutoSave', 'label': '作業内容を自動保存する', 'value': True},
                        ],
                    },
                    {
                        'id': 'display', 'label': '表示・出力', 'title': '表示・出力設定',
                        'items': [
                            {'type': 'select', 'name': 'cmbDateFmt', 'label': '日付形式', 'options': ['yyyy/mm/dd', 'yyyy-mm-dd', 'ggge年m月d日']},
                            {'type': 'text', 'name': 'txtOutDir', 'label': '出力先フォルダ', 'placeholder': '例: D:\\出力'},
                            {'type': 'checkbox', 'name': 'chkOpenAfter', 'label': '出力後にフォルダを開く'},
                        ],
                    },
                    {
                        'id': 'notify', 'label': '通知・連携', 'title': '通知・外部連携',
                        'items': [
                            {'type': 'text', 'name': 'txtWebhook', 'label': '通知先アドレス', 'placeholder': 'https://...'},
                            {'type': 'checkbox', 'name': 'chkToast', 'label': '完了時にトースト通知を表示', 'value': True},
                        ],
                    },
                ],
            },
            'footer': {
                'hint': '左のカテゴリから設定を切り替えます',
                'buttons': [
                    {'name': 'btnSave', 'caption': '保存', 'default': True, 'validate': False},
                    {'name': 'btnClose', 'caption': '閉じる', 'cancel': True},
                ],
            },
        }
    if tpl == 'wizard':
        return {
            'name': 'データ取込ウィザード',
            'title': 'データ一括取込',
            'width': 640,
            'height': 'auto',
            'resizable': True,
            'theme': 'blue',
            'theme_switcher': True,
            'header': {'title': 'データ一括取込ウィザード'},
            'main': {
                'layout': 'wizard',
                'steps': [
                    {
                        'id': 'source', 'label': '取込元指定', 'desc': '取り込むファイルと対象シートを指定します。',
                        'items': [
                            {'type': 'text', 'name': 'txtSrcPath', 'label': 'ファイルパス', 'required': True, 'placeholder': '例: D:\\データ\\売上.xlsx'},
                            {'type': 'text', 'name': 'txtSheet', 'label': 'シート名', 'value': 'Sheet1'},
                            {'type': 'checkbox', 'name': 'chkHasHeader', 'label': '1行目を見出しとして扱う', 'value': True},
                        ],
                    },
                    {
                        'id': 'mapping', 'label': '列マッピング', 'desc': '主要項目の列対応を確認します。',
                        'items': [
                            {'type': 'select', 'name': 'cmbColDate', 'label': '日付列', 'options': ['A列', 'B列', 'C列']},
                            {'type': 'select', 'name': 'cmbColAmount', 'label': '金額列', 'options': ['C列', 'D列', 'E列']},
                            {'type': 'select', 'name': 'cmbMode', 'label': '取込方式', 'options': ['末尾に追記', '既存を上書き']},
                        ],
                    },
                    {
                        'id': 'confirm', 'label': '実行確認', 'desc': '内容を確認して「完了」を押してください。',
                        'items': [
                            {'type': 'textarea', 'name': 'txtMemo', 'label': '実行メモ（任意）', 'rows': 3, 'placeholder': '例: 12月分の定例取込'},
                            {'type': 'checkbox', 'name': 'chkBackup', 'label': '実行前にバックアップを作成する', 'value': True},
                        ],
                    },
                ],
            },
            'footer': {
                'hint': '必須項目を入力して次へ進んでください',
                'buttons': [
                    {'name': 'btnPrev', 'caption': '前へ', 'action': 'prev'},
                    {'name': 'btnNext', 'caption': '次へ', 'action': 'next'},
                    {'name': 'btnFinish', 'caption': '完了', 'action': 'finish', 'default': True, 'validate': True},
                    {'name': 'btnClose', 'caption': '閉じる', 'cancel': True},
                ],
            },
        }
    return {
        'name': '案件検索フォーム',
        'title': '案件一覧・詳細検索',
        'width': 700,
        'height': 'auto',
        'resizable': True,
        'theme': 'blue',
        'theme_switcher': True,
        'header': {
            'tabs': [
                {'id': 'all', 'label': 'すべて'},
                {'id': 'active', 'label': '進行中'},
                {'id': 'done', 'label': '完了'},
            ],
            'search': {'name': 'txtSearch', 'placeholder': 'コード・名称・状態で絞り込み...', 'clearable': True},
            'badge': {'name': 'lblCount', 'text': '0 件'},
        },
        'main': {
            'layout': 'split',
            'empty_text': '該当する項目はありません',
            'items': [
                {
                    'type': 'listbox', 'name': 'lstItems', 'label': '案件一覧',
                    'columns': ['コード', '名称', '状態'],
                    'col_widths': ['68px', '1fr', '84px'],
                    'badge_col': 2,
                },
                {'type': 'preview', 'name': 'pnlPreview', 'title': '選択中の詳細', 'empty_text': '左の一覧から項目を選んでください'},
                {'type': 'text', 'name': 'txtName', 'label': '名称', 'required': True, 'placeholder': '例: 四半期集計レポート'},
                {'type': 'select', 'name': 'cmbStatus', 'label': '状態', 'options': ['進行中', '確認待ち', '完了']},
                {'type': 'textarea', 'name': 'txtNote', 'label': 'メモ', 'rows': 3, 'placeholder': '補足事項を入力...'},
                {'type': 'checkbox', 'name': 'chkPriority', 'label': '優先案件として扱う'},
            ],
        },
        'footer': {
            'hint': 'Enter で保存 ／ 列見出しクリックで並び替え ／ Esc で閉じる',
            'buttons': [
                {'name': 'btnCopy', 'caption': 'コピー'},
                {'name': 'btnSave', 'caption': '保存', 'default': True, 'validate': True},
                {'name': 'btnClose', 'caption': '閉じる', 'cancel': True},
            ],
        },
        'sample_items': [
            'A-001\t月次売上集計\t進行中',
            'A-002\t在庫棚卸リスト\t確認待ち',
            'A-003\t請求書チェック\t完了',
        ],
    }


def build_turbo_modern_html(spec, theme=None):
    """設計図 JSON から Flexbox/Grid 3段構造＋CSS変数トークン＋UXフィードバック内蔵の HTML を生成する"""
    if not isinstance(spec, dict):
        raise ValueError('設計図のルートはオブジェクトである必要があります')
    title = str(spec.get('title') or spec.get('name') or 'モダンフォーム')
    w = max(320, int(spec.get('width') or 640))
    h = _estimate_modern_height(spec)
    t_key = (theme or spec.get('theme') or 'standard').strip().lower()
    if t_key not in _TURBO_MODERN_TOKENS:
        t_key = 'standard'
    tok = _TURBO_MODERN_TOKENS[t_key]

    css = _TURBO_MODERN_CSS
    for k, v in (
        ('@BG@', tok['bg']), ('@SURFACE@', tok['surface']), ('@SURFACE2@', tok['surface2']),
        ('@BORDER@', tok['border']), ('@TEXT@', tok['text']), ('@MUTED@', tok['muted']),
        ('@ACCENT@', tok['accent']), ('@ACCENT_DARK@', tok['accent_dark']),
        ('@ACCENT_FG@', tok['accent_fg']), ('@HOVER@', tok['hover']),
        ('@DANGER@', tok['danger']), ('@DANGER_BG@', tok['danger_bg']),
        ('@PILL_OK_BG@', tok['pill_ok_bg']), ('@PILL_OK_FG@', tok['pill_ok_fg']),
        ('@PILL_WARN_BG@', tok['pill_warn_bg']), ('@PILL_WARN_FG@', tok['pill_warn_fg']),
        ('@PILL_INFO_BG@', tok['pill_info_bg']), ('@PILL_INFO_FG@', tok['pill_info_fg']),
        ('@RADIUS@', tok['radius']),
    ):
        css = css.replace(k, v)

    # 1. ヘッダー（タブ・タイトル・ライブテーマ切替・検索欄クリア内蔵・件数バッジ）
    hdr = spec.get('header') or {}
    hdr_parts = []
    tabs = hdr.get('tabs') or []
    hdr_title = str(hdr.get('title') or '')
    use_switcher = bool(spec.get('theme_switcher', False))
    top_left = ''
    if tabs:
        t_name = str(hdr.get('tabs_name') or 'tabMain')
        t_btns = ''.join(
            f'<button type="button" class="tbm-tab{" active" if i == 0 else ""}">{_esc(t.get("label") or t.get("id") or f"タブ{i+1}", False)}</button>'
            for i, t in enumerate(tabs)
        )
        top_left = f'<div class="tbm-tabs" data-ctl="{_esc(t_name)}" data-kind="TabStrip" data-page="0" data-change="{_esc(t_name)}_Change">{t_btns}</div>'
    elif hdr_title:
        top_left = f'<div class="tbm-hdr-title">{_esc(hdr_title, False)}</div>'
    switcher_html = ''
    if use_switcher:
        t_opts = ''.join(
            f'<option value="{_esc(tk)}"{" selected" if tk == t_key else ""}>{_esc(tk, False)}</option>'
            for tk in _TURBO_MODERN_TOKENS.keys()
        )
        toggle_lbl = '明色' if t_key == 'dark' else 'ダーク'
        switcher_html = (
            f'<div class="tbm-theme-bar">'
            f'<select class="tbm-theme-sel" aria-label="テーマ選択">{t_opts}</select>'
            f'<button type="button" class="tbm-theme-btn">{toggle_lbl}</button>'
            f'</div>'
        )
    if top_left or switcher_html:
        hdr_parts.append(f'<div class="tbm-header-top">{top_left or "<div></div>"}{switcher_html}</div>')
    srch = hdr.get('search')
    badge = hdr.get('badge')
    if srch or badge:
        row_html = []
        if srch:
            s_name = str(srch.get('name') or 'txtSearch')
            s_ph = _esc(srch.get('placeholder') or '検索...')
            clear_btn = '<button type="button" class="tbm-search-clear" title="クリア" aria-label="検索をクリア" hidden>×</button>' if srch.get('clearable', True) else ''
            row_html.append(
                f'<div class="tbm-search-wrap">'
                f'<svg class="tbm-search-ico" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6" aria-hidden="true">{_BTN_SVG_PATHS["search"]}</svg>'
                f'<input type="text" class="tbm-search-inp" data-ctl="{_esc(s_name)}" data-kind="TextBox" data-change="{_esc(s_name)}_Change" placeholder="{s_ph}">'
                f'{clear_btn}</div>'
            )
        if badge:
            b_name = str(badge.get('name') or 'lblCount')
            b_txt = _esc(badge.get('text') or '0 件', False)
            row_html.append(f'<div class="tbm-badge" data-role="badge" data-ctl="{_esc(b_name)}" data-kind="Label">{b_txt}</div>')
        hdr_parts.append('<div class="tbm-search-row">' + ''.join(row_html) + '</div>')
    header_html = f'<header class="tbm-header">{"".join(hdr_parts)}</header>' if hdr_parts else ''

    # 2. メイン（stack / grid / split / sidebar / wizard）
    main_cfg = spec.get('main') or {}
    layout = str(main_cfg.get('layout') or 'stack').lower()
    if layout not in ('stack', 'grid', 'split', 'sidebar', 'wizard'):
        layout = 'stack'
    default_empty = str(main_cfg.get('empty_text') or '該当する項目はありません')
    items = main_cfg.get('items') or []

    def _render_item(it, grow_lb=False):
        tp = str(it.get('type') or 'text').lower()
        nm = str(it.get('name') or '')
        lbl = str(it.get('label') or nm)
        req = bool(it.get('required', False))
        req_html = '<span class="tbm-req">*</span>' if req else ''
        req_attr = f' data-required="1" data-label="{_esc(lbl)}"' if req else ''
        span_cls = ' tbm-span2' if (layout == 'grid' and (it.get('span') == 2 or tp in ('textarea', 'listbox', 'preview'))) else ''

        if tp == 'listbox':
            cols = [str(c) for c in (it.get('columns') or [])]
            col_ws = [str(x) for x in (it.get('col_widths') or [])]
            sortable = bool(it.get('sortable', True))
            badge_col = _detect_badge_col(cols, it.get('badge_col'))
            head_html = ''
            if cols:
                h_cells = []
                for ci, c in enumerate(cols):
                    fst = _col_flex_style(col_ws[ci]) if ci < len(col_ws) else ''
                    st_attr = f' style="{fst}"' if fst else ''
                    if sortable:
                        h_cells.append(f'<span class="tbm-lb-cell sortable" data-col="{ci}"{st_attr}>{_esc(c, False)}<span class="tbm-sort-mark"></span></span>')
                    else:
                        h_cells.append(f'<span class="tbm-lb-cell"{st_attr}>{_esc(c, False)}</span>')
                head_html = '<div class="tbm-lb-head">' + ''.join(h_cells) + '</div>'
            emp = _esc(it.get('empty_text') or default_empty, False)
            col_attr = f' data-columns="{_esc(chr(9).join(cols))}"' if cols else ''
            cw_attr = f' data-colwidths="{_esc(chr(9).join(col_ws))}"' if col_ws else ''
            bc_attr = f' data-badge-col="{badge_col}"' if badge_col >= 0 else ''
            grow_cls = ' grow' if grow_lb else ''
            return (
                f'<div class="tbm-field{grow_cls}{span_cls}">'
                f'<label class="tbm-label">{_esc(lbl, False)}</label>'
                f'<div class="tbm-lb-box">{head_html}'
                f'<div class="tbm-lb" tabindex="0" role="listbox" data-ctl="{_esc(nm)}" data-kind="ListBox" data-idx="-1" data-val="" data-click="{_esc(nm)}_Click" data-dbl="{_esc(nm)}_DblClick"{col_attr}{cw_attr}{bc_attr}></div>'
                f'<div class="tbm-empty show">{emp}</div>'
                f'</div><div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
            )
        if tp == 'preview':
            pv_title = _esc(it.get('title') or 'プレビュー', False)
            pv_emp = _esc(it.get('empty_text') or '項目を選択してください')
            return (
                f'<section class="tbm-preview{span_cls}" data-ctl="{_esc(nm)}" data-kind="Preview" data-empty="{pv_emp}">'
                f'<div class="tbm-preview-title">{pv_title}</div>'
                f'<div class="tbm-preview-body"><div class="tbm-preview-empty">{_esc(it.get("empty_text") or "項目を選択してください", False)}</div></div>'
                f'</section>'
            )
        if tp == 'select':
            opts = ''.join(f'<option value="{_esc(o)}">{_esc(o, False)}</option>' for o in (it.get('options') or []))
            return (
                f'<div class="tbm-field{span_cls}"><label class="tbm-label">{_esc(lbl, False)}{req_html}</label>'
                f'<select class="tbm-select" data-ctl="{_esc(nm)}" data-kind="ComboBox" data-change="{_esc(nm)}_Change"{req_attr}>{opts}</select>'
                f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
            )
        if tp == 'textarea':
            rows = int(it.get('rows') or 3)
            ph = _esc(it.get('placeholder') or '')
            return (
                f'<div class="tbm-field{span_cls}"><label class="tbm-label">{_esc(lbl, False)}{req_html}</label>'
                f'<textarea class="tbm-textarea" rows="{rows}" data-ctl="{_esc(nm)}" data-kind="TextBox" data-change="{_esc(nm)}_Change" placeholder="{ph}"{req_attr}></textarea>'
                f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
            )
        if tp == 'checkbox':
            chk = ' checked' if it.get('value') else ''
            return (
                f'<div class="tbm-field{span_cls}"><label class="tbm-chk" data-ctl="{_esc(nm)}" data-kind="CheckBox" data-change="{_esc(nm)}_Change">'
                f'<input type="checkbox"{chk}><span>{_esc(lbl, False)}</span></label></div>'
            )
        ph = _esc(it.get('placeholder') or '')
        val = _esc(it.get('value') or '')
        return (
            f'<div class="tbm-field{span_cls}"><label class="tbm-label">{_esc(lbl, False)}{req_html}</label>'
            f'<input type="text" class="tbm-input" data-ctl="{_esc(nm)}" data-kind="TextBox" data-change="{_esc(nm)}_Change" value="{val}" placeholder="{ph}"{req_attr}>'
            f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
        )

    if layout == 'split':
        left_items = [it for it in items if str(it.get('type') or '').lower() == 'listbox']
        right_items = [it for it in items if str(it.get('type') or '').lower() != 'listbox']
        left_html = '<div class="tbm-pane-left">' + ''.join(_render_item(it, grow_lb=True) for it in left_items) + '</div>'
        right_html = '<div class="tbm-pane-right">' + ''.join(_render_item(it) for it in right_items) + '</div>'
        main_html = f'<main class="tbm-main layout-split">{left_html}{right_html}</main>'
    elif layout == 'sidebar':
        secs = main_cfg.get('sections') or [{'id': 'sec1', 'label': '一般', 'title': '一般設定', 'items': items}]
        nav_btns = ''.join(
            f'<button type="button" class="tbm-nav-item{" active" if i == 0 else ""}" data-sec="{i}">{_esc(s.get("label") or f"項目{i+1}", False)}</button>'
            for i, s in enumerate(secs)
        )
        sec_panels = []
        for i, s in enumerate(secs):
            st_title = _esc(s.get('title') or s.get('label') or '', False)
            t_html = f'<div class="tbm-section-title">{st_title}</div>' if st_title else ''
            body = ''.join(_render_item(it) for it in (s.get('items') or []))
            sec_panels.append(f'<section class="tbm-section{" active" if i == 0 else ""}" data-sec="{i}">{t_html}{body}</section>')
        main_html = f'<main class="tbm-main layout-sidebar"><nav class="tbm-nav">{nav_btns}</nav><div class="tbm-sec-wrap">{"".join(sec_panels)}</div></main>'
    elif layout == 'wizard':
        steps = main_cfg.get('steps') or [{'id': 'st1', 'label': '入力', 'desc': '', 'items': items}]
        chips = ''.join(
            f'<div class="tbm-step-chip{" active" if i == 0 else ""}"><span class="tbm-step-num">{i+1}</span><span>{_esc(s.get("label") or f"手順{i+1}", False)}</span></div>'
            for i, s in enumerate(steps)
        )
        pct = round(100 / max(1, len(steps)))
        panels = []
        for i, s in enumerate(steps):
            st_title = _esc(s.get('label') or f'手順{i+1}', False)
            st_desc = f'<div class="tbm-step-desc">{_esc(s["desc"], False)}</div>' if s.get('desc') else ''
            body = ''.join(_render_item(it) for it in (s.get('items') or []))
            panels.append(f'<section class="tbm-step-panel{" active" if i == 0 else ""}" data-step="{i}"><div class="tbm-section-title">{i+1}. {st_title}</div>{st_desc}{body}</section>')
        main_html = (
            f'<main class="tbm-main layout-wizard">'
            f'<div class="tbm-stepper">{chips}</div>'
            f'<div class="tbm-progress-track"><div class="tbm-progress-bar" style="width:{pct}%"></div></div>'
            f'<div class="tbm-steps-wrap">{"".join(panels)}</div>'
            f'</main>'
        )
    else:
        main_html = f'<main class="tbm-main layout-{layout}">' + ''.join(_render_item(it) for it in items) + '</main>'

    # 3. フッター（ヒント＋右寄せボタン群・役割別色分けなし・単色SVGアイコン付き）
    ftr = spec.get('footer') or {}
    hint = str(ftr.get('hint') or '')
    btns = ftr.get('buttons') or [{'name': 'btnClose', 'caption': '閉じる', 'cancel': True}]
    btn_htmls = []
    for b in btns:
        bn = str(b.get('name') or 'btn')
        bc = str(b.get('caption') or bn)
        action = str(b.get('action') or '').strip().lower()
        is_def = bool(b.get('default', False)) and not bool(b.get('cancel', False))
        is_can = bool(b.get('cancel', False))
        is_val = bool(b.get('validate', is_def))
        cls = 'tbm-btn default-btn' if is_def else 'tbm-btn'
        attrs = [
            f'data-ctl="{_esc(bn)}"', 'data-kind="CommandButton"',
            f'data-click="{_esc(bn)}_Click"',
        ]
        if action:
            attrs.append(f'data-action="{_esc(action)}"')
        if is_def:
            attrs.append('data-default="1"')
        if is_can:
            attrs.append('data-cancel="1"')
        if is_val:
            attrs.append('data-validate="1"')
        ico = _button_svg_icon(bc, 96, 12.0)
        btn_htmls.append(f'<button type="button" class="{cls}" {" ".join(attrs)}>{ico}<span class="tb-btn-txt">{_esc(bc, False)}</span></button>')
    hint_html = f'<div class="tbm-hint">{_esc(hint, False)}</div>' if hint else '<div></div>'
    footer_html = f'<footer class="tbm-footer">{hint_html}<div class="tbm-actions">{"".join(btn_htmls)}</div></footer>'

    themes_script = f'<script type="application/json" id="tbm-themes">{json.dumps(_TURBO_MODERN_TOKENS, ensure_ascii=False)}</script>\n' if use_switcher else ''
    resizable = bool(spec.get('resizable', True))
    html_doc = (
        '<!DOCTYPE html>\n<html lang="ja">\n<head>\n<meta charset="UTF-8">\n'
        f'<title>{_esc(title, False)}</title>\n{css}\n</head>\n'
        f'<body data-width="{w}" data-height="{h}" data-theme="{_esc(t_key)}" '
        f'data-title-bg="{_esc(tok["surface2"])}" data-title-fg="{_esc(tok["text"])}" '
        f'data-border-color="{_esc(tok["border"])}" '
        f'data-resizable="{"1" if resizable else "0"}">\n'
        f'<div class="tbm-app">\n{header_html}\n{main_html}\n{footer_html}\n'
        f'<div class="tbm-toast" role="status" aria-live="polite"></div>\n</div>\n'
        f'{themes_script}{_TURBO_MODERN_JS}\n</body>\n</html>\n'
    )
    return html_doc, w, h


def build_turbo_modern_module(module_name, open_macro, dispatch_macro, html_file, spec, resident=False):
    """turbo-build 用の VBA 標準モジュールを生成する（トースト通知・入力エラー・一覧操作ヘルパー付き）"""
    title = str(spec.get('title') or spec.get('name') or 'モダンフォーム')
    w = max(320, int(spec.get('width') or 640))
    h = _estimate_modern_height(spec)
    hdr = spec.get('header') or {}
    main_cfg = spec.get('main') or {}
    ftr = spec.get('footer') or {}
    items = _collect_modern_items(main_cfg)
    btns = ftr.get('buttons') or [{'name': 'btnClose', 'caption': '閉じる', 'cancel': True}]
    sample_items = list(spec.get('sample_items') or [])

    lb_names = [str(it['name']) for it in items if str(it.get('type') or '').lower() == 'listbox' and it.get('name')]
    first_lb = lb_names[0] if lb_names else ''

    events = []
    if hdr.get('tabs'):
        tn = str(hdr.get('tabs_name') or 'tabMain')
        events.append((f'{tn}_Change', 'tab'))
    if hdr.get('search'):
        sn = str(hdr['search'].get('name') or 'txtSearch')
        events.append((f'{sn}_Change', 'search'))
    for it in items:
        nm = str(it.get('name') or '')
        tp = str(it.get('type') or 'text').lower()
        if not nm or tp == 'preview':
            continue
        if tp == 'listbox':
            events.append((f'{nm}_Click', 'lb_click'))
            events.append((f'{nm}_DblClick', 'lb_dbl'))
        else:
            events.append((f'{nm}_Change', 'change'))
    for b in btns:
        action = str(b.get('action') or '').strip().lower()
        if action in ('prev', 'next'):
            continue
        bn = str(b.get('name') or 'btn')
        kind = 'cancel' if b.get('cancel') else ('default' if b.get('default') else 'button')
        events.append((f'{bn}_Click', kind))

    lines = [
        f'Attribute VB_Name = {_vb_quote_flat(module_name)}',
        'Option Explicit',
        '',
        f"' VBA ターボ・エンジン（turbo-build）がモダン HTML フォーム「{title}」を生成（{date.today():%Y-%m-%d}）",
        "' Flexbox/Grid 3段構造 ＋ CSS変数トークン ＋ トースト通知／入力エラー／0件ガイド内蔵",
        '',
        'Private TB_値 As Object',
        'Private TB_差分 As Object',
        'Private TB_閉じる As Boolean',
        '',
        f'Public Sub {open_macro}()',
        '    Set TB_値 = CreateObject("Scripting.Dictionary"): TB_値.CompareMode = vbTextCompare',
        '    Set TB_差分 = CreateObject("Scripting.Dictionary"): TB_差分.CompareMode = vbTextCompare',
        '    TB_閉じる = False',
        '    モダン初期化',
        f'    TurboWV2.フォームを実行 ThisWorkbook.Path & {_vb_quote_flat(chr(92) + html_file)}, _',
        f'        {_vb_str(title)}, {w}, {h}, _',
        f'        "\'" & ThisWorkbook.Name & "\'!{module_name}.{dispatch_macro}", _',
        f'        TB_差分, {"True" if resident else "False"}, ""',
        'End Sub',
        '',
        f'Public Function {dispatch_macro}(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant',   # As Object だと、中で止めてリセットしたとき Excel が黙って終わる
        '    Dim 鍵 As Variant',
        '    If Not 状態 Is Nothing Then',
        '        For Each 鍵 In 状態.Keys: TB_値(CStr(鍵)) = CStr(状態(鍵)): Next 鍵',
        '    End If',
        '    Set TB_差分 = CreateObject("Scripting.Dictionary"): TB_差分.CompareMode = vbTextCompare',
        '    TB_閉じる = False',
        '    Select Case LCase$(イベント名)',
    ]
    for ev_name, _ek in events:
        lines.append(f'        Case {_vb_quote_flat(ev_name.lower())}')
        lines.append(f'            {ev_name}')
    lines += [
        '    End Select',
        '    If TB_閉じる Then TB_差分("__close") = "1"',
        f'    Set {dispatch_macro} = TB_差分',
        'End Function',
        '',
        'Private Function TB_文字(ByVal 名 As String) As String',
        '    If TB_値.Exists(名) Then TB_文字 = CStr(TB_値(名))',
        'End Function',
        '',
        'Private Sub TB_値書く(ByVal 名 As String, ByVal 値 As String)',
        '    TB_値(名) = 値',
        '    TB_差分(名) = 値',
        'End Sub',
        '',
        'Private Sub TB_リスト設定(ByVal 名 As String, ByVal 配列 As Variant)',
        '    TB_差分(名 & ".__list") = 配列',
        'End Sub',
        '',
        'Private Sub TB_通知(ByVal 文 As String)',
        '    TB_差分("__toast") = 文',
        'End Sub',
        '',
        'Private Sub TB_エラー表示(ByVal 欄名 As String, ByVal 文 As String)',
        '    TB_差分(欄名 & ".__error") = 文',
        'End Sub',
        '',
        'Private Sub TB_エラー消す()',
        '    TB_差分("__clear_errors") = "1"',
        'End Sub',
        '',
        'Private Sub モダン初期化()',
    ]
    if first_lb and sample_items:
        arr_expr = ', '.join(
            ' & vbTab & '.join(_vb_str(col) for col in str(x).split('\t'))
            for x in sample_items
        )
        lines.append(f'    TB_リスト設定 {_vb_quote_flat(first_lb)}, Array({arr_expr})')
        lines.append(f'    TB_差分({_vb_quote_flat(first_lb + ".__idx")}) = "0"')
    else:
        lines.append("    ' 初期データや一覧の投入をここに記述してください")
    lines += ['End Sub', '']

    for ev_name, ek in events:
        lines.append(f'Private Sub {ev_name}()')
        if ek == 'cancel':
            lines.append('    TB_閉じる = True: TurboWV2.窓を即隠す')
        elif ek == 'default':
            lines.append('    TB_エラー消す')
            lines.append('    TB_通知 "保存しました"')
        elif ek == 'button':
            lines.append(f'    TB_通知 {_vb_quote_flat(ev_name.replace("_Click", "") + "を実行しました")}')
        else:
            lines.append(f"    ' {ev_name} の処理をここに記述してください")
        lines += ['End Sub', '']

    return '\r\n'.join(lines) + '\r\n'


def cmd_turbo_build(args):
    """設計図 JSON からモダン HTML フォーム（Flex/Grid + CSS変数 + UXフィードバック）と VBA モジュールを直接生成する"""
    pos = list(args.posargs or [])
    if getattr(args, 'sample', False):
        tpl = getattr(args, 'template', 'split') or 'split'
        out_path = pos[0] if pos else os.path.join(SCRIPT_DIR, 'turbo_modern_sample.json')
        Path(out_path).write_text(json.dumps(sample_turbo_modern_spec(tpl), ensure_ascii=False, indent=2), encoding='utf-8')
        print(f'モダン HTML フォーム設計図のサンプル（テンプレート: {tpl}）を書き出しました: {out_path}')
        return True
    if not pos:
        print('使い方: turbo-build <設計図.json> [--name 名前] [--theme 名前] [--resident] [--overwrite] [--png] [--test] ／ --sample [出力先.json]')
        return False
    spec_path = pos[0]
    if not os.path.exists(spec_path):
        print(f'エラー: 設計図ファイルが見つかりません: {spec_path}')
        return False
    spec = json.loads(Path(spec_path).read_text(encoding='utf-8'))
    theme = (getattr(args, 'theme', None) or spec.get('theme') or 'standard').strip().lower()
    if theme not in _TURBO_MODERN_TOKENS:
        print(f'エラー: テーマ「{theme}」はありません（選べるテーマ: {_TURBO_THEME_WORDS}）')
        return False

    t0 = time.time()
    xl, wb = get_workbook(None)
    if not wb.Path:
        print('エラー: 先にブックを保存してください（HTML を同じフォルダに置きます）')
        return False

    base = getattr(args, 'name', None) or spec.get('name') or Path(spec_path).stem
    ident = turbo_ident(base, 'フォーム')
    module_name = f'TB_{ident}'[:31]
    open_macro = f'{ident}をターボで開く'
    dispatch_macro = f'{ident}のターボ窓口'
    for nm in (module_name, open_macro, dispatch_macro):
        why = check_vba_identifier(nm)
        if why:
            print(f'エラー: {why}（--name で名前を変えてください）')
            return False

    embed = bool(getattr(args, 'embed', False))
    html_file = _html_filename(base + '_turbo')
    html_path = os.path.join(wb.Path, html_file)
    if not embed and os.path.exists(html_path):
        if not getattr(args, 'overwrite', False):
            print(f'エラー: {html_path} が既にあります（上書きするなら --overwrite）')
            return False
        os.makedirs(BACKUP_DIR, exist_ok=True)
        bk = os.path.join(BACKUP_DIR, f'{os.path.splitext(html_file)[0]}_{time.strftime("%Y%m%d_%H%M%S")}.html')
        shutil.copy2(html_path, bk)
        print(f'前の HTML の控え: {bk}')

    resident = bool(getattr(args, 'resident', False) or spec.get('resident', False))
    html_doc, w_px, h_px = build_turbo_modern_html(spec, theme=theme)
    vba_src = build_turbo_modern_module(module_name, open_macro, dispatch_macro, html_file, spec, resident=resident)

    st = ensure_turbo_runtime(wb)
    if st == 'failed':
        print(f'エラー: {TURBO_RUNTIME_NAME} の導入に失敗しました')
        return False

    if embed:
        vba_src = embed_turbo_screen(vba_src, html_file, html_doc)
    else:
        Path(html_path).write_text(html_doc, encoding='utf-8')
    if not _import_vba_module(wb, vba_src, module_name):
        print(f'エラー: 生成モジュール {module_name} の取り込みに失敗しました')
        return False

    dropped, compile_err = _compile_turbo_until_clean(xl, wb, module_name, vba_src)
    dt = time.time() - t0
    print(f'===== turbo-build: {base} → モダン HTML フォーム（{dt:.2f} 秒）=====')
    print(f'HTML: {"モジュールの中" if embed else html_path}（{w_px}×{h_px}px / テーマ {theme} / レイアウト {(spec.get("main") or {}).get("layout", "stack")}）')
    print(f'マクロ: {module_name}.{open_macro}（モード: {"常駐" if resident else "モーダル"}）')
    print(f'ランタイム: {TURBO_RUNTIME_NAME} {TURBO_RUNTIME_VERSION}（{st}）')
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
