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
  turbo-estimate <フォーム名>           何も書かずに、変換で通らない行・理由・直し方を 1 枚で返す（変換と同じ道を通る）
  turbo-shot <フォーム名|マクロ名>      本物の WebView2 ネイティブ窓を描画・撮影し、はみ出し・DPI整合を実測検査する
  turbo-look [--png] [--full]           いま開いているターボの窓を、開いたまま文字で読む（読むだけ・何枚でも。--png で写真も）
  turbo-test <マクロ名>                 本物の WebView2 窓で実機テスト（CDP 操作・2回目再利用速度・クリップボード保護検証）
  turbo-check <フォーム名>              変換 → 全体コンパイル → 実窓撮影・はみ出し検査 → 実機動作・再利用速度検証を一括実行
"""
import base64
import colorsys
import ctypes
import difflib
import ctypes.wintypes as wt
import hashlib
import html as _html
import io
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
TURBO_LOOK_FILE = os.path.join(SCRIPT_DIR, '_last_turbo_look.png')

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
    'TabStrip', 'Frame', 'SpinButton', 'ScrollBar', 'Image',
)
_SPINS = ('SpinButton', 'ScrollBar')      # 数を持ち、Min〜Max の中で増減する部品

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
    'fmpicturesizemodeclip': '0', 'fmpicturesizemodestretch': '1', 'fmpicturesizemodezoom': '3',
    'fmpicturealignmenttopleft': '0', 'fmpicturealignmenttopright': '1', 'fmpicturealignmentcenter': '2',
    'fmpicturealignmentbottomleft': '3', 'fmpicturealignmentbottomright': '4',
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
    'fmzorderfront': '0', 'fmzorderback': '1', 'fmshiftmask': '1', 'fmctrlmask': '2', 'fmaltmask': '4',
    'fmbuttonleft': '1', 'fmbuttonright': '2', 'fmbuttonmiddle': '4',
    'fmmousepointerdefault': '0', 'fmmousepointerarrow': '1', 'fmmousepointercross': '2', 'fmmousepointeribeam': '3',
    'fmmousepointerhourglass': '11', 'fmmousepointernodrop': '12', 'fmmousepointerappstarting': '13',
    'fmmatchentryfirstletter': '0', 'fmmatchentrycomplete': '1', 'fmmatchentrynone': '2',
    'fmcycleallforms': '0', 'fmcyclecurrentform': '2',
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
    try:                                         # ふつうの行は 1 度の往復で済ませる（1 字ずつだと画面の文 4 本で 0.1 秒・2026-12-24）
        if min(text, default=' ') >= ' ' and text.encode('cp932').decode('cp932') == text:
            return ['"' + text.replace('"', '""') + '"']
    except UnicodeError:
        pass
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

def _note_picture(info, name, obj):
    """絵を持つ部品（name が空ならフォームの地）を info['pictures'] に控える。中身は load_form_pictures が取り出す"""
    try:
        if obj.Picture is None:
            return
    except AttributeError:
        return              # 絵を持てない部品
    except Exception:
        pass                # 絵がある（絵そのものは Excel の外へ渡せず、ここで落ちる）
    info.setdefault('pictures', {})[name] = obj


def _has_picture(obj):
    """控えた部品に、本当に絵が貼ってあるか（貼っていないチェックボックスなども Picture を読むと同じように落ちる）。
    部品の中身をメモリの中の流れに書き出し、絵の印（StdPicture の CLSID）があるかで見る＝Excel にもファイルにも書かない"""
    import pythoncom
    try:
        st = pythoncom.CreateStreamOnHGlobal()
        obj._oleobj_.QueryInterface(pythoncom.IID_IPersistStreamInit).Save(st, 0)
        size = st.Seek(0, 2)
        st.Seek(0, 0)
        return bytes.fromhex('0452E30B918FCE119DE300AA004BB851') in st.Read(size)
    except Exception:
        return True             # 枠やページはこの読み方ができないが、貼っていなければ Picture が空で返る


_PICTURE_KINDS = ('Image', 'Label', 'CommandButton', 'ToggleButton', 'Frame')


def _picture_data_url(path, nat, box, mode):
    """絵のファイル → 画面に埋める文字（data:）。見える大きさの 2 倍までに縮め、PNG と JPEG の小さい方にする"""
    from PIL import Image
    with Image.open(path) as src:
        src.load()
        im = src.convert('RGBA' if 'A' in src.getbands() or 'transparency' in src.info else 'RGB')
    if im.mode == 'RGBA' and im.getextrema()[3] == (255, 255):
        im = im.convert('RGB')

    def shrink(times):
        w, h = [max(1, round(x * times)) for x in (nat if mode == 0 else box)]
        if mode == 3:
            r = min(1, w / im.width, h / im.height)
            w, h = max(1, round(im.width * r)), max(1, round(im.height * r))
        size = (min(im.width, w), min(im.height, h))
        return im if size == im.size else im.resize(size, Image.Resampling.LANCZOS)

    def pack(img, fmt, **kw):
        out = io.BytesIO()
        img.save(out, fmt, **kw)
        return f'data:image/{fmt.lower()};base64,' + base64.b64encode(out.getvalue()).decode('ascii')
    best = pack(shrink(2), 'PNG', optimize=True)
    if len(best) > 12000 and im.mode == 'RGB':
        best = min(best, pack(shrink(2), 'JPEG', quality=85), key=len)
    if len(best) > 250000:                  # モジュールに持たせる字が大きくなりすぎないように
        small = shrink(1)
        best = min([best, pack(small, 'PNG', optimize=True)] + ([pack(small, 'JPEG', quality=80)] if im.mode == 'RGB' else []), key=len)
    return best


def load_form_pictures(wb, info, controls):
    """控えた絵を TurboWV2 の手で取り出し、部品の picture（フォームの地は info['picture']）に入れる → 写せなかった物の並び"""
    noted, missed = info.pop('pictures', None) or {}, []
    if not noted:
        return missed
    by_name = {c['name']: c for c in controls}
    folder = tempfile.mkdtemp(prefix='turbo_pic_')
    try:
        for n, (name, obj) in enumerate(noted.items()):
            owner = by_name.get(name) if name else info
            label = name or 'フォームの地'
            if owner is None:
                continue
            path = os.path.join(folder, f'{n}.bin')
            mode = owner.get('picture_size') or 0
            box = [_px(owner.get(k)) for k in (('width', 'height') if name else ('inside_width', 'inside_height'))]
            try:
                size = wb.Application.Run(f"{_book_ref(wb)}{TURBO_RUNTIME_NAME}.TB_部品の絵をファイルへ", obj, path)
                if not size:            # 絵を持てる部品だが、貼っていない
                    continue
                if name and owner.get('type') not in _PICTURE_KINDS:
                    missed.append(label)
                    continue
                w, h = (int(x) * 96 / 2540 for x in size.split())
                owner['picture'] = {'src': _picture_data_url(path, (w, h), box, mode), 'w': round(w), 'h': round(h)}
            except Exception as e:
                missed.append(f'{label}（{type(e).__name__}）')
    finally:
        shutil.rmtree(folder, ignore_errors=True)
    return missed


_PIC_ALIGN = {0: 'left top', 1: 'right top', 2: 'center', 3: 'left bottom', 4: 'right bottom'}


def _picture_div(c, text=False):
    """絵を敷く div。text=True は字と並ぶ絵（ボタン・ラベル。置き場所は PicturePosition）"""
    pic, mode = c.get('picture') or {}, c.get('picture_size') or 0
    pos = _PIC_ALIGN.get(c.get('picture_align', 2), 'center')
    if text:
        at = c.get('picture_position', 7)
        pos = ('center' if not c.get('caption') else f'{["6px", "right 6px"][at // 3]} center' if at < 6
               else 'center top 4px' if at < 9 else 'center bottom 4px' if at < 12 else 'center')
    size = {1: '100% 100%', 3: 'contain'}.get(mode) or (f'{pic["w"]}px {pic["h"]}px' if pic else 'auto')
    st = f'background-size:{size};background-position:{pos};background-repeat:{"repeat" if c.get("picture_tile") else "no-repeat"}'
    if pic:
        st = f'background-image:url({pic["src"]});' + st
    return f'<div class="tb-pic" style="{st}"></div>'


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
        _note_picture(info, '', des)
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
            ('MultiLine', 'multiline'), ('Accelerator', 'accel'), ('MultiSelect', 'multi_select'),
            ('LargeChange', 'large_change'), ('Orientation', 'orientation'), ('PictureSizeMode', 'picture_size'),
            ('PictureAlignment', 'picture_align'), ('PictureTiling', 'picture_tile'), ('PicturePosition', 'picture_position'),
            ('TabIndex', 'tab_index'), ('TabStop', 'tab_stop'), ('ControlTipText', 'tip'), ('ListRows', 'list_rows'), ('MaxLength', 'max_length'),
        ):
            try:
                c[key] = getattr(obj, attr)
            except Exception:
                pass
        _note_picture(info, c['name'], obj)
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
    ctl_type_rx = re.compile(r'\bAs\s+(?:MSForms\s*\.\s*)?(?:ListBox|ComboBox|TextBox|Label|CommandButton|CheckBox|OptionButton|ToggleButton|MultiPage|TabStrip|Frame|SpinButton|ScrollBar|Image|Control)\b', re.I)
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
        ret_rx = re.compile(r'(?i)(?:^|:|\bThen\b|\bElse\b|\bSet\b)\s*$')     # 「関数名 = 戻り値」の形
        sites = []
        for qn, q in procs.items():
            for li, ln in enumerate(q['body']):
                masked, _ = _mask_strings(ln)
                cd, _ = _split_code_comment(masked)
                for mm in call_rx.finditer(cd):
                    if qn.lower() == pn.lower():
                        if p['kind'].lower() == 'function' and ret_rx.search(cd[:mm.start()]) and cd[mm.end():].lstrip().startswith('='):
                            continue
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
                cd = call_rx.sub(spec_name, cd)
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


def _keydown_keeps_key(params, body):
    """KeyDown が KeyCode を書き替えない（消さない）手続きか。そのときは、キーの普段の働きを画面が止めてはいけない"""
    m = re.match(r'(?i)\s*(?:ByVal\s+|ByRef\s+)?(\w+)', params or '')
    if not m:
        return False
    key = re.escape(m.group(1))
    for ln in body:
        s = _split_code_comment(_mask_strings(ln)[0])[0]
        for part in re.split(r'(?i):|\bThen\b|\bElse\b', s):
            if re.match(rf'(?i)\s*(?:Let\s+)?{key}(?:\s*\.\s*Value)?\s*=', part):
                return False
            if not re.match(r'(?i)\s*(?:If|ElseIf|Select|Case|Do|Loop|While)\b', part) and re.search(rf'(?i)[\s(,]{key}\s*(?:,|\)|$)', part) and not re.match(r'\s*\w+\s*=', part):
                return False      # ほかの手続きへ渡している（中で書き替えるかもしれない）
    return True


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
.tb-lb:focus .tb-lb-row.cur { outline: 1px dotted currentColor; outline-offset: -1px; }
.tb-lb-cell { flex: 1 1 auto; overflow: hidden; text-overflow: ellipsis; padding-right: 6px; }
.tb-lb-cell:last-child { padding-right: 0; }
.tb-lb-row.off { display: none; }
.tb-lb-find { position: sticky; top: 0; z-index: 1; display: flex; align-items: center; gap: 4px; background: inherit; border-bottom: 1px solid rgba(128,128,128,0.5); padding: 0 4px; cursor: text; }
.tb-lb-find[hidden] { display: none; }
.tb-lb-find:focus-within { border-bottom-color: currentColor; }
.tb-lb-find > svg { flex: none; width: 1em; height: 1em; opacity: 0.6; }
.tb-lb-find > input { flex: 1 1 0; min-width: 0; border: 0; outline: none; background: transparent; color: inherit; font: inherit; line-height: 1.4; padding: 2px 0; user-select: text; }
.tb-lb-find > input::placeholder { color: inherit; opacity: 0.55; }
.tb-lb-find > span { flex: none; font-size: 0.85em; opacity: 0.75; white-space: nowrap; cursor: default; }
.tb-lb-find > b { flex: none; width: 1.2em; text-align: center; font-weight: 400; cursor: pointer; }
.tb-pic { position: absolute; inset: 0; pointer-events: none; }
.tb-pic ~ * { position: relative; }
.tb-img { overflow: hidden; }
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
/* ▼ だけを見せる細い欄: 入力のすき間とカーソルを出さず、全体を ▼ にする（キーの受け口は残す） */
.tb-cmb-edit { container: tbcmb / inline-size; }
@container tbcmb (max-width: 34px) {
  .tb-cmb-inp { position: absolute; width: 1px; padding: 0; opacity: 0; caret-color: transparent; pointer-events: none; }
  .tb-cmb-arrow { flex: 1 1 auto; border-left: 0; }
}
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
.tb-sb { gap: 0; touch-action: none; }
.tb-spin.tb-sb button { flex: 0 0 16px; }
.tb-sb-track { flex: 1; position: relative; overflow: hidden; background: rgba(127,127,127,.18); }
.tb-sb-thumb { position: absolute; left: 0; top: 0; width: 100%; height: 100%; background: rgba(110,110,110,.62); border-radius: 2px; }
.tb-sb-thumb:hover, .tb-sb-thumb.on { background: rgba(90,90,90,.85); }
.tb-sb:focus-visible { outline: 2px solid #0078d7; outline-offset: 1px; }
.tb-sb:focus:not(:focus-visible) { outline: none; }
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
  .tb-ico { display: none; }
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
  .tb-ico { display: none; }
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
    'gray': _make_tint_theme('#f0f0f0', '#8a8a8a', '#b8b8b8', '#dadada', '#5a5a5a', '#333333', '#e2e2e2'),   # 地は UserForm の元のグレー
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
  .tb-ico { display: none; }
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
    'calendar': '<rect x="2.8" y="3.6" width="10.4" height="9.6" rx="1.2"/><path d="M2.8 6.6h10.4M5.6 2.4v2.4M10.4 2.4v2.4"/>',
    'down': '<path d="m4 6.2 4 4 4-4"/>',
    'refresh': '<path d="M12.6 8a4.6 4.6 0 1 1-1.2-3.1M12.6 2.8v2.6H10"/>',
}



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
    return hasWv2 ? window.chrome.webview.postMessage(msg) : undefined;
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

  // 見えている地の色（色の移り変わりは平均）と、字との明るさの比
  function effBg(el) {
    for (let cur = el; cur; cur = cur.parentElement) {
      const cs = getComputedStyle(cur), c = parseAnyRgb(cs.backgroundColor);
      if (c && c[3] > 0.1) return c;
      const g = (cs.backgroundImage.match(/rgba?\([^)]+\)/g) || []).map(parseAnyRgb).filter(x => x && x[3] > 0.1);
      if (g.length) return [0, 1, 2].map(i => Math.round(g.reduce((s, x) => s + x[i], 0) / g.length)).concat(1);
    }
    return [240, 240, 240, 1];
  }
  function contrast(c1, c2) {
    const l1 = relLum(c1), l2 = relLum(c2);
    return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05);
  }
  // 読みにくい組み合わせなら、その比を返す
  function lowContrast(el) {
    const fg = parseAnyRgb(getComputedStyle(el).color), cr = fg ? contrast(fg, effBg(el)) : 21;
    return cr < 4.5 ? Math.round(cr * 100) / 100 : 0;
  }

  // ---- 8 色の配色。画面は作ったときの色のまま持ち、見せるときだけ選んだ色に読み替える（VBA が読む色の値は変わらない） ----
  // 色の並びは 地・線・淡い線・タブ・選んだ所・濃い線・指した所。土の色が 8 色に無い画面（元の色・暗い色など）には効かない
  const tones = window.__turboTones || {}, toneFrom = tones[document.body.dataset.theme], toned = new Map();
  let toneTo = null, toneSheets = [];
  const hsl = c => {
    const [r, g, b] = c.map(v => v / 255), x = Math.max(r, g, b), n = Math.min(r, g, b), d = x - n, l = (x + n) / 2;
    const h = !d ? 0 : x === r ? ((g - b) / d + 6) % 6 : x === g ? (b - r) / d + 2 : (r - g) / d + 4;
    return [h * 60, d ? d / (1 - Math.abs(2 * l - 1)) : 0, l];
  };
  // マクロや元のフォームが付けた飾りの色（配色と同じ色あいの、淡い地と濃い字）だけを読み替える。日曜の赤・土曜の青・今日の黄色などは残す
  function tone(s, ground) {
    const c = toneTo && parseAnyRgb(s);
    if (!c || c[3] < 1) return s;
    const [h, t, l] = hsl(c), [bh, bs] = hsl(parseAnyRgb(toneFrom.c[ground ? 3 : 5]));
    if (bs < 0.05 || t < 0.15 || Math.abs((h - bh + 540) % 360 - 180) > 15 || (ground ? l < 0.7 : l > (h < 212 ? 0.42 : 0.35))) return s;
    const [nh, ns] = hsl(parseAnyRgb(toneTo.c[ground ? 3 : 5]));
    return 'hsl(' + nh.toFixed(1) + ' ' + (ns * 100).toFixed(1) + '% ' + (l * 100).toFixed(1) + '%)';
  }
  // 付いた色の元の値を控えて、見せる色を返す
  function toneOf(el, ground, s) {
    if (!toneFrom) return s;
    const k = toned.get(el) || {}; k[ground ? 'g' : 'f'] = s; toned.set(el, k);
    const v = tone(s, ground), c = v !== s && v.match(/[\d.]+/g).map(Number);
    if (!c) return v;
    const a = c[1] / 100 * Math.min(c[2] / 100, 1 - c[2] / 100), f = n => { const m = (n + c[0] / 30) % 12; return Math.round(255 * (c[2] / 100 - a * Math.max(-1, Math.min(m - 3, 9 - m, 1)))); };
    return 'rgb(' + f(0) + ', ' + f(8) + ', ' + f(4) + ')';
  }
  function setTone(name) {
    const to = tones[name];
    if (!toneFrom || !to || document.querySelector('.tbm-app')) return false;
    toneTo = to === toneFrom ? null : to;
    if (!toneSheets.length) toneSheets = Array.from(document.querySelectorAll('style:not(#tbtone)')).map(e => [e, e.textContent]);
    const rx = new RegExp(toneFrom.c.join('|'), 'gi');
    for (const [e, t] of toneSheets) { const v = t.replace(rx, m => to.c[toneFrom.c.indexOf(m.toLowerCase())]); if (e.textContent !== v) e.textContent = v; }
    const ds = document.body.dataset;
    ds.tone = name; ds.titleBg = to.c[0]; ds.borderColor = to.c[1]; document.body.style.accentColor = toneTo ? to.c[4] : '';   // チェックと丸の印
    window.__turboBand?.(to.c[0], ds.titleFg);   // 題の帯は VBA の返事を待たずに塗る
    for (const [el, k] of Array.from(toned)) {
      if (!el.isConnected) { toned.delete(el); continue; }
      if (k.g !== undefined) ui.recolor(el, 'backcolor', k.g);
      if (k.f !== undefined) ui.recolor(el, 'forecolor', k.f);
    }
    return true;
  }
  if (toneFrom && !document.querySelector('.tbm-app')) {
    toneTo = tones[window.__turboTone0] || null; if (toneTo === toneFrom) toneTo = null;
    for (const el of document.querySelectorAll('[data-ctl]')) {
      const g = el.style.backgroundColor, f = el.style.color;
      if (g && tone0(g, true)) el.style.background = toneOf(el, true, g);
      if (f && tone0(f, false)) el.style.color = toneOf(el, false, f);
    }
  }
  function tone0(s, ground) { const was = toneTo; toneTo = toneFrom; const hit = tone(s, ground) !== s; toneTo = was; return hit; }

  // ---- 字を大きくする（body の data-fontup = 足すポイント数）。VBA が読み書きする Font.Size は元の値のまま、見せるときだけ足す ----
  // 部品の大きさは変えない。大きくすると切れる・行が増える物だけ、入る所まで戻す（元より小さくはしない）
  const fontUp = document.querySelector('.tbm-app') ? 0 : (parseFloat(document.body.dataset.fontup) || 0) * 4 / 3, fontBase = new Map();
  function textCut(el) {
    const box = el.querySelector(':scope > .tb-btn-txt') || el, r = document.createRange(), b = el.getBoundingClientRect();
    r.selectNodeContents(box);
    const q = Array.from(r.getClientRects()).filter(x => x.width > 0.5), tops = [];
    for (const x of q) if (!tops.some(t => Math.abs(t - x.bottom) < x.height / 2)) tops.push(x.bottom);
    const inner = b.left + el.clientLeft, right = inner + el.clientWidth, top = b.top + el.clientTop, bottom = top + el.clientHeight;
    return { lines: tops.length, over: box.scrollWidth > box.clientWidth + 1 || q.some(x => x.right > right + 0.5 || x.left < inner - 0.5 || x.top < top - 2 || x.bottom > bottom + 2) };
  }
  function growFont(el) {
    const base = fontBase.get(el), put = v => { el.style.fontSize = v.toFixed(2).replace(/\.?0+$/, '') + 'px'; };
    if (!base) return;
    const kind = el.dataset.kind, shown = [];
    for (let c = el; c && c !== document.body; c = c.parentElement)   // 隠れたページの中も、測る間だけ出す
      if (getComputedStyle(c).display === 'none') { shown.push([c, c.style.getPropertyValue('display'), c.style.getPropertyPriority('display')]); c.style.setProperty('display', c.classList.contains('tb-lbl') ? 'flex' : 'block', 'important'); }
    if (kind === 'TextBox' || kind === 'ComboBox') {
      const room = el.tagName === 'TEXTAREA' ? 1e9 : el.clientHeight || 1e9;
      put(Math.max(base, Math.min(base + fontUp, room / 1.3)));
    } else if (['Label', 'CommandButton', 'ToggleButton', 'CheckBox', 'OptionButton'].includes(kind) && el.textContent.trim()) {
      put(base);
      const was = textCut(el);
      for (let up = fontUp; up > 0; up -= fontUp / 4) {
        put(base + up);
        const now = textCut(el);
        if (!now.over && (now.lines <= was.lines || was.lines > 1)) break;
        put(base);
      }
    } else put(base + fontUp);
    for (const [c, v, w] of shown) { c.style.removeProperty('display'); if (v) c.style.setProperty('display', v, w); }
  }
  // ---- ボタンの字の均等割り: 2〜4 字の日本語は同じ幅（4 字分）に散らす（「転　　送」「全 抽 出」）。字を元のまま見せる指定の画面では何もしない ----
  function spreadCap(el) {
    if (document.body.dataset.cleanText !== '1' || !el.matches('.tb-btn') || el.querySelector(':scope > .tb-pic')) return;
    const box = el.querySelector(':scope > .tb-btn-txt') || el;
    const m = /^([\u3005\u3040-\u30ff\u3400-\u9fff]{2,4})( ?\([A-Za-z0-9]\))?$/.exec(box.textContent.trim());
    if (!m) return;
    const kin = document.createElement('span'), wrap = document.createElement('span');
    kin.textContent = m[1];
    kin.style.cssText = 'display:inline-block;white-space:nowrap;text-align-last:justify';
    wrap.className = 'tb-btn-txt';
    wrap.append(kin, m[2] || '');
    el.replaceChildren(wrap);
    for (const em of [4, 3.5, 3, 2.5]) {   // 狭いボタンは、入る幅まで詰める
      if (em < m[1].length) break;
      kin.style.width = em + 'em';
      if (!el.clientWidth || !textCut(el).over) return;
      kin.style.width = '';
    }
  }
  function startFontUp() {
    if (!fontUp) return;
    const px = el => parseFloat(getComputedStyle(el).fontSize) || 12, css = [];
    for (const c of ['.tb-mp-tab', '.tb-ts-tab', '.tb-frm-cap']) { const e = document.querySelector(c); if (e) css.push(c + ' { font-size: ' + (px(e) + fontUp).toFixed(2) + 'px !important; }'); }
    const t = document.querySelector('#tbband > span'); if (t) css.push('#tbband > span { font-size: ' + (px(t) + fontUp).toFixed(2) + 'px; }');
    const st = document.createElement('style'); st.id = 'tbfont'; st.textContent = css.join('\n'); document.head.append(st);
    for (const el of document.querySelectorAll('[data-ctl]')) fontBase.set(el, px(el));
    for (const el of fontBase.keys()) growFont(el);
  }

  // 複数選択の一覧（data-multi: 1 = 押すたびに付け外し / 2 = Shift・Ctrl と組み合わせる）
  const multiOf = el => parseInt(el.dataset.multi || '0', 10) || 0;
  const selOf = el => (el._sel = el._sel || new Set());
  const selText = el => Array.from(selOf(el)).sort((a, b) => a - b).join(',');

  // 1 回の操作（押した・キーを打った）の番号。VBA が Exit などで Cancel したら、同じ操作から出た後の出来事は VBA が捨てる
  let gest = 0;
  document.addEventListener('mousedown', () => { gest++; }, true);
  document.addEventListener('keydown', () => { gest++; }, true);
  document.addEventListener('click', e => { if (!e.isTrusted) gest++; }, true);

  // Me.ActiveControl（いちばん外の入れ物の名前）と、字の欄の選んでいる所
  let nowOn = '', caret = null;
  document.addEventListener('focusin', e => {
    const me = e.target.closest?.('[data-ctl]');
    if (!me) return;
    let top = me;
    for (let up = me; (up = up.parentElement?.closest('[data-ctl]'));) top = up;
    nowOn = top.dataset.ctl;
    if (typeof e.target.selectionStart === 'number' && (me.dataset.kind === 'TextBox' || me.dataset.kind === 'ComboBox')) caret = { name: me.dataset.ctl, f: e.target };
  }, true);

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
        if (multiOf(el)) pairs.push([name + '.__sel', selText(el)]);
        pairs.push([name, el.dataset.val ?? '']);
      } else if (kind === 'ComboBox') {
        if (el.tagName === 'SELECT') {
          pairs.push([name + '.__idx', String(el.selectedIndex)]);
          pairs.push([name, el.value]);
        } else {
          const inp = el.querySelector('.tb-cmb-inp');
          pairs.push([name + '.__idx', String(el.dataset.idx ?? '-1')]);
          pairs.push([name, inp ? (el._key && el._key.shown === inp.value ? el._key.val : inp.value) : '']);
        }
      } else if (kind === 'CheckBox') {
        const inp = el.querySelector('input');
        pairs.push([name, inp && inp.checked ? '1' : '0']);
      } else if (kind === 'OptionGroup') {
        pairs.push([name, el.querySelector('input:checked')?.value ?? '']);
      } else if (kind === 'ToggleButton') {
        pairs.push([name, el.getAttribute('aria-pressed') === 'true' ? '1' : '0']);
      } else if (kind === 'OptionButton') {
        const grp = el.dataset.group || name;
        if (!optGroups.has(grp)) optGroups.set(grp, '');
        const inp = el.querySelector('input');
        if (inp && inp.checked) optGroups.set(grp, name);
      } else if (kind === 'MultiPage' || kind === 'TabStrip') {
        pairs.push([name, String(el.dataset.page ?? '0')]);
      } else if (kind === 'SpinButton' || kind === 'ScrollBar') {
        pairs.push([name, String(el.dataset.val ?? '0')]);
      }
    }
    for (const [grp, val] of optGroups.entries()) {
      pairs.push([grp, val]);
    }
    if (nowOn) pairs.push(['_form.Active', nowOn]);
    if (caret) pairs.push([caret.name + '.SelStart', String(caret.f.selectionStart ?? 0)], [caret.name + '.SelLength', String((caret.f.selectionEnd ?? 0) - (caret.f.selectionStart ?? 0))]);
    return pairs;
  }

  const pendingChanges = new Map();

  function _postEventNow(evName, extra) {
    const lines = ['TURBO:' + nonce + ':EV', evName, '__g\t' + gest, '__p\t' + applied];
    for (const [k, v] of [...Object.entries(extra || {}), ...collectState()]) {
      lines.push(k + '\t' + String(v).replace(/\t/g, '\x1e').replace(/\r?\n/g, SEP));
    }
    return post(lines.join('\n'));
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
    ui.before?.();
    return _postEventNow(evName, extra);
  }

  // 閉じる前に、まだ知らせていない入力を VBA へ渡す（QueryClose や閉じた後のマクロが、打ち終わりの値を読めるように）
  window.__turboSync = () => {
    for (const [el, item] of Array.from(pendingChanges.entries())) {
      clearTimeout(item.tm);
      pendingChanges.delete(el);
      _postEventNow(item.evName);
    }
    _postEventNow('__sync');
  };

  const isOn = v => String(v) === '1' || String(v).toLowerCase() === 'true';
  const shiftOf = e => (e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0);
  function mouseInfo(el, e, button) {
    const r = el.getBoundingClientRect();
    return { __button: button, __shift: shiftOf(e), __x: Math.round((e.clientX - r.left) * 0.75), __y: Math.round((e.clientY - r.top) * 0.75) };
  }

  // 字を打つ欄。日本語の変換中は知らせず、決まってから知らせる
  function typing(el, target, onType) {
    const go = ms => {
      onType?.();
      if (el.dataset.change) scheduleChange(el, el.dataset.change, ms);
    };
    target.addEventListener('input', e => { if (!e.isComposing) go(80); });
    target.addEventListener('compositionend', () => go(40));
  }

  function wireTab(el, tab, i, show) {
    tab.addEventListener('click', () => {
      const same = (parseInt(el.dataset.page ?? '0', 10) || 0) === i;
      show(el, i);
      if (!same && el.dataset.change) sendEvent(el.dataset.change);
      if (el.dataset.click && el.dataset.click !== el.dataset.change) sendEvent(el.dataset.click, { __index: i });
    });
  }

  // 全角・半角・大文字小文字と、数の桁区切りの違いは同じ字とみなす
  const plain = s => String(s).normalize('NFKC').toLowerCase().replace(/(\d),(?=\d{3})/g, '$1');

  // 一覧: ↑↓・Home・End・PageUp・PageDown の行き先（ほかのキーは -1）
  function listStep(el, code, cur, n) {
    const row = el.querySelector('.tb-lb-row:not(.off), .tbm-lb-row');
    const page = Math.max(1, Math.floor(((el.clientHeight || 120) - findH(el)) / ((row && row.offsetHeight) || 18)));
    const to = { 40: cur + 1, 38: cur - 1, 36: 0, 35: n - 1, 33: cur - page, 34: cur + page }[code];
    return to === undefined || !n ? -1 : Math.max(0, Math.min(n - 1, to));
  }

  const findH = el => el._find && !el._find.hidden ? el._find.offsetHeight : 0;   // 一覧の頭に貼り付く、絞り込み欄の高さ

  // 親の html/body/.tb-form を絶対にスクロールさせず、一覧の内部のみスクロールさせる
  function rowInView(el, r) {
    if (el.clientHeight <= 0 || !r.offsetHeight) return;
    const top = r.offsetTop, bot = top + r.offsetHeight, head = findH(el);
    if (top - head < el.scrollTop) el.scrollTop = top - head;
    else if (bot > el.scrollTop + el.clientHeight) el.scrollTop = bot - el.clientHeight;
  }

  // VBA からの返事を画面に入れる。先に一覧の中身（__list・__tabs）、その後で選び・値・性質
  let applied = 0;   // 当て終えた差分の番号。便りに添えて、VBA が後から書いた値を古い値で消さないようにする
  window.__turboApply = function (patch, no) {
    if (no > applied) applied = no;
    if (!patch || typeof patch !== 'object') return;
    if (patch.__clear_errors) ui.clearErrors?.();
    for (const [k, v] of Object.entries(patch)) {
      const el = k.endsWith('.__list') || k.endsWith('.__tabs') ? byName(k.slice(0, -7)) : null;
      if (el) (k.endsWith('.__list') ? ui.setList : ui.setTabs)?.(el, v);
    }
    for (const [k, v] of Object.entries(patch)) {
      if (k.startsWith('__') || k.endsWith('.__list') || k.endsWith('.__tabs')) continue;
      const dot = k.indexOf('.');
      if (dot > 0) {
        const el = byName(k.slice(0, dot));
        if (el) { ui.setProp(el, k.slice(dot + 1), v); if (/^(caption|width|height|font\..+)$/i.test(k.slice(dot + 1))) { growFont(el); spreadCap(el); } }
        continue;
      }
      const el = byName(k), kind = el && el.dataset.kind;
      if (kind === 'CheckBox') {
        const inp = el.querySelector('input');
        if (inp) inp.checked = isOn(v);
      } else if (kind === 'Label') {
        el.textContent = cleanDecoSpaces(v ?? '');
        growFont(el);
      } else {
        ui.setValue(el, kind, v, k);
      }
    }
    if (patch.__caption) document.title = String(patch.__caption);
    if (patch.__backcolor) { const fm = document.querySelector('.tb-form'); if (fm) document.body.style.background = fm.style.background = String(patch.__backcolor); }
    if ('__cursor' in patch) document.documentElement.style.cursor = { 1: 'default', 2: 'crosshair', 3: 'text', 11: 'wait', 12: 'not-allowed', 13: 'progress' }[patch.__cursor] || '';
    ui.beforeFocus?.(patch);
    const f = patch.__focus && byName(String(patch.__focus));
    if (f) ui.focus(f);
    ui.afterApply?.(patch);
  };

  // Esc ＝ Cancel のボタンを押したのと同じ（UserForm と同じで、押せないボタンなら何も起きない）。Cancel のボタンが無い画面は閉じる
  function pressCancel() {
    if (ui.closePop()) return;          // 候補が開いていれば、それを閉じるだけ
    const cancelBtn = document.querySelector('[data-cancel="1"]');
    if (!cancelBtn || !cancelBtn.dataset.click) { window.__turboSync(); post('TURBO:' + nonce + ':CLOSE'); return; }
    if (!cancelBtn.disabled && cancelBtn.offsetParent !== null) { ui.toBtn?.(cancelBtn); sendEvent(cancelBtn.dataset.click, { __esc: 1 }); }
  }
  window.__turboEsc = pressCancel;

  // どちらの画面かで違う所（一覧・候補・部品の配線・点検）だけを ui が持つ
  const ui = document.querySelector('.tbm-app') ? builtScreen() : copiedScreen();

  // Enter（Default ボタンがあれば押す・複数行の欄とボタンの上を除く） / Esc
  document.addEventListener('keydown', e => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === 'Escape') {
      pressCancel();
    } else if (e.key === 'Enter' && !e.defaultPrevented && !(e.ctrlKey && e.target?.tagName === 'INPUT' && e.target.type === 'text') && (!e.target || (e.target.tagName !== 'TEXTAREA' && (e.target.tagName !== 'BUTTON' || ui.passEnter?.(e.target))))) {
      if (pressEnter(e.target)) e.preventDefault();
    }
  });
  // Enter ＝ 既定のボタンを押す。無ければ、一行の欄とコンボは次の部品へ。働いたら（ほかの働きを止めたいなら）true
  function pressEnter(on) {
    const defBtn = document.querySelector('[data-default="1"]');
    if (!defBtn || !defBtn.dataset.click || defBtn.disabled || defBtn.offsetParent === null) return ui.enterNext ? ui.enterNext(on) : false;
    if (defBtn.dataset.action === 'next' || defBtn.dataset.action === 'prev') { defBtn.click(); return true; }
    if (ui.mayPress && !ui.mayPress(defBtn)) return true;
    ui.toBtn?.(defBtn);
    sendEvent(defBtn.dataset.click);
    return true;
  }

  // テスト・検査用フック（CDP から状態確認・レイアウト検証・操作が可能）
  window.__turboState = () => Object.fromEntries(collectState());
  window.__turboSend = sendEvent;
  window.__turboAudit = () => {
    const out = {
      innerW: window.innerWidth, innerH: window.innerHeight, dpr: window.devicePixelRatio,
      scrollTop: document.documentElement.scrollTop + document.body.scrollTop,
      clipped: [], overlaps: [], text_clipped: [], low_contrast: [],
      has_cancel: Boolean(document.querySelector('[data-cancel="1"]')),
      dup_accel: [], btn_height_mismatch: [], focused: null,
    };
    ui.audit(out);
    const ae = document.activeElement;
    if (ae) out.focused = { tag: ae.tagName, ctl: ae.dataset ? (ae.dataset.ctl || '') : '', kind: ae.dataset ? (ae.dataset.kind || '') : '' };
    return out;
  };
  // 窓からはみ出た所・字が切れた所
  function outside(el, r, name) {
    if (r.left < -2 || r.top < -2 || r.right > window.innerWidth + 3 || r.bottom > window.innerHeight + 3) {
      return [{ name, rect: [Math.round(r.left), Math.round(r.top), Math.round(r.right), Math.round(r.bottom)] }];
    }
    return [];
  }
  const cutText = (el, name) => ({ name, text: el.textContent.trim().slice(0, 20), sw: el.scrollWidth, cw: el.clientWidth, sh: el.scrollHeight, ch: el.clientHeight });

  ui.start?.();
  startFontUp();
  for (const el of document.querySelectorAll('.tb-btn')) spreadCap(el);
  if (window.__turboTone0) setTone(window.__turboTone0);
  if (toneFrom && !document.querySelector('.tbm-app')) {
    window.__turboTone = name => {   // 開いたままの窓の色を替える。窓の外枠の色は、便りを受けた VBA が合わせる
      if (!setTone(name)) return false;
      const ds = document.body.dataset;
      post('TURBO:' + nonce + ':THEME\t' + ds.theme + '\t' + ds.titleBg + '\t' + (ds.titleFg || '') + '\t' + ds.borderColor);
      return true;
    };
    window.__turboPalette?.();
  }
  window.__turboReady = true;

  // 同期 READY 通知（ビューポート実寸＋テーマ・タイトルバー色・リサイズ可否・外枠色を添えて送り、表示前に完全一致させる）
  if (nonce && hasWv2) {
    const ds = document.body.dataset;
    post('TURBO:' + nonce + ':READY\t' + window.innerWidth + '\t' + window.innerHeight + '\t' + window.devicePixelRatio
      + '\t' + (ds.theme || 'standard') + '\t' + (ds.titleBg || '') + '\t' + (ds.titleFg || '') + '\t' + (ds.resizable || '0')
      + '\t' + (ds.borderColor || ''));
  }

  // ---- UserForm を写した画面。位置も出来事の順も元のフォームのまま ----
  function copiedScreen() {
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
      if (contrast(fg, bg) >= 4.5) return;
      const lighten = relLum(bg) < 0.35;
      let cand = fg.slice(0, 3);
      for (let step = 0; step < 12; step++) {
        cand = cand.map(v => lighten ? Math.min(255, Math.round(v + (255 - v) * 0.28)) : Math.max(0, Math.round(v * 0.72)));
        if (contrast(cand, bg) >= 4.6) break;
      }
      el.style.color = 'rgb(' + cand[0] + ',' + cand[1] + ',' + cand[2] + ')';
    }

    // 列: ColumnCount の数だけ見せ、幅（px のカンマ区切り。空と負の数は残りを分け合う）が 0 の列は隠す
    const colsOf = (el, raw) => {
      const a = String(raw).split('\t'), n = parseInt(el.dataset.colcount || '0', 10);
      return n > 0 ? a.slice(0, n) : el.dataset.kind === 'ComboBox' ? a.slice(0, 1) : a;
    };
    const colWidths = el => (el.dataset.colwidths || '').split(',').map(x => { const n = parseInt(x, 10); return n >= 0 ? n : null; });
    function addCells(el, box, raw) {
      const cols = colsOf(el, raw), w = colWidths(el);
      if (cols.length < 2) { box.textContent = cols[0]; return; }
      cols.forEach((c, i) => {
        const sp = document.createElement('span');
        sp.className = 'tb-lb-cell';
        if (w[i] === 0) sp.style.display = 'none';
        else if (w[i] > 0) sp.style.flex = '0 0 ' + w[i] + 'px';
        sp.textContent = c;
        box.appendChild(sp);
      });
    }
    // 候補の欄に見せる字（隠していない最初の列）。値は 1 列目
    const shownCol = (el, raw) => { const w = colWidths(el), a = colsOf(el, raw); return a.find((c, i) => w[i] !== 0) ?? a[0]; };
    function showItem(el, raw) {
      const shown = shownCol(el, raw), val = firstCol(raw), inp = cmbInput(el);
      if (inp) inp.value = shown;
      el._key = shown === val ? null : { shown, val };
    }
    const itemOf = (el, text) => {
      const a = el._items || [], i = a.findIndex(x => shownCol(el, x) === text);
      return i >= 0 ? i : a.findIndex(x => firstCol(x) === text);
    };

    // 1 行の足し引き・書き替え・後ろへの足しでは見ている位置を保つ。中身が丸ごと替わったら頭へ
    function keepTop(el, old, now) {
      const least = Math.min(old.length, now.length);
      if (!least || !el.scrollTop) return 0;
      let p = 0, q = 0;
      while (p < least && old[p] === now[p]) p++;
      while (q < least - p && old[old.length - 1 - q] === now[now.length - 1 - q]) q++;
      if (p + q < least - 1) return 0;
      const h = el.querySelector('.tb-lb-row')?.offsetHeight || 0;
      return el.scrollTop + (p * h < el.scrollTop ? (now.length - old.length) * h : 0);
    }

    function renderListBox(el, items) {
      const old = el._items || [];
      el._items = Array.isArray(items) ? items : [];
      const top = el._on ? el.scrollTop : keepTop(el, old, el._items);
      while (el.lastChild && el.lastChild !== el._find) el.lastChild.remove();      // 絞り込み欄は、打っている途中でも残す
      if (multiOf(el)) for (const i of Array.from(selOf(el))) if (i >= el._items.length) selOf(el).delete(i);
      const idx = parseInt(el.dataset.idx ?? '-1', 10);
      el._items.forEach((raw, i) => {
        const row = document.createElement('div');
        row.className = 'tb-lb-row' + (!multiOf(el) && i === idx ? ' sel' : '');
        row.dataset.i = String(i);
        addCells(el, row, raw);
        el.appendChild(row);
      });
      if (el._on && !mostlySame(old, el._items)) el._find.inp.value = '';
      el._extra = -1;
      placeFind(el);
      updateListBoxVal(el, idx, true);
      el.scrollTop = top;
    }

    // ---- 長い一覧の絞り込み欄。一覧の枠の中の頭に貼り付くので、部品の並びと大きさは変わらない。
    // 合わない行は隠すだけで、行の番号（ListIndex・List・Selected）は元の並びのまま。隠れた行の選びも動かさない ----
    const FIND_FROM = 20;      // この行数から、しかも一覧の高さの 1.5 倍を超えるときに出す
    const seen = (el, i) => !el._on || el._on.has(i);
    const fold = s => plain(s).replace(/[ァ-ヶ]/g, c => String.fromCharCode(c.charCodeAt(0) - 96));   // ひらがなとカタカナも同じ字とみなす
    const rowText = (el, raw) => { const w = colWidths(el); return fold(colsOf(el, raw).filter((c, i) => w[i] !== 0).join(' ')); };

    // VBA が中身を入れ替えたとき: 半分以上が同じ行なら絞り込みを続ける。別の一覧になったら、欄を空にして全部見せる
    function mostlySame(old, now) {
      const was = new Set(old);
      return now.filter(x => was.has(x)).length * 2 >= Math.max(old.length, now.length);
    }

    function placeFind(el) {
      const fs = parseFloat(getComputedStyle(el).fontSize) || 12, h = parseFloat(el.style.height) || el.clientHeight, w = parseFloat(el.style.width) || el.clientWidth, n = el._items.length;
      const want = el.dataset.find !== '0' && n >= FIND_FROM && n * fs * 1.28 > h * 1.5 && h >= fs * 6 && w >= 90;
      if (want && !el._find) makeFind(el);
      const bar = el._find;
      if (!bar) return;
      const hide = !want && !bar.inp.value;
      if (hide && bar.contains(document.activeElement)) el.focus();
      bar.hidden = hide;
      bar.inp.disabled = isOff(el);
      bar.wide = w >= 230;
      runFind(el);
    }

    function runFind(el) {
      const words = fold(el._find.inp.value).split(/\s+/).filter(Boolean), on = new Set();
      const rows = el.querySelectorAll('.tb-lb-row');
      el._items.forEach((raw, i) => {
        const t = words.length ? rowText(el, raw) : '', hit = i === el._extra || words.every(x => t.includes(x));
        if (hit) on.add(i);
        rows[i].classList.toggle('off', !hit);
      });
      el._on = words.length ? on : null;
      noteFind(el);
    }

    // 残った行の数。選んだ行が隠れているときは、そう知らせる
    function noteFind(el) {
      const bar = el._find;
      if (!bar) return;
      const cur = parseInt(el.dataset.idx ?? '-1', 10), out = !el._on ? 0 : multiOf(el) ? Array.from(selOf(el)).filter(i => !seen(el, i)).length : cur >= 0 && !seen(el, cur) ? 1 : 0;
      bar.num.textContent = el._on ? (out ? (bar.wide ? '選んだ行は隠れています ' : '＊') : '') + el._on.size + '/' + el._items.length : '';
      bar.num.title = out ? '選んでいる行（' + out + ' 行）は、絞り込みで隠れています' : '';
      bar.x.hidden = !bar.inp.value;
    }

    function clearFind(el) {
      el._find.inp.value = '';
      el._extra = -1;
      placeFind(el);
      const cur = el.querySelectorAll('.tb-lb-row')[parseInt(el.dataset.idx ?? '-1', 10)];
      if (cur) rowInView(el, cur); else el.scrollTop = 0;
    }
    // Esc: 絞り込んでいる一覧（印のある物を先に）があれば、欄を空にするだけ
    function dropFind() {
      const on = Array.from(document.querySelectorAll('.tb-lb')).filter(x => x._find && x._find.inp.value && x.getClientRects().length);
      const el = on.find(x => x.contains(document.activeElement)) || on[0];
      if (el) clearFind(el);
      return !!el;
    }

    // 絞り込んでいるときの ↑↓ などは、見えている行の中を動く
    function listTo(el, code, cur) {
      if (!el._on) return listStep(el, code, cur, (el._items || []).length);
      const on = Array.from(el._on), k = on.findIndex(i => i >= cur);
      const at = on[k] === cur ? k : (k < 0 ? on.length : k) - (code === 40 || code === 34 ? 1 : 0);
      const to = listStep(el, code, at, on.length);
      return to < 0 ? -1 : on[to];
    }

    function makeFind(el) {
      const bar = document.createElement('div');
      bar.className = 'tb-lb-find';
      bar.innerHTML = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.6"><circle cx="7" cy="7" r="4.5"/><path d="M10.5 10.5 14 14"/></svg><input type="text" tabindex="-1" placeholder="絞り込み" autocomplete="off" spellcheck="false" aria-label="一覧の絞り込み"><span></span><b title="絞り込みをやめる">×</b>';
      const inp = bar.inp = bar.querySelector('input');
      // 日本語入力を使うフォームなら、絞り込みの欄でも同じにする
      inp.addEventListener('focus', () => { const w = Object.values(info.ime || {}).find(v => v !== 'off'); if (w) post('TURBO:' + nonce + ':IME\t' + w); });
      bar.num = bar.querySelector('span');
      bar.x = bar.querySelector('b');
      el._find = bar;
      el.prepend(bar);
      const go = () => {
        el._extra = -1;
        runFind(el);
        el.scrollTop = 0;
        const cur = el.querySelectorAll('.tb-lb-row')[parseInt(el.dataset.idx ?? '-1', 10)];
        if (cur) rowInView(el, cur);
      };
      inp.addEventListener('input', e => { e.stopPropagation(); if (!e.isComposing) go(); });
      inp.addEventListener('compositionend', go);
      inp.addEventListener('change', e => e.stopPropagation());
      // 欄を押したことや打った字は、一覧の出来事（MouseDown・KeyDown・字で飛ぶ動き）にしない
      for (const t of ['mousedown', 'mouseup', 'click', 'dblclick', 'contextmenu']) bar.addEventListener(t, e => {
        e.stopPropagation();
        if (t === 'mousedown') {
          closeCmbPop();
          if (e.target !== inp) { e.preventDefault(); if (e.target === bar.x) clearFind(el); inp.focus(); }
        }
      });
      for (const t of ['keypress', 'keyup']) inp.addEventListener(t, e => e.stopPropagation());
      inp.addEventListener('keydown', e => {
        if (e.isComposing || e.keyCode === 229) { e.stopPropagation(); return; }
        if (e.keyCode === 13) {      // 一覧へ移るだけ（実行はしない）。選んだ行が見えていなければ、見えている頭の行を選ぶ
          e.preventDefault(); e.stopPropagation();
          const cur = parseInt(el.dataset.idx ?? '-1', 10), first = el._on ? Array.from(el._on)[0] : undefined;
          el.focus();
          if (first !== undefined && (cur < 0 || !seen(el, cur))) selectListBox(el, first, true);
          return;
        }
        if (e.altKey || [9, 27, 33, 34, 38, 40].includes(e.keyCode)) return;      // Tab・Esc・↑↓ などは、一覧にいるときと同じ
        e.stopPropagation();
      });
    }

    // 一覧の出来事には、どの一覧の行かを添える（VBA が一覧を入れ替えた後に届いた分を見分けるため）
    const rowEvent = (el, ev, extra) => sendEvent(ev, { ...extra, __row: el.dataset.ctl });
    const isOff = el => el.disabled || el.getAttribute('aria-disabled') === 'true';
    const isLocked = el => el.dataset.locked === '1';

    // 一覧はマウスを押した瞬間に選ばれる（印 → MouseDown → 選ぶ → Change → Click）。受け手は一覧に 1 つ（行を作り直しても落ちない）
    function wireList(el) {
      const rowAt = e => { const r = e.target.closest ? e.target.closest('.tb-lb-row') : null; return r ? Number(r.dataset.i) : -1; };
      const pick = (i, e, twice) => {
        if (isLocked(el)) return;
        if (multiOf(el)) pickMulti(el, i, e, true); else selectListBox(el, i, true, e, twice);
      };
      el.addEventListener('mousedown', e => {
        if (isOff(el) || e.button === 1) return;
        const i = rowAt(e);
        if (i >= 0) e.preventDefault();      // 空いた所とスクロールバーは、ブラウザーに任せる
        if (i >= 0 || el.dataset.mousedown) el.focus({ preventScroll: true });
        if (e.button === 2 && i >= 0 && !isLocked(el) && (el.dataset.rclick || el.dataset.mouseup || el.dataset.mousedown)) {
          if (multiOf(el)) updateListBoxVal(el, i); else selectListBox(el, i, false);
        }
        if (el.dataset.mousedown) sendEvent(el.dataset.mousedown, mouseInfo(el, e, e.button === 2 ? 2 : 1));
        if (e.button === 0 && i >= 0) pick(i, e, e.detail === 2);
      });
      el.addEventListener('click', e => { if (!e.isTrusted && rowAt(e) >= 0) pick(rowAt(e), e, false); });
      el.addEventListener('dblclick', e => {
        const i = rowAt(e);
        if (i < 0 || isOff(el)) return;
        if (!isLocked(el) && String(i) !== el.dataset.idx) selectListBox(el, i, false);
        if (el.dataset.dbl) rowEvent(el, el.dataset.dbl);
      });
      el.addEventListener('contextmenu', e => {
        e.preventDefault();
        if (el.dataset.rclick && rowAt(e) >= 0) rowEvent(el, el.dataset.rclick, mouseInfo(el, e, 2));
      });
      el.addEventListener('keydown', e => {      // Ctrl+F で絞り込み欄へ
        if (e.key.toLowerCase() !== 'f' || !e.ctrlKey || e.altKey || e.shiftKey || !findH(el) || isOff(el) || el.dataset.keydown === '*') return;
        e.preventDefault(); e.stopImmediatePropagation();
        el._find.inp.focus(); el._find.inp.select();
      });
      // 字を打つと、その字で始まる次の行へ
      el.addEventListener('keydown', e => {
        if (e.defaultPrevented || isOff(el) || e.ctrlKey || e.altKey || e.isComposing) return;
        if (e.key === ' ') { e.preventDefault(); return; }
        if (e.key.length !== 1 || isLocked(el) || multiOf(el)) return;
        const n = (el._items || []).length, cur = parseInt(el.dataset.idx ?? '-1', 10), c = e.key.toLowerCase();
        for (let k = 1; k <= n; k++) {
          const i = (cur + k + n) % n;
          if (seen(el, i) && shownCol(el, el._items[i]).toLowerCase().startsWith(c)) { if (i !== cur) selectListBox(el, i, true, e); break; }
        }
      });
    }

    function updateListBoxVal(el, idx, still) {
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
        if (multiOf(el)) { r.classList.toggle('sel', selOf(el).has(i)); r.classList.toggle('cur', on); }
        else r.classList.toggle('sel', on);
        if (on && !still) rowInView(el, r);
      });
      noteFind(el);
    }

    function selectListBox(el, idx, fire, e, twice) {
      if (isLocked(el)) return;
      if (multiOf(el)) {
        // キーで動くとき: 1 は印だけが動く。2 は動いた先を選ぶ（Shift で広げる・Ctrl なら印だけ）
        if (multiOf(el) === 2 && !(e && e.ctrlKey && !e.shiftKey)) pickMulti(el, idx, e, fire);
        else { updateListBoxVal(el, idx); el.focus(); }
        return;
      }
      const was = el.dataset.idx;
      updateListBoxVal(el, idx);
      el.focus();
      if (!fire) return;
      const moved = el.dataset.idx !== was;
      if (el.dataset.change && moved) rowEvent(el, el.dataset.change);   // UserForm と同じ順（Change → Click）
      if (el.dataset.click && !twice) rowEvent(el, el.dataset.click);    // ダブルクリックの 2 回目は DblClick だけ
      if (moved) fireUpdate(el);
    }

    function pickMulti(el, i, e, fire) {
      const s = selOf(el), before = selText(el);
      const shift = !!(e && e.shiftKey), ctrl = !!(e && e.ctrlKey);
      if (multiOf(el) === 1 || (ctrl && !shift)) {
        if (s.has(i)) s.delete(i); else s.add(i);
        el._anchor = i;
      } else if (shift) {
        const a = el._anchor ?? i;
        if (!ctrl) s.clear();
        for (let k = Math.min(a, i); k <= Math.max(a, i); k++) if (seen(el, k)) s.add(k);
      } else {
        s.clear(); s.add(i);
        el._anchor = i;
      }
      updateListBoxVal(el, i);
      el.focus();
      if (fire && selText(el) !== before) { if (el.dataset.change) rowEvent(el, el.dataset.change); fireUpdate(el); }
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

    const firstCol = x => String(x).split('\t')[0];
    const cmbInput = el => el.dataset.kind === 'ComboBox' && el.tagName !== 'SELECT' ? el.querySelector('.tb-cmb-inp') : null;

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
        const text = shownCol(el, item);
        const d = document.createElement('div');
        d.className = 'tb-cmb-opt' + (text === curVal ? ' sel' : '');
        addCells(el, d, item);
        if (d.childElementCount) d.style.display = 'flex';
        else if (!d.textContent) d.textContent = '\u00a0';
        d.addEventListener('mousedown', e => {
          e.preventDefault();
          closeCmbPop();
          chooseCombo(el, i);
        });
        cmbPop.appendChild(d);
      });
      const r = el.getBoundingClientRect();
      // 一番長い候補が切れない幅まで広げる（右端の小さな ▼ から開いても、左へ寄せて窓に収める）
      cmbPop.style.width = 'max-content';
      cmbPop.style.display = 'block';
      const popW = Math.min(window.innerWidth - 12, Math.max(r.width, 160, cmbPop.offsetWidth + 20, colWidths(el).slice(0, parseInt(el.dataset.colcount || '1', 10)).reduce((a, x) => a + (x || 0), 28)));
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
      const rows = parseInt(el.dataset.rows || (info.rows || {})[el.dataset.ctl] || '0', 10), one = cmbPop.firstElementChild;
      if (rows > 0 && one) cmbPop.style.maxHeight = Math.min(parseFloat(cmbPop.style.maxHeight) * (rows > 8 ? 4 : 1), rows * one.offsetHeight + 2, Math.max(spaceBelow, r.top) - 6) + 'px';
      const now = cmbPop.querySelector('.sel');
      if (now) rowInView(cmbPop, now);
    }

    // 候補から選ぶ（マウスでもキーでも、Change → Click）
    function chooseCombo(el, i) {
      const was = el.dataset.idx, inp = cmbInput(el), old = inp ? inp.value : '';
      showItem(el, el._items[i]);
      el.dataset.idx = String(i);
      if (inp) { inp.focus(); inp.select(); }
      const moved = was !== String(i) || (inp && inp.value !== old);
      if (moved) el._dirty = true;
      if (moved && el.dataset.change) sendEvent(el.dataset.change);
      if (el.dataset.click && (el.dataset.click !== el.dataset.change || !moved)) sendEvent(el.dataset.click);
    }

    function dropCombo(el) {
      if (activeCmb === el) { closeCmbPop(); return; }
      if (isLocked(el)) return;
      if (el.dataset.drop) {
        el._wantPop = true;
        sendEvent(el.dataset.drop);
      }
      if (!el.dataset.drop || (el._items || []).length) openCmbPop(el);
    }

    // コンボのキー: ↓↑・PageUp・PageDown で選びを動かす、F4・Alt+↓ で候補、開いている間の Enter は閉じるだけ
    function comboKey(el, e) {
      if (e.defaultPrevented || e.isComposing || e.keyCode === 229 || isOff(el)) return;
      const stop = () => { e.preventDefault(); e.stopPropagation(); };
      if (e.keyCode === 115 && !e.altKey || (e.altKey && (e.keyCode === 40 || e.keyCode === 38))) { stop(); dropCombo(el); return; }
      if (e.keyCode === 13 && activeCmb === el) { stop(); closeCmbPop(); return; }
      if (e.altKey || e.ctrlKey || e.shiftKey || isLocked(el)) return;
      const n = (el._items || []).length, cur = parseInt(el.dataset.idx ?? '-1', 10);
      const to = { 40: cur + 1, 38: cur - 1, 34: cur + 8, 33: cur - 8 }[e.keyCode];
      if (to === undefined) return;
      stop();
      const at = Math.max(0, Math.min(n - 1, cur < 0 ? 0 : to));
      if (!n || at === cur) return;
      const open = activeCmb === el;
      chooseCombo(el, at);
      if (open) openCmbPop(el);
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
          o.value = firstCol(item);
          const w = colWidths(el);
          o.textContent = colsOf(el, item).filter((c, i) => w[i] !== 0).join('　');
          el.appendChild(o);
        });
        if (prev && arr.some(x => firstCol(x) === prev)) el.value = prev;
        else el.selectedIndex = -1;
      } else {
        const inp = el.querySelector('.tb-cmb-inp');
        const cur = inp ? inp.value : '';
        const idx = itemOf(el, cur);
        el.dataset.idx = String(idx);
        if (idx >= 0) showItem(el, arr[idx]);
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

    // Pages(k).Visible / .Enabled。見ていた頁を隠したら、見える頁へ移る
    function showTabs(el) {
      const strip = el.dataset.kind === 'TabStrip', tabs = Array.from(el.querySelectorAll(strip ? ':scope > .tb-ts-bar > *' : ':scope > .tb-mp-tabs > *'));
      const off = i => el._pg?.['__pv' + i] === false;
      tabs.forEach((t, i) => { t.style.display = off(i) ? 'none' : ''; t.disabled = el._pg?.['__pe' + i] === false; });
      if (!strip) el.querySelectorAll(':scope > .tb-mp-body > .tb-mp-page').forEach((pg, i) => { pg.inert = el._pg?.['__pe' + i] === false; });
      const at = parseInt(el.dataset.page ?? '0', 10) || 0, to = tabs.findIndex((_, i) => !off(i));
      if (to >= 0 && (off(at) || at >= tabs.length)) (strip ? setTabStrip : setMultiPage)(el, at >= tabs.length ? tabs.length - 1 : to);
    }

    function renderTabs(el, captions) {
      const caps = Array.isArray(captions) ? captions : [];
      const cur = parseInt(el.dataset.page ?? '0', 10) || 0;
      const strip = el.dataset.kind === 'TabStrip';
      const bar = el.querySelector(strip ? ':scope > .tb-ts-bar' : ':scope > .tb-mp-tabs');
      const btns = bar ? bar.querySelectorAll('.tb-mp-tab') : [];
      if (bar && !strip && btns.length === caps.length) {
        caps.forEach((cap, i) => { btns[i].textContent = cleanDecoSpaces(cap); });
      } else if (bar) {
        bar.innerHTML = '';
        caps.forEach((cap, i) => {
          const b = document.createElement('button');
          b.type = 'button';
          b.className = (strip ? 'tb-ts-tab' : 'tb-mp-tab') + (i === cur ? ' active' : '');
          b.textContent = cleanDecoSpaces(cap);
          wireTab(el, b, i, strip ? setTabStrip : setMultiPage);
          bar.appendChild(b);
        });
      }
      const body = strip ? null : el.querySelector(':scope > .tb-mp-body');
      if (body) {
        const pgs = body.querySelectorAll(':scope > .tb-mp-page');
        for (let i = pgs.length; i < caps.length; i++) {
          const pg = document.createElement('div');
          pg.className = 'tb-mp-page' + (i === cur ? ' active' : '');
          pg.dataset.page = String(i);
          body.appendChild(pg);
        }
      }
      showTabs(el);
    }

    // 絵を敷く所（無ければ作る。字のある部品は、字を包んで絵の上に出す）
    function picOf(el) {
      let pic = el.querySelector(':scope > .tb-pic');
      if (!pic) {
        if (!el.firstElementChild && el.textContent) {
          const t = document.createElement('span');
          t.className = 'tb-btn-txt';
          t.textContent = el.textContent;
          el.replaceChildren(t);
        }
        pic = document.createElement('div');
        pic.className = 'tb-pic';
        pic.style.background = 'center / auto no-repeat';
        el.prepend(pic);
      }
      return pic;
    }

    // スクロールバー: つまみの大きさは LargeChange、位置は値で決まる（Min が Max より大きい向きもある）
    const barNum = (el, k, d) => { const n = parseFloat(el.dataset[k]); return Number.isNaN(n) ? d : n; };
    function paintBar(el) {
      const mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100), th = el.querySelector('.tb-sb-thumb');
      const span = Math.abs(mx - mn), large = Math.abs(barNum(el, 'large', 1));
      const size = span ? Math.max(12, Math.min(90, large / (span + large) * 100)) : 100;
      const at = span ? Math.max(0, Math.min(1, (barNum(el, 'val', 0) - mn) / (mx - mn))) : 0;
      const horiz = el.classList.contains('horiz');
      th.style[horiz ? 'width' : 'height'] = size + '%';
      th.style[horiz ? 'left' : 'top'] = at * (100 - size) + '%';
      el.setAttribute('aria-valuenow', el.dataset.val);
      return { mn, mx, size, horiz };
    }
    function wireBar(el) {
      const track = el.querySelector('.tb-sb-track'), th = el.querySelector('.tb-sb-thumb');
      const off = () => el.getAttribute('aria-disabled') === 'true';
      const put = v => {
        const mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100), before = el.dataset.val;
        el.dataset.val = String(Math.round(Math.max(Math.min(mn, mx), Math.min(Math.max(mn, mx), v))));
        paintBar(el);
        return el.dataset.val !== before;
      };
      const move = v => { if (!off() && put(v) && el.dataset.change) sendEvent(el.dataset.change); };
      const by = (d, k) => move(barNum(el, 'val', 0) + d * (barNum(el, 'max', 100) < barNum(el, 'min', 0) ? -1 : 1) * barNum(el, k, 1));
      el.querySelector('[data-spin="dn"]').addEventListener('click', () => by(-1, 'step'));
      el.querySelector('[data-spin="up"]').addEventListener('click', () => by(1, 'step'));
      track.addEventListener('pointerdown', e => {
        if (off() || e.button) return;
        e.preventDefault();
        el.focus();
        const { horiz } = paintBar(el), r = th.getBoundingClientRect(), p = horiz ? e.clientX : e.clientY;
        const a = horiz ? r.left : r.top, b = horiz ? r.right : r.bottom;
        if (p < a || p > b) { by(p < a ? -1 : 1, 'large'); return; }
        // つまみを引く: 動いているあいだは Scroll、放したら Change
        const start = el.dataset.val, grab = p - a;
        let tm = 0;
        const tell = () => { tm = 0; if (el.dataset.scroll) sendEvent(el.dataset.scroll); };
        const drag = ev => {
          const box = track.getBoundingClientRect(), len = horiz ? box.width : box.height;
          const room = len * (1 - paintBar(el).size / 100), mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100);
          const at = room > 0 ? ((horiz ? ev.clientX - box.left : ev.clientY - box.top) - grab) / room : 0;
          if (put(mn + Math.max(0, Math.min(1, at)) * (mx - mn)) && !tm) tm = setTimeout(tell, 50);
        };
        const drop = () => {
          track.removeEventListener('pointermove', drag);
          th.classList.remove('on');
          if (tm) { clearTimeout(tm); tell(); }
          if (el.dataset.val !== start && el.dataset.change) sendEvent(el.dataset.change);
        };
        th.classList.add('on');
        try { track.setPointerCapture(e.pointerId); } catch (_) { /* 試しの操作 */ }
        track.addEventListener('pointermove', drag);
        track.addEventListener('lostpointercapture', drop, { once: true });
      });
      el.addEventListener('keydown', e => {
        const go = { 37: [-1, 'step'], 38: [-1, 'step'], 39: [1, 'step'], 40: [1, 'step'], 33: [-1, 'large'], 34: [1, 'large'] }[e.keyCode];
        if (e.defaultPrevented || (!go && e.keyCode !== 35 && e.keyCode !== 36)) return;
        e.preventDefault();
        if (go) by(...go); else move(barNum(el, e.keyCode === 36 ? 'min' : 'max', 0));
      });
      paintBar(el);
    }

    function applyProp(el, prop, val) {
      const p = prop.toLowerCase();
      let s = String(val ?? '');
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
        const hide = s === '0' || s.toLowerCase() === 'false';
        if (hide && holds(el)) lost = el;
        el.style.display = hide ? 'none' : '';
        if (!hide) backTo(el);
      } else if (p === 'enabled') {
        const dis = (s === '0' || s.toLowerCase() === 'false');
        if (dis && holds(el)) lost = el;
        el.setAttribute('aria-disabled', dis ? 'true' : 'false');
        if (el.dataset.kind === 'Frame' || el.dataset.kind === 'MultiPage') el.inert = dis;   // 中の部品が自分で持つ「使えない」は、そのまま残す
        else {
          el.disabled = dis;
          if (el.dataset.kind === 'ListBox' || el.dataset.kind === 'SpinButton') el.tabIndex = dis ? -1 : 0;
          el.querySelectorAll('input,button,select,textarea').forEach(x => { x.disabled = dis; });
        }
        el.style.pointerEvents = dis ? 'none' : '';
        el.style.opacity = dis ? '0.55' : '';
        if (!dis) backTo(el);
      } else if (p === 'locked') {
        const lk = isOn(s);
        el.dataset.locked = lk ? '1' : '';
        if ('readOnly' in el) el.readOnly = lk;
        const inp = el.querySelector('.tb-cmb-inp'); if (inp) inp.readOnly = lk;
      } else if (p === 'backcolor') {
        if (s === '#f0f0f0' && (document.body.dataset.theme || 'standard') !== 'standard') s = '';
        s = toneOf(el, true, s);
        el.style.background = s || '';
        el.dataset.dynBg = s ? '1' : '';
        if (s && el.dataset.dynFg === '1' && el.dataset.fgRaw) el.style.color = el.dataset.fgRaw;
        if (s && (el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton' || el.dataset.kind === 'Label')) {
          autoContrast(el, s);
        }
      } else if (p === 'forecolor') {
        s = toneOf(el, false, s);
        el.style.color = s || '';
        el.dataset.dynFg = s ? '1' : '';
        el.dataset.fgRaw = s || '';
        if (s && el.dataset.dynBg !== '1' && (el.dataset.kind === 'Label' || el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton' || el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton')) {
          autoFgContrast(el, s);
        }
      } else if (/^__p[ve]\d+$/.test(p)) {
        (el._pg = el._pg || {})[p] = isOn(s);
        showTabs(el);
      } else if (p === 'zorder') {      // 0 = いちばん手前・1 = いちばん奥
        const box = el.parentElement;
        box._z = (box._z || Array.from(box.children).filter(x => x.dataset?.ctl)).filter(x => x !== el);
        if (s === '1') box._z.unshift(el); else box._z.push(el);
        box._z.forEach((x, i) => { x.style.zIndex = String(i + 1); });
      } else if (p === 'default' || p === 'cancel') {
        document.querySelectorAll('[data-' + p + '="1"]').forEach(x => { if (isOn(s) || x === el) delete x.dataset[p]; });
        if (isOn(s)) el.dataset[p] = '1';
      } else if (p === 'maxlength') {
        const t = innerOf(el), n = parseInt(s, 10) || 0;
        if (n > 0) t.maxLength = n; else t.removeAttribute('maxlength');
      } else if (p === 'controltiptext') {
        el.title = s;
      } else if (p === 'tabstop') {
        el.dataset.nostop = isOn(s) ? '' : '1';
      } else if (p === 'listrows') {
        el.dataset.rows = s;
      } else if (p === 'topindex') {
        const r = el.querySelectorAll('.tb-lb-row')[parseInt(s, 10) || 0];
        if (r && r.offsetHeight) el.scrollTop = r.offsetTop - findH(el);
      } else if (p === 'textalign') {
        const a = { 1: 'left', 2: 'center', 3: 'right' }[s] || 'left';
        innerOf(el).style.textAlign = a;
        if (getComputedStyle(el).display === 'flex') el.style.justifyContent = { left: 'flex-start', center: 'center', right: 'flex-end' }[a];
      } else if (p === 'font.underline' || p === 'font.strikethrough') {
        el.dataset[p === 'font.underline' ? 'ul' : 'st'] = isOn(s) ? '1' : '';
        el.style.textDecoration = ((el.dataset.ul ? 'underline ' : '') + (el.dataset.st ? 'line-through' : '')).trim() || 'none';
      } else if (p === 'passwordchar') {
        const t = el.tagName === 'INPUT' ? el : el.querySelector('input');
        if (t) t.type = s ? 'password' : 'text';
      } else if (p === 'min' || p === 'max' || p === 'smallchange' || p === 'largechange') {
        el.dataset[{ smallchange: 'step', largechange: 'large' }[p] || p] = s;
        if (el.dataset.kind === 'ScrollBar') paintBar(el);
      } else if (p === 'columnwidths' || p === 'columncount') {
        if (p === 'columncount') el.dataset.colcount = s;
        else {
          const unit = { px: 1, cm: 96 / 2.54, mm: 96 / 25.4, in: 96 };
          el.dataset.colwidths = s.split(/[;,]/).map(x => {
            const m = /^\s*(-?[\d.]+)\s*(\D*?)\s*$/.exec(x);
            return m ? Math.round(parseFloat(m[1]) * (unit[m[2].toLowerCase()] || 4 / 3)) : '';
          }).join(',');
        }
        if (el._items) (el.dataset.kind === 'ListBox' ? renderListBox : renderComboList)(el, el._items);
      } else if (p === 'picture') {
        const from = s[0] === '@' ? document.querySelector('[data-ctl="' + CSS.escape(s.slice(1)) + '"] > .tb-pic') : null;
        const pic = picOf(el);
        if (!('first' in pic.dataset)) pic.dataset.first = pic.style.backgroundImage;
        pic.style.backgroundImage = from ? (from.dataset.first ?? from.style.backgroundImage) : s ? 'url("' + s + '")' : 'none';
        if (/px/.test(pic.style.backgroundSize)) pic.style.backgroundSize = 'auto';
      } else if (p === 'picturesizemode') {
        picOf(el).style.backgroundSize = { 1: '100% 100%', 3: 'contain' }[s] || 'auto';
      } else if (p === 'picturealignment') {
        picOf(el).style.backgroundPosition = ['left top', 'right top', 'center', 'left bottom', 'right bottom'][s] || 'center';
      } else if (p === 'font.bold') {
        el.style.fontWeight = isOn(s) ? '700' : '400';
      } else if (p === 'font.italic') {
        el.style.fontStyle = isOn(s) ? 'italic' : 'normal';
      } else if (p === 'font.size') {
        const n = parseFloat(s); if (n > 0) { el.style.fontSize = Math.round(n * 4 / 3) + 'px'; if (fontBase.has(el)) fontBase.set(el, Math.round(n * 4 / 3)); }
      } else if (p === 'font.name') {
        if (s) el.style.fontFamily = s;
      } else if (p === 'left' || p === 'top' || p === 'width' || p === 'height') {
        const n = parseFloat(s);
        if (!Number.isNaN(n)) {
          const padPx = (p === 'left' || p === 'top') && el.parentElement && el.parentElement.classList.contains('tb-form')
            ? (parseInt(document.body.dataset.pad || '0', 10) || 0) : 0;
          el.style[p] = (Math.round(n * 4 / 3) + padPx) + 'px';
          if (el._items && el.dataset.kind === 'ListBox') placeFind(el);
        }
      }
    }

    // 字を打つ所（コンボは中の入力欄・チェックは中の印）
    function innerOf(el) {
      if (cmbInput(el)) return cmbInput(el);
      if (el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton') return el.querySelector('input') || el;
      return el;
    }

    // KeyPress を VBA が見終わった字を入れる（KeyAscii を 0 にしたら入れない・別の字に替えたらその字）
    function putKey(el, code) {
      const f = el && innerOf(el);
      if (!f || !code || f.readOnly || f.disabled || !('value' in f)) return;
      let ch = String.fromCharCode(code < 0 ? code + 65536 : code);
      if (code === 13 || code === 10) {
        if (f.tagName !== 'TEXTAREA') return;
        ch = '\n';
      } else if (code > 0 && code < 32) return;
      // 人が打ったのと同じ扱いにする（元に戻す・文字数の上限・欄を離れたときの change が効く）
      if (document.activeElement === f && document.execCommand('insertText', false, ch)) return;
      f.setRangeText(ch, f.selectionStart ?? f.value.length, f.selectionEnd ?? f.value.length, 'end');
      f.dispatchEvent(new Event('input', { bubbles: true }));
    }

    // ---- 印（キー入力の行き先）。順番は元のフォームの TabIndex。表が無い画面（前に作った HTML）は、ブラウザーの順のまま ----
    let info = {};
    try { info = JSON.parse(document.getElementById('tbinfo')?.textContent || '{}'); } catch (_) { /* 表が読めなければ、無いのと同じ */ }
    let heldKey = null;   // VBA が見終わるまで止めているキー
    // VBA が KeyCode を消さなかったキーの、普段の働き
    function letKey(h, code) {
      if (h.code !== code || !h.el.isConnected) return;
      const f = innerOf(h.el), area = f.tagName === 'TEXTAREA';
      if (code === 13 && h.ctrl && !area) return;      // 一行の欄の Ctrl+Enter は、UserForm でも何も起きない
      if (code === 13) {
        if (area) { if (!f.readOnly) { f.focus(); document.execCommand('insertText', false, '\n'); } return; }
        pressEnter(f);
      } else if (code === 9 && info.tab) step(h.shift ? -1 : 1, h.el);
      else if ((code === 38 || code === 40) && info.tab && f.tagName === 'INPUT' && h.el.dataset.kind === 'TextBox') step(code === 38 ? -1 : 1, h.el);
    }
    let lost = null;   // 使えなくなった・隠れたために印を失った部品。また使えるようになったら戻す
    const holds = el => el.contains(document.activeElement) && document.activeElement !== document.body;
    const noFocus = () => !document.activeElement || document.activeElement === document.body || document.activeElement === document.documentElement;
    const backTo = el => { if (lost === el) { lost = null; if (noFocus()) focusCtl(el, true); } };
    const isTabs = el => el.dataset.kind === 'MultiPage' || el.dataset.kind === 'TabStrip';
    const isType = el => el.dataset.kind === 'TextBox' || !!cmbInput(el);
    const canStop = el => !!el && !isOff(el) && el.getClientRects().length > 0 && !el.closest('[inert]');
    function focusCtl(el, all) {
      const f = isTabs(el) ? el.querySelector(el.dataset.kind === 'TabStrip' ? ':scope > .tb-ts-bar > .active' : ':scope > .tb-mp-tabs > .active') : innerOf(el);
      if (!f) return false;
      f.focus();
      if (!el.contains(document.activeElement)) return false;
      if (isType(el)) { if (all) f.select(); else f.setSelectionRange(f.value.length, f.value.length); }
      return true;
    }
    function step(d, from, first) {
      const all = (info.tab || []).map(byName), n = all.length, no = new Set(info.nostop || []);
      let at = all.indexOf(from ?? curCtl);
      if (at < 0 && d < 0) at = 0;
      for (let k = 0; k < n; k++) {
        at = (at + d + n) % n;
        const el = all[at];
        if (!canStop(el) || (el.dataset.nostop ?? (no.has(el.dataset.ctl) ? '1' : '')) === '1') continue;
        if (['Label', 'Image', 'Frame'].includes(el.dataset.kind)) continue;
        if (focusCtl(el, !first)) return true;
      }
      return false;
    }
    function turnPage(el, d) {
      const strip = el.dataset.kind === 'TabStrip', tabs = Array.from(el.querySelectorAll(strip ? ':scope > .tb-ts-bar > *' : ':scope > .tb-mp-tabs > *')), n = tabs.length;
      if (n < 2) return;
      let at = parseInt(el.dataset.page ?? '0', 10) || 0;
      const was = at;
      do { at = (at + d + n) % n; } while (at !== was && (tabs[at].disabled || !tabs[at].getClientRects().length));
      if (at === was) return;
      const onTab = tabs.includes(document.activeElement);
      (strip ? setTabStrip : setMultiPage)(el, at);
      if (onTab || noFocus() || !canStop(document.activeElement.closest('[data-ctl]'))) tabs[at].focus();
      if (el.dataset.change) sendEvent(el.dataset.change);
    }
    // 矢印キー: その向きのいちばん近いボタンへ。その向きに無ければ、順番の前後へ（UserForm と同じ）
    const isBtn = el => el.dataset.kind === 'CommandButton' || el.dataset.kind === 'ToggleButton';
    function arrowBtn(on, code) {
      const flat = code === 37 || code === 39, d = code === 37 || code === 38 ? -1 : 1, a = on.getBoundingClientRect(), no = new Set(info.nostop || []);
      let best = null, far = Infinity;
      for (const el of info.tab.map(byName)) {
        if (!el || el === on || !isBtn(el) || !canStop(el) || el.parentElement !== on.parentElement || (el.dataset.nostop ?? (no.has(el.dataset.ctl) ? '1' : '')) === '1') continue;
        const b = el.getBoundingClientRect();
        const go = d * (flat ? b.left + b.right - a.left - a.right : b.top + b.bottom - a.top - a.bottom) / 2;
        const lap = flat ? Math.min(a.bottom, b.bottom) - Math.max(a.top, b.top) : Math.min(a.right, b.right) - Math.max(a.left, b.left);
        if (go > 3 && lap > 3 && go < far) { far = go; best = el; }
      }
      if (best) focusCtl(best, true); else step(d, on);
    }
    if (info.tab) {
      document.addEventListener('keydown', e => {
        if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
        const on = document.activeElement?.closest?.('[data-ctl]');
        if (e.key === 'Tab' && !e.altKey) {
          e.preventDefault();
          closeCmbPop();
          if (e.ctrlKey) {
            const mp = on && (isTabs(on) ? on : on.closest('[data-kind="MultiPage"]'));
            if (mp) turnPage(mp, e.shiftKey ? -1 : 1);
          } else step(e.shiftKey ? -1 : 1);
          return;
        }
        if (e.ctrlKey || e.altKey || !on) return;
        if (isTabs(on) && (e.keyCode === 37 || e.keyCode === 39)) { e.preventDefault(); turnPage(on, e.keyCode === 37 ? -1 : 1); }
        else if (on.tagName === 'INPUT' && on.dataset.kind === 'TextBox' && !e.shiftKey && (e.keyCode === 38 || e.keyCode === 40)) { e.preventDefault(); step(e.keyCode === 38 ? -1 : 1, on); }
        else if (isBtn(on) && !e.shiftKey && e.keyCode >= 37 && e.keyCode <= 40) { e.preventDefault(); arrowBtn(on, e.keyCode); }
      });
      // 開いたとき、印がどこにも無ければ最初の部品へ（字の欄は全部を選ばず、末尾にカーソル）
      const begin = () => { if (noFocus()) step(1, null, true); };
      window.addEventListener('focus', () => setTimeout(begin, 0), { once: true });
    }
    // 複数行の欄の Ctrl+Enter は改行
    document.addEventListener('keydown', e => {
      if (e.key === 'Enter' && e.ctrlKey && !e.defaultPrevented && e.target.tagName === 'TEXTAREA' && !e.target.readOnly) { e.preventDefault(); document.execCommand('insertText', false, '\n'); }
    });
    // Alt+字: ボタンは押す、チェックは切り替え、見出しは次の部品へ
    for (const el of document.querySelectorAll('[accesskey]')) { el.dataset.accel = el.getAttribute('accesskey'); el.removeAttribute('accesskey'); }
    document.addEventListener('keydown', e => {
      if (!e.altKey || e.ctrlKey || e.key.length !== 1 || e.repeat) return;
      const el = Array.from(document.querySelectorAll('[data-accel]')).find(x => x.dataset.accel.toUpperCase() === e.key.toUpperCase() && canStop(x));
      if (!el) return;
      e.preventDefault();
      if (el.dataset.kind === 'Label' || el.dataset.kind === 'Frame') { step(1, el); return; }
      focusCtl(el, true);
      if (['CommandButton', 'ToggleButton', 'CheckBox', 'OptionButton'].includes(el.dataset.kind)) innerOf(el).click();
    });
    for (const [k, v] of Object.entries(info.tip || {})) { const el = byName(k); if (el) el.title = v; }
    // マウスが乗ったら印の入る字の欄（元の MouseMove が SetFocus だけだった物）
    for (const k of info.hover || []) { const el = byName(k); if (el) el.addEventListener('mouseenter', () => { if (!isOff(el) && document.hasFocus()) innerOf(el).focus(); }); }
    // 印の入らない所（地・ラベル・枠）を押しても、いまの印は動かない
    document.addEventListener('mousedown', e => {
      if (e.defaultPrevented || !e.target.closest || e.target.closest('input, textarea, select, button, [tabindex], .tb-cmb-pop, #tbband, .tbedge')) return;
      const el = e.target.closest('[data-ctl]');
      e.preventDefault();
      if (el && (el.dataset.kind === 'CheckBox' || el.dataset.kind === 'OptionButton') && !isOff(el)) innerOf(el).focus();
    });

    // Enter / Exit は、別の部品へ移ったときだけ（窓を替えた・何も無い所を押した、では起きない＝UserForm と同じ）
    let curCtl = null;
    function fireUpdate(el) {
      if (el.dataset.beforeupdate) sendEvent(el.dataset.beforeupdate);
      if (el.dataset.afterupdate) sendEvent(el.dataset.afterupdate);
    }
    document.addEventListener('focusin', e => {
      const to = e.target && e.target.closest ? e.target.closest('[data-ctl]') : null;
      if (!to || to === curCtl) return;
      const from = curCtl;
      curCtl = to;
      if (from) {
        if (from._dirty) { from._dirty = false; fireUpdate(from); }
        if (from.dataset.exit) sendEvent(from.dataset.exit);
      }
      lost = null;
      if (to.dataset.enter) sendEvent(to.dataset.enter);
      const ime = (info.ime || {})[to.dataset.ctl];
      if (ime) post('TURBO:' + nonce + ':IME\t' + ime);
    });

    // Exit・BeforeUpdate で Cancel = True ＝その欄に留まる
    function stayAt(el, redo) {
      if (!el) return;
      curCtl = el;
      el._dirty = redo;
      const f = innerOf(el);
      f.focus();
      if (typeof f.select === 'function' && el.dataset.kind !== 'CheckBox' && el.dataset.kind !== 'OptionButton') f.select();
    }

    // 性質（名前.Caption など）と、一覧の選び（名前.__idx・名前.__sel）
    function setProp(el, prop, v) {
      const isList = el.dataset.kind === 'ListBox';
      if (prop === '__sel') {
        if (!multiOf(el)) return;
        el._sel = new Set(String(v ?? '').split(',').filter(x => x !== '').map(Number));
        updateListBoxVal(el, parseInt(el.dataset.idx ?? '-1', 10));
      } else if (prop === '__idx') {
        const n = parseInt(v, 10), idx = Number.isNaN(n) ? -1 : n;
        if (isList) {
          if (idx >= 0 && !seen(el, idx) && String(idx) !== el.dataset.idx) { el._extra = idx; runFind(el); }   // VBA が選んだ行は、絞り込み中でも見せる
          updateListBoxVal(el, idx);
        }
        else if (el.tagName === 'SELECT') el.selectedIndex = idx;
        else if (el.dataset.kind === 'ComboBox') {
          el.dataset.idx = String(idx);
          const items = el._items || [], inp = cmbInput(el);
          if (idx >= 0 && idx < items.length) showItem(el, items[idx]);
          else if (inp) inp.value = '';
        }
      } else {
        applyProp(el, prop, v);
      }
    }

    function setValue(el, kind, v, name) {
      const sv = String(v ?? '');
      if (!el) {                                  // 名前がオプションボタンの組
        const grp = '[data-kind="OptionButton"][data-group="' + CSS.escape(name) + '"]';
        if (sv === '') document.querySelectorAll(grp + ' input').forEach(r => { r.checked = false; });
        const opt = sv === '' ? null : document.querySelector(grp + '[data-ctl="' + CSS.escape(sv) + '"] input');
        if (opt) opt.checked = true;
        markOptions();
      } else if (kind === 'TextBox' || (kind === 'ComboBox' && el.tagName === 'SELECT')) {
        if (el.value !== sv.replace(/\r\n?/g, '\n')) el.value = sv;      // 同じ字なら触らない（カーソルが末尾へ飛ぶ）
      } else if (kind === 'ComboBox') {
        const inp = cmbInput(el);
        const at = (el._items || []).findIndex(x => firstCol(x) === sv);
        if (at >= 0) showItem(el, el._items[at]);
        else if (inp) inp.value = sv;
        el.dataset.idx = String(at);
      } else if (kind === 'ToggleButton') {
        el.setAttribute('aria-pressed', isOn(v) ? 'true' : 'false');
      } else if (kind === 'MultiPage') {
        setMultiPage(el, v);
      } else if (kind === 'TabStrip') {
        setTabStrip(el, v);
      } else if (kind === 'SpinButton' || kind === 'ScrollBar') {
        el.dataset.val = String(v ?? '0');
        if (kind === 'ScrollBar') paintBar(el);
      }
    }

    // 選択ボタン: 外れた側の Change を先に出すために、いま付いている印を控えておく
    const markOptions = () => { for (const x of document.querySelectorAll('[data-kind="OptionButton"]')) x._on = !!x.querySelector('input')?.checked; };
    markOptions();
    // ダブルクリックの 2 回目の Click は、DblClick の受け手がある部品では出さない
    const second = (el, e) => !!el.dataset.dbl && e.detail > 0 && e.detail % 2 === 0;

    // Esc は、絞り込み中なら欄を空にするだけ（VBA の KeyDown や Cancel のボタンより先に見る）
    document.addEventListener('keydown', e => {
      if (e.key !== 'Escape' || e.isComposing || e.keyCode === 229 || activeCmb || !dropFind()) return;
      e.preventDefault();
      e.stopImmediatePropagation();
    }, true);

    // イベント配線
    const formEl = document.querySelector('.tb-form');
    if (formEl && formEl.dataset.dbl) {
      formEl.addEventListener('dblclick', e => {
        if (e.target === formEl) sendEvent(formEl.dataset.dbl);
      });
    }
    if (formEl && formEl.dataset.click) {
      formEl.addEventListener('click', e => {
        if (e.target === formEl) sendEvent(formEl.dataset.click);
      });
    }
    if (formEl && formEl.dataset.formkey) {
      // UserForm_KeyDown は、どの部品にも印が無いときだけ（UserForm と同じ）。Esc は VBA が KeyCode を消さなければ __esc が返る
      document.addEventListener('keydown', e => {
        if (e.isComposing || e.keyCode === 229 || (document.activeElement && document.activeElement.closest('[data-ctl]'))) return;
        if (e.key === 'Escape') e.stopImmediatePropagation();
        sendEvent(formEl.dataset.formkey, { __key: e.keyCode, __shift: shiftOf(e) });
      });
    }
    for (const el of document.querySelectorAll('[data-ctl]')) {
      const kind = el.dataset.kind;
      if (kind === 'CommandButton') {
        el.addEventListener('click', e => { if (el.dataset.click && !second(el, e)) sendEvent(el.dataset.click); });
        if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));
      } else if (kind === 'ToggleButton') {
        el.addEventListener('click', () => {
          if (isLocked(el)) return;
          const cur = el.getAttribute('aria-pressed') === 'true';
          el.setAttribute('aria-pressed', cur ? 'false' : 'true');
          if (el.dataset.change) sendEvent(el.dataset.change);
          if (el.dataset.click) sendEvent(el.dataset.click);
          fireUpdate(el);
        });
        if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));
      } else if (kind === 'TextBox') {
        typing(el, el, () => { el._dirty = true; });
      } else if (kind === 'ComboBox') {
        if (el.tagName === 'SELECT') {
          for (const t of ['mousedown', 'keydown']) el.addEventListener(t, e => { if (isLocked(el) && e.key !== 'Tab') e.preventDefault(); });
          el.addEventListener('change', () => { el._dirty = true; });
          if (el.dataset.change) el.addEventListener('change', () => sendEvent(el.dataset.change));
          if (el.dataset.click && el.dataset.click !== el.dataset.change) el.addEventListener('change', () => sendEvent(el.dataset.click));
        } else {
          const inp = cmbInput(el);
          const btn = el.querySelector('.tb-cmb-arrow');
          if (inp) typing(el, inp, () => {
            const at = (el._items || []).findIndex(x => shownCol(el, x) === inp.value);
            if (at >= 0) showItem(el, el._items[at]);
            el.dataset.idx = String(at);
            el._dirty = true;
          });
          if (btn) {
            btn.addEventListener('mousedown', e => { e.preventDefault(); inp?.focus(); });
            btn.addEventListener('click', () => dropCombo(el));
          }
        }
      } else if (kind === 'CheckBox' || kind === 'OptionButton') {
        const inp = el.querySelector('input');
        if (inp) {
          inp.addEventListener('click', e => { if (isLocked(el)) e.preventDefault(); });
          inp.addEventListener('change', () => {
            if (kind === 'OptionButton') {
              const was = Array.from(document.querySelectorAll('[data-kind="OptionButton"]')).filter(x => x._on && !x.querySelector('input').checked);
              markOptions();
              for (const x of was) if (x.dataset.change) sendEvent(x.dataset.change);
            }
            if (el.dataset.change) sendEvent(el.dataset.change);
            if (el.dataset.click) sendEvent(el.dataset.click);
            fireUpdate(el);
          });
          if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));
        }
      } else if (kind === 'ScrollBar') {
        wireBar(el);
      } else if (kind === 'Label' || kind === 'Image') {
        if (el.dataset.click) el.addEventListener('click', e => { if (!second(el, e)) sendEvent(el.dataset.click); });
        if (el.dataset.dbl) el.addEventListener('dblclick', () => sendEvent(el.dataset.dbl));
      } else if (kind === 'Frame') {
        const own = e => e.target === el || e.target.classList.contains('tb-frm-cap') || e.target.classList.contains('tb-frm-body');
        if (el.dataset.click) el.addEventListener('click', e => { if (own(e) && !second(el, e)) sendEvent(el.dataset.click); });
        if (el.dataset.dbl) el.addEventListener('dblclick', e => { if (own(e)) sendEvent(el.dataset.dbl); });
        if (el.getAttribute('aria-disabled') === 'true') el.inert = true;
      } else if (kind === 'ListBox') {
        wireList(el);
      } else if (kind === 'MultiPage') {
        el.querySelectorAll(':scope > .tb-mp-tabs > .tb-mp-tab').forEach((t, i) => wireTab(el, t, i, setMultiPage));
        if (el.dataset.dbl) el.querySelector(':scope > .tb-mp-tabs')?.addEventListener('dblclick', () => sendEvent(el.dataset.dbl, { __index: el.dataset.page }));
      } else if (kind === 'TabStrip') {
        el.querySelectorAll(':scope > .tb-ts-bar > .tb-ts-tab').forEach((t, i) => wireTab(el, t, i, setTabStrip));
        if (el.dataset.dbl) el.querySelector(':scope > .tb-ts-bar')?.addEventListener('dblclick', () => sendEvent(el.dataset.dbl, { __index: el.dataset.page }));
      } else if (kind === 'SpinButton') {
        const up = el.querySelector('[data-spin="up"]');
        const dn = el.querySelector('[data-spin="dn"]');
        const spin = (d, quiet, to) => {
          const mn = barNum(el, 'min', 0), mx = barNum(el, 'max', 100), sc = barNum(el, 'step', 1) || 1, cur = barNum(el, 'val', 0);
          const v = Math.max(Math.min(mn, mx), Math.min(Math.max(mn, mx), to ?? cur + d * (mx < mn ? -sc : sc)));
          el.dataset.val = String(v);
          let sent;
          if (el.dataset.change && v !== cur) sent = sendEvent(el.dataset.change);   // 端では SpinUp・SpinDown だけ
          const ev = d > 0 ? el.dataset.spinup : el.dataset.spindown;
          return !quiet && ev ? sendEvent(ev) : sent;
        };
        let held = 0;
        for (const [b, d] of [[up, 1], [dn, -1]]) {
          if (!b) continue;
          b.addEventListener('click', e => { if (!e.isTrusted) spin(d); });
          b.addEventListener('mousedown', async e => {      // 押している間、くり返す。前の出来事を VBA が受け取るまで次を出さない
            if (e.button || isOff(el)) return;
            e.preventDefault();
            el.focus();
            const me = ++held;
            await spin(d);
            for (let ms = 250; await new Promise(r => setTimeout(r, ms)), held === me; ms = 50) await spin(d);
          });
        }
        window.addEventListener('mouseup', () => { held++; });
        window.addEventListener('blur', () => { held++; });
        if (!isOff(el)) el.tabIndex = 0;
        el.addEventListener('keydown', e => {
          const wide = el.offsetWidth > el.offsetHeight;
          const d = (wide ? { 39: 1, 40: 1, 37: -1, 38: -1 } : { 38: 1, 37: 1, 40: -1, 39: -1 })[e.keyCode], q = { 33: 1, 34: -1 }[e.keyCode];
          if (e.defaultPrevented || isOff(el) || (!d && !q && e.keyCode !== 35 && e.keyCode !== 36)) return;
          e.preventDefault();
          if (d) spin(d); else if (q) spin(q, true); else spin(0, true, barNum(el, e.keyCode === 35 ? 'min' : 'max', 0));
        });
      }

      // KeyDown / KeyPress
      const keyTarget = cmbInput(el) || el;
      if (el.dataset.keydown) {
        // '13,27' のほか、'13+2'（Ctrl と一緒のときだけ）の形がある。修飾キー: 1=Shift 2=Ctrl 4=Alt
        const keys = el.dataset.keydown === '*' ? null : el.dataset.keydown.split(',').map(s => s.split('+').map(Number));
        const want = keys && { includes: (code, sh) => keys.some(([k, m]) => k === code && (!m || (sh & m) === m)) };
        keyTarget.addEventListener('keydown', e => {
          if (e.isComposing || e.keyCode === 229) return;
          if (el.disabled || el.getAttribute('aria-disabled') === 'true') return;
          const sh = shiftOf(e);
          if (kind === 'ListBox' && (e.keyCode === 38 || e.keyCode === 40)) {
            e.preventDefault();
            e.stopPropagation();
            const arrowMode = (want && !want.includes(e.keyCode, sh)) ? 'nav_only' : (el.dataset.keydownArrow || 'nav_only');
            const cur = parseInt(el.dataset.idx ?? '-1', 10);
            if (arrowMode === 'custom_with_move') {
              sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });
              return;
            }
            const nxt = listTo(el, e.keyCode, cur);
            if (nxt >= 0 && nxt !== cur) selectListBox(el, nxt, arrowMode === 'nav_only', e);
            if (arrowMode === 'custom_no_move') {
              sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });
            }
            return;
          }
          if (kind === 'ListBox' && (!want || !want.includes(e.keyCode, sh)) && e.keyCode >= 33 && e.keyCode <= 36) {
            const cur = parseInt(el.dataset.idx ?? '-1', 10);
            const nxt = listTo(el, e.keyCode, cur);
            if (nxt >= 0) {
              e.preventDefault();
              e.stopPropagation();
              if (nxt !== cur) selectListBox(el, nxt, true, e);
            }
            return;
          }
          if (want && !want.includes(e.keyCode, sh)) return;
          if (want && (!el.dataset.keypass || e.keyCode === 27)) {      // Esc は VBA の返事（__esc）で Cancel のボタンへ回る
            e.preventDefault();
            e.stopPropagation();
            heldKey = { el, code: e.keyCode, ctrl: e.ctrlKey, shift: e.shiftKey };
          }
          sendEvent(el.dataset.keydownev, { __key: e.keyCode, __shift: sh });
        });
      } else if (kind === 'ListBox') {
        el.addEventListener('keydown', e => {
          if (el.disabled || el.getAttribute('aria-disabled') === 'true') return;
          if (![33, 34, 35, 36, 38, 40].includes(e.keyCode)) return;
          e.preventDefault();
          const to = listTo(el, e.keyCode, parseInt(el.dataset.idx ?? '-1', 10));
          if (to >= 0) selectListBox(el, to, true, e);
        });
      }
      if (kind === 'ListBox' && multiOf(el)) {
        el.addEventListener('keydown', e => {      // Space で付け外し
          const cur = parseInt(el.dataset.idx ?? '-1', 10);
          if (e.keyCode !== 32 || cur < 0 || el.getAttribute('aria-disabled') === 'true') return;
          e.preventDefault();
          pickMulti(el, cur, { ctrlKey: true }, true);
        });
      }
      if (cmbInput(el)) keyTarget.addEventListener('keydown', e => comboKey(el, e));
      if (el.dataset.keypress) {
        const typed = kind === 'TextBox' || !!cmbInput(el);
        keyTarget.addEventListener('keypress', e => {
          if (e.isComposing || e.ctrlKey || e.altKey) return;
          // 字は VBA が KeyAscii を見終わってから putKey が入れる
          if (typed || kind === 'ListBox') e.preventDefault();
          const code = e.charCode || e.keyCode;
          sendEvent(el.dataset.keypressev, { __key: code > 32767 ? code - 65536 : code });
        });
      }
      if (el.dataset.keyup) keyTarget.addEventListener('keyup', e => { if (!e.isComposing && e.keyCode !== 229) sendEvent(el.dataset.keyup, { __key: e.keyCode, __shift: shiftOf(e) }); });
      if (el.dataset.rclick && kind !== 'ListBox') {
        el.addEventListener('contextmenu', e => {
          e.preventDefault();
          sendEvent(el.dataset.rclick, mouseInfo(el, e, 2));
        });
      }
      for (const t of ['mouseup', 'mousedown']) {
        if (el.dataset[t] && !(kind === 'ListBox' && t === 'mousedown')) el.addEventListener(t, e => { if (t === 'mousedown' && e.button !== 1 && canStop(el) && !['Label', 'Image', 'Frame', 'MultiPage', 'TabStrip'].includes(kind)) innerOf(el).focus(); sendEvent(el.dataset[t], { ...mouseInfo(el, e, e.button === 2 ? 2 : (e.button === 1 ? 4 : 1)), __index: el.dataset.page ?? '' }); });
      }
    }

    if (document.body.dataset.sync) {
      let syncTm;
      const sync = () => { clearTimeout(syncTm); syncTm = setTimeout(() => _postEventNow('__sync'), 200); };
      for (const t of ['input', 'change', 'click', 'keyup']) document.addEventListener(t, sync, true);
    }

    function audit(out) {
      const isVis = (el) => {
        let cur = el;
        while (cur && cur !== document.body) {
          const cs = getComputedStyle(cur);
          if (cs.display === 'none' || cs.visibility === 'hidden') return false;
          cur = cur.parentElement;
        }
        return true;
      };
      const dim = (el, name) => { const ratio = lowContrast(el); if (ratio) out.low_contrast.push({ name, ratio }); };
      const byParent = new Map();
      const btns = [];
      const accels = new Map();

      for (const el of document.querySelectorAll('.tb-form > [data-ctl]')) {
        if (!isVis(el)) continue;
        if (el.dataset.kind === 'Label' && !el.textContent.trim()) continue;
        const r = el.getBoundingClientRect();
        if (r.width <= 0 || r.height <= 0) continue;
        out.clipped.push(...outside(el, r, el.dataset.ctl));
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
              out.text_clipped.push(cutText(el, el.dataset.ctl));
            }
            if (!el.disabled && el.getAttribute('aria-disabled') !== 'true') dim(el, el.dataset.ctl);
          }
        }
      }

      // タブ見出し・ListBox 選択行のコントラスト監査（白飛び・同色化の自動検出）
      for (const tabEl of document.querySelectorAll('.tb-mp-tab, .tb-ts-tab')) {
        if (!isVis(tabEl)) continue;
        const txt = (tabEl.textContent || '').trim();
        if (!txt) continue;
        dim(tabEl, (tabEl.closest('[data-ctl]')?.dataset.ctl ?? 'tab') + ':' + txt);
      }
      for (const selRow of document.querySelectorAll('.tb-lb-row.sel')) {
        if (isVis(selRow)) dim(selRow, (selRow.closest('[data-ctl]')?.dataset.ctl ?? 'list') + ':selected');
      }

      const OVERLAP_EPS = 3;
      for (const items of byParent.values()) {
        for (let i = 0; i < items.length; i++) {
          for (let j = i + 1; j < items.length; j++) {
            const a = items[i], b = items[j];
            const ox = Math.min(a.r.right, b.r.right) - Math.max(a.r.left, b.r.left);
            const oy = Math.min(a.r.bottom, b.r.bottom) - Math.max(a.r.top, b.r.top);
            if (ox > OVERLAP_EPS && oy > OVERLAP_EPS) {
              out.overlaps.push({ a: a.name, b: b.name, ox: Math.round(ox), oy: Math.round(oy) });
            }
          }
        }
      }

      for (const [k, names] of accels.entries()) {
        if (names.length > 1) out.dup_accel.push({ key: k, names });
      }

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
          out.btn_height_mismatch.push({ heights: hs, names: bs.map(x => x.name) });
        }
      }
    }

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
    // 開いた窓が前に出るとき、WebView2 は欄の字を全部選ぶ。コードで決めたカーソルの位置（SelStart）があれば、そこへ戻す
    let caretAt = null;
    window.addEventListener('focus', () => setTimeout(() => { if (caretAt && document.activeElement === caretAt.f) caretAt.f.setSelectionRange(caretAt.a, caretAt.b); caretAt = null; }, 0), { once: true });
    return {
      setTabs: renderTabs, setProp, setValue, audit, recolor: applyProp,
      setList(el, v) {
        if (el.dataset.kind === 'ListBox') renderListBox(el, v);
        else if (el.dataset.kind === 'ComboBox') renderComboList(el, v);
      },
      closePop() {
        const was = !!activeCmb;
        if (was) closeCmbPop();
        return was || dropFind();
      },
      focus(el) { focusCtl(el, true); },
      toBtn(b) { if (info.tab) b.focus(); },
      passEnter: b => !!b.closest('[data-kind="ToggleButton"], .tb-mp-tabs, .tb-ts-bar, .tb-cmb-edit'),
      enterNext(f) {
        const on = f?.closest?.('[data-ctl]');
        if (!on || !info.tab) return false;
        if ((on.tagName === 'INPUT' && on.dataset.kind === 'TextBox') || cmbInput(on)) step(1, on);
        return on.dataset.kind !== 'CommandButton' && (isType(on) || !on.dataset.keypress);      // KeyPress の受け手がある一覧などは、Enter も VBA へ渡す
      },
      beforeFocus(patch) {
        if (patch.__keyctl) putKey(byName(String(patch.__keyctl)), parseInt(patch.__keyascii ?? '0', 10) || 0);
        if (patch.__stay) stayAt(byName(String(patch.__stay)), String(patch.__redo ?? '') === '1');
      },
      afterApply(patch) {
        const el = patch.__sel && byName(String(patch.__sel)), f = el && (cmbInput(el) || el);
        if (f && typeof f.setSelectionRange === 'function') {
          const st = parseInt(patch.__selstart ?? '0', 10) || 0;
          const en = st + (parseInt(patch.__sellength ?? '0', 10) || 0);
          f.setSelectionRange(st, en);
          caretAt = { f, a: st, b: en };
        }
        const dc = patch.__drop && byName(String(patch.__drop));
        if (dc) { focusCtl(dc, true); if (dc.tagName === 'SELECT') { try { dc.showPicker(); } catch (_) { /* 押した直後でなければ、開けない */ } } else if (activeCmb !== dc) openCmbPop(dc); }
        if (String(patch.__esc ?? '') === '1') pressCancel();
        if (patch.__keyleft && heldKey) { const h = heldKey; heldKey = null; letKey(h, parseInt(patch.__keyleft, 10)); }
      },
    };
  }

  // ---- 設計図・表から直接作った画面 ----
  function builtScreen() {
    function ctlValue(el) {
      return el.dataset.kind === 'OptionGroup' ? (el.querySelector('input:checked')?.value ?? '') : (el.value ?? '');
    }
    function focusCtl(el) {
      (el.dataset.kind === 'OptionGroup' || el.dataset.kind === 'CheckBox' ? el.querySelector('input:checked') || el.querySelector('input') || el : el).focus();
    }

    // 数・日付の欄: 打った字をそろえる（全角・桁区切り・20260401）。読めない字は変えずに知らせる
    function dateParts(s) {
      const t = s.normalize('NFKC').trim();
      const m = t.match(/^(\d{4})(\d{2})(\d{2})$/) || t.match(/^(\d{4})[-\/.年](\d{1,2})[-\/.月](\d{1,2})日?$/);
      return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : null;
    }
    const realDate = p => { const d = new Date(p[0], p[1] - 1, p[2]); return p[0] >= 1900 && d.getMonth() === p[1] - 1 && d.getDate() === p[2]; };
    const plainNumber = s => s.normalize('NFKC').trim().replace(/^¥/, '').replace(/,/g, '').replace(/^\+/, '');
    function badFormat(el) {
      const s = el.value.trim();
      if (!s || !el.dataset.fmt) return '';
      if (el.dataset.fmt === 'number') return /^-?(\d+\.?\d*|\.\d+)$/.test(plainNumber(s)) ? '' : '数で入れてください';
      const p = dateParts(s);
      return (p ? realDate(p) : /\d|元年/.test(s.normalize('NFKC'))) ? '' : '日付で入れてください（例: 2026/4/1）';
    }
    function tidy(el) {
      if (!el._typed) return false;
      el._typed = false;
      const was = el.value, bad = badFormat(el);
      if (bad) { setFieldError(el.dataset.ctl, bad); return false; }
      if (!was.trim()) return false;
      if (el.dataset.fmt === 'number') el.value = plainNumber(was);
      else { const p = dateParts(was); if (p) el.value = p.join('/'); }
      return el.value !== was;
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
      for (const el of root.querySelectorAll('[data-ctl][data-required="1"], [data-ctl][data-fmt]')) {
        const val = ctlValue(el).trim(), field = el.closest('.tbm-field');
        if (el.disabled || field?.classList.contains('tbm-off') || field?.style.display === 'none') continue;
        if (val && el.value !== el._given && badFormat(el)) {   // VBA が入れたままの字は咎めない
          setFieldError(el.dataset.ctl, badFormat(el));
          if (!firstBad) firstBad = el;
        } else if (!val && el.dataset.required === '1') {
          const lbl = el.dataset.label || el.dataset.ctl;
          setFieldError(el.dataset.ctl, lbl + 'を入力してください');
          if (!firstBad) firstBad = el;
        } else {
          setFieldError(el.dataset.ctl, '');
        }
      }
      if (firstBad) {
        focusCtl(firstBad);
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
        const emp = document.createElement('div');
        emp.className = 'tbm-preview-empty';
        emp.textContent = pv.dataset.empty || '項目を選択してください';
        body.replaceChildren(emp);
        return;
      }
      const cols = String(items[vi].raw).split('\t');
      const hdrs = (lbEl.dataset.columns || '').split('\t').filter(Boolean);
      fillPreview(body, cols.map((v, ci) => [hdrs[ci] || ('項目' + (ci + 1)), v]));
    }

    function fillPreview(body, pairs) {
      body.replaceChildren(...pairs.map(p => {
        const row = document.createElement('div');
        row.className = 'tbm-preview-kv';
        row.innerHTML = '<div class="tbm-preview-k"></div><div class="tbm-preview-v"></div>';
        row.children[0].textContent = String(p[0] ?? '');
        row.children[1].textContent = String(p[1] ?? '');
        return row;
      }));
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

    const asNum = s => /^-?[\d,]+(\.\d+)?%?$/.test(s) ? parseFloat(s.replace(/,/g, '')) : NaN;

    function applyListFilter(el) {
      const all = el._allItems || [];
      const searchEl = document.querySelector('.tbm-search-inp');
      const q = searchEl ? plain(searchEl.value.trim()) : '';
      let view = q ? all.filter(it => (it.plain ??= plain(it.raw)).includes(q)) : all.slice();
      const sCol = el._sortCol;
      const sDir = el._sortDir || 0;
      if (typeof sCol === 'number' && sCol >= 0 && sDir !== 0) {
        view.sort((a, b) => {
          const ca = String(a.raw).split('\t')[sCol] || '';
          const cb = String(b.raw).split('\t')[sCol] || '';
          const na = asNum(ca), nb = asNum(cb);
          const cmp = (isNaN(na) || isNaN(nb)) ? ca.localeCompare(cb, 'ja', { numeric: true }) : na - nb;
          return sDir > 0 ? cmp : -cmp;
        });
      }
      el._viewItems = view;
      el.innerHTML = '';
      const prevOrig = parseInt(el.dataset.idx ?? '-1', 10);
      let selView = view.findIndex(it => it.origIdx === prevOrig);
      const keepSel = el.dataset.keepSel === '1';   // 絞り込みで隠れても、選びを別の行に移さない（右で直している行と食い違うため）
      if (!keepSel && selView < 0 && view.length > 0 && prevOrig >= 0) selView = 0;
      const colWidths = (el.dataset.colwidths || '').split('\t');
      const aligns = (el.dataset.align || '').split('\t');
      const showCols = parseInt(el.dataset.showCols || '0', 10);
      const badgeColRaw = el.dataset.badgeCol;
      const badgeCol = (badgeColRaw !== undefined && badgeColRaw !== '') ? parseInt(badgeColRaw, 10) : -1;

      view.forEach((it, vi) => {
        const row = document.createElement('div');
        row.className = 'tbm-lb-row' + (vi === selView ? ' sel' : '');
        row.dataset.i = String(vi);
        const cols = it.raw.split('\t');
        (showCols ? cols.slice(0, showCols) : cols).forEach((c, ci) => {
          const sp = document.createElement('span');
          sp.className = 'tbm-lb-cell';
          if (colWidths[ci]) sp.style.flex = colFlex(colWidths[ci]);
          if (aligns[ci]) sp.style.textAlign = aligns[ci];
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
      const kept = el.dataset.idx;
      setListSelectionState(el, selView);
      if (keepSel && selView < 0) el.dataset.idx = kept;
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
        if (on) rowInView(el, r);
      });
    }

    function selectListView(el, viewIdx, fire) {
      setListSelectionState(el, viewIdx);
      updatePreviewFromList(el);
      el.focus();
      if (fire && el.dataset.click) sendEvent(el.dataset.click);
    }

    function setList(el, v) {
      if (el.dataset.kind === 'ListBox') { renderListBox(el, v); return; }
      if (!Array.isArray(v)) return;
      const now = ctlValue(el), items = v.map(String);
      if (el.dataset.kind === 'ComboBox') {
        el.replaceChildren(...items.map(x => new Option(x, x)));
        setComboValue(el, now);
      } else if (el.dataset.combo !== undefined) {
        el._cands = items.filter(Boolean);
      } else if (el.dataset.kind === 'OptionGroup') {
        const off = !!el.closest('.tbm-field')?.classList.contains('tbm-off');
        el.replaceChildren(...items.filter(Boolean).map(x => {
          const lb = document.createElement('label'), inp = document.createElement('input'), sp = document.createElement('span');
          lb.className = 'tbm-chk'; inp.type = 'radio'; inp.name = el.dataset.ctl; inp.value = x; inp.checked = x === now; inp.disabled = off; sp.textContent = x;
          lb.append(inp, sp);
          return lb;
        }));
      }
    }

    function setProp(el, prop, v) {
      if (prop === '__error') setFieldError(el.dataset.ctl, v);
      else if (prop === '__enabled') setEnabled(el, String(v) === '1');
      else if (prop === '__visible') setVisible(el, String(v) === '1');
      else if (prop === '__idx' && el.dataset.kind === 'ListBox') {
        const want = parseInt(v, 10);
        setListSelectionState(el, (el._viewItems || []).findIndex(it => it.origIdx === want));
        updatePreviewFromList(el);
      }
    }

    function showTab(el, i) {
      const p = Math.max(0, parseInt(i, 10) || 0);
      el.dataset.page = String(p);
      el.querySelectorAll('.tbm-tab').forEach((b, n) => b.classList.toggle('active', n === p));
    }

    function setValue(el, kind, v) {
      if (kind === 'OptionGroup') {
        el.querySelectorAll('input').forEach(i => { i.checked = i.value === String(v ?? ''); });
      } else if (kind === 'ComboBox') {
        setComboValue(el, String(v ?? ''));
      } else if (kind === 'TextBox') {
        el.value = el._given = String(v ?? '');
        el._typed = false;
        if (el.classList.contains('tbm-search-inp')) syncSearchClear(el);
      } else if (kind === 'TabStrip') {
        showTab(el, v);
      } else if (kind === 'Preview') {
        const body = el.querySelector('.tbm-preview-body');
        if (body && Array.isArray(v)) fillPreview(body, v.map(p => Array.isArray(p) ? p : String(p).split('\t')));
        else if (body) body.textContent = String(v ?? '');
      }
    }

    // 使えなくする・隠す（使えない欄・見えない欄は、必須でも入力を求めない）
    function setEnabled(el, on) {
      if (!el) return;
      const box = el.closest('.tbm-inp-wrap') || el;
      [box, ...box.querySelectorAll('input, button')].forEach(x => { if ('disabled' in x) x.disabled = !on; });
      if (el.dataset.kind === 'ListBox') el.tabIndex = on ? 0 : -1;
      if (popFor === el) closePop();
      (el.closest('.tbm-field') || el).classList.toggle('tbm-off', !on);
      if (!on) setFieldError(el.dataset.ctl, '');
    }
    function setVisible(el, on) {
      if (el) (el.closest('.tbm-field') || el.closest('.tbm-search-wrap') || el).style.display = on ? '' : 'none';
    }

    // 候補つき入力: 打った字で絞る。候補に無い字もそのまま入れられる
    const pop = document.createElement('div');
    pop.className = 'tbm-pop';
    pop.hidden = true;
    document.body.appendChild(pop);
    let popFor = null, popAt = -1;
    function closePop() { popFor = null; popAt = -1; pop.hidden = true; }
    function markPop(i) {
      popAt = i;
      Array.from(pop.children).forEach((r, n) => { r.classList.toggle('on', n === i); if (n === i) pop.scrollTop = Math.max(Math.min(pop.scrollTop, r.offsetTop - 4), r.offsetTop + r.offsetHeight + 4 - pop.clientHeight); });
    }
    function openPop(el, all) {
      const q = all ? '' : plain(el.value.trim());
      const list = (el._cands || []).filter(x => !q || plain(x).includes(q)).slice(0, 300);
      if (!list.length || el.disabled || (!all && list.length === 1 && list[0] === el.value)) { closePop(); return; }
      popFor = el;
      pop.replaceChildren(...list.map(x => {
        const r = document.createElement('div');
        r.className = 'tbm-pop-row';
        r.textContent = x;
        r.addEventListener('mousedown', e => { e.preventDefault(); pickPop(x); });
        return r;
      }));
      pop.hidden = false;
      pop.style.maxHeight = 'none';
      const b = el.getBoundingClientRect(), below = window.innerHeight - b.bottom - 8, want = Math.min(pop.scrollHeight + 2, 230);
      const up = below < Math.min(want, 130) && b.top - 8 > below;
      const h = Math.min(want, up ? b.top - 8 : below);
      pop.style.cssText = 'left:' + b.left + 'px;width:' + b.width + 'px;max-height:' + h + 'px;top:' + (up ? b.top - h - 2 : b.bottom + 2) + 'px';
      markPop(all ? list.indexOf(el.value) : -1);
    }
    function pickPop(x) {
      const el = popFor;
      closePop();
      if (!el) return;
      el.value = x;
      setFieldError(el.dataset.ctl, '');
      if (el.dataset.change) sendEvent(el.dataset.change);
    }
    document.querySelectorAll('[data-combo]').forEach(el => {
      el._cands = JSON.parse(el.dataset.combo || '[]');
      el.addEventListener('input', () => openPop(el, false));
      el.addEventListener('blur', closePop);
      el.addEventListener('keydown', e => {
        if (e.isComposing || e.keyCode === 229) return;
        const n = pop.children.length, open = popFor === el;
        if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
          e.preventDefault();
          if (!open) openPop(el, true);
          else markPop(e.key === 'ArrowDown' ? Math.min(n - 1, popAt + 1) : Math.max(0, popAt - 1));
        } else if (open && (e.key === 'Escape' || (e.key === 'Enter' && popAt >= 0))) {
          e.preventDefault();          // 候補を閉じる・選ぶだけ。フォームを閉じる・保存するには渡さない
          e.stopPropagation();
          if (e.key === 'Enter') pickPop(pop.children[popAt].textContent); else closePop();
        } else if (e.key === 'Enter') closePop();
      });
      el.parentElement.querySelector('.tbm-inp-btn').addEventListener('mousedown', e => {
        e.preventDefault();
        if (popFor === el) { closePop(); return; }
        el.focus();
        openPop(el, true);
      });
    });
    window.addEventListener('resize', closePop);
    document.addEventListener('scroll', e => { if (e.target !== pop) closePop(); }, true);

    // 日付の欄: 手でも打てて、ボタン（Alt+↓・F4）でカレンダーも出せる
    document.querySelectorAll('.tbm-date-pick').forEach(pick => {
      const el = pick.parentElement.querySelector('[data-fmt="date"]');
      const show = () => {
        const p = dateParts(el.value);
        pick.value = p && realDate(p) ? p.map((x, i) => String(x).padStart(i ? 2 : 4, '0')).join('-') : '';
        try { pick.showPicker(); } catch (_) { /* 出せない所では手で打つ */ }
      };
      pick.parentElement.querySelector('.tbm-inp-btn').addEventListener('click', show);
      el.addEventListener('keydown', e => {
        if (e.key === 'F4' || (e.altKey && e.key === 'ArrowDown')) { e.preventDefault(); show(); }
      });
      pick.addEventListener('change', () => {
        el.value = pick.value ? pick.value.split('-').map(Number).join('/') : '';
        el._typed = false;
        setFieldError(el.dataset.ctl, '');
        el.focus();
        if (el.dataset.change) sendEvent(el.dataset.change);
      });
    });

    // 選択肢に無い値も、消さずに足して見せる
    function setComboValue(el, v) {
      if (v !== '' && !Array.from(el.options).some(o => o.value === v)) el.add(new Option(v, v));
      el.value = v;
    }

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
      };
      typing(searchInp, searchInp, onSearch);
      if (clearBtn) {
        clearBtn.addEventListener('click', () => {
          searchInp.value = '';
          onSearch();
          if (searchInp.dataset.change) scheduleChange(searchInp, searchInp.dataset.change, 80);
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
        typing(el, el, () => { el._typed = true; setFieldError(el.dataset.ctl, ''); });
        if (el.dataset.fmt) el.addEventListener('blur', () => { if (tidy(el) && el.dataset.change) sendEvent(el.dataset.change); });
      } else if (kind === 'OptionGroup' || kind === 'ComboBox') {
        el.addEventListener('change', () => {
          setFieldError(el.dataset.ctl, '');
          if (el.dataset.change) sendEvent(el.dataset.change);
        });
      } else if (kind === 'CheckBox') {
        const inp = el.querySelector('input');
        if (inp && el.dataset.change) inp.addEventListener('change', () => sendEvent(el.dataset.change));
      } else if (kind === 'TabStrip') {
        el.querySelectorAll('.tbm-tab').forEach((b, i) => wireTab(el, b, i, showTab));
      } else if (kind === 'ListBox') {
        el.addEventListener('keydown', e => {
          const view = el._viewItems || [], curOrig = parseInt(el.dataset.idx ?? '-1', 10);
          const to = listStep(el, e.keyCode, view.findIndex(it => it.origIdx === curOrig), view.length);
          if (to < 0) return;
          e.preventDefault();
          selectListView(el, to, true);
        });
      }
    }

    function audit(out) {
      for (const el of document.querySelectorAll('.tbm-btn, .tbm-tab, .tbm-label, .tbm-badge, .tbm-lb-row.sel, .tbm-pill, .tbm-nav-item, .tbm-step-chip')) {
        const r = el.getBoundingClientRect();
        if (r.width <= 0 || r.height <= 0) continue;
        out.clipped.push(...outside(el, r, el.dataset.ctl || el.textContent.trim().slice(0, 12)));
        if ((el.classList.contains('tbm-btn') || el.classList.contains('tbm-tab')) && el.scrollWidth > el.clientWidth + 2) {
          out.text_clipped.push(cutText(el, el.dataset.ctl || el.textContent.trim()));
        }
        const ratio = lowContrast(el);
        if (ratio) out.low_contrast.push({ name: el.dataset.ctl || el.textContent.trim().slice(0, 16), ratio });
      }
    }

    return {
      clearErrors: clearAllErrors, setList, setProp, setValue, audit,
      focus: focusCtl,
      closePop() {
        const was = !!popFor;
        if (was) closePop();
        return was;
      },
      before() { document.querySelectorAll('[data-fmt]').forEach(tidy); },
      mayPress: btn => btn.dataset.validate !== '1' || validateRequired(),
      afterApply(patch) {
        if (patch.__errors && typeof patch.__errors === 'object') {
          for (const [fn, msg] of Object.entries(patch.__errors)) setFieldError(fn, msg);
        }
        if (patch.__toast) window.__turboToast(patch.__toast);
      },
      start() {                       // 初めから使えない・見えない部品と、今日の日付
        const firstEl = document.getElementById('tbm-first');
        if (!firstEl) return;
        const first = JSON.parse(firstEl.textContent), d = new Date();
        for (const n of first.__today || []) first[n] = [d.getFullYear(), d.getMonth() + 1, d.getDate()].join('/');
        window.__turboApply(first);
      },
    };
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
    elif kind == 'Image':
        if c.get('back_style') != 0 and bc and not bsys:
            st.append(f'background:{bc}')
        if c.get('border_style') == 1 or c.get('special_effect') in (1, 2, 3, 6):
            st.append('border:1px solid #8a8a8a')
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
    if c.get('enabled') is False and kind in ('ListBox', 'SpinButton', 'ScrollBar', 'Image', 'CheckBox', 'OptionButton', 'Frame', 'ComboBox'):
        st.append('opacity:0.55;pointer-events:none')
    return ';'.join(st)


def _is_multi_list(c):
    """複数選択の ListBox か（MultiSelect = 1: Multi / 2: Extended）"""
    return c.get('type') == 'ListBox' and c.get('multi_select') in (1, 2)


_APP_EVENT_TYPES = ('application', 'workbook', 'worksheet', 'chart')
_TURBO_EVENT_MARK = "' [Turbo] イベントの受け口"


_ZERO_TYPES = {'byte', 'integer', 'long', 'longlong', 'longptr', 'single', 'double', 'currency', 'decimal', 'date'}


def _reset_var_lines(decls):
    """フォームの宣言部の変数を、宣言したばかりの値に戻す行。UserForm は Unload すると変数も消え、次に開くとまっさらから始まる。
    標準モジュールの変数は残り続けるので、読み込みのたびに戻す（前に開いたときの一覧などを使い回さない）"""
    joined, out, blanks, types, enums, deep = [], [], [], set(), set(), False
    for d in '\n'.join(decls).replace('\r\n', '\n').split('\n'):
        cd = _split_code_comment(_mask_strings(d)[0])[0].rstrip()
        if joined and re.search(r'(?:^|\s)_$', joined[-1]):
            joined[-1] = joined[-1][:-1] + ' ' + cd.strip()
        else:
            joined.append(cd)
    lines = [seg.strip() for cd in joined for seg in _split_top_colons(cd)]
    for s in lines:
        m = re.match(r'(?i)(?:(?:Private|Public)\s+)?(Type|Enum)\s+(\w+)\s*$', s)
        if m:
            (types if m.group(1).lower() == 'type' else enums).add(m.group(2).lower())
    for s in lines:
        if re.match(r'(?i)(?:(?:Private|Public)\s+)?(?:Type|Enum)\s+\w+\s*$', s):
            deep = True
        elif re.match(r'(?i)End\s+(?:Type|Enum)\b', s):
            deep = False
        m = None if deep else re.match(r'(?i)(?:Private|Public|Dim|Global)\s+(?!(?:Const|Declare|Event|Type|Enum|WithEvents)\b)(.+)$', s)
        for part in _split_top_sep(m.group(1), ',') if m else ():
            v = re.match(r'(?i)\s*(\w+)([$%&!#@^]?)\s*(\(.*\))?\s*(?:As\s+(New\s+)?([\w.]+))?', part)
            if not v or re.search(r'(?i)\bWithEvents\b', part):
                continue
            name, mark, dims, new, typ = v.groups()
            t = (typ or '').lower().split('.')[-1]
            if dims:
                out.append(f'Erase {name}')
            elif new:
                out.append(f'Set {name} = Nothing')
            elif t == 'string' or mark == '$':
                out.append(f'{name} = ""')
            elif t == 'boolean':
                out.append(f'{name} = False')
            elif t in _ZERO_TYPES or mark or t in enums or re.match(r'(?:xl|mso|vb|fm)[a-z]', t):
                out.append(f'{name} = 0')
            elif t in ('', 'variant') or (typ or '').lower().startswith('msforms.'):
                out.append(f'{name} = Empty')
            elif t in types:
                blanks.append(f'Dim 空{len(blanks) + 1} As {typ}')
                out.append(f'{name} = 空{len(blanks)}')
            else:
                out.append(f'Set {name} = Nothing')
    packed = []
    for x in out:      # 短い物は 1 行にまとめる
        if packed and len(packed[-1]) + len(x) < 150:
            packed[-1] += ': ' + x
        else:
            packed.append(x)
    return ['    ' + x for x in blanks + packed]


def _withevents_vars(decls):
    """(WithEvents の名前全部, {小文字の名前: (名前, 型)}）。後者は Excel の物（画面が無くても起きる物）だけ"""
    every, app = set(), {}
    for d in decls:
        cd = _split_code_comment(_mask_strings(d)[0])[0]
        for m in re.finditer(r'(?i)\bWithEvents\s+(\w+)\s+As\s+([\w.]+)', cd):
            every.add(m.group(1).lower())
            if re.sub(r'^excel\.', '', m.group(2).lower()) in _APP_EVENT_TYPES:
                app[m.group(1).lower()] = (m.group(1), m.group(2))
    return every, app


def _qualify_app_vars(body, app_vars):
    """本文の mApp を TB_受け口.mApp に（字とコメントはそのまま）"""
    rx = re.compile(r'(?i)(?<![\w.])(?:Me\s*\.\s*)?(' + '|'.join(re.escape(n) for n, _ in app_vars.values()) + r')(?!\w)')
    out = []
    for chunk in body:
        phys = []
        for ln in chunk.split('\r\n'):
            masked, strs = _mask_strings(ln)
            code, com = _split_code_comment(masked)
            phys.append(_unmask_strings(rx.sub(lambda m: 'TB_受け口.' + m.group(1), code) + com, strs))
        out.append('\r\n'.join(phys))
    return out


def _event_class_source(form_name, module_name, app_vars, handlers):
    """WithEvents はクラスの中でしか動かないので、受けて標準モジュールへ渡すクラスを作る"""
    lines = [f'{_TURBO_EVENT_MARK}（UserForm「{form_name}」から生成。手で直さない）']
    lines += [f'Public WithEvents {n} As {t}' for n, t in app_vars.values()]
    for pname, params, args in handlers:
        lines += ['', f'Private Sub {pname}({params})', f'    {module_name}.TB_受け_{pname} {args}'.rstrip(), 'End Sub']
    return '\r\n'.join(lines) + '\r\n'


def _event_receiver_lines(handlers, has_term):
    """標準モジュールの側の受け手。出来事の外で起きたら、終わりに画面へ届ける"""
    lines = ["' --- WithEvents の受け口（クラスが、起きたイベントをここへ渡す） ---"]
    for pname, params, args in handlers:
        lines += [
            f'Public Sub TB_受け_{pname}({params})',
            '    Dim 外か As Boolean, 番 As Long, 元 As String, 文 As String',
            '    If Not (TB_準備済 Or TB_初期化中) Then Exit Sub',
            '    外か = (Len(TB_実行中) = 0 And Not TB_初期化中)',
            '    If 外か Then TB_実行中 = "__appevent"',
            '    On Error GoTo TB_受抜',
            f'    {pname} {args}'.rstrip(),
            '    If 外か Then TB_受けを終える',
            '    Exit Sub',
            'TB_受抜:',
            '    番 = Err.Number: 元 = Err.Source: 文 = Err.Description',
            '    If 外か Then TB_実行中 = ""',
            '    On Error GoTo 0',
            '    Err.Raise 番, 元, 文',
            'End Sub',
            '',
        ]
    lines += ['Private Sub TB_受けを終える()', '    TB_実行中 = ""', '    If TB_閉じる Then', '        TB_閉じる = False']
    if has_term:
        lines.append('        If Not TB_隠すのみ Then UserForm_Terminate')
    lines += ['        TB_準備済 = TB_隠すのみ', '    Else', '        TB_届ける', '    End If', 'End Sub', '']
    return lines


def _replace_event_class(wb, name, source):
    """道具が前に作った受け口のクラスを消し、source があれば入れ直す。同じ名前の別の物は触らない"""
    comps = wb.VBProject.VBComponents
    old = next((c for c in comps if c.Name.lower() == name.lower()), None)
    if old is not None:
        cm = old.CodeModule
        head = cm.Lines(1, min(cm.CountOfLines, 5)) if cm.CountOfLines else ''
        if _TURBO_EVENT_MARK not in head:
            return source is None
        old.Name = f'TBdel_{int(time.time() * 1000) % 100000}'
        comps.Remove(old)
    if source is None:
        return True
    comp = comps.Add(2)
    comp.Name = name
    cm = comp.CodeModule
    if cm.CountOfLines:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(source)
    return True


def _mark_password_from_code(procs, controls, ctx):
    """コードの「欄.PasswordChar = "*"」で伏せ字にする欄は、画面を最初から伏せ字にする"""
    rx = re.compile(r'(?i)(?<![\w.])(?:Me\s*\.\s*)?(\w+)\s*\.\s*PasswordChar\s*=\s*"([^"]+)"')
    by_name = {str(c.get('name') or '').lower(): c for c in controls}
    for pinfo in procs.values():
        for ln in _expand_with_control(pinfo['body'], ctx):
            masked, strs = _mask_strings(ln)
            for m in rx.finditer(_unmask_strings(_split_code_comment(masked)[0], strs)):
                c = by_name.get(m.group(1).lower())
                if c is not None and c.get('type') == 'TextBox':
                    c['password_char'] = m.group(2)


def _mark_multi_from_code(procs, controls, ctx):
    """コードの「一覧.MultiSelect = …」（Initialize で決める形）も、複数選択の一覧として印を付ける"""
    rx = re.compile(r'(?i)(?<![\w.])(?:Me\s*\.\s*)?(\w+)\s*\.\s*MultiSelect\s*=\s*(\w+)')
    kinds = {'1': 1, '2': 2, 'fmmultiselectmulti': 1, 'fmmultiselectextended': 2}
    by_name = {str(c.get('name') or '').lower(): c for c in controls}
    for pinfo in procs.values():
        for ln in _expand_with_control(pinfo['body'], ctx):
            for m in rx.finditer(_split_code_comment(_mask_strings(ln)[0])[0]):
                c = by_name.get(m.group(1).lower())
                if c is not None and c.get('type') == 'ListBox' and m.group(2).lower() in kinds:
                    c['multi_select'] = kinds[m.group(2).lower()]


_FIND_NAME = re.compile(r'(?i)検索|絞|探|search|filter|find')
_LIST_ONLY_READ = r'(?!\s*\.\s*(?:ListIndex|ListCount|Value|Text|Selected|TopIndex|SetFocus|Visible|Enabled|Tag|Width|Height|Left|Top)\b)'


def _mark_own_search(procs, controls, ctx):
    """打った字で一覧を絞る欄を、フォームが自分で持っている一覧に印を付ける（絞り込み欄を二重に出さない）。
    字の欄の Change（呼んだ先の手続きも）が一覧の中身に触っていれば、そう見る。コンボは名前が検索・絞り込みの物だけ"""
    bodies = {}
    for name, pinfo in procs.items():
        bodies[name.lower()] = '\n'.join(_split_code_comment(_mask_strings(ln)[0])[0] for ln in _expand_with_control(pinfo['body'], ctx))
    for src in controls:
        nm = str(src.get('name') or '')
        if src.get('type') not in ('TextBox', 'ComboBox') or (src['type'] == 'ComboBox' and not _FIND_NAME.search(nm)):
            continue
        text = _reached(bodies, [f'{nm}_{ev}'.lower() for ev in ('Change', 'KeyUp')])
        for c in controls:
            if c.get('type') == 'ListBox' and re.search(r'(?i)(?<!\w)' + re.escape(str(c['name'])) + r'(?!\w)' + _LIST_ONLY_READ, text):
                c['own_search'] = True


_IME_WORDS = {1: 'on', 2: 'off', 3: 'off', 4: 'hiragana', 5: 'katakana', 6: 'katakanahalf', 7: 'alphafull', 8: 'off'}


def _tab_walk(controls):
    """Tab で移る順の部品の名前（TabIndex。入れ物の中身は入れ物のすぐ後）"""
    boxes = {c['name'] for c in controls if c.get('type') == 'Frame'} | {pg['name'] for c in controls if c.get('type') == 'MultiPage' for pg in (c.get('pages') or [])}
    kids = {}
    for c in controls:
        kids.setdefault(c.get('parent') if c.get('parent') in boxes else None, []).append(c)
    order = []

    def walk(box):
        for c in sorted(kids.pop(box, []), key=lambda x: x.get('tab_index') if isinstance(x.get('tab_index'), int) else 1 << 20):
            order.append(c['name'])
            for inner in ([c['name']] if c.get('type') == 'Frame' else [pg['name'] for pg in (c.get('pages') or [])] if c.get('type') == 'MultiPage' else []):
                walk(inner)

    walk(None)
    return order


def _code_and_note(ln):
    """1 行を（コード, 注記）に分ける（文字列は元のまま）"""
    masked, strs = _mask_strings(ln)
    code, note = _split_code_comment(masked)
    return _unmask_strings(code, strs), _unmask_strings(note, strs) if note else ''


_SEND_RX = r'(?:(?:Application|VBA(?:\.Interaction)?)\.)?SendKeys\s*\(?\s*"([^"]*)"\s*(?:,\s*\w+\s*)?\)?'
_IME_ASK = r'If\s+(?:VBA\.)?IMEStatus\s*(=|<>)\s*(?:\w+\.)*(\w+)\s+Then'
_IME_LINE = re.compile(r'(?i)(^\s*|:\s*)' + _IME_ASK + r'\s+' + _SEND_RX + r'\s*$')
_IME_IF = re.compile(r'(?i)^\s*' + _IME_ASK + r'\s*$')
_SEND_ONLY = re.compile(r'(?i)^\s*' + _SEND_RX + r'\s*$')
_NAV_LINE = re.compile(r'(?i)(^\s*|:\s*|\bThen\s+|\bElse\s+)' + _SEND_RX + r'(?=\s*(?::|$|\bElse\b))')
_IME_IS_OFF = {'vbimemodeoff', 'vbimeoff', 'vbimemodedisable', 'vbimedisable', 'vbimemodenocontrol', 'vbimenoop', '0', '2', '3'}
_NAV_ALL = ('0', 'Len(@.Text)')
_SEND_TO = {'{home}': ('0', '0'), '{end}': ('Len(@.Text)', '0'), '^a': _NAV_ALL, '{home}+{end}': _NAV_ALL, '^{home}+^{end}': _NAV_ALL}


def _ease_keys(procs, controls):
    """UserForm が SendKeys で頼んでいた手を、画面の側の手に替える（字の行き先が HTML の窓になるので、SendKeys では間に合わないか届かない）。
    ・IMEStatus を見て "{kanji}" → その欄の日本語入力（IMEMode）か、その場の切り替え
    ・"{HOME}"・"{END}"・"^a" → 印の来る欄の SelStart・SelLength
    ・字の欄にマウスが乗ったら SetFocus するだけの MouseMove → 画面の側で受ける（hover）
    行き先の欄が決められない SendKeys は触らない"""
    typing = ('TextBox', 'ComboBox')
    by = {str(c['name']).lower(): c for c in controls if c.get('name')}
    stops = [c for c in (by[n.lower()] for n in _tab_walk([c for c in controls if c.get('name')]))
             if c.get('type') not in ('Label', 'Image', 'Frame') and not any(c.get(k) is False for k in ('visible', 'enabled', 'tab_stop'))]
    first = stops[0] if stops and stops[0].get('type') in typing else None
    typed = next((c for c in stops if c.get('type') in typing), None)
    for pname, p in list(procs.items()):
        low = pname.lower()
        opening = low in ('userform_initialize', 'userform_activate')
        own = by.get(low.rsplit('_', 1)[0])
        own = own if own and own.get('type') in typing else None
        rows = [_code_and_note(ln) for ln in p['body']]
        spots = [by[w.lower()] for c, _ in rows for w in re.findall(r'(?i)(\w+)\.SetFocus\b', c) if w.lower() in by]
        aim = spots[-1] if spots else own or (first if opening else None)      # SendKeys の字が届くのは手続きが終わった後＝最後に印の来た所
        aim = aim if aim and aim.get('type') in typing else None

        def nav(m, aim=aim):
            to = _SEND_TO.get(m.group(2).lower().replace(' ', ''))
            if not to or aim is None or aim.get('multiline'):
                return m.group(0)
            return m.group(1) + f'@.SelStart = {to[0]}: @.SelLength = {to[1]}'.replace('@', aim['name'])

        body, i = [], 0
        while i < len(rows):
            code, note = rows[i]
            pad = code[:len(code) - len(code.lstrip())]
            ask, keep, step = None, '', 1
            m = _IME_LINE.search(code)
            if m and m.group(4).lower() == '{kanji}' and not re.match(r'(?i)^\s*If\b.*\bThen\b', code[:m.start()]):
                ask, keep = (m.group(2), m.group(3)), code[:m.start()].rstrip()
            elif i + 2 < len(rows) and _IME_IF.match(code) and re.match(r'(?i)^\s*End\s+If\s*$', rows[i + 2][0]):
                key = _SEND_ONLY.match(rows[i + 1][0])
                if key and key.group(1).lower() == '{kanji}':
                    ask, step = _IME_IF.match(code).groups(), 3
            if ask is None:
                new = _NAV_LINE.sub(nav, code)
                body.append(p['body'][i] if new == code else new + note)
                i += 1
                continue
            on = (ask[0] == '=') == (ask[1].lower() in _IME_IS_OFF)
            who = (aim or typed) if opening else own if aim is own else None
            if keep.strip():
                body.append(keep)
            if who is not None:
                if who.get('ime_mode') not in _IME_WORDS:
                    who['ime_mode'] = 1 if on else 2
                body.append(f"{pad}' [Turbo] 日本語入力の切り替えは {who['name']} の欄が持つ")
            else:
                body.append(f'{pad}TB_状.差分("__ime") = "{"on" if on else "off"}"{note}')
            i += step
        p['body'] = body
        if own is not None and low.endswith('_mousemove'):
            work = [c.strip() for c, _ in map(_code_and_note, body) if c.strip() and not re.match(r'(?i)^\s*On\s+Error\b', c)]
            if work and all(re.fullmatch(rf'(?i)(?:\w+\.)?{re.escape(own["name"])}\.SetFocus', x) for x in work):
                own['hover'] = True
                del procs[pname]


_VBC_RX = re.compile(r'(?i)(?<![\w.)])((?:\w+(?:\([^()]*\))?)?(?:\.\w+(?:\([^()]*\))?)*?\.VBComponents)(?!\w)')


def _human_modules(body):
    """マクロの一覧を作る手続き（モジュールを並べて ProcOfLine などで名前を拾う物）に、道具が入れたモジュールを並べさせない。
    部品を消す・書き出す・書き替える手続きは全部を相手にする物なので触らない → (新しい行, [(前, 後)])"""
    codes = []
    for ln in body:
        masked, strs = _mask_strings(ln)
        codes.append((*_split_code_comment(masked), strs))
    text = '\n'.join(c for c, _n, _s in codes)
    if (not re.search(r'(?i)\.Proc(?:OfLine|StartLine|BodyLine|CountLines)\b', text) or '人の部品(' in text
            or re.search(r'(?i)\.(?:Remove|Export|Import|InsertLines|DeleteLines|ReplaceLine|AddFromString|AddFromFile)\b', text)
            or re.search(r'(?im)\bSet\s+\w+\s*=[^\n:]*VBComponents\s*$', text)):
        return body, []
    out, swaps = [], []
    for ln, (code, note, strs) in zip(body, codes):
        new = code if re.search(r'(?i)\bAs\s+(?:\w+\.)*VBComponents\b', code) else _VBC_RX.sub(r'TurboWV2.人の部品(\1)', code)
        if new == code:
            out.append(ln)
            continue
        out.append(_unmask_strings(new + (note or ''), strs))
        swaps.append((ln.strip(), out[-1].strip()))
    return out, swaps


def _filter_box(procs):
    """打った字でシートを絞る（AutoFilter）だけの窓なら、その字の欄の名前（小文字）。違えば空"""
    bodies = {n.lower(): '\n'.join(_code_and_note(ln)[0] for ln in p['body']) for n, p in procs.items()}
    if any(re.search(r'(?i)\.(?:AddItem|List|RowSource)\b', t) for t in bodies.values()):
        return ''
    hits = [n[:-7] for n in bodies if n.endswith('_change') and re.search(r'(?i)\.AutoFilter\b', _reached(bodies, [n]))]
    return hits[0] if len(hits) == 1 else ''


def _reached(bodies, starts):
    """starts の手続きと、そこから呼ばれる手続きのコード（名前は小文字）"""
    todo, done = list(starts), set()
    while todo:
        p = todo.pop()
        if p in done or p not in bodies:
            continue
        done.add(p)
        todo += [w for w in set(re.findall(r'\w+', bodies[p].lower())) if w in bodies and w not in done]
    return '\n'.join(bodies[p] for p in done)


def _add_search_button(procs, controls, box, iw):
    """シートを絞る窓を、検索の窓の型（検 索＝絞って閉じる・終了・入力確定で絞られるという一言）にそろえる。
    足すのは、ボタンが「閉じるだけ」の 1 つで、その段がほかの部品で埋まっていない窓だけ"""
    btns = [c for c in controls if c.get('type') == 'CommandButton']
    txt = next((c for c in controls if str(c.get('name')).lower() == box and c.get('type') == 'TextBox'), None)
    if txt is None or len(btns) != 1:
        return controls
    b, gap = btns[0], 6.0
    click = next((p for n, p in procs.items() if n.lower() == f"{b['name']}_click".lower()), None)
    work = [c.strip() for c, _ in map(_code_and_note, click['body']) if c.strip()] if click else []
    if not work or not all(re.fullmatch(r'(?i)Unload\s+\w+|(?:\w+\.)?Hide', x) for x in work):
        return controls

    def filled(top, bottom):
        return any(c is not b and c is not txt and float(c.get('top') or 0) < bottom and float(c.get('top') or 0) + float(c.get('height') or 0) > top for c in controls)

    top, low = float(b['top']), float(b['top']) + float(b['height'])
    under = float(txt['top']) + float(txt['height'])
    w = min(float(b['width']), (iw - 12 - gap) / 2)
    if w < 48 or under > top or filled(top, low) or any(c.get('type') in ('Frame', 'MultiPage') for c in controls):
        return controls
    x0 = (iw - w * 2 - gap) / 2
    go = {k: v for k, v in b.items() if k not in ('picture', 'tip', 'tag', 'default', 'cancel')}
    go.update(name='TB検索', caption='検 索 (K)', accel='K', left=x0, width=w)
    b.update(left=x0 + w + gap, width=w)
    at = next(i for i, c in enumerate(controls) if c is b)
    out = controls[:at] + [go] + controls[at:]
    if top - under >= 13 and not filled(under, top):
        out.append({'name': 'TB検索の説明', 'type': 'Label', 'caption': '※　入力確定で検索', 'left': txt['left'], 'top': under + (top - under - 12) / 2,
                    'width': txt['width'], 'height': 12.0, 'font_size': 9.0, 'font_name': b.get('font_name') or ''})
    procs['TB検索_Click'] = {'vis': 'Private', 'kind': 'Sub', 'params': '', 'ret': '', 'body': [f"    {txt['name']}_Change", '    Unload Me']}
    return out

def _screen_info(controls):
    """Tab の順（TabIndex。入れ物の中身は入れ物のすぐ後）・止まらない部品・説明の字・候補の行数・日本語入力を、画面に持たせる表 1 つ"""
    if not any(c.get('tab_index') is not None for c in controls):
        return ''
    order = _tab_walk(controls)
    out = {'tab': order}
    no = [c['name'] for c in controls if c.get('tab_stop') is False]
    tip = {c['name']: str(c['tip']) for c in controls if c.get('tip')}
    rows = {c['name']: int(c['list_rows']) for c in controls if c.get('type') == 'ComboBox' and int(c.get('list_rows') or 8) != 8}
    ime = {c['name']: _IME_WORDS[c['ime_mode']] for c in controls if c.get('type') in ('TextBox', 'ComboBox') and c.get('ime_mode') in _IME_WORDS}
    hover = [c['name'] for c in controls if c.get('hover')]
    for key, val in (('nostop', no), ('tip', tip), ('rows', rows), ('ime', ime), ('hover', hover)):
        if val:
            out[key] = val
    return '<script type="application/json" id="tbinfo">' + json.dumps(out, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/') + '</script>\n'


def build_turbo_html(title, info, controls, event_meta, theme=None, clean_text=None, align=False, pad=0, font_up=0):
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
            if meta.get('keydown_pass'):
                kd += ' data-keypass="1"'
            a.append(kd)
        if meta.get('keypress'):
            a.append(f'data-keypress="1" data-keypressev="{_esc(meta["keypress"])}"')
        if meta.get('keyup'):
            a.append(f'data-keyup="{_esc(meta["keyup"])}"')
        if meta.get('spinup'):
            a.append(f'data-spinup="{_esc(meta["spinup"])}"')
        if meta.get('spindown'):
            a.append(f'data-spindown="{_esc(meta["spindown"])}"')
        if meta.get('scroll'):
            a.append(f'data-scroll="{_esc(meta["scroll"])}"')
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

    def _with_picture(c, cap):
        if not c.get('picture'):
            return cap
        at, side = c.get('picture_position', 7), c['picture']['w'] + 8
        st = '' if at > 11 else f'padding-{("left", "right")[at // 3]}:{side}px' if at < 6 else f'align-self:flex-{"end" if at < 9 else "start"}'
        return _picture_div(c, text=True) + (f'<span class="tb-btn-txt" style="{st}">{cap}</span>' if cap else '')

    def _col_attrs(c):
        cw, n = _parse_col_widths_px(c.get('column_widths')), c.get('column_count')
        return (f' data-colcount="{int(n)}"' if n is not None and int(n) > 0 else '') + (f' data-colwidths="{_esc(cw)}"' if cw else '')

    def _render_ctl(c, offset_px=0):
        name = c['name']
        kind = c.get('type') or 'Label'
        style = _ctl_style(c, theme_bg=eff_theme_bg, offset_px=offset_px, form_bg=info.get('back_color'))
        ev = _ev_attrs(name) + (' data-locked="1"' if c.get('locked') is True else '')
        dis = ' disabled' if c.get('enabled') is False else ''
        ro = ' readonly' if c.get('locked') is True else ''
        if kind in ('TextBox', 'ComboBox') and int(c.get('max_length') or 0) > 0:
            ro += f' maxlength="{int(c["max_length"])}"'
        acc = str(c.get('accel') or '').strip()[:1]
        ak = f' accesskey="{_esc(acc.lower())}"' if acc else ''

        if kind == 'CommandButton':
            cn = ' data-cancel="1"' if c.get('cancel') else ''
            df = ' data-default="1"' if c.get('default') and not c.get('cancel') else ''
            cls = 'tb-ctl tb-btn default-btn' if df else 'tb-ctl tb-btn'
            cap_raw = _fmt_cap(c.get('caption') or '')
            cap = _esc(cap_raw, quote=False)
            inner_html = cap
            if c.get('picture'):
                inner_html = _with_picture(c, cap)
            return f'<button type="button" class="{cls}" data-ctl="{_esc(name)}" data-kind="CommandButton"{ev}{cn}{df}{ak}{dis} style="{style}">{inner_html}</button>'
        if kind == 'ToggleButton':
            on = 'true' if c.get('value') in (True, 1, -1, '1', 'True') else 'false'
            cap = _esc(_fmt_cap(c.get('caption') or ''), quote=False)
            return f'<button type="button" class="tb-ctl tb-btn tb-tgl" aria-pressed="{on}" data-ctl="{_esc(name)}" data-kind="ToggleButton"{ev}{ak}{dis} style="{style}">{_with_picture(c, cap)}</button>'
        if kind == 'Image':
            return f'<div class="tb-ctl tb-img" data-ctl="{_esc(name)}" data-kind="Image"{ev} style="{style}">{_picture_div(c)}</div>'
        if kind == 'Label':
            cap_raw = _fmt_cap(c.get('caption') or '')
            ml_cls = ' multiline' if ('\n' in cap_raw or float(c.get('height') or 0) >= 26) else ''
            cap = _esc(cap_raw, quote=False)
            return f'<div class="tb-ctl tb-lbl{ml_cls}" data-ctl="{_esc(name)}" data-kind="Label"{ev}{ak} style="{style}">{_with_picture(c, cap)}</div>'
        if kind == 'TextBox':
            val = _esc(c.get('value') or '')
            if c.get('multiline'):
                return f'<textarea class="tb-ctl tb-txt" data-ctl="{_esc(name)}" data-kind="TextBox"{ev}{dis}{ro} style="{style}">{_esc(c.get("value") or "", False)}</textarea>'
            tp = 'password' if c.get('password_char') else 'text'
            return f'<input type="{tp}" class="tb-ctl tb-txt" data-ctl="{_esc(name)}" data-kind="TextBox" value="{val}"{ev}{dis}{ro} style="{style}">'
        if kind == 'ListBox':
            cwa = _col_attrs(c)
            lb_dis = ' aria-disabled="true"' if c.get('enabled') is False else ''
            lb_ti = '-1' if c.get('enabled') is False else '0'
            if _is_multi_list(c):
                cwa += f' data-multi="{int(c["multi_select"])}"'
            if c.get('own_search'):
                cwa += ' data-find="0"'      # フォームが自分で検索欄を持っている
            return f'<div class="tb-ctl tb-lb" tabindex="{lb_ti}" role="listbox" data-ctl="{_esc(name)}" data-kind="ListBox" data-idx="-1" data-val=""{cwa}{lb_dis}{ev} style="{style}"></div>'
        if kind == 'ComboBox':
            if c.get('style') == 2:
                return f'<select class="tb-ctl tb-cmb" data-ctl="{_esc(name)}" data-kind="ComboBox"{_col_attrs(c)}{ev}{dis} style="{style}"></select>'
            val = _esc(c.get('value') or '')
            return (
                f'<div class="tb-ctl tb-cmb-edit" data-ctl="{_esc(name)}" data-kind="ComboBox" data-idx="-1"{_col_attrs(c)}{ev} style="{style}">'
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
        if kind == 'ScrollBar':
            horiz = c.get('orientation') == 1 or (c.get('orientation') != 0 and float(c.get('width') or 0) > float(c.get('height') or 0))
            mn, mx, sc, lc, vl = (int(c[k] if c.get(k) is not None else d) for k, d in (
                ('min', 0), ('max', 32767), ('small_change', 1), ('large_change', 1), ('value', 0)))
            b1, b2 = ('◀', '▶') if horiz else ('▲', '▼')
            off = ' tabindex="-1" aria-disabled="true"' if c.get('enabled') is False else ' tabindex="0"'
            return (
                f'<div class="tb-ctl tb-spin tb-sb{" horiz" if horiz else ""}" role="scrollbar"{off} data-ctl="{_esc(name)}" data-kind="ScrollBar" '
                f'data-val="{vl}" data-min="{mn}" data-max="{mx}" data-step="{sc}" data-large="{lc}"{ev} style="{style}">'
                f'<button type="button" data-spin="dn" tabindex="-1"{dis}>{b1}</button>'
                f'<div class="tb-sb-track"><div class="tb-sb-thumb"></div></div>'
                f'<button type="button" data-spin="up" tabindex="-1"{dis}>{b2}</button></div>'
            )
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
            pic = _picture_div(c) if c.get('picture') else ''
            fr_dis = ' aria-disabled="true"' if c.get('enabled') is False else ''
            return f'<div class="tb-ctl tb-frm" data-ctl="{_esc(name)}" data-kind="Frame"{fr_dis}{ev} style="{style}">{pic}{cap_html}{inner}</div>'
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
    if info.get('picture'):
        body_html = _picture_div(info) + '\n' + body_html
    css = _TURBO_CSS.replace('@BG@', bg).replace('@W@', str(w)).replace('@H@', str(h))
    if t_css:
        css = css.replace('</style>', f'/* テーマ: {t_key} */\n{t_css}\n</style>')
    body_attrs = f'data-width="{w}" data-height="{h}"'
    if pad_px > 0:
        body_attrs += f' data-pad="{pad_px}"'
    if event_meta.get('__form__', {}).get('app_events'):
        body_attrs += ' data-sync="1"'    # 出来事の外（シートの切り替え等）で読むので、打った値をその都度 VBA へ
    if do_clean:
        body_attrs += ' data-clean-text="1"'
    if float(font_up or 0) > 0:
        body_attrs += f' data-fontup="{float(font_up):g}"'    # 字を N ポイント大きく見せる（部品の大きさは変えない）
    if t_key != 'standard':
        body_attrs += (
            f' data-theme="{_esc(t_key)}" data-title-bg="{_esc(t_meta.get("title_bg", ""))}"'
            f' data-title-fg="{_esc(t_meta.get("title_fg", ""))}" data-border-color="{_esc(t_meta.get("border", ""))}"'
            f' data-resizable="0"'
        )
    form_dbl = event_meta.get('__form__', {}).get('dbl')
    form_attr = f' data-dbl="{_esc(form_dbl)}"' if form_dbl else ''
    for attr, key in (('click', 'click'), ('formkey', 'keydown')):
        if event_meta.get('__form__', {}).get(key):
            form_attr += f' data-{attr}="{_esc(event_meta["__form__"][key])}"'
    return (
        '<!DOCTYPE html>\n<html lang="ja">\n<head>\n<meta charset="UTF-8">\n'
        f'<title>{_esc(title, False)}</title>\n{css}\n</head>\n'
        f'<body {body_attrs}>\n'
        f'<div class="tb-form"{form_attr}>\n{body_html}\n</div>\n{_screen_info(controls)}{_TURBO_JS}\n</body>\n</html>\n'
    ), w, h


# ============================================================
#  VBA コード変換器（WebView2 統一イベントモデル）
# ============================================================

_PROP_NAMES = ('Caption', 'Tag', 'Enabled', 'Visible', 'Locked', 'BackColor', 'ForeColor',
               'Left', 'Top', 'Width', 'Height', 'Font.Bold', 'Font.Italic', 'Font.Size', 'Font.Name',
               'ColumnCount', 'ColumnWidths', 'Picture', 'PictureSizeMode', 'PictureAlignment',
               'MaxLength', 'TextAlign', 'ControlTipText', 'TabStop', 'ListRows', 'TopIndex', 'Default', 'Cancel', 'Font.Underline', 'Font.Strikethrough')
_BOOL_PROPS = ('Enabled', 'Visible', 'Locked', 'Font.Bold', 'Font.Italic', 'Font.Underline', 'Font.Strikethrough', 'TabStop', 'Default', 'Cancel')
_NUM_PROPS = ('Left', 'Top', 'Width', 'Height', 'Font.Size', 'ColumnCount', 'PictureSizeMode', 'PictureAlignment', 'MaxLength', 'TextAlign', 'ListRows', 'TopIndex')
_PROP_RX = (r'(Caption|Tag|Enabled|Visible|Locked|BackColor|ForeColor|Left|Top|Width|Height|Font\s*\.\s*(?:Bold|Italic|Underline|Strikethrough|Size|Name)'
            r'|MaxLength|TextAlign|ControlTipText|TabStop|ListRows|TopIndex|Default|Cancel'
            r'|ColumnCount|ColumnWidths|PictureSizeMode|PictureAlignment|Picture)')
_DYN_PROP_RX = rf'(Value|Text|ListIndex|ListCount|{_PROP_RX})'
_DYN_LIST_PROPS = {'value': 'Value', 'text': 'Value', 'listindex': 'ListIndex', 'listcount': 'ListCount'}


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
_OTHER_READ_RX = rf'(ListCount|ListIndex|List|Column|Value|Text|RowSource|SmallChange|LargeChange|Min|Max|{_PROP_RX})'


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
    m_f = re.match(r'(?i)^(StartUpPosition|Left|Top|Caption|Tag|Width|Height|InsideWidth|InsideHeight)\s*=\s*(.+)$', rest)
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
    m_l = re.match(r'(?i)^(List|Column|Selected)\s*\(', tail)
    if m_l:
        cp = _paren_end(tail, m_l.end() - 1)
        m_v = re.match(r'^\s*=\s*(.+)$', tail[cp + 1:]) if cp > 0 else None
        if not m_v:
            return None
        pos = [_translate_expr(x.strip(), ctx) for x in _split_top_sep(tail[m_l.end():cp], ',')]
        if m_l.group(1).lower() == 'column' and len(pos) == 1:
            pos.append('-1')        # 行を省いた Column(列) は、選んでいる行
        return write(name_lit, m_l.group(1).capitalize(), _translate_expr(m_v.group(1), ctx), *pos)
    m_v = re.match(rf'(?i)^(ListIndex|List|Column|Value|Text|IMEMode|RowSource|SmallChange|LargeChange|Min|Max|{_PROP_RX})\s*=\s*(.+)$', tail)
    if m_v:
        return write(name_lit, _norm_prop(m_v.group(1)), _translate_expr(m_v.group(m_v.lastindex), ctx))
    if re.match(r'(?i)^(SelStart|SelLength|IntegralHeight|ScrollBars|ListRows|ListWidth|TextAlign|MultiLine|WordWrap)\s*=', tail):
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
        if n is None:
            return None
        one_col = m.group(2).lower() == 'column' and len(_split_top_sep(a, ',')) == 1
        return used(f'{mod}.TB_部品から読む({n}, "{m.group(2).capitalize()}", {args(a)}' + (', -1)' if one_col else ')'))
    expr = _replace_paren_call(expr, rf'(?<![\w.]){nm}\s*\.\s*({_FORM_WORD})\s*\.\s*(List|Column|Selected)\s*\(', _rep_list)

    def _rep_prop(m):
        n = lit(m.group(1))
        return m.group(0) if n is None else used(f'{mod}.TB_部品から読む({n}, "{_norm_prop(m.group(2))}")')
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*({_FORM_WORD})\s*\.\s*{_OTHER_READ_RX}\b', _rep_prop, expr)
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*(?:Left|Top)\b', '0', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*(Caption|Tag|InsideWidth|InsideHeight|Width|Height)\b',
                  lambda m: used(f'{mod}.TB_部品から読む("", "{m.group(1)}")'), expr)
    expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*Visible\b', lambda m: used(f'TurboWV2.開いているか({mod}.TB_窓口名())'), expr)
    if known:
        alt = '|'.join(re.escape(k) for k in sorted(known, key=len, reverse=True))
        expr = re.sub(rf'(?i)(?<![\w.]){nm}\s*\.\s*({alt})(?![\w.])',
                      lambda m: used(f'{mod}.TB_部品から読む({lit(m.group(1))}, "Value")'), expr)
    return expr


_SPIN_PROPS = {'min': 'Min', 'max': 'Max', 'smallchange': 'SmallChange', 'largechange': 'LargeChange'}


def _each_controls_rx(ctx):
    """「Me.Controls」「枠.Controls」「Controls」に当たる式（組の 2 = 持ち主）"""
    owners = '|'.join(['Me', re.escape(ctx['form'])] + [re.escape(n) for n in ctx.get('frames', ())])
    return rf'(?:(?:Me\s*\.\s*)?({owners})\s*\.\s*)?Controls'


def _each_page_rx(ctx):
    """「For Each c In mp.Pages(x).Controls」「mp.SelectedItem.Controls」（組: 変数・MultiPage・ページの式）"""
    owners = '|'.join(re.escape(n) for n in ctx['mps'])
    return (rf'(?i)^\s*For\s+Each\s+(\w+)\s+In\s+(?:(?:Me|{re.escape(ctx["form"])})\s*\.\s*)?({owners})\s*\.\s*'
            r'(?:Pages\s*\((.+)\)|SelectedItem)\s*\.\s*Controls\s*$')


def _is_inside(name, top, parents):
    seen = set()
    while name in parents and name not in seen:
        seen.add(name)
        name = parents[name]
        if name == top:
            return True
    return False


def _vb_array(names, per=10):
    """名前の並びを Array(…) に（VBE の 1 行の長さを超えないよう行を分ける）"""
    rows = [', '.join(_vb_quote_flat(n) for n in names[i:i + per]) for i in range(0, len(names), per)]
    return 'Array(' + ', _\r\n        '.join(rows) + ')'


# フォームのコードの DoEvents の行き先。動いている間に別の出来事（中止のボタンなど）が入って来るので、
# 外側の出来事の印を控えて戻す（戻さないと、中で閉じた後に外側がもう一度閉じる手続きを通る）
_STEP_LINES = [
    "' DoEvents の代わり。ここまでに書いた分を画面へ出し、その間に押されたボタンやキーの出来事も動かす",
    'Private Sub TB_進める()',
    '    Dim 前の実行 As String, 前の閉じる As Boolean, 前の隠す As Boolean',
    '    If TB_初期化中 Then DoEvents: Exit Sub',
    '    前の実行 = TB_実行中: 前の閉じる = TB_閉じる: 前の隠す = TB_隠すのみ',
    '    TB_差分を届ける TB_状, TB_窓口名()',
    '    TurboWV2.進める TB_窓口名()',
    '    TB_実行中 = 前の実行: TB_閉じる = 前の閉じる: TB_隠すのみ = 前の隠す',
    'End Sub',
    '',
]


def _same_but_simple(s, ctx):
    """変換の手が知っている形へ言い換える（Me.ActiveControl・頁の入れ物の SelectedItem・.Object）"""
    form_pre, names = rf'(?:Me|{re.escape(ctx["form"])})', ctx['names_alt']
    if not names:
        return s
    if 'activecontrol' not in ctx.get('local_vars', ()) and re.search(r'(?i)(?<![\w])ActiveControl\b', s):
        now, head = 'TB_文字(TB_状, "_form.Active")', rf'(?i)(?<![\w.])(?:{form_pre}\s*\.\s*)?ActiveControl\b'
        s = re.sub(head + r'\s+Is\s+Nothing\b', lambda m: f'({now} = "")', s)
        s = re.sub(head + rf'\s+Is\s+(?:{form_pre}\s*\.\s*)?({names})\b', lambda m: f'({now} = "{ctx["canon"][m.group(1).lower()]}")', s)
        s = re.sub(rf'(?i)(?<![\w.])(?:{form_pre}\s*\.\s*)?({names})\s+Is\s+(?:{form_pre}\s*\.\s*)?ActiveControl\b', lambda m: f'({now} = "{ctx["canon"][m.group(1).lower()]}")', s)
        s = re.sub(head + r'\s*\.\s*Name\b', lambda m: now, s)
        s = re.sub(head + r'(?=\s*[.,)]|\s*$)', lambda m: f'Me.Controls({now})', s)
    s = re.sub(rf'(?i)(?<![\w.])((?:{form_pre}\s*\.\s*)?(?:{names}))\s*\.\s*SelectedItem(?=\s*\.\s*(?:Caption|Name|Index|Visible|Enabled)\b)',
               lambda m: f'{m.group(1)}.Pages({m.group(1)}.Value)', s)
    return re.sub(rf'(?i)(?<![\w.])((?:{form_pre}\s*\.\s*)?(?:{names}))\s*\.\s*Object(?=\s*\.)', r'\1', s)


def _move_args(raw, ctx):
    """Move の引数（順番でも Left:= の名前つきでも）→ {性質: 式}"""
    out = {}
    if raw.startswith('(') and _paren_end(raw, 0) == len(raw) - 1:
        raw = raw[1:-1]
    for key, part in zip(('Left', 'Top', 'Width', 'Height'), _split_top_sep(raw, ',')):
        m = re.match(r'(?i)^\s*(Left|Top|Width|Height|Layout)\s*:=\s*(.+)$', part)
        key, part = (m.group(1).capitalize(), m.group(2)) if m else (key, part)
        if part.strip() and key != 'Layout':
            out[key] = _translate_expr(part.strip(), ctx)
    return out


def _translate_stmt(stmt, ctx):
    """文 1 つを変換。別のフォームの公開の関数を式の中で呼んでいたら、その中で書いた分も画面へ出す手を続ける"""
    ctx['fn_from'] = ''
    out = _translate_one(stmt, ctx)
    mod, ctx['fn_from'] = ctx['fn_from'], ''
    if mod and not out.rstrip().endswith('.TB_届ける') and not re.match(r'(?i)^\s*(?:If|ElseIf|Else|Select|Case|For|Do|Loop|While|Wend|Next|With|Const|Dim|ReDim|Static|On|\')', out):
        out += f': {mod}.TB_届ける'
    return out


def _translate_one(stmt, ctx):
    """単一 VBA ステートメント（文字列・コメント退避済み）を VBA ターボ形式へ変換"""
    lead = stmt[:len(stmt) - len(stmt.lstrip())]
    s = stmt.strip()
    if not s:
        return stmt

    form_pre = rf'(?:Me|{re.escape(ctx["form"])})'
    s = _same_but_simple(s, ctx)

    # Set 部品.Picture = 絵（Set の無い形と同じ）
    m_pic = re.match(r'(?i)^Set\s+(.+\.\s*Picture\s*=.+)$', s)
    if m_pic:
        t = _translate_stmt(m_pic.group(1), ctx).strip()
        if re.match(r'(?:TB_性質書く|\S*\.?TB_部品へ書く) ', t):
            return lead + t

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
        return lead + 'TB_閉じに行く False'
    if re.fullmatch(rf'(?i){form_pre}\s*\.\s*Hide', s):
        return lead + 'TB_閉じに行く True'
    if re.fullmatch(rf'(?i){form_pre}\s*\.\s*Repaint', s):
        return lead + 'TB_差分を届ける TB_状, TB_窓口名(): DoEvents'
    if re.fullmatch(r'(?i)(?:Call\s+)?DoEvents(?:\s*\(\s*\))?', s):   # 途中の表示を画面に出し、押されたボタンも動かす
        return lead + 'TB_進める'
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
                if cinfo.get('filter'):      # 絞り込みの窓の入口はモードレス。フォームから呼ぶときは、元の Show の形に従う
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
    m_fprop = re.match(rf'(?i)^{form_pre}\s*\.\s*(Caption|Tag|Width|Height|InsideWidth|InsideHeight|Left|Top|StartUpPosition)\s*=\s*(.+)$', s)
    if m_fprop:
        fp = m_fprop.group(1).lower()
        rhs = _translate_expr(m_fprop.group(2), ctx)
        if fp == 'caption':
            return lead + f'TB_性質書く TB_状, "__caption", CStr({rhs})'
        if fp == 'tag':
            return lead + f'TB_状.性質("__tag") = CStr({rhs})'
        if fp in ('width', 'insidewidth'):
            dw = round(float(ctx['width']) - float(ctx['inside_width']), 2)
            if fp == 'width':
                return lead + f'TB_窓幅設定 TB_状, CDbl({rhs}), {dw}'
            return lead + f'TB_窓幅設定 TB_状, CDbl({rhs}) + {dw}, {dw}'
        if fp in ('height', 'insideheight'):
            dh = round(float(ctx['height']) - float(ctx['inside_height']), 2)
            if fp == 'height':
                return lead + f'TB_窓高設定 TB_状, CDbl({rhs}), {dh}'
            return lead + f'TB_窓高設定 TB_状, CDbl({rhs}) + {dh}, {dh}'
        if fp in ('left', 'top'):
            return lead + f'TB_位置書く TB_状, "{fp.capitalize()}", CDbl({rhs})'
        return lead + f"' [Turbo] フォーム位置 ({m_fprop.group(1)}) は親 Excel 中央に自動配置"

    m_fm = re.match(rf'(?i)^{form_pre}\s*\.\s*Move\b\s*(.+)$', s)
    if m_fm:
        return lead + ': '.join(_translate_stmt(f'Me.{k} = {v}', ctx) for k, v in _move_args(m_fm.group(1).strip(), ctx).items())
    m_fb = re.match(rf'(?i)^{form_pre}\s*\.\s*(BackColor|MousePointer)\s*=\s*(.+)$', s)
    if m_fb:
        rhs = _translate_expr(m_fb.group(2), ctx)
        return lead + (f'TB_性質書く TB_状, "__backcolor", TB_色文字({rhs})' if m_fb.group(1).lower() == 'backcolor' else f'TB_状.差分("__cursor") = CStr({rhs})')

    # 3a. Set var = 部品 → 名前の字を持つ別名にする（後の var.Value = … が効く）
    m_set_one = re.match(rf'(?i)^Set\s+(\w+)\s*=\s*(?:{form_pre}\s*\.\s*)?({ctx["names_alt"]})\s*$', s) if ctx['names_alt'] else None
    if m_set_one and m_set_one.group(1).lower() in ctx.get('ctl_vars', ()):
        ctx['aliases'].add(m_set_one.group(1).lower())
        return lead + f'{m_set_one.group(1)} = "{ctx["canon"][m_set_one.group(2).lower()]}"'
    m_set_none = re.match(r'(?i)^Set\s+(\w+)\s*=\s*Nothing$', s)
    if m_set_none and m_set_none.group(1).lower() in ctx.get('ctl_vars', ()):
        return lead + f'{m_set_none.group(1)} = ""'

    # 3. Set var = Me.Controls(expr) （コントロール変数エイリアス: F_Calendar の Set btn = Me.Controls("btnDate" & i) 等）
    m_set_ctl = re.match(rf'(?i)^Set\s+(\w+)\s*=\s*(?:{form_pre}\s*\.\s*)?Controls\s*\((.+)\)\s*$', s)
    if m_set_ctl:
        vname = m_set_ctl.group(1)
        ex = _translate_expr(m_set_ctl.group(2).strip(), ctx)
        ctx['aliases'].add(vname.lower())
        return lead + f'{vname} = {_ctl_key(ex, ctx)}'

    # 4. Me.Controls(expr).Prop / .SetFocus または エイリアス変数.Prop / .SetFocus（ネスト括弧・Value / Text 対応）
    m_dyn_hd = re.match(rf'(?i)^(?:{form_pre}\s*\.\s*)?Controls\s*\(', s)
    if m_dyn_hd:
        op = m_dyn_hd.end() - 1
        cp = _paren_end(s, op)
        if cp > op:
            after_c = s[cp + 1:]
            if re.fullmatch(r'(?i)\s*\.\s*SetFocus\s*', after_c):
                nm_ex = _translate_expr(s[op + 1:cp].strip(), ctx)
                return lead + f'TB_状.差分("__focus") = CStr({nm_ex})'
            m_dp = re.match(rf'(?i)^\s*\.\s*{_DYN_PROP_RX}\s*=\s*(.+)$', after_c)
            if m_dp:
                nm_ex = _translate_expr(s[op + 1:cp].strip(), ctx)
                pn = _norm_prop(m_dp.group(1))
                rhs = _translate_expr(m_dp.group(3).strip(), ctx)
                return lead + _emit_dyn_prop_write(f'CStr({nm_ex})', pn, rhs)

    # 名前で指した一覧の .Clear / .AddItem / .RemoveItem
    m_dl_hd = re.match(rf'(?i)^(?:{form_pre}\s*\.\s*)?Controls\s*\(', s)
    m_dl = None
    if m_dl_hd:
        cp = _paren_end(s, m_dl_hd.end() - 1)
        if cp > 0:
            m_dl = re.match(r'(?i)^\s*\.\s*(Clear|AddItem|RemoveItem)\b\s*(.*)$', s[cp + 1:])
            if m_dl:
                key = _ctl_key(_translate_expr(s[m_dl_hd.end():cp].strip(), ctx), ctx)
    else:
        m_dl_al = re.match(r'(?i)^(\w+)\s*\.\s*(Clear|AddItem|RemoveItem)\b\s*(.*)$', s)
        if m_dl_al and m_dl_al.group(1).lower() in ctx['aliases']:
            key = f'CStr({m_dl_al.group(1)})'
            m_dl = re.match(r'(?i)^\w+\s*\.\s*(Clear|AddItem|RemoveItem)\b\s*(.*)$', s)
    if m_dl:
        verb = {'clear': 'Clear', 'additem': 'AddItem', 'removeitem': 'RemoveItem'}[m_dl.group(1).lower()]
        args = [_translate_expr(x.strip(), ctx) for x in _split_top_sep(m_dl.group(2), ',') if x.strip()]
        value = args[0] if args else '""'
        at = f', {args[1]}' if len(args) > 1 else ''
        return lead + f'TB_部品へ書く {key}, "{verb}", {value}{at}'

    m_al_sf = re.match(r'(?i)^(\w+)\s*\.\s*SetFocus\s*$', s)
    if m_al_sf and m_al_sf.group(1).lower() in ctx['aliases']:
        return lead + f'TB_状.差分("__focus") = CStr({m_al_sf.group(1)})'

    # For Each で回している部品（名前の文字列）への値・一覧の手は、部品の種類で分かれる TB_部品へ書く に渡す
    m_lp = re.match(r'(?i)^(\w+)\s*\.\s*(?:(Value|Text|ListIndex)\s*=\s*(.+)|(Clear))$', s)
    if m_lp and m_lp.group(1).lower() in ctx.get('loop_ctls', ()):
        prop = {'listindex': 'ListIndex', None: 'Clear'}.get((m_lp.group(2) or '').lower() or None, 'Value')
        rhs = _translate_expr(m_lp.group(3).strip(), ctx) if m_lp.group(3) else '""'
        return lead + f'TB_部品へ書く CStr({m_lp.group(1)}), "{prop}", {rhs}'

    m_al = re.match(rf'(?i)^(\w+)\s*\.\s*{_DYN_PROP_RX}\s*=\s*(.+)$', s)
    if m_al and m_al.group(1).lower() in ctx['aliases']:
        vname = m_al.group(1)
        pn = _norm_prop(m_al.group(2))
        rhs = _translate_expr(m_al.group(4).strip(), ctx)
        return lead + _emit_dyn_prop_write(f'CStr({vname})', pn, rhs)

    # For Each ctl In Me.Controls / 枠.Controls → 部品の名前の並びを回す
    m_each = re.match(rf'(?i)^For\s+Each\s+(\w+)\s+In\s+{_each_controls_rx(ctx)}$', s)
    if m_each and m_each.group(1).lower() in ctx.get('loop_ctls', ()):
        owner = m_each.group(2)
        if not owner or owner.lower() in ('me', ctx['form'].lower()):
            inside = ctx['all_ctls']
        else:
            top = ctx['canon'][owner.lower()]
            inside = [n for n in ctx['all_ctls'] if _is_inside(n, top, ctx['parents'])]
        return lead + f'For Each {m_each.group(1)} In ' + _vb_array(inside)

    # For Each ctl In mp.Pages(番号か名前).Controls / mp.SelectedItem.Controls → そのページの部品の名前を回す
    m_pg = re.match(_each_page_rx(ctx), s) if ctx.get('mps') else None
    if m_pg and m_pg.group(1).lower() in ctx.get('loop_ctls', ()):
        mp = ctx['canon'][m_pg.group(2).lower()]
        ctx['use_pages'].add(mp)
        ctx['use_page_ctls'].add(mp)
        if m_pg.group(3) is None:
            page = f'CLng(Val(TB_文字(TB_状, "{mp}")))'
        else:
            page = f'TB_頁番号({mp}_頁名, {_translate_expr(m_pg.group(3).strip(), ctx)})'
        return lead + f'For Each {m_pg.group(1)} In Split(TB_性質読む(TB_状, "{mp}.__page" & {page}), ",")'

    # Dim x As MSForms.xxx → Dim x As Variant（エイリアス文字列もオブジェクトも受けられるよう Variant にする）
    if re.match(r'(?i)^(?:Dim|Private|Public|Static)\b', s):
        for v in set(ctx.get('loop_ctls', ())) | set(ctx.get('ctl_vars', ())):
            s = re.sub(rf'(?i)(?<![\w.])({re.escape(v)})\s+As\s+(?:MSForms\s*\.\s*)?\w+', r'\1 As Variant', s)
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
                return lead + f'TB_状.差分("__focus") = "{name}"'

            m_ime = re.match(r'(?i)^\.\s*IMEMode\s*=\s*(.+)$', rest)
            if m_ime:
                rhs = _translate_expr(m_ime.group(1), ctx)
                return lead + f'TB_状.差分("__ime") = TB_IME文字({rhs})'

            m_sel = re.match(r'(?i)^\.\s*(SelStart|SelLength)\s*=\s*(.+)$', rest)
            if m_sel:
                rhs = _translate_expr(m_sel.group(2), ctx)
                return lead + f'TB_選ぶ範囲 TB_状, "{name}", "{"SelStart" if m_sel.group(1).lower() == "selstart" else "SelLength"}", {rhs}'
            m_tx = re.match(r'(?i)^\.\s*SelText\s*=\s*(.+)$', rest)
            if m_tx:
                return lead + f'TB_変わった TB_選び差す(TB_状, "{name}", CStr({_translate_expr(m_tx.group(1), ctx)}))'
            m_mt = re.fullmatch(r'(?i)\.\s*(Copy|Cut|Paste|DropDown)', rest)
            if m_mt and kind in ('TextBox', 'ComboBox'):
                act = m_mt.group(1).lower()
                if act == 'dropdown':
                    return lead + f'TB_状.差分("__drop") = "{name}"'
                if act == 'paste':
                    return lead + f'TB_変わった TB_選び差す(TB_状, "{name}", TB_写しの字())'
                return lead + f'TB_字を写す TB_選び字(TB_状, "{name}")' + (f': TB_変わった TB_選び差す(TB_状, "{name}", "")' if act == 'cut' else '')
            m_mv = re.match(r'(?i)^\.\s*Move\b\s*(.+)$', rest)
            if m_mv:
                return lead + ': '.join(_emit_static_prop_write(name, k, v) for k, v in _move_args(m_mv.group(1).strip(), ctx).items())
            m_z = re.match(r'(?i)^\.\s*ZOrder\b\s*(.*)$', rest)
            if m_z:
                return lead + f'TB_性質書く TB_状, "{name}.ZOrder", CStr({_translate_expr(m_z.group(1).strip() or "0", ctx)})'

            if re.match(r'(?i)^\.\s*CurLine\s*=', rest):
                return lead + f"' [Turbo省略] {s}"

            # MultiPage / TabStrip の Pages / Tabs コレクション操作
            if kind in ('MultiPage', 'TabStrip'):
                m_tclr = re.fullmatch(r'(?i)\.\s*(?:Tabs|Pages)\s*\.\s*Clear', rest)
                if m_tclr:
                    ctx['use_pages'].add(name)
                    return lead + f'{name}_頁名 = Array(): {name}_頁題 = Array(): TB_状.差分("{name}.__tabs") = {name}_頁題'
                m_tadd = re.match(r'(?i)^\.\s*(?:Tabs|Pages)\s*\.\s*Add\b\s*(.*)$', rest)
                if m_tadd:
                    ctx['use_pages'].add(name)
                    raw_a = m_tadd.group(1).strip()
                    if raw_a.startswith('(') and _paren_end(raw_a, 0) == len(raw_a) - 1:
                        raw_a = raw_a[1:-1]
                    args = [x.strip() for x in _split_top_sep(raw_a, ',') if x.strip()]
                    nm_a = _translate_expr(args[0], ctx) if args else '""'
                    cp_a = _translate_expr(args[1], ctx) if len(args) >= 2 else nm_a
                    return lead + f'TB_頁を足す {name}_頁名, {name}_頁題, CStr({nm_a}), CStr({cp_a}): TB_状.差分("{name}.__tabs") = {name}_頁題'
                m_tcap = re.match(r'(?i)^\.\s*(?:Tabs|Pages)\s*\((.+)\)\s*\.\s*Caption\s*=\s*(.+)$', rest)
                if m_tcap:
                    ctx['use_pages'].add(name)
                    k_ex = _translate_expr(m_tcap.group(1).strip(), ctx)
                    v_ex = _translate_expr(m_tcap.group(2).strip(), ctx)
                    return lead + f'TB_頁題書く {name}_頁名, {name}_頁題, {k_ex}, CStr({v_ex}): TB_状.差分("{name}.__tabs") = {name}_頁題'

                m_tve = re.match(r'(?i)^\.\s*(?:Tabs|Pages)\s*\((.+)\)\s*\.\s*(Visible|Enabled)\s*=\s*(.+)$', rest)
                if m_tve:
                    ctx['use_pages'].add(name)
                    return lead + f'TB_性質書く TB_状, "{name}.__p{m_tve.group(2)[0].lower()}" & TB_頁番号({name}_頁名, {_translate_expr(m_tve.group(1).strip(), ctx)}), IIf({_translate_expr(m_tve.group(3), ctx)}, "1", "0")'
                m_trm = re.match(r'(?i)^\.\s*Tabs\s*\.\s*Remove\b\s*(.+)$', rest)
                if m_trm:
                    ctx['use_pages'].add(name)
                    return lead + f'TB_頁を外す TB_状, "{name}", {name}_頁名, {name}_頁題, {_translate_expr(m_trm.group(1).strip(), ctx)}: TB_状.差分("{name}.__tabs") = {name}_頁題'

            if kind in _SPINS:
                m_spn = re.match(r'(?i)^\.\s*(Min|Max|SmallChange|LargeChange)\s*=\s*(.+)$', rest)
                if m_spn:
                    pn = _SPIN_PROPS[m_spn.group(1).lower()]
                    return lead + f'TB_性質書く TB_状, "{name}.{pn}", CStr({_translate_expr(m_spn.group(2), ctx)})'

            # ListBox / ComboBox 専用メソッド
            if kind in ('ListBox', 'ComboBox'):
                m_rs = re.match(r'(?i)^\.\s*RowSource\s*=\s*(.+)$', rest)
                if m_rs:
                    rhs = _translate_expr(m_rs.group(1), ctx)
                    return lead + f'TB_変わった TB_行元(TB_状, "{name}", {name}_並び, {name}_選び, CStr({rhs}))'
                m_col_all = re.match(r'(?i)^\.\s*Column\s*=\s*(.+)$', rest)
                if m_col_all:
                    rhs = _translate_expr(m_col_all.group(1).strip(), ctx)
                    clear = f': TB_複数空に TB_状, "{name}"' if name in ctx.get('multi', ()) else ''
                    return lead + f'{name}_並び = TB_列行列から({rhs}): TB_状.差分("{name}.__list") = {name}_並び{clear}'
                m_col_head = re.match(r'(?i)^\.\s*Column\s*\(', rest)
                if m_col_head:
                    close_p = _paren_end(rest, m_col_head.end() - 1)
                    m_eq = re.match(r'^\s*=\s*(.+)$', rest[close_p + 1:]) if close_p > 0 else None
                    if m_eq:
                        c_args = [_translate_expr(x.strip(), ctx) for x in _split_top_sep(rest[m_col_head.end():close_p], ',')]
                        row = c_args[1] if len(c_args) == 2 else f'{name}_選び'
                        v_ex = _translate_expr(m_eq.group(1).strip(), ctx)
                        return lead + f'TB_列書く TB_状, "{name}", {name}_並び, {row}, {c_args[0]}, {v_ex}'
                if re.fullmatch(r'(?i)\.\s*Clear', rest):
                    combo = ', True' if kind == 'ComboBox' else ''
                    return lead + f'TB_変わった TB_一覧を空に(TB_状, "{name}", {name}_並び, {name}_選び{combo})'
                m_add = re.match(r'(?i)^\.\s*AddItem\s+(.+)$', rest)
                if m_add:
                    raw_arg = m_add.group(1).strip()
                    if raw_arg.startswith('(') and _paren_end(raw_arg, 0) == len(raw_arg) - 1:
                        raw_arg = raw_arg[1:-1]
                    add_parts = _split_top_sep(raw_arg, ',')
                    arg0 = _translate_expr(add_parts[0].strip(), ctx)
                    if len(add_parts) >= 2 and add_parts[1].strip():
                        arg1 = _translate_expr(add_parts[1].strip(), ctx)
                        return lead + f'TB_挿入 TB_状, "{name}", {name}_並び, {name}_選び, {arg0}, {arg1}'
                    return lead + f'TB_追加 TB_状, "{name}", {name}_並び, {arg0}'
                m_rem = re.match(r'(?i)^\.\s*RemoveItem\s+(.+)$', rest)
                if m_rem:
                    arg = _translate_expr(m_rem.group(1), ctx)
                    combo = ', True' if kind == 'ComboBox' else ''
                    return lead + f'TB_変わった TB_行を外す(TB_状, "{name}", {name}_並び, {name}_選び, {arg}{combo})'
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
                                return lead + f'TB_列書く TB_状, "{name}", {name}_並び, {r_ex}, {c_ex}, {v_ex}'
                            if len(l_args) == 1:
                                r_ex = _translate_expr(l_args[0].strip(), ctx)
                                return lead + f'TB_列書く TB_状, "{name}", {name}_並び, {r_ex}, 0, {v_ex}'
                m_list_all = re.match(r'(?i)^\.\s*List\s*=\s*(.+)$', rest)
                if m_list_all:
                    rhs = _translate_expr(m_list_all.group(1).strip(), ctx)
                    clear = f': TB_複数空に TB_状, "{name}"' if name in ctx.get('multi', ()) else ''
                    return lead + f'{name}_並び = TB_配列化({rhs}): TB_状.差分("{name}.__list") = {name}_並び{clear}'
                m_idx = re.match(r'(?i)^\.\s*ListIndex\s*=\s*(.+)$', rest)
                if m_idx:
                    rhs = _translate_expr(m_idx.group(1), ctx)
                    return lead + f'TB_変わった TB_選択設定(TB_状, "{name}", {name}_並び, {name}_選び, {rhs})'
                m_seli = re.match(r'(?i)^\.\s*Selected\s*\((.+)\)\s*=\s*(.+)$', rest)
                if m_seli:
                    idx_ex = _translate_expr(m_seli.group(1), ctx)
                    val_ex = _translate_expr(m_seli.group(2), ctx)
                    if name in ctx.get('multi', ()):
                        return lead + f'TB_変わった TB_複数選ぶ(TB_状, "{name}", {name}_並び, {idx_ex}, CBool({val_ex}))'
                    return lead + f'If CBool({val_ex}) Then TB_変わった TB_選択設定(TB_状, "{name}", {name}_並び, {name}_選び, {idx_ex})'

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
                    return lead + f'TB_変わった TB_選択設定(TB_状, "{name}", {name}_並び, {name}_選び, TB_位置({name}_並び, CStr({rhs})))'
                has_ev = name in ctx.get('event_ctls', ())
                if kind == 'ComboBox':
                    if has_ev:
                        return lead + f'TB_変わった TB_欄選ぶ(TB_状, "{name}", {name}_並び, {name}_選び, CStr({rhs}))'
                    return lead + f'TB_値書く TB_状, "{name}", CStr({rhs}): {name}_選び = TB_位置({name}_並び, CStr({rhs}))'
                w_ev, w_end = ('TB_変わった TB_欄書く(TB_状,', ')') if has_ev else ('TB_値書く TB_状,', '')
                if kind == 'TextBox':
                    return lead + f'{w_ev} "{name}", CStr({rhs}){w_end}'
                if kind in ('CheckBox', 'ToggleButton'):
                    return lead + f'{w_ev} "{name}", ' + ('"0"' if rhs.strip().lower() == 'null' else f'IIf({rhs}, "1", "0")') + w_end
                if kind == 'OptionButton':
                    grp = ctx['groups'][name]
                    return lead + f'TB_変わった TB_択一書く(TB_状, "{grp}", "{name}", CBool({rhs}))'
                if kind in ('MultiPage', 'TabStrip', *_SPINS):
                    if kind in ('MultiPage', 'TabStrip') and name in ctx.get('page_change_procs', ()):
                        return lead + f'TB_頁切替 "{name}", CStr({rhs})'
                    return lead + f'{w_ev} "{name}", CStr({rhs}){w_end}'
                if kind == 'Label':
                    return lead + f'TB_性質書く TB_状, "{name}.Caption", CStr({rhs})'

            m_pw = re.match(r'(?i)^\.\s*PasswordChar\s*=\s*(.+)$', rest)
            if m_pw and kind == 'TextBox':
                return lead + f'TB_性質書く TB_状, "{name}.PasswordChar", CStr({_translate_expr(m_pw.group(1).strip(), ctx)})'

            # HTML では不要な表示補助プロパティ代入は無害化
            if re.match(r'(?i)^\.\s*(IntegralHeight|ScrollBars|ListWidth|MultiLine|WordWrap|TabStyle|Style|BackStyle|BorderStyle|BorderColor|SpecialEffect|EnterFieldBehavior|DropButtonStyle|MultiSelect|ListStyle|MatchEntry|AutoSize|TabIndex|MousePointer|EnterKeyBehavior|TabKeyBehavior|AutoTab|AutoWordSelect|HideSelection|SelectionMargin|DragBehavior|ColumnHeads|Accelerator|TakeFocusOnClick|TripleState|Delay|ShowDropButtonWhen|KeepScrollBarsVisible|ScrollTop|ScrollLeft|ScrollHeight|ScrollWidth|Zoom|PicturePosition|PictureTiling|MouseIcon|Orientation|ProportionalThumb|TabOrientation|MultiRow|HelpContextID|IMEMode|BoundColumn|TextColumn)\s*=', rest):
                return lead + "' [Turbo省略] " + s

    # フォーム自身の、HTML の窓に当たる物が無い性質と手
    if re.match(rf'(?i)^{form_pre}\s*\.\s*(?:(?:Zoom|ScrollTop|ScrollLeft|ScrollBars|ScrollHeight|ScrollWidth|KeepScrollBarsVisible|BorderStyle|BorderColor|SpecialEffect|Enabled|ForeColor|MouseIcon|HelpContextID|DrawBuffer|Cycle|Font\s*\.\s*\w+)\s*=|PrintForm\b|Scroll\b|SetDefaultTabOrder\b|Undo\w*\b|Redo\w*\b)', s):
        return lead + "' [Turbo省略] " + s

    return lead + _translate_expr(s, ctx)


def _picture_value(rhs):
    """.Picture に入れる式 → 画面に渡す文字の式（LoadPicture はファイルをそのまま読む。ほかの部品の .Picture は写し）"""
    m = re.match(r'(?i)^(?:stdole\s*\.\s*)?LoadPicture\s*\(', rhs)
    if m and _paren_end(rhs, m.end() - 1) == len(rhs) - 1:
        args = _split_top_sep(rhs[m.end():-1], ',')
        return f'TB_絵ファイル(CStr({args[0].strip()}))' if args and args[0].strip() else '""'
    if re.fullmatch(r'(?i)Nothing|(?:stdole\s*\.\s*)?LoadPicture', rhs):
        return '""'
    return rhs if re.match(r'TB_(?:性質読む|部品から読む)\(', rhs) else f'TB_絵文字({rhs})'


def _emit_static_prop_write(name, pn, rhs):
    if pn == 'Picture':
        return f'TB_性質書く TB_状, "{name}.Picture", {_picture_value(rhs)}'
    if pn in ('BackColor', 'ForeColor'):
        return f'TB_性質書く TB_状, "{name}.{pn}", TB_色文字({rhs})'
    if pn in _BOOL_PROPS:
        return f'TB_性質書く TB_状, "{name}.{pn}", IIf({rhs}, "1", "0")'
    return f'TB_性質書く TB_状, "{name}.{pn}", CStr({rhs})'


def _ctl_key(expr, ctx):
    """Me.Controls(x) の x。字の入らない式（番号や変数）は、番号なら並び順の部品名に引き直す"""
    if '__TBSTR' in expr or '"' in expr:
        return f'CStr({expr})'
    ctx['use_ctl_names'] = True
    return f'TB_部品名(TB_状, {expr})'


def _translate_ctl_identity(expr, ctx):
    """部品そのものを聞く式（.Name / .MatchFound / TypeName / TypeOf / Me.Controls.Count）は値の読み取りにしない"""
    form_pre = rf'(?:Me|{re.escape(ctx["form"])})'
    names_alt = ctx['names_alt']
    qual = rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?'

    def real(word):
        return ctx['canon'][word.lower()]

    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Name\b', f'"{ctx["form"]}"', expr)
    expr = re.sub(r'(?i)(?<![\w.])TypeName\s*\(\s*Me\s*\)', f'"{ctx["form"]}"', expr)
    expr = re.sub(rf'(?i){qual}Controls\s*\.\s*Count\b', str(len(ctx.get('all_ctls', ()))), expr)
    if not names_alt:
        return expr
    # 枠.Controls.Count / 枠.Controls(番号の直書き).Name（中の部品は置いた順）
    for fr in ctx.get('frames', ()):
        inside = [n for n in ctx['all_ctls'] if _is_inside(n, fr, ctx['parents'])]
        head = rf'(?i){qual}{re.escape(fr)}\s*\.\s*Controls'
        expr = re.sub(head + r'\s*\.\s*Count\b', str(len(inside)), expr)
        expr = re.sub(head + r'\s*\(\s*(\d+)\s*\)\s*\.\s*Name\b',
                      lambda m: f'"{inside[int(m.group(1))]}"' if int(m.group(1)) < len(inside) else m.group(0), expr)
    local = ctx.get('local_vars', ())

    def is_ctl(m, word):
        return word.lower() not in local or '.' in m.group(0)

    expr = re.sub(rf'(?i){qual}({names_alt})\s*\.\s*Name\b',
                  lambda m: f'"{real(m.group(1))}"' if is_ctl(m, m.group(1)) else m.group(0), expr)
    expr = re.sub(rf'(?i){qual}({names_alt})\s*\.\s*MatchFound\b',
                  lambda m: f'({real(m.group(1))}_選び >= 0)' if ctx['kinds'][real(m.group(1))] == 'ComboBox' else m.group(0), expr)
    expr = re.sub(rf'(?i)(?<![\w.])TypeName\s*\(\s*(?:{form_pre}\s*\.\s*)?({names_alt})\s*\)',
                  lambda m: f'"{ctx["kinds"][real(m.group(1))]}"', expr)
    expr = re.sub(rf'(?i)(?<![\w.])TypeOf\s+(?:{form_pre}\s*\.\s*)?({names_alt})\s+Is\s+(?:MSForms\s*\.\s*)?(\w+)',
                  lambda m: 'True' if m.group(2).lower() in (ctx['kinds'][real(m.group(1))].lower(), 'control') else 'False', expr)
    return expr


def _emit_dyn_prop_write(name_expr, pn, rhs):
    if pn.lower() in _DYN_LIST_PROPS:      # 部品の種類（チェック・選択ボタン・一覧）で分かれるので、窓口の手に渡す
        return f'TB_部品へ書く {name_expr}, "{_DYN_LIST_PROPS[pn.lower()]}", ({rhs})'
    if pn == 'Picture':
        return f'TB_性質書く TB_状, {name_expr} & ".Picture", {_picture_value(rhs)}'
    if pn in ('BackColor', 'ForeColor'):
        return f'TB_性質書く TB_状, {name_expr} & ".{pn}", TB_色文字({rhs})'
    if pn in _BOOL_PROPS:
        return f'TB_性質書く TB_状, {name_expr} & ".{pn}", IIf({rhs}, "1", "0")'
    return f'TB_性質書く TB_状, {name_expr} & ".{pn}", CStr({rhs})'


def _translate_expr(expr, ctx):
    """式の中のコントロール参照・フォーム参照・MSForms定数を VBA ターボ形式へ置換"""
    expr = _replace_msforms_consts(expr)
    form_pre = rf'(?:Me|{re.escape(ctx["form"])})'
    names_alt = ctx['names_alt']

    # 変数に入れた部品の .Parent（入れ物の名前。いちばん外ならフォームの名前）
    if ctx['aliases'] and re.search(r'(?i)\.\s*Parent\b', expr):
        head = rf'(?i)(?<![\w.])({"|".join(re.escape(a) for a in sorted(ctx["aliases"], key=len, reverse=True))})\s*\.\s*Parent'
        up = r'TB_性質読む(TB_状, CStr(\1) & ".__parent")'
        done = re.sub(head + rf'\s+Is\s+{form_pre}(?![\w.])', '(' + up + f' = "{ctx["form"]}")', expr)
        if names_alt:
            done = re.sub(head + rf'\s+Is\s+(?:{form_pre}\s*\.\s*)?({names_alt})\b', lambda m: f'({m.expand(up)} = "{ctx["canon"][m.group(2).lower()]}")', done)
        done = re.sub(head + r'\s*\.\s*Name\b', up, done)
        if done != expr:
            ctx['use_parent'] = True
            expr = done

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
                def _rep_cpub(m, mod=cinfo['module'], cname=cinfo['name'], fns={p.lower() for p in (cinfo.get('pub_procs') or ())}):
                    ctx['used_children'].add(cname)
                    if m.group(1).lower() in fns:
                        ctx['fn_from'] = mod
                    return f'{mod}.{m.group(1)}'
                expr = re.sub(rf'(?i)(?<![\w.]){re.escape(cinfo["name"])}\s*\.\s*({pubs_alt})\b', _rep_cpub, expr)
            expr = _translate_other_form_reads(expr, cinfo, ctx)

    # For Each で回している部品: TypeName / TypeOf / Name / 値の読み取り
    for v in ctx.get('loop_ctls', ()):
        vr = re.escape(v)
        def _rep_type(m):
            ctx['use_type'] = True
            return f'TB_性質読む(TB_状, CStr({m.group(1)}) & ".__type")'
        def _rep_typeof(m):
            ctx['use_type'] = True
            return f'(TB_性質読む(TB_状, CStr({m.group(1)}) & ".__type") = "{m.group(2)}")'
        expr = re.sub(rf'(?i)(?<![\w.])TypeName\s*\(\s*({vr})\s*\)', _rep_type, expr)
        expr = re.sub(rf'(?i)(?<![\w.])TypeOf\s+({vr})\s+Is\s+(?:MSForms\s*\.\s*)?(\w+)', _rep_typeof, expr)
        expr = re.sub(rf'(?i)(?<![\w.])({vr})\s*\.\s*Name\b', r'CStr(\1)', expr)
        expr = re.sub(rf'(?i)(?<![\w.])({vr})\s*\.\s*(Value|Text|ListIndex|ListCount)\b',
                      lambda m: f'TB_部品から読む(CStr({m.group(1)}), "{m.group(2)}")', expr)

    expr = _translate_ctl_identity(expr, ctx)

    if names_alt:
        # 1. List(r, c) / List(r) / Column(c, r) / Selected(i)（ネスト括弧対応）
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
            if name in ctx.get('multi', ()):
                return f'TB_複数か(TB_状, "{name}", {idx})'
            return f'({name}_選び = ({idx}))'

        def _rep_col(m, arg_str, _tm):
            name = ctx['canon'][m.group(1).lower()]
            if ctx['kinds'][name] not in ('ListBox', 'ComboBox'):
                return None
            a = [_translate_expr(x.strip(), ctx) for x in _split_top_sep(arg_str, ',')]
            row = a[1] if len(a) == 2 else f'{name}_選び'
            return f'TB_列を読む({name}_並び, {row}, {a[0]})'

        expr = _replace_paren_call(expr, rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*Column\s*\(', _rep_col)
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
            if tail in ('visible', 'enabled'):
                return f'(TB_性質読む(TB_状, "{name}.__p{tail[0]}" & TB_頁番号({name}_頁名, {arg})) <> "0")'
            if tail == 'name':
                return f'TB_頁名読む({name}_頁名, {arg})'
            return f'TB_頁題読む({name}_頁名, {name}_頁題, {arg})'

        expr = re.sub(rf'(?i)(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*(?:Pages|Tabs)\s*\.\s*Count\b', _rep_pg_cnt, expr)
        expr = _replace_paren_call(
            expr,
            rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*(?:Pages|Tabs)\s*\(',
            _rep_pg_prop,
            tail_rx=r'\s*\.\s*(Index|Caption|Name|Visible|Enabled)\b',
        )

    # 3. Me.Caption / Me.Width / Me.Height / Me.InsideWidth / Me.InsideHeight / Me.Left / Me.Top
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Caption\b', 'TB_性質読む(TB_状, "__caption")', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Tag\b', 'TB_性質読む(TB_状, "__tag")', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Left\b', 'TB_位置読む(TB_状, TB_窓口名(), "Left")', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Top\b', 'TB_位置読む(TB_状, TB_窓口名(), "Top")', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*InsideWidth\b', 'CDbl(Val(TB_性質読む(TB_状, "_form.InsideWidth")))', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*InsideHeight\b', 'CDbl(Val(TB_性質読む(TB_状, "_form.InsideHeight")))', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Width\b', 'CDbl(Val(TB_性質読む(TB_状, "_form.Width")))', expr)
    expr = re.sub(rf'(?i)(?<![\w.]){form_pre}\s*\.\s*Height\b', 'CDbl(Val(TB_性質読む(TB_状, "_form.Height")))', expr)

    # 4. Me.Controls(expr).Prop および エイリアス変数.Prop（ネスト括弧対応・読み取り・Value/Text 対応）
    def _rep_dyn_type(_m, arg_str, _tm):
        ctx['use_type'] = True
        key = _ctl_key(_translate_expr(arg_str.strip(), ctx), ctx)
        return f'TB_性質読む(TB_状, {key} & ".__type")'

    expr = _replace_paren_call(expr, rf'(?<![\w.])TypeName\s*\(\s*(?:{form_pre}\s*\.\s*)?Controls\s*\(', _rep_dyn_type, tail_rx=r'\s*(\))')

    def _rep_dyn_name(_m, arg_str, _tm):
        key = _ctl_key(_translate_expr(arg_str.strip(), ctx), ctx)
        return key

    expr = _replace_paren_call(expr, rf'(?<![\w.])(?:{form_pre}\s*\.\s*)?Controls\s*\(', _rep_dyn_name, tail_rx=r'\s*\.\s*(Name)\b')

    def _rep_dyn_prop(_m, arg_str, tm):
        nm_ex = _ctl_key(_translate_expr(arg_str.strip(), ctx), ctx)
        nm_ex = nm_ex[5:-1] if nm_ex.startswith('CStr(') else nm_ex
        pn = _norm_prop(tm.group(1))
        if pn.lower() in _DYN_LIST_PROPS:
            return f'TB_部品から読む(CStr({nm_ex}), "{_DYN_LIST_PROPS[pn.lower()]}")'
        if pn in _BOOL_PROPS:
            return f'(TB_性質読む(TB_状, CStr({nm_ex}) & ".{pn}") = "1")'
        if pn in _NUM_PROPS:
            return f'CDbl(Val(TB_性質読む(TB_状, CStr({nm_ex}) & ".{pn}")))'
        if pn in ('BackColor', 'ForeColor'):
            return f'TB_色値(TB_性質読む(TB_状, CStr({nm_ex}) & ".{pn}"))'
        return f'TB_性質読む(TB_状, CStr({nm_ex}) & ".{pn}")'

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
            if pn.lower() in _DYN_LIST_PROPS:
                return f'TB_部品から読む(CStr({vname}), "{_DYN_LIST_PROPS[pn.lower()]}")'
            if pn in _BOOL_PROPS:
                return f'(TB_性質読む(TB_状, CStr({vname}) & ".{pn}") = "1")'
            if pn in _NUM_PROPS:
                return f'CDbl(Val(TB_性質読む(TB_状, CStr({vname}) & ".{pn}")))'
            if pn in ('BackColor', 'ForeColor'):
                return f'TB_色値(TB_性質読む(TB_状, CStr({vname}) & ".{pn}"))'
            return f'TB_性質読む(TB_状, CStr({vname}) & ".{pn}")'
        expr = re.sub(rf'(?i)(?<![\w.])({al_alt})\s*\.\s*{_DYN_PROP_RX}\b', _rep_al_prop, expr)

    if not names_alt:
        return expr

    # 5. コントロール.プロパティ（読み取り）
    def _rep_prop(m):
        name = ctx['canon'][m.group(1).lower()]
        kind = ctx['kinds'][name]
        prop = re.sub(r'\s+', '', m.group(2) or '').lower()
        if kind in _SPINS and prop in _SPIN_PROPS:
            return f'CLng(Val(TB_性質読む(TB_状, "{name}.{_SPIN_PROPS[prop]}")))'
        if kind in ('ListBox', 'ComboBox'):
            if prop == 'rowsource':
                return f'TB_性質読む(TB_状, "{name}.RowSource")'
            if prop == 'listcount':
                return f'TB_件数({name}_並び)'
            if prop == 'listindex':
                return f'{name}_選び'
            if prop == 'list':
                return f'TB_行列({name}_並び)'
            if prop == 'column':
                return f'TB_列行列({name}_並び)'
        if prop in ('value', 'text', ''):
            if kind == 'ListBox':
                return f'TB_列を読む({name}_並び, {name}_選び, 0)'
            if kind in ('TextBox', 'ComboBox'):
                return f'TB_文字(TB_状, "{name}")'
            if kind in ('CheckBox', 'ToggleButton'):
                return f'(TB_文字(TB_状, "{name}") = "1")'
            if kind == 'OptionButton':
                return f'(TB_文字(TB_状, "{ctx["groups"][name]}") = "{name}")'
            if kind in ('MultiPage', 'TabStrip', *_SPINS):
                return f'CLng(Val(TB_文字(TB_状, "{name}")))'
            if kind == 'Label':
                return f'TB_性質読む(TB_状, "{name}.Caption")'
            return f'TB_文字(TB_状, "{name}")'
        if prop == 'passwordchar' and kind == 'TextBox':
            return f'TB_性質読む(TB_状, "{name}.PasswordChar")'
        if prop == 'textlength':
            return f'Len(TB_文字(TB_状, "{name}"))'
        if prop in ('selstart', 'sellength'):
            return f'CLng(Val(TB_文字(TB_状, "{name}.{"SelStart" if prop == "selstart" else "SelLength"}")))'
        if prop in ('curline', 'imemode'):
            return '0'
        if prop == 'linecount':
            return '1'
        if prop == 'seltext':
            return f'TB_選び字(TB_状, "{name}")'
        pn = _norm_prop(prop)
        if pn in _PROP_NAMES:
            if pn in _BOOL_PROPS:
                return f'(TB_性質読む(TB_状, "{name}.{pn}") = "1")'
            if pn in _NUM_PROPS:
                return f'CDbl(Val(TB_性質読む(TB_状, "{name}.{pn}")))'
            if pn in ('BackColor', 'ForeColor'):
                return f'TB_色値(TB_性質読む(TB_状, "{name}.{pn}"))'
            return f'TB_性質読む(TB_状, "{name}.{pn}")'
        return m.group(0)

    expr = re.sub(
        rf'(?i)(?<![\w.])(?:{form_pre}\s*\.\s*)?({names_alt})\s*\.\s*(ListCount|ListIndex|List|Value|Text|TextLength|CurLine|LineCount|SelStart|SelLength|SelText|IMEMode|RowSource|SmallChange|LargeChange|PasswordChar|Column|Min|Max|{_PROP_RX})\b',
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
            return f'TB_文字(TB_状, "{name}")'
        if kind in ('CheckBox', 'ToggleButton'):
            return f'(TB_文字(TB_状, "{name}") = "1")'
        if kind == 'OptionButton':
            return f'(TB_文字(TB_状, "{ctx["groups"][name]}") = "{name}")'
        if kind == 'ListBox':
            return f'TB_列を読む({name}_並び, {name}_選び, 0)'
        if kind in ('MultiPage', 'TabStrip', *_SPINS):
            return f'CLng(Val(TB_文字(TB_状, "{name}")))'
        if kind == 'Label':
            return f'TB_性質読む(TB_状, "{name}.Caption")'
        return m.group(0)

    expr = re.sub(
        rf'(?i)(?<![\w."])({form_pre}\s*\.\s*)?({names_alt})(?![\w."])(?!\s*:=)',
        _rep_bare, expr
    )
    return re.sub(r'(?i)(TB_性質読む\(TB_状, [^"]*"[^"]*\.Picture"\))\s+Is\s+Nothing\b', r'(\1 = "")', expr)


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
    code = _same_but_simple(code, ctx)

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


_PART_TYPE = (r'(?:MSForms\s*\.\s*(?!Return|DataObject\b)\w+|Control|TextBox|ComboBox|ListBox|CommandButton|CheckBox|OptionButton|ToggleButton|Label|Frame|Image'
              r'|MultiPage|TabStrip|SpinButton|ScrollBar)')


def _param_types(params):
    """手続きの引数 → [(名前の小文字, 型)]"""
    out = []
    for prm in _split_top_sep(params or '', ','):
        m = re.match(r'(?i)^\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+|ParamArray\s+)?(\w+)\s*(?:\(\s*\))?\s*(?:As\s+([\w.\s]+?))?\s*(?:=.*)?$', prm)
        if m:
            out.append((m.group(1).lower(), re.sub(r'\s+', '', m.group(2) or 'Variant')))
    return out


def _is_part_name_expr(text):
    """部品そのものを渡す所が、名前の文字に替わっている式か（TB_文字(…) だけの式）"""
    t = text.strip()
    return t.startswith('TB_文字(') and _paren_end(t, t.index('(')) == len(t) - 1


def _why_left(code, ctx):
    """変換した行（文字列は伏せてある）が、HTML の窓では通らないか動かないなら、その訳の札。通るなら空"""
    if ctx['names_alt']:
        for m in re.finditer(rf'(?i)(?<![\w."])({ctx["names_alt"]})\s*\.\s*[^\W\d]', code):
            if m.group(1).lower() not in ctx.get('local_vars', ()):
                return '部品'
    # ここから下は、標準モジュールでは必ずコンパイルが落ちる形（2026-12-25 に本物の Excel で 25 通りを通して確かめた）
    if re.search(r'(?i)(?<![\w.])Me\s*\.\s*Controls\s*\(', code):
        return '部品を渡す'
    if re.search(r'(?i)(?<![\w.])Me\s*\.\s*\w', code):
        return 'Me の先'
    if re.search(r'(?i)(?<![\w.])Me(?!\w)', code):
        return 'Me'
    if re.search(r'(?i)^\s*RaiseEvent\b|\b(?:Then|Else)\s+RaiseEvent\b|:\s*RaiseEvent\b', code):
        return '出来事'
    if re.search(r'(?i)\bSavePicture\s+TB_性質読む\(', code):
        return '絵を保存'
    if re.search(r'(?i)(?:^|:|\bThen\b|\bElse\b)\s*TB_文字\([^()]*\)\s*=', code):
        return 'ボタンの値'
    for part in _split_top_colons(re.sub(r'(?i)^\s*If\b.*?\bThen\b', '', code)):
        m = re.match(r'(?i)^\s*Set\s+[^=]+=(.+)$', part)
        if m and _is_part_name_expr(m.group(1)):
            return '部品を渡す'
    if re.search(r'(?i)\bIs\s+TB_文字\(', code):
        return '部品を渡す'
    for m in re.finditer(r'TB_文字\(', code):
        end = _paren_end(code, m.end() - 1)
        if end > 0 and re.match(r'(?i)\s+Is\b', code[end + 1:]):
            return '部品を渡す'
    for name, spots in ctx.get('part_params', {}).items():
        for m in re.finditer(rf'(?i)(?<![\w.]){re.escape(name)}(?!\w)', code):
            rest = code[m.end():]
            if rest.startswith('('):
                rest = rest[1:_paren_end(rest, 0)]
            args = _split_top_sep(rest, ',')
            if any(i < len(args) and _is_part_name_expr(args[i]) for i in spots):
                return '部品を渡す'
    for v in ctx.get('part_vars', ()):
        if v not in ctx.get('aliases', ()) and re.search(rf'(?i)(?<![\w.]){re.escape(v)}\s*\.\s*[^\W\d]', code):
            return '引数の部品'
    return ''


def _mark_left(out, src, proc, ctx):
    """変換しきれず、HTML の窓では通らない・動かしたときに止まる行。コメントにして変換の返事で知らせる（見積もりも同じ物を見る）"""
    code = _split_code_comment(_mask_strings(out)[0])[0]
    why = _why_left(code, ctx) if code.strip() else ''
    if not why:
        return out
    ctx.setdefault('left', []).append((proc, src.strip()))
    ctx.setdefault('left_why', []).append(why)
    if re.match(r'(?i)^\s*(?:(?:If|ElseIf)\b.*\bThen\s*$|(?:Else|End|Select|Case|For|Do|Loop|While|Wend|Next|With)\b)', code):
        return out
    return src[:len(src) - len(src.lstrip())] + "' [通らない] " + src.strip()[:900]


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
        # With の中の With .部品 は、先に外側の相手を補ってから判る
        if stack and stack[-1] is not None and re.match(r'(?i)^With\s+\.', s):
            s = re.sub(r'(?i)^(With\s+)\.', lambda m: f'{m.group(1)}{stack[-1]}.', s)
            code = code[:len(code) - len(code.lstrip())] + s
            ln = _unmask_strings(code + cmt, strs)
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
        m_wl = re.match(r'(?i)^With\s+(\w+)$', s)
        if m_wl and m_wl.group(1).lower() in ctx.get('loop_ctls', ()):
            stack.append(m_wl.group(1))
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
        out = f"' [Turbo省略] {line.strip()}"
        m = re.match(r'(?i)^\s*(Private|Public|Dim)\s+(.*)$', cd.strip())
        if m and re.search(r'(?i)\bWithEvents\b', m.group(2)):    # 同じ行の普通の変数は残す
            keep = [p.strip() for p in _split_top_sep(m.group(2), ',') if not re.search(r'(?i)\bWithEvents\b', p)]
            if keep:
                out += '\r\n' + _sanitize_decl(f'{m.group(1)} ' + ', '.join(keep), as_child=as_child, exposed=exposed)
        return out
    s = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', line)
    if not as_child and not any(re.search(rf'(?i)(?<!\w){re.escape(n)}(?!\w)', cd) for n in exposed):
        # 複数フォームを同一ブックに変換した際の Public 変数衝突を防ぐ
        s = re.sub(r'^(\s*)(?:Public|Global)\b(?!\s+(?:Const|Type|Enum|Declare)\b)', r'\1Private', s, flags=re.I)
    return _replace_msforms_consts(s)


def _outside_access_lines(controls, kinds, groups, lists, page_chg_map, dw, dh):
    """外から部品へ書く・読む公開の手（性質の読み書きは TurboWV2 の側。ここは部品の種類で分かれる所だけ）"""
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
        f'    If Not TB_性質を渡す(TB_状, 名, 性質, 値, {dw}, {dh}) Then',
        '        Select Case LCase$(名)',
    ]
    for n in lists:
        out.append(f'            Case {q(n.lower())}: TB_変わった TB_一覧へ書く(TB_状, {q(n)}, {"True" if kinds[n] == "ListBox" else "False"}, {n}_並び, {n}_選び, 性質, 値, 行, 列)')
    for cs in cases(by.get('CheckBox', []) + by.get('ToggleButton', [])):
        out.append(f'            Case {cs}: TB_変わった TB_欄書く(TB_状, 名, IIf(CBool(値), "1", "0"))')
    for n in by.get('OptionButton', []):
        out.append(f'            Case {q(n.lower())}: TB_変わった TB_択一書く(TB_状, {q(groups[n])}, {q(n)}, CBool(値))')
    for cs in cases(by.get('Label', [])):
        out.append(f'            Case {cs}: TB_性質書く TB_状, 名 & ".Caption", CStr(値)')
    for n in page_chg_map:
        out.append(f'            Case {q(n.lower())}: TB_頁切替 {q(n)}, CStr(値)')
    out += [
        '            Case Else: TB_変わった TB_欄書く(TB_状, 名, 値 & "")',
        '        End Select',
        '    End If',
        '    TB_届ける',
        'End Sub',
        '',
        'Public Function TB_部品から読む(ByVal 名 As String, Optional ByVal 性質 As String = "Value", Optional ByVal 行 As Long = -1, Optional ByVal 列 As Long = 0) As Variant',
        '    Dim 答 As Variant',
        '    TB_準備',
        '    If TB_性質を答える(TB_状, TB_窓口名(), 名, 性質, 答) Then TB_部品から読む = 答: Exit Function',
        '    Select Case LCase$(名)',
    ]
    for n in lists:
        out.append(f'        Case {q(n.lower())}: TB_部品から読む = TB_一覧から読む(TB_状, {q(n)}, {"True" if kinds[n] == "ListBox" else "False"}, {n}_並び, {n}_選び, 性質, 行, 列)')
    for cs in cases(by.get('CheckBox', []) + by.get('ToggleButton', [])):
        out.append(f'        Case {cs}: TB_部品から読む = (TB_文字(TB_状, 名) = "1")')
    for n in by.get('OptionButton', []):
        out.append(f'        Case {q(n.lower())}: TB_部品から読む = (TB_文字(TB_状, {q(groups[n])}) = {q(n)})')
    for cs in cases(by.get('Label', [])):
        out.append(f'        Case {cs}: TB_部品から読む = TB_性質読む(TB_状, 名 & ".Caption")')
    for cs in cases(by.get('MultiPage', []) + by.get('TabStrip', []) + [n for k in _SPINS for n in by.get(k, [])]):
        out.append(f'        Case {cs}: TB_部品から読む = CLng(Val(TB_文字(TB_状, 名)))')
    out += [
        '        Case Else: TB_部品から読む = TB_文字(TB_状, 名)',
        '    End Select',
        'End Function',
    ]
    return out


def _relist_lines(kinds, lists, page_ctls):
    """隠したフォームを開き直すとき、一覧とタブの中身も画面へ出し直す行（TB_開く の中）"""
    q = _vb_quote_flat
    out = [f'            TB_一覧を出し直す TB_状, {q(n)}, {n}_並び, {n}_選び, {"False" if kinds[n] == "ComboBox" else "True"}' for n in lists]
    out += [f'            TB_状.差分({q(c["name"] + ".__tabs")}) = {c["name"]}_頁題' for c in page_ctls if kinds[c['name']] in ('TabStrip', 'MultiPage')]
    return out


def build_turbo_module(module_name, open_macro, dispatch_macro, html_file, form_name, info, controls, code,
                       resident=False, child_forms=None, as_child=False, pad=0, exposed=(), settings=None):
    """VBA ターボ標準モジュール（.bas 中身・CRLF）と HTML イベントメタ情報・変換後 controls を生成。
    exposed: 元のフォームの Public のうち、外（標準モジュール・別のフォーム）から呼ばれている名前（Public のまま残す）"""
    exposed = {str(n).lower() for n in (exposed or ())}
    decls, procs, has_oe = parse_form_code(code)
    opt_compare = _extract_option_compare(code)
    procs, controls = _absorb_dynamic_controls(procs, controls)
    _ease_keys(procs, controls)
    finder = _filter_box(procs)
    if finder:
        controls = _add_search_button(procs, controls, finder, float(info.get('inside_width') or info.get('width') or 300.0))
    for p in procs.values():
        p['body'] = _human_modules(p['body'])[0]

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
        'use_type': False,
        'all_ctls': [c['name'] for c in controls if c.get('name')],
        'parents': {**{p['name']: c['name'] for c in controls if c.get('name') and kinds[c['name']] == 'MultiPage'
                       for p in (c.get('pages') or []) if p.get('name')},
                    **{c['name']: c['parent'] for c in controls if c.get('name') and c.get('parent')}},
        'mps': [c['name'] for c in controls if c.get('name') and kinds[c['name']] == 'MultiPage'],
        'use_page_ctls': set(),
        'frames': [c['name'] for c in controls if c.get('name') and kinds[c['name']] == 'Frame'],
        'child_forms': {k.lower(): v for k, v in (child_forms or {}).items()},
        'used_children': set(),
    }

    _mark_multi_from_code(procs, controls, ctx)
    _mark_password_from_code(procs, controls, ctx)
    _mark_own_search(procs, controls, ctx)
    ctx['multi'] = {c['name'] for c in controls if c.get('name') and _is_multi_list(c)}

    event_meta = {}
    lost_events = []        # 画面につなぐ先が無い出来事（変換の返事で知らせる）
    dispatch_cases = {}
    index_procs = set()     # MultiPage・TabStrip の、番号（Index）を受ける手続き
    click_procs = {}
    change_procs = {}
    has_init = has_act = has_qclose = has_term = False
    kept_procs = {}

    # WithEvents（クラスの中でしか起きない）。Excel の物は受け口のクラスで受け、画面の部品などは動かない
    event_vars, app_vars = _withevents_vars(decls)
    app_handlers = []
    event_class = ('TBE_' + module_name[3:])[:31] if app_vars else ''
    for pname, pinfo in procs.items():
        low = pname.lower()
        var_low = low.rsplit('_', 1)[0] if '_' in low else ''
        if var_low in app_vars:
            app_handlers.append(pname)
        elif var_low in event_vars:
            lost_events.append(pname)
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
        elif low == 'userform_click':
            event_meta.setdefault('__form__', {})['click'] = pname
            dispatch_cases[low] = (pname, 'simple')
        elif low == 'userform_keydown':
            event_meta.setdefault('__form__', {})['keydown'] = pname
            dispatch_cases[low] = (pname, 'keydown_esc')
        else:
            m_lost = re.match(r'^(.+)_(KeyUp|KeyPress|MouseMove|MouseUp|MouseDown|Resize|Layout|Scroll|Zoom|Error|AddControl|RemoveControl|BeforeDragOver|BeforeDropOrPaste)$', pname, re.I)
            if m_lost:
                owner_low, ev_low = m_lost.group(1).lower(), m_lost.group(2).lower()
                wired = owner_low in canon and (ev_low in ('keypress', 'keyup', 'mouseup', 'mousedown')
                                                or (ev_low == 'scroll' and kinds[canon[owner_low]] == 'ScrollBar'))
                if (owner_low == 'userform' or owner_low in canon) and not wired and not (
                        ev_low == 'mousemove' and _is_skippable_mousemove(pinfo['body'])):
                    lost_events.append(pname)
            m_ev = re.match(r'^(.+)_(Click|Change|DblClick|KeyDown|KeyUp|KeyPress|SpinUp|SpinDown|Scroll|MouseMove|MouseUp|MouseDown|DropButtonClick|Exit|Enter|BeforeUpdate|AfterUpdate)$', pname, re.I)
            if m_ev and m_ev.group(1).lower() in canon:
                cname = canon[m_ev.group(1).lower()]
                ev = m_ev.group(2).lower()
                if ev == 'mousemove' and _is_skippable_mousemove(pinfo['body']):
                    continue
                if ev == 'keydown' and kinds.get(cname) == 'TextBox' and _is_trivial_textarea_keydown(pinfo['body']):
                    continue
                em = event_meta.setdefault(cname.lower(), {})
                extra = {'click': 1, 'dblclick': 2, 'mousedown': 5, 'mouseup': 5}.get(ev)
                if kinds.get(cname) in ('MultiPage', 'TabStrip') and extra and len(_split_top_sep(pinfo['params'] or '', ',')) == extra and (pinfo['params'] or '').strip():
                    index_procs.add(pname)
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
                    em['keydown_pass'] = _keydown_keeps_key(pinfo['params'], pinfo['body'])
                    em['keydown_keys'] = _textbox_keydown_keys(pinfo['body']) if kinds.get(cname) == 'TextBox' else _detect_keys_in_body(pinfo['body'])
                    if kinds.get(cname) == 'ListBox':
                        em['keydown_arrow'] = _classify_listbox_arrow_keydown(pinfo['body'])
                    held = em['keydown_keys'] != '*' and not em['keydown_pass'] and any(k.split('+')[0] in ('9', '13', '38', '40') for k in em['keydown_keys'].split(','))
                    dispatch_cases[pname.lower()] = (pname, 'keydown_esc' if '27' in em['keydown_keys'].split(',') else 'keydown', *([cname] if held else []))
                elif ev == 'keyup':
                    em['keyup'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'keydown')
                elif ev == 'keypress':
                    em['keypress'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'keypress', cname)
                elif ev == 'spinup':
                    em['spinup'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev == 'scroll' and kinds.get(cname) == 'ScrollBar':
                    em['scroll'] = pname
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
                    dispatch_cases[pname.lower()] = (pname, 'exit', cname)
                elif ev == 'enter':
                    em['enter'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'simple')
                elif ev == 'beforeupdate':
                    em['beforeupdate'] = pname
                    dispatch_cases[pname.lower()] = (pname, 'beforeupdate', cname)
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
        if nm and kinds.get(nm) in ('ListBox', 'ComboBox', 'TextBox', 'CheckBox', 'ToggleButton', 'OptionButton', *_SPINS):
            pair = (change_procs.get(nm), click_procs.get(nm))
            if pair != (None, None):
                event_procs[nm] = pair

    set_ctl_rx = rf'(?i)(?<![\w.])Set\s+(\w+)\s*=\s*(?:(?:Me|{re.escape(form_name)})\s*\.\s*)?(?:{names_alt})\s*$'
    ctx['ctl_vars'] = {m.group(1).lower() for p in kept_procs.values() for bln in p['body']
                       for seg in _split_top_colons(_split_code_comment(_mask_strings(bln)[0])[0])
                       for m in [re.search(set_ctl_rx, seg.strip())] if m and names_alt}
    mod_ctl_vars = ctx['ctl_vars'] & set(mod_vars)
    # 部品を Object・Control で受ける手続き（MSForms.～ の引数は Variant になる）。HTML の窓の部品は物ではないので渡せない
    ctx['part_params'] = {n: spots for n, p in kept_procs.items()
                          for spots in [[i for i, (_v, t) in enumerate(_param_types(p['params'])) if re.fullmatch(r'Object|' + _PART_TYPE.replace(r'MSForms\s*\.\s*', 'MSFormsは除く'), t, re.I)]] if spots}
    ctx['part_params']['CallByName'] = [0]

    for pname, pinfo in kept_procs.items():
        ctx['aliases'] = set(mod_ctl_vars)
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
        each_rx = rf'(?i)^\s*For\s+Each\s+(\w+)\s+In\s+{_each_controls_rx(ctx)}\s*$'
        ctx['loop_ctls'] = {m.group(1).lower() for bln in pinfo['body']
                            for seg in _split_top_colons(_split_code_comment(_mask_strings(bln)[0])[0])
                            for m in [re.match(each_rx, seg) or (ctx['mps'] and re.match(_each_page_rx(ctx), seg))] if m}
        ctx['aliases'] |= ctx['loop_ctls']
        ctx['page_change_procs'] = {nm: p for nm, p in change_procs.items() if kinds.get(nm) in ('MultiPage', 'TabStrip')}
        ctx['event_ctls'] = set(event_procs)
        ctx['part_vars'] = [n for n, t in _param_types(pinfo['params']) if re.fullmatch(_PART_TYPE, t, re.I)]
        expanded = _expand_with_control(pinfo['body'], ctx)
        new_body = [_mark_left(_translate_line(ln, ctx), ln, pname, ctx) for ln in expanded]
        ret_clean = re.sub(r'(?i)\bAs\s+MSForms\.\w+', 'As Variant', pinfo['ret'])
        if pname.lower() in exposed:
            new_body.insert(0, '    TB_準備')      # 外から呼ばれたら、フォームを読み込んだ形（Initialize 済み）にしてから
        if finder and pname.lower() == f'{finder}_change':
            new_body.insert(0, '    If Not TB_相手 Is Nothing Then If Not TurboWV2.相手へ戻る(TB_相手) Then Exit Sub')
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
        'Private TB_状 As TB_状型',
        'Private TB_準備済 As Boolean',
        'Private TB_閉じる As Boolean',
        'Private TB_隠すのみ As Boolean',
        'Private TB_出した As Boolean',
        'Private TB_初期化中 As Boolean',
        'Private TB_実行中 As String',
        'Private TB_選択中 As String',
        *(["Private TB_相手 As Object      ' 絞るシート（窓を開いたときのシート）"] if finder else []),
    ]
    if app_vars:
        lines.append(f'Private TB_受け口 As {event_class}')
    if has_qclose:
        lines.append('Private TB_問い中 As Boolean')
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
        *(['    Set TB_相手 = ActiveSheet'] if finder else []),
        '    If TurboWV2.前に出す(TB_窓口名()) Then Exit Sub',
        # 自分の出来事の中で Unload した後に開き直された（マクロ一覧から、もう一度マクロ一覧を開く）＝読み込み直す
        "    If TB_閉じる And Not TB_隠すのみ Then TB_準備済 = False    ' Unload した後は読み込み直す",
        '    If TB_準備済 Then',
        "        ' 一度出した窓が無い＝隠した（Hide）か、外から片付いた（ブックを閉じかけて取り消した等）。今の中身を出し直す",
        '        If TB_隠すのみ Or TB_出した Then',
        '            Set 初め = TB_差分を作り直す(TB_状, TB_窓口名())',
        *_relist_lines(kinds, lists, page_ctls),
        '            TB_差分を重ねる TB_状, 初め',
        '        End If',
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
        '    Set 初め = TB_状.差分: Set TB_状.差分 = TB_辞書()',
        '    TB_出した = True',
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
        '    TurboWV2.くるくるを止める',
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
        '    TurboWV2.くるくるを戻す',
        'End Function',
        '',
        "' Unload に当たる",
        'Public Function TB_解放() As Boolean',
        '    If Not TB_準備済 Then Exit Function',
    ]
    if has_qclose:
        lines += [
            '    Dim 止めた As Boolean',
            '    TB_初期化中 = True',
            '    止めた = TB_閉じるのを止めた(1)',
            '    TB_初期化中 = False',
            '    If 止めた Then Exit Function',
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
        "' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す",
        'Public Function TB_届ける() As Boolean',
        '    If Not TB_初期化中 And Len(TB_実行中) = 0 Then TB_差分を届ける TB_状, TB_窓口名()',
        'End Function',
        '',
        "' Unload Me（隠すだけ = False）／ Me.Hide。Unload Me は、その場で QueryClose に聞き、Cancel されたら閉じない",
        'Private Sub TB_閉じに行く(ByVal 隠すだけ As Boolean)',
    ]
    if has_qclose:
        lines += [
            '    If Not 隠すだけ Then',
            '        If TB_閉じるのを止めた(1) Then Exit Sub',
            '    End If',
        ]
    lines += [
        '    TB_隠すのみ = 隠すだけ: TB_閉じる = True',
        '    If Not TB_初期化中 Then TurboWV2.窓を即隠す TB_窓口名()',
        'End Sub',
    ]
    if has_qclose:
        lines += [
            '',
            'Private Function TB_閉じるのを止めた(ByVal 訳 As Integer) As Boolean',
            '    Dim 止め As Integer',
            '    If TB_問い中 Then Exit Function      \' QueryClose の中の Unload Me',
            '    TB_問い中 = True',
            '    UserForm_QueryClose 止め, 訳',
            '    TB_問い中 = False',
            '    TB_閉じるのを止めた = (止め <> 0)',
            'End Function',
        ]

    # 統一イベント窓口 Function
    lines += [
        '',
        f'Public Function {dispatch_macro}(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant',   # As Object だと、中で止めてリセットしたとき Excel が黙って終わる
        '    Dim キー As Integer, シフト As Integer, 止め As Boolean, 閉じ止め As Integer, ボタン As Integer, X値 As Single, Y値 As Single',
        '    TB_状態を写す TB_状, 状態',
        *[f'    TB_選びを写す 状態, {_vb_quote_flat(n)}, {n}_選び' for n in lists],
        '    Set TB_状.差分 = TB_辞書()',
        '    TB_閉じる = False',
        '    TB_隠すのみ = False',
        '    TB_実行中 = LCase$(イベント名)',
        '    Select Case TB_実行中',
        '        Case "__close"',
    ]
    if has_qclose:
        lines.append('            If TB_閉じるのを止めた(0) Then 閉じ止め = 1')
        lines.append('            If 閉じ止め <> 0 Then TB_状.差分("__cancel_close") = "1"')
    if has_term:
        if has_qclose:
            lines.append('            If 閉じ止め = 0 Then UserForm_Terminate')
        else:
            lines.append('            UserForm_Terminate')
    lines.append('            If 閉じ止め = 0 Then TB_準備済 = False')
    for low_ev, (pname, ev_kind, *ev_ctl) in dispatch_cases.items():
        lines.append(f'        Case {_vb_quote_flat(low_ev)}')
        index_arg = 'CLng(Val(TB_補足(補足, "__index")))' if pname in index_procs else ''
        if ev_kind == 'simple':
            lines.append(f'            {pname} {index_arg}'.rstrip())
        elif ev_kind == 'dbl':
            lines.append(f'            {pname} {index_arg + ", " if index_arg else ""}止め')
        elif ev_kind in ('exit', 'beforeupdate'):     # Cancel = True なら、その欄に留める
            lines.append(f'            {pname} 止め')
            redo = ': TB_状.差分("__redo") = "1"' if ev_kind == 'beforeupdate' else ''
            lines.append(f'            If 止め Then TB_状.差分("__stay") = {_vb_quote_flat(ev_ctl[0])}{redo}')
        elif ev_kind in ('keydown', 'keydown_esc'):
            lines.append('            キー = CInt(Val(TB_補足(補足, "__key")))')
            lines.append('            シフト = CInt(Val(TB_補足(補足, "__shift")))')
            lines.append(f'            {pname} キー, シフト')
            if ev_kind == 'keydown_esc':     # KeyCode を消さなかった Esc は、UserForm と同じで Cancel のボタンを押したことになる
                lines.append('            If キー = 27 Then TB_状.差分("__esc") = "1"')
            if ev_ctl:     # 消さなかったキーは、画面が普段の働き（Enter なら既定のボタン）をする
                lines.append('            If キー = 13 Or キー = 9 Or キー = 38 Or キー = 40 Then TB_状.差分("__keyleft") = CStr(キー)')
        elif ev_kind == 'keypress':
            lines.append('            キー = CInt(Val(TB_補足(補足, "__key")))')
            lines.append(f'            {pname} キー')
            if kinds.get(ev_ctl[0]) in ('TextBox', 'ComboBox'):     # 残った KeyAscii の字を画面が入れる（0 なら入れない）
                lines.append(f'            TB_状.差分("__keyctl") = {_vb_quote_flat(ev_ctl[0])}: TB_状.差分("__keyascii") = CStr(キー)')
        elif ev_kind == 'mouse':
            lines.append('            ボタン = CInt(Val(TB_補足(補足, "__button")))')
            lines.append('            シフト = CInt(Val(TB_補足(補足, "__shift")))')
            lines.append('            X値 = CSng(Val(TB_補足(補足, "__x")))')
            lines.append('            Y値 = CSng(Val(TB_補足(補足, "__y")))')
            lines.append(f'            {pname} {index_arg + ", " if index_arg else ""}ボタン, シフト, X値, Y値')
    lines += [
        '    End Select',
        '    TB_実行中 = ""',
        '    If TB_閉じる Then',
    ]
    if has_term:
        lines.append('        If Not TB_隠すのみ Then UserForm_Terminate')
    lines += [
        '        TB_状.差分("__close") = "1"',
        '        TB_準備済 = TB_隠すのみ',
        '    End If',
        f'    Set {dispatch_macro} = TB_状.差分',
        '    Set TB_状.差分 = TB_辞書()',
        'End Function',
    ]

    # 初期化ヘルパー（改行を含む長文 Caption / Value も _vb_assign_lines で 100% 構文エラーゼロ）
    storage_ctls = [
        c['name'] for c in controls
        if kinds.get(c['name']) == 'TextBox' and c.get('visible') is False
        and (settings is None or c['name'] in settings)
    ]
    # 設定の欄（元のフォームが Designer に焼いて残す TextBox）は、開くたびにブックの「フォームの設定」から読む
    kept_ctls = set(storage_ctls) | {c['name'] for c in controls if c['name'] in (settings or ()) and kinds.get(c['name']) == 'TextBox'}
    fresh = ''
    if kept_ctls or pad_px:
        keep_mark = ''.join(f'|{n.lower()}' for n in storage_ctls)
        fresh = f', {_vb_quote_flat(form_name)}, {_vb_quote_flat(keep_mark + "|" if keep_mark else "")}, {pad_px * 2}'
    forget = _reset_var_lines(decls)
    if forget:
        lines += ['', "' フォームの変数を、開き始めの値に戻す（元のフォームは Unload で変数も消える）", 'Private Sub TB_変数を戻す()', *forget, 'End Sub']
    lines += [
        '',
        'Private Sub TB_初期化()',
        *(['    TB_変数を戻す'] if forget else []),
        f'    TB_新しい状 TB_状{fresh}',
        *([f'    Set TB_受け口 = New {event_class}'] if app_vars else []),
        '    TB_閉じる = False',
        '    TB_隠すのみ = False',
        '    TB_出した = False',
        '    TB_実行中 = ""',
        '    TB_選択中 = ""',
    ]
    if has_qclose:
        lines.append('    TB_問い中 = False')
    for n in lists:
        lines.append(f'    {n}_並び = Array(): {n}_選び = -1')
        if n in ctx['multi']:
            lines.append(f'    TB_状.値("{n}.__sel") = ""      \' 複数選択の一覧（選んだ行の番号をカンマでつなぐ）')
    for c in page_ctls:
        nm = c['name']
        pgs = (c.get('tabs') if kinds[nm] == 'TabStrip' else c.get('pages')) or []
        p_names = ', '.join(_vb_quote_flat(p.get('name') or f'Page{i+1}') for i, p in enumerate(pgs))
        p_caps = ', '.join(_vb_quote_flat(p.get('caption') or p.get('name') or f'Page{i+1}') for i, p in enumerate(pgs))
        lines.append(f'    {nm}_頁名 = Array({p_names})')
        lines.append(f'    {nm}_頁題 = Array({p_caps})')

    use_colors = bool(re.search(r'(?i)\.\s*(?:Back|Fore)Color\b', code))
    use_cols = bool(re.search(r'(?i)\.\s*Column(?:Count|Widths)\b', code))
    use_pics = bool(re.search(r'(?i)\.\s*Picture\w*\b', code))
    lines.append('    With TB_状')
    with_from = len(lines)
    if ctx.get('use_ctl_names'):
        lines += _vb_assign_lines('.性質("__controls")', ','.join(ctx['all_ctls']), '    ')
    lines += _vb_assign_lines('.性質("__caption")', title, '    ')
    if info.get('tag'):
        lines += _vb_assign_lines('.性質("__tag")', info['tag'], '    ')
    lines += [
        f'    .性質("_form.Width") = "{w_pt:g}"',
        f'    .性質("_form.Height") = "{h_pt:g}"',
        f'    .性質("_form.InsideWidth") = "{iw_pt:g}"',
        f'    .性質("_form.InsideHeight") = "{ih_pt:g}"',
    ]
    for c in controls:
        nm = c['name']
        k = kinds[nm]
        if c.get('caption') is not None:
            lines += _vb_assign_lines(f'.性質({_vb_quote_flat(nm + ".Caption")})', c['caption'], '    ')
        if c.get('tag'):
            lines += _vb_assign_lines(f'.性質({_vb_quote_flat(nm + ".Tag")})', c['tag'], '    ')
        lines.append(f'    .性質({_vb_quote_flat(nm + ".Enabled")}) = "{0 if c.get("enabled") is False else 1}"')
        lines.append(f'    .性質({_vb_quote_flat(nm + ".Visible")}) = "{0 if c.get("visible") is False else 1}"')
        lines.append(f'    .性質({_vb_quote_flat(nm + ".Locked")}) = "{1 if c.get("locked") is True else 0}"')
        for pk in ('left', 'top', 'width', 'height'):
            if c.get(pk) is not None:
                lines.append(f'    .性質({_vb_quote_flat(nm + "." + pk.capitalize())}) = "{float(c[pk]):g}"')
        if c.get('font_size'):
            lines.append(f'    .性質({_vb_quote_flat(nm + ".Font.Size")}) = "{float(c["font_size"]):g}"')
        if ctx.get('use_parent'):
            lines.append(f'    .性質({_vb_quote_flat(nm + ".__parent")}) = {_vb_quote_flat(ctx["parents"].get(nm) or form_name)}')
        if ctx['use_type']:
            lines.append(f'    .性質({_vb_quote_flat(nm + ".__type")}) = "{k}"')
        if use_colors:
            field = k in ('TextBox', 'ComboBox', 'ListBox')
            for prop, key, dflt in (('BackColor', 'back_color', -2147483643 if field else -2147483633),
                                    ('ForeColor', 'fore_color', -2147483640 if field else -2147483630)):
                lines.append(f'    .性質({_vb_quote_flat(nm + "." + prop)}) = {_vb_quote_flat(str(c.get(key) or dflt))}')
        for prop, key, dflt in (('MaxLength', 'max_length', 0), ('TextAlign', 'text_align', 1), ('ListRows', 'list_rows', 8), ('ControlTipText', 'tip', ''), ('TabStop', 'tab_stop', True),
                                ('Font.Bold', 'bold', False), ('Font.Italic', 'italic', False), ('Default', 'default', False), ('Cancel', 'cancel', False)):
            if re.search(rf'(?i)\.\s*{re.escape(prop)}\b', code):
                v = c.get(key) if c.get(key) is not None else dflt
                lines.append(f'    .性質({_vb_quote_flat(nm + "." + prop)}) = {_vb_quote_flat(("1" if v else "0") if isinstance(dflt, bool) else str(v))}')
        if c.get('password_char'):
            lines.append(f'    .性質({_vb_quote_flat(nm + ".PasswordChar")}) = {_vb_quote_flat(str(c["password_char"]))}')
        if k in _SPINS:
            for prop, key, dflt in (('Min', 'min', 0), ('Max', 'max', 100 if k == 'SpinButton' else 32767), ('SmallChange', 'small_change', 1), ('LargeChange', 'large_change', 1))[:3 if k == 'SpinButton' else 4]:
                lines.append(f'    .性質({_vb_quote_flat(nm + "." + prop)}) = "{int(c[key] if c.get(key) is not None else dflt)}"')
        if use_cols and k in ('ListBox', 'ComboBox'):
            lines.append(f'    .性質({_vb_quote_flat(nm + ".ColumnCount")}) = "{int(c.get("column_count") or 1)}"')
            lines.append(f'    .性質({_vb_quote_flat(nm + ".ColumnWidths")}) = {_vb_quote_flat(str(c.get("column_widths") or ""))}')
        if use_pics and c.get('picture'):
            lines.append(f'    .性質({_vb_quote_flat(nm + ".Picture")}) = {_vb_quote_flat("@" + nm)}')
        if use_pics and k == 'Image':
            lines.append(f'    .性質({_vb_quote_flat(nm + ".PictureSizeMode")}) = "{int(c.get("picture_size") or 0)}"')
            lines.append(f'    .性質({_vb_quote_flat(nm + ".PictureAlignment")}) = "{int(c.get("picture_align", 2))}"')
        if k in ('ListBox', 'ComboBox') and c.get('row_source'):
            lines.append(f'    .性質({_vb_quote_flat(nm + ".RowSource")}) = {_vb_quote_flat(str(c["row_source"]))}')
        if k in ('MultiPage', 'TabStrip', *_SPINS):
            try:
                iv = int(c.get('value') or 0)
            except Exception:
                iv = 0
            lines.append(f'    .値({_vb_quote_flat(nm)}) = "{iv}"')
        elif k in ('CheckBox', 'ToggleButton'):
            on = c.get('value') in (True, 1, -1, '1', 'True')
            lines.append(f'    .値({_vb_quote_flat(nm)}) = "{1 if on else 0}"')
        elif k == 'OptionButton':
            if c.get('value') in (True, 1, -1, '1', 'True'):
                lines.append(f'    .値({_vb_quote_flat(groups[nm])}) = {_vb_quote_flat(nm)}')
        elif k in ('TextBox', 'ComboBox'):
            lines += _vb_assign_lines(f'.値({_vb_quote_flat(nm)})', c.get('value') or '', '    ')
            if nm in kept_ctls:
                lines.append(f'    TB_保存値復元 TB_状, {_vb_quote_flat(nm)}')
        if k in ('ListBox', 'ComboBox') and c.get('row_source'):
            rs = str(c['row_source'])
            lines.append(f'    On Error Resume Next: {nm}_並び = TB_配列化(Range({_vb_quote_flat(rs)}).Value): .差分({_vb_quote_flat(nm + ".__list")}) = {nm}_並び: On Error GoTo 0')
    for c in controls:
        if c['name'] in ctx['use_page_ctls']:
            for i, pg in enumerate(c.get('pages') or []):
                inside = ','.join(n for n in ctx['all_ctls'] if _is_inside(n, pg.get('name'), ctx['parents']))
                lines += _vb_assign_lines(f'.性質({_vb_quote_flat(c["name"] + ".__page" + str(i))})', inside, '    ')
    lines[with_from:] = ['    ' + ln for ln in lines[with_from:]]
    lines += ['    End With', 'End Sub']

    lines += [
        '',
        "' 値がコードから変わったとき、UserForm と同じに _Change → _Click を動かす（読み込み中も動く。部品ごとに再入しない）",
        "' 知らせ＝TurboWV2 の書く手が返す文字（何が変わったか。変わっていなければ空）",
        'Private Sub TB_変わった(ByVal 知らせ As String)',
        '    Dim 名 As String, 押しも As Boolean, 誤り番 As Long, 誤り元 As String, 誤り文 As String',
        '    If Not TB_知らせを取る(知らせ, TB_選択中, 名, 押しも) Then Exit Sub',
        '    On Error GoTo TB_選択抜',
        '    Select Case 名',
    ]
    for cname, (p_chg, p_clk) in event_procs.items():
        lines.append(f'        Case {_vb_quote_flat(cname.lower())}')
        if p_chg:
            lines.append(f'            {p_chg}')
        if p_clk:
            lines.append(f'            If 押しも Then {p_clk}')
    lines += [
        '    End Select',
        'TB_選択抜:',
        '    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description',
        '    TB_選択中 = Replace(TB_選択中, "|" & 名 & "|", "", 1, 1)      \' 入れ子の 1 回分だけ外す',
        '    On Error GoTo 0',
        "    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文      ' 印を片付けてから、元のエラーをそのまま出す",
        '    If Len(知らせ) > 0 Then TB_変わった 知らせ',
        'End Sub',
    ]

    if page_chg_map:
        lines += [
            '',
            'Private Sub TB_頁切替(ByVal 名 As String, ByVal 新頁 As String)',
            '    Dim 旧頁 As String, 印 As String, 誤り番 As Long, 誤り元 As String, 誤り文 As String',
            '    旧頁 = TB_文字(TB_状, 名)',
            '    TB_値書く TB_状, 名, 新頁',
            '    If 旧頁 = 新頁 Then Exit Sub',
            '    印 = "|" & LCase$(名) & "|"',
            '    If (Len(TB_選択中) - Len(Replace(TB_選択中, 印, ""))) \\ Len(印) >= 8 Then Exit Sub',
            '    TB_選択中 = TB_選択中 & 印',
            '    On Error GoTo TB_頁抜',
            '    Select Case LCase$(名)',
        ]
        for nm, p_chg in page_chg_map.items():
            lines.append(f'        Case {_vb_quote_flat(nm.lower())}')
            lines.append(f'            {p_chg}')
        lines += [
            '    End Select',
            'TB_頁抜:',
            '    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description',
            '    TB_選択中 = Replace(TB_選択中, 印, "", 1, 1)',
            '    On Error GoTo 0',
            '    If 誤り番 <> 0 Then Err.Raise 誤り番, 誤り元, 誤り文',
            'End Sub',
        ]

    # 共通ランタイムヘルパー
    lines += [
        '',
        'Public Function TB_部品値読む(ByVal 名 As String) As String',
        '    If TB_状.値 Is Nothing Then TB_初期化',
        '    TB_部品値読む = TB_文字(TB_状, 名)',
        'End Function',
    ]

    lines += _outside_access_lines(controls, kinds, groups, lists, page_chg_map,
                                   round(w_pt - iw_pt, 2), round(h_pt - ih_pt, 2))

    lines += [
        '',
        "' --- 変換された元のイベント・手続き ---",
    ]
    for pname, (kind, params, ret, body) in converted_procs.items():
        tail = (' ' + ret) if ret else ''
        end_kw = kind.split()[0]
        lines.append(f'{"Public" if pname.lower() in exposed else "Private"} {kind} {pname}({params}){tail}')
        lines.extend(_qualify_app_vars(body, app_vars) if app_vars else body)
        lines.append(f'End {end_kw}')
        lines.append('')

    if any(re.search(r'\bTB_進める\b', ln) for p in converted_procs.values() for ln in p[3]):
        lines += _STEP_LINES

    if app_vars:
        handlers = []
        for pname in app_handlers:
            if pname in converted_procs:
                params = converted_procs[pname][1]
                args = ', '.join(m.group(1) for p in params.split(',')
                                 if (m := re.match(r'(?i)^\s*(?:(?:Optional|ByVal|ByRef)\s+)*(\w+)', p)))
                handlers.append((pname, params, args))
        if handlers:
            lines += _event_receiver_lines(handlers, has_term)
            event_meta.setdefault('__form__', {})['app_events'] = True
        event_meta.setdefault('__form__', {})['event_class'] = (
            event_class, _event_class_source(form_name, module_name, app_vars, handlers))

    if lost_events:
        event_meta.setdefault('__form__', {})['lost'] = lost_events
    if ctx.get('left'):
        event_meta.setdefault('__form__', {})['left'] = ctx['left']
        event_meta['__form__']['left_why'] = ctx['left_why']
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
    want = len([x for x in source_crlf.replace('\r\n', '\n').rstrip('\n').split('\n') if not x.startswith('Attribute ')])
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


def _text_to_vba_exprs(text, max_bytes=600):
    """文字列を、つなげると元に戻る VBA の式の並びにする"""
    stmts = []
    lines = text.split('\n')
    for i, ln in enumerate(lines):
        tail = ' & vbLf' if i < len(lines) - 1 else ''
        if not ln:
            if tail:
                stmts.append('vbLf')
            continue
        if len(ln) * 2 <= max_bytes and max(ln) <= '\uffff':      # 上限に届きようのない行は、数えずに 1 本で書く
            stmts.append(_vb_literal(ln) + tail)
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
    return stmts


def _text_to_vba_functions(name, text, max_bytes=600, max_lines=250):
    """長い文字列を返す Private Function の組（1 本の大きさは VBA の 64KB に収まるように分ける）"""
    stmts = _text_to_vba_exprs(text, max_bytes)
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
#tbband > nav { flex: 1; min-width: 0; display: flex; align-items: center; gap: 5px; padding: 0 8px; }
#tbband > nav > i { flex: 0 1 20px; height: 20px; min-width: 10px; box-sizing: border-box; border: 1px solid rgba(0,0,0,.45); border-radius: 50%; app-region: no-drag; }
#tbband > nav > i:hover { transform: scale(1.15); } #tbband > nav > i.on { box-shadow: 0 0 0 2px #fff, 0 0 0 4px rgba(0,0,0,.65); }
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
// 日本語の変換中の Esc は key が 'Process' になるので、キーの場所（code）でも見る
window.addEventListener('keydown', e => { if (e.key === 'Escape' || e.code === 'Escape') { esc = performance.now(); wipe(); } }, true);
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
const root0 = document.documentElement, band = document.createElement('div'); band.id = 'tbband';
const name = document.createElement('span'); name.textContent = window.__turboTitle0 || '';
const key = (mark, act) => { const b = document.createElement('div'); b.textContent = mark; b.addEventListener('mousedown', e => e.preventDefault()); b.addEventListener('click', act); return b; };
const shut = () => { window.__turboSync?.(); say('CLOSEX'); };
const x = key('\uE8BB', shut); window.__turboClose = shut;
band.append(name, x); document.documentElement.appendChild(band);
window.__turboTitle = t => { name.textContent = t; };
window.__turboBand = (b, f) => { if (b) band.style.background = b; if (f) band.style.color = f; };
// 色を選ぶ印。押すと題の所に 8 色が並び、押した色がその場で付く。窓のほかの所を押すか、もう一度印を押すと題に戻る
window.__turboPalette = () => {
  const tones = window.__turboTones, nav = document.createElement('nav'), ds = document.body.dataset;
  const mark = () => { for (const i of nav.children) i.classList.toggle('on', i.dataset.k === (ds.tone || ds.theme)); };
  const open = on => { if (on) { mark(); name.replaceWith(nav); } else if (nav.isConnected) nav.replaceWith(name); };
  for (const k of Object.keys(tones)) {
    const i = document.createElement('i'), c = tones[k].c; i.dataset.k = k; i.title = tones[k].n;
    i.style.background = 'linear-gradient(135deg, ' + c[0] + ' 50%, ' + c[4] + ' 50%)';
    i.addEventListener('mousedown', e => e.preventDefault());
    i.addEventListener('click', () => { if (window.__turboTone(k)) { mark(); say('TONE\t' + k); } });
    nav.append(i);
  }
  const p = key('\uE790', () => open(!nav.isConnected)); p.title = '色を選ぶ'; band.insertBefore(p, name.nextSibling);
  document.addEventListener('mousedown', e => { if (!band.contains(e.target)) open(false); }, true);
};
let ime = window.__turboIme, bt = 0;
window.addEventListener('focus', () => { band.classList.remove('off'); clearTimeout(bt); say('FOCUS'); if (ime) { ime = 0; setTimeout(() => say('IME'), 100); setTimeout(() => say('IME'), 600); } });
window.addEventListener('blur', () => { band.classList.add('off'); clearTimeout(bt); bt = setTimeout(() => say('BLUR'), 300); });
// 帯をつかんで動かしている間、画面には何も届かない。画面に戻った（か、そのまま打ち始めた）ときに 1 回だけ知らせる
let away = false; const root = document.documentElement, back = () => { if (away) { away = false; say('POS'); } };
root.addEventListener('mouseleave', () => { away = true; }); root.addEventListener('mouseenter', back); window.addEventListener('keydown', back, true);
window.addEventListener('keydown', e => { if (e.altKey && e.key === 'F4') { e.preventDefault(); shut(); } }, true);
// 画面の読み直し・前の画面へ戻る・ファイルを落として開く、を止める（起きると VBA とのつながりが切れて、フォームが固まる）
window.addEventListener('keydown', e => {
  const k = e.key.toLowerCase(), c = e.ctrlKey && !e.altKey;
  if (k === 'f5' || k === 'browserback' || k === 'browserforward' || k === 'browserrefresh' || (e.altKey && (k === 'arrowleft' || k === 'arrowright')) || (c && 'rpsguojf'.includes(k) && k.length === 1)) e.preventDefault();
}, true);
for (const t of ['mousedown', 'mouseup', 'auxclick']) window.addEventListener(t, e => { if (e.button === 3 || e.button === 4) e.preventDefault(); }, true);
for (const t of ['dragover', 'drop']) window.addEventListener(t, e => { if (Array.from(e.dataTransfer?.types || []).some(v => v === 'Files' || v === 'text/uri-list')) { e.preventDefault(); e.dataTransfer.dropEffect = 'none'; } }, true);
window.addEventListener('contextmenu', e => { if (!e.target.closest?.('input, textarea')) e.preventDefault(); });
root0.spellcheck = false;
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


_TONE_NAMES = (('blue', 'ブルー'), ('green', 'グリーン'), ('cream', 'クリーム'), ('orange', 'オレンジ'),
               ('brown', 'ブラウン'), ('wine', 'ワイン'), ('purple', 'パープル'), ('gray', 'グレー'))


def turbo_tone_table():
    """題の帯の「色を選ぶ」に並べる 8 色（画面の動きが読む形）"""
    return json.dumps({k: {'n': n, 'c': _TURBO_THEMES[k]['tint']} for k, n in _TONE_NAMES}, ensure_ascii=False, separators=(',', ':'))


def turbo_screen_mark():
    """どの画面にも共通の様式と動きの版（中身が変わったらランタイムを入れ直すための印）"""
    return hashlib.md5((_TURBO_CSS + _TURBO_TINT_CSS + _TURBO_JS + _TURBO_BAND + turbo_tone_table()).encode('utf-8')).hexdigest()[:8]


def turbo_full_runtime_source():
    """ランタイム＋どの画面にも共通の様式（CSS）と動き（JavaScript）"""
    css, css_expr = _text_to_vba_functions('様式の文', _screen_css_common())
    tint, tint_expr = _text_to_vba_functions('色の文', _TURBO_TINT_CSS)
    js, js_expr = _text_to_vba_functions('動きの文', _TURBO_JS)
    band, band_expr = _text_to_vba_functions('帯の文', _TURBO_BAND)
    tones, tones_expr = _text_to_vba_functions('配色の文', turbo_tone_table())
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
        "' 選べる 8 色（地・線・淡い線・タブ・選んだ所・濃い線・指した所）",
        'Private Function 配色の表() As String',
        '    配色の表 = ' + tones_expr,
        'End Function',
        '',
        "' 題の帯と、便りを受け皿へ足す手（フォームを実行 が、どの画面の頭にも入れる）",
        'Private Function 画面の帯() As String',
        '    画面の帯 = ' + band_expr,
        'End Function',
    ] + tones + css + tint + js + band
    return src.rstrip('\r\n') + '\r\n' + '\r\n'.join(body) + '\r\n'


def turbo_folder_expr(wb_path, folder):
    """--folder の指定を、VBA に書く式と本当の場所にする（式, 場所, だめな訳）。ブックの下のフォルダなら、ブックごと移しても効く式にする"""
    name = str(folder or '').strip().strip('"').replace('/', '\\').rstrip('\\')
    if not name or name in ('.', '..'):
        return None, None, '--folder には、画面に見せる専用のフォルダの名前を書いてください（例: --folder 画面）'
    if re.fullmatch(r'[A-Za-z]:', name):
        return None, None, f'{name}\\ を丸ごと画面に見せることはできません。専用のフォルダを作って指定してください'
    if not os.path.isabs(name) and re.match(r'(?i)https?:', str(wb_path)):
        return None, None, 'ブックが OneDrive などの https の場所にあるので、フォルダは C:\\ から始まる場所で指定してください'
    try:
        name.encode('cp932')
    except UnicodeEncodeError:
        return None, None, f'フォルダの名前に、VBA に書けない文字があります: {name}'
    full = os.path.normpath(name if os.path.isabs(name) else os.path.join(wb_path, name))
    home, low = os.path.normpath(str(wb_path)).lower(), full.lower()
    if (home + '\\').startswith(low.rstrip('\\') + '\\'):
        return None, None, f'ブックの入っているフォルダごと画面に見せることになります。専用のフォルダを作って指定してください: {full}'
    if low.startswith(home.rstrip('\\') + '\\'):
        return 'ThisWorkbook.Path & ' + _vb_quote_flat('\\' + full[len(home.rstrip('\\')) + 1:]), full, None
    return _vb_quote_flat(full), full, None


_TURBO_OPEN_CALL = re.compile(r'(?m)^    TurboWV2\.フォームを実行 (?:[^\r\n]* _\r?\n)*[^\r\n]*')


def show_turbo_folder(vba_src, expr):
    """生成モジュールの「窓を開く行」の最後に、見せるフォルダを足す（仮の https で開く形になる）"""
    hits = list(_TURBO_OPEN_CALL.finditer(vba_src))
    if len(hits) != 1:
        raise ValueError(f'窓を開く行が 1 つに決まりません（{len(hits)} か所）')
    at = hits[0].end()
    return vba_src[:at] + ', _\r\n        ' + expr + vba_src[at:]


def shown_turbo_folder(vba_src):
    """生成モジュールが今渡している 見せるフォルダ の式（無ければ None）"""
    m = _TURBO_OPEN_CALL.search(vba_src or '')
    last = m.group(0).splitlines()[-1].strip() if m else ''
    return last if re.fullmatch(r'(?:ThisWorkbook\.Path & )?"[^"]*\\[^"]*"', last) else None


def _tell_turbo_folder(full, before):
    """見せるフォルダの報告。無ければ作る"""
    if full:
        made = not os.path.isdir(full)
        os.makedirs(full, exist_ok=True)
        print(f'画面に見せるフォルダ: {full}{"（無かったので作りました）" if made else ""}。ブックを移す・配るときは一緒に')
    elif before:
        print(f'注意: 前は 見せるフォルダ（{before}）を渡していましたが、今回は渡していません。続けるなら --folder を付けて作り直してください')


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
    funcs, steps = [], []
    for n, p in enumerate(parts):
        if isinstance(p, tuple):
            steps.append(p[0])
        elif p:
            short = ' & '.join(_text_to_vba_exprs(p))
            if len(short.encode('cp932', errors='replace')) <= 300:       # 共通の所のあいだの短い切れ端は、その場に書く
                steps.append(short)
                continue
            f, e = _text_to_vba_functions('TB_画面の文' + chr(ord('A') + n), p)
            funcs += f
            steps.append(e)
    body = ['', "' --- 画面（HTML）。共通の様式と動きは TurboWV2 が持つ ---", 'Private Function TB_画面() As String', '    Dim 文 As String']
    body += [f'    文 = 文 & {x}' for x in steps] + ['    TB_画面 = 文', 'End Function'] + funcs
    return vba_src.replace(path_expr, 'TB_画面()').rstrip('\r\n') + '\r\n' + '\r\n'.join(body) + '\r\n'


SETTINGS_SHEET = 'フォームの設定'


def _as_designer_code(code):
    """呼び元の書き換え後（TurboWV2 の設定の手）を、元の Designer の形に読み替える。
    作り直しと2枚目の変換で、残す設定の欄の見分けを落とさない（落とすと合言葉などがコードに焼き込まれる）"""
    arg = r'((?:[^,()"\r\n]|"[^"\r\n]*"|\((?:[^()"\r\n]|"[^"\r\n]*"|\([^()\r\n]*\))*\))+)'
    code = re.sub(r'(?i)TurboWV2\s*\.\s*設定の置き場\(' + arg + r',' + arg + r'\)',
                  r'\1.VBProject.VBComponents(\2).Designer', code)
    code = re.sub(r'(?i)TurboWV2\s*\.\s*設定を書く\s+(\w+)\s*,' + arg + r',' + arg + r',', r'\1.Controls(\3).Text =', code)
    return re.sub(r'(?i)TurboWV2\s*\.\s*設定の値\(\s*(\w+)\s*,' + arg + r',' + arg + r'\)', r'\1.Controls(\3).Text', code)


def find_settings_controls(codes, controls):
    """フォームが自分の Designer に焼いて残している TextBox の名前。
    「d = ….Designer」の d.Controls(式) に渡る部品名を、式の中の変数をさかのぼって集める"""
    codes = [_as_designer_code(x) for x in codes]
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
            wb.Application.Run(f"{_book_ref(wb)}{TURBO_RUNTIME_NAME}.完全に片付ける")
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
    return {'name': f.Name, 'module': module, 'macro': macro, 'pubs': pubs, 'pub_procs': pub_procs, 'controls': ctls,
            'filter': bool(_filter_box(parse_form_code(_comp_code(f))[1]))}


def _names_used_outside(owner, comp, code, module_name=''):
    """元のフォームの Public のうち、ほかのモジュールから呼ばれている名前。
    一度変換した後は呼び元が module_name（TB_…）を指しているので、それも同じフォームとして数える"""
    pubs, pub_procs = _public_names(code)
    names = pubs | pub_procs
    found = set()
    if owner is None or not names:
        return found
    aliases = [comp.Name] + ([module_name] if module_name else [])
    form_rx = re.compile(r'(?<![\w.])(?:' + '|'.join(map(re.escape, aliases)) + r')(?!\w)', re.I)
    for c in owner.VBProject.VBComponents:
        if c.Name in aliases or len(found) == len(names):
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
        body[:], hidden = _human_modules(body)
        changed.extend((proc, a, b) for a, b in hidden)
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
        # シートを絞る窓を開いて終わる手続きは、窓を出したままシートを触れる形（モードレス）で開く。続きのある手続きは、閉じるまで待つ
        last = next((k for k in range(len(new) - 1, -1, -1) if _code_and_note(new[k])[0].strip()), None)
        if last is not None and any(v.get('filter') and _code_and_note(new[last])[0].strip() == f"{v['module']}.TB_開く False" for v in info.values()):
            new[last] = new[last].replace('.TB_開く False', '.TB_開く True', 1)
            changed[-1] = (*changed[-1][:2], new[last].strip())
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
        if res.get('ok') is False:      # 重いときに、通る行まで落ちたと返ることがある（2026-12-25）。行をコメントにする前に、もう一度確かめる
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


def _book_ref(wb):
    """Run に渡すブックの名（名前の中の ' は 2 つ重ねる）"""
    return "'" + str(wb.Name).replace("'", "''") + "'!"


def _resolve_turbo_macro(wb, target):
    """フォーム名またはマクロ名から 'BookName'!Module.OpenMacro を解決する"""
    if '!' in target or '.' in target:
        return target if '!' in target else f"{_book_ref(wb)}{target}"
    ident = turbo_ident(target, 'フォーム')
    mod_cand = f'TB_{ident}'[:31]
    mac_cand = f'{ident}をターボで開く'
    names = {c.Name.lower(): c.Name for c in wb.VBProject.VBComponents}
    if mod_cand.lower() in names:
        return f"{_book_ref(wb)}{names[mod_cand.lower()]}.{mac_cand}"
    # 何枚ものフォームを 1 モジュールにまとめた後は、開くマクロの名前で全部の標準モジュールから探す。最後はマクロ名そのまま
    texts = []
    for c in wb.VBProject.VBComponents:
        if c.Type == 1:
            cm = c.CodeModule
            texts.append((c.Name, cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''))
    for mac in (mac_cand, target):
        for mod_name, txt in texts:
            if re.search(rf'(?im)^\s*Public\s+Sub\s+{re.escape(mac)}\s*\(', txt):
                return f"{_book_ref(wb)}{mod_name}.{mac}"
    return f"{_book_ref(wb)}{target}"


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
        xl.Run(f"{_book_ref(wb)}{TURBO_RUNTIME_NAME}.完全に片付ける")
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
            xl.Run(f"{_book_ref(wb)}{TURBO_RUNTIME_NAME}.完全に片付ける")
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


def _line_edits(old, new):
    """行の並び old を new にする差し替え [(開始行(1 始まり), 消す行数, [入れる行])]。下から順（番号がずれないように）"""
    ops = difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes()
    return [(i1 + 1, i2 - i1, new[j1:j2]) for tag, i1, i2, j1, j2 in reversed(ops) if tag != 'equal']


def _apply_line_edits(cm, edits):
    """変わる行だけを差し替える。丸ごと入れ直すと、見えない Attribute 行（ショートカットキー）が消える"""
    for start, ndel, lines in edits:
        if ndel:
            cm.DeleteLines(start, ndel)
        if lines:
            cm.InsertLines(start, '\r\n'.join(lines))


def find_form_callers(wb, forms):
    """同じブックで「フォーム名.～」と呼んでいる所（読むだけ）→ (替わる所 [(部品.手続き, 前, 後)], 手で直す所 [(部品, 行)], 書き替える [(部品, 前の行, 後の行)])"""
    changed, left, todo = [], [], []
    for c in wb.VBProject.VBComponents:
        if c.Name.lower() == TURBO_RUNTIME_NAME.lower():
            continue
        old = _comp_code(c)
        if not old or _TURBO_GEN_MARK in old[:1500]:
            continue
        if int(c.Type) == 3:          # 変換していないほかの UserForm は触らず、知らせるだけ
            if c.Name not in forms:
                for name in forms:
                    if re.search(r'(?i)(?<![\w.])' + re.escape(name) + r'\s*\.\s*Show(?!\w)', old):
                        left.append((c.Name, f'{name}.Show（UserForm の中の呼び出し）'))
            continue
        new, swaps, rest = translate_outside_callers(old, forms)
        left.extend((f'{c.Name}.{p}', ln) for p, ln in rest)
        if new == old:
            continue
        changed.extend((f'{c.Name}.{p}', a, b) for p, a, b in swaps)
        todo.append((c, old.split('\r\n'), new.split('\r\n')))
    return changed, left, todo


def rewrite_form_callers(xl, wb, forms):
    """同じブックの標準・クラス・シートのモジュールで「フォーム名.～」と呼んでいる所を、変換した窓の手へ替える。
    全体コンパイルが通らなければ全部戻す。→ (替えた [(部品.手続き, 前, 後)], 手で直す所 [(部品, 行)], 控えのパス, 戻した理由)"""
    from vbam_vba import _compile_vbproject
    changed, left, todo = find_form_callers(wb, forms)
    if not todo:
        return changed, left, None, None
    os.makedirs(BACKUP_DIR, exist_ok=True)
    backup = os.path.join(BACKUP_DIR, f'{os.path.splitext(wb.Name)[0]}_呼び出し元_{time.strftime("%Y%m%d_%H%M%S")}.txt')
    Path(backup).write_text(''.join(f"===== {c.Name} =====\n" + '\n'.join(old) + '\n' for c, old, _ in todo), encoding='utf-8')
    for c, old, new in todo:
        _apply_line_edits(c.CodeModule, _line_edits(old, new))
    res = _compile_vbproject(xl, wb) or {}
    if res.get('ok') is False:
        for c, old, _new in todo:
            _apply_line_edits(c.CodeModule, _line_edits(_comp_code(c).split('\r\n'), old))
        return [], left, backup, str(res.get('detail') or 'コンパイルが通りません')
    return changed, left, backup, None


def _turbo_target(xl, wb, args):
    """変換する相手と、できる物の名前を決める（読むだけ）→ (相手, 断る理由)"""
    form_name = args.posargs[0]
    comp, owner = _find_userform(xl, wb, form_name)
    if comp is None:
        return None, f"UserForm '{form_name}' が見つかりません"
    if comp.Designer is None:
        return None, f"UserForm '{comp.Name}' が表示中またはメモリロード中のためデザイナーを読めません（閉じてから実行してください。ランタイムだけ更新するなら turbo-module で即反映できます）"
    base = getattr(args, 'name', None) or comp.Name
    ident = turbo_ident(base, 'フォーム')
    t = SimpleNamespace(comp=comp, owner=owner, owner_name=owner.Name if owner is not None else wb.Name, base=base,
                        module_name=f'TB_{ident}'[:31], open_macro=f'{ident}をターボで開く', dispatch_macro=f'{ident}のターボ窓口',
                        html_file=_html_filename(base + '_turbo'))
    for nm in (t.module_name, t.open_macro, t.dispatch_macro):
        why = check_vba_identifier(nm)
        if why:
            return None, f'{why}（--name で名前を変えてください）'
    same = next((c for c in wb.VBProject.VBComponents if c.Name.lower() == t.module_name.lower()), None)
    if same is not None and _MODERN_GEN_MARK in _comp_code(same)[:1500]:
        return None, f'モジュール {t.module_name} は turbo-build で作ったフォームが使っています（--name で名前を変えてください）'
    return t, None


def _plan_turbo_form(wb, t, args, theme, write=True):
    """UserForm を読み、できるコードと画面を組む。変換と見積もりが同じここを通る。
    write=False（見積もり）は、設定の値の移し・TurboWV2 の取り込みと、それを使う絵の取り出しをしない＝ブックに何も書かない → (組んだ物, 断る理由)"""
    import form_inspect
    comp, owner = t.comp, t.owner
    info = form_inspect.get_form_info(comp)
    controls = form_inspect.collect_controls(comp)
    info, controls = enrich_form_and_controls(comp, info, controls)
    try:
        info['tag'] = str(comp.Properties('Tag').Value or '')
    except Exception:
        info['tag'] = ''
    code = _comp_code(comp)
    # シートを絞るだけの窓は、出したまま結果を見て回れるよう常駐にする
    resident = bool(getattr(args, 'resident', False) or (info.get('show_modal') is False) or _filter_box(parse_form_code(code)[1]))
    active_set = set(getattr(args, '_active', ()) or ()) | {comp.Name}
    active_mods = dict(getattr(args, '_active_mods', None) or {})
    active_mods[comp.Name] = (t.module_name, t.open_macro)
    child_forms, child_comps = _collect_child_forms(wb, owner, comp, code, active_set, active_mods)

    # 設定の欄の値はブックのシートへ移し、コードにも画面にも書かない（合言葉などが写らないように）
    settings = find_settings_controls([_comp_code(c) for c in (owner or wb).VBProject.VBComponents], controls)
    moved = store_form_settings(wb, comp.Name, {c['name']: c.get('value') for c in controls if c['name'] in settings}) if write else sorted(settings)
    for c in controls:
        if c['name'] in settings:
            c['value'] = ''

    st = ensure_turbo_runtime(wb) if write else 'same'
    if st == 'failed':
        return None, f'{TURBO_RUNTIME_NAME} の導入に失敗しました'

    # 絵の取り出しは TurboWV2 の手を使うので、入れた後に
    if write:
        missed = [f'{x} の絵' for x in load_form_pictures(wb, info, controls)]
    else:
        kinds = {c['name']: c.get('type') for c in controls}
        missed = [f'{n} の絵' for n, obj in (info.pop('pictures', None) or {}).items() if n and kinds.get(n, 'Image') not in _PICTURE_KINDS and _has_picture(obj)]
    missed += [f'{c["name"]}（{c.get("type")}）' for c in controls if c.get('type') and c['type'] not in (*_CTL_TYPES, 'Page')]

    pad_px = max(0, int(getattr(args, 'pad', 0) or 0))
    vba_src, event_meta, controls, used_children = build_turbo_module(
        t.module_name, t.open_macro, t.dispatch_macro, t.html_file, comp.Name, info, controls, code,
        resident=resident, child_forms=child_forms, as_child=bool(getattr(args, '_as_child', False)), pad=pad_px,
        exposed=_names_used_outside(owner, comp, code, t.module_name), settings=settings,
    )
    clean_text = getattr(args, 'clean_text', None)
    align_flag = bool(getattr(args, 'align', False))
    font_up = max(0.0, float(getattr(args, 'font_up', 0) or 0))
    html_doc, w_px, h_px = build_turbo_html(
        str(info.get('caption') or t.base), info, controls, event_meta,
        theme=theme, clean_text=clean_text, align=align_flag, pad=pad_px, font_up=font_up,
    )
    return SimpleNamespace(
        info=info, controls=controls, code=code, resident=resident, active_set=active_set, active_mods=active_mods,
        child_forms=child_forms, child_comps=child_comps, moved=moved, runtime=st, missed=missed, vba_src=vba_src, event_meta=event_meta,
        used_children=used_children, html_doc=html_doc, w_px=w_px, h_px=h_px, pad=pad_px, clean_text=clean_text, align=align_flag, font_up=font_up,
        lost=event_meta.get('__form__', {}).get('lost') or [], left=event_meta.get('__form__', {}).get('left') or [],
        left_why=event_meta.get('__form__', {}).get('left_why') or []), None


def cmd_turbo_from_userform(args):
    """UserForm を VBA ターボ（WebView2 専用）へ変換し、VBE 全体コンパイルまで保証する"""
    t0 = time.time()
    if not args.posargs:
        print('使い方: turbo-from-userform <フォーム名> [--name 名前] [--theme 名前] [--resident] [--with-modules] [--embed] [--folder 見せるフォルダ] [--overwrite] [--png] [--test] [--keep-callers]')
        return False
    theme = (getattr(args, 'theme', None) or 'standard').strip().lower()
    if theme not in _TURBO_THEMES:
        print(f'エラー: テーマ「{theme}」はありません（選べるテーマ: {_TURBO_THEME_WORDS}）')
        return False
    xl, wb = get_workbook(None)
    if not wb.Path:
        print('エラー: 先にブックを保存してください（HTML を同じフォルダに置きます）')
        return False
    t, why = _turbo_target(xl, wb, args)
    if t is None:
        print(f'エラー: {why}')
        return False
    comp, owner, owner_name = t.comp, t.owner, t.owner_name
    module_name, open_macro, html_file = t.module_name, t.open_macro, t.html_file
    embed = bool(getattr(args, 'embed', False))
    folder = getattr(args, 'folder', None)
    folder_expr = folder_full = None
    if folder is not None:
        folder_expr, folder_full, why = turbo_folder_expr(wb.Path, folder)
        if why:
            print(f'エラー: {why}')
            return False
    folder_before = next((shown_turbo_folder(_comp_code(c)) for c in wb.VBProject.VBComponents if c.Name.lower() == module_name.lower()), None)
    html_path = os.path.join(wb.Path, html_file)
    if not embed and os.path.exists(html_path):
        if not getattr(args, 'overwrite', False):
            print(f'エラー: {html_path} が既にあります（上書きするなら --overwrite）')
            return False
        os.makedirs(BACKUP_DIR, exist_ok=True)
        bk = os.path.join(BACKUP_DIR, f'{os.path.splitext(html_file)[0]}_{time.strftime("%Y%m%d_%H%M%S")}.html')
        shutil.copy2(html_path, bk)
        print(f'前の HTML の控え: {bk}')

    plan, why = _plan_turbo_form(wb, t, args, theme)
    if plan is None:
        print(f'エラー: {why}')
        return False
    info, controls, resident, active_set, active_mods = plan.info, plan.controls, plan.resident, plan.active_set, plan.active_mods
    child_forms, child_comps, used_children = plan.child_forms, plan.child_comps, plan.used_children
    moved, st, missed, vba_src, event_meta = plan.moved, plan.runtime, plan.missed, plan.vba_src, plan.event_meta
    html_doc, w_px, h_px = plan.html_doc, plan.w_px, plan.h_px
    clean_text, align_flag, pad_px, font_up = plan.clean_text, plan.align, plan.pad, plan.font_up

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
            clean_text=clean_text, align=align_flag, pad=pad_px, font_up=font_up,
            overwrite=True, png=False, test_flag=False, embed=embed, folder=folder,
            _active=active_set, _active_mods=active_mods, _as_child=True, _skip_compile=True,
        )
        if cmd_turbo_from_userform(sub_ns):
            converted_children.append(f"{cfn} → {cinfo['module']}.{cinfo['macro']}")

    with_mods = bool(getattr(args, 'with_modules', False))
    vba_src, deps, copied, foreign = _resolve_cross_book_deps(owner, wb, comp, vba_src, with_modules=with_mods)

    if folder_expr:
        vba_src = show_turbo_folder(vba_src, folder_expr)
    if embed:
        vba_src = embed_turbo_screen(
            vba_src, html_file, html_doc,
            _TURBO_THEMES[theme]['meta'].get('bg') or info.get('back_color') or '#f0f0f0', w_px, h_px, theme=theme)
    else:
        Path(html_path).write_text(html_doc, encoding='utf-8')
    ev_name, ev_source = event_meta.get('__form__', {}).get('event_class') or (('TBE_' + module_name[3:])[:31], None)
    if not _replace_event_class(wb, ev_name, ev_source):
        print(f'エラー: イベントの受け口 {ev_name} と同じ名前のモジュールが既にあります')
        return False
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
    _tell_turbo_folder(folder_full, folder_before)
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
    lost, left = plan.lost, plan.left
    if left:
        print(f'HTML の窓に当たる物が無く、動かない行 ({len(left)} 本):')
        for p, ln in left[:10]:
            print(f'  - {p}: {ln}')
        if len(left) > 10:
            print(f'  …ほか {len(left) - 10} 本（全部の行と理由・直し方は turbo-estimate {comp.Name}）')
    if lost:
        print(f'動かないイベント ({len(lost)} 本・画面につなぐ先が無い): ' + '・'.join(lost))
    if missed:
        print(f'画面に写せなかった物 ({len(missed)} 個): ' + '・'.join(missed))
    if compile_err:
        print(f'全体コンパイル: NG（{compile_err}）')
        return False
    print('全体コンパイル: PASS')

    # 呼んでいる側の書き換え（命令から直に呼んだときだけ。check・palette・子フォームでは触らない）
    if not getattr(args, 'keep_callers', True) and owner_name == wb.Name:
        forms = {comp.Name: form_ref_info(comp, (module_name, open_macro))}
        have = {c.Name.lower() for c in wb.VBProject.VBComponents}
        forms.update({n: child_forms[n] for n in used_children
                      if n in child_forms and child_forms[n]['module'].lower() in have})
        swapped, rest, backup, reverted = rewrite_form_callers(xl, wb, forms)
        if reverted:
            print(f'呼び出し元の書き換え: 戻しました（{reverted}）。{comp.Name}.Show の所は手で直してください')
        elif swapped:
            print(f'呼び出し元を {len(swapped)} か所書き換えました（前の中身の控え: {backup}）:')
            for where, a, b in swapped[:10]:
                print(f'  - {where}: {a} → {b}')
        if rest:
            print(f'手で直す所 ({len(rest)} 件): ' + '／'.join(f'{w}: {ln}' for w, ln in rest[:8]))

    ok = True
    if getattr(args, 'png', False):
        ok = cmd_turbo_shot(SimpleNamespace(posargs=[f'{module_name}.{open_macro}'], out_opt=None)) and ok
    if getattr(args, 'test_flag', False):
        ok = cmd_turbo_test(SimpleNamespace(posargs=[f'{module_name}.{open_macro}'], click=[], key=[], set_vals=[], keep=False)) and ok
    return ok


# ============================================================
#  変換の見積もり（turbo-estimate）: 何も書かずに、変換するとどうなるかを 1 枚で返す
# ============================================================

# 通らない行の訳と直し方。(_why_left の札, 元の行の形, 訳, 直し方)。上から見て初めに当たった物を使う。
# 直し方に書いた形は、test_turbo.py の test_estimate_advice_really_converts が、本当に変換に通ることを確かめている
_LEFT_ADVICE = [
    ('', r'\bControls\s*\.\s*Add\b', '動いている間に部品を足す手は、HTML の窓にありません。', '部品をはじめからフォームに置いて Visible を False にしておき、ここでは「部品.Visible = True」にします。'),
    ('', r'\bControls\s*\.\s*(?:Remove|Clear)\b', '動いている間に部品を消す手は、HTML の窓にありません。', '消す代わりに「部品.Visible = False」にします。'),
    ('', r'\bCallByName\b', '性質の名前を文字で渡して部品を動かす書き方は、HTML の窓の部品には使えません。', '「部品.Text = 値」のように直に書きます。性質がいくつかに分かれるなら Select Case で書き分けます。'),
    ('', r'\bSavePicture\b', '画面に出している絵は、ファイルに保存できません。', '元の絵のファイルがあれば、FileCopy で写します。'),
    ('Me', r'^\s*Load\s+Me\b', '自分を読み込む手は要りません（開いた時点で読み込みは済んでいます）。', 'この行を消します。'),
    ('Me の先', r'\bPicture\s*=', 'フォームの地の絵を、動いている間に替える手はありません。', 'フォームいっぱいの Image を一番後ろに置き、「Image1.Picture = LoadPicture(…)」にします。'),
    ('Me の先', r'\b(?:Copy|Cut|Paste|WhatsThisMode|Move|PrintForm)\b', 'フォームごと写し取る・貼る・質問モードにするなどの手は、HTML の窓にありません。', 'この行を消します。字を写すだけなら「TextBox1.Copy」のように部品に対して書きます。'),
    ('Me の先', '', 'HTML の窓のコードは標準モジュールに入るので、「Me.～」で自分の手続きや変数、フォームの細かい性質を呼べません。', '自分の手続きや変数なら、頭の「Me.」を取って名前だけで呼びます。'),
    ('Me', '', 'HTML の窓は UserForm の「物」ではないので、Me を渡したり変数に入れたりできません。', 'Me を渡さずに、要る値（TextBox1.Text など）だけを渡します。部品を触る処理は、このフォームの中の手続きに移します。'),
    ('出来事', '', 'HTML の窓からは、自分で作った出来事（Event）を起こせません。', '出来事で知らせていた相手の手続きを標準モジュールに移し、ここで直に呼びます。'),
    ('ボタンの値', '', '値を入れてボタンを押したことにする書き方は、HTML の窓では通りません。', '「CommandButton1_Click」のように、押したときの手続きを直に呼びます。'),
    ('引数の部品', '', 'この手続きは部品を引数で受け取りますが、呼ぶ側に、部品の名前が決まらない渡し方（変数・Me.Controls(…) など）があります。', '呼ぶ側を全部「手続き名 TextBox1」のように部品の名前で書くか、部品の名前を文字で受け取って「Me.Controls(名前).BackColor」のように使います。'),
    ('部品を渡す', r'^\s*(?!Set\b|If\b|ElseIf\b|Dim\b)(?:Call\s+)?\w+', '部品そのものを渡していますが、渡す先が Object などで受けるため、HTML の窓の部品（物ではなく画面の絵）は渡せません。', '部品の名前を文字で渡し（例: 手続き名 "TextBox1"）、受ける側は「Me.Controls(名前).BackColor」のように使います。'),
    ('部品を渡す', r'\bIs\b', '部品どうしを Is で比べる書き方は、HTML の窓の部品には使えません。', '「Me.ActiveControl.Name = "TextBox1"」のように、名前の文字で比べます。'),
    ('部品を渡す', '', '部品を、クラスや配列の「物」の入れ物に入れることはできません。', '部品の名前を文字で持っておき、使うところで「Me.Controls(名前).Text」のように引きます。クラスで出来事を受けていたなら、部品ごとの手続き（TextBox1_Change など）に分けます。'),
    ('部品', r'\.\s*Pages\s*\([^)]*\)\s*\.\s*Controls\b', 'ページの中の部品を、ページ経由で呼ぶ書き方は通りません。', '部品の名前を直に書きます（ページの中でも「TextBox1.Text」で届きます）。'),
    ('部品', r'^\s*Set\b.*\.\s*(?:Pages|Tabs)\s*\(', 'ページやタブそのものを変数に入れることはできません。', '変数に入れずに「MultiPage1.Pages(0).Caption」のように、その場で書きます。'),
    ('部品', r'^\s*Set\b.*\.\s*Controls\s*$', '枠の中の部品の集まりを、変数に入れることはできません。', '「For Each c In Frame1.Controls」のように、その場で回します。'),
    ('部品', r'\.\s*Parent\b', '部品の入れ物（Parent）をたどる手はありません。', '入れ物の名前は決まっているので、「Frame1」のように名前を直に書きます。'),
    ('部品', r'\.\s*ActiveControl\b', '枠ごとの「今いる部品」は聞けません。', '「Me.ActiveControl.Name」（窓全体の今いる部品）に替えます。'),
    ('部品', r'\.\s*ControlSource\b', '部品とセルを結びつけたままにする性質（ControlSource）は、HTML の窓にありません。', 'UserForm_Initialize で「TextBox1.Text = Range("A1").Value」、決定のボタンで「Range("A1").Value = TextBox1.Text」と、読みと書きを分けて書きます。'),
    ('部品', r'\.\s*Font\s*=', '字の設定をまるごと移すことはできません。', '「Label1.Font.Size = 12」「Label1.Font.Bold = True」のように、要る物を一つずつ書きます。'),
    ('部品', r'\.\s*(?:CurX|CurTargetX|CurTargetY|CurY)\b', '字の欄の中の、印の場所を長さで聞く手はありません。', '何文字目かでよければ「TextBox1.SelStart」を使います。'),
    ('部品', r'\.\s*(?:CanPaste|CanUndo|CanRedo)\b', '貼り付けや元に戻すができるかを聞く手はありません。', 'この確かめを外します（貼る字が無いときの Paste は何も起きないだけです）。'),
    ('部品', r'\.\s*(?:Repaint|Scroll|SetDefaultTabOrder)\b', 'この手は HTML の窓では要りません（描き直しは自動です）。', 'この行を消します。隠れた部品を見せたいなら「部品.SetFocus」にします。'),
    ('部品', r'\.\s*PrintForm\b', '画面をそのまま印刷する手はありません。', '印刷したい中身をシートに書き、「ActiveSheet.PrintOut」で印刷します。'),
    ('', '', 'この部品のこの性質（手）に当たる物が、HTML の窓にありません。', 'この行が無くても困らなければ消します。値が要るなら Text・Value・ListIndex などの普段使う性質から作ります。'),
]

_LOST_ADVICE = [
    (r'_MouseMove$', 'マウスを動かすたびに呼ばれる出来事はつないでいません。', '乗せたときに色を変えるだけなら要りません（ボタンの色は窓が自分で変えます）。説明を出すなら ControlTipText を使います。'),
    (r'_(?:KeyUp|KeyPress|MouseUp|MouseDown)$', 'この部品のこの出来事は、窓につなぐ先がありません。', 'Click や KeyDown の手続きに移します。'),
    (r'_(?:Resize|Layout)$', '窓や枠の大きさは、中身に合わせて決まったままです。', '大きさに合わせて部品を並べ直す手続きなら要りません。'),
    (r'_(?:Scroll|Zoom)$', '窓の巻き上げや拡大は、画面の側が自分でします。', 'たいてい要りません。巻いたときに何かを読み込んでいるなら、ボタンに移します。'),
    (r'_(?:BeforeDragOver|BeforeDropOrPaste)$', '部品へ引いて落とす出来事は、窓につなぐ先がありません。', '「選ぶ」ボタンを置き、その Click で同じことをします。'),
    (r'_(?:AddControl|RemoveControl)$', '動いている間に部品を足す・消すことが無いので、起きません。', 'この手続きは要りません。'),
    ('', 'この出来事は、窓につなぐ先がありません。', 'WithEvents で部品を受けているなら、「部品の名前_Click」のように部品ごとの手続きに分けます。'),
]

# [Turbo省略] で省く行のうち、見た目の補助でなく、はたらきが無くなる物
_SKIP_MATTERS = [
    (r'(?i)\bPrintForm\b', '画面の印刷（PrintForm）はしません。印刷するなら、中身をシートに書いて PrintOut で印刷します。'),
    (r'(?i)(?:^|\bMe\s*\.\s*)Enabled\s*=', '窓全体を押せなくする（Me.Enabled）はしません。押させたくないボタンごとに Enabled = False にします。'),
    (r'(?i)\b(?:Undo|Redo)\w*\b', '元に戻す（UndoAction など）はしません。字の欄の中なら Ctrl+Z が使えます。'),
    (r'(?i)\bIMEMode\s*=', '途中で日本語入力の入り切りを替える行は省きます。はじめから決まっているなら、フォームの部品の IMEMode で決めておきます。'),
    (r'(?i)\b(?:BoundColumn|TextColumn)\s*=', '途中で BoundColumn・TextColumn を替える行は省きます。フォームの部品の側で決めておきます。'),
]


def _advice(table, *keys):
    for row in table:
        if (len(row) == 3 or row[0] in ('', keys[1])) and re.search(row[-3], keys[0], re.I):
            return row[-2], row[-1]
    return '', ''


def _find_source_line(code, proc, src):
    """変換の返事の行（With をほどき、引数の部品を名前に替えた後の形）が、元のコードのどこか → (元の手続き名, 行番号, 元の行)。
    分からなければ行番号は 0"""
    lines, spans, cur = code.replace('\r\n', '\n').split('\n'), [], None
    for i, ln in enumerate(lines):
        m = _PROC_HEAD.match(ln) if cur is None else None
        if m:
            cur = (m.group(3), i)
        elif cur and _PROC_END.match(ln):
            spans.append((*cur, i))
            cur = None
    names = [x for x in spans if x[0].lower() == proc.lower()] or \
        sorted((x for x in spans if proc.lower().startswith(x[0].lower() + '_')), key=lambda x: -len(x[0]))[:1]
    if not names:
        return proc, 0, src
    name, a, b = names[0]

    def flat(t):
        return re.sub(r'\s+', '', t).lower()
    best = (0.0, 0, src)
    i = a + 1
    while i < b:
        k = i
        while lines[k].rstrip().endswith(' _') and k + 1 < b:
            k += 1
        text = _join_logical_lines(lines[i:k + 1])[0].strip()
        if text and not text.startswith("'"):
            r = 1.0 if flat(text) == flat(src) else difflib.SequenceMatcher(None, flat(text), flat(src)).ratio()
            if r > best[0]:
                best = (r, i + 1, text)
        i = k + 1
    return (name, best[1], best[2]) if best[0] >= 0.5 else (name, 0, src)


def estimate_turbo_form(xl, wb, args):
    """変換と同じ道（_plan_turbo_form）を、書き込みだけ止めて通す。使われる子フォームも変換と同じ順に見る
    → 1 フォーム 1 件の並び（はじめの 1 件が頼まれたフォーム）。変換できないときは [] と、その訳"""
    theme = (getattr(args, 'theme', None) or 'standard').strip().lower()
    if theme not in _TURBO_THEMES:
        raise ValueError(f'テーマ「{theme}」はありません（選べるテーマ: {_TURBO_THEME_WORDS}）')
    saved, out = bool(wb.Saved), []

    def one(a):
        t, why = _turbo_target(xl, wb, a)
        if t is None:
            raise ValueError(why)
        p, why = _plan_turbo_form(wb, t, a, theme, write=False)
        if p is None:
            raise ValueError(why)
        _src, deps, _copied, foreign = _resolve_cross_book_deps(t.owner, wb, t.comp, p.vba_src)
        procs = parse_form_code(p.code)[1]
        out.append(SimpleNamespace(
            name=t.comp.Name, owner=t.owner_name, target=t, plan=p, left=p.left, left_why=p.left_why, lost=p.lost, missed=p.missed, deps=deps, foreign=foreign,
            skipped=[m.group(1).strip() for m in re.finditer(r"(?m)' \[Turbo省略\]([^\r\n]*)", p.vba_src) if m.group(1).strip()],
            n_lines=sum(1 for ln in p.code.splitlines() if ln.strip() and not ln.strip().startswith("'")), n_procs=len(procs)))
        for cfn in sorted(p.used_children):
            if cfn in p.child_comps and not any(e.name == cfn for e in out):
                one(SimpleNamespace(**{**vars(a), 'posargs': [cfn], 'name': None, 'resident': False, '_active': p.active_set, '_active_mods': p.active_mods, '_as_child': True}))
    try:
        one(args)
    finally:
        if saved and not wb.Saved:      # デザイナーを読んだだけで「変更あり」になることがある
            wb.Saved = True
    return out


def _estimate_text(wb, forms, callers):
    """見積もりの 1 枚（文字）"""
    top = forms[0]
    n_left = sum(len(e.left) + len(e.foreign) for e in forms)
    n_lost, n_miss = sum(len(e.lost) for e in forms), sum(len(e.missed) for e in forms)
    lines, procs = sum(e.n_lines for e in forms), sum(e.n_procs for e in forms)
    if n_left:
        hit = len({(e.name, _find_source_line(e.plan.code, p, s)[0]) for e in forms for p, s in e.left} | {(e.name, x[0]) for e in forms for x in e.foreign})
        ratio = n_left / max(lines, 1)
        head = ('ほとんどそのまま変換できます' if n_left <= 3 else '手直しをすれば変換できます' if ratio < .1 else '手直しがかなり要ります')
        verdict = f'{head}。コード {lines} 行のうち {n_left} 行（手続き {procs} 個のうち {hit} 個）が通りません。'
    elif n_lost or n_miss:
        verdict = f'コードは {lines} 行とも通ります。動かない出来事や写せない物が少しあります。'
    else:
        verdict = f'そのまま変換できます。コード {lines} 行とも通り、先に直す所はありません。'
    o = [f'===== 変換の見積もり: {top.name}（{top.owner}）=====', f'見立て: {verdict}',
         f'  通らない行 {n_left} ／ 動かないイベント {n_lost} ／ 画面に写せない物 {n_miss}', '']
    many = len(forms) > 1
    o.append(f'窓: {top.plan.w_px}×{top.plan.h_px}px・部品 {len(top.plan.controls)} 個・{"常駐（開いたままシートを触れる）" if top.plan.resident else "モーダル（閉じるまで待つ）"}')
    if many:
        o.append('一緒に変換される子フォーム: ' + '・'.join(e.name for e in forms[1:]) + '（下の数に入っています）')
    k = 0
    for e in forms:
        if not (e.left or e.foreign):
            continue
        o += ['', f'■ 通らない行{f"［{e.name}］" if many else ""}（{len(e.left) + len(e.foreign)} 本。変換するとコメントになり、そこだけ動きません）']
        groups = {}
        for (proc, src), why in zip(e.left, e.left_why):
            groups.setdefault(_advice(_LEFT_ADVICE, src, why), []).append(_find_source_line(e.plan.code, proc, src) + (src,))
        for x in e.foreign:
            groups.setdefault((f'元のブック（{e.owner}）にだけあるマクロや変数を使っています。',
                               '変換するときに --with-modules を付けると、使っているモジュールも一緒に写します。'), []).append((x[0], 0, x[1], x[1]))
        for (why, fix), rows in groups.items():
            for name, no, text, src in rows:
                k += 1
                o.append(f'{k}. {name}{f"（{no} 行目）" if no else ""}')
                o.append(f'     {text}')
                if re.sub(r'\s', '', text).lower() != re.sub(r'\s', '', src).lower():
                    o.append(f'     （変換の知らせに出る形: {src}）')
            o += [f'   理由: {why}', f'   直し方: {fix}']
    for e in forms:
        if e.lost:
            o += ['', f'■ 動かないイベント{f"［{e.name}］" if many else ""}（{len(e.lost)} 本。手続きは残りますが、呼ばれません）']
            for n in e.lost:
                why, fix = _advice(_LOST_ADVICE, n)
                o += [f'・{n}', f'   理由: {why}', f'   直し方: {fix}']
        if e.missed:
            o += ['', f'■ 画面に写せない物{f"［{e.name}］" if many else ""}（{len(e.missed)} 個）']
            o += [f'・{n}' + ('　→ Image を隣に置いて、そちらに絵を貼ります' if n.endswith(' の絵') else '　→ TextBox・ComboBox・ListBox などの普段の部品に替えます') for n in e.missed]
    skipped = [(e.name, x) for e in forms for x in e.skipped if not re.search(r'(?i)\bWithEvents\b|^\s*(?:Public\s+)?Event\b|^\s*Implements\b', x)]
    if skipped:
        notes = [(rx, note, [x for _n, x in skipped if re.search(rx, x)]) for rx, note in _SKIP_MATTERS]
        o += ['', f'■ 省く行（{len(skipped)} 本。HTML の窓では要らない物で、直さなくてかまいません）']
        o += [f'・ただし {xs[0]} … {note}' for _rx, note, xs in notes if xs]
        plain = [x for _n, x in skipped if not any(x in xs for _r, _t, xs in notes)]
        if plain:
            o.append('・見た目の補助など: ' + '／'.join(plain[:6]) + (f' …ほか {len(plain) - 6} 本' if len(plain) > 6 else ''))
    if callers:
        swaps, rest = callers
        if swaps or rest:
            o += ['', '■ このフォームを呼んでいる側']
        if swaps:
            o.append(f'・{len(swaps)} か所は、変換するときに道具が書き替えます')
        if rest:
            o.append(f'・手で直す所 {len(rest)} か所: ' + '／'.join(f'{w}: {ln}' for w, ln in rest[:8]))
    if any(e.plan.moved for e in forms):
        o += ['', f'■ 設定の欄（{"・".join(x for e in forms for x in e.plan.moved)}）の値は、変換するとシート「{SETTINGS_SHEET}」（見えない状態）へ移ります（値はここには出しません）']
    o += ['', '見ただけで、ブックにもファイルにも何も書いていません。']
    if top.owner != wb.Name:
        o.append('別のブックのフォームなので、参照設定の違いなど、変換のときのコンパイルで初めて分かる行が残ることがあります。')
    return '\n'.join(o)


def cmd_turbo_estimate(args):
    """UserForm もブックも変えずに、「変換するとどうなるか」を 1 枚で返す（通らない行・理由・直し方・動かないイベント・写せない物・見立て）"""
    if not args.posargs:
        print('使い方: turbo-estimate <フォーム名>（何も書きません。変換するのは turbo-from-userform）')
        return False
    xl, wb = get_workbook(None)
    try:
        forms = estimate_turbo_form(xl, wb, args)
    except ValueError as e:
        print(f'このままでは変換できません: {e}')
        return False
    callers = None
    if forms[0].owner == wb.Name:
        swaps, rest, _todo = find_form_callers(wb, {e.name: form_ref_info(e.target.comp, (e.target.module_name, e.target.open_macro)) for e in forms})
        callers = (swaps, rest)
    print(_estimate_text(wb, forms, callers))
    return True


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
                    pad=int(getattr(args, 'pad', 0) or 0), font_up=getattr(args, 'font_up', 0),
                    overwrite=True, png=False, test_flag=False,
                ))
            if not ok_gen:
                entries.append({'theme': t, 'path': None, 'status': 'FAIL', 'note': 'gen_err'})
                all_ok = False
                continue
            ident = turbo_ident(base, 'フォーム')
            macro_spec = f"{_book_ref(wb)}{('TB_' + ident)[:31]}.{ident}をターボで開く"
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


def _list_turbo_windows():
    """いま画面に出ているターボの窓を [(hwnd, 題, 最小化か), ...] で返す（手前の窓から）。Excel には聞かない"""
    import win32gui
    found = []

    def each(h, _):
        try:
            if win32gui.GetClassName(h).startswith('TurboWV2') and win32gui.IsWindowVisible(h):
                found.append((h, win32gui.GetWindowText(h), bool(win32gui.IsIconic(h))))
        except Exception:
            pass
        return True

    win32gui.EnumWindows(each, None)
    return found


def _read_turbo_items(hwnd, wait=3.0):
    """ターボの窓に出ている物を、画面の読み上げ用の口（UI Automation）から文字で取る。写真も Excel も使わない。

    戻り値は上から順の [{type, name, value, rect, off, on, enabled}, ...]。開いた直後は中身が後から届くので、少し待つ。
    """
    import comtypes
    import comtypes.client
    try:
        comtypes.CoInitialize()      # 道具の常駐は別の糸で動く
    except OSError:
        pass
    mod = comtypes.client.GetModule('UIAutomationCore.dll')
    uia = comtypes.client.CreateObject(mod.CUIAutomation, interface=mod.IUIAutomation)
    req = uia.CreateCacheRequest()
    # 種類・名前・値・四角・画面の外・使えるか・伏せ字・押し込みの有無と状態・選ばれているか
    for prop in (30003, 30005, 30045, 30001, 30022, 30010, 30019, 30041, 30086, 30079):
        req.AddProperty(prop)
    limit = time.time() + wait
    while True:
        found = uia.ElementFromHandle(hwnd).FindAllBuildCache(4, uia.ControlViewCondition, req)
        items, inside = [], False
        for i in range(found.Length):
            get = found.GetElement(i).GetCachedPropertyValue
            kind = int(get(30003) or 0) - 50000
            if not inside:           # 窓の枠は飛ばし、画面の中身から
                inside = kind == 30
                continue
            on = None
            if get(30041):
                on = get(30086) == 1
            elif get(30079) is True:
                on = True
            value = get(30045)
            items.append({'type': kind, 'name': str(get(30005) or ''),
                          'value': '（伏せ字）' if get(30019) is True else str(value or ''),
                          'rect': tuple(get(30001) or ()), 'off': bool(get(30022)), 'on': on,
                          'enabled': get(30010) is not False})
        if any(x['name'] or x['value'] for x in items) or time.time() > limit:
            return items
        time.sleep(.2)


def _turbo_items_text(items, max_len=600):
    """取った物を読みやすい行にする（純 Python）。同じ高さに並ぶ物は 1 行にまとめ、長い文は max_len 字で切る（0 で切らない）"""
    lines, row, top, height, outside, last = [], [], None, 0, False, None

    def flush():
        if row:
            lines.append('　'.join(row) + ('　（画面の外）' if outside else ''))
            row.clear()

    for x in items:
        kind, name, value = x['type'], x['name'].strip(), x['value'].strip()
        if kind in (3, 4, 16):       # 選ぶ欄・打つ欄・数の欄
            text = f'{name or "（名前の無い欄）"}＝{value or "（空）"}'
        elif not name:
            continue
        elif kind == 20 and last is not None and last['type'] in (0, 2, 5, 7, 13, 19) and last['name'].strip() == name:
            continue                 # ボタンなどの字が、中の文字としてもう一度出る分
        elif kind in (26, 33, 36, 23, 17, 38):    # まとまり・表の入れ物。中身は別に出る
            continue
        elif kind in (2, 13):
            text = ('☑' if x['on'] else '☐') + name
        elif kind in (0, 19, 5):
            text = f'[{name}]' + ('（オン）' if x['on'] else '')
        else:
            text = name + ('（選択中）' if x['on'] else '')
        if not x['enabled'] and kind != 20:
            text += '（使えない）'
        if max_len and len(text) > max_len:
            text = f'{text[:max_len]}…（ほか {len(text) - max_len} 字。--full で全部）'
        last = x
        rect = x['rect'] if len(x['rect']) == 4 else (0, 0, 0, 0)
        middle = rect[1] + rect[3] / 2
        same = (top is not None and rect[3] > 0 and x['off'] == outside and '\n' not in text
                and top <= middle <= top + height and rect[3] <= height * 2.5)
        if not same:
            flush()
            top, height, outside = (rect[1], rect[3], x['off']) if rect[3] > 0 else (None, 0, x['off'])
        row.append(text)
        if '\n' in text:             # 何行もある文の後ろに、下の案内などをつなげない
            flush()
            top = None
    flush()
    return '\n'.join(lines)


def cmd_turbo_look(args):
    """いま開いているターボの窓を、開いたまま文字で読む（--png で写真も）。読むだけで、窓にもブックにも触らない"""
    wins = _list_turbo_windows()
    if not wins:
        print('開いているターボの窓はありません（昔ながらの UserForm なら form-read、新しく開いて撮るなら turbo-shot）')
        return False
    out = getattr(args, 'out_opt', None)
    photo = bool(getattr(args, 'png', False) or out)
    stem, ext = os.path.splitext(os.path.abspath(out or TURBO_LOOK_FILE))
    print(f'開いているターボの窓: {len(wins)} 枚（手前から）')
    ok = True
    for n, (hwnd, title, small) in enumerate(wins, 1):
        print(f'===== {n}. {title or "（題なし）"} =====' + ('（最小化されています）' if small else ''))
        try:
            text = _turbo_items_text(_read_turbo_items(hwnd), 0 if getattr(args, 'full', False) else 600)
        except Exception as ex:
            text = ''
            print(f'文字で読めませんでした: {ex}')
        if text:
            print(text)
        else:
            print('読める文字がありません' + ('' if photo else '（--png で写真に撮れます）'))
            ok = ok and photo
        if not photo:
            continue
        if small:
            print('最小化されているので、写真は撮れません')
            ok = False
            continue
        path = f'{stem}{"" if n == 1 else f"_{n}"}{ext or ".png"}'
        done, size = _capture_hwnd_png(hwnd, path)
        print(f'画像: {path}（{size[0]}×{size[1]}px）' if done else '写真を撮れませんでした')
        ok = ok and done
    return ok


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
        print('使い方: turbo-check <フォーム名> [--name 名前] [--theme 名前] [--resident] [--with-modules] [--folder 見せるフォルダ] [--out 画像.png] [--child ボタン] [--strict] [--keep]')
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
        pad=int(getattr(args, 'pad', 0) or 0), font_up=getattr(args, 'font_up', 0),
        overwrite=True, folder=getattr(args, 'folder', None),
        png=False,
        test_flag=False,
    )
    if not cmd_turbo_from_userform(ns_conv):
        return False
    base = getattr(args, 'name', None) or pos[0]
    ident = turbo_ident(base, 'フォーム')
    macro_spec = f"{_book_ref(wb)}{('TB_' + ident)[:31]}.{ident}をターボで開く"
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
    'gray': {
        'bg': '#f0f0f0', 'surface': '#ffffff', 'surface2': '#e0e0e0', 'border': '#8a8a8a',
        'text': '#1a1a1a', 'muted': '#4a4a4a', 'accent': '#5a5a5a', 'accent_dark': '#333333',
        'accent_fg': '#ffffff', 'hover': '#e2e2e2', 'danger': '#b91c1c', 'danger_bg': '#fef2f2',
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
  font-size: 14.33px; line-height: 1.4;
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
.tbm-hdr-title { font-size: 14.33px; font-weight: 700; color: var(--text); white-space: nowrap; }
.tbm-tabs { display: flex; flex-wrap: wrap; gap: 4px; }
.tbm-tab {
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text);
  padding: 4px 12px; font: inherit; font-size: 13.33px; font-weight: 600;
  cursor: pointer; transition: background-color 0.12s ease, border-color 0.12s ease, color 0.12s ease;
}
.tbm-tab:hover:not(.active) { background: var(--hover); border-color: var(--accent); }
.tbm-tab.active { background: var(--accent); border-color: var(--accent-dark); color: var(--accent-fg); }
.tbm-theme-bar { display: flex; align-items: center; gap: 6px; margin-left: auto; flex: 0 0 auto; }
.tbm-theme-sel {
  height: 28px; padding: 0 6px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; font-size: 12.33px; outline: none;
}
.tbm-theme-sel:focus { border-color: var(--accent); }
.tbm-theme-btn {
  height: 28px; padding: 0 8px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; font-size: 12.33px; font-weight: 600;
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
  width: 100%; height: 34px; padding: 4px 30px 4px 32px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; outline: none;
  user-select: text; transition: border-color 0.12s ease, box-shadow 0.12s ease;
}
.tbm-search-inp:focus { border-color: var(--accent); box-shadow: inset 0 0 0 1px var(--accent); }
.tbm-search-clear {
  position: absolute; right: 6px; width: 20px; height: 20px;
  border: 0; border-radius: 50%; background: transparent; color: var(--text-muted);
  display: flex; align-items: center; justify-content: center;
  cursor: pointer; font-size: 14.33px; line-height: 1; padding: 0;
  transition: background-color 0.12s ease, color 0.12s ease;
}
.tbm-search-clear:hover { background: var(--hover); color: var(--text); }
.tbm-search-clear[hidden] { display: none; }
.tbm-badge {
  flex: 0 0 auto; font-size: 13.33px; font-weight: 600; color: var(--text-muted);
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
.tbm-main.layout-split.wide-right { grid-template-columns: minmax(220px, 1fr) minmax(320px, 1.1fr); }
.tbm-pane-right.cols2 {
  display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 12px 16px; align-content: start;
}
.tbm-pane-right.cols2 .tbm-span2 { grid-column: 1 / -1; }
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
  padding: 8px 10px; font: inherit; font-size: 13.33px; font-weight: 600;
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
  font-size: 14.33px; font-weight: 700; color: var(--text);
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
  font-size: 13.33px; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
}
.tbm-step-num {
  flex: 0 0 auto; width: 20px; height: 20px; border-radius: 999px;
  display: inline-flex; align-items: center; justify-content: center;
  background: var(--surface-2); color: var(--text); font-size: 12.33px; font-weight: 700;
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
.tbm-step-desc { font-size: 13.33px; color: var(--text-muted); margin-top: -4px; }
/* フォームフィールド */
.tbm-field { display: flex; flex-direction: column; gap: 4px; min-width: 0; }
.tbm-field.grow { flex: 1 1 auto; min-height: 0; }
.tbm-label {
  font-size: 13.33px; font-weight: 600; color: var(--text);
  display: flex; align-items: center; gap: 4px;
}
.tbm-req { color: var(--danger); font-weight: 700; }
.tbm-input, .tbm-select, .tbm-textarea {
  width: 100%; border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text); font: inherit; outline: none;
  padding: 6px 8px; user-select: text;
  transition: border-color 0.12s ease, box-shadow 0.12s ease, background-color 0.12s ease;
}
.tbm-input, .tbm-select { height: 34px; padding: 4px 8px; }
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
  font-size: 12.33px; font-weight: 600; color: var(--danger);
  min-height: 0; display: none;
}
.tbm-field.has-error .tbm-err { display: block; }
.tbm-chk {
  display: inline-flex; align-items: center; gap: 8px; cursor: pointer;
  font-size: 14.33px; color: var(--text); padding: 4px 0;
}
.tbm-chk input { margin: 0; width: 15px; height: 15px; accent-color: var(--accent); }
.tbm-radio { display: flex; flex-wrap: wrap; gap: 0 16px; min-height: 34px; align-items: center; }
.tbm-field.has-error .tbm-radio { border-radius: var(--radius); box-shadow: 0 0 0 1px var(--danger); background: var(--danger-bg); padding: 0 8px; }
/* 右にボタンの付く欄（カレンダー・候補） */
.tbm-inp-wrap { position: relative; display: flex; }
.tbm-input.has-btn { padding-right: 34px; }
.tbm-input.num { text-align: right; }
.tbm-inp-btn {
  position: absolute; right: 3px; top: 3px; width: 28px; height: 28px; padding: 6px; z-index: 1;
  border: 0; border-radius: calc(var(--radius) - 2px); background: transparent; color: var(--text-muted); cursor: pointer;
}
.tbm-inp-btn:hover { background: var(--hover); color: var(--text); }
.tbm-inp-btn svg { display: block; width: 16px; height: 16px; }
.tbm-date-pick { position: absolute; inset: 0; width: 100%; height: 100%; opacity: 0; pointer-events: none; border: 0; padding: 0; }
.tbm-pop {
  position: fixed; z-index: 50; overflow-y: auto; padding: 4px;
  background: var(--surface); color: var(--text); border: 1px solid var(--accent); border-radius: var(--radius);
  box-shadow: 0 6px 18px rgba(0,0,0,0.22);
}
.tbm-pop[hidden] { display: none; }
.tbm-pop-row { padding: 5px 8px; border-radius: calc(var(--radius) - 2px); cursor: default; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.tbm-pop-row:hover { background: var(--hover); }
.tbm-pop-row.on { background: var(--accent); color: var(--accent-fg); }
/* 使えなくした部品 */
.tbm-off > .tbm-label, .tbm-off .tbm-chk, .tbm-btn:disabled, .tbm-tabs.tbm-off { opacity: 0.5; cursor: default; }
.tbm-input:disabled, .tbm-select:disabled, .tbm-textarea:disabled { background: var(--bg); color: var(--text-muted); opacity: 1; }
.tbm-inp-btn:disabled { visibility: hidden; }
.tbm-off .tbm-lb-box { opacity: 0.55; pointer-events: none; }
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
  font-size: 12.33px; font-weight: 700; color: var(--text-muted); gap: 8px;
}
.tbm-lb-head .tbm-lb-cell.sortable {
  cursor: pointer; display: flex; align-items: center; gap: 4px;
  border-radius: 3px;
}
.tbm-lb-head .tbm-lb-cell.sortable:hover { color: var(--text); }
.tbm-sort-mark { font-size: 10.33px; opacity: 0.85; min-width: 8px; }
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
  padding: 1px 8px; border-radius: 999px; font-size: 12.33px; font-weight: 700;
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
  color: var(--text-muted); font-size: 13.33px; padding: 16px; text-align: center;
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
  font-size: 13.33px; font-weight: 700; color: var(--text-muted);
  border-bottom: 1px solid var(--border); padding-bottom: 6px;
}
.tbm-preview-body { font-size: 14.33px; color: var(--text); display: flex; flex-direction: column; gap: 6px; }
.tbm-preview-empty { font-size: 13.33px; color: var(--text-muted); padding: 8px 0; }
.tbm-preview-kv { display: grid; grid-template-columns: 64px minmax(0, 1fr); gap: 6px; font-size: 13.33px; }
.tbm-preview-k { color: var(--text-muted); font-weight: 600; }
.tbm-preview-v { color: var(--text); word-break: break-word; user-select: text; }
/* フッター＆統一フラットボタン（役割別色分けなし） */
.tbm-footer {
  flex: 0 0 auto; padding: 10px 16px;
  background: var(--surface-2); border-top: 1px solid var(--border);
  display: flex; align-items: center; justify-content: space-between; gap: 12px;
}
.tbm-hint { font-size: 12.33px; color: var(--text-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.tbm-actions { display: flex; align-items: center; gap: 8px; margin-left: auto; }
.tbm-btn {
  height: 34px; min-width: 76px; padding: 0 14px;
  border: 1px solid var(--border); border-radius: var(--radius);
  background: var(--surface); color: var(--text);
  font: inherit; font-size: 13.33px; font-weight: 600;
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
.tb-ico { display: none; }
/* 短いトースト通知（1.5秒でフェードアウト） */
.tbm-toast {
  position: fixed; left: 50%; bottom: 58px; transform: translate(-50%, 8px);
  background: var(--accent); color: var(--accent-fg);
  padding: 7px 16px; border-radius: 999px;
  font-size: 13.33px; font-weight: 700;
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
            return 26 + max(68, rows * 23 + 14)
        if tp == 'checkbox':
            return 32
        if tp == 'listbox':
            return 200
        if tp == 'preview':
            return 134
        if tp == 'radio':
            wide = 20 if layout == 'grid' and it.get('span') != 2 else 29
            return 24 + 34 * max(1, -(-sum(_text_width(o) + 3 for o in it.get('options') or []) // wide))
        return 57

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
            hdr_h += 30
        if has_search:
            hdr_h += 34
        if (has_tabs or has_switcher) and has_search:
            hdr_h += 8
        hdr_h += 1
    ftr_h = 56
    pad_v = 34
    if layout == 'split':
        items = main_cfg.get('items') or []
        right_items = [it for it in items if str(it.get('type') or '').lower() != 'listbox']
        left_h = 220
        right_h = _estimate_modern_items_height(right_items, 'grid' if main_cfg.get('right_cols') == 2 else 'stack')
        main_h = max(left_h, right_h) + 12
    elif layout == 'sidebar':
        secs = main_cfg.get('sections') or []
        max_sec = max((_estimate_modern_items_height(s.get('items') or [], 'stack') + 40 for s in secs), default=180)
        nav_h = len(secs) * 40
        main_h = max(max_sec + 30, nav_h)
    elif layout == 'wizard':
        steps = main_cfg.get('steps') or []
        max_st = max((_estimate_modern_items_height(s.get('items') or [], 'stack') + 28 for s in steps), default=180)
        main_h = 36 + 4 + 30 + max_st + 32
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
                    {'type': 'combo', 'name': 'txtOwner', 'label': '担当者', 'options': ['山田', '佐藤', '高橋'], 'placeholder': '候補から選ぶか、打つ'},
                    {'type': 'text', 'name': 'txtPhone', 'label': '電話番号', 'placeholder': '03-0000-0000'},
                    {'type': 'date', 'name': 'txtStart', 'label': '取引開始日', 'value': '今日'},
                    {'type': 'number', 'name': 'txtLimit', 'label': '与信枠（円）', 'value': 0},
                    {'type': 'radio', 'name': 'optPay', 'label': '支払い', 'options': ['月末', '20日', '都度'], 'value': '月末'},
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


# ---- turbo-build を安全にする手（設計図の検査・書き足した処理の引き継ぎ）----

_MODERN_GEN_MARK = "' VBA ターボ・エンジン（turbo-build）がモダン HTML フォーム「"
_MODERN_TYPES = ('text', 'textarea', 'number', 'date', 'password', 'combo', 'select', 'radio', 'checkbox', 'listbox', 'preview')
_MODERN_LAYOUTS = ('stack', 'grid', 'split', 'sidebar', 'wizard')
_MODERN_INIT = 'モダン初期化'


def check_turbo_modern_spec(spec):
    """設計図の間違いを「場所: 理由」の並びで返す（無ければ空）。黙って文字の欄に変えたり、画面から落としたりしない"""
    if not isinstance(spec, dict):
        return ['設計図のいちばん外側: { } の形にしてください']
    bad, seen = [], {}

    def part(owner, key, kind, where):
        v = owner.get(key)
        if v in (None, '', False):
            return kind()
        if not isinstance(v, kind):
            bad.append(f'{where}: {"[ ] の並び" if kind is list else "{ } の形"}にしてください')
            return kind()
        return v

    def name_of(raw, where):
        nm = str(raw or '')
        why = check_vba_identifier(nm)
        if not why and nm.lower().startswith('tb_'):
            why = f"'{nm}' の頭の TB_ は道具が使う名前です"
        if not why:
            try:
                nm.encode('cp932')
            except UnicodeEncodeError:
                why = f"'{nm}' に VBA で書けない文字が入っています"
        if why:
            bad.append(f'{where}: {why}')
        elif nm.lower() in seen:
            bad.append(f'{where}: 名前「{nm}」は {seen[nm.lower()]} と同じです（大文字小文字の違いだけでも同じ名前になります）')
        else:
            seen[nm.lower()] = where

    def number(owner, key, where):
        v = owner.get(key)
        if v in (None, '', 'auto'):
            return
        try:
            int(v)
        except (TypeError, ValueError):
            bad.append(f'{where}: {key} は数で書いてください（今は {v!r}）')

    number(spec, 'width', 'width')
    number(spec, 'height', 'height')
    if str(spec.get('width') or '').strip().lower() == 'auto':
        bad.append('width: auto は使えません（数で書いてください）')
    hdr = part(spec, 'header', dict, 'header')
    if part(hdr, 'tabs', list, 'header.tabs'):
        for n, t in enumerate(hdr['tabs'], 1):
            if not isinstance(t, dict):
                bad.append(f'header.tabs の {n} 番目: {{ }} の形にしてください')
        name_of(hdr.get('tabs_name') or 'tabMain', 'header.tabs_name')
    for key, default in (('search', 'txtSearch'), ('badge', 'lblCount')):
        if hdr.get(key) and part(hdr, key, dict, f'header.{key}') is hdr.get(key):
            name_of(hdr[key].get('name') or default, f'header.{key}')

    main_cfg = part(spec, 'main', dict, 'main')
    layout = str(main_cfg.get('layout') or 'stack').lower()
    if layout not in _MODERN_LAYOUTS:
        bad.append(f'main.layout: 「{layout}」はありません（使える形: {" / ".join(_MODERN_LAYOUTS)}）')
    group_key = {'sidebar': 'sections', 'wizard': 'steps'}.get(layout)
    groups = {k: part(main_cfg, k, list, f'main.{k}') for k in ('items', 'sections', 'steps')}
    used = group_key if group_key and groups[group_key] else 'items'
    if layout in _MODERN_LAYOUTS:
        for k, v in groups.items():
            if v and k != used:
                bad.append(f'main.{k}: layout が「{layout}」で main.{used} を使うので、ここに書いた物は画面に出ません')

    def check_items(items, where):
        for n, it in enumerate(items, 1):
            at = f'{where} の {n} 番目'
            if not isinstance(it, dict):
                bad.append(f'{at}: {{ }} の形にしてください')
                continue
            if it.get('name') or it.get('label'):
                at += f'（{it.get("name") or it.get("label")}）'
            tp = str(it.get('type') or 'text').lower()
            if tp not in _MODERN_TYPES:
                bad.append(f'{at}: 種類「{tp}」は使えません（使える種類: {" / ".join(_MODERN_TYPES)}）')
            if tp != 'preview' or it.get('name'):
                name_of(it.get('name'), at)
            number(it, 'rows', at)
            number(it, 'show_cols', at)
            for k in ('options', 'columns', 'col_widths', 'col_align'):
                part(it, k, list, f'{at} の {k}')
            opts = it.get('options')
            if tp in ('select', 'radio') and isinstance(opts, list) and it.get('value') not in (None, '') \
                    and _modern_value(it) not in [str(o) for o in opts]:
                bad.append(f'{at}: 初期値「{it["value"]}」が options にありません')
            if tp == 'radio' and not opts:
                bad.append(f'{at}: options に選ぶ字を並べてください')
            if tp == 'date' and it.get('value') not in (None, '', '今日') and _modern_date(it['value']) is None:
                bad.append(f'{at}: 初期値「{it["value"]}」は日付ではありません（2026/4/1 の形か「今日」）')
            if tp == 'number' and it.get('value') not in (None, ''):
                try:
                    float(str(it['value']))
                except ValueError:
                    bad.append(f'{at}: 初期値「{it["value"]}」は数ではありません')

    if used == 'items':
        check_items(groups['items'], 'main.items')
    else:
        for n, g in enumerate(groups[used], 1):
            at = f'main.{used} の {n} 番目'
            if not isinstance(g, dict):
                bad.append(f'{at}: {{ }} の形にしてください')
                continue
            check_items(part(g, 'items', list, f'{at} の items'), f'{at} → items')

    ftr = part(spec, 'footer', dict, 'footer')
    if ftr.get('hint_name'):
        name_of(ftr['hint_name'], 'footer.hint_name')
    for n, b in enumerate(part(ftr, 'buttons', list, 'footer.buttons'), 1):
        at = f'footer.buttons の {n} 番目'
        if not isinstance(b, dict):
            bad.append(f'{at}: {{ }} の形にしてください')
            continue
        if b.get('name') or b.get('caption'):
            at += f'（{b.get("name") or b.get("caption")}）'
        name_of(b.get('name'), at)
        act = str(b.get('action') or '').strip().lower()
        if act not in ('', 'prev', 'next', 'finish'):
            bad.append(f'{at}: action「{act}」はありません（使える物: prev / next / finish）')
    return bad


def _modern_value(it):
    """欄の初期値を字で（0 も値として扱う）"""
    v = it.get('value')
    return '' if v is None else str(v)


def _modern_date(value):
    """2026/4/1・2026-04-01 → '2026/4/1'。日付でなければ None"""
    m = re.fullmatch(r'(\d{4})[-/](\d{1,2})[-/](\d{1,2})', str(value).strip())
    try:
        return '{0.year}/{0.month}/{0.day}'.format(date(*map(int, m.groups()))) if m else None
    except ValueError:
        return None


_BAS_PROC_HEAD = re.compile(
    r'(?i)^\s*(?:(?:Private|Public|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)')
_BAS_ONE_LINE = re.compile(r'(?i):\s*End\s+(?:Sub|Function|Property)\s*$')


def _split_bas(text):
    """モジュールの文 → (宣言部の行, [(鍵, 名前, 行)])。手続きの前の空行とコメントは、その手続きの物にする"""
    head, procs, gap, cur = [], [], [], None
    for ln in text.replace('\r\n', '\n').rstrip('\n').split('\n'):
        if cur is not None:
            cur[2].append(ln)
            if _PROC_END.match(ln):
                cur = None
            continue
        m = _BAS_PROC_HEAD.match(ln)
        if not m:
            gap.append(ln)
            continue
        kind = ' '.join(m.group(1).lower().split())
        key = (kind if kind.startswith('property') else 'proc', m.group(2).lower())
        if procs:
            lines = gap + [ln]
        else:
            head, lines = gap, [ln]
        gap = []
        procs.append((key, m.group(2), lines))
        cur = None if _BAS_ONE_LINE.search(ln) else procs[-1]
    if procs:
        procs[-1][2].extend(gap)
    else:
        head = gap
    return head, procs


def _proc_body(lines):
    """手続きの頭と終わり・空行・見えない Attribute 行を除いた中身"""
    at = next((i for i, ln in enumerate(lines) if _BAS_PROC_HEAD.match(ln)), 0)
    body = []
    for ln in lines[at + 1:]:
        if _PROC_END.match(ln):
            break
        if ln.strip() and not ln.startswith('Attribute '):
            body.append(' '.join(ln.split()))
    return body


_OWN_MARK = "' 道具が書いた中身 "
_TOOL_DECL = "   ' 道具が使う"


def _sample_mark(lines, word="' 設計図の見本 "):
    text = '\n'.join(' '.join(x.split()) for x in lines if x.strip()).lower()
    return word + hashlib.md5(text.encode('utf-8')).hexdigest()[:8]


def _own_mark(lines):
    """道具が中身まで書いた手続きの 1 行目に置く印。中身を書き換えると合わなくなる＝人の物として残す"""
    return _sample_mark(lines, _OWN_MARK)


def _is_untouched_stub(name, lines):
    """道具が置いたままの手続きか（人が書き足していないか）"""
    if any(ln.strip().startswith("'") for ln in lines[:next((i for i, ln in enumerate(lines) if _BAS_PROC_HEAD.match(ln)), 0)]):
        return False
    body = _proc_body(lines)
    if not body:
        return True
    if body[0].startswith(_OWN_MARK):
        return body[0] == _own_mark(body[1:])
    if name.lower() == _MODERN_INIT:
        return body == ["' 初期データや一覧の投入をここに記述してください"] or body[0] == _sample_mark(body[1:])
    base = re.sub(r'(?i)_Click$', '', name)
    if len(body) == 1:
        one = body[0].lower()
        return (one in (f"' {name} の処理をここに記述してください".lower(),
                        'tb_閉じる = true: turbowv2.窓を即隠す',
                        f'tb_通知 "{base}を実行しました"'.lower())
                or (one.startswith('tb_通知 "') and one.endswith(f'の処理はまだ書かれていません（{name}）"'.lower())))
    return [x.lower() for x in body] == ['tb_エラー消す', 'tb_通知 "保存しました"']


def _modern_frame(name, lines, open_macro):
    """道具が書き直す手続きを、設計図しだいで変わる所を除いた形にする（人が書き足したかを見るため）"""
    out = []
    for ln in _proc_body(lines):
        if re.match(r'(?i)Case\s+"|If TB_閉じる Then Exit Sub$', ln) or re.fullmatch(r'\w+_(?:Change|Click|DblClick)', ln):
            continue
        if name.lower() == open_macro.lower():
            ln = re.sub(r'(?i)ThisWorkbook\.Path & "[^"]*"|TB_画面\(\)', '@', ln)
            ln = re.sub(r'(?i)\b(?:True|False)\b|\b\d+\b', '#', re.sub(r'"(?:[^"]|"")*"', '""', ln))
        out.append(ln.lower())
    return out


def merge_modern_module(new_src, old_src, open_macro):
    """作り直したモジュールに、前のモジュールへ人が書き足した物を引き継ぐ。
    → (文, {'kept': 引き継いだ手続き, 'orphan': 画面につながらなくなった手続き, 'decls': 宣言の行数, 'reset': 書き足しを引き継げなかった手続き})"""
    new_head, new_procs = _split_bas(new_src)
    old_head, old_procs = _split_bas(old_src)
    old = {k: (n, ls) for k, n, ls in old_procs}
    new_keys = {k for k, _, _ in new_procs}
    info = {'kept': [], 'orphan': [], 'decls': 0, 'reset': []}

    out = []
    for key, name, lines in new_procs:
        mine = old.get(key)
        if _is_untouched_stub(name, lines) and not name.startswith('TB_'):               # 人が書く所
            if mine and not _is_untouched_stub(mine[0], mine[1]):
                lines = mine[1]
                info['kept'].append(mine[0])
        elif mine:                                        # 道具が持つ所
            if name == 'TB_表の用意':
                changed = not _is_untouched_stub(mine[0], mine[1])
            else:
                changed = not name.startswith('TB_画面') and _modern_frame(name, mine[1], open_macro) != _modern_frame(name, lines, open_macro)
            if changed:
                info['reset'].append(mine[0])
            hidden = [ln for ln in mine[1] if ln.startswith('Attribute ')]      # ショートカットキー
            if hidden:
                at = next(i for i, ln in enumerate(lines) if _BAS_PROC_HEAD.match(ln))
                while lines[at].rstrip().endswith(' _'):
                    at += 1
                lines = lines[:at + 1] + hidden + lines[at + 1:]
        out.append(lines)
    for key, name, lines in old_procs:
        if key in new_keys or name.startswith('TB_画面') or _is_untouched_stub(name, lines):
            continue
        out.append(lines)
        info['orphan' if re.search(r'(?i)_(?:Change|Click|DblClick)$', name) else 'kept'].append(name)

    made = {ln.strip().lower() for ln in new_head if ln.strip()}
    extra = [ln for ln in old_head
             if not ln.startswith('Attribute ') and ln.strip().lower() not in made and not ln.endswith(_TOOL_DECL.strip())
             and not ln.startswith((_MODERN_GEN_MARK, "' Flexbox/Grid 3段構造"))]
    options = [ln for ln in extra if re.match(r'(?i)\s*Option\s', ln)]
    extra = [ln for ln in extra if ln not in options]
    while extra and not extra[0].strip():
        extra.pop(0)
    while extra and not extra[-1].strip():
        extra.pop()
    info['decls'] = len([ln for ln in options + extra if ln.strip()])
    if not any(re.match(r'(?i)\s*Option\s+Explicit\b', ln) for ln in old_head):     # 外してあったなら外したまま
        new_head = [ln for ln in new_head if ln.strip().lower() != 'option explicit']
    top = max((i for i, ln in enumerate(new_head) if re.match(r'(?i)Attribute |\s*Option\s', ln)), default=-1) + 1
    head = new_head[:top] + options + new_head[top:]
    if extra:
        while head and not head[-1].strip():
            head.pop()
        head += extra + ['']
    lines = head[:]
    for ls in out:
        if lines and lines[-1].strip() and ls and ls[0].strip():
            lines.append('')
        lines += ls
    while lines and not lines[-1].strip():
        lines.pop()
    return '\r\n'.join(lines) + '\r\n', info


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
    two_cols = layout == 'split' and main_cfg.get('right_cols') == 2

    def _render_item(it, grow_lb=False):
        tp = str(it.get('type') or 'text').lower()
        nm = str(it.get('name') or '')
        lbl = str(it.get('label') or nm)
        req = bool(it.get('required', False))
        req_html = '<span class="tbm-req">*</span>' if req else ''
        req_attr = f' data-required="1" data-label="{_esc(lbl)}"' if req else ''
        span_cls = ' tbm-span2' if ((layout == 'grid' or two_cols) and (it.get('span') == 2 or tp in ('textarea', 'listbox', 'preview'))) else ''

        if tp == 'listbox':
            cols = [str(c) for c in (it.get('columns') or [])]
            col_ws = [str(x) for x in (it.get('col_widths') or [])]
            aligns = [str(x) for x in (it.get('col_align') or [])]
            sortable = bool(it.get('sortable', True))
            badge_col = _detect_badge_col(cols, it.get('badge_col'))
            head_html = ''
            if cols:
                h_cells = []
                for ci, c in enumerate(cols):
                    fst = _col_flex_style(col_ws[ci]) if ci < len(col_ws) else ''
                    if ci < len(aligns) and aligns[ci] == 'right':
                        fst = (fst.rstrip(';') + ';' if fst else '') + 'text-align:right;flex-direction:row-reverse'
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
            if any(aligns):
                bc_attr += f' data-align="{_esc(chr(9).join(aligns))}"'
            if it.get('show_cols'):
                bc_attr += f' data-show-cols="{int(it["show_cols"])}"'
            if it.get('keep_sel'):
                bc_attr += ' data-keep-sel="1"'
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
            now = _modern_value(it)
            opts = ''.join(f'<option value="{_esc(o)}"{" selected" if now and str(o) == now else ""}>{_esc(o, False)}</option>' for o in (it.get('options') or []))
            return (
                f'<div class="tbm-field{span_cls}"><label class="tbm-label">{_esc(lbl, False)}{req_html}</label>'
                f'<select class="tbm-select" data-ctl="{_esc(nm)}" data-kind="ComboBox" data-change="{_esc(nm)}_Change"{req_attr}>{opts}</select>'
                f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
            )
        if tp == 'textarea':
            rows = int(it.get('rows') or 3)
            ph = _esc(it.get('placeholder') or '')
            val = _esc(_modern_value(it), False)
            if val.startswith('\n'):      # HTML は textarea の頭の改行を 1 つ捨てる
                val = '\n' + val
            return (
                f'<div class="tbm-field{span_cls}"><label class="tbm-label">{_esc(lbl, False)}{req_html}</label>'
                f'<textarea class="tbm-textarea" rows="{rows}" data-ctl="{_esc(nm)}" data-kind="TextBox" data-change="{_esc(nm)}_Change" placeholder="{ph}"{req_attr}>{val}</textarea>'
                f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
            )
        if tp == 'checkbox':
            chk = ' checked' if it.get('value') else ''
            return (
                f'<div class="tbm-field{span_cls}"><label class="tbm-chk" data-ctl="{_esc(nm)}" data-kind="CheckBox" data-change="{_esc(nm)}_Change">'
                f'<input type="checkbox"{chk}><span>{_esc(lbl, False)}</span></label></div>'
            )
        ph = _esc(it.get('placeholder') or '')
        val = _esc(_modern_value(it))
        ico = '<svg viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" aria-hidden="true">{}</svg>'
        if tp == 'radio':
            opts = ''.join(f'<label class="tbm-chk"><input type="radio" name="{_esc(nm)}" value="{_esc(o)}"{" checked" if _modern_value(it) and str(o) == _modern_value(it) else ""}>'
                           f'<span>{_esc(o, False)}</span></label>' for o in (it.get('options') or []))
            return (
                f'<div class="tbm-field{span_cls}"><div class="tbm-label">{_esc(lbl, False)}{req_html}</div>'
                f'<div class="tbm-radio" role="radiogroup" aria-label="{_esc(lbl)}" data-ctl="{_esc(nm)}" data-kind="OptionGroup" data-change="{_esc(nm)}_Change"{req_attr}>{opts}</div>'
                f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
            )
        if tp in ('date', 'combo', 'number', 'password'):
            if tp == 'date':
                val = _esc(_modern_date(it.get('value') or '') or '')
                ph = ph or '例: 2026/4/1'
                extra = (f'<button type="button" class="tbm-inp-btn" tabindex="-1" title="カレンダー" aria-label="カレンダーを開く">{ico.format(_BTN_SVG_PATHS["calendar"])}</button>'
                         '<input type="date" class="tbm-date-pick" tabindex="-1" aria-hidden="true">')
                more = ' data-fmt="date"'
            elif tp == 'combo':
                extra = f'<button type="button" class="tbm-inp-btn" tabindex="-1" title="候補" aria-label="候補を開く">{ico.format(_BTN_SVG_PATHS["down"])}</button>'
                more = f' data-combo="{_esc(json.dumps([str(o) for o in (it.get("options") or [])], ensure_ascii=False))}"'
            else:
                extra, more = '', ' data-fmt="number" inputmode="decimal"' if tp == 'number' else ' autocomplete="new-password"'
            cls = 'tbm-input' + (' has-btn' if extra else '') + (' num' if tp == 'number' else '')
            return (
                f'<div class="tbm-field{span_cls}"><label class="tbm-label">{_esc(lbl, False)}{req_html}</label>'
                f'<div class="tbm-inp-wrap"><input type="{"password" if tp == "password" else "text"}" class="{cls}" data-ctl="{_esc(nm)}" data-kind="TextBox" '
                f'data-change="{_esc(nm)}_Change" value="{val}" placeholder="{ph}"{more}{req_attr}>{extra}</div>'
                f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
            )
        return (
            f'<div class="tbm-field{span_cls}"><label class="tbm-label">{_esc(lbl, False)}{req_html}</label>'
            f'<input type="text" class="tbm-input" data-ctl="{_esc(nm)}" data-kind="TextBox" data-change="{_esc(nm)}_Change" value="{val}" placeholder="{ph}"{req_attr}>'
            f'<div class="tbm-err" data-err-for="{_esc(nm)}"></div></div>'
        )

    if layout == 'split':
        left_items = [it for it in items if str(it.get('type') or '').lower() == 'listbox']
        right_items = [it for it in items if str(it.get('type') or '').lower() != 'listbox']
        left_html = '<div class="tbm-pane-left">' + ''.join(_render_item(it, grow_lb=True) for it in left_items) + '</div>'
        right_html = f'<div class="tbm-pane-right{" cols2" if two_cols else ""}">' + ''.join(_render_item(it) for it in right_items) + '</div>'
        main_html = f'<main class="tbm-main layout-split{" wide-right" if two_cols else ""}">{left_html}{right_html}</main>'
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
        btn_htmls.append(f'<button type="button" class="{cls}" {" ".join(attrs)}><span class="tb-btn-txt">{_esc(bc, False)}</span></button>')
    hint_ctl = f' data-ctl="{_esc(ftr["hint_name"])}" data-kind="Label"' if ftr.get('hint_name') else ''
    hint_html = f'<div class="tbm-hint"{hint_ctl}>{_esc(hint, False)}</div>' if hint or hint_ctl else '<div></div>'
    footer_html = f'<footer class="tbm-footer">{hint_html}<div class="tbm-actions">{"".join(btn_htmls)}</div></footer>'

    themes_script = f'<script type="application/json" id="tbm-themes">{json.dumps(_TURBO_MODERN_TOKENS, ensure_ascii=False)}</script>\n' if use_switcher else ''
    # 初めから使えない・見えない部品と、今日の日付を入れる欄
    first = {f'{x["name"]}.__{k}': '0' for x in _collect_modern_items(main_cfg) + btns if x.get('name')
             for k in ('enabled', 'visible') if x.get(k) is False}
    today = [it['name'] for it in _collect_modern_items(main_cfg) if str(it.get('type') or '').lower() == 'date' and it.get('value') == '今日']
    if today:
        first['__today'] = today
    first_json = json.dumps(first, ensure_ascii=False).replace('</', '<\\/')
    first_html = f'<script type="application/json" id="tbm-first">{first_json}</script>\n' if first else ''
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
        f'{themes_script}{first_html}{_TURBO_JS}\n</body>\n</html>\n'
    )
    return html_doc, w, h


def build_turbo_modern_module(module_name, open_macro, dispatch_macro, html_file, spec, resident=False, code=None):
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

    events, captions = [], {}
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
        captions[f'{bn}_Click'] = ' '.join(str(b.get('caption') or bn).split())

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
        *((code or {}).get('decls') or []),
        '',
        f'Public Sub {open_macro}()',
        '    Set TB_値 = CreateObject("Scripting.Dictionary"): TB_値.CompareMode = vbTextCompare',
        '    Set TB_差分 = CreateObject("Scripting.Dictionary"): TB_差分.CompareMode = vbTextCompare',
        '    TB_閉じる = False',
        '    モダン初期化',
        '    If TB_閉じる Then Exit Sub',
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
        'Private Sub TB_使える(ByVal 名 As String, ByVal 使うか As Boolean)',
        '    TB_差分(名 & ".__enabled") = IIf(使うか, "1", "0")',
        'End Sub',
        '',
        'Private Sub TB_見せる(ByVal 名 As String, ByVal 見せるか As Boolean)',
        '    TB_差分(名 & ".__visible") = IIf(見せるか, "1", "0")',
        'End Sub',
        '',
        'Private Sub モダン初期化()',
    ]
    bodies = (code or {}).get('bodies') or {}
    if _MODERN_INIT in bodies:
        lines += ['    ' + _own_mark(bodies[_MODERN_INIT])] + bodies[_MODERN_INIT]
    elif first_lb and sample_items:
        arr_expr = ', '.join(
            ' & vbTab & '.join(_vb_str(col) for col in str(x).split('\t'))
            for x in sample_items
        )
        sample = [f'    TB_リスト設定 {_vb_quote_flat(first_lb)}, Array({arr_expr})',
                  f'    TB_差分({_vb_quote_flat(first_lb + ".__idx")}) = "0"']
        lines += ['    ' + _sample_mark(sample)] + sample
    else:
        lines.append("    ' 初期データや一覧の投入をここに記述してください")
    lines += ['End Sub', '']

    for ev_name, ek in events:
        lines.append(f'Private Sub {ev_name}()')
        if ev_name in bodies:
            lines += ['    ' + _own_mark(bodies[ev_name])] + bodies[ev_name]
        elif ek == 'cancel':
            lines.append('    TB_閉じる = True: TurboWV2.窓を即隠す')
        elif ek in ('default', 'button'):      # していない事を「しました」と出さない
            lines.append(f'    TB_通知 {_vb_quote_flat(f"「{captions[ev_name]}」の処理はまだ書かれていません（{ev_name}）")}')
        else:
            lines.append(f"    ' {ev_name} の処理をここに記述してください")
        lines += ['End Sub', '']

    lines += (code or {}).get('procs') or []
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
        print('使い方: turbo-build <設計図.json> [--name 名前] [--theme 名前] [--resident] [--embed] [--folder 見せるフォルダ] [--overwrite] [--png] [--test] ／ --sample [出力先.json]')
        return False
    spec_path = pos[0]
    if not os.path.exists(spec_path):
        print(f'エラー: 設計図ファイルが見つかりません: {spec_path}')
        return False
    try:
        spec = json.loads(Path(spec_path).read_text(encoding='utf-8-sig'))
    except json.JSONDecodeError as e:
        print(f'エラー: 設計図の {e.lineno} 行目 {e.colno} 文字目が JSON として読めません（{e.msg}）')
        return False
    wrong = check_turbo_modern_spec(spec)
    if wrong:
        print(f'エラー: 設計図に直す所が {len(wrong)} か所あります（ブックには何も入れていません）')
        for w in wrong:
            print(f'  - {w}')
        return False
    return _build_turbo_spec(args, spec, getattr(args, 'name', None) or spec.get('name') or Path(spec_path).stem)


def _build_turbo_spec(args, spec, base, word='turbo-build', code=None, notes=()):
    """設計図から画面とモジュールを作ってブックに入れる（code: 表のフォームのように、道具が中身まで書く分）"""
    wrong = check_turbo_modern_spec(spec) if code else []
    if wrong:
        print('エラー: ' + ' ／ '.join(wrong))
        return False
    theme = (getattr(args, 'theme', None) or spec.get('theme') or 'standard').strip().lower()
    if theme not in _TURBO_MODERN_TOKENS:
        print(f'エラー: テーマ「{theme}」はありません（選べるテーマ: {_TURBO_THEME_WORDS}）')
        return False

    t0 = time.time()
    xl, wb = get_workbook(None)
    if not wb.Path:
        print('エラー: 先にブックを保存してください（HTML を同じフォルダに置きます）')
        return False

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
    folder_expr = folder_full = None
    if getattr(args, 'folder', None) is not None:
        folder_expr, folder_full, why = turbo_folder_expr(wb.Path, args.folder)
        if why:
            print(f'エラー: {why}')
            return False
    html_file = _html_filename(base + '_turbo')
    html_path = os.path.join(wb.Path, html_file)
    resident = bool(getattr(args, 'resident', False) or spec.get('resident', False))
    old_comp = next((c for c in wb.VBProject.VBComponents if c.Name.lower() == module_name.lower()), None)
    old_src, old_bak, carried = None, None, None
    if old_comp is not None:
        cur = _comp_code(old_comp)
        if int(old_comp.Type) != 1 or _MODERN_GEN_MARK not in cur \
                or not re.search(rf'(?im)^\s*(?:Public\s+)?Sub\s+{re.escape(open_macro)}\s*\(', cur):
            print(f'エラー: モジュール {module_name} は別の物が使っています（--name で名前を変えてください）')
            return False
        if ('Sub TB_表の用意()' in cur) != bool(code):
            other = '設計図から作ったフォーム（turbo-build）' if code else '表から作ったフォーム（turbo-from-table）'
            print(f'エラー: モジュール {module_name} は{other}が使っています（--name で名前を変えてください）')
            return False
        os.makedirs(BACKUP_DIR, exist_ok=True)
        old_bak = os.path.join(BACKUP_DIR, f'{os.path.splitext(wb.Name)[0]}_{module_name}_{time.strftime("%Y%m%d_%H%M%S")}.bas')
        old_comp.Export(old_bak)
        old_src = Path(old_bak).read_bytes().decode('cp932')
        old_comp = None

    if not embed and os.path.exists(html_path):
        if not getattr(args, 'overwrite', False):
            print(f'エラー: {html_path} が既にあります（作り直すなら --overwrite。書き足した処理は残ります）')
            return False
        os.makedirs(BACKUP_DIR, exist_ok=True)
        bk = os.path.join(BACKUP_DIR, f'{os.path.splitext(html_file)[0]}_{time.strftime("%Y%m%d_%H%M%S")}.html')
        shutil.copy2(html_path, bk)
        print(f'前の HTML の控え: {bk}')

    html_doc, w_px, h_px = build_turbo_modern_html(spec, theme=theme)
    vba_src = build_turbo_modern_module(module_name, open_macro, dispatch_macro, html_file, spec, resident=resident, code=code)
    if folder_expr:
        vba_src = show_turbo_folder(vba_src, folder_expr)
    if embed:
        vba_src = embed_turbo_screen(vba_src, html_file, html_doc)
    if old_src is not None:
        vba_src, carried = merge_modern_module(vba_src, old_src, open_macro)

    st = ensure_turbo_runtime(wb)
    if st == 'failed':
        print(f'エラー: {TURBO_RUNTIME_NAME} の導入に失敗しました')
        return False

    def put_back(why):
        """前のモジュールへ戻す（画面のファイルはまだ書いていない）"""
        print(f'エラー: {why}')
        if old_src is not None:
            back = _import_vba_module(wb, old_src.replace('\r\n', '\n').replace('\n', '\r\n'), module_name)
            print('前のモジュールに戻しました' if back else f'前のモジュールへ戻せませんでした。控えから入れてください: {old_bak}')
        return False

    if not _import_vba_module(wb, vba_src, module_name):
        return put_back(f'生成モジュール {module_name} の取り込みに失敗しました')

    # 人が書いた行が混じるので、通らない行を道具が勝手にコメントにはしない
    from vbam_vba import _compile_vbproject
    res = _compile_vbproject(xl, wb) or {}
    compile_err = (str(res.get('detail') or '') or 'コンパイルが通りません') if res.get('ok') is False else None
    if compile_err and old_src is not None and str(res.get('module') or '').lower() == module_name.lower():
        return put_back(f'作り直した {module_name} がコンパイルを通りません: {compile_err}')
    if not embed:
        Path(html_path).write_text(html_doc, encoding='utf-8')

    dt = time.time() - t0
    print(f'===== {word}: {base} → モダン HTML フォーム（{dt:.2f} 秒）=====')
    print(f'HTML: {"モジュールの中" if embed else html_path}（{w_px}×{h_px}px / テーマ {theme} / レイアウト {(spec.get("main") or {}).get("layout", "stack")}）')
    print(f'マクロ: {module_name}.{open_macro}（モード: {"常駐" if resident else "モーダル"}）')
    print(f'ランタイム: {TURBO_RUNTIME_NAME} {TURBO_RUNTIME_VERSION}（{st}）')
    _tell_turbo_folder(folder_full, shown_turbo_folder(old_src))
    if carried is not None:
        print(f'前のモジュールの控え: {old_bak}')
        if carried['kept'] or carried['decls']:
            print('引き継いだ書き足し: ' + '・'.join(carried['kept'] + ([f'宣言 {carried["decls"]} 行'] if carried['decls'] else [])))
        if carried['orphan']:
            print('設計図から部品が消えて、画面につながらなくなった処理（文は残しています）: ' + '・'.join(carried['orphan']))
        if carried['reset']:
            print('道具の物に置き換えた手続き（書き足しがあれば控えから移してください）: ' + '・'.join(carried['reset']))
    if compile_err:
        print(f'全体コンパイル: NG（{compile_err}）')
        return False
    print('全体コンパイル: PASS')
    todo = [n for _k, n, ls in _split_bas(vba_src)[1] if 'の処理はまだ書かれていません' in '\n'.join(ls) and _is_untouched_stub(n, ls)]
    for line in notes:
        print(line)
    if todo:
        print('処理がまだ無いボタン: ' + '・'.join(todo) + '（押すと、まだ書かれていないと画面に出ます）')

    ok = True
    if getattr(args, 'png', False):
        ok = cmd_turbo_shot(SimpleNamespace(posargs=[f'{module_name}.{open_macro}'], out_opt=None)) and ok
    if getattr(args, 'test_flag', False):
        ok = cmd_turbo_test(SimpleNamespace(posargs=[f'{module_name}.{open_macro}'], click=[], key=[], set_vals=[], keep=False)) and ok
    return ok


# ---- turbo-from-table: 表から、検索・追加・修正ができる HTML フォームを作る ----

_TABLE_DECLS = [
    'Private シートの名前 As String, シートの印 As String, テーブル名 As String, 困った訳 As String',
    'Private 見出しの行 As Long, 左の列 As Long, 右の列 As Long, 見出しの並び As String',
    'Private 合計の見出し As String, 合計の見出しの列 As Long, 入力の列 As String, 書く列 As String',
    'Private 欄の並び As Variant, 一覧の並び As Variant, 一覧の行 As Variant, 選んだ位置 As Long',
    'Private 元の字 As Object, 今の行 As Long, 行の控え As String',
]

# 出来事の中身。手続きの説明は中に置く（前に置くと、人が書いたコメントと見分けが付かない）
_TABLE_EVENTS = {
    'モダン初期化': r'''
    ' 開いたとき: 表を探して一覧に並べ、右側は新しい行の入力にする
    TB_表の用意
    If 表の場所() Is Nothing Then
        MsgBox 困った訳, vbExclamation, "表のフォーム"
        TB_閉じる = True
        Exit Sub
    End If
    選択肢を読む
    一覧を読む 0
    新しい欄にする''',
    'lst一覧_Click': r'''
    ' 一覧で選んだ行を右の欄に出す
    Dim 位置 As Long
    位置 = CLng(Val(TB_文字("lst一覧.__idx")))
    If 位置 < 0 Or 位置 > UBound(一覧の行) Then Exit Sub
    If 一覧の行(位置) = 今の行 Then Exit Sub
    If Not 捨ててよいか() Then
        TB_差分("lst一覧.__idx") = CStr(選んだ位置)
        Exit Sub
    End If
    選んだ位置 = 位置
    行を欄に出す CLng(一覧の行(位置))''',
    'btnNew_Click': r'''
    ' 新規: 右の欄を空にして、次の保存で行を足す
    If Not 捨ててよいか() Then Exit Sub
    新しい欄にする
    TB_差分("__focus") = 欄の並び(0)(0)''',
    'btnSave_Click': r'''
    ' 保存: 一覧で選んでいればその行の変えた欄だけを直し、選んでいなければ行を足す
    Dim シート As Worksheet, 行 As Range, 一つ As Variant, 訳 As String, 止める As Boolean, 足した As Boolean

    TB_エラー消す
    Set シート = 表の場所()
    If シート Is Nothing Then
        MsgBox 困った訳, vbExclamation, "保存していません"
        Exit Sub
    End If
    If シート.ProtectContents And Not シート.ProtectionMode Then
        MsgBox "シート「" & シート.Name & "」が保護されているので書けません。保護を外してから保存してください。", vbExclamation, "保存していません"
        Exit Sub
    End If
    If Not 直しかけか() Then
        TB_通知 IIf(今の行 = 0, "まだ何も入力されていません", "変えた所がありません")
        Exit Sub
    End If
    For Each 一つ In 欄の並び
        訳 = 書けない訳(シート, 一つ)
        If Len(訳) > 0 Then
            TB_エラー表示 CStr(一つ(0)), 訳
            If Not 止める Then TB_差分("__focus") = 一つ(0)
            止める = True
        End If
    Next 一つ
    If 止める Then Exit Sub

    If 今の行 > 0 Then
        If 行の印(シート, 今の行) <> 行の控え Then
            MsgBox "開いている間に、表の " & 今の行 & " 行目が変わりました。違う行を直さないよう、書かずに一覧を読み直します。もう一度選んでください。", vbExclamation, "保存していません"
            一覧を読む 0
            新しい欄にする
            Exit Sub
        End If
    End If

    On Error GoTo 書けない
    足した = (今の行 = 0)
    If 足した Then
        Set 行 = 表の次の行(シート)
        番号を振る 行
    Else
        Set 行 = 行の範囲(シート, 今の行)
    End If
    For Each 一つ In 欄の並び
        If 足した Or 今の字(CStr(一つ(0))) <> 元の字(一つ(0)) Then 欄を書く 行.Cells(1, 一つ(1)), 一つ
    Next 一つ
    On Error GoTo 0
    If 足した Then
        一覧を読む 0
        新しい欄にする
        TB_差分("__focus") = 欄の並び(0)(0)
        TB_通知 行.Row & " 行目に追加しました"
    Else
        一覧を読む 今の行
        行を欄に出す 今の行
        TB_通知 今の行 & " 行目を直しました"
    End If
    Exit Sub
書けない:
    訳 = Err.Description
    MsgBox "書き込みの途中で止まりました。表を確かめてください。" & vbCrLf & 訳, vbExclamation, "保存できていません"
    一覧を読む 0
    新しい欄にする''',
    'btnClose_Click': r'''
    ' 閉じる: 保存していない入力があれば確かめる
    If Not 捨ててよいか() Then Exit Sub
    TB_閉じる = True: TurboWV2.窓を即隠す''',
}

_TABLE_PROCS = r'''
Private Function 表の場所() As Worksheet
    ' 表のあるシートを返す。シート名や表の位置が変わっていれば探し直し、見つからなければ Nothing（訳は 困った訳）
    Dim 一枚 As Worksheet, 表 As ListObject, 行番号 As Long, 列番号 As Long
    困った訳 = ""
    For Each 一枚 In ThisWorkbook.Worksheets
        If Len(テーブル名) > 0 Then
            For Each 表 In 一枚.ListObjects
                If 表.Name = テーブル名 And 表.ShowHeaders Then
                    見出しの行 = 表.HeaderRowRange.Row: 左の列 = 表.Range.Column: 右の列 = 左の列 + 表.Range.Columns.Count - 1
                    Set 表の場所 = 一枚
                End If
            Next 表
        ElseIf 一枚.Name = シートの名前 Then
            Set 表の場所 = 一枚
        End If
    Next 一枚
    If 表の場所 Is Nothing And Len(テーブル名) = 0 And Len(シートの印) > 0 Then
        For Each 一枚 In ThisWorkbook.Worksheets
            If 一枚.CodeName = シートの印 Then Set 表の場所 = 一枚
        Next 一枚
    End If
    If 表の場所 Is Nothing Then
        困った訳 = IIf(Len(テーブル名) > 0, "テーブル「" & テーブル名, "シート「" & シートの名前) & "」が見つかりません。"
        Exit Function
    End If
    If 見出しが合うか(表の場所, 見出しの行, 左の列) Then Exit Function
    If Len(テーブル名) = 0 Then
        For 行番号 = 1 To 100
            For 列番号 = 1 To 30
                If 見出しが合うか(表の場所, 行番号, 列番号) Then
                    右の列 = 列番号 + 右の列 - 左の列: 左の列 = 列番号: 見出しの行 = 行番号
                    Exit Function
                End If
            Next 列番号
        Next 行番号
    End If
    Set 表の場所 = Nothing
    困った訳 = "表の見出しが、フォームを作ったときと変わっています。違う列に書かないよう止めました。フォームを作り直してください。"
End Function

Private Function 見出しが合うか(ByVal シート As Worksheet, ByVal 行番号 As Long, ByVal 列番号 As Long) As Boolean
    Dim 見出し As Variant, 番 As Long, 値 As Variant
    見出し = Split(見出しの並び, vbTab)
    For 番 = 0 To UBound(見出し)
        値 = シート.Cells(行番号, 列番号 + 番).Value2
        If IsError(値) Then Exit Function
        If 一行の字(CStr(値)) <> 見出し(番) Then Exit Function
    Next 番
    見出しが合うか = True
End Function

Private Function 表の最後の行(ByVal シート As Worksheet) As Long
    ' 表の最後の行。合計の行か、何も無い行の手前まで（大きな表でも軽いよう 1000 行ずつ読む）
    Dim 上 As Long, 下 As Long, 番 As Long, 列 As Long, 式 As Variant, 有る As Boolean
    表の最後の行 = 見出しの行
    If Len(テーブル名) > 0 Then
        表の最後の行 = 見出しの行 + シート.ListObjects(テーブル名).ListRows.Count
        Exit Function
    End If
    上 = 見出しの行 + 1
    Do While 上 < シート.Rows.Count
        下 = 上 + 999
        If 下 > シート.Rows.Count Then 下 = シート.Rows.Count
        式 = シート.Range(シート.Cells(上, 左の列), シート.Cells(下, 右の列)).FormulaR1C1
        For 番 = 1 To 下 - 上 + 1
            有る = False
            For 列 = 1 To UBound(式, 2)
                If Len(式(番, 列)) > 0 Then 有る = True
                If 式(番, 列) Like "=*:R[[]-1]C[),]*" Then Exit Function
            Next 列
            If Not 有る Then Exit Function
            If 合計の見出しの列 > 0 Then
                If Trim$(式(番, 合計の見出しの列)) = 合計の見出し Then Exit Function
            End If
            表の最後の行 = 上 + 番 - 1
        Next 番
        上 = 下 + 1
    Loop
End Function

Private Sub 一覧を読む(ByVal 選ぶ行 As Long)
    ' 表の今の中身を左の一覧に並べる（選ぶ行 = 印を付ける行番号。0 なら付けない）
    Dim シート As Worksheet, 値 As Variant, 最後 As Long, 番 As Long, 列 As Long, 件数 As Long, 文 As String
    Dim 並び() As String, 行番号の並び() As Long

    選んだ位置 = -1
    Set シート = 表の場所()
    If Not シート Is Nothing Then 最後 = 表の最後の行(シート)
    If 最後 > 見出しの行 Then
        値 = シート.Range(シート.Cells(見出しの行 + 1, 左の列), シート.Cells(最後 + 1, 右の列)).Value
        ReDim 並び(0 To 最後 - 見出しの行 - 1)
        ReDim 行番号の並び(0 To 最後 - 見出しの行 - 1)
        For 番 = 1 To 最後 - 見出しの行
            If Not 値が空か(値, 番) Then
                文 = ""
                For 列 = 0 To UBound(一覧の並び)
                    If 列 > 0 Then 文 = 文 & vbTab
                    文 = 文 & 一行の字(画面の字(値(番, 一覧の並び(列)(0)), CStr(一覧の並び(列)(1))))
                Next 列
                並び(件数) = 文
                行番号の並び(件数) = 見出しの行 + 番
                If 行番号の並び(件数) = 選ぶ行 Then 選んだ位置 = 件数
                件数 = 件数 + 1
            End If
        Next 番
    End If
    If 件数 = 0 Then
        一覧の行 = Array()
        TB_リスト設定 "lst一覧", Array()
    Else
        ReDim Preserve 並び(0 To 件数 - 1)
        ReDim Preserve 行番号の並び(0 To 件数 - 1)
        一覧の行 = 行番号の並び
        TB_リスト設定 "lst一覧", 並び
    End If
    TB_差分("lst一覧.__idx") = CStr(選んだ位置)
    候補を読む
End Sub

Private Sub 候補を読む()
    ' 同じ字が何度も出る列は、表の今の字を候補に出す
    Dim シート As Worksheet, 一つ As Variant, 値 As Variant, 番 As Long, 最後 As Long, 字 As String, 集め As Object
    If UBound(一覧の行) < 0 Then Exit Sub
    最後 = 一覧の行(UBound(一覧の行))
    Set シート = 表の場所()
    For Each 一つ In 欄の並び
        If 一つ(5) = "候補" Then
            Set 集め = CreateObject("Scripting.Dictionary")
            値 = シート.Range(シート.Cells(見出しの行 + 1, 左の列 + 一つ(1) - 1), シート.Cells(最後 + 1, 左の列 + 一つ(1) - 1)).Value
            For 番 = 1 To 最後 - 見出しの行
                If Not IsError(値(番, 1)) Then
                    字 = CStr(値(番, 1))
                    If Len(Trim$(字)) > 0 And InStr(字, vbLf) = 0 And 集め.Count < 300 Then 集め(字) = 1
                End If
            Next 番
            TB_リスト設定 CStr(一つ(0)), 集め.Keys
        End If
    Next 一つ
End Sub

Private Function 値が空か(ByRef 値 As Variant, ByVal 番 As Long) As Boolean
    Dim 列 As Variant
    For Each 列 In Split(入力の列, ",")
        If IsError(値(番, CLng(列))) Then Exit Function
        If Len(CStr(値(番, CLng(列)))) > 0 Then Exit Function
    Next 列
    値が空か = True
End Function

Private Sub 行を欄に出す(ByVal 行番号 As Long)
    Dim シート As Worksheet, 一つ As Variant
    Set シート = 表の場所()
    If シート Is Nothing Then Exit Sub
    今の行 = 行番号
    行の控え = 行の印(シート, 行番号)
    For Each 一つ In 欄の並び
        欄に出す 一つ, 欄の字(一つ, シート.Cells(行番号, 左の列 + 一つ(1) - 1).Value)
    Next 一つ
    TB_エラー消す
    TB_差分("lblMode") = 行番号 & " 行目を直しています"
End Sub

Private Sub 新しい欄にする()
    Dim 一つ As Variant
    今の行 = 0: 行の控え = "": 選んだ位置 = -1
    Set 元の字 = CreateObject("Scripting.Dictionary")
    For Each 一つ In 欄の並び
        欄に出す 一つ, IIf(一つ(2) = "真偽", "0", IIf(一つ(5) = "今日", Format$(Date, "yyyy/m/d"), ""))
    Next 一つ
    TB_エラー消す
    TB_差分("lst一覧.__idx") = "-1"
    TB_差分("lblMode") = "新しい行を追加します"
End Sub

Private Sub 欄に出す(ByVal 一つ As Variant, ByVal 字 As String)
    If 一つ(2) <> "文章" Then 字 = Replace(字, vbLf, "")
    元の字(一つ(0)) = 字
    TB_値書く CStr(一つ(0)), 字
End Sub

Private Function 今の字(ByVal 名 As String) As String
    今の字 = Replace(TB_文字(名), vbCrLf, vbLf)
End Function

Private Function 直しかけか() As Boolean
    Dim 一つ As Variant
    For Each 一つ In 欄の並び
        If 今の字(CStr(一つ(0))) <> 元の字(一つ(0)) Then 直しかけか = True: Exit Function
    Next 一つ
End Function

Private Function 捨ててよいか() As Boolean
    捨ててよいか = True
    If 直しかけか() Then 捨ててよいか = (MsgBox("保存していない入力があります。捨ててよいですか？", vbYesNo + vbExclamation + vbDefaultButton2, "確認") = vbYes)
End Function

Private Function 行の印(ByVal シート As Worksheet, ByVal 行番号 As Long) As String
    ' その行の中身を 1 つの字にする（書く前に、別の行に替わっていないかを見る）
    Dim 式 As Variant, 列 As Long
    式 = シート.Range(シート.Cells(行番号, 左の列), シート.Cells(行番号 + 1, 右の列)).Formula
    For 列 = 1 To UBound(式, 2)
        行の印 = 行の印 & 式(1, 列) & vbTab
    Next 列
End Function

Private Function 一行の字(ByVal 字 As String) As String
    一行の字 = Trim$(Replace(Replace(Replace(字, vbCr, ""), vbLf, " "), vbTab, " "))
End Function

Private Function 欄の字(ByVal 一つ As Variant, ByVal 値 As Variant) As String
    If 一つ(2) <> "真偽" Then
        欄の字 = 画面の字(値, CStr(一つ(2)))
    ElseIf IsError(値) Then
        欄の字 = "0"
    Else
        欄の字 = IIf(LCase$(CStr(値)) = LCase$(CStr(一つ(6))), "1", "0")
    End If
End Function

Private Function 画面の字(ByVal 値 As Variant, ByVal 種類 As String) As String
    ' セルの値を画面の字にする（形:#,##0 は一覧の数の見せ方）
    Dim 数か As Boolean
    If IsError(値) Then 画面の字 = "（エラーの値）": Exit Function
    Select Case VarType(値)
        Case vbDouble, vbDate, vbCurrency: 数か = True
    End Select
    画面の字 = Replace(CStr(値), vbCrLf, vbLf)
    If Not 数か Then Exit Function
    Select Case 種類
        Case "日付", "日時"
            If CDbl(値) >= 1 And CDbl(値) < 2958466 Then
                画面の字 = Format$(CDate(値), "yyyy/m/d")
                If 種類 = "日時" Then 画面の字 = 画面の字 & " " & 時刻の字(CDbl(値) - Int(CDbl(値)))
            End If
        Case "時刻": 画面の字 = 時刻の字(CDbl(値))
        Case "割合": 画面の字 = CStr(Round(CDbl(値) * 100, 8))
        Case "割合%": 画面の字 = CStr(Round(CDbl(値) * 100, 2)) & "%"
        Case Else
            If Left$(種類, 2) = "形:" Then 画面の字 = Format$(CDbl(値), Mid$(種類, 3))
    End Select
End Function

Private Function 時刻の字(ByVal 値 As Double) As String
    ' 24 時間を超える時間（25:30）もそのまま見せる
    Dim 秒 As Double
    If 値 < 0 Or 値 >= 1000 Then 時刻の字 = CStr(値): Exit Function
    秒 = Int(値 * 86400 + 0.5)
    時刻の字 = Int(秒 / 3600) & ":" & Format$(Int(秒 / 60) Mod 60, "00")
    If 秒 - Int(秒 / 60) * 60 > 0 Then 時刻の字 = 時刻の字 & ":" & Format$(秒 - Int(秒 / 60) * 60, "00")
End Function

Private Function 時刻の数(ByVal 字 As String) As Double
    ' 9:30・25:30・9:30:15 を Excel の数にする。時刻と読めなければ -1
    Dim 部 As Variant, 番 As Long
    時刻の数 = -1
    If InStr(字, ":") = 0 Then
        If IsDate(字) Then 時刻の数 = CDbl(TimeValue(字))
        Exit Function
    End If
    部 = Split(字, ":")
    If UBound(部) > 2 Then Exit Function
    For 番 = 0 To UBound(部)
        If Not (部(番) Like "#" Or 部(番) Like "##" Or (番 = 0 And 部(番) Like "###")) Then Exit Function
        If 番 > 0 And Val(部(番)) > 59 Then Exit Function
    Next 番
    時刻の数 = Val(部(0)) / 24 + Val(部(1)) / 1440
    If UBound(部) = 2 Then 時刻の数 = 時刻の数 + Val(部(2)) / 86400
End Function

Private Function 書けない訳(ByVal シート As Worksheet, ByVal 一つ As Variant) As String
    ' 変えた欄の字が、その列に書ける形か。書けなければ画面に出す訳を返す
    Dim 字 As String, 日 As Date
    字 = 今の字(CStr(一つ(0)))
    If 今の行 > 0 And 字 = 元の字(一つ(0)) Then Exit Function
    If Len(Trim$(字)) = 0 Then
        If 一つ(4) Then 書けない訳 = 一つ(3) & "を入力してください"
    Else
        字 = Trim$(StrConv(字, vbNarrow))
        Select Case 一つ(2)
            Case "日付", "日時"
                書けない訳 = "日付で入れてください（例: " & Format$(Date, "yyyy/m/d") & IIf(一つ(2) = "日時", " 9:30", "") & "）"
                If IsDate(字) Then
                    日 = CDate(字)
                    If CDbl(日) >= 1 Then 書けない訳 = ""
                End If
            Case "時刻"
                If 時刻の数(字) < 0 Then 書けない訳 = "時刻で入れてください（例: 9:30）"
            Case "数"
                If Not IsNumeric(字) Then 書けない訳 = "数で入れてください"
            Case "割合"
                If Not IsNumeric(Replace(字, "%", "")) Then 書けない訳 = "% の数で入れてください（例: 8）"
        End Select
    End If
    If Len(書けない訳) > 0 Or 今の行 = 0 Then Exit Function
    If シート.Cells(今の行, 左の列 + 一つ(1) - 1).HasFormula Then 書けない訳 = "このセルには式が入っているので、フォームからは直せません"
End Function

Private Sub 欄を書く(ByVal セル As Range, ByVal 一つ As Variant)
    ' 列の種類に合わせてセルに書く（001 や = で始まる字が、数や式に化けないようにする）
    Dim 字 As String, 数の字 As String
    字 = 今の字(CStr(一つ(0)))
    If 一つ(2) = "真偽" Then
        If 一つ(6) = "True" Then セル.Value = (字 = "1"): Exit Sub
        字 = IIf(字 = "1", 一つ(6), 一つ(7))
    End If
    If Len(Trim$(字)) = 0 Then
        If Not IsEmpty(セル.Value) Then セル.Value = Empty
        Exit Sub
    End If
    数の字 = Trim$(StrConv(字, vbNarrow))
    Select Case 一つ(2)
        Case "日付", "日時"
            If セル.NumberFormat = "General" Or セル.NumberFormat = "@" Then セル.NumberFormat = IIf(一つ(2) = "日付", "yyyy/m/d", "yyyy/m/d h:mm")
            セル.Value = CDate(数の字)
        Case "時刻"
            If セル.NumberFormat = "General" Or セル.NumberFormat = "@" Then セル.NumberFormat = "h:mm"
            セル.Value = 時刻の数(数の字)
        Case "数"
            If セル.NumberFormat = "@" Then セル.NumberFormat = "General"
            セル.Value = CDbl(数の字)
        Case "割合"
            If セル.NumberFormat = "General" Or セル.NumberFormat = "@" Then セル.NumberFormat = "0%"
            セル.Value = CDbl(Replace(数の字, "%", "")) / 100
        Case Else
            If IsNumeric(字) And (一つ(2) = "文字か数" Or 一つ(2) = "真偽" Or VarType(セル.Value) = vbDouble) Then
                If CStr(CDbl(字)) = 字 Then セル.Value = CDbl(字): Exit Sub
            End If
            If InStr("=+-@'", Left$(字, 1)) > 0 Then セル.NumberFormat = "@"
            セル.Value = 字
            If VarType(セル.Value) <> vbString Then
                セル.NumberFormat = "@"
                セル.Value = 字
            End If
            If InStr(字, vbLf) > 0 Then セル.WrapText = True
    End Select
End Sub

Private Sub 番号を振る(ByVal 行 As Range)
    ' 画面に出さない番号の列（No. など）に、上の行までの最大 + 1 を書く
    Dim 列 As Variant, 番号の列 As String
    番号の列 = "," & 入力の列 & ","
    For Each 列 In Split(書く列, ",")
        If InStr(番号の列, "," & 列 & ",") = 0 Then
            If IsEmpty(行.Cells(1, CLng(列)).Value) Then 行.Cells(1, CLng(列)).Value = 次の番号(行.Cells(1, CLng(列)), 見出しの行)
        End If
    Next 列
End Sub

Private Sub 選択肢を読む()
    ' 入力規則（リスト）の今の中身を、選ぶ欄に入れる。読めなければ、作ったときの選択肢のまま
    Dim シート As Worksheet, 一つ As Variant, 式 As String, 先 As Object, セル As Range, 文 As String, 字 As Variant
    Set シート = 表の場所()
    If シート Is Nothing Then Exit Sub
    For Each 一つ In 欄の並び
        If 一つ(5) = "選ぶ" Then
            式 = "": 文 = "": Set 先 = Nothing
            On Error Resume Next
            式 = シート.Cells(見出しの行 + 1, 左の列 + 一つ(1) - 1).Validation.Formula1
            If Left$(式, 1) = "=" Then Set 先 = シート.Evaluate(Mid$(式, 2))
            On Error GoTo 0
            If Not 先 Is Nothing Then
                If TypeOf 先 Is Range Then
                    If 先.Cells.CountLarge <= 5000 Then
                        For Each セル In 先.Cells
                            If Not IsError(セル.Value) Then
                                If Len(CStr(セル.Value)) > 0 Then 文 = 文 & vbTab & 一行の字(CStr(セル.Value))
                            End If
                        Next セル
                    End If
                End If
            ElseIf Len(式) > 0 And Left$(式, 1) <> "=" Then
                For Each 字 In Split(式, ",")
                    If Len(Trim$(字)) > 0 Then 文 = 文 & vbTab & Trim$(字)
                Next 字
            End If
            If Len(文) > 0 Then TB_リスト設定 CStr(一つ(0)), Split(文, vbTab)
        End If
    Next 一つ
End Sub
'''

_TABLE_NEXT_LIST = r'''
Private Function 表の次の行(ByVal 表のシート As Worksheet) As Range
    ' テーブルの空いた行（最後に値のある行の次）。無ければ 1 行足す（式の列と書式はテーブルが引き継ぐ）
    Dim 表 As ListObject, 番 As Long, 最後 As Long
    Set 表 = 表のシート.ListObjects(テーブル名)
    For 番 = 表.ListRows.Count To 1 Step -1
        If Not 入力が空か(表.ListRows(番).Range) Then
            最後 = 番
            Exit For
        End If
    Next 番
    If 最後 < 表.ListRows.Count Then
        Set 表の次の行 = 表.ListRows(最後 + 1).Range
    Else
        Set 表の次の行 = 表.ListRows.Add.Range
    End If
End Function

Private Function 行の範囲(ByVal 表のシート As Worksheet, ByVal 行番号 As Long) As Range
    Set 行の範囲 = 表のシート.Range(表のシート.Cells(行番号, 左の列), 表のシート.Cells(行番号, 右の列))
End Function
'''


def _own_procs(text):
    """道具が書く手続きの並びに、手つかずかを見分ける印を付ける（前のコメントは中へ移す）"""
    out = []
    for _key, _name, lines in _split_bas(text)[1]:
        at = next(i for i, ln in enumerate(lines) if _BAS_PROC_HEAD.match(ln))
        while lines and not lines[-1].strip():
            lines.pop()
        body = ['    ' + ln.strip() for ln in lines[:at] if ln.strip()] + lines[at + 1:-1]
        out += [lines[at], '    ' + _own_mark(body)] + body + [lines[-1], '']
    return out


def table_form_design(shape, base, theme='blue'):
    """表の見立て（vbam_htmlform.read_table_shape）→ (設計図, 中身)。中身は build_turbo_modern_module の code"""
    from vbam_htmlform import _NEXT_NUMBER, _PLAIN_NEXT, _ROW_HELPERS
    fields, used, today = [], set(), False
    for f in shape['fields']:
        f = dict(f)
        vals = shape['values'].get(f['offset']) or []
        f['label'] = ' '.join(f['header'].split())
        if f['control'] in ('text', 'datalist') and any('\n' in str(v) for v in vals):
            f['control'] = 'textarea'
        if f['control'] == 'textarea':
            f['kind'] = '文章'
        elif f['control'] == 'select' or (f['kind'] == '文字' and vals and all(
                isinstance(v, (int, float)) and not isinstance(v, bool) for v in vals)):
            f['kind'] = '文字か数'
        prefix = {'select': 'cmb', 'checkbox': 'chk'}.get(f['control'], 'txt')
        ident = turbo_ident(f['label'], '列')
        if check_vba_identifier(prefix + ident):
            ident = f'列{f["offset"]}'
        name, n = prefix + ident, 2
        while name.lower() in used:
            name, n = f'{prefix}{ident}_{n}', n + 1
        used.add(name.lower())
        f['ctl'] = name
        # 今日の日付を入れておくのは最初の日付の列だけ（納期・完了日まで今日にしない）
        f['start'] = {'select': '選ぶ', 'datalist': '候補'}.get(f['control'], '')
        if f['control'] == 'date' and not today:
            f['start'], today = '今日', True
        fields.append(f)
    shown = [f for f in fields if f['control'] != 'auto']

    items = []
    hint = {'日付': '例: 2026/4/1', '日時': '例: 2026/4/1 9:30', '時刻': '例: 9:30', '割合': '% の数（例: 8）'}
    for f in shown:
        it = {'type': f['control'] if f['control'] in ('select', 'textarea', 'checkbox', 'date', 'number') else 'combo' if f['control'] == 'datalist' else 'text',
              'name': f['ctl'], 'label': f['label'], 'required': f['required']}
        if it['type'] == 'select':
            it['options'] = [''] + [o for o in dict.fromkeys(' '.join(o.split()) for o in f['items']) if o]
        elif it['type'] == 'combo':
            it['options'] = f['items']
        elif f['kind'] in hint:
            it['placeholder'] = hint[f['kind']]
        items.append(it)

    # 一覧: 左から 5 列を見せ、残りの列も検索には当てる
    cols = shape['columns']
    weigh = [max([len(c['header'])] + [_text_width(x) for x in c['texts']]) for c in cols[:5]]
    listbox = {'type': 'listbox', 'name': 'lst一覧', 'label': f'{base}の一覧', 'columns': [c['header'] or f'列{i}' for i, c in enumerate(cols[:5], 1)],
               'col_widths': [f'{max(2, min(18, n))}fr' for n in weigh], 'col_align': ['right' if c['right'] else '' for c in cols[:5]],
               'show_cols': len(cols[:5]), 'keep_sel': True, 'empty_text': '表に行がありません（右で入力して「保存」で足せます）'}
    wide = len(items) > 8
    spec = {
        'name': base, 'title': f'{base}のフォーム', 'width': 1200 if wide else 1000, 'resizable': True, 'theme': theme,
        'header': {'search': {'name': 'txtSearch', 'placeholder': '検索（どの列の字でも探します）'}, 'badge': {'name': 'lblCount'}},
        'main': {'layout': 'split', 'right_cols': 2 if wide else 1, 'items': [listbox] + items},
        'footer': {'hint': '新しい行を追加します', 'hint_name': 'lblMode', 'buttons': [
            {'name': 'btnNew', 'caption': '新規'},
            {'name': 'btnSave', 'caption': '保存', 'default': True, 'validate': False},
            {'name': 'btnClose', 'caption': '閉じる', 'cancel': True}]},
    }
    spec['height'] = max(460, min(680, _estimate_modern_height(spec)))

    total = shape['label'] or (0, '')
    setup = ['Private Sub TB_表の用意()', "    ' フォームを作ったときの表の形（作り直すと新しくなる）"]
    for lhs, text in (('シートの名前', shape['sheet']), ('シートの印', shape['code_name']), ('テーブル名', shape['table'] or ''),
                      ('見出しの並び', '\t'.join(c['header'] for c in cols)), ('合計の見出し', total[1]),
                      ('入力の列', ','.join(str(f['offset']) for f in shown)), ('書く列', ','.join(str(f['offset']) for f in fields))):
        setup += _vb_assign_lines(lhs, text)
    setup += [f'    見出しの行 = {shape["header_row"]}: 左の列 = {shape["first_col"]}: 右の列 = {shape["last_col"]}: 合計の見出しの列 = {int(total[0])}',
              "    ' 欄: 部品の名前・表の左から何列目か・種類・見出し・必須・初めの値・チェックの字・外した字",
              f'    ReDim 欄の並び(0 To {len(shown) - 1})']
    for i, f in enumerate(shown):
        setup.append(f'    欄の並び({i}) = Array({_vb_str(f["ctl"])}, {f["offset"]}, "{f["kind"]}", {_vb_str(f["label"])}, {bool(f["required"])}, '
                     f'"{f["start"]}", {_vb_str(f["true"])}, {_vb_str(f["false"])})')
    setup += ["    ' 一覧: 表の左から何列目か・見せ方", f'    ReDim 一覧の並び(0 To {len(cols) - 1})']
    setup += [f'    一覧の並び({i}) = Array({c["offset"]}, "{c["kind"]}")' for i, c in enumerate(cols)]
    setup.append('End Sub')
    code = {
        'decls': [d + _TOOL_DECL for d in _TABLE_DECLS],
        'bodies': {k: v.strip('\n').split('\n') for k, v in _TABLE_EVENTS.items()},
        'procs': _own_procs('\n'.join(setup) + '\n\n' + _TABLE_PROCS + '\n' + '\n'.join(_ROW_HELPERS + _NEXT_NUMBER) + '\n'
                            + (_TABLE_NEXT_LIST if shape['table'] else '\n'.join(_PLAIN_NEXT))),
    }
    return spec, code, fields


def _text_width(text):
    """全角を 2 と数えた長さの半分（一覧の列の幅の割り振りに使う）"""
    return -(-sum(2 if ord(ch) > 0xFF and not 0xFF61 <= ord(ch) <= 0xFF9F else 1 for ch in str(text)) // 2)


def cmd_turbo_from_table(args):
    """表から、検索・追加・修正ができる HTML フォームを作る: turbo-from-table [テーブル名|範囲|シート!範囲] [--name 名前] [--theme 名前] [--embed] [--folder 見せるフォルダ] [--overwrite]"""
    from vbam_htmlform import read_table_shape
    xl, wb = get_workbook(None)
    pos = list(args.posargs or [])
    shape = read_table_shape(xl, wb, pos[0] if pos else None)
    if isinstance(shape, str):
        print(f'エラー: {shape}')
        return False
    base = str(getattr(args, 'name', None) or shape['table'] or shape['sheet'])
    if not any(f['control'] != 'auto' for f in shape['fields']):
        print('エラー: 入力する列がありません（式と番号の列だけの表です）')
        return False
    spec, code, fields = table_form_design(shape, base, theme=(getattr(args, 'theme', None) or 'blue').strip().lower())
    words = {'文字か数': '文字（数は数のまま）', '文章': '長い文字', '真偽': 'チェック', '番号': '番号（画面に出さず、上の最大＋1 を書く）', '割合': '割合（8 → 8%）', '日付': '日付（カレンダーつき）'}
    notes = [f'表: {"テーブル " + shape["table"] if shape["table"] else shape["sheet"] + "!" + shape["address"]}（今 {shape["data_n"]} 行）']
    notes += [f'  - {f["label"]}: {"選択肢（入力規則の今の中身）" if f["control"] == "select" else "候補つきの文字（候補は表の今の字）" if f["start"] == "候補" else words.get(f["kind"], f["kind"])}'
              f'{" [必須]" if f["required"] else ""}{"（初めは今日）" if f["start"] == "今日" else ""}' for f in fields]
    if shape['formulas']:
        notes.append('  式の列（一覧に出すだけで、フォームからは書かない）: ' + '・'.join(shape['formulas']))
    if shape['total_row']:
        notes.append(f'  合計の行: {shape["total_row"]} 行目。追加はその上に入る')
    if shape['protected']:
        notes.append('注意: このシートは保護されています。保護を外すまで、保存は書かずに知らせます')
    return _build_turbo_spec(args, spec, base, word='turbo-from-table', code=code, notes=notes)
