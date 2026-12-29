# -*- coding: utf-8 -*-
"""vbam_turbo_merge.py - 標準モジュールの数を減らす（2026-12-29）

フォーム 1 枚ごとに出来る TB_… を 1 本（TB_フォーム）にまとめ、頼まれれば人のマクロのモジュールも 1 本にまとめる。
同じ名前の手続き・変数は、後ろに元の名前を付けて分け、呼んでいる側（モジュール名.手続き・文字で書いたマクロ名・ボタン）も付け替える。
入口は vbam_turbo_book.py（turbo-book は変換の続きで、turbo-merge は変換済みのブックに）。どちらも写しの上だけで動く。
"""
import collections
import contextlib
import os
import re
import tempfile

import vbam_turbo as vt
from vbam_turbo_wv2 import TURBO_RUNTIME_NAME

FORM_MODULE = 'TB_フォーム'
_WORD = r'[^\W\d]\w*'
_TOKEN = re.compile(rf'(?<![\w.!]){_WORD}(?!\w)(?!\s*:=)')
_HEAD = re.compile(rf'(?i)\s*(?:(Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+({_WORD})')
_FOOT = re.compile(r'(?i)(?:^|:)\s*End\s+(?:Sub|Function|Property)\s*$')
_MADE_NOTES = (vt._TURBO_GEN_MARK, "' すべてのボタン・イベントは開いたまま", "' (元の UserForm に")


def split_parts(line):
    """1 行 → [(コードか, 文)]。文字とコメントはコードでない"""
    out, buf, quoted = [], '', False
    for i, ch in enumerate(line):
        if quoted:
            buf += ch
            if ch == '"':
                out.append((False, buf))
                buf, quoted = '', False
        elif ch == '"':
            out.append((True, buf))
            buf, quoted = '"', True
        elif ch == "'":
            return out + [(True, buf), (False, line[i:])]
        else:
            buf += ch
    return out + [(not quoted, buf)]


def _code(line):
    return ''.join(t if c else ('""' if t.startswith('"') else '') for c, t in split_parts(line))


def _logical(lines):
    """続きの行（ _ ）をつないで (始まり, 終わりの次, コード) を順に返す"""
    i = 0
    while i < len(lines):
        j, c = i + 1, _code(lines[i])
        while c.rstrip().endswith(' _') and j < len(lines):
            c = c.rstrip()[:-1] + _code(lines[j])
            j += 1
        yield i, j, c
        i = j


def _flat(text):
    while (cut := re.sub(r'\([^()]*\)', '', text)) != text:
        text = cut
    return text


def _names_in(text):
    return re.findall(rf'(?i)(?:^|,)\s*(?:(?:Optional|ByVal|ByRef|ParamArray|WithEvents)\s+)*({_WORD})', _flat(text))


def scan_module(lines):
    """モジュールの行 → 持っている名前・外から見える名前・型の中の行・最初の手続き・手続きごとの「宣言していない語」"""
    names, opened, typed, procs, loose_words = {}, set(), set(), [], set()
    first, cur, block = None, None, None

    def own(name, vis):
        names.setdefault(name.lower(), name)
        if vis != 'private':
            opened.add(name.lower())
    for i, j, c in _logical(lines):
        s = c.strip()
        if lines[i].startswith('Attribute '):
            continue
        if cur is not None:
            if _FOOT.search(s):
                procs.append((cur[0], cur[1], j))
                cur = None
            continue
        if block:
            if re.match(r'(?i)End\s+(Type|Enum)\b', s):
                block = None
            elif block[0] == 'enum':
                m = re.match(_WORD, s)
                if m:
                    own(m.group(0), block[1])
            else:
                typed.update(range(i, j))
            continue
        m = _HEAD.match(s)
        if m:
            own(m.group(3), (m.group(1) or 'public').lower())
            first = i if first is None else first
            cur = (i, j)
            if _FOOT.search(s):
                procs.append((i, j, j))
                cur = None
            continue
        loose_words.update(w.lower() for w in _TOKEN.findall(s))
        m = re.match(rf'(?i)(?:(Public|Private)\s+)?(Type|Enum)\s+({_WORD})\s*$', s)
        if m:
            vis = (m.group(1) or 'public').lower()
            own(m.group(3), vis)
            block = (m.group(2).lower(), vis)
            continue
        m = re.match(rf'(?i)(?:(Public|Private)\s+)?Declare\s+(?:PtrSafe\s+)?(?:Function|Sub)\s+({_WORD})', s)
        if m:
            own(m.group(2), (m.group(1) or 'public').lower())
            continue
        m = re.match(r'(?i)(Private|Dim|Public|Global|Const)\s+(?:Const\s+)?(.*)', s)
        if m:
            for n in _names_in(m.group(2)):
                own(n, 'public' if m.group(1).lower() in ('public', 'global') else 'private')
    free = []
    for beg, head_end, end in procs:
        said, words, redim = set(), {}, set()
        for i, _j, c in _logical(lines[beg:end]):
            if i == 0:
                said.update(n.lower() for n in _names_in(c[c.find('(') + 1:c.rfind(')')] if '(' in c else ''))
            if lines[beg + i].startswith('Attribute '):
                continue
            for st in c.split(':'):
                m = re.match(r'(?i)\s*(?:Dim|Static|Const)\s+(.*)', st)
                if m and i:
                    said.update(n.lower() for n in _names_in(m.group(1)))
                redim.update(x.lower() for x in re.findall(rf'(?i)\bReDim\s+(?:Preserve\s+)?({_WORD})', st))
            for w in _TOKEN.findall(c):
                words.setdefault(w.lower(), w)
        free.append((head_end, {k: v for k, v in words.items() if k not in said}, redim))
    return {'names': names, 'open': opened, 'typed': typed, 'first': first, 'free': free, 'head_words': loose_words}


def _option(lines, word):
    for ln in lines:
        m = re.match(rf'(?i)\s*Option\s+{word}\b\s*(\w*)', _code(ln))
        if m:
            return (m.group(1) or 'yes').lower()
    return ''


def loose_arrays(lines, typed=()):
    """下限（To）を書いていない配列の行。Option Base の違うモジュールへ移すと、始まりの番号が変わる"""
    out = []
    for i, _j, c in _logical(lines):
        hit = bool(re.search(r'(?i)(?<![\w.])Array\s*\(', c))
        for st in c.split(':'):
            m = re.search(r'(?i)(?:^|\bThen\b|\bElse\b)\s*(?:ReDim|Dim|Static|Private|Public|Global)\b(.*)', st)
            if i in typed:
                body = st
            elif m and not re.search(r'(?i)\b(?:Sub|Function|Property|Declare|Const)\b', st):
                body = m.group(1)
            else:
                continue
            depth, buf = 0, ''
            for ch in body:
                if ch == ')' and depth == 1 or ch == ',' and depth == 1:
                    hit = hit or bool(buf.strip() and not re.search(r'(?i)\bTo\b', buf))
                    buf = ''
                elif depth:
                    buf += ch
                depth += (ch == '(') - (ch == ')')
        if hit:
            out.append(lines[i].strip())
    return out


def _swap(line, ren, typed=False):
    out = ''
    for is_code, t in split_parts(line):
        if is_code:
            keep = ''
            if typed:                    # 型の中の「名前 As 型」は、型だけを見る
                m = re.search(r'(?i)\sAs\s', t)
                keep, t = (t[:m.end()], t[m.end():]) if m else (t, '')
            t = keep + _TOKEN.sub(lambda m: ren.get(m.group(0).lower(), m.group(0)), t)
        out += t
    return out


def follow(line, moves):
    """「元のモジュール.手続き」と、文字で書いた "元のモジュール.手続き"・"'本'!元のモジュール.手続き" を、まとめた先へ付け替える"""
    if '.' not in line:
        return line
    mods = '|'.join(sorted(map(re.escape, moves), key=len, reverse=True))

    def to(m):
        new, ren, names = moves[m.group(2).lower()]
        k = m.group(3).lower()
        return f'{m.group(1)}{new}.{ren.get(k, m.group(3))}' if k in names else m.group(0)
    out = ''
    for is_code, t in split_parts(line):
        if is_code:
            t = re.sub(rf'(?i)((?<![\w.!]))({mods})\.(\w+)', to, t)
        elif t.startswith('"'):
            t = re.sub(rf'(?i)(^"|!)({mods})\.(\w+)', to, t)
        out += t
    return out


def merge_sources(srcs, new, tags=None, outside=()):
    """標準モジュール何本かを 1 本にする（純 Python）。srcs = [(モジュール名, 行の並び)]。
    tags = {モジュール名: 後ろに付ける名} を渡すとフォームのまとめ（同じ名前は全部に付け、TB_… はいつも付ける）。
    渡さなければ人のマクロのまとめ（先に出た方の名前を残す）→ (行の並び, {モジュール名: {小文字の名: 新しい名}}, {モジュール名: 調べた物}, 気づき)"""
    forms = tags is not None
    tags = tags or {m: m for m, _ in srcs}
    info = {m: scan_module(ls) for m, ls in srcs}
    count = collections.Counter(n for m in info for n in info[m]['names'])
    ren, dims, notes = {m: {} for m, _ in srcs}, {m: {} for m, _ in srcs}, []

    def rename(m, n):
        ren[m][n] = f"{info[m]['names'][n]}_{tags[m]}"
    for n, k in count.items():
        own = [m for m, _ in srcs if n in info[m]['names']]
        if k > 1:
            seen = [m for m in own if n in info[m]['open']]
            stay = seen[0] if len(seen) == 1 or (seen and not forms) else ('' if forms else own[0])
            for m in own:
                if m != stay:
                    rename(m, n)
            if not forms and len(seen) > 1:
                notes.append(f"同じ名前のマクロを分けました: {info[own[0]]['names'][n]} → " + '・'.join(ren[m][n] for m in own if n in ren[m]))
        elif forms and n.startswith('tb_') and own[0] != new:
            rename(own[0], n)
    # 宣言していない変数が、隣から来た Private の変数につながらないようにする
    for m, _ in srcs:
        for n in info[m]['names']:
            if n in info[m]['open'] or n in ren[m]:
                continue
            for o, _ in srcs:
                if o == m or n in info[o]['names']:
                    continue
                hits = [(at, words[n], n in redim) for at, words, redim in info[o]['free'] if n in words]
                if n in info[o]['head_words'] or (hits and (forms or n in outside)):
                    rename(m, n)
                    break
                for at, word, redim in hits:
                    dims[o].setdefault(at, []).append(f"    Dim {word}{'()' if redim else ''}")
    after = [ren[m].get(n, v).lower() for m in info for n, v in info[m]['names'].items()]
    twice = sorted(n for n, k in collections.Counter(after).items() if k > 1)
    if twice:
        raise ValueError('名前が分けきれません: ' + '・'.join(twice[:5]))
    base = _option(srcs[0][1], 'Base') or '0'
    compare = {_option(ls, 'Compare') or 'binary' for _, ls in srcs}
    if len(compare) > 1:
        raise ValueError('Option Compare の違うモジュールは、文字の比べ方が変わるのでまとめられません')
    head, body = [], []
    for k, (m, ls) in enumerate(srcs):
        if (_option(ls, 'Base') or '0') != base:
            bad = loose_arrays(ls, info[m]['typed'])
            if bad:
                raise ValueError(f'{m}: Option Base が違い、始まりの番号を書いていない配列があります: {bad[0]}')
        first = len(ls) if info[m]['first'] is None else info[m]['first']
        while first and (not ls[first - 1].strip() or ls[first - 1].lstrip().startswith("'")):
            first -= 1
        out = {True: [], False: []}
        for i, ln in enumerate(ls):
            if dims[m].get(i) and not ln.startswith('Attribute '):
                out[False] += dims[m].pop(i)
            elif dims[m].get(i):
                dims[m][i + 1] = dims[m].pop(i)
            if i < first and re.match(r'(?i)\s*Option\s', ln) or ln.startswith(_MADE_NOTES):
                continue
            out[i < first].append(_swap(ln, ren[m], i in info[m]['typed']))
        rule = [f"'======== {m[3:] if forms and m.startswith('TB_') else m} ========"] if (forms and m != new) or (not forms and k) else []
        for to, part in ((head, out[True]), (body, out[False])):
            while part and not part[0].strip():
                part.pop(0)
            while part and not part[-1].strip():
                part.pop()
            to += rule + part + [''] if part else []
    top = ['Option Explicit'] if all(_option(ls, 'Explicit') for _, ls in srcs) else []
    top += ['Option Base 1'] if base == '1' else []
    top += [f'Option Compare {compare.pop().capitalize()}'] if compare != {'binary'} else []
    top += ['Option Private Module'] if all(_option(ls, 'Private') for _, ls in srcs) else []
    lines = top + head + body
    long = [ln for ln in lines if len(ln.encode('cp932', 'replace')) > 1020]
    if long:
        raise ValueError(f'1 行が長すぎます（VBA は 1023 字まで）: {long[0][:60]}…')
    return lines, ren, info, notes


def _export_lines(comp, folder):
    path = os.path.join(folder, f'{len(os.listdir(folder))}.bas')
    comp.Export(path)
    with open(path, 'rb') as f:
        lines = f.read().decode('cp932', 'replace').replace('\r\n', '\n').rstrip('\n').split('\n')
    return [ln for ln in lines if not ln.startswith('Attribute VB_Name')]


def _short_tags(names):
    """TB_検索フォーム → 検索。短くしてぶつかるなら、短くしない"""
    full = {m: m[3:] if m.startswith('TB_') else m for m in names}
    short = {m: re.sub(r'フォーム$', '', t) or t for m, t in full.items()}
    return short if len({t.lower() for t in short.values()}) == len(short) else full


def _drop_forms(wb, made):
    """変換し終わった元の UserForm を外す。まだ名指しされている物は残す → (外した名, 残した名)"""
    comps = list(wb.VBProject.VBComponents)
    old = [c for c in comps if int(c.Type) == 3 and f"tb_{vt.turbo_ident(c.Name, 'フォーム')}"[:31].lower() in made]
    gone = {c.Name for c in old}
    text = '\n'.join(vt._comp_code(c) for c in comps if c.Name not in gone and c.Name != TURBO_RUNTIME_NAME)
    code = '\n'.join(_code(ln) for ln in text.splitlines() if not ln.lstrip().startswith("'"))
    drop, keep = [], []
    for c in old:
        n = re.escape(c.Name)
        used = re.search(rf'(?i)(?<![\w.!]){n}\s*\.\s*\w|\b(?:As|New)\s+(?:New\s+)?{n}(?!\w)', code) or ('UserForms' in code and f'"{c.Name}"' in text)
        (keep if used else drop).append(c)
    names = [c.Name for c in drop], [c.Name for c in keep]
    for c in drop:
        wb.VBProject.VBComponents.Remove(c)
    return names


def merge_in_book(xl, wb, join=()):
    """ブックの部品をまとめる（保存はしない）。join = [(まとめ先, [元のモジュール…])] → (うまくいったか, 返事の行)。できない訳は ValueError"""
    from vbam_vba import _compile_vbproject
    comps = {c.Name.lower(): c for c in wb.VBProject.VBComponents}
    before = sum(int(c.Type) == 1 for c in comps.values())
    made = [c.Name for c in comps.values() if int(c.Type) == 1 and vt._TURBO_GEN_MARK in vt._comp_code(c)[:1500]]
    groups = [(FORM_MODULE, made, _short_tags(made))] if len(made) > 1 else []
    for new, olds in join:
        lost = [m for m in (new, *olds) if m.lower() not in comps or int(comps[m.lower()].Type) != 1]
        if lost:
            raise ValueError('標準モジュールがありません: ' + '・'.join(lost))
        groups.append((comps[new.lower()].Name, [comps[m.lower()].Name for m in (new, *olds)], None))
    if not groups:
        raise ValueError('まとめる物がありません（ターボの窓のモジュールは 1 本以下です）')
    inside = {m.lower() for _, names, _ in groups for m in names}
    with tempfile.TemporaryDirectory(prefix='turbo_merge_') as folder:
        text = {m: _export_lines(comps[m.lower()], folder) for _, names, _ in groups for m in names}
    seen = {c.Name: scan_module(vt._comp_code(c).split('\r\n'))['open'] for c in comps.values() if int(c.Type) == 1 and c.Name not in text}
    seen.update({m: scan_module(ls)['open'] for m, ls in text.items()})
    moves, built, said = {}, {}, []
    for new, names, tags in groups:
        outside = set().union(*(v for m, v in seen.items() if m not in names))
        lines, ren, info, notes = merge_sources([(m, text[m]) for m in names], new, tags, outside)
        moves.update({m.lower(): (new, ren[m], info[m]['names']) for m in names})
        if tags is not None:
            who = [x for m in names for x in (re.findall('「([^」]+)」', text[m][0]) if m == new else [m[3:]])]
            lines = [f"{vt._TURBO_GEN_MARK}{'」「'.join(who)}」から生成した窓を 1 本にまとめた部品", *lines]
        built[new] = lines
        said += notes
    gone, kept = _drop_forms(wb, {m.lower() for m in made})
    for c in list(wb.VBProject.VBComponents):
        if c.Name.lower() in inside or c.Name == TURBO_RUNTIME_NAME:
            continue
        old = vt._comp_code(c).split('\r\n')
        vt._apply_line_edits(c.CodeModule, vt._line_edits(old, [follow(ln, moves) for ln in old]))
    for new, names, _tags in groups:
        for m in names:
            if m.lower() != new.lower():
                wb.VBProject.VBComponents.Remove(wb.VBProject.VBComponents(m))
        src = '\r\n'.join([f'Attribute VB_Name = "{new}"', *(follow(ln, moves) for ln in built[new])]) + '\r\n'
        if not vt._import_vba_module(wb, src, new):
            return False, [f'{new} を入れられませんでした']
    for ws in wb.Worksheets:
        for sh in ws.Shapes:
            with contextlib.suppress(Exception):      # マクロを持てない図形
                old = str(sh.OnAction or '')
                now = follow(f'"{old}"', moves)[1:-1]
                if now != old:
                    sh.OnAction = now
    res = _compile_vbproject(xl, wb) or {}
    if res.get('ok') is False:
        return False, [str(res.get('detail') or 'コンパイルが通りません')]
    after = sum(int(c.Type) == 1 for c in wb.VBProject.VBComponents)
    said.insert(0, f'標準モジュール: {before} 本 → {after} 本（' + '／'.join(f'{new} ← {len(names)} 本' for new, names, _ in groups) + '）')
    if gone:
        said.append(f'元の UserForm {len(gone)} 枚を外しました（元のブックに残っています）')
    if kept:
        said.append('まだ名指しされているので残した UserForm: ' + '・'.join(kept))
    return True, said
