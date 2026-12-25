# -*- coding: utf-8 -*-
"""道具の .py を手で読んだ・手で書き換えたときも、py_inspect / py_fix と同じ効き目を出す（2026-12-25・Excel と GAS のマネージャーで同じ物）。

道具を撃つたびに動く Claude Code のフック（after）の中身:
  手で書き換えた（Edit・Write・sed・自分の台本）→ 前の姿の写しと比べて、構文・足りない import・呼び元・当たる試験まで確かめ、
    控えも取る（py_fix(undo=True) で戻せる）。撃ち足さなくてよいように、落ちたら直す材料まで出す。
  手で読んだ（Read・Grep・sed・grep）→ 見えた関数と、その中で使う物・試験の番地を添え、まだ要る分を 1 回で読む py_inspect を渡す。
頼みごとに読んだ回数・直した回数と、2 手（読む 1 回・直す 1 回）で済まなかった理由も数える（tally）。

道具ごとに違う所（見るファイル・試験の選び方・裏の試験）は kit で受け取る。kit の持ち物:
  PATS（見るファイルの形）・mark(種類, **添え物)・marks()・pick(直した所) → {"ids", "total"}・bg()・extra(変わった物) → (直す所, 知らせ)
"""
import contextlib
import fnmatch
import hashlib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import zlib
from pathlib import Path

MATCHER = "Edit|Write|Bash|PowerShell|Read|Grep"
OTHERS_SEC = 180             # この会話の手でない変わりは、この秒数までは触らない（ほかの会話の手がまだ終わっていないかもしれない）
TEST_LIMIT = 45.0
# 同期・公開・git の行き来で変わった分は、直しではない（覚え直すだけ）
QUIET = re.compile(r"\bsync_tools\.py\b|\bpublish_all\.py\b|"
                   r"\bgit\b[^\n|;&]*\b(?:checkout|switch|pull|merge|rebase|restore|reset|stash)\b")
MOVES = re.compile(r"\b(?:cp|mv|copy|move|robocopy|rsync|tar|unzip|Copy-Item|Move-Item)\b", re.I)
WRITES = re.compile(r"\bpy(?:thon)?[\d.]*(?:\.exe)?\b|\bsed\b[^|;&\n]*\s-\w*i|>|\b(?:perl|node|tee|patch|ruff|black|bash|sh|git\s+apply)\b|"
                    r"\.ps1\b|Set-Content|Add-Content|Out-File|WriteAll|Remove-Item|\brm\b", re.I)


# ---- 前の姿の写し ----
def home(root) -> Path:
    root = Path(root).resolve()
    name, base = re.sub(r"[^\w.-]", "_", root.name), Path(tempfile.gettempdir()).resolve()
    if "PYTEST_CURRENT_TEST" in os.environ and base in root.parents:      # 試験の台の写しは、台の隣に置く（本物の置き場に溜めない）
        base = root.parent
    return base / "py_fix_mirror" / f"{name}_{zlib.crc32(str(root).lower().encode('utf-8')):08x}"


def _load(p: Path):
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None


def _save(p: Path, d) -> None:
    try:
        p.parent.mkdir(parents=True, exist_ok=True)
        t = p.with_name(f"{p.name}.{os.getpid()}")
        t.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
        os.replace(t, p)
    except OSError:
        pass


@contextlib.contextmanager
def _lock(d: Path, wait: float):
    d.mkdir(parents=True, exist_ok=True)
    f, t0, fd = d / "lock", time.time(), None
    while fd is None:
        try:
            fd = os.open(f, os.O_CREAT | os.O_EXCL)
        except OSError:
            with contextlib.suppress(OSError):
                if time.time() - f.stat().st_mtime > 30:      # 落ちた回の置き去り
                    f.unlink()
            if time.time() - t0 > wait:
                break
            time.sleep(0.02)
    try:
        yield fd is not None
    finally:
        if fd is not None:
            os.close(fd)
            with contextlib.suppress(OSError):
                f.unlink()


def scan(root, pats) -> dict:
    """{相対パス: [更新の時刻, 大きさ]}"""
    out = {}
    for pat in pats:
        sub, _, ext = pat.rpartition("/")
        try:
            with os.scandir(Path(root) / sub if sub else root) as it:
                for e in it:
                    if fnmatch.fnmatch(e.name, ext) and not e.name.startswith("_pyfails_") and e.is_file():
                        st = e.stat()
                        out[f"{sub}/{e.name}" if sub else e.name] = [st.st_mtime_ns, st.st_size]
        except OSError:
            continue
    return out


def changed(root, pats, mine=None, only=None, wait: float = 1.5) -> list:
    """前に見た姿から変わったファイル → [(相対パス, 前の中身か None, 今の中身か None)]。

    mine(相対パス, 更新の時刻か None) が真の物だけを返す。mine が無ければ黙って覚え直す（py_fix が自分で書いた・同期した）。
    only: 見る相対パスの集まり。初めての 1 回は写しを取るだけ。
    """
    root, d, out = Path(root), home(root), []
    with _lock(d, wait) as got:
        if not got:
            return []
        now, st = scan(root, pats), _load(d / "state.json")
        first, st, put = st is None, st or {}, False
        for rel in sorted(set(st) | set(now)):
            sig = now.get(rel)
            if st.get(rel) == sig or (only is not None and not first and rel not in only):
                continue
            copy = d / "files" / rel.replace("/", "__")
            try:
                old = copy.read_bytes() if rel in st and copy.is_file() else None
                if sig is None:
                    if mine is not None and mine(rel, None) and old is not None:
                        out.append((rel, old, None))
                    copy.unlink(missing_ok=True)
                    st.pop(rel, None)
                    put = True
                    continue
                new = (root / rel).read_bytes()
                if not first and mine is not None and old != new:
                    if mine(rel, sig[0]):
                        out.append((rel, old, new))
                    elif time.time() - sig[0] / 1e9 < OTHERS_SEC:
                        continue
                copy.parent.mkdir(parents=True, exist_ok=True)
                copy.write_bytes(new)
            except OSError:
                continue
            st[rel] = sig
            put = True
        if put:
            _save(d / "state.json", st)
    return out


def register(root, pats, paths) -> None:
    """py_fix が自分で書いた分を覚え直す（次に手で直したとき、その分まで手直しに数えない）。"""
    root = Path(root).resolve()
    rels = {Path(p).resolve().relative_to(root).as_posix() for p in paths if root in Path(p).resolve().parents}
    with contextlib.suppress(OSError):
        changed(root, pats, only=rels)


def backup(root, items) -> None:
    """py_fix と同じ形の控え（py_fix(undo=True) で、手で直す前に戻る）。"""
    root = Path(root).resolve()
    base = Path(tempfile.gettempdir()) / "py_fix_backup" / re.sub(r"[^\w.-]", "_", root.name)
    d, rec = base / (time.strftime("%Y%m%d_%H%M%S") + "_hand"), []
    d.mkdir(parents=True, exist_ok=True)
    for k, (rel, old, _new) in enumerate(items):
        if old is None:
            rec.append({"path": str(root / rel), "created": True})
        else:
            b = d / f"{k}_{Path(rel).name}"
            b.write_bytes(old)
            rec.append({"path": str(root / rel), "backup": str(b)})
    _save(base / "last.json", {"files": rec})


# ---- 手で書き換えた後 ----
def _text(raw: bytes) -> str:
    return raw.decode("utf-8-sig").replace("\r\n", "\n")


def _put(p: Path, text: str, like: bytes) -> bytes:
    """text を、like と同じ改行・BOM で書く。"""
    raw = text.replace("\n", "\r\n").encode("utf-8") if b"\r\n" in like else text.encode("utf-8")
    raw = (b"\xef\xbb\xbf" if like.startswith(b"\xef\xbb\xbf") else b"") + raw
    p.write_bytes(raw)
    return raw


def _where(rel: str, old: str, new: str) -> str:
    """py_fix の返事と同じ「- a.py: 3-5, 12 行目（+4 −2）」の行。"""
    import py_fails
    hs, at, shift = py_fails._hunks(old, new), [], 0
    for line, a, b in hs:
        s = line + shift
        at.append(f"{s}(−{len(a)})" if not b else str(s) if len(b) == 1 else f"{s}-{s + len(b) - 1}")
        shift += len(b) - len(a)
    more = f" ほか {len(at) - 10} か所" if len(at) > 10 else ""
    return (f"- {rel}: {', '.join(at[:10]) or '-'} 行目{more}（+{sum(len(b) for _, _, b in hs)} −{sum(len(a) for _, a, _ in hs)}）")


def check(root, items, kit) -> tuple:
    """手で変わった分に、py_fix の後半（構文・import・呼び元・当たる試験）を当てる → (通ったか, 文, 直した関数)。"""
    import py_fails
    import py_symbols
    root = Path(root)
    rows, bad, notes, changes, wrote = [], [], [], [], []
    for rel, old, new in items:
        p = root / rel
        if new is None:
            rows.append(f"- {rel}（消した）")
            if rel.endswith(".py"):
                changes.append((rel, _text(old), ""))
            continue
        if old and b"\r\n" not in old and new.count(b"\r\n") > max(2, new.count(b"\n") // 2):
            new = new.replace(b"\r\n", b"\n")                 # Windows の Python で書き直すと、全部の行の改行が変わる
            p.write_bytes(new)
            wrote.append(rel)
            notes.append(f"{rel} の改行が全部 CRLF に変わっていたので、元の LF に戻した")
        try:
            org, cur = _text(old or b""), _text(new)
        except UnicodeDecodeError:
            bad.append(f"{rel} が UTF-8 で読めない（文字コードを変えて書いた）")
            continue
        if not rel.endswith(".py"):
            rows.append(_where(rel, org, cur))
            changes.append((rel, org, cur))                   # 当たる試験は kit.pick が選ぶ
            continue
        try:
            compile(cur, rel, "exec")
        except (SyntaxError, ValueError) as e:
            line = getattr(e, "lineno", None) or 1
            rows.append(_where(rel, org, cur))
            bad.append(f"{rel}:L{line} で構文が壊れている: {getattr(e, 'msg', e)}\n{py_fails._numbered(cur, line - 3, line + 3, line)}")
            continue
        if old is not None:
            fixed, added = py_symbols.add_missing_imports(org, cur, p.parent)
            if added:
                new, cur = _put(p, fixed, new), fixed
                wrote.append(rel)
                notes.append(f"{rel} に足りない {'・'.join(added)} を足した")
            bad += [f"{rel}: {u}" for u in py_symbols.undefined_names(org, cur)[:6]]
        rows.append(_where(rel, org, cur) + ("（新しく作った）" if old is None else ""))
        changes.append((rel, org, cur))
    broken = any("構文が壊れて" in b or "読めない" in b for b in bad)
    if changes and not broken:
        with contextlib.suppress(Exception):
            hard, _soft = py_symbols.check_callers(root, [c for c in changes if c[1] and c[0].endswith(".py")])
            bad += [f"呼び元と合わない: {h}" for h in hard[:6]]
    ng, more = kit.extra(items)
    bad += ng
    notes += more
    if wrote:
        register(root, kit.PATS, [root / r for r in wrote])
    out, fns, both = [], [], []
    if changes and not broken:
        try:
            pick = kit.pick(changes)
        except Exception as e:
            pick = {"ids": [], "why": f"{type(e).__name__}: {e}"}
        ids, fns = pick.get("ids") or [], pick.get("funcs") or []
        if ids:
            t0 = time.time()
            rc, text = py_fails.run_tests(ids, root, TEST_LIMIT)
            last = next((ln.strip("= ") for ln in reversed(text.splitlines()) if re.search(r"\d+ (?:passed|failed|error)", ln)), "")
            some = f"（当たる {pick['total']} 本のうち近い物）" if (pick.get("total") or 0) > len(ids) else ""
            if rc == 0:
                out.append(f"[OK] 当たる試験: {last or '通った'}{some}")
            elif rc is None:
                out.append(f"[注] 当たる試験が {TEST_LIMIT:.0f} 秒で終わらないので止めた: {' '.join(ids[:3])}")
            else:
                more = py_fails.explain(text, root)
                bad.append(f"当たる試験が落ちた: {last}（{time.time() - t0:.1f} 秒）\n" + (more or text.strip()[-2500:]))
        else:
            out.append("当たる試験はありません" + (f"（選べなかった: {pick['why']}）" if pick.get("why") else ""))
        if not bad and kit.bg():
            out.append("全部の試験は裏で回しています（待たなくてよい。落ちたら知らせる）")
    if changes and not broken:
        with contextlib.suppress(Exception):
            both = share(root, changes, not bad)
    review = ""
    if not bad:
        with contextlib.suppress(Exception):
            review = py_symbols.review_note("\n".join(rows), root, 6).strip()
    head = ("手で直した分を、py_fix の後半と同じように確かめました（試験を撃ち足さなくてよい）。" if not bad else
            "手で直した分に、直す所があります。")
    parts = [f"[手直しの後] {head}", *rows, *notes]
    parts += [f"[NG] {b}" for b in bad] + out + both + ([review] if review else [])
    parts.append("戻すなら py_fix(undo=True)。次の直しは直し・確かめ・試し撃ちまで 1 手の py_fix で"
                 '（{"file","start":先頭行の書き出し,"end":末尾行の書き出し,"new"} なら元の文を写さない）。')
    return not bad, "\n".join(parts), fns


# ---- 同じ部品を持つ、もう一方のマネージャー ----
def _roots_file() -> Path:
    return Path(tempfile.gettempdir()) / "py_fix_mirror" / "roots.json"


def note_root(root, pats) -> None:
    """自分の場所を控える（もう一方のマネージャーが、同じ中身の部品を直したときに写せるように）。試験の中では控えない。"""
    if "PYTEST_CURRENT_TEST" in os.environ:
        return
    key, d = str(Path(root).resolve()), _load(_roots_file()) or {}
    if d.get(key) != list(pats):
        d[key] = list(pats)
        _save(_roots_file(), d)


def _same_file() -> Path:
    return _roots_file().with_name("same.json")      # {"場所|場所": {相対パス: 2 つが同じだった最後の中身の印}}


def _sig(text: str) -> str:
    return hashlib.sha1(text.encode("utf-8")).hexdigest()[:16]


def _body(p: Path) -> str:
    try:
        return _text(p.read_bytes())
    except (OSError, UnicodeDecodeError):
        return ""


def share(root, changes, ok: bool = True) -> list:
    """もう一方の道具と同じ中身だった .py を、そちらも同じように直す → 知らせの行（別々に育った物は触らない）。

    changes: [(相対パス, 前の本文, 後の本文)]。同じ直しをもう 1 度送り直す手を無くす。
    ok=False（試験が落ちた直し）ではまだ写さない。次に通った直しで、溜まった分・手で直した分もまとめて写す
    （2 つが同じだった最後の中身の印を残し、今の中身と比べて見分ける。落ちた回の分だけ食い違いが残っていた・2026-12-25）。
    """
    import py_fails
    root, out, known = Path(root).resolve(), [], _load(_roots_file()) or {}
    if str(root) not in known:                                # 控えに無い場所（試験で使う写しなど）の直しは、本物へ写さない
        return out
    marks, was = _load(_same_file()) or {}, {rel: old.replace("\r\n", "\n") for rel, old, _ in changes if rel.endswith(".py")}
    before = json.dumps(marks)
    for other, pats in known.items():
        o, put, put_changes = Path(other), [], []
        if o == root or not o.is_dir():
            continue
        key = "|".join(sorted((str(root), str(o))))
        look = {**({p.name: _body(p) for p in root.glob("*.py")} if key not in marks else {}), **was}
        same = marks.setdefault(key, {})
        same.update({rel: _sig(t) for rel, t in look.items() if rel not in same and len(t) > 400 and _body(o / rel) == t})
        for rel, sig in list(same.items()):
            new, now = _body(root / rel), _body(o / rel)
            if not new or not now or _sig(new) == sig:
                continue
            if now == new:
                same[rel] = _sig(new)
            elif _sig(now) != sig:
                if rel in was:
                    out.append(f"[注] もう一方の道具（{o.name}）の {rel} は別に直されていて、中身が食い違っている（写していない）")
            elif ok:
                with contextlib.suppress(OSError):
                    _put(o / rel, new, (o / rel).read_bytes())
                    same[rel] = _sig(new)
                    put.append(rel)
                    put_changes.append((rel, now, new))
        if not put:
            continue
        register(o, pats, [o / r for r in put])
        # ファイル丸ごとではなく、直した関数を通る試験だけを回す（70 本全部を直列で待っていた数秒を削る）
        near = near_tests(o, put_changes, limit=16)["ids"]
        ids = near or sorted({t for r in put for t in (r if r.startswith("test_") else f"test_{r}",) if (o / t).is_file()})
        said = "当たる試験は無い"
        if ids:
            rc, text = py_fails.run_tests(ids, o, 40)
            last = next((ln.strip("= ") for ln in reversed(text.splitlines()) if re.search(r"\d+ (?:passed|failed|error)", ln)), "")
            said = f"試験 {last}" if rc == 0 else f"[NG] 試験が通らない: {last or '時間切れ'}\n{text.strip()[-1200:]}"
        out.append(f"もう一方の道具（{o.name}）の {'・'.join(put)} も同じ中身にした（{said}）。送り直さなくてよい")
    if json.dumps(marks) != before:
        _save(_same_file(), marks)
    return out


def _broken_file(root, sid: str) -> Path:
    return home(root) / f"broken_{sid or 'x'}.json"


def stop_reason(data: dict, root, sid: str) -> str:
    """会話の終わり: 手で直した道具が壊れたままなら、終わる前に直すよう 1 度だけ返す。"""
    p = _broken_file(root, sid)
    d = _load(p)
    if not d or data.get("stop_hook_active"):
        return ""
    with contextlib.suppress(OSError):
        p.unlink()
    still = []
    for rel, sig in d.get("files", {}).items():
        try:
            st = (Path(root) / rel).stat()
        except OSError:
            continue
        if [st.st_mtime_ns, st.st_size] == sig:              # その後に直していれば、そちらの確かめに任せる
            still.append(rel)
    if not still:
        return ""
    return (f"手で直した道具（{'・'.join(still)}）が、まだ直しきれていません: {d.get('why', '')[:600]}\n"
            "直してから終える。戻すなら py_fix(undo=True)。関わりの無い落ち方なら、そのことを報告に 1 行添えて終える。")


# ---- 番地の索引 ----
_PLAIN = frozenset(x for t in (str, bytes, list, dict, set, tuple, int, float, Path, type(re.match("", "")), type(re.compile(""))) for x in dir(t))


def _uses(tree, stem: str, quals: set, names: set) -> dict:
    """{一番外の関数の呼び名: ["モジュール:名前", …]}（出てくる順）。取り込みの別名と self をたどるので、名前が同じだけの物は入らない。

    持ち主の分からない「何か.名前」は "?:名前"（どのクラスの手かは決められない）。
    """
    import ast
    mods, frm = {}, {}
    for n in ast.walk(tree):
        if isinstance(n, ast.Import):
            mods.update({(a.asname or a.name.split(".")[0]): (a.name if a.asname else a.name.split(".")[0]) for a in n.names})
        elif isinstance(n, ast.ImportFrom) and n.module and not n.level:
            frm.update({a.asname or a.name: f"{n.module}:{a.name}" for a in n.names})
    out: dict = {}
    stack = [(c, "", "") for c in reversed(tree.body)]
    while stack:
        n, cls, own = stack.pop()
        if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef)):
            own = own or (f"{cls}.{n.name}" if cls else n.name)
        elif isinstance(n, ast.ClassDef) and not own:
            cls = n.name
        ref = ""
        if isinstance(n, ast.Name) and isinstance(n.ctx, ast.Load):
            ref = f"{stem}:{n.id}" if n.id in quals or n.id in names else frm.get(n.id, "")
        elif isinstance(n, ast.Attribute) and isinstance(n.value, ast.Name):
            b = n.value.id
            ref = (f"{stem}:{cls}.{n.attr}" if b in ("self", "cls") and f"{cls}.{n.attr}" in quals else f"{mods[b]}:{n.attr}" if b in mods
                   else f"{stem}:{b}.{n.attr}" if f"{b}.{n.attr}" in quals else "")
        if not ref and isinstance(n, ast.Attribute) and n.attr not in _PLAIN:
            ref = f"?:{n.attr}"
        if isinstance(n, ast.Call) and getattr(n.func, "attr", "") == "setattr" and len(n.args) > 1 and isinstance(n.args[1], ast.Constant):
            b = getattr(n.args[0], "id", "")                 # monkeypatch.setattr(道具, "名前", …) も使っている所
            ref = f"{mods[b]}:{n.args[1].value}" if b in mods else ref
        if ref and own:
            out.setdefault(own, {})[ref] = 1
        stack += [(c, cls, own) for c in reversed(list(ast.iter_child_nodes(n)))]
    return {k: list(v) for k, v in out.items()}


_INDEX_MEM: dict = {}


def index(root, rels, budget: float = 9e9) -> dict:
    """{ファイル: {"defs": [[始まり, 終わり, 名前, 種類]], "names": {関数の外の名前: [始まり, 終わり]}, "uses": {関数: [使っている物]}}}。
    変わったファイルだけ作り直して覚える。"""
    import ast

    import py_symbols
    root, f, t0 = Path(root), home(root) / "index.json", time.time()
    try:
        fst = f.stat()
        fsig = (fst.st_mtime_ns, fst.st_size)
    except OSError:
        fsig = None
    mem = _INDEX_MEM.get(f)
    if fsig is not None and mem and mem[0] == fsig:
        d, put = dict(mem[1]), False
    else:
        was = _load(f) or {} if fsig is not None else {}
        d, put = dict((was.get("d") or {}) if was.get("v") == 2 else {}), False
        if fsig is not None:
            _INDEX_MEM[f] = (fsig, dict(d))
    for rel in rels:
        try:
            st = (root / rel).stat()
        except OSError:
            put = d.pop(rel, None) is not None or put
            continue
        sig = [st.st_mtime_ns, st.st_size]
        if d.get(rel, {}).get("sig") == sig or time.time() - t0 > budget:
            continue
        try:
            text = _text((root / rel).read_bytes())
        except (OSError, UnicodeDecodeError):
            continue
        tree = py_symbols.tree_of(text)
        if tree is None:
            continue
        defs = [[x.start, x.end, x.qual, "class" if x.is_class else "in" if x.in_func else "def"] for x in py_symbols.all_defs(tree)]
        names = {t.id: [n.lineno, n.end_lineno or n.lineno] for n in tree.body if isinstance(n, (ast.Assign, ast.AnnAssign))
                 for t in (n.targets if isinstance(n, ast.Assign) else [n.target]) if isinstance(t, ast.Name)}
        uses = _uses(tree, Path(rel).stem, {x[2] for x in defs if x[3] != "in"}, set(names))
        inner = py_symbols.inner_defs(text)
        if inner:                                             # 文字列の中の JS・VBA の関数どうし
            quals, ls = {x.qual for x in inner}, text.split("\n")
            for x in inner:
                called = dict.fromkeys(re.findall(r"([\w$]{3,})\s*\(", "\n".join(ls[x.start:x.end])))
                uses[x.qual] = [f"{Path(rel).stem}:{c}" for c in called if c in quals and c != x.qual]
            defs += [[x.start, x.end, x.qual, "js"] for x in inner]
        d[rel] = {"sig": sig, "defs": sorted(defs, key=lambda x: (x[0], -x[1])), "names": names, "uses": uses}
        put = True
    if put:
        _save(f, {"v": 2, "d": d})
        with contextlib.suppress(OSError):
            fst = f.stat()
            _INDEX_MEM[f] = ((fst.st_mtime_ns, fst.st_size), dict(d))
    return d


def _owner(ent: dict, i: int):
    """i 行目を含む一番外の関数（クラスの中なら、その手）。"""
    return next((x for x in ent["defs"] if x[3] != "class" and x[0] <= i <= x[1]), None)


def calls(root, rel: str, qual: str, limit: int = 14) -> list:
    """この関数が中で使う、この道具の関数（番地・引数・説明の 1 行目）と定数（番地と値）。続けて読みに行く往復を減らす。

    取り込みの別名と self をたどって引くので、名前が同じだけの別物は並ばない（2026-12-25）。
    """
    root = Path(root)
    refs = ((index(root, [rel]).get(rel) or {}).get("uses") or {}).get(qual, [])
    refs = [r.partition(":")[::2] for r in refs if not r.startswith("?:") and r != f"{Path(rel).stem}:{qual}"]
    idx, src, fns, consts = index(root, list(dict.fromkeys(m + ".py" for m, _ in refs))), {}, [], []
    for m, q in refs:
        f, ent = m + ".py", idx.get(m + ".py")
        if not ent:
            continue
        if f not in src:
            try:
                src[f] = _text((root / f).read_bytes()).split("\n")
            except (OSError, UnicodeDecodeError):
                continue
        d = next((x for x in ent["defs"] if x[2] == q and x[3] != "in"), None)
        if d:
            head = re.search(r"^\s*(?:async )?def \w+\((.*?)\)\s*(?:->[^:\n]+)?:\s*(?:[rbf]?(?:\"\"\"|\'\'\')\s*([^\n]*))?", "\n".join(src[f][d[0] - 1:d[0] + 12]), re.S | re.M)
            args = re.sub(r"\s+", " ", head.group(1)) if head else ""
            doc = (head.group(2) or "").split('"""')[0].strip() if head else ""
            fns.append(f"{f}:L{d[0]} {q}({args[:70]}{'…' if len(args) > 70 else ''})" + (f" — {doc[:80]}" if doc else "") if head
                       else f"{f}:L{d[0]} {src[f][d[0] - 1].strip()[:120]}")
        elif q in ent["names"]:
            a, b = ent["names"][q]
            consts.append(f"{f}:L{a} {src[f][a - 1].strip()[:150]}" + (f" …（L{b} まで）" if b > a else ""))
    rows = fns + consts
    return rows[:limit] + ([f"…ほか {len(rows) - limit} 件"] if len(rows) > limit else [])


def reach(idx: dict, refs: list) -> dict:
    """refs（"モジュール:関数" の並び）を使っている試験 → {"test_x.py::test_y": (何段たどったか, 持ち主の不確かさ, その試験が使う物の数, 通った関数)}。

    直に使う試験が無い・少なければ、使っている側の関数へたどる（5 段まで）。
    """
    users: dict = {}
    for rel, ent in idx.items():
        for q, got in ent["uses"].items():
            for r in got:
                users.setdefault(r, []).append((rel, q, len(got)))

    def of(ref):
        weak = f"?:{ref.split('.')[-1]}" if "." in ref else ""      # クラスの手は、持ち主の分からない呼び方でも使われる
        return [(0, *u) for u in users.get(ref, [])] + [(1, *u) for u in users.get(weak, [])]
    want, step, seen = {}, list(refs), set(refs)
    for depth in range(5):
        nxt = []
        for ref in step:
            us = of(ref)
            direct = [u for u in us if u[1].startswith("test_") and u[2].startswith("test_")]
            for w, rel, q, size in direct:
                want.setdefault(f"{rel}::{q}", (depth, w, size, ref.partition(":")[2]))
            if not direct or depth == 0 and len(direct) < 3:
                nxt += [f"{Path(rel).stem}:{q}" for _w, rel, q, _n in us if not rel.startswith("test_")]
        step = [r for r in dict.fromkeys(nxt) if r not in seen][:40]
        seen |= set(step)
    return want


def tests_of(root, rel: str, qual: str) -> dict:
    """この関数を（直に、または使っている側の関数を通して）使う試験。返す形は reach と同じ。"""
    root = Path(root)
    return reach(index(root, [p.name for p in root.glob("*.py")]), [f"{Path(rel).stem}:{qual}"])


def near_tests(root, changes, limit: int = 40) -> dict:
    """直した所を本当に使っている試験 → {"ids", "total", "funcs"}（1 本も無ければ ids は空）。

    直した試験 → 直した関数を直に使う試験 → 使う側へたどった試験、の順。changes: [(相対パス, 前の本文, 後の本文)]（書いた後に呼ぶ）。
    """
    import difflib
    root = Path(root)
    idx = index(root, [p.name for p in root.glob("*.py")])
    hit, must = {}, {}
    for rel, old, new in changes:
        ent = idx.get(rel)
        if not ent:
            continue
        a, b = old.replace("\r\n", "\n").split("\n"), new.replace("\r\n", "\n").split("\n")
        for tag, _i1, _i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
            for i in range(j1 + 1, max(j2, j1 + 1) + 1) if tag != "equal" else ():
                own = _owner(ent, i)
                q = own[2] if own else next((n for n, (s, e) in ent["names"].items() if s <= i <= e), "")
                if rel.startswith("test_"):
                    if q.startswith("test_"):
                        must[f"{rel}::{q}"] = 1
                    elif q:                                   # 試験の部品（台・道具立て）が変わったら、そのファイルを全部
                        must[rel] = 1
                elif q:
                    hit[f"{Path(rel).stem}:{q}"] = 1
    want = reach(idx, list(hit))
    order = list(must) + sorted((t for t in want if t not in must and t.split("::")[0] not in must), key=lambda t: want[t][:3])
    return {"ids": order[:max(limit, len(must))], "total": len(order), "funcs": [h.replace(":", ".py:", 1) for h in hit][:20]}


def _index_later(root, pats, have: int) -> None:
    """ほかのファイルの番地は裏で作る（読んだ手を待たせない）。"""
    want = [r for r in scan(root, pats) if r.endswith(".py")]
    flag = home(root) / "index_started"
    try:
        if have >= len(want) * 0.9 or (flag.exists() and time.time() - flag.stat().st_mtime < 600):
            return
        flag.write_text("1", encoding="utf-8")
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "BELOW_NORMAL_PRIORITY_CLASS", 0)
        tmp = tempfile.gettempdir()                           # 裏の子も同じ置き場に書く
        subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--index", str(root), *want], cwd=str(root), env=dict(os.environ, TEMP=tmp, TMP=tmp),
                         stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=flags)
    except OSError:
        pass


# ---- 手で読んだ後 ----
def _strings(x) -> str:
    if isinstance(x, str):
        return x
    if isinstance(x, dict):
        return "\n".join(_strings(v) for v in x.values())
    if isinstance(x, list):
        return "\n".join(_strings(v) for v in x)
    return ""


_NUMBERED = re.compile(r"^(?:(?P<f>[^\s:]+\.py)[:-])?\s*L?(?P<n>\d+)(?:[:>-]|\t|→)\s?(?P<t>.*)$")


_PYTEST = re.compile(r"(?:^|-m\s+|[;&|]\s*)(?:py\.test|pytest)\b", re.M)


def _about(tool: str, inp: dict, root: Path, cwd: str) -> bool:
    """この手が、この道具のフォルダの話か（同じ名前のファイルを持つよそのフォルダの話を拾わない）。"""
    here = Path(cwd or ".").resolve()
    if tool == "Grep":
        p = Path(str(inp.get("path") or here)).resolve()
        return p == root or root in p.parents or p in root.parents
    cmd = str(inp.get("command") or "")
    return ".py" in cmd and not _PYTEST.search(cmd) and (root.name.lower() in cmd.lower() or here == root or root in here.parents)


def shown(tool: str, inp: dict, resp, root, cwd: str = "") -> dict:
    """その手の返事に見えた、道具の .py の行 → {相対パス: {行番号}}。"""
    root = Path(root).resolve()
    if tool == "Read":
        p = Path(str(inp.get("file_path") or ""))
        f = resp.get("file") if isinstance(resp, dict) else None
        if p.suffix != ".py" or not f or not p.is_file() or p.resolve().parent != root:
            return {}
        a, n = int(f.get("startLine") or 1), int(f.get("numLines") or 0)
        return {p.name: set(range(a, a + n))} if n else {}
    if not _about(tool, inp, root, cwd):
        return {}
    text = _strings(resp)[:400_000]
    asked = " ".join(str(v) for v in inp.values() if isinstance(v, str))
    names = []
    for w in re.findall(r"[\w*?.-]+\.py\b", asked) + [m.group(1) for m in re.finditer(r"^(?:.*[\\/])?([\w-]+\.py)[:-]\d", text, re.M)]:
        got = [p.name for p in root.glob(w)][:4] if re.search(r"[*?]", w) else [w] if (root / w).is_file() else []
        names += [g for g in got if g not in names]
    if tool == "Grep" and not names and str(inp.get("path") or "").endswith(".py"):
        names = [n for n in [Path(str(inp["path"])).name] if (root / n).is_file()]
    out: dict = {}
    src, where = {}, {}
    for n in names[:6]:
        try:
            src[n] = _text((root / n).read_bytes()).split("\n")
        except (OSError, UnicodeDecodeError):
            continue
        for i, ln in enumerate(src[n], 1):
            s = ln.strip()
            if len(s) >= 12:
                where.setdefault(s, []).append((n, i))
    near, rows, i = None, text.split("\n"), 0
    while i < len(rows):
        ln, i = rows[i], i + 1
        m = _NUMBERED.match(ln)
        if m:
            body, k = m.group("t").strip(), int(m.group("n"))
            pool = [Path(m.group("f")).name] if m.group("f") else ([near[0]] if near else []) + list(src)
            hit = next((n for n in pool if n in src and 0 < k <= len(src[n]) and (
                src[n][k - 1].strip().startswith(body[:80]) if body else near and near[1] == k - 1 and not src[n][k - 1].strip())), None)
            if hit:
                out.setdefault(hit, set()).add(k)
                near = (hit, k)
                continue
            ln = m.group("t")
        spots = where.get(ln.strip())
        if spots and (near or len(spots) <= 3):
            n, k = min(spots, key=lambda z: (z[0] != near[0], abs(z[1] - near[1]))) if near else spots[0]
            a, b = 0, 0
            while i - a >= 2 and k - a >= 2 and rows[i - a - 2].strip() == src[n][k - a - 2].strip():
                a += 1
            while i + b < len(rows) and k + b < len(src[n]) and rows[i + b].strip() == src[n][k + b].strip():
                b += 1
            out.setdefault(n, set()).update(range(k - a, k + b + 1))
            near, i = (n, k + b), i + b
    return out


def _spans(lines: set, a: int, b: int) -> str:
    out, s = [], None
    for i in sorted(x for x in lines if a <= x <= b):
        if s and i <= s[1] + 4:
            s[1] = i
        else:
            s = [i, i]
            out.append(s)
    return "・".join(f"L{x}" if x == y else f"L{x}-{y}" for x, y in out[:3]) + ("…" if len(out) > 3 else "")


def places(seen: dict, root, told: set) -> dict:
    """見えた行 → まだ見ていない残り・中で使う物・試験の番地。told（もう知らせた名前）は除く。

    → {"part": 途中まで見えた [(ファイル, 名前, 見えた行, 始まり, 終わり)], "spot": 探した行が当たっただけ, "whole": 全部見えた, "own": 見えた関数の名前,
       "use": 中で使う物 [(ファイル, 名前, 始まり, 終わり)], "tests": [(ファイル, 名前)], "all": 番地のあるファイルの数}
    """
    root = Path(root)
    idx = index(root, [*seen, *sorted(p.name for p in root.glob("test_*.py"))], 0.4)      # 索引が古い分は、間に合うだけその場で作り直す
    part, spot, whole = [], [], []
    for rel, lines in seen.items():
        ent = idx.get(rel)
        if not ent:
            continue
        hit: dict = {}
        for i in sorted(lines):
            own = _owner(ent, i)
            if own:
                hit.setdefault((own[0], own[1], own[2]), set()).add(i)
        for (a, b, q), got in hit.items():
            n = b - a + 1
            to = spot if len(got) <= 2 and n > 12 else part if n - len(got) > 3 and len(got) < 0.9 * n else whole
            to.append((rel, q, _spans(got, a, b), a, b))
    use, refs = [], {}
    for rel, q, *_ in part + whole:
        if not rel.startswith("test_"):
            refs.update(dict.fromkeys(idx[rel]["uses"].get(q, [])))
    have = {f"{Path(rel).stem}:{q}" for rel, q, *_ in part + spot + whole}
    for ref in refs:
        stem, _, q = ref.partition(":")
        ent = idx.get(stem + ".py")
        if ref in have or not ent or len(use) >= 7:
            continue
        a, b = next(((x[0], x[1]) for x in ent["defs"] if x[2] == q), None) or ent["names"].get(q) or (0, 0)
        if a and len(seen.get(stem + ".py", set()) & set(range(a, b + 1))) < 0.7 * (b - a + 1):      # もう見えている物は除く
            use.append((stem + ".py", q, a, b))
    mine = {f"{Path(rel).stem}:{q}" for rel, q, *_ in part + whole + spot[:1] if not rel.startswith("test_")}
    tests = sorted(((len(us), rel, q) for rel, ent in idx.items() if rel.startswith("test_") and mine
                    for q, us in ent["uses"].items() if q.startswith("test_") and mine & set(us)))[:3]
    tests = [(rel, q) for _, rel, q in tests]
    new = {k: [x for x in v if f"{x[0]}:{x[1]}" not in told] for k, v in (("part", part), ("spot", spot), ("use", use), ("tests", tests))}
    return {**new, "whole": whole, "own": {f"{x[0]}:{x[1]}" for x in part + spot + whole}, "all": len(idx)}


def _told_file(root, sid: str) -> Path:
    return home(root) / f"told_{sid or 'x'}.json"


def looked(tool: str, inp: dict, resp, root, kit, sid: str, cwd: str = "") -> str:
    """手で読んだ後に添える文（道具の .py が見えていなければ ""）。"""
    seen = shown(tool, inp, resp, root, cwd)
    if not seen:
        return ""
    f = _told_file(root, sid)
    memo = _load(f) or {}
    told, files, why = set(memo.get("told", [])), set(memo.get("files", [])), memo.get("why", {})
    got = places(seen, root, told)
    _index_later(root, kit.PATS, got["all"])
    part, spot, use, tests = got["part"], got["spot"], got["use"], got["tests"]
    rel = next((why[n] for n in sorted(got["own"]) if n in why), "") or ("同じファイルの別の所" if files & set(seen) else "別のファイル")
    kit.mark("read", rel=rel if files else "", tool=tool)
    t = tally(kit.marks(), sid) or {"reads": 1, "fixes": 0}
    for label, xs in (("見た関数の残り", part), ("探して当たった関数", spot), ("見た関数が使う物", use), ("試験", tests)):
        why.update({f"{x[0]}:{x[1]}": label for x in xs})
    told |= got["own"] | {f"{x[0]}:{x[1]}" for x in use + tests}
    _save(f, {"told": sorted(told)[-600:], "files": sorted(files | set(seen))[-60:], "why": dict(list(why.items())[-400:])})
    out = []
    if part:
        out.append("途中まで見えた関数: " + "・".join(f"{r}:{q} は L{a}-{b}（見えたのは {s}）" for r, q, s, a, b in part[:4]))
    if spot:
        more = f"・ほか {len(spot) - 6}" if len(spot) > 6 else ""
        out.append("当たった行のある関数: " + "・".join(f"{r}:{q} L{a}-{b}" for r, q, _, a, b in spot[:6]) + more)
    if use:
        out.append("中で使う物: " + "・".join(f"{r}:{q} L{a}" + (f"-{b}" if b > a else "") for r, q, a, b in use))
    if tests:
        out.append("試験: " + "・".join(f"{r}:{q}" for r, q in tests))
    if t["fixes"]:
        return "[道具の番地] " + "\n".join(out) if out else ""
    want = ([f"{x[0]}:{x[1]}" for x in part[:4] or spot[:4]] + [f"{r}:{q}" if b > a else f"{r}:L{a}" for r, q, a, b in use[:4]]
            + [f"{r}:{q}" for r, q in tests[:2]])
    end = "その次は py_fix 1 回で終える（直す所と試験を edits に全部並べる・試し撃ちは run=・test は省く＝当たる分だけ先に回り、全部は裏）。"
    if t["reads"] >= 2:
        out.append(f"[2 手で終える] この頼みで道具のコードを読むのは {t['reads']} 回目。小出しに続けず、まだ要る分だけを全部この 1 回に並べる: "
                   + (f"py_inspect({json.dumps(want, ensure_ascii=False)})。" if want else "py_inspect([…])。") + end)
    elif want:
        out.append(f"まだ要る分は 1 回にまとめて: py_inspect({json.dumps(want, ensure_ascii=False)})。{end}")
    return "[道具の番地] " + "\n".join(out) if out else ""


# ---- 試し撃ち ----
_TRIAL = re.compile(r"""(?:^|[;&(]|\n)\s*((?:[A-Za-z_]\w*=[^\s;&|]*\s+)*)(?:timeout\s+\d+\s+)?(?:py|python3?)(?:\.exe)?\s+(?:-u\s+)?"""
                    r"""("[^"\n]+\.py"|'[^'\n]+\.py'|[^\s"';&|]+\.py)((?:(?!\s\d?>)[^|;&\n<>])*)""")
_CD = re.compile(r"""(?:^|[;&\n])\s*(?:cd|Set-Location)\s+("[^"\n]+"|'[^'\n]+'|[^\s;&|]+)""")


def _winpath(s: str) -> str:
    s = s.strip("\"'")
    m = re.match(r"^/([A-Za-z])/(.*)", s)
    return f"{m.group(1).upper()}:/{m.group(2)}" if m and os.name == "nt" else s


def trial_line(cmd: str, cwd: str) -> str:
    """手で撃った試しの台本を、py_fix の run に渡せる 1 行にする（台本のファイルでなければ ""）。"""
    hits = list(_TRIAL.finditer(cmd))
    if not hits or "<<" in cmd or _PYTEST.search(cmd):
        return ""
    lines = []
    for m in hits:
        at = Path(cwd or ".")
        for c in _CD.finditer(cmd[:m.start(2)]):
            at = Path(_winpath(c.group(1))) if Path(_winpath(c.group(1))).is_absolute() else at / _winpath(c.group(1))
        p = Path(_winpath(m.group(2)))
        p = p if p.is_absolute() else at / p
        if not p.is_file() or "$" in m.group(3) or p.name.startswith("test_"):
            return ""
        lines.append(f'{m.group(1)}"{p.resolve()}" {m.group(3).strip()}'.strip())
    return "\n".join(lines)


def _again_file(root, sid: str) -> Path:
    return home(root) / f"again_{sid or 'x'}.json"


def keep_run(root, sid: str, run) -> None:
    _save(_again_file(root, sid), {"ts": time.time(), "run": run})


def last_run(root, sid: str):
    """run="again" で走らせる物（この会話の、いちばん新しい試し撃ち。無ければ None）。"""
    return (_load(_again_file(root, sid)) or {}).get("run")


# ---- 何手かかったか ----
WHY = {"miss": "直す前の文が外れた", "redo": "送り直しの番号違い", "syntax": "構文が壊れた", "undef": "知らない名前", "json": "JSON が壊れた", "words": "公開できない語",
       "caller": "呼び元と合わない", "test": "試験が落ちた", "hand": "手で直して NG", "run": "試し撃ちが落ちた", "crash": "道具の中で止まった",
       "": "通った後に続けて直した"}


def tally(rows: list, sid: str):
    """この会話の今の頼み（終わりの印の後の、初めの頼みから）で、読んだ回数・直した回数と、増えた理由。頼みの印が無ければ None。"""
    mine = [r for r in rows if r.get("sid", "") == sid]
    i = max((k for k, r in enumerate(mine) if r.get("kind") == "done"), default=-1)
    now = mine[i + 1:]
    s = next((k for k, r in enumerate(now) if r.get("kind") == "ask"), None)
    if s is None:
        return None
    reads, fixes, why, last = 0, 0, [], None
    for r in now[s + 1:]:
        k = r.get("kind")
        if k in ("inspect", "read") and not fixes:
            reads += 1
            if reads > 1:
                why.append("読み足し: " + (r.get("rel") or ("py_inspect をもう 1 回" if k == "inspect" else "手で")))
        elif k in ("fixed", "hand") and not r.get("undo"):
            fixes += 1
            if last is not None:
                why.append("直し足し: " + WHY.get(last, last))
            last = r.get("why") or ("" if r.get("ok", True) else "hand" if k == "hand" else "test")
        elif k == "ran" and not r.get("ok", True) and last == "":
            last = "run"
    return {"reads": reads, "fixes": fixes, "why": why}


def moves_note(rows: list, sid: str, kind: str) -> str:
    """py_inspect（kind="read"）・py_fix（kind="fix"）の返事に添える、2 手で終えるための 1 行（初めの 1 手なら ""）。"""
    t = tally(rows, sid)
    if not t:
        return ""
    if kind == "read" and not t["fixes"] and t["reads"] >= 2:
        return (f"\n[2 手で終える] この頼みで道具のコードを読むのは {t['reads']} 回目。まだ要る分は次の 1 回に全部並べ、"
                "その次は py_fix 1 回で終える（直す所と試験を edits に全部・試し撃ちは run=・test は省く）。")
    if kind == "fix" and t["fixes"] >= 2:
        last = next((w for w in reversed(t["why"]) if w.startswith("直し足し")), "")
        return (f"\n[2 手で終える] この頼みで {t['fixes']} 回目の直し（{last}）。残りの直しは、試験も含めて次の 1 回に全部並べる"
                '（試し撃ちも run="again" で一緒に）。')
    return ""


def turns(rows: list) -> list:
    """終わりの印に控えた、頼みごとの手数 → [{"reads", "fixes", "more": [理由]}]（道具を直した頼みだけ）。"""
    return [r for r in rows if r.get("kind") == "done" and r.get("fixes")]


def two_moves(rows: list) -> dict:
    """2 手（読む 1 回・直す 1 回）までで済んだ割合と、済まなかった理由の多い順。"""
    ts = turns(rows)
    why: dict = {}
    for r in ts:
        for w in dict.fromkeys(r.get("more") or []):
            why[w] = why.get(w, 0) + 1
    return {"n": len(ts), "two": sum(1 for r in ts if (r.get("reads") or 0) <= 1 and r["fixes"] <= 1),
            "why": sorted(why.items(), key=lambda x: -x[1])}


def by_day(rows: list) -> str:
    """日ごとの「2 手までで済んだ頼み/道具を直した頼み」の 1 行（道具を鍛えた分が効いているかを、日を追って見る。記録が無ければ ""）。"""
    days: dict = {}
    for r in turns(rows):
        if r.get("ts"):
            d = days.setdefault(time.strftime("%m/%d", time.localtime(float(r["ts"]))), [0, 0])
            d[0] += (r.get("reads") or 0) <= 1 and r["fixes"] <= 1
            d[1] += 1
    return "日ごと（2 手までで済んだ頼み/直した頼み）: " + "・".join(f"{k} {a}/{n}" for k, (a, n) in days.items()) if days else ""


PLAN = ("[道具の直しは 2 手で] 1 手目: 要る所（直す関数・呼び元・試験）を全部並べて py_inspect 1 回（下に中身が出ていれば読まずに 2 手目へ）。"
        "2 手目: 直しも試験も全部並べて py_fix 1 回（test は省く＝当たる分だけ先に回り、全部は裏。出る文や値をわざと変えるなら "
        '{"accept": "all"} も並べる＝古い期待は道具が書き直して見せる。試し撃ちは run="台本.py 引数"）。')


def plan_line(rows: list) -> str:
    """道具を直す頼みの初めに渡す 1 行。最近 2 手で済んでいなければ、その理由も添える（同じ理由で増やさない）。"""
    d = two_moves(turns(rows)[-10:])
    if d["n"] >= 4 and d["two"] < d["n"] * 0.7 and d["why"]:
        return PLAN + (f" 最近の {d['n']} 件で 2 手で済んだのは {d['two']} 件。増えた理由: "
                       + "・".join(f"{w} {n}" for w, n in d["why"][:3]) + "。")
    return PLAN


# ---- フックの入り口 ----
def after(data: dict, root, kit, sid: str) -> str:
    root = Path(root).resolve()
    tool, inp = str(data.get("tool_name") or ""), data.get("tool_input") or {}
    cmd, items = str(inp.get("command") or ""), []
    if tool in ("Edit", "Write"):
        p = Path(str(inp.get("file_path") or "?")).resolve()
        if root not in p.parents:
            return ""
        items = changed(root, kit.PATS, lambda rel, m: (root / rel) == p)
    elif cmd:
        if QUIET.search(cmd):
            changed(root, kit.PATS)
            return ""
        took = data.get("duration_ms")
        start = time.time() - (float(took) / 1000 if took else 120) - 1.5
        moved = MOVES.search(cmd)

        def mine(rel, m):
            if m is None or (moved and m / 1e9 < start):
                return Path(rel).name in cmd
            return m / 1e9 >= start and bool(WRITES.search(cmd))
        items = changed(root, kit.PATS, mine)
    if not items:
        if tool in ("Edit", "Write"):
            return ""
        cwd, resp = str(data.get("cwd") or ""), data.get("tool_response") or data.get("error")
        text = looked(tool, inp, resp, root, kit, sid, cwd)
        line = trial_line(cmd, cwd) if cmd and not text else ""
        if line and (tally(kit.marks(), sid) or {}).get("fixes"):
            new = last_run(root, sid) != line
            keep_run(root, sid, line)
            kit.mark("ran", ok="error" not in data, hand=True)
            if new:
                return '[次の 1 手] この試し撃ちは覚えた。次に直すときは py_fix(edits=[…], run="again") で、直しと一緒に走る。'
        return text
    backup(root, items)
    ok, text, fns = check(root, items, kit)
    broken = _broken_file(root, sid)
    if ok:
        broken.unlink(missing_ok=True)
    else:
        now = scan(root, kit.PATS)
        _save(broken, {"files": {r: now[r] for r, _, _ in items if r in now},
                       "why": next((ln for ln in text.splitlines() if ln.startswith("[NG]")), "")})
    kit.mark("hand", ok=ok, tool=tool, files=[r for r, _, _ in items], fns=fns[:20])
    return text


def hook(raw: bytes, root, kit, sid: str | None = None) -> str:
    """フックの入力（JSON のバイト）→ 返す JSON（添える物が無ければ ""）。"""
    data = json.loads(raw.decode("utf-8-sig", "replace") or "{}")
    sid = (os.environ.get("CLAUDE_CODE_SESSION_ID") or "")[:8] if sid is None else sid
    note_root(root, kit.PATS)
    text = after(data, root, kit, sid)
    if not text:
        return ""
    if len(text) > 9500:
        text = text[:6000] + "\n…（中略）…\n" + text[-3300:]
    return json.dumps({"hookSpecificOutput": {"hookEventName": data.get("hook_event_name") or "PostToolUse",
                                              "additionalContext": text}}, ensure_ascii=False)


if __name__ == "__main__":
    if sys.argv[1:2] == ["--index"]:
        index(sys.argv[2], sys.argv[3:])
