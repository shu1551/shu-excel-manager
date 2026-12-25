# -*- coding: utf-8 -*-
"""試験が落ちたとき、次の 1 手で直せるだけの材料を道具が揃える（2026-12-25・Excel と GAS のマネージャーで同じ物）。

直しの 2 回目で一番多かったのは「道具を変えたので、試験の期待する値も書き直す」だった。そのたびに、落ちた試験を読みに行き、
切られた値を見るためにもう一度走らせ、期待の値を書き写していた。

  pytest の側（-p py_fails）: 落ちた assert の場所と両辺の本物の値を、環境変数 PY_FAILS のファイルへ控える。
  道具の側（explain）: 落ちた試験だけを回し直して、足りない値と前の行を添える。期待の値が古いだけなら書き直しの下書きを作り、
    同じ試験の先の assert まで仮に書き直して通ることを確かめ、番号を付けて返す。
  AI は py_fix の edits に {"accept": "all"} か {"accept": [番号, …]} を入れるだけ（実際の値が正しいかを決めるのは AI）。
  出る文や値をわざと変える直しなら、初めから {"accept": "all"} を並べておける＝古い期待だけが原因なら、その場で書き直して見せる。
"""
import ast
import difflib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ENV = "PY_FAILS"
COPY = "_pyfails_"            # 仮に書き直した試験の写しの名前の頭（回し終えたら消す）
MAX_TESTS = 24
ROUNDS = 10
KEEP_SEC = 3 * 3600
_LAST: list = []              # いちばん新しく外れた比べ (印, 左, 右)
_STASH: list = []             # 直近の試験で同時に控えた落ちた所 [(時刻, 場所, 控え)]


# ---- pytest の側 ----
def pytest_runtest_logstart(nodeid, location):
    _LAST.clear()


def pytest_assertrepr_compare(config, op, left, right):
    if os.environ.get(ENV):
        _LAST[:] = [(op, left, right)]


def pytest_exception_interact(node, call, report):
    path = os.environ.get(ENV)
    if not path:
        return
    try:
        rec = _record(str(node.nodeid), call.excinfo)
    except Exception as e:                       # 控えられなくても、試験の結果は変えない
        rec = {"id": str(getattr(node, "nodeid", "")), "exc": type(e).__name__, "msg": ""}
    with open(path, "a", encoding="utf-8") as f:
        f.write(json.dumps(rec, ensure_ascii=False) + "\n")


def _record(nodeid: str, exc) -> dict:
    frames, tb = [], exc.tb
    here = os.path.normcase(os.getcwd())
    while tb is not None:
        code = tb.tb_frame.f_code
        if os.path.normcase(str(code.co_filename)).startswith(here):
            frames.append([os.path.relpath(code.co_filename).replace("\\", "/"), tb.tb_lineno, code.co_name])
        last, tb = tb, tb.tb_next
    rec = {"id": nodeid, "exc": exc.typename, "msg": str(exc.value)[:600], "frames": frames}
    deepest = os.path.normcase(os.path.abspath(str(last.tb_frame.f_code.co_filename)))
    if exc.type is AssertionError and _LAST and frames and deepest == os.path.normcase(os.path.abspath(frames[-1][0])):
        op, a, b = _LAST[0]
        rec.update(op=op, l=repr(a)[:20000], r=repr(b)[:20000])
        if op == "in" and isinstance(a, str):
            if isinstance(b, str):
                rec["near"] = nearest(a, b)
            elif isinstance(b, (list, tuple, set, frozenset, dict)):
                rec["near"] = next(iter(difflib.get_close_matches(a, [x for x in b if isinstance(x, str)], 1, 0.5)), "")
        elif op == "not in" and isinstance(a, str) and isinstance(b, str):
            i = b.find(a)
            rec["found"] = b[max(0, i - 80):i + len(a) + 80]
    return rec


def nearest(want: str, text: str) -> str:
    """text の中で want に一番近い所（似た所が無ければ ""）。長い 1 行の HTML でも、改行をまたぐ文でも探せる。"""
    if not want.strip() or not text:
        return ""
    at: dict = {}
    for w in sorted({m.group(0) for m in re.finditer(r"\w{3,}", want)}, key=len, reverse=True)[:8]:
        i, k, n = want.find(w), text.find(w), 0
        while k >= 0 and n < 60:                 # 語が出る所ごとに、want が始まるはずの位置
            at[max(0, k - i)] = at.get(max(0, k - i), 0) + len(w)
            k, n = text.find(w, k + 1), n + 1
    if not at:
        return ""
    span, best = len(want) + max(40, len(want) // 2), (0.0, "")
    for s in sorted(at, key=lambda x: -at[x])[:12]:
        s0 = max(0, s - 24)
        win = text[s0:s + span]
        sm = difflib.SequenceMatcher(None, want, win, autojunk=False)
        blocks = [b for b in sm.get_matching_blocks() if b.size]
        if not blocks:
            continue
        a, z = max(0, blocks[0].b - blocks[0].a), blocks[-1].b + blocks[-1].size + len(want) - blocks[-1].a - blocks[-1].size
        got = win[a:z]
        if "\n" not in want:                     # 1 行の期待は 1 行の中で
            left = win.rfind("\n", 0, blocks[0].b) + 1
            got = win[max(a, left):z].split("\n")[0].rstrip("\r")
        if want == want.strip():
            got = got.strip()
        score = difflib.SequenceMatcher(None, want, got, autojunk=False).ratio()
        if score > best[0]:
            best = (score, got)
    return best[1] if best[0] >= 0.6 else ""


# ---- 道具の側 ----
def _python(args: list, root, env: dict, limit: float):
    """別の Python で走らせる → (終わりの番号, 出力)。時間を超えたら子ごと止めて (None, 出力)。"""
    p = subprocess.Popen([sys.executable, *args], cwd=str(root), env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE,
                         stderr=subprocess.STDOUT, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    try:
        raw, rc = p.communicate(timeout=max(1.0, limit))[0], p.returncode
    except subprocess.TimeoutExpired:
        if os.name == "nt":
            subprocess.run(["taskkill", "/F", "/T", "/PID", str(p.pid)], capture_output=True)
        else:
            p.kill()
        raw, rc = p.communicate()[0], None
    return rc, (raw or b"").decode("utf-8", "replace").replace("\r\n", "\n")


def stash_records(root, recs: list) -> None:
    """最初の試験の回で一緒に取れた控えを覚えておく（落ちた後にもう 1 度同じ試験を起こさない）。"""
    if recs:
        _STASH[:] = [(time.time(), os.path.normcase(str(Path(root).resolve())), recs)]


def _take_stashed(root, ids: list):
    if not _STASH:
        return None
    ts, where, recs = _STASH[0]
    _STASH.clear()
    if time.time() - ts > 15.0 or where != os.path.normcase(str(Path(root).resolve())):
        return None
    want = set(ids)
    have = {r.get("id") for r in recs}
    return [r for r in recs if r.get("id") in want] if want and want <= have else None


def run_tests(ids: list, root, limit: float = 40.0, tb: str = "short", env: dict | None = None):
    """名指しの試験を 1 本の手で回す → (終わりの番号・時間切れは None, 出力)。"""
    full = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1", PYTHONDONTWRITEBYTECODE="1", PYTEST_DISABLE_PLUGIN_AUTOLOAD="1", **(env or {}))
    full.pop("PYTEST_CURRENT_TEST", None)
    if not (env and ENV in env):
        full.pop(ENV, None)
    own_path = ""
    if ENV not in full:
        try:
            fd, own_path = tempfile.mkstemp(prefix="py_fails_", suffix=".jsonl")
            os.close(fd)
            here = str(Path(__file__).resolve().parent)
            full[ENV] = own_path
            full["PYTHONPATH"] = os.pathsep.join(x for x in (here, full.get("PYTHONPATH", "")) if x)
        except OSError:
            own_path = ""
    try:
        # addopts は空にする（並べて回す指定が pytest.ini にあると、部品を読み込まないこの回では知らない指定になって止まる）
        rc, out = _python(["-m", "pytest", "-o", "addopts=", "-q", "--no-header", "-p", "no:cacheprovider", f"--tb={tb}", "-W", "ignore",
                           *(["-p", "py_fails"] if ENV in full else []), *ids], root, full, limit)
        if own_path and rc not in (0, None):
            try:
                with open(own_path, encoding="utf-8") as f:
                    stash_records(root, [json.loads(ln) for ln in f if ln.strip()])
            except (OSError, ValueError):
                pass
        return rc, out
    finally:
        if own_path:
            try:
                os.unlink(own_path)
            except OSError:
                pass


def _collect(ids: list, root, limit: float):
    """落ちる試験を回して、落ちた所の控えを取る（時間切れ・起こせないなら None）。"""
    fd, path = tempfile.mkstemp(prefix="py_fails_", suffix=".jsonl")
    os.close(fd)
    here = str(Path(__file__).resolve().parent)
    try:
        rc, _ = run_tests(ids, root, limit, "no", {ENV: path, "PYTHONPATH": os.pathsep.join(
            x for x in (here, os.environ.get("PYTHONPATH", "")) if x)})
        if rc is None:
            return None
        with open(path, encoding="utf-8") as f:
            recs = [json.loads(ln) for ln in f if ln.strip()]
        return recs if recs or rc == 0 else None         # 集めるところで落ちた・その名前の試験が無い
    except (OSError, ValueError):
        return None
    finally:
        try:
            os.unlink(path)
        except OSError:
            pass


def _value(node):
    """書いてあるとおりの値（計算が要る式・名前なら ValueError）。"""
    try:
        return ast.literal_eval(node)
    except (TypeError, SyntaxError, MemoryError, RecursionError) as e:
        raise ValueError(str(e)) from e


def _same(a, b) -> bool:
    if isinstance(a, (list, tuple)) and type(a) is type(b):
        return len(a) == len(b) and all(_same(x, y) for x, y in zip(a, b))
    return type(a) is type(b) and a == b


class _Src:
    """本文と、ast の位置（行・UTF-8 のバイト）から字の位置への直し。"""

    def __init__(self, text: str):
        self.text, self.lines, self.at = text, text.split("\n"), [0]
        for ln in self.lines:
            self.at.append(self.at[-1] + len(ln) + 1)

    def pos(self, line: int, col: int) -> int:
        return self.at[line - 1] + len(self.lines[line - 1].encode("utf-8")[:col].decode("utf-8", "ignore"))

    def span(self, n) -> tuple:
        return self.pos(n.lineno, n.col_offset), self.pos(n.end_lineno, n.end_col_offset)

    def seg(self, n) -> str:
        a, b = self.span(n)
        return self.text[a:b]


def _write_as(val, seg: str) -> str:
    """val を、元の書き方（引用符・三重引用符）に寄せた Python の文にする。長すぎる 1 行になるなら ValueError。"""
    out = repr(val)
    if isinstance(val, str):
        q = seg[:3]
        if q in ("'''", '"""') and q not in val and not val.endswith(q[0]):
            whole = q + val.replace("\\", "\\\\") + q
            if ast.literal_eval(whole) == val:
                return whole
        if seg[:1] == '"' and out[0] == "'" and '"' not in val:
            out = '"' + out[1:-1].replace("\\'", "'") + '"'
    if len(out) > 420:
        raise ValueError("長すぎる")
    return out


def _rewrite(node, val, src: _Src) -> list:
    """node の値を val にするための置き換え [(始まり, 終わり, 文)]。変わらない要素は元の書き方のまま残す。"""
    old = _value(node)
    if _same(old, val):
        return []
    if type(old) is type(val):
        if isinstance(node, (ast.List, ast.Tuple)) and len(old) == len(val):
            return [x for n, v in zip(node.elts, val) for x in _rewrite(n, v, src)]
        if isinstance(node, ast.Dict) and None not in node.keys and list(old) == list(val):
            return [x for n, k in zip(node.values, old) for x in _rewrite(n, val[k], src)]
        if isinstance(node, (ast.List, ast.Tuple, ast.Set)) and node.elts:
            kept = [(_value(n), src.seg(n)) for n in node.elts]
            vals = list(val)
            if isinstance(node, ast.Set):         # 集まりは順が無いので、元の並びを保って新しい物を後ろに
                vals = [v for v, _ in kept if v in val] + sorted((v for v in val if v not in old), key=repr)
            put = [next((s for v, s in kept if _same(v, x)), None) or _write_as(x, kept[0][1]) for x in vals]
            a, b = src.span(node)
            seg = src.text[a:b]
            head, tail = (seg[0], seg[-1]) if seg[:1] in "([{" else ("", "")
            body = ", ".join(put) + ("," if isinstance(node, ast.Tuple) and len(put) == 1 else "")
            if not put or len(body) > 420:
                raise ValueError("長すぎる")
            return [(a, b, head + body + tail)]
    a, b = src.span(node)
    return [(a, b, _write_as(val, src.seg(node)))]


def _enclosing(tree, line: int):
    """(line を含む assert, その assert のある関数)。"""
    found, fn = None, None
    for n in ast.walk(tree):
        if isinstance(n, ast.Assert) and n.lineno <= line <= n.end_lineno and (found is None or n.lineno >= found.lineno):
            found = n
    for n in ast.walk(tree):
        if (isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef)) and (fn is None or n.lineno > fn.lineno)
                and min([n.lineno] + [d.lineno for d in n.decorator_list]) <= line <= n.end_lineno):
            fn = n
    return found, fn


def draft(rec: dict, text: str) -> str:
    """落ちた assert の、書いてある期待の値だけを実際の値に替えた本文（書いてある値が原因でないなら ""）。"""
    if rec.get("op") not in ("==", "in") or not rec.get("frames"):
        return ""
    try:
        left, right = ast.literal_eval(rec["l"]), None
        if rec["op"] == "==":
            right = ast.literal_eval(rec["r"])
        elif not rec.get("near") or rec["near"] == left:
            return ""
        tree = ast.parse(text)
    except (ValueError, SyntaxError, MemoryError, RecursionError):
        return ""
    st, fn = _enclosing(tree, int(rec["frames"][-1][1]))
    if st is None:
        return ""
    src = _Src(text)
    # (書いてあるはずの値, 替える値)。右辺が期待の書き方が多いので右を先に見る
    want = [(right, left, "comparators"), (left, right, "left")] if rec["op"] == "==" else [(left, rec["near"], "left")]
    kind = ast.Eq if rec["op"] == "==" else ast.In
    spots = []
    for n in ast.walk(st.test):
        if isinstance(n, ast.Compare) and len(n.ops) == 1 and isinstance(n.ops[0], kind):
            for have, put, side in want:
                spots.append((n.left if side == "left" else n.comparators[0], have, put))
    for node, have, put in spots:
        got = _try(node, have, put, src)
        if got:
            return got
    if fn is None:
        return ""
    for have, put, _ in want:                    # 期待が変数で来る（表を for で回す・parametrize）: 同じ値の書いてある所が 1 か所なら、そこ
        same = [n for n in ast.walk(fn) if isinstance(n, (ast.Constant, ast.List, ast.Tuple, ast.Set, ast.Dict)) and _is(n, have)]
        if len(same) == 1:
            got = _try(same[0], have, put, src)
            if got:
                return got
    return ""


def _is(node, val) -> bool:
    try:
        return _same(_value(node), val)
    except ValueError:
        return False


def _try(node, have, put, src: _Src) -> str:
    if not _is(node, have):
        return ""
    try:
        edits = sorted(_rewrite(node, put, src), reverse=True)
    except ValueError:
        return ""
    text = src.text
    for a, b, s in edits:
        text = text[:a] + s + text[b:]
    try:
        ast.parse(text)
    except SyntaxError:
        return ""
    return text if text != src.text else ""


def _split(nodeid: str) -> tuple:
    f, _, rest = nodeid.partition("::")
    return f.replace("\\", "/"), rest


def _fresh_lines(old: str, new: str) -> list:
    """new の行ごとに、old に無かった（いま書いたばかりの）行なら True。"""
    b = new.split("\n")
    fresh = [True] * len(b)
    for i in difflib.SequenceMatcher(None, old.replace("\r\n", "\n").split("\n"), b, autojunk=False).get_matching_blocks():
        fresh[i.b:i.b + i.size] = [False] * i.size
    return fresh


def _redraft(rec: dict, cur: str, fresh: list | None) -> str:
    """書き直した本文（書き直せない・いま書いたばかりの期待なら ""。後のほうは rec["fresh"] に印を付ける）。

    この直しと一緒に書いた期待は、古いのではなく狙いそのもの。実際の値に合わせると、道具の間違いを見逃す。
    """
    new = draft(rec, cur)
    if new and fresh is not None:
        spots = _hunks(cur, new)
        if any(any(fresh[line - 1:line - 1 + max(1, len(a))]) for line, a, _ in spots):
            rec["fresh"] = True
            return ""
        for line, a, b in reversed(spots):
            fresh[line - 1:line - 1 + len(a)] = [False] * len(b)
    return new


def settle(ids: list, root, budget: float = 15.0, before: dict | None = None) -> tuple:
    """期待の値を仮に書き直しながら、通るか書き直せなくなるまで回す（本物の試験は触らない）。

    before: {試験ファイル: 今の直しの前の本文}。その後に書いた行の期待は書き直さない。
    → ({試験ファイル: (元の本文, 書き直した本文)}, 書き直しでは済まない控え, 書き直しだけで通った試験の数)
    """
    fresh: dict = {}
    root, t0 = Path(root), time.time()
    recs = _take_stashed(root, ids)
    if recs is None:
        recs = _collect(ids, root, budget)
    texts: dict = {}
    stuck, passed, tried = [], 0, set()
    copies: list = []
    try:
        for _ in range(ROUNDS):
            again, shifted = [], set()
            for rec in recs or []:
                f, rest = _split(rec["id"])
                f = f.replace(COPY, "", 1)
                rec["id"] = f"{f}::{rest}"
                for fr in rec.get("frames") or []:
                    fr[0] = fr[0].replace(COPY, "", 1)
                p = root / f
                if rec.get("frames") and rec["frames"][-1][0] == f and p.is_file():
                    if f in shifted:             # 同じファイルで行数が変わったので、次の回で新しい行番号から直す
                        again.append((f, rest))
                        continue
                    if f not in texts:
                        body = p.read_text(encoding="utf-8-sig").replace("\r\n", "\n")
                        texts[f] = [body, body]
                        fresh[f] = _fresh_lines(before[f], body) if f in (before or {}) else None
                    cur_lines = texts[f][1].split("\n")
                    lineno = int(rec["frames"][-1][1])
                    if not (1 <= lineno <= len(cur_lines)):
                        stuck.append(rec)
                        continue
                    key = (rec["id"], cur_lines[lineno - 1])
                    new = _redraft(rec, texts[f][1], fresh[f]) if key not in tried else ""
                    if new:
                        tried.add(key)
                        if new.count("\n") != texts[f][1].count("\n"):
                            shifted.add(f)
                        texts[f][1] = new
                        again.append((f, rest))
                        continue
                stuck.append(rec)
            if not again or time.time() - t0 > budget:
                stuck += [] if not again else [{"id": f"{f}::{r}", "late": True} for f, r in again]
                break
            for f in {f for f, _ in again}:
                c = (root / f).with_name(COPY + Path(f).name)
                c.write_text(texts[f][1], encoding="utf-8")
                copies.append(c)
            # parametrize の名前は値から付くので、値を替えたら変わる。関数の名前で呼ぶ
            asked = sorted({f"{Path(f).with_name(COPY + Path(f).name).as_posix()}::{r.split('[')[0]}" for f, r in again})
            recs = _collect(asked, root, max(3.0, budget - (time.time() - t0)))
            if recs is None:
                stuck += [{"id": f"{f}::{r}", "late": True} for f, r in again]
                break
            passed += max(0, len(asked) - len({r["id"].split("[")[0] for r in recs}))
            if not recs:
                break
    finally:
        for c in copies:
            try:
                c.unlink(missing_ok=True)
            except OSError:
                pass
    return {f: tuple(v) for f, v in texts.items() if v[0] != v[1]}, stuck, passed


def _keep_file(root) -> Path:
    who = (os.environ.get("CLAUDE_CODE_SESSION_ID") or "")[:8] or "x"
    name = re.sub(r"[^\w.-]", "_", Path(root).resolve().name)
    return Path(tempfile.gettempdir()) / "py_fix_accept" / f"{name}_{who}.json"


def _hunks(old: str, new: str) -> list:
    """[(元の行の始まり, 元の行, 新しい行)]"""
    a, b = old.split("\n"), new.split("\n")
    return [(i1 + 1, a[i1:i2], b[j1:j2]) for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b).get_opcodes()
            if tag != "equal"]


def _changed_part(a: str, b: str, room: int = 150) -> str:
    """2 つの文の違う所だけを「前 → 後」で（前後を少し付ける）。"""
    i = next((k for k, (x, y) in enumerate(zip(a, b)) if x != y), min(len(a), len(b)))
    j = next((k for k, (x, y) in enumerate(zip(a[i:][::-1], b[i:][::-1])) if x != y), min(len(a), len(b)) - i)
    s = max(0, i - 18)

    def cut(t):
        e = len(t) - j
        body = t[s:min(len(t), e + 12)]
        return ("…" if s else "") + (body if len(body) <= room else body[:room - 1] + "…")
    return f"{cut(a)}  →  {cut(b)}"


def _owner(text: str, line: int) -> str:
    try:
        return getattr(_enclosing(ast.parse(text), line)[1], "name", "")
    except SyntaxError:
        return ""


def _numbered(text: str, a: int, b: int, mark: int = 0) -> str:
    ls = text.split("\n")
    return "\n".join(f"    L{i}{'>' if i == mark else ':'} {ls[i - 1][:220]}" for i in range(max(1, a), min(len(ls), b) + 1))


def _clip(s: str, room: int = 700) -> str:
    return s if len(s) <= room else s[:room // 2] + f" …（{len(s) - room} 字略）… " + s[-room // 2:]


def _why(rec: dict, root) -> str:
    """書き直しでは済まない 1 本: 落ちた所の前の行・両辺の値・道具の側で落ちた所の前後。"""
    out, frames = [f"● {rec['id']}"], rec.get("frames") or []
    if rec.get("late"):
        return out[0] + "（時間切れ。まだ先にも外れる所があるかもしれない）"
    tests = [f for f in frames if Path(f[0]).name.startswith("test_")]
    tools = [f for f in frames if f not in tests]
    try:
        if tests:
            f, line, _ = tests[-1]
            text = (Path(root) / f).read_text(encoding="utf-8-sig").replace("\r\n", "\n")
            _st, fn = _enclosing(ast.parse(text), line)
            out[0] += f" — {f}:L{line} で {rec['exc']}"
            out.append(_numbered(text, max(line - 7, fn.lineno if fn else 1), line, line))
        if tools:
            f, line, name = tools[-1]
            text = (Path(root) / f).read_text(encoding="utf-8-sig").replace("\r\n", "\n")
            out.append(f"  落ちた道具の行: {f}:L{line}（{name}）")
            out.append(_numbered(text, line - 5, line + 4, line))
    except (OSError, SyntaxError):
        pass
    if rec.get("fresh"):
        out.append("  （この期待は、今の直しで書いたもの。古い期待ではないので書き直しの下書きは出さない＝道具か期待の、違う方を直す）")
    if rec.get("op"):
        out.append(f"  左: {_clip(rec['l'])}\n  右: {_clip(rec['r'])}（比べ方は {rec['op']}）")
        if rec.get("near"):
            out.append(f"  一番近い所: {_clip(rec['near'], 400)}")
        if rec.get("found"):
            out.append(f"  見つかった所: {_clip(rec['found'], 400)}")
    elif rec.get("msg"):
        out.append(f"  {rec['exc']}: {_clip(rec['msg'], 500)}")
    return "\n".join(out)


def look(out: str, root, budget: float = 15.0, before: dict | None = None) -> dict:
    """落ちた試験の出力 → {"ids", "texts", "drafts", "stuck", "passed"}（落ちた試験の名前が無い・回し直せないなら {}）。before は settle と同じ。"""
    ids = list(dict.fromkeys(m.strip() for m in re.findall(r"^(?:FAILED|ERROR) (.+?)(?: - .*)?$", out, re.M) if "::" in m))
    if not ids:
        return {}
    texts, stuck, passed = settle(ids[:MAX_TESTS], root, budget, before)
    drafts = [{"file": f, "old": "\n".join(a), "new": "\n".join(b), "line": line, "in": _owner(old, line)}
              for f, (old, new) in sorted(texts.items()) for line, a, b in _hunks(old, new)]
    if drafts:
        try:
            keep = _keep_file(root)
            keep.parent.mkdir(parents=True, exist_ok=True)
            keep.write_text(json.dumps({"ts": time.time(), "drafts": drafts}, ensure_ascii=False), encoding="utf-8")
        except OSError:
            drafts = []
    return {"ids": ids, "texts": texts, "drafts": drafts, "stuck": stuck, "passed": passed} if drafts or stuck else {}


def draft_rows(drafts: list, most: int = 20) -> list:
    rows = [f"  {i}. {d['file']}:L{d['line']}（{d['in']}） " + _changed_part(d["old"].strip(), d["new"].strip())
            for i, d in enumerate(drafts[:most], 1)]
    return rows + ([f"  …ほか {len(drafts) - most} か所"] if len(drafts) > most else [])


def describe(got: dict, root) -> str:
    """look の結果 → 次の 1 手で直すための文。"""
    if not got:
        return ""
    drafts, stuck, parts = got["drafts"], got["stuck"], []
    if drafts:
        sure = f"これで {got['passed']} 本が通ることまで確かめた。" if got["passed"] else ""
        parts.append(f"[期待の書き直し {len(drafts)} か所] 直しは狙いどおりで試験の期待が古いだけなら、読みに行かず次の 1 手で: "
                     f'py_fix(edits=[{{"accept": "all"}}])（選ぶなら {{"accept": [1, 2]}}。ほかの直しと並べてよい）。{sure}'
                     "実際の値が狙いと違うなら、道具の側を直す。")
        parts += draft_rows(drafts)
    if stuck:
        parts.append("[落ちた所] 書き直しでは済まない物:" if drafts else "[落ちた所]")
        parts += [_why(r, root) for r in stuck[:4]]
        if len(stuck) > 4:
            parts.append(f"  …ほか {len(stuck) - 4} 本")
    if len(got["ids"]) > MAX_TESTS:
        parts.append(f"（落ちた {len(got['ids'])} 本のうち、先の {MAX_TESTS} 本を見た）")
    return "\n".join(parts)


def explain(out: str, root, budget: float = 15.0) -> str:
    """落ちた試験の出力 → 次の 1 手で直すための材料（落ちた試験の名前が無ければ ""）。"""
    return describe(look(out, root, budget), root)


def crash_text(e: BaseException, root) -> str:
    """道具の中で止まったときの返事: 理由と、道具のコードのどこで止まったか。

    MCP の部品は理由を伏せて「Error executing tool 名前」だけを返す＝何が起きたか分からず、調べ直しと撃ち直しになる（2026-12-25）。
    """
    import traceback
    rows, here = traceback.extract_tb(e.__traceback__), os.path.normcase(str(Path(root).resolve()))
    mine = [r for r in rows if os.path.normcase(os.path.dirname(os.path.abspath(r.filename))) == here] or list(rows)
    return "\n".join([f"[NG] 道具の中で止まりました（{type(e).__name__}: {str(e)[:600]}）。止まった所:",
                      *(f"  {os.path.basename(r.filename)}:L{r.lineno} {r.name}: {(r.line or '').strip()[:160]}" for r in mine[-4:])])


def rewrite_now(got: dict, root, last_file) -> str:
    """古い期待だけが原因だったとき（書き直しだけで全部通った）、その場で書き直す → 知らせの文。戻す控え（last.json）にも足す。"""
    root, last = Path(root), Path(last_file)
    rec = json.loads(last.read_text(encoding="utf-8"))
    have = {os.path.normcase(x["path"]) for x in rec["files"]}
    for k, (f, (_old, new)) in enumerate(got["texts"].items()):
        p = root / f
        raw = p.read_bytes()
        if os.path.normcase(str(p)) not in have:
            b = last.parent / f"accept_{time.strftime('%Y%m%d_%H%M%S')}_{k}_{p.name}"
            b.write_bytes(raw)
            rec["files"].append({"path": str(p), "backup": str(b)})
        data = (new.replace("\n", "\r\n") if b"\r\n" in raw else new).encode("utf-8")
        p.write_bytes((b"\xef\xbb\xbf" if raw.startswith(b"\xef\xbb\xbf") else b"") + data)
    last.write_text(json.dumps(rec, ensure_ascii=False), encoding="utf-8")
    return (f"[OK] 当たる試験: 期待が古かった {len(got['drafts'])} か所を実際の値に書き直して、{len(got['ids'])} 本とも通った"
            "（前 → 後。狙いと違う値があれば、道具の側を直す）:\n" + "\n".join(draft_rows(got["drafts"])))


def _all(a) -> bool:
    return a == "all" or a is True               # 1 は番号（1 == True なので in では見分けられない）


def wants_rewrite(edits) -> bool:
    """edits に {"accept": "all"} が並んでいるか（この直しで古くなる期待を、その場で書き直してよい）。"""
    return isinstance(edits, list) and any(isinstance(e, dict) and _all(e.get("accept")) for e in edits)


def open_accept(edits, root) -> tuple:
    """{"accept": "all" か番号か [番号, …]} を、覚えておいた書き直しの下書きに開く → (edits, 使えない理由)。

    "all" は、まだ書いていない下書き全部（ほかの直しと並んでいれば、下書きが無くても黙って通す）。
    """
    if not isinstance(edits, list) or not any(isinstance(e, dict) and "accept" in e for e in edits):
        return edits, ""
    root = Path(root)
    try:
        d = json.loads(_keep_file(root).read_text(encoding="utf-8"))
        drafts = d["drafts"] if time.time() - float(d["ts"]) <= KEEP_SEC else []
    except (OSError, ValueError, KeyError, TypeError):
        drafts = []

    def left(x) -> bool:
        try:
            return x["old"] in (root / x["file"]).read_text(encoding="utf-8-sig").replace("\r\n", "\n")
        except OSError:
            return False
    out, others = [], any(isinstance(e, dict) and "accept" not in e for e in edits)
    for e in edits:
        if not isinstance(e, dict) or "accept" not in e:
            out.append(e)
            continue
        a = e["accept"]
        if _all(a):
            picked = [x for x in drafts if left(x)]
            if not picked and not others:
                return edits, "accept で使える下書きがありません（試験が落ちた返事に出た書き直しだけが使える）"
        else:
            try:
                nums = [int(x) for x in (a if isinstance(a, list) else [a])]
                if any(n < 1 for n in nums):
                    raise IndexError
                picked = [drafts[n - 1] for n in nums]
            except (TypeError, ValueError, IndexError):
                return edits, f"accept の {a} は、下書き（{len(drafts)} 本）にありません"
        out += [{k: x[k] for k in ("file", "old", "new", "line")} for x in picked]
    return out, ""
