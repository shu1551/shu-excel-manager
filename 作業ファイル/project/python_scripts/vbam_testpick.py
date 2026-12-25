# -*- coding: utf-8 -*-
"""vbam_testpick.py — 直した所を通る試験だけを先に回し、残りは裏で全部回す（2026-12-24）。

py_fix は、直したモジュールを読み込む試験ファイルを丸ごと回していた（vbam_vba なら 7 ファイル 800 本）。
1 本の関数を通る試験はふつう数本なので、先に回すのはそれだけにして、返事を待たせない。残りは裏で回して必ず確かめる。

- record: 全部の試験を回すとき、試験ごとに「どの関数を通ったか」と秒数を覚える（_last_test_map.json。Python 3.13 から）。
- pick: 直した関数・直した定数を使う関数を通る試験を、秒数の見積もりの中で選ぶ。覚えが無ければ名前で探す。
- bg_start / bg_note / stop_reason: 全部の試験を裏で回し、新しく落ちた試験があれば次の返事か会話の終わりに 1 度だけ知らせる。
  前の回から落ちている試験と、撃ち直すと通る試験（込み合って時間を超えた物）は言わない。
  新しい直しが来たら前の回は自分でやめる。公開のときは publish_all が全部を回すので、裏の回はやめる。
"""
from __future__ import annotations

import difflib
import json
import os
import re
import subprocess
import sys
import tempfile
import time
import zlib
from pathlib import Path

HERE = Path(__file__).resolve().parent
MAP_FILE = HERE / "_last_test_map.json"      # 試験 → 通った関数と秒数（_last_ で始まる物は git に入らない）
BG = Path(tempfile.gettempdir()) / "excel_manager_tests_bg.json"
MAP_ENV = "VBAM_TEST_MAP"                    # 試験を回す側が置く「覚えを書くフォルダ」
CAN_RECORD = sys.version_info >= (3, 13)     # sys.monitoring は 3.12 からあるが、3.12 には途中で落ちる版がある
BUDGET = 2.0                                 # 先に回す試験の秒数の見積もりの上限
MAX_PICK = 60
BG_LIMIT = 300                               # 裏の回をあきらめる秒数


# ---------------------------------------------------------------- 1. 覚える（pytest -p vbam_testpick で働く）

def _key_of(name: str, qual: str) -> str:
    """通った関数の呼び名: 関数の中の関数は外の関数に寄せる（a.py:f・a.py:Cls.meth）。"""
    return f"{name}:{qual.split('.<locals>')[0]}"


class _Recorder:
    """試験ごとに通った関数を覚える。関数ごとに 1 度だけ呼ばれるので、試験はほとんど遅くならない。"""

    def __init__(self, out_dir: str):
        self.out, self.rows, self.now, self.own = out_dir, {}, set(), {}
        self.mon = sys.monitoring
        self.tool = self.mon.PROFILER_ID
        self.mon.use_tool_id(self.tool, "vbam_testpick")
        self.mon.register_callback(self.tool, self.mon.events.PY_START, self._seen)
        self.mon.set_events(self.tool, self.mon.events.PY_START)

    def _seen(self, code, _offset):
        f = code.co_filename
        name = self.own.get(f)
        if name is None:
            b = os.path.basename(f)
            mine = (not f.startswith("<") and b.endswith(".py") and not b.startswith(("test_", "conftest"))
                    and os.path.normcase(os.path.realpath(os.path.dirname(f))) == os.path.normcase(os.path.realpath(HERE)))
            name = self.own[f] = b if mine else ""
        if name and not (name == "vbam_testpick.py" and code.co_qualname.startswith(("pytest_", "_Recorder"))):
            self.now.add(_key_of(name, code.co_qualname))
        return self.mon.DISABLE

    def start(self):
        self.now = set()
        self.mon.restart_events()
        return time.perf_counter()

    def stop(self, nodeid: str, t0: float):
        self.rows[nodeid] = [round(time.perf_counter() - t0, 4), sorted(self.now)]

    def finish(self):
        self.mon.set_events(self.tool, 0)
        self.mon.free_tool_id(self.tool)
        who = os.environ.get("PYTEST_XDIST_WORKER", "main")
        Path(self.out, f"{who}_{os.getpid()}.json").write_text(json.dumps(self.rows), encoding="utf-8")


_REC = None


def pytest_configure(config):
    global _REC
    out = os.environ.get(MAP_ENV)
    if getattr(config.option, "numprocesses", None) and "PYTEST_XDIST_WORKER" not in os.environ:
        return                               # 並べて回すときの親は、試験そのものは回さない
    if out and os.path.isdir(out) and CAN_RECORD and _REC is None:
        try:
            _REC = _Recorder(out)
        except ValueError:                   # ほかの道具（coverage など）が場所を使っている
            _REC = None


def pytest_runtest_logstart(nodeid, location):
    if _REC is not None:
        _REC.t0 = _REC.start()


def pytest_runtest_logfinish(nodeid, location):
    if _REC is not None and getattr(_REC, "t0", None) is not None:
        _REC.stop(nodeid, _REC.t0)
        _REC.t0 = None


def pytest_unconfigure(config):
    global _REC
    if _REC is not None:
        rec, _REC = _REC, None
        rec.finish()


def merge_map(parts_dir, path: Path = MAP_FILE, full: bool = False, bad=()) -> int:
    """回した分の覚えを _last_test_map.json に重ねる。full=True（全部を回した）なら丸ごと書き直す＝無くなった試験を残さない。
    bad は落ちた試験（次の回で「前から落ちている物」を言わないため）。"""
    new: dict = {}
    for p in sorted(Path(parts_dir).glob("*.json")):
        try:
            rows = json.loads(p.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            continue
        for nodeid, (sec, keys) in rows.items():
            t = nodeid.split("[")[0]         # 値を変えて何度も回す試験は 1 本に寄せる
            old = new.setdefault(t, [0.0, set()])
            old[0] += sec
            old[1].update(keys)
    if not new and not full:
        return 0
    tests = {} if full else load_map(path)
    tests.update({t: (round(s, 3), frozenset(k)) for t, (s, k) in new.items()})
    names = sorted({k for _, ks in tests.values() for k in ks})
    num = {k: i for i, k in enumerate(names)}
    data = {"v": 1, "fn": names, "t": {t: [s, sorted(num[k] for k in ks)] for t, (s, ks) in sorted(tests.items())},
            "bad": sorted(bad)}
    tmp = path.with_name(f"{path.name}.{os.getpid()}.tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, separators=(",", ":")), encoding="utf-8")
    os.replace(tmp, path)
    return len(new)


def load_map(path: Path = MAP_FILE) -> dict:
    """{試験: (秒, 通った関数の集まり)}。無い・読めないなら {}。"""
    try:
        d = json.loads(Path(path).read_text(encoding="utf-8"))
        names = d["fn"]
        return {t: (s, frozenset(names[i] for i in ks)) for t, (s, ks) in d["t"].items()} if d.get("v") == 1 else {}
    except (OSError, ValueError, KeyError, IndexError, TypeError):
        return {}


def known_bad(path: Path = MAP_FILE):
    """前に全部を回したとき落ちていた試験（まだ 1 度も回していなければ None）。"""
    try:
        return set(json.loads(Path(path).read_text(encoding="utf-8"))["bad"])
    except (OSError, ValueError, KeyError, TypeError):
        return None


# ---------------------------------------------------------------- 2. どこが変わったか

def changed_lines(a: list, b: list):
    """(a で変わった行の番号, b で変わった行の番号)。同じ頭と尻を先に落とすので、大きなファイルの数行の直しでも速い。"""
    i, n, m = 0, len(a), len(b)
    while i < n and i < m and a[i] == b[i]:
        i += 1
    while n > i and m > i and a[n - 1] == b[m - 1]:
        n, m = n - 1, m - 1
    la, lb = set(), set()
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a[i:n], b[i:m], autojunk=False).get_opcodes():
        if tag != "equal":
            la.update(range(i + i1 + 1, i + i2 + 1))
            lb.update(range(i + j1 + 1, i + j2 + 1))
    return la, lb


def _hit_defs(text: str, lines: set):
    """(変わった行を含む関数の呼び名, 関数の外で変わった行)。"""
    import py_symbols as ps
    tree = ps.tree_of(text)
    if tree is None:
        return set(), set()
    defs = [d for d in ps.all_defs(tree) if not d.in_func]
    out, left = set(), set()
    for ln in lines:
        owner = None
        for d in defs:
            if d.start <= ln <= d.end:
                owner = d                    # 上から順なので、後で当たるほど内側
        if owner is None:
            left.add(ln)
        else:
            out.add(owner.qual)
            if owner.is_class:               # クラスの中の定数など＝そのクラスの手を全部
                out.update(d.qual for d in defs if d.parent == owner.qual)
    return out, left


def _names_at(text: str, lines: set) -> set:
    """関数の外の、変わった文で名前が付く物（定数・取り込んだ名前）。"""
    import ast

    import py_symbols as ps
    tree = ps.tree_of(text)
    out: set = set()
    for n in getattr(tree, "body", []):
        if isinstance(n, ps.DEF_TYPES) or not lines & set(range(n.lineno, (n.end_lineno or n.lineno) + 1)):
            continue
        if isinstance(n, (ast.Import, ast.ImportFrom)):
            out.update((a.asname or a.name).split(".")[0] for a in n.names)
        else:
            out.update(t.id for t in ast.walk(n) if isinstance(t, ast.Name) and isinstance(t.ctx, ast.Store))
    return out - {"*"}


def changed_symbols(changes) -> dict:
    """直した所 → {"funcs": {"a.py:f"}, "consts": {("a.py", "NAME")}, "tests": {"test_x.py::test_y"}, "helpers": {("test_x.py", 名前)}}。"""
    res = {"funcs": set(), "consts": set(), "tests": set(), "helpers": set()}
    for rel, orig, cur in changes:
        name = Path(rel).name
        if not name.endswith(".py"):
            continue
        la, lb = changed_lines(orig.split("\n"), cur.split("\n"))
        for text, lines, now in ((orig, la, False), (cur, lb, True)):
            if not lines:
                continue
            quals, left = _hit_defs(text, lines)
            if name.startswith("test_"):
                for q in quals:
                    if q.startswith("test_"):
                        if now:              # 消した試験は回せない
                            res["tests"].add(f"{name}::{q}")
                    else:
                        res["helpers"].add((name, q.split(".")[0]))
                res["helpers"].update((name, x) for x in _names_at(text, left))
            else:
                res["funcs"].update(f"{name}:{q}" for q in quals)
                res["consts"].update((name, x) for x in _names_at(text, left))
    return res


def _word(names):
    names = [re.escape(n) for n in sorted(names, key=len, reverse=True) if len(n) >= 3]
    return re.compile(r"(?<!\w)(?:" + "|".join(names) + r")(?!\w)") if names else None


_CHUNKS_MEM: dict = {}
_CHUNK_PAT = re.compile(r"^(?:(?:async )?def (\w+)|class |@)", re.M)


def _test_chunks(root: Path):
    """{試験: 本文}（直下の test_*.py の、行の頭から始まる def test_…。次の def・class・飾りの手前まで）。変わらない試験は読み直さない。"""
    out = {}
    for p in sorted(root.glob("test_*.py")):
        try:
            st = p.stat()
        except OSError:
            continue
        sig = (st.st_mtime_ns, st.st_size)
        hit = _CHUNKS_MEM.get(p)
        if hit and hit[0] == sig:
            out.update(hit[1])
            continue
        text = p.read_text(encoding="utf-8", errors="replace")
        ms = list(_CHUNK_PAT.finditer(text))
        part = {f"{p.name}::{m.group(1)}": text[m.start():nxt]
                for m, nxt in zip(ms, [x.start() for x in ms[1:]] + [len(text)]) if (m.group(1) or "").startswith("test_")}
        if len(_CHUNKS_MEM) >= 120:
            _CHUNKS_MEM.clear()
        _CHUNKS_MEM[p] = (sig, part)
        out.update(part)
    return out




def _ref(f: str) -> str:
    """"a.py:f" → "a:f"（py_hand の索引の呼び方）。"""
    rel, _, name = f.partition(":")
    return f"{Path(rel).stem}:{name}"


def _users(idx: dict, refs: set) -> set:
    """refs（"モジュール:名前"）を使っている関数（"a.py:f"）。取り込みまで引いて当てるので、同じ名前の別物は入らない（idx は py_hand.index）。"""
    refs = refs | {f"?:{r.split('.')[-1]}" for r in refs if "." in r}      # クラスの手は、持ち主の分からない呼び方でも使われる
    return {f"{rel}:{q}" for rel, ent in idx.items() if not rel.startswith(("test_", "conftest"))
            for q, got in ent["uses"].items() if not refs.isdisjoint(got)}


# ---------------------------------------------------------------- 3. 選ぶ

def pick(changes, root: Path = HERE, budget: float = BUDGET, limit: int = MAX_PICK, map_path: Path = None) -> dict:
    """直した所を通る試験を選ぶ。changes: [(相対パス, 前の本文, 後の本文)]（書いた後に呼ぶ）。

    返すのは {"ids": pytest に渡す名前, "total": 当たる試験の本数, "sec": 見積もり, "funcs": 直した関数}。
    直した試験は必ず入れ、次に「直した関数を直に使う試験」、あとは「通る関数の少ない試験」から、見積もりの秒に収まるまで。
    """
    import py_hand
    root = Path(root)
    sym = changed_symbols(changes)
    seen = load_map(map_path or root / MAP_FILE.name)
    chunks = _test_chunks(root)
    idx = py_hand.index(root, [p.name for p in root.glob("*.py")])
    refs = {_ref(f) for f in sym["funcs"]} | {_ref(f"{f}:{n}") for f, n in sym["consts"]}
    funcs = sym["funcs"] | _users(idx, {_ref(f"{f}:{n}") for f, n in sym["consts"]})
    known = set().union(*(ks for _, ks in seen.values())) if seen else set()
    step = {f for f in funcs if f not in known}      # 覚えに無い関数（新しい・どの試験も通らない）は、使う側へ 2 段たどる
    for _ in range(2):
        step = _users(idx, {_ref(f) for f in step}) - funcs
        if len(step) > 40:                           # どこからも使う部品は、たどっても絞れない
            break
        funcs |= step
        step = {f for f in step if f not in known}
    must = [t for t in sorted(sym["tests"]) if t in chunks]
    want: dict = {}                                  # 試験 → 近さ（小さいほど先）
    for t, (_, ks) in seen.items():
        if t in chunks and ks & funcs:
            want[t] = (2, 0, len(ks))
    for t, (depth, weak, size, _via) in py_hand.reach(idx, sorted(refs)).items():
        if t in chunks and not depth and not weak:   # 直に使う試験が先（新しい部品の試験が、通りすがりの試験に押し出されていた・2026-12-25）
            want[t] = (1, 0, len(seen[t][1]) if t in seen else size)
        elif t in chunks and t not in seen:          # 覚えに無い試験（足したばかり・覚えの無い Python）は、たどった近さで
            want[t] = (3, depth, size)
    rxh = _word({n for _, n in sym["helpers"]})
    if rxh is not None:
        files = {f for f, _ in sym["helpers"]}
        for t, body in chunks.items():
            if t.split("::")[0] in files and rxh.search(body):
                want[t] = (0, 0, len(body))
    order = must + sorted((t for t in want if t not in must), key=lambda t: want[t])
    ids, total = [], 0.0
    for t in order:
        sec = seen[t][0] if t in seen else 0.05
        if t not in must and (total + sec > budget or len(ids) >= limit):
            continue                                 # 重い 1 本が先に来ても、後ろの軽い物は入れる
        ids.append(t)
        total += sec
    if not order:
        # 当たる試験が無ければ、同じ名前の試験ファイル（test_<名前>.py）を回す
        for rel, _, _ in changes:
            stem = Path(rel).stem
            for f in (f"test_{stem}.py", f"test_{stem.removeprefix('vbam_')}.py", f"{stem}.py"):
                if f.startswith("test_") and (root / f).is_file() and f not in ids:
                    ids.append(f)
        return {"ids": ids[:3], "total": 0, "sec": 0.0, "funcs": sorted(sym["funcs"])[:20]}
    return {"ids": ids, "total": len(order), "sec": round(total, 2), "funcs": sorted(sym["funcs"])[:20]}


# ---------------------------------------------------------------- 4. 裏で全部

def _read_bg(path: Path) -> dict:
    try:
        d = json.loads(Path(path).read_text(encoding="utf-8"))
        return d if isinstance(d, dict) else {}
    except (OSError, ValueError):
        return {}


def _write_bg(path: Path, d: dict) -> None:
    tmp = Path(f"{path}.{os.getpid()}.tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    for _ in range(20):                      # Windows では読んでいる最中だと入れ替えられない
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            time.sleep(0.02)
    tmp.unlink(missing_ok=True)


def _sid() -> str:
    return (os.environ.get("CLAUDE_CODE_SESSION_ID") or "")[:8]


def _sig(root: Path = HERE) -> str:
    """いまの中身の印（.py の名前・更新の時刻・大きさ）。同じ間は、前に裏で回した結果がそのまま使える。"""
    with os.scandir(root) as it:
        rows = sorted(f"{e.name}|{e.stat().st_mtime_ns}|{e.stat().st_size}" for e in it
                      if e.name.endswith(".py") and not e.name.startswith("_"))
    return f"{zlib.crc32(chr(10).join(rows).encode('utf-8')):08x}"


def bg_result(root: Path = HERE, path: Path = BG, wait: float = 100) -> str:
    """いまの中身のまま裏で回した全部の試験があれば、その結果（走っている間は終わるのを待つ）。無ければ ""＝その場で回す。

    直しの後に test="all" だけを撃ち直す手が、同じ試験をもう 1 度初めから回していた（2026-12-25）。
    """
    if _in_test(path) or (path == BG and Path(root).resolve() != HERE):
        return ""
    t0 = time.time()
    while True:
        d = _read_bg(path)
        if not d or d.get("sig") != _sig(root) or time.time() - float(d.get("ts") or 0) > 86400:
            return ""
        if not d.get("running"):
            break
        if time.time() - t0 > wait or time.time() - float(d.get("ts") or 0) > BG_LIMIT:
            return ""
        time.sleep(0.3)
    if not d.get("summary"):
        return ""
    if d.get("rc", 0) == 0:
        return (f"[OK] 全部の試験は、前の直しの後に裏で回して通っています（{d['summary']}・{d.get('sec', 0):.0f} 秒）。"
                "そこから中身が変わっていないので、回し直していません。")
    _write_bg(path, {**d, "shown": True})
    return "[NG] 前の直しの後に裏で回した全部の試験で、新しく落ちた物があります" + _fail_text(d)


def bg_start(root: Path = HERE, path: Path = BG) -> bool:
    """全部の試験を裏で回し始める（前の回が残っていれば、そちらは札が替わったのを見て自分でやめる）。試験の中では回さない。"""
    if "PYTEST_CURRENT_TEST" in os.environ or Path(root).resolve() != HERE:
        return False
    token = f"{time.time():.3f}-{os.getpid()}"
    flags = 0
    if os.name == "nt":
        # ふだんの仕事（Excel・次の手）を待たせないよう、低い順位で回す
        flags = (subprocess.CREATE_NEW_PROCESS_GROUP | getattr(subprocess, "CREATE_NO_WINDOW", 0)
                 | getattr(subprocess, "BELOW_NORMAL_PRIORITY_CLASS", 0))
    try:
        _write_bg(path, {"token": token, "running": True, "ts": time.time(), "sid": _sid(), "sig": _sig(HERE)})
        subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--bg", token, str(path)], cwd=str(HERE),
                         stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                         creationflags=flags)
        return True
    except OSError:
        return False


def pretest_start(root: Path = HERE) -> None:
    """公開の試験を裏で先に始める（publish/pretest.py がある手元だけ。公開はその結果を受け取るだけで済む）。"""
    script = HERE.parent / "publish" / "pretest.py"
    if "PYTEST_CURRENT_TEST" in os.environ or Path(root).resolve() != HERE or not script.is_file():
        return
    flags = (subprocess.CREATE_NEW_PROCESS_GROUP | getattr(subprocess, "CREATE_NO_WINDOW", 0)
             | getattr(subprocess, "BELOW_NORMAL_PRIORITY_CLASS", 0)) if os.name == "nt" else 0
    try:
        subprocess.Popen([sys.executable, str(script)], cwd=str(script.parent), stdin=subprocess.DEVNULL,
                         stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=flags)
    except OSError:
        pass


def _in_test(path: Path) -> bool:
    """試験の中から本物の札に触ろうとしているか（裏の回が回す試験が、その回自身を止めてしまう）。"""
    return path == BG and "PYTEST_CURRENT_TEST" in os.environ


def bg_cancel(path: Path = BG) -> None:
    """裏の回をやめさせる（公開は全部の試験を自分で回すので、2 つ同時に回さない）。"""
    if _in_test(path):
        return
    d = _read_bg(path)
    if d.get("running"):
        _write_bg(path, {"token": "", "running": False, "ts": time.time(), "sid": d.get("sid", ""), "rc": 0})


def _kill_tree(p) -> None:
    if os.name == "nt":
        subprocess.run(["taskkill", "/F", "/T", "/PID", str(p.pid)], capture_output=True,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    else:
        p.kill()
    try:
        p.wait(10)
    except subprocess.TimeoutExpired:
        pass


def _bg_main(token: str, path: str) -> int:
    """裏の回の本体。札（token）が替わったら途中でやめる。"""
    from importlib.util import find_spec
    t0 = time.time()

    def mine() -> bool:
        return _read_bg(path).get("token") == token

    def run(folder: str, extra: list):
        """pytest を 1 回 → (終わりの番号, 出力の行)。札が替わった・長すぎるなら None。"""
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1", VBAM_SMOKE_PARTS="4", **{MAP_ENV: folder})
        cmd = [sys.executable, "-m", "pytest", "-q", "--no-header", "-p", "no:cacheprovider", "--tb=line", "-W", "ignore", *extra]
        out_file = os.path.join(folder, "out.txt")
        with open(out_file, "wb") as out:
            p = subprocess.Popen(cmd, cwd=str(HERE), stdin=subprocess.DEVNULL, stdout=out, stderr=subprocess.STDOUT,
                                 env=env, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            while p.poll() is None:
                if not mine() or time.time() - t0 > BG_LIMIT:
                    _kill_tree(p)
                    return None
                time.sleep(0.15)
        text = Path(out_file).read_text(encoding="utf-8", errors="replace")
        return p.returncode, [ln.strip() for ln in text.splitlines() if ln.strip()]

    def failed(lines: list) -> dict:
        """{落ちた試験: その行}"""
        return {ln.split(" ", 1)[1].split(" - ")[0]: ln[:200] for ln in lines if ln.startswith(("FAILED ", "ERROR "))}

    # 待つのは本物の回だけ。試験が起こす回は、その試験を回している先回りが済むのを待ち合って 60 秒止まっていた（2026-12-25）
    while Path(path) == BG and mine() and time.time() - t0 < 60:              # 公開の試験の先回りが済むまで待つ（同時に回すと両方が遅くなる）
        pre = _read_bg(Path(tempfile.gettempdir()) / "excel_manager_pretest.json")
        if not pre.get("running") or time.time() - float(pre.get("ts") or 0) > 60:
            break
        time.sleep(0.3)
    if not mine():
        return 1
    with tempfile.TemporaryDirectory(prefix="vbam_testmap_", ignore_cleanup_errors=True) as d:
        n = max(1, min(4, (os.cpu_count() or 2) // 2))   # 裏なので控えめに（Excel と次の手の邪魔をしない・使う覚えも減らす）
        done = run(d, ["-p", "vbam_testpick"] + (["-n", str(n), "--dist", "worksteal"] if n > 1 and find_spec("xdist") else []))
        if done is None:
            return 1
        rc, lines = done
        last = next((ln.strip("= ") for ln in reversed(lines) if re.search(r"\d+ (?:passed|failed|error)", ln)), "")
        bad = failed(lines)
        if rc == 1 and bad and len(bad) <= 40:           # 込み合って時間を超えただけの物を外す（1 本ずつ撃ち直して、また落ちた物だけ）
            with tempfile.TemporaryDirectory(prefix="vbam_testmap_", ignore_cleanup_errors=True) as d2:
                again = run(d2, list(bad))
            if again is None:
                return 1
            if again[0] in (0, 1):
                bad = {k: v for k, v in bad.items() if k in failed(again[1])}
        before = known_bad()
        new = [v for k, v in bad.items() if before is None or k not in before]
        # 試験を集めるところで落ちた（構文・取り込みの間違い）。分けて回すと番号が 1 になるので、試験名の無い ERROR も見る
        broken = rc not in (0, 1) or any(v.startswith("ERROR ") and "::" not in k for k, v in bad.items())
        more = ""
        if new and not broken and Path(path) == BG:      # 次の 1 手で直せる材料（期待の書き直しの下書き・落ちた所）まで、裏のうちに揃える
            try:
                import py_fails
                more = py_fails.explain("\n".join(new), HERE, 20)[:6000]
            except Exception:
                pass
        was = _read_bg(path)
        if was.get("token") != token:
            return 1
        _write_bg(Path(path), {"token": token, "running": False, "ts": time.time(), "sid": was.get("sid", ""), "sig": was.get("sig", ""),
                               "more": more, "rc": 1 if new or broken else 0, "sec": round(time.time() - t0, 1), "summary": last,
                               "first": before is None and not broken, "fails": new[:12], "n_fail": len(new),
                               "tail": lines[-6:] if broken and not new else []})
        if not broken:
            merge_map(d, full=True, bad=bad)
        try:
            import py_locate                 # 直す所を当てる索引も、直しの分を足しておく
            py_locate.refresh()
        except Exception:
            pass
    return 0


def _fail_text(d: dict) -> str:
    body = d.get("fails") or d.get("tail") or []
    more = f"\n  …ほか {d['n_fail'] - len(body)} 件" if d.get("n_fail", 0) > len(body) else ""
    return f"（{d.get('summary') or '途中で落ちた'}・{d.get('sec', 0):.0f} 秒）:\n  " + "\n  ".join(body) + more + ("\n" + d["more"] if d.get("more") else "")


def bg_note(path: Path = BG) -> str:
    """裏で回した全部の試験が落ちていたら 1 度だけ知らせる（通った・まだ走っている・知らせ済みなら ""）。"""
    if _in_test(path):
        return ""
    d = _read_bg(path)
    if not d or d.get("running") or d.get("rc", 0) == 0 or d.get("shown"):
        return ""
    _write_bg(path, {**d, "shown": True})
    if d.get("first"):
        return ("\n[注] 全部の試験を初めて裏で回したら、落ちる物があります" + _fail_text(d)
                + "\n  直しの前から落ちていたのかもしれません。次からは、新しく落ちた物だけを知らせます。")
    return ("\n[注] 前の直しの後に裏で回した全部の試験で、新しく落ちた物があります" + _fail_text(d)
            + "\n  前の直しのせいか確かめて直す（前の直しを戻すなら py_fix(undo=True)）。")


def stop_reason(data: dict, path: Path = BG) -> str:
    """会話の終わり（Stop のフック）で、この会話の直しの後に裏で回した試験が落ちていれば、終わる前に直すよう 1 度だけ返す。

    まだ走っていても待たない（次の返事で知らせる）。もう 1 度止めている（stop_hook_active）・ほかの会話の回・知らせ済みなら ""。
    """
    if data.get("stop_hook_active") or _in_test(path):
        return ""
    d = _read_bg(path)
    if not d or d.get("sid") != _sid() or d.get("running") or d.get("rc", 0) == 0 or d.get("shown") or d.get("first"):
        return ""
    _write_bg(path, {**d, "shown": True})
    return ("道具の直しの後に裏で回した全部の試験で、新しく落ちた物があります" + _fail_text(d)
            + "\n今回の直しのせいなら直してから終える。関わりの無い落ち方なら、そのことを報告に 1 行添えて終える。")


if __name__ == "__main__":
    if sys.argv[1:2] == ["--bg"]:
        sys.exit(_bg_main(sys.argv[2], sys.argv[3]))
