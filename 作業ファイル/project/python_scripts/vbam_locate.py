# -*- coding: utf-8 -*-
"""vbam_locate.py — 頼みの言葉から、道具のどの関数を直すかの候補を出す（2026-12-24）。

「子の窓が閉じないのを直して」のように関数の名前が出ない頼みだと、先回り（prefetch）は何も出せず、
AI は探す・読むを何往復も繰り返していた（道具を直した頼み 76 件で、直すまでの読みに合わせて 1 時間 40 分）。

手がかりは 2 つ:
- 関数の名前・説明・コメント・画面に出す文と、コマンドの名前・説明文。頼みの語（漢字とカタカナは 2 字ずつ）と突き合わせる。
- 前の直し。公開の題と、そのとき直した関数（_last_fix_history.jsonl）。似た題のときに直した関数を上に出す＝使うほど当たる。
  頼みの文は残さない（覚えるのは公開の題だけ）。

過去の公開 167 回の題で測ると、直した関数が上から 5 つに入るのは 8 割（関数名の名指しだけだと 1 割）。
索引は一時フォルダの SQLite に置き、変わったファイルの分だけ作り直す。
"""
from __future__ import annotations

import ast
import collections
import hashlib
import json
import math
import os
import re
import sqlite3
import subprocess
import sys
import tempfile
import time
import unicodedata
from pathlib import Path

HERE = Path(__file__).resolve().parent
HISTORY = HERE / "_last_fix_history.jsonl"   # {"t": 公開の題, "f": ["a.py:f", …]}（_last_ で始まる物は git に入らない）
HISTORY_MAX = 600
VERSION = "1"                                # 索引の作り方を変えたら上げる
# 語の重み（過去の直しの古い側 100 件で決め、新しい側 67 件で確かめた）
WEIGHT = {"name": 9.0, "doc": 4.5, "note": 2.5, "text": 1.0, "uses": 0.4}
HELP, K1, B = 2.0, 1.2, 0.35
NAMED_CMD, NAMED_FN, LEARN, LEARN_FLOOR, FADE = 0.7, 1.2, 1.5, 0.35, 0.96
WIRING = {"build_parser", "_raw_command_table", "_command_table", "main"}   # 何を足しても触る所＝候補に出さない

_JA = re.compile(r"[\u3040-\u30ff\u3400-\u9fff々ー]+")
_EN = re.compile(r"[a-z][a-z0-9]+(?:[-_.][a-z0-9]+)*")
_HIRA = re.compile(r"[\u3040-\u309f]{2}")
_DEFS = (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef)
# 頼みの決まり文句（どの頼みにも出て、どこを直すかの印にならない）
_NOISE = re.compile(r"(?:エクセル|excel) ?マネージャー(?:の|で|を|が|に)?|ツール(?:の|で|を|が|に)?|道具(?:の|で|を|が|に)?|"
                    r"(?:直|なお)(?:して|す|した|しを|しが|しの|し)|修正(?:して|する|した)?|不具合(?:の|を|が)?|"
                    r"(?:して)?(?:ください|下さい|ほしい|欲しい|くれ)|お願い(?:します)?|(?:出来|でき)る(?:よう)?に?")


def norm(s: str) -> str:
    return unicodedata.normalize("NFKC", str(s or "")).lower()


def tokens(s: str) -> list:
    """突き合わせる語: 英字は - _ . で切った語、和文は 2 字ずつ（ひらがなだけの 2 字は印にならないので除く）。"""
    s, out = norm(s), []
    for w in _EN.findall(s):
        parts = re.split(r"[-_.]", w)
        if len(parts) > 1:
            out.append("=" + "_".join(parts))
        out += [p for p in parts if len(p) >= 2]
    for r in _JA.findall(s):
        out += [r[i:i + 2] for i in range(len(r) - 1) if not _HIRA.fullmatch(r[i:i + 2])]
    return out


# ---------------------------------------------------------------- 索引

def _db_path(root: Path) -> Path:
    tag = hashlib.md5(str(Path(root).resolve()).encode("utf-8")).hexdigest()[:10]
    return Path(tempfile.gettempdir()) / f"excel_manager_locate_{tag}.db"


def _open(root: Path) -> sqlite3.Connection:
    con = sqlite3.connect(_db_path(root), timeout=3)
    con.execute("PRAGMA synchronous=OFF")
    con.execute("CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT)")
    v = con.execute("SELECT v FROM meta WHERE k='version'").fetchone()
    if v is None or v[0] != VERSION:
        for t in ("file", "func", "post"):
            con.execute(f"DROP TABLE IF EXISTS {t}")
        con.execute("CREATE TABLE file(name TEXT PRIMARY KEY, sig TEXT, cmds TEXT, helps TEXT)")
        con.execute("CREATE TABLE func(id INTEGER PRIMARY KEY, file TEXT, name TEXT, s INT, e INT, doc TEXT, len REAL)")
        con.execute("CREATE INDEX func_file ON func(file)")
        con.execute("CREATE TABLE post(tok TEXT, fid INT, x REAL, PRIMARY KEY(tok, fid)) WITHOUT ROWID")
        con.execute("INSERT OR REPLACE INTO meta VALUES('version', ?)", (VERSION,))
        con.commit()
    return con


def _sig(p: Path) -> str:
    st = p.stat()
    return f"{st.st_mtime_ns}-{st.st_size}"


def _sources(root: Path) -> dict:
    return {p.name: p for p in sorted(Path(root).glob("*.py"))
            if not p.name.startswith(("test_", "conftest", "_")) and p.name != "vbam_locate.py"}


def read_file(text: str):
    """1 ファイル分 → (関数の並び [(名前, 始, 終, 説明の 1 行目, {語: 重み}, 長さ)], {コマンド: 関数}, {コマンド: 説明文})。"""
    try:
        tree = ast.parse(text)
    except (SyntaxError, ValueError):
        return [], {}, {}
    lines = text.split("\n")
    cmds, helps = {}, {}
    for n in ast.walk(tree):
        if isinstance(n, ast.Dict):
            for k, v in zip(n.keys, n.values):
                if (isinstance(k, ast.Constant) and isinstance(k.value, str) and isinstance(v, ast.Name)
                        and v.id.startswith(("cmd_", "_cmd_"))):
                    cmds[k.value] = v.id
        elif (isinstance(n, ast.Call) and isinstance(n.func, ast.Attribute) and n.func.attr == "add_parser"
              and n.args and isinstance(n.args[0], ast.Constant)):
            for k in n.keywords:
                if k.arg == "help" and isinstance(k.value, ast.Constant) and isinstance(k.value.value, str):
                    helps[str(n.args[0].value)] = k.value.value
    out = []
    for n in tree.body:
        if not isinstance(n, _DEFS):
            continue
        s, e = min([d.lineno for d in n.decorator_list] + [n.lineno]), n.end_lineno or n.lineno
        top = s
        while top > 1 and lines[top - 2].startswith("#"):    # すぐ上のコメントも、その関数の説明
            top -= 1
        doc = ast.get_docstring(n) or ""
        texts, uses = [], []
        for x in ast.walk(n):
            if isinstance(x, ast.Constant) and isinstance(x.value, str):
                texts.append(x.value)
            elif isinstance(x, ast.Name):
                uses.append(x.id)
            elif isinstance(x, ast.Attribute):
                uses.append(x.attr)
        notes = [ln[k + 1:] for ln in lines[top - 1:e] if (k := ln.find("#")) >= 0 and _JA.search(ln, k)]
        parts = {"name": n.name, "doc": doc, "note": "\n".join(notes),
                 "text": "\n".join(t for t in texts if t != doc), "uses": " ".join(uses)}
        x: dict = collections.defaultdict(float)
        for part, body in parts.items():
            for w, c in collections.Counter(tokens(body)).items():
                x[w] += WEIGHT[part] * 2 * c / (c + 1)       # 同じ語の繰り返しは頭打ち
        out.append((n.name, s, e, doc.strip().split("\n")[0][:80], dict(x), sum(x.values())))
    return out, cmds, helps


def refresh(root: Path = HERE, limit_sec: float = 0) -> int:
    """変わったファイルの分だけ索引を作り直す → 作り直した本数。limit_sec を過ぎたら残りは次に回す（0 なら全部）。"""
    t0, n = time.time(), 0
    con = _open(root)
    try:
        src = _sources(root)
        have = dict(con.execute("SELECT name, sig FROM file"))
        for name in set(have) - set(src):
            _drop(con, name)
            con.execute("DELETE FROM file WHERE name=?", (name,))
        for name, p in src.items():
            sig = _sig(p)
            if have.get(name) == sig:
                continue
            if limit_sec and n and time.time() - t0 > limit_sec:
                break
            funcs, cmds, helps = read_file(p.read_text(encoding="utf-8-sig", errors="replace"))
            _drop(con, name)
            for fn, s, e, doc, x, ln in funcs:
                fid = con.execute("INSERT INTO func(file,name,s,e,doc,len) VALUES(?,?,?,?,?,?)",
                                  (name, fn, s, e, doc, ln)).lastrowid
                con.executemany("INSERT INTO post VALUES(?,?,?)", [(w, fid, round(v, 3)) for w, v in x.items()])
            con.execute("INSERT OR REPLACE INTO file VALUES(?,?,?,?)",
                        (name, sig, json.dumps(cmds), json.dumps(helps, ensure_ascii=False)))
            con.commit()
            n += 1
        con.commit()
    finally:
        con.close()
    return n


def _drop(con, name: str) -> None:
    con.execute("DELETE FROM post WHERE fid IN (SELECT id FROM func WHERE file=?)", (name,))
    con.execute("DELETE FROM func WHERE file=?", (name,))


def is_ready(root: Path = HERE) -> bool:
    """索引が出来ているか（1 本でも入っていれば使う。古い分は番地だけ今の本文で引き直す）。"""
    if not _db_path(root).is_file():
        return False
    try:
        con = _open(root)
        try:
            return con.execute("SELECT COUNT(*) FROM file").fetchone()[0] > 0
        finally:
            con.close()
    except sqlite3.Error:
        return False


def names_command(text: str, root: Path = HERE) -> bool:
    """道具のコマンドの名前（html-form-test・tidy など）が出ているか。"""
    words = {w for w in re.findall(r"[a-z][a-z0-9]*(?:-[a-z0-9]+)*", norm(text)) if len(w) >= 4}
    if not words or not is_ready(root):
        return False
    con = _open(root)
    try:
        return any(words & set(json.loads(c)) for (c,) in con.execute("SELECT cmds FROM file WHERE cmds<>'{}'"))
    finally:
        con.close()


def refresh_in_background(root: Path = HERE) -> None:
    """索引を裏で作り直す（頼みを待たせない）。"""
    if "PYTEST_CURRENT_TEST" in os.environ:
        return
    flags = 0
    if os.name == "nt":
        flags = (subprocess.CREATE_NEW_PROCESS_GROUP | getattr(subprocess, "CREATE_NO_WINDOW", 0)
                 | getattr(subprocess, "BELOW_NORMAL_PRIORITY_CLASS", 0))
    try:
        subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--refresh", str(root)], cwd=str(root),
                         stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, creationflags=flags)
    except OSError:
        pass


# ---------------------------------------------------------------- 前の直し

def history(path: Path = None) -> list:
    """前の直し [(題, [“a.py:f”, …])]（新しい順）。"""
    out = []
    try:
        for ln in (path or HISTORY).read_text(encoding="utf-8").splitlines()[-HISTORY_MAX:]:
            try:
                r = json.loads(ln)
                out.append((str(r["t"]), [str(f) for f in r["f"]]))
            except (ValueError, KeyError, TypeError):
                continue
    except OSError:
        pass
    return out[::-1]


def remember(title: str, funcs: list, path: Path = None) -> None:
    """公開の題と、直した関数を覚える（題は公開した物なので、頼みの文は残らない）。"""
    path = path or HISTORY
    funcs = [f for f in funcs if f.split(":")[-1] not in WIRING and not f.startswith("test_")][:12]
    if not title.strip() or not funcs:
        return
    old = path.read_text(encoding="utf-8").splitlines() if path.is_file() else []
    row = json.dumps({"t": title.strip()[:200], "f": funcs}, ensure_ascii=False)
    if row in old[-3:]:
        return
    path.write_text("\n".join((old + [row])[-HISTORY_MAX:]) + "\n", encoding="utf-8")


# ---------------------------------------------------------------- 当てる

def candidates(text: str, root: Path = HERE, k: int = 6, past: list = None) -> dict:
    """頼みの言葉 → {"hits": [{"file","name","s","e","doc","score"}], "like": [(題, 直した関数)], "sure": 0〜1}。

    sure は、頼みの語のうち一番上の候補が受けた割合（低ければ、関わりの無い話）。
    """
    root = Path(root)
    qt = set(tokens(_NOISE.sub(" ", norm(text)))) or set(tokens(text))
    empty = {"hits": [], "like": [], "sure": 0.0}
    if not qt:
        return empty
    con = _open(root)
    try:
        funcs = {i: (f, n, s, e, d, ln) for i, f, n, s, e, d, ln in con.execute("SELECT id,file,name,s,e,doc,len FROM func")}
        if not funcs:
            return empty
        cmds, helps = {}, {}
        for c, h in con.execute("SELECT cmds, helps FROM file"):
            cmds.update(json.loads(c))
            helps.update(json.loads(h))
        rows: dict = collections.defaultdict(dict)
        ql = sorted(qt)
        for i in range(0, len(ql), 400):
            part = ql[i:i + 400]
            for w, fid, x in con.execute(f"SELECT tok,fid,x FROM post WHERE tok IN ({','.join('?' * len(part))})", part):
                rows[w][fid] = x
    finally:
        con.close()
    first: dict = {}
    where = {}
    for i, f in funcs.items():
        first.setdefault(f[1], i)
        where[f"{f[0]}:{f[1]}"] = i
    for c, fn in cmds.items():                   # コマンドの名前と説明文は、そのコマンドの関数の語に数える
        i = first.get(fn)
        if i is not None:
            for w, n in collections.Counter(tokens(c) + tokens(helps.get(c, ""))).items():
                if w in qt:
                    rows[w][i] = rows[w].get(i, 0) + HELP * 2 * n / (n + 1)
    total, avg = len(funcs), sum(f[5] for f in funcs.values()) / len(funcs) or 1
    score: dict = collections.defaultdict(float)
    got: dict = collections.defaultdict(float)
    mass = 0.0
    for w in qt:
        hit = rows.get(w, {})
        idf = math.log(1 + (total - len(hit) + 0.5) / (len(hit) + 0.5))
        mass += idf
        for i, x in hit.items():
            score[i] += idf * x * (K1 + 1) / (x + K1 * (1 - B + B * funcs[i][5] / avg))
            got[i] += idf
    top = max(score.values(), default=1.0) or 1.0
    q = norm(text)
    named = set()
    for w in set(re.findall(r"[a-z0-9_]+(?:-[a-z0-9_]+)*", q)):
        if len(w) >= 4 and w in cmds and cmds[w] in first:
            named.add((first[cmds[w]], NAMED_CMD))
    lower = {f[1].lower(): i for i, f in funcs.items() if len(f[1]) >= 5 and ("_" in f[1] or len(f[1]) >= 8)}
    for w in set(re.findall(r"[a-z_][a-z0-9_]{4,}", q)):
        if w in lower:
            named.add((lower[w], NAMED_FN))
    for i, add in named:
        score[i] += top * add
    past = history() if past is None and root.resolve() == HERE else (past or [])
    like = _learn(qt, past, where, score, top)
    order = sorted((i for i in score if funcs[i][1] not in WIRING), key=lambda i: -score[i])[:k]
    hits = [dict(zip(("file", "name", "s", "e", "doc"), funcs[i][:5]), score=round(score[i], 2)) for i in order]
    sure = (got.get(order[0], 0) / mass if mass and order else 0.0)
    if named or like:
        sure = max(sure, 0.5 if named else min(0.5, like[0][2]))
    return {"hits": hits, "like": [(t, fs) for t, fs, _ in like[:2]], "sure": round(sure, 2)}


def _learn(qt: set, past: list, where: dict, score: dict, top: float) -> list:
    """似た題のときに直した関数を持ち上げる → 似た題 [(題, 直した関数, 近さ)]（近い順）。"""
    rows = [(t, set(tokens(t)), fs) for t, fs in past]
    if not rows:
        return []
    df = collections.Counter(w for _, ws, _ in rows for w in ws)
    val = lambda w: math.log(1 + len(rows) / max(1, df.get(w, 0))) ** 2      # noqa: E731
    qn = math.sqrt(sum(val(w) for w in qt)) or 1
    add: dict = collections.defaultdict(float)
    like = []
    for age, (t, ws, fs) in enumerate(rows):
        both = qt & ws
        if not both:
            continue
        near = sum(val(w) for w in both) / (qn * (math.sqrt(sum(val(w) for w in ws)) or 1))
        live = [f for f in fs if f in where]
        for f in live:
            add[where[f]] += near * FADE ** age
        if near >= 0.25 and live:
            like.append((t, live, near))
    m = max(max(add.values(), default=0), LEARN_FLOOR)
    for i, x in add.items():
        score[i] += LEARN * top * x / m
    return sorted(like, key=lambda r: -r[2])


def _now(root: Path, h: dict) -> dict:
    """候補の番地を今の本文で引き直す（索引を作った後に直していると、行がずれている）。"""
    try:
        text = (Path(root) / h["file"]).read_text(encoding="utf-8-sig", errors="replace")
    except OSError:
        return h
    m = re.search(rf"^(?:async )?(?:def|class) {re.escape(h['name'])}\b", text, re.M)
    if not m:
        return h
    s = text.count("\n", 0, m.start()) + 1
    return {**h, "s": s, "e": s + max(0, h["e"] - h["s"])}


def show(res: dict, root: Path = HERE, n: int = 6) -> str:
    """候補を 1 行ずつ（どのファイルの・どの関数・何をする所か）と、似た前の直し。"""
    out = []
    for i, h in enumerate(res["hits"][:n], 1):
        h = _now(root, h)
        out.append(f"{i}. {h['file']}:L{h['s']}-L{h['e']} {h['name']}" + (f" — {h['doc']}" if h["doc"] else ""))
    for t, fs in res["like"]:
        out.append(f"前の似た直し: 「{t[:70]}」→ " + "・".join(f.split(":")[-1] for f in fs[:5]))
    return "\n".join(out)


if __name__ == "__main__":
    if sys.argv[1:2] == ["--refresh"]:
        refresh(Path(sys.argv[2]) if len(sys.argv) > 2 else HERE)
    elif sys.argv[1:]:
        if sys.stdout.encoding and sys.stdout.encoding.lower() != "utf-8":
            sys.stdout.reconfigure(encoding="utf-8")
        refresh()
        r = candidates(" ".join(sys.argv[1:]))
        print(f"確かさ {r['sure']}\n" + show(r))
