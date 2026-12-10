"""道具の直しを助ける部品（2026-12-10・GAS マネージャーの同じ仕掛けを Excel マネージャーに移した物）。

- inspect: 読む所（関数名・file.py:L10-L40）を並べて 1 回で取る（定義・呼び元・関連テスト）。py_inspect の中身。
- prefetch: 頼みの文に出た関数の定義・中で呼ぶ関数・当たる試験の 1 本を先に差し込む（excel_hooks から呼ぶ）。
- mark / since_ask: 頼みの印（.py_turns.jsonl）と、頼みからの秒数。
- review_note: 直した関数の呼び元を挙げる（公開の前の見直しの材料）。
- publish_now: 全部の試験を通してから公開する（止まったら公開しない）。publish_start / publish_note は前の裏の公開の名残り。
"""
import ast
import json
import os
import re
import subprocess
import sys
import tempfile
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
LOG = HERE / ".py_turns.jsonl"
BG = Path(tempfile.gettempdir()) / "excel_manager_publish_bg.json"
LIMIT = 3000          # 先回りの定義の上限
SAMPLE_LIMIT = 1200   # 当たる試験の 1 本の上限
MAX_DEF_LINES = 60


# ---- 頼みの印と秒数 ----
def sid() -> str:
    return (os.environ.get("CLAUDE_CODE_SESSION_ID") or "")[:8]


def mark(kind: str, log: Path = LOG, **extra) -> None:
    rec = {"ts": round(time.time(), 2), "kind": kind}
    if sid():
        rec["sid"] = sid()
    rec.update(extra)
    with open(log, "a", encoding="utf-8") as f:
        f.write(json.dumps(rec) + "\n")


def since_ask(log: Path = LOG, mine: str = None, now: float = None):
    """この会話の、終わりの印（done）の後の一番早い頼み（ask）からの秒数（無ければ None）。"""
    mine = sid() if mine is None else mine
    now = time.time() if now is None else now
    try:
        with open(log, "rb") as f:
            f.seek(0, 2)
            f.seek(max(0, f.tell() - 16384))
            tail = f.read().decode("utf-8", "ignore").splitlines()
    except OSError:
        return None
    start = None
    for ln in tail:
        try:
            r = json.loads(ln)
            if r.get("sid", "") != mine:
                continue
            if r.get("kind") == "done":
                start = None
            elif r.get("kind") == "ask" and start is None:
                start = float(r["ts"])
        except (ValueError, KeyError, TypeError, AttributeError):
            continue
    if start is None or (not mine and now - start > 600):   # 会話の印が無い古い形は 10 分以内だけ
        return None
    return max(0.0, now - start)


def took_text() -> str:
    s = None if "PYTEST_CURRENT_TEST" in os.environ else since_ask()
    return f"・頼みから {int(s)} 秒" if s is not None else ""


# ---- 定義を読む ----
def _defs(text: str):
    try:
        tree = ast.parse(text)
    except SyntaxError:
        return {}
    return {n.name: n for n in tree.body
            if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef))}


def _render(rel: str, lines: list, node, cap: int = MAX_DEF_LINES, short_doc: bool = True) -> str:
    s, e = node.lineno, getattr(node, "end_lineno", node.lineno)
    shown_e = min(e, s + cap - 1)
    skip = set()
    b0 = node.body[0] if getattr(node, "body", None) else None
    if short_doc and isinstance(b0, ast.Expr) and isinstance(getattr(b0, "value", None), ast.Constant) \
            and isinstance(b0.value.value, str):
        skip = set(range(b0.lineno + 1, getattr(b0, "end_lineno", b0.lineno) + 1))  # 説明文は 1 行目だけ
    body = "\n".join(f"L{i}: {lines[i - 1]}" for i in range(s, shown_e + 1) if i not in skip)
    more = f"\n... (続きは {rel}:L{shown_e + 1}-L{e})" if shown_e < e else ""
    return f"### {rel}:L{s}-L{e} ({node.name})\n{body}{more}"


def _files(root: Path):
    srcs, tests = [], []
    for p in sorted(root.glob("*.py")):
        (tests if p.name.startswith("test_") else srcs).append(p)
    return srcs, tests


def _read(p: Path) -> str:
    try:
        return p.read_text(encoding="utf-8-sig", errors="replace")
    except OSError:
        return ""


def _test_hits(tests, names):
    """names を使う試験 → [(試験ファイル, 本文, match, 塊)]"""
    out = []
    pat = re.compile(r"^def (test_\w+)", re.M)
    for tp in tests:
        ttext = _read(tp)
        if not any(n in ttext for n in names):
            continue
        for m in pat.finditer(ttext):
            nxt = pat.search(ttext, m.end())
            chunk = ttext[m.start(): nxt.start() if nxt else len(ttext)]
            if any(n in chunk for n in names):
                out.append((tp, ttext, m, chunk))
    return out


def _test_sample(samples, first_rel: str, first_name: str) -> str:
    """当たる試験の 1 本を中身ごと（試験を足す頼みで、試験ファイルを読みに行く往復を消す）。"""
    if not samples:
        return ""
    want = "test_" + re.sub(r"^vbam_", "", first_rel)
    cands = [s for s in samples if first_name in s[3]] or samples
    tp, ttext, m, chunk = min(cands, key=lambda s: (not s[0].name.startswith(want[:-3]), len(s[3])))
    lines = ttext.splitlines()
    start = ttext.count("\n", 0, m.start()) + 1
    body = chunk.rstrip().splitlines()
    end = start + len(body) - 1
    head = []
    for i, ln in enumerate(lines[:20], 1):
        if ln.startswith(("def ", "class ", "@")):
            break
        if ln.strip():
            head.append(f"L{i}: {ln if len(ln) <= 160 else ln[:160] + ' …'}")
    res = (f"### 当たる試験の 1 本（試験を足すならこの形で、この後ろに続ける）: {tp.name}:L{start}-L{end}"
           f"（全 {len(lines)} 行）\n")
    res += "".join(h + "\n" for h in head[:8])
    room = SAMPLE_LIMIT - len(res) - 60
    for k, ln in enumerate(body):
        row = f"L{start + k}: {ln}\n"
        if len(row) > room:
            res += f"... (続きは {tp.name}:L{start + k}-L{end})\n"
            break
        res += row
        room -= len(row)
    return res


def about_other_tool(prompt: str, root: Path = HERE) -> bool:
    """頼みがこの道具の物ではない（名指しの .py がここに無い・GAS の話）なら True。外れの中身を渡さない。"""
    named = re.findall(r"[\w.-]+\.py\b", prompt)
    if named and not any((root / Path(n).name).exists() for n in named):
        return True
    return bool(re.search(r"GAS|gas_", prompt)) and not re.search(r"Excel|エクセル|VBA|vba_|vbam_", prompt)


def prefetch(prompt: str, root: Path = HERE) -> str:
    """頼みの文に出た関数の定義・中で呼ぶ関数・関連テスト・当たる試験の 1 本（当たらなければ ""）。"""
    if not prompt or not root.is_dir() or about_other_tool(prompt, root):
        return ""
    # main・setup のようなよくある語で荷物を増やさない（_ を含むか 7 字以上の名前だけ）
    words = {w for w in re.findall(r"[A-Za-z_][A-Za-z0-9_]{3,}", prompt) if "_" in w or len(w) >= 7}
    if not words:
        return ""
    srcs, tests = _files(root)
    found = {}   # 名前 → (ファイル, 行, 定義)。同じ名前が複数のファイルにあれば頼みの文に出たファイルの物
    for p in srcs:
        text = _read(p)
        hit = [w for w in words if w in text]
        if not hit:
            continue
        defs = _defs(text)
        lines = text.splitlines()
        for w in hit:
            if w in defs and (w not in found or (p.name in prompt and found[w][0] not in prompt)):
                found[w] = (p.name, lines, defs)
    picked, seen = [], set()
    for w in sorted(found, key=prompt.find):          # 頼みの文で先に出た名前を先に
        if w in seen:
            continue
        seen.add(w)
        rel, lines, defs = found[w]
        node = defs[w]
        picked.append((rel, lines, node, MAX_DEF_LINES))
        if getattr(node, "end_lineno", node.lineno) - node.lineno <= 20:   # 薄い包みは中で呼ぶ関数を 1 段
            calls = []
            for c in ast.walk(node):
                if isinstance(c, ast.Call) and isinstance(c.func, ast.Name):
                    nm = c.func.id
                    if nm in defs and nm not in seen:
                        seen.add(nm)
                        calls.append(defs[nm])
            calls.sort(key=lambda d: getattr(d, "end_lineno", d.lineno) - d.lineno)
            picked.extend((rel, lines, d, 25) for d in calls)
    if not picked:
        return ""
    out = ("[先回り] 頼みの文に出た関数の定義（py_inspect と同じ中身）。"
           "直す前に、足りない所（呼び元・試験）は py_inspect で読む。\n")
    skipped = []
    for rel, lines, node, cap in picked:
        block = _render(rel, lines, node, cap) + "\n"
        if len(out) + len(block) > LIMIT:
            room = LIMIT - len(out) - 80          # 丸ごと落とさず、収まる所まで切って続きの番地を添える
            if room < 400:
                skipped.append(node.name)
                continue
            kept, used = [], 0
            for ln in block.splitlines():
                if used + len(ln) + 1 > room:
                    break
                kept.append(ln)
                used += len(ln) + 1
            m = re.match(r"L(\d+):", kept[-1]) if kept else None
            nxt = int(m.group(1)) + 1 if m else node.lineno
            block = "\n".join(kept) + f"\n... (続きは {rel}:L{nxt}-L{getattr(node, 'end_lineno', node.lineno)})\n"
        out += block
    if skipped:
        out += f"... (上限 {LIMIT} 字のため省略: {'・'.join(skipped)}。要るなら py_inspect で読む)\n"
    names = [n.name for _, _, n, _ in picked]
    hits = _test_hits(tests, names)
    if hits:
        out += "関連テスト: " + ", ".join(f"{h[0].name}:{h[2].group(1)}" for h in hits[:8]) + "\n"
    return out + _test_sample(hits, picked[0][0], picked[0][2].name)


# ---- py_inspect ----
def inspect(targets, root: Path = HERE, max_chars: int = 7500) -> str:
    """読む所を並べて 1 回で取る。targets: ["関数名", "Class.method", "file.py:L10-L40", "file.py:関数名"]"""
    if isinstance(targets, str):
        try:
            targets = json.loads(targets)
        except ValueError:
            targets = [t for t in re.split(r"[,\n]", targets) if t.strip()]
    srcs, tests = _files(root)
    secs = []
    for t in [str(t).strip() for t in targets if str(t).strip()]:
        m = re.match(r"^([\w.-]+\.py):L?(\d+)(?:-L?(\d+))?$", t)
        if m:
            p = root / m.group(1)
            lines = _read(p).splitlines()
            a = max(1, int(m.group(2)))
            b = min(len(lines), int(m.group(3) or a))
            secs.append(f"## {m.group(1)}:L{a}-L{b}（全 {len(lines)} 行）\n"
                        + "\n".join(f"L{i}: {lines[i - 1]}" for i in range(a, b + 1)))
            continue
        fname, _, name = t.rpartition(":") if ":" in t else ("", "", t)
        cls, _, meth = name.rpartition(".")
        hit = None
        for p in ([root / fname] if fname else srcs + tests):
            text = _read(p)
            defs = _defs(text)
            node = defs.get(cls or meth)
            if node is not None and cls:
                node = next((n for n in node.body if getattr(n, "name", None) == meth), None)
            if node is not None:
                hit = (p, text, node)
                break
        if not hit:
            secs.append(f"## {t}\n（見つかりません。file.py:L10-L40 の形でも読めます）")
            continue
        p, text, node = hit
        lines = text.splitlines()
        sec = _render(p.name, lines, node, cap=160, short_doc=False)
        callers = []
        pat = re.compile(r"\b" + re.escape(meth) + r"\(")
        for q in srcs:
            for i, ln in enumerate(_read(q).splitlines(), 1):
                if pat.search(ln) and not ln.lstrip().startswith(("def ", "#")) and not (q == p and i == node.lineno):
                    callers.append(f"{q.name}:L{i}: {ln.strip()[:140]}")
        if callers:
            sec += "\n呼び元: \n" + "\n".join(callers[:10]) + (f"\n…ほか {len(callers) - 10} か所" if len(callers) > 10 else "")
        th = _test_hits(tests, [meth])
        if th:
            sec += "\n関連テスト: " + ", ".join(f"{h[0].name}:{h[2].group(1)}" for h in th[:8])
        secs.append(sec)
    out, total = [], 0
    for s in secs:
        if total + len(s) > max_chars:
            out.append(f"... (上限 {max_chars} 字。残りは max_chars を上げて読む)")
            break
        out.append(s)
        total += len(s)
    return "\n\n".join(out)


# ---- 裏の公開 ----
def _git_top(root: Path):
    try:
        r = subprocess.run(["git", "-C", str(root), "rev-parse", "--show-toplevel"], capture_output=True,
                           text=True, encoding="utf-8", errors="replace", timeout=10)
        return r.stdout.strip() if r.returncode == 0 and r.stdout.strip() else None
    except (OSError, subprocess.SubprocessError):
        return None


def publish_steps(msg: str, files, root: Path = HERE):
    """公開の手順（コマンドの並び）。手元の写し（publish_all がある）→ 同期＋公開、git の作業コピー → commit＋push。"""
    lines = [ln.rstrip() for ln in msg.strip().splitlines()]
    title, body = lines[0].strip(), "\n".join(lines[1:]).strip()
    tail = ["-m", body] if body else []
    local = root.parent / "publish" / "publish_all.py"
    if local.exists() and (root / "sync_tools.py").exists():
        return [[sys.executable, str(root / "sync_tools.py"), "--from", "proj"],
                [sys.executable, str(local), "-m", title] + tail]
    top = _git_top(root)
    if top:
        paths = [str((root / f).resolve()) for f in files if f]
        return [["git", "-C", top, "add", "--"] + paths if paths else ["git", "-C", top, "add", "-u"],
                ["git", "-C", top, "commit", "-q", "-m", title] + tail,
                ["git", "-C", top, "push", "-q"]]
    return None


def publish_start(msg: str, files, root: Path = HERE) -> str:
    steps = publish_steps(msg, files, root)
    if not steps:
        return "[公開せず] この道具のフォルダは git の作業コピーではないので、公開の手がありません。"
    BG.write_text(json.dumps({"title": msg.strip().splitlines()[0], "running": True, "ts": time.time()},
                             ensure_ascii=False), encoding="utf-8")
    flags = 0
    if os.name == "nt":
        flags = subprocess.CREATE_NEW_PROCESS_GROUP | getattr(subprocess, "CREATE_NO_WINDOW", 0)
    subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--run", json.dumps(steps)],
                     cwd=str(root), stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                     stderr=subprocess.DEVNULL, creationflags=flags)
    return "[OK] 公開は裏で送っています（止まったら次の返事で知らせる）"


def review_note(res: str, root: Path = HERE) -> str:
    """直した関数と、その呼び元の行を挙げる。公開の前に AI が「この直しで呼び元が困らないか」を見直す材料（2026-12-10）。"""
    names = []
    for m in re.finditer(r"^- (\S+\.py): ([\d, \-]+) 行目", res, re.M):
        try:
            tree = ast.parse((root / m.group(1)).read_text(encoding="utf-8-sig"))
        except (OSError, SyntaxError, ValueError):
            continue
        hit = set()
        for part in m.group(2).split(","):
            a, _, b = part.strip().partition("-")
            if a.isdigit():
                hit.update(range(int(a), int(b or a) + 1))
        for n in ast.walk(tree):
            if (isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef)) and not n.name.startswith("test_")
                    and any(n.lineno <= x <= (n.end_lineno or n.lineno) for x in hit)
                    and (n.name, m.group(1)) not in names):
                names.append((n.name, m.group(1)))
    if not names:
        return ""
    pats = [re.compile(rf"\b{re.escape(nm)}\(") for nm, _ in names]
    calls = []
    for p in sorted(root.glob("*.py")):
        try:
            text = p.read_text(encoding="utf-8-sig", errors="replace")
        except OSError:
            continue
        for i, ln in enumerate(text.splitlines(), 1):
            s = ln.strip()
            if not s.startswith(("def ", "async def ", "#")) and any(rx.search(ln) for rx in pats):
                calls.append(f"{p.name}:L{i} {s[:80]}")
    head = "・".join(f"{nm}（{f}）" for nm, f in names[:8])
    if not calls:
        return f"\n[見直し] 直した関数: {head}。ほかの所からの呼び元は見つかりませんでした。"
    more = f"\n  …ほか {len(calls) - 12} 件（py_inspect で読める）" if len(calls) > 12 else ""
    return (f"\n[見直し] 直した関数: {head}。呼び元 {len(calls)} 件。この直しで呼び元が困らないか確かめる:\n  "
            + "\n  ".join(calls[:12]) + more)


def publish_now(msg: str, files, root: Path = HERE, timeout: int = 600) -> str:
    """公開の手順をその場で順に撃つ（手元の写しは同期と両側の全部の試験→公開）。
    どこかで止まったらそこでやめ、公開はしない（2026-12-10 速さより質）。"""
    steps = publish_steps(msg, files, root)
    if not steps:
        return "[公開せず] この道具のフォルダは git の作業コピーではないので、公開の手がありません。"
    t0, tail = time.time(), []
    for cmd in steps:
        step = " ".join(Path(c).name if os.sep in c else c for c in cmd[:3])
        try:
            r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace",
                               timeout=timeout, cwd=str(root))
        except (OSError, subprocess.SubprocessError) as e:
            return f"[NG] 公開が止まりました（{step}）。公開していません: {e}"
        tail = (r.stdout + r.stderr).strip().splitlines()
        if r.returncode != 0:
            return f"[NG] 公開が止まりました（{step}）。公開していません:\n" + "\n".join(tail[-12:])
    return f"[OK] 全部の試験を通して公開しました（{time.time() - t0:.0f} 秒）:\n" + "\n".join(tail[-4:])


def publish_note(path: Path = BG) -> str:
    """前の裏の公開が止まっていたら、1 度だけ知らせる文（無ければ ""）。"""
    try:
        rec = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return ""
    if rec.get("running") or rec.get("rc", 0) == 0 or rec.get("shown"):
        return ""
    rec["shown"] = True
    path.write_text(json.dumps(rec, ensure_ascii=False), encoding="utf-8")
    return (f"\n[注] 前の公開「{rec.get('title', '')}」が止まりました（{rec.get('step', '')}）:\n"
            + "\n".join(rec.get("tail", [])[-8:]))


def _run(steps) -> int:
    rec = json.loads(BG.read_text(encoding="utf-8")) if BG.exists() else {}
    rec.update(running=False, rc=0)
    for cmd in steps:
        r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8", errors="replace")
        if r.returncode != 0:
            rec.update(rc=r.returncode, step=" ".join(Path(c).name if os.sep in c else c for c in cmd[:3]),
                       tail=(r.stdout + r.stderr).strip().splitlines()[-12:])
            break
        rec["tail"] = (r.stdout + r.stderr).strip().splitlines()[-4:]
    BG.write_text(json.dumps(rec, ensure_ascii=False), encoding="utf-8")
    return rec["rc"]


if __name__ == "__main__":
    if sys.argv[1:2] == ["--run"]:
        sys.exit(_run(json.loads(sys.argv[2])))
