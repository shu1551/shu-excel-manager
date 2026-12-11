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
CI = Path(tempfile.gettempdir()) / "excel_manager_ci_bg.json"   # push した版の CI の結果（裏の見張りが書く）
LIMIT = 3000          # 先回りの定義の上限
SAMPLE_LIMIT = 1200   # 当たる試験の 1 本の上限
MAX_DEF_LINES = 60
INSPECT_CHARS = 16000  # py_inspect の返事の既定の字数（7500 では途中で切れて読み足しになった・2026-12-11）
RANGE_CHARS = 30000    # 行の範囲を名指しされたら、ここまでは切らずに返す
WHOLE_DEF = 30         # 探して当たった関数がこの行数までなら丸ごと返す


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


def _regex(target: str):
    """「/正規表現/」（後ろに i で大文字小文字を問わない）なら compile して返す。その形でなければ None。"""
    m = re.fullmatch(r"/(.+)/(i?)", target)
    if not m:
        return None
    flags = re.IGNORECASE if m.group(2) else 0
    try:
        return re.compile(m.group(1), flags)
    except re.error:
        return re.compile(re.escape(m.group(1)), flags)


def _search(rx, pool, budget: int):
    """コードを探して、当たりを「どの関数の中か」ごとに前後の行つきで返す（探してから読み直す往復を消す・2026-12-11）。

    短い関数は丸ごと出し、budget の字数に入らない当たりは番地だけ並べる。
    返すのは (当たった行の数, 文)。当たった行は「L12>」、前後の行は「L12:」。
    """
    import py_symbols
    total, used, blocks, rest = 0, 0, [], []
    for p in pool:
        text = _read(p)
        lines = text.splitlines()
        hits = [i for i, ln in enumerate(lines, 1) if rx.search(ln)]
        if not hits:
            continue
        total += len(hits)
        try:
            defs = py_symbols.all_defs(ast.parse(text))
        except SyntaxError:
            defs = []
        groups = {}  # 関数の始まりの行（関数の外は 0）→ (関数, 当たった行)
        for h in hits:
            owner = None
            for d in defs:  # 上から順なので、後で当たるほど内側
                if d.start <= h <= d.end:
                    owner = d
            groups.setdefault(owner.start if owner else 0, (owner, []))[1].append(h)
        for owner, found in groups.values():
            lo, hi = (owner.start, owner.end) if owner else (1, len(lines))
            if owner and hi - lo < WHOLE_DEF:
                spans = [(lo, hi)]
            else:
                spans = []
                for h in found:
                    s, e = max(lo, h - 2), min(hi, h + 2)
                    if spans and s <= spans[-1][1] + 1:
                        spans[-1] = (spans[-1][0], e)
                    else:
                        spans.append((s, e))
            mark_lines = set(found)
            where = f" — {owner.qual}（L{lo}-L{hi}）" if owner else ""
            block = f"### {p.name}{where}\n" + "\n---\n".join(
                "\n".join(f"L{n}{'>' if n in mark_lines else ':'} {lines[n - 1][:200]}" for n in range(s, e + 1))
                for s, e in spans)
            if used + len(block) > budget:
                if blocks:
                    rest.extend(f"{p.name}:L{h}" + (f"（{owner.qual}）" if owner else "") for h in found)
                    continue
                block = block[:budget].rsplit("\n", 1)[0] + "\n…（字数の上限。続きは行の範囲で読めます）"
            blocks.append(block)
            used += len(block) + 1
    if rest:
        more = f" ほか {len(rest) - 30} 件" if len(rest) > 30 else ""
        blocks.append("字数に入らなかった当たり: " + "、".join(rest[:30]) + more)
    return total, "\n".join(blocks)


# ---- py_inspect ----
def inspect(targets, root: Path = HERE, max_chars: int = INSPECT_CHARS) -> str:
    """読む所を並べて 1 回で取る。targets: ["関数名", "Class.method", "モジュール.関数名", "file.py:L10-L40",
    "file.py:関数名", "/正規表現/"]。定義の無い語はコードを探して返す。"""
    if isinstance(targets, str) and _regex(targets.strip()):
        targets = [targets]
    elif isinstance(targets, str):
        try:
            parsed = json.loads(targets)
            targets = parsed if isinstance(parsed, list) else [parsed]   # "123" や '"名前"' は 1 件
        except ValueError:
            targets = [t for t in re.split(r"[,\n]", targets) if t.strip()]
    srcs, tests = _files(root)
    secs = []
    tl = [str(t).strip() for t in targets if str(t).strip()]
    per = max(600, max_chars // max(1, len(tl)))
    asked = 0  # 名指しされた行の範囲の字数（既定の上限では切らない。切ると読み足しになる）
    for t in tl:
        rx = _regex(t)
        if rx is not None:
            n_hit, found = _search(rx, srcs + tests, per)
            secs.append(f"## 検索: {t}（{n_hit} 件）\n{found}".rstrip())
            continue
        p_ol = (root / t).resolve() if t.endswith(".py") and ":" not in t else None
        if p_ol is not None and p_ol.is_file() and root.resolve() in p_ol.parents:
            # ファイル名だけ → 見取り図（クラス・関数と行の範囲。Serena の get_symbols_overview に学んだ・2026-12-10）
            import py_symbols
            secs.append(py_symbols.outline(_read(p_ol), t, max_chars=max(600, max_chars // len(tl))))
            continue
        m = re.match(r"^([\w.-]+\.py):L?(\d+)(?:-L?(\d+))?$", t)
        if m:
            p = root / m.group(1)
            if not p.is_file():
                secs.append(f"## {t}\n（ファイルがありません: {m.group(1)}）")
                continue
            lines = _read(p).splitlines()
            a = max(1, int(m.group(2)))
            b = min(len(lines), int(m.group(3) or a))
            if a > b:
                secs.append(f"## {t}\n（その行はありません: {m.group(1)} は全 {len(lines)} 行）")
                continue
            secs.append(f"## {m.group(1)}:L{a}-L{b}（全 {len(lines)} 行）\n"
                        + "\n".join(f"L{i}: {lines[i - 1]}" for i in range(a, b + 1)))
            if m.group(3):
                asked += len(secs[-1])
            continue
        fname, _, name = t.rpartition(":") if ":" in t else ("", "", t)
        head, _, tail = name.partition(".")
        if not fname and tail and (root / f"{head}.py").is_file():
            fname, name = f"{head}.py", tail
        if fname and not (root / fname).is_file():
            # 黙ってほかのファイルを探すと、名前の間違いに気づかないまま別の中身を直す
            secs.append(f"## {t}\n（ファイルがありません: {fname}）")
            continue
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
            # 定義の無い語は、そのまま本文を探して返す（「見つかりません」だけ返すと Grep で探し直しになる）
            pool = [root / fname] if fname else srcs + tests
            n_hit, found = _search(re.compile(re.escape(name), re.IGNORECASE), pool, per)
            if not n_hit and re.search(r"[|*+?\[\]()^$\\]", name):
                n_hit, found = _search(_regex(f"/{name}/"), pool, per)
            secs.append(f"## {t}\n（定義なし。本文を探しました: {n_hit} 件）\n{found}".rstrip())
            continue
        p, text, node = hit
        lines = text.splitlines()
        sec = _render(p.name, lines, node, cap=max(160, (per - 400) // 50), short_doc=False)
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
    if max_chars == INSPECT_CHARS:
        max_chars = max(max_chars, min(RANGE_CHARS, asked + 2000))
    out, total = [], 0
    for s in secs:
        if total + len(s) > max_chars:
            part = s[:max(0, max_chars - total)].rsplit("\n", 1)[0]   # 丸ごと落とさず、入る所まで出す
            if part:
                out.append(part)
            out.append(f"... (上限 {max_chars} 字。残りは行の範囲で読むか max_chars を上げる)")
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
        # 試験は公開の写し（make_public）が写した先で回すので、同期の側では回さない（同じ試験の二度手間・2026-12-11）。
        # push は裏で送る（失敗は次の py の道具の返事の [注] で知らせる）
        return [[sys.executable, str(root / "sync_tools.py"), "--no-test", "--from", "proj"],
                [sys.executable, str(local), "--bg-push", "-m", title] + tail]
    top = _git_top(root)
    if top:
        paths = [str((root / f).resolve()) for f in files if f]
        return [["git", "-C", top, "add", "--"] + paths if paths else ["git", "-C", top, "add", "-u"],
                ["git", "-C", top, "commit", "-q", "-m", title] + tail,
                ["git", "-C", top, "push", "-q"],
                ["git", "-C", top, "log", "-1", f"--format=push 先: {top} @ %H"]]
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


def push_start(repo: str, title: str) -> None:
    """commit 済みの repo を裏で push する。結末は BG に残り、失敗なら publish_note が 1 度知らせる（2026-12-11）。"""
    BG.write_text(json.dumps({"title": title, "running": True, "ts": time.time()}, ensure_ascii=False),
                  encoding="utf-8")
    flags = 0
    if os.name == "nt":
        flags = subprocess.CREATE_NEW_PROCESS_GROUP | getattr(subprocess, "CREATE_NO_WINDOW", 0)
    subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--run",
                      json.dumps([["git", "-C", repo, "push", "-q"]])],
                     cwd=repo, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                     stderr=subprocess.DEVNULL, creationflags=flags)


def review_note(res: str, root: Path = HERE) -> str:
    """直した関数と、その呼び元の行を挙げる。公開の前に AI が「この直しで呼び元が困らないか」を見直す材料（2026-12-10）。

    呼び元は ast で引く（同じ名前の別物や文字列の中の名前と分け、どの関数の中かも添える）。中身は py_symbols.review_note（GAS マネージャーと共通）。
    """
    import py_symbols
    return py_symbols.review_note(res, root)


def publish_now(msg: str, files, root: Path = HERE, timeout: int = 600) -> str:
    """公開の手順をその場で順に撃つ（手元の写しは同期→公開の写しで試験→commit。push は裏で送る）。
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
    m = re.search(r"push 先: (.+?) @ ([0-9a-f]{40})", "\n".join(tail))
    ci = ("\nCI は裏で見張っています（前で待たずに報告する。落ちたら次の py_fix の返事に [注] が出る）。"
          if m and start_ci_watch(m.group(1).strip(), m.group(2)) else "")
    shown = [ln for ln in tail if not ln.startswith("push 先:")][-4:]
    return f"[OK] 全部の試験を通して公開しました（{time.time() - t0:.0f} 秒）:\n" + "\n".join(shown) + ci


def start_ci_watch(repo, sha: str, path: Path = CI) -> bool:
    """push した版の CI（GitHub Actions）を裏で見張る（前で待たない・2026-12-10 GAS マネージャーと同じ形）。
    gh が無い・リポに CI の設定が無い・試験の中なら見張らず False。"""
    import shutil
    repo = Path(repo)
    if (not sha or "PYTEST_CURRENT_TEST" in os.environ or not shutil.which("gh")
            or not (repo / ".github" / "workflows").is_dir()):
        return False
    flags = 0
    if os.name == "nt":
        flags = subprocess.CREATE_NEW_PROCESS_GROUP | getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        subprocess.Popen([sys.executable, str(Path(__file__).resolve()), "--watch-ci", str(repo), sha, str(path)],
                         cwd=str(repo), stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                         stderr=subprocess.DEVNULL, creationflags=flags)
        return True
    except OSError:
        return False


def _watch_ci(repo: str, sha: str, path: str) -> int:
    """裏の見張りの本体: sha の CI の実行を探して終わるまで待ち、結果（落ちた試験の行）を path に書く。"""
    kw = dict(capture_output=True, text=True, encoding="utf-8", errors="replace", cwd=repo,
              creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))

    def put(d):
        Path(path).write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")

    d = {"sha": sha[:7], "ci": None}
    put(d)
    rid = ""
    for _ in range(40):
        rid = (subprocess.run(["gh", "run", "list", "--commit", sha, "-L", "1", "--json", "databaseId",
                               "-q", ".[0].databaseId"], **kw).stdout or "").strip()
        if rid:
            break
        time.sleep(3)
    if not rid:
        d["ci"] = "none"
    else:
        d["run"] = rid
        w = subprocess.run(["gh", "run", "watch", rid, "--exit-status"], **kw)
        d["ci"] = "success" if w.returncode == 0 else "failure"
        if w.returncode:
            lg = subprocess.run(["gh", "run", "view", rid, "--log-failed"], **kw).stdout or ""
            d["tail"] = [x.split("Z ", 1)[-1].strip() for x in lg.splitlines()
                         if "FAILED " in x or " failed" in x][:8]
    put(d)
    return 0


def ci_note(path: Path = CI) -> str:
    """裏で見張った CI が落ちていたら [注] の一言（通った・まだ走っている・試験の中なら ""）。"""
    if path == CI and "PYTEST_CURRENT_TEST" in os.environ:
        return ""
    try:
        d = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return ""
    if not isinstance(d, dict) or d.get("ci") != "failure":
        return ""
    tail = " / ".join(str(x) for x in (d.get("tail") or [])[:6])
    return (f"\n[注] {d.get('sha', '')} の CI（GitHub Actions）が落ちています: {tail}。"
            f"gh run view {d.get('run', '')} --log-failed で読んで直し、公開し直してください。")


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
    if sys.argv[1:2] == ["--watch-ci"]:
        sys.exit(_watch_ci(*sys.argv[2:5]))
