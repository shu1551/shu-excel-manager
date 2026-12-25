"""道具の直しを助ける部品（2026-12-10・GAS マネージャーの同じ仕掛けを Excel マネージャーに移した物）。

- inspect: 読む所（関数名・file.py:L10-L40）を並べて 1 回で取る（定義・呼び元・関連テスト）。py_inspect の中身。
- prefetch: 頼みの文に出た関数の定義・中で呼ぶ関数・当たる試験の 1 本を先に差し込む（excel_hooks から呼ぶ）。
  関数の名前が出ない頼み（「子の窓が閉じないのを直して」）には、直す所の候補を出す（py_locate・2026-12-24）。
- keep_pending / take_pending: 外れた物だけ送り直す（写し違いを合わせる loose_match・実物を返す near_text は py_symbols）。
- log_fixed / fix_stats: 直しの結末と秒を残し、stats --fix で遅い所を見る。
- mark / since_ask: 頼みの印（.py_turns.jsonl）と、頼みからの秒数。
- review_note: 直した関数の呼び元を挙げる（公開の前の見直しの材料）。
- publish_now: 全部の試験を通してから公開する（止まったら公開しない）。publish_start / publish_note は前の裏の公開の名残り。
- look / fix: MCP の窓口 py_inspect / py_fix の中身（サーバーは受け渡しだけ＝ここの直しは、起こし直さずに効く）。
- Hand: 道具を手で読んだ・直したときの後半（py_hand）に貸す手。
"""
import ast
import contextlib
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
LIMIT = 8000          # 先回りの定義の上限（フックが足せるのは 1 万字まで。3000 では名指しの関数が切れ、読み直しになった）
GUESS_LIMIT = 8400    # 名前の出ない頼みで、候補と定義をまとめて差し込む上限
SAMPLE_LIMIT = 1200   # 当たる試験の 1 本の上限
MAX_DEF_LINES = 160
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


def log_fixed(res: str, info: dict, sec: float, root) -> None:
    """py_fix の結末を 1 行残す（通ったか・外れた理由・秒・直した関数）。本物の道具のフォルダのときだけで、試験の中では残さない。"""
    if "PYTEST_CURRENT_TEST" in os.environ or root is None or Path(root).resolve() != HERE:
        return
    keep = {k: info[k] for k in ("why", "undo", "n", "redo", "loose", "files", "fns", "tests", "tsec") if info.get(k)}
    try:
        mark("fixed", ok=res.startswith("[OK]") and "why" not in keep, sec=round(sec, 1), **keep)
    except OSError:
        pass


def took_text() -> str:
    s = None if "PYTEST_CURRENT_TEST" in os.environ else since_ask()
    return f"・頼みから {int(s)} 秒" if s is not None else ""


# ---- 定義を読む ----
def _defs(text: str):
    import py_symbols
    tree = py_symbols.tree_of(text)          # 同じ本文は 1 度だけ読む
    return {n.name: n for n in tree.body
            if isinstance(n, (ast.FunctionDef, ast.AsyncFunctionDef, ast.ClassDef))} if tree is not None else {}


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


_READ_MEM: dict = {}


def _read(p: Path) -> str:
    try:
        st = p.stat()
    except OSError:
        return ""
    sig = (st.st_mtime_ns, st.st_size)
    hit = _READ_MEM.get(p)
    if hit and hit[0] == sig:
        return hit[1]
    try:
        text = p.read_text(encoding="utf-8-sig", errors="replace")
    except OSError:
        return ""
    if len(_READ_MEM) >= 256:
        _READ_MEM.clear()
    _READ_MEM[p] = (sig, text)
    return text


# 道具のフォルダの外で読んでよい物（同じ作業の文書・コード）と、名前で断る物（鍵の類）
_DOC_EXT = {".py", ".md", ".txt", ".json", ".js", ".gs", ".html", ".css", ".bas", ".cls", ".frm", ".vba", ".ps1", ".bat",
            ".yml", ".yaml", ".toml", ".ini", ".csv", ".tsv"}
_SECRET = re.compile(r"credential|secret|token|passw|\.env|合言葉", re.I)


def _file_of(spec: str, root: Path):
    """名指しのファイル。道具のフォルダの中の物か、同じ作業のフォルダ（.git・.claude・CLAUDE.md のある所）の文書・コード。無ければ None。

    手で読まれた 681 回のうち 93 回は、手引き・公開の台本・試しの台本など外の物も一緒に読むためだった（2026-12-25）。
    """
    top = Path(root).resolve()
    base = next((q for q in [top, *list(top.parents)[:4]]
                 if any((q / n).exists() for n in (".git", ".claude", "CLAUDE.md"))), top)
    for p in ([Path(spec)] if Path(spec).is_absolute() else [top / spec, top.parent / spec, base / spec]):
        try:
            p = p.resolve()
            if p.is_file() and (top in p.parents or (base in p.parents and p.suffix.lower() in _DOC_EXT
                                                     and not _SECRET.search(p.name))):
                return p
        except (OSError, ValueError):
            continue
    return None


def _read_any(p: Path) -> str:
    """文書・コードの本文（UTF-8 で読めなければ CP932＝.bas など）。"""
    try:
        raw = p.read_bytes()
    except OSError:
        return ""
    for enc in ("utf-8-sig", "cp932"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")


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


# 道具の話と分かる語・直す頼みの言い方・アプリが差し込む知らせ（ほかの会話の報告など。人の頼みではない）
_TOOL_TALK = re.compile(r"道具|ツール|コマンド|エクセル ?マネージャー|Excel ?マネージャー|(?:エクセル|Excel) ?ドック|ターボ|HTML ?フォーム|"
                        r"先撃ち|先回り|レントゲン|フック|MCP|py_|\.py\b|vbam|関数|試験|pytest|公開の写し", re.I)
_FIX_TALK = re.compile(r"直|修正|不具合|バグ|おかし|動かな|動かず|落ち|壊|止ま|遅|速く|早く|足し|追加|増や|変え|改|できるよう|出来るよう|"
                       r"出な|消え|ずれ|違う|違って|エラー|対応|見直|鍛え|減ら|なくし|無くし|やめ|待たされ|反応し|効かな|残っ|閉じな|開かな")
# コマンドの名前だけが出た頼み（「tidy で直して」は道具を使う話・「tidy で列幅がおかしい」「tidy を速くして」は道具を直す話）
_TROUBLE = re.compile(r"おかし|不具合|バグ|エラー|落ち|壊|止ま|遅|速く|早く|ない|なく|消え|ずれ|違|残っ|待たされ|足し|追加|増や|減ら|改")
_USE_TALK = re.compile(r"聞かせて|教えて|とは|説明して|使い方|どういう")      # 道具の話でも、直す頼みではない言い方
_APP_NOTE = re.compile(r"<(?:side-sessions-event|task-notification|ci-monitor-event|agent-message|teammate-message)\b"
                       r"|\[SYSTEM NOTIFICATION|quoted child output")
DEV_SEC = 45 * 60             # この会話で道具を触ってから、この長さは「道具の話の続き」と見る


def in_tool_work(log: Path = LOG, now: float = None) -> bool:
    """この会話で、さっきまで道具の .py を読むか直すかしていたか。"""
    now, mine = time.time() if now is None else now, sid()
    if not mine:
        return False
    return any(r.get("sid") == mine and r.get("kind") in ("inspect", "fix", "read", "hand") and now - float(r["ts"]) < DEV_SEC
               for r in read_marks(log, 1, tail=65536))


def guess(prompt: str, root: Path = HERE, log: Path = LOG, talk: str = "") -> str:
    """関数の名前が出ない「直して」の頼みに、直す所の候補を出す（道具の話でない・見当が付かないなら ""）。talk は会話の記録。"""
    if len(prompt) > 600 or not _FIX_TALK.search(prompt) or _USE_TALK.search(prompt):
        return ""
    import py_locate as loc
    if not (_TOOL_TALK.search(prompt) or (_TROUBLE.search(prompt) and loc.names_command(prompt, root)) or in_tool_work(log)):
        return ""
    return loc.guess(prompt, root, GUESS_LIMIT, talk)


def prefetch(prompt: str, root: Path = HERE, talk: str = "") -> str:
    """頼みの文に出た関数の定義・中で呼ぶ関数・関連テスト・当たる試験の 1 本。名前が出なければ直す所の候補（どちらも無ければ ""）。"""
    if not prompt or not root.is_dir() or about_other_tool(prompt, root) or _APP_NOTE.search(prompt):
        return ""
    got = _named(prompt, root) or guess(prompt, root, talk=talk)
    if got or (len(prompt) <= 600 and _FIX_TALK.search(prompt) and _TOOL_TALK.search(prompt) and not _USE_TALK.search(prompt)):
        import py_hand
        got = py_hand.plan_line(read_marks(LOG, 14, 400_000)) + ("\n" + got if got else "")
    return got


def _named(prompt: str, root: Path) -> str:
    """頼みの文に名前が出た関数の定義など。"""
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
           "足りない所があれば、全部並べて py_inspect 1 回。足りていれば読まずに py_fix。\n")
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
    rel, lines, node, _ = picked[0]                   # 頼みの名指しの関数を、本当に使っている試験を先に
    sure = set(_who_uses(root / rel, "\n".join(lines) + "\n", node, root, srcs, tests)[1])
    hits = [h for h in hits if f"{h[0].name}:{h[2].group(1)}" in sure] or hits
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


def _fast_defs(p: Path, text: str) -> list:
    """検索で当たった行の持ち主（関数）を引く。索引に今の版があれば大きなファイルを ast にし直さない。"""
    import types
    import py_symbols
    if p.suffix.lower() == ".py":
        try:
            import py_hand
            st = p.stat()
            ent = py_hand.index(p.parent, [], budget=0).get(p.name)
            if ent and ent.get("sig") == [st.st_mtime_ns, st.st_size]:
                return [types.SimpleNamespace(start=x[0], end=x[1], qual=x[2]) for x in ent["defs"]]
        except Exception:
            pass
    return py_symbols.code_defs(p.name, text)


def _search(rx, pool, budget: int):
    """コードを探して、当たりを「どの関数の中か」ごとに前後の行つきで返す（探してから読み直す往復を消す・2026-12-11）。

    短い関数は丸ごと出し、budget の字数に入らない当たりは番地だけ並べる。
    返すのは (当たった行の数, 文)。当たった行は「L12>」、前後の行は「L12:」。
    """
    import py_symbols
    fast_rx = None if re.search(r"\\[AZ]|\(\?", rx.pattern) else re.compile(rx.pattern, rx.flags | re.MULTILINE)
    got = []
    for p in pool:
        text = _read(p)
        if not text or (fast_rx is not None and not fast_rx.search(text)):
            continue
        lines = text.splitlines()
        hits = [i for i, ln in enumerate(lines, 1) if rx.search(ln)]
        if hits:
            got.append((p, text, lines, hits))
    total, used, blocks, rest = sum(len(hits) for *_, hits in got), 0, [], []
    if total > py_symbols.MANY_HITS:
        return total, py_symbols.hit_lines([(p.name, text, lines, hits) for p, text, lines, hits in got], total, budget)
    for p, text, lines, hits in got:
        # 文字列の中の JS・VBA の関数も持ち主に数える（_JS という定数の中、では読み直しになる・2026-12-25）
        defs = _fast_defs(p, text)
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


# ---- 外れた物だけ送り直す（2026-12-24） ----
PENDING_SEC = 3600            # 外れた頼みを覚えておく長さ


def keep_pending(path: Path, edits: list) -> None:
    """書かずに返した頼みを覚えておく（外れた物だけ {"redo": 番号, …} で送り直せるように）。"""
    try:
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps({"ts": time.time(), "edits": edits}, ensure_ascii=False), encoding="utf-8")
    except (OSError, TypeError, ValueError):
        pass


def take_pending(path: Path, edits: list):
    """{"redo": 番号, …} が混ざっていれば、覚えておいた頼みのその番号だけを差し替えた並びを返す → (並び, 使えない理由)。

    直す所（old など）と直した文（new など）の片方だけを書けば、もう片方は前のまま。両方なら丸ごと差し替え（file は省ける）。
    {"redo": 番号, "drop": true} はその 1 本をやめる。redo の無い物は後ろに足す。
    """
    import py_symbols
    if not any(isinstance(e, dict) and e.get("redo") for e in edits):
        return edits, ""
    try:
        d = json.loads(path.read_text(encoding="utf-8"))
        base = list(d["edits"])
        if time.time() - float(d["ts"]) > PENDING_SEC:
            raise ValueError
    except (OSError, ValueError, KeyError, TypeError):
        return edits, "redo で直せる前の頼みがありません（書いた後か、時間が経った）。全部を送ってください"
    extra = []
    for e in edits:
        k = e.get("redo") if isinstance(e, dict) else None
        if not k:
            extra.append(e)
            continue
        try:
            k = int(k)
            old = base[k - 1] if k >= 1 else None
        except (TypeError, ValueError, IndexError):
            old = None
        if not isinstance(old, dict):
            return edits, f"redo の {e.get('redo')} 本目は、前の頼み（{len(base)} 本）にありません"
        if e.get("drop"):
            base[k - 1] = None
            continue
        base[k - 1] = py_symbols.merge_redo(old, {x: v for x, v in e.items() if x != "redo"})
    return [e for e in base if e is not None] + extra, ""


# ---- py_inspect ----
def _head_of(body: str, at: int):
    """def 名前( の次の位置 → (引数の並び, 説明の 1 行目)。"""
    depth, k = 1, at
    while k < len(body) and depth:
        depth += {"(": 1, "[": 1, "{": 1, ")": -1, "]": -1, "}": -1}.get(body[k], 0)
        k += 1
    m = re.match(r"[^\n]*:\s*\n[ \t]+[rRfF]*[\"']{3}([^\n]*)", body[k:k + 400])
    return " ".join(body[at:k - 1].split()), (m.group(1).strip().strip("\"'").strip()[:60] if m else "")


def _head_rx(name: str):
    """行の頭（字下げは問わない）の def・class。これが無いファイルは ast にするまでもない。"""
    return re.compile(rf"^[ \t]*(?:async[ \t]+)?(?:def|class)[ \t]+{re.escape(name)}\b", re.M)


def _find(name: str, pool: list):
    """名前の定義を探す → (ファイル, 本文, ast の節か py_symbols.Inner)。無ければ None。

    直下の def・クラスのメソッド → 名前だけで 1 つに決まる中の def → 文字列の中の JS・VBA の関数、の順。
    """
    import py_symbols
    cls, _, last = name.rpartition(".")
    rx, nested = _head_rx(last), None
    for p in pool:
        text = _read(p)
        if not rx.search(text):
            continue
        node = _defs(text).get(cls or last)
        if node is not None and cls:
            node = next((n for n in getattr(node, "body", []) if getattr(n, "name", None) == last), None)
        if node is not None:
            return p, text, node
        try:
            nested = nested or (p, text, py_symbols.find_def(py_symbols.tree_of(text), name).node)
        except (py_symbols.SymbolEditError, AttributeError, TypeError):
            continue
    if nested or cls:
        return nested
    for p in pool:
        text = _read(p)
        if last in text:
            d = next((d for d in py_symbols.inner_defs(text) if d.qual == last), None)
            if d is not None:
                return p, text, d
    return None


def _inner_section(p: Path, text: str, d, srcs: list, tests: list, per: int) -> str:
    """文字列の中の JS・VBA の関数 1 つ: 本文・使っている所・中で呼ぶ同じファイルの関数・関連テスト（2026-12-25）。"""
    import py_symbols
    lines = text.splitlines()
    end = min(d.end, d.start + max(160, (per - 400) // 50) - 1)
    sec = (f"### {p.name}:L{d.start}-L{d.end} ({d.qual}・文字列の中の {d.kind})\n"
           + "\n".join(f"L{i}: {lines[i - 1]}" for i in range(d.start, end + 1)))
    if end < d.end:
        sec += f"\n... (続きは {p.name}:L{end + 1}-L{d.end})"
    rx = re.compile(r"(?<![\w$])" + re.escape(d.qual) + r"(?![\w$])")
    users = []
    for q in srcs:
        body = _read(q)
        if d.qual in body:
            users += [f"{q.name}:L{i}: {ln.strip()[:140]}" for i, ln in enumerate(body.splitlines(), 1)
                      if rx.search(ln) and not (q == p and d.start <= i <= d.end)]
    if users:
        sec += "\n使っている所: \n" + "\n".join(users[:10]) + (f"\n…ほか {len(users) - 10} か所" if len(users) > 10 else "")
    called = set(re.findall(r"([\w$]{3,})\s*\(", "\n".join(lines[d.start:d.end])))
    used = [f"{p.name}:L{x.start}-{x.end} {x.qual}" for x in py_symbols.inner_defs(text)
            if x.qual in called and not (d.start <= x.start <= d.end)]
    if used:
        sec += "\n中で呼ぶ関数: " + "、".join(used[:15]) + (f" ほか {len(used) - 15} 本" if len(used) > 15 else "")
    th = _test_hits(tests, [d.qual])
    return sec + ("\n関連テスト: " + ", ".join(f"{h[0].name}:{h[2].group(1)}" for h in th[:8]) if th else "")


def inspect(*args, **kwargs):
    """py_inspect の本体（_inspect）の返事に、写さずに直す書き方を添える（2026-12-25）。"""
    import py_symbols
    out = _inspect(*args, **kwargs)
    return out if "PYTEST_CURRENT_TEST" in os.environ else out + "\n" + py_symbols.SHORT_FORMS


def _def_at(text: str, node):
    """読んだ所の定義（関数・クラスでなければ None）。"""
    import py_symbols
    name = getattr(node, "name", "")
    return next((x for x in py_symbols.all_defs(py_symbols.tree_of(text)) if x.node.name == name and x.node.lineno == node.lineno), None) if name else None


def _who_uses(p: Path, text: str, node, root: Path, srcs: list, tests: list) -> tuple[list, list]:
    """(呼び元の行, 関連テストの名前)。関数は ast で引く（同じ名前の別物を並べない）。直に使う試験が無ければ、前に通った試験の覚えから。"""
    import py_symbols
    d = _def_at(text, node)
    if d is not None and not d.is_class and not d.in_func and p.parent == root:
        callers, th = py_symbols.used_by(root, p.name, d.qual)
        if not th:
            import vbam_testpick
            key = vbam_testpick._key_of(p.name, d.qual)
            th = [t.replace("::", ":") for _, t in sorted((len(ks), t) for t, (_, ks) in vbam_testpick.load_map(root / vbam_testpick.MAP_FILE.name).items() if key in ks)[:8]]
        return callers, th
    word = getattr(node, "name", "") or next((t.id for t in getattr(node, "targets", [getattr(node, "target", None)]) if isinstance(t, ast.Name)), "")
    if not word:
        return [], []
    pat, rows = re.compile(r"(?<![\w.])" + re.escape(word) + r"\b"), []
    for q in ([p] if d is not None and d.in_func else srcs):
        rows += [f"{q.name}:L{i}: {ln.strip()[:140]}" for i, ln in enumerate(_read(q).splitlines(), 1)
                 if pat.search(ln) and not ln.lstrip().startswith(("def ", "class ", "#")) and not (q == p and i == node.lineno)]
    return (rows[:10] + ([f"…ほか {len(rows) - 10} か所"] if len(rows) > 10 else []),
            [f"{h[0].name}:{h[2].group(1)}" for h in _test_hits(tests, [word])[:9]])


def _inspect(targets, root: Path = HERE, max_chars: int = INSPECT_CHARS) -> str:
    """読む所を並べて 1 回で取る。targets: ["関数名", "Class.method", "モジュール.関数名", "file.py:L10-L40",
    "file.py:関数名", "/正規表現/", "../手引き.md"]。文字列の中の JS・VBA の関数も名前で読める。定義の無い語はコードを探して返す。本文にも無い日本語は、直す所の候補を返す。"""
    if isinstance(targets, str) and (_regex(targets.strip()) or re.fullmatch(r"[\w.-]+\.\w+:/.+/i?", targets.strip())):
        targets = [targets]
    elif isinstance(targets, str):
        try:
            parsed = json.loads(targets)
            targets = parsed if isinstance(parsed, list) else [parsed]   # "123" や '"名前"' は 1 件
        except ValueError:
            targets = [t for t in re.split(r"[,\n]", targets) if t.strip()]
    import py_hand
    srcs, tests = _files(root)
    secs = []
    tl = [str(t).strip() for t in targets if str(t).strip()]
    per = max(600, max_chars // max(1, len(tl)))
    asked = 0  # 名指しされた行の範囲・関数の字数（既定の上限では切らない。切ると読み足しになる）
    for t in tl:
        m = re.match(r"([\w.-]+\.\w+):(/.+/i?)$", t)             # 「ファイル.py:/語/」＝そのファイルの中だけ探す
        one = root / m.group(1) if m else None
        rx = _regex(m.group(2) if m else t)
        if rx is not None and (one is None or one.is_file()):
            n_hit, found = _search(rx, [one] if one else srcs + tests, per)
            secs.append(f"## 検索: {t}（{n_hit} 件）\n{found}".rstrip())
            continue
        m = re.match(r"^(.+?\.\w{1,5}):L?(\d+)(?:-L?(\d+))?$", t)
        spec = m.group(1) if m else t if re.fullmatch(r"(?:[A-Za-z]:)?[^:*?\"<>|]+\.\w{1,5}", t) else ""
        p = _file_of(spec, root) if spec else None
        if p is not None and not m and p.suffix == ".py":
            # ファイル名だけ → 見取り図（クラス・関数と行の範囲。Serena の get_symbols_overview に学んだ・2026-12-10）
            import py_symbols
            secs.append(py_symbols.outline(_read(p), t, max_chars=max(600, max_chars // len(tl))))
            continue
        if m or p is not None:
            if p is None:
                secs.append(f"## {t}\n（ファイルがありません: {spec}）")
                continue
            lines = _read_any(p).splitlines()
            a = max(1, int(m.group(2))) if m else 1
            b = min(len(lines), int(m.group(3) or a) if m else len(lines))
            if a > b:
                secs.append(f"## {t}\n（その行はありません: {spec} は全 {len(lines)} 行）")
                continue
            secs.append(f"## {spec}:L{a}-L{b}（全 {len(lines)} 行）\n"
                        + "\n".join(f"L{i}: {lines[i - 1]}" for i in range(a, b + 1)))
            if b > a:
                asked += len(secs[-1])
            continue
        fname, _, name = t.rpartition(":") if ":" in t else ("", "", t)
        head, _, tail = name.partition(".")
        if not fname and tail and (root / f"{head}.py").is_file():
            fname, name = f"{head}.py", tail
        if (fname and not (root / fname).is_file()) or (spec and re.search(r"[\\/]", spec)):
            # 黙ってほかのファイルを探すと、名前の間違いに気づかないまま別の中身を直す
            secs.append(f"## {t}\n（ファイルがありません: {fname or spec}）")
            continue
        hit = _find(name, [root / fname] if fname else srcs + tests)
        if hit and not isinstance(hit[2], ast.AST):
            secs.append(_inner_section(*hit, srcs, tests, per))
            asked += len(secs[-1])
            continue
        if not hit:
            # 定義の無い語は、そのまま本文を探して返す（「見つかりません」だけ返すと Grep で探し直しになる）
            pool = [root / fname] if fname else srcs + tests
            n_hit, found = _search(re.compile(re.escape(name), re.IGNORECASE), pool, per)
            if not n_hit and re.search(r"[|*+?\[\]()^$\\]", name):
                n_hit, found = _search(_regex(f"/{name}/"), pool, per)
            if not fname and re.search(r"[\u3040-\u9fff]", name) and not _search(re.compile(re.escape(name)), srcs, 1)[0]:
                # 道具の本文に無い日本語＝普段の言い方の頼み。直す所を当てる（試験の本文にだけあるなら、それも添える）
                import py_locate
                secs.append((py_locate.by_words(t, root, per) + (f"\n試験の本文の一致: {n_hit} 件\n{found}" if n_hit else ""))[:per + 1500])
                continue
            secs.append(f"## {t}\n（定義なし。本文を探しました: {n_hit} 件）\n{found}".rstrip())
            continue
        p, text, node = hit
        lines = text.splitlines()
        sec = _render(p.name, lines, node, cap=max(160, (per - 400) // 50), short_doc=False)
        callers, th = _who_uses(p, text, node, root, srcs, tests)
        if callers:
            sec += "\n呼び元: \n" + "\n".join(callers)
        d = _def_at(text, node)
        used = py_hand.calls(root, p.name, d.qual) if d is not None and not d.in_func and p.parent == root else []
        if used:
            sec += "\n中で使う物: \n" + "\n".join(used)
        if th:
            sec += "\n関連テスト: " + ", ".join(th[:8]) + (f" ほか {len(th) - 8} 本" if len(th) > 8 else "")
        secs.append(sec)
        asked += len(sec)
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


# ---- MCP の窓口の中身 ----
class Hand:
    """道具を手で読んだ・直したときの後半（py_hand）に貸す手。"""
    PATS = ("*.py",)

    @staticmethod
    def mark(kind, **extra):
        mark(kind, **extra)

    @staticmethod
    def marks():
        return read_marks(LOG, 2, 80_000)

    @staticmethod
    def pick(changes):
        import vbam_testpick
        return vbam_testpick.pick(changes)

    @staticmethod
    def bg():
        import vbam_testpick
        vbam_testpick.pretest_start()
        return vbam_testpick.bg_start()

    @staticmethod
    def extra(items):
        return [], []                            # .py のほかに確かめる物は無い（GAS マネージャーは画面の JS を見る）


def close_turn() -> None:
    """頼みの終わりの印。道具を読んだ・直した頼みなら、かかった手数と、2 手で済まなかった理由も残す（stats --fix・次の頼みの初めの 1 行）。"""
    import py_hand
    t = py_hand.tally(Hand.marks(), sid()) or {}
    mark("done", **({"reads": t["reads"], "fixes": t["fixes"], "more": t["why"][:12]} if t.get("reads") or t.get("fixes") else {}))


def look(targets, max_chars: int = INSPECT_CHARS) -> str:
    """窓口 py_inspect の中身。"""
    import py_hand
    with contextlib.suppress(OSError):
        mark("inspect")
    s = since_ask()
    return (inspect(targets, max_chars=max_chars) + py_hand.moves_note(Hand.marks(), sid(), "read")
            + (f"\n[⏱ 頼みから {int(s)} 秒]" if s is not None else "") + publish_note())


def fix(edits="", test: str = "", undo: bool = False, publish: str = "", run="", reload_fn=None) -> str:
    """窓口 py_fix の中身: 直す → 当たる試験 → 試し撃ち（run）→ 公開（publish）を 1 回で。"""
    import py_hand
    import vba_manager
    with contextlib.suppress(OSError):
        mark("fix")
    if isinstance(run, str) and run.strip().lower() == "again":
        run = py_hand.last_run(HERE, sid())
        if not run:
            return '[NG] run="again" で撃てる前の試し撃ちがありません（何も書いていません）。run="台本.py 引数" で渡してください。'
    elif run:
        py_hand.keep_run(HERE, sid(), run)

    def shoot():
        ok, shot = run_after(run)
        with contextlib.suppress(OSError):
            mark("ran", ok=ok)
        return ok, shot

    note = publish_note() + ci_note()
    no_edits = not undo and (edits.strip() in ("", "[]") if isinstance(edits, str) else not edits)
    if run and no_edits and not test.strip():
        ok, shot = shoot()
        if not ok or not publish.strip():
            return shot + note + ("\n[公開せず] 試し撃ちが通っていないので止めました。" if publish.strip() else "")
        note = "\n" + shot + note
    if publish.strip() and no_edits:
        return note + publish_now(publish.replace('"', ""), [])       # 見直した後の公開だけ（直しは前の py_fix で書いてある）
    info: dict = {}
    res = vba_manager.py_fix_core(edits, test=test, undo=undo, root=str(HERE), reload_fn=reload_fn,
                                  run_tests=vba_manager.run_tool_tests, background=not publish.strip(), info=info)
    if no_edits:
        if run and res.startswith("[OK]"):
            _, shot = shoot()
            return res + "\n" + shot + note
        return res + note                        # 試験だけ（直していないので [見直し]・「直しました」は付けない）
    note += py_hand.moves_note(Hand.marks(), sid(), "fix")
    if not (info["ok"] if "ok" in info else res.startswith("[OK]")):
        return res + note + ("\n[公開せず] 直しか試験が通っていないので止めました。" if publish.strip() else "")
    if undo:
        return res + note + "\n[結果] 直前の直しを戻しました（公開はしていません）。"
    review = review_note(res)
    if run:
        ok, shot = shoot()
        review += "\n" + shot
        if not ok:
            return res + note + review + "\n[結果] 直しは書いてありますが、試し撃ちが通っていません（公開はしていません）。"
    if not publish.strip():
        return (res + note + review + "\n[結果] 直しました（公開はしていません）。"
                "見直してよければ py_fix(publish=\"題\") を edits なしで撃つと、全部の試験を通してから公開します。")
    try:
        lst = json.loads(edits) if isinstance(edits, str) else edits
        files = [e.get("file", "") for e in lst if isinstance(e, dict)]
    except ValueError:
        files = []
    pub = publish_now(publish.replace('"', ""), files)
    if not pub.startswith("[OK]"):
        return res + note + review + "\n" + pub + "\n[公開せず] 直しは書いたままです。"
    title = publish.strip().splitlines()[0].strip()
    return res + note + review + "\n" + pub + f"\n[結果] 「{title}」を直して、試験を通して公開しました（push は裏で送っています）。"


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


def run_after(run, root: Path = HERE, timeout: int = 110) -> tuple[bool, str]:
    """直した後の試し撃ち（py_fix の run）。1 行に 1 つ「[名前=値 …] 台本.py 引数…」を順に走らせ、(全部通ったか, 出力) を返す。
    台本の道は絶対か、道具のフォルダ・その親から。走らせる場所は台本のフォルダ。落ちたら続きは撃たない（2026-12-25）。"""
    import shlex
    import vbam_testpick
    lines = run if isinstance(run, list) else str(run).splitlines()
    out = []
    for line in [str(x).strip() for x in lines if str(x).strip()]:
        env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
        rest = line
        while True:
            m = re.match(r"""^([A-Za-z_]\w*)=(?:"([^"]*)"|'([^']*)'|(\S*))(?:\s+|$)""", rest)
            if not m:
                break
            env[m.group(1)] = m.group(2) if m.group(2) is not None else m.group(3) if m.group(3) is not None else m.group(4)
            rest = rest[m.end():]
        try:
            words = [w[1:-1] if len(w) > 1 and w[0] == w[-1] and w[0] in "\"'" else w for w in shlex.split(rest, posix=False)]
        except ValueError as e:
            return False, "\n".join(out + [f"[NG] 試し撃ちの書き方が違います（{e}）: {line}"])
        if words and words[0].lower() in ("py", "py.exe", "python", "python.exe", "python3", "python3.exe"):
            words.pop(0)
        script = next((p for p in (Path(root) / words[0], Path(root).parent / words[0]) if p.is_file()), None) if words else None
        if script is None or script.suffix.lower() != ".py":
            return False, "\n".join(out + [f"[NG] 試し撃ちの台本が見つかりません（.py だけ・絶対か、道具のフォルダとその親から）: {line}"])
        t0 = time.time()
        p = subprocess.Popen([sys.executable, str(script), *words[1:]], cwd=str(script.parent), env=env, stdin=subprocess.DEVNULL,
                             stdout=subprocess.PIPE, stderr=subprocess.STDOUT, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        try:
            raw, late = p.communicate(timeout=timeout)[0], ""
        except subprocess.TimeoutExpired:
            vbam_testpick._kill_tree(p)
            raw, late = p.communicate()[0], f"・{timeout} 秒で終わらないので止めた"
        text = (raw or b"").decode("utf-8", "replace").replace("\r\n", "\n").strip()
        ok = p.returncode == 0 and not late
        out.append(f"[{'OK' if ok else 'NG'}] 試し撃ち {script.name} {' '.join(words[1:])}（{time.time() - t0:.1f} 秒{late}）\n"
                   + ("…（前略）\n" + text[-4000:] if len(text) > 4000 else text))
        if not ok:
            return False, "\n".join(out)
    return True, "\n".join(out)


def publish_now(msg: str, files, root: Path = HERE, timeout: int = 600) -> str:
    """公開の手順をその場で順に撃つ（手元の写しは同期→公開の写しで試験→commit。push は裏で送る）。
    どこかで止まったらそこでやめ、公開はしない（2026-12-10 速さより質）。"""
    steps = publish_steps(msg, files, root)
    if not steps:
        return "[公開せず] この道具のフォルダは git の作業コピーではないので、公開の手がありません。"
    import vbam_testpick
    vbam_testpick.bg_cancel()                # 公開は全部の試験を自分で回す（2 つ同時に回さない）
    res = _publish_run(steps, root, timeout)
    log_published(msg, res, root)
    return res


def _publish_run(steps, root: Path, timeout: int) -> str:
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


def log_published(msg: str, res: str, root: Path) -> None:
    """公開の結末と秒を残し、通ったら「題 → 直した関数」を覚える（次から、似た頼みで直す所を先に出せる）。"""
    if "PYTEST_CURRENT_TEST" in os.environ or Path(root).resolve() != HERE:
        return
    m = re.search(r"（(\d+) 秒）", res)
    ok = res.startswith("[OK]")
    try:
        fns = fixed_since_publish()
        mark("pub", ok=ok, **({"sec": int(m.group(1))} if m else {}))
        if ok and fns:
            import py_locate
            py_locate.remember(msg.strip().splitlines()[0], fns)
    except Exception:                        # 覚えられなくても、公開は済んでいる
        pass


def fixed_since_publish(log: Path = LOG, mine: str = None) -> list:
    """この会話で、前の公開の後に直した関数（"a.py:f"。戻した直しは除く）。"""
    mine = sid() if mine is None else mine
    done: list = []
    for r in read_marks(log, 7):
        if r.get("sid", "") != mine:
            continue
        if r.get("kind") == "pub" and r.get("ok"):
            done = []
        elif r.get("kind") == "fixed" and r.get("undo"):
            done = done[:-1]
        elif r.get("kind") == "fixed" and (r.get("ok") or r.get("why") == "test"):
            done.append(r.get("fns") or [])          # 試験が落ちた直しも、書いてはある（次の直しと合わせて 1 つの直し）
    return list(dict.fromkeys(f for fns in done for f in fns))


def read_marks(log: Path = LOG, days: float = 14, tail: int = 0) -> list:
    """印の並び（古い順・直近 days 日）。tail を渡せば終わりのその字数だけを見る（頼みのたびに読む所のため）。"""
    since, out = time.time() - days * 86400, []
    try:
        with open(log, "rb") as f:
            if tail:
                f.seek(0, 2)
                f.seek(max(0, f.tell() - tail))
            text = f.read().decode("utf-8", "ignore")
    except OSError:
        return []
    for ln in text.splitlines():
        try:
            r = json.loads(ln)
            if isinstance(r, dict) and float(r.get("ts") or 0) >= since:
                out.append(r)
        except (ValueError, TypeError):
            continue
    return out


WHY = {"miss": "直す前の文が当たらない", "syntax": "構文が壊れる", "undef": "知らない名前", "json": "JSON が壊れる",
       "caller": "呼び元と合わない", "test": "試験が落ちた", "redo": "redo の使い違い"}


def fix_stats(days: float = 14, log: Path = LOG) -> dict:
    """道具の直しの速さ: 頼み→最初の直し・頼み→終わり・1 つの頼みの py_fix の回数・外れた理由・試験と公開の秒・2 手で済んだ数。"""
    import py_hand
    turns, cur = [], {}
    fixed, pubs = [], []
    rows = read_marks(log, days)
    for r in rows:
        s, k, ts = r.get("sid", ""), r.get("kind"), float(r["ts"])
        if k == "ask":
            cur.setdefault(s, {"ask": ts, "fix": [], "look": 0})
        elif k == "done":
            t = cur.pop(s, None)
            if t and t["fix"]:
                turns.append({**t, "done": ts})
        elif k == "fixed":
            if not r.get("undo"):
                fixed.append(r)
        elif k == "pub":
            pubs.append(r)
        elif s in cur and k == "fix":
            cur[s]["fix"].append(ts)
        elif s in cur and k == "inspect" and not cur[s]["fix"]:
            cur[s]["look"] += 1

    def mid(v):
        v = sorted(v)
        return v[len(v) // 2] if v else None

    why: dict = {}
    for r in fixed:
        if r.get("why"):
            why[r["why"]] = why.get(r["why"], 0) + 1
    return {"moves": py_hand.two_moves(rows), "days": py_hand.by_day(rows), "turns": len(turns), "first": mid([t["fix"][0] - t["ask"] for t in turns]),
            "total": mid([t["done"] - t["ask"] for t in turns]), "per": mid([len(t["fix"]) for t in turns]),
            "look": mid([t["look"] for t in turns]), "once": sum(1 for t in turns if len(t["fix"]) == 1),
            "fixed": len(fixed), "ok": sum(1 for r in fixed if r.get("ok")), "why": why,
            "loose": sum(r.get("loose") or 0 for r in fixed), "sec": mid([r["sec"] for r in fixed if r.get("ok") and "sec" in r]),
            "tsec": mid([r["tsec"] for r in fixed if "tsec" in r]), "pub": mid([r["sec"] for r in pubs if r.get("ok") and "sec" in r])}


def fix_stats_text(days: float = 14, log: Path = LOG) -> str:
    """stats --fix の返事。"""
    s = fix_stats(days, log)
    if not s["turns"] and not s["fixed"]:
        return f"直近 {days:g} 日に py_fix を使った頼みがありません"
    sec = lambda v: "—" if v is None else f"{v:.0f} 秒"      # noqa: E731
    out = [f"道具の直し（直近 {days:g} 日・{s['turns']} 件の頼み。真ん中の値）",
           f"  頼み → 最初の直し {sec(s['first'])}（その前に読んだ回数 {s['look'] or 0}）",
           f"  頼み → 終わり {sec(s['total'])}・py_fix {s['per'] or 0} 回（1 回で済んだ頼み {s['once']}/{s['turns']}）"]
    if s["moves"]["n"]:
        t = s["moves"]
        out.append(f"  2 手（読む 1 回・直す 1 回）までで済んだ頼み {t['two']}/{t['n']}"
                   + ("。増えた理由: " + "・".join(f"{w} {n}" for w, n in t["why"][:6]) if t["why"] else ""))
        out.append(f"  {s['days']}")
    if s["fixed"]:
        out.append(f"  py_fix 1 回 {sec(s['sec'])}（うち試験 {sec(s['tsec'])}）・公開 {sec(s['pub'])}")
        out.append(f"  通った {s['ok']}/{s['fixed']} 回・道具が写し違いを合わせた {s['loose']} か所")
        if s["why"]:
            out.append("  外れた理由: " + "・".join(f"{WHY.get(k, k)} {n}" for k, n in sorted(s["why"].items(), key=lambda x: -x[1])))
    return "\n".join(out)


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
    """前の裏の公開か、裏で回した全部の試験が止まっていたら、1 度だけ知らせる文（無ければ ""）。"""
    tests = ""
    if path == BG:
        import vbam_testpick
        tests = vbam_testpick.bg_note()
    return tests + _push_note(path)


def _push_note(path: Path) -> str:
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
