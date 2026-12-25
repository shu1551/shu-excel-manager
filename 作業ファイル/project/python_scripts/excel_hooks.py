"""Claude Code のフック: Excel の話のときだけ、手順書の「手の型（要点）」を会話に差し込む（2026-12-10）。

頼みの文に「表」「シート」「セル」「ブック」「マクロ」などが出たら、excel-vba-manager の SKILL.md から
  - 表の話   → 「## 手の型（要点）」
  - マクロの話 → 「## マクロの手の型（要点）」
だけを流す（各 10 行ほど）。AI が 1 手目から型どおりに道具を撃ち、往復が減る。
「表示」「発表」「キャンセル」「フェイスブック」のような、字を含むだけで Excel ではない語では流さない。
手順書は写しを持たず、SKILL.md を正本にして毎回そこから読む。

道具を直す頼みでは、名前の出た関数の定義と当たる試験の 1 本（名前が出なければ直す所の候補）も先に差し込み、
頼みの始まりと終わりの印を .py_turns.jsonl に残す（py_fix が頼みからの秒数を数える・vbam_pytools）。
会話の終わりには、道具の直しの後に裏で回した全部の試験を確かめ、落ちていれば 1 度だけ続きを頼む（vbam_testpick・2026-12-24）。
同じく終わりに、ブックの無い Excel が残っていれば、閉じてから終えるよう頼む（2026-12-25 試しの後に空の窓を残した）。

道具の .py を手（Edit・Write・自前の台本・sed など）で書き換えようとしたら止め、py_fix へ回す（guard・2026-12-25）。
案内を流すだけでは守られず、一度手で直し始めた会話は最後まで手直しだった。py_fix を使う人だけが足す。

登録: py excel_hooks.py --install（~/.claude/settings.json に足す・何度撃っても 1 つだけ）
手直しを止める仕掛けも: py excel_hooks.py --install guard
外す: py excel_hooks.py --uninstall
何があっても頼みを止めない（フックとしては常に 0 で終わる）。
"""
import io
import json
import re
import sys
import time
from pathlib import Path

HERE = Path(__file__).resolve().parent
MARK = "excel_hooks.py"
LEFT_STATE = HERE / "_last_excel_left.json"      # 頼みの始まりにもう空だった Excel を、会話ごとに控える（2026-12-25）
HIDDEN, FRAME = "見えないまま", "窓だけ"
SHEET_SECTION = "## 手の型（要点）"
MACRO_SECTION = "## マクロの手の型（要点）"
KEYWORDS = ["シート", "表", "セル", "ブック", "マクロ", "開いているファイル"]
# マクロの話の語。これがあって表を直す語が無ければ、表の手順は流さない
MACRO_WORDS = ["マクロ", "VBA", "vba", "プロシージャ", "モジュール", "棚", "register-addin", "patch", "コンパイル",
               "compile", "UserForm", "フォーム", "Sub ", "Function "]
# 表そのものを直す・作る言い方（「このシートのマクロ」はマクロの話。「表を整えて」は表の話）
SHEET_ACTION = re.compile(r"(表|セル|シート)(を|の中身を|の書式を|に)?(直|整|修正|そろ|揃|埋|作|消|並べ|足|点検)|seiri|materials")
# キーワードの字を含むが Excel の話ではない語（判定の前に消す）。表計算・一覧表・集計表・時刻表は表なので消さない
EXCLUDE = ["表示", "発表", "代表", "表現", "表記", "表明", "表面", "表情", "表題", "表紙", "公表", "表彰", "表札",
           "表層", "表裏", "表敬", "表決", "表象", "表皮", "表看板", "表通り", "表沙汰", "表向き", "表玄関",
           "キャンセル", "アクセル", "カプセル", "ランセル", "ディーゼル",
           "フェイスブック", "ノートブック", "ガイドブック", "ハンドブック", "ブックマーク", "ブックオフ", "ルックブック",
           "シートベルト", "シートカバー",
           "エクセルマネージャー", "エクセル マネージャー", "エクセルドック"]     # 道具の名前（「セル」を含むだけで、表の話とは限らない・2026-12-24）


def skill_paths():
    """手順書の置き場所の候補（使う人の ~/.claude/skills が先・無ければ公開リポの .claude/skills）。"""
    rel = Path("excel-vba-manager") / "SKILL.md"
    return [Path.home() / ".claude" / "skills" / rel,
            HERE.parents[2] / ".claude" / "skills" / rel if len(HERE.parents) > 2 else HERE / rel]


def kinds(prompt):
    """流す節の種類 → ["sheet"]・["macro"]・両方・[]（純 Python）。"""
    text = str(prompt or "")
    for w in EXCLUDE:
        text = text.replace(w, " ")
    macro = any(w in text for w in MACRO_WORDS)
    sheet = any(kw in text for kw in KEYWORDS if kw != "マクロ")
    if macro and sheet and not SHEET_ACTION.search(text):
        sheet = False                    # 「このシートのマクロが動かない」＝マクロの話
    return (["sheet"] if sheet else []) + (["macro"] if macro else [])


def section(lines, head):
    """SKILL.md の head の行から次の「## 」の手前まで。"""
    out, on = [], False
    for ln in lines:
        if ln.startswith(head):
            on = True
        elif on and ln.startswith("## "):
            break
        if on:
            out.append(ln)
    return out


def build(prompt, paths=None):
    """差し込む文（無ければ ""）。"""
    ks = kinds(prompt)
    if not ks:
        return ""
    lines = None
    for p in paths or skill_paths():
        try:
            lines = Path(p).read_text(encoding="utf-8-sig").splitlines()
            break
        except OSError:
            continue
    if not lines:
        return ""
    parts = []
    if "sheet" in ks:
        body = section(lines, SHEET_SECTION)
        if body:
            parts.append("[Excel の手の型・キーワード検知で投入] 表の話の 1 手目は excel-manager の materials"
                         "（表の修正を頼まれたら seiri）。\n" + "\n".join(body))
    if "macro" in ks:
        body = section(lines, MACRO_SECTION)
        if body:
            parts.append("[マクロの手の型・キーワード検知で投入] マクロの話は materials を撃たず、名指しのプロシージャを"
                         "必要な所だけ取る（詳しくは excel-vba-manager スキル）。\n" + "\n".join(body))
    return "\n\n".join(parts)


GUARD_TOOLS = "Edit|Write|Bash|PowerShell"
_STR = r"[rRbBfFuU]{0,2}(?:'([^'\n]*)'|\"([^\"\n]*)\")"


def _tool_py(path, cwd=""):
    """道具の .py を指す道なら、その名前（違えば ""）。控えや試しの写し（python_scripts の外）は数えない。"""
    s = re.sub(r"/+", "/", str(path).strip().strip("\"'").replace("\\", "/"))
    folder, _, name = s.rpartition("/")
    if not name.endswith(".py") or not (HERE / name).is_file():
        return ""
    if folder in ("", "."):
        folder = re.sub(r"/+", "/", str(cwd).replace("\\", "/")).rstrip("/")
        if folder.startswith("?"):               # cd の無い命令: そこに同じ名前の物が無いなら、後で道具のフォルダで走らせる台本
            folder = folder[1:]
            if not (Path(folder) / name).is_file():
                return name
    if folder.split("/")[-1] != HERE.name:
        return ""
    # 全部の道が分かるなら、本物のフォルダかまで見る（試しに丸ごと写した python_scripts は止めない）
    full = folder if re.match(r"[A-Za-z]:/|/", folder) else f"{str(cwd).lstrip('?')}/{folder}"
    full = re.sub(r"^/([A-Za-z])/", r"\1:/", re.sub(r"/+", "/", full.replace("\\", "/")))
    if re.match(r"[A-Za-z]:/", full) and "$" not in full:
        try:
            return name if Path(full).resolve() == HERE else ""
        except OSError:
            pass
    return name


def _expr_paths(expr, code, depth=0):
    """Python の式が指しうる道の並び。変数は、同じ台本の中の代入（何度もあれば全部）から引く。分からない分は無い。"""
    outs = [""]
    for m in re.finditer(_STR + r"|\b([A-Za-z_]\w*)\b", expr):
        if m.group(3) is None:
            got = [m.group(1) if m.group(1) is not None else m.group(2)]
        elif depth < 3:
            vals = re.findall(r"(?:^|[\n;(\s])" + re.escape(m.group(3)) + r"\s*=\s*([^=\n;][^\n;]*)", code)
            got = [p for v in vals[:6] for p in _expr_paths(v, code, depth + 1) if p]
        else:
            got = []
        got = [g for g in dict.fromkeys(got) if g and g not in ("w", "wb", "a", "utf-8")]
        if got:
            outs = [(o + "/" + g) if o else g for o in outs for g in got][:24]
    return outs


def hand_edit(tool, inp, cwd=""):
    """手で書き換えようとしている道具の .py の名前（無ければ ""・純 Python）。"""
    if tool in ("Edit", "Write"):
        hit = _tool_py(inp.get("file_path", ""), cwd)
        if hit or tool == "Edit" or not str(inp.get("file_path", "")).endswith(".py"):
            return hit
        code = str(inp.get("content", ""))       # 書き換える台本を先に作る手も同じ
    else:
        code = str(inp.get("command", ""))
    if ".py" not in code:
        return ""
    cds = re.findall(r"(?:^|[\n;&(]|&&)\s*(?:cd|Set-Location)\s+(\"[^\"\n]+\"|'[^'\n]+'|[^\s;&]+)", code)
    if cds:                                      # 何度も移る命令は、道具のフォルダを一度でも通るならそこで見る
        cds = [c.strip("\"'").replace("\\", "/").rstrip("/") for c in cds]
        cwd = next((c for c in cds if c.split("/")[-1] == HERE.name), cds[-1])
    elif cwd:
        cwd = "?" + str(cwd)
    # Python の書き込み: open(道, 'w'…)・道.write_text(…)
    exprs = re.findall(r"\bopen\(\s*([^\n]*?),\s*(?:mode\s*=\s*)?['\"][wa]b?\+?['\"]", code)
    exprs += re.findall(r"((?:Path\([^\n()]*\)|\([^\n()]*\)|\b\w+))\.write_(?:text|bytes)\(", code)
    for e in exprs:
        e = re.split(r"\bopen\(", e)[-1]
        paths = _expr_paths(e, code)
        hit = next((h for h in (_tool_py(p, cwd) for p in paths) if h), "")
        if hit:
            return hit
        for fn in re.findall(r"\bdef (\w+)\([^)\n]*\b" + re.escape(e.strip()) + r"\b", code) if re.fullmatch(r"\s*\w+\s*", e) else []:
            for a, b in re.findall(r"\b" + fn + r"\(\s*" + _STR, code):      # 道を引数で受ける関数: 呼び元の渡す名前を見る
                if _tool_py(a or b, cwd):
                    return _tool_py(a or b, cwd)
        if not any(re.search(r"\.\w{1,5}$", p) for p in paths):
            # 道が関数の引数や for の変数で来る台本: 台本の中で名指しした道具を見る
            at = next((p for p in paths if p.replace("\\", "/").rstrip("/").split("/")[-1] == HERE.name), cwd)
            for a, b in re.findall(_STR, code):
                hit = _tool_py(a or b, str(at).rstrip("\\/"))
                if hit:
                    return hit
    if tool in ("Edit", "Write"):
        return ""
    # シェルの書き込み: sed -i・リダイレクト・tee・cp / mv の行き先・Set-Content など
    arg = r"(\"[^\"\n]+\"|'[^'\n]+'|[^\s;&|<>]+)"
    for m in re.finditer(r"\bsed\s+(?:-\w+\s+)*-i[^\n;&|]*|\bperl\s+-\w*i[^\n;&|]*", code):
        for a in re.findall(arg, m.group(0)):
            if _tool_py(a, cwd):
                return _tool_py(a, cwd)
    outs = re.findall(r"(?<![<=\-])>{1,2}\s*" + arg, code) + re.findall(r"\btee\s+(?:-a\s+)?" + arg, code)
    outs += re.findall(r"\b(?:Set-Content|Add-Content|Out-File)\s+(?:-(?:Literal|File)?Path\s+)?" + arg, code, re.I)
    outs += re.findall(r"WriteAll(?:Text|Lines|Bytes)\(\s*" + arg.replace("[^\\s;&|<>]", "[^\\s;&|<>,]"), code)
    for m in re.finditer(r"(?:^|[\n;&])\s*(?:cp|mv|Copy-Item|Move-Item)\s+([^\n;&|]+)", code):
        a = [x for x in re.findall(arg, m.group(1)) if not x.startswith("-")]
        if len(a) >= 2:
            last = a[-1].strip("\"'")
            outs.append(last)
            outs += [last + "/" + re.split(r"[\\/]", x.strip("\"'"))[-1] for x in a[:-1]]
    return next((h for h in (_tool_py(o, cwd) for o in outs) if h), "")


def guard_reason(data):
    """手直しを止めて返す文（止めないなら ""）。py_fix の側が壊れて動かないときは、直せなくなるので止めない。"""
    name = hand_edit(str(data.get("tool_name") or ""), data.get("tool_input") or {}, str(data.get("cwd") or ""))
    if not name:
        return ""
    for f in ("vba_mcp_server.py", "vba_manager.py", "vbam_pytools.py", "vbam_testpick.py", "py_symbols.py"):
        try:
            compile((HERE / f).read_text(encoding="utf-8-sig"), f, "exec")
        except (OSError, SyntaxError, ValueError):
            return ""
    return (f"道具の {name} を手で書き換える手なので止めました（何も書いていません）。excel-manager の py_fix で直してください: "
            f'py_fix(edits=[{{"file": "{name}", "old": "…", "new": "…"}}])。直した後の試し撃ちも 1 回で済みます: '
            'run="台本の道.py 引数"。読むのは py_inspect、公開は py_fix(publish="題")。')


def install(path=None, remove=False, guard=False):
    path = Path(path) if path else Path.home() / ".claude" / "settings.json"
    data, old = {}, None
    if path.exists():
        old = path.read_text(encoding="utf-8-sig")
        try:
            data = json.loads(old or "{}")
        except json.JSONDecodeError:
            return f"settings.json が読めないので書きませんでした: {path}"
        if not isinstance(data, dict) or not isinstance(data.get("hooks", {}), dict):
            return f"settings.json の形が違うので書きませんでした: {path}"
    hooks = data.setdefault("hooks", {})
    base = f'"{sys.executable}" "{Path(__file__).resolve()}"'
    # 頼みの始まり（UserPromptSubmit）と終わり（Stop・done）の印は、py_fix が頼みからの秒数を数える元（2026-12-10）
    for event, arg in (("UserPromptSubmit", ""), ("Stop", " done")):
        lst = [g for g in hooks.get(event, [])
               if not any(MARK in str(h.get("command", "")) for h in g.get("hooks", []))]
        if not remove:
            lst.append({"hooks": [{"type": "command", "command": base + arg, "timeout": 10}]})
        if lst:
            hooks[event] = lst
        else:
            hooks.pop(event, None)
    pre = hooks.get("PreToolUse", [])
    had = [g for g in pre if any(MARK in str(h.get("command", "")) for h in g.get("hooks", []))]
    if had or guard:                             # 前に足してあれば、--install だけでも残す（道を新しくする）
        pre = [g for g in pre if g not in had]
        if not remove:
            pre.append({"matcher": GUARD_TOOLS, "hooks": [{"type": "command", "command": base + " guard", "timeout": 10}]})
        if pre:
            hooks["PreToolUse"] = pre
        else:
            hooks.pop("PreToolUse", None)
    try:
        if old is not None:
            path.with_name(path.name + ".bak").write_text(old, encoding="utf-8")
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except OSError:  # 読み取り専用など（2026-12-10）
        return f"settings.json に書けませんでした: {path}"
    return f"{'外しました' if remove else '登録しました'}: {path}（次の会話から効きます）"


def empty_excels():
    """ブックの窓が 1 つも見えていない Excel を {プロセス番号の字: 様子} で返す。

    窓の名前だけを見る（COM で繋ぐと参照が増え、閉じた Excel が余計に終われなくなる）。
    """
    if sys.platform != "win32":
        return {}
    import ctypes
    from ctypes import wintypes as wt
    u = ctypes.WinDLL("user32")
    proc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)
    u.EnumWindows.argtypes = [proc, wt.LPARAM]
    u.FindWindowExW.argtypes = [wt.HWND, wt.HWND, wt.LPCWSTR, wt.LPCWSTR]
    u.FindWindowExW.restype = wt.HWND
    u.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
    u.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
    u.IsWindowVisible.argtypes = [wt.HWND]
    seen = {}                                   # pid -> [Excel の窓が見える, ブックの窓がある, ブックの窓が見える]

    def look(h, _):
        name = ctypes.create_unicode_buffer(16)
        u.GetClassNameW(h, name, 16)
        if name.value == "XLMAIN":
            pid = wt.DWORD()
            u.GetWindowThreadProcessId(h, ctypes.byref(pid))
            got = seen.setdefault(str(pid.value), [False, False, False])
            got[0] = got[0] or bool(u.IsWindowVisible(h))
            desk = u.FindWindowExW(h, None, "XLDESK", None)
            book = u.FindWindowExW(desk, None, "EXCEL7", None) if desk else None
            while book:
                got[1] = True
                got[2] = got[2] or bool(u.IsWindowVisible(book))
                book = u.FindWindowExW(desk, book, "EXCEL7", None)
        return True

    u.EnumWindows(proc(look), 0)
    out = {}
    for pid, (frame, book, shown) in seen.items():
        if frame and not shown:
            out[pid] = FRAME
        elif not frame and not book:            # 見えないがブックを持つ物は、道具が裏で使っている最中かもしれない
            out[pid] = HIDDEN
    return out


def _left_read(path):
    try:
        d = json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return {}
    return d if isinstance(d, dict) else {}


def _left_write(path, d):
    for old in list(d)[:-20]:
        del d[old]
    try:
        Path(path).write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    except OSError:
        pass


def left_mark(sid, path=LEFT_STATE):
    """頼みの始まりの空の Excel を控える（使う人が開いたままの物を、後で自分の残し物と数えないため）。"""
    if not sid:
        return
    d = _left_read(path)
    told = (d.pop(sid, None) or {}).get("told", [])
    d[sid] = {"before": empty_excels(), "told": told}
    _left_write(path, d)


def left_reason(data, path=LEFT_STATE, wait=3.0):
    """空の Excel が残っていれば、終わる前に片付けるよう返す（同じ物は会話で 1 度だけ）。

    この頼みの間に空の窓になった物と、窓の無いまま居座る物（使う人はわざわざ開かない）。
    """
    sid = str(data.get("session_id") or "")
    if data.get("stop_hook_active") or not sid:
        return ""
    d = _left_read(path)
    got = d.get(sid)
    if got is None:
        return ""

    def fresh(now):
        return {p: k for p, k in now.items()
                if p not in got.get("told", []) and (k == HIDDEN or got.get("before", {}).get(p) != k)}

    new = fresh(empty_excels())
    if new and wait:
        time.sleep(wait)                        # 閉じている途中の Excel は数秒で消える
        still = fresh(empty_excels())
        new = {p: k for p, k in still.items() if p in new}
    if not new:
        return ""
    got["told"] = got.get("told", []) + sorted(new)
    _left_write(path, d)
    what = "・".join(f"プロセス番号 {p}（{k}）" for p, k in sorted(new.items()))
    return (f"ブックの無い Excel が残っています: {what}。"
            "自分の作業でブックを閉じた跡なら、0 件と確かめて Excel ごと閉じ、プロセスが消えたことまで見てから終える。"
            "使う人が開いた物なら閉じずに、そのことを 1 行添えて終える。")


def main(argv):
    if argv[:1] in (["--install"], ["--uninstall"]):
        print(install(remove=argv[0] == "--uninstall", guard="guard" in argv[1:]))
        return 0
    if argv[:1] == ["guard"]:                    # 道具を撃つたびに通る。ほかの部品は読み込まない
        try:
            why = guard_reason(json.loads(sys.stdin.buffer.read().decode("utf-8-sig", errors="replace") or "{}"))
        except Exception:
            why = ""
        if why:
            sys.stdout.buffer.write(json.dumps({"hookSpecificOutput": {
                "hookEventName": "PreToolUse", "permissionDecision": "deny", "permissionDecisionReason": why}},
                ensure_ascii=False).encode("utf-8"))
            sys.stdout.flush()
        return 0
    kind = "done" if argv[:1] == ["done"] else "ask"
    try:
        import vbam_pytools                      # 同じフォルダの部品（頼みの印・先回り）
    except Exception:
        vbam_pytools = None
    if kind == "done":
        try:
            done = json.loads(sys.stdin.buffer.read().decode("utf-8-sig", errors="replace") or "{}")
        except Exception:
            done = {}
        for check in ("tests", "excel"):
            try:
                if check == "tests":
                    import vbam_testpick
                    why = vbam_testpick.stop_reason(done)
                else:
                    why = left_reason(done)
            except Exception:
                why = ""
            if why:                              # 直し・片付けが残っている＝この頼みはまだ終わっていない（終わりの印は次に付ける）
                sys.stdout.buffer.write(json.dumps({"decision": "block", "reason": why}, ensure_ascii=False).encode("utf-8"))
                sys.stdout.flush()
                return 0
    try:
        vbam_pytools.mark(kind)
    except Exception:
        pass
    if kind == "done":
        return 0
    try:
        data = json.loads(sys.stdin.buffer.read().decode("utf-8-sig", errors="replace") or "{}")
        prompt = data.get("prompt", "")
        try:
            left_mark(str(data.get("session_id") or ""))
        except Exception:
            pass
        text = build(prompt)
    except Exception:
        return 0
    try:
        # 頼みの文に出た道具の関数の定義・当たる試験の 1 本を先に差し込む（読む往復を消す・2026-12-10）
        pre = vbam_pytools.prefetch(prompt) if vbam_pytools else ""
    except Exception:
        pre = ""
    text = "\n\n".join(t for t in (text, pre) if t)
    if text:
        out = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
        out.write(json.dumps({"hookSpecificOutput": {"hookEventName": "UserPromptSubmit",
                                                     "additionalContext": text}}, ensure_ascii=False))
        out.flush()
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
