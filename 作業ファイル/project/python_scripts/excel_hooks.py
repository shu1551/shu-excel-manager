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

道具の .py を手（Edit・Write・自前の台本・sed など）で書き換えたら、py_fix の後半（構文・import・呼び元・当たる試験・控え）を
その場で走らせ、手で読んだら、中で使う関数と試験の番地を添える（after・中身は py_hand・2026-12-25）。
手直しを止めていた前の仕掛け（guard）は、撃ち直しの分だけ手が増えたので替えた。道具を直す人だけが足す。

マクロの直しを PowerShell・Bash から 1 本ずつ撃つのを止める（block・2026-12-29）: py excel_hooks.py --install block
直しは excel-manager の vba_fix 1 回へ回す。MCP を使う人だけが足す（CLI だけで使う人は足さない）。

登録: py excel_hooks.py --install（~/.claude/settings.json に足す・何度撃っても 1 つだけ）
手で読んだ・直したときの後半も: py excel_hooks.py --install hand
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
BLOCK_MATCHER = "Bash|PowerShell"
MACRO_CLI = re.compile(r"""vba_manager(?:\.py)?["']?\s+(?:replace-procedure|patch-procedure|code-replace)\b(?![^\n;|&]*\s(?:-h|--help)\b)""")
MACRO_DENY = ('マクロの直しは PowerShell・Bash から 1 本ずつ撃たない。excel-manager の '
              'vba_fix(edits=[{"proc","old","new"}, ...]) に全部並べて 1 回で直す（読むのは vba_inspect 1 回）。'
              'vba_fix が一覧に無い会話（道具の更新前から開いている）は excel-manager の vba("patch-procedure …") で直す。')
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


class _Hand:
    """py_hand に貸す手。重い部品（vbam_pytools）は、道具の .py に関わる手のときだけ読み込む（道具を撃つたびに通る所なので）。"""
    PATS = ("*.py",)

    def __getattr__(self, name):
        import vbam_pytools
        return getattr(vbam_pytools.Hand, name)


def block_reason(data):
    """シェルからマクロを 1 本ずつ直す命令なら、断る訳を返す（違えば ""・純 Python）。"""
    cmd = str((data.get("tool_input") or {}).get("command") or "")
    return MACRO_DENY if MACRO_CLI.search(cmd) else ""


def install(path=None, remove=False, hand=False, block=False):
    real = path is None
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
    def ours(g):
        return any(MARK in str(h.get("command", "")) for h in g.get("hooks", []))
    def blocker(g):
        return ours(g) and any(str(h.get("command", "")).endswith(" block") for h in g.get("hooks", []))
    block = block or any(blocker(g) for g in hooks.get("PreToolUse", []))
    # 前に足してあれば（手直しを止めていた前の版も）、--install だけでも残す
    hand = hand or any(ours(g) and not blocker(g) for ev in ("PreToolUse", "PostToolUse") for g in hooks.get(ev, []))
    for event in ("PreToolUse", "PostToolUse", "PostToolUseFailure"):
        lst = [g for g in hooks.get(event, []) if not ours(g)]
        if hand and not remove and event != "PreToolUse":
            import py_hand
            lst.append({"matcher": py_hand.MATCHER, "hooks": [{"type": "command", "command": base + " after", "timeout": 90}]})
        if block and not remove and event == "PreToolUse":
            lst.append({"matcher": BLOCK_MATCHER, "hooks": [{"type": "command", "command": base + " block", "timeout": 10}]})
        if lst:

            hooks[event] = lst
        else:
            hooks.pop(event, None)
    if hand and not remove and real:                 # いまの姿を覚えておく（次に手で直した分だけを拾うため）
        py_hand.changed(HERE, _Hand.PATS)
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


# 言い方 → 先に撃つ命令。撃つ物が 1 つに決まり、失敗しても戻せる頼みだけを 1 行ずつ足す
FIRE_TABLE = [
    (r"反映(して|しろ)|もう(一度|一回|1回|1度)テスト", ("turbo-apply", "--if-turbo")),
    (r"^(じゃあ)?画面(の写真)?を?見せて(ください|くれ)?$", ("turbo-apply", "--if-turbo", "--shot-only")),
    (r"^(じゃあ)?(この)?表を整えて(ください|くれ)?$", ("seiri",)),
    (r"^(じゃあ)?(この|今の)?シートは(何|なに)(ですか)?$", ("sheet-info",)),
]

def fire_args(prompt):
    """頼みを送った瞬間に道具が先に撃つ命令（無ければ []）（純 Python）。

    2026-12-29 シュウさん「お前がそれを最初に押すような形を作れ」: AI が考え始める前に走らせる。
    言い方は FIRE_TABLE の表だけ（推測しない）。短い頼みだけ・止める言い方や問いかけでは撃たない。"""
    import re
    p = re.sub(r"[\s。、！!？?]+$", "", str(prompt or "").strip())
    if len(p) > 60 or re.search(r"するな|しない|やめ|なぜ|なんで|どう", p):
        return []
    for pattern, args in FIRE_TABLE:
        if re.search(pattern, p):
            return list(args)
    return []


def fire(prompt):
    """fire_args の命令を撃って、結果を差し込む文にする（無ければ ""）。

    フックの持ち時間（10 秒）を超えそうなら、道具は止めずに走らせたまま結果の置き場を知らせる。"""
    args = fire_args(prompt)
    if not args:
        return ""
    import os
    import subprocess
    import tempfile
    import time
    t = time.time()
    fd, path = tempfile.mkstemp(prefix="saki_", suffix=".txt")
    with os.fdopen(fd, "wb") as f:
        p = subprocess.Popen([sys.executable, "-X", "utf8", os.path.join(os.path.dirname(os.path.abspath(__file__)), "vba_manager.py"), *args],
                             stdout=f, stderr=subprocess.STDOUT, stdin=subprocess.DEVNULL)
    try:
        p.wait(timeout=7)
        with open(path, encoding="utf-8", errors="replace") as f:
            out = f.read().strip()[:6000]
        os.remove(path)
    except subprocess.TimeoutExpired:
        out = f"まだ走っています。結果は {path} に出ます"
    return (f"[先に撃ちました] 頼みを受けた直後に {' '.join(args)} を撃ちました（{time.time() - t:.1f} 秒）。"
            f"道具を撃ち直さず、この結果ですぐ答える:\n{out}")

def main(argv):
    if argv[:1] in (["--install"], ["--uninstall"]):
        print(install(remove=argv[0] == "--uninstall", hand="hand" in argv[1:] or "guard" in argv[1:],
                      block="block" in argv[1:]))
        return 0
    if argv[:1] == ["block"]:                    # シェルを撃つ前に通る（マクロの 1 本ずつの直しだけ断る）
        try:
            why = block_reason(json.loads(sys.stdin.buffer.read().decode("utf-8-sig", errors="replace") or "{}"))
        except Exception:
            why = ""
        if why:
            sys.stdout.buffer.write(json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "deny",
                                                                       "permissionDecisionReason": why}}, ensure_ascii=False).encode("utf-8"))
            sys.stdout.flush()
        return 0
    if argv[:1] == ["guard"]:                    # 手直しを止めていた前の版の登録が残っていても、何もしない
        return 0
    if argv[:1] == ["after"]:                    # 道具を撃つたびに通る
        try:
            import py_hand
            text = py_hand.hook(sys.stdin.buffer.read(), HERE, _Hand())
        except Exception:
            text = ""
        if text:
            sys.stdout.buffer.write(text.encode("utf-8"))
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
        for check in ("hand", "tests", "excel"):
            try:
                if check == "hand":
                    import py_hand
                    why = py_hand.stop_reason(done, HERE, vbam_pytools.sid())
                elif check == "tests":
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
        if kind == "done":
            vbam_pytools.close_turn()
        else:
            vbam_pytools.mark(kind)
            import py_hand
            py_hand.changed(HERE, _Hand.PATS, lambda rel, m: False)      # 前の頼みまでの姿を覚え直す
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
        shot = fire(prompt)                      # 考える前に道具が撃つ（2026-12-29）
    except Exception:
        shot = ""
    if shot:
        text = shot                              # 撃ったときは結果だけ渡す（読む物を増やさない）
    try:
        # 頼みの文に出た道具の関数の定義・当たる試験の 1 本を先に差し込む（読む往復を消す・2026-12-10）
        pre = vbam_pytools.prefetch(prompt, talk=str(data.get("transcript_path") or "")) if vbam_pytools and not shot else ""
        if len(text) + len(pre) > 9800:          # フックが渡せるのは 1 万字まで（超えると丸ごと別のファイルに回される）
            pre = pre[:9800 - len(text)].rpartition("\n")[0]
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
