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

登録: py excel_hooks.py --install（~/.claude/settings.json に足す・何度撃っても 1 つだけ）
外す: py excel_hooks.py --uninstall
何があっても頼みを止めない（フックとしては常に 0 で終わる）。
"""
import io
import json
import re
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
MARK = "excel_hooks.py"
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


def install(path=None, remove=False):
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
    try:
        if old is not None:
            path.with_name(path.name + ".bak").write_text(old, encoding="utf-8")
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    except OSError:  # 読み取り専用など（2026-12-10）
        return f"settings.json に書けませんでした: {path}"
    return f"{'外しました' if remove else '登録しました'}: {path}（次の会話から効きます）"


def main(argv):
    if argv[:1] in (["--install"], ["--uninstall"]):
        print(install(remove=argv[0] == "--uninstall"))
        return 0
    kind = "done" if argv[:1] == ["done"] else "ask"
    try:
        import vbam_pytools                      # 同じフォルダの部品（頼みの印・先回り）
    except Exception:
        vbam_pytools = None
    if kind == "done":
        try:
            import vbam_testpick
            why = vbam_testpick.stop_reason(json.loads(sys.stdin.buffer.read().decode("utf-8-sig", errors="replace") or "{}"))
            if why:                              # 直しが残っている＝この頼みはまだ終わっていない（終わりの印は次に付ける）
                sys.stdout.buffer.write(json.dumps({"decision": "block", "reason": why}, ensure_ascii=False).encode("utf-8"))
                sys.stdout.flush()
                return 0
        except Exception:
            pass
    try:
        vbam_pytools.mark(kind)
    except Exception:
        pass
    if kind == "done":
        return 0
    try:
        data = json.loads(sys.stdin.buffer.read().decode("utf-8-sig", errors="replace") or "{}")
        prompt = data.get("prompt", "")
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
