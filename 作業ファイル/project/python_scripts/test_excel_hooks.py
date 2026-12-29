import json

import excel_hooks as eh

SKILL = "# x\n## 手の型（要点）\n表は materials から\n## マクロの手の型（要点）\nget から\n## ほか\n無関係\n"


def test_kinds_sheet_macro_and_excludes():
    assert eh.kinds("この表を整えて") == ["sheet"]
    assert eh.kinds("このシートのマクロが動かない") == ["macro"]
    assert eh.kinds("画面の表示を変えて") == []
    assert eh.kinds("予約をキャンセルして") == []


def test_build_reads_only_the_section(tmp_path):
    p = tmp_path / "SKILL.md"
    p.write_text(SKILL, encoding="utf-8")
    out = eh.build("表を直して", paths=[tmp_path / "none.md", p])
    assert "materials から" in out and "get から" not in out and "無関係" not in out
    assert "get から" in eh.build("マクロを直して", paths=[p])
    assert eh.build("今日の天気", paths=[p]) == ""


def test_install_is_idempotent_and_keeps_others(tmp_path):
    p = tmp_path / "settings.json"
    other = {"hooks": [{"type": "command", "command": "other.py"}]}
    p.write_text(json.dumps({"hooks": {"UserPromptSubmit": [other]}, "x": 1}), encoding="utf-8")
    eh.install(p)
    eh.install(p)
    d = json.loads(p.read_text(encoding="utf-8"))
    assert d["x"] == 1 and d["hooks"]["UserPromptSubmit"][0] == other
    assert len(d["hooks"]["UserPromptSubmit"]) == 2
    eh.install(p, remove=True)
    assert json.loads(p.read_text(encoding="utf-8"))["hooks"]["UserPromptSubmit"] == [other]


def test_macro_cli_edits_are_blocked_only_when_asked(tmp_path):
    p = tmp_path / "settings.json"
    p.write_text("{}", encoding="utf-8")
    hooks = lambda: json.loads(p.read_text(encoding="utf-8"))["hooks"]
    eh.install(p)
    assert "PreToolUse" not in hooks()
    eh.install(p, block=True)
    eh.install(p)
    h = hooks()
    assert len(h["PreToolUse"]) == 1 and h["PreToolUse"][0]["hooks"][0]["command"].endswith(" block") and "PostToolUse" not in h
    ask = lambda c: eh.block_reason({"tool_input": {"command": c}})
    assert "vba_fix" in ask("py vba_manager.py patch-procedure M S --old a --new b -y")
    assert "vba_fix" in ask('py "C:/x/vba_manager.py" replace-procedure -y')
    assert ask("py vba_manager.py get S") == "" and ask("py vba_manager.py replace-procedure --help") == ""
    eh.install(p, remove=True)
    assert "PreToolUse" not in hooks()


def test_install_skips_broken_json(tmp_path):
    p = tmp_path / "settings.json"
    p.write_text("{broken", encoding="utf-8")
    out = eh.install(p)
    assert "settings.json が読めないので書きませんでした" in out
    assert p.read_text(encoding="utf-8") == "{broken"
    assert not (tmp_path / "settings.json.bak").exists()


def test_install_reports_unwritable(tmp_path):
    p = tmp_path / "settings.json"
    p.write_text("{}", encoding="utf-8")
    p.chmod(0o444)  # 読み取り専用
    try:
        out = eh.install(p)
    finally:
        p.chmod(0o666)
    assert "settings.json に書けませんでした" in out
    assert p.read_text(encoding="utf-8") == "{}"


def test_install_skips_wrong_shape(tmp_path):
    p = tmp_path / "settings.json"
    for text in ("[]", '{"hooks": []}'):
        p.write_text(text, encoding="utf-8")
        out = eh.install(p)
        assert "settings.json の形が違うので書きませんでした" in out
        assert p.read_text(encoding="utf-8") == text
        assert not (tmp_path / "settings.json.bak").exists()


def test_after_hook_is_installed_only_when_asked_and_replaces_the_old_guard(tmp_path):
    p = tmp_path / "settings.json"
    other = {"matcher": "Edit", "hooks": [{"type": "command", "command": "other.py"}]}
    p.write_text(json.dumps({"hooks": {"PreToolUse": [other], "PostToolUse": [other]}}), encoding="utf-8")
    hooks = lambda: json.loads(p.read_text(encoding="utf-8"))["hooks"]
    eh.install(p)
    assert hooks()["PreToolUse"] == [other] and hooks()["PostToolUse"] == [other]      # 頼まなければ足さない
    d = json.loads(p.read_text(encoding="utf-8"))
    d["hooks"]["PreToolUse"].append({"matcher": "Edit|Write|Bash|PowerShell", "hooks": [{"type": "command", "command": '"py" "x/excel_hooks.py" guard'}]})
    p.write_text(json.dumps(d), encoding="utf-8")
    eh.install(p)                                        # 手直しを止めていた前の版は、後半を引き受ける形に替わる
    eh.install(p)
    h = hooks()
    assert h["PreToolUse"] == [other] and len(h["PostToolUse"]) == 2 and len(h["PostToolUseFailure"]) == 1, h
    assert h["PostToolUse"][1]["hooks"][0]["command"].endswith(" after") and "Read" in h["PostToolUse"][1]["matcher"]
    eh.install(p, remove=True)
    assert hooks() == {"PreToolUse": [other], "PostToolUse": [other]}


def test_after_hook_never_stops_the_work(monkeypatch, capsysbinary):
    import io

    import py_hand
    got = []
    monkeypatch.setattr(py_hand, "hook", lambda raw, root, kit: got.append((raw, root, kit.PATS)) or '{"x": 1}')
    monkeypatch.setattr("sys.stdin", io.TextIOWrapper(io.BytesIO(b"{}"), encoding="utf-8"))
    assert eh.main(["after"]) == 0 and capsysbinary.readouterr().out == b'{"x": 1}' and got == [(b"{}", eh.HERE, ("*.py",))]
    monkeypatch.setattr(py_hand, "hook", lambda *a: 1 / 0)
    assert eh.main(["after"]) == 0 and eh.main(["guard"]) == 0 and capsysbinary.readouterr().out == b""


def test_a_hand_fix_goes_through_the_real_hook_scripts(tmp_path):
    """フックの台本そのもので: 頼み → 手で直す → 構文を壊す → 終わろうとすると止まる → 直せば終われる（道具の一式を台に写して通す）。"""
    import os
    import shutil
    import subprocess
    import sys
    from pathlib import Path
    root, tmp = tmp_path / "台", tmp_path / "tmp"
    root.mkdir()
    tmp.mkdir()
    for n in ('excel_hooks.py', 'vbam_pytools.py', 'vbam_testpick.py', 'py_hand.py', 'py_fails.py', 'py_symbols.py', 'py_locate.py'):
        shutil.copy2(Path(eh.__file__).parent / n, root)
    part = root / "part.py"
    part.write_text("LIMIT = 3\n\n\ndef small(x):\n    return x + LIMIT\n", encoding="utf-8")
    (root / "test_part.py").write_text("import part\n\n\ndef test_small():\n    assert part.small(1) == 4\n", encoding="utf-8")
    env = {**os.environ, "TEMP": str(tmp), "TMP": str(tmp), "TMPDIR": str(tmp), "CLAUDE_CODE_SESSION_ID": "bench"}

    def fire(kind, **d):
        r = subprocess.run([sys.executable, str(root / "excel_hooks.py"), *([kind] if kind != "ask" else [])], cwd=root, env=env, capture_output=True,
                           input=json.dumps({"session_id": "bench", "cwd": str(root), **d}).encode("utf-8"), timeout=60)
        assert r.returncode == 0 and not r.stderr, r.stderr.decode("utf-8", "replace")
        return json.dumps(json.loads(r.stdout), ensure_ascii=False) if r.stdout.startswith(b"{") else r.stdout.decode("utf-8")

    def edit(old, new):
        part.write_text(part.read_text(encoding="utf-8").replace(old, new), encoding="utf-8")
        return fire("after", tool_name="Edit", tool_input={"file_path": str(part), "old_string": old, "new_string": new}, tool_response={})
    fire("ask", prompt="part.py の small を直して")
    out = edit("x + LIMIT", "LIMIT + x")
    assert "手直しの後" in out and "1 passed" in out, out
    out = edit("def small(x):", "def small(x:")
    assert "構文が壊れている" in out, out
    assert '"block"' in fire("done", stop_hook_active=False)
    assert "1 passed" in edit("def small(x:", "def small(x):")
    assert '"block"' not in fire("done", stop_hook_active=False)
    row = [json.loads(x) for x in (root / ".py_turns.jsonl").read_text(encoding="utf-8").splitlines()][-1]
    assert (row["kind"], row["reads"], row["fixes"]) == ("done", 0, 3) and row["more"], row


def test_stop_asks_to_go_on_only_when_background_tests_failed(monkeypatch, capsysbinary):
    import io

    import py_hand
    import vbam_pytools
    import vbam_testpick
    marks = []
    monkeypatch.setattr(py_hand, "stop_reason", lambda *a: "")
    monkeypatch.setattr(vbam_pytools, "mark", lambda kind, *a, **k: marks.append(kind))
    for why in ("落ちています", ""):
        monkeypatch.setattr(vbam_testpick, "stop_reason", lambda d, w=why: w if d == {"stop_hook_active": False} else "読めていない")
        monkeypatch.setattr("sys.stdin", io.TextIOWrapper(io.BytesIO(b'{"stop_hook_active": false}'), encoding="utf-8"))
        assert eh.main(["done"]) == 0
        out = capsysbinary.readouterr().out.decode("utf-8")
        assert (json.loads(out) == {"decision": "block", "reason": why}) if why else out == ""
    assert marks == ["done"]                             # 続きを頼んだ回は、まだ終わりの印を付けない


def test_left_excel_is_reported_once_and_users_own_empty_window_is_not(monkeypatch, tmp_path):
    state = tmp_path / "left.json"
    now = {"10": eh.FRAME}                          # 頼みの前からある空の窓（使う人が開いた物）
    monkeypatch.setattr(eh, "empty_excels", lambda: dict(now))
    eh.left_mark("s1", state)
    data = {"session_id": "s1"}
    assert eh.left_reason(data, state, wait=0) == ""
    now["20"] = eh.FRAME                            # この頼みの間に空になった
    assert eh.left_reason({**data, "stop_hook_active": True}, state, wait=0) == ""
    why = eh.left_reason(data, state, wait=0)
    assert "20" in why and "10" not in why
    assert eh.left_reason(data, state, wait=0) == ""    # 同じ物は 2 度言わない
    now["10"] = eh.HIDDEN                           # 閉じても終われず、見えないまま居座る
    eh.left_mark("s1", state)
    assert "10" in eh.left_reason(data, state, wait=0)
    assert eh.left_reason({"session_id": "知らない会話"}, state, wait=0) == ""
    assert eh.left_reason({}, state, wait=0) == ""
