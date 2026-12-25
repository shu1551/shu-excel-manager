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


def test_tool_names_with_cell_inside_are_not_sheet_talk():
    """「エクセルマネージャー」は「セル」を含むだけ。道具を直す頼みに、表の手順を差し込まない（2026-12-24）。"""
    assert eh.kinds("エクセルマネージャーの更新登録が遅い") == []
    assert eh.kinds("エクセルマネージャーで表を直して") == ["sheet"]


def test_stop_asks_to_go_on_only_when_background_tests_failed(monkeypatch, capsysbinary):
    import io

    import vbam_pytools
    import vbam_testpick
    marks = []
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
