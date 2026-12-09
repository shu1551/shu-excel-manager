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
