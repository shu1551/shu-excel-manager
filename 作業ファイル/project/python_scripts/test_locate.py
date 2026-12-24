"""頼みの言葉から直す関数を当てる部品の試験（Excel なし・2026-12-24）。"""
import json

import pytest

import vbam_locate as loc
import vbam_pytools as pt

MOD = '''def close_child(win):
    """決定で開いた子の窓を閉じる。"""
    return win.close()


def draw_border(rng):
    # 罫線を引く。二重に引かない
    return rng


def cmd_tidy(args):
    """表の列幅と罫線をそろえる。"""
    return draw_border(args)


def build_parser():
    """子の窓・罫線・列幅の全部の語が出る（配線なので候補にしない）。"""
    sub = None
    sub.add_parser("tidy", help="仕上げ: 見出し・列幅をそろえる")
    return {"tidy": cmd_tidy}
'''


@pytest.fixture
def root(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    (tmp_path / "tmp").mkdir()
    r = tmp_path / "tools"
    r.mkdir()
    (r / "vbam_mod.py").write_text(MOD, encoding="utf-8")
    return r


def _names(text, root, **k):
    return [h["name"] for h in loc.candidates(text, root, **k)["hits"]]


def test_tokens_split_names_and_japanese():
    t = loc.tokens("html-form-test の子の窓が閉じない")
    assert {"html", "form", "test", "=html_form_test"} <= set(t) and "の窓" in t and "じな" not in t


def test_candidates_by_words_comments_and_command_name(root):
    assert loc.is_ready(root) is False
    assert loc.refresh(root) == 1 and loc.refresh(root) == 0
    assert loc.is_ready(root) is True
    assert _names("子の窓が閉じないのを直して", root)[0] == "close_child"
    assert _names("罫線が二重に引かれる", root)[0] == "draw_border"
    assert _names("tidy がおかしい", root)[0] == "cmd_tidy"
    assert "build_parser" not in _names("子の窓と罫線と列幅", root)
    assert loc.candidates("今日の天気", root)["sure"] == 0.0


def test_refresh_only_rereads_changed_files_and_show_uses_todays_lines(root):
    (root / "vbam_two.py").write_text("def other():\n    return 1\n", encoding="utf-8")
    assert loc.refresh(root) == 2
    p = root / "vbam_mod.py"
    p.write_text("# 頭に 1 行\n" + MOD, encoding="utf-8")
    assert "vbam_mod.py:L2-L4 close_child" in loc.show(loc.candidates("子の窓が閉じない", root), root)   # 索引が古くても番地は今
    assert loc.refresh(root) == 1
    (root / "vbam_two.py").unlink()
    loc.refresh(root)
    assert "other" not in _names("other を直す", root)


def test_past_fixes_teach_where_to_look(root):
    """言葉だけでは当たらない頼みも、似た題のときに直した関数を上に出す。"""
    loc.refresh(root)
    assert "close_child" not in _names("モーダルが残る", root)
    past = [("モーダルが残る不具合を直した", ["vbam_mod.py:close_child"]), ("別の話", ["vbam_mod.py:draw_border"])]
    r = loc.candidates("モーダルが残ったまま", root, past=past)
    assert r["hits"][0]["name"] == "close_child" and r["like"][0][0].startswith("モーダル"), r
    assert "前の似た直し: 「モーダルが残る不具合を直した」→ close_child" in loc.show(r, root)


def test_remember_keeps_only_titles_and_functions(tmp_path):
    p = tmp_path / "h.jsonl"
    loc.remember("題 1", ["a.py:f", "a.py:build_parser", "test_a.py:test_x"], p)
    loc.remember("題 1", ["a.py:f"], p)                      # 同じ物は続けて足さない
    loc.remember("題 2", ["a.py:main"], p)                   # 配線だけの直しは覚えない
    assert [json.loads(x) for x in p.read_text(encoding="utf-8").splitlines()] == [{"t": "題 1", "f": ["a.py:f"]}]
    assert loc.history(p) == [("題 1", ["a.py:f"])]


def test_prefetch_guesses_only_for_tool_fixes(root, monkeypatch):
    """関数の名前が出ない道具の直しには候補を出し、表の仕事・雑談・よその道具の話には出さない。"""
    monkeypatch.setattr(pt, "in_tool_work", lambda *a, **k: False)
    monkeypatch.setattr(loc, "refresh_in_background", lambda r: None)
    monkeypatch.setattr(pt, "SURE", 0.1)                     # 関数が 4 本だけの偽の道具なので、確かさは低く出る
    ask = "ツールの子の窓が閉じないのを直して"
    assert pt.prefetch(ask, root=root) == ""                 # 索引がまだ無い初めての回は、待たせずに黙る
    loc.refresh(root)
    out = pt.prefetch(ask, root=root)
    assert "### vbam_mod.py:L1-L3 (close_child)" in out and "py_fix" in out and len(out) <= pt.GUESS_LIMIT, out
    assert "cmd_tidy" in pt.prefetch("tidy で列幅がおかしいのを直して", root=root)      # コマンドの名前が出て困りごとなら道具の話
    for other in ("tidy で表を直して", "この表の罫線を直して", "子の窓が閉じないのを直して", "ツールの説明を聞かせて", "GAS のツールの子の窓が閉じないのを直して",
                  "<task-notification>ツールの子の窓が閉じないのを直した</task-notification>"):
        assert pt.prefetch(other, root=root) == "", other
    monkeypatch.setattr(pt, "in_tool_work", lambda *a, **k: True)     # 道具を直している会話の続きなら、道具と言わなくても出す
    assert "close_child" in pt.prefetch("子の窓が閉じないのを直して", root=root)


def test_inspect_takes_the_request_itself(root):
    out = pt.inspect(["子の窓が閉じない"], root=root)
    assert "候補" in out and "### vbam_mod.py:L1-L3 (close_child)" in out, out


# 普段の言い方 → 直す所。名前が変わった関数は飛ばす（名前替えで試験を直さなくて済むように）
EXAM = [("アドインの更新登録が遅い", "cmd_register_addin"), ("tidy で列幅が狭すぎる", "cmd_tidy"),
        ("フォームのボタンを外から押しても反応しない", "cmd_form_click"), ("循環参照の誤爆を減らして", "check_circular_references"),
        ("聞き違いを直す所がおかしい", "_fix_heard"), ("呼び出し台帳の集計を見やすく", "cmd_stats"),
        ("行を消すと VLOOKUP の列番号がずれる", None), ("py_fix の返事を短く", "_py_fix_run"),
        ("シートのレントゲンで合計行を間違える", None), ("CSV を開くと先頭の 0 が消える", None)]


def test_everyday_words_reach_the_right_function():
    """本物の道具で、普段の言い方から直す所が上から 5 つに入る（前の直しの覚えは使わない）。"""
    import ast
    names = {n.name for p in loc._sources(loc.HERE).values() for n in ast.parse(p.read_text(encoding="utf-8-sig")).body
             if isinstance(n, loc._DEFS)}
    loc.refresh()
    asked = [(q, f) for q, f in EXAM if f in names]
    miss = [(q, f) for q, f in asked if f not in [h["name"] for h in loc.candidates(q, k=5, past=[])["hits"]]]
    assert len(miss) * 5 <= len(asked), miss                 # 8 割は当たる
