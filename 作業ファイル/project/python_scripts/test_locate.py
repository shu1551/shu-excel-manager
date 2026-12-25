"""頼みの言葉から直す関数を当てる部品（py_locate）を、この道具で使った試験（Excel なし・2026-12-24）。"""
import pytest

import py_locate as loc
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


def test_prefetch_guesses_only_for_tool_fixes(root, monkeypatch):
    """関数の名前が出ない道具の直しには候補を出し、表の仕事・雑談・よその道具の話には出さない。"""
    monkeypatch.setattr(pt, "in_tool_work", lambda *a, **k: False)
    monkeypatch.setattr(loc, "refresh_in_background", lambda r: None)
    monkeypatch.setattr(loc, "MASS", 1)                      # 関数が 4 本だけの偽の道具なので、語の重みは小さく出る
    monkeypatch.setattr(loc, "SURE_BODY", loc.SURE)
    ask = "ツールの子の窓が閉じないのを直して"
    assert "close_child" not in pt.prefetch(ask, root=root)  # 索引がまだ無い初めての回は、待たせずに黙る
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
