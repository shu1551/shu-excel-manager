# -*- coding: utf-8 -*-
"""py_fails（落ちた試験の材料・期待の書き直しの下書き）の試験。"""
import json
import re

import pytest

import py_fails as pf

MOD = '''def label(kind):
    return {"a": "あか", "b": "あお", "c": "きいろ"}[kind]


def page(n):
    return "<html>" + "<p class='x'>前置き</p>" * 50 + f'<button data-n="{n}" title="送る">送信する</button></html>'


def rows():
    return ["頭", "Case vbKeyReturn", 'x("__ime") = "off"']


def boom(x):
    y = x + 1
    return y / 0
'''

TESTS = '''import mod
import pytest


def test_two_stale_values_in_one_test():
    # 日本語の後ろでも位置がずれない
    assert (mod.label("a"), 1) == ("赤", 1)
    assert mod.rows() == ["頭",      # 覚え書き
                          "Case vbKeyReturn",
                          'x("__ime") = "on"']
    assert "きいろ" in mod.label("c")


def test_piece_of_a_long_text():
    out = mod.page(3)
    assert '<button data-n="3">送信する</button>' in out, out


@pytest.mark.parametrize("k, want", [("a", "あか"), ("b", "青")])
def test_table(k, want):
    assert mod.label(k) == want


def test_kinds():
    assert set("ab") | {"c"} == {"a", "b"}


def test_real_failure():
    before = 41
    assert mod.boom(before) == 42


def test_not_a_written_value():
    want = mod.label("a") + "x"
    assert mod.label("a") == want
'''


def _put(tmp_path):
    (tmp_path / "mod.py").write_text(MOD, encoding="utf-8")
    (tmp_path / "test_mod.py").write_text(TESTS, encoding="utf-8")
    return tmp_path


def test_nearest_finds_the_changed_piece_in_long_text():
    text = "<p>" + "前置き" * 300 + '<button data-n="3" title="送る">送信する</button><i>後ろ</i>'
    assert pf.nearest('<button data-n="3">送信する</button>', text) == '<button data-n="3" title="送る">送信する</button>'
    assert pf.nearest('TB_空に(状, "a", 並び)', '前の行\r\n    TB_空に(状, "a", 並び, True)\r\n次') == 'TB_空に(状, "a", 並び, True)'
    assert pf.nearest("どこにも無い文です", "abc def ghi") == "" and pf.nearest("", "abc") == ""


def test_stale_expectations_come_back_as_numbered_drafts_that_pass(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path))
    root = tmp_path / "道具"
    root.mkdir()
    _put(root)
    rc, out = pf.run_tests(["test_mod.py"], root)
    assert rc == 1, out
    got = pf.explain(out, root)
    assert "[期待の書き直し 5 か所]" in got and "4 本が通ることまで確かめた" in got, got
    assert "test_two_stale_values_in_one_test" in got and not list(root.glob(pf.COPY + "*")), got
    # 書き直しでは済まない物は、前の行・両辺・道具の側の行まで出る
    stuck = got.split("書き直しでは済まない物")[1]
    assert "test_real_failure" in stuck and "before = 41" in stuck and "L15> " in stuck and "ZeroDivisionError" in stuck, stuck
    assert "test_not_a_written_value" in stuck and "左: 'あか'" in stuck and "右: 'あかx'" in stuck, stuck
    # 番号で受け入れると old/new に開き、そのとおり書けば通る
    edits, why = pf.open_accept([{"accept": "all"}, {"file": "a.py", "old": "x", "new": "y"}], root)
    assert not why and len(edits) == 6 and edits[-1]["file"] == "a.py", edits
    text = (root / "test_mod.py").read_text(encoding="utf-8")
    for e in edits[:-1]:
        assert text.count(e["old"]) == 1, e
        text = text.replace(e["old"], e["new"])
    assert '# 覚え書き' in text and '("あか", 1)' in text and '{"a", "b", "c"}' in text, text
    (root / "test_mod.py").write_text(text, encoding="utf-8")
    rc, out = pf.run_tests(["test_mod.py"], root)
    assert re.findall(r"^FAILED \S+::(\w+)", out, re.M) == ["test_real_failure", "test_not_a_written_value"], out


def test_accept_needs_a_draft_with_that_number(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path))
    assert "下書きがありません" in pf.open_accept([{"accept": "all"}], tmp_path)[1]
    assert "0 本" in pf.open_accept([{"accept": 1}], tmp_path)[1]
    (tmp_path / "t.py").write_text("a = 1\n", encoding="utf-8")
    keep = pf._keep_file(tmp_path)
    keep.parent.mkdir(parents=True)
    keep.write_text(json.dumps({"ts": 9e9, "drafts": [{"file": "t.py", "old": "a", "new": "b", "line": 3, "in": "f"}]}), encoding="utf-8")
    assert pf.open_accept([{"accept": 1}], tmp_path) == ([{"file": "t.py", "old": "a", "new": "b", "line": 3}], "")
    for bad in (2, 0, "x", [1, 9]):
        assert "ありません" in pf.open_accept([{"accept": bad}], tmp_path)[1], bad
    plain = [{"file": "t.py", "old": "a", "new": "b"}]
    assert pf.open_accept(plain, tmp_path) == (plain, "") and not pf.wants_rewrite(plain) and not pf.wants_rewrite([{"accept": 1}])
    # "all" は、まだ書いていない下書きだけ。ほかの直しと並んでいれば、下書きが無くても通す（この直しで古くなる分を書き直してよい、の印）
    assert pf.open_accept([*plain, {"accept": "all"}], tmp_path)[0] == [*plain, {"file": "t.py", "old": "a", "new": "b", "line": 3}]
    (tmp_path / "t.py").write_text("1\n", encoding="utf-8")
    assert pf.open_accept([*plain, {"accept": "all"}], tmp_path) == (plain, "") and pf.wants_rewrite([*plain, {"accept": "all"}])


def test_rewrite_now_writes_the_tests_and_adds_them_to_the_undo_record(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path))
    root = tmp_path / "台"
    root.mkdir()
    (root / "mod.py").write_text("def f():\n    return 2\n", encoding="utf-8")
    (root / "test_mod.py").write_bytes(b"import mod\r\n\r\n\r\ndef test_f():\r\n    assert mod.f() == 1\r\n")
    last = tmp_path / "last.json"
    last.write_text(json.dumps({"files": [{"path": str(root / "mod.py"), "backup": "x"}]}), encoding="utf-8")
    got = pf.look(pf.run_tests(["test_mod.py"], root)[1], root)
    assert got["drafts"] and not got["stuck"], got
    out = pf.rewrite_now(got, root, last)
    assert out.startswith("[OK]") and "== 1  →  " in out and (root / "test_mod.py").read_bytes().endswith(b"== 2\r\n"), out
    files = json.loads(last.read_text(encoding="utf-8"))["files"]
    assert len(files) == 2 and open(files[1]["backup"], "rb").read().endswith(b"== 1\r\n"), files


@pytest.mark.parametrize("line, rec, want", [
    ("    assert f() == '''一\n二\n'''", {"op": "==", "l": "'一\\n三\\n'", "r": "'一\\n二\\n'"}, "    assert f() == '''一\n三\n'''"),
    ('    assert "it is" == f()', {"op": "==", "l": "'it is'", "r": '"it\'s"'}, '    assert "it\'s" == f()'),
    ("    assert f() == (1,)", {"op": "==", "l": "(1, 2)", "r": "(1,)"}, "    assert f() == (1, 2)"),
    ("    assert f() == {'a': [1, 'x'], 'b': 2}", {"op": "==", "l": "{'a': [1, 'y'], 'b': 2}", "r": "{'a': [1, 'x'], 'b': 2}"},
     "    assert f() == {'a': [1, 'y'], 'b': 2}"),
    ("    assert f() is None", {"op": "is", "l": "1", "r": "None"}, ""),
    ("    assert f() == g()", {"op": "==", "l": "1", "r": "2"}, ""),
    ("    assert f() == 0", {"op": "==", "l": "<object at 0x1>", "r": "0"}, ""),
])
def test_draft_keeps_the_way_it_was_written(line, rec, want):
    text = "def test_a():\n" + line + "\n"
    assert pf.draft({**rec, "frames": [["t.py", 2, "test_a"]]}, text) == (f"def test_a():\n{want}\n" if want else "")


def test_settle_handles_line_count_change_in_same_file(tmp_path):
    (tmp_path / "test_shift.py").write_text(
        'def test_one():\n'
        '    assert "a" == """\n'
        'x\n'
        'y\n'
        '"""\n'
        'def test_two():\n'
        '    assert 2 == 1\n',
        encoding="utf-8",
    )
    texts, stuck, passed = pf.settle(["test_shift.py::test_one", "test_shift.py::test_two"], tmp_path, budget=20.0)
    assert not stuck
    assert passed >= 2
    assert 'assert 2 == 2' in texts["test_shift.py"][1]


def test_run_tests_stashes_failures_to_skip_rerun(tmp_path, monkeypatch):
    (tmp_path / "test_fast.py").write_text("def test_ng():\n    raise RuntimeError('boom')\n", encoding="utf-8")
    rc, out = pf.run_tests(["test_fast.py"], tmp_path)
    assert rc != 0
    called = []
    monkeypatch.setattr(pf, "_collect", lambda *a, **k: called.append(1) or [])
    got = pf.look(out, tmp_path)
    assert not called and got["stuck"]
