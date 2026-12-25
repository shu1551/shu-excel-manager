"""直した所を通る試験を選ぶ・裏で全部を回す部品の試験（Excel なし・2026-12-24）。"""
import json
import os
import shutil
import subprocess
import sys
import time

import pytest

import vbam_testpick as tp

MOD = '''LIMIT = 3


def small(x):
    return x + 1


def uses_limit(x):
    return x > LIMIT


def fresh(x):
    return small(x) * 2


class Box:
    def open_it(self):
        return small(1)
'''
TESTS = '''import vbam_mod


def test_small():
    assert vbam_mod.small(1) == 2


def test_limit():
    assert vbam_mod.uses_limit(4)


def test_box():
    assert vbam_mod.Box().open_it() == 2


def helper():
    return 1


def test_other():
    assert helper() == 1
'''


@pytest.fixture
def tree(tmp_path):
    (tmp_path / "vbam_mod.py").write_text(MOD, encoding="utf-8")
    (tmp_path / "test_mod.py").write_text(TESTS, encoding="utf-8")
    names = ["vbam_mod.py:Box.open_it", "vbam_mod.py:small", "vbam_mod.py:uses_limit"]
    rows = {"test_mod.py::test_small": [0.01, [1]], "test_mod.py::test_limit": [0.01, [2]],
            "test_mod.py::test_box": [0.01, [0, 1]], "test_mod.py::test_other": [0.01, []],
            "test_mod.py::test_gone": [0.01, [1]]}
    (tmp_path / tp.MAP_FILE.name).write_text(json.dumps({"v": 1, "fn": names, "t": rows}), encoding="utf-8")
    return tmp_path


def _pick(tree, old, new, name="vbam_mod.py", **k):
    p = tree / name
    before = p.read_text(encoding="utf-8")
    assert before.count(old) == 1
    after = before.replace(old, new)
    p.write_text(after, encoding="utf-8")
    return tp.pick([(name, before, after)], tree, **k)


def test_pick_only_tests_that_run_the_function(tree):
    r = _pick(tree, "x > LIMIT", "x >= LIMIT")
    assert r["ids"] == ["test_mod.py::test_limit"] and r["funcs"] == ["vbam_mod.py:uses_limit"], r


def test_pick_puts_the_closest_test_first_and_skips_removed_ones(tree):
    r = _pick(tree, "x + 1", "x + 2")
    assert r["ids"] == ["test_mod.py::test_small", "test_mod.py::test_box"], r
    assert _pick(tree, "x + 2", "x + 3", limit=1)["ids"] == ["test_mod.py::test_small"]


def test_pick_constant_goes_to_functions_that_use_it(tree):
    assert _pick(tree, "LIMIT = 3", "LIMIT = 2")["ids"] == ["test_mod.py::test_limit"]


def test_pick_function_without_tests_goes_to_tests_of_its_users(tree):
    """どの試験も通らない関数は、それを使う側の試験へたどる。覚えに無い試験（足したばかり）は本文の名前で当てる。"""
    (tree / "vbam_top.py").write_text("import vbam_mod\n\n\ndef top(x):\n    return vbam_mod.fresh(x)\n", encoding="utf-8")
    (tree / "test_top.py").write_text("import vbam_top\n\n\ndef test_top():\n    assert vbam_top.top(1) == 4\n", encoding="utf-8")
    assert _pick(tree, "small(x) * 2", "2 * small(x)")["ids"] == ["test_top.py::test_top"]


def test_pick_takes_the_direct_test_first_and_never_a_namesake(tree):
    """新しい部品を足したとき、同じ名前の別物（よそのファイルの small）を使う試験を選ばない。直に使う試験は、軽い通りすがりより先。"""
    (tree / "vbam_far.py").write_text("def fresh(x):\n    return 0\n\n\ndef far(x):\n    return fresh(x)\n", encoding="utf-8")
    (tree / "test_far.py").write_text("import vbam_far\n\n\ndef test_far():\n    assert vbam_far.far(1) == 0\n", encoding="utf-8")
    (tree / "test_new.py").write_text("import vbam_mod\n\n\ndef test_fresh():\n    assert vbam_mod.fresh(1) == 4\n    assert vbam_mod.small(1) == 2\n", encoding="utf-8")
    got = tp.pick([("vbam_mod.py", MOD, MOD.replace("small(x) * 2", "2 * small(x)"))], tree, map_path=tree / "map.json")
    assert got["ids"][0] == "test_new.py::test_fresh" and "test_far.py::test_far" not in got["ids"], got


def test_pick_changed_tests_and_their_helpers(tree):
    r = _pick(tree, "assert vbam_mod.uses_limit(4)", "assert vbam_mod.uses_limit(5)", name="test_mod.py")
    assert r["ids"] == ["test_mod.py::test_limit"], r
    r = _pick(tree, "def helper():\n    return 1", "def helper():\n    return 1  # 印", name="test_mod.py")
    assert r["ids"] == ["test_mod.py::test_other"], r


def test_pick_falls_back_to_the_file_of_the_same_name(tmp_path):
    (tmp_path / "vbam_solo.py").write_text("def lonely():\n    return 1\n", encoding="utf-8")
    (tmp_path / "test_solo.py").write_text("import vbam_solo\n", encoding="utf-8")
    assert _pick(tmp_path, "return 1", "return 2", name="vbam_solo.py")["ids"] == ["test_solo.py"]


def test_changed_lines_ignores_the_same_head_and_tail():
    a = [str(i) for i in range(1000)]
    b = a[:500] + ["x", "y"] + a[501:]
    assert tp.changed_lines(a, b) == ({501}, {501, 502})
    assert tp.changed_lines(a, a) == (set(), set())


def _run_bg(root, token="t1", sid="aaaa1111"):
    """道具の写し（この部品と試験 1 本）で、裏の回の本体をその場で走らせる。"""
    shutil.copy2(tp.__file__, root)
    bg = root / "bg.json"
    bg.write_text(json.dumps({"token": "t1", "running": True, "ts": 0, "sid": sid}), encoding="utf-8")
    env = {k: v for k, v in os.environ.items() if k not in ("PYTEST_CURRENT_TEST", "PYTEST_XDIST_WORKER", tp.MAP_ENV)}
    r = subprocess.run([sys.executable, str(root / "vbam_testpick.py"), "--bg", token, str(bg)], cwd=str(root), env=env,
                       capture_output=True, timeout=120, stdin=subprocess.DEVNULL)
    return r.returncode, json.loads(bg.read_text(encoding="utf-8")), bg


def test_background_run_reports_only_new_failures_once_and_learns_the_map(tree, monkeypatch):
    """新しく落ちた試験だけを 1 度知らせる。前の回から落ちている物と、撃ち直すと通る物は言わない。"""
    (tree / "test_flaky.py").write_text(
        "import pathlib\n\n\ndef test_second_time_ok():\n    p = pathlib.Path(__file__).with_name('ran')\n"
        "    ok = p.exists()\n    p.write_text('1')\n    assert ok\n", encoding="utf-8")
    old = json.loads((tree / tp.MAP_FILE.name).read_text(encoding="utf-8"))
    (tree / tp.MAP_FILE.name).write_text(json.dumps({**old, "bad": ["test_mod.py::test_small"]}), encoding="utf-8")
    (tree / "vbam_mod.py").write_text(MOD.replace("x > LIMIT", "x < LIMIT").replace("x + 1", "x + 9"), encoding="utf-8")
    rc, d, bg = _run_bg(tree)
    assert rc == 0 and d["running"] is False and d["rc"] == 1 and not d["first"], d
    assert sorted(x.split()[1] for x in d["fails"]) == ["test_mod.py::test_box", "test_mod.py::test_limit"], d
    assert tp.known_bad(tree / tp.MAP_FILE.name) == {"test_mod.py::test_box", "test_mod.py::test_limit", "test_mod.py::test_small"}
    if tp.CAN_RECORD:                                    # どの関数を通ったかを覚えている
        seen = tp.load_map(tree / tp.MAP_FILE.name)
        assert seen["test_mod.py::test_box"][1] == {"vbam_mod.py:Box.open_it", "vbam_mod.py:small"}, seen
    monkeypatch.setattr(tp, "_sid", lambda: "bbbb2222")
    assert tp.stop_reason({}, bg) == ""                  # ほかの会話の回では止めない
    monkeypatch.setattr(tp, "_sid", lambda: "aaaa1111")
    assert tp.stop_reason({"stop_hook_active": True}, bg) == ""
    why = tp.stop_reason({}, bg)
    assert "test_mod.py::test_limit" in why and "直してから終える" in why, why
    assert tp.stop_reason({}, bg) == "" and tp.bg_note(bg) == ""     # 知らせるのは 1 度だけ


def test_first_background_run_does_not_hold_up_the_turn(tree, monkeypatch):
    """初めての回は、前から落ちていたのかが分からない＝会話は止めず、次の返事で 1 度だけ言う。"""
    (tree / tp.MAP_FILE.name).unlink()
    (tree / "vbam_mod.py").write_text(MOD.replace("x > LIMIT", "x < LIMIT"), encoding="utf-8")
    monkeypatch.setattr(tp, "_sid", lambda: "aaaa1111")
    _, d, bg = _run_bg(tree)
    assert d["first"] and d["rc"] == 1 and tp.stop_reason({}, bg) == ""
    assert "直しの前から" in tp.bg_note(bg) and tp.bg_note(bg) == ""
    _, d, _ = _run_bg(tree)
    assert d["rc"] == 0 and d["n_fail"] == 0, d                      # 2 回目からは黙る


def test_background_run_tells_when_tests_cannot_even_load(tree):
    (tree / "vbam_mod.py").write_text("def small(:\n", encoding="utf-8")
    _, d, bg = _run_bg(tree)
    assert d["rc"] == 1 and not d["first"] and "test_mod.py" in tp.bg_note(bg), d


def test_background_run_quits_when_a_newer_fix_took_over(tree):
    rc, d, _ = _run_bg(tree, token="old")
    assert rc == 1 and d == {"token": "t1", "running": True, "ts": 0, "sid": "aaaa1111"}


def test_background_never_starts_or_stops_from_inside_tests():
    assert tp.bg_start() is False
    before = tp._read_bg(tp.BG)
    tp.bg_cancel()                                       # 裏の回が回す試験が、その回自身を止めない
    assert tp._read_bg(tp.BG) == before
    assert tp.bg_note() == "" and tp.stop_reason({}) == ""


def test_background_result_is_reused_while_nothing_changed(tmp_path):
    """裏で回した結果は、中身が変わらない間はそのまま使う（test="all" だけの撃ち直しを待たせない・2026-12-25）。"""
    (tmp_path / "vbam_x.py").write_text("A = 1\n", encoding="utf-8")
    p = tmp_path / "bg.json"
    d = {"token": "t", "running": False, "ts": time.time(), "sig": tp._sig(tmp_path), "rc": 0, "summary": "9 passed", "sec": 12}
    p.write_text(json.dumps(d), encoding="utf-8")
    assert tp.bg_result(tmp_path, p).startswith("[OK]") and "9 passed" in tp.bg_result(tmp_path, p)
    p.write_text(json.dumps({**d, "rc": 1, "fails": ["FAILED a"], "n_fail": 1, "more": "[期待の書き直し"}), encoding="utf-8")
    out = tp.bg_result(tmp_path, p)
    assert out.startswith("[NG]") and "FAILED a" in out and "期待の書き直し" in out and tp.bg_note(p) == "", out      # 同じ物を 2 度知らせない
    p.write_text(json.dumps({**d, "running": True}), encoding="utf-8")
    assert tp.bg_result(tmp_path, p, wait=0) == ""
    (tmp_path / "vbam_x.py").write_text("A = 22\n", encoding="utf-8")
    p.write_text(json.dumps(d), encoding="utf-8")
    assert tp.bg_result(tmp_path, p) == ""               # 中身が変わったら、前の結果は使わない


def test_undo_stops_the_background_run(tmp_path, monkeypatch):
    """直しを戻したら、その直しで回っていた裏の試験はやめる（戻した物の落ち方を後から知らせない）。"""
    import vba_manager as vm
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    called = []
    monkeypatch.setattr(tp, "bg_cancel", lambda *a, **k: called.append(1))
    (tmp_path / "vbam_x.py").write_text("A = 1\n", encoding="utf-8")
    assert vm.py_fix_core([{"file": "vbam_x.py", "old": "A = 1", "new": "A = 2"}], test="none", root=tmp_path).startswith("[OK]")
    assert not called
    assert vm.py_fix_core(undo=True, root=tmp_path).startswith("[OK]") and called
    assert (tmp_path / "vbam_x.py").read_text(encoding="utf-8") == "A = 1\n"
