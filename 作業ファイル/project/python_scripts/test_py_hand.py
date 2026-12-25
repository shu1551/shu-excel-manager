# -*- coding: utf-8 -*-
"""py_hand（手で読んだ・手で直したときにも py_inspect / py_fix と同じ効き目を出す）の試験。"""
import json
import os
import time

import pytest

import py_hand as ph

MOD = '''import json

LIMIT = 3


def small(x):
    return x + LIMIT


def big_one(rows):
    """長い関数。"""
    out = []
    for r in rows:
        out.append(small(r))
    total = sum(out)
    if total > 100:
        out.append("多い")
    if total < 0:
        out.append("負")
    text = json.dumps(out)
    head = text[:10]
    tail = text[-10:]
    return head + tail + other_part(text)


def other_part(text):
    return text.upper()
'''
TESTS = '''import mod


def test_big_one_makes_text():
    assert mod.big_one([1]).startswith("[4]")


def test_small():
    assert mod.small(1) == 4
'''


class Kit:
    PATS = ("*.py", "parts/*")

    def __init__(self):
        self.log, self.bgs, self.ids = [{"kind": "ask", "sid": "s"}], 0, ["test_mod.py"]

    def mark(self, kind, **x):
        self.log.append({"kind": kind, "sid": "s", **x})

    def marks(self):
        return self.log

    def pick(self, changes):
        return {"ids": self.ids, "total": len(self.ids), "funcs": [f"{r}:x" for r, _, _ in changes]}

    def bg(self):
        self.bgs += 1
        return True

    def extra(self, items):
        return [], []


@pytest.fixture
def root(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "temp"))
    (tmp_path / "temp").mkdir()
    d = tmp_path / "道具の台"
    d.mkdir()
    (d / "mod.py").write_text(MOD, encoding="utf-8", newline="\n")
    (d / "test_mod.py").write_text(TESTS, encoding="utf-8", newline="\n")
    assert ph.changed(d, Kit.PATS) == []             # 初めの 1 回は写しを取るだけ
    return d


def _edit(root, rel, old, new, tool="Edit"):
    p = root / rel
    s = p.read_bytes().decode("utf-8")
    assert old in s
    p.write_bytes(s.replace(old, new).encode("utf-8"))
    os.utime(p, ns=(time.time_ns(), time.time_ns()))
    return {"tool_name": tool, "tool_input": {"file_path": str(p)}, "duration_ms": 50}


def _old(root, rel, sec):
    t = time.time_ns() - int(sec * 1e9)
    os.utime(root / rel, ns=(t, t))


def test_home_of_a_test_bench_stays_next_to_it(tmp_path, monkeypatch):
    """試験の台の写しは台の隣に置く（%TEMP% の本物の置き場に、試験のたびに溜まっていた・2026-12-25）。"""
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path))
    bench = tmp_path / "run" / "bench"
    bench.mkdir(parents=True)
    assert ph.home(bench).parent == tmp_path.resolve() / "run" / "py_fix_mirror"
    monkeypatch.delenv("PYTEST_CURRENT_TEST")
    assert ph.home(bench).parent == tmp_path.resolve() / "py_fix_mirror"


def test_changed_gives_only_this_hands_work_and_leaves_the_others(root):
    _edit(root, "mod.py", "x + LIMIT", "LIMIT + x")
    assert ph.changed(root, Kit.PATS, lambda rel, m: False) == []       # ほかの会話の手かもしれない: 触らず残す
    got = ph.changed(root, Kit.PATS, lambda rel, m: rel == "mod.py")
    assert [g[0] for g in got] == ["mod.py"] and b"x + LIMIT" in got[0][1] and b"LIMIT + x" in got[0][2], got
    assert ph.changed(root, Kit.PATS, lambda rel, m: True) == []
    _edit(root, "mod.py", "LIMIT + x", "x + LIMIT")
    _old(root, "mod.py", ph.OTHERS_SEC + 60)                             # 古い変わりは黙って覚える
    assert ph.changed(root, Kit.PATS, lambda rel, m: False) == [] and ph.changed(root, Kit.PATS, lambda rel, m: True) == []
    (root / "parts").mkdir()
    (root / "parts" / "a.js").write_text("let a = 1;\n", encoding="utf-8")
    (root / "test_mod.py").unlink()
    got = {rel: (old, new) for rel, old, new in ph.changed(root, Kit.PATS, lambda rel, m: True)}
    assert got["parts/a.js"][0] is None and got["test_mod.py"][1] is None and len(got) == 2, got


def test_register_forgets_only_what_the_tool_wrote_itself(root):
    _edit(root, "mod.py", "x + LIMIT", "LIMIT + x")
    _edit(root, "test_mod.py", "== 4", "== 4  # 四")
    ph.register(root, Kit.PATS, [root / "mod.py", root.parent / "よそ.py"])
    assert [g[0] for g in ph.changed(root, Kit.PATS, lambda rel, m: True)] == ["test_mod.py"]


def test_hand_edit_runs_the_second_half_of_py_fix(root):
    kit = Kit()
    data = _edit(root, "mod.py", "x + LIMIT", "x + LIMIT + len(re.findall('a', 'b'))")
    out = ph.after(data, root, kit, "s")
    assert "2 passed" in out and "import re" in (root / "mod.py").read_text(encoding="utf-8") and "[NG]" not in out, out
    assert "足した" in out and kit.bgs == 1 and kit.log[-1]["kind"] == "hand" and kit.log[-1]["ok"], (out, kit.log)
    last = json.loads((root.parent / "temp" / "py_fix_backup" / root.name / "last.json").read_text(encoding="utf-8"))
    assert last["files"][0]["path"] == str(root / "mod.py") and "x + LIMIT\n" in open(last["files"][0]["backup"], encoding="utf-8").read()
    assert ph.after(data, root, kit, "s") == ""                         # 足した import の分を、次の手直しに数えない


def test_hand_edit_that_breaks_things_is_told_with_the_place_and_kept_until_fixed(root):
    kit = Kit()
    out = ph.after(_edit(root, "mod.py", "    return text.upper()", "    return text.upper("), root, kit, "s")
    assert "構文が壊れている" in out and "L27> " in out and kit.bgs == 0 and not kit.log[-1]["ok"], out
    why = ph.stop_reason({}, root, "s")
    assert "mod.py" in why and ph.stop_reason({}, root, "s") == "", why        # 1 度だけ
    ph.after(_edit(root, "mod.py", "    return text.upper(", "    return text.lower()"), root, kit, "s")
    assert ph.stop_reason({}, root, "s") == ""
    out = ph.after(_edit(root, "mod.py", "x + LIMIT", "x + LIMIT + 1"), root, kit, "s")
    assert "期待の書き直し 1 か所" in out and "test_big_one_makes_text — test_mod.py:L5" in out and '{"accept": "all"}' in out, out
    assert ph.stop_reason({"stop_hook_active": True}, root, "s") == "" and "mod.py" in ph.stop_reason({}, root, "s")


def test_shell_edit_is_caught_and_crlf_damage_is_undone(root):
    kit = Kit()
    p = root / "mod.py"
    s = p.read_text(encoding="utf-8").replace("text.upper()", "text.lower()")
    p.write_bytes(s.replace("\n", "\r\n").encode("utf-8"))
    data = {"tool_name": "Bash", "tool_input": {"command": "py ../直す.py"}, "duration_ms": 900, "cwd": str(root)}
    out = ph.after(data, root, kit, "s")
    assert "元の LF に戻した" in out and b"\r\n" not in p.read_bytes() and "（+1 −1）" in out, out
    # 見ただけの手・同期は、直しに数えない
    _edit(root, "mod.py", "text.lower()", "text.upper()")
    assert ph.after({**data, "tool_input": {"command": "ls"}}, root, kit, "s") == ""
    assert ph.after({**data, "tool_input": {"command": "py sync_tools.py --from repo"}}, root, kit, "s") == ""
    assert ph.after(data, root, kit, "s") == "" and kit.bgs == 1


def test_hand_reads_get_addresses_and_one_ready_call(root):
    kit = Kit()
    lines = MOD.split("\n")
    sed = {"tool_name": "Bash", "tool_input": {"command": "sed -n 10,16p mod.py"}, "cwd": str(root),
           "tool_response": {"stdout": "\n".join(lines[9:16]), "stderr": ""}}
    out = ph.after(sed, root, kit, "s")
    assert "mod.py:big_one は L10-23（見えたのは L10-16）" in out and "mod.py:small L6-7" in out, out
    assert "test_mod.py:test_big_one_makes_text" in out and 'py_inspect(["mod.py:big_one", "mod.py:small"' in out, out
    grep = {"tool_name": "Grep", "tool_input": {"pattern": "other_part", "path": str(root)},
            "tool_response": {"mode": "content", "content": "mod.py:23:    return head + tail + other_part(text)\nmod.py:26:def other_part(text):"}}
    out = ph.after(grep, root, kit, "s")
    assert "読むのは 2 回目" in out and "mod.py:small" not in out, out         # もう知らせた物は繰り返さない
    assert kit.log[-1]["rel"] == "見た関数の残り", kit.log
    # よそのフォルダの同じ名前・試験の出力・道具の話でない手には何も添えない
    away = {**sed, "cwd": str(root.parent), "tool_input": {"command": "sed -n 10,16p other/mod.py"}}
    assert ph.after(away, root, kit, "s") == ""
    assert ph.after({**sed, "tool_input": {"command": "py -m pytest test_mod.py"}}, root, kit, "s") == ""
    read = {"tool_name": "Read", "tool_input": {"file_path": str(root / "mod.py")},
            "tool_response": {"type": "text", "file": {"startLine": 26, "numLines": 2, "content": "…"}}}
    assert ph.shown("Read", read["tool_input"], read["tool_response"], root) == {"mod.py": {26, 27}}


def test_addresses_follow_real_use_not_the_same_word(root):
    """番地に出すのは、本当に使っている物・本当に使っている試験だけ（同じ語が出るだけの物は出さない・2026-12-25）。"""
    (root / "gui.py").write_text("class W:\n    def small(self):\n        return 1\n\n    def go(self):\n        return self.small() + self.root.big_one(0)\n", encoding="utf-8")
    (root / "test_gui.py").write_text("import gui\n\n\ndef test_w():\n    small = 'big_one'\n    assert gui.W().small() == 1, small\n", encoding="utf-8")
    (root / "test_alias.py").write_text("import mod as m\n\n\ndef test_patch(monkeypatch):\n    monkeypatch.setattr(m, 'small', None)\n", encoding="utf-8")
    ph.index(root, [p.name for p in root.glob("*.py")])
    lines = (root / "mod.py").read_text(encoding="utf-8").split("\n")
    out = "\n".join(lines[:26])                         # 短い行・空の行まで続けて並んでいれば、全部見えたと数える
    seen = ph.shown("Bash", {"command": f"head -26 {root.name}/mod.py"}, {"stdout": out}, root, str(root))
    assert seen == {"mod.py": set(range(1, 27))}, seen
    got = ph.places({"mod.py": set(range(1, 24))}, root, set())
    assert not got["part"] and [x[1] for x in got["use"]] == ["other_part"], got
    assert got["tests"] == [("test_mod.py", "test_big_one_makes_text"), ("test_mod.py", "test_small"), ("test_alias.py", "test_patch")], got["tests"]


def test_calls_show_what_a_function_really_uses_with_args_and_values(root):
    (root / "gui.py").write_text('import mod as m\n\nWIDE = 3\n\n\nclass W:\n    def small(self, a, *, b=1):\n        """小さい方。\n        2 行目"""\n        return a\n\n'
                                 '    def go(self, text):\n        text.small()\n        return self.small(WIDE) + m.small(1) + m.LIMIT\n', encoding="utf-8")
    assert ph.calls(root, "gui.py", "W.go") == ["gui.py:L7 W.small(self, a, *, b=1) — 小さい方。", "mod.py:L6 small(x)", "gui.py:L3 WIDE = 3",
                                                "mod.py:L3 LIMIT = 3"], ph.calls(root, "gui.py", "W.go")
    assert ph.calls(root, "gui.py", "W.small") == [] and ph.calls(root, "無い.py", "f") == []


def test_near_tests_picks_only_the_tests_that_use_the_change(root):
    (root / "top.py").write_text("import mod\n\n\ndef run():\n    return mod.other_part('a')\n\n\nclass C:\n    def step(self):\n        return 1\n", encoding="utf-8")
    (root / "test_top.py").write_text("import top\n\n\ndef test_run():\n    assert top.run() == 'A'\n\n\ndef test_step(c=None):\n    assert (c or top.C()).step() == 1\n", encoding="utf-8")
    new = MOD.replace("text.upper()", "text.upper() ")
    (root / "mod.py").write_text(new, encoding="utf-8", newline="\n")
    got = ph.near_tests(root, [("mod.py", MOD, new)])
    assert got["funcs"] == ["mod.py:other_part"] and got["ids"] == ["test_mod.py::test_big_one_makes_text", "test_top.py::test_run"], got
    old = (root / "top.py").read_text(encoding="utf-8")
    (root / "top.py").write_text(old.replace("return 1", "return 1 + 0"), encoding="utf-8")
    assert ph.near_tests(root, [("top.py", old, old.replace("return 1", "return 1 + 0"))])["ids"] == ["test_top.py::test_step"]
    t = TESTS.replace("== 4", "== 4 + 0")
    (root / "test_mod.py").write_text(t, encoding="utf-8", newline="\n")
    assert ph.near_tests(root, [("test_mod.py", TESTS, t)])["ids"] == ["test_mod.py::test_small"]


def test_tests_of_tells_how_far_and_through_what(root):
    """直に使う試験と、使っている側の関数を通して当たる試験。何段たどったかと、通った関数の名前が付く（読む道具の「関連テスト」）。"""
    got = ph.tests_of(root, "mod.py", "small")
    assert got["test_mod.py::test_small"][0] == 0 and got["test_mod.py::test_small"][3] == "small", got
    assert got["test_mod.py::test_big_one_makes_text"][0] == 1 and got["test_mod.py::test_big_one_makes_text"][3] == "big_one", got
    assert set(ph.tests_of(root, "mod.py", "other_part")) == {"test_mod.py::test_big_one_makes_text"} and ph.tests_of(root, "mod.py", "no_such") == {}


def test_trial_by_hand_is_kept_for_run_again(root):
    kit = Kit()
    (root.parent / "試し 1.py").write_text("print(1)\n", encoding="utf-8")
    data = {"tool_name": "Bash", "tool_input": {"command": f'cd "{root.parent.as_posix()}" && KIND=E timeout 90 py "試し 1.py" 3 2>&1 | tail -5'},
            "cwd": str(root), "tool_response": {"stdout": "1"}}
    assert ph.after(data, root, kit, "s") == ""                         # 直しの前の試し撃ちには添えない
    kit.mark("fixed", ok=True)
    assert 'run="again"' in ph.after(data, root, kit, "s") and ph.after(data, root, kit, "s") == ""
    assert ph.last_run(root, "s") == f'KIND=E "{root.parent / "試し 1.py"}" 3', ph.last_run(root, "s")
    assert ph.trial_line("py - <<'E'\nprint(1)\nE", str(root)) == "" and ph.trial_line("py -m pytest a.py", str(root)) == ""


def test_same_part_of_the_other_manager_is_fixed_too(root, tmp_path):
    other = tmp_path / "もう一方"
    other.mkdir()
    body = MOD * 2
    (other / "same.py").write_bytes(body.replace("\n", "\r\n").encode("utf-8"))
    (other / "own.py").write_text(body + "# 別に育った\n", encoding="utf-8")
    (other / "test_same.py").write_text("def test_a():\n    import same\n    assert same.LIMIT == 5\n", encoding="utf-8")
    ph._save(ph._roots_file(), {str(root.resolve()): ["*.py"], str(other): ["*.py"], str(tmp_path / "無い"): ["*.py"]})
    new = body.replace("LIMIT = 3", "LIMIT = 5")
    for name in ("same.py", "own.py", "mod.py"):              # py_fix は、書いた後に渡す
        (root / name).write_text(new, encoding="utf-8")
    out = ph.share(root, [("same.py", body, new), ("own.py", body, new), ("mod.py", body, new)])
    assert len(out) == 1 and "same.py も同じ中身" in out[0] and "1 passed" in out[0] and "own.py" not in out[0], out
    assert (other / "same.py").read_bytes() == new.replace("\n", "\r\n").encode("utf-8")


def test_a_fix_that_failed_first_reaches_the_other_manager_later(root, tmp_path):
    """落ちた回の分は写さずに覚えておき、次に通った直し（別のファイルの直しでも・手直しでも）でまとめて写す。食い違いは知らせる。"""
    other = tmp_path / "もう一方"
    other.mkdir()
    body = MOD * 2
    for name in ("same.py", "twin.py"):
        (root / name).write_text(body, encoding="utf-8")
        (other / name).write_text(body, encoding="utf-8")
    ph._save(ph._roots_file(), {str(root.resolve()): ["*.py"], str(other): ["*.py"]})
    one, two = body.replace("LIMIT = 3", "LIMIT = 4"), body.replace("LIMIT = 3", "LIMIT = 5")
    (root / "same.py").write_text(one, encoding="utf-8")
    assert ph.share(root, [("same.py", body, one)], ok=False) == [] and (other / "same.py").read_text(encoding="utf-8") == body
    (root / "same.py").write_text(two, encoding="utf-8")
    out = ph.share(root, [("same.py", one, two)])
    assert "same.py も同じ中身" in out[0] and (other / "same.py").read_text(encoding="utf-8") == two, out
    (root / "same.py").write_text(one, encoding="utf-8")              # 道具の外で変わった分も、次の直しのときに写す
    assert "same.py も同じ中身" in ph.share(root, [("mod.py", MOD, MOD + "# x\n")])[0]
    (other / "twin.py").write_text(body + "# 向こうで直した\n", encoding="utf-8")
    (root / "twin.py").write_text(two, encoding="utf-8")
    out = ph.share(root, [("twin.py", body, two)])
    assert len(out) == 1 and "食い違っている" in out[0] and "向こうで直した" in (other / "twin.py").read_text(encoding="utf-8"), out
    assert ph.share(root, [("mod.py", MOD, MOD + "# x\n")]) == []       # 食い違いは、その物を直したときだけ言う


def test_a_part_fixed_by_hand_reaches_the_other_manager(root, tmp_path):
    other = tmp_path / "もう一方"
    other.mkdir()
    body = (root / "mod.py").read_text(encoding="utf-8") + "# " + "同じ部品" * 120 + "\n"
    (root / "mod.py").write_text(body, encoding="utf-8")
    (other / "mod.py").write_text(body, encoding="utf-8")
    kit = Kit()
    ph.changed(root, kit.PATS)
    ph._save(ph._roots_file(), {str(root.resolve()): ["*.py"], str(other): ["*.py"]})
    out = ph.after(_edit(root, "mod.py", "x + LIMIT", "LIMIT + x"), root, kit, "s")
    assert "mod.py も同じ中身" in out and "LIMIT + x" in (other / "mod.py").read_text(encoding="utf-8"), out


def test_tally_counts_moves_and_says_why_they_grew():
    def rows(*ks):
        return [{"sid": "s", **(k if isinstance(k, dict) else {"kind": k})} for k in ks]
    assert ph.tally(rows("inspect"), "s") is None
    t = ph.tally(rows("ask", "inspect", "done", "ask", "inspect", {"kind": "read", "rel": "見た関数の残り"}, "fix",
                      {"kind": "fixed", "why": "test"}, {"kind": "fixed", "ok": True}, {"kind": "ran", "ok": False}, "read",
                      {"kind": "hand", "ok": True}), "s")
    assert (t["reads"], t["fixes"]) == (2, 3), t
    assert t["why"] == ["読み足し: 見た関数の残り", "直し足し: 試験が落ちた", "直し足し: 試し撃ちが落ちた"], t
    assert ph.moves_note(rows("ask", "inspect"), "s", "read") == "" and "2 回目" in ph.moves_note(rows("ask", "read", "inspect"), "s", "read")
    done = [{"kind": "done", "reads": 1, "fixes": 1}, {"kind": "done", "reads": 3, "fixes": 2, "more": ["直し足し: 試験が落ちた"] * 2}, {"kind": "done"}]
    assert ph.two_moves(done) == {"n": 2, "two": 1, "why": [("直し足し: 試験が落ちた", 1)]}
    assert ph.plan_line(done) == ph.PLAN and "2 手で済んだのは 2 件" in ph.plan_line(done * 2)


def test_two_move_turns_are_counted_day_by_day():
    day = lambda d: time.mktime((2026, 12, d, 12, 0, 0, 0, 0, -1))      # noqa: E731
    rows = [{"kind": "done", "reads": 2, "fixes": 3, "ts": day(24)}, {"kind": "done", "reads": 1, "fixes": 1, "ts": day(25)},
            {"kind": "done", "fixes": 1, "ts": day(25)}, {"kind": "done", "ts": day(25)}]
    assert ph.by_day(rows) == "日ごと（2 手までで済んだ頼み/直した頼み）: 12/24 0/1・12/25 2/2" and ph.by_day([]) == ""


def test_hook_returns_context_json_or_nothing(root):
    kit = Kit()
    data = {**_edit(root, "mod.py", "x + LIMIT", "LIMIT + x"), "hook_event_name": "PostToolUse"}
    out = json.loads(ph.hook(json.dumps(data, ensure_ascii=False).encode("utf-8"), root, kit, "s"))["hookSpecificOutput"]
    assert out["hookEventName"] == "PostToolUse" and "手直しの後" in out["additionalContext"], out
    assert ph.hook(b'{"tool_name": "Bash", "tool_input": {"command": "ls"}}', root, kit, "s") == ""


def test_trial_line_multiple_commands_after_cd(tmp_path):
    sub = tmp_path / "sub"
    sub.mkdir()
    (sub / "a.py").write_text("print(1)\n", encoding="utf-8")
    (sub / "b.py").write_text("print(2)\n", encoding="utf-8")
    got = ph.trial_line("cd sub && py a.py && py b.py", str(tmp_path))
    assert str((sub / "a.py").resolve()) in got
    assert str((sub / "b.py").resolve()) in got


def test_uses_dotted_import_without_alias():
    import ast
    tree = ast.parse("import os.path\ndef f():\n    return os.getcwd()\n")
    uses = ph._uses(tree, "m", {"f"}, set())
    assert "os:getcwd" in uses["f"]
