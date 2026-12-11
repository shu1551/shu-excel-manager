import json

import vbam_pytools as pt


def _tree(tmp_path):
    (tmp_path / "vbam_mod.py").write_text(
        "def wrap_it(x):\n    return inner_one(x)\n\n\ndef inner_one(x):\n    return x + 1\n\n\n"
        "class Box:\n    def open_it(self):\n        return wrap_it(1)\n", encoding="utf-8")
    (tmp_path / "test_mod.py").write_text(
        "import vbam_mod\n\n\ndef test_wrap():\n    assert vbam_mod.wrap_it(1) == 2\n", encoding="utf-8")
    return tmp_path


def test_prefetch_inserts_def_callee_and_test_sample(tmp_path):
    root = _tree(tmp_path)
    out = pt.prefetch("wrap_it を直して試験を足して", root=root)
    assert "### vbam_mod.py:L1-L2 (wrap_it)" in out and "(inner_one)" in out
    assert "当たる試験の 1 本" in out and "L1: import vbam_mod" in out and "L4: def test_wrap():" in out
    assert pt.prefetch("表を整えて", root=root) == ""


def test_prefetch_skips_other_tools_request(tmp_path):
    root = _tree(tmp_path)
    assert pt.prefetch("gas_hooks.py の wrap_it を直して", root=root) == ""     # ここに無い .py の名指し
    assert pt.prefetch("GAS マネージャーの wrap_it を直して", root=root) == ""   # GAS の話
    assert pt.prefetch("Excel マネージャーの vbam_mod.py の wrap_it を直して", root=root) != ""


def test_inspect_name_method_and_range(tmp_path):
    root = _tree(tmp_path)
    out = pt.inspect(["wrap_it", "Box.open_it", "vbam_mod.py:L5-L6", "no_such"], root=root)
    assert "### vbam_mod.py:L1-L2 (wrap_it)" in out and "呼び元:" in out and "vbam_mod.py:L11:" in out
    assert "関連テスト: test_mod.py:test_wrap" in out
    assert "### vbam_mod.py:L10-L11 (open_it)" in out
    assert "## vbam_mod.py:L5-L6" in out and "L6:     return x + 1" in out
    assert "## no_such" in out and "定義なし" in out


def test_inspect_range_of_missing_file_says_so(tmp_path):
    out = pt.inspect(["no_file.py:L1-L5"], root=_tree(tmp_path))
    assert "ファイルがありません: no_file.py" in out


def test_inspect_bad_targets_say_what_is_wrong(tmp_path):
    root = _tree(tmp_path)
    out = pt.inspect(["no_file.py:wrap_it"], root=root)
    assert "ファイルがありません: no_file.py" in out and "def wrap_it" not in out
    for rng in ("vbam_mod.py:L50-L60", "vbam_mod.py:L5-L2"):
        assert "その行はありません" in pt.inspect([rng], root=root)
    assert "## 123" in pt.inspect("123", root=root)
    assert "(wrap_it)" in pt.inspect('"wrap_it"', root=root)


def test_since_ask_counts_from_first_ask_after_done(tmp_path):
    log = tmp_path / "t.jsonl"
    rows = [{"ts": 100, "kind": "ask", "sid": "a"}, {"ts": 110, "kind": "done", "sid": "a"},
            {"ts": 200, "kind": "ask", "sid": "a"}, {"ts": 210, "kind": "ask", "sid": "a"},
            {"ts": 205, "kind": "ask", "sid": "b"}]
    log.write_text("".join(json.dumps(r) + "\n" for r in rows), encoding="utf-8")
    assert pt.since_ask(log, mine="a", now=230) == 30
    assert pt.since_ask(log, mine="c", now=230) is None


def test_review_note_lists_callers_of_fixed_funcs(tmp_path):
    root = _tree(tmp_path)
    note = pt.review_note("[OK] 直しました\n- vbam_mod.py: 6 行目（+1 −1）", root=root)
    assert "inner_one（vbam_mod.py）" in note and "vbam_mod.py:L2 return inner_one(x)" in note, note
    assert pt.review_note("[OK] 直しました", root=root) == ""


def test_inspect_outline_for_bare_file_target(tmp_path):
    """ファイル名だけを渡すと見取り図（クラス・関数と行の範囲。2026-12-10 Serena の get_symbols_overview に学んだ）。"""
    (tmp_path / "m.py").write_text(
        'def f(x):\n    """足す。"""\n    return x\n\n\nclass A:\n    def g(self):\n        return 1\n', encoding="utf-8")
    out = pt.inspect(["m.py"], root=tmp_path)
    assert "## m.py の見取り図（全 8 行・関数 2・クラス 1）" in out and "L1-3 f — 足す。" in out and "  L7-8 A.g" in out, out
    sub = tmp_path / "sub"
    sub.mkdir()
    assert "見取り図" not in pt.inspect(["../m.py"], root=sub)  # 道具のフォルダの外は読まない


def test_publish_now_stops_at_failed_step(tmp_path, monkeypatch):
    import sys
    ok = [sys.executable, "-c", "print('ok')"]
    ng = [sys.executable, "-c", "import sys; print('1 failed'); sys.exit(1)"]
    monkeypatch.setattr(pt, "publish_steps", lambda *a, **k: [ok, ng, ok])
    out = pt.publish_now("題", [], root=tmp_path)
    assert out.startswith("[NG]") and "1 failed" in out and "公開していません" in out
    monkeypatch.setattr(pt, "publish_steps", lambda *a, **k: [ok, ok])
    assert pt.publish_now("題", [], root=tmp_path).startswith("[OK] 全部の試験を通して公開")


def test_publish_steps_local_and_note_once(tmp_path, monkeypatch):
    root = tmp_path / "python_scripts"
    root.mkdir()
    (root / "sync_tools.py").write_text("", encoding="utf-8")
    (tmp_path / "publish").mkdir()
    (tmp_path / "publish" / "publish_all.py").write_text("", encoding="utf-8")
    steps = pt.publish_steps("題の行\nCo-Authored-By: A <a@b.c>", ["x.py"], root)
    assert steps[0][-3:] == ["--no-test", "--from", "proj"]
    assert "--bg-push" in steps[1]
    assert steps[1][-4:] == ["-m", "題の行", "-m", "Co-Authored-By: A <a@b.c>"]
    bg = tmp_path / "bg.json"
    bg.write_text(json.dumps({"title": "題", "rc": 1, "step": "publish_all.py", "tail": ["止まった"]}), encoding="utf-8")
    assert "止まった" in pt.publish_note(bg)
    assert pt.publish_note(bg) == ""                     # 1 度だけ


def test_publish_watches_ci_in_background(tmp_path, monkeypatch):
    """push の後の CI は前で待たず裏で見張り、落ちたときだけ [注] を出す（2026-12-10）。"""
    import sys
    started = []
    monkeypatch.setattr(pt, "start_ci_watch", lambda repo, sha, path=pt.CI: started.append((repo, sha)) or True)
    sha = "a" * 40
    line = [sys.executable, "-c", "import sys; sys.stdout.buffer.write(('push \u5148: C:/repo @ ' + 'a' * 40 + '\\n').encode('utf-8'))"]
    monkeypatch.setattr(pt, "publish_steps", lambda *a, **k: [line])
    out = pt.publish_now("題", [], root=tmp_path)
    assert started == [("C:/repo", sha)] and "CI は裏で見張っています" in out and "push 先" not in out, out
    p = tmp_path / "ci.json"
    p.write_text(json.dumps({"sha": "abc", "ci": "success", "run": "9"}), encoding="utf-8")
    assert pt.ci_note(p) == ""
    p.write_text(json.dumps({"sha": "abc", "ci": "failure", "run": "9", "tail": ["FAILED test_x.py::test_y"]}),
                 encoding="utf-8")
    note = pt.ci_note(p)
    assert "FAILED test_x.py::test_y" in note and "gh run view 9 --log-failed" in note, note
    assert pt.ci_note(tmp_path / "none.json") == ""
    monkeypatch.undo()
    assert pt.start_ci_watch(tmp_path, sha) is False  # 試験の中では裏を起こさない
