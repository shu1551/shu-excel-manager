"""頼みの言葉から直す関数を当てる部品の試験（Excel なし・2026-12-24）。"""
import json
import shutil
import subprocess

import pytest

import py_locate as loc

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


def test_the_rest_of_a_cut_refresh_goes_on_in_the_background(root, monkeypatch):
    """同期や公開で全部のファイルの時刻が変わった直後の頼み: 待たせずに途中で切り、残りは裏で作り終える。"""
    went = []
    monkeypatch.setattr(loc, "refresh_in_background", went.append)
    (root / "vbam_two.py").write_text("def second_one():\n    return 2\n", encoding="utf-8")
    assert loc.refresh(root, 1e-9) == 1 and went == [root]
    assert loc.refresh(root) == 1 and went == [root]


def test_past_fixes_teach_where_to_look(root):
    """言葉だけでは当たらない頼みも、似た題のときに直した関数を上に出す。"""
    loc.refresh(root)
    assert "close_child" not in _names("モーダルが残る", root)
    past = [("モーダルが残る不具合を直した", ["vbam_mod.py:close_child"]), ("別の話", ["vbam_mod.py:draw_border"])]
    r = loc.candidates("モーダルが残ったまま", root, past=past)
    assert r["hits"][0]["name"] == "close_child" and r["like"][0][0].startswith("モーダル"), r
    assert "前の似た直し: 「モーダルが残る不具合を直した」→ close_child" in loc.show(r, root)


def test_a_rare_name_in_the_code_points_at_its_function(root):
    """フォルダや記録の名前（_ を含む語）が本文に出る関数は、名指しと同じ。語をばらした物（close・child）では数えない。"""
    (root / "vbam_box.py").write_text('def home(root):\n    """写しの置き場。"""\n    return root / "close_child_box"\n', encoding="utf-8")
    loc.refresh(root)
    r = loc.candidates("close_child_box ってところに写しが溜まる", root)
    assert r["hits"][0]["name"] == "home" and r["sure"] >= loc.SURE_BODY, r


def test_the_last_reply_tells_what_a_short_ask_is_about(root, tmp_path, monkeypatch):
    """「それで進めて」だけの頼みは、直前の返事（会話の記録の終わり）から直す所を引く。"""
    def row(who, *blocks, **k):
        return json.dumps({"type": who, "message": {"content": list(blocks)}, **k}, ensure_ascii=False, separators=(",", ":"))

    def say(t):
        return {"type": "text", "text": t}
    talk = tmp_path / "talk.jsonl"
    talk.write_text("\n".join([row("assistant", say("罫線の話")), row("assistant", say("次は、決定で開いた子の窓が閉じないのを直します。")),
                               row("assistant", {"type": "tool_use", "name": "x", "input": {"text": "罫線"}}), row("assistant", say("横の仕事"), isSidechain=True),
                               row("user", say("それで進めて")), "こわれた行"]), encoding="utf-8")
    assert loc.last_reply(str(talk)) == "次は、決定で開いた子の窓が閉じないのを直します。"
    assert loc.last_reply(str(tmp_path / "none.jsonl")) == loc.last_reply("") == loc.last_reply(None) == ""
    loc.refresh(root)
    monkeypatch.setattr(loc, "MASS", 1)                      # 偽の道具は語の重みが小さい
    monkeypatch.setattr(loc, "SURE_BODY", 0.0)
    past = [("GASマネージャーの罫線を直した", ["vbam_mod.py:draw_border"])]        # 決まり文句（道具の名前・直して）で、似た題に当てない
    r = loc.candidates("GASマネージャーのそこを直して", root, past=past, prev=loc.last_reply(str(talk)))
    assert r["hits"][0]["name"] == "close_child" and not r["like"], r
    assert "close_child" not in loc.guess("それで進めて", root)
    assert "### vbam_mod.py:L1-L3 (close_child)" in loc.guess("それで進めて", root, talk=str(talk))


def test_bodies_come_only_when_it_is_sure(root, monkeypatch):
    """見当のときは番地だけ（外れたときに読ませる字を増やさない）。語の少ない頼みは、確かだと言わない。"""
    loc.refresh(root)
    ask = "子の窓が閉じない"
    assert loc.candidates(ask, root)["sure"] < loc.SURE          # 語が 2 つだけ
    assert loc.candidates(ask, root, floor=0)["sure"] >= loc.SURE
    monkeypatch.setattr(loc, "MASS", 1)
    monkeypatch.setattr(loc, "SURE_BODY", loc.SURE)
    out = loc.guess(ask, root)
    assert "1. vbam_mod.py:L1-L3 close_child" in out and "### vbam_mod.py:L1-L3 (close_child)" in out, out
    p = root / "vbam_mod.py"                                     # 索引を作った後に手で足した関数も、次の頼みで当たる
    p.write_text(MOD + '\n\ndef eat_soup():\n    """汁を飲む。"""\n', encoding="utf-8")
    assert "eat_soup" in loc.guess("汁を飲むのがおかしい", root)
    monkeypatch.setattr(loc, "SURE_BODY", 9)
    out = loc.guess(ask, root)
    assert "1. vbam_mod.py:L1-L3 close_child" in out and "###" not in out and len(out) < 700, out


def test_remember_keeps_only_titles_and_functions(tmp_path):
    p = tmp_path / "h.jsonl"
    loc.remember("題 1", ["a.py:f", "a.py:build_parser", "test_a.py:test_x"], p)
    loc.remember("題 1", ["a.py:f"], p)                      # 同じ物は続けて足さない
    loc.remember("題 2", ["a.py:main"], p)                   # 配線だけの直しは覚えない
    assert [json.loads(x) for x in p.read_text(encoding="utf-8").splitlines()] == [{"t": "題 1", "f": ["a.py:f"]}]
    assert loc.history(p) == [("題 1", ["a.py:f"])]


def test_methods_are_counted_one_by_one(root):
    """クラスは手ごとに数える（大きなクラスを 1 つに数えると、どの手かが分からない）。同じ名前の手でも番地は自分の物。"""
    (root / "cls.py").write_text('class Client:\n    """窓口。"""\n\n    def push(self):\n        """コードを送る。"""\n        return 1\n\n'
                                 '    def pull(self):\n        """控えを取り寄せる。"""\n        return 2\n\n\nclass Other:\n    def pull(self):\n        return 3\n', encoding="utf-8")
    loc.refresh(root)
    r = loc.candidates("控えを取り寄せる所が動かない", root)
    assert r["hits"][0]["name"] == "Client.pull" and "cls.py:L8-L10 Client.pull — 控えを取り寄せる。" in loc.show(r, root), r


def test_history_comes_from_git_when_nothing_is_remembered(root):
    """覚え書きが無い道具では、コミットの題と変わった関数から覚える。増えたコミットの分だけ読み足す。"""
    if shutil.which("git") is None:
        pytest.skip("git なし")

    def git(*a):
        subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@example.com", "-c", "core.autocrlf=false", *a], cwd=root, check=True,
                       capture_output=True, stdin=subprocess.DEVNULL)
    git("init", "-q")
    (root / "cls.py").write_text("class Client:\n    def push(self):\n        return 1\n\n    def pull(self):\n        return 2\n", encoding="utf-8")
    git("add", "-A")
    git("commit", "-q", "-m", "初めの一式")
    p = root / "cls.py"
    p.write_text(p.read_text(encoding="utf-8").replace("return 2", "return 3"), encoding="utf-8")
    git("commit", "-q", "-am", "モーダルが残る不具合を直した")
    loc.refresh(root)
    assert loc.history(root=root)[0] == ("モーダルが残る不具合を直した", ["cls.py:pull"]), loc.history(root=root)
    assert loc.candidates("モーダルが残ったまま", root)["hits"][0]["name"] == "Client.pull"
    p = root / "vbam_mod.py"
    p.write_text(p.read_text(encoding="utf-8").replace("return rng", "return rng, 1"), encoding="utf-8")
    git("commit", "-q", "-am", "罫線の太さを直した")
    loc.refresh(root)
    assert [t for t, _ in loc.history(root=root)][:2] == ["罫線の太さを直した", "モーダルが残る不具合を直した"]
    assert loc.history(root=root)[0][1] == ["vbam_mod.py:draw_border"]
