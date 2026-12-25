"""py_symbols（名前で直す・呼び元を確かめる部品）の試験。通信なし（2026-12-10）。"""
import ast
import textwrap

import pytest

import py_symbols as ps

SRC = textwrap.dedent('''\
    import os


    def helper(a, b=1):
        """足す。"""
        return a + b


    class Box:
        """箱。"""

        def __init__(self, size):
            self.size = size

        # 大きさを返す
        @property
        def area(self):
            return self.size * self.size

        def grow(self, n):
            return Box(self.size + n)


    def run():
        return helper(1) + Box(2).grow(1).size
    ''')


def _write(tmp_path, files):
    for name, text in files.items():
        (tmp_path / name).write_text(textwrap.dedent(text), encoding="utf-8")


# ---------------------------------------------------------------- 名前で探す

def test_find_def_by_name_class_method_and_slash():
    tree = ast.parse(SRC)
    assert ps.find_def(tree, "helper").node.lineno == 4
    assert ps.find_def(tree, "Box.grow").qual == "Box.grow"
    assert ps.find_def(tree, "Box/grow").qual == "Box.grow"
    assert ps.find_def(tree, "grow").qual == "Box.grow"
    for spec in ("def helper", "helper()", "s.py:helper", "async def helper"):
        assert ps.find_def(tree, spec).qual == "helper", spec


def test_find_def_lists_candidates_and_near_names():
    src = "def f():\n    pass\n\n\nclass A:\n    def f(self):\n        pass\n\n\nclass B:\n    def f(self):\n        pass\n"
    tree = ast.parse(src)
    assert ps.find_def(tree, "f").qual == "f"  # モジュール直下が 1 つならそれ
    with pytest.raises(ps.SymbolEditError) as ei:
        ps.find_def(ast.parse(src.replace("def f():\n    pass\n\n\n", "", 1)), "f")
    assert "A.f（L" in str(ei.value) and "B.f（L" in str(ei.value)
    with pytest.raises(ps.SymbolEditError) as ei2:
        ps.find_def(tree, "Bx.f")
    assert "近い名前" in str(ei2.value) and "B.f" in str(ei2.value)


def test_def_char_span_covers_decorators():
    s, e = ps.def_char_span(SRC, "Box.area")
    assert SRC[s:e].startswith("    @property\n    def area") and SRC[s:e].endswith("self.size\n")


# ---------------------------------------------------------------- 名前で直す

def test_replace_def_keeps_indent_decorators_and_newlines():
    src = SRC.replace("\n", "\r\n")
    out, note = ps.replace_def(src, "Box.area", "def area(self):\n    return self.size ** 2\n", nl="\r\n")
    assert "    @property\r\n    def area(self):\r\n        return self.size ** 2\r\n" in out
    assert "# 大きさを返す" in out and "Box.area を差し替えた" in note
    ast.parse(out)
    out2, _ = ps.replace_def(SRC, "Box.area", "        @staticmethod\n        def area():\n            return 0\n")
    assert "    @staticmethod\n    def area():\n        return 0\n" in out2 and "@property" not in out2


def test_replace_def_refuses_elided_body_unless_forced():
    body = "def run():\n    # ... 既存のまま ...\n    return 0\n"
    with pytest.raises(ps.SymbolEditError, match="省いた印"):
        ps.replace_def(SRC, "run", body)
    with pytest.raises(ps.SymbolEditError, match="省いた印"):
        ps.replace_def(SRC, "run", "def run():\n    ...\n")
    out, _ = ps.replace_def(SRC, "run", body, force=True)
    assert "# ... 既存のまま ..." in out
    for mark in ("# (略)", "# 以下、元のコードと同じ", "# (既存の処理はそのまま)", "# rest of function unchanged"):
        with pytest.raises(ps.SymbolEditError, match="省いた印"):
            ps.replace_def(SRC, "run", f"def run():\n    {mark}\n    return 0\n")
    for plain in ("# 略称を正式名に直す", "# TODO: 省略可能な引数を足す", "# 以下の行を同じ形にそろえる",
                  "# the rest of the code handles errors"):
        ps.replace_def(SRC, "run", f"def run():\n    {plain}\n    return 1\n")  # ふつうのコメントは止めない
    ps.replace_def(SRC, "run", 'def run():\n    """例:\n    # ...\n    """\n    return 1\n')  # 文字列の中は見ない


def test_replace_def_keeps_string_contents_but_moves_docstrings():
    src = "class A:\n    def f(self):\n        return 1\n"
    body = ('def f(self):\n    """説明。\n\n    詳しく。\n    """\n'
            '    sql = """\nSELECT 1\n  FROM t\n"""\n    note = f"""\n{sql}\n"""\n    return sql + note\n')
    out, _ = ps.replace_def(src, "A.f", body)
    assert '        """説明。\n\n        詳しく。\n        """\n' in out, out
    assert '        sql = """\nSELECT 1\n  FROM t\n"""\n' in out, out
    assert '        note = f"""\n{sql}\n"""\n' in out, out
    ast.parse(out)


def test_replace_def_body_comments_replace_attached_comments():
    src = "x = 1\n\n\n# 古い説明\n@dec\ndef f():\n    return 1\n"
    out, _ = ps.replace_def(src, "f", "# 新しい説明\ndef f():\n    return 2\n")
    assert "# 古い説明" not in out and "# 新しい説明\n@dec\ndef f():\n    return 2\n" in out, out
    out2, _ = ps.replace_def(src, "f", "def f():\n    return 3\n")
    assert "# 古い説明\n@dec\ndef f():\n    return 3\n" in out2, out2


def test_lines_follow_ast_even_with_form_feed():
    src = "x = '\x0c'\n\n\ndef f():\n    return 1\n"
    out, _ = ps.replace_def(src, "f", "def f():\n    return 2\n")
    assert out == "x = '\x0c'\n\n\ndef f():\n    return 2\n", repr(out)


def test_replace_def_needs_exactly_one_def_and_valid_syntax():
    with pytest.raises(ps.SymbolEditError, match="1 つだけ"):
        ps.replace_def(SRC, "run", "def run():\n    return 1\n\n\ndef run():\n    return 2\n")
    with pytest.raises(ps.SymbolEditError, match="構文が壊れて"):
        ps.replace_def(SRC, "run", "def run(:\n    return 1\n")


def test_replace_def_notes_rename_and_small_change_in_long_body():
    long_src = "def big(x):\n" + "".join(f"    x += {i}\n" for i in range(40)) + "    return x\n"
    _out, note = ps.replace_def(long_src, "big", long_src.replace("x += 3\n", "x += 30\n"))
    assert "変わったのは 1 行" in note, note
    _out2, note2 = ps.replace_def(SRC, "helper", "def add(a, b=1):\n    return a + b\n")
    assert "helper → add" in note2, note2


def test_insert_after_and_before_use_pep8_blank_lines():
    out, note = ps.insert_near(SRC, "helper", "def twice(a):\n    return helper(a) * 2\n", "after")
    assert "    return a + b\n\n\ndef twice(a):\n    return helper(a) * 2\n\n\nclass Box:" in out, out
    assert "twice" in note
    out2, _ = ps.insert_near(SRC, "Box.__init__", "def shrink(self):\n    return self.size - 1\n", "after")
    assert "        self.size = size\n\n    def shrink(self):\n        return self.size - 1\n\n    # 大きさを返す" in out2, out2
    out3, _ = ps.insert_near(SRC, "Box.area", "def shrink(self):\n    return self.size - 1\n", "before")
    assert "        self.size = size\n\n    def shrink(self):\n        return self.size - 1\n\n    # 大きさを返す\n    @property" in out3, out3
    out4, _ = ps.insert_near("def a():\n    return 1", "a", "def b():\n    return 2\n", "after")
    assert out4 == "def a():\n    return 1\n\n\ndef b():\n    return 2\n"
    with pytest.raises(ps.SymbolEditError, match="もうあります"):
        ps.insert_near(SRC, "helper", "def run():\n    return 0\n", "after")


def test_delete_def_takes_attached_comment_and_trailing_blanks():
    out, note = ps.delete_def(SRC, "Box.area")
    assert "大きさを返す" not in out and "@property" not in out and "def area" not in out
    assert "        self.size = size\n\n    def grow(self, n):" in out, out
    assert "Box.area を消した" in note
    ast.parse(out)
    out2, _ = ps.delete_def(SRC, "run")
    assert out2.endswith("        return Box(self.size + n)\n"), out2


def test_delete_def_keeps_file_header_and_blank_lines_between_levels():
    src = ("# 見出し\ndef first():\n    return 1\n\n\nclass A:\n    def x(self):\n        return 1\n\n"
           "    def y(self):\n        return 2\n\n\ndef z():\n    return 3\n")
    out, _ = ps.delete_def(src, "first")
    assert out.startswith("# 見出し\nclass A:"), out
    out2, _ = ps.delete_def(src, "A.y")
    assert "        return 1\n\n\ndef z():" in out2, out2


def test_apply_symbol_edit_dispatches_and_explains():
    out, _ = ps.apply_symbol_edit(SRC, {"symbol": "helper", "body": "def helper(a, b=2):\n    return a - b\n"})
    assert "return a - b" in out
    out2, _ = ps.apply_symbol_edit(SRC, {"before": "run", "body": "X = 1\n"})
    assert "X = 1\n\n\ndef run" in out2, out2
    out3, _ = ps.apply_symbol_edit(SRC, {"symbol": "run", "delete": True})
    assert "def run" not in out3
    with pytest.raises(ps.SymbolEditError, match="body"):
        ps.apply_symbol_edit(SRC, {"symbol": "run"})
    assert ps.is_symbol_edit({"after": "x"}) and not ps.is_symbol_edit({"old": "a", "new": "b"})


# ---------------------------------------------------------------- 呼び元を確かめる

def test_check_callers_stops_new_required_arg_and_passes_defaults(tmp_path):
    _write(tmp_path, {
        "m.py": "def fetch(a):\n    return a\n",
        "n.py": "import m\n\n\ndef use():\n    return m.fetch(1)\n",
        "o.py": "from m import fetch as get_it\n\nY = get_it(a=2)\n",
    })
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    hard, _ = ps.check_callers(tmp_path, [("m.py", old, "def fetch(a, key):\n    return a\n")])
    assert len(hard) == 2, hard
    assert any("n.py:L5（use）" in h and "key が渡っていない" in h for h in hard), hard
    assert any("o.py:L3" in h for h in hard), hard
    hard2, soft2 = ps.check_callers(tmp_path, [("m.py", old, "def fetch(a, key=None):\n    return a\n")])
    assert hard2 == [] and any("呼び元 2 件はそのまま合う" in s for s in soft2), soft2
    assert ps.check_callers(tmp_path, [("m.py", old, old.replace("return a", "return a * 2"))]) == ([], [])


def test_check_callers_catches_renamed_keyword_and_respects_shadowing(tmp_path):
    _write(tmp_path, {
        "m.py": "def fetch(path, mode='r'):\n    return path\n\n\ndef caller(fetch=None):\n    return fetch(mode='w')\n",
        "n.py": "import m\n\nZ = m.fetch('a', mode='w')\n",
    })
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    new = old.replace("def fetch(path, mode='r')", "def fetch(path, how='r')")
    hard, _ = ps.check_callers(tmp_path, [("m.py", old, new)], overrides={"m.py": new})
    assert len(hard) == 1 and "n.py:L3" in hard[0] and "mode= という引数が無い" in hard[0], hard


def test_check_callers_stops_removed_name_still_imported(tmp_path):
    _write(tmp_path, {
        "m.py": "def fetch():\n    return 1\n\n\ndef gather():\n    return 2\n",
        "n.py": "from m import fetch\n\nTOOLS = ('gather',)\n",
    })
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    hard, _ = ps.check_callers(tmp_path, [("m.py", old, "def gather():\n    return 2\n")])
    assert len(hard) == 1 and "n.py:L1" in hard[0] and "「fetch」はもう無い" in hard[0], hard
    hard2, soft2 = ps.check_callers(tmp_path, [("m.py", old, "def fetch():\n    return 1\n")])
    assert hard2 == [] and any("消した「gather」" in s and "n.py:L3" in s for s in soft2), soft2


def test_check_callers_methods_self_is_sure_other_objects_are_maybe(tmp_path):
    _write(tmp_path, {"m.py": '''\
        class Box:
            def grow(self, n):
                return n

            def twice(self):
                return self.grow(2)


        def other(x):
            return x.grow(3)
        '''})
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    new = old.replace("def grow(self, n):", "def grow(self, n, step):")
    hard, soft = ps.check_callers(tmp_path, [("m.py", old, new)], overrides={"m.py": new})
    assert len(hard) == 1 and "m.py:L6（Box.twice）" in hard[0] and "step が渡っていない" in hard[0], hard
    assert any("合わないかもしれない" in s and "m.py:L10" in s for s in soft), soft


def test_check_callers_common_method_names_only_look_where_the_class_is(tmp_path):
    _write(tmp_path, {
        "m.py": "class Box:\n    def get(self, k):\n        return k\n\n    def use(self):\n        return self.get(1)\n",
        "n.py": "D = {}\nV = D.get(1)\n",
    })
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    new = old.replace("def get(self, k):", "def get(self, k, d):")
    hard, soft = ps.check_callers(tmp_path, [("m.py", old, new)], overrides={"m.py": new})
    assert len(hard) == 1 and "m.py:L6（Box.use）" in hard[0], hard
    assert not any("n.py" in s for s in soft), soft


def test_check_callers_method_kept_as_class_attribute_is_not_removed(tmp_path):
    _write(tmp_path, {"m.py": "class Box:\n    def grow(self):\n        return 1\n\n    def use(self):\n        return self.grow()\n"})
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    new = "def _grow(self):\n    return 1\n\n\nclass Box:\n    grow = _grow\n\n    def use(self):\n        return self.grow()\n"
    assert ps.check_callers(tmp_path, [("m.py", old, new)], overrides={"m.py": new})[0] == []


def test_check_callers_checks_class_construction_against_init(tmp_path):
    _write(tmp_path, {
        "m.py": "class Box:\n    def __init__(self, size):\n        self.size = size\n",
        "n.py": "from m import Box\n\nB = Box(3)\n",
    })
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    hard, _ = ps.check_callers(tmp_path, [("m.py", old, old.replace("(self, size)", "(self, size, color)"))])
    assert len(hard) == 1 and "n.py:L3" in hard[0] and "color が渡っていない" in hard[0], hard


def test_check_callers_ignores_calls_it_cannot_judge_and_uses_unwritten_texts(tmp_path):
    _write(tmp_path, {
        "m.py": "def fetch(a):\n    return a\n",
        "n.py": "import m\n\nargs = (1,)\nA = m.fetch(*args)\nB = m.fetch(**{'a': 1})\n",
        "o.py": "import m\n\nX = m.fetch(1)\n",
    })
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    new = "def fetch(a, b):\n    return a\n"
    hard, _ = ps.check_callers(tmp_path, [("m.py", old, new)])
    assert len(hard) == 1 and "o.py:L3" in hard[0], hard  # * と ** の呼び方は数えない
    hard2, _ = ps.check_callers(tmp_path, [("m.py", old, new)], overrides={"o.py": "import m\n\nX = m.fetch(1, 2)\n"})
    assert hard2 == [], hard2  # 同じ回で呼び元も直していれば止めない


def test_find_refs_sees_imports_in_functions_and_try_blocks(tmp_path):
    _write(tmp_path, {
        "m.py": "def fetch(a):\n    return a\n",
        "n.py": "try:\n    import m as mm\nexcept ImportError:\n    mm = None\n\n\ndef use():\n    return mm.fetch(1)\n",
        "test_m.py": "def test_x():\n    import m as srv\n    assert srv.fetch(1) == 1\n",
    })
    old = (tmp_path / "m.py").read_text(encoding="utf-8")
    hard, _ = ps.check_callers(tmp_path, [("m.py", old, "def fetch(a, b):\n    return a\n")])
    assert any("n.py:L8（use）" in h for h in hard) and any("test_m.py:L3（test_x）" in h for h in hard), hard


def test_hot_lines_follow_aliases_and_whole_words():
    src = "from m import fetch as get_it\nfetch_all = 1\nY = get_it(2)\nZ = m.fetch\n"
    assert ps._hot_lines(src, {"fetch"}) == [1, 3, 4]
    assert ps._hot_lines("a = 1\rb = fetch\n", {"fetch"}) is None  # \\r だけの改行は全部見る


def test_check_callers_follows_star_imports_and_reexports(tmp_path):
    """from X import * でつないだモジュール（Excel マネージャーの組み方）でも、取り込みの先の呼び元を見つける。"""
    _write(tmp_path, {
        "core.py": "def get_wb(path):\n    return path\n\n\ndef _hidden(a):\n    return a\n",
        "view.py": "from core import *  # noqa\n\n\ndef show():\n    return get_wb('a')\n",
        "mgr.py": "from core import *  # noqa\nfrom view import *  # noqa\nfrom core import _hidden\n",
        "test_mgr.py": "import mgr as vm\n\n\ndef test_x():\n    assert vm.get_wb('b') == 'b'\n    assert vm._hidden(1) == 1\n",
        "other.py": "from view import show\n\n\ndef get_wb(path, mode):\n    return path\n\n\ndef use():\n    return get_wb('c', 1) + show()\n",
    })
    old = (tmp_path / "core.py").read_text(encoding="utf-8")
    new = old.replace("def get_wb(path):", "def get_wb(path, mode):").replace("def _hidden(a):", "def _hidden(a, b):")
    for _ in range(2):  # 2 回目は、1 回目に覚えた文の区切りで、名前が出てくる最上位の文だけを読む
        ps._TREE_CACHE.clear()
        hard, _soft = ps.check_callers(tmp_path, [("core.py", old, new)])
        assert len(hard) == 3 and any("view.py:L5（show）" in h and "mode が渡っていない" in h for h in hard), hard
        assert any("test_mgr.py:L5（test_x）" in h for h in hard) and any("test_mgr.py:L6（test_x）" in h for h in hard), hard


def test_module_view_reads_only_statements_with_the_name_after_the_first_time():
    src = "import os\n\n\ndef a():\n    return 1\n\n\n@dec\ndef b():\n    return fetch(2)\n\n\nX = 3; Y = 4\n"
    hot = ps._hot_lines(src, {"fetch"})
    ps._TREE_CACHE.clear()
    ps._INFO_CACHE.clear()
    info, nodes = ps._module_view(src, hot)
    assert len(nodes) == 5 and info.spans == [(1, 1), (4, 5), (8, 10), (13, 13)]  # 1 回目は全部を読んで区切りを覚える
    ps._TREE_CACHE.clear()
    info2, nodes2 = ps._module_view(src, hot)
    assert info2 is info and [n.name for n in nodes2] == ["b"], nodes2
    assert nodes2[0].lineno == 9 and nodes2[0].decorator_list[0].lineno == 8 and nodes2[0].end_lineno == 10


# ---------------------------------------------------------------- 見直し・見取り図・未定義の名前

def test_review_note_marks_where_and_skips_other_objects(tmp_path):
    _write(tmp_path, {
        "m.py": "def grow(x):\n    return x\n\n\ndef g():\n    return grow(1)\n",
        "n.py": "import m\n\n\nclass Plant:\n    def grow(self):\n        return 0\n\n\ndef h(p):\n    p.grow()\n    return m.grow(2)\n",
        "test_m.py": "import m\n\n\ndef test_grow():\n    assert m.grow(3) == 3\n",
    })
    note = ps.review_note("[OK] 直しました\n- m.py: 2 行目（+1 −1）", tmp_path)
    assert "grow（m.py）" in note and "呼び元 2 件" in note, note
    assert "m.py:L6 return grow(1)（g の中）" in note and "n.py:L11 return m.grow(2)（h の中）" in note, note
    assert "p.grow()" not in note and "test_m.py" not in note, note          # 試験は、直した関数を使う物をもう回してある
    assert ps.review_note("[OK] 直しました", tmp_path) == ""
    assert ps.review_note("[OK] 直しました\n- m.py: 5(−3) 行目（+0 −3）", tmp_path) == ""  # 消しただけの所


def test_review_note_skips_calls_inside_the_fixed_function(tmp_path):
    _write(tmp_path, {"r.py": "def walk(n):\n    return 0 if n == 0 else walk(n - 1)\n\n\ndef top():\n    return walk(3)\n"})
    note = ps.review_note("[OK] 直しました\n- r.py: 2 行目（+1 −1）", tmp_path)
    assert "呼び元 1 件" in note and "r.py:L6 return walk(3)（top の中）" in note and "walk(n - 1)" not in note, note


def test_outline_lists_defs_and_shrinks_to_fit():
    full = ps.outline(SRC, "s.py")
    assert "L4-6 helper — 足す。" in full and "  L12-13 Box.__init__" in full and "L9-21 class Box — 箱。" in full, full
    for cap in (len(full) - 1, 100, 85):
        out = ps.outline(SRC, "s.py", max_chars=cap)
        assert len(out) <= cap and "— 足す。" not in out, (cap, out)
    assert "class Box（中に 3）" in ps.outline(SRC, "s.py", max_chars=100)
    assert "…ほか" in ps.outline(SRC, "s.py", max_chars=85)


def test_missing_imports_are_added_and_helpers_ride_along():
    old = '"""doc"""\nimport os\n\n\ndef f():\n    return os.sep\n'
    new = old.replace("os.sep\n", "os.sep + str(time.time()) + str(Path('.')) + nope\n")
    got, added = ps.add_missing_imports(old, new)
    assert sorted(added) == ["from pathlib import Path", "import time"] and got.startswith('"""doc"""\nimport os\n')
    assert got.index("import time") < got.index("def f")
    assert [u.split("'")[1] for u in ps.undefined_names(old, got)] == ["nope"]
    out, _note = ps.replace_def(old, "f", "def f():\n    return g()\n\n\ndef g():\n    return 2\n")
    assert "def g():" in out and "return g()" in out


def test_expand_edits_opens_the_short_forms(tmp_path):
    (tmp_path / "a.py").write_text("x = 1\n\n\ndef f():\n    a = 1\n    b = 2\n    return a + b\n", encoding="utf-8")
    out, errs, _ = ps.expand_edits([
        {"file": "a.py", "start": "a = 1", "end": "b = 2", "new": "    a = b = 3"},
        {"file": "a.py", "after_line": "x = 1", "new": "y = 2"},
        {"file": "b.py", "after": "g", "from": "a.py:f", "replace": {"def f": "def h"}},
        {"file": "a.py", "start": "nothing", "new": ""}], tmp_path)
    assert out[0]["old"] == "    a = 1\n    b = 2" and out[0]["line"] == 5
    assert out[1]["new"] == "x = 1\ny = 2" and out[2]["body"].startswith("def h():\n    a = 1")
    assert len(errs) == 1 and errs[0].startswith("4 本目")
    assert len(out) == 4 and out[3]["start"] == "nothing"      # 外れた物も番号のまま残る（redo が別の 1 本を指さない）
    (tmp_path / "c.py").write_text("def f():\n    try:\n        pass\n    finally:\n        pass\n\n\ndef g():\n    try:\n        go()\n    finally:\n        pass\n", encoding="utf-8")
    out, errs, _ = ps.expand_edits([{"file": "c.py", "func": "g", "start": "try:", "end": "go()", "new": "    go()"},
                                    {"file": "c.py", "func": "f", "start": "go()", "new": ""}], tmp_path)
    assert out[0]["line"] == 9 and out[0]["old"] == "    try:\n        go()" and len(errs) == 1, (out, errs)


def test_merge_redo_keeps_what_was_not_sent_again():
    """送り直しは違っていた所だけでよい。直す所だけなら直した文は前のまま、直した文だけなら直す所は前のまま（2026-12-25）。"""
    was = {"file": "a.py", "old": "x = 1", "new": "x = 2", "func": "f", "count": 2}
    assert ps.merge_redo(was, {"old": "x  = 1"}) == {**was, "old": "x  = 1"}
    assert ps.merge_redo(was, {"new": "x = 3"}) == {**was, "new": "x = 3"}
    assert ps.merge_redo(was, {"start": "x", "end": "y"}) == {"file": "a.py", "new": "x = 2", "func": "f", "count": 2, "start": "x", "end": "y"}
    assert ps.merge_redo(was, {"force": True}) == {**was, "force": True}
    assert ps.merge_redo(was, {"symbol": "f", "body": "def f(): pass"}) == {"file": "a.py", "symbol": "f", "body": "def f(): pass"}
    assert ps.merge_redo(was, {"file": "b.py", "old": "p", "new": "q"}) == {"file": "b.py", "old": "p", "new": "q"}


def test_from_without_a_name_puts_the_whole_draft_in(tmp_path):
    """下書きのファイルを、中身を送り直さずに入れる（無ければ作る・あれば替える・2026-12-25）。"""
    draft = tmp_path / "下書き" / "a.py"
    draft.parent.mkdir()
    draft.write_bytes("X = 1\r\nY = '旧'\r\n".encode("utf-8"))
    (tmp_path / "old.py").write_text("Z = 0\n", encoding="utf-8")
    out, errs, _ = ps.expand_edits([{"file": "new.py", "from": str(draft), "replace": {"旧": "新"}},
                                    {"file": "old.py", "from": "下書き/a.py"}], tmp_path)
    assert errs == [] and out[0] == {"file": "new.py", "content": "X = 1\nY = '新'\n"}, (out, errs)
    assert out[1] == {"file": "old.py", "old": "Z = 0\n", "new": "X = 1\nY = '旧'\n"}


def test_used_by_gives_only_the_real_callers_and_tests(tmp_path):
    """同じ名前の別物（よその .after( ）は呼び元に数えない。試験は、本当に使っている物だけ（2026-12-25）。"""
    (tmp_path / "m.py").write_text("def after(x):\n    return after(x - 1) if x else 0\n\n\ndef go():\n    return after(3)\n", encoding="utf-8")
    (tmp_path / "gui.py").write_text("class W:\n    def run(self):\n        self.root.after(0, 1)\n\n\nT = {'k': 'after'}\n", encoding="utf-8")
    (tmp_path / "test_m.py").write_text("import m\n\n\ndef test_a():\n    assert m.after(1) == 0\n\n\ndef test_other():\n    assert 'after' + 'x'\n", encoding="utf-8")
    code, tests = ps.used_by(tmp_path, "m.py", "after")
    assert code[0] == "m.py:L6: return after(3)（go の中）" and not any("gui.py:L3" in c for c in code), code
    assert tests == ["test_m.py:test_a"], tests
    sure, maybe, _ = ps.users(tmp_path, "m.py", "after")
    assert [(r.rel, r.line, r.where) for r in sure] == [("m.py", 6, "go")] and not any(r.rel == "m.py" for r in maybe), (sure, maybe)


EMBED = '''X = 1


def page():
    return _JS


_JS = r"""
var rows = [];
function paint(a) {
  if (a) { rows.push('}'); }   // } ここは数えない
  /* { も
     } も */
  const hit = (e) => {
    return e.x;
  };
  return hit;
}

window.go = function () { paint(1); };
"""

_VBA = """
Private Sub Main_Go()
    ' End Sub と書いた行
    Exit Sub
End Sub

Public Function Total(ByVal n As Long) As Long
    Total = n
End Function
"""
'''


def test_inner_defs_find_js_and_vba_inside_strings():
    got = {d.qual: (d.start, d.end, d.kind) for d in ps.inner_defs(EMBED)}
    L = EMBED.split("\n")
    at = lambda s: next(i for i, ln in enumerate(L, 1) if ln.strip().startswith(s))
    assert got["paint"] == (at("function paint"), at("window.go") - 2, "JS")
    assert got["hit"] == (at("const hit"), at("};"), "JS") and got["go"] == (at("window.go"),) * 2 + ("JS",)
    assert got["Main_Go"] == (at("Private Sub"), at("End Sub"), "VBA") and got["Total"][2] == "VBA"
    assert ps.inner_defs("def f():\n    return 1\n") == [] and ps.inner_defs("def (:\n  function a() {}") == []
    out = ps.outline(EMBED, "e.py")
    assert "L4-5 page" in out and "JS・VBA の関数 5 本" in out and f"Total L{at('Public Function')}-" in out, out
    assert "Total L" not in ps.outline(EMBED, "e.py", max_chars=len(out) - 1)


def test_code_defs_reads_every_kind_of_file():
    """.py（中の関数・文字列の中の JS も）・.gs・.html・.bas の関数を、同じ形で並べる（番地の一覧と名前での読み出しの元）。"""
    got = lambda rel, text: [(d.qual, d.start, d.end) for d in ps.code_defs(rel, text)]
    assert got("a.py", "def f():\n    def g():\n        return 1\n    return g()\n") == [("f", 1, 4), ("f.g", 2, 3)]
    js = "function go(a) {\n  return a;\n}\n"
    assert got("a.gs", js) == [("go", 1, 3)] and got("a.html", "<script>\n" + js + "</script>\n") == [("go", 2, 4)]
    assert got("a.bas", "Sub Run()\n  x = 1\nEnd Sub\n") == [("Run", 1, 3)]
    long = "function go(a) {\n" + "  a += 1;\n" * 8 + "}\n"
    assert got("b.py", 'S = """\n' + long + '"""\n') == [("go", 2, 11)] and got("memo.md", js) == [] and got("bad.py", "def (") == []


def test_symbol_edits_reach_inside_strings(tmp_path):
    a, b = ps.def_char_span(EMBED, "Total")
    assert EMBED[a:b].startswith("Public Function Total") and EMBED[a:b].endswith("End Function\n")
    new, note = ps.apply_symbol_edit(EMBED, {"symbol": "paint", "body": "function paint(a) {\n  return a;\n}"})
    assert "function paint(a) {\n  return a;\n}\n\nwindow.go" in new and "文字列の中の JS" in note
    new, _ = ps.apply_symbol_edit(EMBED, {"after": "Main_Go", "body": "Sub Two()\nEnd Sub"})
    assert "End Sub\n\nSub Two()\nEnd Sub\n\nPublic Function" in new
    new, _ = ps.apply_symbol_edit(EMBED, {"symbol": "Main_Go", "delete": True})
    assert "Main_Go" not in new and '"""\nPublic Function Total' in new
    for bad in ({"symbol": "paint", "body": "function paint(a) {"}, {"symbol": "paint", "body": "function paint(a) {\n  // 以下同じ\n}"},
                {"symbol": "pain", "body": "x"}):
        with pytest.raises(ps.SymbolEditError):
            ps.apply_symbol_edit(EMBED, bad)
    (tmp_path / "e.py").write_text(EMBED, encoding="utf-8")
    out, errs, _ = ps.expand_edits([{"file": "b.py", "after": "g", "from": "e.py:Total"}], tmp_path)
    assert not errs and out[0]["body"].startswith("Public Function Total")


def test_undefined_names_reports_only_new_ones():
    old = "import os\n\n\ndef f():\n    return os.sep\n"
    new = "import os\n\n\ndef f():\n    return os.sep + missing_name\n"
    assert ps.undefined_names(old, new) == ["L5 f(): 未定義変数 'missing_name'"]
    assert ps.undefined_names(old, old) == []


LOOSE = '''class A:
    def f(self, x):
        if x > 1:  # 大きい（全角）
            y = foo(x,  1)

            return y
        return 0
'''


def _loose(old, new, seg=LOOSE):
    hit = ps.loose_match(seg, old, new)
    return None if hit is None else (seg[:hit[0]] + hit[2] + seg[hit[1]:], hit[3])


def test_loose_match_fits_indent_spaces_width_and_line_numbers():
    """写し違いを合わせて当てる。変えていない行は元の字のまま残す（全角の（）や 2 つ空きを書き換えない）。"""
    want = LOOSE.replace("            return y", "            z = 1\n            return y")
    old = "def f(self, x):\n    if x > 1:  # 大きい(全角)\n        y = foo(x, 1)\n\n        return y"
    got, what = _loose(old, old.replace("        return y", "        z = 1\n        return y"))
    assert got == want and "字下げ" in what, got
    got, what = _loose("L3:         if x > 1:  # 大きい（全角）\nL4:             y = foo(x,  1)",
                       "L3:         if x > 2:  # 大きい（全角）\nL4:             y = foo(x,  1)")
    assert got == LOOSE.replace("x > 1", "x > 2") and "行番号" in what, got


def test_loose_match_refuses_when_it_cannot_be_sure():
    twice = LOOSE + LOOSE.replace("class A", "class B")
    old = "if x > 1:  # 大きい(全角)\n    y = foo(x, 1)"
    assert _loose(old, old.replace("1)", "2)"), twice) is None                    # 2 か所に当たる
    assert _loose("y=foo(x, 1)", "y=foo(x, 2)") is None                           # 短い文は、たまたま当たる
    assert _loose("if x > 1:  # 大きい(全角)\n    y = foo(x, 1)\n    return y", "") is None      # 行の並びが違う
    add = "return y\n    return 0\n\n\ndef g():\n    return 1"
    assert _loose("y = foo(x, 1)\n\n        return y\n    return 0", "y = foo(x, 1)\n\n        " + add) is None  # 足す def がどこの物か


def test_near_text_shows_the_real_lines():
    out = ps.near_text(LOOSE, "if x > 1:  # 大きい\n    y = foo(x, 9)\n\n    return y")
    assert out.splitlines()[0] == "    L3:         if x > 1:  # 大きい（全角）" and "L4:             y = foo(x,  1)" in out, out
    assert ps.near_text(LOOSE, "まったく関わりの無い文がここにある") == ""


def test_add_missing_imports_no_trailing_newline():
    orig = "import os\ndef f():\n    return 1"
    new = "import os\ndef f():\n    return sys.version"
    fixed, added = ps.add_missing_imports(orig, new)
    assert added == ["import sys"]
    compile(fixed, "<test>", "exec")
    # 構文が壊れている入力でも落ちずにそのまま返す
    assert ps.add_missing_imports("def f(:", "def f(:") == ("def f(:", [])


def test_undefined_names_fast_skip_and_dropped_top():
    base = "CONST_A = 10\ndef keep():\n    return CONST_A\ndef edit_me():\n    return 1\n"
    # 未変更関数はスキップしつつ、変更関数の未定義を拾う
    assert ps.undefined_names(base, base.replace("return 1", "return missing_var")) == ["L5 edit_me(): 未定義変数 'missing_var'"]
    # トップレベル定数を消したときは、未変更関数でも新たに未定義になったことを検知する
    assert ps.undefined_names(base, base.replace("CONST_A = 10\n", "")) == ["L2 keep(): 未定義変数 'CONST_A'"]
