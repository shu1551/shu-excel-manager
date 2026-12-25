# -*- coding: utf-8 -*-
"""vbam_devtools（2026-09-16 職場向け VBA ツール作りの手）と、同日の直し（軽い控え・進み具合・フック）の純ロジックのテスト。

実行: このフォルダで `py -m pytest test_devtools.py -q`。Excel には接続しない。
"""
import os
import sys
import json
import time
import argparse
import importlib.util

import pytest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import vba_manager as vm
import vbam_devtools as dt
import vbam_core as vc
import vbam_inv as vi


# ================================================================
# rename-procedure（純 Python の計画）
# ================================================================

def test_no_undefined_names_in_tools():
    """道具の .py に定義されていない名前・構文の壊れが無い（呼ぶまで落ちないので全部まとめて見る・2026-12-11）。"""
    import subprocess
    if importlib.util.find_spec("ruff") is None:
        pytest.skip("ruff なし")
    here = os.path.dirname(os.path.abspath(__file__))
    files = sorted(f for f in os.listdir(here) if f.endswith(".py") and not f.startswith("_"))
    r = subprocess.run([sys.executable, "-m", "ruff", "check", "--isolated", "--no-cache", "--select", "F821,E9",
                        "--output-format", "concise", *files],
                       cwd=here, capture_output=True, text=True, encoding="utf-8", errors="replace")
    assert r.returncode == 0, r.stdout + r.stderr


def test_print_lint_runs_to_the_end():
    import form_inspect
    out = []
    form_inspect.print_lint("F_x", {"width": 100, "height": 100}, [], echo=out.append)
    assert any("lint" in s for s in out)


def test_rename_plan_word_boundary_and_case():
    code = ("Sub 集計()\n"
            "    Call 集計A\n"
            "    集計 1\n"
            "    Application.Run \"集計\"\n"
            "    x = 集計表\n"
            "    Debug.Print SHUUKEI\n"
            "End Sub\n")
    plan = dt._rename_plan_lines(code, "集計", "月次集計")
    lines = {i: n for i, _, n in plan}
    assert lines[1] == "Sub 月次集計()"
    assert 2 not in lines, "集計A は別の識別子＝触らない"
    assert lines[3] == "    月次集計 1"
    assert lines[4] == '    Application.Run "月次集計"'
    assert 5 not in lines, "集計表 は別の識別子"


def test_rename_plan_ascii_case_insensitive():
    code = "Sub Main()\n    Call helper\n    HELPER\nEnd Sub\nSub Helper()\nEnd Sub\n"
    plan = dt._rename_plan_lines(code, "helper", "Helper2")
    assert [n.strip() for _, _, n in plan] == ["Call Helper2", "Helper2", "Sub Helper2()"]


@pytest.mark.core
def test_rename_procedure_wired_and_refuses_bad_name(capsys):
    assert vm.raw_command(vm._command_table()["rename-procedure"]) is dt.cmd_rename_procedure
    ns = argparse.Namespace(posargs=["A", "_b"], module_opt=None, yes=True, dry_run=True, force=False)
    assert dt.cmd_rename_procedure(ns) is False
    assert "識別子" in capsys.readouterr().out


# ================================================================
# diff-module（Attribute を外して比べる）
# ================================================================

def test_module_diff_ignores_attribute_lines():
    a = 'Attribute VB_Name = "M"\r\nSub A()\r\nAttribute A.VB_ProcData.VB_Invoke_Func = "k\\n14"\r\n    x = 1\r\nEnd Sub\r\n'
    b = 'Sub A()\r\n    x = 1\r\nEnd Sub\r\n'
    lines, minus, plus = dt._module_diff(a, b, "a", "b")
    assert (minus, plus) == (0, 0) and lines == []


def test_module_diff_counts_changes_and_caps():
    a = "\n".join(f"line {i}" for i in range(30))
    b = "\n".join(f"line {i}" if i % 3 else f"LINE {i}" for i in range(30))
    lines, minus, plus = dt._module_diff(a, b, "a", "b", max_lines=5)
    assert minus == 10 and plus == 10
    assert len(lines) == 6 and "他" in lines[-1]


# ================================================================
# set-shortcut（キーの読み方）
# ================================================================

@pytest.mark.parametrize("text,key", [
    ("k", "k"), ("K", "K"), ("ctrl+k", "k"), ("Ctrl+Shift+K", "K"), ("ctrl+shift+k", "K"),
    ("Ctrl + K", "K"), ("shift k", "K"), ("5", "5"), ("", None), ("kk", None), ("ctrl+", None), ("あ", None),
])
def test_parse_shortcut_key(text, key):
    assert dt._parse_shortcut_key(text) == key


def test_set_invoke_attribute_replaces_inserts_and_clears():
    bas = ('Attribute VB_Name = "M"\r\n'
           'Sub 図形一覧を表示()\r\n'
           'Attribute 図形一覧を表示.VB_ProcData.VB_Invoke_Func = " \\n14"\r\n'
           '    x = 1\r\n'
           'End Sub\r\n'
           'Public Sub 他()\r\n'
           'Attribute 他.VB_ProcData.VB_Invoke_Func = "B\\n14"\r\n'
           'End Sub\r\n')
    out, found = dt._set_invoke_attribute(bas, "図形一覧を表示", "K")
    assert found
    lines = out.split("\r\n")
    i = lines.index("Sub 図形一覧を表示()")
    assert lines[i + 1] == 'Attribute 図形一覧を表示.VB_ProcData.VB_Invoke_Func = "K\\n14"'
    assert out.count("図形一覧を表示.VB_ProcData") == 1, "空のキーの古い行は消える"
    assert 'Attribute 他.VB_ProcData.VB_Invoke_Func = "B\\n14"' in out, "他のマクロの鍵は触らない"
    cleared, found = dt._set_invoke_attribute(out, "図形一覧を表示", None)
    assert found and "図形一覧を表示.VB_ProcData" not in cleared
    _, found = dt._set_invoke_attribute(bas, "無い", "K")
    assert not found


def test_shortcut_label():
    assert dt._shortcut_label("K") == "Ctrl+Shift+K"
    assert dt._shortcut_label("k") == "Ctrl+k"


class _ScCM:
    def __init__(self, procs):
        self.procs = procs

    def ProcStartLine(self, name, kind):
        if name not in self.procs:
            raise Exception("not found")
        return 1


class _ScComp:
    def __init__(self, name, procs, text=""):
        self.Name, self.Type, self.CodeModule, self.text = name, 1, _ScCM(procs), text

    def Export(self, path):
        with open(path, "wb") as f:
            f.write(self.text.encode("cp932"))


@pytest.mark.core
def test_set_shortcut_moves_key_from_old_owners(monkeypatch, capsys):
    """2026-09-20 読者の報告: 同じキーを別のマクロに掛けても Excel は両方に残し、名前の順で先の方を動かす
    ＝道具は「持ち主が替わる」と言うだけで新しい方に掛けていた。古い持ち主から外してから掛ける（同じモジュールは 1 回で）。"""
    from types import SimpleNamespace
    m1, m2 = _ScComp("Module1", ["ScZ", "ScA"]), _ScComp("Module2", ["ScB"])
    keys = {"Module1": {"ScA": "J"}, "Module2": {"ScB": "J"}}
    wb = SimpleNamespace(VBProject=SimpleNamespace(VBComponents=[m1, m2]), Name="t.xlsm")
    monkeypatch.setattr(dt, "get_workbook", lambda *a, **k: (None, wb))
    monkeypatch.setattr(dt, "_addin_project_owning_proc", lambda wb, p: None)
    monkeypatch.setattr(dt, "_key_in_other_projects", lambda xl, wb, key: ["秀コンボ.xlam: M.X"])
    monkeypatch.setattr(dt, "_proc_shortcut_keys", lambda wb, comp: dict(keys[comp.Name]) if comp is not None else {})
    calls = []

    def fake_persist(wb, comp, proc, key, target_file=None, force=False, also=()):
        calls.append((comp.Name, proc, key, list(also)))
        for p, k in [(proc, key)] + list(also):
            if k:
                keys[comp.Name][p] = k
            else:
                keys[comp.Name].pop(p, None)
        return True
    monkeypatch.setattr(dt, "_persist_shortcut", fake_persist)
    ns = argparse.Namespace(posargs=["ScZ", "J"], module_opt=None, clear=False, yes=True, force=False)
    assert dt.cmd_set_shortcut(ns) is True
    assert calls == [("Module2", "ScB", None, []), ("Module1", "ScZ", "J", [("ScA", None)])]
    assert keys == {"Module1": {"ScZ": "J"}, "Module2": {}}
    out = capsys.readouterr().out
    assert "持ち主が" not in out and "ScA・ScB から外してから ScZ に掛けます" in out
    assert "秀コンボ.xlam: M.X" in out and "手を出しません" in out
    assert "Ctrl+Shift+J → ScZ" in out and "ScA・ScB からは外しました" in out


def test_persist_shortcut_rewrites_both_procs_in_one_import(monkeypatch):
    """同じモジュールの古い持ち主は、掛ける側と一緒に 1 回の Remove+Import で外す。"""
    bas = ('Attribute VB_Name = "Module1"\r\n'
           'Sub ScZ()\r\nEnd Sub\r\n'
           'Sub ScA()\r\nAttribute ScA.VB_ProcData.VB_Invoke_Func = "J\\n14"\r\nEnd Sub\r\n')
    seen = []
    monkeypatch.setattr(dt, "cmd_replace_module",
                        lambda ns: (seen.append(open(ns.posargs[-1], "rb").read().decode("cp932")), True)[1])
    assert dt._persist_shortcut(None, _ScComp("Module1", [], bas), "ScZ", "J", also=[("ScA", None)]) is True
    assert len(seen) == 1
    assert 'Attribute ScZ.VB_ProcData.VB_Invoke_Func = "J\\n14"' in seen[0] and "ScA.VB_ProcData" not in seen[0]


@pytest.mark.core
def test_list_shortcuts_marks_same_key(monkeypatch, capsys):
    from types import SimpleNamespace
    import vbam_vba as vv
    text = ('Attribute VB_Name = "M"\r\n'
            'Sub ScZ()\r\nAttribute ScZ.VB_ProcData.VB_Invoke_Func = "J\\n14"\r\nEnd Sub\r\n'
            'Sub ScA()\r\nAttribute ScA.VB_ProcData.VB_Invoke_Func = "J\\n14"\r\nEnd Sub\r\n'
            'Sub ScB()\r\nAttribute ScB.VB_ProcData.VB_Invoke_Func = "b\\n14"\r\nEnd Sub\r\n')
    wb = SimpleNamespace(VBProject=SimpleNamespace(VBComponents=[_ScComp("M", [], text)]), Name="t.xlsm")
    monkeypatch.setattr(vv, "get_workbook", lambda *a, **k: (None, wb))
    assert vv.cmd_list_shortcuts(argparse.Namespace(posargs=[], json=False)) is True
    rows = [ln for ln in capsys.readouterr().out.splitlines() if "->" in ln]
    assert [("同じキーが 2 本" in ln) for ln in rows] == [True, True, False]


def test_list_groups_names_by_module(monkeypatch, capsys):
    """list はモジュールごとに 1 行（1 本 1 行の「MACRO:名前」は 1,120 本のブックで 2 万 5 千字あった・2026-12-24）"""
    import json
    from types import SimpleNamespace as NS
    import vbam_vba as vv

    class CM:
        def __init__(self, code):
            self.code, self.CountOfLines = code, len(code.split('\r\n')) if code else 0

        def Lines(self, _a, _n):
            return self.code

        def ProcCountLines(self, _name, _kind):
            return 3

        def ProcBodyLine(self, name, _kind):
            return next(i for i, ln in enumerate(self.code.split('\r\n'), 1) if name in ln)

    def comp(name, kind, code):
        return NS(Name=name, Type=kind, CodeModule=CM(code))

    proj = NS(Filename='C:/x/本.xlsm', Name='VBAProject', VBComponents=[
        comp('表', 1, "Sub 合計()\r\n    ' 足し算\r\nEnd Sub\r\nPrivate Function 平均()\r\nEnd Function"),
        comp('入力', 3, 'Sub 平均()\r\nEnd Sub\r\nSub 開く()\r\nEnd Sub'), comp('空', 1, '')])
    xl = NS(VBE=NS(VBProjects=[proj]))
    monkeypatch.setattr(vv, 'get_workbook', lambda *a, **k: (xl, NS(FullName='C:/x/本.xlsm')))

    def run(**kw):
        ns = NS(posargs=[], personal=False, addin=False, all=False, standard=False, detail=False, json=False, module_opt=None)
        ns.__dict__.update(kw)
        assert vv.cmd_list(ns) is True
        return capsys.readouterr().out

    rows = '[標準] 表 2 本: 合計, 平均\n[フォーム] 入力 2 本: 開く（ほかのモジュールと同じ名前 1 本は省略）\n'
    assert run() == '対象ブック: 本.xlsm\nマクロ数: 3\n' + rows
    assert run(all=True).endswith('--- 本.xlsm ---\nマクロ数: 3\n' + rows)
    assert run(module_opt='入力').endswith('マクロ数: 2\n[フォーム] 入力 2 本: 平均, 開く\n')
    assert "[標準] 表 2 本\n  合計 3行  '足し算\n  平均 3行\n" in run(detail=True)
    doc = json.loads(run(json=True))
    assert doc['macros'] == ['合計', '平均', '開く'] and doc['details'][0]['module'] == '表'


# ================================================================
# backup-prune（系列ごとに新しい K 個は残す）
# ================================================================

def test_prune_plan_keeps_newest_per_series_and_recent():
    now = 1_800_000_000
    day = 86400
    entries = [
        ("book.xlsm.backup_before_x_ab12_20260101_000000.xlsm", now - 100 * day, 10),
        ("book.xlsm.backup_before_x_ab12_20260201_000000.xlsm", now - 60 * day, 10),
        ("book.xlsm.backup_before_x_ab12_20260301_000000.xlsm", now - 40 * day, 10),   # 系列の最新＝残す
        ("book_Mod_20260101_000000.bas", now - 90 * day, 5),                            # 系列の唯一＝残す
        ("other_Mod_20260101_000000.bas", now - 90 * day, 5),
        ("other_Mod_20260901_000000.bas", now - 1 * day, 5),
    ]
    doomed, kept = dt._prune_plan(entries, days=30, keep=1, now=now)
    names = [e[0] for e in doomed]
    assert names == ["book.xlsm.backup_before_x_ab12_20260101_000000.xlsm",
                     "other_Mod_20260101_000000.bas",
                     "book.xlsm.backup_before_x_ab12_20260201_000000.xlsm"]
    assert kept == 3
    doomed2, _ = dt._prune_plan(entries, days=30, keep=3, now=now)
    assert [e[0] for e in doomed2] == []


def test_backup_series_strips_stamp_and_seq():
    assert dt._backup_series("a.xlsm.backup_before_m_0f1e_20260916_101010_2.xlsm") == "a.xlsm.backup_before_m_0f1e_#.xlsm"
    assert dt._backup_series("book_Mod_20260916_101010.bas") == "book_Mod_#.bas"


@pytest.mark.core
def test_backup_prune_dry_run_does_not_delete(tmp_path, monkeypatch, capsys):
    monkeypatch.setattr(dt, "BACKUP_DIR", str(tmp_path))
    old = tmp_path / "b_M_20260101_000000.bas"
    old.write_bytes(b"x")
    os.utime(old, (time.time() - 100 * 86400,) * 2)
    new = tmp_path / "b_M_20260901_000000.bas"
    new.write_bytes(b"y")
    ns = argparse.Namespace(posargs=[], days=30, keep=1, force=False, json=True)
    assert dt.cmd_backup_prune(ns) is True
    out = json.loads(capsys.readouterr().out)
    assert out["prune"] == 1 and out["deleted"] is False and old.exists()
    ns.force = True
    ns.json = False
    assert dt.cmd_backup_prune(ns) is True
    assert not old.exists() and new.exists()


# ================================================================
# export-all --history（フォルダ同士の差）
# ================================================================

def test_export_dirs_diff(tmp_path):
    prev, cur = tmp_path / "20260101_000000", tmp_path / "20260102_000000"
    prev.mkdir()
    cur.mkdir()
    (prev / "A.bas").write_bytes("Attribute VB_Name = \"A\"\r\nSub A()\r\nEnd Sub\r\n".encode("cp932"))
    (cur / "A.bas").write_bytes("Attribute VB_Name = \"A\"\r\nSub A()\r\n    x = 1\r\nEnd Sub\r\n".encode("cp932"))
    (prev / "B.bas").write_bytes(b"Sub B()\r\nEnd Sub\r\n")
    (cur / "B.bas").write_bytes(b"Sub B()\r\nEnd Sub\r\n")
    (prev / "Gone.bas").write_bytes(b"Sub G()\r\nEnd Sub\r\n")
    (cur / "New.cls").write_bytes(b"Sub N()\r\nEnd Sub\r\n")
    (cur / "notes.txt").write_bytes(b"ignored")
    d = dt._export_dirs_diff(str(prev), str(cur))
    assert d["added"] == ["New.cls"] and d["removed"] == ["Gone.bas"]
    assert d["changed"] == [("A.bas", 0, 1)] and d["same"] == 1


def test_export_history_note_removes_identical_folder(tmp_path, capsys):
    parent = tmp_path / "Book"
    prev, cur = parent / "20260101_000000", parent / "20260102_000000"
    prev.mkdir(parents=True)
    cur.mkdir()
    (prev / "A.bas").write_bytes(b"Sub A()\r\nEnd Sub\r\n")
    (cur / "A.bas").write_bytes(b"Sub A()\r\nEnd Sub\r\n")
    stamp, same = dt._export_history_note("Book.xlsm", str(cur))
    assert stamp == "20260101_000000" and same is True
    assert not cur.exists() and prev.exists()
    assert "同じ" in capsys.readouterr().out


@pytest.mark.core
def test_export_all_parser_has_history():
    p = vm.build_parser()
    ns = p.parse_args(["export-all", "--history"])
    assert ns.history is True


# ================================================================
# format-module（Attribute 行を壊さない）
# ================================================================

def test_format_bas_text_keeps_procdata_attribute_under_declaration():
    src = ('Attribute VB_Name = "M"\n'
           'Sub 集計()\n'
           'Attribute 集計.VB_ProcData.VB_Invoke_Func = "k\\n14"\n'
           '    Dim y As Long\n'
           '    x = 1\n'
           '    y = x\n'
           'End Sub\n')
    out, added = dt._format_bas_text(src)
    lines = out.split("\n")
    i = lines.index("Sub 集計()")
    assert lines[i + 1].startswith("Attribute 集計.VB_ProcData"), "宣言の直下に戻る"
    assert out.count("Attribute 集計.VB_ProcData") == 1
    assert "' --- 変数宣言 ---" in out and "Dim y As Long" in out


@pytest.mark.core
def test_format_bas_text_keeps_comments_between_subs_and_trailing():
    # 2026-09-16 実射で発覚: Sub と Sub の間の説明コメント（10 行）が整形で消えていた
    src = ("Sub A()\n    x = 1\nEnd Sub\n\n"
           "'----\n' テスト B の説明\n'----\n"
           "Public Sub B()\n    y = 2\nEnd Sub\n\n' 末尾のメモ\n")
    out, _ = dt._format_bas_text(src)
    assert "' テスト B の説明" in out and "' 末尾のメモ" in out
    lines = out.split("\n")
    assert lines[lines.index("Public Sub B()") - 1] == "'----", "説明コメントは Sub に密着"
    assert out.count("Sub A()") == 1 and out.count("Public Sub B()") == 1
    again, _ = dt._format_bas_text(out)
    assert again == out, "2 回当てても変わらない"


# ================================================================
# 進み具合（status）と台帳の包み
# ================================================================

@pytest.mark.core
def test_cmd_progress_write_note_read(monkeypatch):
    rec = vc.cmd_progress_write('run', cmd='export-all', args=argparse.Namespace(posargs=['a', 'b', 'c', 'd']))
    assert rec['args'] == 'a b c' and rec['pid'] == os.getpid()
    vc.cmd_progress_note("書き出し 3/10")
    got = vc.cmd_progress_read()
    assert got['state'] == 'run' and got['note'] == "書き出し 3/10"
    vc.cmd_progress_write('done', cmd='export-all', ok=True, sec=1.234)
    got = vc.cmd_progress_read()
    assert got['state'] == 'done' and got['ok'] is True and got['sec'] == 1.234
    vc.cmd_progress_note("届かない")           # 走っていないときは書かない
    assert 'note' not in vc.cmd_progress_read()


def test_logged_wrapper_writes_progress_start_and_done(monkeypatch):
    seen = []

    def fake(args):
        seen.append(vc.cmd_progress_read())
        return True
    fake.__name__ = 'cmd_fake_thing'
    run = vm._logged(fake)
    run(argparse.Namespace(posargs=['x'], command='fake-thing'))
    assert seen[0]['state'] == 'run' and seen[0]['cmd'] == 'fake-thing'
    after = vc.cmd_progress_read()
    assert after['state'] == 'done' and after['ok'] is True and after['cmd'] == 'fake-thing'


@pytest.mark.core
def test_status_reports_running_and_agent(monkeypatch, capsys):
    assert vm.raw_command(vm._command_table()["status"]) is dt.cmd_status
    vc.cmd_progress_write('run', cmd='gate', args=argparse.Namespace(posargs=[]), note="全体コンパイル")
    with open(dt._AGENT_PROGRESS_PATH, 'w', encoding='utf-8') as f:
        json.dump({'time': '2026-09-16 10:00:00', 'state': 'ask', 'line': 'AI に聞いています / 往復 1/4'}, f)
    assert dt.cmd_status(argparse.Namespace(posargs=[], json=False)) is True
    out = capsys.readouterr().out
    assert "走っています: gate" in out and "全体コンパイル" in out and "AI に聞いています" in out
    # status 自身は進み具合を上書きしない（_logged の包みが 'status' を外す）
    run = vm._command_table()["status"]
    run(argparse.Namespace(posargs=[], json=True, command='status'))
    assert vc.cmd_progress_read()['cmd'] == 'gate'


@pytest.mark.core
def test_status_detects_dead_process(monkeypatch, capsys):
    vc.cmd_progress_write('run', cmd='checkup', args=argparse.Namespace(posargs=[]))
    monkeypatch.setattr(dt, "_pid_alive", lambda pid: False)
    dt.cmd_status(argparse.Namespace(posargs=[], json=False))
    assert "途中で止まった" in capsys.readouterr().out


# ================================================================
# 不変条件の軽い控え（触らないシートは Formula の一括 1 回）
# ================================================================

class _R:
    def __init__(self, addr, formula):
        self.Address = addr
        self.Formula = formula
        self.Value = formula
        self.Rows = type("Rows", (), {"Count": len(formula)})()
        self.Columns = type("Cols", (), {"Count": len(formula[0])})()


class _Sheet:
    def __init__(self, name, formula, addr="$A$1:$B$2"):
        self.Name = name
        self.UsedRange = _R(addr, formula)
        self.AutoFilterMode = False
        self.ListObjects = []

    def ChartObjects(self):
        return type("CO", (), {"Count": 0})()


class _Book:
    def __init__(self, sheets):
        self.Worksheets = sheets
        self.Sheets = sheets
        self.Names = []
        self.Name = "Book1"
        self.Application = type("App", (), {"Calculation": -4105,
                                            "ActiveWorkbook": type("W", (), {"Name": "Book1"})()})()


def test_snap_sheet_light_reads_formula_once():
    sh = _Sheet("他", (("見出し", 10.0), ("=SUM(B1)", 3.0)))
    snap = vi._snap_sheet_light(sh)
    assert snap['light'] is True and snap['used'] == "A1:B2"
    assert snap['formulas'] == {"A2": "=SUM(B1)"}
    assert snap['values'][0] == ["見出し", "10"]
    assert snap['hidden'] == () and snap['tables'] == {} and snap['merged'] is None


@pytest.mark.core
def test_snapshot_book_light_for_sheets_not_own(monkeypatch):
    monkeypatch.setattr(vi, "_snap_sheet", lambda sh: {'used': 'A1:A1', 'values': [['x']], 'formulas': {}, 'hidden': (3,),
                                                       'cf': 0, 'validation': '', 'filter': '', 'merged': None,
                                                       'tables': {}, 'charts': 0})
    wb = _Book([_Sheet("自分", (("x",),)), _Sheet("他", (("y",),))])
    snap = vi._snapshot_book(wb, own={"自分"})
    assert 'light' not in snap['sheets']["自分"] and snap['sheets']["他"]['light'] is True
    full = vi._snapshot_book(wb)
    assert 'light' not in full['sheets']["他"]


def _base(values, formulas=None, **kw):
    s = {'used': 'A1:B2', 'values': values, 'formulas': formulas or {}, 'hidden': (), 'cf': 0, 'validation': '',
         'filter': '', 'merged': None, 'tables': {}, 'charts': 0}
    s.update(kw)
    return s


def test_inv_compare_light_other_sheet_detects_constant_change_but_not_recalc():
    before = {'sheets': {'own': _base([['1']]), 'other': _base([['a', '=SUM(own!A1)'], ['b', 'c']], {'B1': '=SUM(own!A1)'}, light=True)},
              'names': {}, 'order': ['own', 'other'], 'calc': None}
    now_same = {'sheets': {'own': _base([['2']]),
                           'other': _base([['a', '=SUM(own!A1)'], ['b', 'c']], {'B1': '=SUM(own!A1)'}, light=True)},
                'names': {}, 'order': ['own', 'other'], 'calc': None}
    assert vi._inv_compare(before, now_same, 'own') == []
    now_bad = {'sheets': {'own': _base([['2']]),
                          'other': _base([['a', '=SUM(own!A1)'], ['B', 'c']], {'B1': '=SUM(own!A1)'}, light=True)},
               'names': {}, 'order': ['own', 'other'], 'calc': None}
    bad = vi._inv_compare(before, now_bad, 'own')
    assert len(bad) == 1 and "other" in bad[0] and "A2" in bad[0]


def test_inv_compare_promoted_light_sheet_skips_hidden_check():
    # 控えでは軽かったシートに後から書いた（own に昇格）→ 隠れ行の照合は控えに無いので咎めない
    before = {'sheets': {'own': _base([['1']]), 'later': _base([['a']], light=True)},
              'names': {}, 'order': ['own', 'later'], 'calc': None}
    now = {'sheets': {'own': _base([['1']]), 'later': _base([['a']], hidden=(5,))},
           'names': {}, 'order': ['own', 'later'], 'calc': None}
    assert vi._inv_compare(before, now, {'own', 'later'}) == []


def test_inv_violations_reads_full_for_sheets_that_were_full(monkeypatch):
    calls = {}

    def fake_snapshot(wb, own=None):
        calls['own'] = set(own) if own is not None else None
        return {'sheets': {}, 'names': {}, 'order': [], 'calc': None}
    monkeypatch.setattr(vi, "_snapshot_book", fake_snapshot)
    before = {'sheets': {'a': _base([['1']]), 'b': _base([['1']], light=True), 'c': _base([['1']])},
              'names': {}, 'order': ['a', 'b', 'c'], 'calc': None}
    vi._inv_violations(object(), before, 'a')
    assert calls['own'] == {'a', 'c'}


# ================================================================
# フック（「表示」「発表」では発火しない）
# ================================================================

def _hook():
    path = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(
        os.path.abspath(__file__))))), ".claude", "scripts", "user_prompt_submit_excel_rule.py")
    if not os.path.exists(path):
        pytest.skip("フックのスクリプトがこの配置に無い（公開リポ側）")
    spec = importlib.util.spec_from_file_location("hook_excel_rule", path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


@pytest.mark.parametrize("prompt,want", [
    ("この表を直して", True), ("シートの D3 を見て", True), ("集計表を作って", True), ("マクロが動かない", True),
    ("表示が崩れる", False), ("発表の資料", False), ("代表に聞いて", False), ("キャンセルして", False),
    ("フェイスブックに投稿", False), ("表示の話と、ついでに表も整えて", True), ("エクセルを開いて", True),
])
def test_hook_wants_excel(prompt, want):
    assert _hook().wants_excel(prompt) is want


# ================================================================
# repair（マクロ修理の材料を 1 手で・2026-09-17）
# ================================================================

def _repair_parts(**over):
    parts = {'book': 'ポスター.xlsm', 'module': '写真貼り付け', 'proc': '写真の貼り付け', 'kind': 'Sub', 'n_lines': 3,
             'code': "Sub 写真の貼り付け()\n    x = 1\nEnd Sub\n", 'saved': '_last_proc.vba', 'shortcut': None,
             'buttons': [], 'form_callers': [], 'auto': False, 'callers': [], 'callers2': [], 'callees': [],
             'callees2': [], 'compile': {'ok': True, 'state': 'compiled', 'detail': '全体コンパイル OK'},
             'checks': [], 'backup': None}
    parts.update(over)
    return parts


@pytest.mark.core
def test_repair_report_order_and_untruncated_code():
    code = "Sub 写真の貼り付け()\n" + "\n".join(f"    x{i} = {i}" for i in range(300)) + "\nEnd Sub\n"
    parts = _repair_parts(
        code=code, n_lines=302, shortcut='Ctrl+Shift+K', buttons=['名前変換/Button 3'],
        form_callers=['メニューForm.CommandButton18_Click'], callers=[('メニューForm', 'CommandButton18_Click')],
        callees=[('図形測定', '基準設定ツール起動')], callees2=[('図形測定', '円描画')],
        compile={'ok': False, 'state': 'error',
                 'detail': '[写真貼り付け] 写真の貼り付け:82: On Error GoTo Errorgo ― 行ラベルが定義されていません。'},
        checks=["VBM012 行 82: 飛び先ラベル 'Errorgo' がありません: On Error GoTo Errorgo"],
        backup={'label': 'backups/ポスター_写真貼り付け_20260916_205700.bas', 'minus': 1, 'plus': 2,
                'diff': ['--- a', '+++ b', '-x', '+y', '+z']})
    lines = dt._repair_report(parts)
    text = "\n".join(lines)
    heads = [ln.split('（')[0].split(':')[0] for ln in lines if ln.startswith('■ ')]
    assert heads == ['■ 入口', '■ 呼び元', '■ 呼び先', '■ コンパイル', '■ check', '■ 直前の控えとの差分'], "①〜⑥ の順"
    assert lines[1] == "モジュール  : 写真貼り付け" and lines[2] == "プロシージャ: 写真の貼り付け"
    assert "    x299 = 299" in text, "本文は切らない"
    assert "ショートカット Ctrl+Shift+K" in text and "シートのボタン 名前変換/Button 3" in text
    assert "フォーム メニューForm.CommandButton18_Click" in text
    assert "呼び元（直接 1・間接 0）: [メニューForm] CommandButton18_Click" in text
    assert "呼び先（直接 1・間接 1）: [図形測定] 基準設定ツール起動 ／ 間接: [図形測定] 円描画" in text
    assert "不通過（コンパイル エラー）  [写真貼り付け] 写真の貼り付け:82:" in text
    assert "check（error 級・このプロシージャ）: 1 件" in text and "VBM012 行 82" in text
    assert "-1 +2 行" in text and "  +y" in text
    assert lines[-1].startswith("直す:") and "code-replace" in lines[-1] and "replace-procedure -y --module 写真貼り付け" in lines[-1]
    import vbam_macro as vmac
    assert vmac._GET_MODULE_RE.search(text).group(1) == "写真貼り付け", "agent の材料がモジュール名を拾える形"


@pytest.mark.core
def test_repair_report_says_when_there_is_nothing():
    text = "\n".join(dt._repair_report(_repair_parts()))
    assert "（ショートカット・ボタン・フォームからは呼ばれていない" in text
    assert "呼び元（直接 0・間接 0）: （なし）" in text and "（なし＝単体で完結）" in text
    assert "通過（コンパイルしました）  全体コンパイル OK" in text
    assert "check（error 級・このプロシージャ）: 0 件（なし）" in text and "（控えなし）" in text
    missing = "\n".join(dt._repair_report(_repair_parts(backup={'label': 'backups/x.bas', 'minus': 0, 'plus': 0,
                                                                 'diff': [], 'missing': True})))
    assert "backups/x.bas にこのプロシージャは無い" in missing
    same = "\n".join(dt._repair_report(_repair_parts(backup={'label': 'backups/x.bas', 'minus': 0, 'plus': 0, 'diff': []})))
    assert "backups/x.bas と同じ" in same
    # 名前違いで呼んでいる（ポスターの ③: CommandButton18_Click が「長さ面積測定の基準設定ツール起動」を呼ぶ）
    near = "\n".join(dt._repair_report(_repair_parts(
        proc='基準設定ツール起動', near_calls=[('メニューForm', 'CommandButton18_Click', '長さ面積測定の基準設定ツール起動', 80)])))
    assert "名前違いで呼んでいる: [メニューForm] CommandButton18_Click:80 → 長さ面積測定の基準設定ツール起動（存在しない名前）" in near


def test_repair_wired_and_proc_body_from_bas():
    assert vm.raw_command(vm._command_table()["repair"]) is dt.cmd_repair
    ns = vm.build_parser().parse_args(["repair", "写真の貼り付け", "--module", "写真貼り付け"])
    assert ns.posargs == ["写真の貼り付け"] and ns.module_opt == "写真貼り付け"
    bas = ('Attribute VB_Name = "M"\r\nSub A()\r\nAttribute A.VB_ProcData.VB_Invoke_Func = "k\\n14"\r\n    x = 1\r\nEnd Sub\r\n'
           '\r\n\' 説明\r\nSub B()\r\n    y = 2\r\nEnd Sub\r\n')
    assert dt._proc_body_from_bas(bas, "a") == "Sub A()\n    x = 1\nEnd Sub"
    assert dt._proc_body_from_bas(bas, "B") == "' 説明\nSub B()\n    y = 2\nEnd Sub"
    assert dt._proc_body_from_bas(bas, "C") is None


def test_latest_module_backup_picks_newest_of_that_book_and_module(tmp_path, monkeypatch):
    monkeypatch.setattr(dt, "BACKUP_DIR", str(tmp_path))
    old = tmp_path / "ポスター_写真貼り付け_20260101_000000.bas"
    new = tmp_path / "ポスター_写真貼り付け_20260916_205700.bas"
    other = tmp_path / "ポスター_メニュー_20260917_000000.bas"
    for f in (old, new, other):
        f.write_bytes(b"x")
    os.utime(old, (time.time() - 100,) * 2)
    assert dt._latest_module_backup("ポスター", "写真貼り付け") == str(new)
    assert dt._latest_module_backup("ポスター", "無い") is None
    assert dt._latest_module_backup("別の本", "写真貼り付け") is None


# ================================================================
# patch-procedure & 書き込み検証のユニットテスト
# ================================================================

@pytest.mark.core
def test_patch_procedure_parser_and_wiring():
    # パーサーのパース検証
    p = vm.build_parser()
    ns = p.parse_args(["patch-procedure", "秀コンボ.xlsm", "テストSub",
                       "--target", "Dim x As Long", "--replacement", "Dim x As Double",
                       "--module", "Module1", "-y"])
    assert ns.posargs == ["秀コンボ.xlsm", "テストSub"]
    assert ns.target == "Dim x As Long"
    assert ns.replacement == "Dim x As Double"
    assert ns.module_opt == "Module1"
    assert ns.yes is True

    # コマンドテーブルと権限テーブルの配線検証
    assert "patch-procedure" in vm._command_table()
    import vbam_vba as vv
    assert vm.raw_command(vm._command_table()["patch-procedure"]) is vv.cmd_patch_procedure
    write_cmds = {name for name, _ in vv._CAPABILITIES["write"]}
    assert "patch-procedure" in write_cmds


@pytest.mark.core
def test_patch_procedure_logic_counts_and_validation(monkeypatch, capsys):
    import vbam_vba as vv

    # 1. target が未指定の場合
    class ArgsEmpty:
        posargs = ["テストSub"]
        module_opt = None
        target = None
        replacement = None
        target_file_opt = None
        replacement_file_opt = None
        yes = True

    assert vv.cmd_patch_procedure(ArgsEmpty()) is False
    out = capsys.readouterr().out
    assert "エラー: --target または --target-file で置換対象の文字列を指定してください" in out

    # 2. get_workbook と _extract_proc のモック
    dummy_code = "Sub テストSub()\n    Dim a As Long\n    Dim b As Long\n    a = 10\nEnd Sub\n"
    monkeypatch.setattr(vv, "get_workbook", lambda f: ("dummy_xl", "dummy_wb"))
    monkeypatch.setattr(vv, "_extract_proc", lambda wb, mod, name: ("Module1", dummy_code))

    # 3. target が見つからない (count == 0)
    class ArgsNotFound:
        posargs = ["テストSub"]
        module_opt = "Module1"
        target = "Dim c As Long"
        replacement = "Dim c As Double"
        target_file_opt = None
        replacement_file_opt = None
        yes = True

    assert vv.cmd_patch_procedure(ArgsNotFound()) is False
    out = capsys.readouterr().out
    assert "target 文字列がプロシージャ 'テストSub' 内に見つかりません" in out

    # 4. target が複数箇所見つかる (count > 1)
    class ArgsMultiple:
        posargs = ["テストSub"]
        module_opt = "Module1"
        target = "Dim "
        replacement = "Dim "
        target_file_opt = None
        replacement_file_opt = None
        yes = True

    assert vv.cmd_patch_procedure(ArgsMultiple()) is False
    out = capsys.readouterr().out
    assert "複数（2箇所）見つかりました" in out

    # 5. 一意に特定できて正常置換（replace-procedure への引き渡し確認）
    replaced_args = []
    monkeypatch.setattr(vv, "cmd_replace_procedure", lambda args: replaced_args.append(args) or True)

    class ArgsSuccess:
        posargs = ["テストSub"]
        module_opt = "Module1"
        target = "Dim a As Long"
        replacement = "Dim a As Double"
        target_file_opt = None
        replacement_file_opt = None
        yes = True

    assert vv.cmd_patch_procedure(ArgsSuccess()) is True
    assert len(replaced_args) == 1
    assert replaced_args[0].module_opt == "Module1"
    assert replaced_args[0].yes is True
    # _last_proc.vba に書き込まれた内容を確認
    with open(vv.LAST_PROC_FILE, "r", encoding="utf-8") as f:
        content = f.read()
    assert "Dim a As Double" in content
    assert "Dim b As Long" in content

    # 6. 大文字小文字の違い（Case-Insensitive）でも正常置換できること
    class ArgsCaseInsensitive:
        posargs = ["テストSub"]
        module_opt = "Module1"
        target = "dim a as long"  # 小文字で指定
        replacement = "Dim a As Currency"
        target_file_opt = None
        replacement_file_opt = None
        yes = True

    assert vv.cmd_patch_procedure(ArgsCaseInsensitive()) is True
    with open(vv.LAST_PROC_FILE, "r", encoding="utf-8") as f:
        content_case = f.read()
    assert "Dim a As Currency" in content_case


def test_report_write_result_error_and_hash_detection(capsys):
    import vbam_edit as ve

    class DummyCell:
        def __init__(self, addr, text):
            self.Address = addr
            self.Text = text

    class DummyCells:
        def __init__(self, cell_list):
            self._list = cell_list

        @property
        def CountLarge(self):
            return len(self._list)

        def __iter__(self):
            return iter(self._list)

    class DummyRange:
        def __init__(self, cells, errors=None):
            self.Cells = DummyCells(cells)
            self._errors = errors or []

        def SpecialCells(self, typ, flag):
            if typ == -4123 and self._errors:
                return self._errors
            raise Exception("No cells found")

    # 1. 正常なセル
    r_ok = DummyRange([DummyCell("$A$1", "100"), DummyCell("$B$1", "200")])
    ve._report_write_result(None, r_ok)
    out = capsys.readouterr().out
    assert "⚠" not in out

    # 2. 数式エラー検出
    err_cell = DummyCell("$A$1", "#REF!")
    r_err = DummyRange([err_cell], errors=[err_cell])
    ve._report_write_result(None, r_err)
    out = capsys.readouterr().out
    assert "⚠ 【要修正】書き込み結果に数式エラーがあります: 1件 （A1=#REF!）" in out

    # 3. 列幅不足（###）検出
    hash_cell = DummyCell("$C$1", "#####")
    r_hash = DummyRange([hash_cell])
    ve._report_write_result(None, r_hash)
    out = capsys.readouterr().out
    assert "⚠ 【表示崩れ】列幅不足により '###' 表示になっているセルがあります: 1件 （C1(幅不足)）" in out

    # 4. 1 セルだけ書いたときの SpecialCells はシート全体に化ける。書いていない所のエラーは数えない（2026-10-28 点検）
    elsewhere = DummyCell("$Z$9", "#N/A")
    r_one = DummyRange([DummyCell("$A$1", "100")], errors=[elsewhere])
    ve._report_write_result(None, r_one)
    out = capsys.readouterr().out
    assert "要修正" not in out
    r_one_err = DummyRange([DummyCell("$A$1", "#REF!")], errors=[elsewhere, DummyCell("$A$1", "#REF!")])
    ve._report_write_result(None, r_one_err)
    out = capsys.readouterr().out
    assert "数式エラーがあります: 1件 （A1=#REF!）" in out


# ================================================================
# unstick（Excel の詰まり判定テスト）
# ================================================================

@pytest.mark.core
def test_unstick_classify_reset_dialog():
    """「プロジェクトがリセットされます」ダイアログで OK ボタンが特定されること。"""
    title = "Microsoft Visual Basic"
    body = "このアクションを実行するとプロジェクトがリセットされます。実行しますか?"
    buttons = [(1001, "OK", 1), (1002, "キャンセル", 2), (1003, "ヘルプ", 3)]
    act, btn = vc.classify_unstick_dialog(title, body, buttons)
    assert act == "reset_ok"
    assert btn == (1001, "OK", 1)


def test_unstick_classify_manual_dialog():
    """リセット以外のダイアログは manual 扱いになること。"""
    title = "Microsoft Excel"
    body = "変更を保存しますか?"
    buttons = [(2001, "保存(&S)", 6), (2002, "保存しない(&N)", 7), (2003, "キャンセル", 2)]
    act, btn = vc.classify_unstick_dialog(title, body, buttons)
    assert act == "manual"
    assert btn is None


def test_unstick_classify_recovery_dialog():
    """「ドキュメントの回復」ダイアログでファイルを残す側が選ばれ、削除のみなら押さないこと。"""
    title = "ドキュメントの回復"
    body = "回復したファイルを後で表示しますか?"
    # 前者を選ぶケース
    buttons_keep = [
        (3001, "はい、後で表示できるようにします (推奨)", 1),
        (3002, "いいえ、ファイルを削除します", 2)
    ]
    act, btn = vc.classify_unstick_dialog(title, body, buttons_keep)
    assert act == "recovery_keep"
    assert btn == (3001, "はい、後で表示できるようにします (推奨)", 1)

    # ボタンが「削除」だけのケース → 押さない（manual）
    buttons_delete_only = [
        (3002, "いいえ、ファイルを削除します", 2)
    ]
    act2, btn2 = vc.classify_unstick_dialog(title, body, buttons_delete_only)
    assert act2 == "manual"
    assert btn2 is None


def test_unstick_command_wired():
    """unstick コマンドがテーブルに配線されていること。"""
    table = vm._command_table()
    assert "unstick" in table
    assert vm.raw_command(table["unstick"]) is vc.cmd_unstick


@pytest.mark.core
def test_import_module_and_close_vbe_wired():
    """import-module と close-vbe コマンドがテーブルに配線されていること。"""
    table = vm._command_table()
    assert "import-module" in table
    assert vm.raw_command(table["import-module"]) is vm.cmd_import_module
    assert "close-vbe" in table
    assert vm.raw_command(table["close-vbe"]) is vc.cmd_close_vbe

    p = vm.build_parser()
    ns = p.parse_args(["import-module", "a.bas", "b.cls", "--book", "Test.xlsm", "--replace", "-y"])
    assert ns.posargs == ["a.bas", "b.cls"]
    assert ns.book_opt == "Test.xlsm"
    assert ns.replace is True
    assert ns.yes is True


class _FakeWin:
    def __init__(self, visible):
        self.Visible = visible


class _FakeVBE:
    def __init__(self, visible):
        self.MainWindow = _FakeWin(visible)


class _FakeApp:
    def __init__(self, hwnd, vbe_visible):
        self.Hwnd = hwnd
        self.VBE = _FakeVBE(vbe_visible)


@pytest.mark.core
def test_close_vbe_hides_by_com_and_never_posts_wm_close(monkeypatch):
    """close-vbe は VBE を COM で隠すだけ。窓に WM_CLOSE を送ると Excel ごと閉じる（2026-10-16 再現）。"""
    import win32gui
    posted = []
    monkeypatch.setattr(win32gui, "PostMessage", lambda *a: posted.append(a))
    user = _FakeApp(100, True)
    hidden = _FakeApp(200, False)

    class _Wb:
        def __init__(self, app):
            self.Application = app
    monkeypatch.setattr(vc, "_running_excel_workbooks", lambda: [_Wb(user), _Wb(user)])
    monkeypatch.setattr(vc, "_get_active_excel", lambda: hidden)
    assert vc.cmd_close_vbe() is True
    assert user.VBE.MainWindow.Visible is False      # ROT 先頭でない使う人の Excel も隠す
    assert posted == []


@pytest.mark.core
def test_restore_after_register_makes_excel_visible_and_reopens_book(tmp_path):
    """更新登録の後は「Excel が見えていて、焼く元のブックが開いている」に戻す（2026-10-16）。"""
    import vbam_vba as vv
    src = tmp_path / "秀コンボ.xlsm"
    src.write_bytes(b"x")

    class _Book:
        def __init__(self, name):
            self.Name = name
            self.active = False

        def Activate(self):
            self.active = True

    class _Books:
        def __init__(self):
            self.items = []

        def __iter__(self):
            return iter(self.items)

        def __call__(self, name):
            return next(b for b in self.items if b.Name == name)

        def Open(self, path):
            self.items.append(_Book(os.path.basename(path)))

    class _Xl:
        Visible = False
        ScreenUpdating = False
        EnableEvents = False
        DisplayAlerts = True

        def __init__(self):
            self.Workbooks = _Books()

    xl = _Xl()
    vv._restore_after_register(xl, "秀コンボ.xlsm", str(src), True)
    assert xl.Visible is True
    assert xl.ScreenUpdating is True and xl.EnableEvents is True
    assert [b.Name for b in xl.Workbooks] == ["秀コンボ.xlsm"]
    assert xl.Workbooks("秀コンボ.xlsm").active


class _FakeTab:
    def __init__(self):
        self.ColorIndex, self.Color = -4142, 0


class _FakeSheet:
    def __init__(self, wb, code, name, visible=-1):
        self._wb, self.CodeName, self.Name, self.Visible = wb, code, name, visible
        self.Tab, self.ProtectContents = _FakeTab(), False

    @property
    def Index(self):
        return self._wb._sheets.index(self) + 1

    def Move(self, Before=None):
        self._wb._sheets.remove(self)
        self._wb._sheets.insert(self._wb._sheets.index(Before), self)

    def Delete(self):
        self._wb._sheets.remove(self)

    def Unprotect(self):
        self.ProtectContents = False


class _FakeBook:
    def __init__(self):
        self._sheets, self.Application = [], type('A', (), {'DisplayAlerts': True})()

    @property
    def Sheets(self):
        wb = self

        class _S(list):
            def __call__(self, i):
                return wb._sheets[i - 1]
        return _S(self._sheets)


def test_undo_restores_sheet_layout_20261029():
    """agent --undo がシートの名前・並び・増えたシート・表示・保護を戻す（2026-10-29 072: 名前を変える・写す・並べ替える棚が戻らなかった）"""
    import vbam_undo as u
    wb = _FakeBook()
    wb._sheets = [_FakeSheet(wb, 'Sheet1', '売上表'), _FakeSheet(wb, 'Sheet2', '月次'), _FakeSheet(wb, 'Sheet3', 'メモ', 0)]
    layout = u._sheet_layout(wb)
    assert [e['name'] for e in layout] == ['売上表', '月次', 'メモ']
    # 棚が名前を変え・写し・名前順に並べ・隠したシートを出し・保護した
    wb._sheets[0].Name = '売上'
    wb._sheets.insert(1, _FakeSheet(wb, 'Sheet4', '売上 (2)'))
    wb._sheets.reverse()
    wb._sheets[0].Visible = -1
    wb._sheets[1].ProtectContents = True
    u._restore_layout(wb, layout)
    assert [(s.Name, s.Visible, s.ProtectContents) for s in wb._sheets] == [('売上表', -1, False), ('月次', -1, False), ('メモ', 0, False)]
    assert wb.Application.DisplayAlerts is True


def test_undo_layout_skipped_without_code_names_20261029():
    """コード名が読めないブックでは並びを控えない（戻すときの目印が無い）"""
    import vbam_undo as u
    wb = _FakeBook()
    wb._sheets = [_FakeSheet(wb, '', 'Sheet1')]
    assert u._sheet_layout(wb) == []

def test_vba_save_says_when_the_book_had_unsaved_changes_before(monkeypatch, capsys):
    """マクロを書き換えて保存するとき、道具が触る前から未保存の変更があったら 1 回だけ言う（2026-10-29 総点検 9）。"""
    class WB:
        def __init__(self, name, saved):
            self.Name, self.FullName, self.Saved, self.saves = name, rf"C:\x\{name}", saved, 0

        def Save(self):
            self.saves += 1
            self.Saved = True

    dirty, clean = WB("売上.xlsm", False), WB("台帳.xlsm", True)
    for wb in (dirty, clean):
        monkeypatch.setattr(vc, "get_workbook", lambda t=None, wb=wb: (None, wb))

        @vc.remembers_unsaved
        def cmd(args, wb=wb):
            wb.Saved = False                      # マクロの書き換えで未保存になる
            vc.save_vba_book(wb)
            vc.save_vba_book(wb)                  # 2 回保存しても言うのは 1 回
            return True

        assert cmd(argparse.Namespace(posargs=[])) is True
    out = capsys.readouterr().out
    assert out.count("保存していない変更") == 1 and "売上.xlsm" in out and "台帳.xlsm" not in out
    assert vc._unsaved_before == {} and vc._unsaved_said == set()


@pytest.mark.core
def test_open_tells_an_encrypted_book_from_a_plain_one(tmp_path):
    """パスワード付きの .xlsx は OLE の箱（D0CF11E0）・ふだんは zip（2026-10-29 総点検 18）。.xls は見分けない。"""
    import vbam_edit as ve
    ole = bytes.fromhex('d0cf11e0a1b11ae1') + bytes(8)
    enc, plain, xls = tmp_path / "a.xlsx", tmp_path / "b.xlsx", tmp_path / "c.xls"
    enc.write_bytes(ole)
    plain.write_bytes(bytes.fromhex('504b0304') + bytes(12))
    xls.write_bytes(ole)
    assert ve._is_encrypted_book(str(enc)) and not ve._is_encrypted_book(str(plain))
    assert not ve._is_encrypted_book(str(xls)) and not ve._is_encrypted_book(str(tmp_path / "無い.xlsx"))


# ---- py_fix（直す・構文の確かめ・読み直し・当たる試験を 1 回で・2026-12-04） ----


def _pyfix_setup(tmp_path):
    (tmp_path / "mod_a.py").write_bytes(b"def f():\r\n    return 1\r\n")
    (tmp_path / "test_mod_a.py").write_text("import mod_a\n", encoding="utf-8")
    (tmp_path / "other.py").write_text("x = 1\n", encoding="utf-8")
    calls = {"reload": 0, "tests": []}

    def reload_fn():
        calls["reload"] += 1
        return "[SUCCESS] reloaded"

    def run_tests(args):
        calls["tests"].append(list(args))
        return "[OK] 試験"
    return calls, reload_fn, run_tests


def test_py_fix_keeps_crlf_reloads_and_runs_only_related_tests(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    calls, rf, rt = _pyfix_setup(tmp_path)
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "    return 1", "new": "    return 2\n    # 二"}],
                           root=tmp_path, reload_fn=rf, run_tests=rt)
    assert out.startswith("[OK]"), out
    assert (tmp_path / "mod_a.py").read_bytes() == "def f():\r\n    return 2\r\n    # 二\r\n".encode("utf-8")
    assert calls["reload"] == 1
    assert calls["tests"] == [["test_mod_a.py"]]


def test_py_fix_miss_or_syntax_error_writes_nothing(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    calls, rf, rt = _pyfix_setup(tmp_path)
    before = (tmp_path / "mod_a.py").read_bytes()
    out = vm.py_fix_core([{"file": "other.py", "old": "x = 1", "new": "x = 2"},
                            {"file": "mod_a.py", "old": "return 9", "new": "return 3"}],
                           root=tmp_path, reload_fn=rf, run_tests=rt)
    assert out.startswith("[NG]") and "0 か所" in out
    assert (tmp_path / "other.py").read_text(encoding="utf-8") == "x = 1\n"
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "return 1", "new": "return (1"}],
                           root=tmp_path, reload_fn=rf, run_tests=rt)
    assert out.startswith("[NG]") and "構文" in out
    assert (tmp_path / "mod_a.py").read_bytes() == before
    assert calls["reload"] == 0 and calls["tests"] == []


def test_py_fix_same_edit_twice_is_not_applied_twice(tmp_path, monkeypatch):
    """送り直した同じ直し・accept が先に直した所は、外れにも二重にもしない（2026-12-25）。"""
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    _calls, rf, rt = _pyfix_setup(tmp_path)
    one = {"file": "mod_a.py", "old": "return 1", "new": "return 1 + len('abcdef')"}
    out = vm.py_fix_core([one, dict(one)], root=tmp_path, reload_fn=rf, run_tests=rt)
    text = (tmp_path / "mod_a.py").read_text(encoding="utf-8")
    assert out.startswith("[OK]") and "2 本目は、もうこの形" in out and text.count("len('abcdef')") == 1, (out, text)
    two = {"file": "mod_a.py", "old": "return 1 + len('abcdef')", "new": "return 7 + 0"}
    out = vm.py_fix_core([two, dict(two)], root=tmp_path, reload_fn=rf, run_tests=rt)
    assert out.startswith("[OK]") and "もうこの形" in out and (tmp_path / "mod_a.py").read_text(encoding="utf-8").count("return 7 + 0") == 1, out


def test_py_fix_crash_tells_the_reason_the_place_and_whether_it_wrote(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    _calls, rf, _rt = _pyfix_setup(tmp_path)
    info = {}
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "return 1", "new": "return 2"}], root=tmp_path, reload_fn=rf,
                         run_tests=lambda args: 1 // 0, info=info)
    assert out.startswith("[NG] 道具の中で止まりました（ZeroDivisionError") and "test_devtools.py:L" in out, out
    assert "直しは書いてあります" in out and info["why"] == "crash" and not info["ok"]


def test_py_fix_symbol_edits_count_and_func_scope(tmp_path, monkeypatch):
    """名前で直す（差し替え・足す）・count（数が合えば全部・違えば場所を返して書かない）・func で関数の中に絞る（2026-12-10 Serena に学んだ）。"""
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    (tmp_path / "m.py").write_text(
        "def f(x):\n    return x\n\n\ndef g():\n    a = 1\n    b = 1\n    return f(a) + f(b)\n", encoding="utf-8")
    ok = vm.py_fix_core([{"file": "m.py", "symbol": "f", "body": "def f(x):\n    return x * 2\n"},
                         {"file": "m.py", "after": "g", "body": "def h():\n    return g() + 1\n"},
                         {"file": "m.py", "old": "= 1", "new": "= 2", "count": 2, "func": "g"}], test="none", root=tmp_path)
    assert ok.startswith("[OK]") and "名前で: f を差し替えた" in ok, ok
    txt = (tmp_path / "m.py").read_text(encoding="utf-8")
    assert "    return x * 2\n" in txt and "    a = 2\n    b = 2\n" in txt and "\n\n\ndef h():\n    return g() + 1\n" in txt, txt
    ng = vm.py_fix_core([{"file": "m.py", "old": "= 2", "new": "= 3", "count": 3}], test="none", root=tmp_path)
    assert ng.startswith("[NG]") and "2 か所（L6・L7）" in ng and "count の 3" in ng, ng
    ng2 = vm.py_fix_core([{"file": "m.py", "old": "= 2", "new": "= 3"}], test="none", root=tmp_path)
    assert ng2.startswith("[NG]") and "2 か所（L6・L7）" in ng2 and '"count": 2' in ng2, ng2
    assert "    a = 2\n" in (tmp_path / "m.py").read_text(encoding="utf-8")


def test_py_fix_stops_on_unknown_names_and_callers_that_no_longer_fit(tmp_path, monkeypatch):
    """知らない名前を使う・引数を足した/消した関数の呼び元が合わなくなるなら書かない（同じ回で呼び元も直せば通る・force で外せる）。"""
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    (tmp_path / "m.py").write_text("def f(x):\n    return x\n", encoding="utf-8")
    (tmp_path / "n.py").write_text("import m\n\n\ndef use():\n    return m.f(1)\n", encoding="utf-8")
    ng = vm.py_fix_core([{"file": "m.py", "symbol": "f", "body": "def f(x, y):\n    return x + y\n"}], test="none", root=tmp_path)
    assert ng.startswith("[NG]") and "呼び元と合わなくなる" in ng and "n.py:L5（use）" in ng and "y が渡っていない" in ng, ng
    assert (tmp_path / "m.py").read_text(encoding="utf-8") == "def f(x):\n    return x\n"
    ok = vm.py_fix_core([{"file": "m.py", "symbol": "f", "body": "def f(x, y):\n    return x + y\n"},
                         {"file": "n.py", "old": "m.f(1)", "new": "m.f(1, 2)"}], test="none", root=tmp_path)
    assert ok.startswith("[OK]"), ok
    ok2 = vm.py_fix_core([{"file": "m.py", "symbol": "f", "body": "def f(x, y, z=0):\n    return x + y + z\n"}],
                         test="none", root=tmp_path)
    assert ok2.startswith("[OK]") and "[呼び元] 引数が変わった" in ok2 and "呼び元 1 件はそのまま合う" in ok2, ok2
    undef = vm.py_fix_core([{"file": "n.py", "old": "m.f(1, 2)", "new": "m.f(1, zz)"}], test="none", root=tmp_path)
    assert undef.startswith("[NG]") and "zz" in undef and "import m" in undef, undef
    gone = vm.py_fix_core([{"file": "m.py", "symbol": "f", "delete": True}], test="none", root=tmp_path)
    assert gone.startswith("[NG]") and "「f」はもう無い" in gone, gone
    forced = vm.py_fix_core([{"file": "m.py", "symbol": "f", "delete": True, "force": True}], test="none", root=tmp_path)
    assert forced.startswith("[OK]") and "force で進めた" in forced, forced


def test_py_fix_refuses_outside_root_and_bas(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    sub = tmp_path / "root"
    sub.mkdir()
    (tmp_path / "outside.py").write_text("a = 1\n", encoding="utf-8")
    (sub / "m.bas").write_text("x", encoding="utf-8")
    out = vm.py_fix_core([{"file": str(tmp_path / "outside.py"), "old": "a = 1", "new": "a = 2"},
                            {"file": "m.bas", "old": "x", "new": "y"}], root=sub)
    assert out.startswith("[NG]") and "外" in out and ".bas" in out


def test_py_fix_undo_restores_and_removes_created(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    calls, rf, rt = _pyfix_setup(tmp_path)
    out = vm.py_fix_core([{"file": "other.py", "old": "x = 1", "new": "x = 5"},
                            {"file": "new_mod.py", "old": "", "new": "y = 1\n"}],
                           test="none", root=tmp_path, reload_fn=rf, run_tests=rt)
    assert out.startswith("[OK]") and (tmp_path / "new_mod.py").exists()
    out = vm.py_fix_core(undo=True, root=tmp_path, reload_fn=rf)
    assert out.startswith("[OK]")
    assert (tmp_path / "other.py").read_text(encoding="utf-8") == "x = 1\n"
    assert not (tmp_path / "new_mod.py").exists()


def test_py_fix_content_creates_only_new_files(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    calls, rf, rt = _pyfix_setup(tmp_path)
    out = vm.py_fix_core([{"file": "fresh.py", "content": "y = 1\n"}, {"file": ".gitignore", "content": "*.log\n"}],
                         test="none", root=tmp_path, reload_fn=rf, run_tests=rt)
    assert out.startswith("[OK]") and (tmp_path / "fresh.py").exists() and (tmp_path / ".gitignore").exists()
    out = vm.py_fix_core([{"file": "other.py", "content": "z = 1\n"}], test="none", root=tmp_path, reload_fn=rf)
    assert out.startswith("[NG]") and (tmp_path / "other.py").read_text(encoding="utf-8") == "x = 1\n"


def test_py_fix_without_edits_runs_only_the_tests(tmp_path, monkeypatch):
    """直す物なしで test を渡すと試験だけ回す。書かない・読み直さない・前の直しの控えも残す（2026-12-24）。"""
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    calls, rf, rt = _pyfix_setup(tmp_path)
    vm.py_fix_core([{"file": "other.py", "old": "x = 1", "new": "x = 5"}], test="none", root=tmp_path, reload_fn=rf, run_tests=rt)
    calls["reload"] = 0
    for edits in ("", [], "[]"):
        out = vm.py_fix_core(edits, test="all", root=tmp_path, reload_fn=rf, run_tests=rt)
        assert out.startswith("[OK] 試験") and "何も直していません" in out and "undo" not in out, out
    vm.py_fix_core(test='test_mod_a.py -k "f or g"', root=tmp_path, reload_fn=rf, run_tests=rt)
    assert calls == {"reload": 0, "tests": [[], [], [], ["test_mod_a.py", "-k", "f or g"]]}
    assert vm.py_fix_core(test="all", root=tmp_path, run_tests=lambda a: "[NG] 試験").startswith("[NG]")
    for t in ("", "none"):
        out = vm.py_fix_core([], test=t, root=tmp_path, reload_fn=rf, run_tests=rt)
        assert out.startswith("使い方") and 'test="all"' in out, out
    assert len(calls["tests"]) == 4
    assert vm.py_fix_core(undo=True, root=tmp_path, reload_fn=rf).startswith("[OK]")
    assert (tmp_path / "other.py").read_text(encoding="utf-8") == "x = 1\n"


def test_py_fix_tool_does_not_say_fixed_when_only_testing(monkeypatch):
    """窓口の py_fix も、試験だけのときは「直しました」と言わず、公開もしない（2026-12-24）。"""
    import vba_mcp_server as ms
    import vbam_pytools
    monkeypatch.setattr(vbam_pytools, "mark", lambda *a, **k: None)
    monkeypatch.setattr(vbam_pytools, "publish_note", lambda *a, **k: "")
    monkeypatch.setattr(vbam_pytools, "publish_now", lambda *a, **k: pytest.fail("公開してはいけない"))
    for head in ("[OK] 道具の試験\n3 passed", "[NG] 道具の試験\n1 failed"):
        monkeypatch.setattr(ms.vba_manager, "run_tool_tests", lambda a, h=head: h)
        out = ms.py_fix(test="all")
        assert out.startswith(head) and "直しました" not in out and "公開" not in out, out


def test_py_inspect_searches_regex_unknown_word_and_module_name(tmp_path):
    import vbam_pytools
    (tmp_path / "mod.py").write_text("def alpha():\n    return 'needle_word'\n", encoding="utf-8")
    for target in ("/needle_[a-z]+/", "needle_word"):
        out = vbam_pytools.inspect([target], root=tmp_path)
        assert "1 件" in out and "alpha" in out and "L2>" in out
    assert "### mod.py:L1-L2 (alpha)" in vbam_pytools.inspect("mod.alpha", root=tmp_path)
    cut = vbam_pytools.inspect(["mod.py:L1-L2"], root=tmp_path, max_chars=40)
    assert "## mod.py:L1-L2" in cut and "上限 40 字" in cut


# ---- py_fix を速く（撃ち直しを減らす・当たる試験だけ先に・2026-12-24） ----
def test_py_fix_fits_copy_slips_and_resends_only_the_miss(tmp_path, monkeypatch):
    """字下げの写し違いは合わせて書く。外れたときは実物を返し、外れた 1 本だけ redo で送り直せる。"""
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    src = "def f(x):\r\n    if x:\r\n        return compute(x, 1)\r\n    return 0\r\n\r\n\r\ndef compute(a, b):\r\n    return a + b\r\n"
    (tmp_path / "m.py").write_bytes(src.encode("utf-8"))
    (tmp_path / "n.py").write_text("LIMIT = 1\n", encoding="utf-8")
    ng = vm.py_fix_core([{"file": "n.py", "old": "LIMIT = 1", "new": "LIMIT = 2"},
                         {"file": "m.py", "old": "return a - b  # 引く", "new": "return a * b"}], test="none", root=tmp_path)
    assert ng.startswith("[NG]") and "L8:     return a + b" in ng and '{"redo": 2, ' in ng and "ほかの 1 本は道具が覚えている" in ng, ng
    assert (tmp_path / "n.py").read_text(encoding="utf-8") == "LIMIT = 1\n"
    ok = vm.py_fix_core([{"redo": 2, "old": "return a + b", "new": "return a * b"}], test="none", root=tmp_path)
    assert ok.startswith("[OK]") and "2 ファイル・2 か所" in ok, ok
    assert (tmp_path / "n.py").read_text(encoding="utf-8") == "LIMIT = 2\n"
    ok = vm.py_fix_core([{"file": "m.py", "old": "if x:\n    return compute(x,1)", "new": "if x > 0:\n    return compute(x,1)"}],
                        test="none", root=tmp_path)
    assert ok.startswith("[OK]") and "1 本目は字下げのずれを合わせた（L2）" in ok, ok
    assert (tmp_path / "m.py").read_bytes() == src.replace("if x:", "if x > 0:").replace("a + b", "a * b").encode("utf-8")
    assert "全部を送って" in vm.py_fix_core([{"redo": 1}], test="none", root=tmp_path)      # 書いた後は、前の頼みを持ち越さない


def _stale(tmp_path, monkeypatch):
    """道具と、その値を見ている試験が 1 本ずつ。run_tests は本物の pytest。"""
    import py_fails
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    (tmp_path / "tmp").mkdir()
    root = tmp_path / "台"
    root.mkdir()
    (root / "mod_a.py").write_text("def f():\n    return '前'\n\n\ndef g():\n    return 1\n", encoding="utf-8")
    (root / "test_mod_a.py").write_text("import mod_a\n\n\ndef test_f():\n    assert mod_a.f() == '前'\n\n\ndef test_g():\n    assert mod_a.g() + 0 == 1\n",
                                         encoding="utf-8")

    def run(args):
        rc, out = py_fails.run_tests(args or ["test_mod_a.py"], root)
        return f"[{'OK' if rc == 0 else 'NG'}] 道具の試験（0 秒）\n{out}"
    return root, run


def test_py_fix_brings_the_stale_expectation_as_a_draft_and_accepts_it(tmp_path, monkeypatch):
    """試験が落ちたら、期待の書き直しの下書きまで返し、次の 1 手は番号だけで済む。初めから accept を並べれば 1 手で終わる（2026-12-25）。"""
    root, run = _stale(tmp_path, monkeypatch)
    info = {}
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "'前'", "new": "'後'"}], root=root, run_tests=run, info=info)
    assert "期待の書き直し 1 か所" in out and info["why"] == "test" and not info["ok"] and "'前'  →  " in out, out
    out = vm.py_fix_core([{"accept": "all"}], root=root, run_tests=run, info=info)
    assert info["ok"] and "== '後'" in (root / "test_mod_a.py").read_text(encoding="utf-8"), out
    # 道具と期待を 1 手で。戻すときは両方とも戻る
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "'後'", "new": "'次'"}, {"accept": "all"}], root=root, run_tests=run, info=info)
    assert info["ok"] and info["accepted"] == 1 and "期待が古かった 1 か所" in out and "== '次'" in (root / "test_mod_a.py").read_text(encoding="utf-8"), out
    assert vm.py_fix_core(undo=True, root=root).startswith("[OK]")
    assert "'後'" in (root / "mod_a.py").read_text(encoding="utf-8") and "== '後'" in (root / "test_mod_a.py").read_text(encoding="utf-8")


def test_py_fix_never_rewrites_expectations_when_the_tool_itself_is_broken(tmp_path, monkeypatch):
    root, run = _stale(tmp_path, monkeypatch)
    before = (root / "test_mod_a.py").read_bytes()
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "'前'", "new": "'後'"}, {"file": "mod_a.py", "old": "return 1", "new": "return [][0]"},
                          {"accept": "all"}], root=root, run_tests=run)
    assert "期待の書き直し 1 か所" in out and "IndexError" in out and "mod_a.py:L6" in out, out
    assert (root / "test_mod_a.py").read_bytes() == before


def test_py_fix_never_rewrites_an_expectation_written_in_the_same_fix(tmp_path, monkeypatch):
    """直しと一緒に書いた期待は狙いそのもの。実際の値に合わせて書き直すと、道具の間違いを見逃す（2026-12-25）。"""
    root, run = _stale(tmp_path, monkeypatch)
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "return 1", "new": "return 3"},
                          {"file": "test_mod_a.py", "old": "mod_a.g() + 0 == 1", "new": "mod_a.g() + 0 == 2"}, {"accept": "all"}], root=root, run_tests=run)
    assert "今の直しで書いたもの" in out and "期待の書き直し" not in out, out
    assert "== 2" in (root / "test_mod_a.py").read_text(encoding="utf-8")


def test_py_fix_all_with_edits_waits_only_for_the_near_tests(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    calls, rf, rt = _pyfix_setup(tmp_path)
    out = vm.py_fix_core([{"file": "mod_a.py", "old": "    return 1", "new": "    return 2"}], test="all", root=tmp_path, reload_fn=rf, run_tests=rt)
    assert calls["tests"] == [["test_mod_a.py"]] and "読み替えた" in out, out
    vm.py_fix_core([{"file": "mod_a.py", "old": "    return 2", "new": "    return 3"}], test="all", root=tmp_path, reload_fn=rf, run_tests=rt, background=False)
    assert calls["tests"][-1] == []                      # 公開の前など、裏で回さないときは言われたとおり全部


def test_py_fix_line_picks_the_nearest_of_same_texts(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    (tmp_path / "m.py").write_text("def f():\n    a = 1\n    return a\n\n\ndef g():\n    a = 1\n    return a\n", encoding="utf-8")
    ng = vm.py_fix_core([{"file": "m.py", "old": "    a = 1", "new": "    a = 2"}], test="none", root=tmp_path)
    assert "2 か所（L2・L7）〔f・g の中〕" in ng and '"line": 行番号' in ng, ng
    ok = vm.py_fix_core([{"file": "m.py", "old": "    a = 1", "new": "    a = 2", "line": 8}], test="none", root=tmp_path)
    assert ok.startswith("[OK]"), ok
    assert (tmp_path / "m.py").read_text(encoding="utf-8").splitlines()[1::5] == ["    a = 1", "    a = 2"]


def test_py_fix_runs_only_tests_that_reach_the_fix(tmp_path, monkeypatch):
    monkeypatch.setattr("tempfile.tempdir", str(tmp_path / "tmp"))
    (tmp_path / "vbam_m.py").write_text("def one():\n    return 1\n\n\ndef two():\n    return 2\n", encoding="utf-8")
    (tmp_path / "test_m.py").write_text(
        "import vbam_m\n\n\ndef test_a():\n    assert vbam_m.one() == 1\n\n\ndef test_b():\n    assert vbam_m.two() == 2\n", encoding="utf-8")
    calls = []
    out = vm.py_fix_core([{"file": "vbam_m.py", "old": "return 2", "new": "return 1 + 1"}], root=tmp_path,
                         run_tests=lambda a: calls.append(a) or "[OK] 試験")
    assert out.startswith("[OK]") and calls == [["test_m.py::test_b"]], (out, calls)


def test_run_tool_tests_named_tests_do_not_start_workers(monkeypatch):
    """1 本ずつ名指しされた試験は、何本でも 150 までは並べる手を起こさない（起こす分だけ遅い）。全部のときは並べる。"""
    import subprocess
    cmds = []

    class R:
        returncode, stdout, stderr = 0, b"3 passed in 0.1s", b""
    monkeypatch.setattr(subprocess, "run", lambda cmd, **k: cmds.append(cmd) or R())
    vm.run_tool_tests([f"test_x.py::test_{i}" for i in range(12)])
    vm.run_tool_tests([])
    assert "-n" not in cmds[0] and "-n" in cmds[1], cmds


def test_stats_fix_is_wired(capsys, monkeypatch):
    import vbam_pytools
    monkeypatch.setattr(vbam_pytools, "fix_stats_text", lambda days: f"道具の直し {days}")
    args, _msg, _ = vm.parse_command_tokens(vm.build_parser(), ["stats", "--fix", "--days", "3"])
    vm._raw_command_table()["stats"](args)
    assert "道具の直し 3" in capsys.readouterr().out
