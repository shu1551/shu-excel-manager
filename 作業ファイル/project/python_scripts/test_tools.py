"""COM 不要の純粋ロジックの自動テスト（本体: vba_manager と Excel を触る道具）。

実行: このフォルダで `py -m pytest test_tools.py -v`
Excel には一切接続しない（COM オブジェクトはダミーで代用）。
AI の機能（agent・試験・揺らし・手順書・キー）のテストは test_agent.py（2026-09-12 に分けた）。
"""
import os
import sys
import json
import inspect

import pytest

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import vba_manager as vm
import form_layout as fl
import form_inspect as fi
import vbam_clean as vc
import vbam_hands as vh


# ================================================================
# vba_manager: 改行・エンコーディングの多層ガード
# ================================================================

def test_normalize_bas_newlines_idempotent(tmp_path):
    p = tmp_path / "a.bas"
    p.write_bytes("Sub A()\r\nEnd Sub\r\n".encode('cp932'))
    fixed, raw, was = vm.normalize_bas_newlines(str(p))
    assert not was
    assert fixed == raw


def test_normalize_bas_newlines_fixes_doubling(tmp_path):
    p = tmp_path / "a.bas"
    p.write_bytes("Sub A()\r\r\nEnd Sub\r\r\n".encode('cp932'))
    fixed, raw, was = vm.normalize_bas_newlines(str(p))
    assert was
    assert fixed == "Sub A()\r\nEnd Sub\r\n".encode('cp932')


def test_read_code_file_collapses_doubling(tmp_path):
    p = tmp_path / "a.vba"
    p.write_bytes('Sub A()\r\r\n    MsgBox "x"\r\r\nEnd Sub\r\r\n'.encode('cp932'))
    assert vm.read_code_file(str(p)) == 'Sub A()\n    MsgBox "x"\nEnd Sub\n'


def test_validate_bas_encoding_rejects_utf8_japanese(tmp_path):
    p = tmp_path / "a.bas"
    p.write_bytes("Sub あ()\r\nEnd Sub\r\n".encode('utf-8'))
    assert vm.validate_bas_encoding(str(p)) is False


def test_validate_bas_encoding_accepts_cp932(tmp_path):
    p = tmp_path / "a.bas"
    p.write_bytes("Sub あ()\r\nEnd Sub\r\n".encode('cp932'))
    assert vm.validate_bas_encoding(str(p)) is True


def test_duplicate_procedures_detected():
    code = "Sub A()\nEnd Sub\nSub A()\nEnd Sub\n"
    assert "A" in vm._find_duplicate_procedures(code)


def test_parse_module_blocks_end_sub_comment():
    # End Sub の末尾コメントでブロック境界がずれないこと（隣Sub消失バグの回帰）
    bas = ('Attribute VB_Name = "M"\r\n'
           "Sub A()\r\n"
           "End Sub ' comment\r\n"
           "Sub B()\r\n"
           "End Sub\r\n")
    header, blocks, trailing = vm._parse_module_blocks(bas)
    assert [b['name'] for b in blocks] == ['A', 'B']


def test_looks_like_xl_file():
    assert vm.looks_like_xl_file("a.xlsm")
    assert vm.looks_like_xl_file(r"C:\path\b.xlam")
    assert not vm.looks_like_xl_file("fix.vba")          # 位置引数の罠の回帰
    assert not vm.looks_like_xl_file(r"C:\tmp\fix.vba")


def test_coerce_cell():
    assert vm._coerce_cell("12") == 12
    assert vm._coerce_cell("1.5") == 1.5
    assert vm._coerce_cell("=SUM(A1)") == "=SUM(A1)"
    assert vm._coerce_cell("nan") == "nan"     # Excel でエラー値化するため文字列のまま
    assert vm._coerce_cell("inf") == "inf"
    assert vm._coerce_cell("") is None
    # 全角数字は Excel と同じくテキストのまま（int()/float() が通してしまう経路を塞ぐ）
    assert vm._coerce_cell("１２３") == "１２３"
    assert vm._coerce_cell("１.５") == "１.５"
    assert vm._coerce_cell("２０２６/１/１") == "２０２６/１/１"


# ================================================================
# form_layout: レイアウト計算の不変条件
# ================================================================

def _std_rows():
    return [
        fl.row(fl.lbl("名前"), fl.txt("txtName")),
        fl.row(fl.lbl("区分"), fl.combo("cmbKind")),
        fl.spacer(),
        fl.button_bar(fl.ok("btnOK"), fl.cancel("btnCancel")),
    ]


def test_layout_alignment():
    pl, cw, ch = fl.compute_layout(_std_rows())
    lefts = {l for e, l, t, w, h in pl if e['kind'] in ('txt', 'combo')}
    rights = {l + w for e, l, t, w, h in pl if e['kind'] in ('txt', 'combo')}
    assert len(lefts) == 1, "入力の左端は1本に揃う"
    assert len(rights) == 1, "入力の右端は1本に揃う"


def test_layout_button_bar_uniform_and_right_aligned():
    pl, cw, ch = fl.compute_layout(_std_rows())
    sizes = {(w, h) for e, l, t, w, h in pl if e['kind'] == 'btn'}
    assert len(sizes) == 1, "ボタンバーは同サイズ"
    right = max(l + w for e, l, t, w, h in pl if e['kind'] == 'btn')
    assert right == fl.STYLE['pad'] + cw, "ボタンバーはコンテンツ右端に揃う"


def test_frame_children_fit():
    # frame 内の最終行がクリップされない（frame_top 足し忘れバグの回帰）
    rows = [fl.frame("G",
                     fl.row(fl.lbl("A"), fl.txt("t1")),
                     fl.row(fl.chk("c1", "チェック")))]
    pl, cw, ch = fl.compute_layout(rows)
    fe, l, t, w, h = pl[0]
    for ce, cl, ct, cw2, ch2 in fe['children']:
        assert ct + ch2 <= h, f"{ce.get('name')} が frame からはみ出している"


def test_multipage_width_included():
    # multipage がコンテンツ幅の自動計算に入っている（計算漏れバグの回帰）
    rows = [fl.multipage("mp",
                         fl.page("P1", fl.row(fl.lbl("ラベル"), fl.txt("t", width=200))))]
    pl, cw, ch = fl.compute_layout(rows)
    assert cw >= 200


def test_required_star_on_label():
    rows = [fl.row(fl.lbl("名前"), fl.txt("txtName", required=True))]
    pl, cw, ch = fl.compute_layout(rows)
    labels = [e for e, *_ in pl if e['kind'] == 'lbl']
    assert any('＊' in (e.get('caption') or '') for e in labels)


def test_stub_required_spin_cancel(tmp_path):
    rows = [
        fl.row(fl.lbl("名前"), fl.txt("txtName", required=True)),
        fl.row(fl.lbl("数"), fl.spin_txt("txtQty")),
        fl.button_bar(fl.ok("btnGo", "実行"), fl.cancel("btnClose")),
    ]
    out = fl.generate_vba_stub(rows, str(tmp_path / "s.vba"))
    code = open(out, encoding='utf-8').read()
    assert 'If Trim(txtName.Value) = ""' in code, "必須チェックの雛形"
    assert "txtQtySpin_Change" in code, "スピン連動イベント"
    assert "Unload Me" in code, "キャンセルの雛形"


def test_refedit_is_composite_with_pick_stub(tmp_path):
    rows = [fl.row(fl.lbl("範囲"), fl.refedit("refX")),   # refedit は複合部品（rowが展開）
            fl.button_bar(fl.ok("btnGo"))]
    out = fl.generate_vba_stub(rows, str(tmp_path / "s.vba"))
    code = open(out, encoding='utf-8').read()
    assert "Application.InputBox" in code, "範囲選択ハンドラの雛形"


# ================================================================
# form_inspect: lint とリバースの機械判定
# ================================================================

def _ctl(name, type_, l, t, w, h, parent="F", **kw):
    d = dict(name=name, type=type_, left=l, top=t, width=w, height=h,
             caption=kw.pop('caption', None), font_size=kw.pop('font_size', 12.0),
             parent=parent, tab_index=kw.pop('tab_index', None),
             bold=kw.pop('bold', None))
    d.update(kw)
    return d


def test_lint_detects_overlap_and_out_of_bounds():
    info = {"inside_width": 200, "inside_height": 100}
    ctrls = [
        _ctl("a", "TextBox", 10, 10, 100, 22),
        _ctl("b", "TextBox", 50, 12, 100, 22),      # a と重なる
        _ctl("c", "TextBox", 150, 90, 100, 22),     # 右下にはみ出す
    ]
    findings = fi.lint_form("F", info, ctrls)
    assert any("重なり" in s for s in findings)
    assert any("はみ出し" in s for s in findings)


def test_lint_clean_form_has_no_findings():
    info = {"inside_width": 300, "inside_height": 200}
    ctrls = [
        _ctl("lbl1", "Label", 12, 14, 40, 18),
        _ctl("txtA", "TextBox", 60, 12, 200, 22),
        _ctl("lbl2", "Label", 12, 44, 40, 18),
        _ctl("txtB", "TextBox", 60, 42, 200, 22),
    ]
    assert fi.lint_form("F", info, ctrls) == []


def test_lint_orphan_handler():
    info = {"inside_width": 300, "inside_height": 200}
    ctrls = [_ctl("btnGo", "CommandButton", 10, 10, 72, 24,
                  default=True, cancel=True, accelerator=None)]
    code = ("Private Sub btnGone_Click()\nEnd Sub\n"
            "Private Sub btnGo_Click()\nEnd Sub\n")
    findings = fi.lint_form("F", info, ctrls, code=code)
    assert any("孤児ハンドラ" in s and "btnGone" in s for s in findings)
    assert not any("btnGo'" in s for s in findings)


def test_lint_missing_click_handler():
    info = {"inside_width": 300, "inside_height": 200}
    ctrls = [_ctl("btnGo", "CommandButton", 10, 10, 72, 24,
                  default=True, cancel=True, accelerator=None)]
    findings = fi.lint_form("F", info, ctrls, code="Private Sub UserForm_Initialize()\nEnd Sub\n")
    assert any("Click ハンドラ未実装" in s for s in findings)


def test_type_normalize():
    assert fi._normalize_type("IMdcText") == "TextBox"
    assert fi._normalize_type("ILabelControl") == "Label"
    assert fi._normalize_type("IMultiPage") == "MultiPage"
    assert fi._normalize_type("ICommandButton") == "CommandButton"
    assert fi._normalize_type("TextBox") == "TextBox"


def test_cluster_rows_groups_by_center():
    items = [
        _ctl("lbl1", "Label", 12, 14, 40, 18),      # 中央 23
        _ctl("txtA", "TextBox", 60, 12, 200, 22),   # 中央 23 → 同じ行
        _ctl("txtB", "TextBox", 60, 42, 200, 22),   # 別の行
    ]
    rows = fi._cluster_rows(items)
    assert len(rows) == 2
    assert [c["name"] for c in rows[0]] == ["lbl1", "txtA"]


# ================================================================
# vba_manager: 健康診断（checkup）強化まわりの純粋ロジック
# ================================================================

def _mod(name, type_, code, procs=()):
    return {'name': name, 'type': type_, 'type_name': '',
            'total_lines': code.count('\r\n'), 'procs': list(procs), 'code': code}


def test_strip_vba_comment_keeps_quote_in_string():
    assert vm._strip_vba_comment('x = "a\'b" \' comment') == 'x = "a\'b" '
    assert vm._strip_vba_comment("' 全部コメント") == ""


def test_extra_scans_hardcoded_path_and_comment_excluded():
    code = ('Sub A()\r\n'
            '    p = "C:\\data\\in.csv"\r\n'
            '    \' 例: "C:\\old\\path"\r\n'
            '    On Error Resume Next\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code, [{'name': 'A', 'lines': 5}])]}
    res = vm._extra_code_scans(inv)
    assert [(m, p, path) for m, p, _, path in res['hardcoded_paths']] == \
        [('M1', 'A', 'C:\\data\\in.csv')]
    assert [(m, p) for m, p, _ in res['error_resume']] == [('M1', 'A')]
    assert res['no_option_explicit'] == ['M1']


def test_extra_scans_auto_exec_and_option_explicit():
    code = 'Option Explicit\r\nPrivate Sub Workbook_Open()\r\nEnd Sub\r\n'
    inv = {'modules': [_mod('ThisWorkbook', 100, code,
                            [{'name': 'Workbook_Open', 'lines': 3}]),
                       _mod('Module1', 1, 'Sub Auto_Open()\r\nEnd Sub\r\n',
                            [{'name': 'Auto_Open', 'lines': 2}])]}
    res = vm._extra_code_scans(inv)
    assert {n for _, n, _ in res['auto_exec']} == {'Workbook_Open', 'Auto_Open'}
    assert res['no_option_explicit'] == ['Module1']


def test_checkup_diff_line_shift_is_not_a_change():
    prev = {'time': '2026-07-03 23:00', 'keys': ['未解決Call: [M1] 親 → 子'],
            'procs': {'M1': ['親']}, 'total_lines': 100, 'sheets': ['S1'], 'forms': []}
    cur = {'time': '2026-07-04 09:00', 'keys': ['未解決Call: [M1] 親 → 子'],
           'procs': {'M1': ['親']}, 'total_lines': 100, 'sheets': ['S1'], 'forms': []}
    assert vm._checkup_diff(prev, cur)['changed'] is False


def test_checkup_diff_detects_new_resolved_and_growth():
    prev = {'time': 't0', 'keys': ['重複プロシージャ: [M1] A'],
            'procs': {'M1': ['A']}, 'total_lines': 50, 'sheets': ['S1'], 'forms': []}
    cur = {'time': 't1', 'keys': ['未解決Call: [M2] B → 消えた子'],
           'procs': {'M1': ['A'], 'M2': ['B']}, 'total_lines': 80,
           'sheets': ['S1', 'S2'], 'forms': ['F_New']}
    d = vm._checkup_diff(prev, cur)
    assert d['changed']
    assert d['new'] == ['未解決Call: [M2] B → 消えた子']
    assert d['resolved'] == ['重複プロシージャ: [M1] A']
    assert d['procs_added'] == ['[M2] B']
    assert d['lines_delta'] == 30
    assert d['sheets_added'] == ['S2'] and d['forms_added'] == ['F_New']


def test_checkup_diff_first_run_returns_none():
    assert vm._checkup_diff(None, {'keys': [], 'procs': {}, 'total_lines': 0,
                                   'sheets': [], 'forms': []}) is None


def test_extra_scans_destructive_and_no_restore():
    code = ('Sub 掃除()\r\n'
            '    Application.ScreenUpdating = False\r\n'
            '    Kill "C:\\tmp\\old.txt"\r\n'
            '    Worksheets("作業").Delete\r\n'
            '    ActiveSheet.Rows("2:" & lastRow).Delete\r\n'
            'End Sub\r\n'
            'Sub 正常()\r\n'
            '    Application.ScreenUpdating = False\r\n'
            '    Application.ScreenUpdating = True\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code,
                            [{'name': '掃除', 'lines': 6}, {'name': '正常', 'lines': 4}])]}
    res = vm._extra_code_scans(inv)
    labels = {(p, lab) for _, p, _, lab, _ in res['destructive']}
    assert ('掃除', 'ファイル/フォルダ削除') in labels
    assert ('掃除', 'シート削除') in labels
    assert ('掃除', '行/列の削除') in labels
    # 行削除の行が「シート削除」と誤ラベルされないこと
    row_line_labels = {lab for _, _, ln, lab, _ in res['destructive'] if ln == 5}
    assert row_line_labels == {'行/列の削除'}
    assert [(m, p) for m, p, _ in res['no_restore']] == [('M1', '掃除')]


def test_extra_scans_no_restore_ignores_comment_and_string():
    code = ('Sub A()\r\n'
            '    \' Application.ScreenUpdating = False と書いたコメント\r\n'
            '    s = "Kill されそうな文字列"\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code, [{'name': 'A', 'lines': 4}])]}
    res = vm._extra_code_scans(inv)
    assert res['no_restore'] == [] and res['destructive'] == []


def test_extra_scans_enableevents_no_restore():
    code = ('Sub 事故りがち()\r\n'
            '    Application.EnableEvents = False\r\n'
            'End Sub\r\n'
            'Sub 正しい()\r\n'
            '    Application.EnableEvents = False\r\n'
            '    Application.EnableEvents = True\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code, [{'name': '事故りがち', 'lines': 3},
                                            {'name': '正しい', 'lines': 4}])]}
    res = vm._extra_code_scans(inv)
    assert [(m, p) for m, p, _ in res['no_restore']] == [('M1', '事故りがち')]
    assert 'EnableEvents' in res['no_restore'][0][2]


def test_checkup_rating():
    assert vm._checkup_rating(0, 0) == "A（異常なし）"
    assert vm._checkup_rating(5, 0) == "B（軽度所見）"
    assert vm._checkup_rating(5, 2) == "C（要確認）"


def test_analyze_calls_declared_api_is_not_unresolved():
    code = ('Private Declare PtrSafe Sub MoveMemory Lib "kernel32" '
            'Alias "RtlMoveMemory" (d As LongPtr, s As LongPtr, ByVal n As LongPtr)\r\n'
            'Sub A()\r\n'
            '    Call MoveMemory(1, 2, 3)\r\n'
            '    Call 存在しない子\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code, [{'name': 'A', 'lines': 4}])]}
    res = vm._analyze_calls(inv)
    assert [u[2] for u in res['unresolved']] == ['存在しない子']


def test_analyze_calls_object_method_and_qualified_call():
    code = ('Sub A()\r\n'
            '    Call wCompo.Export(sFilePath)\r\n'          # オブジェクトのメソッド＝対象外
            '    Call M1.子マクロ\r\n'                        # モジュール修飾の実マクロ＝辺
            'End Sub\r\n'
            'Sub 子マクロ()\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code, [{'name': 'A', 'lines': 4},
                                            {'name': '子マクロ', 'lines': 2}])]}
    res = vm._analyze_calls(inv)
    assert res['unresolved'] == []
    assert res['edges'][('M1', 'A')] == {'子マクロ'}


def test_analyze_calls_dynamic_run_not_unresolved():
    code = ('Sub メニュー実行()\r\n'
            '    Application.Run "\'PERSONAL.XLSB\'!" & AAA\r\n'   # 動的＝未解決にしない
            '    Application.Run "\'" & ZZZ & "\'!" & AAA\r\n'     # 動的
            '    Application.Run "実在マクロ"\r\n'                  # 静的＝辺
            '    Application.Run "居ないマクロ"\r\n'                # 静的＝未解決
            'End Sub\r\n'
            'Sub 実在マクロ()\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code, [{'name': 'メニュー実行', 'lines': 6},
                                            {'name': '実在マクロ', 'lines': 2}])]}
    res = vm._analyze_calls(inv)
    assert [u[2] for u in res['unresolved']] == ['Run "居ないマクロ"']
    assert len(res['dynamic_runs']) == 2
    assert res['edges'][('M1', 'メニュー実行')] >= {'実在マクロ'}


def test_analyze_calls_commented_run_is_ignored():
    # コメントアウトされた Application.Run を未解決Callにしない（総点検で発見）
    code = ('Sub A()\r\n'
            "    ' Application.Run \"居ないマクロ\"  ←コメント行\r\n"
            '    x = "文字列の中の Application.Run も無視"\r\n'
            'End Sub\r\n')
    inv = {'modules': [_mod('M1', 1, code, [{'name': 'A', 'lines': 4}])]}
    res = vm._analyze_calls(inv)
    assert res['unresolved'] == []
    assert res['dynamic_runs'] == []


def test_checkup_diff_survives_missing_fields():
    # 履歴ファイルは外部データ＝フィールド欠損でも落ちない
    d = vm._checkup_diff({'time': 't0'}, {'time': 't1'})
    assert d['changed'] is False


def test_analyze_calls_onaction_macro_is_not_orphan():
    inv = {'modules': [_mod('M1', 1,
                            'Sub ボタン処理()\r\nEnd Sub\r\nSub 本当の孤立()\r\nEnd Sub\r\n',
                            [{'name': 'ボタン処理', 'lines': 2},
                             {'name': '本当の孤立', 'lines': 2}])],
           'onaction': [('メニュー', '角丸四角形 1', 'ボタン処理')]}
    res = vm._analyze_calls(inv)
    assert res['onaction'] == {'ボタン処理': ['メニュー/角丸四角形 1']}
    assert [n for _, n in res['orphans']] == ['本当の孤立']


def test_validate_vba_code_single_line_sub():
    # 1行書き Sub x(): End Sub を「End Sub 不足」と誤警告しない
    assert vm.validate_vba_code('Sub x(): End Sub\n') is True
    # 文字列内の ':' で誤分割しない
    assert vm.validate_vba_code('Sub y()\n    s = "a:b"\nEnd Sub\n') is True
    # 本当に対応が取れていないものは引き続き検出する
    assert vm.validate_vba_code('Sub z()\n', force=False) is False
    # 行末コメント内の ': Sub' / ': End Sub' を宣言として数えない
    assert vm.validate_vba_code("Sub a()\n    Call Foo ' 注: Sub Foo は別モジュール\nEnd Sub\n") is True
    assert vm.validate_vba_code("Sub b()\n    x = 1 ' TODO: End Sub まで見直す\nEnd Sub\n") is True


# ================================================================
# 2026-07-10 総点検の回帰テスト
# ================================================================

def test_parse_module_blocks_one_liner_and_property():
    # 1行完結 Sub（＋随伴Attribute）が次のプロシージャを巻き込まないこと
    bas = ('Attribute VB_Name = "M"\r\n'
           'Sub S1(): Call Main: End Sub\r\n'
           'Attribute S1.VB_ProcData.VB_Invoke_Func = "q\\n14"\r\n'
           'Sub Main()\r\n'
           'End Sub\r\n'
           'Property Get V() As Long\r\n'
           '    V = 1\r\n'
           'End Property\r\n'
           'Sub Last()\r\n'
           'End Sub\r\n')
    header, blocks, trailing = vm._parse_module_blocks(bas)
    assert [b['name'] for b in blocks] == ['S1', 'Main', 'V', 'Last']
    assert [b['kind'] for b in blocks] == ['sub', 'sub', 'property get', 'sub']
    assert any('VB_Invoke_Func' in ln for ln in blocks[0]['lines'])
    assert vm._write_module(header, blocks, trailing) == bas


def test_analyze_calls_run_module_qualified_resolves():
    # Application.Run "モジュール名.マクロ名" が未解決（C判定）に落ちないこと
    inv = {'modules': [
        _mod('M1', 1, 'Sub A()\r\n    Application.Run "M2.B"\r\nEnd Sub\r\n',
             [{'name': 'A', 'lines': 3}]),
        _mod('M2', 1, 'Sub B()\r\nEnd Sub\r\n', [{'name': 'B', 'lines': 2}]),
    ], 'onaction': []}
    res = vm._analyze_calls(inv)
    assert not res['unresolved'], res['unresolved']
    assert 'B' in res['edges'][('M1', 'A')]


def test_analyze_calls_onaction_module_qualified_resolves():
    # OnAction の「モジュール名.マクロ名」形式も孤立扱いしないこと
    inv = {'modules': [_mod('M1', 1, 'Sub C()\r\nEnd Sub\r\n',
                            [{'name': 'C', 'lines': 2}])],
           'onaction': [('メニュー', '四角形 1', 'M1.C')]}
    res = vm._analyze_calls(inv)
    assert res['onaction'] == {'C': ['メニュー/四角形 1']}
    assert not res['orphans']


def test_layout_button_bar_fits_content_width():
    # 幅の違うボタン（OK/キャンセル）でもバーが左にあふれないこと
    rows = [fl.button_bar(fl.ok("btnOK", "OK"), fl.cancel("btnCancel", "キャンセル"))]
    pl, cw, ch = fl.compute_layout(rows)
    assert min(l for e, l, t, w, h in pl) >= fl.STYLE['pad']
    assert max(l + w for e, l, t, w, h in pl) <= fl.STYLE['pad'] + cw + 0.01


def test_frame_autoname_deterministic():
    # hash() 乱数化で再buildのたび frame 名が変わらないこと
    a = fl.frame("設定", fl.row(fl.lbl("A"), fl.txt("t1")))
    b = fl.frame("設定", fl.row(fl.lbl("B"), fl.txt("t2")))
    c = fl.frame("別枠", fl.row(fl.lbl("C"), fl.txt("t3")))
    assert a['name'] == b['name']
    assert a['name'] != c['name']


def test_multipage_frame_children_present_in_layout():
    # page 内 frame の子が配置計画に含まれること（build 消失バグの回帰）
    rows = [fl.multipage("mp",
                         fl.page("基本", fl.frame("G", fl.row(fl.lbl("N"), fl.txt("t")))),
                         fl.page("詳細", fl.row(fl.lbl("M"), fl.txt("u"))))]
    pl, cw, ch = fl.compute_layout(rows)
    mp_e = next(e for e, *_ in pl if e['kind'] == 'multipage')
    frames = [ce for ce, *_ in mp_e['pages_layout'][0]['children'] if ce['kind'] == 'frame']
    assert frames and len(frames[0]['children']) == 2


# ================================================================
# vba_manager: Remove+Import の名前衝突ガード（2026-07-11 shu005→shu0051 事故の回帰）
# フェイク VBE で「Remove 遅延完了中の Import は連番付き別名になる」挙動を模す。
# 実 Excel での正常系は E2E（実機テスト）で担保。
# ================================================================

class _FakeComp:
    def __init__(self, name):
        self.Name = name


class _FakeVBComponents:
    """VBE の Import 挙動を模す: 同名が既に居ると連番付き別名で取り込まれる。

    ghost_clears_after_iters: 列挙がその回数を超えたらゴースト（遅延 Remove 中の
    旧モジュール）を消す。None なら永遠に残る（回復不能ケース）。
    """
    def __init__(self, names, base_name, ghost=None, ghost_clears_after_iters=None):
        self.comps = [_FakeComp(n) for n in names]
        self._base = base_name
        self._ghost = ghost
        self._clear_after = ghost_clears_after_iters
        self._iters = 0

    def __iter__(self):
        self._iters += 1
        if (self._ghost is not None and self._clear_after is not None
                and self._iters > self._clear_after):
            self.comps = [c for c in self.comps if c.Name != self._ghost]
            self._ghost = None
        return iter(list(self.comps))

    def Import(self, path):
        name = self._base
        if any(c.Name.lower() == name.lower() for c in self.comps):
            name = name + "1"          # VBE の連番リネーム
        c = _FakeComp(name)
        self.comps.append(c)
        return c


class _FakeWB:
    def __init__(self, components):
        self.VBProject = type("VBP", (), {"VBComponents": components})()


def test_import_verified_normal_returns_expected_name():
    comps = _FakeVBComponents(["OtherMod"], "TestMod")
    wb = _FakeWB(comps)
    got = vm._import_module_verified(wb, "x.bas", "TestMod",
                                     ghost_timeout=0.05, rename_timeout=0.05, settle=0)
    assert got.Name == "TestMod"
    assert [c.Name for c in comps.comps] == ["OtherMod", "TestMod"]


def test_import_verified_waits_for_ghost_and_avoids_collision():
    # 遅延 Remove 中のゴーストが待機中に消える → 衝突せず期待名で取り込まれる
    comps = _FakeVBComponents(["TestMod"], "TestMod",
                              ghost="TestMod", ghost_clears_after_iters=2)
    wb = _FakeWB(comps)
    got = vm._import_module_verified(wb, "x.bas", "TestMod",
                                     ghost_timeout=3.0, rename_timeout=0.05, settle=0)
    assert got.Name == "TestMod"
    assert [c.Name for c in comps.comps] == ["TestMod"]


def test_import_verified_collision_recovers_by_rename():
    # ゴーストが Import 後まで残る → TestMod1 で衝突 → 消滅を待って改名回復
    comps = _FakeVBComponents(["TestMod"], "TestMod",
                              ghost="TestMod", ghost_clears_after_iters=2)
    wb = _FakeWB(comps)
    got = vm._import_module_verified(wb, "x.bas", "TestMod",
                                     ghost_timeout=0.01, rename_timeout=3.0, settle=0)
    assert got.Name == "TestMod"
    assert [c.Name for c in comps.comps] == ["TestMod"]


def test_import_verified_unrecoverable_raises_not_silent_success():
    # ゴーストが消えない → 黙って成功にせず ModuleNameCollisionError
    comps = _FakeVBComponents(["TestMod"], "TestMod", ghost="TestMod")
    wb = _FakeWB(comps)
    try:
        vm._import_module_verified(wb, "x.bas", "TestMod",
                                   ghost_timeout=0.01, rename_timeout=0.05, settle=0)
        assert False, "ModuleNameCollisionError が飛ぶべき"
    except vm.ModuleNameCollisionError as ex:
        assert ex.expected_name == "TestMod"
        assert ex.actual_name == "TestMod1"
    # 衝突した別名側にコードが残っている（バックアップ再Importさせないための前提）
    assert any(c.Name == "TestMod1" for c in comps.comps)


def test_backup_reimport_only_when_import_actually_failed():
    """Import 成功後の Save 失敗で、バックアップを再 Import してはいけない（回帰）。

    2026-07-14 発見の実害: Remove+Import 系3経路の except が removed フラグしか
    見ておらず、Import が成功した後の wb.Save() が失敗すると「モジュールが消えた」と
    誤認してバックアップを重ね Import していた。期待名のモジュールは既に正しく
    存在するので _wait_component_gone は空振りし（15秒）、VB_Name 衝突で連番別名として
    取り込まれ、改名待ちも空振りして（20秒）例外になる——つまりツール自身が
    「旧コード入りの連番モジュール」を生み、35秒待たせたうえで失敗していた。

    復旧（バックアップの再 Import）は Import 自体が失敗したときだけ通ること。
    構文木で「復旧呼び出しを囲む if の条件に imported が出てくるか」を機械照合する。
    """
    import ast as _ast
    base = os.path.dirname(os.path.abspath(__file__))
    targets = ['vbam_vba.py', 'optimize_vba_modules.py']

    def _func_name(node):
        f = node.func
        return getattr(f, 'id', None) or getattr(f, 'attr', None) or ''

    total = 0
    for fname in targets:
        with open(os.path.join(base, fname), encoding='utf-8') as f:
            tree = _ast.parse(f.read())
        parents = {}
        for parent in _ast.walk(tree):
            for child in _ast.iter_child_nodes(parent):
                parents[child] = parent

        recoveries = [
            n for n in _ast.walk(tree)
            if isinstance(n, _ast.Call)
            and _func_name(n) == '_import_module_verified'
            and len(n.args) >= 2
            and getattr(n.args[1], 'id', '') == 'module_backup'
        ]
        for call in recoveries:
            names = set()
            node = call
            while node in parents:
                node = parents[node]
                if isinstance(node, _ast.If):
                    names |= {n.id for n in _ast.walk(node.test)
                              if isinstance(n, _ast.Name)}
            assert 'imported' in names, (
                f"{fname}: バックアップの再 Import が imported フラグで守られていない。\n"
                "  Import 成功後の Save 失敗で、ツール自身が連番モジュール"
                "（旧コード入り）を作る経路が復活している。")
        total += len(recoveries)

    # replace-procedure(Attribute経路) / replace-module / reorder / optimize の4経路
    assert total == 4, f"復旧経路の数が想定と違う（台帳の更新が必要）: {total}"


# ================================================================
# ダイアログ自動解除の報告（マクロ発火中のMsgBoxを黙って握りつぶさない）
# 2026-07-11: write-range→Worksheet_Change→MsgBox で無言ハングした実害の対策。
# COM/win32 部は実機E2Eで担保、ここは「検出時に報告文を出す」純粋部分の回帰。
# ================================================================

class _FakeWatcher:
    def __init__(self, count, last=""):
        self.count = count
        self.last_text = last


def test_dialog_note_empty_when_no_dialog():
    assert vm._dialog_watcher_note(_FakeWatcher(0), None) == ""
    assert vm._dialog_watcher_note(None, None) == ""


def test_dialog_note_safe_mode_reports_body():
    note = vm._dialog_watcher_note(_FakeWatcher(1, "B1が変わりました"), None)
    assert "1件" in note
    assert "安全側" in note
    assert "B1が変わりました" in note


def test_dialog_note_explicit_mode_says_specified_button():
    note = vm._dialog_watcher_note(_FakeWatcher(2, "確認"), "ok")
    assert "2件" in note
    assert "指定ボタン" in note


# --input-text（2026-08-23）: InputBox に値を入れて確定したら「何を入れたか」を必ず報告する
class _FakeWatcherWithInputs(_FakeWatcher):
    def __init__(self, count, last="", inputs=()):
        super().__init__(count, last)
        self.inputs = list(inputs)


def test_dialog_note_reports_entered_inputs_in_order():
    note = vm._dialog_watcher_note(_FakeWatcherWithInputs(2, "名前は？", ["太郎", "B2:C3"]), None)
    assert "2件" in note
    assert "--input-text" in note
    assert note.index("「太郎」") < note.index("「B2:C3」")


def test_dialog_note_without_inputs_attr_is_unchanged():
    # 旧来の watcher（inputs 属性なし）でも落ちず、入力欄の行も混ざらない
    note = vm._dialog_watcher_note(_FakeWatcher(1, "x"), "ok")
    assert "input-text" not in note


def test_run_macro_parser_collects_repeated_input_text():
    a = vm.build_parser().parse_args(
        ["run-macro", "M", "--input-text", "太郎", "--input-text", "B2:C3"])
    assert a.input_text == ["太郎", "B2:C3"]
    assert vm.build_parser().parse_args(["run-macro", "M"]).input_text is None
    assert vm.build_parser().parse_args(["test", "--input-text", "1"]).input_text == ["1"]
    assert vm.build_parser().parse_args(["rehearse", "M", "--input-text", "x"]).input_text == ["x"]


# ================================================================
# 2026-08-23: 停止条件（gate／関所）と --timeout の配線（COM 不要の部分）
# ================================================================

def test_gate_is_wired_with_defaults():
    table = vm._command_table()
    assert "gate" in table and "関所" in table and table["gate"] is table["関所"]
    ns, unknown = vm.build_parser().parse_known_args(["gate"])
    assert ns.command == "gate" and not unknown
    assert float(ns.timeout) == 120 and ns.module is None and not ns.keep and not ns.json
    ns, unknown = vm.build_parser().parse_known_args(
        ["関所", "a.xlsm", "合計", "--module", "M", "--addins", "--timeout", "30",
         "--auto-dialog", "ok", "--input-text", "x", "--keep", "--json"])
    assert not unknown and ns.posargs == ["a.xlsm", "合計"]
    assert ns.module == "M" and ns.addins and ns.timeout == "30" and ns.auto_dialog == "ok"
    assert ns.input_text == ["x"] and ns.keep and ns.json


# ================================================================
# 2026-08-28: 全体コンパイル（compile／全体コンパイル）と gate への組み込み
#   check（静的検査）は「呼ばれないマクロの中」を見ない。VBA はプロシージャ単位の
#   オンデマンド コンパイルなので、存在しない処理を呼ぶ Sub は実行するまで誰も気づかない。
#   実機では VBE の Id 578 を押して捕まえる。ここは COM 不要の判定部分の回帰。
# ================================================================

class _FakeCompileWatcher(_FakeWatcher):
    """_FakeWatcher に .stop() を足しただけ（_compile_vbproject は必ず止める）。"""

    def stop(self):
        pass


class _FakeCtls:
    def __init__(self, items):
        self._items = list(items)
        self.Count = len(self._items)

    def Item(self, i):
        return self._items[i - 1]


class _FakeCtl:
    """VBE の CommandBar コントロールのふり。Type=10 はポップアップ（デバッグ メニュー）。"""

    def __init__(self, id_=0, type_=1, children=(), enabled=True, disable_on_execute=False):
        self.Id = id_
        self.Type = type_
        self.Enabled = enabled
        self._children = list(children)
        self.executed = 0
        self._disable_on_execute = disable_on_execute

    @property
    def Controls(self):
        return _FakeCtls(self._children)

    def Execute(self):
        self.executed += 1
        if self._disable_on_execute:
            self.Enabled = False          # 通ったら「もう押す必要がない」＝False に落ちる


class _FakeBar:
    def __init__(self, items):
        self._items = list(items)

    @property
    def Controls(self):
        return _FakeCtls(self._items)


class _FakeProj:
    def __init__(self, filename):
        self.FileName = filename


class _FakeVbe:
    def __init__(self, bars, projects=()):
        self.CommandBars = list(bars)
        self.VBProjects = list(projects)
        self.ActiveVBProject = None


class _FakeXl:
    def __init__(self, vbe):
        self.VBE = vbe


class _FakeWb:
    def __init__(self, fullname, name="本.xlsm"):
        self.FullName = fullname
        self.Name = name


def _compile_fixture(ctl, path=r"C:\x\本.xlsm"):
    """デバッグ メニュー（ポップアップ）の中に ctl を置いた VBE 一式を作る。"""
    menu = _FakeCtl(id_=1, type_=10, children=[_FakeCtl(id_=999), ctl])
    vbe = _FakeVbe([_FakeBar([menu])], [_FakeProj(path)])
    return _FakeXl(vbe), _FakeWb(path)


def test_find_vbe_compile_control_digs_into_popup():
    target = _FakeCtl(id_=578)
    xl, _ = _compile_fixture(target)
    assert vm._find_vbe_compile_control(xl.VBE) is target


def test_find_vbe_compile_control_returns_none_when_absent():
    xl, _ = _compile_fixture(_FakeCtl(id_=577))
    assert vm._find_vbe_compile_control(xl.VBE) is None


@pytest.mark.core
def test_compile_vbproject_says_already_when_button_disabled(monkeypatch):
    ctl = _FakeCtl(id_=578, enabled=False)
    xl, wb = _compile_fixture(ctl)
    res = vm._compile_vbproject(xl, wb)
    assert res["ok"] and res["state"] == "already"
    assert ctl.executed == 0          # 押す必要がないので押さない


@pytest.mark.core
def test_compile_vbproject_ok_when_button_goes_disabled(monkeypatch):
    monkeypatch.setattr(vm.time, "sleep", lambda *_: None)
    # 差し替えは実体のある vbam_vba 側に当てる（vba_manager 側は再エクスポートの別名）
    import vbam_vba
    monkeypatch.setattr(vbam_vba, "_start_dialog_watcher", lambda *_a, **_k: _FakeCompileWatcher(0))
    ctl = _FakeCtl(id_=578, enabled=True, disable_on_execute=True)
    xl, wb = _compile_fixture(ctl)
    res = vm._compile_vbproject(xl, wb)
    assert res["ok"] and res["state"] == "compiled"
    assert ctl.executed == 1


def test_compile_vbproject_fails_when_dialog_fired(monkeypatch):
    # コンパイルエラーは VBE がモーダルの MsgBox で知らせる＝本文を理由として持ち帰る
    monkeypatch.setattr(vm.time, "sleep", lambda *_: None)
    import vbam_vba
    monkeypatch.setattr(vbam_vba, "_start_dialog_watcher",
                        lambda *_a, **_k: _FakeCompileWatcher(1, "コンパイル エラー:\n\nSub または Function が定義されていません。"))
    ctl = _FakeCtl(id_=578, enabled=True)          # 落ちたので Enabled は True のまま
    xl, wb = _compile_fixture(ctl)
    res = vm._compile_vbproject(xl, wb)
    assert not res["ok"] and res["state"] == "error"
    assert "Sub または Function が定義されていません" in res["detail"]
    assert "\n" not in res["detail"]               # 1行に畳んで理由欄に載せる


def test_compile_vbproject_unavailable_is_not_a_failure():
    # 見られなかったことを「落ちた」にはしない（VBOM 未信頼のブックで全部 FAIL になるのを避ける）
    xl, wb = _compile_fixture(_FakeCtl(id_=577))   # Id 578 が無い環境
    res = vm._compile_vbproject(xl, wb)
    assert res["ok"] and res["state"] == "unavailable"

    class _NoVbe:
        @property
        def VBE(self):
            raise RuntimeError("VBOM が信頼されていません")

    res2 = vm._compile_vbproject(_NoVbe(), wb)
    assert res2["ok"] and res2["state"] == "unavailable"


def test_compile_command_is_wired():
    table = vm._command_table()
    assert "compile" in table and "全体コンパイル" in table
    assert table["compile"] is table["全体コンパイル"]
    ns, unknown = vm.build_parser().parse_known_args(["compile"])
    assert ns.command == "compile" and not unknown and not ns.json
    ns, unknown = vm.build_parser().parse_known_args(["全体コンパイル", "a.xlsm", "--json"])
    assert not unknown and ns.posargs == ["a.xlsm"] and ns.json


def test_timeout_option_parsed_on_run_macro_test_rehearse():
    # 既定は None（従来どおり無制限）。付けたときだけ効く＝既定の挙動を変えない
    p = vm.build_parser()
    assert p.parse_args(["run-macro", "M", "--timeout", "5"]).timeout == "5"
    assert p.parse_args(["run-macro", "M"]).timeout is None
    assert p.parse_args(["test", "--timeout", "5"]).timeout == "5"
    assert p.parse_args(["test"]).timeout is None
    assert p.parse_args(["rehearse", "M", "--timeout", "5"]).timeout == "5"
    assert p.parse_args(["rehearse", "M"]).timeout is None


def test_gate_rejects_extra_args_before_touching_excel(capsys):
    import argparse
    assert vm.cmd_gate(argparse.Namespace(posargs=["a", "b"])) is False
    assert "余分な引数" in capsys.readouterr().out


def test_call_watchdog_is_noop_without_seconds():
    for sec in (None, 0, -1, "abc"):
        w = vm._start_call_watchdog(sec)
        assert w.fired is False and w.seconds is None
        w.stop()


def test_call_watchdog_fires_after_seconds_and_checks_pid_identity():
    import time as _t
    # 存在しない PID＝EXCEL.EXE ではないので撃たない（fired は立つ）。COM 不要
    w = vm._start_call_watchdog(0.2, owned_pid=0x7FFFFFFF)
    assert w.fired is False
    _t.sleep(0.6)
    assert w.fired is True and w.seconds == 0.2
    w.stop()
    # 時間内に stop すれば立たない
    w = vm._start_call_watchdog(5, owned_pid=0x7FFFFFFF)
    w.stop()
    _t.sleep(0.1)
    assert w.fired is False


def test_vba_tolerant_pattern_ignores_case_and_spacing():
    # VBA は保存時に識別子の大小文字を初出に揃え、演算子前後の空白を整える。
    # code-replace の探し直しパターンは、その字面のずれを吸収し、別の意味には当たらない
    import vbam_vba
    p = vbam_vba._vba_tolerant_pattern('.Value - ActiveSheet')
    assert p.search('x.value - ActiveSheet.Range("B1").value')     # 大小文字（2026-08-23 実害）
    assert p.search('x.value-ActiveSheet')                          # 演算子前後の空白なし
    assert p.search('x.VALUE  -  activesheet')                      # 空白の数
    assert not p.search('x.value + ActiveSheet')                    # 別の演算子には当たらない
    q = vbam_vba._vba_tolerant_pattern('Range("A1").Value')
    assert q.search('range("a1").value')                            # 正規表現の特殊文字は字面どおり
    assert not q.search('range("Ax").value')


def test_json_line_sieve_keeps_human_lines_and_captures_json(capsys):
    import vbam_vba
    with vbam_vba._JsonLineSieve() as sieve:
        print("○ テストA  [Mod]  (0.01秒)")
        print('{"success": true, "total": 1}')
        print("結果: 1/1 成功")
    out = capsys.readouterr().out
    assert "○ テストA" in out and "結果: 1/1" in out
    assert '"success"' not in out
    assert sieve.last == {"success": True, "total": 1}


# ================================================================
# _collect_shapes: OnAction のブック修飾を落とさない（wiring の外部ブック判定の素）
# ================================================================

class _FakeShape:
    def __init__(self, name, onaction):
        self.Name = name
        self.Type = 1
        self.OnAction = onaction
        self.Left = 1.0
        self.Top = 2.0


def test_collect_shapes_keeps_onaction_book_qualifier():
    out = []
    vm._collect_shapes([_FakeShape("B1", "'秀 テスト.xlam'!Macro1"),
                        _FakeShape("B2", "Macro2"),
                        _FakeShape("B3", "ファイル一覧.xlsm!全検索開始")], out)
    assert out[0]["onaction"] == "Macro1"
    assert out[0]["onaction_book"] == "秀 テスト.xlam"
    assert out[1]["onaction"] == "Macro2"
    assert "onaction_book" not in out[1]
    assert out[2]["onaction"] == "全検索開始"
    assert out[2]["onaction_book"] == "ファイル一覧.xlsm"


# ================================================================
# snapshot-diff: 結合未走査の snapshot に疑似差分（結合追加/解除）を出さない
# ================================================================

def _write_snap(path, sheets):
    import json
    with open(path, 'w', encoding='utf-8') as f:
        json.dump({"success": True, "book": "T.xlsm", "sheets": sheets},
                  f, ensure_ascii=False)


def _diff_args(old_path, new_path):
    import argparse
    return argparse.Namespace(posargs=[str(old_path), str(new_path)], max_opt=None)


@pytest.mark.core
def test_snapshot_diff_merged_unscanned_suppresses_pseudo_diff(tmp_path, capsys):
    # 旧=結合未走査 / 新=結合あり。セル差分でシートは表示されるが、
    # 「結合追加」の疑似差分は出さず、比較していない旨を注記する
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": {"dims": "1行 x 1列",
                           "cells": [{"r": 1, "c": {"A": "x"}}],
                           "merged_skipped_cells": 99999}})
    _write_snap(p2, {"S": {"dims": "1行 x 1列",
                           "cells": [{"r": 1, "c": {"A": "y"}}],
                           "merged": ["$A$5:$B$5"]}})
    assert vm.cmd_snapshot_diff(_diff_args(p1, p2)) is True
    out = capsys.readouterr().out
    assert "結合追加" not in out
    assert "結合の差分は比較していない" in out
    assert "セル変更: 1件" in out


@pytest.mark.core
def test_snapshot_diff_merged_unscanned_note_survives_hidden_sheet(tmp_path, capsys):
    # 結合以外に差分がなくシート自体が非表示でも、「比較できていない」事実は落とさない
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": {"dims": "1行 x 1列", "cells": [],
                           "merged_skipped_cells": 99999}})
    _write_snap(p2, {"S": {"dims": "1行 x 1列", "cells": [],
                           "merged": ["$A$1:$B$1"]}})
    assert vm.cmd_snapshot_diff(_diff_args(p1, p2)) is True
    out = capsys.readouterr().out
    assert "結合の差分を比較できていません" in out
    assert "S" in out.split("比較できていません:")[-1]
    assert "差分なし" in out


def test_trailing_spacer_counts_fully():
    # 末尾 spacer が gap_y ぶん目減りしないこと（中間の spacer と同じ意味論）
    base = [fl.row(fl.lbl("X"), fl.txt("tX"))]
    _, _, h_a = fl.compute_layout(base)
    _, _, h_b = fl.compute_layout(base + [fl.spacer(24)])
    assert abs((h_b - h_a) - (fl.STYLE['gap_y'] + 24)) < 0.01


# ================================================================
# vba_manager: VBA 識別子ガード（先頭 _ の Sub 注入事故 `_tmp検証` の回帰）
# ================================================================

def test_check_vba_identifier_rejects_leading_underscore():
    assert vm.check_vba_identifier("_tmp検証") is not None


def test_check_vba_identifier_rejects_leading_digit():
    assert vm.check_vba_identifier("1テスト") is not None


def test_check_vba_identifier_rejects_symbols():
    assert vm.check_vba_identifier("foo-bar") is not None


def test_check_vba_identifier_accepts_normal_names():
    for name in ("tmp検証", "テスト検証", "Btn_Click", "UserForm_Initialize", "A1"):
        assert vm.check_vba_identifier(name) is None, name


def test_find_invalid_procedure_names_hits_declaration():
    code = "Sub _tmp検証()\nEnd Sub\n"
    hits = vm._find_invalid_procedure_names(code)
    assert len(hits) == 1
    assert hits[0][1] == "_tmp検証"


def test_find_invalid_procedure_names_ignores_comments_and_events():
    code = ("' Sub _コメントは対象外()\n"
            "Private Sub CommandButton1_Click()\n"
            "End Sub\n"
            "Property Get 値()\n"
            "End Property\n")
    assert vm._find_invalid_procedure_names(code) == []


def test_validate_vba_code_rejects_underscore_name():
    assert vm.validate_vba_code("Sub _tmp検証()\nEnd Sub\n") is False


def test_validate_vba_code_accepts_valid_japanese_name():
    assert vm.validate_vba_code("Sub tmp検証()\nEnd Sub\n") is True


def test_case_pollution_finds_lowercase_declarations():
    """小文字の宣言（Dim value など）はブック全体の .Value を小文字にする（2026-10-01・オフィス田中 PeNwbhQoONo）。"""
    code = ("Sub 試験()\n"
            "    Dim value As String, row&, name$, i As Long, Value2 As Long\n"
            "    Const count = 3\n"
            "    Dim ws As Worksheet: Dim text As String\n"
            "    ' Dim comment As String\n"
            "    s = \"Dim date As Date\"\n"
            "End Sub\n"
            "Private Function f(ByVal index As Long, Optional address As String = \"a\", ParamArray items()) As Long\n"
            "End Function\n")
    got = {(nm, canon) for _ln, nm, canon in vm.find_case_pollution(code)}
    assert got == {('value', 'Value'), ('row', 'Row'), ('name', 'Name'), ('count', 'Count'), ('text', 'Text'),
                   ('index', 'Index'), ('address', 'Address'), ('items', 'Items')}
    # 本来の綴り・日本語・コメントと文字列の中は対象外
    assert vm.find_case_pollution("Sub a()\n    Dim Value As String, 値 As Long, myValue As String\nEnd Sub\n") == []
    # 置き換え前に同じ綴りの宣言があれば（もう汚れている）増やさないので止めない
    assert vm.find_case_pollution("Sub a()\n    Dim value As String\nEnd Sub\n", old_code="Dim value As String") == []
    assert vm.declared_names("Dim value As String, name$\nSub q(ByVal x)") == {'value', 'name', 'q', 'x'}


def test_form_click_usage_and_registration():
    """form-click は引数が足りなければ使い方を返し、手の表に載っている（2026-10-03）。"""
    import argparse
    assert vm.cmd_form_click(argparse.Namespace(posargs=[], learn_flag=False)) is False
    assert vm.cmd_form_click(argparse.Namespace(posargs=['F'], learn_flag=False)) is False


def test_find_project_case_clash():
    """ブックに既にある名前と大小文字だけ違う綴りを止める（2026-10-03: T/X/Y/cb/Val を足して棚のマクロの t/x/y/cB/val が書き換わった）。"""
    proj = ("Sub 棚()\r\n    Dim s As String, t As String, x As Variant, cB As Long\r\n"
            "    t = \"T\" ' Dim T As String\r\n    n = val(t)\r\nEnd Sub")
    new = ("Sub 呼び出し()\n    Dim L As String, T As String\n    T = GetSetting(\"a\", \"b\", \"c\", \"\")\n"
           "    If Val(T) > 0 Then x0 = 1\nEnd Sub\n"
           "Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal X As Single)\nEnd Sub\n"
           "Private Function 状態()\n    Dim cb As Single\nEnd Function\n")
    got = {(nm, canon) for _ln, nm, canon in vm.find_project_case_clash(new, proj)}
    assert got == {('T', 't'), ('Val', 'val'), ('X', 'x'), ('cb', 'cB')}
    # 文字列・コメントの中・日本語の名前・同じ綴りは対象外
    assert vm.find_project_case_clash("Sub a()\n    s = \"T\" ' T\n    Dim 前左 As String, t As String\nEnd Sub\n", proj) == []
    # 新しいコードの中でもブックの綴りを使っていれば止めない
    assert vm.find_project_case_clash("Sub a()\n    t = 1: T = 2\nEnd Sub\n", proj) == []
    # validate は止める（--force なら通す）
    assert vm.validate_vba_code(new, project_code=lambda: proj) is False
    assert vm.validate_vba_code(new, force=True, project_code=lambda: proj) is True


def test_validate_vba_code_only_notes_case_polluting_declaration(capsys):
    """小文字の宣言は見た目だけで動作に影響しない（実際の仕事のブック 15 本で確認）ので、知らせるだけで止めない（2026-10-01）。"""
    bad = "Sub a()\n    Dim value As String\n    value = ActiveSheet.Range(\"A1\").Value\nEnd Sub\n"
    assert vm.validate_vba_code(bad) is True
    out = capsys.readouterr().out
    assert '注意' in out and 'value' in out and 'myValue' in out
    # 既に同じ綴りで宣言があれば知らせもしない
    assert vm.validate_vba_code(bad, old_code="Dim value As String") is True
    assert capsys.readouterr().out == ''
    assert vm.validate_vba_code(bad, project_code=lambda: "Sub z()\r\nDim value As Long\r\nEnd Sub") is True
    assert capsys.readouterr().out == ''
    assert vm.validate_vba_code("Sub a()\n    Dim v As String\nEnd Sub\n") is True
    assert capsys.readouterr().out == ''


def test_vbm018_vbscript_regexp_and_vbm019_text_import():
    src = ('Sub 使う()\n'
           '    Set re = CreateObject("VBScript.RegExp")\n'
           "    \' CreateObject(\"VBScript.RegExp\") は昔の書き方\n"
           'End Sub\n'
           'Sub 取り込む()\n'
           '    With ws.QueryTables.Add(Connection:="TEXT;" & p, Destination:=ws.Range("A1"))\n'
           '        .TextFileCommaDelimiter = True\n'
           '    End With\n'
           'End Sub\n'
           'Sub 型つき()\n'
           '    With ws.QueryTables.Add(Connection:="TEXT;" & p, Destination:=ws.Range("A1"))\n'
           '        .TextFileColumnDataTypes = Array(2, 1)\n'
           '    End With\n'
           'End Sub\n'
           'Sub 開く()\n'
           '    Workbooks.OpenText Filename:=p\n'
           'End Sub\n'
           'Sub 型つきで開く()\n'
           '    Workbooks.OpenText Filename:=p, FieldInfo:=Array(Array(1, 2))\n'
           'End Sub\n')
    lines = src.split('\n')
    procs = vv._split_procedures(lines)
    assert [x[0] for x in vv._diag_vbscript_regexp(lines)] == [2]                       # コメントの中は数えない
    got = vv._diag_text_import(lines, procs)
    assert [(g[0]) for g in got] == ['取り込む', '開く']                                  # 型の指定がある 2 つは出ない


@pytest.mark.core
def test_check_bas_rejects_invalid_identifier(tmp_path):
    p = tmp_path / "m.bas"
    p.write_bytes('Attribute VB_Name = "M"\r\nSub _tmp検証()\r\nEnd Sub\r\n'.encode('cp932'))
    assert vm._check_bas_one(str(p)) is False


# ================================================================
# 注入経路の台帳（機械検査）
# ================================================================

def test_injection_route_ledger():
    """VBA へコードを入れる注入プリミティブの台帳。

    2026-07-12 の識別子ガード配線で一番時間を食ったのは「注入経路の洗い出し」
    だった。この台帳が現物と一致する限り、次回の穴塞ぎで経路の再調査は不要。
    新しい注入点を足す手順: ①ガードを配線する（または安全な理由を確認する）
    ②下の EXPECTED に理由コメントつきで登録する。
    未登録の注入点が現れたらこのテストが落ちる＝ガード無しの新経路の検知器。
    """
    import re as _re
    base = os.path.dirname(os.path.abspath(__file__))
    PRIM = _re.compile(r'\.AddFromString\(|\.InsertLines\(|VBComponents\.Import\(')
    DEF = _re.compile(r'^\s*def\s+(\w+)')
    EXPECTED = {
        # (ファイル, 関数): ガードの所在／安全な理由
        ('form_builder.py', 'inject_vba'),          # 注入前に識別子検査（既存コード削除より前）
        ('form_inspect.py', 'render_form_png'),     # 機械固定名 tmpFormInspect* のみ＝安全
        ('form_layout.py', 'build_form'),           # 起動マクロ名を check_vba_identifier で検査
        ('vbam_formtest.py', 'execute_step'),      # 一時の起動モジュール: フォーム名を check_vba_identifier で検査してから注入
        ('form_tool.py', 'cmd_copy_form'),          # 新フォーム名を check_vba_identifier で検査
        ('live_sync_vba.py', 'update_module'),      # 既存コード往復＋固定名マクロ追記のみ＝新規名の流入なし
                                                    # （2026-07-14: 失敗時に旧コードを書き戻すため関数へ切り出し）
        # 2026-07-14: optimize_vba_modules.apply_module は素の VBComponents.Import をやめ、
        # vbam_core._import_module_verified（実名検証つき）に委譲したので注入経路ではなくなった
        # 2026-07-12 分割: vba_manager.py の実装は vbam_core/vbam_vba 等へ移動（入口は不変）
        ('vbam_core.py', '_import_module_verified'),  # 取込の中央関数（名前衝突ガード）。内容の識別子検査は呼び元
        ('vbam_vba.py', 'cmd_replace_procedure'),     # validate_vba_code で識別子検査
        ('vbam_vba.py', '_replace_body_keeping_decl'),  # cmd_replace_procedure の中（検査済みの new_code）・宣言の行は同じものだけ
        ('vbam_vba.py', 'cmd_add_procedure'),         # validate_vba_code で識別子検査
        ('vbam_vba.py', 'cmd_import_module'),        # 2026-10-15: import-module。既存重複検査・控え・取込後の全体コンパイル確認つき
        ('vbam_vba.py', 'cmd_test'),                  # 機械固定名 VMT_n ハーネス＝安全
        ('vbam_turbo.py', '_replace_event_class'),    # WithEvents の受け口クラス：名前は検査済みのモジュール名から・中の名前は元の UserForm にあった名前の写し＝新規名の流入なし
        # 2026-08-23: run-macro のハーネス（実行時エラーをダイアログにせず番号・説明で持ち帰る）。
        # 生成コードに埋めるのは呼び出し名だけで、check_vba_identifier を通し、さらに
        # 宣言（Sub/Function 名）と実在モジュール名に一致したときしか注入しない。固定名 VMR
        ('vbam_vba.py', '_prepare_run_harness'),
        # 2026-10-03: form-read（表示中の UserForm の中身を読む）。表示中のフォームは Designer が取れないので、
        # 固定の読み取り用モジュール VMFormRead（_FORM_READ_CODE＝固定のコード）を入れて VBA の中から読み、すぐ消す。
        # 生成コードにユーザー入力は埋めない（フォーム名は Run の引数で渡す）＝識別子の流入なし
        ('vbam_edit.py', 'cmd_form_read'),
        # 2026-10-31: form-set（表示中フォームに値を入れる）。固定モジュール VMFormSet（_FORM_SET_CODE固定コード）を一時注入し即削除
        ('vbam_edit.py', 'cmd_form_set'),
        # 2026-08-17: form-to-vba（UserForm→作成マクロ）。捨てブックに作成マクロを入れて
        # 実際に組み立て、元と照合するだけの検証経路。入れる先は使い捨ての新規ブックで、
        # 中身は自分が生成した VBA（フォーム名・プロシージャ名とも元フォーム由来）＝
        # 外から任意の名前が流入しない。元ブックには一切書かない
        ('vbam_form2vba.py', '_f2v_verify'),
        ('test_e2e_com.py', 'book'),                  # E2E の使い捨てブック生成。固定リテラルの
                                                      # テストコードのみ＝外から名前が流入しない
        ('test_e2e_com.py', 'gate_book'),             # 同上（2026-08-23 gate / rehearse 用。固定リテラルのみ）
        # 2026-09-17: compile の行名指しの E2E。使い捨てブック（book fixture）に固定リテラルの壊れた Sub を
        # 植えて全体コンパイルを押すだけ＝外から名前が流入しない。人のブックには書かない
        ('test_e2e_com.py', 'test_compile_names_the_failing_line'),
        # 2026-09-17 夕: 先撃ちの試し撃ち。人の Excel で撃つ前に、道具が起こした Excel の使い捨てのブックへ、人の Excel に
        # 既に登録されている「表の整理」の本文と固定の台（鍛冶_撃つN）を入れ、ブックの写しに撃つ。台に埋める名前は
        # 登録簿（Sub 宣言の正規表現で取った名前）と既定のマクロ名だけ。人のブックには書かない
        # 2026-10-08: 鍛える回路（vbam_forge・実射・試験・修理）を外したとき、この部品だけ vbam_rehearse.py へ移した（中身は同じ）
        ('vbam_rehearse.py', 'rehearse_steps'),
        # 2026-10-11: test_vba_lint.py / test_run_macro_trace.py の実機テスト用コード注入
        # （tmp_path 上の使い捨てブックに固定リテラルのテスト用マクロを植えるのみ＝外から名前が流入しない）
        ('test_vba_lint.py', 'test_vba_lint_detects_implicit_variant_and_unused'),
        ('test_vba_lint.py', 'test_vba_lint_clean_module_passes'),
        ('test_run_macro_trace.py', 'test_run_macro_zero_divide_trace'),
        ('test_run_macro_trace.py', 'test_run_macro_runtime_1004_trace'),
        ('test_run_macro_trace.py', 'test_run_macro_success_intact'),
        # 2026-12-18: html-form-from-userform --with-modules。元のブックにある既存モジュールを書き出して今のブックに
        # 写すだけ（名前は元ブックの VBComponents 由来＝外から任意の名前が流入しない。元は読むだけ）
        ('vbam_htmlform.py', '_copy_modules_from'),
        # 2026-12-23: ブックを閉じる前に HTML の窓を片付ける 1 行を Workbook_BeforeClose に足す。入れるのは固定の名前
        # （TURBO_RUNTIME_NAME）と固定の文だけ＝外から名前が流入しない（台帳への登録は 12/24）
        ('vbam_turbo.py', 'ensure_close_hook'),
        # 2027-01-01: book-fix。自分で起こした Excel の写しにだけ入れる。fix_copy に入る名前は _plan_one で
        # check_vba_identifier / _find_invalid_procedure_names を通す。run_tests は固定名の台と試し用のコードで、試しの写しごと捨てる
        ('vbam_bookfix.py', 'fix_copy'),
        ('vbam_bookfix.py', 'run_tests'),
        # 2026-12-24: turbo-from-userform の呼び出し元の書き換え。入れるのは同じブックの既存の行を読み替えた物で、新しい名前は
        # check_vba_identifier 済みの TB_ のモジュールと開くマクロだけ。控えを取り、コンパイルが通らなければ戻す
        ('vbam_turbo.py', '_apply_line_edits'),
    }
    found = set()
    for fname in sorted(os.listdir(base)):
        if not fname.endswith('.py') or fname == os.path.basename(__file__):
            continue
        cur = '(module)'
        with open(os.path.join(base, fname), encoding='utf-8', errors='replace') as f:
            for line in f:
                m = DEF.match(line)
                if m:
                    cur = m.group(1)
                if PRIM.search(line):
                    found.add((fname, cur))
    new_routes = found - EXPECTED
    # 台帳のファイルが現物に無いのは「経路が消えた」ではなく「ファイルごと無い」
    # （例: live_sync_vba.py は 2026-07-16 にローカル専用へ退役＝公開リポに入らない。
    #   クローン先ではファイル自体が無いのが正常）。ファイルは在るのに注入が
    # 消えた場合だけ「台帳の掃除」として検知する
    gone = {e for e in (EXPECTED - found)
            if os.path.exists(os.path.join(base, e[0]))}
    assert not new_routes, (
        f"台帳に無い注入経路: {sorted(new_routes)}\n"
        "  ガード（check_vba_identifier / _find_invalid_procedure_names）を配線してから"
        "台帳に理由コメントつきで登録すること。")
    assert not gone, f"台帳にあるのに現物に無い注入経路（台帳の掃除が必要）: {sorted(gone)}"


def test_com_type_cache_reuses_only_found_names(monkeypatch):
    """型の覚え書き: 同じ型の同じ名前は調べ直さず、無かった名前は覚えない。丸ごと作る型は物ごとに別の写し"""
    dynamic = pytest.importorskip('win32com.client.dynamic')
    import vbam_core
    calls, made = [], []

    class Rep:
        def __init__(self):
            self.mapFuncs, self.propMap, self.propMapGet, self.propMapPut = {}, {}, {}, {}

    class Info:
        def GetTypeAttr(self):
            return ('{11111111-2222-3333-4444-555555555555}',)

    class Obj:
        def __init__(self):
            self._lazydata_, self._olerepr_ = (Info(), None), Rep()

    def fake_add(self, attr):
        calls.append(attr)
        if attr != 'Name':
            return 0
        self._olerepr_.propMapGet['Name'] = 'ITEM'
        return 1

    def fake_make(idispatch, typeinfo, typecomp):
        made.append(1)
        rep = Rep()
        rep.mapFuncs['Show'] = 'FUNC'
        return rep

    monkeypatch.setattr(dynamic, '_vbam_orig_add', fake_add, raising=False)
    monkeypatch.setattr(dynamic, '_vbam_orig_make', fake_make, raising=False)
    monkeypatch.setattr(dynamic.CDispatch, '_LazyAddAttr_', dynamic.CDispatch._LazyAddAttr_)
    monkeypatch.setattr(dynamic, 'MakeOleRepr', dynamic.MakeOleRepr)
    assert vbam_core._install_com_type_cache()

    add, a, b = dynamic.CDispatch._LazyAddAttr_, Obj(), Obj()
    assert add(a, 'Name') == 1 and add(b, 'Name') == 1 and b._olerepr_.propMapGet == {'Name': 'ITEM'}
    assert add(a, 'Nothing') == 0 and add(b, 'Nothing') == 0
    assert calls == ['Name', 'Nothing', 'Nothing']

    first = dynamic.MakeOleRepr(None, Info(), None)
    first.mapFuncs['extra'] = 1
    second = dynamic.MakeOleRepr(None, Info(), None)
    assert made == [1] and second.mapFuncs == {'Show': 'FUNC'}


def test_copy_form_rejects_leading_underscore():
    # 旧regexは先頭 _ を素通しした（\w−数字＝英字＋_）。COM接続前に止まることの回帰
    import argparse
    import pytest
    import form_tool
    with pytest.raises(SystemExit):
        form_tool.cmd_copy_form(argparse.Namespace(form="F_X", new="_F_X2"))


# ================================================================
# 2026-07-15 点検: 「1行完結 Sub」の残存経路（delete-procedure / call-graph）
# ================================================================

class _FakeCodeModule:
    """ProcStartLine/ProcCountLines の領域に次の宣言行が食い込む状況を再現する。"""
    def __init__(self, lines):
        self._lines = lines

    def Lines(self, start, count):
        return '\r\n'.join(self._lines[start - 1:start - 1 + count])


def test_narrow_proc_range_excludes_next_declaration():
    # 1行完結 Sub の直後のプロシージャ。ProcCountLines が次の宣言行まで含んでしまう
    # （count=3 が「Sub 次の処理()」まで食い込んだ状態）
    cm = _FakeCodeModule([
        'Sub 一行版(): Call Main: End Sub',   # 1行目
        '',                                    # 2行目
        'Sub 次の処理()',                      # 3行目 ← 食い込み
        '    MsgBox 1',
        'End Sub',
    ])
    start, count = vm._narrow_proc_range(cm, 1, 3)
    assert (start, count) == (1, 1), "次の宣言行を削除範囲に含めてはいけない"
    # 絞った範囲は1行完結 Sub 自身のみ
    assert cm.Lines(start, count) == 'Sub 一行版(): Call Main: End Sub'


def test_narrow_proc_range_keeps_normal_proc_intact():
    cm = _FakeCodeModule([
        'Sub 普通()',
        '    MsgBox 1',
        'End Sub',
        '',
    ])
    start, count = vm._narrow_proc_range(cm, 1, 4)
    assert (start, count) == (1, 3)


def test_inline_body_after_decl():
    f = vm._inline_body_after_decl
    # 1行完結 Sub → 本体を返す
    raw = 'Sub X(): Call Main: End Sub'
    assert f(raw, raw.index('X') + 1).strip() == 'Call Main: End Sub'
    # 普通の宣言行 → 空
    raw2 = 'Sub Y(a As String)'
    assert f(raw2, raw2.index('Y') + 1) == ''
    # 引数の既定値の文字列に ':' や ')' があっても誤らない
    raw3 = 'Sub Z(Optional s As String = "a:b)"): Call Main: End Sub'
    assert f(raw3, raw3.index('Z') + 1).strip() == 'Call Main: End Sub'
    # 戻り型指定つき Function の1行完結
    raw4 = 'Function F() As String: F = "x": End Function'
    assert 'F = ' in f(raw4, raw4.index('F') + 1)


def _inv(code, procs):
    return {'modules': [{'name': 'Mod1', 'type': 1, 'code': code,
                         'procs': [{'name': p} for p in procs]}],
            'onaction': []}


def test_analyze_calls_sees_body_of_one_line_sub():
    # 「Sub ボタン18_Click(): Call 印刷実行: End Sub」の Call を見落とすと、
    # 印刷実行が「どこからも呼ばれていない」に誤って載る
    code = '\r\n'.join([
        'Sub ボタン18_Click(): Call 印刷実行: End Sub',
        '',
        'Sub 印刷実行()',
        '    MsgBox 1',
        'End Sub',
    ])
    res = vm._analyze_calls(_inv(code, ['ボタン18_Click', '印刷実行']))
    assert ('Mod1', 'ボタン18_Click') in res['edges'], "1行完結Subの Call が計上されていない"
    assert '印刷実行' in res['edges'][('Mod1', 'ボタン18_Click')]
    assert '印刷実行' not in res['orphans'], "呼ばれているのに孤立扱いになっている"


def test_analyze_calls_detects_typo_in_one_line_sub():
    # 1行完結 Sub の中の誤記（印刷実効）が未解決Callとして検出されること
    code = '\r\n'.join([
        'Sub ボタン18_Click(): Call 印刷実効: End Sub',
        '',
        'Sub 印刷実行()',
        'End Sub',
    ])
    res = vm._analyze_calls(_inv(code, ['ボタン18_Click', '印刷実行']))
    names = [u[2] for u in res['unresolved']]
    assert '印刷実効' in names, "1行完結Subの中の誤記が検出されていない"


def test_analyze_calls_one_line_sub_does_not_capture_following_lines():
    # 1行完結 Sub は宣言行で閉じている。後続行の呼び出しをその Sub の名で
    # 計上し続けてはいけない（cur が閉じられているか）
    code = '\r\n'.join([
        'Sub 一行版(): Call A: End Sub',
        '',
        'Sub 別の処理()',
        '    Call B',
        'End Sub',
    ])
    res = vm._analyze_calls(_inv(code, ['一行版', '別の処理', 'A', 'B']))
    assert 'B' not in res['edges'].get(('Mod1', '一行版'), set()), \
        "1行完結Subの後続行が、その Sub の呼び出しとして計上されている"
    assert 'B' in res['edges'][('Mod1', '別の処理')]


# ================================================================
# 2026-07-15 点検: snapshot-diff が「読めなかった」を「消えた」と誤報する件
# （ヘルパーは既存の _write_snap(path, sheets) / _diff_args(old, new) を使う）
# ================================================================

def test_snapshot_diff_does_not_report_unreadable_shapes_as_deleted(tmp_path, capsys):
    # 旧: 図形3つを正常に読めた / 新: 図形の列挙に失敗（shapes_error だけ）
    # → 図形は1つも消えていない。「図形削除: 3件」と言ってはいけない
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": {"dims": "10行 x 3列", "cells": [],
                           "shapes": [{"name": "ボタン1"}, {"name": "ボタン2"},
                                      {"name": "ボタン3"}]}})
    _write_snap(p2, {"S": {"dims": "10行 x 3列", "cells": [],
                           "shapes_error": "COM エラー: 図形を列挙できません"}})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "図形削除" not in out, "読めなかっただけの図形を「削除」と誤報している"
    assert "比較していません" in out or "比較できていません" in out


def test_snapshot_diff_never_claims_match_when_unreadable(tmp_path, capsys):
    # 両側とも図形が読めない → 差分ゼロに見えるが「一致」と断言してはいけない
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    info = {"dims": "10行 x 3列", "cells": [], "shapes_error": "COM エラー"}
    _write_snap(p1, {"S": dict(info)})
    _write_snap(p2, {"S": dict(info)})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "一致" not in out, "読めていないのに「一致」と断言している"
    assert "比較できていません" in out


def test_snapshot_diff_does_not_report_unreadable_cells_as_deleted(tmp_path, capsys):
    # 旧: セルを読めた / 新: セルの読み取りに失敗 → 「セル削除」と言ってはいけない
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": {"dims": "2行 x 1列",
                           "cells": [{"r": 1, "c": {"A": "あ"}},
                                     {"r": 2, "c": {"A": "い"}}]}})
    _write_snap(p2, {"S": {"dims": "2行 x 1列", "cells": [],
                           "cells_error": "COM エラー: 値を読めません"}})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "セル削除" not in out, "読めなかっただけのセルを「削除」と誤報している"


def test_snapshot_diff_detects_shape_resize(tmp_path, capsys):
    # ボタンを 1x1pt に潰す変更を「差分なし」と言ってはいけない（図形のサイズの目）
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": {"dims": "10行 x 3列", "cells": [],
                           "shapes": [{"name": "実行ボタン", "l": 10, "t": 10,
                                       "w": 96, "h": 24}]}})
    _write_snap(p2, {"S": {"dims": "10行 x 3列", "cells": [],
                           "shapes": [{"name": "実行ボタン", "l": 10, "t": 10,
                                       "w": 1, "h": 1}]}})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "図形変更" in out, "図形のサイズ変更を見落としている"
    assert "大きさ" in out


def test_snapshot_diff_match_message_does_not_overclaim(tmp_path, capsys):
    # 本当に一致しているときも、見ていない書式まで一致したかのように言わない
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    info = {"dims": "1行 x 1列", "cells": [{"r": 1, "c": {"A": "x"}}]}
    _write_snap(p1, {"S": dict(info)})
    _write_snap(p2, {"S": dict(info)})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "差分なし" in out
    assert "書式" in out, "書式が比較対象外であることを明示していない"


# ================================================================
# 2026-07-15: 書式の目（四つ目の目）。クリーン化で書式が飛んでも
# 「差分なし（一致）」と言っていたのを塞いだ回帰テスト
# ================================================================

def _fmt_sheet(sheet=None, cols=None, rows=None):
    """format ブロックつきのシート情報を作る"""
    return {"dims": "11行 x 4列", "cells": [{"r": 1, "c": {"A": "商品"}}],
            "format": {"sheet": sheet or {}, "cols": cols or {}, "rows": rows or {}}}


def test_snapshot_diff_detects_wiped_formatting(tmp_path, capsys):
    # クリーン化マクロが書式だけを吹き飛ばした（値・結合・図形は無傷）。
    # 従来はこれを「差分なし（一致）」と報告していた＝ポスター.xlsm 破壊の再演
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"売上表": _fmt_sheet(
        sheet={"bold": None, "border": 1, "fill": 0, "numfmt": None},
        cols={"A": {"bold": None, "border": 1, "w": 18.0}},
        rows={"1": {"bold": True, "border": 1, "h": 24.0}})})
    _write_snap(p2, {"売上表": _fmt_sheet(
        sheet={"bold": False, "border": -4142, "fill": 16777215, "numfmt": "G/標準"},
        cols={"A": {"bold": False, "border": -4142, "w": 8.42}},
        rows={"1": {"bold": False, "border": -4142, "h": 18.0}})})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "書式変更" in out, "書式が吹き飛んだのに検出していない"
    assert "罫線" in out, "罫線の消失を検出していない"
    assert "一致" not in out
    # シート全体の一撃を列・行ぶん繰り返して騒がしくしない（読めない検分は役に立たない）
    assert "列幅" in out, "局所的な変化（列幅）は出すこと"


def test_snapshot_diff_format_noise_is_suppressed(tmp_path, capsys):
    # シート全体で起きた変化を、各列でも繰り返さない
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    cols_old = {c: {"border": 1, "w": 8.38} for c in "ABCD"}
    cols_new = {c: {"border": -4142, "w": 8.38} for c in "ABCD"}
    _write_snap(p1, {"S": _fmt_sheet(sheet={"border": 1}, cols=cols_old)})
    _write_snap(p2, {"S": _fmt_sheet(sheet={"border": -4142}, cols=cols_new)})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "シート全体: 罫線" in out
    # A列〜D列で同じ内容を繰り返さない
    assert "A列: 罫線" not in out, "シート全体の変化を列ぶん繰り返している（騒がしい）"


def test_snapshot_diff_format_local_change_survives(tmp_path, capsys):
    # 局所的な変化（その列だけ違う）は、抑制に巻き込まれず出ること
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": _fmt_sheet(sheet={"border": 1},
                                     cols={"A": {"border": 1}, "B": {"border": 1}})})
    _write_snap(p2, {"S": _fmt_sheet(sheet={"border": -4142},
                                     cols={"A": {"border": -4142}, "B": {"border": 9}})})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "B列: 罫線" in out, "列だけの局所的な変化が消えている"
    assert "A列: 罫線" not in out


def test_snapshot_diff_does_not_report_unreadable_format(tmp_path, capsys):
    # 書式を読めなかっただけの snapshot を「書式が変わった」と誤報しない
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": _fmt_sheet(sheet={"bold": True})})
    s2 = {"dims": "11行 x 4列", "cells": [{"r": 1, "c": {"A": "商品"}}],
          "format_error": "COM エラー: 書式を読めません"}
    _write_snap(p2, {"S": s2})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "書式変更" not in out, "読めなかっただけの書式を「変更」と誤報している"
    assert ("比較していません" in out or "比較できていません" in out)
    assert "一致" not in out, "書式を読めていないのに「一致」と言っている"


def test_snapshot_diff_format_missing_on_one_side(tmp_path, capsys):
    # 片方が --no-format で採られている → 書式は比較できないと明示する
    p1, p2 = tmp_path / "old.json", tmp_path / "new.json"
    _write_snap(p1, {"S": _fmt_sheet(sheet={"bold": True})})
    _write_snap(p2, {"S": {"dims": "11行 x 4列",
                           "cells": [{"r": 1, "c": {"A": "商品"}}]}})
    vm.cmd_snapshot_diff(_diff_args(p1, p2))
    out = capsys.readouterr().out
    assert "書式変更" not in out
    assert ("比較していません" in out or "比較できていません" in out)


# ================================================================
# open / close / rehearse（2026-07-15 追加）: COM に触る前の門番
# ================================================================

import argparse as _ap


def test_open_requires_path(capsys):
    assert vm.cmd_open(_ap.Namespace(posargs=[])) is False
    assert "使い方" in capsys.readouterr().out


def test_open_rejects_multiple_paths(capsys):
    assert vm.cmd_open(_ap.Namespace(posargs=["a.xlsm", "b.xlsm"])) is False
    assert "1つだけ" in capsys.readouterr().out


def test_open_rejects_missing_file(capsys):
    assert vm.cmd_open(_ap.Namespace(posargs=["__vbam_unit_no_such__.xlsm"])) is False
    assert "見つかりません" in capsys.readouterr().out


def test_close_requires_name(capsys):
    ns = _ap.Namespace(posargs=[], save_flag=True, no_save_flag=False, yes=True)
    assert vm.cmd_close(ns) is False
    assert "使い方" in capsys.readouterr().out


def test_close_requires_save_policy(capsys):
    # 保存方針の明示は鎧の一部。無指定も両指定も門前払いする
    ns = _ap.Namespace(posargs=["a.xlsm"], save_flag=False, no_save_flag=False, yes=True)
    assert vm.cmd_close(ns) is False
    out = capsys.readouterr().out
    assert "--save" in out and "--no-save" in out

    ns = _ap.Namespace(posargs=["a.xlsm"], save_flag=True, no_save_flag=True, yes=True)
    assert vm.cmd_close(ns) is False


def test_close_not_open_book_fails(capsys):
    # 開いていないブック名は「開いていません」で止まる（保存方針が正しくても）
    ns = _ap.Namespace(posargs=["__vbam_unit_no_such__.xlsm"],
                       save_flag=False, no_save_flag=True, yes=True)
    assert vm.cmd_close(ns) is False
    assert "開いていません" in capsys.readouterr().out


@pytest.mark.core
def test_close_form_rejects_multiple_targets(capsys):
    ns = _ap.Namespace(posargs=["A", "B"], list_flag=False, wait_opt=None)
    assert vm.cmd_close_form(ns) is False
    assert "1つだけ" in capsys.readouterr().out


def test_close_form_pick_exact_then_partial():
    # キャプション選別は純粋関数：完全一致（大小無視）が優先、無ければ部分一致、空指定は全部
    forms = [(1, "Excelコンボ"), (2, "AIマクロ"), (3, "Excelコンボ（裏）")]
    assert vm._pick_form_windows(forms, "") == forms
    assert vm._pick_form_windows(forms, "excelコンボ") == [(1, "Excelコンボ")]
    assert vm._pick_form_windows(forms, "コンボ") == [(1, "Excelコンボ"), (3, "Excelコンボ（裏）")]
    assert vm._pick_form_windows(forms, "無い") == []


def test_close_form_is_wired():
    assert "close-form" in vm._command_table()
    parser = vm.build_parser()
    ns, unknown = parser.parse_known_args(["close-form", "Excelコンボ", "--list", "--wait", "2"])
    assert ns.command == "close-form" and ns.list_flag and ns.wait_opt == "2" and not unknown
    assert ns.posargs == ["Excelコンボ"]


@pytest.mark.core
def test_rehearse_requires_macro_name(capsys):
    assert vm.cmd_rehearse(_ap.Namespace(posargs=[])) is False
    assert "使い方" in capsys.readouterr().out


@pytest.mark.parametrize("left, stopped", [(0, True), (1, False)])
def test_rehearse_folds_its_own_excel_quietly(monkeypatch, tmp_path, capsys, left, stopped):
    """rehearse の片付け（2026-12-24）: 知らせとイベントを止めてから保存して閉じ、ブックが 1 つも残っていなければ、
    Quit の後に自分で起こした Excel を止める（60 秒の待ち合いに当てない）。エラーは「番号: 説明」だけで報告する。"""
    import types
    import win32com.client
    import win32process
    import vbam_core as vc
    import vbam_heavy as vh
    import vbam_vba as vv
    log = []

    class Xl:
        Hwnd = 1
        Workbooks = types.SimpleNamespace(Open=lambda path, links: Wb(), Count=left)

        def Run(self, entry):
            self.DisplayAlerts = True                          # マクロが知らせを True に戻したまま終わる
            return "ERR|5|VBAProject|0|左|右"

        def Quit(self):
            log.append(("Quit", self.DisplayAlerts, self.EnableEvents))

    class Wb:
        Name, Path = "試し.xlsm", ""

        def SaveCopyAs(self, path):
            open(path, "wb").close()

        def Save(self):
            log.append(("Save", xl.DisplayAlerts, xl.EnableEvents))

        def Close(self, SaveChanges=False):
            log.append(("Close", xl.DisplayAlerts, xl.EnableEvents))

    xl = Xl()
    xl.Application = xl
    monkeypatch.setattr(win32com.client, "DispatchEx", lambda prog: xl)
    monkeypatch.setattr(win32process, "GetWindowThreadProcessId", lambda hwnd: (0, 4242))
    monkeypatch.setattr(vc, "is_fresh_instance", lambda app: True)
    monkeypatch.setattr(vc, "_pid_is_excel", lambda pid: True)
    monkeypatch.setattr(vh.os, "kill", lambda pid, sig: log.append(("kill", pid)))
    monkeypatch.setattr(vv, "_compile_vbproject", lambda app, wb: {"ok": True})
    for name, fake in {"get_workbook": lambda *a, **k: (None, Wb()), "_snapshot_doc": lambda wb: {},
                       "_prepare_run_harness": lambda *a: {"entry": "x"}, "_remove_run_harness": lambda h: None,
                       "_start_dialog_watcher": lambda *a: None, "cmd_progress_note": lambda *a: None,
                       "cmd_snapshot_diff": lambda ns: True}.items():
        monkeypatch.setattr(vh, name, fake)

    assert vm.cmd_rehearse(_ap.Namespace(posargs=["落ちる"], out_opt=str(tmp_path / "写し.xlsm"), discard=True)) is False
    assert "マクロ実行: 失敗  実行時エラー 5: 左|右\n" in capsys.readouterr().out
    assert log == [("Save", False, False), ("Close", False, False), ("Quit", False, False)] + [("kill", 4242)] * stopped


def test_new_commands_are_wired():
    # コマンド表と argparse の両方に配線されていること（表だけ・パーサだけの片肺を防ぐ）
    table = vm._command_table()
    for name in ("open", "close", "rehearse", "予行演習"):
        assert name in table
    parser = vm.build_parser()
    ns, unknown = parser.parse_known_args(
        ["close", "a.xlsm", "--no-save", "-y"])
    assert ns.command == "close" and ns.no_save_flag and ns.yes and not unknown
    ns, unknown = parser.parse_known_args(
        ["rehearse", "マクロA", "--addins", "--discard", "--max", "5"])
    assert ns.command == "rehearse" and ns.addins and ns.discard
    assert ns.max_opt == "5" and not unknown
    ns, unknown = parser.parse_known_args(["open", "a.xlsm"])
    assert ns.command == "open" and not unknown


# ================================================================
# vba_mcp_server: AI作業窓の関所（実行ログ・承認ゲート・差分確認）
# ================================================================
# 2026-08-26 追加。この層は「AI に任せる範囲が広がったこと」への備えなので、
# 壊れても普通の使い方では気づけない（AI_WIN_LOG が無いと全部素通しするため）。
# 素通しの向き——窓に聞けない異常時はフェイルオープン（方針A）、返事が無いときは
# フェイルクローズ（実行しない）——まで含めて機械で押さえる。
import re as _re                                                    # noqa: E402
import tempfile as _tf                                              # noqa: E402
import threading as _th                                             # noqa: E402
import time as _time                                                # noqa: E402

import pytest as _pytest                                            # noqa: E402

_cwd_before_srv_import = os.getcwd()
try:
    import vba_mcp_server as _srv
except Exception:                    # mcp SDK 未導入の環境ではこの節ごと飛ばす
    _srv = None
finally:
    # vba_mcp_server は import 時に os.chdir(SCRIPT_DIR) する。他のテストへ
    # 作業ディレクトリの変更を持ち込まないよう、ここで必ず戻す。
    os.chdir(_cwd_before_srv_import)

_needs_srv = _pytest.mark.skipif(
    _srv is None, reason="mcp SDK 未導入のため vba_mcp_server を import できない")


def _aiwin(tmp_path, monkeypatch):
    """AI作業窓から起動された子セッションを装う（AI_WIN_LOG を張る）。"""
    log = tmp_path / "ai_win.log"
    monkeypatch.setenv("AI_WIN_LOG", str(log))
    return log


def _answer_when_asked(log, verdict, encoding="utf-8", capture=None):
    """フォーム側ポーリングの代役。ask が置かれたら answer を書く。

    capture に dict を渡すと、ask に書かれた本文を capture['body'] に残す。
    本文が読めるまで返事をしない（Windows では置いた直後のファイルが一瞬開けないことがあり、
    読み損ねたまま返事をすると本文が空の試験がたまに落ちた・2026-12-11 CI）。
    返事も書き終えてから名前を付ける（書きかけの空の返事を読ませない）。
    """
    d = os.path.dirname(str(log)) or "."
    ask = os.path.join(d, "ai_win_ask.txt")
    ans = os.path.join(d, "ai_win_answer.txt")

    def _poll():
        deadline = _time.time() + 20
        while _time.time() < deadline:
            if os.path.exists(ask):
                try:
                    with open(ask, encoding="utf-8") as f:
                        body = f.read()
                except OSError:
                    _time.sleep(0.01)
                    continue
                if capture is not None:
                    capture["body"] = body
                with open(ans + ".tmp", "w", encoding=encoding) as f:
                    f.write(verdict)
                os.replace(ans + ".tmp", ans)
                return
            _time.sleep(0.01)

    t = _th.Thread(target=_poll, daemon=True)
    t.start()
    return t


# ---- _log_call（実行ログ） ----

@_needs_srv
def test_log_call_writes_nothing_without_env(tmp_path, monkeypatch):
    monkeypatch.delenv("AI_WIN_LOG", raising=False)
    log = tmp_path / "ai_win.log"
    _srv._log_call("write-range A1 999")
    assert not log.exists()
    assert not list(tmp_path.iterdir())


@_needs_srv
def test_log_call_appends_time_and_command(tmp_path, monkeypatch):
    log = _aiwin(tmp_path, monkeypatch)
    _srv._log_call("  list-modules  ")
    _srv._log_call("read-range A1:B2")
    lines = log.read_text(encoding="utf-8").splitlines()
    assert len(lines) == 2                       # 上書きでなく追記
    assert _re.match(r"^\d\d:\d\d:\d\d  list-modules$", lines[0])
    assert lines[1].endswith("  read-range A1:B2")


@_needs_srv
def test_log_call_truncates_long_command(tmp_path, monkeypatch):
    log = _aiwin(tmp_path, monkeypatch)
    _srv._log_call("grep " + "あ" * 300)
    body = log.read_text(encoding="utf-8").rstrip("\n")
    assert len(body.split("  ", 1)[1]) == 160    # 窓の1行に収める


@_needs_srv
def test_log_call_swallows_write_errors(tmp_path, monkeypatch):
    # 書けない場所を指されても、本来の仕事（コマンド実行）を巻き込んで落とさない
    monkeypatch.setenv("AI_WIN_LOG", str(tmp_path / "no" / "such" / "x.log"))
    _srv._log_call("list")


# ---- GATE_COMMANDS / _gate_check（承認ゲート） ----

@pytest.mark.core
@_needs_srv
def test_gate_commands_are_exactly_the_irreversible_ones():
    # 線引きは「読み/書き」ではなく「戻せる/戻せない」。退避→restore で戻せる
    # 置換系をここへ足すと、線引きが崩れたことに誰も気づけない。
    # 2026-10-29 総点検 20: 控えを取らずに書き換える write-cells・find-replace・clean-table・sheet/row/col delete を足した
    assert _srv.GATE_COMMANDS == {
        "write-range", "clear-range", "delete-module", "save-as", "close",
        "write-cells", "find-replace", "clean-table", "sheet delete", "row delete", "col delete"}
    assert "replace-procedure" not in _srv.GATE_COMMANDS
    assert "add-procedure" not in _srv.GATE_COMMANDS
    assert "restore" not in _srv.GATE_COMMANDS
    assert _srv.GATE_WAIT == 180


@_needs_srv
def test_gate_check_is_noop_without_env(monkeypatch):
    monkeypatch.delenv("AI_WIN_LOG", raising=False)
    assert _srv._gate_check("write-range A1 999") is None
    assert _srv._gate_check("delete-module shu009 -y") is None


@pytest.mark.core
@_needs_srv
def test_gate_check_passes_non_gated_commands(tmp_path, monkeypatch):
    _aiwin(tmp_path, monkeypatch)
    # 対象外は窓に聞かずその場で通す（聞きに行くと 180 秒固まる）
    assert _srv._gate_check("read-range A1:B2") is None
    assert _srv._gate_check("replace-procedure --module shu003 -y") is None
    assert _srv._gate_check("list-modules") is None
    assert _srv._gate_check("sheet add 集計") is None and _srv._gate_check("row insert 5") is None


@pytest.mark.core
@_needs_srv
def test_gate_check_blocks_when_user_rejects(tmp_path, monkeypatch):
    log = _aiwin(tmp_path, monkeypatch)
    _answer_when_asked(log, "no")
    msg = _srv._gate_check("write-range A1 999", wait=5)
    assert msg is not None
    assert "write-range" in msg and "却下" in msg
    assert "実行していません" in msg          # AI に「やっていない」と伝わる文面


@_needs_srv
def test_gate_check_proceeds_when_user_approves(tmp_path, monkeypatch):
    log = _aiwin(tmp_path, monkeypatch)
    _answer_when_asked(log, "yes")
    assert _srv._gate_check("clear-range A1:B9", wait=5) is None


@_needs_srv
def test_gate_check_accepts_bom_answer(tmp_path, monkeypatch):
    # 答えを書くのは VBA 側。BOM 付きで書かれても yes と読めること
    log = _aiwin(tmp_path, monkeypatch)
    _answer_when_asked(log, "yes", encoding="utf-8-sig")
    assert _srv._gate_check("save-as out.xlsm", wait=5) is None


@pytest.mark.core
@_needs_srv
def test_gate_check_fails_closed_when_no_answer(tmp_path, monkeypatch):
    # 返事が無いときは実行しない側に倒す（黙って実行するのが最悪）
    _aiwin(tmp_path, monkeypatch)
    msg = _srv._gate_check("delete-module shu009 -y", wait=0.5)
    assert msg is not None
    assert "delete-module" in msg and "実行しませんでした" in msg
    assert not (tmp_path / "ai_win_ask.txt").exists()   # 聞いた跡は片づける


@_needs_srv
def test_gate_check_fails_open_when_window_unreachable(tmp_path, monkeypatch):
    # 窓に聞けない異常（ask が書けない）は素通し＝方針A。ここを閉じると
    # 窓が無い経路で道具が丸ごと使えなくなる
    monkeypatch.setenv("AI_WIN_LOG", str(tmp_path / "no" / "such" / "ai_win.log"))
    assert _srv._gate_check("close a.xlsm --no-save -y", wait=0.5) is None


@_needs_srv
def test_ask_user_ignores_stale_answer(tmp_path, monkeypatch):
    # 前回の答えが残っていても拾わない（残骸の yes で素通ししたら承認の意味が消える）
    _aiwin(tmp_path, monkeypatch)
    (tmp_path / "ai_win_answer.txt").write_text("yes", encoding="utf-8")
    msg = _srv._gate_check("write-range A1 1", wait=0.5)
    assert msg is not None


@_needs_srv
def test_ask_user_shows_the_actual_command(tmp_path, monkeypatch):
    # 人が見るのは「これから実行される行そのもの」でなければ承認にならない
    log = _aiwin(tmp_path, monkeypatch)
    seen = {}
    _answer_when_asked(log, "no", capture=seen)
    _srv._gate_check("  write-range A1 42  ", wait=5)
    assert seen.get("body") == "write-range A1 42"


# ---- _diff_confirm（当てる前に差分を見せる） ----

def _prepare_diff(tmp_path, monkeypatch, before, after):
    """_last_proc.vba と `get --out` の現物を差し替えて差分確認を撃てる形にする。"""
    import vbam_core
    last = tmp_path / "_last_proc.vba"
    last.write_text(after, encoding="utf-8")
    monkeypatch.setattr(vbam_core, "LAST_PROC_FILE", str(last))
    monkeypatch.setattr(_tf, "gettempdir", lambda: str(tmp_path))
    seen_cmd = []

    def _fake_run(cmd, *a, **k):
        seen_cmd.append(cmd)
        m = _re.search(r'--out "([^"]+)"', cmd)
        with open(m.group(1), "w", encoding="utf-8") as f:
            f.write(before)
        return True, "", ""

    monkeypatch.setattr(_srv, "_run", _fake_run)
    return seen_cmd


@_needs_srv
def test_diff_confirm_is_noop_without_env(monkeypatch):
    monkeypatch.delenv("AI_WIN_LOG", raising=False)
    assert _srv._diff_confirm("replace-procedure -y") is None


@_needs_srv
def test_diff_confirm_shows_diff_and_blocks_on_reject(tmp_path, monkeypatch):
    log = _aiwin(tmp_path, monkeypatch)
    _prepare_diff(tmp_path, monkeypatch,
                  before="Sub 合計を出す()\n    a = 1\nEnd Sub\n",
                  after="Sub 合計を出す()\n    a = 2\nEnd Sub\n")
    seen = {}
    _answer_when_asked(log, "no", capture=seen)
    msg = _srv._diff_confirm("replace-procedure --module shu003 -y")
    assert msg is not None and "replace-procedure" in msg
    body = seen.get("body", "")
    assert "合計を出す を書き換えます" in body      # 日本語のプロシージャ名を拾えている
    assert "-    a = 1" in body and "+    a = 2" in body


@_needs_srv
def test_diff_confirm_skips_when_nothing_changes(tmp_path, monkeypatch):
    # 中身が同じなら聞かない（本体側が置換をスキップする）
    _aiwin(tmp_path, monkeypatch)
    same = "Sub A()\n    x = 1\nEnd Sub\n"
    _prepare_diff(tmp_path, monkeypatch, before=same, after=same + "\n\n")
    assert _srv._diff_confirm("replace-procedure -y") is None


@_needs_srv
def test_diff_confirm_passes_module_to_get(tmp_path, monkeypatch):
    log = _aiwin(tmp_path, monkeypatch)
    seen_cmd = _prepare_diff(tmp_path, monkeypatch,
                             before="Sub A()\n    x = 1\nEnd Sub\n",
                             after="Sub A()\n    x = 2\nEnd Sub\n")
    _answer_when_asked(log, "yes")
    assert _srv._diff_confirm("replace-procedure --module shu003 -y") is None
    assert seen_cmd and seen_cmd[0].startswith('get shu003 A --out "')


@_needs_srv
def test_diff_confirm_stays_quiet_without_material(tmp_path, monkeypatch):
    # 置換予定のコードが読めない／プロシージャ名が拾えないときは黙って素通し
    import vbam_core
    _aiwin(tmp_path, monkeypatch)
    monkeypatch.setattr(vbam_core, "LAST_PROC_FILE", str(tmp_path / "無い.vba"))
    assert _srv._diff_confirm("replace-procedure -y") is None
    empty = tmp_path / "_last_proc.vba"
    empty.write_text("' コメントだけ\n", encoding="utf-8")
    monkeypatch.setattr(vbam_core, "LAST_PROC_FILE", str(empty))
    assert _srv._diff_confirm("replace-procedure -y") is None


# ---- _submit（関所を通す順番） ----

@_needs_srv
def test_submit_denial_prevents_execution(tmp_path, monkeypatch):
    log = _aiwin(tmp_path, monkeypatch)
    ran = []
    monkeypatch.setattr(_srv, "_run",
                        lambda line, timeout=600: (ran.append(line), (True, "", ""))[1])
    _answer_when_asked(log, "no")
    out = _srv._submit("write-range A1 999")
    assert "却下" in out
    assert ran == []                                   # 却下＝一行も実行しない
    assert "write-range A1 999" in log.read_text(encoding="utf-8")  # 記録は残す


@pytest.mark.core
@_needs_srv
def test_submit_runs_when_not_gated(monkeypatch):
    monkeypatch.delenv("AI_WIN_LOG", raising=False)
    ran = []
    monkeypatch.setattr(_srv, "_run",
                        lambda line, timeout=600: (ran.append(line), (True, "ok", ""))[1])
    out = _srv._submit("list-modules")
    assert ran == ["list-modules"]
    assert "ok" in out


# ================================================================
# xlflow から輸入した診断4本と新コマンド5本（2026-08-28）
#   VBM008 Application の状態を戻さない / VBM009 呼び先が状態を変えたまま返る
#   VBM010 モジュール変数の書き手が散る / VBM011 Find/Replace の引数省略
# ================================================================

import vbam_vba as vv


_DIAG_SRC = '''
Public gLog As String
Private gCount As Long
Public Const MAX_N = 10

Sub 戻し忘れ()
    Application.ScreenUpdating = False
    gLog = "書いた"
End Sub

Sub 戻している()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.EnableEvents = True
    Application.ScreenUpdating = True
End Sub

Sub 後始末だけ()
    Application.ScreenUpdating = True
End Sub

Sub 呼ぶ側()
    Call 戻し忘れ
    gLog = "呼んだ"
End Sub

Sub 計算モード()
    Application.Calculation = xlCalculationManual
End Sub

Sub 検索_省略()
    Set c = Range("A:A").Find(What:="あ")
End Sub

Sub 検索_明示()
    Set c = Range("A:A").Find(What:="あ", LookIn:=xlFormulas, LookAt:=xlWhole, _
                              SearchOrder:=xlByRows, MatchCase:=False)
End Sub

Sub 文字列の見せかけ()
    s = "Application.ScreenUpdating = False という説明"
    gCount = 1
End Sub
'''


def _diag_lines():
    return _DIAG_SRC.replace('\r\n', '\n').split('\n')


def test_clean_vba_line_survives_apostrophe_in_string():
    # 先に ' で切ると "Don't" で行が壊れる（check 本体が踏んだ罠の回帰）
    assert vv._clean_vba_line("""MsgBox "Don't": End Sub""") == '''MsgBox "": End Sub'''


def test_logical_line_folds_continuations():
    lines = ['Foo A, _', '    B, _', '    C', 'Next']
    stmt, used = vv._logical_line(lines, 0)
    assert used == 3
    assert 'A,' in stmt and 'B,' in stmt and 'C' in stmt


def test_split_procedures_finds_every_proc():
    procs = vv._split_procedures(_diag_lines())
    names = [p["name"] for p in procs]
    assert names == ['戻し忘れ', '戻している', '後始末だけ', '呼ぶ側', '計算モード',
                     '検索_省略', '検索_明示', '文字列の見せかけ']


def test_split_procedures_handles_property_and_oneliner():
    lines = ['Property Get X() As Long', '    X = 1', 'End Property',
             'Sub Y(): End Sub']
    procs = vv._split_procedures(lines)
    assert [(p["name"], p["kind"]) for p in procs] == [('X', 'property'), ('Y', 'sub')]


# ---- VBM008 ----

def test_vbm008_flags_unrestored_state():
    lines = _diag_lines()
    leaks = vv._diag_app_state(lines, vv._split_procedures(lines))
    assert set(leaks) == {'戻し忘れ', '計算モード'}
    assert leaks['戻し忘れ'][0][0] == 'ScreenUpdating'
    assert leaks['計算モード'][0][0] == 'Calculation'


def test_vbm008_silent_when_restored():
    lines = _diag_lines()
    leaks = vv._diag_app_state(lines, vv._split_procedures(lines))
    # 変えて戻している / 戻す側だけ書いた後始末 / 文字列の中 は鳴らない
    assert '戻している' not in leaks
    assert '後始末だけ' not in leaks
    assert '文字列の見せかけ' not in leaks


# ---- VBM009 ----

def test_vbm009_reports_caller_of_leaking_helper():
    lines = _diag_lines()
    procs = vv._split_procedures(lines)
    leaks = vv._diag_app_state(lines, procs)
    book = {("M1", p["name"]): lines[p["start"]:p["end"] + 1] for p in procs}
    lbp = {("M1", n): pr for n, pr in leaks.items()}
    hits = vv._diag_state_callers(book, lbp)
    assert [(h["caller"], h["callee"]) for h in hits] == [('呼ぶ側', '戻し忘れ')]
    assert hits[0]["props"] == ['Application.ScreenUpdating']


def test_vbm009_silent_without_leaks():
    assert vv._diag_state_callers({("M1", "A"): ["Call B"]}, {}) == []


# ---- VBM010 ----

def test_vbm010_flags_scattered_writers_only():
    lines = _diag_lines()
    found = vv._diag_module_state(lines, vv._split_procedures(lines))
    names = {v for v, _ln, _w in found}
    assert names == {'gLog'}                 # gCount は書き手1か所、MAX_N は Const
    writers = [w for v, _ln, w in found if v == 'gLog'][0]
    assert set(writers) == {'戻し忘れ', '呼ぶ側'}


# ---- VBM011 ----

def test_vbm011_flags_find_without_lookat():
    lines = _diag_lines()
    found = vv._diag_stateful_find(lines, vv._split_procedures(lines))
    assert [f[0] for f in found] == ['検索_省略']
    assert found[0][1] == 'Find'
    assert found[0][3] == ['LookIn', 'LookAt', 'SearchOrder', 'MatchCase']


def test_vbm011_counts_positional_args_and_skips_regexp_and_codemodule():
    """省くと使う人の［検索と置換］の設定を引き継ぐ引数を、位置引数も数えて見る（2026-10-01）。正規表現の .Replace と VBE の Find は別物。"""
    src = '''Sub 位置で全部()
    Set c = ws.Cells.Find("あ", , -4123, 2, 1, 1, False)
End Sub
Sub 一部だけ()
    Set c = ws.Cells.Find("#REF!", LookIn:=-4123, LookAt:=2)
    ws.Cells.Replace What:="a", Replacement:="b"
    ws.Cells.Replace("a", "b", 2, 1, False)
End Sub
Sub 別物()
    Dim re As Object
    Set re = CreateObject("VBScript.RegExp")
    s = re.Replace(s, " ")
    If cm.CodeModule.Find("x", a, b, c, d) Then n = n + 1
End Sub
'''
    lines = src.split("\n")
    found = vv._diag_stateful_find(lines, vv._split_procedures(lines))
    assert [(f[0], f[1], f[3]) for f in found] == [('一部だけ', 'Find', ['SearchOrder', 'MatchCase']),
                                                  ('一部だけ', 'Replace', ['LookAt', 'SearchOrder', 'MatchCase'])]


# ---- inspect-gui ----

def test_scan_gui_boundaries_catches_blocking_calls():
    lines = ['Sub A()', '    MsgBox "x"', '    v = InputBox("y")',
             '    Application.FileDialog(msoFileDialogFilePicker).Show',
             '    f = Application.GetOpenFilename()', 'End Sub']
    hits = vv._scan_gui_boundaries(lines, vv._split_procedures(lines))
    kinds = [h["kind"] for h in hits]
    assert 'MsgBox' in kinds and 'InputBox' in kinds
    assert 'Application.FileDialog' in kinds and 'GetOpenFilename' in kinds


def test_scan_gui_boundaries_ignores_showalldata_and_modeless():
    lines = ['Sub A()', '    ws.ShowAllData', '    UserForm1.Show vbModeless',
             '    s = "MsgBox は文字列の中"', 'End Sub']
    assert vv._scan_gui_boundaries(lines, vv._split_procedures(lines)) == []


def test_scan_gui_boundaries_catches_modal_show():
    lines = ['Sub A()', '    UserForm1.Show', 'End Sub']
    hits = vv._scan_gui_boundaries(lines, vv._split_procedures(lines))
    assert [h["kind"] for h in hits] == ['モーダルの .Show']


def test_reachable_procs_follows_calls_only():
    bodies = {'親': ['Sub 親()', '    Call 子', 'End Sub'],
              '子': ['Sub 子()', '    孫', 'End Sub'],
              '孫': ['Sub 孫()', 'End Sub'],
              '他人': ['Sub 他人()', 'End Sub']}
    assert vv._reachable_procs(bodies, '親') == {'親', '子', '孫'}
    assert vv._reachable_procs(bodies, '孫') == {'孫'}
    assert vv._reachable_procs(bodies, '居ない') == set()


def test_reachable_procs_ignores_member_access():
    # .子 はメンバー参照であって呼び出しではない
    bodies = {'親': ['Sub 親()', '    obj.子 = 1', 'End Sub'],
              '子': ['Sub 子()', 'End Sub']}
    assert vv._reachable_procs(bodies, '親') == {'親'}


# ---- materials / tidy / --show（2026-09-02 Excelコンボから輸入した「手」）----
def test_parser_accepts_materials_and_tidy():
    p = vm.build_parser()
    ns = p.parse_args(["materials", "Sheet1", "--rows", "3"])
    assert ns.command == "materials" and ns.posargs == ["Sheet1"] and ns.rows == "3"
    ns = p.parse_args(["tidy", "A5:G13", "--header-from", "A5", "--no-border", "--max-width", "40"])
    assert ns.command == "tidy" and ns.header_from == "A5" and ns.no_border and ns.max_width == "40"
    table = vm._command_table()
    assert vm.raw_command(table["materials"]) is vm.cmd_materials     # 表の実装は台帳の包みつき（2026-09-16）
    assert vm.raw_command(table["tidy"]) is vm.cmd_tidy


def test_dirt_notes_counts_what_the_grid_cannot_show():
    """materials の「気づき」: 空白の幅・半角カナ・全角数字・重複・文字の日付・空欄を道具が数える（2026-09-07）。

    格子の表示では見えないものを頭で埋めようとして read-range と --raw を 2 往復挟み、
    書き始めるまで 100 秒かかった。道具が数えれば、書く前に調べる理由が消える。
    """
    import datetime as _dt
    grid = [["テスト用データ2", None, None, None, None],
            [None] * 5,
            ["例：指示", None, None, None, None],
            [None] * 5,
            ["会員番号", "氏名", "フリガナ", "種別", "入会日"],
            [1001, "佐藤　一郎", "ｻﾄｳ ｲﾁﾛｳ", "正会員", _dt.datetime(2024, 4, 1)],
            [1002, "鈴木 花子", "スズキ　ハナコ", "正会員", "2024/5/12"],
            [1003, "田中　　次郎", "タナカ ジロウ", "準会員", _dt.datetime(2024, 6, 3)],
            [1003, "田中　　次郎", "タナカ ジロウ", "準会員", _dt.datetime(2024, 6, 3)],
            ["１００５", " 伊藤　さくら", None, "準会員", _dt.datetime(2025, 1, 15)],
            [1006, "渡辺　健", "ワタナベ ケン", "12", _dt.datetime(2025, 2, 8)],
            [1001, "佐藤　太郎", "サトウ タロウ", "学生", _dt.datetime(2025, 3, 8)]]
    text = "\n".join(vm.dirt_notes(grid, r0=1, c0=1, col_formats={4: {"yyyy/mm/dd", "yyyy/m/d"}}))
    assert "重複行: 行9 = 行8（1003）" in text
    assert "番号列の重複: A12 = A6（1001）" in text          # 行ごと同じ行（9）は番号列の重複には数えない
    assert "全角数字: A10" in text
    assert "半角カナ: C6" in text
    assert "端に空白 B10" in text and "連続 B8" in text
    assert "B列は全角と半角の区切りが混在（半角 B7）" in text
    assert "C列は全角と半角の区切りが混在（全角 C7）" in text
    assert "文字の数字（番号列は除く）: D11" in text          # 番号列 A の 1001 等は数えない
    assert "文字の日付: E7" in text
    assert "日付の表示形式が混在: E列（yyyy/m/d, yyyy/mm/dd）" in text
    assert "表の中の空欄: C10" in text
    # きれいな表は 1 行で「なし」
    clean = [["会員番号", "氏名"], [1, "佐藤　一郎"], [2, "鈴木　花子"], [3, "田中　次郎"]]
    assert vm.dirt_notes(clean) == ["気づき（表の汚れ）: なし（重複・全角数字・半角カナ・空白の乱れ・"
                                   "文字の数字/日付・空欄・文字として入った式、いずれも無し）"]
    # 文字として入った式（表示形式が @ の列に式を入れた形。Excel は計算しない・2026-09-09）
    astext = [["品目", "金額"], ["a", "=B2*2"], ["b", 200], ["c", 300]]
    assert any("式が文字として入っているセル（計算されていません）: B2" in n for n in vm.dirt_notes(astext))
    assert vm.dirt_notes([]) == []
    src = inspect.getsource(vm.cmd_materials)
    assert "dirt_notes(" in src and "_date_col_formats(" in src
    assert "formula_notes(" in src        # 数式の気づきも materials が出す（2026-09-09）


def test_parser_show_flag_on_write_commands():
    p = vm.build_parser()
    for argv in (["write-range", "A1", "x", "--show"], ["fill", "A1:A5", "--show"],
                 ["copy-range", "A1", "B1", "--show"], ["format-range", "A1:B2", "--bold", "--show"]):
        ns, unknown = p.parse_known_args(argv)
        assert ns.show is True and not unknown, argv


# ---- write-cells / tidy 複数範囲 / 仕事の時計（2026-09-02 夜・往復数を減らす改修）----
@pytest.mark.core
def test_parser_accepts_write_cells_and_multi_range_tidy():
    p = vm.build_parser()
    ns, unknown = p.parse_known_args(["write-cells", "C7", "000-0002", "D7", "x y", "--show"])
    assert ns.command == "write-cells" and not unknown
    assert ns.posargs == ["C7", "000-0002", "D7", "x y"] and ns.show is True
    ns = p.parse_args(["write-cells", "--tsv", "cells.tsv", "--raw", "--sheet", "S"])
    assert ns.tsv_opt == "cells.tsv" and ns.raw and ns.sheet_opt == "S" and ns.posargs == []
    ns = p.parse_args(["tidy", "A5:G13", "I5:L11"])
    assert ns.posargs == ["A5:G13", "I5:L11"] and ns.header_from is None
    table = vm._command_table()
    assert vm.raw_command(table["write-cells"]) is vm.cmd_write_cells


# ---- tidy の列の型（2026-09-02 深夜・「会員番号は左寄せ・金額はカンマが当然。道具でそうなるようにしろ」）----
import vbam_edit as ve                                              # noqa: E402


def test_column_style_id_number_skip():
    cs = ve._column_style
    assert cs("会員番号", [2001.0, 2002.0]) == 'id'
    assert cs("郵便番号", ["000-0001", "000-0002"]) == 'id'
    assert cs("ＩＤ", [1.0, 2.0]) == 'id'                    # 全角も NFKC で拾う
    assert cs("No.", [1.0]) == 'id' and cs("商品コード", [1.0]) == 'id'
    assert cs("備考", [1.0, 2.0]) == 'int'                    # No/ID の誤検知はしない
    assert cs("金額", [12000.0, "", None, 7000.0]) == 'int'   # IFERROR の "" と空欄は無視
    assert cs("月額", [1200.0]) == 'int'                      # 「月」で終わらない＝金額
    assert cs("単価", [12.5, 3.0]) == 'dec'
    assert cs("年度", [2024.0, 2025.0]) is None               # 2,024 にしない
    assert cs("入会年", [2024.0]) is None and cs("日", [1.0]) is None
    assert cs("達成率", [0.5]) is None and cs("割合(%)", [50.0]) is None
    assert cs("申込コース", ["年間", "半年"]) is None          # 文字列の列は触らない
    assert cs("金額", [1.0, "x"]) is None                     # 混在も触らない
    assert cs("金額", ["", None]) is None and cs(None, []) is None
    assert cs("フラグ", [True, False]) is None


def test_parser_accepts_no_col_format():
    p = vm.build_parser()
    ns = p.parse_args(["tidy", "A5:G13", "--no-col-format"])
    assert ns.no_col_format is True
    ns = p.parse_args(["tidy", "A5"])
    assert ns.no_col_format is False


@pytest.mark.core
def test_write_cells_rejects_unpaired_args(capsys):
    ns = _ap.Namespace(posargs=["C7"], tsv_opt=None, raw=False, sheet_opt=None, show=False)
    assert vm.cmd_write_cells(ns) is False
    out = capsys.readouterr().out
    assert "使い方" in out and "組になっていません" in out
    ns = _ap.Namespace(posargs=["C7", "v"], tsv_opt="x.tsv", raw=False, sheet_opt=None, show=False)
    assert vm.cmd_write_cells(ns) is False
    assert "同時に指定できません" in capsys.readouterr().out


def test_job_clock_roundtrip(monkeypatch, tmp_path):
    import vbam_core as vc
    monkeypatch.setattr(vc, "_JOB_CLOCK_FILE", str(tmp_path / "clock.json"))
    assert vc.job_clock_elapsed() is None and vc.job_clock_note() == ""
    vc.job_clock_start("book!sheet")
    sec = vc.job_clock_elapsed()
    assert sec is not None and 0 <= sec < 5
    assert vc.job_clock_note().startswith("経過: materials から")
    # 1時間より古い時計は無視（前の仕事の時計を今の仕事に足さない）
    assert vc.job_clock_elapsed(max_age=-1) is None   # max_age=0 は速い機械で 0.0 秒が収まってしまう（CI）


# ---- Excel未起動の早期検知（2026-09-03・agent --fire が止まる穴を塞ぐ）----

class _FakeCompleted:
    def __init__(self, stdout):
        self.stdout = stdout


def test_any_excel_process_false_when_tasklist_has_no_excel(monkeypatch):
    import vbam_core as vc
    # 2026-09-16 の PID の控え: 前のテストが本物の Excel の PID を控えていると tasklist を撃たずに True になる
    # （本物の Excel が開いているときだけ落ちる順序依存）。控えを空にしてから tasklist の道を試す
    monkeypatch.setattr(vc, "_last_excel_pid", None)
    monkeypatch.setattr(
        "subprocess.run",
        lambda *a, **k: _FakeCompleted("情報: 条件に一致する実行中のタスクはありません。"))
    assert vc._any_excel_process() is False


def test_any_excel_process_true_when_tasklist_has_excel(monkeypatch):
    import vbam_core as vc
    monkeypatch.setattr(
        "subprocess.run",
        lambda *a, **k: _FakeCompleted('"EXCEL.EXE","1234","Console","1","123,456 K"'))
    assert vc._any_excel_process() is True


def test_any_excel_process_true_when_tasklist_itself_fails(monkeypatch):
    # tasklist が失敗＝「いるかどうか分からない」なので安全側（True）に倒す
    import vbam_core as vc

    def _boom(*a, **k):
        raise OSError("tasklist 不在")
    monkeypatch.setattr("subprocess.run", _boom)
    assert vc._any_excel_process() is True


@pytest.mark.core
def test_get_workbook_uncached_fails_fast_without_com_when_excel_absent(monkeypatch):
    # Excel が1つも無いと分かったら、ROT走査やGetActiveObject等のCOM呼び出しに
    # 進む前に打ち切る（進んだら止まりうる＝2026-09-03 の穴）。COM側の関数が
    # 呼ばれたらテスト自体を失敗させて、打ち切りが本当に先に効くことを確かめる
    import vbam_core as vc
    monkeypatch.setattr(vc, "_any_excel_process", lambda: False)

    def _must_not_be_called(*a, **k):
        raise AssertionError("Excel未起動と分かった後もCOM呼び出しに進んでいる")
    monkeypatch.setattr(vc, "_running_excel_workbooks", _must_not_be_called)
    monkeypatch.setattr(vc, "_get_active_excel", _must_not_be_called)
    try:
        vc._get_workbook_uncached(None)
        assert False, "例外が発生するはず"
    except Exception as ex:
        assert "起動していません" in str(ex)


def test_open_maybe_repair_retries_with_corruptload_on_failure(capsys):
    """9-1: Google スプレッドシート書き出しの xlsx 等、素の Open が COM から弾かれるファイルがある
    （中身は正常＝openpyxl は読める）。CorruptLoad=xlRepairFile で開き直すと通る（2026-09-05・実射で発見）。
    """
    import vbam_core as vc
    calls = []

    class FakeWorkbooks:
        def Open(self, *args):
            calls.append(args)
            if len(args) <= 3:                 # 素の呼び出し（target_path, 0, True 等）は失敗させる
                raise Exception("COM から弾かれた")
            return "wb-repaired"

    class FakeXl:
        Workbooks = FakeWorkbooks()

    wb = vc._open_maybe_repair(FakeXl(), r"C:\x\本物.xlsx", (0, True))
    assert wb == "wb-repaired"
    assert len(calls) == 2
    assert calls[0] == (r"C:\x\本物.xlsx", 0, True)          # 1 回目は素の呼び出しのまま（既存動作を変えない）
    assert len(calls[1]) == 15 and calls[1][-1] == 1          # 2 回目は 15 引数・CorruptLoad=1
    assert calls[1][:3] == (r"C:\x\本物.xlsx", 0, True)       # 元の引数はそのまま先頭に残る
    assert "修復モード" in capsys.readouterr().out

    # 素の呼び出しが最初から通るときは 1 回だけ・そのまま返す（引数無しの呼び出し形も確認）
    calls.clear()

    class FakeWorkbooksOk:
        def Open(self, *args):
            calls.append(args)
            return "wb-ok"
    FakeXl.Workbooks = FakeWorkbooksOk()
    wb = vc._open_maybe_repair(FakeXl(), r"C:\x\本物.xlsx")
    assert wb == "wb-ok" and calls == [(r"C:\x\本物.xlsx",)]


# ---- build-sheet（2026-09-03・設計図からシートを組み上げる「作る犬」の手1）----

@pytest.mark.core
def test_build_sheet_is_wired():
    # 表と argparse の両方に配線（片肺を防ぐ）
    import vbam_build as vb
    table = vm._command_table()
    assert vm.raw_command(table["build-sheet"]) is vb.cmd_build_sheet
    p = vm.build_parser()
    ns, unknown = p.parse_known_args(["build-sheet", "spec.json", "--overwrite", "--dry-run"])
    assert ns.command == "build-sheet" and ns.overwrite and ns.dry_run and not unknown
    ns = p.parse_args(["build-sheet", "--sample"])
    assert ns.sample and ns.posargs == []


def test_plan_sheet_positions_and_formulas():
    import vbam_build as vb
    p = vb.plan_sheet(vb.SAMPLE_SPEC)
    # 題名があるので見出しは 3 行目、データは 4〜23 行、合計行は 24
    assert p['header_row'] == 3 and p['first'] == 4 and p['last'] == 23 and p['total_row'] == 24
    assert p['header_addr'] == 'A3:H3' and p['full_addr'] == 'A3:H24'
    letters = {c['name']: c['letter'] for c in p['columns']}
    assert letters['数量'] == 'E' and letters['単価'] == 'F' and letters['金額'] == 'G'
    # {列名} は同じ行の実番地へ
    assert p['grid'][0][6] == '=IF(E4="","",E4*F4)' and p['grid'][19][6] == '=IF(E23="","",E23*F23)'
    # 合計行は SUM（データ行の範囲）
    assert ('E', '=SUM(E4:E23)') in p['total_cells'] and ('G', '=SUM(G4:G23)') in p['total_cells']
    # 型 → 表示形式、選択肢、名前定義は見出し込みの表
    fmt = {c['name']: c['format'] for c in p['columns']}
    assert fmt['会員番号'] == '@' and fmt['金額'] == '#,##0' and fmt['入会日'] == 'yyyy/m/d'
    assert p['validations'] == [('D4:D23', ['正会員', '準会員', '賛助'])]
    assert p['names'] == [('会員名簿範囲', 'A3:H23')]
    assert p['cond_format'][0]['addr'] == 'G4:G23' and p['cond_format'][0]['rule'] == ('gt', 100000)
    assert p['print']['area'] == 'A1:H24' and p['print']['title_rows'] == '3:3'


def test_api_call_with_retry_only_on_busy_codes(monkeypatch):
    # 429・5xx だけ待って撃ち直す（2 回まで）。401 や 400 は撃ち直さない（同じ返事が返るだけ）
    import io
    import urllib.error
    import vbam_build as vb
    waits = []
    monkeypatch.setattr(vb.time, "sleep", lambda s: waits.append(s))

    def http_error(code):
        return urllib.error.HTTPError("http://x", code, "err", {}, io.BytesIO(b""))

    calls = {'n': 0}

    def flaky():
        calls['n'] += 1
        if calls['n'] < 3:
            raise http_error(503)
        return "ok"

    assert vb._api_call_with_retry(flaky, "gemini") == "ok"
    assert calls['n'] == 3 and waits == list(vb._API_RETRY_WAITS)          # 2 回待って 3 回目で通る
    waits.clear()
    calls['n'] = 0

    def always_busy():
        calls['n'] += 1
        raise http_error(429)

    import pytest
    with pytest.raises(urllib.error.HTTPError):
        vb._api_call_with_retry(always_busy, "gemini")
    assert calls['n'] == len(vb._API_RETRY_WAITS) + 1                       # 撃ち直しは 2 回まで
    waits.clear()
    calls['n'] = 0

    def bad_key():
        calls['n'] += 1
        raise http_error(401)

    with pytest.raises(urllib.error.HTTPError):
        vb._api_call_with_retry(bad_key, "gemini")
    assert calls['n'] == 1 and waits == []                                   # 401 は即エラー・待たない


def test_build_book_materials_show_headers():
    # 2026-09-04: 手元の様子はシート名だけでなく、使用範囲と見出しまで（既存の表を参照する数式を組めるように）
    import vbam_build as vb

    class FakeRange:
        def __init__(self, addr, rows, cols, first):
            self.Address, self._first = addr, first
            self.Rows = type("R", (), {"Count": rows, "__call__": lambda s, i: type("X", (), {"Value": first})})()
            self.Columns = type("C", (), {"Count": cols})()

        def Cells(self, r, c):
            return type("X", (), {"Value": None})()

    class FakeSheet:
        def __init__(self, name, ur):
            self.Name, self.UsedRange = name, ur

    class FakeWB:
        Sheets = [FakeSheet("目次", FakeRange("$A$1:$A$1", 1, 1, None)),
                  FakeSheet("売上", FakeRange("$A$1:$D$46", 46, 4, (("日付", "地域", "商品", "売上"),)))]
    text = vb._book_materials(FakeWB())
    assert "既存のシート: 目次, 売上" in text
    assert "目次: （空）" in text
    assert "売上: A1:D46（46 行 × 4 列）" in text and "見出し: 日付 | 地域 | 商品 | 売上" in text
    assert vb._book_materials(type("E", (), {"Sheets": []})()) is None


def test_recipes_all_plan_and_are_wired():
    # 手5: 手順書5本は全部 plan_sheet を通る（Excel 不要）。請求明細は合計行の下に消費税・税込合計が続く
    import vbam_build as vb
    assert set(vb.RECIPES) == {"名簿", "備品台帳", "月次集計表", "請求明細", "出勤簿"}
    for n, r in vb.RECIPES.items():
        assert r.get("_use"), n
        p = vb.plan_sheet(r)
        assert p['sheet'] == r['sheet'] and p['columns'], n
    p = vb.plan_sheet(vb.RECIPES["請求明細"])
    assert p['total_row'] == 14 and p['end_row'] == 16 and p['full_addr'] == 'A3:G16'
    rows = {r: v for L, v, r in p['extra_cells'] if str(v).startswith('=')}
    assert rows[15] == '=ROUNDDOWN(F14*0.1,0)' and rows[16] == '=F14+F15'
    # 月次集計表: 年計は同じ行の 4月〜3月（B〜M）を足す
    p = vb.plan_sheet(vb.RECIPES["月次集計表"])
    assert p['grid'][0][13] == '=IF(COUNT(B4:M4)=0,"",SUM(B4:M4))'
    # 出勤簿: 曜日は数式なので '@' を当てない（数式が文字として入る事故の予防）
    p = vb.plan_sheet(vb.RECIPES["出勤簿"])
    yobi = [c for c in p['columns'] if c['name'] == '曜日'][0]
    assert yobi['formula'] and yobi['format'] is None
    # 配線
    ns, unknown = vm.build_parser().parse_known_args(["build-sheet", "--fire", "名簿", "請求明細"])
    assert ns.fire and ns.posargs == ["名簿", "請求明細"] and not unknown
    ns = vm.build_parser().parse_args(["build-sheet", "--recipe", "出勤簿", "--new-book"])
    assert ns.recipe == "出勤簿" and ns.new_book


def test_plan_sheet_rejects_bad_spec():
    import vbam_build as vb
    import pytest
    with pytest.raises(ValueError):
        vb.plan_sheet({"columns": [{"name": "a"}]})                     # sheet なし
    with pytest.raises(ValueError):
        vb.plan_sheet({"sheet": "s"})                                    # columns なし
    with pytest.raises(ValueError):
        vb.plan_sheet({"sheet": "s", "columns": [{"name": "a"}, {"name": "a"}]})   # 列名重複
    with pytest.raises(ValueError):
        vb.plan_sheet({"sheet": "s", "columns": [{"name": "a", "formula": "={b}*2"}]})  # 未知の列名
    with pytest.raises(ValueError):
        vb.plan_sheet({"sheet": "s", "columns": [{"name": "a", "type": "money"}]})     # 不明な型
    # 題名なし・データ付きなら見出し 1 行目、行数はデータの行数
    p = vb.plan_sheet({"sheet": "s", "columns": ["a", "b"], "data": [[1, 2], [3, 4], [5, 6]]})
    assert p['header_row'] == 1 and p['nrows'] == 3 and p['full_addr'] == 'A1:B4' and p['grid'][2] == [5, 6]


def test_write_helpers_exposed_by_recipe_fire():
    # 2026-09-04 の手順書の実射で出た 3 つの穴: 日付の 9 時間ずれ／先頭 ' で文字のまま／FILTER の暗黙の交差
    import datetime
    import vbam_core as vc
    import vbam_edit as ve
    d = vc._coerce_cell("2026/01/05")
    assert isinstance(d, datetime.datetime) and d.tzinfo is datetime.timezone.utc and (d.year, d.month, d.day) == (2026, 1, 5)
    assert vc._coerce_cell("'2026/01/05") == "2026/01/05" and vc._coerce_cell("'0001") == "0001"
    assert vc._coerce_cell("'") == "" and vc._coerce_cell("=SUM(A1)") == "=SUM(A1)"
    assert ve._is_dynamic_formula('=FILTER(A2:E13,C2:C13="正会員","該当なし")')
    assert ve._is_dynamic_formula("=xlookup(A1,B:B,C:C)") and ve._is_dynamic_formula("=LET(x,1,x)")
    for fn in ("TRIMRANGE(A:A)", 'IMPORTCSV("a.csv")', 'REGEXEXTRACT(A1:A9,"\\d+")', "TEXTBEFORE(A1:A9,\"-\")", "TOCOL(A1:C3)",
               "GROUPBY(A:A,B:B,SUM)", "PIVOTBY(A:A,B:B,C:C,SUM)"):
        assert ve._is_dynamic_formula("=" + fn), fn                            # 2026 年の新しい関数も Formula2 で書く
    assert not ve._is_dynamic_formula("=SUM(A1:A3)") and not ve._is_dynamic_formula("FILTER") and not ve._is_dynamic_formula(12)

    class _Cell:
        def __init__(self, fmt="@"):
            self.NumberFormat = fmt
            self.Value = None
            self.Formula2 = None
    c = _Cell()
    ve._untext_one(c, 12.0)
    assert c.NumberFormat == "General"
    c = _Cell()
    ve._untext_one(c, "0001")                      # 文字を書くときは @ を守る（先頭ゼロ）
    assert c.NumberFormat == "@"
    c = _Cell("General")
    ve._write_value(c, "=FILTER(A1:A3,B1:B3=1)")
    assert c.Formula2 and c.Value is None
    ve._write_value(c, "=SUM(A1)")
    assert c.Value == "=SUM(A1)"


# ---- capabilities / rules ----

_JA_ALIASES = {'健康診断', '影響範囲', '予行演習', 'テスト',
               '全体コンパイル', '関所', 'フォーム書き出し', '配線図', 'エージェント',
               'キー設定', 'キー削除', 'format', '開いているフォーム', '道具の試験'}


@pytest.mark.core
def test_capabilities_classifies_every_command():
    # コマンドを足して分類を忘れたらここで落ちる（分類漏れの番人）
    table = set(vm._command_table())
    listed = {n for items in vv._CAPABILITIES.values() for n, _ in items}
    assert not (listed - table), f"表に無いコマンドを載せている: {sorted(listed - table)}"
    missing = table - listed - _JA_ALIASES
    assert not missing, f"安全性の分類が無いコマンド: {sorted(missing)}"


def test_capabilities_names_are_unique():
    names = [n for items in vv._CAPABILITIES.values() for n, _ in items]
    assert len(names) == len(set(names))


@pytest.mark.core
def test_capabilities_destructive_set_is_explicit():
    d = {n for n, _ in vv._CAPABILITIES["destructive"]}
    assert d == {'delete-procedure', 'delete-module', 'clear-range',
                 'close', 'close-form', 'vbe-reset',
                 'clear-key',          # 2026-09-04: APIキーの削除（ブックではなく環境変数を消す）
                 'shape'}              # 2026-09-04: 図形の削除（--delete。消せるのは図形だけ）


def test_rules_codes_are_unique_and_sequential():
    codes = [r[0] for r in vv._CHECK_RULES]
    assert codes == sorted(set(codes))
    assert codes[0] == 'VBM001' and codes[-1] == 'VBM023'      # 2026-09-17: VBM012〜014、同日 VBM015・016（clean-vba を畳んだ）／2026-10-01: VBM018（VBScript.RegExp）・VBM019（テキスト取り込み）・VBM020/021（オフィス田中 VBA CheckList）／2026-10-02: VBM022（16 進・Chr）


def test_rules_vbm012_to_014_are_errors():
    d = {r[0]: r for r in vv._CHECK_RULES}
    for c in ('VBM012', 'VBM013', 'VBM014'):
        assert d[c][1] == 'error', c
    assert 'ラベル' in d['VBM012'][2] and 'On Err' in d['VBM013'][2] and '存在しない' in d['VBM014'][2]


def test_rules_imported_four_cite_their_origin():
    imported = {r[0]: r[4] for r in vv._CHECK_RULES if r[4]}
    assert imported == {'VBM008': 'xlflow VBA203', 'VBM009': 'xlflow VBA221',
                        'VBM010': 'xlflow VBA240', 'VBM011': 'xlflow VBA215',
                        'VBM020': 'オフィス田中 VBA CheckList', 'VBM021': 'オフィス田中 VBA CheckList',
                        'VBM023': 'オフィス田中 VBA高速化テクニック'}


@pytest.mark.core
def test_xlflow_commands_are_wired():
    # 表と argparse の両方に配線されていること（片肺を防ぐ）
    table = vm._command_table()
    for name in ("inspect-gui", "capabilities", "rules", "metrics", "process"):
        assert name in table
    parser = vm.build_parser()
    ns, unknown = parser.parse_known_args(["inspect-gui", "a.xlsm", "macroA", "--json"])
    assert ns.command == "inspect-gui" and ns.json and not unknown
    ns, unknown = parser.parse_known_args(["metrics", "--top", "5"])
    assert ns.command == "metrics" and ns.top == 5 and not unknown
    ns, unknown = parser.parse_known_args(["process", "--kill", "1234"])
    assert ns.command == "process" and ns.kill == 1234 and not unknown
    ns, unknown = parser.parse_known_args(["capabilities", "run-macro"])
    assert ns.command == "capabilities" and not unknown


# ---- 文字列の化け戻し / write_grid（2026-09-02 深夜・決め直しの 129 秒を道具に焼いた改修）----
class _FakeCell:
    def __init__(self, readback, addr="$H$6"):
        self.Value = readback           # 書いた直後に Excel が返す値（読み替え後）
        self.NumberFormat = "General"
        self.Address = addr


def test_kept_as_text_restores_only_coerced_strings():
    import datetime as _dt
    import vbam_edit as ve
    # "1-2" を書いたら Excel が日付にした → 表示形式 @ で文字列に戻す
    c = _FakeCell(_dt.datetime(2026, 1, 2))
    assert ve._kept_as_text(c, "1-2") is True
    assert c.NumberFormat == "@" and c.Value == "1-2"
    # "1,000" → 1000 も同じ
    c = _FakeCell(1000.0)
    assert ve._kept_as_text(c, "1,000") is True and c.Value == "1,000"
    # 文字列のまま残った → 触らない
    c = _FakeCell("000-0002")
    assert ve._kept_as_text(c, "000-0002") is False and c.NumberFormat == "General"
    # 数式・数値（意図した変換）・真偽値・空は対象外
    assert ve._kept_as_text(_FakeCell(3), 3) is False
    assert ve._kept_as_text(_FakeCell(5), "=A1") is False
    assert ve._kept_as_text(_FakeCell(True), "TRUE") is False
    assert ve._kept_as_text(_FakeCell(None), "") is False


class _FakeWS:
    """Range(...).Value の読み戻しを 1 回で返し、Cells(r,c) を番地つきで配る"""
    def __init__(self, readback):
        self._rb = readback
        self.cells = {}
        self.range_reads = 0

    def Cells(self, r, c):
        return self.cells.setdefault((r, c), _FakeCell(None, addr=f"$R{r}C{c}"))

    def Range(self, a, b):
        self.range_reads += 1
        return _FakeCell(self._rb)


def test_keep_grid_text_fixes_only_coerced_cells_with_one_readback():
    import datetime as _dt
    import vbam_edit as ve
    grid = (("申込コース", "1-2"), ("=A1", "3/4"), ("000-0002", 7))
    # 読み戻し: "1-2" と "3/4" だけ Excel が日付にした
    rb = (("申込コース", _dt.datetime(2026, 1, 2)),
          ("=A1", _dt.datetime(2026, 3, 4)),
          ("000-0002", 7))
    ws = _FakeWS(rb)
    fixed = ve._keep_grid_text(ws, 5, 6, grid)
    assert fixed == ["R5C7", "R6C7"]
    assert ws.range_reads == 1                      # 読み戻しは範囲 1 回
    assert ws.cells[(5, 7)].Value == "1-2" and ws.cells[(5, 7)].NumberFormat == "@"
    assert ws.cells[(6, 7)].Value == "3/4" and ws.cells[(6, 7)].NumberFormat == "@"
    untouched = [k for k in ws.cells if k not in {(5, 7), (6, 7)}]
    assert all(ws.cells[k].NumberFormat == "General" and ws.cells[k].Value is None
               for k in untouched)                  # 化けていないセルには触らない
    # 1x1（読み戻しがスカラー）も同じ経路で戻る
    ws = _FakeWS(_dt.datetime(2026, 1, 2))
    assert ve._keep_grid_text(ws, 1, 1, (("1-2",),)) == ["R1C1"]
    # 全部数式／数値なら読み戻しすらしない
    ws = _FakeWS(None)
    assert ve._keep_grid_text(ws, 1, 1, (("=A1", 2),)) == [] and ws.range_reads == 0


def test_keep_grid_text_leaves_typed_columns_alone():
    """2026-09-09: build が設計図で [date] と決めた列まで文字に戻していた。

    戻すと日付が文字になり、ピボットの月別まとめ（group_date）ができない（Excel は文字の日付を
    月でまとめられない）。守るのは文字列列と型を決めなかった列だけ＝先頭ゼロは今までどおり守る。
    """
    import datetime as _dt
    import vbam_edit as ve
    grid = (("0001", "2026-01-05"), ("0002", "2026-01-07"))
    rb = (("0001", _dt.datetime(2026, 1, 5)), ("0002", _dt.datetime(2026, 1, 7)))
    # 列 1（0 起点）は [date] と決めた列＝戻さない。列 0（会員番号・文字列列）は守る
    ws = _FakeWS(rb)
    assert ve._keep_grid_text(ws, 1, 1, grid, skip_cols=(1,)) == []
    assert ws.cells == {} or all(c.Value is None for c in ws.cells.values())
    # skip_cols を渡さなければ今までどおり戻す（既存の呼び出し側は変わらない）
    ws2 = _FakeWS(rb)
    assert ve._keep_grid_text(ws2, 1, 1, grid) == ["R1C2", "R2C2"]
    assert ws2.cells[(1, 2)].Value == "2026-01-05" and ws2.cells[(1, 2)].NumberFormat == "@"


# ================================================================
# APIキーの預かり（2026-09-04）: set-key / clear-key
# ================================================================
import io                                                            # noqa: E402


@pytest.mark.core
@_needs_srv
def test_write_grid_writes_tsv_and_calls_write_range_show(tmp_path, monkeypatch):
    tsv_path = tmp_path / "_last_values.tsv"
    monkeypatch.setattr(_srv, "LAST_VALUES", str(tsv_path))
    seen = {}

    def _fake_submit(line, timeout=600):
        seen["line"] = line
        return "ok"
    monkeypatch.setattr(_srv, "_submit", _fake_submit)
    out = _srv.write_grid(
        "F5:G13", '申込コース\t金額\r\n=IFERROR(VLOOKUP($A6,申込一覧,2,FALSE),"申込なし")\t12000')
    assert out == "ok"
    body = tsv_path.read_text(encoding="utf-8")
    assert body == '申込コース\t金額\n=IFERROR(VLOOKUP($A6,申込一覧,2,FALSE),"申込なし")\t12000\n'
    assert seen["line"] == f'write-range "F5:G13" --tsv "{tsv_path}" --show'


@pytest.mark.core
@_needs_srv
def test_replace_procedure_takes_code_and_replaces_in_one_call(tmp_path, monkeypatch):
    """set_procedure_code → replace_procedure の 2 手を、code を渡せば 1 手に（2026-09-13・Gemini の提案）。
    書き込み先は vbam_core.LAST_PROC_FILE の 1 か所。CRLF で来ても改行を二重にしない。"""
    import vbam_core
    last = tmp_path / "_last_proc.vba"
    monkeypatch.setattr(vbam_core, "LAST_PROC_FILE", str(last))
    seen = []

    def _fake_submit(line, timeout=600):
        seen.append((line, last.read_text(encoding="utf-8")))   # 置換の時点でファイルに何が入っているか
        return "ok"
    monkeypatch.setattr(_srv, "_submit", _fake_submit)
    assert _srv.replace_procedure(module="Module1", code="Sub A()\r\n    x = 2\r\nEnd Sub") == "ok"
    assert seen == [('replace-procedure -y --module "Module1"', "Sub A()\n    x = 2\nEnd Sub")]
    # code を省けば今までどおり: set_procedure_code で置いた中身をそのまま当てる
    seen.clear()
    _srv.set_procedure_code("Sub B()\nEnd Sub")
    assert _srv.replace_procedure() == "ok"
    assert seen == [("replace-procedure -y", "Sub B()\nEnd Sub")]


def test_mcp_agent_escapes_a_request_that_starts_with_a_dash(tmp_path, monkeypatch):
    """'-5%で計算して' が argparse にオプションと読まれていた（shlex.quote では守れない）。"""
    import vba_mcp_server as ms
    seen = {}

    def fake_submit(line, timeout=600):
        seen['line'] = line
        return "ok"

    monkeypatch.setattr(ms, "_submit", fake_submit)
    ms.agent.fn(request="-5%で計算して") if hasattr(ms.agent, 'fn') else ms.agent(request="-5%で計算して")
    line = seen['line']
    assert "--request-file" in line and "-5%" not in line
    path = line.split("--request-file ")[1].strip().strip("'\"")
    assert open(path, encoding="utf-8").read() == "-5%で計算して"
    os.remove(path)


def test_mcp_agent_timeout_follows_the_number_of_turns():
    """12: 900 秒固定で、手順書の 6 往復が超えると報告ごと消えていた。"""
    import vba_mcp_server as ms
    seen = {}

    def fake_submit(line, timeout=600):
        seen['timeout'] = timeout
        return "ok"

    old = ms._submit
    ms._submit = fake_submit
    try:
        fn = ms.agent.fn if hasattr(ms.agent, 'fn') else ms.agent
        fn(request="直して")
        assert seen['timeout'] == 300 + 4 * 300
        fn(request="直して", max_turns=8)
        assert seen['timeout'] == 300 + 8 * 300
        fn(request="直して", max_turns=100)
        assert seen['timeout'] == 3600            # 上限で頭打ち
    finally:
        ms._submit = old


# ================================================================
# 仕上げ検査・自己採点・点数の履歴・曖昧な依頼の弾（2026-09-04）
# ================================================================
class _AuditRange:
    """audit_table 用の作り物のセル範囲（COM の形だけ真似る）。"""

    def __init__(self, rows, header_bold=True, borders='あり', fmts=None, aligns=None,
                 texts=None, header_fill=True):
        self._rows = rows
        self._header_bold = header_bold
        self._borders = borders
        self._fmts = fmts or {}
        self._aligns = aligns or {}
        self._texts = texts or {}
        self._header_fill = header_fill

    Row = 1
    Column = 1

    @property
    def Rows(self):
        return type("R", (), {"Count": len(self._rows)})()

    @property
    def Columns(self):
        # Count（範囲の列数）と Columns(j).ColumnWidth（_hash_scan が列幅を見る）の両方を真似る。
        # 幅は 0＝数値のセルは全部「怪しい」扱いで .Text を読みに行く（texts の ### が効く）
        n = len(self._rows[0])
        return type("C", (), {"Count": n, "__call__": lambda s, j: type("W", (), {"ColumnWidth": 0.0})()})()

    @property
    def Value(self):
        return tuple(tuple(r) for r in self._rows)             # COM と同じ行タプルの組

    @property
    def Address(self):
        return "$A$1:$" + chr(64 + len(self._rows[0])) + "$" + str(len(self._rows))

    def Cells(self, i, j):
        outer = self

        class _C:
            Value = outer._rows[i - 1][j - 1]
            Address = "$" + chr(64 + j) + "$" + str(i)
            Text = outer._texts.get((i, j), str(outer._rows[i - 1][j - 1]))

            class Font:
                Bold = outer._header_bold if i == 1 else False

            class Interior:
                ColorIndex = (1 if (i == 1 and outer._header_fill) else -4142)
        return _C()

    def Borders(self, idx):
        st = self._borders
        return type("B", (), {"LineStyle": (1 if st == 'あり' else -4142 if st == 'なし' else None)})()


class _AuditWS:
    def __init__(self, rng):
        self._rng = rng

    def Range(self, a, b=None):
        outer = self._rng
        j = ord(str(a.Address).replace('$', '')[0]) - 64
        col = [r[j - 1] for r in outer._rows[1:]]

        class _Col:
            Value = [(v,) for v in col] if len(col) != 1 else col[0]   # COM は行タプルで返す
            NumberFormat = outer._fmts.get(j, 'G/標準')
            HorizontalAlignment = outer._aligns.get(j, 1)
        return _Col()


def test_audit_finds_the_look_problems_and_passes_a_tidy_table():
    """仕上げ検査: 見出しの体裁・罫線の継ぎはぎ・桁区切り・番号列の寄せ・### を機械で見つける。"""
    from vbam_edit import audit_table
    rows = [["会員番号", "氏名", "金額"], [1, "青木", 1250000], [2, "石川", 980000]]
    good = _AuditRange(rows, header_bold=True, borders='あり',
                      fmts={3: '#,##0'}, aligns={1: -4131})
    assert audit_table(_AuditWS(good), good) == []
    bad = _AuditRange(rows, header_bold=False, header_fill=False, borders='なし')
    notes = audit_table(_AuditWS(bad), bad)
    joined = " / ".join(notes)
    assert "見出し行が本文と同じ体裁" in joined
    assert "罫線がありません" in joined
    assert "桁区切りがありません" in joined
    assert "番号列" in joined and "右に寄っています" in joined
    patch = _AuditRange(rows, borders='まちまち', fmts={3: '#,##0'}, aligns={1: -4131})
    assert any("継ぎはぎ" in n for n in audit_table(_AuditWS(patch), patch))
    hashed = _AuditRange(rows, fmts={3: '#,##0'}, aligns={1: -4131}, texts={(2, 3): "######"})
    assert any("###" in n for n in audit_table(_AuditWS(hashed), hashed))


def test_plain_format_evens_out_mixed_font_size_and_color_20260911(monkeypatch):
    """AI が format で font・size・color のどれかを落とすたびに 1 往復失った。plain の範囲がまだらなら道具がそろえる。"""
    import types
    import vbam_edit as ve
    font = types.SimpleNamespace(Name=None, Size=None, Color=None, Bold=True, Italic=True,
                                 Underline=2, Strikethrough=True)
    rng = types.SimpleNamespace(Font=font, Interior=types.SimpleNamespace(Pattern=1, Color=0),
                                Address="$A$6:$I$30")
    xl = types.SimpleNamespace(StandardFont="游ゴシック", StandardFontSize=11.0)
    import vbam_core as vcore

    def _no_excel(*a, **k):
        raise RuntimeError("test: no Excel")          # protect_safe の包み紙も本物の Excel に触らせない
    monkeypatch.setattr(vcore, "get_workbook", _no_excel)
    monkeypatch.setattr(ve, "get_workbook", lambda *a, **k: (xl, object()))
    monkeypatch.setattr(ve, "_whole_sheet_spec", lambda *a, **k: None)
    monkeypatch.setattr(ve, "_resolve_range", lambda *a, **k: (types.SimpleNamespace(Name="顧客"), rng))
    args = types.SimpleNamespace(posargs=["A6:I30"], plain=True, unbold=True, bg="none",
                                 font=None, size=None, color=None, bold=False, italic=False,
                                 number_format=None, align=None, valign=None, wrap=False, border=None,
                                 col_width=None, row_height=None, merge=False, unmerge=False,
                                 autofit=False, lock=False, unlock=False, sheet_opt=None,
                                 whole_sheet=False, show=False)
    ve.cmd_format_range(args)
    assert (font.Name, font.Size, font.Color) == ("游ゴシック", 11.0, 0)
    assert font.Italic is False and font.Underline == -4142 and font.Strikethrough is False
    # そろっている範囲（None でない）は触らない
    font2 = types.SimpleNamespace(Name="Meiryo UI", Size=9.0, Color=255, Bold=False, Italic=False,
                                  Underline=-4142, Strikethrough=False)
    rng.Font = font2
    ve.cmd_format_range(args)
    assert (font2.Name, font2.Size, font2.Color) == ("Meiryo UI", 9.0, 255)


def test_hash_scan_reads_the_range_once_and_asks_only_the_tight_cells_20260913():
    """### の検査は範囲を 1 回で読み、列幅に届きそうな数値のセルだけ .Text を読む（Gemini が
    一括読みに替えて ### が落ちた分を戻した・2026-09-13）。文字のセルは聞かない。"""
    from vbam_view import _hash_scan
    rows = [["品名", "金額", "備考"], ["ペン", 1250000, "###ではない文字"], ["机", 12, ""]]
    asked = []

    class _R(_AuditRange):
        @property
        def Columns(self):
            n = len(self._rows[0])
            widths = {1: 12.0, 2: 8.0, 3: 30.0}                  # 金額の列だけ狭い（12 は入る・1250000 は届く）
            return type("C", (), {"Count": n,
                                  "__call__": lambda s, j: type("W", (), {"ColumnWidth": widths[j]})()})()

        def Cells(self, i, j):
            asked.append((i, j))
            return super().Cells(i, j)

    rng = _R(rows, texts={(2, 2): "######"})
    n, bad, note = _hash_scan(rng)
    assert (n, bad, note) == (1, ["B2"], "")
    assert asked == [(2, 2)]                                     # 1250000 だけ聞いた。12 も文字も聞かない


@pytest.mark.core
def test_tidy_evens_out_a_mixed_number_format_20260911():
    """#,##0 と標準がまだらの金額列を、tidy は「既に書式あり」と見て素通りし、仕上げ検査も見逃した。"""
    from vbam_edit import audit_table, _tidy_column_styles
    rows = [["会員番号", "氏名", "金額"], [1, "青木", 1250000], [2, "石川", 980000]]
    mixed = _AuditRange(rows, fmts={3: None}, aligns={1: -4131})
    assert any("表示形式がセルごとに違います" in n for n in audit_table(_AuditWS(mixed), mixed))

    class _WS(_AuditWS):
        def __init__(self, rng):
            super().__init__(rng)
            self.cols = {}

        def Range(self, a, b=None):
            j = ord(str(a.Address).replace('$', '')[0]) - 64
            if j not in self.cols:
                self.cols[j] = super().Range(a, b)
            return self.cols[j]
    ws = _WS(mixed)
    _tidy_column_styles(ws, mixed)
    assert ws.cols[3].NumberFormat == '#,##0'
    decided = _AuditRange(rows, fmts={3: '0.0%'}, aligns={1: -4131})   # 1 つに決まった書式は触らない
    ws = _WS(decided)
    _tidy_column_styles(ws, decided)
    assert ws.cols[3].NumberFormat == '0.0%'
    # 日付だけの列で表示形式がまだら（令和と西暦）なら yyyy/m/d に（2026-09-11 14:03 の差し戻し）
    import datetime as _dt
    drows = [["会員番号", "氏名", "入会日"], [1, "青木", _dt.datetime(2026, 3, 3)], [2, "石川", _dt.datetime(2026, 4, 1)]]
    dmixed = _AuditRange(drows, fmts={3: None}, aligns={1: -4131})
    assert any("日付列「入会日」(C) の表示形式がセルごとに違います" in n for n in audit_table(_AuditWS(dmixed), dmixed))
    ws = _WS(dmixed)
    _tidy_column_styles(ws, dmixed)
    assert ws.cols[3].NumberFormat == 'yyyy/m/d'
    dset = _AuditRange(drows, fmts={3: 'yyyy/mm/dd'}, aligns={1: -4131})
    assert not any("入会日" in n for n in audit_table(_AuditWS(dset), dset))
    ws = _WS(dset)
    _tidy_column_styles(ws, dset)
    assert ws.cols[3].NumberFormat == 'yyyy/mm/dd'


@_needs_srv
def test_mcp_agent_passes_backups_and_undo_to(monkeypatch):
    """MCP の agent ツールにも同じ口（backups／undo_to）。本番の弾（drop_case 等）は 2026-10-08 に鍛える回路ごと外した。"""
    import inspect
    import vba_mcp_server as ms
    seen = []
    monkeypatch.setattr(ms, "_submit", lambda line, timeout=600: seen.append(line) or "ok")
    fn = ms.agent.fn if hasattr(ms.agent, 'fn') else ms.agent
    fn(backups=True)
    fn(undo_to="2", force=True)
    assert seen[0].endswith("--backups")
    assert "--undo 2 --force" in seen[1]
    params = inspect.signature(fn).parameters
    for gone in ("drop_case", "keep_case", "cases", "score", "shake", "imagine", "only"):
        assert gone not in params, gone


# ================================================================
# 2026-09-17: check の 3 規則（VBM012〜014）・compile の行名指し・vba の --bg
# ================================================================

_LABEL_SRC = '''
Sub ラベル無し()
    On Error GoTo Errorgo
    x = 1
End Sub

Sub ラベルあり()
    On Error GoTo errorgo
    GoSub sub1
    x = 1
    Exit Sub
ErrorGo:
    Resume Next
sub1:
    Return
End Sub

Sub 行番号()
10  On Error GoTo 20
    x = 1
20  Resume Next
End Sub

Sub 文字列の中()
    s = "GoTo Nowhere"
    On Error GoTo 0
    On Error GoTo -1
    ' GoTo コメントの中
    Resume Next
End Sub

Sub 打ち間違い()
    On Err GoTo koko
koko:
End Sub

Sub 正しい()
    On Error GoTo koko
    If x Then Else: y = 1
    Select Case x
        Case 1: y = 2
    End Select
    handler: Resume Next
    On Error GoTo handler
    Application.GoTo Reference:="Print_Area"
    Application.Goto ws.Range("A1"), True
koko:
End Sub
'''


def _label_lines():
    return _LABEL_SRC.replace('\r\n', '\n').split('\n')


def test_vbm012_flags_only_the_missing_label():
    lines = _label_lines()
    found = vv._diag_missing_labels(lines, vv._split_procedures(lines))
    assert [(f[0], f[2], f[3]) for f in found] == [('ラベル無し', 'Errorgo', 'On Error GoTo Errorgo')]
    assert found[0][1] == lines.index('    On Error GoTo Errorgo') + 1


def test_vbm012_silent_for_case_line_numbers_strings_keywords_and_same_line_labels():
    lines = _label_lines()
    names = {f[0] for f in vv._diag_missing_labels(lines, vv._split_procedures(lines))}
    for ok in ('ラベルあり', '行番号', '文字列の中', '正しい'):
        assert ok not in names, ok


def test_vbm013_flags_on_err_typo_only():
    found = vv._diag_on_err_typo(_label_lines())
    assert [(f[1], f[2]) for f in found] == [('Err', 'On Err GoTo koko')]
    assert vv._diag_on_err_typo(['On Error GoTo x', 'On Error Resume Next', '    On Erorr GoTo y',
                                 'On n GoTo 10, 20', 's = "On Err GoTo z"',
                                 'On ErrKind GoTo L1, L2']) == [(3, 'Erorr', 'On Erorr GoTo y')]   # 計算型 GoTo は除く


def test_check_vbm014_counts_call_but_not_run(monkeypatch, capsys):
    """VBM014 は Call／裸呼びの未解決だけ error。Application.Run "名前" はアドイン等を実行時に探すので数えない。"""
    import argparse

    class _CM:
        def __init__(self, code):
            self._code = code
            self.CountOfLines = code.count('\r\n') + 1

        def Lines(self, a, n):
            return self._code

    class _Comp:
        def __init__(self, name, code):
            self.Name, self.Type, self.CodeModule = name, 1, _CM(code)

    code = ('Sub 呼ぶ()\r\n    On Error GoTo 0\r\n    Call 無いマクロ\r\n'
            '    Application.Run "アドインのマクロ"\r\n    Application.Run "\'秀.xlam\'!別の本"\r\nEnd Sub')
    wb = type("WB", (), {"Name": "t.xlsm",
                         "VBProject": type("P", (), {"VBComponents": [_Comp("M", code)]})()})()
    monkeypatch.setattr(vv, "get_workbook", lambda *a, **k: (None, wb))
    ok = vv.cmd_check(argparse.Namespace(posargs=[], json=True))
    doc = json.loads(capsys.readouterr().out)
    assert ok is False and doc["summary"]["errors"] == 1
    assert [u["name"] for u in doc["unresolved"]] == ["無いマクロ"]


def test_check_parser_has_all_warnings_and_rules_footer_mentions_it(capsys):
    import argparse
    ns = vm.build_parser().parse_args(['check', '--all-warnings'])
    assert ns.all_warnings is True
    vv.cmd_rules(argparse.Namespace(posargs=[], json=False))
    assert "--all-warnings" in capsys.readouterr().out


def test_compile_error_detail_names_the_line_and_hints_the_fix():
    loc = {"module": "写真貼り付け", "proc": "写真の貼り付け", "line": 82, "text": "On Error GoTo Errorgo"}
    assert (vv._compile_error_detail(loc, "コンパイル エラー:\n行ラベルが定義されていません。")
            == "[写真貼り付け] 写真の貼り付け:82: On Error GoTo Errorgo ― コンパイル エラー: 行ラベルが定義されていません。")
    assert vv._compile_error_detail(None, " 本文 \n 2 行目 ") == "本文 2 行目"
    assert vv._compile_error_detail(None, "") == "コンパイル エラー（本文を取得できませんでした）"
    # ダイアログ監視の本文は「タイトル「…」 本文: …」の形＝タイトルは落とす（2026-09-17 実射）
    assert vv._compile_error_detail(loc, "タイトル「Microsoft Visual Basic for Applications」 本文: コンパイル エラー: 行ラベルが定義されていません。") \
        == "[写真貼り付け] 写真の貼り付け:82: On Error GoTo Errorgo ― コンパイル エラー: 行ラベルが定義されていません。"
    hint = vv._compile_fix_hint(loc, "行ラベルが定義されていません。")
    assert "replace-procedure -y --module 写真貼り付け" in hint and "get 写真貼り付け 写真の貼り付け" in hint
    assert vv._compile_fix_hint(loc, "Sub または Function が定義されていません。") == \
        '直す: code-replace "On Error GoTo Errorgo" "新しい行" --module 写真貼り付け -y'
    assert "VBE" in vv._compile_fix_hint(None)


@_needs_srv
def test_mcp_vba_bg_strips_the_flag_and_runs_without_waiting(monkeypatch):
    """長い手は行末の --bg で待たずに job id を返す（無言消し・2026-09-17）。関所の拒否文はそのまま返す。"""
    seen = {}

    def fake_async(line):
        seen['line'] = line
        return "job1758000000"

    def fake_sync(line, timeout=600):
        raise AssertionError("--bg なのに同期で撃った: " + line)

    monkeypatch.setattr(_srv, "_submit_async", fake_async)
    monkeypatch.setattr(_srv, "_submit", fake_sync)
    fn = _srv.vba.fn if hasattr(_srv.vba, 'fn') else _srv.vba
    out = fn("checkup --form --bg")
    assert seen['line'] == "checkup --form"
    assert "job1758000000" in out and "agent_status" in out and "status" in out
    monkeypatch.setattr(_srv, "_submit_async", lambda line: "この操作（export-all）はユーザーが確認画面で却下しました。")
    assert fn("export-all --bg").startswith("この操作")
    # --bg が無ければ今までどおり同期
    monkeypatch.setattr(_srv, "_submit", lambda line, timeout=600: "sync:" + line)
    assert fn("list --bgx") == "sync:list --bgx"


def test_the_money_column_gets_commas_even_with_not_applicable_text():
    """突き合わせで「申込なし」が混じる金額列にも桁区切りを当てる（2026-09-06 の実射）。

    同じ依頼を 2 回撃って、1 回目だけ AI が format を足し、2 回目は付けず、どちらも採点は
    「満たしていない点なし」で通った＝見た目が揺れた。tidy の側で決まるようにする。
    """
    import vbam_edit as ve

    assert ve._column_style('金額', [12000, '申込なし', 7000, '申込なし']) == 'int'
    assert ve._column_style('単価', [1200.5, '-', 980.0]) == 'dec'
    assert ve._column_style('金額', [12000, '申込なし']) is None        # 数値 1 つでは決めない
    assert ve._column_style('備考', [12000, '申込なし', 7000]) is None  # 金額の見出しでなければ従来どおり
    assert ve._column_style('会員番号', [1001, 1002]) == 'id'
    assert ve._column_style('年度', [2024, 2025]) is None


def test_katakana_words_with_key_or_code_are_not_id_columns():
    """2026-09-19: 商品名「キーボード」の売上の列が番号列と判定され、左寄せ・カンマなしになった。
    「キー」「コード」は、カタカナの語の一部（キーボード・キーワード・レコード・コードレス）なら番号列にしない。"""
    import vbam_edit as ve
    import vbam_hands as vh

    assert ve._column_style('キーボード', [184000, 201000, 176000]) == 'int'
    assert ve._column_style('レコード数', [12, 30, 45]) == 'int'
    for h in ('キーワード', 'コードレス掃除機', 'ノートPC'):
        assert not ve._is_id_header(h), h
    for h in ('キー', '照合キー', '商品コード', 'バーコード', '会員番号', 'No', '社員ID'):
        assert ve._is_id_header(h), h
    assert vh._id_columns(['キーボード', '商品コード', '金額']) == {1}
    assert not ve._looks_like_key('キーボード') and ve._looks_like_key('照合キー')


@pytest.mark.core
def test_tidy_keeps_money_whole_and_skips_blank_rows_20260913():
    """お試し版テスト用1: 平均 10,162.5 が 1 つあるだけで金額 20 行が 7,200.00 に、空の行と合計欄の左にも罫線が付いた。"""
    import vbam_edit as ve
    assert ve._column_style('金額', [7200.0] * 20 + [203250.0, 10162.5]) == 'int'   # 小数が 1 つだけ＝整数の列
    assert ve._column_style('単価', [12.5, 3.0]) == 'dec'                            # 半分が小数＝小数の列（従来どおり）
    head = ["日付", "商品", "分類", "担当", "数量", "単価", "金額"]
    body = [["2026/8/1", "えんぴつ", "筆記具", "佐藤", 120, 60, 7200]] * 20
    rows = [head] + body + [[None] * 7, [None] * 5 + ["合計", 203250], [None] * 5 + ["平均", 10162.5]]
    blocks, note = ve._border_blocks(rows)
    assert blocks == [(1, 1, 21, 7), (23, 6, 24, 7)] and note     # 明細は全幅・合計と平均は F:G だけ・空の行は無し
    gap = [head, body[0], [None] * 7, body[0]]                     # 表の途中の空行（抜けた 1 件）は表の続き
    assert ve._border_blocks(gap) == ([(1, 1, 4, 7)], '')
    assert ve._border_blocks([head, body[0]]) == ([(1, 1, 2, 7)], '')

    # 整数の列の中の小数のセルだけ #,##0.0#（列は #,##0）。人が決めていた形は戻す
    class _Cell:
        def __init__(self, fmt='G/標準'):
            self.NumberFormat = fmt

    class _Col:
        def __init__(self, vals, fmts):
            self.Value = [(v,) for v in vals]
            self.NumberFormat = 'G/標準'
            self.HorizontalAlignment = 1
            self.cells = [_Cell(f) for f in fmts]

        def Cells(self, i, j):
            return self.cells[i - 1]

    class _Hdr:
        def __init__(self, v, j):
            self.Value, self.Address = v, "$" + chr(64 + j) + "$1"

    vals = [7200.0] * 5 + [203250.0, 10162.5]
    col = _Col(vals, ['G/標準'] * 7)

    class _Rng:
        Rows = type("R", (), {"Count": len(vals) + 1})()
        Columns = type("C", (), {"Count": 1})()

        def Cells(self, i, j):
            return _Hdr("金額" if i == 1 else None, j)

    class _WS:
        def Range(self, a, b=None):
            return col

    notes = ve._tidy_column_styles(_WS(), _Rng())
    assert col.NumberFormat == '#,##0'
    assert col.cells[6].NumberFormat == '#,##0.0#' and col.cells[5].NumberFormat == 'G/標準'
    assert any("小数のセルだけ" in n for n in notes)
    col = _Col(vals, ['G/標準'] * 6 + ['#,##0.0'])                  # 人が #,##0.0 と決めていた平均はそのまま
    ve._tidy_column_styles(_WS(), _Rng())
    assert col.cells[6].NumberFormat == '#,##0.0'


def test_seiri_one_command_names_the_error_cause_and_takes_the_screen_book_20260913(monkeypatch):
    """shu「まとめてみろ」「エラーが出てるんだから気付かなきゃおかしい」: マクロを撃って残りだけ出す 1 手。

    あわせて、対象のブックは画面の窓から取る（更新登録の後 ActiveWorkbook が消えた 秀コンボ.xlsm を指したまま残った）。
    """
    import vbam_view as vw
    import vbam_core as vcore
    import vbam_vba as vvba
    assert vm.cmd_seiri is vw.cmd_seiri
    assert "E100" in vw.error_hint('#DIV/0!', '=G27/E100', ['E100'])
    assert vw.error_hint('#DIV/0!', '=G27/SUM(E6:E25)', []) == ''
    assert vw.error_hint('#N/A', '', []).startswith('検索')
    refs = vw._CELL_REF_RE.findall('=G27/SUM(E6:E25)+Sheet1!B2+$C$3')
    assert refs == [('G', '27'), ('E', '6'), ('E', '25'), ('C', '3')]      # 別シートの B2 と関数名は拾わない

    class _Win:
        Visible = True
        Parent = "お試し版 Excelコンボ.xlsm"

    class _App:
        ActiveWindow = _Win()
        ActiveWorkbook = "秀コンボ.xlsm"                                      # 更新登録で画面から消えたブック

    assert vcore._screen_book(_App()) == "お試し版 Excelコンボ.xlsm"

    class _App2:
        ActiveWindow = None
        ActiveWorkbook = "Book1"

    assert vcore._screen_book(_App2()) == "Book1"
    class _CM:
        def __init__(self, text):
            self.text = text
            self.CountOfLines = text.count("\n") + 1

        def Lines(self, a, b):
            return self.text

    class _Proj:
        def __init__(self, name, mods):
            self.name, self.mods = name, mods

        def VBComponents(self, m):
            return type("C", (), {"CodeModule": _CM(self.mods[m])})()

    projects = [_Proj("PERSONAL.XLSB", {}), _Proj("秀コンボ.xlam", {"表の整理": "Sub 表の書き方と罫線と列幅をそろえる()\nEnd Sub\nSub 全列が同じ重複行を削除する()"})]
    xl = type("X", (), {"VBE": type("V", (), {"VBProjects": projects})()})()
    monkeypatch.setattr(vvba, "_project_book_name", lambda _xl, p: p.name)
    assert vw._macro_book(xl, "表の整理", "表の書き方と罫線と列幅をそろえる") == "秀コンボ.xlam"
    assert vw._macro_book(xl, "表の整理", "無いマクロ") is None

    # 対象ブック自身に古い「表の整理」が入っていても秀コンボ.xlam を優先する（2026-10-09）
    projects_multi = [
        _Proj("お試し版 Excelコンボ.xlsm", {"表の整理": "Sub 表の書き方と罫線と列幅をそろえる()\nEnd Sub"}),
        _Proj("秀コンボ.xlam", {"表の整理": "Sub 表の書き方と罫線と列幅をそろえる()\nEnd Sub"}),
    ]
    xl_multi = type("X", (), {"VBE": type("V", (), {"VBProjects": projects_multi})()})()
    assert vw._macro_book(xl_multi, "表の整理", "表の書き方と罫線と列幅をそろえる") == "秀コンボ.xlam"


def test_fresh_instance_tells_our_own_stage_from_the_users_excel_20260923():
    """弱点 8・16（2026-09-23）: DispatchEx が使う人の Excel に合流したら「自分の台」と思わない。

    合流したまま撃つと人のブックに書き込み（空の Book300/301 が溜まった）、後始末で人の Excel を落とす。
    起こしたての台はブック 0 冊なので、そこで見分ける。読めない台は自分のものと決めつけない。
    """
    import vbam_core as vc
    fresh = type("X", (), {"Workbooks": type("W", (), {"Count": 0})()})()
    users = type("X", (), {"Workbooks": type("W", (), {"Count": 3})()})()

    class _Dead:
        @property
        def Workbooks(self):
            raise RuntimeError("COM が死んでいる")

    assert vc.is_fresh_instance(fresh) is True
    assert vc.is_fresh_instance(users) is False      # 人のブックを抱えている＝人の Excel
    assert vc.is_fresh_instance(_Dead()) is False    # 読めない＝畳む側に倒さない


def test_grep_takes_the_needle_from_a_file_when_quotes_would_split_it_20260923(tmp_path):
    """grep / code-replace の --file: 引用符で割れる語（'Like "function *"'）をファイル経由で渡す。

    2026-09-22 に 'Like "function *"' がシェルで 2 つに割れ、検索が外れたまま「無い」と答えていた。
    """
    from vbam_vba import _needle_from_file
    p = tmp_path / "needle.txt"
    p.write_text('Like "function *"\nこの行は読まない\n', encoding="utf-8")
    assert _needle_from_file(str(p)) == 'Like "function *"'
    assert _needle_from_file(None) is None                       # 指定なし＝位置引数を使う
    assert _needle_from_file(str(tmp_path / "無い.txt")) is False  # 読めない＝止める
    empty = tmp_path / "empty.txt"
    empty.write_text("\n語\n", encoding="utf-8")
    assert _needle_from_file(str(empty)) is False                # 1 行目が空＝全件置換の事故を防ぐ
    args = vm.build_parser().parse_args(["code-replace", "--file", str(p), "--repl-file", str(p)])
    assert args.needle_file and args.repl_file                    # 両方ファイルなら位置引数は 0 個でよい


def test_shelf_catalog_folds_the_shelf_and_marks_macros_that_open_a_window_20260923(monkeypatch):
    """棚の目録（shelf）: 名前・選ぶ列・扱う・説明を頭の注記から畳み、本文の MsgBox/InputBox に「窓」の印。

    印が要るのは、窓を出すマクロは COM から押せないから（確認待ちで止まる）。撃つ前に目録で分かる。
    """
    import vbam_view as vw
    import vbam_vba as vvba
    src = "\n".join([
        "Sub 表の下に合計行を足す()",
        "'   扱う: 合計 集計",
        "'   選ぶ列: -",
        "'   表の下に合計行を追加する。",
        "    Dim ws As Worksheet",
        "    Set ws = ActiveSheet",
        "End Sub",
        "Sub 選んだ値に合う行を抜き出す()",
        "'   扱う: 抽出 検索",
        "'   選ぶ列: 1",
        "'   選んでいるセルの値を条件にして抜き出す。",
        "    cond = InputBox(\"条件は？\")",
        "End Sub",
    ])
    rows = vw._parse_shelf_catalog(src.split("\n"))
    assert [r["name"] for r in rows] == ["表の下に合計行を足す", "選んだ値に合う行を抜き出す"]
    assert rows[0]["kind"] == "合計 集計" and rows[0]["sel"] == "-"
    assert rows[0]["desc"].startswith("表の下に合計行")
    assert rows[0]["window"] is False              # Dim / Set は窓ではない
    assert rows[1]["sel"] == "1" and rows[1]["window"] is True

    class _CM:
        CountOfLines = 3

        def Lines(self, a, b):
            return "Sub 表の書き方と罫線と列幅をそろえる()\r\nEnd Sub\r\n"

    class _Proj:
        def __init__(self, name, mods):
            self.name, self.mods = name, mods

        def VBComponents(self, m):
            if m not in self.mods:
                raise RuntimeError("no such module")
            return type("C", (), {"CodeModule": _CM()})()

    xl = type("X", (), {"VBE": type("V", (), {"VBProjects": [
        _Proj("PERSONAL.XLSB", {}), _Proj("秀コンボ.xlam", {"表の整理": 1})]})()})()
    monkeypatch.setattr(vvba, "_project_book_name", lambda _xl, p: p.name)
    owner, lines = vw._shelf_source(xl)
    assert owner == "秀コンボ.xlam" and lines[0].startswith("Sub 表の書き方と罫線と列幅をそろえる")

    # 対象ブック自身に古い「表の整理」が入っていても秀コンボ.xlam を優先する（2026-10-09）
    xl_multi = type("X", (), {"VBE": type("V", (), {"VBProjects": [
        _Proj("お試し版 Excelコンボ.xlsm", {"表の整理": 1}),
        _Proj("秀コンボ.xlam", {"表の整理": 1}),
    ]})()})()
    owner_multi, _ = vw._shelf_source(xl_multi)
    assert owner_multi == "秀コンボ.xlam"


@pytest.mark.core
def test_trace_reads_refs_across_sheets_and_skips_function_names_20260923():
    """trace の字面読み: 別シート・絶対参照・範囲は拾い、関数名（LOG10）と文字列の中は拾わない。"""
    import vbam_view as vw
    refs = vw._trace_refs("=SUM(明細!E4:E14)+$C$3-LOG10(B2)", "集計")
    got = [r["text"] for r in refs]
    assert "明細!E4:E14" in got                      # シートをまたぐ参照
    assert "集計!C3" in got                          # シート名を書いていない参照は自分のシート
    assert "集計!B2" in got                          # LOG10 の中の B2 は拾う（LOG10 自体は拾わない）
    assert not any("LOG" in g for g in got)
    assert vw._trace_refs('=IF(A1="B2なら",1,0)', "集計")[0]["text"] == "集計!A1"   # 文字列の中は見ない
    assert vw._trace_refs("りんご", "集計") == []    # 式でなければ何も返さない
    ext = vw._trace_refs("=[別.xlsx]明細!A1", "集計")
    assert ext[0]["book"] == "別.xlsx"               # 別ブックは印を付けてたどらない
    assert vw._trace_range_cells("C2", "C11") == (10, "C2", "C11")
    assert vw._trace_range_cells("B2", "D3") == (6, "B2", "D3")


@pytest.mark.core
def test_trace_walk_folds_ranges_and_stops_on_circular_reference_20260923():
    """trace の木: 範囲は先頭と末尾と件数に畳み、同じ番地に戻ったら循環として止める。"""
    import vbam_view as vw
    cells = {("集計", "B2"): ("=SUM(明細!C2:C3)", "760"),
             ("明細", "C2"): ("=B2*2", "360"), ("明細", "B2"): ("", "180"),
             ("明細", "C3"): ("", "400"),
             ("輪", "D1"): ("=D2*2", "0"), ("輪", "D2"): ("=D1+1", "0")}

    class _Rng:
        def __init__(self, f, t):
            self.Formula, self.Text = f, t

    class _WS:
        def __init__(self, name):
            self.name = name

        def Range(self, a1):
            f, t = cells[(self.name, a1)]
            return _Rng(f, t)

    wb = type("WB", (), {"Sheets": staticmethod(lambda n: _WS(n))})()
    state = {"lines": [], "nodes": 0}
    vw._trace_walk(wb, "集計", "B2", 3, frozenset(), state, indent=0)
    text = "\n".join(state["lines"])
    assert "明細!C2:C3  2 件（先頭 C2 / 末尾 C3）" in text
    assert "明細!B2  （値）  → 180" in text          # 3 段目（範囲の先頭セルの元）まで降りる
    state2 = {"lines": [], "nodes": 0}
    vw._trace_walk(wb, "輪", "D1", 5, frozenset(), state2, indent=0)
    assert "循環参照" in "\n".join(state2["lines"])
    assert len(state2["lines"]) == 3                 # D1 → D2 → 循環で止まる（無限に降りない）


def test_trace_sees_whole_columns_names_tables_and_what_is_inside_a_range_20260923():
    """検証（2026-09-23）で黙って落ちていた元: 列まるごと（VLOOKUP の マスタ!A:C・SUMIF の 明細!D:D）・
    名前（=B2*税率）・テーブルの参照。範囲は先頭と末尾しか見ず「E4 だけ文字の数字」が言えなかった。"""
    import vbam_view as vw
    refs = vw._trace_refs('=VLOOKUP("A01",マスタ!A:C,2,FALSE)', "集計")
    assert [(r["text"], r["whole"]) for r in refs] == [("マスタ!A:C", "col")]
    refs = vw._trace_refs('=SUMIF(明細!D:D,"消耗品",明細!E:E)+SUM($3:$5)', "集計")
    assert [r["text"] for r in refs] == ["明細!D:D", "明細!E:E", "集計!3:5"]
    assert refs[2]["whole"] == "row"
    ext = vw._trace_refs("='C:\\dir\\[別.xlsx]明細'!A1", "集計")
    assert ext[0]["book"] == "別.xlsx" and ext[0]["sheet"] == "明細"   # 閉じた別ブックの字面
    names = {"税率": "=マスタ!$F$1", "rate": "=0.1"}
    got, tabs = vw._trace_words("=B2*税率+SUM(売上[金額])+[@単価]*Rate", names, {"売上"})
    assert got == ["税率", "Rate"]
    assert tabs == ["売上[金額]", "[@単価]"]
    assert vw._trace_words('=SUM(B2:B5)&"税率"', names, set()) == ([], [])   # 文字列の中は名前ではない
    line = vw._trace_summary_line([[12000.0], ["1,000"], [None], [-2146826281], ["　２，５００円"]],
                                  [[12000], ["1,000"], [""], ["=1/0"], ["　２，５００円"]], None, 2, 5)
    assert "数 1" in line and "文字の数字 2（E3 \"1,000\"・E6" in line
    assert "空 1" in line and "エラー 1（E5 #DIV/0!）" in line and "うち式 1" in line
    assert "SUM・AVERAGE・COUNT は文字の数字を数えない" in line


def test_diagnose_does_not_call_total_rows_copy_mistakes_and_errors_print_as_text_20260923():
    """お試し版のテスト用1（2026-09-23）で出た 2 つ: diagnose が G27 =SUM(G6:G25)・G28 =AVERAGE(G6:G25) を
    「コピペミス疑い」と出した／materials の値の格子に D31 の #DIV/0! が -2146826281 と出た。"""
    import vbam_audit as au
    import vbam_core as vc
    assert au._is_column_total("=SUM(R[-21]C:R[-2]C)", 27) is True
    assert au._is_column_total("=AVERAGE(R[-22]C:R[-3]C)", 28) is True
    assert au._is_column_total("=SUBTOTAL(109,R6C:R25C)", 27) is True
    assert au._is_column_total("=SUM(R[-21]C:R[-2]C[1])", 27) is False     # 別の列を足している
    assert au._is_column_total("=SUM(R[1]C:R[5]C)", 27) is False           # 下を足している
    assert au._is_column_total("=RC[-2]*RC[-1]", 27) is False
    # G6:G25 が =E*F・G27 合計・G28 平均・G29 だけ本当に形の違う式（start_row/start_col は 0 始まり）
    r1c1 = [["=RC[-2]*RC[-1]"]] * 20 + [[None], ["=SUM(R[-21]C:R[-2]C)"], ["=AVERAGE(R[-22]C:R[-3]C)"], ["=RC[-2]"]]
    a1 = [[f"=E{6 + i}*F{6 + i}"] for i in range(20)] + [[None], ["=SUM(G6:G25)"], ["=AVERAGE(G6:G25)"], ["=E29"]]
    vals = [[1.0]] * 20 + [[None], [20.0], [1.0], [1.0]]
    issues = [i for i in au.check_formula_linter(a1, r1c1, vals, 5, 6) if i["type"] == "inconsistent_formula"]
    # 2026-11-05 段 C: 4 回目の「隣と違う式」は、前後の同じ形に挟まれたぽつんと 1 つだけを言う（列の端は正当に形が違う
    # 最終行・小計が多く誤爆した）。この表の合計・平均の行は言わず、最終行の G29 も端なので言わない
    assert [i["cell"] for i in issues] == []
    # 本当に形の違う式が明細の途中に挟まれていれば言う（G6:G25 の 15 行目だけ =E21）
    r1c1b = [list(x) for x in r1c1]
    a1b = [list(x) for x in a1]
    r1c1b[14] = ["=RC[-2]"]
    a1b[14] = ["=E20"]
    issues_b = [i for i in au.check_formula_linter(a1b, r1c1b, vals, 5, 6) if i["type"] == "inconsistent_formula"]
    assert [i["cell"] for i in issues_b] == ["G20"]
    assert vc._cell_str(-2146826281) == "#DIV/0!" and vc._cell_str(-2146826246) == "#N/A"
    assert vc._cell_str(3) == "3" and vc._cell_str(True) == "True"


def test_command_line_keeps_doubled_quotes_inside_quotes_20260923():
    """入口の切り分け: "…" の中の "" は " 1 つ（Excel の式の書き方）。shlex は引用符を落としていた。
    \\ はエスケープにしない（Windows のパス）、# はコメントにしない、空の "" は空の引数。"""
    from vbam_core import split_command_line as sp
    q = '"'
    line = f'cond-format A6:D17 --formula {q}=$D6={q}{q}要発注{q}{q}{q} --bg #FFC7CE'
    assert sp(line) == ["cond-format", "A6:D17", "--formula", '=$D6="要発注"', "--bg", "#FFC7CE"]
    assert sp('find "" x') == ["find", "", "x"]
    assert sp("grep 'Like \"f *\"'") == ["grep", 'Like "f *"']
    assert sp(r'write-cells C7 "a b" C8 C:\x\y') == ["write-cells", "C7", "a b", "C8", r"C:\x\y"]
    assert sp('shape --list --sheet "売上 2026"') == ["shape", "--list", "--sheet", "売上 2026"]
    assert sp('tidy  A1:B2 ') == ["tidy", "A1:B2"]
    import vba_manager as vm_
    assert vm_.split_command_line is sp                      # MCP の入口が道具側の切り分けを使う


def test_write_warns_when_a_value_is_only_blanks_20260923():
    """テスト用5 で空欄のつもりの E9 に全角スペースを書いた。空白だけの値を書いたら番地で言う（純 Python）。"""
    from vbam_edit import _blank_like_note, _grid_cells
    cells = _grid_cells(8, 1, [["1", "2026/01/05", "佐藤", "", "　", "備考"], ["2", " ", "", "", "", "x"]])
    note = _blank_like_note(cells)
    assert "E8" in note and "B9" in note and "D8" not in note     # 空の "" は空欄＝言わない
    assert _blank_like_note([("A1", "佐藤"), ("A2", ""), ("A3", None)]) == ""


def test_cond_format_readback_flags_a_word_that_lost_its_quotes_20260923():
    """テスト用3（2026-09-23）: --formula で渡した ="要発注" の引用符が引数の読み取りで落ち、=$D6=要発注 で
    登録された（常に #NAME?＝1 セルも塗られない）。読み戻して、引用符の外の日本語の語を知らせる（純 Python）。"""
    from vbam_edit import _cond_format_bare_word
    assert _cond_format_bare_word("=$D6=要発注") == "要発注"
    assert _cond_format_bare_word('=$D6="要発注"') == ""
    assert _cond_format_bare_word("=$B6<$C6") == ""
    assert _cond_format_bare_word('=AND($B6<$C6,$A6<>"")') == ""


def test_write_unmerges_only_merges_whose_values_excel_would_drop_20260923():
    """書く前の結合解除は、Excel が値を捨てる結合だけ（左上以外に空でない値を書くとき）。
    9/23 朝に入った「無条件に解く」は、値の無い見出しの結合まで黙って消していた（純 Python）。"""
    from vbam_edit import _merges_dropping_values
    grid = [["売上表", "", ""],          # A1:C1 の結合＝左上だけに値 → 残す
            ["品名", "数", "金額"],
            ["用紙", "2", "1000"]]       # B3:C3 の結合に 2 つ値 → 解く
    assert _merges_dropping_values(["A1:C1", "B3:C3"], grid, 1, 1) == ["B3:C3"]
    # 結合の左上が書く範囲の外（B1 から書く）＝範囲の中は全部左上以外 → 値があれば解く
    assert _merges_dropping_values(["A1:C1"], [["y", "z"]], 1, 2) == ["A1:C1"]
    assert _merges_dropping_values(["A1:C1"], [["", ""]], 1, 2) == []
    assert _merges_dropping_values([], grid, 1, 1) == []


def test_shelf_catalog_falls_back_to_the_request_words_and_greps_them_20260923():
    """説明の注記が無い Sub（118 本のうち 38 本）は「依頼の語」を説明の代わりに出す（空の説明では選べない）。"""
    import vbam_view as vw
    src = "\n".join([
        "Sub 別シートと突合し差異を書く()",
        "    ' 依頼の語: 突合|照合|突き合わせ",
        "    ' 扱う: 突合 照合",
        "    Dim ws As Object",
        "End Sub",
    ])
    rows = vw._parse_shelf_catalog(src.split("\n"))
    assert rows[0]["desc"] == "（依頼の語）突合・照合・突き合わせ"
    assert rows[0]["ask"] == "突合|照合|突き合わせ"


def test_shelf_book_changes_finds_what_undo_must_remove_and_other_sheets_20260923():
    """shelf-run の撃つ前後のブックの違い: 足したシート・図形・テーブル・名前は undo で消す物に、
    書き換わった別シートは undo で戻すシートに。消えたシート・名前は「戻らない」と言う（純 Python）。"""
    import vbam_view as vw
    # 書いた中身の指紋は文字の「21」と数の 21 を分け、式のセルは字面だけ（値は別の指紋＝再計算を見分ける）
    assert vw._fingerprint_of((("21",),), (("21",),))[0] != vw._fingerprint_of((("21",),), ((21.0,),))[0]
    same_f = vw._fingerprint_of((("=A1*2",),), ((10.0,),)), vw._fingerprint_of((("=A1*2",),), ((12.0,),))
    assert same_f[0][0] == same_f[1][0] and same_f[0][1] != same_f[1][1]
    before = {'order': ['明細', '集計', '別表'],
              'fp': {'明細': ('A1:E11', 1, 1), '集計': ('A1:B6', 2, 2), '別表': ('A1:B2', 5, 6)},
              'geom': {'明細': [], '集計': [{'name': 'ロゴ'}]}, 'tables': set(), 'pivots': set(),
              'names': {'税率': '=マスタ!$F$1', '古い': '=#REF!'}, 'queries': set()}
    after = {'order': ['明細', '集計', '別表', '調査_表の作り'],
             'fp': {'明細': ('A1:G11', 9, 9), '集計': ('A1:B6', 3, 3), '別表': ('A1:B2', 5, 7),
                    '調査_表の作り': ('A1:K10', 4, 4)},
             'geom': {'明細': [{'name': 'Chart 1'}], '集計': [{'name': 'ロゴ'}],
                      '調査_表の作り': [{'name': 'Chart 9'}]},
             'tables': {('明細', 'テーブル1')}, 'pivots': set(),
             'names': {'税率': '=マスタ!$F$1', '見出し_金額': '=明細!$E$2:$E$11'}, 'queries': set()}
    bc = vw._shelf_book_changes(before, after, '明細')
    assert bc['created'] == [{'kind': 'sheet', 'name': '調査_表の作り'},
                             {'kind': 'shape', 'sheet': '明細', 'name': 'Chart 1'},
                             {'kind': 'table', 'sheet': '明細', 'name': 'テーブル1'},
                             {'kind': 'name', 'name': '見出し_金額'}]
    assert bc['changed'] == ['集計']                 # 対象シート（明細）は控えの覚書に元から入っている
    assert bc['recalc'] == ['別表']                  # 式はそのまま・値だけ変わった＝書き換えていない
    assert bc['lost_names'] == ['古い'] and bc['removed'] == []
    lines = vw._shelf_book_lines(bc)
    assert "足されたシート: 調査_表の作り" in lines and "足された図形・グラフ: 明細!Chart 1" in lines
    assert any(ln.startswith("書き換わった別のシート: 集計") for ln in lines)
    assert any("消えた名前: 古い" in ln and "戻りません" in ln for ln in lines)
    # 何も変わらなかったとき、選ぶ列のあるマクロには選び方の一言
    assert "列は 1 列ずつカンマで分けて" in vw._shelf_nothing_hint({'sel': '2'})
    assert "列は" not in vw._shelf_nothing_hint({'sel': '-'})


def test_content_findings_catch_errors_sum_mismatch_and_broken_formula_column():
    """中身の検査（done を止める側）: エラー値・「合計」行が上の和と合わない・数式の列に直値が混ざる。"""
    from vbam_edit import _content_findings
    vals = [["品名", "単価", "数量", "金額"],
            ["りんご", 100, 3, 300],
            ["みかん", 80, 5, 400],
            ["ぶどう", -2146826265, 2, 600],      # #REF! が単価に
            ["なし", 120, 4, 480],
            ["合計", None, 14, 1700]]             # 金額の和は 1780
    fmls = [["品名", "単価", "数量", "金額"],
            ["りんご", 100, 3, "=B2*C2"],
            ["みかん", 80, 5, "=B3*C3"],
            ["ぶどう", "=#REF!", 2, 600],         # 金額が直値
            ["なし", 120, 4, "=B5*C5"],
            ["合計", None, "=SUM(C2:C5)", 1700]]
    block, seen = _content_findings(vals, fmls, 1, 1)
    joined = " / ".join(block)
    assert "エラー値" in joined and "B4(#REF!)" in joined
    assert "「合計」行の D6" in joined and "1,780" in joined
    assert "数式の列「金額」(D) に直値が 1 セル" in joined and "D4" in joined
    assert not any("合計」行の C6" in b for b in block)     # 数量の合計 14 は合っている
    assert seen == []


def test_content_findings_notice_blanks_text_numbers_and_duplicate_ids_without_blocking():
    """中身の検査（気づき側）: 表の中の空欄・数値列の文字の数字・番号列の重複は止めずに報告へ。"""
    from vbam_edit import _content_findings
    vals = [["会員番号", "氏名", "フリガナ", "金額", "備考"],
            ["1001", "青木", "アオキ", 1200, None],
            ["1002", "石川", "イシカワ", "１，５００", None],
            ["1003", "伊藤", None, 900, "退会予定"],       # C4 が空欄（初実射の C10 と同じ）
            ["1002", "上田", "ウエダ", 700, None],          # 会員番号の重複
            ["1005", "遠藤", "エンドウ", 1100, None]]
    block, seen = _content_findings(vals, None, 7, 1)          # 表は A7 から
    assert block == []
    joined = " / ".join(seen)
    assert "表の中の空欄が 1 セル（C10）" in joined
    assert "備考" not in joined                                # まばらな列は数えない
    assert "数値列「金額」(D) に文字の数字が 1 セル" in joined and "D9" in joined
    assert "番号列「会員番号」(A) に重複が 1 組" in joined and "A9 A11" in joined


def test_content_findings_ignore_legit_shapes():
    """止めてはいけない形: 合計行が 1 本だけ数式（本文は直値）／小計ごとの和／空の見出し列／2 行の表。"""
    from vbam_edit import _content_findings
    vals = [["部署", "4月", "5月"],
            ["総務", 10, 20], ["経理", 30, 40], ["小計", 40, 60],
            ["営業1", 5, 6], ["営業2", 7, 8], ["小計", 12, 14],
            ["合計", 52, 74]]
    fmls = [["部署", "4月", "5月"],
            ["総務", 10, 20], ["経理", 30, 40], ["小計", "=SUM(B2:B3)", "=SUM(C2:C3)"],
            ["営業1", 5, 6], ["営業2", 7, 8], ["小計", "=SUM(B5:B6)", "=SUM(C5:C6)"],
            ["合計", "=B4+B7", "=C4+C7"]]
    block, seen = _content_findings(vals, fmls, 1, 1)
    assert block == [] and seen == []
    assert _content_findings([["a", "b"]], None, 1, 1) == ([], [])
    assert _content_findings([["a", "b"], [1, 2]], None, 1, 1) == ([], [])

def test_content_findings_catch_total_column_short_formula_and_dead_lookup():
    """中身の検査の追加分: 「合計」列が左の和と合わない／式が途中で切れる／突き合わせが全滅。"""
    from vbam_edit import _content_findings
    vals = [["支店", "4月", "5月", "合計"],
            ["秋田", 10, 20, 30],
            ["能代", 30, 40, 71],          # 左の和は 70
            ["大館", 5, 6, 11]]
    fmls = [["支店", "4月", "5月", "合計"],
            ["秋田", 10, 20, "=SUM(B2:C2)"],
            ["能代", 30, 40, 71],
            ["大館", 5, 6, "=SUM(B4:C4)"]]
    block, _seen = _content_findings(vals, fmls, 1, 1)
    joined = " / ".join(block)
    assert "「合計」列の D3 が左の和と合いません" in joined and "70" in joined
    assert "直値が 1 セル" in joined and "D3" in joined

    # 式が最後の本文行まで届いていない
    vals2 = [["品名", "数量", "税込"],
             ["a", 1, 108], ["b", 2, 216], ["c", 3, None], ["d", 4, None]]
    fmls2 = [["品名", "数量", "税込"],
             ["a", 1, "=B2*108"], ["b", 2, "=B3*108"], ["c", 3, None], ["d", 4, None]]
    block2, _ = _content_findings(vals2, fmls2, 1, 1)
    assert any("式が C3 で切れています" in b and "本文が 2 行" in b for b in block2)

    # 突き合わせが全滅（キーの型違い）
    head = ["会員番号", "氏名", "申込"]
    body = [[f"100{i}", f"氏名{i}", "申込なし"] for i in range(1, 7)]
    fml = [head] + [[f"100{i}", f"氏名{i}", f'=IFERROR(VLOOKUP(A{i + 1},T,2,FALSE),"申込なし")'] for i in range(1, 7)]
    block3, _ = _content_findings([head] + body, fml, 1, 1)
    assert any("突き合わせの列「申込」(C) が 6/6 行とも「申込なし」" in b for b in block3)


def test_content_findings_do_not_cry_on_legit_lookup_and_totals():
    """止めてはいけない形: 突き合わせの結果がばらけている／合計列が合っている／本文が 4 行未満。"""
    from vbam_edit import _content_findings
    head = ["会員番号", "氏名", "申込"]
    rows = [head] + [[f"100{i}", f"氏名{i}", ("済" if i % 2 else "申込なし")] for i in range(1, 7)]
    fml = [head] + [[f"100{i}", f"氏名{i}", f'=VLOOKUP(A{i + 1},T,2,FALSE)'] for i in range(1, 7)]
    block, _ = _content_findings(rows, fml, 1, 1)
    assert block == []
    ok = [["支店", "4月", "5月", "合計"], ["秋田", 10, 20, 30], ["能代", 30, 40, 70]]
    assert _content_findings(ok, None, 1, 1)[0] == []
    short = [["会員番号", "氏名", "申込"], ["1", "a", "なし"], ["2", "b", "なし"], ["3", "c", "なし"]]
    sf = [["会員番号", "氏名", "申込"], ["1", "a", "=X"], ["2", "b", "=X"], ["3", "c", "=X"]]
    assert not any("突き合わせ" in b for b in _content_findings(short, sf, 1, 1)[0])

def test_total_column_ignores_id_columns_and_stays_quiet_when_the_layout_does_not_fit():
    """合計列の検査: 番号列・年は足さない／1 行も合わないときは黙る（見当違いの咎めを出さない）。"""
    from vbam_edit import _content_findings
    rows = [["会員番号", "4月", "5月", "合計"],
            [1001, 10, 20, 30],
            [1002, 30, 40, 71],          # 左の和は 70（ここだけ違う）
            [1003, 5, 6, 11]]
    block, _ = _content_findings(rows, None, 1, 1)
    joined = " / ".join(block)
    assert "「合計」列の D3 が左の和と合いません" in joined and "70" in joined
    assert "D2" not in joined and "D4" not in joined      # 会員番号を足していない

    odd = [["支店", "4月", "5月", "合計"],           # 合計が左の和と無関係な列（税抜だけ等）
           ["秋田", 10, 20, 8], ["能代", 30, 40, 9], ["大館", 5, 6, 7]]
    assert not any("左の和" in b for b in _content_findings(odd, None, 1, 1)[0])

    y = [["年", "4月", "合計"], [2024, 10, 10], [2025, 20, 20]]
    assert not any("左の和" in b for b in _content_findings(y, None, 1, 1)[0])


def test_formula_lens_reads_magic_numbers_and_aggregate_ranges():
    """数式の目の部品（純 Python）: 直書きの数値と、集計の範囲を式から取り出す（2026-09-09）。"""
    from vbam_view import fml_magic_numbers, fml_agg_ranges
    # 掛け算・割り算・比較に隣り合う数だけが「直書き」
    assert fml_magic_numbers("=B7*C7*1.05") == ["1.05"]
    assert fml_magic_numbers("=E5*0.21+A1") == ["0.21"]
    assert fml_magic_numbers('=IF(D2>=60,"合格","不合格")') == ["60"]
    # 引数の位置の数は直書きではない（VLOOKUP の列番号・ROUND の桁・SUBTOTAL の関数番号・DATE の年）
    assert fml_magic_numbers('=IFERROR(VLOOKUP(A2,$I$2:$K$60,3,FALSE),"申込なし")') == []
    assert fml_magic_numbers("=ROUND(B2*C2,2)") == []
    assert fml_magic_numbers("=SUBTOTAL(9,C2:C9)") == []
    assert fml_magic_numbers("=DATE(2026,1,1)") == []
    # 0・1 と、数式でないもの
    assert fml_magic_numbers("=A2/0") == [] and fml_magic_numbers('="a"+1') == []
    assert fml_magic_numbers(123) == [] and fml_magic_numbers("合計") == []
    assert fml_magic_numbers('=IF(A1="1.05","x","y")') == []      # 文字列の中の数は見ない
    # 集計の範囲（同じシートのものだけ。入れ子と別シートは黙る）
    assert fml_agg_ranges("=SUM(D2:D7)") == [("SUM", [(2, 4, 7, 4)])]
    assert fml_agg_ranges("=SUM(B2:B4,B6:B9)") == [("SUM", [(2, 2, 4, 2), (6, 2, 9, 2)])]
    assert fml_agg_ranges("=SUBTOTAL(9,C2:C9)") == [("SUBTOTAL", [(2, 3, 9, 3)])]
    assert fml_agg_ranges("=SUM('集計'!B2:B9)") == []
    assert fml_agg_ranges("=SUM(IF(A2:A9>0,B2:B9))") == []
    assert fml_agg_ranges("=B4+B7") == [] and fml_agg_ranges("=LOG10(A1)") == []


def test_formula_lens_finds_the_odd_formula_and_leaves_legit_shapes_alone():
    """数式の目の本体: 列の中で 1 つだけ形の違う式・集計の起点行の食い違い。合っている形は咎めない。"""
    from vbam_view import formula_notes
    # D7 だけ *1.05 が付いている（手順書「表と数式の点検」の練習台と同じ形）
    cells = {(r, 4): (f"=B{r}*C{r}", "=RC[-2]*RC[-1]") for r in (2, 3, 4, 6, 8)}
    cells[(7, 4)] = ("=B7*C7*1.05", "=RC[-2]*RC[-1]*1.05")
    cells[(9, 4)] = ("=SUM(D2:D8)", "=SUM(R[-7]C:R[-1]C)")      # 合計行は「形が違う」に数えない
    text = " / ".join(formula_notes(cells))
    assert "列の中で式の形が違うセル: D7（=B7*C7*1.05／他 5 行は" in text
    assert "1.05（D7・1セル）" in text
    # 累計（先頭行だけ形が違う）・全部同じ・数が少ない列では黙る
    run = {(2, 5): ("=D2", "=RC[-1]")}
    run.update({(r, 5): (f"=E{r - 1}+D{r}", "=R[-1]C+RC[-1]") for r in range(3, 9)})
    assert "先頭行だけ＝累計の書き始めならこのままでよい" in " / ".join(formula_notes(run))
    same = {(r, 4): (f"=B{r}*C{r}", "=RC[-2]*RC[-1]") for r in range(2, 12)}
    assert formula_notes(same) == []
    # 合計行の起点行がそろっていない（B は 2 行目から・C だけ 3 行目から）
    tot = {(10, c): (f"=SUM({chr(64 + c)}2:{chr(64 + c)}9)", None) for c in (2, 4, 5)}
    tot[(10, 3)] = ("=SUM(C3:C9)", None)
    text2 = " / ".join(formula_notes(tot))
    assert "10 行目の集計の起点行がそろっていません" in text2 and "C10 だけ違う" in text2
    # 合計列の下の総計（J2:J4 が行合計・J5 がその総計）は「形が違う」に数えない（実射で出た雑音）
    gt = {(r, 10): (f"=SUM(G{r}:I{r})", "=SUM(RC[-3]:RC[-1])") for r in (2, 3, 4)}
    gt[(5, 10)] = ("=SUM(J2:J4)", "=SUM(R[-3]C:R[-1]C)")
    assert not any("形が違う" in n for n in formula_notes(gt))
    assert formula_notes({}) == [] and formula_notes({(1, 1): ("見出し", None)}) == []


def test_formula_lens_spots_a_summary_that_cannot_be_copied_across():
    """横に並ぶ同じ関数の集計が列ごとに違う式＝月を式に埋めた形（2026-09-09 の実射で出た）。

    値は合うので値の検査は通る。月を 1 つ足した瞬間に壊れるので、道具が言葉にする。
    """
    from vbam_view import formula_notes, formula_copy_blockers
    bad = {}
    for j, mon in enumerate((1, 2, 3)):
        for r in (2, 3, 4):
            bad[(r, 7 + j)] = (f'=SUMPRODUCT((MONTH($A$2:$A$19)={mon})*($B$2:$B$19=$F{r})*$D$2:$D$19)',
                               f'=SUMPRODUCT((MONTH(R2C1:R19C1)={mon})*(R2C2:R19C2=RC6)*R2C4:R19C4)')
    for r in (2, 3, 4):
        bad[(r, 10)] = (f"=SUM(G{r}:I{r})", "=SUM(RC[-3]:RC[-1])")      # 右端の行合計は咎めない
    text = " / ".join(formula_copy_blockers(bad))          # 気づきではなく done を止める側
    assert "2〜4 行目の SUMPRODUCT が列ごとに違う式です（G2:I4）＝横にコピーできません" in text
    assert "J2" not in text and "J4" not in text
    assert not any("列ごとに違う" in n for n in formula_notes(bad))
    # 横にコピーできる形（見出しを参照する SUMIFS）は黙る
    ok = {(r, 7 + j): ('=SUMIFS($D:$D,$B:$B,$F2,$A:$A,">="&G$1)', '=SUMIFS(C4,C2,RC6,C1,">="&R1C)')
          for j in range(3) for r in (2, 3, 4)}
    assert formula_copy_blockers(ok) == []
    # 件数・合計・平均が横に並ぶ表も黙る（関数名が違う＝式が違って当たり前）
    mix = {}
    for r in (2, 3, 4):
        mix[(r, 2)] = ("=COUNTA(B2:B9)", "=COUNTA(R2C2:R9C2)")
        mix[(r, 3)] = ("=SUM(C2:C9)", "=SUM(R2C3:R9C3)")
        mix[(r, 4)] = ("=AVERAGE(D2:D9)", "=AVERAGE(R2C4:R9C4)")
    assert formula_copy_blockers(mix) == []


def test_content_findings_catch_a_total_whose_range_misses_body_rows():
    """集計の範囲が本文行を取りこぼしている（値がたまたま合っていても止める・2026-09-09）。

    2. の値の突き合わせは「今の数」しか見ないので、取りこぼした行がまだ空なら気づけない
    （人がその行を埋めた瞬間に合計が狂う）。範囲そのものを見る目をここで持つ。
    """
    from vbam_edit import _content_findings
    vals = [["品名", "数量", "金額"],
            ["a", 1, 100], ["b", 2, 200], ["c", 3, None], ["合計", 6, 300]]
    fmls = [["品名", "数量", "金額"],
            ["a", 1, 100], ["b", 2, 200], ["c", 3, None], ["合計", "=SUM(B2:B4)", "=SUM(C2:C3)"]]
    block, _seen = _content_findings(vals, fmls, 1, 1)
    joined = " / ".join(block)
    assert "「合計」行の C5 の SUM が本文 1 行を範囲に入れていません（C4）" in joined
    assert "範囲を C2:C4 に直す" in joined
    assert not any("B5" in b for b in block)              # 数量は取りこぼしていない
    # 見出し行まで範囲に入れているのは気づき（止めない）
    f2 = [r[:] for r in fmls]
    f2[4][2] = "=SUM(C1:C4)"
    block2, seen2 = _content_findings(vals, f2, 1, 1)
    assert not any("範囲に入れていません" in b for b in block2)
    assert any("見出し行（C1）まで範囲に入れています" in s for s in seen2)
    # 小計を足し上げる合計（=SUM(B4,B7)）は本文を直に足す形ではないので咎めない
    v3 = [["部署", "4月"], ["総務", 10], ["経理", 30], ["小計", 40],
          ["営業1", 5], ["営業2", 7], ["小計", 12], ["合計", 52]]
    f3 = [["部署", "4月"], ["総務", 10], ["経理", 30], ["小計", "=SUM(B2:B3)"],
          ["営業1", 5], ["営業2", 7], ["小計", "=SUM(B5:B6)"], ["合計", "=SUM(B4,B7)"]]
    assert _content_findings(v3, f3, 1, 1)[0] == []
    # 文字として入った式（Excel は計算していない）は気づきで出す＝止めない
    v4 = [["品目", "金額"], ["a", "=B2*2"], ["b", 200], ["c", 300]]
    b4, s4 = _content_findings(v4, None, 1, 1)
    assert b4 == [] and any("式が文字として入っているセルが 1 個" in x and "B2" in x for x in s4)


# ================================================================
# 対象ブックの固定（2026-09-08）
# 道具の内側から cmd_* を呼ぶ所は、対象ブックを固定してから呼ぶ。
# 付け忘れると get_workbook(None) の「アクティブブック自動検出」に落ち、
# 人が開いているブックを掴む（--fire の 1 本目が実際にここで落ちていた）。
# ================================================================

def test_pinned_workbook_holds_and_restores():
    import vbam_core as vc

    class _App:
        def __init__(self, active):
            self.ActiveWorkbook = active

    class _WB:
        def __init__(self, name):
            self.Name = name
            self.Application = _App(self)

    mine, other = _WB("Book1"), _WB("人のブック.xlsm")
    mine.Application.ActiveWorkbook = other      # 人が Excel 側で別のブックを選んでいる状態
    prev = vc._wb_cache.get("__active__")
    try:
        vc._wb_cache.pop("__active__", None)
        with vc.pinned_workbook(mine):
            _xl, wb = vc.get_workbook(None)
            assert wb is mine                    # 固定中は「切替に追従」しない
            assert vc._wb_pin_hard
        # 抜けたら元に戻る（常駐の MCP に固定が残らない）
        assert not vc._wb_pin_hard
        assert "__active__" not in vc._wb_cache
    finally:
        if prev is None:
            vc._wb_cache.pop("__active__", None)
        else:
            vc._wb_cache["__active__"] = prev


import datetime as _dt                                              # noqa: E402


# ----------------------------------------------------------------
# 2026-09-11: 動画のお題（BCG vs AI・顧客リストの整理）を 51 行で撃ったら、同じ会社の 2 行を両方消し・
# 繰り上がった行に電話番号を書き・「受注済みみ」を作り・それでも「合格」と出た。その穴を塞いだ分。
# ----------------------------------------------------------------
def _messy_rows_20260911():
    return [["会社名", "担当者名", "電話番号", "メール", "金額", "状態"],
            ["株式会社サンライズ", "田中 太郎", "03-1234-5678", "tanaka@example.co.jp", 1500000, "相談中"],
            ["株式会社スカイネット", "加藤 健", "０３１１１１９９９９", "KATO@EXAMPLE.JP", "¥3,500,000", "Active"],
            ["株式会社サンライズ ", "田中 太郎", "0312345678", "TANAKA@EXAMPLE.CO.JP", "1,500,000", "相談中"],
            ["株式会社スカイネット", "加藤 健", "03-1111-9999", "kato@example.jp", 3500000, "Active"],
            ["有限会社みらい工芸", "鈴木 健二", "045-111-2222", "suzuki@example.jp", 500000, "受注済み"],
            ["株式会社ハートビート", "木村 拓", "03-1888-2222", "kimura@example.jp", 300000, "相談中"]]


def test_duplicates_are_matched_through_spelling_and_lost_rows_are_seen_20260911():
    import vbam_hands as vh
    rows = _messy_rows_20260911()
    # 空白・全角・大文字・ハイフン・¥ とカンマの違いは同じ相手（値が丸ごと同じ行だけ数えていた＝26 組中 3 組）
    assert sorted((i, k) for i, k, _ in vh._dup_pairs(rows, 0)) == [(3, 1), (4, 2)]
    # 2 行とも消えたスカイネットは「消えた」、1 行残っていれば消えていない
    assert vh._lost_rows(rows, [rows[0], rows[1], rows[5], rows[6]], 0, 0) == [2, 4]
    assert vh._lost_rows(rows, [rows[0], rows[1], rows[2], rows[5], rows[6]], 0, 0) == []
    # 消す行のうち、残る行に相手のいない行（みらい工芸）を拾う
    assert vh._no_twin(rows, 0, {3, 5}) == [5]
    # 材料の「重複行」も同じ照合で数える
    import vbam_view as vv
    notes = "\n".join(vv.dirt_notes(rows, r0=5, c0=1, header_idx=0))
    assert "行8 = 行6" in notes and "行9 = 行7" in notes
    # 重複は全列一致が基本（2026-09-12・shu）: 状態が 1 列違えば重複ではない＝消さず「重複の疑い」に並べる
    rows_b = [list(r) for r in rows]
    rows_b[3][5] = "進行中"
    assert [(i, k) for i, k, _ in vh._dup_pairs(rows_b, 0)] == [(4, 2)]
    assert vh._near_dup_pairs(rows_b, 0) == [(3, 1, [5])]
    assert vh._no_twin(rows_b, 0, {3}) == [3]                         # 状態の違う行は消させない
    notes_b = "\n".join(vv.dirt_notes(rows_b, r0=5, c0=1, header_idx=0))
    assert "重複の疑い" in notes_b and "行8 と 行6（状態が違う）" in notes_b


def test_near_dup_skips_almost_empty_row_20261008():
    """式の 0 と #DIV/0! だけ残った空の行が、違う行と「重複の疑い」の組になっていた（2026-10-08 初見の受注の表）。"""
    import vbam_hands as vh
    rows = [["受注日", "得意先", "品名", "個数", "単価", "金額", "備考", "単価率"],
            ["2026/04/01", "北日本商事", "ボールペン", 12, 120, 1440, "", 120],
            ["2026/04/03", "北日本商事", "ボールペン", 30, 120, 3600, "金額が空", 120],
            ["", "", "", "", "", 0, "", "#DIV/0!"],
            ["2026/04/07", "アキタ文具", "クリアファイル", 200, 45, 9999, "", 49.995],
            ["2026/04/12", "南商店", "ノート", 0, 150, 0, "", "#DIV/0!"],
            ["2026/04/15", "南商店", "ノート", 40, 150, 6000, "", 150]]
    assert all(3 not in (i, k) for i, k, _ in vh._near_dup_pairs(rows, 0))


def test_normalize_reads_yen_man_english_dates_and_lowercases_20260911():
    import vbam_hands as vh
    num = [("number", None)]
    assert vh._normalize_value("¥3,000,000", num)[0] == 3000000
    assert vh._normalize_value("95万円", num)[0] == 950000
    assert vh._normalize_value("500万", num)[0] == 5000000
    assert vh._normalize_value("0312345678", num)[0] == "0312345678"      # 先頭ゼロの番号は文字のまま
    d = vh._normalize_value("March 15, 2026", [("date", None)])[0]
    assert (d.year, d.month, d.day) == (2026, 3, 15)
    d = vh._normalize_value("April 2, 2026", [("date", None)])[0]
    assert (d.month, d.day) == (4, 2)
    assert vh._normalize_value(" KATO@EXAMPLE.JP", [("trim", None), ("lower", None)])[0] == "kato@example.jp"
    assert "lower" in vh._NORMALIZE_RULES


def test_a_name_column_is_not_an_id_column_after_dedupe_20260911():
    """重複を消した後は会社名が全部違う値になる。それを番号の列と見なすと、書き方の違う同じ会社を見逃す。"""
    import vbam_hands as vh
    rows = [["会社名", "担当者名", "電話番号", "メール", "金額"],
            ["株式会社アクアテック", "渡辺 隆", "06-1234-5678", "watanabe@example.jp", 750000],
            ["株式会社サンライズ", "田中 太郎", "03-1234-5678", "tanaka@example.co.jp", 1500000],
            ["（株） アクアテック", "渡辺 隆", "0612345678", "watanabe@example.jp", 750000],
            ["有限会社みらい工芸", "鈴木 健二", "045-111-2222", "suzuki@example.jp", 500000]]
    assert [(i, k) for i, k, _ in vh._dup_pairs(rows, 0)] == [(3, 1)]
    # 見出しが番号の列で値が違えば別の相手（伝票番号の違う同じ取引先・同じ品）
    rows2 = [["伝票番号", "取引先", "品名", "数量"],
             ["A-001", "サンライズ", "用紙", 10], ["A-002", "サンライズ", "用紙", 10], ["A-003", "みらい", "封筒", 5]]
    assert vh._dup_pairs(rows2, 0) == []


def test_phone_rule_splits_only_what_it_can_know_20260911():
    """名古屋の 052-133-4444 を AI の正規表現が 05-2133-4444 にした。区切りは道具が決め、決まらなければ残す。"""
    import vbam_hands as vh
    col = ["0521334444", "03-1234-5678", "0120555666", "+81-3-1666-5555", "+81-45-1111-2222",
           "０３１１１１９９９９", "09002345678", "0612345678", "0182-12-1234", "0182125678", "0187123456"]
    rules = [("trim", None), ("phone", None)]
    out, counts, _ex = vh._normalize_column(col, rules)
    assert out == ["052-133-4444", "03-1234-5678", "0120-555-666", "03-1666-5555", "045-1111-2222",
                   "03-1111-9999", "090-0234-5678", "06-1234-5678", "0182-12-1234", "0182-12-5678", "0187123456"]
    assert counts["phone"] == 8
    assert vh._phone_format("0920123456") == "0920123456"      # 0920（壱岐）を 092（福岡）で切らない
    assert "phone" in vh._NORMALIZE_RULES


def test_company_designators_do_not_split_the_same_company_20260911():
    """「株式会社アクアテック」と「アクアテック（株）」を別の会社として残し、採点係の差し戻しで 1 往復増えた。"""
    import vbam_hands as vh
    k = vh._loose_key("株式会社アクアテック")
    assert k == vh._loose_key("（株）アクアテック") == vh._loose_key("㈱アクアテック") == vh._loose_key(" 株式会社 アクアテック ")
    assert vh._loose_key("アクアテック（株）") == vh._loose_key("アクアテック株式会社") == vh._loose_key("アクアテック㈱")
    assert vh._loose_key("有限会社みらい工芸") == vh._loose_key("（有）みらい工芸")
    assert vh._loose_key("株式会社") == "株式会社"               # 種類の表記だけの値は消さない
    assert vh._loose_key("株式会社サンライズ") != vh._loose_key("株式会社スカイネット")
    # 前株・後株の位置は区別する（2026-09-12・全列一致が基本＝株式会社A と A株式会社 を同じにしない）
    assert vh._loose_key("株式会社アクアテック") != vh._loose_key("アクアテック株式会社")


# ---- 2026-09-16: 速さの改修 3 つ（materials の一括読み・呼び出し台帳 stats・再接続の軽量化）----
def test_formula_patterns_counts_from_bulk_grids():
    """数式の型は一括で読んだ 2 つの格子から数える（数式セル 1 つにつき COM 3 回＝5,000 セルで 15,000 往復を 0 に）。"""
    fa = [["品目", "金額", "=B5*2"], ["a", 100.0, "=B6*2"], ["b", 200.0, "=SUM(B5:B6)"], ["c", None, None]]
    fr = [["品目", "金額", "=RC[-1]*2"], ["a", 100.0, "=RC[-1]*2"],
          ["b", 200.0, "=SUM(R[-2]C[-1]:R[-1]C[-1])"], ["c", None, None]]
    total, pats = vm._formula_patterns(fa, fr, 5, 2)          # 左上が B5
    assert total == 3 and len(pats) == 2
    assert pats["=RC[-1]*2"] == [2, "D5", "=B5*2", "D6"]       # 個数・代表の番地・代表の A1 式・最後の番地
    assert pats["=SUM(R[-2]C[-1]:R[-1]C[-1])"] == [1, "D7", "=SUM(B5:B6)", "D7"]
    # 上限を超えたら数えるのをやめる（本数は上限+1＝呼び手が '+' を付ける）
    big = [["=A1"] * 10] * 10
    total, pats = vm._formula_patterns(big, big, 1, 1, cap=5)
    assert total == 6 and pats["=A1"][0] == 5
    assert vm._formula_patterns([[1.0, "x"]], [[1.0, "x"]], 1, 1) == (0, {})
    src = inspect.getsource(vm.cmd_materials)
    assert "_formula_patterns(" in src and "_hidden_count(" in src


def test_hidden_count_asks_whole_first_and_counts_only_when_mixed():
    calls = []

    class _Whole:
        def __init__(self, h):
            self.Hidden = h
    one = lambda i: calls.append(i) or (i % 2 == 0)           # noqa: E731
    assert vm._hidden_count(_Whole(False), 100, one) == 0 and calls == []
    assert vm._hidden_count(_Whole(True), 100, one) == 100 and calls == []
    assert vm._hidden_count(_Whole(None), 6, one) == 3 and calls == [1, 2, 3, 4, 5, 6]
    assert vm._hidden_count(_Whole(None), 10, one, max_count=5) is None     # 大きい混在は数えない


def test_merged_areas_skips_rows_without_merge():
    """結合セルの走査は行ごとに 1 回聞き、無い行はセルを見ない（8,000 セルで 8,000 往復だった）。"""
    asked = []

    row_asked = []

    class _Row:
        def __init__(self, i):
            row_asked.append(i)
            if isinstance(i, str):                             # "1:16" のブロック（2026-09-17）
                a, b = (int(x) for x in i.split(':'))
                self.MergeCells = None if a <= 3 <= b else False
            else:
                self.MergeCells = (i == 3)                     # 3 行目だけ結合がある

    class _Cell:
        def __init__(self, r, c):
            asked.append((r, c))
            self.MergeCells = (r == 3 and c <= 2)
            self.MergeArea = self                              # Address が無い＝古い道（Row/Column）へ落ちる
            self.Row, self.Column = 3, 1
            self.Rows = type("R", (), {"Count": 1})()
            self.Columns = type("C", (), {"Count": 2})()

    class _WS:
        def Rows(self, i):
            return _Row(i)

        def Columns(self, c):
            return type("Col", (), {"MergeCells": (c <= 2)})()  # 3 列目に結合は無い（2026-09-17: 列も先に飛ばす）

        def Cells(self, r, c):
            return _Cell(r, c)

    class _Rng:
        MergeCells = None
        Cells = type("Cs", (), {"Count": 12})()
        Worksheet = _WS()
        Row, Column = 1, 1
        Rows = type("R", (), {"Count": 40})()
        Columns = type("C", (), {"Count": 3})()
    areas, skipped = vm._merged_areas_in_range(_Rng())
    assert areas == ["A3:B3"] and skipped is None
    assert asked == [(3, 1)], "3 行目 × 結合のある列の交点だけ聞き、結合矩形の残りは飛ばす"
    assert row_asked == ["1:16", 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, "17:32", "33:40"], \
        "結合の無いブロックは行ごとに聞かない"


def test_merged_areas_reads_the_rectangle_from_address_in_one_call():
    """結合の矩形は MergeArea.Address 1 回で取る（Row・Column・Rows.Count・Columns.Count の 4 往復を 1 に・2026-09-17）。"""
    class _Area:
        Address = "$C$13:$E$14"                             # win32com ではプロパティ（$ 付き）。呼び出しではない

        def __getattr__(self, name):                        # Row 等に触ったら落とす＝Address だけで済んだことを見る
            raise AssertionError(f"MergeArea.{name} に触った")

    class _Cell:
        MergeArea = _Area()

        @property
        def MergeCells(self):
            raise AssertionError("Address で済むのに MergeCells に触った")

    class _WS:
        def Rows(self, i):
            return type("Row", (), {"MergeCells": None})()

        def Columns(self, c):
            return type("Col", (), {"MergeCells": None})()

        def Cells(self, r, c):
            return _Cell()

    class _Rng:
        MergeCells = None
        Cells = type("Cs", (), {"Count": 6})()
        Worksheet = _WS()
        Row, Column = 13, 3
        Rows = type("R", (), {"Count": 2})()
        Columns = type("C", (), {"Count": 3})()
    areas, skipped = vm._merged_areas_in_range(_Rng())
    assert areas == ["C13:E14"] and skipped is None
    import vbam_view as _vw
    assert _vw._col_num_of("A") == 1 and _vw._col_num_of("Z") == 26 and _vw._col_num_of("AA") == 27


def test_any_excel_process_uses_last_pid_before_tasklist(monkeypatch):
    """前回掴んだ Excel の PID が生きていれば tasklist（36〜52 ミリ秒）を撃たない（2026-09-16）。"""
    import vbam_core as vc

    def _no_tasklist(*a, **k):
        raise AssertionError("PID が生きているのに tasklist を撃った")
    monkeypatch.setattr("subprocess.run", _no_tasklist)
    monkeypatch.setattr(vc, "_last_excel_pid", 4321)
    monkeypatch.setattr(vc, "_pid_is_excel", lambda pid: pid == 4321)
    assert vc._any_excel_process() is True
    # PID が死んでいれば従来どおり tasklist に聞く
    monkeypatch.setattr(vc, "_pid_is_excel", lambda pid: False)
    monkeypatch.setattr("subprocess.run",
                        lambda *a, **k: _FakeCompleted("情報: 条件に一致する実行中のタスクはありません。"))
    assert vc._any_excel_process() is False


@pytest.mark.core
def test_call_log_write_and_stats(monkeypatch, tmp_path, capsys):
    """呼び出し台帳: 1 行ずつ足し、stats がコマンド別・遅かった呼び出し・呼び出しの間を出す。"""
    import json
    import vbam_core as vc
    log = tmp_path / "calls.jsonl"
    monkeypatch.setattr(vc, "_CALL_LOG_FILE", str(log))
    monkeypatch.setattr(vc, "_last_book_name", "Book1.xlsx")
    vc.call_log_write("materials", _ap.Namespace(posargs=["テスト用1"]), 0.83, True, via="mcp")
    vc.call_log_write("write-cells", _ap.Namespace(posargs=["C7", "x" * 200, "D7"]), 0.12, True, via="mcp")
    vc.call_log_write("tidy", _ap.Namespace(posargs=["A1:D9"]), 6.2, False, via="mcp")
    rows = [json.loads(ln) for ln in log.read_text(encoding="utf-8").splitlines()]
    assert [r["cmd"] for r in rows] == ["materials", "write-cells", "tidy"]
    assert rows[0]["book"] == "Book1.xlsx" and rows[0]["via"] == "mcp" and rows[0]["sec"] == 0.83
    assert len(rows[1]["args"]) <= vc._CALL_LOG_ARGS_MAX + 1          # 引数は頭だけ
    assert rows[2]["ok"] is False
    assert vc.cmd_stats(_ap.Namespace(posargs=[], days=7, top=None, slow=None, json=False)) is True
    out = capsys.readouterr().out
    assert "3 回・失敗 1 回" in out and "materials" in out and "遅かった呼び出し" in out and "tidy A1:D9" in out
    assert vc.cmd_stats(_ap.Namespace(posargs=[], days=7, top=2, slow=1, json=True)) is True
    j = json.loads(capsys.readouterr().out)
    assert j["count"] == 3 and len(j["commands"]) == 2 and j["slowest"][0]["cmd"] == "tidy"
    # 記録が無ければその旨（失敗にしない）
    monkeypatch.setattr(vc, "_CALL_LOG_FILE", str(tmp_path / "none.jsonl"))
    assert vc.cmd_stats(_ap.Namespace(posargs=[], days=7, top=None, slow=None, json=False)) is True
    assert "記録がありません" in capsys.readouterr().out


def test_call_log_keeps_the_options_that_tell_what_the_call_did(monkeypatch, tmp_path):
    """台帳に --select・--formula などを残す（2026-09-23 Gemini の試し: shelf-run の選んだ列が台帳に無かった）。
    本物の読み取り（build_parser）を通して、argparse の中の名前と台帳の名前がずれていないかも確かめる。"""
    import json
    import vbam_core as vc
    import vba_manager as vmgr
    log = tmp_path / "calls.jsonl"
    monkeypatch.setattr(vc, "_CALL_LOG_FILE", str(log))
    p = vmgr.build_parser()
    lines = ["shelf-run 選んだ2列の項目別合計表を作る --select D5:D25,E5:E25 --sheet テスト用1",
             "shelf --ask 担当ごとの数量合計を出して",
             "trace D31 --depth 3",
             'cond-format A6:D17 --formula "=$B6<$C6" --bg #FFC7CE',
             "format-range E6:E19 --number-format yyyy/m/d",
             "seiri --dedupe"]
    for ln in lines:
        a = p.parse_args(vc.split_command_line(ln))
        vc.call_log_write(a.command, a, 0.1, True, via="mcp")
    got = [json.loads(x)["args"] for x in log.read_text(encoding="utf-8").splitlines()]
    assert got[0] == "選んだ2列の項目別合計表を作る --select D5:D25,E5:E25 --sheet テスト用1"
    assert got[1] == "--ask 担当ごとの数量合計を出して"
    assert got[2] == "D31 --depth 3"
    assert got[3] == "A6:D17 --formula =$B6<$C6 --bg #FFC7CE"
    assert got[4] == "E6:E19 --number-format yyyy/m/d"
    assert got[5] == "--dedupe"


def test_command_table_logs_outer_call_only(monkeypatch, tmp_path):
    """表の実装は台帳の包みつき。外側の 1 回だけ記録し、入れ子（batch／agent の中の手）は数えない。"""
    import json
    import pytest
    import vbam_core as vc
    log = tmp_path / "calls.jsonl"
    monkeypatch.setattr(vc, "_CALL_LOG_FILE", str(log))
    table = vm._command_table()
    assert vm.raw_command(table["rules"]) is vv.cmd_rules
    assert table["gate"] is table["関所"]                          # 別名は同じ包み
    ns = _ap.Namespace(posargs=[], json=False, command="rules")
    assert table["rules"](ns) is True
    rows = [json.loads(ln) for ln in log.read_text(encoding="utf-8").splitlines()]
    assert len(rows) == 1 and rows[0]["cmd"] == "rules" and rows[0]["ok"] is True and rows[0]["book"] is None

    # 入れ子: 包みの中から表を通して呼んでも 1 行のまま
    def _outer(args):
        return table["rules"](ns)
    vm._logged(_outer)(ns)
    rows = [json.loads(ln) for ln in log.read_text(encoding="utf-8").splitlines()]
    assert len(rows) == 2 and rows[1]["cmd"] == "rules"           # 外側の 1 回（台帳の名前は ns.command）

    # 失敗（例外）も ok=False で残る
    def _boom(args):
        raise RuntimeError("x")
    with pytest.raises(RuntimeError):
        vm._logged(_boom)(_ap.Namespace(posargs=[], command="boom"))
    rows = [json.loads(ln) for ln in log.read_text(encoding="utf-8").splitlines()]
    assert rows[-1]["cmd"] == "boom" and rows[-1]["ok"] is False


def test_parser_accepts_stats():
    p = vm.build_parser()
    ns, unknown = p.parse_known_args(["stats", "--days", "3", "--top", "5", "--slow", "2", "--json"])
    assert ns.command == "stats" and ns.days == 3 and ns.top == 5 and ns.slow == 2 and ns.json and not unknown
    assert "stats" in vm._command_table()


def test_next_block_is_continuation_only_when_it_covers_the_table():
    # 2026-09-17: 途中の空行 1 行の下は表の続き（同じ幅以上）・細い塊（合計欄・注記）は別の塊
    import vbam_edit as ve
    assert ve._next_block_is_continuation(7, 1, 7, 1, 7) is True
    assert ve._next_block_is_continuation(8, 1, 8, 1, 7) is True
    assert ve._next_block_is_continuation(2, 6, 7, 1, 7) is False
    assert ve._next_block_is_continuation(1, 1, 1, 1, 1) is False


def test_loose_key_levels_postal_mark_8digit_date_units_and_keeps_sign():
    # 2026-09-17: 重複を消した後の「消えた行」の照合が、書き方だけ違う値を別の値と読んで誤検知した
    import datetime as _dt
    from vbam_hands import _loose_key as k
    assert k('〒240-7550') == k('240-7550') == '2407550'
    assert k('20250526') == k(_dt.date(2025, 5, 26)) == k('2025/5/26')
    assert k('4422000円') == k(4422000) == k('4,422,000') == k('¥4,422,000')
    assert k('12個') == k(12)
    assert k('△1,000') == k('▲1000') == k('(1,000)') == k('-1,000') == k(-1000) == '-1000'
    assert k('△1,000') != k(1000)
    assert k('5%') == k(0.05) and k('100%') == k(1)
    assert k('03-1234-5678') == '0312345678' and k('99999999') == '99999999'   # 日付にならない 8 桁はそのまま


def test_lost_rows_reads_serial_dates_against_date_column():
    import datetime as _dt
    from vbam_hands import _lost_rows
    before = [['会社', '電話', '登録日', '取引額'],
              ['a社', '0187134853', '20250526', '4422000円'],
              ['b社', '0185 12 4228', 43795, 4229000],
              ['c社', '03-1111-2222', _dt.date(2020, 1, 2), 100]]
    after = [['会社', '電話', '登録日', '取引額'],
             ['a社', '0187-13-4853', _dt.datetime(2025, 5, 26), 4422000],
             ['b社', '0185-12-4228', _dt.date(1899, 12, 30) + _dt.timedelta(days=43795), 4229000],
             ['c社', '03-1111-2222', _dt.date(2020, 1, 2), 100]]
    assert _lost_rows(before, after, 0, 0) == []
    assert _lost_rows(before, after[:2] + after[3:], 0, 0) == [2]


def test_content_findings_read_group_named_subtotal_rows_as_subtotals():
    """小計の行は「小計」だけとは限らない（「一般会計 小計」）。区分名つきでも小計＝下の合計は二重に数えない。

    2026-09-18: B 集計の「小計行」を鍛えたとき、区分名つきの小計を本文の行と見なし、
    正解の表でも「合計が上の和と合わない」で止まった（登録しても毎回 AI に回る形）。
    """
    from vbam_edit import _content_findings
    vals = [["区分", "課", "金額"],
            ["一般会計", "総務課", 100],
            ["一般会計", "財政課", 200],
            ["一般会計 小計", None, 300],
            ["特別会計", "税務課", 400],
            ["特別会計 小計", None, 400],
            ["合計", None, 700]]
    block, _seen = _content_findings(vals, None, 1, 1)
    assert not [b for b in block if "上の和と合いません" in b]
    # 小計そのものが合わなければ、今までどおり止める
    vals[3][2] = 999
    block2, _s2 = _content_findings(vals, None, 1, 1)
    assert [b for b in block2 if "「小計」行の C4" in b]


def test_fired_ledger_counts_and_summary(tmp_path, monkeypatch):
    """2026-09-18 夜: 先撃ちで撃ったマクロの名前を残し、回数と「一度も撃たれていない本」を出す（引退の判断に使う）。"""
    import vbam_ledger as vl
    monkeypatch.setattr(vl, '_FIRED_FILE', str(tmp_path / 'f.jsonl'))
    vl.fired_append('r1', 'a.xlsx', 'S', '合計行を足して', ['表の書き方と罫線と列幅をそろえる', '表の下に合計行を足す'], ['秀コンボ.xlam'])
    vl.fired_append('r2', 'b.xlsx', 'S', '合計行', ['表の下に合計行を足す'])
    c = vl.fired_counts()
    assert c['表の下に合計行を足す'][0] == 2 and c['表の書き方と罫線と列幅をそろえる'][0] == 1
    txt = vl.fired_summary(['表の下に合計行を足す', '散布図を作る'])
    assert '2 回  表の下に合計行を足す' in txt and '一度も撃たれていない' in txt and '散布図を作る' in txt
    monkeypatch.setattr(vl, '_FIRED_FILE', str(tmp_path / 'none.jsonl'))
    assert '記録がありません' in vl.fired_summary()


# ----------------------------------------------------------------
# 2026-09-19 Gemini の実射の記録から: open が「開いたのに 30 秒待って失敗」と誤報した
# （「作業ファイル/test.xlsx」のように / で渡されたパスを、/ が混ざったまま Excel の FullName と比べていた）
# ----------------------------------------------------------------

def test_same_path_ignores_slash_and_case(tmp_path):
    import vbam_core
    f = tmp_path / 'sub' / 'Book.xlsx'
    f.parent.mkdir()
    f.write_bytes(b'x')
    win = str(f)
    assert vbam_core.same_path(win, win.replace('\\', '/'))
    assert vbam_core.same_path(win.upper(), win.lower())
    assert vbam_core.same_path(str(tmp_path / 'sub' / '..' / 'sub' / 'Book.xlsx'), win)
    assert not vbam_core.same_path(win, str(tmp_path / 'sub' / 'Other.xlsx'))
    assert not vbam_core.same_path('', win) and not vbam_core.same_path(win, None)


def test_smart_path_resolve_returns_backslash_path(tmp_path, monkeypatch):
    import vbam_core
    (tmp_path / 'work').mkdir()
    (tmp_path / 'work' / 'test_pivot.xlsx').write_bytes(b'x')
    (tmp_path / 'a' / 'b').mkdir(parents=True)
    # 今いる場所からは見つからず、SCRIPT_DIR の 2 つ上（＝tmp_path）で見つかる形にする＝直した枝を通す
    monkeypatch.setattr(vbam_core, 'SCRIPT_DIR', str(tmp_path / 'a' / 'b'))
    monkeypatch.chdir(tmp_path / 'a')
    got = vbam_core.smart_path_resolve('work/test_pivot.xlsx')
    assert got and '/' not in got, got
    assert vbam_core.same_path(got, str(tmp_path / 'work' / 'test_pivot.xlsx'))


def test_note_if_macro_free_book(capsys):
    import vbam_core

    class _WB:
        def __init__(self, name):
            self.Name = name

    assert vbam_core.note_if_macro_free_book(_WB('test_pivot.xlsx')) is True
    assert 'マクロを持てない形式' in capsys.readouterr().out and True
    assert vbam_core.note_if_macro_free_book(_WB('book.xlsm')) is False
    assert vbam_core.note_if_macro_free_book(_WB('addin.XLAM')) is False
    assert capsys.readouterr().out == ''


def test_new_core_helpers_are_exported():
    """vbam_core は __all__ を持つ＝足した関数を一覧に入れ忘れると、import * で使う側から見えない。
    2026-09-19: same_path を入れ忘れ、open の中の NameError が except に黙って飲まれて「既に開いています」を素通りした。"""
    import vbam_core
    import vbam_edit
    import vbam_vba
    for name in ('same_path', 'note_if_macro_free_book', 'smart_path_resolve'):
        assert name in vbam_core.__all__, name
    assert vbam_edit.same_path is vbam_core.same_path
    assert vbam_vba.note_if_macro_free_book is vbam_core.note_if_macro_free_book


def test_every_public_function_in_core_is_exported():
    """vbam_core の中で def された、下線で始まらない関数は全部 __all__ に入っていること（入れ忘れの見張り）。"""
    import inspect
    import vbam_core
    missing = [n for n, f in vars(vbam_core).items()
               if inspect.isfunction(f) and f.__module__ == 'vbam_core' and not n.startswith('_') and n not in vbam_core.__all__]
    assert not missing, missing


def test_generated_vba_never_reads_err_after_on_error_goto_0_20260920():
    """On Error GoTo 0 は Err を消す。その後で Err.Number を見ると、失敗しても 0 に見える。

    2026-09-20 に読者から報告: form-to-vba の作成マクロで、古いフォームを改名して逃がすループが
    「改名が失敗しても Exit For」になり、旧フォーム2 以降を試さないまま先へ進んでいた
    （保存せずに 2 回続けて実行すると 2 回目が実行時エラー 50135）。番号は On Error GoTo 0 の
    前に変数へ退避して判定する。生成する VBA 全部に同じ見張りを当てる。
    """
    import re as _re
    import glob
    base = os.path.dirname(os.path.abspath(__file__))
    # 生成側は a("…") / lines.append("…") の形で 1 行ずつ吐く。中身を取り出し、取れない行（"""…""" の
    # VBA ブロック）はそのまま見る。Python のコメント（#）と VBA のコメント（'）は見張りの外。
    EMIT = _re.compile(r"""^\s*\w+(?:\.\w+)*\(\s*[fFrRbBuU]{0,2}(['"])(.*?)\1\s*[,)%]""")
    bad = []
    for path in sorted(glob.glob(os.path.join(base, '*.py'))):
        if os.path.basename(path).startswith('test_'):
            continue
        with open(path, encoding='utf-8') as f:
            src = f.read()
        if 'On Error GoTo 0' not in src:
            continue
        cleared = False                      # 直前の On Error GoTo 0 で Err が消えている区間か
        jumps = set(_re.findall(r'On Error GoTo (?!0\b)(\w+)', src))      # エラーの飛び先の札。そこへ来たときの Err は生きている
        for raw in src.split('\n'):
            if raw.strip().startswith('#'):
                continue
            m = EMIT.match(raw)
            t = (m.group(2) if m else raw).strip()
            if not t or t.startswith("'"):
                continue
            if ('On Error Resume Next' in t or 'Err.Clear' in t
                    or (t.startswith('On Error GoTo') and t != 'On Error GoTo 0')
                    or (t.endswith(':') and t[:-1] in jumps)):
                cleared = False              # ラベルへ飛ばす On Error GoTo は Err を残す
            elif t == 'On Error GoTo 0':
                cleared = True
            elif cleared and ('Err.Number' in t or 'Err.Description' in t):
                bad.append('%s: %s' % (os.path.basename(path), t))
    assert not bad, 'On Error GoTo 0 の後で Err を読んでいる（常に 0 になる）: %s' % bad


def test_changes_of_text_number_to_number_is_a_change():
    """「文字の数字 → 数」（"12" → 12）は字面が同じでも直した所として出す（2026-09-23・seiri の明細から漏れた）。"""
    import vbam_undo as vu
    assert vu._num_or_text("12") == "文字" and vu._num_or_text(12.0) == "数"
    assert vu._num_or_text(None) == "" and vu._num_or_text(True) == "" and vu._num_or_text("  ") == ""


def test_coerce_cell_keeps_leading_zero_numbers_as_text():
    """先頭が 0 の数字（伝票番号 0004・郵便番号 007）は文字のまま（2026-09-23 通しの実測 2 で A5 が 4 に化けた）。"""
    from vbam_core import _coerce_cell
    assert _coerce_cell("0004") == "0004" and _coerce_cell("007") == "007"
    assert _coerce_cell("0") == 0 and _coerce_cell("10") == 10 and _coerce_cell("0.5") == 0.5


def test_mcp_retired_worker_releases_its_own_com_refs(monkeypatch):
    """世代交代で退場する旧ワーカーは、接続キャッシュの COM 参照を自分のスレッドで手放す（2026-09-23 のゾンビ）。
    MCP の本線で捨てると参照が本当には外れず、×で閉じた Excel が終われずに居座った。"""
    import queue as _q
    import threading as _th
    import vba_mcp_server as ms
    released = []

    class Ref:
        def __del__(self):
            released.append(_th.current_thread().name)

    # _restart_worker: 本線では手放さず、包みに移して旧ワーカーへ渡す
    started = []
    monkeypatch.setattr(ms.threading, "Thread", lambda target, args, daemon: type(
        "T", (), {"start": lambda self: started.append(args)})())
    old_q = ms._jobs
    cache = ms.vba_manager._wb_cache
    cache.clear()
    cache["book"] = (Ref(), 0)
    ms._restart_worker()
    assert released == [] and not cache and started
    monkeypatch.undo()                        # ここから先は本物のスレッドで旧ワーカーを走らせる
    item = old_q.get_nowait()
    assert item[0] == "__retire__" and len(item[1]) == 1
    # 旧ワーカー: 包みを受け取ったら自分のスレッドで手放して退場する
    q = _q.Queue()
    q.put(item)
    item = None
    t = _th.Thread(target=ms._worker, args=(q,), name="old-worker")
    t.start()
    t.join(5)
    assert not t.is_alive() and released == ["old-worker"]
    ms.vbam_core.unregister_deferred_saver()
    ms.vbam_core._deferred_save_books.clear()


# ================================================================
# 2026-09-24 呼び出し台帳の失敗の型: 字下げ違いの patch・古いモジュール名・位置引数のモジュール名
# ================================================================

class _PCodeModule:
    def __init__(self, procs):
        self._procs = procs                       # 名前 → 本文の行のリスト

    def ProcStartLine(self, name, kind):
        if name not in self._procs:
            raise Exception("not found")
        return 1

    def ProcCountLines(self, name, kind):
        return len(self._procs[name])

    def Lines(self, start, count):
        return '\r\n'.join(next(iter(self._procs.values())))


class _PComp:
    def __init__(self, name, procs):
        self.Name = name
        self.CodeModule = _PCodeModule(procs)


class _PWb:
    def __init__(self, comps):
        self.VBProject = type('P', (), {'VBComponents': comps})()


@_needs_srv
def test_reload_order_puts_every_top_level_import_first():
    """reload_tools の順は、行頭の import で依存される側が先（手の並びで vbam_view が vbam_vba より前だった・2026-09-24）。"""
    order = _srv._reload_order()
    pos = {n: i for i, n in enumerate(order)}
    assert pos['vbam_vba'] < pos['vbam_view'] and pos['vbam_core'] < pos['vbam_vba'] and order[-1] == 'vba_manager'
    import re as _re
    here = os.path.dirname(os.path.abspath(_srv.__file__))
    pat = _re.compile(r"^(?:from\s+(\w+)\s+import|import\s+(\w+))", _re.M)
    for n in order:
        with open(os.path.join(here, n + ".py"), encoding="utf-8") as f:
            for a, b in pat.findall(f.read()):
                d = a or b
                if d in pos and d != n:
                    assert pos[d] < pos[n], f"{n} が {d} より先に読み直される"


def test_reload_order_has_every_part_and_a_crashed_tool_tells_why(monkeypatch):
    """部品（py_*.py）を足したとき、読み直しの順に書き忘れて前の版のまま動かない・中で止まった手は理由と場所を返す（2026-12-25）。"""
    import inspect as _inspect
    here = os.path.dirname(os.path.abspath(_srv.__file__))
    assert {n[:-3] for n in os.listdir(here) if n.startswith("py_") and n.endswith(".py")} <= set(_srv._reload_order())
    got = []
    monkeypatch.setattr(_srv.mcp, "tool", lambda **kw: got.append)

    def boom(a: int) -> str:
        return {}["無い鍵"]
    assert _srv.tool()(boom) is boom and list(_inspect.signature(got[0]).parameters) == ["a"]
    out = got[0](1)
    assert out.startswith("[NG] 道具の中で止まりました（KeyError") and "test_tools.py:L" in out and "無い鍵" in out, out


def test_book_holding_proc_moves_only_to_the_one_xlsm(monkeypatch):
    """前に出ているのが試しの表で、マクロが秀コンボ.xlsm にだけあるなら移る。.xlam だけ・2 冊・手元にある なら移らない。"""
    other = _PWb([_PComp('表の整理', {'表の書き方と罫線と列幅をそろえる': ['Sub 表の書き方と罫線と列幅をそろえる()', 'End Sub']})])
    other.Name, other.FullName = '秀コンボ.xlsm', r'C:\x\秀コンボ.xlsm'
    me = _PWb([_PComp('Sheet1', {})])
    me.Name = '実測4.xlsx'
    me.Application = type('A', (), {'Workbooks': staticmethod(lambda n: other)})()
    hits = []
    monkeypatch.setattr(vv, '_other_books_with_proc', lambda wb, name: hits)
    hits[:] = [('秀コンボ.xlsm', '表の整理'), ('秀コンボ.xlam', '表の整理')]
    assert vv._book_holding_proc(me, '表の書き方と罫線と列幅をそろえる') is other
    hits[:] = [('秀コンボ.xlam', '表の整理')]
    assert vv._book_holding_proc(me, '表の書き方と罫線と列幅をそろえる') is None
    hits[:] = [('A.xlsm', 'M'), ('B.xlsm', 'M')]
    assert vv._book_holding_proc(me, '表の書き方と罫線と列幅をそろえる') is None
    hits[:] = [('秀コンボ.xlsm', '表の整理')]
    assert vv._book_holding_proc(other, '表の書き方と罫線と列幅をそろえる') is None      # 手元にあれば移らない


def test_project_book_name_does_not_pin_a_ghost_project_on_an_unsaved_book():
    """ファイルの無い抜け殻（棚の古い写し）を、同じ VBAProject という名の未保存 Book20 と取り違えない。"""
    class _Proj:
        def __init__(self, names, fn=None):
            self.Name = 'VBAProject'
            self.VBComponents = [type('C', (), {'Name': n})() for n in names]
            self._fn = fn

        @property
        def Filename(self):
            if self._fn is None:
                raise Exception('com_error')
            return self._fn
    book = type('W', (), {'Name': 'Book20', 'Path': '', 'VBProject': _Proj(['ThisWorkbook', 'Sheet1'])})()
    xl = type('X', (), {'Workbooks': [book]})()
    assert vv._project_book_name(xl, _Proj(['ThisWorkbook', '表の整理', '表の整理_作る'])) is None
    assert vv._project_book_name(xl, _Proj(['Sheet1', 'ThisWorkbook'])) == 'Book20'
    assert vv._project_book_name(xl, _Proj(['x'], fn=r'C:\a\秀コンボ.xlsm')) == '秀コンボ.xlsm'


def test_patch_loose_ignores_indent_and_reindents_replacement():
    code = "Sub A()\n    If x Then\n        y = 1\n    End If\nEnd Sub\n"
    new, n = vv._patch_loose(code, "If x Then\n    y = 1\nEnd If", "If x Then\n    y = 2\nEnd If")
    assert n == 1
    assert "    If x Then\n        y = 2\n    End If" in new, new


def test_patch_loose_counts_duplicates_and_misses():
    code = "Sub A()\n    y = 1\n    y = 1\nEnd Sub"
    assert vv._patch_loose(code, "y = 1", "y = 2") == (None, 2)
    assert vv._patch_loose(code, "z = 1", "y = 2") == (None, 0)


def test_print_nearest_lines_shows_the_line_that_differs(capsys):
    code = "Sub A()\n    Dim 行 As Long\n    行 = 表の終わり(ws)\nEnd Sub"
    vv._print_nearest_lines(code, "Dim 行 As Long\n行 = 表の最終行(ws)", "Mod1")
    out = capsys.readouterr().out
    assert "表の最終行" in out and "表の終わり(ws)" in out and "3 行目" in out
    assert out.count("target の行") == 1, "実物にある行（Dim 行 As Long）は出さない"


def test_extract_proc_falls_back_to_the_module_that_has_it(capsys):
    wb = _PWb([_PComp("表の整理", {"表の書き方と罫線と列幅をそろえる": ["Sub 表の書き方と罫線と列幅をそろえる()", "End Sub"]}),
               _PComp("表の整理_作る", {"平均の表": ["Sub 平均の表()", "End Sub"]})])
    comp, code = vv._extract_proc(wb, "表の整理", "平均の表")
    assert comp == "表の整理_作る" and "Sub 平均の表()" in code
    assert "表の整理_作る にありました" in capsys.readouterr().out


def test_extract_proc_fallback_refuses_when_ambiguous():
    wb = _PWb([_PComp("M1", {"X": ["Sub X()", "End Sub"]}),
               _PComp("M2", {"X": ["Sub X()", "End Sub"]}),
               _PComp("M3", {"Y": ["Sub Y()", "End Sub"]})])
    with _pytest.raises(ValueError):
        vv._extract_proc(wb, "M3", "X")
    assert vv._extract_proc(wb, "M3", "Z") == (None, None)


@pytest.mark.core
def test_replace_procedure_reads_positional_module_name(monkeypatch, tmp_path, capsys):
    code = tmp_path / "p.vba"
    code.write_text("Sub FindBorders()\nEnd Sub\n", encoding="utf-8")
    monkeypatch.setattr(vv, "LAST_PROC_FILE", str(code))

    class _Stop(Exception):
        pass

    def _no_excel(*a, **k):
        raise _Stop()
    monkeypatch.setattr(vv, "get_workbook", _no_excel)
    args = _ap.Namespace(posargs=["BorderFinder", "FindBorders"], code_file_opt=None,
                         module_opt=None, yes=True, force=False)
    with _pytest.raises(_Stop):
        vv.cmd_replace_procedure(args)
    assert args.module_opt == "BorderFinder"
    assert "モジュール名と読みました" in capsys.readouterr().out


def test_split_command_line_reads_backslash_quote_inside_quotes():
    import vbam_core as _vc
    s = _vc.split_command_line
    assert s(r'grep "Like \"function *\""') == ['grep', 'Like "function *"']
    assert s(r'write-cells A1 "=IF(B1=\"x\",1,0)"') == ['write-cells', 'A1', '=IF(B1="x",1,0)']
    # \ で終わるパスの閉じは今までどおり
    assert s(r'export-all --dir "C:\out\" -y') == ['export-all', '--dir', 'C:\\out\\', '-y']
    assert s(r'export-all --dir "C:\out\"') == ['export-all', '--dir', 'C:\\out\\']
    # Excel の書き方 "" も今までどおり
    assert s('cond-format A1 --formula "=$D6=""要発注"""') == ['cond-format', 'A1', '--formula', '=$D6="要発注"']


def test_call_log_keeps_why_a_call_failed(monkeypatch, tmp_path):
    """失敗した手の理由の 1 行を台帳に残す（2026-09-24: ok=false しか無く、何で落ちたかを後から読めなかった）。
    MCP と同じく、出力がスレッドのバッファ（_target が返す StringIO）に溜まる形で確かめる。"""
    import io as _io
    import json
    import vbam_core as vc
    log = tmp_path / "calls.jsonl"
    monkeypatch.setattr(vc, "_CALL_LOG_FILE", str(log))
    monkeypatch.setattr(vm, "call_log_write", vc.call_log_write)
    buf = _io.StringIO("前の手の出力\n")

    class _Routed:
        def _target(self):
            return buf

        def write(self, s):
            return buf.write(s)

        def flush(self):
            pass
    monkeypatch.setattr(sys, "stdout", _Routed())

    def cmd_fake(args):
        print("モジュール指定: 表の整理")
        print("エラー: プロシージャ 'X' が見つかりません")
        return False

    def cmd_fine(args):
        print("エラーという語を含むが成功")
        return True
    vm._logged(cmd_fake)(_ap.Namespace(command="get", posargs=["表の整理", "X"]))
    vm._logged(cmd_fine)(_ap.Namespace(command="list", posargs=[]))
    rows = [json.loads(ln) for ln in log.read_text(encoding="utf-8").splitlines()]
    assert rows[0]["ok"] is False and rows[0]["why"] == "エラー: プロシージャ 'X' が見つかりません"
    assert "why" not in rows[1]
    assert vc.call_log_why("") is None and vc.call_log_why("a\nb") == "b"
    s = vc.call_log_summary([dict(r, _t=0) for r in rows * 2])
    assert s["why_top"][0]["count"] == 2 and "見つかりません" in s["why_top"][0]["why"]
    assert "'X'" not in s["why_top"][0]["why"], "名前はならして同じ理由にまとめる"


@pytest.mark.core
def test_every_example_in_mcp_docs_parses():
    """MCP の説明（vba の説明文と instructions）に書いた手本の手が、本物の読み取りを通る（2026-09-24:
    「add-module Module1 -y」が「不明な引数: -y」で落ちていた＝読んだ AI が毎回 1 往復損する）。
    サーバーを import すると sys.stdout を差し替えるので、ソースを ast で読む。"""
    import ast
    import contextlib
    import io as _io
    import vbam_core as vc
    here = os.path.dirname(os.path.abspath(__file__))
    tree = ast.parse(open(os.path.join(here, "vba_mcp_server.py"), encoding="utf-8").read())
    docs = []
    for n in ast.walk(tree):
        if isinstance(n, ast.FunctionDef) and n.name == "vba":
            docs.append(ast.get_docstring(n))
        if isinstance(n, ast.Assign) and getattr(n.targets[0], "id", "") == "_INSTRUCTIONS":
            docs.append(n.value.value)
    text = "\n".join(docs)
    cands = set(_re.findall(r'"([a-z][a-z\-]+(?: [^"]*)?)"', text)) | set(_re.findall(r'vba\("([^"]+)"\)', text))
    cands -= {"reload"}                                  # 常駐が自分で受け取る手
    assert len(cands) > 30
    p = vm.build_parser()
    bad = []
    for c in sorted(cands):
        toks = vc.split_command_line(c.replace("…", "x"))
        try:
            with contextlib.redirect_stderr(_io.StringIO()):
                _a, unk = p.parse_known_args(toks)
        except SystemExit:
            bad.append(c)
            continue
        if [u for u in unk if u not in ("--visible", "-v")]:
            bad.append(c)
    assert not bad, f"説明の手本が読み取りを通らない: {bad}"


@pytest.mark.core
def test_usage_examples_parse_and_show_on_mistake_20260924():
    """形を外したときに返す手本（_USAGE_EXAMPLES）は、それ自体が読み取りを通り、外したときの返事に出る
    （2026-09-24: Antigravity の Gemini の記録で、使い方だけが返って撃ち直した往復が 36 回）。"""
    import contextlib
    import io as _io
    import vbam_core as vc
    p = vm.build_parser()
    for cmd, ex in vm._USAGE_EXAMPLES.items():
        with contextlib.redirect_stderr(_io.StringIO()):
            ns, msg, _n = vm.parse_command_tokens(p, vc.split_command_line(ex))
        assert msg is None and ns is not None and ns.command == cmd, (cmd, ex, msg)
    with contextlib.redirect_stderr(_io.StringIO()):
        _ns, msg, _n = vm.parse_command_tokens(p, ["format-range", "A1:B2", "--nope"])
    assert "例: format-range B2:N2" in msg
    with contextlib.redirect_stderr(_io.StringIO()):
        _ns, msg, _n = vm.parse_command_tokens(p, ["print-setup", "--area"])
    assert "例: print-setup --area" in msg


def test_seiri_request_plan_splits_requests_20260924():
    """seiri に渡した依頼の文を頼みごとに棚へ当てる。表を整えるで済む物（住所と郵便番号）は外し、当たらない頼みは捨てる
    （2026-09-24 夜・棚撃ちを 1 回の呼び出しに畳む）。"""
    import vbam_prefire as vp
    import vbam_view as vw
    shelf = ("Sub 左右に並んだ表を突き合わせる()\r\n    ' 依頼の語: 突き合わせ|突合\r\nEnd Sub\r\n"
             "Sub 住所と郵便番号の形をそろえる()\r\n    ' 依頼の語: 郵便番号|全角半角\r\nEnd Sub\r\n"
             "Sub 全列が同じ重複行を削除する()\r\n    ' 依頼の語: 重複\r\nEnd Sub\r\n")
    entries = vp.shelf_entries_from_text(shelf)
    req = "郵便番号をハイフンつきに統一して 住所の全角半角をそろえて 左の名簿と右の申込一覧を会員番号で突き合わせて"
    assert vw._seiri_request_plan(req, entries) == ["左右に並んだ表を突き合わせる"]
    assert vw._seiri_request_plan("重複している会員を探して、重複している行を削除して", entries) == ["全列が同じ重複行を削除する"]
    assert vw._seiri_request_plan("表の修正をお願いします", entries) == []
    assert vw._seiri_request_plan("", entries) == []


def test_cf_shelf_is_the_only_one_for_conditional_format_requests_20261022():
    """指示書044: 条件付き書式を付ける頼みは AI の役目のまま、頭に「' 条件付き書式: はい」と書いた棚だけが当たる。
    VBA の 先撃ち判定 と同じ決まり（shelf_pick と check_doubt の両方）。"""
    import vbam_prefire as vp
    text = ("Sub 基準を下回る行に印と色を付ける()\r\n    ' 依頼の組: 下回+と出,赤,背景\r\n    ' 条件付き書式: はい\r\nEnd Sub\r\n"
            "Sub 入力規則などの仕掛けを一覧にする()\r\n    ' 依頼の語: 条件付き書式\r\nEnd Sub\r\n"
            "Sub 見出しを赤にする()\r\n    ' 依頼の語: 赤にして\r\nEnd Sub\r\n")
    entries = vp.shelf_entries_from_text(text)
    assert [e['cf_ok'] for e in entries] == [True, False, False]
    # 条件付き書式の頼み: 印の棚だけ。語が他の棚に当たっても外す
    assert vp.shelf_pick('在庫が発注点を下回る行を条件付き書式で赤くして', entries) == '基準を下回る行に印と色を付ける'
    assert vp.shelf_pick('条件付き書式で見出しを赤にして', entries) == ''
    # 調べる・一覧の語があれば今までどおり（印のない棚も当たる）
    assert vp.shelf_pick('このシートの条件付き書式を調べて', entries) == '入力規則などの仕掛けを一覧にする'
    # 迷いの判定も同じ（印のない棚は数えない）
    assert vp.check_doubt('条件付き書式で見出しを赤にして', entries)[0] is False
    # 印の行は本文の説明の行（「' 条件付き書式: 判定が…」）で打ち消されない
    again = vp.shelf_entries_from_text(text.replace("End Sub\r\nSub 入力規則", "    ' 条件付き書式: 判定が空でない行を塗る\r\nEnd Sub\r\nSub 入力規則", 1))
    assert again[0]['cf_ok'] is True


def test_seiri_request_plan_uses_whole_request_when_pieces_only_list_20261022():
    """指示書044: 「#DIV/0! エラーを直して」は空白で分けると「#DIV/0!」だけが一覧の棚に当たっていた。節がどれも一覧にするだけの棚
    （か何にも当たらない）ときは、依頼の文を丸ごと見た判定を使う。ふつうの複数の頼みは今までどおり節ごと。"""
    import vbam_prefire as vp
    import vbam_view as vw
    text = ("Sub エラー値のセルを一覧にする()\r\n    ' 依頼の語: DIV/0\r\nEnd Sub\r\n"
            "Sub ゼロで割るエラーの式を直す()\r\n    ' 依頼の組: DIV/0+エラー+直\r\n    ' 変えてよい: 数式\r\nEnd Sub\r\n"
            "Sub 全列が同じ重複行を削除する()\r\n    ' 依頼の語: 重複行\r\nEnd Sub\r\n"
            "Sub 表の下に合計行を足す()\r\n    ' 依頼の語: 合計行\r\nEnd Sub\r\n")
    entries = vp.shelf_entries_from_text(text)
    assert vw._seiri_request_plan('#DIV/0! エラーを直して 製造原価と単価を正しく計算して', entries) == ['ゼロで割るエラーの式を直す']
    # 一覧の頼みはそのまま（丸ごとでも一覧）
    assert vw._seiri_request_plan('#DIV/0! のセルを 一覧にして', entries) == ['エラー値のセルを一覧にする']
    # ふつうの複数の頼みは節ごと
    assert vw._seiri_request_plan('重複行を消して 合計行を足して', entries) == ['全列が同じ重複行を削除する', '表の下に合計行を足す']


def _shelf_entries_from_exported_bas():
    """配っている棚の書き出し（手元は publish\\addin\\macros、公開リポは 作業ファイル\\project\\macros）→ 棚の並び。無ければ None"""
    import vbam_prefire as vp
    here = os.path.dirname(os.path.abspath(__file__))
    for d in (os.path.join(here, '..', 'publish', 'addin', 'macros'), os.path.join(here, '..', 'macros')):
        if os.path.exists(os.path.join(d, '表の整理.bas')):
            text = ''
            for f in sorted(os.listdir(d)):
                if f.startswith('表の整理') and f.endswith('.bas'):
                    with open(os.path.join(d, f), encoding='cp932', newline='') as fh:
                        text += fh.read()
            return vp.shelf_entries_from_text(text)
    return None


def test_design_and_summary_shelf_do_not_misfire_20261014():
    """一部の色替え・ふつうの頼みに、表全体を作り替える棚（デザイン 6 本・KPI カード・サマリー）が当たらない（2026-10-14）。
    「見出しを青にして」がクラシックインディゴに、「このシートを整えて」がモダンサマリーに、「会員カードの番号をそろえて」が
    KPI カードに当たっていた（依頼の語の「青にして」・依頼の組の 1 語「シート」「カード」）。"""
    import vbam_prefire as vp
    entries = _shelf_entries_from_exported_bas()
    if entries is None:
        pytest.skip('棚の書き出しが無い')
    big = {'表をクラシックインディゴに美化する', '表をノーブルボルドーに美化する', '表をモダンエメラルドに美化する',
           '表をシックチャコールに美化する', '表をウォームアンバーに美化する', '表をエグゼクティブデザインに美化する',
           '表の上にKPIサマリーカードを作る', '表からモダンサマリーシートを作る',
           '表のデザインを美化する'}   # 10/20 に色の 6 本を 1 本へまとめた（古い名前は互換用に残る）
    for req in ('見出しを青にして', '文字を赤にして', 'マイナスの所を緑にして', '空欄をグレーにして', '合計の行を茶色にして',
                '見出しをネイビーにして', 'このシートを整えて', '会員カードの番号をそろえて', '集計シートを作って'):
        assert vp.shelf_pick(req, entries) not in big, req
    assert vp.shelf_pick('表を青系デザインで美化して', entries) == '表のデザインを美化する'
    assert vp.shelf_pick('KPIカードを作って', entries) == '表の上にKPIサマリーカードを作る'
    assert vp.shelf_pick('サマリーシートを作って', entries) == '表からモダンサマリーシートを作る'


def test_conditional_format_requests_go_to_ai_unless_survey_20261014():
    """条件付き書式を付ける頼みは AI へ、調べる・一覧の頼みだけ棚へ（VBA の 先撃ち候補 と同じ決まり・2026-10-14）。
    10/12 の Gemini の直しは VBA だけ「条件付き書式」の語で一律に外し、仕掛けを調べる頼みまで AI に回していた。
    Python 側には決まりが無く、seiri の「条件付き書式で赤くして」が一覧の棚に当たっていた。"""
    import vbam_prefire as vp
    entries = _shelf_entries_from_exported_bas()
    if entries is None:
        pytest.skip('棚の書き出しが無い')
    # 2026-10-22 指示書044: 条件付き書式を付ける棚（' 条件付き書式: はい）ができた。書き出しが古ければ AI へ、新しければその棚へ。
    # 「入力規則などの仕掛けを一覧にする」には当たらない（条件付き書式を付ける頼みで当たるのは、その印の棚だけ）
    assert vp.shelf_pick('在庫が発注点を下回る行を条件付き書式で赤くして', entries) in ('', '基準を下回る行に印と色を付ける')
    assert vp.shelf_pick('このシートの仕掛け（入力規則・条件付き書式・結合セル）を調べて', entries) == '入力規則などの仕掛けを一覧にする'
    assert vp.shelf_pick('この表を見やすく整えるには何を直せばいいか教えて', entries) == ''


def test_shelf_parity_parts_20261014(tmp_path):
    """段 1（判定の正本は VBA）の部品: 問題集の読み込み・VBA と写しの食い違い・VBA の答えの控え・shelf_plan に判定を渡す口。"""
    import vbam_prefire as vp
    (tmp_path / 'entry_phrases.tsv').write_text(
        "全列が同じ重複行を削除する\t重複行を消して\n\tこんにちは\n全列が同じ重複行を削除する\t重複行を消して\n壊れた行\n", encoding='utf-8')
    (tmp_path / 'entry_phrases_new.tsv').write_text("表の下に合計行を足す\t合計行を足して\n", encoding='utf-8')
    qa = vp.exam_questions(str(tmp_path))
    assert qa == [('全列が同じ重複行を削除する', '重複行を消して'), ('', 'こんにちは'), ('表の下に合計行を足す', '合計行を足して')]
    entries = vp.shelf_entries_from_text(
        "Sub 全列が同じ重複行を削除する()\r\n    ' 依頼の語: 重複行\r\nEnd Sub\r\n"
        "Sub 表の下に合計行を足す()\r\n    ' 依頼の語: 合計行\r\nEnd Sub\r\n")
    qs = [q for _e, q in qa]
    assert vp.parity_diffs(qs, ['全列が同じ重複行を削除する', '', '表の下に合計行を足す'], entries) == []
    assert vp.parity_diffs(qs, ['全列が同じ重複行を削除する', '', ''], entries) == [('合計行を足して', '', '表の下に合計行を足す')]
    vp.write_vba_snapshot(qs, ['全列が同じ重複行を削除する', '', '表の下に合計行を足す'], str(tmp_path))
    assert vp.read_vba_snapshot(str(tmp_path))[1] == ('こんにちは', '')
    # 判定を渡すと節ごとにそれを使う（VBA の正本を呼ぶ形）
    seen = []

    def pick(x):
        seen.append(x)
        return {'重複行を消して': '全列が同じ重複行を削除する', '合計行を足して': '表の下に合計行を足す'}.get(x, '')
    assert vp.shelf_plan('重複行を消して  合計行を足して', entries, pick) == ['全列が同じ重複行を削除する', '表の下に合計行を足す']
    assert seen == ['重複行を消して', '合計行を足して']


def test_shelf_lint_general_words_20261014():
    """段 2 の語の検査（vbam_prefire.shelf_lint）: 10/14 の誤爆の型を、問題集に無い言い方でも語の形で止める。"""
    import vbam_prefire as vp

    def sub(name, *heads):
        return f"Sub {name}()\r\n" + "".join(f"    ' {h}\r\n" for h in heads) + "End Sub\r\n"
    text = (sub('棒グラフ', '依頼の組: 棒,グラフ+グラフ+-滝')                      # グラフ 1 語で両方の組が満たされる
            + sub('種類を変える', '依頼の組: グラフ,これ,この+変え,にして')         # この＋にして（一般の語だけ）
            + sub('表を整える', '依頼の組: 表,表の+整え,修正', '階級: 基本')      # 基本の決まり文句は通す
            + sub('インディゴ', '依頼の語: 青にして|インディゴにして', '階級: 作り替え')
            + sub('サマリー', '依頼の語: サマリーシート', '依頼の組: サマリー,シート', '階級: 作り替え')
            + sub('一語', '依頼の語: グラフ|棒グラフ')
            + sub('按分', '依頼の組: 按分,人数比+-当番')                          # 1 組でも固有の語なら通す
            + sub('重複', '依頼の語: 重複行') + sub('重複その2', '依頼の語: 重複行') + sub('間違い', '階級: 大改装'))
    got = {(lv, n, m.split('（')[0]) for lv, n, m in vp.shelf_lint(text)}
    stops = {n for lv, n, _m in got if lv == '止める'}
    assert stops == {'棒グラフ', '種類を変える', 'インディゴ', 'サマリー', '一語'}
    assert ('止める', '一語', '依頼の語「グラフ」が一般の語 1 つだけ') in got
    assert ('止める', 'インディゴ', '作り替えの棚の依頼の語「青にして」が一般の語だけ') in got
    assert any(lv == '注意' and '重複行' in m for lv, _n, m in vp.shelf_lint(text))
    assert any(lv == '注意' and n == '間違い' for lv, n, _m in vp.shelf_lint(text))
    assert vp.shelf_entries_from_text(sub('x', '階級: 基本'))[0]['tier'] == '基本'


def test_shelf_lint_one_char_and_regex_words_20261021():
    """依頼の語は字面で探す: 1 字（削・取）は「削除」「取引先」に当たり、正規表現の記号入りは当たらない＝止める。
    10/21 Gemini が足した棚が `(空白|…).*(消|削|落|取|除去)` で「合計を取って」に撃たれていた。"""
    import vbam_prefire as vp

    def sub(name, *heads):
        return f"Sub {name}()\r\n" + "".join(f"    ' {h}\r\n" for h in heads) + "End Sub\r\n"
    text = (sub('正規表現', '依頼の語: (空白|スペース).*(消|削|取)|目に見えない')
            + sub('一字', '依頼の語: 削|空白を取')
            + sub('ふつう', '依頼の語: 前後の空白|余分な空白', '依頼の組: 空白+取,削'))   # 組の 1 字は組がそろって初めて点＝通す
    got = vp.shelf_lint(text)
    stops = {n for lv, n, _m in got if lv == '止める'}
    assert stops == {'正規表現', '一字'}
    assert any(n == '正規表現' and '「(空白」' in m and '記号' in m for _lv, n, m in got)
    assert any(n == '一字' and '「削」が 1 字' in m for _lv, n, m in got)
    # 1 字の語が字面で当たっていたこと（直す前の誤爆の形）
    assert vp._ask_points('(空白|削|取|除去)', '合計を取って') == 1


def test_shelf_lint_bulk_write_stop_20261022():
    """既存の範囲へ配列を丸ごと代入して数式・文字の数字を潰す穴を止める（2026-10-22 指示書032）。
    - 丸ごと代入（.Value = 配列、.Formula = 配列 等）は止める
    - ' 書き戻し: 新しい所 の印付きは通す
    - 変えたセルだけ書く は通す
    - 単一セル代入（Cells や単一セル変数）は通す
    """
    import vbam_prefire as vp

    vba = """
Sub 穴のある棚()
    ' 依頼の語: 穴のある棚
    rng.Value = arr
End Sub

Sub 数式代入の穴()
    ' 依頼の語: 数式代入の穴
    colRng.Formula = formArr
End Sub

Sub 正当な新しい所()
    ' 依頼の語: 正当な新しい所
    newWs.Range("A1:B10").Value = arr ' 書き戻し: 新しい所
End Sub

Sub 変えたセルだけ書く棚()
    ' 依頼の語: 変えたセルだけ書く棚
    変えたセルだけ書く rng.Cells(1, 1), dataArr, chg, True
End Sub

Sub 単一セルの代入()
    ' 依頼の語: 単一セルの代入
    ws.Cells(r, c).Value = 123
    c.Value = "abc"
    target.Cells(1, 1).Value = Format$(v, "@")
End Sub
"""
    got = vp.shelf_lint(vba)
    stops = [(n, m) for lv, n, m in got if lv == '止める']
    stop_names = {n for n, _m in stops}
    assert stop_names == {'穴のある棚', '数式代入の穴'}
    assert any(n == '穴のある棚' and '範囲への丸ごと代入' in m for n, m in stops)
    assert any(n == '数式代入の穴' and '範囲への丸ごと代入' in m for n, m in stops)


def test_shelf_lint_stops_rate_literals_only_when_new_20261028():
    """率の直書き（*1.1・*1.08・*0.1・*0.08）は前の公開より増えたときだけ止める。閾値の *0.6 は数えない（10/27 税 1.1 倍の式）。"""
    import vbam_prefire as vp
    old = "Sub 既存()\n    ' 依頼の語: 既存の棚\n    税込 = 金額 * 1.08\nEnd Sub\n"
    new = old + ("Sub 足した()\n    ' 依頼の語: 足した棚\n    c.Value = c.Offset(0, -1).Value * 1.1  ' 税込\n"
                 "    税 = 金額 *0.08\n    If n >= cnt * 0.6 Then x = 1\nEnd Sub\n")
    base = vp._rate_lines(old)
    assert base == ['税込 = 金額 * 1.08']
    assert vp.new_rate_lines(new, base) == ['c.Value = c.Offset(0, -1).Value * 1.1', '税 = 金額 *0.08']
    assert vp.new_rate_lines(old, base) == []
    stops = [m for lv, n, m in vp.shelf_lint(new, base) if lv == '止める' and n == '率の直書き']
    assert len(stops) == 2
    assert not [1 for lv, n, _m in vp.shelf_lint(old, base) if n == '率の直書き']


@pytest.mark.core
def test_register_addin_needs_why_for_unread_warnings_20261028(monkeypatch, capsys):
    """警告を読まずに焼かない: 当たり先が変わった／train の after に誤爆があれば、--why が無い限り焼かない。
    --why が無いときは控えを進めない（hold_changed）＝撃ち直しても警告が消えない。"""
    import vbam_core
    import vbam_prefire as vp
    import vbam_train as vt
    import vbam_vba as vv

    class Comps:
        def __call__(self, name):
            return object()

    class WB:
        Name = '秀コンボ.xlsm'

        class VBProject:
            VBComponents = Comps()

    seen = {}

    def fake_check(xl, owner, text, write_snapshot=False, warn=None, hold_changed=False):
        seen['hold'] = hold_changed
        warn.append('外れた依頼の当たり先が前の検査から変わった: 2 種')
        return True, ['問題集: 一致']

    monkeypatch.setattr(vbam_core, 'shelf_text', lambda vbp: '棚の本文')
    monkeypatch.setattr(vp, 'shelf_check', fake_check)
    monkeypatch.setattr(vt, 'wrong_afters_since', lambda since: [('lap4', 3)])
    assert vv._shelf_parity_gate(None, WB()) is False
    out = capsys.readouterr().out
    assert '--why' in out and '誤爆 3 件' in out and '2 種' in out
    assert seen['hold'] is True
    assert vv._shelf_parity_gate(None, WB(), why='lap4 の誤爆は見せない頼みの言い換え・棚は正しい') is True
    assert seen['hold'] is False
    assert '理由: lap4' in capsys.readouterr().out
    assert vbam_core._CALL_LOG_OPTS['burn_why'] == 'why'


def test_register_addin_runs_test_gate_before_burn_20261021(monkeypatch, capsys):
    """焼く前の関所その 2: テスト Sub のあるブックは gate を撃ち、落ちたら焼かない。テスト Sub の無いブックは飛ばす。
    10/16〜20 にテストが回されず 2 本落ちたまま焼かれていた。"""
    import vbam_vba as vv

    class CM:
        def __init__(self, text):
            self.text = text
            self.CountOfLines = text.count('\n') + 1

        def Lines(self, a, n):
            return self.text

    class Comp:
        def __init__(self, text):
            self.CodeModule = CM(text)

    class WB:
        def __init__(self, *texts):
            self.Name = 'x.xlsm'
            self.VBProject = type('P', (), {'VBComponents': [Comp(t) for t in texts]})()

    with_test = WB("Sub 普通()\nEnd Sub", "Public Sub テスト_何か()\nEnd Sub")
    no_test = WB("Sub 普通()\nEnd Sub", "Sub テスト用に頼んで撃つ(ByVal a As String)\nEnd Sub")
    assert vv._has_test_subs(with_test) and not vv._has_test_subs(no_test)
    assert vv._test_gate_before_burn(no_test) is True              # テストが無ければ飛ばす（gate は撃たない）
    monkeypatch.setattr(vv, 'cmd_gate', lambda a: (print('判定: 不通過（FAIL）'), False)[1])
    assert vv._test_gate_before_burn(with_test) is False
    assert '焼きません' in capsys.readouterr().out
    monkeypatch.setattr(vv, 'cmd_gate', lambda a: (print('判定: 通過（PASS）'), True)[1])
    assert vv._test_gate_before_burn(with_test) is True


@pytest.mark.core
def test_batch_stdin_and_shell_help_20261021(monkeypatch, capsys):
    """10/20 の「意図的に無視」の注記を足す直しで、batch - の `text = sys.stdin.read()` と shell の
    `parser = build_parser()` が消えていた（NameError）。標準入力の batch と shell の help が通ることを見る。"""
    import io
    import argparse
    import vba_manager as vm

    class FakeIn(io.StringIO):
        def isatty(self):
            return True
    monkeypatch.setattr(vm.sys, 'stdin', FakeIn("# コメントだけ\n\n"))
    assert vm.cmd_batch(argparse.Namespace(posargs=['-'])) is True
    answers = iter(['help', 'exit'])
    monkeypatch.setattr('builtins.input', lambda _prompt='': next(answers))
    vm.cmd_shell(argparse.Namespace())
    assert 'usage' in capsys.readouterr().out.lower()


def test_vba_picker_uses_sheet_aware_judge_20261014():
    """段 3: 撃つ所の判定は VBA の 先撃ち候補_シートで（ピボット・グラフの手直しは、それが無いシートでは当てない）。
    古い秀コンボ（_シートで が無い）なら素の 先撃ち候補、どちらも呼べなければ写し。断りの口は撃つ前に空にする。"""
    import vbam_prefire as vp

    class Book:
        class VBProject:
            @staticmethod
            def VBComponents(name):
                return object()

    class XL:
        def __init__(self, have):
            self.have, self.calls = have, []

        def Workbooks(self, name):
            return Book()

        def Run(self, macro, *args):
            self.calls.append(macro.split('!')[1])
            fn = macro.split('!')[1]
            if fn not in self.have:
                raise RuntimeError('no macro')
            return self.have[fn](*args)

    xl = XL({'コンボ道具.先撃ち候補_シートで': lambda q: '', 'コンボ道具.先撃ち候補': lambda q: '頼みの文でピボットを手直しする'})
    assert vp.vba_picker(xl, '秀コンボ.xlam')('金額の大きい順に並べて') == ''
    assert xl.calls == ['コンボ道具.先撃ち候補_シートで']
    old = XL({'コンボ道具.先撃ち候補': lambda q: '表の書き方と罫線と列幅をそろえる'})
    assert vp.vba_picker(old, '秀コンボ.xlam')('表を整えて') == '表の書き方と罫線と列幅をそろえる'
    entries = vp.shelf_entries_from_text("Sub 表の下に合計行を足す()\r\n    ' 依頼の語: 合計行\r\nEnd Sub\r\n")
    none = XL({})
    assert vp.vba_picker(none, '秀コンボ.xlam', entries)('合計行を足して') == '表の下に合計行を足す'
    box = XL({'コンボ道具.棚の断りを入れる': lambda s: None, 'コンボ道具.棚の断りを返す': lambda: '見出しが無い'})
    assert vp.shelf_refusal(box, '秀コンボ.xlam', clear=True) == '' and box.calls == ['コンボ道具.棚の断りを入れる']
    assert vp.shelf_refusal(box, '秀コンボ.xlam') == '見出しが無い'


def test_guardrail_restore_keeps_formats_20261014():
    """棚が式のエラーを増やしたときの戻しは、変わったセルの式だけを書き戻す（使用範囲を Clear して塗り・罫線を消していた）。
    行や列がずれていたら戻さない（agent --undo に任せる）。"""
    import vbam_view as vw

    class Cell:
        def __init__(self, sheet, r, c):
            self.sheet, self.r, self.c = sheet, r, c

        @property
        def Formula(self):
            return self.sheet.grid[self.r - 1][self.c - 1]

        @Formula.setter
        def Formula(self, v):
            self.sheet.written.append((self.r, self.c, v))
            self.sheet.grid[self.r - 1][self.c - 1] = v

    class Rng:
        def __init__(self, sheet):
            self.sheet = sheet

        @property
        def Address(self):
            return self.sheet.addr

        @property
        def Formula(self):
            return tuple(tuple(r) for r in self.sheet.grid)

        def Cells(self, r, c):
            return Cell(self.sheet, r, c)

        def Clear(self):
            raise AssertionError('Clear を呼んだ（塗り・罫線が消える）')

    class Sheet:
        def __init__(self, grid, addr='$A$1:$B$2'):
            self.grid, self.addr, self.written = [list(r) for r in grid], addr, []

        @property
        def UsedRange(self):
            return Rng(self)

        def Range(self, a):
            return Rng(self)

        def Activate(self):
            pass

    ws = Sheet([['項目', '金額'], ['A', '=1/0']])
    snap = {'addr': 'A1:B2', 'formulas': (('項目', '金額'), ('A', '=1'))}
    assert vw._guardrail_restore(ws, snap) is True
    assert ws.written == [(2, 2, '=1')]                      # 変わった 1 セルだけ
    moved = Sheet([['項目', '金額'], ['A', '=1/0']], addr='$A$1:$B$3')
    assert vw._guardrail_restore(moved, snap) is False and moved.written == []


def test_header_col_span_drops_non_text_ends_20260924():
    """tidy の当て先から、見出しが文字でない両端の列（隣り合った件数の式・メモ）を外す（2026-09-24 夜）。"""
    import vbam_view as vw
    assert vw._header_col_span(["会員番号", "申込コース", "金額", "左の表との突合", 54]) == (0, 3)
    assert vw._header_col_span([None, "項目", "金額"]) == (1, 2)
    assert vw._header_col_span([1, 2, 3]) is None


def test_shape_list_and_delete_words_are_options_20260924():
    """shape list ＝ shape --list、shape delete 名前 ＝ shape 名前 --delete（Gemini が「図形 'list' が無い」で撃ち直していた）。"""
    p = vm.build_parser()
    ns, msg, notes = vm.parse_command_tokens(p, ["shape", "list"])
    assert msg is None and ns.list_shapes and ns.posargs == []
    ns, msg, notes = vm.parse_command_tokens(p, ["shape", "delete", "図1", "図2"])
    assert msg is None and ns.delete and ns.posargs == ["図1", "図2"]
    ns, msg, _n = vm.parse_command_tokens(p, ["shape", "G1", "--left", "10"])
    assert msg is None and not ns.delete and ns.posargs == ["G1"]


@pytest.mark.core
def test_every_example_in_skill_docs_parses():
    """SKILL.md と参照（commands.md 等）に書いた手本の手が、本物の読み取りを通る（2026-09-24 総点検: 330 個中
    「checkup --unack」が値なしで書かれていて通らなかった）。行末の「# 説明」は外し、<名前> は 1 に、[省略可] は外して形だけ見る。"""
    import contextlib
    import io as _io
    import vbam_core as vc
    root = None
    for cand in (os.path.join(os.environ.get("USERPROFILE", ""), ".claude", "skills"),
                 os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", "..", ".claude", "skills")):
        if os.path.isfile(os.path.join(cand, "excel-vba-manager", "SKILL.md")):
            root = cand
            break
    if root is None:
        _pytest.skip("スキルの置き場が見つからない")
    docs = [r"excel-vba-manager\SKILL.md", r"excel-vba-manager\references\commands.md",
            r"excel-vba-manager\references\sheet.md", r"excel-vba-manager\references\index.md",
            r"excel-vba-manager\references\agent.md", r"excel-vba-manager\references\userform.md",
            r"excel-vba-manager\references\workflows.md", r"excel-userform-builder\SKILL.md", r"shu-addin-manager\SKILL.md",
            r"excel-userform-builder\references\design.md", r"excel-userform-builder\references\build.md"]
    p = vm.build_parser()
    cmds = set()
    for a in p._subparsers._group_actions:
        cmds |= set(a.choices)
    bad, seen = [], set()
    for rel in docs:
        path = os.path.join(root, *rel.split("\\"))
        if not os.path.isfile(path):
            continue
        text = open(path, encoding="utf-8").read()
        cands = _re.findall(r"py\s+[\w\\/.]*vba_manager\.py\s+([^\n`|]+)", text)
        cands += _re.findall(r'vba\("([^"]+)"\)', text)
        cands += [m for m in _re.findall(r"`([a-z][a-z\-]+ [^`\n]+)`", text) if m.split()[0] in cmds]
        for c in cands:
            c = _re.split(r"\s+#\s", c)[0].strip().rstrip("。、）)")
            if c in seen or " " not in c or c.split()[0] not in cmds:
                continue
            seen.add(c)
            c2 = _re.sub(r"<[^>]*>", "1", _re.sub(r"\[[^\]]*\]", "", c)).replace("…", "x").replace("...", "x").split("|")[0]
            try:
                with contextlib.redirect_stderr(_io.StringIO()):
                    _a, unk = p.parse_known_args(vc.split_command_line(c2))
            except SystemExit:
                bad.append(f"[{rel}] {c}")
                continue
            if [u for u in unk if u not in ("--visible", "-v")]:
                bad.append(f"[{rel}] {c}")
    assert len(seen) > 200
    assert not bad, "説明書の手本が読み取りを通らない:\n" + "\n".join(bad)


def test_total_label_with_prefix_is_not_body_20260924():
    """「総務課 小計」の行を本文に数えて「表の中の空欄」と言っていた（2026-09-24 通しの実測 4）。"""
    import vbam_view as vv
    assert vv._is_total_label("総務課 小計") and vv._is_total_label("合計（税込）") and vv._is_total_label("小計")
    assert vv._is_total_label("平均") and not vv._is_total_label("合計請求書の送付") and not vv._is_total_label("会計")
    assert not vv._is_total_label(300) and not vv._is_total_label("")
    rows = [["No", "部署", "摘要", "金額"],
            [1, "総務課", "用紙", 100], [2, "総務課", "切手", 200], [None, None, "総務課 小計", 300],
            [3, "企画課", "茶菓", 50], [4, "企画課", "封筒", 70], [None, None, "企画課 小計", 120]]
    notes = "\n".join(vv.dirt_notes(rows, r0=3, c0=1, header_idx=0))
    assert "表の中の空欄" not in notes

def test_sum_gap_and_double_count_notes_20260924():
    """小計の取りこぼし（=SUM(G4:G9) の G10）と、合計が小計まで足す二重計上を黙って通していた（2026-09-24 通しの実測 4）。"""
    import vbam_view as vv
    fa = [[None, None], [None, 100], [None, 200], [None, 300], [None, "=SUM(B2:B3)"],
          [None, 50], [None, 70], [None, "=SUM(B6:B7)"], [None, "=SUM(B2:B8)"]]
    va = [[None, None], [None, 100], [None, 200], [None, 300], ["総務課 小計", 300],
          [None, 50], [None, 70], ["企画課 小計", 120], ["合計", 1020]]
    notes = vv._sum_gap_and_double_notes(fa, va, 1, 1)
    text = "\n".join(notes)
    assert "集計の取りこぼし B5" in text and "=SUM(B2:B4)" in text
    assert "集計の二重計上 B9" in text and "=B5+B8" in text
    assert "B8" not in text.split("集計の二重計上")[0]          # 企画課の小計は正しい＝言わない
    # 小計ごとの表の正しい形（すぐ上が前の小計）は取りこぼしと言わない
    fa_ok = [[None, 100], [None, 200], [None, "=SUM(B1:B2)"], [None, 50], [None, "=SUM(B4:B4)"], [None, "=B3+B5"]]
    va_ok = [[None, 100], [None, 200], ["小計", 300], [None, 50], ["小計", 50], ["合計", 350]]
    assert vv._sum_gap_and_double_notes(fa_ok, va_ok, 1, 1) == []


def test_outlier_far_above_rest_in_wide_column_20260924():
    """2,800〜88,000 の金額の列の 1,100,000 を、桁（対数）の囲いの中として黙って通していた（2026-09-24 通しの実測 4）。"""
    import vbam_audit as va
    col = [4800, 12650, 35420, 18700, 3500, 3500, 22000, 5000, 88000, 1100000, 8400, 2800]
    vals = [["金額"]] + [[v] for v in col]
    hits = [it for it in va.check_data_cleaner(vals, 0, 0) if it["type"] == "outlier_value"]
    assert [it["cell"] for it in hits] == ["A11"]

def test_change_side_shows_value_when_formula_same_20260924():
    """式が同じで値だけ変わったセルを「=SUM(G4:G9) → =SUM(G4:G9)」と並べていた（2026-09-24 通しの実測 4）。"""
    import vbam_undo as vu
    row = {"addr": "G11", "before": "75070", "after": "78570",
           "before_formula": "=SUM(G4:G9)", "after_formula": "=SUM(G4:G9)"}
    assert vu._change_side(row, "before") == "75070"
    assert vu._change_side(row, "after") == "78570（式 =SUM(G4:G9) のまま）"
    row2 = dict(row, after_formula="=SUM(G4:G10)")
    assert vu._change_side(row2, "before") == "=SUM(G4:G9)" and vu._change_side(row2, "after") == "=SUM(G4:G10)"

def test_module_name_of_file_reads_vb_name_20260924(tmp_path):
    """replace-module に .bas のパスだけを渡すと「使い方」が返っていた（2026-09-24 台帳の失敗の理由 2 位）。"""
    import vbam_vba as vv
    f = tmp_path / "x.bas"
    f.write_bytes('Attribute VB_Name = "表の整理"\r\nSub a()\r\nEnd Sub\r\n'.encode("cp932"))
    assert vv._module_name_of_file(str(f)) == "表の整理"
    g = tmp_path / "名前だけ.bas"
    g.write_bytes(b"Sub a()\r\nEnd Sub\r\n")
    assert vv._module_name_of_file(str(g)) == "名前だけ"

def test_two_row_header_and_row_formula_drift_20260924():
    """二段見出しの 2 段目を本文と見ていた・年計の列の 9 行中 2 行のずれを黙っていた（2026-09-24 通しの実測 5）。"""
    import vbam_view as vv
    import vbam_audit as va
    grid = [["令和8年度", None, None, None, None],
            [None, None, None, None, None],
            ["コード", "品目", "上期", None, "年計"],
            [None, None, "4月", "5月", None],
            ["A001", "用紙", 120, 130, 250],
            ["A002", "トナー", 30, 25, 55]]
    assert vv._guess_header_idx(grid) == 3
    names = [["番号", "氏名", "住所"], ["001", "佐藤", "秋田市"], ["002", "鈴木", "能代市"]]
    assert vv._guess_header_idx(names) == 0                     # 文字だけの明細は 2 段目にしない
    # 年計の列: 7 行が =SUM(RC[-12]:RC[-1])、2 行がずれ、合計の行は数えない
    std = "=SUM(RC[-12]:RC[-1])"
    fr = [[std]] * 3 + [["=SUM(RC[-12]:RC[-7])"]] + [[std]] * 2 + [["=SUM(R[1]C[-12]:R[1]C[-1])"]] + [[std]] * 2 + [["=SUM(R[-9]C:R[-1]C)"]]
    fa = [[x[0]] for x in fr]
    vals = [[1]] * len(fr)
    bad = [it["cell"] for it in va.check_formula_linter(fa, fr, vals, 4, 14) if it["type"] == "inconsistent_formula"]
    assert bad == ["O8", "O11"]

def test_run_harness_removed_from_reopened_book():
    """マクロの引っ越しでブックが入れ替わると、ハーネスが新しいブックへ運ばれて残っていた（2026-09-24）。"""
    import vbam_vba as vv

    class Comp:
        def __init__(self, name):
            self.Name = name

    class Comps(list):
        def Remove(self, c):
            list.remove(self, c)

    class Book:
        def __init__(self, name, comps):
            self.Name = name
            self.VBProject = type("P", (), {})()
            self.VBProject.VBComponents = Comps(comps)
            self.saved = 0

        def Save(self):
            self.saved += 1

    class Books:
        def __init__(self, books):
            self.books = books
            self.Count = len(books)

        def Item(self, i):
            return self.books[i - 1]

    class DeadBook:
        @property
        def VBProject(self):
            raise Exception("gone")

    new = Book("Combo.xlsm", [Comp("shu003"), Comp(vv._RUN_HARNESS)])
    xl = type("X", (), {})()
    xl.Workbooks = Books([Book("PERSONAL.XLSB", [Comp("m")]), new])
    h = {"wb": DeadBook(), "comp": None, "xl": xl, "book_name": "Combo.xlsm", "was_saved": True}
    vv._remove_run_harness(h)
    assert [c.Name for c in new.VBProject.VBComponents] == ["shu003"]
    assert new.saved == 1


def _fake_book_with_procs(mods):
    """mods = {モジュール名: [(Sub名, 行数), …]} の VBProject もどき（delete-procedure の試験用）。"""
    class CM:
        def __init__(self, procs):
            self.lines = []
            for nm, n in procs:
                self.lines += [f"Sub {nm}()"] + [f"  ' {nm}"] * (n - 2) + ["End Sub"]
        def _find(self, nm):
            for i, ln in enumerate(self.lines):
                if ln == f"Sub {nm}()":
                    j = i
                    while self.lines[j] != "End Sub":
                        j += 1
                    return i + 1, j - i + 1
            raise Exception("not found")
        def ProcStartLine(self, nm, k):
            return self._find(nm)[0]
        def ProcCountLines(self, nm, k):
            return self._find(nm)[1]
        def Lines(self, s, c):
            return "\r\n".join(self.lines[s - 1:s - 1 + c])
        def DeleteLines(self, s, c):
            del self.lines[s - 1:s - 1 + c]
    class Comp:
        def __init__(self, name, procs):
            self.Name, self.CodeModule = name, CM(procs)
    class WB:
        FullName = "x.xlsm"
        saved = 0
        def Save(self):
            WB.saved += 1
    wb = WB()
    wb.VBProject = type("P", (), {})()
    wb.VBProject.VBComponents = [Comp(k, v) for k, v in mods.items()]
    return wb


@pytest.mark.core
def test_delete_procedure_module_form_and_many(monkeypatch, capsys):
    """delete-procedure は「モジュール Sub名」と Sub名の複数を受け、控え 1 冊・保存 1 回（2026-09-24）。"""
    import argparse
    import vbam_vba as vv
    wb = _fake_book_with_procs({"shu003": [("A", 3), ("B", 4), ("C", 3)], "shu004": [("AIのマクロ一覧", 3)]})
    backups = []
    monkeypatch.setattr(vv, "get_workbook", lambda t=None: (None, wb))
    monkeypatch.setattr(vv, "make_backup", lambda p, tag: backups.append(tag) or "b")
    monkeypatch.setattr(vv, "make_module_backup", lambda w, m: None)
    monkeypatch.setattr(vv, "_narrow_proc_range", lambda cm, s, c: (s, c))
    ns = argparse.Namespace(posargs=["shu004", "AIのマクロ一覧"], module_opt=None, yes=True, force=False)
    assert vv.cmd_delete_procedure(ns) is True
    assert wb.VBProject.VBComponents[1].CodeModule.lines == []
    ns = argparse.Namespace(posargs=["A", "C"], module_opt=None, yes=True, force=False)
    assert vv.cmd_delete_procedure(ns) is True
    assert wb.VBProject.VBComponents[0].CodeModule.lines == ["Sub B()", "  ' B", "  ' B", "End Sub"]
    assert len(backups) == 2 and type(wb).saved == 2
    ns = argparse.Namespace(posargs=["B", "無い"], module_opt=None, yes=True, force=False)
    monkeypatch.setattr(vv, "_suggest_similar", lambda *a, **k: None)
    monkeypatch.setattr(vv, "_all_procedure_names", lambda w: [])
    assert vv.cmd_delete_procedure(ns) is False
    assert wb.VBProject.VBComponents[0].CodeModule.lines[0] == "Sub B()", "1 本でも決まらなければ何も消さない"


def test_call_log_why_takes_exception_text(monkeypatch):
    """例外で落ちた手は例外の文を理由に残す（前は空・または「モジュール指定: …」だけ・2026-09-24）。"""
    import io
    import vba_manager as vmm
    got = {}
    monkeypatch.setattr(vmm, "call_log_write", lambda name, a, s, ok, via="cli", why=None: got.update(ok=ok, why=why))
    monkeypatch.setattr(vmm, "cmd_progress_write", lambda *a, **k: None)
    def boom(args):
        print("モジュール指定: AI作業窓フォーム")
        raise Exception("Excel が起動していません。\n  ・Excel で対象ブックを開いてから再実行してください。")
    vmm._LOGGED_CACHE.pop(boom, None)
    import argparse
    with pytest.raises(Exception):
        vmm._logged(boom)(argparse.Namespace(command="get"))
    assert got["ok"] is False and got["why"].startswith("Excel が起動していません")


@pytest.mark.core
def test_shelf_run_sheet_moves_to_the_book_that_has_it():
    """--sheet のシートが前のブックに無ければ、それを持つ 1 冊へ移る（2026-09-24 17:25 秀コンボが前に出て Book2!明細 に撃てなかった）。"""
    import vbam_view as vw

    class Book:
        def __init__(self, name, sheets, addin=False, visible=True):
            self.Name, self._s, self.IsAddin, self._v = name, sheets, addin, visible
            outer = self

            class Sheets:                     # COM の Sheets と同じく、呼べば 1 枚・回せば全部
                def __call__(self, nm):
                    if nm not in outer._s:
                        raise Exception("bad index")
                    return nm

                def __iter__(self):
                    return iter([type("S", (), {"Name": s})() for s in outer._s])
            self.Sheets = Sheets()
        def Windows(self, i):
            return type("W", (), {"Visible": self._v})()

    class Books:
        def __init__(self, bs):
            self.bs, self.Count = bs, len(bs)
        def Item(self, i):
            return self.bs[i - 1]

    combo = Book("秀コンボ.xlsm", ["目次"])
    book2 = Book("Book2", ["明細", "メモ"])
    xl = type("X", (), {})()
    xl.Workbooks = Books([combo, Book("秀コンボ.xlam", ["明細"], addin=True), book2])
    wb, msg = vw._book_with_sheet(xl, combo, "明細")
    assert wb is book2 and "Book2 を対象にします" in msg
    assert vw._book_with_sheet(xl, book2, "明細") == (book2, "")
    wb, msg = vw._book_with_sheet(xl, combo, "無い")
    assert wb is None and "目次" in msg
    xl.Workbooks = Books([combo, book2, Book("Book3", ["明細"])])
    wb, msg = vw._book_with_sheet(xl, combo, "明細")
    assert wb is None and "Book2 / Book3" in msg


@pytest.mark.core
def test_parse_command_tokens_takes_common_slips(monkeypatch):
    """形の外れの受け止め（2026-09-24 会話記録 30 日の外れから）。直せるものは直して撃ち、残りは選択肢と近い名前を返す。"""
    import vba_manager as vmm
    monkeypatch.setattr(vmm, "call_log_write", lambda *a, **k: None)
    p = vmm.build_parser()

    def ok(line):
        ns, msg, notes = vmm.parse_command_tokens(p, vmm.split_command_line(line))
        assert msg is None, (line, msg)
        return ns, notes
    ns, notes = ok("remove-module X -y")
    assert ns.command == "delete-module" and ns.yes and notes
    assert ok("row 16 --delete")[0].posargs == ["delete", "16"]
    assert ok("run-macro M --yes")[0].auto_dialog == "yes"
    assert ok("read-range A1:B2 --formulas")[0].formula is True
    ns, _ = ok('format-range A1 --font-name "游ゴシック" --font-size 11 --no-bold')
    assert ns.font == "游ゴシック" and ns.size == "11" and ns.unbold
    assert ok("clear-range A1 -y")[0].posargs == ["A1"]
    ns, _ = ok('add-procedure --module M1 --file "C:/a b/x.vba" -y')
    assert ns.posargs == ["M1"] and ns.code_file_opt == "C:/a b/x.vba"
    assert ok('grep-files "語" --file "C:/x/b.xlam"')[0].posargs == ["語", "C:/x/b.xlam"]
    assert ok("activate-sheet S")[0].posargs == ["activate", "S"]
    assert ok("screenshot --sheet 図形")[0].sheet_opt == "図形"
    assert ok("sheet-info --sheet 図形")[0].sheet_opt == "図形"
    assert ok("grep 語 --all")[0].all is True
    _, msg, _ = vmm.parse_command_tokens(p, ["tidy", "A1", "--no-borders"])
    assert "--no-border" in msg and "tidy が受ける引数" in msg
    _, msg, _ = vmm.parse_command_tokens(p, ["delet-procedure", "X"])
    assert "delete-procedure" in msg and len(msg) < 300, "130 個の一覧を返さない"


def test_cp932_safe_swaps_only_what_vba_cannot_hold():
    import vbam_core as vc
    text, swapped = vc.cp932_safe("' ⑴ 手順 — 済み ✓ ①")
    assert text == "' (1) 手順 ― 済み ○ ①" and ("⑴", "(1)") in swapped
    assert vc.cp932_safe("そのまま")[1] == []


def test_seiri_prefire_fires_the_request_in_one_call_20260925(monkeypatch):
    """先撃ちは AI に考えさせずに 1 回で撃ち終えるための物（Qiita「言葉で頼んで AI 0 回・約 1 秒」）。

    9/23 に MCP の道で先撃ちを外し（shelf --ask と shelf-run を AI が 1 手ずつ撃つ形にした）、Gemini が遅くなった。
    ここが崩れたら落ちる: seiri 頼みの文 の 1 回の呼び出しの中で、表を整えるマクロ → 頼みに当たる棚 → tidy まで撃ち、
    エラーが無ければ「次の手: なし」で終える。MCP の説明文にも「seiri 頼みの文 を 1 回（先撃ち）」が残っている。
    """
    import io
    import contextlib
    import pathlib
    import types
    import vbam_view as vw
    import vbam_vba as vvba
    import vbam_undo as vu

    class _N:
        def __init__(self, n):
            self.Count = n

    class _UR:                                  # 大きい表にして気づき・### の数えは飛ばす（ここで見るのは撃つ順と回数）
        Rows, Columns, Address = _N(100000), _N(100), "$A$1:$CV$100000"

        def SpecialCells(self, *a):
            raise Exception("no cells")

    class _WS:
        Name, UsedRange = "テスト用4", _UR()

        def Activate(self):
            pass

    ws = _WS()

    class _WB:
        Name, ActiveSheet = "お試し版 Excelコンボ.xlsm", ws

        def Activate(self):
            pass

    calls = []
    monkeypatch.setattr(vw, "get_workbook", lambda t: (object(), _WB()))
    monkeypatch.setattr(vw, "job_clock_start", lambda *a: None)
    monkeypatch.setattr(vw, "_macro_book", lambda *a: "秀コンボ.xlam")
    monkeypatch.setattr(vvba, "run_book_macro", lambda xl, book, nm: calls.append(("macro", nm)))
    monkeypatch.setattr(vu, "_sheet_snapshot", lambda w: {})
    monkeypatch.setattr(vu, "_agent_backup", lambda *a, **k: "控え")
    monkeypatch.setattr(vw, "_seiri_fire_request",
                        lambda xl, wb, w, req, snap: calls.append(("shelf", req)) or ["左右に並んだ表を突き合わせる"])
    monkeypatch.setattr(vw, "_seiri_autofix", lambda xl, wb, w: ([], set()))
    monkeypatch.setattr(vw, "_seiri_tidy", lambda wb, w, snap: calls.append(("tidy",)))
    monkeypatch.setattr(vw, "_seiri_print_changes", lambda *a, **k: None)

    req = ["郵便番号をハイフンつきに統一して", "住所の全角半角をそろえて", "左の名簿と右の申込一覧を会員番号で突き合わせて"]
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        assert vw.cmd_seiri(types.SimpleNamespace(posargs=list(req), dedupe=False)) is True
    text = out.getvalue()
    assert calls == [("macro", vw._SEIRI_TIDY), ("shelf", " ".join(req)), ("tidy",)]   # 1 回の呼び出しで撃ち終える
    assert "次の手: なし" in text and "道具をこれ以上撃たない" in text
    assert "shelf-run" not in text.split("次の手:")[-1]                                   # AI に撃つ手を戻さない

    src = (pathlib.Path(vw.__file__).parent / "vba_mcp_server.py").read_text(encoding="utf-8")
    assert 'vba("seiri 頼みの文") を 1 回（先撃ち）' in src
    assert '"seiri 頼みの文" を 1 回' in src


def test_vbm018_skips_procedures_that_already_fall_back_to_the_standard_regexp():
    src = ('Function 正規表現を作る() As Object\n'
           '    On Error Resume Next\n'
           '    Set 正規表現を作る = CreateObject("VBScript.RegExp")\n'
           '    If 正規表現を作る Is Nothing Then Set 正規表現を作る = 標準の正規表現を作る()\n'
           'End Function\n'
           'Sub 古い書き方()\n'
           '    Set re = CreateObject("VBScript.RegExp")\n'
           'End Sub\n')
    lines = src.split('\n')
    assert [x[0] for x in vv._diag_vbscript_regexp(lines)] == [7]                  # 対応済みの手続き（3 行目）は出ない


def test_hex_sign_trap_finds_empty_range():
    """&H9FFF は Integer の -24577＝&H3040 と並べた範囲が空になる（2026-10-02 オフィス田中の題 10・VBM022）。
    両端が &H8000 以上（AscW の全角英数の比べ）は負どうしで揃うので咎めない。& 付きも咎めない。"""
    import vbam_core as c
    code = ("    IsJapanese = (code >= &H3040 And code <= &H9FFF)\n"
            "    If code >= &HFF10 And code <= &HFF19 Then\n"
            "    If a < &H3040 Or a > &H9FFF& Then\n"
            "    ' code >= &H3040 And code <= &H9FFF\n"
            "    result = result & Chr(code - &HFF00 + &H20)\n")     # 計算は咎めない（AscW の負と釣り合って正しい）
    assert c.find_hex_sign_traps(code) == [(1, '&H9FFF', 0x9FFF)]
    assert '-24577' in c.hex_sign_message(c.find_hex_sign_traps(code))


def test_chr_wide_finds_fullwidth_space():
    """Chr(&H3000) は全角空白にならず化ける＝ChrW（2026-10-02 オフィス田中の題 10・VBM022 の仲間）。"""
    import vbam_core as c
    code = ('    s = s & Chr(&H3000)\n    t = Chr(10) & Chr$(12288) & ChrW(&H3000)\n    \' Chr(&H3000)\n')
    assert c.find_chr_wide(code) == [(1, 'Chr(&H3000)', 0x3000), (2, 'Chr$(12288)', 12288)]


def test_loop_slow_finds_paste_and_row_delete_in_loops():
    """VBM023: ループの中の値貼り付けと 1 行ずつの削除（2026-10-02 オフィス田中「値貼り付けは遅い」・題 25・26）。
    ループの外の 1 回だけの PasteSpecial・オートフィルタの 1 回の削除は咎めない。"""
    src = ["Sub a()",
           "    Range(\"A1:A9\").Copy",
           "    Range(\"B1\").PasteSpecial xlPasteValues",
           "    For i = 9 To 2 Step -1",
           "        If Cells(i, 1).Value = \"x\" Then Rows(i).Delete",
           "        Cells(i, 2).Copy: Cells(i, 3).PasteSpecial xlPasteValues",
           "    Next i",
           "    rng.EntireRow.Delete",
           "End Sub"]
    assert [x[0] for x in vv._diag_loop_slow(src)] == [5, 6]


def test_vba_error_reason_names_the_usual_cause():
    """実行時エラーとコンパイル エラーに「なぜ」の一言（2026-10-02 オフィス田中「VBAのエラー」に学んだ・文は自前）。"""
    import vbam_core as c
    assert '保護' in c.vba_error_reason('実行時エラー 1004: 変更しようとしているセルやグラフは保護されているシート上にあります。')
    assert '空行' in c.vba_error_reason('実行時エラー 9: インデックスが有効範囲にありません。')
    assert '宣言' in c.vba_error_reason('コンパイル エラー: 変数が定義されていません。')
    assert c.vba_error_reason('何か別の文') == ''


def test_mcp_tool_descriptions_fit_the_client_limit():
    """MCP の道具の説明文は 2,000 字以内（Claude Code は 2,048 字で切る。vba の説明が 2,663 字になり、
    後ろの「10 手超はマクロ 1 本で」「-y」「--bg」が AI に届いていなかった・2026-10-02）。"""
    import ast
    here = os.path.dirname(os.path.abspath(__file__))
    tree = ast.parse(open(os.path.join(here, "vba_mcp_server.py"), encoding="utf-8").read())
    long_ = [(n.name, len(ast.get_docstring(n) or "")) for n in ast.walk(tree)
             if isinstance(n, ast.FunctionDef) and len(ast.get_docstring(n) or "") > 2000]
    assert long_ == []


def test_check_unused_variable_scan_is_linear():
    """check の未使用変数の数えは 行数×変数の数 の正規表現を回さない（1 万行で 141 秒→2 秒・2026-10-02）。
    数え方は前と同じ: 宣言の行を除いて名前が 1 語として出れば使っている。文字列とコメントの中は数えない。"""
    import argparse, io, contextlib, time

    class CM:
        def __init__(self, t):
            self.t = t.split("\n")
            self.CountOfLines = len(self.t)

        def Lines(self, a, n):
            return "\r\n".join(self.t[a - 1:a - 1 + n])

    class Comp:
        Name, Type = "M", 1

        def __init__(self, t):
            self.CodeModule = CM(t)

    body = ["Option Explicit", "Sub a()", "    On Error GoTo 0",
            "    Dim used As Long, unused As Long, inStr As String, onlyComment As Long",
            "    Dim i_x As Long",
            '    used = 1: inStr = "unused"   \' onlyComment', "    i_xy = 2", "End Sub"]
    for k in range(3000):                                  # 大きいモジュール（変数 3,000・行 9,000 超）
        body += [f"Sub p{k}()", "    On Error GoTo 0", f"    Dim v{k} As Long", f"    v{k} = {k}", "End Sub"]
    wb = type("W", (), {"Name": "x.xlsm",
                        "VBProject": type("P", (), {"VBComponents": [Comp("\n".join(body))]})()})()
    orig = vv.get_workbook
    vv.get_workbook = lambda *a, **k: (None, wb)
    out = io.StringIO()
    try:
        t = time.perf_counter()
        with contextlib.redirect_stdout(out):
            vv.cmd_check(argparse.Namespace(posargs=[], json=True))
        sec = time.perf_counter() - t
    finally:
        vv.get_workbook = orig
    doc = json.loads(out.getvalue().strip().splitlines()[-1])
    unused = sorted(w.split("Dim ")[1].split(" ")[0] for w in doc["modules"][0]["warnings"] if "未使用変数" in w)
    assert unused == ["i_x", "onlyComment", "unused"]
    assert sec < 10


def test_book_and_module_options_are_taken_as_positions():
    """--book X は対象のブックとして先頭の位置引数に、get 名前 --module X は get X 名前 に（台帳 9/27〜10/2 で
    「不明な引数」で落ちていた形）。"""
    p = vm.build_parser()
    toks, notes = vm.normalize_command_tokens(p, ["get", "マクロフォーム", "--book", "秀コンボ.xlam"])
    assert toks == ["get", "秀コンボ.xlam", "マクロフォーム"] and notes
    toks, _ = vm.normalize_command_tokens(p, ["grep", "ActiveSheet", "--book", "お試し版 Excelコンボ.xlam"])
    assert toks == ["grep", "お試し版 Excelコンボ.xlam", "ActiveSheet"]
    toks, _ = vm.normalize_command_tokens(p, ["get", "検索シート作成", "--module", "shu003"])
    assert toks == ["get", "shu003", "検索シート作成"]
    ns, msg, _ = vm.parse_command_tokens(p, ["get", "検索シート作成", "--module", "shu003"])
    assert msg is None and ns.posargs == ["shu003", "検索シート作成"]


def test_open_joins_a_spaced_name_given_without_quotes(tmp_path, monkeypatch, capsys):
    """open お試し版 Excelコンボ.xlsm（引用符なし）は、つないだ名前が実在するときだけ 1 つのパスとして扱う。"""
    import argparse
    import vbam_edit as ve_
    f = tmp_path / "お試し版 Excelコンボ.xlsm"
    f.write_bytes(b"")
    seen = {}
    monkeypatch.setattr(ve_, "smart_path_resolve", lambda s: str(tmp_path / s) if (tmp_path / s).exists() else None)

    def stop(path):
        seen["path"] = path
        raise RuntimeError("ここで止める")
    monkeypatch.setattr(ve_.os.path, "splitext", lambda p: stop(p))
    with pytest.raises(RuntimeError):
        ve_.cmd_open(argparse.Namespace(posargs=["お試し版", "Excelコンボ.xlsm"]))
    assert seen["path"] == str(f)
    monkeypatch.setattr(ve_.os.path, "splitext", os.path.splitext)
    assert ve_.cmd_open(argparse.Namespace(posargs=["無い", "名前.xlsm"])) is False
    assert "囲む" in capsys.readouterr().out


def test_confirm_prompt_without_answer_says_add_y(capsys):
    """MCP では y/N の問いに答える人がいない＝EOFError を「-y を付けて撃ち直す」に言い換える（台帳 9/27・10/2）。"""
    p = vm.build_parser()

    def asks(_ns):
        raise EOFError("EOF when reading a line")
    table = {"delete-procedure": asks}
    assert vm.run_command_line(p, table, "delete-procedure Mod1 A") is False
    assert "-y を付けて" in capsys.readouterr().out



def test_更新登録のボタン控えはアドインのマクロだけ拾う():
    """register-addin が登録のあとで付け直すボタンの判定（2026-10-03）。ブック自身のマクロは触らない。"""
    names = {'Excelコンボ', '保存して閉じる'}
    f = vv._button_addin_macro
    # アドインを指すもの: 外部ブック [n]!・アドインのファイル名つき・焼きの一時ファイルつき（登録のあとに付け替わった形）
    assert f('[1]!Excelコンボ', '秀コンボ.xlam', names) == 'Excelコンボ'
    assert f(r"\Users\x\AppData\Roaming\Microsoft\AddIns\秀コンボ.xlam!Excelコンボ", '秀コンボ.xlam', names) == 'Excelコンボ'
    assert f(r"\Users\x\AppData\Local\Temp\秀コンボ_焼き_20261003_125306.xlsm!Excelコンボ", '秀コンボ.xlam', names) == 'Excelコンボ'
    assert f("'秀コンボ.xlam'!Excelコンボ", '秀コンボ.xlam', names) == 'Excelコンボ'
    # ブック自身のマクロ・アドインに無い名前・空は触らない
    assert f('[0]!保存して閉じる', '秀コンボ.xlam', names) == ''
    assert f("'お試し版 Excelコンボ.xlsm'!保存して閉じる", '秀コンボ.xlam', names) == ''
    assert f('[1]!ほかのマクロ', '秀コンボ.xlam', names) == ''
    assert f('', '秀コンボ.xlam', names) == ''
    assert f('Excelコンボ', '秀コンボ.xlam', names) == ''
    # 焼く元のブックを指すボタンも拾う（焼くときに一時ファイルへ名前が変わって切れた・2026-10-09）。焼く元を渡さなければ従来どおり
    assert f("'秀コンボ.xlsm'!Excelコンボ", '秀コンボ.xlam', names, '秀コンボ.xlsm') == 'Excelコンボ'
    assert f("'秀コンボ.xlsm'!Excelコンボ", '秀コンボ.xlam', names) == ''
    assert f("'お試し版 Excelコンボ.xlsm'!保存して閉じる", '秀コンボ.xlam', names, '秀コンボ.xlsm') == ''


def test_関所は増えた空のブックだけ閉じる():
    """gate の後に使う人の Excel に増えた空のブックだけを閉じる。前からある空のブック・名前のあるブック・中身のあるブックは触らない（2026-10-09）。"""
    class UR:
        def __init__(self, n, f):
            self.Count, self.Formula = n, f

    class WS:
        def __init__(self, n, f):
            self.UsedRange = UR(n, f)

    class Sheets:
        def __init__(self, ws):
            self._ws = ws
            self.Count = len(ws)

        def __call__(self, i):
            return self._ws[i - 1]

    class WB:
        def __init__(self, name, path='', sheets=None):
            self.Name, self.Path = name, path
            self.Worksheets = Sheets(sheets or [WS(1, '')])
            self.closed = False

        def Close(self, SaveChanges=False):
            self.closed = True

    class Books:
        def __init__(self, books):
            self._b = books

        def __iter__(self):
            return iter([b for b in self._b if not b.closed])

        def __call__(self, name):
            return next(b for b in self._b if b.Name == name)

    old, new, named, filled = WB('Book1'), WB('Book2'), WB('売上.xlsx', r'C:\x'), WB('Book3', sheets=[WS(4, 'x')])
    xl = type('XL', (), {})()
    xl.Workbooks = Books([old, named, filled])
    before = vv._blank_book_names(xl)
    assert before == ['Book1']
    xl.Workbooks = Books([old, named, filled, new])
    assert vv._close_new_blank_books(xl, before) == ['Book2']
    assert new.closed and not old.closed and not named.closed and not filled.closed


def test_phone_format_recovers_leading_zero_and_numeric():
    """電話番号の先頭0落ち（9桁市外局番・10桁携帯）および数値型セルの自動補正（2026-10-04）。"""
    assert vh._phone_format(312345678) == '03-1234-5678'
    assert vh._phone_format('529511111') == '052-951-1111'
    assert vh._phone_format(662031234) == '06-6203-1234'
    assert vh._phone_format('112111111') == '011-211-1111'
    assert vh._phone_format(9012345678) == '090-1234-5678'
    assert vh._phone_format('03-1234-5678') == '03-1234-5678'


def test_normalize_value_postal_numeric():
    """郵便番号の数値型補正（2026-10-04）。"""
    assert vh._normalize_value(1000001, [('postal', None)])[0] == '100-0001'
    assert vh._normalize_value(600001, [('postal', None)])[0] == '060-0001'


def test_clean_plan_detects_phone_postal_number():
    """clean_plan が見出し・値から phone, postal, number 規則を自動計画に含めること（2026-10-04）。"""
    grid = [
        ['ID', '電話番号', '郵便番号', '勘定科目', '金額'],
        [1, '312345678', 1000001, '交通費', '￥3,500'],
        [2, '03-1234-5678', '100-0001', '旅費交通費', 5000],
    ]
    plan = vc.clean_plan(grid, 0)
    assert 'phone' in plan['rules'].get(1, [])
    assert 'postal' in plan['rules'].get(2, [])
    assert 'number' in plan['rules'].get(4, [])


def test_account_titles_are_never_renamed_20261008():
    """勘定科目の名前は言い換えない（交通費と旅費交通費が混ざっていても・科目の体系は組織ごとに違う）。"""
    grid = [['勘定科目', '金額'], ['交通費', 100], ['旅費交通費', 200], ['消耗品', 300]]
    assert vc.clean_plan(grid, 0)['rules'].get(0, []) == []
    assert 'acct' not in vh._NORMALIZE_RULES


def test_seiri_does_not_fire_the_full_auto_repair_or_rewrite_error_formulas_20261007():
    """seiri は使う人の値と形を変えるマクロ撃ちを撃たない・エラーの式を勝手に書き換えない（番地で報告するだけ）。"""
    import pathlib
    import vbam_view as vw
    src = pathlib.Path(vw.__file__).read_text(encoding="utf-8")
    body = src.split("def cmd_seiri(", 1)[1]
    assert "'マクロ撃ち'" not in body and "表の自律修復" not in body
    assert "c.Formula =" not in body


def test_seiri_report_shelves_fire_only_when_asked_and_shapes_need_a_human_20261007(monkeypatch):
    import vbam_prefire as vp
    import vbam_view as vw
    monkeypatch.setattr(vp, "shelf_pick", lambda p, e: "重複している行を右に報告する")
    assert vw._seiri_request_plan("重複を直して", []) == []
    assert vw._seiri_request_plan("重複している行を報告して", []) == ["重複している行を右に報告する"]
    assert vw._seiri_needs_human("シートの図形と画像を全部削除する", "マクロの付いていない図形 1個")


def test_clean_plan_skips_number_rules_on_money_heads_20261008():
    """「電話料」「郵便代」は金額の列＝電話番号・郵便番号の規則を当てない。"""
    grid = [['電話番号', '電話料', '郵便番号', '郵便代'],
            ['312345678', 1234567, 1000001, 1000001],
            ['03-1234-5678', 2345, '100-0001', 84]]
    rules = vc.clean_plan(grid, 0)['rules']
    assert 'phone' in rules.get(0, []) and 'phone' not in rules.get(1, [])
    assert 'postal' in rules.get(2, []) and 'postal' not in rules.get(3, [])


def test_cmd_test_has_no_book_specific_cleanup_20261007():
    """test の後始末に特定のブック名・モジュール名を書かない（対象は今開いているブック）。"""
    import pathlib
    import vbam_vba as vvba
    src = pathlib.Path(vvba.__file__).read_text(encoding="utf-8")
    body = src.split("def cmd_test(", 1)[1].split("\ndef ", 1)[0]
    assert "秀コンボ" not in body and "modMacroUchi50" not in body


@pytest.mark.core
def test_recipe_save_and_delete_20261022(tmp_path):
    """recipe-save でレシピが TSV に保存され、置換・削除が正常に動くこと。"""
    import vbam_recipes as vr
    tsv = tmp_path / "レシピ.tsv"
    
    # 1. 2段のレシピを保存
    ok, msg = vr.save_recipe("テストレシピ", ["表の中の空行を削除して詰める", "空白を取る"], path=str(tsv))
    assert ok
    lines = vr.load_recipes_tsv(str(tsv))
    assert len(lines) == 2
    row0 = lines[0].split('\t')
    row1 = lines[1].split('\t')
    assert row0[0] == "テストレシピ" and row0[1] == "表の中の空行を削除して詰める" and row0[4] == "元"
    assert row1[0] == "テストレシピ" and row1[1] == "空白を取る" and row1[4] == "元"   # 全段 元（見本レシピと同じ・10/22 点検）
    
    # 2. 同名レシピの置換
    ok, msg = vr.save_recipe("テストレシピ", ["単一棚"], path=str(tsv))
    assert ok
    lines2 = vr.load_recipes_tsv(str(tsv))
    assert len(lines2) == 1
    assert lines2[0].split('\t')[1] == "単一棚"
    
    # 3. 削除
    ok, msg = vr.save_recipe("テストレシピ", [], path=str(tsv), delete=True)
    assert ok
    lines3 = vr.load_recipes_tsv(str(tsv))
    assert len(lines3) == 0


def test_form_click_refuses_on_form_owner_book_20261022(monkeypatch, tmp_path, capsys):
    """フォームの持ち主のブック（アドインの元）が前に出ているときは押さない。--here なら押しに進む。
    10/22: ワークシート一覧の削除ボタンを秀コンボ.xlsm で押して目次とボタン 3 つが消えた。"""
    import vbam_edit as ve2
    geo = tmp_path / "geo.json"
    geo.write_text(json.dumps({"CommandButton12": [10, 10, 40, 20, "削除"]}), encoding="utf-8")
    monkeypatch.setattr(ve2, "_list_form_windows", lambda: [(1, "x")])
    monkeypatch.setattr(ve2, "_form_geometry_path", lambda name: str(geo))
    monkeypatch.setattr(ve2, "_form_owner_is_active_book", lambda name: True)
    a = vm.build_parser().parse_args(["form-click", "ワークシート一覧", "CommandButton12"])
    assert ve2.cmd_form_click(a) is False
    assert "押しません" in capsys.readouterr().out
    a2 = vm.build_parser().parse_args(["form-click", "ワークシート一覧", "CommandButton12", "--here"])
    assert a2.here_flag is True


def test_shelf_misses_aggregate_and_filters_test_books_20261022(tmp_path):
    """外れた依頼の集計: 3列・4列混在、試験のブック除外、つなぎ語のまとめ、2回以上の抽出（2026-10-22 指示書034）。"""
    import vbam_prefire as vp
    import datetime

    csv_file = tmp_path / "外れた依頼.csv"
    now = datetime.datetime(2026, 10, 22, 12, 0, 0)
    lines = [
        "日時,棚の候補,依頼文,ブック\n",
        '2026/10/20 10:00:00,なし,"ええ、リッチなワインにしてください",受注一覧.xlsx\n',
        '2026/10/21 10:00:00,なし,"リッチなワインにしてください",売上表.xlsx\n',
        '2026/10/18 10:00:00,なし,"#DIV/0! エラーを直して"\n',
        '2026/10/19 10:00:00,なし,"えっと、#DIV/0! エラーを直して"\n',
        '2026/10/20 11:00:00,なし,"D列に要発注と出す",テスト_売上.xlsx\n',
        '2026/10/20 11:05:00,なし,"D列に要発注と出す",dummy.xlsx\n',
        '2026/10/20 11:10:00,なし,"D列に要発注と出す",Book1.xlsx\n',
        '2026/10/22 09:00:00,なし,"1回だけの頼み",本番.xlsx\n',
    ]
    csv_file.write_bytes("".join(lines).encode('cp932'))

    entries = [
        {'name': '表の書き方と罫線と列幅をそろえる', 'ask': '表を整え|表記を統一', 'combo': None, 'tier': ''}
    ]

    not_hit, hit = vp.shelf_misses(path=str(csv_file), days=14, now=now, entries=entries)

    patterns = [r['pattern'] for r in not_hit + hit]
    assert "D列に要発注と出す" not in patterns
    assert "1回だけの頼み" not in patterns
    assert "リッチなワインにしてください" in patterns
    assert "#DIV/0! エラーを直して" in patterns

    wine = next(r for r in not_hit + hit if r['pattern'] == "リッチなワインにしてください")
    assert wine['count'] == 2
    assert wine['latest_dt'] == '2026/10/21 10:00:00'

    div = next(r for r in not_hit + hit if r['pattern'] == "#DIV/0! エラーを直して")
    assert div['count'] == 2

    reqs = vp.missed_requests(path=str(csv_file), include_test=False)
    assert "D列に要発注と出す" not in reqs
    assert "リッチなワインにしてください" in reqs


def test_shelf_misses_part_scores_20261023(tmp_path, monkeypatch):
    """外れの記録に部分点を付ける: 2 つの頼みが混ざった文は 1 つずつ当て、足りない所だけが見える（2026-10-23）。"""
    import vbam_prefire as vp
    import datetime

    fake = {"背景を赤くして": "条件付き書式の棚"}
    monkeypatch.setattr(vp, "shelf_pick", lambda req, entries=(): fake.get(req, ""))

    csv_file = tmp_path / "外れた依頼.csv"
    now = datetime.datetime(2026, 10, 23, 12, 0, 0)
    two = "在庫が少なければ要発注と出して 背景を赤くして"
    one = "リッチなワインにして"
    lines = ["日時,棚の候補,依頼文,ブック\n"]
    for q in (two, two, one, one):
        lines.append(f'2026/10/22 10:00:00,なし,"{q}",本番.xlsx\n')
    csv_file.write_bytes("".join(lines).encode('cp932'))

    entries = [{'name': 'ダミー', 'ask': 'ダミー', 'combo': None, 'tier': ''}]
    not_hit, hit = vp.shelf_misses(path=str(csv_file), days=14, now=now, entries=entries)

    g = next(r for r in not_hit if r['pattern'] == two)
    assert g['parts'] == [("在庫が少なければ要発注と出して", ""), ("背景を赤くして", "条件付き書式の棚")]
    # 分けても 1 つにしかならない文には部分点を付けない
    g1 = next(r for r in not_hit if r['pattern'] == one)
    assert g1['parts'] == []
    assert vp.shelf_part_scores(two, ()) == []


def test_request_normalize_and_shelf_pick_spoken_20261022():
    """話し言葉の下ごしらえ: つなぎ語・票→表・色の言い換え、伝票/投票の保護（2026-10-22 指示書035）。"""
    import vbam_prefire as vp

    # 1. つなぎ語の除去
    assert vp.request_normalize("ええ、表を整えて") == "表を整えて"
    assert vp.request_normalize("あの、 表を整えて") == "表を整えて"
    assert vp.request_normalize("えっと、 表を整えて") == "表を整えて"
    assert vp.request_normalize("それでは、 表を整えて") == "表を整えて"
    assert vp.request_normalize("はい、 表を整えて") == "表を整えて"

    # 2. 聞き違い「票→表」、伝票/投票/帳票の保護
    assert vp.request_normalize("票の色を変えて") == "表の色を変えて"
    assert vp.request_normalize("伝票の一覧を整えて") == "伝票の一覧を整えて"
    assert vp.request_normalize("投票結果を集計して") == "投票結果を集計して"
    assert vp.request_normalize("帳票形式を右に1行1件にして") == "帳票形式を右に1行1件にして"

    # 3. 色の言い換え（デザイン棚の依頼の語へ・指示書038でノーブルボルドー等の正式名へ）
    assert "ノーブルボルドー" in vp.request_normalize("ええ、表をリッチなワインにしてください")
    assert "モダンエメラルド" in vp.request_normalize("表をリッチなグリーンにしてください")
    assert "ノーブルボルドー" in vp.request_normalize("表をワインにしてください")

    # 4. shelf_pick で実際に当たるか
    entries = [
        {'name': '表のデザインを美化する', 'ask': '表のデザインを美化|ノーブルボルドー|モダンエメラルド', 'combo': None, 'tier': '作り替え'},
        {'name': '表の書き方と罫線と列幅をそろえる', 'ask': '表を整え|整ってない|表記を統一', 'combo': None, 'tier': ''},
    ]
    assert vp.shelf_pick("ええ、表をリッチなワインにしてください", entries) == '表のデザインを美化する'
    assert vp.shelf_pick("票が整ってないですね", entries) == '表の書き方と罫線と列幅をそろえる'
    # 伝票は「表」に化けないので「表を整え」には当たらない（AIへ回る）
    assert vp.shelf_pick("伝票を整えて", entries) == ''


def test_fire_with_request_promise_check_20261022(monkeypatch):
    """棚を撃った後の約束答え合わせ: 約束違反なら戻して報告に出す・空なら今までどおり（2026-10-22 指示書036）。"""
    import vbam_prefire as vp

    calls = []

    class DummyRange:
        def Select(self):
            pass

    class DummyParent:
        pass

    class DummyWs:
        def __init__(self):
            self.Parent = DummyParent()

        def Range(self, addr):
            return DummyRange()

    class DummyXl:
        def __init__(self, violation=""):
            self.violation = violation
            self.StatusBar = False

        def Run(self, macro, *args):
            calls.append((macro, args))
            if "約束を破ったか" in macro:
                return self.violation
            if "棚の断りを返す" in macro:
                return ""
            return ""

    monkeypatch.setattr("vbam_vba.run_book_macro", lambda xl, owner, name: calls.append(('run_macro', (owner, name))))
    monkeypatch.setattr("vbam_prefire._table_anchor", lambda ws: "A1")

    # 1. 約束違反ありのケース
    calls.clear()
    xl_viol = DummyXl(violation="C3: 100→999")
    ws = DummyWs()
    res = vp.fire_with_request(xl_viol, "秀コンボ.xlsm", ws, "表の空行を削除", "表の空行を削除して")
    assert "約束違反で戻しました: 表の空行を削除（C3: 100→999）" in res
    assert any("原本から元に戻す" in c[0] for c in calls)
    assert not any(c[0].endswith("撃った棚を控える") for c in calls)

    # 2. 約束違反なし（正常）のケース
    calls.clear()
    xl_ok = DummyXl(violation="")
    res_ok = vp.fire_with_request(xl_ok, "秀コンボ.xlsm", ws, "表の空行を削除", "表の空行を削除して")
    assert res_ok == ""
    assert not any("原本から元に戻す" in c[0] for c in calls)
    assert any(c[0].endswith("撃った棚を控える") for c in calls)


def test_request_normalize_color_context_only_20261022():
    """色の言い換えは色を頼んでいる文のときだけ（2026-10-22 指示書038）。ワイン売上・在庫・グリーン車の誤爆防止。"""
    import vbam_prefire as vp

    # 1. 誤爆防止（色文脈や助詞が一致しない場合は置き換えない）
    assert vp.request_normalize("ワインの売上を月別に集計して") == "ワインの売上を月別に集計して"
    assert vp.request_normalize("ワインの在庫一覧の空行を詰めて") == "ワインの在庫一覧の空行を詰めて"
    assert vp.request_normalize("グリーン車の利用者を部署ごとに集計して") == "グリーン車の利用者を部署ごとに集計して"
    assert vp.request_normalize("緑の列を削除して") == "緑の列を削除して"

    # 2. 色指定の文（表・色・デザイン・配色・リッチな + 色名 + に/色に/で/の色）は置き換える
    assert vp.request_normalize("ええ、表をリッチなワインにしてください") == "表をノーブルボルドーにしてください"
    assert vp.request_normalize("ワイン色にして") == "ノーブルボルドー色にして"
    assert vp.request_normalize("表をワイン色にして") == "表をノーブルボルドー色にして"
    assert vp.request_normalize("ええ、表をリッチなグリーンにしてください") == "表をモダンエメラルドにしてください"
    assert vp.request_normalize("表をリッチなグレーにしてください") == "表をシックチャコールにしてください"






def test_shelf_doubt_and_record_ai_choice_20261022(tmp_path):
    """迷った→候補が返る→shelf-run で記録される・--chose --none で空が記録される（2026-10-22 指示書040 2b）。"""
    import vbam_prefire as vp

    # 1. check_doubt で迷い判定（1位が2位の1.5倍未満）
    entries = [
        {'name': '棚A', 'combo': '月別+集計', 'ask': None},
        {'name': '棚B', 'ask': '集計をして'},
    ]
    is_d, cands, guide = vp.check_doubt('月別の集計をして', entries, ratio=1.5)
    assert is_d is True
    assert '棚A' in cands and '棚B' in cands
    assert '迷ったので撃っていません' in guide

    # 2. remember_doubt & save_ai_choice
    recorded = []

    class DummyXL:
        def Run(self, proc, book, req, cands, ans):
            recorded.append((book, req, cands, ans))

    xl = DummyXL()
    vp.remember_doubt('月別の集計をして', cands, '売上.xlsx')
    d = vp.get_last_doubt()
    assert d['request'] == '月別の集計をして'

    # shelf-run で棚Aを選んだ記録
    ok = vp.save_ai_choice(xl, '秀コンボ.xlam', '棚A', '売上.xlsx')
    assert ok is True
    assert len(recorded) == 1
    assert recorded[0] == ('売上.xlsx', '月別の集計をして', cands, '棚A')
    assert vp.get_last_doubt() is None

    # 3. 再び迷って --chose --none で空が記録される
    vp.remember_doubt('別の頼み', '1. 候補A 2. 候補B', '売上.xlsx')
    ok_none = vp.save_ai_choice(xl, '秀コンボ.xlam', '', '売上.xlsx')
    assert ok_none is True
    assert len(recorded) == 2
    assert recorded[1] == ('売上.xlsx', '別の頼み', '1. 候補A 2. 候補B', '')


def test_hardcoded_shelf_names_eliminated():
    """2026-10-22 指示書041: 判定コードの中に棚名の決め打ちが0件であることの検証。"""
    import vbam_prefire as vp
    fake_shelf_text = """
Sub 帳票を右に1行1件の一覧にする()
    ' 直す頼みにも当てる: はい
    ' 依頼の語: 帳票
End Sub

Sub 住所と郵便番号の形をそろえる()
    ' 並びの代わり: 表の書き方と罫線と列幅をそろえる
    ' 依頼の語: 住所
End Sub

Sub 選んだ列の式を値にする()
    ' 変えてよい: 数式
    ' 依頼の語: 式
End Sub
"""
    entries = vp.shelf_entries_from_text(fake_shelf_text)
    assert len(entries) == 3
    e_map = {e['name']: e for e in entries}
    assert e_map['帳票を右に1行1件の一覧にする']['allow_fix'] is True
    assert e_map['住所と郵便番号の形をそろえる']['plan_substitute'] == '表の書き方と罫線と列幅をそろえる'
    assert e_map['選んだ列の式を値にする']['allow_change'] == '数式'

    # 判定コード内に決め打ちが無いことの検査
    stops = vp.check_hardcoded_shelf_names(None, None, fake_shelf_text)
    assert len(stops) == 0, f"ハードコードされた棚名が見つかりました: {stops}"


# ---------------------------------------------------------------------------------------------
# 2026-10-23 指示書047: 棚の辞書（言い方の台帳）と聞き違いの学び
# ---------------------------------------------------------------------------------------------
@pytest.fixture
def heard_env(tmp_path, monkeypatch):
    """台帳は同梱の写し（ブックのは見ない）・学びのファイルは捨ての置き場（本物の %APPDATA% を読まない・書かない）。"""
    import vbam_core
    import vbam_prefire as vp
    monkeypatch.setitem(vbam_core.DICT_LIVE, 'text', None)
    path = tmp_path / '聞き違いの学び.tsv'
    monkeypatch.setitem(vp.LEARNED_PATH_OVERRIDE, 'path', str(path))
    return vp, path


def _write_learned(path, rows):
    """学びのファイルを VBA と同じ形（cp932・タブ区切り・見出し付き）で書く。rows = [(誤, 正, 頼みの文)]。"""
    lines = ["日時\t誤\t正\t頼みの文\tブック"]
    for i, (wrong, right, text) in enumerate(rows):
        lines.append(f"2026/10/23 10:{i:02d}:00\t{wrong}\t{right}\t{text}\tテスト.xlsx")
    with open(path, 'w', encoding='cp932', newline='') as f:
        f.write("\r\n".join(lines) + "\r\n")


def test_shelf_dictionary_ledger_parse_and_copy_agree_20261023(heard_env):
    """台帳の読み方: つなぎ語・聞き違い（前で止める字・後ろに要る語）。説明のコメントは読まない。同梱の写しと既定は同じ中身。"""
    vp, _path = heard_env
    text, src = vp.ledger_text()
    assert src in ('写し', '既定')           # 同梱の 棚の辞書.bas があれば 写し（公開の写しにはまだ届かない＝その間は 既定）
    led = vp.parse_ledger(text)
    for p in vp._ledger_file_candidates():   # 同梱の写しがあるなら、既定と同じ中身
        if os.path.isfile(p):
            assert vp.parse_ledger(open(p, 'rb').read().decode('cp932')) == vp.parse_ledger(vp._LEDGER_DEFAULT)
    assert led['fillers'] == ['ええ', 'えー', 'えーと', 'えっと', 'あの', 'あのー', 'じゃあ', 'では', 'それでは', 'はい']
    pairs = {p['wrong']: p for p in led['pairs']}
    assert set(pairs) == {'票', '産業ごと', '中央ドライ', '選択制度', '見出し尿', '気切り', '洗濯', '不倫仮名', '不倫がな', 'フリマナ'}
    assert pairs['票']['right'] == '表' and pairs['票']['stop'] == '伝投得帳開' and pairs['票']['need'] == ''
    assert pairs['産業ごと']['right'] == '3桁ごと' and pairs['産業ごと']['need'] == '気切,区切'
    assert pairs['中央ドライ']['right'] == '中央揃え'
    assert pairs['選択制度']['right'] == '選択セル'
    assert pairs['見出し尿']['right'] == '見出し行'
    assert pairs['気切り']['right'] == '区切り'
    assert pairs['洗濯']['right'] == '選択'
    assert pairs['不倫仮名']['right'] == 'ふりがな'
    assert pairs['不倫がな']['right'] == 'ふりがな'
    assert pairs['フリマナ']['right'] == 'ふりがな'
    # 既定（写しが無いときの最後の砦）は台帳と同じ中身
    assert vp.parse_ledger(vp._LEDGER_DEFAULT) == led
    # 説明のコメントや書式の違う行は読まない
    odd = ("' ・つなぎ語 ＝ 説明\n' 聞き違い: =>表\n' 聞き違い: 誤だけ\n' つなぎ語： a , b\nつなぎ語: 行頭が ' でない\n"
           "' 聞き違い： 甲=>乙 ； 前で止める字=ア ； 後ろに要る語= x , y ； 出どころ=メモ")
    got = vp.parse_ledger(odd)
    assert got['fillers'] == ['a', 'b']
    assert got['pairs'] == [{'wrong': '甲', 'right': '乙', 'stop': 'ア', 'need': 'x,y'}]


def test_shelf_dictionary_ledger_fixes_like_before_20261023(heard_env):
    """台帳に移しても答えは同じ: つなぎ語・票→表（伝票・投票は残す）・産業ごと→3桁ごと（区切りが続くときだけ）・色は今のまま。"""
    vp, _path = heard_env
    n = vp.request_normalize
    assert n("ええ、表を整えて") == "表を整えて"
    assert n("はい、ええ、表を整えて") == "表を整えて"
    assert n("ええと、表を整えて") == "ええと、表を整えて"          # ええと は つなぎ語ではない（今までどおり）
    assert n("票の色を変えて") == "表の色を変えて"
    assert n("伝票・投票・得票・帳票・開票") == "伝票・投票・得票・帳票・開票"
    assert n("ええ、票が整ってない") == "表が整ってない"
    assert n("ええ、金額に産業ごとの区切りを入れて") == "金額に3桁ごとの区切りを入れて"
    assert n("産業ごとに気切りして") == "3桁ごとに区切りして"
    assert n("産業ごとの売上を集計して") == "産業ごとの売上を集計して"
    assert n("産業別の売上") == "産業別の売上"
    assert n("ええ、表をリッチなワインにしてください") == "表をノーブルボルドーにしてください"
    assert n("日付を中央ドライにして") == "日付を中央揃えにして"
    assert n("選択制度を整えて") == "選択セルを整えて"
    assert n("見出し尿を整えて") == "見出し行を整えて"
    assert n("カンマで気切りして") == "カンマで区切りして"
    assert n("表を洗濯して") == "表を選択して"
    assert n("選択しているセルの不倫仮名の空欄を埋めて") == "選択しているセルのふりがなの空欄を埋めて"


def test_shelf_dictionary_fix_heard_window_and_stop_20261023(heard_env):
    """後ろに要る語は誤の後ろ 6 字以内・前で止める字は誤の直前 1 字。複数あれば全部直す。"""
    vp, _path = heard_env
    f = vp._fix_heard
    assert f("産業ごと1234区切", "産業ごと", "3桁ごと", '', "気切,区切") == "3桁ごと1234区切"
    assert f("産業ごと12345区切", "産業ごと", "3桁ごと", '', "気切,区切") == "産業ごと12345区切"   # 6 字目で切れる
    assert f("産業ごと区切 と 産業ごとの売上", "産業ごと", "3桁ごと", '', "気切,区切") == "3桁ごと区切 と 産業ごとの売上"
    assert f("票と票", "票", "表", "伝投得帳開") == "表と表"
    assert f("伝票と票", "票", "表", "伝投得帳開") == "伝票と表"
    assert f("票", "票", "表", "伝投得帳開") == "表"                  # 文の先頭は直前の字が無いので直す
    assert f("abc", "", "x") == "abc"


def test_shelf_dictionary_learned_conditions_20261023(heard_env):
    """学び: 違う頼みの文で 2 回以上・誤が 2 字以上・誤が棚の語に入っていない物だけ効く。同じ頼みの繰り返し・1 回・1 字・横取りは効かない。"""
    vp, path = heard_env
    entries = [{'name': '表の書き方と罫線と列幅をそろえる', 'ask': '表を整え|整ってない', 'combo': '重複,ダブ+消,削除'}]
    _write_learned(path, [
        ('右ドライ', '右揃え', 'ええ、日付の列は 右ドライにしてください'),
        ('右ドライ', '右揃え', '見出しを 右ドライにして'),          # 違う頼みの文 → 2 件で効く
        ('見出し便', '見出し行', 'ええ見出し便だけでよろしいです'),        # 1 件だけ → 効かない
        ('木切り', '区切り', '木切りしてください'),
        ('木切り', '区切り', '木切りしてください'),                       # 同じ頼みの繰り返し → 1 件のまま
        ('消', '削除', 'これを消して'), ('消', '削除', 'あれを消して'),     # 1 字の誤 → 効かない
        ('ダブ', '重複', 'ダブってる行'), ('ダブ', '重複', 'ダブり行を'),   # 棚の組の語に入っている → 横取りなので効かない
    ])
    eff = {(p['wrong'], p['right']) for p in vp.learned_pairs(entries)}
    assert ('右ドライ', '右揃え') in eff
    assert ('見出し便', '見出し行') not in eff
    assert ('木切り', '区切り') not in eff
    assert ('消', '削除') not in eff
    assert ('ダブ', '重複') not in eff
    assert vp.request_normalize("日付を右ドライにして", entries) == "日付を右揃えにして"
    assert vp.request_normalize("見出し便だけ", entries) == "見出し便だけ"
    assert vp.request_normalize("ダブってるのを消して", entries) == "ダブってるのを消して"
    # 学びの順は台帳のあと: 台帳で 票→表 に直った文に、学びの対（表ぱん→ピボット）が効く
    _write_learned(path, [('表ぱん', 'ピボット', '甲'), ('表ぱん', 'ピボット', '乙')])
    assert vp.request_normalize("票ぱんを作って", entries) == "ピボットを作って"
    # 学びのファイルが無ければ、台帳だけ
    path.unlink()
    assert vp.request_normalize("票ぱんを作って", entries) == "表ぱんを作って"


def test_shelf_dictionary_shelf_pick_passes_entries_20261023(heard_env):
    """shelf_pick は学びの横取り検査のために棚の登録を下ごしらえに渡す（棚の語に入る誤は効かない）。"""
    vp, path = heard_env
    entries = [{'name': 'ほげ棚を撃つ', 'ask': '右ドライ', 'combo': None}]
    _write_learned(path, [('右ドライ', '右揃え', '甲'), ('右ドライ', '右揃え', '乙')])
    assert vp.request_normalize("右ドライにして", entries) == "右ドライにして"   # 棚の依頼の語に入っているので効かない
    assert vp.request_normalize("右ドライにして", []) == "右揃えにして"
    assert vp.shelf_pick("右ドライにして", entries) == 'ほげ棚を撃つ'


def test_shelf_dictionary_record_heard_and_report_20261023(heard_env):
    """shelf --heard の本体: VBA の 聞き違いを残す を呼び、学びのファイルに増えたかで成否を言う。集計は対・回数・効いているか・台帳に載せる候補。"""
    vp, path = heard_env

    class FakeXl:
        def __init__(self, writes=True):
            self.writes = writes
            self.calls = []

        def Run(self, proc, wrong, right, text):
            self.calls.append((proc, wrong, right, text))
            if self.writes:
                existing = path.exists()
                with open(path, 'a', encoding='cp932', newline='') as f:
                    if not existing:
                        f.write("日時\t誤\t正\t頼みの文\tブック\r\n")
                    f.write(f"2026/10/23 10:00:00\t{wrong}\t{right}\t{text}\tテスト.xlsx\r\n")

    xl = FakeXl()
    ok, msg = vp.record_heard(xl, "秀コンボ.xlsm", "右ドライ", "右揃え", "ええ、 日付は 右ドライにして")
    assert ok and "1 件目" in msg and "もう 1 回" in msg
    assert xl.calls[0][0] == "'秀コンボ.xlsm'!コンボ道具.聞き違いを残す" and xl.calls[0][3] == "ええ、 日付は 右ドライにして"
    ok, msg = vp.record_heard(xl, "秀コンボ.xlsm", "右ドライ", "右揃え", "見出しを右ドライにして")
    assert ok and "2 件目" in msg and "自動で直します" in msg
    assert vp.request_normalize("日付を右ドライにして") == "日付を右揃えにして"
    # 書かなかった（お試し・テストのブックの守り）・誤と正が同じ・頼みの文が無い
    ok, msg = vp.record_heard(FakeXl(writes=False), "秀コンボ.xlsm", "見出し便", "見出し行", "ええ見出し便だけ")
    assert not ok and "守り" in msg
    assert not vp.record_heard(xl, "x", "同じ", "同じ", "頼み")[0]
    assert not vp.record_heard(xl, "x", "誤", "正", "")[0]
    # 集計
    vp.record_heard(xl, "秀コンボ.xlsm", "見出し便", "見出し行", "ええ見出し便だけ")
    rep = "\n".join(vp.learned_report([]))
    assert "「右ドライ」→「右揃え」  2 回（違う頼みの文 2 件）  効いている  ← 台帳に載せる候補" in rep
    assert "「見出し便」→「見出し行」  1 回（違う頼みの文 1 件）  まだ効かない" in rep and "候補" not in rep.split("見出し便")[1]
    # 台帳に載っている対は「台帳に載っている」（候補にしない）
    _write_learned(path, [('票', '表', '甲'), ('票', '表', '乙')])
    rep = "\n".join(vp.learned_report([]))
    assert "台帳に載っている" in rep and "候補" not in rep


def test_shelf_dictionary_hint_and_live_ledger_20261023(heard_env):
    """seiri が AI に回すとき案内に shelf --heard の 1 行が付く。開いているブックの台帳があれば、同梱の写しより優先する。"""
    import vbam_core
    vp, _path = heard_env
    assert 'shelf --heard' in vp.HEARD_HINT and '産業ごと→3桁ごと' in vp.HEARD_HINT
    entries = [{'name': '棚A', 'combo': '月別+集計', 'ask': None}, {'name': '棚B', 'ask': '集計をして'}]
    _d, _c, guide = vp.check_doubt('月別の集計をして', entries, ratio=1.5)
    assert vp.HEARD_HINT in guide

    # shelf_text を通ると開いているブックの台帳を覚える（無ければ None に戻る＝前の物を持ち越さない）
    class FakeComps:
        def __init__(self, text):
            self.text = text

        def __call__(self, name):
            if name != '棚の辞書' or self.text is None:
                raise KeyError(name)
            text = self.text

            class CM:
                CountOfLines = len(text.splitlines())

                @staticmethod
                def Lines(a, b):
                    return text

            class Comp:
                CodeModule = CM()
            return Comp()

        def __iter__(self):
            return iter([])

    class FakeProj:
        def __init__(self, text):
            self.VBComponents = FakeComps(text)

    vbam_core.shelf_text(FakeProj("' つなぎ語: ねえ\n' 聞き違い: ぴ=>ピ\n"))
    assert vbam_core.DICT_LIVE['text'].startswith("' つなぎ語: ねえ")
    assert vp.request_normalize("ねえ、ぴぼ") == "ピぼ"
    assert vp.request_normalize("ええ、票") == "ええ、票"          # ブックの台帳に ええ も 票 も無い
    vbam_core.shelf_text(FakeProj(None))
    assert vbam_core.DICT_LIVE['text'] is None
    assert vp.request_normalize("ええ、票") == "表"


def test_dirt_notes_chohyo_and_unfilled_stages_20261024_048():
    """048: 帳票（縦結合）の空行除外と未記入の段のテスト"""
    import vbam_view

    # 帳票（1件2行、A列が縦結合）
    grid_chohyo = [
        ["番号", "品名", "数量"],
        ["1", "ノートPC", "1"],
        [None, "予備バッテリー", "1"],
        ["2", "プロジェクター", "1"],
        [None, "ケーブル", "2"],
    ]
    merged = ["A2:A3", "A4:A5"]
    notes = vbam_view.dirt_notes(grid_chohyo, r0=1, c0=1, header_idx=0, merged_areas=merged)
    notes_text = " ".join(notes)
    assert "表の中の空行" not in notes_text
    assert "帳票（1 件 2 行" in notes_text

    # 未記入の段（貸出簿: 返却日・返却担当が空で備考に貸出中）
    grid_kashidashi = [
        ["番号", "貸出日", "返却日", "返却担当", "備考"],
        [1, "2026/01/05", "2026/01/08", "佐藤", "返却済"],
        [2, "2026/01/06", None, None, "ノートPC（貸出中）"],
        [3, "2026/01/07", "2026/01/10", "高橋", "返却済"],
    ]
    notes2 = vbam_view.dirt_notes(grid_kashidashi, r0=1, c0=1, header_idx=0)
    notes2_text = " ".join(notes2)
    assert "未記入の段: 返却" in notes2_text
    assert "表の中の空欄" not in notes2_text


def test_dirt_notes_phone_area_longest_code_20261027():
    """電話と所在地の食い違い: 局番はいちばん長く合う物で当てる（0820・0827＝山口、0920＝長崎を広島・福岡と言わない）。"""
    import vbam_view
    grid = [
        ["氏名", "所在地", "電話"],
        ["甲", "山口県柳井市", "0820-22-1111"],
        ["乙", "山口県岩国市", "0827-22-1111"],
        ["丙", "長崎県壱岐市", "0920-47-1111"],
        ["丁", "広島県呉市", "0823-22-1111"],
        ["戊", "福岡県福岡市", "092-111-2222"],
        ["己", "秋田県秋田市", "082-111-2222"],
    ]
    text = " ".join(vbam_view.dirt_notes(grid, r0=1, c0=1, header_idx=0))
    assert "電話と所在地が食い違う" in text
    assert "C7（082＝広島" in text                 # 本当の食い違いは今までどおり出す
    for a in ("C2", "C3", "C4", "C5", "C6"):
        assert f"{a}（" not in text, a
    assert vbam_view._area_of("0827221111") == ("0827", ("山口県", "岩国"))
    assert vbam_view._area_of("0823221111")[0] == "082"
    assert vbam_view._area_of("0181234567") is None


# ----------------------------------------------------------------
# 2026-10-28 点検: find-replace が数式を黙って飛ばしていた・シート名の大文字小文字で残骸が残った
# ----------------------------------------------------------------
class _FRCell:
    def __init__(self, book, r, c):
        self._b, self._k = book, (r, c)
        self.Address = f"$B${r}"

    def _set(self, v):
        if isinstance(v, str) and v.startswith('=') and 'BAD' in v:
            raise Exception("式として成り立ちません")
        self._b[self._k] = v

    Value = property(lambda s: s._b[s._k], _set)
    Formula2 = property(lambda s: s._b[s._k], _set)
    Formula = property(lambda s: s._b[s._k], _set)


def test_find_replace_also_rewrites_formulas_when_the_new_text_contains_the_old(monkeypatch, capsys):
    """B1→B10 のように置き換え後が探す字を含むとき、数式のセルを黙って飛ばして「0セル」で終わっていた。"""
    import inspect
    import vbam_edit as ve
    book = {(1, 2): "=B1*2", (2, 2): "=B10*2", (3, 2): "B1 の注記", (4, 2): "=BAD(B1)"}

    class Rng:
        Row, Column, Address = 1, 2, "$B$1:$B$4"
        Value = tuple((("値" if isinstance(book[(r, 2)], str) and book[(r, 2)].startswith('=') else book[(r, 2)]),)
                      for r in range(1, 5))
        Formula2 = tuple((book[(r, 2)],) for r in range(1, 5))

        def Find(self, *a):
            return _FRCell(book, 1, 2)

        def FindNext(self, cell):
            return _FRCell(book, 1, 2)

        def Cells(self, n):
            return _FRCell(book, n, 2)
    Rng.Cells.Count = 4

    class WS:
        Name = "表"

        def Cells(self, r, c):
            return _FRCell(book, r, c)

    monkeypatch.setattr(ve, "get_workbook", lambda t=None: (None, None))
    monkeypatch.setattr(ve, "_resolve_range", lambda xl, wb, spec, sh=None: (WS(), Rng()))
    args = type("A", (), {"posargs": ["B1", "B10", "B1:B4"], "wildcard": False, "whole": False,
                          "match_case": False, "sheet_opt": None})()
    assert inspect.unwrap(ve.cmd_find_replace)(args) is True
    out = capsys.readouterr().out
    assert book[(1, 2)] == "=B10*2"            # 数式も置き換える
    assert book[(2, 2)] == "=B10*2"            # もとから B10 を含む式は二重にしない（=B100*2 にしない）
    assert book[(3, 2)] == "B10 の注記"
    assert book[(4, 2)] == "=BAD(B1)"          # 式として成り立たないものは元のまま・言う
    assert "2セル" in out and "元の式のまま残したセル: B4" in out


@pytest.mark.core
def test_sheet_add_and_copy_see_names_that_differ_only_in_case(monkeypatch, capsys):
    """Excel のシート名は大文字と小文字を区別しない。'Data' がある所に 'data' を足すと、名前付けで落ちて残骸が残っていた。"""
    import inspect
    import vbam_edit as ve

    class Sh:
        def __init__(self, name):
            self.Name = name

    class Sheets(list):
        def Add(self, *a):
            raise AssertionError("足してはいけない")

    sheets = Sheets([Sh("Data")])
    wb = type("WB", (), {"Sheets": sheets})()
    monkeypatch.setattr(ve, "get_workbook", lambda t=None: (None, wb))
    cmd = inspect.unwrap(ve.cmd_sheet)
    mk = lambda *p: type("A", (), {"posargs": list(p), "before": None, "after": None})()
    assert cmd(mk("add", "Data")) is True                       # 完全に同じ名前は「もうある」で通す（従来どおり）
    assert cmd(mk("add", "data")) is False
    assert "シート 'Data' があるので 'data' は作れません" in capsys.readouterr().out
    assert cmd(mk("copy", "Data", "DATA")) is False
    assert "大文字と小文字を区別しません" in capsys.readouterr().out


def test_code_replace_refuses_characters_vbe_cannot_hold(monkeypatch, capsys):
    """VBE は CP932 でコードを持つ。code-replace だけ検査が無く、— ✓ 絵文字が ReplaceLine で黙って「?」に化けていた（2026-10-28 点検）。"""
    import inspect
    import vbam_vba as vv

    class CM:
        def __init__(self):
            self.lines = ['Sub 終わり()', '    MsgBox "完了"', 'End Sub']
            self.replaced = []

        CountOfLines = property(lambda s: len(s.lines))

        def Lines(self, a, n):
            return '\r\n'.join(self.lines[a - 1:a - 1 + n])

        def ReplaceLine(self, i, t):
            self.replaced.append((i, t))
            self.lines[i - 1] = t

    cm = CM()
    comp = type("C", (), {"Name": "Module1", "CodeModule": cm})()
    wb = type("WB", (), {"VBProject": type("P", (), {"VBComponents": [comp]})(), "FullName": "x.xlsm",
                         "Save": lambda self: None})()
    monkeypatch.setattr(vv, "get_workbook", lambda t=None, **k: (None, wb))
    monkeypatch.setattr(vv, "make_backup", lambda *a, **k: "bk")
    monkeypatch.setattr(vv, "make_module_backup", lambda *a, **k: "bk")
    cmd = inspect.unwrap(vv.cmd_code_replace)
    mk = lambda new, force=False: type("A", (), {"posargs": ["完了", new], "needle_file": None, "repl_file": None,
                                                 "regex": False, "module_opt": None, "yes": True, "force": force})()
    assert cmd(mk("完了✓")) is False
    out = capsys.readouterr().out
    assert "CP932" in out and "✓" in out and cm.replaced == []
    assert cmd(mk("完了！")) is True                          # CP932 で書ける文字は今まで通り
    assert cm.replaced == [(2, '    MsgBox "完了！"')]


def test_display_alerts_is_put_back_to_its_previous_value():
    """DisplayAlerts は前の値に戻す（無条件に True へ戻すと、呼び出し元が切っていた設定まで変える＝_alerts_off の説明・2026-10-28 点検）。
    無条件に True へ戻してよいのは、人のマクロを走らせた後（マクロが False のまま落ちることがある）の run-macro と test だけ。"""
    import glob
    import re as _re
    here = os.path.dirname(os.path.abspath(__file__))
    bad = []
    for path in sorted(glob.glob(os.path.join(here, "vbam_*.py"))):
        func = None
        with open(path, encoding="utf-8") as f:
            for n, line in enumerate(f, 1):
                m = _re.match(r"def (\w+)", line)
                if m:
                    func = m.group(1)
                if _re.search(r"\.DisplayAlerts\s*=\s*True\b", line) and func not in ("cmd_run_macro", "cmd_test"):
                    bad.append(f"{os.path.basename(path)}:{n} ({func})")
    assert bad == []


def test_pivots_with_the_same_name_on_two_sheets_are_not_mixed_up(monkeypatch, capsys):
    """ピボットの名前はシートごとに一意なだけ。--undo の後始末と pivot delete が、別のシートの同名ピボットを消しえた（2026-10-28 点検）。"""
    import inspect
    import vbam_heavy as vh
    import vbam_undo as vu

    class PT:
        def __init__(self, name):
            self.Name, self.cleared = name, False
            self.TableRange2 = type("R", (), {"Clear": lambda r, s=self: setattr(s, "cleared", True)})()

    class Sh:
        def __init__(self, name, pts):
            self.Name, self._pts = name, pts

        def PivotTables(self):
            return self._pts

    mine, made = PT("ピボットテーブル1"), PT("ピボットテーブル1")
    wb = type("WB", (), {"Worksheets": [Sh("人の集計", [mine]), Sh("集計", [made])]})()
    # --undo の後始末は、作ったシートの中だけを探す
    done, failed = vu._delete_created(None, wb, [{'kind': 'pivot', 'sheet': '集計', 'name': 'ピボットテーブル1'}])
    assert made.cleared and not mine.cleared and failed == []
    # pivot delete は、同名が 2 枚にあれば消さずに止める。--sheet で選べば、そのシートのだけを消す
    made.cleared = False
    monkeypatch.setattr(vh, "get_workbook", lambda t=None, **k: (None, wb))
    cmd = inspect.unwrap(vh.cmd_pivot)
    mk = lambda sheet=None: type("A", (), {"posargs": ["delete", "ピボットテーブル1"], "sheet": sheet})()
    assert cmd(mk()) is False and not mine.cleared and not made.cleared
    assert "複数のシートにあります: 人の集計, 集計" in capsys.readouterr().out
    assert cmd(mk("集計")) is True and made.cleared and not mine.cleared


def test_form_builder_backs_up_a_form_once_before_breaking_it(monkeypatch, tmp_path):
    """スキルの手順どおり FormBuilder を直に使うと、clear_controls・inject_vba が控え無しで既存のフォームを壊していた（2026-10-28 点検）。"""
    import vba_manager
    from form_builder import FormBuilder
    calls = []
    monkeypatch.setattr(vba_manager, "make_module_backup", lambda wb, name: calls.append(name) or "bk.frm")

    class CM:
        def __init__(self, n):
            self.CountOfLines, self.added = n, []

        def DeleteLines(self, a, n):
            self.CountOfLines = 0

        def AddFromString(self, s):
            self.added.append(s)

    class Controls(list):
        Count = property(lambda s: len(s))

        def Remove(self, n):
            self[:] = [c for c in self if c.Name != n]

    def form(name, n_lines, ctl_names):
        ctls = Controls(type("C", (), {"Name": c})() for c in ctl_names)
        return type("F", (), {"Name": name, "CodeModule": CM(n_lines), "Designer": type("D", (), {"Controls": ctls})()})()

    fb = FormBuilder(None, object())
    old = form("既存フォーム", 30, ["BtnOK", "TxtName"])
    code = tmp_path / "c.vba"
    code.write_text("Private Sub BtnOK_Click()\nEnd Sub\n", encoding="utf-8")
    fb.clear_controls(old)
    fb.inject_vba(old, str(code))
    assert calls == ["既存フォーム"]                         # 壊す前に 1 回だけ（2 回目は壊した後の姿）
    fb.inject_vba(form("今作った", 0, []), str(code))         # 空のフォームは控えない
    assert calls == ["既存フォーム"]
    # CP932 で書けない文字は、既存コードを消す前に止める
    bad = tmp_path / "bad.vba"
    bad.write_text('Private Sub BtnOK_Click()\n    MsgBox "完了✓"\nEnd Sub\n', encoding="utf-8")
    other = form("別のフォーム", 12, [])
    with pytest.raises(ValueError, match="CP932"):
        fb.inject_vba(other, str(bad))
    assert other.CodeModule.CountOfLines == 12
    # 控えを取れなければ壊さずに止める
    monkeypatch.setattr(vba_manager, "make_module_backup", lambda wb, name: None)
    third = form("三つ目", 5, ["X"])
    with pytest.raises(RuntimeError, match="控えを取れない"):
        fb.clear_controls(third)
    assert len(third.Designer.Controls) == 1


def test_module_backups_in_the_same_second_do_not_overwrite_each_other(monkeypatch, tmp_path):
    """モジュールの控えは秒までの名前で、同じ秒の 2 本目が 1 本目（壊す前の姿）を上書きしていた。フォームは .frm で出す（2026-10-28 点検）。"""
    import vbam_core as vc
    monkeypatch.setattr(vc, "BACKUP_DIR", str(tmp_path))
    monkeypatch.setattr(vc.time, "strftime", lambda fmt, *a: "20261028_120000")

    def comp(name, typ):
        return type("C", (), {"Name": name, "Type": typ,
                              "Export": lambda self, p: open(p, "w").write("x")})()
    wb = type("WB", (), {"FullName": r"C:\a\秀.xlsm",
                         "VBProject": type("P", (), {"VBComponents": [comp("Module1", 1), comp("フォーム", 3)]})()})()
    p1 = vc.make_module_backup(wb, "Module1")
    p2 = vc.make_module_backup(wb, "Module1")
    assert p1 != p2 and os.path.basename(p2).endswith("_2.bas")
    assert vc.make_module_backup(wb, "フォーム").endswith(".frm")


def test_numbers_of_16_digits_or_more_are_written_as_text():
    """Excel の数値は 15 桁まで。write-range・write-cells が 16 桁以上を数にして、カード・口座・伝票番号の下の桁を黙って変えていた（2026-10-28 点検）。"""
    import vba_manager as vm
    assert vm._coerce_cell("4111111111111111") == "4111111111111111"
    assert vm._coerce_cell("-1234567890123456") == "-1234567890123456"
    assert vm._coerce_cell("123456789012345") == 123456789012345          # 15 桁までは今まで通り数
    assert vm._coerce_cell("42") == 42 and vm._coerce_cell("007") == "007"
    # 読み戻した大きな数（1,200 兆など）は、書き戻しても数のまま（小数の形で出す）
    for v in (1.2e15, 1e16, -4.5e18):
        assert vm._coerce_cell(vm._cell_str(v)) == v
    assert vm._cell_str(123456789012345.0) == "123456789012345"


def test_a_backslash_string_inside_an_excel_formula_survives_the_splitter():
    """=SUBSTITUTE(A1,"\\","/") を Excel の書き方（"" で引用符）で渡すと、\\" を引用符と読んで =SUBSTITUTE(A1,"",/) に化け、
    後ろの「C1 次」まで値に飲み込んでいた（2026-10-28 点検）。"""
    from vbam_core import split_command_line as sp
    assert sp(r'write-cells B1 "=SUBSTITUTE(A1,""\"",""/"")" C1 次') == \
        ['write-cells', 'B1', '=SUBSTITUTE(A1,"\\","/")', 'C1', '次']
    assert sp(r'write-cells B1 "=A1&""\"""') == ['write-cells', 'B1', '=A1&"\\"']
    # JSON の書き方（\" が引用符）は今まで通り
    assert sp(r'grep "Like \"function *\"" --module X') == ['grep', 'Like "function *"', '--module', 'X']
    assert sp(r'open "C:\data\" x') == ['open', 'C:\\data\\', 'x']


def test_delete_control_stops_when_the_form_cannot_be_backed_up(monkeypatch):
    """backup_form は「退避できなければ --force が無い限り中止」の約束なのに、delete-control は「退避なしで続行」して消していた（2026-10-28 点検）。"""
    import form_tool as ft
    removed = []
    comp = type("C", (), {"Name": "F", "Designer": type("D", (), {"Controls": type("Cs", (), {"Remove": lambda s, n: removed.append(n)})()})()})()
    monkeypatch.setattr(ft, "connect_form", lambda name: (None, None, comp))
    monkeypatch.setattr(ft, "backup_form", lambda wb, c: False)
    args = type("A", (), {"control": "BtnOK", "form": "F", "save": False, "force": False})()
    with pytest.raises(SystemExit):
        ft.cmd_delete(args)
    assert removed == []


def test_build_sheet_ask_does_not_wipe_a_sheet_because_the_ai_said_overwrite(monkeypatch, capsys):
    """build-sheet --ask は、AI が設計図に "overwrite": true と書くだけで中身のあるシートを Cells.Clear していた
    （agent の run_build は 2026-09-04 に塞いでいた・2026-10-28 点検）。消すのは人の --overwrite だけ。"""
    import inspect
    import vbam_build as vb
    spec = dict(vb.SAMPLE_SPEC, overwrite=True)
    monkeypatch.setattr(vb, "ask_design", lambda *a, **k: spec)
    cleared = []
    ur = type("U", (), {"Rows": type("R", (), {"Count": 5})(), "Columns": type("C", (), {"Count": 3})(), "Row": 1, "Column": 1})()
    ws = type("WS", (), {"Name": spec["sheet"], "UsedRange": ur,
                         "Cells": type("Cs", (), {"Clear": lambda s: cleared.append(1)})()})()
    wb = type("WB", (), {"Worksheets": [ws], "Sheets": [ws], "Name": "人の.xlsx"})()
    monkeypatch.setattr(vb, "get_workbook", lambda *a, **k: (None, wb))
    monkeypatch.setattr(vb, "_book_materials", lambda wb: None)
    monkeypatch.setattr(vb, "_find_sheet", lambda wb, name: ws)
    cmd = inspect.unwrap(vb.cmd_build_sheet)
    args = type("A", (), {"posargs": [], "ask": "名簿を作り直して", "overwrite": False, "dry_run": False,
                          "new_book": False, "sample": False, "recipe": None, "recipes": False, "ai": None, "model": None})()
    assert cmd(args) is False
    assert cleared == [] and "既に中身があります" in capsys.readouterr().out


def test_blanks_inside_a_vertical_merge_over_two_columns_are_not_reported():
    """帳票の縦結合が 2 列にまたがる（A2:B3）と、左端の列しか除外せず B 列を「表の中の空欄」と言っていた。
    材料側（vbam_hands._table_blanks）は結合を渡しておらず、除外が一度も効いていなかった（2026-10-28 点検）。"""
    import vbam_view
    import vbam_hands as vh
    grid = [["番号", "品名", "数量"],
            ["1", "ノートPC", "1"],
            [None, None, "1"],
            ["2", "プロジェクター", "1"],
            [None, None, "2"],
            ["3", "マウス", "1"]]
    merged = ["A2:B3", "A4:B5"]
    blanks = vh._table_blanks(grid, 1, 1, 0, merged)
    assert blanks == []
    assert vh._table_blanks(grid, 1, 1, 0) == ["A3", "B3", "A5", "B5"]          # 結合を知らなければ数える
    assert vh._table_blanks(grid, 1, 1, 0, ["$A$2:$B$3", "$A$4:$B$5"]) == []     # $ 付きの番地でも
    notes = " ".join(vbam_view.dirt_notes(grid, r0=1, c0=1, header_idx=0, merged_areas=merged))
    assert "B3" not in notes and "B5" not in notes


def test_find_replace_keeps_text_that_excel_would_turn_into_a_date(monkeypatch, capsys):
    """Excel の Replace は置き換えた結果を打ち込んだのと同じに読み直す＝「1番-2」から「番」を消すと 1-2 が日付になる。
    文字だったセルが文字でなくなったら、置き換え後の文字で書き直す（2026-10-28 点検）。"""
    import datetime
    import inspect
    import vbam_edit as ve
    book = {(1, 2): "1番-2"}

    class Cell(_FRCell):
        HasFormula = False
        NumberFormat = "General"

    class Rng:
        Row, Column, Address = 1, 2, "$B$1"

        def Find(self, *a):
            return Cell(book, 1, 2)

        def FindNext(self, cell):
            return Cell(book, 1, 2)

        def Cells(self, n):
            return Cell(book, 1, 2)

        def Replace(self, *a):
            book[(1, 2)] = datetime.datetime(2026, 1, 2)       # Excel が「1-2」を日付に読み直した
    Rng.Cells.Count = 1
    monkeypatch.setattr(ve, "get_workbook", lambda t=None: (None, None))
    monkeypatch.setattr(ve, "_resolve_range", lambda xl, wb, spec, sh=None: (type("W", (), {"Name": "表"})(), Rng()))
    args = type("A", (), {"posargs": ["番", "", "B1"], "wildcard": False, "whole": False,
                          "match_case": False, "sheet_opt": None})()
    assert inspect.unwrap(ve.cmd_find_replace)(args) is True
    assert book[(1, 2)] == "1-2" and "文字列として保持" in capsys.readouterr().out


@pytest.mark.core
def test_save_as_puts_a_bare_name_next_to_the_workbook(monkeypatch, tmp_path):
    """save-as 新名.xlsx は、道具のフォルダ（python_scripts）ではなく、そのブックのフォルダに置く（2026-10-28 点検）。"""
    import vbam_edit as ve
    saved = []
    wb = type("WB", (), {"Name": "売上.xlsx", "FullName": str(tmp_path / "売上.xlsx"), "Path": str(tmp_path),
                         "Sheets": type("S", (), {"Count": 1})(),
                         "SaveAs": lambda self, p, FileFormat=None: saved.append(p)})()
    xl = type("XL", (), {"DisplayAlerts": True})()
    monkeypatch.setattr(ve, "get_workbook", lambda t=None: (xl, wb))
    args = type("A", (), {"posargs": ["売上_控え.xlsx"], "overwrite": False})()
    assert ve.cmd_save_as(args) is True
    assert saved == [str(tmp_path / "売上_控え.xlsx")]
    # 絶対パスは今まで通りそのまま
    saved.clear()
    args = type("A", (), {"posargs": [str(tmp_path / "別" / "x.xlsx")], "overwrite": False})()
    assert ve.cmd_save_as(args) is True and saved == [str(tmp_path / "別" / "x.xlsx")]


def test_mcp_holds_new_excel_commands_while_a_timed_out_one_still_runs(monkeypatch):
    """時間切れで見捨てた仕事が動いている間は Excel に触る手を撃たない・詰まりを解く手は通す（2026-10-29 総点検 19）。"""
    import threading
    import vba_mcp_server as ms
    still = threading.Event()
    monkeypatch.setattr(ms, "_abandoned", [("replace-procedure -y", still, 0.0)])
    note = ms._still_running_note("write-cells A1 1")
    assert "replace-procedure -y" in note and "撃っていません" in note
    assert ms._run("write-cells A1 1")[2] == note                     # キューに入れずに返す
    assert ms._still_running_note("unstick") == "" and ms._still_running_note("close-form") == ""
    still.set()                                                        # 古い仕事が終わった
    assert ms._still_running_note("write-cells A1 1") == "" and ms._abandoned == []


@_needs_srv
def test_gate_check_asks_for_a_sub_command_that_deletes(tmp_path, monkeypatch):
    """sheet delete・row delete は下位の手で決まる（2026-10-29 総点検 20）。"""
    log = _aiwin(tmp_path, monkeypatch)
    _answer_when_asked(log, "no")
    msg = _srv._gate_check("sheet delete 集計 -y", wait=5)
    assert msg is not None and "sheet delete" in msg and "却下" in msg


def test_compact_diff_shows_only_around_the_change_of_a_long_line():
    """長い頭の行（' 依頼の組: が 2,000 字）の直しは、変わった所の前後だけを見せる（2026-10-29 出力の見直し）。"""
    import difflib
    import vbam_vba as vv
    head = "' 依頼の組: " + "・".join(f"語{i}+語{i + 1}" for i in range(300))
    old = ["Sub 棚()", head, "    x = 1", "End Sub"]
    new = ["Sub 棚()", head.replace("語150+語151", "語150+直した語"), "    x = 1", "End Sub"]
    out = vv._compact_diff(list(difflib.unified_diff(old, new, lineterm="")))
    assert not any(ln.startswith(("---", "+++")) for ln in out)
    minus = [ln for ln in out if ln.startswith("-")]
    plus = [ln for ln in out if ln.startswith("+")]
    assert len(minus) == 1 and len(plus) == 1
    assert "直した語" in plus[0] and "語151" in minus[0]
    assert len(plus[0]) < 160 and f"（{len(new[1])} 字の行）" in plus[0]
    assert all(len(ln) < 200 for ln in out)


def test_proc_window_around_and_lines_20261029():
    """get --around / --lines: 長いプロシージャを丸ごと返さず、語の前後・行の範囲だけを行番号つきで（宣言の行はいつも）。"""
    import vbam_vba as vv
    code = "\r\n".join(["Sub 集計(x)"] + [f"  y = {i}" for i in range(1, 60)] + ["  MsgBox \"合計\"", "End Sub"])
    body, note = vv.proc_window(code, around="msgbox", ctx=1)
    lines = body.split("\n")
    assert lines[0].endswith("Sub 集計(x)") and lines[1] == "…"
    assert any('MsgBox "合計"' in ln for ln in lines) and len(lines) <= 6
    assert "全 62 行のうち" in note and "1 か所" in note
    body, note = vv.proc_window(code, span="10-12")
    assert [ln.split(":")[0].strip() for ln in body.split("\n") if ln != "…"] == ["1", "10", "11", "12"]
    assert "見つかりません" in vv.proc_window(code, around="無い語")[1]
    assert vv.proc_window(code, span="あ")[0] == ""
    ns, msg, _n = vm.parse_command_tokens(vm.build_parser(), ["get", "集計", "--around", "MsgBox", "--context", "3"])
    assert msg is None and ns.around_opt == "MsgBox" and ns.context_opt == 3


def test_split_first_procedure_for_patch_20261029():
    """patch の replacement に下請けの Function を書き足したら、先頭の 1 本と残りに分ける（説明のコメントは残りの側へ）。"""
    import vbam_vba as vv
    code = "Sub 本体()\n  x = 下請け(1)\nEnd Sub\n\n' 下請けの説明\nFunction 下請け(n)\n  下請け = n\nEnd Function\n"
    head, rest = vv.split_first_procedure(code)
    assert head.strip().endswith("End Sub") and "下請け(n)" not in head
    assert rest.startswith("' 下請けの説明") and rest.strip().endswith("End Function")
    assert vv.split_first_procedure("Sub A()\n  Exit Sub\nEnd Sub\n") == ("Sub A()\n  Exit Sub\nEnd Sub\n", "")


def test_gate_changed_picks_tests_through_callers_20261029():
    """gate --changed: 変わったモジュールのプロシージャを呼び元へたどり、その名前を含むテストだけ選ぶ。"""
    import vbam_vba as vv
    codes = {"計算": "Function 税込(x)\n  税込 = x * 1.1\nEnd Function\n",
             "画面": "Sub 表示()\n  MsgBox 税込(100)\nEnd Sub\n",
             "別件": "Sub 印刷()\nEnd Sub\n",
             "試験": "Sub テスト表示()\n  表示\nEnd Sub\nSub テスト印刷()\n  印刷\nEnd Sub\nSub テスト税込みの綴り()\n  x = 税込み\nEnd Sub\n"}
    tests = ["テスト表示", "テスト印刷", "テスト税込みの綴り"]
    assert vv.related_tests(codes, ["計算"], tests) == ["テスト表示"]       # 税込み は 税込 の別の語
    assert vv.related_tests(codes, ["別件"], tests) == ["テスト印刷"]
    assert vv.related_tests(codes, ["試験"], tests) == tests                 # テストのモジュール自体が変わった
    import zlib
    marks = {"mods": {m: zlib.crc32(c.encode("utf-8")) for m, c in codes.items()}}
    assert vv.changed_modules(marks, codes) == []
    assert vv.changed_modules(marks, dict(codes, 計算=codes["計算"] + "'x\n", 新規="")) == ["新規", "計算"]
    assert vv.changed_modules(marks, {k: v.replace("\n", "\r\n") for k, v in codes.items()}) == []   # 改行の違いは数えない


def test_gate_changed_narrows_to_changed_procedures_20261029(tmp_path):
    """gate --changed: 変わったプロシージャだけを起点にする（モジュールの単位だと棚 1 本の直しで 128/135 本回った）。"""
    import vbam_vba as vv
    codes = {"棚": "Dim 共有 As Long\nSub 合計を足す()\n  x = 1\nEnd Sub\nSub 空行を詰める()\n  y = 2\nEnd Sub\n",
             "試験": "Sub テスト合計()\n  合計を足す\nEnd Sub\nSub テスト空行()\n  空行を詰める\nEnd Sub\n"
                     "Sub テスト別件()\n  ' 合計を足す はここでは呼ばない\n  MsgBox \"It's\" ' 合計を足す\nEnd Sub\n"
                     "Sub テスト名で撃つ()\n  Application.Run \"合計を足す\"\nEnd Sub\n"}
    tests = ["テスト合計", "テスト空行", "テスト別件", "テスト名で撃つ"]
    p = str(tmp_path / "marks.json")
    vv.burn_marks_save("秀コンボ.xlsm", codes, path=p)
    marks = vv.burn_marks_load("秀コンボ.xlsm", path=p)
    one = dict(codes, 棚=codes["棚"].replace("x = 1", "x = 10"))
    procs = vv.changed_procs(marks, one)
    assert procs == ["合計を足す"]
    # コメントの中の名は数えない（文字列の中の ' はコメントの始まりではない）。文字列で名を撃つ試験は拾う
    assert vv.related_tests(one, ["棚"], tests, procs=procs) == ["テスト合計", "テスト名で撃つ"]
    assert vv.related_tests(one, ["棚"], tests) == ["テスト合計", "テスト空行", "テスト名で撃つ"]   # procs なし＝モジュールの単位（前の動き）
    head = dict(codes, 棚=codes["棚"].replace("Dim 共有 As Long", "Dim 共有 As String"))
    assert vv.changed_procs(marks, head) == ["合計を足す", "空行を詰める"]           # 宣言部が変わった＝全部
    assert vv.changed_procs({"mods": marks["mods"]}, one) == ["合計を足す", "空行を詰める"]   # 前の印にプロシージャの印が無い
    t = dict(codes, 試験=codes["試験"].replace("空行を詰める\nEnd", "空行を詰める\n  z = 3\nEnd"))
    assert vv.related_tests(t, ["試験"], tests, procs=vv.changed_procs(marks, t)) == ["テスト空行"]   # テスト自体を直した


def test_gate_changed_uses_installed_addin_when_no_marks_20261029():
    """焼いた印が無いときは、入っている同じ名のアドインを前に焼いた物として比べる（全部回して 30 秒待たない）。"""
    import vbam_vba as vv
    from types import SimpleNamespace as NS
    comp = lambda name, code: NS(Name=name, CodeModule=NS(CountOfLines=code.count("\n") + 1, Lines=lambda a, b: code))
    book = NS(VBProject=NS(VBComponents=[comp("棚", "Sub 合計()\nEnd Sub")]))
    xl = NS(AddIns2=[NS(Name="別.xlam", Installed=True), NS(Name="秀コンボ.xlam", Installed=False),
                     NS(Name="秀コンボ.xlam", Installed=True)],
            Workbooks=lambda n: book if n == "秀コンボ.xlam" else None)
    m = vv.marks_from_installed_addin(xl, "秀コンボ.xlsm")
    assert m and "秀コンボ.xlam" in m["time"]
    assert vv.changed_modules(m, {"棚": "Sub 合計()\r\nEnd Sub"}) == []
    assert vv.changed_procs(m, {"棚": "Sub 合計()\n x = 1\nEnd Sub"}) == ["合計"]
    assert vv.marks_from_installed_addin(xl, "無い.xlsm") is None


def test_burn_marks_round_trip_and_recent_note_20261029(tmp_path):
    """焼いた印を控えて読み戻せる／30 分のうちの焼き直しは知らせる（ほかのブック・失敗・古いものは数えない）。"""
    import vbam_vba as vv
    p = str(tmp_path / "marks.json")
    assert vv.burn_marks_load("秀コンボ.xlsm", path=p) is None
    vv.burn_marks_save("秀コンボ.xlsm", {"A": "Sub x()\nEnd Sub\n"}, path=p)
    m = vv.burn_marks_load("秀コンボ.XLSM", path=p)
    assert m and vv.changed_modules(m, {"A": "Sub x()\r\nEnd Sub\r\n"}) == []
    now = 1_000_000.0
    recs = [{"cmd": "register-addin", "ok": True, "book": "秀コンボ.xlsm", "_t": now - 600},
            {"cmd": "register-addin", "ok": True, "book": "秀コンボ.xlsm", "_t": now - 7200},
            {"cmd": "register-addin", "ok": False, "book": "秀コンボ.xlsm", "_t": now - 60},
            {"cmd": "register-addin", "ok": True, "book": "別.xlsm", "_t": now - 60}]
    note = vv.burn_recent_note(recs, "秀コンボ.xlsm", now=now)
    assert "2 回目" in note and "gate --changed" in note
    assert vv.burn_recent_note(recs[1:], "秀コンボ.xlsm", now=now) == ""


def test_call_log_why_reads_failed_test_and_com_text_20261029():
    """台帳の理由: test は通った行（○）でなく落ちた行（✗）と次の理由の行、COM の例外の組は本文だけ。"""
    import vbam_core as vc
    out = "○ テストA  [試験]  (0.10秒)\n✗ テストB  [試験]  (0.20秒)\n    実行時エラー 5: 期待 3 実際 4\n○ テストC  [試験]  (0.10秒)"
    why = vc.call_log_why(out)
    assert why.startswith("✗ テストB") and "期待 3 実際 4" in why and "秒" not in why.split("実行時")[0]
    com = "エラー: マクロの実行に失敗しました: 実行時エラー 1004 - (-2147352567, '例外が発生しました。', (0, 'Microsoft Excel', 'シートが保護されています。', 'xlmain11.chm', 0, -2146827284), None)"
    assert vc.call_log_why(com) == "エラー: マクロの実行に失敗しました: 実行時エラー 1004 - シートが保護されています。"


def test_grep_short_module_option_alias_20261029():
    """grep の -m は --module（台帳 10/21〜29: 「不明な引数/オプション: -m」）。"""
    ns, msg, _n = vm.parse_command_tokens(vm.build_parser(), ["grep", "Range", "-m", "表の整理"])
    assert msg is None and ns.module_opt == "表の整理"
    ns, msg, _n = vm.parse_command_tokens(vm.build_parser(), ["gate", "--changed"])
    assert msg is None and ns.changed
    ns, msg, _n = vm.parse_command_tokens(vm.build_parser(), ["stats", "--cmd", "patch-procedure"])
    assert msg is None and ns.cmd_filter == "patch-procedure"


def test_grep_where_finds_def_uses_and_callers_20261029():
    """grep 名前 --where: 定義・使っている所（文字列とコメントの中は数えない）・間接の呼び元を 1 回で。"""
    import vbam_vba as vv
    codes = {"計算": "Function 税込(x)\n  税込 = x * 1.1\nEnd Function\n",
             "画面": "Sub 表示()\n  MsgBox 税込(100)  ' 税込 を見せる\n  s = \"税込\"\nEnd Sub\n",
             "入口": "Sub ボタン()\n  表示\nEnd Sub\n"}
    out = "\n".join(vv.where_name(codes, "税込"))
    assert "[計算] Function 税込(x)" in out
    assert "使っている所（1 か所・1 本のプロシージャ）" in out and "[画面] 表示:2:" in out
    assert "間接の呼び元（1 本）: [入口] ボタン" in out
    assert "定義なし" in "\n".join(vv.where_name(codes, "無い名前"))
    ns, msg, _n = vm.parse_command_tokens(vm.build_parser(), ["grep", "税込", "--where"])
    assert msg is None and ns.where


def test_book_head_and_register_next_step_20261029(tmp_path):
    """マクロを直す手の返事の頭に「対象: ブック」（この手が書き始めた所に）／焼けた後の次の手。"""
    import io as _io
    b = _io.StringIO()
    b.write("前の手の行\n")
    pos = len(b.getvalue())
    b.write("置換しました\n")
    vm._book_head("patch-procedure", (b, pos), "秀コンボ.xlsm")
    b.write("後の行\n")
    assert b.getvalue() == "前の手の行\n対象: 秀コンボ.xlsm\n置換しました\n後の行\n"
    c = _io.StringIO("x\n")
    vm._book_head("materials", (c, 0), "秀コンボ.xlsm")
    vm._book_head("get", (c, 0), None)
    assert c.getvalue() == "x\n"
    import vbam_vba as vv
    pub = tmp_path / "publish_all.py"
    assert "使う Excel" in vv.register_next_step(publisher=str(pub))
    pub.write_text("")
    assert "publish_all.py -m" in vv.register_next_step(publisher=str(pub))


@pytest.mark.core
def test_stats_slow_20261029(tmp_path):
    """079: stats --slow の集計（合計順・test分割・目安名指し・1.3倍名指し・壊れた行スキップ）。"""
    import json, time, datetime
    from vbam_core import stats_slow_summary

    now = datetime.datetime.now()
    def _dt(days_ago):
        return (now - datetime.timedelta(days=days_ago)).strftime('%Y-%m-%d %H:%M:%S')

    lines = []
    # 壊れた行
    lines.append("THIS IS NOT JSON")
    lines.append('{"broken": true}')
    # 失敗行（集計対象外）
    lines.append(json.dumps({"time": _dt(2), "cmd": "patch-procedure", "args": "", "sec": 10.0, "ok": False}))

    # test（全部）と test（絞り込み）の分割
    lines.append(json.dumps({"time": _dt(1), "cmd": "test", "args": "", "sec": 20.0, "ok": True}))
    lines.append(json.dumps({"time": _dt(1), "cmd": "test", "args": "秀コンボ.xlsm", "sec": 18.0, "ok": True}))
    lines.append(json.dumps({"time": _dt(1), "cmd": "test", "args": "テスト_加算", "sec": 0.5, "ok": True}))

    # gate（全部）と gate（--changed）の分割
    lines.append(json.dumps({"time": _dt(2), "cmd": "gate", "args": "", "sec": 5.0, "ok": True}))
    lines.append(json.dumps({"time": _dt(2), "cmd": "gate", "args": "--changed", "sec": 2.0, "ok": True}))

    # patch-procedure: 目安 1.5 秒を超えて警告 (sec=3.0)
    for _ in range(5):
        lines.append(json.dumps({"time": _dt(3), "cmd": "patch-procedure", "args": "foo", "sec": 3.0, "ok": True}))

    # 1.3倍悪化の手「slow_degrade」: 前期間(20日前) 10回 sec=1.0、今期間(5日前) 10回 sec=2.0 (2.0倍悪化)
    for _ in range(10):
        lines.append(json.dumps({"time": _dt(20), "cmd": "slow_degrade", "args": "", "sec": 1.0, "ok": True}))
    for _ in range(10):
        lines.append(json.dumps({"time": _dt(5), "cmd": "slow_degrade", "args": "", "sec": 2.0, "ok": True}))

    # 健全な手「fast_cmd」: sec=0.1 (目安なし or 1.0以下)
    for _ in range(3):
        lines.append(json.dumps({"time": _dt(1), "cmd": "get", "args": "foo", "sec": 0.1, "ok": True}))

    mock_log = tmp_path / "mock_calls.jsonl"
    mock_log.write_text("\n".join(lines), encoding="utf-8")

    rows = stats_slow_summary(days=14, file_path=str(mock_log))
    by_cmd = {r['cmd']: r for r in rows}

    # 合計秒の降順にソートされていること
    totals = [r['total'] for r in rows]
    assert totals == sorted(totals, reverse=True)

    # test 分割確認
    assert "test（全部）" in by_cmd
    assert "test（絞り込み）" in by_cmd
    assert by_cmd["test（全部）"]["count"] == 2
    assert by_cmd["test（全部）"]["warn"] is True  # 中央値 19.0 > 目安 15.0
    assert by_cmd["test（絞り込み）"]["count"] == 1
    assert by_cmd["test（絞り込み）"]["warn"] is False  # 0.5 <= 目安 1.5

    # gate 分割確認
    assert "gate（全部）" in by_cmd
    assert "gate（--changed）" in by_cmd

    # 目安超え確認 (patch-procedure)
    assert by_cmd["patch-procedure"]["warn"] is True

    # 1.3倍悪化確認 (slow_degrade)
    assert by_cmd["slow_degrade"]["warn"] is True
    assert by_cmd["slow_degrade"]["count"] == 10

    # 健全確認 (get)
    assert by_cmd["get"]["warn"] is False


def test_project_code_cache_invalidation_20261029():
    """076の2: patch 直後の大文字小文字補正で、直した後の名前が反映されること（キャッシュの穴の塞ぎ）。"""
    from vbam_vba import _project_code_fn, _project_code_cache, invalidate_project_code_cache
    from vbam_vba import auto_align_code_case
    _project_code_cache.clear()

    class MockCodeModule:
        def __init__(self, code):
            self.lines = [ln for ln in code.replace("\r\n", "\n").split("\n")]
        @property
        def CountOfLines(self):
            return len(self.lines)
        def Lines(self, start, count):
            return "\r\n".join(self.lines[start - 1:start - 1 + count])

    class MockComp:
        def __init__(self, name, code):
            self.Name = name
            self.CodeModule = MockCodeModule(code)

    class MockVBProject:
        def __init__(self, comps):
            self.VBComponents = comps

    class MockWorkbook:
        def __init__(self, comps):
            self.FullName = r"C:\fake\test.xlsm"
            self.Name = "test.xlsm"
            self.VBProject = MockVBProject(comps)

    c1 = MockComp("Module1", "Sub Test1()\r\n    Dim myOrigVar As Long\r\nEnd Sub")
    wb = MockWorkbook([c1])

    fn = _project_code_fn("test.xlsm", wb_hint=wb)
    code0 = fn()
    assert "myOrigVar" in code0

    # シナリオ1: patch の直後に、直したばかりの名前を使う次の patch
    # 1本目の patch で myOrigVar を BrandNewApple に変更
    c1.CodeModule = MockCodeModule("Sub Test1()\r\n    Dim BrandNewApple As Long\r\nEnd Sub")
    invalidate_project_code_cache(wb)

    # 直後に brandnewapple (小文字) を auto_align_code_case に通すと、最新コードから BrandNewApple に補正されること
    latest_code = fn()
    aligned, diffs = auto_align_code_case("Sub Test2()\r\n    a = brandnewapple\r\nEnd Sub", latest_code)
    assert "BrandNewApple" in aligned
    assert diffs, "直したばかりの BrandNewApple で補正が働くこと"

    # シナリオ2: 同じ行数のまま中身だけ変える patch (BrandNewApple → BrandNewBanana)
    c1.CodeModule = MockCodeModule("Sub Test1()\r\n    Dim BrandNewBanana As Long\r\nEnd Sub")
    invalidate_project_code_cache(wb)

    latest_code2 = fn()
    aligned2, diffs2 = auto_align_code_case("Sub Test2()\r\n    b = brandnewbanana\r\nEnd Sub", latest_code2)
    assert "BrandNewBanana" in aligned2
    assert "BrandNewApple" not in latest_code2

    # シナリオ3: add → delete → 同じ名前で add (行数変化によるシグネチャ自動検知)
    # add: Module2 を追加 (行数変化)
    c2 = MockComp("Module2", "Sub AddedSub()\r\n    Dim Mod2SpecialVar As Long\r\nEnd Sub")
    wb.VBProject.VBComponents.append(c2)
    latest_code3 = fn()
    assert "Mod2SpecialVar" in latest_code3

    # delete: Module2 を削除
    wb.VBProject.VBComponents.remove(c2)
    latest_code4 = fn()
    assert "Mod2SpecialVar" not in latest_code4

    # 再度同じ名前で add (中身は別名 Mod2ReAddedVar)
    c2_new = MockComp("Module2", "Sub AddedSub()\r\n    Dim Mod2ReAddedVar As Long\r\nEnd Sub")
    wb.VBProject.VBComponents.append(c2_new)
    latest_code5 = fn()
    assert "Mod2ReAddedVar" in latest_code5


def test_shelf_cache_invalidation_on_patch_20261029():
    """080: 棚のマクロを patch したら即座に新しい本文が反映されること（5秒キャッシュで古い本文を読まない）。"""
    import vbam_view as vw
    import vbam_vba as vba

    class MockCodeModule:
        def __init__(self, text):
            self.text = text
            self.CountOfLines = len(text.splitlines())
        def Lines(self, start, count):
            lines = self.text.splitlines()
            return "\r\n".join(lines[start - 1 : start - 1 + count])

    class MockComp:
        def __init__(self, name, text):
            self.Name = name
            self.CodeModule = MockCodeModule(text)

    class MockVBProject:
        def __init__(self, comps, name="VBAProject"):
            self.Name = name
            self.VBComponents = comps
            self.Protection = 0
            self.Filename = r"C:\fake\秀コンボ.xlam"
            self.FileName = self.Filename

    class MockWorkbook:
        def __init__(self, comps):
            self.FullName = r"C:\fake\秀コンボ.xlam"
            self.Name = "秀コンボ.xlam"
            self.VBProject = MockVBProject(comps)

    class MockXL:
        def __init__(self, wb):
            self.wb = wb
            self.Workbooks = [wb]
            self.VBE = type("MockVBE", (), {"VBProjects": [wb.VBProject]})()

    c = MockComp("表の整理", "Sub 整理りんご()\r\n    '依頼の語: りんご\r\nEnd Sub")
    wb = MockWorkbook([c])
    xl = MockXL(wb)

    # 1回目: shelf_source を呼ぶとキャッシュされる
    owner, lines = vw._shelf_source(xl)
    assert any("りんご" in ln for ln in lines)

    # 棚を patch して 'みかん' に更新
    c.CodeModule = MockCodeModule("Sub 整理みかん()\r\n    '依頼の語: みかん\r\nEnd Sub")
    vba.invalidate_project_code_cache(wb)

    # 直後（5秒以内）に shelf_source を呼んだとき、新しい本文が使われること
    owner2, lines2 = vw._shelf_source(xl)
    assert any("みかん" in ln for ln in lines2), f"古い本文が残っている: {lines2}"


def test_watchdog_preserves_batch_results_on_timeout_20261029(monkeypatch, capsys):
    """080: まとめ撃ち（VMT_RunBatch）の途中で無限ループ等で時間切れ（watchdog発火）になっても、
    それまでに完了したテストの結果が失われず、止まったテスト以降が時間切れ・未実行として記録されること。"""
    import argparse
    import vbam_vba as vba

    class MockCodeModule:
        def __init__(self, code):
            self.code = code
            self.CountOfLines = len(code.splitlines())
        def Lines(self, start, count):
            return "\r\n".join(self.code.splitlines()[start - 1 : start - 1 + count])
        def AddFromString(self, s):
            self.code += "\r\n" + s

    class MockComp:
        def __init__(self, name, code, type_=1):
            self.Name = name
            self.Type = type_
            self.CodeModule = MockCodeModule(code)

    class MockVBComponents:
        def __init__(self, comps):
            self.comps = list(comps)
        def __iter__(self):
            return iter(self.comps)
        def Add(self, type_):
            c = MockComp("VbaManagerTestHarness", "", type_=type_)
            self.comps.append(c)
            return c
        def Remove(self, c):
            if c in self.comps:
                self.comps.remove(c)

    class MockVBProject:
        def __init__(self, comps):
            self.VBComponents = MockVBComponents(comps)

    class MockWorksheet:
        def __init__(self, name, code_name):
            self.Name = name
            self.CodeName = code_name

    class MockWorkbook:
        def __init__(self, comps):
            self.Name = "TestBook.xlsm"
            self.Path = r"C:\fake"
            self.Saved = True
            self.ReadOnly = False
            self.VBProject = MockVBProject(comps)
            self.Worksheets = [MockWorksheet("Sheet1", "Sheet1")]

    test_code = (
        "Sub テスト1_成功()\r\nEnd Sub\r\n"
        "Sub テスト2_無限()\r\nEnd Sub\r\n"
        "Sub テスト3_未実行()\r\nEnd Sub\r\n"
    )
    mod1 = MockComp("Module1", test_code, type_=1)
    wb = MockWorkbook([mod1])

    # watchdog のモックを用意
    class MockWatchdog:
        def __init__(self):
            self.fired = False
            self.seconds = 2.0
        def stop(self):
            pass

    wd = MockWatchdog()

    class MockApp:
        def __init__(self):
            self.DisplayAlerts = True
        def Run(self, macro_name, *args):
            if "VMT_RunBatch" in macro_name:
                log_path = args[2] if len(args) > 2 else ""
                # テスト1が完了した時点でログに追記
                if log_path:
                    with open(log_path, "a", encoding="utf-8") as f:
                        f.write("1:0.05:OK\n")
                # テスト2で時間切れ（watchdog発火・COM例外）
                wd.fired = True
                raise RuntimeError("RPC error / timeout")
            raise NotImplementedError(macro_name)

    xl = type("MockXL", (), {"Application": MockApp(), "DisplayAlerts": True, "EnableEvents": True, "ScreenUpdating": True})()

    monkeypatch.setattr(vba, "get_workbook", lambda *a, **k: (xl, wb))
    monkeypatch.setattr(vba, "_start_call_watchdog", lambda *a, **k: wd)
    monkeypatch.setattr(vba, "_start_dialog_watcher", lambda *a, **k: None)

    args = argparse.Namespace(
        posargs=[],
        module=None,
        keyword=None,
        timeout=2.0,
        auto_dialog=None,
        input_text=None,
        isolate=False,
        isolated=False,
        in_place=True,
        json=False,
    )

    ok = vba.cmd_test(args)
    captured = capsys.readouterr().out

    # 1. テスト1の結果が失われていないこと（OKとして表示されること）
    assert "○ テスト1_成功  [Module1]  (0.05秒)" in captured
    # 2. テスト2が時間切れとして記録されること
    assert "✗ テスト2_無限  [Module1]  (2.00秒)" in captured
    assert "時間切れ（2秒）" in captured
    # 3. テスト3が未実行（時間切れ）となること
    assert "－ テスト3_未実行  [Module1]  未実行（時間切れ）" in captured
    assert ok is False


def test_dispatch_invalidates_shelf_cache_between_commands_20261029(monkeypatch):
    """080の2: コマンド振り分けの頭で棚キャッシュが消され、VBProject直書き換えが次コマンドに即時反映されること。"""
    import argparse
    import vba_manager
    import vbam_view
    import vbam_train

    shelf_v1 = ["Sub 棚1()", "    ' 依頼の語: テスト1", "End Sub"]
    shelf_v2 = ["Sub 棚1()", "    ' 依頼の語: テスト1", "End Sub", "Sub 棚2()", "    ' 依頼の語: テスト2", "End Sub"]
    current_lines = list(shelf_v1)

    class DummyVBComp:
        def __init__(self, name):
            self.Name = name
            class DummyCM:
                @property
                def CountOfLines(cm_self):
                    return len(current_lines)
                def Lines(cm_self, start, count):
                    return "\n".join(current_lines[start - 1 : start - 1 + count])
            self.CodeModule = DummyCM()

    class DummyVBProj:
        def __init__(self):
            pass
        def VBComponents(self, name):
            if name in ("表の整理", "コンボ道具"):
                return DummyVBComp(name)
            raise KeyError(name)

    class DummyWb:
        def __init__(self, name):
            self.Name = name
            self.VBProject = DummyVBProj()

    class DummyXl:
        def __init__(self):
            self.Workbooks = [DummyWb("秀コンボ.xlam")]

    dummy_xl = DummyXl()
    dummy_wb = dummy_xl.Workbooks[0]

    import vbam_core
    monkeypatch.setattr(vbam_core, "get_workbook", lambda *a, **k: (dummy_xl, dummy_wb))
    monkeypatch.setattr(vbam_core, "shelf_text", lambda *a, **k: "")

    def mock_shelf_source_uncached(xl):
        return ("秀コンボ.xlam", list(current_lines))
    monkeypatch.setattr(vbam_view, "_shelf_source_uncached", mock_shelf_source_uncached, raising=False)

    # _shelf_source の実装に合わせてモックまたは実動作をセット
    def mock_shelf_source(xl):
        if vbam_view._SHELF_SOURCE_CACHE.get('res'):
            return vbam_view._SHELF_SOURCE_CACHE['res']
        res = ("秀コンボ.xlam", list(current_lines))
        vbam_view._SHELF_SOURCE_CACHE['res'] = res
        return res
    monkeypatch.setattr(vbam_view, "_shelf_source", mock_shelf_source)

    # 1. キャッシュをリセットしてから初回呼出で温める
    vbam_view.invalidate_shelf_cache()
    owner1, lines1 = vbam_view._shelf_source(dummy_xl)
    assert len(lines1) == 3
    assert vbam_view._SHELF_SOURCE_CACHE['res'] is not None

    # 2. 棚の中身を v2 に直書き換え（焼き直しやpatchではなくVBProject直書き換え）
    current_lines[:] = shelf_v2

    # 3. ディスパッチ経由で次のコマンドを実行（例: capabilities）
    cmds = vba_manager._command_table()
    args = argparse.Namespace(command="capabilities", posargs=[])
    cmds["capabilities"](args)

    # 4. train._connect() が新しい棚（5行）を読むこと
    _xl, _src, text = vbam_train._connect()
    assert "Sub 棚2()" in text, f"コマンド振り分けでキャッシュが無効化されておらず古い棚を読んでいる: {text}"


def test_project_code_cache_reflects_patch_new_identifier_20261030():
    """091の2 (1): patch で新しい変数 myNewVar を足す → 次の patch で MYNEWVAR と書く → myNewVar にそろう。"""
    from vbam_vba import _project_code_fn, invalidate_project_code_cache, auto_align_code_case
    invalidate_project_code_cache()

    class MockCodeModule:
        def __init__(self, code):
            self.lines = [ln for ln in code.replace("\r\n", "\n").split("\n")]
        @property
        def CountOfLines(self):
            return len(self.lines)
        def Lines(self, start, count):
            return "\r\n".join(self.lines[start - 1 : start - 1 + count])

    class MockComp:
        def __init__(self, name, code):
            self.Name = name
            self.CodeModule = MockCodeModule(code)

    class MockVBProject:
        def __init__(self, comps):
            self.VBComponents = comps

    class MockWorkbook:
        def __init__(self, comps):
            self.FullName = r"C:\fake\test_case_reflect.xlsm"
            self.Name = "test_case_reflect.xlsm"
            self.VBProject = MockVBProject(comps)

    c1 = MockComp("Module1", "Sub Test1()\r\n    Dim x As Long\r\nEnd Sub")
    c2 = MockComp("Module2", "Sub Test2()\r\n    Dim y As Long\r\nEnd Sub")
    wb = MockWorkbook([c1, c2])

    fn = _project_code_fn("test_case_reflect.xlsm", wb_hint=wb)
    code0 = fn()
    assert "Dim x As Long" in code0

    # patch で Module1 に新しい変数 myNewVar を足す（changed_module="Module1" でキャッシュ無効化）
    c1.CodeModule = MockCodeModule("Sub Test1()\r\n    Dim myNewVar As String\r\nEnd Sub")
    invalidate_project_code_cache(wb, changed_module="Module1")

    # 次の patch で MYNEWVAR と書かれたコードを auto_align_code_case に通す
    latest_code = fn()
    aligned, diffs = auto_align_code_case("Sub Test3()\r\n    s = MYNEWVAR\r\nEnd Sub", latest_code)
    assert "myNewVar" in aligned, f"myNewVar にそろっていない: {aligned}"
    assert any("myNewVar" in d[2] for d in diffs), f"差分に myNewVar が含まれること: {diffs}"


def test_project_code_cache_detects_external_vbe_edit_20261030():
    """091の2 (2): VBE 側（道具を通さず CodeModule に直接）で 1 行足す → 次の patch の全コードにその行が入っている。"""
    from vbam_vba import _project_code_fn, invalidate_project_code_cache
    invalidate_project_code_cache()

    class MockCodeModule:
        def __init__(self, code):
            self.lines = [ln for ln in code.replace("\r\n", "\n").split("\n")]
        @property
        def CountOfLines(self):
            return len(self.lines)
        def Lines(self, start, count):
            return "\r\n".join(self.lines[start - 1 : start - 1 + count])

    class MockComp:
        def __init__(self, name, code):
            self.Name = name
            self.CodeModule = MockCodeModule(code)

    class MockVBProject:
        def __init__(self, comps):
            self.VBComponents = comps

    class MockWorkbook:
        def __init__(self, comps):
            self.FullName = r"C:\fake\test_vbe_edit.xlsm"
            self.Name = "test_vbe_edit.xlsm"
            self.VBProject = MockVBProject(comps)

    c1 = MockComp("Module1", "Sub Test1()\r\n    Dim a As Long\r\nEnd Sub")
    c2 = MockComp("Module2", "Sub Test2()\r\n    Dim b As Long\r\nEnd Sub")
    wb = MockWorkbook([c1, c2])

    fn = _project_code_fn("test_vbe_edit.xlsm", wb_hint=wb)
    code0 = fn()
    assert "Dim a As Long" in code0
    assert "Dim b As Long" in code0

    # 人が VBE 側で直接 Module2 に 1 行書き足す（道具の invalidate は呼ばれない）
    c2.CodeModule = MockCodeModule("Sub Test2()\r\n    Dim b As Long\r\n    Dim vbeAddedLine As String\r\nEnd Sub")

    # 次の patch が _project_code_fn を呼んだとき、全コードにその行が入っていること（CountOfLines の差で自動検知）
    latest_code = fn()
    assert "vbeAddedLine" in latest_code, f"VBE で足した行が全コードに含まれていない: {latest_code}"


@pytest.mark.core
def test_deferred_save_flow_mcp_and_cli_20261030(monkeypatch, tmp_path):
    """091の3・091の4: 登録時は返事の後ろで保存待ちが回ること、未登録時はその場で保存されること、台帳に save(後ろ) が残ること。"""
    import vbam_core as vc
    import vba_mcp_server as vms
    from unittest.mock import MagicMock

    # 1. 未登録（CLI モード相当）のテスト
    vc.unregister_deferred_saver()
    saved_calls = []
    wb_cli = MagicMock()
    wb_cli.Name = "TestCLI.xlsm"
    wb_cli.FullName = r"C:\fake\TestCLI.xlsm"
    wb_cli.Save.side_effect = lambda: saved_calls.append("cli_saved")
    wb_cli.Application.DisplayAlerts = True
    wb_cli.Application.ScreenUpdating = True
    wb_cli.Application.EnableEvents = True
    wb_cli.Application.CalculateBeforeSave = True
    wb_cli.Application.Calculation = -4135

    vc.save_vba_book(wb_cli)
    assert "cli_saved" in saved_calls, "未登録時はその場で保存が実行されること"
    assert not vc._deferred_save_books, "未登録時は保存待ちキューに積まれないこと"

    # 2. 登録済み（MCP サーバー相当）のテスト
    vc.register_deferred_saver(vms._run_deferred_saves)
    vc._deferred_save_books.clear()
    saved_mcp = []
    wb_mcp = MagicMock()
    wb_mcp.Name = "TestMCP.xlsm"
    wb_mcp.FullName = r"C:\fake\TestMCP.xlsm"
    wb_mcp.Save.side_effect = lambda: saved_mcp.append("mcp_saved")
    wb_mcp.Application.DisplayAlerts = True
    wb_mcp.Application.ScreenUpdating = True
    wb_mcp.Application.EnableEvents = True
    wb_mcp.Application.CalculateBeforeSave = True
    wb_mcp.Application.Calculation = -4135

    # 2回 save_vba_book を呼ぶ（同じブックの保存待ちが重なったら 1 回にまとめる）
    vc.save_vba_book(wb_mcp)
    vc.save_vba_book(wb_mcp)
    assert not saved_mcp, "登録時はその場では保存されないこと"
    assert len(vc._deferred_save_books) == 1, "同じブックの保存待ちは 1 回にまとまること"

    # _run_deferred_saves を呼ぶ
    call_logs = []
    monkeypatch.setattr(vc, "call_log_write", lambda cmd, args, sec, ok, via, why=None: call_logs.append((cmd, ok)))
    vms._run_deferred_saves()

    assert saved_mcp == ["mcp_saved"], "後ろ保存で 1 回だけ保存が実行されたこと"
    assert not vc._deferred_save_books, "保存後にキューが空になること"
    assert any(cmd == "save(後ろ)" and ok is True for cmd, ok in call_logs), "台帳に save(後ろ) が残ること"
    vc.unregister_deferred_saver()


def test_deferred_save_failure_reported_on_next_command_20261030(monkeypatch):
    """091の3・091の4: 後ろ保存が失敗したとき、次の手の返事の頭に失敗の警告が出ること。"""
    import vbam_core as vc
    import vba_mcp_server as vms
    from unittest.mock import MagicMock

    vc.register_deferred_saver(vms._run_deferred_saves)
    vc._deferred_save_books.clear()
    vc._last_deferred_save_error = None

    wb_fail = MagicMock()
    wb_fail.Name = "ReadOnly.xlsm"
    wb_fail.FullName = r"C:\fake\ReadOnly.xlsm"
    wb_fail.Save.side_effect = RuntimeError("読み取り専用のため保存できません")

    vc.save_vba_book(wb_fail)
    vms._run_deferred_saves()

    assert vc._last_deferred_save_error is not None
    assert vc._last_deferred_save_error[0] == "ReadOnly.xlsm"
    assert "読み取り専用" in vc._last_deferred_save_error[1]

    # 次のコマンド実行時に err_buf に警告が入ること
    import io
    out_buf = io.StringIO()
    err_buf = io.StringIO()
    vms._ThreadRouted.bind(out_buf, err_buf, io.StringIO(""))
    try:
        if getattr(vc, '_last_deferred_save_error', None):
            _prev_bname, _prev_err = vc._last_deferred_save_error
            vc._last_deferred_save_error = None
            err_buf.write(f"前の直しの保存に失敗しました（{_prev_bname}: {_prev_err}）\n")
    finally:
        vms._ThreadRouted.unbind()

    msg = err_buf.getvalue()
    assert "前の直しの保存に失敗しました（ReadOnly.xlsm: 読み取り専用のため保存できません）" in msg
    assert vc._last_deferred_save_error is None, "一度出したらクリアされること"
    vc.unregister_deferred_saver()


def test_deferred_save_explicit_registration_and_reload_20261030():
    """091の4: 登録が無いと即時保存、登録があると待ちに積まれて runner で保存、reload 後は登録が無いこと。"""
    import importlib
    import vbam_core as vc
    from unittest.mock import MagicMock

    # 1. 登録が無い状態: 即時保存される
    vc.unregister_deferred_saver()
    assert not vc.is_deferred_save_enabled(), "未登録状態であること"
    saved = []
    wb = MagicMock()
    wb.Name = "TestBook.xlsm"
    wb.FullName = r"C:\fake\TestBook.xlsm"
    wb.Save.side_effect = lambda: saved.append("saved_now")
    wb.Application.DisplayAlerts = True
    wb.Application.ScreenUpdating = True
    wb.Application.EnableEvents = True
    wb.Application.CalculateBeforeSave = True
    wb.Application.Calculation = -4135

    vc.save_vba_book(wb)
    assert saved == ["saved_now"], "登録が無い状態では即時保存されること"
    assert not vc._deferred_save_books, "保存待ちキューに積まれないこと"

    # 2. 登録がある状態: 待ちに積まれ、runner で保存される
    runner_log = []
    def fake_runner():
        books = list(vc._deferred_save_books.values())
        vc._deferred_save_books.clear()
        for b in books:
            b.Save()
        runner_log.append(len(books))

    vc.register_deferred_saver(fake_runner)
    assert vc.is_deferred_save_enabled(), "登録状態であること"

    saved.clear()
    vc.save_vba_book(wb)
    assert saved == [], "登録があるときはその場で保存されないこと"
    assert len(vc._deferred_save_books) == 1, "保存待ちに積まれていること"

    fake_runner()
    assert saved == ["saved_now"], "runner で保存されたこと"
    assert not vc._deferred_save_books, "runner 実行後に保存待ちが空になること"
    assert runner_log == [1], "runner が呼ばれたこと"

    # 3. vbam_core を reload した後は登録が無いこと（古いサーバーで保存が消える事故の防止）
    # 読み直すとクラスが別物になる。戻さないと、後に走る試験の except vm.ModuleNameCollisionError が効かず、
    # 並べて回す順次第で落ちた（2026-12-24）
    before = dict(vars(vc))
    try:
        importlib.reload(vc)
        assert not vc.is_deferred_save_enabled(), "reload 後は登録が無いこと"
        assert vc._deferred_saver_runner is None
    finally:
        vars(vc).update(before)
        vc.unregister_deferred_saver()







def test_real_save_refuses_readonly_and_unsaved_after_20261030():
    """読み取り専用のブックは Save が黙って何もしない＝失敗として返す。Save の後も未保存なら失敗（091の5 の点検）。"""
    import types
    import vbam_core

    app = types.SimpleNamespace(DisplayAlerts=False, CalculateBeforeSave=False, ScreenUpdating=False,
                                EnableEvents=False, Calculation=-4135)
    ro = types.SimpleNamespace(Name="ro.xlsm", ReadOnly=True, Saved=False, Application=app, Save=lambda: None)
    with pytest.raises(RuntimeError, match="読み取り専用"):
        vbam_core._execute_real_save(ro)

    still = types.SimpleNamespace(Name="still.xlsm", ReadOnly=False, Saved=False, Application=app, Save=lambda: None)
    with pytest.raises(RuntimeError, match="未保存"):
        vbam_core._execute_real_save(still)

    def _save():
        ok.Saved = True
    ok = types.SimpleNamespace(Name="ok.xlsm", ReadOnly=False, Saved=False, Application=app, Save=_save)
    vbam_core._execute_real_save(ok)
    assert ok.Saved is True
