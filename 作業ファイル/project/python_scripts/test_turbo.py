"""test_turbo.py - VBA ターボ・エンジン（vbam_turbo_wv2.py / vbam_turbo.py）単体テスト"""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import vbam_turbo_wv2 as wv2
import vbam_turbo as tb


def test_runtime_is_pure_webview2_with_dpi_and_textscale_fix():
    """TurboWV2 ランタイムはクリップボード・一時ファイル・待ち表示を一切含まず、DPI/TextScaleFactor 補正と完全解放を持つ"""
    src = wv2.turbo_runtime_source()
    assert 'OpenClipboard' not in src
    assert 'GetClipboardData' not in src
    assert 'msedge.exe' not in src
    assert 'Excel に頼んでいます' not in src
    assert 'Public Function フォームを実行(' in src
    assert 'Public Function JSを実行(' in src
    assert 'Public Sub 窓の大きさを変える(' in src
    assert 'Public Sub 完全に片付ける()' in src
    assert 'TextScaleFactor' in src
    assert 'TB_VT_CTRL_PUT_ZOOM' in src
    assert 'TB_WS_DIALOG' in src and 'TB_WS_EX_DIALOG' in src
    assert 'GlobalFree' in src and 'DestroyWindow' in src
    assert 'about:blank' in src
    assert wv2.turbo_runtime_version(src) == wv2.TURBO_RUNTIME_VERSION


def test_converter_unifies_buttons_and_closes_only_on_unload_or_hide():
    """全ボタンは type=button で統一し、Unload Me / Me.Hide の実行時だけ TB_閉じる = True"""
    info = {'caption': 'テスト', 'inside_width': 300, 'inside_height': 200, 'width': 310, 'height': 225, 'back_color': '#bfcddb'}
    ctls = [
        {'name': 'btnStay', 'type': 'CommandButton', 'caption': 'タブ色', 'left': 10, 'top': 10, 'width': 60, 'height': 24},
        {'name': 'btnOk', 'type': 'CommandButton', 'caption': '確定', 'left': 80, 'top': 10, 'width': 60, 'height': 24, 'default': True},
        {'name': 'btnCancel', 'type': 'CommandButton', 'caption': '終了', 'left': 150, 'top': 10, 'width': 60, 'height': 24, 'cancel': True},
        {'name': 'mp1', 'type': 'MultiPage', 'style': 2, 'left': 10, 'top': 38, 'width': 220, 'height': 125,
         'pages': [{'name': 'Page1', 'caption': '表示'}, {'name': 'Page2', 'caption': '全シート'}]},
        {'name': 'lst', 'type': 'ListBox', 'parent': 'Page1', 'left': 2, 'top': 2, 'width': 210, 'height': 118, 'column_widths': '120 pt;56 pt'},
        {'name': 'txt', 'type': 'TextBox', 'left': 10, 'top': 170, 'width': 200, 'height': 22},
    ]
    code = '''Option Explicit
Private Sub UserForm_Initialize()
    Me.lst.Clear
    Me.lst.AddItem "項目1"
    Me.lst.List(0) = "項目1改"
    Me.lst.List(0, 1) = "表示"
    Me.lst.ListIndex = 0
End Sub
Private Sub btnStay_Click()
    Me.btnStay.Caption = "タブ橙"
    Me.btnStay.BackColor = RGB(237, 125, 49)
End Sub
Private Sub btnOk_Click()
    If Me.txt.Value = "" Then Exit Sub
    Unload Me
End Sub
Private Sub btnCancel_Click()
    Me.Hide
End Sub
Private Sub lst_Click()
    Me.txt.Value = Me.lst.Text
End Sub
Private Sub lst_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyDown Then Me.lst.ListIndex = 0: KeyCode = 0
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module(
        'TB_テスト', 'テストをターボで開く', 'テストのターボ窓口', 'test_turbo.html', 'テスト', info, ctls, code
    )
    html, w, h = tb.build_turbo_html('テスト', info, ctls_out, meta)

    assert w == 400 and h == 267
    assert '#bfcddb' in html
    assert 'type="submit"' not in html
    assert 'Excel に頼んでいます' not in html
    assert 'requestAnimationFrame' not in html
    assert 'scrollIntoView' not in html
    assert 'overflow: clip' in html
    # MultiPage Style=2 (fmTabStyleNone) ではタブ帯を描画しない
    assert 'tb-mp notabs' in html
    assert '<div class="tb-mp-tabs">' not in html
    assert 'data-colwidths="160,75"' in html
    assert 'data-click="btnStay_Click"' in html
    assert 'data-click="btnOk_Click"' in html
    assert 'data-keydown="40"' in html

    assert vba.count('TB_閉じる = True') == 2
    assert 'TB_選択設定 "lst", lst_選び,' in vba
    assert 'TB_列を置く lst_並び, 0, 1, "表示"' in vba
    assert 'TB_性質書く "btnStay.BackColor", TB_色文字(RGB(237, 125, 49))' in vba
    assert 'MSForms' not in vba
    assert 'If TB_閉じる Then' in vba and 'TB_差分("__close") = "1"' in vba


def test_multiline_strings_aliases_msforms_consts_and_form_resize():
    """複数行初期値・コントロール変数エイリアス(Set btn=Me.Controls(...))・fm定数・Me.Height代入・引数特殊化が全て変換される"""
    info = {'caption': 'カレンダ', 'inside_width': 250, 'inside_height': 295, 'width': 261, 'height': 323.5}
    ctls = [
        {'name': 'txtHoliday', 'type': 'TextBox', 'multiline': True, 'left': 0, 'top': 0, 'width': 50, 'height': 50,
         'value': '2021-09-23 秋分の日\r\n2021-11-03 文化の日'},
        {'name': 'btnDate1', 'type': 'CommandButton', 'caption': '1', 'left': 10, 'top': 60, 'width': 28, 'height': 24},
        {'name': 'cmbPrompt', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 90, 'width': 150, 'height': 20},
        {'name': 'lstA', 'type': 'ListBox', 'left': 10, 'top': 120, 'width': 100, 'height': 60},
    ]
    code = '''
Private Sub UserForm_Initialize()
    Dim btn As MSForms.CommandButton
    Dim i As Long
    カレンダ.cmbPrompt.IMEMode = fmIMEModeOn
    For i = 1 To 1
        Set btn = Me.Controls("btnDate" & i)
        btn.Caption = Day(Date)
        btn.ForeColor = RGB(210, 0, 0)
    Next i
    Me.Height = Me.Height - Me.InsideHeight + 280
    補助選択 lstA, "A"
End Sub
Private Sub 補助選択(ByVal lb As MSForms.ListBox, ByVal s As String)
    lb.AddItem s
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_Cal', 'CalOpen', 'CalDisp', 'cal.html', 'カレンダ', info, ctls, code)
    html, _, _ = tb.build_turbo_html('カレンダ', info, ctls_out, meta)

    assert '"2021-09-23 秋分の日" & vbCrLf & "2021-11-03 文化の日"' in vba
    assert '\r\nOption Explicit\r\n' not in vba
    assert 'btn = CStr("btnDate" & i)' in vba
    assert 'TB_性質書く CStr(btn) & ".Caption"' in vba
    assert 'TB_性質書く CStr(btn) & ".ForeColor", TB_色文字(RGB(210, 0, 0))' in vba
    assert 'fmIMEModeOn' not in vba
    assert 'TB_IME文字(1)' in vba
    assert 'TB_窓高設定 ' in vba
    assert '補助選択_lstA "A"' in vba
    assert 'Private Sub 補助選択_lstA(' in vba
    assert 'class="tb-ctl tb-cmb-edit"' in html


def test_colon_line_omitted_stmt_does_not_swallow_following_and_passwordchar():
    """:区切りの途中が省略コメントになっても後続文を飲み込まず、PasswordChar代入も安全に省略される"""
    info = {'caption': 'P', 'inside_width': 200, 'inside_height': 150}
    ctls = [
        {'name': 'lstItems', 'type': 'ListBox', 'left': 10, 'top': 10, 'width': 100, 'height': 80},
        {'name': 'txtPass', 'type': 'TextBox', 'left': 10, 'top': 100, 'width': 100, 'height': 20, 'password_char': '*'},
    ]
    code = '''
Private Sub UserForm_Initialize()
    mIsUpdating = True: lstItems.IntegralHeight = False: lstItems.Height = 184: lstItems.IntegralHeight = True
    txtPass.PasswordChar = "*"
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_P', 'POpen', 'PDisp', 'p.html', 'P', info, ctls, code)
    html, _, _ = tb.build_turbo_html('P', info, ctls_out, meta)
    assert 'mIsUpdating = True: TB_性質書く "lstItems.Height", CStr(184)' in vba
    assert "' [Turbo省略] lstItems.IntegralHeight" not in vba
    assert "' [Turbo省略] txtPass.PasswordChar" in vba
    assert 'type="password"' in html


def test_right_click_mouseup_dropbutton_dblclick_and_immediate_unload():
    """右クリック(MouseUp Button=2)・DropButtonClick・CommandButton DblClick・Unload Me即閉じが正しく変換される"""
    info = {'caption': 'M', 'inside_width': 300, 'inside_height': 200}
    ctls = [
        {'name': 'lstItems', 'type': 'ListBox', 'left': 10, 'top': 10, 'width': 200, 'height': 120},
        {'name': 'cmbAI', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 140, 'width': 150, 'height': 22},
        {'name': 'btnEdit', 'type': 'CommandButton', 'caption': '編集', 'left': 220, 'top': 10, 'width': 60, 'height': 24},
    ]
    code = '''
Private Sub lstItems_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    If Button = 2 Then btnEdit_Click
End Sub
Private Sub cmbAI_DropButtonClick()
    cmbAI.AddItem "案1"
End Sub
Private Sub btnEdit_Click()
    Unload Me
    Application.VBE.MainWindow.Visible = True
End Sub
Private Sub btnEdit_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Unload Me
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_M', 'MOpen', 'MDisp', 'm.html', 'M', info, ctls, code)
    html, _, _ = tb.build_turbo_html('M', info, ctls_out, meta)
    assert 'data-rclick="lstItems_MouseUp"' in html
    assert 'data-drop="cmbAI_DropButtonClick"' in html
    assert 'data-dbl="btnEdit_DblClick"' in html
    assert 'Case "lstitems_mouseup"' in vba
    assert 'lstItems_MouseUp ボタン, シフト, X値, Y値' in vba
    assert 'TB_閉じる = True: If Not TB_初期化中 Then TurboWV2.窓を即隠す' in vba
    assert 'Public Sub 窓を即隠す()' in wv2.turbo_runtime_source()
    assert 'GetForegroundWindow' in wv2.turbo_runtime_source()
    assert 'SetCursor LoadCursorW(0, TB_IDC_ARROW)' in wv2.turbo_runtime_source()
    assert 'Private Type TB_窓枠' in wv2.turbo_runtime_source()
    assert 'EnableWindow' in wv2.turbo_runtime_source()


def test_runtime_vba_static_lint_no_shortcircuit_and_focus_order():
    """VBA 静的検査ゲート: 非短絡 And/Or での配列添字・SW_HIDE 前の親復帰順・1023B 行長を 0.4 秒で保証"""
    import re
    src = wv2.turbo_runtime_source()
    lines = src.splitlines()

    # 1) VBA の And/Or は短絡しないため、境界条件の右辺に配列アクセスを置く危険行を禁止
    bad_sc = []
    for idx, ln in enumerate(lines, 1):
        code = ln.split("'", 1)[0]
        if re.search(r'(?i)\b(親槽|槽)\s*(>=|<=|>|<|=|<>)\s*-?\d+\s+(And|Or)\b.*\bm枠\s*\(', code):
            bad_sc.append((idx, ln.strip()))
    assert not bad_sc, f'VBA 非短絡 And/Or で配列アクセスしている危険行を検出: {bad_sc}'

    # 2) ShowWindow(..., TB_SW_HIDE) は共通処理「窓を隠して親へ戻す」内だけに限定し、
    #    その中で必ず EnableWindow → SetForegroundWindow → ShowWindow(TB_SW_HIDE) の順であること
    hide_lines = [ln.strip() for ln in lines if 'TB_SW_HIDE' in ln.split("'", 1)[0] and 'Const ' not in ln]
    assert len(hide_lines) == 1, f'TB_SW_HIDE は窓を隠して親へ戻すの 1 箇所のみに統一すべき: {hide_lines}'
    m_fn = re.search(r'Private Sub 窓を隠して親へ戻す\b.*?^End Sub', src, flags=re.S | re.M)
    assert m_fn, '窓を隠して親へ戻す が見つかりません'
    body = m_fn.group(0)
    pos_en = body.find('EnableWindow')
    pos_fg = body.find('SetForegroundWindow')
    pos_hd = body.find('ShowWindow')
    assert 0 <= pos_en < pos_fg < pos_hd, 'Win32 鉄則違反: EnableWindow → SetForegroundWindow → ShowWindow の順である必要があります'

    # 3) 全行が VBE 物理行長上限 1023 バイト（cp932）以下であること
    over = [(i, len(ln.encode('cp932', errors='replace'))) for i, ln in enumerate(lines, 1)
            if len(ln.encode('cp932', errors='replace')) > 1023]
    assert not over, f'VBE 1023B 超の行を検出: {over}'


def test_turbo_test_script_parser_and_actions():
    """form-test 互換の turbo-test 台本 JSON パーサーが set/click/rclick/key/child/expect_* を正しく展開する"""
    target, actions, opts = tb._parse_turbo_test_script({
        'form': '統合マクロフォーム',
        'expect_vbe': False,
        'measure_reuse': False,
        'strict': True,
        'steps': [
            {'set': {'txtSearch': 'テスト'}},
            {'child': 'btnListMgr'},
            {'child': {'open': 'btnAIMenuMgr', 'close': 'btnClose'}},
            {'rclick': 'lstItems:1'},
            {'key': 'lstItems:40'},
            {'expect_state': {'txtSearch': 'テスト'}},
            {'expect_rows': 3},
            {'expect_msg': '完了'},
            {'click': 'btnClose'},
            {'close': '統合マクロフォーム'},
        ],
    })
    assert target == '統合マクロフォーム'
    assert actions == [
        ('set', 'txtSearch=テスト'),
        ('child', 'btnListMgr'),
        ('child', 'btnAIMenuMgr:btnClose'),
        ('rclick', 'lstItems:1'),
        ('key', 'lstItems:40'),
        ('expect_state', {'txtSearch': 'テスト'}),
        ('expect_rows', 3),
        ('expect_msg', '完了'),
        ('click', 'btnClose'),
        ('close', '統合マクロフォーム'),
    ]
    assert opts == {'keep': False, 'expect_vbe': False, 'measure_reuse': False, 'out_png': None, 'strict': True}


def test_listbox_with_keydown_still_moves_selection_on_arrows():
    """data-keydown を持つ ListBox でも、↑↓キー分岐のみを見て nav_only / custom_with_move を正しく判定する"""
    info = {'caption': 'L', 'inside_width': 200, 'inside_height': 150}
    ctls = [
        {'name': 'lstItems', 'type': 'ListBox', 'left': 10, 'top': 10, 'width': 180, 'height': 120},
    ]
    # 統合マクロフォーム型: ↑↓は KeyCode=0 だけ、Return/Left/Right は別分岐
    code_nav = '''
Private Sub lstItems_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyUp And lstItems.ListIndex = 0 Then
        KeyCode = 0
    ElseIf KeyCode = vbKeyDown And lstItems.ListIndex = lstItems.ListCount - 1 Then
        KeyCode = 0
    ElseIf KeyCode = vbKeyRight Then
        KeyCode = 0
        tabMain.Value = 1
    End If
End Sub
'''
    _, meta_nav, ctls_nav, _ = tb.build_turbo_module('TB_L1', 'L1Open', 'L1Disp', 'l1.html', 'L1', info, ctls, code_nav)
    html_nav, _, _ = tb.build_turbo_html('L1', info, ctls_nav, meta_nav)
    assert 'data-keydown-arrow="nav_only"' in html_nav
    assert "kind === 'ListBox' && (e.keyCode === 38 || e.keyCode === 40)" in html_nav
    assert "(want && !want.includes(e.keyCode)) ? 'nav_only'" in html_nav
    assert "selectListBox(el, nxt, arrowMode === 'nav_only')" in html_nav

    # ワークシート一覧型: Select Case の vbKeyDown/vbKeyUp 内で ListMove 等の独自処理呼び出し → 二重移動防止のため VBA 委譲
    code_helper = '''
Private Sub lstItems_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyDown
            ListMove 1
            KeyCode = 0
        Case vbKeyUp
            ListMove -1
            KeyCode = 0
    End Select
End Sub
'''
    _, meta_hl, ctls_hl, _ = tb.build_turbo_module('TB_L2', 'L2Open', 'L2Disp', 'l2.html', 'L2', info, ctls, code_helper)
    html_hl, _, _ = tb.build_turbo_html('L2', info, ctls_hl, meta_hl)
    assert 'data-keydown-arrow="custom_with_move"' in html_hl

    # 直接 ListIndex 代入型も custom_with_move
    code_cm = '''
Private Sub lstItems_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = vbKeyDown Then lstItems.ListIndex = 0
End Sub
'''
    _, meta_cm, ctls_cm, _ = tb.build_turbo_module('TB_L3', 'L3Open', 'L3Disp', 'l3.html', 'L3', info, ctls, code_cm)
    html_cm, _, _ = tb.build_turbo_html('L3', info, ctls_cm, meta_cm)
    assert 'data-keydown-arrow="custom_with_move"' in html_cm


def test_turbo_audit_and_lint_helpers():
    """__turboAudit() が form-lint 相当の項目を返し、Python 側ヘルパーがエラー/注意へ正しく分類する"""
    js = tb._turbo_js() if hasattr(tb, '_turbo_js') else tb._TURBO_JS
    for key in ('clipped', 'overlaps', 'text_clipped', 'low_contrast', 'has_cancel', 'dup_accel', 'btn_height_mismatch', 'focused'):
        assert key in js, f'__turboAudit に {key} がありません'

    errs, warns = tb._collect_turbo_lint_issues({
        'clipped': [{'name': 'btnX', 'rect': [0, 0, 500, 30]}],
        'scrollTop': 12,
        'overlaps': [{'a': 'lblA', 'b': 'txtA', 'ox': 8, 'oy': 10}],
        'text_clipped': [{'name': 'btnLong', 'text': 'とても長いボタン名', 'sw': 90, 'cw': 60, 'sh': 20, 'ch': 20}],
        'low_contrast': [{'name': 'lblFade', 'ratio': 2.5}],
        'has_cancel': False,
        'dup_accel': [{'key': 'A', 'names': ['btn1', 'btn2']}],
        'btn_height_mismatch': [{'heights': [24, 30], 'names': ['btn1', 'btn2']}],
    })
    assert len(errs) == 2
    assert len(warns) == 6
    assert tb._resolve_key_code('ArrowDown') == 40
    assert tb._resolve_key_code('Esc') == 27
    assert tb._resolve_key_code('40') == 40
    ok_s, mm = tb._check_turbo_expect_state({'txtA': 'abc', 'lst1': '2'}, {'txtA': 'abc', 'lst1': '2'})
    assert ok_s and not mm
    ok_f, mm_f = tb._check_turbo_expect_state({'txtA': 'xyz'}, {'txtA': 'abc'})
    assert not ok_f and len(mm_f) == 1


def test_bugfix_regressions_list_parens_cp932_bytes_hide_cancel_and_runtime():
    """修正済みバグの回帰テスト: 括弧付きList代入・cp932バイト長・Initialize即終了・Hide/Cancel区別・ランタイム解放とマルチモニタ"""
    # 1) sys 未import 解消
    assert hasattr(tb, 'sys')

    # 2) _vb_assign_lines が日本語長文でも全行 cp932 1023B 以下に収まること
    long_jp = 'あいうえおかきくけこ' * 60
    stmts = tb._vb_assign_lines('TB_性質("長いコントロール名テスト.Caption")', long_jp)
    assert all(len(s.encode('cp932', errors='replace')) <= 1023 for s in stmts)

    # 3) List(CLng(i), GetCol(a)) = x / Initialize 内 Unload / Me.Hide / QueryClose Cancel
    info = {'caption': '回帰', 'inside_width': 240, 'inside_height': 180}
    ctls = [
        {'name': 'lst', 'type': 'ListBox', 'left': 10, 'top': 10, 'width': 180, 'height': 100, 'enabled': False},
        {'name': 'btnHide', 'type': 'CommandButton', 'caption': '隠す', 'left': 10, 'top': 120, 'width': 60, 'height': 24},
    ]
    code = '''
Private Sub UserForm_Initialize()
    lst.List(CLng(0), GetCol(1)) = "A"
    lst.List(CLng(0)) = "B"
    Unload Me
End Sub
Private Sub UserForm_Activate()
    btnHide.Caption = "起動"
End Sub
Private Sub btnHide_Click()
    Me.Hide
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Cancel = 1
End Sub
Private Sub UserForm_Terminate()
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_R', 'ROpen', 'RDisp', 'r.html', 'R', info, ctls, code)
    html, _, _ = tb.build_turbo_html('R', info, ctls_out, meta)
    assert 'TB_列を置く lst_並び, CLng(0), GetCol(1), "A"' in vba
    assert 'TB_列を置く lst_並び, CLng(0), 0, "B"' in vba
    assert 'If TB_閉じる Then TB_初期化中 = False: Exit Sub' in vba
    assert 'TB_隠すのみ = True: TB_閉じる = True: If Not TB_初期化中 Then TurboWV2.窓を即隠す' in vba
    assert 'If 閉じ止め <> 0 Then TB_差分("__cancel_close") = "1"' in vba
    assert 'If Not TB_隠すのみ Then' in vba
    assert 'tabindex="-1"' in html and 'aria-disabled="true"' in html
    assert 'pendingChanges' in html and r"\x1e" in html

    # 4) ランタイム: イベント解除・マルチモニタ・NOTIFY_POS・2D配列・__cancel_close・タブ復元
    src = wv2.turbo_runtime_source()
    assert 'TB_VT_WV2_REM_MSG' in src and 'TB_VT_WV2_REM_CLOSE' in src
    assert 'MonitorFromWindow' in src and 'GetMonitorInfoW' in src
    assert 'If 引1 <> 1 And m枠(槽).操作 <> 0 Then' in src
    assert '__cancel_close' in src
    assert 'Chr$(30)' in src
    assert 'LBound(配列, 2)' in src


def test_colon_inline_if_object_param_and_with_child_form():
    """コロン連結の途中の単一行If・ByVal lb As Object特殊化・With Me / With 子フォーム展開を検証"""
    info = {'caption': '親', 'inside_width': 260, 'inside_height': 180}
    ctls = [
        {'name': 'txtNew', 'type': 'TextBox', 'left': 10, 'top': 10, 'width': 150, 'height': 22},
        {'name': 'lstMain', 'type': 'ListBox', 'left': 10, 'top': 40, 'width': 150, 'height': 100},
    ]
    child_forms = {
        '名前入力フォーム': {
            'name': '名前入力フォーム',
            'module': 'TB_名前入力フォーム',
            'macro': '名前入力フォームをターボで開く',
            'pubs': {'決定', '入力値'},
        }
    }
    code = '''
Private Sub btnChg_Click()
    Dim 名前 As String
    名前 = Trim$(txtNew.Text): If Len(名前) = 0 Then txtNew.SetFocus: Exit Sub
    With Me
        .txtNew.Text = 名前
    End With
    選択を戻す lstMain, 名前
    With 名前入力フォーム
        .Show
        If .決定 Then 名前 = .入力値
    End With
    Unload 名前入力フォーム
End Sub
Private Sub 選択を戻す(ByVal lb As Object, ByVal 名前 As String)
    If lb.ListCount = 0 Then Exit Sub
    lb.ListIndex = 0
End Sub
'''
    vba, _, _, used = tb.build_turbo_module(
        'TB_親', '親をターボで開く', '親のターボ窓口', 'p.html', '親', info, ctls, code, child_forms=child_forms
    )
    assert 'txtNew.SetFocus' not in vba
    assert 'If Len(名前) = 0 Then TB_差分("__focus") = "txtNew": Exit Sub' in vba
    assert 'TB_値書く "txtNew", CStr(名前)' in vba
    assert '選択を戻す_lstMain 名前' in vba
    assert 'Private Sub 選択を戻す_lstMain(ByVal 名前 As String)' in vba
    assert 'lb.ListCount' not in vba and 'lb.ListIndex' not in vba
    assert 'TB_名前入力フォーム.名前入力フォームをターボで開く' in vba
    assert 'TB_名前入力フォーム.決定' in vba and 'TB_名前入力フォーム.入力値' in vba
    assert '名前入力フォーム' in used


def test_combo_listindex_sync_bare_ctl_dangling_else_dyn_val_and_multipage_tabs():
    """ComboBox.ListIndexの値同期・裸のコントロール参照・ダングリングElse防止・コロン途中If束ね・動的Controls.Value・OptionButton解除を検証"""
    info = {'caption': '深層', 'inside_width': 300, 'inside_height': 220}
    ctls = [
        {'name': 'cmbEngine', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 10, 'width': 120, 'height': 22},
        {'name': 'txtName', 'type': 'TextBox', 'left': 10, 'top': 40, 'width': 120, 'height': 22},
        {'name': 'chkFlag', 'type': 'CheckBox', 'left': 10, 'top': 70, 'width': 120, 'height': 22},
        {'name': 'optA', 'type': 'OptionButton', 'group_name': 'g1', 'left': 10, 'top': 100, 'width': 80, 'height': 22},
        {'name': 'lstA', 'type': 'ListBox', 'left': 150, 'top': 10, 'width': 120, 'height': 100},
        {'name': 'mpMain', 'type': 'MultiPage', 'left': 10, 'top': 130, 'width': 260, 'height': 80,
         'pages': [{'name': 'Page1', 'caption': 'P1'}]},
    ]
    code = '''
Private Sub UserForm_Initialize()
    Dim i As Long
    cmbEngine.AddItem "claude"
    cmbEngine.ListIndex = 0
    If chkFlag Then MsgBox txtName
    Me.Controls("txt" & "Name").Value = "初期"
    optA.Value = False
    mpMain.Pages.Add "Page2", "P2"
    i = 1: If i = 0 Then lstA.IntegralHeight = False: Exit Sub
    If i = 99 Then Unload Me Else txtName.Value = "継続"
End Sub
Private Sub cmbEngine_Change()
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_D', 'DOpen', 'DDisp', 'd.html', 'D', info, ctls, code)
    html, _, _ = tb.build_turbo_html('D', info, ctls_out, meta)

    # 1) TB_選択設定 で TB_値(名) が同期され、ComboBox の _Change も自動発火対象に入ること
    assert 'If 新位置 >= 0 Then TB_値(名) = TB_列を読む(cmbEngine_並び, 新位置, 0) Else TB_値(名) = ""' in vba
    assert 'If TB_実行中 <> "cmbengine_change" Then cmbEngine_Change' in vba
    # 2) Me. 無しの裸のコントロール参照が変換されること
    assert 'If (TB_文字("chkFlag") = "1") Then MsgBox TB_文字("txtName")' in vba
    # 3) Controls(...).Value が TB_動的値書く へ変換されること
    assert 'TB_動的値書く CStr("txt" & "Name"), ("初期")' in vba
    # 4) OptionButton = False が TB_択一書く になり、JS 側も空文字で全解除できること
    assert 'TB_択一書く "g1", "optA", CBool(False)' in vba
    assert 'r.checked = false' in html
    # 5) コロン途中 If の省略時に Exit Sub が If の外へ飛び出さないこと
    assert 'i = 1: If i = 0 Then Exit Sub' in vba
    # 6) If ... Then Unload Me Else ... がブロック If に展開されダングリング Else にならないこと
    assert 'If i = 99 Then\r\n' in vba and '\r\n    Else\r\n' in vba and '\r\n    End If' in vba
    # 7) MultiPage の動的タブ増減が JS 側 renderTabs に実装され、ランタイムが閉じ要求を即時処理すること
    assert 'btns.length === caps.length' in html
    assert '閉じ要求を受ける' in wv2.turbo_runtime_source()


def _wcag_ratio(hex_fg, hex_bg):
    def _lum(h):
        h = h.lstrip('#')
        if len(h) == 3:
            h = ''.join(ch * 2 for ch in h)
        rgb = [int(h[i:i + 2], 16) / 255.0 for i in (0, 2, 4)]
        lin = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in rgb]
        return 0.2126 * lin[0] + 0.7152 * lin[1] + 0.0722 * lin[2]
    l1, l2 = _lum(hex_fg), _lum(hex_bg)
    return (max(l1, l2) + 0.05) / (min(l1, l2) + 0.05)


def test_runtime_v2_improvements_caption_ime_owner_visible_resident_and_no_dir():
    """TurboWV2 2026-12-22d: Dir$撤廃・作成オーナー・__caption/__ime・vbCrLf・常駐即処理・基準高・DWM全色/枠色/角丸・ライブテーマ切替・リサイズ枠"""
    src = wv2.turbo_runtime_source()
    assert wv2.TURBO_RUNTIME_VERSION == '2026-12-22d'
    assert wv2.turbo_runtime_version(src) == '2026-12-22d'
    assert 'DwmSetWindowAttribute' in src
    assert 'Private Sub タイトルバー色を合わせる(' in src
    assert 'Private Function HEXを色番に(' in src
    assert 'Private Sub 窓スタイルを合わせる(' in src
    assert 'TB_WM_GETMINMAXINFO' in src
    assert 'TB_WS_THICKFRAME' in src
    assert 'DwmSetWindowAttribute 窓, 33,' in src
    assert 'DwmSetWindowAttribute 窓, 34,' in src
    assert 'DwmSetWindowAttribute 窓, 35,' in src
    assert 'DwmSetWindowAttribute 窓, 36,' in src
    assert 'Left$(残り, 6) = "THEME" & vbTab' in src
    assert 'Optional ByVal 枠色 As String = ""' in src
    # Dir$ 呼び出しが残っていないこと（コメント内は除外）
    code_only = '\n'.join(ln.split("'", 1)[0] for ln in src.splitlines())
    assert 'Dir$' not in code_only
    assert 'GetFileAttributesW' in src
    assert 'Private Function ファイル存在(' in src
    assert 'Private Function フォルダ存在(' in src
    assert '作成オーナー As LongPtr' in src
    assert 'And m枠(槽).作成オーナー = オーナー' in src
    assert 'If 初期パッチ.Exists("__caption")' in src
    assert 'If 初期パッチ.Exists("__ime")' in src
    assert 'If 返事.Exists("__caption")' in src
    assert 'SetWindowTextW m枠(槽).窓' in src
    assert 'Chr$(31), vbCrLf' in src
    assert 'Public Sub 常駐を即さばく(' in src
    assert 'm即予約' in src
    assert '外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高' in src
    assert 'If Not m枠(槽).実行中 And m枠(槽).再利用 Then' in src


def test_transpiler_nested_parens_with_font_additem_removeitem_named_arg_and_reentry():
    """ネスト括弧のList/Selected/Pages/Controls・SetFocus・With Font・AddItem位置・RemoveItem追従・名前付き引数・Option Compare・再入ガード・頁切替"""
    info = {'caption': '改善', 'inside_width': 320, 'inside_height': 240}
    ctls = [
        {'name': 'lst', 'type': 'ListBox', 'left': 10, 'top': 10, 'width': 150, 'height': 100},
        {'name': 'txtName', 'type': 'TextBox', 'left': 10, 'top': 120, 'width': 150, 'height': 22},
        {'name': 'lblTitle', 'type': 'Label', 'caption': '題', 'left': 10, 'top': 150, 'width': 80, 'height': 20},
        {'name': 'mp', 'type': 'MultiPage', 'left': 170, 'top': 10, 'width': 140, 'height': 160,
         'pages': [{'name': 'Page1', 'caption': 'P1'}, {'name': 'Page2', 'caption': 'P2'}]},
    ]
    code = '''Option Explicit
Option Compare Text
Private Sub UserForm_Initialize()
    Dim s As String, b As Boolean, i As Long
    s = lst.List(CLng(i), GetCol(1))
    b = lst.Selected(CLng(i))
    s = mp.Pages(CLng(i)).Caption
    s = Me.Controls("txt" & CStr(i)).Value
    Me.Controls("txt" & CStr(i)).SetFocus
    With Me.lblTitle.Font
        .Bold = True
        .Size = 11
    End With
    lst.AddItem "先頭", 0
    lst.RemoveItem 0
    Foo txtName:=1
    mp.Value = 1
End Sub
Private Sub Foo(ByVal txtName As Long)
End Sub
Private Sub lst_Click()
End Sub
Private Sub mp_Change()
End Sub
'''
    vba, _, _, _ = tb.build_turbo_module('TB_Imp', 'ImpOpen', 'ImpDisp', 'imp.html', 'Imp', info, ctls, code)
    assert 'Option Compare Text' in vba
    assert 's = TB_列を読む(lst_並び, CLng(i), GetCol(1))' in vba
    assert 'b = (lst_選び = (CLng(i)))' in vba
    assert 's = TB_頁題読む(mp_頁名, mp_頁題, CLng(i))' in vba
    assert 's = TB_文字(CStr("txt" & CStr(i)))' in vba
    assert 'TB_差分("__focus") = CStr("txt" & CStr(i))' in vba
    assert 'TB_性質書く "lblTitle.Font.Bold", IIf(True, "1", "0")' in vba
    assert 'TB_性質書く "lblTitle.Font.Size", CStr(11)' in vba
    assert 'lst_並び = TB_足す(lst_並び, "先頭", 0): TB_差分("lst.__list") = lst_並び' in vba
    assert 'TB_行を外す lst_並び, lst_選び, 0, "lst"' in vba
    assert 'Private Sub TB_行を外す(' in vba
    assert 'Foo txtName:=1' in vba
    assert 'TB_選択中' in vba
    assert 'TB_頁切替 "mp", CStr(1)' in vba
    assert 'Private Sub TB_頁切替(' in vba


def test_themes_wcag_contrast_whiteout_prevention_and_audit_coverage():
    """11テーマ生成・WCAG AA(>=4.5)コントラスト保証・白飛び防止・CSS 100%追従・監査拡張・JSバグ修正を検証"""
    expected_themes = {'standard', 'compact', 'calm', 'dark', 'modern', 'blue', 'wine', 'green', 'purple', 'brown', 'cream'}
    assert set(tb._TURBO_THEMES.keys()) == expected_themes

    info = {'caption': '色見本', 'inside_width': 260, 'inside_height': 180}
    ctls = [
        {'name': 'mp1', 'type': 'MultiPage', 'left': 10, 'top': 10, 'width': 240, 'height': 120,
         'pages': [{'name': 'Page1', 'caption': '表示'}, {'name': 'Page2', 'caption': '全シート'}]},
        {'name': 'tgl1', 'type': 'ToggleButton', 'caption': '切替', 'left': 10, 'top': 140, 'width': 60, 'height': 24, 'enabled': False},
        {'name': 'sp1', 'type': 'SpinButton', 'left': 80, 'top': 140, 'width': 30, 'height': 24, 'enabled': False},
    ]
    for tname, tdef in tb._TURBO_THEMES.items():
        html, _, _ = tb.build_turbo_html('色見本', info, ctls, {}, theme=tname)
        assert 'width: 100%; height: 100%;' in html
        assert 'requestAnimationFrame' not in html
        assert 'scrollIntoView' not in html
        if tname == 'standard':
            assert 'data-theme=' not in html
        else:
            assert f'data-theme="{tname}"' in html
            meta = tdef['meta']
            # アクティブタブ・選択行（アクセント地＋文字色）
            cr_acc = _wcag_ratio(meta['fg'], meta['acc'])
            assert cr_acc >= 4.5, f'テーマ {tname} のアクセント対比が不足: {cr_acc:.2f}'
            # 非アクティブタブ（タブ地＋タブ文字色）
            cr_tab = _wcag_ratio(meta['tab_fg'], meta['tab'])
            assert cr_tab >= 4.5, f'テーマ {tname} の非アクティブタブ対比が不足: {cr_tab:.2f}'
            assert ':not([data-dyn-bg="1"])' in html

    sample_html, _, _ = tb.build_turbo_html('色見本', info, ctls, {}, theme='blue')
    assert 'function autoContrast(' in sample_html
    assert 'const optGroups = new Map();' in sample_html
    assert 'else el.selectedIndex = -1;' in sample_html
    assert 'cancelBtn.offsetParent !== null' in sample_html
    assert 'defBtn.offsetParent !== null' in sample_html
    assert "'.tb-mp-tab, .tb-ts-tab'" in sample_html
    assert "'.tb-lb-row.sel'" in sample_html
    assert "kind === 'ToggleButton'" in sample_html
    assert 'backgroundImage' in sample_html
    assert 'opacity:0.55;pointer-events:none' in sample_html

    # Fluent フラット化・役割別色分けなし・単色SVGアイコン幅ガード・READYテーマ送信の検証
    for tname, tdef in tb._TURBO_THEMES.items():
        if tname == 'standard':
            continue
        css = tdef['css']
        assert 'linear-gradient' not in css, f'テーマ {tname} に立体グラデーションが残っています'
        assert 'tabular-nums' in css
        assert '.tb-lb-row:hover:not(.sel)' in css
    assert 'document.body.dataset.theme' in sample_html
    assert "el.querySelector(':scope > .tb-btn-txt')" in sample_html

    icon_ctls = [
        {'name': 'btnOk', 'type': 'CommandButton', 'caption': '確定', 'left': 10, 'top': 10, 'width': 68, 'height': 24, 'default': True},
        {'name': 'btnDel', 'type': 'CommandButton', 'caption': '削除', 'left': 90, 'top': 10, 'width': 68, 'height': 24},
        {'name': 'btnNarrow', 'type': 'CommandButton', 'caption': '削除', 'left': 170, 'top': 10, 'width': 24, 'height': 24},
    ]
    std_ic_html, _, _ = tb.build_turbo_html('アイコン', info, icon_ctls, {}, theme='standard')
    assert '<svg class="tb-ico"' not in std_ic_html
    blue_ic_html, _, _ = tb.build_turbo_html('アイコン', info, icon_ctls, {}, theme='blue')
    assert blue_ic_html.count('<svg class="tb-ico"') == 2
    assert 'stroke="currentColor"' in blue_ic_html
    assert 'data-ctl="btnNarrow"' in blue_ic_html
    narrow_seg = blue_ic_html.split('data-ctl="btnNarrow"')[1].split('</button>')[0]
    assert '<svg class="tb-ico"' not in narrow_seg
    # ボタンの役割別色分け（default-btn 塗りつぶしや赤色等）が無いこと
    assert 'background: #dc2626' not in tb._TURBO_TINT_CSS
    assert '.tb-btn.default-btn { border: 1.5px solid @ACC@; background: #ffffff; color: #0f172a; font-weight: 700; }' in tb._TURBO_TINT_CSS
    assert '.tb-btn.default-btn { border: 1.5px solid #38bdf8; background: #2b3648; color: #f8fafc; font-weight: 700; }' in tb._TURBO_THEMES['dark']['css']


def test_miniws_pong_fragmentation_and_cli_parser_theme():
    """_MiniWs の Ping→Pong ペイロード送出・断片化フレーム結合と CLI パーサーの --theme/--keep を検証"""
    import json
    import struct
    import vba_manager

    class _FakeSock:
        def __init__(self, raw_bytes):
            self._buf = bytearray(raw_bytes)
            self.sent = bytearray()

        def recv(self, n):
            if not self._buf:
                return b''
            chunk = bytes(self._buf[:n])
            del self._buf[:n]
            return chunk

        def sendall(self, data):
            self.sent.extend(data)

        def close(self):
            pass

    def _srv_frame(opcode, payload, fin=True):
        b0 = (0x80 if fin else 0x00) | opcode
        return bytes([b0, len(payload)]) + payload

    ping_payload = b'hi'
    part1 = b'{"id": 1, '
    part2 = b'"ok": true}'
    stream = (
        _srv_frame(9, ping_payload, fin=True)
        + _srv_frame(1, part1, fin=False)
        + _srv_frame(0, part2, fin=True)
    )
    ws = tb._MiniWs.__new__(tb._MiniWs)
    ws.sk = _FakeSock(stream)
    ws._id = 0
    msg = ws.call('Test.Method')
    assert msg == {'id': 1, 'ok': True}

    # sent の先頭は call() が送ったテキストフレーム。その後に Pong(0x8A) がある
    sent = bytes(ws.sk.sent)
    req_len = sent[1] & 0x7F
    pong_off = 2 + 4 + req_len
    assert sent[pong_off] == 0x8A
    assert (sent[pong_off + 1] & 0x80) == 0x80  # マスク付き
    assert (sent[pong_off + 1] & 0x7F) == len(ping_payload)
    pmask = sent[pong_off + 2:pong_off + 6]
    pbody = bytes(b ^ pmask[i % 4] for i, b in enumerate(sent[pong_off + 6:pong_off + 6 + len(ping_payload)]))
    assert pbody == ping_payload

    parser = vba_manager.build_parser()
    a1 = parser.parse_args(['turbo-from-userform', 'SampleForm', '--theme', 'cream'])
    assert a1.theme == 'cream'
    a2 = parser.parse_args(['turbo-check', 'SampleForm', '--theme', 'dark', '--keep'])
    assert a2.theme == 'dark' and a2.keep is True
    a3 = parser.parse_args(['turbo-build', 'spec.json', '--theme', 'blue', '--overwrite'])
    assert a3.theme == 'blue' and a3.overwrite is True


def test_turbo_build_modern_flex_grid_tokens_ux_and_wcag():
    """turbo-build: Flex/Grid 3段構造・CSS変数トークン全11テーマWCAG AA(>=4.5)・0件ガイド/検索クリア/赤枠エラー/トースト/プレビュー・VBAモジュール生成"""
    spec = tb.sample_turbo_modern_spec()
    assert set(tb._TURBO_MODERN_TOKENS.keys()) == set(tb._TURBO_THEMES.keys())

    # 全 11 テーマの CSS 変数トークン（ピルバッジ含む）が WCAG AA (>= 4.5) を満たすことを数学検証
    for tname, tok in tb._TURBO_MODERN_TOKENS.items():
        assert _wcag_ratio(tok['text'], tok['bg']) >= 4.5, f'{tname}: text/bg 不足'
        assert _wcag_ratio(tok['text'], tok['surface']) >= 4.5, f'{tname}: text/surface 不足'
        assert _wcag_ratio(tok['muted'], tok['bg']) >= 4.5, f'{tname}: muted/bg 不足'
        assert _wcag_ratio(tok['muted'], tok['surface2']) >= 4.5, f'{tname}: muted/surface2 不足'
        assert _wcag_ratio(tok['accent_fg'], tok['accent']) >= 4.5, f'{tname}: accent_fg/accent 不足'
        assert _wcag_ratio(tok['danger'], tok['bg']) >= 4.5, f'{tname}: danger/bg 不足'
        assert _wcag_ratio(tok['danger'], tok['danger_bg']) >= 4.5, f'{tname}: danger/danger_bg 不足'
        assert _wcag_ratio(tok['pill_ok_fg'], tok['pill_ok_bg']) >= 4.5, f'{tname}: pill_ok 不足'
        assert _wcag_ratio(tok['pill_warn_fg'], tok['pill_warn_bg']) >= 4.5, f'{tname}: pill_warn 不足'
        assert _wcag_ratio(tok['pill_info_fg'], tok['pill_info_bg']) >= 4.5, f'{tname}: pill_info 不足'

    # 明示高さ指定と auto 自動フィットの両方を確認
    spec_fixed = dict(spec, width=680, height=520)
    html, w, h = tb.build_turbo_modern_html(spec_fixed, theme='dark')
    assert w == 680 and h == 520
    html_auto, w_auto, h_auto = tb.build_turbo_modern_html(spec, theme='blue')
    assert w_auto == 700 and 300 <= h_auto <= 760
    assert 'data-theme="dark"' in html
    # 絶対座標ベースでなく Flexbox / CSS Grid 3段構造であること
    assert 'display: flex; flex-direction: column;' in html
    assert 'layout-split' in html
    assert '<header class="tbm-header">' in html
    assert '<main class="tbm-main layout-split">' in html
    assert '<footer class="tbm-footer">' in html
    # CSS 変数デザイン・トークン
    for var_name in ('--bg:', '--surface:', '--border:', '--text:', '--text-muted:', '--accent:', '--danger:', '--radius:'):
        assert var_name in html
    # UX フィードバック一式
    assert 'tbm-search-clear' in html
    assert '該当する項目はありません' in html
    assert 'tbm-preview' in html
    assert 'tbm-toast' in html and 'window.__turboToast' in html
    assert 'function setFieldError(' in html and 'function validateRequired(' in html
    assert 'requestAnimationFrame' not in html and 'scrollIntoView' not in html
    # ボタンの役割別色分けが無いこと
    assert '.tbm-btn.default-btn { border: 1.5px solid var(--accent); font-weight: 700; }' in html

    # VBA モジュール生成（1023B 以内・ヘルパー完備）
    vba = tb.build_turbo_modern_module('TB_案件検索フォーム', '案件検索フォームをターボで開く', '案件検索フォームのターボ窓口', '案件検索フォーム_turbo.html', spec)
    assert 'Private Sub TB_通知(' in vba
    assert 'Private Sub TB_エラー表示(' in vba
    assert 'Private Sub TB_エラー消す()' in vba
    assert 'Private Sub TB_リスト設定(' in vba
    assert '& vbTab &' in vba
    assert 'TurboWV2.フォームを実行' in vba
    assert all(len(ln.encode('cp932', errors='replace')) <= 1023 for ln in vba.splitlines())


def test_design_polish_7_tools_contrast_scrollbar_cleantext_align_resize_palette(tmp_path):
    """全7項目のデザイン改修: 色相保持コントラスト補正・細身スクロールバー・装飾空白整形・1〜3pt整列・タイトルバー色・リサイズ・比較シート"""
    # 1) コントラスト自動補正（暗背景の青文字を色相を保ったまま >=4.5 へ補正、既合格色は不変）
    adj = tb._adjust_fg_for_bg('#0066cc', '#1b2433')
    assert adj != '#0066cc'
    assert tb._contrast_ratio(tb._hex_to_rgb(adj), tb._hex_to_rgb('#1b2433')) >= 4.5
    assert tb._adjust_fg_for_bg('#000000', '#ffffff') == '#000000'

    # 2) 和文文字間の装飾スペース整形（数値・英語・コロン区切りは維持）
    assert tb._clean_decorative_spaces('確　定') == '確定'
    assert tb._clean_decorative_spaces('タ ブ 色') == 'タブ色'
    assert tb._clean_decorative_spaces('設　定') == '設定'
    assert tb._clean_decorative_spaces('表示 1 / 全 1') == '表示 1 / 全 1'
    assert tb._clean_decorative_spaces('シート名 :') == 'シート名 :'
    assert tb._clean_decorative_spaces('Save File') == 'Save File'

    # 3) 1〜3pt ガタつき自動整列＆同一行ボタン高さ・同列ボタン幅統一
    raw_ctls = [
        {'name': 'b1', 'type': 'CommandButton', 'caption': '確定', 'left': 10.0, 'top': 10.0, 'width': 60.0, 'height': 24.0},
        {'name': 'b2', 'type': 'CommandButton', 'caption': '終了', 'left': 80.0, 'top': 11.5, 'width': 60.0, 'height': 25.5},
        {'name': 'b3', 'type': 'CommandButton', 'caption': '追加', 'left': 11.5, 'top': 44.0, 'width': 62.0, 'height': 24.0},
    ]
    aligned = tb._align_controls_geometry(raw_ctls)
    assert aligned[0]['top'] == aligned[1]['top']
    assert aligned[0]['height'] == aligned[1]['height']
    assert aligned[0]['left'] == aligned[2]['left']
    assert aligned[0]['width'] == aligned[2]['width'] == 62.0

    # 4) 細身スクロールバー・タイトルバー色属性・8要素 READY・clean_text + SVGアイコン連動
    info = {'caption': 'テスト', 'inside_width': 280, 'inside_height': 180}
    ctls = [
        {'name': 'lblCount', 'type': 'Label', 'caption': '0件', 'left': 10, 'top': 10, 'width': 60, 'height': 18, 'fore_color': '#0066cc'},
        {'name': 'btnColor', 'type': 'CommandButton', 'caption': 'タ ブ 色', 'left': 10, 'top': 40, 'width': 72, 'height': 24},
    ]
    dk_html, _, _ = tb.build_turbo_html('テスト', info, ctls, {}, theme='dark', clean_text=True, align=True)
    assert '::-webkit-scrollbar' in dk_html
    assert 'data-title-bg="#1b2433"' in dk_html
    assert 'data-title-fg="#f1f5f9"' in dk_html
    assert 'data-resizable="0"' in dk_html
    assert 'ds.titleBg' in dk_html and 'ds.resizable' in dk_html
    assert 'function autoFgContrast(' in dk_html
    assert 'color:#0066cc' not in dk_html  # 暗背景用に自動補正済み
    assert '<svg class="tb-ico"' in dk_html and 'タブ色' in dk_html

    # 5) turbo-build のリサイズ可能フラグと細身スクロールバー
    mod_html, _, _ = tb.build_turbo_modern_html(tb.sample_turbo_modern_spec(), theme='blue')
    assert 'data-resizable="1"' in mod_html
    assert '::-webkit-scrollbar' in mod_html
    assert 'data-title-bg="#ccddf2"' in mod_html

    # 6) turbo-palette 画像合成＆CLI パーサー検証
    from PIL import Image
    import vba_manager
    ents = []
    for t, col in (('blue', (200, 220, 245)), ('wine', (240, 210, 220)), ('dark', (30, 40, 55))):
        p = tmp_path / f'{t}.png'
        Image.new('RGB', (200, 150), col).save(p, 'PNG')
        ents.append({'theme': t, 'path': str(p), 'status': 'PASS', 'note': 'err:0 lc:0 tc:0'})
    out_sheet = tmp_path / 'sheet.png'
    res = tb._compose_palette_image(ents, str(out_sheet), cols=3)
    assert res and out_sheet.exists()
    with Image.open(out_sheet) as im:
        assert im.width > 1200 and im.height > 350

    parser = vba_manager.build_parser()
    ap = parser.parse_args(['turbo-palette', 'ワークシート一覧', '--themes', 'blue,dark', '--cols', '2', '--align'])
    assert ap.themes == 'blue,dark' and ap.cols == 2 and ap.align is True


def test_8_design_enhancements_pad_focus_border_pill_sort_autoheight_switcher_templates():
    """デザイン強化8項目: 動的Caption整形・--pad・外枠色9要素READY・:focus-visible・列幅/ピル/ソート・height:auto・ライブテーマ切替・sidebar/wizard"""
    import vba_manager

    # 項目1〜4: 既存変換器
    info = {'caption': '余白テスト', 'inside_width': 240, 'inside_height': 160}
    ctls = [
        {'name': 'frm1', 'type': 'Frame', 'caption': '枠', 'left': 10, 'top': 10, 'width': 220, 'height': 100},
        {'name': 'btnIn', 'type': 'CommandButton', 'parent': 'frm1', 'caption': '実　行', 'left': 6, 'top': 12, 'width': 64, 'height': 24},
        {'name': 'btnOut', 'type': 'CommandButton', 'caption': '設　定', 'left': 10, 'top': 120, 'width': 64, 'height': 24},
    ]
    vba_pad, meta_pad, ctls_pad, _ = tb.build_turbo_module(
        'TB_Pad', 'PadOpen', 'PadDisp', 'pad.html', 'PadForm', info, ctls, '', pad=8
    )
    html_pad, wp, hp = tb.build_turbo_html('余白テスト', info, ctls_pad, meta_pad, theme='blue', clean_text=True, pad=8)
    assert wp == 320 + 16 and hp == 213 + 16
    assert f', {wp}, {hp},' in vba_pad
    assert 'data-pad="8"' in html_pad
    assert 'data-clean-text="1"' in html_pad
    assert 'function cleanDecoSpaces(' in html_pad
    assert 'cleanDecoSpaces(cap)' in html_pad
    assert 'cleanDecoSpaces(s)' in html_pad
    assert 'data-border-color="#4f6d8f"' in html_pad
    assert 'ds.borderColor' in html_pad
    assert ':focus-visible' in html_pad
    # トップレベル frm1 (10pt=13px -> +8=21px), btnOut (10pt=13px -> +8=21px, 120pt=160px -> +8=168px)
    frm_seg = html_pad.split('data-ctl="frm1"')[1].split('>')[0]
    in_seg = html_pad.split('data-ctl="btnIn"')[1].split('>')[0]
    out_seg = html_pad.split('data-ctl="btnOut"')[1].split('>')[0]
    assert 'left:21px;top:21px' in frm_seg
    assert 'left:8px;top:16px' in in_seg  # 子要素は相対座標のまま
    assert 'left:21px;top:168px' in out_seg
    assert 'requestAnimationFrame' not in html_pad and 'scrollIntoView' not in html_pad
    # standard テーマでは border-color / clean-text を付与しない
    html_std, _, _ = tb.build_turbo_html('標準', info, ctls_pad, meta_pad, theme='standard', pad=0)
    assert 'data-clean-text=' not in html_std and 'data-border-color=' not in html_std

    # 項目5〜7: split テンプレート（col_widths・ピルバッジ・ソート・auto高さ・ライブテーマ切替）
    sp_split = tb.sample_turbo_modern_spec('split')
    assert sp_split['height'] == 'auto' and sp_split['theme_switcher'] is True
    h_split, ws, hs = tb.build_turbo_modern_html(sp_split, theme='blue')
    assert 'data-colwidths="68px\t1fr\t84px"' in h_split
    assert 'data-badge-col="2"' in h_split
    assert 'tbm-lb-cell sortable' in h_split and 'tbm-sort-mark' in h_split
    assert 'function pillTone(' in h_split and 'tbm-pill' in h_split
    assert 'function applyLiveTheme(' in h_split and 'window.__turboSetTheme' in h_split
    assert ':THEME\\t' in h_split and 'id="tbm-themes"' in h_split
    assert 'ds.borderColor' in h_split
    assert 'data-border-color="#8aa6c4"' in h_split
    assert ':focus-visible' in h_split
    assert 300 <= hs <= 760
    assert 'requestAnimationFrame' not in h_split and 'scrollIntoView' not in h_split

    # 項目8: 5テンプレート全て生成・VBAイベント収集・1023B以内
    for tpl in ('split', 'grid', 'stack', 'sidebar', 'wizard'):
        sp = tb.sample_turbo_modern_spec(tpl)
        hm, wm, hm_px = tb.build_turbo_modern_html(sp, theme='dark')
        assert f'layout-{tpl}' in hm
        assert 300 <= hm_px <= 760 and wm >= 320
        assert 'requestAnimationFrame' not in hm and 'scrollIntoView' not in hm
        vba_m = tb.build_turbo_modern_module(f'TB_{tpl}', f'{tpl}Open', f'{tpl}Disp', f'{tpl}.html', sp)
        assert all(len(ln.encode('cp932', errors='replace')) <= 1023 for ln in vba_m.splitlines())
        if tpl == 'sidebar':
            assert 'tbm-nav-item' in hm and 'txtUser_Change' in vba_m and 'txtWebhook_Change' in vba_m
        if tpl == 'wizard':
            assert 'tbm-stepper' in hm and 'tbm-progress-bar' in hm
            assert 'data-action="prev"' in hm and 'data-action="next"' in hm and 'data-action="finish"' in hm
            assert 'txtSrcPath_Change' in vba_m and 'btnFinish_Click' in vba_m
            assert 'btnPrev_Click' not in vba_m and 'btnNext_Click' not in vba_m

    # CLI 引数（--pad / --template）
    parser = vba_manager.build_parser()
    assert parser.parse_args(['turbo-from-userform', 'F', '--pad', '8']).pad == 8
    assert parser.parse_args(['turbo-check', 'F', '--pad', '10']).pad == 10
    assert parser.parse_args(['turbo-palette', 'F', '--pad', '6']).pad == 6
    assert parser.parse_args(['turbo-build', '--sample', '--template', 'wizard']).template == 'wizard'







