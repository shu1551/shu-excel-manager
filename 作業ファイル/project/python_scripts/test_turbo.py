"""test_turbo.py - VBA ターボ・エンジン（vbam_turbo_wv2.py / vbam_turbo.py）単体テスト"""
import json
import re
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


def test_folder_screen_is_opt_in_and_cleans_up():
    """見せるフォルダ を渡したときだけ仮の https で開く。渡さなければ今まで通り文字で渡し、ファイルを書かない"""
    import re
    src = wv2.turbo_runtime_source()

    def body(name):
        return re.search(rf'^(?:Public|Private) (?:Sub|Function) {name}\(.*?^End (?:Sub|Function)', src, flags=re.S | re.M).group(0)

    assert 'Optional ByVal 見せるフォルダ As String = "") As Boolean' in body('フォームを実行')
    move = body('画面を移す')
    assert move.index('.見せ先) = 0 Then') < move.index('TB_VT_WV2_NAVIGATE_STR') < move.index('Else') < move.index('仮のhttpsで移す(')
    assert src.count('画面を書く(m枠') == 1 and '画面を書く(m枠' in body('仮のhttpsで移す')
    # 隠すときも壊すときも通る所で、中身の有無を見る前に消す
    off = body('便りの口を外す')
    assert off.index('仮を消す 槽') < off.index('.中身 = 0 Then Exit Sub')
    assert 'Now - 1' in body('古い画面を掃く')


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

    assert vba.count('TB_閉じる = True') == 1 and vba.count('TB_閉じに行く False') + vba.count('TB_閉じに行く True') == 2
    assert 'TB_変わった TB_選択設定(TB_状, "lst", lst_並び, lst_選び,' in vba
    assert 'TB_列書く TB_状, "lst", lst_並び, 0, 1, "表示"' in vba
    assert 'TB_性質書く TB_状, "btnStay.BackColor", TB_色文字(RGB(237, 125, 49))' in vba
    assert 'MSForms' not in vba
    assert 'If TB_閉じる Then' in vba and 'TB_状.差分("__close") = "1"' in vba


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
    assert 'TB_性質書く TB_状, CStr(btn) & ".Caption"' in vba
    assert 'TB_性質書く TB_状, CStr(btn) & ".ForeColor", TB_色文字(RGB(210, 0, 0))' in vba
    assert 'fmIMEModeOn' not in vba
    assert 'TB_IME文字(1)' in vba
    assert 'TB_窓高設定 TB_状, ' in vba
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
    assert 'mIsUpdating = True: TB_性質書く TB_状, "lstItems.Height", CStr(184)' in vba
    assert "' [Turbo省略] lstItems.IntegralHeight" not in vba
    assert 'TB_性質書く TB_状, "txtPass.PasswordChar", CStr("*")' in vba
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
    assert 'TB_閉じに行く False' in vba and '    If Not TB_初期化中 Then TurboWV2.窓を即隠す TB_窓口名()' in vba
    assert 'Public Sub 窓を即隠す(Optional ByVal 窓口 As String = "")' in wv2.turbo_runtime_source()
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


def test_turbo_try_script_and_keys(tmp_path):
    """turbo-try の台本は、Excel を起こす前に外れを言う。{out} は置き場に替わる"""
    import pytest
    import vbam_turbo_try as tt
    book = tmp_path / '本.xlsm'
    book.write_bytes(b'x')
    base = {'book': str(book), 'macro': '開く', 'out': str(tmp_path / 'o')}
    sc = tt.load_script({**base, 'steps': [{'drop': '{out}/a.pdf'}, {'wait': 'now===0', 'sec': 3}]})
    assert sc['settings'] == '本'
    assert sc['steps'][0]['drop'] == str(tmp_path / 'o').replace('\\', '/') + '/a.pdf'
    for bad in ({'steps': [{'click': '#a', 'key': 'F2'}]}, {'steps': [{'nani': 1}]}, {'steps': [{'key': 'Hyper+a'}]},
                {'macro': ''}, {'book': 'C:/無い.xlsm'}, {'files': {'a.pdf': 'C:/無い.pdf'}}, {'settings': 'a\\b'}):
        with pytest.raises(ValueError):
            tt.load_script({**base, **bad})
    assert tt.parse_key('Control+Shift+s') == ('s', 83, 10)
    assert tt.parse_key('F2') == ('F2', 113, 0)
    assert tt.parse_key('Enter') == ('Enter', 13, 0)


def test_turbo_try_step_expect_and_overlap():
    """食い違いは AssertionError・押せない所は理由つきで止まる"""
    import pytest
    import vbam_turbo_try as tt

    class Ws:
        def __init__(self, v):
            self.v = v

        def call(self, method, params=None):
            return {'result': {'result': {'value': self.v}}}
    assert tt.run_step(tt._Page(Ws(3)), {'expect': 'n', 'is': 3}, '') == 3
    with pytest.raises(AssertionError):
        tt.run_step(tt._Page(Ws(4)), {'expect': 'n', 'is': 3}, '')
    with pytest.raises(RuntimeError, match='重なっている'):
        tt.run_step(tt._Page(Ws('上に別の物が重なっている')), {'click': '#a'}, '')


def test_turbo_try_settings_roundtrip():
    """試しで変わった SaveSetting を、控えのとおりに戻す（もとが無ければ消す）"""
    import winreg
    import vbam_turbo_try as tt
    name = 'vbam_turbo_try_test'
    path = tt.SETTINGS_ROOT + '\\' + name
    assert tt._read_settings(name) is None
    try:
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path + '\\a') as s:
            winreg.SetValueEx(s, 'x', 0, winreg.REG_SZ, '1')
        before = tt._read_settings(name)
        assert tt._restore_settings(name, before) is False
        with winreg.CreateKey(winreg.HKEY_CURRENT_USER, path + '\\b') as s:
            winreg.SetValueEx(s, 'y', 0, winreg.REG_SZ, '2')
        assert tt._restore_settings(name, before) is True
        assert tt._read_settings(name) == before
    finally:
        tt._restore_settings(name, None)
    assert tt._read_settings(name) is None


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
    assert "(want && !want.includes(e.keyCode, sh)) ? 'nav_only'" in html_nav
    assert "selectListBox(el, nxt, arrowMode === 'nav_only', e)" in html_nav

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
    assert 'TB_列書く TB_状, "lst", lst_並び, CLng(0), GetCol(1), "A"' in vba
    assert 'TB_列書く TB_状, "lst", lst_並び, CLng(0), 0, "B"' in vba
    assert 'If TB_閉じる Then TB_準備済 = TB_隠すのみ: Exit Sub' in vba
    assert vba.index('    UserForm_Initialize\r\n') < vba.index('If TB_閉じる Then TB_準備済 = False')
    assert 'TB_閉じに行く True' in vba and 'TB_隠すのみ = 隠すだけ: TB_閉じる = True' in vba
    assert 'If 閉じ止め <> 0 Then TB_状.差分("__cancel_close") = "1"' in vba
    assert 'If Not TB_隠すのみ Then' in vba
    assert 'tabindex="-1"' in html and 'aria-disabled="true"' in html
    assert 'pendingChanges' in html and r"\x1e" in html

    # 4) ランタイム: イベント解除・マルチモニタ・NOTIFY_POS・2D配列・__cancel_close・タブ復元
    src = wv2.turbo_runtime_source()
    assert 'TB_VT_WV2_REM_MSG' in src and 'TB_VT_WV2_REM_HOST' in src
    assert 'MonitorFromWindow' in src and 'GetMonitorInfoW' in src
    assert '残り = "POS" Then' in src and '呼ぶ0 m枠(槽).操作, TB_VT_CTRL_NOTIFY_POS' in src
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
    assert 'If Len(名前) = 0 Then TB_状.差分("__focus") = "txtNew": Exit Sub' in vba
    assert 'TB_値書く TB_状, "txtNew", CStr(名前)' in vba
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

    # 1) TB_選択設定 で値が同期され、ComboBox の _Change も自動発火対象に入ること
    assert 'If 新位置 >= 0 Then 状.値(名) = TB_列を読む(並び, 新位置, 0) Else 状.値(名) = ""' in wv2.turbo_runtime_source()
    assert 'TB_選択設定(TB_状, "cmbEngine", cmbEngine_並び, cmbEngine_選び, ' in vba
    assert '            cmbEngine_Change\r\n' in vba
    # 2) Me. 無しの裸のコントロール参照が変換されること
    assert 'If (TB_文字(TB_状, "chkFlag") = "1") Then MsgBox TB_文字(TB_状, "txtName")' in vba
    # 3) Controls(...).Value が TB_動的値書く へ変換されること
    assert 'TB_部品へ書く CStr("txt" & "Name"), "Value", ("初期")' in vba
    # 4) OptionButton = False が TB_択一書く になり、JS 側も空文字で全解除できること
    assert 'TB_変わった TB_択一書く(TB_状, "g1", "optA", CBool(False))' in vba
    assert 'r.checked = false' in html
    # 5) コロン途中 If の省略時に Exit Sub が If の外へ飛び出さないこと
    assert 'i = 1: If i = 0 Then Exit Sub' in vba
    # 6) If ... Then Unload Me Else ... がダングリング Else にならないこと（中に If を残さない 1 手にしてある）
    assert 'If i = 99 Then TB_閉じに行く False Else TB_値書く TB_状, "txtName", CStr("継続")' in vba
    # 7) MultiPage の動的タブ増減が JS 側 renderTabs に実装され、題の帯の × が閉じる便りになること
    assert 'btns.length === caps.length' in html
    assert '残り = "CLOSE" Or 残り = "CLOSEX" Then' in wv2.turbo_runtime_source() and "say('CLOSEX')" in tb._TURBO_BAND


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
    """TurboWV2 2026-12-23a: Dir$撤廃・作成オーナー・__caption/__ime・vbCrLf・常駐即処理・基準高・DWM全色/枠色/角丸・ライブテーマ切替・リサイズ枠"""
    src = wv2.turbo_runtime_source()
    assert wv2.TURBO_RUNTIME_VERSION == '2026-12-29d'
    assert wv2.turbo_runtime_version(src) == '2026-12-29d'
    # 日本語入力は、字を受けている窓（WebView2 の側）へ頼む。自分の窓の外にフォーカスがあるときは触らない
    assert '受け = GetFocus()' in src and 'IsChild(窓, 受け) = 0 Then Exit Sub' in src
    assert 'ImmGetDefaultIMEWnd(受け)' in src and 'ImmGetDefaultIMEWnd(窓)' not in src
    assert 'DwmSetWindowAttribute' in src
    assert 'Private Sub タイトルバー色を合わせる(' in src
    assert 'Private Function HEXを色番に(' in src
    # 大きさを変える縁と最大のボタンは画面の側にあり、下限は VBA が守る
    assert 'Private Sub 下限を決める(' in src and 'If 幅 < m枠(槽).最小幅 Then 幅 = m枠(槽).最小幅' in src
    assert "'SIZE\\t'" in tb._TURBO_BAND and "say('MAX')" in tb._TURBO_BAND and 'dataset.resizable' in tb._TURBO_BAND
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
    assert '外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高' in src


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
    assert 's = TB_部品から読む(CStr("txt" & CStr(i)), "Value")' in vba
    assert 'TB_状.差分("__focus") = CStr("txt" & CStr(i))' in vba
    assert 'TB_性質書く TB_状, "lblTitle.Font.Bold", IIf(True, "1", "0")' in vba
    assert 'TB_性質書く TB_状, "lblTitle.Font.Size", CStr(11)' in vba
    assert 'TB_挿入 TB_状, "lst", lst_並び, lst_選び, "先頭", 0' in vba
    assert 'TB_変わった TB_行を外す(TB_状, "lst", lst_並び, lst_選び, 0)' in vba
    assert 'Foo txtName:=1' in vba
    assert 'TB_選択中' in vba
    assert 'TB_頁切替 "mp", CStr(1)' in vba
    assert 'Private Sub TB_頁切替(' in vba


def test_themes_wcag_contrast_whiteout_prevention_and_audit_coverage():
    """13テーマ生成・WCAG AA(>=4.5)コントラスト保証・白飛び防止・CSS 100%追従・監査拡張・JSバグ修正を検証"""
    expected_themes = {'standard', 'compact', 'calm', 'dark', 'modern', 'blue', 'wine', 'green', 'purple', 'brown', 'cream', 'orange', 'gray'}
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
    assert 'defBtn.offsetParent === null) return' in sample_html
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
    ]
    for t in ('standard', 'blue'):                       # ボタンに絵は足さない
        ic_html, _, _ = tb.build_turbo_html('アイコン', info, icon_ctls, {}, theme=t)
        assert '<svg class="tb-ico"' not in ic_html
    assert 'spreadCap(el)' in sample_html                 # 2〜4 字のボタンは均等割り
    # ボタンの役割別色分け（default-btn 塗りつぶしや赤色等）が無いこと
    assert 'background: #dc2626' not in tb._TURBO_TINT_CSS
    assert '.tb-btn.default-btn { border: 1.5px solid @ACC@; }' in tb._TURBO_TINT_CSS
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
    assert '<svg class="tb-ico"' not in dk_html and 'タブ色' in dk_html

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


def test_designer_storage_and_runtime_cleanup_before_import():
    """子フォーム隠しTextBoxのDesigner参照変換・ブック自身への保存・同版時の完全に片付ける呼び出しを検証"""
    # 1) 子フォーム側: 隠し TextBox に TB_部品値読む / TB_保存値復元 / 設定を書く（レジストリには書かない）
    child_info = {'caption': 'リスト管理', 'inside_width': 260, 'inside_height': 240}
    child_ctls = [
        {'name': 'txt分類', 'type': 'TextBox', 'visible': False, 'left': 6, 'top': 6, 'width': 60, 'height': 18, 'value': 'AI\r\n範囲'},
        {'name': 'btnSave', 'type': 'CommandButton', 'caption': '保存', 'left': 10, 'top': 40, 'width': 60, 'height': 24},
    ]
    child_code = '''
Private Sub btnSave_Click()
    txt分類.Value = "AI" & vbCrLf & "表示"
End Sub
'''
    child_vba, _, _, _ = tb.build_turbo_module(
        'TB_リスト管理フォーム', 'リスト管理フォームをターボで開く', 'リスト管理フォームのターボ窓口',
        'list.html', 'リスト管理フォーム', child_info, child_ctls, child_code, as_child=True
    )
    assert 'Public Function TB_部品値読む(ByVal 名 As String) As String' in child_vba
    assert 'TB_保存値復元 TB_状, "txt分類"' in child_vba
    assert 'TB_新しい状 TB_状, "リスト管理フォーム", "|txt分類|", 0' in child_vba       # 書いたらブックにも残す欄
    assert '設定を書く ThisWorkbook, 状.元, 名, 値' in wv2.turbo_runtime_source()
    assert '設定を読む(ThisWorkbook, 状.元, 名, 保存値)' in wv2.turbo_runtime_source()
    assert 'SaveSetting' not in child_vba and 'GetSetting' not in child_vba

    # 2) 親フォーム側: Designer 参照変数と 1 行直書きの両方を TB_部品値読む へ変換
    parent_info = {'caption': '統合', 'inside_width': 320, 'inside_height': 240}
    parent_ctls = [
        {'name': 'cmbSearch', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 10, 'width': 150, 'height': 22},
    ]
    child_forms = {
        'リスト管理フォーム': {
            'name': 'リスト管理フォーム',
            'module': 'TB_リスト管理フォーム',
            'macro': 'リスト管理フォームをターボで開く',
            'pubs': set(),
        }
    }
    parent_code = '''
Private Sub 分類リスト読み込み()
    Dim d As Object, 文 As String
    Set d = ThisWorkbook.VBProject.VBComponents("リスト管理フォーム").Designer
    文 = d.Controls("txt分類").Text
    文 = ThisWorkbook.VBProject.VBComponents("リスト管理フォーム").Designer.Controls("txt分類").Value
End Sub
'''
    parent_vba, _, _, used = tb.build_turbo_module(
        'TB_親', '親をターボで開く', '親のターボ窓口', 'parent.html', '親',
        parent_info, parent_ctls, parent_code, child_forms=child_forms
    )
    assert parent_vba.count('TB_リスト管理フォーム.TB_部品値読む(CStr("txt分類"))') == 2
    assert 'リスト管理フォーム' in used

    # 3) ensure_turbo_runtime が同版時でも必ず「完全に片付ける」を呼ぶこと
    calls = []
    class _FakeCM:
        CountOfLines = 5
        def Lines(self, _s, _n):
            return f"' VBA ターボ・エンジン  版: {wv2.TURBO_RUNTIME_VERSION}  画面: {tb.turbo_screen_mark()}"
    class _FakeComp:
        Name = wv2.TURBO_RUNTIME_NAME
        CodeModule = _FakeCM()
    class _FakeApp:
        def Run(self, spec):
            calls.append(spec)
    class _FakeWB:
        Name = 'dummy.xlsm'
        Application = _FakeApp()
        class _VBP:
            VBComponents = [_FakeComp()]
        VBProject = _VBP()
    st = tb.ensure_turbo_runtime(_FakeWB())
    assert st == 'same'
    assert calls == [f"'dummy.xlsm'!{wv2.TURBO_RUNTIME_NAME}.完全に片付ける"]


def test_screen_pages_reads_embedded_screens():
    """turbo-apply の写真: モジュールに持たせた画面を、窓と同じ形に組み立て直す"""
    import vbam_turbo_apply as ta
    code = '\r\n'.join([
        'Private Function TB_画面_見本() As String',
        '    Dim 文 As String',
        '    文 = 文 & "<!DOCTYPE html>" & vbLf & "<head>" & vbLf & "<title>見本</title>" & vbLf',
        '    文 = 文 & TurboWV2.画面の様式("#d3e2f3", 200, 90)',
        '    文 = 文 & TurboWV2.画面の色("#d3e2f3", "#4f6d8f", "#8aa6c4", "#b0c8e4", "#1d5fb4", "#0f3b7a", "#dbeafe")',
        '    文 = 文 & TB_画面の文E1_見本()',
        '    文 = 文 & TurboWV2.画面の動き()',
        '    TB_画面_見本 = 文',
        'End Function',
        '',
        'Private Function TB_画面の文E1_見本() As String',
        '    Dim 文 As String',
        '    文 = 文 & "</style></head><body data-width=""200"" data-height=""90"" data-clean-text=""1"">" & _',
        '        vbLf',
        '    TB_画面の文E1_見本 = 文',
        'End Function',
    ])
    (name, w, h, html), = ta.screen_pages(code)
    assert (name, w, h) == ('見本', 200, 90)
    assert 'data-width="200"' in html and 'spreadCap(el)' in html
    assert '@BG@' not in html and '@W@' not in html and '@F@' not in html
    assert html.count('window.__turboTitle0="\\u898b\\u672c"') == 1


def test_hook_fires_turbo_apply_only_for_plain_requests():
    """頼みを送った瞬間に撃つのは、表に書いた短い言い方だけ"""
    import excel_hooks as eh
    assert eh.fire_args('じゃあもう一度テストしてみてください。何秒かかるか。') == ['turbo-apply', '--if-turbo']
    assert eh.fire_args('反映して') == ['turbo-apply', '--if-turbo']
    assert eh.fire_args('画面を見せてください。') == ['turbo-apply', '--if-turbo', '--shot-only']
    assert eh.fire_args('表を整えて') == ['seiri']
    assert eh.fire_args('このシートは何？') == ['sheet-info']
    for p in ('反映しないで', 'なんで反映してるの', '表を整えてと言ったら走る形にして', '反映して' + 'あ' * 80, ''):
        assert eh.fire_args(p) == []


def test_warm_window_keeps_no_callback_into_vba():
    """隠して温めておく窓に VBA への呼び戻し口を残さない（残すと、ブックを閉じた後に Excel ごと落ちる・2026-12-23）"""
    src = wv2.turbo_runtime_source().replace('\r\n', '\n')
    hide = src.split('Private Sub 窓を隠して親へ戻す(')[1].split('End Sub')[0]
    assert hide.index('ShowWindow m枠(槽).窓, TB_SW_HIDE') < hide.index('受け口を外す 槽')
    off = src.split('Private Sub 受け口を外す(')[1].split('End Sub')[0]
    assert '便りの口を外す 槽' in off
    # 使い回すときは、画面を移す前に付け直す（付けないと READY が届かず窓が出ない）
    reuse = src.split('And m枠(槽).作成オーナー = オーナー Then')[1].split('End If')[0]
    assert '受け口をつなぐ 槽' in reuse
    assert src.count('TB_VT_WV2_ADD_MSG, ') == 1 and src.count('TB_VT_WV2_REM_MSG, ') == 1
    # 枠を作り直すとき、片付けで消えた親の窓を控え直す（無いと、子を閉じた後に前面が Excel へ飛ぶ）
    prep = src.split('Private Function 窓を用意する(')[1].split('End Function')[0]
    tail = prep[prep.rindex('    枠を片付ける 槽\n    m枠'):]
    assert tail.split('\n')[1].strip().startswith('m枠(槽).親窓 = オーナー')


class _CodeMod:
    def __init__(self, text=''):
        self.rows = text.split('\n') if text else []

    @property
    def CountOfLines(self):
        return len(self.rows)

    def Lines(self, start, count):
        return '\r\n'.join(self.rows[start - 1:start - 1 + count])

    def InsertLines(self, at, text):
        self.rows[at - 1:at - 1] = text.split('\r\n')


def _book_with_code(text):
    from types import SimpleNamespace as NS
    cm = _CodeMod(text)
    return NS(CodeName='ThisWorkbook', VBProject=NS(VBComponents=lambda name: NS(CodeModule=cm))), cm


def test_ensure_close_hook_adds_once_and_keeps_existing_code():
    call = '    TurboWV2.完全に片付ける'
    wb, cm = _book_with_code('')
    assert tb.ensure_close_hook(wb) == 'added'
    assert cm.rows[0] == 'Private Sub Workbook_BeforeClose(Cancel As Boolean)'
    assert cm.rows[1].startswith(call) and cm.rows[2] == 'End Sub'
    assert tb.ensure_close_hook(wb) == 'same' and len(cm.rows) == 3
    # もとから Workbook_BeforeClose があれば、その頭に 1 行だけ足す
    wb, cm = _book_with_code('Option Explicit\nPrivate Sub Workbook_BeforeClose(Cancel As Boolean)\n    前からの仕事\nEnd Sub')
    assert tb.ensure_close_hook(wb) == 'added'
    assert cm.rows[2].startswith(call) and cm.rows[3] == '    前からの仕事' and len(cm.rows) == 5
    # 注記に名前があるだけなら、入っているとは数えない
    wb, cm = _book_with_code("' TurboWV2.完全に片付ける は使わない")
    assert tb.ensure_close_hook(wb) == 'added'


def _build(form, ctls, code, **info):
    return tb.build_turbo_module(f'TB_{form}', f'{form}をターボで開く', f'{form}のターボ窓口', 'x.html', form,
                                 {'caption': form, 'inside_width': 307, 'inside_height': 94, **info}, ctls, code)


def test_sendkeys_and_form_tag_need_no_handwork():
    """SendKeys 頼みの日本語入力・カーソル位置、マウスを乗せると印が入る欄、フォームの Tag が、手直しなしで通る（2026-12-29）"""
    ctls = [{'name': 'TextBox1', 'type': 'TextBox', 'left': 12, 'top': 12, 'width': 200, 'height': 24, 'tab_index': 0, 'ime_mode': 0},
            {'name': '実行', 'type': 'CommandButton', 'caption': '実行', 'left': 12, 'top': 50, 'width': 80, 'height': 24, 'tab_index': 1}]
    code = '''Private Sub UserForm_Activate()
If IMEStatus = vbIMEModeOff Then SendKeys "{kanji}"
名前.TextBox1.SetFocus
SendKeys "{HOME}"
End Sub
Private Sub TextBox1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
TextBox1.SetFocus
If IMEStatus = vbIMEModeOff Then
SendKeys "{kanji}"
End If
End Sub
Private Sub 実行_Click()
If IMEStatus = vbIMEModeOff Then SendKeys "{kanji}"
If Me.Tag = "" Then Me.Tag = "run"
SendKeys "{F2}"
Me.Hide
End Sub'''
    src, meta, out, _ = _build('名前', ctls, code, tag='初め')
    assert '{kanji}' not in src and '{HOME}' not in src and 'SendKeys "{F2}"' in src
    assert 'TB_選ぶ範囲 TB_状, "TextBox1", "SelStart", 0' in src and 'TB_選ぶ範囲 TB_状, "TextBox1", "SelLength", 0' in src
    assert 'TB_状.差分("__ime") = "on"' in src and 'TB_状.性質("__tag") = CStr("run")' in src
    assert 'TB_性質読む(TB_状, "__tag") = ""' in src and '.性質("__tag") = "初め"' in src
    screen = tb._screen_info(out)
    assert '"ime":{"TextBox1":"on"}' in screen and '"hover":["TextBox1"]' in screen
    assert not (meta.get('__form__', {}).get('lost') or meta.get('__form__', {}).get('left'))


def test_filter_window_gets_the_search_shape_and_stays_on_its_sheet():
    """打った字でシートを絞るだけの窓は、検 索・終了・一言の型になり、開いたときのシートだけを絞る"""
    ctls = [{'name': 'TextBox1', 'type': 'TextBox', 'left': 12, 'top': 12, 'width': 276, 'height': 25, 'tab_index': 0},
            {'name': '終了', 'type': 'CommandButton', 'caption': '終　　了', 'left': 102, 'top': 54, 'width': 102, 'height': 30, 'tab_index': 1}]
    code = 'Private Sub TextBox1_Change()\nActiveSheet.Range("B1:F9").AutoFilter Field:=1, Criteria1:="=*" & TextBox1.Value & "*"\nEnd Sub\nPrivate Sub 終了_Click()\nUnload Me\nEnd Sub'
    src, _, out, _ = _build('検索', ctls, code)
    go, end = (next(c for c in out if c['name'] == n) for n in ('TB検索', '終了'))
    assert 0 <= go['left'] and go['left'] + go['width'] < end['left'] and end['left'] + end['width'] <= 307
    assert any(c['caption'] == '※　入力確定で検索' for c in out if c['type'] == 'Label')
    assert 'Set TB_相手 = ActiveSheet' in src and 'TurboWV2.相手へ戻る(TB_相手)' in src and 'Sub TB検索_Click()' in src
    # 一覧を持つ窓・ほかの仕事をするボタンのある窓には足さない
    src2, _, out2, _ = _build('検索', ctls, code.replace('Unload Me', 'Range("A1").Clear'))
    assert len(out2) == 2 and 'TB検索' not in src2


def test_callers_hide_engine_modules_and_open_filter_windows_modeless():
    """マクロの一覧を作る手続きに道具のモジュールを並べない。シートを絞る窓を開いて終わる手続きはモードレスで開く"""
    vbc = 'ActiveWorkbook.VBProject.VBComponents'
    code = (f'Sub 一覧()\r\n    For i = 1 To {vbc}.Count\r\n        With {vbc}(i).CodeModule\r\n            p = .ProcOfLine(1, 0)\r\n        End With\r\n    Next i\r\nEnd Sub\r\n'
            f'Sub 書き出し()\r\n    With wb.VBProject\r\n        For Each c In .VBComponents\r\n            c.Export "x"\r\n        Next\r\n    End With\r\nEnd Sub\r\n'
            'Sub 開く()\r\n    名前入力フォーム.Tag = "a"\r\n    名前入力フォーム.Show\r\nEnd Sub\r\n'
            'Sub 待つ()\r\n    名前入力フォーム.Show\r\n    If 名前入力フォーム.Tag <> "run" Then Exit Sub\r\nEnd Sub\r\n')
    new, _, left = tb.translate_outside_callers(code, _child_info(filter=True))
    m = 'TB_名前入力フォーム.'
    for want in (f'For i = 1 To TurboWV2.人の部品({vbc}).Count', f'With TurboWV2.人の部品({vbc})(i).CodeModule', 'For Each c In .VBComponents\r\n',
                 f'{m}TB_部品へ書く "", "Tag", "a"\r\n    {m}TB_開く True\r\n', f'{m}TB_開く False\r\n    If {m}TB_部品から読む("", "Tag") <> "run" Then'):
        assert want in new, want
    assert not left and tb.translate_outside_callers(new, _child_info(filter=True))[0] == new


def test_watch_reservation_has_a_deadline_so_a_closed_book_stays_closed():
    """見張りの予約に期限が付き、閉じる途中は期限が切れるまで待つ（取り消しが効かず、Excel がブックを開き直していた）"""
    src = wv2.turbo_runtime_source()
    assert '常駐を見張る", m常駐時刻 + TimeSerial(0, 0, 2)' in src
    wipe = src.split('Public Sub 完全に片付ける()')[1].split('End Sub')[0]
    assert '予約を取り消す CDbl(m常駐時刻)' in wipe
    assert '閉じた常駐を下ろす' in src.split('Private Function 空いた槽(')[1].split('End Function')[0]


def test_no_top_level_name_is_defined_twice():
    """後から足した同じ名前の表が、前の表を黙って上書きしない（_NAV_KEYS で起きた・2026-12-29）"""
    import ast
    for f in ('vbam_turbo.py', 'vbam_turbo_wv2.py', 'vbam_turbo_book.py', 'vbam_turbo_merge.py'):
        names = []
        for n in ast.parse((Path(tb.__file__).parent / f).read_text(encoding='utf-8')).body:
            names += [n.name] if hasattr(n, 'name') else [t.id for t in getattr(n, 'targets', []) if isinstance(t, ast.Name)]
        assert sorted({x for x in names if names.count(x) > 1}) == [], f

def test_turbo_book_reports_only_what_needs_a_hand():
    from vbam_turbo_book import leftovers
    text = ('全体コンパイル: PASS\n手で直す所 (2 件): 親: 子.Show（UserForm の中の呼び出し）／M.a: 子.Foo = 1\n'
            '動かないイベント (1 本・画面につなぐ先が無い): x_Scroll\nHTML の窓に当たる物が無く、動かない行 (1 本):\n  - a: b\nマクロ: x')
    assert leftovers(text) == ['手で直す所: M.a: 子.Foo = 1', '動かないイベント (1 本・画面につなぐ先が無い): x_Scroll', 'HTML の窓に当たる物が無く、動かない行 (1 本):', '  - a: b']
    assert leftovers('手で直す所 (1 件): 親: 子.Show（UserForm の中の呼び出し）') == []


def _merge_two(a, b, new='TB_フォーム', names=('TB_検索フォーム', 'TB_パス'), tags=None, outside=()):
    from vbam_turbo_merge import merge_sources
    return merge_sources([(names[0], a.split('\n')), (names[1], b.split('\n'))], new, tags, outside)


def test_merge_splits_same_names_and_keeps_strings_and_members():
    """窓のモジュールを 1 本に: 同じ名前は後ろにフォーム名・文字とコメントと .メンバー と 名前:= は変えない・API の宣言は 1 つだけ残る名に"""
    a = ('Private TB_状 As TB_状型\nPrivate Type 点\n    TB_状 As Long\n    先 As 点二\nEnd Type\nPrivate Type 点二\n    x As Long\nEnd Type\n\n'
         'Public Sub 検索をターボで開く()\n    TB_開く True\nEnd Sub\n\nPublic Sub TB_開く(ByVal 常駐 As Boolean)\n    Dim p As 点\n    p.TB_状 = 1: 頼む TB_状:=1    \' TB_状 のこと\n    If "TB_状" = "" Then 終了_Click\nEnd Sub\n\n'
         "' 閉じる\nPrivate Sub 終了_Click()\n    x.Run \"'本'!TB_検索フォーム.検索のターボ窓口\"\nEnd Sub")
    b = 'Private TB_状 As TB_状型\n\nPublic Sub TB_開く(ByVal 常駐 As Boolean)\n    TB_検索フォーム.TB_開く 常駐\nEnd Sub\n\nPrivate Sub 終了_Click()\nEnd Sub'
    lines, ren, info, _ = _merge_two(a, b, tags={'TB_検索フォーム': '検索', 'TB_パス': 'パス'})
    text = '\n'.join(lines)
    assert 'Private TB_状_検索 As TB_状型' in text and 'Private TB_状_パス As TB_状型' in text
    assert '    TB_状 As Long' in text                                   # 型の中の名前はそのまま
    assert "    p.TB_状 = 1: 頼む TB_状:=1    ' TB_状 のこと" in text
    assert 'If "TB_状" = "" Then 終了_Click_検索' in text
    assert 'Public Sub 検索をターボで開く()' in text                    # 1 つしか無い外向きの名前は変えない
    assert text.index("' 閉じる") > text.index('TB_開く_検索(')          # 手続きの上のコメントは付いて行く
    from vbam_turbo_merge import follow
    moves = {m.lower(): ('TB_フォーム', ren[m], info[m]['names']) for m in ren}
    assert follow('    TB_検索フォーム.TB_開く 常駐', moves) == '    TB_フォーム.TB_開く_検索 常駐'
    assert follow('Run "TB_検索フォーム.検索をターボで開く", "TB_検索フォーム.xlsx"', moves) == 'Run "TB_フォーム.検索をターボで開く", "TB_検索フォーム.xlsx"'
    assert follow("\"'本'!TB_パス.終了_Click\"", moves) == "\"'本'!TB_フォーム.終了_Click_パス\""


def test_merge_of_human_modules_keeps_macro_names_and_undeclared_variables():
    """人のマクロをまとめる: マクロの名前と並びは変えず、宣言していない変数が隣の Private につながらない。ショートカットの行も残る"""
    import pytest
    a = 'Option Base 1\nDim cnt As Long, D1() As Variant\n\nSub 甲()\n    cnt = 1\nEnd Sub'
    b = ('Public 押した As Boolean\n\nSub 乙()\nAttribute 乙.VB_ProcData.VB_Invoke_Func = "M\\n14"\n    ReDim D1(0 To 3)\n    cnt = 0\nEnd Sub\n\n'
         'Sub 丙(ByVal cnt As Long)\n    Dim D1 As Long\n    D1 = cnt\nEnd Sub')
    names = ('主', '副')
    lines, ren, _, notes = _merge_two(a, b, '主', names)
    text = '\n'.join(lines)
    assert ren == {'主': {}, '副': {}} and notes == [] and text.startswith('Option Base 1\nDim cnt')
    assert 'Attribute 乙.VB_ProcData.VB_Invoke_Func = "M\\n14"\n    Dim cnt\n    Dim D1()\n    ReDim D1(0 To 3)' in text
    assert text.count('Dim cnt') == 2 and [ln.split('(')[0] for ln in lines if ln.startswith('Sub ')] == ['Sub 甲', 'Sub 乙', 'Sub 丙']
    with pytest.raises(ValueError, match='Option Base'):
        _merge_two(a, b.replace('0 To 3', '3'), '主', names)
    # 同じ語が、ほかのモジュールの Public にもあるなら、Private の方の名前を変える
    assert _merge_two(a, b, '主', names, outside={'cnt'})[1]['主'] == {'cnt': 'cnt_主'}


def test_parse_join():
    import pytest
    from vbam_turbo_book import parse_join
    assert parse_join('主=副,主, 三 ; 四=五') == [('主', ['副', '三']), ('四', ['五'])] and parse_join(None) == []
    with pytest.raises(ValueError):
        parse_join('主')


def test_turbo_items_text_groups_rows_and_marks_state():
    def it(kind, name, y, value='', on=None, off=False, enabled=True):
        return {'type': kind, 'name': name, 'value': value, 'rect': (0, y, 50, 20), 'off': off, 'on': on, 'enabled': enabled}
    text = tb._turbo_items_text([
        it(26, 'まとまり', 0), it(4, '名前で絞る', 0, 'ターボ'), it(3, '並べ順', 2, '新しい順'), it(20, '', 0),
        it(0, '開く', 40), it(20, '開く', 40), it(0, '消す', 41, enabled=False),
        it(2, '残す', 80, on=True), it(13, '別', 120, on=False), it(4, '', 160),
        it(20, '下の行', 900, off=True), it(20, 'あ' * 30, 200)], max_len=14)
    assert text.split('\n') == [
        '名前で絞る＝ターボ　並べ順＝新しい順', '[開く]　[消す]（使えない）', '☑残す', '☐別',
        '（名前の無い欄）＝（空）', '下の行　（画面の外）', 'あ' * 14 + '…（ほか 16 字。--full で全部）']


def test_turbo_items_text_keeps_footer_off_a_long_text():
    def it(name, y, h):
        return {'type': 20, 'name': name, 'value': '', 'rect': (0, y, 50, h), 'off': False, 'on': None, 'enabled': True}
    assert tb._turbo_items_text([it('一行目\n二行目', 0, 900), it('Esc', 500, 20), it('閉じる', 500, 20)]) == '一行目\n二行目\nEsc　閉じる'


def test_turbo_look_reads_text_and_shoots_only_when_asked(monkeypatch, tmp_path, capsys):
    from types import SimpleNamespace
    shots = []
    monkeypatch.setattr(tb, 'get_workbook', lambda *a, **k: (_ for _ in ()).throw(AssertionError('Excel に聞いた')))
    monkeypatch.setattr(tb, '_capture_hwnd_png', lambda h, p: (shots.append((h, p)) or True, (800, 600)))
    monkeypatch.setattr(tb, '_read_turbo_items', lambda h: [
        {'type': 20, 'name': f'中身{h}', 'value': '', 'rect': (0, 0, 9, 9), 'off': False, 'on': None, 'enabled': True}])
    monkeypatch.setattr(tb, '_list_turbo_windows', lambda: [(11, '前の窓', False), (12, '後ろの窓', False)])
    assert tb.cmd_turbo_look(SimpleNamespace(out_opt=None, png=False, full=False)) is True
    said = capsys.readouterr().out
    assert '前の窓' in said and '中身11' in said and '中身12' in said and not shots
    out = str(tmp_path / 'a.png')
    assert tb.cmd_turbo_look(SimpleNamespace(out_opt=out, png=True, full=False)) is True
    assert shots == [(11, out), (12, str(tmp_path / 'a_2.png'))]
    capsys.readouterr()
    monkeypatch.setattr(tb, '_list_turbo_windows', lambda: [(13, '小さい窓', True)])
    assert tb.cmd_turbo_look(SimpleNamespace(out_opt=None, png=True, full=False)) is False
    assert len(shots) == 2 and '最小化' in capsys.readouterr().out
    monkeypatch.setattr(tb, '_list_turbo_windows', lambda: [])
    assert tb.cmd_turbo_look(SimpleNamespace(out_opt=None)) is False
    assert 'ありません' in capsys.readouterr().out

def test_combobox_popup_font_size_and_empty_row_guard():
    """ComboBoxドロップダウンの文字サイズ継承・最小15px確保・空文字行潰れ防止・幅確保を検証"""
    info = {'caption': 'C', 'inside_width': 260, 'inside_height': 180}
    ctls = [
        {'name': 'cmbSearch', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 10, 'width': 120, 'height': 22},
    ]
    html, _, _ = tb.build_turbo_html('C', info, ctls, {}, theme='wine')
    assert 'cmbPop.style.fontSize' in html
    assert "cmbPop.style.width = 'max-content';" in html and 'cmbPop.offsetWidth + 20' in html
    assert '@container tbcmb (max-width: 34px)' in html
    assert 'Math.max(15, Math.round(baseFs * 1.15))' in html
    assert 'cmbPop.style.fontFamily = cs.fontFamily;' in html
    assert "else if (!d.textContent) d.textContent = '\\u00a0'" in html
    assert 'min-height: 2em;' in html
    assert 'max-height: 260px;' in html


def _child_info(**kw):
    d = {'name': '名前入力フォーム', 'module': 'TB_名前入力フォーム', 'macro': '名前入力フォームをターボで開く',
         'pubs': {'決定', '入力値'}, 'pub_procs': {'選択', '作り直す'},
         'controls': {'lblmsg': 'lblMsg', 'txtname': 'txtName', 'lst': 'lst', 'chk': 'chk'}}
    d.update(kw)
    return {'名前入力フォーム': d}


def test_values_written_to_child_form_before_show_reach_the_html_window():
    """親から「子フォーム.部品.Caption = 値」と書いてから開く形が、元の UserForm でなく子のモジュールへ届く（2026-12-23）"""
    info = {'caption': '親', 'inside_width': 260, 'inside_height': 180}
    ctls = [{'name': 'btnNew', 'type': 'CommandButton', 'caption': '新規', 'left': 10, 'top': 10, 'width': 60, 'height': 22},
            {'name': 'txt自分', 'type': 'TextBox', 'left': 10, 'top': 40, 'width': 60, 'height': 22}]
    code = '''Option Explicit
Private Function 名前を聞く(ByVal 説明 As String, ByVal 初期値 As String) As String
    With 名前入力フォーム
        .lblMsg.Caption = 説明
        .txtName.Text = 初期値
        .StartUpPosition = 0
        .Top = Me.Top + 10
        .lst.AddItem txt自分.Text
        .lst.List(0, 1) = "二列目"
        .lst.ListIndex = 0
        .chk = True
        .txtName.SetFocus
        .Caption = "題: " & 説明
        .Show
        If .決定 And .lst.ListCount > 0 Then 名前を聞く = .入力値 & .lst.List(0, 1) & .txtName
    End With
    With 名前入力フォーム.txtName
        .Enabled = False
    End With
    Unload 名前入力フォーム
End Function
'''
    vba, _, _, used = tb.build_turbo_module('TB_親', '親をターボで開く', '親のターボ窓口', 'p.html', '親', info, ctls, code,
                                            child_forms=_child_info())
    body = vba[vba.index('Private Function 名前を聞く('):]
    m = 'TB_名前入力フォーム.'
    for want in (f'{m}TB_部品へ書く "lblMsg", "Caption", 説明',
                 f'{m}TB_部品へ書く "txtName", "Text", 初期値',
                 f'{m}TB_部品へ書く "lst", "AddItem", TB_文字(TB_状, "txt自分")',
                 f'{m}TB_部品へ書く "lst", "List", "二列目", 0, 1',
                 f'{m}TB_部品へ書く "lst", "ListIndex", 0',
                 f'{m}TB_部品へ書く "chk", "Value", True',
                 f'{m}TB_部品へ書く "txtName", "SetFocus", ""',
                 f'{m}TB_部品へ書く "", "Caption", "題: " & 説明',
                 f'{m}TB_部品へ書く "txtName", "Enabled", False',
                 f'{m}名前入力フォームをターボで開く',
                 f'If {m}決定 And {m}TB_部品から読む("lst", "ListCount") > 0 Then 名前を聞く = {m}入力値 & {m}TB_部品から読む("lst", "List", 0, 1) & {m}TB_部品から読む("txtName", "Value")',
                 f'{m}TB_解放'):
        assert want in body, want
    code_only = '\n'.join(ln.split("'", 1)[0] for ln in body.splitlines())
    assert not re.search(r'(?<!TB_)名前入力フォーム\s*\.', code_only)
    assert '名前入力フォーム' in used


def test_open_is_load_then_show_so_prepared_values_survive():
    """開くマクロは Load（TB_準備）と Show（TB_開く）に分かれ、先に入れた値を消さない。Hide は中身を残し、Unload で作り直す"""
    info = {'caption': '名前', 'inside_width': 200, 'inside_height': 90}
    ctls = [{'name': 'txtName', 'type': 'TextBox', 'left': 10, 'top': 10, 'width': 100, 'height': 20},
            {'name': 'lst', 'type': 'ListBox', 'left': 10, 'top': 40, 'width': 100, 'height': 40},
            {'name': 'opt甲', 'type': 'OptionButton', 'parent': '枠', 'left': 120, 'top': 40, 'width': 40, 'height': 20}]
    code = '''Option Explicit
Public 決定 As Boolean
Private 内 As Long
Private Sub UserForm_Initialize()
    決定 = False
End Sub
Public Function 選択(ByVal 案内 As String) As String
    Me.Caption = 案内
    Me.Show vbModal
    選択 = txtName.Text
End Function
Public Sub 使わない()
End Sub
Private Sub btn_Click()
    Me.Show vbModeless
End Sub
'''
    vba, _, _, _ = tb.build_turbo_module('TB_名', '名をターボで開く', '名のターボ窓口', 'n.html', '名', info, ctls, code,
                                         exposed={'選択', '決定'})
    entry = vba[vba.index('Public Sub 名をターボで開く()'):vba.index('Public Function 名のターボ窓口(')]
    assert entry.startswith('Public Sub 名をターボで開く()\r\n    TB_開く False\r\nEnd Sub')
    assert 'If TB_準備済 Then Exit Function\r\n    TB_準備済 = True\r\n    TurboWV2.くるくるを止める\r\n    TB_初期化' in entry
    # 自分の出来事の中で閉じた（Unload）後に開き直されたら、読み込み直す（中身が空の窓にしない）
    assert 'If TB_閉じる And Not TB_隠すのみ Then TB_準備済 = False' in entry[entry.index('Public Sub TB_開く('):entry.index('Public Function TB_準備(')]
    assert 'If TB_閉じる And Not TB_隠すのみ Then TB_準備済 = False\r\n    If TB_準備済 Then Exit Function' in entry
    # 窓が外から片付いた後（ブックを閉じかけて取り消した等）の開き直しは、今の中身を出し直す
    opener = entry[entry.index('Public Sub TB_開く('):entry.index('Public Function TB_準備(')]
    assert 'If TB_隠すのみ Or TB_出した Then' in opener
    assert opener.index('If TB_隠すのみ Or TB_出した Then') < opener.index('    TB_出した = True\r\n    TurboWV2.フォームを実行')
    assert '    TB_出した = False' in vba[vba.index('Private Sub TB_初期化()'):]
    # 開けなかったら黙らず知らせる
    assert 'If Len(TurboWV2.最後の誤り) > 0 Then' in entry and 'MsgBox TurboWV2.最後の誤り' in entry
    assert 'TB_窓口名(), 初め, 常駐,' in entry
    # マクロの一覧（Alt+F8・マクロのフォーム）に並ぶのは「〜をターボで開く」だけ
    assert re.findall(r'(?m)^Public Sub (\w+)\(\)', vba.replace('\r', '')) == ['名をターボで開く']
    assert 'Public Sub TB_準備' not in vba and 'Optional ByVal 内向き' not in vba
    assert 'Public 決定 As Boolean' in vba and 'Private 内 As Long' in vba
    assert 'Public Function 選択(ByVal 案内 As String) As String\r\n    TB_準備' in vba
    assert 'Private Sub 使わない()' in vba           # 外から呼ばれていない物は公開にしない（同じ名前のマクロとぶつかる）
    assert '    TB_開く False' in vba[vba.index('Public Function 選択('):]
    assert '    TB_開く True' in vba[vba.index('Private Sub btn_Click()'):]
    assert 'Case "lst": TB_変わった TB_一覧へ書く(TB_状, "lst", True, lst_並び, lst_選び, 性質, 値, 行, 列)' in vba
    assert 'Case "opt甲": TB_変わった TB_択一書く(TB_状, "枠", "opt甲", CBool(値))' in vba
    # 配った差分をあとからもう一度送らない（常駐中に打った文字を消さない）
    assert 'Set 名のターボ窓口 = TB_状.差分\r\n    Set TB_状.差分 = TB_辞書()' in vba
    src = wv2.turbo_runtime_source()
    for want in ('Public Function 前に出す(', 'Public Function 差分を送る(', 'Public Sub 外から閉じる(', 'Public Function 開いているか(', '追送 As String'):
        assert want in src


def test_runtime_many_residents_and_menu_that_closes_then_opens():
    """メニュー（モーダル）が閉じて常駐フォームを開く・常駐を何枚も並べて開く（2026-12-23d）"""
    src = wv2.turbo_runtime_source().replace('\r', '')
    def body(name):
        i = re.search(r'(?m)^(?:Public|Private) (?:Sub|Function) ' + name + r'\(', src).start()
        return src[i:re.compile(r'(?m)^End (?:Sub|Function)').search(src, i).end()]
    run = body('フォームを回す')
    # 常駐は枠ごと。ほかの常駐が開いていても断らない
    assert 'm枠(槽).常駐 = True' in run and 'If モードレス And m枠(0).実行中' not in src
    assert 'If 槽 = 0 And m常駐中' not in src
    # 閉じたメニューの返事を、同じ枠に開いた次のフォームへ当てない
    pump = body('届いた便りをさばく')
    for call in re.findall(r'Set 返事 = 窓口を呼ぶ\([^\n]*', pump):
        rest = pump[pump.index(call):]
        assert 0 < rest.index('If m枠(槽).連番 <> 番 Then Exit Sub') < rest.index('m枠(槽).閉じた = True')
    assert 'Do While m枠(槽).連番 = 自分の番 And Not m枠(槽).閉じた' in run
    # モーダルの間に止めた窓は、隠す前に戻す
    hide = body('窓を隠して親へ戻す')
    assert hide.index('止めた窓を戻す') < hide.index('ShowWindow')


def test_writing_a_value_from_code_fires_change_and_click_like_userform():
    """コードから値を入れたとき、読み込み中（UserForm_Initialize）でも _Change → _Click が動くこと（本物の UserForm で実測した決まり）"""
    info = {'caption': '候補', 'inside_width': 300, 'inside_height': 220}
    ctls = [
        {'name': 'cmbEngine', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 10, 'width': 120, 'height': 22},
        {'name': 'cmbModel', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 40, 'width': 120, 'height': 22},
        {'name': 'cmbFree', 'type': 'ComboBox', 'style': 0, 'left': 10, 'top': 70, 'width': 120, 'height': 22},
        {'name': 'txtMemo', 'type': 'TextBox', 'left': 10, 'top': 100, 'width': 120, 'height': 22},
        {'name': 'chkOne', 'type': 'CheckBox', 'left': 10, 'top': 130, 'width': 120, 'height': 22},
    ]
    code = '''
Private Sub UserForm_Initialize()
    cmbEngine.AddItem "claude"
    cmbEngine.Text = "claude"
    cmbFree.Text = "x"
    txtMemo.Text = "a"
    chkOne.Value = True
End Sub
Private Sub cmbEngine_Change()
    cmbModel.Clear
    cmbModel.AddItem "sonnet"
    cmbModel.Text = "sonnet"
End Sub
Private Sub cmbModel_Change()
End Sub
Private Sub txtMemo_Change()
End Sub
Private Sub chkOne_Click()
End Sub
'''
    vba, _meta, _ctls, _ = tb.build_turbo_module('TB_E', 'EOpen', 'EDisp', 'e.html', 'E', info, ctls, code)
    # イベントの手がある部品は、値の書き込みがその手を動かす口を通る
    assert 'TB_変わった TB_欄選ぶ(TB_状, "cmbEngine", cmbEngine_並び, cmbEngine_選び, CStr("claude"))' in vba
    assert 'TB_変わった TB_欄選ぶ(TB_状, "cmbModel", cmbModel_並び, cmbModel_選び, CStr("sonnet"))' in vba
    assert 'TB_変わった TB_欄書く(TB_状, "txtMemo", CStr("a"))' in vba and 'TB_変わった TB_欄書く(TB_状, "chkOne", IIf(True, "1", "0"))' in vba
    # 手の無い部品は今までどおり
    assert 'TB_値書く TB_状, "cmbFree", CStr("x")' in vba
    # Clear で選んでいた字も消える
    assert 'TB_変わった TB_一覧を空に(TB_状, "cmbModel", cmbModel_並び, cmbModel_選び, True)' in vba
    body = vba[vba.index('Private Sub TB_変わった('):]
    body = body[:body.index('End Sub')]
    assert '            cmbEngine_Change\r\n' in body
    assert 'If 押しも Then chkOne_Click' in body
    # 読み込み中だからと止めない（止めるとモデルやシートの候補が空のまま開く）
    assert 'TB_初期化中' not in body
    assert 'TB_初期化中' not in wv2.turbo_runtime_source()


def test_form_left_top_are_kept_not_forced_to_center():
    """フォームの Left / Top が元どおり効く（右下に出す・閉じた位置を覚える）。書いた所に出し、読めば窓が今ある所"""
    info = {'caption': '位置', 'inside_width': 200, 'inside_height': 100}
    ctls = [{'name': 'btnA', 'type': 'CommandButton', 'caption': 'A', 'left': 10, 'top': 10, 'width': 60, 'height': 22}]
    code = '''
Private Sub UserForm_Initialize()
    Me.StartUpPosition = 0
    Me.Left = 12
    Me.Top = Application.Top + 30
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    SaveSetting "a", "b", "Left", CStr(Me.Left)
End Sub
'''
    vba, _meta, _ctls, _ = tb.build_turbo_module('TB_P', 'POpen', 'PDisp', 'p.html', 'P', info, ctls, code)
    assert 'TB_位置書く TB_状, "Left", CDbl(12)' in vba and 'TB_位置書く TB_状, "Top", CDbl(Application.Top + 30)' in vba
    assert 'CStr(TB_位置読む(TB_状, TB_窓口名(), "Left"))' in vba
    assert 'Case "left", "top": TB_位置書く 状, 性質, CDbl(値)' in wv2.turbo_runtime_source()
    src = wv2.turbo_runtime_source()
    assert 'Public Function 窓の位置を読む(' in src
    use = src[src.index('Private Function 窓を用意する('):]
    use = use[:use.index('End Function')]
    # まん中を決めた後・窓を出す前に、決めた位置へ替える
    assert use.index('決めた位置にする') < use.index('SetWindowPos')


def test_theme_colors_every_part_and_keeps_text_and_rows():
    """色を当てたとき: 地と同じ色の部品も一緒に変わる・文字と一覧の行の高さは元のまま・色の決まりは土台に 1 つだけ"""
    info = {'caption': '色', 'inside_width': 200, 'inside_height': 100, 'back_color': '#bed7fa'}
    ctls = [
        {'name': 'lbl日', 'type': 'Label', 'caption': '日', 'left': 1, 'top': 1, 'width': 20, 'height': 14,
         'back_color': '#BED7FA', 'back_sys': False, 'back_style': 1},
        {'name': 'btn検索', 'type': 'CommandButton', 'caption': '検 索 (K)', 'left': 1, 'top': 20, 'width': 80, 'height': 24},
    ]
    html, w, h = tb.build_turbo_html('色', info, ctls, {}, theme='blue', clean_text=False)
    body = html[html.index('<body'):html.index('<script')]
    assert '検 索 (K)' in body and '<svg' not in body
    assert '#bed7fa' not in html.lower() and 'data-title-bg="#d3e2f3"' in body
    row = tb._TURBO_TINT_CSS[tb._TURBO_TINT_CSS.index('.tb-lb-row {'):].split('}')[0]
    assert 'line-height' not in row and 'padding' not in row and 'margin' not in row
    assert 'font-weight' not in tb._TURBO_TINT_CSS.split('.tb-frm-cap')[0]     # 太さは元のフォームのまま
    assert '.tb-btn {' in tb._TURBO_TINT_CSS and '#e3e6eb' in tb._TURBO_TINT_CSS     # 白い入力欄と見分けのつく灰色
    vba = 'x = ThisWorkbook.Path & "\\試.html"'
    src = tb.embed_turbo_screen(vba, '試.html', html, '#d3e2f3', w, h, theme='blue')
    assert 'TurboWV2.画面の色("#d3e2f3", ' in src and '.tb-lb-row' not in src
    assert tb.turbo_full_runtime_source().count('Public Function 画面の色(') == 1


def test_outside_callers_in_standard_module_are_translated():
    """標準モジュールの「フォーム.Show」「フォーム.公開の手」「Unload」を、変換済みフォームの公開の手へ替える"""
    code = ('Attribute VB_Name = "m"\r\nSub 呼ぶ()\r\nAttribute 呼ぶ.VB_ProcData.VB_Invoke_Func = "K\\n14"\r\n'
            '    Dim s As String, r As Long\r\n'
            '    Load 名前入力フォーム\r\n'
            '    名前入力フォーム.StartUpPosition = 0\r\n'
            '    名前入力フォーム.決定 = True   \' 覚え書き\r\n'
            '    s = 名前入力フォーム.選択("どれ", _\r\n        r)\r\n'
            '    r = 足す(1, _\r\n        2)\r\n'
            '    名前入力フォーム.作り直す\r\n'
            '    名前入力フォーム.Show vbModeless\r\n'
            '    If 名前入力フォーム.Visible Then 名前入力フォーム.txtname.SetFocus\r\n'
            '    Unload 名前入力フォーム\r\nEnd Sub\r\n'
            'Sub 別()\r\n    s = "名前入力フォーム.決定"\r\n    Set f = 名前入力フォーム\r\nEnd Sub\r\n')
    new, changed, left = tb.translate_outside_callers(code, _child_info())
    m = 'TB_名前入力フォーム.'
    for want in (f'    {m}TB_準備\r\n', f'    {m}TB_準備: {m}決定 = True', "' 覚え書き", f's = {m}選択("どれ", r)',
                 f'    {m}作り直す: {m}TB_届ける\r\n', f'    {m}TB_開く True\r\n',
                 f'If TurboWV2.開いているか({m}TB_窓口名()) Then {m}TB_部品へ書く "txtName", "SetFocus", ""',
                 f'    {m}TB_解放\r\nEnd Sub', 'Attribute 呼ぶ.VB_ProcData.VB_Invoke_Func = "K\\n14"',
                 '    r = 足す(1, _\r\n        2)\r\n', '    s = "名前入力フォーム.決定"\r\n'):
        assert want in new, want
    assert [p for p, _ in left] == ['別']            # 替えられない書き方は黙って通さず知らせる
    assert {p for p, _, _ in changed} == {'呼ぶ', '別'}


def test_line_edits_touch_only_changed_lines():
    """呼び出し元の書き換えは、変わる行だけを下から差し替える（丸ごと入れ直すとショートカットキーが消える）"""
    old = ['Sub 呼ぶ()', '    A.Show', '    x = 1', '    Unload A', 'End Sub']
    new = ['Sub 呼ぶ()', '    TB_A.TB_開く', '    x = 1', '    TB_A.TB_準備', '    TB_A.TB_解放', 'End Sub']

    class _Cm:
        def __init__(self, lines):
            self.lines = list(lines)

        def DeleteLines(self, start, n):
            del self.lines[start - 1:start - 1 + n]

        def InsertLines(self, start, text):
            self.lines[start - 1:start - 1] = text.split('\r\n')
    cm = _Cm(old)
    edits = tb._line_edits(old, new)
    assert [e[0] for e in edits] == [4, 2]
    tb._apply_line_edits(cm, edits)
    assert cm.lines == new


def _vba_text_back(src, name):
    """_text_to_vba_functions が書いた関数の組を読み、元の文字列に戻す"""
    out = ''
    for m in re.finditer(r'(?ms)^Private Function ' + name + r'\d+\(\) As String\r?\n(.*?)^End Function', src):
        for ln in m.group(1).splitlines():
            if not ln.startswith('    文 = 文 & '):
                continue
            for t in re.finditer(r'"((?:[^"]|"")*)"|ChrW\(&H([0-9A-F]+)\)|vbLf', ln[len('    文 = 文 & '):]):
                if t.group(1) is not None:
                    out += t.group(1).replace('""', '"')
                else:
                    out += chr(int(t.group(2), 16)) if t.group(2) else '\n'
    return out


def test_embedded_screen_needs_no_html_file():
    """画面（HTML）をモジュールに持たせると外のファイルを開かず、中身は元の HTML と 1 字も変わらない"""
    info = {'caption': '試し', 'inside_width': 300, 'inside_height': 200, 'back_color': '#bfcddb'}
    ctls = [
        {'name': 'txtA', 'type': 'TextBox', 'left': 1, 'top': 1, 'width': 90, 'height': 20, 'value': '〜—"引用"'},
        {'name': 'lblB', 'type': 'Label', 'caption': '\U0001F600 長い' + '説明' * 900, 'left': 1, 'top': 30, 'width': 90, 'height': 20},
    ]
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_試', '試をターボで開く', '試のターボ窓口', '試_turbo.html', '試', info, ctls, '')
    html, w, h = tb.build_turbo_html('試し', info, ctls_out, meta)
    src = tb.embed_turbo_screen(vba, '試_turbo.html', html, '#bfcddb', w, h)
    assert '_turbo.html' not in src and 'TurboWV2.フォームを実行 TB_画面(), _' in src
    css = tb._screen_css_common().replace('@BG@', '#bfcddb').replace('@W@', str(w)).replace('@H@', str(h))
    steps = re.findall(r'(?m)^    文 = 文 & (.+?)\r?$', src[src.index('Private Function TB_画面()'):].split('End Function', 1)[0])
    built = ''
    for part in ' & '.join(steps).split(' & '):
        if part.startswith('TurboWV2.画面の様式'):
            built += css
        elif part.startswith('TurboWV2.画面の動き'):
            built += tb._TURBO_JS
        elif part == 'vbLf' or part.startswith('"'):        # 短い切れ端は手続きにせず、その場に書く
            built += '\n' if part == 'vbLf' else part[1:-1].replace('""', '"')
        else:
            m = re.match(r'(TB_画面の文[A-Z])(\d+)\(\)$', part)
            assert m
            if m.group(2) == '1':
                built += _vba_text_back(src, m.group(1))
    surrogate = built.encode('utf-16-le', 'surrogatepass').decode('utf-16-le')
    assert surrogate == html
    # 共通の様式と動きはランタイムが持つ
    full = tb.turbo_full_runtime_source()
    assert _vba_text_back(full, '様式の文') == tb._screen_css_common()
    assert _vba_text_back(full, '動きの文') == tb._TURBO_JS
    for text in (src, full):
        assert max(len(x.encode('cp932')) for x in text.split('\r\n')) < 1023      # CP932 に無い字が残っていれば落ちる
        assert max(len(x.encode('cp932')) for x in re.split(r'(?m)^End (?:Function|Sub)', text)) < 60000
    assert "window.__turboNonce" in tb._TURBO_JS and "window.__turboNonce" in wv2.turbo_runtime_source()


def test_folder_option_reaches_the_open_call():
    """--folder: 窓を開く行の 9 番目の引数に、見せるフォルダを渡す。付けなければ今までと同じ文"""
    home = r'C:\仕事\表'
    expr, full, why = tb.turbo_folder_expr(home, '画面/')
    assert (expr, full, why) == ('ThisWorkbook.Path & "\\画面"', home + r'\画面', None)
    assert tb.turbo_folder_expr(home, home.lower() + r'\画面')[0] == expr          # ブックの下なら、ブックごと移せる式
    assert tb.turbo_folder_expr(home, r'D:\共有\画面')[0] == '"D:\\共有\\画面"'
    for bad in ('', '.', '..', r'..\表', 'C:\\', 'D:', r'C:\仕事', home):            # 丸ごと見せる形は断る
        assert tb.turbo_folder_expr(home, bad)[2], bad
    assert tb.turbo_folder_expr('https://d.docs.live.net/x', '画面')[2]

    spec = tb.sample_turbo_modern_spec('split')
    plain = tb.build_turbo_modern_module('TB_a', 'aOpen', 'aDisp', 'a.html', spec)
    src = tb.show_turbo_folder(plain, expr)
    assert src.replace(', _\r\n        ' + expr, '') == plain
    call = tb._TURBO_OPEN_CALL.search(src).group(0).replace(' _\r\n', ' ')
    assert call.rstrip().endswith('False, "",         ' + expr)
    assert tb.shown_turbo_folder(src) == expr and tb.shown_turbo_folder(plain) is None
    # 画面をモジュールに持たせる形とも一緒に使える
    html = tb.build_turbo_modern_html(spec, theme='blue')[0]
    both = tb.embed_turbo_screen(src, 'a.html', html)
    assert 'TurboWV2.フォームを実行 TB_画面()' in both and tb.shown_turbo_folder(both) == expr


def test_settings_live_in_the_workbook_not_in_code():
    """Designer に焼いて残す欄だけを見分け、値はコードに書かず、焼く手はブックの設定シートの手へ替わる"""
    std = '''Public 焼き先部品 As String
Sub 設定を焼く()
    Dim d As Object, w As Workbook, 名前 As Variant, i As Long
    Set w = ThisWorkbook
    名前 = Split(焼き先部品, vbTab)
    Set d = w.VBProject.VBComponents(焼き先フォーム).Designer
    If Not d Is Nothing Then
        d.Controls(名前(i)).Text = 中身(i)
        控え = d.Controls("txt覚え").Text & "済"
        w.Save
    End If
End Sub
Sub 数える()
    n = comp.Designer.Controls.Count
End Sub
'''
    form = '''Private Sub 保存()
    焼き先部品 = "txtURL" & vbTab & "txt合言葉"
    Me.Controls("txt検索").Text = ""
    最後の欄 = "txt検索"
End Sub
'''
    ctls = [{'name': n, 'type': 'TextBox', 'left': 1, 'top': 1, 'width': 50, 'height': 18, 'value': v}
            for n, v in (('txtURL', 'https://example.test/x'), ('txt合言葉', 'himitsu'), ('txt検索', ''), ('txt覚え', ''))]
    names = tb.find_settings_controls([std, form], ctls)
    assert names == {'txtURL', 'txt合言葉', 'txt覚え'}
    vba, _, _, _ = tb.build_turbo_module('TB_設定', '設定をターボで開く', '設定のターボ窓口', 's.html', '設定',
                                         {'caption': '設定', 'inside_width': 200, 'inside_height': 100},
                                         [{**c, 'value': '' if c['name'] in names else c['value']} for c in ctls], form, settings=names)
    assert 'TB_保存値復元 TB_状, "txt合言葉"' in vba and 'TB_保存値復元 TB_状, "txt検索"' not in vba
    assert 'himitsu' not in vba and 'example.test' not in vba
    assert '    状.差分(名) = 保存値' in wv2.turbo_runtime_source()       # 画面の初めの値で上書きされない
    forms = {'設定': {'name': '設定', 'module': 'TB_設定', 'macro': '設定をターボで開く', 'pubs': set(), 'pub_procs': set(), 'controls': {}}}
    new, changed, left = tb.translate_outside_callers(std, forms)
    assert 'Set d = TurboWV2.設定の置き場(w, 焼き先フォーム)' in new
    assert 'TurboWV2.設定を書く d, 焼き先フォーム, 名前(i), 中身(i)' in new
    assert '控え = TurboWV2.設定の値(d, 焼き先フォーム, "txt覚え") & "済"' in new
    assert 'n = comp.Designer.Controls.Count' in new and not left
    # 呼び元が書き換わった後の作り直し・2 枚目の変換でも、同じ欄が設定と分かる（落とすと合言葉がコードに入る）
    assert tb.find_settings_controls([new, form], ctls) == names


def test_reconversion_counts_callers_that_already_point_at_the_converted_module():
    """呼び元が TB_… に書き換わった後で作り直しても、外から呼ばれる手続きは Public のまま"""
    class _Code:
        def __init__(self, text):
            self.text, self.CountOfLines = text, len(text.split('\n'))

        def Lines(self, start, n):
            return self.text

    class _Comp:
        def __init__(self, name, text):
            self.Name, self.CodeModule = name, _Code(text)

    class _Book:
        def __init__(self, comps):
            self.VBProject = type('P', (), {'VBComponents': comps})()

    form = 'Public Function テスト用圧縮(ByVal x) As String\nEnd Function\nPublic Sub 内だけ()\nEnd Sub\n'
    comps = [_Comp('F_窓', form), _Comp('TB_F_窓', 'Sub a()\n    TB_F_窓.内だけ\nEnd Sub\n'),
             _Comp('関所', 'Sub t()\n    r = TB_F_窓.テスト用圧縮(1)\nEnd Sub\n')]
    assert tb._names_used_outside(_Book(comps), comps[0], form, 'TB_F_窓') == {'テスト用圧縮'}


def test_pick_page_accepts_screen_from_module(monkeypatch):
    """モジュールから渡した画面は番地が about:blank のまま。空の温め窓とは中身で見分ける"""
    class _Ws:
        def __init__(self, url, timeout=0):
            self.url = url

        def eval_js(self, _js):
            return self.url == 'ws://live'

        def close(self):
            pass
    monkeypatch.setattr(tb, '_MiniWs', _Ws)
    pages = [{'type': 'page', 'url': 'about:blank', 'webSocketDebuggerUrl': 'ws://idle'},
             {'type': 'page', 'url': 'about:blank', 'webSocketDebuggerUrl': 'ws://live'}]
    assert tb._pick_turbo_page(pages) == 'ws://live'
    assert tb._pick_turbo_page(pages, skip=('ws://live',)) is None
    assert tb._pick_turbo_page([{'type': 'page', 'url': 'file:///a.html', 'webSocketDebuggerUrl': 'ws://f'}]) == 'ws://f'


def test_esc_presses_the_cancel_button_like_userform():
    """Esc ＝ Cancel=True のボタンを押した動き（UserForm と同じ）。入力欄の KeyDown が Esc を見ていても、KeyCode を消さなければボタンまで届く（2026-12-24c）"""
    # 見ているキーの抜き出し: 「<> 13」も Enter だけの手。修飾キーと組なら '13+2'（Ctrl なしの Enter は改行のまま）
    assert tb._detect_keys_in_body(['    If KeyCode <> 13 Then Exit Sub', '    KeyCode = 0']) == '13'
    assert tb._detect_keys_in_body(['        Case 13, 27']) == '13,27'
    assert tb._detect_keys_in_body(['    If KeyCode = 13 And Shift = 2 Then', "    ' vbKeyEscape は見ない"]) == '13+2'
    assert tb._detect_keys_in_body(['    If KeyCode = 13 And Shift = 2 Then', '    If KeyCode = 13 Then']) == '13'
    assert tb._detect_keys_in_body(['    Debug.Print KeyCode']) == '*'
    guard = ['    Select Case KeyCode', '        Case vbKeyDown, vbKeyPageDown',
             '            If txt.CurLine >= txt.LineCount - 1 Then KeyCode = 0: Exit Sub', '    End Select']
    more = ['    If KeyCode = 13 And (Shift And 2) = 2 Then', '        KeyCode = 0', '        btnRun_Click',
            '    ElseIf KeyCode = 27 Then', '        If 実行中 Then KeyCode = 0: 中断 = True', '    End If']
    # 上下端の抜け止めだけの手は要らないが、同じ手にある Esc・Ctrl+Enter は落とさない
    assert tb._is_trivial_textarea_keydown(guard) and not tb._is_trivial_textarea_keydown(guard + more)
    info = {'caption': '窓', 'inside_width': 300, 'inside_height': 200}
    ctls = [{'name': 'txt', 'type': 'TextBox', 'multiline': True, 'left': 10, 'top': 10, 'width': 200, 'height': 80},
            {'name': 'num', 'type': 'TextBox', 'left': 10, 'top': 100, 'width': 60, 'height': 20},
            {'name': 'btnRun', 'type': 'CommandButton', 'caption': '実行', 'left': 220, 'top': 10, 'width': 60, 'height': 24},
            {'name': 'btnClose', 'type': 'CommandButton', 'caption': '終了', 'left': 220, 'top': 40, 'width': 60, 'height': 24, 'cancel': True}]
    code = '\n'.join(['Private 実行中 As Boolean, 中断 As Boolean',
                      'Private Sub txt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)', *guard, *more, 'End Sub',
                      'Private Sub num_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)',
                      '    If KeyCode <> 13 Then Exit Sub', '    KeyCode = 0', 'End Sub',
                      'Private Sub btnRun_Click()', 'End Sub', 'Private Sub btnClose_Click()', '    Unload Me', 'End Sub'])
    vba, meta, out, _ = tb.build_turbo_module('TB_窓', '窓を開く', '窓口', 'w.html', '窓', info, ctls, code)
    html, _, _ = tb.build_turbo_html('窓', info, out, meta)
    assert 'data-keydown="13+2,27" data-keydownev="txt_KeyDown"' in html
    assert 'data-keydown="13" data-keydownev="num_KeyDown"' in html
    assert re.search(r'data-ctl="btnClose"[^>]*data-click="btnClose_Click"[^>]*data-cancel="1"', html)
    v = vba.replace('\r', '')
    assert 'txt_KeyDown キー, シフト\n            If キー = 27 Then TB_状.差分("__esc") = "1"' in v
    assert v.count('TB_状.差分("__esc")') == 1        # Esc を見ていない手には付けない（画面の側がそのままボタンへ届ける）
    js = tb._TURBO_JS
    assert 'window.__turboEsc = pressCancel;' in js and js.count('pressCancel();') >= 1
    # 開き直した窓の最初の Esc を「押しっぱなし」に数えない
    assert 'e.repeat && performance.now() - escAt < 1200' in js
    assert "if (e.key === 'Escape' && e.repeat)" not in js
    assert "if (String(patch.__esc ?? '') === '1') pressCancel();" in tb._TURBO_JS


def test_esc_in_the_window_never_breaks_the_macro():
    """WebView2 で押した Esc の印が Excel に残ると、次のマクロが「コードの実行が中断されました」で止まる（2026-12-24c・d）"""
    src = wv2.turbo_runtime_source().replace('\r', '')
    def body(name):
        i = re.search(r'(?m)^(?:Public|Private) (?:Sub|Function) ' + name + r'\(', src).start()
        return src[i:re.compile(r'(?m)^End (?:Sub|Function)').search(src, i).end()]
    # 印は、フォームが手前にある間だけ、VBA を通さずに 1 ミリ秒ごとに消す
    on, off, pump = body('Escを片付け始める'), body('Escを片付け終える'), body('届いた便りをさばく')
    assert '"GetAsyncKeyState"' in on and 'timeBeginPeriod 1' in on and 'CreateTimerQueueTimer 時計, 列, 先, TB_VK_ESCAPE, 0, 1, &H20' in on
    assert off.index('DeleteTimerQueueEx 列, 0') < off.index('timeEndPeriod 1') < off.index('GetAsyncKeyState TB_VK_ESCAPE')
    assert '残り = "FOCUS" Then\n            Escを片付け始める' in pump and '残り = "BLUR" Then\n            Escを片付け終える' in pump
    assert 'Escを片付け始める' in body('窓を見せる')
    assert 'Escを片付け終える' in body('受け口を外す') and 'Escを片付け終える' in body('枠を片付ける')
    # 時計だけでは Excel の本線に残った分が消えない。画面が Esc のたびに空の便りを送り、VBA を通らない受け手が本線の上で消す
    sweep = body('覚えを消す受け手')
    assert 'AddressOf' not in sweep and '"GetAsyncKeyState"' in sweep and '物 = 所 + TB_VK_ESCAPE' in sweep
    assert 'TB_VT_WV2_ADD_MSG, m消し手' in body('受け口をつなぐ')
    # 日本語の変換中の Esc（key が 'Process'）でも片付ける
    assert "if (e.key === 'Escape' || e.code === 'Escape') { esc = performance.now(); wipe(); }" in tb._TURBO_BAND
    assert 'await quiet(); await H.tbxl.OnTime(' in tb._TURBO_BAND
    assert '表(1) = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "GetAsyncKeyState")' in body('取っ手作成')
    # Excel から VBA に入る口は、どれも最初に中断を止める
    for name in ('常駐を見張る', '常駐を即さばく', 'フォームを実行'):
        first = [ln.strip() for ln in body(name).split('\n')[1:] if ln.strip() and not re.match(r'\s*(Dim |ByVal |Optional |\')', ln)]
        assert any('中断を止める' in ln for ln in first[:2]), name
    # 用も無いのに毎秒マクロを撃たない（Esc を押した瞬間に当たると中断される）
    need = body('見張りが要るか')
    assert 'If m試し中 Or m枠(槽).閉じた Then Exit Function' in need and '見せた' not in need
    assert 'If Not 見張りが要るか() Then Exit Sub' in body('常駐の見張りを掛ける')


def test_window_that_asked_survives_losing_vba_variables():
    """コードを書き換えて VBA の変数がまとめて消えても、引き継ぎを頼んだ窓は閉じずに続く（2026-12-29c）"""
    src = wv2.turbo_runtime_source().replace('\r', '')
    def body(name):
        i = re.search(r'(?m)^(?:Public|Private) (?:Sub|Function) ' + name + r'\(', src).start()
        return src[i:re.compile(r'(?m)^End (?:Sub|Function)').search(src, i).end()]
    wake = body('常駐を即さばく')
    assert wake.index('窓を引き継ぐ') < wake.index('迷子の窓を閉じる') and wake.index('常駐の中身をさばく') < wake.index('引き継ぎを控える')
    assert '引き継ぎを控える' in body('常駐を見張る')
    # 頼んだ窓だけ。開くたびに外れる
    assert 'If m枠(槽).引き継ぐ And' in body('引き継ぎを控える') and '.引き継ぐ = False' in body('フォームを回す')
    # 窓を壊す・温めておくどの道でも、先に控えを外す（番地だけが窓に残らない）
    for name, after in (('枠を片付ける', 'DestroyWindow'), ('迷子の窓を閉じる', 'DestroyWindow'), ('受け口を外す', '便りの口を外す 槽')):
        assert body(name).index('控えを外す') < body(name).index(after)
    # 枠の値は、入れ物（皿・書き）と、開く間・さばく間だけ使う物のほかは全部写す
    fields = set(re.findall(r'(?m)^    (\S+) As ', src[src.index('Private Type TB_窓枠'):src.index('End Type', src.index('Private Type TB_窓枠'))]))
    copied = set(re.findall(r', \.(\w+)(?:\.\w+)?, 戻す', body('枠を写す')))
    assert fields - copied == {'皿', '書き', '操作の戻り', '操作の誤り', '閉じた', '初期JSON', '追送', '今の操作', '止め主'}
    ptrs = set(re.findall(r'(?m)^    (\S+) As LongPtr', src[src.index('Private Type TB_窓枠'):src.index('End Type', src.index('Private Type TB_窓枠'))]))
    assert ptrs <= set(re.findall(r'番地を写す 控え, "\w+", \.(\w+), 戻す', body('枠を写す')))    # 番地をそのまま辞書に入れると実行時エラー 458


def test_window_and_screen_never_call_into_vba():
    """窓や画面が VBA を直に呼び戻す所を作らない（VBA が止まった・消えた瞬間に呼ばれて Excel ごと落ちていた・2026-12-24d）"""
    import inspect
    src = wv2.turbo_runtime_source().replace('\r', '')
    def body(name):
        i = re.search(r'(?m)^(?:Public|Private) (?:Sub|Function) ' + name + r'\(', src).start()
        return src[i:re.compile(r'(?m)^End (?:Sub|Function)').search(src, i).end()]
    # VBA の番地を渡すのは、窓を作る間に 1 回だけ返ってくる物（環境・操作）だけ
    assert set(re.findall(r'AddressOf (\w+)', src)) == {'Turbo_InvokeEnv', 'Turbo_InvokeCtrl', 'Turbo_QI', 'Turbo_AddRef', 'Turbo_Release'}
    assert '"DefDlgProcW"' in src and '類型.lpfnWndProc = 素の受け手()' in src and '類型.cbWndExtra = 48' in src
    link, cut = body('受け口をつなぐ'), body('便りの口を外す')
    for name in ('tbsara', 'tbxl', 'tbwb'):
        assert f'TB_VT_WV2_ADD_HOST, StrPtr("{name}")' in link and f'TB_VT_WV2_REM_HOST, StrPtr("{name}")' in cut
    # 予約が残ったままブックを閉じると開き直す。期限を付け、外すときに消す
    assert cut.index('残る予約を消す 槽') < cut.index('Set m枠(槽).皿 = Nothing')
    assert 'await H.tbxl.OnTime(T, W, l)' in tb._TURBO_BAND
    assert '迷子の窓を閉じる' in body('完全に片付ける') and '迷子の窓を閉じる' in body('常駐を即さばく')
    assert tb.turbo_full_runtime_source().count('Private Function 画面の帯(') == 1
    # 窓口が As Object だと、中で止めてリセットしたとき Excel が黙って終わる
    info = {'caption': 'A', 'inside_width': 200, 'inside_height': 100}
    vba = tb.build_turbo_module('TB_A', 'AOpen', 'ADisp', 'a.html', 'A', info, [], '')[0]
    modern = tb.build_turbo_modern_module('TB_B', 'BOpen', 'BDisp', 'b.html', tb.sample_turbo_modern_spec())
    assert re.search(r'(?m)^Public Function ADisp\(.*\) As Variant\r?$', vba)
    assert re.search(r'(?m)^Public Function BDisp\(.*\) As Variant\r?$', modern)
    # 実射の道具も、WM_CLOSE でなく帯の × で閉じる
    assert '0x0010' not in inspect.getsource(tb._drive_live_turbo_session)


def test_shared_part_procs_live_once_in_the_runtime():
    """どのフォームにも同じ部品の手は TurboWV2 に 1 組だけ。フォームのモジュールに写しを持たせない（22 枚で 700 本ほど重なっていた・2026-12-24）"""
    info = {'caption': '甲', 'inside_width': 200, 'inside_height': 100}
    ctls = [{'name': n, 'type': t, 'caption': 'x', 'left': 1, 'top': 1, 'width': 50, 'height': 18, **k} for n, t, k in (
        ('lst', 'ListBox', {}), ('cmb', 'ComboBox', {}), ('txt', 'TextBox', {}), ('chk', 'CheckBox', {}), ('opt', 'OptionButton', {'group_name': 'g'}),
        ('lbl', 'Label', {}), ('btn', 'CommandButton', {}), ('spn', 'SpinButton', {}), ('mp', 'MultiPage', {'pages': [{'name': 'P1', 'caption': 'a'}]}),
        ('tab', 'TabStrip', {'tabs': [{'name': 'T1', 'caption': 'b'}]}))]
    code = '''Private Sub btn_Click()
    lst.AddItem "a": lst.RemoveItem 0: lst.List(0, 1) = "b": lst.ListIndex = 0: cmb.Clear: cmb.Value = "x": txt.Text = "y"
    chk.Value = True: opt.Value = True: lbl.BackColor = 5: Me.Controls("txt").Text = "z": Me.Width = 100: Me.Height = 90: Me.Left = 1
    tab.Tabs.Clear: tab.Tabs.Add "k", "題": MsgBox tab.Tabs(0).Caption & mp.Pages(0).Name & Me.Top & lst.ListCount & cmb & Me.Caption
End Sub
Private Sub cmb_Change()
End Sub
Private Sub txt_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 13 Then lst.List = Range("A1:B2").Value
End Sub
'''
    vba, _, _, _ = tb.build_turbo_module('TB_甲', '甲を開く', '甲の窓口', 'k.html', '甲', info, ctls, code)
    src = tb.turbo_full_runtime_source()
    public = {m.group(1): m.group(2) for m in re.finditer(r'(?m)^Public (?:Function|Sub) (TB_\w+)\((.*)\)', src)}
    own = set(re.findall(r'(?m)^(?:Public|Private) (?:Function|Sub) (TB_\w+)', vba))
    assert own <= {'TB_開く', 'TB_準備', 'TB_解放', 'TB_窓口名', 'TB_届ける', 'TB_初期化', 'TB_変わった', 'TB_頁切替', 'TB_部品値読む', 'TB_部品へ書く', 'TB_部品から読む', 'TB_閉じに行く'}
    assert not own & set(public)
    labels = {'TB_状', 'TB_状型', 'TB_準備済', 'TB_閉じる', 'TB_隠すのみ', 'TB_出した', 'TB_初期化中', 'TB_実行中', 'TB_選択中', 'TB_選択抜', 'TB_頁抜', 'TB_画面', 'TB_甲'}
    body = '\n'.join(re.sub(r'"[^"]*"', '""', ln).split("'", 1)[0] for ln in vba.split('\r\n')[1:])
    used = set(re.findall(r'(?<![\w.])TB_\w+', body)) - own - labels
    assert used and used <= set(public), used - set(public)          # 土台に無い手を呼んでいない
    # 引数の数が合っている（中身を受ける手は、いつも TB_状 を先頭に渡す）
    for name, args in public.items():
        if args.startswith('ByRef 状 As TB_状型'):
            for m in re.finditer(rf'(?<![\w.]){name}[ (]\s*(\w+)', body):
                assert m.group(1) == 'TB_状', (name, m.group(0))


def _work_form(code, **lst):
    """入力欄 2 つ・一覧・ボタンの小さなフォームを変換して (VBA, 印, HTML) を返す"""
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200}
    ctls = [{'name': n, 'type': t, 'caption': 'x', 'left': 5, 'top': 5 + i * 25, 'width': 90, 'height': 20, **k} for i, (n, t, k) in enumerate((
        ('txtQty', 'TextBox', {}), ('txtDate', 'TextBox', {}), ('lst', 'ListBox', lst), ('btnOK', 'CommandButton', {})))]
    vba, meta, out, _ = tb.build_turbo_module('TB_S', 'SOpen', 'SDisp', 's.html', 'S', info, ctls, code)
    return vba, meta, tb.build_turbo_html('試', info, out, meta)[0]


def test_keypress_result_and_exit_cancel_reach_the_screen():
    """KeyAscii の結果を画面が入れる（前は字が打てなかった）・Exit / BeforeUpdate の Cancel で欄に留まる"""
    vba, _, html = _work_form('''Private Sub txtQty_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0
End Sub
Private Sub txtDate_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Not IsDate(txtDate.Value) Then Cancel = True
End Sub
Private Sub txtDate_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    Cancel = True
End Sub
Private Sub lst_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
End Sub
''')
    assert 'txtQty_KeyPress キー\r\n            TB_状.差分("__keyctl") = "txtQty": TB_状.差分("__keyascii") = CStr(キー)' in vba
    assert '"__keyctl") = "lst"' not in vba
    assert 'txtDate_Exit 止め\r\n            If 止め Then TB_状.差分("__stay") = "txtDate"\r\n' in vba
    assert 'If 止め Then TB_状.差分("__stay") = "txtDate": TB_状.差分("__redo") = "1"' in vba
    # 既定のボタンが無い窓で、一覧の Enter を画面が止めると KeyPress が起きない（マクロフォームの Enter が効かなかった）
    assert "return on.dataset.kind !== 'CommandButton' && (isType(on) || !on.dataset.keypress);" in html
    assert 'function putKey(' in html and 'function stayAt(' in html and "addEventListener('blur', () => sendEvent(" not in html
    # 同じ操作から出た後の出来事（ボタンの Click など）は VBA が捨てる
    src = wv2.turbo_runtime_source()
    assert "'__g\\t' + gest" in html and 'If TB_補足(補足, "__g") = m枠(槽).止め番 Then GoTo 次の便り' in src
    assert src.index('止め番 Then GoTo 次の便り') < src.index('Set 返事 = 窓口を呼ぶ(槽, イベント名, 状態, 補足)')
    assert '        .止め番 = ""' in src


def test_multiselect_list_keeps_every_selected_row():
    """複数選択の一覧（Designer の設定・コードで決める形の両方）。1 行だけの一覧は前のまま"""
    code = '''Private Sub UserForm_Initialize()
    @SET@
    lst.List = Array("a", "b", "c")
    lst.Selected(0) = True
    lst.AddItem "z", 0
End Sub
Private Sub btnOK_Click()
    Dim i As Long
    For i = 0 To lst.ListCount - 1
        If lst.Selected(i) Then MsgBox lst.List(i)
    Next i
End Sub
Private Sub lst_Change()
End Sub
'''
    for text, kw, want in (("'", {'multi_select': 2}, '2'), ('lst.MultiSelect = fmMultiSelectMulti', {}, '1'),
                           ('With Me.lst: .MultiSelect = 1: End With', {}, None), ('With lst\n    .MultiSelect = fmMultiSelectExtended\n    End With', {}, '2')):
        if want is None:        # 1 行に詰めた With は開かない（前から）。落ちなければよい
            _work_form(code.replace('@SET@', text), **kw)
            continue
        vba, _, html = _work_form(code.replace('@SET@', text), **kw)
        assert f'data-multi="{want}"' in html
        assert 'If TB_複数か(TB_状, "lst", i) Then' in vba
        assert 'TB_変わった TB_複数選ぶ(TB_状, "lst", lst_並び, 0, CBool(True))' in vba
        assert 'TB_挿入 TB_状, "lst", lst_並び, lst_選び, "z", 0' in vba and 'TB_状.値("lst.__sel") = ""' in vba
    vba, _, html = _work_form(code.replace('@SET@', "'"), multi_select=0)
    assert 'data-multi="' not in html and 'TB_複数' not in vba and 'If (lst_選び = (i)) Then' in vba


def test_unload_asks_queryclose_and_change_errors_are_not_swallowed():
    """Unload Me はその場で QueryClose に聞く（Cancel なら閉じない）・_Change の中のエラーは表に出る"""
    vba, _, _ = _work_form('''Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If MsgBox("閉じますか", vbYesNo) = vbNo Then Cancel = True
End Sub
Private Sub UserForm_Terminate()
End Sub
Private Sub btnOK_Click()
    Unload Me: Exit Sub
End Sub
Private Sub txtQty_Change()
    MsgBox 100 / CLng(txtQty.Value)
End Sub
''')
    go = vba[vba.index('Private Sub TB_閉じに行く('):vba.index('Private Function TB_閉じるのを止めた(')]
    assert go.index('If TB_閉じるのを止めた(1) Then Exit Sub') < go.index('TB_閉じる = True')
    assert vba.count('UserForm_QueryClose 止め, 訳') == 1 and 'If TB_問い中 Then Exit Function' in vba
    assert 'TB_閉じに行く False: Exit Sub' in vba          # 後ろの文が If の中に入らない
    end = vba[vba.index('    If TB_閉じる Then\r\n'):]
    assert 'QueryClose' not in end[:end.index('End Function')] and 'UserForm_Terminate' in end[:end.index('End Function')]
    fix = vba[vba.index('TB_選択抜:'):]
    assert fix.index('誤り番 = Err.Number') < fix.index('Replace(TB_選択中') < fix.index('Err.Raise 誤り番')


def test_form_click_keydown_wired_and_other_events_reported():
    """UserForm_Click / KeyDown は画面につなぐ。つなぐ先の無い出来事は印に残して返事で知らせる"""
    vba, meta, html = _work_form('''Private Sub UserForm_Click()
    MsgBox 1
End Sub
Private Sub UserForm_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    If KeyCode = 27 Then Unload Me
End Sub
Private Sub UserForm_Resize()
    MsgBox 2
End Sub
Private Sub txtQty_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    MsgBox 3
End Sub
Private Sub lst_Change()
End Sub
Private Sub lst_Click()
End Sub
''')
    assert 'data-click="UserForm_Click" data-formkey="UserForm_KeyDown"' in html
    assert 'Case "userform_click"' in vba and 'UserForm_KeyDown キー, シフト' in vba
    assert meta['__form__']['lost'] == ['UserForm_Resize']
    # 一覧を人が選んだときも Change → Click（前は Click だけ）
    pick = html[html.index('function selectListBox('):html.index('function pickMulti(')]
    assert pick.index('rowEvent(el, el.dataset.change)') < pick.index('rowEvent(el, el.dataset.click)')


def test_column_rowsource_spin_and_for_each_controls():
    """.Column・.RowSource・SpinButton の Min/Max・For Each In Me.Controls を変換する"""
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200}
    ctls = [{'name': n, 'type': t, 'caption': 'x', 'left': 5, 'top': 5, 'width': 90, 'height': 20, **k} for n, t, k in (
        ('fra', 'Frame', {}), ('txt', 'TextBox', {'parent': 'fra'}), ('lst', 'ListBox', {}), ('spn', 'SpinButton', {'max': 9}), ('btn', 'CommandButton', {}))]
    code = '''Private Sub btn_Click()
    Dim c As MSForms.Control, n As Long
    For Each c In Me.Controls
        If TypeName(c) = "TextBox" Then c.Value = ""
        If TypeOf c Is MSForms.ListBox Then c.Clear
        With c
            .Enabled = False
        End With
    Next c
    For Each c In fra.Controls: MsgBox c.Name & c.Text: Next
    MsgBox lst.Column(1) & lst.Column(0, 2)
    lst.Column(1, 0) = "z"
    lst.RowSource = "A1:B3"
    MsgBox lst.RowSource
    spn.Max = 20: spn.Min = 1
    n = spn.Max + spn.SmallChange
End Sub
'''
    vba, _, _, _ = tb.build_turbo_module('TB_E', 'EOpen', 'EDisp', 'e.html', 'E', info, ctls, code)
    assert 'For Each c In Array("fra", "txt", "lst", "spn", "btn")' in vba and 'For Each c In Array("txt")' in vba
    assert 'c As Variant' in vba and '.性質("txt.__type") = "TextBox"' in vba
    assert 'TB_部品へ書く CStr(c), "Value", ""' in vba and 'TB_部品へ書く CStr(c), "Clear", ""' in vba
    assert 'TB_性質読む(TB_状, CStr(c) & ".__type") = "ListBox"' in vba and 'CStr(c) & ".Enabled"' in vba
    assert 'CStr(c) & TB_部品から読む(CStr(c), "Text")' in vba
    assert 'TB_列を読む(lst_並び, lst_選び, 1) & TB_列を読む(lst_並び, 2, 0)' in vba and 'TB_列書く TB_状, "lst", lst_並び, 0, 1, "z"' in vba
    assert 'TB_行元(TB_状, "lst", lst_並び, lst_選び, CStr("A1:B3"))' in vba and 'TB_性質読む(TB_状, "lst.RowSource")' in vba
    assert 'TB_性質書く TB_状, "spn.Max", CStr(20)' in vba and '.性質("spn.Max") = "9"' in vba
    assert 'CLng(Val(TB_性質読む(TB_状, "spn.SmallChange")))' in vba


def test_resolve_turbo_macro_finds_merged_module():
    class Cm:
        def __init__(self, t): self.t, self.CountOfLines = t, 1
        def Lines(self, a, b): return self.t
    class C:
        def __init__(self, n, t): self.Name, self.Type, self.CodeModule = n, 1, Cm(t)
    wb = type('W', (), {'Name': 'b.xlsm'})()
    wb.VBProject = type('P', (), {'VBComponents': [C('HTMLフォーム', 'Public Sub F_Calendarをターボで開く()\r\nEnd Sub')]})()
    assert tb._resolve_turbo_macro(wb, 'F_Calendar') == "'b.xlsm'!HTMLフォーム.F_Calendarをターボで開く"


def test_whole_column_list_and_page_controls():
    """引数なしの .Column / .List と MultiPage のページの .Controls"""
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200}
    base = {'caption': 'x', 'left': 5, 'top': 5, 'width': 90, 'height': 20}
    ctls = [dict(base, name=n, type=t, **k) for n, t, k in (
        ('mp', 'MultiPage', {'pages': [{'name': 'P1', 'caption': 'a'}, {'name': 'P2', 'caption': 'b'}]}),
        ('fra', 'Frame', {'parent': 'P1'}), ('txtA', 'TextBox', {'parent': 'fra'}), ('txtB', 'TextBox', {'parent': 'P2'}),
        ('lst', 'ListBox', {}), ('btn', 'CommandButton', {}))]
    code = '''Private Sub btn_Click()
    Dim c As Control, v, i As Long
    For Each c In Me.mp.Pages(0).Controls
        c.Visible = False
    Next
    For Each c In mp.Pages("P2").Controls: c.Value = "": Next
    For Each c In mp.SelectedItem.Controls
    Next
    For Each c In mp.Pages(i + 1).Controls
    Next
    v = lst.Column
    lst.Column = v
    v = lst.List
End Sub
'''
    vba, _, _, _ = tb.build_turbo_module('TB_F', 'FOpen', 'FDisp', 'f.html', 'F', info, ctls, code)
    assert 'Split(TB_性質読む(TB_状, "mp.__page" & TB_頁番号(mp_頁名, 0)), ",")' in vba
    assert 'TB_頁番号(mp_頁名, "P2")' in vba and 'TB_頁番号(mp_頁名, i + 1)' in vba
    assert '"mp.__page" & CLng(Val(TB_文字(TB_状, "mp")))' in vba
    assert '.性質("mp.__page0") = "fra,txtA"' in vba and '.性質("mp.__page1") = "txtB"' in vba
    assert 'v = TB_列行列(lst_並び)' in vba and 'lst_並び = TB_列行列から(v)' in vba and 'v = TB_行列(lst_並び)' in vba


def test_dynamic_controls_identity_and_list_positions_like_userform():
    """名前で指す読み書き・Name/TypeName/MatchFound・色・関数への部品の受け渡し・挿入と削除"""
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200}
    base = {'caption': 'x', 'left': 5, 'top': 5, 'width': 90, 'height': 20}
    ctls = [dict(base, name=n, type=t) for n, t in (
        ('txt1', 'TextBox'), ('chk1', 'CheckBox'), ('cbo', 'ComboBox'), ('lst', 'ListBox'), ('btn', 'CommandButton'))]
    code = '''Private Sub btn_Click()
    Dim o As Object, i As Long, v
    Set o = chk1
    o.Value = True
    v = Me.Controls("chk" & 1).Value
    Me.Controls("cbo").ListIndex = 2
    Me.Controls("lst").AddItem "a"
    v = TypeName(Me.Controls(i)) & Me.Controls(0).Name & Me.Controls.Count
    v = txt1.Name & TypeName(lst) & cbo.MatchFound
    v = txt1.BackColor
    lst.AddItem "z", 0
    lst.RemoveItem 0
    cbo.RemoveItem 0
    v = 判定(txt1)
End Sub
Private Function 判定(ByVal t As Object) As Boolean
    判定 = (t.Value = "a")
End Function
'''
    vba, _, _, _ = tb.build_turbo_module('TB_F', 'FOpen', 'FDisp', 'f.html', 'F', info, ctls, code)
    assert 'o = "chk1"' in vba and 'TB_部品へ書く CStr(o), "Value", (True)' in vba
    assert 'v = TB_部品から読む(CStr("chk" & 1), "Value")' in vba
    assert 'TB_部品へ書く CStr("cbo"), "ListIndex", (2)' in vba and 'TB_部品へ書く CStr("lst"), "AddItem", "a"' in vba
    assert 'TB_部品名(TB_状, i) & ".__type"' in vba and '.性質("__controls") = "txt1,chk1,cbo,lst,btn"' in vba
    assert 'v = "txt1" & "ListBox" & (cbo_選び >= 0)' in vba
    assert 'TB_色値(TB_性質読む(TB_状, "txt1.BackColor"))' in vba and '.性質("txt1.BackColor") = "-2147483643"' in vba
    assert 'TB_挿入 TB_状, "lst", lst_並び, lst_選び, "z", 0' in vba
    assert 'lst_並び, lst_選び, 0)' in vba and 'cbo_並び, cbo_選び, 0, True)' in vba
    assert 'Private Function 判定_txt1() As Boolean' in vba and '判定_txt1 = (' in vba


def test_passwordchar_masks_and_withevents_is_reported():
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200}
    base = {'caption': 'x', 'left': 5, 'top': 5, 'width': 90, 'height': 20}
    ctls = [dict(base, name=n, type=t) for n, t in (('txt', 'TextBox'), ('btn', 'CommandButton'))]
    code = '''Private WithEvents mApp As Application
Private Sub UserForm_Initialize()
    txt.PasswordChar = "*"
End Sub
Private Sub btn_Click()
    If txt.PasswordChar = "*" Then txt.PasswordChar = ""
End Sub
Private Sub mApp_SheetActivate(ByVal sh As Object)
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_F', 'FOpen', 'FDisp', 'f.html', 'F', info, ctls, code)
    html, _, _ = tb.build_turbo_html('試', info, ctls_out, meta)
    assert 'type="password"' in html
    assert 'TB_性質書く TB_状, "txt.PasswordChar", CStr("")' in vba and 'TB_性質読む(TB_状, "txt.PasswordChar") = "*"' in vba
    assert not meta['__form__'].get('lost')


def test_application_events_are_received_through_a_class():
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200}
    base = {'caption': 'x', 'left': 5, 'top': 5, 'width': 90, 'height': 20}
    ctls = [dict(base, name=n, type=t) for n, t in (('txt', 'TextBox'), ('btn', 'CommandButton'))]
    code = '''Private WithEvents mApp As Application, mCount As Long
Private WithEvents mLab As MSForms.Label
Private Sub UserForm_Initialize()
    Set mApp = Application
End Sub
Private Sub mApp_SheetActivate(ByVal sh As Object)
    txt.Text = "mApp " & mApp.Name
End Sub
Private Sub mLab_Click()
End Sub
'''
    vba, meta, ctls_out, _ = tb.build_turbo_module('TB_F', 'FOpen', 'FDisp', 'f.html', 'F', info, ctls, code)
    name, source = meta['__form__']['event_class']
    assert name == 'TBE_F' and 'Public WithEvents mApp As Application' in source
    assert 'Private Sub mApp_SheetActivate(ByVal sh As Object)\r\n    TB_F.TB_受け_mApp_SheetActivate sh\r\nEnd Sub' in source
    assert 'Set TB_受け口 = New TBE_F' in vba and 'Set TB_受け口.mApp = Application' in vba
    assert '"mApp " & TB_受け口.mApp.Name' in vba
    assert 'Public Sub TB_受け_mApp_SheetActivate(ByVal sh As Object)' in vba and 'Private mCount As Long' in vba
    assert meta['__form__']['lost'] == ['mLab_Click']
    html, _, _ = tb.build_turbo_html('試', info, ctls_out, meta)
    assert 'data-sync="1"' in html


def _modern_spec(items, buttons=None, **main):
    return {'name': 'a', 'title': 'a', 'main': dict({'layout': 'stack', 'items': items}, **main),
            'footer': {'buttons': buttons or [{'name': 'btnSave', 'caption': '保存', 'default': True}, {'name': 'btnClose', 'caption': '閉じる', 'cancel': True}]}}


def test_turbo_build_spec_mistakes_are_named_with_their_place():
    """設計図の間違いは、黙って文字の欄に変えたりせず、場所を付けて返す"""
    for tpl in ('split', 'grid', 'stack', 'sidebar', 'wizard'):
        assert tb.check_turbo_modern_spec(tb.sample_turbo_modern_spec(tpl)) == []
    bad = tb.check_turbo_modern_spec(_modern_spec([
        {'type': 'txet', 'name': 'a1'}, {'type': 'text', 'name': '会社 名'}, {'type': 'text', 'label': '名無し'},
        {'type': 'text', 'name': 'A1'}, {'type': 'select', 'name': 's', 'options': 'あいう'},
        {'type': 'select', 'name': 's2', 'options': ['x'], 'value': 'y'}, {'type': 'textarea', 'name': 't', 'rows': '三'}],
        buttons=[{'name': 'a1', 'caption': '保存'}, {'caption': '名無し'}]))
    text = '\n'.join(bad)
    for part in ('main.items の 1 番目（a1）: 種類「txet」', 'main.items の 2 番目（会社 名）', 'main.items の 3 番目（名無し）: 名前が空',
                 'main.items の 4 番目（A1）: 名前「A1」は main.items の 1 番目', 'の options: [ ] の並び', '初期値「y」が options に', 'rows は数で',
                 'footer.buttons の 1 番目（a1）', 'footer.buttons の 2 番目（名無し）: 名前が空'):
        assert part in text, part
    assert '画面に出ません' in tb.check_turbo_modern_spec(_modern_spec(
        [{'type': 'text', 'name': 'x'}], layout='wizard', steps=[{'items': [{'type': 'text', 'name': 'y'}]}]))[0]


def test_turbo_build_initial_values_and_no_false_done_message():
    spec = _modern_spec([{'type': 'select', 'name': 's', 'options': ['い', 'ろ'], 'value': 'ろ'},
                         {'type': 'textarea', 'name': 't', 'value': '\n<b>'}, {'type': 'text', 'name': 'n', 'value': 0}])
    html, _, _ = tb.build_turbo_modern_html(spec)
    assert '<option value="ろ" selected>' in html and '<option value="い">' in html
    assert '>\n\n&lt;b&gt;</textarea>' in html and 'value="0"' in html
    vba = tb.build_turbo_modern_module('TB_a', 'aOpen', 'aDisp', 'a.html', spec)
    assert '保存しました' not in vba and '「保存」の処理はまだ書かれていません（btnSave_Click）' in vba


def test_turbo_build_more_parts():
    """日付・数・ラジオ・候補つき入力・パスワードと、初めから使えない・見えない部品"""
    items = [{'type': 'date', 'name': 'd', 'value': '2026-04-01'}, {'type': 'date', 'name': 'd2', 'value': '今日'}, {'type': 'number', 'name': 'n', 'value': 0, 'enabled': False},
             {'type': 'radio', 'name': 'r', 'options': ['い', 'ろ'], 'value': 'ろ', 'required': True}, {'type': 'combo', 'name': 'c', 'options': ['"a"', 'b']},
             {'type': 'password', 'name': 'p', 'visible': False}]
    spec = _modern_spec(items)
    assert tb.check_turbo_modern_spec(spec) == []
    html, _, _ = tb.build_turbo_modern_html(spec)
    assert 'data-fmt="date"' in html and 'value="2026/4/1"' in html and '<input type="password"' in html
    assert '<input type="radio" name="r" value="ろ" checked>' in html and html.count(' checked>') == 1
    assert 'data-combo="[&quot;\\&quot;a\\&quot;&quot;, &quot;b&quot;]"' in html
    first = json.loads(re.search(r'id="tbm-first">(.*?)</script>', html).group(1))
    assert first == {'n.__enabled': '0', 'p.__visible': '0', '__today': ['d2']}
    assert 'id="tbm-first"' not in tb.build_turbo_modern_html(_modern_spec([{'type': 'text', 'name': 'x'}]))[0]
    vba = tb.build_turbo_modern_module('TB_a', 'aOpen', 'aDisp', 'a.html', spec)
    assert all(f'Private Sub {n}_Change()' in vba for n in ('d', 'n', 'r', 'c', 'p')) and 'Sub TB_使える(' in vba and 'Sub TB_見せる(' in vba
    bad = '\n'.join(tb.check_turbo_modern_spec(_modern_spec([
        {'type': 'date', 'name': 'a', 'value': '2026/2/30'}, {'type': 'number', 'name': 'b', 'value': '三'}, {'type': 'radio', 'name': 'c'},
        {'type': 'radio', 'name': 'd', 'options': ['x'], 'value': 'y'}])))
    assert '「2026/2/30」は日付ではありません' in bad and '「三」は数ではありません' in bad and 'options に選ぶ字' in bad and '初期値「y」が options に' in bad


def test_turbo_build_again_keeps_what_the_user_wrote():
    """作り直しても、書き足した処理・宣言・ショートカットキーが残る。触っていない所は新しい設計図の物になる"""
    make = lambda spec: tb.build_turbo_modern_module('TB_a', 'aOpen', 'aDisp', 'a.html', spec)
    first = _modern_spec([{'type': 'text', 'name': 'x'}, {'type': 'text', 'name': 'gone'}, {'type': 'text', 'name': 'idle'}, {'type': 'listbox', 'name': 'lst'}])
    first['sample_items'] = ['1\t2']
    old = make(first)
    same, info = tb.merge_modern_module(old, old, 'aOpen')
    assert same.rstrip() == old.rstrip() and info == {'kept': [], 'orphan': [], 'decls': 0, 'reset': []}
    old = old.replace('Option Explicit\r\n', 'Option Explicit\r\nOption Compare Text\r\n', 1)
    old = old.replace('Private TB_閉じる As Boolean\r\n', 'Private TB_閉じる As Boolean\r\nPrivate 件数 As Long\r\n', 1)
    old = old.replace('Public Sub aOpen()\r\n', 'Public Sub aOpen()\r\nAttribute aOpen.VB_ProcData.VB_Invoke_Func = "q\\n14"\r\n', 1)
    old = old.replace('Private Sub btnSave_Click()\r\n    TB_通知', "' 保存の本体\r\nPrivate Sub btnSave_Click()\r\n    書き込む\r\n    TB_通知", 1)
    old = old.replace("    ' gone_Change の処理をここに記述してください", '    件数 = 1')
    old += '\r\nPrivate Sub 書き込む()\r\n    Range("A1").Value = TB_文字("x")\r\nEnd Sub\r\n'
    second = _modern_spec([{'type': 'text', 'name': 'x'}, {'type': 'text', 'name': 'added'}, {'type': 'listbox', 'name': 'lst'}])
    second['sample_items'] = ['3\t4']
    src, info = tb.merge_modern_module(make(second), old, 'aOpen')
    assert info == {'kept': ['btnSave_Click', '書き込む'], 'orphan': ['gone_Change'], 'decls': 2, 'reset': []}
    assert "' 保存の本体\r\nPrivate Sub btnSave_Click()\r\n    書き込む\r\n" in src and src.count('Sub btnSave_Click()') == 1
    assert 'Option Explicit\r\nOption Compare Text\r\n' in src and src.count('Private 件数 As Long') == 1
    assert 'Public Sub aOpen()\r\nAttribute aOpen.VB_ProcData' in src and 'Private Sub added_Change()' in src
    assert 'idle_Change' not in src and '件数 = 1' in src and '"3" & vbTab & "4"' in src and '"1" & vbTab' not in src
    again, info2 = tb.merge_modern_module(make(second), src, 'aOpen')
    assert again == src and info2['kept'] == info['kept']
    # 道具が持つ手続きに書き足した分は、黙って消さずに知らせる
    _, info3 = tb.merge_modern_module(make(second), src.replace('    モダン初期化\r\n', '    モダン初期化\r\n    件数 = 2\r\n', 1), 'aOpen')
    assert info3['reset'] == ['aOpen']


def _table_shape(table=None):
    def f(header, offset, control, kind, **k):
        return dict({'header': header, 'name': header, 'offset': offset, 'required': False, 'items': [], 'list_cell': None,
                     'default_today': False, 'true': '', 'false': '', 'control': control, 'kind': kind}, **k)
    heads = ['No.', '日付', '納期', '区分', '品 名', '品_名', '単価', '済']
    return {'sheet': '注文 "表"', 'code_name': 'Sheet1', 'table': table, 'address': 'A3:H9', 'header_row': 3, 'first_col': 1, 'last_col': 8,
            'data_n': 5, 'total_row': None, 'label': None, 'formulas': [], 'protected': False,
            'values': {5: ['a\nb'], 6: [1001.0, 1002.0], 7: [10.0]},
            'columns': [{'offset': i, 'header': h, 'kind': '形:#,##0' if h == '単価' else '文字', 'right': h == '単価', 'texts': []} for i, h in enumerate(heads, 1)],
            'fields': [f('No.', 1, 'auto', '番号'), f('日付', 2, 'date', '日付', required=True), f('納期', 3, 'date', '日付'),
                       f('区分', 4, 'select', '文字', items=['新規', '継続']), f('品 名', 5, 'text', '文字'), f('品_名', 6, 'text', '文字'),
                       f('単価', 7, 'number', '数'), f('済', 8, 'checkbox', '真偽', true='○')]}


def test_turbo_from_table_design_and_module():
    """表の見立てから、検索・追加・修正のフォームの設計図とモジュールができる"""
    for table in (None, '注文表'):
        spec, code, fields = tb.table_form_design(_table_shape(table), '注文')
        assert tb.check_turbo_modern_spec(spec) == []
        names = [it['name'] for it in spec['main']['items']]
        assert names == ['lst一覧', 'txt日付', 'txt納期', 'cmb区分', 'txt品_名', 'txt品_名_2', 'txt単価', 'chk済']
        assert [f['start'] for f in fields][1:4] == ['今日', '', '選ぶ']          # 今日を入れるのは最初の日付だけ
        assert [f['kind'] for f in fields][4:6] == ['文章', '文字か数']
        src = tb.build_turbo_modern_module('TB_注文', 'aOpen', 'aDisp', 'a.html', spec, code=code)
        src.encode('cp932')
        procs = [n for _k, n, _ls in tb._split_bas(src)[1]]
        assert len(procs) == len({n.lower() for n in procs}) and {'btnSave_Click', '表の次の行', '行の範囲', '次の番号'} <= set(procs)
        assert 'まだ書かれていません' not in src and 'シートの名前 = "注文 ""表"""' in src
        assert max(len(ln.encode('cp932')) for ln in src.split('\r\n')) < 1000
        html, _, _ = tb.build_turbo_modern_html(spec)
        assert 'data-keep-sel="1"' in html and 'data-show-cols="5"' in html and 'data-ctl="lblMode" data-kind="Label"' in html


def test_turbo_from_table_again_follows_the_table_and_keeps_edits():
    make = lambda shape: (lambda s, c, _f: tb.build_turbo_modern_module('TB_注文', 'aOpen', 'aDisp', 'a.html', s, code=c))(*tb.table_form_design(shape, '注文'))
    old = make(_table_shape())
    _, info = tb.merge_modern_module(old, old, 'aOpen')
    assert info == {'kept': [], 'orphan': [], 'decls': 0, 'reset': []}
    moved = _table_shape()
    moved.update(header_row=7)
    mine = old.replace('    TB_エラー消す\r\n    Set シート = 表の場所()', '    Beep\r\n    TB_エラー消す\r\n    Set シート = 表の場所()', 1)
    assert mine != old
    src, info = tb.merge_modern_module(make(moved), mine, 'aOpen')
    assert info == {'kept': ['btnSave_Click'], 'orphan': [], 'decls': 0, 'reset': []}
    assert '    Beep\r\n' in src and '見出しの行 = 7:' in src and '見出しの行 = 3:' not in src
    # 表の形の控えは、手を入れてあっても新しい表に合わせ、置き換えたことを知らせる
    src, info = tb.merge_modern_module(make(moved), old.replace('見出しの行 = 3:', '見出しの行 = 4:'), 'aOpen')
    assert info['reset'] == ['TB_表の用意'] and '見出しの行 = 7:' in src


def test_screen_script_is_one_and_the_runtime_holds_it():
    """画面の動きは 1 本。直接作るフォームのモジュールも、動きを自分で持たず TurboWV2 の物を使う"""
    js = tb._TURBO_JS
    assert not hasattr(tb, '_TURBO_MODERN_JS')
    assert "document.querySelector('.tbm-app') ? builtScreen() : copiedScreen()" in js
    for name in ('post', 'byName', 'collectState', 'sendEvent', 'pressCancel', 'listStep', 'typing', 'effBg'):
        assert js.count(f'function {name}(') == 1, name
    assert js.count('window.__turboApply = ') == js.count('window.__turboReady = true;') == 1
    spec = tb.sample_turbo_modern_spec('grid')
    html, _, _ = tb.build_turbo_modern_html(spec)
    src = tb.embed_turbo_screen(tb.build_turbo_modern_module('TB_a', 'aOpen', 'aDisp', 'a.html', spec), 'a.html', html)
    assert 'TurboWV2.画面の動き()' in src and 'function sendEvent' not in src
    # 灰色の地をテーマの付いたフォームに入れても、画面の動きが止まらない（const に入れ直していた）
    body = js[js.index('function applyProp('):]
    assert "let s = String(val ?? '')" in body[:200]


def _uf(code, *ctls, info=None):
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200, **(info or {})}
    ctls = [{'name': n, 'type': k, 'left': 5, 'top': 5, 'width': 90, 'height': 20, **kw} for n, k, kw in ctls]
    vba, meta, ctls, _ = tb.build_turbo_module('TB_S', 'SOpen', 'SDisp', 's.html', 'S', info, ctls, code)
    return vba, meta, tb.build_turbo_html('試', info, ctls, meta)[0]


def test_scrollbar_is_drawn_and_wired():
    """スクロールバーは消えず、Change・Scroll・Min/Max/SmallChange/LargeChange・値が通る"""
    vba, meta, html = _uf('''Private Sub sb_Change()
    lbl.Caption = sb.Value
End Sub
Private Sub sb_Scroll()
    lbl.Caption = sb & "/" & sb.LargeChange
End Sub
Private Sub UserForm_Initialize()
    sb.Max = 50: sb.LargeChange = 5
    sb.Value = 7
End Sub''', ('sb', 'ScrollBar', {'min': 0, 'max': 200, 'large_change': 10, 'value': 3}), ('lbl', 'Label', {}))
    el = html[html.index('data-ctl="sb"') - 120:]
    assert 'data-kind="ScrollBar" data-val="3" data-min="0" data-max="200" data-step="1" data-large="10"' in el
    assert 'data-change="sb_Change"' in el and 'data-scroll="sb_Scroll"' in el and 'tb-sb horiz' in el
    assert 'TB_性質書く TB_状, "sb.LargeChange", CStr(5)' in vba and '.性質("sb.LargeChange") = "10"' in vba
    assert 'CLng(Val(TB_文字(TB_状, "sb")))' in vba and '"sb", CStr(7)' in vba
    assert not meta.get('__form__', {}).get('lost')


def test_image_picture_static_and_loadpicture():
    """Image は絵ごと写り、LoadPicture・ほかの部品の絵・Nothing・大きさの合わせ方が通る"""
    pic = {'src': 'data:image/png;base64,AAAA', 'w': 40, 'h': 30}
    vba, _, html = _uf('''Private Sub img1_Click()
    img1.Picture = LoadPicture(ThisWorkbook.Path & "\\a.jpg")
    Set img2.Picture = LoadPicture("")
    img2.Picture = img1.Picture
    Set img2.Picture = Nothing
    Me.Controls("img" & 2).Picture = LoadPicture(ファイル名(1))
    img1.PictureSizeMode = fmPictureSizeModeZoom
    With img2
        .Picture = 作った絵()
    End With
    If img2.Picture Is Nothing Then MsgBox "無"
End Sub''', ('img1', 'Image', {'picture': pic, 'picture_size': 1, 'picture_align': 2, 'border_style': 1}), ('img2', 'Image', {}),
        ('btn', 'CommandButton', {'caption': '保存', 'picture': pic, 'picture_position': 1}))
    assert 'data-kind="Image" data-click="img1_Click"' in html
    assert 'background-image:url(data:image/png;base64,AAAA);background-size:100% 100%;background-position:center' in html
    assert 'background-size:40px 30px;background-position:6px center' in html and 'padding-left:48px">保存</span>' in html
    assert 'TB_性質書く TB_状, "img1.Picture", TB_絵ファイル(CStr(ThisWorkbook.Path & "\\a.jpg"))' in vba
    assert 'TB_性質書く TB_状, "img2.Picture", TB_絵ファイル(CStr(""))' in vba
    assert 'TB_性質書く TB_状, "img2.Picture", TB_性質読む(TB_状, "img1.Picture")' in vba
    assert 'TB_性質書く TB_状, "img2.Picture", ""' in vba
    assert '& ".Picture", TB_絵ファイル(CStr(ファイル名(1)))' in vba
    assert 'TB_性質書く TB_状, "img1.PictureSizeMode", CStr(3)' in vba
    assert 'TB_性質書く TB_状, "img2.Picture", TB_絵文字(作った絵())' in vba
    assert 'If (TB_性質読む(TB_状, "img2.Picture") = "") Then' in vba
    assert '.性質("img1.Picture") = "@img1"' in vba


def test_column_widths_and_count_set_in_code():
    """コードで決めた ColumnWidths・ColumnCount が画面に届く（前は省いていた）"""
    vba, _, html = _uf('''Private Sub UserForm_Initialize()
    lst.ColumnCount = 3: lst.ColumnWidths = "0;50 pt;2 cm"
    Me.Controls("cmb").ColumnWidths = "0;80"
    MsgBox lst.ColumnCount + 1
End Sub''', ('lst', 'ListBox', {'column_count': 1}), ('cmb', 'ComboBox', {'column_count': 2, 'column_widths': '0 pt;60 pt'}))
    assert 'TB_性質書く TB_状, "lst.ColumnCount", CStr(3)' in vba and 'TB_性質書く TB_状, "lst.ColumnWidths", CStr("0;50 pt;2 cm")' in vba
    assert '".ColumnWidths", CStr("0;80")' in vba and 'Turbo省略' not in vba
    assert 'CDbl(Val(TB_性質読む(TB_状, "lst.ColumnCount")))' in vba and '.性質("lst.ColumnCount") = "1"' in vba
    assert 'data-colcount="1"' in html and 'data-colcount="2" data-colwidths="0,80"' in html


def test_picture_data_url_shrinks_to_what_is_seen(tmp_path):
    from PIL import Image
    p = tmp_path / 'a.bmp'
    Image.effect_noise((900, 600), 60).convert('RGB').save(p)
    url = tb._picture_data_url(str(p), (900, 600), [90, 60], 1)
    assert url.startswith('data:image/jpeg;base64,') and len(url) < 40000
    im = Image.new('RGBA', (32, 32), (0, 0, 0, 0))
    im.save(p, 'PNG')
    assert tb._picture_data_url(str(p), (32, 32), [90, 60], 0).startswith('data:image/png;base64,')


def test_picture_note_only_for_real_pictures():
    """絵を貼っていないチェック欄を「写せなかった絵」と数えない。貼ってある物だけ知らせる"""
    sizes = {'無地': '', '絵つき': '1000 1000'}

    class App:
        def Run(self, macro, obj, path):
            return sizes[obj]

    wb = type('B', (), {'Name': 'a.xlsm', 'Application': App()})()
    ctl = [{'name': n, 'type': 'CheckBox', 'width': 50, 'height': 20} for n in ('chk無地', 'chk絵つき')]
    info = {'pictures': {'chk無地': '無地', 'chk絵つき': '絵つき'}}
    assert tb.load_form_pictures(wb, info, ctl) == ['chk絵つき']


def test_tone_table_and_picker_are_in_the_runtime():
    """題の帯から 8 色を選べて、選んだ色を覚えて次の窓にも渡す"""
    table = json.loads(tb.turbo_tone_table())
    assert len(table) == 8 and all(len(v['c']) == 7 for v in table.values())
    assert all(tuple(v['c']) == tb._TURBO_THEMES[k]['tint'] for k, v in table.items())
    src = tb.turbo_full_runtime_source()
    assert src.count('Private Function 配色の表(') == 1 and src.count('Private Sub 配色を替える(') == 1
    assert 'SaveSetting "TurboWV2", "画面", "配色", 名' in src and 'GetSetting("TurboWV2", "画面", "配色", "")' in src
    assert "say('TONE\\t' + k)" in tb._TURBO_BAND and 'window.__turboTone = name' in tb._TURBO_JS


def test_no_busy_ring_while_opening():
    """開いてから閉じるまで矢印のままにし、閉じたら（出せなかったときも）元の形へ戻す"""
    src = wv2.turbo_runtime_source()
    run = src[src.index('Public Function フォームを実行('):]; run = run[:run.index('End Function')]
    assert run.index('くるくるを止める') < run.index('フォームを回す(') < run.index('くるくるを戻す')
    show = src[src.index('Private Sub 窓を見せる('):]
    assert 'くるくるを戻す' not in show[:show.index('End Sub')]
    down = src[src.index('Private Sub 常駐を下ろす('):]
    assert 'くるくるを戻す' in down[:down.index('End Sub')]
    back = src[src.index('Public Function くるくるを戻す('):]; back = back[:back.index('End Function')]
    assert back.index('And Not m枠(槽).閉じた Then Exit Function') < back.index('Application.Cursor = m前の矢印') < back.rindex('SetCursor')
    assert src.count('Application.Cursor = 1 ') == 2 and src.count('Application.Cursor = m前の矢印') == 1


def test_font_up_only_changes_how_it_looks():
    """--font-up は body の印だけ。部品に書く字の大きさは元のまま"""
    info = {'inside_width': 200, 'inside_height': 100}
    ctls = [{'name': 'a', 'type': 'Label', 'caption': '字', 'left': 0, 'top': 0, 'width': 50, 'height': 20, 'font_size': 9}]
    plain = tb.build_turbo_html('t', info, ctls, {})[0]
    big = tb.build_turbo_html('t', info, ctls, {}, font_up=1)[0]
    assert ' data-fontup="1"' in big and ' data-fontup=' not in plain
    assert big.replace(' data-fontup="1"', '') == plain


def test_form_variables_start_fresh_each_time_it_is_loaded():
    """元のフォームは Unload で変数も消える。標準モジュールの変数は残るので、読み込むたびに戻す（前の一覧を出し続けた・2026-12-25）"""
    got = '\n'.join(tb._reset_var_lines(['Option Explicit', 'Private Const K As Long = 3', 'Private Type 組', '    a As Long', 'End Type',
        'Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal ms As Long)', 'Private WithEvents app As Application',
        'Private 名() As String, 数 As Long, 読んだ As Boolean   \' 覚え', 'Public 文 As String, n%', 'Dim 物 As Object, 積み As New Collection',
        'Private v, w As Variant', 'Private x As 組', 'Private 表(1 To 3) As Long, _', '    日 As Date']))
    for want in ('Erase 名', '数 = 0', '読んだ = False', '文 = ""', 'n = 0', 'Set 物 = Nothing', 'Set 積み = Nothing', 'v = Empty', 'w = Empty',
                 'Dim 空1 As 組', 'x = 空1', 'Erase 表', '日 = 0'):
        assert want in got, want
    assert 'K' not in got and 'Sleep' not in got and 'app' not in got and 'a = 0' not in got
    vba, _, _ = _work_form('Private 覚え As Long\nPrivate Sub UserForm_Initialize()\n    覚え = 覚え + 1\nEnd Sub\n')
    assert 'Private Sub TB_初期化()\r\n    TB_変数を戻す\r\n' in vba and '    覚え = 0\r\n' in vba


_PROPS_CTLS = [{'name': n, 'type': t, 'caption': 'x', 'left': 5, 'top': 5, 'width': 90, 'height': 20, 'tab_index': i, **k} for i, (n, t, k) in enumerate((
    ('txt', 'TextBox', {}), ('lst', 'ListBox', {}), ('mp', 'MultiPage', {'pages': [{'name': 'P1', 'caption': 'a'}, {'name': 'P2', 'caption': 'b'}]}),
    ('b1', 'CommandButton', {'default': True}), ('b2', 'CommandButton', {'tab_stop': False})))]


def test_doevents_additem_selection_and_props_are_translated():
    """途中の表示（DoEvents）・1 行ずつの追加・選んだ字・頁の表示・Move・ActiveControl を変換し、残った行は知らせる"""
    code = '''Private Sub b1_Click()
    Dim i As Long
    For i = 1 To 3
        lst.AddItem "x" & i
        DoEvents
    Next i
    b2.Default = True
    txt.SelStart = 1: txt.SelLength = 2
    MsgBox txt.SelText & txt.MaxLength
    mp.Pages(1).Visible = False
    txt.Move 10, 20
    If Me.ActiveControl.Name = "txt" Then Beep
    MsgBox lst.BoundColumn
End Sub
'''
    vba, meta, _, _ = tb.build_turbo_module('TB_E', 'EOpen', 'EDisp', 'e.html', 'E', {'caption': '試', 'inside_width': 240, 'inside_height': 200}, _PROPS_CTLS, code)
    body = vba[vba.index('Sub b1_Click'):]
    body = body[:body.index('End Sub')]
    assert 'TB_追加 TB_状, "lst", lst_並び, "x" & i' in body
    assert 'TB_進める' in body and 'DoEvents' not in body and 'Private Sub TB_進める()' in vba
    assert 'TB_性質書く TB_状, "b2.Default", IIf(True, "1", "0")' in body
    assert 'TB_選ぶ範囲 TB_状, "txt", "SelStart", 1' in body and 'TB_選び字(TB_状, "txt")' in body
    assert '"mp.__pv" & TB_頁番号(mp_頁名, 1)' in body
    assert '"txt.Left", CStr(10)' in body and '"txt.Top", CStr(20)' in body
    assert 'TB_文字(TB_状, "_form.Active") = "txt"' in body
    assert "' [通らない] MsgBox lst.BoundColumn" in body and meta['__form__']['left'] == [('b1_Click', 'MsgBox lst.BoundColumn')]


def test_only_one_default_button_in_runtime():
    """Default と Cancel はフォームに 1 つだけ。True を書くと、ほかのボタンは False になる"""
    src = tb.turbo_full_runtime_source()
    body = src[src.index('Public Sub TB_性質書く('):]
    body = body[:body.index('End Sub')]
    assert '尾 = "Default" Or 尾 = "Cancel"' in body and '状.性質(他) = "0"' in body


def test_screen_info_keeps_tab_order_and_js_skips_unfocusable():
    """Tab の順を画面に持たせ、印を置けない部品（見出しの無いタブ）では止まらず次へ進む"""
    info = json.loads(re.search(r'id="tbinfo">(.*)</script>', tb._screen_info(_PROPS_CTLS)).group(1))
    assert info['tab'] == ['txt', 'lst', 'mp', 'b1', 'b2']
    assert 'if (focusCtl(el, !first)) return true;' in tb._TURBO_JS
    assert "!(e.ctrlKey && e.target?.tagName === 'INPUT'" in tb._TURBO_JS


def test_arrow_keys_move_between_buttons():
    """ボタンの上の矢印キーは、その向きのボタンへ印を移す（無ければ順番の前後へ）"""
    assert 'arrowBtn(on, e.keyCode)' in tb._TURBO_JS
    assert 'if (best) focusCtl(best, true); else step(d, on);' in tb._TURBO_JS


def test_window_place_is_remembered_per_form():
    """窓の位置: 使う人が動かしたときだけ、ブックとフォームごとに控える。コードが決めた所が先・画面の外なら使わない"""
    src = wv2.turbo_runtime_source()
    keep = src[src.index('Private Sub 位置を覚える('):src.index('Private Function 前の所を使う(')]
    assert '枠.Left = m枠(槽).出した左 And 枠.Top = m枠(槽).出した上 Then Exit Sub' in keep and '位置の札(m枠(槽).窓口)' in keep and 'GetDpiForWindow' in keep
    use = src[src.index('Private Function 前の所を使う('):src.index('Private Function モニタ作業枠(')]
    assert use.index('Len(m枠(槽).置き左) > 0') < use.index('GetSetting(') < use.index('MonitorFromRect(帯, 0)')
    assert src.count('            位置を覚える 槽') == 2      # 隠すとき・壊すとき


def test_long_list_gets_a_find_bar_unless_the_form_has_its_own():
    """長い一覧の絞り込み欄。自分で検索欄を持つ一覧（字の欄の Change が、呼んだ先も含めて中身に触る）には出さない"""
    code = '''Private Sub txtA_Change()
    出し直す
End Sub
Private Sub 出し直す()
    With lst1
        .Clear
    End With
End Sub
Private Sub txtB_Change()
    If lst2.ListIndex >= 0 Then lbl.Caption = txtB.Text
End Sub
Private Sub cmbAddin_Change()
    lst2.Clear
End Sub
Private Sub cmbSearch_Change()
    lst3.List = Array("a")
End Sub
'''
    ctls = [('txtA', 'TextBox', {}), ('txtB', 'TextBox', {}), ('lbl', 'Label', {'caption': ''}), ('cmbAddin', 'ComboBox', {}), ('cmbSearch', 'ComboBox', {}),
            ('lst1', 'ListBox', {}), ('lst2', 'ListBox', {}), ('lst3', 'ListBox', {})]
    html = _uf(code, *ctls)[2]
    has = {n: 'data-find="0"' in re.search(rf'<div[^>]*data-ctl="{n}"[^>]*>', html).group(0) for n in ('lst1', 'lst2', 'lst3')}
    assert has == {'lst1': True, 'lst2': False, 'lst3': True}
    js = tb._TURBO_JS
    for name in ('placeFind', 'runFind', 'clearFind', 'dropFind', 'listTo', 'mostlySame'):
        assert js.count(f'function {name}(') == 1, name
    assert '!dropFind()' in js and 'return was || dropFind();' in js      # Esc は、絞り込み中なら欄を空にするだけ


def _convert_lines(lines, extra=''):
    """行ごとに手続きを 1 つ作って変換する → (meta の __form__, できたコード)"""
    names = [('TextBox1', 'TextBox', None), ('Label1', 'Label', None), ('Label2', 'Label', None), ('CommandButton1', 'CommandButton', None), ('Image1', 'Image', None),
             ('Frame1', 'Frame', None), ('TextBox2', 'TextBox', 'Frame1')]
    ctls = [{'name': n, 'type': t, 'left': 10, 'top': 10 + i * 22, 'width': 60, 'height': 18, 'caption': n, **({'parent': par} if par else {})} for i, (n, t, par) in enumerate(names)]
    ctls.append({'name': 'MultiPage1', 'type': 'MultiPage', 'left': 100, 'top': 10, 'width': 90, 'height': 90,
                 'pages': [{'name': 'Page1', 'caption': 'a'}, {'name': 'Page2', 'caption': 'b'}]})
    info = {'caption': '見積もり', 'inside_width': 300, 'inside_height': 220, 'width': 310, 'height': 245}
    code = '\n'.join(f'Private Sub 行{i}()\n    Dim z As Variant, c As Object, 名 As String\n    {ln}\nEnd Sub' for i, ln in enumerate(lines)) + '\n' + extra
    vba, meta, _c, _u = tb.build_turbo_module('TB_E', 'EOpen', 'EDisp', 'e.html', '見積フォーム', info, ctls, code)
    return meta.get('__form__', {}), vba


def test_lines_that_cannot_compile_are_told_before_compiling():
    """標準モジュールでは必ずコンパイルが落ちる形（Me を渡す・部品を物として渡す・RaiseEvent など）も、落ちる前に「通らない行」として知らせる"""
    bad = ['別の手 Me', 'Set c = Me', 'Load Me', 'Me.自分の手', 'RaiseEvent 済んだ(1)', '塗る TextBox1', 'Call 塗る(TextBox1)', '塗る Me.Controls("TextBox1")',
           'Set 箱.欄 = TextBox1', 'CallByName TextBox1, "Text", VbLet, "a"', 'If TextBox1 Is c Then z = 1', 'CommandButton1.Value = True',
           'Me.Controls.Add "Forms.TextBox.1", "新"', 'SavePicture Image1.Picture, "a.bmp"', 'z = TextBox1.Parent.Name']
    extra = 'Private Sub 塗る(ByVal o As Object)\n    o.BackColor = 255\nEnd Sub\nPublic Sub 自分の手()\nEnd Sub'
    form, vba = _convert_lines(bad, extra)
    assert [x for _p, x in form['left']] == bad
    assert len(form['left_why']) == len(bad) and all(form['left_why'])
    body = '\n'.join(ln for ln in vba.replace('\r\n', '\n').split('\n') if not ln.strip().startswith("'"))
    assert '別の手' not in body and 'RaiseEvent' not in body


def test_estimate_advice_really_converts():
    """見積もりの「直し方」に書いた形は、書いたとおりにすると本当に変換を通る"""
    good = ['TextBox1.Visible = True', 'TextBox1.Text = "a"', 'Image1.Picture = LoadPicture("a.jpg")', 'TextBox1.Copy', '自分の手', 'CommandButton1_Click', '塗る "TextBox1"',
            '塗部品 TextBox1', 'If Me.ActiveControl.Name = "TextBox1" Then z = 1', 'z = Me.Controls(名).Text', 'z = TextBox2.Text', 'z = MultiPage1.Pages(0).Caption',
            'z = Frame1.Caption', 'TextBox1.Text = Range("A1").Value', 'Range("A1").Value = TextBox1.Text', 'Label1.Font.Size = 12', 'Label1.Font.Bold = True',
            'z = TextBox1.SelStart', 'TextBox1.SetFocus', 'z = Me.ActiveControl.Name', 'TextBox1.Enabled = False']
    extra = ('Private Sub 塗る(ByVal 名前 As String)\n    Me.Controls(名前).BackColor = 255\nEnd Sub\nPrivate Sub 塗部品(ByVal o As MSForms.TextBox)\n    o.BackColor = 255\nEnd Sub\n'
             'Public Sub 自分の手()\nEnd Sub\nPrivate Sub CommandButton1_Click()\nEnd Sub\nPrivate Sub 回す()\n    Dim c As Object\n    For Each c In Frame1.Controls\n        c.Enabled = False\n    Next\nEnd Sub')
    form, vba = _convert_lines(good, extra)
    assert not form.get('left'), form.get('left')
    assert '[Turbo省略]' not in vba


def test_estimate_gives_every_line_a_reason_and_a_fix():
    """通らない行の札ごとに、理由と直し方が必ず付く。With の中の行・引数の部品の行も、元のコードの行番号と元の行で返す"""
    for why in ('部品', 'Me の先', 'Me', '出来事', '絵を保存', '部品を渡す', 'ボタンの値', '引数の部品'):
        reason, fix = tb._advice(tb._LEFT_ADVICE, 'x', why)
        assert reason and fix, why
    assert '足す' in tb._advice(tb._LEFT_ADVICE, 'Set c = Me.Controls.Add("Forms.TextBox.1")', 'Me の先')[0]
    assert 'Parent' in tb._advice(tb._LEFT_ADVICE, 'z = T1.Parent.Name', '部品')[0]
    assert tb._advice(tb._LOST_ADVICE, 'F1_Zoom')[1] and tb._advice(tb._LOST_ADVICE, '押す_Click')[1]
    code = 'Private Sub A()\n    With T1\n        z = .Parent.Name\n    End With\nEnd Sub\nPrivate Sub 塗る(o As MSForms.TextBox)\n    x = o.CurX\nEnd Sub'
    assert tb._find_source_line(code, 'A', 'z = T1.Parent.Name') == ('A', 3, 'z = .Parent.Name')
    assert tb._find_source_line(code, '塗る_T1', 'x = T1.CurX') == ('塗る', 7, 'x = o.CurX')


def test_audit_bugfixes_js_and_runtime():
    """監査で発見した JS・WV2 ランタイムの 8 バグ修正の回帰確認"""
    js = tb._TURBO_JS
    # 1. ListBox 修飾キー付き KeyDown に shift マスク sh を渡すこと
    assert "(want && !want.includes(e.keyCode, sh)) ? 'nav_only'" in js
    assert "(!want || !want.includes(e.keyCode, sh)) && e.keyCode >= 33 && e.keyCode <= 36" in js
    # 2. Preview の empty_text は innerHTML ではなく textContent で安全に描画すること
    assert "emp.className = 'tbm-preview-empty';" in js and "emp.textContent = pv.dataset.empty" in js
    assert "'<div class=\"tbm-preview-empty\">' +" not in js
    # 3. タブ 0 件の TabStrip/MultiPage で turnPage がクラッシュしないこと
    assert "if (n < 2) return;" in js
    # 4. OptionGroup 無効化中のリスト再設定でも disabled を引き継ぐこと
    assert "inp.disabled = off;" in js
    # 5. ウィザードの prev/next が default のとき Enter で click() を経由すること
    assert "if (defBtn.dataset.action === 'next' || defBtn.dataset.action === 'prev') { defBtn.click(); return true; }" in js
    # 6-8. WV2 ランタイム側（TB_頁番号の未一致=-1、JS文字の data:image/ 安全化、リサイズ時の文字倍率補正）
    src = wv2.turbo_runtime_source()
    pg_fn = src[src.index('Public Function TB_頁番号('):src.index('Public Function TB_頁名読む(')]
    assert 'TB_頁番号 = -1' in pg_fn
    js_fn = src[src.index('Public Function JS文字('):src.index('Private Sub IMEを合わせる(')]
    assert 'InStr(元, """") = 0' in js_fn and 'InStr(元, "\\") = 0' in js_fn
    sz_fn = src[src.index('Private Sub 縁で大きさを変える('):src.index('Private Sub 最大化を切り替える(')]
    assert '文字倍 = 文字倍率を読む()' in sz_fn and '幅 = CLng(CDbl(幅) / 文字倍)' in sz_fn


def test_additem_index_single_eval_and_error_cell_handling():
    """AddItem の挿入位置式が 1 回しか評価されないこと、負位置ガード、エラー値セルの安全な文字列化を検証"""
    info = {'caption': '試', 'inside_width': 240, 'inside_height': 200}
    ctls = [{'name': 'lst', 'type': 'ListBox', 'left': 5, 'top': 5, 'width': 90, 'height': 90, 'multi_select': 1}]
    code = '''Private Sub TestAdd()
    lst.AddItem "X", lst.ListCount - 1
    lst.AddItem "Y", lst.ListIndex
End Sub
'''
    vba, _, _, _ = tb.build_turbo_module('TB_A', 'AOpen', 'ADisp', 'a.html', 'A', info, ctls, code)
    line1 = next(ln for ln in vba.splitlines() if '"X"' in ln)
    line2 = next(ln for ln in vba.splitlines() if '"Y"' in ln)
    assert line1.strip() == 'TB_挿入 TB_状, "lst", lst_並び, lst_選び, "X", TB_件数(lst_並び) - 1'
    assert line1.count('TB_件数') == 1
    assert line2.strip() == 'TB_挿入 TB_状, "lst", lst_並び, lst_選び, "Y", lst_選び'
    assert line2.count('lst_選び') == 2      # 第4引数(ByRef選び)と第6引数(位置)のみ

    src = wv2.turbo_runtime_source()
    ins_fn = src[src.index('Public Sub TB_挿入('):src.index("' List(行, 列) = 値")]
    assert '並び = TB_足す(並び, 値, 位置)' in ins_fn and 'TB_複数ずらす 状, 名, 位置, 1' in ins_fn and 'TB_挿入ずらし 状, 名, 選び, 位置' in ins_fn
    shift_fn = src[src.index('Public Sub TB_複数ずらす('):src.index('Public Sub TB_複数空に(')]
    assert 'If 位置 < 0 Or Not 状.値.Exists(名 & ".__sel") Then Exit Sub' in shift_fn
    err_fn = src[src.index('Private Function エラーの字('):src.index('Private Function 配列の字(')]
    for code_str, disp in (('Error 2000', '#NULL!'), ('Error 2007', '#DIV/0!'), ('Error 2015', '#VALUE!'),
                           ('Error 2023', '#REF!'), ('Error 2029', '#NAME?'), ('Error 2036', '#NUM!'), ('Error 2042', '#N/A')):
        assert code_str in err_fn and disp in err_fn
    arr_fn = src[src.index('Public Function TB_配列化('):src.index('Public Function TB_行列(')]
    assert '配列の字(元(r, c1))' in arr_fn and '配列の字(元(r, c))' in arr_fn and '配列の字(元(r))' in arr_fn
    assert ' & ""' not in arr_fn
    val_fn = src[src.index('Private Function 値の文字('):src.index('Public Function JS文字(')]
    assert 'If IsError(値) Then 値の文字 = エラーの字(値): Exit Function' in val_fn
    # turbo-from-table: 入力規則が範囲参照でないとき Set 先 = Nothing に TypeOf すると VBA Error 91 になる回帰防止
    assert 'If Not 先 Is Nothing Then\n                If TypeOf 先 Is Range Then' in tb._TABLE_PROCS
