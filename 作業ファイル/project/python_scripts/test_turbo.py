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
