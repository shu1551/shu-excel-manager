"""html-form-*（HTML のユーザーフォーム・2026-12-18）の試験。Excel・Edge には触らない。"""
import argparse
import os
import re
import sys
from urllib.parse import parse_qsl

import pytest

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

import vbam_htmlform as hf  # noqa: E402
from vbam_core import check_vba_identifier  # noqa: E402


def _code_only(vba):
    """文字列と注釈を除いた VBA（名前だけを見るため）"""
    out = []
    for line in vba.splitlines():
        line = re.sub(r'"[^"]*"', '""', line)
        out.append(line.split("'", 1)[0])
    return '\n'.join(out)


def _cols():
    return [
        {'header': '日付', 'col_index': 1, 'control': 'txt', 'type_meta': 'date', 'items': None,
         'required': True, 'multiline': False, 'is_date': True},
        {'header': '担当<者>', 'col_index': 2, 'control': 'combo', 'type_meta': {'type': 'combo'},
         'items': ['佐藤', '鈴木'], 'required': True, 'multiline': False, 'is_date': False},
        {'header': '区分', 'col_index': 3, 'control': 'combo', 'type_meta': {'type': 'combo'},
         'items': ['点検', '修理'], 'required': False, 'multiline': False, 'is_date': False},
        {'header': '件数', 'col_index': 4, 'control': 'txt', 'type_meta': 'number', 'items': None,
         'required': True, 'multiline': False, 'is_date': False},
        {'header': '済', 'col_index': 5, 'control': 'chk',
         'type_meta': {'type': 'bool', 'true_val': '○', 'false_val': ''}, 'items': None,
         'required': True, 'multiline': False, 'is_date': False},
        {'header': '備考', 'col_index': 6, 'control': 'txt', 'type_meta': 'text', 'items': None,
         'required': False, 'multiline': True, 'is_date': False},
    ]


def test_vba_module_encodes_and_carries_version():
    src = hf.vba_module_source()
    src.encode('cp932')
    assert src.startswith('Attribute VB_Name = "HtmlForm"')
    assert '\n' not in src.replace('\r\n', '')
    assert hf.module_version(src) == hf.MODULE_VERSION
    assert '試し = 試しの値("Fill", True)' in src and 'GetSetting' not in src and 'SaveSetting' not in src and '&__test=' in src


def test_vba_module_avoids_english_names_that_recase_the_book():
    """VBA は名前の大文字小文字をブック全体でそろえる。path があると人の .Path が .path に化ける（12/18 実機）"""
    code = _code_only(hf.vba_module_source())
    for word in ('path', 'url', 'head', 'text', 'value', 'parts', 's', 'p', 'b', 'n', 'v', 't', 'x', 'c', 'd', 'h'):
        assert not re.search(rf'(?<![\w.]){word}(?!\w)', code, re.I), word


def test_test_channel_is_a_temp_file(tmp_path, monkeypatch):
    monkeypatch.setenv('TEMP', str(tmp_path))
    hf._test_set('a=1', 5000, r'C:\p')
    assert (tmp_path / 'htmlform_test' / 'Fill.txt').read_text(encoding='cp932') == 'a=1'
    assert hf._test_value('Port') == '5000' and hf._test_value('Result') is None
    (tmp_path / 'htmlform_test' / 'Result.txt').write_bytes('決定\r\n'.encode('cp932'))   # VBA の Print # の形
    assert hf._test_take() == ('a=1', '決定') and not (tmp_path / 'htmlform_test').exists()


def test_userform_keeps_default_accel_multiline_and_close():
    ctrls = [
        {'name': 'txt分類', 'type': 'TextBox', 'left': 8, 'top': 8, 'width': 60, 'height': 18, 'multiline': True,
         'value': '範囲\r\nAI', 'visible': False},
        {'name': 'txt名', 'type': 'TextBox', 'left': 8, 'top': 30, 'width': 60, 'height': 18, 'value': ''},
        {'name': 'btnOK', 'type': 'CommandButton', 'left': 8, 'top': 60, 'width': 60, 'height': 20,
         'caption': 'O\nK', 'default': True, 'accel': 'K'},
        {'name': 'btnCancel', 'type': 'CommandButton', 'left': 80, 'top': 60, 'width': 60, 'height': 20,
         'caption': '取消', 'cancel': True, 'accel': 'S'},
    ]
    doc, _ = hf.userform_html('名', {'inside_width': 200, 'inside_height': 100}, ctrls, ['btnOK'])
    assert 'data-ask="btnOK" data-ctl="btnOK" data-default accesskey="k"' in doc and 'data-cancel data-ctl="btnCancel" accesskey="s"' in doc
    assert "const dflt = form.querySelector('[data-default]');" in doc and "if (closing) deliver('OK', collect());" in doc
    vba = hf.userform_macro('HF_名', '名をHTMLで開く', '名の応答', '名.html', '名', 'b.xlsm', ctrls, ['btnOK'],
                            {'UserForm_Initialize': ['    a = Array(1, _', '        2)'],
                             'btnOK_Click': ['    With Me', '        .Caption = "a" & _', '            "b"', '    End With']})
    assert '値("txt分類") = "範囲"\n    値("txt分類") = 値("txt分類") & vbCrLf & "AI"' in vba
    assert 'Case "btnOK"   \' O K' in vba and 'btnOK_Click   \' 元の btnOK_Click' in vba
    assert '    a = Array(1, _\n        2)' in vba                # 読み替えない行の継続は元の改行のまま
    # With Me の中は Me.性質 に開いて行ごとに見る（窓の題は __title で窓に頼む）
    assert _moved(vba, 'btnOK_Click') == ["' （元: With Me）← 中の .性質 は Me.性質 に開いた",
                                          '答え("__title") = CStr("a" & "b")', "' （元: End With）"]
    assert all(line.count('"') % 2 == 0 for line in vba.splitlines() if not line.lstrip().startswith("'"))


def test_userform_title_geometry_and_needless_lines_move():
    """Me.Caption は窓の題（__title・読むときは元の題から）、Left・Width・PasswordChar は "名前.性質"、
    IntegralHeight・ListWidth は HTML では要らない、閉じた後の「If 変数 Then Unload Me」は行ごと要らない"""
    ctrls = [
        {'name': 'txt', 'type': 'TextBox', 'left': 8, 'top': 8, 'width': 60, 'height': 18, 'value': ''},
        {'name': 'btnOK', 'type': 'CommandButton', 'left': 8, 'top': 40, 'width': 60, 'height': 20, 'caption': '頭'},
        {'name': 'btnGo', 'type': 'CommandButton', 'left': 80, 'top': 40, 'width': 60, 'height': 20, 'caption': '決定'},
    ]
    report = {}
    vba = hf.userform_macro('HF_題', '題をHTMLで開く', '題の応答', '題.html', '題', 'b.xlsm', ctrls, ['btnOK'],
                            {'UserForm_Initialize': ['    Me.Caption = "題: " & Me.Caption',
                                                     '    txt.Left = 30: txt.IntegralHeight = False', '    txt.PasswordChar = "*"'],
                             'btnOK_Click': ['    txt.Width = 120', '    txt.ListWidth = 300'],
                             'btnGo_Click': ['    If m Then Unload Me', '    Range("A1").Value = 1']}, report=report, title='元の題')
    assert 'HF_性質札.Item("__title") = "元の題"' in vba
    assert '値("__title") = CStr("題: " & HF_性質("__title"))' in vba
    assert '値("txt.Left") = CStr(30)' in vba and '値("txt.PasswordChar") = CStr("*")' in vba and 'IntegralHeight' not in vba.split("' （元")[0]
    ok_lines = _moved(vba, 'btnOK_Click')
    assert ok_lines[0].startswith('答え("txt.Width") = CStr(120)')
    assert ok_lines[1] == "' （元: txt.ListWidth = 300）← HTML の窓では要らない"
    assert _moved(vba, 'btnGo_Click')[0] == "' （元: If m Then Unload Me）← 窓はもう閉じているので要らない"
    assert not report['notes']
    doc, _ = hf.userform_html('題', {'inside_width': 200, 'inside_height': 100}, ctrls, ['btnOK'])
    assert "if (data.__title !== undefined) document.title" in doc and "'Left', 'Top', 'Width', 'Height', 'PasswordChar'" in doc


def test_userform_tab_and_page_lists_move():
    """X.Tabs.Clear・Add・Tabs(i).Caption・Pages("名").Index・Pages.Count はマクロが持つ並びを読み書きし、窓には "X.Tabs" で頼む。
    マルチページのページの足し引きは移せない"""
    ctrls = [
        {'name': 'ts', 'type': 'TabStrip', 'left': 0, 'top': 0, 'width': 200, 'height': 30, 'value': 0,
         'pages': [{'name': 'Tab1', 'caption': '一'}]},
        {'name': 'mp', 'type': 'MultiPage', 'left': 0, 'top': 40, 'width': 200, 'height': 100, 'value': 0,
         'pages': [{'name': 'Page1', 'caption': '会話'}, {'name': 'Page2', 'caption': '経過'}]},
        {'name': 'btnOK', 'type': 'CommandButton', 'left': 8, 'top': 150, 'width': 60, 'height': 20, 'caption': '頭'},
    ]
    report = {}
    vba = hf.userform_macro('HF_頁', '頁をHTMLで開く', '頁の応答', '頁.html', '頁', 'b.xlsm', ctrls, ['btnOK'],
                            {'UserForm_Initialize': ['    ts.Tabs.Clear', '    ts.Tabs.Add "tA", "あ"', '    ts.Tabs.Add "tB", "い"'],
                             'btnOK_Click': ['    mp.Value = mp.Pages("Page2").Index',
                                             '    If 1 < ts.Tabs.Count Then ts.Tabs(1).Caption = "【" & mp.Pages(0).Caption & "】"',
                                             '    mp.Pages.Add "Page3"']}, report=report)
    assert '    ts_頁名 = Array("Tab1")' in vba and '    mp_頁題 = Array("会話", "経過")' in vba
    assert 'ts_頁名 = Array(): ts_頁題 = Array(): 値("ts.Tabs") = Join(ts_頁題, Chr(31))' in vba
    assert 'HF_頁を足す ts_頁名, ts_頁題, CStr("tA"), CStr("あ"): 値("ts.Tabs") = Join(ts_頁題, Chr(31))' in vba
    lines = _moved(vba, 'btnOK_Click')
    assert lines[0] == '答え("mp") = CStr(HF_頁の番号(mp_頁名, "Page2"))'
    assert lines[1] == ('If 1 < HF_頁の数(ts_頁名) Then ts_頁題(HF_頁の番号(ts_頁名, 1)) = CStr("【" & '
                        'CStr(mp_頁題(HF_頁の番号(mp_頁名, 0))) & "】"): 答え("ts.Tabs") = Join(ts_頁題, Chr(31))')
    assert lines[2].startswith("' [移せない] mp.Pages.Add")
    assert any('マルチページのページは足し引きできない' in w for _p, _l, w in report['notes'])
    assert 'Private Function HF_頁の番号(' in vba and 'Private Sub HF_頁を足す(' in vba
    doc, _ = hf.userform_html('頁', {'inside_width': 200, 'inside_height': 180}, ctrls, ['btnOK'])
    assert "else if (p === 'Tabs')" in doc and "mp.addEventListener('htmlform:tabs'" in doc


def test_part_hints_name_the_real_command():
    import inspect
    assert 'html-form-module --html' not in inspect.getsource(hf)   # そんなオプションは無い（引数で HTML を渡す）


def test_template_has_part_with_test_hook():
    page = hf.template_html()
    assert hf.PART_MARK in page and '__test' in page and "deliver('ERROR'" in page
    assert 'testPress()' in page and 'Promise.race' in page        # 試しは Ctrl+Enter で押す・書き込みは見切る
    assert 'setTimeout(() => {' not in page                        # 画面が自分で押す形（押されていないので書けない）に戻さない
    src = hf.vba_module_source()
    assert '試しの値("Port")' in src and 'Environ$("TEMP") & "\\htmlform_test"' in src and '--remote-debugging-port=' in src
    assert '<title>HTMLフォームの雛形</title>' in page
    assert 'navigator.clipboard.writeText' in page and 'setTimeout(() => window.close(), 500)' in page
    # 枚の厚みは測って 1 回で合わせる（足りない分を足し続けると画面いっぱいまで広がった）
    assert 'outerHeight - innerHeight' in page and 'setTimeout(frame, 300);' in page and 'resizeBy' not in page
    assert '- 8' not in page and '- 31' not in page and '_FRAME_W' not in open(hf.__file__, encoding='utf-8').read()


def test_update_part_replaces_only_the_part():
    old = ('<html><body><form><input name="a"></form>\n<script>\n/* ===== HTMLフォームの部品（古い版） */\n'
           'old();\n</script>\n<script>keep()</script></body></html>')
    new = hf.update_part(old)
    assert new is not None and 'old();' not in new and 'keep()' in new and '<input name="a">' in new
    assert hf.PART_SCRIPT in new
    assert hf.update_part(new) == new
    assert hf.update_part('<html></html>') is None


def test_field_names_are_unique_and_avoid_reserved_words():
    got = hf.unique_names(['日付', '日付', ' 備\n考 ', None, 'nonce', '担当_list', '__x'])
    assert got == ['日付', '日付_2', '備 考', '列4', 'nonce_', '担当_list_', 'x']


def test_form_html_picks_inputs_and_escapes():
    fields = hf.build_fields(_cols(), {2: (2, 2)})
    page = hf.form_html('日報の入力', fields)
    assert '<title>日報の入力</title>' in page
    assert 'type="date" id="f1" name="日付" required' in page
    assert '<select id="f2" name="担当&lt;者&gt;" required>' in page      # 入力規則 → select
    assert 'list="f3_list"' in page                                          # 入力規則なしの少ない種類 → 候補
    assert 'type="number" id="f4" name="件数" step="any" required' in page
    assert 'type="checkbox" id="f5"' in page and fields[4]['required'] is False
    assert '<textarea id="f6" name="備考">' in page
    assert hf.PART_MARK in page
    assert '<button type="button" data-ask="登録" data-check>' in page and 'window.htmlFormAsk = ask' in page


def _uf_controls():
    return [
        {'name': 'lbl名前', 'type': 'Label', 'left': 12, 'top': 16, 'width': 60, 'height': 18, 'caption': '名前', 'parent': 'F'},
        {'name': 'txt名前', 'type': 'TextBox', 'left': 80, 'top': 14, 'width': 200, 'height': 22, 'parent': 'F', 'tab_index': 0, 'value': ''},
        {'name': 'fra区分', 'type': 'Frame', 'left': 12, 'top': 50, 'width': 200, 'height': 60, 'caption': '区分', 'parent': 'F', 'tab_index': 1},
        {'name': 'opt正', 'type': 'OptionButton', 'left': 8, 'top': 10, 'width': 60, 'height': 18, 'caption': '正', 'parent': 'fra区分', 'value': True},
        {'name': 'chk済', 'type': 'CheckBox', 'left': 12, 'top': 120, 'width': 60, 'height': 18, 'caption': '済', 'parent': 'F', 'value': False},
        {'name': 'btn保存', 'type': 'CommandButton', 'left': 150, 'top': 150, 'width': 60, 'height': 24, 'caption': '保存', 'parent': 'F', 'default': True},
        {'name': 'btn引く', 'type': 'CommandButton', 'left': 80, 'top': 150, 'width': 60, 'height': 24, 'caption': '引く', 'parent': 'F'},
        {'name': 'btn閉じる', 'type': 'CommandButton', 'left': 220, 'top': 150, 'width': 60, 'height': 24, 'caption': '閉じる', 'parent': 'F'},
        {'name': 'lbl隠し', 'type': 'Label', 'left': 200, 'top': 120, 'width': 40, 'height': 18, 'caption': '隠', 'parent': 'F', 'visible': False},
        {'name': 'img', 'type': 'Image', 'left': 0, 'top': 0, 'width': 10, 'height': 10, 'parent': 'F'},
    ]


def test_userform_themes_change_look_but_not_layout_and_large_zooms_the_window():
    info = {'inside_width': 300, 'inside_height': 180}
    std, _ = hf.userform_html('登録', info, _uf_controls(), ['btn引く'])
    none, _ = hf.userform_html('登録', info, _uf_controls(), ['btn引く'], theme='standard')
    assert std == none and 'テーマ' not in std                      # 既定は今までどおり
    big, _ = hf.userform_html('登録', info, _uf_controls(), ['btn引く'], theme='large')
    assert '.uf { zoom: 0.975; }' in big and 'data-width="380" data-height="234"' in big   # 390×0.75×1.3、240×0.75×1.3
    assert 'style="width:390px;height:240px"' in big                        # 欄を置く枠の大きさは元のまま（拡大は zoom）。右は左の余白だけ残して詰める
    assert 'left:16px;top:21px' in big                                    # 欄の位置も元のまま
    for name in ('compact', 'calm'):
        doc, _ = hf.userform_html('登録', info, _uf_controls(), ['btn引く'], theme=name)
        assert f'テーマ: {name}' in doc and '.uf { zoom: 0.75; }' in doc and 'data-width="292"' in doc
    odd, _ = hf.userform_html('登録', info, _uf_controls(), ['btn引く'], theme='ありません')
    assert odd == std                                                      # 知らない名前は既定の見た目
    assert set(hf._THEMES) == {'standard', 'compact', 'calm', 'large', 'dark', 'modern', 'wine', 'blue', 'green', 'cream', 'brown', 'purple'}


def test_userform_to_html_keeps_layout_names_and_roles():
    doc, skipped = hf.userform_html('登録', {'inside_width': 300, 'inside_height': 180}, _uf_controls(), ['btn引く'])
    assert skipped == ['img（Image）'] and hf.PART_MARK in doc
    assert '<label class="lbl" for="u2" data-ctl="lbl名前" style="left:16px;top:21px' in doc   # 左のラベルは欄の名になる
    assert 'name="txt名前"' in doc and 'name="fra区分" value="opt正" checked' in doc
    assert doc.index('class="frame"') < doc.index('value="opt正"') < doc.index('name="chk済"')   # フレームの中
    assert 'data-ask="btn引く"' in doc and 'data-cancel' in doc and 'class="default"' in doc
    assert '<input type="hidden" name="押したボタン" value="btn保存">' in doc
    assert 'data-width="292" data-height="180"' in doc and 'height:24px;display:none">隠' in doc   # 知らせの帯は重ねるので高さに足さない（窓は元の 0.75 倍）
    assert '[data-message]:empty { display: none; }' in doc
    # 元のフォームの下の余りは、そのフォームの左の余白（12pt＝16px）だけ残して詰める
    tall, _ = hf.userform_html('登録', {'inside_width': 300, 'inside_height': 300}, _uf_controls(), ['btn引く'])
    assert 'data-height="186"' in tall and 'style="width:390px;height:248px"' in tall
    # 元の色: フォームの地・付けた色のボタンは写し、システムの色のボタンは銀色のまま
    assert hf.ole_hex(0xDCCEC2) == ('#c2cedc', False) and hf.ole_hex(-2147483633) == ('#f0f0f0', True)
    assert hf.ole_hex(-2147483645) == ('#bfcddb', True)
    ctl = _uf_controls()
    ctl[5].update(back='#f0f0f0', back_sys=True)
    ctl[6].update(back='#ffcc00', back_sys=False)
    col, _ = hf.userform_html('登録', {'inside_width': 300, 'inside_height': 180, 'back': '#c2cedc'}, ctl, ['btn引く'])
    assert 'body, .frame > .cap { background: #c2cedc; }' in col and 'background:#ffcc00' in col and 'background:#f0f0f0' not in col
    events = hf.event_bodies('Private Sub btn保存_Click()\n    Range("A1").Value = Me.txt名前.Value\nEnd Sub\n'
                             'Private Sub UserForm_Initialize()\n    Me.txt名前.Value = "x"\nEnd Sub\n')
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            _uf_controls(), ['btn引く'], events)
    vba.encode('cp932')
    assert '値("txt名前") = ""' in vba and '値("chk済") = "0"' in vba and '値("fra区分") = "opt正"' in vba
    assert '    Range("A1").Value = CStr(結果("txt名前"))' in vba and '    値("txt名前") = "x"' in vba
    assert 'Case "btn保存"' in vba and 'Case "btn閉じる"' not in vba
    assert 'Public Function 登録の応答(' in vba and 'HTMLフォームを辞書で開く(ThisWorkbook.Path & "\\登録.html", 値)' in vba
    assert 'Public Function HTMLフォームを辞書で開く(' in hf._VBA_MODULE
    res = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            _uf_controls(), ['btn引く', 'btn保存'], events, '登録を閉じた')
    res.encode('cp932')
    assert 'If Not HTMLフォームを常駐で開く(ThisWorkbook.Path & "\\登録.html", 値, "\'" & ThisWorkbook.Name & "\'!HF_登録.登録を閉じた") Then' in res
    assert 'Public Sub 登録を閉じた(ByVal 結果 As Object)' in res and 'Select Case 結果(' not in res
    assert res.count('\nPublic Sub ') == 2 and res.count('\nPrivate Sub ') == 2 and 'Case "btn保存"' in res
    vba = hf._VBA_MODULE
    assert 'Public Function HTMLフォームを常駐で開く(' in vba and 'Public Sub HTMLフォームの常駐を見張る(Optional' in vba
    assert 'Application.OnTime 見張りの時刻,' in vba and 'Public Sub HTMLフォームの常駐を止める(' in vba
    assert 'FindWindowW(0, StrPtr' not in vba and vba.count('Edgeの窓(題)') == 3
    assert vba.count('Private Function 窓を開く(') == 1 and '待つ秒 = 入力を待つ秒' in vba


_FORM_CODE = '''Option Explicit
Private Sub btn保存_Click()
    Range("A1").Value = Me.txt名前.Value
    Range("A2").Value = 登録.txt名前.Text
    If chk済.Value Then Range("A3").Value = 1
    If opt正 Then Range("A4").Value = 1
    txt名前.SetFocus
    Unload Me
End Sub
Private Sub btn引く_Click()
    txt名前.Value = "引いた"
    chk済.Value = True
    If txt名前 = "" Then
        MsgBox "名前を入れてください", vbExclamation, "登録"
        txt名前.SetFocus
        Exit Sub
    End If
    MsgBox "引きました"
    If MsgBox("消しますか", vbYesNo) = vbNo Then Exit Sub
    txt名前.IMEMode = fmIMEModeOn
    Me.Hide
End Sub
Private Sub btn閉じる_Click()
    Range("B1").Value = "閉じた"
    Unload Me
End Sub
'''


def _moved(vba, name):
    """生成した VBA から、写した Private の手続き 1 本の行"""
    lines = vba.splitlines()
    i = next(i for i, ln in enumerate(lines) if re.match(rf'Private (Sub|Function) {name}\b', ln))
    j = next(j for j in range(i, len(lines)) if re.match(r'End (Sub|Function)', lines[j]))
    return [ln.strip() for ln in lines[i + 1:j]]


def test_userform_clicks_become_working_vba():
    """欄の読み書き・MsgBox・SetFocus・Unload Me を、決定の形（結果）と開いたまま頼む形（値・答え）に読み替える"""
    decls, procs = hf.form_procs(_FORM_CODE)
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            _uf_controls(), ['btn引く'], hf.event_bodies(_FORM_CODE), None, procs, decls, report)
    vba.encode('cp932')
    assert 'Private 値 As Object, 答え As Object, 結果 As Object' in vba and 'Dim 値 As Object, 結果 As Object' not in vba
    assert _moved(vba, 'btn保存_Click') == [
        'Range("A1").Value = CStr(結果("txt名前"))', 'Range("A2").Value = CStr(結果("txt名前"))',
        'If (結果("chk済") = "1") Then Range("A3").Value = 1', 'If (結果("fra区分") = "opt正") Then Range("A4").Value = 1',
        "' （元: txt名前.SetFocus）← 窓はもう閉じているので要らない", "' （元: Unload Me）← 窓はもう閉じているので要らない"]
    assert _moved(vba, 'btn引く_Click') == [
        '答え("txt名前") = "引いた"', '答え("chk済") = IIf(True, "1", "0")', 'If CStr(HF_今("txt名前")) = "" Then',
        '答え("__error") = "名前を入れてください"', '答え("__focus") = "txt名前"', 'Exit Sub', 'End If',
        '答え("__message") = "引きました"', 'If MsgBox("消しますか", vbYesNo) = vbNo Then Exit Sub',
        '答え("__ime") = "on"', '答え("__close") = "1"']
    assert '            btn保存_Click   \' 元の btn保存_Click（下に写した）' in vba
    assert '            btn引く_Click   \' 元の btn引く_Click（下に写した）' in vba and 'を受け取りました' not in vba
    assert 'Public Function 登録の応答(ByVal 頼み As String, ByVal 頼みの値 As Object) As Object\n    Set 値 = 頼みの値' in vba
    assert '    Set 値 = 結果: Set 答え = 結果' in vba
    # キャンセルのボタンの中身は、窓が閉じて 結果 が Nothing のときに呼ぶ（欄への手は要らない）
    assert '    If 結果 Is Nothing Then\n        Set 値 = CreateObject("Scripting.Dictionary"): Set 答え = 値\n        btn閉じる_Click' in vba
    assert _moved(vba, 'btn閉じる_Click')[0] == 'Range("B1").Value = "閉じた"'
    assert report['notes'] == []
    assert set(report['moved']) == {'btn保存_Click', 'btn引く_Click', 'btn閉じる_Click'}
    assert all(line.count('"') % 2 == 0 for line in vba.splitlines() if not line.lstrip().startswith("'"))


_LIST_CODE = '''Option Explicit
Private 回数 As Long
Private Sub UserForm_Initialize()
    ListBox1.Clear
    ListBox1.AddItem "a"
    ListBox1.AddItem "b"
    ListBox1.Selected(0) = True
    txtNew.Value = ListBox1.List(0)
    txtNew.IMEMode = fmIMEModeOn
    ListBox1.SetFocus
End Sub
Private Sub btnAdd_Click()
    If Len(Trim$(txtNew.Value)) = 0 Then txtNew.SetFocus: Exit Sub
    ListBox1.AddItem Trim$(txtNew.Value)
    ListBox1.Selected(ListBox1.ListCount - 1) = True
    保存する
End Sub
Private Sub btnDel_Click()
    If ListBox1.ListIndex < 0 Then Exit Sub
    ListBox1.RemoveItem ListBox1.ListIndex
    txtNew.Value = ListBox1.Text
End Sub
Private Sub btnClose_Click()
    Unload Me
End Sub
Private Sub 保存する()
    回数 = 回数 + 1
    MsgBox "保存しました（" & 回数 & "）"
End Sub
Private Function 呼ばれない( _
        ByVal x As Long) As Long
    呼ばれない = x
End Function
Public Property Get 名前() As String
End Property
'''


def _list_controls():
    return [
        {'name': 'ListBox1', 'type': 'ListBox', 'left': 8, 'top': 8, 'width': 100, 'height': 80},
        {'name': 'txtNew', 'type': 'TextBox', 'left': 8, 'top': 96, 'width': 100, 'height': 18, 'value': ''},
        {'name': 'btnAdd', 'type': 'CommandButton', 'left': 120, 'top': 8, 'width': 50, 'height': 20, 'caption': '追加'},
        {'name': 'btnDel', 'type': 'CommandButton', 'left': 120, 'top': 30, 'width': 50, 'height': 20, 'caption': '削除'},
        {'name': 'btnClose', 'type': 'CommandButton', 'left': 120, 'top': 52, 'width': 50, 'height': 20, 'caption': '閉じる'},
    ]


def test_form_procs_reads_heads_bodies_and_declarations():
    decls, procs = hf.form_procs(_LIST_CODE)
    assert [d for d in decls if d] == ['Option Explicit', 'Private 回数 As Long']
    assert list(procs) == ['UserForm_Initialize', 'btnAdd_Click', 'btnDel_Click', 'btnClose_Click', '保存する', '呼ばれない']
    assert procs['呼ばれない']['head'] == 'Private Function 呼ばれない( ByVal x As Long) As Long'
    assert procs['呼ばれない']['kind'] == 'Function' and procs['保存する']['body'] == ['    回数 = 回数 + 1',
                                                                               '    MsgBox "保存しました（" & 回数 & "）"']


def test_userform_lists_helpers_and_declarations_move():
    """ListBox の AddItem・Clear・RemoveItem・List・ListIndex・Selected は 名前_並び と 名前_選び に、
    ボタンから呼ぶフォームの手続きと宣言部も写す（呼ばない手続きは写さない）"""
    decls, procs = hf.form_procs(_LIST_CODE)
    report = {}
    vba = hf.userform_macro('HF_一覧', '一覧をHTMLで開く', '一覧の応答', '一覧.html', '一覧', 'b.xlsm', _list_controls(),
                            ['btnAdd', 'btnDel'], hf.event_bodies(_LIST_CODE), '一覧を閉じた', procs, decls, report)
    vba.encode('cp932')
    assert 'Private ListBox1_並び As Variant, ListBox1_選び As Long' in vba and '\nPrivate 回数 As Long\n' in vba
    assert _moved(vba, 'UserForm_Initialize') == [
        'ListBox1_並び = Array(): ListBox1_選び = -1', 'ListBox1_並び = HF_足す(ListBox1_並び, "a")',
        'ListBox1_並び = HF_足す(ListBox1_並び, "b")', 'ListBox1_選び = 0', '値("txtNew") = ListBox1_並び(0)',
        '値("__ime") = "on"', '値("__focus") = "ListBox1"']
    assert ('    ListBox1_並び = HF_並び(値("ListBox1_list"))\n    ListBox1_選び = HF_位置(ListBox1_並び, CStr(値("ListBox1")))\n'
            '    Set 答え = 値\n    UserForm_Initialize') in vba
    assert '    値("ListBox1_list") = ListBox1_並び\n    値("ListBox1") = HF_項目(ListBox1_並び, ListBox1_選び)' in vba
    assert _moved(vba, 'btnAdd_Click') == [
        'If Len(Trim$(CStr(HF_今("txtNew")))) = 0 Then 答え("__focus") = "txtNew": Exit Sub',
        'ListBox1_並び = HF_足す(ListBox1_並び, Trim$(CStr(HF_今("txtNew"))))',
        'ListBox1_選び = HF_件数(ListBox1_並び) - 1', '保存する']
    assert _moved(vba, 'btnDel_Click') == [
        'If ListBox1_選び < 0 Then Exit Sub', 'ListBox1_並び = HF_外す(ListBox1_並び, ListBox1_選び)',
        '答え("txtNew") = HF_項目(ListBox1_並び, ListBox1_選び)']
    assert _moved(vba, '保存する') == ['回数 = 回数 + 1', '答え("__message") = "保存しました（" & 回数 & "）"']
    assert '呼ばれない' not in vba and 'Property' not in vba
    assert ('    Select Case 頼み' in vba and '    答え("ListBox1_list") = ListBox1_並び\n'
            '    答え("ListBox1") = HF_項目(ListBox1_並び, ListBox1_選び)\n    Set 一覧の応答 = 答え') in vba
    assert vba.index('    ListBox1_選び = HF_位置(ListBox1_並び, CStr(値("ListBox1")))\n    Select Case 頼み') > 0
    for fn in ('HF_並び', 'HF_件数', 'HF_足す', 'HF_外す', 'HF_位置', 'HF_項目'):
        assert f'Private Function {fn}(' in vba, fn
    assert '保存する' in report['moved'] and report['lists'] == ['ListBox1']


def test_userform_falls_back_to_comments_when_it_cannot_move():
    """囲みの行が移せない・名前がぶつかる・呼ぶ手続きを移せないときは、今までどおりコメントで添える"""
    code = ('Private Sub btn保存_Click()\n    If Me.ActiveControl Is Nothing Then\n        Range("A1").Value = 1\n    End If\nEnd Sub\n'
            'Private Sub btn引く_Click()\n    Range("A2").Value = 2\n    If True Then\n        手伝い\n    End If\nEnd Sub\n'
            'Private Sub 手伝い()\n    For Each c In Me.Controls\n        c.Value = ""\n    Next\nEnd Sub\n')
    decls, procs = hf.form_procs(code)
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            _uf_controls(), ['btn引く'], hf.event_bodies(code), None, procs, decls, report)
    assert report['moved'] == ['btn引く_Click'] and 'Private Sub 手伝い' not in vba
    assert "'   If Me.ActiveControl Is Nothing Then" in vba                 # 囲みの行が移せない → 手続きごとコメント
    assert _moved(vba, 'btn引く_Click') == ['Range("A2").Value = 2', 'If True Then', "' [移せない] 手伝い", 'End If']
    reasons = {p: w for p, _ln, w in report['notes']}
    assert 'Me' in reasons['btn保存_Click'] and '手伝い' in reasons['btn引く_Click'] and 'Me' in reasons['手伝い']
    code2 = 'Private Sub btn保存_Click()\n    Dim 結果 As Long\n    結果 = 1\nEnd Sub\n'
    decls, procs = hf.form_procs(code2)
    report = {}
    vba2 = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                             _uf_controls(), [], hf.event_bodies(code2), None, procs, decls, report)
    assert report['moved'] == ['btn保存_Click'] and report['renamed'] == {'結果': '結果_元'}   # 自分で決めた名前は変えて写す
    assert _moved(vba2, 'btn保存_Click') == ['Dim 結果_元 As Long', '結果_元 = 1']
    code3 = 'Private Sub btn保存_Click()\n    結果 = 1\nEnd Sub\n'          # 決めていない（ほかのモジュールの）名前は止める
    decls, procs = hf.form_procs(code3)
    report = {}
    hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                      _uf_controls(), [], hf.event_bodies(code3), None, procs, decls, report)
    assert report['moved'] == [] and '結果' in report['notes'][0][2]


def test_compile_fix_drops_only_lines_in_moved_procs():
    text = ('Public Sub 開く()\n    x\nEnd Sub\n\nPrivate Sub btn_Click()\n    a = 1\n    If b Then\n        c\n    End If\nEnd Sub\n')
    new, bad = hf.compile_fix(text, {'proc': 'btn_Click', 'text': 'a = 1'}, ['btn_Click'])
    assert bad == 'a = 1' and "    ' [通らない] a = 1\n    If b Then" in new
    new, bad = hf.compile_fix(text, {'proc': 'btn_Click', 'text': 'If b Then'}, ['btn_Click'])
    assert "    a = 1\n    ' [通らない] If b Then\n        ' [通らない] c\n    ' [通らない] End If\nEnd Sub" in new   # 囲みだけ
    nest = 'Private Sub btn_Click()\n    For i = 1 To 2\n        If a Then\n            If b Then x\n        End If\n    Next i\n    z = 1\nEnd Sub\n'
    new, _ = hf.compile_fix(nest, {'proc': 'btn_Click', 'text': 'For i = 1 To 2'}, ['btn_Click'])
    assert "' [通らない] Next i\n    z = 1" in new
    new, _ = hf.compile_fix(nest, {'proc': 'btn_Click', 'text': 'If a Then'}, ['btn_Click'])
    assert "    For i = 1 To 2\n        ' [通らない] If a Then" in new and "' [通らない] End If\n    Next i" in new
    new, _ = hf.compile_fix(nest, {'proc': 'btn_Click', 'text': 'End If'}, ['btn_Click'])   # 囲みの途中は中身ごと
    assert "' [通らない] z = 1" in new
    assert hf.compile_fix(text, {'proc': '開く', 'text': 'x'}, ['btn_Click']) == (None, '')
    cont = 'Private Sub btn_Click()\n    s = "a" & _\n        "b"\n    t = 1\nEnd Sub\n'
    new, bad = hf.compile_fix(cont, {'proc': 'btn_Click', 'text': '"b"'}, ['btn_Click'])   # 継続の行は文ごと
    assert "' [通らない] s = \"a\" & _\n        ' [通らない] \"b\"\n    t = 1" in new
    # 頭の行（引数の型）が通らないときは手続きごと落とす
    new, bad = hf.compile_fix(text, {'proc': 'btn_Click', 'text': 'Private Sub btn_Click()'}, ['btn_Click'])
    assert "' [通らない] Private Sub btn_Click()" in new and "' [通らない] End Sub" in new and 'Public Sub 開く()' in new
    assert hf.compile_fix(text, {'proc': 'btn_Click', 'text': 'zzz'}, ['btn_Click']) == (None, '')
    # If … _ で分けた条件の 2 行目で落ちても、If の囲みごと落とす（End If だけ残さない）
    two = 'Private Sub btn_Click()\n    If a = 1 _\n       And Not 道具.判定(a) Then\n        c\n    End If\nEnd Sub\n'
    new, _ = hf.compile_fix(two, {'proc': 'btn_Click', 'text': 'And Not 道具.判定(a) Then'}, ['btn_Click'])
    assert "' [通らない] End If" in new and "' [通らない] c" in new


def test_form_public_declarations_become_private_in_the_module():
    vba = hf.userform_macro('HF_試', '試をHTMLで開く', '試の応答', '試.html', 'F', 'b.xlsm',
                            [{'name': 'btnOK', 'type': 'CommandButton', 'caption': 'OK'}], ['btnOK'], {}, None,
                            {'btnOK_Click': {'scope': 'Private', 'kind': 'Sub', 'name': 'btnOK_Click', 'head': 'Private Sub btnOK_Click()',
                                             'body': ['    mテスト中 = True']}},
                            ['Option Explicit', 'Public mテスト中 As Boolean', 'Global Const 版 = 1', 'Dim n As Long'], {})
    assert 'Private mテスト中 As Boolean' in vba and 'Private Const 版 = 1' in vba and 'Dim n As Long' in vba
    assert 'Public mテスト中' not in vba


def test_module_deps_follows_names_into_the_modules_it_needs():
    cands = {
        'コンボ道具': (1, 'Option Explicit\nPublic 下書き As String, 列(1 To 3) As Long\nPublic Const 版 = "1"\n'
                       'Public Function 棚か(n)\n    棚か = 棚帳.ある(n)\nEnd Function\nPrivate Sub 内だけ()\nEnd Sub\n'),
        '棚帳': (1, 'Function ある(n)\n    Dim x As New 勘定\nEnd Function\n'),
        '勘定': (2, 'Public Sub 数える()\nEnd Sub\n'),
        '掛け直し場': (1, 'Public Sub 掛け直し()\nEnd Sub\n'),
        '使わない': (1, 'Public Sub 別()\nEnd Sub\n'),
        '別フォーム': (3, ''),
    }
    assert hf.public_names(cands['コンボ道具'][1]) == {'下書き', '列', '版', '棚か'}
    assert hf.module_deps('x = コンボ道具.棚か(1)\n', cands) == ['コンボ道具', '棚帳', '勘定']
    assert hf.module_deps('下書き = "使わない"\n', cands)[0] == 'コンボ道具'          # 裸の Public 変数・字の中は当てない
    assert '使わない' not in hf.module_deps('下書き = "使わない"\n', cands)
    assert hf.module_deps('Application.OnTime Now, "\'" & ThisWorkbook.Name & "\'!掛け直し"\n', cands) == ['掛け直し場']
    assert hf.module_deps('別フォーム.Show\nobj.別 1\n', cands) == []      # フォームはたどらない・.別 は他の物の中身
    assert hf.module_deps('MsgBox 1\n', cands) == []
    # その場で宣言した名前（引数・Dim・モジュールの Private）は、ほかのモジュールの Public な名前と取り違えない
    own = ('Private 版 As String\nSub a(下書き As String)\n    下書き = 版\nEnd Sub\n'
           'Sub b()\n    Dim 列 As Long: 列 = 1\nEnd Sub\nSub c()\n    下書き = "x"\nEnd Sub\n')
    assert hf.module_deps(own.split('Sub c')[0], cands) == []
    assert hf.module_deps(own, cands) == ['コンボ道具', '棚帳', '勘定']            # c の下書きは宣言していない
    assert 'x' not in hf._free_names('Dim x As 勘定: Set x = New 勘定\n') and '勘定' in hf._free_names('Dim x As 勘定\n')


def test_drop_foreign_catches_forms_called_without_a_dot():
    code = ('Private Function 名前を聞く() As String\n    With 名前入力フォーム\n        .Show\n    End With\n'
            '    Unload 名前入力フォーム\nEnd Function\n')
    new, out = hf.drop_foreign(code, ['名前を聞く'], {'名前入力フォーム'}, '元.xlam')
    assert len(out) >= 2 and all('名前入力フォーム' in why for _p, _l, why in out)
    live = [ln for ln in new.split('\n') if ln.strip() and not ln.strip().startswith("'")]
    assert not any('名前入力フォーム' in ln for ln in live)


def test_drop_foreign_comments_calls_into_modules_left_in_the_source_book():
    text = ('Public Sub 開く()\n    道具.x\nEnd Sub\n\nPrivate Sub 走査()\n    n = 0\n'
            '    If a = 1 _\n       And Not 道具.棚か(a) Then\n        n = 1\n    End If\nEnd Sub\n\n'
            'Private Sub btn_Click()\n    s = "道具.字"\n    フォーム二.Show\n    私の道具.y\n    t = 1\nEnd Sub\n')
    new, out = hf.drop_foreign(text, ['走査', 'btn_Click'], {'道具', 'フォーム二'}, '元.xlam')
    assert [(p, w.split('」')[0].split('「')[1]) for p, _l, w in out] == [('走査', '道具'), ('btn_Click', 'フォーム二')]
    assert '    道具.x' in new                                  # 写した手続きでないので触らない
    assert "    n = 0\n    ' [通らない] If a = 1 _" in new and "    ' [通らない] End If\nEnd Sub" in new
    assert '    s = "道具.字"' in new and "' [通らない] フォーム二.Show" in new
    assert '    私の道具.y' in new and '    t = 1' in new         # 名前の一部だけが同じな物は落とさない
    assert hf.drop_foreign(text, ['走査'], set(), '元.xlam') == (text, [])
    # 元のブックのマクロを字で呼ぶ（OnTime・Run）行も落とす。ただの字や、このブックにあるマクロはそのまま
    term = ('Private Sub UserForm_Terminate()\n    Application.OnTime Now, "\'" & ThisWorkbook.Name & "\'!掛け直し"\n'
            '    Application.Run "掛け直し"\n    Application.Run "ここのマクロ"\n    MsgBox "掛け直し"\nEnd Sub\n')
    new, out = hf.drop_foreign(term, ['UserForm_Terminate'], set(), '元.xlam', {'掛け直し'})
    assert len(out) == 2 and '掛け直し（マクロ）' in out[0][2]
    assert "' [通らない] Application.OnTime" in new and "' [通らない] Application.Run \"掛け直し\"" in new
    assert '    Application.Run "ここのマクロ"' in new and '    MsgBox "掛け直し"' in new


def test_userform_with_dynamic_controls_fonts_and_names_move():
    """12/18 秀コンボの 22 個を写して出た穴: With で囲んだコントロール・Me.Controls(式)・コントロールを入れる変数・Font・
    大文字小文字の違うイベント名・読み替えと同じ名前・文の後の 1 行 If・コントロールを受け取る手続き・ボタンのダブルクリック"""
    ctrls = [
        {'name': 'btnA', 'type': 'CommandButton', 'left': 8, 'top': 8, 'width': 40, 'height': 20, 'caption': 'A'},
        {'name': 'btnB', 'type': 'CommandButton', 'left': 60, 'top': 8, 'width': 40, 'height': 20, 'caption': '閉じる'},
        {'name': 'lst一覧', 'type': 'ListBox', 'left': 8, 'top': 40, 'width': 90, 'height': 60},
        {'name': 'txt名前', 'type': 'TextBox', 'left': 8, 'top': 110, 'width': 90, 'height': 18, 'value': ''},
        {'name': 'lblMsg', 'type': 'Label', 'left': 8, 'top': 140, 'width': 90, 'height': 18, 'caption': ''},
    ]
    code = ('Option Explicit\nPrivate 答え As String\n'
            'Private Sub UserForm_Initialize()\n    Dim n As Variant\n    For Each n In Array("btnA", "btnB")\n'
            '        With Me.Controls(n)\n            .BackColor = RGB(1, 2, 3)\n            .Font.Bold = True\n        End With\n'
            '    Next n\n    With lst一覧\n        .AddItem "a"\n        If .ListCount > 0 Then .ListIndex = 0\n    End With\n'
            '    With Sheets(txt名前.Value)\n        .Range("A1").Value = 1\n    End With\nEnd Sub\n'
            'Private Sub btnA_Click()\n    Dim btn As MSForms.CommandButton, i As Long\n    For i = 1 To 2\n'
            '        Set btn = Me.Controls("btn" & Chr(64 + i))\n        btn.Caption = i\n        btn.Font.Size = 12\n    Next i\n'
            '    答え = "x"\n    名前 = Trim$(txt名前.Text): If Len(名前) = 0 Then txt名前.SetFocus: Exit Sub\n'
            '    lblMsg.Font.Name = "Meiryo"\n    If lblMsg.Visible Then btnA.Tag = btnB.Caption\nEnd Sub\n'
            'Private Sub BTNB_click()\n    Unload Me\nEnd Sub\n'
            'Private Sub 戻す(ByVal lb As MSForms.ListBox)\n    lb.ListIndex = 0\nEnd Sub\n'
            'Private Sub btnA_DblClick(ByVal Cancel As MSForms.ReturnBoolean)\n    戻す lst一覧\n    Unload Me\nEnd Sub\n')
    decls, procs = hf.form_procs(code)
    report = {}
    vba = hf.userform_macro('HF_試', '試をHTMLで開く', '試の応答', '試.html', '試', 'b.xlsm', ctrls, ['btnA'],
                            hf.event_bodies(code), None, procs, decls, report)
    assert vba.splitlines()[1] == 'Option Explicit' and 'Private 答え_元 As String' in vba
    assert report['renamed'] == {'答え': '答え_元'}
    init = _moved(vba, 'UserForm_Initialize')
    assert '値(CStr(n) & ".BackColor") = CStr(RGB(1, 2, 3)): HF_性質札.Item(CStr(n) & ".BackColor") = 値(CStr(n) & ".BackColor")' in init
    assert '値(CStr(n) & ".Font.Bold") = IIf(True, "1", "0"): HF_性質札.Item(CStr(n) & ".Font.Bold") = 値(CStr(n) & ".Font.Bold")' in init
    assert 'lst一覧_並び = HF_足す(lst一覧_並び, "a")' in init and 'If HF_件数(lst一覧_並び) > 0 Then lst一覧_選び = 0' in init
    assert 'With Sheets(CStr(値("txt名前")))' in init and '.Range("A1").Value = 1' in init
    a = _moved(vba, 'btnA_Click')
    assert 'Dim btn As String, i As Long' in a and 'btn = CStr("btn" & Chr(64 + i))' in a
    assert '答え(btn & ".Caption") = CStr(i): HF_性質札.Item(btn & ".Caption") = 答え(btn & ".Caption")' in a
    assert '答え(btn & ".Font.Size") = CStr(12): HF_性質札.Item(btn & ".Font.Size") = 答え(btn & ".Font.Size")' in a
    assert '答え_元 = "x"' in a and '答え("lblMsg.Font.Name") = CStr("Meiryo"): HF_性質札.Item("lblMsg.Font.Name") = 答え("lblMsg.Font.Name")' in a
    # 欄の性質を読む・Tag を持たせる → 控え（開くときに元のフォームの値）
    assert 'If (HF_性質("lblMsg.Visible") = "1") Then HF_性質札.Item("btnA.Tag") = CStr(HF_性質("btnB.Caption"))' in a
    assert 'Private HF_性質の元 As Object' in vba and '    HF_性質札.Item("btnB.Caption") = "閉じる"' in vba
    assert '    HF_性質札.Item("lblMsg.Visible") = "1"' in vba and 'Private Function HF_性質(ByVal 鍵 As String) As String' in vba
    assert '名前 = Trim$(CStr(HF_今("txt名前"))): If Len(名前) = 0 Then 答え("__focus") = "txt名前": Exit Sub' in a
    assert 'btnB_Click' in report['moved'] and 'Private Sub btnB_Click()' in vba      # BTNB_click もボタン btnB の物
    # コントロールを引数で受ける手続きは、渡した欄ごとの写し（戻す_lst一覧）になる
    assert '戻す' not in report['moved'] and '戻す_lst一覧' in report['moved']
    assert _moved(vba, '戻す_lst一覧') == ['lst一覧_選び = 0']
    assert _moved(vba, 'btnA_DblClick') == ['戻す_lst一覧', '答え("__close") = "1"']
    assert not any('引数' in w for _p, _l, w in report['notes'])
    assert ('btnA', 'dblclick', 'btnA_DblClick') in report['field_events']
    doc, _ = hf.userform_html('試', {'inside_width': 200, 'inside_height': 200}, ctrls, ['btnA'], report['events'])
    assert 'data-ask="btnA" data-ctl="btnA" data-on="dblclick:btnA_DblClick"' in doc
    assert "'Font.Bold', 'Font.Italic', 'Font.Size', 'Font.Name'" in doc
    # 元に Option Explicit が無ければ付けない（宣言していない変数を使っている）
    code2 = 'Private Sub btnA_Click()\n    AAA = txt名前.Text\nEnd Sub\n'
    decls, procs = hf.form_procs(code2)
    vba = hf.userform_macro('HF_試', '試をHTMLで開く', '試の応答', '試.html', '試', 'b.xlsm', ctrls, ['btnA'],
                            hf.event_bodies(code2), None, procs, decls, {})
    assert vba.splitlines()[1].startswith("' ") and 'AAA = CStr(HF_今("txt名前"))' in vba
    # 行の継続: 読み替えない行は元の改行のまま、読み替えて 1023 字を超える行は ' & _' で分ける
    long = ' & _\n'.join(f'        "{"あ" * 300}{i}"' for i in range(4))
    code3 = f'Private Sub btnA_Click()\n    s = "x" & _\n{long}\n    t = txt名前.Text & _\n{long}\nEnd Sub\n'
    decls, procs = hf.form_procs(code3)
    vba = hf.userform_macro('HF_試', '試をHTMLで開く', '試の応答', '試.html', '試', 'b.xlsm', ctrls, ['btnA'],
                            hf.event_bodies(code3), None, procs, decls, {})
    body = _moved(vba, 'btnA_Click')
    assert body[0] == 's = "x" & _' and max(len(x) for x in vba.splitlines()) < 1023
    assert any(x.startswith('t = CStr(HF_今("txt名前")) & ') and x.endswith(' & _') for x in body)


_EVENT_CODE = '''Option Explicit
Private Sub UserForm_Initialize()
    txt名前.Value = "はじめ"
    txt名前.SetFocus
End Sub
Private Sub UserForm_Activate()
    chk済.Value = True
End Sub
Private Sub txt名前_Change()
    If Me.txt名前.Value = "" Then MsgBox "空です", vbExclamation
End Sub
Private Sub txt名前_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(txt名前.Value) > 3 Then Cancel = True
End Sub
Private Sub chk済_Click()
    txt名前.Value = "済んだ"
End Sub
Private Sub txt名前_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    KeyAscii = 0
End Sub
Private Sub btn保存_Click()
    Range("A1").Value = txt名前.Value
    Unload Me
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    Range("B1").Value = txt名前.Value
    txt名前.Value = ""
End Sub
'''


def test_userform_field_events_activate_and_close_move():
    """欄の Change・Click・Exit はその時に開いたまま頼む（data-on）、Activate は Initialize の後、
    開いたときの SetFocus は __focus、QueryClose は窓が閉じた後に呼ぶ。KeyPress は移さない"""
    decls, procs = hf.form_procs(_EVENT_CODE)
    events = hf.event_bodies(_EVENT_CODE)
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            _uf_controls(), [], events, None, procs, decls, report)
    vba.encode('cp932')
    assert _moved(vba, 'UserForm_Initialize') == ['値("txt名前") = "はじめ"', '値("__focus") = "txt名前"']
    assert '    Set 答え = 値\n    UserForm_Initialize' in vba and '\n    UserForm_Activate   ' in vba
    assert '値("__応答") = "\'" & ThisWorkbook.Name & "\'!HF_登録.登録の応答"' in vba
    assert _moved(vba, 'txt名前_Change') == ['If CStr(HF_今("txt名前")) = "" Then 答え("__error") = "空です"']
    assert 'Private Sub txt名前_Exit(Cancel As Boolean)' in vba and 'ReturnBoolean' not in vba
    assert '            HF_止め = False: txt名前_Exit HF_止め: If HF_止め Then 答え("__focus") = "txt名前"' in vba
    assert '    Dim HF_止め As Boolean' in vba and '        Case "chk済_Click"' in vba
    assert report['events'] == {'txt名前': 'change:txt名前_Change blur:txt名前_Exit', 'chk済': 'change:chk済_Click'}
    assert 'txt名前_KeyPress' not in report['moved']
    # 閉じた後: キャンセルは ×（0）、決定はコードで閉じた（1）。欄に書く行はもう窓が無いので残す
    assert _moved(vba, 'UserForm_QueryClose')[0] == 'Range("B1").Value = CStr(値("txt名前"))'
    assert "' [移せない] txt名前.Value = \"\"" in vba
    assert ('    If 結果 Is Nothing Then\n        Set 値 = CreateObject("Scripting.Dictionary"): Set 答え = 値\n'
            '        UserForm_QueryClose HF_閉じ止め, vbFormControlMenu') in vba
    assert '    Set 値 = 結果: Set 答え = 結果\n    UserForm_QueryClose HF_閉じ止め, vbFormCode' in vba
    assert '    Dim HF_閉じ止め As Integer' in vba
    doc, _ = hf.userform_html('登録', {'inside_width': 200, 'inside_height': 100}, _uf_controls(), [], report['events'])
    assert 'data-on="change:txt名前_Change blur:txt名前_Exit"' in doc and 'data-on="change:chk済_Click"' in doc
    assert "querySelectorAll('[data-on]')" in doc and "params.get('__focus')" in doc and 'while (busy) if (!await after(name)) return null;' in doc
    # 常駐: 閉じたらの Sub の中で、閉じ方ごとに呼ぶ
    vba2 = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                             _uf_controls(), ['btn保存'], events, '登録を閉じた', procs, decls, {})
    tail = vba2[vba2.index('Public Sub 登録を閉じた'):]
    assert ('    Else\n        Set 値 = 結果: Set 答え = 結果\n        UserForm_QueryClose HF_閉じ止め, vbFormCode') in tail
    assert tail.index('    Dim HF_閉じ止め As Integer') < tail.index('    If 結果 Is Nothing Then')
    assert all(line.count('"') % 2 == 0 for line in vba.splitlines() if not line.lstrip().startswith("'"))


_KEY_CODE = '''Option Explicit
Private Sub UserForm_Activate()
    txt名前.SelStart = 0
    txt名前.SelLength = Len(txt名前.Text)
End Sub
Private Sub txt名前_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyDown
            次へ 1
            KeyCode = 0
        Case vbKeyReturn
            txt名前.IMEMode = fmIMEModeOff
            KeyCode = 0
    End Select
End Sub
Private Sub chk済_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    Range("A1").Value = KeyAscii
End Sub
Private Sub txt名前_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    If Me.txt名前.IMEMode <> fmIMEModeOn Then Me.txt名前.IMEMode = fmIMEModeOn
End Sub
Private Sub 次へ(ByVal n As Long)
    txt名前.SelStart = Len(txt名前.Text)
End Sub
'''


def test_userform_keys_selection_ime_and_needless_events_move():
    """KeyDown は扱うキーだけ頼む（data-keys・KeyCode = 0 は stop）、どのキーでも動く KeyPress は移さない、
    SelStart・SelLength は __sel、IMEMode は __ime（デザイナーの IMEMode も）、ホイールと IME だけの MouseMove は要らない"""
    decls, procs = hf.form_procs(_KEY_CODE)
    ctrls = _uf_controls()
    for c in ctrls:
        if c['name'] == 'txt名前':
            c['ime'] = 4
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            ctrls, [], hf.event_bodies(_KEY_CODE), None, procs, decls, report)
    vba.encode('cp932')
    assert _moved(vba, 'UserForm_Activate') == [
        '値("__sel") = "txt名前": 値("__selstart") = 0',
        '値("__sel") = "txt名前": 値("__sellength") = Len(CStr(値("txt名前")))']
    assert '    値("__ime") = "hiragana"' in vba and vba.index('値("__ime") = "hiragana"') < vba.index('    UserForm_Activate')
    assert 'Private Sub txt名前_KeyDown(KeyCode As Integer, ByVal Shift As Integer)' in vba
    assert _moved(vba, 'txt名前_KeyDown')[4:6] == ['Case vbKeyReturn', '答え("__ime") = "off"']
    assert '            HF_キー = CInt("0" & 値("__key")): txt名前_KeyDown HF_キー, CInt("0" & 値("__shift"))' in vba
    assert "const [name, more] = steps.shift().split('?');" in hf.PART_SCRIPT
    assert '    Dim HF_キー As Integer' in vba
    assert _moved(vba, '次へ') == ['答え("__sel") = "txt名前": 答え("__selstart") = Len(CStr(HF_今("txt名前")))']
    assert report['keys'] == {'txt名前': 'keydown:txt名前_KeyDown:13,40:stop'}
    assert 'chk済_KeyPress' not in report['moved'] and any(p == 'chk済_KeyPress' for p, _l, _w in report['notes'])
    assert report['needless'] == ['txt名前_MouseMove'] and 'txt名前_MouseMove' not in report['moved']
    doc, _ = hf.userform_html('登録', {'inside_width': 200, 'inside_height': 100}, ctrls, [], report['events'], report['keys'])
    assert 'data-keys="keydown:txt名前_KeyDown:13,40:stop"' in doc
    assert "querySelectorAll('[data-keys]')" in doc and "select(params.get('__sel')" in doc
    assert 'IMEを合わせる 頼みの窓, CStr(答え("__ime"))' in hf._VBA_MODULE and 'ImmGetDefaultIMEWnd' in hf._VBA_MODULE
    assert all(line.count('"') % 2 == 0 for line in vba.splitlines() if not line.lstrip().startswith("'"))


def test_userform_tabstrip_renders_tab_bar_only():
    """TabStrip はページを持たないタブの帯（中の欄は上に重なる）。今のタブは隠し欄、Change はタブを押したときに開いたまま頼む"""
    ctrls = [
        {'name': 'ts', 'type': 'TabStrip', 'left': 0, 'top': 0, 'width': 200, 'height': 100, 'value': 1,
         'pages': [{'name': 'Tab1', 'caption': '個人'}, {'name': 'Tab2', 'caption': '法人'}]},
        {'name': 'lbl名', 'type': 'Label', 'left': 8, 'top': 30, 'width': 60, 'height': 18, 'caption': '氏名'},
    ]
    doc, skipped = hf.userform_html('t', {'inside_width': 220, 'inside_height': 120}, ctrls, on={'ts': 'change:ts_Change'})
    assert skipped == []
    assert 'class="mp ts"' in doc and 'name="ts" value="1" data-on="change:ts_Change"' in doc
    assert doc.count('data-tab=') == 2 and '<div class="mpage"' not in doc


def test_key_allow_recognizes_only_the_range_discard_idiom():
    ok = ['Private Sub t_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)',
          '    If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0',
          'End Sub']
    assert hf._key_allow(ok[1:2]) == [(48, 57)]
    assert hf._key_allow(['If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 8 Then', 'KeyAscii = 0', 'End If']) == [(48, 57)]
    assert hf._key_allow(['If KeyAscii = 13 Then Call x']) is None          # これはキーの頭の扱い
    assert hf._key_allow(['If KeyAscii < 48 Or KeyAscii > 57 Then KeyAscii = 0', 'Beep']) is None   # ほかの仕事がある
    # 数字と小数点だけ（Not の形・And <> の形・Select Case の形）
    assert hf._key_allow(['If Not (KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 46) Then KeyAscii = 0']) == [(46, 46), (48, 57)]
    assert hf._key_allow(['If (KeyAscii < 48 Or KeyAscii > 57) And KeyAscii <> 46 And KeyAscii <> 8 Then KeyAscii = 0']) == [(46, 46), (48, 57)]
    assert hf._key_allow(['Select Case KeyAscii', 'Case 48 To 57, 46, 8', 'Case Else', 'KeyAscii = 0', 'End Select']) == [(46, 46), (48, 57)]
    assert hf._key_allow(['If KeyAscii < 48 Or KeyAscii > Len(x) Then KeyAscii = 0']) is None   # 式が読めない


def test_userform_spin_label_click_and_allow_render():
    ctrls = [
        {'name': 'spn', 'type': 'SpinButton', 'left': 90, 'top': 8, 'width': 18, 'height': 20, 'value': 3, 'min': 0.0, 'max': 9.0,
         'small_change': 2.0},
        {'name': 'txt', 'type': 'TextBox', 'left': 8, 'top': 8, 'width': 70, 'height': 20, 'value': ''},
        {'name': 'lbl', 'type': 'Label', 'left': 8, 'top': 40, 'width': 60, 'height': 16, 'caption': '押す'},
    ]
    doc, skipped = hf.userform_html('t', {'inside_width': 200, 'inside_height': 80}, ctrls,
                                    on={'spn': 'change:spn_Change', 'lbl': 'click:lbl_Click'}, allow={'txt': '48-57'})
    assert skipped == []
    assert 'class="spin"' in doc and 'name="spn" value="3" data-min="0" data-max="9" data-step="2" data-on="change:spn_Change"' in doc
    assert 'data-ctl="lbl" data-on="click:lbl_Click"' in doc and 'data-allow="48-57"' in doc


def test_userform_mousemove_color_becomes_hover_and_reset_mousemove_is_dropped():
    """MouseMove で色を定数に変えるだけなら画面の data-hover（Excel には頼まない）。元に戻す MouseMove は要らない"""
    canon = {'btn': 'btn', 'txt': 'txt'}
    got = hf._hover_assign(['    btn.BackColor = RGB(255, 230, 150)', '    Me.txt.Font.Bold = True'], 'btn', canon)
    assert got == [('btn', 'BackColor', '9889535'), ('txt', 'Font.Bold', '1')]
    assert hf._hover_assign(['.ForeColor = &HFF&'], 'btn', canon) == [('btn', 'ForeColor', '255')]
    assert hf._hover_assign(['btn.BackColor = vbRed'], None, canon) == [('btn', 'BackColor', '255')]
    assert hf._hover_assign(['btn.BackColor = x'], 'btn', canon) is None            # 定数でない
    assert hf._hover_assign(['btn.Caption = "a"'], 'btn', canon) is None           # 字の差し替えは戻せない
    assert hf._hover_assign(['btn.BackColor = vbRed', 'Call foo'], 'btn', canon) is None   # ほかの仕事がある
    doc, _ = hf.userform_html('t', {'inside_width': 200, 'inside_height': 60},
                              [{'name': 'btn', 'type': 'CommandButton', 'left': 8, 'top': 8, 'width': 60, 'height': 20, 'caption': '押'}],
                              hover={'btn': [['btn', 'BackColor', '9889535']]})
    assert 'data-hover="[[&quot;btn&quot;, &quot;BackColor&quot;, &quot;9889535&quot;]]"' in doc


def test_html_form_check_runs_convert_shot_and_test_with_the_same_values(monkeypatch):
    """html-form-check は置き直し・写真・試しを 1 回で。名前=値 は写真と試しの両方、--ask は試しの steps、--stay は開いたまま頼むボタン"""
    seen = {}
    monkeypatch.setattr(hf, 'cmd_html_form_from_userform', lambda ns: seen.update(vars(ns)) or True)
    monkeypatch.setattr(hf, 'call_log_write', lambda *a, **k: None)
    args = argparse.Namespace(posargs=['F', '件数=3', '備考=x'], name='N', ask=['a_Change'], stay=['btn'], resident=False,
                              with_modules=True, cancel=False, keep=True)
    assert hf.cmd_html_form_check(args) is True
    assert seen['posargs'] == ['F'] and seen['overwrite'] and seen['png'] and seen['test_flag']
    assert seen['check_pairs'] == [('件数', '3'), ('備考', 'x')] and seen['check_steps'] == ['a_Change']
    assert seen['ask'] == ['btn'] and seen['name'] == 'N' and seen['with_modules'] and seen['check_keep']
    assert hf.cmd_html_form_check(argparse.Namespace(posargs=[])) is False


def test_userform_multipage_value_and_label_caption_move():
    """マルチページの今のページは隠し欄（読む・書く・Change）、ラベルの字は "名前.Caption"。
    On Error と IMEMode だけの MouseMove は要らない仕分けで、その IMEMode は開くときに合わせる"""
    ctrls = [
        {'name': 'mp', 'type': 'MultiPage', 'left': 0, 'top': 0, 'width': 200, 'height': 100, 'value': 1,
         'pages': [{'name': 'p0', 'caption': '一'}, {'name': 'p1', 'caption': '二'}]},
        {'name': 'lbl数', 'type': 'Label', 'left': 8, 'top': 8, 'width': 60, 'height': 18, 'caption': '0 件', 'parent': 'p0'},
        {'name': 'txt探す', 'type': 'TextBox', 'left': 8, 'top': 30, 'width': 60, 'height': 18, 'parent': 'p0', 'value': ''},
        {'name': 'btn数える', 'type': 'CommandButton', 'left': 8, 'top': 60, 'width': 60, 'height': 20, 'caption': '数', 'parent': 'p0'},
    ]
    code = '''Option Explicit
Private Sub btn数える_Click()
    If mp.Value = 1 Then
        lbl数.Caption = Len(txt探す.Text) & " 字"
        mp.Value = 0
        btn数える.Enabled = False
        lbl数.BackColor = RGB(1, 2, 3)
    End If
    Exit Sub
とめる:
    MsgBox "x"
End Sub
Private Sub mp_Change()
    lbl数.Caption = "ページ " & mp.Value
End Sub
Private Sub txt探す_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    On Error Resume Next
    If Me.txt探す.IMEMode <> fmIMEModeOn Then Me.txt探す.IMEMode = fmIMEModeOn
    On Error GoTo 0
End Sub
'''
    decls, procs = hf.form_procs(code)
    report = {}
    vba = hf.userform_macro('HF_数', '数をHTMLで開く', '数の応答', '数.html', '数', 'b.xlsm', ctrls, ['btn数える'],
                            hf.event_bodies(code), None, procs, decls, report)
    vba.encode('cp932')
    assert _moved(vba, 'btn数える_Click') == [
        'If CLng("0" & HF_今("mp")) = 1 Then', '答え("lbl数.Caption") = CStr(Len(CStr(HF_今("txt探す"))) & " 字")',
        '答え("mp") = CStr(0)', '答え("btn数える.Enabled") = IIf(False, "1", "0")',
        '答え("lbl数.BackColor") = CStr(RGB(1, 2, 3))', 'End If', 'Exit Sub', 'とめる:', '答え("__message") = "x"']
    assert _moved(vba, 'mp_Change') == ['答え("lbl数.Caption") = CStr("ページ " & CLng("0" & HF_今("mp")))']
    assert 'Private Function HF_今(ByVal 名 As String) As Variant' in vba
    assert '    値("mp") = "1"' in vba and report['events'] == {'mp': 'change:mp_Change'}
    assert report['needless'] == ['txt探す_MouseMove'] and '    値("__ime") = "on"' in vba
    doc, _ = hf.userform_html('数', {'inside_width': 200, 'inside_height': 100}, ctrls, ['btn数える'], report['events'])
    assert '<input type="hidden" name="mp" value="1" data-on="change:mp_Change">' in doc
    none, _ = hf.userform_html('数', {'inside_width': 200, 'inside_height': 100},
                               [dict(c, style=2) if c['type'] == 'MultiPage' else c for c in ctrls], ['btn数える'])
    assert '<div class="mp notabs"' in none and '<div class="tabs" hidden>' in none and '<div class="mp" id=' in doc
    assert 'data-ctl="lbl数"' in doc and 'data-ask="btn数える" data-ctl="btn数える"' in doc
    assert "addEventListener('htmlform:put'" in doc and 'if (isProp(key)) prop(key, value);' in doc


def test_userform_multi_column_lists_move():
    """列のある一覧の List(行, 列) は HF_列・HF_列を置く（1 行は列を Tab でつなぐ・値は 1 列目）"""
    ctrls = [{'name': 'lst', 'type': 'ListBox', 'left': 0, 'top': 0, 'width': 100, 'height': 60, 'columns': 2},
             {'name': 'txt', 'type': 'TextBox', 'left': 0, 'top': 70, 'width': 100, 'height': 18, 'value': ''},
             {'name': 'btn', 'type': 'CommandButton', 'left': 0, 'top': 90, 'width': 60, 'height': 20, 'caption': '足す'}]
    code = '''Private Sub btn_Click()
    lst.AddItem txt.Text
    lst.List(lst.ListCount - 1, 1) = "表示"
    If lst.ListIndex >= 0 Then txt.Text = lst.List(lst.ListIndex, 0) & lst.List(0)
End Sub
'''
    decls, procs = hf.form_procs(code)
    vba = hf.userform_macro('HF_一', '一をHTMLで開く', '一の応答', '一.html', '一', 'b.xlsm', ctrls, ['btn'],
                            hf.event_bodies(code), None, procs, decls, {})
    vba.encode('cp932')
    assert _moved(vba, 'btn_Click') == [
        'lst_並び = HF_足す(lst_並び, CStr(HF_今("txt")))',
        'lst_並び(HF_件数(lst_並び) - 1) = HF_列を置く(lst_並び(HF_件数(lst_並び) - 1), 1, "表示")',
        'If lst_選び >= 0 Then 答え("txt") = HF_列(lst_並び(lst_選び), 0) & HF_列(lst_並び(0), 0)']
    assert 'Private Function HF_列(' in vba and 'Private Function HF_列を置く(' in vba
    assert "return new Option(cols.join('\\u3000'), cols[0]);" in hf.PART_SCRIPT


def test_table_macro_plain_range():
    fields = hf.build_fields(_cols(), {2: (2, 2)})
    vba = hf.table_macro('HF_日報', '日報をHTMLで入力', '日報の入力', '日報_入力.html', '日報', 'A1:F3', fields,
                         header_row=1, first_col=1, last_col=6)
    vba.encode('cp932')
    assert 'Public Sub 日報をHTMLで入力()' in vba
    assert '"日付", Date, _' in vba
    assert '"担当<者>_list", 入力規則の選択肢(表のシート.Cells(2, 2)))' in vba
    assert 'HTMLフォームの値を書く 行.Cells(1, 4), 結果("件数"), "数"' in vba
    assert 'IIf(結果("済") = "1", "○", "")' in vba
    assert '.Copy 行の範囲(' in vba and 'ListRows' not in vba
    assert 'Private Const 見出しの行 As Long = 1, 左の列 As Long = 1, 右の列 As Long = 6' in vba
    assert '"__応答", "\'" & ThisWorkbook.Name & "\'!HF_日報.日報の応答", _' in vba
    assert 'Public Function 日報の応答(ByVal 頼み As String, ByVal 値 As Object) As Object' in vba
    assert '答え("日付") = Date' in vba and '一行書く = 行.Row' in vba
    assert 'Application.Run(応答マクロ, 頼み, 値)' in hf._VBA_MODULE
    assert hf.fill_string([('a', '1')], True, ['引く', '登録']).endswith('__steps=%E5%BC%95%E3%81%8F%2C%E7%99%BB%E9%8C%B2&__action=cancel')
    assert 'Private Const 入力の列 As String = "1,2,3,4,5,6"' in vba and '次の番号' not in vba


def test_table_macro_list_object_and_boolean():
    cols = _cols()
    cols[4]['type_meta'] = {'type': 'bool', 'true_val': 'True', 'false_val': 'False'}
    fields = hf.build_fields(cols, {})
    vba = hf.table_macro('HF_T', 'TをHTMLで入力', 'Tの入力', 'T_入力.html', 'S', 'B2:G9', fields,
                         list_object='テーブル1')
    assert '表のシート.ListObjects("テーブル1")' in vba and 'ListRows.Add.Range' in vba
    assert '行.Cells(1, 5).Value = (結果("済") = "1")' in vba
    assert '_list' not in vba


def _col(header, i, control='txt', type_meta='text'):
    return {'header': header, 'col_index': i, 'control': control, 'type_meta': type_meta, 'items': None,
            'required': False, 'multiline': False, 'is_date': False}


def test_fmt_kind_reads_number_formats():
    got = [hf.fmt_kind(f) for f in ('General', '@', 'm/d', 'yyyy/m/d h:mm', 'h:mm', '[h]:mm', '0%', '#,##0',
                                    '[$-ja-JP]ggge"年"m"月"d"日"', '0.00E+00', '"第"0"回"', '¥#,##0;[Red]-¥#,##0', 'G/標準')]
    assert got[-1] is None and got[:-1] == [None, 'text', 'date', 'datetime', 'time', 'time', 'percent', 'number', 'date', 'number', 'number', 'number']


def test_header_and_body_skip_title_rows_and_stop_at_total():
    assert hf.header_offset([['会員名簿', None, None], ['※ 注', None, None], ['No', '氏名', '区分'], [None] * 3]) == 2
    assert hf.header_offset([['日付', '担当', '件数'], ['x', 'y', 1]]) == 0
    # 式だけの用意した行は表の中、合計の字か縦に足す式で止まる
    vals = [[None, '', ''], [None, '', ''], ['合計', None, 0]]
    fs = [[None, '', '=IF(RC[-1]="","",RC[-1])'], [None, '', '=IF(RC[-1]="","",RC[-1])'], ['合計', None, '=SUM(R[-2]C:R[-1]C)']]
    assert hf.scan_body(vals, fs) == (2, 2, (1, '合計'))
    assert hf.scan_body([['a', 1], [None, 1]], [['a', '1'], [None, '=SUM(R[-1]C:R[-1]C)']]) == (1, 1, None)
    # 行ごとの横の合計（年計）は合計の行ではない。何も無い行で止まる
    assert hf.scan_body([['x', 3], [None, None]], [['x', '=SUM(RC[-12]:RC[-1])'], [None, None]]) == (1, None, None)


def test_build_fields_uses_formats_values_and_numbers():
    cols = [_col('No', 1, type_meta='number'), _col('日付', 2, type_meta='number'), _col('時刻', 3, type_meta='number'),
            _col('税率', 4, type_meta='number'), _col('品名', 5), _col('メモ', 6, 'combo', {'type': 'combo'}),
            _col('入会日', 7), _col('数量', 8)]
    vals = {1: [1.0, 2.0], 5: ['りんご', 'みかん', 'りんご'], 6: ['a', 'b']}
    fields = hf.build_fields(cols, {}, {2: 'date', 3: 'time', 4: 'percent'}, vals)
    assert [f['control'] for f in fields] == ['auto', 'date', 'time', 'percent', 'datalist', 'text', 'date', 'number']
    assert fields[4]['items'] == ['みかん', 'りんご'] and fields[5]['items'] == []
    assert [k for k, _v in hf.sample_pairs(fields)][:2] == ['日付', '時刻']          # 番号の列は試しの値にも出ない
    page = hf.form_html('売上の入力', fields)
    assert 'name="No"' not in page and 'type="time"' in page and '税率（%）' in page
    vba = hf.table_macro('HF_S', 'SをHTMLで入力', 'Sの入力', 'S_入力.html', 'S', 'A3:H24', fields,
                         header_row=3, first_col=1, last_col=8, total=(1, '合計'))
    vba.encode('cp932')
    assert 'If IsEmpty(行.Cells(1, 1).Value) Then 行.Cells(1, 1).Value = 次の番号(行.Cells(1, 1), 見出しの行)' in vba
    assert 'HTMLフォームの値を書く 行.Cells(1, 4), 結果("税率"), "割合"' in vba
    assert 'Private Const 合計の見出し As String = "合計", 合計の見出しの列 As Long = 1' in vba
    assert 'Private Const 入力の列 As String = "2,3,4,5,6,7,8"' in vba


def test_many_fields_go_two_columns():
    fields = hf.build_fields([_col(f'項目{i}', i) for i in range(1, 10)] + [_col('備考', 10)], {})
    fields[-1]['control'] = 'textarea'
    page = hf.form_html('多い', fields)
    assert '<div class="cols">' in page and 'data-width="760"' in page and '<div class="wide">' in page
    assert 'data-width="460"' in hf.form_html('少ない', fields[:8])


def test_vba_ident_makes_valid_names():
    for raw in ('日報', '2026 売上・集計', '___', 'A-B'):
        assert check_vba_identifier(hf.vba_ident(raw) + 'をHTMLで入力') is None, raw


def test_pairs_and_fill_string():
    assert hf.parse_pairs(['a=1', 'b=x=y']) == [('a', '1'), ('b', 'x=y')]
    with pytest.raises(ValueError):
        hf.parse_pairs(['oops'])
    assert hf.fill_string([], False) == '__go=1'
    s = hf.fill_string([('件数', '3'), ('備考', 'a b&c')], True)
    assert parse_qsl(s) == [('件数', '3'), ('備考', 'a b&c'), ('__action', 'cancel')]


def test_diff_finds_new_row_and_changed_cell():
    before = {'日報': (1, 1, [['日付', '件数'], ['46374', '2']], [['日付', '件数'], [46374.0, 2.0]]),
              '大きい': None}
    after = {'日報': (1, 1, [['日付', '件数'], ['46374', '5'], ['46375', '3']],
                      [['日付', '件数'], [46374.0, 5.0], [46375.0, 3.0]]),
             '大きい': None}
    got = [(r, c, hf._show(bv), hf._show(av)) for _n, r, c, _bf, _af, bv, av in hf.diff(before, after)]
    assert got == [(2, 2, '2', '5'), (3, 1, '(空)', '46375'), (3, 2, '(空)', '3')]


def test_commands_are_wired():
    import vba_manager
    parser = vba_manager.build_parser()
    sub = next(a for a in parser._actions if isinstance(a, argparse._SubParsersAction))
    table = vba_manager._raw_command_table()
    for name in ('html-form-module', 'html-form-from-table', 'html-form-shot', 'html-form-test'):
        assert name in sub.choices and name in table, name
    opts = {o: a.dest for a in sub.choices['html-form-test']._actions for o in a.option_strings}
    assert opts['--cancel'] == 'cancel' and opts['--keep'] == 'keep' and opts['--ask'] == 'ask'
    opts = {o: a.dest for a in sub.choices['html-form-from-table']._actions for o in a.option_strings}
    assert opts['--test'] == 'test_flag' and opts['--overwrite'] == 'overwrite'
    from vbam_structure import VALUE_COMMANDS
    assert 'html-form-test' in VALUE_COMMANDS


def test_cdp_websocket_frames_round_trip():
    """手書きの websocket: 送る枠は文字・覆面付きで長さ 126 以上も通り、返事は分かれた枠でも id で拾う"""
    import json
    import socket
    import struct
    import threading
    a, b = socket.socketpair()
    cdp = object.__new__(hf._Cdp)
    cdp.sock, cdp.buf, cdp.n = a, b'', 0
    seen = []

    def server():
        f = b.makefile('rb')
        b0, b1 = f.read(2)
        n = b1 & 0x7F
        if n == 126:
            n = struct.unpack('>H', f.read(2))[0]
        mask = f.read(4)
        msg = json.loads(bytes(x ^ mask[i % 4] for i, x in enumerate(f.read(n))))
        seen.append((b0, bool(b1 & 0x80), msg))
        ev = json.dumps({'method': 'Page.x'}).encode()
        b.sendall(bytes([0x01, 3]) + ev[:3] + bytes([0x80, len(ev) - 3]) + ev[3:])
        rep = json.dumps({'id': msg['id'], 'result': {'v': 'ok' * 100}}).encode()
        b.sendall(struct.pack('>BBH', 0x81, 126, len(rep)) + rep)
        f.close()

    t = threading.Thread(target=server)
    t.start()
    try:
        got = cdp.call('Runtime.evaluate', {'expression': 'x' * 200})
    finally:
        t.join(5)
        a.close()
        b.close()
    assert seen[0][0] == 0x81 and seen[0][1]
    assert seen[0][2]['method'] == 'Runtime.evaluate' and seen[0][2]['params']['expression'] == 'x' * 200
    assert got['result']['v'] == 'ok' * 100


_CURLINE_CODE = '''Option Explicit
Private Sub txtA_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ' 最終行で下方向、先頭行で上方向のキーを飲み込む
    Select Case KeyCode
        Case vbKeyDown, vbKeyPageDown
            If txtA.CurLine >= txtA.lineCount - 1 Then KeyCode = 0
        Case vbKeyUp, vbKeyPageUp
            If txtA.CurLine <= 0 Then KeyCode = 0
    End Select
End Sub
Private Sub txtB_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Dim 送り As Long
    Select Case KeyCode
        Case vbKeyDown: 送り = 1
        Case vbKeyUp: 送り = -1
        Case Else: Exit Sub
    End Select
    KeyCode = 0
    On Error Resume Next
    Dim 行 As Long
    行 = txtB.CurLine + 送り
    If 行 < 0 Then 行 = 0
    If 行 > txtB.lineCount - 1 Then 行 = txtB.lineCount - 1
    txtB.CurLine = 行
End Sub
Private Sub txtC_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyDown, vbKeyPageDown
            If txtC.CurLine >= txtC.lineCount - 1 Then KeyCode = 0: Exit Sub
        Case vbKeyUp, vbKeyPageUp
            If txtC.CurLine <= 0 Then KeyCode = 0: Exit Sub
    End Select
    If KeyCode = 13 And (Shift And 2) = 2 Then
        KeyCode = 0
        Range("A1").Value = 1
    End If
End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    SaveSetting "app", "form", "Left", CStr(Me.Left)
    SaveSetting "app", "form", "Top", CStr(Me.Top)
    Range("B1").Value = txtC.Text
End Sub
Private Sub UserForm_Initialize()
    cmbX.ListRows = 10
End Sub
'''


def test_userform_multiline_edge_keys_scrolling_window_position_and_listrows_are_not_needed():
    """複数行の欄の「端で ↑↓ を止める」「行送り」は textarea がもともとやる。窓の位置を覚える手・ListRows も要らない"""
    ctrls = [{'name': n, 'type': 'TextBox', 'left': 8, 'top': 8 + i * 30, 'width': 100, 'height': 20, 'value': ''} for i, n in enumerate(('txtA', 'txtB', 'txtC'))]
    ctrls.append({'name': 'cmbX', 'type': 'ComboBox', 'left': 8, 'top': 100, 'width': 100, 'height': 20, 'value': ''})
    decls, procs = hf.form_procs(_CURLINE_CODE)
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            ctrls, [], hf.event_bodies(_CURLINE_CODE), None, procs, decls, report)
    assert report['needless'] == ['txtA_KeyDown', 'txtB_KeyDown']
    assert 'txtA_KeyDown' not in report['moved'] and 'txtB_KeyDown' not in report['moved']
    assert [p for p, _l, _w in report['notes']] == []
    # 端で止める行を落としても、Ctrl+Enter など本来のキーは残り、矢印は stop の対象にならない
    assert report['keys'] == {'txtC': 'keydown:txtC_KeyDown:13:stop'}
    assert "' （元: If txtC.CurLine >= txtC.lineCount - 1 Then KeyCode = 0: Exit Sub）" in vba
    assert 'QueryClose' in ''.join(report['moved']) and "SaveSetting" not in vba.replace("' （元: SaveSetting", '')
    assert "（元: SaveSetting" in vba and 'ListRows' in vba and 'cmbX.ListRows = 10）← HTML の窓では要らない' in vba
    vba.encode('cp932')


_MOUSE_CODE = '''Option Explicit
Private Sub lstItems_MouseUp(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    If Button = 2 Then ' 右クリック
        btnEdit_Click
    End If
End Sub
Private Sub btnEdit_Click()
    Range("A1").Value = lstItems.Value
End Sub
Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal x As Single, ByVal y As Single)
    表示更新
End Sub
Private Sub 表示更新()
    Range("B1").Value = 1
End Sub
'''


def test_userform_right_click_and_window_mousemove_ask_at_the_right_moment():
    """MouseUp の「右ボタンなら〜」は右クリック（contextmenu）のとき、窓の MouseMove が手続きを呼ぶだけなら窓に乗ったとき 1 回だけ頼む"""
    ctrls = [{'name': 'lstItems', 'type': 'ListBox', 'left': 8, 'top': 8, 'width': 100, 'height': 60},
             {'name': 'btnEdit', 'type': 'CommandButton', 'left': 8, 'top': 80, 'width': 60, 'height': 20, 'caption': '編集'}]
    decls, procs = hf.form_procs(_MOUSE_CODE)
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            ctrls, ['btnEdit'], hf.event_bodies(_MOUSE_CODE), None, procs, decls, report)
    assert report['events'] == {'lstItems': 'contextmenu:lstItems_MouseUp', '__form': 'mouseenter:UserForm_MouseMove'}
    assert 'Private Sub lstItems_MouseUp()' in vba and _moved(vba, 'lstItems_MouseUp') == ['btnEdit_Click']
    assert 'Private Sub UserForm_MouseMove()' in vba and _moved(vba, 'UserForm_MouseMove') == ['表示更新']
    assert '        Case "lstItems_MouseUp"' in vba and '            lstItems_MouseUp' in vba and 'UserForm_MouseMove HF_止め' not in vba
    doc, _ = hf.userform_html('t', {'inside_width': 200, 'inside_height': 120}, ctrls, on=report['events'])
    assert '<form data-on="mouseenter:UserForm_MouseMove">' in doc and 'data-on="contextmenu:lstItems_MouseUp"' in doc
    assert "e.type === 'contextmenu'" in doc
    assert hf._right_click_body(['If Button = 1 Then', 'x', 'End If']) is None
    assert hf._right_click_body(['If Button = 2 Then x', 'y']) is None
    assert hf._right_click_body(['If Button = 2 Then x']) == ['x']


_CHILD_CODE = '''Option Explicit
Private Function 名前を聞く(ByVal 説明 As String, ByVal 初期値 As String) As String
    With 名前入力フォーム
        .lblMsg.Caption = 説明
        .txtName.text = 初期値
        .StartUpPosition = 0
        .Top = Application.Top + (Application.Height - .Height) / 2
        .Show
        If .決定 Then 名前を聞く = .入力値
    End With
    Unload 名前入力フォーム
End Function
Private Sub btnNew_Click()
    Range("A1").Value = 名前を聞く("名前は", "")
End Sub
'''


def test_userform_calling_another_form_opens_its_html_macro_with_start_values():
    """別のフォームを呼ぶ手（With F … .Show … .決定）は、そのフォームも HTML にして開くマクロを呼ぶ。
    初めの値は HF_持ち込み で渡し、呼ばれる側の Public な変数は呼ぶ側が読む"""
    ctrls = [{'name': 'btnNew', 'type': 'CommandButton', 'left': 8, 'top': 8, 'width': 60, 'height': 20, 'caption': '新規'}]
    child = {'name': '名前入力フォーム', 'module': 'HF_名前入力フォーム', 'macro': '名前入力フォームをHTMLで開く',
             'pubs': {'入力値', '決定'}, 'ctl': {'lblMsg': 'Label', 'txtName': 'TextBox'}}
    decls, procs = hf.form_procs(_CHILD_CODE)
    report = {}
    vba = hf.userform_macro('HF_一覧', '一覧をHTMLで開く', '一覧の応答', '一覧.html', '一覧', 'b.xlsm', ctrls, ['btnNew'],
                            hf.event_bodies(_CHILD_CODE), None, procs, decls, report, children=[child])
    body = _moved(vba, '名前を聞く')
    assert 'HF_持ち込み().Item("lblMsg.Caption") = CStr(説明)' in body
    assert 'HF_持ち込み().Item("txtName") = 初期値' in body
    assert 'HF_名前入力フォーム.名前入力フォームをHTMLで開く HF_持ち込み(True)' in body
    assert 'If HF_名前入力フォーム.決定 Then 名前を聞く = HF_名前入力フォーム.入力値' in body
    assert not any('StartUpPosition' in x and not x.startswith("'") for x in body) and not any(x.startswith('Unload') for x in body)
    assert report['notes'] == []
    assert 'Private HF_持ち込み辞書 As Object' in vba and 'Private Function HF_持ち込み(' in vba
    # 呼ばれる側: 開くマクロが初めの値を受け、Public な変数は Public のまま・開くたびに初めに戻す
    child_code = 'Option Explicit\nPublic 入力値 As String\nPublic 決定 As Boolean\nPrivate Sub btnOK_Click()\n    決定 = True\nEnd Sub\n'
    cd, cp = hf.form_procs(child_code)
    cv = hf.userform_macro('HF_名前入力フォーム', '名前入力フォームをHTMLで開く', '応答', '名前入力フォーム.html', '名前入力フォーム', 'b.xlsm',
                           [{'name': 'txtName', 'type': 'TextBox', 'left': 8, 'top': 8, 'width': 60, 'height': 20, 'value': ''},
                            {'name': 'btnOK', 'type': 'CommandButton', 'left': 8, 'top': 40, 'width': 60, 'height': 20, 'caption': 'OK', 'default': True}],
                           [], hf.event_bodies(child_code), None, cp, cd, {}, as_child=True)
    assert 'Public Sub 名前入力フォームをHTMLで開く(Optional ByVal 持ち込み As Object = Nothing)' in cv
    assert '\nPublic 入力値 As String\nPublic 決定 As Boolean\n' in cv and '    入力値 = ""' in cv and '    決定 = False' in cv
    assert 'For Each HF_鍵 In 持ち込み.Keys: 値(HF_鍵) = 持ち込み(HF_鍵): Next' in cv


_SIZE_CODE = '''Option Explicit
Private Sub UserForm_Initialize()
    With Me.Controls.Add("Forms.Label.1", "lblTab")   ' 選んでいるタブの名前
        .Left = 218: .Top = 75: .width = 123: .Height = 16
        .TextAlign = 3          ' fmTextAlignRight
        .BackStyle = 0          ' 透明
        .Font.Bold = True
        .Font.Size = 10
        .ForeColor = RGB(0, 70, 160)
    End With
    Me.Controls("lblTab").Caption = "表示中：自動"
End Sub
Private Sub UserForm_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    If Me.Height < 450 Then
        Me.Height = 520
        txtA.Height = 332
    Else
        Me.Height = 390
        txtA.Height = 205
    End If
End Sub
'''


def test_fixed_count_loop_that_makes_controls_is_unrolled_and_absorbed():
    body_with = [
        '    Dim i As Long',
        '    For i = 1 To 3',
        '        With Me.Controls.Add("Forms.CommandButton.1", "btnDay" & i)',
        '            .Caption = "日" & i',
        '            .Left = 10 + (i - 1) * 50',
        '            .Top = 40: .Width = 45',
        '        End With',
        '    Next i',
    ]
    body_set = [
        '    For k = 1 To 2',
        '        Set b = Me.Controls.Add("Forms.Label.1", "lbl" & CStr(k))',
        '        b.Caption = k',
        '        b.Top = k * 20',
        '    Next',
    ]
    procs = {'UserForm_Initialize': {'kind': 'Sub', 'name': 'UserForm_Initialize', 'body': body_with},
             'Sub2': {'kind': 'Sub', 'name': 'Sub2', 'body': body_set}}
    unrolled = hf._unroll_control_loops(procs)
    assert not any(ln.strip().startswith(('For ', 'Next')) for ln in unrolled['UserForm_Initialize']['body'])
    out, added = hf._absorb_controls_add(unrolled, [])
    got = {c['name']: c for c in added}
    assert sorted(got) == ['btnDay1', 'btnDay2', 'btnDay3', 'lbl1', 'lbl2']
    assert got['btnDay2']['caption'] == '日2' and got['btnDay2']['left'] == 60 and got['btnDay3']['left'] == 110
    assert got['btnDay1']['top'] == 40 and got['btnDay1']['width'] == 45 and got['btnDay1']['type'] == 'CommandButton'
    assert got['lbl2']['caption'] == '2' and got['lbl2']['top'] == 40
    # 当てはまらないループ（回数が変数・中に他の文）はそのまま
    keep = {'A': {'kind': 'Sub', 'name': 'A', 'body': ['    For i = 1 To n', '        With Me.Controls.Add("Forms.Label.1", "x" & i)', '        End With', '    Next i']},
            'B': {'kind': 'Sub', 'name': 'B', 'body': ['    For i = 1 To 2', '        Debug.Print i', '        With Me.Controls.Add("Forms.Label.1", "y" & i)', '        End With', '    Next i']}}
    assert hf._unroll_control_loops(keep) == keep


def test_userform_window_height_double_click_and_runtime_label_move():
    """窓の地のダブルクリックで Me.Height を替える手・実行中に作る定数だけのラベルは、HTML に最初からある欄にする"""
    ctrls = [{'name': 'txtA', 'type': 'TextBox', 'left': 8, 'top': 8, 'width': 100, 'height': 205, 'value': '', 'multiline': True}]
    decls, procs = hf.form_procs(_SIZE_CODE)
    procs, added = hf._absorb_controls_add(procs, ctrls)
    assert [(c['name'], c['left'], c['top'], c['width'], c['height'], c['font_size'], c['bold']) for c in added] == [('lblTab', 218, 75, 123, 16, 10, True)]
    assert added[0]['css'] == 'text-align:right;background:transparent;color:#0046a0'
    ctrls = ctrls + added
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm', ctrls, [],
                            hf.event_bodies(_SIZE_CODE), None, procs, decls, report, size={'Height': 390, 'Width': 300})
    assert report['notes'] == [] and report['events'] == {'__form': 'dblclick:UserForm_DblClick'}
    init = _moved(vba, 'UserForm_Initialize')
    assert init[0].startswith("' （元: With Me.Controls.Add") and any('".Caption") = CStr("表示中：自動")' in x for x in init)
    dbl = _moved(vba, 'UserForm_DblClick')
    assert 'If CLng(Val(HF_性質("_form.Height"))) < 450 Then' in ' '.join(dbl) or 'If Val(HF_性質("_form.Height")) < 450 Then' in ' '.join(dbl)
    assert '答え("_form.Height") = CStr(520): HF_性質札.Item("_form.Height") = 答え("_form.Height")' in dbl
    assert '答え("txtA.Height") = CStr(332): HF_性質札.Item("txtA.Height") = 答え("txtA.Height")' in dbl
    assert '    HF_性質札.Item("_form.Height") = "390"' in vba
    doc, _ = hf.userform_html('t', {'inside_width': 300, 'inside_height': 240, 'width': 300, 'height': 390}, ctrls, [], report['events'])
    assert 'data-form-height="390"' in doc and '<form data-on="dblclick:UserForm_DblClick">' in doc
    assert 'data-ctl="lblTab"' in doc and 'text-align:right;background:transparent;color:#0046a0' in doc
    assert "name === '_form'" in doc and "e.type === 'dblclick' && e.target !== form" in doc


_ANYKEY_CODE = '''Option Explicit
Private Sub lst_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    出力
End Sub
Private Sub txt_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
    集計
End Sub
Private Sub 出力()
    Range("A1").Value = lst.Value
    Unload Me
End Sub
Private Sub 集計()
    Range("A2").Value = txt.Value
End Sub
'''


def test_userform_any_key_press_that_closes_the_window_is_asked_once_for_every_key():
    """どのキーでも動く KeyPress は、窓を閉じる手だけ移す（頼むのは 1 回で終わる）。閉じない手は打つたびになるので移さない"""
    ctrls = [{'name': 'lst', 'type': 'ListBox', 'left': 8, 'top': 8, 'width': 100, 'height': 60},
             {'name': 'txt', 'type': 'TextBox', 'left': 8, 'top': 80, 'width': 100, 'height': 20, 'value': ''}]
    decls, procs = hf.form_procs(_ANYKEY_CODE)
    report = {}
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm', ctrls, [],
                            hf.event_bodies(_ANYKEY_CODE), None, procs, decls, report)
    assert report['keys'] == {'lst': 'keypress:lst_KeyPress:*'} and 'lst_KeyPress' in report['moved']
    assert [p for p, _l, w in report['notes'] if 'どのキーでも' in w] == ['txt_KeyPress']
    assert _moved(vba, '出力') == ['Range("A1").Value = HF_項目(lst_並び, lst_選び)', '答え("__close") = "1"']
    doc, _ = hf.userform_html('t', {'inside_width': 200, 'inside_height': 120}, ctrls, [], report['events'], report['keys'])
    assert 'data-keys="keypress:lst_KeyPress:*"' in doc and "codes === '*' ? null" in doc and '(want && !want.includes(code))' in doc

