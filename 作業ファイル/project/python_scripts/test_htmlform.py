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
    assert 'data-ask="btnOK" data-default accesskey="k"' in doc and 'data-cancel accesskey="s"' in doc
    assert "const dflt = form.querySelector('[data-default]');" in doc and "if (closing) deliver('OK', collect());" in doc
    vba = hf.userform_macro('HF_名', '名をHTMLで開く', '名の応答', '名.html', '名', 'b.xlsm', ctrls, ['btnOK'],
                            {'UserForm_Initialize': ['    a = Array(1, _', '        2)']})
    assert '値("txt分類") = "範囲"\n    値("txt分類") = 値("txt分類") & vbCrLf & "AI"' in vba
    assert 'Case "btnOK"   \' O K' in vba and '「O K」を受け取りました' in vba
    assert "'   a = Array(1, _（次の行へ続く）" in vba
    assert all(line.count('"') % 2 == 0 for line in vba.splitlines() if not line.lstrip().startswith("'"))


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


def test_userform_to_html_keeps_layout_names_and_roles():
    doc, skipped = hf.userform_html('登録', {'inside_width': 300, 'inside_height': 180}, _uf_controls(), ['btn引く'])
    assert skipped == ['img（Image）'] and hf.PART_MARK in doc
    assert '<label class="lbl" for="u2" style="left:16px;top:21px' in doc          # 左のラベルは欄の名になる
    assert 'name="txt名前"' in doc and 'name="fra区分" value="opt正" checked' in doc
    assert doc.index('class="frame"') < doc.index('value="opt正"') < doc.index('name="chk済"')   # フレームの中
    assert 'data-ask="btn引く"' in doc and 'data-cancel' in doc and 'class="default"' in doc
    assert '<input type="hidden" name="押したボタン" value="btn保存">' in doc
    assert 'data-width="408" data-height="297"' in doc and 'height:24px;display:none">隠' in doc
    events = hf.event_bodies('Private Sub btn保存_Click()\n    Range("A1").Value = Me.txt名前.Value\nEnd Sub\n'
                             'Private Sub UserForm_Initialize()\n    Me.txt名前.Value = "x"\nEnd Sub\n')
    vba = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            _uf_controls(), ['btn引く'], events)
    vba.encode('cp932')
    assert '値("txt名前") = ""' in vba and '値("chk済") = "0"' in vba and '値("fra区分") = "opt正"' in vba
    assert "'   Range(\"A1\").Value = Me.txt名前.Value" in vba and "'   Me.txt名前.Value = \"x\"" in vba
    assert 'Case "btn保存"' in vba and 'Case "btn閉じる"' not in vba
    assert 'Public Function 登録の応答(' in vba and 'HTMLフォームを辞書で開く(ThisWorkbook.Path & "\\登録.html", 値)' in vba
    assert 'Public Function HTMLフォームを辞書で開く(' in hf._VBA_MODULE
    res = hf.userform_macro('HF_登録', '登録をHTMLで開く', '登録の応答', '登録.html', '登録', 'b.xlsm',
                            _uf_controls(), ['btn引く', 'btn保存'], events, '登録を閉じた')
    res.encode('cp932')
    assert 'If Not HTMLフォームを常駐で開く(ThisWorkbook.Path & "\\登録.html", 値, "\'" & ThisWorkbook.Name & "\'!HF_登録.登録を閉じた") Then' in res
    assert 'Public Sub 登録を閉じた(ByVal 結果 As Object)' in res and 'Select Case 結果(' not in res
    assert res.count('End Sub') == 2 and 'Case "btn保存"' in res
    vba = hf._VBA_MODULE
    assert 'Public Function HTMLフォームを常駐で開く(' in vba and 'Public Sub HTMLフォームの常駐を見張る(Optional' in vba
    assert 'Application.OnTime 見張りの時刻,' in vba and 'Public Sub HTMLフォームの常駐を止める(' in vba
    assert 'FindWindowW(0, StrPtr' not in vba and vba.count('Edgeの窓(題)') == 3
    assert vba.count('Private Function 窓を開く(') == 1 and '待つ秒 = 入力を待つ秒' in vba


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
