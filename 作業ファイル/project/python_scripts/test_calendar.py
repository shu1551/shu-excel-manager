"""turbo-calendar（つかんで動かせるカレンダー）の試験。Excel は使わない"""
import os
import re

import vbam_analysis as va
import vbam_calendar as vc
from test_analysis import _cyc, _shape

_D = [46000.0 + i for i in range(60)]


def _plan(cols, n=60, formulas=(), **k):
    return vc.calendar_plan(_shape(cols, n=n, formulas=formulas), **k)


def _yotei(formulas=()):
    return _shape([('番号', '文字', [f'Y-{i:03}' for i in range(60)]), ('予定', '文字', _cyc(['定例会議', '来客', '点検', '提出', '研修'])),
                   ('開始日', '日付', _D), ('曜日', '文字', _cyc('月火水木金')), ('終了日', '日付', _D), ('日数', '文字', _cyc([1.0, 2.0])),
                   ('時刻', '時刻', _cyc([0.375, 0.5])), ('担当', '文字', _cyc('佐鈴高田')), ('分類', '文字', _cyc(['会議', '外出', '締切'])),
                   ('場所', '文字', _cyc(['会議室A', '会議室B']))], formulas=['曜日', '日数', *formulas])


def test_plan_of_a_schedule_table():
    plan, why = vc.calendar_plan(_yotei())
    assert why is None and [plan[k] for k in ('name', 'start', 'end', 'time', 'who', 'kind')] == ['予定', '開始日', '終了日', '時刻', '担当', '分類']
    assert [c['h'] for c in plan['more']] == ['場所', '番号'] and plan['place'] == 0 and plan['edit'] and plan['span']     # 式の列は右の欄に出さない
    plan, _ = vc.calendar_plan(_yotei(['終了日']))
    assert plan['edit'] and not plan['span']
    assert not vc.calendar_plan(_yotei(['開始日', '終了日']))[0]['edit']


def test_plan_of_other_tables():
    """見出しの違う表: 予約・工事・納期・組にならない日付"""
    p, _ = _plan([('予約番号', '文字', [f'{i}' for i in range(60)]), ('受付日', '日付', _D), ('お客様名', '文字', [f'客{i}' for i in range(60)]),
                  ('チェックイン', '日付', _D), ('チェックアウト', '日付', _D), ('部屋', '文字', _cyc(['101', '102', '103'])), ('料金', '形:#,##0', _cyc([8000.0, 9000.0])),
                  ('状態', '文字', _cyc(['予約', '確定', '取消']))])
    assert [p[k] for k in ('name', 'start', 'end', 'who', 'kind')] == ['お客様名', 'チェックイン', 'チェックアウト', '', '状態'] and p['others'] == ['受付日']
    assert p['more'][0] == {'h': '部屋', 't': 's'} and {'h': '料金', 't': 'n'} in p['more']
    p, _ = _plan([('工事名', '文字', [f'工事{i}' for i in range(60)]), ('予定着手日', '日付', _D), ('予定完了日', '日付', _D), ('実績着手日', '日付', _D),
                  ('実績完了日', '日付', _D), ('担当者', '文字', _cyc('佐鈴高')), ('日数', '文字', _cyc([1.0, 3.0]))])
    assert [p[k] for k in ('name', 'start', 'end', 'who', 'kind')] == ['工事名', '予定着手日', '予定完了日', '', '担当者']           # 分ける列が無ければ担当で色分け
    p, _ = _plan([('工事名', '文字', [f'工事{i}' for i in range(60)]), ('工種', '文字', _cyc([f'種{i}' for i in range(12)])), ('着工日', '日付', _D), ('担当者', '文字', _cyc('佐鈴高'))])
    assert (p['kind'], p['who']) == ('工種', '担当者')
    p, _ = _plan([('受注番号', '文字', [f'{i}' for i in range(60)]), ('受注日', '日付', _D), ('得意先', '文字', _cyc([f'社{i}' for i in range(9)])),
                  ('納期', '日付', _D), ('完了日', '日付', _D)])
    assert (p['name'], p['start'], p['end'], p['span']) == ('得意先', '納期', '', False)
    p, _ = _plan([('お客 様名', '文字', _cyc('ABCDEFGHIJ')), ('チェック イン', '日付', _D), ('チェック アウト', '日付', _D)])     # 見出しの中の改行（空白になって来る）
    assert (p['name'], p['start'], p['end']) == ('お客 様名', 'チェック イン', 'チェック アウト')
    cols = [('件名', '文字', [f'件{i}' for i in range(60)]), ('開始日', '日付', _D), ('終了日', '日付', [])]
    assert _plan(cols)[0]['end'] == '終了日'                                            # まだ空の終了日も使う
    cols[2] = ('終了日', '日付', _D)
    assert _plan(cols, in_order=lambda a, b: 0.2)[0]['end'] == '' and _plan(cols, in_order=lambda a, b: 1)[0]['end'] == '終了日'


def test_named_columns_and_refusals():
    s = _yotei()
    p, why = vc.calendar_plan(s, title='場所', end='なし', kind='担当', who='なし')
    assert why is None and [p[k] for k in ('name', 'end', 'who', 'kind')] == ['場所', '', '', '担当']
    assert '見出し: 番号・予定' in vc.calendar_plan(s, start='無い列')[1]
    assert '開始日に使えません' in vc.calendar_plan(s, start='担当')[1] and '終了日に使えません' in vc.calendar_plan(s, end='開始日')[1]
    assert '日付の列が見つからない' in _plan([('名前', '文字', _cyc('ABC')), ('点', '文字', _cyc([1.0, 5.0]))])[1]
    assert '予定の名前にする' in _plan([('日付', '日付', _D), ('金額', '形:#,##0', _cyc([1.0, 5.0]))])[1]


def test_module_and_screen():
    """マクロは CP932 で書け、置き換えの印が残らない。画面は外のネットを読まない"""
    for table, sheet in (('予定', '予定表'), (None, '予定 "表"')):
        shape = dict(_yotei(), table=table, sheet=sheet)
        shape['columns'][1]['header'] = '予定"名"👍'
        plan, _ = vc.calendar_plan(shape, title='予定"名"👍')
        src = vc.calendar_module(shape, plan, '予定', 'ThisWorkbook.Path & "\\カレンダー画面"', '予定.html')
        src.encode('cp932')
        assert not re.search(r'@[A-Z0-9]+@', src) and src.count('\r\n') == src.count('\n')
        assert 'Public Sub 予定をカレンダーで開く()' in src and 'Public Function 予定のカレンダー窓口(' in src
        assert ('ListObject' in src) == bool(table) and max(len(x.encode('cp932')) for x in src.split('\r\n')) < 1000
        names = re.findall(r'(?m)^(?:Public |Private )?(?:Sub|Function) (\w+)', src)
        assert len(names) == len(set(names)) and '"予定""名""" & ChrW(' in src
    html = vc.calendar_html(dict(plan, title='</script>'))
    assert '/*CONFIG*/' not in html and html.count('</script>') == 2 and html.count('/*DATA*/[]/*END*/') == 1
    assert '<!--動き-->' in html and not re.search(r'(?:src|href)=\"(?:https?:)?//', html)
    assert all(os.path.getsize(os.path.join(va.PARTS_DIR, f)) > 1000 for f in vc.PART_FILES)
    note = open(os.path.join(va.PARTS_DIR, 'LICENSES.txt'), encoding='utf-8').read()
    assert 'FullCalendar 6.1.22' in note and 'Copyright (c) 2021 Adam Shaw' in note and 'Copyright (c) Oliver Folkerd' in note
