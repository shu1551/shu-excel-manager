"""turbo-analyze（触れる分析画面）の試験。Excel は使わない"""
import os
import re

import vbam_analysis as va


def _shape(cols, n=60, table='売上表', formulas=()):
    """cols: [(見出し, 種類, 値の並び)]"""
    return {'sheet': '売上', 'code_name': 'Sheet1', 'table': table, 'address': 'A1:H61', 'header_row': 1, 'first_col': 1,
            'last_col': len(cols), 'data_n': n, 'formulas': list(formulas), 'protected': False,
            'values': {i: list(v) for i, (_h, _k, v) in enumerate(cols, 1)},
            'columns': [{'offset': i, 'header': h, 'kind': k} for i, (h, k, _v) in enumerate(cols, 1)]}


def _cyc(items, n=60):
    return [items[i % len(items)] for i in range(n)]


def _sales(**k):
    return _shape([('番号', '文字', [f'S-{i}' for i in range(60)]), ('日付', '日付', [46000.0 + i for i in range(60)]),
                   ('担当', '文字', _cyc('佐鈴高田')), ('分類', '文字', _cyc('AAABBBCCC')), ('商品', '文字', _cyc([f'品{i}' for i in range(9)])),
                   ('数量', '形:#,##0', _cyc([1.0, 2.0, 3.0])), ('単価', '形:#,##0', _cyc([100.0, 200.0])), ('金額', '形:#,##0', [float(i) * 7 % 31 for i in range(60)])],
                  formulas=['金額'], **k)


def test_roles_and_first_view():
    """番号は数にせず、金額（式）を見る数に、数の多い分け方を棒にする"""
    roles = va.column_roles(_sales())
    assert [c['role'] for c in roles] == ['text', 'date', 'dim', 'dim', 'dim', 'num', 'num', 'num']
    plan, why = va.analysis_plan(roles)
    assert why is None and (plan['value'], plan['agg'], plan['date'], plan['bar'], plan['y'], plan['x']) == ('金額', 'sum', '日付', '商品', '担当', '分類')
    # 片方が決まるともう片方も決まる 2 列は、組にしない
    plan, _ = va.analysis_plan(roles, pairs=lambda a, b: 4 if {a['h'], b['h']} == {'担当', '分類'} else a['distinct'] * b['distinct'])
    assert {plan['y'], plan['x']} != {'担当', '分類'} and plan['y'] == '商品'


def test_roles_of_awkward_columns():
    """連番・年・郵便番号は数にしない。文字の日付は日付。率・点は平均で見る"""
    roles = {c['h']: c['role'] for c in va.column_roles(_shape([
        ('No.', '文字', [float(i) for i in range(1, 61)]), ('通し', '文字', [float(i) for i in range(5, 65)]), ('年度', '文字', _cyc([2024.0, 2025.0])),
        ('郵便番号', '文字', [float(100000 + i * 3) for i in range(60)]), ('受付日', '文字', [f'2026/1/{i % 28 + 1}' for i in range(60)]),
        ('備考', '文字', []), ('達成率', '割合%', [i / 60 for i in range(60)]), ('点', '文字', [float(i * 7 % 40) for i in range(60)])]))}
    assert roles == {'No.': 'text', '通し': 'text', '年度': 'dim', '郵便番号': 'text', '受付日': 'date', '備考': 'text', '達成率': 'num', '点': 'num'}
    plan, _ = va.analysis_plan(va.column_roles(_shape([('組', '文字', _cyc('AB')), ('達成率', '割合%', [i / 60 for i in range(60)])])))
    assert (plan['value'], plan['agg'], plan['bar'], plan['y'], plan['date']) == ('達成率', 'avg', '組', None, None)


def test_named_columns_and_refusals():
    roles = va.column_roles(_sales())
    plan, why = va.analysis_plan(roles, value='数量', by='担当,商品')
    assert why is None and plan['value'] == '数量' and plan['bar'] == '担当' and '商品' in (plan['y'], plan['x'])
    assert '見出し: 番号・日付' in va.analysis_plan(va.column_roles(_sales()), value='無い列')[1]
    assert '日付に使えません' in va.analysis_plan(va.column_roles(_sales()), date='担当')[1]
    only = _shape([('名前', '文字', [f'n{i}' for i in range(60)]), ('点', '文字', [float(i * 7 % 40) for i in range(60)])])
    assert '軸がない' in va.analysis_plan(va.column_roles(only))[1]


def test_module_and_screen():
    """マクロは CP932 で書け、置き換えの印が残らない。画面は外のネットを読まない"""
    for table, sheet in (('売上表', '売上'), (None, '売上 "表"')):
        shape = dict(_sales(table=table), sheet=sheet)
        src = va.analysis_module(shape, '売上', 'ThisWorkbook.Path & "\\分析画面"', '売上.html')
        src.encode('cp932')
        assert not re.search(r'@[A-Z0-9]+@', src) and src.count('\r\n') == src.count('\n')
        assert 'Public Sub 売上を分析画面で開く()' in src and 'Public Function 売上の分析窓口(' in src
        assert ('ListObject' in src) == bool(table) and max(len(x.encode('cp932')) for x in src.split('\r\n')) < 1000
        names = re.findall(r'(?m)^(?:Public |Private )?(?:Sub|Function) (\w+)', src)
        assert len(names) == len(set(names))
    plan, _ = va.analysis_plan(va.column_roles(_sales()))
    html = va.analysis_html(dict(plan, bar='</script>'))
    assert '/*CONFIG*/' not in html and html.count('</script>') == 3 and html.count('/*DATA*/{"cols":[],"rows":[]}/*END*/') == 1
    assert '<!--動き-->' in html and not re.search(r'(?:src|href)="(?:https?:)?//', html)
    assert all(os.path.getsize(os.path.join(va.PARTS_DIR, f)) > 1000 for f in va.PART_FILES)
    note = open(os.path.join(va.PARTS_DIR, 'LICENSES.txt'), encoding='utf-8').read()
    assert 'END OF TERMS AND CONDITIONS' in note and 'Permission is hereby granted' in note
