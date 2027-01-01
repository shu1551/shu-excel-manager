"""turbo-shift（画面で組むシフト表）の試験。Excel は使わない"""
import datetime
import os
import re
from types import SimpleNamespace as NS

import vbam_analysis as va
import vbam_shift as vs

D = datetime.datetime


def _rows(days, names, body=None, head='氏名', above=()):
    body = body or [[None] * len(days) for _n in names]
    return [*[list(x) for x in above], [head, *days], ['', *('月火水木金土日' * 6)[:len(days)]], *[[n, *b] for n, b in zip(names, body)], ['合計', *([3.0] * len(days))]]


def test_holidays():
    want = '1/1 1/11 2/11 2/23 3/21 3/22 4/29 5/3 5/4 5/5 7/19 8/11 9/20 9/23 10/11 11/3 11/23'.split()
    assert [f'{d.month}/{d.day}' for d in vs.holidays(2027)] == want
    got = {f'{d.month}/{d.day}' for d in vs.holidays(2026)}
    assert {'5/6', '9/21', '9/22', '9/23'} <= got and len(got) == 18


def test_find_grid():
    """日付そのもの・1 日からの数字・月をまたぐ表。曜日の行と合計の行は人に数えない"""
    g, why = vs.find_grid(_rows([D(2027, 1, 21 + i) if i < 11 else D(2027, 2, i - 10) for i in range(31)], ['佐藤', '鈴木', '高橋']), 3, 2)
    assert why is None and (g['day_row'], g['day_col'], g['name_row'], g['name_col'], g['n'], g['dates']) == (3, 3, 5, 2, 31, True)
    assert g['names'] == ['佐藤', '鈴木', '高橋'] and g['start'] == datetime.date(2027, 1, 21)
    for title in ('令和9年2月 勤務表', '2027年2月', '２０２７年２月分', D(2027, 2, 1)):
        g, why = vs.find_grid(_rows([float(i) for i in range(1, 32)], ['佐藤', '鈴木'], above=[[None, title], []]))
        assert why is None and (g['n'], g['start'], g['month_cell']) == (28, datetime.date(2027, 2, 1), (1, 2))
    rows = _rows([f'{(20 + i) % 31 + 1}日' for i in range(31)], ['佐藤', '鈴木'])
    assert '何年何月' in vs.find_grid(rows)[1]
    g, _ = vs.find_grid(rows, month=(2027, 1))
    assert (g['n'], g['start'], g['month_cell']) == (31, datetime.date(2027, 1, 21), None)
    rows = [['No', '所属', '氏名', *[float(i) for i in range(1, 11)]], *[[float(i), 'A課', n, *[None] * 10] for i, n in enumerate(['佐藤', '鈴木', '高橋'])]]
    assert vs.find_grid(rows, month=(2027, 1))[0]['name_col'] == 3
    assert '見つかりません' in vs.find_grid([['品名', '数'], ['りんご', 3.0]])[1]
    assert '2 つあります' in vs.find_grid(_rows([D(2027, 1, i) for i in range(1, 15)], ['佐藤', '佐藤']))[1]


def test_kinds_and_need():
    body = [['早番', '日勤', '夜勤', '明', '公休', '有休', '日勤'] * 4, ['日勤', '夜勤', '明', '公休', '早番', '日勤', '研修'] * 4]
    work, rest, ake, other = vs.guess_kinds(body)
    assert work == ['早番', '日勤', '夜勤'] and (rest, ake) == ('公休', '明') and set(other) == {'有休', '研修'}
    assert vs.guess_kinds([['', '']]) == ([], '休', '', [])
    assert vs.parse_kinds('早,遅、夜') == [('早', False), ('遅', False), ('夜', True)] and vs.parse_kinds('日*,夜') == [('日', True), ('夜', False)]
    days = [datetime.date(2027, 1, 4 + i) for i in range(7)]
    red = {d for d in days if d.weekday() > 4}
    assert vs.guess_need([['早'] * 5 + ['休'] * 2, ['早'] * 7], days, [('早', False)], red) == [(2, 1)]
    need = vs.guess_need([[''] * 7 for _x in range(12)], days, [('早', False), ('遅', False), ('夜', True)], red)
    assert need == [(3, 2), (2, 2), (2, 2)]


def _grid(**k):
    return dict({'day_row': 4, 'day_col': 2, 'name_col': 1, 'name_row': 5, 'names': ['佐藤', '鈴木'], 'n': 31, 'start': datetime.date(2027, 1, 1), 'dates': True,
                 'month_cell': None, 'body': [[''] * 31] * 2}, **k)


def test_plan():
    a = lambda **k: NS(**dict(dict(kinds=None, need=None, rest=None, max=None, off=None), **k))          # noqa: E731
    p, why = vs.shift_plan(a(), _grid())
    assert why is None and [k for k, _a in p['kinds']] == ['早', '遅', '夜'] and (p['max'], p['off'], p['rest'], p['month_row']) == (5, 10, '休', False)
    p, _ = vs.shift_plan(a(kinds='日,夜*', need='4/3,1', max=6, off=8), _grid(dates=False))
    assert p['need'] == [(4, 3), (1, 1)] and (p['max'], p['off'], p['month_row']) == (6, 8, True)
    assert '--need' in vs.shift_plan(a(need='3/2'), _grid())[1] and '7 つを超え' in vs.shift_plan(a(kinds='1,2,3,4,5,6,7,8'), _grid())[1]
    assert '同じ字' in vs.shift_plan(a(kinds='早,休'), _grid())[1]


def test_module_and_screen():
    """マクロは CP932 で書け、置き換えの印が残らない。画面は外のネットを読まない"""
    shape = {'table': None, 'sheet': 'シフト "1月"👍', 'code_name': 'Sheet1', 'header_row': 4, 'first_col': 1, 'last_col': 32}
    src = vs.shift_module(shape, _grid(month_cell=(1, 28)), 'シフト表', 'ThisWorkbook.Path & "\\シフト画面"', 'シフト表.html')
    src.encode('cp932')
    assert not re.search(r'@[A-Z0-9]+@', src) and src.count('\r\n') == src.count('\n') and '月のセル As String = "AB1"' in src
    assert 'Public Sub シフト表を組む()' in src and 'Public Function シフト表のシフト窓口(' in src and max(len(x.encode('cp932')) for x in src.split('\r\n')) < 1000
    names = re.findall(r'(?m)^(?:Public |Private )?(?:Sub|Function) (\w+)', src)
    assert len(names) == len(set(names))
    html = vs.shift_html()
    assert html.count('/*DATA*/null/*END*/') == 1 and '<!--動き-->' in html and not re.search(r'(?:src|href)="(?:https?:)?//', html)
    assert all(os.path.getsize(os.path.join(va.PARTS_DIR, f)) > 500 for f in vs.PART_FILES)
    note = open(os.path.join(va.PARTS_DIR, 'LICENSES.txt'), encoding='utf-8').read()
    assert 'highs-js 1.16.1' in note and 'Copyright (c) 2026 HiGHS' in note


def test_lock():
    """確定の鍵: 表の名前は表ごとに変わり、画面・計算・マクロの 3 つがそろって鍵を知っている"""
    shape = {'table': None, 'sheet': '夜勤表', 'code_name': 'Sheet1', 'header_row': 4, 'first_col': 1, 'last_col': 32}
    src = vs.shift_module(shape, _grid(), '夜勤表', 'ThisWorkbook.Path', '夜勤表.html')
    assert vs._tables('夜勤表')['確定'] == '夜勤表_確定' and 'If 表.Name = "夜勤表" & "_確定"' in src and 'シフト表_' not in src
    assert src.count('今のマス(') == 3 and src.count(', 確定を読む(範囲))') == 2 and '確定を書く 範囲, 元, 新' in src
    assert 'Val(Mid$(新' not in src and 'Val(Mid$(元' not in src          # 鍵の字 a～h を Val で読むと 0（空き）になり、マスが消える
    model = open(os.path.join(va.PARTS_DIR, 'shift_model.js'), encoding='utf-8').read()
    assert 'D.lock&&D.lock[p][d]' in model and model.count('kept(') >= 2 and 'lock' in vs.shift_html()


def test_book_name_with_quote():
    """名前に ' の入ったブックでも、写真と試し撃ちの呼び出しが通る"""
    from vbam_turbo import _resolve_turbo_macro
    assert _resolve_turbo_macro(NS(Name="台 '2.xlsm"), 'TS_表.表を組む') == "'台 ''2.xlsm'!TS_表.表を組む"
