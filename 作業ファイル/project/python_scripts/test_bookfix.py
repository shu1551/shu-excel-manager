# -*- coding: utf-8 -*-
"""book-fix（閉じたブックを写しで直して試す）の純 Python の試験（Excel を起こさない）"""
import json

import pytest

import vbam_bookfix as bf

MOD = "Option Explicit\r\n\r\n' 集める\r\nSub 集計()\r\n    Dim n As Long\r\n    n = 1\r\nEnd Sub\r\n\r\nPrivate Function 集計_数(ByVal a As Long) As Long\r\n    集計_数 = a\r\nEnd Function"


def test_plan_replaces_one_line_and_whole_proc():
    out, made = bf.plan_edits({'道具': MOD}, [
        {'proc': '集計', 'old': 'N=1', 'new': 'n = 2'},
        {'proc': '集計_数', 'code': 'Private Function 集計_数(ByVal a As Long) As Long\n    集計_数 = a + 1\nEnd Function'}])
    assert made == []
    assert out['道具'][5] == '    n = 2'
    assert out['道具'][-2:] == ['    集計_数 = a + 1', 'End Function']
    assert len(out['道具']) == len(MOD.split('\r\n'))


def test_plan_adds_to_module_and_top():
    out, made = bf.plan_edits({'道具': MOD}, [{'module': '道具', 'top': 'Private 控え As Long'},
                                             {'module': '新', 'add': 'Sub 足す()\nEnd Sub\n'}])
    assert made == ['新']
    assert out['新'] == ['Option Explicit', '', 'Sub 足す()', 'End Sub']
    assert out['道具'].index('Private 控え As Long') < out['道具'].index("' 集める")


def test_plan_tells_every_miss_at_once():
    with pytest.raises(ValueError) as ex:
        bf.plan_edits({'道具': MOD, '別': MOD}, [
            {'proc': '無い', 'old': 'a', 'new': 'b'}, {'proc': '集計', 'old': 'n = 1', 'new': ''},
            {'proc': '集計', 'module': '道具', 'old': 'n = 9', 'new': ''}, {'module': '道具', 'add': 'Sub 集計()\nEnd Sub'},
            {'module': '道具', 'add': "' ✓"}, {'proc': '集計', 'nani': 1},
            {'module': '道具', 'add': 'Sub _試し()\nEnd Sub'}])
    text = str(ex.value)
    for word in ('1 本目: 無い がありません', '2 本目: 集計 が 2 か所', '3 本目', '見つかりません', '4 本目: 道具 に同じ名前', '5 本目: VBA に入れられない', '6 本目: 読めない項目', '7 本目: ', '_ 始まり'):
        assert word in text


def test_line_ops_rebuild_the_text_and_keep_the_declaration():
    old = ['Sub a()', 'x', 'y', 'End Sub']
    new = ['Sub a(b)', 'x', 'p', 'q', 'End Sub', '', 'Sub c()', 'End Sub']
    got = list(old)
    ops = bf.line_ops(old, new)
    for kind, at, ls in ops:
        if kind == 'replace':
            got[at - 1] = ls[0]
        elif kind == 'delete':
            del got[at - 1:at - 1 + len(ls)]
        else:
            got[at - 1:at - 1] = ls
    assert got == new
    assert ('replace', 1, ['Sub a(b)']) in ops


def test_case_changes_ignore_spacing():
    assert bf.case_changes({'m': ['x.Value=1', 'a']}, {'m': ['x.Value = 1', 'a']}) == []
    assert bf.case_changes({'m': ['x.Value = 1']}, {'m': ['x.value = 1']}) == [('m', 'x.Value = 1', 'x.value = 1')]


def test_harness_passes_arguments_as_literals():
    code = bf.harness([{'run': '道具.集計'}, {'run': '数', 'args': [1, 'a"b\nc', None, True], 'is': 3}])
    assert '    道具.集計\r\n' in code
    assert 'r = 数(1, "a""b" & vbLf & "c", Empty, True)' in code


def test_same_compares_numbers_text_and_blank():
    assert bf._same(3.0, '3', 3) and bf._same(None, '', None) and bf._same('=1+', '=1+', '=1+')
    assert bf._same('長い文', '長い文', {'has': 'い'}) and not bf._same(None, '', 'x') and not bf._same('x', 'x', None)


def test_load_script_tells_misses_before_excel(tmp_path):
    book = tmp_path / '本.xlsm'
    book.write_bytes(b'x')
    good = {'book': str(book), 'tests': [{'run': 'a'}]}
    p = tmp_path / 'd.json'
    p.write_text(json.dumps(good), encoding='utf-8')
    assert bf.load_script(str(p))['book'] == str(book)
    for bad in ({'book': 'C:/無い.xlsm'}, {'tests': []}, {'tests': [{'run': 'a', 'nani': 1}]}, {'tests': [{'name': 'a'}]},
                {'tests': [{'run': 'a', 'set': {'A1': 1}}]}, {'files': {'../a': str(book)}}, {'files': {'a': 'C:/無い'}}, {'files': {'a': None}}):
        with pytest.raises(ValueError):
            bf.load_script({**good, **bad})


def test_open_book_is_refused_untouched(tmp_path, monkeypatch):
    book = tmp_path / '本.xlsm'
    book.write_bytes(b'x')
    monkeypatch.setattr(bf, 'is_open', lambda p: True)
    rep = bf.book_fix({'book': str(book), 'tests': [{'run': 'a'}]}, apply=True)
    assert not rep['ok'] and not rep['applied'] and 'vba_fix' in rep['lines'][0]


def _fake(monkeypatch, tmp_path, good):
    class Xl:
        app, fired = object(), {'hit': False}

        def __enter__(self):
            return self

        def __exit__(self, *_):
            pass

    def fix(xl, sc, path, work):
        with open(path, 'wb') as f:
            f.write(b'new')
        return []
    keep = tmp_path / '控え.xlsm'
    monkeypatch.setattr(bf, '_Xl', Xl)
    monkeypatch.setattr(bf, 'fix_copy', fix)
    monkeypatch.setattr(bf, 'run_tests', lambda *a, **k: good)
    monkeypatch.setattr(bf, 'make_backup', lambda p, *a, **k: bf._copy(p, str(keep)))
    book = tmp_path / '本.xlsm'
    book.write_bytes(b'old')
    return book, keep


@pytest.mark.parametrize('ok,apply,want', [(True, True, b'new'), (True, False, b'old'), (False, True, b'old')])
def test_the_real_book_changes_only_when_tests_pass_and_apply(monkeypatch, tmp_path, ok, apply, want):
    book, keep = _fake(monkeypatch, tmp_path, [(ok, 'a', '')])
    rep = bf.book_fix({'book': str(book), 'tests': [{'run': 'a'}]}, apply=apply)
    assert book.read_bytes() == want
    assert rep['applied'] is (want == b'new')
    assert keep.exists() is rep['applied']


def test_apply_without_tests_is_refused(monkeypatch, tmp_path):
    book, _keep = _fake(monkeypatch, tmp_path, [])
    rep = bf.book_fix({'book': str(book), 'edits': [{}]}, apply=True)
    assert not rep['ok'] and book.read_bytes() == b'old'
