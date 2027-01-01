"""turbo-shift: シフト表を画面で組む（手で組む・自動で組む・足りない日が赤くなる）VBA ターボの画面を作る。

今ある表（日付が横に並び、名前が縦に並ぶ表）ならその表のまま使い、無ければシートから作る。人数・連勤・休み・希望などの決まりは
「○○の決まり」シートの表にあり、開くたびに読む。計算は HiGHS（turbo_parts の highs.js・highs.wasm）で、ネットも AI も要らない。"""
import calendar
import datetime
import json
import os
import re
import time
import unicodedata
from collections import Counter
from pathlib import Path

from vbam_analysis import PARTS_DIR, close_report, fill_module, install_screen
from vbam_core import get_workbook

PART_FILES = ('shift_model.js', 'shift_worker.js', 'highs.js', 'highs.wasm', 'LICENSES.txt')
SCREEN_FOLDER = 'シフト画面'
_MARK = "' 画面で組むシフト表（秀エクセルマネージャー turbo-shift が作成）"
_BASE = datetime.date(1899, 12, 30)
_REST = re.compile(r'(?i)^(?:休み?|公休?|週休|休日|off|[×✕／/\-－ー―])$')
_AKE = re.compile(r'^明け?$|^夜明け?$')
_AFTER = re.compile(r'(?i)夜|深|宿|当直|^N$')
_ORDER = [re.compile(x) for x in (r'早', r'日|^D$', r'中', r'遅|^L$', r'準|^S$', r'夜|深|宿|当直|^N$')]
_NAME = re.compile(r'氏名|名前|職員名|スタッフ|社員名|担当者')
_STOP = re.compile(r'計$|人数|備考|^※')
_WEEK = re.compile(r'^[月火水木金土日](?:曜日?)?$')


def _t(v):
    return '' if v is None else str(int(v)) if isinstance(v, float) and v == int(v) else re.sub(r'\s+', ' ', str(v)).strip()


def _date(v):
    return datetime.date(v.year, v.month, v.day) if hasattr(v, 'year') and hasattr(v, 'month') and v.year > 1901 else None


def month_of(v):
    """セルの中身から年と月（2027/1/1・2027年1月・令和9年1月・2027/1）→ (年, 月) か None"""
    d = _date(v)
    if d:
        return d.year, d.month
    m = re.search(r'(令和|[RrＲ]|)\s*\.?(\d{1,4})\s*[年/.\-]\s*(\d{1,2})\s*(?:月|$)', unicodedata.normalize('NFKC', _t(v)))
    if not m or not 1 <= int(m[3]) <= 12 or (not m[1] and len(m[2]) != 4):
        return None
    return int(m[2]) + (2018 if m[1] else 0), int(m[3])


def holidays(year):
    """その年の日本の祝日（振替休日・国民の休日を含む。今の決まりが続くとして数える）"""
    d, n = datetime.date, lambda m, k: datetime.date(year, m, 1 + (7 - datetime.date(year, m, 1).weekday()) % 7 + 7 * (k - 1))
    eq = lambda a: int(a + 0.242194 * (year - 1980) - (year - 1980) // 4)          # noqa: E731
    out = {d(year, 1, 1), n(1, 2), d(year, 2, 11), d(year, 2, 23), d(year, 3, eq(20.8431)), d(year, 4, 29), d(year, 5, 3), d(year, 5, 4), d(year, 5, 5),
           n(7, 3), d(year, 8, 11), n(9, 3), d(year, 9, eq(23.2488)), n(10, 2), d(year, 11, 3), d(year, 11, 23)}
    one = datetime.timedelta(1)
    for x in sorted(out):
        if x.weekday() == 6:
            while x in out:
                x += one
            out.add(x)
    return sorted(out | {x + one for x in out if x + one * 2 in out and x + one not in out and (x + one).weekday() != 6})


def find_grid(rows, top=1, left=1, month=None):
    """値の並びから、日付が横・名前が縦の表を探す → (見立て, だめな訳)。行と列はシートの番号で返す"""
    best = None
    for r, row in enumerate(rows):
        c = 0
        while c < len(row):
            run, prev = [], None
            for v in row[c:]:
                day = _date(v)
                if day is None and not isinstance(v, bool):
                    m = re.fullmatch(r'(\d{1,2})日?', unicodedata.normalize('NFKC', _t(v)))
                    day = int(m[1]) if m and 1 <= int(m[1]) <= 31 else None
                if day is None or (prev is not None and type(day) is not type(prev)):
                    break
                if prev is not None and not (day == prev + datetime.timedelta(1) if isinstance(day, datetime.date) else day == prev + 1 or (day == 1 and prev >= 28)):
                    break
                run.append(day)
                prev = day
            if len(run) >= 7 and (best is None or len(run) > len(best[2])):
                best = (r, c, run)
            c += max(1, len(run))
    if best is None:
        return None, '日付（1日ずつ）が横に 7 日以上並んだ行が見つかりません'
    r, c, run = best
    cell = lambda i, j: _t(rows[i][j]) if i < len(rows) and j < len(rows[i]) else ''          # noqa: E731

    def people(j):
        i, out, skip = r + 1, [], 0
        while i < len(rows) and not out and skip < 4 and (not cell(i, j) or _WEEK.match(cell(i, c)) or cell(i, j) in ('曜日', '曜')):
            i, skip = i + 1, skip + 1
        first = i
        while i < len(rows) and cell(i, j) and not _STOP.search(cell(i, j)):
            out.append(cell(i, j))
            i += 1
        return first, out
    pick = None
    for j in range(c - 1, -1, -1):
        first, names = people(j)
        words = [x for x in names if not re.fullmatch(r'[\d.\-]+', x)]
        if len(words) < 2 or len(words) < len(names):
            continue
        head = any(_NAME.search(re.sub(r'\s', '', cell(i, j))) for i in range(max(0, r - 1), first))
        score = (head, len(set(names)) / len(names), j)
        if pick is None or score > pick[0]:
            pick = (score, j, first, names)
    if pick is None:
        return None, '日付の行の左下に、名前の列（続けて 2 人以上）が見つかりません'
    _s, nj, first, names = pick
    dup = [k for k, n in Counter(names).items() if n > 1]
    if dup:
        return None, f'同じ名前の行が 2 つあります（{"・".join(dup[:3])}）。1 人 1 行の表で使えます'
    body = [[rows[i][j] if j < len(rows[i]) else None for j in range(c, c + len(run))] for i in range(first, first + len(names))]
    start, mcell = None, None
    if isinstance(run[0], datetime.date):
        start = run[0]
    else:
        if run[0] == 1 and not month:
            for i in range(r, -1, -1):
                for j, v in enumerate(rows[i]):
                    if month_of(v) and not (i == r and c <= j < c + len(run)):
                        month, mcell = month_of(v), (top + i, left + j)
                        break
                if mcell:
                    break
        if not month:
            return None, '何年何月の表か分かりません（--month 2027-1 のように付けてください。月をまたぐ表は始まりの月）'
        try:
            start = datetime.date(month[0], month[1], run[0])
        except ValueError:
            return None, f'{month[0]}年{month[1]}月に {run[0]} 日はありません'
        n = 1
        while n < len(run) and (start + datetime.timedelta(n)).day == run[n]:
            n += 1
        body, run = [x[:n] for x in body], run[:n]
    return {'day_row': top + r, 'day_col': left + c, 'name_col': left + nj, 'name_row': top + first, 'names': names, 'n': len(run), 'start': start,
            'dates': isinstance(run[0], datetime.date), 'month_cell': mcell, 'body': [[_t(v) for v in x] for x in body]}, None


def guess_kinds(body):
    """今ある字から → (勤務の字の並び, 休みの字, 明けの字, そのほかの字)"""
    n = Counter(x for row in body for x in row if x)
    rest = next((x for x, _c in n.most_common() if _REST.match(x)), '休')
    ake = next((x for x, _c in n.most_common() if _AKE.match(x)), '')
    # 休暇や記号は勤務ではない。残りの字のうち、表の 1.5% より多く出る物を勤務とみる
    total = sum(n.values())
    off = re.compile(r'休|有|欠|特|振|代|産|育|忌|慶|希|研|出張|会議|[?？]')
    work = [x for x, k in n.items() if x not in (rest, ake) and not _REST.match(x) and not _AKE.match(x) and not off.search(x) and k >= max(2, total * 0.015)]
    order = lambda x: (next((i for i, p in enumerate(_ORDER) if p.search(x)), 2.5), x)          # noqa: E731
    work.sort(key=order)
    return work, rest, ake, [x for x in n if x not in work and x not in (rest, ake)]


def parse_kinds(text):
    """「早,遅,夜*」→ [(早, False), …]。* は次の日が休みの勤務。1 つも * が無ければ、夜・深・宿直などに付ける"""
    out = [x.strip() for x in re.split(r'[,、，]', str(text or '')) if x.strip()]
    star = any(x.endswith(('*', '＊')) for x in out)
    return [(x.rstrip('*＊'), x.endswith(('*', '＊')) if star else bool(_AFTER.search(x))) for x in out]


def guess_need(body, days, kinds, red):
    """全員分が埋まっている日の人数の真ん中。無ければ、人の 3 分の 2 が出る人数を分ける → [(平日, 土日祝)]"""
    out = []
    for i, (k, _a) in enumerate(kinds):
        pair = []
        for h in (False, True):
            got = sorted(sum(1 for row in body if row[d] == k) for d, x in enumerate(days) if (x in red) == h and all(row[d] for row in body))
            all_ = max(len(kinds), int(len(body) * (0.55 if h else 0.62)))
            pair.append(got[len(got) // 2] if got else all_ // len(kinds) + (1 if i < all_ % len(kinds) else 0))
        out.append(tuple(pair))
    return out


def shift_names(base):
    from vbam_turbo import turbo_ident
    ident = turbo_ident(base, '表')
    return f'TS_{ident}'[:31], f'{ident}を組む', f'{ident}のシフト窓口'


def _tables(base):
    from vbam_turbo import turbo_ident
    ident = turbo_ident(base, '表')
    return {k: f'{ident}_{k}' for k in ('人数', '決まり', '人', '希望', '祝日', '確定')}


_VBA = r'''Attribute VB_Name = "@MOD@"
@MARK@
' マスを押すか「自動で組む」を押すと、シートに勤務の字が入る。人数・決まり・人・希望は「決まり」のシートの表から、開くたびに読む
' 「確定」の表にあるマス（画面の鍵）は、組み直しても動かさない
' 画面と計算の部品はブックの隣の「@FOLDER@」フォルダ（ブックと一緒に動かす）
Private Const 日の行 As Long = @DAYROW@
Private Const 初めの日の列 As Long = @DAYCOL@
Private Const 名の行 As Long = @NAMEROW@
Private Const 名の列 As Long = @NAMECOL@
Private Const 月のセル As String = "@MONTHCELL@"
Private 勤務() As String          ' 1〜勤務の数 と、その次が休みの字
Private 次は休み() As Boolean
Private 明けの字 As String

Public Sub @OPEN@()
    Dim 置き場 As String, 名 As Variant, 紙 As String, 束 As String, 訳 As String
    If InStr(ThisWorkbook.Path, "://") > 0 Then
        MsgBox "OneDrive などネット上の場所にあるブックからは開けません。" & vbCrLf & _
            "ブックと「@FOLDER@」フォルダを、パソコンの中の同じ場所に置いてください。", vbExclamation
        Exit Sub
    End If
    置き場 = @WHERE@
    For Each 名 In Array(@HTML@, "shift_model.js", "shift_worker.js", "highs.js", "highs.wasm")
        If Not CreateObject("Scripting.FileSystemObject").FileExists(置き場 & "\" & 名) Then
            MsgBox "「" & 名 & "」が見つかりません。" & vbCrLf & "「@FOLDER@」フォルダを、このブックと同じ場所に置いてください。", vbExclamation
            Exit Sub
        End If
    Next
    束 = シフトの束(訳)
    If 訳 <> "" Then MsgBox 訳, vbExclamation: Exit Sub
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open: .LoadFromFile 置き場 & "\" & @HTML@: 紙 = .ReadText: .Close
    End With
    紙 = Replace(Replace(紙, "/*DATA*/null/*END*/", 束), "<!--動き-->", TurboWV2.画面の動き())
    If Not TurboWV2.フォームを実行(紙, @TITLE@, 1400, 800, _
        "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!@MOD@.@DISP@", Nothing, False, "", 置き場) Then
        If TurboWV2.最後の誤り <> "" Then MsgBox "画面を開けませんでした。" & vbCrLf & TurboWV2.最後の誤り, vbExclamation
    End If
End Sub

Public Function @DISP@(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim 訳 As String, 束 As String, 読めない訳 As String
    Set @DISP@ = CreateObject("Scripting.Dictionary")
    If イベント名 <> "書く" Then Exit Function
    On Error GoTo しくじり
    訳 = マスを書く(CStr(補足("__old")), CStr(補足("__new")))
返す:
    Application.ScreenUpdating = True
    If 訳 = "" Then TurboWV2.JSを実行 "window.taken(null,"""");": Exit Function
    束 = シフトの束(読めない訳)
    If 読めない訳 <> "" Then 束 = "null": 訳 = 読めない訳
    TurboWV2.JSを実行 "window.taken(" & 束 & "," & 字(訳) & ");"
    Exit Function
しくじり:
    訳 = "シートに書けませんでした。" & Err.Description
    Resume 返す
End Function

' 画面が覚えている中身と今のシートが同じときだけ、違うマスを書く
Private Function マスを書く(ByVal 前 As String, ByVal 後 As String) As String
    Dim 範囲 As Range, 値 As Variant, 元 As Variant, 新 As Variant, i As Long, j As Long, 番 As Long, 元の番 As Long, 訳 As String, 文 As String
    訳 = 勤務を読む()
    If 訳 <> "" Then マスを書く = 訳: Exit Function
    Set 範囲 = マスの範囲(訳)
    If 範囲 Is Nothing Then マスを書く = 訳: Exit Function
    If 今のマス(範囲.Value, 確定を読む(範囲)) <> 前 Then マスを書く = "シートの方が先に変わっていたので、書いていません。今のシートの中身を出し直しました。": Exit Function
    If IsNull(範囲.HasFormula) Then マスを書く = "シフトのマスに式が入っているので、書いていません。": Exit Function
    If 範囲.HasFormula Then マスを書く = "シフトのマスに式が入っているので、書いていません。": Exit Function
    値 = 範囲.Value: 元 = Split(前, "|"): 新 = Split(後, "|")
    If UBound(新) + 1 <> UBound(値, 1) Then マスを書く = "人の数が合いません。画面を開き直してください。": Exit Function
    Application.ScreenUpdating = False
    For i = 1 To UBound(値, 1)
        For j = 1 To UBound(値, 2)
            番 = 印の番(Mid$(新(i - 1), j, 1)): 元の番 = 印の番(Mid$(元(i - 1), j, 1))
            If 元の番 <> 9 And (番 <> 元の番 Or (番 = UBound(勤務) And 明けの字 <> "" And j > 1 And 印の番(Mid$(新(i - 1), IIf(j > 1, j - 1, 1), 1)) <> 印の番(Mid$(元(i - 1), IIf(j > 1, j - 1, 1), 1)))) Then
                If 番 = 0 Or 番 > UBound(勤務) Then
                    範囲.Cells(i, j).ClearContents
                Else
                    文 = 勤務(番)
                    If 番 = UBound(勤務) And 明けの字 <> "" And j > 1 Then
                        If 休みの前か(印の番(Mid$(新(i - 1), j - 1, 1))) Then 文 = 明けの字
                    End If
                    If 文の字(値(i, j)) <> 文 Then 範囲.Cells(i, j).Value = 文
                End If
            End If
        Next
    Next
    確定を書く 範囲, 元, 新
    If Application.Calculation <> xlCalculationAutomatic Then Application.Calculate
End Function

' 画面とやり取りする 1 文字 → マスの番。a～h は鍵の付いた 1～8
Private Function 印の番(ByVal 印 As String) As Long
    If 印 Like "[a-h]" Then 印の番 = Asc(印) - 96 Else 印の番 = Val(印)
End Function

Private Function 確定の表() As ListObject
    Dim 紙 As Worksheet, 表 As ListObject
    For Each 紙 In ThisWorkbook.Worksheets
        For Each 表 In 紙.ListObjects
            If 表.Name = @IDENT@ & "_確定" Then Set 確定の表 = 表: Exit Function
        Next
    Next
    Err.Raise vbObjectError + 1, , "決まりの表「" & @IDENT@ & "_確定」が見つかりません。"
End Function

' 名前の行と日付の列を引く辞書。名前はそのまま、日付は「日」と通し番号で引く
Private Function 行と列(ByVal 範囲 As Range) As Object
    Dim 引 As Object, 日() As Date, 訳 As String, 数 As Long, i As Long
    Set 引 = CreateObject("Scripting.Dictionary")
    数 = 日を読む(範囲.Worksheet, 日, 訳)
    For i = 1 To 数: 引("日" & vbTab & CLng(日(i))) = i: Next
    For i = 1 To 範囲.Rows.Count: 引("名" & vbTab & 文の字(範囲.Worksheet.Cells(名の行 + i - 1, 名の列).Value)) = i: Next
    Set 行と列 = 引
End Function

' 鍵の付いたマスの印（人, 日）。決まりのシートの「確定」の表から読む
Private Function 確定を読む(ByVal 範囲 As Range) As Variant
    Dim 印() As Boolean, 値 As Variant, 引 As Object, 名 As String, 日 As String, i As Long
    ReDim 印(1 To 範囲.Rows.Count, 1 To 範囲.Columns.Count)
    値 = 表の値("確定")
    If IsArray(値) Then
        Set 引 = 行と列(範囲)
        For i = 1 To UBound(値, 1)
            If IsDate(値(i, 2)) Then
                名 = "名" & vbTab & 文の字(値(i, 1)): 日 = "日" & vbTab & CLng(Int(CDbl(CDate(値(i, 2)))))
                If 引.Exists(名) And 引.Exists(日) Then 印(引(名), 引(日)) = True
            End If
        Next
    End If
    確定を読む = 印
End Function

' 鍵が変わったときだけ、「確定」の表を書き直す。この表に無い月や人の行は、そのまま残す
Private Sub 確定を書く(ByVal 範囲 As Range, ByVal 元 As Variant, ByVal 新 As Variant)
    Dim 表 As ListObject, 値 As Variant, 引 As Object, 日() As Date, 訳 As String, 書く() As Variant, i As Long, j As Long, 数 As Long, 違う As Boolean, 残す As Boolean
    For i = 0 To UBound(新)
        For j = 1 To Len(新(i))
            If (Mid$(新(i), j, 1) Like "[a-h]") <> (Mid$(元(i), j, 1) Like "[a-h]") Then 違う = True
        Next
    Next
    If Not 違う Then Exit Sub
    Set 表 = 確定の表(): Set 引 = 行と列(範囲): 値 = 表の値("確定")
    数 = 日を読む(範囲.Worksheet, 日, 訳): 数 = 0
    i = 範囲.Cells.Count: If IsArray(値) Then i = i + UBound(値, 1)
    ReDim 書く(1 To i, 1 To 2)
    If IsArray(値) Then
        For i = 1 To UBound(値, 1)
            残す = (文の字(値(i, 1)) <> "" Or 文の字(値(i, 2)) <> "")
            If 残す And IsDate(値(i, 2)) Then 残す = Not (引.Exists("名" & vbTab & 文の字(値(i, 1))) And 引.Exists("日" & vbTab & CLng(Int(CDbl(CDate(値(i, 2)))))))
            If 残す Then 数 = 数 + 1: 書く(数, 1) = 値(i, 1): 書く(数, 2) = 値(i, 2)
        Next
    End If
    For i = 0 To UBound(新)
        For j = 1 To Len(新(i))
            If Mid$(新(i), j, 1) Like "[a-h]" Then
                数 = 数 + 1: 書く(数, 1) = 文の字(範囲.Worksheet.Cells(名の行 + i, 名の列).Value): 書く(数, 2) = 日(j)
            End If
        Next
    Next
    If Not 表.DataBodyRange Is Nothing Then 表.DataBodyRange.ClearContents
    表.Resize 表.HeaderRowRange.Resize(IIf(数 < 1, 1, 数) + 1)
    If 数 > 0 Then
        表.DataBodyRange.Value = 書く
        表.DataBodyRange.Columns(2).NumberFormatLocal = "yyyy/m/d"
    End If
End Sub

Private Function 休みの前か(ByVal 番 As Long) As Boolean
    If 番 >= 1 And 番 < UBound(勤務) Then 休みの前か = 次は休み(番)
End Function

Private Function 表の紙() As Worksheet
    Dim 紙 As Worksheet
    For Each 紙 In ThisWorkbook.Worksheets
        If 紙.CodeName = @CODE@ And 紙.CodeName <> "" Then Set 表の紙 = 紙: Exit Function
    Next
    Set 表の紙 = ThisWorkbook.Worksheets(@SHEET@)
End Function

' 決まりの表の中身。空の表は Empty
Private Function 表の値(ByVal 名 As String) As Variant
    Dim 紙 As Worksheet, 表 As ListObject, 一つ(1 To 1, 1 To 1) As Variant
    For Each 紙 In ThisWorkbook.Worksheets
        For Each 表 In 紙.ListObjects
            If 表.Name = @IDENT@ & "_" & 名 Then
                If 表.DataBodyRange Is Nothing Then Exit Function
                If 表.DataBodyRange.Cells.Count = 1 Then 一つ(1, 1) = 表.DataBodyRange.Value: 表の値 = 一つ Else 表の値 = 表.DataBodyRange.Value
                Exit Function
            End If
        Next
    Next
    Err.Raise vbObjectError + 1, , "決まりの表「" & @IDENT@ & "_" & 名 & "」が見つかりません。"
End Function

Private Function 決まり(ByVal 語 As String) As Variant
    Dim 値 As Variant, i As Long
    値 = 表の値("決まり")
    If Not IsArray(値) Then Exit Function
    For i = 1 To UBound(値, 1)
        If InStr(文の字(値(i, 1)), 語) > 0 Then 決まり = 値(i, 2): Exit Function
    Next
End Function

Private Function 文の字(ByVal 値 As Variant) As String
    If Not IsError(値) Then 文の字 = Trim$(Replace(Replace(CStr(値), vbCr, ""), vbLf, " "))
End Function

Private Function 勤務を読む() As String
    Dim 値 As Variant, i As Long, 数 As Long
    値 = 表の値("人数")
    If IsArray(値) Then
        For i = 1 To UBound(値, 1)
            If 文の字(値(i, 1)) <> "" Then 数 = 数 + 1
        Next
    End If
    If 数 < 1 Or 数 > 7 Then 勤務を読む = "決まりの「人数」の表には、勤務を 1〜7 種類入れてください。": Exit Function
    ReDim 勤務(1 To 数 + 1): ReDim 次は休み(1 To 数 + 1)
    数 = 0
    For i = 1 To UBound(値, 1)
        If 文の字(値(i, 1)) <> "" Then 数 = 数 + 1: 勤務(数) = 文の字(値(i, 1)): 次は休み(数) = (文の字(値(i, 4)) = "○")
    Next
    勤務(数 + 1) = 文の字(決まり("休みの字"))
    If 勤務(数 + 1) = "" Then 勤務(数 + 1) = "休"
    明けの字 = 文の字(決まり("明けの字"))
End Function

' 1〜 勤務・その次 休み・0 空き・9 勤務の表に無い字（動かさない）
Private Function マスの番(ByVal 値 As Variant, ByVal 前の番 As Long, ByVal 初め As Boolean) As Long
    Dim 文 As String, k As Long
    If IsError(値) Then マスの番 = 9: Exit Function
    文 = 文の字(値)
    If 文 = "" Then Exit Function
    For k = 1 To UBound(勤務)
        If 勤務(k) = 文 Then マスの番 = k: Exit Function
    Next
    マスの番 = 9
    If 文 = 明けの字 Then If 初め Or 休みの前か(前の番) Then マスの番 = UBound(勤務)
End Function

Private Function 今のマス(ByVal 値 As Variant, ByVal 印 As Variant) As String
    Dim i As Long, j As Long, 番 As Long, 行() As String
    ReDim 行(1 To UBound(値, 1))
    For i = 1 To UBound(値, 1)
        番 = 0
        For j = 1 To UBound(値, 2)
            番 = マスの番(値(i, j), 番, j = 1)
            If 印(i, j) And 番 >= 1 And 番 <= 8 Then 行(i) = 行(i) & Mid$("abcdefgh", 番, 1) Else 行(i) = 行(i) & 番
        Next
    Next
    今のマス = Join(行, "|")
End Function

Private Function マスの範囲(ByRef 訳 As String) As Range
    Dim 紙 As Worksheet, 人 As Long, 日() As Date, 数 As Long, 文 As String
    Set 紙 = 表の紙()
    数 = 日を読む(紙, 日, 訳)
    If 訳 <> "" Then Exit Function
    Do
        文 = 文の字(紙.Cells(名の行 + 人, 名の列).Value)
        If 文 = "" Or 文 = "0" Or Right$(文, 1) = "計" Or InStr(文, "人数") > 0 Or 文 = "備考" Or Left$(文, 1) = "※" Then Exit Do
        人 = 人 + 1
    Loop While 人 < 200
    If 人 < 2 Then 訳 = "「" & 紙.Name & "」の " & 紙.Cells(名の行, 名の列).Address(False, False) & " から下に、名前を 2 人以上続けて入れてください。": Exit Function
    Set マスの範囲 = 紙.Cells(名の行, 初めの日の列).Resize(人, 数)
End Function

' 日付の行を読む。日付そのものでも、1・2・3… の数字でもよい（数字のときは月を別に読む）
Private Function 日を読む(ByVal 紙 As Worksheet, ByRef 日() As Date, ByRef 訳 As String) As Long
    Dim 値 As Variant, 数 As Long, n As Long, 初 As Date
    ReDim 日(1 To 62)
    Do While 数 < 62
        値 = 紙.Cells(日の行, 初めの日の列 + 数).Value
        If IsError(値) Then Exit Do
        If VarType(値) = vbDate Then
            If 数 > 0 Then If Int(CDbl(値)) <> CDbl(日(数)) + 1 Then Exit Do
            日(数 + 1) = CDate(Int(CDbl(値)))
        Else
            n = Val(StrConv(文の字(値), vbNarrow))
            If n < 1 Or n > 31 Then Exit Do
            If 数 = 0 Then
                If Not 月の初め(紙, 初) Then 訳 = "何年何月の表か読めません。" & IIf(月のセル <> "", "「" & 紙.Name & "」の " & 月のセル & " に", "「決まり」の表の「月」に") & "、2027/1/1 のように入れてください。": Exit Function
                日(1) = 初 + n - 1
            Else
                If Day(日(数) + 1) <> n Then Exit Do
                日(数 + 1) = 日(数) + 1
            End If
        End If
        数 = 数 + 1
    Loop
    If 数 < 2 Then 訳 = "「" & 紙.Name & "」の " & 紙.Cells(日の行, 初めの日の列).Address(False, False) & " から右に、日付が並んでいません。": Exit Function
    日を読む = 数
End Function

Private Function 月の初め(ByVal 紙 As Worksheet, ByRef 初 As Date) As Boolean
    Dim 値 As Variant, 文 As String, 年 As Long, 月 As Long, k As Long
    If 月のセル <> "" Then 値 = 紙.Range(月のセル).Value Else 値 = 決まり("月の初日")
    If IsError(値) Then Exit Function
    If VarType(値) = vbDate Then
        年 = Year(値): 月 = Month(値)
    Else
        文 = Replace(Replace(StrConv(文の字(値), vbNarrow), " ", ""), "/", "年")
        k = InStr(文, "年"): If k = 0 Then Exit Function
        月 = Val(Mid$(文, k + 1)): 年 = 後ろの数(Left$(文, k - 1))
        If 年 < 100 Then 年 = 年 + 2018
    End If
    If 月 < 1 Or 月 > 12 Or 年 < 2019 Then Exit Function
    初 = DateSerial(年, 月, 1): 月の初め = True
End Function

Private Function 後ろの数(ByVal 文 As String) As Long
    Dim k As Long
    k = Len(文)
    Do While k > 0
        If Not Mid$(文, k, 1) Like "#" Then Exit Do
        k = k - 1
    Loop
    後ろの数 = Val(Mid$(文, k + 1))
End Function

Private Function 勤務の番(ByVal 文 As String) As Long
    Dim k As Long
    For k = 1 To UBound(勤務)
        If 勤務(k) = 文 Then 勤務の番 = k: Exit Function
    Next
    If 文 <> "" And 文 = 明けの字 Then 勤務の番 = UBound(勤務)
End Function

Private Function シフトの束(ByRef 訳 As String) As String
    Dim 範囲 As Range, 日() As Date, 数 As Long, 値 As Variant, 名簿 As Object, 祝 As Object, i As Long, j As Long, k As Long, 番 As Long, 名 As Variant, 休日 As Boolean
    Dim 種 As String, 平 As String, 祭 As String, 日の束 As String, 人の束 As String, 望 As String, 他 As String, 紙の値 As Variant, 不可 As String, 上限 As Long, 休み As Long, 語 As Variant, 人() As String
    On Error GoTo 読めない
    訳 = 勤務を読む()
    If 訳 <> "" Then Exit Function
    Set 範囲 = マスの範囲(訳)
    If 範囲 Is Nothing Then Exit Function
    数 = 日を読む(範囲.Worksheet, 日, 訳)
    Set 祝 = CreateObject("Scripting.Dictionary"): 値 = 表の値("祝日")
    If IsArray(値) Then
        For i = 1 To UBound(値, 1)
            If IsDate(値(i, 1)) Then 祝(CLng(Int(CDbl(CDate(値(i, 1)))))) = True
        Next
    End If
    For j = 1 To 数
        休日 = Weekday(日(j), vbMonday) > 5 Or 祝.Exists(CLng(日(j)))
        日の束 = 日の束 & IIf(j > 1, ",", "") & "{""n"":" & Day(日(j)) & ",""w"":" & 字(Format$(日(j), "aaa")) & ",""h"":" & IIf(休日, "true", "false") & "}"
    Next
    値 = 表の値("人数"): k = 0
    For i = 1 To UBound(値, 1)
        If 文の字(値(i, 1)) <> "" Then
            k = k + 1
            種 = 種 & IIf(k > 1, ",", "") & "{""n"":" & 字(勤務(k)) & ",""a"":" & IIf(次は休み(k), "1", "0") & "}"
            平 = 平 & IIf(k > 1, ",", "") & CLng(Val(文の字(値(i, 2)))): 祭 = 祭 & IIf(k > 1, ",", "") & CLng(Val(文の字(値(i, 3))))
        End If
    Next
    Set 名簿 = CreateObject("Scripting.Dictionary")
    ReDim 人(0 To 範囲.Rows.Count - 1)
    For i = 0 To 範囲.Rows.Count - 1
        名 = 文の字(範囲.Worksheet.Cells(名の行 + i, 名の列).Value)
        If 名簿.Exists(名) Then 訳 = "「" & 名 & "」が 2 人います。見分けのつく名前にしてください。": Exit Function
        名簿(名) = i
    Next
    値 = 表の値("人")
    If IsArray(値) Then
        For k = 1 To UBound(値, 1)
            名 = 文の字(値(k, 1))
            If 名簿.Exists(名) Then
                不可 = ""
                For Each 語 In Split(Replace(Replace(Replace(Replace(文の字(値(k, 2)), "、", ","), "・", ","), "，", ","), " ", ","), ",")
                    If 語 <> "" Then
                        番 = 勤務の番(CStr(語))
                        If 番 < 1 Or 番 = UBound(勤務) Then 訳 = "決まりの「人」の表: " & 名 & " の「できない勤務」の「" & 語 & "」が、勤務の表にありません。": Exit Function
                        不可 = 不可 & IIf(不可 = "", "", ",") & 番
                    End If
                Next
                番 = 勤務の番(文の字(値(k, 4))): If 番 = 0 Then 番 = UBound(勤務)
                人(名簿(名)) = "{""n"":" & 字(CStr(名)) & ",""ng"":[" & 不可 & "],""run"":" & CLng(Val(文の字(値(k, 3)))) & ",""last"":" & 番 & "}"
            End If
        Next
    End If
    For Each 名 In 名簿.Keys
        If 人(名簿(名)) = "" Then 訳 = "決まりの「人」の表に「" & 名 & "」がいません。1 行足してください。": Exit Function
    Next
    上限 = CLng(Val(文の字(決まり("連勤")))): 休み = CLng(Val(文の字(決まり("休みは"))))
    If 上限 < 1 Then 訳 = "決まりの「連勤は何日まで」は 1 以上にしてください。": Exit Function
    If 休み < 0 Or 休み > 数 Then 訳 = "決まりの「休みは何日以上」が、表の日数（" & 数 & "日）と合いません。": Exit Function
    値 = 表の値("希望")
    If IsArray(値) Then
        For i = 1 To UBound(値, 1)
            If IsDate(値(i, 2)) And 名簿.Exists(文の字(値(i, 1))) Then
                番 = 勤務の番(文の字(値(i, 3))): j = CLng(Int(CDbl(CDate(値(i, 2))))) - CLng(日(1))
                If 番 > 0 And j >= 0 And j < 数 Then 望 = 望 & IIf(望 = "", "", ",") & "[" & 名簿(文の字(値(i, 1))) & "," & j & "," & 番 & "]"
            End If
        Next
    End If
    紙の値 = 範囲.Value
    For i = 1 To UBound(紙の値, 1)
        番 = 0
        For j = 1 To UBound(紙の値, 2)
            番 = マスの番(紙の値(i, j), 番, j = 1)
            If 番 = 9 Then 他 = 他 & IIf(他 = "", "", ",") & """" & (i - 1) & "," & (j - 1) & """:" & 字(IIf(IsError(紙の値(i, j)), "エラー", 文の字(紙の値(i, j))))
        Next
    Next
    シフトの束 = "{""title"":" & 字(Format$(日(1), "yyyy年m月") & "のシフト" & IIf(Month(日(1)) <> Month(日(数)), "（" & Format$(日(1), "m/d") & "〜" & Format$(日(数), "m/d") & "）", "")) & _
        ",""sheet"":" & 字(決まりの紙()) & ",""K"":[" & 種 & "],""rest"":" & 字(勤務(UBound(勤務))) & ",""ake"":" & 字(明けの字) & ",""days"":[" & 日の束 & "],""people"":[" & Join(人, ",") & _
        "],""needW"":[" & 平 & "],""needH"":[" & 祭 & "],""rule"":{""max"":" & 上限 & ",""off"":" & 休み & "},""w0"":[" & 望 & "],""oth"":{" & 他 & "},""g"":""" & 今のマス(紙の値, 確定を読む(範囲)) & """}"
    Exit Function
読めない:
    訳 = "シフト表か決まりの表が読めません。" & Err.Description
End Function

Private Function 決まりの紙() As String
    Dim 紙 As Worksheet, 表 As ListObject
    For Each 紙 In ThisWorkbook.Worksheets
        For Each 表 In 紙.ListObjects
            If 表.Name = @IDENT@ & "_決まり" Then 決まりの紙 = 紙.Name: Exit Function
        Next
    Next
End Function

Private Function 字(ByVal 文 As String) As String
    字 = Replace(TurboWV2.JS文字(文), "</", "<\/")
End Function
'''


def _letter(c):
    s = ''
    while c:
        c, m = divmod(c - 1, 26)
        s = chr(65 + m) + s
    return s


def shift_module(shape, grid, base, where, html_file):
    """画面を開くマクロと受け口のモジュール（CRLF）"""
    from vbam_turbo import _vb_literal, turbo_ident
    cell = grid['month_cell']
    src = _VBA
    for k, v in (('@DAYROW@', grid['day_row']), ('@DAYCOL@', grid['day_col']), ('@NAMEROW@', grid['name_row']), ('@NAMECOL@', grid['name_col']),
                 ('@MONTHCELL@', f'{_letter(cell[1])}{cell[0]}' if cell else ''), ('@IDENT@', _vb_literal(turbo_ident(base, '表'))),
                 ('@CODE@', _vb_literal(shape['code_name'])), ('@SHEET@', _vb_literal(shape['sheet']))):
        src = src.replace(k, str(v))
    return fill_module(src, shape, shift_names(base), where, SCREEN_FOLDER, html_file, base, _MARK)


def shift_html():
    return Path(PARTS_DIR, 'shift.html').read_text(encoding='utf-8')


def _serial(d):
    return (d - _BASE).days


def _add_sheet(wb, name, like, after):
    """after の右に 1 枚足し、字の形を like のセルにそろえる"""
    ws = wb.Worksheets.Add(None, after)
    ws.Name = name
    ws.Cells.Font.Name, ws.Cells.Font.Size = like
    wb.Application.ActiveWindow.DisplayGridlines = False
    return ws


def _rng(ws, r, c, rows, cols):
    return ws.Range(ws.Cells(r, c), ws.Cells(r + rows - 1, c + cols - 1))


def _table(ws, r, c, title, rows, name):
    """見出しの 1 行上に題を付けて、決まりの表を 1 つ書く → (中身の初めの行, 行数)"""
    ws.Cells(r - 1, c).Value = title
    ws.Cells(r - 1, c).Font.Bold = True
    rng = _rng(ws, r, c, len(rows), len(rows[0]))
    rng.Value = rows
    lo = ws.ListObjects.Add(1, rng, None, 1)
    lo.Name, lo.TableStyle, lo.ShowAutoFilterDropDown = name, 'TableStyleMedium2', False
    rng.HorizontalAlignment = -4108
    _rng(ws, r, c, len(rows), 1).HorizontalAlignment = -4131
    return r + 1, len(rows) - 1


def write_locks(ws, base, c):
    """「確定」の表（画面で鍵を付けたマス）を c 列から書く。鍵の無い頃に作った決まりのシートにも足せる"""
    r, n = _table(ws, 4, c, '確定したマス（画面の鍵）', [('名前', '日付'), (None, None)], _tables(base)['確定'])
    _rng(ws, r, c + 1, n, 1).NumberFormat = 'yyyy/m/d'
    ws.Columns(c).ColumnWidth, ws.Columns(c + 1).ColumnWidth = 14, 13


def write_rules(ws, base, plan):
    """決まりのシート（人数・決まり・人・希望・祝日・確定の 6 つの表）を書く"""
    names, kinds = plan['names'], plan['kinds']
    words = ','.join([k for k, _a in kinds] + [plan['rest']])
    tb = _tables(base)

    def table(r, c, title, rows, key):
        return _table(ws, r, c, title, rows, tb[key])
    ws.Range('A1').Value = f'{base}の決まり（ここを変えてから「{shift_names(base)[1]}」を開くと、その決まりで組みます）'
    ws.Range('A1').Font.Bold, ws.Range('A1').Font.Size = True, 14
    for c in range(1, 18):
        ws.Columns(c).ColumnWidth = (24, 11, 9, 14, 3, 14, 16, 16, 17, 3, 14, 13, 9, 3, 17, 3, 3)[c - 1]
    r, n = table(4, 1, '1 日に要る人数（早い勤務から順に）', [('勤務', '平日', '土日祝', '次の日は休み')] + [(k, w, h, '○' if a else '') for (k, a), (w, h) in zip(kinds, plan['need'])], '人数')
    _rng(ws, r, 4, n, 1).Validation.Add(3, 1, 1, '○')
    at = r + n + 2
    rule = [('連勤は何日まで', plan['max']), ('休みは何日以上', plan['off']), ('休みの字', plan['rest']), ('明けの字（使わないなら空）', plan['ake'] or None)]
    if plan['month_row']:
        rule.append(('月の初日', _serial(plan['start'].replace(day=1))))
    r, n = table(at, 1, '決まり', [('決まり', '中身')] + rule, '決まり')
    if plan['month_row']:
        ws.Cells(r + n - 1, 2).NumberFormat = 'yyyy/m/d'
    for i, x in enumerate(('休みと夜勤の回数は、なるべくそろえます。', '勤務の表に無い字（有休・研修など）は休みとして数え、動かしません。', '遅い勤務の次の日に早い勤務は、なるべく避けます。')):
        ws.Cells(r + n + 1 + i, 1).Value = x
    r, n = table(4, 6, '人', [('名前', 'できない勤務', '前月末の連勤', '前月の最後の日')] + [(x, None, 0, plan['rest']) for x in names], '人')
    _rng(ws, r, 9, n, 1).Validation.Add(3, 1, 1, words)
    who = _rng(ws, r, 6, n, 1).Address
    lines = 12
    r, n = table(4, 11, '希望（下に続けて足せます）', [('名前', '日付', '希望')] + [(None, None, None)] * lines, '希望')
    _rng(ws, r, 11, n, 1).Validation.Add(3, 1, 1, '=' + who)
    _rng(ws, r, 12, n, 1).NumberFormat = 'm/d(aaa)'
    _rng(ws, r, 13, n, 1).Validation.Add(3, 1, 1, words)
    r, n = table(4, 15, '祝日・会社の休み', [('日付',)] + [(_serial(d),) for d in plan['holidays']], '祝日')
    _rng(ws, r, 15, n, 1).NumberFormat = 'yyyy/m/d(aaa)'
    write_locks(ws, base, 17)
    p = ws.PageSetup
    p.Orientation, p.Zoom, p.FitToPagesWide, p.FitToPagesTall = 2, False, 1, False


_FILL = (0xF9E5D3, 0xD5E3FD, 0xD9EFD6, 0xB8EEFB, 0xEAD9F7, 0xF0EECD, 0xF7DCE5)
_DARK = (0x8C4045, 0x665F1F, 0x523B7A)


def write_grid(ws, base, plan, rules):
    """新しいシフト表。日付・曜日・人数・回数は式なので、月を替えれば付いてくる"""
    names, kinds = plan['names'], plan['kinds']
    last, end = 4 + len(names), 'AF'
    ref = "'" + rules.replace("'", "''") + "'!"
    n_hol = 4 + len(plan['holidays']) + 40
    ws.Range('A1:A4').Value = (('月',), ('区分',), ('曜日',), ('名前',))
    ws.Range('B1').Value2 = _serial(plan['start'].replace(day=1))
    ws.Range('B1:F1').Merge()
    ws.Range('B1').NumberFormat, ws.Range('B1').HorizontalAlignment = 'yyyy"年"m"月"', -4131
    ws.Range('A1:B1').Font.Size, ws.Range('A1:B1').Font.Bold = 14, True
    ws.Range(f'B4:{end}4').Formula = '=IF(MONTH($B$1-DAY($B$1)+COLUMN()-1)=MONTH($B$1),$B$1-DAY($B$1)+COLUMN()-1,"")'
    ws.Range(f'B3:{end}3').Formula = '=IF(B4="","",TEXT(B4,"aaa"))'
    ws.Range(f'B2:{end}2').Formula = f'=IF(B4="","",IF(OR(WEEKDAY(B4,2)>5,COUNTIF({ref}$O$5:$O${n_hol},B4)>0),"休日","平日"))'
    ws.Range(f'B4:{end}4').NumberFormat = 'd'
    ws.Range(f'A5:A{last}').Formula = f'={ref}F5'                      # 名前は決まりの「人」の表から。替えるのはあちらで 1 回
    heads = [k for k, _a in kinds] + [plan['rest']]
    c0 = 33
    _rng(ws, 4, c0, 1, len(heads)).Value = (tuple(heads),)
    _rng(ws, 5, c0, len(names), len(heads)).Formula = f'=COUNTIF($B5:${end}5,AG$4)'
    f0 = last + 2
    f1 = f0 + len(kinds) - 1
    _rng(ws, f0, 1, len(kinds), 1).Value = [(k,) for k, _a in kinds]
    foot, body = ws.Range(f'B{f0}:{end}{f1}'), ws.Range(f'B5:{end}{last}')
    foot.Formula = f'=IF(B$4="","",COUNTIF(B$5:B${last},$A{f0}))'
    ws.Cells(f1 + 1, 1).Value = '下の表は、その日の人数です。全員分が入った日に足りないと、赤くなります。'
    right = _letter(c0 + len(heads) - 1)
    for a in (f'A4:{right}{last}', f'A{f0}:{end}{f1}'):
        ws.Range(a).Borders.LineStyle, ws.Range(a).Borders.Color = 1, 0xD9D2CC
    h = ws.Range(f'A4:{right}4')
    h.Interior.Color, h.Font.Color, h.Font.Bold = 0x8A5A1F, 0xFFFFFF, True
    ws.Range(f'A{f0}:A{f1}').Interior.Color = 0xF3EEE9
    ws.Range(f'A2:{right}{f1}').HorizontalAlignment = -4108
    ws.Range(f'A4:A{last}').HorizontalAlignment = -4131
    ws.Range(f'A2:{end}3').Font.Color, ws.Range(f'B2:{end}2').Font.Size = 0x6B5F55, 8
    ws.Range(f'B2:{end}2').ShrinkToFit = True
    body.ShrinkToFit = True
    ws.Columns(1).ColumnWidth = 14
    ws.Range(f'B:{end}').ColumnWidth = 3.6
    ws.Range(f'AG:{right}').ColumnWidth = 5
    ws.Range(f'A4:A{f1}').RowHeight = 20
    ws.Rows(1).RowHeight = 34
    ws.Activate()
    ws.Range('B5').Select()

    def cf(rng, formula, fill, font=None):
        x = rng.FormatConditions.Add(2, 0, formula)
        if fill is not None:
            x.Interior.Color = fill
        if font is not None:
            x.Font.Color = font
    q = lambda s: s.replace('"', '""')                               # noqa: E731
    a = s = 0
    for k, after in kinds:
        if after:
            cf(body, f'=B5="{q(k)}"', _DARK[a % 3], 0xFFFFFF)
            a += 1
        else:
            cf(body, f'=B5="{q(k)}"', _FILL[s % 7], 0x191919)
            s += 1
    cf(body, f'=B5="{q(plan["rest"])}"', 0xF1EFEC, 0x7B7269)
    cf(body, '=B$2="休日"', 0xF6F6FD)
    ws.Range(f'B{f0}').Select()
    cf(foot, f'=AND(B$4<>"",COUNTBLANK(B$5:B${last})=0,B{f0}<INDEX({ref}$B$5:$C${4 + len(kinds)},ROW()-{f0 - 1},IF(B$2="休日",2,1)))', 0x2828C6, 0xFFFFFF)
    ws.Range('B2').Select()
    cf(ws.Range(f'B2:{end}3'), '=B$2="休日"', None, 0x2626C0)
    ws.Range('B5').Select()
    ws.Application.ActiveWindow.FreezePanes = True
    p = ws.PageSetup
    p.Orientation, p.Zoom, p.FitToPagesWide, p.FitToPagesTall = 2, False, 1, 1


def shift_plan(args, grid):
    """今ある表の中身と指定から、決まりのはじめの値を決める → (計画, だめな訳)"""
    get = lambda k: getattr(args, k, None)                           # noqa: E731
    work, rest, ake, other = guess_kinds(grid['body'])
    kinds = parse_kinds(get('kinds')) or [(k, bool(_AFTER.search(k))) for k in work] or parse_kinds('早,遅,夜*')
    if get('kinds'):
        other = [x for x in other + work if x not in [k for k, _a in kinds]]
    rest = get('rest') or rest
    words = [k for k, _a in kinds]
    if len(kinds) > 7:
        return None, f'勤務の種類が 7 つを超えています（{"・".join(words)}）。--kinds 早,遅,夜* のように、使う物だけを書いてください'
    if len(set(words + [rest])) <= len(words):
        return None, '勤務と休みに同じ字があります（--kinds・--rest を見直してください）'
    days = [grid['start'] + datetime.timedelta(i) for i in range(grid['n'])]
    hol = [d for y in (days[0].year, days[0].year + 1) for d in holidays(y)]
    red = {d for d in days if d.weekday() > 4 or d in hol}
    need = guess_need(grid['body'], days, kinds, red)
    if get('need'):
        try:
            need = [tuple(int(x) for x in (p.split('/') * 2)[:2]) for p in re.split(r'[,、]', str(get('need')))]
        except ValueError:
            need = []
        if len(need) != len(kinds):
            return None, f'--need は勤務の順に「平日/土日祝」を {len(kinds)} つ書いてください（例 3/2,3/2,2/2。勤務: {"・".join(words)}）'
    off = get('off') if get('off') is not None else round(sum(1 for d in days if d.weekday() > 4) * 1.0) or 0
    return {'names': grid['names'], 'kinds': kinds, 'rest': rest, 'ake': ake, 'other': other, 'need': need, 'max': get('max') or 5, 'off': min(off, grid['n']),
            'start': days[0], 'days': days, 'holidays': hol, 'month_row': not grid['dates'] and not grid['month_cell']}, None


def _used(ws, address=None):
    u = ws.Range(address) if address else ws.UsedRange
    rows, cols = min(int(u.Rows.Count), 300), min(int(u.Columns.Count), 120)
    v = _rng(ws, u.Row, u.Column, rows, cols).Value
    return [list(r) for r in v] if isinstance(v, tuple) else [[v]], int(u.Row), int(u.Column)


def cmd_turbo_shift(args):
    """シフト表を画面で組む（自動で組むボタンつき）。日付が横・名前が縦の表があればそのまま使い、--people を付ければ新しく作る: turbo-shift [シート名|シート!範囲] [--people 佐藤,鈴木|人数] [--month 2027-1] [--kinds 早,遅,夜*] [--need 3/2,3/2,2/2] [--rest 休] [--max 5] [--off 9] [--name 名前] [--button] [--overwrite] [--png]"""
    from vbam_turbo import turbo_folder_expr
    t0 = time.time()
    lost = [f for f in ('shift.html', *PART_FILES) if not os.path.exists(os.path.join(PARTS_DIR, f))]
    if lost:
        print(f'エラー: 部品がありません（{PARTS_DIR}）: ' + '・'.join(lost))
        return False
    month = None
    if getattr(args, 'month', None):
        month = month_of(args.month)
        if not month:
            print('エラー: --month は 2027-1 のように書いてください')
            return False
    xl, wb = get_workbook(None)
    if not wb.Path:
        print('エラー: 先にブックを保存してください（画面と部品を同じ場所に置きます）')
        return False
    where, folder, why = turbo_folder_expr(wb.Path, SCREEN_FOLDER)
    if why:
        print(f'エラー: {why}')
        return False
    pos = str((list(getattr(args, 'posargs', None) or []) or [''])[0])
    sheets = {str(s.Name): s for s in wb.Worksheets}
    people, made = getattr(args, 'people', None), False
    if people:
        names = [f'{i}さん' for i in range(1, int(people) + 1)] if str(people).strip().isdigit() else [x.strip() for x in re.split(r'[,、，]', str(people)) if x.strip()]
        base = str(getattr(args, 'name', None) or pos or 'シフト表')
        if not 2 <= len(names) <= 100 or len(set(names)) < len(names):
            print('エラー: --people は、違う名前を 2〜100 人、カンマ区切りで（または人数だけを）書いてください')
            return False
        if base in sheets or base + 'の決まり' in sheets or len(base) > 26 or re.search(r"[\\/?*\[\]:]", base):
            print(f'エラー: シート「{base}」は作れません（もうあるか、使えない名前です）。--name で別の名前にするか、今ある表を使うなら --people を外してください')
            return False
        y, m = month or ((lambda d: (d.year, d.month))(datetime.date.today().replace(day=1) + datetime.timedelta(32)))
        n = calendar.monthrange(y, m)[1]
        grid = {'day_row': 4, 'day_col': 2, 'name_col': 1, 'name_row': 5, 'names': names, 'n': n, 'start': datetime.date(y, m, 1), 'dates': True, 'month_cell': None,
                'body': [[''] * n for _x in names]}
        ws, made = None, True
    else:
        name, _x, address = pos.rpartition('!') if '!' in pos else (pos, '', '')
        name = name.strip("'")
        if name and name not in sheets:
            print(f'エラー: シート「{name}」がありません（新しく作るなら --people 佐藤,鈴木,… を付けてください）')
            return False
        ws = sheets[name] if name else wb.ActiveSheet
        grid, why = find_grid(*_used(ws, address or None), month=month)
        if why:
            print(f'エラー: 「{ws.Name}」をシフト表として読めません: {why}\n新しく作るなら --people 佐藤,鈴木,… か --people 12（人数）を付けてください')
            return False
        base = str(getattr(args, 'name', None) or ws.Name)
    plan, why = shift_plan(args, grid)
    if why:
        print(f'エラー: {why}')
        return False
    if ws is not None:
        area = _rng(ws, grid['name_row'], grid['day_col'], len(grid['names']), grid['n'])
        if area.HasFormula is not False:
            print(f'エラー: シフトのマス（{str(area.Address).replace("$", "")}）に式が入っているので、画面から書けません')
            return False
    names = shift_names(base)
    tb = _tables(base)
    have = [str(lo.Name) for s in wb.Worksheets for lo in s.ListObjects]
    kept = all(x in have for k, x in tb.items() if k != '確定')           # 確定の表は 2027-01-01 から。無い決まりのシートには後で足す
    rules = next((str(s.Name) for s in wb.Worksheets for lo in s.ListObjects if str(lo.Name) == tb['決まり']), None) or (base[:27] + 'の決まり')
    if not kept and (rules in sheets or any(x in have for x in tb.values())):
        print(f'エラー: 「{rules}」のシートか表が途中までしかありません（消すか、--name で別の名前にしてください）')
        return False
    old = any(str(c.Name).lower() == names[0].lower() for c in wb.VBProject.VBComponents)
    if (old or kept) and not getattr(args, 'overwrite', False):
        print(f'エラー: {base} の画面は既にあります（作り直すなら --overwrite。「{rules}」の中身はそのまま使います）')
        return False

    back = wb.ActiveSheet
    added = []
    try:
        if made:
            like = (str(back.Cells(1, 1).Font.Name), 11) if hasattr(back, 'Cells') else ('Yu Gothic', 11)
            ws = _add_sheet(wb, base, like, wb.Sheets(wb.Sheets.Count))
            added.append(ws)
        if not kept:
            c = ws.Cells(grid['name_row'], grid['name_col'])
            rs = _add_sheet(wb, rules, (str(c.Font.Name), 11), ws)
            added.append(rs)
            write_rules(rs, base, plan)
            rs.Range('A1').Select()
        if made:
            write_grid(ws, base, plan, rules)
        ws.Activate()
        u = ws.UsedRange
        last_col = int(u.Column + u.Columns.Count - 1)
        try:
            code = str(ws.CodeName or '')
        except Exception:
            code = ''
        code = code or next((str(c.Name) for c in wb.VBProject.VBComponents if int(c.Type) == 100 and str(c.Properties('Name').Value) == str(ws.Name)), '')
        area = _rng(ws, grid['name_row'], grid['day_col'], len(grid['names']), grid['n'])
        shape = {'ws': ws, 'sheet': str(ws.Name), 'code_name': code, 'table': None, 'header_row': grid['day_row'], 'first_col': grid['name_col'], 'last_col': last_col,
                 'data_n': len(grid['names']), 'address': str(area.Address).replace('$', ''), 'protected': bool(ws.ProtectContents)}
        done = install_screen(args, wb, shape, base, names, _MARK, '画面', folder, PART_FILES, shift_html(),
                              lambda html_file: shift_module(shape, grid, base, where, html_file), names[1])
        if done and made:                                           # 新しい表は右端が遠いので、題の横に置く
            b, done = ws.Shapes(f'btn_{names[0]}'), 'H1'
            b.Left, b.Top, b.Height = ws.Range('H1').Left, 3, 28
    except Exception:
        done = None
        raise
    finally:
        if added and 'done' in locals() and done is None:          # 途中でだめになったら、足したシートは残さない
            alerts, xl.DisplayAlerts = xl.DisplayAlerts, False
            for s in added:
                s.Delete()
            xl.DisplayAlerts = alerts
    if done is None:
        return False
    unlocked = kept and tb['確定'] not in have
    if unlocked:
        rs = next(s for s in wb.Worksheets if str(s.Name) == rules)
        u = rs.UsedRange
        write_locks(rs, base, int(u.Column + u.Columns.Count) + 1)

    print(f'===== turbo-shift: {base} → 画面で組むシフト表（{time.time() - t0:.1f} 秒）=====')
    end = plan['days'][-1]
    notes = [f'期間: {plan["days"][0]:%Y/%m/%d} 〜 {end:%m/%d}（{grid["n"]}日）・{len(grid["names"])}人']
    if kept:
        notes.append(f'決まり: 「{rules}」のシートの中身をそのまま使います' + ('（鍵を覚える「確定」の表だけ足しました）' if unlocked else ''))
    else:
        notes.append('勤務（違っていたら --kinds 早,遅,夜* で名指し。* は次の日が休み）: '
                     + '・'.join(f'{k}{"*" if a else ""} 平日{w}人/土日祝{h}人' for (k, a), (w, h) in zip(plan['kinds'], plan['need']))
                     + f' ／ 休みの字＝{plan["rest"]}' + (f' ／ 明けの字＝{plan["ake"]}' if plan['ake'] else ''))
        notes.append(f'決まり: 連勤は {plan["max"]} 日まで・休みは {plan["off"]} 日以上。人数・できない勤務・希望・祝日は「{rules}」のシートで直す（仮の値なので、使う前に見てもらう）')
        if plan['other']:
            notes.append('動かさない字（休み扱い。勤務なら「' + rules + '」の人数の表に足す）: ' + '・'.join(plan['other'][:12]))
    notes.append('決まったマスは、画面の「確定」か右クリックで鍵を付けると、組み直しても動きません')
    return close_report(args, xl, wb, shape, names, folder, done, notes, '画面で組んだシフトは')
