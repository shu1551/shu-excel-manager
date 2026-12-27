"""turbo-analyze: 表から「触れる分析画面」（グラフと明細が連動し、直した数がシートに入る VBA ターボの画面）を作る。

列の役割（日付・分け方・数）はここで決めて画面に渡す。画面は turbo_parts/analysis.html の 1 枚で、どの表でも同じ物を使う。
部品（ECharts・Tabulator）はブックの隣の「分析画面」フォルダに写すので、作った後はネットも AI も要らない。"""
import json
import os
import re
import shutil
import time
from pathlib import Path

from vbam_core import BACKUP_DIR, SCRIPT_DIR, check_vba_identifier, get_workbook

PARTS_DIR = os.path.join(SCRIPT_DIR, 'turbo_parts')
PART_FILES = ('echarts.min.js', 'tabulator.min.js', 'tabulator_simple.min.css', 'LICENSES.txt')
SCREEN_FOLDER = '分析画面'
_MARK = "' 触れる分析画面（秀エクセルマネージャー turbo-analyze が作成）"

_ID_WORDS = re.compile(r'(?i)番号|コード|郵便|電話|(?:^|[^a-z])(?:no|id|code|tel|fax)(?:$|[^a-z])|^[#＃№]|^(?:年度?|月|日|曜日)$|年度$')
_MONEY = re.compile(r'(?i)金額|売上|合計|総額|費用|価格|予算|実績|支出|収入|残高|額$|費$|料$|代$|amount|sales|total')
_COUNT = re.compile(r'(?i)数量|個数|件数|人数|時間|数$|qty|quantity|hours')
_MEAN = re.compile(r'(?i)単価|率$|割合|平均|年齢|点数?$|評価|温度|湿度|体重|身長|price|rate|age$|score')
_TEXT_DATE = re.compile(r'\s*\d{4}[/\-.年]\d{1,2}[/\-.月]\d{1,2}日?\s*$')


def _text(v):
    return '' if v is None else str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()


def column_roles(shape):
    """表の見立て → [{h, role, distinct, percent, formula, values}]。role は date / num / dim / text"""
    out = []
    for c in shape['columns']:
        vals = shape['values'].get(c['offset']) or []
        nums = [v for v in vals if isinstance(v, (int, float)) and not isinstance(v, bool)]
        keys = {_text(v) for v in vals}
        head = c['header']
        few = 2 <= len(keys) <= 300 and len(keys) <= len(vals) * 0.6
        if vals and (c['kind'] in ('日付', '日時') and len(nums) >= len(vals) * 0.5
                     or sum(1 for v in vals if isinstance(v, str) and _TEXT_DATE.match(v)) >= len(vals) * 0.8):
            role = 'date'
        elif vals and len(nums) >= len(vals) * 0.8 and c['kind'] not in ('時刻', '日付', '日時'):
            serial = len(keys) == len(vals) > 2 and all(b - a == 1 for a, b in zip(nums, nums[1:]))
            role = ('dim' if few else 'text') if _ID_WORDS.search(head) or serial else 'num'
        else:
            role = 'dim' if few else 'text'
        out.append({'h': head, 'role': role, 'distinct': len(keys), 'percent': c['kind'] == '割合%',
                    'formula': head in shape['formulas'], 'offset': c['offset']})
    return out


def _pairs(shape, a, b):
    """2 列の組み合わせの数（片方が決まるともう片方も決まる列どうしを見分ける）"""
    first, last = shape['header_row'] + 1, shape['header_row'] + shape['data_n']
    ws, seen = shape['ws'], set()
    cols = []
    for c in (a, b):
        at = shape['first_col'] + c['offset'] - 1
        v = ws.Range(ws.Cells(first, at), ws.Cells(last, at)).Value2
        cols.append([r[0] for r in v] if isinstance(v, tuple) else [v])
    for x, y in zip(*cols):
        seen.add((_text(x), _text(y)))
    return len(seen)


def analysis_plan(roles, pairs=None, date=None, value=None, by=None):
    """列の役割から、最初に見せる組み合わせを決める → (設定, だめな訳)。後は画面の中で選び直せる"""
    by_name = {}
    for c in roles:
        by_name.setdefault(c['h'], c)
    dims = [c for c in roles if c['role'] == 'dim']
    nums = [c for c in roles if c['role'] == 'num']
    dates = [c for c in roles if c['role'] == 'date']

    def named(name, want, word):
        c = by_name.get(str(name).strip())
        if c is None:
            return None, f'「{name}」という見出しはありません（見出し: {"・".join(by_name)}）'
        if c['role'] != want:
            if want != 'dim' or c['role'] == 'date' or not 2 <= c['distinct'] <= 500:
                return None, f'「{name}」は{word}に使えません'
            c['role'] = 'dim'
            dims.append(c)
        return c, None

    day = dates[0] if dates else None
    if date:
        day, why = named(date, 'date', '日付')
        if why:
            return None, why

    def weight(c):
        h = c['h']
        return ((4 if _MONEY.search(h) else 2 if _COUNT.search(h) else 0) - (3 if _MEAN.search(h) else 0)
                + (1 if c['formula'] else 0) - (2 if c['percent'] else 0))
    num = max(nums, key=weight) if nums else None
    if value:
        num, why = named(value, 'num', '見る数')
        if why:
            return None, why

    chosen = []
    for name in [x for x in re.split(r'[,、，]', by or '') if x.strip()][:3]:
        c, why = named(name, 'dim', '分け方')
        if why:
            return None, why
        if c not in chosen:
            chosen.append(c)
    if not dims and not day:
        return None, '日付の列も、くり返し出てくる分け方の列（担当・分類など）も見つかりません。グラフにする軸がないので作れません'
    pool = [c for c in dims if c not in chosen]
    bar = chosen[0] if chosen else max((c for c in pool if c['distinct'] <= 40), key=lambda c: c['distinct'], default=None) \
        or min(pool, key=lambda c: c['distinct'], default=None)
    cross = chosen[1:3]
    rest = sorted((c for c in pool if c is not bar), key=lambda c: (c['distinct'] > 12, c['distinct'] > 8, -c['distinct']))
    if len(cross) == 1 and (rest or bar):
        cross.append(rest[0] if rest else bar)
    if not cross:
        best = None
        for i, a in enumerate(rest):
            for b in rest[i + 1:]:
                n = pairs(a, b) if pairs else a['distinct'] * b['distinct']
                if n > max(a['distinct'], b['distinct']) * 1.3 and a['distinct'] <= 40 and b['distinct'] <= 40:
                    best = (a, b)
                    break
            if best:
                break
        if best is None and bar is not None and rest:
            best = next(((bar, c) for c in rest
                         if (pairs(bar, c) if pairs else bar['distinct'] * c['distinct']) > max(bar['distinct'], c['distinct']) * 1.3), None)
        cross = list(best or [])
    if len(cross) == 2:                                   # 数の多い方を縦に並べる
        cross.sort(key=lambda c: -c['distinct'])
    return {'roles': {c['h']: c['role'] for c in roles}, 'date': day['h'] if day else None,
            'value': num['h'] if num else None, 'agg': 'avg' if num and (num['percent'] or _MEAN.search(num['h'])) else 'sum',
            'bar': bar['h'] if bar else None, 'y': cross[0]['h'] if len(cross) == 2 else None,
            'x': cross[1]['h'] if len(cross) == 2 else None}, None


def analysis_html(plan):
    """部品置き場の画面に、この表の見立てを差し込む"""
    html = Path(PARTS_DIR, 'analysis.html').read_text(encoding='utf-8')
    return html.replace('/*CONFIG*/{}/*CEND*/', json.dumps(plan, ensure_ascii=False).replace('</', '<\\/'))


_VBA = r'''Attribute VB_Name = "@MOD@"
@MARK@
' 表の中身は開くたびに読む。画面と部品はブックの隣の「@FOLDER@」フォルダ（ブックと一緒に動かす）
Private 前の値 As Variant          ' 画面に渡した値（1 行目は見出し）。直した後に、変わったセルだけを送る

Public Sub @OPEN@()
    Dim 置き場 As String, 名 As Variant, 訳 As String
    If InStr(ThisWorkbook.Path, "://") > 0 Then
        MsgBox "OneDrive などネット上の場所にあるブックからは開けません。" & vbCrLf & _
            "ブックと「@FOLDER@」フォルダを、パソコンの中の同じ場所に置いてください。", vbExclamation
        Exit Sub
    End If
    置き場 = @WHERE@
    For Each 名 In Array(@HTML@, "echarts.min.js", "tabulator.min.js", "tabulator_simple.min.css")
        If Not ファイルがある(置き場 & "\" & 名) Then
            MsgBox "「" & 名 & "」が見つかりません。" & vbCrLf & "「@FOLDER@」フォルダを、このブックと同じ場所に置いてください。", vbExclamation
            Exit Sub
        End If
    Next
    訳 = 表を読む(前の値)
    If 訳 <> "" Then MsgBox 訳, vbExclamation: Exit Sub
    If Not TurboWV2.フォームを実行(画面の文(置き場), @TITLE@, 1320, 820, _
        "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!@MOD@.@DISP@", Nothing, False, "", 置き場) Then
        If TurboWV2.最後の誤り <> "" Then MsgBox "画面を開けませんでした。" & vbCrLf & TurboWV2.最後の誤り, vbExclamation
    End If
End Sub

Public Function @DISP@(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim 今 As Variant, 訳 As String, 行 As Long, 列 As Long, 的 As Range
    Set @DISP@ = CreateObject("Scripting.Dictionary")
    On Error GoTo しくじり
    If イベント名 <> "見る" And イベント名 <> "直す" And イベント名 <> "読み直す" Then Exit Function
    If IsEmpty(前の値) Then 訳 = "画面を開き直してください。" Else 訳 = 表を読む(今)
    If 訳 = "" Then 訳 = 形のちがい(今)
    If 訳 <> "" Then GoTo 断る
    If イベント名 = "見る" Then
        Set 的 = 表の範囲().Cells(CLng(補足("__id")) + 1, 1)
        的.Worksheet.Activate
        Application.Goto 的, False
        Exit Function
    End If
    If イベント名 = "直す" Then
        行 = CLng(補足("__id")) + 1: 列 = CLng(補足("__col"))
        Set 的 = 表の範囲().Cells(行, 列)
        If 値の文(今(行, 1)) <> 値の文(前の値(行, 1)) Or 値の文(今(行, 列)) <> 値の文(前の値(行, 列)) Then
            訳 = "シートの方が先に変わっています。「読み直す」を押してから、もう一度直してください。": GoTo 断る
        End If
        If 的.HasFormula Then 訳 = 的.Address(False, False) & " は式なので、画面からは直しません。": GoTo 断る
        If 補足("__val") = "" Then 的.ClearContents Else 的.Value = Val(補足("__val"))
        If Application.Calculation <> xlCalculationAutomatic Then Application.Calculate
        訳 = 表を読む(今)
        If 訳 = "" Then 訳 = 形のちがい(今)
        If 訳 <> "" Then GoTo 断る
    End If
    違いを送る 今
    Exit Function
しくじり:
    訳 = "できませんでした。" & Err.Description
断る:
    TurboWV2.JSを実行 "window.failed(" & 字(訳) & ");"
End Function

@RANGE@

' 見出しと中身を読む。だめな訳を返す（無ければ空）
Private Function 表を読む(ByRef 値 As Variant) As String
    Dim 範囲 As Range
    On Error GoTo 無い
    Set 範囲 = 表の範囲()
    On Error GoTo 0
    If 範囲 Is Nothing Then GoTo 無い
    If 範囲.Rows.Count < 2 Or 範囲.Columns.Count < 2 Then 表を読む = "表に中身の行がありません。": Exit Function
    値 = 範囲.Value
    Exit Function
無い:
    表を読む = "元の表が見つかりません（@WHAT@）。シートや表の名前を変えたときは、画面を作り直してください。"
End Function

Private Function 形のちがい(ByRef 今 As Variant) As String
    Dim j As Long
    If UBound(今, 1) = UBound(前の値, 1) And UBound(今, 2) = UBound(前の値, 2) Then
        For j = 1 To UBound(今, 2)
            If 値の文(今(1, j)) <> 値の文(前の値(1, j)) Then Exit For
        Next
        If j > UBound(今, 2) Then Exit Function
    End If
    形のちがい = "シートの行か列の数が変わりました。画面を開き直してください。"
End Function

Private Sub 違いを送る(ByRef 今 As Variant)
    Dim i As Long, j As Long, 数 As Long, 束() As String
    ReDim 束(0 To 1999)
    For i = 2 To UBound(今, 1)
        If 載せる行(今, i) <> 載せる行(前の値, i) Then
            TurboWV2.JSを実行 "window.failed(" & 字("空の行や合計の行が変わりました。画面を開き直してください。") & ");"
            Exit Sub
        End If
    Next
    For i = 2 To UBound(今, 1)
        If 載せる行(今, i) Then
            For j = 1 To UBound(今, 2)
                If 値の文(今(i, j)) <> 値の文(前の値(i, j)) Then
                    If 数 = 2000 Then TurboWV2.JSを実行 "window.taken([" & Join(束, ",") & "],false);": 数 = 0: ReDim 束(0 To 1999)
                    束(数) = "[" & (i - 1) & "," & (j - 1) & "," & 値の文(今(i, j)) & "]"
                    数 = 数 + 1
                End If
            Next
        End If
    Next
    前の値 = 今
    If 数 = 0 Then
        TurboWV2.JSを実行 "window.taken([],true);"
    Else
        ReDim Preserve 束(0 To 数 - 1)
        TurboWV2.JSを実行 "window.taken([" & Join(束, ",") & "],true);"
    End If
End Sub

Private Function 画面の文(ByVal 置き場 As String) As String
    Dim 紙 As String
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open: .LoadFromFile 置き場 & "\" & @HTML@: 紙 = .ReadText: .Close
    End With
    紙 = Replace(紙, "/*DATA*/{""cols"":[],""rows"":[]}/*END*/", 表の中身())
    画面の文 = Replace(紙, "<!--動き-->", TurboWV2.画面の動き())
End Function

Private Function 表の中身() As String
    Dim 範囲 As Range, 列 As Long, i As Long, j As Long, 数 As Long, 頭 As Long
    Dim 見出し() As String, 行() As String, 欄() As String, 日 As Long, 数字 As Long, 中 As Long, 式 As Boolean, 型 As String
    Set 範囲 = 表の範囲(): 頭 = 範囲.Row - 1: 列 = UBound(前の値, 2)
    ReDim 見出し(0 To 列 - 1): ReDim 欄(0 To 列 - 1): ReDim 行(0 To UBound(前の値, 1))
    For j = 1 To 列
        日 = 0: 数字 = 0: 中 = 0
        For i = 2 To UBound(前の値, 1)
            Select Case VarType(前の値(i, j))
                Case vbEmpty
                Case vbDate: 日 = 日 + 1: 中 = 中 + 1
                Case vbDouble, vbCurrency: 数字 = 数字 + 1: 中 = 中 + 1
                Case Else: 中 = 中 + 1
            End Select
        Next
        型 = "s"
        If 中 > 0 Then If 日 * 2 >= 中 Then 型 = "d" Else If 数字 * 10 >= 中 * 8 Then 型 = "n"
        式 = 範囲.Cells(2, j).HasFormula And 範囲.Cells(Application.Min(3, 範囲.Rows.Count), j).HasFormula
        見出し(j - 1) = "{""h"":" & 字(見出しの字(前の値(1, j), j)) & ",""t"":""" & 型 & """,""f"":" & IIf(式, "true", "false") & _
            ",""p"":" & IIf(InStr(CStr(範囲.Cells(2, j).NumberFormat), "%") > 0, "true", "false") & "}"
    Next
    For i = 2 To UBound(前の値, 1)
        If 載せる行(前の値, i) Then
            For j = 1 To 列: 欄(j - 1) = 値の文(前の値(i, j)): Next
            行(数) = "[" & (i - 1) & "," & (頭 + i) & ",[" & Join(欄, ",") & "]]"
            数 = 数 + 1
        End If
    Next
    If 数 = 0 Then ReDim 行(0 To 0) Else ReDim Preserve 行(0 To 数 - 1)
    表の中身 = "{""cols"":[" & Join(見出し, ",") & "],""rows"":[" & Join(行, ",") & "]}"
End Function

Private Function 見出しの字(ByVal 値 As Variant, ByVal 列 As Long) As String
    If Not IsError(値) Then 見出しの字 = Trim$(Replace(Replace(Replace(CStr(値), vbCr, ""), vbLf, " "), vbTab, " "))
    If 見出しの字 = "" Then 見出しの字 = "列" & 列
End Function

' 空の行と、合計・小計の行は載せない
Private Function 載せる行(ByRef 値 As Variant, ByVal i As Long) As Boolean
    Dim j As Long, 文 As String
    For j = 1 To UBound(値, 2)
        If VarType(値(i, j)) = vbString Then
            文 = Replace(Replace(値(i, j), " ", ""), "　", "")
            If 文 = "合計" Or 文 = "小計" Or 文 = "総計" Or 文 = "総合計" Or 文 = "計" Then 載せる行 = False: Exit Function
            If 文 <> "" Then 載せる行 = True
        ElseIf Not IsEmpty(値(i, j)) Then
            If VarType(値(i, j)) = vbError Then 載せる行 = True Else If CStr(値(i, j)) <> "0" Then 載せる行 = True
        End If
    Next
End Function

Private Function 値の文(ByVal 値 As Variant) As String
    Select Case VarType(値)
        Case vbEmpty, vbNull: 値の文 = "null"
        Case vbDouble, vbCurrency
            値の文 = Trim$(Str$(CDbl(値)))
            If Left$(値の文, 1) = "." Then 値の文 = "0" & 値の文
            If Left$(値の文, 2) = "-." Then 値の文 = "-0" & Mid$(値の文, 2)
        Case vbDate: 値の文 = """" & 日の文(値) & """"
        Case vbBoolean: 値の文 = IIf(値, """TRUE""", """FALSE""")
        Case vbError: 値の文 = """#エラー"""
        Case Else
            If 値 = "" Then
                値の文 = "null"
            ElseIf 値 Like "####[/年.-]#*[/月.-]#*" And IsDate(値) Then
                値の文 = """" & 日の文(CDate(値)) & """"
            Else
                値の文 = 字(CStr(値))
            End If
    End Select
End Function

Private Function 日の文(ByVal 日時 As Date) As String
    日の文 = Format$(日時, "yyyy-mm-dd")
    If CDbl(日時) < 1 Then
        日の文 = Format$(日時, "hh:nn")
    ElseIf CDbl(日時) <> Int(CDbl(日時)) Then
        日の文 = 日の文 & Format$(日時, " hh:nn")
    End If
End Function

Private Function 字(ByVal 文 As String) As String
    字 = Replace(TurboWV2.JS文字(文), "</", "<\/")
End Function

Private Function ファイルがある(ByVal 道 As String) As Boolean
    ファイルがある = CreateObject("Scripting.FileSystemObject").FileExists(道)
End Function
'''

_RANGE_TABLE = r'''Private Function 表の範囲() As Range
    Dim 紙 As Worksheet, 表 As ListObject
    For Each 紙 In ThisWorkbook.Worksheets
        For Each 表 In 紙.ListObjects
            If StrComp(表.Name, @TABLE@, vbTextCompare) = 0 Then
                If Not 表.DataBodyRange Is Nothing Then Set 表の範囲 = 表.HeaderRowRange.Resize(表.DataBodyRange.Rows.Count + 1)
                Exit Function
            End If
        Next
    Next
End Function'''

_RANGE_PLAIN = r'''' 見出しの行から、最初の何も無い行の前まで
Private Function 表の範囲() As Range
    Dim 紙 As Worksheet, 的 As Worksheet, 終 As Long, 下 As Long
    For Each 紙 In ThisWorkbook.Worksheets
        If 紙.CodeName = @CODE@ Then Set 的 = 紙
    Next
    If 的 Is Nothing Then Set 的 = ThisWorkbook.Worksheets(@SHEET@)
    With 的
        終 = @HEAD@
        下 = .UsedRange.Row + .UsedRange.Rows.Count - 1
        Do While 終 < 下
            If Application.CountA(.Range(.Cells(終 + 1, @C0@), .Cells(終 + 1, @C1@))) = 0 Then Exit Do
            終 = 終 + 1
        Loop
        Set 表の範囲 = .Range(.Cells(@HEAD@, @C0@), .Cells(終, @C1@))
    End With
End Function'''


def analysis_names(base):
    from vbam_turbo import turbo_ident
    ident = turbo_ident(base, '表')
    return f'TA_{ident}'[:31], f'{ident}を分析画面で開く', f'{ident}の分析窓口'


def fill_module(src, shape, names, where, folder, html_file, title, mark):
    """画面のマクロのひな形に、表の場所・名前・置き場を差し込む（CRLF）。カレンダー（vbam_calendar）も使う"""
    from vbam_turbo import _vb_literal
    module, opener, disp = names
    if shape['table']:
        rng, what = _RANGE_TABLE.replace('@TABLE@', _vb_literal(shape['table'])), 'テーブル ' + shape['table']
    else:
        what = 'シート ' + shape['sheet']
        rng = _RANGE_PLAIN
        for k, v in (('@CODE@', _vb_literal(shape['code_name'])), ('@SHEET@', _vb_literal(shape['sheet'])),
                     ('@HEAD@', str(shape['header_row'])), ('@C0@', str(shape['first_col'])), ('@C1@', str(shape['last_col']))):
            rng = rng.replace(k, v)
    src = src.replace('@RANGE@', rng)
    what = what.encode('cp932', errors='replace').decode('cp932').replace('"', '""')
    for k, v in (('@MARK@', mark), ('@MOD@', module), ('@OPEN@', opener), ('@DISP@', disp), ('@WHERE@', where), ('@FOLDER@', folder),
                 ('@HTML@', _vb_literal(html_file)), ('@TITLE@', _vb_literal(title)), ('@WHAT@', what)):
        src = src.replace(k, v)
    return src.replace('\r\n', '\n').replace('\n', '\r\n')


def analysis_module(shape, base, where, html_file):
    """画面を開くマクロと受け口のモジュール（CRLF）"""
    return fill_module(_VBA, shape, analysis_names(base), where, SCREEN_FOLDER, html_file, base + ' の分析', _MARK)


def _put_button(shape, wb, macro, name, label):
    """表の右上に、画面を開くボタンを 1 つ置く（同じ名前があれば付け直す）"""
    ws = shape['ws']
    try:
        ws.Shapes(name).Delete()
    except Exception:
        pass
    at = ws.Cells(shape['header_row'], shape['last_col'] + 2)
    for s in ws.Shapes:                                  # 分析画面とカレンダーのボタンが同じ所で重ならないように、下へずらす
        if str(s.Name).startswith(('btn_TA_', 'btn_TC_', 'btn_TS_')) and s.TopLeftCell.Address == at.Address:
            at = ws.Cells(s.BottomRightCell.Row + 1, at.Column)
    b = ws.Shapes.AddShape(5, at.Left, at.Top, 170, 32)
    b.Name = name
    b.Fill.ForeColor.RGB = 0xB05F1A
    b.Line.Visible = 0
    b.Placement = 3
    t = b.TextFrame2
    t.TextRange.Text = label
    t.TextRange.Font.Size = 12
    t.TextRange.Font.Bold = -1
    t.TextRange.Font.Fill.ForeColor.RGB = 0xFFFFFF
    t.VerticalAnchor = 3
    t.TextRange.ParagraphFormat.Alignment = 2
    b.OnAction = "'" + wb.Name.replace("'", "''") + "'!" + macro
    return str(at.Address).replace('$', '')


def open_table_for_screen(args, parts, screen_folder):
    """部品・ブック・置き場・表をそろえる → (xl, wb, 置き場の式, 置き場, 表の見立て)。だめなら訳を出して None"""
    from vbam_htmlform import read_table_shape
    from vbam_turbo import turbo_folder_expr
    lost = [f for f in parts if not os.path.exists(os.path.join(PARTS_DIR, f))]
    if lost:
        print(f'エラー: 部品がありません（{PARTS_DIR}）: ' + '・'.join(lost))
        return None
    xl, wb = get_workbook(None)
    if not wb.Path:
        print('エラー: 先にブックを保存してください（画面と部品を同じ場所に置きます）')
        return None
    where, folder, why = turbo_folder_expr(wb.Path, screen_folder)
    if why:
        print(f'エラー: {why}')
        return None
    pos = list(args.posargs or [])
    shape = read_table_shape(xl, wb, pos[0] if pos else None)
    if isinstance(shape, str):
        print(f'エラー: {shape}')
        return None
    return xl, wb, where, folder, shape


def install_screen(args, wb, shape, base, names, mark, word, folder, part_files, html, module_of, label):
    """マクロ・画面・部品（とボタン）を置く → ボタンの番地（無ければ ''）。前の物は控えを取る。だめなら訳を出して None"""
    from vbam_turbo import _comp_code, _html_filename, _import_vba_module, ensure_turbo_runtime
    module, opener, _disp = names
    for nm in names:
        why = check_vba_identifier(nm)
        if why:
            print(f'エラー: {why}（--name で名前を変えてください）')
            return None
    html_file = _html_filename(base)
    html_path = os.path.join(folder, html_file)
    old = next((c for c in wb.VBProject.VBComponents if c.Name.lower() == module.lower()), None)
    old_code = _comp_code(old) if old is not None else ''
    if old is not None and (mark not in old_code or f'Public Sub {opener}()' not in old_code):
        print(f'エラー: モジュール {module} は別の物が使っています（--name で名前を変えてください）')
        return None
    if (old is not None or os.path.exists(html_path)) and not getattr(args, 'overwrite', False):
        print(f'エラー: {base} の{word}は既にあります（作り直すなら --overwrite。前の物は控えを取ります）')
        return None
    old_bak = None
    stamp = f'{os.path.splitext(wb.Name)[0]}_{module}_{time.strftime("%Y%m%d_%H%M%S")}'
    if old is not None or os.path.exists(html_path):
        os.makedirs(BACKUP_DIR, exist_ok=True)
    if old is not None:
        old_bak = os.path.join(BACKUP_DIR, stamp + '.bas')
        old.Export(old_bak)
        old = None
    if os.path.exists(html_path):
        shutil.copy2(html_path, os.path.join(BACKUP_DIR, stamp + '.html'))

    st = ensure_turbo_runtime(wb)
    if st == 'failed' or not _import_vba_module(wb, module_of(html_file), module):
        print('エラー: マクロをブックに入れられませんでした' + (f'（前の控え: {old_bak}）' if old_bak else ''))
        return None
    os.makedirs(folder, exist_ok=True)
    for f in part_files:
        src, dst = os.path.join(PARTS_DIR, f), os.path.join(folder, f)
        if not os.path.exists(dst) or Path(src).read_bytes() != Path(dst).read_bytes():
            shutil.copy2(src, dst)
    Path(html_path).write_text(html, encoding='utf-8', newline='\n')
    if not getattr(args, 'button', False) or shape['protected']:
        return ''
    return _put_button(shape, wb, f'{module}.{opener}', f'btn_{module}', label)


def close_report(args, xl, wb, shape, names, folder, spot, notes, what):
    """出来た物の報告と、全体コンパイル・写真。what は、保護されたシートに入らない物（「画面で直した数は」）"""
    from types import SimpleNamespace

    from vbam_turbo import cmd_turbo_shot
    from vbam_vba import _compile_vbproject
    module, opener, _disp = names
    print(f'表: {"テーブル " + shape["table"] if shape["table"] else shape["sheet"] + "!" + shape["address"]}（今 {shape["data_n"]} 行。中身は開くたびに読む）')
    print(f'マクロ: {module}.{opener}' + (f'（ボタン: {spot}）' if spot else ''))
    print(f'画面と部品: {folder}（ブックを移すときは、このフォルダも一緒に）')
    for x in notes:
        print(x)
    if getattr(args, 'button', False) and not spot:
        print('注意: シートが保護されているので、ボタンは置いていません')
    if shape['protected']:
        print(f'注意: シートが保護されています。{what}、保護を外すまでシートに入りません')
    if int(wb.FileFormat) == 51:
        print('注意: このブックは .xlsx です。マクロを残すには .xlsm で保存してください')
    if shape['data_n'] > 30000:
        print('注意: 3 万行を超えています。開くのと絞り込みに時間がかかります')
    res = _compile_vbproject(xl, wb) or {}
    if res.get('ok') is False:
        print(f'全体コンパイル: NG（{res.get("detail")}）')
        return False
    print('全体コンパイル: PASS')
    if getattr(args, 'png', False):
        return cmd_turbo_shot(SimpleNamespace(posargs=[f'{module}.{opener}'], out_opt=None))
    return True


def cmd_turbo_analyze(args):
    """表から、触れる分析画面（グラフと明細が連動し、直した数がシートに入る）を作る: turbo-analyze [テーブル名|範囲|シート!範囲] [--date 列] [--value 列] [--by 列,列,列] [--name 名前] [--button] [--overwrite] [--png]"""
    t0 = time.time()
    got = open_table_for_screen(args, ('analysis.html', *PART_FILES), SCREEN_FOLDER)
    if got is None:
        return False
    xl, wb, where, folder, shape = got
    if shape['data_n'] < 2:
        print('エラー: 表の中身が 2 行もありません')
        return False
    roles = column_roles(shape)
    plan, why = analysis_plan(roles, lambda a, b: _pairs(shape, a, b), getattr(args, 'date', None), getattr(args, 'value', None), getattr(args, 'by', None))
    if why:
        print(f'エラー: {why}')
        return False
    base = str(getattr(args, 'name', None) or shape['table'] or shape['sheet'])
    names = analysis_names(base)
    spot = install_screen(args, wb, shape, base, names, _MARK, '分析画面', folder, PART_FILES, analysis_html(plan),
                          lambda html_file: analysis_module(shape, base, where, html_file), '分析画面を開く')
    if spot is None:
        return False

    print(f'===== turbo-analyze: {base} → 触れる分析画面（{time.time() - t0:.1f} 秒）=====')
    word = {'sum': '合計', 'avg': '平均'}[plan['agg']]
    notes = ['最初に見せる形（画面の中で選び直せる）: ' + ' ／ '.join(filter(None, [
        f'見る数 {plan["value"]}の{word}' if plan['value'] else '見る数 件数', f'日付 {plan["date"]}' if plan['date'] else '日付なし',
        f'棒 {plan["bar"]}' if plan['bar'] else '', f'表 {plan["y"]}×{plan["x"]}' if plan['y'] else ''])),
        '画面から直せる列: ' + ('・'.join(c['h'] for c in roles if c['role'] == 'num' and not c['formula']) or 'なし')]
    return close_report(args, xl, wb, shape, names, folder, spot, notes, '画面で直した数は')
