"""turbo-calendar: 予定の表から「つかんで動かせるカレンダー」（動かすとシートの日付が変わる VBA ターボの画面）を作る。

どの見出しを予定の名前・開始日・終了日・担当・分類に使うかはここで決めて画面に渡す。画面は turbo_parts/calendar.html の 1 枚で、
どの表でも同じ物を使う。部品（FullCalendar）はブックの隣の「カレンダー画面」フォルダに写すので、作った後はネットも AI も要らない。"""
import json
import re
import time
from pathlib import Path

from vbam_analysis import PARTS_DIR, _text, close_report, column_roles, fill_module, install_screen, open_table_for_screen

PART_FILES = ('fullcalendar.min.js', 'LICENSES.txt')
SCREEN_FOLDER = 'カレンダー画面'
_MARK = "' つかんで動かせるカレンダー（秀エクセルマネージャー turbo-calendar が作成）"
_NONE = ('なし', '無し', '-')

_START = re.compile(r'(?i)開始|着手|着工|出発|搬入|貸出|借用|チェックイン|から$|start|begin|from')
_END = re.compile(r'(?i)終了|完了|完成|竣工|帰着|搬出|返却|チェックアウト|満了|まで$|end|finish|until')
_END_SURE = re.compile(r'(?i)終了|まで$|end')
_DAY = re.compile(r'(?i)予定|実施|開催|予約|訪問|作業|期日|期限|納期|締切|締め切り|^日付?$|^月日$|due|date')
_PAST = re.compile(r'(?i)生年月日|誕生|入社|登録|作成|更新|記入|発行|受付|受注|申込|実績|created|updated')
_TITLE = re.compile(r'(?i)^(?:予定|件名|用件|要件|タイトル|題|行事|イベント|作業|内容|案件|工事|業務|会議|タスク|工程|項目|title|subject|task|event|summary)(?:名称|名|内容)?$')
_TITLE2 = re.compile(r'(?i)件名|内容|予定|作業|案件|工事|行事|イベント|タスク|業務|工程|名称|title|task')
_PERSON = re.compile(r'(?i)氏名|名前|顧客|お客|会社|得意先|取引先|利用者|name|customer|client')
_NOTE = re.compile(r'(?i)備考|メモ|摘要|住所|電話|メール|url|mail|note')
_ID = re.compile(r'(?i)番号|コード|曜日|(?:^|[^a-z])(?:no|id|code)(?:$|[^a-z])|^[#＃№]')
_WHO = re.compile(r'(?i)担当|社員|職員|スタッフ|講師|責任者|作業者|対応者|運転手|幹事|staff|owner|assignee|person')
_KINDS = [re.compile(x) for x in (r'(?i)分類|区分|種別|種類|種$|カテゴリ|category|type', r'(?i)状態|状況|ステータス|進捗|status', r'(?i)部署|部門|課$|班$|優先')]
_PLACE = re.compile(r'(?i)場所|会場|部屋|会議室|現場|行先|行き先|訪問先|設備|車両|place|room|location|venue')
_TIME = re.compile(r'(?i)時刻|時間|開始時|time')
_CLOCK = re.compile(r'\s*\d{1,2}[:：時]')


def _clock(col, vals):
    """時刻の列か（表示形式が時刻、または「10:00」のような文字）"""
    return bool(vals) and (col['kind'] == '時刻' or sum(1 for v in vals if isinstance(v, str) and _CLOCK.match(v)) >= len(vals) * 0.8)


def calendar_plan(shape, in_order=None, title=None, start=None, end=None, who=None, kind=None):
    """表の見立てから、どの見出しを何に使うかを決める → (設定, だめな訳)

    in_order(開始の列, 終了の列) は、終了日が開始日より後になっている行の割合。終了日の組が合っているかを確かめる"""
    cols, by_name = [], {}
    for c, role in zip(shape['columns'], column_roles(shape)):
        vals = shape['values'].get(c['offset']) or []
        c = dict(role, kind=c['kind'], n=len(vals), clock=_clock(c, vals), k=re.sub(r'\s', '', role['h']))     # k は空白・改行を除いた見出し
        c['date'] = c['role'] == 'date' or (not vals and c['kind'] in ('日付', '日時'))
        if c['h'] and c['h'] not in by_name:
            by_name[c['h']] = c
            cols.append(c)
    used = []

    def named(name, word, good):
        key = re.sub(r'\s', '', str(name))
        c = by_name.get(str(name).strip()) or next((c for c in cols if c['k'] == key), None)
        if c is None:
            return None, f'「{name}」という見出しはありません（見出し: {"・".join(by_name)}）'
        return (c, None) if good(c) else (None, f'「{name}」は{word}に使えません')

    def best(pool, score):
        pool = [(score(c), -i, c) for i, c in enumerate(pool) if c not in used]
        top = max(pool, key=lambda x: x[:2], default=None)
        return top[2] if top and top[0] > -100 else None

    # 開始日
    dates = [c for c in cols if c['date'] and c['n']]
    if start:
        day, why = named(start, '開始日', lambda c: c['date'] and c['n'])
        if why:
            return None, why
    else:
        day = best(dates, lambda c: (10 if _START.search(c['k']) else 0) + (5 if _DAY.search(c['k']) else 0)
                   - (8 if _PAST.search(c['k']) else 0) - (6 if _END.search(c['k']) else 0) - (2 if c['formula'] else 0))
        if day is None:
            return None, '日付の列が見つからないので、カレンダーにできません（文字で入った和暦などは、先に日付へ直してください）'
    used.append(day)

    # 終了日。見出しが「開始」と「終了」の組になっていて、値の前後も合うときだけ使う
    last = None
    if end and str(end).strip() not in _NONE:
        last, why = named(end, '終了日', lambda c: c['date'] and c is not day)
        if why:
            return None, why
    elif not end:
        def stem(h):
            return re.sub(r'日時|日付|[日付の\s]', '', _END.sub('', _START.sub('', h)))
        pair = _END if start or _START.search(day['k']) else _END_SURE
        last = best([c for c in cols if c['date'] and pair.search(c['k'])],
                    lambda c: (10 if stem(c['k']) == stem(day['k']) else 0) - (8 if _PAST.search(c['k']) else 0))
        if last is not None and in_order and last['n'] and in_order(day, last) < 0.8:
            last = None
    if last:
        used.append(last)

    clock = best([c for c in cols if c['clock']], lambda c: (5 if _START.search(c['k']) else 0) + (3 if _TIME.search(c['k']) else 0) - (6 if _END.search(c['k']) else 0))
    if clock:
        used.append(clock)

    # 予定の名前
    words = [c for c in cols if c['role'] in ('dim', 'text') and not c['clock'] and not c['date'] and c['n']]
    if title:
        name, why = named(title, '予定の名前', lambda c: c['n'] and c not in used)
        if why:
            return None, why
    else:
        def score(c):
            h = c['k']
            if _TITLE.search(h):
                return 20
            if _WHO.search(h) or any(k.search(h) for k in _KINDS) or _PLACE.search(h):
                return -4
            return (10 if _TITLE2.search(h) else 6 if _PERSON.search(h) else 1) - (8 if _NOTE.search(h) else 0) - (9 if _ID.search(h) else 0)
        name = best(words, score)
        if name is None:
            return None, '予定の名前にする文字の列が見つかりません（--title 見出し で指定できます）'
    used.append(name)

    def pick(want, word, find, good):
        if want and str(want).strip() in _NONE:
            return None, None
        if want:
            return named(want, word, lambda c: good(c) and c not in used)
        return find(), None

    owner, why = pick(who, '担当', lambda: best([c for c in words if _WHO.search(c['k'])], lambda c: 0),
                      lambda c: c['n'] and not c['date'])
    if why:
        return None, why
    if owner:
        used.append(owner)

    def find_kind():
        for k in _KINDS:
            hit = best([c for c in words if k.search(c['k']) and 1 <= c['distinct'] <= 40], lambda c: 0)
            if hit:
                return hit
        return best([c for c in words if c['role'] == 'dim' and 2 <= c['distinct'] <= 8
                     and not (_ID.search(c['k']) or _NOTE.search(c['k']) or _PLACE.search(c['k']))], lambda c: 0)
    group, why = pick(kind, '色分け', find_kind, lambda c: c['n'] and not c['date'])
    if why:
        return None, why
    if group is None and owner and 2 <= owner['distinct'] <= 8 and not kind and not who:
        group, owner = owner, None                      # 分ける列が無ければ、担当で色を分ける
    if group and group not in used:
        used.append(group)

    more = [c for c in cols if c not in used and c['n'] and not c['formula']]
    more.sort(key=lambda c: not _PLACE.search(c['k']))
    more = more[:8]
    h = lambda c: c['h'] if c else ''                   # noqa: E731
    return {'title': '', 'name': name['h'], 'start': day['h'], 'end': h(last), 'time': h(clock), 'who': h(owner), 'kind': h(group),
            'more': [{'h': c['h'], 't': 'p' if c['percent'] else 'n' if c['role'] == 'num' else 's'} for c in more],
            'place': 0 if more and _PLACE.search(more[0]['h']) else -1,
            'edit': not day['formula'], 'span': bool(last) and not last['formula'],
            'others': [c['h'] for c in dates if c is not day and c is not last]}, None


def calendar_html(plan):
    """部品置き場の画面に、この表の見立てを差し込む"""
    html = Path(PARTS_DIR, 'calendar.html').read_text(encoding='utf-8')
    return html.replace('/*CONFIG*/{}/*CEND*/', json.dumps(plan, ensure_ascii=False).replace('</', '<\\/'))


_VBA = r'''Attribute VB_Name = "@MOD@"
@MARK@
' 予定の中身は開くたびに読む。画面と部品はブックの隣の「@FOLDER@」フォルダ（ブックと一緒に動かす）
Private 前の行 As Variant          ' 画面に出している 1 行ずつの文。今のシートと違う行は動かさず、変わった行だけを送る

Public Sub @OPEN@()
    Dim 置き場 As String, 名 As Variant, 訳 As String, 紙 As String
    If InStr(ThisWorkbook.Path, "://") > 0 Then
        MsgBox "OneDrive などネット上の場所にあるブックからは開けません。" & vbCrLf & _
            "ブックと「@FOLDER@」フォルダを、パソコンの中の同じ場所に置いてください。", vbExclamation
        Exit Sub
    End If
    置き場 = @WHERE@
    For Each 名 In Array(@HTML@, "fullcalendar.min.js")
        If Not CreateObject("Scripting.FileSystemObject").FileExists(置き場 & "\" & 名) Then
            MsgBox "「" & 名 & "」が見つかりません。" & vbCrLf & "「@FOLDER@」フォルダを、このブックと同じ場所に置いてください。", vbExclamation
            Exit Sub
        End If
    Next
    訳 = 予定を読む(前の行)
    If 訳 <> "" Then MsgBox 訳, vbExclamation: Exit Sub
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open: .LoadFromFile 置き場 & "\" & @HTML@: 紙 = .ReadText: .Close
    End With
    紙 = Replace(Replace(紙, "/*DATA*/[]/*END*/", "[" & 束ねる(前の行) & "]"), "<!--動き-->", TurboWV2.画面の動き())
    If Not TurboWV2.フォームを実行(紙, @TITLE@, 1280, 820, _
        "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!@MOD@.@DISP@", Nothing, False, "", 置き場) Then
        If TurboWV2.最後の誤り <> "" Then MsgBox "画面を開けませんでした。" & vbCrLf & TurboWV2.最後の誤り, vbExclamation
    End If
End Sub

' 画面からの頼み（移す・見る・読み直す）。済んだら、変わった行を画面へ返す
Public Function @DISP@(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Variant
    Dim 訳 As String
    Set @DISP@ = CreateObject("Scripting.Dictionary")
    On Error GoTo しくじり
    Select Case イベント名
        Case "見る"
            訳 = 行を見せる(補足)
            If 訳 = "" Then Exit Function
        Case "移す": 訳 = 日付を書く(補足)
        Case "読み直す"
        Case Else: Exit Function
    End Select
    変わりを送る 訳, イベント名 = "読み直す"
    Exit Function
しくじり:
    TurboWV2.JSを実行 "window.taken([],false," & 字("できませんでした。" & Err.Description) & ");"
End Function

Private Sub 変わりを送る(ByVal 訳 As String, ByVal 全部 As Boolean)
    Dim 今 As Variant, 読めない訳 As String, i As Long, 数 As Long, 束() As String, 要る As Boolean
    読めない訳 = 予定を読む(今)
    If 読めない訳 <> "" Then TurboWV2.JSを実行 "window.taken([],false," & 字(読めない訳) & ");": Exit Sub
    If IsEmpty(前の行) Then
        全部 = True
    ElseIf UBound(今) <> UBound(前の行) Then
        全部 = True
    End If
    ReDim 束(0 To 999)
    For i = 1 To UBound(今)
        If 全部 Then 要る = 今(i) <> "" Else 要る = 今(i) <> 前の行(i)
        If 要る Then
            If 数 = 1000 Then TurboWV2.JSを実行 "window.part([" & Join(束, ",") & "]);": 数 = 0: ReDim 束(0 To 999)
            束(数) = IIf(今(i) = "", "[" & i & "]", 今(i)): 数 = 数 + 1
        End If
    Next
    前の行 = 今
    If 数 > 0 Then ReDim Preserve 束(0 To 数 - 1)
    TurboWV2.JSを実行 "window.taken([" & IIf(数 > 0, Join(束, ","), "") & "]," & IIf(全部, "true", "false") & "," & 字(訳) & ");"
End Sub

Private Function 日付を書く(ByVal 補足 As Object) As String
    Dim 行 As Range, 列() As Long, 始 As Range, 終 As Range, 始の式 As Variant, 終の式 As Variant, 式の終 As Boolean, 名 As Variant
    名 = 見出しの並び()
    Set 行 = 画面の行(補足, 列)
    If 行 Is Nothing Then 日付を書く = "シートの方が先に変わっていたので、動かしていません。今のシートの中身を出し直しました。": Exit Function
    Set 始 = 行.Cells(1, 列(1))
    If 始.HasFormula Then 日付を書く = "「" & 名(1) & "」が式で決まっているので、画面からは動かせません。": Exit Function
    If 列(2) > 0 Then
        Set 終 = 行.Cells(1, 列(2)): 式の終 = 終.HasFormula
        If 式の終 And 補足("__how") = "r" Then 日付を書く = "「" & 名(2) & "」が式で決まっているので、日数は画面から変えられません。": Exit Function
        If 日の文(終.Value) <> "" And 日の文(終.Value) < 日の文(始.Value) And Not 式の終 Then
            日付を書く = "「" & 名(2) & "」が「" & 名(1) & "」より前になっています。先にシートで直してください。": Exit Function
        End If
        If 式の終 Then Set 終 = Nothing
    End If
    始の式 = 始.Formula
    If Not 終 Is Nothing Then 終の式 = 終.Formula
    On Error GoTo 書けない
    日を入れる 始, CStr(補足("__s")), 始
    If Not 終 Is Nothing Then
        If CStr(補足("__e")) = "" Then
            終.ClearContents                 ' 元に戻す: はじめは空だった
        ElseIf 終の式 <> "" Or CStr(補足("__e")) <> CStr(補足("__s")) Then
            日を入れる 終, CStr(補足("__e")), 始
        End If
    End If
    If Application.Calculation <> xlCalculationAutomatic Then Application.Calculate
    Exit Function
書けない:
    日付を書く = "シートに書けなかったので、動かしていません。" & Err.Description
    On Error Resume Next
    元へ戻す 始, 始の式
    If Not 終 Is Nothing Then 元へ戻す 終, 終の式
End Function

' 日付だけを替える。日付についた時刻・文字で入った日付の書き方・表示形式はそのまま
Private Sub 日を入れる(ByVal 的 As Range, ByVal 文 As String, ByVal 見本 As Range)
    Dim 日 As Double, 元 As Variant, 桁 As String
    日 = CDbl(DateSerial(CInt(Left$(文, 4)), CInt(Mid$(文, 6, 2)), CInt(Mid$(文, 9, 2))))
    元 = 的.Value
    If IsEmpty(元) Then
        If VarType(見本.Value) = vbString Then
            元 = 見本.Value
        ElseIf 的.NumberFormat = "General" Or 的.NumberFormat = "@" Then
            的.NumberFormat = 見本.NumberFormat
        End If
    End If
    If VarType(元) = vbString Then
        元 = Trim$(元)
        If InStr(元, ":") > 0 Or InStr(元, " ") > 0 Or Not 元 Like "####[/年.-]#*" Then Err.Raise 5, , "日付の書き方が読み取れません（" & 元 & "）。"
        桁 = IIf(元 Like "####?##?##*", "00", "0")
        If Mid$(元, 5, 1) = "年" Then
            元 = Year(日) & "年" & Format$(Month(日), 桁) & "月" & Format$(Day(日), 桁) & "日"
        Else
            元 = Year(日) & Mid$(元, 5, 1) & Format$(Month(日), 桁) & Mid$(元, 5, 1) & Format$(Day(日), 桁)
        End If
        文字で入れる 的, 元
    Else
        If VarType(元) = vbDate Then 日 = 日 + (CDbl(元) - Int(CDbl(元)))
        的.Value = CDate(日)
    End If
    If Not 決まりに合う(的) Then Err.Raise 5, , "このセルの入力規則に合わない日付です。"
End Sub

Private Function 決まりに合う(ByVal 的 As Range) As Boolean
    決まりに合う = True
    On Error Resume Next
    決まりに合う = 的.Validation.Value
End Function

Private Sub 文字で入れる(ByVal 的 As Range, ByVal 文 As String)
    If 的.NumberFormat = "@" Then 的.Value = 文 Else 的.Value = "'" & 文
End Sub

Private Sub 元へ戻す(ByVal 的 As Range, ByVal 式 As Variant)
    If 的.Formula = 式 Then Exit Sub
    If VarType(的.Value) = vbString And 式 <> "" Then 文字で入れる 的, CStr(式) Else 的.Formula = 式
End Sub

Private Function 行を見せる(ByVal 補足 As Object) As String
    Dim 行 As Range, 列() As Long
    Set 行 = 画面の行(補足, 列)
    If 行 Is Nothing Then 行を見せる = "シートの方が先に変わっていました。今のシートの中身を出し直しました。": Exit Function
    行.Worksheet.Activate
    Application.Goto 行, False
End Function

' 画面に出している行と、今のシートの行が同じなら、その行。違えば Nothing
Private Function 画面の行(ByVal 補足 As Object, ByRef 列() As Long) As Range
    Dim 範囲 As Range, 値 As Variant, 番 As Long
    Set 範囲 = 表の範囲(): 番 = CLng(補足("__id"))
    If 範囲 Is Nothing Or IsEmpty(前の行) Then Exit Function
    If 番 < 1 Or 番 >= 範囲.Rows.Count Or 番 > UBound(前の行) Then Exit Function
    値 = 範囲.Value
    If 列を探す(値, 列) <> "" Then Exit Function
    If 行の文(値, 番 + 1, 列) = 前の行(番) Then Set 画面の行 = 範囲.Rows(番 + 1)
End Function

@RANGE@

' 予定の名前・開始日・終了日・時刻・担当・分類、残りは右の欄に出すだけの列（無い物は空）
Private Function 見出しの並び() As Variant
    見出しの並び = Array(@HEADS@)
End Function

' 1 行ずつの文（日付の無い行は空）を作る。だめな訳を返す（無ければ空）
Private Function 予定を読む(ByRef 行 As Variant) As String
    Dim 範囲 As Range, 値 As Variant, 列() As Long, i As Long, 束() As String
    On Error GoTo 無い
    Set 範囲 = 表の範囲()
    On Error GoTo 0
    If 範囲 Is Nothing Then GoTo 無い
    If 範囲.Rows.Count < 2 Then 予定を読む = "表に中身の行がありません。": Exit Function
    値 = 範囲.Value
    予定を読む = 列を探す(値, 列)
    If 予定を読む <> "" Then Exit Function
    ReDim 束(1 To UBound(値, 1) - 1)
    For i = 2 To UBound(値, 1): 束(i - 1) = 行の文(値, i, 列): Next
    行 = 束
    Exit Function
無い:
    予定を読む = "元の表が見つからないか、中身の行がありません（@WHAT@）。シートや表の名前を変えたときは、画面を作り直してください。"
End Function

Private Function 列を探す(ByRef 値 As Variant, ByRef 列() As Long) As String
    Dim 名 As Variant, k As Long, j As Long
    名 = 見出しの並び()
    ReDim 列(0 To UBound(名))
    For k = 0 To UBound(名)
        If 名(k) <> "" Then
            For j = 1 To UBound(値, 2)
                If 見出しの字(値(1, j)) = 名(k) Then 列(k) = j: Exit For
            Next
            If 列(k) = 0 And k <= 2 Then
                列を探す = "表に「" & 名(k) & "」の列がありません。見出しを変えたときは、画面を作り直してください。"
                Exit Function
            End If
        End If
    Next
End Function

Private Function 行の文(ByRef 値 As Variant, ByVal i As Long, ByRef 列() As Long) As String
    Dim 初 As String, 終 As String, k As Long
    初 = 日の文(値(i, 列(1)))
    If 初 = "" Then Exit Function
    If 列(2) > 0 Then 終 = 日の文(値(i, 列(2)))
    行の文 = "[" & (i - 1) & "," & 字(欄の文(値(i, 列(0)))) & ",""" & 初 & """,""" & 終 & """," & 字(時の文(値, i, 列))
    For k = 4 To UBound(列)
        If 列(k) = 0 Then 行の文 = 行の文 & ",""""" Else 行の文 = 行の文 & "," & 字(欄の文(値(i, 列(k))))
    Next
    行の文 = 行の文 & "]"
End Function

Private Function 束ねる(ByRef 行 As Variant) As String
    Dim i As Long, 数 As Long, 束() As String
    ReDim 束(0 To UBound(行))
    For i = 1 To UBound(行)
        If 行(i) <> "" Then 束(数) = 行(i): 数 = 数 + 1
    Next
    If 数 = 0 Then Exit Function
    ReDim Preserve 束(0 To 数 - 1)
    束ねる = Join(束, ",")
End Function

Private Function 見出しの字(ByVal 値 As Variant) As String
    If Not IsError(値) Then 見出しの字 = Trim$(Replace(Replace(Replace(CStr(値), vbCr, ""), vbLf, " "), vbTab, " "))
End Function

Private Function 日の文(ByVal 値 As Variant) As String
    If VarType(値) = vbString Then
        値 = Trim$(値)
        If Not 値 Like "####[/年.-]#*[/月.-]#*" Then Exit Function
        If Mid$(値, 5, 1) = "." Then 値 = Replace(値, ".", "/")
        If Not IsDate(値) Then Exit Function
        値 = CDate(値)
    End If
    If VarType(値) <> vbDate Then Exit Function
    If Year(値) >= 1900 Then 日の文 = Format$(値, "yyyy-mm-dd")
End Function

' 時刻の列。無ければ、開始日についている時刻
Private Function 時の文(ByRef 値 As Variant, ByVal i As Long, ByRef 列() As Long) As String
    Dim 物 As Variant
    If 列(3) > 0 Then 物 = 値(i, 列(3)) Else 物 = 値(i, 列(1))
    Select Case VarType(物)
        Case vbDate, vbDouble
            If CDbl(物) <> Int(CDbl(物)) Or (列(3) > 0 And CDbl(物) = 0) Then 時の文 = Format$(CDate(物), "h:nn")
        Case vbString
            If 列(3) > 0 Then 時の文 = Trim$(物)
    End Select
End Function

Private Function 欄の文(ByVal 値 As Variant) As String
    Select Case VarType(値)
        Case vbError, vbEmpty, vbNull
        Case vbDate
            If CDbl(値) < 1 Then
                欄の文 = Format$(値, "h:nn")
            Else
                欄の文 = Format$(値, "yyyy/m/d") & IIf(CDbl(値) <> Int(CDbl(値)), Format$(値, " h:nn"), "")
            End If
        Case Else: 欄の文 = Trim$(CStr(値))
    End Select
End Function

Private Function 字(ByVal 文 As String) As String
    字 = Replace(TurboWV2.JS文字(文), "</", "<\/")
End Function
'''


def calendar_names(base):
    from vbam_turbo import turbo_ident
    ident = turbo_ident(base, '表')
    return f'TC_{ident}'[:31], f'{ident}をカレンダーで開く', f'{ident}のカレンダー窓口'


def calendar_module(shape, plan, base, where, html_file):
    """カレンダーを開くマクロと受け口のモジュール（CRLF）"""
    from vbam_turbo import _vb_literal
    heads = [plan['name'], plan['start'], plan['end'], plan['time'], plan['who'], plan['kind'], *(c['h'] for c in plan['more'])]
    return fill_module(_VBA.replace('@HEADS@', ', _\n        '.join(_vb_literal(x) for x in heads)), shape, calendar_names(base), where,
                       SCREEN_FOLDER, html_file, base + ' のカレンダー', _MARK)


def _column(shape, c):
    ws, at = shape['ws'], shape['first_col'] + c['offset'] - 1
    v = ws.Range(ws.Cells(shape['header_row'] + 1, at), ws.Cells(shape['header_row'] + shape['data_n'], at)).Value2
    return [r[0] for r in v] if isinstance(v, tuple) else [v]


def _in_order(shape, a, b):
    """終了の列が開始の列より前になっていない行の割合（どちらかが空の行は数えない）"""
    pairs = [(x, y) for x, y in zip(_column(shape, a), _column(shape, b)) if x not in (None, '') and y not in (None, '')]
    good = sum(1 for x, y in pairs if (type(x) is type(y) and int(y) >= int(x) if isinstance(x, float) and isinstance(y, float) else _text(y) >= _text(x)))
    return good / len(pairs) if pairs else 1


def cmd_turbo_calendar(args):
    """予定の表から、つかんで動かせるカレンダー（動かすとシートの日付が変わる）を作る: turbo-calendar [テーブル名|範囲|シート!範囲] [--title 列] [--start 列] [--end 列] [--who 列] [--kind 列] [--name 名前] [--button] [--overwrite] [--png]"""
    t0 = time.time()
    got = open_table_for_screen(args, ('calendar.html', *PART_FILES), SCREEN_FOLDER)
    if got is None:
        return False
    xl, wb, where, folder, shape = got
    if shape['data_n'] < 1:
        print('エラー: 表に中身の行がありません')
        return False
    plan, why = calendar_plan(shape, lambda a, b: _in_order(shape, a, b), *(getattr(args, k, None) for k in ('title', 'start', 'end', 'who', 'kind')))
    if why:
        print(f'エラー: {why}')
        return False
    base = str(getattr(args, 'name', None) or shape['table'] or shape['sheet'])
    plan['title'] = base
    names = calendar_names(base)
    done = install_screen(args, wb, shape, base, names, _MARK, 'カレンダー', folder, PART_FILES, calendar_html(plan),
                          lambda html_file: calendar_module(shape, plan, base, where, html_file), 'カレンダーで開く')
    if done is None:
        return False

    print(f'===== turbo-calendar: {base} → つかんで動かせるカレンダー（{time.time() - t0:.1f} 秒）=====')
    use = [('予定の名前', plan['name']), ('開始日' if plan['end'] else '日付', plan['start']), ('終了日', plan['end']), ('時刻', plan['time']),
           ('担当', plan['who']), ('色分け', plan['kind']), ('右の欄に出すだけ', '・'.join(c['h'] for c in plan['more']))]
    notes = ['使う列（違っていたら --title・--start・--end・--who・--kind で名指しして --overwrite。使わないなら「なし」）: '
             + ' ／ '.join(f'{a}＝{b}' for a, b in use if b)]
    if plan['others']:
        notes.append('使っていない日付の列: ' + '・'.join(plan['others']))
    day = next(c for c in shape['columns'] if c['header'] == plan['start'])
    blank = shape['data_n'] - len(shape['values'].get(day['offset']) or [])
    if blank:
        notes.append(f'「{plan["start"]}」が空の {blank} 行は、カレンダーに出ません')
    if not plan['edit']:
        notes.append(f'注意: 「{plan["start"]}」が式なので、見るだけの画面です（つかんで動かせません）')
    elif plan['end'] and not plan['span']:
        notes.append(f'「{plan["end"]}」は式なので、日数は画面から変えられません（動かすと式どおりに付いてきます）')
    return close_report(args, xl, wb, shape, names, folder, done, notes, '動かした日付は')

