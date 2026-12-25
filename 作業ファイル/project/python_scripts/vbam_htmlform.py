"""vbam_htmlform.py - HTML のユーザーフォーム（2026-12-18）

Excel の UserForm の代わりに、HTML 1 枚を Edge の小さな窓（--app）で開いて入力を受け取る。
受け渡しはクリップボード（目印 HTMLFORM:<nonce>:OK|CANCEL|ERROR）。
VBA の部品（モジュール HtmlForm）と HTML の部品（script）が対になる。

  html-form-module      部品をブックに入れる・新しくする（--html で HTML の部品の script も新しく）
  html-form-from-table  表の見出しと中身から、HTML の入力フォームと 1 行足すマクロを作る
  html-form-from-userform  今ある UserForm の配置から、同じ並びの HTML と開くマクロを作る（元のイベントの中身はコメントで添える）
  html-form-check       UserForm を置き直し・写真・本物の窓で決定までを 1 回で（中身の名前=値 を渡せる）
  html-form-shot        HTML フォームを写真にする（Edge の headless）
  html-form-test        マクロを本物の窓で走らせ、渡した値で決定まで通し、変わったセルを返す（既定は元に戻す）

試しの口: html-form-test は %TEMP%\\htmlform_test のファイル（Fill.txt）に値を置く。
（レジストリだと、Python Manager の py から起こした Python の書き込みが閉じ込められ、Excel から見えない。12/18 実機）
部品の VBA はそれを 1 回だけ読んで消し、URL の __test で画面に渡し、Edge を別の置き場と口（Port・Profile）で開く。
道具はその口（CDP）から Ctrl+Enter を送る＝人がキーで決定するのと同じ通り道（窓が手前に無くても届く）。
VBA は結末を HtmlForm\\Test\\Result に残す。外の部品（playwright 等）は使わない（CDP の websocket は標準の部品で書いた）。
"""
import html as _html
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
from datetime import date
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import quote, urlencode

from vbam_core import BACKUP_DIR, SCRIPT_DIR, call_log_write, check_vba_identifier, get_workbook

MODULE_NAME = 'HtmlForm'
MODULE_VERSION = '2026-12-19b'
TEMPLATE_FILE = 'htmlform_template.html'
SHOT_FILE = os.path.join(SCRIPT_DIR, '_last_html_form.png')
PART_MARK = '/* ===== HTMLフォームの部品'
SEP = '\x1f'
_TMP_DIR = os.path.join(SCRIPT_DIR, '_htmlform_tmp')
_SNAP_MAX = 200_000


# ---------------------------------------------------------------- VBA の部品
# 英語の短い変数名（path・url・s・p など）を使わない。VBA は名前の大文字小文字をブック全体でそろえるので、
# 取り込んだだけで人のモジュールの .Path が .path に変わる（2026-12-18 実機）。
_VBA_MODULE = r'''Attribute VB_Name = "HtmlForm"
Option Explicit

' ============================================================
'  HTMLフォーム（部品）  版: 2026-12-19b
'  HTML 1 ファイルを Edge の小さな窓で開き、入力された値を受け取る。
'  Excel マネージャーの html-form-module が入れ、新しくする部品（ここは書き換えない）。
'
'  使い方:
'    Dim 結果 As Object
'    Set 結果 = HTMLフォームを開く(ThisWorkbook.Path & "\form.html", _
'                 "date", Date, _
'                 "staff_list", Worksheets("リスト").Range("A2:A4"))
'    If 結果 Is Nothing Then Exit Sub   ' 理由は HTMLフォームの結末
'    HTMLフォームの値を書く Range("B5"), 結果("staff"), "文字"
'
'  ・渡すものは「名前, 値」の組で並べる。名前は HTML の欄の name。
'  ・「名前_list」に範囲か配列を渡すと、その select の選択肢になる
'    （入力規則のリストは 入力規則の選択肢(セル) で今の中身を取れる）。
'  ・日付は yyyy-mm-dd、True/False は 1/0 にして渡す。
'  ・返るのは name → 文字列 の Dictionary（チェックは "1" / "0"、改行は vbLf）。
'    キャンセル・窓を閉じたときは Nothing。
'  ・開いたまま Excel に頼む: 渡すものに "__応答", "マクロ名" を足し、HTML に data-ask="頼み" のボタンを置く。
'    マクロは Public Function 名前(ByVal 頼み As String, ByVal 値 As Object) As Object で、答えの
'    Dictionary を返す（名前→値で欄に入る。__message は知らせ、__error は困ったこと、__clear="1" で画面を空に、
'    __focus で次の欄、名前_list で選択肢、__close="1" で窓を閉じて今の値を決定として返す）。答えは HTML と同じフォルダの _htmlform_<目印>.js に書き、閉じたら消す。
'  ・常駐（モードレス）: HTMLフォームを常駐で開く(パス, 辞書, "閉じたらのマクロ名") は窓を開いてすぐ戻る。
'    窓を開いたまま Excel も使え、頼みは "__応答" のマクロ、閉じたら 閉じたらのマクロ(結果 As Object) が呼ばれる
'    （キャンセル・× は Nothing）。見張りは Excel が手すきのときに 0.25 秒ごとにクリップボードの番号だけを見る
'    （Application.OnTime・外とは通信しない）。常駐の窓が無くなれば止まる。ブックを閉じる前は HTMLフォームの常駐を止める。
'  ・日本語入力: 渡すものに "__ime", "on"（off・hiragana・katakana・katakanahalf・alphafull）を足すと、窓が開いたときに
'    その IME に合わせる（元の IMEMode。Edge の HTML には IME を切り替える手が無いので Excel から窓に頼む）。
'    開いたままの頼みの答えに "__ime" を入れても同じ。
'  ・セルに書くのは HTMLフォームの値を書く（"日付"・"日時"・"時刻"・"数"・"割合"・"文字"）。
'  ・HTML の側は htmlform_template.html の「部品」の script を使う。
'  ・受け渡しにクリップボードを使う（受け取った後は空にする）。
' ============================================================

Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function GetClipboardData Lib "user32" (ByVal uFormat As Long) As LongPtr
Private Declare PtrSafe Function GetClipboardSequenceNumber Lib "user32" () As Long
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, ByVal src As LongPtr, ByVal cb As LongPtr)
Private Declare PtrSafe Function FindWindowW Lib "user32" (ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr) As LongPtr
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function ImmGetDefaultIMEWnd Lib "imm32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, _
    ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByRef lpdwResult As LongPtr) As LongPtr
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hWnd As LongPtr, ByVal dwAttribute As Long, _
    ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long

Private Const CF_UNICODETEXT As Long = 13
Private Const WM_CLOSE As Long = &H10
Private Const WM_IME_CONTROL As Long = &H283
Private Const 窓を待つ秒 As Double = 30
Private Const 入力を待つ秒 As Double = 3600
Private Const 試しを待つ秒 As Double = 30

' 最後に開いたフォームがどう終わったか（決定・キャンセル・閉じました・時間切れ など）
Public HTMLフォームの結末 As String

Private 使用中 As Boolean
Private 応答マクロ As String, 答えの置き場 As String
Private 常駐 As Object, 見張りの時刻 As Date, 見張りの前の番号 As Long
Private 開くときのIME As String, 頼みの窓 As LongPtr

Public Function HTMLフォームを開く(ByVal HTMLのパス As String, ParamArray 渡すもの() As Variant) As Object
    Dim 組 As Variant, 試し As String, 子 As Boolean

    ' Excel マネージャーの html-form-test からの試しの頼み（1 回読んだら消す）
    試し = 試しの頼み(子)

    組 = 渡すもの
    Set HTMLフォームを開く = 窓で受け取る(HTMLのパス, 組, 試し)
    If Len(試し) > 0 And Not 子 Then 試しに書く "Result", HTMLフォームの結末
End Function

' 渡すものを Dictionary（名前 → 値）で渡す形。欄が多いときに使う（行の継続 _ は 24 本までなので）。省くなら Nothing
Public Function HTMLフォームを辞書で開く(ByVal HTMLのパス As String, Optional ByVal 渡すもの As Object = Nothing) As Object
    Dim 組 As Variant, 鍵 As Variant, i As Long, 試し As String, 子 As Boolean

    試し = 試しの頼み(子)

    If 渡すもの Is Nothing Then
        組 = Array()
    ElseIf 渡すもの.Count = 0 Then
        組 = Array()
    Else
        ReDim 組(0 To 渡すもの.Count * 2 - 1)
        For Each 鍵 In 渡すもの.Keys
            組(i) = CStr(鍵)
            If IsObject(渡すもの(鍵)) Then Set 組(i + 1) = 渡すもの(鍵) Else 組(i + 1) = 渡すもの(鍵)
            i = i + 2
        Next 鍵
    End If
    Set HTMLフォームを辞書で開く = 窓で受け取る(HTMLのパス, 組, 試し)
    If Len(試し) > 0 And Not 子 Then 試しに書く "Result", HTMLフォームの結末
End Function

' 常駐（モードレス）で開く: 窓を開いてすぐ戻る（開けなければ False。理由は HTMLフォームの結末）。
' 頼みは 渡すものの "__応答" のマクロに、窓が閉じたら 閉じたら のマクロ(結果 As Object) に来る（キャンセル・× は Nothing）
Public Function HTMLフォームを常駐で開く(ByVal HTMLのパス As String, Optional ByVal 渡すもの As Object = Nothing, _
                                     Optional ByVal 閉じたら As String = "") As Boolean
    Dim 組 As Variant, 試し As String, 目印 As String, 題 As String, 項 As Object

    試し = 試しの値("Fill", True)
    組 = 辞書を組に(渡すもの)
    If Not 窓を開く(HTMLのパス, 組, 試し, 目印, 題) Then
        If Len(試し) > 0 Then 試しに書く "Result", HTMLフォームの結末
        Exit Function
    End If
    If 常駐 Is Nothing Then Set 常駐 = CreateObject("Scripting.Dictionary")
    If 常駐.Count = 0 Then 見張りの前の番号 = GetClipboardSequenceNumber()
    Set 項 = CreateObject("Scripting.Dictionary")
    項("題") = 題
    項("応答") = 応答マクロ
    項("置き場") = 答えの置き場
    項("閉じたら") = 閉じたら
    項("窓") = 0
    項("消えて") = 0
    項("始め") = Timer
    項("試し") = (Len(試し) > 0)
    項("IME") = 開くときのIME
    項("IME回") = 0
    項("窓の時") = 0
    常駐.Add 目印, 項
    If Len(試し) > 0 Then 試しに書く "Resident", "1"
    HTMLフォームの結末 = "開いています"
    見張りを掛ける
    HTMLフォームを常駐で開く = True
End Function

' 常駐の窓の見張り（Application.OnTime から呼ばれる。引数があるのでマクロの一覧には出ない）。
' クリップボードの番号が変わったときだけ読む。窓が消えたら終える。常駐が無くなれば次を掛けない
Public Sub HTMLフォームの常駐を見張る(Optional ByVal 内向き As Boolean)
    Dim 番号 As Long, 中身 As String, 読めた As Boolean, 鍵 As Variant, 項 As Object
    Dim 頭 As String, 題 As String, 窓 As LongPtr, 回 As Long

    見張りの時刻 = 0
    If 常駐 Is Nothing Then Exit Sub
    On Error GoTo 次へ
    番号 = GetClipboardSequenceNumber()
    If 番号 <> 見張りの前の番号 Then
        中身 = クリップボードの文字(読めた)
        If 読めた Then
            見張りの前の番号 = 番号
            For Each 鍵 In 常駐.Keys
                頭 = "HTMLFORM:" & 鍵 & ":"
                If Left$(中身, Len(頭)) = 頭 Then
                    クリップボードを空にする
                    Set 項 = 常駐(鍵)
                    応答マクロ = 項("応答")
                    答えの置き場 = 項("置き場")
                    If Mid$(中身, Len(頭) + 1, 4) = "ASK:" Then
                        頼みの窓 = 項("窓")
                        頼みに答える Mid$(中身, Len(頭) + 5)
                    Else
                        常駐を終える CStr(鍵), Mid$(中身, Len(頭) + 1)
                    End If
                    見張りの前の番号 = GetClipboardSequenceNumber()
                    Exit For
                End If
            Next 鍵
        End If
    End If

    For Each 鍵 In 常駐.Keys
        Set 項 = 常駐(鍵)
        If 項("窓") = 0 Then
            題 = 項("題")
            窓 = Edgeの窓(題)
            If 窓 <> 0 Then
                項("窓") = 窓
                項("窓の時") = Timer
                明るい題の帯にする 窓
                SetForegroundWindow 窓
            ElseIf 経過秒(項("始め")) > 窓を待つ秒 Then
                HTMLフォームの結末 = "窓が開きませんでした"
                常駐を終える CStr(鍵), ""
            End If
        ElseIf IsWindow(項("窓")) = 0 Then
            ' 閉じた直後に書き込みが届くことがあるので、少し待ってから諦める
            項("消えて") = 項("消えて") + 1
            If 項("消えて") > 4 Then
                HTMLフォームの結末 = "閉じました"
                常駐を終える CStr(鍵), ""
            End If
        ElseIf 項("試し") Then
            If 経過秒(項("始め")) > 試しを待つ秒 * 2 Then PostMessageW 項("窓"), WM_CLOSE, 0, 0
        End If
        If 項("窓") <> 0 And Len(項("IME")) > 0 Then
            回 = 項("IME回")
            If IMEの時か(項("窓の時"), 回) Then IMEを合わせる 項("窓"), 項("IME")
            項("IME回") = 回
        End If
    Next 鍵
次へ:
    見張りを掛ける
End Sub

' 常駐の窓を全部閉じて見張りを止める（ブックを閉じる前などに）
Public Sub HTMLフォームの常駐を止める(Optional ByVal 内向き As Boolean)
    Dim 鍵 As Variant, 項 As Object

    On Error Resume Next
    If 見張りの時刻 <> 0 Then
        Application.OnTime 見張りの時刻, "'" & ThisWorkbook.Name & "'!HTMLフォームの常駐を見張る", , False
    End If
    見張りの時刻 = 0
    If 常駐 Is Nothing Then Exit Sub
    For Each 鍵 In 常駐.Keys
        Set 項 = 常駐(鍵)
        If 項("窓") <> 0 Then PostMessageW 項("窓"), WM_CLOSE, 0, 0
        答えの置き場 = 項("置き場")
        答えを片付ける
    Next 鍵
    常駐.RemoveAll
End Sub

Private Sub 見張りを掛ける()
    If 常駐 Is Nothing Then Exit Sub
    If 常駐.Count = 0 Then Exit Sub
    If 見張りの時刻 <> 0 Then Exit Sub
    見張りの時刻 = Date + (Timer + 0.25) / 86400
    Application.OnTime 見張りの時刻, "'" & ThisWorkbook.Name & "'!HTMLフォームの常駐を見張る"
End Sub

' 常駐の窓が終わった: 答えのファイルを消し、閉じたらのマクロを呼ぶ（決定なら結果の Dictionary、ほかは Nothing）
Private Sub 常駐を終える(ByVal 鍵 As String, ByVal 受け取り As String)
    Dim 項 As Object, 結果 As Object, 先 As String, 結末 As String

    Set 項 = 常駐(鍵)
    常駐.Remove 鍵
    答えの置き場 = 項("置き場")
    答えを片付ける
    If Len(受け取り) > 0 Then Set 結果 = 受け取りを分ける(受け取り)
    結末 = HTMLフォームの結末
    先 = 項("閉じたら")
    If Len(先) > 0 Then
        On Error Resume Next
        Application.Run 先, 結果
        On Error GoTo 0
    End If
    HTMLフォームの結末 = 結末
    If 項("試し") Then 試しに書く "Result", 結末
End Sub

' 題で Edge の窓だけを探す（同じ題の UserForm やほかのアプリの窓を取り違えない。12/18 実機で「Excelコンボ」がぶつかった）
Private Function Edgeの窓(ByVal 題 As String) As LongPtr
    Dim 類 As String
    類 = "Chrome_WidgetWin_1"
    Edgeの窓 = FindWindowW(StrPtr(類), StrPtr(題))
End Function

' ダークモード環境でも題の帯（タイトルバー）を明るくする（Windows 11 は帯を明るい灰色・字を黒に）
Private Sub 明るい題の帯にする(ByVal 窓 As LongPtr)
    Dim 値 As Long
    If 窓 = 0 Then Exit Sub
    On Error Resume Next
    値 = 0
    DwmSetWindowAttribute 窓, 20, 値, 4      ' DWMWA_USE_IMMERSIVE_DARK_MODE（0 = ライト）
    値 = &HF0F0F0
    DwmSetWindowAttribute 窓, 35, 値, 4      ' DWMWA_CAPTION_COLOR（明るい灰色）
    値 = &H0
    DwmSetWindowAttribute 窓, 36, 値, 4      ' DWMWA_TEXT_COLOR（黒）
    On Error GoTo 0
End Sub

' フォーム専用の Edge 置き場（ライト固定）。普段の Edge 設定を変えずに題の帯を明るくする
Private Function 明るい置き場() As String
    Dim 作り手 As Object, 根 As String, 中 As String, 設定 As String, 書類 As Object
    Set 作り手 = CreateObject("Scripting.FileSystemObject")
    根 = Environ$("LOCALAPPDATA")
    If Len(根) = 0 Then 根 = Environ$("TEMP")
    根 = 作り手.BuildPath(根, "HtmlFormEdge")
    中 = 作り手.BuildPath(根, "Default")
    設定 = 作り手.BuildPath(中, "Preferences")
    On Error Resume Next
    If Not 作り手.FolderExists(根) Then 作り手.CreateFolder 根
    If Not 作り手.FolderExists(中) Then 作り手.CreateFolder 中
    If Not 作り手.FileExists(設定) Then
        Set 書類 = 作り手.CreateTextFile(設定, True, False)
        書類.Write "{""browser"":{""theme"":{""color_scheme"":1,""color_scheme2"":1}},""profile"":{""exit_type"":""Normal""}}"
        書類.Close
    End If
    On Error GoTo 0
    明るい置き場 = 根
End Function

Private Function 辞書を組に(ByVal 渡すもの As Object) As Variant
    Dim 組 As Variant, 鍵 As Variant, i As Long

    辞書を組に = Array()
    If 渡すもの Is Nothing Then Exit Function
    If 渡すもの.Count = 0 Then Exit Function
    ReDim 組(0 To 渡すもの.Count * 2 - 1)
    For Each 鍵 In 渡すもの.Keys
        組(i) = CStr(鍵)
        If IsObject(渡すもの(鍵)) Then Set 組(i + 1) = 渡すもの(鍵) Else 組(i + 1) = 渡すもの(鍵)
        i = i + 2
    Next 鍵
    辞書を組に = 組
End Function

Private Function 窓で受け取る(ByVal HTMLのパス As String, ByVal 組 As Variant, ByVal 試し As String) As Object
    Dim 題 As String, 目印 As String, 受け取り As String, 待つ秒 As Double
    Dim 誤りの番号 As Long, 誤りの源 As String, 誤りの文 As String

    If Not 窓を開く(HTMLのパス, 組, 試し, 目印, 題) Then Exit Function
    待つ秒 = 入力を待つ秒
    If Len(試し) > 0 Then 待つ秒 = 試しを待つ秒
    使用中 = True
    On Error GoTo 失敗
    受け取り = 結果を待つ("HTMLFORM:" & 目印 & ":", 題, 待つ秒)
    使用中 = False
    答えを片付ける
    SetForegroundWindow Application.hWnd
    If 受け取り <> "" Then Set 窓で受け取る = 受け取りを分ける(受け取り)
    Exit Function

失敗:
    使用中 = False
    誤りの番号 = Err.Number: 誤りの源 = Err.Source: 誤りの文 = Err.Description
    答えを片付ける
    Err.Raise 誤りの番号, 誤りの源, 誤りの文
End Function

' 窓を開く（開けなければ False で、理由は結末に）。目印と題を返し、応答マクロと答えの置き場を決める
Private Function 窓を開く(ByVal HTMLのパス As String, ByVal 組 As Variant, ByVal 試し As String, _
                        ByRef 目印 As String, ByRef 題 As String) As Boolean
    Dim アドレス As String, edge As String, 既に As LongPtr, i As Long
    Dim 試しの口 As String, 試しの置き場 As String, 起こし方 As String

    HTMLフォームの結末 = ""
    If (UBound(組) - LBound(組) + 1) Mod 2 <> 0 Then
        Err.Raise 5, "HTMLフォーム", "渡すものは「名前, 値」の組で並べてください。"
    End If
    If Not CreateObject("Scripting.FileSystemObject").FileExists(HTMLのパス) Then
        Err.Raise 53, "HTMLフォーム", "HTML が見つかりません: " & HTMLのパス
    End If
    題 = HTMLの題(HTMLのパス)
    If 題 = "" Then Err.Raise 5, "HTMLフォーム", "HTML に <title> がありません: " & HTMLのパス

    ' 同じフォームが開いたままなら、それを前に出して終わる
    既に = Edgeの窓(題)
    If 使用中 Or 既に <> 0 Then
        If 既に <> 0 Then SetForegroundWindow 既に
        HTMLフォームの結末 = "既に開いています"
        Exit Function
    End If

    edge = Edgeの場所()
    If edge = "" Then
        HTMLフォームの結末 = "Edge が見つかりません"
        Exit Function
    End If

    Randomize
    目印 = Format$(Now, "hhnnss") & Format$(Int(Rnd * 1000000), "000000")
    アドレス = ファイルのURL(HTMLのパス) & "#nonce=" & 目印
    応答マクロ = ""
    開くときのIME = ""
    For i = LBound(組) To UBound(組) - 1 Step 2
        If CStr(組(i)) = "__応答" Then
            応答マクロ = CStr(組(i + 1))
        ElseIf CStr(組(i)) = "__ime" Then
            開くときのIME = CStr(組(i + 1))
        Else
            アドレス = アドレス & "&" & 符号化(CStr(組(i))) & "=" & 符号化(値の文字(組(i + 1)))
        End If
    Next i
    With CreateObject("Scripting.FileSystemObject")
        答えの置き場 = .BuildPath(.GetParentFolderName(.GetAbsolutePathName(HTMLのパス)), "_htmlform_" & 目印 & ".js")
    End With
    起こし方 = """" & edge & """"
    If Len(試し) > 0 Then
        アドレス = アドレス & "&__test=" & 符号化(試し)
        ' 道具は Edge を別の置き場とこの口で開かせ、口（CDP）から Ctrl+Enter を送る（人がキーで決定するのと同じ通り道）
        試しの口 = 試しの値("Port")
        試しの置き場 = 試しの値("Profile")
        If Len(試しの口) > 0 And Len(試しの置き場) > 0 Then
            起こし方 = 起こし方 & " --user-data-dir=""" & 試しの置き場 & """ --remote-debugging-port=" & 試しの口 _
                & " --no-first-run --no-default-browser-check"
        End If
    Else
        ' 普段の Edge がダーク設定でも、フォームの窓だけ明るい題の帯（ライト）で開く
        起こし方 = 起こし方 & " --user-data-dir=""" & 明るい置き場() & """ --no-first-run --no-default-browser-check"
    End If

    Shell 起こし方 & " --app=""" & アドレス & """", vbNormalFocus
    窓を開く = True
End Function

' 開いたままの頼み（ASK:番号 の後に「名前<TAB>値」。__ask が頼みの名）を応答のマクロに渡し、答えをファイルに書く
Private Sub 頼みに答える(ByVal 本文 As String)
    Dim 行() As String, 値 As Object, 答え As Object, i As Long, 区切り位置 As Long, 頼み As String, 困り As String

    行 = Split(Replace(本文, vbCr, ""), vbLf)
    Set 値 = CreateObject("Scripting.Dictionary")
    値.CompareMode = vbTextCompare
    For i = 1 To UBound(行)
        区切り位置 = InStr(行(i), vbTab)
        If 区切り位置 > 0 Then 値(Left$(行(i), 区切り位置 - 1)) = Replace(Mid$(行(i), 区切り位置 + 1), 区切り(), vbLf)
    Next i
    If 値.Exists("__ask") Then
        頼み = 値("__ask")
        値.Remove "__ask"
    End If

    If Len(応答マクロ) = 0 Then
        困り = "応答のマクロが渡されていません（HTMLフォームを開く に ""__応答"", ""マクロ名"" を足す）。"
    Else
        On Error Resume Next
        Set 答え = Application.Run(応答マクロ, 頼み, 値)
        If Err.Number <> 0 Then 困り = "Excel の側で止まりました（" & Err.Description & "）。"
        On Error GoTo 0
    End If
    If 答え Is Nothing Then Set 答え = CreateObject("Scripting.Dictionary")
    If 答え.Exists("__ime") Then   ' 日本語入力は窓の中では切り替えられないので、ここで窓に頼む
        IMEを合わせる 頼みの窓, CStr(答え("__ime"))
        答え.Remove "__ime"
    End If
    If Len(困り) > 0 Then 答え("__error") = 困り
    答えを書く 行(0), 答え
End Sub

' 答えを htmlFormAnswer("番号", {...}); の 1 行にして置く（英数字だけにして書く。書きかけを読まれないように、別名で書いてから入れ替える）
Private Sub 答えを書く(ByVal 番号 As String, ByVal 答え As Object)
    Dim 文 As String, 鍵 As Variant, 仮 As String, 番 As Integer

    For Each 鍵 In 答え.Keys
        文 = 文 & "," & JSの文字(CStr(鍵)) & ":" & JSの文字(値の文字(答え(鍵)))
    Next 鍵
    文 = "htmlFormAnswer(" & JSの文字(番号) & ", {" & Mid$(文, 2) & "});"
    仮 = 答えの置き場 & ".tmp"
    番 = FreeFile
    Open 仮 For Output As #番
    Print #番, 文
    Close #番
    On Error Resume Next
    Kill 答えの置き場
    On Error GoTo 0
    Name 仮 As 答えの置き場
End Sub

Private Sub 答えを片付ける()
    If Len(答えの置き場) = 0 Then Exit Sub
    On Error Resume Next
    Kill 答えの置き場
    Kill 答えの置き場 & ".tmp"
    On Error GoTo 0
End Sub

' JavaScript の文字列（英数字以外は \u の形にする）
Private Function JSの文字(ByVal 元 As String) As String
    Dim i As Long, 字 As Long, 出 As String

    For i = 1 To Len(元)
        字 = AscW(Mid$(元, i, 1)) And &HFFFF&
        Select Case 字
            Case 34
                出 = 出 & "\"""
            Case 92
                出 = 出 & "\\"
            Case 32 To 126
                出 = 出 & ChrW$(字)
            Case Else
                出 = 出 & "\u" & Right$("000" & Hex$(字), 4)
        End Select
    Next i
    JSの文字 = """" & 出 & """"
End Function

' 目印の付いた文字がクリップボードに来るまで待つ。来なければ空を返し、理由を結末に入れる
Private Function 結果を待つ(ByVal 頭 As String, ByVal 題 As String, ByVal 待つ秒 As Double) As String
    Dim 始め As Double, 窓 As LongPtr, 前の番号 As Long, 番号 As Long
    Dim 中身 As String, 読めた As Boolean, 消えて As Long, 窓の時 As Double, IME回 As Long

    始め = Timer
    前の番号 = GetClipboardSequenceNumber()
    Do
        Sleep 100
        DoEvents

        ' クリップボードが書き換わったときだけ開いて読む（窓の書き込みとぶつからないように）
        番号 = GetClipboardSequenceNumber()
        If 番号 <> 前の番号 Then
            中身 = クリップボードの文字(読めた)
            If 読めた Then
                前の番号 = 番号
                If Left$(中身, Len(頭)) = 頭 Then
                    クリップボードを空にする
                    If Mid$(中身, Len(頭) + 1, 4) = "ASK:" Then
                        ' 開いたままの頼み。答えて、待ち続ける（待つ時間は数え直す）
                        頼みの窓 = 窓
                        頼みに答える Mid$(中身, Len(頭) + 5)
                        前の番号 = GetClipboardSequenceNumber()
                        始め = Timer
                    Else
                        結果を待つ = Mid$(中身, Len(頭) + 1)
                        Exit Function
                    End If
                End If
            End If
        End If

        If 窓 = 0 Then
            窓 = Edgeの窓(題)
            If 窓 <> 0 Then
                窓の時 = Timer
                明るい題の帯にする 窓
                SetForegroundWindow 窓
            ElseIf 経過秒(始め) > 窓を待つ秒 Then
                HTMLフォームの結末 = "窓が開きませんでした"
                Exit Function
            End If
        ElseIf IsWindow(窓) = 0 Then
            ' 閉じた直後に書き込みが届くことがあるので、1 秒ほど待ってから諦める
            消えて = 消えて + 1
            If 消えて > 10 Then
                HTMLフォームの結末 = "閉じました"
                Exit Function
            End If
        ElseIf Len(開くときのIME) > 0 Then
            If IMEの時か(窓の時, IME回) Then IMEを合わせる 窓, 開くときのIME
        End If

        If 経過秒(始め) > 待つ秒 Then
            If 窓 <> 0 Then
                If IsWindow(窓) <> 0 Then PostMessageW 窓, WM_CLOSE, 0, 0
            End If
            HTMLフォームの結末 = "時間切れ"
            Exit Function
        End If
    Loop
End Function

' 先頭の行が OK・CANCEL・ERROR（試しで入力の確かめに止まった）。OK のあとに「name<TAB>値」が並ぶ
Private Function 受け取りを分ける(ByVal 受け取り As String) As Object
    Dim 行() As String, 対 As Object, i As Long, 区切り位置 As Long

    行 = Split(Replace(受け取り, vbCr, ""), vbLf)
    Select Case 行(0)
        Case "OK"
        Case "ERROR"
            HTMLフォームの結末 = "入力の確かめで止まりました"
            For i = 1 To UBound(行)
                If Left$(行(i), 8) = "message" & vbTab Then
                    HTMLフォームの結末 = HTMLフォームの結末 & "（" & Replace(Mid$(行(i), 9), 区切り(), " ") & "）"
                End If
            Next i
            Exit Function
        Case Else
            HTMLフォームの結末 = "キャンセル"
            Exit Function
    End Select

    Set 対 = CreateObject("Scripting.Dictionary")
    対.CompareMode = vbTextCompare
    For i = 1 To UBound(行)
        区切り位置 = InStr(行(i), vbTab)
        If 区切り位置 > 0 Then 対(Left$(行(i), 区切り位置 - 1)) = Replace(Mid$(行(i), 区切り位置 + 1), 区切り(), vbLf)
    Next i
    HTMLフォームの結末 = "決定"
    Set 受け取りを分ける = 対
End Function

' 受け取った文字をセルに書く。種類は "日付"・"日時"・"時刻"・"数"・"割合"・"文字"（"" は Excel に任せる）。空なら中身を消す
Public Sub HTMLフォームの値を書く(ByVal セル As Range, ByVal 値 As String, Optional ByVal 種類 As String = "文字")
    If Len(値) = 0 Then
        セル.ClearContents
        Exit Sub
    End If
    Select Case 種類
        Case "日付", "日時"
            If セル.NumberFormat = "General" Then セル.NumberFormat = IIf(種類 = "日付", "yyyy/m/d", "yyyy/m/d h:mm")
            セル.Value = CDate(Replace(値, "T", " "))
        Case "時刻"
            If セル.NumberFormat = "General" Then セル.NumberFormat = "h:mm"
            セル.Value = TimeValue(値)
        Case "数"
            セル.Value = CDbl(値)
        Case "割合"
            ' 画面では 8（%）と入れ、セルには 0.08 を書く
            If セル.NumberFormat = "General" Then セル.NumberFormat = "0%"
            セル.Value = CDbl(値) / 100
        Case "文字"
            ' 「=」で始まる入力や 001 が式・数にならないように、文字列の書式にしてから書く
            セル.NumberFormat = "@"
            セル.Value = 値
            If InStr(値, vbLf) > 0 Then セル.WrapText = True
        Case Else
            セル.Value = 値
    End Select
End Sub

' 入力規則（リスト）の選択肢を今の中身で取る。select の「名前_list」に渡す
Public Function 入力規則の選択肢(ByVal セル As Range) As Variant
    Dim 規則の種類 As Long, 式 As String, 先 As Variant

    入力規則の選択肢 = Array()
    規則の種類 = -1
    On Error Resume Next
    規則の種類 = セル.Validation.Type
    式 = セル.Validation.Formula1
    On Error GoTo 0
    If 規則の種類 <> 3 Or Len(式) = 0 Then Exit Function    ' 3 = xlValidateList

    If Left$(式, 1) = "=" Then
        On Error Resume Next
        Set 先 = セル.Worksheet.Evaluate(Mid$(式, 2))
        On Error GoTo 0
        If IsObject(先) Then
            If Not 先 Is Nothing Then Set 入力規則の選択肢 = 先
        End If
    Else
        入力規則の選択肢 = Split(式, ",")
    End If
End Function

Private Function 値の文字(ByVal 値 As Variant) As String
    Dim 並び As String, 一つ As String, セル As Range, 要素 As Variant

    If IsObject(値) Then
        If TypeOf 値 Is Range Then
            If 値.Cells.CountLarge = 1 Then
                値の文字 = 一つの値(値.Value)
                Exit Function
            End If
            For Each セル In 値.Cells
                一つ = 一つの値(セル.Value)
                If Len(一つ) > 0 Then 並び = 並び & 区切り() & 一つ
            Next セル
        Else
            For Each 要素 In 値
                一つ = 一つの値(要素)
                If Len(一つ) > 0 Then 並び = 並び & 区切り() & 一つ
            Next 要素
        End If
        値の文字 = Mid$(並び, 2)
    ElseIf IsArray(値) Then
        For Each 要素 In 値
            一つ = 一つの値(要素)
            If Len(一つ) > 0 Then 並び = 並び & 区切り() & 一つ
        Next 要素
        値の文字 = Mid$(並び, 2)
    Else
        値の文字 = 一つの値(値)
    End If
End Function

Private Function 一つの値(ByVal 値 As Variant) As String
    If IsError(値) Then Exit Function
    If IsNull(値) Or IsEmpty(値) Then Exit Function
    Select Case VarType(値)
        Case vbDate
            If 値 = Int(値) Then
                一つの値 = Format$(値, "yyyy-mm-dd")
            Else
                一つの値 = Format$(値, "yyyy-mm-dd") & "T" & Format$(値, "hh:nn")
            End If
        Case vbBoolean
            一つの値 = IIf(値, "1", "0")
        Case Else
            一つの値 = CStr(値)
    End Select
End Function

Private Function HTMLの題(ByVal ファイル As String) As String
    Dim 全文 As String, 始 As Long, 終 As Long

    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .LoadFromFile ファイル
        全文 = .ReadText
        .Close
    End With
    始 = InStr(1, 全文, "<title>", vbTextCompare)
    If 始 = 0 Then Exit Function
    終 = InStr(始 + 7, 全文, "</title>", vbTextCompare)
    If 終 = 0 Then Exit Function
    全文 = Trim$(Mid$(全文, 始 + 7, 終 - 始 - 7))
    HTMLの題 = Replace(Replace(Replace(全文, "&lt;", "<"), "&gt;", ">"), "&amp;", "&")
End Function

' 日本語や空白・# を含むパスも、Edge に渡せる file:/// の形にする
Private Function ファイルのURL(ByVal ファイル As String) As String
    Dim 部分() As String, 頭 As String, i As Long

    ファイル = CreateObject("Scripting.FileSystemObject").GetAbsolutePathName(ファイル)
    If Left$(ファイル, 2) = "\\" Then
        頭 = "file://"
        部分 = Split(Mid$(ファイル, 3), "\")
    Else
        頭 = "file:///"
        部分 = Split(ファイル, "\")
    End If
    For i = 1 To UBound(部分)
        部分(i) = 符号化(部分(i))
    Next i
    ファイルのURL = 頭 & Join(部分, "/")
End Function

' UTF-8 のパーセント符号化（英数字と - _ . ~ だけそのまま）
Private Function 符号化(ByVal 元 As String) As String
    Dim 符号() As Byte, i As Long, 出() As String

    If Len(元) = 0 Then Exit Function
    With CreateObject("ADODB.Stream")
        .Type = 2
        .Charset = "utf-8"
        .Open
        .WriteText 元
        .Position = 0
        .Type = 1
        .Position = 3
        符号 = .Read
        .Close
    End With
    ReDim 出(LBound(符号) To UBound(符号))
    For i = LBound(符号) To UBound(符号)
        Select Case 符号(i)
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
                出(i) = Chr$(符号(i))
            Case Else
                出(i) = "%" & Right$("0" & Hex$(符号(i)), 2)
        End Select
    Next i
    符号化 = Join(出, "")
End Function

Private Function Edgeの場所() As String
    Dim 場所 As Variant

    On Error Resume Next
    場所 = CreateObject("WScript.Shell").RegRead("HKLM\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe\")
    If Len(場所) = 0 Then 場所 = CreateObject("WScript.Shell").RegRead("HKCU\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe\")
    On Error GoTo 0
    If Len(場所) = 0 Then
        場所 = Environ$("ProgramFiles(x86)") & "\Microsoft\Edge\Application\msedge.exe"
        If Not CreateObject("Scripting.FileSystemObject").FileExists(場所) Then 場所 = ""
    End If
    Edgeの場所 = 場所
End Function

Private Function クリップボードの文字(ByRef 読めた As Boolean) As String
    Dim 札 As LongPtr, 先頭 As LongPtr, 長さ As Long, 中身 As String

    読めた = False
    If OpenClipboard(0) = 0 Then Exit Function
    読めた = True
    札 = GetClipboardData(CF_UNICODETEXT)
    If 札 <> 0 Then
        先頭 = GlobalLock(札)
        If 先頭 <> 0 Then
            長さ = lstrlenW(先頭)
            If 長さ > 0 Then
                中身 = String$(長さ, vbNullChar)
                CopyMemory StrPtr(中身), 先頭, 長さ * 2
            End If
            GlobalUnlock 札
        End If
    End If
    CloseClipboard
    クリップボードの文字 = 中身
End Function

Private Sub クリップボードを空にする()
    Dim i As Long
    For i = 1 To 10
        If OpenClipboard(0) <> 0 Then
            EmptyClipboard
            CloseClipboard
            Exit Sub
        End If
        Sleep 20
    Next i
End Sub

' html-form-test との受け渡し（%TEMP%\htmlform_test の 名前.txt。道具がその所を作っているときだけ試し）
Private Function 試しの所() As String
    試しの所 = Environ$("TEMP") & "\htmlform_test"
End Function

Private Function 試しの値(ByVal 名前 As String, Optional ByVal 消す As Boolean) As String
    Dim 先 As String, 番 As Integer, 行 As String

    On Error GoTo 無い
    先 = 試しの所() & "\" & 名前 & ".txt"
    If Len(Dir(先)) = 0 Then Exit Function
    番 = FreeFile
    Open 先 For Input As #番
    If Not EOF(番) Then Line Input #番, 行
    Close #番
    試しの値 = Trim$(行)
    If 消す Then Kill 先
無い:
End Function

' 試しの頼み（Fill）を 1 回読んで消す。試しの最中（道具が口を渡している間）に、決定で開いた子の窓には Fill が無いので、
' キャンセルで閉じる頼みを付ける（誰も閉じない子の窓を、マクロが待ち続けるのを防ぐ）。子の窓は結末（Result）を書かない
Private Function 試しの頼み(ByRef 子 As Boolean) As String
    試しの頼み = 試しの値("Fill", True)
    子 = False
    If Len(試しの頼み) = 0 And Len(試しの値("Port")) > 0 Then
        試しの頼み = "__action=cancel"
        子 = True
    End If
End Function

Private Sub 試しに書く(ByVal 名前 As String, ByVal 値 As String)
    Dim 番 As Integer

    On Error GoTo 書けない
    If Len(Dir(試しの所(), vbDirectory)) = 0 Then Exit Sub
    番 = FreeFile
    Open 試しの所() & "\" & 名前 & ".txt" For Output As #番
    Print #番, 値
    Close #番
書けない:
End Sub

' 窓の日本語入力を合わせる（元の IMEMode）。Edge の HTML には IME を切り替える手が無いので、窓の IME に頼む
' 形: on・off・hiragana・katakana・katakanahalf・alphafull（応えない窓には 0.2 秒で見切る）
Private Sub IMEを合わせる(ByVal 窓 As LongPtr, ByVal 形 As String)
    Dim 入力 As LongPtr, 戻り As LongPtr, 開く As Long, 変換 As Long

    If 窓 = 0 Or Len(形) = 0 Then Exit Sub
    入力 = ImmGetDefaultIMEWnd(窓)
    If 入力 = 0 Then Exit Sub
    開く = 1
    Select Case LCase$(形)
        Case "off": 開く = 0
        Case "hiragana": 変換 = 9
        Case "katakana": 変換 = 11
        Case "katakanahalf": 変換 = 3
        Case "alphafull": 変換 = 8
    End Select
    SendMessageTimeoutW 入力, WM_IME_CONTROL, 6, 開く, 2, 200, 戻り          ' IMC_SETOPENSTATUS
    If 変換 <> 0 Then SendMessageTimeoutW 入力, WM_IME_CONTROL, 2, 変換, 2, 200, 戻り   ' IMC_SETCONVERSIONMODE
End Sub

' 開いたばかりの窓に IME を合わせる時か（窓が見つかって 0.3・1・2 秒の 3 回。ページが読み込まれて欄に入るまでに戻されないように）
Private Function IMEの時か(ByVal 窓の時 As Double, ByRef 回 As Long) As Boolean
    If 回 >= 3 Then Exit Function
    If 経過秒(窓の時) < Choose(回 + 1, 0.3, 1, 2) Then Exit Function
    回 = 回 + 1
    IMEの時か = True
End Function

Private Function 経過秒(ByVal 始め As Double) As Double
    経過秒 = Timer - 始め
    If 経過秒 < 0 Then 経過秒 = 経過秒 + 86400   ' 夜中の 0 時をまたいだとき
End Function

Private Function 区切り() As String
    区切り = Chr$(31)
End Function
'''


# ---------------------------------------------------------------- HTML の部品
_STYLE = '''<style>
  * { box-sizing: border-box; }
  body { margin: 0; padding: 12px 22px; font: 14px/1.4 "Yu Gothic UI", "Meiryo", sans-serif; background: #f8fafc; color: #1e293b; }
  h1 { font-size: 17px; margin: 0 0 4px; }
  label { display: block; font-weight: 700; font-size: 13px; margin: 7px 0 2px; }
  label.check { display: flex; align-items: center; gap: 6px; margin-top: 10px; }
  .req { color: #b91c1c; }
  input, select, textarea { width: 100%; font: inherit; padding: 5px 9px; border: 1px solid #cbd5e1; border-radius: 6px; background: #fff; }
  input[type="checkbox"], input[type="radio"] { width: auto; }
  textarea { height: 64px; resize: vertical; }
  :focus { outline: 2px solid #2563eb; outline-offset: 0; }
  .buttons { display: flex; gap: 10px; justify-content: flex-end; margin-top: 4px; }
  button { font: inherit; font-weight: 700; padding: 6px 20px; border-radius: 6px; border: 1px solid #cbd5e1; background: #fff; cursor: pointer; }
  button[type="submit"] { background: #2563eb; border-color: #2563eb; color: #fff; }
  .hint { font-size: 12px; color: #64748b; text-align: right; margin-top: 6px; }
  [data-message] { color: #b91c1c; font-size: 13px; min-height: 20px; margin-top: 2px; }
  .cols { display: grid; grid-template-columns: 1fr 1fr; column-gap: 18px; }
  .cols .wide { grid-column: 1 / -1; }
</style>'''

_BUTTONS = '''  <div data-message></div>
  <div class="buttons">
    <button type="button" data-cancel>キャンセル</button>
    <button type="submit">決定</button>
  </div>
  <div class="hint">Enter で次の欄 ／ Ctrl+Enter で決定 ／ Esc でキャンセル</div>'''

# 表から作る画面: 「登録して続ける」は窓を閉じずに 1 行書いて画面を空にする（Excel の応答のマクロが書く）
_ENTRY_BUTTONS = _BUTTONS.replace('    <button type="submit">決定</button>',
                                  '    <button type="button" data-ask="登録" data-check>登録して続ける</button>\n'
                                  '    <button type="submit">決定</button>')

PART_SCRIPT = r'''<script>
/* ===== HTMLフォームの部品（Excel の HtmlForm モジュールと対で使う。ここから下は触らない） =====
   ・欄は <form> の中に置き、name を付ける（その name で Excel に返る。チェックは 1 / 0）
   ・<button type="submit"> が決定、data-cancel を付けたボタンがキャンセル
   ・Excel から「名前_list」で渡された値は、同じ name の select（か input の datalist）の選択肢になる
   ・入力の確かめは required・min などの HTML の仕組みで。足りなければ window.htmlFormCheck を
     定義し、困る所があれば文言を返す（空を返せば送る）
   ・Excel から開かずに HTML を直接開くと見本の表示になり、決定しても何も送らない
   ・Excel マネージャーの html-form-test は __test で値を渡し、試しの Edge の口から Ctrl+Enter を送る。
     そのときは決定の前に入力を確かめ、だめなら理由を Excel に返す（人のキーと同じ通り道で試す）
   ・data-ask="頼み" のボタンは、窓を閉じずに Excel に頼む（入力を添えて送り、答えで欄が埋まる・知らせが出る）。
     data-check を付けると送る前に入力を確かめる。自分の script からは window.htmlFormAsk(頼み, {名前: 値})。
     答えを受けたときに何かしたければ window.htmlFormOnAnswer = 答え => { ... }
   ・欄に data-on="change:頼み blur:頼み" を付けると、その時（値が決まった・欄を離れた・dblclick など）に開いたまま頼む
     （元のフォームの Change・Exit などのイベント）。頼んでいる間の次の頼みや決定は、済んでから送る
   ・Excel から "__focus" で欄の名前を渡すと、開いたときにその欄に入る（元の SetFocus）。"__sel" の欄の "__selstart" から
     "__sellength" 字を選ぶ（元の SelStart・SelLength。開いたままの頼みの答えでも同じ）
   ・欄に data-keys="keydown:頼み:40,38,13:stop" を付けると、そのキーのときだけ開いたまま頼む（元の KeyDown・KeyUp・KeyPress。
     __key にキーの番号、__shift に Shift 1・Ctrl 2・Alt 4 の和。stop は元の KeyCode = 0＝ふだんのキーの働きを止める。
     Ctrl+Enter は決定のために取っておく）
   ・"名前.Caption"・".Enabled"・".Visible"・".Locked"（1 / 0）・".BackColor"・".ForeColor"（Excel の色の数）・
     ".Font.Bold"・".Font.Italic"（1 / 0）・".Font.Size"（pt）・".Font.Name" を渡す・答えると、
     data-ctl="名前" の物に当たる（元のコントロールの性質）。欄に値を入れたときは
     その欄に htmlform:put を起こす（画面の script が受けるため。change は起こさない）
   ・この script は Excel マネージャーの html-form-module <この HTML> で新しい版に入れ替えられる（版: 2026-12-18n） */
(() => {
  const SEP = '\u001f';
  const params = new URLSearchParams(location.hash.slice(1));
  const nonce = params.get('nonce');
  const test = nonce ? params.get('__test') : null;
  const form = document.querySelector('form');
  const message = document.querySelector('[data-message]');
  const say = text => { if (message) message.textContent = text; else alert(text); };
  const named = name => [...form.querySelectorAll('[name]')].filter(el => el.name === name);

  function put(name, value) {
    const els = named(name);
    for (const el of els) {
      if (el.type === 'checkbox') el.checked = value === '1' || value === 'true';
      else if (el.type === 'radio') el.checked = el.value === value;
      else el.value = value;
      el.dispatchEvent(new Event('htmlform:put'));   // 画面の script が受けたいときに（change は起こさない）
    }
    return els;
  }

  function setList(name, value) {
    // 列のある一覧（元の ColumnCount）は、列を Tab でつないだ 1 行。値は 1 列目、見せるのは列を並べた字
    const options = () => String(value).split(SEP).filter(Boolean).map(v => {
      const cols = v.split('\t');
      return new Option(cols.join('\u3000'), cols[0]);
    });
    for (const el of named(name)) {
      if (el.tagName === 'SELECT') el.replaceChildren(...options());
      else if (el.list) el.list.replaceChildren(...options());
    }
  }

  // 欄の性質（元の Caption・Enabled・Visible・Locked・BackColor・ForeColor・Font.Bold・Font.Italic・Font.Size・Font.Name）:
  // "名前.性質" で渡す・答える。当てるのは data-ctl="名前" の物（元のコントロール 1 つ分の外側）。
  // 色は Excel の数（赤 + 緑×256 + 青×65536、システムの色は元に戻す）。字の大きさは元と同じ pt（画面の px は 4/3 倍）
  // スピンボタンの Min・Max・SmallChange（"名前.Min" で渡すと、隠し欄の範囲が替わる）
  const PROPS = ['Caption', 'Enabled', 'Visible', 'Locked', 'BackColor', 'ForeColor', 'Font.Bold', 'Font.Italic', 'Font.Size', 'Font.Name',
                 'Min', 'Max', 'SmallChange', 'Left', 'Top', 'Width', 'Height', 'PasswordChar', 'Tabs'];
  const propOf = key => PROPS.find(p => key.length > p.length + 1 && key.endsWith('.' + p));
  const isProp = key => !!propOf(key);
  const color = v => {
    const n = Number(v);
    if (!Number.isFinite(n) || n < 0 || n > 0xFFFFFF) return '';
    return '#' + [n & 255, (n >> 8) & 255, (n >> 16) & 255].map(x => x.toString(16).padStart(2, '0')).join('');
  };
  // 窓そのものの大きさ（元の Me.Height・Me.Width = …）: "_form.Height"。元のフォームの外寸（pt）に対する差だけ、中の大きさを替える
  function resizeForm(p, v) {
    const n = Number(v), b = document.body, uf = document.querySelector('.uf');
    if (!uf || !Number.isFinite(n)) return;
    const ax = p === 'Height' ? 'height' : 'width', base = ax + 'Base';
    if (!b.dataset[base]) b.dataset[base] = String(+b.dataset[ax] || 0);
    const size = Math.max(60, Math.round(+b.dataset[base] + (n - (+b.dataset['form' + p] || n)) * 4 / 3));
    b.dataset[ax] = String(size);
    uf.style[ax] = size + 'px';
    frame();
  }
  function prop(key, value) {
    const p = propOf(key), name = key.slice(0, key.length - p.length - 1), v = String(value).split(SEP).join('\n');
    if (name === '_form') { resizeForm(p, v); return; }
    for (const box of document.querySelectorAll('[data-ctl]')) {
      if (box.dataset.ctl !== name) continue;
      const inner = box.matches('input, select, textarea, button') ? box : box.querySelector('input, select, textarea, button');
      if (p === 'Caption') {
        const cap = box.querySelector(':scope > .cap');
        if (cap) cap.textContent = v;
        else if (inner && inner !== box) { for (const t of [...box.childNodes]) if (t.nodeType === 3) t.remove(); box.append(v); }
        else if (!box.matches('input, select, textarea')) box.textContent = v;
      } else if (p === 'Enabled') { if (inner) inner.disabled = v !== '1'; }
      else if (p === 'Visible') box.style.display = v === '1' ? '' : 'none';
      else if (p === 'Locked') { if (inner) inner.readOnly = v === '1'; }
      else if (p === 'BackColor') box.style.backgroundColor = color(v);
      else if (p === 'ForeColor') box.style.color = color(v);
      else if (p === 'Font.Bold') box.style.fontWeight = v === '1' ? '700' : '400';
      else if (p === 'Font.Italic') box.style.fontStyle = v === '1' ? 'italic' : 'normal';
      else if (p === 'Font.Size') { const n = Number(v); if (n > 0) box.style.fontSize = Math.round(n * 4 / 3) + 'px'; }
      else if (p === 'Font.Name') box.style.fontFamily = v ? '"' + v.replace(/"/g, '') + '", sans-serif' : '';
      else if (p === 'Left' || p === 'Top' || p === 'Width' || p === 'Height') {    // 位置・大きさは元と同じ pt（画面の px は 4/3 倍）
        const n = Number(v);
        if (Number.isFinite(n)) box.style[p.toLowerCase()] = Math.round(n * 4 / 3) + 'px';
      }
      else if (p === 'PasswordChar') { if (inner && inner.tagName === 'INPUT') inner.type = v ? 'password' : 'text'; }
      else if (p === 'Tabs') {     // タブの見出し（元の Tabs.Add・Tabs(i).Caption）。TabStrip は数も替わる
        const bar = box.querySelector(':scope > .tabs');
        if (!bar) continue;
        const caps = v === '' ? [] : v.split('\n');
        const btns = [...bar.querySelectorAll('button')];
        if (box.classList.contains('ts')) {
          while (btns.length > caps.length) btns.pop().remove();
          while (btns.length < caps.length) {
            const b = document.createElement('button');
            b.type = 'button'; b.dataset.tab = String(btns.length); bar.append(b); btns.push(b);
          }
        }
        btns.forEach((b, j) => { if (j < caps.length) b.textContent = caps[j]; });
        box.dispatchEvent(new Event('htmlform:tabs'));
      }
      else if (p === 'Min' || p === 'Max' || p === 'SmallChange') {
        const h = box.querySelector('input[type="hidden"]');
        if (h) h.dataset[p === 'SmallChange' ? 'step' : p.toLowerCase()] = v;
      }
    }
  }

  // 選択肢を先に入れてから値を入れる（値の方が先だと select に入らない）
  for (const [key, value] of params) if (key.endsWith('_list')) setList(key.slice(0, -5), value);
  if (params.has('__title')) document.title = params.get('__title');   // 窓の題（元の UserForm_Initialize の Me.Caption = …）
  for (const [key, value] of params) {
    if (key === 'nonce' || key.startsWith('__') || key.endsWith('_list')) continue;
    if (isProp(key)) prop(key, value);
    else put(key, value);
  }

  // Excel マネージャーの試し（html-form-test）の値を入れる。合わない所は、押されたときに理由として返す
  let testProblem = '';
  if (test !== null) {
    for (const [k, v] of new URLSearchParams(test)) {
      if (k.startsWith('__')) continue;
      const els = put(k, v);
      if (!els.length) { testProblem = 'その名前の欄がありません: ' + k; break; }
      if (els.some(el => el.tagName === 'SELECT' && el.value !== v)) { testProblem = '選択肢にありません: ' + k + '=' + v; break; }
    }
  }

  function collect() {
    const out = [];
    for (const el of form.elements) {
      if (!el.name || el.disabled || ['button', 'submit', 'reset'].includes(el.type)) continue;
      if (el.type === 'checkbox') out.push([el.name, el.checked ? '1' : '0']);
      else if (el.type === 'radio') { if (el.checked) out.push([el.name, el.value]); }
      else out.push([el.name, el.value]);
    }
    return out;
  }

  // Excel へはクリップボードで渡す（押したときだけ書ける）。書けないまま止まることがある
  // （押されていないときの許可待ち・12/18 実機）ので、1.5 秒で見切って execCommand に替える
  let busy = false;
  window.htmlFormReady = false;
  async function toClipboard(status, pairs) {
    const lines = ['HTMLFORM:' + nonce + ':' + status];
    for (const [k, v] of pairs) lines.push(k + '\t' + String(v).replace(/\t/g, ' ').replace(/\r?\n/g, SEP));
    const text = lines.join('\n');
    try {
      const late = new Promise((_, reject) => setTimeout(() => reject(new Error('timeout')), 1500));
      await Promise.race([navigator.clipboard.writeText(text), late]);
      return true;
    } catch (e) {
      const box = document.createElement('textarea');
      box.value = text;
      document.body.appendChild(box);
      box.select();
      const copied = document.execCommand('copy');
      box.remove();
      return copied;
    }
  }

  // 決定・キャンセル: 書き終わるのを待ってから閉じる（すぐ閉じると書き込みが消える）
  async function deliver(status, pairs) {
    if (busy) return;
    busy = true;
    window.htmlFormReady = false;
    if (await toClipboard(status, pairs)) setTimeout(() => window.close(), 500);
    else { busy = false; window.htmlFormReady = true; say('Excel に渡せませんでした。もう一度押してください。'); }
  }

  // 開いたまま Excel に頼む（data-ask のボタン・window.htmlFormAsk）。頼みは押したときにクリップボードで送り、
  // 答えは Excel が同じフォルダに書く _htmlform_<目印>.js を読みに行く（押した後の 15 秒だけ。絶えず聞き続けはしない）
  const answers = {};
  let asked = 0;
  window.htmlFormAnswer = (id, data) => { answers[id] = data; };
  const loadAnswer = () => new Promise(done => {
    const s = document.createElement('script');
    s.src = '_htmlform_' + nonce + '.js?t=' + Date.now();
    s.onload = s.onerror = () => { s.remove(); done(); };
    document.head.appendChild(s);
  });

  // 選ぶ所（元の SelStart・SelLength）: name の欄の start 字目から length 字。start が無ければ今の位置から
  function select(name, start, length) {
    const el = name ? named(name)[0] : null;
    if (!el || typeof el.setSelectionRange !== 'function') return;
    const n = el.value.length;
    const s = Math.min(n, Math.max(0, start === undefined || start === null || start === '' ? el.selectionStart : +start || 0));
    const e = Math.min(n, s + Math.max(0, +(length || 0)));
    try { el.setSelectionRange(s, e); } catch (_) { return; }
    if (el.tagName === 'TEXTAREA') el.scrollTop = s >= n ? el.scrollHeight : (s === 0 ? 0 : el.scrollTop);
  }

  function apply(data) {
    if (data.__title !== undefined) document.title = String(data.__title);   // 窓の題（元の Me.Caption = …）
    for (const [k, v] of Object.entries(data)) if (k.endsWith('_list')) setList(k.slice(0, -5), v);
    if (data.__clear === '1') form.reset();
    for (const [k, v] of Object.entries(data)) {
      if (isProp(k)) prop(k, v);
      else if (!k.startsWith('__') && !k.endsWith('_list')) put(k, String(v).split(SEP).join('\n'));
    }
    say(data.__error || data.__message || '');
    const next = data.__focus ? named(data.__focus)[0] : (data.__clear === '1' ? form.querySelector('input, select, textarea') : null);
    next?.focus();
    if (data.__sel) select(data.__sel, data.__selstart, data.__sellength);
    if (typeof window.htmlFormOnAnswer === 'function') window.htmlFormOnAnswer(data);
  }

  // 入力の確かめ（required などと htmlFormCheck）。試しのときは理由を Excel に返す
  function checked() {
    if (test !== null) {
      const bad = form.querySelector(':invalid');
      if (bad) {
        const label = bad.labels && bad.labels.length ? bad.labels[0].textContent : bad.name;
        fail(label.replace('*', '').trim() + ': ' + bad.validationMessage);
        return false;
      }
    } else if (!form.reportValidity()) {
      return false;
    }
    if (typeof window.htmlFormCheck === 'function') {
      const problem = window.htmlFormCheck();
      if (problem) { fail(problem); return false; }
    }
    return true;
  }

  // 頼んでいる間に来た次の頼み（欄の Change の後に押したボタンなど）は、済むのを待ってから送る。
  // 同じ頼みの重ね押しは 1 回に（待つのは窓の中だけ・Excel には聞きに行かない）
  const waiting = new Set();
  let current = '';
  const idle = async () => { while (busy) await new Promise(r => setTimeout(r, 50)); };
  // 呼ぶ側は while (busy) で回す（空いていれば待たずにそのまま進む＝同じ時に 2 つが動き出さない）
  async function after(key) {
    if (key === current || waiting.has(key)) return false;
    waiting.add(key);
    try { await idle(); } finally { waiting.delete(key); }
    return true;
  }

  async function ask(name, extra, check) {
    while (busy) if (!await after(name)) return null;
    if (!nonce) { say('見本の表示です（Excel から開くと頼めます）。'); return null; }
    if (check && !checked()) return null;
    busy = true;
    current = name;
    window.htmlFormReady = false;
    let closing = false;
    try {
      const id = ++asked + '_' + Date.now();
      const more = Array.isArray(extra) ? extra : Object.entries(extra || {});
      if (!await toClipboard('ASK:' + id, [['__ask', name], ...collect(), ...more])) {
        say('Excel に渡せませんでした。もう一度押してください。');
        return null;
      }
      say('Excel に頼んでいます…');
      const end = Date.now() + 15000;
      while (!(id in answers) && Date.now() < end) {
        await new Promise(r => setTimeout(r, 150));
        await loadAnswer();
      }
      const data = answers[id];
      for (const k of Object.keys(answers)) delete answers[k];
      if (!data) { say('Excel から答えがありません（Excel が別の作業中か、マクロが止まっています）。'); return null; }
      window.htmlFormLastAnswer = Object.assign({ __ask: name }, data);
      apply(data);
      closing = data.__close === '1';
      return data;
    } finally {
      busy = false;
      current = '';
      // __close="1" の答えは、頼んだ仕事が済んだので窓を閉じる（元の Unload Me・Me.Hide）。今の値を決定として返す
      if (closing) deliver('OK', collect());
      else window.htmlFormReady = true;
    }
  }
  window.htmlFormAsk = ask;

  // 困ったことを知らせる。試しのときは Excel にも返して窓を閉じる
  function fail(text) {
    say(text);
    if (test !== null) deliver('ERROR', [['message', text]]);
  }

  async function send(status) {
    while (busy) if (!await after('__' + status)) return;
    if (!nonce) { say('見本の表示です（Excel から開くと送れます）。'); return; }
    if (status === 'OK' && typeof window.htmlFormCheck === 'function') {
      const problem = window.htmlFormCheck();
      if (problem) { fail(problem); return; }
    }
    deliver(status, status === 'OK' ? collect() : []);
  }

  form.addEventListener('submit', e => { e.preventDefault(); send('OK'); });
  for (const b of document.querySelectorAll('[data-cancel]')) b.addEventListener('click', () => send('CANCEL'));
  for (const b of document.querySelectorAll('[data-ask]')) b.addEventListener('click', () => ask(b.dataset.ask, null, b.hasAttribute('data-check')));
  // 欄のイベント（元の Change・Exit など）: data-on="change:頼み blur:頼み"。窓が答えで欄に入れたときは起きない
  for (const el of [form, ...form.querySelectorAll('[data-on]')]) {
    for (const pair of (el.dataset.on || '').split(/\s+/).filter(Boolean)) {
      const at = pair.indexOf(':');
      if (at > 0) el.addEventListener(pair.slice(0, at), e => {
        // 窓そのもの（元の UserForm_DblClick など）は、欄の上でなく窓の地の所のときだけ
        if (el === form && e.type === 'dblclick' && e.target !== form && !e.target.classList.contains('uf')) return;
        if (e.type === 'contextmenu') e.preventDefault();
        ask(pair.slice(at + 1));
      });
    }
  }
  // 欄のキー（元の KeyDown・KeyUp・KeyPress）: data-keys="keydown:頼み:40,38,13:stop"。そのキーのときだけ頼む
  for (const el of form.querySelectorAll('[data-keys]')) {
    for (const it of el.dataset.keys.split(/\s+/).filter(Boolean)) {
      const [type, name, codes, stop] = it.split(':');
      const want = codes === '*' ? null : (codes || '').split(',').map(Number);     // * はどのキーでも
      el.addEventListener(type, e => {
        const code = type === 'keypress' ? (e.charCode || e.keyCode) : e.keyCode;
        if (e.isComposing || code === 229 || (want && !want.includes(code)) || (code === 13 && e.ctrlKey)) return;
        if (stop) { e.preventDefault(); e.stopPropagation(); }
        ask(name, { __key: String(code), __shift: String((e.shiftKey ? 1 : 0) + (e.ctrlKey ? 2 : 0) + (e.altKey ? 4 : 0)) });
      });
    }
  }
  // 欄に入れてよい字の範囲（元の KeyPress の「範囲の外は KeyAscii = 0」）: data-allow="48-57"。打てない字を捨てる（貼り付けも）
  for (const el of form.querySelectorAll('[data-allow]')) {
    const spans = el.dataset.allow.split(',').map(s => s.split('-').map(Number)).map(([lo, hi]) => [lo, hi === undefined ? lo : hi]);
    const inside = c => spans.some(([lo, hi]) => c >= lo && c <= hi);
    const ok = ch => { const c = ch.charCodeAt(0); return c < 32 || inside(c); };
    el.addEventListener('keypress', e => { if (!e.isComposing && e.charCode >= 32 && !inside(e.charCode)) e.preventDefault(); });
    el.addEventListener('input', e => { if (e.isComposing) return; const v = [...el.value].filter(ok).join(''); if (v !== el.value) el.value = v; });
  }
  // マウスを乗せたときの見た目（元の MouseMove の「色や太字を変える」）: data-hover='[["名前","BackColor","値"],…]'。外れたら元に戻す（Excel には頼まない）
  for (const el of form.querySelectorAll('[data-hover]')) {
    const list = JSON.parse(el.dataset.hover);
    let saved = null;
    el.addEventListener('mouseenter', () => {
      const names = [...new Set(list.map(([n]) => n))];
      saved = [...document.querySelectorAll('[data-ctl]')].filter(b => names.includes(b.dataset.ctl)).map(b => [b, b.style.cssText]);
      for (const [n, p, v] of list) prop(n + '.' + p, v);
    });
    el.addEventListener('mouseleave', () => { if (saved) for (const [b, css] of saved) b.style.cssText = css; saved = null; });
  }
  document.addEventListener('keydown', e => {
    if (e.isComposing) return;  // 日本語の変換中の Enter・Esc は変換のためのもの
    if (e.key === 'Escape') send('CANCEL');
    else if (e.key === 'Enter' && e.ctrlKey) { e.preventDefault(); if (test !== null) testPress(); else form.requestSubmit(); }
    else if (e.key === 'Enter' && e.target.tagName === 'INPUT' && !['submit', 'button', 'checkbox', 'radio'].includes(e.target.type)) {
      // Enter は決定ではなく次の欄へ（Excel のフォームと同じ感覚）。既定のボタン（data-default・元の Default）があればそれを押す
      e.preventDefault();
      const dflt = form.querySelector('[data-default]');
      if (dflt && !dflt.disabled) { dflt.click(); return; }
      const fields = [...form.elements].filter(el => !el.disabled && el.type !== 'hidden' && el.tabIndex >= 0);
      fields[fields.indexOf(e.target) + 1]?.focus();
    }
  });

  // 試しのときの Ctrl+Enter: __steps の頼みが残っていれば 1 つずつ押し、残っていなければ決定（かキャンセル）。
  // 決定の前に入力を確かめ、だめなら理由を Excel に返す
  const steps = test === null ? [] : (new URLSearchParams(test).get('__steps') || '').split(',').filter(Boolean);
  async function testPress() {
    if (testProblem) return fail(testProblem);
    if (steps.length) {
      // 「頼み?__key=40」のように添えるものも書ける（キーの頼みの試し）
      const [name, more] = steps.shift().split('?');
      const b = [...document.querySelectorAll('[data-ask]')].find(x => x.dataset.ask === name);
      const data = await ask(name, more ? [...new URLSearchParams(more)] : null, b ? b.hasAttribute('data-check') : false);
      if (!data) { if (!busy) fail('頼み「' + name + '」: ' + (message ? message.textContent : '答えがありません')); return; }
      if (data.__error) fail('頼み「' + name + '」: ' + data.__error);
      return;
    }
    if (new URLSearchParams(test).get('__action') === 'cancel') return send('CANCEL');
    const bad = form.querySelector(':invalid');
    if (bad) {
      const label = bad.labels && bad.labels.length ? bad.labels[0].textContent : bad.name;
      return fail(label.replace('*', '').trim() + ': ' + bad.validationMessage);
    }
    form.requestSubmit();
  }

  // data-width / data-height は中身の大きさ。窓の枚の厚みは表示倍率や Windows の設定で違うので決め打たず、
  // 今の窓で測った枚（outer − inner）を足して合わせる（決め打ちの 8×31 では中が足りず右が切れた・12/18 実機）。
  // 足りない分を足し続ける形は、Edge が知らせる中の大きさが遅れて窓が画面いっぱいまで広がった（12/18 実機）
  function frame() {
    const w = Math.min(screen.availWidth, (+document.body.dataset.width || 452) + outerWidth - innerWidth);
    const h = Math.min(screen.availHeight, (+document.body.dataset.height || 609) + outerHeight - innerHeight);
    if (Math.abs(w - outerWidth) < 2 && Math.abs(h - outerHeight) < 2) return;
    resizeTo(w, h);
    moveTo((screen.availWidth - w) / 2, (screen.availHeight - h) / 2);
  }
  // 窓の大きさと位置。表示倍率が大きくても全部見えるように、窓に合わせて中身を縮める
  function fit() {
    document.body.style.zoom = 1;
    const need = document.documentElement.scrollHeight;
    if (need > innerHeight) document.body.style.zoom = Math.max(0.8, innerHeight / need);   // 読めないほどは縮めない（残りは送りで見る）
  }
  addEventListener('resize', fit);
  if (nonce) {
    frame();                   // 開いた窓の枚はもう測れる。大きさが反映された後にもう一度確かめる
    setTimeout(frame, 300);    // 同じ大きさなら何もしないので、重ねても広がり続けない
    setTimeout(frame, 1200);
  }
  setTimeout(fit, 200);
  const first = params.get('__focus');
  ((first && named(first)[0]) || form.querySelector('[autofocus]') || form.querySelector('input, select, textarea'))?.focus();
  if (params.get('__sel')) select(params.get('__sel'), params.get('__selstart'), params.get('__sellength'));
  window.htmlFormReady = true;
})();
</script>'''

_TEMPLATE_BODY = '''  <h1>HTMLフォームの雛形</h1>

  <!-- ここに欄を並べる。name がそのまま Excel に返る名前になる -->
  <label for="name">名前 <span class="req">*</span></label>
  <input id="name" name="name" required autofocus>

  <label for="kind">区分</label>
  <!-- Excel から "kind_list" で範囲か配列を渡すと、ここが選択肢になる -->
  <select id="kind" name="kind"></select>

  <label class="check"><input type="checkbox" name="done"> 済み</label>
'''

_TEMPLATE_NOTE = '''<!--
  HTMLフォームの雛形（Excel マネージャーの html-form-module が置いた）。
  ・<title> が窓の題。Excel はこの題で窓を見張るので、フォームごとに違う題にする
  ・<body> の data-width / data-height が窓の中の大きさ（枚は開いた窓で測って足す。画面より高いときは中身を縮めて全部見せる）
  ・欄は <form> の中に。下の「部品」の script は触らない（html-form-module <この HTML> で新しい版に替わる）
  ・Excel 側は HtmlForm モジュールの HTMLフォームを開く() で開き、返った値を HTMLフォームの値を書く で書く
-->
'''


def _esc(text, quote_attr=True):
    return _html.escape(str(text), quote=quote_attr)


def page(title, inner, width=460, height=640, note='', buttons=None):
    """HTML フォーム 1 枚。<title> は引用符を逃がさない（VBA 側の題の読み取りは &lt; &gt; &amp; だけ戻す）"""
    return ('<!DOCTYPE html>\n<html lang="ja">\n<head>\n<meta charset="UTF-8">\n' + note
            + '<title>' + _esc(title, False) + '</title>\n' + _STYLE + '\n</head>\n'
            + f'<body data-width="{int(width)}" data-height="{int(height)}">\n<form>\n'
            + inner.rstrip('\n') + '\n\n' + (buttons or _BUTTONS) + '\n</form>\n\n' + PART_SCRIPT + '\n</body>\n</html>\n')


def template_html():
    return page('HTMLフォームの雛形', _TEMPLATE_BODY, 460, 420, _TEMPLATE_NOTE)


def vba_module_source():
    """取り込み用の VBA（CRLF）"""
    return _VBA_MODULE.replace('\r\n', '\n').replace('\n', '\r\n')


def module_version(code):
    m = re.search(r'版:\s*(\S+)', code or '')
    return m.group(1) if m else None


_PART_RE = re.compile(r'<script>\s*/\* ===== HTMLフォームの部品.*?</script>', re.S)


def update_part(text):
    """HTML の部品の script を今の版に入れ替えた全文を返す（部品が無ければ None）"""
    if not _PART_RE.search(text):
        return None
    return _PART_RE.sub(lambda _m: PART_SCRIPT, text, count=1)


# ---------------------------------------------------------------- 表から作る
_IDENT_BAD = re.compile(r'[^0-9A-Za-z_ぁ-ゖァ-ヺー一-鿿々]')


def vba_ident(text, fallback='表'):
    """表名・シート名から VBA の名前に使える形を作る（記号は _・数字や _ で始まるなら頭に fallback）"""
    s = re.sub(r'_+', '_', _IDENT_BAD.sub('_', str(text or ''))).strip('_') or fallback
    if not re.match(r'[A-Za-zぁ-ゖァ-ヺー一-鿿々]', s):
        s = fallback + s
    return s


def unique_names(headers):
    """見出しを欄の name にする（空白は 1 つに・重複は _2・nonce と「_list」で終わる名前と「__」始まりは避ける）"""
    seen, out = set(), []
    for i, h in enumerate(headers, 1):
        n = re.sub(r'\s+', ' ', str(h if h is not None else '')).strip().lstrip('_') or f'列{i}'
        if n == 'nonce' or n.endswith('_list'):
            n += '_'
        base, k = n, 2
        while n in seen:
            n, k = f'{base}_{k}', k + 1
        seen.add(n)
        out.append(n)
    return out


_SEQ_HEADERS = {'no', '番号', '連番', '通し番号', '#'}
_FMT_CONTROLS = {'date': ('date', '日付'), 'datetime': ('datetime', '日時'), 'time': ('time', '時刻'),
                 'percent': ('percent', '割合'), 'number': ('number', '数')}
_R1C1_TOTAL = re.compile(r':R\[-1\]C[),]')     # 真上の行までを縦に足す式（=SUM(R[-20]C:R[-1]C) など）


def fmt_kind(fmt):
    """表示形式（英語の NumberFormat）→ 'date' 'datetime' 'time' 'percent' 'number' 'text'、標準なら None"""
    f = str(fmt or '')
    if f in ('', 'General') or f.startswith('G/'):                 # G/標準（日本語の Excel が返すことがある）
        return None
    if f == '@':
        return 'text'
    s = re.sub(r'"[^"]*"|\\.|[_*].', '', f)                       # 字の飾り（"円"・\-・_)）を除く
    s = re.sub(r'\[(?![hms]+\])[^\]]*\]', '', s).lower().split(';')[0]   # [$-ja-JP]・[Red] を除く（[h] は残す）
    if '%' in s:
        return 'percent'
    if re.search(r'e[+-]', s):
        return 'number'
    has_date = bool(re.search(r'[ydge]|aaa', s))
    has_time = bool(re.search(r'h|s|am/pm', s))
    if has_date and has_time:
        return 'datetime'
    if has_time:
        return 'time'
    if has_date or 'm' in s:
        return 'date'
    return 'number' if re.search(r'[0#?]', s) else None


def _is_sequence(header, vals):
    import unicodedata
    h = unicodedata.normalize('NFKC', str(header or '')).strip().lower().rstrip('.')
    return h in _SEQ_HEADERS and all(isinstance(v, (int, float)) and not isinstance(v, bool) and float(v).is_integer()
                                     for v in vals)


def _refine_field(f, kind, vals):
    """表示形式・今の値・見出しの字で欄を決め直す（HTML だけ。UserForm の見立ては変えない）"""
    if _is_sequence(f['header'], vals or []):
        f.update(control='auto', kind='番号', required=False, default_today=False)
        return
    if kind is None and not vals and f['control'] == 'text':        # 空の台帳で書式も無い列は見出しの字から
        h = f['header']
        if '日付' in h or (h.endswith('日') and h not in ('曜日', '休日', '祝日')):
            kind = 'date'
        elif h.endswith(('数', '数量', '額', '単価', '価格', '円')):
            kind = 'number'
    if kind in _FMT_CONTROLS and f['control'] != 'textarea':
        control, word = _FMT_CONTROLS[kind]
        f.update(control=control, kind=word, default_today=(control == 'date'))
    if vals is not None and f['control'] in ('text', 'datalist'):
        texts = [str(v) for v in vals]
        uniq = sorted(set(texts))
        if len(texts) > len(uniq) and len(uniq) <= 50:              # 同じ値が繰り返し出る列だけ候補を付ける
            f.update(control='datalist', items=uniq)
        else:
            f.update(control='text', items=[])


def header_offset(grid):
    """表の値の格子 → 見出しの行の位置（0 始まり）。上の表題・注の行（字の入ったセルが少ない行）を飛ばす"""
    counts = [sum(1 for v in row if v is not None and str(v).strip()) for row in grid[:15]]
    if not counts:
        return 0
    need = max(2, -(-max(counts) * 6 // 10))
    return next((i for i, n in enumerate(counts) if n >= need), 0)


def scan_body(values, formulas):
    """見出しの下の行（値と R1C1 の式）を上から見る → (データの行数, 合計の行の位置 or None, 合計の見出し or None)。
    合計の行（合計・小計などの字か、真上までを縦に足す式）か、何も無い行で止まる。
    式だけの用意した行は表の中に数える。合計の見出しは (表の中の列の位置 1 始まり, 字)"""
    from vbam_audit import _is_total_label
    for i, (vals, fs) in enumerate(zip(values, formulas)):
        label = next(((j, str(v).strip()) for j, v in enumerate(vals, 1) if isinstance(v, str) and _is_total_label(v)), None)
        if label or any(_R1C1_TOTAL.search(str(f or '')) for f in fs):
            return i, i, label
        if all((v is None or v == '') and not str(f or '').startswith('=') for v, f in zip(vals, fs)):
            return i, None, None
    return len(values), None, None


def _rows2d(v):
    """COM の Value2 / Formula を行のリストに（1 セルは素の値で来る）"""
    if not isinstance(v, (tuple, list)):
        return [[v]]
    return [list(r) if isinstance(r, (tuple, list)) else [r] for r in v]


def build_fields(cols_spec, list_cells, fmt_kinds=None, values=None):
    """analyze_table_columns の列の見立てを、HTML の欄と書き方の種類にする。
    list_cells: {表の中の列番号: (行, 列)} 入力規則（リスト）が付いたセル（select にして選択肢を Excel から渡す）
    fmt_kinds: {列番号: fmt_kind の答え} 1 行目のデータの表示形式（m/d の日付・h:mm の時刻・0% を数にしない）
    values: {列番号: [空でない値]} 今のデータ。重なる値がある文字の列だけ候補（datalist）を付ける。
            No・番号・連番の列（整数か空）は画面に出さず、マクロが上の最大＋1 を書く"""
    names = unique_names([c.get('header') for c in cols_spec])
    fields = []
    for c, name in zip(cols_spec, names):
        tm = c.get('type_meta')
        col = int(c['col_index'])
        f = {'header': str(c.get('header') or name), 'name': name, 'offset': col,
             'required': bool(c.get('required')), 'items': [str(v) for v in (c.get('items') or [])],
             'list_cell': None, 'default_today': False, 'true': '', 'false': ''}
        if c.get('control') == 'chk' and isinstance(tm, dict):
            f.update(control='checkbox', kind='真偽', required=False,
                     true=str(tm.get('true_val', 'True')), false=str(tm.get('false_val', 'False')))
        elif c.get('control') == 'combo' and col in list_cells:
            f.update(control='select', kind='文字', list_cell=tuple(list_cells[col]))
        elif c.get('control') == 'combo':
            f.update(control='datalist', kind='文字')
        elif c.get('is_date'):
            f.update(control='date', kind='日付', default_today=True)
        elif tm == 'number':
            f.update(control='number', kind='数')
        elif c.get('multiline'):
            f.update(control='textarea', kind='文字')
        else:
            f.update(control='text', kind='文字')
        if f['control'] not in ('checkbox', 'select'):
            _refine_field(f, (fmt_kinds or {}).get(col), None if values is None else values.get(col, []))
        fields.append(f)
    return fields


_CONTROL_TYPES = {'date': 'date', 'number': 'number', 'percent': 'number', 'time': 'time', 'datetime': 'datetime-local'}


def form_html(title, fields):
    """欄の並び → HTML 1 枚。番号の列（auto）は出さない。欄が 9 つ以上なら 2 列に並べる（長い文字は横いっぱい）"""
    shown = [(i, f) for i, f in enumerate(fields, 1) if f['control'] != 'auto']
    two = len(shown) > 8
    rows = [f'  <h1>{_esc(title, False)}</h1>', '']
    if two:
        rows.append('  <div class="cols">')
    cells = []
    for i, f in shown:
        fid, name, label = f'f{i}', _esc(f['name']), _esc(f['header'], False)
        req = ' required' if f['required'] else ''
        if f['control'] == 'checkbox':
            rows.append(f'  <label class="check"><input type="checkbox" id="{fid}" name="{name}"> {label}</label>')
            cells.append((32, False))
            continue
        star = ' <span class="req">*</span>' if f['required'] else ''
        unit = '（%）' if f['control'] == 'percent' else ''
        if f['control'] == 'select':
            opts = ''.join(f'<option>{_esc(v, False)}</option>' for v in f['items'])
            ctl = f'<select id="{fid}" name="{name}"{req}>{opts}</select>'
        elif f['control'] == 'datalist':
            opts = ''.join(f'<option value="{_esc(v)}">' for v in f['items'])
            ctl = f'<input id="{fid}" name="{name}" list="{fid}_list"{req}><datalist id="{fid}_list">{opts}</datalist>'
        elif f['control'] == 'textarea':
            ctl = f'<textarea id="{fid}" name="{name}"{req}></textarea>'
        else:
            typ = _CONTROL_TYPES.get(f['control'], 'text')
            extra = ' step="any"' if typ == 'number' else ''
            ctl = f'<input type="{typ}" id="{fid}" name="{name}"{extra}{req}>'
        wide = f['control'] == 'textarea'
        cls = ' class="wide"' if wide and two else ''
        rows.append(f'  <div{cls}><label for="{fid}">{label}{unit}{star}</label>')
        rows.append(f'    {ctl}</div>')
        cells.append((94 if wide else 58, wide))
    if two:
        rows.append('  </div>')
        narrow = [h for h, w in cells if not w]
        body_h = sum(max(narrow[k:k + 2]) for k in range(0, len(narrow), 2)) + sum(h for h, w in cells if w)
    else:
        body_h = sum(h for h, _w in cells)
    return page(title, '\n'.join(rows) + '\n', 760 if two else 460, max(320, min(900, 190 + body_h)),
                buttons=_ENTRY_BUTTONS)


def _vb(text):
    return '"' + str(text).replace('"', '""') + '"'


_ROW_HELPERS = [
    "' 空いた行か（フォームの欄の列が全部空。式だけの用意した行も空いた行）",
    'Private Function 入力が空か(ByVal 行 As Range) As Boolean',
    '    Dim 列 As Variant',
    '    入力が空か = True',
    '    For Each 列 In Split(入力の列, ",")',
    '        If Not IsEmpty(行.Cells(1, CLng(列)).Value) Then',
    '            入力が空か = False', '            Exit Function', '        End If',
    '    Next 列',
    'End Function', '',
    "' 写した行の、フォームで書く列を空にする（上の行の値が残らないように。式の列はそのまま）",
    'Private Sub 入力を消す(ByVal 行 As Range)',
    '    Dim 列 As Variant',
    '    For Each 列 In Split(書く列, ",")',
    '        行.Cells(1, CLng(列)).ClearContents',
    '    Next 列',
    'End Sub', '',
]

_NEXT_NUMBER = [
    "' 番号の列: 見出しの下から上の行までの一番大きい番号 + 1",
    'Private Function 次の番号(ByVal セル As Range, ByVal 見出し As Long) As Double',
    '    If セル.Row - 1 <= 見出し Then',
    '        次の番号 = 1',
    '    Else',
    '        次の番号 = Application.WorksheetFunction.Max(セル.Worksheet.Range(セル.Worksheet.Cells(見出し + 1, セル.Column), セル.Offset(-1, 0))) + 1',
    '    End If',
    'End Function', '',
]

_PLAIN_NEXT = [
    "' 表の空いた行: 見出しの下を見ていき、合計の行か、何も無い行で止まる。最後に値のある行の次に書く。",
    "' 用意した行が尽きて合計の行に当たったら、最後の行の所に差し込み（合計の式の範囲が広がる）、上の行を写してその下に書く",
    'Private Function 表の次の行(ByVal 表のシート As Worksheet) As Range',
    '    Dim 行番号 As Long, 最後 As Long, 合計 As Long',
    '',
    '    最後 = 見出しの行',
    '    For 行番号 = 見出しの行 + 1 To 表のシート.Rows.Count - 1',
    '        If 合計の行か(行の範囲(表のシート, 行番号)) Then',
    '            合計 = 行番号', '            Exit For', '        End If',
    '        If Not 入力が空か(行の範囲(表のシート, 行番号)) Then',
    '            最後 = 行番号',
    '        ElseIf Application.WorksheetFunction.CountA(行の範囲(表のシート, 行番号)) = 0 Then',
    '            Exit For',
    '        End If',
    '    Next 行番号',
    '',
    '    行番号 = 最後 + 1',
    '    If 行番号 = 合計 Then',
    '        If 最後 > 見出しの行 Then',
    '            行を差し込む 表のシート, 最後',
    '            行の範囲(表のシート, 最後 + 1).Copy 行の範囲(表のシート, 最後)',
    '        Else',
    '            行を差し込む 表のシート, 行番号',
    '        End If',
    '        入力を消す 行の範囲(表のシート, 行番号)',
    '    ElseIf 最後 > 見出しの行 And Application.WorksheetFunction.CountA(行の範囲(表のシート, 行番号)) = 0 Then',
    "        ' 表の下に足す: 上の行の書式・式・入力規則を写してから、書く列を空にする",
    '        行の範囲(表のシート, 最後).Copy 行の範囲(表のシート, 行番号)',
    '        入力を消す 行の範囲(表のシート, 行番号)',
    '    End If',
    '    Set 表の次の行 = 行の範囲(表のシート, 行番号)',
    'End Function', '',
    'Private Function 行の範囲(ByVal 表のシート As Worksheet, ByVal 行番号 As Long) As Range',
    '    Set 行の範囲 = 表のシート.Range(表のシート.Cells(行番号, 左の列), 表のシート.Cells(行番号, 右の列))',
    'End Function', '',
    "' 合計の行か: 真上までを縦に足す式（SUM(E4:E23) など）があるか、表を作ったときの合計の見出しの字か",
    'Private Function 合計の行か(ByVal 行 As Range) As Boolean',
    '    Dim セル As Range, 値 As Variant',
    '    For Each セル In 行.Cells',
    '        If セル.HasFormula Then',
    '            If セル.FormulaR1C1 Like "*:R[[]-1]C[),]*" Then',
    '                合計の行か = True', '                Exit Function', '            End If',
    '        End If',
    '    Next セル',
    '    If 合計の見出しの列 > 0 Then',
    '        値 = 行.Cells(1, 合計の見出しの列).Value',
    '        If Not IsError(値) Then 合計の行か = (Trim$(CStr(値)) = 合計の見出し)',
    '    End If',
    'End Function', '',
    "' 表の列だけ 1 行差し込む（右や左の別の表を崩さない）。結合などで差し込めなければ行ごと",
    'Private Sub 行を差し込む(ByVal 表のシート As Worksheet, ByVal 行番号 As Long)',
    '    On Error Resume Next',
    '    行の範囲(表のシート, 行番号).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove',
    '    If Err.Number = 0 Then Exit Sub',
    '    On Error GoTo 0',
    '    表のシート.Rows(行番号).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove',
    'End Sub',
]


def table_macro(module, macro, title, html_file, sheet, addr, fields, *, list_object=None,
                header_row=1, first_col=1, last_col=1, total=None):
    """HTML フォームを開いて、表の空いた行に 1 行書く標準モジュール（.bas の中身・CRLF）。
    空いた行＝フォームの欄の列が全部空の行（式だけの用意した行も使う）。合計の行は total（表の中の列の位置, 字）か
    真上までを縦に足す式で見分け、用意した行が尽きたら合計の上に差し込む（合計の式の範囲が広がる）"""
    q = _vb
    ident = macro[:-len('をHTMLで入力')] if macro.endswith('をHTMLで入力') else macro
    answer = f'{ident}の応答'
    passes = [f'"__応答", "\'" & ThisWorkbook.Name & "\'!{module}.{answer}"']
    for f in fields:
        if f['default_today']:
            passes.append(f'{q(f["name"])}, Date')
        if f['list_cell']:
            r, c = f['list_cell']
            passes.append(f'{q(f["name"] + "_list")}, 入力規則の選択肢(表のシート.Cells({r}, {c}))')
    inputs = ','.join(str(f['offset']) for f in fields if f['control'] != 'auto')
    written = ','.join(str(f['offset']) for f in fields)
    where = f'テーブル {list_object}' if list_object else f'表 {sheet}!{addr}'
    lines = [
        f'Attribute VB_Name = {q(module)}', 'Option Explicit', '',
        f"' html-form-from-table が作った入力マクロ（{date.today():%Y-%m-%d}）。画面は同じフォルダの {html_file}",
        f"' {where} の空いた行に 1 行書く。欄の並びと見た目は HTML を、セルへの書き方はこのマクロを直す",
        '',
        f"Private Const 入力の列 As String = {q(inputs)}   ' 空いた行かを見る列（表の左から何列目か）",
        f"Private Const 書く列 As String = {q(written)}",
    ]
    if not list_object:
        lab_col, lab = (int(total[0]), str(total[1])) if total else (0, '')
        lines += [
            f'Private Const 見出しの行 As Long = {int(header_row)}, 左の列 As Long = {int(first_col)}, 右の列 As Long = {int(last_col)}',
            f'Private Const 合計の見出し As String = {q(lab)}, 合計の見出しの列 As Long = {lab_col}',
        ]
    head_expr = f'表のシート.ListObjects({q(list_object)}).HeaderRowRange.Row' if list_object else '見出しの行'
    lines += [
        '', f'Public Sub {macro}()', '    Dim 表のシート As Worksheet, 結果 As Object', '',
        f'    Set 表のシート = ThisWorkbook.Worksheets({q(sheet)})',
        '    If 表のシート.ProtectContents Then',
        f'        MsgBox "シート「" & 表のシート.Name & "」が保護されているので書けません。保護を外してから開いてください。", vbExclamation, {q(title)}',
        '        Exit Sub', '    End If',
    ]
    head = f'    Set 結果 = HTMLフォームを開く(ThisWorkbook.Path & {q(chr(92) + html_file)}'
    if passes:
        lines.append(head + ', _')
        lines += [f'        {p}' + (', _' if i < len(passes) - 1 else ')') for i, p in enumerate(passes)]
    else:
        lines.append(head + ')')
    lines += [
        '    If 結果 Is Nothing Then',
        '        If HTMLフォームの結末 <> "キャンセル" And HTMLフォームの結末 <> "閉じました" Then',
        f'            MsgBox "書いていません（" & HTMLフォームの結末 & "）。", vbExclamation, {q(title)}',
        '        End If', '        Exit Sub', '    End If', '    一行書く 表のシート, 結果', 'End Sub', '',
        "' 画面の「登録して続ける」: 1 行書いて、画面を空にして次を待つ（窓は開いたまま）",
        f'Public Function {answer}(ByVal 頼み As String, ByVal 値 As Object) As Object',
        '    Dim 答え As Object, 表のシート As Worksheet',
        '    Set 答え = CreateObject("Scripting.Dictionary")',
        '    If 頼み = "登録" Then',
        f'        Set 表のシート = ThisWorkbook.Worksheets({q(sheet)})',
        '        If 表のシート.ProtectContents Then',
        '            答え("__error") = "シートが保護されているので書けません。"',
        '        Else',
        '            答え("__message") = 一行書く(表のシート, 値) & " 行目に書きました。続けて入れられます。"',
        '            答え("__clear") = "1"',
    ] + [f'            答え({q(f["name"])}) = Date' for f in fields if f['default_today']] + [
        '        End If',
        '    End If',
        f'    Set {answer} = 答え',
        'End Function', '',
        "' 受け取った値を表の空いた行に書く → 書いた行の番号",
        'Private Function 一行書く(ByVal 表のシート As Worksheet, ByVal 結果 As Object) As Long',
        '    Dim 行 As Range',
        '    Set 行 = 表の次の行(表のシート)',
    ]
    for f in fields:
        cell, key = f'行.Cells(1, {f["offset"]})', f'結果({q(f["name"])})'
        if f['control'] == 'auto':
            lines.append(f'    If IsEmpty({cell}.Value) Then {cell}.Value = 次の番号({cell}, {head_expr})')
        elif f['kind'] == '真偽' and f['true'] == 'True':
            lines.append(f'    {cell}.Value = ({key} = "1")')
        elif f['kind'] == '真偽':
            lines.append(f'    HTMLフォームの値を書く {cell}, IIf({key} = "1", {q(f["true"])}, {q(f["false"])}), "文字"')
        else:
            lines.append(f'    HTMLフォームの値を書く {cell}, {key}, {q(f["kind"])}')
    lines += ['    一行書く = 行.Row', 'End Function', ''] + _ROW_HELPERS
    if any(f['control'] == 'auto' for f in fields):
        lines += _NEXT_NUMBER
    if list_object:
        lines += [
            "' テーブルの空いた行（最後に値のある行の次）。無ければ 1 行足す（式の列と書式はテーブルが引き継ぐ）",
            'Private Function 表の次の行(ByVal 表のシート As Worksheet) As Range',
            '    Dim テーブル As ListObject, 番号 As Long, 最後 As Long',
            f'    Set テーブル = 表のシート.ListObjects({q(list_object)})',
            '    For 番号 = テーブル.ListRows.Count To 1 Step -1',
            '        If Not 入力が空か(テーブル.ListRows(番号).Range) Then',
            '            最後 = 番号', '            Exit For', '        End If', '    Next 番号',
            '    If 最後 < テーブル.ListRows.Count Then',
            '        Set 表の次の行 = テーブル.ListRows(最後 + 1).Range',
            '    Else', '        Set 表の次の行 = テーブル.ListRows.Add.Range', '    End If',
            'End Function',
        ]
    else:
        lines += _PLAIN_NEXT
    return '\r\n'.join(lines) + '\r\n'


def sample_pairs(fields):
    """html-form-from-table --test で入れる値（必須の欄が埋まる・選択肢は今の先頭・番号の列は画面に無い）"""
    today = date.today().isoformat()
    fixed = {'date': today, 'datetime': today + 'T09:30', 'time': '09:30', 'number': '1', 'percent': '8', 'checkbox': '1'}
    out = []
    for f in fields:
        if f['control'] == 'auto':
            continue
        if f['control'] in fixed:
            out.append((f['name'], fixed[f['control']]))
        elif f['control'] == 'select':
            if f['items']:
                out.append((f['name'], f['items'][0]))
        else:
            out.append((f['name'], '試し'))
    return out


# ---------------------------------------------------------------- 試しの口・前後の比べ
def parse_pairs(items):
    pairs = []
    for it in items:
        if '=' not in it:
            raise ValueError(f"「名前=値」の形にしてください: {it}")
        k, v = it.split('=', 1)
        pairs.append((k.strip(), v))
    return pairs


def fill_string(pairs, cancel=False, steps=()):
    pairs = list(pairs) + ([('__steps', ','.join(steps))] if steps else []) + ([('__action', 'cancel')] if cancel else [])
    return urlencode(pairs, quote_via=quote) or '__go=1'


def _test_dir():
    """試しの受け渡しの所（VBA の Environ$("TEMP") と同じ所）"""
    return os.path.join(os.environ.get('TEMP') or tempfile.gettempdir(), 'htmlform_test')


def _test_clear():
    shutil.rmtree(_test_dir(), ignore_errors=True)


def _test_value(name):
    """試しの口の値を消さずに読む（無ければ None。VBA は ANSI＝cp932 で書く）"""
    try:
        return Path(_test_dir(), name + '.txt').read_text(encoding='cp932', errors='replace').strip() or None
    except OSError:
        return None


def _test_set(fill, port=None, profile=None):
    """試しの値と、試しの Edge を開く口（Port）・置き場（Profile）を部品の VBA に渡す。
    レジストリでなく %TEMP% のファイルに置く（py から起こした Python のレジストリは Excel から見えないことがある）"""
    _test_clear()
    folder = _test_dir()
    os.makedirs(folder, exist_ok=True)
    values = {'Fill': fill}
    if port and profile:
        values.update(Port=str(port), Profile=profile)
    for name, value in values.items():
        Path(folder, name + '.txt').write_text(value, encoding='cp932')


class _Cdp:
    """Edge の CDP に話す最小の websocket（標準の部品だけ。送るのは小さな JSON だけ）"""

    def __init__(self, ws_url, timeout=5):
        import base64
        import socket
        from urllib.parse import urlparse
        u = urlparse(ws_url)
        self.sock = socket.create_connection((u.hostname, u.port), timeout=timeout)
        self.buf, self.n = b'', 0
        key = base64.b64encode(os.urandom(16)).decode()
        try:
            self.sock.sendall((f"GET {u.path} HTTP/1.1\r\nHost: {u.hostname}:{u.port}\r\nUpgrade: websocket\r\n"
                               f"Connection: Upgrade\r\nSec-WebSocket-Key: {key}\r\nSec-WebSocket-Version: 13\r\n\r\n").encode())
            while b'\r\n\r\n' not in self.buf:
                self.buf += self._recv()
            head, self.buf = self.buf.split(b'\r\n\r\n', 1)
            first = head.split(b'\r\n', 1)[0]
            if b' 101 ' not in first:
                raise OSError('CDP の口が websocket に応じません: ' + first.decode('latin-1'))
        except BaseException:
            self.close()
            raise

    def _recv(self):
        chunk = self.sock.recv(65536)
        if not chunk:
            raise OSError('CDP の口が閉じました')
        return chunk

    def _take(self, n):
        while len(self.buf) < n:
            self.buf += self._recv()
        out, self.buf = self.buf[:n], self.buf[n:]
        return out

    def _frame(self):
        """(種類, 終わりの枠か, 中身) を 1 枠読む"""
        import struct
        b0, b1 = self._take(2)
        n = b1 & 0x7F
        if n == 126:
            n = struct.unpack('>H', self._take(2))[0]
        elif n == 127:
            n = struct.unpack('>Q', self._take(8))[0]
        mask = self._take(4) if b1 & 0x80 else b''
        data = self._take(n)
        if mask:
            data = bytes(b ^ mask[i % 4] for i, b in enumerate(data))
        return b0 & 0x0F, bool(b0 & 0x80), data

    def call(self, method, params=None):
        """1 つ頼んで、同じ id の返事を返す（間に来た知らせは読み捨てる）"""
        import struct
        self.n += 1
        data = json.dumps({'id': self.n, 'method': method, 'params': params or {}}).encode()
        n = len(data)
        if n < 126:
            head = struct.pack('>BB', 0x81, 0x80 | n)
        elif n < 65536:
            head = struct.pack('>BBH', 0x81, 0x80 | 126, n)
        else:
            head = struct.pack('>BBQ', 0x81, 0x80 | 127, n)
        mask = os.urandom(4)
        self.sock.sendall(head + mask + bytes(b ^ mask[i % 4] for i, b in enumerate(data)))
        text = b''
        while True:
            op, fin, payload = self._frame()
            if op == 8:
                raise OSError('CDP の口が閉じました')
            if op not in (0, 1):
                continue
            text += payload
            if not fin:
                continue
            msg, text = json.loads(text), b''
            if msg.get('id') == self.n:
                return msg

    def close(self):
        try:
            self.sock.close()
        except OSError:
            pass


def _free_port():
    import socket
    s = socket.socket()
    try:
        s.bind(('127.0.0.1', 0))
        return s.getsockname()[1]
    finally:
        s.close()


def _cdp_get(port, path):
    """試しの Edge の口に HTTP で聞く（127.0.0.1・プロキシを通さない）"""
    import urllib.request
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    with opener.open(f'http://127.0.0.1:{port}{path}', timeout=1) as r:
        return json.load(r)


def _find_page(port, want, skip=()):
    """Edge の口から、URL が want に合う page の websocket の番地を探す（まだ無ければ None。skip は押し終えた窓）"""
    try:
        return next((t.get('webSocketDebuggerUrl') for t in _cdp_get(port, '/json/list')
                     if t.get('type') == 'page' and want(t.get('url', '')) and t.get('webSocketDebuggerUrl') not in skip), None)
    except (OSError, ValueError):
        return None


# 窓の欄の値（data-ctl を持つ欄の value か文字。ボタンは除く）を読む script。子の窓に初めの値が渡ったかを、決定せずに見るため
_SNAP_JS = ('(() => { const o = {}; for (const el of document.querySelectorAll("[data-ctl]")) { if (el.tagName === "BUTTON") continue; '
            'const t = el.tagName; let v = (t === "INPUT" || t === "SELECT" || t === "TEXTAREA") ? el.value : el.textContent; '
            'v = String(v == null ? "" : v).trim().replace(/\\s+/g, " "); if (v) o[el.dataset.ctl] = v.slice(0, 60); } '
            'return JSON.stringify({title: document.title, values: o}); })()')


def _press_by_cdp(stop, info, port):
    """マクロが試しの口で開いた窓へ、CDP で Ctrl+Enter を送る（人がキーで決定するのと同じ通り道）。
    押されていない画面はクリップボードに書けずに止まり、窓を手前に出してキーを送る手は
    ほかのアプリ（Claude など）が手前にいると効かない（どちらも 12/18 実機）。CDP の入力は押されたのと同じに数えられ、
    窓が手前に無くても届く。頼みの手順（__steps）があるときは、画面が次を受けられる（htmlFormReady）たびに
    押し、答えを info['answers'] に残す。送れなかったときは info['cdp_error'] に理由を残す"""
    done = set()
    end = time.time() + 40
    while not stop.is_set() and time.time() < end:
        ws = _find_page(port, lambda url: '__test=' in url, done)
        if not ws:
            stop.wait(0.2)
            continue
        done.add(ws)
        _press_page(stop, info, ws)
        end = time.time() + 20   # 決定で開いた子の窓（VBA が試しのキャンセルを付けて開く）も同じに押して閉じる
    if not done and not stop.is_set():
        info['cdp_error'] = '試しの窓が Edge の口に出てきませんでした'


def _press_page(stop, info, ws):
    """1 つの試しの窓に Ctrl+Enter を送る（_press_by_cdp が窓ごとに呼ぶ）"""
    end = time.time() + 40
    key = {'modifiers': 2, 'windowsVirtualKeyCode': 13, 'code': 'Enter', 'key': 'Enter'}
    # 古い部品の画面には htmlFormReady が無い（undefined は押してよいに数える）
    # 答えは押せない間も読む（__close の答えはすぐ窓が閉じ、押せるようになるを待つと拾えない・12/18 実機）
    probe = ("(window.htmlFormLastAnswer ? 'A' + JSON.stringify(window.htmlFormLastAnswer) : 'N')"
             " + (document.readyState === 'complete' && window.htmlFormReady !== false ? '1' : '0')")
    seen, snapped = None, False
    try:
        cdp = _Cdp(ws)
    except (OSError, ValueError) as e:
        info['cdp_error'] = str(e) or type(e).__name__
        return
    try:
        while not stop.is_set() and time.time() < end:
            got = cdp.call('Runtime.evaluate', {'expression': probe, 'returnByValue': True})
            val = str(got.get('result', {}).get('result', {}).get('value') or 'N0')
            last, ready = val[:-1], val[-1:] == '1'
            if last.startswith('A') and last != seen:
                seen = last
                info.setdefault('answers', []).append(json.loads(last[1:]))
            if not ready:
                stop.wait(0.05)
                continue
            if stop.wait(0.3):   # 画面の script が値を入れ終わるのを待つ
                return
            if not snapped:      # この窓が出した値を 1 回だけ控える（押す前。子の窓に渡った値を見る）
                snapped = True
                try:
                    got = cdp.call('Runtime.evaluate', {'expression': _SNAP_JS, 'returnByValue': True})
                    info.setdefault('windows', []).append(json.loads(got['result']['result']['value']))
                except (KeyError, TypeError, ValueError):
                    pass
            cdp.call('Input.dispatchKeyEvent', {'type': 'rawKeyDown', **key})
            cdp.call('Input.dispatchKeyEvent', {'type': 'keyUp', **key})
            info['pressed'] = True
            end = time.time() + 30
            stop.wait(0.5)
    except (OSError, ValueError) as e:
        if not info.get('pressed'):            # 押した後に口が切れるのは、窓が閉じただけ
            info['cdp_error'] = str(e) or type(e).__name__
    finally:
        cdp.close()


def _close_test_edge(port, profile):
    """試しの Edge を閉じて、別の置き場を消す（窓は決定で自分で閉じるが、残ったときのため）"""
    try:
        ws = _cdp_get(port, '/json/version').get('webSocketDebuggerUrl')
        if ws:
            cdp = _Cdp(ws, timeout=2)
            try:
                cdp.call('Browser.close')
            finally:
                cdp.close()
    except (OSError, ValueError):
        pass
    for _ in range(30):   # Edge が置き場を手放すまで少し待つ
        shutil.rmtree(profile, ignore_errors=True)
        if not os.path.exists(profile):
            return
        time.sleep(0.1)


def _test_take():
    """(読まれずに残った試しの値, 結末) を返して消す"""
    left, result = _test_value('Fill'), _test_value('Result')
    _test_clear()
    return left, result


def _grid(value, rows, cols):
    if rows == 1 and cols == 1:
        return [[value]]
    return [list(r) for r in value]


def snapshot(wb):
    """シートごとの (左上の行, 左上の列, 式の表, 値の表)。大きすぎるシートは None"""
    snap = {}
    for ws in wb.Worksheets:
        ur = ws.UsedRange
        rows, cols = ur.Rows.Count, ur.Columns.Count
        if rows * cols > _SNAP_MAX:
            snap[ws.Name] = None
            continue
        snap[ws.Name] = (ur.Row, ur.Column, _grid(ur.Formula, rows, cols), _grid(ur.Value, rows, cols))
    return snap


def _at(snap, r, c, which):
    if not snap:
        return ''
    r0, c0 = snap[0], snap[1]
    table = snap[2] if which == 'f' else snap[3]
    i, j = r - r0, c - c0
    if 0 <= i < len(table) and 0 <= j < len(table[i]):
        v = table[i][j]
        return '' if v is None else v
    return ''


def diff(before, after):
    """変わったセル [(シート, 行, 列, 前の式, 後の式, 前の値, 後の値)]（行・列の順）"""
    out = []
    for name, a in after.items():
        if a is None or (name in before and before[name] is None):
            continue
        b = before.get(name)
        spans = [a] + ([b] if b else [])
        r_lo = min(s[0] for s in spans)
        c_lo = min(s[1] for s in spans)
        r_hi = max(s[0] + len(s[2]) - 1 for s in spans)
        c_hi = max(s[1] + (len(s[2][0]) if s[2] else 1) - 1 for s in spans)
        for r in range(r_lo, r_hi + 1):
            for c in range(c_lo, c_hi + 1):
                bf, af = _at(b, r, c, 'f'), _at(a, r, c, 'f')
                if str(bf) != str(af):
                    out.append((name, r, c, bf, af, _at(b, r, c, 'v'), _at(a, r, c, 'v')))
    return out


def _col(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _show(v):
    if v is None or v == '':
        return '(空)'
    if hasattr(v, 'year') and hasattr(v, 'hour'):
        s = f'{v.year}/{v.month}/{v.day}'
        return s + (f' {v.hour}:{v.minute:02d}' if (v.hour or v.minute) else '')
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    s = str(v).replace('\r', '').replace('\n', '⏎')
    return s if len(s) <= 40 else s[:39] + '…'


def restore(wb, before, changes):
    """試しで変わったセルを戻す。前の使われた範囲より下に増えた行は、行ごと消す"""
    by_sheet = {}
    for ch in changes:
        by_sheet.setdefault(ch[0], []).append(ch)
    kept = []
    for name, items in by_sheet.items():
        b = before.get(name)
        if not b:
            kept.append(name)
            continue
        ws = wb.Worksheets(name)
        last = b[0] + len(b[2]) - 1
        for _, r, c, bf, *_rest in items:
            if r > last:
                continue
            cell = ws.Cells(r, c)
            if bf in (None, ''):
                cell.ClearContents()
            else:
                cell.Formula = bf
        new_rows = sorted({r for _, r, *_rest in items if r > last})
        if new_rows:
            ws.Range(f'{new_rows[0]}:{new_rows[-1]}').EntireRow.Delete()
    return kept


# ---------------------------------------------------------------- Excel・Edge に触る手
def _edge_path():
    import winreg
    for hive in (winreg.HKEY_LOCAL_MACHINE, winreg.HKEY_CURRENT_USER):
        try:
            p = winreg.QueryValue(hive, r'SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe')
            if p and os.path.exists(p):
                return p
        except OSError:
            pass
    for p in (r'%ProgramFiles(x86)%\Microsoft\Edge\Application\msedge.exe',
              r'%ProgramFiles%\Microsoft\Edge\Application\msedge.exe'):
        p = os.path.expandvars(p)
        if os.path.exists(p):
            return p
    return None


def _import_text(wb, text, name):
    """VBA の中身を CP932 の .bas にして import-module で入れる（同名は控えを取って置き換え）"""
    from vbam_vba import cmd_import_module
    os.makedirs(_TMP_DIR, exist_ok=True)
    path = os.path.join(_TMP_DIR, name + '.bas')
    with open(path, 'wb') as f:
        f.write(text.encode('cp932'))
    return bool(cmd_import_module(SimpleNamespace(posargs=[path], book_opt=wb.Name, replace=True,
                                                  yes=True, force=False)))


def _import_kept(wb, text, name):
    """_import_text を黙って撃ち、モジュールが入ったかを返す（import-module は全体コンパイルが落ちると False を返すが、
    取り込んだモジュールは残る。落ちた行は _compile_until_clean が拾って落とす）。
    入ったかは行の数で確かめる（取り込みが落ちて前のモジュールが残ったのを「入った」と数えない。12/18 実機で、
    保存できないブックへの取り込みが黙って空振りし、同じ行を何度も落とそうとしていた）"""
    import contextlib
    import io
    with contextlib.redirect_stdout(io.StringIO()):
        _import_text(wb, text, name)
    want = len([x for x in text.rstrip('\n').split('\n') if not x.startswith('Attribute VB_')])
    try:
        comp = next((c for c in wb.VBProject.VBComponents if c.Name == name), None)
        return comp is not None and abs(int(comp.CodeModule.CountOfLines) - want) <= 1
    except Exception:
        return False


def _ensure_module(wb):
    """部品の HtmlForm をブックに入れる。'same'（もう今の版）・'added'・'updated'・'failed'"""
    found, have = False, None
    for comp in wb.VBProject.VBComponents:
        if comp.Name.lower() == MODULE_NAME.lower():
            found = True
            cm = comp.CodeModule
            n = cm.CountOfLines
            have = module_version(cm.Lines(1, min(n, 40)) if n else '')
            break
    if have == MODULE_VERSION:
        return 'same'
    if not _import_text(wb, vba_module_source(), MODULE_NAME):
        return 'failed'
    return 'updated' if found else 'added'


def _backup_file(path):
    os.makedirs(BACKUP_DIR, exist_ok=True)
    stem, ext = os.path.splitext(os.path.basename(path))
    dest = os.path.join(BACKUP_DIR, f'{stem}_{time.strftime("%Y%m%d_%H%M%S")}{ext}')
    shutil.copy2(path, dest)
    return dest


def _update_html_part(path):
    text = Path(path).read_text(encoding='utf-8')
    new = update_part(text)
    if new is None:
        print(f"  {os.path.basename(path)}: 部品の script が見つかりません（雛形から作った HTML だけ新しくできます）")
        return False
    if new == text:
        print(f"  {os.path.basename(path)}: 部品はもう今の版です")
        return True
    dest = _backup_file(path)
    Path(path).write_text(new, encoding='utf-8')
    print(f"  {os.path.basename(path)}: 部品の script を今の版にしました（控え: {dest}）")
    return True


_MODULE_WORDS = {'same': 'もう今の版です', 'added': '入れました', 'updated': '今の版に入れ替えました（前の版は控えあり）',
                 'failed': '入れられませんでした'}


def cmd_html_form_module(args):
    """HTMLフォームの部品を入れる: html-form-module [部品を新しくする HTML ...]"""
    xl, wb = get_workbook(None)
    st = _ensure_module(wb)
    print(f"部品 {MODULE_NAME}（版 {MODULE_VERSION}）: {wb.Name} に{_MODULE_WORDS[st]}")
    if st == 'failed':
        return False
    if wb.Path:
        tpl = os.path.join(wb.Path, TEMPLATE_FILE)
        if os.path.exists(tpl):
            print(f"雛形: {tpl}（もうあるので触っていません）")
        else:
            Path(tpl).write_text(template_html(), encoding='utf-8')
            print(f"雛形: {tpl} を置きました（写して欄を書き換えると新しいフォームになります）")
    else:
        print("雛形: ブックがまだ保存されていないので置いていません（HTML はブックと同じフォルダに置きます）")
    ok = True
    for p in (args.posargs or []):
        path = _resolve_html(p, wb)
        if not path:
            print(f"  {p}: 見つかりません")
            ok = False
            continue
        ok = _update_html_part(path) and ok
    return ok


def _find_table(xl, wb, ws, target):
    """(範囲, テーブル名, シート) テーブル名（どのシートでも）・「シート!番地」・番地・選んでいるセルのテーブル・
    その周りの表の順に探す。テーブルの中の番地はテーブルとして扱う"""
    if target:
        t = str(target).strip()
        for sh in wb.Worksheets:
            for lo in sh.ListObjects:
                if lo.Name.lower() == t.lower():
                    return lo.Range, lo.Name, sh
        if '!' in t:
            name, t = t.rsplit('!', 1)
            try:
                ws = wb.Worksheets(name.strip().strip("'").replace("''", "'"))
            except Exception:
                return None, None, ws
        try:
            rng = ws.Range(t)
            if rng.Cells.Count == 1:                    # 1 セルならその周りの表
                rng = rng.CurrentRegion
        except Exception:
            return None, None, ws
        for lo in ws.ListObjects:
            if xl.Intersect(rng.Cells(1, 1), lo.Range) is not None:
                return lo.Range, lo.Name, ws
        return rng, None, ws
    ac = xl.ActiveCell
    for lo in ws.ListObjects:
        if xl.Intersect(ac, lo.Range) is not None:
            return lo.Range, lo.Name, ws
    rng = ac.CurrentRegion
    if rng.Cells.Count < 2:
        rng = ws.UsedRange
    return rng, None, ws


def read_table_shape(xl, wb, target):
    """表の見立て（見出しの行・合計の行・欄・一覧の列）を辞書で返す。見つからなければ訳の文を返す"""
    rng, lo_name, ws = _find_table(xl, wb, wb.ActiveSheet, target)
    if rng is None or rng.Rows.Count < 1 or rng.Cells.Count < 2:
        return "表の範囲が見つかりません（表の中のセルを選ぶか、テーブル名・番地・「シート!番地」を渡してください）"

    total_at, label = None, None
    if lo_name:
        lo = ws.ListObjects(lo_name)
        header_row, first_col = int(lo.HeaderRowRange.Row), int(lo.Range.Column)
        last_col = first_col + int(lo.Range.Columns.Count) - 1
        data_n = int(lo.ListRows.Count)
        body = _rows2d(lo.DataBodyRange.Value2) if data_n else []
        ana_n = max(1, data_n)
    else:
        # 表題・注の行を飛ばして見出しを決め、下は合計の行か何も無い行まで（用意した空の行は表の中）
        grid = _rows2d(rng.Value2)
        h = header_offset(grid)
        filled = [j for j, v in enumerate(grid[h]) if v is not None and str(v).strip()]
        c0, c1 = (filled[0], filled[-1]) if filled else (0, len(grid[h]) - 1)
        header_row, first_col, last_col = int(rng.Row) + h, int(rng.Column) + c0, int(rng.Column) + c1
        bottom = int(rng.Row) + int(rng.Rows.Count) - 1
        body, formulas = [], []
        if bottom > header_row:
            below = ws.Range(ws.Cells(header_row + 1, first_col), ws.Cells(bottom, last_col))
            body, formulas = _rows2d(below.Value2), _rows2d(below.FormulaR1C1)
        data_n, total_at, label = scan_body(body, formulas)
        ana_n = data_n if total_at is not None else max(1, data_n)
    ana = ws.Range(ws.Cells(header_row, first_col), ws.Cells(header_row + ana_n, last_col))

    from vbam_formbuild import analyze_table_columns
    cols_spec, _text_cols, meta = analyze_table_columns(ws, ana, bool(lo_name))
    if not cols_spec:
        return "入力する列がありません（全部の列が式でした）"
    values = {j + 1: [row[j] for row in body[:data_n] if j < len(row) and row[j] not in (None, '')]
              for j in range(last_col - first_col + 1)}
    fmts, list_cells = {}, {}
    for c in cols_spec:
        cell = (header_row + 1, first_col + c['col_index'] - 1)
        try:
            fmts[c['col_index']] = fmt_kind(ws.Cells(*cell).NumberFormat)
        except Exception:
            pass
        if c.get('control') != 'combo':
            continue
        try:
            if ws.Cells(*cell).Validation.Type == 3:
                list_cells[c['col_index']] = cell
        except Exception:
            pass
    fields = build_fields(cols_spec, list_cells, fmts, values)

    try:                                 # 足したばかりのシートは、VBA の側を一度見るまで CodeName が空
        code_name = ws.CodeName or next((c.Name for c in wb.VBProject.VBComponents if int(c.Type) == 100
                                         and str(c.Properties('Name').Value) == ws.Name), '')
    except Exception:
        code_name = ''
    columns = []
    for j in range(last_col - first_col + 1):
        head = ws.Cells(header_row, first_col + j).Value2
        head = str(int(head)) if isinstance(head, float) and head.is_integer() else str(head if head is not None else '')
        try:
            fmt = str(ws.Cells(header_row + 1, first_col + j).NumberFormat or '')
        except Exception:
            fmt = ''
        kind = {'date': '日付', 'datetime': '日時', 'time': '時刻', 'percent': '割合%'}.get(fmt_kind(fmt), '文字')
        comma = re.search(r'#,##0(?:\.0+)?', fmt) if kind == '文字' else None
        nums = [v for v in values[j + 1] if isinstance(v, (int, float)) and not isinstance(v, bool)]
        columns.append({
            'offset': j + 1, 'header': head.replace('\r', '').replace('\n', ' ').replace('\t', ' ').strip(' '),
            'kind': f'形:{comma.group(0)}' if comma else kind,
            'right': bool(nums) and len(nums) == len(values[j + 1]) and kind in ('文字', '割合%'),
            'texts': ['0000/00/00'] if kind in ('日付', '日時') else ['00:00'] if kind == '時刻'
            else [f'{v:,.0f}' if isinstance(v, float) else str(v) for v in values[j + 1][:200]]})
    return {'ws': ws, 'sheet': ws.Name, 'code_name': str(code_name), 'table': lo_name,
            'address': str((rng if lo_name else ana).Address).replace('$', ''),
            'header_row': header_row, 'first_col': first_col, 'last_col': last_col, 'data_n': data_n,
            'total_row': header_row + 1 + total_at if total_at is not None else None, 'label': label,
            'fields': fields, 'values': values, 'columns': columns,
            'formulas': [columns[c - 1]['header'] for c in meta.get('formula_columns') or []],
            'protected': bool(ws.ProtectContents)}


def cmd_html_form_from_table(args):
    """表から HTML の入力フォームを作る: html-form-from-table [テーブル名|範囲|シート!範囲] [--name 名前] [--overwrite] [--png] [--test]"""
    t0 = time.time()
    xl, wb = get_workbook(None)
    if not wb.Path:
        print("エラー: ブックを一度保存してください（HTML はブックと同じフォルダに置き、マクロは ThisWorkbook.Path から開きます）")
        return False
    pos = list(args.posargs or [])
    shape = read_table_shape(xl, wb, pos[0] if pos else None)
    if isinstance(shape, str):
        print(f"エラー: {shape}")
        return False
    ws, lo_name, fields, label = shape['ws'], shape['table'], shape['fields'], shape['label']
    header_row, first_col, last_col = shape['header_row'], shape['first_col'], shape['last_col']

    base = getattr(args, 'name', None) or lo_name or ws.Name
    ident = vba_ident(base)
    macro, module = f'{ident}をHTMLで入力', f'HF_{ident}'[:31]
    for n in (macro, module):
        bad = check_vba_identifier(n)
        if bad:
            print(f"エラー: {bad}（--name で名前を変えてください）")
            return False
    title = f'{base}の入力'
    html_file = (re.sub(r'[\\/:*?"<>|\s]+', '_', str(base)).strip('_') or '入力') + '_入力.html'
    html_path = os.path.join(wb.Path, html_file)
    if os.path.exists(html_path):
        if not getattr(args, 'overwrite', False):
            print(f"エラー: {html_path} がもうあります（作り直すなら --overwrite。前のものは控えを取ります）")
            return False
        print(f"前の画面の控え: {_backup_file(html_path)}")

    addr = shape['address']
    vba = table_macro(module, macro, title, html_file, ws.Name, addr, fields, list_object=lo_name,
                      header_row=header_row, first_col=first_col, last_col=last_col, total=label)
    try:
        vba.encode('cp932')
    except UnicodeEncodeError as e:
        print(f"エラー: VBA に入れられない文字があります（{e.object[e.start:e.end]}）。--name か見出しを変えてください")
        return False

    Path(html_path).write_text(form_html(title, fields), encoding='utf-8')
    st = _ensure_module(wb)
    if st == 'failed':
        print("エラー: 部品の HtmlForm を入れられませんでした")
        return False
    if not _import_text(wb, vba, module):
        print("エラー: 入力マクロを入れられませんでした")
        return False

    sec = round(time.time() - t0, 2)
    call_log_write('html-form-from-table', args, sec=sec, ok=True)
    words = {'select': '選択肢（入力規則の今の中身）', 'datalist': '候補つきの文字（今の値から）', 'date': '日付（既定は今日）',
             'datetime': '日時', 'time': '時刻', 'number': '数', 'percent': '割合（% の数で入れる。8 → 8%）',
             'textarea': '長い文字', 'checkbox': 'チェック', 'text': '文字',
             'auto': '番号（画面に出さず、上の最大＋1 を書く）'}
    print(f"===== html-form-from-table: {title}（{sec} 秒） =====")
    print(f"画面: {html_path}（{sum(f['control'] != 'auto' for f in fields)} 項目）")
    for f in fields:
        print(f"  - {f['name']}: {words[f['control']]}{' [必須]' if f['required'] else ''}")
    if shape['formulas']:
        print(f"  （式の列 {len(shape['formulas'])} 本は画面に出さず、上の行の式をそのまま使います）")
    if shape['total_row']:
        print(f"合計の行: {shape['total_row']} 行目{f'（{label[1]}）' if label else ''}。空いた行が尽きたら、その上に差し込みます")
    if ws.ProtectContents:
        print("注意: このシートは保護されています。マクロは保護を外すまで書かずに知らせます")
    print(f"マクロ: {module}.{macro}（{'テーブル ' + lo_name if lo_name else '表 ' + ws.Name + '!' + addr} の空いた行に書く）"
          f"／部品 {MODULE_NAME}: {_MODULE_WORDS[st]}")
    sample = ' '.join(_quote_arg(f'{k}={v}') for k, v in sample_pairs(fields))
    print(f"次の手: html-form-shot {_quote_arg(html_path)} で見る／html-form-test {macro} {sample} で通す")

    ok = True
    if getattr(args, 'png', False):
        ok = _shot(html_path, [], None) and ok
    if getattr(args, 'test_flag', False):
        print('\n--- 続けて html-form-test ---')
        ok = _run_test(macro, sample_pairs(fields), cancel=False, keep=False) and ok
    return ok


# ---------------------------------------------------------------- UserForm → HTML
# 元のフォームの位置と大きさ（pt）をそのまま px に写す。欄の name は元のコントロール名（結果("txt名前") が Me.txt名前）
_PT = 4 / 3
_UF_KINDS = ('TextBox', 'ComboBox', 'ListBox', 'CheckBox', 'OptionButton', 'ToggleButton', 'CommandButton',
             'Label', 'Frame', 'MultiPage', 'TabStrip', 'SpinButton')
_CANCEL_WORDS = ('キャンセル', '閉じる', 'やめる', '中止', '戻る', 'cancel', 'close')
_PRESSED = '押したボタン'

_UF_STYLE = '''<style>
  /* 既定の見た目は元の UserForm に寄せる（銀色の立体ボタン・白い欄・青い選択行）。
     白いボタンを白っぽい地に置くと見分けがつかず、色を付けるとけばけばしくなった（12/19 実機） */
  * { box-sizing: border-box; }
  body { margin: 0; padding: 0; font: 12px/1.3 "Yu Gothic UI", "Meiryo", sans-serif; background: #f0f0f0; color: #000; overflow: hidden; }
  .uf { position: relative; }
  .uf > *, .frame > *, .mpage > * { position: absolute; }
  .lbl { white-space: pre-wrap; overflow: hidden; }
  input, select, textarea { font: inherit; padding: 1px 5px; border: 1px solid #7a7a7a; border-radius: 0; background: #fff; color: #000; }
  select option:checked { background: #0078d7 linear-gradient(#0078d7, #0078d7); color: #fff; }
  textarea { resize: none; }
  :focus { outline: 2px solid #0078d7; outline-offset: 0; }
  button { font: inherit; font-weight: 600; padding: 0 2px; white-space: nowrap; overflow: hidden; color: #000; cursor: pointer;
           border-radius: 3px; border: 1px solid #707070; background: linear-gradient(#fdfdfd, #dcdcdc);
           box-shadow: 1px 1px 2px rgba(0,0,0,.35), inset 0 1px 0 #fff; }
  button:hover { background: linear-gradient(#ffffff, #e5f1fb); border-color: #0078d7; }
  button:active { background: #cce4f7; box-shadow: inset 1px 1px 2px rgba(0,0,0,.35); }
  /* トグルボタン（元の ToggleButton）は押したままになるボタンの見た目。値は中のチェックで持つ */
  .tgl { display: flex; align-items: center; justify-content: center; font-weight: 600; white-space: nowrap; overflow: hidden;
         border-radius: 3px; border: 1px solid #707070; background: linear-gradient(#fdfdfd, #dcdcdc); cursor: pointer; user-select: none;
         box-shadow: 1px 1px 2px rgba(0,0,0,.35), inset 0 1px 0 #fff; }
  .tgl input { position: absolute; opacity: 0; pointer-events: none; }
  .tgl:has(input:checked) { background: #fff; box-shadow: inset 1px 1px 2px rgba(0,0,0,.35); }
  .tgl:has(input:focus-visible) { outline: 2px solid #0078d7; }
  button.default { border: 2px solid #0078d7; }
  .chk { display: flex; align-items: center; gap: 4px; white-space: nowrap; }
  .chk input { margin: 0; }
  .frame { border: 1px solid #a0a0a0; border-radius: 0; }
  .frame > .cap { top: -0.75em; left: 8px; padding: 0 4px; background: #f0f0f0; font-weight: 700; }
  .mp { border: 1px solid #a0a0a0; }
  .mp > .tabs { position: absolute; left: 0; top: 0; height: 24px; display: flex; gap: 2px; }
  .mp > .tabs button { border-radius: 3px 3px 0 0; padding: 0 12px; box-shadow: none; }
  .mp > .tabs button.on { background: #fff; border-bottom-color: #fff; }
  .mpage { position: absolute; left: 0; top: 24px; right: 0; bottom: 0; background: var(--pg, transparent); }
  .mp.notabs > .mpage { top: 0; }
  /* スピンボタン: ↑↓（横長なら←→）の 2 つ。値は隠し欄が持つ */
  .spin { display: flex; flex-direction: column; gap: 1px; }
  .spin.h { flex-direction: row; }
  .spin button { flex: 1; padding: 0; font-size: 8px; line-height: 1; border-radius: 3px; font-weight: 400; }
  /* TabStrip: 中身を持たない（ほかの欄が上に重なる）。枠とタブの帯だけ描き、枠は下の欄を押せるよう素通しにする */
  .mp.ts { pointer-events: none; }
  .mp.ts > .tabs { pointer-events: auto; }
  .mp > .tabs[hidden] { display: none; }   /* 元の Style が fmTabStyleNone（タブを出さず、ボタン等でページを替える） */
  /* 知らせは窓の下に重ねて出す（常に帯の分を空けると、下に余計な空白が出る・12/18 実機） */
  [data-message] { position: fixed; left: 0; right: 0; bottom: 0; z-index: 9; color: #b91c1c; background: #fef2f2;
                   border-top: 1px solid #fecaca; font-size: 13px; padding: 4px 10px; }
  [data-message]:empty { display: none; }
</style>'''

# 見た目のテーマ（html-form-from-userform --theme）。値は (基本の CSS に足す上書き, フォーム全体の拡大率)。
# 欄の位置と大きさは元の UserForm のまま（テーマで変えるのは色・角・枠・文字の感じ）。拡大率は .uf の zoom と窓の大きさに同じ比で効かせる
_THEMES = {
    'standard': ('', 1.0),
    'compact': ('''  body { background: #fff; font-size: 11px; }
  input, select, textarea { border-color: #9ca3af; border-radius: 2px; padding: 0 4px; }
  button { border-radius: 2px; border-color: #9ca3af; background: #f3f4f6; font-weight: 600; }
  button.default { background: #1d4ed8; border-color: #1d4ed8; }
  .tgl { border-radius: 2px; border-color: #9ca3af; background: #f3f4f6; }
  .frame { border-radius: 2px; border-color: #9ca3af; }
  .frame > .cap { background: #fff; }
  .mp { border-color: #9ca3af; }
  .mp > .tabs button { border-radius: 2px 2px 0 0; }
  .mp > .tabs button.on { background: #1d4ed8; border-color: #1d4ed8; }''', 1.0),
    'calm': ('''  body { background: #f6f4ef; color: #292524; }
  input, select, textarea { border-color: #a8a29e; border-radius: 6px; background: #fffdf9; }
  :focus { outline-color: #0f766e; }
  button { background: #fffdf9; border-color: #d6d3d1; border-radius: 8px; color: #292524; }
  button.default { background: #0f766e; border-color: #0f766e; color: #fff; }
  .tgl { background: #fffdf9; border-color: #d6d3d1; border-radius: 8px; }
  .tgl:has(input:checked) { border-color: #0f766e; }
  .frame { border-color: #d6d3d1; border-radius: 8px; }
  .frame > .cap { background: #f6f4ef; }
  .mp { border-color: #d6d3d1; }
  .mp > .tabs button.on { background: #0f766e; border-color: #0f766e; }''', 1.0),
    'large': ('''  body { background: #fff; color: #0f172a; }
  input, select, textarea { border: 2px solid #475569; border-radius: 6px; padding: 1px 6px; }
  :focus { outline: 3px solid #1d4ed8; }
  button { border: 2px solid #475569; color: #0f172a; border-radius: 8px; }
  button.default { background: #1d4ed8; border-color: #1e3a8a; color: #fff; }
  .tgl { border: 2px solid #475569; border-radius: 8px; }
  .frame { border: 2px solid #475569; }
  .frame > .cap { background: #fff; }
  .mp { border: 2px solid #475569; }
  .mp > .tabs button.on { background: #1d4ed8; border-color: #1e3a8a; }
  [data-message] { font-size: 16px; }''', 1.3),
    'dark': ('''  body { background: #1b2433; color: #f1f5f9; color-scheme: dark; }
  input, select, textarea { border: 1px solid #7b8ba5; border-radius: 6px; padding: 1px 8px; background: #0d131d; color: #f8fafc; }
  select option:checked { background: #38bdf8 linear-gradient(#38bdf8, #38bdf8); color: #06202e; }
  :focus { outline: 2px solid #38bdf8; outline-offset: 0; }
  button { background: linear-gradient(#475569, #364152); border: 1px solid #94a3b8; border-radius: 6px; color: #f8fafc; font-weight: 700;
           box-shadow: 0 1px 3px rgba(0,0,0,.6), inset 0 1px 0 rgba(255,255,255,.18); }
  button:hover { background: linear-gradient(#56667d, #435068); border-color: #38bdf8; }
  button:active { background: #2a3445; box-shadow: inset 0 1px 3px rgba(0,0,0,.6); }
  button.default { background: linear-gradient(#38bdf8, #0ea5e9); border: 1px solid #7dd3fc; color: #06202e; }
  .tgl { background: linear-gradient(#475569, #364152); border: 1px solid #94a3b8; border-radius: 6px; color: #f8fafc;
         box-shadow: 0 1px 3px rgba(0,0,0,.6), inset 0 1px 0 rgba(255,255,255,.18); }
  .tgl:has(input:checked) { background: #38bdf8; border-color: #7dd3fc; color: #06202e; box-shadow: inset 0 1px 3px rgba(0,0,0,.35); }
  .tgl:has(input:focus-visible) { outline: 2px solid #38bdf8; }
  .frame { border: 1px solid #7b8ba5; border-radius: 6px; }
  .frame > .cap { background: #1b2433; color: #f1f5f9; }
  .mp { border: 1px solid #7b8ba5; }
  .mp > .tabs button { border-radius: 6px 6px 0 0; box-shadow: none; }
  .mp > .tabs button.on { background: #38bdf8; border-color: #7dd3fc; color: #06202e; }
  .mpage { background: transparent; }
  .lbl, .chk, .frame > .cap, button, .tgl, input, select, textarea { color: #f8fafc !important; }   /* 元の黒い文字色を写していても、濃い背景で読めるように */
  button.default, .tgl:has(input:checked), .mp > .tabs button.on { color: #06202e !important; }
  [data-message] { color: #fecaca; background: #450a0a; border-top-color: #991b1b; }''', 1.0),
    'modern': ('''  body { background: #d9e1ee; color: #0f172a; }
  input, select, textarea { border: 1px solid #64748b; border-radius: 6px; padding: 1px 8px; background: #fff; }
  select option:checked { background: #4f46e5 linear-gradient(#4f46e5, #4f46e5); color: #fff; }
  :focus { outline: 2px solid #4f46e5; outline-offset: 0; }
  button { background: linear-gradient(#eceef2, #cdd3dc); border: 1px solid #64748b; border-radius: 6px; font-weight: 700;
           box-shadow: 0 2px 0 #94a3b8, 0 3px 4px rgba(15,23,42,.25); }
  button:hover { background: linear-gradient(#ffffff, #dbe4ff); border-color: #4f46e5; }
  button:active { background: #c7d2fe; box-shadow: inset 0 2px 3px rgba(15,23,42,.3); transform: translateY(1px); }
  button.default { background: linear-gradient(#6366f1, #4338ca); border: 1px solid #312e81; }
  .tgl { background: linear-gradient(#eceef2, #cdd3dc); border: 1px solid #64748b; border-radius: 6px;
         box-shadow: 0 2px 0 #94a3b8, 0 3px 4px rgba(15,23,42,.25); }
  .tgl:has(input:checked) { background: #4f46e5; border-color: #312e81; box-shadow: inset 0 2px 3px rgba(0,0,0,.35); }
  .tgl:has(input:focus-visible) { outline: 2px solid #4f46e5; }
  .frame { border: 1px solid #64748b; border-radius: 8px; }
  .frame > .cap { background: #d9e1ee; color: #0f172a; }
  .mp { border: 1px solid #64748b; }
  .mp > .tabs button { border-radius: 6px 6px 0 0; box-shadow: none; background: #b8c4d9; }
  .mp > .tabs button.on { background: #4f46e5; border-color: #312e81; }
  .mpage { background: transparent; }
  .lbl, .chk, .frame > .cap, button, .tgl, input, select, textarea { color: #0f172a !important; }   /* 元の文字色が薄いときも、はっきり読めるように */
  button.default, .tgl:has(input:checked), .mp > .tabs button.on { color: #fff !important; }''', 1.0),
}

# 色味のテーマ（背景に色を付け、白い立体ボタンを浮かせる。modern と同じ組みで色だけ変える）
_TINT_CSS = '''  body { background: @BG@; color: #0f172a; }
  input, select, textarea { border: 1px solid @LINE@; border-radius: 6px; padding: 1px 8px; background: #fff; }
  select option:checked { background: @ACC@ linear-gradient(@ACC@, @ACC@); color: #fff; }
  :focus { outline: 2px solid @ACC@; outline-offset: 0; }
  button { background: linear-gradient(#eceef2, #cdd3dc); border: 1px solid @LINE@; border-radius: 6px; font-weight: 700;
           box-shadow: 0 2px 0 @SHADE@, 0 3px 4px rgba(15,23,42,.25); }
  button:hover { background: linear-gradient(#ffffff, @HOVER@); border-color: @ACC@; }
  button:active { background: @HOVER@; box-shadow: inset 0 2px 3px rgba(15,23,42,.3); transform: translateY(1px); }
  button.default { background: linear-gradient(@ACC@, @DARK@); border: 1px solid @DARK@; }
  .tgl { background: linear-gradient(#eceef2, #cdd3dc); border: 1px solid @LINE@; border-radius: 6px;
         box-shadow: 0 2px 0 @SHADE@, 0 3px 4px rgba(15,23,42,.25); }
  .tgl:has(input:checked) { background: @ACC@; border-color: @DARK@; box-shadow: inset 0 2px 3px rgba(0,0,0,.35); }
  .tgl:has(input:focus-visible) { outline: 2px solid @ACC@; }
  .frame { border: 1px solid @LINE@; border-radius: 8px; }
  .frame > .cap { background: @BG@; color: #0f172a; }
  .mp { border: 1px solid @LINE@; }
  .mp > .tabs button { border-radius: 6px 6px 0 0; box-shadow: none; background: @TAB@; }
  .mp > .tabs button.on { background: @ACC@; border-color: @DARK@; }
  .mpage { background: transparent; }
  .lbl, .chk, .frame > .cap, button, .tgl, input, select, textarea { color: #0f172a !important; }
  button.default, .tgl:has(input:checked), .mp > .tabs button.on { color: #fff !important; }'''


def _tint_theme(bg, line, shade, tab, acc, dark, hover):
    css = _TINT_CSS
    for k, v in (('@BG@', bg), ('@LINE@', line), ('@SHADE@', shade), ('@TAB@', tab), ('@ACC@', acc), ('@DARK@', dark), ('@HOVER@', hover)):
        css = css.replace(k, v)
    return css, 1.0


_THEMES['wine'] = _tint_theme('#ead9dd', '#7f5a64', '#a98891', '#cfb0b8', '#8b1e3f', '#5b0f2a', '#f6dde4')
_THEMES['blue'] = _tint_theme('#d3e2f3', '#4f6d8f', '#8aa6c4', '#b0c8e4', '#1d5fb4', '#0f3b7a', '#dbeafe')
_THEMES['green'] = _tint_theme('#d5e8da', '#4f7a5c', '#8fb59b', '#b3d2bc', '#1f7a4a', '#0f4d2d', '#dcf5e4')
_THEMES['cream'] = _tint_theme('#f1e8cf', '#8a7a4f', '#b8a874', '#dccf9f', '#b7791f', '#7c4a0e', '#fbefc9')
_THEMES['brown'] = _tint_theme('#e3d3c2', '#7a5c44', '#a88a70', '#c9b09a', '#6f4e37', '#432c1b', '#f3e3d2')
_THEMES['purple'] = _tint_theme('#e4daf0', '#6e5a8a', '#a493bf', '#c9bbdf', '#7e22ce', '#4c1285', '#efe4fa')
_THEME_WORDS = 'standard（元の UserForm に寄せた見た目）・compact（こんもりと詰める）・calm（落ち着いた配色）・large（見やすさ重視・文字と欄を大きめ）・dark（濃い背景・ボタンは明るい枠付き・水色の差し色）・modern（青灰の背景に白い立体ボタン・藍色の差し色）・wine（ワイン色）・blue（青）・green（緑）・cream（クリーム色）・brown（茶色）・purple（紫）'


# 元の UserForm と同じくらいの大きさに見せる倍率。pt を 4/3 倍の px にそのまま写すと、実機の UserForm より一回り大きく
# 画面からはみ出しそうになった（12/19 実機。0.72 前後で元と同じ大きさ）。.uf の zoom と窓の大きさに同じ比で効かせる
# （transform で縮めると窓の大きさと食い違い、右と下が大きく空いた・12/19 実機）
_UF_ZOOM = 0.75


def _theme_style(theme):
    """基本の CSS にテーマの上書き（と拡大率）を足した <style>"""
    css, _z = _THEMES.get(theme or 'standard', _THEMES['standard'])
    style = _UF_STYLE.replace('</style>', f'  .uf {{ zoom: {_theme_zoom(theme):g}; }}\n</style>')
    return style if not css else style.replace('</style>', f'  /* テーマ: {theme} */\n{css}\n</style>')


def _theme_zoom(theme):
    return round(_UF_ZOOM * _THEMES.get(theme or 'standard', _THEMES['standard'])[1], 4)


# 元の色（OLE の色の数）→ #rrggbb。&H80000000 台はシステムの色（非アクティブ見出し・ボタンの面・窓の字など）
_SYS_COLORS = {0x02: '#99b4d1', 0x03: '#bfcddb', 0x04: '#f0f0f0', 0x05: '#ffffff', 0x08: '#000000',
               0x0D: '#0078d7', 0x0E: '#ffffff', 0x0F: '#f0f0f0',
               0x10: '#a0a0a0', 0x11: '#6d6d6d', 0x12: '#000000', 0x14: '#ffffff', 0x16: '#e3e3e3'}


def ole_hex(v):
    """→ (#rrggbb, システムの色か)。読めないときは (None, False)"""
    try:
        n = int(v) & 0xFFFFFFFF
    except (TypeError, ValueError):
        return None, False
    if n & 0x80000000:
        return _SYS_COLORS.get(n & 0xFF), True
    return '#%02x%02x%02x' % (n & 0xFF, (n >> 8) & 0xFF, (n >> 16) & 0xFF), False


_TABS_SCRIPT = '''<script>
/* マルチページのタブ（html-form-from-userform が作った） */
for (const mp of document.querySelectorAll('.mp')) {
  // タブは Excel が足し引きする（元の Tabs.Add・Tabs.Clear）ので、その都度数える
  const bar = mp.querySelector(':scope > .tabs');
  const tabs = () => bar ? [...bar.querySelectorAll('button')] : [];
  // 今のページは隠し欄（元の MultiPage1.Value）。タブを押すと change（元の MultiPage1_Change）、Excel が値を入れるとそのページへ
  const value = mp.querySelector(':scope > input[type="hidden"]');
  const show = k => {
    k = String(k);
    if (!tabs().some(b => b.dataset.tab === k)) k = '0';
    for (const p of mp.querySelectorAll(':scope > .mpage')) p.hidden = p.dataset.page !== k;
    for (const b of tabs()) b.classList.toggle('on', b.dataset.tab === k);
    if (value) value.value = k;
  };
  bar?.addEventListener('click', e => {
    const b = e.target.closest('button');
    if (!b) return;
    const was = value ? value.value : '';
    show(b.dataset.tab);
    if (value && value.value !== was) value.dispatchEvent(new Event('change'));
  });
  if (value) value.addEventListener('htmlform:put', () => show(value.value));
  mp.addEventListener('htmlform:tabs', () => show(value ? value.value : '0'));
  show(value ? value.value || '0' : '0');
}
</script>'''

_SPIN_SCRIPT = '''<script>
/* スピンボタン（html-form-from-userform が作った）: 隠し欄が値（元の SpinButton1.Value）。押すと SmallChange ずつ、Min〜Max の中で増減して change（元の _Change） */
for (const sp of document.querySelectorAll('.spin')) {
  const value = sp.querySelector('input[type="hidden"]');
  if (!value) continue;
  const num = (k, d) => { const n = parseFloat(value.dataset[k]); return Number.isFinite(n) ? n : d; };
  const clamp = v => Math.min(num('max', 100), Math.max(num('min', 0), v));
  for (const b of sp.querySelectorAll('button')) b.addEventListener('click', () => {
    const was = value.value;
    value.value = String(clamp((parseFloat(was) || 0) + num('step', 1) * Number(b.dataset.dir)));
    if (value.value !== was) value.dispatchEvent(new Event('change'));
  });
  value.addEventListener('htmlform:put', () => { value.value = String(clamp(parseFloat(value.value) || 0)); });
}
</script>'''


def _num(v):
    """数を属性に入れる字に（整数の 0.0 は 0）"""
    try:
        f = float(v)
    except (TypeError, ValueError):
        return 0
    return int(f) if f.is_integer() else f


def _px(v):
    try:
        return round(float(v) * _PT)
    except (TypeError, ValueError):
        return 0


def uf_kind(c):
    t = c.get('type') or ''
    return next((k for k in _UF_KINDS if t.startswith(k)), None)


def button_role(c, asks=()):
    """ボタンの役: 'ask'（開いたまま Excel に頼む）・'cancel'（Cancel か「閉じる」などの字）・'submit'（押した名前を添えて決定）"""
    if c.get('name') in asks:
        return 'ask'
    cap = str(c.get('caption') or '').strip().lower()
    if c.get('cancel') or any(w in cap for w in _CANCEL_WORDS):
        return 'cancel'
    return 'submit'


def _labels_for(group, ids):
    """同じ入れ物の中で、欄の左に並ぶか真上にあるラベル → 欄の id（<label for> にして、確かめの知らせに欄の名が出る）"""
    out = {}
    boxes = [c for c in group if uf_kind(c) in ('TextBox', 'ComboBox', 'ListBox')]
    for lb in (c for c in group if uf_kind(c) == 'Label'):
        l, t, w, h = (float(lb.get(k) or 0) for k in ('left', 'top', 'width', 'height'))
        best, gap_best = None, None
        for b in boxes:
            bl, bt, bw, bh = (float(b.get(k) or 0) for k in ('left', 'top', 'width', 'height'))
            side = abs((t + h / 2) - (bt + bh / 2)) <= max(h, bh) / 2 and -2 <= bl - (l + w) <= 40
            above = -2 <= bt - (t + h) <= 12 and bl < l + w and l < bl + bw
            if side or above:
                gap = abs(bl - (l + w)) if side else abs(bt - (t + h))
                if gap_best is None or gap < gap_best:
                    best, gap_best = b, gap
        if best is not None:
            out[lb['name']] = ids[best['name']]
    return out


def _form_size_attrs(info):
    """窓の外寸（pt）。元の Me.Height・Me.Width を読み書きするコードが、中の大きさの差に直すのに使う"""
    out = ''
    for k, a in (('height', 'data-form-height'), ('width', 'data-form-width')):
        v = info.get(k)
        if isinstance(v, (int, float)) and v > 0:
            out += f' {a}="{_num(v):g}"'
    return out


def userform_html(title, info, controls, asks=(), on=None, keys=None, allow=None, hover=None, theme=None):
    """UserForm の配置（form_inspect.collect_controls に style・password・value などを足した物）→ (HTML, 写せなかった物)。
    位置は元のまま（pt → px）、フレームとマルチページは入れ子、ボタンは button_role の役にする。
    on は {欄の名前: 'change:頼み blur:頼み'}（写した Change・Exit などのイベント → data-on）、
    keys は {欄の名前: 'keydown:頼み:40,13:stop'}（写した KeyDown など → data-keys）"""
    on, keys, allow, hover = on or {}, keys or {}, allow or {}, hover or {}
    names = {c['name'] for c in controls if c.get('name')}
    page_of = {}
    for c in controls:
        if uf_kind(c) == 'MultiPage':
            for k, p in enumerate(c.get('pages') or []):
                page_of[p['name']] = (c['name'], k)
    kids, skipped = {}, []
    for c in controls:
        if not c.get('name'):
            continue
        if uf_kind(c) is None:
            skipped.append(f"{c['name']}（{c.get('type') or '種類不明'}）")
            continue
        p = c.get('parent')
        kids.setdefault(p if (p in names or p in page_of) else None, []).append(c)
    for v in kids.values():
        v.sort(key=lambda c: (c.get('tab_index') if c.get('tab_index') is not None else 999,
                              float(c.get('top') or 0), float(c.get('left') or 0)))
    ids = {c['name']: f'u{i}' for i, c in enumerate(controls, 1) if c.get('name')}
    submits = [c for c in controls if uf_kind(c) == 'CommandButton' and button_role(c, asks) == 'submit']
    # 既定のボタン（Default）が無いフォームは、Enter だけでは何も押されない（押したボタンは空で返る）
    default = next((c['name'] for c in submits if c.get('default')), '')

    def box(c, extra=''):
        s = (f"left:{_px(c.get('left'))}px;top:{_px(c.get('top'))}px;"
             f"width:{_px(c.get('width'))}px;height:{_px(c.get('height'))}px")
        if c.get('font_size'):
            s += f";font-size:{_px(c['font_size'])}px"
        if c.get('bold'):
            s += ';font-weight:700'
        # 元の色（デザイナーで付けた色）。ボタンはシステムの色なら銀色の立体のまま、付けた色だけ写す。
        # マルチページの色はページの地に（タブの帯はフォームの地のまま）
        kind = uf_kind(c)
        if c.get('fore') and kind not in ('MultiPage', 'TabStrip', 'Frame'):
            s += f";color:{c['fore']}"
        if c.get('back'):
            if kind in ('MultiPage', 'TabStrip'):
                s += f";--pg:{c['back']}"
            elif kind == 'Frame' or (kind in ('CommandButton', 'ToggleButton') and not c.get('back_sys')):
                s += f";background:{c['back']}"
            elif kind in ('TextBox', 'ComboBox', 'ListBox') and c['back'] != '#ffffff':
                s += f";background:{c['back']}"
        if c.get('css'):                       # 実行中に作る欄の見た目（右寄せ・透明・色）
            s += ';' + c['css']
        if c.get('visible') is False:          # 元で「見えない」にしてある物（コードで出す物）は隠して置く
            s += ';display:none'
        return f' style="{s}{extra}"'

    def ev(c):   # 写したイベント（Change・Exit など）は、その時に開いたまま頼む
        v, k = on.get(c['name']), keys.get(c['name'])
        a = allow.get(c['name'])   # 元の KeyPress の「範囲の外の字は捨てる」（数字だけの欄など）
        return ((f' data-on="{_esc(v)}"' if v else '') + (f' data-keys="{_esc(k)}"' if k else '')
                + (f' data-allow="{_esc(a)}"' if a else '')
                + (f' data-hover="{_esc(json.dumps(hover[c["name"]], ensure_ascii=False))}"' if c['name'] in hover else ''))

    def ak(c):   # 元の Accelerator（Alt+字で押す・移る）
        a = str(c.get('accel') or '').strip()[:1]
        return f' accesskey="{_esc(a.lower())}"' if a else ''

    def emit(key, depth):
        group = kids.get(key, [])
        tie = _labels_for(group, ids)
        pad = '  ' * depth
        out = []
        for c in group:
            k, n, i = uf_kind(c), _esc(c['name']), ids[c['name']]
            cap = _esc(c.get('caption') or '', False)
            if k == 'Label':
                if c['name'] in tie:
                    out.append(f'{pad}<label class="lbl" for="{tie[c["name"]]}" data-ctl="{n}"{ev(c)}{ak(c)}{box(c)}>{cap}</label>')
                else:
                    out.append(f'{pad}<div class="lbl" data-ctl="{n}"{ev(c)}{box(c)}>{cap}</div>')
            elif k == 'TextBox':
                val = _esc(c.get('value') or '')
                if c.get('multiline'):
                    out.append(f'{pad}<textarea id="{i}" name="{n}" data-ctl="{n}"{ev(c)}{box(c)}>{_esc(c.get("value") or "", False)}</textarea>')
                else:
                    typ = 'password' if c.get('password') else 'text'
                    out.append(f'{pad}<input type="{typ}" id="{i}" name="{n}" value="{val}" data-ctl="{n}"{ev(c)}{box(c)}>')
            elif k == 'ComboBox':
                if c.get('style') == 2:
                    out.append(f'{pad}<select id="{i}" name="{n}" data-ctl="{n}"{ev(c)}{box(c)}></select>')
                else:
                    out.append(f'{pad}<input type="text" id="{i}" name="{n}" list="{i}_list" value="{_esc(c.get("value") or "")}" data-ctl="{n}"{ev(c)}{box(c)}>')
                    out.append(f'{pad}<datalist id="{i}_list"></datalist>')
            elif k == 'ListBox':
                rows = max(2, int(float(c.get('height') or 30) // ((c.get('font_size') or 9) * 1.4)))
                out.append(f'{pad}<select id="{i}" name="{n}" size="{rows}" data-ctl="{n}"{ev(c)}{box(c)}></select>')
            elif k in ('CheckBox', 'ToggleButton'):
                on_ = ' checked' if c.get('value') in (True, 1, -1, '1', 'True') else ''
                kls = 'tgl' if k == 'ToggleButton' else 'chk'
                out.append(f'{pad}<label class="{kls}" data-ctl="{n}"{box(c)}><input type="checkbox" id="{i}" name="{n}"{on_}{ev(c)}{ak(c)}>{cap}</label>')
            elif k == 'OptionButton':
                group_name = _esc(c.get('group') or c.get('parent') or 'option')
                on_ = ' checked' if c.get('value') in (True, 1, -1, '1', 'True') else ''
                out.append(f'{pad}<label class="chk" data-ctl="{n}"{box(c)}><input type="radio" id="{i}" name="{group_name}" value="{n}"{on_}{ev(c)}{ak(c)}>{cap}</label>')
            elif k == 'CommandButton':
                role = button_role(c, asks)
                # 元の Default のボタンは data-default（入力欄で Enter を押すとこれを押す）。開いたまま頼むボタンでも
                dflt = ' data-default' if c.get('default') and role != 'cancel' else ''
                if role == 'ask':
                    cls = ' class="default"' if dflt else ''    # 元の Default は見た目も青い「決定」の形（開いたまま頼むボタンでも）
                    out.append(f'{pad}<button type="button" id="{i}"{cls} data-ask="{n}" data-ctl="{n}"{ev(c)}{dflt}{ak(c)}{box(c)}>{cap}</button>')
                elif role == 'cancel':
                    out.append(f'{pad}<button type="button" id="{i}" data-cancel data-ctl="{n}"{ev(c)}{ak(c)}{box(c)}>{cap}</button>')
                else:
                    cls = ' class="default"' if c['name'] == default else ''
                    dflt = ' data-default' if c['name'] == default else ''
                    out.append(f'{pad}<button type="submit" id="{i}" data-ctl="{n}"{cls}{dflt}{ev(c)}{ak(c)}{box(c)} '
                               f'onclick="this.form.elements[\'{_PRESSED}\'].value=\'{n}\'">{cap}</button>')
            elif k == 'SpinButton':
                horiz = float(c.get('width') or 0) > float(c.get('height') or 0)
                attrs = ''.join(f' data-{a}="{_num(v)}"' for a, v in (('min', c.get('min')), ('max', c.get('max')),
                                                                   ('step', c.get('small_change'))) if v is not None)
                up, down = ('▶', '◀') if horiz else ('▲', '▼')
                out.append(f'{pad}<div class="spin{" h" if horiz else ""}" id="{i}" data-ctl="{n}"{box(c)}>')
                out.append(f'{pad}  <input type="hidden" name="{n}" value="{_num(c.get("value") or 0)}"{attrs}{ev(c)}>')
                dirs = ((up, 1), (down, -1)) if not horiz else ((down, -1), (up, 1))
                out.append(f'{pad}  ' + ''.join(f'<button type="button" data-dir="{d}" tabindex="-1">{g}</button>' for g, d in dirs))
                out.append(f'{pad}</div>')
            elif k == 'Frame':
                out.append(f'{pad}<div class="frame" id="{i}" data-ctl="{n}"{box(c)}>')
                if cap:
                    out.append(f'{pad}  <span class="cap">{cap}</span>')
                out += emit(c['name'], depth + 1)
                out.append(f'{pad}</div>')
            elif k in ('MultiPage', 'TabStrip'):
                pages = c.get('pages') or []
                none = c.get('style') == 2   # fmTabStyleNone: タブを出さない
                strip = k == 'TabStrip'      # ページを持たない（中の欄は元のコードの Change で出し入れする）
                out.append(f'{pad}<div class="mp{" ts" if strip else ""}{" notabs" if none else ""}" id="{i}" data-ctl="{n}"{box(c)}>')
                try:
                    now = int(c.get('value') or 0)
                except (TypeError, ValueError):
                    now = 0
                out.append(f'{pad}  <input type="hidden" name="{n}" value="{now}"{ev(c)}>')
                out.append(f'{pad}  <div class="tabs"{" hidden" if none else ""}>' + ''.join(
                    f'<button type="button" data-tab="{j}">{_esc(p.get("caption") or p["name"], False)}</button>'
                    for j, p in enumerate(pages)) + '</div>')
                for j, p in enumerate([] if strip else pages):
                    out.append(f'{pad}  <div class="mpage" data-page="{j}">')
                    out += emit(p['name'], depth + 2)
                    out.append(f'{pad}  </div>')
                out.append(f'{pad}</div>')
        return out

    iw = _px(info.get('inside_width') or info.get('width') or 300)
    ih = _px(info.get('inside_height') or info.get('height') or 200)
    # 元のフォームの右と下の余りは、そのフォーム自身の左の余白と同じだけ残して詰める（デザイナーで大きめに取った分が空白になる。
    # 右を詰めずに残すと、窓の右が大きく空いた・12/19 実機）
    tops = [c for c in kids.get(None, []) if c.get('visible', True) is not False]
    if tops:
        bottom = max(_px(c.get('top')) + _px(c.get('height')) for c in tops)
        right = max(_px(c.get('left')) + _px(c.get('width')) for c in tops)
        margin = min(_px(c.get('left')) for c in tops)
        if bottom > 0 and ih > bottom + margin:
            ih = bottom + margin
        if right > 0 and iw > right + margin:
            iw = right + margin
    body = emit(None, 2)
    has_tabs = any(uf_kind(c) in ('MultiPage', 'TabStrip') for c in controls)
    style = _theme_style(theme)
    if info.get('back') and (theme or 'standard') == 'standard':   # 元のフォームの地の色（テーマを選んだときはテーマの色）
        style = style.replace('</style>', f"  body, .frame > .cap {{ background: {info['back']}; }}\n</style>")
    z = _theme_zoom(theme)
    doc = ('<!DOCTYPE html>\n<html lang="ja">\n<head>\n<meta charset="UTF-8">\n'
           f'<!-- html-form-from-userform が UserForm の配置から作った（{date.today():%Y-%m-%d}）。欄の name は元のコントロール名 -->\n'
           '<title>' + _esc(title, False) + '</title>\n' + style + '\n</head>\n'
           f'<body data-width="{max(160, round(iw * z))}" data-height="{round(ih * z)}"' + _form_size_attrs(info) + '>\n<form' + (f' data-on="{_esc(on["__form"])}"' if on.get('__form') else '') + '>\n'
           f'  <div class="uf" style="width:{iw}px;height:{ih}px">\n' + '\n'.join(body) + '\n  </div>\n'
           f'  <input type="hidden" name="{_PRESSED}" value="{_esc(default)}">\n'
           '  <div data-message></div>\n</form>\n\n'
           + (_TABS_SCRIPT + '\n' if has_tabs else '')
           + (_SPIN_SCRIPT + '\n' if any(uf_kind(c) == 'SpinButton' for c in controls) else '') + PART_SCRIPT + '\n</body>\n</html>\n')
    return doc, skipped


def event_bodies(code):
    """フォームのコード → {Sub の名前: 中身の行}（Sub と End Sub の行は除く）"""
    out, name, lines = {}, None, []
    for line in (code or '').splitlines():
        if name is None:
            m = re.match(r'\s*(?:Private\s+|Public\s+)?Sub\s+(\w+)\s*\(', line, re.I)
            if m:
                name, lines = m.group(1), []
        elif re.match(r'\s*End\s+Sub\b', line, re.I):
            out[name] = lines
            name = None
        else:
            lines.append(line.rstrip())
    return out


def _commented(lines, pad, head, limit=40):
    if not lines:
        return []
    # 行末の " _" はコメントでも次の行を巴き込む（行の継続）ので、後ろに印を足して切る
    body = [f"{pad}' {head}:"] + [f"{pad}'   {_no_carry(x.strip())}" for x in lines[:limit] if x.strip()]
    if len(lines) > limit:
        body.append(f"{pad}'   …（残り {len(lines) - limit} 行は元のフォームに）")
    return body


def _no_carry(text):
    return text + '（次の行へ続く）' if text == '_' or text.endswith(' _') else text


def _flat(text):
    """1 行の中に置く字（コメント・文字列）: 改行は空白に"""
    return re.sub(r'\s*[\r\n]+\s*', ' ', str(text or '')).strip()


def _vb_assign(target, text, pad):
    """文字を VBA の代入の行にする。改行のある文字（複数行の TextBox）は 1 行ずつ vbCrLf で足す
    （改行のまま書くと文が切れてコンパイルが通らず、1 行につなぐと VBA の行の長さの上限に当たる）"""
    parts = re.split(r'\r\n|\r|\n', str(text))
    return [f'{pad}{target} = {_vb(parts[0])}'] + [f'{pad}{target} = {target} & vbCrLf & {_vb(p)}' for p in parts[1:]]


# ---- 元のフォームのコードを、動く VBA に読み替える（簡単なものだけ・2026-12-18） ----
# 欄の値は 値（開いたまま頼まれたとき・初めの値）か 結果（決定のとき）、欄に書くのは 答え（初めは 値）。
# 読み替えられない行は ' [移せない] で元のまま残し、囲みの行（If・For・With …）なら手続きごとコメントにする。
_PROC_HEAD = re.compile(r'^\s*(?:(Private|Public|Friend)\s+)?(?:Static\s+)?(Sub|Function)\s+(\w+)\s*\(', re.I)
_PROP_HEAD = re.compile(r'^\s*(?:(?:Private|Public|Friend)\s+)?(?:Static\s+)?Property\s+(?:Get|Let|Set)\s', re.I)
_PROC_END = re.compile(r'^\s*End\s+(?:Sub|Function|Property)\b', re.I)
_BLOCK = re.compile(r'^(?:If\b.*\bThen$|ElseIf\b|Else$|End\s+(?:If|Select|With)\b|For\b|Next\b|Do\b|Loop\b'
                    r'|While\b|Wend\b|Select\s+Case\b|Case\b|With\b)', re.I)
_RESERVED = ('値', '答え', '結果', '頼み', '頼みの値')
_MODES = {
    # read: 欄を読む先・write: 欄に書く先・close / focus: 'answer'（答えで頼む）・'drop'（もう閉じている＝要らない）・None（移せない）
    # focus 'value': 開くときに渡す "__focus"（初めに入る欄）
    'init': {'read': '値', 'write': '値', 'close': None, 'focus': 'value', 'msg': False},
    'submit': {'read': '結果', 'write': '結果', 'close': 'drop', 'focus': 'drop', 'msg': False},
    # 頼みの中では、書いた値をすぐ読み直せるように HF_今（答えにあれば答え、無ければ値。元のフォームと同じ）
    'ask': {'read': 'HF_今', 'write': '答え', 'close': 'answer', 'focus': 'answer', 'msg': True},
    'cancel': {'read': None, 'write': None, 'close': 'drop', 'focus': 'drop', 'msg': False},
    'helper': {'read': 'HF_今', 'write': '答え', 'close': 'answer', 'focus': 'answer', 'msg': True},
    'helper_closed': {'read': 'HF_今', 'write': '答え', 'close': 'drop', 'focus': 'drop', 'msg': False},
    # 窓が閉じた後（元の QueryClose・Terminate）: 欄は読めるが、書く先の窓はもう無い
    'closing': {'read': '値', 'write': None, 'close': 'drop', 'focus': 'drop', 'msg': False},
}
# 欄のイベント → HTML のどの時に頼むか（Change は打つたびでなく値が決まったとき。Cancel のあるものは欄に留める）
_FIELD_EVENTS = {'Change': 'change', 'Click': 'change', 'AfterUpdate': 'change', 'BeforeUpdate': 'change',
                 'DblClick': 'dblclick', 'Exit': 'blur', 'Enter': 'focus', 'DropButtonClick': 'click'}
_FIELD_EVENT_KINDS = ('TextBox', 'ComboBox', 'ListBox', 'CheckBox', 'ToggleButton', 'OptionButton', 'MultiPage', 'TabStrip',
                      'SpinButton', 'Label')
_EVENT_WHEN = {'change': '値が決まったとき', 'blur': '欄を離れたとき', 'dblclick': 'ダブルクリックしたとき',
               'focus': '欄に入ったとき', 'click': 'クリックしたとき',
               'contextmenu': '右クリックしたとき', 'mouseenter': 'マウスが窓に乗ったとき',
               'keydown': 'キーを押したとき', 'keyup': 'キーを離したとき', 'keypress': '字を打ったとき'}
# キーのイベント: 元のコードが扱うキーだけを頼む（どのキーでも動くものは、打つたびに Excel に頼むことになるので移さない）
_KEY_EVENTS = {'KeyDown': 'keydown', 'KeyUp': 'keyup', 'KeyPress': 'keypress'}
_VB_KEYS = {'return': 13, 'enter': 13, 'escape': 27, 'tab': 9, 'back': 8, 'space': 32, 'delete': 46, 'insert': 45,
            'up': 38, 'down': 40, 'left': 37, 'right': 39, 'pageup': 33, 'pagedown': 34, 'home': 36, 'end': 35,
            'add': 107, 'subtract': 109, 'multiply': 106, 'divide': 111, 'decimal': 110,
            **{f'f{i}': 111 + i for i in range(1, 17)}, **{chr(c).lower(): c for c in range(65, 91)},
            **{str(i): 48 + i for i in range(10)}, **{f'numpad{i}': 96 + i for i in range(10)}}
# 元の IMEMode → 窓に合わせる日本語入力（'' は合わせない）
_IME_MODES = {'fmimemodenocontrol': '', 'fmimemodeon': 'on', 'fmimemodeoff': 'off', 'fmimemodedisable': 'off',
              'fmimemodehiragana': 'hiragana', 'fmimemodekatakana': 'katakana', 'fmimemodekatakanahalf': 'katakanahalf',
              'fmimemodealphafull': 'alphafull', 'fmimemodealpha': 'off'}
_IME_BY_NUMBER = ['', 'on', 'off', 'off', 'hiragana', 'katakana', 'katakanahalf', 'alphafull', 'off']
# 窓に頼める欄の性質（"名前.性質" で渡す・答える）
_PROPS = ('Caption', 'Enabled', 'Visible', 'Locked', 'BackColor', 'ForeColor', 'Font.Bold', 'Font.Italic', 'Font.Size', 'Font.Name',
          'Left', 'Top', 'Width', 'Height', 'PasswordChar')
# 書いても HTML の窓では変わらない性質（一覧の高さの切り詰め・開いた候補の幅と行数・複数行の欄の捲り棒は、HTML が自分でやる）
_HTML_NOOP_PROPS = ('IntegralHeight', 'ListWidth', 'ScrollBars', 'ListRows')
_PROP_RX = r'(Caption|Enabled|Visible|Locked|BackColor|ForeColor|Font\s*\.\s*(?:Bold|Italic|Size|Name))'
_BOOL_PROPS = ('Enabled', 'Visible', 'Locked', 'Font.Bold', 'Font.Italic')
# コントロールの型（引数・変数の型。MSForms. は付いても付かなくても。ReturnBoolean などは別）
_CTL_TYPE = (r'(?:MSForms\s*\.\s*)?(?:CommandButton|Label|TextBox|ComboBox|ListBox|CheckBox|OptionButton|ToggleButton'
             r'|Frame|MultiPage|Page|Image|SpinButton|ScrollBar|TabStrip|Control|UserForm)\b')
# イベントの名前の書き方（元の手続きが btncancel_click と書いていても、ボタンの名前と同じ形に揃える）
_EVENT_CASE = {e.lower(): e for e in ('Click', 'DblClick', 'Change', 'AfterUpdate', 'BeforeUpdate', 'Enter', 'Exit', 'KeyDown',
                                      'KeyUp', 'KeyPress', 'MouseMove', 'MouseDown', 'MouseUp', 'DropButtonClick',
                                      'Initialize', 'Activate', 'Deactivate', 'QueryClose', 'Terminate')}
# 行ラベル（ErrHandler: など）と紛らわしい語
_NOT_LABELS = {'else', 'end', 'exit', 'next', 'loop', 'resume', 'return', 'stop', 'wend', 'case', 'rem'}


# 複数行の欄の KeyDown の「端で ↑↓ を止める」「行を送る」（MSForms は端で焦点が欄の外へ飛ぶ・読み取りの欄は矢印を送らない）。
# HTML の textarea はもともと端でキーが外へ出ず、読み取り専用でも ↑↓ で捲れる＝どちらも要らない
_EDGE_KEY_RX = re.compile(r'If\s+\w+\s*\.\s*CurLine\s*(?:>=|<=|=|<|>)\s*[^:]+?\s+Then\s+KeyCode\s*=\s*0(?:\s*:\s*Exit\s+Sub)?', re.I)
_SCROLL_PATTERNS = (
    r'(\w+)\s*=\s*\w+\s*\.\s*CurLine\s*[+-]\s*\w+',
    r'If\s+(\w+)\s*[<>]=?\s*(?:0|\w+\s*\.\s*lineCount\s*-\s*1)\s+Then\s+\1\s*=\s*(?:0|\w+\s*\.\s*lineCount\s*-\s*1)',
    r'\w+\s*\.\s*CurLine\s*=\s*\w+')
_PLAIN_KEY_RX = re.compile(r'(?:Select\s+Case\s+(?:KeyCode|KeyAscii)|End\s+Select|Exit\s+Sub|(?:KeyCode|KeyAscii)\s*=\s*0'
                           r'|On\s+Error\b.*|Dim\b.*|Case\b[^:]*(?::\s*(?:\w+\s*=\s*-?\d+|Exit\s+Sub|KeyCode\s*=\s*0)\s*)*)', re.I)


def _is_scroll_line(code):
    """（文字列を印にした）1 行が、複数行の欄の行送り（行 = X.CurLine + 送り・端の切り詰め・X.CurLine = 行）か"""
    return any(re.fullmatch(pat, code.strip(), re.I) for pat in _SCROLL_PATTERNS)


def _is_edge_key(code):
    """（文字列を印にした）1 行が、複数行の欄の端で矢印を止める行か"""
    return bool(_EDGE_KEY_RX.fullmatch(code.strip()))


def _key_lines(body, scroll=False):
    """KeyDown などの中身 → 印にしたコードの行（コメント・端で止める行を除く。scroll なら行送りの行も。中身が空になった Case も除く）"""
    lines = [_mask(ln.strip())[0].strip() for ln in _logical(body)]
    lines = [x for x in lines if x and not x.startswith("'") and not _is_edge_key(x)
             and not (scroll and _is_scroll_line(x))]
    return [x for i, x in enumerate(lines)
            if not (re.fullmatch(r'Case\b[^:]*', x, re.I) and (i + 1 == len(lines) or re.match(r'Case\b|End\s+Select', lines[i + 1], re.I)))]


def _key_trivial(body):
    """KeyDown などが、HTML の窓では要らないものだけ（端で ↑↓ を止める・読み取りの欄の行送り）か"""
    raw = [x for x in (_mask(ln.strip())[0].strip() for ln in _logical(body)) if x and not x.startswith("'")]
    return bool(raw) and any(_is_edge_key(x) or _is_scroll_line(x) for x in raw) and all(
        _PLAIN_KEY_RX.fullmatch(x) for x in _key_lines(body, scroll=True))


def _key_codes(body):
    """KeyDown などの中身 → (扱うキーの番号, ふだんの働きを止めるか)。vbKey〜 と Case の数・条件の数を拾う
    （端で止める行と、その Case だけで中身が空になったものは数えない＝矢印は textarea にそのまま効く）"""
    code = '\n'.join(_key_lines(body))
    found = []
    for m in re.finditer(r'\bvbKey(\w+)', code, re.I):
        k = _VB_KEYS.get(m.group(1).lower())
        if k:
            found.append(k)
    for m in re.finditer(r'^\s*Case\s+([\d\s,]+)$', code, re.I | re.M):
        found += [int(x) for x in re.findall(r'\d+', m.group(1))]
    for m in re.finditer(r'\b(?:KeyCode|KeyAscii)\s*(?:=|<>)\s*(\d+)\b(?=[^\n]*\bThen\b)', code, re.I):
        found.append(int(m.group(1)))
    stop = bool(re.search(r'(?:^|:|\bThen)\s*(?:KeyCode|KeyAscii)\s*=\s*0\b', code, re.I | re.M))
    return sorted({k for k in found if k}), stop


def _key_allow(body):
    """KeyPress の中身が「打てない字は KeyAscii = 0 で捨てる」だけなら、打てる字コードの範囲 [(最小, 最大), ...]（数字だけ・数字と小数点だけの欄など）。違えば None。
    条件式（KeyAscii の比較と And・Or・Not）は字コードごとに評価して範囲にまとめる。Select Case KeyAscii の Case 一覧も同じ"""
    lines = [_mask(ln.strip())[0].strip() for ln in _logical(body)]
    lines = [x for x in lines if x and not x.startswith("'")]
    allowed, zero, seen_if, in_case = None, False, False, None
    for x in lines:
        m = re.fullmatch(r'If\s+(.+?)\s+Then(?:\s+(KeyAscii\s*=\s*0))?', x, re.I)
        c = re.fullmatch(r'Case\s+(.+)', x, re.I)
        if m and not seen_if and in_case is None:
            ok = _key_cond_allowed(m.group(1))
            if ok is None:
                return None
            allowed, seen_if, zero = ok, True, zero or bool(m.group(2))
        elif re.fullmatch(r'Select\s+Case\s+KeyAscii', x, re.I) and allowed is None and in_case is None:
            in_case = set()
        elif c and in_case is not None and re.fullmatch(r'else', c.group(1), re.I):
            allowed, in_case = in_case, False
        elif c and in_case is not None and in_case is not False:
            for part in c.group(1).split(','):
                r = re.fullmatch(r'\s*(\d+)(?:\s+To\s+(\d+))?\s*', part, re.I)
                if not r:
                    return None
                in_case |= set(range(int(r.group(1)), int(r.group(2) or r.group(1)) + 1))
        elif re.fullmatch(r'KeyAscii\s*=\s*0', x, re.I):
            zero = True
        elif not re.fullmatch(r'End\s+(If|Select)|On\s+Error\b.*', x, re.I):
            return None
    if not allowed or not zero:
        return None
    codes = sorted(c for c in allowed if 32 <= c < 127)
    if not codes or any(c > 127 for c in allowed):
        return None     # 画面で表せるのは半角の字コードだけ
    spans = []
    for c in codes:
        if spans and spans[-1][1] == c - 1:
            spans[-1] = (spans[-1][0], c)
        else:
            spans.append((c, c))
    return spans


def _key_cond_allowed(cond):
    """「この条件が真なら字を捨てる」の条件式で、捨てられない字コードの集合（半角 32-126 と全角側の見本 200 で評価）。読めない式は None"""
    toks = re.findall(r'KeyAscii|\d+|<>|<=|>=|[<>=()]|And|Or|Not', cond, re.I)
    if ''.join(toks).replace(' ', '').lower() != re.sub(r'\s+', '', cond).lower():
        return None
    py = {'<>': '!=', '=': '==', 'and': ' and ', 'or': ' or ', 'not': ' not '}
    expr = ' '.join(py.get(t.lower(), t) for t in toks)
    out = set()
    for code in list(range(32, 127)) + [200]:
        try:
            drop = eval(expr.replace('KeyAscii', str(code)), {'__builtins__': {}}, {})
        except Exception:
            return None
        if not drop:
            out.add(code)
    return out


_VB_COLORS = {'vbblack': 0, 'vbred': 255, 'vbgreen': 65280, 'vbyellow': 65535, 'vbblue': 16711680,
              'vbmagenta': 16711935, 'vbcyan': 16776960, 'vbwhite': 16777215}
_HOVER_KINDS = ('CommandButton', 'Label', 'TextBox', 'ComboBox', 'ListBox', 'CheckBox', 'OptionButton', 'ToggleButton')
_HOVER_PROPS = ('BackColor', 'ForeColor', 'Font.Bold', 'Font.Italic', 'Font.Size', 'Font.Name', 'Visible')


def _hover_value(prop, rhs):
    """MouseMove で代入する「定数」を画面に渡す値の字に（色は Excel の数・真偽は 1/0・字の大きさ・名前）。定数でなければ None"""
    r = rhs.strip()
    if prop in ('Font.Bold', 'Font.Italic', 'Visible'):
        return {'true': '1', 'false': '0'}.get(r.lower())
    if prop == 'Font.Name':
        m = re.fullmatch(r'"([^"]*)"', r)
        return m.group(1) if m else None
    if prop == 'Font.Size':
        return r if re.fullmatch(r'\d+(?:\.\d+)?', r) else None
    m = re.fullmatch(r'RGB\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)', r, re.I)
    if m and all(int(x) < 256 for x in m.groups()):
        return str(int(m.group(1)) + int(m.group(2)) * 256 + int(m.group(3)) * 65536)
    m = re.fullmatch(r'&H([0-9A-F]+)&?', r, re.I)
    if m:
        return str(int(m.group(1), 16))
    if re.fullmatch(r'\d+', r):
        return r
    return str(_VB_COLORS[r.lower()]) if r.lower() in _VB_COLORS else None


def _hover_assign(body, owner, canon):
    """MouseMove の中身が「色・太字・字の大きさ・表示を定数に変える」代入だけなら [(欄, 性質, 値), ...]。違えば None
    owner は代入先の名前を省いたとき（`.BackColor = …`）の欄。Me. は付けても付けなくてもよい"""
    out = []
    for ln in _logical(body):
        x = ln.strip()
        if not x or x.startswith("'"):
            continue
        m = re.fullmatch(r'(?:Me\s*\.\s*)?(?:(\w+)\s*)?\.\s*' + _PROP_RX + r'\s*=\s*(.+?)\s*(?:\'.*)?', x, re.I) \
            or re.fullmatch(r'(?:Me\s*\.\s*)?(\w+)\s*\.\s*' + _PROP_RX + r'\s*=\s*(.+?)\s*(?:\'.*)?', x, re.I)
        if not m:
            return None
        name = canon.get((m.group(1) or owner or '').lower())
        prop = next((p for p in _HOVER_PROPS if re.sub(r'\s+', '', m.group(2)).lower() == p.lower()), None)
        val = _hover_value(prop, m.group(3)) if prop else None
        if not name or val is None:
            return None
        out.append((name, prop, val))
    return out or None


def _closes_form(name, procs, kinds):
    """手続き（と、そこから呼ぶフォームの手続き）が窓を閉じる（Unload Me・Me.Hide）か。どのキーでも動く KeyPress でも、
    閉じるものなら頼むのは 1 回で終わるので移せる"""
    helpers = [n for n in procs if not _is_event(n, kinds)]
    seen, todo = set(), [name]
    while todo:
        n = todo.pop()
        if n in seen or n not in procs:
            continue
        seen.add(n)
        body = procs[n]['body']
        if any(re.search(r'\bUnload\s+Me\b|(?<![\w.])Me\s*\.\s*Hide\b|^\s*Hide\s*$', _mask(ln)[0], re.I) for ln in body):
            return True
        todo += _calls(body, [h for h in helpers if h not in seen])
    return False


def _needless(body):
    """MouseMove などが、HTML の窓では要らないものだけ（一覧のホイール・IMEMode の入れ直し）か"""
    lines = [_mask(ln.strip())[0].strip() for ln in _logical(body)]
    lines = [x for x in lines if x and not x.startswith("'")]
    return bool(lines) and all(re.search(r'ホイール|Wheel|IMEMode', x, re.I) or re.fullmatch(r'End\s+If|On\s+Error\b.*', x, re.I)
                               for x in lines)
def _right_click_body(body):
    """MouseUp・MouseDown の中身が「右ボタン（Button = 2）なら〜」だけなら、その〜の行。違えば None"""
    lines = [ln for ln in _logical(body) if ln.strip() and not ln.strip().startswith("'")]
    if not lines:
        return None
    code, _c, strs = _mask(lines[0])
    m = re.fullmatch(r'\s*If\s+Button\s*=\s*2\s+Then(?:\s+(\S.*))?', code.rstrip(), re.I)
    if not m:
        return None
    if m.group(1):          # 1 行の If
        return [_unmask(m.group(1), strs)] if len(lines) == 1 else None
    if len(lines) < 3 or not re.fullmatch(r'\s*End\s+If\s*', lines[-1], re.I):
        return None
    inner = lines[1:-1]
    return None if any(re.match(r'\s*(?:Else|ElseIf)\b', x, re.I) for x in inner) else inner


def _plain_calls_only(body, helpers):
    """中身が、フォームの手続きを呼ぶ行だけ（引数なしか、あっても名前・数だけ）か"""
    lines = [ln.strip() for ln in _logical(body) if ln.strip() and not ln.strip().startswith("'")]
    return bool(lines) and all(re.fullmatch(r'(?:Call\s+)?(\w+)(?:\s*\(\s*\))?', _mask(x)[0].strip(), re.I)
                               and re.fullmatch(r'(?:Call\s+)?(\w+)(?:\s*\(\s*\))?', _mask(x)[0].strip(), re.I).group(1) in helpers
                               for x in lines)


def _headless(proc, body=None):
    """引数を受けない Sub に作り替えた手続き（窓が渡す物が無い MouseUp・MouseMove など）"""
    return {**proc, 'head': re.sub(r'\(.*\)\s*$', '()', proc['head']), 'body': proc['body'] if body is None else body}


_CLOSERS = ('UserForm_QueryClose', 'UserForm_Terminate')


def form_procs(code):
    """フォームのコード → (宣言部の行, {名前: {'scope','kind','name','head','body'}})。Property は飛ばす。
    頭の行の継続（" _"）はつなぐ。中身の行は元のまま"""
    decls, procs, cur, in_prop = [], {}, None, False
    it = iter((code or '').splitlines())
    for line in it:
        if in_prop:
            in_prop = not _PROC_END.match(line)
        elif cur is None:
            if _PROP_HEAD.match(line):
                in_prop = True
                continue
            m = _PROC_HEAD.match(line)
            if not m:
                decls.append(line.rstrip())
                continue
            head = line.rstrip()
            while head == '_' or head.endswith(' _'):
                head = head[:-1].rstrip() + ' ' + next(it, '').strip()
            cur = {'scope': m.group(1) or '', 'kind': m.group(2).capitalize(), 'name': m.group(3),
                   'head': head, 'body': []}
        elif _PROC_END.match(line):
            procs[cur['name']] = cur
            cur = None
        else:
            cur['body'].append(line.rstrip())
    return decls, procs


def _mask(line):
    """1 行 → (文字列を印 \\x00番号\\x00 に替えたコード, 行末のコメント, 文字列の並び)"""
    code, strs, i, n = [], [], 0, len(line)
    while i < n:
        ch = line[i]
        if ch == '"':
            j = i + 1
            while j < n and not (line[j] == '"' and not line.startswith('""', j)):
                j += 2 if line.startswith('""', j) else 1
            strs.append(line[i:j + 1])
            code.append(f'\x00{len(strs) - 1}\x00')
            i = j + 1
        elif ch == "'":
            return ''.join(code), line[i:], strs
        else:
            code.append(ch)
            i += 1
    return ''.join(code), '', strs


def _unmask(code, strs):
    return re.sub(r'\x00(\d+)\x00', lambda m: strs[int(m.group(1))], code)


def _logical(lines):
    """行の継続（末尾の " _"）をつないだ論理行"""
    out, buf = [], None
    for raw in lines:
        s = raw.rstrip() if buf is None else buf + ' ' + raw.strip()
        buf = None
        if s == '_' or s.endswith(' _'):
            buf = s[:-1].rstrip()
            continue
        out.append(s)
    if buf is not None:
        out.append(buf)
    return out


def _logical_groups(lines):
    """行の継続をつないだ論理行と、元の行の組 → [(論理行, [元の行])]（読み替えない行は元の改行のまま写すため）"""
    out, buf, raw = [], None, []
    for r in lines:
        s = r.rstrip() if buf is None else buf + ' ' + r.strip()
        raw.append(r.rstrip())
        buf = None
        if s == '_' or s.endswith(' _'):
            buf = s[:-1].rstrip()
            continue
        out.append((s, raw))
        raw = []
    if buf is not None:
        out.append((buf, raw))
    return out


def _wrap_long(line, width=800):
    """VBA の 1 行は 1023 字まで: 長い行は文字列の外の ' & ' で行の継続に分ける（分けられなければそのまま）"""
    if len(line) <= 900:
        return [line]
    pad = line[:len(line) - len(line.lstrip())]
    code, comment, strs = _mask(line.strip())
    segs, cur = [], ''
    for p in code.rstrip().split(' & '):
        piece = p if not cur else cur + ' & ' + p
        if cur and len(_unmask(piece, strs)) > width:
            segs.append(cur)
            cur = p
        else:
            cur = piece
    segs.append(cur)
    if len(segs) < 2 or len(segs) > 24:
        return [line]
    out = [pad + _unmask(segs[0], strs) + ' & _'] + [pad + '    ' + _unmask(s, strs) + ' & _' for s in segs[1:-1]]
    return out + [pad + '    ' + _unmask(segs[-1], strs) + (' ' + comment if comment else '')]


def _split_top(s, sep):
    """括弧の外の sep で分ける（文字列は印にしてある）。':' は ':=' では切らない"""
    out, depth, cur = [], 0, ''
    for i, ch in enumerate(s):
        depth += (ch == '(') - (ch == ')')
        if ch == sep and depth == 0 and not (sep == ':' and s.startswith(':=', i)):
            out.append(cur)
            cur = ''
        else:
            cur += ch
    return out + [cur]


class _Ctx:
    """読み替えの手がかり: コントロールの名前と種類・オプションボタンの組・使った一覧"""

    def __init__(self, controls, form):
        self.kinds = {c['name']: uf_kind(c) for c in controls if c.get('name')}
        self.canon = {n.lower(): n for n in self.kinds}
        self.groups = {c['name']: (c.get('group') or c.get('parent') or 'option')
                       for c in controls if uf_kind(c) == 'OptionButton'}
        self.form, self.lists, self.alias = form, [], {}
        self.ctl = {c['name']: c for c in controls if c.get('name')}
        self.prop_reads = set()      # 読んだ欄の性質 (名前, Caption など)。開くときに元のフォームの値を控えに入れる
        self.noop = False            # 今の行に「HTML では変わらない性質」の書き込みがあった（行ごと消すときの訳）
        self.size = {}               # 元のフォームの外寸 {'Height': pt, 'Width': pt}（Me.Height・Me.Width を読むときの初めの値）
        self.title = ''              # 元のフォームの Caption（Me.Caption を読むときの初めの値）
        self.children = {}           # このフォームが呼ぶ別のフォーム {小文字の名前: {'name','module','macro','ctl','pubs'}}（HTML にして呼ぶ）
        self.child_used = False      # 呼ぶ窓へ渡す初めの値の置き場（HF_持ち込み）を使った
        self.pages = []              # タブ・ページの一覧（X.Pages・X.Tabs）を使う MultiPage・TabStrip
        # 列のある一覧（ColumnCount が 2 以上）。コードに List(行, 列) があれば userform_macro が足す
        self.multi = {c['name'] for c in controls if (c.get('columns') or 1) > 1}
        alt = '|'.join(re.escape(n) for n in sorted(self.kinds, key=len, reverse=True)) or '(?!)'
        pre = r'(?:(?:Me|' + re.escape(form) + r')\s*\.\s*)?'
        self.ref = re.compile(r'(?<![\w.])' + pre + r'(' + alt + r')(?!\w)(?:\s*\.\s*(\w+))?', re.I)
        self.stmt_ref = re.compile(r'^' + pre + r'(' + alt + r')(?!\w)', re.I)

    def child_rx(self):
        """呼ぶ別のフォームの名前（なければ None）"""
        return '|'.join(re.escape(c['name']) for c in sorted(self.children.values(), key=lambda c: -len(c['name']))) or None

    def use_list(self, name):
        if name not in self.lists:
            self.lists.append(name)

    def use_pages(self, name):
        if name not in self.pages:
            self.pages.append(name)


def _paren_end(code, j):
    """code[j] の '(' に対する ')' の位置（無ければ -1。文字列は印にしてある）"""
    depth = 0
    for k in range(j, len(code)):
        if code[k] == '(':
            depth += 1
        elif code[k] == ')':
            depth -= 1
            if depth == 0:
                return k
    return -1


def _page_exprs(code, ctx, mode, why, keep):
    """式の中のタブ・ページの一覧を読む所（X.Pages.Count・X.Tabs(i).Caption・X.Pages("名").Index・.Name）を、
    マクロが持つ X_頁名・X_頁題（名前と見出しの並び）を読む式に。読み替えた式は印 \\x03番号\\x03 にして keep に置く
    （後の欄の読み替えが、入れた "名前" をもう一度読まないように）"""
    rx = re.compile(r'(?<![\w.])(?:(?:Me|' + re.escape(ctx.form) + r')\s*\.\s*)?(\w+)\s*\.\s*(Pages|Tabs)\b', re.I)
    out, pos = [], 0
    while True:
        m = rx.search(code, pos)
        if not m:
            break
        name = ctx.canon.get(m.group(1).lower())
        after = code[m.end():]
        expr, end = None, m.end()
        if name and ctx.kinds.get(name) in ('MultiPage', 'TabStrip'):
            cnt = re.match(r'\s*\.\s*Count\b', after, re.I)
            if cnt:
                expr, end = f'HF_頁の数({name}_頁名)', m.end() + cnt.end()
            elif re.match(r'\s*\(', after):
                j = m.end() + after.index('(')
                e = _paren_end(code, j)
                tail = re.match(r'\s*\.\s*(Index|Caption|Name)\b', code[e + 1:], re.I) if e > 0 else None
                if tail:
                    arg, w = _tr_expr(code[j + 1:e], ctx, mode)
                    if w:
                        why.append(w)
                    idx = f'HF_頁の番号({name}_頁名, {arg})'
                    expr = {'index': idx, 'caption': f'CStr({name}_頁題({idx}))',
                            'name': f'CStr({name}_頁名({idx}))'}[tail.group(1).lower()]
                    end = e + 1 + tail.end()
        if expr is None:
            out.append(code[pos:m.end()])
            pos = m.end()
            continue
        ctx.use_pages(name)
        keep.append(expr)
        out.append(code[pos:m.start()] + f'\x03{len(keep) - 1}\x03')
        pos = end
    return ''.join(out) + code[pos:]


def _page_stmt(name, coll, rest, ctx, mode):
    """タブ・ページの一覧を書く文（X.Tabs.Clear・X.Tabs.Add 名, 見出し・X.Tabs(i).Caption = …）→ (新しい文, 訳)。
    マクロが持つ並びを書き換え、開いている窓には "X.Tabs"（見出しを Chr(31) でつないだ物）で頼む"""
    if mode['focus'] == 'drop':
        return None, None
    ctx.use_pages(name)
    w = mode['write']
    send = f': {w}("{name}.Tabs") = Join({name}_頁題, Chr(31))' if w else ''
    strip = ctx.kinds[name] == 'TabStrip'
    if re.fullmatch(r'\.\s*Clear', rest, re.I):
        if not strip:
            return None, 'マルチページのページは足し引きできない（中の欄ごと作るのは HTML では写せない）'
        return f'{name}_頁名 = Array(): {name}_頁題 = Array()' + send, None
    add = re.fullmatch(r'\.\s*Add\b\s*(.*)', rest, re.I)
    if add:
        if not strip:
            return None, 'マルチページのページは足し引きできない（中の欄ごと作るのは HTML では写せない）'
        a = add.group(1).strip()
        if a.startswith('(') and _paren_end(a, 0) == len(a) - 1:
            a = a[1:-1]
        args = [x.strip() for x in _split_top(a, ',')] if a else []
        if not 1 <= len(args) <= 2:
            return None, f'{name}.Tabs.Add の引数（名前と見出しの 2 つまで）が読み替えられない'
        nm, w1 = _tr_expr(args[0], ctx, mode)
        cap, w2 = _tr_expr(args[-1], ctx, mode)
        return (f'HF_頁を足す {name}_頁名, {name}_頁題, CStr({nm}), CStr({cap})' + send,
                '・'.join(x for x in (w1, w2) if x) or None)
    if rest.startswith('('):
        e = _paren_end(rest, 0)
        tail = re.fullmatch(r'\s*\.\s*Caption\s*=\s*(.+)', rest[e + 1:], re.I) if e > 0 else None
        if tail:
            idx, w1 = _tr_expr(rest[1:e], ctx, mode)
            rhs, w2 = _tr_expr(tail.group(1), ctx, mode)
            return (f'{name}_頁題(HF_頁の番号({name}_頁名, {idx})) = CStr({rhs})' + send,
                    '・'.join(x for x in (w1, w2) if x) or None)
    return None, f'{name}.{coll} のこの使い方は読み替えられない（数・見出し・番号・名前・Add・Clear だけ）'


def _list_cells(code, ctx, mode, why):
    """式の中の 名前.List(行, 列)（列のある一覧は 1 つの引数も）→ HF_列(名前_並び(行), 列)"""
    out, pos = [], 0
    for m in ctx.ref.finditer(code):
        if m.start() < pos or (m.group(2) or '').lower() != 'list':
            continue
        j = m.end()
        while j < len(code) and code[j] == ' ':
            j += 1
        k = _paren_end(code, j) if j < len(code) and code[j] == '(' else -1
        if k < 0:
            continue
        name = ctx.canon[m.group(1).lower()]
        args = _split_top(code[j + 1:k], ',')
        if not (len(args) == 2 or (len(args) == 1 and name in ctx.multi)):
            continue
        ctx.use_list(name)
        row, w1 = _tr_expr(args[0].strip(), ctx, mode)
        col, w2 = _tr_expr(args[1].strip(), ctx, mode) if len(args) == 2 else ('0', None)
        why += [w for w in (w1, w2) if w]
        out.append(code[pos:m.start()] + f'HF_列({name}_並び({row}), {col})')
        pos = k + 1
    out.append(code[pos:])
    return ''.join(out)


def _tr_expr(code, ctx, mode):
    """式の中のコントロールを読み替える → (新しいコード, 読み替えられない訳 or None)。code は文字列を印にしたもの"""
    why = []
    read = mode['read']

    def rep(m):
        name, prop = ctx.canon[m.group(1).lower()], (m.group(2) or '').lower()
        k = ctx.kinds[name]
        if k in ('ListBox', 'ComboBox'):
            if prop == 'list':
                ctx.use_list(name)
                return f'{name}_並び'
            if prop == 'listcount':
                ctx.use_list(name)
                return f'HF_件数({name}_並び)'
            if prop == 'listindex':
                ctx.use_list(name)
                return f'{name}_選び'
        if prop in ('caption', 'tag', 'enabled', 'visible', 'locked'):
            # 欄の性質を読む: この窓で書いた物（控え）、無ければ元のフォームで決めてあった物
            p = {'caption': 'Caption', 'tag': 'Tag', 'enabled': 'Enabled', 'visible': 'Visible', 'locked': 'Locked'}[prop]
            ctx.prop_reads.add((name, p))
            return f'HF_性質("{name}.{p}")' if p in ('Caption', 'Tag') else f'(HF_性質("{name}.{p}") = "1")'
        if prop not in ('', 'value', 'text'):
            why.append(f'{m.group(0)} は HTML の窓では読み書きできない')
            return m.group(0)
        if k == 'ListBox':
            ctx.use_list(name)
            return f'HF_項目({name}_並び, {name}_選び)'
        if k in ('MultiPage', 'TabStrip') and read is not None:    # 今のページ（タブ・0 始まり）
            return f'CLng("0" & {read}("{name}"))'
        if k == 'SpinButton' and read is not None:                 # スピンの今の値（マイナスもある）
            return f'CLng(Val({read}("{name}")))'
        if read is None:
            why.append(f'{name} を閉じた後に読んでいる（窓が閉じたら欄の値は無い）')
            return m.group(0)
        if k in ('TextBox', 'ComboBox'):
            return f'CStr({read}("{name}"))'
        if k in ('CheckBox', 'ToggleButton'):
            return f'({read}("{name}") = "1")'
        if k == 'OptionButton':
            return f'({read}("{ctx.groups[name]}") = "{name}")'
        why.append(f'{name}（{k or "不明"}）は値を持たない')
        return m.group(0)

    def title(_m):   # 窓の題（元の Me.Caption）は窓の題の控えを読む
        ctx.prop_reads.add(('__title', 'Caption'))
        return 'HF_性質("__title")'

    code = re.sub(r'(?<![\w.])(?:Me|' + re.escape(ctx.form) + r')\s*\.\s*Caption(?!\w)', title, code, flags=re.I)
    keep = []
    def form_size(m):       # 窓の大きさ（元の Me.Height・Me.Width）は、窓の大きさの控えを読む
        p = m.group(1).capitalize()
        ctx.prop_reads.add(('__form', p))
        keep.append(f'Val(HF_性質("_form.{p}"))')
        return f'\x03{len(keep) - 1}\x03'
    code = re.sub(r'(?<![\w.])(?:Me|' + re.escape(ctx.form) + r')\s*\.\s*(Height|Width)(?!\w)', form_size, code, flags=re.I)
    if ctx.children:     # 呼んだフォームの Public な変数を読む（決定・入力値 など）は、HTML にした窓のモジュールの変数を読む
        def child_pub(m):
            c = ctx.children[m.group(1).lower()]
            pub = next((x for x in c['pubs'] if x.lower() == m.group(2).lower()), None)
            if not pub:
                return m.group(0)
            keep.append(f"{c['module']}.{pub}")
            return f'\x03{len(keep) - 1}\x03'
        code = re.sub(r'(?<![\w.])(' + ctx.child_rx() + r')\s*\.\s*(\w+)(?!\w)', child_pub, code, flags=re.I)
    code = _page_exprs(code, ctx, mode, why, keep)
    out = ctx.ref.sub(rep, _list_cells(code, ctx, mode, why))
    out = re.sub(r'\x03(\d+)\x03', lambda m: keep[int(m.group(1))], out)
    if re.search(r'(?<![\w.])Me(?!\w)', out, re.I):
        why.append('Me（フォームそのもの）を使っている')
    elif re.search(r'(?<![\w.])' + re.escape(ctx.form) + r'(?!\w)', out):
        why.append(f'フォーム {ctx.form} そのものを使っている')
    if re.search(r'(?<![\w.])Controls\s*\(', out, re.I):
        why.append('Controls(名前) は名前が決まらないので読み替えられない')
    if ctx.alias:
        hit = re.search(r'(?<![\w.])(?:' + '|'.join(map(re.escape, ctx.alias.values())) + r')\s*\.\s*\w+', out, re.I)
        if hit:
            why.append(f'{hit.group(0)}（コントロールを入れた変数の性質）は読めない')
    return out, ('・'.join(why) or None)


def _controls_call(s, ctx):
    """頭が Me.Controls(式)（Controls(式)・フォーム名.Controls(式)）なら → (式, 閉じ括弧の次の位置)。でなければ None"""
    m = re.match(r'(?:(?:Me|' + re.escape(ctx.form) + r')\s*\.\s*)?Controls\s*\(', s, re.I)
    if not m:
        return None
    e = _paren_end(s, m.end() - 1)
    return (s[m.end():e], e + 1) if e > 0 else None


def _dyn_target(s, ctx, mode):
    """文の頭が、名前を式で決める欄（Me.Controls(式)・コントロールを入れた変数）なら → (名前の式, 残り, 訳)。でなければ None"""
    c = _controls_call(s, ctx)
    if c:
        expr, why = _tr_expr(c[0], ctx, mode)
        return f'CStr({expr})', s[c[1]:].strip(), why
    m = re.match(r'(\w+)(?=\s*\.)', s)
    if m and m.group(1).lower() in ctx.alias:
        return ctx.alias[m.group(1).lower()], s[m.end():].strip(), None
    return None


def _prop_write(key, p_raw, rhs_raw, ctx, mode):
    """欄の性質の書き込み → 答え("名前.性質") = 値。key は名前の式（"txt名" の字面か、名前の入った式）"""
    if mode['focus'] == 'drop':
        return None, None
    p = re.sub(r'\s+', '', p_raw)
    p = next(x for x in _PROPS if x.lower() == p.lower())
    rhs, why = _tr_expr(rhs_raw, ctx, mode)
    val = f'IIf({rhs}, "1", "0")' if p in _BOOL_PROPS else f'CStr({rhs})'
    k = f'"{key[1:-1]}.{p}"' if key.startswith('"') else f'{key} & ".{p}"'
    w = mode['write']
    # 書いた性質は控えにも残す（元のフォームと同じく、後で .Caption などを読み直せる）
    return f'{w}({k}) = {val}: HF_性質札.Item({k}) = {w}({k})', why


def _tag_write(key, rhs_raw, ctx, mode):
    """元の .Tag = 値（欄に持たせる覚え書き）は、窓には渡さず性質の控えにだけ置く"""
    rhs, why = _tr_expr(rhs_raw, ctx, mode)
    k = f'"{key[1:-1]}.Tag"' if key.startswith('"') else f'{key} & ".Tag"'
    return f'HF_性質札.Item({k}) = CStr({rhs})', why


def _child_stmt(s, ctx, mode):
    """別のフォームを呼ぶ文（F.Show・Unload F・F.StartUpPosition = …・F.欄.Caption = …）→ (新しい文 or None（要らない）, 訳)。
    呼ぶ文でなければ None。呼ばれたフォームは HTML にしてあるので、その開くマクロを呼ぶ（初めの値は HF_持ち込み で渡す）"""
    rx = ctx.child_rx()
    m = re.fullmatch(r'(?:Unload|Load)\s+(' + rx + r')', s, re.I)
    if m:
        return None, None
    m = re.match(r'(' + rx + r')\s*\.\s*(.*)$', s, re.I)
    if not m:
        return None
    c, rest = ctx.children[m.group(1).lower()], m.group(2).strip()
    if re.fullmatch(r'Show(?:\s+\w+)?', rest, re.I):
        ctx.child_used = True
        return f"{c['module']}.{c['macro']} HF_持ち込み(True)", None
    if re.fullmatch(r'(?:StartUpPosition|Top|Left|Width|Height)\s*=\s*.+', rest, re.I):
        ctx.noop = True          # 窓の位置・大きさは Edge が決める
        return None, None
    f = re.fullmatch(r'(\w+)\s*\.\s*(\w+(?:\s*\.\s*\w+)?)\s*(?:=\s*(.+))?', rest, re.I)
    name = next((n for n in c['ctl'] if f and n.lower() == f.group(1).lower()), None)
    if not f or not name:
        return None
    prop, rhs_raw = re.sub(r'\s+', '', f.group(2)), f.group(3)
    kind = c['ctl'][name]
    if prop.lower() == 'setfocus' and rhs_raw is None:
        ctx.child_used = True
        return f'HF_持ち込み().Item("__focus") = "{name}"', None
    if rhs_raw is None:
        return None
    rhs, why = _tr_expr(rhs_raw, ctx, mode)
    p = next((x for x in _PROPS if x.lower() == prop.lower() and x not in ('Left', 'Top', 'Width', 'Height')), None)
    ctx.child_used = True
    if p:
        val = f'IIf({rhs}, "1", "0")' if p in _BOOL_PROPS else f'CStr({rhs})'
        return f'HF_持ち込み().Item("{name}.{p}") = {val}', why
    if prop.lower() in ('value', 'text') and kind in ('TextBox', 'ComboBox'):
        return f'HF_持ち込み().Item("{name}") = {rhs}', why
    if prop.lower() in ('value', 'text') and kind in ('CheckBox', 'ToggleButton'):
        return f'HF_持ち込み().Item("{name}") = IIf({rhs}, "1", "0")', why
    ctx.child_used = False
    return s, f'呼ぶフォーム {c["name"]} の {name}.{prop}（{kind}）は初めの値に読み替えられない'


def _tr_stmt(st, ctx, mode):
    """コロンで分けた文 1 つ → (新しい文 or None（もう要らない）, 訳 or None)"""
    s = st.strip()
    if not s:
        return st, None
    form = re.escape(ctx.form)
    if ctx.children:
        done = _child_stmt(s, ctx, mode)
        if done is not None:
            return done
    if re.fullmatch(r'Unload\s+(?:Me|' + form + r')|(?:(?:Me|' + form + r')\s*\.\s*)?Hide', s, re.I):
        if mode['close'] == 'answer':
            return '答え("__close") = "1"', None
        if mode['close'] == 'drop':
            return None, None
        return st, '開くときに閉じる手は移せない'
    if re.fullmatch(r'(?:(?:Me|' + form + r')\s*\.\s*(?:Left|Top|StartUpPosition)\s*=\s*.+'
                    r'|SaveSetting\b.*(?<![\w.])(?:Me|' + form + r')\s*\.\s*(?:Left|Top)\b.*)', s, re.I):
        ctx.noop = True          # 窓の位置は Edge が決める（置く・覚える手は要らない）
        return None, None
    sz = re.fullmatch(r'(?:Me|' + form + r')\s*\.\s*(Height|Width)\s*=\s*(.+)', s, re.I)
    if sz:       # 窓の大きさ。窓がもう無ければ要らない
        if mode['focus'] == 'drop' or mode['write'] is None:
            return None, None
        rhs, why = _tr_expr(sz.group(2), ctx, mode)
        w, p = mode['write'], sz.group(1).capitalize()
        return f'{w}("_form.{p}") = CStr({rhs}): HF_性質札.Item("_form.{p}") = {w}("_form.{p}")', why
    cap = re.fullmatch(r'(?:Me|' + form + r')\s*\.\s*Caption\s*=\s*(.+)', s, re.I)
    if cap:      # 窓の題（元の Me.Caption = …）。窓がもう無ければ要らない
        if mode['focus'] == 'drop' or mode['write'] is None:
            return None, None
        rhs, why = _tr_expr(cap.group(1), ctx, mode)
        w = mode['write']
        return f'{w}("__title") = CStr({rhs}): HF_性質札.Item("__title") = {w}("__title")', why
    pg = re.match(r'(?:(?:Me|' + form + r')\s*\.\s*)?(\w+)\s*\.\s*(Pages|Tabs)\b\s*(.*)$', s, re.I)
    if pg and ctx.kinds.get(ctx.canon.get(pg.group(1).lower(), '')) in ('MultiPage', 'TabStrip'):
        new, why = _page_stmt(ctx.canon[pg.group(1).lower()], pg.group(2), pg.group(3).strip(), ctx, mode)
        return (st, why) if why else (new, None)
    dyn = _dyn_target(s, ctx, mode)
    if dyn:     # Me.Controls("btn" & i).Caption = … ・Set した変数.BackColor = … は "名前.性質" を式で組む
        key, rest_d, why0 = dyn
        if why0:
            return st, why0
        if re.fullmatch(r'\.\s*SetFocus', rest_d, re.I):
            if mode['focus'] == 'drop':
                return None, None
            if mode['focus'] in ('answer', 'value'):
                return f'{"答え" if mode["focus"] == "answer" else mode["write"]}("__focus") = {key}', None
            return st, '初めの焦点は画面が決める（SetFocus は移せない）'
        pr = re.fullmatch(r'\.\s*' + _PROP_RX + r'\s*=\s*(.+)', rest_d, re.I)
        if pr:
            return _prop_write(key, pr.group(1), pr.group(2), ctx, mode)
        tg = re.fullmatch(r'\.\s*Tag\s*=\s*(.+)', rest_d, re.I)
        if tg:
            return _tag_write(key, tg.group(1), ctx, mode)
        return st, '名前を式で決める欄（Controls(…)・コントロールを入れた変数）は、性質（Caption・Enabled・Visible・色・Font）と SetFocus だけ読み替える'
    sa = re.fullmatch(r'Set\s+(\w+)\s*=\s*(.+)', s, re.I)
    if sa and sa.group(1).lower() in ctx.alias:    # コントロールを入れる変数には名前（文字列）を入れる
        var, v = ctx.alias[sa.group(1).lower()], sa.group(2).strip()
        if v.lower() == 'nothing':
            return f'{var} = ""', None
        m2 = ctx.stmt_ref.match(v)
        if m2 and m2.end() == len(v):
            return f'{var} = "{ctx.canon[m2.group(1).lower()]}"', None
        c2 = _controls_call(v, ctx)
        if c2 and c2[1] == len(v):
            expr, why = _tr_expr(c2[0], ctx, mode)
            return f'{var} = CStr({expr})', why
        return st, f'{var} にコントロールでない物を入れている'
    m = ctx.stmt_ref.match(s)
    name = ctx.canon[m.group(1).lower()] if m else None
    rest = s[m.end():].strip() if m else ''
    k = ctx.kinds.get(name)
    if name and re.fullmatch(r'\.\s*SetFocus', rest, re.I):
        if mode['focus'] == 'answer':
            return f'答え("__focus") = "{name}"', None
        if mode['focus'] == 'drop':
            return None, None
        if mode['focus'] == 'value':
            return f'{mode["write"]}("__focus") = "{name}"', None
        return st, '初めの焦点は画面が決める（SetFocus は移せない）'
    ime = re.fullmatch(r'\.\s*IMEMode\s*=\s*(\w+)', rest, re.I) if name else None
    if ime:
        v = ime.group(1).lower()
        v = _IME_BY_NUMBER[int(v)] if v.isdigit() and int(v) < len(_IME_BY_NUMBER) else _IME_MODES.get(v)
        if v is None:
            return st, f'IMEMode の値 {ime.group(1)} が分からない'
        if not v or mode['focus'] in ('drop', None):
            return None, None
        # 日本語入力は Excel が窓に合わせる（開くときは 値、開いたままなら 答え）。欄ごとでなく窓ごと
        return f'{mode["write"]}("__ime") = "{v}"', None
    if name and k in ('MultiPage', 'TabStrip') and re.fullmatch(r'\.\s*Style\s*=\s*.+', rest, re.I):
        ctx.noop = True          # タブの見た目（帯を隠して自前のタブを並べる等）は HTML のタブの帯が受け持つ
        return None, None
    if name and re.fullmatch(r'\.\s*(?:' + '|'.join(_HTML_NOOP_PROPS) + r')\s*=\s*.+', rest, re.I):
        ctx.noop = True          # HTML では変わらない性質（一覧の高さの切り詰めなど）は要らない
        return None, None
    geo = re.fullmatch(r'\.\s*(Left|Top|Width|Height|PasswordChar)\s*=\s*(.+)', rest, re.I) if name else None
    if geo:      # 位置・大きさ（pt）と伏せ字は "名前.性質" で窓に頼む
        return _prop_write(f'"{name}"', geo.group(1), geo.group(2), ctx, mode)
    prop = re.fullmatch(r'\.\s*' + _PROP_RX + r'\s*=\s*(.+)', rest, re.I) if name else None
    if prop:   # 欄の性質は "名前.性質" で窓に頼む（窓がもう無ければ要らない）
        return _prop_write(f'"{name}"', prop.group(1), prop.group(2), ctx, mode)
    tag = re.fullmatch(r'\.\s*Tag\s*=\s*(.+)', rest, re.I) if name else None
    if tag:
        return _tag_write(f'"{name}"', tag.group(1), ctx, mode)
    sel = re.fullmatch(r'\.\s*Sel(Start|Length)\s*=\s*(.+)', rest, re.I) if name else None
    if sel and k in ('TextBox', 'ComboBox'):
        if mode['focus'] == 'drop':
            return None, None
        if mode['focus'] is None:
            return st, '選ぶ所は開いている窓にしか頼めない'
        rhs, why = _tr_expr(sel.group(2), ctx, mode)
        w = mode['write']
        return f'{w}("__sel") = "{name}": {w}("__sel{sel.group(1).lower()}") = {rhs}', why
    if name and re.match(r'\.\s*IMEMode\b', rest, re.I):
        return st, 'Edge の HTML には IME を切り替える手が無い（字の種類は人が切り替える）'
    mb = re.fullmatch(r'(?:Call\s+)?MsgBox\b\s*(.*)', s, re.I)
    if mb and mode['msg']:
        args = mb.group(1).strip()
        if args.startswith('(') and args.endswith(')') and len(_split_top(args[1:-1], ')')) == 1:
            args = args[1:-1]
        parts = _split_top(args, ',')
        btn = parts[1] if len(parts) > 1 else ''
        if not re.search(r'vb(?:YesNo|OKCancel|RetryCancel|AbortRetryIgnore)', btn, re.I):
            key = '__error' if re.search(r'vb(?:Exclamation|Critical)', btn, re.I) else '__message'
            prompt, why = _tr_expr(parts[0].strip(), ctx, mode)
            return f'答え("{key}") = {prompt}', why
    if name and k in ('ListBox', 'ComboBox') and re.match(r'\.\s*List\s*\(', rest, re.I):
        # 元の List(行, 列) = 値（列のある一覧は List(行) = 値 も）→ その行の列を置き替える
        j = rest.index('(')
        e = _paren_end(rest, j)
        tail = re.fullmatch(r'\s*=\s*(.+)', rest[e + 1:]) if e > 0 else None
        args = _split_top(rest[j + 1:e], ',') if tail else []
        if tail and (len(args) == 2 or (len(args) == 1 and name in ctx.multi)):
            ctx.use_list(name)
            row, w1 = _tr_expr(args[0].strip(), ctx, mode)
            col, w2 = _tr_expr(args[1].strip(), ctx, mode) if len(args) == 2 else ('0', None)
            rhs, w3 = _tr_expr(tail.group(1), ctx, mode)
            return (f'{name}_並び({row}) = HF_列を置く({name}_並び({row}), {col}, {rhs})',
                    '・'.join(w for w in (w1, w2, w3) if w) or None)
    if name and k in ('ListBox', 'ComboBox'):
        op = re.fullmatch(r'\.\s*(AddItem|RemoveItem|Clear)\b\s*(.*)', rest, re.I)
        if op:
            ctx.use_list(name)
            verb, arg = op.group(1).lower(), op.group(2).strip()
            if verb == 'clear':
                return (f'{name}_並び = Array(): {name}_選び = -1', None) if not arg else (st, 'Clear に引数がある')
            if not arg or len(_split_top(arg, ',')) > 1:
                return st, f'{verb} の形（引数が無い・2 つ以上）が読み替えられない'
            arg, why = _tr_expr(arg, ctx, mode)
            fn = 'HF_足す' if verb == 'additem' else 'HF_外す'
            return f'{name}_並び = {fn}({name}_並び, {arg})', why
        sel = re.fullmatch(r'\.\s*Selected\s*\((.+)\)\s*=\s*True', rest, re.I)
        if sel:
            ctx.use_list(name)
            idx, why = _tr_expr(sel.group(1), ctx, mode)
            return f'{name}_選び = {idx}', why
    lim = re.fullmatch(r'\.\s*(Min|Max|SmallChange)\s*=\s*(.+)', rest, re.I) if name and k == 'SpinButton' else None
    if lim:      # スピンの増減の範囲をコードで決めている。画面に "名前.Min" で渡す
        if mode['focus'] == 'drop':
            return None, None
        if mode['write'] is None:
            return st, f'{name} に閉じた後で書いている（窓はもう無い）'
        rhs, why = _tr_expr(lim.group(2), ctx, mode)
        pn = next(x for x in ('Min', 'Max', 'SmallChange') if x.lower() == lim.group(1).lower())
        return f'{mode["write"]}("{name}.{pn}") = CStr({rhs})', why
    asg = re.fullmatch(r'(?:\.\s*(?:Value|Text))?\s*=\s*(.+)', rest, re.I) if name else None
    if asg:
        rhs, why = _tr_expr(asg.group(1), ctx, mode)
        w = mode['write']
        if k == 'ListBox':
            ctx.use_list(name)
            return f'{name}_選び = HF_位置({name}_並び, CStr({rhs}))', why
        if w is None:
            return st, f'{name} に閉じた後で書いている（窓はもう無い）'
        if k in ('TextBox', 'ComboBox'):
            return f'{w}("{name}") = {rhs}', why
        if k in ('CheckBox', 'ToggleButton'):
            return f'{w}("{name}") = IIf({rhs}, "1", "0")', why
        if k == 'OptionButton' and rhs.strip().lower() == 'true':
            return f'{w}("{ctx.groups[name]}") = "{name}"', why
        if k in ('MultiPage', 'TabStrip', 'SpinButton'):
            return f'{w}("{name}") = CStr({rhs})', why
        return st, f'{name}（{k or "不明"}）への書き込みは読み替えられない'
    return _tr_expr(st, ctx, mode)


def _tr_line(line, ctx, mode):
    """論理行 1 本 → (新しい行, 訳 or None)。訳があれば行は元のまま返す"""
    pad = line[:len(line) - len(line.lstrip())]
    code, comment, strs = _mask(line.strip())
    if not code.strip():
        return line, None
    if _is_edge_key(code):      # 複数行の欄の端で ↑↓ を止める行（textarea は端でキーが外へ出ない）
        return f"{pad}' （元: {line.strip()}）← HTML の窓では要らない（複数行の欄は端でキーが外へ出ない）", None
    lab = re.match(r'(\w+):(?!=)\s*(.*)$', code.strip())
    if lab and lab.group(1).lower() not in _NOT_LABELS and lab.group(1).lower() not in ctx.canon:
        # 行ラベル（On Error GoTo の飛び先）はそのまま。続きの文があればそちらを読み替える
        if not lab.group(2).strip():
            return line, None
        new, why = _tr_line(pad + _unmask(lab.group(2), strs) + (' ' + comment if comment else ''), ctx, mode)
        return (line, why) if why else (f'{pad}{lab.group(1)}: {new.strip()}', None)
    if re.match(r'\s*With\b', code, re.I) and (ctx.ref.search(code) or re.search(r'\bMe\b', code, re.I)):
        return line, 'With でコントロールやフォームを囲んでいる（中の .名前 が読み替えられない）'
    parts = _split_top(code, ':')
    cut = next((j for j, p in enumerate(parts) if j and re.match(r'If\s+.+?\s+Then\s+\S', p.strip(), re.I)), 0)
    if cut and not re.match(r'If\b', code.strip(), re.I):
        # 「文: If 条件 Then 文: 文」は、If から後ろが全部 If の中（前の文と分けて読み替える）
        a, wa = _tr_line(pad + _unmask(':'.join(parts[:cut]), strs).strip(), ctx, mode)
        b, wb = _tr_line(pad + _unmask(':'.join(parts[cut:]), strs).strip() + (' ' + comment if comment else ''), ctx, mode)
        why = '・'.join(w for w in (wa, wb) if w) or None
        if why:
            return line, why
        keep = [x.strip() for x in (a, b) if not x.strip().startswith("'")]
        return (pad + ': '.join(keep)) if keep else a, None
    head, rest = '', code
    m = re.match(r'(If\s+.+?\s+Then)\s+(\S.*)$', code, re.I)           # 1 行の If
    whys = []
    ctx.noop = False
    if m:
        head, why = _tr_expr(m.group(1), ctx, mode)
        whys.append(why)
        rest = m.group(2)
    parts = []
    branches = re.split(r'\s+Else\s+', rest, flags=re.I) if m else [rest]
    for part in branches:
        stmts = []
        for st in _split_top(part, ':'):
            new, why = _tr_stmt(st, ctx, mode)
            whys.append(why)
            if new is not None:
                stmts.append(new.strip())
        if not stmts:
            # 文ごと要らない（窓はもう閉じているか、HTML では変わらない性質）。1 行の If は、枝が 1 つで条件に呼び出しが
            # 無い（消しても何も起きなくならない）ときだけ行ごと消す（If m閉じ要求 Then Unload Me など）
            if not m or (len(branches) == 1 and '(' not in m.group(1)):
                because = 'HTML の窓では要らない' if ctx.noop else '窓はもう閉じているので要らない'
                return f"{pad}' （元: {line.strip()}）← {because}", None
            whys.append('1 行の If の中が、もう閉じた窓への手だけになる')
        parts.append(': '.join(s for s in stmts if s))
    why = '・'.join(w for w in whys if w) or None
    if why:
        return line, why
    new = (head + ' ' if head else '') + ' Else '.join(parts)
    if new.strip() == code.strip():
        return line, None
    return pad + _unmask(new, strs) + (' ' + comment if comment else ''), None


def _tr_body(lines, ctx, mode):
    """手続きの中身 → (読み替えた行 or None（手続きごとコメントに残す）, [(行, 訳)])。
    With でコントロール（Me.Controls(式)・その .Font も）を囲んだ所は、中の .性質 を 名前.性質 に開いて読み替える。
    コントロールを入れる変数（Dim x As MSForms.Label など）は、名前の文字列を入れる変数にする"""
    out, notes, withs = [], [], []
    ctx.alias = _aliases(lines, ctx)
    dots = re.compile(r'(?<![\w.)\]\x00])\.(?=[^\W\d])')
    for ln, raw in _logical_groups(lines):
        orig = ln
        pad = ln[:len(ln) - len(ln.lstrip())]
        code, comment, strs = _mask(ln.strip())
        code = code.strip()
        if withs and withs[-1] and dots.search(code):       # With の中の .性質 → 名前.性質
            code = dots.sub(lambda _m: withs[-1] + '.', code)
            ln = pad + _unmask(code, strs) + (' ' + comment if comment else '')
            code, comment, strs = _mask(ln.strip())
            code = code.strip()
        w = re.fullmatch(r'With\s+(.+)', code, re.I)
        if w:
            target = _with_target(w.group(1).strip(), ctx)
            withs.append(_unmask(target, strs) if target else None)
            if target:
                out.append(f"{pad}' （元: {ln.strip()}）← 中の .性質 は {withs[-1]}.性質 に開いた")
                continue
            # コントロールでない相手（With Sheets(txt名.Value) など）は、式の中のコントロールだけ読み替える（中の . はそのまま）
            new_t, why = _tr_expr(w.group(1).strip(), ctx, mode)
            if why:
                return None, [(ln.strip(), why + '（With の相手。囲みの行なので手続きごとコメントで残した）')]
            out.append(pad + _unmask('With ' + new_t, strs) + (' ' + comment if comment else ''))
            continue
        elif re.fullmatch(r'End\s+With', code, re.I) and withs:
            if withs.pop():
                out.append(f"{pad}' （元: {ln.strip()}）")
                continue
        d = re.match(r'(?:Dim|Static|Const)\s+(.+)', code, re.I)
        if d:
            clash = [n for n in re.findall(r'(?:^|,)\s*(\w+)', d.group(1)) if n.lower() in ctx.canon]
            if clash:
                return None, [(ln.strip(), f'コントロールと同じ名前の変数 {clash[0]} がある')]
            if ctx.alias:     # コントロールを入れる変数は、名前を入れる String に
                new = re.sub(r'(?<![\w.])(' + '|'.join(map(re.escape, ctx.alias.values())) + r')(\s+As\s+)' + _CTL_TYPE,
                             r'\1\2String', code, flags=re.I)
                if new != code:
                    ln = pad + _unmask(new, strs) + (' ' + comment if comment else '')
        new, why = _tr_line(ln, ctx, mode)
        if not why:
            # 読み替えなかった行は元の改行のまま、読み替えて長くなった行は分ける（VBA の 1 行は 1023 字まで）
            out.extend(raw if new == orig and len(raw) > 1 else _wrap_long(new))
            continue
        if _BLOCK.match(code):
            return None, [(ln.strip(), why + '（囲みの行なので手続きごとコメントで残した）')]
        if len(raw) > 1 and ln == orig:
            out += [f"{pad}' [移せない] {raw[0].strip()}"] + [f"{pad}'   {r.strip()}" for r in raw[1:]]
        else:
            out.append(f"{pad}' [移せない] {ln.strip()}")
        notes.append((ln.strip(), why))
    return out, notes


def _with_target(target, ctx):
    """With の相手がコントロール（名前・Me.Controls(式)・コントロールを入れた変数・Me、その .Font も）なら、
    中の . の前に付ける字面を返す（文字列は印のまま）。でなければ None"""
    font = r'(?:\s*\.\s*Font)?'
    if ctx.children and re.fullmatch(ctx.child_rx(), target.strip(), re.I):    # With 呼ぶフォーム … End With
        return ctx.children[target.strip().lower()]['name']
    m = ctx.stmt_ref.match(target)
    if m and re.fullmatch(font, target[m.end():], re.I):
        return ctx.canon[m.group(1).lower()] + re.sub(r'\s+', '', target[m.end():])
    c = _controls_call(target, ctx)
    if c and re.fullmatch(font, target[c[1]:], re.I):
        return target
    m = re.fullmatch(r'(\w+)(' + font + r')', target, re.I)
    if m and m.group(1).lower() in ctx.alias:
        return ctx.alias[m.group(1).lower()] + re.sub(r'\s+', '', m.group(2))
    if re.fullmatch(r'(?:Me|' + re.escape(ctx.form) + r')', target, re.I):
        return 'Me'
    return None


def _aliases(lines, ctx):
    """コントロールを入れる変数（Dim x As MSForms.Label・As Control など）で、Set x = コントロール・Me.Controls(式)・Nothing
    だけを入れる物 → {小文字: 名前}。For Each で回す・ほかの物を Set する変数は外す（名前の文字列にすると働きが変わる）"""
    code = [_mask(ln.strip())[0].strip() for ln in _logical(lines)]
    names = {}
    for c in code:
        d = re.match(r'(?:Dim|Static)\s+(.+)', c, re.I)
        if d:
            for m in re.finditer(r'(?:^|,)\s*(\w+)\s+As\s+' + _CTL_TYPE, d.group(1), re.I):
                if m.group(1).lower() not in ctx.canon:
                    names[m.group(1).lower()] = m.group(1)
    for c in code:
        for low in list(names):
            e = re.escape(names[low])
            if re.search(r'(?<![\w.])For\s+Each\s+' + e + r'(?!\w)', c, re.I):
                names.pop(low)
                continue
            s = re.search(r'(?<![\w.])Set\s+' + e + r'\s*=\s*(.+)', c, re.I)
            if s:
                v = s.group(1).strip()
                m = ctx.stmt_ref.match(v)
                cc = _controls_call(v, ctx)
                if not (v.lower() == 'nothing' or (m and m.end() == len(v)) or (cc and cc[1] == len(v))):
                    names.pop(low)
    return names


def _is_event(name, controls):
    low = name.lower()
    return low.startswith('userform_') or any(low.startswith(c.lower() + '_') for c in controls)


def _calls(lines, names):
    """行（コメントは見ない）の中で呼んでいる名前"""
    found = []
    for ln in lines:
        code = _mask(ln.strip())[0]
        for n in names:
            if n not in found and re.search(r'(?<![\w.])' + re.escape(n) + r'(?!\w)', code, re.I):
                found.append(n)
    return found


def _reserved_used(procs, decls):
    pat = re.compile(r'(?<![\w.])(' + '|'.join(_RESERVED) + r')(?!\w)')
    for ln in list(decls) + [x for p in procs.values() for x in p['body']]:
        m = pat.search(_mask(ln.strip())[0])
        if m:
            return f'元のコードが「{m.group(1)}」という名前を使っている（読み替えの名前とぶつかる）'
    return None


def _rename_reserved(procs, decls):
    """元のフォームが自分で決めた 値・答え・結果 などの名前（Dim・Const・引数・手続きの名前）を、読み替えの名前と
    ぶつからないように 名前_元 に変える → (procs, decls, {元: 新})。決めていない名前（ほかのモジュールの物）は
    そのまま（_reserved_used が止める）。文字列・コメント・.名前 は変えない"""
    masked = [_mask(t.strip())[0] for t in list(decls) + [x for p in procs.values() for x in [p['head']] + p['body']]]
    ren = {}
    for n in _RESERVED:
        e = r'(?<![\w.])' + re.escape(n) + r'(?!\w)'
        own = any(re.search(r'^\s*(?:Dim|Static|Const|ReDim|Private|Public)\b[^:]*?' + e, t, re.I) for t in masked)
        own = own or any(n == p['name'] or re.search(r'\(.*' + e, _mask(p['head'])[0]) for p in procs.values())
        if own:
            new = n + '_元'
            while any(re.search(r'(?<![\w.])' + re.escape(new) + r'(?!\w)', t) for t in masked):
                new += '_'
            ren[n] = new
    if not ren:
        return procs, decls, ren
    pat = re.compile(r'(?<![\w.])(' + '|'.join(map(re.escape, ren)) + r')(?!\w)')

    def fix(line):
        pad = line[:len(line) - len(line.lstrip())]
        code, comment, strs = _mask(line.strip())
        new = pat.sub(lambda m: ren[m.group(1)], code)
        return line if new == code else pad + _unmask(new, strs) + comment

    out = {}
    for k, p in procs.items():
        nk = ren.get(k, k)
        out[nk] = dict(p, name=nk, head=fix(p['head']), body=[fix(x) for x in p['body']])
    return out, [fix(d) for d in decls], ren


def _canon_names(d, names):
    """イベントの手続きの名前の書き方を、コントロールの名前とイベントの名前に揃える（VBA は大文字小文字を区別しない。
    元の btnCancel_Click とボタン BtnCancel は同じ物）。d は {名前: 中身}（form_procs の物は name と head も揃える）"""
    low = {n.lower(): n for n in list(names) + ['UserForm']}
    out = {}
    for k, v in d.items():
        a, sep, b = k.rpartition('_')
        c, e = low.get(a.lower()), _EVENT_CASE.get(b.lower())
        nk = f'{c}_{e}' if sep and c and e else k
        if nk != k and isinstance(v, dict):
            v = dict(v, name=nk, head=re.sub(r'(?<![\w.])' + re.escape(k) + r'(?!\w)', nk, v['head'], count=1))
        out[nk] = v
    return out


_PAGE_HELPERS = '''
' タブ・ページの一覧（元の X.Pages・X.Tabs）。名前と見出しの並びをこのモジュールが持つ
Private Function HF_頁の数(ByVal 並び As Variant) As Long
    If IsArray(並び) Then HF_頁の数 = UBound(並び) - LBound(並び) + 1
End Function

' 番号か名前で指したタブ・ページ → 番号（0 始まり。名前が無ければ -1）
Private Function HF_頁の番号(ByVal 名 As Variant, ByVal 指す As Variant) As Long
    Dim i As Long
    If VarType(指す) <> vbString Then
        HF_頁の番号 = CLng(指す)
        Exit Function
    End If
    HF_頁の番号 = -1
    For i = 0 To HF_頁の数(名) - 1
        If StrComp(CStr(名(LBound(名) + i)), CStr(指す), vbTextCompare) = 0 Then
            HF_頁の番号 = i
            Exit Function
        End If
    Next i
End Function

Private Sub HF_頁を足す(ByRef 名 As Variant, ByRef 題 As Variant, ByVal 新名 As String, ByVal 新題 As String)
    Dim n As Long
    n = HF_頁の数(名)
    If n = 0 Then
        名 = Array(新名): 題 = Array(新題)
    Else
        ReDim Preserve 名(0 To n): ReDim Preserve 題(0 To n)
        名(n) = 新名: 題(n) = 新題
    End If
End Sub'''

_LIST_HELPERS = '''
' 一覧（元の ListBox・ComboBox の List・AddItem・RemoveItem・ListCount）を 0 始まりの配列で持つ手伝い。
' 列のある一覧は 1 行を「列を Tab でつないだ字」で持ち（元の List(行, 列) は HF_列・HF_列を置く）、1 列目が値
Private Function HF_並び(ByVal 元 As Variant) As Variant
    Dim 中身 As Variant, 並び() As Variant, v As Variant, n As Long
    Dim r As Long, c As Long, 行 As String, 列数 As Long
    If IsObject(元) Then 中身 = 元.Value Else 中身 = 元
    If Not IsArray(中身) Then
        If IsEmpty(中身) Or IsNull(中身) Then
            HF_並び = Array()
        ElseIf Len(CStr(中身)) = 0 Then
            HF_並び = Array()
        Else
            HF_並び = Array(中身)
        End If
        Exit Function
    End If
    On Error Resume Next
    列数 = UBound(中身, 2) - LBound(中身, 2) + 1
    On Error GoTo 0
    If 列数 > 0 Then       ' 範囲・2 次元の配列: 1 行ずつ、列は Tab でつなぐ
        ReDim 並び(0 To UBound(中身, 1) - LBound(中身, 1))
        For r = LBound(中身, 1) To UBound(中身, 1)
            行 = ""
            For c = LBound(中身, 2) To UBound(中身, 2)
                If c > LBound(中身, 2) Then 行 = 行 & vbTab
                If Not IsError(中身(r, c)) Then 行 = 行 & CStr(中身(r, c))
            Next c
            並び(r - LBound(中身, 1)) = 行
        Next r
        HF_並び = 並び
        Exit Function
    End If
    n = -1
    For Each v In 中身
        n = n + 1
    Next v
    If n < 0 Then
        HF_並び = Array()
        Exit Function
    End If
    ReDim 並び(0 To n)
    n = 0
    For Each v In 中身
        並び(n) = v
        n = n + 1
    Next v
    HF_並び = 並び
End Function

Private Function HF_件数(ByVal 並び As Variant) As Long
    If IsArray(並び) Then HF_件数 = UBound(並び) - LBound(並び) + 1
End Function

Private Function HF_足す(ByVal 並び As Variant, ByVal 項目 As Variant) As Variant
    Dim 新 As Variant, i As Long, n As Long
    n = HF_件数(並び)
    ReDim 新(0 To n)
    For i = 0 To n - 1
        新(i) = 並び(LBound(並び) + i)
    Next i
    新(n) = 項目
    HF_足す = 新
End Function

Private Function HF_外す(ByVal 並び As Variant, ByVal 番 As Long) As Variant
    Dim 新 As Variant, i As Long, j As Long, n As Long
    n = HF_件数(並び)
    If 番 < 0 Or 番 > n - 1 Then
        HF_外す = 並び
        Exit Function
    End If
    If n <= 1 Then
        HF_外す = Array()
        Exit Function
    End If
    ReDim 新(0 To n - 2)
    For i = 0 To n - 1
        If i <> 番 Then
            新(j) = 並び(LBound(並び) + i)
            j = j + 1
        End If
    Next i
    HF_外す = 新
End Function

Private Function HF_位置(ByVal 並び As Variant, ByVal 名 As String) As Long
    Dim i As Long
    HF_位置 = -1
    For i = 0 To HF_件数(並び) - 1
        If HF_列(並び(LBound(並び) + i), 0) = 名 Then
            HF_位置 = i
            Exit Function
        End If
    Next i
End Function

Private Function HF_項目(ByVal 並び As Variant, ByVal 番 As Long) As String
    If 番 >= 0 And 番 < HF_件数(並び) Then HF_項目 = HF_列(並び(LBound(並び) + 番), 0)
End Function

' 1 行（列は Tab でつなぐ）の n 列目（0 始まり。元の List(行, n)）
Private Function HF_列(ByVal 行 As Variant, ByVal n As Long) As String
    Dim 列() As String
    列 = Split(CStr(行), vbTab)
    If n >= 0 And n <= UBound(列) Then HF_列 = 列(n)
End Function

' 1 行の n 列目を置き替えた行（元の List(行, n) = 値）
Private Function HF_列を置く(ByVal 行 As Variant, ByVal n As Long, ByVal v As Variant) As String
    Dim 列() As String
    列 = Split(CStr(行), vbTab)
    If UBound(列) < n Then ReDim Preserve 列(0 To n)
    列(n) = CStr(v)
    HF_列を置く = Join(列, vbTab)
End Function'''


_NOW_HELPER = '''
' 欄の今の値（この頼みの中で書いた値があればそれ。元のフォームでは書いた値をすぐ読み直せる）
Private Function HF_今(ByVal 名 As String) As Variant
    If Not 答え Is Nothing Then
        If 答え.Exists(名) Then
            HF_今 = 答え(名)
            Exit Function
        End If
    End If
    If Not 値 Is Nothing Then HF_今 = 値(名)
End Function'''

_PROP_HELPER = '''
' 欄の性質の控え（この窓で書いた Caption・Enabled・Visible・Locked・色・Font・Tag。元のフォームでは書いた性質をすぐ読み直せる）
Private Function HF_性質札() As Object
    If HF_性質の元 Is Nothing Then Set HF_性質の元 = CreateObject("Scripting.Dictionary")
    Set HF_性質札 = HF_性質の元
End Function

' 欄の性質を読む（この窓で書いた物。無ければ開くときに入れた元のフォームの値）
Private Function HF_性質(ByVal 鍵 As String) As String
    If HF_性質札.Exists(鍵) Then HF_性質 = CStr(HF_性質札(鍵))
End Function'''


def compile_fix(text, loc, moved, any_vis=False):
    """全体コンパイルが落ちた行が写した手続きの中なら、コメントに落とす → (新しい中身 or None, 落とした行)。
    囲みの行（If・For …）なら手続きの中身ごと落とす（1 行だけ落とすと囲みが崩れる）"""
    proc = (loc or {}).get('proc') or ''
    if proc not in moved:
        return None, ''
    lines = text.split('\n')
    start = next((i for i, ln in enumerate(lines)
                  if (m := _PROC_HEAD.match(ln)) and (any_vis or m.group(1) == 'Private') and m.group(3) == proc), None)
    if start is None:
        return None, ''
    end = next((i for i in range(start + 1, len(lines)) if _PROC_END.match(lines[i])), len(lines))
    want = (loc.get('text') or '').strip()
    hit = next((i for i in range(start + 1, end) if lines[i].strip() == want and want), None)
    if hit is None and want and lines[start].strip() == want:
        # 頭の行（引数の型など）が通らない: 手続きごと落とす（呼んでいる行は次の回で落ちる）
        for i in range(start, min(end, len(lines) - 1) + 1):
            ln = lines[i]
            if ln.strip() and not ln.strip().startswith("'"):
                lines[i] = ln[:len(ln) - len(ln.lstrip())] + "' [通らない] " + ln.strip()
        return '\n'.join(lines), want
    if hit is None:
        return None, ''

    def drop(i):     # 行の継続（末尾の " _"）は文の頭から終わりまでまとめて落とす
        while i > start + 1 and lines[i - 1].rstrip().endswith(' _'):
            i -= 1
        while True:
            ln = lines[i]
            if ln.strip() and not ln.strip().startswith("'"):
                lines[i] = ln[:len(ln) - len(ln.lstrip())] + "' [通らない] " + ln.strip()
            if not ln.rstrip().endswith(' _') or i + 1 >= end:
                break
            i += 1

    s = hit     # 囲みの行かは、続きの行をつないだ文で見る（If … _ で分けた条件の 2 行目で落ちても、If の囲みごと）
    while s > start + 1 and lines[s - 1].rstrip().endswith(' _'):
        s -= 1
    parts, k = [], s
    while True:
        c = _mask(lines[k])[0].rstrip()
        more = c.endswith(' _') and k + 1 < end
        parts.append(c[:-1] if more else c)
        if not more:
            break
        k += 1
    stmt = re.sub(r'\s+', ' ', ' '.join(parts)).strip()
    if _BLOCK.match(stmt):
        span = _block_span(lines, stmt, k, end)
        # 囲みの頭（If … Then・For・Do・While・Select Case・With）ならその囲みだけ、途中（Else・Next など）なら中身ごと
        for i in range(s, span + 1) if span is not None else range(start + 1, end):
            drop(i)
    else:
        drop(hit)
    return '\n'.join(lines), want


_OPEN_CLOSE = [(re.compile(r'^If\b.*\bThen$', re.I), re.compile(r'^End\s+If\b', re.I)),
               (re.compile(r'^For\b', re.I), re.compile(r'^Next\b', re.I)),
               (re.compile(r'^Do\b', re.I), re.compile(r'^Loop\b', re.I)),
               (re.compile(r'^While\b', re.I), re.compile(r'^Wend\b', re.I)),
               (re.compile(r'^Select\s+Case\b', re.I), re.compile(r'^End\s+Select\b', re.I)),
               (re.compile(r'^With\b', re.I), re.compile(r'^End\s+With\b', re.I))]


def _block_span(lines, stmt, last, end):
    """囲みの頭の文 stmt（物理行の終わりが last）から、対になる終わりの行の番号を返す。頭でない・見つからなければ None"""
    pair = next(((o, c) for o, c in _OPEN_CLOSE if o.match(stmt)), None)
    if pair is None:
        return None
    depth, i = 1, last + 1
    while i < end:
        parts, j = [], i
        while True:     # 続きの行をつないで 1 文に
            c = _mask(lines[j])[0].rstrip()
            more = c.endswith(' _') and j + 1 < end
            parts.append(c[:-1] if more else c)
            if not more:
                break
            j += 1
        st = re.sub(r'\s+', ' ', ' '.join(parts)).strip()
        if pair[0].match(st):
            depth += 1
        elif pair[1].match(st):
            depth -= 1
            if depth == 0:
                return j
        i = j + 1
    return None


def drop_foreign(text, moved, missing, owner, macros=(), any_vis=False):
    """写した手続きの中で、元のブックにだけあるモジュール・フォーム（missing）を「名前.」で呼ぶ行を ' [通らない] に落とす
    → (新しい中身, [(手続き, 行, 訳)])。Option Explicit の無いモジュールでは全体コンパイルが通ってしまい、
    開いたときに実行時エラー 424 で止まる（12/18 秀コンボのショートカット管理）。あるときはコンパイルを回して 1 行ずつ
    落とすより早い（業務レシピは 7 行で 37 秒かかっていた）"""
    if not (missing or macros) or not moved:
        return text, []
    alt = lambda ns: '|'.join(re.escape(n) for n in sorted(ns, key=len, reverse=True))   # noqa: E731
    # 「名前.」のほか、With 名前・Unload 名前・Load 名前（フォームを点なしで呼ぶ形。12/18 プリンタ管理の 名前入力フォーム）
    rx = re.compile(r'(?<![\w.])(' + alt(missing) + r')\s*\.|^\s*(?:With|Unload|Load)\s+(' + alt(missing) + r')\b',
                    re.I) if missing else None
    # 元のブックのマクロを字で呼ぶ所（Application.OnTime Now, "'" & ThisWorkbook.Name & "'!名前"・Run・OnKey）。
    # ThisWorkbook がこのブックに変わるので、開いたり閉じたりしたときに Excel が「実行できません」で止まる（12/18）
    rs = re.compile(r'(?:^|[!.])(' + alt(macros) + r')$', re.I) if macros else None
    by_str = re.compile(r'\b(?:OnTime|OnKey|Run|OnAction|OnUndo|OnRepeat)\b', re.I)
    out = []
    for _ in range(1000):
        cur, hit = None, None
        for ln in text.split('\n'):
            m = _PROC_HEAD.match(ln)
            if m:
                cur = m.group(3) if (any_vis or m.group(1) == 'Private') and m.group(3) in moved else None
            elif _PROC_END.match(ln):
                cur = None
            elif cur and ln.strip() and not ln.strip().startswith("'"):
                code, _c, strs = _mask(ln)
                mm = rx.search(code) if rx else None
                if mm:
                    hit = (cur, ln.strip(), mm.group(1) or mm.group(2))
                    break
                if rs and by_str.search(code):
                    ms = next((x for x in (rs.search(s[1:-1].strip()) for s in strs) if x), None)
                    if ms:
                        hit = (cur, ln.strip(), ms.group(1) + '（マクロ）')
                        break
        if not hit:
            break
        new, bad = compile_fix(text, {'proc': hit[0], 'text': hit[1]}, moved, any_vis)
        if new is None or new == text:
            break
        text = new
        out.append((hit[0], bad, f'元のブック（{owner}）の「{hit[2]}」を呼んでいる（このブックに無い）'))
    return text, out


_PUB_DECL = re.compile(r'^(?:Public|Global)\s+(?!(?:Static\s+)?(?:Sub|Function|Property)\b)(.+)$', re.I)
_PROP_NAME = re.compile(r'^\s*(?:(Private|Public|Friend)\s+)?(?:Static\s+)?Property\s+(?:Get|Let|Set)\s+(\w+)', re.I)


def _top_commas(s):
    """かっこの外のコンマで分ける（Public a As Long, b(1 To 3) As String）"""
    out, depth, cur = [], 0, ''
    for ch in s:
        depth += (ch == '(') - (ch == ')')
        if ch == ',' and depth == 0:
            out.append(cur)
            cur = ''
        else:
            cur += ch
    return out + [cur]


def public_names(code):
    """標準モジュールの中身 → ほかのモジュールから名前だけで呼べる物（Public の手続き・変数・定数・Enum・Type・Declare）"""
    names, in_proc = set(), False
    for ln in str(code or '').replace('\r\n', '\n').split('\n'):
        m = _PROC_HEAD.match(ln) or _PROP_NAME.match(ln)
        if m:
            in_proc = True
            if (m.group(1) or '').lower() != 'private':
                names.add(m.group(m.lastindex))
            continue
        if _PROC_END.match(ln):
            in_proc = False
            continue
        if in_proc:
            continue
        c = _mask(ln)[0].strip()
        e = re.match(r'^(?:Public\s+)?(?:Enum|Type)\s+([^\W\d]\w*)', c, re.I) \
            or re.match(r'^(?:Public\s+)?Declare\s+(?:PtrSafe\s+)?(?:Sub|Function)\s+([^\W\d]\w*)', c, re.I)
        if e:
            names.add(e.group(1))
            continue
        d = _PUB_DECL.match(c)
        if d:
            rest = re.sub(r'^Const\s+', '', d.group(1), flags=re.I)
            for part in _top_commas(rest):
                t = re.match(r'\s*(?:WithEvents\s+)?([^\W\d]\w*)', part)
                if t:
                    names.add(t.group(1))
    return names


_DECL_HEAD = re.compile(r'^(?:(?:Private|Public|Global)\s+Const|Dim|Static|Private|Public|Global|Const|ReDim(?:\s+Preserve)?)\s+'
                        r'(?!(?:Static\s+)?(?:Sub|Function|Property|Declare|Enum|Type)\b)(.+)$', re.I)


def _declared(code_line):
    """文字列を伏せた 1 行 → そこで宣言した名前（Dim a As X, b: Const c = 1 など。: で並んだ文も）"""
    out = set()
    for st in code_line.split(':'):
        d = _DECL_HEAD.match(st.strip())
        if d:
            for part in _top_commas(d.group(1)):
                t = re.match(r'\s*(?:WithEvents\s+)?([^\W\d]\w*)', part)
                if t:
                    out.add(t.group(1).lower())
    return out


def _free_names(code):
    """VBA の中身 → その場で宣言していない名前（小文字）。手続きの引数・手続きの中の Dim・モジュールの宣言は外す
    （コンボ道具の局所変数「値」「行数」を、ほかのモジュールの Public 変数と取り違えていた。12/18）。
    字の中のマクロ名（OnTime・Run）も返す"""
    lines = str(code or '').replace('\r\n', '\n').split('\n')
    blocks, mod, cur = [], [], None
    for ln in lines:
        if _PROC_HEAD.match(ln) or _PROP_NAME.match(ln):
            cur = [ln]
            blocks.append(cur)
        elif cur is not None:
            cur.append(ln)
            if _PROC_END.match(ln):
                cur = None
        else:
            mod.append(ln)
    masked = lambda ls: [_mask(x) for x in ls]   # noqa: E731
    mod_m = masked(mod)
    mod_names = set().union(*(_declared(c) for c, _cm, _s in mod_m)) if mod_m else set()
    by_str = re.compile(r'\b(?:OnTime|OnKey|Run|OnAction|OnUndo|OnRepeat)\b', re.I)
    out = set()

    def take(ms, local):
        for c, _cm, strs in ms:
            for tok in re.findall(r'(?<![.\w])[^\W\d]\w*', c):
                if tok.lower() not in local:
                    out.add(tok.lower())
            if by_str.search(c):
                for s in strs:
                    word = re.split(r'[!.]', s[1:-1].strip())[-1]
                    if word:
                        out.add(word.lower())
    take(mod_m, set())     # モジュールの宣言の As クラス名は拾う（宣言した名前そのものは下で外れる）
    out -= mod_names
    for b in blocks:
        ms = masked(b)
        head = ms[0][0]
        params = set()
        pm = re.search(r'\((.*)\)', head)
        if pm:
            for part in _top_commas(pm.group(1)):
                t = re.match(r'\s*(?:Optional\s+)?(?:ByVal\s+|ByRef\s+)?(?:ParamArray\s+)?([^\W\d]\w*)', part, re.I)
                if t:
                    params.add(t.group(1).lower())
        local = params | mod_names | set().union(*(_declared(c) for c, _cm, _s in ms[1:]))
        take(ms, local)
    return out


def module_deps(text, cands):
    """text（写した VBA）が使う、元のブックにだけあるモジュールを、その中身もたどって集める → 名前の並び（見つけた順）。
    cands = {モジュール名: (種類 1 標準・2 クラス・3 フォーム, 中身)}。モジュール名そのもの（コンボ道具.・As クラス・New・フォーム名.）、
    標準モジュールの Public な名前、OnTime・Run・OnKey で字で呼ぶマクロ名で当てる（12/18「コンボ道具も一緒に移せるように」）"""
    index = {}
    for n, (kind, code) in cands.items():
        index.setdefault(n.lower(), set()).add(n)
        if kind == 1:
            for s in public_names(code):
                index.setdefault(s.lower(), set()).add(n)
    def refs(code):
        hit = set()
        for tok in _free_names(code):
            hit |= index.get(tok, set())
        return hit

    # フォーム（種類 3）はたどらない・写さない（HTML に変える相手。たどると秀コンボは 32 個＝ほぼ丸ごとになった、12/18）
    need, queue = [], [text]
    while queue:
        for n in sorted(refs(queue.pop(0))):
            if n not in need and cands[n][0] != 3:
                need.append(n)
                queue.append(cands[n][1])
    return need


def _copy_modules_from(owner, wb, names, missing=(), macros=()):
    """元のブックのモジュール（names）を書き出して今のブックに取り込む（元は読むだけ）。写す前に、写さない物（missing・
    写さないフォームなど）を呼ぶ行を写しの方で ' [通らない] に落とす。元の参照設定で今のブックに無い物も足す
    → (写した名前, [(名前, 落ちた訳)], 足した参照, [(モジュール.手続き, 行, 訳)])"""
    import contextlib
    import io
    from vbam_core import _import_module_verified
    from vbam_devtools import _export_to_temp
    done, bad, refs, dropped = [], [], [], []
    tmp = tempfile.mkdtemp(prefix='hf_mods_')
    try:
        for n in names:
            try:
                path = _export_to_temp(owner.VBProject.VBComponents(n), tmp)
                with open(path, 'rb') as f:
                    raw = f.read().decode('cp932')
                text = raw.replace('\r\n', '\n')
                procs = [m.group(3) for ln in text.split('\n') if (m := _PROC_HEAD.match(ln))]
                new, out = drop_foreign(text, procs, set(missing), owner.Name, set(macros), any_vis=True)
                # ショートカットの属性は外す（写しは裏の部品。キーの持ち主は元のブックのまま。開き直したときに写しがキーを奪わない）
                new = re.sub(r'(?m)^Attribute\s+\S+\.VB_ProcData\.VB_Invoke_Func\s*=.*\n', '', new)
                if new != text:
                    with open(path, 'wb') as f:
                        f.write(new.replace('\n', '\r\n').encode('cp932'))
                dropped += [(f'{n}.{p}', ln, why) for p, ln, why in out]
                with contextlib.redirect_stdout(io.StringIO()):
                    comp = _import_module_verified(wb, path, n)
                with contextlib.suppress(Exception):   # 目印: 後の変換でも、写した物だけを直してよいと分かるように
                    comp.CodeModule.InsertLines(1, f"{_COPIED_MARK}{owner.Name} から写した（{date.today().isoformat()}・元はそのまま）")
                done.append(n)
            except Exception as e:
                bad.append((n, str(e)))
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    if done:
        try:
            have = {str(r.Guid).lower() for r in wb.VBProject.References if str(r.Guid or '')}
            for r in owner.VBProject.References:
                g = str(r.Guid or '')
                if r.BuiltIn or not g or g.lower() in have:
                    continue
                try:
                    wb.VBProject.References.AddFromGuid(g, r.Major, r.Minor)
                    refs.append(str(r.Name))
                except Exception as e:
                    bad.append((f'参照 {r.Name}', str(e)))
        except Exception:
            pass
    return done, bad, refs, dropped


_CHILD_HELPER = '''
' 呼ぶ窓へ渡す初めの値の置き場（名前→値・"名前.性質"→値）。取り出す（True）と空に戻る
Private Function HF_持ち込み(Optional ByVal 取り出す As Boolean = False) As Object
    If HF_持ち込み辞書 Is Nothing Then Set HF_持ち込み辞書 = CreateObject("Scripting.Dictionary")
    Set HF_持ち込み = HF_持ち込み辞書
    If 取り出す Then Set HF_持ち込み辞書 = Nothing
End Function'''


def _public_resets(decls):
    """宣言部の Public な変数のうち、型の初めの値が決まっている物 → [(名前, 初めの値)]"""
    out = []
    for d in decls:
        m = _PUB_DECL.match(_mask(d.strip())[0].strip())
        for part in _top_commas(m.group(1)) if m and not re.match(r'(?:Const|Enum|Type|Declare)\b', m.group(1), re.I) else ():
            t = re.fullmatch(r'\s*([^\W\d]\w*)\s+As\s+(\w+)\s*', part, re.I)
            if t:
                v = {'boolean': 'False', 'string': '""', 'long': '0', 'integer': '0', 'double': '0', 'single': '0', 'byte': '0',
                     'currency': '0', 'longlong': '0', 'date': '0'}.get(t.group(2).lower())
                if v is not None:
                    out.append((t.group(1), v))
    return out


def userform_macro(module, macro, answer, html_file, form, book, controls, asks=(), events=None, closed=None,
                   procs=None, decls=None, report=None, title=None, children=None, as_child=False, size=None):
    """開くマクロの VBA。初めの値は Dictionary で渡し（欄が多くても行の継続に当たらない）、押したボタンごとに
    元の _Click（とそこから呼ぶフォームの手続き）を読み替えて Private の手続きに写す。読み替えられない手続きは
    今までどおりコメントで添える。asks のボタンは開いたまま答える関数へ。report に 写した名前・残した行 を入れる"""
    q, events = _vb, events or {}
    cnames = [c['name'] for c in controls if c.get('name')]
    events = _canon_names(events, cnames)
    if procs is None:
        procs = {n: {'scope': 'Private', 'kind': 'Sub', 'name': n, 'head': f'Private Sub {n}()', 'body': b}
                 for n, b in events.items()}
    procs = _canon_names(procs, cnames)
    procs = _specialize_control_params(procs, cnames)
    procs, fake_tabs = _drop_fake_tabs(procs, {c['name']: uf_kind(c) for c in controls if c.get('name')})
    # 元のフォームに Option Explicit が無ければ付けない（宣言していない変数をそのまま使っている。付けると通らない）
    explicit = decls is None or any(re.match(r'\s*Option\s+Explicit\b', d, re.I) for d in decls)
    decls = decls or []
    report = {} if report is None else report
    report['fake_tabs'] = []
    procs, decls, renamed = _rename_reserved(procs, decls)
    report['renamed'] = renamed
    report['fake_tabs'] = fake_tabs
    fills = [c for c in controls if uf_kind(c) in ('TextBox', 'ComboBox', 'ListBox', 'CheckBox', 'ToggleButton', 'MultiPage', 'TabStrip', 'SpinButton')]
    buttons = [c for c in controls if uf_kind(c) == 'CommandButton']
    submits = [] if closed else [c for c in buttons if button_role(c, asks) == 'submit']
    asked = [c for c in buttons if button_role(c, asks) == 'ask']
    cancels = [c for c in buttons if button_role(c, asks) == 'cancel']

    # 読み替え: 押したボタンの _Click・初めの UserForm_Initialize・キャンセルの _Click、そこから呼ぶ手続き
    ctx, notes, moved, modes = _Ctx(controls, form), [], {}, {}
    ctx.title = str(title or '')
    ctx.size = {k: f'{_num(v):g}' for k, v in (size or {}).items() if isinstance(v, (int, float))}
    ctx.children = {c['name'].lower(): c for c in (children or [])}
    every = '\n'.join(_mask(ln)[0] for p in procs.values() for ln in p['body'])
    for n, kd in ctx.kinds.items():
        if kd in ('ListBox', 'ComboBox') and re.search(r'(?<![\w.])' + re.escape(n) + r'\s*\.\s*List\s*\([^()\n]*,', every, re.I):
            ctx.multi.add(n)
    blocked = _reserved_used(procs, decls)

    def move(name, mode):
        p = procs.get(name)
        if not p:
            return False
        if blocked:
            notes.append((name, '（手続きごと）', blocked))
            return False
        if re.search(r'(?<![\w.])As\s+' + _CTL_TYPE, p['head'], re.I):
            notes.append((name, '（手続きごと）', 'コントロールを引数で受け取る（HTML の窓のコントロールは渡せない）'))
            return False
        body, why = _tr_body(p['body'], ctx, _MODES[mode])
        notes.extend((name, ln, w) for ln, w in why)
        if body is None:
            return False
        head = re.sub(r'^\s*(?:(?:Private|Public|Friend)\s+)?', 'Private ', p['head'])
        # Exit・DblClick の Cancel・KeyDown の KeyCode（MSForms.ReturnBoolean / ReturnInteger）は、ただの型で受けて呼び元が見る
        head = re.sub(r'\b(?:ByVal\s+)?(\w+)\s+As\s+(?:MSForms\s*\.\s*)?Return(Boolean|Integer)\b', r'\1 As \2', head, flags=re.I)
        moved[name], modes[name] = [head] + body + [f'End {p["kind"]}'], mode
        return True

    move('UserForm_Initialize', 'init')
    move('UserForm_Activate', 'init')
    for c in submits:
        move(c['name'] + '_Click', 'submit')
    for c in asked:
        move(c['name'] + '_Click', 'ask')
    for c in cancels:
        move(c['name'] + '_Click', 'cancel')
    # 欄のイベント（Change・Exit など）は、その時に開いたまま頼む。窓が閉じたとき（QueryClose・Terminate）は閉じた後に
    low = {k.lower(): k for k in procs}
    field_events = []   # (欄の名前, HTML の時, 手続きの名前)
    key_events = []     # (欄の名前, HTML の時, 手続きの名前, キーの番号, ふだんの働きを止めるか)
    allow, allow_procs = {}, []   # 欄 → 打てる字の範囲（元の KeyPress の字の範囲の制限）
    key_needless = []             # 端で ↑↓ を止める・行送りだけの KeyDown（HTML では要らない）
    for c in controls:
        if uf_kind(c) in _FIELD_EVENT_KINDS:
            for ev, dom in _FIELD_EVENTS.items():
                n = low.get(f"{c['name']}_{ev}".lower())
                if n and move(n, 'ask'):
                    # ラベルの Click は「値が決まったとき」ではなく押したとき
                    field_events.append((c['name'], 'click' if (uf_kind(c) == 'Label' and ev == 'Click') else dom, n))
            for ev, dom in _KEY_EVENTS.items():
                n = low.get(f"{c['name']}_{ev}".lower())
                if not n:
                    continue
                span = _key_allow(procs[n]['body']) if dom == 'keypress' else None
                codes, stop = ([], False) if span else _key_codes(procs[n]['body'])
                if span:     # 「範囲の外の字は捨てる」だけの KeyPress は、画面で捨てる（Excel には頼まない）
                    allow[c['name']] = ','.join(f'{a}-{b}' if a != b else str(a) for a, b in span)
                    allow_procs.append(n)
                elif _key_trivial(procs[n]['body']):    # 端で ↑↓ を止める・行送りだけ（textarea はもともとそう動く）
                    key_needless.append(n)
                elif not codes and not _closes_form(n, procs, ctx.kinds):
                    notes.append((n, '（手続きごと）', 'どのキーでも動く（打つたびに Excel に頼むことになる）ので移さない'))
                elif move(n, 'ask'):      # どのキーでも動くもの（codes が空）は、窓を閉じる手だけ（頼むのは 1 回で終わる）
                    key_events.append((c['name'], dom, n, codes, stop))
            for ev in ('MouseUp', 'MouseDown'):      # 右クリックだけの手（If Button = 2 Then …）は、窓の右クリックのときに頼む
                n = low.get(f"{c['name']}_{ev}".lower())
                inner = _right_click_body(procs[n]['body']) if n else None
                if inner:
                    procs[n] = _headless(procs[n], inner)
                    if move(n, 'ask'):
                        field_events.append((c['name'], 'contextmenu', n))
        elif uf_kind(c) == 'CommandButton':     # ボタンのダブルクリック（1 回目の Click の後に来る）
            n = low.get(f"{c['name']}_DblClick".lower())
            if n and move(n, 'ask'):
                field_events.append((c['name'], 'dblclick', n))
    # MouseMove で色・太字などを定数に変えるだけのものは、画面で（Excel に頼まずに）乗せたら変えて外れたら戻す。
    # 窓全体・枠の MouseMove が同じ物を元に戻す代入だけなら、外れたら戻る動きに含まれるので要らない
    hover, hover_procs, reset_procs = {}, [], []
    for n in procs:
        m = re.fullmatch(r'(\w+)_MouseMove', n, re.I)
        if not m or not _is_event(n, ctx.kinds):
            continue
        own = ctx.canon.get(m.group(1).lower())
        if own and uf_kind(next(c for c in controls if c['name'] == own)) in _HOVER_KINDS:
            got = _hover_assign(procs[n]['body'], own, ctx.canon)
            if got:
                hover.setdefault(own, []).extend([list(g) for g in got])
                hover_procs.append(n)
    covered = {(g[0], g[1]) for gs in hover.values() for g in gs}
    for n in procs:
        m = re.fullmatch(r'(\w+)_MouseMove', n, re.I)
        if m and n not in hover_procs and _is_event(n, ctx.kinds) and covered:
            got = _hover_assign(procs[n]['body'], None, ctx.canon)
            if got and all((g[0], g[1]) in covered for g in got):
                reset_procs.append(n)
    # 窓そのものの MouseMove が、フォームの手続きを呼ぶだけなら、マウスが窓に乗ったときに 1 回頼む（動くたびには頼まない）
    helper_names = [n for n in procs if not _is_event(n, ctx.kinds)]
    if 'UserForm_MouseMove' in procs and 'UserForm_MouseMove' not in reset_procs \
            and _plain_calls_only(procs['UserForm_MouseMove']['body'], helper_names):
        procs['UserForm_MouseMove'] = _headless(procs['UserForm_MouseMove'])
        if move('UserForm_MouseMove', 'ask'):
            field_events.append(('__form', 'mouseenter', 'UserForm_MouseMove'))
    if 'UserForm_DblClick' in procs:      # 窓の地のダブルクリック（欄の上は欄のもの）
        procs['UserForm_DblClick'] = dict(procs['UserForm_DblClick'])
        if move('UserForm_DblClick', 'ask'):
            field_events.append(('__form', 'dblclick', 'UserForm_DblClick'))
    needless = [n for n in procs if re.search(r'_Mouse(?:Move|Down|Up)$', n, re.I) and _is_event(n, ctx.kinds)
                and _needless(procs[n]['body'])]
    needless += key_needless
    for n in _CLOSERS:
        move(n, 'closing')
    helpers = [n for n in procs if not _is_event(n, ctx.kinds)]
    asks_of, todo = {}, [(n, modes[n] == 'ask') for n in moved]
    while todo:
        n, by_ask = todo.pop()
        for h in _calls(moved.get(n, procs[n]['body']), [x for x in helpers if x != n]):
            if h not in asks_of or (by_ask and not asks_of[h]):
                asks_of[h] = asks_of.get(h, False) or by_ask
                todo.append((h, asks_of[h]))
    failed = [h for h in helpers if h in asks_of and not move(h, 'helper' if asks_of[h] else 'helper_closed')]
    while failed:          # 移せなかった手続きを呼ぶ行は残す（囲みの行なら、呼ぶ手続きごと残す）
        gone, failed = failed, []
        for n in list(moved):
            body = moved[n]
            for i in range(1, len(body) - 1):
                hit = _calls([body[i]], gone)
                if not hit:
                    continue
                if _BLOCK.match(_mask(body[i].strip())[0].strip()):
                    notes.append((n, '（手続きごと）', f'呼んでいる {hit[0]} を移せなかった'))
                    del moved[n]
                    failed.append(n)
                    break
                pad = body[i][:len(body[i]) - len(body[i].lstrip())]
                notes.append((n, body[i].strip(), f'呼んでいる {hit[0]} を移せなかった'))
                body[i] = f"{pad}' [移せない] {body[i].strip()}"
    if not ctx.prop_reads:     # 性質を読み直す所が無ければ、書いた性質の控えは要らない
        rec = re.compile(r': HF_性質札\.Item\((.+?)\) = (?:値|答え|結果)\(\1\)')
        for n in moved:
            moved[n] = [rec.sub('', x) for x in moved[n]]
    lists = [n for n in ctx.lists if any(f'{n}_並び' in x or f'{n}_選び' in x for b in moved.values() for x in b)]
    pages = [n for n in ctx.pages if any(f'{n}_頁' in x for b in moved.values() for x in b)]
    field_events = [e for e in field_events if e[2] in moved]
    on = {}
    for k, dom, n in field_events:
        on[k] = (on.get(k, '') + f' {dom}:{n}').strip()
    key_events = [e for e in key_events if e[2] in moved]
    keys = {}
    for k, dom, n, codes, stop in key_events:
        keys[k] = (keys.get(k, '') + f" {dom}:{n}:{','.join(map(str, codes)) or '*'}" + (':stop' if stop else '')).strip()
    closers = [n for n in _CLOSERS if n in moved]
    asking = bool(asked or field_events or key_events)
    report.update(moved=list(moved), notes=notes, lists=lists, events=on, field_events=field_events,
                  keys=keys, key_events=key_events, needless=needless, allow=allow, allow_procs=allow_procs,
                  hover=hover, hover_procs=hover_procs, reset_procs=reset_procs)

    def closing(how):   # 窓が閉じたときに元の QueryClose・Terminate を呼ぶ行（値・答え は呼ぶ前に決めておく）
        return [f"UserForm_QueryClose HF_閉じ止め, {how}   ' 元の UserForm_QueryClose（下に写した。閉じるのは止められない）"
                if n == 'UserForm_QueryClose' else f"{n}   ' 元の {n}（下に写した）" for n in closers]

    uses_props = any('HF_性質' in x for b in moved.values() for x in b)
    lines = [
        f'Attribute VB_Name = {q(module)}',
        'Option Explicit' if explicit else "' （元のフォームに Option Explicit が無いので付けない）", '',
        f"' html-form-from-userform が UserForm「{form}」（{book}）から作った（{date.today():%Y-%m-%d}）。画面は同じフォルダの {html_file}",
        "' 欄の名前は元のコントロール名のまま: 元の Me.txt名前.Value は 結果(\"txt名前\")（チェックは 1 か 0、",
        "' オプションボタンは組の名前で、選んだボタンの名前が返る）。押したボタンは 結果(\"" + _PRESSED + "\")。",
        "' 元のイベントの中身は、読み替えられたものを下の Private の手続きに写した（' [移せない] の行は元のまま）。",
        "' 読み替えられない手続きは、移す場所にコメントで写してある（Me.名前 を 結果(\"名前\") に読み替えて移す）", '',
    ]
    if moved:
        lines += ["' 欄の値: 値（初めの値・開いたまま頼まれたとき）と 結果（決定のとき）。欄に書くのは 答え",
                  'Private 値 As Object, 答え As Object, 結果 As Object']
        if uses_props:
            lines.append("Private HF_性質の元 As Object   ' 欄の性質の控え（HF_性質札・この窓で書いた Caption・Visible・Tag など）")
        if ctx.child_used:
            lines.append("Private HF_持ち込み辞書 As Object   ' 呼ぶ窓へ渡す初めの値（HF_持ち込み が作り、渡すと空に戻る）")
        lines += [f"Private {n}_並び As Variant, {n}_選び As Long   ' 元の {n}.List と ListIndex" for n in lists]
        lines += [f"Private {n}_頁名 As Variant, {n}_頁題 As Variant   ' 元の {n}.{'Tabs' if ctx.kinds[n] == 'TabStrip' else 'Pages'} の名前と見出し"
                  for n in pages]
        own = [d for d in decls if d.strip() and not d.strip().startswith("'")
               and not re.match(r'\s*Option\b', d, re.I)]
        if own:
            lines.append("' 元のフォームの宣言部")
            # フォームの Public はフォームのメンバー（フォーム名.名前）。標準モジュールで Public のままだとブック全体の名前になり、
            # ほかの生成モジュールや一緒に写したモジュールと名前がぶつかる（12/18 mテスト中）→ Private にする
            # （呼ばれるフォームの Public な変数は、呼ぶ側が 決定・入力値 を読むので Public のまま）
            lines += [f"' [移せない] {d.strip()}" if re.search(r'\bWithEvents\b|^\s*(?:Public\s+)?Event\b|^\s*Implements\b', d, re.I)
                      else d if as_child else re.sub(r'^(\s*)(?:Public|Global)\b', r'\1Private', d, flags=re.I) for d in own]
        lines.append('')
    resets = [f'    {n} = {v}   \' 開くたびに元のフォームと同じく初めの値に' for n, v in _public_resets(decls)] if as_child else []
    lines += [f'Public Sub {macro}({"Optional ByVal 持ち込み As Object = Nothing" if as_child else ""})'] + resets + ([] if moved else ['    Dim 値 As Object, 結果 As Object']) + (
        ['    Dim HF_閉じ止め As Integer'] if 'UserForm_QueryClose' in closers and not closed else []) + [
        '', "    ' 初めの値（選択肢は 名前_list に範囲か配列）"]
    if uses_props:     # 欄の性質の控えを空にして、読む性質は元のフォームで決めてあった物を入れる
        lines.append("    Set HF_性質の元 = Nothing   ' 欄の性質の控え（開くたびに元のフォームの値から）")
        for n, p in sorted(ctx.prop_reads):
            c = ctx.ctl.get(n, {})
            if n == '__title':      # 窓の題（元の Me.Caption）
                lines += _vb_assign('HF_性質札.Item("__title")', ctx.title, '    ')
            elif n == '__form':     # 窓の大きさ（元の Me.Height・Me.Width）
                lines.append(f'    HF_性質札.Item("_form.{p}") = {q(str(ctx.size.get(p, 0)))}')
            elif p == 'Caption':
                lines += _vb_assign(f'HF_性質札.Item({q(n + ".Caption")})', str(c.get('caption') or ''), '    ')
            elif p != 'Tag':
                on = {'Visible': c.get('visible') is not False, 'Enabled': c.get('enabled') is not False,
                      'Locked': bool(c.get('locked'))}[p]
                lines.append(f'    HF_性質札.Item({q(n + "." + p)}) = {q("1" if on else "0")}')
    for n in pages:    # タブ・ページの一覧は元のフォームで決めてあった物から（開くたびに）
        pg = ctx.ctl.get(n, {}).get('pages') or []
        lines.append(f"    {n}_頁名 = Array({', '.join(q(p['name']) for p in pg)})   ' 元の {n} のタブ・ページの名前")
        lines.append(f"    {n}_頁題 = Array({', '.join(q(str(p.get('caption') or p['name'])) for p in pg)})")
    if 'UserForm_Initialize' not in moved:
        lines += _commented(events.get('UserForm_Initialize'), '    ', '元の UserForm_Initialize')
    lines.append('    Set 値 = CreateObject("Scripting.Dictionary")')
    for c in fills:
        k, v = uf_kind(c), c.get('value')
        if k in ('CheckBox', 'ToggleButton'):
            lines.append(f'    値({q(c["name"])}) = {q("1" if v in (True, 1, -1, "1", "True") else "0")}')
        elif k == 'SpinButton':
            lines.append(f'    値({q(c["name"])}) = {q(str(_num(v or 0)))}')
        elif k in ('MultiPage', 'TabStrip'):
            lines.append(f'    値({q(c["name"])}) = {q(str(v if isinstance(v, int) else 0))}   \' 今のページ（元の {c["name"]}.Value）')
        else:
            lines += _vb_assign(f'値({q(c["name"])})', '' if v is None else v, '    ')
        if k in ('ComboBox', 'ListBox'):
            src = c.get('row_source')
            if src:
                lines.append(f'    Set 値({q(c["name"] + "_list")}) = Range({q(src)})')
            else:
                lines.append(f'    値({q(c["name"] + "_list")}) = Array()   \' ← 選択肢を入れる')
    for g in dict.fromkeys(c.get('group') or c.get('parent') or 'option' for c in controls if uf_kind(c) == 'OptionButton'):
        on = next((c['name'] for c in controls if uf_kind(c) == 'OptionButton'
                   and (c.get('group') or c.get('parent') or 'option') == g
                   and c.get('value') in (True, 1, -1, '1', 'True')), '')
        lines.append(f'    値({q(g)}) = {q(on)}')
    for n in lists:
        lines += [f'    {n}_並び = HF_並び(値({q(n + "_list")}))', f'    {n}_選び = HF_位置({n}_並び, CStr(値({q(n)})))']
    if as_child:      # 呼んだ側が渡した初めの値（欄の値・"欄.Caption" など）で上書きする
        lines += ['    If Not 持ち込み Is Nothing Then', '        Dim HF_鍵 As Variant',
                  '        For Each HF_鍵 In 持ち込み.Keys: 値(HF_鍵) = 持ち込み(HF_鍵): Next', '    End If']
    # デザイナーで決めた IMEMode: 初めに入る欄のものを、窓が開いたときに合わせる（コードの IMEMode があればそちら）
    texts = [c for c in fills if uf_kind(c) in ('TextBox', 'ComboBox') and c.get('visible') is not False]
    first = min(texts, key=lambda c: c.get('tab_index') if c.get('tab_index') is not None else 999, default=None)
    ime = _IME_BY_NUMBER[first['ime']] if first and isinstance(first.get('ime'), int) and 0 <= first['ime'] < len(_IME_BY_NUMBER) else ''
    where = f'{first["name"]} の IMEMode' if ime else ''
    for n in needless if not ime else ():      # 上に乗せたときに IME を入れ直す MouseMove は、開くときに合わせれば足りる
        m = re.search(r'\.\s*IMEMode\s*=\s*(\w+)', '\n'.join(procs[n]['body']), re.I)
        if m:
            v = m.group(1).lower()
            ime = _IME_BY_NUMBER[int(v)] if v.isdigit() and int(v) < len(_IME_BY_NUMBER) else _IME_MODES.get(v, '')
            where = f'{n} で入れ直していた IMEMode'
            if ime:
                break
    if ime:
        lines.append(f'    値("__ime") = {q(ime)}   \' {where}（窓が開いたら Excel が日本語入力を合わせる）')
    starts = [n for n in ('UserForm_Initialize', 'UserForm_Activate') if n in moved]
    if starts:
        lines.append('    Set 答え = 値')
        lines += [f"    {n}   ' 元の {n}（下に写した）" for n in starts]
        for n in lists:
            lines.append(f'    値({q(n + "_list")}) = {n}_並び')
            if ctx.kinds[n] == 'ListBox':
                lines.append(f'    値({q(n)}) = HF_項目({n}_並び, {n}_選び)')
    if asking:
        lines.append(f'    値("__応答") = "\'" & ThisWorkbook.Name & "\'!{module}.{answer}"')
    cancel_calls = [f"{c['name']}_Click   ' 元の {c['name']}_Click（下に写した）" for c in cancels
                    if c['name'] + '_Click' in moved]
    cancel_block = (['If 結果 Is Nothing Then', '    Set 値 = CreateObject("Scripting.Dictionary"): Set 答え = 値']
                    + ['    ' + x for x in cancel_calls + closing('vbFormControlMenu')]) if cancel_calls or closers else []
    if closed:
        # 常駐: 開いてすぐ戻る。ボタンは応答の関数へ、窓が閉じたら closed へ
        lines += [f'    If Not HTMLフォームを常駐で開く(ThisWorkbook.Path & "\\{html_file}", 値, "\'" & ThisWorkbook.Name & "\'!{module}.{closed}") Then',
                  '        If HTMLフォームの結末 <> "既に開いています" Then MsgBox HTMLフォームの結末, vbExclamation',
                  '    End If',
                  "    ' 窓は開いたまま（Excel も使える）。ボタンは下の応答の関数に、窓が閉じたらその下の Sub に来る",
                  'End Sub', '',
                  "' 窓が閉じたとき（閉じる・キャンセル・窓の × は 結果 が Nothing）",
                  f'Public Sub {closed}(ByVal 結果 As Object)']
        if 'UserForm_QueryClose' in closers:
            lines.append('    Dim HF_閉じ止め As Integer')
        lines += ['    ' + x for x in cancel_block]
        if closers:   # 閉じる手（__close="1"＝元の Unload Me）で閉じたときは、そのときの値で
            lines += ['    Else', '        Set 値 = 結果: Set 答え = 結果'] + ['        ' + x for x in closing('vbFormCode')]
        lines += ['    End If'] if cancel_block else []
        if not closers:
            lines += _commented(events.get('UserForm_QueryClose') or events.get('UserForm_Terminate'), '    ',
                                '元の UserForm_QueryClose / Terminate')
    else:
        lines.append(f'    Set 結果 = HTMLフォームを辞書で開く(ThisWorkbook.Path & "\\{html_file}", 値)')
        if cancel_block:
            lines += ['    ' + x for x in cancel_block] + ["        Exit Sub   ' キャンセル・窓を閉じた（理由は HTMLフォームの結末）",
                                                          '    End If', '']
        else:
            lines += ["    If 結果 Is Nothing Then Exit Sub   ' キャンセル・窓を閉じた（理由は HTMLフォームの結末）", '']
    if submits:
        if any(c['name'] + '_Click' in moved for c in submits):
            lines.append("    Set 値 = 結果: Set 答え = 結果   ' 写した手続きは 値 を読んで 答え に書く")
        lines.append(f'    Select Case 結果("{_PRESSED}")')
        for c in submits:
            n = c['name'] + '_Click'
            lines.append(f'        Case {q(c["name"])}   \' {_flat(c.get("caption"))}')
            if n in moved:
                lines.append(f"            {n}   ' 元の {n}（下に写した）")
            else:
                lines += _commented(events.get(n), '            ', f'元の {n}')
        lines.append('    End Select')
    if closers and not closed:
        lines += ['    Set 値 = 結果: Set 答え = 結果'] + ['    ' + x for x in closing('vbFormCode')]
    lines.append('End Sub')
    if asking:
        lines += ['', "' 開いたまま押されたボタンに答える（答えの Dictionary: 名前→値で欄に入る・__message・__error・__clear・__focus・__close=\"1\" で閉じる）"]
        if moved:
            lines += [f'Public Function {answer}(ByVal 頼み As String, ByVal 頼みの値 As Object) As Object',
                      '    Set 値 = 頼みの値', '    Set 答え = CreateObject("Scripting.Dictionary")']
            lines += [f'    {n}_選び = HF_位置({n}_並び, CStr(値({q(n)})))' for n in lists]
            if any(re.search(r'\(\s*[^)\s]', procs[n]['head']) for _k, _d, n in field_events):
                lines.append('    Dim HF_止め As Boolean   \' 元の Cancel（True なら欄に留める）')
            if key_events:
                lines.append('    Dim HF_キー As Integer   \' 元の KeyCode・KeyAscii（窓が押されたキーの番号を渡す）')
        else:
            lines += [f'Public Function {answer}(ByVal 頼み As String, ByVal 値 As Object) As Object',
                      '    Dim 答え As Object', '    Set 答え = CreateObject("Scripting.Dictionary")']
        lines.append('    Select Case 頼み')
        for c in asked:
            n = c['name'] + '_Click'
            lines.append(f'        Case {q(c["name"])}   \' {_flat(c.get("caption"))}')
            if n in moved:
                lines.append(f"            {n}   ' 元の {n}（下に写した）")
                continue
            lines += _commented(events.get(n), '            ', f'元の {n}')
            lines.append(f'            答え("__message") = {q("「" + _flat(c.get("caption") or c["name"]) + "」を受け取りました。")}')
        for k, dom, n in field_events:
            lines.append(f"        Case {q(n)}   ' {k} の{_EVENT_WHEN[dom]}")
            if re.search(r'\(\s*[^)\s]', procs[n]['head']):
                stay = f': If HF_止め Then 答え("__focus") = {q(k)}' if re.search(r'_(?:Exit|BeforeUpdate)$', n, re.I) else ''
                lines.append(f"            HF_止め = False: {n} HF_止め{stay}   ' 元の {n}（下に写した）")
            else:
                lines.append(f"            {n}   ' 元の {n}（下に写した）")
        for k, dom, n, codes, _stop in key_events:
            lines.append(f"        Case {q(n)}   ' {k} で{_EVENT_WHEN[dom]}（キー {','.join(map(str, codes)) or 'どれでも'}）")
            two = procs[n]['head'].count(',') >= 1
            lines.append(f'            HF_キー = CInt("0" & 値("__key")): {n} HF_キー' + (', CInt("0" & 値("__shift"))' if two else '')
                         + f"   ' 元の {n}（下に写した）")
        lines.append('    End Select')
        for n in lists:
            lines.append(f'    答え({q(n + "_list")}) = {n}_並び')
            if ctx.kinds[n] == 'ListBox':
                lines.append(f'    答え({q(n)}) = HF_項目({n}_並び, {n}_選び)')
        lines += [f'    Set {answer} = 答え', 'End Function']
    if moved:
        lines += ['', "' ---- 元のフォームの手続き（読み替えて写した。' [移せない] の行は元のまま・' [通らない] はコンパイルが通らなかった行）"]
        for n in procs:
            if n in moved:
                lines += [''] + moved[n]
    if lists:
        lines += _LIST_HELPERS.split('\n')
    if pages:
        lines += _PAGE_HELPERS.split('\n')
    if any('HF_今(' in ln for ln in lines):
        lines += _NOW_HELPER.split('\n')
    if uses_props:
        lines += _PROP_HELPER.split('\n')
    if ctx.child_used:
        lines += _CHILD_HELPER.split('\n')
    return '\n'.join(lines) + '\n'


_UF_EXTRA = {'ComboBox': ('Style', 'RowSource', 'Value', 'IMEMode', 'ColumnCount'), 'ListBox': ('RowSource', 'ColumnCount'),
             'TextBox': ('PasswordChar', 'Value', 'IMEMode'),
             'CheckBox': ('Value',), 'ToggleButton': ('Value',), 'OptionButton': ('Value',), 'MultiPage': ('Value', 'Style'), 'TabStrip': ('Value', 'Style'),
             'SpinButton': ('Value', 'Min', 'Max', 'SmallChange')}


def _uf_extras(comp, controls):
    """collect_controls に無い属性（コンボの形・行の元・伏せ字・初めの値）を足す"""
    for c in controls:
        props = _UF_EXTRA.get(uf_kind(c) or '', ()) + ('Visible', 'Accelerator', 'BackColor', 'ForeColor')
        try:
            ct = comp.Designer.Controls(c['name'])
        except Exception:
            continue
        for p in props:
            try:
                v = getattr(ct, p)
            except Exception:
                continue
            if p == 'Style':
                c['style'] = int(v)
            elif p == 'RowSource':
                c['row_source'] = str(v or '') or None
            elif p == 'PasswordChar':
                c['password'] = bool(v)
            elif p == 'Visible':
                c['visible'] = bool(v)
            elif p == 'Accelerator':
                if str(v or '').strip():
                    c['accel'] = str(v).strip()[:1]
            elif p in ('BackColor', 'ForeColor'):
                hx, sys_ = ole_hex(v)
                if hx:
                    c['back' if p == 'BackColor' else 'fore'] = hx
                    if p == 'BackColor':
                        c['back_sys'] = sys_
            elif p in ('Min', 'Max', 'SmallChange'):
                c['small_change' if p == 'SmallChange' else p.lower()] = v
            elif p == 'IMEMode':
                c['ime'] = int(v or 0)
            elif p == 'ColumnCount':
                c['columns'] = int(v or 1)
            else:
                c['value'] = v
    return controls


_COPIED_MARK = "' html-form-from-userform がフォームの続きとして "


def _is_copied(wb, name):
    """html-form-from-userform --with-modules が写したモジュールか（頭の目印で見る。使う人が書いた物は触らない）"""
    try:
        cm = wb.VBProject.VBComponents(name).CodeModule
        return _COPIED_MARK in str(cm.Lines(1, min(3, cm.CountOfLines)))
    except Exception:
        return False


def _fix_copied_in_place(wb, name, res):
    """一緒に写したモジュールで全体コンパイルが落ちた行を、その場で ' [通らない] にする（クラスを標準モジュールとして
    入れ直さないよう、変わった行だけ ReplaceLine）→ 落とした行 or None"""
    try:
        cm = wb.VBProject.VBComponents(name).CodeModule
        old = str(cm.Lines(1, cm.CountOfLines)).replace('\r\n', '\n').split('\n')
    except Exception:
        return None
    procs = [m.group(3) for ln in old if (m := _PROC_HEAD.match(ln))]
    new, bad = compile_fix('\n'.join(old), res, procs, any_vis=True)
    if new is None:
        return None
    for i, (a, b) in enumerate(zip(old, new.split('\n'))):
        if a != b:
            cm.ReplaceLine(i + 1, b)
    return bad


def _compile_until_clean(xl, wb, module, vba, moved, limit=25, copied=()):
    """取り込んだ後に全体コンパイルし、写した手続きの中で落ちた行をコメントに落として入れ直す。
    先に html-form-from-userform が作ったほかのモジュールで落ちたときも、その写した手続きの行を同じように落とす
    （2 つを変換したとき、お互いが全体コンパイルを止め合って直せなくならないように。12/18 秀コンボの 22 個で実際に起きた）。
    → ([(手続き, 行, 訳)], 通らない理由 or None)。写したものが無ければ撃たない"""
    if not moved:
        return [], None
    from vbam_vba import _compile_vbproject
    dropped, texts = [], {module: (vba, moved)}
    for _ in range(limit):
        res = _compile_vbproject(xl, wb) or {}
        if res.get('ok') is not False:
            return dropped, None
        m = res.get('module')
        if m in copied or _is_copied(wb, m):
            bad = _fix_copied_in_place(wb, m, res)
            if bad is None:
                return dropped, res.get('detail') or '写したモジュールの落ちた行を直せない'
            dropped.append((f"{m}.{res.get('proc')}", bad, str(res.get('detail') or '').rsplit('―', 1)[-1].strip()))
            continue
        if m not in texts:
            other = _generated_text(wb, m)
            if other is None:
                return dropped, res.get('detail') or 'ほかのモジュールで落ちた'
            texts[m] = other
        text, mv = texts[m]
        new, bad = compile_fix(text, res, mv)
        if new is None:
            return dropped, res.get('detail') or '落ちた行を直せない'
        body = str(res.get('detail') or '')
        dropped.append((res.get('proc') if m == module else f"{m}.{res.get('proc')}", bad, body.rsplit('―', 1)[-1].strip()))
        texts[m] = (new, mv)
        if not _import_kept(wb, new, m):
            return dropped, '入れ直せなかった'
    return dropped, f'{limit} 回落としてもまだ通らない'


def _generated_text(wb, name):
    """先に html-form-from-userform が作ったモジュール → (Attribute 行を付けた中身, 写した手続きの名前)。
    そうでないモジュール（使う人が書いた物）は None（触らない）"""
    try:
        cm = wb.VBProject.VBComponents(name).CodeModule
        body = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
    except Exception:
        return None
    body = str(body).replace('\r\n', '\n')
    if "' html-form-from-userform が UserForm" not in body[:3000]:
        return None
    moved = [m.group(3) for ln in body.split('\n') if (m := _PROC_HEAD.match(ln)) and m.group(1) == 'Private'
             and not m.group(3).startswith('HF_')]
    return f'Attribute VB_Name = "{name}"\n' + body, moved


def _specialize_control_params(procs, names):
    """コントロールを引数で受ける手続き（Sub 選択を戻す(ByVal lb As MSForms.ListBox, …)）を、呼ぶ所で渡している欄ごとの写し
    （選択を戻す_lstReady …）に分ける（引数の欄の名前を本文に埋める）。呼ぶ所が 1 つでも欄の名前そのものでなければ、
    その手続きは触らない（今までどおり移せない手続きとして残る）"""
    canon = {n.lower(): n for n in names}
    for pn, p in list(procs.items()):
        if _is_event(pn, names) or p.get('kind') != 'Sub' and p.get('kind') != 'Function':
            continue
        m = re.match(r'(.*?\bSub|.*?\bFunction)\s+' + re.escape(pn) + r'\s*\((.*)\)(.*)$', _mask(p['head'])[0], re.I)
        if not m:
            continue
        params = _split_top(m.group(2), ',')
        ctl = [i for i, x in enumerate(params) if re.search(r'(?<![\w.])As\s+' + _CTL_TYPE, x, re.I)]
        if not ctl:
            continue
        pnames = [re.search(r'(\w+)\s+As\b', params[i], re.I).group(1) for i in ctl]
        sites, ok = [], True        # (手続き名, 行の番号, 文の中の位置, 渡した欄の名前の並び, 残りの引数)
        call = re.compile(r'(?<![\w.])' + re.escape(pn) + r'(?!\w)')
        for qn, q in procs.items():
            for li, ln in enumerate(q['body']):
                code = _mask(ln)[0]
                for mm in call.finditer(code):
                    if qn == pn:
                        ok = False
                        continue
                    rest = code[mm.end():]
                    if rest.lstrip().startswith('('):
                        j = mm.end() + code[mm.end():].index('(')
                        e = _paren_end(code, j)
                        args = _split_top(code[j + 1:e], ',') if e > 0 else None
                        span = (mm.start(), e + 1) if e > 0 else None
                    else:
                        args = _split_top(_split_top(rest, ':')[0], ',') if rest.strip() else []
                        span = (mm.start(), mm.end() + len(_split_top(rest, ':')[0]))
                    if args is None or len(args) != len(params) or any(canon.get(args[i].strip().lower()) is None for i in ctl):
                        ok = False
                        continue
                    sites.append((qn, li, span, [canon[args[i].strip().lower()] for i in ctl],
                                  [a.strip() for i, a in enumerate(args) if i not in ctl]))
        if not ok or not sites:
            continue
        # 呼ぶ行を書き換える（同じ行に何度も呼ぶときは後ろから）
        for qn, li, span, picked, rest_args in sorted(sites, key=lambda x: (x[0], x[1], -x[2][0])):
            line = procs[qn]['body'][li]
            code, comment, strs = _mask(line)
            new = f"{pn}_{'_'.join(picked)}" + (f" {', '.join(rest_args)}" if rest_args else '')
            if code[span[0] + len(pn):span[1]].lstrip().startswith('('):
                new = f"{pn}_{'_'.join(picked)}" + (f"({', '.join(rest_args)})" if rest_args else '')
            procs[qn] = dict(procs[qn], body=procs[qn]['body'][:li] + [_unmask(code[:span[0]] + new + code[span[1]:], strs) + comment]
                             + procs[qn]['body'][li + 1:])
        made = {}
        for _qn, _li, _sp, picked, _r in sites:
            key = '_'.join(picked)
            if key in made:
                continue
            body = []
            for ln in p['body']:
                c2, cm2, st2 = _mask(ln)
                for pnm, ctl_name in zip(pnames, picked):
                    c2 = re.sub(r'(?<![\w.])' + re.escape(pnm) + r'(?=\s*\.)', ctl_name, c2)
                body.append(_unmask(c2, st2) + cm2)
            keep = ', '.join(x.strip() for i, x in enumerate(params) if i not in ctl)
            head = re.sub(r'\b' + re.escape(pn) + r'\s*\(.*\)', f'{pn}_{key}({keep})', p['head'], count=1)
            made[f'{pn}_{key}'] = dict(p, name=f'{pn}_{key}', head=head, body=body)
        procs = {k: v for k, v in procs.items() if k != pn}
        procs.update(made)
    return procs


_ADD_KINDS = {'label': 'Label', 'commandbutton': 'CommandButton'}
_ADD_HEAD = re.compile(r'\s*With\s+(?:(?:Me)\s*\.\s*)?Controls\s*\.\s*Add\s*\(\s*"Forms\.(\w+)\.1"\s*,\s*"(\w+)"\s*\)\s*$', re.I)


def _add_value(prop, raw):
    """実行中に作る欄の性質の右辺（数・True/False・RGB(…)・文字）→ (控えのキー, 値)。定数でなければ None"""
    r = raw.strip()
    num = re.fullmatch(r'-?\d+(?:\.\d+)?', r)
    p = re.sub(r'\s+', '', prop).lower()
    if p in ('left', 'top', 'width', 'height') and num:
        return p, float(r)
    if p == 'caption' and re.fullmatch(r'"[^"]*"', r):
        return 'caption', r[1:-1]
    if p in ('font.size',) and num:
        return 'font_size', float(r)
    if p == 'font.bold' and r.lower() in ('true', 'false'):
        return 'bold', r.lower() == 'true'
    if p == 'textalign' and r in ('1', '2', '3'):
        return 'css', 'text-align:' + {'1': 'left', '2': 'center', '3': 'right'}[r]
    if p == 'backstyle' and r in ('0', '1'):
        return 'css', 'background:transparent' if r == '0' else ''
    if p in ('forecolor', 'backcolor'):
        m = re.fullmatch(r'RGB\s*\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)', r, re.I)
        if m and all(int(x) < 256 for x in m.groups()):
            return 'css', ('color:' if p == 'forecolor' else 'background:') + '#' + ''.join(f'{int(x):02x}' for x in m.groups())
    return None


_FOR_HEAD = r'For\s+(\w+)\s*=\s*(-?\d+)\s+To\s+(-?\d+)(?:\s+Step\s+(-?\d+))?'
_ADD_CALL = r'(?:Me\s*\.\s*)?Controls\s*\.\s*Add\s*\(\s*"Forms\.(\w+)\.1"\s*,\s*(.+)\)'


def _const_masked(code, strs, var, val):
    """ループの変数 var を数 val にして、右辺（文字は印にしてある）を定数の文字にする: "btn" & i → "btn3"、10 + (i - 1) * 50 → 110。
    決められなければ None"""
    s = code.strip()
    word = r'(?<![\w.])' + re.escape(var) + r'(?!\w)'
    if not re.search(word, s, re.I):
        return _unmask(s, strs)
    parts = _split_top(s, '&')
    if len(parts) > 1:
        out = ''
        for part in parts:
            v = _const_masked(part, strs, var, val)
            if v is None:
                return None
            out += v[1:-1] if v.startswith('"') and v.endswith('"') else v
        return '"' + out + '"'
    m = re.fullmatch(r'CStr\s*\((.*)\)', s, re.I)
    if m:
        v = _const_masked(m.group(1), strs, var, val)
        if v is None:
            return None
        return v if v.startswith('"') else '"' + v + '"'
    expr = re.sub(r'\bMod\b', '%', re.sub(word, str(val), s, flags=re.I).replace('\\', '//'), flags=re.I)
    if '**' in expr or not re.fullmatch(r'[\d\s.+\-*/%()]+', expr):
        return None
    try:
        n = eval(expr, {'__builtins__': {}}, {})
    except (SyntaxError, ArithmeticError, ValueError, TypeError):
        return None
    if isinstance(n, float):
        n = int(n) if n == int(n) else round(n, 4)
    return str(n)


def _const_text(expr, var, val):
    code, _comment, strs = _mask(expr.strip())
    return _const_masked(code, strs, var, val)


def _try_unroll(body, i):
    """body[i] から始まる「回数が決まったループで欄を作る塊」を、1 つずつの With ... End With にする → (行の並び, 次の行) か None。
    For 変数 = 数 To 数 [Step 数] の中が、With Me.Controls.Add("Forms.種類.1", 名前の式) の塊か、
    Set 変数 = Me.Controls.Add(…) と 変数.性質 = 式 の並びだけのとき。式は変数が数の算術と & だけ"""
    if not body[i].lstrip().lower().startswith('for'):
        return None
    head = re.fullmatch(_FOR_HEAD, _unmask(*_mask(body[i])[::2]).strip(), re.I)
    if not head:
        return None
    var, a, b, step = head.group(1), int(head.group(2)), int(head.group(3)), int(head.group(4) or 1)
    if step == 0:
        return None
    vals = list(range(a, b + (1 if step > 0 else -1), step))
    if not 1 <= len(vals) <= 200:
        return None
    j = next((k for k in range(i + 1, len(body)) if re.fullmatch(r'\s*Next(?:\s+\w+)?\s*', _mask(body[k])[0], re.I)), None)
    if j is None:
        return None
    inner = [x for x in (_unmask(*_mask(ln)[::2]).strip() for ln in body[i + 1:j]) if x]
    if not inner or any(re.match(r'(?:For|Do|While|If|Select)\b', x, re.I) for x in inner):
        return None
    m = re.fullmatch(r'With\s+' + _ADD_CALL, inner[0], re.I)
    if m:
        if len(inner) < 2 or not re.fullmatch(r'End\s+With', inner[-1], re.I):
            return None
        setvar, kind, nameexpr, lines = None, m.group(1), m.group(2), inner[1:-1]
    else:
        m = re.fullmatch(r'Set\s+(\w+)\s*=\s*' + _ADD_CALL, inner[0], re.I)
        if not m:
            return None
        setvar, kind, nameexpr, lines = m.group(1), m.group(2), m.group(3), inner[1:]
    if kind.lower() not in _ADD_KINDS:
        return None
    lead = r'\.' if setvar is None else re.escape(setvar) + r'\s*\.'
    props = []
    for x in lines:
        pm = re.fullmatch(lead + r'\s*([\w.]+?)\s*=\s*(.+)', x, re.I)
        if not pm:
            return None
        props.append((pm.group(1), pm.group(2)))
    pad = body[i][:len(body[i]) - len(body[i].lstrip())]
    out, seen = [f"{pad}' （元: {body[i].strip()} … Next）← 回数が決まったループで作る欄を、1 つずつの欄に展開した"], set()
    for v in vals:
        nm = _const_text(nameexpr, var, v)
        if nm is None or not re.fullmatch(r'"\w+"', nm) or nm.lower() in seen:
            return None
        seen.add(nm.lower())
        out.append(f'{pad}With Me.Controls.Add("Forms.{kind}.1", {nm})')
        for pr, ex in props:
            val = _const_text(ex, var, v)
            if val is None:
                return None
            if pr.lower() == 'caption' and re.fullmatch(r'-?\d+(?:\.\d+)?', val):
                val = '"' + val + '"'
            out.append(f'{pad}    .{pr} = {val}')
        out.append(f'{pad}End With')
    return out, j + 1


def _unroll_control_loops(procs):
    """回数が決まったループで作る欄（For i = 1 To 6 … Controls.Add(…, "btn" & i)）を 1 つずつの欄に展開する
    （そのあと _absorb_controls_add が HTML に最初からある欄にする）。当てはまらないループはそのまま"""
    out = {}
    for pn, p in procs.items():
        body, new, i, changed = p['body'], [], 0, False
        while i < len(body):
            got = _try_unroll(body, i)
            if got:
                new.extend(got[0])
                i, changed = got[1], True
            else:
                new.append(body[i])
                i += 1
        out[pn] = dict(p, body=new) if changed else p
    return out


def _absorb_controls_add(procs, controls):
    """実行中に作る欄（With Me.Controls.Add("Forms.Label.1", "名前") … .Left = 数 … End With）で、中が定数の性質だけなら、
    HTML に最初からある欄にする（元のコードの その With の塊は要らない）→ (procs, 足した欄の並び)。
    名前を式で決める欄・定数でない性質のある塊は、そのまま残す"""
    have = {c['name'].lower() for c in controls if c.get('name')}
    added, out = [], {}
    for pn, p in procs.items():
        body, i, changed = p['body'], 0, False
        new = []
        while i < len(body):
            m = _ADD_HEAD.fullmatch(_unmask(*_mask(body[i])[::2]).rstrip()) if body[i].lstrip().lower().startswith('with') else None
            kind = _ADD_KINDS.get(m.group(1).lower()) if m else None
            end = next((j for j in range(i + 1, len(body)) if re.fullmatch(r'\s*End\s+With\s*(?:\'.*)?', body[j], re.I)), None)
            if not kind or end is None or m.group(2).lower() in have:
                new.append(body[i])
                i += 1
                continue
            c = {'name': m.group(2), 'type': kind, 'left': 0, 'top': 0, 'width': 60, 'height': 16, 'caption': ''}
            css, ok = [], True
            for ln in body[i + 1:end]:
                code = _mask(ln.strip())[0].strip()
                if not code:
                    continue
                for st in _split_top(code, ':'):
                    a = re.fullmatch(r'\.\s*([\w.\s]+?)\s*=\s*(.+)', st.strip())
                    v = _add_value(a.group(1), _unmask(a.group(2), _mask(ln.strip())[2])) if a else None
                    if v is None:
                        ok = False
                    elif v[0] == 'css':
                        if v[1]:
                            css.append(v[1])
                    else:
                        c[v[0]] = v[1]
            if not ok:
                new.extend(body[i:end + 1])
                i = end + 1
                continue
            if css:
                c['css'] = ';'.join(css)
            added.append(c)
            have.add(c['name'].lower())
            pad = body[i][:len(body[i]) - len(body[i].lstrip())]
            new.append(f"{pad}' （元: {body[i].strip()} … End With）← 実行中に作る欄は、HTML に最初からある欄にした")
            changed = True
            i = end + 1
        out[pn] = dict(p, body=new) if changed else p
    return out, added


def _absorb_multiline(procs, controls):
    """コードで ctl.MultiLine = True にしている欄は、HTML では最初から複数行の欄（textarea）にする（その行は要らない）"""
    kinds = {c['name'].lower(): c for c in controls if c.get('name') and uf_kind(c) == 'TextBox'}
    rx = re.compile(r'(?:Me\s*\.\s*)?(\w+)\s*\.\s*MultiLine\s*=\s*True', re.I)
    out = {}
    for pn, p in procs.items():
        body = []
        for ln in p['body']:
            code = _mask(ln)[0].strip()
            hits = [rx.fullmatch(x.strip()) for x in _split_top(code, ':')] if code else []
            if hits and all(h and h.group(1).lower() in kinds for h in hits):
                for h in hits:
                    kinds[h.group(1).lower()]['multiline'] = True
                body.append(f"{ln[:len(ln) - len(ln.lstrip())]}' （元: {ln.strip()}）← HTML では最初から複数行の欄にした")
            else:
                body.append(ln)
        out[pn] = dict(p, body=body)
    return out, controls


def _drop_fake_tabs(procs, kinds):
    """実行中にラベルを並べて作る偽のタブ（Function が Controls.Add("Forms.Label.1", 名前を式で決める) で作り、
    それぞれの Click が MultiPage.Value = 番号 だけ）は、HTML の MultiPage のタブの帯が受け持つので写さない
    → (procs, 写さなかった名前の並び)。当てはまらなければ何もしない"""
    pages = {n.lower() for n, k in kinds.items() if k in ('MultiPage', 'TabStrip')}
    add = re.compile(r'Controls\s*\.\s*Add\s*\(\s*"Forms\.Label\.1"\s*,\s*(?!"[^"]*"\s*\))', re.I)
    makers = [n for n, p in procs.items() if p.get('kind') == 'Function' and any(add.search(ln) for ln in p['body'])]
    if not makers or not pages:
        return procs, []
    dropped = []
    for mk in makers:
        call = re.compile(r'Set\s+(\w+)\s*=\s*' + re.escape(mk) + r'\s*\([^()]*\)', re.I)
        sites = [(pn, i, m.group(1)) for pn, p in procs.items() for i, ln in enumerate(p['body'])
                 for m in call.finditer(_mask(ln)[0])]
        variables = [v for _a, _b, v in sites]
        handlers = {v: next((n for n in procs if n.lower() == v.lower() + '_click'), None) for v in variables}
        if not variables or not all(handlers.values()):
            continue
        ok = all(all(re.fullmatch(r'(?:Me\s*\.\s*)?(\w+)\s*\.\s*Value\s*=\s*\d+', _mask(ln)[0].strip(), re.I)
                     and re.fullmatch(r'(?:Me\s*\.\s*)?(\w+)\s*\.\s*Value\s*=\s*\d+', _mask(ln)[0].strip(), re.I).group(1).lower() in pages
                     for ln in procs[h]['body'] if _mask(ln)[0].strip()) for h in handlers.values())
        if not ok:
            continue
        procs = {n: p for n, p in procs.items() if n != mk and n not in handlers.values()}
        for pn, p in procs.items():
            body = []
            for ln in p['body']:
                code, cm, strs = _mask(ln)
                new = call.sub('', code)
                if new == code:
                    body.append(ln)
                elif not re.sub(r'[\s:]+', '', new):
                    body.append(f"{ln[:len(ln) - len(ln.lstrip())]}' （元: {ln.strip()}）← 実行中に作るタブは、HTML の MultiPage のタブの帯が受け持つ")
                else:
                    body.append(_unmask(re.sub(r'(?:\s*:\s*)+$', '', re.sub(r'^(?:\s*:\s*)+', '', new.replace(': :', ':'))), strs) + cm)
            procs[pn] = dict(p, body=body)
        dropped += [mk] + list(handlers.values())
    return procs, dropped


def _form_names(base):
    """フォームの名前（--name か元の名前）→ (名前に使える形, 開くマクロ, 応答の関数, モジュール名)"""
    ident = vba_ident(base, 'フォーム')
    return ident, f'{ident}をHTMLで開く', f'{ident}の応答', f'HF_{ident}'[:31]


def _html_name(base):
    return (re.sub(r'[\\/:*?"<>|\s]+', '_', str(base)).strip('_') or 'フォーム') + '.html'


def _called_forms(xl, wb, comp, owner, code, active):
    """このフォームのコードが呼ぶ（F.Show・With F・Unload F）、元のブックにだけあるフォーム → ([呼ぶ側の読み替えに渡す情報], {名前: 部品})。
    いま変換している途中のフォーム（active・呼び合い）は呼ばない"""
    if owner is None or owner.Name == wb.Name:
        return [], {}
    import form_inspect
    try:
        here = {c.Name.lower() for c in wb.VBProject.VBComponents}
        forms = [c for c in owner.VBProject.VBComponents
                 if c.Type == 3 and c.Name.lower() not in here and c.Name != comp.Name and c.Name not in active]
    except Exception:
        return [], {}
    masked = '\n'.join(_mask(ln)[0] for ln in _logical(str(code or '').split('\n')))
    if not re.search(r'\bShow\b', masked, re.I):
        return [], {}
    info, comps = [], {}
    for f in forms:
        if not re.search(r'(?<![\w.])' + re.escape(f.Name) + r'(?!\w)', masked, re.I):
            continue
        try:
            if f.Designer is None:      # 画面に出ていると配置を読めない
                continue
            ctls = form_inspect.collect_controls(f)
            cm = f.CodeModule
            fcode = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
        except Exception:
            continue
        decls, _procs = form_procs(fcode)
        pubs = set()
        for d in decls:
            m = _PUB_DECL.match(_mask(d.strip())[0].strip())
            if m and not re.match(r'(?:Const|Enum|Type|Declare)\b', m.group(1), re.I):
                pubs |= {t.group(1) for part in _top_commas(m.group(1)) if (t := re.match(r'\s*([^\W\d]\w*)', part))}
        _i, macro, _a, module = _form_names(f.Name)
        info.append({'name': f.Name, 'module': module, 'macro': macro, 'pubs': pubs,
                     'ctl': {c['name']: uf_kind(c) for c in ctls if c.get('name') and uf_kind(c)}})
        comps[f.Name] = f
    return info, comps


def _convert_called_forms(args, children, comps, active, vba):
    """呼んでいるフォームを HTML にする（もう変換してあって --overwrite でなければそのまま使う）→ [(情報, 結果の一言)]。
    読み替えた結果に呼ぶ行が残っているフォームだけ（呼んでいない物は変換しない）"""
    import contextlib
    import copy
    import io
    out = []
    done = getattr(args, '_done', None)
    if done is None:
        done = {}
        args._done = done
    for c in children:
        if f"{c['module']}.{c['macro']}" not in vba:
            continue
        if c['name'] in done:
            out.append((c, done[c['name']]))
            continue
        sub = copy.copy(args)
        sub.posargs, sub.name, sub.ask, sub.resident = [c['name']], None, [], False
        sub.png = sub.test_flag = False
        sub.check_pairs, sub.check_steps = [], []
        sub._as_child, sub._active, sub._done = True, active, done
        xl, wb = get_workbook(None)
        html = os.path.join(wb.Path, _html_name(c['name']))
        have = os.path.exists(html) and c['module'] in {x.Name for x in wb.VBProject.VBComponents}
        if have and not getattr(args, 'overwrite', False):
            how = '変換してあるので、そのまま使う'
        else:
            buf = io.StringIO()
            with contextlib.redirect_stdout(buf):
                ok = cmd_html_form_from_userform(sub)
            tail = [ln for ln in buf.getvalue().splitlines() if '全体コンパイル' in ln]
            how = ('一緒に HTML にした' + (f"（{tail[-1].split('：')[-1].strip()}）" if tail else '')) if ok else '変換できなかった（呼ぶ行は通らない行に落ちる）'
        done[c['name']] = how
        out.append((c, how))
    return out


def cmd_html_form_from_userform(args):
    """今ある UserForm を HTML に置き換える: html-form-from-userform <フォーム名> [--name 名前] [--ask ボタン名 ...] [--overwrite] [--png] [--test]
    フォームは開いているどのブックからでも読む（読むだけ）。HTML とマクロは今のブックに置く"""
    t0 = time.time()
    pos = list(args.posargs or [])
    if not pos:
        print("使い方: html-form-from-userform <フォーム名> [--name 名前] [--ask ボタン名 ...] [--overwrite] [--png] [--test] [--theme 名前]")
        return False
    theme = getattr(args, 'theme', None)
    if theme and theme not in _THEMES:
        print(f"エラー: テーマ「{theme}」はありません。あるのは: {_THEME_WORDS}")
        return False
    xl, wb = get_workbook(None)
    if not wb.Path:
        print("エラー: ブックを一度保存してください（HTML はブックと同じフォルダに置き、マクロは ThisWorkbook.Path から開きます）")
        return False
    import form_inspect
    comp, owner = form_inspect.find_component_extended(xl, wb, pos[0])
    if comp is None:
        forms = [f'{fn}（{bn}）' for fn, bn in form_inspect.find_all_forms_in_books(xl, wb)[:8]]
        print(f"エラー: フォーム '{pos[0]}' が見つかりません。" + (f" あるのは: {'・'.join(forms)}" if forms else ''))
        return False
    if comp.Designer is None:
        print(f"エラー: フォーム '{comp.Name}' が画面に出ているので配置を読めません（close-form で閉じてから）")
        return False
    info = form_inspect.get_form_info(comp)
    try:   # 元のフォームの地の色（青灰などを付けたフォームは、その色で写す）
        info['back'] = ole_hex(comp.Designer.BackColor)[0]
    except Exception:
        pass
    controls = _uf_extras(comp, form_inspect.collect_controls(comp))
    try:
        cm = comp.CodeModule
        code = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ''
    except Exception:
        code = ''
    names = {c['name'] for c in controls}
    events = _canon_names(event_bodies(code), names)
    decls, procs = form_procs(code)
    procs = _canon_names(procs, names)
    procs, added = _absorb_controls_add(_unroll_control_loops(procs), controls)
    controls = controls + added
    procs, controls = _absorb_multiline(procs, controls)
    names |= {c['name'] for c in added}
    asks = list(getattr(args, 'ask', None) or [])
    resident = bool(getattr(args, 'resident', False))
    if resident:   # 常駐: 閉じる・キャンセルでないボタンは全部、開いたまま Excel に頼む
        asks = list(dict.fromkeys(asks + [c['name'] for c in controls
                                          if uf_kind(c) == 'CommandButton' and button_role(c) != 'cancel']))
    bad = [a for a in asks if a not in names]
    if bad:
        print(f"エラー: --ask のボタンがありません: {'・'.join(bad)}（ボタンは {'・'.join(c['name'] for c in controls if uf_kind(c) == 'CommandButton')}）")
        return False
    base = getattr(args, 'name', None) or comp.Name
    ident, macro, answer, module = _form_names(base)
    closed = f'{ident}を閉じた' if resident else None
    for n in (macro, module):
        why = check_vba_identifier(n)
        if why:
            print(f"エラー: {why}（--name で名前を変えてください）")
            return False
    title = str(info.get('caption') or base)
    html_file = _html_name(base)
    html_path = os.path.join(wb.Path, html_file)
    if os.path.exists(html_path):
        if not getattr(args, 'overwrite', False):
            print(f"エラー: {html_path} がもうあります（作り直すなら --overwrite。前のものは控えを取ります）")
            return False
        print(f"前の画面の控え: {_backup_file(html_path)}")

    report = {}
    active = set(getattr(args, '_active', ()) or ()) | {comp.Name}
    children, child_comps = _called_forms(xl, wb, comp, owner, code, active)
    vba = userform_macro(module, macro, answer, html_file, comp.Name, owner.Name if owner else wb.Name,
                         controls, asks, events, closed, procs, decls, report, title=title,
                         children=children, as_child=bool(getattr(args, '_as_child', False)),
                         size={'Height': info.get('height'), 'Width': info.get('width')})
    doc, skipped = userform_html(title, info, controls, asks, report.get('events'), report.get('keys'), report.get('allow'), report.get('hover'),
                               theme=getattr(args, 'theme', None))
    try:
        vba.encode('cp932')
    except UnicodeEncodeError as e:
        print(f"エラー: VBA に入れられない文字があります（{e.object[e.start:e.end]}）")
        return False
    foreign, deps, copied, copy_bad, refs_added, copy_dropped = [], [], [], [], [], []
    if owner is not None and owner.Name != wb.Name:
        try:
            here = {c.Name.lower() for c in wb.VBProject.VBComponents}
            gone = [c for c in owner.VBProject.VBComponents
                    if c.Type in (1, 2, 3) and c.Name.lower() not in here and c.Name != comp.Name]
            cands = {}
            for c in gone:
                cm2 = c.CodeModule
                cands[c.Name] = (int(c.Type), cm2.Lines(1, cm2.CountOfLines) if cm2.CountOfLines else '')
            deps = module_deps(vba, cands)
            stay = [c for c in gone if c.Name not in deps] if getattr(args, 'with_modules', False) else gone
            missing = {c.Name for c in stay}
            macros = set()     # 元のブックにだけある標準モジュールの Public な手続き（字で呼ばれるマクロ）
            for c in stay:
                if c.Type == 1:
                    for ln in cands[c.Name][1].split('\r\n'):
                        m = _PROC_HEAD.match(ln)
                        if m and (m.group(1) or '').lower() != 'private':
                            macros.add(m.group(3))
            if deps and getattr(args, 'with_modules', False):
                copied, copy_bad, refs_added, copy_dropped = _copy_modules_from(owner, wb, deps, missing, macros)
        except Exception:
            missing, macros = set(), set()
        vba, foreign = drop_foreign(vba, report.get('moved') or [], missing, owner.Name, macros)
    Path(html_path).write_text(doc, encoding='utf-8')
    kids = _convert_called_forms(args, children, child_comps, active, vba)
    st = _ensure_module(wb)
    if st == 'failed':
        print("エラー: 部品の HtmlForm を入れられませんでした")
        return False
    if not _import_kept(wb, vba, module):
        print("エラー: 開くマクロを入れられませんでした")
        return False
    dropped, compile_err = _compile_until_clean(xl, wb, module, vba, report.get('moved') or [], copied=copied)

    sec = round(time.time() - t0, 2)
    call_log_write('html-form-from-userform', args, sec=sec, ok=True)
    count = {}
    for c in controls:
        k = uf_kind(c)
        if k:
            count[k] = count.get(k, 0) + 1
    roles = {'submit': '決定（押した名前が返る）', 'cancel': 'キャンセル', 'ask': '開いたまま Excel に頼む'}
    print(f"===== html-form-from-userform: {comp.Name}（{owner.Name if owner else wb.Name}）→ HTML（{sec} 秒） =====")
    print(f"画面: {html_path}（窓の題「{title}」・並びは元のまま）")
    print('写した物: ' + '・'.join(f'{k} {v}' for k, v in count.items()))
    for c in controls:
        if uf_kind(c) == 'CommandButton':
            n = c['name'] + '_Click'
            print(f"  - {c['name']}「{c.get('caption') or ''}」: {roles[button_role(c, asks)]}"
                  + ('・元の _Click を読み替えて写した' if n in report['moved']
                     else '・元の _Click をコメントで添えた' if events.get(n) else ''))
    if skipped:
        print(f"写せなかった物: {'・'.join(skipped)}（HTML に手で足す）")
    for k, how in kids:
        print(f"呼んでいるフォーム {k['name']}: {how}（{k['module']}.{k['macro']} で開く）")
    helpers = [n for n in report['moved'] if not _is_event(n, names)]
    if helpers:
        print(f"写したフォームの手続き: {'・'.join(helpers)}（Private で写した）")
    for n in ('UserForm_Initialize', 'UserForm_Activate'):
        if n in report['moved']:
            print(f"元の {n}: 読み替えて写した（初めの値を作った後に呼ぶ）")
    if report.get('field_events'):
        print('欄のイベント: ' + '・'.join(f'{n}（{_EVENT_WHEN[d]}）' for _k, d, n in report['field_events'])
              + ' を、その時に開いたまま頼む形で写した（Change は打つたびでなく、値が決まったとき）')
    if report.get('key_events'):
        print('キーのイベント: ' + '・'.join(f"{n}（キー {','.join(map(str, cs)) or 'どれでも'}{'・ふだんの働きを止める' if st else ''}）"
                                     for _k, _d, n, cs, st in report['key_events'])
              + ' を、そのキーのときだけ開いたまま頼む形で写した')
    if report.get('allow_procs'):
        print('欄の字の制限: ' + '・'.join(f'{k}（字コード {v}）' for k, v in report['allow'].items())
              + ' を、画面で打てない字を捨てる形で写した（元の KeyPress。Excel には頼まない）')
    if report.get('hover'):
        print('マウスを乗せたときの見た目: ' + '・'.join(f"{n}（{'・'.join(f'{g[0]}.{g[1]}' for g in gs)}）" for n, gs in report['hover'].items())
              + ' を、画面で乗せたときに変えて外れたときに戻す形で写した（元の MouseMove。Excel には頼まない）')
    if report.get('fake_tabs'):
        print(f"写さなかった物: {'・'.join(report['fake_tabs'])}（実行中に作るタブの代わり。HTML の MultiPage のタブの帯が受け持つ）")
    if report.get('reset_procs'):
        print(f"元に戻す MouseMove: {'・'.join(report['reset_procs'])}（乗せたときの見た目は外れたときに自分で戻るので、写さない）")
    if report.get('needless'):
        print(f"要らないイベント: {'・'.join(report['needless'])}（HTML の窓では一覧のホイール・複数行の欄の ↑↓ と行送りが"
              "そのまま効き、IME は窓が開いたときに Excel が合わせる）")
    if '("__ime")' in vba:
        print('日本語入力（IMEMode）: 窓が開いたときと頼みの答えで、Excel が窓の IME を合わせる（欄ごとでなく窓ごと）')
    closers = [n for n in _CLOSERS if n in report['moved']]
    if closers:
        print(f"元の {'・'.join(closers)}: 窓が閉じた後に呼ぶ（閉じるのを Cancel で止めるのは効かない）")
    if report.get('renamed'):
        print('名前を変えた: ' + '・'.join(f'{a} → {b}' for a, b in report['renamed'].items())
              + '（元のフォームが決めた名前が、読み替えの 値・答え・結果 とぶつかるので）')
    if report['notes']:
        print(f"読み替えられなかった行 {len(report['notes'])} 本（元の行をコメントで残した）:")
        for p, ln, why in report['notes'][:30]:
            print(f"  - {p}: {ln} ← {why}")
    if copied:
        print(f"一緒に写したモジュール {len(copied)} 個（{owner.Name} から・元は読むだけ）: {'・'.join(copied)}"
              + (f"／足した参照設定: {'・'.join(refs_added)}" if refs_added else ''))
    for n, why in copy_bad:
        print(f"  - 写せなかった: {n} ← {why}")
    if copy_dropped:
        print(f"写したモジュールの中で、写さない物（フォームなど）を呼ぶ行 {len(copy_dropped)} 本（写しの方を ' [通らない] に落とした）:")
        for p, ln, why in copy_dropped[:30]:
            print(f"  - {p}: {ln} ← {why}")
    if foreign:
        print(f"元のブックにだけあるモジュール・フォームを呼ぶ行 {len(foreign)} 本（' [通らない] でコメントに落とした）:")
        for p, ln, why in foreign:
            print(f"  - {p}: {ln} ← {why}")
    if deps and not copied:
        print(f"  → --with-modules で一緒に写せば通る（要る物 {len(deps)} 個: {'・'.join(deps[:15])}{' ほか' if len(deps) > 15 else ''}）")
    if dropped:
        print(f"コンパイルが通らなかった行 {len(dropped)} 本（' [通らない] でコメントに落とした）:")
        for p, ln, why in dropped:
            print(f"  - {p}: {ln} ← {why}")
    if compile_err:
        print(f"全体コンパイル: 通りません（{compile_err}）")
    elif report['moved']:
        print("全体コンパイル: 通りました")
    pressed = {c['name'] + '_Click' for c in controls if uf_kind(c) == 'CommandButton'}
    others = sorted(n for n in procs if _is_event(n, names) and n not in report['moved']
                    and n != 'UserForm_Initialize' and n not in pressed and n not in report.get('needless', [])
                    and n not in report.get('allow_procs', []) and n not in report.get('hover_procs', [])
                    and n not in report.get('reset_procs', []))
    if others:
        print(f"移していないイベント: {'・'.join(others[:12])}{' ほか' if len(others) > 12 else ''}（KeyPress・MouseMove などは HTML の script で）")
    if resident:
        print("常駐: 窓を開いたまま Excel も使えます（ボタンは応答の関数へ・窓が閉じたら " + str(closed) + " へ）")
        print("  ※ 前の窓が開いたままだと、開き直しても作り直した画面は出ません（× で閉じてから開く）")
    print(f"マクロ: {module}.{macro}" + (f"・{module}.{answer}（開いたままの頼み）" if asks else '')
          + f"／部品 {MODULE_NAME}: {_MODULE_WORDS[st]}")
    print(f"次の手: html-form-shot {_quote_arg(html_path)} で見る／html-form-test {macro} で通す")
    ok = True
    pairs = getattr(args, 'check_pairs', None) or []     # html-form-check が渡す 名前=値（写真と試しに同じ物）
    if getattr(args, 'png', False):
        ok = _shot(html_path, pairs, None) and ok
    if getattr(args, 'test_flag', False):
        print('\n--- 続けて html-form-test ---')
        ok = _run_test(macro, pairs, cancel=bool(getattr(args, 'check_cancel', False)),
                       keep=bool(getattr(args, 'check_keep', False)), steps=list(getattr(args, 'check_steps', None) or [])) and ok
    return ok


def cmd_html_form_check(args):
    """UserForm を HTML に置き直し、写真を撮り、本物の窓で決定まで通すを 1 回で:
    html-form-check <フォーム名> [名前=値 ...] [--ask 頼み ...] [--stay ボタン ...] [--resident] [--with-modules] [--cancel] [--keep]
    名前=値 は写真と試しの両方に入れる。--ask は html-form-test と同じ（決定の前に開いたまま頼む物を押す）、--stay は
    html-form-from-userform の --ask（開いたまま頼むボタンにする）"""
    pos = list(args.posargs or [])
    if not pos:
        print("使い方: html-form-check <フォーム名> [名前=値 ...] [--ask 頼み ...] [--stay ボタン ...] [--resident] [--with-modules] [--cancel] [--keep]")
        return False
    try:
        pairs = parse_pairs(pos[1:])
    except ValueError as e:
        print(f"エラー: {e}")
        return False
    ns = SimpleNamespace(posargs=[pos[0]], name=getattr(args, 'name', None), ask=list(getattr(args, 'stay', None) or []),
                         resident=bool(getattr(args, 'resident', False)), overwrite=True, png=True, test_flag=True,
                         with_modules=bool(getattr(args, 'with_modules', False)), check_pairs=pairs,
                         check_steps=list(getattr(args, 'ask', None) or []),
                         check_cancel=bool(getattr(args, 'cancel', False)), check_keep=bool(getattr(args, 'keep', False)),
                         theme=getattr(args, 'theme', None))
    t0 = time.time()
    ok = cmd_html_form_from_userform(ns)
    call_log_write('html-form-check', args, sec=round(time.time() - t0, 2), ok=ok)
    return ok


def _quote_arg(s):
    return f'"{s}"' if re.search(r'\s', s) else s


def _resolve_html(p, wb=None):
    if os.path.isfile(p):
        return os.path.abspath(p)
    try:
        if wb is None:
            _xl, wb = get_workbook(None)
        if wb.Path and os.path.isfile(os.path.join(wb.Path, p)):
            return os.path.join(wb.Path, p)
    except Exception:
        pass
    return None


def _shot(path, pairs, out):
    """HTML フォームを写真にする。Edge の headless は窓を一定より狭くできず（幅 460 を頼んでも中は 492・12/18 実測）、
    --window-size と --screenshot だと右が切れる。CDP で中の大きさを本物の窓と同じにしてから撮る"""
    import base64
    edge = _edge_path()
    if not edge:
        print("エラー: Edge が見つかりません")
        return False
    text = Path(path).read_text(encoding='utf-8')
    mw, mh = re.search(r'data-width="(\d+)"', text), re.search(r'data-height="(\d+)"', text)
    w, h = (int(mw.group(1)) if mw else 460), (int(mh.group(1)) if mh else 640)
    vw, vh = max(w, 200), max(h, 200)
    pairs = [(k, v.replace(',', SEP) if k.endswith('_list') else v) for k, v in pairs]
    url = Path(path).as_uri() + ('#' + urlencode(pairs, quote_via=quote) if pairs else '')
    out = out or SHOT_FILE
    if os.path.exists(out):
        os.remove(out)
    port, profile = _free_port(), tempfile.mkdtemp(prefix='htmlform_shot_')
    why = ''
    proc = subprocess.Popen([edge, '--headless=new', '--disable-gpu', '--hide-scrollbars', '--no-first-run',
                             '--no-default-browser-check', f'--user-data-dir={profile}', f'--remote-debugging-port={port}',
                             'about:blank'], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        ws, end = None, time.time() + 20
        while not ws and time.time() < end and proc.poll() is None:
            ws = _find_page(port, lambda u: True)
            if not ws:
                time.sleep(0.2)
        if not ws:
            why = 'Edge の口につながりませんでした'
        else:
            cdp = _Cdp(ws, timeout=10)
            try:
                cdp.call('Emulation.setDeviceMetricsOverride',
                         {'width': vw, 'height': vh, 'deviceScaleFactor': 1, 'mobile': False})
                cdp.call('Page.navigate', {'url': url})
                ready = "location.protocol === 'file:' && document.readyState === 'complete'"
                while time.time() < end:
                    got = cdp.call('Runtime.evaluate', {'expression': ready})
                    if got.get('result', {}).get('result', {}).get('value') is True:
                        break
                    time.sleep(0.1)
                time.sleep(0.5)   # 部品の script が中身を窓に合わせる（fit は 0.2 秒後）のを待つ
                data = cdp.call('Page.captureScreenshot', {'format': 'png'}).get('result', {}).get('data')
                if data:
                    Path(out).write_bytes(base64.b64decode(data))
                else:
                    why = '写真の返事が空でした'
            finally:
                cdp.close()
    except (OSError, ValueError) as e:
        why = str(e) or type(e).__name__
    finally:
        _close_test_edge(port, profile)
        try:
            proc.wait(5)
        except subprocess.TimeoutExpired:
            proc.kill()
    if not os.path.exists(out):
        print(f"エラー: 写真を撮れませんでした（{why or '理由不明'}）")
        return False
    print(f"写真: {out}（中 {vw}×{vh}。HTML の data-width / data-height。窓の枠は開いた窓で測って足す）")
    return True


def cmd_html_form_shot(args):
    """HTML フォームを写真にする: html-form-shot <html> [名前=値 ... 名前_list=a,b] [--out png]"""
    pos = list(args.posargs or [])
    if not pos:
        print("使い方: html-form-shot <html> [名前=値 ...] [名前_list=a,b,c] [--out 写真.png]")
        return False
    path = _resolve_html(pos[0])
    if not path:
        print(f"エラー: HTML が見つかりません: {pos[0]}")
        return False
    try:
        pairs = parse_pairs(pos[1:])
    except ValueError as e:
        print(f"エラー: {e}")
        return False
    return _shot(path, pairs, getattr(args, 'out_opt', None))


def _list_rows(wb):
    """{(シート, テーブル): 行数}（試しで足したテーブルの行を、値を戻した後に消すため）"""
    out = {}
    for sh in wb.Worksheets:
        for lo in sh.ListObjects:
            out[(str(sh.Name), str(lo.Name))] = int(lo.ListRows.Count)
    return out


def _drop_added_list_rows(wb, before):
    """試しで増えたテーブルの行を消す → 消した行数（セルの値を戻しても、テーブルの行は空で残る）"""
    n = 0
    for (sname, lname), cnt in before.items():
        try:
            lo = wb.Worksheets(sname).ListObjects(lname)
            while int(lo.ListRows.Count) > cnt:
                lo.ListRows(int(lo.ListRows.Count)).Delete()
                n += 1
        except Exception:
            continue
    return n


def _run_test(macro, pairs, cancel, keep, steps=(), auto_dialog=None, input_text=None):
    import threading
    from vbam_vba import cmd_run_macro
    _xl, wb = get_workbook(None)
    before = snapshot(wb)
    lo_rows = _list_rows(wb)
    port, profile = _free_port(), tempfile.mkdtemp(prefix='htmlform_edge_')
    _test_set(fill_string(pairs, cancel, steps), port, profile)
    stop, info = threading.Event(), {}
    presser = threading.Thread(target=_press_by_cdp, args=(stop, info, port), daemon=True)
    presser.start()
    try:
        # 窓の先で出る確かめの窓（MsgBox・ファイル選択）は、既定ではキャンセル側で自動解除される。
        # --input-text で入力欄（ファイル名など）に値を入れて確定、--auto-dialog ok|yes|no で答えを決められる
        cmd_run_macro(SimpleNamespace(posargs=[macro], timeout=120, auto_dialog=auto_dialog, input_text=input_text))
        # 常駐の窓はマクロがすぐ戻る。Excel が手すきの間に見張りが結末を書くまで待つ
        if _test_value('Resident') == '1':
            end = time.time() + 90
            while time.time() < end and not _test_value('Result'):
                time.sleep(0.3)
    finally:
        stop.set()
        presser.join(5)
        left, result = _test_take()
        _close_test_edge(port, profile)
    after = snapshot(wb)
    changes = diff(before, after)

    expect = 'キャンセル' if cancel else '決定'
    if left is not None:
        print("✗ マクロは HTMLフォームを開く を通りませんでした（部品の HtmlForm が古いなら html-form-module で新しくしてください）")
        ok = False
    elif result == expect:
        print(f"✓ {expect}まで通りました")
        ok = True
    elif result == '時間切れ' and not info.get('pressed'):
        why = info.get('cdp_error') or '試しの窓が Edge の口に出てきませんでした'
        print(f"✗ 試しの窓に Ctrl+Enter を送れませんでした（{why}。部品の HtmlForm が古いなら html-form-module で新しくしてください）")
        ok = False
    elif result == '時間切れ':
        print("✗ Ctrl+Enter を送りましたが画面が応じず、30 秒で閉じました（HTML の部品の script が古いなら html-form-module <HTML のファイル>）")
        ok = False
    else:
        print(f"✗ 結末: {result or '（なし）'}")
        ok = False

    for w in info.get('windows', [])[1:]:     # 決定で開いた子の窓が、開いたときに出していた値（初めの値が渡ったか）
        shown = '、'.join(f'{k}={v}' for k, v in list(w.get('values', {}).items())[:12])
        print(f"子の窓「{w.get('title', '')}」が出した値: " + (shown or '（空）'))
    for a in info.get('answers', []):
        name = a.pop('__ask', '')
        print(f"頼み「{name}」の答え: " + ('、'.join(f'{k}={v}' for k, v in a.items()) or '（空）'))
    if changes:
        print(f"変わったセル {len(changes)} 個:")
        for name, r, c, _bf, _af, bv, av in changes[:20]:
            print(f"  {name}!{_col(c)}{r}: {_show(bv)} → {_show(av)}")
        if len(changes) > 20:
            print(f"  ほか {len(changes) - 20} 個")
        if keep:
            print("（--keep なので残しています）")
        else:
            kept = restore(wb, before, changes)
            dropped = _drop_added_list_rows(wb, lo_rows)
            print("試しで変わったセルは元に戻しました（残すときは --keep）"
                  + (f"。テーブルに足した {dropped} 行は消しました" if dropped else '')
                  + (f"。新しくできたシート {'・'.join(kept)} はそのままです" if kept else ''))
    else:
        print("変わったセル: なし")
    return ok


def cmd_html_form_test(args):
    """マクロを本物の窓で通す: html-form-test <マクロ名> [名前=値 ...] [--ask 頼み ...] [--cancel] [--keep] [--input-text 値 ...] [--auto-dialog ok|yes|no]"""
    pos = list(args.posargs or [])
    if not pos:
        print("使い方: html-form-test <マクロ名> [名前=値 ...] [--ask 頼み ...] [--cancel] [--keep]")
        return False
    try:
        pairs = parse_pairs(pos[1:])
    except ValueError as e:
        print(f"エラー: {e}")
        return False
    t0 = time.time()
    ok = _run_test(pos[0], pairs, bool(getattr(args, 'cancel', False)), bool(getattr(args, 'keep', False)),
                   steps=list(getattr(args, 'ask', None) or []), auto_dialog=getattr(args, 'auto_dialog', None),
                   input_text=getattr(args, 'input_text', None))
    call_log_write('html-form-test', args, sec=round(time.time() - t0, 2), ok=ok)
    return ok


__all__ = ['cmd_html_form_module', 'cmd_html_form_from_table', 'cmd_html_form_shot', 'cmd_html_form_test', 'cmd_html_form_check']
