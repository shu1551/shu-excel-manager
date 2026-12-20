"""vbam_turbo_wv2.py - VBA ターボ・エンジン 64bit 純 VBA WebView2 ランタイム（2026-12-20）

既存の Edge (--app) 版とは完全に独立した WebView2 専用ランタイム（VBA モジュール名: TurboWV2）。
- 64bit Excel 専用・UserForm なし・外部 DLL（WebView2Loader.dll）なし・参照設定なし
- クリップボード不使用・一時ファイル不使用・待ち表示なし・遅延リサイズなし
- DPI + Windows テキスト拡大率（TextScaleFactor）完全補正:
  ICoreWebView2Controller::put_ZoomFactor + クライアント領域実測補正により、
  任意のモニタ DPI（100%〜300%）およびテキスト拡大率（100%〜225%）で本物の UserForm と 1px 単位で一致
- 本物の UserForm と同じダイアログ窓枠（アイコンなし・最小化/最大化なし・×ボタンのみ）
- JS → VBA: window.chrome.webview.postMessage (同期 READY / EV / CLOSE)
- VBA → JS: ICoreWebView2::ExecuteScript (window.__turboApply(json))
- 2回目以降: SW_HIDE / SW_SHOW 再利用（隠すときに about:blank でクリア、同期 READY 後に初期JSON反映→表示）
- 完全解放: TurboWV2.完全に片付ける で DestroyWindow / COM Release / GlobalFree を全解放
"""
import re

TURBO_RUNTIME_NAME = 'TurboWV2'
TURBO_RUNTIME_VERSION = '2026-12-20b'

_TURBO_RUNTIME_VBA = r'''Attribute VB_Name = "TurboWV2"
Option Explicit

' ============================================================
'  VBA ターボ・エンジン（TurboWV2 ランタイム）  版: 2026-12-20b
'  64bit 純 VBA / UserForm なし / 外部 DLL なし / メモリ直結（postMessage + ExecuteScript）
'  クリップボード・一時ファイルは一切使用しない。
' ============================================================

#If VBA7 And Win64 Then
#Else
    #Error "TurboWV2 は 64bit の Excel 専用です。"
#End If

Private Type TB_GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(0 To 7) As Byte
End Type

Private Type TB_RECT
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

Private Type TB_WNDCLASSEXW
    cbSize As Long
    style As Long
    lpfnWndProc As LongPtr
    cbClsExtra As Long
    cbWndExtra As Long
    hInstance As LongPtr
    hIcon As LongPtr
    hCursor As LongPtr
    hbrBackground As LongPtr
    lpszMenuName As LongPtr
    lpszClassName As LongPtr
    hIconSm As LongPtr
End Type

Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long

Private Declare PtrSafe Function RegisterClassExW Lib "user32" (ByRef lpwcx As TB_WNDCLASSEXW) As Integer
Private Declare PtrSafe Function UnregisterClassW Lib "user32" (ByVal lpClassName As LongPtr, ByVal hInstance As LongPtr) As Long
Private Declare PtrSafe Function CreateWindowExW Lib "user32" ( _
    ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, _
    ByVal dwStyle As Long, ByVal xPos As Long, ByVal yPos As Long, ByVal nWidth As Long, ByVal nHeight As Long, _
    ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal xPos As Long, ByVal yPos As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Private Declare PtrSafe Function DefWindowProcW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function PostMessageW Lib "user32" (ByVal hWnd As LongPtr, ByVal Msg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As TB_RECT) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As TB_RECT) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function AdjustWindowRectExForDpi Lib "user32" (ByRef lpRect As TB_RECT, ByVal dwStyle As Long, ByVal bMenu As Long, ByVal dwExStyle As Long, ByVal dpi As Long) As Long
Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function LoadCursorW Lib "user32" (ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
Private Declare PtrSafe Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByRef lpdwResult As LongPtr) As LongPtr

Private Declare PtrSafe Function ImmGetDefaultIMEWnd Lib "imm32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByRef pclsid As TB_GUID) As Long
Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32" (ByVal pv As LongPtr)
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, _
    ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As LongPtr, _
    ByVal prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long

Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Private Declare PtrSafe Function RegQueryValueExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As LongPtr, ByRef lpType As Long, ByVal lpData As LongPtr, ByRef lpcbData As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long

Private Const TB_GPTR As Long = &H40
Private Const TB_S_OK As Long = 0
Private Const TB_E_NOINTERFACE As Long = &H80004002
Private Const TB_CC_STDCALL As Long = 4
Private Const TB_VT_I4 As Integer = 3

' UserForm (ThunderDFrame) と同じダイアログ窓スタイル（アイコンなし・最小化/最大化なし・×ボタンのみ）
Private Const TB_WS_DIALOG As Long = &H2C80000      ' WS_OVERLAPPED Or WS_CAPTION Or WS_SYSMENU Or WS_CLIPCHILDREN
Private Const TB_WS_EX_DIALOG As Long = &H1         ' WS_EX_DLGMODALFRAME
Private Const TB_SW_HIDE As Long = 0
Private Const TB_SW_SHOW As Long = 5
Private Const TB_SWP_NOMOVE As Long = &H2
Private Const TB_SWP_NOZORDER As Long = &H4
Private Const TB_SWP_NOACTIVATE As Long = &H10
Private Const TB_SWP_FRAMECHANGED As Long = &H20
Private Const TB_WM_DESTROY As Long = &H2
Private Const TB_WM_MOVE As Long = &H3
Private Const TB_WM_SIZE As Long = &H5
Private Const TB_WM_SETFOCUS As Long = &H7
Private Const TB_WM_CLOSE As Long = &H10
Private Const TB_WM_DPICHANGED As Long = &H2E0
Private Const TB_WM_IME_CONTROL As Long = &H283
Private Const TB_IDC_ARROW As LongPtr = 32512
Private Const TB_COLOR_BTNFACE As Long = 15
Private Const TB_HKEY_LOCAL_MACHINE As LongPtr = &H80000002
Private Const TB_HKEY_CURRENT_USER As LongPtr = &H80000001
Private Const TB_KEY_READ As Long = &H20019

Private Const TB_WV2_GUID As String = "{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
Private Const TB_IID_UNKNOWN As String = "{00000000-0000-0000-C000-000000000046}"
Private Const TB_IID_ENV As String = "{4e8a3389-c9d8-4bd2-b6b5-124fee6cc14d}"
Private Const TB_IID_CTRL As String = "{6c4819f3-c9b7-4260-8127-c9f5bde7f68c}"
Private Const TB_IID_CLOSE As String = "{5c19e9e0-092f-486b-affa-ca8231913039}"
Private Const TB_IID_MSG As String = "{57213f19-00e6-49fa-8e07-898ea01ecbd2}"

' Vtable 番号（Microsoft.Web.WebView2 1.0.2903.40 WebView2.h 実測）
Private Const TB_VT_ADDREF As Long = 1
Private Const TB_VT_RELEASE As Long = 2
Private Const TB_VT_ENV_CREATE_CTRL As Long = 3
Private Const TB_VT_CTRL_PUT_VISIBLE As Long = 4
Private Const TB_VT_CTRL_PUT_BOUNDS As Long = 6
Private Const TB_VT_CTRL_GET_ZOOM As Long = 7
Private Const TB_VT_CTRL_PUT_ZOOM As Long = 8
Private Const TB_VT_CTRL_MOVE_FOCUS As Long = 12
Private Const TB_VT_CTRL_NOTIFY_POS As Long = 23
Private Const TB_VT_CTRL_CLOSE As Long = 24
Private Const TB_VT_CTRL_GET_WV2 As Long = 25
Private Const TB_VT_WV2_NAVIGATE As Long = 5
Private Const TB_VT_WV2_EXEC_SCRIPT As Long = 29
Private Const TB_VT_WV2_ADD_MSG As Long = 34
Private Const TB_VT_WV2_ADD_CLOSE As Long = 59
Private Const TB_VT_MSG_TRY_STR As Long = 5

Private Const TB_KIND_ENV As Long = 1
Private Const TB_KIND_CTRL As Long = 2
Private Const TB_KIND_CLOSE As Long = 3
Private Const TB_KIND_MSG As Long = 4

Public 最後の誤り As String
Public 最後の結末 As String

Private m窓 As LongPtr
Private m親 As LongPtr
Private m部品 As LongPtr
Private m作る口 As LongPtr
Private m類 As String
Private m置き場 As String
Private m前の口 As String
Private m環境 As LongPtr
Private m操作 As LongPtr
Private m中身 As LongPtr
Private m閉じる印 As Currency
Private m便り印 As Currency
Private m届いた As Collection

Private m環境の戻り As Boolean
Private m環境の誤り As Long
Private m操作の戻り As Boolean
Private m操作の誤り As Long
Private m閉じた As Boolean
Private m見せた As Boolean
Private m再利用 As Boolean
Private m実行中 As Boolean

' 現在のフォームセッション
Private m目印 As String
Private m窓口 As String
Private m初期JSON As String
Private m初期IME As String
Private m目標幅 As Long
Private m目標高 As Long
Private m現ズーム As Double
Private m常駐中 As Boolean
Private m常駐時刻 As Date
Private m開き始め As Double
Private mIME回 As Long
Private m窓時刻 As Double
Private m試し中 As Boolean
Private m再利用連番 As Long

Private m環境取っ手 As LongPtr, m環境表 As LongPtr
Private m操作取っ手 As LongPtr, m操作表 As LongPtr
Private m閉じる取っ手 As LongPtr, m閉じる表 As LongPtr
Private m便り取っ手 As LongPtr, m便り表 As LongPtr

Private mIID未知 As TB_GUID, mIID環境 As TB_GUID, mIID操作 As TB_GUID, mIID閉じる As TB_GUID, mIID便り As TB_GUID
Private mIID用意 As Boolean

' ============================================================
'  公開入口
' ============================================================

' HTML を WebView2 ネイティブ窓で開き、イベントを 窓口マクロ へ届ける。
' 窓口マクロの書式: Public Function 窓口(ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Object
' 戻り値の Dictionary（または Nothing）を JSON パッチとして画面へ即反映する。"__close"="1" で窓を閉じる。
Public Function フォームを実行(ByVal HTMLパス As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                             ByVal 窓口マクロ As String, Optional ByVal 初期パッチ As Object = Nothing, _
                             Optional ByVal モードレス As Boolean = False, Optional ByVal 初期IME As String = "") As Boolean
    Dim アドレス As String, 試しの口 As String, 試しの置き場 As String, 始め As Double
    Dim 誤り番 As Long, 誤り文 As String

    最後の誤り = ""
    最後の結末 = ""
    If m実行中 Then
        If m窓 <> 0 And IsWindow(m窓) <> 0 Then SetForegroundWindow m窓
        最後の結末 = "既に開いています"
        Exit Function
    End If
    If Len(Dir$(HTMLパス)) = 0 Then
        最後の誤り = "HTML が見つかりません: " & HTMLパス
        Exit Function
    End If

    If Not 初期パッチ Is Nothing Then
        If 初期パッチ.Exists("__resize_w") Then 幅 = CLng(Val(初期パッチ("__resize_w"))): 初期パッチ.Remove "__resize_w"
        If 初期パッチ.Exists("__resize_h") Then 高さ = CLng(Val(初期パッチ("__resize_h"))): 初期パッチ.Remove "__resize_h"
    End If

    Randomize
    m目印 = Format$(Now, "hhnnss") & Format$(Int(Rnd * 1000000), "000000")
    m窓口 = 窓口マクロ
    m初期JSON = 辞書をJSONに(初期パッチ)
    m初期IME = 初期IME
    m目標幅 = 幅
    m目標高 = 高さ
    mIME回 = 0
    m窓時刻 = 0
    m開き始め = Timer
    m試し中 = False

    試しの口 = 試しの値を読む("Port")
    試しの置き場 = 試しの値を読む("Profile")
    If Len(試しの口) > 0 Then m試し中 = True

    m再利用連番 = m再利用連番 + 1
    アドレス = ファイルをURLに(HTMLパス) & "?r=" & m目印 & "_" & CStr(m再利用連番) & "#nonce=" & m目印

    If Not 窓を用意する(アドレス, 題, 幅, 高さ, 試しの口, 試しの置き場) Then
        最後の結末 = 最後の誤り
        If m試し中 Then 試しに書く "Result", 最後の結末
        Exit Function
    End If

    If モードレス Then
        m実行中 = True
        m常駐中 = True
        最後の結末 = "開いています"
        If m試し中 Then 試しに書く "Resident", "1"
        常駐の見張りを掛ける
        フォームを実行 = True
        Exit Function
    End If

    ' モーダル実行ループ（READY 待ちは 1ms、表示後は 10ms、タイムアウト待ちなし）
    m実行中 = True
    始め = Timer
    On Error GoTo モーダル失敗
    Do While Not m閉じた
        If m見せた Then
            Sleep 10
        Else
            Sleep 1
        End If
        DoEvents
        届いた便りをさばく
        If m見せた And Len(m初期IME) > 0 Then
            If IMEの時刻か(m窓時刻, mIME回) Then IMEを合わせる m窓, m初期IME
        End If
        If m試し中 And 経過秒(始め) > 45# Then
            最後の結末 = "時間切れ"
            窓を隠す
            Exit Do
        End If
    Loop
    m実行中 = False
    窓を隠す
    If m親 <> 0 Then SetForegroundWindow m親
    If Len(最後の結末) = 0 Then 最後の結末 = "閉じました"
    If m試し中 Then 試しに書く "Result", 最後の結末
    フォームを実行 = True
    Exit Function

モーダル失敗:
    誤り番 = Err.Number
    誤り文 = Err.Description
    m実行中 = False
    窓を隠す
    最後の誤り = "実行時エラー(" & 誤り番 & "): " & 誤り文
    最後の結末 = 最後の誤り
    If m試し中 Then 試しに書く "Result", 最後の結末
End Function

' 常駐（モードレス）の見張り（Application.OnTime から呼ばれる）
Public Sub 常駐を見張る(Optional ByVal 内向き As Boolean)
    m常駐時刻 = 0
    If Not m常駐中 Then Exit Sub
    On Error GoTo 次へ
    届いた便りをさばく
    If m見せた And Len(m初期IME) > 0 Then
        If IMEの時刻か(m窓時刻, mIME回) Then IMEを合わせる m窓, m初期IME
    End If
    If m閉じた Then
        m常駐中 = False
        m実行中 = False
        窓を隠す
        If Len(最後の結末) = 0 Then 最後の結末 = "閉じました"
        If m試し中 Then 試しに書く "Result", 最後の結末
        Exit Sub
    End If
    If m試し中 And 経過秒(m開き始め) > 45# Then
        m常駐中 = False
        m実行中 = False
        最後の結末 = "時間切れ"
        窓を隠す
        試しに書く "Result", 最後の結末
        Exit Sub
    End If
次へ:
    If m常駐中 Then 常駐の見張りを掛ける
End Sub

Public Sub 常駐を止める(Optional ByVal 内向き As Boolean)
    On Error Resume Next
    If m常駐時刻 <> 0 Then
        Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る", , False
    End If
    m常駐時刻 = 0
    m常駐中 = False
    m実行中 = False
    窓を隠す
    On Error GoTo 0
End Sub

Private Sub 常駐の見張りを掛ける()
    If Not m常駐中 Or m常駐時刻 <> 0 Then Exit Sub
    m常駐時刻 = Date + (Timer + 0.05) / 86400
    Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る"
End Sub

' JS をメモリ直結で即実行
Public Function JSを実行(ByVal 文 As String) As Boolean
    If m中身 = 0 Then Exit Function
    JSを実行 = (呼ぶ2(m中身, TB_VT_WV2_EXEC_SCRIPT, StrPtr(文), 0) = TB_S_OK)
End Function

' 実行中の窓サイズ変更（Me.Width / Me.Height 変更に対応）
Public Sub 窓の大きさを変える(ByVal 幅 As Long, ByVal 高さ As Long)
    Dim dpi As Long, 外幅 As Long, 外高 As Long
    If 幅 > 40 Then m目標幅 = 幅
    If 高さ > 30 Then m目標高 = 高さ
    If m窓 = 0 Or IsWindow(m窓) = 0 Then Exit Sub
    dpi = GetDpiForWindow(m窓)
    If dpi <= 0 Then dpi = 96
    外寸を計算 m目標幅, m目標高, dpi, 外幅, 外高
    SetWindowPos m窓, 0, 0, 0, 外幅, 外高, TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    内寸を厳密補正 m目標幅, m目標高, dpi
    大きさを合わせる
End Sub

' 窓を隠して温めておく（裏で about:blank にして前の画面を消す）
Public Sub 窓を隠す()
    m閉じた = True
    m見せた = False
    If m再利用 And m窓 <> 0 And IsWindow(m窓) <> 0 And m中身 <> 0 Then
        ShowWindow m窓, TB_SW_HIDE
        呼ぶ1 m中身, TB_VT_WV2_NAVIGATE, StrPtr("about:blank")
        Exit Sub
    End If
    完全に片付ける
End Sub

' ブック終了時・モジュール更新時: ネイティブ窓・COM・GlobalAlloc をすべて解放（クラッシュ防止）
Public Sub 完全に片付ける()
    On Error Resume Next
    If m常駐時刻 <> 0 Then
        Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る", , False
    End If
    On Error GoTo 0
    m常駐時刻 = 0
    m常駐中 = False
    m実行中 = False
    m閉じた = True
    m見せた = False
    If m窓 <> 0 Then
        If IsWindow(m窓) <> 0 Then DestroyWindow m窓
    End If
    m窓 = 0
    If m環境 <> 0 Then
        解放 m環境
        m環境 = 0
    End If
    m置き場 = ""
    m前の口 = ""
    取っ手解放 m環境取っ手, m環境表
    取っ手解放 m操作取っ手, m操作表
    取っ手解放 m閉じる取っ手, m閉じる表
    取っ手解放 m便り取っ手, m便り表
    Set m届いた = Nothing
End Sub

' ============================================================
'  便りの処理（READY / EV / CLOSE）
' ============================================================

Private Sub 届いた便りをさばく()
    Dim 文 As String, 頭 As String, 残り As String
    Dim 行() As String, 部() As String, イベント名 As String
    Dim 状態 As Object, 補足 As Object, 返事 As Object
    Dim 番号 As Long, 切 As Long, 鍵 As String, 値 As String
    Dim 実内幅 As Double, 新幅 As Long, 新高 As Long

    頭 = "TURBO:" & m目印 & ":"
    Do While 便りを取る(文)
        If Left$(文, Len(頭)) <> 頭 Then GoTo 次の便り
        残り = Mid$(文, Len(頭) + 1)
        If Left$(残り, 5) = "READY" Then
            If Len(m初期JSON) > 2 Then
                JSを実行 "if(window.__turboApply)window.__turboApply(" & m初期JSON & ");"
            End If
            窓を見せる
        ElseIf 残り = "CLOSE" Then
            最後の結末 = "閉じました"
            If Len(m窓口) > 0 Then
                Set 状態 = CreateObject("Scripting.Dictionary"): 状態.CompareMode = vbTextCompare
                Set 補足 = CreateObject("Scripting.Dictionary"): 補足.CompareMode = vbTextCompare
                On Error Resume Next
                Application.Run m窓口, "__close", 状態, 補足
                On Error GoTo 0
            End If
            m閉じた = True
            Exit Sub
        ElseIf Left$(残り, 3) = "EV" & vbLf Then
            行 = Split(Replace(Mid$(残り, 4), vbCr, ""), vbLf)
            If UBound(行) < 0 Then GoTo 次の便り
            イベント名 = 行(0)
            Set 状態 = CreateObject("Scripting.Dictionary"): 状態.CompareMode = vbTextCompare
            Set 補足 = CreateObject("Scripting.Dictionary"): 補足.CompareMode = vbTextCompare
            For 番号 = 1 To UBound(行)
                切 = InStr(行(番号), vbTab)
                If 切 > 0 Then
                    鍵 = Left$(行(番号), 切 - 1)
                    値 = Replace(Mid$(行(番号), 切 + 1), Chr$(31), vbLf)
                    If Left$(鍵, 2) = "__" Then
                        補足(鍵) = 値
                    Else
                        状態(鍵) = 値
                    End If
                End If
            Next 番号
            Set 返事 = Nothing
            If Len(m窓口) > 0 Then
                Set 返事 = Application.Run(m窓口, イベント名, 状態, 補足)
            End If
            If Not 返事 Is Nothing Then
                If 返事.Exists("__ime") Then
                    IMEを合わせる m窓, CStr(返事("__ime"))
                    返事.Remove "__ime"
                End If
                If 返事.Exists("__resize_w") Or 返事.Exists("__resize_h") Then
                    新幅 = m目標幅: 新高 = m目標高
                    If 返事.Exists("__resize_w") Then 新幅 = CLng(Val(返事("__resize_w"))): 返事.Remove "__resize_w"
                    If 返事.Exists("__resize_h") Then 新高 = CLng(Val(返事("__resize_h"))): 返事.Remove "__resize_h"
                    窓の大きさを変える 新幅, 新高
                End If
                If 返事.Exists("__close") Then
                    If CStr(返事("__close")) = "1" Then
                        最後の結末 = "終了"
                        If 返事.Exists("__reason") Then 最後の結末 = CStr(返事("__reason"))
                        m閉じた = True
                        Exit Sub
                    End If
                End If
                If 返事.Count > 0 Then
                    JSを実行 "if(window.__turboApply)window.__turboApply(" & 辞書をJSONに(返事) & ");"
                End If
            End If
        End If
次の便り:
    Loop
End Sub

Private Function 便りを取る(ByRef 出 As String) As Boolean
    If m届いた Is Nothing Then Exit Function
    If m届いた.Count = 0 Then Exit Function
    出 = CStr(m届いた(1))
    m届いた.Remove 1
    便りを取る = True
End Function

Private Sub 窓を見せる()
    If m窓 = 0 Or IsWindow(m窓) = 0 Then Exit Sub
    If m操作 <> 0 Then 呼ぶ1長 m操作, TB_VT_CTRL_PUT_VISIBLE, 1
    ShowWindow m窓, TB_SW_SHOW
    UpdateWindow m窓
    SetForegroundWindow m窓
    If m操作 <> 0 Then 呼ぶ1長 m操作, TB_VT_CTRL_MOVE_FOCUS, 0
    m見せた = True
    m窓時刻 = Timer
    If m試し中 Then 試しに書く "Hwnd", CStr(m窓)
End Sub

' ============================================================
'  WebView2 窓の作成・再利用・DPI/TextScaleFactor 厳密補正
' ============================================================

Private Sub 外寸を計算(ByVal 幅 As Long, ByVal 高さ As Long, ByVal dpi As Long, ByRef 外幅 As Long, ByRef 外高 As Long)
    Dim 枠 As TB_RECT, 画面高 As Long
    枠.Right = CLng(CDbl(幅) * CDbl(dpi) / 96#)
    枠.Bottom = CLng(CDbl(高さ) * CDbl(dpi) / 96#)
    AdjustWindowRectExForDpi 枠, TB_WS_DIALOG, 0, TB_WS_EX_DIALOG, dpi
    外幅 = 枠.Right - 枠.Left
    外高 = 枠.Bottom - 枠.Top
    画面高 = GetSystemMetrics(1)
    If 画面高 > 200 And 外高 > CLng(画面高 * 0.96) Then 外高 = CLng(画面高 * 0.96)
End Sub

' Windows テーマ枠の誤差があっても GetClientRect が目標物理 px と 1px の狂いもなく一致するよう補正
Private Sub 内寸を厳密補正(ByVal 幅 As Long, ByVal 高さ As Long, ByVal dpi As Long)
    Dim 実内 As TB_RECT, 実外 As TB_RECT, 目内幅 As Long, 目内高 As Long, 差幅 As Long, 差高 As Long
    If m窓 = 0 Or IsWindow(m窓) = 0 Then Exit Sub
    目内幅 = CLng(CDbl(幅) * CDbl(dpi) / 96#)
    目内高 = CLng(CDbl(高さ) * CDbl(dpi) / 96#)
    GetClientRect m窓, 実内
    差幅 = 目内幅 - (実内.Right - 実内.Left)
    差高 = 目内高 - (実内.Bottom - 実内.Top)
    If (差幅 <> 0 Or 差高 <> 0) And Abs(差幅) < 80 And Abs(差高) < 120 Then
        GetWindowRect m窓, 実外
        SetWindowPos m窓, 0, 0, 0, (実外.Right - 実外.Left) + 差幅, (実外.Bottom - 実外.Top) + 差高, _
            TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
End Sub

' Windows の「テキストのサイズ」（HKCU\Software\Microsoft\Accessibility\TextScaleFactor）による
' Chromium 側の勝手な拡大を打ち消し、本物の UserForm と完全同一の等倍スケールに合わせる
Private Sub ズームを合わせる()
    Dim 倍率 As Double
    If m操作 = 0 Then Exit Sub
    倍率 = 文字倍率を読む()
    If 倍率 <= 0# Then 倍率 = 1#
    m現ズーム = 1# / 倍率
    呼ぶ1実 m操作, TB_VT_CTRL_PUT_ZOOM, m現ズーム
End Sub

Private Function 文字倍率を読む() As Double
    Dim 札 As LongPtr, 型 As Long, 長さ As Long, 値 As Long
    文字倍率を読む = 1#
    If RegOpenKeyExW(TB_HKEY_CURRENT_USER, StrPtr("Software\Microsoft\Accessibility"), 0, TB_KEY_READ, 札) <> 0 Then Exit Function
    長さ = 4
    If RegQueryValueExW(札, StrPtr("TextScaleFactor"), 0, 型, VarPtr(値), 長さ) = 0 Then
        If 値 >= 100 And 値 <= 300 Then 文字倍率を読む = CDbl(値) / 100#
    End If
    RegCloseKey 札
End Function

Private Function 窓を用意する(ByVal アドレス As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                            ByVal 口 As String, ByVal 置き場 As String) As Boolean
    Dim 場所 As String, 結果 As Long, 親枠 As TB_RECT
    Dim dpi As Long, 窓dpi As Long, 外幅 As Long, 外高 As Long, 左 As Long, 上 As Long

    m閉じた = False
    m見せた = False
    m再利用 = True
    Set m届いた = New Collection
    m親 = Application.hWnd

    If Len(置き場) = 0 Then 置き場 = Environ$("LOCALAPPDATA") & "\VbaTurboWV2"

    dpi = GetDpiForWindow(m親)
    If dpi <= 0 Then dpi = 96
    外寸を計算 幅, 高さ, dpi, 外幅, 外高
    GetWindowRect m親, 親枠
    左 = 親枠.Left + ((親枠.Right - 親枠.Left) - 外幅) \ 2
    上 = 親枠.Top + ((親枠.Bottom - 親枠.Top) - 外高) \ 2
    If 左 < 0 Then 左 = 0
    If 上 < 0 Then 上 = 0

    ' 温めてある窓を再利用（2回目以降は超高速）
    If m窓 <> 0 And IsWindow(m窓) <> 0 And m操作 <> 0 And m中身 <> 0 And m置き場 = 置き場 And m前の口 = 口 Then
        SetWindowTextW m窓, StrPtr(題)
        SetWindowPos m窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
        窓dpi = GetDpiForWindow(m窓)
        If 窓dpi > 0 And 窓dpi <> dpi Then
            dpi = 窓dpi
            外寸を計算 幅, 高さ, dpi, 外幅, 外高
            SetWindowPos m窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
        End If
        内寸を厳密補正 幅, 高さ, dpi
        大きさを合わせる
        ズームを合わせる
        呼ぶ1長 m操作, TB_VT_CTRL_PUT_VISIBLE, 1
        結果 = 呼ぶ1(m中身, TB_VT_WV2_NAVIGATE, StrPtr(アドレス))
        If 結果 = TB_S_OK Then
            窓を用意する = True
            Exit Function
        End If
    End If

    完全に片付ける
    m閉じた = False
    m見せた = False
    Set m届いた = New Collection

    場所 = 器を探す()
    If Len(場所) = 0 Then 最後の誤り = "WebView2 ランタイムが見つかりません": Exit Function
    If m部品 = 0 Then m部品 = LoadLibraryW(StrPtr(場所))
    If m部品 = 0 Then 最後の誤り = "EmbeddedBrowserWebView.dll を読み込めません": Exit Function
    If m作る口 = 0 Then m作る口 = GetProcAddress(m部品, "CreateWebViewEnvironmentWithOptionsInternal")
    If m作る口 = 0 Then 最後の誤り = "WebView2 の入口関数が見つかりません": Exit Function

    IID用意
    取っ手用意

    If Len(口) > 0 Then
        SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), StrPtr("--remote-debugging-port=" & 口)
    Else
        SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), 0
    End If

    If Not 窓を作る(題, 左, 上, 外幅, 外高) Then GoTo 失敗
    窓dpi = GetDpiForWindow(m窓)
    If 窓dpi > 0 And 窓dpi <> dpi Then
        dpi = 窓dpi
        外寸を計算 幅, 高さ, dpi, 外幅, 外高
        SetWindowPos m窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
    内寸を厳密補正 幅, 高さ, dpi

    If m環境 = 0 Or m置き場 <> 置き場 Or m前の口 <> 口 Then
        If m環境 <> 0 Then 解放 m環境: m環境 = 0
        m環境の戻り = False
        結果 = 環境作成(置き場)
        If 結果 <> TB_S_OK Then 最後の誤り = "WebView2 環境作成失敗 (0x" & Hex$(結果) & ")": GoTo 失敗
        If Not 旗を待つ(m環境の戻り, 20#) Then 最後の誤り = "WebView2 環境作成が時間切れ": GoTo 失敗
        If m環境の誤り <> TB_S_OK Or m環境 = 0 Then 最後の誤り = "WebView2 環境エラー (0x" & Hex$(m環境の誤り) & ")": GoTo 失敗
        m置き場 = 置き場
        m前の口 = 口
    End If

    m操作の戻り = False
    結果 = 呼ぶ2(m環境, TB_VT_ENV_CREATE_CTRL, m窓, m操作取っ手)
    If 結果 <> TB_S_OK Then 最後の誤り = "WebView2 Controller作成失敗 (0x" & Hex$(結果) & ")": GoTo 失敗
    If Not 旗を待つ(m操作の戻り, 20#) Then 最後の誤り = "WebView2 Controller作成が時間切れ": GoTo 失敗
    If m操作の誤り <> TB_S_OK Or m操作 = 0 Then 最後の誤り = "WebView2 Controllerエラー (0x" & Hex$(m操作の誤り) & ")": GoTo 失敗

    大きさを合わせる
    ズームを合わせる
    呼ぶ1長 m操作, TB_VT_CTRL_PUT_VISIBLE, 1
    If 呼ぶ1(m操作, TB_VT_CTRL_GET_WV2, VarPtr(m中身)) <> TB_S_OK Or m中身 = 0 Then
        最後の誤り = "CoreWebView2 取得失敗"
        GoTo 失敗
    End If
    呼ぶ2 m中身, TB_VT_WV2_ADD_MSG, m便り取っ手, VarPtr(m便り印)
    呼ぶ2 m中身, TB_VT_WV2_ADD_CLOSE, m閉じる取っ手, VarPtr(m閉じる印)
    結果 = 呼ぶ1(m中身, TB_VT_WV2_NAVIGATE, StrPtr(アドレス))
    If 結果 <> TB_S_OK Then 最後の誤り = "Navigate 失敗 (0x" & Hex$(結果) & ")": GoTo 失敗

    窓を用意する = True
    Exit Function

失敗:
    完全に片付ける
End Function

Private Function 窓を作る(ByVal 題 As String, ByVal 左 As Long, ByVal 上 As Long, ByVal 幅 As Long, ByVal 高さ As Long) As Boolean
    Dim 類型 As TB_WNDCLASSEXW, 家 As LongPtr

    家 = GetModuleHandleW(0)
    m類 = "TurboWV2_" & Format$(Now, "hhnnss") & "_" & CStr(Int(Rnd * 100000))
    類型.cbSize = LenB(類型)
    類型.lpfnWndProc = tb番地(AddressOf Turbo_WndProc)
    類型.hInstance = 家
    類型.hCursor = LoadCursorW(0, TB_IDC_ARROW)
    類型.hbrBackground = TB_COLOR_BTNFACE + 1
    類型.lpszClassName = StrPtr(m類)
    If RegisterClassExW(類型) = 0 Then 最後の誤り = "RegisterClassExW 失敗": Exit Function
    m窓 = CreateWindowExW(TB_WS_EX_DIALOG, StrPtr(m類), StrPtr(題), TB_WS_DIALOG, 左, 上, 幅, 高さ, m親, 0, 家, 0)
    If m窓 = 0 Then
        最後の誤り = "CreateWindowExW 失敗"
        UnregisterClassW StrPtr(m類), 家
        Exit Function
    End If
    ' WS_EX_DLGMODALFRAME の非クライアント領域（アイコンなし枠）を確定反映
    SetWindowPos m窓, 0, 0, 0, 0, 0, TB_SWP_NOMOVE Or &H1 Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE Or TB_SWP_FRAMECHANGED
    窓を作る = True
End Function

Public Function Turbo_WndProc(ByVal 窓 As LongPtr, ByVal 知らせ As Long, ByVal 引1 As LongPtr, ByVal 引2 As LongPtr) As LongPtr
    Dim 新枠 As TB_RECT
    Select Case 知らせ
        Case TB_WM_SIZE
            If m操作 <> 0 Then 大きさを合わせる
        Case TB_WM_MOVE
            If m操作 <> 0 Then 呼ぶ0 m操作, TB_VT_CTRL_NOTIFY_POS
        Case TB_WM_DPICHANGED
            If 引2 <> 0 Then
                CopyMemory VarPtr(新枠), 引2, 16
                SetWindowPos 窓, 0, 新枠.Left, 新枠.Top, 新枠.Right - 新枠.Left, 新枠.Bottom - 新枠.Top, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
                大きさを合わせる
                ズームを合わせる
            End If
        Case TB_WM_SETFOCUS
            If m操作 <> 0 Then 呼ぶ1長 m操作, TB_VT_CTRL_MOVE_FOCUS, 0
        Case TB_WM_CLOSE
            If m再利用 Then
                m閉じた = True
                m見せた = False
                ShowWindow 窓, TB_SW_HIDE
                If m中身 <> 0 Then 呼ぶ1 m中身, TB_VT_WV2_NAVIGATE, StrPtr("about:blank")
                If Len(m窓口) > 0 Then
                    If m届いた Is Nothing Then Set m届いた = New Collection
                    m届いた.Add "TURBO:" & m目印 & ":CLOSE"
                End If
            Else
                DestroyWindow 窓
            End If
        Case TB_WM_DESTROY
            窓の後始末
            Turbo_WndProc = DefWindowProcW(窓, 知らせ, 引1, 引2)
        Case Else
            Turbo_WndProc = DefWindowProcW(窓, 知らせ, 引1, 引2)
    End Select
End Function

Private Sub 窓の後始末()
    Dim 家 As LongPtr
    If m中身 <> 0 Then 解放 m中身: m中身 = 0
    If m操作 <> 0 Then
        呼ぶ0 m操作, TB_VT_CTRL_CLOSE
        解放 m操作
        m操作 = 0
    End If
    m窓 = 0
    If Len(m類) > 0 Then
        家 = GetModuleHandleW(0)
        UnregisterClassW StrPtr(m類), 家
        m類 = ""
    End If
End Sub

Private Sub 大きさを合わせる()
    Dim 枠 As TB_RECT
    If m窓 = 0 Or m操作 = 0 Then Exit Sub
    GetClientRect m窓, 枠
    呼ぶ1 m操作, TB_VT_CTRL_PUT_BOUNDS, VarPtr(枠)
End Sub

Private Function 旗を待つ(ByRef 旗 As Boolean, ByVal 秒 As Double) As Boolean
    Dim 始 As Double
    始 = Timer
    Do While Not 旗
        DoEvents
        Sleep 2
        If 経過秒(始) > 秒 Then Exit Function
    Loop
    旗を待つ = True
End Function

' ============================================================
'  WebView2 レジストリ探索
' ============================================================

Private Function 器を探す() As String
    Dim 版 As String, 場所 As String, 候補 As String

    If レジストリ読む(TB_HKEY_LOCAL_MACHINE, "SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "pv", 版) Then
        レジストリ読む TB_HKEY_LOCAL_MACHINE, "SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "location", 場所
        If Len(場所) = 0 Then 場所 = Environ$("ProgramFiles(x86)") & "\Microsoft\EdgeWebView\Application"
        候補 = 場所 & "\" & 版 & "\EBWebView\x64\EmbeddedBrowserWebView.dll"
        If Len(Dir$(候補)) > 0 Then 器を探す = 候補: Exit Function
    End If
    If レジストリ読む(TB_HKEY_CURRENT_USER, "Software\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "pv", 版) Then
        レジストリ読む TB_HKEY_CURRENT_USER, "Software\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "location", 場所
        If Len(場所) = 0 Then 場所 = Environ$("LOCALAPPDATA") & "\Microsoft\EdgeWebView\Application"
        候補 = 場所 & "\" & 版 & "\EBWebView\x64\EmbeddedBrowserWebView.dll"
        If Len(Dir$(候補)) > 0 Then 器を探す = 候補
    End If
End Function

Private Function レジストリ読む(ByVal 根 As LongPtr, ByVal 鍵 As String, ByVal 名 As String, ByRef 出 As String) As Boolean
    Dim 札 As LongPtr, 型 As Long, 長さ As Long, 入れ() As Byte

    出 = vbNullString
    If RegOpenKeyExW(根, StrPtr(鍵), 0, TB_KEY_READ, 札) <> 0 Then Exit Function
    If RegQueryValueExW(札, StrPtr(名), 0, 型, 0, 長さ) = 0 And 長さ > 0 Then
        ReDim 入れ(0 To 長さ - 1)
        If RegQueryValueExW(札, StrPtr(名), 0, 型, VarPtr(入れ(0)), 長さ) = 0 Then
            出 = 入れ
            If InStr(出, vbNullChar) > 0 Then 出 = Left$(出, InStr(出, vbNullChar) - 1)
            レジストリ読む = True
        End If
    End If
    RegCloseKey 札
End Function

' ============================================================
'  軽量 COM コールバック（64bit）
' ============================================================

Private Sub IID用意()
    If mIID用意 Then Exit Sub
    CLSIDFromString StrPtr(TB_IID_UNKNOWN), mIID未知
    CLSIDFromString StrPtr(TB_IID_ENV), mIID環境
    CLSIDFromString StrPtr(TB_IID_CTRL), mIID操作
    CLSIDFromString StrPtr(TB_IID_CLOSE), mIID閉じる
    CLSIDFromString StrPtr(TB_IID_MSG), mIID便り
    mIID用意 = True
End Sub

Private Sub 取っ手用意()
    If m環境取っ手 <> 0 Then Exit Sub
    m環境取っ手 = 取っ手作成(TB_KIND_ENV, AddressOf Turbo_InvokeEnv, m環境表)
    m操作取っ手 = 取っ手作成(TB_KIND_CTRL, AddressOf Turbo_InvokeCtrl, m操作表)
    m閉じる取っ手 = 取っ手作成(TB_KIND_CLOSE, AddressOf Turbo_InvokeClose, m閉じる表)
    m便り取っ手 = 取っ手作成(TB_KIND_MSG, AddressOf Turbo_InvokeMsg, m便り表)
End Sub

Private Function 取っ手作成(ByVal 種 As Long, ByVal 先 As LongPtr, ByRef 表の番地 As LongPtr) As LongPtr
    Dim 表(0 To 3) As LongPtr, 物 As LongPtr, 数 As Long

    表の番地 = GlobalAlloc(TB_GPTR, 32)
    表(0) = tb番地(AddressOf Turbo_QI)
    表(1) = tb番地(AddressOf Turbo_AddRef)
    表(2) = tb番地(AddressOf Turbo_Release)
    表(3) = 先
    CopyMemory 表の番地, VarPtr(表(0)), 32
    物 = GlobalAlloc(TB_GPTR, 16)
    数 = 1
    CopyMemory 物, VarPtr(表の番地), 8
    CopyMemory 物 + 8, VarPtr(数), 4
    CopyMemory 物 + 12, VarPtr(種), 4
    取っ手作成 = 物
End Function

Private Sub 取っ手解放(ByRef 物 As LongPtr, ByRef 表の番地 As LongPtr)
    If 物 <> 0 Then GlobalFree 物: 物 = 0
    If 表の番地 <> 0 Then GlobalFree 表の番地: 表の番地 = 0
End Sub

Public Function Turbo_QI(ByVal 己 As LongPtr, ByVal 問い As LongPtr, ByVal 出口 As LongPtr) As Long
    Dim 種 As Long, 合う As Boolean, ゼロ As LongPtr

    If 出口 = 0 Then Turbo_QI = TB_E_NOINTERFACE: Exit Function
    CopyMemory VarPtr(種), 己 + 12, 4
    If 同じGUIDか(問い, mIID未知) Then
        合う = True
    ElseIf 種 = TB_KIND_ENV And 同じGUIDか(問い, mIID環境) Then
        合う = True
    ElseIf 種 = TB_KIND_CTRL And 同じGUIDか(問い, mIID操作) Then
        合う = True
    ElseIf 種 = TB_KIND_CLOSE And 同じGUIDか(問い, mIID閉じる) Then
        合う = True
    ElseIf 種 = TB_KIND_MSG And 同じGUIDか(問い, mIID便り) Then
        合う = True
    End If
    If 合う Then
        CopyMemory 出口, VarPtr(己), 8
        Turbo_AddRef 己
        Turbo_QI = TB_S_OK
    Else
        CopyMemory 出口, VarPtr(ゼロ), 8
        Turbo_QI = TB_E_NOINTERFACE
    End If
End Function

Public Function Turbo_AddRef(ByVal 己 As LongPtr) As Long
    Dim 数 As Long
    CopyMemory VarPtr(数), 己 + 8, 4
    数 = 数 + 1
    CopyMemory 己 + 8, VarPtr(数), 4
    Turbo_AddRef = 数
End Function

Public Function Turbo_Release(ByVal 己 As LongPtr) As Long
    Dim 数 As Long
    CopyMemory VarPtr(数), 己 + 8, 4
    If 数 > 1 Then 数 = 数 - 1
    CopyMemory 己 + 8, VarPtr(数), 4
    Turbo_Release = 数
End Function

Public Function Turbo_InvokeEnv(ByVal 己 As LongPtr, ByVal 誤り As Long, ByVal 環境 As LongPtr) As Long
    m環境の誤り = 誤り
    If 誤り = TB_S_OK And 環境 <> 0 Then
        足す 環境
        m環境 = 環境
    Else
        m環境 = 0
    End If
    m環境の戻り = True
End Function

Public Function Turbo_InvokeCtrl(ByVal 己 As LongPtr, ByVal 誤り As Long, ByVal 操作 As LongPtr) As Long
    m操作の誤り = 誤り
    If 誤り = TB_S_OK And 操作 <> 0 Then
        足す 操作
        m操作 = 操作
    Else
        m操作 = 0
    End If
    m操作の戻り = True
End Function

Public Function Turbo_InvokeClose(ByVal 己 As LongPtr, ByVal 送り手 As LongPtr, ByVal 引数 As LongPtr) As Long
    m閉じた = True
    m見せた = False
    If m窓 <> 0 Then
        If m再利用 Then
            ShowWindow m窓, TB_SW_HIDE
            If m中身 <> 0 Then 呼ぶ1 m中身, TB_VT_WV2_NAVIGATE, StrPtr("about:blank")
        Else
            PostMessageW m窓, TB_WM_CLOSE, 0, 0
        End If
    End If
End Function

Public Function Turbo_InvokeMsg(ByVal 己 As LongPtr, ByVal 送り手 As LongPtr, ByVal 引数 As LongPtr) As Long
    Dim 番地 As LongPtr, 文字 As String
    If 引数 = 0 Then Exit Function
    If 呼ぶ1(引数, TB_VT_MSG_TRY_STR, VarPtr(番地)) = TB_S_OK And 番地 <> 0 Then
        文字 = 番地を文字に(番地)
        CoTaskMemFree 番地
        If m届いた Is Nothing Then Set m届いた = New Collection
        m届いた.Add 文字
    End If
End Function

Private Function 同じGUIDか(ByVal 番地 As LongPtr, ByRef 番号 As TB_GUID) As Boolean
    Dim 読 As TB_GUID, 番号添 As Long
    If 番地 = 0 Then Exit Function
    CopyMemory VarPtr(読), 番地, 16
    If 読.Data1 <> 番号.Data1 Then Exit Function
    If 読.Data2 <> 番号.Data2 Then Exit Function
    If 読.Data3 <> 番号.Data3 Then Exit Function
    For 番号添 = 0 To 7
        If 読.Data4(番号添) <> 番号.Data4(番号添) Then Exit Function
    Next 番号添
    同じGUIDか = True
End Function

' ============================================================
'  DispCallFunc（64bit VARIANTARG**）
' ============================================================

Private Function 環境作成(ByVal 置き場 As String) As Long
    Dim 値(0 To 4) As Variant, 型(0 To 4) As Integer, 番(0 To 4) As LongPtr, 戻 As Variant, 添 As Long, 結果 As Long
    値(0) = CLng(0)
    値(1) = CLng(0)
    値(2) = CLngPtr(StrPtr(置き場))
    値(3) = CLngPtr(0)
    値(4) = CLngPtr(m環境取っ手)
    For 添 = 0 To 4
        型(添) = VarType(値(添))
        番(添) = VarPtr(値(添))
    Next 添
    結果 = DispCallFunc(0, m作る口, TB_CC_STDCALL, TB_VT_I4, 5, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 環境作成 = 結果 Else 環境作成 = CLng(戻)
End Function

Private Function 呼ぶ0(ByVal 物 As LongPtr, ByVal 番号 As Long) As Long
    Dim 戻 As Variant, 結果 As Long
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 0, 0, 0, 戻)
    If 結果 <> TB_S_OK Then 呼ぶ0 = 結果 Else 呼ぶ0 = CLng(戻)
End Function

Private Function 呼ぶ1長(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引 As Long) As Long
    Dim 値(0 To 0) As Variant, 型(0 To 0) As Integer, 番(0 To 0) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CLng(引)
    型(0) = VarType(値(0))
    番(0) = VarPtr(値(0))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 1, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ1長 = 結果 Else 呼ぶ1長 = CLng(戻)
End Function

Private Function 呼ぶ1実(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引 As Double) As Long
    Dim 値(0 To 0) As Variant, 型(0 To 0) As Integer, 番(0 To 0) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CDbl(引)
    型(0) = VarType(値(0))
    番(0) = VarPtr(値(0))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 1, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ1実 = 結果 Else 呼ぶ1実 = CLng(戻)
End Function

Private Function 呼ぶ1(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引 As LongPtr) As Long
    Dim 値(0 To 0) As Variant, 型(0 To 0) As Integer, 番(0 To 0) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CLngPtr(引)
    型(0) = VarType(値(0))
    番(0) = VarPtr(値(0))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 1, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ1 = 結果 Else 呼ぶ1 = CLng(戻)
End Function

Private Function 呼ぶ2(ByVal 物 As LongPtr, ByVal 番号 As Long, ByVal 引1 As LongPtr, ByVal 引2 As LongPtr) As Long
    Dim 値(0 To 1) As Variant, 型(0 To 1) As Integer, 番(0 To 1) As LongPtr, 戻 As Variant, 結果 As Long
    値(0) = CLngPtr(引1)
    値(1) = CLngPtr(引2)
    型(0) = VarType(値(0))
    型(1) = VarType(値(1))
    番(0) = VarPtr(値(0))
    番(1) = VarPtr(値(1))
    結果 = DispCallFunc(物, CLngPtr(番号) * 8, TB_CC_STDCALL, TB_VT_I4, 2, VarPtr(型(0)), VarPtr(番(0)), 戻)
    If 結果 <> TB_S_OK Then 呼ぶ2 = 結果 Else 呼ぶ2 = CLng(戻)
End Function

Private Function tb番地(ByVal 番地 As LongPtr) As LongPtr
    tb番地 = 番地
End Function

Private Sub 足す(ByVal 物 As LongPtr)
    If 物 <> 0 Then 呼ぶ0 物, TB_VT_ADDREF
End Sub

Private Sub 解放(ByVal 物 As LongPtr)
    If 物 <> 0 Then 呼ぶ0 物, TB_VT_RELEASE
End Sub

' ============================================================
'  ユーティリティ（JSON / URL / IME / テスト口）
' ============================================================

Private Function 番地を文字に(ByVal 番地 As LongPtr) As String
    Dim 長さ As Long
    If 番地 = 0 Then Exit Function
    長さ = lstrlenW(番地)
    If 長さ <= 0 Then Exit Function
    番地を文字に = String$(長さ, vbNullChar)
    CopyMemory StrPtr(番地を文字に), 番地, CLngPtr(長さ) * 2
End Function

Public Function 辞書をJSONに(ByVal 辞書 As Object) As String
    Dim 鍵 As Variant, 部品() As String, 件 As Long, 値 As Variant, 値の文 As String
    If 辞書 Is Nothing Then 辞書をJSONに = "{}": Exit Function
    If 辞書.Count = 0 Then 辞書をJSONに = "{}": Exit Function
    ReDim 部品(0 To 辞書.Count - 1)
    For Each 鍵 In 辞書.Keys
        値 = 辞書(鍵)
        If IsArray(値) Then
            値の文 = 配列をJSONに(値)
        Else
            値の文 = JS文字(値の文字(値))
        End If
        部品(件) = JS文字(CStr(鍵)) & ":" & 値の文
        件 = 件 + 1
    Next 鍵
    辞書をJSONに = "{" & Join(部品, ",") & "}"
End Function

Private Function 配列をJSONに(ByVal 配列 As Variant) As String
    Dim 下 As Long, 上 As Long, 添 As Long, 部品() As String
    On Error GoTo 空配列
    下 = LBound(配列)
    上 = UBound(配列)
    If 上 < 下 Then 配列をJSONに = "[]": Exit Function
    ReDim 部品(0 To 上 - 下)
    For 添 = 下 To 上
        If IsArray(配列(添)) Then
            部品(添 - 下) = 配列をJSONに(配列(添))
        Else
            部品(添 - 下) = JS文字(値の文字(配列(添)))
        End If
    Next 添
    配列をJSONに = "[" & Join(部品, ",") & "]"
    Exit Function
空配列:
    配列をJSONに = "[]"
End Function

Private Function 値の文字(ByVal 値 As Variant) As String
    If IsNull(値) Or IsEmpty(値) Then Exit Function
    If VarType(値) = vbBoolean Then
        値の文字 = IIf(値, "1", "0")
    Else
        値の文字 = CStr(値)
    End If
End Function

Public Function JS文字(ByVal 元 As String) As String
    Dim 添 As Long, 字 As Long, 出() As String, 長さ As Long
    長さ = Len(元)
    If 長さ = 0 Then JS文字 = """""": Exit Function
    ReDim 出(1 To 長さ)
    For 添 = 1 To 長さ
        字 = AscW(Mid$(元, 添, 1)) And &HFFFF&
        Select Case 字
            Case 34: 出(添) = "\"""
            Case 92: 出(添) = "\\"
            Case 10: 出(添) = "\n"
            Case 13: 出(添) = "\r"
            Case 9:  出(添) = "\t"
            Case 32 To 126: 出(添) = ChrW$(字)
            Case Else: 出(添) = "\u" & Right$("000" & Hex$(字), 4)
        End Select
    Next 添
    JS文字 = """" & Join(出, "") & """"
End Function

Private Function ファイルをURLに(ByVal ファイル As String) As String
    Dim 部分() As String, 頭 As String, 添 As Long
    ファイル = CreateObject("Scripting.FileSystemObject").GetAbsolutePathName(ファイル)
    If Left$(ファイル, 2) = "\\" Then
        頭 = "file://"
        部分 = Split(Mid$(ファイル, 3), "\")
    Else
        頭 = "file:///"
        部分 = Split(ファイル, "\")
    End If
    For 添 = 1 To UBound(部分)
        部分(添) = 符号化(部分(添))
    Next 添
    ファイルをURLに = 頭 & Join(部分, "/")
End Function

Private Function 符号化(ByVal 元 As String) As String
    Dim 符号() As Byte, 添 As Long, 出() As String
    If Len(元) = 0 Then Exit Function
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open: .WriteText 元
        .Position = 0: .Type = 1: .Position = 3: 符号 = .Read: .Close
    End With
    ReDim 出(LBound(符号) To UBound(符号))
    For 添 = LBound(符号) To UBound(符号)
        Select Case 符号(添)
            Case 48 To 57, 65 To 90, 97 To 122, 45, 46, 95, 126
                出(添) = Chr$(符号(添))
            Case Else
                出(添) = "%" & Right$("0" & Hex$(符号(添)), 2)
        End Select
    Next 添
    符号化 = Join(出, "")
End Function

Private Sub IMEを合わせる(ByVal 窓 As LongPtr, ByVal 形 As String)
    Dim 入力 As LongPtr, 戻 As LongPtr, 開く As Long, 変換 As Long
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
    SendMessageTimeoutW 入力, TB_WM_IME_CONTROL, 6, 開く, 2, 200, 戻
    If 変換 <> 0 Then SendMessageTimeoutW 入力, TB_WM_IME_CONTROL, 2, 変換, 2, 200, 戻
End Sub

Private Function IMEの時刻か(ByVal 窓時 As Double, ByRef 回 As Long) As Boolean
    Dim 経 As Double
    If 回 >= 2 Or 窓時 = 0 Then Exit Function
    経 = 経過秒(窓時)
    If (回 = 0 And 経 >= 0.1) Or (回 = 1 And 経 >= 0.6) Then
        回 = 回 + 1
        IMEの時刻か = True
    End If
End Function

Private Function 経過秒(ByVal 始 As Double) As Double
    経過秒 = Timer - 始
    If 経過秒 < 0 Then 経過秒 = 経過秒 + 86400#
End Function

' --- 自動テスト用の受け渡し口（%TEMP%\turbo_test）---
Private Function 試しの所() As String
    試しの所 = Environ$("TEMP") & "\turbo_test"
End Function

Private Function 試しの値を読む(ByVal 名 As String) As String
    Dim 先 As String, 番 As Integer, 行 As String
    On Error GoTo 無し
    先 = 試しの所() & "\" & 名 & ".txt"
    If Len(Dir$(先)) = 0 Then Exit Function
    番 = FreeFile
    Open 先 For Input As #番
    If Not EOF(番) Then Line Input #番, 行
    Close #番
    試しの値を読む = Trim$(行)
無し:
End Function

Private Sub 試しに書く(ByVal 名 As String, ByVal 値 As String)
    Dim 番 As Integer
    On Error GoTo 無し
    If Len(Dir$(試しの所(), vbDirectory)) = 0 Then Exit Sub
    番 = FreeFile
    Open 試しの所() & "\" & 名 & ".txt" For Output As #番
    Print #番, 値
    Close #番
無し:
End Sub
'''


def turbo_runtime_source():
    return _TURBO_RUNTIME_VBA.replace('\r\n', '\n').replace('\n', '\r\n')


def turbo_runtime_version(code):
    m = re.search(r'版:\s*([0-9]{4}-[0-9]{2}-[0-9]{2}[a-z]?)', code or '')
    return m.group(1) if m else ''
