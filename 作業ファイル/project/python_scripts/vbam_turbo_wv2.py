"""vbam_turbo_wv2.py - VBA ターボ・エンジン 64bit 純 VBA WebView2 ランタイム（2026-12-20）

既存の Edge (--app) 版とは完全に独立した WebView2 専用ランタイム（VBA モジュール名: TurboWV2）。
- 64bit Excel 専用・UserForm なし・外部 DLL（WebView2Loader.dll）なし・参照設定なし
- クリップボード不使用・一時ファイル不使用・待ち表示なし・遅延リサイズなし
- 複数階層モーダル対応（親フォームを開いたまま子フォームを上に重ねてモーダル表示し、閉じると親へ復帰）
- 常駐（モードレス）は何枚でも並べて開ける（モーダルと合わせて 12 枚まで。UserForm と同じ）
- DPI + Windows テキスト拡大率（TextScaleFactor）完全補正:
  ICoreWebView2Controller::put_ZoomFactor + クライアント領域実測補正により、
  任意のモニタ DPI（100%〜300%）およびテキスト拡大率（100%〜225%）で本物の UserForm と 1px 単位で一致
- 題の帯と × は画面の側（HTML）で描く。窓の受け手は Windows の DefDlgProcW で、VBA の番地は入れない
- JS → VBA: 画面が Scripting.Dictionary（受け皿・tbsara）へ便りを足し、VBA が取りに行く（READY / EV / CLOSE …）。
  常駐は画面が Application.OnTime を頼んで VBA を起こす。外から VBA を直に呼ぶのは、窓を作る間（環境・操作の戻り）だけ
- VBA → JS: ICoreWebView2::ExecuteScript (window.__turboApply(json))
- 2回目以降: SW_HIDE / SW_SHOW 再利用（各階層ごとに温存、隠すときに about:blank でクリア）
- 完全解放: TurboWV2.完全に片付ける で全階層の DestroyWindow / COM Release / GlobalFree を全解放
"""
import re

TURBO_RUNTIME_NAME = 'TurboWV2'
TURBO_RUNTIME_VERSION = '2026-12-24e'

_TURBO_RUNTIME_VBA = r'''Attribute VB_Name = "TurboWV2"
Option Explicit

' ============================================================
'  VBA ターボ・エンジン（TurboWV2 ランタイム）  版: 2026-12-24e
'  64bit 純 VBA / UserForm なし / 外部 DLL なし / 複数階層モーダル対応
'  画面の便りは受け皿（Scripting.Dictionary）にたまり、VBA が取りに行く。窓や画面から VBA を直に呼ばせない
'  （呼ばせると、VBA が止まった・消えた瞬間に Excel ごと落ちる）。クリップボード・一時ファイル不使用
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

Private Type TB_MONITORINFO
    cbSize As Long
    rcMonitor As TB_RECT
    rcWork As TB_RECT
    dwFlags As Long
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

' 変換したフォーム 1 枚ぶんの中身（フォームのモジュールが 1 つ持ち、下の「部品の手」へ渡す）
Public Type TB_状型
    値 As Object         ' 部品 → 今の値
    差分 As Object       ' 次の返事で画面へ渡す分
    性質 As Object       ' 部品.性質 → 今の値
    変えた As Object     ' コードから変えた性質（開き直すときに出し直す）
    元 As String         ' 元のフォーム名（設定の置き場の鍵）
    残す As String       ' 書いたらブックにも残す欄 "|部品|部品|"
    余白 As Long         ' 画面の縁に足した px（左右・上下の合計）
End Type

' 各階層（0=親, 1=子, 2=孫, 3=ひ孫）ごとに独立した窓・WebView2・セッション状態を持つ
Private Type TB_窓枠
    窓 As LongPtr
    親窓 As LongPtr
    作成オーナー As LongPtr
    操作 As LongPtr
    中身 As LongPtr
    便り印 As Currency   ' Esc の覚えを消すだけの受け手を付けた印
    操作取っ手 As LongPtr
    操作表 As LongPtr
    皿 As Object         ' 画面からの便りがたまる辞書（画面が直に足す。足す間 VBA は動かない）
    読番 As Long         ' 皿から読んだ最後の便りの番号
    読期 As Long         ' 皿から読んだ、予約の期限の最後の番号
    予約時刻 As Double   ' 画面がマクロを予約する時刻（過ぎた時刻・窓ごとに別）
    操作の戻り As Boolean
    操作の誤り As Long
    閉じた As Boolean
    見せた As Boolean
    再利用 As Boolean
    実行中 As Boolean
    目印 As String
    窓口 As String
    初期JSON As String
    追送 As String
    初期IME As String
    目標幅 As Long
    目標高 As Long
    リサイズ可 As Boolean
    最小幅 As Long
    最小高 As Long
    最大 As Boolean
    元枠 As TB_RECT      ' 最大にする前の所と大きさ
    窓倍率 As Long       ' 最後に合わせたときの画面の倍率（dpi）
    現ズーム As Double
    開き始め As Double
    IME回 As Long
    窓時刻 As Double
    連番 As Long
    常駐 As Boolean      ' モードレスで開いた窓
    置き左 As String     ' フォームが決めた位置（ポイント・画面の左上から。空なら Excel のまん中）
    置き上 As String
    止め主 As Long       ' この窓への入力を止めているモーダルの連番（0 = 止めていない）
End Type

Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, ByVal lpProcName As String) As LongPtr
Private Declare PtrSafe Function GetModuleHandleW Lib "kernel32" (ByVal lpModuleName As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
Private Declare PtrSafe Function MsgWaitForMultipleObjectsEx Lib "user32" (ByVal nCount As Long, ByVal pHandles As LongPtr, ByVal dwMilliseconds As Long, ByVal dwWakeMask As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function SetEnvironmentVariableW Lib "kernel32" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long

Private Declare PtrSafe Function RegisterClassExW Lib "user32" (ByRef lpwcx As TB_WNDCLASSEXW) As Integer
Private Declare PtrSafe Function UnregisterClassW Lib "user32" (ByVal lpClassName As LongPtr, ByVal hInstance As LongPtr) As Long
Private Declare PtrSafe Function CreateWindowExW Lib "user32" ( _
    ByVal dwExStyle As Long, ByVal lpClassName As LongPtr, ByVal lpWindowName As LongPtr, _
    ByVal dwStyle As Long, ByVal xPos As Long, ByVal yPos As Long, ByVal nWidth As Long, ByVal nHeight As Long, _
    ByVal hWndParent As LongPtr, ByVal hMenu As LongPtr, ByVal hInstance As LongPtr, ByVal lpParam As LongPtr) As LongPtr
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
Private Declare PtrSafe Function UpdateWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function EnableWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal bEnable As Long) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function SetWindowTextW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As Long
Private Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal xPos As Long, ByVal yPos As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function CreateTimerQueue Lib "kernel32" () As LongPtr
Private Declare PtrSafe Function CreateTimerQueueTimer Lib "kernel32" (ByRef phNewTimer As LongPtr, ByVal TimerQueue As LongPtr, ByVal Callback As LongPtr, ByVal Parameter As LongPtr, ByVal DueTime As Long, ByVal Period As Long, ByVal Flags As Long) As Long
Private Declare PtrSafe Function DeleteTimerQueueEx Lib "kernel32" (ByVal TimerQueue As LongPtr, ByVal CompletionEvent As LongPtr) As Long
Private Declare PtrSafe Function timeBeginPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Private Declare PtrSafe Function timeEndPeriod Lib "winmm" (ByVal uPeriod As Long) As Long
Private Declare PtrSafe Function FindWindowExW Lib "user32" (ByVal hWndParent As LongPtr, ByVal hWndChildAfter As LongPtr, ByVal lpszClass As LongPtr, ByVal lpszWindow As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowThreadProcessId Lib "user32" (ByVal hWnd As LongPtr, ByRef lpdwProcessId As Long) As Long
Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
Private Declare PtrSafe Function SetPropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr, ByVal hData As LongPtr) As Long
Private Declare PtrSafe Function GetPropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
Private Declare PtrSafe Function RemovePropW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpString As LongPtr) As LongPtr
Private Declare PtrSafe Function VirtualAlloc Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal flAllocationType As Long, ByVal flProtect As Long) As LongPtr
Private Declare PtrSafe Function VirtualFree Lib "kernel32" (ByVal lpAddress As LongPtr, ByVal dwSize As LongPtr, ByVal dwFreeType As Long) As Long
Private Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As TB_RECT) As Long
Private Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, ByRef lpRect As TB_RECT) As Long
Private Declare PtrSafe Function GetDpiForWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function AdjustWindowRectExForDpi Lib "user32" (ByRef lpRect As TB_RECT, ByVal dwStyle As Long, ByVal bMenu As Long, ByVal dwExStyle As Long, ByVal dpi As Long) As Long
Private Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function MonitorFromWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function MonitorFromRect Lib "user32" (ByRef lprc As TB_RECT, ByVal dwFlags As Long) As LongPtr
Private Declare PtrSafe Function GetMonitorInfoW Lib "user32" (ByVal hMonitor As LongPtr, ByRef lpmi As TB_MONITORINFO) As Long
Private Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
Private Declare PtrSafe Function LoadCursorW Lib "user32" (ByVal hInstance As LongPtr, ByVal lpCursorName As LongPtr) As LongPtr
Private Declare PtrSafe Function SetCursor Lib "user32" (ByVal hCursor As LongPtr) As LongPtr
Private Declare PtrSafe Function SendMessageTimeoutW Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr, ByVal fuFlags As Long, ByVal uTimeout As Long, ByRef lpdwResult As LongPtr) As LongPtr

Private Declare PtrSafe Function ImmGetDefaultIMEWnd Lib "imm32" (ByVal hWnd As LongPtr) As LongPtr
Private Declare PtrSafe Function DwmSetWindowAttribute Lib "dwmapi" (ByVal hWnd As LongPtr, ByVal dwAttribute As Long, ByRef pvAttribute As Long, ByVal cbAttribute As Long) As Long
Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpsz As LongPtr, ByRef pclsid As TB_GUID) As Long
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" ( _
    ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, _
    ByVal vtReturn As Integer, ByVal cActuals As Long, ByVal prgvt As LongPtr, _
    ByVal prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long

Private Declare PtrSafe Function RegOpenKeyExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpSubKey As LongPtr, ByVal ulOptions As Long, ByVal samDesired As Long, ByRef phkResult As LongPtr) As Long
Private Declare PtrSafe Function RegQueryValueExW Lib "advapi32" (ByVal hKey As LongPtr, ByVal lpValueName As LongPtr, ByVal lpReserved As LongPtr, ByRef lpType As Long, ByVal lpData As LongPtr, ByRef lpcbData As Long) As Long
Private Declare PtrSafe Function RegCloseKey Lib "advapi32" (ByVal hKey As LongPtr) As Long

Private Const TB_MAX_DEPTH As Long = 11   ' 0..11（モーダルの重ねと常駐を合わせて 12 枚まで同時に出せる）
Private Const TB_GPTR As Long = &H40
Private Const TB_S_OK As Long = 0
Private Const TB_E_NOINTERFACE As Long = &H80004002
Private Const TB_CC_STDCALL As Long = 4
Private Const TB_VT_I4 As Integer = 3

' 縁も題も無い窓。題の帯と × は、どの画面の頭にも入れる 画面の帯 が HTML で描く
Private Const TB_帯の高さ As Long = 32
Private Const TB_WS_DIALOG As Long = &H82080000     ' WS_POPUP Or WS_CLIPCHILDREN Or WS_SYSMENU
Private Const TB_WS_EX_DIALOG As Long = 0
Private Const TB_DWM_COLOR_DEFAULT As Long = -1&
Private Const TB_SW_HIDE As Long = 0
Private Const TB_SW_SHOW As Long = 5
Private Const TB_SWP_NOMOVE As Long = &H2
Private Const TB_SWP_NOZORDER As Long = &H4
Private Const TB_SWP_NOACTIVATE As Long = &H10
Private Const TB_SWP_FRAMECHANGED As Long = &H20
Private Const TB_VK_ESCAPE As Long = &H1B
Private Const TB_掃く印 As String = "TurboWV2_Esc"
Private Const TB_後の片付け As Long = 1000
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
Private Const TB_IID_SETTINGS9 As String = "{0528A73B-E92D-49F4-927A-E547DDDAA37D}"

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
Private Const TB_VT_WV2_GET_SETTINGS As Long = 3
Private Const TB_VT_SET9_PUT_NONCLIENT As Long = 38
Private Const TB_VT_WV2_NAVIGATE As Long = 5
Private Const TB_VT_WV2_NAVIGATE_STR As Long = 6
Private Const TB_設定シート As String = "フォームの設定"
Private Const TB_VT_WV2_EXEC_SCRIPT As Long = 29
Private Const TB_VT_WV2_ADD_MSG As Long = 34
Private Const TB_VT_WV2_REM_MSG As Long = 35
Private Const TB_VT_WV2_ADD_HOST As Long = 49
Private Const TB_VT_WV2_REM_HOST As Long = 50

Private Const TB_KIND_ENV As Long = 1
Private Const TB_KIND_CTRL As Long = 2

Public 最後の誤り As String
Public 設定の誤り As String
Public 最後の結末 As String

' 共有リソース（DLL・WebView2 環境・ウィンドウクラス・GUID）
Private m部品 As LongPtr
Private m作る口 As LongPtr
Private m類 As String
Private m置き場 As String
Private m前の口 As String
Private m環境 As LongPtr
Private m環境の戻り As Boolean
Private m環境の誤り As Long
Private m環境取っ手 As LongPtr, m環境表 As LongPtr
Private mIID未知 As TB_GUID, mIID環境 As TB_GUID, mIID操作 As TB_GUID
Private mIID用意 As Boolean

' 階層別ウィンドウ枠と状態
Private m枠(0 To TB_MAX_DEPTH) As TB_窓枠
Private m現在槽 As Long
Private m常駐中 As Boolean
Private m常駐時刻 As Date
Private m消し手 As LongPtr       ' Esc の覚えを消すだけの受け手（VBA を通らない。解放しない）
Private mEsc中 As Boolean     ' Esc で押された出来事をさばいている（閉じ終わるまで、二度押しの Esc でも止めない）
Private m試し中 As Boolean
Private m通算連番 As Long

' ============================================================
'  公開入口
' ============================================================

' HTML を WebView2 ネイティブ窓で開き、イベントを 窓口マクロ へ届ける。
' 親フォームが開いたまま子フォームを呼んだ場合は、自動的に上位スロットへ子モーダル窓を重ねて開く。
Public Function フォームを実行(ByVal HTMLパス As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                             ByVal 窓口マクロ As String, Optional ByVal 初期パッチ As Object = Nothing, _
                             Optional ByVal モードレス As Boolean = False, Optional ByVal 初期IME As String = "") As Boolean
    Dim 前の値 As Long
    前の値 = 中断を止める()
    mEsc中 = False
    フォームを実行 = フォームを回す(HTMLパス, 題, 幅, 高さ, 窓口マクロ, 初期パッチ, モードレス, 初期IME)
    If Not mEsc中 Then 中断を戻す 前の値
End Function

Private Function フォームを回す(ByVal HTMLパス As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                             ByVal 窓口マクロ As String, ByVal 初期パッチ As Object, _
                             ByVal モードレス As Boolean, ByVal 初期IME As String) As Boolean
    Dim 画面 As String, 試しの口 As String, 試しの置き場 As String, 始め As Double
    Dim 誤り番 As Long, 誤り文 As String, 自分の番 As Long, 前窓 As LongPtr
    Dim 槽 As Long, オーナー As LongPtr, 前現在 As Long, 窓表示中 As Boolean
    Dim 置き左 As String, 置き上 As String

    最後の誤り = ""
    最後の結末 = ""
    ' HTMLパス には、ファイルの場所か、"<" で始まる HTML そのもの（モジュールに持たせた画面）を渡す
    If Left$(HTMLパス, 1) <> "<" Then
        If Not ファイル存在(HTMLパス) Then
            最後の誤り = "HTML が見つかりません: " & HTMLパス
            Exit Function
        End If
        HTMLパス = 画面を読む(HTMLパス)
    End If
    If InStr(HTMLパス, "<head>") = 0 Then
        最後の誤り = "HTML に <head> がありません"    ' 帯と便りの送り手を入れられない＝窓が出ないまま待ち続ける
        最後の結末 = 最後の誤り
        Exit Function
    End If

    ' 同じフォームの常駐がもう開いていれば、手前に出すだけ（別のフォームは何枚でも並べて開ける）
    If モードレス Then
        If 前に出す(窓口マクロ) Then Exit Function
    End If

    ' 持ち主の窓: モーダルは、いま出来事をさばいているフォーム（無ければ Excel）。常駐はいつも Excel
    オーナー = Application.hWnd
    If Not モードレス Then オーナー = 親にする窓()

    槽 = 空いた槽(オーナー)
    If 槽 < 0 Then
        最後の誤り = "開いているフォームが多すぎます（" & CStr(TB_MAX_DEPTH + 1) & "枚まで）"
        最後の結末 = 最後の誤り
        Exit Function
    End If

    If Not 初期パッチ Is Nothing Then
        If 初期パッチ.Exists("__resize_w") Then 幅 = CLng(Val(初期パッチ("__resize_w"))): 初期パッチ.Remove "__resize_w"
        If 初期パッチ.Exists("__resize_h") Then 高さ = CLng(Val(初期パッチ("__resize_h"))): 初期パッチ.Remove "__resize_h"
        If 初期パッチ.Exists("__left") Then 置き左 = CStr(初期パッチ("__left")): 初期パッチ.Remove "__left"
        If 初期パッチ.Exists("__top") Then 置き上 = CStr(初期パッチ("__top")): 初期パッチ.Remove "__top"
        If 初期パッチ.Exists("__caption") Then 題 = CStr(初期パッチ("__caption")): 初期パッチ.Remove "__caption"
        If 初期パッチ.Exists("__ime") Then 初期IME = CStr(初期パッチ("__ime")): 初期パッチ.Remove "__ime"
    End If

    迷子の窓を閉じる
    高さ = 高さ + TB_帯の高さ
    Randomize
    m通算連番 = m通算連番 + 1
    自分の番 = m通算連番
    With m枠(槽)
        .目印 = Format$(Now, "hhnnss") & Format$(Int(Rnd * 1000000), "000000") & "_" & CStr(槽)
        .窓口 = 窓口マクロ
        .読番 = 0
        .読期 = 0
        .予約時刻 = Val(Str$(Int(CDbl(Now) * 86400# - 5 - (m通算連番 Mod 1000)) / 86400#))
        .最大 = False
        .初期JSON = 辞書をJSONに(初期パッチ)
        .追送 = ""
        .初期IME = 初期IME
        .目標幅 = 幅
        .目標高 = 高さ
        .置き左 = 置き左
        .置き上 = 置き上
        .IME回 = 0
        .窓時刻 = 0
        .開き始め = Timer
        .連番 = 自分の番
        .親窓 = オーナー
        .常駐 = False
        .止め主 = 0
    End With
    m試し中 = False

    試しの口 = 試しの値を読む("Port")
    試しの置き場 = 試しの値を読む("Profile")
    If Len(試しの口) > 0 Then m試し中 = True

    ' 画面の頭に、この窓の札・起こすマクロ・題と、題の帯（便りの送り手も入っている）を足す
    画面 = Replace(HTMLパス, "<head>", "<head><script>window.__turboNonce='" & m枠(槽).目印 & "';window.__turboWake=" & _
        JS文字("'" & ThisWorkbook.Name & "'!TurboWV2.常駐を即さばく") & ";window.__turboModal=" & IIf(モードレス, "0", "1") & _
        ";window.__turboT=" & Trim$(Str$(m枠(槽).予約時刻)) & ";window.__turboIme=" & IIf(モードレス And Len(初期IME) > 0, "1", "0") & _
        ";window.__turboTitle0=" & Replace(JS文字(題), "</", "<\/") & ";</script>" & _
        Replace(画面の帯(), "@F@", CStr(CLng(12 * 文字倍率を読む()))), 1, 1)

    If Not 窓を用意する(槽, 画面, 題, 幅, 高さ, 試しの口, 試しの置き場, オーナー) Then
        最後の結末 = 最後の誤り
        If m試し中 Then 試しに書く "Result", 最後の結末
        Exit Function
    End If

    If モードレス Then
        m枠(槽).実行中 = True
        m枠(槽).常駐 = True
        m常駐中 = True
        最後の結末 = "開いています"
        If m試し中 Then 試しに書く "Resident", "1"
        常駐の見張りを掛ける
        フォームを回す = True
        Exit Function
    End If

    前現在 = m現在槽
    m現在槽 = 槽
    ' モーダルのあいだは、ほかに開いているフォーム（親・常駐）への入力を止める
    ほかの窓を止める 槽

    ' モーダル実行ループ（READY 待ちは 1ms、表示後は 10ms、タイムアウト待ちなし）
    m枠(槽).実行中 = True
    始め = Timer
    On Error GoTo モーダル失敗
    Do While m枠(槽).連番 = 自分の番 And Not m枠(槽).閉じた
        If m枠(槽).見せた Then
            MsgWaitForMultipleObjectsEx 0, 0, 10, &H4FF, 4    ' 知らせが来たらすぐ起きる（来なければ 10 ミリ秒）
        Else
            Sleep 1
        End If
        DoEvents
        中断を止める    ' DoEvents の間に別のマクロが走ると、Excel が既定へ戻している
        届いた便りをさばく 槽
        ' さばいている間にこのフォームが閉じ、同じ枠で次のフォームが開いた＝その枠はもう次の物。触らずに抜ける
        If m枠(槽).連番 <> 自分の番 Then Exit Do
        If m枠(槽).見せた And Len(m枠(槽).初期IME) > 0 Then
            If IMEの時刻か(m枠(槽).窓時刻, m枠(槽).IME回) Then IMEを合わせる m枠(槽).窓, m枠(槽).初期IME
        End If
        If m試し中 And 経過秒(始め) > 45# Then
            最後の結末 = "時間切れ"
            窓を隠す槽 槽
            Exit Do
        End If
    Loop

    止めた窓を戻す 自分の番

    ' Unload Me 直後に別フォームがこのスロットを再利用していない場合のみ後始末
    If m枠(槽).連番 = 自分の番 Then
        m枠(槽).実行中 = False
        窓表示中 = (m枠(槽).窓 <> 0 And IsWindowVisible(m枠(槽).窓) <> 0)
        前窓 = GetForegroundWindow()
        窓を隠す槽 槽
        If 窓表示中 And オーナー <> 0 And IsWindow(オーナー) <> 0 And (前窓 = 0 Or 前窓 = m枠(槽).窓) Then
            SetForegroundWindow オーナー
        End If
    End If
    m現在槽 = 前現在
    最後の誤り = ""    ' 途中で開いた子フォームの誤りは、子の側で知らせてある
    If Len(最後の結末) = 0 Then 最後の結末 = "閉じました"
    If m試し中 And 槽 = 0 Then 試しに書く "Result", 最後の結末
    フォームを回す = True
    Exit Function

モーダル失敗:
    誤り番 = Err.Number
    誤り文 = Err.Description
    止めた窓を戻す 自分の番
    If m枠(槽).連番 = 自分の番 Then
        m枠(槽).実行中 = False
        窓を隠す槽 槽
    End If
    m現在槽 = 前現在
    最後の誤り = "実行時エラー(" & 誤り番 & "): " & 誤り文
    最後の結末 = 最後の誤り
    If m試し中 And 槽 = 0 Then 試しに書く "Result", 最後の結末
End Function

' Esc・Ctrl+Break で VBA を止めさせない。戻り値は前の値（中断を戻す に渡す）。
' 窓の受け口の中で止まると「コードの実行が中断されました」が出て、そのまま Excel ごと落ちる。
' Excel はマクロを撃つたびに既定へ戻すので、VBA に入ってくる口ごとに掛ける
Private Function 中断を止める() As Long
    On Error Resume Next
    中断を止める = Application.EnableCancelKey
    Application.EnableCancelKey = 0
End Function

' Esc を押している間は戻さない（戻した途端に止められる。撃ったマクロが終われば Excel が既定へ戻す）
Private Sub 中断を戻す(ByVal 前の値 As Long)
    If 前の値 = 0 Then Exit Sub
    If GetAsyncKeyState(TB_VK_ESCAPE) <> 0 Then Exit Sub
    On Error Resume Next
    Application.EnableCancelKey = 前の値
End Sub

' 画面（WebView2）で押した Esc を、UserForm と同じように Excel の側でも片付ける。
' UserForm の Esc は Excel が受け取り、「Esc が押された」という Windows の覚えもそこで消える。WebView2 で押した Esc は
' Excel を通らないので覚えだけが残り、次に動いた VBA が「コードの実行が中断されました」で止められて、Excel ごと落ちる。
' 覚えは GetAsyncKeyState で読めば消える。VBA を動かす前に消したいので、Windows の時計から直に呼ばせる。
' 動かすのはフォームが手前にある間だけ（ずっと動かすと、Excel で実行中のマクロを Esc で止める手まで効かなくなる）
Private Sub Escを片付け始める(ByVal 窓 As LongPtr)
    Dim 列 As LongPtr, 時計 As LongPtr, 先 As LongPtr
    If GetPropW(窓, StrPtr(TB_掃く印)) <> 0 Then Exit Sub
    先 = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "GetAsyncKeyState")
    If 先 = 0 Then Exit Sub
    列 = CreateTimerQueue()
    If 列 = 0 Then Exit Sub
    timeBeginPeriod 1    ' 既定のままだと 16 ミリ秒おきにしか動かず、そのすき間に走ったマクロが中断される
    CreateTimerQueueTimer 時計, 列, 先, TB_VK_ESCAPE, 0, 1, &H20
    SetPropW 窓, StrPtr(TB_掃く印), 列
End Sub

Private Sub Escを片付け終える(ByVal 窓 As LongPtr, Optional ByVal 残り As Long = 0)
    Dim 列 As LongPtr, 時計 As LongPtr, 止め手 As LongPtr, 戻し手 As LongPtr
    列 = GetPropW(窓, StrPtr(TB_掃く印))
    If 列 = 0 Then Exit Sub
    RemovePropW 窓, StrPtr(TB_掃く印)
    If 残り > 0 Then
        ' Esc で閉じた直後は、二度押し・押しっぱなしの Esc がまだ来る。残り ミリ秒だけ続けて、VBA を通さずに自分で止まる
        止め手 = GetProcAddress(GetModuleHandleW(StrPtr("kernel32.dll")), "DeleteTimerQueue")
        戻し手 = GetProcAddress(GetModuleHandleW(StrPtr("winmm.dll")), "timeEndPeriod")
        If 止め手 <> 0 And 戻し手 <> 0 Then
            If CreateTimerQueueTimer(時計, 0, 止め手, 列, 残り, 0, 8) <> 0 Then
                CreateTimerQueueTimer 時計, 0, 戻し手, 1, 残り, 0, 8
                Exit Sub
            End If
        End If
    End If
    DeleteTimerQueueEx 列, 0
    timeEndPeriod 1
    GetAsyncKeyState TB_VK_ESCAPE
End Sub

' モーダルの持ち主にする窓（いま出来事をさばいているフォーム。隠れていればその親。どちらも無ければ Excel）
Private Function 親にする窓() As LongPtr
    Dim 窓 As LongPtr
    親にする窓 = Application.hWnd
    If m現在槽 < 0 Or m現在槽 > TB_MAX_DEPTH Then Exit Function
    窓 = m枠(m現在槽).窓
    If 見えている窓か(窓) Then 親にする窓 = 窓: Exit Function
    窓 = m枠(m現在槽).親窓
    If 窓から槽を探す(窓) >= 0 Then
        If 見えている窓か(窓) Then 親にする窓 = 窓
    End If
End Function

Private Function 見えている窓か(ByVal 窓 As LongPtr) As Boolean
    If 窓 = 0 Then Exit Function
    If IsWindow(窓) = 0 Then Exit Function
    見えている窓か = (IsWindowVisible(窓) <> 0)
End Function

' 空いた枠を選ぶ（同じ持ち主で温めてある窓 → まだ使っていない枠 → ほかの空き の順）
Private Function 空いた槽(ByVal オーナー As LongPtr) As Long
    Dim 槽 As Long, 新しい As Long, ほか As Long
    新しい = -1: ほか = -1
    For 槽 = 0 To TB_MAX_DEPTH
        If Not m枠(槽).実行中 Then
            If m枠(槽).窓 = 0 Then
                If 新しい < 0 Then 新しい = 槽
            ElseIf m枠(槽).作成オーナー = オーナー And IsWindow(m枠(槽).窓) <> 0 Then
                空いた槽 = 槽
                Exit Function
            ElseIf ほか < 0 Then
                ほか = 槽
            End If
        End If
    Next 槽
    If 新しい >= 0 Then 空いた槽 = 新しい Else 空いた槽 = ほか
End Function

' モーダルのあいだ、ほかのフォームへの入力を止める／戻す（止めた窓には、止めたモーダルの連番を控える）
Private Sub ほかの窓を止める(ByVal 自分の槽 As Long)
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If 槽 <> 自分の槽 And m枠(槽).止め主 = 0 Then
            If m枠(槽).実行中 And m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
                EnableWindow m枠(槽).窓, 0
                m枠(槽).止め主 = m枠(自分の槽).連番
            End If
        End If
    Next 槽
End Sub

Private Sub 止めた窓を戻す(ByVal 番 As Long)
    Dim 槽 As Long
    If 番 = 0 Then Exit Sub
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).止め主 = 番 Then
            m枠(槽).止め主 = 0
            If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then EnableWindow m枠(槽).窓, 1
        End If
    Next 槽
End Sub

' 常駐（モードレス）の見張り（Application.OnTime から呼ばれる）
Public Sub 常駐を見張る(Optional ByVal 内向き As Boolean)
    中断を止める
    m常駐時刻 = 0
    If Not m常駐中 Then Exit Sub
    常駐の中身をさばく
    If m常駐中 Then 常駐の見張りを掛ける
End Sub

' 画面が、便りを受け皿に足した後に Application.OnTime で撃つ入口。
' VBA の変数が消えた後に撃たれたら（開いている常駐が無いのに来たら）、残った窓を閉じる
Public Sub 常駐を即さばく(Optional ByVal 内向き As Boolean)
    中断を止める
    If Not m常駐中 Then 迷子の窓を閉じる: Exit Sub
    常駐の中身をさばく
    常駐の見張りを掛ける
End Sub

Private Sub 常駐の中身をさばく()
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then 常駐を一枚さばく 槽
    Next 槽
    m常駐中 = 常駐があるか()
End Sub

Private Function 常駐があるか() As Boolean
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then 常駐があるか = True: Exit Function
    Next 槽
End Function

Private Sub 常駐を一枚さばく(ByVal 槽 As Long)
    Dim 番 As Long, 誤り番 As Long, 誤り文 As String
    番 = m枠(槽).連番
    On Error GoTo 誤り
    届いた便りをさばく 槽
    ' さばいている間に閉じて、同じ枠で次のフォームが開いた＝もう自分の窓ではない
    If m枠(槽).連番 <> 番 Then Exit Sub
    If m枠(槽).閉じた Then
        常駐を下ろす 槽
        If Len(最後の結末) = 0 Then 最後の結末 = "閉じました"
        If m試し中 Then 試しに書く "Result", 最後の結末
        Exit Sub
    End If
    If m試し中 And 経過秒(m枠(槽).開き始め) > 45# Then
        最後の結末 = "時間切れ"
        常駐を下ろす 槽
        試しに書く "Result", 最後の結末
    End If
    Exit Sub
誤り:
    誤り番 = Err.Number: 誤り文 = Err.Description
    最後の誤り = "実行時エラー(" & 誤り番 & "): " & 誤り文
    If m試し中 Then 試しに書く "Result", 最後の誤り Else MsgBox 最後の誤り, vbExclamation, "フォームのエラー"
End Sub

Private Sub 常駐を下ろす(ByVal 槽 As Long)
    m枠(槽).常駐 = False
    m枠(槽).実行中 = False
    窓を隠す槽 槽
    m常駐中 = 常駐があるか()
    If m常駐中 Or m常駐時刻 = 0 Then Exit Sub
    On Error Resume Next
    Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る", , False
    On Error GoTo 0
    m常駐時刻 = 0
End Sub

' 開いている常駐を全部閉じる
Public Sub 常駐を止める(Optional ByVal 内向き As Boolean)
    Dim 槽 As Long
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then 常駐を下ろす 槽
    Next 槽
End Sub

' 見張りが要るのは、閉じる途中・試しで開いている（時間切れを見る）間だけ（便りは画面が起こしに来る）。
' 用も無いのに毎秒マクロを撃つと、Esc を押した瞬間に当たって中断される
Private Function 見張りが要るか() As Boolean
    Dim 槽 As Long
    見張りが要るか = True
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).常駐 Then
            If m試し中 Or m枠(槽).閉じた Then Exit Function
        End If
    Next 槽
    見張りが要るか = False
End Function

Private Sub 常駐の見張りを掛ける()
    If Not m常駐中 Or m常駐時刻 <> 0 Then Exit Sub
    If Not 見張りが要るか() Then Exit Sub
    ' Application.OnTime は 1 秒精度のため Now + 1秒で時刻一致と日付またぎを保証
    m常駐時刻 = Now + TimeSerial(0, 0, 1)
    Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る"
End Sub

' JS を現在アクティブな階層の WebView2 で即実行
Public Function JSを実行(ByVal 文 As String) As Boolean
    Dim 槽 As Long: 槽 = 今の槽()
    If 槽 < 0 Then Exit Function
    JSを実行 = JSを実行槽(槽, 文)
End Function

Private Function JSを実行槽(ByVal 槽 As Long, ByVal 文 As String) As Boolean
    If m枠(槽).中身 = 0 Then Exit Function
    JSを実行槽 = (呼ぶ2(m枠(槽).中身, TB_VT_WV2_EXEC_SCRIPT, StrPtr(文), 0) = TB_S_OK)
End Function

' 実行中の窓サイズ変更（Me.Width / Me.Height 変更に対応）
Public Sub 窓の大きさを変える(ByVal 幅 As Long, ByVal 高さ As Long)
    Dim 槽 As Long: 槽 = 今の槽()
    If 槽 >= 0 Then 窓の大きさを変える槽 槽, 幅, 高さ + TB_帯の高さ
End Sub

Private Sub 窓の大きさを変える槽(ByVal 槽 As Long, ByVal 幅 As Long, ByVal 高さ As Long)
    Dim dpi As Long, 外幅 As Long, 外高 As Long
    If 幅 > 40 Then m枠(槽).目標幅 = 幅
    If 高さ > 30 Then m枠(槽).目標高 = 高さ
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    dpi = GetDpiForWindow(m枠(槽).窓)
    If dpi <= 0 Then dpi = 96
    外寸を計算 m枠(槽).目標幅, m枠(槽).目標高, dpi, 外幅, 外高
    SetWindowPos m枠(槽).窓, 0, 0, 0, 外幅, 外高, TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    内寸を厳密補正 槽, m枠(槽).目標幅, m枠(槽).目標高, dpi
    大きさを合わせる槽 槽
End Sub

' Unload Me / Me.Hide 実行時点で現在階層の窓だけを即座に隠し、親フォーム・Excel へ確実にフォーカスを戻す
' ※Win32鉄則: SW_HIDE より先に親の EnableWindow(..., 1) を行わないと、別アプリへフォーカスが飛ぶ
' 窓口（フォームの名札）を渡すと、そのフォームの窓だけを隠す（開いていなければ何もしない）
Public Sub 窓を即隠す(Optional ByVal 窓口 As String = "")
    Dim 槽 As Long
    If Len(窓口) > 0 Then 槽 = 窓口の槽(窓口) Else 槽 = 今の槽()
    If 槽 < 0 Then Exit Sub
    m枠(槽).閉じた = True
    m枠(槽).見せた = False
    m枠(槽).実行中 = False
    窓を隠して親へ戻す 槽, False
    DoEvents
    ' この後はフォームから撃つマクロの番。長いマクロは Esc で止められるようにする（窓口を呼ぶ が戻ったらまた止める）
    If m枠(槽).常駐 And m現在槽 <> 槽 Then 常駐の見張りを掛ける    ' 出来事の中なら、戻った所で片付く
    If Not mEsc中 Then 中断を戻す 1
End Sub

' ---- 外（標準モジュール・別のフォーム）から、開いているフォームを扱う ----
Private Function 窓口の槽(ByVal 窓口 As String) As Long
    Dim 槽 As Long
    窓口の槽 = -1
    For 槽 = TB_MAX_DEPTH To 0 Step -1
        If m枠(槽).実行中 And Not m枠(槽).閉じた And m枠(槽).窓 <> 0 Then
            If StrComp(m枠(槽).窓口, 窓口, vbTextCompare) = 0 Then
                窓口の槽 = 槽
                Exit Function
            End If
        End If
    Next 槽
End Function

Public Function 開いているか(ByVal 窓口 As String) As Boolean
    開いているか = (窓口の槽(窓口) >= 0)
End Function

' もう開いていれば手前に出して True
Public Function 前に出す(ByVal 窓口 As String) As Boolean
    Dim 槽 As Long: 槽 = 窓口の槽(窓口)
    If 槽 < 0 Then Exit Function
    If IsWindow(m枠(槽).窓) <> 0 Then SetForegroundWindow m枠(槽).窓
    最後の誤り = ""
    最後の結末 = "既に開いています"
    前に出す = True
End Function

' 開いているフォームへ、出来事を待たずに差分を当てる（開いていなければ False）
Public Function 差分を送る(ByVal 窓口 As String, ByVal 差分 As Object) As Boolean
    Dim 槽 As Long, 文 As String
    槽 = 窓口の槽(窓口)
    If 槽 < 0 Or 差分 Is Nothing Then Exit Function
    窓の分を当てる 槽, 差分
    If 差分.Count > 0 Then
        文 = "if(window.__turboApply)window.__turboApply(" & 辞書をJSONに(差分) & ");"
        If m枠(槽).見せた Then JSを実行槽 槽, 文 Else m枠(槽).追送 = m枠(槽).追送 & 文
    End If
    差分を送る = True
End Function

' Unload フォーム名 を外から撃たれたとき
Public Sub 外から閉じる(ByVal 窓口 As String)
    Dim 槽 As Long: 槽 = 窓口の槽(窓口)
    If 槽 < 0 Then Exit Sub
    最後の結末 = "閉じました"
    If m枠(槽).常駐 Then
        常駐を下ろす 槽
    Else
        窓を即隠す 窓口
    End If
End Sub

' 現在階層の窓を隠して温めておく
Public Sub 窓を隠す()
    Dim 槽 As Long: 槽 = 今の槽()
    If 槽 >= 0 Then 窓を隠す槽 槽
End Sub

Private Sub 窓を隠す槽(ByVal 槽 As Long)
    m枠(槽).閉じた = True
    m枠(槽).見せた = False
    If m枠(槽).再利用 And m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 And m枠(槽).中身 <> 0 Then
        窓を隠して親へ戻す 槽, True
        Exit Sub
    End If
    If m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then EnableWindow m枠(槽).親窓, 1
    枠を片付ける 槽
End Sub

Private Sub 窓を隠して親へ戻す(ByVal 槽 As Long, ByVal 空に戻す As Boolean)
    Dim 前窓 As LongPtr, 戻るべき As Boolean
    止めた窓を戻す m枠(槽).連番
    If m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then
        EnableWindow m枠(槽).親窓, 1
    End If
    If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
        If IsWindowVisible(m枠(槽).窓) <> 0 Then
            前窓 = GetForegroundWindow()
            If 前窓 = 0 Or 前窓 = m枠(槽).窓 Then 戻るべき = True
            ' Win32 鉄則: 子を隠す前に親を前面へ戻さないと、後ろの別アプリへフォーカスが飛ぶ
            If 戻るべき And m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then
                SetForegroundWindow m枠(槽).親窓
            End If
            ShowWindow m枠(槽).窓, TB_SW_HIDE
        End If
        受け口を外す 槽
        If 空に戻す And m枠(槽).中身 <> 0 Then
            呼ぶ1 m枠(槽).中身, TB_VT_WV2_NAVIGATE, StrPtr("about:blank")
        End If
    End If
End Sub

' 温めておく窓から、受け皿と Excel を起こす手を外す（付けたままだと、ブックを閉じた後の画面が起こしに来る）
Private Sub 受け口を外す(ByVal 槽 As Long)
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    Escを片付け終える m枠(槽).窓, IIf(mEsc中, TB_後の片付け, 0)
    便りの口を外す 槽
End Sub

' 窓を使う前に、画面へ受け皿（tbsara）・Excel を起こす手（tbxl）・ブックがまだあるかを聞く手（tbwb）を渡す。
' VBA の関数は渡さない＝止めても閉じても、画面の側から VBA が呼ばれることは無い。
' tbxl からは Excel を何でも動かせるので、この窓には自分で作った画面のほかを開かせない
Private Sub 受け口をつなぐ(ByVal 槽 As Long)
    Dim 包み As Variant, 結果 As Long
    If m消し手 = 0 Then m消し手 = 覚えを消す受け手()
    If m消し手 <> 0 And m枠(槽).便り印 = 0 Then 呼ぶ2 m枠(槽).中身, TB_VT_WV2_ADD_MSG, m消し手, VarPtr(m枠(槽).便り印)
    Set m枠(槽).皿 = CreateObject("Scripting.Dictionary")
    Set 包み = m枠(槽).皿
    結果 = 呼ぶ2(m枠(槽).中身, TB_VT_WV2_ADD_HOST, StrPtr("tbsara"), VarPtr(包み))
    If 結果 <> TB_S_OK Then 最後の誤り = "受け皿を渡せません (0x" & Hex$(結果) & ")"
    Set 包み = Application
    結果 = 呼ぶ2(m枠(槽).中身, TB_VT_WV2_ADD_HOST, StrPtr("tbxl"), VarPtr(包み))
    If 結果 <> TB_S_OK Then 最後の誤り = "Excel を起こす手を渡せません (0x" & Hex$(結果) & ")"
    Set 包み = ThisWorkbook
    呼ぶ2 m枠(槽).中身, TB_VT_WV2_ADD_HOST, StrPtr("tbwb"), VarPtr(包み)
    帯で動かせるように 槽
End Sub

' 題の帯（app-region: drag の所）をつかんで窓を動かせるようにする
Private Sub 帯で動かせるように(ByVal 槽 As Long)
    Dim 設定 As LongPtr, 設定9 As LongPtr, 番号 As TB_GUID
    If 呼ぶ1(m枠(槽).中身, TB_VT_WV2_GET_SETTINGS, VarPtr(設定)) <> TB_S_OK Or 設定 = 0 Then Exit Sub
    CLSIDFromString StrPtr(TB_IID_SETTINGS9), 番号
    If 呼ぶ2(設定, 0, VarPtr(番号), VarPtr(設定9)) = TB_S_OK And 設定9 <> 0 Then
        呼ぶ1長 設定9, TB_VT_SET9_PUT_NONCLIENT, 1
        解放 設定9
    End If
    解放 設定
End Sub

' Esc の覚えは Excel の本線にも残り、次に始まるマクロが 1 行目で中断される。本線の上で消すための受け手。
' 画面が Esc のたびに空の便りを送り、WebView2 がこの受け手を本線の上で呼ぶ。表の 4 つとも Windows の関数＝VBA は通らない
Private Function 覚えを消す受け手() As LongPtr
    Dim 表(0 To 3) As LongPtr, 所 As LongPtr, 物 As LongPtr, 表の番地 As LongPtr, 回 As Long
    ' 形を聞かれたら「無い」と答える口（知らない番号には必ず断る、oleaut32 の決まりの口）
    表(0) = GetProcAddress(GetModuleHandleW(StrPtr("oleaut32.dll")), "DllGetClassObject")
    表(1) = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "GetAsyncKeyState")
    If 表(0) = 0 Or 表(1) = 0 Then Exit Function
    表(2) = 表(1)
    表(3) = 表(1)
    ' 物の番地の下 32 ビットを Esc の番号にしておくと、呼ばれるたびに Esc の覚えが消える
    For 回 = 0 To 255
        所 = VirtualAlloc(CLngPtr(&H210000000000^ + &H100000000^ * 回), 4096, &H3000, 4)
        If 所 <> 0 Then Exit For
    Next 回
    If 所 = 0 Then Exit Function
    表の番地 = 所 + &H100
    CopyMemory 表の番地, VarPtr(表(0)), 32
    物 = 所 + TB_VK_ESCAPE
    CopyMemory 物, VarPtr(表の番地), 8
    覚えを消す受け手 = 物
End Function

' VBA の変数が消えた後に残った窓を閉じる（窓に付けた名札で、このブックの窓だけを見分ける）。閉じた数を返す
Private Function 迷子の窓を閉じる() As Long
    Dim 窓 As LongPtr, 次 As LongPtr, 家 As Long
    窓 = FindWindowExW(0, 0, 0, 0)
    Do While 窓 <> 0
        次 = FindWindowExW(0, 窓, 0, 0)
        If GetPropW(窓, StrPtr("TurboWV2:" & ThisWorkbook.Name)) <> 0 Then
            GetWindowThreadProcessId 窓, 家
            If 家 = GetCurrentProcessId() And 窓から槽を探す(窓) < 0 Then
                Escを片付け終える 窓
                DestroyWindow 窓
                迷子の窓を閉じる = 迷子の窓を閉じる + 1
            End If
        End If
        窓 = 次
    Loop
End Function

' 画面が控えた、予約の期限（いちばん新しい物）
Private Function 期限を読む(ByVal 槽 As Long) As Double
    Dim 札 As String
    If m枠(槽).皿 Is Nothing Then Exit Function
    Do
        札 = m枠(槽).目印 & "_L" & CStr(m枠(槽).読期 + 1)
        If Not m枠(槽).皿.Exists(札) Then Exit Do
        期限を読む = CDbl(m枠(槽).皿.Item(札))
        m枠(槽).皿.Remove 札
        m枠(槽).読期 = m枠(槽).読期 + 1
    Loop
End Function

' 残った予約の後始末。コードでブックを閉じる途中（Workbook.Close の中）は、取り消しが「成功」と返るだけで効かず、
' 残ったまま閉じると Excel がブックを開き直す。2 回目の取り消しも「成功」ならその場面なので、期限が切れるまで待つ
' （期限切れの予約は Excel が捨てる）
Private Sub 残る予約を消す(ByVal 槽 As Long)
    Dim 期限 As Double, 宛先 As String, 回 As Long
    期限 = 期限を読む(槽)
    宛先 = "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を即さばく"
    On Error Resume Next
    Application.OnTime m枠(槽).予約時刻, 宛先, , False
    Err.Clear
    Application.OnTime m枠(槽).予約時刻, 宛先, , False
    If Err.Number = 0 Then
        For 回 = 1 To 80
            If CDbl(Now) > 期限 + 0.9 / 86400# Then Exit For
            Sleep 50
        Next 回
    End If
    On Error GoTo 0
End Sub

Private Sub 便りの口を外す(ByVal 槽 As Long)
    Dim 印値 As LongPtr
    If m枠(槽).中身 = 0 Then Exit Sub
    If Not m枠(槽).皿 Is Nothing Then
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_HOST, StrPtr("tbsara")
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_HOST, StrPtr("tbxl")
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_HOST, StrPtr("tbwb")
        残る予約を消す 槽
        Set m枠(槽).皿 = Nothing
    End If
    If m枠(槽).便り印 <> 0 Then
        CopyMemory VarPtr(印値), VarPtr(m枠(槽).便り印), 8
        呼ぶ1 m枠(槽).中身, TB_VT_WV2_REM_MSG, 印値
        m枠(槽).便り印 = 0
    End If
End Sub

Private Function 今の槽() As Long
    Dim 槽 As Long
    If m現在槽 >= 0 And m現在槽 <= TB_MAX_DEPTH Then
        今の槽 = m現在槽
    Else
        For 槽 = TB_MAX_DEPTH To 1 Step -1
            If m枠(槽).実行中 Then 今の槽 = 槽: Exit Function
        Next 槽
    End If
End Function

' ブック終了時・モジュール更新時: 全階層のネイティブ窓・COM・GlobalAlloc をすべて解放（クラッシュ防止）
Public Sub 完全に片付ける()
    Dim 槽 As Long, 家 As LongPtr
    On Error Resume Next
    ' 変数が消えた後に閉じるときは、予約の時刻が分からず取り消せない。残った窓があったときだけ、期限が切れるのを待つ
    If 迷子の窓を閉じる() > 0 Then Sleep 2900
    If m常駐時刻 <> 0 Then
        Application.OnTime m常駐時刻, "'" & ThisWorkbook.Name & "'!TurboWV2.常駐を見張る", , False
    End If
    On Error GoTo 0
    m常駐時刻 = 0
    m常駐中 = False
    For 槽 = TB_MAX_DEPTH To 0 Step -1
        If m枠(槽).親窓 <> 0 And IsWindow(m枠(槽).親窓) <> 0 Then
            EnableWindow m枠(槽).親窓, 1
        End If
        枠を片付ける 槽
    Next 槽
    m現在槽 = -1
    If Len(m類) > 0 Then
        家 = GetModuleHandleW(0)
        UnregisterClassW StrPtr(m類), 家
        m類 = ""
    End If
    If m環境 <> 0 Then
        解放 m環境
        m環境 = 0
    End If
    m置き場 = ""
    m前の口 = ""
    取っ手解放 m環境取っ手, m環境表
End Sub

Private Sub 枠を片付ける(ByVal 槽 As Long)
    m枠(槽).実行中 = False
    m枠(槽).閉じた = True
    m枠(槽).見せた = False
    If m枠(槽).窓 <> 0 Then
        If IsWindow(m枠(槽).窓) <> 0 Then
            Escを片付け終える m枠(槽).窓
            DestroyWindow m枠(槽).窓
        End If
    End If
    窓の後始末 槽
    取っ手解放 m枠(槽).操作取っ手, m枠(槽).操作表
    Set m枠(槽).皿 = Nothing
    m枠(槽).親窓 = 0
    m枠(槽).作成オーナー = 0
    m枠(槽).常駐 = False
    m枠(槽).止め主 = 0
End Sub

' ============================================================
'  便りの処理（READY / EV / CLOSE）
' ============================================================

' 差分のうち、窓そのものへ当てる物（題・日本語入力・大きさ）
Private Sub 窓の分を当てる(ByVal 槽 As Long, ByVal 返事 As Object)
    Dim 新幅 As Long, 新高 As Long
    If 返事.Exists("__caption") Then
        If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
            SetWindowTextW m枠(槽).窓, StrPtr(CStr(返事("__caption")))
            JSを実行槽 槽, "if(window.__turboTitle)window.__turboTitle(" & JS文字(CStr(返事("__caption"))) & ");"
        End If
    End If
    If 返事.Exists("__ime") Then
        IMEを合わせる m枠(槽).窓, CStr(返事("__ime"))
        返事.Remove "__ime"
    End If
    If 返事.Exists("__resize_w") Or 返事.Exists("__resize_h") Then
        新幅 = m枠(槽).目標幅: 新高 = m枠(槽).目標高
        If 返事.Exists("__resize_w") Then 新幅 = CLng(Val(返事("__resize_w"))): 返事.Remove "__resize_w"
        If 返事.Exists("__resize_h") Then 新高 = CLng(Val(返事("__resize_h"))) + TB_帯の高さ: 返事.Remove "__resize_h"
        窓の大きさを変える槽 槽, 新幅, 新高
    End If
    If 返事.Exists("__left") Or 返事.Exists("__top") Then
        Dim 枠 As TB_RECT, 左 As Long, 上 As Long
        m枠(槽).置き左 = "": m枠(槽).置き上 = ""
        If 返事.Exists("__left") Then m枠(槽).置き左 = CStr(返事("__left")): 返事.Remove "__left"
        If 返事.Exists("__top") Then m枠(槽).置き上 = CStr(返事("__top")): 返事.Remove "__top"
        If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 Then
            GetWindowRect m枠(槽).窓, 枠
            左 = 枠.Left: 上 = 枠.Top
            決めた位置にする 槽, 枠.Right - 枠.Left, 枠.Bottom - 枠.Top, 左, 上
            SetWindowPos m枠(槽).窓, 0, 左, 上, 0, 0, &H1 Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
        End If
    End If
End Sub

Private Sub 届いた便りをさばく(ByVal 槽 As Long)
    Dim 文 As String, 頭 As String, 残り As String
    Dim 行() As String, イベント名 As String
    Dim 状態 As Object, 補足 As Object, 返事 As Object
    Dim 番号 As Long, 切 As Long, 鍵 As String, 値 As String, 番 As Long

    期限を読む 槽
    番 = m枠(槽).連番
    頭 = "TURBO:" & m枠(槽).目印 & ":"
    Do While Not m枠(槽).閉じた
        If Not 便りを取る(槽, 文) Then Exit Do
        If Left$(文, Len(頭)) <> 頭 Then GoTo 次の便り
        残り = Mid$(文, Len(頭) + 1)
        If Left$(残り, 5) = "READY" Then
            Dim テーマ名 As String, 題背景 As String, 題文字 As String, 枠色 As String, リサイズ As Boolean
            行 = Split(残り, vbTab)
            テーマ名 = "": 題背景 = "": 題文字 = "": 枠色 = "": リサイズ = False
            If UBound(行) >= 4 Then テーマ名 = Trim$(行(4))
            If UBound(行) >= 5 Then 題背景 = Trim$(行(5))
            If UBound(行) >= 6 Then 題文字 = Trim$(行(6))
            If UBound(行) >= 7 Then リサイズ = (Trim$(行(7)) = "1")
            If UBound(行) >= 8 Then 枠色 = Trim$(行(8))
            下限を決める 槽, リサイズ
            タイトルバー色を合わせる m枠(槽).窓, (LCase$(テーマ名) = "dark"), 題背景, 題文字, 枠色
            JSを実行槽 槽, "if(window.__turboBand)window.__turboBand(" & JS文字(題背景) & "," & JS文字(題文字) & ");"
            If Len(m枠(槽).初期JSON) > 2 Then
                JSを実行槽 槽, "if(window.__turboApply)window.__turboApply(" & m枠(槽).初期JSON & ");"
            End If
            If Len(m枠(槽).追送) > 0 Then JSを実行槽 槽, m枠(槽).追送: m枠(槽).追送 = ""
            窓を見せる 槽
        ElseIf Left$(残り, 6) = "THEME" & vbTab Then
            Dim 切替名 As String, 切替背景 As String, 切替文字 As String, 切替枠 As String
            行 = Split(残り, vbTab)
            切替名 = "": 切替背景 = "": 切替文字 = "": 切替枠 = ""
            If UBound(行) >= 1 Then 切替名 = Trim$(行(1))
            If UBound(行) >= 2 Then 切替背景 = Trim$(行(2))
            If UBound(行) >= 3 Then 切替文字 = Trim$(行(3))
            If UBound(行) >= 4 Then 切替枠 = Trim$(行(4))
            タイトルバー色を合わせる m枠(槽).窓, (LCase$(切替名) = "dark"), 切替背景, 切替文字, 切替枠
            JSを実行槽 槽, "if(window.__turboBand)window.__turboBand(" & JS文字(切替背景) & "," & JS文字(切替文字) & ");"
        ElseIf 残り = "FOCUS" Then
            Escを片付け始める m枠(槽).窓
        ElseIf 残り = "BLUR" Then
            Escを片付け終える m枠(槽).窓
        ElseIf 残り = "POS" Then
            動いた後を合わせる 槽
        ElseIf 残り = "IME" Then
            IMEを合わせる m枠(槽).窓, m枠(槽).初期IME
        ElseIf 残り = "MAX" Then
            最大化を切り替える 槽
        ElseIf Left$(残り, 5) = "SIZE" & vbTab Then
            行 = Split(残り, vbTab)
            If UBound(行) >= 2 Then 縁で大きさを変える 槽, CLng(Val(行(1))), CLng(Val(行(2)))
        ElseIf 残り = "CLOSE" Or 残り = "CLOSEX" Then
            mEsc中 = (残り = "CLOSE")    ' CLOSE は Esc、CLOSEX は帯の ×
            Set 返事 = Nothing
            If Len(m枠(槽).窓口) > 0 Then
                Set 状態 = CreateObject("Scripting.Dictionary"): 状態.CompareMode = vbTextCompare
                Set 補足 = CreateObject("Scripting.Dictionary"): 補足.CompareMode = vbTextCompare
                On Error Resume Next
                Set 返事 = 窓口を呼ぶ(槽, "__close", 状態, 補足)
                On Error GoTo 0
                If m枠(槽).連番 <> 番 Then Exit Sub
            End If
            If Not 返事 Is Nothing Then
                If 返事.Exists("__cancel_close") Then
                    If CStr(返事("__cancel_close")) = "1" Then GoTo 次の便り
                End If
            End If
            最後の結末 = "閉じました"
            m枠(槽).閉じた = True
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
                    値 = Replace(Replace(Mid$(行(番号), 切 + 1), Chr$(31), vbCrLf), Chr$(30), vbTab)
                    If Left$(鍵, 2) = "__" Then
                        補足(鍵) = 値
                    Else
                        状態(鍵) = 値
                    End If
                End If
            Next 番号
            Set 返事 = Nothing
            mEsc中 = 補足.Exists("__esc")
            If Len(m枠(槽).窓口) > 0 Then
                Set 返事 = 窓口を呼ぶ(槽, イベント名, 状態, 補足)
            End If
            ' 呼んだ先で、このフォームが閉じて同じ枠に次のフォームが開いた＝返事（閉じる・題）を次のフォームに当てない
            If m枠(槽).連番 <> 番 Then Exit Sub
            SetCursor LoadCursorW(0, TB_IDC_ARROW)
            If Not 返事 Is Nothing Then
                窓の分を当てる 槽, 返事
                If 返事.Exists("__close") Then
                    If CStr(返事("__close")) = "1" Then
                        最後の結末 = "終了"
                        If 返事.Exists("__reason") Then 最後の結末 = CStr(返事("__reason"))
                        m枠(槽).閉じた = True
                        Exit Sub
                    End If
                End If
                If 返事.Count > 0 Then
                    JSを実行槽 槽, "if(window.__turboApply)window.__turboApply(" & 辞書をJSONに(返事) & ");"
                End If
            End If
        End If
次の便り:
    Loop
End Sub

' フォームの窓口を呼ぶ。呼んでいる間は「いま出来事をさばいている枠」をこの枠にする（子フォームの親になる）
Private Function 窓口を呼ぶ(ByVal 槽 As Long, ByVal イベント名 As String, ByVal 状態 As Object, ByVal 補足 As Object) As Object
    Dim 前 As Long, 誤り番 As Long, 誤り元 As String, 誤り文 As String
    前 = m現在槽
    m現在槽 = 槽
    On Error GoTo 戻す
    中断を止める
    Set 窓口を呼ぶ = Application.Run(m枠(槽).窓口, イベント名, 状態, 補足)
    中断を止める
    m現在槽 = 前
    Exit Function
戻す:
    誤り番 = Err.Number: 誤り元 = Err.Source: 誤り文 = Err.Description
    中断を止める
    m現在槽 = 前
    On Error GoTo 0
    Err.Raise 誤り番, 誤り元, 誤り文
End Function

Private Function 便りを取る(ByVal 槽 As Long, ByRef 出 As String) As Boolean
    Dim 札 As String
    If m枠(槽).皿 Is Nothing Then Exit Function
    札 = m枠(槽).目印 & "_" & CStr(m枠(槽).読番 + 1)
    If Not m枠(槽).皿.Exists(札) Then Exit Function
    出 = CStr(m枠(槽).皿.Item(札))
    m枠(槽).皿.Remove 札
    m枠(槽).読番 = m枠(槽).読番 + 1
    便りを取る = True
End Function

Private Function HEXを色番に(ByVal 文字 As String) As Long
    Dim s As String
    HEXを色番に = TB_DWM_COLOR_DEFAULT
    s = Trim$(文字)
    If Len(s) <> 7 Or Left$(s, 1) <> "#" Then Exit Function
    On Error GoTo 無効
    HEXを色番に = CLng("&H" & Mid$(s, 2, 2)) + CLng("&H" & Mid$(s, 4, 2)) * 256& + CLng("&H" & Mid$(s, 6, 2)) * 65536
    Exit Function
無効:
    HEXを色番に = TB_DWM_COLOR_DEFAULT
End Function

Private Sub タイトルバー色を合わせる(ByVal 窓 As LongPtr, ByVal 暗く As Boolean, Optional ByVal 背景色 As String = "", Optional ByVal 文字色 As String = "", Optional ByVal 枠色 As String = "")
    Dim 値 As Long, 角丸 As Long, 色値 As Long
    If 窓 = 0 Or IsWindow(窓) = 0 Then Exit Sub
    値 = IIf(暗く, 1&, 0&)
    ' Windows 11 / Win10 2004+ は属性 20、旧版は属性 19
    If DwmSetWindowAttribute(窓, 20, 値, 4) <> 0 Then
        DwmSetWindowAttribute 窓, 19, 値, 4
    End If
    ' Windows 11 角丸枠（DWMWA_WINDOW_CORNER_PREFERENCE = 33, DWMWCP_ROUND = 2）
    角丸 = 2&
    DwmSetWindowAttribute 窓, 33, 角丸, 4
    ' DWMWA_BORDER_COLOR = 34 / DWMWA_CAPTION_COLOR = 35 / DWMWA_TEXT_COLOR = 36
    色値 = HEXを色番に(枠色)
    DwmSetWindowAttribute 窓, 34, 色値, 4
    色値 = HEXを色番に(背景色)
    DwmSetWindowAttribute 窓, 35, 色値, 4
    色値 = HEXを色番に(文字色)
    DwmSetWindowAttribute 窓, 36, 色値, 4
End Sub

' 大きさを変えられるフォームか。変えられるときは、開いたときの 7 割（320×240 より小さくはしない）を下限にする
Private Sub 下限を決める(ByVal 槽 As Long, ByVal リサイズ可 As Boolean)
    Dim 基幅 As Double, 基高 As Double
    m枠(槽).リサイズ可 = リサイズ可
    基幅 = CDbl(m枠(槽).目標幅) * 0.7
    If 基幅 < 320# Then 基幅 = 320#
    基高 = CDbl(m枠(槽).目標高) * 0.7
    If 基高 < 240# Then 基高 = 240#
    m枠(槽).最小幅 = CLng(基幅)
    m枠(槽).最小高 = CLng(基高)
End Sub

' 画面の縁（右・下・右下の角）をつかんで動かしている間、行き先の大きさが次々に届く
Private Sub 縁で大きさを変える(ByVal 槽 As Long, ByVal 幅 As Long, ByVal 高さ As Long)
    If Not m枠(槽).リサイズ可 Or m枠(槽).最大 Then Exit Sub
    If 幅 < m枠(槽).最小幅 Then 幅 = m枠(槽).最小幅
    If 高さ < m枠(槽).最小高 Then 高さ = m枠(槽).最小高
    窓の大きさを変える槽 槽, 幅, 高さ
End Sub

Private Sub 最大化を切り替える(ByVal 槽 As Long)
    Dim 枠 As TB_RECT
    If Not m枠(槽).リサイズ可 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    If m枠(槽).最大 Then
        枠 = m枠(槽).元枠
    Else
        If Not モニタ作業枠(m枠(槽).窓, 枠) Then Exit Sub
        GetWindowRect m枠(槽).窓, m枠(槽).元枠
    End If
    m枠(槽).最大 = Not m枠(槽).最大
    SetWindowPos m枠(槽).窓, 0, 枠.Left, 枠.Top, 枠.Right - 枠.Left, 枠.Bottom - 枠.Top, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    大きさを合わせる槽 槽
    呼ぶ0 m枠(槽).操作, TB_VT_CTRL_NOTIFY_POS
    JSを実行槽 槽, "if(window.__turboMax)window.__turboMax(" & IIf(m枠(槽).最大, "1", "0") & ");"
End Sub

' 帯をつかんで動かした後（画面が知らせる）。倍率の違う画面へ移っていたら、大きさと文字の倍率も合わせる
Private Sub 動いた後を合わせる(ByVal 槽 As Long)
    Dim dpi As Long
    If m枠(槽).操作 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    呼ぶ0 m枠(槽).操作, TB_VT_CTRL_NOTIFY_POS
    dpi = GetDpiForWindow(m枠(槽).窓)
    If dpi <= 0 Or dpi = m枠(槽).窓倍率 Then Exit Sub
    m枠(槽).窓倍率 = dpi
    If Not m枠(槽).最大 Then
        SetWindowPos m枠(槽).窓, 0, 0, 0, CLng(CDbl(m枠(槽).目標幅) * dpi / 96#), CLng(CDbl(m枠(槽).目標高) * dpi / 96#), TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
    大きさを合わせる槽 槽
    ズームを合わせる 槽
End Sub

Private Sub 窓を見せる(ByVal 槽 As Long)
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    If m枠(槽).操作 <> 0 Then 呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_PUT_VISIBLE, 1
    ShowWindow m枠(槽).窓, TB_SW_SHOW
    UpdateWindow m枠(槽).窓
    SetForegroundWindow m枠(槽).窓
    If m枠(槽).操作 <> 0 Then 呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_MOVE_FOCUS, 0
    m枠(槽).見せた = True
    Escを片付け始める m枠(槽).窓
    m枠(槽).窓時刻 = Timer
    m枠(槽).窓倍率 = GetDpiForWindow(m枠(槽).窓)
    If m試し中 Then
        試しに書く "Hwnd", CStr(m枠(槽).窓)
        試しに書く "Hwnd_" & CStr(槽), CStr(m枠(槽).窓)
    End If
End Sub

' ============================================================
'  WebView2 窓の作成・再利用・DPI/TextScaleFactor 厳密補正
' ============================================================

' フォームの Left / Top（ポイント）と画面の点の行き来。Excel の窓の位置を物差しにする
Private Function 画面の点へ(ByVal 上か As Boolean, ByVal 点 As Double) As Long
    Dim 枠 As TB_RECT, dpi As Long
    dpi = GetDpiForWindow(Application.hWnd): If dpi <= 0 Then dpi = 96
    GetWindowRect Application.hWnd, 枠
    If 上か Then
        画面の点へ = 枠.Top + CLng((点 - Application.Top) * dpi / 72#)
    Else
        画面の点へ = 枠.Left + CLng((点 - Application.Left) * dpi / 72#)
    End If
End Function

' 決めた位置があればそこへ。どの画面にも掛からない所なら、まん中のまま
Private Sub 決めた位置にする(ByVal 槽 As Long, ByVal 外幅 As Long, ByVal 外高 As Long, ByRef 左 As Long, ByRef 上 As Long)
    Dim 枠 As TB_RECT
    If Len(m枠(槽).置き左) = 0 And Len(m枠(槽).置き上) = 0 Then Exit Sub
    枠.Left = 左: 枠.Top = 上
    If Len(m枠(槽).置き左) > 0 Then 枠.Left = 画面の点へ(False, CDbl(Val(m枠(槽).置き左))) + 見えない縁()
    If Len(m枠(槽).置き上) > 0 Then 枠.Top = 画面の点へ(True, CDbl(Val(m枠(槽).置き上)))
    枠.Right = 枠.Left + 外幅: 枠.Bottom = 枠.Top + 外高
    If MonitorFromRect(枠, 0) = 0 Then Exit Sub
    左 = 枠.Left: 上 = 枠.Top
End Sub

' 枠のある窓（UserForm）は、Windows が付ける見えない縁の分だけ左へはみ出して数える。
' フォームの Left は縁つきで数えた値のままにして、枠の無いこの窓は、出す所と読む所でその分をずらす
Private Function 見えない縁() As Long
    Dim 枠 As TB_RECT, dpi As Long
    dpi = GetDpiForWindow(Application.hWnd): If dpi <= 0 Then dpi = 96
    AdjustWindowRectExForDpi 枠, &H80C80000, 0, 1, dpi
    見えない縁 = -枠.Left
End Function

' フォームの窓が今ある所（ポイント）。閉じたばかりの窓も、閉じる前の手（QueryClose）が読めるように答える
Public Function 窓の位置を読む(ByVal 窓口 As String, ByVal 上か As Boolean, ByRef 値 As Double) As Boolean
    Dim 槽 As Long, 当たり As Long, 枠 As TB_RECT, 親枠 As TB_RECT, dpi As Long
    当たり = -1
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).窓 <> 0 And StrComp(m枠(槽).窓口, 窓口, vbTextCompare) = 0 Then
            If 当たり < 0 Then
                当たり = 槽
            ElseIf m枠(槽).連番 > m枠(当たり).連番 Then
                当たり = 槽
            End If
        End If
    Next 槽
    If 当たり < 0 Then Exit Function
    If IsWindow(m枠(当たり).窓) = 0 Then Exit Function
    dpi = GetDpiForWindow(Application.hWnd): If dpi <= 0 Then dpi = 96
    GetWindowRect Application.hWnd, 親枠
    GetWindowRect m枠(当たり).窓, 枠
    If 上か Then
        値 = Application.Top + (枠.Top - 親枠.Top) * 72# / dpi
    Else
        値 = Application.Left + (枠.Left - 見えない縁() - 親枠.Left) * 72# / dpi
    End If
    窓の位置を読む = True
End Function

Private Function モニタ作業枠(ByVal 窓 As LongPtr, ByRef 作業枠 As TB_RECT) As Boolean
    Dim 監視 As LongPtr, 情報 As TB_MONITORINFO
    監視 = MonitorFromWindow(窓, 2)
    If 監視 = 0 Then Exit Function
    情報.cbSize = LenB(情報)
    If GetMonitorInfoW(監視, 情報) <> 0 Then
        作業枠 = 情報.rcWork
        モニタ作業枠 = True
    End If
End Function

Private Sub 外寸を計算(ByVal 幅 As Long, ByVal 高さ As Long, ByVal dpi As Long, ByRef 外幅 As Long, ByRef 外高 As Long, Optional ByVal 基準高 As Long = 0)
    Dim 枠 As TB_RECT, 画面高 As Long
    枠.Right = CLng(CDbl(幅) * CDbl(dpi) / 96#)
    枠.Bottom = CLng(CDbl(高さ) * CDbl(dpi) / 96#)
    AdjustWindowRectExForDpi 枠, TB_WS_DIALOG, 0, TB_WS_EX_DIALOG, dpi
    外幅 = 枠.Right - 枠.Left
    外高 = 枠.Bottom - 枠.Top
    画面高 = IIf(基準高 > 200, 基準高, GetSystemMetrics(1))
    If 画面高 > 200 And 外高 > CLng(画面高 * 0.96) Then 外高 = CLng(画面高 * 0.96)
End Sub

Private Sub 内寸を厳密補正(ByVal 槽 As Long, ByVal 幅 As Long, ByVal 高さ As Long, ByVal dpi As Long)
    Dim 実内 As TB_RECT, 実外 As TB_RECT, 目内幅 As Long, 目内高 As Long, 差幅 As Long, 差高 As Long
    If m枠(槽).窓 = 0 Or IsWindow(m枠(槽).窓) = 0 Then Exit Sub
    目内幅 = CLng(CDbl(幅) * CDbl(dpi) / 96#)
    目内高 = CLng(CDbl(高さ) * CDbl(dpi) / 96#)
    GetClientRect m枠(槽).窓, 実内
    差幅 = 目内幅 - (実内.Right - 実内.Left)
    差高 = 目内高 - (実内.Bottom - 実内.Top)
    If (差幅 <> 0 Or 差高 <> 0) And Abs(差幅) < 80 And Abs(差高) < 120 Then
        GetWindowRect m枠(槽).窓, 実外
        SetWindowPos m枠(槽).窓, 0, 0, 0, (実外.Right - 実外.Left) + 差幅, (実外.Bottom - 実外.Top) + 差高, _
            TB_SWP_NOMOVE Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
End Sub

Private Sub ズームを合わせる(ByVal 槽 As Long)
    Dim 倍率 As Double
    If m枠(槽).操作 = 0 Then Exit Sub
    倍率 = 文字倍率を読む()
    If 倍率 <= 0# Then 倍率 = 1#
    m枠(槽).現ズーム = 1# / 倍率
    呼ぶ1実 m枠(槽).操作, TB_VT_CTRL_PUT_ZOOM, m枠(槽).現ズーム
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

Private Function 窓を用意する(ByVal 槽 As Long, ByVal 画面 As String, ByVal 題 As String, ByVal 幅 As Long, ByVal 高さ As Long, _
                            ByVal 口 As String, ByVal 置き場 As String, ByVal オーナー As LongPtr) As Boolean
    Dim 場所 As String, 結果 As Long, 親枠 As TB_RECT, 作業枠 As TB_RECT, 作業あり As Boolean
    Dim dpi As Long, 窓dpi As Long, 外幅 As Long, 外高 As Long, 左 As Long, 上 As Long, 基準高 As Long

    m枠(槽).閉じた = False
    m枠(槽).見せた = False
    m枠(槽).再利用 = True

    If Len(置き場) = 0 Then 置き場 = Environ$("LOCALAPPDATA") & "\VbaTurboWV2"

    dpi = GetDpiForWindow(オーナー)
    If dpi <= 0 Then dpi = 96
    作業あり = モニタ作業枠(オーナー, 作業枠)
    If 作業あり Then 基準高 = 作業枠.Bottom - 作業枠.Top
    外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高
    GetWindowRect オーナー, 親枠
    左 = 親枠.Left + ((親枠.Right - 親枠.Left) - 外幅) \ 2
    上 = 親枠.Top + ((親枠.Bottom - 親枠.Top) - 外高) \ 2
    If 作業あり Then
        If 左 + 外幅 > 作業枠.Right Then 左 = 作業枠.Right - 外幅
        If 上 + 外高 > 作業枠.Bottom Then 上 = 作業枠.Bottom - 外高
        If 左 < 作業枠.Left Then 左 = 作業枠.Left
        If 上 < 作業枠.Top Then 上 = 作業枠.Top
    Else
        If 左 < 0 Then 左 = 0
        If 上 < 0 Then 上 = 0
    End If
    決めた位置にする 槽, 外幅, 外高, 左, 上

    ' 環境条件が変わった場合は全スロットをリセットして新環境で作り直す
    If m環境 <> 0 And (m置き場 <> 置き場 Or m前の口 <> 口) Then
        完全に片付ける
        m枠(槽).閉じた = False
        m枠(槽).見せた = False
        m枠(槽).再利用 = True
    End If

    ' このスロットに温めてある窓を再利用（2回目以降は超高速。マルチブック切替時はオーナー一致を確認）
    If m枠(槽).窓 <> 0 And IsWindow(m枠(槽).窓) <> 0 And m枠(槽).操作 <> 0 And m枠(槽).中身 <> 0 And m置き場 = 置き場 And m前の口 = 口 And m枠(槽).作成オーナー = オーナー Then
        受け口をつなぐ 槽
        SetWindowTextW m枠(槽).窓, StrPtr(題)
        SetWindowPos m枠(槽).窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
        窓dpi = GetDpiForWindow(m枠(槽).窓)
        If 窓dpi > 0 And 窓dpi <> dpi Then
            dpi = 窓dpi
            外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高
            SetWindowPos m枠(槽).窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
        End If
        内寸を厳密補正 槽, 幅, 高さ, dpi
        大きさを合わせる槽 槽
        呼ぶ0 m枠(槽).操作, TB_VT_CTRL_NOTIFY_POS
        ズームを合わせる 槽
        呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_PUT_VISIBLE, 1
        結果 = 画面を移す(槽, 画面)
        If 結果 = TB_S_OK Then
            窓を用意する = True
            Exit Function
        End If
    End If

    枠を片付ける 槽
    m枠(槽).親窓 = オーナー   ' 片付けで消えるので控え直す（無いと、閉じたとき親の窓へ戻れない）
    m枠(槽).閉じた = False
    m枠(槽).見せた = False
    m枠(槽).再利用 = True

    場所 = 器を探す()
    If Len(場所) = 0 Then 最後の誤り = "WebView2 ランタイムが見つかりません": Exit Function
    If m部品 = 0 Then m部品 = LoadLibraryW(StrPtr(場所))
    If m部品 = 0 Then 最後の誤り = "EmbeddedBrowserWebView.dll を読み込めません": Exit Function
    If m作る口 = 0 Then m作る口 = GetProcAddress(m部品, "CreateWebViewEnvironmentWithOptionsInternal")
    If m作る口 = 0 Then 最後の誤り = "WebView2 の入口関数が見つかりません": Exit Function

    IID用意
    取っ手用意 槽

    If Len(口) > 0 Then
        SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), StrPtr("--remote-debugging-port=" & 口)
    Else
        SetEnvironmentVariableW StrPtr("WEBVIEW2_ADDITIONAL_BROWSER_ARGUMENTS"), 0
    End If

    If Not 窓を作る(槽, 題, 左, 上, 外幅, 外高, オーナー) Then GoTo 失敗
    窓dpi = GetDpiForWindow(m枠(槽).窓)
    If 窓dpi > 0 And 窓dpi <> dpi Then
        dpi = 窓dpi
        外寸を計算 幅, 高さ, dpi, 外幅, 外高, 基準高
        SetWindowPos m枠(槽).窓, 0, 左, 上, 外幅, 外高, TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE
    End If
    内寸を厳密補正 槽, 幅, 高さ, dpi

    If m環境 = 0 Then
        m環境の戻り = False
        結果 = 環境作成(置き場)
        If 結果 <> TB_S_OK Then 最後の誤り = "WebView2 環境作成失敗 (0x" & Hex$(結果) & ")": GoTo 失敗
        If Not 旗を待つ(m環境の戻り, 20#) Then 最後の誤り = "WebView2 環境作成が時間切れ": GoTo 失敗
        If m環境の誤り <> TB_S_OK Or m環境 = 0 Then 最後の誤り = "WebView2 環境エラー (0x" & Hex$(m環境の誤り) & ")": GoTo 失敗
        m置き場 = 置き場
        m前の口 = 口
    End If

    m枠(槽).操作の戻り = False
    結果 = 呼ぶ2(m環境, TB_VT_ENV_CREATE_CTRL, m枠(槽).窓, m枠(槽).操作取っ手)
    If 結果 <> TB_S_OK Then 最後の誤り = "WebView2 Controller作成失敗 (0x" & Hex$(結果) & ")": GoTo 失敗
    If Not 旗を待つ(m枠(槽).操作の戻り, 20#) Then 最後の誤り = "WebView2 Controller作成が時間切れ": GoTo 失敗
    If m枠(槽).操作の誤り <> TB_S_OK Or m枠(槽).操作 = 0 Then 最後の誤り = "WebView2 Controllerエラー (0x" & Hex$(m枠(槽).操作の誤り) & ")": GoTo 失敗

    大きさを合わせる槽 槽
    ズームを合わせる 槽
    呼ぶ1長 m枠(槽).操作, TB_VT_CTRL_PUT_VISIBLE, 1
    If 呼ぶ1(m枠(槽).操作, TB_VT_CTRL_GET_WV2, VarPtr(m枠(槽).中身)) <> TB_S_OK Or m枠(槽).中身 = 0 Then
        最後の誤り = "CoreWebView2 取得失敗"
        GoTo 失敗
    End If
    受け口をつなぐ 槽
    結果 = 画面を移す(槽, 画面)
    If 結果 <> TB_S_OK Then 最後の誤り = "Navigate 失敗 (0x" & Hex$(結果) & ")": GoTo 失敗

    窓を用意する = True
    Exit Function

失敗:
    枠を片付ける 槽
End Function

Private Function 画面を移す(ByVal 槽 As Long, ByVal 画面 As String) As Long
    画面を移す = 呼ぶ1(m枠(槽).中身, TB_VT_WV2_NAVIGATE_STR, StrPtr(画面))
End Function

' ファイルの画面も、モジュールに持たせた画面と同じ道（文字で渡す）で出す。頭に題の帯と便りの送り手を足せるように
Private Function 画面を読む(ByVal 先 As String) As String
    With CreateObject("ADODB.Stream")
        .Type = 2: .Charset = "utf-8": .Open
        .LoadFromFile 先
        画面を読む = .ReadText
        .Close
    End With
End Function

' 窓の受け手は Windows のダイアログの標準の物。VBA の番地を入れない＝VBA が止まっても消えても窓は壊れない。
' × や Alt+F4 で勝手に窓を壊さないのも、この受け手を選んだ訳（閉じてよいかは画面の便りで VBA が決める）
Private Function 素の受け手() As LongPtr
    素の受け手 = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "DefDlgProcW")
End Function

Private Function 窓を作る(ByVal 槽 As Long, ByVal 題 As String, ByVal 左 As Long, ByVal 上 As Long, ByVal 幅 As Long, ByVal 高さ As Long, ByVal オーナー As LongPtr) As Boolean
    Dim 類型 As TB_WNDCLASSEXW, 家 As LongPtr

    家 = GetModuleHandleW(0)
    If Len(m類) = 0 Then
        m類 = "TurboWV2_" & Format$(Now, "hhnnss") & "_" & CStr(Int(Rnd * 100000))
        類型.cbSize = LenB(類型)
        類型.lpfnWndProc = 素の受け手()
        類型.cbWndExtra = 48    ' ダイアログの受け手が使う分（DLGWINDOWEXTRA）
        類型.hInstance = 家
        類型.hCursor = LoadCursorW(0, TB_IDC_ARROW)
        類型.hbrBackground = TB_COLOR_BTNFACE + 1
        類型.lpszClassName = StrPtr(m類)
        If RegisterClassExW(類型) = 0 Then
            m類 = ""
            最後の誤り = "RegisterClassExW 失敗"
            Exit Function
        End If
    End If
    m枠(槽).窓 = CreateWindowExW(TB_WS_EX_DIALOG, StrPtr(m類), StrPtr(題), TB_WS_DIALOG, 左, 上, 幅, 高さ, オーナー, 0, 家, 0)
    If m枠(槽).窓 = 0 Then
        最後の誤り = "CreateWindowExW 失敗"
        Exit Function
    End If
    m枠(槽).作成オーナー = オーナー
    SetPropW m枠(槽).窓, StrPtr("TurboWV2:" & ThisWorkbook.Name), 1    ' 変数が消えた後でも、このブックの窓だと分かる名札
    SetWindowPos m枠(槽).窓, 0, 0, 0, 0, 0, TB_SWP_NOMOVE Or &H1 Or TB_SWP_NOZORDER Or TB_SWP_NOACTIVATE Or TB_SWP_FRAMECHANGED
    窓を作る = True
End Function

Private Function 窓から槽を探す(ByVal 窓 As LongPtr) As Long
    Dim 槽 As Long
    窓から槽を探す = -1
    If 窓 = 0 Then Exit Function
    For 槽 = 0 To TB_MAX_DEPTH
        If m枠(槽).窓 = 窓 Then 窓から槽を探す = 槽: Exit Function
    Next 槽
End Function

Private Sub 窓の後始末(ByVal 槽 As Long)
    If m枠(槽).中身 <> 0 Then
        便りの口を外す 槽
        解放 m枠(槽).中身
        m枠(槽).中身 = 0
    End If
    If m枠(槽).操作 <> 0 Then
        呼ぶ0 m枠(槽).操作, TB_VT_CTRL_CLOSE
        解放 m枠(槽).操作
        m枠(槽).操作 = 0
    End If
    m枠(槽).窓 = 0
End Sub

Private Sub 大きさを合わせる槽(ByVal 槽 As Long)
    Dim 枠 As TB_RECT
    If m枠(槽).窓 = 0 Or m枠(槽).操作 = 0 Then Exit Sub
    GetClientRect m枠(槽).窓, 枠
    呼ぶ1 m枠(槽).操作, TB_VT_CTRL_PUT_BOUNDS, VarPtr(枠)
End Sub

Private Function 旗を待つ(ByRef 旗 As Boolean, ByVal 秒 As Double) As Boolean
    Dim 始 As Double
    始 = Timer
    Do While Not 旗
        DoEvents
        中断を止める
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
        If ファイル存在(候補) Then 器を探す = 候補: Exit Function
    End If
    If レジストリ読む(TB_HKEY_CURRENT_USER, "Software\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "pv", 版) Then
        レジストリ読む TB_HKEY_CURRENT_USER, "Software\Microsoft\EdgeUpdate\Clients\" & TB_WV2_GUID, "location", 場所
        If Len(場所) = 0 Then 場所 = Environ$("LOCALAPPDATA") & "\Microsoft\EdgeWebView\Application"
        候補 = 場所 & "\" & 版 & "\EBWebView\x64\EmbeddedBrowserWebView.dll"
        If ファイル存在(候補) Then 器を探す = 候補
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
'  軽量 COM コールバック（64bit・スロット番号埋め込み対応）
' ============================================================

Private Sub IID用意()
    If mIID用意 Then Exit Sub
    CLSIDFromString StrPtr(TB_IID_UNKNOWN), mIID未知
    CLSIDFromString StrPtr(TB_IID_ENV), mIID環境
    CLSIDFromString StrPtr(TB_IID_CTRL), mIID操作
    mIID用意 = True
End Sub

Private Sub 取っ手用意(ByVal 槽 As Long)
    If m環境取っ手 = 0 Then
        m環境取っ手 = 取っ手作成(TB_KIND_ENV, 0, AddressOf Turbo_InvokeEnv, m環境表)
    End If
    If m枠(槽).操作取っ手 = 0 Then
        m枠(槽).操作取っ手 = 取っ手作成(TB_KIND_CTRL, 槽, AddressOf Turbo_InvokeCtrl, m枠(槽).操作表)
    End If
End Sub

' オブジェクト配置(24B): +0 vtbl(8B), +8 refcnt(4B), +12 kind(4B), +16 slot(4B)
Private Function 取っ手作成(ByVal 種 As Long, ByVal 槽 As Long, ByVal 先 As LongPtr, ByRef 表の番地 As LongPtr) As LongPtr
    Dim 表(0 To 3) As LongPtr, 物 As LongPtr, 数 As Long, 回 As Long

    表(0) = tb番地(AddressOf Turbo_QI)
    表(3) = 先
    ' WebView2 は結果（環境・操作）を渡す直前に AddRef(物) を呼ぶ。そこを GetAsyncKeyState にして、物の番地の下 32 ビットを Esc の番号
    ' （&H1B）にしておくと、VBA に入る前に Esc の覚えが必ず消える（数は物を消すのに使っていないので、数えなくてよい）
    表(1) = GetProcAddress(GetModuleHandleW(StrPtr("user32.dll")), "GetAsyncKeyState")
    表(2) = 表(1)
    If 表(1) <> 0 Then
        For 回 = 0 To 255
            表の番地 = VirtualAlloc(CLngPtr(&H200000000000^ + &H100000000^ * 回), 4096, &H3000, 4)
            If 表の番地 <> 0 Then Exit For
        Next 回
    End If
    If 表の番地 <> 0 Then
        物 = 表の番地 + TB_VK_ESCAPE
        CopyMemory 表の番地 + &H100, VarPtr(表(0)), 32
        表の番地 = 表の番地 + &H100
    Else
        表(1) = tb番地(AddressOf Turbo_AddRef)
        表(2) = tb番地(AddressOf Turbo_Release)
        表の番地 = GlobalAlloc(TB_GPTR, 32)
        CopyMemory 表の番地, VarPtr(表(0)), 32
        物 = GlobalAlloc(TB_GPTR, 24)
    End If
    数 = 1
    CopyMemory 物, VarPtr(表の番地), 8
    CopyMemory 物 + 8, VarPtr(数), 4
    CopyMemory 物 + 12, VarPtr(種), 4
    CopyMemory 物 + 16, VarPtr(槽), 4
    取っ手作成 = 物
End Function

Private Sub 取っ手解放(ByRef 物 As LongPtr, ByRef 表の番地 As LongPtr)
    If 物 <> 0 And 表の番地 = 物 - TB_VK_ESCAPE + &H100 Then
        VirtualFree 物 - TB_VK_ESCAPE, 0, &H8000&
    Else
        If 物 <> 0 Then GlobalFree 物
        If 表の番地 <> 0 Then GlobalFree 表の番地
    End If
    物 = 0
    表の番地 = 0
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
    Dim 槽 As Long
    CopyMemory VarPtr(槽), 己 + 16, 4
    If 槽 < 0 Or 槽 > TB_MAX_DEPTH Then Exit Function
    m枠(槽).操作の誤り = 誤り
    If 誤り = TB_S_OK And 操作 <> 0 Then
        足す 操作
        m枠(槽).操作 = 操作
    Else
        m枠(槽).操作 = 0
    End If
    m枠(槽).操作の戻り = True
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
    Dim 下2 As Long, 上2 As Long, 列 As Long, 行部() As String
    On Error GoTo 一次元
    下2 = LBound(配列, 2): 上2 = UBound(配列, 2)
    下 = LBound(配列, 1): 上 = UBound(配列, 1)
    If 上 < 下 Then 配列をJSONに = "[]": Exit Function
    ReDim 部品(0 To 上 - 下)
    For 添 = 下 To 上
        If 上2 < 下2 Then
            部品(添 - 下) = "[]"
        Else
            ReDim 行部(0 To 上2 - 下2)
            For 列 = 下2 To 上2
                If IsArray(配列(添, 列)) Then
                    行部(列 - 下2) = 配列をJSONに(配列(添, 列))
                Else
                    行部(列 - 下2) = JS文字(値の文字(配列(添, 列)))
                End If
            Next 列
            部品(添 - 下) = "[" & Join(行部, ",") & "]"
        End If
    Next 添
    配列をJSONに = "[" & Join(部品, ",") & "]"
    Exit Function
一次元:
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

' --- Unicode 対応・呼び出し元の Dir$ を壊さない存在確認 ---
Private Function ファイル存在(ByVal パス As String) As Boolean
    Dim 属 As Long
    If Len(パス) = 0 Then Exit Function
    属 = GetFileAttributesW(StrPtr(パス))
    If 属 <> -1 Then
        If (属 And 16) = 0 Then ファイル存在 = True
    End If
End Function

Private Function フォルダ存在(ByVal パス As String) As Boolean
    Dim 属 As Long
    If Len(パス) = 0 Then Exit Function
    属 = GetFileAttributesW(StrPtr(パス))
    If 属 <> -1 Then
        If (属 And 16) <> 0 Then フォルダ存在 = True
    End If
End Function

' --- 自動テスト用の受け渡し口（%TEMP%\turbo_test）---
Private Function 試しの所() As String
    試しの所 = Environ$("TEMP") & "\turbo_test"
End Function

Private Function 試しの値を読む(ByVal 名 As String) As String
    Dim 先 As String, 番 As Integer, 行 As String
    On Error GoTo 無し
    先 = 試しの所() & "\" & 名 & ".txt"
    If Not ファイル存在(先) Then Exit Function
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
    If Not フォルダ存在(試しの所()) Then Exit Sub
    番 = FreeFile
    Open 試しの所() & "\" & 名 & ".txt" For Output As #番
    Print #番, 値
    Close #番
無し:
End Sub

'======================================================================
' フォームの設定（一覧・URL など、使う人が変えて残す値）をファイル自身に持つ
'   置き場はシート「フォームの設定」（見えない状態）。1 行 = フォーム名・部品名・値。
'   ブックを写しても、シートごと別のブックへ移しても付いて行く。
'   元の UserForm が残っているブックでは、その UserForm が持つ値を正とする
'======================================================================
Public Function 設定を読む(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String, ByRef 文 As String) As Boolean
    Dim 表 As Object, 欄 As Object, 番 As Long
    文 = ""
    設定の誤り = ""
    If ブック Is Nothing Then Exit Function
    Set 欄 = 元フォームの欄(ブック, フォーム名, 部品名)
    If Not 欄 Is Nothing Then
        文 = CStr(欄.Text)
        設定を読む = True
        Exit Function
    End If
    Set 表 = 設定の表(ブック, False)
    If 表 Is Nothing Then Exit Function
    番 = 設定の行(表, フォーム名, 部品名)
    If 番 = 0 Then Exit Function
    文 = Replace(CStr(表.Cells(番, 3).Value), vbLf, vbCrLf)
    設定の誤り = ""
    設定を読む = True
End Function

Public Function 設定の値(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String) As String
    Dim 文 As String
    If 設定を読む(ブック, フォーム名, 部品名, 文) Then 設定の値 = 文
End Function

' 書くだけで保存はしない（保存は呼ぶ側で）。書けなければ False を返し、訳を 設定の誤り に入れる
Public Function 設定を書く(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String, ByVal 文 As String) As Boolean
    Dim 表 As Object, 欄 As Object, 番 As Long, 中 As String, 前の出来事 As Boolean
    設定の誤り = ""
    If ブック Is Nothing Then Exit Function
    中 = Replace(文, vbCrLf, vbLf)
    If Len(中) > 32767 Then 設定の誤り = "長すぎて残せません（32,767 文字まで）": Exit Function
    Set 表 = 設定の表(ブック, False)
    If Not 表 Is Nothing Then 番 = 設定の行(表, フォーム名, 部品名)
    Set 欄 = 元フォームの欄(ブック, フォーム名, 部品名)
    If Not 欄 Is Nothing Then
        On Error Resume Next
        欄.Text = 文
        設定を書く = (Err.Number = 0)
        On Error GoTo 0
        If 番 = 0 Then Exit Function
    ElseIf 番 = 0 And Len(設定の誤り) > 0 Then
        Exit Function
    End If
    If 表 Is Nothing Then Set 表 = 設定の表(ブック, True)
    If 表 Is Nothing Then 設定の誤り = "シート「" & TB_設定シート & "」を作れません": Exit Function
    前の出来事 = Application.EnableEvents
    On Error GoTo 済み
    Application.EnableEvents = False
    If 番 = 0 Then
        番 = 表.Cells(表.Rows.Count, 1).End(-4162).Row + 1
        表.Cells(番, 1).Value = フォーム名
        表.Cells(番, 2).Value = 部品名
    End If
    If CStr(表.Cells(番, 3).Value) <> 中 Then 表.Cells(番, 3).Value = IIf(Left$(中, 1) = "'", "'", "") & 中
    設定の誤り = ""
    設定を書く = True
済み:
    If Err.Number <> 0 Then 設定の誤り = Err.Description
    Application.EnableEvents = 前の出来事
End Function

' そのブックに設定を置く所があればブックを返す（無関係なブックに置き場を作らないため）
Public Function 設定の置き場(ByVal ブック As Object, ByVal フォーム名 As String) As Object
    Dim 元 As Object
    If ブック Is Nothing Then Exit Function
    On Error Resume Next
    Set 元 = ブック.VBProject.VBComponents(フォーム名)
    On Error GoTo 0
    If Not 元 Is Nothing Then
        Set 設定の置き場 = ブック
    ElseIf ブック Is ThisWorkbook Then
        Set 設定の置き場 = ブック
    ElseIf Not 設定の表(ブック, False) Is Nothing Then
        Set 設定の置き場 = ブック
    End If
End Function

Private Function 元フォームの欄(ByVal ブック As Object, ByVal フォーム名 As String, ByVal 部品名 As String) As Object
    Dim 元 As Object, 図 As Object
    On Error Resume Next
    Set 元 = ブック.VBProject.VBComponents(フォーム名)
    If 元 Is Nothing Then Exit Function
    If 元.Type <> 3 Then Exit Function
    Set 図 = 元.Designer
    If 図 Is Nothing Then 設定の誤り = "「" & フォーム名 & "」が開いているため、設定を読み書きできません": Exit Function
    Set 元フォームの欄 = 図.Controls(部品名)
End Function

Private Function 設定の表(ByVal ブック As Object, ByVal 作る As Boolean) As Object
    Dim 新 As Object, 前ブック As Object, 前シート As Object, 前の出来事 As Boolean
    On Error Resume Next
    Set 設定の表 = ブック.Worksheets(TB_設定シート)
    On Error GoTo 0
    If Not 設定の表 Is Nothing Or Not 作る Then Exit Function
    前の出来事 = Application.EnableEvents
    On Error GoTo 済み
    Application.EnableEvents = False
    Set 前ブック = ActiveWorkbook
    Set 前シート = ブック.ActiveSheet
    Set 新 = ブック.Worksheets.Add(After:=ブック.Worksheets(ブック.Worksheets.Count))
    新.Name = TB_設定シート
    新.Range("A:C").NumberFormat = "@"
    新.Range("A1").Value = "フォーム"
    新.Range("B1").Value = "部品"
    新.Range("C1").Value = "値"
    前シート.Activate
    新.Visible = 2
    If Not 前ブック Is Nothing Then 前ブック.Activate
    Set 設定の表 = 新
済み:
    Application.EnableEvents = 前の出来事
End Function

Private Function 設定の行(ByVal 表 As Object, ByVal フォーム名 As String, ByVal 部品名 As String) As Long
    Dim 番 As Long
    For 番 = 2 To 表.Cells(表.Rows.Count, 1).End(-4162).Row
        If StrComp(CStr(表.Cells(番, 1).Value), フォーム名, vbTextCompare) = 0 Then
            If StrComp(CStr(表.Cells(番, 2).Value), 部品名, vbTextCompare) = 0 Then 設定の行 = 番: Exit Function
        End If
    Next 番
End Function

' ============================================================
'  変換したフォームの部品の手（どのフォームにも同じ所。フォームのモジュールには写しを持たせない）
'  「書く手」が返す文字は、動かす出来事の知らせ: "1部品"＝_Change と _Click ／ "0部品"＝_Change だけ（2 つならタブ区切り）。
'  フォームの側の TB_変わった がそれを受けて、元のイベントの手続きを動かす
' ============================================================
Public Function TB_辞書() As Object
    Dim 辞書 As Object
    Set 辞書 = CreateObject("Scripting.Dictionary"): 辞書.CompareMode = vbTextCompare
    Set TB_辞書 = 辞書
End Function

Public Sub TB_新しい状(ByRef 状 As TB_状型, Optional ByVal 元 As String = "", Optional ByVal 残す As String = "", Optional ByVal 余白 As Long = 0)
    Set 状.値 = TB_辞書(): Set 状.差分 = TB_辞書(): Set 状.性質 = TB_辞書(): Set 状.変えた = TB_辞書()
    状.元 = 元: 状.残す = 残す: 状.余白 = 余白
End Sub

' 画面から届いた今の値を写す
Public Sub TB_状態を写す(ByRef 状 As TB_状型, ByVal 状態 As Object)
    Dim 鍵 As Variant
    If 状態 Is Nothing Then Exit Sub
    For Each 鍵 In 状態.Keys
        状.値(CStr(鍵)) = CStr(状態(鍵))
    Next 鍵
End Sub

Public Sub TB_選びを写す(ByVal 状態 As Object, ByVal 名 As String, ByRef 選び As Long)
    If 状態 Is Nothing Then Exit Sub
    If 状態.Exists(名 & ".__idx") Then 選び = CLng(Val(状態(名 & ".__idx")))
End Sub

Public Function TB_補足(ByVal 補足 As Object, ByVal 鍵 As String) As String
    If 補足 Is Nothing Then Exit Function
    If 補足.Exists(鍵) Then TB_補足 = CStr(補足(鍵))
End Function

' 知らせから 1 つ取り出し、同じ部品の出来事に二重に入らない印を付ける。動かす物が無ければ False
Public Function TB_知らせを取る(ByRef 知らせ As String, ByRef 選択中 As String, ByRef 名 As String, ByRef 押しも As Boolean) As Boolean
    Dim 切れ目 As Long, 一つ As String
    Do While Len(知らせ) > 0
        切れ目 = InStr(1, 知らせ, vbTab, vbBinaryCompare)
        If 切れ目 = 0 Then 切れ目 = Len(知らせ) + 1
        一つ = Left$(知らせ, 切れ目 - 1): 知らせ = Mid$(知らせ, 切れ目 + 1)
        名 = LCase$(Mid$(一つ, 2))
        If InStr(1, 選択中, "|" & 名 & "|", vbBinaryCompare) = 0 Then
            選択中 = 選択中 & "|" & 名 & "|"
            押しも = (Left$(一つ, 1) = "1")
            TB_知らせを取る = True
            Exit Function
        End If
    Loop
End Function

' 開いているあいだに外から書いた分を、出来事を待たずに画面へ出す
Public Sub TB_差分を届ける(ByRef 状 As TB_状型, ByVal 窓口 As String)
    If 状.差分 Is Nothing Then Exit Sub
    If 状.差分.Count = 0 Then Exit Sub
    If 差分を送る(窓口, 状.差分) Then Set 状.差分 = TB_辞書()
End Sub

' Hide したフォームをもう一度開くとき、今の中身を画面へ出し直すための差分。返すのは、隠した後に書かれた分（TB_差分を重ねる で最後に重ねる）
Public Function TB_差分を作り直す(ByRef 状 As TB_状型, ByVal 窓口 As String) As Object
    Dim 鍵 As Variant, 点 As Double
    Set TB_差分を作り直す = 状.差分
    Set 状.差分 = TB_辞書()
    For Each 鍵 In 状.変えた.Keys: 状.差分(鍵) = 状.変えた(鍵): Next 鍵
    If 窓の位置を読む(窓口, False, 点) Then 状.差分("__left") = CStr(点)
    If 窓の位置を読む(窓口, True, 点) Then 状.差分("__top") = CStr(点)
    For Each 鍵 In 状.値.Keys: 状.差分(鍵) = 状.値(鍵): Next 鍵
End Function

Public Sub TB_一覧を出し直す(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByVal 選び As Long, ByVal 箱か As Boolean)
    状.差分(名 & ".__list") = 並び
    If 選び < 0 And Not 箱か Then Exit Sub      ' コンボは、選んでいなければ打った字のほうを出す
    状.差分(名 & ".__idx") = CStr(選び)
    If 状.差分.Exists(名) Then 状.差分.Remove 名
End Sub

Public Sub TB_差分を重ねる(ByRef 状 As TB_状型, ByVal 後 As Object)
    Dim 鍵 As Variant
    For Each 鍵 In 後.Keys: 状.差分(鍵) = 後(鍵): Next 鍵
End Sub

' ---- 値 ----
Public Function TB_文字(ByRef 状 As TB_状型, ByVal 名 As String) As String
    If 状.値.Exists(名) Then TB_文字 = CStr(状.値(名))
End Function

Public Sub TB_値書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 値 As String)
    状.値(名) = 値
    If 状.差分.Exists(名 & ".__idx") Then 状.差分.Remove 名 & ".__idx"
    状.差分(名) = 値
    If InStr(1, 状.残す, "|" & LCase$(名) & "|", vbBinaryCompare) > 0 Then 設定を書く ThisWorkbook, 状.元, 名, 値
End Sub

' ブックに残してある設定を読み、画面にも出す（画面の初めの値で上書きされないように差分へも入れる）
Public Sub TB_保存値復元(ByRef 状 As TB_状型, ByVal 名 As String)
    Dim 保存値 As String
    If Not 設定を読む(ThisWorkbook, 状.元, 名, 保存値) Then Exit Sub
    状.値(名) = 保存値
    状.差分(名) = 保存値
End Sub

Public Function TB_欄書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 値 As String) As String
    Dim 旧 As String
    旧 = TB_文字(状, 名)
    TB_値書く 状, 名, 値
    If 旧 <> 値 Then TB_欄書く = "1" & 名
End Function

Public Function TB_動的値書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 値 As Variant) As String
    If VarType(値) = vbBoolean Then
        TB_動的値書く = TB_欄書く(状, 名, IIf(CBool(値), "1", "0"))
    ElseIf IsNull(値) Or IsEmpty(値) Then
        TB_動的値書く = TB_欄書く(状, 名, "")
    Else
        TB_動的値書く = TB_欄書く(状, 名, CStr(値))
    End If
End Function

Public Function TB_択一書く(ByRef 状 As TB_状型, ByVal 群 As String, ByVal 名 As String, ByVal 入れるか As Boolean) As String
    Dim 旧 As String, 先 As String
    旧 = TB_文字(状, 群)
    If 入れるか = (旧 = 名) Then Exit Function
    TB_値書く 状, 群, IIf(入れるか, 名, "")
    If Len(旧) > 0 And 旧 <> 名 Then 先 = "0" & 旧 & vbTab
    TB_択一書く = 先 & "1" & 名
End Function

' 一覧の Clear で、選んでいた字も消える
Public Function TB_欄を空に(ByRef 状 As TB_状型, ByVal 名 As String) As String
    If 状.差分.Exists(名) Then 状.差分.Remove 名
    If Len(TB_文字(状, 名)) = 0 Then Exit Function
    状.値(名) = ""
    TB_欄を空に = "0" & 名
End Function

' ---- 一覧（ListBox・ComboBox）。並び・選び はフォームの側の変数をそのまま受ける ----
Public Function TB_一覧を空に(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long) As String
    並び = Array(): 選び = -1
    状.差分(名 & ".__list") = Array()
    状.差分(名 & ".__idx") = "-1"
    TB_一覧を空に = TB_欄を空に(状, 名)
End Function

Public Function TB_選択設定(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 新位置 As Long) As String
    Dim 旧位置 As Long, 旧 As String
    旧位置 = 選び: 旧 = TB_文字(状, 名)
    選び = 新位置
    If 状.差分.Exists(名) Then 状.差分.Remove 名
    状.差分(名 & ".__idx") = CStr(新位置)
    If 新位置 >= 0 Then 状.値(名) = TB_列を読む(並び, 新位置, 0) Else 状.値(名) = ""
    If 旧位置 = 新位置 And 旧 = TB_文字(状, 名) Then Exit Function
    TB_選択設定 = IIf(新位置 >= 0, "1", "0") & 名
End Function

Public Function TB_欄選ぶ(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 値 As String) As String
    Dim 旧 As String, 旧位置 As Long
    旧 = TB_文字(状, 名): 旧位置 = 選び
    TB_値書く 状, 名, 値
    選び = TB_位置(並び, 値)
    If 旧 <> 値 Or 旧位置 <> 選び Then TB_欄選ぶ = IIf(選び >= 0, "1", "0") & 名
End Function

Public Function TB_行を外す(ByRef 状 As TB_状型, ByVal 名 As String, ByRef 並び As Variant, ByRef 選び As Long, ByVal 位置 As Long) As String
    If 位置 < 0 Or 位置 >= TB_件数(並び) Then Exit Function
    並び = TB_外す(並び, 位置)
    If 位置 = 選び Then
        選び = -1
    ElseIf 位置 < 選び Then
        選び = 選び - 1
    End If
    状.差分(名 & ".__list") = 並び
    状.差分(名 & ".__idx") = CStr(選び)
    If 選び < 0 Then TB_行を外す = TB_欄を空に(状, 名)
End Function

Public Function TB_一覧へ書く(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 箱か As Boolean, ByRef 並び As Variant, ByRef 選び As Long, ByVal 性質 As String, ByVal 値 As Variant, ByVal 行 As Long, ByVal 列 As Long) As String
    Select Case LCase$(性質)
        Case "additem": 並び = TB_足す(並び, 値, 行): 状.差分(名 & ".__list") = 並び
        Case "removeitem": TB_一覧へ書く = TB_行を外す(状, 名, 並び, 選び, CLng(値))
        Case "clear": TB_一覧へ書く = TB_一覧を空に(状, 名, 並び, 選び)
        Case "list"
            If 行 < 0 Then 並び = TB_配列化(値) Else TB_列を置く 並び, 行, 列, 値
            状.差分(名 & ".__list") = 並び
        Case "listindex": TB_一覧へ書く = TB_選択設定(状, 名, 並び, 選び, CLng(値))
        Case "selected": If CBool(値) Then TB_一覧へ書く = TB_選択設定(状, 名, 並び, 選び, 行)
        Case Else
            If 箱か Then
                TB_一覧へ書く = TB_選択設定(状, 名, 並び, 選び, TB_位置(並び, CStr(値)))
            Else
                TB_一覧へ書く = TB_欄選ぶ(状, 名, 並び, 選び, CStr(値))
            End If
    End Select
End Function

Public Function TB_一覧から読む(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 箱か As Boolean, ByRef 並び As Variant, ByVal 選び As Long, ByVal 性質 As String, ByVal 行 As Long, ByVal 列 As Long) As Variant
    Select Case LCase$(性質)
        Case "listcount": TB_一覧から読む = TB_件数(並び)
        Case "listindex": TB_一覧から読む = 選び
        Case "list": If 行 < 0 Then TB_一覧から読む = 並び Else TB_一覧から読む = TB_列を読む(並び, 行, 列)
        Case "selected": TB_一覧から読む = (選び = 行)
        Case Else: If 箱か Then TB_一覧から読む = TB_列を読む(並び, 選び, 0) Else TB_一覧から読む = TB_文字(状, 名)
    End Select
End Function

Public Function TB_件数(ByRef 並び As Variant) As Long
    On Error GoTo 空
    If IsArray(並び) Then TB_件数 = UBound(並び) - LBound(並び) + 1
空:
End Function

Public Function TB_配列化(ByVal 元 As Variant) As Variant
    Dim 出() As Variant, r As Long, c As Long, r1 As Long, r2 As Long, c1 As Long, c2 As Long, 行文 As String
    On Error GoTo 単一
    If Not IsArray(元) Then TB_配列化 = Array(CStr(元)): Exit Function
    c1 = LBound(元, 2): c2 = UBound(元, 2)
    r1 = LBound(元, 1): r2 = UBound(元, 1)
    ReDim 出(0 To r2 - r1)
    For r = r1 To r2
        行文 = CStr(元(r, c1) & "")
        For c = c1 + 1 To c2: 行文 = 行文 & vbTab & CStr(元(r, c) & ""): Next c
        出(r - r1) = 行文
    Next r
    TB_配列化 = 出
    Exit Function
単一:
    On Error GoTo 空へ
    r1 = LBound(元): r2 = UBound(元)
    If r2 < r1 Then TB_配列化 = Array(): Exit Function
    ReDim 出(0 To r2 - r1)
    For r = r1 To r2: 出(r - r1) = CStr(元(r) & ""): Next r
    TB_配列化 = 出
    Exit Function
空へ:
    TB_配列化 = Array()
End Function

Public Function TB_足す(ByRef 並び As Variant, ByVal 値 As Variant, Optional ByVal 挿入位置 As Long = -1) As Variant
    Dim 数 As Long, 出() As Variant, 添 As Long, 先 As Long
    数 = TB_件数(並び)
    ReDim 出(0 To 数)
    If 挿入位置 >= 0 And 挿入位置 < 数 Then
        For 添 = 0 To 数 - 1
            If 添 = 挿入位置 Then 出(先) = CStr(値): 先 = 先 + 1
            出(先) = 並び(添): 先 = 先 + 1
        Next 添
    Else
        For 添 = 0 To 数 - 1: 出(添) = 並び(添): Next 添
        出(数) = CStr(値)
    End If
    TB_足す = 出
End Function

Public Function TB_外す(ByRef 並び As Variant, ByVal 位置 As Long) As Variant
    Dim 数 As Long, 出() As Variant, 添 As Long, 先 As Long
    数 = TB_件数(並び)
    If 位置 < 0 Or 位置 >= 数 Then TB_外す = 並び: Exit Function
    If 数 <= 1 Then TB_外す = Array(): Exit Function
    ReDim 出(0 To 数 - 2)
    For 添 = 0 To 数 - 1
        If 添 <> 位置 Then 出(先) = 並び(添): 先 = 先 + 1
    Next 添
    TB_外す = 出
End Function

Public Sub TB_列を置く(ByRef 並び As Variant, ByVal 行 As Long, ByVal 列 As Long, ByVal 値 As Variant)
    Dim 部() As String
    If 行 < 0 Or 行 >= TB_件数(並び) Or 列 < 0 Then Exit Sub
    部 = Split(CStr(並び(行)), vbTab)
    If UBound(部) < 列 Then ReDim Preserve 部(0 To 列)
    部(列) = CStr(値)
    並び(行) = Join(部, vbTab)
End Sub

Public Function TB_列を読む(ByRef 並び As Variant, ByVal 行 As Long, ByVal 列 As Long) As String
    Dim 部() As String
    If 行 < 0 Or 行 >= TB_件数(並び) Or 列 < 0 Then Exit Function
    部 = Split(CStr(並び(行)), vbTab)
    If 列 <= UBound(部) Then TB_列を読む = 部(列)
End Function

Public Function TB_位置(ByRef 並び As Variant, ByVal 探す As String) As Long
    Dim 添 As Long
    TB_位置 = -1
    For 添 = 0 To TB_件数(並び) - 1
        If TB_列を読む(並び, 添, 0) = 探す Then TB_位置 = 添: Exit Function
    Next 添
End Function

' ---- 頁（MultiPage・TabStrip） ----
Public Function TB_頁番号(ByRef 頁名 As Variant, ByVal 鍵 As Variant) As Long
    Dim 添 As Long
    If VarType(鍵) <> vbString Then TB_頁番号 = CLng(鍵): Exit Function
    For 添 = 0 To TB_件数(頁名) - 1
        If StrComp(CStr(頁名(添)), CStr(鍵), vbTextCompare) = 0 Then TB_頁番号 = 添: Exit Function
    Next 添
    If IsNumeric(鍵) Then TB_頁番号 = CLng(鍵)
End Function

Public Function TB_頁名読む(ByRef 頁名 As Variant, ByVal 鍵 As Variant) As String
    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)
    If 番 >= 0 And 番 < TB_件数(頁名) Then TB_頁名読む = CStr(頁名(番))
End Function

Public Function TB_頁題読む(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 鍵 As Variant) As String
    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)
    If 番 >= 0 And 番 < TB_件数(頁題) Then TB_頁題読む = CStr(頁題(番))
End Function

Public Sub TB_頁題書く(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 鍵 As Variant, ByVal 新題 As String)
    Dim 番 As Long: 番 = TB_頁番号(頁名, 鍵)
    If 番 >= 0 And 番 < TB_件数(頁題) Then 頁題(番) = 新題
End Sub

Public Sub TB_頁を足す(ByRef 頁名 As Variant, ByRef 頁題 As Variant, ByVal 名 As String, ByVal 題 As String)
    頁名 = TB_足す(頁名, 名)
    頁題 = TB_足す(頁題, 題)
End Sub

' ---- 性質（色・大きさ・使える使えない・題・窓の位置） ----
Public Function TB_性質読む(ByRef 状 As TB_状型, ByVal 鍵 As String) As String
    If 状.性質.Exists(鍵) Then TB_性質読む = CStr(状.性質(鍵))
End Function

Public Sub TB_性質書く(ByRef 状 As TB_状型, ByVal 鍵 As String, ByVal 値 As String)
    状.性質(鍵) = 値
    状.差分(鍵) = 値
    状.変えた(鍵) = 値
End Sub

Public Sub TB_窓幅設定(ByRef 状 As TB_状型, ByVal 外幅pt As Double, ByVal 枠差pt As Double)
    Dim 内pt As Double
    内pt = 外幅pt - 枠差pt: If 内pt < 60# Then 内pt = 60#
    状.性質("_form.Width") = CStr(外幅pt)
    状.性質("_form.InsideWidth") = CStr(内pt)
    状.差分("__resize_w") = CStr(CLng(内pt * 4# / 3#) + 状.余白)
    状.変えた("__resize_w") = 状.差分("__resize_w")
End Sub

Public Sub TB_窓高設定(ByRef 状 As TB_状型, ByVal 外高pt As Double, ByVal 枠差pt As Double)
    Dim 内pt As Double
    内pt = 外高pt - 枠差pt: If 内pt < 40# Then 内pt = 40#
    状.性質("_form.Height") = CStr(外高pt)
    状.性質("_form.InsideHeight") = CStr(内pt)
    状.差分("__resize_h") = CStr(CLng(内pt * 4# / 3#) + 状.余白)
    状.変えた("__resize_h") = 状.差分("__resize_h")
End Sub

' フォームの Left / Top（ポイント）。書けばそこに出し、読めば窓が今ある所を答える
Public Sub TB_位置書く(ByRef 状 As TB_状型, ByVal 辺 As String, ByVal 点 As Double)
    辺 = LCase$(辺)
    状.性質("_form." & 辺) = CStr(点)
    状.差分("__" & 辺) = CStr(点)
    状.変えた("__" & 辺) = CStr(点)
End Sub

Public Function TB_位置読む(ByRef 状 As TB_状型, ByVal 窓口 As String, ByVal 辺 As String) As Double
    Dim 点 As Double
    辺 = LCase$(辺)
    点 = CDbl(Val(TB_性質読む(状, "_form." & 辺)))
    If Not 状.差分.Exists("__" & 辺) Then 窓の位置を読む 窓口, (辺 = "top"), 点
    TB_位置読む = 点
End Function

' 外（標準モジュール・別のフォーム）から「フォーム.部品.性質 = 値」と書かれた分。値そのもの（Value・List 等）なら False を返し、フォームの側が部品の種類で分ける
Public Function TB_性質を渡す(ByRef 状 As TB_状型, ByVal 名 As String, ByVal 性質 As String, ByVal 値 As Variant, ByVal 枠幅 As Double, ByVal 枠高 As Double) As Boolean
    TB_性質を渡す = True
    If Len(名) = 0 Then
        Select Case LCase$(性質)
            Case "caption": TB_性質書く 状, "__caption", CStr(値)
            Case "width": TB_窓幅設定 状, CDbl(値), 枠幅
            Case "insidewidth": TB_窓幅設定 状, CDbl(値) + 枠幅, 枠幅
            Case "height": TB_窓高設定 状, CDbl(値), 枠高
            Case "insideheight": TB_窓高設定 状, CDbl(値) + 枠高, 枠高
            Case "left", "top": TB_位置書く 状, 性質, CDbl(値)
        End Select
        Exit Function
    End If
    Select Case LCase$(性質)
        Case "setfocus": 状.差分("__focus") = 名
        Case "imemode": 状.差分("__ime") = TB_IME文字(CLng(値))
        Case "backcolor", "forecolor": TB_性質書く 状, 名 & "." & 性質, TB_色文字(CLng(値))
        Case "enabled", "visible", "locked", "font.bold", "font.italic": TB_性質書く 状, 名 & "." & 性質, IIf(CBool(値), "1", "0")
        Case "caption", "tag", "left", "top", "width", "height", "font.size", "font.name": TB_性質書く 状, 名 & "." & 性質, CStr(値)
        Case Else: TB_性質を渡す = False
    End Select
End Function

' 外から「フォーム.部品.性質」と読まれた分。値そのものなら False を返す
Public Function TB_性質を答える(ByRef 状 As TB_状型, ByVal 窓口 As String, ByVal 名 As String, ByVal 性質 As String, ByRef 答 As Variant) As Boolean
    TB_性質を答える = True
    If Len(名) = 0 Then
        Select Case LCase$(性質)
            Case "caption": 答 = TB_性質読む(状, "__caption")
            Case "left", "top": 答 = TB_位置読む(状, 窓口, 性質)
            Case Else: 答 = CDbl(Val(TB_性質読む(状, "_form." & 性質)))
        End Select
        Exit Function
    End If
    Select Case LCase$(性質)
        Case "enabled", "visible", "locked", "font.bold", "font.italic": 答 = (TB_性質読む(状, 名 & "." & 性質) = "1")
        Case "left", "top", "width", "height", "font.size": 答 = CDbl(Val(TB_性質読む(状, 名 & "." & 性質)))
        Case "caption", "tag", "backcolor", "forecolor", "font.name": 答 = TB_性質読む(状, 名 & "." & 性質)
        Case Else: TB_性質を答える = False
    End Select
End Function

Public Function TB_色文字(ByVal 色 As Long) As String
    Dim 赤 As Long, 緑 As Long, 青 As Long
    If 色 < 0 Then
        Select Case (色 And &HFF&)
            Case &H2: TB_色文字 = "#99b4d1"
            Case &H3: TB_色文字 = "#bfcddb"
            Case &H5, &HE, &H14: TB_色文字 = "#ffffff"
            Case &H8, &H7, &H12: TB_色文字 = "#000000"
            Case &HD: TB_色文字 = "#0078d4"
            Case &H10: TB_色文字 = "#a0a0a0"
            Case &H11: TB_色文字 = "#6d6d6d"
            Case &H16: TB_色文字 = "#e3e3e3"
            Case Else: TB_色文字 = "#f0f0f0"
        End Select
        Exit Function
    End If
    赤 = 色 And &HFF&
    緑 = (色 \ &H100&) And &HFF&
    青 = (色 \ &H10000) And &HFF&
    TB_色文字 = "#" & Right$("0" & Hex$(赤), 2) & Right$("0" & Hex$(緑), 2) & Right$("0" & Hex$(青), 2)
End Function

Public Function TB_IME文字(ByVal 値 As Long) As String
    Select Case 値
        Case 1: TB_IME文字 = "on"
        Case 2, 3, 8: TB_IME文字 = "off"
        Case 4: TB_IME文字 = "hiragana"
        Case 5: TB_IME文字 = "katakana"
        Case 6: TB_IME文字 = "katakanahalf"
        Case 7: TB_IME文字 = "alphafull"
    End Select
End Function
'''


def turbo_runtime_source():
    return _TURBO_RUNTIME_VBA.replace('\r\n', '\n').replace('\n', '\r\n')


def turbo_runtime_version(code):
    m = re.search(r'版:\s*([0-9]{4}-[0-9]{2}-[0-9]{2}[a-z]?)', code or '')
    return m.group(1) if m else ''
