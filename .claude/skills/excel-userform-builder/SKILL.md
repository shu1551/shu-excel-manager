---
name: excel-userform-builder
description: >
  Excel VBA UserForm の作成・修正・再構築を行うスキル。form_builder.py モジュールを使って
  Python から UserForm のコントロール配置と VBA コード注入を自動化する。
  ユーザーが「フォームを作って」「UserForm を追加して」「フォームを修正して」「ボタンを追加して」
  「Excel のフォーム」「倍率回転フォーム」「カレンダーフォーム」など、Excel UserForm に関する
  作成・修正・再構築の話をしたときに必ずこのスキルを使うこと。
  フォームのコントロール配置だけでなく、VBA イベントコードの作成も含む。
  HTML で作る入力フォーム（Edge の小さな窓・html-form-*）と、UserForm を HTML の窓に置き換える VBA ターボ（turbo-*・WebView2）もこのスキル。
---

# Excel UserForm Builder

Excel VBA の UserForm を Python (win32com) 経由で作成・修正するためのガイド。

## 前提条件

- 対象の .xlsm を Excel で開いて**アクティブ**にしておくこと（対象は常に**アクティブな開いているブック**。特定ブック名・パスに依存しない）
- ツール（`form_builder.py` / `vba_manager.py` / `form_inspect.py`）は作業中プロジェクトの `…\作業ファイル\project\python_scripts\` にある。**絶対パスを決め打ちしない** — 場所が不明なら Glob `**/form_builder.py` で特定し、そのディレクトリで実行する
- Python は `py` コマンドを使う（`python` ではない）

## まず最短ルートを選ぶ（重要）

UserForm の作業は2種類。混同すると遠回りになる。

### A. 既存フォームの「コードだけ」直す（イベント処理の修正・バグ取り）
**form_builder で作り直さない。** 差分の大きさで経路を選ぶ：

- **1〜数行の小修正**は `py vba_manager.py code-replace "旧" "新" --module <フォーム名> -y` が最短。
  **変更行だけ送る＝プロシージャ全文を再送しない**（所要時間の支配項はツールでなく全文の打ち直し）。
- プロシージャの新規追加や大改造（過半が変わる）だけ、下のプロシージャ単位置換を使う：

1. 把握： `py form_inspect.py <フォーム名> [proc ...]`
   → **1回のCOM接続**でコントロール配置＋VBAコード（全体 or 指定プロシージャ）をまとめて出す。
     export-module と get を別々に何度も叩く（毎回接続し直し＝遅い）のを避ける入口。
   → `py form_inspect.py --list` で開いているブックの全フォーム名。
2. 取得： `py vba_manager.py get <フォーム名>.<プロシージャ>` → `_last_proc.vba`(UTF-8) に保存
3. 修正版を **UTF-8 の .vba** に書く（**.bas は絶対に Edit/Write しない**）
4. 置換： `py vba_manager.py replace-procedure --code-file fix.vba --module <フォーム名> -y`
   - **ブック保存まで自動**。Attribute 行の無い普通のプロシージャは InsertLines＝**速い経路**。
   - 同名プロシージャが複数モジュールにある時だけ `--module` が必須。

### B. コントロールの配置・追加・全面再構築
レイアウトを変える／コントロールを足す／作り直すとき**だけ**、form_builder フロー（`references/build.md`）
（get_or_create → clear_controls → 再配置 → inject_vba）を使う。

### C. フォームを別のブックへ運ぶ・テキストで残す
`.frx` はバイナリで中身が読めず差分も取れない。**`form-to-vba` で「VBA だけで組み立て直す
作成マクロ」に変換する**と、テキスト1本になるので差分が読め、別ブックへは流し込むだけで移る。

```
py vba_manager.py form-to-vba <フォーム名>            # → _<フォーム名>_作成マクロ.vba（別名: フォーム書き出し）
py vba_manager.py form-to-vba --all --add shu002     # ブック内の全フォームを書き出して指定モジュールへ追加
py vba_manager.py form-to-vba <フォーム名> --verify   # 捨てブックで実際に組み立てて元と照合（元ブックには触らない）
py vba_manager.py form-to-vba <フォーム名> --name 新名 --sub 作成マクロ名
```

- 受け取る側には **VBOM（VBA プロジェクト オブジェクト モデルへのアクセス）の信頼設定**が要る。
- 自分自身のブックで作成マクロを実行しても現存フォームを壊さないよう、生成コードは同名フォームを
  いきなり消さず一度逃がしてから差し替える（削除直後の名前は Excel を閉じるまで VBE が握るため）。

### D. HTML のフォーム（Edge の小さな窓で入力を受け取る） UserForm を HTML の見た目に**置き換える**なら、下の E（VBA ターボ）を先に使う。D は表から入力の窓を作る・外の Edge で受け取るときの道。
UserForm の代わりに、HTML 1 枚を Edge の小さな窓（`--app`）で開き、決定した値を受け取る。
見た目は HTML と CSS で作れ、.frx も Designer も使わない。受け渡しはクリップボード
（`HTMLFORM:<目印>:OK|CANCEL|ERROR` の後に `名前<TAB>値` の行）。部品は対になっていて、
VBA の側がモジュール `HtmlForm`、HTML の側が `<script>` の部品。

```
py vba_manager.py html-form-from-table 日報!A1:E3 --png --test   # 表の見出しと中身から HTML と 1 行足すマクロを作り、写真を撮り、決定まで通す
py vba_manager.py html-form-module [form.html]                    # 部品 HtmlForm を入れる・新しくする（HTML を渡すと部品の script も）
py vba_manager.py html-form-shot form.html [名前=値 ...]           # 本物の窓と同じ中の大きさで写真に
py vba_manager.py html-form-test マクロ名 [名前=値 ...] [--ask 頼み ...] [--cancel] [--keep]   # 本物の窓で決定（かキャンセル）まで通し、変わったセルを返して元に戻す（キーの頼みは --ask "手続き名?__key=40"）
```

- 今ある UserForm を置き換える: `py vba_manager.py html-form-from-userform フォーム名 [--ask ボタン名 ...] [--png] [--test]`。
  フォームは開いているどのブックからでも読むだけで、HTML とマクロ（`HF_名前` の `名前をHTMLで開く`）は今のブックに置く。
  位置と大きさは元のまま（pt→px）、フレーム・マルチページは入れ子、元で見えない物は隠す。欄の name は元のコントロール名
  （`結果("txt名前")` が元の `Me.txt名前`）、オプションボタンは組の名前で選んだボタン名、押したボタンは `結果("押したボタン")`。
  Cancel か「閉じる・キャンセル」の字のボタンはキャンセル、`--ask` のボタンは開いたまま頼む、ほかは決定。初めの値は
  `HTMLフォームを辞書で開く(パス, 辞書)` に元の値で並べる。TabStrip・Image・スピン等と MouseDown などのイベントは写さず、返事に並べる（手で足す）。
- 元のコードの読み替え: UserForm_Initialize・各ボタンの _Click・キャンセルのボタンの _Click と、そこから呼ぶフォーム内の
  Sub/Function・宣言部の変数を、動く VBA に読み替えて生成モジュールの Private の手続きに写す（元の名前のまま。開くマクロ・応答の関数・
  閉じたときの Sub から呼ぶ）。欄の値は決定の形で `結果("名前")`、初めの値で `値("名前")`、開いたまま頼む形で `HF_今("名前")`
  （同じ頼みの中で書いた値があればそれを読む＝元のフォームと同じ）、欄に書くのは `答え("名前")`（初めは `値`）。読み替えの範囲:
  - 欄を読む `txt名前.Value`・`.Text`・`Me.txt名前`・裸の名前・`フォーム名.txt名前` → `CStr(値("txt名前"))`。チェックは `(値("chk") = "1")`、
    オプションボタンは `(値("組") = "opt名前")`。欄に書く `txt名前.Value = 式` → `答え("txt名前") = 式`（チェックは `IIf(式, "1", "0")`）。
  - `MsgBox 文, vbExclamation/vbCritical` → `答え("__error") = 文`、ほかの知らせ → `答え("__message")`。戻り値を使う MsgBox（vbYesNo 等）は残す。
    決定の後・キャンセルの後（窓がもう無い）の MsgBox はそのまま。
  - `ctl.SetFocus` → `答え("__focus") = "ctl"`、`Unload Me`・`Me.Hide` → `答え("__close") = "1"`（決定・キャンセルの後なら要らないのでコメント）。
  - ListBox・ComboBox の一覧は `名前_並び`（0 始まりの配列）と `名前_選び`（ListIndex）をモジュールに持つ: `.AddItem`・`.RemoveItem`・`.Clear`・
    `.List(i)`・`.ListCount`・`.ListIndex`・`.Selected(i) = True` を読み替え、応答のたびに `名前_list` と選んでいる値を答えに入れる。
    列のある一覧（ColumnCount 2 以上か、コードに `.List(行, 列)` がある）は 1 行を「列を Tab でつないだ字」で持ち、`.List(行, 列)` は
    `HF_列(名前_並び(行), 列)`、`.List(行, 列) = 値` は `HF_列を置く`。窓では値が 1 列目、見せる字は列を並べたもの。
  - 欄の性質 `.Caption`・`.Enabled`・`.Visible`・`.Locked`・`.BackColor`・`.ForeColor`・`.Font.Bold`・`.Font.Italic`・`.Font.Size`（pt）・
    `.Font.Name` に書く → `答え("名前.Caption") = …` 等（真偽は "1"/"0"、色は Excel の色の数。システムの色は元に戻す）。HTML の物は
    `data-ctl="名前"` で当たる。`.Caption`・`.Tag`・`.Enabled`・`.Visible`・`.Locked` を読む所は `HF_性質("名前.Caption")`（この窓で書いた物、
    無ければ開くときに入れた元のフォームの値）。`.Tag = 式` は窓に渡さず性質の控え（`HF_性質札`）にだけ置く。読む所が無いフォームでは控えを作らない。
  - 名前を式で決めるコントロールも読み替える: `Me.Controls("btn" & i).Caption = …` → `答え("btn" & i & ".Caption")`、
    `Set ctl = Me.Controls(式)`・`Set ctl = txt名前` は名前の文字列を入れる（`Dim ctl As MSForms.Control` 等は String に）、
    `For Each ctl In Me.Controls` の ctl は名前のまま回す、`ctl.SetFocus` は `答え("__focus") = ctl`。
  - `With txt名前`・`With Me.Controls(式)`・`With 変数`・`With Me`・その `.Font` は中の `.性質` を名前に開いて読み替え、
    「' （元: With …）」と End With をコメントで残す。相手がコントロールでない With（`With Sheets(…)` 等）はそのまま、中の式だけ読み替える。
  - 「文: If … Then 文」の 1 行 If は If の前で分けて読み替える。CommandButton の `_DblClick` も写す（`data-on="dblclick:…"`）。
  - イベント名の大文字小文字（`BTNB_click`）はコントロール名とイベント名に合わせてから当てる。
  - 元のフォームが 値・答え・結果・頼み・頼みの値 を自分で宣言していれば `値_元` 等に名前を変えて写し、返事に「名前を変えた」と出す。
  - 元に Option Explicit が無いフォームは、生成モジュールにも付けない（宣言していない変数をそのまま使えるように）。
  - 読み替えなかった続きの行（` _`）は元の改行のまま写し、読み替えた 1 行が 900 字を超えたら ` & _` で分ける（VBA の 1 行 1023 字の壁）。
  - MultiPage の `.Value`（今のページ）は読み書きとも `値("名前")`（0 始まり）。タブを押すと値が替わり、答えで入れるとそのページが出る。
  - `.SelStart`・`.SelLength`（全選択など）→ `答え("__sel") = "欄"`・`__selstart`・`__sellength`（開いたときは `値(...)`）。
  - IMEMode（デザイナーの設定と、コードで入れる行）→ `値("__ime")`／`答え("__ime")` = on・off・hiragana・katakana・katakanahalf・alphafull。
    窓の中では切り替えられないので、窓が開いたとき（0.3・1・2 秒）と頼みの答えのたびに Excel が窓の IME を合わせる（欄ごとでなく窓ごと）。
  - キーのイベント（`_KeyDown`・`_KeyUp`・`_KeyPress`）は、元のコードが扱うキー（vbKey の定数・Case・If の数）だけを開いたまま頼む形で写し、
    欄に `data-keys="keydown:手続き名:13,38,40:stop"` を付ける。`KeyCode = 0` があればふだんの働きを止める（stop）。KeyCode・Shift は
    `値("__key")`・`値("__shift")` で渡す。扱うキーが決まらない（どのキーでも動く）ものは移さず返事に並べる。日本語の変換中は送らない。
  - ホイール・IMEMode だけの MouseMove 等は「要らないイベント」として返事に分ける（HTML の窓ではそのまま効く）。
  - 行ラベル（`On Error GoTo ErrHandler` の飛び先 `ErrHandler:`）はそのまま残す。
  - キャンセルのボタンの中身は、窓が閉じて `結果` が Nothing のときに呼ぶ。
  - 欄のイベント（`_Change`・ボタン以外の `_Click`・`_AfterUpdate`・`_BeforeUpdate`・`_DblClick`・`_Exit`）は開いたまま頼む形で写し、
    HTML の欄に `data-on="change:手続き名 blur:手続き名"` を付ける（頼みの名は元の手続きの名前）。Change は打つたびでなく値が決まったとき
    （change）、Exit は欄を離れたとき（blur）。`Cancel`（MSForms.ReturnBoolean）は Boolean で受け、Exit・BeforeUpdate で True なら
    `__focus` で欄に留める。答えで欄に入れた値ではイベントは起きない。頼んでいる間の次の頼み・決定・キャンセルは、済んでから送る
    （同じ頼みの重ね押しは 1 回）。
  - `UserForm_Activate` は Initialize の後に呼ぶ。開いたときの `ctl.SetFocus` は `値("__focus") = "ctl"`（窓が開いたときその欄に入る）。
  - `UserForm_QueryClose`・`UserForm_Terminate` は窓が閉じた後に呼ぶ（欄は読める・欄に書く行は `' [移せない]`）。CloseMode はキャンセル・×
    なら vbFormControlMenu、`__close`（元の Unload Me）や決定なら vbFormCode。Cancel で閉じるのを止めるのは効かない。
  - 読み替えられない行（上に無い欄の性質、Me そのもの、`Me.Controls.Add`）は `' [移せない]` で元の行を
    残し、返事に行と理由を並べる。囲みの行（If・For・With 等）が読み替えられない・コントロールと同じ名前の変数がある、
    のときは手続きごと今までどおりコメントで移す場所に添える。
  - 元のブックにだけあるモジュール・フォームを `名前.` で呼ぶ行と、そこの Public なマクロを字で呼ぶ行（`Application.OnTime`・`Run`・`OnKey` の
    `"'!名前"`）は、取り込む前に `' [通らない]` に落とし、「元のブックにだけある…」として返事に並べる（Option Explicit の無いモジュールでは
    コンパイルが通って開くときに 424 や「マクロを実行できません」で止まるため）。`With 名前`・`Unload 名前`・`Load 名前` の形も同じ。
  - `--with-modules`: 写した手続きが使う元のブックの標準・クラスモジュール（`コンボ道具` 等）も一緒に写す。使う名前（Public の手続き・変数・
    定数・Enum・Type・Declare）を宣言の効く範囲で見て、写すモジュールからさらにたどる（フォームはたどらず写さない）。元のブックは書き出す
    だけで、写しの頭に「' html-form-from-userform がフォームの続きとして … から写した」の 1 行を置く。写しの中で写さないフォームなどを呼ぶ行は
    `' [通らない]` に落とし、ショートカットの属性は外す（キーの持ち主は元のブックのまま）。元にあって写し先に無い参照設定は足す。
    フォームの宣言部の `Public`/`Global` は写すとき `Private` にする（別のフォームから写したモジュールとぶつからない）。付けないときは
    返事に「→ --with-modules で一緒に写せば通る（要る物 N 個: …）」と出す。写した ThisWorkbook は今のブックになる。
  - 取り込んだ後に全体コンパイルし、写した手続きの中で通らない行（ほかのモジュールの変数など）は `' [通らない]` でコメントに落として
    入れ直す。囲みの頭（If … Then・For・Do・While・Select Case・With。` _` で分けた条件の途中の行でも）ならその囲みだけ、囲みの途中
    （Else・Next 等）なら手続きの中身ごと、手続きの頭の行（引数の型）なら手続きごと。先に作ったほかの生成モジュールで落ちても同じように直す。
    入ったかは行の数で確かめる（ブックが保存できないときなどに、取り込みが黙って空振りしたのを「入った」と数えない）。返事に行と理由を並べる。
  - 写さない物: `Me.Caption`（窓の題は Excel が窓を探す目印）・`.Top`・`.Height` などの位置と大きさ・`ListWidth`・`IntegralHeight`・
    `PasswordChar`・`CurLine`・`LineCount`・MultiPage の `.Pages`・TabStrip・コントロールを引数で受け取る手続き。どれも `' [移せない]` で残し返事に並べる。
- 常駐（モードレス）: `--resident` を付けると、閉じる以外のボタンは全部「開いたまま頼む」になり、マクロは
  `HTMLフォームを常駐で開く(パス, 辞書, "'ブック'!モジュール.名前を閉じた")` で窓を開いてすぐ戻る（窓を開いたまま Excel も使える）。
  見張りは Excel が手すきのとき 0.25 秒ごとにクリップボードの番号だけを見る（Application.OnTime・外と通信しない・窓が無くなれば止まる）。
  閉じたら `名前を閉じた(結果)`（閉じる・× は Nothing）。全部閉じて止めるのは `HTMLフォームの常駐を止める`。窓は題と Edge の窓の種類
  （Chrome_WidgetWin_1）で探す（同じ題の UserForm を取り違えない）。
- 開いたまま Excel に頼む（引く・登録して続ける）: HTML に `<button type="button" data-ask="頼み">`（`data-check` で送る前に入力を確かめる）、
  VBA は `HTMLフォームを開く` に `"__応答", "'ブック'!モジュール.関数"` を足し、`Public Function 名前(ByVal 頼み As String, ByVal 値 As Object) As Object`
  で答えの Dictionary を返す（名前→値で欄に入る・`名前_list` で選択肢・`__message` 知らせ・`__error` 困ったこと・`__clear="1"` 空に・`__focus`・`__close="1"` で窓を閉じて今の値を決定として返す＝元の Unload Me / Me.Hide）。
- 変換は元の Default のボタンに `data-default`（入力欄で Enter を押すとそれを押す）、Accelerator に `accesskey`（Alt+字）を付ける。
  複数行の TextBox の初めの値は 1 行ずつ `& vbCrLf &` で足す。部品の script を新しい版にするのは `html-form-module <HTML のファイル>`。
- html-form-test の値の受け渡しは %TEMP%\htmlform_test のファイル（レジストリだと、py から起こした Python の書き込みが Excel から見えないことがある）。
  頼みは押したときクリップボードで届き、答えは HTML と同じフォルダの `_htmlform_<目印>.js` を画面が読みに行く（押した後の 15 秒だけ）。
  from-table の画面には「登録して続ける」が付く。試しは `--ask 登録` の順に押してから決定（キャンセル）し、答えを並べて返す。

- html-form-from-table の表の見方: 番地は「シート!番地」でよく、1 セルならその周りの表。表題・注の行は飛ばして見出しを決め、
  合計の行（合計・小計の字か、真上までを縦に足す式）の手前までが表。マクロは用意した空の行（式だけの行も）の先頭に書き、
  尽きたら合計の上に差し込む（合計の式の範囲が広がる）。テーブルは空いた行を使い、無ければ 1 行足す。
- 欄の決め方: 1 行目のデータの表示形式で日付・日時・時刻・割合（% で入れて 100 で割る）・数。入力規則のリストは選択肢、
  同じ値が繰り返す文字の列だけ候補。No・番号・連番の列は画面に出さず上の最大＋1。欄が 9 つ以上なら 2 列。
- VBA からは `Set 結果 = HTMLフォームを開く(パス, "名前", 値, "名前_list", 範囲か配列, ...)`。決定なら Dictionary、
  キャンセル・窓を閉じた・時間切れなら Nothing で、理由は `HTMLフォームの結末` に入る。書くのは `HTMLフォームの値を書く`。
- 選択肢は `名前_list` で渡す（範囲・配列・`入力規則の選択肢(セル)`）。
- `<title>` が窓の題。Excel はこの題で窓を見張るので、フォームごとに違う題にする。窓の中の大きさは `<body>` の `data-width` / `data-height`（枠の厚みは決め打ちせず、開いた窓で測って足す）。UserForm から作るときは元の下の余りを左の余白と同じまで詰め、知らせの帯は窓の下に重ねて出す（高さを取らない）。ToggleButton はボタンの見た目、MultiPage の Style が fmTabStyleNone ならタブを出さない。
- 部品の中の名前は日本語にする。英語の `path` などを宣言すると、VBA がブック全体の `.Path` を `.path` に書き換える（2026-12-18 実機）。
- 押していない画面には、Edge がクリップボードへ書かせない。だから html-form-test は Edge を別の置き場で開き、
  CDP の口から Ctrl+Enter を送る（人がキーで決定するのと同じ通り道。窓が手前に無くても届く）。

### E. UserForm を HTML の窓に置き換える（VBA ターボ・WebView2）
UserForm を、Excel の中で開く HTML の窓に変換する。ランタイムの標準モジュール `TurboWV2`（64 ビットの VBA だけ・外部 DLL なし・
参照設定なし・クリップボード不使用）を道具がブックに入れる。64 ビット版の Excel と WebView2 ランタイム（Windows 11 には入っている）が要る。

```
py vba_manager.py turbo-estimate <フォーム名>                         # 変換の見積もり（何も書かずに、通らない行・理由・直し方を 1 枚で返す）
py vba_manager.py turbo-from-userform <フォーム名> --embed            # 変換して全体コンパイルまで（画面もモジュールの中に持つ）
py vba_manager.py turbo-book [元のブック] --theme blue                 # ブック 1 冊のフォームを、写しの上で全部まとめて変換（呼び出し元・コンパイル・全部の窓の写真まで）
py vba_manager.py turbo-merge [変換済みのブック] --join まとめ先=元,元   # 標準モジュールを減らす（窓の TB_… を 1 本に・元の UserForm を外す・--join で人のマクロも）
py vba_manager.py turbo-from-userform <フォーム名> --embed --theme blue --png
py vba_manager.py turbo-shot <フォーム名>                             # 本物の窓を写真に・はみ出しを検査
py vba_manager.py turbo-test <フォーム名> --set 欄=値 --click ボタン名   # 本物の窓で操作（--rclick 欄・--key 欄:キー・--child 開くボタン）
py vba_manager.py turbo-try 台本.json   # 閉じているブックを別の Excel で開き、窓をマウス・キー・投げ込みで動かして確かめる（使う人の Excel に触らない。引数なしで台本の書き方。playwright の台本を手で書かない）
py vba_manager.py turbo-check <フォーム名>                            # 変換 → コンパイル → 写真 → 実機の動きを一度に
py vba_manager.py turbo-palette <フォーム名>                          # 配色を並べた 1 枚の比較
py vba_manager.py turbo-module                                        # TurboWV2 だけを入れる・新しくする
py vba_manager.py turbo-from-table 受注!A3 --embed                    # 表から、検索・追加・修正ができる HTML フォームを作る（引数なしなら選んでいるセルの表）
py vba_manager.py turbo-analyze 売上表 --button                      # 表から、触れる分析画面（グラフと明細が連動・直した数がシートに入る）を作る
py vba_manager.py turbo-calendar 予定 --button                     # 予定の表から、つかんで動かせるカレンダー（動かすとシートの日付が変わる）を作る
py vba_manager.py turbo-shift "1月勤務表" --button                  # 今ある勤務表（日付が横・名前が縦）を画面で組む。新しく作るなら turbo-shift --people 佐藤,鈴木,高橋 --month 2027-1 --button
py vba_manager.py turbo-build --sample 設計図.json                    # UserForm なしで作るときの設計図の見本 → turbo-build 設計図.json
```

- できる物: 標準モジュール `TB_フォーム名`。開くマクロは `TB_フォーム名.フォーム名をターボで開く`。**元の UserForm は残る**。
  同じブックの標準・クラス・シートのモジュールで `フォーム名.Show`・`フォーム名.部品.Value = …` などと呼んでいる所は、窓の手に書き換える
  （変わる行だけ差し替える＝ショートカットキーは残る。前の中身は控えに取り、コンパイルが通らなければ戻す。書き換えないなら `--keep-callers`。`turbo-check`・`turbo-palette` は書き換えない）。
  返事の「手で直す所」だけは自分で直す。
- **「変換できる？」「どこを直せばいい？」と聞かれたら、変換せずに `turbo-estimate`**。変換と同じ道を通るので、通らない行は本当に変換したときの知らせと同じ。
- **フォームが 2 枚以上あるブックは `turbo-book` 1 手**。1 枚ずつ `turbo-from-userform` を撃つと、途中で人が別のブックを前に出した所で相手が入れ替わる。
  元のブックと人の Excel には何も書かず、`元の名前_ターボ` を作る（`--out`・作り直しは `--overwrite`）。返事の「手で直す所」が無ければ、写真を見て終わり。
- **標準モジュールは増やさない**。`turbo-book` は窓を `TB_フォーム` 1 本にまとめ、元の UserForm を外した写しを作る（残すなら `--keep-modules`）。前に 1 枚ずつ変換したブックは `turbo-merge`。
  同じ名前の手続きは `CommandButton1_Click_メニューForm` のように後ろにフォーム名が付く。中を直すときもこの名前で探す。
  人のマクロは `--join` に書いた物だけまとまる。マクロの名前と並び・ショートカット・ボタンは変わらない。`Option Base` が違って下限の無い配列があるときなどは、訳を言って止まる。
- 次の物は変換が受け持つ（手で直さない）: `IMEStatus` を見て `SendKeys "{kanji}"` → その欄の日本語入力／`SendKeys "{HOME}"`・`"{END}"`・`"^a"` → 欄の中の印の位置／
  フォームの `Tag`（外からの読み書きも）／マウスが乗ったら `SetFocus` するだけの欄／マクロの一覧を作る手続きに `TurboWV2`・`TB_…` を並べない。
- **打った字でシートを絞る（AutoFilter）だけの窓**は、検索の窓の形になる: 出したままシートを触れる・開いたときのシートだけを絞る・
  閉じるボタンしか無ければ「検 索 (K)」（絞って閉じる）と「※　入力確定で検索」を足す。
  返事＝見立て・通らない行（手続き名・行番号・元の行・理由・直し方）・動かないイベント・写せない物・省く行・呼んでいる側で手で直す所。使っている子フォームの分も入る。
  フォームもブックもファイルも変えない（保存していないブックでも撃てる。フォームは閉じておく）。別のブックのフォームでは、コンパイルして初めて分かる行が残ることがある。
  `turbo-check` は、本当に変換して窓を開いて確かめる方。
- 変換の前にブックを保存しておく。フォームは閉じておく（出ていると Designer が読めない）。
- `--embed` を付けないと、画面はブックと同じフォルダの `フォーム名_turbo.html` になる（同じ名前があるときは `--overwrite`・控えを取る）。
- `--folder 画面`（turbo-from-userform・turbo-from-table・turbo-build・turbo-check）: ブックの隣のフォルダ「画面」を、仮の https として画面に見せて開く。
  画面から `fetch('値.json')` や `<img src="写真.png">` でそのフォルダのファイルを読める。1.5MB を超える画面も開ける。付けなければ今までどおり（文字で渡す）。
  - 画面からは中のファイルが全部読めるので、専用のフォルダにする（ブックの入っているフォルダごと・ドライブ丸ごとは断る）。無ければ道具が作る。ブックを移す・配るときは一緒に渡す。
  - 作り直すときも付ける（付け忘れたら返事の「注意」で知らせる）。画面側の保存（IndexedDB など）は、ほかのブックのフォームと共有になる。
- `--theme` は standard（元の色）/ compact / calm / dark / modern / blue / wine / green / purple / brown / cream / orange / gray。
- `--resident`（常駐）は元が ShowModal=False のフォームなら自動。`--with-modules` は元のブックだけにある依存モジュールも写す。
- ブックには `TurboWV2` のほか、`ThisWorkbook` の `Workbook_BeforeClose` に片付けの 1 行が入る。開いたままの窓があるブックを
  マクロから閉じるときは、先に `TurboWV2.完全に片付ける` を呼ぶ。
- Designer に焼いて残していた設定の欄は、見えないシート「フォームの設定」に移る。
- 返事の「コメント化した行」は、そのままでは動かない所。1 本ずつ見る。
- 画像（Image・ボタンやラベルに貼った絵・`LoadPicture`）とスクロールバー、コードで決めた列幅・列数も写る。
  写せなかった部品や絵は返事の「画面に写せなかった物」に並ぶ（TreeView などの追加の部品）。
- 窓は、使う人が動かした場所を覚え、次もそこに開く（ブックとフォームごと。Excel を閉じても残る。画面の外になるときはいつもの所）。コードで `Me.Left`・`Me.Top` を決めている所は、コードの場所が先。
- 20 行以上で枠に収まらない一覧（ListBox）には、上に「絞り込み」の欄が自動で付く（元の VBA は変えない。空白で区切ると両方を含む行・全角半角とひらがなカタカナは同じ扱い・Ctrl+F で欄へ・Esc で空に戻す）。
  絞っても `ListIndex` などの番号は元のまま。フォームが自分の検索欄で絞っている一覧には付けない。
- UserForm から変換したモジュールは手で直さず、直すのは道具（`vbam_turbo*.py`）の側。元のフォームを直して `--overwrite` で作り直せる。
- **表の入力・検索・修正のフォームを頼まれたら `turbo-from-table`**。表題・合計の行・式の列・表示形式・入力規則を見て欄を決める（返事に並ぶ）。
  - 左の一覧で選べばその行の修正、選んでいなければ追加。「保存」は変えた欄だけを書き、式の入ったセルには書かない。追加は合計の行の上に入る。
  - 開いている間に行が入れ替わった・見出しが変わったときは、書かずに知らせる。列を足した・消したら、同じ命令で作り直す（書き足した処理は残る）。
  - [必須] は、今の表で空きが無い列に付く。行を消す手は付けていない。
- **「表を分析したい」「グラフで見たい・触って絞りたい」「触れる分析画面」を頼まれたら `turbo-analyze [テーブル名|シート!範囲]`**（1 手で終わる。HTML や VBA を書かない）。日付・分け方・数の列は道具が見分け、選んだ形が返事に出る。違っていたら `--value 列`・`--date 列`・`--by 棒,縦,横` を付けて `--overwrite` で撃ち直す（画面の中でも選び直せる）。部品（ECharts・Tabulator）と画面はブックの隣の「分析画面」フォルダに置くので、作った後はネットも AI も要らない。ブックを移すときはフォルダも一緒に。`--button` で表の右上に開くボタン、`--png` で写真。グラフにする軸（日付かくり返す分類）が無い表は断る。
- **「予定表をカレンダーで見たい」「予定をつかんで動かしたい」「日程・予約・納期をカレンダーに」を頼まれたら `turbo-calendar [テーブル名|シート!範囲]`**（1 手で終わる。HTML や VBA を書かない）。予定の名前・開始日・終了日・時刻・担当・色分けの列は道具が見出しと中身から見分け、選んだ列が返事に出る。違っていたら `--title`・`--start`・`--end`・`--who`・`--kind` に見出しを書いて（使わないなら「なし」）`--overwrite` で撃ち直す。画面で動かすと、シートの日付が変わる（日付についた時刻・文字で入った日付の書き方・表示形式・空の終了日はそのまま。式の日付・入力規則に合わない日・先にシートが変わっていた行は、書かずに訳を出す）。予定を足す・消すのはシートの側でする。部品（FullCalendar）と画面はブックの隣の「カレンダー画面」フォルダに置く＝ブックを移すときは一緒に。`--button` で表の右上に開くボタン、`--png` で写真。日付の列が無い表は断る。日付を 1 つ選ぶだけの小さなカレンダーは、これではなくフォームの部品。
- **「シフト表を作って」「勤務表を自動で組みたい」「シフトを画面で組みたい」を頼まれたら `turbo-shift`**（1 手で終わる。HTML や VBA を書かない）。今ある表（日付が横・名前が縦、1 人 1 行）があれば `turbo-shift [シート名|シート!範囲]` でその表のまま使い、無ければ `--people 佐藤,鈴木,…`（か人数）と `--month 2027-1` で新しく作る。勤務の字（早番・日勤・夜勤など 7 種類まで）・休みの字・明けの字・1 日に要る人数は表の中身から見立て、返事に出る。違っていたら `--kinds 早,遅,夜*`（早い順。* は次の日が休み）・`--need 3/2,3/2,2/2`（勤務の順に 平日/土日祝）・`--rest`・`--max`（連勤）・`--off`（休みの日数）。人数・決まり・できない勤務・前月末の連勤・希望・祝日は「○○の決まり」シートの表に入り、使う人がそこで直せる（はじめは仮の値なので、見てもらうよう伝える）。2 回目からは `--overwrite`（決まりの中身は残る）。画面の「自動で組む」は HiGHS で解き、守れない決まりは訳を出す。勤務の表に無い字（有休・研修など）は休みとして数え、動かさない。1 人 2 行の表・日付が縦の表・マスに式のある表は断る。画面と部品はブックの隣の「シフト画面」フォルダ（約 4.5MB）＝ブックを移すときは一緒に。決まったマスは、画面の「確定」か右クリックで鍵を付けると、組み直しても動かない（「○○の決まり」シートの「確定したマス」の表に残る）。鍵の無い頃に作った画面は `turbo-shift シート名 --overwrite` で作り直すと、決まりはそのままで鍵が使えるようになる。
- `turbo-build` の設計図で使える欄の `type`: text / textarea / number / date / password / combo（候補から選ぶか打つ）/ select / radio / checkbox / listbox / preview。
  - date は「2026/4/1」の形の字でやり取りする（手で打つ・カレンダー・全角や 20260401 もそろえる）。初めの値に「今日」が書ける。number は全角と桁区切りを数の形にそろえる。読めない字は赤字で知らせ、保存を止める。
  - radio・combo・select は `options` に字を並べる。radio の値は `TB_文字("名前")` で選んだ字が取れる。
  - どの欄・ボタンにも `"enabled": false`・`"visible": false` が書ける。VBA からは `TB_使える "名前", False`・`TB_見せる "名前", True`・`TB_リスト設定 "名前", 配列`（select・combo・radio の選択肢の入れ替え）。使えない欄・見えない欄は、必須でも入力を求めない。
- `turbo-build`（設計図から HTML フォームを直接作る）で出来たモジュールは、`モダン初期化` と `欄名_Change`・`ボタン名_Click` などに処理を書き足して使う。
  - 設計図を直して作り直しても、書き足した処理・自分で足した Sub や宣言・ショートカットキーは残る。前のモジュールの控えも取り、コンパイルが通らなければ前に戻す。
  - 部品を設計図から外すと、その処理は文だけ残り、返事に並ぶ。開くマクロや `TB_` の下請けに書き足した分は引き継がず、返事で知らせる。
  - 設計図の種類・名前・初期値の間違いは、場所を付けて止まる（使える種類は上の 11 種）。
### 作業前に：表示中のフォームは Designer が取れない
フォームが画面に出ていると、そのフォームの Designer に触れない＝配置の取得も変更もできない。
**人に「閉じてください」と頼まず、自分で閉じる。**

```
py vba_manager.py close-form --list           # 閉じずに表示中フォームの一覧だけ
py vba_manager.py close-form                  # 表示中の全フォームを閉じる
py vba_manager.py close-form <キャプション>     # 窓の題名で絞る（完全一致→無ければ部分一致）
```

- ×ボタンと同じ合図（`WM_SYSCOMMAND` / `SC_CLOSE`）を送る。COM を使わないのでモーダル表示中でも効く。
- `QueryClose` で閉じるのを拒むフォーム（処理の実行中など）は閉じられない旨が返る。**そのときだけ人に頼む。**
- ⚠ 自前で閉じるコードを書くとき `WM_CLOSE` を直接投げてはいけない（実測 2026-08-23）。窓だけ壊れて
  VBA の `Unload` を通らず、次に同じフォームを開くと実行時エラー 80010108（切断）→ Excel ごと落ちる。
- VBE が中断モードだと Designer はやはり取れない。`py vba_manager.py vbe-reset --check` で状態を見て、
  解除は人の指示を得てから `vbe-reset`（走っている VBA が全部止まるため）。

## 細部は別の文書（要るときだけ Read）

| 読む場面 | ファイル |
|---|---|
| フォームを設計する・配置を直す（寸法・整列・ボタン・定番レシピ 4 つ） | `references/design.md` |
| Python で配置を組む・form_builder.py の API（接続・メソッド・コントロール追加） | `references/build.md` |

## 重要な注意事項

- **VBA コードファイルのエンコーディング**: `.vba` ファイルは必ず **UTF-8** で保存する（`inject_vba` が UTF-8 で読む）
- **.bas ファイルのエンコーディング**: 標準モジュールの `.bas` は **CP932 (Shift-JIS)**
- **⚠ .bas ファイルに Edit ツール・Write ツールを絶対に使うな ⚠**: Claude の Edit/Write は UTF-8 で書き込むため CP932 が破壊される。修正は必ず Python で `open(path, 'r', encoding='cp932')` → 修正 → `open(path, 'w', encoding='cp932')` とする
- **初回作成時のリネーム失敗**: VBComponents.Add(3) 後の Name 設定が失敗することがある → UserFormN になった場合は手動リネーム後にスクリプト再実行
- **既存フォームの修正**: `get_or_create` は既存フォームを再利用し、`clear_controls` で全コントロールを削除してから再配置する
- **コントロール名**: VBA イベントプロシージャ名と一致させること（例: `CommandButton1` → `Private Sub CommandButton1_Click()`）

## 既存の実装例

`create_*.py` / `_*_code.vba` 形式の作成スクリプトが**プロジェクト内に残っていれば**参考にする
（例：カレンダーフォーム、ノード編集フォーム）。ただし**存在を前提にしない** — 無ければ
`references/build.md` の雛形（「作業フロー」§2）から書き起こす。あるか確かめるときは Glob `**/create_*.py` で探す。
