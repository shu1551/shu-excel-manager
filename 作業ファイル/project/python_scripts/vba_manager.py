"""
VBAマネージャー (アクティブブック対応版)

【特徴】
- target_file を省略するとアクティブなExcelブックを自動使用
- get で取得したコードは _last_proc.vba に保存 → Claudeが読み取り・修正
- replace-procedure は _last_proc.vba を自動使用 (--code-file 省略時)
- replace-module は Remove+Import で Attribute を正しく処理

【コマンド一覧】
  list            [excel_file]                     マクロ一覧
  list-modules    [excel_file]                     モジュール一覧
  list-forms      [excel_file]                     フォーム一覧（コントロール数・コード行数付き）
  get             [excel_file] <macro_name>        プロシージャのコード取得
  replace-procedure [excel_file] [--code-file f]  プロシージャを置換
  replace-module  [excel_file] <module> <bas_file> モジュール全体を置換
  import-module   <ファイル…> [--book 名] [--replace] モジュール（.bas/.cls/.frm）を取り込む
  export-module   [excel_file] <module>            モジュールを .bas にエクスポート
  form-to-vba     [excel_file] <form> [--all]      UserForm を作成マクロ(.vba)に変換
                  [--add モジュール] [--verify]      （別名: フォーム書き出し）
  diag                                             動作確認

  reorder-macro   <macro> <up|down>                マクロの表示順を入れ替え
  list-shortcuts  [excel_file]                      ショートカットキー一覧
  rename-procedure <旧名> <新名> [--module 名] -y   マクロの改名（呼び元・OnAction・ショートカットまで一括）
  diff-module     <モジュール> [比較先.bas|--backup|--book 他]  モジュールの差分
  references      list | add <GUID|パス> | remove <名前> -y   参照設定
  copy-modules    <モジュール…> --to <ブック> [--overwrite]   別の開いているブックへ複製
  set-shortcut    <マクロ名> <キー> | --clear         ショートカットキーの付け替え・解除
  format-module   <モジュール> [--apply]              モジュールの整形（Dim 先頭・区切り・見出しコメント）
  backup-prune    [--days N] [--keep K] [--force]     backups の間引き（COM不要）
  status                                           いま走っているコマンドと進み具合（COM不要）
  repair          <マクロ名> [--module 名]            マクロ修理の材料を 1 手で（本文・入口・呼び元呼び先・コンパイルの行名指し・check・控えとの差分）
  versions        <ブック名> [--dir 追加]             同名ブックの写しを日時順に（Excel を開かない・COM不要）
  history         <マクロ名> [--book 名] [--deep]      マクロ本文の歴史（控え・_exports・写し。同じ本文は畳む・COM不要）
  list-file       <path.xlsm>                        閉じたブックのマクロ一覧（Excel を開かない）
  grep-files      "文字" <フォルダ|ファイル…> [-i]     閉じたブック横断の検索（Excel を開かない）
  get-file        <path.xlsm|.bas> <名前…>           閉じたブックのプロシージャを見る（--around 語・--lines 40-80 も）
  export-file     <path.xlsm> [--dir 先]             閉じたブックのモジュールを .bas に書き出す

【棚（表の整理）を自由に使う（2026-09-23）】
  shelf          [--grep 語] [--ask 依頼文]          棚（表の整理）の目録（名前・選ぶ列・窓の有無・扱う・説明）／依頼文から選ぶ
  shelf-run      <名前> [--select 範囲][--sheet 名]  選んで撃つ。控え→差分（番地:前→後・書式・足された物・別シート）まで1手
                 [--input-text 値]                  窓ありのマクロの InputBox に答える
  trace          <セル> [--depth N]                  式の元をシートをまたいでたどる（番地・式・値の木。読むだけ）
  register-addin [ブック] [-y]                       前に出ているブックを .xlam に焼き直してアドイン登録（別名: 更新登録）

【目コマンド（シート状態の読み取り）】
  materials      [excel_file] [シート名]            シートを触る前の材料（使用範囲・全体の値・結合・数式・図形・列幅を1回で）
  read-range     [excel_file] [range] [--formula]  セル値（--formulaで数式）をテキスト格子で読む
  read-selection [excel_file] [--formula]           今選択している範囲を読む
  sheet-info     [excel_file]                       シート構成・使用範囲の一覧
  screenshot     [excel_file] [range] [--out f]    範囲を画像(PNG)で書き出す

【手コマンド（シートの編集・整形・構造操作／開いたままのブックに直接書込）】
  write-range    [excel_file] <range> [値]          値・数式を書込（グリッドは --tsv / _last_values.tsv）
  write-cells    <番地> <値> <番地> <値>… [--show]  飛び飛びのセルを1回で書込
  tidy           <範囲…> [--show]                   表の仕上げ（見出し・罫線・番号列は左寄せ・数値列は #,##0・列幅）
  audit          <範囲…>                           仕上げ検査（見出し・罫線・列の型・列幅・空の見出し。指摘0で合格）
  clear-range    [excel_file] <range>               範囲をクリア（--contents/--formats/--all）
  format-range   [excel_file] <range> [書式opt...]  フォント・色・罫線・書式・列幅等
  sheet          <add|delete|rename|copy|activate|show|hide|very-hide|visibility|tab-color>
  table          <create|list|delete|column|filter|filter-values|filter-clear|filters|sort|sort-multi|ref>
  name           [excel_file] <add|list|delete>     名前付き範囲

  -- 編集の足回り --
  row            <insert|delete> <行番号> [本数]    行の挿入・削除
  col            <insert|delete> <列文字> [本数]    列の挿入・削除
  copy-range     <src> <dst> [--values]            範囲コピー
  fill           <range> [--right]                  オートフィル（既定は下）
  sort           <range> [--key 列][--desc][--header] 並べ替え
  autofilter     [range] [--off]                    オートフィルタ
  -- 検索・置換 --
  find           <文字> [--book][--whole][--formula] セル検索（番地を返す）
  find-replace   <検索> <置換> [range] [--whole]     一括置換
  -- ブックの開閉 --
  open           <path>                             ブックを開く（見えているExcelに合流／未起動なら通常起動）
  close          <ブック名> --save|--no-save         ブックを1冊閉じる（名指し・保存方針・確認の三点セット）
  close-form     [キャプション] [--list]             表示中の UserForm を閉じる（×相当。モーダル中でも効く。引数なしで全部）
  vbe-reset      [--check]                          VBE「実行>リセット」＝中断モードの解除（走っているVBAは全部止まる。人の指示でだけ）
  unstick        [--fix]                            Excel の詰まり（ダイアログ・VBE中断・セル編集）を解除（COM不要）
  close-vbe                                         VBE ウィンドウを閉じる
  -- 予行演習・関所 --
  rehearse       [excel_file] <マクロ名> [引数...]   コピーに試し撃ちして差分を報告（本体は無傷。--timeout 秒）
  gate           [excel_file] [絞り込み] [--timeout 秒]  関所＝停止条件。開いているブックで check＋全体コンパイル＋test して PASS/FAIL（保存しない。終了コード 0/1。別名: 関所）
  compile        [excel_file]                          全体コンパイル。VBEの「VBAProjectのコンパイル」を押す＝呼ばれないマクロの中も見る（別名: 全体コンパイル）
  -- 保存・印刷 --
  save           [excel_file]                       上書き保存
  save-as        <path>                             別名保存
  print-setup    [--area R][--title-rows 1:3]...    印刷設定
  shape          --list / <名前>… --delete / <名前> --left N  図形の一覧・削除・位置と大きさ
  -- 仕上げ --
  cond-format    <range> --gt 100 --bg '#...'        条件付き書式
  hyperlink      <cell> <url> [--text t]             ハイパーリンク
  validation     <range> --list 'A,B,C'              入力規則(ドロップダウン)
  freeze         <cell> | off                        ウィンドウ枠固定
  comment        <cell> <text>                       セルコメント
  -- 重量級 --
  chart          <create|list|delete>                グラフ（column/bar/line/pie/scatter/area）
  chart-config   <set-title|set-type|legend|style|axis-scale|data-labels|add-series|trendline...>  グラフ詳細設定
  pivot          <create|list|delete>                ピボットテーブル（--rows/--cols/--filter/--values/--func。create model でデータモデルから）
  pivot-field    <list|add-row|add-col|add-value|remove|set-func|sort|group-date|group-numeric|show-as|top-n|filter-clear|position>  フィールド管理
  pivot-calc     <get-data|calc-field|layout|subtotals|grand-totals|refresh|style|repeat-labels|empty-as|set-source>  計算・レイアウト
  slicer         <add|list|delete>                   スライサー（ピボット/テーブルに紐づけ）
  calc-mode      [manual|auto|recalc]                計算モード確認・切替・再計算
  powerquery     <list|refresh|add|edit|delete|load>  PowerQueryの一覧・更新・作成・書換・削除・読込配線(--to sheet|model)
  connection     <list|refresh|delete> [name]        ブック接続の一覧・更新・削除
  datamodel      <list|relation|measure>             データモデル一覧／リレーション・メジャー(DAX)の作成削除
  -- AI に回させる（道具が材料を集め・API の AI に 1 回ずつ聞き・書き・読み戻し・仕上げ・検査まで自分で回す） --
  agent          "依頼文" [--sheet 名][--mode sheet|build|macro][--macro 名][--new-book][--dry-run]
                 [--recipes][--recipe 名前 [補足]][--continue][--undo [番号]][--backups][--changes][--rehearse]
                 [--runs][--ai gemini|claude]
  build-sheet    [--ask "仕様"]                      白紙から表を組む（agent --mode build の下回り）
  set-key        <gemini|claude> [キー]              API キーを金庫（DPAPI）に預ける／確認（--check）
  clear-key      <gemini|claude>                     預けたキーを消す
  -- 書き出し・掃除 --
  export-pdf     <出力.pdf> [--sheet|--range]        PDF 書き出し
  export-all     [出力先]                            全モジュールを .bas に書き出し
  process        [--list][--kill PID]                Excel のプロセス一覧・掃除（ブック 0 冊の残骸を消す）
"""

import sys
import io
import os
import re
import shutil
import zlib
import argparse
import functools
import threading
import time
import datetime
import unicodedata
import pythoncom
import pywintypes
import win32com.client
import win32com.client.dynamic


import vbam_core as _vc  # noqa: E402  (呼び出し台帳が対象ブック名を戻すため・2026-09-16)
from vbam_core import *  # noqa: F401,F403
from vbam_vba import *  # noqa: F401,F403
from vbam_view import *  # noqa: F401,F403
from vbam_edit import *  # noqa: F401,F403
from vbam_heavy import *  # noqa: F401,F403
from vbam_form2vba import *  # noqa: F401,F403
from vbam_build import *  # noqa: F401,F403
from vbam_formbuild import *
from vbam_formtest import cmd_form_test  # noqa: F401,F403
from vbam_htmlform import (cmd_html_form_module, cmd_html_form_from_table,  # noqa: F401  (2026-12-18 HTML のフォーム)
                           cmd_html_form_from_userform, cmd_html_form_shot, cmd_html_form_test, cmd_html_form_check)
from vbam_turbo import (cmd_turbo_module, cmd_turbo_from_userform,  # noqa: F401  (2026-12-20 VBA ターボ WebView2 専用)
                        cmd_turbo_build, cmd_turbo_from_table, cmd_turbo_palette, cmd_turbo_shot, cmd_turbo_look, cmd_turbo_test, cmd_turbo_check, cmd_turbo_estimate)
from vbam_analysis import cmd_turbo_analyze  # noqa: F401  (2026-12-26 触れる分析画面)
from vbam_calendar import cmd_turbo_calendar  # noqa: F401  (2026-12-27 つかんで動かせるカレンダー)
from vbam_map import cmd_turbo_map  # noqa: F401  (2026-12-28 秋田県の色ぬり地図)
from vbam_shift import cmd_turbo_shift  # noqa: F401  (2026-12-27 画面で組むシフト表)
from vbam_turbo_book import cmd_turbo_book, cmd_turbo_merge  # noqa: F401  (2026-12-29 ブック 1 冊のフォームをまとめて替える・部品を 1 本に)
from vbam_turbo_apply import cmd_turbo_apply  # noqa: F401  (2026-12-29 直した部品を開いているブックへ 1 手で・全部の画面を写真に)
from vbam_turbo_try import cmd_turbo_try  # noqa: F401  (2027-01-01 閉じたターボのブックを別の Excel で開き、台本どおりに窓を動かして確かめる)
from vbam_bookfix import cmd_book_fix, cmd_macro_try  # noqa: F401  (2027-01-01 閉じたブックを写しで直し、動かして試し、通ったら本物に入れる・写しを別の Excel で動かして見る)
from vbam_devtools import *  # noqa: F401,F403  (2026-09-16 職場向け VBA ツール作りの手)
from vbam_lineage import *  # noqa: F401,F403  (2026-09-17 系譜と閉じたブック: versions・history・list-file・grep-files・export-file)
from vbam_audit import *  # noqa: F401,F403  (2026-09-17 数式・データ総合診断エンジン)
from vbam_flow import *  # noqa: F401,F403  (2026-10-01 マクロの中の流れを Mermaid の流れ図に・flow)
from vbam_xray import cmd_xray  # noqa: F401  (2026-11-06 シートのレントゲン・xray)
from vbam_dock import cmd_dock  # noqa: F401  (2026-11-05 点検の部品を 1 回で撃つ・dock)
from vbam_structure import cmd_structure, cmd_no_values, no_values_refusal  # noqa: F401  (2026-10-01 値を出さずにブックの構造だけ・structure)
from vbam_recipes import cmd_recipe_save  # noqa: F401  (2026-10-22 業務レシピの保存・更新・削除)
# AI の機能（agent・set-key・clear-key）は vbam_agent 一式があるときだけ読む（2026-09-12・本体だけでも動く形に）。
# 黙って飛ばすのは「ファイルが無い」ときだけ。中身に誤りがあれば今まで通り例外で止まる
import importlib.util as _ilu
if _ilu.find_spec("vbam_agent") is not None:
    from vbam_agent import *  # noqa: F401,F403
else:
    def _no_ai_feature(args=None):
        print("エラー: AI の機能（vbam_agent 一式）がこのフォルダにありません。本体のコマンドはそのまま使えます。")
    cmd_agent = cmd_set_key = cmd_clear_key = _no_ai_feature
from vbam_clean import cmd_clean_table, clean_plan  # noqa: F401  (2026-09-11 分割)

# ================================================================
# エントリポイント
# ================================================================

def _slow_arg(val):
    if val is None or val is True:
        return True
    try:
        return int(val)
    except (ValueError, TypeError):
        return val


def build_parser():
    """argparse の構築（main と batch で共用）"""
    parser = argparse.ArgumentParser(
        description="VBAマネージャー (アクティブブック対応版)",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
使用例:
  python vba_manager.py list                                      # アクティブブックのマクロ一覧
  python vba_manager.py list 秀.xlsm                              # 指定ファイルのマクロ一覧
  python vba_manager.py list-modules                              # モジュール一覧
  python vba_manager.py get 空白行の削除                          # プロシージャ取得 → _last_proc.vba に保存
  python vba_manager.py get shu001 空白行の削除                   # モジュール指定してプロシージャ取得
  python vba_manager.py get アクティブマクロフォーム.CommandButton2_Click  # ドット区切りでも可
  python vba_manager.py replace-procedure                         # _last_proc.vba の内容で置換
  python vba_manager.py replace-procedure --code-file my.vba
  python vba_manager.py replace-module shu001 shu001_new.bas
  python vba_manager.py export-module shu001                      # shu001.bas にエクスポート
""")

    sub = parser.add_subparsers(dest="command")

    # diag
    sub.add_parser("diag")

    # setup-check（導入セルフ診断・初心者が最初に打つ1コマンド）
    p = sub.add_parser("setup-check", help="導入セルフ診断（Python/pywin32/Excel/VBOM信頼設定を○×表示）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # list-open
    p = sub.add_parser("list-open")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # list [excel_file]
    p = sub.add_parser("list")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--standard", action="store_true", help="標準モジュールのみを抽出")
    p.add_argument("--detail", action="store_true", help="所属モジュール・行数・先頭コメント付きで表示")
    p.add_argument("--module", dest="module_opt", default=None, help="対象モジュールを限定")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--personal", action="store_true", help="個人用マクロブック (PERSONAL.XLSB) を対象にする")
    p.add_argument("--addin", nargs="?", const=True, default=False,
                   help="アドインブック (.xlam/.xla) を対象にする。複数ロード時は名前(一部可)を指定")
    p.add_argument("--all", action="store_true", help="開いているすべてのブック・アドインを対象にする")

    # list-modules [excel_file]
    p = sub.add_parser("list-modules")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--personal", action="store_true", help="個人用マクロブック (PERSONAL.XLSB) を対象にする")
    p.add_argument("--addin", nargs="?", const=True, default=False,
                   help="アドインブック (.xlam/.xla) を対象にする。複数ロード時は名前(一部可)を指定")
    p.add_argument("--all", action="store_true", help="開いているすべてのブック・アドインを対象にする")

    # list-forms [excel_file]
    p = sub.add_parser("list-forms")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--loaded", action="store_true", help="ロード中・表示中のフォームのみを表示")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--personal", action="store_true", help="個人用マクロブック (PERSONAL.XLSB) を対象にする")
    p.add_argument("--addin", nargs="?", const=True, default=False,
                   help="アドインブック (.xlam/.xla) を対象にする。複数ロード時は名前(一部可)を指定")
    p.add_argument("--all", action="store_true", help="開いているすべてのブック・アドインを対象にする")

    # active-form [excel_file] (ロード中のフォームを1行で即答)
    p = sub.add_parser("active-form", aliases=["開いているフォーム"], help="開いている（ロード中）のフォームのみを1行で即答")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--personal", action="store_true", help="個人用マクロブック (PERSONAL.XLSB) を対象にする")
    p.add_argument("--addin", nargs="?", const=True, default=False,
                   help="アドインブック (.xlam/.xla) を対象にする。複数ロード時は名前(一部可)を指定")
    p.add_argument("--all", action="store_true", help="開いているすべてのブック・アドインを対象にする")

    # get [excel_file] <macro_name> [...]
    p = sub.add_parser("get")
    p.add_argument("posargs", nargs="+")
    p.add_argument("--out", dest="out_opt", default=None,
                   help="保存先ファイル（省略時は _last_proc.vba。参照用コピーを残したいときに）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    # 長いプロシージャを丸ごと文脈に入れない（2026-10-29: get 1,577 回の多くが数百行を丸ごと返していた）。
    # _last_proc.vba には全文を保存し、画面に返すのは絞った所だけ
    p.add_argument("--around", dest="around_opt", default=None,
                   help="この語を含む行の前後だけ返す（大小文字を区別しない・前後の行数は --context）")
    p.add_argument("--lines", dest="lines_opt", default=None,
                   help="プロシージャの中の行の範囲だけ返す（例 40-80・40）")
    p.add_argument("--context", dest="context_opt", type=int, default=6,
                   help="--around の前後の行数（既定 6）")

    # replace-procedure [excel_file] [code_file] [--code-file file] [--module name]
    p = sub.add_parser("replace-procedure")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--code-file", dest="code_file_opt", default=None)
    p.add_argument("--module", dest="module_opt", default=None,
                   help="適用先モジュール名を指定（同名プロシージャが複数ある場合に必須）")
    p.add_argument("-y", "--yes", action="store_true", dest="yes",
                   help="確認プロンプトをスキップして自動で置換を実行します")
    p.add_argument("--force", action="store_true", dest="force",
                   help="構文エラー警告を無視して強制適用します")

    # patch-procedure [excel_file] <macro_name> --target "..." --replacement "..."
    p = sub.add_parser("patch-procedure", help="プロシージャ内の指定コードをピンポイント置換（差分置換）")
    p.add_argument("posargs", nargs="*")
    # --old／--new は SKILL.md の手本の名前（2026-09-24 手本を読み取りに通して、手本どおりだと通らないと分かった）
    p.add_argument("--target", "--old", dest="target", default=None, help="置換前の文字列")
    p.add_argument("--replacement", "--new", dest="replacement", default="", help="置換後の文字列")
    p.add_argument("--target-file", dest="target_file_opt", default=None, help="置換前の文字列を記述したファイル")
    p.add_argument("--replacement-file", dest="replacement_file_opt", default=None, help="置換後の文字列を記述したファイル")
    p.add_argument("--module", dest="module_opt", default=None, help="対象モジュール名（同名が複数ある場合に必須）")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="構文エラー警告・バックアップ失敗を無視して強行")

    # add-procedure [excel_file] <module_name> [--code-file f] [-y]
    p = sub.add_parser("add-procedure", help="新規プロシージャをモジュール末尾に追加（コードは _last_proc.vba から）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--code-file", dest="code_file_opt", default=None)
    p.add_argument("-y", "--yes", action="store_true", dest="yes",
                   help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force",
                   help="構文エラー警告・バックアップ失敗を無視して強行")

    # add-module [excel_file] <module_name> [--type std|class|form]
    p = sub.add_parser("add-module", help="新規モジュールを追加（標準/クラス/フォーム）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--type", dest="type_opt", default="std",
                   help="モジュール種別 std|class|form（既定 std）")
    p.add_argument("--force", action="store_true", dest="force",
                   help="バックアップ失敗時も強行する")
    # 確認は出さないが、説明の手本（add-module Module1 -y → add-procedure Module1 -y）どおりに撃つと
    # 「不明な引数: -y」で落ちていた（2026-09-24 説明文の手本 45 本を本物の読み取りに通して見つけた）
    p.add_argument("-y", "--yes", action="store_true", help="（確認は出さない。ほかの手とそろえて受け付けるだけ）")

    # delete-procedure [excel_file] <macro_name> [--module name] [-y]
    p = sub.add_parser("delete-procedure", help="プロシージャを削除（削除コードを表示して確認）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module_opt", default=None,
                   help="対象モジュール名（同名が複数ある場合に必須）")
    p.add_argument("-y", "--yes", action="store_true", dest="yes",
                   help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force",
                   help="バックアップ失敗時も強行する")

    # docs [excel_file] [--out f.md]
    p = sub.add_parser("docs", help="ブックの構成ドキュメント（取説）を自動生成")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--out", dest="out_opt", default=None,
                   help="出力Markdownパス（省略時は _last_docs.md）")
    p.add_argument("--preview", dest="preview", default=None,
                   help="各シートの先頭N行をMarkdown表で含める")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # checkup(健康診断) [excel_file] [--out f.md]
    p = sub.add_parser("checkup", aliases=["健康診断"],
                       help="ブックの健康診断レポート（総合判定+壊れた参照+シート検査+前回との比較）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--out", dest="out_opt", default=None,
                   help="出力Markdownパス（省略時は _last_checkup.md）")
    p.add_argument("--form", action="store_true",
                   help="フォーム検査も実施（既定は速度優先でスキップ。Designer走査が重いため）")
    p.add_argument("--all", dest="all_books", action="store_true",
                   help="開いている全ブックを一括診断（PERSONAL.XLSB含む）")
    p.add_argument("--history", action="store_true",
                   help="診断せず過去の診断履歴（経過観察）を表で表示")
    p.add_argument("--detail", action="store_true",
                   help="--history で各回の間に起きた所見/マクロの増減も表示")
    p.add_argument("--note", default=None,
                   help="今回の診断にカルテのメモを添付（例: --note \"ボタン18を一語修正\"）")
    p.add_argument("--strict", action="store_true",
                   help="所見が1件でもあれば終了コード1（自動化のゲート用。既定は診断完了=0）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--ack-all", dest="ack_all", action="store_true",
                   help="今回のコード/フォーム所見を全て確認済み（意図的）として登録し、"
                        "以降の所見サマリ・総合判定から除外する"
                        "（存在しないマクロ呼び出し等の致命的所見は対象外）")
    p.add_argument("--show-ack", dest="show_ack", action="store_true",
                   help="診断はせず、確認済み（意図的）所見の一覧を表示")
    p.add_argument("--unack", default=None, metavar="文字列",
                   help="部分一致する確認済み所見を確認済みから外す（見直したくなった時）")

    # call-graph [excel_file] [--macro 名]
    p = sub.add_parser("call-graph", help="マクロの呼び出し関係を解析（未解決Call＝一語バグ検出つき）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--macro", dest="macro_opt", default=None,
                   help="このマクロを起点に呼び出しツリーを展開")
    p.add_argument("--mermaid", nargs="?", const="_DEFAULT_", default=None,
                   help="Mermaid図をMarkdownに出力（省略時 _last_callgraph.md。GitHub/Qiitaで描画可）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # flow [excel_file] <マクロ名> [--module 名] [--out 出力.md] [--max-nodes N]
    p = sub.add_parser("flow", aliases=["流れ図"],
                       help="マクロの中の流れ（分岐・ループ・GoSub・エラー処理）を Mermaid の流れ図に（AI なし・コードから機械的に）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module_opt", default=None, help="対象モジュール（同名マクロが複数あるとき）")
    p.add_argument("--out", default=None, help="Markdown の出力先（省略時 _last_flow.md）")
    p.add_argument("--max-nodes", dest="max_nodes", type=int, default=150,
                   help="節点の上限（超えたら深い入れ子を「中身 n 行は省略」にたたむ。既定 150）")

    # structure [excel_file] [--out 出力.md] [--sheet 名]
    p = sub.add_parser("structure", aliases=["構造"],
                       help="値を出さずにブックの構造だけを 1 枚に（式・名前・書式・条件付き書式・入力規則・テーブル・ピボット・図形・"
                            "クエリ・接続・リンク・VBA の点検）。機密のブックでも AI に渡せる（オフィス田中の診断ツールに学ぶ）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--out", default=None, help="Markdown の出力先（省略時 _last_structure.md）")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="このシートだけ（省略時はブック全体）")

    # dock [excel_file] [--sheet 名] [--out 出力.md] [--html]
    p = sub.add_parser("dock", aliases=["ドック"],
                       help="点検の部品（structure・diagnose・lookup・cause・trace）を 1 回で撃って 1 枚の Markdown に"
                            "（骨・病巣と点数・壊れやすい式・エラーの原因・式のつながり）。値なしのときは値を出さない")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--out", default=None, help="Markdown の出力先（省略時 _last_dock.md）")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="このシートだけ（省略時はブック全体）")
    p.add_argument("--html", action="store_true", help="diagnose の HTML 報告と同じ作りで 1 枚の HTML も出す")

    # xray [excel_file] [--sheet 名] [--json] [--svg [出力.svg]]
    p = sub.add_parser("xray", aliases=["レントゲン"],
                       help="シートのレントゲン（地図）：表の塊・見出し・明細・合計の行・列の顔・症状・安全の印を一瞬で（値は出さない）。"
                            "確信できない所は unknown と理由。--json で JSON、--svg で写真（骨=白・筋肉=青・血管=緑・病巣=赤）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="このシートだけ（省略時はアクティブシート）")
    p.add_argument("--json", action="store_true", help="地図を JSON で出す")
    p.add_argument("--svg", nargs="?", const="1", default=None, help="SVG の写真も描く（出力先を省略すると _last_xray.svg）")
    p.add_argument("--full-merges", dest="full_merges", action="store_true", help="結合セルを時間切れにせず全部読む（結合の多い .xls は遅い。既定は 0.08 秒で打ち切り、残りは unknown）")
    p.add_argument("--neighbors", action="store_true", help="ほかのシートの先頭も読み、対応表（マスタ）と比べる相手を探す（既定は読まない＝速さのため）")

    # no-values [on|off]
    p = sub.add_parser("no-values", aliases=["値なし"],
                       help="値なしの切り替え：on の間は materials・seiri・shelf-run が値を出さず（型・番地・式だけ）、"
                            "値を返す手（read-range・screenshot 等）を止める。中身を外に出せないブックで AI を使うとき")
    p.add_argument("posargs", nargs="*")

    # impact(影響範囲) [excel_file] <マクロ名>
    p = sub.add_parser("impact", aliases=["影響範囲"],
                       help="マクロ修正前の影響範囲予告（呼び元/呼び先を間接まで一覧）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # grep [excel_file] <pattern>
    p = sub.add_parser("grep", help="全モジュール横断のVBAコード検索")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--regex", action="store_true", help="正規表現として検索")
    p.add_argument("-i", "--ignore-case", dest="ignore_case", action="store_true",
                   help="大文字小文字を区別しない")
    p.add_argument("--module", dest="module_opt", default=None, help="検索対象モジュールを限定")
    p.add_argument("--where", action="store_true",
                   help="名前の定義・使っている所・呼び元（間接も）を 1 回で（語で少しずつ探さない・2026-10-29）")
    p.add_argument("--max", dest="max_hits", type=int, default=None, help="表示件数の上限（既定200）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--file", dest="needle_file", default=None,
                   help="検索語をファイルの1行目から読む（引用符で割れる ' \" を含む語はこれで渡す）")
    p.add_argument("--all", action="store_true",
                   help="開いているすべてのブック・アドイン（PERSONAL・.xlam も）を探す")

    # code-replace [excel_file] <検索> <置換>
    p = sub.add_parser("code-replace", help="全マクロ横断の一括置換（diffプレビュー・バックアップ・確認つき）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--regex", action="store_true", help="正規表現として置換")
    p.add_argument("--module", dest="module_opt", default=None, help="対象モジュールを限定")
    p.add_argument("--file", dest="needle_file", default=None,
                   help="検索語をファイルの1行目から読む（引用符で割れる ' \" を含む語はこれで渡す）")
    p.add_argument("--repl-file", dest="repl_file", default=None,
                   help="置換語をファイルの1行目から読む")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="バックアップ失敗時も強行する")

    # list-backups [キーワード] / restore <バックアップファイル>
    # stats [--days N] [--top N] [--slow [N]] [--json]（2026-09-16・呼び出し台帳の集計）
    p = sub.add_parser("stats", help="呼び出し台帳（_calls.jsonl）の集計＝どのコマンドを何回・平均何秒・失敗・"
                                     "遅かった呼び出し・呼び出しの間（道具の外の時間）。COM不要")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--days", dest="days", type=int, default=None, help="直近 N 日（既定 7、--slow 時は既定 14）")
    p.add_argument("--top", dest="top", type=int, default=None, help="コマンド別の表示件数（既定 20）")
    p.add_argument("--slow", dest="slow", nargs="?", const=True, default=False, type=_slow_arg,
                   help="遅い手を名指しして集計（stats --slow [--days 14]）。数 N を渡すと遅かった呼び出しの上位 N 件（既定 8）")
    p.add_argument("--fix", dest="fix", action="store_true",
                   help="道具（.py）の直しの速さ＝頼みから直すまで・終わりまでの秒、py_fix の回数、外れた理由、試験と公開の秒（既定 14 日・2026-12-24）")
    p.add_argument("--cmd", dest="cmd_filter", default=None,
                   help="このコマンドだけ集計し、失敗の理由を全部の型で出す（例 --cmd patch-procedure・2026-10-29）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    p = sub.add_parser("list-backups", help="backups のバックアップ一覧（COM不要）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--max", dest="max_hits", type=int, default=None, help="表示件数の上限（既定30）")
    p = sub.add_parser("restore", help="モジュールバックアップ(.bas/.frm)を開いているブックへ書き戻す")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--force", action="store_true", dest="force",
                   help="バックアップ失敗時も強行する／別のブックの控えでも入れる")

    # list-shortcuts [excel_file]
    p = sub.add_parser("list-shortcuts")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # ---- 職場向け VBA ツール作りの手（2026-09-16・vbam_devtools）----
    # rename-procedure [excel_file] <旧名> <新名> [--module 名] [-y] [--dry-run]
    p = sub.add_parser("rename-procedure", help="マクロの改名（宣言・呼び元・Application.Run の文字・図形の OnAction・"
                                                "ショートカットまで一括。変更行だけ ReplaceLine）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module_opt", default=None, help="宣言のあるモジュール（同名が複数のとき）")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--dry-run", action="store_true", dest="dry_run", help="プレビューだけ（書き換えない）")
    p.add_argument("--force", action="store_true", dest="force", help="バックアップ失敗時も強行する")

    # diff-module [excel_file] <モジュール名> [比較先.bas] [--backup [名前]] [--book 他ブック] [--max N] [--json]
    p = sub.add_parser("diff-module", help="モジュールの差分（.bas ファイル／直前の控え／別の開いているブックの同名モジュール）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--backup", dest="backup_opt", nargs="?", const=True, default=None,
                   help="backups の控えと比べる（名前省略で最新）")
    p.add_argument("--book", dest="book_opt", default=None, help="別の開いているブックの同名モジュールと比べる")
    p.add_argument("--max", dest="max_hits", type=int, default=None, help="差分の表示行数の上限（既定200）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # references list | add <GUID|パス> [--major N --minor N] | remove <名前> -y
    p = sub.add_parser("references", help="参照設定の一覧・追加・削除（参照不可＝眠ったブックが動かない筆頭原因を直す）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--major", dest="major", type=int, default=None, help="add の版（GUID のとき・省略 0＝最新）")
    p.add_argument("--minor", dest="minor", type=int, default=None)
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="バックアップ失敗時も強行する")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # copy-modules <モジュール名…> --to <ブック名> [--overwrite] [-y]
    p = sub.add_parser("copy-modules", help="モジュールを別の開いているブックへ複製（同名は --overwrite・ショートカット再登録つき）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--to", dest="to_opt", default=None, help="行き先のブック名（開いていること）")
    p.add_argument("--overwrite", action="store_true", help="行き先の同名モジュールを控えを取ってから置き換える")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="バックアップ失敗時も強行する")

    # set-shortcut <マクロ名> <キー> [--module 名] [-y] / --clear
    p = sub.add_parser("set-shortcut", help="ショートカットキーの付け替え・解除（MacroOptions＝保存で Attribute に書かれる）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module_opt", default=None, help="モジュール（同名が複数のとき）")
    p.add_argument("--clear", action="store_true", help="ショートカットを外す")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="アドインと同名でも掛ける／バックアップ失敗時も強行")

    # format-module <モジュール名> [--apply] [-y] [--out f.bas]
    p = sub.add_parser("format-module", help="モジュールの整形（Dim を先頭へ・区切りの空行・ブロックの見出しコメント。--apply で反映）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--apply", action="store_true", help="replace-module 経路で反映する（既定は整形後の .bas と差分を出すだけ）")
    p.add_argument("--out", dest="out_opt", default=None, help="整形後 .bas の書き出し先（省略時 <モジュール名>_formatted.bas）")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="バックアップ失敗時も強行する")

    # backup-prune [--days N] [--keep K] [--force] [--json]
    p = sub.add_parser("backup-prune", help="backups の間引き＝N 日より古い控えを数えて見せる（--force で消す。COM不要）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--days", dest="days", type=int, default=None, help="これより古い控えが対象（既定 30）")
    p.add_argument("--keep", dest="keep", type=int, default=None, help="系列ごとに残す新しい控えの数（既定 1）")
    p.add_argument("--force", action="store_true", dest="force", help="実際に消す")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # status [--json]
    p = sub.add_parser("status", help="いま走っているコマンドと進み具合（COM不要・Excel に触らない）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # ---- 2026-09-17: 修理の材料 1 手・系譜・閉じたブック ----
    # repair [excel_file] <マクロ名> [--module 名] [--json]
    p = sub.add_parser("repair", help="マクロ修理の材料を 1 手で（本文・入口・呼び元呼び先・コンパイルの行名指し・"
                                      "check の error 級・直前の控えとの差分。読むだけ）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module_opt", default=None, help="モジュール（同名が複数のとき）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # versions <ブック名> [--dir 追加フォルダ] [--json]
    p = sub.add_parser("versions", help="同名ブックの写しを日時順に（Desktop／プロジェクト／保存／エクセル／backups。"
                                        "oletools で読む＝Excel を開かない・COM不要）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--dir", dest="dir_opt", action="append", default=None, help="探すフォルダを足す（複数可）")
    p.add_argument("--all", action="store_true", help="backups の控えも全部読む（既定は新しい 3 冊だけ）")
    p.add_argument("--max", dest="max_hits", type=int, default=None, help="backups の控えを読む冊数（既定 3）")
    p.add_argument("--timeout", type=float, default=60.0, help="時間の上限（秒・既定 60）")
    p.add_argument("--max-files", dest="max_files", type=int, default=200, help="読むファイル数の上限（本・既定 200）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # history <マクロ名> [--book ブック名] [--deep] [--max N] [--json]
    p = sub.add_parser("history", help="マクロ本文の歴史（backups・_exports・--deep で写しの .xlsm。同じ本文は畳んで隣との差分。COM不要）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--book", dest="book_opt", default=None, help="ブック名（拡張子なし）で絞る")
    p.add_argument("--deep", action="store_true", help="写しの .xlsm（versions と同じ場所）からも読む（--book が要る）")
    p.add_argument("--dir", dest="dir_opt", action="append", default=None, help="--deep で探すフォルダを足す")
    p.add_argument("--max", dest="max_hits", type=int, default=None, help="差分の表示行数の上限（既定 40）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # list-file <path.xlsm> [--json]
    p = sub.add_parser("list-file", help="閉じたブックのマクロ一覧（oletools・Excel を開かない）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # grep-files "文字" <フォルダ|ファイル…> [--regex] [-i] [--max N] [--json]
    p = sub.add_parser("grep-files", help="閉じたブック横断のコード検索（フォルダかファイルを並べる。oletools・Excel を開かない）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--regex", action="store_true", help="正規表現として検索")
    p.add_argument("-i", "--ignore-case", dest="ignore_case", action="store_true", help="大文字小文字を区別しない")
    p.add_argument("--max", dest="max_hits", type=int, default=None, help="表示件数の上限（既定200）")
    p.add_argument("--timeout", type=float, default=60.0, help="時間の上限（秒・既定 60）")
    p.add_argument("--max-files", dest="max_files", type=int, default=200, help="読むファイル数の上限（本・既定 200）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # get-file <path.xlsm|.bas> <名前…> [--around 語] [--lines 40-80] [--context N] [--json]
    p = sub.add_parser("get-file", help="閉じたブック・書き出した .bas のプロシージャを見る（oletools・Excel を開かない）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--around", dest="around_opt", default=None, help="この語を含む行の前後だけ返す（前後の行数は --context）")
    p.add_argument("--lines", dest="lines_opt", default=None, help="プロシージャの中の行の範囲だけ返す（例 40-80・40）")
    p.add_argument("--context", dest="context_opt", type=int, default=6, help="--around の前後の行数（既定 6）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # export-file <path.xlsm> [--dir 先] [--json]
    p = sub.add_parser("export-file", help="閉じたブックのモジュールを .bas/.cls/.frm に書き出す（既定 _exports/<ブック>/<日時>/。.frx は無い）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--dir", dest="dir_opt", default=None, help="出力先フォルダ")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # run-macro [excel_file] <macro_name> [args...]
    p = sub.add_parser("run-macro", help="Excel内の指定されたマクロを実行します")
    p.add_argument("posargs", nargs="+")
    p.add_argument("--json", action="store_true", help="実行結果をJSON形式で出力")
    p.add_argument("--auto-dialog", dest="auto_dialog", default=None,
                   help="実行中に出るMsgBox/InputBoxを自動応答 ok|cancel|yes|no（既定は応答しない）")
    p.add_argument("--input-text", dest="input_text", action="append", default=None,
                   help="InputBox にこの値を入れて OK で確定（複数回指定で出た順に1つずつ。"
                        "足りなければ最後の値を使い回す。VBA の InputBox() も Application.InputBox も可）")
    p.add_argument("--raw", action="store_true",
                   help="ハーネスを使わず素の Application.Run で撃つ（既定はハーネス経由＝実行時エラーを"
                        "ダイアログにせず番号と説明で持ち帰る。引数付きは常に素の Run）")
    p.add_argument("--timeout", dest="timeout", default=None,
                   help="制限時間（秒）。過ぎたら待つのをやめて失敗で戻る。マクロ自体は止められない"
                        "（VBA が応答する状態でだけ効く。Do: Loop の密なループには効かない）")

    # rehearse [excel_file] <macro_name> [args...]  （予行演習run＝コピーに試し撃ち）
    p = sub.add_parser("rehearse", aliases=["予行演習"],
                       help="マクロをコピーに試し撃ちして差分を報告（本体無傷の予行演習run）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--auto-dialog", dest="auto_dialog", default=None,
                   help="実行中に出るMsgBox/InputBoxを自動応答 ok|cancel|yes|no（既定は安全解除のみ）")
    p.add_argument("--input-text", dest="input_text", action="append", default=None,
                   help="InputBox にこの値を入れて OK で確定（複数回指定で出た順に1つずつ）")
    p.add_argument("--addins", action="store_true",
                   help="演習用Excelにアドイン・PERSONALを読み込む（アドインの関数を呼ぶマクロ用）")
    p.add_argument("--out", dest="out_opt", default=None,
                   help="コピーの保存先パス（省略時は一時フォルダに ブック名_予行_日時）")
    p.add_argument("--discard", action="store_true",
                   help="報告後に結果コピーとsnapshotを削除する")
    p.add_argument("--max", dest="max_opt", default=None,
                   help="差分の表示件数（snapshot-diff と同じ・既定20）")
    p.add_argument("--timeout", dest="timeout", default=None,
                   help="制限時間（秒）。過ぎたら演習用 Excel を強制終了して報告（本体は無傷）")

    # test [excel_file] [絞り込み] [--module 名] [--auto-dialog ok] [--json]
    p = sub.add_parser("test", aliases=["テスト"],
                       help="テストSub（名前が「テスト」/test で始まる引数なしSub）を一括実行して成否一覧")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module", default=None, help="対象モジュールを限定")
    p.add_argument("--json", action="store_true", help="結果をJSON形式でも出力")
    p.add_argument("--in-place", dest="in_place", action="store_true",
                   help="本体でテストする（2026-10-29 からこれが既定。付けなくても同じ）")
    p.add_argument("--auto-dialog", dest="auto_dialog", default=None,
                   help="テスト中に出るMsgBox等を自動応答 ok|cancel|yes|no")
    p.add_argument("--input-text", dest="input_text", action="append", default=None,
                   help="テスト中の InputBox にこの値を入れて OK で確定（複数回指定で出た順に1つずつ）")
    p.add_argument("--timeout", dest="timeout", default=None,
                   help="テスト全体の制限時間（秒）。過ぎたら待つのをやめて残りは未実行にする"
                        "（生きている Excel のマクロは止められない。VBA が応答する状態でだけ効く）")
    p.add_argument("--slow", dest="slow", action="store_true",
                   help="重い性能・ストレステスト（1万行・極限耐久等）も含めて実行する（既定は除外して高速化）")

    # pytest [ファイル|-k 語|--durations=N]（道具そのものの試験。Excel には触らない・2026-12-04）
    p = sub.add_parser("pytest", aliases=["道具の試験"],
                       help="この道具（vba_manager 等の .py）の試験を pytest で回す。引数なしで全部（ファイル単位で並べる）。"
                            "直す → reload → 撃って確かめる → pytest を MCP の中で回すため")
    p.add_argument("pytest_args", nargs=argparse.REMAINDER)

    # compile [excel_file] [--json]（全体コンパイル。check が見ない「呼ばれないマクロの中」まで見る）
    p = sub.add_parser("compile", aliases=["全体コンパイル"],
                       help="VBE の「VBAProject のコンパイル」を外から押す。"
                            "check が見ない“呼ばれないマクロの中”のコンパイルエラーを捕まえる（終了コード 0/1）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="判定を JSON 1行で出力（pass/state/detail）")

    # gate [excel_file] [絞り込み] [--module 名] [--changed] [--timeout 秒] [--json]
    # （関所＝停止条件。開いているブックで check＋全体コンパイル＋test を走らせ PASS/FAIL を終了コード 0/1 で返す）
    p = sub.add_parser("gate", aliases=["関所"],
                       help="関所＝停止条件。開いているブックの中で構文検査＋全体コンパイル＋テストSub一括実行して PASS/FAIL"
                            "（終了コード 0/1）。保存はしないが、テストが書き換えたセルは戻らない。テスト0本は FAIL")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module", default=None, help="テストの対象モジュールを限定")
    p.add_argument("--changed", action="store_true",
                   help="前に焼いて（register-addin）から変わったモジュールと、それを呼ぶテストだけ回す（2026-10-29）")
    p.add_argument("--addins", action="store_true",
                   help="写しで回していた頃の引数（2026-10-29 から開いているブックで回すので、付けても同じ）")
    p.add_argument("--timeout", dest="timeout", default=120,
                   help="制限時間（秒・既定 120）。過ぎたら待つのをやめて FAIL。マクロ自体は止められない"
                        "（VBA が応答する状態でだけ効く。Do: Loop の密なループには効かない）")
    p.add_argument("--auto-dialog", dest="auto_dialog", default=None,
                   help="テスト中に出るMsgBox等を自動応答 ok|cancel|yes|no")
    p.add_argument("--input-text", dest="input_text", action="append", default=None,
                   help="テスト中の InputBox にこの値を入れて OK で確定（複数回指定で出た順に1つずつ）")
    p.add_argument("--keep", action="store_true", help="写しで回していた頃の引数（付けても同じ）")
    p.add_argument("--json", action="store_true", help="判定を JSON 1行で出力（pass/reasons/tests…）")

    # replace-module [excel_file] <module_name> <bas_file>
    p = sub.add_parser("replace-module")
    p.add_argument("posargs", nargs="+")
    p.add_argument("--force", action="store_true", dest="force",
                   help="バックアップ失敗時も強行する")

    # import-module <ファイル…> [--book 名] [--replace] [-y]
    p = sub.add_parser("import-module", help="モジュール（.bas/.cls/.frm）を取り込む（--book で名指し可・--replace で置換）")
    p.add_argument("posargs", nargs="+", help="取り込むファイル（.bas/.cls/.frm）")
    p.add_argument("--book", dest="book_opt", default=None, help="対象ブック名（省略時はアクティブブック）")
    p.add_argument("--replace", action="store_true", help="同名モジュールが既にあれば置き換える（置き換え前に控えを取る）")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="バックアップ失敗時も強行する")

    # delete-module [excel_file] <module_name> [-y]
    p = sub.add_parser("delete-module", help="モジュール丸ごと削除（要約表示→確認→バックアップつき）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p.add_argument("--force", action="store_true", dest="force", help="バックアップ失敗時も強行する")

    # export-module [excel_file] <module_name>
    p = sub.add_parser("export-module")
    p.add_argument("posargs", nargs="+")

    # export-all [excel_file] [--dir 出力先] [--check]
    p = sub.add_parser("export-all", help="全モジュールを一括エクスポート（1接続）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--dir", dest="dir_opt", default=None, help="出力先フォルダ（省略時はSCRIPTS）")
    p.add_argument("--check", action="store_true", help="書き出した各ファイルに check-bas 相当の検査をかける")
    p.add_argument("--history", action="store_true",
                   help="_exports/<ブック>/<日時>/ に書き出して前回との差（増えた・消えた・変わった本数）を出す（2026-09-16）")

    # form-to-vba [excel_file] <フォーム名> … UserForm を作成マクロ(.vba)に書き出す
    for _nm in ("form-to-vba", "フォーム書き出し"):
        p = sub.add_parser(_nm, help="UserForm を『VBAだけで組み立て直す作成マクロ』に変換（.frx を持ち歩かずに済む）")
        p.add_argument("posargs", nargs="*")
        p.add_argument("--all", action="store_true", dest="all_opt", help="ブック内の全 UserForm を一括で書き出す")
        p.add_argument("--out", dest="out_opt", default=None, help="出力先（省略時 _<フォーム名>_作成マクロ.vba）")
        p.add_argument("--add", dest="add_opt", default=None, help="書き出したうえで指定モジュールに追加する（例 shu002）")
        p.add_argument("--verify", action="store_true", help="捨てブックで実際に組み立てて元と照合する（元ブックには触らない）")
        p.add_argument("--name", dest="name_opt", default=None, help="作られるフォーム名（省略時は元と同じ）")
        p.add_argument("--sub", dest="sub_opt", default=None, help="作成マクロの名前（省略時 <フォーム名>作成）")
        p.add_argument("--force", action="store_true", help="大文字小文字等の警告があっても強制追加する")
        # 2026-10-30 指示書089の3: 引数の揺れ吸収
        p.add_argument("--png", action="store_true", help="（互換オプション）")
        p.add_argument("--font", dest="font_opt", default=None, help="（互換オプション）")

    # form-inspect [excel_file] <フォーム名> [--json] [--lint]
    for _nm in ("form-inspect", "inspect-form"):
        p = sub.add_parser(_nm, help="UserFormのレイアウト逆解析・全コントロール座標・プロパティ取得（JSON対応）")
        p.add_argument("posargs", nargs="*")
        p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
        p.add_argument("--lint", action="store_true", help="コントロールの重なり・はみ出し・不揃いを機械診断")
        # 2026-10-30 指示書089の3: 引数の揺れ吸収
        p.add_argument("--form", dest="form_opt", default=None, help="フォーム名指定")
        p.add_argument("--png", action="store_true", help="（互換オプション）")
        p.add_argument("--font", dest="font_opt", default=None, help="（互換オプション）")

    # reorder-macro <macro_name> <up|down>
    p = sub.add_parser("reorder-macro")
    p.add_argument("posargs", nargs="+")
    p.add_argument("--force", action="store_true",
                   help="バックアップが取れなくても実行する（未保存の新規ブック等）")

    # --- 目コマンド ---
    # read-range [excel_file] [range ...] [--formula] [--tsv [f]] [--width N] [--json]
    p = sub.add_parser("read-range")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--formula", action="store_true",
                   help="計算結果でなく数式(.Formula)を表示する")
    p.add_argument("--tsv", dest="tsv_out", nargs="?", const="_DEFAULT_", default=None,
                   help="TSVに書き出す（省略時 _last_values.tsv。編集して write-range で書き戻す往復用）")
    p.add_argument("--width", dest="width", default=None,
                   help="列の最大表示幅（既定40。超えた分は…付きで切り詰め）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定。'!'入り・記号入りシート名向け）")

    # read-selection [excel_file] [--formula]
    p = sub.add_parser("read-selection")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--formula", action="store_true",
                   help="計算結果でなく数式(.Formula)を表示する")

    # sheet-info [excel_file] [--preview N] [--fast]
    p = sub.add_parser("sheet-info")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--preview", dest="preview", default=None,
                   help="各シート使用範囲の先頭N行も表示（ブック俯瞰・1接続）")
    p.add_argument("--fast", action="store_true",
                   help="結合セル走査をスキップして高速表示（瞬時にシート構成とサイズのみ確認）")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="このシートだけ表示する")

    # materials [excel_file] [sheet] [--rows N]
    p = sub.add_parser("seiri", aliases=["表の整理"],
                       help="表を直す 1 手目（materials の代わり）：「表の書き方と罫線と列幅をそろえる」マクロと、気づきの汚れ"
                            "（重複行・空行・先頭のゼロ・空白の揺れ・文字の日付・式のずれ）に当たる棚を撃って tidy まで仕上げ、"
                            "残り（エラーセルと式・人の判断が要る気づき・###）だけを出す（2026-09-13・09-25）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--dedupe", action="store_true",
                   help="「全列が同じ重複行を削除する」を必ず撃つ（重複行は気づきから自動で消すので普通は要らない）")
    p = sub.add_parser("register-addin", aliases=["更新登録"],
                       help="前に出ているブックを .xlam に焼き直してアドインに登録し直す（「アドインの更新登録」を、"
                            "焼く先・空のブック・表示中フォームを確かめてから素の Run で撃つ。2026-09-23）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("-y", "--yes", action="store_true", dest="yes",
                   help="空のブックが開いていても撃つ")
    p.add_argument("--no-check", action="store_true", dest="no_check",
                   help="焼く前の先撃ちの照合（問題集を VBA と Python の写しに撃って食い違いを止める）を飛ばす")
    p.add_argument("--no-test", action="store_true", dest="no_test",
                   help="焼く前の gate（テスト Sub を撃つ）を飛ばす")
    p.add_argument("--all-tests", action="store_true", dest="all_tests",
                   help="焼く前の gate でテスト Sub を全部撃つ（既定は前に焼いてから変わったモジュールに関わるテストだけ・2026-10-29）")
    p.add_argument("--why", dest="burn_why", default=None,
                   help="読むべき警告（train の誤爆・当たり先の変化）を読んだうえで焼く理由（台帳に残る・2026-10-28）")
    p = sub.add_parser("shelf",
                       help="棚（表の整理）の目録を1手で返す。--grep 語で絞る（2026-09-23）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--grep", dest="grep", default=None,
                   help="名前・扱う・説明・依頼の語のどれかにこの文字を含むものだけ")
    p.add_argument("--ask", dest="ask", default=None,
                   help="依頼文から撃つマクロを選ぶ（Excelコンボの先撃ちと同じ採点。当たらなければ「棚に無い」）")
    p.add_argument("--check", dest="check", action="store_true",
                   help="棚の当たり方の検査（一般の語・VBA と写しの照合・問題集の横取り・外れた依頼の変化）。棚を足した・語を変えたら撃つ")
    p.add_argument("--misses", dest="misses", action="store_true",
                   help="外れた依頼の集計（2回以上外れた型・試験のブックを除く）。棚を足す候補を見る（2026-10-22）")
    p.add_argument("--days", dest="days", type=int, default=14,
                   help="外れの集計の対象日数（既定 14 日）")
    p.add_argument("--all", dest="all_days", action="store_true",
                   help="外れの集計で全期間を対象にする")
    p.add_argument("--chose", dest="chose", nargs="?", const="", default=None,
                   help="迷った頼みにAIが選んだ答えを記録する（--none でどれでもない・2026-10-22 指示書040）")
    p.add_argument("--none", dest="chose_none", action="store_true",
                   help="どれでもない（AIが手で直した）")
    p.add_argument("--heard", dest="heard", nargs=2, metavar=("誤", "正"), default=None,
                   help="音声入力の聞き違いを学びに残す（例: --heard 産業ごと 3桁ごと --q \"頼みの文\"）。"
                        "違う頼みの文で 2 回以上残ると、下ごしらえが自動で直す（2026-10-23）")
    p.add_argument("--q", dest="heard_q", default="",
                   help="--heard に添える、そのときの頼みの文")
    p.add_argument("--train", dest="train", action="store_true",
                   help="棚を鍛える固定の形（new→freeze→before→sort→export→after→close。引数なしで手順を見る・2026-10-23）")
    p.add_argument("--words", dest="words", default=None,
                   help="棚の頭の語の直しをまとめて試す近道（UTF-8 の TSV: 棚の名前<TAB>元の字<TAB>直した字。"
                        "元の字を +語 にすると依頼の語の末尾に足す）。写しで問題集を全部撃ち比べる。--apply で控え 1 回・保存 1 回で書く（2026-10-29）")
    p.add_argument("--apply", dest="apply", action="store_true",
                   help="--words の直しを書く（悪くなった頼み・一般の語の検査で止まる物があれば書かない）")
    p.add_argument("--try", dest="try_q", action="append", default=None,
                   help="--words で、直す前と後の当たりを見たい頼み（何回でも）")
    p = sub.add_parser("shelf-run",
                       help="棚のマクロを選んで撃つ：対象ブック/シートを前に出し(--sheet)、--select で選んでから"
                            "撃つ。控えを取り、差分（番地:前→後・上限30件＋件数・足された行/列/シート）を返す"
                            "（戻すのは agent --undo。2026-09-23）")
    p.add_argument("posargs", nargs="*", help="[excel_file] <棚のマクロ名>")
    p.add_argument("--select", dest="select", default=None,
                   help="撃つ前に選ぶ範囲（例 A1:D20。カンマで複数 A1:B2,D1:D5）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（省略時はアクティブシート）")
    p.add_argument("--inplace", dest="inplace", action="store_true",
                   help="右側に出力された結果で元の表を直接置き換え、別表を消去する（2026-09-23）。"
                        "結果の式は値にしてから動かす（元の表を消すと、元を指す式が狂うため）")
    p.add_argument("--input-text", dest="input_text", action="append", default=None,
                   help="窓ありのマクロの InputBox にこの値を入れて OK で確定（複数回指定で出た順に1つずつ）")
    p = sub.add_parser("recipe-save",
                       help="AIが業務レシピを保存・更新・削除する（レシピ.tsvに追記・差替。2026-10-22）")
    p.add_argument("posargs", nargs="+", help="<レシピ名> [棚名...]")
    p.add_argument("--delete", action="store_true", help="指定したレシピを削除する")
    p = sub.add_parser("trace",
                       help="式の元をシートをまたいでたどる：番地・式・値の木。範囲は先頭と末尾と件数に畳み、"
                            "循環は印を付けて止める。何も書き換えない（2026-09-23）")
    p.add_argument("posargs", nargs="*", help="[excel_file] <セル（シート名!A1 も可）>")
    p.add_argument("--depth", dest="depth", default=None, help="たどる深さ（既定3）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（省略時はアクティブシート）")
    p = sub.add_parser("materials",
                       help="先回り材料：1シートの使用範囲・値（小さい表は全体）・結合・テーブル・名前・"
                            "数式の型・エラー・図形・###・列幅を1回で出し、仕事の時計を押す（手を動かす前に見る）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--rows", dest="rows", default=None,
                   help="先頭に見せる行数（既定5。省略時、40行×30列までの表は全体を出す）")
    p.add_argument("--full", action="store_true",
                   help="200行×30列までの表は全体を出す（エージェント・採点係が使う。読み直しの往復を無くす）")
    p.add_argument("--no-values", dest="no_values", action="store_true",
                   help="値を出さず型だけ（数・文・日・式→型）。no-values on の間はいつもこれ（2026-10-01）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（posargでも可。省略時はアクティブシート）")

    # snapshot [excel_file] [sheet] [--out file] [--sheet NAME] [--max-rows N]
    p = sub.add_parser("snapshot",
                       help="ブック(または1シート)を意味構造JSONに畳む＝開いたままブックLMの下ごしらえ")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--out", dest="out_opt", default=None,
                   help="出力JSONパス（省略時は _last_snapshot.json）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（1シートだけ畳む。posargでも可）")
    p.add_argument("--max-rows", dest="max_rows", default=None,
                   help="1シートあたりのセル読み込み行上限（既定5000。超過は打ち切り注記）")
    p.add_argument("--no-format", dest="no_format", action="store_true",
                   help="書式を採らない（速いが、書式が消えても snapshot-diff で気づけない）")

    # snapshot-diff <before.json> [after.json] [--max N]
    p = sub.add_parser("snapshot-diff",
                       help="2つのsnapshot JSONを比較＝前後差分の検分（COM不要）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--max", dest="max_opt", default=None,
                   help="1分類あたりの表示件数上限（既定20。超過は件数のみ表示）")

    # wiring [excel_file] [--json]
    p = sub.add_parser("wiring", aliases=["配線図"],
                       help="ボタン⇔マクロの配線図（OnAction一覧＋行き先のないボタン検出）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true",
                   help="JSON形式で出力（機械処理用）")

    # screenshot [excel_file] [range] [--out file]
    p = sub.add_parser("screenshot")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--out", dest="out_opt", default=None,
                   help="出力PNGパス（省略時は _last_view.png）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（範囲を省くとそのシートの使用範囲）")

    # --- 手コマンド (シートの編集・整形・構造操作) ---
    # write-range [excel_file] <range> [値] [--tsv file]
    p = sub.add_parser("write-range")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--tsv", dest="tsv_opt", default=None,
                   help="グリッドを読み込むTSVファイル（省略時は _last_values.tsv）")
    p.add_argument("--raw", action="store_true",
                   help="数値変換せず文字列として書き込む（セル書式を文字列にする。'007'等の先頭ゼロ保持）")
    p.add_argument("--append", action="store_true",
                   help="使用範囲の最終行の次に書く（rangeは「シート名!列文字」。ログ追記用）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")
    p.add_argument("--show", action="store_true",
                   help="書いた直後に、その範囲の見え方（画面の文字・###）を読み戻す")

    # write-cells [excel_file] <セル> <値> [<セル> <値> ...] [--tsv file] [--raw] [--sheet] [--show]
    p = sub.add_parser("write-cells",
                       help="飛び飛びのセルを1回で書く（セル 値 セル 値 …／--tsv は「セル<TAB>値」を1行1セル）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--tsv", dest="tsv_opt", default=None,
                   help="「セル<TAB>値」を1行1セルで並べたTSV（値にスペースや引用符があるとき）")
    p.add_argument("--raw", action="store_true",
                   help="数値変換せず文字列として書き込む（セル書式を文字列にする。'007'等の先頭ゼロ保持）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（セル番地と分離指定）")
    p.add_argument("--show", action="store_true",
                   help="書いた各セルの見え方（画面の文字・###）を読み戻す")

    # clear-range [excel_file] <range> [--contents|--formats|--all]
    p = sub.add_parser("clear-range")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--contents", action="store_true", help="値のみクリア")
    p.add_argument("--formats", action="store_true", help="書式のみクリア")
    p.add_argument("--all", action="store_true", help="すべてクリア（既定）")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="シート名だけの指定（使用範囲全域）を許可する")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")

    # format-range [excel_file] <range> [書式オプション...]
    p = sub.add_parser("format-range", aliases=["format"])
    p.add_argument("posargs", nargs="*")
    p.add_argument("--font")
    p.add_argument("--size")
    p.add_argument("--bold", action="store_true")
    p.add_argument("--unbold", action="store_true")
    p.add_argument("--italic", action="store_true")
    p.add_argument("--plain", action="store_true", help="斜体・下線・取り消し線を外す")
    p.add_argument("--color")
    p.add_argument("--bg")
    p.add_argument("--number-format", "--numfmt", dest="number_format")
    p.add_argument("--align", choices=['left', 'center', 'right', 'fill', 'justify'])
    p.add_argument("--valign", choices=['top', 'center', 'bottom'])
    p.add_argument("--wrap", action="store_true")
    p.add_argument("--border", choices=['thin', 'medium', 'thick', 'hairline', 'none'])
    p.add_argument("--col-width", dest="col_width")
    p.add_argument("--row-height", dest="row_height")
    p.add_argument("--merge", action="store_true")
    p.add_argument("--unmerge", action="store_true")
    p.add_argument("--autofit", action="store_true")
    p.add_argument("--lock", action="store_true", help="セルをロック（sheet protect 時に有効）")
    p.add_argument("--unlock", action="store_true", help="セルのロック解除（保護中も編集可に）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="シート名だけの指定（使用範囲全域）を許可する")
    p.add_argument("--show", action="store_true",
                   help="適用後の見え方（画面の文字・###）を読み戻す")

    # tidy [excel_file] <範囲|セル> [--header-from セル] [--bg 色] [--no-header] [--no-border] [--no-col-format] [--no-autofit]
    p = sub.add_parser("tidy",
                       help="表の書き方と罫線と列幅をそろえる（見出し書式・罫線・番号列は左寄せ・数値列は#,##0・列幅の自動調整）"
                            "→ 見え方と経過秒を読み戻す。範囲は複数可、セル1つなら表全体")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--header-from", dest="header_from", default=None,
                   help="見出し行の書式をこのセルから複写する（省略時は表の左上が見出しの体裁ならそれを行全体へ複写）")
    p.add_argument("--bg", default=None, help="見出しの背景色 #RRGGBB（既定 #DDEBF7）")
    p.add_argument("--no-header", dest="no_header", action="store_true", help="見出し行を触らない")
    p.add_argument("--no-border", dest="no_border", action="store_true", help="罫線を引かない")
    p.add_argument("--no-col-format", dest="no_col_format", action="store_true",
                   help="列の型に合わせた寄せ・表示形式（番号列は左寄せ・数値列は#,##0）を当てない")
    p.add_argument("--no-autofit", dest="no_autofit", action="store_true", help="列幅を触らない")
    p.add_argument("--min-width", dest="min_width", default=None, help="列幅の下限（既定6）")
    p.add_argument("--max-width", dest="max_width", default=None, help="列幅の上限（既定60）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")

    # clean-table [excel_file] [範囲|セル]（2026-09-08・AI を使わない掃除）
    p = sub.add_parser("clean-table",
                       help="表を掃除する（AI なし・数秒）: 空白の全角半角と連続・半角カナ→全角・全角英数→半角・"
                            "文字の日付→日付・日付の表示形式・tidy。重複行は --delete-dups のときだけ消す。"
                            "空欄は埋めず番地で報告。範囲を省くと見出し行から広がる表")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="対象シート名")
    p.add_argument("--delete-dups", dest="delete_dups", action="store_true",
                   help="完全に重複している行を削除する（承認の言葉に当たる。既定は報告だけ）")
    p.add_argument("--no-tidy", dest="no_tidy", action="store_true", help="仕上げの tidy を当てない")

    # audit [excel_file] <範囲|セル> …（2026-09-04・仕上げ検査）
    p = sub.add_parser("audit",
                       help="表の見た目を検査する（見出し・罫線・列の型・列幅・空の見出し）。"
                            "値の正しさは見ない。指摘0件なら合格。範囲は複数可、セル1つなら表全体")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")

    # diagnose [excel_file] [範囲|セル] [--sheet] [--json]
    p = sub.add_parser("diagnose", aliases=["データ診断", "formula-lint"],
                       help="表・シートの数式＆データ総合診断（集計漏れ・定数直書き・非一貫数式・隠れ空白・外れ値検知）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="対象シート名")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--fix", action="store_true", help="隠れ空白の除去と文字列の数字の数値化を書き戻す（-y 必須・先頭ゼロと数式のセルは触らない・集計漏れは提案だけ）")
    p.add_argument("-y", "--yes", action="store_true", help="--fix の承認（依頼に承認の語があるときだけ）")
    p.add_argument("--html", dest="html_out", default=None, nargs="?", const="default", help="診断結果を美麗な単一HTMLレポートとして書き出す")

    # style-map [excel_file] [範囲|セル] [--sheet] [--json]
    p = sub.add_parser("style-map", aliases=["書式マップ"],
                       help="表・シートの視覚レイアウト＆書式マップ（背景色・フォント・二重罫線・複合見出しツリー）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="対象シート名")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # build-sheet [excel_file] [設計図.json] [--overwrite] [--dry-run] [--sample]（2026-09-03・作る犬）
    p = sub.add_parser("build-sheet",
                       help="設計図（JSON）からシートを一枚組み上げる（見出し・数式・合計行・書式・枠固定・"
                            "入力規則・テーブル・名前定義・条件付き書式・印刷設定→tidy→読み戻し）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--overwrite", action="store_true",
                   help="同名シートに中身があっても消して組み直す（既定は止まる）")
    p.add_argument("--dry-run", dest="dry_run", action="store_true",
                   help="計画（番地・数式・仕上げ）だけ表示して Excel に触らない")
    p.add_argument("--sample", action="store_true",
                   help="設計図の例を _last_sheet_spec.json に書き出す")
    p.add_argument("--ask", default=None,
                   help="依頼文を渡して AI に設計図を 1 回書かせてから組み上げる（GEMINI_API_KEY / ANTHROPIC_API_KEY）")
    p.add_argument("--ai", default=None, help="設計図を書かせる先: claude-code（既定・ヘッドレスの Claude Code・鍵なし）| gemini | claude（API 鍵）")
    p.add_argument("--model", default=None, help="モデル名（既定 claude-code=sonnet / gemini-3.7-flash / claude-haiku-4-5-20251001。gemini で始まる名前なら --ai 省略時も gemini）")
    p.add_argument("--new-book", dest="new_book", action="store_true",
                   help="まっさらな新しいブックに組み上げる（訓練場。人のブックに触らない）")

    p.add_argument("--recipes", action="store_true", help="手順書（帳票の型）の一覧")
    p.add_argument("--recipe", default=None, help="手順書の名前で組み上げる（名簿・備品台帳・月次集計表・請求明細・出勤簿）")
    p.add_argument("--fire", action="store_true",
                   help="手順書の自動実射: まっさらなブックに全部（または名指しのもの）を組んで検査し、保存せず閉じる")

    # form-build [excel_file] [設計図.json] [--png] [--stub] [--launcher モジュール] [--dry-run] [--sample]
        # form-survey [excel_file]
    p = sub.add_parser("form-survey", help="秀コンボなどのフォームを集計してテーマ仕様を導出する")
    p.add_argument("posargs", nargs="*")

        # form-lint [excel_file] <form_name>
    p = sub.add_parser("form-lint", help="UserForm の見た目検査（重なり・はみ出し・字切れ・コントラスト比）")
    p.add_argument("posargs", nargs="*", help="[excel_file] form_name")

        # form-set [form_name] 部品名=値 ...
    p = sub.add_parser("form-set", help="表示中のフォームの欄に値を入れる（form-set [form] name=val ...）")
    p.add_argument("posargs", nargs="*", help="[form_name] key=val ...")

        # form-from-table [table|range] [--name フォーム名] [--build] [--png] [--dry-run]
        # create-sample-table
    p = sub.add_parser("create-sample-table", help="検証用の汚れた表（10列）を捨てブックに作成する")
    p.add_argument("posargs", nargs="*")

    p = sub.add_parser("form-from-table", help="表の見出しと中身から入力フォームの設計図を作る（--build で構築）")
    p.add_argument("posargs", nargs="*", help="[table_name | range]")
    p.add_argument("--name", default=None, help="生成するフォーム名")
    p.add_argument("--build", action="store_true", help="続けて form-build でフォームを組む")
    p.add_argument("--list", dest="list_flag", action="store_true", help="一覧と検索のフォームを組む")
    p.add_argument("--test", dest="test_flag", action="store_true", help="組んだ直後に台本を作って form-test を実行")
    p.add_argument("--png", action="store_true", help="実機画像を撮影して保存")
    p.add_argument("--dry-run", dest="dry_run", action="store_true", help="Excel に触らずプレビューのみ")

    # HTML のフォーム（2026-12-18）: 部品・表から作る・写真・本物の窓で通す
    p = sub.add_parser("html-form-module", help="HTMLフォームの部品（VBA の HtmlForm）を入れる・新しくする（--html なしでも雛形を置く）")
    p.add_argument("posargs", nargs="*", help="[部品の script を新しくする HTML ...]")
    p = sub.add_parser("html-form-from-userform", help="今ある UserForm の配置から、同じ並びの HTML と開くマクロを作る")
    p.add_argument("posargs", nargs="*", help="<フォーム名>")
    p.add_argument("--name", default=None, help="名前（既定はフォーム名）")
    p.add_argument("--ask", action="append", default=[], help="開いたまま Excel に頼むボタンの名前（何度でも）")
    p.add_argument("--resident", action="store_true", help="常駐（モードレス）: 窓を開いたまま Excel も使える。閉じる以外のボタンは全部開いたまま頼む")
    p.add_argument("--overwrite", action="store_true", help="同じ名前の HTML を作り直す（控えを取る）")
    p.add_argument("--theme", default=None, help="見た目のテーマ: standard（元の UserForm に寄せた見た目）・compact（こんもりと詰める）・calm（落ち着いた配色）・large（見やすさ重視・文字と欄を大きめ）")
    p.add_argument("--png", action="store_true", help="作った画面を写真に")
    p.add_argument("--test", dest="test_flag", action="store_true", help="続けて html-form-test で決定まで通す")
    p.add_argument("--with-modules", dest="with_modules", action="store_true",
                   help="元のブックにだけある、写した手続きが使うモジュール（それが使う物も）を一緒に写す")
    p = sub.add_parser("html-form-check", help="UserForm を HTML に置き直し・写真・本物の窓で決定までを 1 回で（名前=値 は写真と試しの両方に入る）")
    p.add_argument("posargs", nargs="*", help="<フォーム名> [名前=値 ...]（名前=値 は --name などのオプションより前に置く）")
    p.add_argument("--name", default=None, help="名前（既定はフォーム名）")
    p.add_argument("--ask", action="append", default=[], help="決定の前に開いたまま Excel に頼む物をこの順で押す（html-form-test と同じ）")
    p.add_argument("--stay", action="append", default=[], help="開いたまま頼むボタンにする名前（html-form-from-userform の --ask）")
    p.add_argument("--resident", action="store_true", help="常駐（モードレス）")
    p.add_argument("--with-modules", dest="with_modules", action="store_true", help="元のブックにだけあるモジュールも一緒に写す")
    p.add_argument("--theme", default=None, help="見た目のテーマ: standard・compact・calm・large（html-form-from-userform と同じ）")
    p.add_argument("--cancel", action="store_true", help="決定でなくキャンセルを押す")
    p.add_argument("--keep", action="store_true", help="変わったセルを戻さずに残す")
    p = sub.add_parser("html-form-from-table", help="表の見出しと中身から HTML の入力フォームと 1 行足すマクロを作る")
    p.add_argument("posargs", nargs="*", help="[table_name | range]")
    p.add_argument("--name", default=None, help="フォームの名前（既定はテーブル名かシート名）")
    p.add_argument("--overwrite", action="store_true", help="同じ名前の HTML があれば控えを取って作り直す")
    p.add_argument("--png", action="store_true", help="作った画面を写真にする")
    p.add_argument("--test", dest="test_flag", action="store_true", help="作った直後に html-form-test で通す")
    p = sub.add_parser("html-form-shot", help="HTML フォームを写真にする（名前=値 で中身を入れて撮れる）")
    p.add_argument("posargs", nargs="*", help="html [名前=値 ...]")
    p.add_argument("--out", dest="out_opt", default=None, help="写真の置き場")
    p = sub.add_parser("html-form-test", help="マクロを本物の窓で走らせ、渡した値で決定まで通して変わったセルを返す（既定は戻す）")
    p.add_argument("posargs", nargs="*", help="マクロ名 [名前=値 ...]")
    p.add_argument("--cancel", action="store_true", help="決定でなくキャンセルを押す")
    p.add_argument("--keep", action="store_true", help="変わったセルを戻さずに残す")
    p.add_argument("--ask", action="append", default=[], help="決定の前に、開いたまま Excel に頼むボタン（data-ask）をこの順で押す（何度でも）")
    p.add_argument("--auto-dialog", dest="auto_dialog", default=None,
                   help="窓の先で出る MsgBox に答える ok|cancel|yes|no（既定はキャンセル側で自動解除）")
    p.add_argument("--input-text", dest="input_text", action="append", default=None,
                   help="窓の先で出る入力欄つきの窓（InputBox・ファイル選択のファイル名）にこの値を入れて確定（複数回指定で出た順）")
    # VBA ターボ・エンジン（2026-12-20）: WebView2 専用・一から設計（クリップボード・一時ファイル・待ち表示ゼロ）
    p = sub.add_parser("turbo-module", help="VBA ターボ基盤（TurboWV2）をブックに入れる・更新する（64bit Excel 専用）")
    p.add_argument("posargs", nargs="*")
    p = sub.add_parser("turbo-apply", help="直した TurboWV2 を開いているブックへ 1 手で入れる（控え→部品→全体コンパイル→保存→全部の画面を 1 枚の写真に）。窓は出さない")
    p.add_argument("posargs", nargs="*", help="[ブック名]（省略時はアクティブ）")
    p.add_argument("--shot-only", action="store_true", help="何も書かず、画面の写真だけ撮る")
    p.add_argument("--if-turbo", action="store_true", help="TurboWV2 を持つブックだけ（無ければ何もしない・入れない）")
    p.add_argument("--no-save", action="store_true", help="保存しない")
    p = sub.add_parser("turbo-from-userform", help="UserForm を VBA ターボ（WebView2 専用・開いたまま統一イベント）へ変換する")
    p.add_argument("posargs", nargs="*", help="<フォーム名>")
    p.add_argument("--name", default=None, help="出力名（既定はフォーム名）")
    p.add_argument("--resident", action="store_true", help="常駐（モードレス）で開く")
    p.add_argument("--with-modules", dest="with_modules", action="store_true", help="元ブック専用の依存モジュールも一緒に写す")
    p.add_argument("--overwrite", action="store_true", help="既存の HTML を上書き（控えを取る）")
    p.add_argument("--embed", action="store_true", help="画面（HTML）をファイルに出さず、モジュールの中に持たせる")
    p.add_argument("--folder", default=None, help="画面に見せる専用のフォルダ（ブックの隣の名前か C:\\ からの場所）。画面からファイルを読める・大きい画面も開ける")
    p.add_argument("--theme", default=None, help="見た目のテーマ（standard/compact/calm/dark/modern/blue/wine/green/purple/brown/cream/orange/gray）")
    p.add_argument("--clean-text", dest="clean_text", action="store_true", default=None, help="和文文字間の装飾スペース（例: 確　定 → 確定）を自動整形する")
    p.add_argument("--no-clean-text", dest="clean_text", action="store_false", help="装飾スペースの自動整形を無効にする")
    p.add_argument("--align", action="store_true", help="同一行・同列の1〜3ptガタつきとボタンサイズ差を自動整列する")
    p.add_argument("--pad", type=int, default=0, help="フォーム外周に呼吸の余白(px)を追加する")
    p.add_argument("--font-up", dest="font_up", type=float, default=0, help="字を N ポイント大きく見せる（部品の大きさは変えない・切れる物だけ入る所まで）")
    p.add_argument("--png", action="store_true", help="変換直後に実窓を描画して写真を撮り、はみ出しを検査する")
    p.add_argument("--test", dest="test_flag", action="store_true", help="変換直後に本物の WebView2 窓で実機テストする")
    p.add_argument("--keep-callers", dest="keep_callers", action="store_true", help="フォームを呼んでいる側（フォーム名.Show など）は書き換えない")
    p = sub.add_parser("turbo-merge", help="変換済みのブックの標準モジュールを、写しの上で減らす（窓の TB_… を TB_フォーム 1 本に・元の UserForm を外す・--join で人のマクロも）")
    p.add_argument("posargs", nargs="*", help="[変換済みのブック]（省略は今のブック。保存してある中身を写す）")
    p.add_argument("--out", dest="out_opt", default=None, help="写しの名前（既定は 元の名前_まとめ）")
    p.add_argument("--join", default=None, help="人のマクロのモジュールもまとめる: まとめ先=元のモジュール,元のモジュール（何組もあれば ; で区切る）")
    p.add_argument("--overwrite", action="store_true", help="前に作った写しを作り直す")
    p.add_argument("--no-png", dest="no_png", action="store_true", help="写真を撮らない")
    p = sub.add_parser("turbo-book", help="ブック 1 冊の UserForm を、写しの上でまとめて VBA ターボへ変換する（元のブックと使っている Excel には触らない・全部の窓の写真つき）")
    p.add_argument("--keep-modules", dest="keep_modules", action="store_true", help="窓のモジュールを 1 本にまとめず、元の UserForm も残す")
    p.add_argument("posargs", nargs="*", help="[元のブック]（省略は今のブック。保存してある中身を写す）")
    p.add_argument("--out", dest="out_opt", default=None, help="写しの名前（既定は 元の名前_ターボ）")
    p.add_argument("--theme", default=None, help="見た目のテーマ（standard/compact/calm/dark/modern/blue/wine/green/purple/brown/cream/orange/gray）")
    p.add_argument("--align", action="store_true", help="同一行・同列の1〜3ptガタつきとボタンサイズ差を自動整列する")
    p.add_argument("--font-up", dest="font_up", type=float, default=0, help="字を N ポイント大きく見せる")
    p.add_argument("--overwrite", action="store_true", help="前に作った写しを作り直す")
    p.add_argument("--no-png", dest="no_png", action="store_true", help="写真を撮らない")
    p = sub.add_parser("turbo-estimate", help="UserForm もブックも変えずに、変換で通らない行・理由・直し方を 1 枚で返す（変換の見積もり）")
    p.add_argument("posargs", nargs="*", help="<フォーム名>")
    p.add_argument("--resident", action="store_true", help="常駐（モードレス）で開く形で見積もる")
    p = sub.add_parser("turbo-from-table", help="表から、検索・追加・修正ができる HTML フォーム（VBA ターボ）を作る")
    p.add_argument("posargs", nargs="*", help="[テーブル名|範囲|シート!範囲]（省略は選んでいるセルの表）")
    p.add_argument("--name", default=None, help="出力名（既定はテーブル名かシート名）")
    p.add_argument("--theme", default=None, help="見た目のテーマ（既定は blue。standard/compact/calm/dark/modern/wine/green/purple/brown/cream/orange/gray）")
    p.add_argument("--resident", action="store_true", help="常駐（モードレス）で開く")
    p.add_argument("--overwrite", action="store_true", help="既存の HTML を上書き（控えを取る）")
    p.add_argument("--embed", action="store_true", help="画面（HTML）をファイルに出さず、モジュールの中に持たせる")
    p.add_argument("--folder", default=None, help="画面に見せる専用のフォルダ（ブックの隣の名前か C:\\ からの場所）。画面からファイルを読める・大きい画面も開ける")
    p.add_argument("--png", action="store_true", help="作った直後に実窓を撮影してはみ出しを検査する")
    p.add_argument("--test", dest="test_flag", action="store_true", help="作った直後に本物の WebView2 窓で開け閉めを試す")
    p = sub.add_parser("turbo-analyze", help="表から、触れる分析画面（グラフと明細が連動し、直した数がシートに入る）を作る")
    p.add_argument("posargs", nargs="*", help="[テーブル名|範囲|シート!範囲]（省略は選んでいるセルの表）")
    p.add_argument("--name", default=None, help="出力名（既定はテーブル名かシート名）")
    p.add_argument("--date", default=None, help="時系列に使う日付の見出し（既定は自動）")
    p.add_argument("--value", default=None, help="見る数の見出し（既定は自動。金額・数量など）")
    p.add_argument("--by", default=None, help="分け方の見出しをカンマ区切りで 3 つまで（棒,縦,横。既定は自動）")
    p.add_argument("--button", action="store_true", help="表の右上に、画面を開くボタンを置く")
    p.add_argument("--overwrite", action="store_true", help="前に作った画面を作り直す（控えを取る）")
    p.add_argument("--png", action="store_true", help="作った直後に実窓を撮影する")
    p = sub.add_parser("turbo-calendar", help="予定の表から、つかんで動かせるカレンダー（動かすとシートの日付が変わる）を作る")
    p.add_argument("posargs", nargs="*", help="[テーブル名|範囲|シート!範囲]（省略は選んでいるセルの表）")
    p.add_argument("--name", default=None, help="出力名（既定はテーブル名かシート名）")
    p.add_argument("--title", default=None, help="予定の名前にする見出し（既定は自動。予定・件名・工事名など）")
    p.add_argument("--start", default=None, help="開始日（1 日だけの予定なら、その日付）の見出し（既定は自動）")
    p.add_argument("--end", default=None, help="終了日の見出し（既定は自動。使わないなら「なし」）")
    p.add_argument("--who", default=None, help="担当の見出し（既定は自動。使わないなら「なし」）")
    p.add_argument("--kind", default=None, help="色分けに使う見出し（既定は自動。使わないなら「なし」）")
    p.add_argument("--button", action="store_true", help="表の右上に、カレンダーを開くボタンを置く")
    p.add_argument("--overwrite", action="store_true", help="前に作ったカレンダーを作り直す（控えを取る）")
    p.add_argument("--png", action="store_true", help="作った直後に実窓を撮影する")
    p = sub.add_parser("turbo-map", help="秋田県の市町村の表から、色ぬり地図を作る")
    p.add_argument("posargs", nargs="*", help="[テーブル名|範囲|シート!範囲]（省略は選んでいるセルの表）")
    p.add_argument("--name", default=None, help="出力名（既定はテーブル名かシート名）")
    p.add_argument("--button", action="store_true", help="表の右上に、地図を開くボタンを置く")
    p.add_argument("--overwrite", action="store_true", help="前に作った地図を作り直す（控えを取る）")
    p.add_argument("--png", action="store_true", help="作った直後に実窓を撮影する")
    p = sub.add_parser("turbo-shift", help="シフト表を画面で組む（自動で組むボタンつき）。今ある表を使うか、--people で新しく作る")
    p.add_argument("posargs", nargs="*", help="[シート名|シート!範囲]（省略は今のシート。日付が横・名前が縦の表）")
    p.add_argument("--people", default=None, help="新しく作るときの名前（カンマ区切り）か人数")
    p.add_argument("--month", default=None, help="何年何月か（2027-1。新しく作るときの既定は来月）")
    p.add_argument("--kinds", default=None, help="勤務の字を早い順に（早,遅,夜*。* は次の日が休み。既定は表の中身から）")
    p.add_argument("--need", default=None, help="1 日に要る人数を勤務の順に、平日/土日祝 で（3/2,3/2,2/2）")
    p.add_argument("--rest", default=None, help="休みの字（既定は表の中身から。無ければ 休）")
    p.add_argument("--max", type=int, default=None, help="連勤は何日まで（既定 5）")
    p.add_argument("--off", type=int, default=None, help="休みは何日以上（既定は土日の日数）")
    p.add_argument("--name", default=None, help="出力名（既定はシート名）")
    p.add_argument("--button", action="store_true", help="表の右上に、画面を開くボタンを置く")
    p.add_argument("--overwrite", action="store_true", help="前に作った画面を作り直す（控えを取る。決まりのシートの中身は残す）")
    p.add_argument("--png", action="store_true", help="作った直後に実窓を撮影する")
    p = sub.add_parser("turbo-build", help="設計図 JSON からモダン HTML フォーム（Flex/Grid・CSS変数・UXフィードバック内蔵）を直接生成する")
    p.add_argument("posargs", nargs="*", help="<設計図.json>（--sample 時は出力先.json）")
    p.add_argument("--sample", action="store_true", help="設計図 JSON のサンプルを書き出す")
    p.add_argument("--template", default="split", choices=["split", "grid", "stack", "sidebar", "wizard"], help="--sample で出力する業務テンプレート種別")
    p.add_argument("--name", default=None, help="出力名（既定は設計図の name）")
    p.add_argument("--theme", default=None, help="見た目のテーマ（standard/compact/calm/dark/modern/blue/wine/green/purple/brown/cream/orange/gray）")
    p.add_argument("--resident", action="store_true", help="常駐（モードレス）で開く")
    p.add_argument("--overwrite", action="store_true", help="既存の HTML を上書き（控えを取る）")
    p.add_argument("--embed", action="store_true", help="画面（HTML）をファイルに出さず、モジュールの中に持たせる")
    p.add_argument("--folder", default=None, help="画面に見せる専用のフォルダ（ブックの隣の名前か C:\\ からの場所）。画面からファイルを読める・大きい画面も開ける")
    p.add_argument("--png", action="store_true", help="生成直後に実窓を撮影してはみ出しを検査する")
    p.add_argument("--test", dest="test_flag", action="store_true", help="生成直後に本物の WebView2 窓で実機テストする")
    p = sub.add_parser("turbo-palette", help="1 フォームを複数テーマで一括撮影し、比較シート PNG と WCAG 監査一覧を生成する")
    p.add_argument("posargs", nargs="*", help="<フォーム名|設計図.json>")
    p.add_argument("--name", default=None, help="出力名（既定は対象名）")
    p.add_argument("--themes", default=None, help="カンマ区切りのテーマ名（既定: blue,wine,green,purple,brown,cream,dark）")
    p.add_argument("--out", dest="out_opt", default=None, help="比較シート PNG の保存先（省略時 _turbo_palette.png）")
    p.add_argument("--cols", type=int, default=3, help="比較シートの横列数（既定 3）")
    p.add_argument("--with-modules", dest="with_modules", action="store_true", help="元ブック専用の依存モジュールも一緒に写す")
    p.add_argument("--clean-text", dest="clean_text", action="store_true", default=None, help="和文文字間の装飾スペースを自動整形する")
    p.add_argument("--no-clean-text", dest="clean_text", action="store_false", help="装飾スペースの自動整形を無効にする")
    p.add_argument("--align", action="store_true", help="1〜3ptガタつきを自動整列する")
    p.add_argument("--pad", type=int, default=0, help="フォーム外周に呼吸の余白(px)を追加する")
    p.add_argument("--font-up", dest="font_up", type=float, default=0, help="字を N ポイント大きく見せる（部品の大きさは変えない・切れる物だけ入る所まで）")
    p = sub.add_parser("turbo-look", help="いま開いているターボの窓を、開いたまま文字で読む（読むだけ。--png で写真も）")
    p.add_argument("--png", action="store_true", help="写真も撮る（色・配置・字切れなど、見た目を確かめるとき）")
    p.add_argument("--full", action="store_true", help="長い文も切らずに全部返す")
    p.add_argument("--out", dest="out_opt", default=None, help="写真の保存先（付けると写真も撮る。省略時 _last_turbo_look.png。2 枚目からは _2 が付く）")
    p = sub.add_parser("turbo-shot", help="本物の WebView2 窓を描画・撮影し、はみ出し・DPI 整合を実測検査する")
    p.add_argument("posargs", nargs="*", help="<フォーム名またはマクロ名>")
    p.add_argument("--out", dest="out_opt", default=None, help="画像の保存先（省略時 _last_turbo.png）")
    p = sub.add_parser("turbo-test", help="本物の WebView2 窓で実機操作・子モーダル＆フォーカス復帰・2回目速度・クリップボード保護を検証する")
    p.add_argument("posargs", nargs="*", help="<フォーム名|マクロ名|台本.json>")
    p.add_argument("--set", dest="set_vals", action="append", default=[], help="欄=値 を反映")
    p.add_argument("--click", action="append", default=[], help="クリックするコントロール名（複数可）")
    p.add_argument("--rclick", action="append", default=[], help="右クリックするコントロール名（ListBox は 欄:行番号 可）")
    p.add_argument("--key", action="append", default=[], help="欄:キー で KeyDown 発火（例 ListBox1:40 / ListBox1:ArrowDown）")
    p.add_argument("--child", action="append", default=[], help="子モーダルを開くボタン名（:閉じるボタン名 可）を指定し親ロック＆復帰まで検証")
    p.add_argument("--expect-vbe", dest="expect_vbe", action="store_true", help="終了後に VBE が前面表示されることを検証")
    p.add_argument("--strict", action="store_true", help="見た目監査（重なり・字切れ・コントラスト比等）の注意項目も FAIL 扱いにする")
    p.add_argument("--no-reuse", dest="no_reuse", action="store_true", help="2回目再利用計測を省いて高速検証する")
    p.add_argument("--out", dest="out_opt", default=None, help="撮影PNGの保存先（指定時のみ撮影）")
    p.add_argument("--keep", action="store_true", help="変更されたセルを復元せず残す")
    p = sub.add_parser("book-fix", help="閉じているブックを写しの上で直し、動かして試し、全部通ったときだけ本物に入れる（台本 JSON 1 つ・控えつき）")
    p.add_argument("posargs", nargs="*", help="<直し.json>（省くと書き方が出る）")
    p.add_argument("--apply", action="store_true", help="試しが全部通ったら本物に入れる（既定は試すだけ）")
    p = sub.add_parser("macro-try", help="ブックの写しを別の Excel で開き、マクロを動かして、変わったセル・出来たファイル・知らせの文・窓の写真を見る（直さない・本物には触らない）")
    p.add_argument("posargs", nargs="*", help="<ブック> <マクロ名…> か <試し.json>（省くと書き方が出る）")
    p.add_argument("--table", nargs="?", const="sample", default=None, help="見本の表を前に出して動かす（ブックの道を書けば、その写し）")
    p = sub.add_parser("turbo-try", help="閉じているターボのブックを別の Excel で開き、台本 JSON のとおりに窓を動かして確かめる（マウス・キー・投げ込み・待ち・写真・出来たブックの中身）")
    p.add_argument("posargs", nargs="*", help="<台本.json>（省くと書き方が出る）")
    p = sub.add_parser("turbo-check", help="UserForm 変換 → 全体コンパイル → 実窓撮影＆はみ出し検査 → 子モーダル＆フォーカス復帰＆再利用速度を一括実行")
    p.add_argument("--folder", default=None, help="画面に見せる専用のフォルダ（ブックの隣の名前か C:\\ からの場所）")
    p.add_argument("posargs", nargs="*", help="<フォーム名>")
    p.add_argument("--name", default=None, help="出力名（既定はフォーム名）")
    p.add_argument("--resident", action="store_true", help="常駐（モードレス）で開く")
    p.add_argument("--with-modules", dest="with_modules", action="store_true", help="元ブック専用の依存モジュールも一緒に写す")
    p.add_argument("--theme", default=None, help="見た目のテーマ（standard/compact/calm/dark/modern/blue/wine/green/purple/brown/cream/orange/gray）")
    p.add_argument("--clean-text", dest="clean_text", action="store_true", default=None, help="和文文字間の装飾スペースを自動整形する")
    p.add_argument("--no-clean-text", dest="clean_text", action="store_false", help="装飾スペースの自動整形を無効にする")
    p.add_argument("--align", action="store_true", help="1〜3ptガタつきを自動整列する")
    p.add_argument("--pad", type=int, default=0, help="フォーム外周に呼吸の余白(px)を追加する")
    p.add_argument("--font-up", dest="font_up", type=float, default=0, help="字を N ポイント大きく見せる（部品の大きさは変えない・切れる物だけ入る所まで）")
    p.add_argument("--out", dest="out_opt", default=None, help="画像の保存先（省略時 _last_turbo.png）")
    p.add_argument("--set", dest="set_vals", action="append", default=[], help="欄=値 を反映")
    p.add_argument("--click", action="append", default=[], help="クリックするコントロール名（複数可）")
    p.add_argument("--rclick", action="append", default=[], help="右クリックするコントロール名")
    p.add_argument("--key", action="append", default=[], help="欄:キー で KeyDown 発火")
    p.add_argument("--child", action="append", default=[], help="子モーダルを開くボタン名（:閉じるボタン名 可）")
    p.add_argument("--expect-vbe", dest="expect_vbe", action="store_true", help="終了後に VBE が前面表示されることを検証")
    p.add_argument("--strict", action="store_true", help="見た目監査の注意項目も FAIL 扱いにする")
    p.add_argument("--no-reuse", dest="no_reuse", action="store_true", help="2回目再利用計測を省く")
    p.add_argument("--keep", action="store_true", help="変更されたセルを復元せず残す")

    p = sub.add_parser("form-test",
                       help="台本（JSON）に従ってフォームの開く・入れる・押す・表を確かめるを自動実行する")
    p.add_argument("posargs", nargs="*", help="[excel_file] script.json")
    p.add_argument("--keep", action="store_true", help="テスト後の表の自動復元を行わず変更を残す")

    p = sub.add_parser("form-build",
                       help="設計図（JSON）からフォームを組む（--sample / --dry-run / --png / --stub）")
    p.add_argument("posargs", nargs="*",
                   help="[excel_file] spec_file.json")
    p.add_argument("--png", action="store_true",
                   help="構築後にフォームの実表示画像（_last_form.png）を保存")
    p.add_argument("--stub", action="store_true",
                   help="イベント雛形コード（Initialize / Click）を生成して注入")
    p.add_argument("--launcher", default=None,
                   help="フォームを開く Sub を標準モジュールに自動追加")
    p.add_argument("--dry-run", dest="dry_run", action="store_true",
                   help="Excel に触らず配置図 PNG のみ生成（設計の試行錯誤用）")
    p.add_argument("--sample", action="store_true",
                   help="見本の設計図を _last_form_spec.json に書き出す")
    p.add_argument("--force", action="store_true",
                   help="退避に失敗しても強制続行")
    p.add_argument("--new-book", dest="new_book", action="store_true",
                   help="まっさらな新しいブックに組み上げる（安全。他のブックに触らない）")
    p.add_argument("--no-bind", dest="no_bind", action="store_true",
                   help="表への書き込みコード（bind）を付けず空の雛形にする")

    # set-key / clear-key（2026-09-04・APIキーの預かり。人に環境変数の画面をやらせない）
    p = sub.add_parser("set-key", aliases=["キー設定"],
                       help="APIキーを預かる: set-key [gemini|claude] [--days N]。画面には出さずに受け取り、"
                            "Windows のログインで暗号化して保管し（既定 30 日で自動削除）、疎通まで確かめる。"
                            "環境変数には書かない（平文・期限なしで残るため）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--days", default=None, help="保管する日数（既定 30。0 で期限なし）")
    p.add_argument("--model", default=None, help="疎通確認に使うモデル名（既定は --ai ごとの既定）")
    p.add_argument("--no-ping", dest="no_ping", action="store_true", help="疎通確認をしない（書くだけ）")
    p.add_argument("--stdin", action="store_true", help="キーを標準入力から読む（.bat やテスト用。画面に出ない）")

    p = sub.add_parser("clear-key", aliases=["キー削除"],
                       help="APIキーを消す: clear-key [gemini|claude] [-y]。金庫から消し、環境変数に残っていれば"
                            "それも消して読み直して確かめる（発行元のキーは生きているので、要るなら失効させること）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("-y", "--yes", dest="yes", action="store_true", help="確認を出さずに消す")

    # agent [excel_file] "依頼文" [--sheet 名] [--ai] [--model] [--max-turns N] [--dry-run]（2026-09-03・ループ）
    p = sub.add_parser("agent", aliases=["エージェント"],
                       help="依頼文をシート 1 枚に対して回す（materials→AI に 1 回聞く→書く→読み戻す→…→tidy→検査）。"
                            "AI は JSON で手（read/write_cells/write_grid/format/tidy＋inspect/view/page_setup/chart/shape/"
                            "export_csv＋行が多い表の normalize/fill/find_replace＋重い道具 table/pivot/pivot_field/pivot_calc/"
                            "slicer/powerquery/datamodel）を返すだけ。"
                            "往復の上限は --max-turns。手順書 22 本は --recipes / --recipe 名前 [補足]")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="対象シート（省略時はアクティブシート）")
    p.add_argument("--mode", default=None,
                   help="入口の指定: sheet（既存シートを直す）| build（白紙／新しいシートを組む）| macro（マクロを修理）"
                        "| both（シートとマクロが 1 つの依頼に混ざる）。"
                        "省略時は道具が決めて 1 行で言う")
    p.add_argument("--macro", default=None, help="修理するマクロ名（指定すると mode=macro）")
    p.add_argument("--new-book", dest="new_book", action="store_true",
                   help="まっさらな新しいブックに組み上げる（mode=build。人のブックに触らない）")
    p.add_argument("--rehearse", action="store_true",
                   help="mode=macro: 直したあと rehearse（コピーで試し撃ち）まで回して結果を AI に見せる")
    p.add_argument("--ai", default=None, help="聞く先: claude-code（既定・ヘッドレスの Claude Code・鍵なし）| gemini | claude（API 鍵）")
    p.add_argument("--model", default=None, help="モデル名（既定 claude-code=sonnet / gemini-3.7-flash / claude-haiku-4-5-20251001。gemini で始まる名前なら --ai 省略時も gemini）")
    p.add_argument("--max-turns", dest="max_turns", default=None, help="往復の上限（既定 4）")
    p.add_argument("--dry-run", dest="dry_run", action="store_true",
                   help="1 往復目の手（JSON）を表示するだけで Excel には触らない")
    p.add_argument("--request-file", dest="request_file", default=None,
                   help="依頼文を UTF-8 のファイルで渡す（Excelコンボの python エンジンが使う。引用符事故を避ける）")
    p.add_argument("--recipes", action="store_true", help="手順書（sheet の定型依頼・22 本）の一覧")
    p.add_argument("--recipe", default=None,
                   help="手順書の名前を依頼文として使う。後ろに補足（承認の言葉「置き換えてよい」等・番地・仕様）を続けられる"
                        "（--recipes で一覧）")
    p.add_argument("--runs", action="store_true",
                   help="本番の走行台帳を出す（いつ・どのブック・done か・関所で何回止まったか・人が戻したか。"
                        "1 走行 1 行で溜まる。記録は _agent_logs に控えるので agent --replay で撃ち直せる）")
    p.add_argument("--prune-days", dest="prune_days", default=None, metavar="N",
                   help="控えの置き場（backups）で N 日より古いファイルを数えて見せる（消すのは --force を付けたときだけ）")
    p.add_argument("--changes", action="store_true",
                   help="直前の仕事で変わったセルの明細（シート・番地・前・後）と、書式の変化"
                        "（列幅・表示形式・寄せ・太字・罫線）を出す。Excel には触らない。"
                        "実体は _last_agent_changes.tsv（1 行 1 件・Excel で開ける）")
    p.add_argument("--no-grade", dest="no_grade", action="store_true",
                   help="終わりの採点（依頼文と現物を照らして、満たしていない点を AI に挙げさせる 1 往復）を止める。"
                        "既定は採点する＝頼んだ半分で done にさせないため")
    p.add_argument("--grade", dest="grade", action="store_true",
                   help="一発で通った回（1 往復目で手が全部通り、仕上げ検査・中身・頼んでいない変化に指摘なし）でも"
                        "採点する。既定はその回だけ採点を省く（採点役は別プロセスで 8 秒・2026-09-11）")
    p.add_argument("--grade-ai", dest="grade_ai", default=None, choices=["claude-code", "gemini", "claude"],
                   help="採点だけ別の AI にやらせる（既定は同じ AI。採点はもともと別の会話で聞くが、"
                        "別の AI にすると自分の癖まで別になる）")
    p.add_argument("--grade-model", dest="grade_model", default=None,
                   help="採点に使うモデル名（--grade-ai と一緒に。省略すればその AI の既定）")
    p.add_argument("--image", dest="image", action="store_true",
                   help="書いた直後の見た目（PNG）を AI にも見せる（既定は見せない＝罫線・寄せ・列幅は仕上げ検査が文字で検査する。"
                        "画像は道具側 2.6 秒＋入力トークンの費用・2026-09-08 に既定を反転）")
    p.add_argument("--no-image", dest="no_image", action="store_true",
                   help="（互換のため残す。既定が見せないになったので付けても変わらない）")
    p.add_argument("--continue", dest="cont", action="store_true",
                   help="前回の続きとして回す（記録 _last_agent_log.jsonl の会話を引き継ぐ）。手順書が「一覧を報告」で止まった後に "
                        "agent --continue 置き換えてよい と撃つと、前に自分で挙げた候補のとおりに進む。後ろの文が補足になる")
    p.add_argument("--replay", nargs="?", const="", default=None,
                   help="API を呼ばず、記録（既定は _last_agent_log.jsonl。パスを続けると別の記録）の reply を"
                        "そのまま順に再生してループだけを回す。課金・待ち時間なしでループ側の直しを確かめる用（開発用）。"
                        "再生できるのは sheet の記録だけ。依頼文・シートは省略でき、記録の meta から取る")
    p.add_argument("--undo", nargs="?", const="latest", default=None, metavar="番号",
                   help="直前の agent が書き換えたシートを、書き換える前の控えで置き換える（そのシートだけ・保存はしない）。"
                        "--dry-run を付けると何を戻すかだけ表示する。番号（--backups の一覧）か走行の名札を続けると、"
                        "直前より前の控えに戻す（残っている控えはブックごとに 5 個）")
    p.add_argument("--backups", action="store_true",
                   help="残っている控えの一覧（番号・いつ・どのブックとシート・依頼）。--undo 番号 で戻す先を指す")
    p.add_argument("--force", action="store_true", dest="force",
                   help="--undo: 控えを取った後に build／macro を回していても戻す（既定は止まる。"
                        "後からやったぶんが消えるため）。--undo 番号 で、その後に走行のある控えに戻すときも要る")

    # sheet [excel_file] <add|delete|rename|copy|activate|show|hide> ...
    p = sub.add_parser("sheet")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--after")
    p.add_argument("--before")
    p.add_argument("--clear", action="store_true", help="tab-color のクリア")
    p.add_argument("--password", default=None, help="protect/unprotect のパスワード")

    # table [excel_file] <create|list|delete> ...
    p = sub.add_parser("table")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--no-headers", dest="no_headers", action="store_true")
    p.add_argument("--at", dest="at", default=None, help="column add の挿入位置(1始まり)")
    p.add_argument("--desc", dest="desc", action="store_true", help="sort を降順に")
    p.add_argument("--tsv", dest="tsv_out", nargs="?", const="_DEFAULT_", default=None,
                   help="table read の結果をTSVに書き出す（省略時 _last_values.tsv）")
    p.add_argument("--name", dest="name", default=None,
                   help="table create のテーブル名（pivot・chart・slicer と同じ形。3 つ目の引数でもよい・2026-09-24）")
    p.add_argument("--formula", dest="formula", default=None,
                   help="column add / formula の計算列数式（例: '=[@単価]*[@数量]'）")

    # name [excel_file] <add|list|delete> ...
    p = sub.add_parser("name")
    p.add_argument("posargs", nargs="*")

    # --- 手コマンド 第2弾 ---
    # a. 編集の足回り
    p = sub.add_parser("row")          # row <insert|delete> <行番号> [本数]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet", default=None,
                   help="対象シート名（省略時はアクティブシート）")
    p.add_argument("--keep-lookup", dest="keep_lookup", action="store_true",
                   help="HLOOKUP・INDEX の行番号の直書きを直さない（既定は同じデータを指すように直す）")
    p = sub.add_parser("col")          # col <insert|delete> <列文字> [本数]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet", default=None,
                   help="対象シート名（省略時はアクティブシート）")
    p.add_argument("--keep-lookup", dest="keep_lookup", action="store_true",
                   help="VLOOKUP・INDEX の列番号の直書きを直さない（既定は同じデータを指すように直す）")
    p = sub.add_parser("copy-range")   # copy-range <src> <dst> [--values]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--values", action="store_true", help="値のみ貼り付け")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="コピー元シート名（srcと分離指定）")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="コピー元にシート名だけ（使用範囲全域）を許可する")
    p.add_argument("--col-widths", dest="col_widths", action="store_true",
                   help="列の幅も写す（セルをコピーしても幅は付いてこない＝幅は列が持っているため）")
    p.add_argument("--show", action="store_true",
                   help="貼り付け後の見え方（画面の文字・###）を読み戻す")
    p = sub.add_parser("fill")         # fill <range> [--right]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--right", action="store_true", help="右方向にフィル（既定は下）")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="シート名だけの指定（使用範囲全域）を許可する")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")
    p.add_argument("--show", action="store_true",
                   help="フィル後の見え方（画面の文字・###）を読み戻す")
    p = sub.add_parser("sort")         # sort <range> [--key 列] [--desc] [--header|--no-header]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--key", help="並べ替えキー列（列文字）")
    p.add_argument("--desc", action="store_true", help="降順")
    p.add_argument("--header", action="store_true", help="先頭行を見出しとして扱う")
    p.add_argument("--no-header", dest="no_header", action="store_true", help="見出しなし")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="シート名だけの指定（使用範囲全域）を許可する")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")
    p = sub.add_parser("autofilter")   # autofilter [range] [--off] [--column 見出し --equals 値]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--off", action="store_true", help="オートフィルタを解除")
    p.add_argument("--column", dest="column_opt", default=None,
                   help="絞り込む列（見出しの文字 か 範囲内の列番号）")
    p.add_argument("--equals", dest="equals_opt", action="append", default=None,
                   help="その列で残す値（複数指定できる。既にフィルタが付いていても掛け直す）")
    p.add_argument("--show-all", dest="show_all", action="store_true",
                   help="絞り込みだけ解除する（フィルタの▼は残す）")

    # b. 検索・置換
    p = sub.add_parser("find")         # find <文字> [--book] [--whole] [--formula]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--book", action="store_true", help="全シート横断で検索")
    p.add_argument("--whole", action="store_true", help="完全一致")
    p.add_argument("--formula", action="store_true", help="数式も検索対象にする")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（既定はアクティブシート）")
    p.add_argument("--max", dest="max_hits", type=int, default=None,
                   help="表示件数の上限（既定200）")
    p = sub.add_parser("find-replace") # find-replace <検索> <置換> [range] [--whole]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--whole", action="store_true", help="完全一致のみ置換")
    p.add_argument("--match-case", dest="match_case", action="store_true",
                   help="大文字小文字を区別する（既定は区別しない）")
    p.add_argument("--wildcard", action="store_true",
                   help="検索文字列の * ? をワイルドカードとして扱う（既定は文字どおり）")
    p.add_argument("--sheet", dest="sheet_opt", default=None,
                   help="対象シート名（rangeと分離指定）")

    # c. ブックの開閉・保存・印刷まわり
    p = sub.add_parser("open",         # open <path>
                       help="ブックを開く（見えているExcelに合流。未起動なら通常起動＝アドインも読み込まれる。CSV は壊れる列だけ文字列で）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--excel-default", dest="excel_default", action="store_true",
                   help="CSV・テキストを Excel の既定どおり開く（先頭の 0・長い数・1-2 などが読み替えられる）")
    p = sub.add_parser("close",        # close <ブック名|path> (--save|--no-save) [-y]
                       help="開いているブックを1冊閉じる（名指し・保存方針・確認の三点セット。Excel本体は終了しない）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--save", action="store_true", dest="save_flag", help="保存して閉じる")
    p.add_argument("--no-save", action="store_true", dest="no_save_flag",
                   help="保存せずに閉じる（未保存の変更は破棄）")
    p.add_argument("-y", "--yes", action="store_true", dest="yes", help="確認プロンプトをスキップ")
    p = sub.add_parser("close-form",   # close-form [キャプション] [--list] [--wait 秒]
                       help="表示中の UserForm を閉じる（×ボタンと同じ SC_CLOSE。COM 不使用＝モーダル中でも効く。引数なしで全部）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--list", action="store_true", dest="list_flag", help="閉じずに表示中フォームの一覧だけ出す")
    p.add_argument("--wait", dest="wait_opt", default=None, help="閉じるのを待つ秒数（既定3）")
    p = sub.add_parser("form-click",   # form-click <フォーム名> <コントロール名か見出し> [--learn]
                       help="表示中の UserForm のボタンを外から押す（窓にクリックのメッセージを直接送る。位置はコントロールの設計値）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--learn", action="store_true", dest="learn_flag", help="フォームが閉じているうちに位置を控える")
    p.add_argument("--here", action="store_true", dest="here_flag",
                   help="フォームの持ち主のブックが前に出ていても押す（シートを書き換えないボタンだけ。2026-10-22）")
    p.add_argument("--list", action="store_true", dest="list_flag",
                   help="フォームのコントロール一覧を表示する（2026-10-30 指示書089の3）")
    p = sub.add_parser("form-key",     # form-key [excel_file] <フォーム名> <キー名>
                       help="表示中の UserForm にキーを直接送る（WM_KEYDOWN を窓に直撃。他アプリにキーが漏れない）")
    p.add_argument("posargs", nargs="*")

    p = sub.add_parser("form-read",    # form-read <フォーム名>
                       help="表示中の UserForm の中身を読む（入力欄の文字・リストの項目と選択・チェックの状態・見出し）。何も書き換えない")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--list", action="store_true", dest="list_flag",
                   help="表示中のフォーム一覧を表示する（2026-10-30 指示書089の3）")
    p = sub.add_parser("vbe-reset",    # vbe-reset [excel_file] [--check]
                       help="VBE の「実行>リセット」を押す（中断モードの解除。走っている VBA は全部止まるので人の指示でだけ使う）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--check", action="store_true", help="押さずに、今リセットが要る状態かだけ返す")
    p = sub.add_parser("unstick",      # unstick [--fix]
                       help="Excel の詰まり（ダイアログ・VBE中断・セル編集）を検出・解除（COM不要）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--fix", action="store_true", help="詰まり（リセット確認窓・セル編集）を自動解除する")
    p = sub.add_parser("close-vbe",    # close-vbe
                       help="VBE ウィンドウを閉じる")
    p.add_argument("posargs", nargs="*")
    p = sub.add_parser("save")         # save [excel_file]
    p.add_argument("posargs", nargs="*")
    p = sub.add_parser("save-as")      # save-as [excel_file] <path> [--overwrite]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--overwrite", action="store_true", help="出力先が既存でも上書きする")
    p = sub.add_parser("export-pdf")   # export-pdf <出力.pdf> [--sheet|--range]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="このシートだけをPDF化")
    p.add_argument("--range", dest="range_opt", default=None, help='この範囲だけをPDF化（例 "集計!A1:H50"）')
    p.add_argument("--overwrite", action="store_true", help="出力先が既存でも上書きする")
    p = sub.add_parser("shape")        # shape --list / shape <名前>… --delete / shape <名前> --left N …
    p.add_argument("posargs", nargs="*")
    p.add_argument("--list", dest="list_shapes", action="store_true", help="図形一覧（名前・行き先マクロ・位置と大きさ）")
    p.add_argument("--delete", action="store_true", help="名指しした図形を消す（複数可。マクロ付きのボタンは拒む）")
    p.add_argument("--left", type=float, help="左位置")
    p.add_argument("--top", type=float, help="上位置")
    p.add_argument("--width", type=float, help="幅")
    p.add_argument("--height", type=float, help="高さ")
    p.add_argument("--sheet", dest="sheet_opt", default=None, help="対象シート名（既定はアクティブシート）")
    p = sub.add_parser("print-setup")  # print-setup [opts]
    p.add_argument("posargs", nargs="*")
    p.add_argument("--area", help="印刷範囲（例 A1:H50）")
    p.add_argument("--title-rows", dest="title_rows", help="印刷タイトル行（例 1:3）")
    p.add_argument("--title-cols", dest="title_cols", help="印刷タイトル列（例 A:B）")
    p.add_argument("--landscape", action="store_true", help="横向き")
    p.add_argument("--portrait", action="store_true", help="縦向き")
    p.add_argument("--fit-wide", dest="fit_wide", help="横N ページに収める（0＝自動。これだけ付けると縦は自動）")
    p.add_argument("--fit-tall", dest="fit_tall", help="縦N ページに収める（0＝自動＝何ページでも）")
    p.add_argument("--zoom", help="拡大縮小率(%%)")
    p.add_argument("--center-h", dest="center_h", action="store_true", help="水平中央")
    p.add_argument("--center-v", dest="center_v", action="store_true", help="垂直中央")

    # d. 仕上げ・見た目
    p = sub.add_parser("cond-format")  # cond-format <range> --gt 100 --bg '#...'
    p.add_argument("posargs", nargs="*")
    p.add_argument("--gt"); p.add_argument("--lt")
    p.add_argument("--ge"); p.add_argument("--le")
    p.add_argument("--eq"); p.add_argument("--ne")
    p.add_argument("--between", nargs=2, metavar=("V1", "V2"))
    p.add_argument("--formula", dest="formula_opt", default=None,
                   help='数式ベースのルール（例 --formula "=B2>AVERAGE($B$2:$B$20)"）')
    p.add_argument("--bg"); p.add_argument("--color")
    p.add_argument("--bold", action="store_true")
    p.add_argument("--duplicates", action="store_true",
                   help="重複する値を色分けする（同じ値が 2 回以上ある行を塗る）")
    p.add_argument("--clear", action="store_true", help="条件付き書式を全削除")
    p.add_argument("--list", dest="list_opt", action="store_true", help="条件付き書式の一覧を表示（逆解析）")
    p.add_argument("--audit", dest="audit_opt", action="store_true", help="重複・分裂・#REF!ゾンビを診断")
    p.add_argument("--clean", dest="clean_opt", action="store_true", help="重複・#REF!ゾンビを一括削除・統合")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="シート全域（シート名だけの指定）を明示的に許可する")
    p = sub.add_parser("hyperlink")    # hyperlink <cell> <url> [--text t] / --remove / --list
    p.add_argument("posargs", nargs="*")
    p.add_argument("--text", help="表示文字")
    p.add_argument("--remove", action="store_true", help="ハイパーリンク削除")
    p.add_argument("--list", dest="list_links", nargs="?", const="__ACTIVE__", default=None,
                   help="シート内の全ハイパーリンクを一覧（--list シート名 で対象指定）")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="--remove でシート全域（シート名だけの指定）を明示的に許可する")
    p = sub.add_parser("validation")   # validation <range> --list 'A,B,C' / --clear
    p.add_argument("posargs", nargs="*")
    p.add_argument("--list", help="ドロップダウン候補（カンマ区切り）")
    p.add_argument("--clear", action="store_true", help="入力規則を削除")
    p.add_argument("--whole-sheet", dest="whole_sheet", action="store_true",
                   help="シート全域（シート名だけの指定）を明示的に許可する")
    p = sub.add_parser("freeze")       # freeze <cell> / freeze off
    p.add_argument("posargs", nargs="*")
    p = sub.add_parser("comment")      # comment <cell> <text> / --remove
    p.add_argument("posargs", nargs="*")
    p.add_argument("--remove", action="store_true", help="コメント削除")

    # 重量級(1) chart <create|list|delete>
    p = sub.add_parser("chart")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--type", help="column|stacked-column|stacked-column-100|bar|stacked-bar|stacked-bar-100|line|line-markers|pie|scatter|area|stacked-area|doughnut|radar")
    p.add_argument("--title", help="グラフタイトル")
    p.add_argument("--at", help="左上を合わせるセル")
    p.add_argument("--name", help="グラフ名")
    p.add_argument("--width", help="幅(pt)")
    p.add_argument("--height", help="高さ(pt)")
    p.add_argument("--pivot", help="ピボットグラフにする元のピボット名（data_range の代わり）")

    # 重量級(1b) chart-config <action> <chart名> ...
    p = sub.add_parser("chart-config")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--min"); p.add_argument("--max")
    p.add_argument("--major"); p.add_argument("--minor")
    p.add_argument("--value", action="store_true"); p.add_argument("--percent", action="store_true")
    p.add_argument("--category", action="store_true"); p.add_argument("--series", action="store_true")
    p.add_argument("--position")
    p.add_argument("--series-name", dest="series_name")
    p.add_argument("--category-range", dest="category_range")
    p.add_argument("--marker-style", dest="marker_style")
    p.add_argument("--marker-size", dest="marker_size")
    p.add_argument("--marker-fg", dest="marker_fg")
    p.add_argument("--marker-bg", dest="marker_bg")
    p.add_argument("--invert", action="store_true")
    p.add_argument("--name")

    # 重量級(2) pivot <create|list|delete>
    p = sub.add_parser("pivot")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--rows", help="行フィールド（カンマ区切り）")
    p.add_argument("--cols", help="列フィールド（カンマ区切り）")
    p.add_argument("--values", help="値フィールド（カンマ区切り）")
    p.add_argument("--filter", help="フィルタ（ページ）フィールド（カンマ区切り）")
    p.add_argument("--func", help="集計方法 sum|count|average|max|min（既定 sum）")
    p.add_argument("--sheet", help="出力シート名（無ければ作成）")
    p.add_argument("--at", help="出力先セル（--sheet と組めばそのシートのそのセル。単独なら元データと同じシートの空き場所）")
    p.add_argument("--name", help="ピボットテーブル名")
    p.add_argument("--model", action="store_true", help="データモデルから作る（rows/cols は テーブル名.列名）")
    p.add_argument("--measures", help="データモデルのメジャー名（カンマ区切り。--model のとき）")

    # 重量級(2b) pivot-field <action> <pivot> <field> ...
    p = sub.add_parser("pivot-field")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--func", help="add-value/set-func の集計 sum|count|average|max|min")
    p.add_argument("--name", help="add-value の表示名")
    p.add_argument("--by", help="top-n の基準にする値フィールド（既定＝先頭の値フィールド）")
    p.add_argument("--bottom", action="store_true", help="top-n を下位 N 件にする")
    p.add_argument("--base-field", dest="base_field", help="show-as の基準フィールド（既定＝先頭の行フィールド）")
    p.add_argument("--base-item", dest="base_item", help="show-as の基準項目（既定＝前の値）")

    # 重量級(2c) pivot-calc <action> <pivot> ...
    p = sub.add_parser("pivot-calc")
    p.add_argument("posargs", nargs="*")

    # 重量級(3) slicer <add|list|delete>
    p = sub.add_parser("slicer")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--at", help="左上を合わせるセル")
    p.add_argument("--name", help="スライサー名")

    # calc-mode [manual|auto|recalc]
    p = sub.add_parser("calc-mode")
    p.add_argument("posargs", nargs="*")

    # 重量級(4) powerquery <list|refresh|add|delete>
    p = sub.add_parser("powerquery")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--m-file", dest="m_file", default=None, help="add 用 M式ファイル（省略時 _last_query.m）")
    p.add_argument("--m", dest="m_opt", default=None, help="add 用 M式をインライン指定")
    p.add_argument("--desc", default=None, help="クエリの説明")
    p.add_argument("--to", dest="to", default=None, help="load 用 読み込み先: sheet|model")
    p.add_argument("--sheet", dest="sheet", default=None, help="load --to sheet の出力先シート（省略時アクティブ）")
    p.add_argument("--at", dest="at", default=None, help="load --to sheet の左上セル（省略時 A1）")
    p.add_argument("--force", action="store_true",
                   help="load --to model: 既にモデルに載っていても作り直す（メジャー/リレーションは失われる）")

    # 重量級(5) connection <list|refresh|delete> / datamodel [list]
    p = sub.add_parser("connection")
    p.add_argument("posargs", nargs="*")
    p = sub.add_parser("datamodel")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--dax", dest="dax", default=None, help="measure add 用 DAX式をインライン指定")
    p.add_argument("--dax-file", dest="dax_file", default=None, help="measure add 用 DAXファイル（省略時 _last_dax.dax）")
    p.add_argument("--desc", dest="desc", default=None, help="measure の説明")
    p.add_argument("--format", dest="format", default=None,
                   help="measure の書式: general|whole|decimal|currency|percent|scientific（既定 general）")
    p.add_argument("--decimals", dest="decimals", default=None, help="小数桁数（decimal/currency/percent/scientific、既定2）")
    p.add_argument("--thousands", dest="thousands", action="store_true", help="桁区切りを使う（whole/decimal/percent）")
    p.add_argument("--symbol", dest="symbol", default=None, help="通貨コード（currency、例: USD/JPY/EUR。グリフ$¥は不可。無効なら既定）")

    # printer-list
    p = sub.add_parser("printer-list")
    p.add_argument("posargs", nargs="*")

    # printer-setup
    p = sub.add_parser("printer-setup")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--printer", help="対象プリンター名（省略時はActivePrinterまたは既定プリンター）")
    p.add_argument("--duplex", choices=['simplex', 'vertical', 'horizontal'], help="両面印刷（simplex:片面, vertical:長辺, horizontal:短辺）")
    p.add_argument("--color", choices=['mono', 'color'], help="カラーモード（mono:モノクロ, color:カラー）")
    p.add_argument("--orientation", choices=['portrait', 'landscape'], help="用紙の向き（portrait:縦, landscape:横）")

    # check [excel_file]
    p = sub.add_parser("check", help="全モジュールの構文チェックと診断を実行します")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--all-warnings", action="store_true", dest="all_warnings",
                   help="VBM003（On Error が無い）の行も全部出す（既定は件数だけ・2026-09-17）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # lint [excel_file] [module_name]
    p = sub.add_parser("lint", help="VBA静的解析 (Rubberduck互換ルール。単一モジュールまたは全体)")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # inspect-gui [excel_file] [マクロ名] [--module M]
    p = sub.add_parser("inspect-gui",
                       help="自動操縦を止めるGUI境界（MsgBox/InputBox/FileDialog/モーダル）を撃つ前に洗い出す")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--module", dest="module_opt", default=None, help="対象モジュールを限定")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # capabilities [コマンド名] （COM不要）
    p = sub.add_parser("capabilities",
                       help="各コマンドが読むだけ/書き換える/消す/走らせるのどれかを出す。COM不要")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # rules （COM不要）
    p = sub.add_parser("rules", help="check の診断規則一覧（VBM001〜011）。COM不要")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # metrics [excel_file] [--top N]
    p = sub.add_parser("metrics", help="プロシージャ計量（行数/分岐/ネスト深さ）とホットスポット順位")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--top", type=int, default=None, help="表示件数（既定20）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # process [--kill PID]
    p = sub.add_parser("process", help="Excelプロセスの点呼（PID/表示/ブック数）。kill はPID名指しのときだけ")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--kill", type=int, default=None, help="このPIDを終了（ブック0冊のときだけ通す）")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # check-bas <file.bas> [--fix]  (COM不要・取り込み前の単体検査)
    p = sub.add_parser("check-bas", help="取り込み前に .bas を単体検査（文字コード/改行二重化/重複）。COM不要・複数可")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--fix", action="store_true", help="改行二重化を CP932 のまま自動修正する")
    p.add_argument("--json", action="store_true", help="結果をJSON形式で出力")

    # batch <コマンドファイル|->  （1接続・1プロセスでコマンド列を実行）
    p = sub.add_parser("batch", help="コマンド列を1回の接続で連続実行（ファイル or 標準入力 '-'）")
    p.add_argument("posargs", nargs="*")
    p.add_argument("--keep-going", dest="keep_going", action="store_true",
                   help="途中の失敗で止まらず最後まで実行する")

    # shell（対話セッション。接続を張ったままコマンドを打ち続ける）
    sub.add_parser("shell", help="対話セッション（接続維持のREPL。2コマンド目から再接続なし）")

    return parser


# ================================================================
# 形を外した手の受け止め（2026-09-24 総点検）
#   30 日の会話記録で excel-manager の失敗 234 回のうち、形の外れ（不明な引数・無いコマンド）が 30 回ほど。
#   しかも形の外れはコマンドの中に入る前に落ちるので、呼び出し台帳に 1 件も残っていなかった。
#   ① 意図が一つに決まる言い換えはここで直して撃つ（remove-module → delete-module、row 16 --delete → row delete 16 …）
#   ② 決まらないものは、そのコマンドの選択肢と近い名前を返す（vba_help を引く往復を無くす）
#   ③ どちらも台帳に残す（stats の「失敗の理由」に出る）
# ================================================================

# 無いコマンド → 本物（意図が一つに決まるものだけ）
_COMMAND_ALIASES = {
    "remove-module": ["delete-module"],
    "remove-procedure": ["delete-procedure"],
    "page-setup": ["print-setup"],
    "pagesetup": ["print-setup"],
    "shortcut": ["list-shortcuts"],
    "shortcuts": ["list-shortcuts"],
    "list-sheets": ["sheet-info", "--fast"],
    "sheets": ["sheet-info", "--fast"],          # 2026-09-25 Gemini が「今のシートは？」で 2 回撃って外した
    "active-sheet": ["sheet-info", "--fast"],
    "current-sheet": ["sheet-info", "--fast"],
    "activate-sheet": ["sheet", "activate"],
    "add-sheet": ["sheet", "add"],
    "delete-sheet": ["sheet", "delete"],
    "rename-sheet": ["sheet", "rename"],
    "insert-row": ["row", "insert"],
    "delete-row": ["row", "delete"],
    "insert-col": ["col", "insert"],
    "delete-col": ["col", "delete"],
    "run": ["run-macro"],
    "compile-all": ["compile"],
    "format": ["format-range"],
    "cond-format-audit": ["cond-format", "audit"],
    "cond-format-clean": ["cond-format", "clean"],
    "cond-format-list": ["cond-format", "list"],
}

# コマンドごとの引数の言い換え（意図が一つに決まるものだけ）
_OPTION_ALIASES = {
    "read-range": {"--formulas": "--formula"},
    "read-selection": {"--formulas": "--formula"},
    "format-range": {"--font-name": "--font", "--font-size": "--size", "--font-color": "--color",
                     "--no-bold": "--unbold", "--background": "--bg", "--fill": "--bg",
                     "--numberformat": "--number-format", "--format": "--number-format",
                     "--width": "--col-width", "--height": "--row-height"},
    "add-procedure": {"--file": "--code-file"},
    "replace-procedure": {"--file": "--code-file"},
    "grep": {"-m": "--module"},             # 台帳 10/21〜29: 「不明な引数/オプション: -m」で撃ち直し
}

# 形を外したときに、使い方と一緒に返す手本（2026-09-24。Antigravity の Gemini の記録 9/18〜23 で、使い方だけが返って
# 撃ち直した往復が 36 回＝使い方の行からは正しい形が組めない手が多い。手本は test で形が通ることを確かめる）
_USAGE_EXAMPLES = {
    "format-range": "format-range B2:N2 --merge --bold --bg #1F4E79 --color #FFFFFF --size 16",
    "chart": "chart create A1:B5 --type column --title 題 --name G1 --at H3",
    "chart-config": "chart-config legend G1 bottom",
    "pivot": "pivot create Sheet1!A1:G13 --rows 部署 --cols 区分 --values 金額 --func sum --sheet 集計 --name P1",
    "pivot-field": "pivot-field set-format P1 金額 #,##0",
    "slicer": "slicer add P1 部署 --name S1 --at A11",
    "shape": "shape --list",
    "sheet": "sheet add 新シート --before 既存",
    "cond-format": 'cond-format A6:D17 --formula "=$B6<$C6" --bg #FFC7CE',
    "add-procedure": "add-procedure Module1 -y",
    "fill": "fill D6:D17",
    "clear-range": "clear-range A2:D20",
    "tidy": "tidy A5:G13",
    "run-macro": "run-macro マクロ名",
    "write-cells": "write-cells C7 値 C11 値 --show",
    "print-setup": "print-setup --area A1:H50 --title-rows 1:3",
    "shelf-run": "shelf-run 表の書き方と罫線と列幅をそろえる",
}


def _sub_parsers(parser):
    """build_parser の子（コマンド名 → 子の parser）。"""
    for a in parser._actions:
        if isinstance(a, argparse._SubParsersAction):
            return a.choices
    return {}


def _sub_options(sp):
    """子の parser が受ける引数の名前（-h 以外）。"""
    return sorted(o for o in sp._option_string_actions if o not in ("-h", "--help"))


def normalize_command_tokens(parser, tokens):
    """形の外れのうち、意図が一つに決まるものを直す → (tokens, 直した旨の注記のリスト)。"""
    toks = list(tokens)
    notes = []
    if not toks:
        return toks, notes
    subs = _sub_parsers(parser)
    head = toks[0]
    if head not in subs and not head.startswith("-"):
        if head.lower() == "help":
            return (toks[1:2] + ["--help"]) if len(toks) > 1 else ["--help"], notes
        alias = _COMMAND_ALIASES.get(head.lower())
        if head.lower() in ("procedures", "list-procedures", "proc-list"):
            # procedures [モジュール名] → grep --module [モジュール名] "Sub|Function"
            mod = None
            pos = [t for t in toks[1:] if not t.startswith("-")]
            if pos:
                mod = pos[0]
            rest_opts = [t for t in toks[1:] if t != mod]
            toks = ["grep", "--regex", r"^\s*(Public |Private |Friend )?(Static )?(Sub|Function|Property (Get|Let|Set)) "]
            if mod:
                toks.extend(["--module", mod])
            toks.extend(rest_opts)
            notes.append(f"（{head} は無いので grep で Sub/Function/Property の宣言行を探しました）")
        elif alias:
            if head.lower() == "shortcut" or head.lower() == "shortcuts":
                toks = [t for t in toks if t != "--list"]
            toks = alias + toks[1:]
            notes.append(f"（{head} は無いので {' '.join(alias)} として撃ちました）")
    cmd = toks[0]
    sp = subs.get(cmd)
    if sp is None:
        return toks, notes
    opts = set(sp._option_string_actions)
    # コマンドごとの言い換え
    for i, t in enumerate(toks):
        new = _OPTION_ALIASES.get(cmd, {}).get(t)
        if new and new not in toks:
            toks[i] = new
    # row 16 --delete → row delete 16（col も）
    if cmd in ("row", "col"):
        for verb in ("delete", "insert"):
            if f"--{verb}" in toks and (len(toks) < 2 or toks[1].lower() not in ("delete", "insert")):
                toks.remove(f"--{verb}")
                toks.insert(1, verb)
                notes.append(f"（--{verb} は {cmd} {verb} … の形で撃ちました）")
    # shape list ／ shape delete 名前 ＝ --list ／ --delete（2026-09-24。Gemini が「図形 'list' が無い」で撃ち直していた）
    if cmd == "shape" and len(toks) > 1 and toks[1].lower() in ("list", "delete"):
        verb = toks.pop(1).lower()
        if f"--{verb}" not in toks:
            toks.append(f"--{verb}")
        notes.append(f"（shape {verb} は shape … --{verb} として撃ちました）")
    # run-macro -y ＝ 窓に「はい」で答える（run-macro に -y は無い・2026-09-24 マクロの引っ越しで外した）
    if cmd in ("run-macro", "rehearse", "test", "テスト", "予行演習", "gate", "関所") and "--auto-dialog" not in toks:
        for y in ("-y", "--yes"):
            if y in toks:
                i = toks.index(y)
                toks[i:i + 1] = ["--auto-dialog", "yes"]
                notes.append("（-y は --auto-dialog yes＝出た窓に「はい」で答える、として撃ちました）")
                break
    # add-procedure --module X ＝ モジュール X（位置引数が無いとき）
    if cmd == "add-procedure" and "--module" in toks:
        i = toks.index("--module")
        if i + 1 < len(toks):
            mod = toks[i + 1]
            del toks[i:i + 2]
            positional = [t for j, t in enumerate(toks[1:], 1)
                          if not t.startswith("-") and toks[j - 1] != "--code-file"]
            if not positional:
                toks.insert(1, mod)
    # --book X ＝ 対象のブック X を先頭の位置引数に（多くの手は「ブック名 引数…」の形で対象を受ける。
    # get・grep で --book を付けて「不明な引数」で落ちていた・台帳 9/27〜10/2）
    if "--book" in toks and "--book" not in opts:
        i = toks.index("--book")
        if i + 1 < len(toks):
            book = toks[i + 1]
            del toks[i:i + 2]
            toks.insert(1, book)
            notes.append(f"（--book {book} は対象のブックとして撃ちました）")
    # get 名前 --module X ＝ get X 名前（get のモジュール指定は位置引数・台帳 9/28）
    if cmd == "get" and "--module" in toks and "--module" not in opts:
        i = toks.index("--module")
        if i + 1 < len(toks):
            mod = toks[i + 1]
            del toks[i:i + 2]
            names = [t for t in toks[1:] if not t.startswith("-")]
            if len(names) == 1:
                toks.insert(toks.index(names[0]), mod)
                notes.append(f"（--module {mod} は get {mod} {names[0]} として撃ちました）")
    # grep-files --file X ＝ 探すファイル X（grep の --file は「検索語をファイルから」なので grep-files だけ）
    if cmd == "grep-files":
        while "--file" in toks:
            i = toks.index("--file")
            val = toks[i + 1:i + 2]
            del toks[i:i + 2]
            toks.extend(val)
    # -y は要らない手にも付けてよい（確認を出さない手が「不明な引数: -y」で落ちていた＝clear-range・replace-module）
    if "-y" not in opts:
        toks = [t for t in toks if t not in ("-y", "--yes")]
    return toks, notes


def _unknown_option_help(parser, cmd, unknown):
    """不明な引数への返事＝そのコマンドの選択肢と近い名前（vba_help を引く往復を無くす）。"""
    import difflib
    sp = _sub_parsers(parser).get(cmd)
    lines = [f"不明な引数/オプション: {' '.join(unknown)}"]
    if sp is None:
        return "\n".join(lines)
    opts = _sub_options(sp)
    near = []
    for u in unknown:
        if u.startswith("-"):
            near += difflib.get_close_matches(u, opts, n=2, cutoff=0.6)
    if near:
        lines.append(f"  近いもの: {' / '.join(dict.fromkeys(near))}")
    lines.append(f"  {cmd} が受ける引数: {' '.join(opts) if opts else '（オプション無し）'}")
    if cmd in _USAGE_EXAMPLES:
        lines.append(f"  例: {_USAGE_EXAMPLES[cmd]}")
    return "\n".join(lines)


def _unknown_command_help(parser, head):
    """無いコマンドへの返事＝近い名前だけ（argparse は 130 個の一覧を丸ごと返していた）。"""
    import difflib
    names = list(_sub_parsers(parser))
    near = difflib.get_close_matches(head, names, n=4, cutoff=0.5)
    if not near:
        near = [n for n in names if head.split("-")[0] in n][:4]
    return (f"不明なコマンド: {head}" + (f"（近いもの: {' / '.join(near)}）" if near else "")
            + "\n  一覧は vba_help（引数なし）")


def parse_command_tokens(parser, tokens):
    """1 行ぶんの字句 → (引数, エラーの文 or None, 注記)。形を外した手の受け止め（上の説明）をここに集める。

    MCP サーバー・batch・shell・CLI の main が同じ物を使う。失敗は呼び出し台帳にも残す（形の外れは
    コマンドの中に入る前に落ちるので、前は台帳に 1 件も残らなかった）。
    """
    import contextlib
    toks, notes = normalize_command_tokens(parser, tokens)
    subs = _sub_parsers(parser)
    msg = None
    ns = None
    if toks and not toks[0].startswith("-") and toks[0] not in subs:
        msg = _unknown_command_help(parser, toks[0])
    else:
        err = io.StringIO()
        try:
            with contextlib.redirect_stderr(err):
                ns, unknown = parser.parse_known_args(toks)
            unknown = [u for u in unknown if u not in ("--visible", "-v")]
            if unknown:
                msg = _unknown_option_help(parser, getattr(ns, "command", None), unknown)
                ns = None
        except SystemExit as e:
            if e.code in (0, None):                  # --help は表示済み（正常）
                return None, "", notes
            text = err.getvalue().strip().splitlines()
            last = text[-1] if text else "引数エラー"
            last = re.sub(r"^[^:]*: error: ", "", last)
            cmd = toks[0] if toks else ""
            msg = f"引数エラー: {last}"
            sp = subs.get(cmd)
            if sp is not None:
                msg += "\n  " + sp.format_usage().strip()
            if cmd in _USAGE_EXAMPLES:
                msg += f"\n  例: {_USAGE_EXAMPLES[cmd]}"
    if msg:
        try:
            call_log_write(toks[0] if toks else "?", argparse.Namespace(posargs=toks[1:4]), 0.0, False,
                           via=_call_via(), why=msg.splitlines()[0][:120])
        except Exception:
            pass  # 意図的に無視：引数解析失敗時の台帳記録エラーは本処理を妨げない
    return ns, msg, notes


def _call_via():
    _main = getattr(sys.modules.get('__main__'), '__file__', '') or ''
    return "mcp" if os.path.basename(_main).startswith('vba_mcp_server') else "cli"


def run_command_line(parser, table, line, blocked=("shell", "batch")):
    """MCP サーバーの 1 行（vba_mcp_server._run_line が呼ぶ）。字句に分け・受け止め・撃つ。
    戻り値はコマンドの戻り値（失敗は False）。ここを道具側に置く＝reload_tools で直しが効く。"""
    tokens = split_command_line(line)
    ns, msg, notes = parse_command_tokens(parser, tokens)
    for n in notes:
        print(n)
    if msg is not None:
        if msg:
            print(msg)
            return False
        return True                                  # --help（表示済み）
    if not ns.command or ns.command in blocked:
        print("このコマンドは MCP セッション内では実行できません")
        return False
    try:
        return table[ns.command](ns)
    except EOFError:
        # 確認の問い（y/N）に答える人がいない＝「EOF when reading a line」とだけ返っていた（台帳 9/27・10/2）
        print(f"エラー: {ns.command} は確認を求めましたが、ここでは答えられません。-y を付けて撃ち直してください"
              f"（例: {ns.command} … -y）。何も変えていません")
        return False


def cmd_batch(args):
    """コマンド列を1プロセス・1COM接続で連続実行: batch <file|->

    各行は通常のCLI引数列そのもの（例: `get shu003 空白行の削除`）。
    空行と # 始まりは無視。get_workbook の接続キャッシュにより全行が同じ
    COM接続を使い回すため、「1コマンド毎の再接続で数分」級の一括作業が
    数秒に縮む。各行の実行は既存コマンドの機械的な再生のみ（判断はしない）。
    """
    import shlex
    src = args.posargs[0] if args.posargs else None
    if not src:
        print("使い方: batch <コマンドファイル|->   （- で標準入力から読む）")
        print("  例: get shu003 マクロA")
        print("      replace-procedure -y")
        return False
    if src == '-':
        # パイプ経由の入力はロケール(CP932)で誤読されるため UTF-8 に固定する（shell と同じ対処）
        if not sys.stdin.isatty():
            try:
                sys.stdin.reconfigure(encoding='utf-8')
            except Exception:
                pass  # 意図的に無視：一部環境でstdin再構成が未対応でもフォールバック継続
        text = sys.stdin.read()
    else:
        path = smart_path_resolve(src)
        if not path or not os.path.exists(path):
            print(f"エラー: コマンドファイルが見つかりません: {src}")
            return False
        try:
            with open(path, 'r', encoding='utf-8-sig') as f:
                text = f.read()
        except UnicodeDecodeError:
            # メモ帳等で CP932 (Shift-JIS) 保存されたコマンドファイルも受け付ける
            with open(path, 'r', encoding='cp932') as f:
                text = f.read()

    parser = build_parser()
    table = _command_table()
    keep_going = getattr(args, 'keep_going', False)
    total = ok_n = 0
    for lineno, line in enumerate(text.splitlines(), 1):
        line = line.strip()
        if not line or line.startswith('#'):
            continue
        total += 1
        print(f"----- [batch:{lineno}] {line} -----")
        try:
            # \ はエスケープにしない・行中の # はコメントにしない・"…" の中の "" は " 1 つ（split_command_line）
            tokens = split_command_line(line)
        except ValueError as e:
            print(f"[batch:{lineno}] 引数の解析に失敗: {e}")
            if keep_going:
                continue
            print("[batch] 停止（--keep-going で続行可）")
            return False
        sub_args, msg, notes = parse_command_tokens(parser, tokens)
        for n in notes:
            print(n)
        if msg is not None:
            if not msg:
                # 行内の -h/--help はヘルプ表示済み。エラーではない
                ok_n += 1
                continue
            print(f"[batch:{lineno}] {msg}")
            if keep_going:
                continue
            print("[batch] 停止（--keep-going で続行可）")
            return False
        if not sub_args.command or sub_args.command in ('batch', 'shell'):
            print(f"[batch:{lineno}] このコマンドは batch 内で実行できません")
            if keep_going:
                continue
            return False
        try:
            res = table[sub_args.command](sub_args)
        except SystemExit as e:
            # reorder-macro 等は sys.exit で終了コードを返すため、ここで吸収する
            # （code=None の素の sys.exit() は正常終了。shell 側の判定と揃える）
            res = (e.code in (0, None))
        except Exception as e:
            print(f"[batch:{lineno}] エラー: {e}")
            res = False
        if res is not False:
            ok_n += 1
        elif not keep_going:
            print(f"[batch] {lineno}行目で失敗したため停止（--keep-going で続行可）")
            print(f"===== batch 結果: {ok_n}/{total} 成功 =====")
            return False
    print(f"===== batch 完了: {ok_n}/{total} 成功 =====")
    return ok_n == total


def cmd_shell(args):
    """対話セッション: shell

    接続を張ったままコマンドを打ち続ける REPL。batch のファイル版に対する対話版で、
    get_workbook の接続キャッシュにより2コマンド目からは COM 再接続なしで動く
    （1コマンド約1秒 → 体感即応）。exit / quit / Ctrl+C で終了。
    """
    import shlex
    # パイプ/リダイレクト経由の入力はロケール(CP932)で誤読されるため UTF-8 に固定する
    # （対話（コンソール直打ち）は Windows のコンソールAPIが処理するので触らない）
    if not sys.stdin.isatty():
        try:
            sys.stdin.reconfigure(encoding='utf-8')
        except Exception:
            pass  # 意図的に無視：対話セッション起動時のstdin再構成失敗でも処理継続
    parser = build_parser()
    table = _command_table()
    hist_cmds = []
    print("===== vba_manager 対話セッション =====")
    print("  コマンドをそのまま入力（例: list / get マクロ名 / read-range A1:D10）")
    print("  help で使い方、history で履歴（!番号 で再実行・!! は直前）、exit で終了。")
    while True:
        try:
            line = input("vba> ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n終了します。")
            break
        if not line or line.startswith('#'):
            continue
        if line.lower() in ('exit', 'quit', 'q'):
            print("終了します。")
            break
        if line.lower() == 'help':
            parser.print_help()
            continue
        if line.lower() == 'history':
            for i, h in enumerate(hist_cmds, 1):
                print(f"  {i}: {h}")
            if not hist_cmds:
                print("  (まだ履歴はありません)")
            continue
        if line.startswith('!'):
            ref = line[1:].strip()
            if ref == '!':
                idx = len(hist_cmds)
            else:
                try:
                    idx = int(ref)
                except ValueError:
                    idx = 0
            if not (1 <= idx <= len(hist_cmds)):
                print("履歴にありません。history で番号を確認して !番号 で再実行（!! は直前）")
                continue
            line = hist_cmds[idx - 1]
            print(f"vba> {line}")
        hist_cmds.append(line)
        try:
            tokens = split_command_line(line)    # \ はエスケープにしない・# はコメントにしない・"" は " 1 つ
        except ValueError as e:
            print(f"引数の解析に失敗: {e}")
            continue
        sub_args, msg, notes = parse_command_tokens(parser, tokens)
        for n in notes:
            print(n)
        if msg is not None:
            if msg:
                print(msg)
            continue
        if not sub_args.command or sub_args.command in ('shell',):
            print("このコマンドはセッション内で実行できません")
            continue
        try:
            table[sub_args.command](sub_args)
        except SystemExit as e:
            if e.code not in (0, None):
                print(f"（終了コード {e.code}）")
        except KeyboardInterrupt:
            print("（中断しました）")
        except Exception as e:
            print(f"エラー: {e}")
    return True


_CALL_LOCAL = threading.local()   # 呼び出し台帳の入れ子の見張り（batch／agent の中から呼ばれた手は数えない）
_LOGGED_CACHE = {}                # 元の cmd_* → 包み（別名 gate／関所 が同じ包みを共有する）


def raw_command(fn):
    """台帳の包みを外して元の cmd_* を返す（配線の確認用。包みが無ければそのまま）。"""
    return getattr(fn, '__wrapped__', fn)


def _logged(fn):
    """cmd_* を呼び出し台帳つきで包む（2026-09-16）。

    外側の 1 回だけ記録する。batch／shell／agent の中から表を通して呼ばれた手は入れ子なので数えない。
    記録は call_log_write（失敗しても仕事を止めない）。台帳の名前は argparse の command（別名はそのまま）。
    """
    if fn in _LOGGED_CACHE:
        return _LOGGED_CACHE[fn]

    @functools.wraps(fn)
    def run(args):
        # 値なしの切り替え中は、値を返す手を入れ子（batch・agent の中）でも止める（2026-10-01・structure）
        refusal = no_values_refusal(getattr(args, 'command', None) or fn.__name__.replace('cmd_', '', 1).replace('_', '-'))
        if refusal:
            print(refusal)
            return False
        if getattr(_CALL_LOCAL, 'depth', 0):
            return fn(args)
        _CALL_LOCAL.depth = 1
        import vbam_view
        vbam_view.invalidate_shelf_cache()
        _vc._last_book_name = None
        t0 = time.perf_counter()
        ok = None
        name = getattr(args, 'command', None) or fn.__name__.replace('cmd_', '', 1).replace('_', '-')
        if name != 'status':
            cmd_progress_write('run', cmd=name, args=args)          # `status` が読む「始めた」（2026-09-16）
        # MCP では出力がスレッドごとのバッファに溜まる＝失敗の理由を台帳に拾える（2026-09-24。CLI の画面は読み戻せない）
        bufs = []
        err_buf = None
        for s in (sys.stdout, sys.stderr):
            tgt = getattr(s, '_target', None)
            b = tgt() if callable(tgt) else None
            if isinstance(b, io.StringIO):
                bufs.append((b, len(b.getvalue())))
                if s is sys.stderr:
                    err_buf = bufs[-1]
        exc_why = None
        try:
            ok = fn(args)
            return ok
        except SystemExit as e:
            ok = e.code in (0, None)
            raise
        except BaseException as e:
            ok = False
            # 例外で落ちた手は、理由が外側で書かれる＝バッファにまだ無い（「Excel が起動していません」の get 6 本・
            # get <フォーム> <名前> が「モジュール指定: …」だけを理由に残していた・2026-09-24）。例外の文を先に採る
            exc_why = (next((ln.strip() for ln in str(e).splitlines() if ln.strip()), '') or type(e).__name__)[:120]
            raise
        finally:
            _CALL_LOCAL.depth = 0
            _main = getattr(sys.modules.get('__main__'), '__file__', '') or ''
            via = "mcp" if os.path.basename(_main).startswith('vba_mcp_server') else "cli"
            why = exc_why
            if why is None and ok is not True and bufs:
                try:
                    why = call_log_why("\n".join(b.getvalue()[pos:] for b, pos in bufs))
                except Exception:
                    why = None
            call_log_write(name, args, time.perf_counter() - t0, ok, via=via, why=why)
            _book_head(name, err_buf, _vc._last_book_name)
            if name != 'status':
                cmd_progress_write('done', cmd=name, args=args, ok=ok, sec=time.perf_counter() - t0)

    _LOGGED_CACHE[fn] = run
    return run


def _book_head(name, err_buf, book, cmds=("get", "patch-procedure", "replace-procedure", "add-procedure",
                                           "delete-procedure", "code-replace", "compile", "run-macro", "test",
                                           "register-addin", "更新登録", "gate", "grep", "repair", "list")):
    """マクロを直す手の返事の頭に、対象のブック名を 1 行で差し込む（MCP の返事だけ・2026-10-29）。

    台帳 10/15〜29: list-open を 244 回撃って「どのブックに当たったか」を確かめていた。返事は err（情報行）が先に
    並ぶので、err のバッファの、この手が書き始めた所に入れる。CLI の画面は読み戻せないので何もしない。"""
    if name not in cmds or not book or err_buf is None:
        return
    try:
        b, pos = err_buf
        v = b.getvalue()
        b.seek(0)
        b.truncate()
        b.write(v[:pos] + f"対象: {book}\n" + v[pos:])
    except Exception:
        pass


def run_tool_tests(extra=None):
    """道具そのものの試験を、この .py のフォルダで pytest に回し、要点の文字列を返す（Excel には触らない・2026-12-04）。
    ファイルを名指ししない・3 本以上名指しする・名指しの試験が多いときは並べて回す。分け方は worksteal
    （手の空いた者が残りを引き取る。ファイル単位だと大きい 1 本を待って 11 秒→ 5 秒・2026-12-11）。"""
    import subprocess
    here = os.path.dirname(os.path.abspath(__file__))
    extra = [a for a in (extra or []) if a != "--"]
    cmd = [sys.executable, "-m", "pytest", "-q", "--no-header", "-p", "no:cacheprovider", "--tb=short", "-W", "ignore"]
    n_files = sum(1 for a in extra if a.endswith(".py"))
    n_tests = sum(1 for a in extra if "::" in a)
    for a in extra:
        p = os.path.join(here, a)
        if a.endswith(".py") and os.path.isfile(p):
            with open(p, encoding="utf-8", errors="replace") as f:
                n_tests += len(re.findall(r"^def test_", f.read(), re.M))
    # 少ない試験は並べる手を起こす分だけ遅くなるので、1 本の手で回す
    if (n_files == 0 and n_tests == 0) or n_files >= 3 or n_tests >= 150:
        cmd += ["-n", str(max(1, min(8, os.cpu_count() or 2))), "--dist", "worksteal"]
    cmd += extra
    t0 = time.perf_counter()
    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1", PYTHONDONTWRITEBYTECODE="1")
    fails_path = ""
    if not any(a.startswith("-n") for a in cmd):
        # 1 本の手で回すときは pytest の追加部品を読み込まない（起こすだけで 0.5 秒・2026-12-25）。
        # 同時に py_fails で落ちた所の値も控え、落ちた後にもう 1 度同じ試験を回し直す往復を消す。
        env["PYTEST_DISABLE_PLUGIN_AUTOLOAD"] = "1"
        cmd[3:3] = ["-o", "addopts="]
        try:
            import tempfile as _tf
            fd, fails_path = _tf.mkstemp(prefix="py_fails_", suffix=".jsonl")
            os.close(fd)
            env["PY_FAILS"] = fails_path
            env["PYTHONPATH"] = os.pathsep.join(x for x in (here, env.get("PYTHONPATH", "")) if x)
            cmd[3:3] = ["-p", "py_fails"]
        except OSError:
            fails_path = ""
    try:
        r = subprocess.run(cmd, cwd=here, capture_output=True, timeout=900, env=env, stdin=subprocess.DEVNULL,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        if fails_path and r.returncode != 0 and os.path.exists(fails_path) and os.path.getsize(fails_path) > 0:
            try:
                import json as _fj
                import py_fails as _pf
                with open(fails_path, encoding="utf-8") as f:
                    _pf.stash_records(here, [_fj.loads(ln) for ln in f if ln.strip()])
            except Exception:
                pass
    except subprocess.TimeoutExpired:
        return "[NG] 道具の試験が 900 秒で終わらなかったので止めました。"
    finally:
        if fails_path:
            try:
                os.unlink(fails_path)
            except OSError:
                pass
    sec = time.perf_counter() - t0
    out = (r.stdout + r.stderr).decode("utf-8", "replace").replace("\r\n", "\n")
    lines = [ln for ln in out.split("\n") if ln.strip()]
    head = f"[{'OK' if r.returncode == 0 else 'NG'}] 道具の試験（{sec:.1f} 秒）"
    if r.returncode == 0:
        keep = [ln for ln in lines if re.search(r"passed|failed|error|skipped|slowest|^\s*[\d.]+s (call|setup|teardown)", ln)]
        return head + "\n" + "\n".join((keep or lines)[-25:])
    body = "\n".join(lines)
    return head + "\n" + (("…（前略）\n" + body[-6000:]) if len(body) > 6000 else body)



def cmd_pytest(args):
    """vba("pytest [ファイル|-k 語|--durations=N]")：道具そのものの試験（引数なしで全部）。"""
    res = run_tool_tests(getattr(args, "pytest_args", None))
    print(res)
    return res.startswith("[OK]")


def _py_fix_test_args(test):
    """py_fix の test の読み方: ""=おまかせ（当たる試験） / None=回さない / []=全部 / [...]=pytest に渡す引数。"""
    import shlex as _shlex
    t = (test or "").strip()
    if not t:
        return ""
    if t.lower() in ("none", "no", "-", "回さない"):
        return None
    if t.lower() in ("all", "全部"):
        return []
    # posix=False は \\ の番地を守る代わりに引用符を残す。外側だけ外す（-k "a or b" が引用符ごと pytest に渡ると文法エラーになる・2026-12-24）
    return [a[1:-1] if len(a) > 1 and a[0] == a[-1] and a[0] in "\"'" else a for a in _shlex.split(t, posix=False)]


def _related_test_files(root, stems):
    """直したモジュール（stems）を読み込む試験ファイル（試験を 1 本ずつ選べないときの控え）。"""
    tests = []
    for tf in sorted(root.glob("test_*.py")):
        src = tf.read_text(encoding="utf-8", errors="replace")
        if tf.stem in stems or any(re.search(rf"^\s*(import|from)\s+[\w., ]*\b{re.escape(s)}\b", src, re.M) for s in stems):
            tests.append(tf.name)
    return tests


def py_fix_core(edits="", test="", undo=False, root=None, reload_fn=None, run_tests=None, background=True, info=None):
    """直す・構文の確かめ・読み直し・当たる試験までを 1 回で回す（中身は _py_fix_run）。
    結末（通った・外れた理由・秒・直した関数の名前）を .py_turns.jsonl に 1 行残す（stats --fix が読む・2026-12-24）。
    background=False: 全部の試験を裏で回さない（すぐ後に公開するとき。公開は全部の試験を自分で回す）。
    info: 辞書を渡せば、結末（"ok"＝書いて試験まで通ったか・"why"＝外れた理由 など）を入れて返す。"""
    import os as _os
    import time as _time
    t0, info = _time.perf_counter(), {} if info is None else info
    info["background"] = background
    try:
        res = _py_fix_run(edits, test, undo, root, reload_fn, run_tests, info)
    except Exception as e:                       # 理由の無い「Error executing tool」だけが返り、直しが書かれたかも分からなかった（2026-12-25）
        import py_fails
        info.update(ok=False, why="crash")
        res = py_fails.crash_text(e, _os.path.dirname(_os.path.abspath(__file__))) + (
            "\n直しは書いてあります（試験の結果は出ていません。戻すなら py_fix(undo=True)）。" if info.get("wrote") else "\n1 文字も書いていません。")
    if info.get("ok") and not undo and "vbam_turbo" in str(edits) and "turbo-apply " not in str(res):   # 台本を手で書かせない（2026-12-29）
        res += '\n[開いているブックへ] 台本を書かない: py_fix(run="vba_manager.py turbo-apply ブック名") の 1 手（控え→部品→全体コンパイル→保存→全部の画面を 1 枚の写真に・数秒）。'
    if len(info) > 1:
        try:
            import vbam_pytools as _vpt
            _vpt.log_fixed(res, info, _time.perf_counter() - t0, root)
        except Exception:                    # 残せなくても、直しは済んでいる（この直しで記録の部品を変えたときなど）
            pass
    return res


def _py_fix_run(edits, test, undo, root, reload_fn, run_tests, info):
    """直す・構文の確かめ・読み直し・当たる試験までを 1 回で回す（2026-12-04）。

    edits: [{"file": 道具のフォルダからの相対パス, "old": 直す前の文, "new": 直した後の文}, ...]（JSON 文字列でも可）。
      old は 1 か所に決まる長さで（"count": N なら N か所とも直す。数が違えば書かない。"func": 名前 で関数の中に絞る。
      "line": 行番号 なら、同じ文が何か所もあっても一番近い 1 か所）。字下げ・空白・全角半角・行番号の写し違いは道具が合わせる。
      old を "" にして無いファイルを名指しするか、{"file", "content": 全文} で新しく作る。
      .py は名前でも直せる（py_symbols.apply_symbol_edit・GAS マネージャーと共通）: {"file", "symbol": "Cls.meth", "body": def の全文}
      ＝丸ごと差し替え / {"file", "symbol", "delete": true}＝消す / {"file", "after" か "before": 名前, "body": 足す本文}。
      どれか 1 本でも当たらない・構文が壊れる・知らない名前を使う・呼び元と合わなくなるなら、1 文字も書かずに理由を返す
      （呼び元の止めは、どれか 1 本に "force": true で外せる）。書かずに返したときは頼みを覚えておくので、
      外れた物だけ {"redo": 番号, "old": …, "new": …} で送り直せる（ほかは前の頼みのまま・2026-12-24）。
    edits に {"accept": "all"} を並べると、この直しで古くなった試験の期待を、道具が実際の値に書き直して見せる（py_fails・2026-12-25）。
      試験が落ちた返事に出た下書きだけを当てるなら {"accept": [番号, …]}。
    test: ""=直した関数を通る試験だけ先に回し、全部は裏で回す / "none"=回さない / それ以外=pytest に渡す引数。
      "all" は、直しと並んでいれば "" と同じ（全部は裏で 1 回）。edits が無くて test があれば、何も書かずに試験だけ回す（読み直しも控えもしない・2026-12-24）。
    undo: True で直前の py_fix を元に戻す（読み直しまでする）。
    """
    import difflib
    import shutil
    import tempfile
    import time as _time
    import json as _json
    import os as _os
    import re as _re
    from pathlib import Path as _P

    import py_fails as _pf
    import py_hand as _ph
    import py_symbols as _pysym
    import vbam_pytools as _vpt

    root = _P(root).resolve()
    text_ext = {".py", ".json", ".md", ".js", ".gs", ".html", ".txt", ".yml", ".yaml", ".ini", ".toml", ".css", ".tsv"}
    bak_base = _P(tempfile.gettempdir()) / "py_fix_backup" / _re.sub(r"[^\w.-]", "_", root.name)
    last_file = bak_base / "last.json"
    t0 = _time.perf_counter()

    def _reload():
        if reload_fn is None:
            return ""
        try:
            r = str(reload_fn())
            return "読み直し: " + ("済み" if ("SUCCESS" in r or "読み直しました" in r) else r.splitlines()[0][:120])
        except Exception as e:
            return f"読み直し: 失敗（{e}）"

    def _own(paths):
        """自分で書いた分を、手直しの見張り（py_hand）に覚え直させる。"""
        try:
            _ph.register(root, _vpt.Hand.PATS, paths)
        except Exception:                    # 覚え直せなくても、直しは済んでいる
            pass

    def _told(res, before=None):
        """落ちた試験の返事を、次の 1 手で直せる材料（期待の書き直しの下書き・落ちた所の前後と両辺の値）に替える → (文, 材料)。"""
        text = str(res)
        got = {} if text.startswith("[OK]") else _pf.look(text, root, before=before)
        if not got:
            return text, got
        last = next((ln.strip("= ") for ln in reversed(text.splitlines()) if _re.search(r"\d+ (?:failed|error)", ln)), "")
        return f"{text.splitlines()[0]} {last}\n{_pf.describe(got, root)}", got

    if undo:
        if not last_file.exists():
            return "[NG] 戻せる py_fix がありません。"
        import vbam_testpick as _tp
        _tp.bg_cancel()                      # 戻す前の直しで回っている裏の試験は、もう当てにならない
        last = _json.loads(last_file.read_text(encoding="utf-8"))
        back, same = [], []
        for item in last.get("files", []):
            p = _P(item["path"])
            was = p.read_bytes().decode("utf-8-sig", "replace") if p.exists() else ""
            if item.get("created"):
                if p.exists():
                    p.unlink()
                back.append(f"- {p.relative_to(root)}（作ったファイルを消した）")
            else:
                shutil.copy2(item["backup"], p)
                same.append((p.relative_to(root).as_posix(), was, p.read_bytes().decode("utf-8-sig", "replace")))
                back.append(f"- {p.relative_to(root)}")
        last_file.unlink()
        info.update(undo=True, ok=True)
        _own([x["path"] for x in last.get("files", [])])
        back += _ph.share(root, same)        # もう一方のマネージャーに写した分も戻す
        return "[OK] 直前の py_fix を戻しました\n" + "\n".join(back) + "\n" + _reload()

    if isinstance(edits, str):
        edits = _json.loads(edits) if edits.strip() else []
    if isinstance(edits, dict):
        edits = [edits]
    if not edits:
        args = _py_fix_test_args(test)
        if run_tests is None or args is None or args == "":
            return ("使い方: py_fix(edits=[{\"file\": \"相対パス\", \"old\": \"直す前\", \"new\": \"直した後\"}], test=\"\")"
                    " / 試験だけ回すなら py_fix(test=\"all\") か py_fix(test=\"test_x.py -k 語\")")
        if args == []:
            import vbam_testpick as _tp
            had = _tp.bg_result(root)        # いまの中身のまま裏で回してあれば、回し直さない
            if had:
                return had
        return f"{_told(run_tests(args))[0]}\n（試験だけ・何も直していません・全体 {_time.perf_counter() - t0:.1f} 秒）"

    pend_file = bak_base / f"pending_{_vpt.sid() or _os.getpid()}.json"      # 会話ごと（ほかの会話の頼みを当ててしまわない）
    info["redo"] = sum(1 for e in edits if isinstance(e, dict) and e.get("redo"))
    edits, redo_err = _vpt.take_pending(pend_file, edits)
    rewrite = _pf.wants_rewrite(edits)       # {"accept": "all"}＝この直しで古くなる試験の期待は、その場で書き直してよい
    if not redo_err:
        edits, redo_err = _pf.open_accept(edits, root)
    info.update(n=len(edits), files=sorted({str(e.get("file") or e.get("path") or "") for e in edits if isinstance(e, dict)}))
    if redo_err:
        info["why"] = "redo"
        return f"[NG] 1 文字も書いていません\n- {redo_err}"
    edits, x_errs, x_notes = _pysym.expand_edits(edits, root)     # start/end・after_line・from の短い書き方を開く

    plan = {}     # path -> {"orig", "cur", "nl", "bom", "created"}
    errs = []
    missed = []   # 外れた物の番号
    sym_notes = []
    loose_notes = list(x_notes)

    def _ng(why, text, who=()):
        """書かずに返す。頼みは覚えておき、外れた物だけ送り直せばよいことを添える。"""
        info["why"] = why
        _vpt.keep_pending(pend_file, edits + ([{"accept": "all"}] if rewrite else []))
        who = sorted(set(who))
        if len(edits) > 1 and who:
            text += (f'\n送り直すのは外れた物の、違っていた所だけでよい: py_fix(edits=[{{"redo": {who[0]}, "{"old" if why == "miss" else "new"}": "…"}}])'
                     f"（{'・'.join(map(str, who))} 本目。ほかの {len(edits) - len(who)} 本は道具が覚えている）")
        return text

    if x_errs:
        return _ng("miss", "[NG] 1 文字も書いていません\n" + "\n".join(f"- {x}" for x in x_errs),
                   [int(x.split()[0]) for x in x_errs])

    def _who(path):
        """そのファイルを直す頼みの番号（構文が壊れた・知らない名前のとき、どれを直せばよいか）。"""
        return [k for k, e in enumerate(edits, 1)
                if isinstance(e, dict) and (root / str(e.get("file") or e.get("path") or "")).resolve() == path]

    def _where(cur, seg, scope_s, o, py=False):
        """直す前の文が出てくる行（L12・L40 …。12 か所まで）。.py なら、どの関数の中かも。"""
        at, k0 = [], seg.find(o)
        while k0 >= 0 and len(at) < 12:
            at.append(cur.count("\n", 0, scope_s + k0) + 1)
            k0 = seg.find(o, k0 + len(o))
        if not at:
            return ""
        tree = _pysym.tree_of(cur) if py else None
        defs = [d for d in _pysym.all_defs(tree) if not d.in_func] if tree is not None else []
        inside = []
        for ln in at:
            nm = [d.qual for d in defs if d.start <= ln <= d.end]
            if nm and nm[-1] not in inside:
                inside.append(nm[-1])
        return "（" + "・".join(f"L{ln}" for ln in at) + "）" + (f"〔{'・'.join(inside[:6])} の中〕" if inside else "")

    for i, e in enumerate(edits, 1):
        if len(errs) > len(missed):
            missed.append(i - 1)
        f = e.get("file") or e.get("path")
        sym = _pysym.is_symbol_edit(e)
        if "content" in e and "old" not in e and not sym:
            # {"file", "content"} は新しいファイルを丸ごと作る（あるファイルは上書きしない）
            if f and (root / f).exists():
                errs.append(f"{i} 本目 {f}: もうあるファイルです。content は新しく作るときだけ（直すなら old/new か symbol）")
                continue
            e = {**e, "old": "", "new": e["content"]}
        old = e.get("old", e.get("target"))
        new = e.get("new", e.get("replacement"))
        if not f or (not sym and (old is None or new is None)):
            errs.append(f"{i} 本目: file・old・new が要ります（名前で直すなら file・symbol・body）")
            continue
        p = _P(f) if _os.path.isabs(f) else (root / f)
        p = p.resolve()
        if root not in p.parents:
            errs.append(f"{i} 本目: 道具のフォルダの外は直しません: {f}")
            continue
        if p.suffix.lower() not in text_ext and p.name not in (".gitignore", ".gitattributes", "LICENSE"):
            errs.append(f"{i} 本目: {p.suffix} は直しません（.bas 等の CP932 のファイルは VBA の手で）: {f}")
            continue
        if sym and p.suffix.lower() != ".py":
            errs.append(f"{i} 本目 {f}: 名前で直せるのは .py だけです（ほかは old/new で）")
            continue
        if p not in plan:
            if p.exists():
                raw = p.read_bytes()
                bom = raw.startswith(b"\xef\xbb\xbf")
                try:
                    txt = raw.decode("utf-8-sig")
                except UnicodeDecodeError:
                    errs.append(f"{i} 本目: UTF-8 で読めないので直しません: {f}")
                    continue
                plan[p] = {"orig": txt, "cur": txt, "nl": "\r\n" if "\r\n" in txt else "\n", "bom": bom, "created": False}
            elif old == "" and not sym:
                plan[p] = {"orig": "", "cur": "", "nl": "\n", "bom": False, "created": True}
            else:
                errs.append(f"{i} 本目: ファイルがありません: {f}")
                continue
        st = plan[p]
        nl = st["nl"]
        if sym:
            # 名前で直す（Serena に学んだ・2026-12-10）: 直す前の文を写さず、関数・クラスを名前で指して差し替え・足し・消す
            try:
                st["cur"], s_note = _pysym.apply_symbol_edit(st["cur"], e, nl=nl)
                sym_notes.append(s_note)
            except _pysym.SymbolEditError as s_err:
                errs.append(f"{i} 本目 {f}: {s_err}")
            continue
        o = old.replace("\r\n", "\n").replace("\n", nl)
        n = new.replace("\r\n", "\n").replace("\n", nl)
        if o == "":
            if st["cur"]:
                errs.append(f"{i} 本目: old が空なのは新しいファイルを作るときだけです: {f}")
            else:
                st["cur"] = n
            continue
        scope_s, scope_e = 0, len(st["cur"])
        func_scope = str(e.get("func") or e.get("function") or "").strip()
        if func_scope and p.suffix.lower() == ".py":
            try:
                scope_s, scope_e = _pysym.def_char_span(st["cur"], func_scope)
            except _pysym.SymbolEditError as fs_err:
                errs.append(f"{i} 本目 {f}（func={func_scope}）: {fs_err}")
                continue
        seg = st["cur"][scope_s:scope_e]
        c = seg.count(o)
        is_py = p.suffix.lower() == ".py"
        want_n = e.get("count")
        if want_n not in (None, "", False):
            # 同じ文を全部直す（Serena の expected_count に学んだ）: 数が合うときだけ全部置き換え、合わなければ場所を返して書かない
            try:
                want_n = int(want_n)
            except (TypeError, ValueError):
                errs.append(f'{i} 本目 {f}: count は数で書いてください（例 "count": 3）')
                continue
            if want_n >= 1 and c == want_n:
                st["cur"] = st["cur"][:scope_s] + seg.replace(o, n) + st["cur"][scope_e:]
                continue
            where = _where(st["cur"], seg, scope_s, o, is_py)
            errs.append(f"{i} 本目 {f}: 直す前の文が {c} か所{where}あり、count の {want_n} と合いません。"
                        "数を合わせるか、func で関数の中に絞ってください")
            continue
        if c == 1 and o in n and n != o and len(n.strip()) >= 12 and seg.count(n) == 1 and 0 <= seg.find(o) - seg.find(n) <= len(n) - len(o):
            # 同じ直しの送り直し（足した文の中に元の文が残る形）を 2 度当てない
            loose_notes.append(f"{i} 本目は、もうこの形になっているので何もしていない（L{st['cur'].count(chr(10), 0, scope_s + seg.find(n)) + 1}）")
            continue
        if c > 1 and str(e.get("line") or "").lstrip("Ll").isdigit():
            # 行番号を添えてあれば、一番近い 1 か所（前の直しで少しずれていてもよい。離れすぎ・同じ近さなら決めない）
            aim, spots, k0 = int(str(e["line"]).lstrip("Ll")), [], seg.find(o)
            while k0 >= 0:
                spots.append((abs(st["cur"].count("\n", 0, scope_s + k0) + 1 - aim), k0))
                k0 = seg.find(o, k0 + len(o))
            spots.sort()
            if spots[0][0] <= 40 and spots[0][0] < spots[1][0]:
                k0 = scope_s + spots[0][1]
                st["cur"] = st["cur"][:k0] + n + st["cur"][k0 + len(o):]
                continue
        if c > 1:
            where = _where(st["cur"], seg, scope_s, o, is_py)
            errs.append(f"{i} 本目 {f}: 直す前の文が {c} か所{where}。1 か所に決まるよう前後を足すか、"
                        f'全部直すなら "count": {c}、関数の中だけなら "func": "関数の名前"、近い 1 か所なら "line": 行番号')
            continue
        if c != 1:
            # 字面で当たらなくても、行番号・字下げ・空白・全角半角の写し違いだけなら合わせて当てる（2026-12-24）
            seg_n = seg.replace("\r\n", "\n")
            hit = _pysym.loose_match(seg_n, old.replace("\r\n", "\n"), new.replace("\r\n", "\n")) \
                if nl == "\n" or seg.count("\n") == seg.count("\r\n") else None
            if hit:
                a0, b0, put, what = hit
                at = st["cur"].count("\n", 0, scope_s) + seg_n.count("\n", 0, a0) + 1
                st["cur"] = st["cur"][:scope_s] + (seg_n[:a0] + put + seg_n[b0:]).replace("\n", nl) + st["cur"][scope_e:]
                loose_notes.append(f"{i} 本目は{what}（L{at}）")
                continue
            if seg.count(n) == 1 and (o in st["orig"] or len(n.strip()) >= 40):
                # この回の前の直し（accept など）か、前の回で、もう直っている
                loose_notes.append(f"{i} 本目は、もうこの形になっているので何もしていない（L{st['cur'].count(chr(10), 0, scope_s + seg.find(n)) + 1}）")
                continue
            near = _pysym.near_text(st["cur"].replace("\r\n", "\n"), old.replace("\r\n", "\n"))
            errs.append(f"{i} 本目 {f}: 直す前の文が 0 か所。"
                        + (f"一番近い所の実物:\n{near}" if near else "似た所も見つかりません（py_inspect で読み直す）"))
            continue
        st["cur"] = st["cur"][:scope_s] + seg.replace(o, n, 1) + st["cur"][scope_e:]
    if len(errs) > len(missed):
        missed.append(len(edits))
    if errs:
        return _ng("miss", "[NG] 1 文字も書いていません\n" + "\n".join(f"- {x}" for x in errs), missed)

    for p, st in plan.items():
        if p.suffix == ".py":
            try:
                compile(st["cur"], str(p), "exec")
            except SyntaxError as se:
                ln = (st["cur"].split(st["nl"]) + [""])[max(0, (se.lineno or 1) - 1)]
                return _ng("syntax", f"[NG] 1 文字も書いていません（構文が壊れる）\n- {p.relative_to(root)}:{se.lineno}: {se.msg}\n"
                           f"    {ln.strip()[:160]}", _who(p))
            if not st["created"]:
                st["cur"], added_imp = _pysym.add_missing_imports(st["orig"], st["cur"], p.parent)
                if added_imp:
                    loose_notes.append(f"{p.name} に足りない {'・'.join(added_imp)} を足した")
                undef = _pysym.undefined_names(st["orig"], st["cur"])
                if undef:
                    # 確かめの往復を省くため、そのファイルの頭の import を添える（GAS マネージャーと同じ）
                    imps = [ln.strip() for ln in st["cur"].splitlines()[:60] if ln.startswith(("import ", "from "))][:12]
                    return _ng("undef", "[NG] 1 文字も書いていません（未定義変数の疑い・NameError 防止）\n"
                               + "\n".join(f"- {p.relative_to(root)}: {u}" for u in undef[:8])
                               + (("\n[このファイルの import]\n  " + "\n  ".join(imps)) if imps else ""), _who(p))
        elif p.suffix == ".json":
            try:
                _json.loads(st["cur"])
            except ValueError as je:
                return _ng("json", f"[NG] 1 文字も書いていません（JSON が壊れる）\n- {p.relative_to(root)}: {je}", _who(p))

    # 引数を変えた・消した関数の呼び元がまだ合うかを、書く前に確かめる（Serena の参照探しに学んだ・2026-12-10）
    caller_notes = []
    py_changes = [(p.relative_to(root).as_posix(), st["orig"], st["cur"])
                  for p, st in plan.items() if p.suffix == ".py" and not st["created"] and st["orig"] != st["cur"]]
    if py_changes:
        try:
            cc_over = {p.relative_to(root).as_posix(): st["cur"] for p, st in plan.items() if p.suffix == ".py"}
            cc_hard, caller_notes = _pysym.check_callers(root, py_changes, overrides=cc_over)
        except Exception as cc_err:
            cc_hard, caller_notes = [], [f"呼び元の確かめは飛ばしました（{type(cc_err).__name__}: {cc_err}）"]
        if cc_hard and not any(isinstance(x, dict) and x.get("force") for x in edits):
            return _ng("caller", "[NG] 1 文字も書いていません（呼び元と合わなくなる）\n" + "\n".join(f"- {x}" for x in cc_hard)
                       + "\n直し方: 呼び元も同じ回の edits で直すか、足した引数に既定値を付けて前の呼び方も通す。"
                         'わかって進めるなら、どれか 1 本に "force": true。\n今の頼みは道具が覚えている＝'
                         '呼び元の直しだけなら py_fix(edits=[{"redo": 1}, {"file": …, "old": …, "new": …}])、'
                         '進めるなら py_fix(edits=[{"redo": 1, "force": true}])')
        if cc_hard:
            caller_notes = ["force で進めた（合わない呼び元が残る）: " + " / ".join(cc_hard[:4])] + caller_notes
    bak_dir = bak_base / _time.strftime("%Y%m%d_%H%M%S")
    bak_dir.mkdir(parents=True, exist_ok=True)
    rec = []
    report = []
    for k, (p, st) in enumerate(plan.items()):
        if st["created"]:
            p.parent.mkdir(parents=True, exist_ok=True)
            rec.append({"path": str(p), "created": True})
        else:
            b = bak_dir / f"{k}_{p.name}"
            shutil.copy2(p, b)
            rec.append({"path": str(p), "backup": str(b)})
        data = st["cur"].encode("utf-8")
        p.write_bytes((b"\xef\xbb\xbf" if st["bom"] else b"") + data)
        a, b2 = st["orig"].split(st["nl"]), st["cur"].split(st["nl"])
        ops = difflib.SequenceMatcher(None, a, b2, autojunk=False).get_opcodes()
        plus = sum(j2 - j1 for tag, i1, i2, j1, j2 in ops if tag != "equal")
        minus = sum(i2 - i1 for tag, i1, i2, j1, j2 in ops if tag != "equal")
        rows = []
        for tag, i1, i2, j1, j2 in ops:
            if tag == "delete":
                # 消しただけの所（この行の前で消えた行の数。[見直し] はここから先の関数を直した関数に数えない）
                rows.append(f"{j1 + 1}(−{i2 - i1})")
            elif tag != "equal":
                rows.append(f"{j1 + 1}" if j2 - j1 <= 1 else f"{j1 + 1}-{j2}")
        report.append(f"- {p.relative_to(root)}: {', '.join(rows[:8]) or '-'} 行目（+{plus} −{minus}）" + ("（新しく作った）" if st["created"] else ""))
    last_file.write_text(_json.dumps({"files": rec}, ensure_ascii=False), encoding="utf-8")
    info["wrote"] = True
    pend_file.unlink(missing_ok=True)
    _own(list(plan))
    if loose_notes:
        info["loose"] = len(loose_notes)

    out = [f"[OK] 直しました（{len(plan)} ファイル・{len(edits)} か所）"] + report
    if loose_notes:
        out.append("写し違いを合わせた: " + " / ".join(loose_notes[:6]))
    if sym_notes:
        out.append("名前で: " + " / ".join(sym_notes[:6]))
    out.extend("[呼び元] " + x for x in caller_notes[:4])
    reloading, reload_at, reload_res = None, len(out), []
    if any(p.suffix == ".py" for p in plan):
        # 読み直しは試験（別のプロセス）と同時に回す（順に回すと毎回 1.5 秒の上乗せ・2026-12-25）
        import threading as _threading
        reloading = _threading.Thread(target=lambda: reload_res.append(_reload()))

    args = _py_fix_test_args(test)
    if args == [] and info.get("background"):
        test = args = ""                     # 直すたびに全部を待つと、当たる試験の 2 秒が 15 秒になる
        out.append('（test="all" は「当たる試験を先に・全部は裏で 1 回」に読み替えた。待たなくてよい）')
    picked = None
    if args == "":
        # 直した関数を通る試験だけを先に回す（モジュールを読み込む試験を丸ごと回すと、1 本の関数の直しで 800 本・2026-12-24）
        import vbam_testpick as _tp
        py_all = [(p.relative_to(root).as_posix(), st["orig"], st["cur"]) for p, st in plan.items() if p.suffix == ".py"]
        try:
            picked = _tp.pick(py_all, root)
            info["fns"] = picked.get("funcs", [])
            args = picked["ids"] or None
        except Exception as pk_err:
            args = _related_test_files(root, {p.stem for p in plan if p.suffix == ".py"}) or None
            out.append(f"（試験を選ぶ所が落ちたので、ファイルごと回した: {type(pk_err).__name__}: {pk_err}）")
        if not args:
            out.append('試験: 直した所を通る試験はありません（全部なら test="all"）')
    if reloading is not None:
        reloading.start()                    # 試験を選び終えてから（選ぶ所と同時だと取り合って遅くなる）
    passed, accepted_changes = True, []
    if args is not None and run_tests is not None:
        t1 = _time.perf_counter()
        res = run_tests(args)
        passed = str(res).startswith("[OK]")
        if not passed:
            res, got = _told(res, {p.relative_to(root).as_posix(): st["orig"] for p, st in plan.items() if p.name.startswith("test_")})
            if rewrite and got and got["texts"] and not got["stuck"] and len(got["ids"]) <= _pf.MAX_TESTS:
                res, passed = _pf.rewrite_now(got, root, last_file), True
                info["accepted"] = len(got["drafts"])
                accepted_changes = [(rel, old, new) for rel, (old, new) in got["texts"].items()]
                _own([root / rel for rel in got["texts"]])
        info.update(tests=len(args), tsec=round(_time.perf_counter() - t1, 1))
        if not passed:
            info["why"] = "test"
        if picked and picked["total"] > len(args):
            res = f"{res}\n（直した所を通る {picked['total']} 本のうち、近い {len(args)} 本を先に回した）"
        out.append(res)
    if reloading is not None:
        reloading.join()
        out.insert(reload_at, reload_res[0] if reload_res else "")
    info["ok"] = passed
    share_items = [(p.relative_to(root).as_posix(), st["orig"], st["cur"]) for p, st in plan.items() if not st["created"]] + accepted_changes
    out += _ph.share(root, share_items, passed)
    wants = _py_fix_test_args(test)          # None＝回さない・[]＝もう全部を回した
    if passed and info.get("background") and wants is not None and wants != [] and run_tests is not None:
        try:
            import vbam_testpick as _tp
            # 当たる試験・share と CPU を奪い合わないよう、前の確かめが通った後に裏を始める
            _tp.pretest_start(root)
            if _tp.bg_start(root):
                out.append("全部の試験は裏で回しています（待たなくてよい。落ちたら次の返事か、会話の終わりに知らせる）")
        except Exception as bg_err:
            out.append(f"（全部の試験を裏で始められませんでした: {type(bg_err).__name__}: {bg_err}。test=\"all\" で確かめる）")
    out.append(f"（全体 {_time.perf_counter() - t0:.1f} 秒・戻すなら py_fix(undo=True)）")
    return "\n".join(x for x in out if x)


def _command_table():
    """コマンド名→実装の対応表（main と batch で共用）。各実装は呼び出し台帳つきで包んで返す"""
    return {name: _logged(fn) for name, fn in _raw_command_table().items()}


def _cmd_shelf_entry(args):
    if getattr(args, 'train', False):
        import vbam_train
        return vbam_train.cmd_train(args)
    if getattr(args, 'misses', False):
        import vbam_prefire as vp
        return vp.cmd_shelf_misses(args)
    return cmd_shelf(args)


def _raw_command_table():
    """コマンド名→実装の対応表（包み無し）"""
    return {
        "check":             cmd_check,
        "lint":              cmd_lint,
        "check-bas":         cmd_check_bas,
        "inspect-gui":       cmd_inspect_gui,
        "capabilities":      cmd_capabilities,
        "rules":             cmd_rules,
        "metrics":           cmd_metrics,
        "process":           cmd_process,
        "diag":              cmd_diag,
        "setup-check":       cmd_setup_check,
        "list-open":         cmd_list_open,
        "list":              cmd_list,
        "list-modules":      cmd_list_modules,
        "list-forms":        cmd_list_forms,
        "active-form":       cmd_active_form,
        "開いているフォーム": cmd_active_form,
        "get":               cmd_get,
        "replace-procedure": cmd_replace_procedure,
        "patch-procedure":   cmd_patch_procedure,
        "add-procedure":     cmd_add_procedure,
        "add-module":        cmd_add_module,
        "delete-procedure":  cmd_delete_procedure,
        "grep":              cmd_grep,
        "code-replace":      cmd_code_replace,
        "docs":              cmd_docs,
        "call-graph":        cmd_call_graph,
        "flow":              cmd_flow,            # 2026-10-01 マクロの流れ図（Mermaid）
        "structure":         cmd_structure,       # 2026-10-01 値を出さずに構造だけ（オフィス田中の診断ツールに学ぶ）
        "構造":              cmd_structure,
        "xray":              cmd_xray,            # 2026-11-06 シートのレントゲン（地図）
        "レントゲン":          cmd_xray,
        "dock":              cmd_dock,            # 2026-11-05 点検の部品を 1 回で撃って 1 枚に
        "ドック":             cmd_dock,
        "no-values":         cmd_no_values,       # 2026-10-01 値なしの切り替え（AI に値を渡さない）
        "値なし":             cmd_no_values,
        "流れ図":              cmd_flow,
        "checkup":           cmd_checkup,
        "健康診断":            cmd_checkup,
        "test":              cmd_test,
        "テスト":              cmd_test,
        "pytest":            cmd_pytest,
        "道具の試験":          cmd_pytest,
        "impact":            cmd_impact,
        "影響範囲":            cmd_impact,
        "replace-module":    cmd_replace_module,
        "import-module":     cmd_import_module,
        "delete-module":     cmd_delete_module,
        "export-module":     cmd_export_module,
        "export-all":        cmd_export_all,
        "form-to-vba":       cmd_form_to_vba,
        "フォーム書き出し":       cmd_form_to_vba,
        "form-inspect":      cmd_form_inspect,
        "inspect-form":      cmd_form_inspect,
        "list-backups":      cmd_list_backups,
        "stats":             cmd_stats,
        "restore":           cmd_restore,
        "reorder-macro":     cmd_reorder_macro,
        "list-shortcuts":    cmd_list_shortcuts,
        "rename-procedure":  cmd_rename_procedure,
        "diff-module":       cmd_diff_module,
        "references":        cmd_references,
        "copy-modules":      cmd_copy_modules,
        "set-shortcut":      cmd_set_shortcut,
        "format-module":     cmd_format_module,
        "backup-prune":      cmd_backup_prune,
        "status":            cmd_status,
        "repair":            cmd_repair,          # 2026-09-17 修理の材料 1 手
        "versions":          cmd_versions,        # 2026-09-17 系譜（vbam_lineage）
        "history":           cmd_history,
        "list-file":         cmd_list_file,       # 2026-09-17 閉じたブック（oletools）
        "grep-files":        cmd_grep_files,
        "get-file":          cmd_get_file,        # 2026-12-24 閉じたブックの 1 本を見る
        "export-file":       cmd_export_file,
        "run-macro":         cmd_run_macro,
        "rehearse":          cmd_rehearse,
        "予行演習":            cmd_rehearse,
        "compile":           cmd_compile,
        "全体コンパイル":       cmd_compile,
        "gate":              cmd_gate,
        "関所":               cmd_gate,
        "read-range":        cmd_read_range,
        "read-selection":    cmd_read_selection,
        "sheet-info":        cmd_sheet_info,
        "seiri":             cmd_seiri,
        "表の整理":            cmd_seiri,
        "register-addin":    cmd_register_addin,
        "更新登録":            cmd_register_addin,
        "shelf":             _cmd_shelf_entry,
        "shelf-run":         cmd_shelf_run,
        "recipe-save":       cmd_recipe_save,
        "trace":             cmd_trace,
        "materials":         cmd_materials,
        "snapshot":          cmd_snapshot,
        "snapshot-diff":     cmd_snapshot_diff,
        "wiring":            cmd_wiring,
        "配線図":              cmd_wiring,
        "screenshot":        cmd_screenshot,
        "write-range":       cmd_write_range,
        "write-cells":       cmd_write_cells,
        "clear-range":       cmd_clear_range,
        "format-range":      cmd_format_range,
        "format":            cmd_format_range,
        "tidy":              cmd_tidy,
        "clean-table":       cmd_clean_table,
        "表の掃除":            cmd_clean_table,
        "audit":             cmd_audit,
        "diagnose":          cmd_diagnose,
        "style-map":         cmd_style_map,
        "build-sheet":       cmd_build_sheet,
        "form-test":         cmd_form_test,
        "form-build":        cmd_form_build,
        "form-from-table":   cmd_form_from_table,
        "html-form-module":  cmd_html_form_module,
        "html-form-from-table": cmd_html_form_from_table,
        "html-form-from-userform": cmd_html_form_from_userform,
        "html-form-shot":    cmd_html_form_shot,
        "html-form-check":   cmd_html_form_check,
        "html-form-test":    cmd_html_form_test,
        "turbo-module":      cmd_turbo_module,
        "turbo-apply":       cmd_turbo_apply,
        "turbo-from-userform": cmd_turbo_from_userform,
        "turbo-estimate":    cmd_turbo_estimate,
        "turbo-book":        cmd_turbo_book,
        "turbo-merge":       cmd_turbo_merge,
        "turbo-build":       cmd_turbo_build,
        "turbo-from-table":  cmd_turbo_from_table,
        "turbo-analyze":     cmd_turbo_analyze,
        "turbo-calendar":    cmd_turbo_calendar,
        "turbo-map":         cmd_turbo_map,
        "turbo-shift":       cmd_turbo_shift,
        "turbo-palette":     cmd_turbo_palette,
        "turbo-shot":        cmd_turbo_shot,
        "turbo-look":        cmd_turbo_look,
        "turbo-test":        cmd_turbo_test,
        "turbo-try":         cmd_turbo_try,
        "book-fix":          cmd_book_fix,
        "macro-try":         cmd_macro_try,
        "turbo-check":       cmd_turbo_check,
        "create-sample-table": cmd_create_sample_table,
        "form-set":          cmd_form_set,
        "form-lint":         cmd_form_lint,
        "form-survey":       cmd_form_survey,
        "agent":             cmd_agent,
        "エージェント":         cmd_agent,
        "set-key":           cmd_set_key,
        "キー設定":            cmd_set_key,
        "clear-key":         cmd_clear_key,
        "キー削除":            cmd_clear_key,
        "sheet":             cmd_sheet,
        "table":             cmd_table,
        "name":              cmd_name,
        "row":               cmd_row,
        "col":               cmd_col,
        "copy-range":        cmd_copy_range,
        "fill":              cmd_fill,
        "sort":              cmd_sort,
        "autofilter":        cmd_autofilter,
        "find":              cmd_find,
        "find-replace":      cmd_find_replace,
        "open":              cmd_open,
        "close":             cmd_close,
        "close-form":        cmd_close_form,
        "form-click":        cmd_form_click,
        "form-key":          cmd_form_key,
        "form-read":         cmd_form_read,
        "vbe-reset":         cmd_vbe_reset,
        "unstick":           cmd_unstick,
        "close-vbe":         cmd_close_vbe,
        "save":              cmd_save,
        "save-as":           cmd_save_as,
        "export-pdf":        cmd_export_pdf,
        "shape":             cmd_shape,
        "print-setup":       cmd_print_setup,
        "cond-format":       cmd_cond_format,
        "hyperlink":         cmd_hyperlink,
        "validation":        cmd_validation,
        "freeze":            cmd_freeze,
        "comment":           cmd_comment,
        "chart":             cmd_chart,
        "chart-config":      cmd_chart_config,
        "pivot-field":       cmd_pivot_field,
        "pivot-calc":        cmd_pivot_calc,
        "pivot":             cmd_pivot,
        "slicer":            cmd_slicer,
        "calc-mode":         cmd_calc_mode,
        "powerquery":        cmd_powerquery,
        "connection":        cmd_connection,
        "datamodel":         cmd_datamodel,
        "printer-list":      cmd_printer_list,
        "printer-setup":     cmd_printer_setup,
        "batch":             cmd_batch,
        "shell":             cmd_shell,
    }


def main():
    setup_encoding()
    parser = build_parser()
    if len(sys.argv) <= 1:
        parser.print_help()
        return
    # 未知オプションの黙殺はタイポを事故に変える（例: clear-range --content が
    # 「値のみクリア」でなく既定の全消し Clear() に化ける）。グローバルの
    # --visible/-v だけ許容し、それ以外の残留はエラーで止める（parse_command_tokens・MCP と同じ受け止め）。
    args, msg, notes = parse_command_tokens(parser, sys.argv[1:])
    for n in notes:
        print(n)
    if msg is not None:
        if msg:
            print(f"エラー: {msg}")
            sys.exit(1)
        sys.exit(0)

    cmds = _command_table()

    if args.command in cmds:
        ok = False
        try:
            try:
                ok = cmds[args.command](args)
            except SystemExit:
                raise
            except Exception as e:
                print(f"エラー: {e}")
                sys.exit(1)
        finally:
            cleanup_excel()
        # 明示的に False を返したコマンドは失敗(1)、それ以外は成功(0)
        sys.exit(0 if ok is not False else 1)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
