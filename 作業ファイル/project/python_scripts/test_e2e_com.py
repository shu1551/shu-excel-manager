"""実機の Excel / VBE を使う E2E テスト（オプトイン）。

  走らせ方:  py -m pytest test_e2e_com.py --run-e2e -q   ← Excel をすべて閉じてから
  既定では   py -m pytest -q          ← 純ロジックだけ（1〜2秒）でスキップされる

■ なぜ正式ファイルなのか（2026-07-14）
E2E がセッションごとの使い捨てスクリプトにしか無く、毎回書き直されていた。
その結果、同じ穴を何度も踏み直し「テストがまた落ちる」を繰り返していた。
ここに置いてある限り、書き直しは起きない。

■ ブックは試験が開いておく（2026-12-24）
道具は 2026-10-03 から、見えない Excel を自分で起こさない（アドインが外れる原因になるため）。
閉じたブックを渡されたら断る。だから試験の側が Excel を 1 つ起こし（bench）、使い捨ての
ブックを開いてから命令を撃つ。前は閉じたまま撃っていて、17 本が落ちていた。

■ 安全上の約束（過去の事故から）
  - シュウさんの Excel には絶対に触らない。既に Excel が起動していたら skip する
    （理由を名指しして止める。曖昧に落ちない）
  - 閉じる・止めるのは、試験が自分で起こした Excel だけ（PID で覚える）
  - ブックは毎回ユニークな一時パスに作る（固定パスは前回の残骸と衝突する）
  - 道具が書く記録・控え・受け渡しファイルは、全部一時フォルダへ逃がす（本物を汚さない）
  - Excel は DispatchEx で起こし、必ず畳む（ゾンビを残さない）
"""
import csv
import gc
import itertools
import json
import os
import shutil
import subprocess
import sys
import time

import pytest

pytestmark = pytest.mark.e2e

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

MOD_NAME = "TestMod"

MOD_CODE = (
    'Sub 一行完結(): Debug.Print 1: End Sub\r\n'
    'Sub 合計を出す()\r\n'
    '    Range("C1").Value = Range("A1").Value + Range("B1").Value\r\n'
    'End Sub\r\n'
    # --input-text の的: VBA の InputBox()（#32770/Edit）と Excel 内蔵の
    # Application.InputBox（bosa_sdm_XL9/EDTBX）を1本で両方出す
    'Sub 入力箱()\r\n'
    '    Range("D1").Value = InputBox("名前は？", "確認")\r\n'
    '    Range("D2").Value = Application.InputBox("範囲", "範囲", Type:=8).Address(False, False)\r\n'
    'End Sub\r\n'
)

# ブックを開いた拍子に Workbook_Open が走ったら、その痕跡がセルに残る
THISWB_CODE = (
    'Private Sub Workbook_Open()\r\n'
    '    Worksheets("本体").Range("Z1").Value = "OPENED"\r\n'
    'End Sub\r\n'
)

# 試験のブックの名前の頭（本物の記録・控え置き場に混ざっていないかを探す印でもある）
OUR_BOOKS = ("vbam_e2e", "vbam_gate", "e2e_meibo")


# ================================================================
# 土台
# ================================================================

def _excel_pids():
    """動いている EXCEL.EXE の PID（シュウさんの作業中 Excel を巻き込まないための門番）"""
    out = subprocess.run(
        ["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/FO", "CSV", "/NH"],
        capture_output=True, encoding="cp932", errors="replace", timeout=30).stdout or ""
    return {int(row[1]) for row in csv.reader(out.splitlines())
            if len(row) > 1 and row[0].upper() == "EXCEL.EXE"}


def _wait_no_excel(ours=(), limit=90.0):
    """ours（試験の Excel の PID）のほかに EXCEL.EXE が 1 つも無くなるまで待つ。無くなったら True。

    Excel の死は非同期で、Quit を撃ってから実測 2〜3 秒（負荷次第でもっと）かかる。
    死にきる前に次の操作を始めると、道具がその「まだ死んでいない Excel」に相乗りしてしまい、
    挙動が変わる。これがテストが実行ごとにコケたり通ったりする正体だった（2026-07-14 特定）。
    """
    t0 = time.monotonic()
    while _excel_pids() - set(ours):
        if time.monotonic() - t0 > limit:
            return False
        time.sleep(0.25)
    return True


def _contents(wb):
    """ブックの中身のうち、テストが見る所"""
    modules = sorted(str(c.Name) for c in wb.VBProject.VBComponents)
    code = ""
    if MOD_NAME in modules:
        cm = wb.VBProject.VBComponents(MOD_NAME).CodeModule
        code = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ""
    ws = wb.Worksheets("本体")
    return dict({a: ws.Range(a).Value for a in ("Z1", "C1", "D1", "D2")}, modules=modules, code=code)


class OwnExcel:
    """試験が自分で起こす、見えない Excel。最初に要るときに 1 つだけ起こし、試験の間は使い回す。

    起こしてすぐ閉じることを繰り返すと、ときどき終わるまでにちょうど 60 秒かかる（2026-12-24 に、止まっている
    Excel の待ちの中身を見て特定）。Excel は起動のあと裏でサインインの確認（Windows.Security.Authentication.
    OnlineId）をする。それが主スレッドの返事を待っている間に Quit が来ると、主スレッドのほうは裏の仕事の終わりを
    待つので、互いに待ち合って 60 秒の打ち切りまで動かない。だから起こす回数を減らし、閉じるのは
    起こしてから MIN_LIFE 秒たってからにする。
    """
    MIN_LIFE = 8.0                       # 裏の確認は、放っておくと起動の 5〜6 秒後に走る（実測）
    _seq = itertools.count(1)

    def __init__(self, root):
        self.root = os.path.normcase(str(root))          # 試験のブックは全部この下にある
        self._xl = self.pid = self.proc = None

    @property
    def xl(self):
        if self._xl is None:
            import win32api
            import win32com.client
            import win32con
            import win32process
            xl = win32com.client.DispatchEx("Excel.Application")
            if xl.Workbooks.Count:                       # 起こしたてなのにブックがある＝人の Excel に合流した
                pytest.skip("試験用の Excel を起こせず、使用中の Excel につながりました。触らずに止めます。")
            self.born = time.monotonic()
            self.pid = win32process.GetWindowThreadProcessId(xl.Hwnd)[1]
            self.proc = win32api.OpenProcess(win32con.SYNCHRONIZE | win32con.PROCESS_TERMINATE, False, self.pid)
            xl.Visible = False
            xl.DisplayAlerts = False
            self._xl = xl
        return self._xl

    @property
    def pids(self):
        return {self.pid} if self._xl is not None else set()

    def open(self, path, read_only=False):
        """ブックを開く。開く瞬間の Workbook_Open は起こさない（跡が付くのは、道具が起こしたときだけにする）"""
        self.xl.EnableEvents = False
        try:
            return self.xl.Workbooks.Open(str(path), 0, read_only)
        finally:
            self.xl.EnableEvents = True

    def new(self, path):
        """新しいブックを path に置いて返す（拡張子で形式を決める）。先に置くのは、close_books が置き場所で自分の物と見分けるため"""
        wb = self.xl.Workbooks.Add()
        try:
            wb.SaveAs(str(path), FileFormat={".xlsm": 52, ".xlsx": 51}[os.path.splitext(path)[1]])
        except Exception:
            wb.Close(SaveChanges=False)
            raise
        return wb

    def wb(self, path):
        """開いているブック"""
        return self.xl.Workbooks(os.path.basename(path))

    def peek(self, path):
        """ディスクの上のブックの中身。写しを開いて見るので、開いている本体には触らない"""
        stem, ext = os.path.splitext(path)
        wb = self.open(shutil.copyfile(path, f"{stem}_peek{next(self._seq)}{ext}"), read_only=True)
        try:
            return _contents(wb)
        finally:
            wb.Close(SaveChanges=False)

    def close_books(self):
        """試験のブックを保存せずに全部閉じる。ほかのブック（未保存の物も）は人の物かもしれないので、閉じずに見える形で渡して止まる。"""
        if self._xl is None:
            return
        for wb in list(self._xl.Workbooks):
            if os.path.normcase(wb.Path).startswith(self.root):
                wb.Close(SaveChanges=False)
        guests = [str(wb.Name) for wb in self._xl.Workbooks]
        if guests:
            self._xl.DisplayAlerts = self._xl.Visible = self._xl.UserControl = True
            self._xl = None
            pytest.fail("試験用の Excel に、試験の物でないブックが開かれています。閉じずに画面に出しました"
                        f"（用が済んだら、この Excel を閉じてください）: {'・'.join(guests)}")

    def settle(self):
        """1 本ごとの後片付け。返事をしない（マクロが回り続けている・落ちた）Excel は捨てる。"""
        import pywintypes
        try:
            self.close_books()
        except pywintypes.com_error:
            self.kill()

    def quit(self):
        """閉じて、EXCEL.EXE が終わるまで待つ。終わらなければ自分の 1 つだけを止める。"""
        import win32event
        self.settle()
        if self._xl is None:
            return
        time.sleep(max(0.0, self.MIN_LIFE - (time.monotonic() - self.born)))
        self._xl.Quit()
        # Quit を撃っても、Python 側が COM 参照を1つでも握っている限り EXCEL.EXE は死なない（2026-07-14 実測）。
        # 落ちたテストがあると、pytest が残した例外の記録が wb・ws を握っているので、それも手放す
        self._xl = None
        sys.last_value = sys.last_traceback = sys.last_exc = None
        gc.collect()
        if win32event.WaitForSingleObject(self.proc, 75_000) != win32event.WAIT_OBJECT_0:
            self.kill()

    def kill(self):
        """自分の Excel を強制終了する。人のブックの窓が 1 つでもあれば、しない。"""
        import pywintypes
        import win32api
        import win32gui
        import win32process
        titles = []

        def look(hwnd, _):
            if win32gui.GetClassName(hwnd) == "XLMAIN" and win32process.GetWindowThreadProcessId(hwnd)[1] == self.pid:
                titles.append(win32gui.GetWindowText(hwnd))
        win32gui.EnumWindows(look, None)
        guests = [t for t in titles if t and not t.startswith(OUR_BOOKS + ("Excel", "Microsoft Excel"))]
        if not guests:
            try:
                win32api.TerminateProcess(self.proc, 1)
            except pywintypes.error:
                pass                                     # もう終わっている
        self._xl = None                                  # 止めてから手放す（返事をしない Excel の参照は、手放すだけで固まる）
        assert not guests, f"返事をしない試験用の Excel に人のブックがあるので、止めずに残しました: {guests}"


@pytest.fixture(scope="session", autouse=True)
def guard_users_excel():
    """作業中の Excel があるなら、理由を言って止まる（曖昧に落ちない）

    見えている Excel を閉じてもこれが出る場合は、非表示・ブック0 の残骸 Excel が
    居座っている（過去に「アドインが効かない」を起こした型）。
    list-open / タスクマネージャで確認して始末してから再実行する。
    """
    if _excel_pids():
        pytest.skip(
            "Excel が起動しています。開いているブックを巻き込まないため E2E は行いません。\n"
            "  Excel を閉じてから --run-e2e してください。\n"
            "  閉じたはずなのに出る場合は、非表示の残骸 Excel が居ます"
            "（タスクマネージャの EXCEL.EXE を確認）。")
    yield


@pytest.fixture(scope="session", autouse=True)
def real_records_stay_clean(guard_users_excel, tmp_path_factory):
    """本物の呼び出しの記録（_calls.jsonl）と控え置き場に、試験の分が 1 つも混ざらないことを最後に確かめる。

    記録は「道具のどこが遅いか・何で落ちたか」を数える物なので、試験の行が混ざるとその数字が嘘になる。
    前は --run-e2e のたびに 30 行ほど足し、控え置き場にも使い捨てブックの控えを残していた（2026-12-24 まで）。
    """
    log = os.path.join(SCRIPT_DIR, "_calls.jsonl")
    folder = os.path.abspath(os.path.join(SCRIPT_DIR, "..", "..", "backups"))
    marks = OUR_BOOKS + (json.dumps(str(tmp_path_factory.getbasetemp()))[1:-1],)      # この回の一時フォルダ

    def backups():
        return {n for n in os.listdir(folder) if n.startswith(OUR_BOOKS)} if os.path.isdir(folder) else set()
    size, before = os.path.getsize(log) if os.path.exists(log) else 0, backups()
    yield
    added = ""
    if os.path.exists(log):
        with open(log, "rb") as f:
            f.seek(size)
            added = f.read().decode("utf-8", errors="replace")
    ours = [line for line in added.splitlines() if any(m in line for m in marks)]
    assert not ours, "本物の _calls.jsonl に試験の行が混ざった:\n" + "\n".join(ours[:5])
    assert backups() == before, f"本物の控え置き場に試験の控えが残った: {sorted(backups() - before)[:5]}"


@pytest.fixture(scope="session", autouse=True)
def com_apartment():
    """COM の初期化はセッションで1回だけ。CoUninitialize は「しない」。

    2026-07-14 に実測して分かった2つの罠:
      1. CoInitialize / CoUninitialize はスレッドごとの参照カウント。helper のたびに
         対で呼ぶと vbam_core.cleanup_excel() が内部で呼ぶ CoUninitialize と釣り合わず、
         生きた COM 参照を抱えたまま COM を落として**プロセスごと即死**する。
      2. 終了時に自分で CoUninitialize しても、pywin32 側に残った参照との兼ね合いで
         インタプリタ終了時に落ち、全テストが通っているのに**終了コードが 1 になる**。
    COM アパートメントの後始末はプロセス終了時に OS に任せるのが安全。
    """
    import pythoncom
    pythoncom.CoInitialize()
    yield
    # あえて CoUninitialize しない（上記2）。ゾンビ Excel は no_zombie_excel が見張る。


@pytest.fixture(scope="session")
def bench(com_apartment, real_records_stay_clean, tmp_path_factory):
    """作業台の Excel。使うテストが来たときに起き、最後のテストの後で畳む。"""
    own = OwnExcel(tmp_path_factory.getbasetemp())
    yield own
    own.quit()


@pytest.fixture(autouse=True)
def no_zombie_excel(bench):
    """各テストの入口で、作業台のほかに Excel が居ないことを確かめ、出口で道具が Excel を残していないことを確かめる。

    無人確認がセッション開始の1回だけだと、E2E 実行中にシュウさんが Excel を
    開いた場合、以後のテストがその Excel に GetActiveObject で相乗りし、
    さらにこの見張りが本人の Excel を「ゾンビ」と誤認して残り全テスト×最大90秒の
    空回り＋誤失格になる。入口で検知したら巻き込まずに skip する。
    """
    if _excel_pids() - bench.pids:
        pytest.skip("Excel が起動しています（E2E 実行中に開かれた可能性）。"
                    "作業中の Excel を巻き込まないため、このテストは行いません。")
    yield
    bench.settle()
    if not _wait_no_excel(bench.pids):
        pytest.fail("テスト後に EXCEL.EXE が残り続けています（ゾンビ Excel か、"
                    "テスト中に開かれた作業用 Excel）。後始末を確認してください。")


@pytest.fixture
def book(bench, tmp_path):
    """使い捨ての .xlsm を 1 つ作り、作業台で開いたまま、そのパスを渡す（毎回ユニークなパス＝残骸と衝突しない）"""
    wb = bench.new(tmp_path / "vbam_e2e.xlsm")
    ws = wb.Worksheets(1)
    ws.Name = "本体"
    ws.Range("A1").Value = 2
    ws.Range("B1").Value = 3
    comp = wb.VBProject.VBComponents.Add(1)               # 1 = 標準モジュール
    comp.Name = MOD_NAME
    comp.CodeModule.AddFromString(MOD_CODE)
    wb.VBProject.VBComponents("ThisWorkbook").CodeModule.AddFromString(THISWB_CODE)
    wb.Save()
    return wb.FullName


# ----------------------------------------------------------------
# 道具を別プロセスで動かす（実際の使われ方に一番近い）
#
# pytest と同じプロセスで動かすと、終了時の COM 後始末とかち合ってインタプリタが落ち
# （全テストが通っているのに終了コード 1 になる）、Excel の COM 参照も居残ってゾンビ扱いになる
# （2026-07-14 実測）。プロセスを分ければ COM はプロセス終了で確実に片付く。
# ----------------------------------------------------------------

# 道具を読み込み、書き込み先を全部このファイルのあるフォルダへ差し替える（ほかの 3 本が最初に読む）
_ISOLATE = '''# -*- coding: utf-8 -*-
import os, sys, types
import vbam_core
vbam_core.setup_encoding()               # vba_manager.py の入口と同じく UTF-8 に（cp932 のままだと「⚠」で落ちる）
import vba_manager, vbam_agent           # 後から呼ばれるコマンド表も、差し替える前に読み込んでおく

STATE = os.path.dirname(os.path.abspath(__file__))
BACKUPS = os.path.join(STATE, "backups")
real = vbam_core.SCRIPT_DIR


def moved(v):
    return STATE + v[len(real):] if isinstance(v, str) and v.startswith(real) else v


for name, mod in list(sys.modules.items()):
    if mod is None or not name.startswith(("vbam_", "vba_manager")):
        continue
    for key, val in list(vars(mod).items()):
        if key == "BACKUP_DIR":
            setattr(mod, key, BACKUPS)
        elif key in ("load_excel_addins_and_personal", "ensure_addins_loaded"):
            # run-macro は撃つ前に、使う人のアドインと PERSONAL.XLSB をその Excel へ載せる（アドインは印の付け外し）。
            # 試験の Excel でやると使う人の登録に響くので、ここだけは止める
            setattr(mod, key, lambda *a, **k: [])
        elif isinstance(val, str):
            setattr(mod, key, moved(val))
        elif isinstance(val, types.FunctionType) and val.__defaults__:
            val.__defaults__ = tuple(moved(d) for d in val.__defaults__)
'''

_CLI = '''# -*- coding: utf-8 -*-
import e2e_isolate
import vba_manager
vba_manager.main()
'''

# 本命の検証（下の test_save_failure_after_import_…）: Import が終わった直後の保存だけを確実に失敗させる
_SAVE_FAIL_PROBE = '''# -*- coding: utf-8 -*-
import argparse, json, sys
import e2e_isolate
import vbam_core, vbam_vba

book, new_bas, mod = sys.argv[1], sys.argv[2], sys.argv[3]

# ディスク要因の保存失敗を模す
def boom(wb, *a, **kw):
    raise RuntimeError("模擬: 保存に失敗しました")
vbam_vba._save_with_retry = boom

args = argparse.Namespace(posargs=[book, mod, new_bas], yes=True, force=False)
ok = vbam_vba.cmd_replace_module(args)

# 開いているブックの中身をそのまま見る（保存されていないのでファイルには出ない）
xl, wb = vbam_core.get_workbook(book)
names = sorted(c.Name for c in wb.VBProject.VBComponents)
cm = wb.VBProject.VBComponents(mod).CodeModule
code = cm.Lines(1, cm.CountOfLines) if cm.CountOfLines else ""
print("__RESULT__" + json.dumps({"ok": bool(ok), "modules": names, "has_new_code": "999" in code}, ensure_ascii=False))
'''

# agent の往復の再生（下の test_agent_replay_…）
_REPLAY_PROBE = '''# -*- coding: utf-8 -*-
import argparse, json, os, sys
import e2e_isolate
import vbam_core, vbam_agent as va

book, src = sys.argv[1], sys.argv[2]
out = {}
try:
    args = argparse.Namespace(sheet_opt=None, max_turns=None, dry_run=False, image=False, no_grade=True)
    out["ok"] = bool(va._cmd_agent_replay(args, book, [], src))
    xl, wb = vbam_core.get_workbook(book)
    ws = wb.Worksheets("名簿")
    out["after"] = {"A6": ws.Range("A6").Value, "C6f": ws.Range("C6").Formula, "C6": ws.Range("C6").Value,
                    "C6fmt": ws.Range("C6").NumberFormat, "A1bold": bool(ws.Range("A1").Font.Bold),
                    "inner": ws.Range("A1:C6").Borders(12).LineStyle}
    out["undo"] = bool(va.undo_agent(book))
    ws = wb.Worksheets("名簿")
    out["back"] = {"A6": ws.Range("A6").Value, "C6f": ws.Range("C6").Formula,
                   "A1bold": bool(ws.Range("A1").Font.Bold), "C2": ws.Range("C2").Value}
    out["saved"] = bool(wb.Saved)
    with open(va._AGENT_RUNS_FILE, encoding="utf-8") as f:
        out["runs"] = [json.loads(l) for l in f if l.strip()]
    out["backups"] = sorted(os.listdir(e2e_isolate.BACKUPS))
finally:
    print("__RESULT__" + json.dumps(out, ensure_ascii=False, default=str))
'''


class Cli:
    """cli("list", ブック, …) → (終了コード, 出力)。道具が書く物は全部 folder に落ちる。"""

    def __init__(self, folder):
        self.folder = str(folder)
        self.last_proc = os.path.join(self.folder, "_last_proc.vba")     # replace-procedure の受け渡しファイル
        for name, text in (("e2e_isolate.py", _ISOLATE), ("cli.py", _CLI),
                           ("save_fail.py", _SAVE_FAIL_PROBE), ("replay.py", _REPLAY_PROBE)):
            with open(os.path.join(self.folder, name), "w", encoding="utf-8") as f:
                f.write(text)

    def __call__(self, *args, timeout=180):
        return self.run("cli.py", *args, timeout=timeout)

    def run(self, script, *args, timeout=300):
        p = subprocess.run([sys.executable, os.path.join(self.folder, script), *map(str, args)],
                           capture_output=True, encoding="utf-8", errors="replace", stdin=subprocess.DEVNULL,
                           cwd=self.folder, env=dict(os.environ, PYTHONPATH=SCRIPT_DIR), timeout=timeout)
        return p.returncode, (p.stdout or "") + (p.stderr or "")

    def result(self, script, *args):
        """検証用のスクリプトを回し、返した結果（__RESULT__ の行）と出力の全部を返す"""
        _, out = self.run(script, *args)
        line = next((ln for ln in out.splitlines() if ln.startswith("__RESULT__")), None)
        assert line, f"検証プロセスが結果を返さなかった:\n{out}"
        return json.loads(line[len("__RESULT__"):]), out


@pytest.fixture
def cli(tmp_path):
    folder = tmp_path / "state"
    folder.mkdir()
    return Cli(folder)


# ================================================================
# 道具の決まり: 見えない Excel を自分で起こさない・閉じたブックを自分で開かない（2026-10-03）
# 起こした Excel が裏に残ると、次に開いたファイルがそこへ合流して「アドインが外れた」状態になる
# ================================================================

@pytest.mark.parametrize("command, rest", [("list", []), ("run-macro", ["合計を出す"]), ("rehearse", ["合計を出す"]), ("gate", [])],
                         ids=lambda v: v if isinstance(v, str) else "")
def test_command_on_a_closed_book_is_refused_without_starting_excel(command, rest, bench, cli, tmp_path):
    """Excel が 1 つも動いていないとき、起こさずに断ること"""
    bench.quit()                                          # 作業台も居ない、本当の無人にして撃つ
    closed = tmp_path / "vbam_e2e_closed.xlsm"
    closed.write_bytes(b"")
    rc, out = cli(command, closed, *rest)
    assert rc == 1, out
    assert "Excel が起動していません" in out and "見えない Excel を自分で起こしません" in out, out
    assert not _excel_pids(), f"{command} が Excel を起こした"


def test_command_does_not_open_a_closed_book_in_a_running_excel(book, gate_book, bench, cli):
    """別のブックを開いた Excel が動いているときも、名指しされた閉じたブックを勝手に開かないこと"""
    bench.wb(book).Close(SaveChanges=False)
    rc, out = cli("list", book)
    assert rc == 1, out
    assert "対象ブックが Excel で開いていません" in out, out
    assert [wb.Name for wb in bench.xl.Workbooks] == [os.path.basename(gate_book)], "断ったのにブックを開いている"


# ================================================================
# 本命: 「Import 成功後に保存が失敗しても、連番モジュールを作らない」
# 2026-07-14 に発見・修正した実害の回帰。実機の VBE で確かめる。
# ================================================================

def test_save_failure_after_import_does_not_create_numbered_module(book, cli, tmp_path):
    """保存だけ失敗したとき、バックアップを再 Import して連番モジュールを産まないこと。

    旧コードは except が removed フラグしか見ておらず、Import 成功後の Save 失敗を
    「モジュールが消えた」と誤認してバックアップを重ね Import していた。正しい名前の
    モジュールが既に在るので必ず衝突し、ツール自身が「旧コード入りの TestMod1」を
    産んで 35 秒待たせた末に失敗を告げていた（実機の VBE で連番化を再現済み）。

    ここでは Import が終わった直後の保存だけを確実に失敗させて、その分岐を撃つ。
    """
    new_bas = str(tmp_path / "new_mod.bas")
    new_code = (
        f'Attribute VB_Name = "{MOD_NAME}"\r\n'
        'Sub 一行完結(): Debug.Print 1: End Sub\r\n'
        'Sub 合計を出す()\r\n'
        '    Range("C1").Value = 999\r\n'   # 置換後だと分かる印
        'End Sub\r\n'
    )
    with open(new_bas, "wb") as f:
        f.write(new_code.encode("cp932"))

    result, out = cli.result("save_fail.py", book, new_bas, MOD_NAME)
    assert result["ok"] is False, f"保存に失敗したのに成功と報告している:\n{out}"

    names = result["modules"]
    numbered = [n for n in names
                if n.lower() != MOD_NAME.lower() and n.lower().startswith(MOD_NAME.lower())]
    assert not numbered, (
        f"連番モジュールが生まれている: {numbered}\n"
        "  Import 成功後の Save 失敗で、ツールがバックアップを再 Import している"
        f"（imported フラグのガードが外れた）。\n{out}")

    # 置換自体は済んでいる＝「消えた」のではなく「保存できなかった」だけ
    assert MOD_NAME in names, f"モジュールが消えている:\n{out}"
    assert result["has_new_code"], f"取り込みは成功しているはずなのに新コードが入っていない:\n{out}"
    # 誤誘導せず「保存だけ失敗した」と伝えていること
    assert "保存" in out


# ================================================================
# 回帰: これまでの修正を壊していないこと
# ================================================================

def test_list_does_not_touch_the_open_book(book, bench, cli):
    """読み取り系（list）が、開いているブックに何も書かないこと（Workbook_Open も起こさない）"""
    rc, out = cli("list", book)
    assert rc == 0, out
    assert "合計を出す" in out, out
    assert _contents(bench.wb(book))["Z1"] is None, "list で Workbook_Open が走っている"
    assert bench.wb(book).Saved, "list だけで、ブックが未保存の変更ありになった"


def test_run_macro_executes_target_macro(book, bench, cli, tmp_path):
    """run-macro が対象ブックのマクロを実際に動かすこと"""
    batch = tmp_path / "_batch.txt"
    batch.write_text(f'run-macro "{book}" 合計を出す\nsave "{book}"\n', encoding="utf-8")
    rc, out = cli("batch", batch)
    assert rc == 0, out
    assert bench.peek(book)["C1"] == 5, "A1(2)+B1(3)=5 になっていない"


def test_run_macro_input_text_answers_inputbox(book, bench, cli, tmp_path):
    """--input-text が InputBox に値を入れて確定し、マクロを先へ進ませること（2026-08-23）。

    VBA の InputBox()（#32770 / Edit）と Excel 内蔵の Application.InputBox
    （bosa_sdm_XL9 / EDTBX）の両方に、出た順で値が入ること。
    入れた値は報告に出ること（黙って入れない）。
    """
    batch = tmp_path / "_batch_input.txt"
    batch.write_text(f'run-macro "{book}" 入力箱 --input-text 太郎 --input-text B2:C3\nsave "{book}"\n',
                     encoding="utf-8")
    rc, out = cli("batch", batch)
    assert rc == 0, out
    assert "「太郎」" in out and "「B2:C3」" in out, f"入れた値が報告に出ていない:\n{out}"
    got = bench.peek(book)
    assert got["D1"] == "太郎", f"InputBox() に値が入っていない: {got['D1']!r}"
    assert got["D2"] == "B2:C3", f"Application.InputBox に値が入っていない: {got['D2']!r}"


def test_replace_procedure_rejects_two_procedures(book, bench, cli):
    """コードファイルに2本入っていたら弾くこと（黙って両方入れない）"""
    with open(cli.last_proc, "w", encoding="utf-8") as f:
        f.write('Sub 一行完結(): Debug.Print 99: End Sub\n'
                'Sub 合計を出す()\n    Debug.Print 2\nEnd Sub\n')
    rc, out = cli("replace-procedure", book, "-y")
    assert rc == 1, f"2本入りを通してしまった: {out}"
    assert "2 本のプロシージャ" in out, out
    assert "99" not in _contents(bench.wb(book))["code"], "弾いたと言いながら書き込んでいる"


def test_replace_procedure_keeps_other_procedures(book, bench, cli):
    """1行完結 Sub を巻き込んで消さないこと（過去の実害の回帰）"""
    with open(cli.last_proc, "w", encoding="utf-8") as f:
        f.write('Sub 合計を出す()\n    Range("C1").Value = 7\nEnd Sub\n')
    rc, out = cli("replace-procedure", book, "-y")
    assert rc == 0, out
    code = bench.peek(book)["code"]
    assert "Sub 一行完結()" in code, "隣の1行完結 Sub が消えている"
    assert "Sub 合計を出す()" in code
    assert "7" in code


def test_read_only_commands_work(book, cli):
    """grep / list-modules / list-shortcuts が動くこと（健診モード化の回帰）"""
    for argv in (["grep", book, "Debug.Print"], ["list-modules", book], ["list-shortcuts", book]):
        rc, out = cli(*argv)
        assert rc == 0, f"{argv[0]}:\n{out}"
        if argv[0] == "list-modules":
            assert MOD_NAME in out, out


def test_snapshot_and_diff(book, cli, tmp_path):
    """snapshot / snapshot-diff が動き、変更が無ければ差分なしと言うこと"""
    s1 = str(tmp_path / "s1.json")
    s2 = str(tmp_path / "s2.json")
    for argv in (["snapshot", book, "--out", s1], ["snapshot", book, "--out", s2], ["snapshot-diff", s1, s2]):
        rc, out = cli(*argv)
        assert rc == 0, f"{argv[0]}:\n{out}"
    assert "差分なし" in out, out


def test_delete_module_removes_it(book, bench, cli):
    """delete-module が実際に消し、保存すること"""
    rc, out = cli("delete-module", book, MOD_NAME, "-y")
    assert rc == 0, out
    assert MOD_NAME not in bench.peek(book)["modules"], "delete-module が「削除完了」と言ったのに残っている"


# ================================================================
# 2026-07-15 追加: rehearse（予行演習run）と open / close
# ================================================================

def test_rehearse_runs_macro_on_copy_only(book, bench, cli, tmp_path):
    """rehearse がコピーだけを撃ち、本体には指一本触れないこと。

    確かめる約束:
      - 本体は無傷（開いている中身もファイルも、C1 空のまま・Workbook_Open も起きていない）
      - 結果コピーには A1(2)+B1(3)=5 が入っている
      - コピーを開く瞬間も Workbook_Open を起こしていない（Z1 が空）
      - 差分レポートに C1 の変化が事実として出る
    """
    copy_path = str(tmp_path / "rehearsal.xlsm")
    rc, out = cli("rehearse", book, "合計を出す", "--out", copy_path)
    assert rc == 0, out
    assert "マクロ実行: 成功" in out, out
    assert "C1" in out, f"差分レポートに C1 の変化が出ていない:\n{out}"

    for orig in (_contents(bench.wb(book)), bench.peek(book)):
        assert orig["C1"] is None, "本体が書き換わっている（予行演習が本体を撃った）"
        assert orig["Z1"] is None, "本体の Workbook_Open が走っている"

    assert os.path.exists(copy_path), "結果コピーが残っていない"
    res = bench.peek(copy_path)
    assert res["C1"] == 5, "結果コピーにマクロの効果が入っていない"
    assert res["Z1"] is None, "コピーを開く瞬間に Workbook_Open が走っている"
    assert os.path.exists(copy_path + ".before.json")
    assert os.path.exists(copy_path + ".after.json")


# ================================================================
# 2026-08-23 追加: gate（関所＝停止条件）・--timeout・rehearse のハーネス
# ================================================================

GATE_MOD = "GateMod"
GATE_CODE = (
    'Sub テスト成功()\r\n'
    '    If 1 + 1 <> 2 Then Err.Raise 5, , "算数が壊れた"\r\n'
    'End Sub\r\n'
    'Sub テスト失敗()\r\n'
    '    Err.Raise 5, , "期待3 実際=2"\r\n'
    'End Sub\r\n'
    'Sub テスト無限()\r\n'
    '    Do\r\n'
    '    Loop\r\n'
    'End Sub\r\n'
    # 隣に stop.txt が置かれるまで（置かれなくても 60 秒で）終わる。DoEvents で返事はする
    'Sub テスト終わらない()\r\n'
    '    Dim t As Single\r\n'
    '    t = Timer\r\n'
    '    Do While Dir(ThisWorkbook.Path & "\\stop.txt") = "" And Abs(Timer - t) < 60\r\n'
    '        DoEvents\r\n'
    '    Loop\r\n'
    'End Sub\r\n'
    'Sub 落ちる()\r\n'
    '    Err.Raise 5, , "わざと落とす"\r\n'
    'End Sub\r\n'
    'Sub ブックを残す()\r\n'
    '    Workbooks.Add\r\n'
    '    ActiveWorkbook.Worksheets(1).Range("A1").Value = "未保存"\r\n'
    '    Application.DisplayAlerts = True\r\n'
    'End Sub\r\n'
)
# 閉じる時に知らせを出すブックにしておく。出すのは rehearse の写し（名前に「予行」が付く）だけで、本体を閉じる時は黙る
GATE_THISWB_CODE = (
    'Private Sub Workbook_BeforeClose(Cancel As Boolean)\r\n'
    '    If InStr(Me.Name, "予行") > 0 Then MsgBox "閉じる時の知らせ"\r\n'
    'End Sub\r\n'
)


@pytest.fixture
def gate_book(bench, tmp_path):
    """gate / rehearse 用の使い捨て .xlsm（テスト Sub 入り）"""
    wb = bench.new(tmp_path / "vbam_gate.xlsm")
    comp = wb.VBProject.VBComponents.Add(1)
    comp.Name = GATE_MOD
    comp.CodeModule.AddFromString(GATE_CODE)
    wb.VBProject.VBComponents("ThisWorkbook").CodeModule.AddFromString(GATE_THISWB_CODE)
    wb.Save()
    return wb.FullName


def test_gate_passes_when_filtered_tests_all_succeed(gate_book, cli):
    rc, out = cli("gate", gate_book, "成功")
    assert rc == 0, out
    assert "判定: 通過（PASS）" in out, out
    assert "テスト 1/1 成功" in out, out


def test_gate_fails_on_failing_test_and_reports_reason_in_json(gate_book, cli):
    rc, out = cli("gate", gate_book, "失敗", "--json")
    assert rc == 1, out
    doc = json.loads([ln for ln in out.splitlines() if ln.startswith("{")][-1])
    assert doc["pass"] is False
    assert doc["tests"]["failed"][0]["name"] == "テスト失敗"
    assert "実行時エラー 5" in doc["tests"]["failed"][0]["error"]
    assert any("NG" in r for r in doc["reasons"])


def test_gate_fails_when_no_tests_exist(book, cli):
    # MOD_CODE にはテスト Sub が無い＝「合否を言えない」ものは通さない（テスト 0 本は FAIL）
    rc, out = cli("gate", book)
    assert rc == 1, out
    assert "テストが 0 本" in out, out


def test_gate_timeout_gives_up_without_killing_the_open_excel(gate_book, bench, cli, tmp_path):
    """時間切れの gate が、待つのをやめて不通過で戻り、ブックを開いている Excel は落とさないこと。

    gate は 2026-10-29（指示書088）から、写しと演習用の Excel を使わず、開いている本体の中でテストを回す。
    その Excel は使う人の物なので、時間切れでも強制終了はせず、待つのをやめるだけ（マクロは中で回り続ける）。
    待つのをやめられるのは DoEvents などで返事をするマクロだけで、「Do: Loop」のように返事をしないマクロでは
    道具は戻ってこない（2026-12-24 に確かめて報告・道具の側の話なので、ここでは撃たない）。
    回り続けるマクロを作業台に残さないように、この試験だけ別の Excel を起こす。
    """
    bench.close_books()
    own = OwnExcel(tmp_path)
    try:
        own.open(gate_book)
        rc, out = cli("gate", gate_book, "終わらない", "--timeout", "4", timeout=50)
        assert rc == 1, out
        assert "判定: 不通過（FAIL）" in out and "時間切れ（4秒）" in out, out
        assert own.pid in _excel_pids(), "時間切れで、ブックを開いている Excel を落としている"
    finally:
        (tmp_path / "stop.txt").write_bytes(b"")          # マクロに終わりを告げる
        own.quit()


def test_rehearse_reports_runtime_error_via_harness(gate_book, cli):
    rc, out = cli("rehearse", gate_book, "落ちる", "--discard")
    assert rc == 1, out
    assert "マクロ実行: 失敗  実行時エラー 5: わざと落とす" in out, out


def test_rehearse_folds_up_even_when_the_book_talks(gate_book, bench, cli):
    """マクロが新しいブックを残し、ブックが閉じる時に知らせを出しても（GATE_THISWB_CODE）、止まらずに終わり、
    見えない Excel を残さないこと。

    2026-12-24 まで、新しいブックを残すと保存の確認の窓を出した Excel が残り、閉じる時の知らせでは命令が終わらなかった。
    """
    rc, out = cli("rehearse", gate_book, "ブックを残す", "--discard", timeout=60)
    assert rc == 0 and "マクロ実行: 成功" in out, out
    assert _wait_no_excel(bench.pids, limit=10), "rehearse の後に演習用の Excel が残っている"


def test_rehearse_timeout_kills_only_its_own_excel(gate_book, bench, cli):
    rc, out = cli("rehearse", gate_book, "テスト無限", "--timeout", "4", "--discard")
    assert rc == 1, out
    assert "時間切れ" in out and "強制終了" in out, out
    assert _wait_no_excel(bench.pids), "時間切れ後に EXCEL.EXE が残っています（演習用 Excel の始末漏れ）"
    assert bench.pid in _excel_pids(), "ブックを開いている Excel まで落としている"


def test_open_and_close_on_running_instance(book, bench, cli):
    """open の二重オープン防止と、close の鎧（-y 必須・--no-save で破棄）を実機で確かめる"""
    xl, wb = bench.xl, bench.wb(book)

    # open: 既に開いているブックは二重に開かず、非表示に居ることを警告する
    rc, out = cli("open", book)
    assert rc == 0, out
    assert "既に開いています" in out, out
    assert "非表示" in out, out
    assert xl.Workbooks.Count == 1

    # close: -y なしの非対話は鎧③（確認プロンプト）で止まる
    rc, out = cli("close", os.path.basename(book), "--no-save")
    assert rc != 0, f"確認なしで閉じてしまった:\n{out}"
    assert "非対話" in out, out
    assert xl.Workbooks.Count == 1, "確認で止まったはずのブックが閉じられている"

    # close: 名指し＋--no-save＋-y。未保存の変更は破棄され、ディスクは無傷
    wb.Worksheets("本体").Range("C1").Value = 123   # 未保存の変更
    rc, out = cli("close", os.path.basename(book), "--no-save", "-y")
    assert rc == 0, out
    assert "閉じました" in out, out
    assert "破棄" in out, "未保存の変更を破棄する警告が出ていない"
    assert xl.Workbooks.Count == 0, "ブックが閉じられていない"
    assert bench.peek(book)["C1"] is None, "--no-save なのに変更がディスクへ保存されている"


# ================================================================
# tidy が既存の表示形式を壊さないこと（2026-09-08 の回帰）
#
# 見出しの書式を複写する xlPasteFormats は表示形式まで複写する。集計ブロック
# （左が「合計」・右が 203,250）や年を見出しにした表に当てると #,##0 が General に戻り、
# カンマの消えた見た目になる。仕上げ検査も見出し行はデータとして見ておらず、
# 「桁区切り抜け」を素通りさせていた（本番の走行で実際に通った）。
#
# ここから下は、道具の関数をこのプロセスから直に呼ぶ（作業台で開いたブックを渡す）
# ================================================================

def _tidy_probe_sheet(ws):
    """集計ブロック（先頭行が数値）と、年を見出しにした表を 1 枚に置く"""
    ws.Range("F27").Value = "合計"
    ws.Range("F27").Font.Bold = True
    ws.Range("G27").Value = 203250
    ws.Range("G27").NumberFormat = "#,##0"
    ws.Range("F28").Value = "平均"
    ws.Range("F28").Font.Bold = True
    ws.Range("G28").Value = 10162.5
    ws.Range("G28").NumberFormat = "#,##0.0"
    ws.Range("A1").Value = "地域"
    ws.Range("A1").Font.Bold = True
    for col, year in (("B", 2025), ("C", 2026)):
        ws.Range(f"{col}1").Value = year
        ws.Range(f"{col}1").NumberFormat = "0"
    ws.Range("A2").Value = "架空県北"
    ws.Range("B2").Value = 1234
    ws.Range("C2").Value = 5678
    ws.Range("A3").Value = "架空県南"
    ws.Range("B3").Value = 2345
    ws.Range("C3").Value = 6789


def test_tidy_keeps_number_format_of_numeric_header_cells(book, bench):
    """tidy の見出し複写が、先頭行の数値セルの表示形式を潰さないこと"""
    import argparse
    from vbam_core import pinned_workbook
    from vbam_edit import cmd_tidy

    wb = bench.wb(book)
    ws = wb.Worksheets("本体")
    _tidy_probe_sheet(ws)
    ns = argparse.Namespace(posargs=["F27:G28", "A1:C3"], header_from=None, bg=None,
                            sheet_opt="本体", no_header=False, no_border=False,
                            no_col_format=False, no_autofit=False, min_width=None, max_width=None)
    with pinned_workbook(wb):
        assert cmd_tidy(ns)
    assert ws.Range("G27").NumberFormat == "#,##0", "合計セルの桁区切りが消えた"
    assert ws.Range("G28").NumberFormat == "#,##0.0"
    assert ws.Range("B1").NumberFormat == "0", "年の見出しの表示形式が消えた"
    assert ws.Range("C1").NumberFormat == "0"
    # 見出しらしさ（太字）は当たっている＝表示形式を守るために整形をやめてはいない
    assert ws.Range("B1").Font.Bold is True


def test_tidy_money_stays_whole_and_blank_rows_get_no_border_20260913(book, bench):
    """お試し版テスト用1 の形: 明細 20 行＋空の行＋合計・平均（F:G だけ）。

    前は平均 10,162.5 の 1 つで金額の列が #,##0.00 になり、空の行と合計欄の左にも罫線が付いた。
    """
    import argparse
    from vbam_core import pinned_workbook
    from vbam_edit import cmd_tidy

    wb = bench.wb(book)
    ws = wb.Worksheets.Add()
    ws.Name = "明細"
    for j, h in enumerate(["日付", "商品", "分類", "担当", "数量", "単価", "金額"], start=1):
        ws.Cells(5, j).Value = h
    ws.Range("A5:G5").Font.Bold = True
    for i in range(20):
        r = 6 + i
        ws.Cells(r, 1).Formula = f"2026/8/{i + 1}"
        ws.Cells(r, 2).Value = "えんぴつ"
        ws.Cells(r, 3).Value = "筆記具"
        ws.Cells(r, 4).Value = "佐藤"
        ws.Cells(r, 5).Value = 100 + i
        ws.Cells(r, 6).Value = 60
        ws.Cells(r, 7).Formula = f"=E{r}*F{r}"
    ws.Range("F27").Value = "合計"
    ws.Range("G27").Formula = "=SUM(G6:G25)"
    ws.Range("F28").Value = "平均"
    ws.Range("G28").Formula = "=AVERAGE(G6:G25)"            # 6,570 … 小数が出る数に
    ws.Range("E25").Value = 121
    ws.Range("F25").Value = 61                              # 単価60固定だと20行平均が必ず整数になるため小数が出るよう調整
    ns = argparse.Namespace(posargs=["A5:G28"], header_from=None, bg=None,
                            sheet_opt="明細", no_header=False, no_border=False,
                            no_col_format=False, no_autofit=False, min_width=None, max_width=None)
    with pinned_workbook(wb):
        assert cmd_tidy(ns)
    assert ws.Range("G6").NumberFormat == "#,##0", "金額が小数の形になった"
    assert ws.Range("G28").NumberFormat == "#,##0.0#", "平均の小数が隠れた"
    assert ws.Range("A26").Borders(7).LineStyle == -4142, "空の行に罫線が付いた"      # xlEdgeLeft
    assert ws.Range("E27").Borders(7).LineStyle == -4142, "合計欄の左の空欄に罫線が付いた"
    assert ws.Range("F27").Borders(7).LineStyle == 1, "合計欄に罫線が無い"
    assert ws.Range("A25").Borders(9).LineStyle == 1, "明細の下端に罫線が無い"          # xlEdgeBottom


def test_audit_table_reports_comma_gap_in_numeric_header_row(book, bench):
    """仕上げ検査が「先頭行の数値だけ桁区切りが無い」を見つけ、直った表では黙ること"""
    from vbam_edit import audit_table

    ws = bench.wb(book).Worksheets("本体")
    ws.Range("F27").Value = "合計"
    ws.Range("F27").Font.Bold = True
    ws.Range("G27").Value = 203250                     # 表示形式なし＝壊れた後の姿
    ws.Range("F28").Value = "平均"
    ws.Range("F28").Font.Bold = True
    ws.Range("G28").Value = 10162.5
    ws.Range("G28").NumberFormat = "#,##0.0"
    ws.Range("F27:G28").Borders.LineStyle = 1
    bad = audit_table(ws, ws.Range("F27:G28"))
    assert any("桁区切り" in s and "G27" in s for s in bad), f"見逃した: {bad}"
    ws.Range("G27").NumberFormat = "#,##0"
    assert not audit_table(ws, ws.Range("F27:G28")), "直っている表に指摘が出た"


def test_autofilter_clears_a_previous_filter_instead_of_doing_nothing(book, bench):
    """列を書かない autofilter が、前の絞り込みを残したまま黙って通らないこと（2026-09-08 の回帰）。

    実射「鈴木さんの分だけ」が、前の人の絞り込みが効いたまま合格していた（道具が ok を返し、
    手が全部通った回として done まで通った）。かといって失敗で突き返すと、「解除したい」ときに
    同じ手を繰り返して往復を使い切る（実射「テーブル化」）。絞り込みは見せ方＝解いて報告する。
    """
    import argparse
    from vbam_core import pinned_workbook
    from vbam_edit import cmd_autofilter

    wb = bench.wb(book)
    ws = wb.Worksheets("本体")
    ws.Cells.Clear()
    ws.Range("A1:C1").Value = (("会員番号", "氏名", "担当"),)
    ws.Range("A2:C5").Value = (("0001", "青木 誠", "佐藤"), ("0002", "石川 恵", "鈴木"),
                               ("0003", "上田 学", "佐藤"), ("0004", "遠藤 香", "高橋"))
    ws.Range("A1:C5").AutoFilter(3, "佐藤")          # 前の人の絞り込み

    def shoot():
        ns = argparse.Namespace(posargs=["A1:C5"], sheet_opt="本体", column=None,
                                equals=None, show_all=False)
        with pinned_workbook(wb):
            return cmd_autofilter(ns)

    assert shoot() is True
    assert not any(ws.Rows(r).Hidden for r in range(2, 6)), "前の絞り込みが残ったまま"
    assert shoot() is True, "▼があるだけの回で落ちている"


def test_row_height_keeps_manually_hidden_rows_hidden(book, bench):
    """行高を入れても、人が手で隠した行を表に出さないこと（2026-09-08 の回帰）。

    隠す＝高さ 0 なので、範囲に行高を入れると隠れた行が見えるようになる。実射の手順書
    「見た目を直す」が「頼んでいない変化: 隠れていた行が変わった（4・5 行目）」で落ちていた。
    """
    import argparse
    from vbam_core import pinned_workbook
    from vbam_edit import cmd_format_range

    wb = bench.wb(book)
    ws = wb.Worksheets("本体")
    ws.Cells.Clear()
    for i in range(1, 8):
        ws.Cells(i, 1).Value = f"行{i}"
    ws.Rows("4:5").Hidden = True
    ns = argparse.Namespace(posargs=["A1:A7"], sheet_opt="本体", row_height=18,
                            col_width=None, border=None, merge=False, unmerge=False,
                            align=None, number_format=None, autofit=False, bold=False,
                            bg=None, wrap=False, show=False)
    with pinned_workbook(wb):
        cmd_format_range(ns)
    assert [r for r in range(1, 8) if ws.Rows(r).Hidden] == [4, 5], "隠した行が表に出た"
    assert abs(float(ws.Rows(6).RowHeight) - 18) < 0.6, "行高が入っていない"


def test_sort_shows_hidden_rows_so_they_are_not_left_behind(book, bench):
    """隠れた行があるとき、並べ替えがその行を置き去りにしないこと（2026-09-08 の回帰）。

    Excel の並べ替えは見えている行しか動かさない。実射「多い順に並べて」が、手で隠した 2 行を
    末尾に残したまま「合格」で通っていた（仕上げ検査も終わりの検査も見つけられない）。
    """
    import argparse
    from vbam_core import pinned_workbook
    from vbam_edit import cmd_sort

    wb = bench.wb(book)
    ws = wb.Worksheets("本体")
    ws.Cells.Clear()
    ws.Range("A1:B1").Value = (("氏名", "金額"),)
    ws.Range("A2:B9").Value = (("青木 誠", 1250000), ("石川 恵", 980000), ("上田 学", 1430000),
                               ("遠藤 香", 760000), ("大西 亮", 2100000), ("加藤 環", 540000),
                               ("木村 悠", 1875000), ("小島 望", 320000))
    ws.Rows("8:9").Hidden = True                    # 人が手で隠した 2 行
    ns = argparse.Namespace(posargs=["A1:B9"], sheet_opt="本体", key="B", desc=True,
                            header=True, no_header=False, whole_sheet=False)
    with pinned_workbook(wb):
        assert cmd_sort(ns)
    got = [ws.Cells(r, 2).Value for r in range(2, 10)]
    assert got == sorted(got, reverse=True), f"隠れた行が取り残された: {got}"


# ================================================================
# agent の往復を本物の Excel で再生する（2026-09-10 夜）
#
# test_tools.py は偽のブックでループの判断を見る。ここでは記録した AI の返事をそのまま再生して
# （AI は呼ばない＝課金ゼロ）、本物の Excel で「材料を読む → 控えを取る → 手を実行する → 関所 → 報告」
# まで回し、最後に --undo で控えの姿へ戻るところまで確かめる。
# 道具が自分で書く状態ファイル（台帳・控え・記録・覚書・時計・画像）は全部一時フォルダへ逃がす
# （本物の台帳は「実運用の量」の数字＝E2E の走行が 1 行でも混ざると嘘になる）。
# ================================================================

def test_agent_replay_runs_the_whole_loop_in_real_excel_and_undo_restores_it(bench, cli, tmp_path):
    """記録した返事の再生で、本物の Excel が 1 周する（AI ゼロ）。書いた物は --undo で控えの姿に戻る。"""
    import hashlib
    book = str(tmp_path / "e2e_meibo.xlsx")
    wb = bench.new(book)
    ws = wb.Worksheets(1)
    ws.Name = "名簿"
    ws.Range("A1:C5").Value = (("氏名", "区分", "金額"), ("佐藤", "正", 1200), ("鈴木", "準", 980),
                               ("田中", "正", 1500), ("高橋", "準", 700))
    wb.Save()                                          # 開いたまま渡す
    with open(book, "rb") as f:
        digest = hashlib.sha1(f.read()).hexdigest()

    plan = [{"item": "表の下に合計行を足す", "state": "未"}, {"item": "表の書き方と罫線と列幅をそろえる", "state": "未"}]
    first = {"say": "合計行を書いて整えます", "plan": plan,
             "actions": [{"op": "write_cells", "cells": {"A6": "合計", "C6": "=SUM(C2:C5)"}},
                         {"op": "tidy", "ranges": ["A1:C6"]}], "done": False}
    done = {"say": "終わりました", "plan": [dict(p, state="済") for p in plan], "actions": [], "done": True,
            "report": "【やったこと】\n・A6 に「合計」、C6 に =SUM(C2:C5) を書いた\n・A1:C6 に tidy を当てた\n"
                      "【できなかったこと】\nなし"}
    src = tmp_path / "record.jsonl"
    with open(src, "w", encoding="utf-8") as f:
        f.write(json.dumps({"meta": {"book": "e2e_meibo.xlsx", "sheet": "名簿", "mode": "sheet",
                                     "request": "金額の合計行を足して、表を整えて", "ai": "gemini",
                                     "model": "replay", "max_turns": 6}}, ensure_ascii=False) + "\n")
        # 関所に 2 回まで差し戻されても尽きないように、done の返事を 3 本並べる
        for i, reply in enumerate([first, done, done, done], 1):
            f.write(json.dumps({"turn": i, "prompt": "", "reply": json.dumps(reply, ensure_ascii=False)},
                               ensure_ascii=False) + "\n")

    watched = [os.path.join(SCRIPT_DIR, n) for n in ("_agent_runs.jsonl", "_last_agent_undo.json", "_agent_notes.json",
                                                     "_last_agent_log.jsonl", "_agent_progress.json",
                                                     "_last_agent_changes.tsv", "_job_clock.json")]

    def stamp():
        return {p: (os.path.getsize(p), os.path.getmtime(p)) if os.path.exists(p) else None for p in watched}
    before = stamp()

    r, out = cli.result("replay.py", book, src)
    assert r.get("ok") is True, f"再生した往復が合格しなかった:\n{out}"
    after = r["after"]
    assert (after["A6"], after["C6f"], after["C6"]) == ("合計", "=SUM(C2:C5)", 4380), out
    assert "#,##0" in after["C6fmt"] and after["A1bold"] is True and after["inner"] == 1, out   # tidy が当たった
    assert r["undo"] is True, out
    back = r["back"]
    assert (back["A6"], back["C6f"], back["A1bold"], back["C2"]) == (None, "", False, 1200), out
    assert r["saved"] is False                          # 道具は保存しない（戻したのも Excel の中だけ）
    assert [x.get("mode") for x in r["runs"] if not x.get("undo")] == ["sheet"], out
    assert any(x.get("undo") for x in r["runs"]), "台帳に「人が戻した」の印が無い"
    assert any(n.endswith(".xlsx") for n in r["backups"]), out
    assert "記録が尽きました" not in out
    # ファイルは 1 バイトも変わっていない・本物の台帳や覚書も汚していない（控え置き場は real_records_stay_clean が見る）
    with open(book, "rb") as f:
        assert hashlib.sha1(f.read()).hexdigest() == digest
    now = stamp()
    assert now == before, f"本物の状態ファイルが書き換わった: {[q for q in watched if now[q] != before[q]]}"


def test_compile_names_the_failing_line(book, bench):
    """全体コンパイルが落ちた行を名指しする（2026-09-17）。ラベル無しの On Error GoTo を仕込んで押す。

    手で確かめる手順（Excel が開いていて E2E が走らないとき）: 練習台 fixtures/ポスター_コンパイルエラー3件.xlsm を
    Desktop へ写して開き `compile` → `[写真貼り付け] 写真の貼り付け:82: On Error GoTo Errorgo ― …行ラベルが定義されていません。`
    """
    import vbam_vba                    # 下で _compile_vbproject を直に呼ぶ（import が無く NameError で落ちていた・2026-10-28 点検）
    xl, wb = bench.xl, bench.wb(book)
    comp = wb.VBProject.VBComponents.Add(1)
    comp.Name = "壊れ"
    comp.CodeModule.AddFromString("Sub 落ちる()\r\n    On Error GoTo Errorgo\r\n    x = 1\r\nEnd Sub\r\n")
    try:
        vis_before = bool(xl.VBE.MainWindow.Visible)
    except Exception:
        vis_before = None
    res = vbam_vba._compile_vbproject(xl, wb)
    assert res["ok"] is False and res["state"] == "error", res
    assert res.get("module") == "壊れ" and res.get("proc") == "落ちる" and res.get("line") == 2, res
    assert "[壊れ] 落ちる:2: On Error GoTo Errorgo ― " in res["detail"] and "ラベル" in res["detail"], res
    if vis_before is False:
        assert bool(xl.VBE.MainWindow.Visible) is False, "押す前に隠れていた VBE の窓は戻す"
