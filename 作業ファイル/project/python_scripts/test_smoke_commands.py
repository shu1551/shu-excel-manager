# -*- coding: utf-8 -*-
"""全部のコマンドを、偽の Excel を相手に一度ずつ通す試験（2026-12-11）。

呼ぶまで落ちない間違い（定義されていない名前・代入前の変数・引数の合わない呼び出し・無いモジュールの名前）を探す。
結果の正しさは見ない。偽の Excel なので、ほかの失敗は数えない。

別のプロセスで、道具の写しを一時フォルダに作って回す。そのプロセスは Windows と Excel の部品を偽物に差し替え、
一時フォルダの外への書き込み・プロセスの起動・通信・レジストリを監査フックで止める＝使う人の物には触れない。
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
from concurrent.futures import ThreadPoolExecutor

HERE = os.path.dirname(os.path.abspath(__file__))
MARK = "SMOKE-RESULT:"


# ---------------------------------------------------------------- ここから別プロセスの中で動く

class Fake:
    """何を聞かれても、それらしい物を返す偽の COM／Windows の部品。"""

    _STR = {"Name": "Sheet1", "FullName": "C:\\smoke\\Book1.xlsm", "Path": "C:\\smoke", "Address": "$A$1",
            "Formula": "x", "Text": "x", "Caption": "x", "Value": "x", "CodeName": "Sheet1"}
    _BOOL = ("ProtectContents", "ProtectStructure", "ProtectDrawingObjects", "ProtectionMode", "ReadOnly", "MergeCells",
             "HasFormula", "FilterMode")      # True だと「保護されています」などで入口で引き返す
    _INT = {"Count": 2, "Row": 1, "Column": 1, "CountOfLines": 2, "Type": 3, "Hwnd": 0}     # Type 3 はフォーム

    def __init__(self, depth=0):
        self.__dict__["_depth"] = depth
        self.__dict__["_kids"] = {}

    def _kid(self, key):
        kids = self.__dict__["_kids"]
        if key not in kids:
            kids[key] = Fake(self.__dict__["_depth"] + 1)
        return kids[key]

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        if name in self._STR:
            return self._STR[name]
        if name in self._INT:
            return self._INT[name]
        if name in self._BOOL:
            return False
        return self._kid(name)

    broken = False
    error = Exception

    def __call__(self, *a, **k):
        if Fake.broken:
            raise Fake.error("smoke: Excel が断りました")
        return self._kid("()")

    def __getitem__(self, key):
        if isinstance(key, int) and key > 3:
            raise IndexError(key)
        return self._kid("[]")

    def __setitem__(self, key, value):
        pass

    def __iter__(self):
        return iter([self._kid("iter")] if self.__dict__["_depth"] < 4 else [])

    def __len__(self):
        return 1

    def __bool__(self):
        return True

    def __int__(self):
        return 1

    __index__ = __int__

    def __float__(self):
        return 1.0

    def __str__(self):
        return "x"

    def __format__(self, spec):
        return "x"

    def __contains__(self, item):
        return False

    def __lt__(self, other):
        return False

    __gt__ = __lt__

    def __le__(self, other):
        return True

    __ge__ = __le__

    def __add__(self, other):
        return 1

    __radd__ = __sub__ = __rsub__ = __mul__ = __rmul__ = __add__

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


_FAKE_TOPS = ("pythoncom", "pywintypes", "winreg", "psutil", "pyautogui", "uiautomation", "comtypes", "tkinter")


def _is_faked(name):
    """Windows・Excel・画面の部品。win32 で始まる物は、知らない名前でも全部偽物にする（本物を 1 つも通さない）。"""
    top = name.split(".")[0]
    return top.startswith("win32") or top in _FAKE_TOPS or name == "PIL.ImageGrab"


def _fake_modules():
    import importlib.abc
    import importlib.util
    import types

    com_error = Fake.error = type("com_error", (Exception,), {})

    class Finder(importlib.abc.MetaPathFinder, importlib.abc.Loader):
        def find_spec(self, name, path=None, target=None):
            return importlib.util.spec_from_loader(name, self, is_package=True) if _is_faked(name) else None

        def create_module(self, spec):
            mod = types.ModuleType(spec.name)
            stub = Fake()
            mod.__getattr__ = lambda n, _s=stub: getattr(_s, n)
            if spec.name in ("pythoncom", "pywintypes"):
                mod.com_error = com_error
            return mod

        def exec_module(self, module):
            pass

    for name in [n for n in sys.modules if _is_faked(n)]:
        del sys.modules[name]
    sys.meta_path.insert(0, Finder())
    import ctypes
    fake_dll = Fake()
    for attr in ("windll", "oledll", "cdll"):
        setattr(ctypes, attr, fake_dll)
    for attr in ("WinDLL", "OleDLL"):
        setattr(ctypes, attr, lambda *a, **k: fake_dll)


def _install_guard(sandbox):
    """一時フォルダの外を変える手・外へ出る手を止める。"""
    root = os.path.normcase(os.path.realpath(sandbox))

    def inside(p):
        if isinstance(p, int):
            return True
        try:
            p = os.fsdecode(p)
        except TypeError:
            return False
        if p.lower() in ("nul", os.devnull.lower()):
            return True
        return os.path.normcase(os.path.realpath(p)).startswith(root + os.sep)

    blocked = ("subprocess.Popen", "os.system", "os.startfile", "os.exec", "os.spawn", "os.posix_spawn",
               "os.kill", "socket.connect", "socket.getaddrinfo", "_winapi.CreateProcess",
               "_winapi.TerminateProcess")
    one_path = ("os.remove", "os.rmdir", "os.mkdir", "os.chmod", "os.truncate", "shutil.rmtree", "os.utime")
    two_paths = ("os.rename", "os.link", "os.symlink", "shutil.move", "shutil.copyfile", "shutil.copytree")

    def hook(event, args):
        if event in blocked:
            raise PermissionError("smoke: 止めました " + event)
        if event == "open":
            path, mode, flags = args
            writing = (isinstance(mode, str) and any(c in mode for c in "wax+")) or \
                      (isinstance(flags, int) and flags & (os.O_WRONLY | os.O_RDWR | os.O_CREAT | os.O_TRUNC))
            if writing and not inside(path):
                raise PermissionError(f"smoke: 外へは書きません {path}")
        elif event in one_path:
            if not inside(args[0]):
                raise PermissionError(f"smoke: 外は変えません {event} {args[0]}")
        elif event in two_paths:
            if not inside(args[1]):
                raise PermissionError(f"smoke: 外は変えません {event} {args[1]}")

    sys.addaudithook(hook)


def _is_real_bug(exc):
    msg = str(exc)
    if isinstance(exc, NameError):          # UnboundLocalError もここ
        return True
    if isinstance(exc, TypeError):
        return any(s in msg for s in ("required positional argument", "unexpected keyword argument",
                                      "required keyword-only argument", "positional arguments but",
                                      "positional argument but", "multiple values for"))
    if isinstance(exc, AttributeError):
        return msg.startswith("module 'vba") or msg.startswith("module 'form")
    if isinstance(exc, ImportError):
        return msg.startswith("cannot import name") and "vba" in msg
    return False


# 偽のブックの形（セルの中身・部品の種類・呼ぶと失敗するか）。形が 1 つだと、ほかの形を読む道が入口で落ちる。
# 最後の「失敗する」形は、except の中の道を通すため。
_TABLE = tuple(tuple(f"c{r}{c}" for c in range(12)) for r in range(12))
_WORLDS = (("x", 3, False), (100, 3, False), (_TABLE, 3, False), ("x", 1, False), (_TABLE, 1, True))

_HEAVY = ("agent",)     # 旗が多くて 1 回も重いので、表の形と失敗する形の 2 つだけ


def _variants(sub):
    """そのコマンドに撃つ引数の並び。何も無し・番地らしい語・選べる語の全部・旗を 1 本ずつ。"""
    words = [[], ["A1"], ["Sheet1"], ["Sheet1", "A1"], ["A1", "x", "y"]]
    if sub is None:
        return words
    flags = []
    for a in sub._actions:
        if a.option_strings:
            if a.option_strings[0] in ("-h", "--help"):
                continue
            if a.nargs == 0:
                flags.append([a.option_strings[-1]])
            else:
                value = str(next(iter(a.choices))) if a.choices else ("1" if a.type in (int, float) else "A1")
                flags.append([a.option_strings[-1], value])
        elif a.choices:
            for c in a.choices:
                words += [[str(c)], [str(c), "A1"], [str(c), "A1", "x"]]
    return words + [base + f for f in flags for base in (["A1"], ["Sheet1"], ["Sheet1", "A1"])]


def _run_child(tools, sandbox, part, parts):
    import _thread
    import argparse
    import builtins
    import contextlib
    import getpass
    import io
    import threading
    import time

    sys.dont_write_bytecode = True
    sys.path.insert(0, tools)
    os.chdir(tools)
    _fake_modules()
    import vba_manager as vm
    import vbam_core

    xl, wb = Fake(), Fake()
    vbam_core._get_workbook_cached = lambda *a, **k: (xl, wb)
    builtins.input = lambda *a, **k: "exit"     # 確かめには「はい」と言わず、対話の shell は抜ける
    getpass.getpass = lambda *a, **k: ""      # 画面から直に読むので、標準入力を閉じても待ち続ける
    real_sleep = time.sleep
    time.sleep = lambda s: real_sleep(min(s, 0.001))
    _install_guard(sandbox)

    found = {}
    seen = {}           # 数えた例外（番号だけ覚えると、片付いた例外と同じ番号の別の間違いを見落とす・2026-12-24）
    current = [""]
    prefix = os.path.normcase(tools)

    def local_trace(frame, event, arg):
        if event == "exception":
            exc = arg[1]
            if id(exc) not in seen and _is_real_bug(exc):
                seen[id(exc)] = exc
                where = f"{os.path.basename(frame.f_code.co_filename)}:{frame.f_lineno}"
                found.setdefault((where, type(exc).__name__, str(exc)[:200]), current[0])
        return local_trace

    def global_trace(frame, event, arg):
        if os.path.normcase(frame.f_code.co_filename).startswith(prefix):
            frame.f_trace_lines = False
            return local_trace
        return None

    # Python 3.13 から。例外が起きたときだけ呼ばれる＝呼び出しのたびに止まる settrace より速い（3.12 は途中で落ちる版がある・2026-12-24）
    mon = sys.monitoring if sys.version_info >= (3, 13) else None
    if mon is None:
        def watch(on):
            sys.settrace(global_trace if on else None)
    else:
        mine = {}

        def on_raise(code, _offset, exc):
            path = code.co_filename
            if path not in mine:
                mine[path] = os.path.normcase(path).startswith(prefix)
            if mine[path] and id(exc) not in seen and _is_real_bug(exc):
                seen[id(exc)] = exc
                where = f"{os.path.basename(path)}:{sys._getframe(1).f_lineno}"
                found.setdefault((where, type(exc).__name__, str(exc)[:200]), current[0])

        mon.use_tool_id(mon.DEBUGGER_ID, "smoke")
        mon.register_callback(mon.DEBUGGER_ID, mon.events.RAISE, on_raise)

        def watch(on):
            mon.set_events(mon.DEBUGGER_ID, mon.events.RAISE if on else mon.events.NO_EVENTS)

    parser = vm.build_parser()
    subs = {}
    for a in parser._actions:
        if isinstance(a, argparse._SubParsersAction):
            subs.update(a.choices)
    table = vm._raw_command_table()
    done, runs, slow = [], 0, []
    out = sys.__stdout__
    seen_fns, unique = set(), []
    for name, fn in table.items():
        if fn not in seen_fns:
            seen_fns.add(fn)
            unique.append((name, fn))
    # 1 回ずつを均等に配る（コマンドの数で割ると、重いコマンドの組だけ 12 秒・ほかは 3 秒だった・2026-12-24）
    jobs = [(name, fn, w, e) for name, fn in unique
            for w in ((_WORLDS[2], _WORLDS[4]) if name in _HEAVY else _WORLDS) for e in _variants(subs.get(name))]
    for name, fn, (cell, kind, broken), extra in jobs[part::parts]:
        if name not in done:
            done.append(name)
        Fake._STR["Value"] = Fake._STR["Value2"] = Fake._STR["Formula"] = cell
        Fake._INT["Type"] = kind
        Fake.broken = broken
        current[0] = " ".join([name] + extra)
        sink = io.StringIO()
        timer = threading.Timer(1.0, _thread.interrupt_main)
        with contextlib.redirect_stdout(sink), contextlib.redirect_stderr(sink):
            try:
                args, msg, _ = vm.parse_command_tokens(parser, [name] + extra)
                if msg is not None:
                    continue
                runs += 1
                timer.start()
                watch(True)
                fn(args)
            except KeyboardInterrupt:
                slow.append(current[0])
            except BaseException:       # 偽の Excel なので落ちるのは普通。本物の間違いはトレースが拾う
                pass
            finally:
                Fake.broken = False
                watch(False)
                timer.cancel()
                seen.clear()
    result = {"commands": done, "runs": runs, "slow": slow,
              "bugs": [{"where": w, "type": t, "msg": m, "command": c} for (w, t, m), c in sorted(found.items())]}
    out.write("\n" + MARK + json.dumps(result) + "\n")
    out.flush()
    os._exit(0)


# ---------------------------------------------------------------- ここまで

def run_smoke(source=HERE, timeout=300, parts=int(os.environ.get("VBAM_SMOKE_PARTS") or min(16, os.cpu_count() or 1))):
    """コマンドを parts 組に分けて同時に通し、結果をまとめて返す。"""
    master = tempfile.mkdtemp(prefix="vbam_smoke_src_")
    try:
        _copy_tools(source, master)
        with ThreadPoolExecutor(parts) as pool:
            results = list(pool.map(lambda i: _run_part(master, timeout, i, parts), range(parts)))
    finally:
        shutil.rmtree(master, ignore_errors=True)
    bugs = {(b["where"], b["type"], b["msg"]): b for r in results for b in r["bugs"]}
    return {"commands": len({c for r in results for c in r["commands"]}), "runs": sum(r["runs"] for r in results),
            "slow": [c for r in results for c in r["slow"]], "bugs": [bugs[k] for k in sorted(bugs)]}


def _copy_tools(source, dest):
    """道具の写しを dest に作る。前に作られた .pyc も写す（古ければ Python が自分で読み直す）。"""
    cache = os.path.join(source, "__pycache__")
    os.makedirs(os.path.join(dest, "__pycache__"))
    for f in os.listdir(source):
        if f.endswith((".py", ".json", ".md", ".tsv", ".txt")) and not f.startswith("_") \
                and os.path.isfile(os.path.join(source, f)):
            shutil.copy2(os.path.join(source, f), dest)
            pyc = f"{f[:-3]}.{sys.implementation.cache_tag}.pyc"
            if f.endswith(".py") and os.path.isfile(os.path.join(cache, pyc)):
                shutil.copy2(os.path.join(cache, pyc), os.path.join(dest, "__pycache__"))


def _link_tools(master, tools):
    """写しをもう 1 つ作る。書き換わらない .py と .pyc は中身を写さずにつなぐ（つなげなければ写す）。"""
    for sub in ("", "__pycache__"):
        os.makedirs(os.path.join(tools, sub), exist_ok=True)
        for f in os.listdir(os.path.join(master, sub)):
            src, dst = os.path.join(master, sub, f), os.path.join(tools, sub, f)
            if not os.path.isfile(src):
                continue
            try:
                if not f.endswith((".py", ".pyc")):
                    raise OSError
                os.link(src, dst)
            except OSError:
                shutil.copy2(src, dst)


def _run_part(master, timeout, part, parts):
    """道具の写しを一時フォルダに作り、別プロセスで 1 組ぶんのコマンドを通す。"""
    sandbox = tempfile.mkdtemp(prefix="vbam_smoke_")
    try:
        tools = os.path.join(sandbox, "tools")
        _link_tools(master, tools)
        home = os.path.join(sandbox, "home")
        os.makedirs(home)
        env = {k: v for k, v in os.environ.items() if not k.endswith(("_API_KEY", "_TOKEN"))}
        env.update(USERPROFILE=home, HOME=home, APPDATA=home, LOCALAPPDATA=home, TEMP=home, TMP=home,
                   PYTHONIOENCODING="utf-8", PYTHONDONTWRITEBYTECODE="1")
        r = subprocess.run([sys.executable, os.path.abspath(__file__), "--child", tools, sandbox,
                            str(part), str(parts)],
                           env=env, capture_output=True, text=True, encoding="utf-8", errors="replace",
                           timeout=timeout, stdin=subprocess.DEVNULL)
        for line in reversed(r.stdout.splitlines()):
            if line.startswith(MARK):
                return json.loads(line[len(MARK):])
        raise AssertionError(f"結果が返りません (rc={r.returncode})\n{r.stdout[-2000:]}\n{r.stderr[-3000:]}")
    finally:
        shutil.rmtree(sandbox, ignore_errors=True)


def test_every_command_runs_without_programming_errors():
    result = run_smoke()
    assert result["commands"] > 100, result
    lines = [f"{b['where']} {b['type']}: {b['msg']}  ← {b['command']}" for b in result["bugs"]]
    assert not lines, "呼ぶと落ちる所があります:\n" + "\n".join(lines)


if __name__ == "__main__":
    if sys.argv[1:2] == ["--child"]:
        _run_child(sys.argv[2], sys.argv[3], int(sys.argv[4]), int(sys.argv[5]))
    else:
        print(json.dumps(run_smoke(), ensure_ascii=False, indent=1))
