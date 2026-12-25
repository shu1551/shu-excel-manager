import json

import excel_hooks as eh

SKILL = "# x\n## 手の型（要点）\n表は materials から\n## マクロの手の型（要点）\nget から\n## ほか\n無関係\n"


def test_kinds_sheet_macro_and_excludes():
    assert eh.kinds("この表を整えて") == ["sheet"]
    assert eh.kinds("このシートのマクロが動かない") == ["macro"]
    assert eh.kinds("画面の表示を変えて") == []
    assert eh.kinds("予約をキャンセルして") == []


def test_build_reads_only_the_section(tmp_path):
    p = tmp_path / "SKILL.md"
    p.write_text(SKILL, encoding="utf-8")
    out = eh.build("表を直して", paths=[tmp_path / "none.md", p])
    assert "materials から" in out and "get から" not in out and "無関係" not in out
    assert "get から" in eh.build("マクロを直して", paths=[p])
    assert eh.build("今日の天気", paths=[p]) == ""


def test_install_is_idempotent_and_keeps_others(tmp_path):
    p = tmp_path / "settings.json"
    other = {"hooks": [{"type": "command", "command": "other.py"}]}
    p.write_text(json.dumps({"hooks": {"UserPromptSubmit": [other]}, "x": 1}), encoding="utf-8")
    eh.install(p)
    eh.install(p)
    d = json.loads(p.read_text(encoding="utf-8"))
    assert d["x"] == 1 and d["hooks"]["UserPromptSubmit"][0] == other
    assert len(d["hooks"]["UserPromptSubmit"]) == 2
    eh.install(p, remove=True)
    assert json.loads(p.read_text(encoding="utf-8"))["hooks"]["UserPromptSubmit"] == [other]


def test_install_skips_broken_json(tmp_path):
    p = tmp_path / "settings.json"
    p.write_text("{broken", encoding="utf-8")
    out = eh.install(p)
    assert "settings.json が読めないので書きませんでした" in out
    assert p.read_text(encoding="utf-8") == "{broken"
    assert not (tmp_path / "settings.json.bak").exists()


def test_install_reports_unwritable(tmp_path):
    p = tmp_path / "settings.json"
    p.write_text("{}", encoding="utf-8")
    p.chmod(0o444)  # 読み取り専用
    try:
        out = eh.install(p)
    finally:
        p.chmod(0o666)
    assert "settings.json に書けませんでした" in out
    assert p.read_text(encoding="utf-8") == "{}"


def test_install_skips_wrong_shape(tmp_path):
    p = tmp_path / "settings.json"
    for text in ("[]", '{"hooks": []}'):
        p.write_text(text, encoding="utf-8")
        out = eh.install(p)
        assert "settings.json の形が違うので書きませんでした" in out
        assert p.read_text(encoding="utf-8") == text
        assert not (tmp_path / "settings.json.bak").exists()


def test_guard_stops_hand_edits_of_tools_only():
    """道具の .py を手で書き換える手だけを止める。読むだけ・控えや試しの写し・よその .py は通す（2026-12-25）。"""
    ps = str(eh.HERE)
    unix = ps.replace("\\", "/")
    bash = lambda c, cwd="C:/x": eh.hand_edit("Bash", {"command": c}, cwd)
    q = "'"
    stop = [
        f"cd \"{unix}\"; py - <<'EOF'\np='vbam_core.py'; s=open(p,encoding='utf-8').read()\nopen(p,'w',encoding='utf-8').write(s)\nEOF",
        f"py - <<'EOF'\nP=r{q}{ps}{q}\nopen(P+r'\\vbam_core.py','w').write('')\nEOF",
        f"py - <<'EOF'\nimport pathlib\np=pathlib.Path(r'{ps}')/'vbam_core.py'\np.write_text('x')\nEOF",
        f"cd '{unix}' && sed -i 's/a/b/' vbam_core.py", "cd \"$P/python_scripts\" && sed -i 's/a/b/' vbam_core.py",
        f"cd \"{unix}/../publish\"; sed -i 's/a/b/' ../{eh.HERE.name}/vbam_core.py",
        f"cp /tmp/a.py \"{unix}/vbam_core.py\"", f"cp /tmp/vbam_core.py \"{unix}\"", f"echo x >> \"{unix}/vbam_core.py\"",
        f"cd \"{unix}\"\npy - <<'EOF'\ndef sub(f,a,b):\n    s=open(f).read(); open(f,'w').write(s.replace(a,b))\nsub('vbam_core.py','a','b')\nEOF",
    ]
    stop += [
        f"cd /tmp/a; cat > /tmp/a/e.py <<'E'\nf='x.py'; s=open(f).read()\nf=r'{ps}'+r'\\vbam_core.py'; open(f,'w').write(s)\nE\npy e.py",
        f"cd \"{unix}\"; py - <<'E'\nF={{'vbam_core.py':'x'}}\nfor p,s in F.items(): open(p,'w').write(s)\nE\ncd /tmp",
        f"py - <<'E'\nP=r'{ps}'\ndef save(n,s): open(P+'/'+n,'w').write(s)\nsave('vbam_core.py','x')\nE",
        "cat > /tmp/e.py <<'E'\np='vbam_core.py'; s=open(p).read()\nopen(p,'w').write(s)\nE",
        f"cd \"{unix}\"; py - <<'E'\ndef edit(p,s):\n    open(p,'wb').write(s)\nedit('vbam_core.py',b'')\np='memo.py'; open(p,'w').write('')\nE",
    ]
    for c in stop:
        assert bash(c) == "vbam_core.py", c
    assert eh.hand_edit("Edit", {"file_path": ps + "\\vbam_core.py"}) == "vbam_core.py"
    assert eh.hand_edit("PowerShell", {"command": f"Set-Content -Path \"{ps}\\vbam_core.py\" -Value x"}) == "vbam_core.py"
    go = [
        f"cd \"{unix}\"; grep -n x vbam_core.py | head > /tmp/o.txt", f"cp \"{unix}/vbam_core.py\" /tmp/keep/",
        f"cd \"{unix}\"; py sync_tools.py --from proj 2>&1 | tail -3",
        "py - <<'EOF'\nopen(r'C:\\tmp\\vbam_core.py','w').write('x')\nEOF", "cd /tmp && sed -i 's/a/b/' vbam_core.py",
        f"cd \"{unix}\"; py - <<'EOF'\ns=open('vbam_core.py').read(); open('C:/tmp/out.txt','w').write(s)\nEOF",
    ]
    go += [f"cd /c/tmp && cp a.py copy/{eh.HERE.name}/vbam_core.py", f"echo x > C:/tmp/{eh.HERE.name}/vbam_core.py"]
    go += [                                              # py_fix に渡す頼みを作る台本・手引きや試しの台本の直し
        f"cd \"{unix}\"; py - <<'E'\nT='vbam_core.py'; L=open(T).read()\njson.dump(L,open(sys.argv[1]+'/e.json','w'))\nE",
        f"cd \"{unix}\"; py - <<'E'\np='../HANDOVER.md'; s=open(p).read()\nopen(p,'w').write(s+'vbam_core.py')\nE",
    ]
    for c in go:
        assert bash(c) == "", c
    assert eh.hand_edit("Edit", {"file_path": "C:/other/vbam_core.py"}) == ""
    assert eh.hand_edit("Write", {"file_path": "C:/other/a.py", "content": "print('vbam_core.py')"}) == ""
    why = eh.guard_reason({"tool_name": "Edit", "tool_input": {"file_path": ps + "/vbam_core.py"}})
    assert "py_fix(edits=" in why and "vbam_core.py" in why


def test_guard_is_installed_only_when_asked_and_kept_after(tmp_path):
    p = tmp_path / "settings.json"
    other = {"matcher": "Edit", "hooks": [{"type": "command", "command": "other.py"}]}
    p.write_text(json.dumps({"hooks": {"PreToolUse": [other]}}), encoding="utf-8")
    pre = lambda: json.loads(p.read_text(encoding="utf-8"))["hooks"].get("PreToolUse")
    eh.install(p)
    assert pre() == [other]                              # 頼まなければ足さない
    eh.install(p, guard=True)
    eh.install(p)
    assert len(pre()) == 2 and pre()[1]["hooks"][0]["command"].endswith(" guard")
    eh.install(p, remove=True)
    assert pre() == [other]


def test_tool_names_with_cell_inside_are_not_sheet_talk():
    """「エクセルマネージャー」は「セル」を含むだけ。道具を直す頼みに、表の手順を差し込まない（2026-12-24）。"""
    assert eh.kinds("エクセルマネージャーの更新登録が遅い") == []
    assert eh.kinds("エクセルマネージャーで表を直して") == ["sheet"]


def test_stop_asks_to_go_on_only_when_background_tests_failed(monkeypatch, capsysbinary):
    import io

    import vbam_pytools
    import vbam_testpick
    marks = []
    monkeypatch.setattr(vbam_pytools, "mark", lambda kind, *a, **k: marks.append(kind))
    for why in ("落ちています", ""):
        monkeypatch.setattr(vbam_testpick, "stop_reason", lambda d, w=why: w if d == {"stop_hook_active": False} else "読めていない")
        monkeypatch.setattr("sys.stdin", io.TextIOWrapper(io.BytesIO(b'{"stop_hook_active": false}'), encoding="utf-8"))
        assert eh.main(["done"]) == 0
        out = capsysbinary.readouterr().out.decode("utf-8")
        assert (json.loads(out) == {"decision": "block", "reason": why}) if why else out == ""
    assert marks == ["done"]                             # 続きを頼んだ回は、まだ終わりの印を付けない


def test_left_excel_is_reported_once_and_users_own_empty_window_is_not(monkeypatch, tmp_path):
    state = tmp_path / "left.json"
    now = {"10": eh.FRAME}                          # 頼みの前からある空の窓（使う人が開いた物）
    monkeypatch.setattr(eh, "empty_excels", lambda: dict(now))
    eh.left_mark("s1", state)
    data = {"session_id": "s1"}
    assert eh.left_reason(data, state, wait=0) == ""
    now["20"] = eh.FRAME                            # この頼みの間に空になった
    assert eh.left_reason({**data, "stop_hook_active": True}, state, wait=0) == ""
    why = eh.left_reason(data, state, wait=0)
    assert "20" in why and "10" not in why
    assert eh.left_reason(data, state, wait=0) == ""    # 同じ物は 2 度言わない
    now["10"] = eh.HIDDEN                           # 閉じても終われず、見えないまま居座る
    eh.left_mark("s1", state)
    assert "10" in eh.left_reason(data, state, wait=0)
    assert eh.left_reason({"session_id": "知らない会話"}, state, wait=0) == ""
    assert eh.left_reason({}, state, wait=0) == ""
