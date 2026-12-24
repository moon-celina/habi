# 하비 상태 훅을 Claude Code 프로젝트 설정(C:\HABI\.claude\settings.json, 결정 154)에 넣고 빼기. install.ps1·uninstall.ps1이 부른다.
#   python 훅설정.py install   --settings <settings.json> --python <python.exe> --script <상태알림.py>
#   python 훅설정.py strip-plugins --settings <settings.json>   판 18까지 넣던 루루(habi-mods 마켓·model-router@habi-mods)만 뺀다(결정 181, 159의 루루 취소)
# - install·uninstall도 하비가 넣었던 루루 줄(habi-mods)을 함께 뺀다. 사용자가 따로 넣은 다른 마켓·플러그인은 그대로.
#   python 훅설정.py uninstall --settings <settings.json>
#   heal(<settings.json>)   상태알림.py가 대화 시작 때 부른다: 판 30 이하 훅이면 새 묶음(Write·Edit도 기다림)으로 바꾼다(결정 239)
# - 남의 설정은 그대로 두고 하비 훅만 더하고 뺀다(하비 훅 = args 끝이 상태알림.py인 것).
# - 처음 넣을 때 원래 파일을 settings.json.hanabiz_backup으로 남기고, 뺄 때 하비 것을 뺀 결과가 원래와 같으면 원래 파일을 글자 그대로 되돌린다.
# - settings.json이 JSON으로 안 읽히면(주석 등) 손대지 않고 종료 코드 3.
import json, os, sys

ASYNC = {"async": True}
GUARDED = "Bash|PowerShell|Write|Edit|MultiEdit|NotebookEdit"   # 판 31부터. 판 30까지는 "Bash|PowerShell"만 기다렸다
EVENTS = {   # 훅 이름은 Claude Code 공식 문서 https://code.claude.com/docs/en/hooks (2026-12-22 확인)
    "SessionStart": [{}], "SessionEnd": [{}], "UserPromptSubmit": [{"sync": True}], "Stop": [{}], "StopFailure": [{}], "SubagentStop": [{}],   # UserPromptSubmit은 대화 제목(행사 이름)을 돌려주려 기다림
    "Notification": [{"matcher": "permission_prompt|elicitation_dialog|agent_needs_input"}],
    "PreToolUse": [{"matcher": GUARDED, "sync": True},   # --doing 명령 허락·하비 밖으로 옮기기 막기(결정 239)는 바로 답해야 해서 기다리게 한다(짧음)
                   {"matcher": "Read|Grep|Glob|WebSearch|WebFetch|AskUserQuestion|mcp__.*"}],
    "PostToolUse": [{"matcher": "*"}], "PostToolUseFailure": [{"matcher": "*"}],
}


def is_ours(h):
    return isinstance(h, dict) and any(str(a).endswith("상태알림.py") for a in (h.get("args") or []))


def strip_ours(cfg):
    hooks = cfg.get("hooks")
    if not isinstance(hooks, dict):
        return strip_plugins(cfg)
    for ev in list(hooks):
        groups = []
        for g in hooks[ev] if isinstance(hooks[ev], list) else []:
            if isinstance(g, dict) and isinstance(g.get("hooks"), list):
                keep = [h for h in g["hooks"] if not is_ours(h)]
                if not keep and g["hooks"]:
                    continue          # 하비 훅만 있던 묶음은 통째로 뺀다
                g = {**g, "hooks": keep}
            groups.append(g)
        if groups or not isinstance(hooks[ev], list):
            hooks[ev] = groups
        else:
            del hooks[ev]
    if not hooks:
        del cfg["hooks"]
    return strip_plugins(cfg)


MKT = "habi-mods"


def strip_plugins(cfg):
    for key, drop in (("extraKnownMarketplaces", lambda k: k == MKT), ("enabledPlugins", lambda k: k.endswith("@" + MKT))):
        d = cfg.get(key)
        if isinstance(d, dict):
            for k in [k for k in d if drop(k)]:
                del d[k]
            if not d:
                del cfg[key]
    return cfg


def read(path):
    if not os.path.exists(path):
        return {}
    with open(path, encoding="utf-8-sig") as f:
        text = f.read()
    return json.loads(text) if text.strip() else {}


def write(path, cfg):
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)
        f.write("\n")


def heal(path):
    """판 30 이하 설정(Write·Edit가 기다리지 않는 묶음)이면 같은 python·상태알림.py로 하비 훅만 다시 넣는다. 하비 훅이 없거나 이미 새 것이면 그대로."""
    if not os.path.exists(path):
        return False
    cfg = read(path)
    mine = [(g, h) for g in (cfg.get("hooks") or {}).get("PreToolUse") or [] if isinstance(g, dict)
            for h in g.get("hooks") or [] if is_ours(h)]
    if not mine or any(g.get("matcher") == GUARDED and not h.get("async") for g, h in mine):
        return False
    h = mine[0][1]
    import contextlib, io
    with contextlib.redirect_stdout(io.StringIO()):   # 훅 안에서 불리므로 화면 글이 클로드에게 가지 않게
        main(["install", "--settings", path, "--python", h["command"], "--script", h["args"][0]])
    return True


def main(argv):
    cmd, opt = argv[0], dict(zip(argv[1::2], argv[2::2]))
    path = opt["--settings"]
    backup = path + ".hanabiz_backup"
    try:
        cfg = read(path)
    except ValueError as e:
        print(f"settings.json을 읽지 못해 손대지 않았습니다: {e}")
        return 3
    if cmd == "install":
        if os.path.exists(path) and not os.path.exists(backup):
            with open(path, "rb") as s, open(backup, "wb") as d:
                d.write(s.read())
        cfg = strip_ours(cfg)
        hooks = cfg.setdefault("hooks", {})
        for ev, groups in EVENTS.items():
            for g in groups:
                h = {"type": "command", "command": opt["--python"], "args": [opt["--script"], "--hook"], "timeout": 10}
                if not g.get("sync"):
                    h.update(ASYNC)
                entry = {"matcher": g["matcher"]} if "matcher" in g else {}
                entry["hooks"] = [h]
                hooks.setdefault(ev, []).append(entry)
        write(path, cfg)
        print(f"하비 훅 {sum(len(v) for v in EVENTS.values())}개 넣음")
        return 0
    if cmd == "strip-plugins":
        if not os.path.exists(path):
            return 0
        before = json.dumps(cfg, sort_keys=True)
        cfg = strip_plugins(cfg)
        if json.dumps(cfg, sort_keys=True) != before:
            write(path, cfg)
            print("루루(habi-mods) 설정 뺌")
        return 0
    if cmd == "uninstall":
        cleaned = strip_ours(cfg)
        if os.path.exists(backup):
            try:
                same = read(backup) == cleaned
            except ValueError:
                same = False
            if same:
                os.replace(backup, path)   # 원래 파일 글자 그대로
                print("하비 훅을 빼고 원래 settings.json으로 되돌림")
                return 0
            os.remove(backup)   # 그사이 사용자가 설정을 바꿨다: 지금 설정에서 하비 것만 뺀다
        if os.path.exists(path) and not cleaned and not os.path.exists(backup):
            os.remove(path)   # 설치 때 하비가 새로 만든 빈 설정 파일
        elif os.path.exists(path):
            write(path, cleaned)
        print("하비 훅을 뺌")
        return 0
    return 2


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
