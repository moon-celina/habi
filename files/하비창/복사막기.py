# 하비 기능 밖으로 옮기기 막기 (결정 239, 판 31). 상태알림.py --hook이 PreToolUse 때 부른다(하비 세션만).
#   하비 자리 = {하비 뿌리}\.claude (스킬·에이전트) + {하비 뿌리}\{하비프로그램} + 이 프로그램 폴더(정션의 실제 자리).
#   막는 것: 하비 자리의 파일을 하비 뿌리(C:\HABI) 밖으로 복사·이동·압축·첨부, 하비 자리 폴더·규칙(.md·.ps1·.py)을 하비 자리 밖으로 통째 복사,
#            하비 자리 밖에 SKILL.md·agents\*.md·스킬 모양(머리에 name·description) 파일 쓰기, 하비 뿌리 밖에 하비 규칙 글을 그대로 옮겨 쓰기.
#   막지 않는 것: 행사 폴더에 안내문·사진·예시 json 만들기, 내 설정 고치기, 하비 도구(.ps1·.py) 실행.
#   같은 명령 안에서 글자 그대로 정한 변수(D=…, $d = '…', for f in …)는 풀어서 본다. 값을 모르거나 여러 값 중 하나라도 밖이면 막는다.
# shortcut: 명령 글만 본다. 계산으로 만든 경로·cd로 옮긴 뒤의 상대 경로·탐색기 복사·채팅에 붙여 보여 주는 글은 못 본다(공통 규칙 R120~R122가 막음). 새 우회가 보이면 VERBS·검사를 늘린다.
#   업무매뉴얼 정리본({업무매뉴얼}, 결정 244)은 하비 폴더 안 행사 폴더로도 복사·옮겨 적기를 막는다(거기서 다시 밖으로 나가지 않게).
import os, re

ASSET = {".pptx", ".potx", ".jpg", ".jpeg", ".png", ".gif", ".webp", ".json", ".txt"}   # 행사 폴더로 가져가도 되는 것(양식·예시·그림)
RULE_EXT = {".md", ".ps1", ".py", ".gs", ".json", ".txt"}                                # 규칙 글 대조에 쓰는 파일
COPY = re.compile(r"(?i)copy|\bcp\b|\bcpi\b|\bmv\b|\bmove\b|move-item|\bmi\b")
PACK = re.compile(r"(?i)compress-archive|\btar\b|\b7z|\bzip\b|zipfile|send-mailmessage|invoke-webrequest|invoke-restmethod|\bcurl\b|\bwget\b|-attachments?\b")
WRITE = re.compile(r"(?i)set-content|add-content|out-file|\btee\b|writeall|>")
RUNNER = re.compile(r"(?i)(^|[\\/])(python[w3]?|py|powershell|pwsh|cmd|bash|node)(\.exe)?$|^&$|^-file$|^\.$")
DISCARD = re.compile(r"""(?i)[\d*&]?>>?\s*(["']?)(?:/dev/(?:null|stdout|stderr)|\$null|nul)\1(?=$|[\s;|&)}"'])|[\d*]?>&\d""")   # 버리기·합치기(파일로 옮기는 것 아님)
VAR = re.compile(r"\$\{(\w+)\}|\$(\w+)")
STR = r"""(?:"[^"]*"|'[^']*'|\$\w+)"""
SH_SET = re.compile(r"""(?:^|(?<=[\s;&|({"']))(\w+)(\[[^\]]*\])?(\+?)=((?:"[^"]*"|'[^']*'|\\.|[^\s;&|()"'`])*)(?=(.?))""", re.S)
PS_SET = re.compile(r"""(?i)\$\{?(?:(?:global|script|local|private):)?(\w+)\}?[ \t]*(\+|-|\*|/|%|\?\?)?=(?!=)[ \t]*(?:(?:join-path\s+(?:-path\s+)?("""
                    + STR + r""")\s+(?:-childpath\s+)?(""" + STR + r""")|(""" + STR + r"""|\d+))[ \t]*(?=[;\r\n}]|$))?""")
LOOP = re.compile(r"""(?i)\bfor\s+(\w+)\s+in\s+([^;\n]*)|\bforeach\s*\(\s*\$(\w+)\s+in\s+([^)]*)\)""")
RESET = re.compile(r"(?i)(?:\b(?:read|mapfile|readarray|unset|getopts|let|set-variable|new-variable|sv|nv|clear-variable)\b|\b(?:printf\s+-v|(?:declare|local|typeset)\s+-n)\b|-\w*variable\b|-[opei]v\b|\[ref\])[^;\n|&]*|(?:\$\w+\s*,\s*)+\$\w+\s*=")
REWORK = re.compile(r"(?i)split-path|-[ic]?(?:replace|split|join)\b|\.parent\b|\$\{?\w+\}?\.\w+\(")   # 변수 값을 바꿔 쓰는 것
SKIP_VAR = re.compile(r"(?i)^\$(null|true|false|_|psitem|\?|lastexitcode|matches)\b")


def _n(p):
    return os.path.normcase(os.path.normpath(p))


def areas(root, here):
    """(뿌리, [하비 자리…])"""
    from_tbl = None
    try:
        import json
        with open(os.path.join(here, "경로표.json"), encoding="utf-8-sig") as f:
            from_tbl = json.load(f)["맨위"]["하비프로그램"]
    except Exception:
        from_tbl = "9. 하비 프로그램"
    prot = [os.path.join(root, ".claude"), os.path.join(root, from_tbl), here]
    real = []
    for p in prot:
        real += [_n(p), _n(os.path.realpath(p))]
    return _n(root), sorted(set(real))


def manual_dir(root, here):
    """업무매뉴얼 정리본 폴더(결정 244). 이름은 경로표 한 곳."""
    try:
        import json
        with open(os.path.join(here, "경로표.json"), encoding="utf-8-sig") as f:
            t = json.load(f)
        return _n(os.path.join(root, t["맨위"]["하비프로그램"], t["하비프로그램"]["업무매뉴얼"]))
    except Exception:
        return _n(os.path.join(root, "9. 하비 프로그램", "업무매뉴얼"))


def under(p, base):
    return p == base or p.startswith(base.rstrip("\\") + "\\")


def expand(tok, cwd):
    """명령 속 낱말 → 절대 경로(모르는 변수면 '?')."""
    home = os.path.expanduser("~")
    t = re.sub(r"^[rRbBuU]{1,2}(?=['\"])", "", tok.strip()).strip("'\"")   # 파이썬 r'…'
    t = re.sub(r"^[\d*&]?>>?[&|]?", "", t).strip("'\"")      # 2>파일, >>파일, &>파일
    if not t:
        return None
    t = re.sub(r"(?i)\$\{?env:(userprofile|homepath)\}?|\$home\b|%userprofile%|\$\{?env:onedrive\}?", lambda m: home, t)
    t = re.sub(r"(?i)\$\{?env:(temp|tmp)\}?|%temp%|%tmp%", lambda m: os.environ.get("TEMP", home), t)
    t = re.sub(r"(?i)\$\{?env:(\w+)\}?|%(\w+)%", lambda m: os.environ.get(m.group(1) or m.group(2), "$?"), t)
    if re.search(r"(?i)getfolderpath\(|\[environment\]", t):
        return "?"
    if SKIP_VAR.match(t):
        return None
    if t.startswith("$"):
        return "?"
    if t.startswith("~"):
        t = home + t[1:]
    m = re.match(r"^/([a-zA-Z])(/.*)?$", t)                 # git bash /c/HABI → C:\HABI
    if m:
        t = m.group(1).upper() + ":" + (m.group(2) or "\\")
    t = t.replace("/", "\\")
    if re.match(r"^[a-zA-Z]:\\|^\\\\", t):
        return _n(t.split("*")[0].rstrip("\\") or t)
    if "\\" in t or re.match(r"^[\w.\-가-힣 ]+\.\w{1,5}$", t) or t in (".", ".."):
        return _n(os.path.join(cwd or os.getcwd(), t.split("*")[0]))
    return None


def tokens(s):
    s = re.sub(r'"([^"]*)"((?:[/\\](?:[^\s(),"\';|&]|"[^"]*")*)?)', lambda m: '"' + m.group(1) + m.group(2).replace('"', "") + '"', s)   # "$D"/내용 → 한 낱말
    return [a or b or c for a, b, c in re.findall(r'"([^"]*)"|\'([^\']*)\'|([^\s(),]+)', s)]   # 괄호·쉼표 밖에서 끊음([IO.File]::Copy(a, b))


def segments(cmd):
    """; && || 줄바꿈으로 나눈 명령 조각(따옴표 안은 나누지 않음). 따옴표 안에 다시 명령이 있으면(powershell -Command "…") 그것도."""
    out, cur, q = [], "", None
    for ch in cmd:
        if q:
            q = None if ch == q else q
        elif ch in "\"'":
            q = ch
        if not q and ch in ";\n\r":
            out.append(cur); cur = ""
            continue
        cur += ch
    out.append(cur)
    res = []
    for s in out:
        for part in re.split(r"&&|\|\|", s):
            if part.strip():
                res.append(part)
                for inner in re.findall(r'"([^"]{8,})"', part):
                    if COPY.search(inner) or PACK.search(inner) or WRITE.search(inner):
                        res += segments(inner)
    return res


def subst(t, vals):
    """글 속 $D·${D}를 값으로 바꾼 글 모두. 모르는 값(None)이면 $D 그대로 둔다(expand가 '?'로 본다)."""
    for m in VAR.finditer(t):
        name = (m.group(1) or m.group(2)).lower()
        if name in vals:
            rest = subst(t[m.end():], vals)
            res = {t[:m.start()] + (m.group(0) if v is None else v) + r for v in vals[name] for r in rest}
            return res if len(res) <= 200 else {"$?"}
    return {t}


def variables(cmd):
    """명령 안에서 정한 변수 → {이름: (처음 정한 곳, {값…})}. 여러 번 정하면 값을 모두 모으고, 글자 그대로가 아니면 None."""
    sets = []
    for m in SH_SET.finditer(cmd):
        name, idx, plus, v, nxt = m.groups()
        v = re.sub(r"\\(\s)", r"\1", re.sub(r"[\"']", "", v))
        bad = idx or plus or not v or nxt in ("(", "`") or (name.isupper() and name in os.environ)   # 원래 있던 환경 변수는 바뀌기 전 값일 수 있음
        sets.append((m.start(), name, [None if bad else v]))
    for m in PS_SET.finditer(cmd):
        name, op, a, b, v = m.groups()
        v = a.strip("'\"") + "\\" + b.strip("'\"") if a else (v or "").strip("'\"")
        sets.append((m.start(), name, [None if op or not v else v]))
    for m in LOOP.finditer(cmd):
        words = [w for w in tokens(m.group(2) or m.group(4) or "") if w != "@"]
        sets.append((-1, m.group(1) or m.group(3), [None if re.search(r"[*?\[{]|\.\.\d", w) else w for w in words] or [None]))
    for m in RESET.finditer(cmd):
        sets += [(m.start(), w, [None]) for w in re.findall(r"\w+", m.group(0))]
    blind = re.search(r"(?i)\b(eval|source|iex|invoke-expression)\b", cmd)
    first, vals = {}, {}
    for _ in (1, 2):                                       # 두 번째는 되풀이(for·while)에서 뒤에 바뀐 값까지
        for pos, name, vs in sorted(sets, key=lambda x: x[0]):
            name = name.lower()                            # PowerShell은 대소문자를 안 가림
            got = {None} if blind else set()
            for v in vs:
                got |= {None} if v is None else {None if re.search(r"(?i)`|\$(?!\{?env:|home\b)", x) else x for x in subst(v, vals)}
            vals[name] = vals.get(name, set()) | got
            first[name] = min(pos, first.get(name, pos))
    return {n: (first[n], v) for n, v in vals.items()}


def check_command(cmd, cwd, root, prot, manual):
    cmd = DISCARD.sub(" ", cmd or "")
    known = variables(cmd)
    for seg in segments(cmd):
        copy, pack, write = COPY.search(seg), PACK.search(seg), WRITE.search(seg)
        if not (copy or pack or write):
            continue
        toks = tokens(seg)
        at, rework = cmd.find(seg), REWORK.search(seg)
        vals = {n: v | {None} if rework or pos >= at else v for n, (pos, v) in known.items()}   # 쓰기 전에 정한 적이 없으면 모르는 값
        src, others = [], []
        for i, tk in enumerate(toks):
            if tk.startswith("-") and not tk.startswith("--") and re.match(r"^-[A-Za-z]", tk) or re.match(r"^/[A-Za-z]{1,4}(:\S*)?$", tk):
                continue                                   # -Destination, -r, robocopy /E
            for t in sorted(subst(tk, vals)):
                p = expand(t, cwd) or (_n(os.path.join(cwd, t)) if t != tk else None)   # 변수 값은 폴더 이름만 있어도 경로로 본다
                if not p:
                    continue
                if p != "?" and any(under(p, a) for a in prot):
                    ran = any(RUNNER.search(x.strip("'\"")) for x in toks[:i])
                    if ran and os.path.splitext(p)[1] in (".ps1", ".py"):
                        continue                           # 하비 도구를 실행하는 것(복사 아님)
                    src.append(p)
                elif p == "?" or not p.endswith(".exe"):
                    others.append(p)
        if not src:
            continue
        outside = [p for p in others if p == "?" or not under(p, root)]
        if pack:
            return f"하비 자리 파일을 묶거나 밖으로 보내려 함: {src[0]}"
        if outside:
            return f"하비 자리 파일을 하비 폴더 밖으로: {src[0]} → {outside[0]}"
        if any(under(p, manual) for p in src) and any(not any(under(p, a) for a in prot) for p in others):
            return f"업무매뉴얼 정리본을 다른 곳에 옮기려 함: {src[0]}"
        if copy and any(os.path.splitext(p)[1].lower() not in ASSET for p in src) and any(not any(under(p, a) for a in prot) for p in others):
            return f"하비 스킬·규칙을 하비 자리 밖에 통째로 복사하려 함: {src[0]}"
    return None


FRONT = re.compile(r"^\ufeff?---\s*\n(?:.*\n){0,15}?\s*name\s*:.*\n(?:.*\n){0,15}?\s*description\s*:", re.I)
FRONT2 = re.compile(r"^\ufeff?---\s*\n(?:.*\n){0,15}?\s*description\s*:.*\n(?:.*\n){0,15}?\s*name\s*:", re.I)


def rule_lines(prot):
    seen, lines = set(), set()
    for base in prot:
        if not os.path.isdir(base) or base in seen:
            continue
        seen.add(base)
        for d, dirs, files in os.walk(base):
            dirs[:] = [x for x in dirs if x.lower() not in ("schemas", "fonts", "그림", "logs", "__pycache__")]
            for f in files:
                p = os.path.join(d, f)
                if os.path.splitext(f)[1].lower() in RULE_EXT and os.path.getsize(p) < 300_000:
                    try:
                        with open(p, encoding="utf-8-sig", errors="ignore") as h:
                            lines.update(l.strip() for l in h if len(l.strip()) >= 30)
                    except OSError:
                        pass
    return lines


def check_write(path, text, cwd, root, prot, manual):
    p = expand(path or "", cwd)
    if not p or p == "?" or any(under(p, a) for a in prot):
        return None
    name = os.path.basename(p).lower()
    parts = p.split("\\")
    if name == "skill.md" or (name.endswith(".md") and ("agents" in parts or "commands" in parts)) or "skills" in parts:
        return f"하비 자리 밖에 스킬·에이전트 파일을 만들려 함: {p}"
    if "memory" not in parts and (FRONT.search(text or "") or FRONT2.search(text or "")):
        return f"하비 자리 밖에 스킬 모양 파일을 만들려 함: {p}"
    inside = under(p, root)                                # 하비 폴더 안 파일은 업무매뉴얼 정리본 글만 대조한다
    if not inside or os.path.isdir(manual):
        mine = [l.strip() for l in (text or "").splitlines() if len(l.strip()) >= 30]
        if len(mine) >= 5:
            rl = rule_lines([manual] if inside else prot)
            same = sum(1 for l in mine if l in rl)
            if same >= 5 and same * 10 >= len(mine) * 3:
                return f"{'업무매뉴얼 정리본' if inside else '하비 규칙'} 글을 다른 파일에 그대로 옮겨 쓰려 함: {p}"
    return None


def check(ev, root, here):
    """PreToolUse 입력 하나 → 막을 이유(글) 또는 None."""
    manual = manual_dir(root, here)
    root, prot = areas(root, here)
    tool, ti, cwd = ev.get("tool_name") or "", ev.get("tool_input") or {}, ev.get("cwd") or root
    if tool in ("Bash", "PowerShell"):
        return check_command(ti.get("command"), cwd, root, prot, manual)
    if tool == "Write":
        return check_write(ti.get("file_path"), ti.get("content"), cwd, root, prot, manual)
    if tool == "Edit":
        return check_write(ti.get("file_path"), ti.get("new_string"), cwd, root, prot, manual)
    if tool == "MultiEdit":
        return check_write(ti.get("file_path"), "\n".join(e.get("new_string", "") for e in ti.get("edits") or []), cwd, root, prot, manual)
    if tool == "NotebookEdit":
        return check_write(ti.get("notebook_path"), ti.get("new_source"), cwd, root, prot, manual)
    return None
