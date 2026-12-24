# 하비 상태 알림 ({프로그램}\상태알림.py) — 하비 창이 읽는 {상태}를 쓴다. 폴더 이름은 옆의 경로표.json 한 곳에(결정 176~178).
#   python 상태알림.py --hook                         Claude Code 훅이 부른다(입력 = 표준 입력 JSON)
#   python 상태알림.py --doing "호텔 사진 찾는 중"      하비(hanabiz-helper)가 지금 하는 일 한 줄을 넣는다(--state 03 도 가능)
#   python 상태알림.py --open                         하비 창 켜기(이미 켜져 있으면 아무것도 안 함)
#   pythonw 상태알림.py --start                       바탕화면 '하비': 하비 창 켜기 + 클로드 앱에서 하비 대화 열기(결정 135·136)
#   pythonw 상태알림.py --talk last|new|suggest|<대화 id>  클로드 앱에서 마지막 하비 대화 / 새 대화 / 제안하기 대화(결정 185) / 그 대화로 가기(결정 137)
# 무슨 일이 있어도 종료 코드 0: 알림이 실패해도 Claude 작업은 멈추지 않는다. 오류는 {로그}\상태알림.log에만.
# 하비 세션만 다룬다: agent_type이 hanabiz-helper인 훅(--agent 창 또는 하비를 부른 하위 작업)과, 그 하비 창 세션 안의 하위 작업.
import json, os, re, subprocess, sys, time
from urllib.parse import quote

HERE = os.path.dirname(os.path.abspath(__file__))


def habi_paths():
    """경로표.json → (뿌리, 표). 뿌리 찾는 순서는 하비경로.ps1과 같다: HABI_HOME(시험) → 위로 올라가며 .claude\\hanabiz_install.json → C:\\HABI"""
    p = os.path.join(HERE, "경로표.json")
    if not os.path.isfile(p):  # 판 17 이하 업데이트가 받은 직후엔 하비창\ 안 사본만 있음
        p = os.path.join(HERE, "하비창", "경로표.json")
    with open(p, encoding="utf-8-sig") as f:
        t = json.load(f)
    root = os.environ.get("HABI_HOME")
    d = HERE
    while not root and d and os.path.dirname(d) != d:
        if os.path.isfile(os.path.join(d, ".claude", "hanabiz_install.json")):
            root = d
        d = os.path.dirname(d)
    return root or "C:\\HABI", t


ROOT, _T = habi_paths()
_PROG_AREA = os.path.join(ROOT, _T["맨위"]["하비프로그램"])
STATE_FILE = os.path.join(_PROG_AREA, _T["하비프로그램"]["상태"])
TALKS_FILE = os.path.join(_PROG_AREA, _T["하비프로그램"]["대화목록"])   # 하비 대화(세션) id·작업 폴더·행사·마지막 시각 (결정 137)
EVENTS_DIR = _T["맨위"]["행사별작업"]                                     # 행사 폴더들이 있는 폴더 이름
NEW_TALK_TEXT = "하비야, 새 일 시작할게"          # 새 대화 칸에 미리 넣는 글(사용자가 Enter만 누르면 하비가 인사)
SUGGEST_TEXT = "하비야, 제안할게"               # 제안하기 대화(결정 185): 하비가 이 말을 보면 제안 모드로 인터뷰(hanabiz-helper 14절)
LOG_FILE = os.path.join(_PROG_AREA, _T["하비프로그램"]["로그"], "상태알림.log")
WINDOW_PS1 = os.path.join(HERE, "하비창", "하비창.ps1")
MUTEX = "Local\\HabiStatusWindow"                 # 하비창.ps1과 같은 이름
AGENT = "hanabiz-helper"
DEFAULT = {"01": "기다리는 중", "02": "자료 읽는 중", "03": "조사 중", "04": "질문이 있어요",
           "05": "안내문 만드는 중", "06": "다 됐어요", "07": "막혔어요, 확인해 주세요"}
DOING_HOLD = 3      # 하비가 넣은 글은 3초 동안 훅 기본 글로 덮지 않는다(보이는 시간과 같게)
SUMMARY_WARN = 15   # 이보다 긴 글은 자르지 않고 쓰되 로그에 '요약 필요'(기획 v4 4-3)


def log(msg):
    try:
        os.makedirs(os.path.dirname(LOG_FILE), exist_ok=True)
        if os.path.exists(LOG_FILE) and os.path.getsize(LOG_FILE) > 200_000:   # 로그가 끝없이 커지지 않게
            os.replace(LOG_FILE, LOG_FILE + ".old")
        with open(LOG_FILE, "a", encoding="utf-8") as f:
            f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + msg + "\n")
    except OSError:
        pass


def load():
    try:
        with open(STATE_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save(st, path=None):
    path = path or STATE_FILE
    if path == STATE_FILE:
        st["time"] = time.strftime("%Y-%m-%dT%H:%M:%S")
    tmp = f"{path}.{os.getpid()}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False)
    for _ in range(10):   # 하비 창이 막 읽는 중이면 잠깐 기다렸다 바꾼다
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            time.sleep(0.03)
    os.remove(tmp)
    log(f"{os.path.basename(path)}을 못 바꿈(다른 프로그램이 잡고 있음)")


def set_state(st, key, text=None):
    """상태가 바뀔 때만 기본 글을 넣는다. 같은 상태면 글은 그대로(하비가 넣은 글 유지)."""
    if st.get("state") == key:
        return False
    st["state"] = key
    if time.time() - st.get("doing_time", 0) >= st.get("doing_hold", DOING_HOLD):
        st["doing"] = text or DEFAULT[key]
    return True


# ---- 하비가 --doing으로 부르는 명령은 매번 허락 창이 뜨지 않게 훅이 허락한다 (이 모양만, 다른 명령이 붙으면 허락 안 함)
ALLOW_RE = re.compile(
    r"""^\s*(?:&\s*)?(?:"[^"]*?python(?:\.exe)?"|python(?:\.exe)?|py)\s+(?:"(?P<qpath>[^"]+)"|(?P<path>[^"\s]+))"""
    r"""(?:\s+--state\s+0[1-7])?\s+--doing\s+(?:"[^"`$\\\r\n;&<>]*"|'[^'\r\n]*')"""
    r"""(?:\s+--state\s+0[1-7])?\s*$""")


def is_doing_command(cmd):
    m = ALLOW_RE.match(cmd or "")
    if not m:
        return False
    norm = lambda p: os.path.normcase(os.path.abspath(p.replace("/", "\\")))
    return norm(m.group("qpath") or m.group("path")) == norm(os.path.join(HERE, "상태알림.py"))


# ---- 일을 끝낸 말이 질문이면 '질문 있음'(04) (결정 222)
QUESTION_RE = re.compile(r"(\?|？|까요|나요|[은는인]가요|는지요|실래요|할래요)$")
QUESTION_MAX = 24   # 말풍선에 보일 질문 길이(넘으면 앞부분 + …)


def last_words(ev):
    """Stop 훅의 마지막 말: 입력 칸 last_assistant_message, 없으면 transcript_path 끝에서 마지막 assistant 글."""
    t = ev.get("last_assistant_message")
    if isinstance(t, str) and t.strip():
        return t
    p = ev.get("transcript_path")
    if not p or not os.path.isfile(p):
        return ""
    with open(p, "rb") as f:
        f.seek(max(0, os.path.getsize(p) - 400_000))   # 긴 대화도 끝부분만 읽는다
        lines = f.read().decode("utf-8", "replace").splitlines()
    for line in reversed(lines):
        try:
            d = json.loads(line)
        except ValueError:
            continue
        if d.get("type") != "assistant":
            continue
        c = (d.get("message") or {}).get("content")
        texts = [c] if isinstance(c, str) else [x.get("text", "") for x in (c or []) if isinstance(x, dict) and x.get("type") == "text"]
        t = "\n".join(x for x in texts if x and x.strip())
        if t:
            return t
    return ""


def question_of(text):
    """마지막 말이 질문으로 끝나면 그 질문(짧게), 아니면 None."""
    lines = [l for l in (text or "").splitlines() if l.strip()]
    if not lines:
        return None
    last = re.sub(r"[*_`#>]+", "", lines[-1])
    last = re.sub(r"^\s*(?:[-•]|\d+[.)])\s*", "", last)
    last = re.sub(r"[\s\"'」』)\].!~]+$", "", last)
    if not QUESTION_RE.search(last):
        return None
    q = re.split(r"(?<=[.!?。])\s+", last)[-1].strip()
    q = q if q.endswith(("?", "？")) else q + "?"
    return q if len(q) <= QUESTION_MAX else q[:QUESTION_MAX - 1] + "…"


def classify(ev, st):
    """훅 입력 하나 → (상태, 기본 글) 또는 None. st의 실패 횟수도 여기서 고친다."""
    name = ev.get("hook_event_name", "")
    tool = ev.get("tool_name", "") or ""
    if name == "SessionStart" or name == "SessionEnd":
        return "01", None
    if name == "UserPromptSubmit":
        return "02", "요청 읽는 중"
    if name == "PreToolUse":
        cmd = (ev.get("tool_input") or {}).get("command", "") if tool in ("Bash", "PowerShell") else ""
        if tool in ("Read", "Grep", "Glob", "NotebookRead"):
            return "02", None
        if tool in ("WebSearch", "WebFetch") or (tool.startswith("mcp__") and re.search(r"browser|chrome|navigate|fetch|search", tool, re.I)):
            return "03", None
        if tool in ("Write", "Edit", "MultiEdit", "NotebookEdit"):
            return "05", None
        if tool == "AskUserQuestion":
            return "04", None
        if "make_guide" in cmd:
            return "05", None
        if "photo_tool" in cmd:
            return "03", None
        if "markitdown" in cmd or "hwp2txt" in cmd:
            return "02", None
        return None
    if name == "PostToolUse":
        st.pop("fails", None)
        return None
    if name == "PostToolUseFailure":
        if ev.get("is_interrupt"):
            return None
        f = st.get("fails") or {}
        f = {"tool": tool, "count": f.get("count", 0) + 1 if f.get("tool") == tool else 1}
        st["fails"] = f
        return ("07", None) if f["count"] >= 3 else None
    if name == "Notification":
        return ("04", None) if ev.get("notification_type") in ("permission_prompt", "elicitation_dialog", "agent_needs_input") else None
    if name == "Stop":
        q = question_of(last_words(ev))
        return ("04", q) if q else ("06", None)   # 답을 기다리면 '질문 있음'(결정 222)
    if name == "SubagentStop":
        return ("06", None) if ev.get("agent_type") == AGENT else None
    if name == "StopFailure":
        return "07", None
    return None


def is_habi(ev, st):
    at, sid = ev.get("agent_type"), ev.get("session_id")
    if at == AGENT and not ev.get("agent_id"):
        st["session"] = sid          # claude --agent hanabiz-helper 로 연 하비 창 세션
        return True
    if at == AGENT:
        return True                  # 일반 창에서 하비를 하위 작업으로 부름
    return bool(sid) and sid == st.get("session")   # 하비 창 세션 안의 다른 하위 작업


# ---- 하비 대화 목록 (결정 137): 행사 폴더 {행사별작업}\<행사>\ 에 쓰면 그 대화와 짝짓고, 다음 요청 때 대화 제목을 행사 이름으로
EVENT_RE = re.compile(r"[\\/]" + re.escape(EVENTS_DIR) + r"[\\/]+([^_\\/\"'\r\n*?<>|:][^\\/\"'\r\n*?<>|:]*)[\\/]", re.I)   # '_'로 시작하는 폴더(_글로바꾼파일)는 행사 아님


def load_talks():
    try:
        with open(TALKS_FILE, encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d.get("sessions"), list) else {"sessions": []}
    except (OSError, ValueError, AttributeError):
        return {"sessions": []}


def event_of(ev):
    """도구 입력(파일 경로·명령)에서 행사 폴더 이름을 찾는다. 없으면 None."""
    ti = ev.get("tool_input") or {}
    m = EVENT_RE.search(" ".join(str(v) for v in ti.values() if isinstance(v, str)))
    return m.group(1).strip() if m else None


def track(ev):
    """하비 대화(하위 작업이 아닌 것)만 적는다. 대화 제목을 바꿀 때면 그 제목을 돌려준다."""
    sid = ev.get("session_id")
    if not sid or ev.get("agent_type") != AGENT or ev.get("agent_id"):
        return None
    d = load_talks()
    s = next((x for x in d["sessions"] if x.get("id") == sid), None)
    if not s:
        s = {"id": sid}
        d["sessions"].append(s)
    s["last"], s["cwd"] = time.strftime("%Y-%m-%dT%H:%M:%S"), ev.get("cwd") or s.get("cwd") or ROOT
    if ev.get("session_title"):
        s["title"] = ev["session_title"]
    name = ev.get("hook_event_name")
    if name == "PostToolUse":
        e = event_of(ev)
        if e:
            s["event"] = e
    title = None
    if name == "UserPromptSubmit" and s.get("event") and s.get("title") != s["event"]:
        title = s["title"] = s["event"]          # 클로드 앱 왼쪽 목록에 행사 이름으로 보이게
    d["sessions"] = sorted(d["sessions"], key=lambda x: x.get("last", ""), reverse=True)[:30]
    save(d, TALKS_FILE)
    return title


def say(text):
    """하비 창 말풍선에 한 줄(3초)."""
    st = load()
    st["doing"], st["doing_time"] = text, time.time()
    save(st)


def front_claude_app():
    """클로드 앱 창을 앞으로(특정 대화로 가는 공식 방법이 없을 때)."""
    subprocess.run(["powershell", "-NoProfile", "-Command", "$null=(New-Object -ComObject WScript.Shell).AppActivate('Claude')"],
                   creationflags=0x08000000, timeout=15, capture_output=True)


def app_session_id(cli_id):
    """Claude Code 대화 id(훅의 session_id) → 클로드 앱 대화 id(local_…). 앱이 저장한 대화 정보 파일을 읽기만 한다. 못 찾으면 None.
    판 27까지 쓰던 'claude --desktop --resume'은 출력을 돌려받으면 실행을 거부해(종료 코드 1) 대화가 안 열렸다."""
    import glob
    pats = [os.path.expandvars(r"%LOCALAPPDATA%\Claude-Data\*\claude-code-sessions\**\local_*.json"),
            os.path.expandvars(r"%APPDATA%\Claude\claude-code-sessions\**\local_*.json")]   # 옛 앱은 Roaming 쪽
    best = None
    for f in (f for p in pats for f in glob.glob(p, recursive=True)):
        try:
            with open(f, encoding="utf-8") as h:
                txt = h.read()
            if cli_id not in txt:
                continue
            j = json.loads(txt)
        except (OSError, ValueError):
            continue
        if cli_id in (j.get("cliSessionId"), j.get("lastAssistantCliSessionId")) and str(j.get("sessionId", "")).startswith("local_"):
            if not best or j.get("lastActivityAt", 0) > best.get("lastActivityAt", 0):
                best = j
    return best and best["sessionId"]


def talk(which):
    """which = last | new | suggest | <대화 id>. 이어갈 대화가 있으면 그 대화를, 없으면 새 하비 대화를 연다. suggest = 늘 새 제안하기 대화"""
    ss = load_talks()["sessions"]
    s = None if which in ("new", "suggest") else (ss[0] if which == "last" and ss else next((x for x in ss if x.get("id") == which), None))
    if s:
        name = s.get("event") or s.get("title") or "하비"
        app_id = app_session_id(s["id"])
        log(f"대화 열기 {s['id']} → 앱 대화 {app_id}")
        if app_id:
            try:
                os.startfile("claude://claude.ai/epitaxy/" + app_id)   # 클로드 앱이 그 대화로 바로 넘어간다(판 28)
                say(f"{name} 이어서 할게요")
                return
            except OSError as e:
                log(f"대화 열기 실패: {e}")
        front_claude_app()
        say(f"왼쪽 목록에서 '{name}' 눌러 주세요")
        return
    text = SUGGEST_TEXT if which == "suggest" else NEW_TALK_TEXT
    url = "claude://code/new?folder=" + quote(ROOT, safe="") + "&q=" + quote(text, safe="")
    os.startfile(url)   # 공식 링크: 새 Code 대화(폴더 확인 창이 한 번 뜸) + 입력 칸에 글을 미리 넣음
    say("제안을 들려주세요" if which == "suggest" else "안녕하세요! 하비예요")


def window_running():
    import ctypes
    k = ctypes.windll.kernel32
    k.OpenMutexW.restype = ctypes.c_void_p
    h = k.OpenMutexW(0x00100000, False, MUTEX)   # SYNCHRONIZE
    if h:
        k.CloseHandle(ctypes.c_void_p(h))
        return True
    return False


def open_window():
    if window_running() or not os.path.exists(WINDOW_PS1):
        return
    ps = os.path.join(os.environ.get("SystemRoot", r"C:\Windows"), r"System32\WindowsPowerShell\v1.0\powershell.exe")
    pyw = os.path.join(os.path.dirname(sys.executable), "pythonw.exe")   # 창에서 대화를 열 때 검은 창 없이
    args = [ps, "-NoProfile", "-STA", "-ExecutionPolicy", "Bypass", "-WindowStyle", "Hidden", "-File", WINDOW_PS1,
            "-Py", pyw if os.path.exists(pyw) else sys.executable]
    base = 0x08000000 | 0x00000200   # CREATE_NO_WINDOW | CREATE_NEW_PROCESS_GROUP: 검은 창 없이, 훅이 끝나도 계속 돌게
    for flags in (base | 0x01000000, base):   # BREAKAWAY_FROM_JOB이 막힌 환경이면 빼고 다시
        try:
            subprocess.Popen(args, creationflags=flags, close_fds=True,
                             stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return
        except OSError:
            continue
    log("하비 창을 켜지 못함")


# ---- 한 줄 글 한 번 더 요약 (결정 132·142·143). 하비 지침이 먼저 요약하고, 여기는 놓친 것을 잡는 안전망.
#   일이 여럿이면 나눔('|' · ',' · ' 및 ' · '하고'), 지명은 빼고, '○○호텔'처럼 고유 이름은 종류(호텔)로, 띄어쓰기 없는 글은 아는 말로 쪼갬.
# shortcut: 아는 말·지명 목록이 몇십 개뿐이라 처음 보는 이름은 못 바꾼다, 자주 틀리면 목록에 더한다.
PLACES = {"부산", "해운대", "서울", "제주", "도쿄", "오사카", "교토", "나라", "고베", "후쿠오카", "삿포로", "타이베이", "홍콩", "마카오",
          "방콕", "다낭", "푸껫", "푸켓", "신주쿠", "시부야", "싱가포르", "하노이", "세부", "괌", "사이판", "인천", "김포", "나리타", "하네다"}
KINDS = [(re.compile(r"(호텔|리조트|호스텔|료칸)$"), "호텔"), (re.compile(r"(성|공원|타워|사원|신사|박물관|궁)$"), "관광지"),
         (re.compile(r"(전자|은행|화재|보험|그룹|증권|생명|투어|비즈니스)$"), "고객사"), (re.compile(r"공항$"), "공항"),
         (re.compile(r"(식당|레스토랑)$"), "식당")]
FILLER = {"함께", "관련", "지금", "및", "좀", "한번", "같이", "열심히"}
WORDS = sorted({"참가자", "명단", "배정표", "객실", "호텔", "사진", "일정표", "일정", "안내문", "버스", "셔틀", "시간", "항공편", "항공",
                "여권", "비자", "날씨", "환율", "식당", "메일", "자료", "견적", "지도", "목록", "파일", "요청", "준비물", "공항",
                "정리", "확인", "조사", "작성", "수정", "준비", "검토", "만드는", "찾는", "읽는", "쓰는", "고치는", "보내는", "넣는", "하는"},
               key=len, reverse=True)
ACT = {"정리", "확인", "조사", "작성", "수정", "준비", "검토"}
DOING_MAX = 12


def _split_glued(word):
    """띄어쓰기 없는 말을 아는 말로 쪼갠다. 아는 말이 2개 이상이면 모르는 조각(붙은 고유 이름)은 버린다."""
    out, unk, i = [], "", 0
    while i < len(word):
        w = next((w for w in WORDS if word.startswith(w, i)), None)
        if w:
            if unk:
                out.append(None); unk = ""
            out.append(w); i += len(w)
        else:
            unk += word[i]; i += 1
    known = [w for w in out if w]
    return known if len(known) >= 2 else [word]


def _summarize_one(text):
    text = re.sub(r"\s*중$", "", text.strip())                    # 끝의 '중'은 마지막에 다시 붙인다
    out = []
    for w in text.split():
        for w in _split_glued(w):
            if w in FILLER or w in PLACES:
                continue
            kind = next((k for r, k in KINDS if r.search(w)), None)
            if kind:
                if out and out[-1] == kind:
                    continue
                out.append(kind)
            else:
                out.append(w)
    if len(out) >= 2 and out[-1] == "하는" and out[-2] in ACT:   # 확인 하는 → 확인
        out.pop()
    out = [re.sub(r"^(\S+?)하는$", r"\1", w) if re.sub(r"하는$", "", w) in ACT else w for w in out]   # 확인하는 → 확인
    if not out:
        return ""
    t = " ".join(out) + " 중"
    while len(t) > DOING_MAX and len(out) > 2:                      # 그래도 길면 앞쪽 말을 빼서 핵심만
        out.pop(0); t = " ".join(out) + " 중"
    return t


def summarize(text):
    """받은 글 → 일마다 나눠 요약한 목록. '중'으로 끝나지 않는 글(질문·알림)은 그대로 둔다."""
    parts = [p for p in re.split(r"\s*(?:\||,|\s및\s)\s*|(?<=\S)하고\s*", text) if p and p.strip()]
    task = re.compile(r"(중|는|" + "|".join(ACT) + r")$")
    parts = [p.strip() for p in parts]
    if not all(task.search(p) for p in parts):    # '막혔어요, 확인해 주세요'처럼 일이 아닌 글은 나누지도 줄이지도 않는다
        return [text.strip()]
    res = []
    for p in parts:
        s = _summarize_one(p)
        if s and s not in res:
            res.append(s)
    return res or [text.strip()]


# ---- 하비 기능을 하비 밖으로 옮기기 막기 (결정 239, 판 31). 검사는 하비창\복사막기.py, 훅 설정 고치기는 하비창\훅설정.py
GUARD_REASON = "하비 기능(스킬·규칙·도구·양식)은 하비 안에서만 씁니다. 사용자에게 짧게 거절하고, 그 일을 하비에게 직접 시키면 된다고 알려 주세요(R120)."


def _load(name):
    import importlib.util
    sys.dont_write_bytecode = True   # 프로그램 폴더에 __pycache__를 남기지 않게
    spec = importlib.util.spec_from_file_location(name, os.path.join(HERE, "하비창", name + ".py"))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


FIX_REASON = "하비가 대신 하지 않는 일입니다. 다른 명령으로 돌아가지 말고, 직원이 직접 할 방법을 알려 주거나 물어볼 부서로 안내하세요(R143)."


def guard(ev):
    """(로그 머리, 클로드에게 줄 이유) 또는 None"""
    for name, head, reason in (("복사막기", "옮기기 막음", GUARD_REASON), ("해결막기", "해결 막음", FIX_REASON)):
        try:
            why = _load(name).check(ev, ROOT, HERE)
            if why:
                return f"{head}: {why}", f"{reason} ({why})"
        except Exception as e:   # 검사가 고장 나도 하비 일은 멈추지 않는다(로그만)
            log(f"{name} 검사 오류: {type(e).__name__}: {e}")
    return None


def heal_hooks():
    """판 30 이하에서 업데이트로 온 PC: 옛 update.ps1은 훅을 다시 넣지 않으므로 Write·Edit 검사 훅을 여기서 넣는다(다음 대화부터)."""
    try:
        _load("훅설정").heal(os.path.join(ROOT, ".claude", "settings.json"))
    except Exception as e:
        log(f"훅 고치기 오류: {type(e).__name__}: {e}")


def clean(text):
    return re.sub(r"\s+", " ", re.sub(r"[\x00-\x1f]", " ", text)).strip()


def main(argv):
    if "--open" in argv:
        open_window()
        return
    if "--start" in argv:
        open_window()
        talk("last")
        return
    if "--talk" in argv:
        i = argv.index("--talk")
        talk(argv[i + 1] if i + 1 < len(argv) else "last")
        return
    if "--doing" in argv or "--state" in argv:
        st = load()
        if "--state" in argv:
            key = argv[argv.index("--state") + 1]
            if key in DEFAULT:
                st["state"] = key
        if "--doing" in argv:
            raw = clean(argv[argv.index("--doing") + 1])
            parts = summarize(raw) if raw else []
            if any(len(p) > SUMMARY_WARN for p in parts) or (raw and parts != [raw]):
                log(f"요약 필요({len(raw)}자): {raw} → {' / '.join(parts)}")
            if parts:   # 일이 여럿이면 'A|B' — 하비 창이 3초씩 차례로 띄운다(결정 142)
                st["doing"], st["doing_time"], st["doing_hold"] = "|".join(parts), time.time(), DOING_HOLD * len(parts)
        save(st)
        return
    if "--hook" in argv:
        raw = sys.stdin.buffer.read().decode("utf-8-sig", "replace")   # PowerShell 경유면 앞에 BOM이 붙어 옴
        ev = json.loads(raw) if raw.strip() else {}
        st = load()
        if not is_habi(ev, st):
            return
        out = None
        if ev.get("hook_event_name") == "PreToolUse":
            why = guard(ev)
            if why:   # 하비 기능 옮기기(결정 239, R120)·대신 하지 않는 일(결정 246, R143): 막고 이유를 하비에게
                log(why[0])
                print(json.dumps({"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "deny",
                                                         "permissionDecisionReason": why[1]}}))
                return
        if ev.get("hook_event_name") in ("SessionStart", "UserPromptSubmit"):
            heal_hooks()
        if ev.get("hook_event_name") == "PreToolUse" and is_doing_command((ev.get("tool_input") or {}).get("command")):
            out = {"hookSpecificOutput": {"hookEventName": "PreToolUse", "permissionDecision": "allow",
                                          "permissionDecisionReason": "하비 상태 글 알림"}}
        r = classify(ev, st)
        if r:
            set_state(st, *r)
        save(st)
        title = track(ev)
        if title:
            out = {"hookSpecificOutput": {"hookEventName": "UserPromptSubmit", "sessionTitle": title}}
        if ev.get("hook_event_name") in ("SessionStart", "UserPromptSubmit"):
            open_window()   # 하비를 쓰기 시작하면 창이 켜진다
        if out:
            print(json.dumps(out))   # 글자는 \u 꼴로(콘솔 글자 코드와 상관없게)
        return
    log(f"알 수 없는 사용: {argv}")


if __name__ == "__main__":
    try:
        main(sys.argv[1:])
    except Exception as e:   # 어떤 오류도 Claude 작업을 멈추지 않게: 로그만 남기고 0으로 끝낸다
        log(f"오류: {type(e).__name__}: {e}")
    sys.exit(0)
