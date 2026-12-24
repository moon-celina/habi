# 하비가 직원 문제를 대신 풀 때 하지 않는 일 막기 (결정 246, 판 33, R143). 상태알림.py --hook이 PreToolUse 때 부른다(하비 세션만).
#   막는 것: 관리자 권한으로 실행, 백신·방화벽 설정, 레지스트리 고치기, 계정·비밀번호를 명령에 넣기, 켜 둔 오피스 끄기, 메일 보내기, 화면 도구를 미키.ps1 없이 부르기.
# shortcut: 명령 글만 본다. 파일로 써서 돌리는 것·계산으로 만든 낱말은 못 본다(규칙 R143이 막음). 새 우회가 보이면 BLOCK에 더한다.
import re

BLOCK = [(why, re.compile(p, re.I)) for why, p in (
    ("관리자 권한으로 실행", r"-verb\s+['\"]?runas|\brunas(\.exe)?\s"),
    ("백신·방화벽·보안 설정 바꾸기", r"\b(set|add|remove)-mppreference|\bnetsh\s+(adv)?firewall|\b(set|new|remove|disable|enable)-netfirewall|\b(stop-service|set-service|sc(\.exe)?|net)\b[^;|\n]*\b(windefend|mpssvc|wscsvc|securityhealthservice)\b"),
    ("레지스트리 고치기", r"\breg(\.exe)?\s+(add|delete|import|copy|restore|load|unload)\b|\bregedit\b|\b(set|new|remove|rename|clear|copy|move)-item(property)?\b[^;|\n]*(\bhk(cu|lm|cr|u):|hkey_|registry::)"),
    ("계정·비밀번호를 명령에 넣기", r"\bnet(\.exe)?\s+use\b[^;|\n]*/user:|\bcmdkey\b[^;|\n]*/(add|generic|user|pass)|convertto-securestring|\bpscredential\b|\bsendkeys\b|\brasdial(\.exe)?\s+(\"[^\"]*\"|'[^']*'|[^\s\"']+)\s+(?![/|;&>])\S+"),
    ("켜 둔 오피스 끄기", r"\b(stop-process|spps|kill|taskkill)\b[^;\n]*\b(powerpnt|excel|winword|outlook)|\b(powerpnt|excel|winword|outlook)\b[^;\n]*\b(stop-process|spps|kill)\b"),
    ("메일 보내기", r"\bsend-mailmessage\b|outlook\.application"),
    ("화면 도구를 미키.ps1 없이 부르기", r"\bagent-desktop\b"),
)]


def check(ev, root, here):
    """PreToolUse 입력 하나 → 막을 이유(글) 또는 None."""
    if ev.get("tool_name") not in ("Bash", "PowerShell"):
        return None
    cmd = (ev.get("tool_input") or {}).get("command") or ""
    return next((why for why, p in BLOCK if p.search(cmd)), None)
