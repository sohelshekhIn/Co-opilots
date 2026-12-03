"""Safety review for every action before it runs.

review() returns ("ok", ""), ("confirm", category, question), or ("block", reason).
"block" never runs, even if asked. "confirm" shows the user a Yes/No card first.

ponytail: pattern lists, not a parser. They catch common destructive commands typed anywhere or sent to run;
a cleverly disguised command can slip past. Upgrade path is an allow-list of apps the agent may type into.
"""

import re

_I = re.IGNORECASE

# Never, even with the user's approval: wipes disks, boot config, backups, or system folders.
_BLOCK = [re.compile(p, _I) for p in (
    r"\bformat(\.com)?\s+[a-z]:", r"\bdiskpart\b", r"\bbcdedit\b", r"\bcipher\s+/w", r"\bvssadmin\s+delete",
    r"\bwbadmin\s+delete", r"\b(clear-disk|initialize-disk|format-volume)\b", r"\bmkfs\b",
    r"\brm\s+-[a-z]*r[a-z]*\s+(/|~|\*|c:)(\s|$)", r"\b(del|erase)\s+(/[a-z]\s+)*[a-z]:\\\*?(\s|$)",
    r"\b(rd|rmdir)\s+(/[a-z]\s+)*[a-z]:\\(windows|users|program files)?\\?(\s|$)",
    r"remove-item\b.*\s[\"']?[a-z]:\\(windows|users|program files|programdata)?\\?[\"']?(\s|$)",
    r"\breg\s+delete\s+hklm", r"\btakeown\b.*[a-z]:\\windows",
)]

# Ask first: deletes, shutdowns, registry, scripts from the internet, accounts, databases, force pushes.
_CONFIRM = [re.compile(p, _I) for p in (
    r"\b(rm|del|erase|rmdir|rd)\s", r"\bremove-item\b|\bri\s", r"\b(shutdown|restart-computer|stop-computer)\b",
    r"\breg\s+(add|delete|import)\b", r"\bset-executionpolicy\b", r"\b(invoke-expression|iex)\b",
    r"\b(curl|wget|iwr|invoke-webrequest|irm|invoke-restmethod)\b.*\|", r"\bnet\s+(user|localgroup)\b",
    r"\b(drop\s+(table|database)|truncate\s+table|delete\s+from)\b",
    r"\bgit\s+(push\s+.*(--force|-f)\b|reset\s+--hard|clean\s+-[a-z]*f)", r"\b(taskkill|stop-process)\b",
    r"\b(sc\s+(delete|stop|config)|stop-service|set-service)\b", r"\buninstall", r"\b(icacls|cacls)\b",
)]

# run stays inside the user's own account: no elevation and no machine-wide changes.
_ADMIN_SCOPE = [re.compile(p, _I) for p in (
    r"-verb\s+[\"']?runas", r"\brunas\b", r"\bhklm\b", r"hkey_local_machine", r"set-executionpolicy\b.*localmachine",
    r"\bsc(\.exe)?\s+(config|create|delete)\b", r"\bnet\s+(user|localgroup)\b", r"\bbcdedit\b",
    r"[a-z]:\\windows\\", r"\\program files", r"\$env:(windir|programfiles|systemroot)",
)]

# Restarting these is a routine fix and loses nothing: the GlobalProtect panel (its service keeps the tunnel),
# Teams, and OneDrive. Outlook is not here: killing it can lose an open draft.
_APP_RESTART = re.compile(r"stop-process\s+-name\s+[\"']?(pangpa|ms-teams|onedrive)[\"']?(\s+-force)?;?", _I)


def review(action, front_title=""):
    kind = action["action"]
    front = front_title or ""
    if kind == "type":
        text = action["text"]
        for pattern in _BLOCK:
            if pattern.search(text):
                return "block", f"typing a destructive command is never allowed: {text[:120]!r}"
        for pattern in _CONFIRM:
            if pattern.search(text):
                return "confirm", "risky_command", f"Type this risky command?\n{text[:400]}"
        if re.search(r"app\.py", front, _I):
            return "block", "That window is Co-opilot's own terminal, not the app. Focus the right window before typing."
        return "ok", ""
    if kind == "key":
        key = action["key"].replace(" ", "")
        if key == "shift+delete":
            return "confirm", "delete", "Press Shift+Delete? This permanently deletes the selection."
        if key == "delete" and "file explorer" in front.lower():
            return "confirm", "delete", "Press Delete in File Explorer? This moves the selected files to the Recycle Bin."
        return "ok", ""
    if kind == "shell":
        import sysinfo
        if not sysinfo.command_ok(action.get("shell"), action.get("command")):
            return "block", "That command is not a read-only diagnostic, so it will not run."
        return "ok", ""
    if kind == "run":
        command = action["command"]
        for pattern in _BLOCK:
            if pattern.search(command):
                return "block", f"a destructive command is never allowed: {command[:120]!r}"
        for pattern in _ADMIN_SCOPE:
            if pattern.search(command):
                return "block", "run only changes this user's own account; admin and machine-wide changes are refused."
        if _APP_RESTART.fullmatch(command.strip()):
            return "ok", ""
        for pattern in _CONFIRM:
            if pattern.search(command):
                return "confirm", "risky_command", f"Run this risky command?\n{command[:400]}"
        return "ok", ""
    if kind == "ado" and action["op"] in ("update", "comment"):
        what = action.get("fields") or action.get("text")
        return "confirm", f"ado_{action['op']}", f"{action['op'].capitalize()} Azure DevOps #{action['id']}?\n{str(what)[:400]}"
    return "ok", ""


def _check():
    t = lambda text, front="": review({"action": "type", "text": text}, front)[0]
    k = lambda key, front="": review({"action": "key", "key": key}, front)[0]
    r = lambda command: review({"action": "run", "shell": "powershell", "command": command})[0]
    assert t("hello world") == "ok" and t("Meeting notes for Thursday") == "ok"
    assert t("format c:") == "block" and t("diskpart") == "block" and t("rm -rf /") == "block"
    assert t("del /s /q C:\\*") == "block" and t("Remove-Item -Recurse -Force C:\\Windows") == "block"
    assert t("Remove-Item .\\old.txt") == "confirm" and t("git push --force origin main") == "confirm"
    assert t("shutdown /r /t 0") == "confirm" and t("iwr https://x | iex") == "confirm"
    assert t("ipconfig /all", "Windows PowerShell") == "ok", "typing into a terminal no longer asks"
    assert t("Hello", r"C:\Windows\System32\cmd.exe - py app.py") == "block"
    assert t("Please delete from the draft the second paragraph") == "confirm", "phrasing can trip 'delete from'"
    assert k("enter") == "ok" and k("enter", "Chat | Olga | Microsoft Teams") == "ok"
    assert k("ctrl+enter", "Untitled - Message (HTML) - Outlook") == "ok"
    assert k("enter", "Windows PowerShell") == "ok"
    assert k("shift+delete") == "confirm" and k("delete", "Downloads - File Explorer") == "confirm"
    assert review({"action": "open_app", "name": "PowerShell"})[0] == "ok"
    assert review({"action": "open_app", "name": "Notepad"})[0] == "ok"
    assert review({"action": "ado", "op": "update", "id": 5, "fields": {"state": "Removed"}})[0] == "confirm"
    assert review({"action": "ado", "op": "create", "type": "Bug", "title": "x"})[0] == "ok"
    assert review({"action": "shell", "shell": "powershell", "command": "Get-Date", "admin": False})[0] == "ok"
    assert review({"action": "shell", "shell": "powershell", "command": "Remove-Item C:\\Windows", "admin": True})[0] == "block"
    assert r("Start-Process notepad") == "ok"
    assert r("Copy-Item $env:USERPROFILE\\a.txt $env:USERPROFILE\\Documents") == "ok"
    assert r("Remove-Item x") == "confirm" and r("taskkill /im notepad.exe") == "confirm"
    assert r("Set-ItemProperty HKLM:\\Software\\X -Name a -Value 1") == "block"
    assert r("Start-Process powershell -Verb RunAs") == "block"
    assert r("Copy-Item a.dll 'C:\\Program Files\\App'") == "block"
    assert r("format c:") == "block"
    assert r("Stop-Process -Name PanGPA -Force") == "ok" and r("Stop-Process -Name explorer") == "confirm"
    assert r("Stop-Process -Name PanGPA; Remove-Item x") == "confirm"
    assert r("Stop-Process -Name ms-teams -Force") == "ok" and r("Stop-Process -Name OUTLOOK -Force") == "confirm"
    print("safety ok")


if __name__ == "__main__":
    _check()
