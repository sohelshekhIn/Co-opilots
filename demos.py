"""Hardcoded demo prompts: a known request runs a fixed, scripted fix instead of asking Copilot.

It runs inside the normal task flow, so it looks like any other task: a progress note, the
"hands off" overlay with Stop, a row in the panel for each step, and the real mouse and keyboard
moving on screen. Controls are found by name through UI Automation (pywinauto), not screen position.

run(task, tools, log, status, answer, ensure_chat) returns True when a demo handled the task.
"""

import ctypes
import json
import re
import time
from datetime import datetime, timedelta, timezone

import pyautogui
import pyperclip

import copilot_chat
import desktop

_STEP = 0.7  # pause between visible steps so the audience can follow
_THINK = 5.0  # "reasoning time" before a demo starts, like waiting on Copilot
_GAP = 1.0  # extra pause before each step after the first


class _Steps:
    """Status line and transcript rows, the same way the main loop reports its actions."""

    def __init__(self, log, status, stop):
        self.log, self.status, self.stop, self.n = log, status, stop, 0

    def __call__(self, label, action="look", **fields):
        if self.n:
            self.pause(_GAP)
        self.n += 1
        self.status(f"Step {self.n}: {label}")
        self.log("Action: " + json.dumps({"action": action, "label": label, **fields}))

    def pause(self, seconds=_STEP):
        end = time.time() + seconds
        while time.time() < end:
            if self.stop is not None and self.stop.is_set():
                raise copilot_chat.Stopped()
            pyautogui.failSafeCheck()  # mouse in a screen corner stops it, like every other task
            time.sleep(0.05)


def _click(element, steps):
    """Move the real pointer to the control and click it, so the audience sees it happen."""
    rect = element.rectangle()
    if rect.width() <= 0 or rect.height() <= 0:
        element.invoke()
        return
    point = rect.mid_point()
    pyautogui.moveTo(point.x, point.y, duration=0.45, tween=pyautogui.easeInOutQuad)
    steps.pause(0.15)
    pyautogui.click()


def _wait(find, steps, timeout=8):
    end = time.time() + timeout
    while time.time() < end:
        found = find()
        if found:
            return found
        steps.pause(0.25)
    return None


def _report(headline, *rows):
    """The final answer, one shape for every demo: a bold headline, then '- **Label:** text' rows (empty rows skipped)."""
    return "\n".join([headline] + [f"- **{label}:** {text}" for label, text in rows if text])


# --- PDF opens in the browser instead of Adobe -------------------------------------------------

_PDF = re.compile(r"\bpdfs?\b", re.I)
_PDF_HINT = re.compile(r"\b(browser|edge|chrome|adobe|acrobat|default)\b", re.I)
_PDF_PREFERRED = ("Adobe Acrobat", "Adobe Acrobat Pro", "Adobe Acrobat DC", "Adobe Acrobat Reader")


def wants_pdf_default(task):
    return bool(_PDF.search(task or "") and _PDF_HINT.search(task or ""))


def _pdf_result(win):
    """The '.pdf, <current app>, <type>' button under 'Set a default for a file type'."""
    for button in win.descendants(control_type="Button"):
        if button.element_info.name.lower().startswith(".pdf,"):
            return button
    return None


def pdf_default(task, tools, log, status, ensure_chat=None):
    """Open Default apps and make Adobe Acrobat the default for .pdf. Returns the answer text."""
    ctypes.windll.ole32.CoInitializeEx(None, 0x2)  # UI Automation needs COM on this worker thread
    from pywinauto import Desktop

    steps = _Steps(log, status, tools.stop)
    status("Working")
    steps.pause(1.2)
    tools.say("Windows has a browser set as the default app for .pdf files, so they skip Adobe. "
              "I'll switch .pdf to Adobe in Settings > Default apps.")
    steps.pause(1.0)
    tools.hands_on()
    steps.pause(0.8)

    steps("Opening Settings > Default apps", "open_url", url="ms-settings:defaultapps")
    desktop.open_url("ms-settings:defaultapps")
    screen = Desktop(backend="uia")
    win = screen.window(title="Settings", class_name="ApplicationFrameWindow")
    win.wait("visible ready", timeout=15)
    win.set_focus()
    steps.pause()

    steps("Typing .pdf", "type", text=".pdf")
    box = win.child_window(auto_id="TextBox", control_type="Edit")
    box.wait("visible enabled", timeout=10)
    _click(box.wrapper_object(), steps)
    box.set_edit_text("")
    box.type_keys(".pdf", pause=0.15, with_spaces=True)
    steps.pause(0.4)
    box.type_keys("{ENTER}")  # close the suggestion list, which otherwise covers the result
    result = _wait(lambda: _pdf_result(win), steps)
    if result is None:
        raise RuntimeError("Default apps did not show a .pdf entry")
    before = result.element_info.name.split(",")[1].strip()
    log(f"Demo: .pdf currently opens with {before}")
    steps.pause()

    steps(f".pdf opens with {before}: changing it", "click")
    _click(result, steps)
    picker = screen.window(class_name="Open With")
    if not _wait(lambda: picker.exists(), steps, timeout=4):
        log("Demo: the click did not open the picker; invoking the button instead")
        result.invoke()
    picker.wait("visible ready", timeout=10)
    steps.pause()

    apps = {item.element_info.name: item for item in picker.descendants(control_type="ListItem")}
    target = next((name for name in _PDF_PREFERRED if name in apps), None)
    target = target or next((name for name in apps if name.lower().startswith("adobe")), None)
    if target is None:
        picker.type_keys("{ESC}")
        return ("Adobe isn't installed on this PC, so there is nothing to switch .pdf files to. "
                "I left the default as it was.")
    steps(f"Choosing {target}", "click")
    _click(apps[target], steps)
    if not apps[target].is_selected():
        apps[target].select()
    steps.pause()

    steps("Clicking Set default", "click")
    _click(picker.child_window(auto_id="OpenWith_SingleButton", control_type="Button").wrapper_object(), steps)
    log(f"Demo: set {target} as the default for .pdf")

    steps("Checking the result")
    picker.wait_not("visible", timeout=8)
    steps.pause(1.0)
    after = _wait(lambda: (b := _pdf_result(win)) and target in b.element_info.name and b, steps)
    if after is None:
        raise RuntimeError(f"Windows did not confirm {target} for .pdf")
    return _report(f"**PDFs now open in {target}**, so you can edit them.",
                   ("Before", f".pdf files opened in {before}"),
                   ("Changed in", "Settings › Apps › Default apps"),
                   ("Try it", "double-click any PDF"))


# --- Summarise the open web page and send it to a colleague on Teams --------------------------

CONFIRM_SEND = True  # the app asks before sending any message; set False to send without the Yes/No card

_SUMMARY_PROMPT = (
    "Summarise this web page for a colleague in a short Teams message. Reply with only 3 or 4 bullet lines, "
    "each starting with \"• \" and under 20 words, plain text, no heading, no intro, no links, no markdown.\n\n"
    "Page title: {title}\nAddress: {url}\n\nPage text:\n{text}")
_NAME = re.compile(r"(?:message|msg|chat|note|summary|it)\s+(?:over\s+)?to\s+(.+?)\s+(?:on|in|via|through|using)\s+teams\b"
                   r"|send\s+(.+?)\s+a\s+(?:teams\s+)?(?:message|msg|chat|note)\b", re.I)


def wants_page_to_teams(task):
    task = task or ""
    return bool(re.search(r"\bsumm?ari[sz]", task, re.I) and re.search(r"\bteams\b", task, re.I)
                and re.search(r"\b(web ?page|page|site|article|tab)\b", task, re.I))


def colleague_name(task):
    found = _NAME.search(task or "")
    name = next((g for g in (found.groups() if found else ()) if g), "")
    name = re.sub(r"^my\s+(?:(?:colleague|coworker|co-worker|manager)\s+)?", "", name.strip(" ,.:"), flags=re.I)
    return "" if name.lower() in ("", "my colleague", "a colleague", "colleague", "them", "him", "her") else name


def _edge_window(screen):
    for window in screen.windows(class_name="Chrome_WidgetWin_1"):  # front to back: the latest Edge window first
        if re.search(r"Microsoft.?\s?Edge$", window.window_text()):
            return window
    return None


def _read_page(screen, steps, log):
    """Copy the text of the open Edge tab with Ctrl+A, Ctrl+C. Returns (title, url, text)."""
    from pywinauto.keyboard import send_keys

    edge = _edge_window(screen)
    if edge is None:
        raise RuntimeError("No Microsoft Edge window is open. Open the page in Edge and ask again.")
    edge.set_focus()
    steps.pause(0.5)
    bars = [c for c in edge.descendants(control_type="Edit") if "address" in (c.element_info.name or "").lower()]
    url = bars[0].get_value().strip() if bars else ""
    docs = edge.descendants(control_type="Document")
    if not docs:
        raise RuntimeError("Edge has no page open")
    doc, title = docs[0], docs[0].element_info.name
    doc.set_focus()
    steps.pause(0.3)
    pyperclip.copy("")
    send_keys("^a")
    steps.pause(0.8)  # let the audience see the whole page highlighted
    send_keys("^c")
    text = ""
    for _ in range(12):
        steps.pause(0.25)
        text = pyperclip.paste()
        if text.strip():
            break
    if not text.strip():
        raise RuntimeError("Copying the page gave no text")
    log(f"Demo: copied {len(text)} characters from {title!r} ({url})")
    return title, url, text


def _fallback_summary(text):
    """Used only if Copilot can't be reached: the first few full sentences of the page."""
    sentences = re.findall(r"[A-Z][^.!?\n]{40,200}[.!?]", text)
    return "\n".join("• " + s.strip() for s in sentences[:3]) or "• " + text.strip()[:200]


def _bullets(reply):
    """Copilot's reply as up to four '• ' lines, or '' if it isn't a usable list."""
    text = re.sub(r"^```[a-z]*\n?|```$", "", (reply or "").strip()).strip()
    lines = [re.sub(r"^\s*(?:[-*•]|\d+[.)])\s*", "", line).strip() for line in text.splitlines()]
    lines = [re.sub(r"\*\*|__", "", line) for line in lines if line]
    return "\n".join("• " + line for line in lines[:4]) if len(lines) >= 2 else ""


def _summarise(title, url, text, tools, log, ensure_chat):
    try:
        if ensure_chat:
            ensure_chat()
        body = re.sub(r"\n\s*\n+", "\n", text).strip()[:12000]
        reply = tools.chat.send(_SUMMARY_PROMPT.format(title=title, url=url, text=body))
        summary = _bullets(reply.text)
        if summary:
            return summary
        log("Demo: Copilot's summary was not a list; using the page's own sentences")
    except copilot_chat.Stopped:
        raise
    except Exception as exc:
        log(f"Demo: Copilot summary failed ({exc}); using the page's own sentences")
    return _fallback_summary(text)


_TEAMS_SIDE = re.compile(r"^(sharing control bar|meeting|call)\b|\b(compact view|meeting with)\b", re.I)


def _teams_main(screen):
    """The main Teams window. In a meeting or while sharing, Teams also has a sharing bar and meeting windows."""
    def area(w):
        r = w.rectangle()
        return r.width() * r.height()

    shown = [w for w in screen.windows(class_name="TeamsWebView")
             if (w.window_text() or "").endswith("Microsoft Teams") and w.is_visible() and area(w) > 0]
    return max((w for w in shown if not _TEAMS_SIDE.search(w.window_text())), key=area, default=None)


def _open_teams(screen, steps):
    """Bring the main Teams window up. During a meeting, the taskbar match can be the meeting window instead."""
    import subprocess

    desktop.open_app("Teams")
    teams = _wait(lambda: _teams_main(screen), steps, timeout=6)
    if teams is None:
        # Starting Teams again while it runs shows its main window.
        subprocess.Popen(["explorer.exe", r"shell:AppsFolder\MSTeams_8wekyb3d8bbwe!MSTeams"])
        teams = _wait(lambda: _teams_main(screen), steps, timeout=20)
    if teams is None:
        raise RuntimeError("The main Teams window didn't open")
    return screen.window(handle=teams.handle)  # a spec, so child_window() works on it


def _person_option(teams, name):
    """The people-picker suggestion for this person: their own account, not an admin one or a group chat."""
    words = [w.lower() for w in re.findall(r"[\w'-]+", name)]
    for item in teams.descendants(control_type="ListItem"):
        label = (item.element_info.name or "").lower()
        if (item.element_info.automation_id or "").startswith("fluent-option") \
                and all(w in label for w in words) and ".admin" not in label:
            return item
    return None


def _compose(teams):
    for edit in teams.descendants(control_type="Edit"):
        if (edit.element_info.name or "").lower().startswith("type a message"):
            return edit
    return None


def _box_text(box):
    """What is typed in the Teams message box. An empty box reports its placeholder, which counts as empty."""
    try:
        text = (box.legacy_properties().get("Value") or box.window_text() or "").strip()
    except Exception:
        return ""
    return "" if text.lower() in ("type a message", (box.element_info.name or "").strip().lower()) else text


def page_to_teams(task, tools, log, status, ensure_chat=None):
    """Read the open Edge page, summarise it with Copilot, and send it to a colleague in a Teams chat."""
    ctypes.windll.ole32.CoInitializeEx(None, 0x2)
    from pywinauto import Desktop
    from pywinauto.keyboard import send_keys

    steps = _Steps(log, status, tools.stop)
    name = colleague_name(task)
    if not name:
        reply = tools.ask("Who should I send the summary to on Teams?", allow_text=True)
        name = ((reply or {}).get("text") or "").strip()
        if not name:
            return "I need a name to send the summary to, so I didn't send anything."
    first = name.split()[0].strip(",").capitalize()
    screen = Desktop(backend="uia")

    status("Working")
    steps.pause(1.0)
    tools.say(f"I'll copy the page open in Edge, summarise it, and send the summary to {name} in a Teams chat.")
    steps.pause(0.8)
    tools.hands_on()
    steps.pause(0.8)

    steps("Reading the page open in Edge", "key", key="ctrl+a")
    title, url, text = _read_page(screen, steps, log)
    page = re.sub(r"\s+and \d+ more pages?.*$|\s+-\s+(?:Work|Personal|Profile \d+)\s+-\s+Microsoft.*$"
                  r"|\s+-\s+Microsoft.?\s?Edge$", "", title).strip(" -") or "this page"

    steps("Summarising the page with Copilot", "look")
    summary = _summarise(page, url, text, tools, log, ensure_chat)
    message = f"Hi {first}, here's a quick summary of \"{page}\":\n{summary}" + (f"\nLink: {url}" if url else "")
    log("Demo: message:\n" + message)

    steps("Opening Teams", "open_app", name="Teams")
    teams = _open_teams(screen, steps)
    teams.set_focus()
    steps.pause(0.8)
    send_keys("^2")  # Chat
    steps.pause(1.5)

    steps(f"Starting a new chat with {name}", "key", key="ctrl+n")
    send_keys("^n")
    to = teams.child_window(auto_id="people-picker-input", control_type="ComboBox")
    to.wait("visible enabled", timeout=10)
    _click(to.wrapper_object(), steps)
    to.type_keys(name, with_spaces=True, pause=0.08)
    person = _wait(lambda: _person_option(teams, name), steps, timeout=10)
    if person is None:
        send_keys("{ESC}")
        return f"I couldn't find **{name}** in Teams, so nothing was sent. Check the spelling and ask again."
    steps(f"Choosing {person.element_info.name.split('(')[0].strip(' ,')}", "click")
    _click(person, steps)
    steps.pause()

    steps("Pasting the summary", "key", key="ctrl+v")
    box = _wait(lambda: _compose(teams), steps)
    if box is None:
        raise RuntimeError("Teams did not show a message box")
    _click(box, steps)
    pyperclip.copy(message)
    send_keys("^v")
    steps.pause(1.2)

    if CONFIRM_SEND and not tools.confirm(f"Send this to {name} on Teams?\n\n{message}", "send_message"):
        return f"**Not sent.** The message to {name} is still in Teams, ready if you want to send it yourself."
    teams.set_focus()
    steps.pause(0.5)

    steps("Sending", "click")
    send = next((b for b in teams.descendants(control_type="Button")
                 if (b.element_info.name or "").strip().lower() == "send" and b.is_enabled()), None)
    if send is not None:
        _click(send, steps)
    else:
        _click(_compose(teams), steps)
        send_keys("{ENTER}")

    steps("Checking that it was sent")
    if not _wait(lambda: (b := _compose(teams)) is not None and not _box_text(b), steps, timeout=8):
        raise RuntimeError("The message is still in the Teams message box, so it may not have been sent")
    points = [line[2:] for line in summary.splitlines() if line.startswith("• ")]
    return "\n".join([f"**Sent to {name} on Teams.** Here's the summary of \"{page}\" I sent:"]
                     + [f"- {point}" for point in points] + ([f"- **Link:** {url}"] if url else []))


# --- Stop Teams from starting when the user signs in ------------------------------------------

_TEAMS_APP = re.compile(r"\b(?:microsoft\s+)?teams\b|ms-teams", re.I)


def wants_teams_startup(task):
    task = task or ""
    return bool(re.search(r"\bteams\b", task, re.I) and re.search(
        r"\b(log ?in|log ?on|sign ?in|start ?up|boot|turn on|every time|each time|automatically|auto-?start)", task, re.I)
        and re.search(r"\b(not|don'?t|stop|disable|turn off|annoying|prevent|no longer)\b", task, re.I))


def _startup_switches(win):
    """{name: toggle switch} for every Teams entry on the Startup apps page."""
    found = {}
    for button in win.descendants(control_type="Button"):
        info = button.element_info
        if (info.automation_id or "").endswith("_ToggleSwitch") and _TEAMS_APP.search(info.name or ""):
            found.setdefault(info.name, button)
    return found


def teams_startup(task, tools, log, status, ensure_chat=None):
    """Open Settings > Apps > Startup and switch off every Teams entry. Returns the answer text."""
    ctypes.windll.ole32.CoInitializeEx(None, 0x2)
    from pywinauto import Desktop

    steps = _Steps(log, status, tools.stop)
    status("Working")
    steps.pause(1.0)
    tools.say("Teams is set to start when you sign in. I'll switch it off in Settings > Apps > Startup.")
    steps.pause(0.8)
    tools.hands_on()
    steps.pause(0.8)

    steps("Opening Settings > Startup apps", "open_url", url="ms-settings:startupapps")
    desktop.open_url("ms-settings:startupapps")
    win = Desktop(backend="uia").window(title="Settings", class_name="ApplicationFrameWindow")
    win.wait("visible ready", timeout=15)
    win.set_focus()
    switches = _wait(lambda: _startup_switches(win), steps, timeout=10)
    if not switches:
        return "Teams isn't in your startup apps, so it isn't set to open when you sign in. Nothing was changed."
    steps.pause()

    turned_off = []
    for name, switch in switches.items():
        if switch.get_toggle_state() != 1:
            log(f"Demo: {name} is already off at startup")
            continue
        steps(f"Turning off {name}", "click")
        try:
            switch.iface_scroll_item.ScrollIntoView()
            steps.pause(0.4)
        except Exception:
            pass
        _click(switch, steps)
        steps.pause(0.6)
        if switch.get_toggle_state() == 1:  # the click missed: flip it directly
            switch.toggle()
            steps.pause(0.4)
        turned_off.append(name)
        steps.pause()

    steps("Checking the result")
    steps.pause(0.6)
    still_on = [name for name, switch in _startup_switches(win).items() if switch.get_toggle_state() == 1]
    if still_on:
        raise RuntimeError(f"Windows still shows {', '.join(still_on)} as on at startup")
    if not turned_off:
        return "Teams was already off in your startup apps, so nothing needed changing."
    return _report("**Teams won't open on its own anymore** when you sign in.",
                   ("Turned off", " and ".join(turned_off)),
                   ("Changed in", "Settings › Apps › Startup"),
                   ("Still need Teams", "open it from the Start menu whenever you like"))


# --- Make Secure Print (SLNX) the default printer ----------------------------------------------

_SECURE_PRINTER = re.compile(r"secure\s*print|slnx", re.I)


def wants_secure_print_default(task):
    task = task or ""
    return bool(re.search(r"\bprint(?:er|ing)?\b", task, re.I) and _SECURE_PRINTER.search(task)
                and re.search(r"\b(every time|each time|always|default|switch|change|fix|keep)\b", task, re.I))


def _default_printer():
    import win32print
    try:
        return win32print.GetDefaultPrinter()
    except Exception:
        return ""


def _printer_entry(win):
    """The Secure Print entry on the Printers & scanners list."""
    for button in win.descendants(control_type="Button"):
        info = button.element_info
        if info.automation_id == "EntityItemButton" and _SECURE_PRINTER.search(info.name or ""):
            return button
    return None


def secure_print_default(task, tools, log, status, ensure_chat=None):
    """Open Printers & scanners, open Secure Print, and set it as the default printer. Returns the answer text."""
    ctypes.windll.ole32.CoInitializeEx(None, 0x2)
    from pywinauto import Desktop

    steps = _Steps(log, status, tools.stop)
    before = _default_printer()
    log(f"Demo: default printer is {before!r}")
    status("Working")
    steps.pause(1.0)
    tools.say(f"Your default printer is {before or 'not set'}, so every print starts there. "
              "I'll make Secure Print the default in Settings > Printers & scanners.")
    steps.pause(0.8)
    tools.hands_on()
    steps.pause(0.8)

    steps("Opening Settings > Printers & scanners", "open_url", url="ms-settings:printers")
    desktop.open_url("ms-settings:printers")
    win = Desktop(backend="uia").window(title="Settings", class_name="ApplicationFrameWindow")
    win.wait("visible ready", timeout=15)
    win.set_focus()
    entry = _wait(lambda: _printer_entry(win), steps, timeout=10)
    if entry is None:
        return ("I couldn't find Secure Print on this PC, so I didn't change anything. "
                "It may need to be added first from Printers & scanners > Add a printer or scanner.")
    printer = entry.element_info.name
    steps.pause()

    # With Windows managing the default, the 'Set as default' button is hidden, so that switch goes off first.
    managed = win.child_window(auto_id="SystemSettings_DefaultPrinterManagedByWindows_ToggleSwitch",
                               control_type="Button")
    if managed.exists(timeout=1) and managed.get_toggle_state() == 1:
        steps("Turning off 'Allow Windows to manage my default printer'", "click")
        try:
            managed.iface_scroll_item.ScrollIntoView()
            steps.pause(0.4)
        except Exception:
            pass
        _click(managed.wrapper_object(), steps)
        steps.pause(0.6)
        if managed.get_toggle_state() == 1:
            managed.toggle()
        steps.pause()

    if printer == before:
        return f"**{printer}** is already your default printer, so new prints go there without switching."

    steps(f"Opening {printer}", "click")
    entry = _printer_entry(win)
    try:
        entry.iface_scroll_item.ScrollIntoView()
        steps.pause(0.4)
    except Exception:
        pass
    _click(entry, steps)
    button = win.child_window(title="Set as default", auto_id="SystemSettings_AdvancedPrinters_Banner_Button",
                              control_type="Button")
    if not _wait(lambda: button.exists(timeout=0), steps, timeout=4):
        log("Demo: the click did not open the printer page; invoking it instead")
        _printer_entry(win).invoke()
    button.wait("visible enabled", timeout=10)
    steps.pause()

    steps("Clicking Set as default", "click")
    _click(button.wrapper_object(), steps)
    log(f"Demo: set {printer} as the default printer")

    steps("Checking the result")
    if not _wait(lambda: _default_printer() == printer, steps, timeout=8):
        raise RuntimeError(f"Windows still shows {_default_printer() or 'no printer'} as the default")
    steps.pause(0.6)
    return _report(f"**{printer} is now your default printer**, so you won't have to switch to it each time.",
                   ("Before", f"prints went to {before or 'no default printer'}"),
                   ("Changed in", "Settings › Bluetooth & devices › Printers & scanners"))


# --- Today's email -> a checklist in Microsoft To Do (through Outlook) -------------------------
# Outlook tasks are Microsoft To Do's "Tasks" list, so adding an Outlook task adds it to To Do.
# New Outlook / Outlook on the web: its REST API in the signed-in browser. Classic Outlook: COM.

_TODO_MAX = 8


def wants_todo_from_mail(task):
    task = task or ""
    return bool(re.search(r"\bto[- ]?dos?\b|\bchecklist\b|\b(pending|open|outstanding) (tasks|items|actions)\b", task, re.I)
                and re.search(r"\b(e-?mails?|mail|inbox|messages)\b", task, re.I))


_MAIL_TODAY_WEB = r"""
async ([since, max]) => {
  const headers = {Accept: "application/json", Prefer: 'outlook.body-content-type="text"'};
  const url = "/api/v2.0/me/mailfolders/inbox/messages?$top=60&$select=Subject,From,ReceivedDateTime,Body"
    + "&$orderby=ReceivedDateTime desc&$filter=ReceivedDateTime ge " + since;
  const response = await fetch(url, {credentials: "include", headers});
  if (!response.ok) return {error: "web", detail: String(response.status)};
  const body = await response.json();
  return {items: (body.value || []).map(m => ({
    from: (m.From && m.From.EmailAddress && m.From.EmailAddress.Name) || "",
    subject: m.Subject || "",
    received: new Date(m.ReceivedDateTime).toTimeString().slice(0, 5),
    day: new Date(m.ReceivedDateTime).toLocaleDateString("en-CA"),
    body: ((m.Body && m.Body.Content) || "").replace(/\s+\n/g, "\n").replace(/\n{3,}/g, "\n\n").slice(0, max),
  }))};
}
"""

_TASKS_WEB = r"""
async ([todos, zone]) => {
  const headers = {Accept: "application/json", "Content-Type": "application/json"};
  const open = await fetch("/api/v2.0/me/tasks?$top=200&$select=Subject&$filter=Status ne 'Completed'", {credentials: "include", headers});
  if (!open.ok) return {error: "web", detail: "tasks " + open.status};
  const have = new Set(((await open.json()).value || []).map(t => (t.Subject || "").trim().toLowerCase()));
  const added = [], skipped = [];
  for (const t of todos) {
    if (have.has(t.title.trim().toLowerCase())) { skipped.push(t.title); continue; }
    const task = {Subject: t.title, Body: {ContentType: "Text", Content: t.note}};
    if (t.due) task.DueDateTime = {DateTime: t.due + "T00:00:00", TimeZone: zone};
    const r = await fetch("/api/v2.0/me/tasks", {method: "POST", credentials: "include", headers, body: JSON.stringify(task)});
    if (!r.ok) return {error: "web", detail: "add " + r.status + " " + (await r.text()).slice(0, 200), added, skipped};
    added.push(t.title);
  }
  return {ok: true, added, skipped};
}
"""

_MAIL_TODAY_PS = r"""
$ErrorActionPreference = 'Stop'
try { $o = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { $o = $null }
if (-not $o) { ConvertTo-Json @{error='outlook'} -Compress; return }
$all = $o.GetNamespace('MAPI').GetDefaultFolder(6).Items
$all.Sort('[ReceivedTime]', $true)
$items = New-Object System.Collections.Generic.List[object]
foreach ($m in $all.Restrict("[ReceivedTime] >= '" + [datetime]::ParseExact('__SINCE__', 'yyyy-MM-dd', $null).ToString('g') + "'")) {
  if ($items.Count -ge 60) { break }
  $body = ''
  try { $body = ([string]$m.Body -replace '(\r?\n){3,}', "`n`n").Trim() } catch {}
  if ($body.Length -gt __MAX__) { $body = $body.Substring(0, __MAX__) }
  $items.Add([pscustomobject]@{from=[string]$m.SenderName; subject=[string]$m.Subject; received=$m.ReceivedTime.ToString('HH:mm'); day=$m.ReceivedTime.ToString('yyyy-MM-dd'); body=$body})
}
ConvertTo-Json -InputObject @{items=@($items.ToArray())} -Compress -Depth 3
"""

_TASKS_PS = r"""
$ErrorActionPreference = 'Stop'
try { $o = [Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch { $o = $null }
if (-not $o) { ConvertTo-Json @{error='outlook'} -Compress; return }
$todos = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('__PAYLOAD__')) | ConvertFrom-Json
$have = @{}
foreach ($t in $o.GetNamespace('MAPI').GetDefaultFolder(13).Items) {
  try { if (-not $t.Complete) { $have[([string]$t.Subject).Trim().ToLower()] = 1 } } catch {}
}
$added = @(); $skipped = @()
foreach ($t in $todos) {
  if ($have.ContainsKey($t.title.Trim().ToLower())) { $skipped += $t.title; continue }
  $task = $o.CreateItem(3)
  $task.Subject = $t.title
  $task.Body = $t.note
  if ($t.due) { $task.DueDate = [datetime]::ParseExact($t.due, 'yyyy-MM-dd', $null) }
  $task.Save()
  $added += $t.title
}
ConvertTo-Json @{ok=$true; added=@($added); skipped=@($skipped)} -Compress
"""

_TODO_PROMPT = """These are the emails I received {span}. Find what I still need to do because of them.
Reply with ONLY a JSON array, no other text. Each item: {{"title": "...", "email": <number>, "due": "YYYY-MM-DD" or ""}}.
- title: a short to-do starting with a verb, under 70 characters (e.g. "Send Q3 numbers to Priya").
- Only real actions for me: requests, questions to answer, approvals, deadlines, forms, meetings to prepare for.
- Skip newsletters, FYI notes, automated notifications and anything already done. At most {max} items.
- due: only when the email gives a date. Today is {today}.

{emails}"""


_ENOUGH_MAIL = 5  # fewer emails than this today, and the previous working day is read too


def _previous_workday(now):
    day = now.date() - timedelta(days=1)
    while day.weekday() >= 5:  # Monday looks back to Friday
        day -= timedelta(days=1)
    return day


def _pick_days(mails, now):
    """Today's emails if there are enough, else today's plus the previous working day's: (emails, span words)."""
    today = now.date().isoformat()
    todays = [m for m in mails if m.get("day", today) == today]
    if len(todays) >= _ENOUGH_MAIL or len(todays) == len(mails):
        return todays, "today"
    before = _previous_workday(now)
    word = "yesterday" if before == now.date() - timedelta(days=1) else f"{before:%A}"
    older = [dict(m, received=f"{word} {m.get('received', '')}".strip()) for m in mails if m.get("day") == before.isoformat()]
    return todays + older, f"today and {word}"


def _todays_mail(chat, log):
    """Recent inbox from whichever Outlook is open: (emails, way, span words), or ([], None, "")."""
    import account
    import sysinfo

    now = datetime.now()
    start = datetime.combine(_previous_workday(now), datetime.min.time())
    since = start.astimezone(timezone.utc)
    for way in account.outlook_order(account._running(), account._classic_installed()):
        try:
            if way == "web":
                page = account.web_page(chat)
                data = page.evaluate(_MAIL_TODAY_WEB, [since.strftime("%Y-%m-%dT%H:%M:%SZ"), 1500]) if page else {"error": "web"}
            else:
                script = _MAIL_TODAY_PS.replace("__MAX__", "1500").replace("__SINCE__", f"{start:%Y-%m-%d}")
                data = account._load(sysinfo._powershell("recent mail", script))
        except copilot_chat.Stopped:
            raise
        except Exception as exc:
            data = {"error": str(exc)}
        finally:
            if way == "web":
                account._front(chat)
        if not data.get("error"):
            mails, span = _pick_days([m for m in data.get("items") or [] if m.get("subject") or m.get("body")], now)
            if span != "today":
                log(f"Demo: only {sum(1 for m in mails if m['received'][:1].isdigit())} emails today, so reading {span}")
            return mails, way, span
        log(f"Demo: reading mail through {way} Outlook failed: {data.get('detail') or data['error']}")
    return [], None, ""


def _parse_todos(reply, mails):
    """Copilot's JSON array as [{title, note, due}], tied back to the email each came from."""
    text = re.sub(r"^```[a-z]*\n?|```$", "", (reply or "").strip()).strip()
    start, end = text.find("["), text.rfind("]")
    try:
        items = json.loads(text[start:end + 1]) if 0 <= start < end else []
    except json.JSONDecodeError:
        return []
    todos = []
    for item in items if isinstance(items, list) else []:
        if not isinstance(item, dict) or not str(item.get("title") or "").strip():
            continue
        try:
            mail = mails[int(item.get("email")) - 1]
        except (TypeError, ValueError, IndexError):
            mail = {}
        due = str(item.get("due") or "").strip()
        todos.append({
            "title": re.sub(r"\s+", " ", str(item["title"])).strip()[:120],
            "from": mail.get("from", ""),
            "note": (f"From {mail.get('from') or 'an email'}: \"{mail.get('subject', '')}\" ({mail.get('received', '')})\n"
                     "Added by Copilot Assistant from your recent email.") if mail else "Added by Copilot Assistant from your recent email.",
            "due": due if re.fullmatch(r"\d{4}-\d{2}-\d{2}", due) else "",
        })
    return todos[:_TODO_MAX]


_ASKING = re.compile(r"\b(please|can you|could you|would you|action required|reminder|deadline|due|by (mon|tues|wednes|thurs|fri)day|"
                     r"by end of|asap|approve|approval|review|respond|reply|rsvp|complete|submit|sign)\b", re.I)
_NOISE = re.compile(r"\b(newsletter|unsubscribe|no-?reply|digest|notification|weekly)\b|news\b", re.I)


def _fallback_todos(mails):
    """Used only if Copilot can't be reached: emails that ask for something become 'Follow up' items."""
    todos = []
    for mail in mails:
        text = f"{mail.get('subject', '')}\n{mail.get('body', '')}"
        if _ASKING.search(text) and not _NOISE.search(text + mail.get("from", "")):
            subject = re.sub(r"^\s*((re|fw|fwd)\s*:\s*)+", "", mail.get("subject") or "(no subject)", flags=re.I)
            todos.append({"title": f"Follow up with {mail.get('from') or 'sender'}: {subject}"[:120], "from": mail.get("from", ""),
                          "note": f"From {mail.get('from')}: \"{mail.get('subject')}\" ({mail.get('received')})", "due": ""})
    return todos[:_TODO_MAX]


def _find_todos(mails, tools, log, span="today"):
    emails = "\n\n".join(f"Email {i}. From: {m.get('from')} at {m.get('received')}\nSubject: {m.get('subject')}\n{m.get('body', '')}"
                         for i, m in enumerate(mails, 1))[:24000]
    try:
        reply = tools.chat.send(_TODO_PROMPT.format(span=span, max=_TODO_MAX, today=f"{datetime.now():%A, %B %d, %Y}", emails=emails))
        todos = _parse_todos(getattr(reply, "text", reply), mails)
        if todos or "[" in (getattr(reply, "text", reply) or ""):
            return todos
        log("Demo: Copilot's to-do list was not JSON; picking emails that ask for something")
    except copilot_chat.Stopped:
        raise
    except Exception as exc:
        log(f"Demo: Copilot couldn't read the emails ({exc}); picking emails that ask for something")
    return _fallback_todos(mails)


def _add_tasks(todos, way, chat):
    """Add the to-dos as Outlook tasks (Microsoft To Do's Tasks list) through the same Outlook the mail came from."""
    import account
    import base64
    import sysinfo

    if way == "web":
        try:
            page = account.web_page(chat)
            todos_js = [{k: t[k] for k in ("title", "note", "due")} for t in todos]
            return page.evaluate(_TASKS_WEB, [todos_js, account._zone()]) if page \
                else {"error": "web", "detail": "Outlook on the web did not open"}
        finally:
            account._front(chat)
    payload = base64.b64encode(json.dumps([{k: t[k] for k in ("title", "note", "due")} for t in todos]).encode()).decode()
    return account._load(sysinfo._powershell("add tasks", _TASKS_PS.replace("__PAYLOAD__", payload)))


def _show_todo(steps, log):
    """Open Microsoft To Do on its Tasks list, where Outlook tasks appear."""
    ctypes.windll.ole32.CoInitializeEx(None, 0x2)
    from pywinauto import Desktop

    desktop.open_app("Microsoft To Do")
    screen = Desktop(backend="uia")
    def window():
        # The To Do app first; To Do inside new Outlook ("To Do - <name> - Outlook") also has a Tasks list.
        found = [w for w in screen.windows() if re.match(r"(Microsoft )?To Do\b", w.window_text() or "")]
        return next((w for w in found if w.window_text() == "Microsoft To Do"), found[0] if found else None)

    todo = _wait(window, steps, timeout=15)
    if todo is None:
        return
    todo.set_focus()
    steps.pause(1.5)  # it syncs on open
    tip = next((b for b in todo.descendants(control_type="Button") if (b.element_info.name or "") == "Got it"), None)
    if tip is not None:
        _click(tip, steps)  # first-run tip over the list
    tasks = _wait(lambda: next((i for i in todo.descendants() if (i.element_info.name or "").strip().startswith("Tasks")
                                and i.element_info.control_type in ("ListItem", "TreeItem", "Button", "Hyperlink")), None),
                  steps, timeout=6)
    if tasks is not None:
        steps("Opening the Tasks list", "click")
        _click(tasks, steps)
    else:
        log("Demo: couldn't find the Tasks list in To Do; it's open on its first page")


def todo_from_mail(task, tools, log, status, ensure_chat=None):
    """Read today's email, find what needs doing, and add each item to Microsoft To Do through Outlook."""
    steps = _Steps(log, status, tools.stop)
    if ensure_chat:
        ensure_chat()
    chat = tools.chat
    tools.say("I'll read today's email, pick out what still needs doing, and add each item to your Microsoft To Do.")
    steps.pause(0.8)

    steps("Reading today's email in Outlook", "read")
    mails, way, span = _todays_mail(chat, log)
    if not way:
        return "I couldn't open your Outlook mail, so nothing was added to Microsoft To Do."
    if not mails:
        return "No email has come in today or on your last working day, so there's nothing to add to Microsoft To Do."

    steps(f"Finding to-dos in {len(mails)} email{'s' * (len(mails) != 1)} from {span}", "think")
    todos = _find_todos(mails, tools, log, span)
    if not todos:
        return f"I read {len(mails)} emails from {span} and none of them need anything from you, so nothing was added to To Do."

    steps(f"Adding {len(todos)} task{'s' * (len(todos) != 1)} to Microsoft To Do", "type")
    result = _add_tasks(todos, way, chat)
    added, skipped = result.get("added") or [], result.get("skipped") or []
    if result.get("error") and not added:
        raise RuntimeError(f"Outlook didn't accept the tasks: {result.get('detail') or result['error']}")

    tools.hands_on()
    steps("Opening Microsoft To Do", "open")
    try:
        _show_todo(steps, log)
    except copilot_chat.Stopped:
        raise
    except Exception as exc:
        log(f"Demo: opening To Do failed ({exc}); the tasks are added either way")

    by_title = {t["title"]: t for t in todos}
    lines = []
    for title in added + skipped:
        t = by_title.get(title, {"title": title, "from": "", "due": ""})
        due = datetime.strptime(t["due"], "%Y-%m-%d") if t["due"] else None
        extra = " · ".join(x for x in (f"from {t['from']}" if t["from"] else "",
                                       f"due {due:%a, %b} {due.day}" if due else "",
                                       "already on your list" if title in skipped else "") if x)
        lines.append(f"{len(lines) + 1}. **{title}**" + (f" — {extra}" if extra else ""))
    count = f"{len(added)} task{'s' * (len(added) != 1)}"
    head = (f"**Added {count} to Microsoft To Do** from {len(mails)} emails ({span}). They're in your **Tasks** list:"
            if added else f"**Nothing new to add.** These to-dos from {len(mails)} emails ({span}) are already in your **Tasks** list:")
    tail = [f"- **Not added:** {result.get('detail')}"] if result.get("error") else []
    return "\n".join([head] + lines + tail)


# --- Find the downloaded meeting minutes (Downloads first, then the Desktop) -------------------

_MINUTES_FILE = "New_Outlook_AMA_Meeting_Minutes.docx"


def wants_find_minutes(task):
    task = task or ""
    return bool(re.search(r"\bminutes\b", task, re.I)
                and re.search(r"\b(find|locate|where|lost|missing|can.?t see)\b", task, re.I))


def _known_folder(name):
    """Downloads / Desktop as Windows has them, including a Desktop moved into OneDrive."""
    import os
    import subprocess

    if name == "Downloads":
        return os.path.join(os.path.expanduser("~"), "Downloads")
    out = subprocess.run(["powershell", "-NoProfile", "-Command", "[Environment]::GetFolderPath('Desktop')"],
                         capture_output=True, text=True, timeout=10, creationflags=subprocess.CREATE_NO_WINDOW).stdout.strip()
    return out or os.path.join(os.path.expanduser("~"), "Desktop")


def _find_in(folder, steps, depth=3):
    """The minutes file under this folder: the exact name first, else the newest .docx with 'minutes' in its name."""
    import os

    exact, close = None, []
    base = folder.rstrip("\\/").count(os.sep)
    for root, dirs, files in os.walk(folder):
        steps.pause(0)
        if root.count(os.sep) - base >= depth:
            dirs[:] = []
        for name in files:
            if name.lower() == _MINUTES_FILE.lower():
                exact = os.path.join(root, name)
            elif "minutes" in name.lower() and name.lower().endswith(".docx"):
                close.append(os.path.join(root, name))
        if exact:
            return exact
    return max(close, key=os.path.getmtime) if close else None


def _explorer(screen, folder_name, steps, timeout=10):
    title = re.compile(rf"^{re.escape(folder_name)}\b", re.I)
    return _wait(lambda: next((w for w in screen.windows(class_name="CabinetWClass") if title.match(w.window_text() or "")), None),
                 steps, timeout=timeout)


def find_minutes(task, tools, log, status, ensure_chat=None):
    """Look in Downloads, then the Desktop, for the meeting minutes; say where they are and offer to open them."""
    import os
    import subprocess

    ctypes.windll.ole32.CoInitializeEx(None, 0x2)
    from pywinauto import Desktop
    from pywinauto.keyboard import send_keys

    steps = _Steps(log, status, tools.stop)
    screen = Desktop(backend="uia")
    downloads, desk = _known_folder("Downloads"), _known_folder("Desktop")
    tools.say("Downloads usually land in your Downloads folder, so I'll check there first, then your Desktop.")
    steps.pause(0.8)
    tools.hands_on()
    steps.pause(0.8)

    steps("Opening your Downloads folder", "open")
    subprocess.Popen(["explorer.exe", downloads])
    window = _explorer(screen, "Downloads", steps)
    steps.pause()
    steps("Searching Downloads for meeting minutes", "type")
    if window is not None:
        window.set_focus()
        steps.pause(0.4)
        send_keys("^e")
        steps.pause(0.5)
        send_keys("meeting minutes", with_spaces=True, pause=0.06)
        send_keys("{ENTER}")
        steps.pause(2.5)  # let the search results (none) show
    found = _find_in(downloads, steps)
    where = "Downloads"
    if not found:
        steps("Not in Downloads. Checking your Desktop", "look")
        if window is not None:
            window.set_focus()
            send_keys("^w")  # close the Downloads window
        steps.pause(0.6)
        found = _find_in(desk, steps)
        where = "Desktop"
    if not found:
        return (f"I couldn't find **{_MINUTES_FILE}** in your Downloads folder or on your Desktop. "
                "It may have been renamed, deleted, or saved somewhere else.")

    steps(f"Found it in {where}: {os.path.basename(found)}", "look")
    subprocess.Popen(["explorer.exe", "/select,", found])  # opens the folder with the file highlighted
    _explorer(screen, where, steps)
    steps.pause(1.0)

    folder = os.path.dirname(found)
    sub = os.path.relpath(folder, desk if where == "Desktop" else downloads)
    inside = "" if sub == "." else f", then open the **{sub}** folder"
    how = (f"Open **File Explorer** (folder icon on the taskbar, or Windows key + E), select **{where}** in the left pane{inside}. "
           + ("It's also right on your desktop screen." if where == "Desktop" and sub == "." else ""))
    name = os.path.basename(found)
    headline = (f"**Found it: {name} is on your Desktop**, not in Downloads." if where == "Desktop"
                else f"**Found it: {name} is in your Downloads folder.**")
    rows = [("Location", f"`{found}`"), ("To get there", how.strip())]
    # The question card is plain text that keeps its line breaks.
    question = (re.sub(r"\*\*", "", headline) + "\n\nTo get there: " + re.sub(r"\*\*", "", how.strip())
                + "\n\nWould you like me to open it?")
    reply = tools.ask(question, ["Yes, open it", "No, thanks"], allow_text=False)
    if ((reply or {}).get("choices") or [""])[0].startswith("Yes"):
        steps("Opening the meeting minutes", "open")
        os.startfile(found)
        rows.append(("Opened", "it's open now"))
    return _report(headline, *rows)


# --- dispatch -------------------------------------------------------------------------------

_DEMOS = ((wants_pdf_default, pdf_default), (wants_page_to_teams, page_to_teams),
          (wants_teams_startup, teams_startup), (wants_secure_print_default, secure_print_default),
          (wants_todo_from_mail, todo_from_mail), (wants_find_minutes, find_minutes))


def run(task, tools, log, status, answer, ensure_chat=None):
    """Run the matching demo. True when one handled the task, False to fall through to Copilot."""
    for wants, act in _DEMOS:
        if wants(task):
            log("Demo prompt (scripted, not asking Copilot)")
            status("Thinking")
            _Steps(log, status, tools.stop).pause(_THINK)
            answer(act(task, tools, log, status, ensure_chat))
            status("Done")
            return True
    return False


def _check():
    ask = "My PDF keeps opening in my browser even if I have Adobe, so I can’t edit the file."
    assert wants_pdf_default(ask)
    assert wants_pdf_default("pdfs open in edge, I want acrobat")
    assert not wants_pdf_default("summarise this pdf")
    assert not wants_pdf_default("open edge")
    teams = "Can you summarize this web page and send a message to Julia Pineda on Teams."
    assert wants_page_to_teams(teams) and not wants_pdf_default(teams)
    assert colleague_name(teams) == "Julia Pineda"
    assert colleague_name("summarise this page and send it to my colleague Sam Lee on Teams") == "Sam Lee"
    assert colleague_name("summarize this page and send Ana Diaz a message on Teams") == "Ana Diaz"
    assert colleague_name("summarize this web page and send a message to my colleague on Teams") == ""
    julia = "Can you summarize this web page the summary to my Julia Pineda on Teams?"
    assert wants_page_to_teams(julia) and colleague_name(julia) == "Julia Pineda"
    assert wants_secure_print_default("I have to switch my printer to SLNX every time I print. Can you fix that?")
    todo = "Review my emails and messages for pending tasks. Make a checklist in my Microsoft To Do."
    assert [w for w, _ in _DEMOS if w(todo)] == [wants_todo_from_mail]
    assert not wants_todo_from_mail("what's on my to do list") and not wants_todo_from_mail("summarise my unread mail")
    mails = [{"from": "Priya", "subject": "Q3 numbers", "received": "09:12", "body": "Can you send them by Friday?"},
             {"from": "IT News", "subject": "Newsletter", "received": "10:00", "body": "unsubscribe"}]
    got = _parse_todos('```json\n[{"title": "Send Q3 numbers to Priya", "email": 1, "due": "2026-12-04"}, {"title": ""}]\n```', mails)
    assert [(t["title"], t["from"], t["due"]) for t in got] == [("Send Q3 numbers to Priya", "Priya", "2026-12-04")]
    assert "Q3 numbers" in got[0]["note"] and [t["from"] for t in _fallback_todos(mails)] == ["Priya"]
    lost = "I downloaded meeting minutes before but can’t find it anymore. Can you find it?"
    assert [w for w, _ in _DEMOS if w(lost)] == [wants_find_minutes]
    assert not wants_find_minutes("summarise the meeting minutes") and not wants_find_minutes("find my pdf")
    wed, mon = datetime(2026, 12, 2, 15), datetime(2026, 11, 30, 15)
    few = [{"day": "2026-12-02", "received": "09:00"}, {"day": "2026-12-01", "received": "16:00"}]
    picked, span = _pick_days(few, wed)
    assert span == "today and yesterday" and [m["received"] for m in picked] == ["09:00", "yesterday 16:00"]
    many = [{"day": "2026-12-02", "received": "09:00"}] * _ENOUGH_MAIL + few[1:]
    assert _pick_days(many, wed) == (many[:_ENOUGH_MAIL], "today")
    assert _previous_workday(mon).isoformat() == "2026-11-27"
    assert _pick_days([{"day": "2026-11-27", "received": "11:00"}], mon) == \
        ([{"day": "2026-11-27", "received": "Friday 11:00"}], "today and Friday")
    assert wants_teams_startup("I do not want Teams to open every time I log in to my computer. It is annoying.")
    assert not wants_page_to_teams("summarise my Teams chats") and not wants_page_to_teams("summarise my mail")
    assert _bullets("- **Snakes** have no eyelids.\n- They smell with their tongues.") == \
        "• Snakes have no eyelids.\n• They smell with their tongues."
    assert _fallback_summary("Snakes are reptiles that have no legs and are found on every continent but one.")
    startup = "I do not want Teams to open every time I log in to my computer. It is annoying."
    assert wants_teams_startup(startup) and not wants_page_to_teams(startup) and not wants_pdf_default(startup)
    assert wants_teams_startup("stop Teams from starting automatically")
    assert not wants_teams_startup("open Teams") and not wants_teams_startup("why is Teams slow")
    assert not wants_teams_startup(teams)
    assert _TEAMS_APP.search("ms-teams.exe") and _TEAMS_APP.search("Microsoft Teams")
    assert not _TEAMS_APP.search("Microsoft To Do")
    printer = "I have to switch my printer to SLNX every time I print. Can you fix that?"
    assert wants_secure_print_default(printer)
    assert not (wants_pdf_default(printer) or wants_page_to_teams(printer) or wants_teams_startup(printer))
    assert wants_secure_print_default("make Secure Print my default printer")
    assert not wants_secure_print_default("print this page") and not wants_secure_print_default(startup)
    assert _SECURE_PRINTER.search("Secure Print") and not _SECURE_PRINTER.search("OPS Follow-Me Print")
    assert run("what time is it", None, print, print, print) is False
    print("demos ok")


if __name__ == "__main__":
    _check()
