"""One Copilot session for the app's lifetime. Each reply is a batch of up to 10 actions; up to 40 rounds per task."""

import concurrent.futures
import json
import queue
import re
import threading
import time
import urllib.parse

import pyautogui

import account
import commute
import ado
import meetings
import copilot_chat
import demos
import desktop
import ewrs
import files
import insideops
import protocol
import safety
import sysinfo

MAX_ROUNDS = 40
_SETTLE = 0.35


class Skipped(Exception):
    """The user pressed Skip. The task ends; nothing is sent back to Copilot."""


# Queued by New chat. Not a task.
RESET = object()

_CANT = ("I can't do that from here. I can use this PC, check your work account "
         "(calendar, mail, tasks, files), or answer a question.")
# A whole-message shrug, or a promise to act. A finished sentence is shown as-is.
_PLAN = re.compile(
    r"^(?:sure|ok|okay|got it|on it|absolutely|of course)[.!]?\s*$"
    r"|(?:\bi'?ll\b|\blet me\b|\bi(?:'| a)?m going to\b)",
    re.I,
)


# Only the opening of a reply: "I can't access…". An explanation that mentions "cannot" later is fine.
_REFUSE = re.compile(
    r"^\W*(?:sorry[,.]?\s*)?i(?:\s+|'| a)?(?:m |am )?(?:can[’']?t|cannot|unable|not able|don[’']?t have (?:access|the ability)|"
    r"do not have (?:access|the ability))",
    re.I,
)
# A mailbox denial buried mid-paragraph. The opening check above misses "I couldn't locate… I don't have access to your mailbox".
_MAIL_DENIAL = re.compile(
    r"(?:don[’']?t|do not|can[’']?t|cannot|couldn[’']?t|unable to|not able to)\s+"
    r"(?:have\s+)?(?:access|the ability|read|search|check|see|open)\b.{0,60}\b"
    r"(?:mailbox|inbox|e-?mails?|mail|teams messages)",
    re.I | re.S,
)
# "shared with me" and "check the mails" need the inbox on the first prompt. A bare mention of "email" does not.
_MAIL_TASK = re.compile(
    r"\bshared with me\b"
    r"|\bin (?:my |the )?(?:e-?mail|inbox|mailbox)\b"
    r"|\b(?:check|read|search|open) (?:my |the )?(?:e-?mails?|mails?|inbox|messages)\b",
    re.I,
)
_NOT_QUERY = {
    "me", "my", "the", "a", "an", "him", "her", "them", "someone", "somebody", "it", "this", "that",
    "link", "links", "document", "documents", "file", "files", "email", "emails", "mail", "message",
    "messages", "recording", "recordings", "deck", "item", "items", "one", "doc", "url", "devops", "pbi", "pbis",
}
_VPN = re.compile(r"\b(vpn|global ?protect|gp|tunnel)\b", re.I)
# A problem word, so "email Julia in Outlook" does not run an Outlook health check but "Outlook won't sync" does.
_TROUBLE = re.compile(r"(n't|\bnot\b|\bno\b|\bfail|\berror|\bbroken|\bstuck|\bslow|\bissue|\bproblem|\bfix|\btroubleshoot|"
                      r"\bcrash|\bfreez|\bfrozen|\bhang|\bkeeps|\blag|\bblack|\bblank|\bcan ?not|\bwhy\b|\bhelp\b|\bcheck\b)", re.I)
# ponytail: keyword routing; a task that names two areas gets both checks, more than two gets the first two.
_PREFETCH = [
    (re.compile(r"\b(wi-?fi|internet|network|ethernet|dns|offline|connection|router)\b", re.I), "network"),
    (re.compile(r"\bteams\b", re.I), "teams"),
    (re.compile(r"\b(outlook|outbox|inbox|mailbox|e-?mails? (are|is|not))\b", re.I), "outlook"),
    (re.compile(r"\b(onedrive|sharepoint|office|word|excel|powerpoint|activation|activate)\b", re.I), "office"),
    (re.compile(r"\b(sound|audio|mic|microphone|speakers?|headset|headphones?|bluetooth|earbuds?)\b", re.I), "audio"),
    (re.compile(r"\b(monitors?|displays?|dock(ing)?|second screen|external screen|projector|resolution|scaling|flicker\w*)\b", re.I), "displays"),
    (re.compile(r"\bprint(er|ers|ing)?\b", re.I), "printers"),
    (re.compile(r"\b(slow|lag\w*|freez\w*|hang\w*|cpu|memory|ram|disk|storage|space)\b", re.I), "processes"),
    (re.compile(r"\b(disk|storage|space|full)\b", re.I), "disks"),
    (re.compile(r"(\b(mapped|network) (drive|folder)s?\b|\bshared? (drive|folder)s?\b|\\\\\w)", re.I), "drives"),
    (re.compile(r"\b(password|bitlocker|certificate|entrust|intune|complian\w*|sign(ed)? ?in|log ?in|clock|time zone)\b", re.I), "security"),
]


def _prefetch_topics(task):
    """Health checks worth running before the first Copilot round."""
    topics = ["vpn"] if _VPN.search(task) else []
    if _TROUBLE.search(task):
        topics += [topic for pattern, topic in _PREFETCH if pattern.search(task) and topic not in topics]
    return topics[:2]

# A done that claims a change. Screen work alone does not prove it, so it gets one look first.
_CLAIM = re.compile(r"\b(sent|emailed|messaged|posted|replied|created|saved|booked|submitted|scheduled|added|"
                    r"updated|filled|shared|forwarded)\b", re.I)
_CHECK = ("Before done, check this screenshot: is the task really finished (sent, not a draft; saved; booked; "
          "the text actually there)? If not, finish it now, preferably with a background skill such as account "
          "send_mail or run. Report only what you can see or what a result confirmed.")
# Actions whose own result proves the change happened.
_PROOF = {"run", "write_file", "ado", "ewrs"}


def _unproven(summary, ran):
    """True when done claims a change that only screen actions could have made."""
    screen = any(a["action"] in protocol.VISIBLE for a in ran)
    proven = any(a["action"] in _PROOF or (a["action"] == "account" and a.get("op") in ("send_mail", "event"))
                 for a in ran)
    return screen and not proven and bool(_CLAIM.search(summary or ""))


_NUDGE = ("You refused without trying a tool. account reads calendar, mail, people, tasks, OneDrive files, and Teams "
          "meeting recordings and transcripts (op recordings, query = meeting name or person). The screen (look, then "
          "mouse and keyboard) can use any app on this PC. Try the right one now. Only if none can do it, reply with "
          "done and one polite sentence.")
_MAIL_READY = ("The mailbox was read for you. The messages are in this report. "
               "Reply with done and the answer from that result, including the links. "
               "Do not say you lack access to mail or Teams.")


class Memory:
    """This chat's recent turns, plus the last account read so a short follow-up stays local."""

    def __init__(self):
        self.turns = []
        self.last_account = None

    def add(self, role, text):
        text = " ".join(str(text or "").split())
        if not text:
            return
        if len(text) > 500:
            text = text[:500] + "..."
        self.turns.append((role, text))
        del self.turns[:-8]  # ponytail: last 4 exchanges, 500 chars each. Older Copilot turns stay in the browser thread.

    def block(self):
        if not self.turns:
            return ""
        lines = ["User: " + text if role == "user" else "Co-opilot: " + text for role, text in self.turns]
        return "Conversation so far (the new message may refer to this):\n" + "\n".join(lines) + "\n"

    def remember(self, action):
        if not action:
            return
        slim = {key: action[key] for key in ("op", "when", "query", "focus") if action.get(key)}
        # A follow-up may repeat the last read, never a send or a new event.
        if slim.get("op") and slim["op"] not in ("send_mail", "event"):
            self.last_account = slim

    def clear(self):
        self.turns.clear()
        self.last_account = None
        meetings.clear()


def user_reply(text):
    """Prose worth showing, or None when it is empty, a status line, JSON, or a plan to act."""
    raw = text or ""
    if "```" in raw or raw.lstrip()[:1] in "{[":
        return None
    clean = " ".join(raw.split())
    if len(clean) < 16 or account.status_only(clean) or _PLAN.search(clean):
        return None
    return clean[:1200]


class Tools:
    """What skills need besides the action itself: the chat's browser, and ways to talk to the user."""

    def __init__(self, chat, log, stop, say, ask, hands_on=None):
        self.chat, self.log, self.stop = chat, log, stop
        self.say = say or (lambda text: log("Note: " + text))
        self._ask = ask
        self.hands_on = hands_on or (lambda: None)
        self.ado = ado.Ado(chat)
        self.allowed = set()
        self.retried = False
        self.nudged = False
        self.checked = False
        self.prefetched_mail = None
        self.open_links = []
        self.memory = Memory()

    def ask(self, question, options=(), multi=False, allow_text=True):
        """Show a question card and wait. Skip ends the task instead of telling Copilot."""
        if self._ask is None:
            return None
        reply = queue.Queue()
        self._ask({"question": question, "options": list(options), "multi": multi, "allow_text": allow_text}, reply)
        while True:
            if self.stop.is_set():
                raise copilot_chat.Stopped()
            try:
                got = reply.get(timeout=0.2)
            except queue.Empty:
                self.chat.idle(0.2)
                continue
            if got is None:
                raise Skipped()
            return got

    def confirm(self, question, category=None):
        """Yes/No card. With a category, "Yes, for the rest of this task" skips later asks of the same kind."""
        if category and category in self.allowed:
            return True
        options = ["Yes, go ahead"] + (["Yes, for the rest of this task"] if category else []) + ["No, cancel"]
        answer = self.ask(question, options, allow_text=False)
        picked = (answer or {}).get("choices") or []
        if picked == ["Yes, for the rest of this task"]:
            self.allowed.add(category)
        return bool(picked) and picked[0].startswith("Yes")


def session(tasks, log, status, stop, on_ready, on_idle, mirror=None, mirror_wanted=None, answer=None,
            say=None, ask=None, hands_on=None, on_end=None, on_files=None, reveal=None, web_ask=None, stream=None):
    """Prepare the Copilot browser at start. If that fails, open it on the first question that needs it."""
    facts = {}
    threading.Thread(target=lambda: facts.setdefault("system", sysinfo.collect("system")), daemon=True).start()
    chat = copilot_chat.CopilotChat(status, log, stop, mirror, mirror_wanted)
    tools = Tools(chat, log, stop, say, ask, hands_on)
    tools.reveal = reveal or (lambda: None)
    opened = False

    def ensure_chat():
        """Open the Copilot browser if startup prep did not already do it."""
        nonlocal opened
        if opened:
            return
        status("Preparing chat")
        chat.open()
        opened = True

    try:
        # ponytail: one chat for every task; the instruction goes in once. New chat clears memory
        # and opens a fresh browser thread, which sends the instruction again.
        instructed = False
        try:
            ensure_chat()
            _prime(chat, facts, stop, log, status)
            instructed = True
        except copilot_chat.Stopped:
            raise
        except Exception as exc:
            log(f"Chat prep failed, will retry on first prompt: {exc}")
        status("Ready")
        on_ready()
        while True:
            if web_ask is not None:
                try:
                    box = web_ask.get_nowait()
                except queue.Empty:
                    box = None
                if box is not None:
                    try:
                        ensure_chat()
                        box.put(account.web_glance(chat))
                    except Exception:
                        box.put({})
                    status("Ready")
                    continue
            try:
                task = tasks.get(timeout=0.2)
            except queue.Empty:
                chat.idle(1.0)
                continue
            if task is None:
                return
            if task is RESET:
                tools.memory.clear()
                instructed = False
                if not opened:
                    status("Ready")
                    continue
                try:
                    status("New chat")
                    chat._new_chat()
                    chat._go_temporary()
                    chat._select_model()
                    _prime(chat, facts, stop, log, status)
                    instructed = True
                except copilot_chat.Stopped:
                    stop.clear()
                except Exception as exc:
                    log(f"New chat: {exc}")
                status("Ready")
                continue
            task, attached = task if isinstance(task, tuple) else (task, [])
            stop.clear()
            files.touched.clear()
            tools.allowed.clear()
            tools.retried = tools.nudged = tools.checked = False
            started = time.time()
            outcome = {"answer": "Not finished"}

            def answered(text):
                outcome["answer"] = text
                (answer or log)(text)

            try:
                if not attached and _local_open(task, log, status, answered):
                    pass
                elif _drive(task, chat, log, status, stop, instructed, facts, answered, tools, attached, ensure_chat, stream) is not False:
                    instructed = True
            except Skipped:
                log("Skipped")
                status("Done")
                outcome["answer"] = "Skipped"
                if on_end:
                    on_end()
            except copilot_chat.Stopped:
                log("Stopped")
                status("Stopped")
                outcome["answer"] = "Stopped by the user"
            except pyautogui.FailSafeException:
                log("Stopped: mouse is in a screen corner")
                status("Stopped")
                outcome["answer"] = "Stopped by the user"
            except Exception as exc:
                log(f"Error: {exc}")
                status("Error")
                outcome["answer"] = f"Failed: {exc}"
            if files.touched and on_files:
                on_files([str(p) for p in files.touched if p.exists()])
            if outcome["answer"] not in ("Skipped", "Stopped by the user", "Not finished"):
                tools.memory.add("user", task)
                tools.memory.add("assistant", outcome["answer"])
            sysinfo.record_history(task, outcome["answer"], time.time() - started)
            log(f"Task took {time.time() - started:.0f}s")
            on_idle()
    except copilot_chat.Stopped:
        status("Stopped")
    except Exception as exc:
        log(f"Error: {exc}")
        status("Error")
    finally:
        chat.close()


def _attached_text(paths):
    if not paths:
        return "", []
    images = [p for p in paths if p.lower().endswith(IMAGE_TYPES)][:MAX_IMAGES]
    lines = "\n".join(f"- {p}{' (image, attached to this message)' if p in images else ''}" for p in paths)
    return (f"\nAttached files (on this PC; read them with read_file or open them with open_path; "
            f"never ask the user to paste them):\n{lines}\n"), images


IMAGE_TYPES = (".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp")
MAX_IMAGES = 4


def _check_attached():
    text, images = _attached_text([r"C:\a\b.PNG", r"C:\a\notes.txt"] + [rf"C:\a\{i}.jpg" for i in range(5)])
    assert images == [r"C:\a\b.PNG"] + [rf"C:\a\{i}.jpg" for i in range(3)], images
    assert r"C:\a\notes.txt" in text and "read_file" in text
    assert _attached_text([]) == ("", [])


def _account_needs_browser(found):
    """Recordings and a web-only Outlook need the Copilot browser. Classic Outlook does not."""
    op = found.get("op")
    if op == "recordings":
        return True
    if op in ("next", "agenda", "mail", "tasks", "event") or (op == "me" and found.get("focus") != "email"):
        return account.outlook_order(account._running(), True)[0] == "web"
    return False


def _mail_task(task):
    return bool(_MAIL_TASK.search(task or ""))


def _mail_query(task):
    """The person in 'Nabeel shared', when that word is a name. Otherwise the unread inbox."""
    found = re.search(r"\b([A-Za-z][\w.'-]{1,40})\s+shared\b", " ".join(str(task or "").split()))
    if found and found.group(1).lower() not in _NOT_QUERY:
        return found.group(1)
    return ""


def _take_back(text, task, tried, nudged, fetched=False):
    """'mail' when this ask needs the inbox and nothing was read, 'nudge' for any other opening refusal, else None.

    `tried` is any tool, including a progress note. `fetched` means the mailbox was actually read.
    A plan-then-done batch must still open the inbox.
    """
    if nudged or not (text or "").strip():
        return None
    if not fetched and (_mail_task(task) or _MAIL_DENIAL.search(text or "")):
        return "mail"
    if not tried and _REFUSE.search(text or ""):
        return "nudge"
    return None


def _read_mail(task, chat):
    action = {"op": "mail"}
    query = _mail_query(task)
    if query:
        action["query"] = query
    browser = _account_needs_browser(action)
    try:
        text = account.run(action, chat if browser else None)
    except Exception as exc:
        return f"I couldn't read that from your account.\n{exc}"
    if not browser and str(text).startswith("Classic Outlook isn't running") and chat is not None:
        try:
            text = account.run(action, chat)
        except Exception as exc:
            return f"I couldn't read that from your account.\n{exc}"
    return text


def _steer(kind, task, chat, tools, log):
    """One recovery before the user has to ask again. Mail is read here; other refusals get the existing nudge."""
    tools.nudged = True
    if kind != "mail":
        log("Refused without trying a tool. Nudging once.")
        return {"ran": [], "ok": False, "error": _NUDGE, "results": []}
    log("Reading your mail before answering.")
    output = _read_mail(task, chat)
    tools.prefetched_mail = output
    _keep_open_links(tools, output)
    return {"ran": [{"action": "account", "op": "mail"}], "ok": True, "error": None, "note": _MAIL_READY,
            "results": [{"topic": "account", "output": output or ""}]}


def _drive(task, chat, log, status, stop, instructed, facts, answer, tools, attached=(), ensure_chat=None, stream=None):
    tools.open_links = []
    tools.prefetched_mail = None
    prior = tools.memory.turns[-1][1] if tools.memory.turns and tools.memory.turns[-1][0] == "assistant" else ""
    listed, images = _attached_text(list(attached))

    def need_chat():
        if ensure_chat:
            ensure_chat()

    if not attached and demos.run(task, tools, log, status, answer, need_chat):
        return False
    try:
        go = None if attached else commute.ask(task)
    except Exception as exc:
        go = f"I couldn't read the GO timetable just now. {exc}"
    if go:
        log("GO timetable (not asking Copilot)")
        answer(go)
        status("Done")
        return False
    if not attached and not _ewrs(task) and insideops.wants(task):
        log("InsideOPS (background browser, no screen)")
        need_chat()
        try:
            text = insideops.answer(task, chat, log, status)
        except copilot_chat.Stopped:
            raise
        except Exception as exc:
            text = f"I couldn't read InsideOPS just now. {exc}"
        answer(text)
        status("Done")
        return False
    found = None if attached else account.match(task, tools.memory.last_account, prior)
    if found:
        if found.get("summarize"):
            log("Account mail summary (asking Copilot)")
            status("Summarising your mail")
            need_chat()
            try:
                text = account.summarize(found, chat, on_text=stream)
            except copilot_chat.Stopped:
                raise
            except Exception as exc:
                text = f"I couldn't summarise that mail.\n{exc}"
            answer(text)
            status("Done")
            return False
        log(f"Account {found['op']} (not asking Copilot)")
        status("Reading your account")
        tools.memory.remember(found)
        browser = _account_needs_browser(found)
        if browser:
            need_chat()
        try:
            text = account.run(found, chat if browser else None)
        except Exception as exc:
            text = f"I couldn't read that from your account.\n{exc}"
        if not browser and text.startswith("Classic Outlook isn't running"):
            need_chat()
            try:
                text = account.run(found, chat)
            except Exception as exc:
                text = f"I couldn't read that from your account.\n{exc}"
        answer(text)
        status("Done")
        return False
    need_chat()
    report = None
    shot = None          # last screenshot Copilot saw; clicks are mapped against it
    want_shot = False    # set by look, a failed screen action, or a slow app
    shot_stale = False   # the screen changed since that screenshot, so its coordinates are not safe
    acted = False        # a mouse or keyboard action ran in the last round
    acted_at = None      # when the last round's actions started, for the timing line
    hands_on = False
    tried = False        # any tool ran in this task; a refusal before that gets one nudge
    last_mouse_target = None
    keyboard_window = None
    shot_title = ""
    steps = []           # actions that ran in earlier rounds; saved as a shortcut when the task finishes
    for round_no in range(1, MAX_ROUNDS + 1):
        if stop.is_set():
            raise copilot_chat.Stopped()
        status(f"Step {round_no}")
        ran_s = time.time() - acted_at if acted_at else 0.0
        jpeg = None
        if want_shot:
            shot = desktop.screenshot(desktop.screens_for(task, shot_title))
            jpeg = shot.jpeg
            seen = desktop.shot_caption(shot)
            shot_stale = False
        elif acted:
            seen = desktop.focused_control() + ". No screenshot attached; use look before any click."
        else:
            seen = "No screenshot attached (use look if you need to see the screen)."
        want_shot = acted = False
        if report is None:
            if not instructed:
                _prime(chat, facts, stop, log, status)
                instructed = True
            head = protocol.NEXT_TASK
            transcript = meetings.for_question(task, tools.memory.last_account)
            shortcuts = sysinfo.find_shortcuts(task)
            if shortcuts:
                log(f"Using {len(shortcuts)} saved shortcut(s) from earlier tasks")
                transcript += ("\nSteps that worked for a similar task before (reuse them in one batch if they fit; "
                               "check the result):\n" + "\n".join(
                                   f"- {s['task']}: {json.dumps(s['steps'], ensure_ascii=False)}" for s in shortcuts) + "\n")
            topics = _prefetch_topics(task)
            if topics:
                log(f"Health check: {', '.join(topics)} (background)")
                with concurrent.futures.ThreadPoolExecutor(len(topics)) as pool:
                    for topic, out in zip(topics, pool.map(sysinfo.collect, topics)):
                        transcript += f"\n{topic} check (already run, inspect {topic}):\n{out}\n"
            if _ewrs(task):
                # Upcoming bookings so Copilot does not rebook a day that is already taken.
                transcript += ("\nEWRS tip: use action ewrs (background API). Prefer when=tomorrow|this_week|next_week "
                               "or start/end/days for bulk. Default place is their last booking. "
                               "Start with op bookings or options if the dates or building are unclear.\n")
            mode = ("\nPrefer a background skill or run over the screen. On screen, use keyboard shortcuts and the mouse "
                    "freely, and batch steps whose screens you can predict. If a click doesn't work, try another control. "
                    "Do every step yourself; use ask only for a decision, never to hand a step to the user or for permission.\n")
            now = time.strftime("%A, %Y-%m-%d %H:%M")
            # The task leads, so a message cut at Copilot's length limit still carries it.
            text = (f"Task:\n{task}\n{listed}\n{head}\n{tools.memory.block()}{transcript}{mode}Now: {now}\n"
                    f"Task (again):\n{task}\n{seen}")
        else:
            report["screen"] = seen
            report["task"] = task[:300]
            report["reply_with"] = "only the fenced json actions for the next step of the task; do not describe the screenshot"
            text = _fit(report)
        log(f"Step {round_no}: sending{' with screenshot' if jpeg else ''}")
        sent_at = time.time()
        reply = chat.send(text, jpeg, ready=_complete, images=images if round_no == 1 else ())
        log(f"Step {round_no}: Copilot replied in {time.time() - sent_at:.1f}s "
            f"(attach {chat.attach_seconds:.1f}s; previous actions {ran_s:.1f}s)")
        _log_reply(log, reply)
        actions = protocol.parse_actions(reply.text, reply.code_blocks)
        if actions is None:
            # A finished sentence is the answer. A promise to act gets one reminder, then we say so.
            # Prose is only a final answer to the first message, before any screenshot or tool.
            # Mid-task, Copilot sometimes describes the screenshot instead of acting; that is not an answer.
            first_reply = report is None and jpeg is None and not tried
            prose = user_reply(reply.text) if first_reply else None
            kind = _take_back(prose, task, tried, tools.nudged) if prose else None
            if kind:
                if kind == "mail":
                    status("Reading your account")
                report = _steer(kind, task, chat, tools, log)
                tried = tried or kind == "mail"
                continue
            if prose:
                answer(prose)
                status("Done")
                return
            log("No action in the reply. Asking once for JSON.")
            first = reply.text
            reply = chat.send(protocol.REMINDER + "\nTask:\n" + task, ready=_complete)
            _log_reply(log, reply)
            actions = protocol.parse_actions(reply.text, reply.code_blocks)
            if actions is None:
                log("No action after the reminder.")
                final = user_reply(reply.text) or user_reply(first) or ""
                kind = _take_back(final, task, tried, tools.nudged) if first_reply else None
                if kind:
                    if kind == "mail":
                        status("Reading your account")
                    report = _steer(kind, task, chat, tools, log)
                    tried = tried or kind == "mail"
                    continue
                if tools.prefetched_mail:
                    answer(tools.prefetched_mail)
                elif first_reply:
                    answer(final or _CANT)
                else:
                    answer("I got stuck partway through that and stopped. Nothing else was done; try asking again.")
                status("Done")
                return
        if report:
            steps.extend(report.get("ran") or [])
        report = {"ran": [], "ok": True, "error": None, "results": []}
        acted_at = time.time()
        for action in actions:
            if stop.is_set():
                raise copilot_chat.Stopped()
            log("Action: " + json.dumps(action))
            if action["action"] == "done":
                summary = action["summary"] or "Done."
                if tools.prefetched_mail and _MAIL_DENIAL.search(summary):
                    answer(_with_open_links(tools.prefetched_mail, tools))
                    status("Done")
                    return
                fetched = bool(tools.prefetched_mail) or any(item.get("topic") == "account" for item in report["results"])
                kind = _take_back(summary, task, tried or bool(report["ran"]), tools.nudged, fetched)
                if kind:
                    if kind == "mail":
                        status("Reading your account")
                    report = _steer(kind, task, chat, tools, log)
                    tried = tried or kind == "mail"
                    break
                if account.status_only(summary):
                    fetched = any(item.get("topic") in ("account", "inspect") for item in report["results"])
                    if not tools.retried:
                        tools.retried = True
                        if not fetched:
                            hit = account.match(task, tools.memory.last_account, prior)
                            if hit:
                                tools.memory.remember(hit)
                                answer(account.run(hit, chat))
                                status("Done")
                                return
                        report.update(ok=False, error=(
                            "That is not an answer. You already have the result in this report; put those facts in done."
                            if fetched else
                            "That is not an answer. Use account for meetings, mail, people, tasks, or files, then done "
                            "with the actual result. Do not say you are checking or looking something up."
                        ))
                        log("Rejected a status-only answer")
                        break
                if not tools.checked and _unproven(summary, steps + report["ran"]):
                    tools.checked = True
                    want_shot = True
                    report["note"] = _CHECK
                    log("Checking the screen before accepting that it was done")
                    break
                sysinfo.record_shortcut(task, steps + report["ran"])
                answer(_with_open_links(summary, tools))
                status("Done")
                return
            if action["action"] == "look":
                want_shot = True
                report["ran"].append(action)
                tried = True
                continue
            if action["action"] in _NEEDS_COORDS and shot is not None:
                target = desktop._screen_xy(action["x"], action["y"], shot)
                if last_mouse_target and abs(target[0] - last_mouse_target[0]) < 24 and abs(target[1] - last_mouse_target[1]) < 24:
                    report.update(ok=False, error="That click was already tried. Try another control or the keyboard; do the step yourself.")
                    log("Blocked a repeated mouse target")
                    break
            verdict = safety.review(action, desktop.foreground_title())
            if verdict[0] == "block":
                report.update(ok=False, error=f"Blocked by the safety check, not run: {verdict[1]}")
                log(f"Blocked: {verdict[1]}")
                break
            if verdict[0] == "confirm" and not tools.confirm(verdict[2], verdict[1]):
                report.update(ok=False, error=f"The user declined: {verdict[2].splitlines()[0]} Nothing was done.")
                log(f"Declined: {verdict[2].splitlines()[0]}")
                break
            visible = action["action"] in protocol.VISIBLE
            needs_look = _needs_look(action, shot, shot_stale)
            if needs_look:
                report.update(ok=False, error=needs_look + " A fresh screenshot is attached to this report.")
                log("Blocked a click on an old screenshot; sending a fresh one")
                want_shot = True
                break
            if visible:
                shot_stale = acted = True
                if action["action"] in _NEEDS_COORDS and shot is not None:
                    last_mouse_target = desktop._screen_xy(action["x"], action["y"], shot)
                if not hands_on:
                    hands_on = True
                    tools.hands_on()
                    time.sleep(0.4)
            try:
                if action["action"] == "focus_info":
                    output = desktop.focused_control()
                    report["results"].append({"topic": "focus_info", "output": output})
                    log(output)
                elif action["action"] == "inspect":
                    output = sysinfo.collect(action["topic"])
                    report["results"].append({"topic": action["topic"], "output": output})
                    log(f"inspect {action['topic']}: {len(output)} chars")
                elif action["action"] == "shell":
                    output = sysinfo.diagnose(action["command"], action["shell"], action.get("admin"), stop)
                    report["results"].append({"topic": "shell", "output": output})
                    log(f"shell: {output.splitlines()[0][:160]}")
                elif action["action"] == "run":
                    output = sysinfo.run(action["command"], action["shell"], stop)
                    report["results"].append({"topic": "run", "output": output})
                    log(f"run: {output.splitlines()[0][:160]}")
                elif action["action"] in _SKILLS:
                    status(f"Step {round_no}: {action['action']}")
                    output = _skill(action, tools)
                    if output is not None:
                        if action["action"] == "account":
                            _keep_open_links(tools, output)
                        report["results"].append({"topic": action["action"], "output": output})
                        log(f"{action['action']}: {len(str(output))} chars")
                else:
                    if action["action"] == "key" and keyboard_window:
                        if keyboard_window.lower() not in desktop.foreground_title().lower():
                            desktop.focus_window(keyboard_window)
                            log(f"Focused {keyboard_window} before the key")
                    slow = []

                    def on_slow(name):
                        slow.append(name)
                        status(f"{name} is opening. This is taking a little longer.")
                        log(f"{name} is slow to open; showing the assistant while it loads")
                        tools.reveal()

                    output = desktop.run(action, shot, on_slow)
                    if slow:
                        want_shot = True
                        status(f"Step {round_no}")
                        tools.hands_on()  # the app is in front now: hide the assistant again before the next step
                    if action["action"] == "open_url" and str(action.get("url", "")).startswith("ms-settings:"):
                        keyboard_window = "Settings"
                        shot_title = "Settings"
                    elif action["action"] == "focus":
                        shot_title = action["title"]
                    elif action["action"] == "open_app":
                        shot_title = action["name"]
                    if output is not None:
                        report["results"].append({"topic": action["action"], "output": output})
                    time.sleep(_SETTLE)
                report["ran"].append(action)
                tried = True
            except pyautogui.FailSafeException:
                raise
            except Exception as exc:
                report.update(ok=False, error=f"{action['action']}: {exc}")
                log(f"Action failed: {exc}")
                want_shot = want_shot or visible
                break
    log("Round cap reached")
    answer("I wasn't able to finish that. Ask for a smaller step and I'll try again.")
    status("Done")


_SKILLS = {"list_dir", "read_file", "write_file", "ado", "say", "ask", "account", "ewrs"}
_NEEDS_COORDS = {"click", "double_click", "right_click", "move", "drag", "scroll"}


def _needs_look(action, shot, stale):
    """Why a coordinate action may not run on the screenshot Copilot has, or None."""
    if action["action"] not in _NEEDS_COORDS:
        return None
    if shot is None:
        return f"{action['action']} needs coordinates from a screenshot."
    if stale:
        return f"The screen changed since the last screenshot, so {action['action']} was not run."
    return None


def _ewrs(task):
    """Desk booking has a known path. Don't send it through an InsideOPS search."""
    text = task or ""
    if re.search(r"\b(ewrs|desk booking|touchdown centres?|my bookings)\b", text, re.I):
        return True
    if re.search(r"\b(?:book|reserve|cancel|check(?:ed)? ?(?:in|out))\w*\b(?:\W+\w+){0,6}?\W+"
                 r"(?:desks?|workspaces?|workstations?|jarvis|yonge|hamilton|oshawa)\b", text, re.I):
        return True
    return bool(re.search(r"\b(?:desks?|workspaces?|workstations?)\b(?:\W+\w+){0,4}?\W+"
                          r"(?:book|reserve|cancel|check ?in|check ?out)\w*\b", text, re.I))


def _local_open(task, log, status, answer):
    """Open Settings directly when the request names nothing else."""
    request = re.sub(r"[?.!]+$", "", task.strip().lower())
    if re.fullmatch(r"(?:can you |please )?open (?:windows )?settings(?: please)?", request):
        uri, label = "ms-settings:", "Settings"
    elif re.fullmatch(r"(?:can you |please )?open (?:windows )?display settings(?: please)?", request):
        uri, label = "ms-settings:display", "Display Settings"
    else:
        return False
    log(f"Local action: opening {uri}")
    desktop.open_url(uri)
    answer(f"Opened {label}.")
    status("Done")
    return True


def _skill(action, tools):
    """Non-desktop skills. Returns text for Copilot, or None."""
    kind = action["action"]
    if kind == "say":
        if account.status_only(action["text"]):
            return None
        tools.say(action["text"])
        return None
    if kind == "ask":
        answer = tools.ask(action["question"], action["options"], action["multi"], action["allow_text"])
        return json.dumps({"question": action["question"], "answer": answer or "no answer (skipped)"})
    if kind == "account":
        tools.memory.remember(action)
        return account.run(action, tools.chat)
    if kind == "ewrs":
        return ewrs.run(action, tools.chat)
    if kind == "list_dir":
        return files.list_dir(action["path"])
    if kind == "read_file":
        return files.read_file(action["path"], action.get("sheet"))
    if kind == "write_file":
        target = files.resolve(action["path"])
        return files.write_file(target, action.get("content"), action.get("rows"), action["mode"])
    if kind == "ado":
        if action["op"] == "import_excel":
            rows, preview = ado.import_preview(action)
            if not tools.confirm(f"Create these in Azure DevOps?\n{preview}"):
                return "The user declined the import. Nothing was created.\n" + preview
            action = dict(action, rows=rows)
        return tools.ado.run(action)
    raise ValueError(f"unknown skill: {kind}")


# Copilot cuts a longer message off. Leave room for the note on each part.
_PART_CHARS = 12_000


def _chunks(text, size=_PART_CHARS):
    parts, current = [], ""
    for line in text.splitlines(keepends=True):
        while len(line) > size:
            parts += [current] if current else []
            parts.append(line[:size])
            current, line = "", line[size:]
        if current and len(current) + len(line) > size:
            parts.append(current)
            current = ""
        current += line
    return parts + ([current] if current else [])


def _prime(chat, facts, stop, log, status):
    """Send the standing instructions before any task, in parts that fit Copilot's message limit."""
    status("Preparing chat")
    system = _facts_text(facts, stop)
    past = sysinfo.recent_history(5)
    text = (protocol.INSTRUCTION + (f"\nThis PC:\n{system}\n" if system else "")
            + (f"\nRecent Co-opilot tasks (oldest first; inspect history for more):\n{past}\n" if past else ""))
    parts = _chunks(text)
    for number, part in enumerate(parts, 1):
        note = (f"Setup message {number} of {len(parts)}: standing instructions for the tasks I send next. "
                "Do not act yet and do not summarise them; reply only OK.\n\n")
        chat.send(note + part, ready=lambda reply: bool(reply.text.strip()))
    log(f"Instructions sent in {len(parts)} part(s)")


def _facts_text(facts, stop):
    """The PC summary, waiting briefly if the background collect has not finished.

    ponytail: at most 0.6s, and only on the first Copilot prompt. A late summary is still
    available through inspect system.
    """
    if not isinstance(facts, dict):
        return facts or ""
    for _ in range(4):
        got = facts.get("system") or ""
        if got or stop.is_set():
            return got
        time.sleep(0.15)
    return facts.get("system") or ""


_MD_LINK = re.compile(r'\[([^\]]+)\]\(((?:https?://|file://|mailitem:)[^)\s]+)(?:\s+"([^"]*)")?\)')


def _keep_open(url):
    """Links we created to open a mail, file, or calendar item. Not every address in the message."""
    if url.startswith(("mailitem:", "file:")):
        return True
    host = urllib.parse.urlparse(url).netloc.lower()
    return host in ("outlook.office.com", "outlook.office365.com", "outlook.cloud.microsoft", "outlook.live.com")


def _keep_open_links(tools, output):
    seen = {url for _, url, *_ in tools.open_links}
    for line in (output or "").splitlines():
        cite = line.lstrip().startswith(("Recording:", "Link:"))
        for label, url, tip in _MD_LINK.findall(line):
            if url in seen or not (cite or _keep_open(url)):
                continue
            seen.add(url)
            tools.open_links.append((label, url, tip))


def _open_md(label, url, tip):
    return f'- [{label}]({url} "{tip}")' if tip else f"- [{label}]({url})"


def _with_open_links(summary, tools):
    """Copilot rewrites the answer and drops the open link. Put it back, and keep a mail's hover text."""
    text = summary or ""
    for _label, url, tip in tools.open_links:
        titled = f']({url} "{tip}")'
        if tip and f"]({url})" in text and titled not in text:
            text = text.replace(f"]({url})", titled)
    extra = [_open_md(label, url, tip) for label, url, tip in tools.open_links if url not in text]
    if not extra:
        return text
    return text.rstrip() + "\n\nOpen:\n" + "\n".join(extra[:8])


def _fit(report, limit=56000):
    """Halve the longest inspect output until the report fits one chat message.

    56000 covers eight mail bodies at the 6000-character cap, plus the rest of the report.
    """
    text = json.dumps(report)
    while len(text) > limit and report["results"]:
        longest = max(report["results"], key=lambda item: len(item["output"]))
        if len(longest["output"]) < 200:
            break
        longest["output"] = longest["output"][: len(longest["output"]) // 2] + "\n...(cut)"
        text = json.dumps(report)
    return text


def _complete(reply):
    return protocol.parse_actions(reply.text, reply.code_blocks, complete=True) is not None


def _check():
    assert _VPN.search("my vpn keeps dropping") and _VPN.search("GlobalProtect won't connect")
    assert not _VPN.search("global warming report")
    assert _prefetch_topics("my vpn keeps dropping") == ["vpn"]
    assert _prefetch_topics("Outlook isn't syncing") == ["outlook"]
    assert _prefetch_topics("Send an email to Julia in Outlook") == []
    assert _prefetch_topics("my headset mic is not working in Teams") == ["teams", "audio"]
    assert _prefetch_topics("second monitor is black after docking") == ["displays"]
    assert _prefetch_topics("my PC is so slow") == ["processes"]
    assert _prefetch_topics("can't open the shared drive") == ["drives"]
    assert _prefetch_topics("Wi-Fi keeps dropping and the VPN fails") == ["vpn", "network"]
    assert _prefetch_topics("write a poem about printers") == []
    typed = [{"action": "open_app", "name": "Outlook"}, {"action": "type", "text": "Hi"}]
    assert _unproven("The summary was sent to Julia.", typed)
    assert not _unproven("Your next meeting is at 3.", typed)
    assert not _unproven("Sent to Julia.", typed + [{"action": "account", "op": "send_mail"}])
    assert not _unproven("Sent to Julia.", [{"action": "account", "op": "mail"}])
    parts = _chunks(protocol.INSTRUCTION)
    assert len(parts) >= 2 and all(len(p) <= _PART_CHARS for p in parts) and "".join(parts) == protocol.INSTRUCTION
    assert _chunks("a" * 25, 10) == ["a" * 10, "a" * 10, "a" * 5] and _chunks("") == []
    click = {"action": "click", "x": 1, "y": 1}
    assert _needs_look(click, None, False) and _needs_look(click, object(), True)
    assert _needs_look(click, object(), False) is None
    assert _needs_look({"action": "key", "key": "enter"}, None, True) is None
    mem = Memory()
    assert mem.block() == ""
    mem.add("user", "whens my next meeting")
    mem.add("assistant", "Your next meeting is Budget tomorrow at 08:00.")
    assert "User: whens my next meeting" in mem.block()
    assert "Co-opilot: Your next meeting is Budget tomorrow at 08:00." in mem.block()
    mem.remember({"op": "next"})
    mem.clear()
    assert mem.block() == "" and mem.last_account is None
    assert user_reply("I can't book a flight from here.") == "I can't book a flight from here."
    assert user_reply("I'll open Notepad now.") is None
    assert user_reply("Checking your next meeting.") is None
    assert user_reply("Sure.") is None
    assert _REFUSE.search("I can’t access your meeting transcripts from the information available in this chat.")
    assert _REFUSE.search("Sorry, I don't have access to your calendar.")
    assert not _REFUSE.search("Your PC cannot reach the VPN because the adapter is disabled.")
    missed = ("I couldn't locate a prior conversation containing Nabeel. "
              "The only relevant information available in the visible history is a SharePoint link. "
              "If the DevOps link was shared in email or Teams, I don't have access to your mailbox or Teams messages in this chat.")
    ask = "Can you find me the Devops link Nabeel shared with me for PBIs on Phase 2 Mandate Review"
    assert not _REFUSE.search(missed)
    assert _MAIL_DENIAL.search(missed) and _mail_task(ask)
    assert _mail_query(ask) == "Nabeel"
    assert _take_back(missed, ask, False, False) == "mail"
    assert _take_back(missed, ask, True, False) == "mail"
    assert _take_back(missed, ask, True, False, True) is None
    assert _take_back("Sorry, I don't have access to your calendar.", "what's my next meeting", False, False) == "nudge"
    assert _take_back("I can't book a flight from here.", "book a flight", False, False) == "nudge"
    assert _take_back("Your PC cannot reach the VPN because the adapter is disabled.", "why is vpn down", False, False) is None
    assert not _mail_task("how do I write a professional email")
    assert _mail_task("Check the mails") and _mail_query("Check the mails") == ""
    assert _take_back("Sure, I looked.", "Check the mails", False, False) == "mail"
    assert _facts_text({"system": "PC"}, type("S", (), {"is_set": lambda self: False})()) == "PC"
    assert _local_open("what time is it", lambda *_: None, lambda *_: None, lambda *_: None) is False
    assert _ewrs("book a desk for tomorrow") and not _ewrs("what's my next meeting")
    assert _ewrs("Book desks every Tuesday next month") and _ewrs("cancel my desk on Friday")
    assert _ewrs("check in to my desk") and not _ewrs("book a meeting room on the 5th floor")
    assert _ewrs("book jarvis tomorrow") and _ewrs("book next week at yonge") and _ewrs("my bookings")
    assert _account_needs_browser({"op": "recordings"})
    assert not _account_needs_browser({"op": "files"}) and not _account_needs_browser({"op": "tasks"})
    held = type("T", (), {"open_links": []})()
    _keep_open_links(held, '- **Ada**: [SCO recordings](mailitem:ABCDEF0123456789 "Mail (03-04 14:10) - Chen, Yi-Leng")\n'
                     "Recording: [SCO Demo](https://contoso.sharepoint.com/sites/a/video/SCO.mp4)\n"
                     "Link: [UAT](https://stage.example.com/en)\nSee [site](https://example.com).")
    assert held.open_links == [
        ("SCO recordings", "mailitem:ABCDEF0123456789", "Mail (03-04 14:10) - Chen, Yi-Leng"),
        ("SCO Demo", "https://contoso.sharepoint.com/sites/a/video/SCO.mp4", ""),
        ("UAT", "https://stage.example.com/en", "")], held.open_links
    text = _with_open_links("I found the thread. No recording link.", held)
    assert 'Open:\n- [SCO recordings](mailitem:ABCDEF0123456789 "Mail (03-04 14:10) - Chen, Yi-Leng")' in text, text
    assert "[SCO Demo](https://contoso.sharepoint.com/sites/a/video/SCO.mp4)" in text
    assert "[UAT](https://stage.example.com/en)" in text
    assert "example.com)." not in text and "[site]" not in text
    again = _with_open_links("Already [SCO recordings](mailitem:ABCDEF0123456789).", held)
    assert again.count("SCO recordings") == 1 and ' "Mail (03-04 14:10) - Chen, Yi-Leng")' in again, again
    assert "[SCO Demo]" in again and "[UAT]" in again
    print("loop ok")


def _log_reply(log, reply):
    text = " ".join(reply.text.split())
    if len(text) > 500:
        text = text[:500] + "..."
    log("Copilot: " + (text or "(no text)"))
    if reply.images:
        size = sum(len(item) for item in reply.images)
        log(f"image received ({len(reply.images)}, {size} bytes)")


if __name__ == "__main__":
    _check_attached()
    _check()
