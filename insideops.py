"""InsideOPS (intra.ontario.ca) questions, answered from the site's own JSON API with the signed-in Copilot browser profile.

How the site works (mapped from the live site, Nov 2026):
- Every URL returns the same empty app shell; the app fills it from JSON, so pages are never rendered here.
- Search:   /api/search?q=...  (Elasticsearch; matches ALL words, so send keywords, not the question)
- Post:     /YYYY/MM/DD/<slug> -> /api/posts/slug/<slug>             -> [0].content.rendered
- Page:     /<section>/<slug>  -> /api/pages/slug/<slug>             -> [i].id -> /wp-json/wp/v2/pages/content/<id>
- Section:  /<section>         -> /api/section/slug/<section>        -> section_admin.section_home_page -> same content call
- /wp-json/wp/v2/search ignores the query; don't use it.
Auth is the site cookie in the Edge profile; nothing here touches the screen.
"""

import json
import re
from datetime import datetime
from html import unescape
from urllib.parse import quote, urlparse

import protocol

HOME = "https://intra.ontario.ca"
_SEARCH = ("/api/search?q={q}&date_type=all&date_month=01&date_range=1w&date_year={y}"
           "&page=1&per_page=5&sort=relevancy_desc&text_exclude=&type=all&within=")
_PAGES = 3
_PAGE_CHARS = 6000

# Topic map: what people ask -> where InsideOPS keeps it. query wins over path when both exist ({year} is filled in).
TOPICS = [
    (r"pay ?days?|pay ?dates?|pay calendar|when .*(get )?paid|(stat(utory)?|public|next|upcoming) holidays?|holiday (dates|list|calendar)|days? off",
     "{year} pay and holiday dates", None),
    (r"\bwin\b|pay ?stub|pay ?cheque|direct deposit|t4|tax slip|absence|timesheet|vacation (balance|request)", None, "/pay"),
    (r"benefits?|sun ?life|dental|health (plan|coverage)", "benefits", "/pay"),
    (r"flexible work|telework|hybrid work|work from home|wfh|office attendance", None, "/flexible-work"),
    (r"\beap\b|employee (and|&) family assistance|counsell?ing", None, "/ops/employee-family-and-assistance-program"),
    (r"learning hub|learnon|training|course", None, "/learning-and-development"),
    (r"health and wellness|wellness|mental health", None, "/cehsw"),
    (r"office space|workspace|desk booking|book a desk|ewrs", None, "/office-space"),
    (r"service centre|opssc|it help|onrequest", None, "/opssc"),
    (r"events? calendar|ops events", None, "/ops-events-calendar"),
    (r"\bifis\b|expense claim|travel expense|financial services", None, "/financial-services"),
    (r"cyber ?security|phishing", None, "/cyber"),
    (r"\bai hub\b|copilot (policy|guidance)|responsible ai", None, "/govtechon/aihub"),
    (r"executive announcements?", None, "/tbs/executive-announcement"),
    (r"collective agreements?|amapceo|opseu|pay directives?", None, "/tbs/cpslrc-collective-agreements"),
    (r"translation", None, "/translations"),
    (r"accessibility (in the )?ops|ops accessibility", None, "/tbs/accessibility-in-the-ontario-public-service"),
]
# Pinned questions (demo): a known question reads these exact pages, and the answer follows its own instruction.
# Checked first, in order, so "take time off" never falls into the holiday question.
PINNED = [
    (r"\b(take|taking|book|booking|request|requesting|ask for|put in|submit)\b.{0,20}\b(time off|vacation|"
     r"days? off|a day off|leave|absence)\b|\btime[- ]off (process|request)|\b(vacation|absence) request",
     [HOME + "/ops/entering-an-absence-of-one-or-several-full-days-or-that-spans-a-weekend-or-that-is-a-combination-"
             "of-full-and-partial-days-off"],
     "First line: time off is requested in **WIN** (Employee Self Service) and your manager approves it. "
     "Then list the steps from the page as a numbered list, one short line each, in the page's order, keeping the "
     "names of buttons, tiles and pages in **bold**. Leave out the error messages. "
     "End with one line on what happens after you submit (your manager approves it; you can edit until then)."),
    (r"^(?!.*\bpay ?(days?|dates?|cheques?)\b).*?(\b(days?|holidays?)\b.{0,15}\boff\b|\bholidays?\b)",
     [HOME + "/topical/2025/11/12/2026-pay-and-holiday-dates-accessible-version"],
     lambda task, now: _holiday_focus(task, now)),
]
_MONTHS = ("january february march april may june july august september october november december").split()


def asked_month(text, now):
    """(year, month) when the question is about one month ("this month", "next month", "in December"), else None."""
    text = (text or "").lower()
    if re.search(r"\bthis month\b", text):
        return now.year, now.month
    if re.search(r"\bnext month\b", text):
        return (now.year + 1, 1) if now.month == 12 else (now.year, now.month + 1)
    for number, name in enumerate(_MONTHS, 1):
        # "may" is also a verb: only a month after in/of/during/for
        pattern = r"\b(in|of|during|for)\s+may\b" if name == "may" else rf"\b{name[:3]}({name[3:]})?\b"
        if re.search(pattern, text):
            return (now.year + 1 if number < now.month and not re.search(r"\b(last|past)\b", text) else now.year), number
    return None


def _holiday_focus(task, now):
    month = asked_month(task, now)
    if not month:
        return ("First line: the next holiday off, with its weekday and date in **bold**. "
                "Then a bullet list of every holiday on the page in date order, 'Weekday, Month Day: Name', "
                "marking ones already past today with '(passed)'. No pay days.")
    name = f"{_MONTHS[month[1] - 1].title()} {month[0]}"
    return (f"The question is only about {name}. First line: how many holidays off fall in {name}, in **bold**. "
            f"Then a bullet list of ONLY the holidays in {name}, in date order, 'Weekday, Month Day: Name'. "
            f"Do not list holidays in any other month. If the page has none in {name}, say so in one line and give "
            "the next holiday after it. No pay days.")
_SITE = re.compile(r"\b(inside\s*ops|insideops|intranet|intra\.ontario\.ca)\b", re.I)
_STOP = set("""a an and are about any at be by can could do does for from get give how i in is it its me my next
of on or our please show tell than that the their there this to up us we what whats when where which who why will
with would you your insideops inside ops intranet intra ontario ca""".split())


def pinned(text):
    """(links, instruction) for a pinned question, or None."""
    for pattern, links, focus in PINNED:
        if re.search(pattern, text or "", re.I):
            return links, focus
    return None


def topics(text):
    return [(q, p) for pattern, q, p in TOPICS if re.search(pattern, text or "", re.I)]


_ASKS = re.compile(r"\s*(what|when|where|which|who|why|how|is|are|does|do i|tell me|show me|list|find)\b", re.I)
_DOES = re.compile(r"\b(make|create|set ?up|set|remind|reminder|schedule|send|open|add|fill|submit|write|draft|email|"
                   r"start|launch|delete|move|copy|save|type|click)\b", re.I)


def wants(text):
    """Named InsideOPS, or a topic question. A topic word inside a request to do something stays a PC task."""
    text = text or ""
    if _SITE.search(text) or (pinned(text) and not _DOES.match(text)):
        return True
    return bool(topics(text)) and bool(_ASKS.match(text) or not _DOES.search(text))


def keywords(text):
    return [w for w in re.findall(r"[\w'-]+", (text or "").lower()) if w not in _STOP and len(w) > 1]


def api_paths(link):
    """The JSON calls that hold a page's text, given its InsideOPS link."""
    parts = [p for p in urlparse(link).path.split("/") if p]
    if len(parts) >= 4 and all(p.isdigit() for p in parts[-4:-1]):
        return "post", parts[-1]
    if len(parts) == 1:
        return "section", parts[0]
    return ("page", parts[-1]) if parts else (None, None)


def to_text(html):
    html = re.sub(r"(?is)<(script|style)\b.*?</\1>", "", html or "")
    html = re.sub(r"(?i)<li\b[^>]*>", "\n- ", html)
    html = re.sub(r"(?i)<br\s*/?>|</(p|div|li|h\d|tr|table|ul|ol|summary|details)>", "\n", html)
    html = re.sub(r"(?i)</t[dh]>", " | ", html)
    text = unescape(re.sub(r"<[^>]+>", "", html)).replace("\xa0", " ")
    text = re.sub(r"[ \t\r]+", " ", text)
    return re.sub(r"\n\s*\n+", "\n\n", text).strip()


class _Site:
    def __init__(self, chat, log):
        self.chat, self.log, self._woke = chat, log, False

    def get(self, path):
        for attempt in (0, 1):
            r = self.chat.context.request.get(HOME + path, timeout=20_000)
            if r.ok and "json" in (r.headers.get("content-type") or ""):
                return r.json()
            if attempt or self._woke:
                break
            self._wake()
        raise RuntimeError("InsideOPS didn't answer. Open intra.ontario.ca once in the Copilot browser to sign in.")

    def _wake(self):
        """Load the home page once in the background tab so the site's sign-in cookie is refreshed."""
        self._woke = True
        self.log("InsideOPS: refreshing sign-in in the background tab")
        page = self.chat.side_page()
        page.goto(HOME + "/", wait_until="domcontentloaded", timeout=45_000)
        page.wait_for_timeout(4000)

    def search(self, words):
        """Search with keywords, dropping the last word until something matches (search needs every word)."""
        words = list(words)
        while words:
            q = " ".join(words)
            hits = self.get(_SEARCH.format(q=quote(q), y=datetime.now().year))["hits"]["hits"]
            if hits:
                self.log(f"InsideOPS search '{q}': {len(hits)} results")
                return [h["_source"] for h in hits]
            words.pop()
        return []

    def read(self, link):
        kind, slug = api_paths(link)
        if kind == "post":
            item = (self.get(f"/api/posts/slug/{slug}") or [{}])[0]
            return item.get("title", {}).get("rendered", ""), item.get("modified", ""), to_text(item.get("content", {}).get("rendered"))
        if kind == "section":
            section = self.get(f"/api/section/slug/{slug}")
            page_id, title, modified = section.get("section_admin", {}).get("section_home_page"), section.get("name", slug), ""
        elif kind == "page":
            items = self.get(f"/api/pages/slug/{slug}") or []
            item = next((i for i in items if urlparse(i.get("link", "")).path.rstrip("/") == urlparse(link).path.rstrip("/")),
                        items[0] if items else {})
            page_id, title, modified = item.get("id"), item.get("title", {}).get("rendered", slug), item.get("modified", "")
        else:
            return "", "", ""
        if not page_id:
            return title, modified, ""
        return unescape(title), modified, to_text(self.get(f"/wp-json/wp/v2/pages/content/{page_id}").get("content"))


def answer(task, chat, log, status):
    """Answer from InsideOPS pages: mapped pages first, then search. Returns the reply text."""
    status("Checking InsideOPS")
    site = _Site(chat, log)
    year = datetime.now().year
    pin = pinned(task)
    focus = ""
    if pin:
        links, focus = list(pin[0]), pin[1]
        focus = focus(task, datetime.now()) if callable(focus) else focus
        log(f"InsideOPS: pinned question, reading {', '.join(links)}")
    else:
        found = topics(task)
        link = lambda hit: hit.get("external_url") or HOME + hit["post_link"]
        links = [link(h) for q, _p in found if q for h in site.search(q.format(year=year).split())[:1]]
        links += [HOME + p for _q, p in found if p]
        links += [link(h) for h in site.search(keywords(task))[:2]]
    pages = []
    for link in dict.fromkeys(links):
        if len(pages) == _PAGES or not link.startswith(HOME):
            continue
        chat._check_stop()
        status("Reading InsideOPS")
        try:
            title, modified, text = site.read(link)
        except Exception as exc:
            log(f"InsideOPS read failed: {link}: {exc}")
            continue
        if text:
            limit = _PAGE_CHARS * 2 if pin else _PAGE_CHARS  # a pinned page is read whole: its steps run long
            pages.append({"title": title or link, "url": link, "modified": modified[:10], "text": text[:limit]})
    if not pages:
        return f"I couldn't find this on InsideOPS. Try different words, or open [InsideOPS]({HOME})."
    status("Writing the answer")
    return _write(task, pages, chat, log, focus)


_FORMAT = """Write the answer in Markdown, shaped by the question:
- First line: the direct answer to exactly what was asked, with the key fact in **bold** (a date, amount, name, yes/no).
- Then only what helps: a short bullet list for several items (e.g. upcoming dates, steps, contacts), a numbered list for steps,
  a small table only when comparing. Use the weekday with dates. Link to InsideOPS pages inline where useful.
- Answer only what was asked; no page summaries, no headings, no preamble, no sources list (the app adds it).
- Plain Markdown only: no JSON, no code blocks."""


def _write(task, pages, chat, log, focus=""):
    """Copilot writes the answer from the page text only, as plain Markdown."""
    now = datetime.now()
    sources = "\n".join(f"- [{p['title']}]({p['url']})" + (f", updated {p['modified']}" if p["modified"] else "") for p in pages)
    material = "\n\n".join(f"### {p['title']}\n{p['url']}\n{p['text']}" for p in pages)
    prompt = ("Answer using ONLY the InsideOPS page text below. If it doesn't answer the question, say so in one line. "
              "No other knowledge, no PC actions.\n"
              f"{_FORMAT}\n" + (f"For this question: {focus}\n" if focus else "") +
              f"Today is {now:%A, %B %d, %Y}, {now:%H:%M}.\nQuestion:\n{task}\n\nInsideOPS pages:\n{material}")
    try:
        summary = _plain(chat.send(prompt))
    except Exception as exc:
        log(f"InsideOPS answer failed: {exc}")
        summary = ""
    if not summary:
        summary = "I found these InsideOPS pages but couldn't write the answer. They should cover it:"
    return f"{summary}\n\n**Source:** InsideOPS, read at {now:%H:%M}\n{sources}"


def _plain(reply):
    """Copilot's text, unwrapped if it answered in the action JSON anyway."""
    actions = protocol.parse_actions(reply.text, reply.code_blocks) or []
    done = next((a.get("summary") for a in actions if a.get("action") == "done"), "")
    if done:
        return done.strip()
    text = reply.text.strip()
    if re.match(r"^\s*(json\s*)?\{", text, re.I):
        found = re.search(r'"summary"\s*:\s*"((?:[^"\\]|\\.)*)', text)
        try:
            return json.loads('"' + found.group(1).rstrip("\\") + '"').strip() if found else ""
        except ValueError:
            return ""
    return text


def _check():
    assert wants("can you tell me whats the next pay day and next holiday")
    assert wants("what's the vacation policy on InsideOPS?") and wants("how do I book a desk")
    assert not wants("summarise my unread mail") and not wants("open notepad")
    assert not wants("Can you make me reminder for every friday to fillout timesheet")
    assert not wants("open WIN and fill my timesheet") and wants("when is the timesheet deadline")
    assert topics("next pay day and next holiday")[0][0] == "{year} pay and holiday dates"
    days_off, time_off = "What days are off in the OPS?", "If I wanted to take time off, what is the process for that?"
    assert wants(days_off) and wants(time_off)
    assert "holiday-dates" in pinned(days_off)[0][0] and "entering-an-absence" in pinned(time_off)[0][0]
    assert "holiday-dates" in pinned("when is the next stat holiday")[0][0]
    assert "entering-an-absence" in pinned("how do I book vacation days off")[0][0]
    assert pinned("whats the next pay day and next holiday") is None, "pay questions keep the pay-and-holiday answer"
    assert pinned("summarise my unread mail") is None and not wants("open notepad")
    dec = datetime(2026, 12, 2)
    month_q = "Which days are off this month in the OPS?"
    assert wants(month_q) and "holiday-dates" in pinned(month_q)[0][0]
    assert asked_month(month_q, dec) == (2026, 12) and "only about December 2026" in _holiday_focus(month_q, dec)
    assert asked_month("any holidays next month", dec) == (2027, 1)
    assert asked_month("what days are off in March", dec) == (2027, 3)
    assert asked_month("holidays in may", dec) == (2027, 5) and asked_month("what days may I take off", dec) is None
    assert asked_month(days_off, dec) is None and "next holiday off" in _holiday_focus(days_off, dec)
    assert keywords("What does InsideOPS say about flexible work?") == ["say", "flexible", "work"]
    assert api_paths(HOME + "/topical/2025/11/12/2026-pay-and-holiday-dates-accessible-version") == \
        ("post", "2026-pay-and-holiday-dates-accessible-version")
    assert api_paths(HOME + "/ops/how-to-read-your-paystub") == ("page", "how-to-read-your-paystub")
    assert api_paths(HOME + "/pay") == ("section", "pay")
    assert to_text("<p>Pay Days</p><ul><li>November 19</li></ul><p>A&amp;B</p>") == "Pay Days\n\n- November 19\n\nA&B"
    class Reply:
        def __init__(self, text):
            self.text, self.code_blocks = text, []
    cut = 'JSON {"actions":[{"action":"done","summary":"Your next pay day is **December 3, 2026**.\\n- Today is a pay day.\\nSource: [2026 pay'
    assert _plain(Reply(cut)).startswith("Your next pay day is **December 3, 2026**.\n- Today is a pay day.")
    assert _plain(Reply("Your next pay day is **Thursday, December 3**.")) == "Your next pay day is **Thursday, December 3**."
    print("insideops ok")


if __name__ == "__main__":
    _check()
