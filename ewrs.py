"""EWRS desk booking through the site's own API, in the signed-in background browser. No screen.

EWRS (https://www.ewrs.gov.on.ca) is an Angular app that signs in with Microsoft Entra and calls /api/ with a
bearer token. We open it in a hidden tab, borrow that token, and call the same endpoints the site does.
"""
import json
import re
import time
from collections import Counter
from datetime import date, datetime, timedelta, timezone
from urllib.parse import urlencode

SITE = "https://www.ewrs.gov.on.ca/"
API = SITE + "api/"
OPS = ("options", "bookings", "find", "book", "cancel", "checkin", "checkout")
TIMES = {"morning": 1, "afternoon": 2, "full": 3}          # api/reservation/timePeriods
TIME_NAMES = {1: "Morning", 2: "Afternoon", 3: "Full Day"}
DAYS = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")
_TOKEN_LIFE = 30 * 60
_token = {"value": "", "at": 0.0}

_FETCH = """async ([url, token, method, body]) => {
  const r = await fetch(url, {method, body, headers: {Authorization: token, "Content-Type": "application/json"}});
  return {status: r.status, text: await r.text()};
}"""


class EwrsError(Exception):
    pass


# Dates the way the site sends them.

def js_date_string(d):
    """JavaScript Date.toDateString(), which the availability search takes: 'Thu Dec 03 2026'."""
    return d.strftime("%a %b %d %Y")


def js_json_date(d):
    """A local-midnight Date after JSON.stringify, which the booking body takes: '2026-12-03T05:00:00.000Z'."""
    return datetime(d.year, d.month, d.day).astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%S.000Z")


def day_mask(dates):
    """EWRS repeat days: bit 1 << JavaScript getDay() (Sunday 0 ... Saturday 6)."""
    mask = 0
    for d in dates:
        mask |= 1 << ((d.weekday() + 1) % 7)
    return mask


def _when_range(when, today):
    """Turn today/tomorrow/this_week/next_week into (start, end). Week = Mon–Fri containing/following today."""
    when = str(when or "").strip().lower().replace(" ", "_").replace("-", "_")
    monday = today - timedelta(days=today.weekday())
    if when == "today":
        return today, today
    if when == "tomorrow":
        return today + timedelta(1), today + timedelta(1)
    if when in ("this_week", "thisweek"):
        return today, monday + timedelta(4)
    if when in ("next_week", "nextweek"):
        start = monday + timedelta(7)
        return start, start + timedelta(4)
    return None


def expand(action, today=None):
    """The weekdays to book, from 'when', 'dates', or 'start' (+ 'end' and 'days'). Returns (dates, notes)."""
    today = today or date.today()
    notes = []
    if action.get("dates"):
        wanted = sorted({date.fromisoformat(d) for d in action["dates"]})
    elif action.get("when") and (span := _when_range(action["when"], today)):
        start, end = span
        days = {DAYS.index(d) for d in action.get("days") or DAYS[:5]}
        wanted = [start + timedelta(n) for n in range((end - start).days + 1)
                  if (start + timedelta(n)).weekday() in days]
    else:
        start = date.fromisoformat(action["start"])
        end = date.fromisoformat(action.get("end") or action["start"])
        days = {DAYS.index(d) for d in action.get("days") or DAYS[:5]}
        wanted = [start + timedelta(n) for n in range((end - start).days + 1)
                  if (start + timedelta(n)).weekday() in days]
    past = [d for d in wanted if d < today]
    weekend = [d for d in wanted if d >= today and d.weekday() > 4]
    if past:
        notes.append("Skipped past dates: " + ", ".join(map(str, past)))
    if weekend:
        notes.append("Skipped weekends (EWRS books weekdays only): " + ", ".join(map(str, weekend)))
    return [d for d in wanted if d >= today and d.weekday() < 5], notes


def window_days(otc, now=None):
    """How far ahead EWRS opens: 28 days (7 for a Touchdown Centre), one more after 3 pm."""
    now = now or datetime.now()
    return (7 if otc else 28) + (1 if now.hour >= 15 else 0)


def _match(query, items, key="name"):
    """Items whose id equals query or whose name contains every word of it."""
    q = str(query).strip().lower()
    if q.isdigit():
        hit = [i for i in items if str(i["id"]) == q]
        if hit:
            return hit
    words = re.findall(r"\w+", q)
    return [i for i in items if all(w in str(i[key]).lower() for w in words)]


def _desk_key(number):
    return re.sub(r"[^a-z0-9]", "", str(number).lower())


def pick(available, wanted=None, favourites=()):
    """The desk to book: the one asked for, else a favourite, else the first free one."""
    if not available:
        return None
    if wanted:
        for desk in available:
            if _desk_key(desk["number"]) == _desk_key(wanted):
                return desk
    for fav in favourites:
        for desk in available:
            if desk["id"] == fav:
                return desk
    return available[0]


def _day(text):
    return date.fromisoformat(str(text)[:10])


class Ewrs:
    def __init__(self, chat):
        self.chat = chat
        self._me = None

    # Connection

    def _page(self):
        page = self.chat.side_page("ewrs")
        fresh = bool(_token["value"]) and time.time() - _token["at"] < _TOKEN_LIFE and page.url.startswith(SITE)
        if not fresh:
            self._sign_in(page)
        return page

    def _sign_in(self, page):
        seen = []

        def grab(request):
            auth = request.headers.get("authorization", "")
            if request.url.startswith(API) and auth.lower().startswith("bearer "):
                seen.append(auth)

        page.on("request", grab)
        try:
            try:
                page.goto(SITE, wait_until="domcontentloaded", timeout=30_000)
            except Exception as exc:
                raise EwrsError("EWRS did not open. It only works on the office network or with GlobalProtect "
                                f"connected. ({str(exc).splitlines()[0][:120]})")
            deadline = time.time() + 30
            while time.time() < deadline and not seen:
                page.wait_for_timeout(400)  # request events only fire while Playwright waits
        finally:
            page.remove_listener("request", grab)
        if not seen:
            if "login.microsoftonline.com" in page.url:
                raise EwrsError("EWRS wants a fresh Microsoft sign-in. Open https://www.ewrs.gov.on.ca once and sign in.")
            raise EwrsError("EWRS opened but did not sign in. If this is your first visit, register in EWRS first.")
        _token.update(value=seen[-1], at=time.time())

    def call(self, method, path, body=None, **params):
        url = API + path + ("?" + urlencode(params) if params else "")
        payload = json.dumps(body) if body is not None else None
        for attempt in (1, 2):
            page = self._page()
            r = page.evaluate(_FETCH, [url, _token["value"], method, payload])
            if r["status"] == 401 and attempt == 1:
                _token["value"] = ""
                continue
            break
        try:
            data = json.loads(r["text"]) if r["text"] else {}
        except ValueError:
            data = {"message": r["text"][:200]}
        if r["status"] >= 400:
            raise EwrsError(f"EWRS said: {data.get('message') or r['status']}")
        return data.get("value") if isinstance(data, dict) else data

    # Lookups

    def me(self):
        if self._me is None:
            self._me = self.call("GET", "user/me")
        return self._me

    def buildings(self):
        return self.call("GET", f"building/me/{self.me()['id']}", page=0, pageSize=65535)["result"]

    def floors(self, building_id):
        return self.call("GET", f"building/{building_id}/{self.me()['id']}/floorsByUser")

    def last(self):
        return self.call("GET", "user/last-booking-selection") or {}

    def favourites(self):
        return self.call("GET", f"favourite/user/{self.me()['id']}") or []

    def reservations(self):
        out = self.call("GET", "reservation/me", pageNumber=0, pageSize=200)
        return sorted(out["result"], key=lambda r: r["date"])

    def place(self, action):
        """(building, floors, time id) from the action, defaulting to the last booking."""
        last = self.last()
        buildings = self.buildings()
        if action.get("building"):
            found = _match(action["building"], buildings)
            if not found:
                raise EwrsError(f"No building matching '{action['building']}'. You can book: "
                                + "; ".join(b["name"] for b in buildings))
            building = found[0]
        else:
            building = next((b for b in buildings if b["id"] == last.get("buildingId")), buildings[0] if buildings else None)
        if not building:
            raise EwrsError("EWRS lists no buildings for you yet. Register in EWRS or ask your manager.")
        floors = self.floors(building["id"])
        if action.get("floors"):
            chosen = [f for q in action["floors"] for f in _match(q, floors)]
            if not chosen:
                raise EwrsError(f"No floor matching {action['floors']} in {building['name']}. Floors: "
                                + ", ".join(f["name"] for f in floors))
        else:
            chosen = [f for f in floors if f["id"] == last.get("floorId")] or floors
        time_id = TIMES.get(str(action.get("time") or "").lower()) or last.get("timeSlotId") or 3
        return building, chosen, time_id

    def available(self, floors, time_id, dates):
        """Desks free on every one of these dates (one date, or a repeat range)."""
        params = dict(userId=self.me()["id"], startDate=js_date_string(dates[0]), timeId=time_id,
                      floorIds=",".join(str(f["id"]) for f in floors), pageNumber=0, pageSize=500,
                      isRepeat="false")
        if len(dates) > 1:
            params.update(endDate=js_date_string(dates[-1]), recurrence=day_mask(dates), isRepeat="true")
        return self.call("GET", "workstation/available", **params)["result"]

    # Operations

    def run(self, action):
        op = action["op"]
        if op == "options":
            return self.options()
        if op == "bookings":
            return self.bookings()
        if op == "find":
            return self.find(action)
        if op == "book":
            return self.book(action)
        if op == "cancel":
            return self.cancel(action)
        return self.check(op)

    def options(self):
        last, favs = self.last(), set(self.favourites())
        lines = ["Buildings and floors you can book in EWRS:"]
        for b in self.buildings():
            floors = ", ".join(f"{f['name']}{' (Touchdown Centre, 7 days ahead)' if f.get('isOTC') else ''}"
                               for f in self.floors(b["id"]))
            lines.append(f"- {b['name']}: {floors or 'no floors for your division'}")
        if last.get("hasSelection"):
            b = next((b for b in self.buildings() if b["id"] == last["buildingId"]), {})
            f = next((f for f in self.floors(last["buildingId"]) if f["id"] == last["floorId"]), {})
            lines.append(f"Last used: {b.get('name', '?')}, {f.get('name', '?')}, {TIME_NAMES.get(last['timeSlotId'])}")
        lines.append(f"Favourite desks: {len(favs)}. Time periods: Morning, Afternoon, Full Day. Weekdays only; "
                     "normal floors open 28 days ahead.")
        return "\n".join(lines)

    def _line(self, r):
        ws = r.get("workstation") or {}
        floor = ws.get("floor") or {}
        building = (floor.get("building") or {}).get("name", "")
        slot = (r.get("reservationTimeSlot") or {}).get("name") or TIME_NAMES.get(r.get("reservationTimeSlotId"), "")
        can = [w for w, k in (("check in", "canCheckIn"), ("check out", "canCheckOut"), ("cancel", "canCancel")) if r.get(k)]
        d = _day(r["date"])
        return (f"- {d:%a %Y-%m-%d} {slot}: desk {ws.get('number', '?').strip()}, {floor.get('name', '')}, {building}"
                f" (can {', '.join(can) or 'not change'})")

    def bookings(self):
        upcoming = [r for r in self.reservations() if _day(r["date"]) >= date.today()]
        if not upcoming:
            return "You have no upcoming desk bookings in EWRS."
        return "Your upcoming EWRS desk bookings:\n" + "\n".join(self._line(r) for r in upcoming)

    def find(self, action):
        building, floors, time_id = self.place(action)
        dates, notes = expand(action)
        if not dates:
            return "No weekday dates to search. " + " ".join(notes)
        desks = self.available(floors, time_id, dates)
        favs = set(self.favourites())
        when = f"{dates[0]}" if len(dates) == 1 else f"all of {', '.join(map(str, dates))}"
        names = [f"{d['number'].strip()}{' (favourite)' if d['id'] in favs else ''}" for d in desks[:15]]
        return (f"{len(desks)} desks free in {building['name']}, {', '.join(f['name'] for f in floors)}, "
                f"{TIME_NAMES[time_id]}, on {when}: {', '.join(names)}{' …' if len(desks) > 15 else ''}"
                + ("\n" + "\n".join(notes) if notes else ""))

    def _conflicts(self, time_id, dates):
        body = {"startDate": js_json_date(dates[0])}
        if len(dates) > 1:
            body.update(endDate=js_json_date(dates[-1]), Recurrence=day_mask(dates))
        out = self.call("POST", "reservation/time-conflict", body, timeSlotId=time_id) or {}
        if not out.get("hasTimeConflict"):
            return set()
        return {date.fromisoformat(d) for d in re.findall(r"\d{4}-\d{2}-\d{2}", out.get("message", ""))} or set(dates)

    def _reserve(self, desk, time_id, dates):
        body = {"startDate": js_json_date(dates[0])}
        if len(dates) > 1:
            body.update(endDate=js_json_date(dates[-1]), Recurrence=day_mask(dates))
        out = self.call("POST", "reservation", body, workstationId=desk["id"], timeSlotId=time_id, floorId=desk["floorId"])
        if isinstance(out, dict) and out.get("hasConflict"):
            raise EwrsError(out.get("message") or "EWRS reported a conflict.")
        if not (isinstance(out, int) and out > 0):
            raise EwrsError(f"EWRS did not confirm the booking ({str(out)[:120]}).")

    def book(self, action):
        building, floors, time_id = self.place(action)
        dates, notes = expand(action)
        otc = any(f.get("isOTC") for f in floors)
        last_day = date.today() + timedelta(window_days(otc))
        late = [d for d in dates if d > last_day]
        if late:
            notes.append(f"Not open yet (EWRS opens {window_days(otc)} days ahead, until {last_day}): "
                         + ", ".join(map(str, late)))
            dates = [d for d in dates if d <= last_day]
        if not dates:
            return "Nothing booked. " + " ".join(notes)
        favs, wanted = self.favourites(), action.get("desk")
        taken = self._conflicts(time_id, dates)
        if taken:
            notes.append("Already booked, so skipped: " + ", ".join(map(str, sorted(taken))))
        todo = [d for d in dates if d not in taken]
        booked, failed = [], []
        # One repeat booking (one email) when a single desk is free on every date of a regular pattern.
        # Touchdown Centres (OTC) cannot use multi-day repeat; book those day by day.
        regular = (todo == expand({"start": str(todo[0]), "end": str(todo[-1]),
                                   "days": sorted({DAYS[d.weekday()] for d in todo})}, todo[0])[0]
                   if len(todo) > 1 else False)
        if len(todo) > 1 and regular and not otc:
            desk = pick(self.available(floors, time_id, todo), wanted, favs)
            if desk and (not wanted or _desk_key(desk["number"]) == _desk_key(wanted)):
                try:
                    self._reserve(desk, time_id, todo)
                    booked += [(d, desk) for d in todo]
                    todo = []
                except EwrsError as exc:
                    notes.append(f"A single repeat booking failed ({exc}); booking day by day instead.")
        elif otc and len(todo) > 1:
            notes.append("Touchdown Centre: booking each day separately (repeat bookings are not allowed there).")
        for d in todo:
            try:
                desk = pick(self.available(floors, time_id, [d]), wanted, favs)
                if not desk:
                    failed.append(f"{d}: no free desk")
                    continue
                self._reserve(desk, time_id, [d])
                booked.append((d, desk))
            except EwrsError as exc:
                failed.append(f"{d}: {exc}")
        return self._report(building, floors, time_id, booked, failed, notes, wanted)

    def _report(self, building, floors, time_id, booked, failed, notes, wanted):
        lines = []
        if booked:
            confirmed = {(_day(r["date"]), r["workstationId"]) for r in self.reservations()}
            lines.append(f"Booked in EWRS ({building['name']}, {TIME_NAMES[time_id]}):")
            for d, desk in booked:
                ok = "confirmed in My Bookings" if (d, desk["id"]) in confirmed else "not yet showing in My Bookings"
                lines.append(f"- {d:%a %Y-%m-%d}: desk {desk['number'].strip()}, "
                             f"{next((f['name'] for f in floors if f['id'] == desk['floorId']), '')} ({ok})")
            if wanted and any(_desk_key(desk["number"]) != _desk_key(wanted) for _, desk in booked):
                lines.append(f"Desk {wanted} was not free on every day, so another desk was booked where needed.")
            lines.append("EWRS emails a confirmation and adds each booking to your Outlook calendar. "
                         "Check in from My Bookings on the day, on the office network.")
        else:
            lines.append("Nothing was booked.")
        if failed:
            lines.append("Not booked: " + "; ".join(failed))
        return "\n".join(lines + notes)

    def cancel(self, action):
        wanted = {date.fromisoformat(d) for d in action.get("dates") or []}
        time_id = TIMES.get(str(action.get("time") or "").lower())
        if action.get("start"):
            wanted |= set(expand(action)[0])
        mine = [r for r in self.reservations() if _day(r["date"]) in wanted
                and (not time_id or r.get("reservationTimeSlotId") in (0, time_id))]
        if not mine:
            return "No EWRS bookings on " + ", ".join(map(str, sorted(wanted))) + ". Nothing was cancelled."
        can = [r for r in mine if r.get("canCancel")]
        cannot = [r for r in mine if not r.get("canCancel")]
        if can:
            self.call("POST", "reservation/bulk-cancel", {"reservationIds": [r["id"] for r in can]})
        left = {r["id"] for r in self.reservations()}
        lines = [f"Cancelled ({'confirmed' if r['id'] not in left else 'still listed, check EWRS'}):{self._line(r)[1:]}"
                 for r in can]
        lines += [f"Cannot cancel (checked in or started):{self._line(r)[1:]}" for r in cannot]
        return "\n".join(lines)

    def check(self, op):
        today = [r for r in self.reservations() if _day(r["date"]) == date.today()]
        flag, path = ("canCheckIn", "checkin") if op == "checkin" else ("canCheckOut", "checkout")
        ready = [r for r in today if r.get(flag)]
        if not ready:
            return ("No booking today that can be " + ("checked in" if op == "checkin" else "checked out") + ".\n"
                    + ("\n".join(self._line(r) for r in today) or "You have no desk booked today."))
        out = []
        for r in ready:
            try:
                self.call("PATCH", f"reservation/{path}/{r['id']}")
                out.append(f"{'Checked in' if op == 'checkin' else 'Checked out'}:{self._line(r)[1:]}")
            except EwrsError as exc:
                hint = (" Check-in only works on the office network: disconnect GlobalProtect, then try again."
                        if op == "checkin" else "")
                out.append(f"Could not {op.replace('check', 'check ')} desk "
                           f"{(r.get('workstation') or {}).get('number', '').strip()}: {exc}.{hint}")
        return "\n".join(out)


def run(action, chat):
    try:
        return Ewrs(chat).run(action)
    except EwrsError as exc:
        return str(exc)


def _check():
    assert js_date_string(date(2026, 12, 3)) == "Thu Dec 03 2026"
    assert js_json_date(date(2026, 12, 3)).startswith("2026-12-03T0") and js_json_date(date(2026, 12, 3)).endswith(".000Z")
    assert day_mask([date(2026, 12, 7), date(2026, 12, 9)]) == 2 | 8  # Monday, Wednesday
    today = date(2026, 12, 2)
    got, notes = expand({"start": "2026-12-01", "end": "2026-12-08"}, today)
    assert got == [date(2026, 12, d) for d in (2, 3, 4, 7, 8)] and len(notes) == 1, (got, notes)
    got, _ = expand({"start": "2026-12-07", "end": "2026-12-18", "days": ["monday", "wednesday"]}, today)
    assert got == [date(2026, 12, d) for d in (7, 9, 14, 16)], got
    got, notes = expand({"dates": ["2026-12-05", "2026-12-04"]}, today)
    assert got == [date(2026, 12, 4)] and "weekends" in notes[0]
    assert expand({"when": "tomorrow"}, today)[0] == [date(2026, 12, 3)]
    assert expand({"when": "next_week", "days": ["tuesday", "thursday"]}, today)[0] == [
        date(2026, 12, 8), date(2026, 12, 10)]
    assert expand({"when": "this_week"}, today)[0] == [date(2026, 12, d) for d in (2, 3, 4)]
    assert window_days(False, datetime(2026, 12, 2, 10)) == 28 and window_days(True, datetime(2026, 12, 2, 16)) == 8
    places = [{"id": 8, "name": "222 Jarvis Street, Toronto"}, {"id": 1, "name": "5775 Yonge St. Toronto"}]
    assert _match("jarvis", places)[0]["id"] == 8 and _match("8", places)[0]["id"] == 8 and not _match("bay", places)
    desks = [{"id": 1, "number": "WS-2B038 "}, {"id": 2, "number": "H2-02"}]
    assert pick(desks, "ws-2b038")["id"] == 1 and pick(desks, None, [2])["id"] == 2 and pick(desks)["id"] == 1
    assert pick([], "x") is None
    print("ewrs ok")


if __name__ == "__main__":
    _check()
