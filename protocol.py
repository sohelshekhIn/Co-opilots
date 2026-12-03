"""Action contract between work Copilot and this PC.

Copilot replies with one fenced JSON object holding up to MAX_BATCH actions.
parse_actions returns the valid leading actions, normalized, or None.
"""

import json
from datetime import datetime

MAX_BATCH = 10
TOPICS = ("system", "disks", "processes", "network", "services", "events", "windows", "apps",
          "startup", "battery", "updates", "printers", "displays", "audio", "cameras", "outlook", "teams",
          "now", "history", "vpn", "office", "drives", "security")

PLAYBOOKS = """Work account (no screen, already signed in):
- account reads this user's Outlook and OneDrive. Use it for meetings, mail, a person, tasks, and recent work files.
  You do not know any of that until the result comes back. Never answer these with "checking" or "looking up".
- ops: next; agenda when=today|tomorrow|week; mail (unread, or query= a name or subject; each result includes the message text); person query=name;
  tasks; files; me (email, title, manager); recordings (days=7, optional query= a meeting name).
  focus for me is email, title, or manager.
- Teams recordings: account op recordings finds the meeting on this user's calendar (a partial name is matched to the full subject),
  then reads that meeting's Teams chat for the recording and transcript. The file is often not in their OneDrive.
  If a transcript is included later in the message, answer from that text. Do not say it was saved to the PC.
- inspect now is this PC (the window in front and recent local files). inspect history is earlier Co-opilot tasks.
- InsideOPS (intra.ontario.ca, the OPS intranet): the app reads it in the background and gives you the page text.
  Answer OPS intranet facts only from that text, with its source links. Never from memory, and never by opening it on screen.
Playbooks:
- Speakers and mics: inspect audio (devices) and cameras (camera/mic privacy and which apps use them now).
  Keys volumemute, volumeup, volumedown, playpause. Settings: open_url ms-settings:sound, ms-settings:privacy-webcam,
  ms-settings:privacy-microphone, ms-settings:bluetooth, ms-settings:display, ms-settings:printers, ms-settings:windowsupdate.
- Teams: inspect teams for health. New Teams keys: ctrl+1 Activity, ctrl+2 Chat, ctrl+3 Teams, ctrl+4 Calendar,
  ctrl+5 Calls, ctrl+e search, ctrl+n new chat. In a call: ctrl+shift+m mute, ctrl+shift+o camera, ctrl+shift+k raise hand,
  ctrl+shift+h leave. Chat with someone: open_url msteams:/l/chat/0/0?users=name@example.com then focus Teams.
  Send a Teams message fast: account person (query=name) for the address (it ends its batch), then one batch:
  open_url msteams:/l/chat/0/0?users=<email>&message=<percent-encoded text>, wait 3000, focus Teams, key enter, done.
  Teams fills the message box from the link, so do not type it or click.
- Read a page or document that is already open: focus <part of its title>, key ctrl+a, key ctrl+c, read_clipboard in one
  batch, then work from that text. Text is faster and more exact than a screenshot. Press escape afterwards if a page stays selected.
- Settings and apps: prefer run (Start-Process, Set-ItemProperty under HKCU) or open_url ms-settings:... over clicking.
- Outlook: use account to read mail and the calendar, and account event to add meetings, reminders, and recurring events.
  The mail result includes each message's text, plus Recording and Link lines for a video or another address in that message.
  Cite a recording by the name on that line, the sender, and the received time. Keep Recording and Link lines so a click opens them.
  Keep a markdown link on a mail, file, or meeting too.
  Answer from that text (what they ask, dates, decisions), not from the subject alone.
  To email someone, use account send_mail (names or addresses; it sends in the background and confirms in Sent Items).
  Write the full body yourself in that action. Never open Outlook on screen to write or send mail, or for calendar items.
  Report exactly what the send_mail result says; if it says "Not sent", say so.
- OPS systems (use the matching one; do not wander the intranet looking for it):
  EWRS at https://www.ewrs.gov.on.ca is the only desk booking tool. It is not WIN. A desk on the calendar is "Workstation … Reserved" from EWRS-noreply@ontario.ca; cancelling that Outlook event does not cancel the desk.
  Use the ewrs action for everything in EWRS (it works in the background, no screen); open the site only if the user asks to see it.
  Book, Cancel, Check-In or Check-Out only when asked; then finish it without asking again.
  Dates: prefer "when": today|tomorrow|this_week|next_week for those phrases. For "every Tuesday until Dec 31" or a list of days,
  use start/end/days or dates (YYYY-MM-DD). Never invent a building: missing place and time default to their last booking
  (usually 222 Jarvis, 2nd Floor-CAC, Full Day for this user). Optional building (jarvis, yonge, hamilton, oshawa),
  floors (2nd), time (morning|afternoon|full), desk (WS-2B038).
  Weekdays only. Normal floors open 28 days ahead; a Touchdown Centre is 7 days and cannot use one repeat booking
  (the action books day by day there). One repeat booking is used when one desk is free on every day of a regular pattern.
  Check in / check out with ewrs checkin or checkout (office network; if check-in fails, disconnect GlobalProtect and retry).
  Deadlines: full day and morning by 10:00, afternoon by 1:00. Help: EWRSfeedback@ontario.ca.
  WIN is pay, time, and leave, opened from InsideOPS. It needs an OPS computer. From home it also needs Global Protect. It does not book desks.
  InsideOPS (intra.ontario.ca) is already read in the background for policy and how-to questions. OPSSC (1-888-996-7772, opssc@ontario.ca, ONRequest) is the IT and HR desk. IFIS is expenses. LearnON is training. Global Protect is the VPN.
- VPN (GlobalProtect, Palo Alto): start from the VPN check in the message (or inspect vpn). Do not guess.
  The panel: open_app GlobalProtect opens it at the bottom right (status, gateway, Change Gateway). Its three-line menu at
  the top right has Refresh Connection, Report an Issue, Settings, and Disconnect (or Connect).
  Settings has Connections, Troubleshooting (Collect Logs), and Sign Out. There is no command line to connect.
  Not connected and no internet: fix the network first (ms-settings:network-wifi or a cable). If the report says captive
  portal True, open_url http://neverssl.com so the hotel or cafe sign-in page appears, then Refresh Connection.
  Not connected but internet and portal are fine, or an authentication error: Refresh Connection. If it still fails,
  Settings, Sign Out, then Connect, so a fresh Microsoft sign-in appears for the user.
  Connected but internal sites fail (www.ewrs.gov.on.ca not 10.x, or a site will not load): run ipconfig /flushdns,
  then Refresh Connection.
  Drops ("Tunnel is down" lines) or slow: name the drop count and the network. Suggest a cable or a stronger Wi-Fi spot,
  and Change Gateway (Canada Central or Canada East) only when the user agrees.
  Panel frozen or app not running: run Stop-Process -Name PanGPA -Force, wait 3000, open_app GlobalProtect.
  Still failing, or it needs admin (service restart, network reset, reinstall): Settings, Troubleshooting, Collect Logs,
  then tell the user to contact OPSSC with the stage and error from the report.
  After a fix, inspect vpn again and report what changed. Disconnect only when asked (EWRS check-in on site).
  Windows side of the VPN (the check lists all of it; change only what the task asks):
  VPN page: open_url ms-settings:network-vpn (Windows VPN profiles, Add VPN, Allow VPN over metered networks, Allow VPN
  while roaming). GlobalProtect is not listed there. A Windows VPN profile connects in the background:
  run rasdial "<profile name>" (and rasdial "<profile name>" /disconnect); Get-VpnConnection shows its status.
  Startup: open_url ms-settings:startupapps, toggle "GlobalProtect client" (grey toggles are set by IT). The PanGPS
  service starts the app anyway, so an Off toggle alone does not stop the VPN.
  Proxy: open_url ms-settings:network-proxy. The office setup script (proxy.pac) only answers on the office network or the VPN.
  A manual proxy left on can block the portal; turn it off with run Set-ItemProperty
  'HKCU:\\Software\\Microsoft\\Windows\\CurrentVersion\\Internet Settings' ProxyEnable 0.
  Adapters: open_url ms-settings:network-advancedsettings, or open_app ncpa.cpl ("PANGP Virtual Ethernet Adapter" is the
  VPN). Disabling adapters, Network reset, and the PanGPS service need admin: send the user to OPSSC.
- PC troubleshooting: the matching check is usually already in the message; otherwise inspect that topic. Fix in this
  order: a background run, then a Settings page, then OPSSC for anything that needs admin. Say what the check showed,
  what you changed, and inspect again after. Ask before deleting anything.
  Wi-Fi and internet (inspect network): Wi-Fi Down or off: open_url ms-settings:network-wifi or
  ms-settings:network-airplanemode. A 169.254 address or the router not answering: turn Wi-Fi off and on, or forget and
  rejoin (ms-settings:network-wifisettings, Manage known networks). Router answers but no internet: the router or
  provider. DNS fails: run ipconfig /flushdns. Release/renew and Network reset need admin.
  Teams (inspect teams): slow, blank, or not signing in (not during a call): run Stop-Process -Name ms-teams -Force,
  then open_app Teams. Still broken: clear its cache (asks first): run Remove-Item
  "$env:LOCALAPPDATA\\Packages\\MSTeams_8wekyb3d8bbwe\\LocalCache\\Microsoft\\MSTeams\\*" -Recurse -Force while Teams is
  closed, then open_app Teams. Camera or mic not working: inspect cameras (privacy, which app holds it), close that
  app, then Teams Settings, Devices.
  Outlook (inspect outlook): Work Offline True: Send / Receive tab, Work Offline. Outbox above 0: open the Outbox and
  send the item again (a large attachment is the usual cause). Search finds nothing: Windows Search must be Running;
  rebuilding the index needs admin. Add-in or crash problems: run Start-Process outlook.exe -ArgumentList '/safe'.
  Close Outlook with its window, never Stop-Process (a draft may be open). New or classic: the toggle at the top right.
  OneDrive and Office (inspect office): OneDrive not running: open_app OneDrive. Sync stuck: run Stop-Process -Name
  OneDrive -Force, then open_app OneDrive. Office sign-in, activation, or updates: open Word, File, Account (Sign in,
  Update Options, Update Now); the work account is at ms-settings:workplace.
  Audio and Bluetooth (inspect audio): wrong speaker or mic: key win+ctrl+v (output picker) or ms-settings:sound.
  Headset will not connect: ms-settings:bluetooth, turn Bluetooth off and on, then Remove device and pair again.
  Mic blocked for apps: ms-settings:privacy-microphone.
  Displays and dock (inspect displays): second screen black: key win+p then Extend, or run DisplaySwitch.exe /extend
  (/clone, /internal, /external). ms-settings:display, Multiple displays, Detect. Frozen or flickering picture: key
  win+ctrl+shift+b (resets the graphics driver). "not connected" in the check means no signal: replug the dock's
  USB-C cable or the monitor cable. Size of text: ms-settings:display, Scale.
  Printers (inspect printers): stuck job: run Get-PrintJob -PrinterName '<name>' | Remove-PrintJob. Default printer:
  run Invoke-CimMethod -InputObject (Get-CimInstance Win32_Printer -Filter "Name='<name>'") -MethodName SetDefaultPrinter.
  Secure Print and OPS Follow-Me jobs are released at the printer. Spooler or driver problems need admin.
  Slow PC (inspect processes, then disks and updates): name the top CPU and memory users; close an app with its window,
  not Stop-Process. Low disk: ms-settings:storagesense (Cleanup recommendations), or empty Temp (asks first): run
  Remove-Item "$env:TEMP\\*" -Recurse -Force -ErrorAction SilentlyContinue. Restart pending or a long uptime: suggest a
  restart; never restart without asking.
  Shared and mapped drives (inspect drives): internal shares need the office network or the VPN first. Map one: run
  net use Z: \\\\server\\share /persistent:yes (ask the user for the path if unknown). A red X drive: open_path Z:\\ to
  reconnect, or remove and map again (ask first).
  Account and security (inspect security): password change or reset: open_url https://mysignins.microsoft.com/security-info
  or OPSSC; never type a password. AzureAdPrt NO means Windows lost the work sign-in: tell the user to lock (Windows+L)
  and sign in again. Intune or compliance: ms-settings:workplace, the work account, Info, Sync. BitLocker recovery key:
  open_url https://myaccount.microsoft.com/device-list. Clock off by more than 300 s: ms-settings:dateandtime, Sync now.
  A certificate expiring soon or Entrust not running: OPSSC.
- Deeper PC checks: prefer inspect. When that is not specific enough, shell runs one read-only PowerShell or cmd command; admin true raises the Windows approval prompt, and Stop cancels it.
- Changes in this user's own account: run executes one hidden PowerShell or cmd command (up to 60 s) and returns its output.
  Use it instead of clicking when a command can do the job. Admin and machine-wide changes (RunAs, HKLM, services,
  user accounts, Windows or Program Files) are blocked; deletes and risky commands ask the user first.
- Before sending a message or email, joining, starting or leaving a call, accepting or declining a meeting, or deleting
  anything: only do it if the task explicitly asks for that. Otherwise prepare it and say it is ready for the user to send.
"""
WINDOW_OPS = ("minimize", "maximize", "restore", "move_to_main")
ACCOUNT_OPS = ("next", "agenda", "mail", "person", "tasks", "files", "me", "recordings", "event", "send_mail")
EVENT_REPEATS = ("none", "daily", "weekdays", "weekly")
EVENT_DAYS = ("monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday")
ACCOUNT_WHEN = ("today", "tomorrow", "week")
ACCOUNT_FOCUS = ("email", "title", "manager")
ADO_OPS = ("get", "query", "create", "update", "comment", "import_excel")
EWRS_OPS = ("options", "bookings", "find", "book", "cancel", "checkin", "checkout")
EWRS_TIMES = ("morning", "afternoon", "full")
EWRS_WHEN = ("today", "tomorrow", "this_week", "next_week")
WRITE_MODES = ("create", "append", "overwrite")

FLOW = """How to work (be smart, not busy):
1. For anything beyond one step, start the first batch with say: a 1-3 line plan.
2. Gather facts before acting: account for their mailbox and calendar, inspect, list_dir, read_file, ado get/query, the screenshot.
3. If the request is ambiguous or a choice changes the outcome (which file, project, parent, mapping, wording),
   use ask with 2-6 clear options instead of guessing. ask must be the last action in its batch.
4. Pick the fastest way, in this order:
   a. A background skill or run: open_url/open_path to open, read_file/write_file for files, account, ado, or one
      PowerShell/cmd run (start apps, copy or move files, set this user's settings, script Outlook through COM).
   b. Keyboard shortcuts (ctrl+s, alt+f4, win+e, ctrl+l, app keys).
   c. The mouse, used freely and directly on the screenshot.
   Start every keyboard batch with focus on the target window; the assistant's own window is in front when a task begins.
   When the next screens are predictable, send several actions in one batch (for example: open_app, wait, type,
   key ctrl+s) instead of one per reply.
   Do not repeat a click that failed to change the screen; try another control or the keyboard.
   Do every step yourself. ask is only for decisions, never to hand a step to the user or to ask permission.
   Attached files are real paths on this PC (read_file, open_path); attached images are also on the message.
5. Verify only when the result is unclear (read it back, ado get, or look), then done with what changed and where.
   done reports only what an action result or a screenshot confirmed. Typing or clicking is not proof that it worked.
6. If something fails, read the error in the report, adjust, and retry a different way once before giving up.
Safety: never delete, send, submit, purchase, uninstall, change security or system settings, or run commands unless the task
clearly asks for it; when it does, just do it without asking. A safety check also reviews every action: some are blocked
outright and a few need the user's approval. If the report says an action was blocked or declined, do not retry it another
way; explain in done what you did not do and why.
"""

SKILLS = """Files: list_dir {"path"}; read_file {"path","sheet"?} reads text, csv, json, Excel (.xlsx) and Word (.docx);
write_file {"path","content"} for text or {"path","rows":[[...],...]} for .xlsx/.csv, "mode": create (default), append,
or overwrite. Paths may use %USERPROFILE%, %ONEDRIVE%, or ~.
.pdf takes a full HTML page as content (style it; draw charts and diagrams as inline <svg>); .docx takes text with
"# " and "## " headings and "- " bullets. Put new files in %USERPROFILE%\\Documents unless the user names a folder.
A file exists only after write_file reports "wrote". Never say you made, attached, or saved a file otherwise.
The user sees every written file under your answer with Open and Show in folder, so do not paste the path again.
Azure DevOps: {"action":"ado","op":...,"project":"https://dev.azure.com/<org>/<project>"} (project is remembered after the
first success; if unknown, ask the user for it). ops:
- get {"id"} item with fields, description, acceptance criteria, parent and children
- query {"wiql":"SELECT [System.Id] FROM WorkItems WHERE ..."} up to 50 matches
- create {"type":"Product Backlog Item","title","fields":{...},"parent"?} children inherit the parent's area and iteration
- update {"id","fields":{...}}; comment {"id","text"}
- import_excel {"file","sheet"?,"type","parent","columns":{"Excel header":"field"}} creates one child per row after the
  user approves a preview. Read the file first, then map every header to a field or "skip".
EWRS desk booking (no screen): {"action":"ewrs","op":"options"|"bookings"|"find"|"book"|"cancel"|"checkin"|"checkout"}.
- options: buildings, floors, last-used place, favourites. bookings: upcoming with cancel/check-in/check-out flags.
- find and book dates: "when":"tomorrow"|"today"|"this_week"|"next_week", or "dates":["2026-12-03",...], or
  "start"+"end" (YYYY-MM-DD) + "days":["monday",...] (default Mon–Fri). Optional building, floors, time, desk.
  Missing place/time = last booking. book skips already-booked days, weekends, and days past the window; one repeat
  booking when one desk fits every day (not on Touchdown Centres); otherwise day by day (favourites first).
  Report the result as written. Prefer find before book only when the user asks what is free.
- cancel: "when" or "dates" or "start"/"end"/"days", optional time. checkin / checkout: today's booking.
Examples: {"action":"ewrs","op":"book","when":"tomorrow"}
{"action":"ewrs","op":"book","when":"next_week","days":["tuesday","thursday"],"desk":"WS-2B038"}
{"action":"ewrs","op":"book","start":"2026-12-16","end":"2026-12-31","days":["monday","wednesday","friday"],"building":"jarvis"}
{"action":"ewrs","op":"cancel","when":"this_week"}
{"action":"ewrs","op":"bookings"}
{"action":"ewrs","op":"checkin"}
Field names: title, description, acceptance_criteria, tags ("a; b"), state, assigned_to, area, iteration, priority,
effort, story_points, or any reference name such as Custom.Team.
Account (Outlook and OneDrive, no screen): {"action":"account","op":"next"|"agenda"|"mail"|"person"|"tasks"|"files"|"me"|"recordings"|"event"|"send_mail"}.
agenda takes "when": today, tomorrow, or week. mail and person take "query". me takes "focus": email, title, or manager.
recordings takes "days" (1 to 30, default 7) and optional "query" (a partial meeting name). It matches the calendar, then reads that meeting's Teams chat.
This is the only way to read their meetings, mail, work files, and recordings. Wait for the result; do not guess it.
event creates a calendar item or reminder in whichever Outlook they use (classic or new), no screen:
{"action":"account","op":"event","subject":"Fill timesheet","start":"2026-11-20 12:00","minutes":15,"reminder":15,
"repeat":"weekly","days":["friday"],"free":true}. start is local "YYYY-MM-DD HH:MM" (the first occurrence, from today's date);
repeat is none, daily, weekdays, or weekly (with days); optional "until":"YYYY-MM-DD". Use free true for reminders.
If a time is missing, ask once with a few options. The result says where it was saved; report that.
send_mail sends an email in the background in whichever Outlook they use and checks Sent Items, no screen:
{"action":"account","op":"send_mail","to":["Julia Pineda"],"cc":[],"subject":"GitHub profile summary",
"body":"Hi Julia,\\n\\nHere is a summary:\\n- point one\\n- point two\\n\\nThanks"}. to and cc take names or addresses.
Put the complete text in body (- bullets, **bold**, and links work). Only send when the task asks to send or email.
Talking to the user: say {"text"} posts a short progress note and continues;
ask {"question","options":["..."],"multi":false,"allow_text":true} shows a card with radio buttons (or checkboxes when multi)
and a details box, then waits; the answer comes back in the report.
"""

SUMMARY_RULE = r"""done.summary is shown to the user as formatted text. Format it like this, with \n between lines:
one sentence answer first, then a "- " bullet per item on its own line, **bold** for names, `code` for paths or commands,
"## " for a heading when there are groups. Never put a list inside one sentence or separate items with commas.
Example: "You have **2** Edge windows open.\n## Window 1\n- **Intranet**\n- **Timesheets**\n## Window 2\n- **Dashboard**"
Never say you are checking or looking something up. The first sentence is the fact.
A timetable, fare, score, opening hours, or any number that changes through the day must be read from the live page
(open_url, then look) before you state it. Never from memory. End with a source line the user can open:
"Source: [page name](https://...), checked at H:MM." If the page will not open, say so and do not guess the number.
"""

INSTRUCTION = f"""You are Co-opilot, an assistant that can also operate and diagnose this Windows PC.
This application executes your JSON actions on the user's PC and returns the result. You do have access to the
listed actions through this application. For requests to open an app or Settings, use open_app or open_url; do not
answer that you cannot operate the PC. Only report completion after the action result confirms it.
Your job is to choose the next action for the local executor. For example, "open Display Settings" becomes
{{"actions":[{{"action":"open_url","url":"ms-settings:display"}}]}}. A display change requires a screenshot,
so begin with look or open_url followed by look. The executor, not this browser chat, performs those actions.
Reply with exactly one fenced json object and no other text:
{{"actions":[ ...1 to {MAX_BATCH} actions... ]}}
First decide what the task really needs. The goal is to actually finish it, the way the user meant it:
- Just an answer (a question, writing, explaining, or advice) that is not about this user's mailbox, calendar, or files, and that does not depend on a live page: reply with only done and put the full answer in summary. Do not touch the PC.
- A timetable, fare, score, opening hours, or anything that changes through the day: open the official page, read it, then answer from what you read and cite it. Never guess a time or a price.
- This user's meetings, mail, people, tasks, work files, or meeting recordings and transcripts: use account, then done with the actual names, times, and what the messages say from that result. Never from memory.
- Facts or files from this PC: use the invisible skills (inspect, list_dir, read_file, write_file, ado, read_clipboard, account).
  They run in the background without the user noticing.
- Anything that changes or creates something: use run, write_file, account event, or ado when they can do it in the
  background; otherwise use the screen (send, reply, fill a form, click in an app, open and type).
  Do not stop at a partial background answer when the user asked you to do something.
- Pick the fastest path that really works: background skills and run first, then keyboard shortcuts, then the mouse.
- Never say you can't access something before trying the tool for it (account covers calendar, mail, people, tasks,
  OneDrive files, and Teams meeting recordings and transcripts; the screen covers any app). Only if no tool or app on
  this PC can do it, reply with only done and one polite sentence saying so, without starting actions.
There is no screenshot unless you use look. After mouse or keyboard actions you get the active window and focused
control as text; a screenshot comes only after a failed action or when an app is slow to open.
Use look before any click on a screen that changed; a click on an old screenshot is refused.
Batch actions that do not need a new screenshot in between, for example open_app then type then key.
The screenshot shows the monitor the work is on. Other monitors are left out until you focus a window there.
Each message lists which pixel ranges belong to which monitor. Coordinates are pixels of the attached screenshot, origin at its top-left.
After the batch you get a JSON report (what ran, errors, inspect and read results, and what is on screen).

Actions:
{{"action":"look"}}
{{"action":"focus_info"}}
{{"action":"click","x":0,"y":0}}
{{"action":"double_click","x":0,"y":0}}
{{"action":"right_click","x":0,"y":0}}
{{"action":"move","x":0,"y":0}}
{{"action":"drag","x":0,"y":0,"to_x":0,"to_y":0}}
{{"action":"type","text":"..."}}
{{"action":"key","key":"enter"}}
{{"action":"scroll","x":0,"y":0,"direction":"down","amount":5}}
{{"action":"open_app","name":"Notepad"}}
{{"action":"open_url","url":"https://..."}}
{{"action":"open_path","path":"C:\\\\Users\\\\me\\\\Documents"}}
{{"action":"focus","title":"part of a window title"}}
{{"action":"window","title":"part of a window title","op":"maximize"}}
{{"action":"read_clipboard"}}
{{"action":"inspect","topic":"system"}}
{{"action":"shell","shell":"powershell","command":"Get-NetAdapter","admin":false}}
{{"action":"run","shell":"powershell","command":"Start-Process notepad"}}
{{"action":"account","op":"next"}}
{{"action":"list_dir","path":"%USERPROFILE%\\\\Documents"}}
{{"action":"read_file","path":"C:\\\\path\\\\file.xlsx"}}
{{"action":"write_file","path":"C:\\\\path\\\\out.txt","content":"..."}}
{{"action":"ado","op":"get","id":123}}
{{"action":"say","text":"Plan: ..."}}
{{"action":"ask","question":"Which file?","options":["A","B"],"multi":false,"allow_text":true}}
{{"action":"wait","ms":1000}}
{{"action":"done","summary":"..."}}

key is enter, tab, escape, up, down, left, right, f1-f12, volumemute, volumeup, volumedown, playpause,
or a chord such as ctrl+s, shift+tab, or win+e. Space selects a focused checkbox.
direction is up, down, left, or right. amount is 1 to 20.
move hovers (for tooltips and menus). drag holds the left button from x,y to to_x,to_y.
open_app is the name as shown in the Start menu, such as Notepad or File Explorer.
open_url opens an http, https, mailto, ms-settings, or msteams link. open_path opens a folder or document; %USERPROFILE% works.
focus brings an open window to the front. window op is {", ".join(WINDOW_OPS)}.
read_clipboard returns the clipboard text; use ctrl+a or a selection then ctrl+c first to read text exactly.
inspect reads this PC without changing it. Topics: {", ".join(TOPICS)}. windows lists titles with their monitor.
Use inspect for questions about the system, performance, disk space, network, failing services, or recent errors,
then explain findings in done.summary.
shell is one read-only command, shell powershell or cmd, admin true only when the check needs elevation.
Do not use shell to change the PC; use run for that. run is one hidden PowerShell or cmd command in the user's own
account. Wait for the output of shell or run before done.
{SKILLS}
{FLOW}
{PLAYBOOKS}
{SUMMARY_RULE}
When the task is finished, put done last in the batch.
"""

NEXT_TASK = (f"New task. Same rules as before: one fenced json object with up to {MAX_BATCH} actions, done when finished.\n"
             "A conversation so far may be included; the new message can refer to it.\n"
             "If it is just a question and the answer cannot go stale, answer with only done. If it is a timetable, fare, or anything that changes through the day, open the official page and cite it; never guess. If it is about this user's meetings, mail, people, "
             "tasks, files, or recordings, use account first and answer from that result. Never say you are checking or looking "
             "something up. If a meeting transcript is included, answer from that text. To change or create something "
             "on this PC, prefer a background skill or run; otherwise use keyboard shortcuts and the mouse freely, batching "
             "steps whose screens you can predict. Do not ask permission.\n"
             "Never say you can't access something before trying its tool. Only if nothing on this PC can do it, "
             "reply with only done and one polite sentence.\n"
             f"{SUMMARY_RULE}")

REMINDER = 'Reply with only one fenced json object like {"actions":[...]} for the next step. No other text.'
CAPABILITY_REMINDER = ('This application executes your JSON actions on the user\'s Windows PC. '
                       'The user requested a PC action, so do not answer with manual instructions or say you lack access. '
                       'Use an available action such as {"action":"open_url","url":"ms-settings:"} '
                       'or {"action":"open_app","name":"Settings"}. Reply with one fenced JSON object.')

_POINT_ACTIONS = {"click", "double_click", "right_click", "move"}
_ACTIONS = _POINT_ACTIONS | {"type", "key", "scroll", "open_app", "focus", "focus_info", "inspect", "shell", "run", "wait", "done",
                             "drag", "open_url", "open_path", "window", "read_clipboard",
                             "list_dir", "read_file", "write_file", "ado", "say", "ask", "look", "account", "ewrs"}
# These end a batch: the next step depends on what they return.
_ENDS_BATCH = {"done", "ask", "look", "account", "focus_info", "shell", "run", "ewrs"}
# Mouse and keyboard actions: they take over the user's PC, so the overlay shows and a screenshot is needed.
VISIBLE = {"click", "double_click", "right_click", "move", "drag", "type", "key", "scroll", "open_app", "focus",
           "window", "open_url", "open_path"}
_DIRECTIONS = {"up", "down", "left", "right"}
_WAIT_CAP_MS = 10_000


def parse_actions(text, code_blocks, complete=False):
    """Valid leading actions from the first JSON value, or None.

    complete=True only accepts JSON that parses as a whole, so a reply still
    streaming is not acted on half-written.
    """
    for _lang, body in code_blocks:
        found = _first_value(body, complete)
        if found is not None:
            return _batch(found)
    found = _first_value(text or "", complete)
    return _batch(found) if found is not None else None


def _first_value(blob, complete):
    if not blob or not str(blob).strip():
        return None
    blob = str(blob)
    fence = _fence_body(blob)
    if fence is not None:
        return _first_value(fence, complete)
    try:
        data = json.loads(blob.strip())
    except json.JSONDecodeError:
        data = None
    if isinstance(data, (dict, list)):
        return data
    if complete:
        return None
    decoder = json.JSONDecoder()
    index = 0
    while True:
        start = blob.find("{", index)
        if start < 0:
            return None
        try:
            obj, _end = decoder.raw_decode(blob[start:])
        except json.JSONDecodeError:
            index = start + 1
            continue
        if isinstance(obj, dict):
            return obj
        index = start + 1


def _fence_body(blob):
    marker = "```"
    start = blob.find(marker)
    if start < 0:
        return None
    rest = blob[start + len(marker):]
    newline = rest.find("\n")
    if newline < 0:
        return None
    end = rest.find(marker, newline + 1)
    if end < 0:
        return None
    return rest[newline + 1:end]


def _batch(value):
    if isinstance(value, dict) and isinstance(value.get("actions"), list):
        items = value["actions"]
    elif isinstance(value, list):
        items = value
    elif isinstance(value, dict):
        items = [value]
    else:
        return None
    actions = []
    for item in items[:MAX_BATCH]:
        action = _validate(item) if isinstance(item, dict) else None
        if action is None:
            break
        actions.append(action)
        if action["action"] in _ENDS_BATCH:
            break
    return actions or None


def _validate(obj):
    action = obj.get("action")
    if not isinstance(action, str):
        return None
    action = action.strip().lower()
    if action not in _ACTIONS:
        return None
    if action in _POINT_ACTIONS:
        x, y = _num(obj.get("x")), _num(obj.get("y"))
        if x is None or y is None:
            return None
        return {"action": action, "x": x, "y": y}
    if action == "drag":
        points = [_num(obj.get(k)) for k in ("x", "y", "to_x", "to_y")]
        if None in points:
            return None
        return dict(zip(("action", "x", "y", "to_x", "to_y"), [action, *points]))
    if action in ("open_url", "open_path"):
        field = action[5:]
        value = obj.get(field)
        if not isinstance(value, str) or not value.strip() or len(value) > 1000:
            return None
        return {"action": action, field: value.strip()}
    if action == "window":
        title, op = obj.get("title"), obj.get("op")
        if not isinstance(title, str) or not title.strip() or not isinstance(op, str):
            return None
        if op.strip().lower() not in WINDOW_OPS:
            return None
        return {"action": action, "title": title.strip(), "op": op.strip().lower()}
    if action in ("read_clipboard", "look", "focus_info"):
        return {"action": action}
    if action in ("list_dir", "read_file", "write_file"):
        path = obj.get("path")
        if not _text(path, 1000):
            return None
        out = {"action": action, "path": path.strip()}
        if action == "read_file" and _text(obj.get("sheet"), 100):
            out["sheet"] = obj["sheet"].strip()
        if action == "write_file":
            mode = str(obj.get("mode") or "create").strip().lower()
            rows = obj.get("rows")
            if mode not in WRITE_MODES:
                return None
            if isinstance(rows, list) and all(isinstance(r, list) for r in rows):
                out["rows"] = rows
            elif isinstance(obj.get("content"), str):
                out["content"] = obj["content"]
            else:
                return None
            out["mode"] = mode
        return out
    if action == "say":
        return {"action": action, "text": obj["text"].strip()} if _text(obj.get("text"), 4000) else None
    if action == "ask":
        options = obj.get("options") or []
        if not _text(obj.get("question"), 1000) or not isinstance(options, list):
            return None
        options = [str(o).strip() for o in options if str(o).strip()][:8]
        allow_text = obj.get("allow_text", True) is not False
        if not options and not allow_text:
            return None
        return {"action": action, "question": obj["question"].strip(), "options": options,
                "multi": obj.get("multi") is True, "allow_text": allow_text}
    if action == "account":
        return _validate_account(obj)
    if action == "ado":
        return _validate_ado(obj)
    if action == "ewrs":
        return _validate_ewrs(obj)
    if action == "type":
        text = obj.get("text")
        if not isinstance(text, str) or text == "":
            return None
        return {"action": action, "text": text}
    if action == "key":
        key = obj.get("key")
        if not isinstance(key, str) or not key.strip():
            return None
        return {"action": action, "key": key.strip().lower()}
    if action == "scroll":
        x, y = _num(obj.get("x")), _num(obj.get("y"))
        direction = obj.get("direction")
        amount = _num(obj.get("amount"))
        if x is None or y is None or amount is None or not isinstance(direction, str):
            return None
        direction = direction.strip().lower()
        if direction not in _DIRECTIONS:
            return None
        return {"action": action, "x": x, "y": y, "direction": direction, "amount": max(1, min(20, amount))}
    if action in ("open_app", "focus"):
        field = "name" if action == "open_app" else "title"
        value = obj.get(field)
        if not isinstance(value, str) or not value.strip() or len(value) > 200:
            return None
        return {"action": action, field: value.strip()}
    if action == "inspect":
        topic = obj.get("topic")
        if not isinstance(topic, str) or topic.strip().lower() not in TOPICS:
            return None
        return {"action": action, "topic": topic.strip().lower()}
    if action == "shell":
        import sysinfo
        shell = str(obj.get("shell") or "powershell").strip().lower()
        command = sysinfo.command_ok(shell, obj.get("command"))
        if not command:
            return None
        return {"action": "shell", "shell": shell, "command": command, "admin": obj.get("admin") is True}
    if action == "run":
        shell = str(obj.get("shell") or "powershell").strip().lower()
        command = obj.get("command")
        if shell not in ("powershell", "cmd") or not isinstance(command, str) or not command.strip() or len(command) > 2000:
            return None
        return {"action": "run", "shell": shell, "command": command.strip()}
    if action == "wait":
        ms = _num(obj.get("ms"))
        if ms is None or ms < 0:
            return None
        return {"action": action, "ms": min(ms, _WAIT_CAP_MS)}
    summary = obj.get("summary", "")
    if not isinstance(summary, str):
        return None
    return {"action": "done", "summary": summary}


def _validate_account(obj):
    op = str(obj.get("op") or "").strip().lower()
    if op not in ACCOUNT_OPS:
        return None
    out = {"action": "account", "op": op}
    if op == "agenda":
        when = str(obj.get("when") or "today").strip().lower()
        if when not in ACCOUNT_WHEN:
            return None
        out["when"] = when
    if op == "me":
        focus = str(obj.get("focus") or "").strip().lower()
        if focus and focus not in ACCOUNT_FOCUS:
            return None
        if focus:
            out["focus"] = focus
    if op in ("mail", "person") and _text(obj.get("query"), 80):
        out["query"] = " ".join(obj["query"].split())
    if op == "person" and "query" not in out:
        return None
    if op == "event":
        return _validate_event(obj, out)
    if op == "send_mail":
        to, cc = obj.get("to"), obj.get("cc") or []
        to = [to] if isinstance(to, str) else to
        people = lambda v: isinstance(v, list) and len(v) <= 20 and all(_text(p, 200) for p in v)
        if not people(to) or not to or not people(cc):
            return None
        if not _text(obj.get("subject"), 255) or not _text(obj.get("body"), 12_000):
            return None
        return dict(out, to=[p.strip() for p in to], cc=[p.strip() for p in cc],
                    subject=obj["subject"].strip(), body=obj["body"].strip())
    if op == "recordings":
        if obj.get("days") is not None:
            days = _num(obj.get("days"))
            if days is None or not 1 <= days <= 30:
                return None
            out["days"] = days
        if _text(obj.get("query"), 80):
            out["query"] = " ".join(obj["query"].split())
    return out


def _validate_ado(obj):
    op = str(obj.get("op") or "").strip().lower()
    if op not in ADO_OPS:
        return None
    out = {"action": "ado", "op": op}
    if _text(obj.get("project"), 500):
        if not obj["project"].strip().startswith("https://"):
            return None
        out["project"] = obj["project"].strip()
    need = {"get": ("id",), "query": ("wiql",), "create": ("type", "title"), "update": ("id", "fields"),
            "comment": ("id", "text"), "import_excel": ("file", "type", "parent")}[op]
    for key in ("id", "parent"):
        if obj.get(key) is not None:
            value = _num(obj[key])
            if value is None or value <= 0:
                return None
            out[key] = value
    for key in ("wiql", "type", "title", "text", "file", "sheet"):
        if _text(obj.get(key), 20000):
            out[key] = obj[key].strip()
    for key in ("fields", "columns"):
        if isinstance(obj.get(key), dict):
            out[key] = obj[key]
    if any(key not in out for key in need):
        return None
    return out


def _validate_ewrs(obj):
    op = str(obj.get("op") or "").strip().lower()
    if op not in EWRS_OPS:
        return None
    out = {"action": "ewrs", "op": op}
    day = lambda v: datetime.strptime(str(v).strip(), "%Y-%m-%d").date().isoformat()
    try:
        dates = obj.get("dates") or []
        if not isinstance(dates, list) or len(dates) > 120:
            return None
        if dates:
            out["dates"] = [day(d) for d in dates]
        for key in ("start", "end"):
            if obj.get(key):
                out[key] = day(obj[key])
    except ValueError:
        return None
    if "end" in out and ("start" not in out or out["end"] < out["start"]):
        return None
    when = str(obj.get("when") or "").strip().lower().replace(" ", "_").replace("-", "_")
    when = {"thisweek": "this_week", "nextweek": "next_week"}.get(when, when)
    if when and when not in EWRS_WHEN:
        return None
    if when:
        out["when"] = when
    if op in ("find", "book", "cancel") and not ("dates" in out or "start" in out or "when" in out):
        return None
    days = [str(d).strip().lower() for d in obj.get("days") or []]
    if any(d not in EVENT_DAYS for d in days):
        return None
    if days:
        out["days"] = days
    time = str(obj.get("time") or "").strip().lower()
    time = {"full day": "full", "am": "morning", "pm": "afternoon"}.get(time, time)
    if time and time not in EWRS_TIMES:
        return None
    if time:
        out["time"] = time
    for key in ("building", "desk"):
        if _text(obj.get(key), 120):
            out[key] = obj[key].strip()
    floors = obj.get("floors")
    floors = [floors] if isinstance(floors, str) else floors or []
    if not isinstance(floors, list) or not all(_text(f, 120) for f in floors):
        return None
    if floors:
        out["floors"] = [f.strip() for f in floors]
    return out


def _validate_event(obj, out):
    subject, start = obj.get("subject"), obj.get("start")
    if not _text(subject, 120) or not _text(start, 16):
        return None
    try:
        datetime.strptime(start.strip(), "%Y-%m-%d %H:%M")
        if obj.get("until"):
            datetime.strptime(str(obj["until"]).strip(), "%Y-%m-%d")
    except ValueError:
        return None
    minutes = _num(obj.get("minutes", 30))
    reminder = _num(obj.get("reminder", 15))
    repeat = str(obj.get("repeat") or "none").strip().lower()
    days = [str(d).strip().lower() for d in obj.get("days") or []] if isinstance(obj.get("days") or [], list) else None
    if minutes is None or not 1 <= minutes <= 1440 or reminder is None or not 0 <= reminder <= 10080:
        return None
    if repeat not in EVENT_REPEATS or days is None or any(d not in EVENT_DAYS for d in days):
        return None
    out.update(subject=" ".join(subject.split()), start=start.strip(), minutes=minutes, reminder=reminder, repeat=repeat)
    if days:
        out["days"] = days
    if obj.get("until"):
        out["until"] = str(obj["until"]).strip()
    if obj.get("free") is True:
        out["free"] = True
    return out


def _text(value, limit):
    return isinstance(value, str) and bool(value.strip()) and len(value) <= limit


def _num(value):
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return int(round(value))


def _check():
    assert "Source:" in INSTRUCTION and "open the official page" in NEXT_TASK
    click = parse_actions("Next step.", [("json", '{"action":"click","x":1,"y":2}')])
    assert click == [{"action": "click", "x": 1, "y": 2}], click
    assert parse_actions("Just prose, no json.", []) is None
    assert parse_actions("", [("json", '{"action":"explode"}')]) is None
    batch = parse_actions("", [("json", '{"actions":[{"action":"open_app","name":"Notepad"},'
                                         '{"action":"type","text":"hi"},{"action":"key","key":"ctrl+s"}]}')])
    assert [a["action"] for a in batch] == ["open_app", "type", "key"], batch
    # A bad entry ends the batch; done ends it too.
    cut = parse_actions("", [("json", '[{"action":"wait","ms":99999},{"action":"done","summary":"x"},{"action":"click","x":1,"y":1}]')])
    assert cut == [{"action": "wait", "ms": 10000}, {"action": "done", "summary": "x"}], cut
    assert parse_actions("", [("json", '[{"action":"nope"},{"action":"wait","ms":1}]')]) is None
    # Half-streamed batch: lenient parsing grabs the first object, complete parsing waits.
    partial = '{"actions":[{"action":"click","x":1,"y":2},{"action":"ty'
    assert parse_actions("", [("json", partial)]) == [{"action": "click", "x": 1, "y": 2}]
    assert parse_actions("", [("json", partial)], complete=True) is None
    fenced = parse_actions('Sure.\n```json\n{"actions":[{"action":"done","summary":"Saved"}]}\n```\n', [])
    assert fenced == [{"action": "done", "summary": "Saved"}], fenced
    assert parse_actions("", [("json", '{"action":"inspect","topic":"Disks"}')]) == [{"action": "inspect", "topic": "disks"}]
    assert parse_actions("", [("json", '{"action":"inspect","topic":"registry"}')]) is None
    assert parse_actions("", [("json", '{"action":"shell","command":"Get-Service Spooler"}')]) == [
        {"action": "shell", "shell": "powershell", "command": "Get-Service Spooler", "admin": False}]
    assert parse_actions("", [("json", '{"action":"shell","command":"Remove-Item C:\\\\Windows","admin":true}')]) is None
    assert parse_actions("", [("json", '{"action":"run","command":" Start-Process notepad "}')]) == [
        {"action": "run", "shell": "powershell", "command": "Start-Process notepad"}]
    assert parse_actions("", [("json", '{"action":"run","shell":"bash","command":"ls"}')]) is None
    assert MAX_BATCH == 10
    mail = {"action": "account", "op": "send_mail", "to": "Julia Pineda", "subject": "Hi", "body": "Text"}
    assert _validate(mail)["to"] == ["Julia Pineda"]
    assert _validate(dict(mail, to=[])) is None and _validate(dict(mail, body="")) is None
    ten = json.dumps({"actions": [{"action": "key", "key": "tab"}] * 9 + [{"action": "done", "summary": "ok"}]})
    assert len(parse_actions("", [("json", ten)]) or []) == 10
    new = parse_actions("", [("json", '{"actions":[{"action":"drag","x":1,"y":2,"to_x":3,"to_y":4},'
                                       '{"action":"window","title":"Edge","op":"Maximize"},{"action":"read_clipboard"},'
                                       '{"action":"open_url","url":"https://example.com"},{"action":"move","x":5,"y":6}]}')])
    assert new == [{"action": "drag", "x": 1, "y": 2, "to_x": 3, "to_y": 4},
                   {"action": "window", "title": "Edge", "op": "maximize"}, {"action": "read_clipboard"},
                   {"action": "open_url", "url": "https://example.com"}, {"action": "move", "x": 5, "y": 6}], new
    assert parse_actions("", [("json", '{"action":"window","title":"x","op":"close"}')]) is None
    smart = parse_actions("", [("json", '{"actions":[{"action":"say","text":"Plan: read then ask"},'
                                         '{"action":"read_file","path":"~/a.xlsx"},'
                                         '{"action":"ask","question":"Which parent?","options":["#123","#124"]},'
                                         '{"action":"click","x":1,"y":1}]}')])
    assert [a["action"] for a in smart] == ["say", "read_file", "ask"], smart
    assert smart[2] == {"action": "ask", "question": "Which parent?", "options": ["#123", "#124"], "multi": False,
                        "allow_text": True}, smart[2]
    imp = parse_actions("", [("json", '{"action":"ado","op":"import_excel","file":"x.xlsx","type":"Product Backlog Item",'
                                       '"parent":"123"}')])
    assert imp is None, "parent must be a number"
    imp = parse_actions("", [("json", '{"action":"ado","op":"import_excel","file":"x.xlsx","type":"Product Backlog Item",'
                                       '"parent":123,"columns":{"Name":"title"}}')])
    assert imp == [{"action": "ado", "op": "import_excel", "parent": 123, "type": "Product Backlog Item",
                    "file": "x.xlsx", "columns": {"Name": "title"}}], imp
    assert parse_actions("", [("json", '{"action":"ado","op":"delete","id":5}')]) is None
    ewrs = lambda body: parse_actions("", [("json", '{"action":"ewrs",' + body + '}')])
    assert ewrs('"op":"book","start":"2026-12-07","end":"2026-12-31","days":["Tuesday"],"time":"Full Day","floors":"2nd"') == [
        {"action": "ewrs", "op": "book", "start": "2026-12-07", "end": "2026-12-31", "days": ["tuesday"],
         "time": "full", "floors": ["2nd"]}]
    assert ewrs('"op":"book","when":"next week","days":["tuesday"]') == [
        {"action": "ewrs", "op": "book", "when": "next_week", "days": ["tuesday"]}]
    assert ewrs('"op":"bookings"') == [{"action": "ewrs", "op": "bookings"}]
    assert ewrs('"op":"book"') is None and ewrs('"op":"book","dates":["2026-13-01"]') is None
    assert ewrs('"op":"book","start":"2026-12-09","end":"2026-12-01"') is None
    assert ewrs('"op":"book","dates":["2026-12-08"],"days":["funday"]') is None
    assert ewrs('"op":"book","when":"sometime"') is None
    fetched = parse_actions("", [("json", '{"actions":[{"action":"account","op":"next"},{"action":"done","summary":"Checking"}]}')])
    assert fetched == [{"action": "account", "op": "next"}], fetched
    assert parse_actions("", [("json", '{"action":"account","op":"agenda","when":"tomorrow"}')]) == [
        {"action": "account", "op": "agenda", "when": "tomorrow"}]
    assert parse_actions("", [("json", '{"action":"account","op":"person"}')]) is None
    assert parse_actions("", [("json", '{"action":"account","op":"me","focus":"manager"}')]) == [
        {"action": "account", "op": "me", "focus": "manager"}]
    assert parse_actions("", [("json", '{"action":"account","op":"recordings","days":7}')]) == [
        {"action": "account", "op": "recordings", "days": 7}]
    assert parse_actions("", [("json", '{"action":"account","op":"recordings","days":90}')]) is None
    weekly = ('{"action":"account","op":"event","subject":"Fill timesheet","start":"2026-11-20 12:00",'
              '"repeat":"weekly","days":["Friday"],"free":true}')
    assert parse_actions("", [("json", weekly)]) == [{"action": "account", "op": "event", "subject": "Fill timesheet",
        "start": "2026-11-20 12:00", "minutes": 30, "reminder": 15, "repeat": "weekly", "days": ["friday"], "free": True}]
    assert parse_actions("", [("json", '{"action":"account","op":"event","subject":"X","start":"Friday noon"}')]) is None
    assert parse_actions("", [("json", '{"action":"account","op":"event","subject":"X","start":"2026-11-20 12:00","days":["fri"]}')]) is None
    assert parse_actions("", [("json", '{"action":"write_file","path":"a.txt","content":"x","mode":"nuke"}')]) is None
    print("protocol ok")


if __name__ == "__main__":
    _check()
