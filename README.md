# Co-opilot

A narrow window that sits on the right of your screen, about the width of a notepad. You type a question or a job. It answers with the Microsoft 365 Copilot you already use at work, signed in as you. When the job needs this PC, it can open an app, type, and click. You can see what it is doing the whole time, and you can stop it.

The window is labeled **Copilot Assistant**. The name of the thing is Co-opilot.

It is for anyone at an OPS desk: developers, policy staff, program staff, the person who just wants tomorrow’s meetings before they walk into one. There is no separate AI account and no key to paste in. If you can open Copilot at work, you can use this.

- [What you actually do with it](#what-you-actually-do-with-it)
- [While it is working](#while-it-is-working)
- [How a request moves](#how-a-request-moves)
- [If you have the code open](#if-you-have-the-code-open)

## What you actually do with it

You talk to it the way you would talk to a colleague who can see your calendar and, if you ask, your keyboard.

### Already on the empty window

- What’s on my calendar tomorrow?
- Summarise my unread mail.
- What’s on my to-do list?
- What was decided in my last recorded meeting?
- Why is my PC slow?
- Write a short poem in Notepad.

### The same kind of ask, in your own words

**Your day.** Who is my manager, and what is my title. Find a person, a file you worked on recently, or mail from someone. Put a reminder or a meeting on your calendar.

**Meetings.** Read a Teams recording and transcript from a meeting you were in. Those live in the meeting chat, not in your OneDrive, and that is where it looks.

**The building.** Answer a question from InsideOPS (pay dates, benefits, flexible work, LearnON, OPSSC) by reading the page, then giving you the link. Book a desk in EWRS. It knows the screens. It asks you before Book, Cancel, or Check-In.

**This PC.** Open Settings, Teams, Outlook, or a folder. Change something on screen when you have said what you want changed. Look up an Azure DevOps work item. It asks before it edits one.

**Getting home.** Near the end of the day, if you turned it on in Settings, a Home cell with a rough drive time or the next GO train.

### How an answer is written

Along the top, **Today** can show your next meeting, unread mail, and how much of the day is still free. Clicking a cell asks that question for you.

The first sentence of an answer is the fact. Detail comes after, as short bullets. A timetable, a fare, or a price is read from the live page and cited. If the page will not open, it says so.

## While it is working

### The status line

Under the title, one line is the whole story of a task: getting ready, signing in, ready, working, using the mouse and keyboard, done, stopped, or an error.

### Reading, and doing

Two kinds of work feel different.

**Reading** stays quiet. Calendar, mail, tasks, files, a meeting transcript, the intranet, and “why is this PC slow” happen in the background. Your other windows stay where they are. Outlook does not have to be the thing in front.

**Doing** uses the screen. The panel hides (unless you pinned it), and a translucent cover appears on every monitor with one button: **Stop**. The message on it is literal: leave the mouse and keyboard alone until it is finished.

End it any of these ways:

- Press **Esc**
- Click **Stop**
- Shove the mouse into a corner of the screen

The corner stop is the same safety Windows automation has always had: the pointer in a corner means “hands off.”

### When it needs you

If a choice matters, you get a card: a question, a few options, sometimes a box for your own words, and **Submit** or **Skip**. Skip ends the task. It does not guess and carry on.

These stop for a yes or no first:

- Sending a message or an email
- Deleting something
- Opening a terminal
- Running a check that needs a command

Some of those yeses can apply for the rest of that task only. A few things are refused outright, even if you say yes: wiping a disk, rewriting boot configuration, deleting a Windows folder. A read-only PowerShell check is allowed only after you approve the exact command, and Stop cancels it.

### The rest of the window

**New chat** forgets the conversation. Files it wrote during a task show up under the answer, with Open and Show in folder. `Ctrl+Shift+D` opens a developer log if you want to see each step.

The first time, a browser window comes forward for the normal Microsoft sign-in. You type the password and the code yourself. After that, the chat browser stays out of the way and stays signed in.

## How a request moves

Most questions never become a click.

1. **You press Enter.**
2. **Some sentences never leave the PC.** “Open Settings” and “Open Display Settings” just open. “What’s my next meeting”, “unread mail”, “my tasks”, and “who is my manager” are read from Outlook. A GO question reads today’s published timetable. These come back as an answer and stop there.
3. **InsideOPS is read in the background.** The page is fetched with your existing sign-in, and the answer comes from that text. Desk booking does not go through intranet search. It goes to EWRS on screen, because that is the only desk tool.
4. **Everything else is a task for work Copilot.** The app opens that chat (the slow part, and only on the first task that needs it) and sends your words, plus a short memory of this conversation.

### The loop

Copilot does not touch the PC. It replies with a fenced block of JSON: one to five actions. The app does those actions, writes down what happened, and sends that report back. Copilot looks at the report and sends the next batch.

That repeats until one of these is true:

- Copilot says the task is finished
- You stop it
- It has gone forty rounds and should give up

A batch can be invisible: read this folder, inspect the disk, look up a work item, post a one-line progress note, ask you a question. Or it can be visible: look at the screen, focus a window, press Tab until the right control is focused, then Enter, and only then a click. After it has used the mouse or keyboard, it has to look again before it is allowed to say the task worked.

A task that is only a question (“what does this error mean”, “draft a reply I will send myself”) comes back as an answer. The PC is left alone.

If Copilot shrugs and says it cannot do something before it has tried, it is told once to use the tool that actually covers it: the account for mail and calendar, the screen for any app. If nothing on this PC can do the job, you get one sentence saying so.

```text
you
  │
  ├─ already a known read (calendar, mail, train, "open Settings")
  │     answer, done
  │
  ├─ InsideOPS
  │     read the page in the background, answer with the link
  │
  └─ everything else
        work Copilot  →  up to 5 actions  →  result  →  Copilot again
              │
              ├─ quiet: files, PC health, Azure DevOps, account
              └─ on screen: hide the panel, cover the monitors, Stop is live
                    done, or you stopped it
```

## If you have the code open

Windows only. The panel is `ui.html`, shown in Edge WebView2 through pywebview. The Stop cover is a click-through tkinter window, because the webview cannot sit on top of every monitor and still let you press Stop. There is no local web server. The page does not call out to a font service or a CDN.

### Run it

```bash
pip install -r requirements.txt
python -m playwright install chromium
python app.py
```

Work Copilot runs in Playwright’s Chromium, not in the Edge you use all day. Managed Edge on these PCs refuses the remote-debugging port, so the app keeps its own browser profile and its own sign-in. That window is parked off-screen until a login page needs you.

Word documents also need `python-docx`. It is imported only when a `.docx` is written, and it is not in `requirements.txt` yet. PDFs are printed by Edge itself. Spreadsheets use openpyxl.

### The files

| File | What it is |
| --- | --- |
| `app.py` | The window, settings, status, and the queue of things you typed |
| `ui.html` | The panel: conversation, Today strip, question cards, settings |
| `loop.py` | One task. Decides the path, talks to Copilot, runs each batch |
| `copilot_chat.py` | The signed-in browser. Sends a message, waits for the reply |
| `protocol.py` | The action contract: names, shapes, and the instructions Copilot is given |
| `safety.py` | Before every action: allow, ask, or refuse |
| `desktop.py` | Screenshots, mouse, keyboard, windows, on every monitor |
| `account.py` | Calendar, mail, people, tasks, files, new events. Classic Outlook when it is running, otherwise Outlook on the web |
| `meetings.py` | A meeting on the calendar, then that meeting’s Teams chat, recording, and transcript |
| `insideops.py` | Intranet search and pages, from the site’s own JSON, same sign-in |
| `sysinfo.py` | Read-only facts about this PC. Copilot picks a topic name. The commands are fixed in this file |
| `files.py` | List, read, and write text, CSV, Excel, Word, PDF |
| `ado.py` | Azure DevOps, called from the signed-in browser. No personal access token |
| `commute.py` | The Home cell: a rough drive, or the next GO train, from 45 minutes before the workday ends |

### Where things are saved

| What | Where |
| --- | --- |
| Settings (theme, text size, pin, hide-while-working, Today, commute) | `%APPDATA%\Co-opilot\settings.json` |
| A short history of tasks | `%LOCALAPPDATA%\CoPilotComputerUse\history.jsonl` |
| A meeting transcript | In memory for that chat. Not written to disk. |

The loop is the whole design. Copilot is good at deciding the next step and bad at being trusted with the mouse unsupervised. So it only ever proposes a small batch, the app is the thing that runs it, and a safety check sits on every action before the pointer moves. Forty rounds is the ceiling, on purpose.

Most modules end with a small self-check. `python safety.py` or `python protocol.py` runs that check and prints a line if it passed.
