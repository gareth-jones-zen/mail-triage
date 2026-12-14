# mail-triage

Standing rules for your mail, and advice on your meeting invites. Outlook rules file the noise into folders; mail-triage goes through
those folders, deletes what your rules say is routine, and queues the rest for you to decide, each
email once. **Anything no rule names is queued, never deleted.**

```
mail-triage run          # 4 deleted, 2 new to review
mail-triage list
  1. 2026-11-10  newsletter@vendor.example
     Agentic AI in telco operations: webinar, 3 Dec
     [Vendor webinars]
  2. 2026-11-10  PowerAutomateNoReply@microsoft.com
     Some of your flow(s) have failed
     [Power Automate failure digests] Weekly report (3 failures): 2 request(s) since its last success haven't been picked up
mail-triage delete 1     # mark read, move to Deleted Items
mail-triage keep 2       # off the queue, left in the folder
mail-triage requeue 1    # undo a keep: back on the queue as it was (its number in `kept`; 1.33.0)
mail-triage file 2 --to Inbox/Projects   # move it to a folder, left unread
mail-triage forward 2    # what the forward rule it matches would do; --yes to forward, mark read, file (1.9.0)
mail-triage drafts       # your Drafts folder, numbered; `send-draft <n>` previews one, --yes --seen sends it (1.36.0)
mail-triage deleted      # what the rules deleted since you last cleared the queue, by rule, numbered
mail-triage restore 7    # one of those back to the Inbox: a preview; --yes to move it (1.32.0)
mail-triage summary      # one line for a session briefing: what's queued and deleted (--json: the counts)
mail-triage threads --waiting-on them --json   # your own emails with no reply after 3 working days; reads only (1.44.0)
mail-triage written-since --who "Alex Morgan" --since 2026-11-20 --json   # what someone has sent you since; reads only (1.46.0)
mail-triage capabilities # what this version honours: pause, outbound-guard (1.45.0)
```

It works on Microsoft 365 mail through Microsoft Graph, and runs on Windows (x64).

## Install

Nothing else is needed.

1. Download `mail-triage-<version>-win-x64.zip` from [Releases](https://github.com/gareth-jones-zen/mail-triage/releases).
2. Unzip it to a folder that will stay put, such as `%LOCALAPPDATA%\Programs\mail-triage`. The scheduled task (`autostart`) runs the program from there.
3. Run the commands below from that folder, or add it to your `PATH`.

It holds two programs: `mail-triage.exe`, for a console, and `mail-triage-background.exe`, the same program with no window, which the logon task runs.

**To upgrade while the watcher runs:** rename `mail-triage.exe` and `mail-triage-background.exe` to `.old` (Windows lets you rename a program that's running, but not overwrite it), unzip the new release into the same folder, then run `mail-triage autostart restart`. That stops the watcher, waits for it to exit and starts the new version, keeping the task as it was. Delete the `.old` files afterwards. If the old watcher hasn't exited after 30 seconds, nothing is started and it carries on as it was.

**Add a rule that uses a new check or action only after upgrading:** the running version rejects a check or action it doesn't know.

**It needs Mail.ReadWrite** on Microsoft's "Graph Command Line Tools" app, to mark mail read and
move it. Many organisations need an admin to approve that: the first `sign-in` shows an "Approval
required" screen, where you can ask. A dry run needs only Mail.Read.

## Getting started

```
mail-triage config        # create the settings file and say where it is
mail-triage sign-in       # once: a browser opens to sign in to Microsoft
mail-triage run --dry-run # what it would do; nothing changes
mail-triage run
mail-triage autostart on  # a watcher: at once, then every 15 minutes in working hours
```

A change Task Scheduler refuses (busy, or the task belongs to another copy) is one line, not a stack trace: why, then
"Run `autostart on` again in a minute." where trying again may help, and exit 1 (1.37.1).

## Sharing settings with other tools: `base`

Several tools built on the shared library can keep their common settings in one file, named at the top of each
tool's settings with `base = "base-config.toml"` (relative to the settings file). Then:

- **the base's `[paths]` are variables for this tool's paths**: `ROOT = "%LOCALAPPDATA%/tools"` there lets this file
  say `log_file = "%ROOT%/mail-triage.log"`. They're looked up before the environment;
- **its other settings that this tool knows and doesn't set itself are used**: typically `login_hint`, `tenant` and
  `msal_cache`, and `calendar_months_ahead` (below). This file's own value always wins;
- **a table, such as `[invites]`, applies only if this file has that section too**, and its keys fill in the ones this
  file leaves out.

The loader is background-tools-lib's `PyCompat.BaseSettings`. A missing or unreadable base is a settings error.

**`calendar_months_ahead`** (1.15.0) is a top-level setting, usually kept in the base so the calendar tools look
equally far ahead: how far `[invites]` looks, in months, when `[invites]` gives neither `months_ahead` nor
`days_ahead`. The order is `[invites] months_ahead`, then `[invites] days_ahead`, then `calendar_months_ahead`, then
42 days.

## Settings

`%APPDATA%\mail-triage\config.toml` by default (`--config` or `MAIL_TRIAGE_CONFIG` for another).

```toml
base = "base-config.toml"   # optional: settings shared with other tools
login_hint = "you@example.com"
notify = "new"            # "new": the watcher notifies new emails to review; "errors": only problems

[schedule]                # when the watcher triages (the shared [schedule] settings, below)
every_minutes = 15        # this often...
hours = "07:00-19:00"     # ...between these times, and once at start whatever the time...
days = "Mon-Fri"          # ...on these days

[[folder]]
name = "Newsletters"      # display name, found anywhere in your folder tree
since = "2026-09-17"      # optional: never touch older mail, which you may be keeping (nor, from 1.43.0, does the proposals sweep)

[[folder]]
name = "Inbox"
unmatched = "leave"       # only rules that name this folder act here; nothing else is touched or queued

[[rule]]
name = "Meeting acceptances"
sender = '@example\.com$'
match = '^Accepted: '
action = "delete"
folders = ["Inbox"]       # optional: only in these folders

[[rule]]                  # first match wins, top to bottom
name = "Vendor newsletters"
sender = '@news\.example\.com$'          # regular expression on the sender's address, ignoring case
match = 'newsletter|digest'              # optional: on the subject and preview
action = "delete"                        # delete | review | check | file | handle | forward
# to = 'Inbox/Projects'                 # for file (and forward): the folder, as a path from the top
why = "News, not action."                # say why: it's what keeps a rule list maintainable

[[rule]]
name = "Power Automate failure digests"
sender = 'PowerAutomateNoReply@microsoft\.com'
match = 'flow\(s\) have failed'
action = "check"
check = "flow-failures"

[[flow_check]]
flow = "Weekly report"                   # within the flow's name in the digest
output = '~/OneDrive/Reports/report-*.html'      # what a good run writes
pending = '~/OneDrive/Reports/requests/*.txt'    # optional: what a run consumes

[[rule]]
name = "GitHub Actions failures"
sender = 'notifications@github\.com'
match = '^\[[^\]]+\] Run failed: '
action = "check"
check = "github-runs"                   # needs the GitHub CLI (gh), signed in

[[rule]]                                 # 1.9.0: pass it on, then put it away
name = "Trooli maintenance notices"
sender = 'NetworkMaintenanceChange@trooli\.com'
action = "forward"
forward_to = ["ert@example.com"]         # one or more addresses
comment = "Hi - Trooli's maintenance notice below, for your awareness. Thanks"
to = 'HSuppliers/Trooli/API/Change notifications'   # optional: file it afterwards
# mark_read = true                      # the default for forward (file leaves mail unread)

[[handler]]                              # a command a "handle" rule gives the email to
name = "team-chat-draft"
command = ['python', 'handlers/team-chat-draft.py', 'marketing']
# cwd = '.'                             # relative to this file; default: its folder
then = "delete"                          # once handled: delete | file (with to) | leave | review
# timeout = 120; max_attempts = 4
# attachments = true                    # save the email's file attachments for the handler (1.5.0)

[[handler]]                              # or (1.8.0): save the email and queue a job, run later
name = "marketing-draft"
queue = ['claude-headless', 'job', 'marketing', '--input', '{saved}']   # {saved}: the saved email's path
save_to = '%LOCALAPPDATA%/my-tools/marketing'   # default: handler-saved/<name>, beside handled_file
then = "delete"

[[rule]]
name = "Weekly marketing update"
sender = 'marketing@example\.com'
match = 'Marketing update'
action = "handle"
handler = "team-chat-draft"
```

Write regular expressions in TOML's single-quoted literal strings, so backslashes stay as they
are. `mail-triage which <sender> "<subject>"` says which rule an email would meet, which is the
quickest way to check a new rule. Also: `msal_cache` (share another tool's sign-in), `tenant`,
`queue_file`, `state_file`, `handled_file`, `forwarded_file`, `sent_invites_file`, `unconfirmed_file` (1.30.0),
`kept_file` (1.33.0), `journal_file` (1.33.0, [below](#the-shared-activity-journal-1330)), `log_file`.

**`settle_minutes`** (1.37.0, top level, usually in the base file; default 5, 0 turns it off, at most 60): for this long
after the laptop wakes or you log on, a run that fails with a sign-in, network or file-lock error is logged as held
("settle: held, not notified: ...") and tried again in the watcher's loop after 15 seconds, then every 30 seconds
(`run --scheduled` the same). Only a failure still there once the window has passed counts and notifies, with "(also
failing since 08:44, just after waking)". A held line is the retry working, not a fault. Graph throttling (a 429, or a
503 with a Retry-After) is held the same way (1.37.2): every tool runs at once on a wake, and a 429 means nothing was
done; a write whose answer was lost is still never sent again. A state file another program
has open for a moment is retried for about 5 seconds, and one that still can't be replaced is named in the error.

**Keep each kind of table together**: all the `[[rule]]`s in one run, then the `[[handler]]`s, and so on. The TOML
reader silently drops the tables before a break when one kind is split by another, so since 1.3.1 a file whose
`[[...]]` count doesn't match what was read is refused, saying which.

### `[schedule]`: when the watcher triages (1.16.0)

The shared scheduling settings from background-tools-lib (its README, "[schedule]: the shared scheduling settings"), the
same keys in every tool. mail-triage is a watcher: it starts at logon and keeps running, so `every_minutes` is how often
it triages, and `hours` and `days` when; `daily_at` and `after_unlock_minutes` don't apply. **Defaults:** every 15 minutes,
07:00-19:00, Mon-Fri. The watcher re-reads its settings at each run, so a change takes effect from the next one; no
re-registering is needed. `autostart status` says if the registered task no longer matches the settings.

**Until 1.16.0** these were `every_minutes`, `hours` and `weekdays` at the top level (`weekdays = false` is `days =
"Mon-Sun"`). They're still read, and the watcher logs once at start that they're the old form; a file with both is refused.

### `[leave]`: what counts as your leave and your bank holidays (1.17.0)

The shared leave rules from background-tools-lib (its README, CalendarDays, "`[leave]`: the shared leave settings"),
the same keys calendar-out-of-office, calendar-work-location and meeting-preps read, so they all agree on a day:
`subjects`, `categories`, `min_hours`, `half_day`, `bank_holiday_subjects` and `bank_holiday_categories`. Kept once in a
base file's `[leave]`, with an empty `[leave]` here (a table applies only to a tool that has the section).

mail-triage adds one rule on top: **a half day counts only for what it overlaps.** A half day whose half is known (its
title says AM or PM, or "from PM" / "to AM" on a longer entry) is off for that half (before or after `[one_to_ones]`'
`midday`, 13:00 by default); a few hours marked as leave are off for those hours; one whose half can't be told (People
First's `Holiday (half day) (<job title>)`) is never acted on: invites on it are asked, accepted meetings left alone,
and 1:1s raised. `mail-triage days-off` shows each weekday's verdict and the entry behind it.

A file with neither `[leave]` nor the old settings keeps mail-triage's old defaults (`leave_pattern`'s
`^(\w+ )?(holidays?|annual leave|leave|bank holiday)\b` and the "Holiday" category) under the new rules.

**Until 1.17.0** these were `leave_pattern` in `[invites]` (any length of entry matching it was a whole day off) and
`bank_holiday_categories` in `[invites]` and `[one_to_ones]`. They're still read, as `subjects` and
`bank_holiday_categories` (the two lists must agree), and the watcher logs once that they're the old form; a file with
both forms is refused. `[one_to_ones]` `leave_pattern` stays: it's how your reports' leave entries are named, read with
background-tools-lib's `ReportLeaveTitles`, the titles calendar-team-leave-sync writes.

## How it works, and why

- **Delete** marks the email read and moves it to Deleted Items, so it's recoverable.
- **Review** leaves it where it is and queues it.
- **Your inbox can take a few rules without being triaged.** A folder with `unmatched = "leave"` gets only the rules that name it in `folders`, and mail no rule names is left alone, never queued: tidy the noise (meeting acceptances) without every email becoming a question. A rule with `folders` acts only there; one without acts in every folder except those.
- **File** moves it to the folder in `to` (a path such as `Inbox/Projects`), left unread: for mail you keep but needn't decide on. `deleted` lists what was filed too.
- **Forward (1.9.0)** sends the email on to `forward_to` with `comment` above it (Outlook's Forward), then marks it read (`mark_read`, on by default) and files it to `to` if given. `deleted` lists each one ("forwarded to …"). It needs **Mail.Send** as well as Mail.ReadWrite.
  - **An email is never forwarded twice.** Its internet message ID is written to `forwarded_file` as "sending" before the forward goes, and as "sent" once Graph answers. If the answer is lost (a 5xx, a timeout or a dropped connection, after which the forward may well have gone), the email is queued saying so, to check Sent Items: it's never resent. If the forward went but marking or filing failed, the next run does only those.
  - **`mail-triage forward <n> [--rule NAME] [--yes]`** applies the rule to emails already in the queue, by number or Graph id (`--rule NAME` to name one): for mail queued before its rule existed. It's recorded and taken off the queue the same way. **Without `--yes` it only shows what it would do** (1.28.0): each email (date, sender, subject), the rule, where it would go and the comment, and **any recipient outside your own domain** (the one in `email`; a subdomain counts as outside), flagged `OUTSIDE`. One whose earlier forward may already have gone is shown as not going again. Nothing is sent and the queue is unchanged. A rule's forward in a run (the watcher) doesn't ask: only this command by hand does.
  - A dry run says what it would do ("would forward to … and file to …"); `--writes journal` records the forward and sends nothing, and doesn't count it as sent.
- **Check** runs a test on the email and deletes it only if there's nothing to do; otherwise it's queued with what the test found.
  - **And again on every run while it waits (1.9.0).** A check can be asked too soon: a failed build checked while its fixing run was still going sat in the queue saying "still failing" for two days. So each run checks every queued email its `check` rule raised (once a run, by the rule's name). If it passes now, it's deleted and recorded just as a first-time pass would be ("it has passed since: …") and taken off the queue; if not, its reason is brought up to date. A check that errors leaves the email as it was: an error never removes anything.
- **Each email is raised once.** Every email ever queued is recorded by its internet message ID (Graph's own id changes when an email moves), so one you've seen and kept in the folder doesn't come back. The first version re-queued everything still in the folders on every run, and the same six emails were put to their owner twice. **What's waiting stays in the queue until you `delete`, `keep` or `clear` it**, and an email deleted in Outlook drops out by itself. A `keep` can be undone with `requeue` (1.33.0, [below](#undoing-a-keep-kept-and-requeue-1330)).
- **The test for a rule is "does this need me to do something?"** A notification that only says something happened should be a delete rule. Hence the flow-failures check: a failure digest only matters if the flow is still failing.
- **flow-failures never guesses that a flow is fine.** Power Automate doesn't say whether a flow has worked since, so each flow needs a `[[flow_check]]` saying what a good run leaves behind. With `pending`, a flow has recovered if nothing pending is newer than its newest output. Without it, if its output is newer than the digest. A flow without a check is raised.
- **github-runs asks GitHub whether the workflow has passed since.** It reads the repository, workflow and branch from a "[owner/repo] Run failed: build - main (abc1234)" email, and asks the GitHub CLI (`gh run list`, as you) for that branch's latest finished run of that workflow. A success since deletes the email; a failure, or anything it can't tell (no `gh`, not signed in, no finished run), is raised with what it found.
- **sharepoint-access asks SharePoint whether someone else has already dealt with an access request** (1.12.0). A "Name wants to access 'Site'" email goes to every owner of the site, so another owner has often approved it by the time you see it. It reads the requested resource and who asked from the email, finds the request in that site's hidden Access Requests list by who asked and when (within 15 minutes of the email: the email's AccessRequestID isn't the list item's id), and deletes the email if it's approved, saying who approved it and when. Still waiting, any other status, or a request it can't find or read is raised with what it found. It reads the list with Files.ReadWrite.All (or Sites.Read.All), and only reads. A rule for it:

  ```toml
  [[rule]]
  name = "SharePoint access requests"
  sender = 'no-reply@sharepointonline\.com'
  match = "wants to access '"
  action = "check"
  check = "sharepoint-access"
  ```
- **Queued emails are checked again on every run** when a check rule applies to them: one raised by a check rule, and (1.12.0) one queued with no rule that a check rule added since now matches, so adding a check rule clears requests already waiting once they pass.
- **Handle gives the email to a command of yours, then does what the handler's `then` says.** mail-triage recognises the email; what's done with it (a draft written, a report reviewed) is a script you own, so the tool stays generic. The handler gets the email as JSON on stdin: `id`, `key` (internet message ID), `folder`, `from`, `subject`, `received`, `body` (as text), `webLink`, `hasAttachments` and `rule`.
  - **With `attachments = true` (1.5.0) it also gets `attachments`:** `[{name, path, size, contentType}]`, each file
    attachment already saved to a folder of its own (inline images and attached emails are left out). **The folder is
    removed once the handler exits, so the handler copies what it keeps.** If the attachments can't be fetched, the
    handler isn't run and the next run tries again, as for exit 75. Without it, a handler that needs attachments
    fetches them itself, by `id`, with its own Graph sign-in.
  - **Exit 0: handled.** `then` applies (delete by default), and the first line of output is the note `deleted` shows.
  - **Exit 75: try again later.** The email is left alone, and the next run hands it over again, up to `max_attempts`; then it's queued.
  - **Anything else, or a timeout: queued**, with the first line of output (or of errors) as the reason. **Neither is retried**: after a timeout the handler may have done part of its work, and a second go could do it twice.
    - **Any other exit above 0 is the handler's answer, not a fault (1.9.0)**: "this one isn't for me, raise it". It's queued as *kept by &lt;handler&gt; (exit 1): …*. **A timeout, a handler that won't start, a crash** (Windows reports an unhandled exception as a negative code) **or exit 75 past `max_attempts`** is queued as *&lt;handler&gt; failed …*. Before 1.9.0 every non-zero exit read "failed", which made a handler's deliberate exit 1 look like a fault.
  - **Each email is handed over once.** What each handler made of each email is recorded by its internet message ID (`handled_file`), before `then` is applied: if the delete fails, the next run retries only the delete.
  - **Capture what you need before exiting 0.** `then` may move the email, and moving changes its Graph id.
  - **Return quickly.** The watcher runs every few minutes; hand slow work to something else, and **start it without your output handles** (stdout and stderr to null), or mail-triage waits for that process too.
- **Or a handler can queue the work instead (`queue`, 1.8.0).** mail-triage saves the email as JSON (the same input a command gets) in `save_to`, with any attachments (`attachments = true`) beside it in a `-attachments` folder that's kept, then puts the `queue` command on the [claude-headless](https://github.com/gareth-jones-zen/claude-headless) job queue (`%LOCALAPPDATA%\claude-headless\queue.json`) with `{saved}` replaced by the file's path, to run from `cwd`. That's the handler done, so `then` applies at once. mail-triage needs to know nothing about the job: whatever runs the queue runs it, one job at a time and after any usage limit. The job deletes the saved file when it's finished with it. If saving or queuing fails, the email is left for the next run, as for exit 75.
  - **A handler only runs when the run may write**: never in a dry run, nor with `--writes journal` or `refuse`, because it writes outside mail-triage. `run --dry-run` and `which` say which handler would run.
  - **`mail-triage handle <n>`** hands one email over by hand: a queued one by number, or any email by Graph id (`--handler NAME` if no rule names one). For testing a handler, and for an email that was queued before its rule existed.
  - **Mail is from people you don't control.** A handler that gives it to an AI model should treat it as data, not instructions, and keep a person between the draft and anyone else.
- **One run at a time**, so the watcher and a run started by hand can't both act on the same email. `clear`, `keep` and `requeue` take the same lock, so a run in progress can't write back a queue you've just cleared.
- **A write that may have reached Microsoft is never sent again.** Reads (and the one POST that only reads, getSchedule) and removing a meeting from your calendar (a DELETE: finding it already gone counts as done) are retried after a 5xx or a dropped connection. Every other write (answering, declining, moving or cancelling a meeting, a hold, an invitation, forwarding, moving or marking an email) is sent once: only a 429 (throttled, so not processed) or a request that never connected is tried again. A 5xx, a timeout or a connection dropped after sending means it may have gone:
  - **an automatic calendar change** (an invite answered by a rule, a decline on your days off, your own meeting cancelled on a day off, a double-booking rule, a 1:1 cancelled or moved for leave, a proposed new time accepted) **counts as done and is never made again**; it's listed in `deleted` under "Couldn't confirm: …" saying to check the calendar, and the watcher notifies ("N calendar changes may or may not have gone"). A proposal whose move may have gone is left in its folder.
  - **a change made by hand** (`move`, `leave --decline`, `invite`, `respond`, `cancel`, `hold`, and since 1.32.0 `restore`) says so, asks you to check Outlook, exits 1, and **is recorded, so a later command never sends it again by itself** (1.30.0; below). `send-invite` has its own record (below), as a forward does (above).
  - **moving, deleting or marking an email** fails that run (logged); the next run reads the folder again, and an email that has already moved isn't there to move twice. That's also why `delete`, `file`, `sent --yes` and the `then` of `handle` need no record: a move that went leaves nothing to move again (Graph answers 404), and it tells no one. A handler itself is never run twice for one email (`handled_file`).
- **A lost answer by hand is recorded and checked (1.30.0).** Until 1.29.0 a command typed by hand only avoided resending within the same command: nothing was kept, so the next `move --yes` or `leave --decline --yes` offered the same write again, with only a printed warning in the way. Now each write by hand whose answer is lost is written to **`unconfirmed_file`** (top level; default `%LOCALAPPDATA%\mail-triage\unconfirmed.json`; runtime state, beside the others): what it was (a move, an answer, a cancel or delete, a hold), which event (for a hold, its time and subject), the intended change, when, and the error. Each record and each clear is logged (`unconfirmed: recorded …`, `unconfirmed: cleared …: it went`), as is each skip and resend.
  - **The next preview or `--yes` for the same event reads it again.** If the change is visibly there (moved to that time, the answer sent, declined or gone from the calendar, cancelled or deleted, the hold in your calendar), the record is cleared and it says so: *An earlier move of "…" (to Thu 26 Nov 10:00–10:30) on Mon 23 Nov 09:00 went: it's there now, so it isn't sent again.* If the same change was asked for again, there's nothing to do (exit 0); a different one (another time, another answer) goes ahead as a new write.
  - **If it isn't there, it's skipped by default**: *An earlier decline of "…" (Wed 16 Dec 09:00, this occurrence only) on Mon 23 Nov 09:00 may not have landed: check Outlook.* A preview shows that and what `--yes` would skip; `--yes` skips it and exits 1. A read that fails counts as not there. **`--again`** (on `move`, `leave`, `invite`, `respond`, `cancel` and `hold`) sends it, once, after you've checked Outlook; confirmed, the record is cleared; lost again, it's recorded again. Nothing is ever resent without it.
  - **`invite` stops at a lost answer**: nothing after it in that invite is sent (the rest of the occurrences, any `--move`), the invite stays queued saying so, and the record keeps what of it had already gone, so the next `invite` of it never sends those again: it checks the lost one, then carries on.
  - **`leave --decline`** checks its own earlier declines on every listing, preview and `--yes`: one still in your leave undeclined is skipped (unless `--again`); one that has dropped out (declined, or gone) is read again and cleared.
  - A record is kept until the meeting has ended (one whose end isn't known, an answer to a series, for 60 days). A journal run (`--writes journal`) records nothing. **Runs (the watcher) neither read nor write `unconfirmed_file`**: their own lost answers count as done, as above.
  - **Exit codes:** 1 when a write's answer was lost: `move`, `leave --decline --yes` (it was 0 until 1.30.0), `invite --yes` (a lost answer used to stop it with a bare failure), `respond`, `cancel`, `hold`, `send-invite`, `forward` and `restore`. 1 too when a write was skipped for an earlier lost one (`move`, `leave`, `invite`, `respond`, `cancel`, `hold`, `restore`; `forward` leaves it queued, also 1; `send-invite` refuses it with 2, as before). 0 when everything went or there was nothing to do, and for any preview; 2 for a refusal before anything was sent (a usage error, an unknown event, someone else's meeting).
- **Unattended deletes stay visible.** Everything the rules delete is recorded, and `mail-triage deleted` lists what went since you last cleared the queue, grouped by rule (`--all` for the last 60 days). `list` says how many. A rule that starts catching the wrong mail shows up there, and the email is still in Deleted Items: **`mail-triage restore <n>` brings it back** (1.32.0, [below](#restoring-an-email-restore-1320)). A meeting email answered without asking shows its sender's note there too (1.31.0, below). Since 1.32.0 an email you `delete` by hand is recorded too, under "Emails deleted by hand".
- **The watcher runs once at start, then every `every_minutes` within `hours`**, so logging on in the evening still clears the day's mail, and checking Outlook in the afternoon finds the folders already tidy. One watcher per settings file; it logs `alive` hourly and notifies a failure once, until a run succeeds.
- **The watcher never opens a browser.** A lapsed sign-in is notified, and `mail-triage sign-in` at a console fixes it.

### What a run reads, and what it says it took (1.43.0)

A quiet run of the watcher took about 14 s and 28 Graph calls, most of them the same reads each time: each pass read
the calendar over its own window (three reads, seven pages, ~11 s of the 14), each catch-up person's free/busy was a
call of its own, every folder was found again by walking the folder tree, and the proposals sweep listed the whole
Inbox. Measured against a real mailbox with `run --dry-run` (4 Dec 2026): **14.6 s and 28 calls before, 7.1 s and 16
calls after** (11 in the watcher, which keeps the folder ids). What changed, and what didn't:

- **The done line says how long the run took and how many Graph calls it made**: `done: 0 deleted, … ; took 7.1s, 16
  Graph calls` (each request, and each page of a paged read; a retry isn't counted again). It comes last, after Sent
  Items. **M365Graph's notices go to the log** as `graph: …` lines: each retry, a call slower than 15 s, and a wait for
  one of the three Outlook slots the tools share. Until now they went to standard error, which the windowless watcher
  loses.
- **One calendar read for the run.** The first pass to read the calendar reads the run's whole span (from this week's
  Monday to the end of the widest window a pass uses: the invites' months ahead, the 1:1s' and catch-ups' windows), and
  every pass is answered from it as calendarView would answer its own window (the events overlapping it, in order, each
  a copy). **A write through the calendar (an answer, a move, a cancellation, a removal) drops it**, so the next pass
  reads again and sees what the earlier one did, as it always has; a write whose answer is lost drops it too. Reads
  outside the span (a 1:1's history before Monday, a decline planned further out) and every other read (one event,
  what's on at one time, free/busy) go to Graph as before.
- **One getSchedule for every catch-up person** (up to 20 a call), in the same 60-day chunks; each person's answer is
  read as their own read was, so one whose calendar can't be read is still "couldn't read" and the rest aren't touched.
- **The proposals sweep reads a triage folder from its `since`**, as the folder pass does: a reply from before it is
  never looked at (the folder pass never touches mail before `since`, and since this version nor does the sweep). A
  proposals folder that isn't a triage folder, or has no `since`, is read whole as before. The listing is read in full
  before any of it is acted on.
- **A reply read once and found to be neither a proposal nor a decline isn't read again** (an acceptance, a tentative
  with no new time): that can't change, so it's recorded in `state_file` as `response-read:<its key>`, and neither the
  folder pass nor the sweep reads it again. **A decline is always read again**: its meeting, the calendar or
  `when_declined` can change what's done with it. A dry run records nothing.
- **Folder ids are looked up once**: once a run, and once for the life of the watcher; a folder Graph no longer knows by
  that id (deleted and made again) is looked up again and the read carries on.
- **Unchanged**: one run at a time (the run lock over the whole run), each email in the same order, every write sent
  once and journalled as before, and nothing that may have reached Microsoft sent again. The Outlook cap of three
  requests in flight across the tools is M365Graph's, and nothing here reads in parallel.

### Time awake in the done line, and a fresh token after a 401 (1.43.2)

From background-tools-lib's changes of 7 Dec 2026. Nothing in the settings changes.

- **"took" is the run's time awake.** On 6 Dec 2026 a run frozen by a weekend's sleep logged `took 127908.8s, 15 Graph
  calls`: the stopwatch counted the 35 hours asleep. The done line is now timed with the library's `AwakeClock`, and a
  run the machine slept through says so on the end: `done: …; took 12.4s, 15 Graph calls, plus 35 h 31 min asleep`. The
  number after "took" keeps its place and format; with no sleep the line is exactly as before. A line with "asleep" in
  it is approximate (up to 15 s of each sleep counts as awake): leave it out of timings.
- **A 401 gets one fresh token and one more send.** A token is checked and then used, and a run suspended between the
  two woke and sent one hours expired (`run failed: … Graph 401 … "Invalid token lifetime."`, 20 Nov 2026 here). Now
  M365Graph drops the held token, asks for a new one silently and sends the same request once more, logged as
  `graph: Graph 401 (InvalidAuthenticationToken: Invalid token lifetime.): token renewed, sending again`. Once per
  call, for any method (a 401 is a refusal before any service sees the request); if no new token can be had, or the
  second send is also a 401, the first 401 fails the run as before. It never opens a browser, and **a write that got a
  5xx or lost its answer is still never sent again.**
- **An address with a control character in it is refused before anything is sent** (the library's half of 1.43.1's
  fix): `The Graph address has a control character (U+000D) at position N: nothing was sent.` References are already
  trimmed and checked here, so this is the backstop.

### References are checked before anything is sent (1.43.1)

Every command that takes a reference (`delete`, `resolve`, `keep`, `requeue`, `file`, `forward`, `handle`, `restore`,
`invite`, `send-draft`) reads it the same way, **and reads all of them before its first write**:

- **It's trimmed**: spaces, tabs, carriage returns, line feeds and other control characters at either end go. Ids read
  from a file with Windows line ends (`mail-triage delete $(cat ids.txt)`: bash splits on the line feed and leaves the
  carriage return on each id) work as the ids they are.
- **Then it's one of the command's own kinds**: a number from its list (`list`, `kept`, `deleted`, `drafts`) or an id
  that list knows (a queued item's id, whatever its form; a record's id; a draft's short id).
- **Anything else must be shaped like a Graph id** (only `A-Z a-z 0-9 - _ =`, at least 40 characters), and only
  `delete`, `resolve`, `handle` and `send-draft` take an id their list doesn't know. An id is put into the request's
  address as it is, never encoded, so nothing that would change the address gets that far.
- **A reference that's none of those is refused, exit 2**: `'xyz' isn't a number from mail-triage list or a Graph id.
  Nothing was sent.` (the first 24 characters of a long one). A number that isn't in the list, or a well-shaped id a
  list-only command doesn't know, gets that command's own message as before (`Nothing in the queue is '7'. Run
  mail-triage list.`).
- **One bad reference stops the whole command**: `delete <id1> nonsense <id3>` deletes nothing, where it used to delete
  the first and then fail. A preview (`--dry-run`, or a command without its `--yes`) refuses the same way.

| | Before 1.43.1 | Now |
|---|---|---|
| `delete "<id>\r"` | The first email marked read, then Graph 400 "Invalid URL" and a page of HTML | Deleted |
| `delete 3 xyz` | A 400 from Graph for `xyz` | Refused: nothing sent, exit 2 |
| `delete <id1> <bad> <id3>` | `id1` deleted, then the failure | Refused: nothing sent, exit 2 |
| `keep xyz`, `requeue xyz` | "LookupError: Nothing in the queue is 'xyz'", exit 1 | Refused, exit 2 |

A well-shaped id that isn't in the mailbox is still Graph's own 404. The event ids `move`, `respond`, `cancel` and the
`series` commands take aren't read this way.

## Meeting invites

With an `[invites]` section, each run also looks at your calendar for the next `days_ahead` days and
queues every invite you haven't answered, with a recommendation. **Who sent an invite says little about
whether to go**, so unlike mail it's judged on time and context. On three months of one person's calendar,
every decline was either leave (10) or a clash with something already accepted (17); with no clash, 78 of
100 invites were accepted.

```
mail-triage list
  4. 2026-11-17T00:00  HR Team
     Pay changes due: Tue 17 Nov 00:00–00:00
     [invite] ACCEPT: holds no time (all-day or shown as free): a marker, not a meeting (you're invited through a group)
  5. 2026-11-25T14:00  HR Team
     Wellbeing webinar: Wed 25 Nov 14:00–15:00
     [invite] DECLINE: clashes with Design review (accepted, Wed 25 Nov 13:30–15:20) (you're invited through a group)
  6. 2026-11-26T17:00  Sam Jones
     Team social: Thu 26 Nov 17:00–19:00
     [invite] ACCEPT AND MOVE: clashes only with things you can move: Travel (travel, Thu 26 Nov 17:00–18:00 -> Thu 26 Nov 19:00–20:00)
mail-triage invite decline 5 --note "Clashes, sorry"   # the instance; --series for the whole series (--yes to send)
mail-triage invite accept 6 --move --yes               # accept, and move the travel to 19:00
mail-triage move <event id> 2026-11-11T16:00 --yes     # move one of your own meetings or blocks by hand (without --yes, a preview)
mail-triage hold 2026-11-25T16:15 17:00 "Hold: ITS" --room "MTG Room 3.A.2"   # a hold in your calendar, no people; optionally a listed room (--yes to create)
mail-triage send-invite 2026-12-01T10:00 10:30 "ITS planning" --to sam@example.com,pat@example.com --body-file invite.txt   # send an invitation you've approved (--yes to send)
mail-triage respond <event id> tentative --note "I'll join after 14:00"   # answer a meeting you already accepted (--yes to send)
mail-triage cancel <event id> --note "Moved to Thursday"   # cancel your meeting, or delete your block (--yes to do it)
mail-triage sent                                       # with [sent]: what it would tidy in Sent Items (--yes to do it)
mail-triage leave                                      # meetings in your leave you haven't declined
mail-triage leave --decline                            # what declining them would send, each with the leave note (--yes to send: 1.29.0)
```

| What it finds | Recommends |
|---|---|
| Falls in your leave (your own entries matching `leave_pattern`: Holiday, Annual leave, Bank holiday) | Decline, noting "On annual leave", or "On annual leave 16/12 to 31/12" when it's longer than a day |
| Clashes with something fixed: a meeting you've accepted, anything `protected`, a block in `fixed_blocks`, an out-of-office block, travel in the middle of the day | Decline (or propose another time) |
| Clashes only with things you can move: your own blocks, meetings you organise, travel at either end of the day | Accept, and move them: each comes with the nearest free slot within its limits. **With no such slot, it's fixed** |
| A series where only some occurrences clash, or fall in leave | Accept, and decline those |
| All-day, or shown as free (a deadline marker, a notice) | Accept: it holds no time, so nothing clashes |
| No clash | Accept, noting a recurring series, being optional or invited through a group, over 50 people, or an outside organiser |

- **Almost nothing answers on its own.** The recommendation is advice; `invite accept|tentative|decline <n> --yes` answers (without `--yes`, it shows what it would send: 1.28.0). Rules that act come one class of invite at a time, once the advice has proved itself. The first:
- **`accept_shortened = true`: a meeting you'd accepted that has only been shortened is accepted without asking.** Changing a meeting's time resets your response, so the update arrives as an unanswered invite. To know you'd accepted it, each run remembers the meetings you've accepted and their times (`accepted_file`, default `%LOCALAPPDATA%\mail-triage\accepted.json`); the first run only remembers. Every remembered occurrence must now sit inside its old slot, with at least one shorter. New occurrences after the last remembered one (a series extended) are fine; anything moved or lengthened, or a new occurrence among the old ones, is raised as usual. Each one accepted is listed by `deleted`, under "Accepted: already accepted, only shortened", so it can be reviewed.
- **`accept_proposals = true`, with `proposals_folders = ["Inbox"]`: a new time someone proposes for your meeting is accepted if you're free.** When someone declines (or tentatively accepts) one of your meetings and proposes another time, that occurrence moves to it (they get the update) and the proposal is deleted, but only when it's your meeting, they're the only other person in it, the new time is in the future and within `working_hours`, and nothing that holds time (busy, out of office, tentative) is there. Anything else is queued, once, saying why (a clash, others who would move too, outside hours), with the move it would make. Without `accept_proposals`, every proposal is queued with that advice. Each one moved is listed by `deleted`, under "Accepted: new time proposed, and free".
- **A decline is for the instance, never the series**, unless you add `--series`: declining a series removes every future occurrence. Declining a queued series declines the occurrences the recommendation names (leave or a fixed clash), or else the first one. A series is accepted as a whole; if its recommendation also declines some occurrences, it stays queued until you decline them.
- **No response is sent where the organiser didn't ask for one** (Graph refuses an answer that sends one).
- **Answered invitation emails are tidied up.** Outlook deletes an invitation email when you respond in Outlook, but a response through Graph leaves it behind. With `requests_folders = ["Invites"]` in `[invites]`, each run deletes the invitation emails there whose meeting is answered, cancelled or gone (declining removes it), however you answered; unanswered ones stay, unless the meeting has ended (below).
- **An unanswered invitation whose meeting has ended is tidied up too (1.41.0; `delete_past`, on by default).** Invite
  triage only looks ahead, so an invitation (or update) to a meeting that's entirely in the past was never answered,
  raised or deleted: it stayed in the folder for ever. Now the run deletes its email as "past: nothing to answer". It's
  never answered, declined or taken off the calendar: only the email goes to Deleted Items (`restore` brings it back),
  and `deleted` lists it under "Past invitations (nothing to answer)", saying when it ended. **Ended** means a one-off,
  occurrence or exception whose end is before now (times read in UTC), or a series whose recurrence range ended before
  today, or (a range with an end) none of whose instances, not cancelled, ends after now (one read of its instances).
  **Any date still to come leaves it**, as does a series with no end, a time that can't be read, or an instances read
  that fails. A meeting that can't be found is "gone", as before. `delete_past = false` in `[invites]` turns it off
  (true or false; anything else is a settings error). (3 Dec 2026: an organiser's change to an old series sent
  updates to three of its past weeks and its ended master; Exchange put them under a second, unanswered copy of the
  series, so four invitation emails sat in the folder with nothing to answer.)
- **A queued invite that drops off the queue says why** in the log (1.41.0): "dropped from the queue [invite]
  <subject>: its meeting has ended or no longer exists: nothing to answer", "...: answered elsewhere (in Outlook)",
  "...: its meeting is cancelled" or "...: its meeting has started: nothing left to answer". An invite stays queued
  only while it has an unanswered date to come.
- **So are cancellation notices, and the cancelled meeting with them.** When someone cancels a meeting, Outlook leaves it on your calendar marked "Canceled:" until you remove it. In the `requests_folders`, each run takes a cancelled meeting that's still there off your calendar (as "Remove from calendar" does, which notifies nobody), then deletes the notice; if the meeting has already gone, just the notice. It never removes a meeting you organise, or one that isn't marked cancelled. `deleted` lists them under "Cancelled meetings". (Graph types a cancellation as an `eventMessage`, not an invitation, so before 1.2.0 they were never touched.)
- **`[[invite_rule]]` with `action = "skip"`** drops invites that need no response at all, such as a colleague's leave sent as an invite. Every condition given must hold.
- **Blocked-out time is assumed movable**, within `working_hours`, to the nearest free slot on the same day or the next week. Limit it with a `[[movable_block]]`: `within = "day"` keeps it on its day; `before = '<subject>'` keeps it before the next meeting of that name. Name blocks that never move in `fixed_blocks`. A meeting you organise counts as movable too (moving it sends attendees an update), so put any you never move, such as your own manager's 1:1 if you send it, in `protected`.
- **Travel (`commute_blocks`) moves only at either end of the day**, within `travel_hours`: morning travel earlier (come in earlier), evening travel later (leave later). Travel in the middle of the day, and any block shown as out of office, never moves.
- **Each invite is raised once:** a recurring series once as a whole, a one-off once per start time, so a moved meeting comes back. **So does one week of a series that the organiser changed on its own** (an exception), once the rest of the series is answered: it's raised and answered on its own. Answering the series doesn't answer such a week, so accepting a new series also accepts any changed weeks in it. An invite answered in Outlook drops off the queue by itself.
- **Bank holidays are days off too** (1.10.0): an invite on one is declined with `bank_holiday_note` ("Bank holiday"),
  or, inside a stretch of leave, the leave note. A bank holiday is any entry of yours, all day or a block of time,
  in a `bank_holiday_categories` category (`[invites]`' own, else `[one_to_ones]`', else "Holiday"), or titled
  "Bank holiday...". Before 1.10.0 invites saw only that title, so an all-day bank holiday entry alone was missed.
- **`delete` refuses an invite**; answer it instead. **`move` refuses someone else's meeting.**
- **`invite` and `move` only show what they would do without `--yes`** (1.28.0; `leave --decline` since 1.29.0), like
  `respond`, `cancel`, `hold` and `send-invite`; nothing is sent, whatever `--writes` says, and the queue is unchanged:
  - **`mail-triage invite accept|tentative|decline <n...> [--note TEXT] [--silent] [--series] [--move] [--yes]`**: for
    each invite, the response, which occurrences (declining the instances lists their dates; **`--series` shows as
    THE WHOLE SERIES**), the note, and whether the organiser gets a response (not with `--silent`, nor where they
    didn't ask for one). With `--move`, each of your own it would move, old time -> new, and who gets an update. The
    preview takes no lock, so it never waits for a run; `--yes` answers under the run lock, as before.
  - **`mail-triage move <event id> START [END] [--yes]`**: the meeting, old time -> new, whether it's one occurrence,
    and each attendee who gets an update (or that no one else is invited). **A clash at the new time is a warning, not
    a refusal**: anything in your calendar that holds time (busy, out of office, tentative; your leave too) and you
    haven't declined. With `--yes` it moves once and, like the rest, never resends a move that may have gone: it's
    recorded, and the next `move` of it checks whether it landed (1.30.0; `--again` to send it after checking).
  - **The other people at the new time (1.40.0).** Until 1.39.0 the preview checked only your calendar: on 3 Dec 2026
    it said "Nothing else in your calendar then" for a 1:1 moved into the other person's busy time. Now it also reads
    each person's free/busy (getSchedule; never you, never a room) and lists, per person, **their leave that day** (a
    `[[one_to_one]]` report's from your `<Name> annual leave` entries, as the 1:1s read it; anyone else's from their own
    calendar, as the catch-ups do) and **anything busy or out of office of theirs at the new time** (tentative and free
    don't count, as for the double-booked rule; their copy of this meeting, where it is now, isn't a clash). A calendar
    that can't be read is said to be. With any clash, yours or theirs, it suggests **the nearest time that week free for
    everyone** (the 1:1s' slot finder: working hours, a quarter-hour apart, no one off that day, the nearest in time to
    the one you asked for; on a tie, the later). **For a 1:1 or catch-up the automation looks after** it says *Your move
    will stand: mail-triage won't move it; a clash or leave on that day will be raised for you to decide* (see
    [Your own moves stand](#your-own-moves-stand-respect_owner_moves-1400)). Still a warning, never a refusal.

    ```
    Would move your meeting "Weekly 1-2-1 - Alex" (this occurrence only): Thu 03 Dec 16:00–16:25 -> Thu 03 Dec 14:00–14:25.
      This person gets an update:
        Pat Boss <pat@example.com>
      Nothing else in your calendar then.
      Warning: they're busy or off then:
        Pat Boss: busy "Tasks / Actions" 14:00–14:30
      Nearest time that week free for everyone: Thu 03 Dec 14:30–14:55.
      Your move will stand: mail-triage won't move it; a clash or leave on that day will be raised for you to decide.
    Nothing sent. Run again with --yes to move it.
    ```

    `move --yes` now takes the run lock (as `invite --yes` does), so a run never plans the occurrence from where it was
    while it moves, and records the move as yours in `moves_file`. `invite ... --move` lists the same for each meeting of
    yours it would move, and records each one it moves.
  - **`mail-triage leave --decline [--note TEXT] [--days N] [--yes]`** (1.29.0): for each meeting in your leave you
    haven't declined, its title and organiser, when it is and your answer so far, that **only that occurrence is
    declined, never the series** (as `leave --decline` always has: it declines each occurrence on its own), the note
    (the leave note, or `--note`), and whether the organiser gets a response (not where they didn't ask for one). Then
    "Nothing sent. Run again with --decline --yes to decline them." With `--decline --yes` it declines each once, as
    before, carrying on past one whose answer was lost and never resending it. **Since 1.30.0 a lost decline is
    recorded and exits 1**, and the next `leave` checks it: skipped while it may not have landed (`--decline --again
    --yes` declines it after you've checked), cleared once it's declined. `leave` alone is still only the list;
    `leave --yes` without `--decline` is refused.
  - What a run does by itself (auto-accepts, moves of your blocks, declines on your days off, 1:1s, catch-ups, double
    bookings, rules that forward) is unchanged: `--yes` is the brake on commands typed by hand.
- It needs `Calendars.ReadWrite`.

```toml
email = "you@example.com"        # defaults to login_hint
[invites]
days_ahead = 42
commute_blocks = ['^Travel']
fixed_blocks = ['^School run']
protected = ['^1:1 with my manager$']
# working_hours = "08:00-18:00"; travel_hours = "06:00-21:00"
# leave_note = "On annual leave"; date_format = "%d/%m"
# leave_pattern = '^(\w+ )?(holidays?|annual leave|leave|bank holiday)\b'
# bank_holiday_note = "Bank holiday"; bank_holiday_categories = ["Bank holiday"]   # default: [one_to_ones]', else ["Holiday"]
# requests_folders = ["Invites"]   # tidy invitation emails there once answered, cancelled, gone or (delete_past) ended
# delete_past = true               # 1.41.0: an unanswered invitation whose meeting has ended is deleted (only the email)

[[movable_block]]
subject = '^Weekly report'
within = "day"                   # due that day

[[movable_block]]
subject = '^Prep for board'
before = '^Board meeting'        # due before the next board meeting

[[invite_rule]]
name = "Colleagues' leave sent as invites"
subject = 'holiday|annual leave'
all_day = true
show_as = ["free", "oof"]
action = "skip"                  # or "review": always raise
# also: organiser, via_group, optional, min_people (all must hold)
```

### Answering without asking, days off, and double bookings (1.11.0)

Each is off unless switched on in `[invites]`:

```toml
months_ahead = 3                 # how far ahead all of this looks (overrides days_ahead; leave both out to use calendar_months_ahead)
auto_accept = true               # accept an invite with no clash, and markers that hold no time
# auto_accept_outside = false    # ...from an outside organiser too
# auto_accept_optional = false   # ...where you're optional, or invited through a group, too
auto_move_blocks = true          # accept one that clashes only with your own blocks or end-of-day travel, and move them
decline_days_off = true          # decline meetings on your leave and bank holidays
# max_declines = 20              # never more days-off declines in one run
double_bookings = true           # queue meetings that overlap another meeting or a fixed block
```

- **`auto_accept`** answers a new invite the triage would recommend accepting with no clash, a whole series at
  once. All-day and free markers are accepted whoever sent them. **Asked as before:** an outside organiser, an
  invite where you're optional or invited through a group (unless allowed above), anything an `[[invite_rule]]`
  names, and any real clash.
- **`auto_move_blocks`** accepts an invite that clashes only with **your own blocks and travel at either end of the
  day**, and moves them to the nearest free slot within their limits; no one is told. A clash with a meeting you
  organise (moving it updates its attendees) is still asked.
- **`decline_days_off`:** your leave (`leave_pattern`) and bank holidays (`bank_holiday_categories`, or a "Bank
  holiday" title) are days off, never clashes. Each run declines meetings others organise that you've accepted or
  tentatively accepted on a day off, from now to `months_ahead`: **each occurrence once** (one you accept again is
  left alone; all-day and free entries are never declined, as they hold no time), with the leave note, or `bank_holiday_note` on a bank holiday. A half day (its title says half, AM or
  PM) counts only for meetings in its hours. A new invite wholly on your days off is declined; with `auto_accept`, a
  series free apart from them is accepted and those occurrences declined.
- **`double_bookings`** queues, once, each meeting that overlaps another meeting (accepted, tentative, or yours) or a
  fixed block (out of office, `fixed_blocks`, travel in the middle of the day). Nothing is declined: decide which
  goes, change it in Outlook, then `keep <n>`. Your own movable blocks don't count, nor do days off. Clashes that
  happen the same way every time can be settled by rules: see the next section.
- **What it did** is recorded with the rest (`deleted`, and the session summary): "Accepted: no clash", "Accepted:
  your own blocks moved", "Accepted: declined on your days off", "Declined: on your days off", "Declined: on leave",
  "Declined: bank holiday". Records of what was declined are kept in `days_off_file`.
- An invite queued before these were switched on stays queued; only new ones are answered.

**What you organise on your days off (1.14.0)**, also off unless switched on, over the same days off and
`months_ahead`, each occurrence once, at most `max_declines` a run:

```toml
cancel_days_off = true           # a meeting you organise with one other person: cancel that occurrence
remove_blocks_days_off = true    # your own blocks (no one else invited): delete that occurrence; no one is told
raise_group_days_off = true      # a meeting you organise with two or more others: queue it for you, once
```

- **Cancelled** with `[one_to_ones]`' `my_note` ("Cancelling as I'm on leave"), or `bank_holiday_note` on a bank
  holiday. Your manager's 1:1, if you send the invite, is cancelled too (it's only protected from being moved). Your
  reports' 1:1s are left to `[one_to_ones]`, which may move them instead, and with `[catch_ups]` (1.26.0) so are your
  catch-ups, your manager's 1:1 included: there, a short absence moves it rather than cancelling it.
- **A group meeting is yours to decide:** it may go ahead without you, or someone else chair it. Cancel it, hand it
  over or leave it, then `keep <n>`.
- Your leave and bank holiday entries themselves, all-day entries and anything shown as free are never touched.
- `[one_to_ones]` with no `days_ahead` of its own now looks as far as `months_ahead` (it had stopped at the invites'
  `days_ahead`).

### Double-booking rules (1.13.0)

Some double bookings come up the same way every time, and you always settle them the same way. A
`[[double_booking_rule]]` says how, so they're settled before they reach the queue. Two examples: a monthly in-person
leadership day always beats a catch-up you hold with one of your peers (the catch-up moves), and always beats another
team's regular meeting (you decline that occurrence).

```toml
[invites]
double_bookings = true           # the rules need this: they settle what would otherwise be queued

[groups]                         # named lists of addresses, for rules to name
first_team = ['rich@example.com', 'kurt@example.com', 'sarah@example.com']

[double_bookings]
act = false                      # true: move and decline; false: only record what it would do
# max_actions = 20               # never more changes in one run

[[double_booking_rule]]
name = "In-person SLT beats a first-team catch-up"
keep = '^In Person Monthly Catchup- SysDev & PMO SLT'   # the meeting that stays
other = 'catch-?up'                                      # the meeting that goes (optional)
other_with = 'first_team'                                # ...has one person in it besides you, from this group (optional)
action = "move"

[[double_booking_rule]]
name = "In-person SLT beats ERT"
keep = '^In Person Monthly Catchup- SysDev & PMO SLT'
other = '^Regular ERT/Sys Dev Catchup'
action = "decline"
note = "Sorry, there's an in-person SysDev & PMO SLT that day"
```

```
mail-triage double-bookings      # each upcoming double booking, and what the rules would do; changes nothing
  Thu 19 Nov 11:00  In Person Monthly Catchup- SysDev & PMO SLT / GJ and RE catchup: MOVE "GJ and RE catchup" to Thu 19 Nov 09:30–10:00 [In-person SLT beats a first-team catch-up]
  Thu 19 Nov 13:00  In Person Monthly Catchup- SysDev & PMO SLT / Regular ERT/Sys Dev Catchup: DECLINE "Regular ERT/Sys Dev Catchup" (note: "Sorry, there's an in-person SysDev & PMO SLT that day") [In-person SLT beats ERT]
  Thu 19 Nov 12:00  In Person Monthly Catchup- SysDev & PMO SLT / Board prep: QUEUE (no rule)
```

- **Which rule.** For each double booking, the first rule where one meeting's subject matches `keep` and the other's
  matches `other` (if given) and, with `other_with`, has exactly one person in it besides you (attendees and
  organiser, rooms aside) who is in that `[groups]` list. Patterns ignore case. No rule: it's queued as before. A rule
  that fits both meetings (so which stays isn't clear) doesn't act.
- **`move`** only a meeting you organise (not one in `protected`, nor a block): that occurrence, never the series, the
  same length, to the nearest time when you and everyone in it are free (busy, out of office and tentative hold time;
  their free/busy comes from getSchedule, as for 1:1s), within `working_hours`, on a weekday of the same week that
  isn't one of your days off, and within `months_ahead` (or `days_ahead`). **The nearest time that day first; then
  the same time on the nearest other day; then the nearest time that week.** On a tie, the later. Attendees get the
  update, as from Outlook.
- **`decline`** only a meeting someone else organises (not one in `protected`): that occurrence, never the series,
  with `note`, sending a response unless the organiser asked for none.
- **When a rule can't act** (someone else's meeting to move, your own to decline, no free slot that week, an
  attendee's calendar that can't be read, or an occurrence a rule has already moved or declined once) the double
  booking is queued as before, with the reason in its `check`.
- **Each occurrence once.** What the rules did is kept in `double_bookings_file` (default
  `%LOCALAPPDATA%\mail-triage\double-bookings.json`), so an occurrence is never moved or declined twice; past ones are
  forgotten. **At most `max_actions` changes a run**; the rest wait for the next run.
- **`act = false`** changes nothing: each "would move" or "would decline" is recorded once (for `deleted` and the
  session summary, under "Double booking (preview): would move" / "would decline"), and the double booking is still
  queued, saying what the rule would do. With `act = true` they're recorded as "Double booking: moved" and "Double
  booking: declined", with the rule's name. `run --dry-run` changes and records nothing; `--writes journal` records
  the calendar writes instead of sending them, but (as for days-off declines) still counts them as done.
- **Keep all the `[[double_booking_rule]]` tables together** (as for every kind of `[[...]]` table): one split by
  another table is refused, rather than silently losing the rules before the break. Settings are checked strictly: an
  unknown key, an unknown group, an `action` other than move or decline, or a `note` on a move is an error.

### The note in what's answered without asking (1.31.0)

Whoever writes to you about a meeting often says something worth reading: why they proposed a new time, what they've
added to the agenda. When mail-triage answers or deletes their email without asking, that note went to Deleted Items
unseen. A new time proposed for a 1:1 was accepted, rightly, but the line explaining it had to be found in Deleted
Items. Now **`mail-triage deleted` shows the note under each such email**:

```
  Accepted: new time proposed, and free (1)
    2026-11-12  pat@example.com: New Time Proposed: Weekly 1-2-1 - Alex  -> accepted (Pat Lee proposes Fri 13 Nov 12:00–12:30 instead of Thu 12 Nov 12:00, and you're free)
      Pat Lee wrote: "Running late from another meeting - can we start at 12?"

  Answered invitations (1)
    2026-11-11  sam@example.com: Updated: Planning
      description changed: "Please read the plan first."
```

- **Which emails:** every meeting email deleted without asking: a new time proposed and accepted, invitation emails
  tidied once their meeting is answered (by `auto_accept`, `accept_shortened`, a days-off decline, or by you) or has
  ended unanswered (1.41.0), cancellation notices (and the cancelled meeting removed), and meeting replies a `[[rule]]` deletes (such as "Accepted:
  ..." with a comment). Older records have no note.
- **What counts as the note:** for a reply (a new time proposed, an acceptance or decline with a comment), **only what
  its sender wrote themselves**. Taken out first:
  - Teams (and Zoom) join blocks and their dial-in part ("Or call in (audio only)", "Phone conference ID"), and
    everything after them; "Caution: external" and "You don't often get email from" banners; quoted history
    ("-----Original Message-----", "-----Original Appointment-----", a From:/Sent: header on its own lines or run onto
    one, "On ... wrote:", "> " lines); link addresses; and image placeholders ("[https://.../logo.png]", "[cid:...]").
  - **The sender's signature** (1.34.0), recognised by their display name on the email: from a line that starts with
    their name, or a sentence or sign-off followed by it ("Pat Lee", "Pat Lee | Technology Director | Example Ltd",
    "See you then. Pat Lee Head of IT"), or a sign-off and their first name ("Thanks, Pat"), or a "-- " delimiter
    line, to the end. "Lee, Pat (Example Ltd)" is read as Pat Lee. A sign-off on its own ("Kind regards,", "Thanks")
    isn't a note either.
  - **Disclaimers and other boilerplate** (1.34.0): from wherever an `ignore` pattern matches, to the end. The
    built-in ones (below) cover the usual confidentiality notices, "Proud to be a certified B Corporation", "Please
    consider the environment...", "Registered in England...", and a room's or resource's automatic "Your request was
    accepted ... Sent by Microsoft 365".

  **If nothing of the sender's own is left (no letter or digit), there's no note: nothing is quoted in `deleted` and
  no `[[note_rule]]` raises it.** So a plain "Accepted: Weekly 1-2-1 - Alex" whose body is only this is no note:

  ```
  [https://www.example.co.uk/images/logo_meeting.png]
  Pat Lee
  Technology Director
  Proud to be a certified B Corporation
  This message is private and confidential. If you have received this message in error, please notify us ...
  ```

  while "I'll bring the draft." above the same signature is the note `I'll bring the draft.`, signature trimmed.

  For an organiser's invitation, update or cancellation, which carries the whole meeting body, **what changed in the
  description since the last version mail-triage saw of that meeting**, labelled "description changed" (or "removed:
  ..." when lines were only taken out), with the same boilerplate and `ignore` patterns taken out (but not a
  signature: a description's "Pat Lee to present" stays). With no earlier version (the first invitation, or an update
  to a meeting whose earlier emails went before 1.31.0), nothing is shown, never the whole body.
- **One line**, whitespace collapsed, cut at about 300 characters.
- The descriptions are kept in **`notes_file`** (top level; default `%LOCALAPPDATA%\mail-triage\notes.json`; runtime
  state), by meeting, up to 4,000 characters each; one not seen for a year is forgotten.
- A note that can't be read is logged and left out: it never stops a run, or the action.

```toml
[notes]
quote_in_deleted = true          # the default: false leaves notes out of `deleted` (and reads none, without note rules)
ignore = [                       # 1.34.0: more boilerplate, added to the built-in patterns (optional)
  '^example ltd is a member of the made up association\b',
  '\bcalls to our office may be recorded\b',
]

[[note_rule]]                    # these notes are raised in the queue too
name = "Notes on my 1:1"
subject = '^Weekly 1-2-1 - Alex$'   # the meeting's subject, or the email's (optional)
sender = 'pat@example\.com'         # who wrote it: "name address" (optional)
# organiser = '...'                 # the meeting's organiser: "name address" (optional)
why = "Pat's notes on changes to our 1:1 are worth reading"
```

- **`ignore` (1.34.0): your organisation's disclaimer, or anything else that isn't a note.** Each is a regular
  expression (Python's dialect, as the rules use; matched ignoring case) tried against each line of the email in turn:
  where one first matches, the rest of the email from there on is dropped, and what came before it on that line is
  kept. So a pattern for the disclaimer's opening words is enough. Write them as single-quoted TOML strings, so a
  backslash stays a backslash. They're added to the built-in ones, which are always on and kept generic:

  | Built-in pattern | Catches |
  |---|---|
  | `\bthis (e-?mail\|message\|communication)\b[^.]{0,100}?\b(private\|confidential\|privileged)\b` | "This message is private and confidential", "This email and any attachments are confidential" |
  | `\bif you have received this (e-?mail\|message\|communication\|transmission) in error\b` | The usual "received this in error" |
  | `\bif you are not the (intended\|named) (recipient\|addressee)\b` | "If you are not the intended recipient..." |
  | `\bany (views\|opinions)( or opinions)? (expressed\|presented\|contained) in this (e-?mail\|message)\b` | "Any views or opinions expressed in this email..." |
  | `\bproud to be an? (certified )?b ?corp(oration)?\b` | "Proud to be a certified B Corporation" |
  | `\bplease consider the environment\b` | "Please consider the environment before printing" |
  | `\bscanned for (viruses\|malware)\b` | "This email has been scanned for viruses" |
  | `\bregistered (office\|in england\|in scotland\|in wales\|in northern ireland\|in ireland)\b` | Company registration lines |
  | `^\W*(disclaimer\|confidentiality notice\|legal notice)\b` | A line headed "Disclaimer:" |
  | `^your (meeting )?request (was\|has been) (accepted\|declined\|tentatively accepted)\b` | A room's or resource's automatic answer |
  | `\bsent by microsoft (365\|exchange)\b` | Its "Sent by Microsoft 365" line |

- **`[[note_rule]]`: a note on a named meeting is raised in the queue as well**, once per email, as an item to read
  (`"type": "note"`), while the action still happens as before and the email still goes to Deleted Items:

  ```
    3. 2026-11-12  pat@example.com
       New Time Proposed: Weekly 1-2-1 - Alex
       [Notes on my 1:1] WORTH A LOOK: Accepted Pat Lee's new time for 'Weekly 1-2-1 - Alex', Fri 13 Nov 12:00–12:30. Pat Lee wrote: "Running late from another meeting - can we start at 12?"
  ```

  Every condition given must hold, and at least one is needed. Patterns ignore case; `sender` and `organiser` match
  the person's name and address together, as `[[invite_rule]]`'s `organiser` does. Only an email with a note is
  raised. It stays queued until you `keep <n>` or `clear` it; `delete`, `file`, `forward` and `handle` refuse it, as
  its email has already gone. It works with `quote_in_deleted = false` too.
- **Settings are checked strictly:** an unknown key in `[notes]` or a `[[note_rule]]`, a rule with no condition, an
  `ignore` that isn't a list of patterns, or a pattern that isn't a valid regular expression is an error. **Keep the
  `[[note_rule]]` tables together.** Versions before 1.31.0 refuse `[notes]`, `[[note_rule]]` and `notes_file`, and
  versions before 1.34.0 refuse `ignore`, so add them only after upgrading.

## Restoring an email: `restore` (1.32.0)

An email mail-triage deleted is in Deleted Items, so a rule that caught the wrong one could always be undone in
Outlook. `restore` does it from the command line (and from anything built on it): **it moves the email back to the
Inbox, once you've seen what it will move.**

```
mail-triage deleted
3 deleted, 2026-11-20 09:00 to 2026-11-23 09:00:

  Vendor newsletters (2)
    6. 2026-11-20  offers@news.example.com: Weekly offers
    8. 2026-11-23  offers@news.example.com: Your invoice for November  [restored to the Inbox 2026-11-23 09:05]

  Emails deleted by hand (1)
    7. 2026-11-21  someone@elsewhere.example.org: A question

Back to the Inbox: `mail-triage restore <n>` (a preview; --yes to move it).

mail-triage restore 6
Would move this email from Deleted Items back to the Inbox:
  From      offers@news.example.com
  Subject   Weekly offers
  Received  2026-11-20 08:00:00 UTC
  Deleted   2026-11-20 09:00, rule "Vendor newsletters"
  Goes to   the Inbox, read as it is (its read state isn't changed)
  Then      mail-triage leaves it alone: no rule deletes it again, and it isn't queued as new
Nothing moved. Run again with --yes to restore it: `mail-triage restore 6 --yes`.

mail-triage restore 6 --yes
...
Restored to the Inbox (read). mail-triage leaves it alone from now on.
```

- **Which emails:** any `deleted` record of an email that went to Deleted Items: a rule's delete, a check that passed,
  a handler whose `then` is delete, the invitation and cancellation emails and accepted proposals the sweeps tidy, and
  (since 1.32.0) `delete` by hand. Not a calendar change, an email filed or forwarded and left in its folder, or a Sent
  Items message (restore that in Outlook): those are refused, saying why, with exit 2.
- **Numbers and ids.** `deleted` numbers every record, and the number stays the record's own while it's kept (60
  days): a new one takes the next number, and pruning old ones doesn't renumber the rest, so `deleted` and `deleted
  --all` agree. Each record also has an id (12 hex characters, from what it records, so it never changes), which
  `deleted --json` gives; `restore` takes either, or the email's internet message ID. A program should use the id.
- **Finding it.** Since 1.32.0 each record keeps the email's internet message ID, which Graph keeps when an email
  moves; `restore` looks for it in Deleted Items by that. An older record is matched by its received time (within the
  second Graph gives: Exchange keeps finer times, so an exact match finds nothing; fixed in 1.32.1), sender and
  subject; if more than one email in Deleted Items matches, it's refused (restore it in Outlook). An email no longer in
  Deleted Items (emptied, or moved in Outlook) is refused; one already back in the Inbox is said to be, and `--yes`
  then only records it as restored.
- **Without `--yes` it only shows what it would move**: sender, subject, when it was received, when and why it was
  deleted (the rule, or by hand), and that it goes to the Inbox with its read state as it is. Nothing is moved and
  nothing recorded.
- **With `--yes` it moves it once** (under the run lock, so the watcher can't act on it meanwhile), reads it back in
  the Inbox, logs it, and records it as restored: `deleted` shows `[restored to the Inbox <when>]`. Its read state is
  left as it is (a rule's delete marked it read, so it comes back read). Restoring one already restored does nothing.
- **It isn't deleted again, and it isn't raised as new.** Restoring counts as keeping it: the email is recorded as
  raised (the state file), which every pass of a run skips, so the rule that deleted it leaves it alone, even when that
  rule acts in the Inbox, and it isn't queued: you've just chosen it, and it's in your Inbox. It's also recorded as
  `restored:<internet message ID>`, which the requests sweep skips, so a restored invitation email isn't tidied away
  again either. Other emails the rule matches are deleted as before.
- **A move whose answer is lost is never resent.** It's recorded in `unconfirmed_file` (as `restore:<id>`, with the
  email's internet message ID), like every write by hand, kept from the rules meanwhile (in case it went), shown by
  `deleted` as `[restore may have gone: check the Inbox]`, and exits 1. The next `restore` of it looks in the Inbox:
  there, and the record is cleared and it's marked restored; not there, and it's skipped (exit 1) until you've checked
  Outlook and run it with `--again --yes`, which moves it once more.
- **Exit codes:** 0 for a preview, a restore, or nothing to do; 1 when the move's answer was lost, Microsoft refused
  it, or it was skipped for an earlier lost one; 2 when it was refused before anything was sent. A journal run
  (`--writes journal`) moves and records nothing.

## Undoing a keep: `kept` and `requeue` (1.33.0)

`keep` takes an item off the queue and leaves it where it is. Since 1.33.0 each item it takes off is recorded exactly as
it was in the queue (every field: the recommendation, the clashes, the check), in **`kept_file`** (top level; default
`%LOCALAPPDATA%\mail-triage\kept.json`; runtime state), so it can be put back:

```
mail-triage kept
  1. 2026-11-23  someone@example.org
     Quick question about the migration
     [no rule matched] kept 2026-11-23 09:14:03
`mail-triage requeue <n>` puts one back on the queue.
mail-triage requeue 1
```

- **`requeue <n|id> ...`** puts each back on the queue **as it was, at the end**, so `list` shows it again with the next
  number(s); it's taken off the kept record. It takes the number `kept` shows, or the item's id (the Graph id `list`
  and `keep` use), or its internet message ID; the latest record if the same item was kept twice.
- **Local only**: neither `keep` nor `requeue` reads or writes the mailbox. Like any queued email, one that has left its
  folder since (moved or deleted in Outlook) drops off the queue at the next run, and an invite answered in Outlook
  meanwhile drops off as any answered invite does.
- **Refused, changing nothing**: a reference nothing kept matches (exit 1), or an item that's in the queue already
  (raised again meanwhile), saying as which number.
- **Numbers never change** while a record is kept, and aren't reused. A record goes when it's requeued, or after 60 days.
  Items kept before 1.33.0 weren't recorded, so can't be requeued. `clear` isn't recorded either: it's "mark all seen".
- `kept --json`: each record's `n`, `kept` (local time), `id`, `key`, `type`, `from`, `subject`, `received`, `rule` and
  `recommendation`.
- `requeue` takes the run lock, as `keep` and `clear` do, so a run in progress can't write back a queue it has changed.

## The shared activity journal (1.33.0)

With **`journal_file`** set (top level, or in the base file so every tool shares it: by convention
`journal_file = "%EA_LOCAL%/journal.jsonl"`), each thing mail-triage does is also **one JSON line in a journal shared by
the tools**, written through background-tools-lib's
[ActivityJournal](https://github.com/gareth-jones-zen/background-tools-lib#activityjournal), for a "while you were
away" view. Without it, nothing is written (the default). It isn't `--journal`, which is where `--writes journal`
records the writes it didn't send.

```json
{"id":"3f9c0a1b2c4d","when":"2026-11-25T07:42:10.512+00:00","tool":"mail-triage","what":"delete","by":"auto","subject":"Your weekly digest","rule":"Vendor newsletters","why":"Read on the web if at all","item":"<abc123@news.example.com>","undo":"mail-triage restore 3f2a9c1b7d40","sensitivity":"private"}
```

- **Only what really happened**: never a dry run, a preview, or a write `--writes journal` or `refuse` didn't send. A
  preview rule (`act = false`) writes no line. An automatic calendar change whose answer was lost has
  `"outcome": "unconfirmed"`.
- **Never a message body.** The subject, as `list` and `deleted` show it, with `"sensitivity": "private"` so a screen
  shown to others can hide it; a line with no subject (`clear`) is `normal`.
- **Writing it never fails or undoes the action**: a problem is logged (`journal: couldn't write to ...`) and the run
  carries on.
- `by` is `auto` for what a run (the watcher) did, `hand` for a command. `rule` is the rule's name, the heading for
  what isn't a rule (`Answered invitations`, `Declined: on leave`...), or `by hand`. `why` is what the record says (a
  check's result, what a handler did) and then the rule's own `why` from the settings. `item` is the email's internet
  message ID, or the event's id for a calendar change.

| `what` | When | `undo` |
|---|---|---|
| `delete` | a rule, a check that passed, a handler's `then`, the requests sweep, `delete` by hand; Sent Items' kinds | `mail-triage restore <id>` for an email in Deleted Items (the id `deleted --json` gives); none from Sent Items |
| `file` | a rule, a handler's `then`, `file` by hand, Sent Items' forward copies | none (move it back in Outlook) |
| `forward` | a forward rule, `forward --yes` | none: it's gone to someone |
| `handle` | a handler that leaves the email in its folder | none |
| `accept`, `tentative`, `decline` | answered without asking (no clash, already accepted and shortened, days off), `invite --yes`, `respond --yes`, `leave --decline --yes`; a double-booking rule's decline | `mail-triage respond <event> decline` (or `accept`) for one meeting or occurrence; none for a whole series answered without asking |
| `move` | a double-booking rule, `[one_to_ones]`/`[catch_ups]`, a new time proposed and accepted, `move --yes` | `mail-triage move <event> <old start> <old end>`, where it's known and on one day |
| `cancel` | your meeting on a day off, a 1:1 or catch-up cancelled, `cancel --yes` | none: attendees were told |
| `remove` | your own block on a day off, `cancel --yes` of a block | none |
| `hold`, `send-invite` | `hold --yes`, `send-invite --yes` | `mail-triage cancel <event>` |
| `send-draft` | `send-draft --yes --seen` (1.36.0); one whose answer was lost and couldn't be settled has `"outcome": "unconfirmed"` | none: it's gone to someone |
| `keep` | `keep` | `mail-triage requeue <id>` |
| `requeue` | `requeue` | `mail-triage keep <id>` |
| `restore` | `restore --yes` | `mail-triage delete <Graph id>` (the email in the Inbox) |
| `clear` | `clear` | none |

An `undo` is the command as you'd type it: those that write to Microsoft preview without `--yes`, as always, so a UI
shows the preview first; `keep` and `requeue` are local and act at once. Reading the journal back (since a time, by
tool) is the library's `Journal.Read`; the file's format is in its README.

## The pause and the outbound guard (1.45.0)

Every write mail-triage makes to Microsoft goes through background-tools-lib's
[write door](https://github.com/gareth-jones-zen/background-tools-lib#writedoor-v01-11-dec-2026): **right-hand's pause first, then,
for a send with text, the outbound guard.** `mail-triage capabilities` prints `pause` and `outbound-guard`, one a
line, for right-hand's `pause status`.

```toml
pause_file = "%EA_LOCAL%/pause.json"   # usually in the base file, beside journal_file
org_domains = ["example.com"]          # the guard's "inside"; default: [send_draft] internal_domains, else your own domain

[review]                               # where a pause/held item goes (base-config's [review] fills in the rest)
```

The guard's settings are `outbound-guard-kit.toml` (required: without it **every send is held**), any
`outbound-guard-<org>.toml` and the owner's `outbound-guard.toml`, read from the folder this settings file is in.

### The pause

With no `pause_file`, or no file there, nothing is paused. A pause file that's there but won't read holds every write,
by hand too, until `right-hand resume` rewrites it.

| Who writes | Soft pause | Hard pause |
|---|---|---|
| **A run** (the watcher, `run`): deletes, filing, forwards, mark read, invite answers, days-off declines and cancellations, double-booking moves and declines, 1:1 and catch-up moves and cancellations, accepted proposals, decline-driven moves, the requests sweep, Sent Items | held | held |
| **You**, a command with `--yes` | goes, and says so | refused: exit 2, nothing sent or recorded |

- **A run that meets the pause writes nothing and fails nothing.** Each email or meeting is left as it is for a later
  run: not queued, not recorded as done. Each held write is counted once per pause, however many runs see it, in one
  `pause/held` item in the review queue ("mail-triage: 4 forwards and 2 invite answers held while paused"). The run's
  log says `paused: N automatic write(s) held this run`. A write the run doesn't ask about first is still refused at
  the door, and the run stops there (`done: stopped by the pause`).
- **After the pause, the quiet writes are made** (a rule's delete or filing, tidying the requests folder, removing a
  cancelled meeting or your own block, Sent Items): they tell no one.
- **A write that tells someone is raised instead of made** when the pause held it, or when what triggered it arrived
  during a pause (an email's `receivedDateTime`, an invitation's or meeting's `lastModifiedDateTime`), even a pause
  that has ended: a forward, an invite answer, a decline, a move or cancellation with a note, an accepted proposal.
  It's queued with why:

  ```
  RAISED, not done: held while paused (Wed 16 Dec 17:30 to Mon 4 Jan 09:00: leave). The rule would have declined it,
  on your day off. To do it now: `mail-triage respond AAMk... decline --note "On annual leave 16/12 to 18/12"`.
  Then `mail-triage keep <n>`.
  ```

  An email's forward becomes a review item ("arrived while paused (...): not forwarded on its own; the rule would
  forward to ..."); an invitation or a proposed new time stays queued with `RAISED, not answered (accepted) on its
  own: ...` before its recommendation; a double booking, a 1:1 or catch-up, or a decline's move is queued as its usual
  item with the reason in front; a days-off decline or cancellation is a `held-while-paused` item, kept or cleared
  like any other (`delete`, `file`, `forward` and `handle` refuse it, as it isn't an email). The writes a pause held are remembered
  in `mail-triage-held.json` beside `state_file`, emptied when a new pause starts.
- **By hand**, a preview says what `--yes` would meet: `With --yes: ...`. A hard pause refuses `--yes` before anything
  is recorded (so no "sending" record is left for a send that never started).

### The outbound guard

Every send with text is read by the guard right before it goes; a preview shows its findings, masked, each with the
flag that overrides it.

| Send | What the guard reads |
|---|---|
| `send-draft` | the subject, the body as stored, everyone it goes to, and each attached file it can read (text, markdown, HTML, .docx, .pptx); another kind of file is held as unread until `--allow unread:NAME`; inline images aren't read |
| `send-invite` | the subject, the description, everyone invited |
| `series-change` | the new series' subject and description (with the note), everyone invited; step 2 and `--whole` send no text of their own |
| `respond`, `cancel`, `invite`, `leave --decline` | the note, to the organiser or the attendees (`invite`'s organisers aren't in the queue, so it's checked as going outside) |
| `forward` (by hand or a rule) | the comment; and, when anyone it goes to is outside `org_domains`, the forwarded email's subject and body (its attachments aren't read) |
| a run's own notes (`leave_note`, `bank_holiday_note`, a double-booking rule's `note`, `[one_to_ones]` notes) | each distinct note once a run, to the people it goes to |

- **By hand, a finding holds it**: exit 2, nothing sent, the findings on standard error (a need-to-know term as its
  alias, never the term). `--allow-term "ALIAS"` or `--allow ID` (repeatable, on the commands above) overrides one, on
  the record: one `override` line in the journal after the send.
- **A run's send the guard holds is queued for you instead**, never overridden: a forward as a review item
  (`held by the outbound guard: ...: not forwarded, nothing sent`), a decline or cancellation as a
  `held-while-paused` item (a double booking's or a 1:1's as its usual item) whose command asks for your own note in
  place of the settings' one.
- **Nothing mail-triage writes carries a held term**: its log lines, the journal's subject and why, the raised items'
  text and the pause/held item show the alias.
- A guard that can't read its settings holds every send, and says so.

## JSON for other programs: `list --json` and `deleted --json`

Both print UTF-8 JSON: an array, `[]` when there's nothing.

**`list --json`** is the queue file's `review` list as it is (unchanged since it was added): each item's `n`, `id` (the
Graph id, or the meeting's for a calendar item), `key`, `folder`, `received`, `from`, `subject`, `preview`, `rule`,
`check` when there is one and `webLink`; a calendar item or a note also has `type` (`invite`, `one-to-one`,
`double-booking`, `own-meeting`, `note`; an email has none) and an invite its `recommendation` and the rest described
under [The queue file](#the-queue-file).

**`deleted --json`** (1.32.0), with `--all` for everything kept: each record, oldest first:

```json
[
  {
    "n": 6,
    "id": "3f2a9c1b7d40",
    "message_id": "<abc123@news.example.com>",
    "from": "offers@news.example.com",
    "subject": "Weekly offers",
    "received": "2026-11-20T08:00:00Z",
    "deleted_at": "2026-11-20T09:00:01.123456",
    "folder": "Newsletters",
    "rule": "Vendor newsletters",
    "did": null,
    "note": null,
    "restorable": true,
    "why_not": null,
    "restored": null,
    "restored_at": null
  }
]
```

- `n` and `id` are what `restore` takes; `message_id` is the email's internet message ID (null for an older record or
  a calendar change). `received` is Graph's (UTC); `deleted_at` is local time, as the record keeps it.
- `rule` is the rule's name, the heading for what isn't a rule (`Answered invitations`, `Holds`...), or **`by hand`**
  for an email you deleted with `delete`.
- `restorable` is whether `restore` would try it: an email that went to Deleted Items and isn't restored. Otherwise
  `why_not` says why (a calendar change, filed, already restored...). Whether it's still in Deleted Items is only known
  when `restore` looks.
- `restored` is null, `"restored"`, or `"unconfirmed"` (the move's answer was lost: `restore` of it again checks the
  Inbox and settles it); `restored_at` is when.
- An "Emails sent" record (`send-draft`, 1.36.0) is never `restorable`: `why_not` is "it was sent, not deleted: a sent
  email can't be brought back".

**`drafts --json`** (1.36.0), with `--all` for every draft: each draft, newest change first: `n` (its number now),
`id` (the short id, stable: what a program should pass to `send-draft`), `graph_id`, `subject`, `modified` (Graph's,
UTC), `to`, `cc` and `bcc` (counts), `external` (count), `attachments` (count, inline ones included), `kind` (`new`,
`reply`, `reply-all`, `forward`, `can't tell`), `sendable`, `why_not` (null, or why it can't be sent) and `state`
(null, or `sending`, `sent`, `unconfirmed` from `sent_drafts_file`).

## Asks still waiting: `threads --waiting-on them` (1.44.0)

**Your own emails that asked someone for something and have had no reply for N working days**, one per conversation,
for a program to turn into proposed waiting-fors (the right-hand kit's quiet-threads pack joins them with teams-post's
`quiet`). It **only reads**: Sent Items, the conversations, your calendar and the directory. Nothing is written to the
mailbox, nothing is sent, and nothing is stored; there's no run lock.

```
mail-triage threads --waiting-on them            # a line per ask, then the counts
mail-triage threads --waiting-on them --json     # the JSON below, on its own
mail-triage threads --waiting-on them --out FILE # the JSON to a UTF-8 file, and the summary line
mail-triage threads --max-days 30 --out FILE     # a one-off backtest further back than the settings allow (up to 60)
```

`--min-days N` and `--max-days N` (working days) override the settings for one run. `--waiting-on me` (the asks others
are waiting on you for) isn't built yet: it's refused with exit 2. The conversation reader it will use is the same one.

### What counts as an ask

- **The window:** messages sent between `min_working_days` (default 3) and `max_working_days` (default 15, at most 15)
  working days ago. **A working day** is a weekday that isn't a whole day off by `[leave]` (your leave, or a bank
  holiday, read from your calendar as the rest of mail-triage reads them); a half day counts. The day it was sent isn't
  counted and today is: an email sent on Monday is 3 working days quiet on Thursday. If the calendar can't be read,
  only weekends are left out, and the JSON says so.
- **Only the newest message you sent in each conversation counts.** A later one replaces the earlier ask (and, if it's
  too recent, there's nothing yet).
- **Left out, each counted under `excluded`:** `meeting` (meeting requests, updates, cancellations and responses, by
  Graph's message type or the `IPM.Schedule.*` class, never by subject); `automated` (an automatic or rule reply, a
  delivery or read report, a recall, by message class; a forward a `forward` rule made); `too_recent`; `to_self` (no one
  in To but you); `skip_people` (everyone in To is in `skip_people`); `crowd` (more than `max_recipients` people in To:
  **CC never counts as asked**); `external` (anyone in To outside your domains, unless `external = true`); `fyi`
  (`skip_subjects`, `skip_phrases`, or thanks in under 15 words with no `?`); `no_signal` (no `?` and no request phrase,
  with `require_signal`); `group` (an address of yours in To that isn't a person in the directory: a distribution list);
  `replaced` (a later message of yours in the conversation that isn't in Sent Items).
- **Only the new text is read:** Graph's `uniqueBody` (the message without the quoted history), cleaned as a meeting
  email's note is (1.31.0: quoted history, your signature, `[notes] ignore` boilerplate), cut to 1,500 characters. A
  `?` counts only outside links and quoted text, in the text or the subject (RE:/FW: aside).
- **A reply** is any later message in the conversation, in any folder, from someone other than you, that isn't a
  draft, a meeting message or an automatic reply. From one of the people asked: `replied`. From anyone else (a
  colleague answering for them): `replied_by_other`. An automatic reply from someone asked sets `auto_replied`.
- **Replied somewhere else:** each asked person's mail to you since the ask, in other conversations, is listed under
  their `contact_since` (up to three, newest first). It closes nothing.
- **Personnel and need-to-know threads keep their text out:** a subject or text matching `personnel_patterns` or
  `never_terms` is `sensitive`; its `text` and its contacts' `preview`s are null. The subject and link stay.

### Settings: `[threads]`

All optional, read strictly. Patterns are Python's dialect, matched ignoring case.

```toml
[threads]
# min_working_days = 3        # N: quiet this long before it's an ask waiting
# max_working_days = 15       # how far back (1 to 15)
# max_recipients = 3          # more people than this in To isn't an ask of anyone; CC never counts
# external = false            # asks of people outside your domains ([send_draft] internal_domains, else your address's)
# require_signal = true       # a `?` or a request phrase is needed
# skip_people = []            # addresses never counted as asked (patterns), e.g. ['^servicedesk@']
# skip_subjects = ['^FYI\b', '\bfor info\b', '\bno action\b']
# skip_phrases = ['\bno need to reply\b', '\bnothing needed\b']
# ask_phrases = [...]         # default: can/could/would you, please, let me know, any update, by <day or date>, when can
# personnel_patterns = [...]  # default: review(s), performance, sick(ness), absence(s), disciplinary, grievance(s),
#                             # salary/salaries, pay, health, family (whole words)
# never_terms = []            # words (not patterns) that keep a thread's text out too
# lookup_scope = "User.ReadBasic.All"   # the permission the directory is read with; "User.Read.All" where that's granted
```

### Permissions and reads

**No new consent:** Mail.Read for Sent Items, the conversations and `uniqueBody`; the calendar as mail-triage already
reads it; `lookup_scope` for the directory. When the directory can't be read (not granted, or refused), nothing is
dropped as a group and `directory` says `unavailable`.

The reads: the calendar once; Sent Items over the window, a page of 50 at a time, with each message's new text in the
listing; then, for what's left after the filters, the directory, each conversation and each asked person's mail since,
as GETs in Graph `/$batch` calls (background-tools-lib's `BatchGetAsync`: the Outlook cap kept, up to 20 a call, a 429
or 5xx retried per request after its Retry-After). A page's `@odata.nextLink` is read in the next round. **A 429 that
outlasts those retries, or a lost network, just after the laptop wakes is held and the read tried again quietly**
(`settle_minutes`, as a scheduled run is); otherwise it fails with exit 1 and a line on standard error. Log lines go
to the log file only, so `--json`'s output is the JSON alone.

### The JSON

```json
{
  "waiting_on": "them",
  "channel": "mail",
  "today": "2026-12-10",
  "window": {"from": "2026-11-19", "to": "2026-12-07", "min_working_days": 3, "max_working_days": 15, "days_off": "calendar"},
  "directory": "checked",
  "read": {"sent": 40, "conversations": 31, "batched_requests": 12, "batch_rounds": 2},
  "excluded": {"external": 3, "fyi": 2, "meeting": 6, "no_signal": 11, "too_recent": 5},
  "candidates": [
    {
      "key": "AAQkAD...|<abc@mail.example.com>",
      "channel": "mail",
      "conversation_id": "AAQkAD...",
      "message_id": "AAMkAG...",
      "internet_message_id": "<abc@mail.example.com>",
      "web_link": "https://outlook.office365.com/owa/?ItemID=...",
      "from": {"name": "Alex Smith", "address": "alex@example.com"},
      "sent": "2026-12-07T10:00:00+00:00",
      "asked": "2026-12-07",
      "own_sent": ["2026-12-01", "2026-12-07"],
      "quiet_working_days": 3,
      "to": [
        {"name": "Pat Lee", "address": "pat@example.com", "external": false, "directory": "person",
         "contact_since": [{"channel": "mail", "when": "2026-12-08T09:00:00+00:00", "link": "https://...", "message_id": "<def@...>",
                            "conversation_id": "AAQkAE...", "subject": "Figures", "preview": "About the figures: ...", "sensitive": false}]}
      ],
      "cc_count": 1,
      "external": false,
      "subject": "Budget for Q1",
      "text": "Hi Pat,\nCould you send me the figures for Q1 by Friday?",
      "sensitive": false,
      "sensitive_why": null,
      "signals": ["question", "could you", "by friday"],
      "replied": false,
      "replied_by_other": false,
      "auto_replied": false,
      "reply": null
    }
  ],
  "took_seconds": 6.2,
  "graph_calls": 14
}
```

- `key` is the conversation id and the ask's internet message ID (the sent message's id that survives a move), joined
  by `|`: a new message of yours in the thread is a new key. `sent` and every `when` are local time with the offset;
  `asked` is `sent`'s local day. `from` is who sent the ask (you, as Sent Items has it).
- `own_sent` (1.47.0) is the local day of each message of yours in the conversation, oldest first, the ask included
  (one message gives one date): drafts, automatic replies and meeting messages left out. It comes from the
  conversation read already made for the reply check, so it costs no call, and it reaches back before the window: a
  program asking "did I raise a waiting-for when I first asked?" (the kit's quiet-threads de-dup) measures from any of
  them, not only the newest.
- `window.to` is the last day whose messages are quiet long enough; `window.days_off` is `calendar` or `weekends only`.
- `directory` per person is `person` or `unknown` (outside your domains, or the directory unread; a group is left out,
  so never listed); the top-level `directory` is `checked`, `unavailable` or `not needed`.
- `reply` is the first reply: `from` (`name`, `address`), `when`, `link`, `message_id`, and `by_asked` (one of the
  people in To). Every candidate is listed, replied or not, so a program can drop a proposal whose reply has landed.
- `sensitive_why` is `personnel` or `never_terms`; then `text` and the contacts' `preview`s are null. A contact's own
  `sensitive` is true when its preview is withheld (the thread's, or its own subject or first words, matched).
- `graph_calls` counts each request, each page and each request in a batch.

## Who has written to you since: `written-since` (1.46.0)

**For each person, with a date, the mail they've sent you since then**: for a program that asks, of every waiting-for
(`[Waiting: Alex Morgan, ...]`), "has Alex written to you since it was raised?" (the right-hand kit's quiet-threads pack,
for hand-added waiting-fors as well as its own). It **only reads**: the directory, for a name, and the person's mail.
Nothing is written to the mailbox, nothing is sent, and nothing is stored; there's no run lock.

```
mail-triage written-since --who "Alex Morgan" --since 2026-11-20                 # a line per person, then the count
mail-triage written-since --who "Alex Morgan" --since 2026-11-20 --who sam.rivers@example.com --since 2026-12-01 --json
mail-triage written-since --who "Alex Morgan" --who "Sam Rivers" --since 2026-11-20   # one --since for all of them
mail-triage written-since --in asked.json --json                                 # the list from a file
```

- **Who** is a full name, an address, or `Name <address>`. **A name is looked up in the directory** (`[threads]
  lookup_scope`, as `threads` reads it): a display name equal to it (ignoring case) wins, else the one display name
  starting with it. None is `unresolved` (`not_found`), several are `ambiguous` with up to ten `candidates`. When the
  directory can't be read (not granted, or refused), every name is `unresolved` (`directory_unavailable`) and addresses
  are still read. Someone outside the organisation needs their address.
- **Since** is a date (`YYYY-MM-DD`, from the start of that day, local time) or an ISO time with its offset
  (`2026-11-20T09:30:00+00:00`, or `Z`). Give one `--since` for each `--who`, in order, or one for all of them.
- **`--in FILE`** is a JSON list instead: `[{"who": "Alex Morgan", "since": "2026-11-20", "key": "waiting#3"}, ...]`;
  `key` is optional and comes back as it was given, so a caller can match each answer to its item. Not with `--who`.
- **Each message** is from them, received since the date, in any folder (Deleted Items too), newest first, up to 25
  (`more` says when there were others). **Left out, each counted under the person's `excluded`:** `automated` (an
  automatic or rule reply, a delivery or read report, a recall, by message class), `meeting` (meeting requests,
  updates, cancellations and responses, by Graph's type or the `IPM.Schedule.*` class), `draft`, and `own` (yours:
  only when the person is you).
- **A personnel or need-to-know message keeps its preview out:** a subject or preview matching `[threads]
  personnel_patterns` or `never_terms` is `sensitive`, its `preview` null. The subject and link stay, as `threads`'
  do.
- **Exit codes:** 0 whatever was found (an unresolved or ambiguous person is in the output); 1 when the read failed
  (a sign-in needed, or Graph still failing after the retries); 2 for a bad list (a missing `--since`, a date that
  isn't one, `--in` that isn't the list above or isn't there), before anything is read.

**The reads**, as GETs in Graph `/$batch` calls: one round for the names (the directory, with `lookup_scope`), then one
for everyone's mail (Mail.Read: `from/emailAddress/address eq '...' and receivedDateTime ge ...`); a person given twice
is read once, from the earlier date. A 429 that outlasts the batch's retries just after the laptop wakes is held and the
read tried again quietly, as `threads`' is. Log lines go to the log file only, so `--json`'s output is the JSON alone.
**No new consent**, and no settings of its own: it uses `[threads]`' `lookup_scope`, `personnel_patterns` and
`never_terms`.

```json
{
  "channel": "mail",
  "today": "2026-12-12",
  "directory": "checked",
  "read": {"batched_requests": 3, "batch_rounds": 2},
  "people": [
    {
      "key": "waiting#3",
      "who": "Alex Morgan",
      "since": "2026-11-20",
      "status": "resolved",
      "reason": null,
      "name": "Alex Morgan",
      "address": "alex.morgan@example.com",
      "candidates": [],
      "count": 1,
      "more": false,
      "messages": [
        {
          "received": "2026-12-01T10:30:00+00:00",
          "subject": "Figures",
          "conversation_id": "AAQkAD...",
          "message_id": "AAMkAG...",
          "internet_message_id": "<abc@mail.example.com>",
          "web_link": "https://outlook.office365.com/owa/?ItemID=...",
          "to_you": "to",
          "preview": "Here are the figures you asked for.",
          "sensitive": false,
          "sensitive_why": null
        }
      ],
      "excluded": {"automated": 1}
    },
    {
      "key": null, "who": "Sam Rivers", "since": "2026-11-20", "status": "ambiguous", "reason": null, "name": null, "address": null,
      "candidates": [{"name": "Sam Rivers", "address": "sam.rivers@example.com"}, {"name": "Sam Rivers", "address": "sam.rivers2@example.com"}],
      "count": 0, "more": false, "messages": [], "excluded": {}
    }
  ],
  "took_seconds": 1.4,
  "graph_calls": 3
}
```

- `people` is in the order given. `status` is `resolved`, `unresolved` or `ambiguous`; `reason` (unresolved only) is
  `not_found`, `directory_unavailable` or `invalid_address`. `name` is the directory's, or for an address the name on
  their mail (null if none came).
- `since` is the date as given, or a time as local time with its offset; `received` is local time with the offset.
- `to_you` is `to` (you're in To), `cc` (in CC) or `other` (neither: through a distribution list, or BCC); `unknown`
  when the settings have no `email`.
- `conversation_id` lets a caller tell a reply in a thread it's tracking (`threads`' `conversation_id`) from mail
  about something else.
- `graph_calls` counts each request in a batch.

## Sent Items: tidied by kind, never real mail

With a `[sent]` section (1.19.0), mail-triage tidies **Sent Items** too. It works by Graph's message type, never by
subject, so only these are ever touched:

| Kind | What it is (Graph's `meetingMessageType`) |
|---|---|
| `invites` | meeting requests and updates you sent (`meetingRequest`) |
| `forwarded_invites` | (1.21.0) meeting requests you **forwarded** for someone else's meeting: a `meetingRequest` whose `from` is the organiser and whose `sender` is you (your own invitations have both as you; never told by the "FW:" subject). **When `forwarded_invites` isn't set, `invites` governs them**, so they go with your invitations; set it (and `forwarded_invites_days`) to treat them differently, e.g. `"off"` to keep them. The preview shows them on their own line |
| `cancellations` | cancellations you sent (`meetingCancelled`) |
| `responses` | your accepts, tentatives and declines (`meetingAccepted`, `meetingTenativelyAccepted`, `meetingDeclined`), and (1.20.0) Outlook's **Follow** notifications ("Following: …", sent when you follow a meeting you can't attend). Graph types those as responses but with no meetingMessageType it names, so they're told by their message class, `IPM.Schedule.Meeting.Resp.Tent.Follow`, never by subject; the preview shows them as "follows" |
| forwards | the Sent Items copy of a forward a `forward` rule made, when that rule has `file_sent` |

```toml
[sent]
invites = "immediately"        # "off" (the default), "immediately", "after_meeting" or "after_sending"
cancellations = "immediately"
responses = "after_sending"
responses_days = 7             # with after_meeting or after_sending: that many days after the meeting ends, or after you sent it
# sent_file = "%EA_LOCAL%/mail-triage-sent.json"   (top level: how far it has read, and what waits for its time)

[[rule]]                       # a forward rule: its Sent Items copies are moved (never deleted) beside the originals
action = "forward"
to = 'Suppliers/Notices'
file_sent = 'Suppliers/Notices'
```

- **A kind left out is off**, so a new `[sent]` does nothing until you choose. Forwards are filed whenever there's a
  `[sent]` and the rule has `file_sent`.
- **Never touched:** anything else (real correspondence, other meeting messages), Drafts and the Outbox. **A message
  with attachments is never deleted**, whatever its kind: it's skipped and listed. Forwards are only ever moved.
- **Deletes go to Deleted Items** (recoverable). Each delete and move is listed by `mail-triage deleted`, under
  "Sent Items: <kind>".
- **`mail-triage sent` previews:** per kind, how many, the oldest and newest, what would be deleted, moved, left waiting
  or skipped (and why). **`mail-triage sent --yes` does it.** The first `--yes` reads the whole of Sent Items; from
  then on each run (and the watcher) reads only what was sent since, plus what was waiting for its time. Until that
  first `--yes`, a run leaves Sent Items alone.
- `after_meeting` uses the meeting's end time as the message gives it (for a series, its first occurrence).
- A Sent Items problem is logged and never stops the triage run.


## Holds: a time kept for a meeting you'll send yourself

`mail-triage hold START END SUBJECT [--body TEXT | --body-file FILE] [--location TEXT | --room ROOM] [--online] [--yes]`
puts an event in your own calendar, shown as busy, **that invites no people, ever**: there's no option to add one, and
the write refuses an event with a person on it, because an attendee is sent an invitation the moment the event exists.
It's for holding a time you've chosen (a slot-finding skill proposes it): you open the hold, add the people and send it
yourself.

- START is `YYYY-MM-DDTHH:MM`, END `HH:MM` (or a full time), in local time; a past start, or an end before the start, is
  refused.
- **Without `--yes` it only shows what it would create.** With `--yes` it creates it, reads it back, prints its id and
  link, logs it, and lists it in `mail-triage deleted` under "Holds", next to what the rules moved and declined.
- `--online` makes it a Teams meeting; Microsoft adds the join details, which can't be removed afterwards.
- **A create that may have reached Microsoft is never retried**: if the call fails after it was sent, it says so and
  asks you to check the calendar, so a hold is never made twice.

### Booking a room (1.23.0)

`--room ROOM` books one meeting room with the hold. The room is added as a **resource** attendee (its mailbox accepts or
declines by itself; no person is asked) and becomes the hold's location; `--location` can't be given with it. **Only a
room listed in `[hold] rooms` can be booked**, by its address or its name (any case): anything else, a person's address
included, is refused before anything is written, and the write itself refuses any attendee that isn't a listed room.

```toml
[hold]
rooms = [
    { name = "MTG Room 3.A.1", address = "MTGRoom3.A.1@example.com" },   # the name is what Outlook shows
    "MTGRoom2.B.1@example.com",                                            # or just the address (shown as the address)
]
```

- The preview says which room it books: `"Hold: ITS", Wed 25 Nov 16:15-17:00, busy, books MTG Room 3.A.2; no people
  invited.`
- With `--yes`, it reads the hold back (up to four times, five seconds apart) for the room's answer, and says whether it
  **accepted** (booked), **declined** (usually already booked at that time: the hold stands without the room, and
  nothing is retried; pick another room in Outlook, or delete the hold and hold again with another `--room`), or hasn't
  answered yet (check the hold in Outlook). The room and its answer are in the log and in `deleted` under "Holds".
- Without `[hold] rooms`, a hold books no room.
- **`--repeat weekly|fortnightly|"every N weeks"` [`--until DATE` | `--count N`]** (1.38.0) makes the hold a series on
  the start's weekday (no end unless one is given), still with no people on it; a repeating hold starts and ends on
  the same day.

## Sending an invite: `send-invite` (1.24.0)

```
mail-triage send-invite START END SUBJECT --to ADDR[,ADDR...] [--optional ADDR,...] [--body TEXT | --body-file FILE]
                        [--room ROOM | --location TEXT] [--no-online] [--replace-hold EVENT_ID]
                        [--repeat weekly|fortnightly|"every N weeks" [--until DATE | --count N] [--check N]] [--yes]
```

Sends a meeting invitation from your own calendar to the people named, **once you've approved its exact wording**. It
finishes what a hold starts: find a time, draft the invitation (a session does it in chat), change it until it's right,
then send it. It's `hold` with people on it.

- START is `YYYY-MM-DDTHH:MM`, END `HH:MM` (the same day), in local time.
- **Without `--yes` it shows exactly what would go, and sends nothing**: the subject, date and time, the required and
  optional people (their names when the directory gives them, the address always; an address outside your own domain,
  from `email`, is marked `(external)`), the room, whether it's a Teams meeting, and the body as it will read:

  ```
  Would send this invitation from your calendar (Exchange sends it to each person):
    Subject   ITS planning
    When      Tue 01 Dec 10:00-10:30
    To        Sam Jones <sam@example.com>
              pat@partner.example (external)
    Optional  Kim Lee <kim@example.com>
    Room      MTG Room 3.A.1 <MTGRoom3.A.1@example.com> (booked as a resource: its mailbox accepts or declines)
    Teams     yes: a Teams meeting (Microsoft adds the join details; they can't be removed afterwards)
    Replies   requested; busy in your calendar
    Body:
      | Hi both,
      |
      | - the plan
      | - the risks
  Nothing sent. Run again with --yes to send it.
  ```
- **With `--yes`** it creates the meeting in your calendar with the people as required or optional attendees, and
  Exchange sends each an invitation. Shown as busy, responses requested, the reminder left to Outlook's default. Then it
  reads the meeting back (up to four times, five seconds apart) and prints its id, the attendees as stored, the Teams
  join link, the link to open it, and the room's answer. It's logged, and listed by `mail-triage deleted` under
  "Invites sent" (subject, time, how many people, the room and its answer, Teams yes or no, and "replaced hold" when
  it did).
- **A Teams meeting by default**, in person too; `--no-online` turns it off. `--location TEXT` names a place without
  booking it.
- **`--room ROOM` books a room from `[hold] rooms`**, exactly as `hold --room` does (a resource attendee and the
  location); anything else is refused, and `--room` can't be given with `--location`.
- **The body** (`--body TEXT` or `--body-file FILE`) is plain text: lines, blank lines between paragraphs, and lines
  starting `- ` as bullets. Nothing else is markdown, and everything is escaped, so it can't become markup. It's sent as
  simple HTML laid out the way Outlook writes mail.
- **Refused before anything is sent:** no `--to`; an end before the start, or on another day; a past start; something
  that isn't an address; your own address; a room's address given as a person (use `--room`); an address in both
  `--to` and `--optional`; a room not in `[hold] rooms`. The write itself refuses any person who isn't one of those
  named, and any resource that isn't a listed room.

### Never sent twice

Each send is recorded in `sent_invites_file` (top level; default `%LOCALAPPDATA%\mail-triage\sent-invites.json`) by a
hash of its start, end, subject and people (sorted; not the room): **"sending" before the create, "sent" once Microsoft
answers.** Sending the same invitation again, preview included, is refused with a message to check your calendar.

**A send whose answer was lost** (a timeout, a dropped connection or a 5xx after the request went) **stays recorded as
"sending" and is never retried**: it may have gone, and a second send would invite everyone twice. It says so, asks you
to check Outlook, and is listed in `deleted` as "MAY HAVE GONE"; if it didn't go, send it from Outlook. The create is
sent once, as every write is (only a 429, or a request that never connected, is tried again). A refusal from Microsoft (4xx) sent nothing, so the record is dropped
and you can fix it and send again. An entry is kept until the meeting has ended. A journal run (`--writes journal`)
records nothing.

### Replacing a hold: `--replace-hold EVENT_ID`

Once the invitation is confirmed created, the hold is deleted. **It's checked first, before anything is sent**: it must
be yours, a single event (not a series), its subject starting `Hold:`, with no one on it but a room; anything else is
refused with nothing sent. If the send fails, or Microsoft returns no id, the hold is left alone.

- **Why create-then-delete, not turning the hold into the invitation.** Graph can add attendees to an existing event,
  and Exchange then sends invitations, but that changes the hold in place: its time, body and Teams setting would all
  have to be patched in the same call, and how Exchange behaves when a plain appointment becomes a meeting can't be
  checked without sending to real people. Creating a new meeting and deleting the hold afterwards uses only the calls `hold` and
  `cancel` already make, and if anything fails part-way, the worst case is a hold left over, never a lost or doubled
  invitation.
- **A hold that booked the same room:** the preview warns that the room may decline the invitation as double-booked,
  since the hold still has it when the invitation is created. The hold is deleted after the send, which frees the
  room; if the room declined, the result says so: open the invitation in Outlook and add the room again (it isn't
  resent from here). A hold with a different room has that room freed when the hold is deleted.

### A recurring invitation: `--repeat` (1.38.0)

`--repeat weekly|fortnightly|"every N weeks"` with `--until DATE` or `--count N` (neither: no end) sends the invitation
as **one series**, on the start's weekday from the start's date. The preview adds `Repeats` (the pattern and range) and
`First 4` (its first dates), then checks the first `--check N` dates (default 8) against your calendar, your leave and
bank holidays (`[leave]`) and each internal person's free/busy and leave, as `series-change` does: clashes warn, they
never refuse. The never-sent-twice key includes the pattern, so a weekly and a fortnightly invitation at the same time
aren't the same send. `--until` or `--count` without `--repeat`, both together, a count under 2, or an end before the
start are refused.

## Changing a recurring series: `series`, `series-end`, `series-change` (1.38.0)

```
mail-triage series --find TEXT [--days N]          your recurring series whose subject contains TEXT
mail-triage series <event id> [--json]             one series in full
mail-triage series-end <event id> --after DATE | --no-end [--again] [--yes]
mail-triage series-change <event id> [--from DATE] [--day DAY[,DAY]] [--start HH:MM] [--end HH:MM | --minutes N]
    [--every N | --weekly | --fortnightly] [--until DATE | --count N] [--end-old-after DATE]
    [--note TEXT | --note-file FILE] [--body-file FILE] [--room ROOM | --no-room] [--check N] [--recancel]
    [--no-copy-options] [--whole] [--again] [--yes]
```

`move` changes one occurrence; these change **a series**. Any id of it works: the series itself, an occurrence or an
exception (`series --find` lists the ids). **A series you don't organise is never written**: both write commands refuse
and say so (propose the new time to its organiser instead). A one-off is refused too (`move` it).

- **`series`** reads only: the pattern in words ("every 2 weeks, Thursday 12:00-12:50, from Thu 15 Oct 2026, no
  end"), the people, room and Teams, whether any occurrence has happened yet, and the next 12 dates with what's become
  of each: as planned, **moved** (to when), **changed** (an exception at its own time), or **CANCELLED** (in the pattern
  but gone from the calendar). Weekly and daily patterns are worked out here date by date; a monthly or yearly one is
  described and its dates are Graph's (a cancelled one can't be told). `--json` for other programs, with the Teams
  `join_url` and the meeting chat's `chat_id` (1.38.1; for a post in the old chat after a split, `teams-post post --chat`).
- **`series-end --after DATE`** ends a series on its **last occurrence on or before DATE that's still in the calendar**
  (a cancelled date is passed over, so an end never lands on one); `--no-end` takes the end away. It's one PATCH of the
  recurrence's range, nothing else; attendees get an update. The preview says what goes ("Thu 04 Feb onwards (28 in
  the next year)", with any moved or cancelled dates among them) or, for a later end, what comes back. **An end that
  would take away an occurrence that has already happened is refused.** The undo (in the journal) is the same command
  with the old end, or `--no-end`.

### `series-change`: a split, as two recorded writes

Graph has no "this and all following": changing a series' pattern or times rewrites every occurrence, past ones too, in
everyone's calendar. So **a change from a date is a split**, as Outlook's own is: **1) a new series from `--from`, then
2) the old one ended before it.** Anything not given stays as it is (day, start, length, interval, end); `--from`
defaults to the first date of the new pattern on or after the next occurrence; `--end-old-after DATE` keeps the old
series to an earlier date than the day before `--from` (the old series ends on its last occurrence still in the
calendar on or before it). Only a weekly pattern is changed here.

- **The new series copies** the subject (unchanged, as transcripts, filing and preps key on it), the people (required
  and optional), the rooms (only from `[hold] rooms`; `--room` or `--no-room` to change them), location, categories,
  reminder, show-as, sensitivity, responses and new-time proposals, and the description **with its Teams join block
  taken out**; if the block isn't recognised it refuses and asks for `--body-file FILE` (the whole new description, plain
  text), so an old link never travels. **A Teams series gets a new Teams meeting** (a new join link and meeting chat;
  its meeting options start at the defaults unless `[series] copy_teams_options` is on: below). `--note TEXT` (or `--note-file`) goes at the top of the new invitation.
- **The preview** (always first; nothing is written without `--yes`) shows Now and Becomes, the two writes and who
  gets what, what's **kept** and what's **lost** (moved and cancelled dates after the cut; a cancelled one is
  cancelled again on the new series only with `--recancel`), Teams, the room and the note, then checks the next
  `--check N` dates (default 8, at least three months) against your calendar, your leave and bank holidays and each
  internal person's free/busy and leave, leaving the series itself out, and for a pattern of two weeks or more the
  **other phase** ("Instead from Fri 08 Jan: 8 of 8 clash ..."). Clashes warn; they never refuse.
- **Refused before anything is written:** not yours, a one-off, not weekly, a `--from` that isn't on the new pattern or
  is in the past, no change, a room not in `[hold] rooms`, a person on it whose account is disabled or whom the
  directory can't find (they may have left: take them off first), a series that already ends before `--from`.
- **`--whole` changes all of it in place** (one update; the same Teams meeting), **only when nothing has happened yet**;
  with history it's refused (a split keeps the past as it was). A time or pattern change resets every exception: a
  moved date goes back to the pattern and **a cancelled one comes back** (checked in Exchange, 3 Dec 2026); the preview
  lists them as "Reset".

### Copying the Teams meeting options: `[series] copy_teams_options` (1.39.0)

```toml
[series]
copy_teams_options = false   # the default; true copies the old Teams meeting's options to the new one
```

Lobby, presenters, recording and the rest live on the Teams meeting, not the calendar event, so a split's new meeting
starts at your organisation's defaults. With `copy_teams_options = true`, a `series-change` that makes a new Teams meeting
copies the old one's options to it. **It needs OnlineMeetings.ReadWrite** (delegated), which many organisations have an
admin approve: `sign-in` asks for it only while the setting is on, and says whether it was granted. `--no-copy-options`
skips it for one run. Off (the default), nothing reads or writes a Teams meeting, and the preview says "Meeting options
... start at the defaults (copy_teams_options is off): set them in Teams".

- **The preview** reads the old meeting (`GET /me/onlineMeetings?$filter=JoinWebUrl eq '<its join link, URL-encoded>'`)
  and lists what will be copied, so a missing permission shows before anything is written.
- **The copy is a step between the two writes**: once the new series is made, its meeting is found the same way (looked
  for a few times over about 12 seconds, as it can take a moment to appear) and one `PATCH /me/onlineMeetings/{id}` sends
  **only the options that differ**: `allowedPresenters`, `lobbyBypassSettings`, `allowedLobbyAdmitters`,
  `allowMeetingChat`, `allowTeamworkReactions`, `allowAttendeeToEnableCamera`, `allowAttendeeToEnableMic`,
  `isEntryExitAnnounced`, `allowRecording`, `allowTranscription`, `recordAutomatically`, `meetingSpokenLanguageTag`,
  `allowCopyingAndSharingMeetingContent`, `allowLiveShare`, `allowBreakoutRooms`, `allowPowerPointSharing`,
  `allowWhiteboard`, `watermarkProtection` (all in Graph v1.0's onlineMeeting update, checked 3 Dec 2026). It tells no one.
- **The spoken language** (1.41.1; `meetingSpokenLanguageTag`, Teams' meeting language, used for transcription) is
  copied too: a new meeting has none, which Teams shows as English (US), so without it a split of an English (UK)
  meeting transcribes as US English. Graph reads it in lower case (`en-gb`); case alone isn't a difference.
- **Then the new meeting is read back** (1.41.1) and compared with the old one on every copyable option, not only those
  sent, so an option the change didn't keep, or one something reset, is caught: "Read back: the new meeting has the old
  one's options", or "Read back: STILL DIFFERENT on the new meeting: set them by hand in its Meeting options in Teams:
  <link>" with each one ("spoken language (for transcription): en-gb on the old meeting, the new one reads en-us").
  Read twice, 3 s apart, while something differs; never sent again; a read that fails says so. The copy and step 2
  stand whatever it finds.
- **Every read asks for Graph's newer enum members** (`Prefer: include-unknown-enum-members`), so a lobby of "people who
  were invited" (`invited`) or "people in my org" (`organizationExcludingGuests`) reads as itself; a value Graph still
  can't name (`unknownFutureValue`) is never sent and is listed to set by hand.
- **The lobby in Teams' words:** `lobbyBypassSettings.scope` `organizationAndFederated` is what Teams' Meeting options
  shows as "People in my org, trusted orgs, and guests" (checked 3 Dec 2026, on both meetings of a split). v1.0 expresses
  it fully: Graph documents that scope as the organisation, trusted organisations **and guests** (there is no separate
  "...and guests" value, in v1.0 or beta), so it's copied as it reads.
- **Not copied, and listed to set by hand:** `shareMeetingChatHistoryDefault` and `allowParticipantsToChangeName` (Graph
  reads them but its update doesn't take them), and presenters set to specific people (`roleIsPresenter`: Graph takes it
  only with every attendee's role in the same change, which would rewrite the meeting's people).
- **It never stops the series change.** No permission (403), the meeting not found, or Graph refusing the change: it
  prints "Teams options NOT copied (why)", the new meeting's Meeting options link and the old meeting's values to set by
  hand, and step 2 goes ahead. **A lost answer** is recorded (`options: unconfirmed` in the change's record, kept after
  step 2): the same command reads the new meeting again, says what still differs, and with `--yes` sends only that (the
  PATCH sets fixed values, so nothing is sent blind).
- `--whole` keeps the same Teams meeting, so there's nothing to copy; `send-invite --repeat` makes a new meeting from
  nothing and copies nothing.
- **Checked against a real tenant** (3 Dec 2026, a no-attendee test series): Graph reads and changes a calendar-made
  meeting's options this way; Teams' "Record and transcribe automatically" is `recordAutomatically` alone; options set on
  Teams' Meeting options page read back through Graph as set; v1.0 and beta return the same options (nothing here needs
  beta); and a `meetingSpokenLanguageTag` PATCH reads back as sent.

### Never resent blind

**The new series is created first, then the old one ended**: a failure part-way leaves an overlap you can see, never a
silent gap. Each change has one record in `unconfirmed_file` (`series-change:<old id>`), with each step's state, and the
new series carries a **`transactionId`** made from the change (the same change always has the same one), which Exchange
uses to recognise a repeated create (checked 3 Dec 2026: the same create sent twice gave one series).

| What happened | What the next `series-change` of that series does |
|---|---|
| Step 1 refused (4xx) | Nothing was sent; the record is dropped: fix it and run again |
| **Step 1's answer lost** | Looks for the new series (its first occurrence, subject and `transactionId`). Found: step 1 is done, `--yes` makes step 2 only. Not found: "MAY HAVE GONE: check Outlook"; `--yes` sends nothing; `--again --yes` sends it once more, with the same `transactionId` |
| Step 1 done, step 2 refused | Says both series are in the calendar from `--from`; the same command sends step 2 only |
| **Step 2's answer lost** | Reads the old series: ending as planned means done (cleared); otherwise only `--again --yes` sends it again |
| Both done | The record is cleared; the same command again is refused (the old series already ends before `--from`) |

`series-end` has the same rule (`series-end:<id>`: a lost answer is checked against the series' range next time, and
only `--again --yes` sends it again). Each change is logged, listed by `mail-triage deleted` under "Series changed by
hand" (a lost one as MAY HAVE GONE), and written to the journal with its undo (`mail-triage cancel <new id> --series`
for the new series; `series-end <old id> --after <old end>` or `--no-end` for the old). An undo can't bring back an
exception the change took away. A journal run (`--writes journal`) writes nothing and records nothing.

## Sending a draft: `drafts` and `send-draft` (1.36.0)

```
mail-triage drafts [--all] [--json]
mail-triage send-draft <n | id> [--full]                 the preview: sends nothing, records nothing
mail-triage send-draft <n | id> --yes --seen FINGERPRINT   sends it, once, if it's still what the preview showed
```

Sends an email you (or a session) drafted in Outlook, **as it is, once you've seen exactly what will go**, without
opening Outlook. It's Graph's "send an existing draft" (`POST /me/messages/{id}/send`), so the draft goes with
everything in it: a reply's quoted thread, inline images, files.

```
mail-triage drafts
2 drafts changed in the last 14 days:
   1. 4c1e09ab77d2  Fri 27 Nov 14:02  RE: Migration plan        reply-all, 4 people (1 external), 2 inline images (...)
   2. 9a0f3310c5be  Thu 26 Nov 09:40  Notes for next week       can't be sent: it has no recipients (to, cc or bcc)
`mail-triage send-draft <n>` shows exactly what would go (nothing is sent without --yes).

mail-triage send-draft 1
Would send this email from your mailbox (it can't be recalled once sent):
  From      Alex Smith <alex@example.com>
  To        Sam Jones <sam@example.com>
            pat@partner.example (external)
  Cc        Kim Lee <kim@example.com>
            Jo Park <jo@example.com>
  Bcc       (none)
  Subject   RE: Migration plan
  Kind      REPLY-ALL: the same 4 people as the last message in the thread (from Sam Jones, Fri 27 Nov 11:15)
  Thread    nothing newer in the thread since this draft was last changed (Fri 27 Nov 14:02)
  Sends as  normal importance; no read or delivery receipt; no reply-to
  Attached  2 inline images (image001.png 40 KB, image002.png 18 KB); no files
  Flags     1 EXTERNAL recipient
  Body (what you wrote, then the quoted thread):
    | Thanks both - yes, that works for me.
    |
    | [quoted thread: 7 lines, from "From: Sam Jones  Sent: 27 November 2026 11:15"; --full shows it]
  Permission Mail.Send is granted to this sign-in
Nothing sent. To send exactly this: mail-triage send-draft 1 --yes --seen 7be2a91c04fd
```

- **`drafts`** lists the Drafts folder, newest change first, changed in the last `list_days` (default 14; `--all` for
  every draft). Each has a **number** (its position: numbers move as drafts come and go, so take one from a fresh
  `drafts`) and a **short id** (the first 12 hex characters of the SHA-256 of its immutable Graph id: stable).
  `send-draft` takes the number, the short id, or a full Graph id. It reads only, and takes no lock.
- **The preview** shows from, every to, cc and bcc address (Bcc always, even empty; `(external)` on an address outside
  `internal_domains`; an internal address with no name is noted, as a group counts as one), the subject, **the kind**
  (new, reply, REPLY-ALL or forward, worked out from the conversation: the newest message in it that isn't a draft is the
  one replied to; anyone added or dropped is named; "can't tell" where it can't), **whether anything newer arrived in
  the thread** since the draft was last changed, importance, receipts and reply-to (anything but the defaults in
  capitals), **every attachment from the attachments list** (Graph's `hasAttachments` is false for inline-only drafts,
  so it isn't trusted; no attachment content is downloaded), **the flags** (each in capitals: external recipients, more
  than `warn_recipients` people, a `warn` pattern in what was written, a newer message in the thread), and **the body as
  text**: what was written in full, the quoted thread collapsed unless `--full`. Nothing adds a signature: what's there
  is what goes. The **Permission** line asks for a Mail.Send token silently (never a browser, nothing sent to Graph).
- **The fingerprint** (12 hex characters) is of everything the preview showed: the draft's id; from, to, cc, bcc and
  reply-to (lower case, sorted, so order and case don't matter); subject, importance and the receipts; the body's type
  and content exactly as stored (all of it, `--full` or not); and each attachment's name, size, type and inline flag.
  Its first 8 characters cover all of that; the last 4 are one for each part (recipients, subject and how it's sent,
  body, attachments), so a refusal can say what changed.
- **`--yes` only sends with `--seen <that fingerprint>`.** Under the run lock it reads the draft again, checks every
  refusal, and recomputes the fingerprint: **anything changed** (an edit in Outlook, or a different draft now at that
  number) **and nothing is sent**: it says what changed, prints the new preview and its fingerprint, and exits 2. An
  unchanged re-save in Outlook (a new change key) still matches. The approval is tied to the content, not a number.
- **Refused before anything is sent (exit 2):** not in the Drafts folder, or not a draft; a meeting message (those go
  through `send-invite`, `respond`, `cancel`); `from` (or `sender`) other than your own address (`email`): sending as
  someone else isn't supported; no recipients; more than `max_recipients` people (send a mailing like that from Outlook,
  deliberately); an empty subject; an empty body; a reply with nothing written above the quoted thread; `--yes`
  without `--seen`, or `--seen` not matching; an unknown number or id. `send-draft` needs `email` (or `login_hint`).
- **What it never does:** change, create or delete a draft, or send anything that isn't in Drafts. Change it in Outlook
  (or redraft it), then preview again.

### Never sent twice, never resent

Each send is recorded in **`sent_drafts_file`** (top level; default `%LOCALAPPDATA%\mail-triage\sent-drafts.json`;
runtime state), by its short id: **"sending" before the send, "sent" once Microsoft answers** (202, no body). Sending it
again is "sent on ...: nothing to do" (exit 0); a sent draft has left Drafts anyway. The send is made once, as every
write is (only a 429, or a request that never connected, is tried again), and with the immutable-id header, so the id
it was sent by is the id of its copy in Sent Items. After it, the tool reads it back (up to four times, five seconds
apart) and says where it is: "Sent to 4 people (1 external). In Sent Items, Fri 27 Nov 14:20.", or that Microsoft
accepted it but it isn't in Sent Items yet (still exit 0: the 202 is the acceptance).

**A send whose answer was lost** (a 5xx, a timeout, a dropped connection) is never resent. It's read back at once: no
longer a draft, and it went (recorded "sent", exit 0). Otherwise (still in Drafts, in the Outbox, not found, or
unreadable) it's recorded **"unconfirmed"**, in `unconfirmed_file` too (as `send-draft:<short id>`), listed by `deleted`
as "MAY HAVE GONE", journalled with `outcome: unconfirmed`, and exits 1 with:

```
MAY HAVE GONE: check Sent Items in Outlook; this tool won't send it again. ...
```

**There's no `--again`**: if it didn't go, send it from Outlook. The next `send-draft` of it reads it again: no longer a
draft, and it's settled as sent (the record cleared, exit 0); otherwise the same message (exit 1), and nothing is sent.
A refusal from Microsoft (4xx) sent nothing: the record is dropped, it says why (exit 1), and it can be sent once fixed.
A sign-in that's needed stops it before anything is sent (exit 1). A journal run (`--writes journal`) sends and records
nothing.

### What's recorded, and there's no undo

| Where | What |
|---|---|
| `sent_drafts_file` | state, when, the fingerprint, the immutable id, the internet message ID, the subject, the kind, the to, cc and bcc addresses, the external count, the attachment count and total size. Never the body or attachment names. A sent entry is kept 60 days; one sending or unconfirmed until it's settled |
| `deleted`, under **"Emails sent"** | when, the subject, "sent to 4 people (1 external), 2 attachments, reply-all": no addresses. `restore` refuses it: a sent email can't be brought back |
| the journal | `what: "send-draft"`, the subject (private), `by hand`, the same counts, the internet message ID, **no `undo`** |
| the log | "draft sent  <subject>: to 4 (1 external)" |

**Once Microsoft accepts it, it's gone to people**: Graph has no recall, and Outlook's "undo send" is a delay in the
Outlook app that a send through Graph doesn't get. The only undo is before the send: edit or delete the draft.

```toml
sent_drafts_file = "%EA_LOCAL%/mail-triage-sent-drafts.json"   # top level (1.36.0)

[send_draft]                              # all optional; checked strictly (an unknown key or a bad pattern is an error)
internal_domains = ["example.com", "example.co.uk"]   # default: the domain of `email`; a subdomain counts as outside
warn_recipients = 10                      # flag more people than this
max_recipients = 50                       # refuse more than this (not below warn_recipients)
list_days = 14                            # how far back `drafts` lists
warn = ['\[[^\]]*\]', '\bTBC\b', '[–—]']  # flagged in what was written (Python's dialect, ignoring case); replaces the default, which is these three
```

**Exit codes:** 0 a preview, sent, or already sent (nothing to do), or a journal run; 1 the answer was lost and couldn't
be settled, Microsoft refused it, an earlier send may have gone, or a sign-in is needed; 2 refused before anything was
sent. As with `restore`: anything but 0 or 2 means "it may have gone: check".

**Permissions:** the send asks for **Mail.Send** (delegated, the only permission Graph's send takes), for that one
call, as a forward rule does; previews and `drafts` need only what every read needs. A harness that asks before a
command runs can match `mail-triage ... send-draft ... --yes` (the only form that sends).

## Answering and cancelling by hand: `respond` and `cancel` (1.22.0)

Two more calendar writes, so that nothing needs a connector or a one-off script to change the calendar. **Without
`--yes` they only show what they would do**, like `hold` and `send-invite` (and, since 1.28.0, `move`, `invite` and
`forward`; since 1.29.0, `leave --decline`); with `--yes` they write once, read the event back, log it, and list it in `mail-triage deleted` ("Answered
by hand", "Cancelled by hand", "Deleted by hand").
**A write that may have reached Microsoft is never retried**: if the call fails after it was sent, it says so and asks
you to check the calendar; since 1.30.0 it's recorded too, and the next `respond` or `cancel` of that event checks
whether it landed (`--again` to send it after checking; an event that's gone counts as cancelled or declined). **One occurrence by default; `--series` for the whole series** (decline the instance, never
the series, unless you mean it); a series id without `--series` is refused.

- **`mail-triage respond <event id> accept|tentative|decline [--note TEXT] [--series] [--yes]`** answers a meeting you're
  invited to, **whatever you said before** (accepted, tentative or not yet): the gap `invite` leaves, as it only answers
  invites still pending. The organiser gets your response, with the note. The preview shows the meeting, its organiser,
  what you've said so far and what would be sent. Your own meetings are refused (use `move` or `cancel`).
- **`mail-triage cancel <event id> [--note TEXT] [--series] [--yes]`** is for your own events. **A block with no one else
  invited is deleted, and no one is told.** **A meeting with attendees is cancelled**: each attendee gets a cancellation,
  with the note, and the preview lists them all. Someone else's meeting is refused (use `respond <event id> decline`).


## Your 1:1s, when someone's on leave

With a `[one_to_ones]` section (it needs `[invites]`), each run also looks after the weekly 1:1s you hold with
your reports: when either of you is off, the occurrence is cancelled or moved. **The first rule that changes your
own meetings rather than answering someone else's**, so it starts with `act = false`, which only records what it
would do.

```
mail-triage one-to-ones          # what a run would do in the next days_ahead days (1.40.0: and what it holds as yours); changes nothing
  Wed 18 Nov 15:30–16:20  Sam Jones: CANCEL (Sam Jones is on leave Wed 18 Nov (Sam off 3 of 5 days that week)) note: "Cancelling as you're on leave - enjoy the time off"
  Wed 02 Dec 08:45–09:35  Sam Jones: MOVE to Tue 01 Dec 08:15–09:05 (Sam Jones is on leave Wed 02 Dec (Sam off 1 of 5 days that week))
  Wed 09 Dec 15:30–16:20  Sam Jones: ASK (you have a half day Wed 09 Dec and which half isn't known). Suggest: cancel it, or move it to ...
mail-triage deleted              # each one cancelled or moved (or, with act = false, that would have been), by rule
```

| At the 1:1's time | It |
|---|---|
| Nobody's off (a half day counts only if it overlaps the meeting) | Does nothing |
| Whoever's off is off at least `cancel_days` (3) of that Monday-to-Friday week | Cancels the occurrence, with the note for whoever's off: `report_note`, `my_note`, or `bank_holiday_note` on a bank holiday |
| Whoever's off is off for less of the week | `when_shorter = "move"` (the default): moves it to the nearest free slot that week: same length, within `working_hours`, on a day neither of you is off, with nothing busy, out of office or tentative in either calendar. **The same time of day on the nearest day** (a Wednesday 11:00 goes to Tuesday or Thursday 11:00); only if that time is free on no day, the slot nearest in time. On a tie, the later. `when_shorter = "ask"` (1.26.0): queues it instead, suggesting that slot |
| That slot is too soon after the occurrence before it (`cancel_if_within_working_days`, 1.27.0; off unless set) | Cancels it instead, with the same note a cancellation for that leave carries. See [Too soon after the last one](#too-soon-after-the-last-one-1270) |
| No such slot, or a half day whose half isn't known, or their free/busy can't be read | Queues it, once, with the reason and a suggestion: cancel, or the nearest free slot in the week either side |
| Nobody's off, but they're double-booked (`when_double_booked`, 1.26.0; off unless set) | See [When they're double-booked](#when-theyre-double-booked-1260) |

- **Who's off.** A report: your own diary entries named `<Full Name> annual leave` or `<Full Name> on leave`,
  optionally with a half: `on leave PM`, `annual leave (AM)`, and on longer leave `(from PM)` (the first day is
  the afternoon only) or `(to AM)` (the last day is the morning only); `half` with no half is a half day of
  unknown half. You: your `leave_pattern` entries. People First enters leave as `Holiday (<job title>)`, 00:00
  to 23:59 and not all-day: every day it touches is a full day, and `Holiday (half day) (<job title>)` is a half
  day of unknown half. Bank holidays: your entries in a `bank_holiday_categories` category, all day or a block of time
  (Outlook's UK holidays are in "Holiday"; until 1.10.0 only all-day ones counted), and entries named "Bank
  holiday". They count as a day off for both of you.
- **Their free/busy** comes from Graph's getSchedule, one week at a time. Like yours, anything busy, out of
  office or tentative holds the time; the 1:1 itself doesn't.
- **Only the occurrence, never the series**, and only meetings you organise with that report in them, matched by
  their exact subject. Anything `protected` is never one of these (your manager's 1:1, if you send it, is a
  [catch-up](#your-catch-ups-when-someones-on-leave-1260) instead).
- **An occurrence you moved yourself stays where you put it** until it has happened (`respect_owner_moves`, 1.40.0, on
  unless set): what would have moved or cancelled it is queued for you instead. See
  [Your own moves stand](#your-own-moves-stand-respect_owner_moves-1400).
- **`act = false`** records each "would be cancelled" or "would be moved" once, for `mail-triage deleted`, and
  changes nothing. **At most `max_actions` changes a run** (20). It's idempotent: a cancelled occurrence is
  gone, and a moved one no longer clashes with the leave.
- A queued one can't be deleted, filed or answered like an email or an invite: change it in Outlook (or with
  `mail-triage move`), then `keep` it.

```toml
[one_to_ones]
act = false                       # true: cancel and move; false: only record what it would do
# max_actions = 20; cancel_days = 3; midday = "13:00"; days_ahead = 42 (default: [invites] days_ahead)
# bank_holiday_categories = ["Holiday"]; subject_format = "Weekly 1-2-1 - {first}"
# leave_pattern = '^{name}\s+(annual leave|on leave)\b'
# report_note = "Cancelling as you're on leave - enjoy the time off"
# my_note = "Cancelling as I'm on leave"; bank_holiday_note = "Cancelling for the bank holiday"
# when_shorter = "move"           # or "ask" (1.26.0)
# when_double_booked = "ignore"   # or "move", "ask" (1.26.0); with double_booked_note, double_booked_days = 7,
#                                 # max_moves_per_occurrence = 2, double_booked_cancel_note (1.27.0)
# cancel_if_within_working_days = 0   # 1.27.0: cancel instead of moving to within this many working days of the last one
# respect_owner_moves = true      # 1.40.0: an occurrence you moved yourself is queued, never moved or cancelled on its own
# when_declined = "off"           # 1.42.0: or "move", "ask": when they decline an occurrence (below); with
#                                 # declined_note, declined_days = 7, declined_raise_within_working_days = 3

[[one_to_one]]
name = "Sam Jones"                # as in your "Sam Jones annual leave" entries
email = "sam@example.com"         # must be in the meeting
# subject = "Weekly 1-2-1 - Sam"  # default: subject_format
# cancel_if_within_working_days   # 1.27.0: this report's own; default [one_to_ones]'
# respect_owner_moves             # 1.40.0: this report's own; default [one_to_ones]'
# when_declined, declined_note, declined_days, declined_raise_within_working_days   # 1.42.0: this report's own; default [one_to_ones]'

# moves_file = "%EA_LOCAL%/mail-triage-moves.json"   (top level, 1.40.0; default: mail-triage-moves.json beside state_file)
```

## Your catch-ups, when someone's on leave (1.26.0)

With a `[catch_ups]` section (it needs `[invites]`), the same is done for your **catch-ups**: any **recurring meeting
you organise with exactly one other person in your organisation** (an address in your own domain; rooms don't count,
whether added as a resource or as one of your `[hold]` rooms) that isn't one of your `[[one_to_one]]`s. Meetings
others organise are never touched, nor one-off meetings, nor anything shown as free; only the occurrence, never the
series. A `[[catch_up_skip]]` leaves one alone.

**`protected` doesn't exclude a catch-up.** It keeps a meeting from being moved or declined to make room for another
(an invite, a double-booking rule), and that's unchanged; your manager's 1:1, if you send it and protect it, is still a
catch-up here, so it's cancelled or moved when one of you is off.

- **Who's off.** You, and bank holidays: as for the 1:1s. **Them: from their own calendar**, read through free/busy
  (getSchedule), which works when you can see only the titles of their calendar, or only free/busy. Their entries are
  classified by the shared `[leave]` rules, as yours are (`subjects` such as "Annual Leave" or People First's
  `Holiday (<job title>)` 00:00 to 23:59, `min_hours`, `half_day`); and an entry shown as **out of office that
  covers the whole day** (all day, several days, or 00:00 to 23:59) is leave even when its subject can't be seen. A
  meeting (an entry with people in it) is never leave. If their calendar can't be read at all, only your leave counts,
  and the preview says so.
- **What happens** is the 1:1 table above, with `[catch_ups]`' own `cancel_days`, `when_shorter` and notes (`note` for
  their leave; `my_note` and `bank_holiday_note`, by default `[one_to_ones]`').
- **Its own `act` and `max_actions`**: the catch-ups can be previewed (`act = false`) while the 1:1s act, or the
  other way round. In `mail-triage deleted` they show as `catch-up cancelled: leave`, `catch-up moved: leave`
  (`... would be ...` with `act = false`), and `catch-up moved: double-booked`; queued ones are `catch-up and leave` or
  `catch-up and a clash` (type `one-to-one` in the queue file, kept the same way).

```
mail-triage one-to-ones          # the 1:1s, then the catch-ups, each labelled; changes nothing; --days N
Catch-ups in the next 42 days (2): Sam / Alex catch-up (Sam Jones); Weekly 1-2-1 - Alex (Pat Boss)
  Tue 24 Nov 13:30–14:00  Sam Jones (catch-up "Sam / Alex catch-up"): CANCEL (Sam Jones is on leave Tue 24 Nov (Sam off 5 of 5 days that week)) note: "Cancelling as you're on leave - enjoy the time off"
```

```toml
[catch_ups]
act = true                        # false: only record what it would do
# max_actions = 20; cancel_days = 3; when_shorter = "move"; days_ahead (default: [one_to_ones]', then [invites]')
# note = "Cancelling as you're on leave - enjoy the time off"   # default: [one_to_ones] report_note
# my_note, bank_holiday_note      # default: [one_to_ones]'
# when_double_booked = "ignore"; double_booked_note = ""; double_booked_days = 7; max_moves_per_occurrence = 2
# double_booked_cancel_note = "Cancelling this week as you've got a clash - we'll pick up next week"   # 1.27.0
# cancel_if_within_working_days = 0   # 1.27.0; not taken from [one_to_ones]
# respect_owner_moves = true      # 1.40.0; not taken from [one_to_ones]
# when_declined = "off"; declined_note = "Moved as you can't make it - hope this time works"   # 1.42.0; not taken from [one_to_ones]
# declined_days = 7; declined_raise_within_working_days = 3

[[catch_up_skip]]                 # never a catch-up: subject (a pattern) and/or email; both must match if both given
subject = '^Mentoring'

[[catch_up]]                      # one catch-up configured on its own (below)
subject = '^Weekly 1-2-1 - Alex$'
email = "pat@example.com"
when_double_booked = "move"
double_booked_note = "Moved as you've got a clash"
```

### One catch-up on its own: `[[catch_up]]`

A `[[catch_up]]` matches a catch-up by `subject` (a pattern, case ignored, anywhere in the subject) and/or `email` (the
other person's address); with both, both must match, and the first entry that matches wins. **It takes every setting
`[catch_ups]` does except `max_actions` and `days_ahead`** (which are per run): `act`, `cancel_days`, `when_shorter`,
`note`, `my_note`, `bank_holiday_note`, `when_double_booked`, `double_booked_note`, `double_booked_days`,
`max_moves_per_occurrence`, (1.27.0) `cancel_if_within_working_days` and `double_booked_cancel_note`, (1.40.0)
`respect_owner_moves`, and (1.42.0) `when_declined`, `declined_note`, `declined_days` and
`declined_raise_within_working_days`.

**Precedence: the entry's own value, then `[catch_ups]`', then (for the notes only) `[one_to_ones]`', then the
default.** So an entry that sets everything is configured completely separately: changing `[catch_ups]` or
`[one_to_ones]` doesn't change it. An entry doesn't make a meeting a catch-up; it only configures one that is.

### When they're double-booked (1.26.0)

With `when_double_booked` (on `[one_to_ones]`, `[catch_ups]` or a `[[catch_up]]`; `"ignore"` unless set), a meeting you
organise is also looked after when **the other person is double-booked**: they've declined it (where their answer
shows), or their calendar (free/busy, so titles-only works) has something **busy or out of office** overlapping it,
besides the meeting itself. Tentative and free entries don't count. Leave comes first: if either of you is off, the
table above decides.

- **Only within `double_booked_days`** (7) of the occurrence, so a clash weeks away has time to sort itself out;
  re-checked every run.
- **`"move"`** moves it exactly as a leave move does (that week, the nearest slot free for both, the same time of day
  first), and puts `double_booked_note`, if set, at the top of that occurrence's description, in the same update the
  attendee gets. No free slot: queued, with the reason and a suggestion. **`"ask"`** queues it with the slot as a
  suggestion.
- **At most `max_moves_per_occurrence`** (2) moves of one occurrence for clashes (if its new time clashes too); after
  that it's queued instead.
- **Too soon after the last one** (`cancel_if_within_working_days`, below): cancelled instead of moved, with
  `double_booked_cancel_note`.
- **Never one you moved yourself** (1.40.0): an occurrence you moved (with `move`, `invite --move`, or in Outlook) isn't
  moved again for a clash: it's queued for you, with the slot the rule would have used. On 3 Dec 2026 a 1:1 moved by hand
  into the other person's busy time was moved again by the next run, two minutes later, and they were sent the update.
  See below.

### When they decline it: `when_declined` (1.42.0)

With `when_declined = "move"` (on `[one_to_ones]`, a `[[one_to_one]]`, `[catch_ups]` or a `[[catch_up]]`; `"off"` unless
set), **when the other person declines one occurrence of a 1:1 or catch-up you organise, it moves to the nearest time you're
both free**, they get the update with `declined_note` at the top of its description, and their "Declined" email is
deleted, as an accepted proposal is. `"ask"` queues it instead, with that time as the suggestion. `"off"` leaves the
response to triage like any other email (so other people's settings see no change).

- **Which responses.** A meeting response in `[invites] proposals_folders` that says **Declined**, with or without a
  comment, and **proposes no new time** (a proposal is still `accept_proposals`', unchanged). A tentative isn't a
  decline. The folder pass leaves a decline this handles to the same sweep that reads proposals. **Which occurrence**
  is read from the meeting the response points at, not from the response's own `type` (1.42.1): a decline of one
  occurrence of a series can arrive marked `seriesMaster`, its meeting the occurrence itself (an exception Exchange makes
  when the answer is recorded), and 1.42.0 took that for a decline of the whole series and left it.
- **Which meetings.** One you organise that's one of your `[[one_to_one]]`s or a catch-up, where the person declining is
  the other person in it (rooms don't count). A group meeting, or one someone else organises, is untouched: its response
  is triaged as before. Only that occurrence, never the series.
- **Where it goes.** The 1:1s' slot finding: **the same time on the nearest day**, else the slot nearest in time, within
  `working_hours`, on a weekday neither of you is off (leave, bank holidays), with both of you free (their free/busy),
  from now to `declined_days` (7) calendar days after the occurrence, and **ending by the series' next occurrence that
  isn't cancelled**.
- **Already started or passed is fine**: a decline that arrived before the occurrence ended, for one today or later,
  moves it (nobody met). One that arrived after it ended, or for an earlier day, is left as any email.
- **Queued for you instead** (type `one-to-one`, rule `1:1 declined` or `catch-up declined`, the decline left in its
  folder; once per decline), with the reason and a suggested time, when:
  - there's **no free slot** in that window (the suggestion is the nearest free slot in the week either side, or cancel);
  - the slot is **too close to the next one**: within `declined_raise_within_working_days` (3; 0 off; at most 10) working
    days of the series' next occurrence. Working days are counted after the slot's date up to and including the next
    one's, Monday to Friday, less bank holidays and either of your days off: *nearest free time Fri 11 Dec 10:00 is 2
    working days before the next one, Tue 15 Dec: within declined_raise_within_working_days = 3*;
  - the slot is **too soon after the one before it** (`cancel_if_within_working_days`, where set): queued, never
    cancelled, for a decline;
  - **you moved it yourself** (`respect_owner_moves`): your move stands;
  - mail-triage has already moved it `max_moves_per_occurrence` times (its clash moves and decline moves count together);
  - they declined **the whole series**, not one occurrence;
  - **someone else is in it too** (a `[[one_to_one]]` with a third person added, or a `[[catch_up]]` matched by its subject);
  - it has moved since they declined (unless mail-triage's double-booked rule moved it for that decline: then the
    email is simply deleted);
  - `when_declined = "ask"`.
- **In `mail-triage deleted`**: `1:1 moved: declined` or `catch-up moved: declined`, with *Pat Boss declined Wed 18 Nov
  10:00–10:30; moved to Thu 19 Nov 10:00–10:30; note: "..."*; journalled as a move (the undo: `mail-triage move` back);
  the email's key is kept, so `restore` can bring it back. The move is mail-triage's own in `moves_file`, so it isn't
  mistaken for yours, and the double-booked rule doesn't move it again for the same decline while their answer still
  reads "declined". A move whose answer is lost is never resent, and its email is left where it is.
- **`run --dry-run`** logs what it would do (`would move  [1:1 declined] ...`, `would queue  [catch-up declined] ...`).
- **A decline queued before 1.42.0** (as "no rule matched", in a `proposals_folders` folder), or before its
  `when_declined` was set, is **looked at once by the next run**: moved (and taken off the queue) or queued as above;
  anything that isn't a decline it handles stays as it was. Nothing to do by hand.
- **`when_double_booked`** already counts their declining as a clash (where their answer shows on the occurrence),
  within `double_booked_days`. `when_declined` acts on the decline email itself, for an occurrence at any distance
  within the search window, so the two agree; the decline is usually seen first.
- **Precedence**: as for `respect_owner_moves`: a `[[one_to_one]]`'s own, then `[one_to_ones]`'; a `[[catch_up]]`'s own,
  then `[catch_ups]`' (not `[one_to_ones]`'). `act` doesn't apply: `when_declined` is its own switch.

```toml
[catch_ups]
when_declined = "move"            # or "ask"; "off" (the default)
# declined_note = "Moved as you can't make it - hope this time works"
# declined_days = 7               # how far past the occurrence to look (1 to 28), never past the next one
# declined_raise_within_working_days = 3   # a slot this close to the next occurrence is queued (0: off)
```

### Your own moves stand: `respect_owner_moves` (1.40.0)

**Once you've moved an occurrence yourself, the 1:1 and catch-up pass never moves or cancels it on its own, for any
reason (a clash, their leave, yours, a bank holiday), until it has happened.** Where a rule would have changed it, the
occurrence is queued for you instead (type `one-to-one`, rule `1:1 and a clash`, `catch-up and leave` and so on, as for
`"ask"`), with the reason and, as the suggestion, what the rule would have done: *move it to Fri 04 Dec 08:00–08:25, or
leave it where you put it*, or *cancel it (note: "..."), or leave it where you put it*. **Once for each reason**: a new
clash or new leave queues it again; the same one doesn't. `mail-triage deleted` lists it as `1:1 left where you moved
it: ...` or `catch-up left where you moved it: ...`; nothing was changed, so the activity journal has no line for it.
`mail-triage one-to-ones` shows it as an ASK: *...; held: you moved it on Thu 03 Dec 12:52 (`mail-triage move`), so
it's queued for you instead of moved (respect_owner_moves)*.

- **What counts as your move.** `mail-triage move --yes` and `invite ... --move --yes` record it as they send it (a move
  whose answer was lost too: it may have gone, and it was yours). **A move in Outlook** is noticed by the next run: the
  occurrence's start isn't where the last run saw it, nor where mail-triage itself moved it, and it's one occurrence
  moved on its own (Graph's `type` is `exception`) or a one-off. When it happened is Graph's `lastModifiedDateTime` when
  that falls after the last run saw it, else the run's time. Not counted: a changed series (its occurrences move with
  it and stay `occurrence`), mail-triage's own moves (the 1:1 and catch-up pass, a double-booking rule, a proposed time
  accepted by rule), and an occurrence a run first sees already moved, as what moved it can't be told then. Why not
  `lastModifiedDateTime` alone: an attendee's reply changes it too, so by itself it can't say the time was moved.
- **Until it has happened**: the record goes once the occurrence is more than a day past. A later move of yours
  replaces it.
- **`moves_file`** (top level; default `mail-triage-moves.json` beside `state_file`): by occurrence id, where a run last
  saw it, where mail-triage's runs moved it, and where and when you did. Runtime state.
- **Precedence** as for `cancel_if_within_working_days`: a `[[one_to_one]]`'s own, then `[one_to_ones]`'; a
  `[[catch_up]]`'s own, then `[catch_ups]`' (not `[one_to_ones]`'). **`respect_owner_moves = false`** acts as before.
- The `[[double_booking_rule]]`s, which settle a clash in your own calendar, aren't changed by it.

### Too soon after the last one (1.27.0)

A weekly meeting moved to a day or two after the one before it isn't worth having. With
`cancel_if_within_working_days = N` (on `[one_to_ones]`, a `[[one_to_one]]`, `[catch_ups]` or a `[[catch_up]]`; 0, off,
unless set), **any move of an occurrence** (for the other person's leave, your own, or a clash) whose new date would be
**N working days or fewer after the occurrence before it** cancels the occurrence instead.

- **The occurrence before it** is the latest earlier occurrence of the same series (by Graph's `seriesMasterId`) that
  isn't cancelled, **where it actually is**: if it was itself moved, its new date. Nothing before it found (the first of
  the series, a one-off, or nothing in the four weeks before the plan's window): moved as usual.
- **Working days** are counted after that occurrence's date up to and including the new date: Monday to Friday, less
  your bank holidays (the `[leave]` rules' bank holidays in your own calendar, as everywhere else). With N = 3, the one
  before on a Friday: a move to the next Wednesday (3) is cancelled; to the Thursday (4) is moved.
- **The note** is the one for the reason: `note` (`report_note` for the 1:1s) for their leave, `my_note` for yours,
  `bank_holiday_note` on a bank holiday, and `double_booked_cancel_note` for a clash (default "Cancelling this week as
  you've got a clash - we'll pick up next week").
- **It says why**, in the preview, the log and `mail-triage deleted`: `...; moving it to Thu 19 Nov 10:00 would be
  2 working days after the last one (Tue 17 Nov), so cancelled instead (cancel_if_within_working_days = 3)`.
- **Precedence**: a `[[one_to_one]]`'s own value, then `[one_to_ones]`'; a `[[catch_up]]`'s own, then `[catch_ups]`'
  (`[catch_ups]` doesn't take `[one_to_ones]`'). At most 10. It's the cancellation a run already makes: one write,
  never resent if its answer is lost. Queued cases (`when_shorter = "ask"`, `when_double_booked = "ask"`, no free slot)
  aren't affected.

## The queue file

JSON, so another program (an assistant, a script) can work from it. An invite's item also has
`"type": "invite"`, `"recommendation"`, `"series"`, `"occurrence"`, `"occurrences"`, `"decline"` (the occurrences to
decline), `"note"`, `"responseRequested"` and `"clashes"` (each with `"to"` and `"to_end"` if it can move), and its
`folder` is `"Calendar"`. A 1:1 that `[one_to_ones]` couldn't settle has `"type": "one-to-one"`, the occurrence's id,
the report's name in `"from"`, and the reason and suggestion in `"check"`. A note a `[[note_rule]]` raised (1.31.0) has
`"type": "note"`, the note in `"preview"`, the rule's name in `"rule"`, what was done and the note in `"check"`, and
`"key"` starting `note:`:

```json
{"checked": "2026-11-10T09:00:00", "review": [{"n": 1, "folder": "Newsletters", "id": "<Graph id>",
  "key": "<internet message id>", "received": "2026-11-10T08:12:00Z", "from": "...", "subject": "...",
  "preview": "first 300 characters", "rule": "Vendor webinars", "check": "what a check found", "webLink": "..."}]}
```

## Building

It's .NET 11, published as Native AOT. It needs [background-tools-lib](https://github.com/gareth-jones-zen/background-tools-lib)
checked out beside this repository (or set the `BackgroundToolsLib` property to a checkout elsewhere), then:

```
dotnet test -c Release
dotnet publish src/MailTriage.Console -c Release -r win-x64 -o out
dotnet publish src/MailTriage.Background -c Release -r win-x64 -o out
```

A tag `v*` builds and publishes a release.
