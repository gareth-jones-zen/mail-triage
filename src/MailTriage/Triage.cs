using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using PyCompat;

namespace MailTriage;

/// <summary>What a run did: the counts the Python's report dict held.</summary>
public sealed record RunReport(int Deleted, int Filed, int New, int Waiting, int Kept, int Invites)
{
    /// <summary>Emails a handler handled (each also counted under what then did with it).</summary>
    public int Handled { get; init; }

    /// <summary>Emails a forward rule sent on (1.9.0).</summary>
    public int Forwarded { get; init; }

    /// <summary>Automatic calendar writes whose answer was lost, so they may or may not have gone (never resent; listed in
    /// `deleted` under "Couldn't confirm"). The watcher notifies when there are any.</summary>
    public int Unconfirmed { get; init; }

    /// <summary>The run's "done: ..." line (1.43.0: the CLI logs it once Sent Items is done too, with how long the run
    /// took and its Graph calls).</summary>
    public string Done { get; init; } = "";
}

/// <summary>One triage run, and what happens to the queue afterwards (triage.py).
/// - Delete marks the email read and moves it to Deleted Items, so it's recoverable.
/// - Review leaves it where it is and queues it for a decision.
/// - Check runs a test on the email (Checks) and deletes it only if there's nothing to do.
/// - Anything no rule names is queued, never deleted. A rule whose pattern runs out of time never deletes either.
/// - Each email is raised once: the state file records every email ever queued, by its internet message ID.
/// - What the rules delete is recorded (the deleted file) for KeepDays, as is everything the calendar rules did.</summary>
public static class Triage
{
    public const int KeepDays = 60;

    public static string Key(JsonObject message) => message.Str("internetMessageId") is { Length: > 0 } k ? k : message.Req("id");

    /// <summary>The sender's name, or their address.</summary>
    private static string SenderName(JsonObject message) =>
        message.Get("from").Get("emailAddress") is var who && who.StrOr("name") is { Length: > 0 } name ? name : who.StrOr("address");

    /// <summary>A `deleted` record with the note an acted entry carried (1.31.0), and the key of a proposal it deleted
    /// (1.32.0), so `restore` can find it in Deleted Items.</summary>
    private static JsonObject WithNote(JsonObject entry, JsonObject acted)
    {
        foreach (var key in new[] { "note", "note_by", "key" })
            if (acted.Str(key) is { } value)
                entry[key] = value;
        return entry;
    }

    /// <summary>An invitation or cancellation email the requests sweep deletes, for its note (1.31.0): the organiser's
    /// message carries the whole meeting body, so the note is what changed in it.</summary>
    private static NoteTaker.Email RequestNote(JsonObject m, string folder, bool cancellation)
    {
        var e = m.Get("event");
        var meeting = e.StrOr("subject") is { Length: > 0 } es ? es : Notes.MeetingSubject(m.StrOr("subject"));
        var organiser = e.Get("organizer").Get("emailAddress") is JsonObject o
            ? (o.StrOr("name"), o.StrOr("address").ToLowerInvariant())
            : (m.Get("from").Get("emailAddress").StrOr("name"), m.Get("from").Get("emailAddress").StrOr("address").ToLowerInvariant());
        var who = SenderName(m);
        var did = cancellation
            ? $"{who} cancelled '{meeting}'" + (m.Has("remove") ? ": it's been removed from your calendar." : ", and it was already off your calendar.")
            : $"Deleted {who}'s invitation to '{meeting}', as " + Py.Str(m.Get("answer")) switch
            {
                "accepted" => "you've accepted it.",
                "tentativelyAccepted" => "you've accepted it tentatively.",
                "declined" => "you've declined it.",
                "cancelled" => "the meeting is cancelled.",
                Proposals.PastAnswer => "the meeting has ended: there's nothing to answer.",
                _ => "the meeting has gone from your calendar.",
            };
        return new NoteTaker.Email(m, folder, NoteTaker.Kind.Organiser, did, meeting, organiser, Body: m.Get("body"),
            EventId: e.Str("id"), SeriesId: e.Str("seriesMasterId"));
    }

    /// <summary>message.get("from", {}).get("emailAddress", {}).get("address", ""), failing where Python would.</summary>
    public static string Sender(JsonObject message)
    {
        var from = message.Has("from") ? message.Get("from") : new JsonObject();
        if (from is not JsonObject f)
            throw new InvalidOperationException("'NoneType' object has no attribute 'get' (from)");
        var address = f.Has("emailAddress") ? f.Get("emailAddress") : new JsonObject();
        if (address is not JsonObject a)
            throw new InvalidOperationException("'NoneType' object has no attribute 'get' (emailAddress)");
        if (!a.Has("address"))
            return "";
        return a.Str("address") ?? throw new InvalidOperationException("expected string or bytes-like object (address)");
    }

    private static string Preview(JsonObject message)
    {
        if (!message.Has("bodyPreview"))
            return "";
        return PyStr.Head(message.Str("bodyPreview") ?? throw new InvalidOperationException("'NoneType' object is not subscriptable (bodyPreview)"), 300);
    }

    public static List<JsonObject> Queue(Settings settings) =>
        StateFiles.LoadObject(settings.QueueFile, () => []).Get("review").Objects().Select(o => (JsonObject)o.DeepClone()).ToList();

    public static void SaveQueue(Settings settings, List<JsonObject> items)
    {
        var review = new JsonArray();
        var n = 1;
        foreach (var item in items)
        {
            item["n"] = n++;
            review.Add(item.DeepClone());
        }
        StateFiles.Save(settings.QueueFile, new JsonObject { ["checked"] = PyTime.Iso(Clock.Now, "seconds"), ["review"] = review });
    }

    /// <summary>The heading in `deleted` for invitation emails whose meeting had ended, unanswered (1.41.0).</summary>
    public const string PastRule = "Past invitations (nothing to answer)";

    private static string NowMicro() => PyTime.Iso(Clock.Now, "microseconds");

    private static string NowSeconds() => PyTime.Iso(Clock.Now, "seconds");

    /// <summary>One run. calendar is needed when the settings have [invites].</summary>
    /// <summary>A meeting reply proposing a new time, in a folder the proposals sweep reads: the sweep decides it (accept
    /// when free, otherwise queue it with the reason). Until 1.6.2 the folder pass got there first once the Inbox was
    /// triaged (16 Nov 2026): it queued the proposal as "no rule", and the sweep then skipped it as already raised, so a
    /// proposal GJ was free for (Yahya's, 17 Nov) was never accepted. One extra read per meeting reply not yet seen.</summary>
    /// <para>1.42.0: and a decline of one of your 1:1s or catch-ups that when_declined handles (Declines).</para>
    private static bool LeftToProposals(Settings settings, Mailbox mailbox, Folder folder, JsonObject message, Declines? declines) =>
        settings.Invites is { } invites
        && invites.ProposalsFolders.Contains(folder.Name, StringComparer.OrdinalIgnoreCase)
        && message.Str("@odata.type") == "#microsoft.graph.eventMessageResponse"
        && ((invites.AcceptProposals && Proposals.IsProposal(mailbox.Graph, message.Req("id"))) || declines?.Wants(message) == true);

    /// <para>logDone false (1.43.0): the done line isn't logged, only returned (RunReport.Done), for the caller to log
    /// once the rest of the run is done.</para>
    public static RunReport Run(Settings settings, Mailbox mailbox, ICalendar? calendar, bool dryRun, Action<string> log, Handlers? handlers = null,
        bool logDone = true)
    {
        // 1.43.0: the passes share one calendar read, read again only after the run has written to the calendar
        if (calendar is not null and not RunCalendar && settings.Invites is not null)
        {
            var (first, last) = RunCalendar.Span(settings, Clock.Now);
            calendar = new RunCalendar(calendar, first, last);
        }
        var raised = StateFiles.LoadObject(settings.StateFile, () => []);
        var previous = Queue(settings);
        Checks.Graph = mailbox.Graph;   // for the checks that read Graph (sharepoint-access, 1.12.0)
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var added = new List<JsonObject>();
        int deleted = 0, again = 0, filed = 0, handled = 0, forwarded = 0;
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        var items = record["items"] as JsonArray ?? throw new InvalidDataException($"{settings.DeletedFile} has no items list.");
        var unconfirmedBefore = items.Count(Unconfirmed.Is);
        var waiting = new Dictionary<string, JsonObject>(StringComparer.Ordinal);
        foreach (var i in previous)
            if (i.Get("key") is { } k)
                waiting.TryAdd(Py.Str(k), i);
        var resolved = new HashSet<string>(StringComparer.Ordinal);
        var notes = NoteTaker.For(settings, mailbox, raised, dryRun, log);   // 1.31.0: the notes in what's answered without asking
        var declines = Declines.For(settings, mailbox, calendar, raised, previous, log, dryRun);   // 1.42.0: when_declined
        // 1.33.0: each thing the run did, recorded, is also a line in the shared activity journal; only when it really went
        // (not a dry run, nor --writes journal or refuse).
        var journalLive = !dryRun && mailbox.Writer is GraphWrites { Sends: true };
        // 1.45.0: right-hand's pause, asked before each of the run's own writes (null: a dry run, or not a live run)
        var gate = dryRun ? null : Gate.Current;
        void Record(JsonObject entry, string? what = null, JsonObject? from = null)
        {
            var tag = Activity.Take(entry);
            if (from is not null && from[Activity.Tag] is JsonObject carried)
                tag = (JsonObject)carried.DeepClone();
            items.Add((JsonNode)entry);
            if (journalLive)
                Activity.Recorded(settings, log, entry, tag, ActivityJournal.By.Auto, what);
        }

        foreach (var folder in settings.Folders)
        {
            foreach (var message in mailbox.InFolder(folder.Name, id => mailbox.Messages(id, folder.Since)))
            {
                var key = Key(message);
                seen.Add(key);
                if (raised.ContainsKey(key))
                {
                    if (waiting.TryGetValue(key, out var queued) && !resolved.Contains(key)
                        && Recheck(settings, mailbox, folder, message, queued) is { } passed)
                    {
                        // Its check passes now (1.9.0): deleted as a first-time pass would be, and off the queue.
                        var passLabel = $"[{passed.Rule.Name}] {Sender(message)}: {message.Fmt("subject")} ({passed.Why})";
                        if (gate?.Paused(Gate.Delete, key) == true)
                        {
                            again++;   // paused: still queued, deleted once the pause ends
                            continue;
                        }
                        if (!dryRun)
                        {
                            mailbox.Delete(message.Req("id"));
                            Record(new JsonObject
                            {
                                ["when"] = NowMicro(), ["folder"] = folder.Name, ["received"] = message.GetCopy("receivedDateTime"),
                                ["from"] = Sender(message), ["subject"] = message.GetCopy("subject", ""), ["rule"] = passed.Rule.Name,
                                ["check"] = passed.Why, ["key"] = key,
                            }, "delete");
                            resolved.Add(key);
                        }
                        log($"{(dryRun ? "would delete" : "deleted")}  {passLabel}");
                        deleted++;
                        continue;
                    }
                    again++;
                    continue;
                }
                // A new time proposed (1.6.2), or a decline when_declined handles (1.42.0): the sweep below decides it. One the
                // sweep has read before and found neither (1.43.0) isn't read again.
                if (!raised.ContainsKey(Proposals.ReadBefore + key) && LeftToProposals(settings, mailbox, folder, message, declines))
                    continue;
                var text = $"{message.Fmt("subject")}\n{message.Fmt("bodyPreview")}";
                Rule? rule;
                string? note = null;
                string action;
                try
                {
                    rule = settings.RuleFor(Sender(message), text, folder);
                    if (rule is null && folder.Unmatched == "leave")
                        continue;   // an inbox: only the rules act there
                    action = rule?.Action ?? "review";
                }
                catch (RegexMatchTimeoutException error)
                {
                    // A pattern that runs out of time decides nothing: never a delete (a .NET-only safeguard).
                    rule = null;
                    action = "review";
                    note = $"a rule's pattern ran out of time ({Py.ReprString(error.Pattern)}), so no rule was applied";
                }
                if (action == "check")
                {
                    var (needsBody, check) = Checks.All[rule!.Check!];
                    (var fine, note) = check(message, needsBody ? mailbox.Body(message.Req("id")) : "", settings);
                    action = fine ? "delete" : "review";
                }
                var to = rule?.To;
                string? did = null;
                if (action == "handle")
                {
                    var handler = settings.Handlers[rule!.Handler!];
                    var subjectLabel = $"[{rule.Name}] {Sender(message)}: {message.Fmt("subject")}";
                    if (handlers is null || dryRun)
                    {
                        // A dry run, or a write mode that sends nothing: a handler writes outside mail-triage, so it doesn't run.
                        log($"would hand to {handler.Name}, then {handler.Then}  {subjectLabel}");
                        continue;
                    }
                    // 1.45.0: paused, a handler whose `then` writes to the mailbox waits, so it isn't handed the email twice
                    if (handler.Then is "delete" or "file" && gate?.Paused(handler.Then == "delete" ? Gate.Delete : Gate.File, key) == true)
                        continue;
                    var outcome = handlers.Handle(mailbox, message, folder.Name, rule, handler);
                    if (outcome.Result == "retry")
                    {
                        log($"{handler.Name} will try again next run  {subjectLabel}" + (outcome.Note.Length > 0 ? $" ({outcome.Note})" : ""));
                        continue;
                    }
                    if (outcome.Result == "failed")
                    {
                        action = "review";
                        note = outcome.Note;
                    }
                    else
                    {
                        handled++;
                        did = $"handled by {handler.Name}" + (outcome.Note.Length > 0 ? $": {outcome.Note}" : "");
                        action = handler.Then;
                        to = handler.To;
                        if (action == "review")
                            note = did;
                        if (action == "leave")
                        {
                            Record(new JsonObject
                            {
                                ["when"] = NowMicro(), ["folder"] = folder.Name, ["received"] = message.GetCopy("receivedDateTime"),
                                ["from"] = Sender(message), ["subject"] = message.GetCopy("subject", ""), ["rule"] = rule.Name, ["did"] = did + ", left in the folder",
                            }, "handle");
                            raised[key] = NowSeconds();
                            log($"{did}, left in the folder  {subjectLabel}");
                            continue;
                        }
                    }
                }
                var label = $"[{(rule is not null ? rule.Name : "no rule")}] {Sender(message)}: {message.Fmt("subject")}"
                            + (note is { Length: > 0 } ? $" ({note})" : did is not null ? $" ({did})" : "");
                if (action == "forward" && gate is not null)
                {
                    // 1.45.0: paused, left for a later run; after a pause, one that arrived during it (or was held by it) is queued
                    if (gate.Paused(Gate.Forward, key))
                        continue;
                    if (gate.RaiseInstead(Gate.Forward, key, message.Str("receivedDateTime")) is { } raise)
                    {
                        action = "review";
                        note = $"{raise}: not forwarded on its own; the rule would {Forwarding.Describe(rule!)} (`mail-triage forward <n>` to see it)";
                        label += $" ({note})";
                    }
                }
                if (action == "forward")
                {
                    if (dryRun)
                    {
                        log($"would {Forwarding.Describe(rule!)}  {label}");
                        forwarded++;
                        continue;
                    }
                    var why = Forwarding.Apply(settings, mailbox, key, message.Req("id"), rule!, message.Str("subject"));
                    if (why is null)
                    {
                        Record(Forwarding.Entry(folder.Name, message, rule!, NowMicro()), "forward");
                        log($"{Forwarding.Describe(rule!, done: true)}  {label}");
                        forwarded++;
                        continue;
                    }
                    action = "review";   // an earlier forward's answer was lost: a person checks, it's never resent
                    note = why;
                    label += $" ({why})";
                }
                if (action is "delete" or "file" && gate?.Paused(action == "delete" ? Gate.Delete : Gate.File, key) == true)
                    continue;   // 1.45.0: paused: left in the folder, deleted or filed once the pause ends (it tells no one)
                if (action == "delete")
                {
                    // 1.31.0: a meeting reply a rule deletes (an acceptance) keeps its sender's note, read before it moves.
                    var said = notes is not null && rule is not null && message.Str("@odata.type") == "#microsoft.graph.eventMessageResponse"
                        ? notes.Take(new NoteTaker.Email(message, folder.Name, NoteTaker.Kind.Reply,
                            $"Deleted {SenderName(message)}'s reply '{message.Fmt("subject")}' (rule '{rule.Name}').", Notes.MeetingSubject(message.Fmt("subject")),
                            ("", settings.Email ?? "")))
                        : null;
                    if (!dryRun)
                    {
                        mailbox.Delete(message.Req("id"));
                        var entry = new JsonObject
                        {
                            ["when"] = NowMicro(), ["folder"] = folder.Name, ["received"] = message.GetCopy("receivedDateTime"),
                            ["from"] = Sender(message), ["subject"] = message.GetCopy("subject", ""), ["rule"] = rule is not null ? rule.Name : "",
                            ["key"] = key,   // 1.32.0: what `restore` finds it by in Deleted Items
                        };
                        if (note is { Length: > 0 })
                            entry["check"] = note;
                        if (did is not null)
                            entry["did"] = did;
                        notes?.Annotate(entry, said);
                        Record(entry, "delete");
                    }
                    log($"{(dryRun ? "would delete" : "deleted")}  {label}");
                    deleted++;
                    continue;
                }
                if (action == "file")
                {
                    if (!dryRun)
                    {
                        mailbox.File(message.Req("id"), mailbox.FolderPath(to!));
                        var entry = new JsonObject
                        {
                            ["when"] = NowMicro(), ["folder"] = folder.Name, ["received"] = message.GetCopy("receivedDateTime"),
                            ["from"] = Sender(message), ["subject"] = message.GetCopy("subject", ""), ["rule"] = rule!.Name, ["to"] = to,
                        };
                        if (did is not null)
                            entry["did"] = did;
                        Record(entry, "file");
                    }
                    log($"{(dryRun ? "would file" : "filed")} to {to}  {label}");
                    filed++;
                    continue;
                }
                var item = new JsonObject
                {
                    ["folder"] = folder.Name, ["id"] = message.Req("id"), ["key"] = key, ["received"] = message.GetCopy("receivedDateTime"),
                    ["from"] = Sender(message), ["subject"] = message.GetCopy("subject", ""), ["preview"] = Preview(message),
                    ["rule"] = rule is not null ? rule.Name : "no rule matched",
                };
                if (note is { Length: > 0 })
                    item["check"] = note;
                item["webLink"] = message.Get("webLink").Copy();
                added.Add(item);
                if (!raised.ContainsKey(key))
                    raised[key] = NowSeconds();
                log($"{(dryRun ? "would queue" : "queued")}  {label}");
            }
        }

        var invitesNew = 0;
        List<JsonObject>? inviteWindow = null;   // the calendar invite triage read, to say why a queued invite drops off (1.41.0)
        if (settings.Invites is { } invites)
        {
            var cal = calendar ?? throw new InvalidOperationException("[invites] needs a calendar.");
            // The first run has nothing to compare with, so it only remembers what's accepted.
            var accepted = StateFiles.LoadObject(settings.AcceptedFile, () => []);
            var acted = new List<JsonObject>();
            var calendarEvents = new List<JsonObject>();
            inviteWindow = calendarEvents;
            var (inviteItems, pendingKeys, _) = InviteTriage.Triage(settings, cal, raised, log, accepted: accepted, acted: acted, dryRun: dryRun,
                eventsOut: calendarEvents);
            if (!dryRun)
                StateFiles.Save(settings.AcceptedFile, accepted);
            foreach (var a in acted)
                Record(new JsonObject
                {
                    ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = a.GetCopy("received"), ["from"] = a.GetCopy("from"),
                    ["subject"] = a.GetCopy("subject"), ["rule"] = a.Str("rule") ?? "Accepted: already accepted, only shortened",
                    [a.Has("rule") ? "did" : "accepted"] = a.GetCopy("why"),
                }, from: a);
            if (invites.DeclineDaysOff)
            {
                var done = StateFiles.LoadObject(settings.DaysOffFile, () => []);
                var held = new List<JsonObject>();   // 1.45.0: raised after a pause rather than declined
                foreach (var a in InviteTriage.DeclineDaysOff(settings, cal, calendarEvents, done, log, Clock.Now, dryRun, held))
                    Record(new JsonObject
                    {
                        ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = a.GetCopy("received"), ["from"] = a.GetCopy("from"),
                        ["subject"] = a.GetCopy("subject"), ["rule"] = a.GetCopy("rule"), ["did"] = a.GetCopy("why"),
                    }, from: a);
                added.AddRange(held);
                if (!dryRun)
                    StateFiles.Save(settings.DaysOffFile, done);
            }
            if (invites.CancelDaysOff || invites.RemoveBlocksDaysOff || invites.RaiseGroupDaysOff)
            {
                // 1.14.0: what you organise on your days off
                var done = StateFiles.LoadObject(settings.DaysOffFile, () => []);
                var (oItems, oActed, oSeen) = InviteTriage.OwnDaysOff(settings, cal, calendarEvents, done, raised, log, Clock.Now, dryRun);
                added.AddRange(oItems);
                seen.UnionWith(oSeen);
                foreach (var a in oActed)
                    Record(new JsonObject
                    {
                        ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = a.GetCopy("received"), ["from"] = a.GetCopy("from"),
                        ["subject"] = a.GetCopy("subject"), ["rule"] = a.GetCopy("rule"), ["did"] = a.GetCopy("why"),
                    }, from: a);
                if (!dryRun)
                    StateFiles.Save(settings.DaysOffFile, done);
            }
            if (invites.DoubleBookings)
            {
                // 1.13.0: the [[double_booking_rule]]s settle what they can first; the rest is queued as before.
                var done = StateFiles.LoadObject(settings.DoubleBookingsFile, () => []);
                var (dItems, dActed, dSeen) = DoubleBookingPlanner.Run(settings, cal, calendarEvents, raised, log, Clock.Now, done, dryRun);
                added.AddRange(dItems);
                seen.UnionWith(dSeen);
                foreach (var a in dActed)
                    Record(new JsonObject
                    {
                        ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = a.GetCopy("received"), ["from"] = a.GetCopy("from"),
                        ["subject"] = a.GetCopy("subject"), ["rule"] = a.GetCopy("rule"), ["did"] = a.GetCopy("why"),
                    }, from: a);
                if (!dryRun && settings.DoubleBookings is not null)
                    StateFiles.Save(settings.DoubleBookingsFile, done);
            }
            if (invites.ProposalsFolders.Count > 0)
            {
                var (pItems, pActed, pSeen) = Proposals.Run(settings, mailbox, cal, raised, log, dryRun, notes: notes, declines: declines);
                if (declines is not null)
                    resolved.UnionWith(declines.Gone);   // moved and deleted: off the queue
                added.AddRange(pItems);
                seen.UnionWith(pSeen);
                foreach (var a in pActed)
                    Record(WithNote(new JsonObject
                    {
                        ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = a.GetCopy("received"), ["from"] = a.GetCopy("from"),
                        ["subject"] = a.GetCopy("subject"), ["rule"] = a.Str("rule") ?? "Accepted: new time proposed, and free",
                        [a.Has("rule") ? "did" : "accepted"] = a.GetCopy("why"),
                    }, a), from: a);
            }
            seen.UnionWith(pendingKeys);   // an invite answered elsewhere (in Outlook) drops off the queue
            added.AddRange(inviteItems);
            invitesNew = inviteItems.Count;
            // 1:1s, then (1.26.0) catch-ups: each with its own act and max_actions
            var leaveRuns = new List<Func<(List<JsonObject>, List<JsonObject>, HashSet<string>)>>();
            if (settings.OneToOnes is not null)
                leaveRuns.Add(() => OneToOnePlanner.Run(settings, cal, raised, log, dryRun));
            if (settings.CatchUps is not null)
                leaveRuns.Add(() => OneToOnePlanner.RunCatchUps(settings, cal, raised, log, dryRun));
            foreach (var leaveRun in leaveRuns)
            {
                var (oItems, oActed, oSeen) = leaveRun();
                added.AddRange(oItems);
                seen.UnionWith(oSeen);
                foreach (var a in oActed)
                    Record(new JsonObject
                    {
                        ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = a.GetCopy("received"), ["from"] = a.GetCopy("from"),
                        ["subject"] = a.GetCopy("subject"), ["rule"] = a.GetCopy("rule"), ["did"] = a.GetCopy("why"),
                    }, from: a);
            }
            foreach (var name in invites.RequestsFolders)
            {
                // Oldest first (1.31.0), so each meeting's description is compared with the version before it.
                foreach (var m in mailbox.InFolder(name, id => Proposals.AnsweredRequests(mailbox.Graph, id, invites.DeletePast))
                             .OrderBy(m => m.Str("receivedDateTime") ?? "", StringComparer.Ordinal))
                {
                    if (raised.ContainsKey(Restores.Marker + Key(m)))
                        continue;   // 1.32.0: restored by hand from Deleted Items, so left where it is
                    if (gate?.Paused(m.Has("remove") ? Gate.Remove : Gate.Delete, Key(m)) == true)
                        continue;   // 1.45.0: paused: tidied once the pause ends (it tells no one)
                    var cancellation = m.Has("remove") || Py.Str(m.Get("answer")).StartsWith("cancelled,", StringComparison.Ordinal);
                    var past = m.Str("answer") == Proposals.PastAnswer;   // 1.41.0: its meeting has ended, unanswered
                    var said = notes?.Take(RequestNote(m, name, cancellation));   // before the email moves (a moved email has a new id)
                    if (!dryRun)
                    {
                        // The meeting comes off the calendar first, so a failure leaves the email to try again next run.
                        if (m.Has("remove"))
                            cal.Remove(m.Req("remove"));
                        mailbox.Delete(m.Req("id"));
                        var entry = new JsonObject
                        {
                            ["when"] = NowMicro(), ["folder"] = name, ["received"] = m.Get("receivedDateTime").Copy(), ["from"] = Sender(m),
                            ["subject"] = m.GetCopy("subject", ""),
                            ["rule"] = cancellation ? "Cancelled meetings" : past ? PastRule : "Answered invitations",
                            ["key"] = Key(m),
                        };
                        if (m.Has("remove"))
                            entry["did"] = "removed from the calendar";
                        if (past)
                            entry["did"] = $"{m.Str("ended")}: only the email deleted, the meeting left as it is";
                        notes?.Annotate(entry, said);
                        Record(entry, "delete");
                    }
                    log($"{(dryRun ? "would delete" : "deleted")}  [{(cancellation ? "cancellation" : past ? "past invitation" : "answered invitation")}: "
                        + $"{(past ? $"nothing to answer, {m.Str("ended")}" : Py.Str(m.Get("answer")))}] {Py.Str(m.Get("subject"))}");
                    deleted++;
                }
            }
        }
        if (notes is not null)
        {
            added.AddRange(notes.Items);   // raised once each; the email itself has gone to Deleted Items
            notes.Save();
        }
        // Still waiting from earlier runs, and still in the folder (one deleted by hand in Outlook drops out). A note
        // (1.31.0) has no email left in a folder to see: it waits until it's kept or cleared.
        var newKeys = added.Select(i => Py.Str(i.Get("key"))).ToHashSet(StringComparer.Ordinal);
        var carried = previous.Where(i => i.Get("key") is { } k && (seen.Contains(Py.Str(k)) || i.Str("type") is Notes.Type or Gate.HeldType)
                                          && !newKeys.Contains(Py.Str(k)) && !resolved.Contains(Py.Str(k))).ToList();
        if (inviteWindow is not null)
            foreach (var dropped in previous.Where(i => i.Str("type") == "invite" && i.Get("key") is { } k && !seen.Contains(Py.Str(k))
                                                        && !newKeys.Contains(Py.Str(k)) && !resolved.Contains(Py.Str(k))))
                log($"{(dryRun ? "would drop" : "dropped")} from the queue  [invite] {dropped.StrOr("subject")}: {DroppedInvite(dropped, inviteWindow)}");
        if (!dryRun)
        {
            StateFiles.Save(settings.StateFile, raised);
            var cutoff = PyTime.Iso(Clock.Now - TimeSpan.FromDays(KeepDays));
            var kept = new JsonArray();
            foreach (var entry in items.ToList())
                if (PyStr.CompareCodePoints(entry.Req("when"), cutoff) >= 0)
                    kept.Add(entry!.DeepClone());
            if (items.Count > kept.Count)
                record[Restores.PrunedField] = Restores.Pruned(record) + items.Count - kept.Count;   // 1.32.0: so `deleted`'s numbers stay put
            record["items"] = kept;
            StateFiles.Save(settings.DeletedFile, record);
            SaveQueue(settings, [.. carried, .. added]);
        }
        var unconfirmed = items.Count(Unconfirmed.Is) - unconfirmedBefore;
        var keptCount = Math.Max(0, again - carried.Count);
        var doneLine = $"done: {deleted} deleted, " + (filed > 0 ? $"{filed} filed, " : "") + (forwarded > 0 ? $"{forwarded} forwarded, " : "")
                       + (handled > 0 ? $"{handled} handled, " : "") + $"{added.Count} new to review"
                       + (invitesNew > 0 ? $" ({invitesNew} invites)" : "") + $", {carried.Count} still waiting from earlier runs, {keptCount} seen before and kept"
                       + (unconfirmed > 0 ? $"; {unconfirmed} calendar change(s) may or may not have gone (see `mail-triage deleted`)" : "");
        if (logDone)
            log(doneLine);
        return new RunReport(deleted, filed, added.Count, carried.Count, keptCount, invitesNew)
            { Handled = handled, Forwarded = forwarded, Unconfirmed = unconfirmed, Done = doneLine };
    }

    /// <summary>Why a queued invite is no longer pending (1.41.0): its meeting still has a date to come that isn't
    /// cancelled (so it was answered elsewhere, in Outlook), is cancelled, or has nothing left in the window: it has
    /// ended or no longer exists, so there's nothing to answer. Read from the calendar the run already has.</summary>
    internal static string DroppedInvite(JsonObject item, List<JsonObject> window)
    {
        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (var id in new[] { item.Str("id"), item.Str("series"), item.Str("occurrence") })
            if (id is { Length: > 0 })
                ids.Add(id);
        if (item.Get("occurrences") is JsonArray occurrences)
            foreach (var o in occurrences)
                if (o is JsonValue v && v.TryGetValue<string>(out var s))
                    ids.Add(s);
        var now = Clock.Now;
        var toCome = window.Where(e => (ids.Contains(e.StrOr("id")) || ids.Contains(e.StrOr("seriesMasterId"))) && InviteTriage.Times(e).End > now).ToList();
        if (toCome.Count == 0)
            return "its meeting has ended or no longer exists: nothing to answer";
        if (toCome.All(e => e.Truthy("isCancelled")))
            return "its meeting is cancelled";
        return toCome.All(e => InviteTriage.Times(e).Start <= now) ? "its meeting has started: nothing left to answer" : "answered elsewhere (in Outlook)";
    }

    /// <summary>A queued email raised by a `check` rule, checked again (1.9.0): the check ran once, when the email
    /// arrived, and a failed build checked while its fixing run was still going (17 Nov 2026) sat in the queue saying
    /// "still failing" for two days. Items whose rule (by name) is still a check rule, and (1.12.0) items queued with no
    /// rule that a check rule now matches, as a new check rule would have checked them (Stu Cowley's access request,
    /// queued before the sharepoint-access rule, was approved by another owner meanwhile). Returns the rule and why
    /// when it passes now; otherwise null, with the item's note updated if the reason changed. A check that throws
    /// leaves the item as it was: an error never removes anything.</summary>
    private static (Rule Rule, string Why)? Recheck(Settings settings, Mailbox mailbox, Folder folder, JsonObject message, JsonObject queued)
    {
        var rule = settings.Rules.FirstOrDefault(r => r.Name == queued.Str("rule") && r.Action == "check");
        if (rule is null && queued.Str("rule") == "no rule matched")
        {
            try
            {
                rule = settings.RuleFor(Sender(message), $"{message.Fmt("subject")}\n{message.Fmt("bodyPreview")}", folder) is { Action: "check" } now ? now : null;
            }
            catch (RegexMatchTimeoutException)
            {
                return null;
            }
        }
        if (rule is not { Check: { } name } || !Checks.All.TryGetValue(name, out var check))
            return null;
        bool fine;
        string why;
        try
        {
            (fine, why) = check.Run(message, check.NeedsBody ? mailbox.Body(message.Req("id")) : "", settings);
        }
        catch (Exception error) when (error is not (OutOfMemoryException or M365Graph.SignInNeededException))
        {
            return null;
        }
        if (fine)
            return (rule, why);
        if (why.Length > 0 && why != queued.Str("check"))
            queued["check"] = why;
        return null;
    }

    /// <summary>Queue items by their number in `list` (1, 2...) or by Graph id. Unknown references throw.</summary>
    public static List<JsonObject> Pick(Settings settings, IEnumerable<string> refs)
    {
        var items = Queue(settings);
        return Resolve(items, refs, anyGraphId: false).Select(r => r.Found!).ToList();
    }

    /// <summary>1.43.1: every reference read by Refs, all of them before the caller writes anything: trimmed, then an item
    /// of this queue by its number or id (Found), or, with anyGraphId, a string shaped like a Graph id (Found null).</summary>
    private static List<(string Ref, JsonObject? Found)> Resolve(List<JsonObject> queue, IEnumerable<string> refs, bool anyGraphId) =>
        Refs.Resolve(refs, r => queue.FirstOrDefault(i => (i.Has("n") ? Py.Str(i.Get("n")) : "None") == r || i.Str("id") == r),
            Refs.QueueOrGraphId, r => new LookupException($"Nothing in the queue is {Py.ReprString(r)}. Run `mail-triage list`."), anyGraphId);

    private static string? TypeOf(JsonObject? item) => item?.Str("type");

    /// <summary>Delete emails from the queue (by number or id), or any email by its Graph id.</summary>
    public static int Delete(Settings settings, Mailbox? mailbox, IReadOnlyList<string> refs, Action<string> log)
    {
        var queue = Queue(settings);
        var items = new Dictionary<string, JsonObject>(StringComparer.Ordinal);
        foreach (var i in queue)
            items[i.Req("id")] = i;
        // 1.43.1: every reference is read (Refs) before anything is sent, so one bad one stops the command with nothing changed.
        var ids = Resolve(queue, refs, anyGraphId: true).Select(r => r.Found?.Req("id") ?? r.Ref).ToList();
        var invites = ids.Where(i => TypeOf(items.GetValueOrDefault(i)) == "invite").Select(i => items[i].Fmt("subject")).ToList();
        if (invites.Count > 0)
            throw new LookupException($"{invites[0]} is an invite, not an email: answer it with `mail-triage invite decline <n>`.");
        var noted = ids.Where(i => TypeOf(items.GetValueOrDefault(i)) == Notes.Type).Select(i => items[i].Fmt("subject")).ToList();
        if (noted.Count > 0)
            throw new LookupException($"{noted[0]} is a note on an email already deleted: `mail-triage keep <n>` takes it off the queue.");
        var meetings = ids.Where(i => TypeOf(items.GetValueOrDefault(i)) is "one-to-one" or "double-booking" or "own-meeting" or Gate.HeldType).Select(i => items[i].Fmt("subject")).ToList();
        if (meetings.Count > 0)
            throw new LookupException($"{meetings[0]} is your own meeting, not an email: change it in Outlook (or `mail-triage move`), "
                                      + "then `mail-triage keep <n>`.");
        var box = mailbox ?? throw new InvalidOperationException("No mailbox.");
        // 1.32.0: each one is recorded for `deleted` (under "Emails deleted by hand"), so `restore` can bring it back. Only a
        // write that really goes is recorded: a journal sends nothing.
        var live = box.Writer is GraphWrites { Sends: true };
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        var recorded = record["items"] as JsonArray ?? throw new InvalidDataException($"{settings.DeletedFile} has no items list.");
        try
        {
            foreach (var id in ids)
            {
                var item = items.GetValueOrDefault(id);
                var message = item is null && live ? ReadForRecord(box, id) : null;   // any email by its Graph id: read before it moves
                box.Delete(id);
                log($"deleted by hand  {(item is not null ? item.Fmt("from") + ": " + item.Fmt("subject") : PyStr.Head(id, 24) + "…")}");
                if (!live || (item is null && message is null))
                    continue;
                var entry = new JsonObject
                {
                    ["when"] = NowMicro(), ["folder"] = item?.Str("folder") ?? "", ["received"] = item is not null ? item.GetCopy("received") : message!.GetCopy("receivedDateTime"),
                    ["from"] = item is not null ? item.GetCopy("from") : Sender(message!), ["subject"] = (item ?? message)!.GetCopy("subject", ""),
                    ["rule"] = Restores.ByHandRule, ["by_hand"] = true, ["key"] = item is not null ? item.GetCopy("key") : Key(message!),
                };
                recorded.Add((JsonNode)entry);
                Activity.Recorded(settings, log, entry, null, ActivityJournal.By.Hand, "delete");   // 1.33.0
            }
        }
        finally
        {
            if (live)
                StateFiles.Save(settings.DeletedFile, record);
        }
        SaveQueue(settings, Queue(settings).Where(i => !ids.Contains(i.Req("id"))).ToList());
        return ids.Count;
    }

    /// <summary>An email by its Graph id, for the record of a delete by hand; null when it can't be read (it's still deleted).</summary>
    private static JsonObject? ReadForRecord(Mailbox mailbox, string id)
    {
        try
        {
            var m = mailbox.Graph.Request($"/me/messages/{id}?$select={Mailbox.Fields}", scopes: mailbox.ReadScopes);
            return m.Truthy("internetMessageId") ? m : null;
        }
        catch (M365Graph.GraphRequestException)
        {
            return null;
        }
    }

    /// <summary>Give one email to a handler by hand: a queued email (by number or id), or any email by its Graph id.
    /// The handler is the one its rule names, or handlerName. Once handled, its then applies, as in a run.
    /// Returns 0 handled (or to try again later), 1 if the handler failed.</summary>
    public static int HandleByHand(Settings settings, Mailbox mailbox, Handlers handlers, string reference, string? handlerName, Action<string> log)
    {
        (reference, var item) = Resolve(Queue(settings), [reference], anyGraphId: true)[0];   // 1.43.1: trimmed and checked first
        if (TypeOf(item) is "invite" or "one-to-one" or "double-booking" or "own-meeting" or Gate.HeldType)
            throw new LookupException($"{item!.Fmt("subject")} is a meeting, not an email.");
        if (TypeOf(item) == Notes.Type)
            throw new LookupException($"{item!.Fmt("subject")} is a note on an email already deleted: `mail-triage keep <n>` takes it off the queue.");
        var id = item?.Req("id") ?? reference;
        var message = mailbox.Graph.Request($"/me/messages/{id}?$select={Mailbox.Fields}", scopes: mailbox.ReadScopes);
        var rule = settings.RuleFor(Sender(message), $"{message.Fmt("subject")}\n{message.Fmt("bodyPreview")}");
        var name = handlerName ?? rule?.Handler
                   ?? throw new LookupException($"No rule hands {Py.ReprString(message.Fmt("subject"))} to a handler: name one with --handler.");
        var handler = settings.Handlers.GetValueOrDefault(name)
                      ?? throw new LookupException($"No [[handler]] called {Py.ReprString(name)} in {settings.Path}.");
        var folder = item?.Str("folder") ?? "";
        var label = $"{Sender(message)}: {message.Fmt("subject")}";
        var outcome = handlers.Handle(mailbox, message, folder, rule, handler);
        if (outcome.Result == "retry")
        {
            log($"{handler.Name} asked to try again later  {label}" + (outcome.Note.Length > 0 ? $" ({outcome.Note})" : ""));
            return 0;
        }
        if (outcome.Result == "failed")
        {
            log($"{outcome.Note}  {label}");
            if (item is not null)
                SaveQueue(settings, Queue(settings).Select(i => { if (i.Str("id") == id) i["check"] = outcome.Note; return i; }).ToList());
            return 1;
        }
        var did = $"handled by {handler.Name}" + (outcome.Note.Length > 0 ? $": {outcome.Note}" : "");
        if (handler.Then == "delete")
            mailbox.Delete(id);
        else if (handler.Then == "file")
            mailbox.File(id, mailbox.FolderPath(handler.To!));
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        var entry = new JsonObject
        {
            ["when"] = NowMicro(), ["folder"] = folder, ["received"] = message.GetCopy("receivedDateTime"), ["from"] = Sender(message),
            ["subject"] = message.GetCopy("subject", ""), ["rule"] = rule?.Name ?? handler.Name, ["did"] = handler.Then == "leave" ? did + ", left in the folder" : did,
        };
        if (handler.Then == "file")
            entry["to"] = handler.To;
        if (handler.Then == "delete")
            entry["key"] = Key(message);   // 1.32.0: for `restore`
        if (handler.Then != "review")
        {
            (record["items"] as JsonArray ?? throw new InvalidDataException($"{settings.DeletedFile} has no items list.")).Add((JsonNode)entry);
            StateFiles.Save(settings.DeletedFile, record);
        }
        var raised = StateFiles.LoadObject(settings.StateFile, () => []);
        if (!raised.ContainsKey(Key(message)))
            raised[Key(message)] = NowSeconds();
        StateFiles.Save(settings.StateFile, raised);
        var queue = Queue(settings);
        SaveQueue(settings, handler.Then == "review"
            ? queue.Select(i => { if (i.Str("id") == id) i["check"] = did; return i; }).ToList()
            : queue.Where(i => i.Str("id") != id).ToList());
        log($"{did}, then {handler.Then}  {label}");
        Activity.Write(settings, log, handler.Then switch { "delete" => "delete", "file" => "file", _ => "handle" }, ActivityJournal.By.Hand,
            message.Str("subject"), rule?.Name ?? handler.Name, did + (handler.Then == "file" ? $", filed to {handler.To}" : handler.Then == "leave" ? ", left in the folder" : ""),
            Key(message), handler.Then == "delete" ? $"mail-triage restore {Restores.Id(entry)}" : null);   // 1.33.0
        return 0;
    }

    /// <summary>Move queued emails to a folder (left unread), and off the queue.</summary>
    public static int File(Settings settings, Mailbox? mailbox, IReadOnlyList<string> refs, string to, Action<string> log)
    {
        var chosen = Pick(settings, refs);
        if (chosen.Any(i => TypeOf(i) is "invite" or "one-to-one" or "double-booking" or "own-meeting" or Gate.HeldType))
            throw new LookupException("A meeting can't be filed: answer an invite with `mail-triage invite`.");
        if (chosen.Any(i => TypeOf(i) == Notes.Type))
            throw new LookupException("A note's email is already in Deleted Items: `mail-triage keep <n>` takes the note off the queue.");
        var box = mailbox ?? throw new InvalidOperationException("No mailbox.");
        var folderId = box.FolderPath(to);
        var live = box.Writer is GraphWrites { Sends: true };
        foreach (var item in chosen)
        {
            box.File(item.Req("id"), folderId);
            log($"filed to {to} by hand  {item.Fmt("from")}: {item.Fmt("subject")}");
            if (live)   // 1.33.0
                Activity.Write(settings, log, "file", ActivityJournal.By.Hand, item.Str("subject"), "by hand", $"filed to {to}, left unread",
                    item.Str("key") ?? item.Req("id"), null);
        }
        var gone = chosen.Select(i => i.Req("id")).ToHashSet(StringComparer.Ordinal);
        SaveQueue(settings, Queue(settings).Where(i => !gone.Contains(i.Req("id"))).ToList());
        return chosen.Count;
    }

    /// <summary>Apply a forward rule to queued emails (by number or Graph id): the rule they now match, or the one named.
    /// For an email queued before its rule existed. Each is forwarded once at most (Forwarding), recorded like a run's
    /// forward, and taken off the queue. Returns 0, or 1 if any was left queued because an earlier forward's answer was lost.</summary>
    public static int Forward(Settings settings, Mailbox mailbox, IReadOnlyList<string> refs, string? ruleName, Action<string> log)
    {
        var plan = PlanForward(settings, mailbox, refs, ruleName);
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        var items = record["items"] as JsonArray ?? throw new InvalidDataException($"{settings.DeletedFile} has no items list.");
        var raised = StateFiles.LoadObject(settings.StateFile, () => []);
        var gone = new HashSet<string>(StringComparer.Ordinal);
        var notes = new Dictionary<string, string>(StringComparer.Ordinal);
        try
        {
            foreach (var (item, message, rule) in plan)
            {
                var label = $"{Sender(message)}: {message.Fmt("subject")}";
                var why = Forwarding.Apply(settings, mailbox, Key(message), item.Req("id"), rule, message.Str("subject"));
                if (why is not null)
                {
                    notes[item.Req("id")] = why;
                    log($"not forwarded ({why})  {label}");
                    continue;
                }
                var entry = Forwarding.Entry(item.Str("folder") ?? "", message, rule, NowMicro());
                items.Add((JsonNode)entry);
                if (mailbox.Writer is GraphWrites { Sends: true })
                    Activity.Recorded(settings, log, entry, null, ActivityJournal.By.Hand, "forward");   // 1.33.0
                if (!raised.ContainsKey(Key(message)))
                    raised[Key(message)] = NowSeconds();
                gone.Add(item.Req("id"));
                log($"{Forwarding.Describe(rule, done: true)} by hand  {label}");
            }
        }
        finally
        {
            // What was done is recorded even if a later one fails.
            StateFiles.Save(settings.DeletedFile, record);
            StateFiles.Save(settings.StateFile, raised);
            SaveQueue(settings, Queue(settings).Where(i => !gone.Contains(i.Req("id")))
                .Select(i => { if (notes.TryGetValue(i.Req("id"), out var n)) i["check"] = n; return i; }).ToList());
        }
        return notes.Count > 0 ? 1 : 0;
    }

    /// <summary>`forward` without --yes (1.28.0): each email (sender, subject, date), the rule, and who it would go to, with
    /// any recipient outside your own domain flagged. It only reads (the emails, and the forwarded file); the queue is
    /// untouched. Refuses what `forward --yes` would refuse, the same way.</summary>
    /// <para>1.45.0: with the gates, what --yes would meet for each: the pause, and the outbound guard's findings.</para>
    public static int PreviewForward(Settings settings, Mailbox mailbox, IReadOnlyList<string> refs, string? ruleName, Action<string> output,
        Gate? gate = null)
    {
        var plan = PlanForward(settings, mailbox, refs, ruleName);
        var state = StateFiles.LoadObject(settings.ForwardedFile, () => []);
        var domain = Forwarding.Domain(settings);
        output($"Would forward {plan.Count} email{(plan.Count == 1 ? "" : "s")}:");
        var sends = 0;
        foreach (var (item, message, rule) in plan)
        {
            output($"  {(item.Has("n") ? Py.Str(item.Get("n")) : "?")}. {PyStr.Head(message.Fmt("receivedDateTime", "None"), 10)}  {Sender(message)}: "
                   + message.Fmt("subject"));
            output($"     rule \"{rule.Name}\": {Forwarding.Describe(rule)}, with the comment \"{rule.Comment}\"");
            if (state.Get(Key(message)) is JsonObject prior)
            {
                output(prior.Str("state") == "sent"
                    ? $"     Already forwarded ({prior.Fmt("when")}): it wouldn't go again, only be marked read and filed."
                    : $"     Wouldn't be forwarded: a forward to {string.Join(", ", prior.Get("to").Strings())} may already have gone (started "
                      + $"{prior.Fmt("when")}, its answer was lost). Check Sent Items. Never forwarded twice.");
                continue;
            }
            sends++;
            var outside = Forwarding.Outside(rule.ForwardTo ?? [], domain);
            if (domain is null)
                output("     (No email in the settings, so recipients outside your domain can't be flagged.)");
            else if (outside.Count > 0)
                output($"     OUTSIDE {domain}: {string.Join(", ", outside)}");
            if (gate is not null)
                foreach (var line in gate.Preview(Forwarding.Message(gate, mailbox, item.Req("id"), rule, message.Str("subject"))))
                    output("     " + line);
        }
        output(sends > 0 ? $"Nothing sent. Run again with --yes to forward {(plan.Count == 1 ? "it" : "them")}." : "Nothing sent.");
        return 0;
    }

    /// <summary>The emails `forward` would forward, each with its message and rule; throws LookupException for what it
    /// refuses (a meeting, a rule that isn't a forward, an email no forward rule matches), before anything is sent.</summary>
    private static List<(JsonObject Item, JsonObject Message, Rule Rule)> PlanForward(Settings settings, Mailbox mailbox, IReadOnlyList<string> refs, string? ruleName)
    {
        var chosen = Pick(settings, refs);
        if (chosen.Any(i => TypeOf(i) is "invite" or "one-to-one" or "double-booking" or "own-meeting" or Gate.HeldType))
            throw new LookupException("A meeting can't be forwarded.");
        if (chosen.Any(i => TypeOf(i) == Notes.Type))
            throw new LookupException("A note's email is already in Deleted Items: forward it from Outlook if it should go on.");
        Rule? named = null;
        if (ruleName is not null)
            named = settings.Rules.FirstOrDefault(r => r.Name == ruleName)
                    ?? throw new LookupException($"No rule called {Py.ReprString(ruleName)} in {settings.Path}.");
        if (named is not null && named.Action != "forward")
            throw new LookupException($"Rule {Py.ReprString(named.Name)} doesn't forward (its action is {named.Action}).");
        var plan = new List<(JsonObject Item, JsonObject Message, Rule Rule)>();
        foreach (var item in chosen)
        {
            var message = mailbox.Graph.Request($"/me/messages/{item.Req("id")}?$select={Mailbox.Fields}", scopes: mailbox.ReadScopes);
            var rule = named ?? settings.RuleFor(Sender(message), $"{message.Fmt("subject")}\n{message.Fmt("bodyPreview")}");
            if (rule is not { Action: "forward" })
                throw new LookupException($"No forward rule matches {Py.ReprString(message.Fmt("subject"))}: name one with --rule.");
            plan.Add((item, message, rule));
        }
        return plan;
    }

    /// <summary>Answer queued invites (by number): accept, tentative or decline. Accepting a series accepts it whole,
    /// with each unanswered occurrence changed on its own; declining declines instances, never the series, unless
    /// series is true. No response is sent where the organiser didn't ask for one.
    /// <para>1.30.0: a write whose answer is lost is recorded in unconfirmed_file, with what of that invite had already
    /// gone, and the rest of it isn't sent: it stays queued, saying so. The next `invite` of it sends nothing that went,
    /// reads the lost one's event again (cleared if the change is there; skipped, with the rest, if not, unless again),
    /// then carries on. Returns how many invites were answered, and how many weren't finished (`say` says why).</para></summary>
    public static (int Answered, int NotDone) Answer(Settings settings, ICalendar calendar, IReadOnlyList<string> refs, string action, string note = "",
        bool send = true, Action<string>? log = null, bool series = false, bool move = false, bool again = false, Action<string>? say = null,
        bool journal = false)
    {
        log ??= _ => { };
        say ??= _ => { };
        var plan = PlanAnswer(settings, refs, action, note, send, series, move);
        var keep = new List<string>();
        var checks = new Dictionary<string, string>(StringComparer.Ordinal);
        var done = new List<string>();
        try
        {
            foreach (var p in plan)
            {
                var item = p.Item;
                var went = WentBefore(settings, item);
                var sent = new List<string>();
                string? stopped = null;
                foreach (var w in InviteWrites(p, action, calendar))
                {
                    if (went.Contains(w.Sig))
                    {
                        sent.Add(w.Sig);   // went before an earlier lost answer: never sent again
                        continue;
                    }
                    var look = UnconfirmedWrites.Check(settings, w.Key, () => UnconfirmedWrites.ReadOrGone(calendar, w.EventId), w.Landed, log);
                    if (look.Seen == UnconfirmedWrites.Seen.Went)
                    {
                        say($"  {look.Text}");
                        if (look.Entry!.Str("sig") == w.Sig)
                        {
                            sent.Add(w.Sig);
                            continue;
                        }
                    }
                    if (look.Seen == UnconfirmedWrites.Seen.Pending && !again)
                    {
                        log($"unconfirmed: skipped {UnconfirmedWrites.Describe(look.Entry!)}: an earlier one may not have landed");
                        say($"  {look.Text} Skipped, with the rest of this invite: once you've checked, `invite {action} <n> --again --yes` sends it.");
                        stopped = $"an earlier {look.Entry!.StrOr("verb")} may not have landed: check Outlook, then `invite {action} <n> --again --yes`";
                        break;
                    }
                    if (look.Seen == UnconfirmedWrites.Seen.Pending)
                        log($"unconfirmed: sending {UnconfirmedWrites.Describe(look.Entry!)} again (--again)");
                    if (Unconfirmed.Try(w.Send) is { } lost)
                    {
                        var entry = (JsonObject)w.Entry.DeepClone();
                        entry["item"] = item.Req("id");
                        entry["sent"] = J.Array(sent);
                        UnconfirmedWrites.Record(settings, w.Key, entry, lost, log);
                        if (journal && w.MovedTo is { } lostTo)   // 1.40.0: it may have gone, and it was yours
                            MoveLedger.Update(settings, l => l.Owner(w.EventId, lostTo, Clock.Now, "invite --move", w.Entry.StrOr("subject")), log);
                        say($"  Microsoft didn't confirm the {UnconfirmedWrites.Describe(entry)}, so it may have gone: check Outlook. It wasn't "
                            + "sent twice, nothing after it in this invite was sent, and the invite stays queued: the next `invite` of it checks "
                            + "whether it landed.");
                        stopped = $"the {entry.StrOr("verb")} may have gone (its answer was lost): check Outlook; the next `invite` of it checks";
                        break;
                    }
                    if (look.Seen == UnconfirmedWrites.Seen.Pending)
                        UnconfirmedWrites.Clear(settings, w.Key, "sent again with --again, and confirmed", log);
                    sent.Add(w.Sig);
                    w.Done(log);
                    if (journal && w.MovedTo is { } to)   // 1.40.0: your move, so the 1:1 and catch-up pass leaves it there
                        MoveLedger.Update(settings, l => l.Owner(w.EventId, to, Clock.Now, "invite --move", w.Entry.StrOr("subject")), log);
                }
                if (stopped is not null)
                {
                    keep.Add(item.Req("id"));
                    checks[item.Req("id")] = stopped;
                    continue;
                }
                done.Add(item.Req("id"));
                var did = action switch { "accept" => "accepted", "tentative" => "accepted tentatively", "decline" => "declined", _ => throw new KeyNotFoundException(action) };
                log($"invite {did} ({p.What}){(p.Respond ? "" : " (no response sent)")}  "
                    + $"{item.Fmt("from")}: {item.Fmt("subject")}" + (p.Text.Length > 0 && p.Respond ? $" | note: {p.Text}" : ""));
                if (journal)   // 1.33.0: only when it really went (--writes live)
                    Activity.Write(settings, log, action, ActivityJournal.By.Hand, item.Str("subject"), "by hand",
                        $"{did} {p.What}" + (p.Respond ? (p.Text.Length > 0 ? $", with the note \"{p.Text}\"" : "") : ", no response sent")
                        + (p.Moves.Count > 0 ? $"; {p.Moves.Count} of yours moved" : ""),
                        item.Str("id"), Activity.Answer(item.Str("occurrence"), action, series: p.What == "the whole series" || p.Targets.Count > 1));
                if (p.Keep)
                {
                    keep.Add(item.Req("id"));
                    log($"  still queued: decline {item.Get("decline").Strings().Count} occurrence(s) with `mail-triage invite decline {item.Fmt("n", "None")}`");
                }
            }
        }
        finally
        {
            // What went is off the queue even if a later invite fails, so it's never answered twice.
            var gone = done.Except(keep).ToHashSet(StringComparer.Ordinal);
            SaveQueue(settings, Queue(settings).Where(i => !gone.Contains(i.Req("id")))
                .Select(i => { if (checks.TryGetValue(i.Req("id"), out var c)) i["check"] = c; return i; }).ToList());
        }
        return (done.Count, checks.Count);
    }

    /// <summary>What of this invite went before a write whose answer was lost (1.30.0): never sent again.</summary>
    private static HashSet<string> WentBefore(Settings settings, JsonObject item) =>
        UnconfirmedWrites.Matching(settings, o => o.Str("item") == item.Req("id")).SelectMany(r => r.Entry.Get("sent").Strings()).ToHashSet(StringComparer.Ordinal);

    /// <summary>One write `invite` makes (1.30.0): its record key (by event), its signature (exactly what, so an invite that
    /// stopped part-way never resends what went), the event it changes, the record it leaves if its answer is lost, what
    /// would show it landed, the send, and its log line.</summary>
    internal sealed record InviteWrite(string Key, string Sig, string EventId, JsonObject Entry, Func<JsonObject?, JsonObject, bool> Landed,
        Action Send, Action<Action<string>> Done)
    {
        /// <summary>A move of one of yours (--move): its new start, recorded as your own move (1.40.0).</summary>
        public DateTime? MovedTo { get; init; }
    }

    /// <summary>The writes for one invite, in order: each response, then each move of your own (--move).</summary>
    internal static List<InviteWrite> InviteWrites(AnswerPlan p, string action, ICalendar calendar)
    {
        var item = p.Item;
        var writes = new List<InviteWrite>();
        foreach (var target in p.Targets)
        {
            var scope = target == item.Str("series") ? "the whole series" : item.Truthy("series") ? "one occurrence" : "this meeting";
            var entry = UnconfirmedWrites.AnswerEntry("invite", target, null, item.Fmt("subject"), action, scope, null);
            var sig = $"respond:{target}:{action}";
            entry["sig"] = sig;
            writes.Add(new(UnconfirmedWrites.Key("respond", target), sig, target, entry, UnconfirmedWrites.Answered,
                () => calendar.Respond(target, action, p.Text, p.Respond), _ => { }));
        }
        foreach (var c in p.Moves)
        {
            var id = c.Req("id");
            var start = PyTime.FromIso(c.Req("to"));
            var end = PyTime.FromIso(c.Req("to_end"));
            var entry = UnconfirmedWrites.MoveEntry("invite", id, c.Fmt("subject"), PyTime.FromIso(c.Req("end")), start, end);
            var sig = $"move:{id}:{c.Req("to")}";
            entry["sig"] = sig;
            writes.Add(new(UnconfirmedWrites.Key("move", id), sig, id, entry, UnconfirmedWrites.Moved, () => calendar.Move(id, start, end), log =>
            {
                var was = c.Req("start");
                log($"moved  {c.Fmt("subject")}: {was[5..Math.Min(16, was.Length)]} -> {PyTime.Strftime(start, "%a %d %b %H:%M")}–{PyTime.Strftime(end, "%H:%M")}");
            }) { MovedTo = start });
        }
        return writes;
    }

    /// <summary>What answering one queued invite does: the responses (Targets, each with Text, a response sent to the
    /// organiser only if Respond), the moves of your own (with --move on an accept), and whether it stays queued.</summary>
    internal sealed record AnswerPlan(JsonObject Item, bool Respond, List<string> Targets, string Text, string What, List<JsonObject> Moves, bool Keep);

    /// <summary>The writes `invite` makes, worked out once for both the answer and its preview (1.28.0), so the preview
    /// shows exactly what --yes would do. Throws LookupException for what it refuses, before anything is sent.</summary>
    internal static List<AnswerPlan> PlanAnswer(Settings settings, IReadOnlyList<string> refs, string action, string note, bool send, bool series, bool move)
    {
        var chosen = Pick(settings, refs);
        var wrong = chosen.Where(i => TypeOf(i) != "invite").Select(i => i.Fmt("subject")).ToList();
        if (wrong.Count > 0)
            throw new LookupException($"{wrong[0]} isn't an invite.");
        if (series && chosen.Any(i => !i.Truthy("series")))
            throw new LookupException("--series is for a recurring meeting; that one isn't.");
        var plan = new List<AnswerPlan>();
        foreach (var item in chosen)
        {
            var respond = send && (!item.Has("responseRequested") || Py.Truthy(item.Get("responseRequested")));
            List<string> targets;
            string text;
            if (action == "decline")
            {
                targets = series ? [item.Req("series")] : item.Truthy("decline") ? item.Get("decline").Strings() : [item.Req("occurrence")];
                text = note.Length > 0 ? note : item.Str("note") ?? "";
            }
            else
            {
                // An occurrence the organiser changed on its own (an exception) isn't answered by the series' answer.
                targets = [item.Truthy("series") ? item.Req("series") : item.Req("occurrence"), .. item.Get("exceptions").Strings()];
                text = note;
            }
            var what = series || (action != "decline" && item.Truthy("series")) ? "the whole series"
                : $"{targets.Count} occurrence{(targets.Count > 1 ? "s" : "")}";
            var moves = move && action == "accept" ? item.Get("clashes").Objects().Where(c => c.Truthy("to")).ToList() : [];
            var keep = action != "decline" && item.Truthy("decline") && (item.Str("recommendation") ?? "").StartsWith("accept, and decline", StringComparison.Ordinal);
            plan.Add(new AnswerPlan(item, respond, targets, text, what, moves, keep));
        }
        return plan;
    }

    /// <summary>`invite` without --yes (1.28.0): for each invite, the response, which occurrences (a whole-series decline
    /// stands out), the note, whether the organiser is told, and with --move each of yours it would move and who gets an
    /// update. It only reads (the queue, and the events it would move or decline); it takes no lock and changes nothing.</summary>
    public static int PreviewAnswer(Settings settings, ICalendar calendar, IReadOnlyList<string> refs, string action, string note,
        bool send, bool series, bool move, Action<string> output, bool again = false, Action<string>? log = null)
    {
        var plan = PlanAnswer(settings, refs, action, note, send, series, move);
        var pending = false;
        var owner = (settings.Email ?? "").ToLowerInvariant();
        var verb = action == "decline" ? "decline" : "accept";
        var how = action == "tentative" ? " tentatively" : "";
        string When(string start, string end) => $"{InviteTriage.Day(PyTime.FromIso(start))}–{InviteTriage.Hm(PyTime.FromIso(end))}";
        JsonObject? Read(string id)
        {
            try
            {
                return calendar.Event(id);
            }
            catch (Exception error) when (error is not M365Graph.SignInNeededException)
            {
                return null;
            }
        }
        foreach (var p in plan)
        {
            var item = p.Item;
            var organiser = item.Fmt("from");
            output($"  {item.Fmt("n", "?")}. \"{item.Fmt("subject")}\", organised by {organiser}");
            if (action == "decline" && series)
                output($"     Would decline THE WHOLE SERIES (--series): every occurrence, not only the clashing ones.");
            else if (action == "decline" && item.Truthy("series"))
            {
                var days = p.Targets.Select(t => Read(t) is { } e ? InviteTriage.Day(InviteTriage.Times(e).Start) : $"(couldn't read {t})");
                output($"     Would decline {p.Targets.Count} occurrence{(p.Targets.Count == 1 ? "" : "s")}, not the series: {string.Join(", ", days)}.");
            }
            else if (action == "decline")
                output("     Would decline it.");
            else if (item.Truthy("series"))
            {
                var changed = p.Targets.Count - 1;
                output($"     Would {verb} the whole series{how}" + (changed > 0 ? $", and {changed} occurrence{(changed == 1 ? "" : "s")} changed on {(changed == 1 ? "its" : "their")} own." : "."));
            }
            else
                output($"     Would {verb} it{how}.");
            if (p.Respond)
                output($"     {organiser} gets a response" + (p.Text.Length > 0 ? $", with the note \"{p.Text}\"." : ", with no note."));
            else
                output((send ? "     No response is sent (the organiser didn't ask for one)" : "     No response is sent (--silent)")
                       + $": {organiser} isn't told" + (p.Text.Length > 0 ? ", and the note isn't sent." : "."));
            if (move && action != "accept")
                output("     --move is only for accept: nothing would move.");
            else if (move && p.Moves.Count == 0)
                output("     --move: nothing of yours to move.");
            else if (p.Moves.Count > 0)
            {
                output($"     Would move {p.Moves.Count} of your own:");
                foreach (var c in p.Moves)
                {
                    var e = Read(c.Req("id"));
                    var others = e is null ? null : InviteTriage.People(e).Where(a => InviteTriage.Address(a) != owner).ToList();
                    output($"       \"{c.Fmt("subject")}\" {When(c.Req("start"), c.Req("end"))} -> {When(c.Req("to"), c.Req("to_end"))}: "
                           + (others is null ? "couldn't read who's invited."
                               : others.Count == 0 ? "no one else is invited, so no one is told."
                               : $"{(others.Count == 1 ? "1 person gets" : $"{others.Count} people get")} an update: {string.Join(", ", others.Select(CalendarWrites.Who))}."));
                    if (e is not null && others!.Count > 0)
                    {
                        // 1.40.0: the other people at its new time, as `move` shows them
                        try
                        {
                            foreach (var line in MoveCheck.Check(settings, calendar, e, PyTime.FromIso(c.Req("to")), PyTime.FromIso(c.Req("to_end")), Clock.Now, false)
                                         .Lines("         ", others.Count))
                                output(line);
                        }
                        catch (Exception error) when (error is not M365Graph.SignInNeededException)
                        {
                            output($"         (Couldn't read their free/busy, so their clashes aren't checked: {PyStr.Head(error.Message, 120)})");
                        }
                    }
                }
            }
            if (p.Keep)
                output($"     It stays queued, to decline {item.Get("decline").Strings().Count} occurrence(s) with `mail-triage invite decline {item.Fmt("n", "None")}`.");
            // 1.30.0: what an earlier `invite` of it left unconfirmed: read again, cleared if it went.
            var went = WentBefore(settings, item);
            foreach (var w in InviteWrites(p, action, calendar))
            {
                if (went.Contains(w.Sig))
                {
                    output($"     Already sent by an earlier `invite` (before an answer was lost), so not sent again: {UnconfirmedWrites.Describe(w.Entry)}.");
                    continue;
                }
                var look = UnconfirmedWrites.Check(settings, w.Key, () => UnconfirmedWrites.ReadOrGone(calendar, w.EventId), w.Landed, log ?? (_ => { }));
                if (look.Seen == UnconfirmedWrites.Seen.Went)
                    output($"     {look.Text}" + (look.Entry!.Str("sig") == w.Sig ? "" : " This one is new, so it would be sent."));
                else if (look.Seen == UnconfirmedWrites.Seen.Pending)
                {
                    pending = true;
                    output($"     {look.Text}" + (again ? " --again: it would be sent again."
                        : " --yes would skip it and the rest of this invite; once you've checked, --again --yes sends it."));
                }
            }
        }
        output(pending && !again ? "Nothing sent." : $"Nothing sent. Run again with {(again ? "--again " : "")}--yes to send it.");
        return 0;
    }

    /// <summary>Answer an invite without asking (1.11.0): accept (the series, and any occurrence changed on its own) or
    /// decline (the occurrences named), then any moves of your own blocks, then the occurrences on your days off.</summary>
    internal static void Apply(ICalendar calendar, JsonObject item, string action, bool move, Action<string> log)
    {
        var respond = !item.Has("responseRequested") || Py.Truthy(item.Get("responseRequested"));
        var note = item.Str("note") ?? "";
        if (action == "decline")
        {
            foreach (var target in item.Truthy("decline") ? item.Get("decline").Strings() : [item.Req("occurrence")])
                calendar.Respond(target, "decline", note, respond);
            return;
        }
        foreach (var target in new[] { item.Truthy("series") ? item.Req("series") : item.Req("occurrence") }.Concat(item.Get("exceptions").Strings()))
            calendar.Respond(target, "accept", "", respond);
        if (move)
            foreach (var c in item.Get("clashes").Objects().Where(c => c.Truthy("to")))
            {
                calendar.Move(c.Req("id"), PyTime.FromIso(c.Req("to")), PyTime.FromIso(c.Req("to_end")));
                log($"moved  {c.Fmt("subject")} to {c.Req("to")}");
            }
        foreach (var target in item.Get("decline").Strings())
            calendar.Respond(target, "decline", note, respond);
    }

    /// <summary>Take emails off the queue and leave them in their folder. They won't be raised again. 1.33.0: each is
    /// recorded as it was (kept_file), so `requeue` can put it back.</summary>
    public static int Keep(Settings settings, IReadOnlyList<string> refs, Action<string> log)
    {
        var chosen = Pick(settings, refs).GroupBy(i => i.Req("id")).Select(g => g.First()).ToList();
        var gone = chosen.Select(i => i.Req("id")).ToHashSet(StringComparer.Ordinal);
        Kept.Add(settings, chosen);
        SaveQueue(settings, Queue(settings).Where(i => !gone.Contains(i.Req("id"))).ToList());
        log($"kept {gone.Count}: off the queue, left in the folder");
        foreach (var item in chosen)
            Activity.Write(settings, log, "keep", ActivityJournal.By.Hand, item.Str("subject"), "by hand", "off the queue, left where it is",
                item.Str("key") ?? item.Req("id"), $"mail-triage requeue {item.Req("id")}");
        return gone.Count;
    }

    /// <summary>A hold made by hand (1.18.0), recorded beside what the rules deleted, moved and declined, so the next review
    /// sees it: `mail-triage deleted` lists it under "Holds", with its room and the room's answer (1.23.0).</summary>
    public static void RecordHeld(Settings settings, string subject, DateTime start, DateTime end, string? eventId,
        string? room = null, string? roomAnswer = null)
    {
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        var items = record["items"] as JsonArray ?? throw new InvalidDataException($"{settings.DeletedFile} has no items list.");
        items.Add((JsonNode)new JsonObject
        {
            ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = PyTime.Iso(start), ["from"] = settings.Email,
            ["subject"] = subject, ["rule"] = "Holds",
            ["did"] = $"held {PyTime.Strftime(start, "%a %d/%m %H:%M")}-{PyTime.Strftime(end, "%H:%M")}, "
                      + (room is null ? "no attendees" : $"room {room} ({roomAnswer ?? "no answer yet"}), no people invited")
                      + (eventId is null ? "" : $" ({eventId})"),
        });
        StateFiles.Save(settings.DeletedFile, record);
        Activity.Write(settings, null, "hold", ActivityJournal.By.Hand, subject, "by hand",
            $"held {PyTime.Strftime(start, "%a %d/%m %H:%M")}-{PyTime.Strftime(end, "%H:%M")}" + (room is null ? ", no attendees" : $", room {room} ({roomAnswer ?? "no answer yet"})"),
            eventId, eventId is null ? null : $"mail-triage cancel {eventId}");   // 1.33.0
    }

    /// <summary>Record a `respond` or `cancel` (1.22.0) in the deleted file, under its own heading ("Answered by hand",
    /// "Cancelled by hand", "Deleted by hand"), so the review sees every calendar write made from a session.</summary>
    public static void RecordCalendarWrite(Settings settings, string heading, string subject, DateTime start, string from, string did,
        string? what = null, string? item = null, string? undo = null, bool unconfirmed = false)
    {
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        var items = record["items"] as JsonArray ?? throw new InvalidDataException($"{settings.DeletedFile} has no items list.");
        items.Add((JsonNode)new JsonObject
        {
            ["when"] = NowMicro(), ["folder"] = "Calendar", ["received"] = PyTime.Iso(start), ["from"] = from,
            ["subject"] = subject, ["rule"] = heading, ["did"] = did,
        });
        StateFiles.Save(settings.DeletedFile, record);
        if (what is not null)   // 1.33.0
            Activity.Write(settings, null, what, ActivityJournal.By.Hand, subject, "by hand", did, item, undo, unconfirmed);
    }

    /// <summary>Empty the queue; what the rules deleted counts as seen too.</summary>
    public static int Clear(Settings settings, Action<string> log)
    {
        var count = Queue(settings).Count;
        SaveQueue(settings, []);
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        record["seen_until"] = NowMicro();
        StateFiles.Save(settings.DeletedFile, record);
        log($"queue cleared: {count}");
        Activity.Write(settings, log, "clear", ActivityJournal.By.Hand, null, "by hand",
            $"{count} item{(count == 1 ? "" : "s")} off the queue, each left where it is; what the rules deleted marked as seen", null, null);
        return count;
    }

    /// <summary>What the rules deleted since the queue was last cleared (or all that's kept), oldest first.</summary>
    public static List<JsonObject> Deleted(Settings settings, bool everything = false)
    {
        var record = StateFiles.LoadObject(settings.DeletedFile, () => new JsonObject { ["items"] = new JsonArray() });
        var since = everything ? "" : record.Has("seen_until") ? Py.Str(record.Get("seen_until")) : "";
        return record.Get("items").Objects().Where(i => PyStr.CompareCodePoints(i.Req("when"), since) > 0)
            .Select(i => (JsonObject)i.DeepClone()).ToList();
    }
}
