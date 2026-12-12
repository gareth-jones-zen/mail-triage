using System.Globalization;
using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>A decline of one of your 1:1s or catch-ups (1.42.0; when_declined). When the other person declines one
/// occurrence of a meeting you organise with only them in it, by a "Declined" response that proposes no new time, that
/// occurrence moves to the nearest time you're both free (the 1:1s' slot finding: the same time on the nearest day, else
/// the nearest slot; working hours, neither of you off that day, within declined_days, before the series' next occurrence
/// that isn't cancelled), with declined_note, and the response is deleted, as an accepted proposal is. What can't be
/// settled by rule is queued for you as a one-to-one item, with the reason and a suggested time: no free slot, a slot
/// within declined_raise_within_working_days of the next occurrence (or, with cancel_if_within_working_days, too soon
/// after the one before it), an occurrence you moved yourself (respect_owner_moves), max_moves_per_occurrence reached, a
/// decline of the whole series, more than one other person in it, or when_declined = "ask". A proposal is still the
/// proposals sweep's; a tentative isn't a decline; a group meeting, or someone else's, is triaged as any other email.
/// <para>The responses are read in [invites] proposals_folders, by the same sweep as proposals; the folder pass leaves
/// a decline this handles to it. A decline the folder pass queued as "no rule matched" before this version (or before
/// its when_declined was set) is examined once by the next run (DeclinedChecked records it).</para></summary>
public sealed class Declines
{
    /// <summary>Recorded in the raised state for a queued "no rule matched" email examined once as a possible decline.</summary>
    public const string DeclinedChecked = "declined-checked:";

    private readonly Settings settings;
    private readonly Mailbox mailbox;
    private readonly ICalendar calendar;
    private readonly JsonObject raised;
    private readonly Action<string> log;
    private readonly bool dryRun;
    private readonly DateTime now;
    private readonly Dictionary<string, JsonObject> reads = new(StringComparer.Ordinal);
    private readonly Dictionary<string, Verdict?> verdicts = new(StringComparer.Ordinal);

    private Declines(Settings settings, Mailbox mailbox, ICalendar calendar, JsonObject raised, HashSet<string> requeue, Action<string> log, bool dryRun,
        DateTime now)
    {
        (this.settings, this.mailbox, this.calendar, this.raised, Requeue, this.log, this.dryRun, this.now) =
            (settings, mailbox, calendar, raised, requeue, log, dryRun, now);
    }

    /// <summary>Queued "no rule matched" emails in a proposals folder, not yet examined as a decline.</summary>
    public HashSet<string> Requeue { get; }

    /// <summary>Keys of emails this run dealt with (moved and deleted): off the queue.</summary>
    public HashSet<string> Gone { get; } = new(StringComparer.Ordinal);

    /// <summary>Whether any 1:1 or catch-up has when_declined other than "off".</summary>
    public static bool On(Settings settings) =>
        (settings.OneToOnes is { } o && (o.Declined.When != "off" || o.Reports.Any(r => o.HandlingFor(r).Declined.When != "off")))
        || (settings.CatchUps is { } c && (c.Declined.When != "off" || c.Entries.Any(e => e.Handling.Declined.When != "off")));

    /// <summary>The handler for one run, or null when it's off (no when_declined set, no proposals folder, no calendar).</summary>
    public static Declines? For(Settings settings, Mailbox mailbox, ICalendar? calendar, JsonObject raised, IEnumerable<JsonObject> queued,
        Action<string> log, bool dryRun, DateTime? now = null)
    {
        if (calendar is null || settings.Invites is not { ProposalsFolders.Count: > 0 } invites || !On(settings))
            return null;
        var requeue = queued.Where(i => i.Str("type") is null && i.Str("rule") == "no rule matched"
                                        && invites.ProposalsFolders.Contains(i.Str("folder") ?? "", StringComparer.OrdinalIgnoreCase)
                                        && i.Str("key") is { Length: > 0 } k && !raised.ContainsKey(DeclinedChecked + k))
            .Select(i => i.Req("key")).ToHashSet(StringComparer.Ordinal);
        return new Declines(settings, mailbox, calendar, raised, requeue, log, dryRun, now ?? Clock.Now);
    }

    /// <summary>The response read whole, with its meeting (once a run).</summary>
    public JsonObject Read(string id)
    {
        if (!reads.TryGetValue(id, out var full))
            reads[id] = full = Proposals.ReadResponse(mailbox.Graph, id);
        return full;
    }

    /// <summary>For the folder pass: a meeting response this handles (so the folder pass leaves it to the sweep).</summary>
    public bool Wants(JsonObject message)
    {
        if (message.Str("@odata.type") != "#microsoft.graph.eventMessageResponse")
            return false;
        try
        {
            return Judge(message, Read(message.Req("id"))) is not null;
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status is 400 or 404)
        {
            return false;
        }
    }

    /// <summary>What's to be done with a decline: move it, queue it, or (Done) it was already moved by mail-triage.</summary>
    public sealed record Verdict(string Action, string Label, string Key, OneToOne Person, JsonObject Meeting, DateTime Start, DateTime End, string Why,
        (DateTime Start, DateTime End)? To = null, string? Suggest = null, string Note = "");

    private static bool IsDecline(JsonObject full) =>
        full.Str("responseType") == "declined" || full.Str("meetingMessageType") == "meetingDeclined";

    private DateTime Local(JsonNode? value) => PyTime.Local(Proposals.Aware(value, calendar.Zone()), calendar.Zone());

    /// <summary>The decision for one response (cached by its id); null: not a decline this handles.</summary>
    public Verdict? Judge(JsonObject m, JsonObject full)
    {
        var id = m.Req("id");
        if (!verdicts.TryGetValue(id, out var v))
            verdicts[id] = v = Decide(m, full);
        return v;
    }

    private Verdict? Decide(JsonObject m, JsonObject full)
    {
        if (full.Truthy("proposedNewTime") || !IsDecline(full))
            return null;   // a proposal is the proposals sweep's; an acceptance or a tentative isn't a decline
        var e = full.Get("event") as JsonObject ?? [];
        if (!e.Truthy("id") || e.Truthy("isCancelled") || !e.Truthy("isOrganizer"))
            return null;   // not your meeting (or it's gone)
        var eventId = e.Req("id");
        var who = m.Get("from").Get("emailAddress");
        var decliner = (who.Str("address") ?? "").ToLowerInvariant();
        var name = who.Str("name") is { Length: > 0 } n ? n : decliner;
        if (!full.Has("startDateTime") || !full.Has("endDateTime"))
            return null;
        var (oldStart, oldEnd) = (Local(full.Get("startDateTime")), Local(full.Get("endDateTime")));
        // 1.42.1: the response's own type isn't to be trusted. A decline of one occurrence of a series reads "seriesMaster"
        // there (4 Dec 2026, a fortnightly catch-up's 10:00 declined that morning): its event is the occurrence itself, an
        // exception Exchange made when the answer was recorded. What the event is decides: the occurrence at the declined
        // time (by its own id; by its series' id only when the response doesn't say series), else the whole series when the
        // event is a series' master, else an occurrence that has moved since.
        var zone = calendar.Zone();
        var around = calendar.Between(Proposals.Aware(full.Get("startDateTime"), zone), Proposals.Aware(full.Get("endDateTime"), zone));
        bool At(JsonObject x) => !x.Truthy("isCancelled") && InviteTriage.Times(x).Start == oldStart;
        var meeting = around.FirstOrDefault(x => x.Str("id") == eventId && At(x));
        if (meeting is null && full.Str("type") != "seriesMaster")
            meeting = around.FirstOrDefault(x => x.Str("seriesMasterId") == eventId && At(x));
        var series = meeting is null && (full.Str("type") == "seriesMaster" || around.Any(x => x.Str("seriesMasterId") == eventId));
        var movedSince = false;
        if (series)
            meeting = calendar.Events(DateOnly.FromDateTime(now), 42).Where(x => x.Str("seriesMasterId") == eventId && !x.Truthy("isCancelled")
                                                                                 && InviteTriage.Times(x).End > now)
                .OrderBy(x => InviteTriage.Times(x).Start).FirstOrDefault();
        else if (meeting is null && Event(eventId) is { } now2 && !now2.Truthy("isCancelled") && InviteTriage.Times(now2).Start != oldStart)
            (meeting, movedSince) = (now2, true);
        if (meeting is null || Covered(meeting, decliner, name) is not { } cover)
            return null;
        var (person, g, catchUp, others) = cover;
        if (g.Declined.When == "off")
            return null;
        var label = catchUp ? "catch-up" : "1:1";
        var key = catchUp ? "catch-up" : "one-to-one";
        var meetingId = meeting.Req("id");
        var (start, end) = InviteTriage.Times(meeting);
        if (!series)
        {
            // It may have started or passed, as long as it's today or later and the decline came before it ended.
            if (DateOnly.FromDateTime(oldStart) < DateOnly.FromDateTime(now))
                return null;
            if (m.Str("receivedDateTime") is { Length: > 0 } r && DateTimeOffset.TryParse(r, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var at)
                && PyTime.Local(at, calendar.Zone()) >= oldEnd)
                return null;
        }
        var why = $"{person.Name} declined {InviteTriage.Day(oldStart)}–{InviteTriage.Hm(oldEnd)}";
        Verdict Ask(string reason, string? suggest) => new("ask", label, key, person, meeting, start, end, $"{why}: {reason}", Suggest: suggest);
        if (series)
            return Ask("the whole series, not one occurrence, so yours to decide",
                "reply to them, or change the series (`mail-triage series-change`); nothing was moved");
        var ledger = MoveLedger.Load(settings);
        if (movedSince)
        {
            if (ledger.Data[meetingId] is JsonObject entry && entry.Str("auto") == MoveLedger.Stamp(start))
                return new Verdict("done", label, key, person, meeting, start, end,
                    $"{why}; already moved to {InviteTriage.Day(start)}–{InviteTriage.Hm(end)} by mail-triage (its double-booked rule)");
            return Ask($"it has moved since, to {InviteTriage.Day(start)}–{InviteTriage.Hm(end)}", "nothing, if the new time suits them; otherwise move it");
        }
        var plan = OneToOnePlanner.PlanDeclined(settings, calendar, meeting, person, catchUp, g, now);
        var moveTo = plan.Slot is { } s ? $"move it to {InviteTriage.Day(s.Start)}–{InviteTriage.Hm(s.End)}, or leave it" : null;
        if (others > 1)
            return Ask($"{others} other people are in it, and moving it would move them too", moveTo ?? plan.Suggest);
        if (ledger.Of(meetingId, start) is { } held && g.RespectOwnerMoves)
            return Ask($"held: {held.Text}, so it's queued for you instead of moved (respect_owner_moves)",
                moveTo is not null ? moveTo.Replace(", or leave it", ", or leave it where you put it") : plan.Suggest);
        var moves = raised.Get($"{key}-clash-moves:{meetingId}") is JsonValue mv && mv.TryGetValue<long>(out var count) ? count : 0;
        if (moves >= g.DoubleBooked.MaxMoves)
            return Ask($"moved by mail-triage {moves} time(s) already (max_moves_per_occurrence)", moveTo ?? plan.Suggest);
        if (plan.Slot is not { } to)
            return Ask($"no free slot: {plan.Problem}", plan.Suggest);
        if (g.Declined.When == "ask")
            return Ask("yours to decide (when_declined = \"ask\")", moveTo);
        if (plan.TooClose is { } close)
            return Ask($"too close to the next one: {close}", $"{moveTo}, or cancel it");
        if (plan.TooSoon is { } soon)
            return Ask(soon, $"{moveTo}, or cancel it");
        return new Verdict("move", label, key, person, meeting, start, end, why, to, Note: g.Declined.Note);
    }

    private JsonObject? Event(string eventId)
    {
        try
        {
            return calendar.Event(eventId);
        }
        catch (Exception error) when (error is M365Graph.GraphRequestException or InvalidOperationException)
        {
            return null;
        }
    }

    /// <summary>Whether a meeting is a 1:1 or catch-up that the decliner is the other person in: the person, its handling,
    /// whether it's a catch-up, and how many other people are in it (rooms aren't people). A [[one_to_one]] with someone
    /// added, or a [[catch_up]] matched by its subject with someone added, still counts (and is queued for that).</summary>
    private (OneToOne Person, LeaveHandling G, bool CatchUp, int Others)? Covered(JsonObject meeting, string decliner, string name)
    {
        var rooms = settings.HoldRooms.Select(r => r.Address.ToLowerInvariant()).ToHashSet();
        var people = InviteTriage.People(meeting).Select(InviteTriage.Address).Where(a => a.Length > 0 && a != settings.Email && !rooms.Contains(a))
            .Distinct().ToList();
        if (!people.Contains(decliner))
            return null;
        var subject = meeting.StrOr("subject");
        if (settings.OneToOnes is { } o && o.Reports.FirstOrDefault(r => OneToOnePlanner.IsOneToOne(settings, r, meeting)) is { } report)
            return report.Email == decliner ? (report, o.HandlingFor(report), false, people.Count) : null;
        if (settings.CatchUps is not { } c)
            return null;
        if (CatchUpRules.Other(settings, meeting) is { } other)
            return other.Email == decliner
                ? (new OneToOne(other.Name, other.Email, subject), CatchUpRules.Handling(settings, meeting, other.Email), true, people.Count)
                : null;
        if (people.Count > 1 && meeting.Truthy("isOrganizer") && !meeting.Truthy("isCancelled") && !meeting.Truthy("isAllDay")
            && meeting.Str("type") is "occurrence" or "exception"
            && c.Entries.FirstOrDefault(e => e.Subject is not null && PyRegex.IsMatch(e.Subject, subject, true) && (e.Email is null || e.Email == decliner)) is { } entry)
            return (new OneToOne(name, decliner, subject), entry.Handling, true, people.Count);
        return null;
    }

    /// <summary>For the sweep: a decline this handles, moved (and the response deleted) or queued; false for anything
    /// else (the caller treats it as before). requeued: queued earlier as "no rule matched", examined once now.</summary>
    public bool Take(JsonObject m, JsonObject full, string k, bool requeued, List<JsonObject> items, List<JsonObject> acted, HashSet<string> seen)
    {
        if (requeued && !dryRun)
            raised[DeclinedChecked + k] = PyTime.Iso(Clock.Now, "seconds");
        if (Judge(m, full) is not { } v)
            return false;
        if (!dryRun && Gate.Current is { } gate && v.Action is "move" or "done")
        {
            // 1.45.0: paused, it waits (the decline stays where it is); after a pause, a move for a decline that arrived
            // during it (or that it held), or whose note the guard holds, is queued for you instead
            if (gate.Paused(v.Action == "move" ? Gate.Move : Gate.Delete, k))
            {
                if (requeued)
                    seen.Add(k);
                return true;
            }
            if (v.Action == "move"
                && (gate.RaiseInstead(Gate.Move, k, m.Str("receivedDateTime")) ?? gate.NoteHeld(Gate.Move, v.Note, [v.Person.Email])) is { } raise)
                v = v with
                {
                    Action = "ask", Why = $"{v.Why}: RAISED, not moved on its own: {raise}",
                    Suggest = v.To is { } to ? $"move it to {InviteTriage.Day(to.Start)}–{InviteTriage.Hm(to.End)}, or leave it" : null,
                };
        }
        var meetingId = v.Meeting.Req("id");
        var when = $"{InviteTriage.Day(v.Start)}–{InviteTriage.Hm(v.End)}";
        var from = m.Get("from").Get("emailAddress").Str("address") ?? "";
        if (v.Action is "move" or "done")
        {
            var to = v.To ?? (v.Start, v.End);
            string? unknown = null;
            if (!dryRun)
            {
                if (v.Action == "move")
                {
                    unknown = Unconfirmed.Try(() => calendar.Move(meetingId, to.Start, to.End, v.Note));
                    MoveLedger.Update(settings, l => l.Automatic(meetingId, to.Start, Clock.Now), log);   // its own move, not yours
                    var movesKey = $"{v.Key}-clash-moves:{meetingId}";
                    raised[movesKey] = (raised.Get(movesKey) is JsonValue mv && mv.TryGetValue<long>(out var count) ? count : 0) + 1;
                    // So the double-booked rule doesn't move it again for the same decline, its answer not yet reset.
                    raised[$"{v.Key}-declined-moved:{meetingId}"] = MoveLedger.Stamp(to.Start);
                    if (unknown is not null)
                        raised[$"{v.Key}-unconfirmed:{meetingId}@{MoveLedger.Stamp(v.Start)}"] = PyTime.Iso(Clock.Now, "seconds");
                }
                if (unknown is null)
                {
                    mailbox.Delete(m.Req("id"));
                    Gone.Add(k);
                }
                raised[k] = PyTime.Iso(Clock.Now, "seconds");
            }
            var rule = $"{v.Label} moved: declined";
            var did = v.Action == "done" ? v.Why
                : $"{v.Why}; moved to {InviteTriage.Day(to.Start)}–{InviteTriage.Hm(to.End)}" + (v.Note.Length > 0 ? $"; note: \"{v.Note}\"" : "");
            var entry = new JsonObject
            {
                ["received"] = m.Get("receivedDateTime").Copy(), ["from"] = from, ["subject"] = m.GetCopy("subject", ""), ["rule"] = rule, ["why"] = did,
            };
            if (unknown is not null)
                Unconfirmed.Mark(entry, unknown, rule);
            else if (!dryRun)
                entry["key"] = k;   // deleted, so `restore` can find it in Deleted Items
            if (v.Action == "move")
                Activity.Mark(entry, "move", meetingId, Activity.MoveBack(meetingId, v.Start, v.End));
            else
                Activity.Mark(entry, "delete", meetingId);
            acted.Add(entry);
            log(unknown is not null
                ? $"move may have gone, not resent; the decline is left in its folder  [{v.Label} declined] {did}: {unknown}"
                : v.Action == "done" ? $"{(dryRun ? "would delete" : "deleted")}  [{v.Label} declined] {did}"
                : $"{(dryRun ? "would move" : "moved")}  [{v.Label} declined] {did}");
            return true;
        }
        seen.Add(k);
        items.Add(new JsonObject
        {
            ["folder"] = "Calendar", ["type"] = "one-to-one", ["id"] = meetingId, ["key"] = k, ["email"] = m.Req("id"),
            ["received"] = PyTime.Iso(v.Start, "minutes"), ["from"] = v.Person.Name, ["subject"] = $"{v.Meeting.StrOr("subject")}: {when}", ["preview"] = "",
            ["rule"] = $"{v.Label} declined", ["check"] = $"DECIDE: {v.Why}. Suggest: {v.Suggest}", ["webLink"] = v.Meeting.Get("webLink").Copy(),
        });
        raised[k] = PyTime.Iso(Clock.Now, "seconds");
        log($"{(dryRun ? "would queue" : "queued")}  [{v.Label} declined] {v.Why}. Suggest: {v.Suggest}");
        return true;
    }
}

public static partial class OneToOnePlanner
{
    /// <summary>Where a declined occurrence could go (1.42.0): the slot (or why there's none), a suggestion for when it's
    /// queued, and, for a slot, whether it's too close to the series' next occurrence (declined_raise_within_working_days)
    /// or too soon after the one before it (cancel_if_within_working_days).</summary>
    public sealed record DeclinedPlan((DateTime Start, DateTime End)? Slot, string? Problem, string Suggest, string? TooClose, string? TooSoon);

    /// <summary>The nearest time you're both free for a declined occurrence (Nearest over FreeStarts, as a leave move):
    /// weekdays from today to declined_days after it, neither of you off, both free, ending by the series' next occurrence
    /// that isn't cancelled. Reads only.</summary>
    public static DeclinedPlan PlanDeclined(Settings settings, ICalendar calendar, JsonObject meeting, OneToOne person, bool catchUp, LeaveHandling g,
        DateTime now)
    {
        var (start, end) = InviteTriage.Times(meeting);
        var d = g.Declined;
        var today = DateOnly.FromDateTime(now);
        var day = DateOnly.FromDateTime(start);
        var lastDay = day.AddDays((int)d.Days);
        var first = Monday(today < day ? today : day);
        var last = Monday(lastDay).AddDays(14);
        var events = calendar.Events(first, last.DayNumber - first.DayNumber);
        var bank = BankHolidays(settings, events);
        var mine = MyLeave(settings, events);
        var diaries = new CatchUpRules.Diaries(calendar, first, last);
        var theirs = catchUp ? CatchUpRules.TheirLeave(settings, diaries, person.Email, first, last, Leave.Midday(settings)) : ReportLeave(settings, person, events);
        var x = new Context(settings, person, mine, theirs ?? [], bank, events, new Schedules(calendar), now, diaries,
            new History(settings, calendar, events, first));
        var suggest = Suggest(x, meeting, Monday(day));
        if (theirs is null)
            return new(null, $"couldn't read {person.Name}'s calendar", "move it by hand", null, null);
        var next = meeting.Str("seriesMasterId") is { Length: > 0 } series
            ? events.Where(e => e.Str("seriesMasterId") == series && e.Str("id") != meeting.Str("id") && !e.Truthy("isCancelled")
                                && InviteTriage.Times(e).Start > start)
                .Select(e => (DateTime?)InviteTriage.Times(e).Start).Min()
            : null;
        var from = today < day ? today : day;
        var days = new List<DateOnly>();
        for (var dd = from < today ? today : from; dd <= lastDay; dd = dd.AddDays(1))
            if (dd.DayOfWeek is not (DayOfWeek.Saturday or DayOfWeek.Sunday) && !bank.Contains(dd) && !mine.ContainsKey(dd) && !theirs.ContainsKey(dd)
                && (next is null || dd <= DateOnly.FromDateTime(next.Value)))
                days.Add(dd);
        if (days.Count == 0)
            return new(null, "no day within declined_days when neither of you is off", suggest, null, null);
        var busy = Busy(events, meeting);
        foreach (var monday in days.Select(Monday).Distinct())
        {
            if (x.Schedules.Week(person.Email, monday, (start, end)) is not { } week)
                return new(null, $"couldn't read {person.Name}'s calendar", suggest, null, null);
            busy.AddRange(week);
        }
        if (next is { } n)
            busy.Add((n, DateTime.MaxValue));   // it has to end by the next one
        if (Nearest(settings, start, end - start, days, busy, now) is not { } slot)
            return new(null, $"no time when you're both free between now and {(next is { } nx ? $"the next one ({InviteTriage.Day(nx)})" : $"{PyTime.Strftime(lastDay, "%a %d %b")} (declined_days = {d.Days})")}",
                suggest, null, null);
        string? close = null;
        if (next is { } nextStart && d.RaiseWithin > 0)
        {
            var off = new HashSet<DateOnly>(bank);
            off.UnionWith(mine.Keys);
            off.UnionWith(theirs.Keys);
            var count = WorkingDaysAfter(DateOnly.FromDateTime(slot.Start), DateOnly.FromDateTime(nextStart), off);
            if (count <= d.RaiseWithin)
                close = $"nearest free time {InviteTriage.Day(slot.Start)} is {count} working day{(count == 1 ? "" : "s")} before the next one, "
                        + $"{PyTime.Strftime(nextStart, "%a %d %b")}: within declined_raise_within_working_days = {d.RaiseWithin}";
        }
        var soon = TooSoon(x, g, meeting, slot.Start, "queued for you instead of moved");
        return new(slot, null, suggest, close, soon);
    }
}
