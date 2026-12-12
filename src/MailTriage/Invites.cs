using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>Something already holding time in the calendar (invites.commitments), or a clash taken from it.</summary>
public sealed class Held
{
    public required string Id { get; init; }
    public required string Subject { get; init; }
    public required DateTime Start { get; init; }
    public required DateTime End { get; init; }
    public required string Kind { get; set; }
    /// <summary>"start" or "end" for travel at either end of the day.</summary>
    public string? Edge { get; set; }
    /// <summary>Where it could move to (a clash only).</summary>
    public (DateTime Start, DateTime End)? To { get; set; }

    public Held Copy() => new() { Id = Id, Subject = Subject, Start = Start, End = End, Kind = Kind, Edge = Edge, To = To };
}

/// <summary>The recommendation for one invite (invites.assess).</summary>
public sealed record Verdict(string Recommendation, string Why, List<string> Decline, string Note, JsonArray Clashes,
    bool LeaveOnly = false, bool OwnMovesOnly = false, bool Marker = false, bool HalfDayUnknown = false);

/// <summary>Meeting invites: raised with a recommendation, answered on your say-so (invites.py). Judged on time and
/// context, not sender: leave, a clash with something fixed (decline), clashes only with what can move (accept and
/// move), markers that hold no time (accept), otherwise accept with notes. accept_shortened answers on its own a
/// meeting you'd accepted that was only shortened. A decline is for the instance, never the series.</summary>
public static class InviteTriage
{
    public static readonly string[] Pending = ["none", "notResponded"];
    public static readonly string[] Committed = ["accepted", "tentativelyAccepted", "organizer"];
    public static readonly string[] MovableKinds = ["your block", "your meeting", "travel"];
    public static readonly TimeSpan Step = TimeSpan.FromMinutes(15);

    internal static string Hm(DateTime t) => PyTime.Strftime(t, "%H:%M");
    internal static string Day(DateTime t) => PyTime.Strftime(t, "%a %d %b %H:%M");

    public static (DateTime Start, DateTime End) Times(JsonObject e) =>
        (PyTime.FromIso(e.Get("start").Req("dateTime")[..Math.Min(19, e.Get("start").Req("dateTime").Length)]),
         PyTime.FromIso(e.Get("end").Req("dateTime")[..Math.Min(19, e.Get("end").Req("dateTime").Length)]));

    public static List<JsonObject> People(JsonObject e) =>
        e.Get("attendees").Objects().Where(a => a.Str("type") != "resource").ToList();

    internal static string Address(JsonObject attendee) => (attendee.Get("emailAddress").Str("address") ?? "").ToLowerInvariant();

    public static (string Name, string Address) Organiser(JsonObject e)
    {
        var who = e.Get("organizer").Get("emailAddress");
        return (who.StrOr("name"), (who.Str("address") ?? "").ToLowerInvariant());
    }

    private static bool Any(IEnumerable<string> patterns, string text) => patterns.Any(p => PyRegex.IsMatch(p, text, true));

    /// <summary>required, optional, or group (you're not on the list by name: a distribution list).</summary>
    public static string MyPlace(JsonObject e, string? email)
    {
        var mine = People(e).FirstOrDefault(a => Address(a) == email);
        return mine is null ? "group" : mine.Has("type") ? Py.Str(mine.Get("type")) : "required";
    }

    private static IEnumerable<DateOnly> DaysOf(DateTime start, DateTime end)
    {
        var last = DateOnly.FromDateTime(end - TimeSpan.FromMinutes(1));
        for (var day = DateOnly.FromDateTime(start); day <= last; day = day.AddDays(1))
            yield return day;
    }

    internal static IEnumerable<DateOnly> SpanDays(JsonObject e)
    {
        var (start, end) = Times(e);
        return DaysOf(start, end);
    }

    /// <summary>Your days off (1.17.0: [leave], the shared rules; see DaysOffView): whole days off, and those that are only
    /// a bank holiday, which get the bank holiday note rather than the leave one.</summary>
    public static (HashSet<DateOnly> Away, HashSet<DateOnly> BankOnly) DaysOff(Settings settings, List<JsonObject> events)
    {
        var view = Leave.View(settings, events);
        return (view.Away, view.BankOnly);
    }

    /// <summary>The decline note for a day off: the bank holiday note on a day that's only a bank holiday, else the leave
    /// note (which spans the whole stretch away, bank holidays included).</summary>
    public static string OffNote(Settings settings, DateOnly day, HashSet<DateOnly> away, HashSet<DateOnly>? bankOnly) =>
        bankOnly is not null && bankOnly.Contains(day) ? settings.Invites!.BankHolidayNote : LeaveNote(settings, day, away);

    /// <summary>"On annual leave", or "On annual leave 16/12 to 31/12" for leave longer than a day. A weekend inside
    /// the leave doesn't break it; one at either end isn't counted.</summary>
    public static string LeaveNote(Settings settings, DateOnly day, HashSet<DateOnly> away)
    {
        bool Inside(DateOnly d) => away.Contains(d) || (PyTime.Weekday(d) >= 5
            && (away.Contains(d.AddDays(-2)) || away.Contains(d.AddDays(-1))) && (away.Contains(d.AddDays(1)) || away.Contains(d.AddDays(2))));
        var first = day;
        var last = day;
        while (Inside(first.AddDays(-1)))
            first = first.AddDays(-1);
        while (Inside(last.AddDays(1)))
            last = last.AddDays(1);
        var note = settings.Invites!.LeaveNote;
        var format = settings.Invites.DateFormat;
        return first == last ? note : $"{note} {PyTime.Strftime(first, format)} to {PyTime.Strftime(last, format)}";
    }

    public static bool Matches(InviteRule rule, JsonObject e, string? email)
    {
        var (name, address) = Organiser(e);
        return (rule.Subject is null || PyRegex.IsMatch(rule.Subject, e.StrOr("subject"), true))
               && (rule.Organiser is null || PyRegex.IsMatch(rule.Organiser, $"{name} {address}", true))
               && (rule.AllDay is null || e.Truthy("isAllDay") == rule.AllDay)
               && (rule.ShowAs is null || (e.Str("showAs") is { } showAs && rule.ShowAs.Contains(showAs)))
               && (rule.ViaGroup is null || (MyPlace(e, email) == "group") == rule.ViaGroup)
               && (rule.Optional is null || (MyPlace(e, email) == "optional") == rule.Optional)
               && (rule.MinPeople is null || People(e).Count >= rule.MinPeople);
    }

    /// <summary>What you've already given time to: meetings you organise or have accepted (tentative counts), and your
    /// own blocks. All-day markers and anything shown as free don't hold time.</summary>
    public static List<Held> Commitments(Settings settings, List<JsonObject> events)
    {
        var invites = settings.Invites!;
        var output = new List<Held>();
        foreach (var e in events)
        {
            var response = e.Get("responseStatus").Str("response");
            if (e.Truthy("isCancelled") || e.Truthy("isAllDay") || e.Str("showAs") == "free" || response is null || !Committed.Contains(response))
                continue;
            // Your leave and bank holidays are days off, not clashes (1.11.0): until then a leave entry shown as out of
            // office also counted as a fixed block, so a series free apart from your leave looked like it clashed.
            if (Leave.IsLeaveEntry(settings, Leave.ToDayEvent(settings, e)))
                continue;
            var subject = e.StrOr("subject");
            var own = e.Truthy("isOrganizer");
            var block = own && !People(e).Any(a => Address(a) != settings.Email);
            string kind;
            if (Any(invites.Protected, subject))
                kind = "protected";
            else if (block && Any(invites.CommuteBlocks, subject))
                kind = "travel";   // decided below: movable only at either end of the day
            else if (block && (Any(invites.FixedBlocks, subject) || e.Str("showAs") == "oof"))
                kind = "fixed block";
            else if (block)
                kind = "your block";
            else if (own)
                kind = "your meeting";
            else
                kind = response == "tentativelyAccepted" ? "tentative" : "accepted";
            var (start, end) = Times(e);
            output.Add(new Held { Id = e.Req("id"), Subject = subject, Start = start, End = end, Kind = kind });
        }
        // Travel at the start or end of the day can move (come in earlier, leave later); in the middle, it can't.
        foreach (var c in output)
        {
            if (c.Kind != "travel")
                continue;
            var date = c.Start.Date;
            var day = output.Where(o => o.Start.Date == date && o.End.Date == date).ToList();
            if (day.Count == 0)
                throw new InvalidOperationException("min() arg is an empty sequence");   // as Python fails on travel past midnight
            if (c.Start <= day.Min(o => o.Start))
                c.Edge = "start";
            else if (c.End >= day.Max(o => o.End))
                c.Edge = "end";
            else
                c.Kind = "travel mid-day";
        }
        return output;
    }

    public static List<Held> Clashes(JsonObject e, List<Held> held)
    {
        var (start, end) = Times(e);
        var id = e.Str("id");
        return held.Where(c => c.Id != id && c.Start < end && c.End > start).ToList();
    }

    private static DateTime At(DateOnly day, string time) => day.ToDateTime(TimeOnly.MinValue) + PyTime.TimeFromIso(time);

    /// <summary>Where a movable clash could go: the nearest free slot of the same length, within its limits.</summary>
    public static (DateTime Start, DateTime End)? FreeSlot(Settings settings, Held c, List<Held> held, (DateTime Start, DateTime End) avoid,
        HashSet<DateOnly> away, DateTime now)
    {
        var invites = settings.Invites!;
        var length = c.End - c.Start;
        var limit = invites.Movable.FirstOrDefault(m => PyRegex.IsMatch(m.Subject, c.Subject, true));
        DateTime? deadline = null;
        var startDay = DateOnly.FromDateTime(c.Start);
        var days = new List<DateOnly> { startDay };
        var hours = c.Kind == "travel" ? invites.TravelHours : invites.WorkingHours;
        if (c.Kind != "travel" && !(limit is not null && limit.Within == "day"))
        {
            if (limit is not null && limit.Before is { Length: > 0 } before)
            {
                var later = held.Where(h => h.Start > c.Start && PyRegex.IsMatch(before, h.Subject, true)).Select(h => h.Start).ToList();
                deadline = later.Count > 0 ? later.Min() : null;
                if (deadline is { } d)
                    days = Enumerable.Range(0, DateOnly.FromDateTime(d).DayNumber - startDay.DayNumber + 1).Select(startDay.AddDays).ToList();
            }
            else
                days.AddRange(Enumerable.Range(1, 7).Select(startDay.AddDays));
        }
        var busy = held.Where(h => h.Id != c.Id).Select(h => (h.Start, h.End)).Append(avoid).ToList();
        foreach (var day in days)
        {
            if (PyTime.Weekday(day) >= 5 || away.Contains(day))
                continue;
            var openAt = At(day, hours.Start);
            // A quirk kept for parity: Python 3.14 reads time.fromisoformat("24:00") as 00:00 (3.12 raised ValueError),
            // so a day ending "24:00" closes at the midnight it starts with and no slot is ever found. TimeFromIso does
            // the same. ("24:30" passes the settings check and fails here, in both.) one_to_ones and proposals read
            // "24:00" as the end of the day instead.
            var closeAt = At(day, hours.End);
            var options = new List<DateTime>();
            for (var t = openAt; t + length <= closeAt; t += Step)
            {
                // Travel in the morning only moves earlier (come in earlier); in the evening, only later (leave later).
                var direction = c.Edge switch { "start" => t < c.Start, "end" => t > c.Start, _ => true };
                if (t >= now && direction && (deadline is null || t + length <= deadline) && t != c.Start
                    && !busy.Any(b => b.Start < t + length && b.End > t))
                    options.Add(t);
            }
            if (options.Count > 0)
            {
                var best = options.MinBy(t => Math.Abs((t - c.Start).Ticks));
                return (best, best + length);
            }
        }
        return null;
    }

    private static string Label(Held c)
    {
        var moved = c.To is { } to ? $" -> {Day(to.Start)}–{Hm(to.End)}" : "";
        return $"{c.Subject} ({c.Kind}, {Day(c.Start)}–{Hm(c.End)}{moved})";
    }

    private static string Sorted(IEnumerable<string> labels) => string.Join("; ", labels.Distinct().Order(PyStr.Order));

    /// <summary>The recommendation for one invite (for a series, across its occurrences in the window).</summary>
    public static Verdict Assess(Settings settings, JsonObject e, List<Held> held, HashSet<DateOnly> away, List<JsonObject> seriesEvents,
        DateTime? now = null, HashSet<DateOnly>? bankOnly = null, DaysOffView? view = null)
    {
        var at = now ?? Clock.Now;
        var occurrences = seriesEvents.Count > 0 ? seriesEvents : [e];
        // With the days-off view (1.17.0), a half day counts only for the half it covers, and one whose half isn't known
        // is left for you (never answered on its own). Without it (older callers), any day in away is a day off.
        var onLeave = occurrences.Where(o => view is null ? away.Contains(DateOnly.FromDateTime(Times(o).Start)) : view.OffAt(Times(o).Start, Times(o).End) == true).ToList();
        var unknownHalf = view is null ? [] : occurrences.Where(o => view.OffAt(Times(o).Start, Times(o).End) is null).ToList();
        var avoidDays = view?.AnyLeave ?? away;
        var hits = new List<(JsonObject O, Held C)>();
        foreach (var o in occurrences)
        {
            foreach (var original in Clashes(o, held))
            {
                var c = original.Copy();
                if (MovableKinds.Contains(c.Kind))
                {
                    if (FreeSlot(settings, c, held, Times(o), avoidDays, at) is { } slot)
                        c.To = slot;
                    else
                        c.Kind += ", no free slot to move it to";
                }
                hits.Add((o, c));
            }
        }
        var fixedHits = hits.Where(h => h.C.To is null).ToList();
        var movable = hits.Where(h => h.C.To is not null).ToList();
        var notes = new List<string>();
        var place = MyPlace(e, settings.Email);
        if (place != "required")
            notes.Add(place == "optional" ? "you're optional" : "you're invited through a group");
        if (e.Str("type") is "occurrence" or "exception" or "seriesMaster")
            notes.Add($"a recurring series ({occurrences.Count} in the next {settings.Invites!.Days(at)} days)");
        if (unknownHalf.Count > 0)
            notes.Add($"on your half day {PyTime.Strftime(Times(unknownHalf[0]).Start, "%a %d %b")}, and which half isn't known");
        if (People(e).Count > 50)
            notes.Add($"a broadcast ({People(e).Count} people)");
        var (_, address) = Organiser(e);
        if (settings.Email is { Length: > 0 } email && address.Length > 0 && address.Split('@')[^1] != email.Split('@')[^1])
            notes.Add("an outside organiser");

        var decline = new List<string>();
        var note = "";
        string rec, why;
        int Distinct(IEnumerable<(JsonObject O, Held C)> list) => list.Select(h => h.O).Distinct(ReferenceEqualityComparer.Instance).Count();
        if (e.Truthy("isAllDay") || e.Str("showAs") == "free")
        {
            // A marker or a notice (a deadline, someone's leave): it holds no time, so nothing clashes with it.
            (rec, why) = ("accept", "holds no time (all-day or shown as free): a marker, not a meeting");
            hits = [];
        }
        else if (onLeave.Count > 0 && onLeave.Count == occurrences.Count)
        {
            var holiday = bankOnly is not null && onLeave.All(o => bankOnly.Contains(DateOnly.FromDateTime(Times(o).Start)));
            (rec, why) = ("decline", holiday ? "it's a bank holiday" : "you're on leave");
            decline = occurrences.Select(o => o.Req("id")).ToList();
            note = OffNote(settings, DateOnly.FromDateTime(Times(onLeave[0]).Start), away, bankOnly);
        }
        else if (fixedHits.Count > 0 && Distinct(fixedHits) == occurrences.Count)
        {
            (rec, why) = ("decline", "clashes with " + Sorted(fixedHits.Select(h => Label(h.C))));
            decline = occurrences.Select(o => o.Req("id")).ToList();
        }
        else if (movable.Count > 0 && fixedHits.Count == 0 && onLeave.Count == 0)
            (rec, why) = ("accept and move", "clashes only with things you can move: " + Sorted(movable.Select(h => Label(h.C))));
        else if (fixedHits.Count > 0 || onLeave.Count > 0)
        {
            var part = new List<string>();
            if (onLeave.Count > 0)
                part.Add($"{onLeave.Count} on leave");
            if (fixedHits.Count > 0)
                part.Add($"{Distinct(fixedHits)} clash: " + Sorted(fixedHits.Select(h => Label(h.C))));
            (rec, why) = ("accept, and decline the clashing ones", $"of {occurrences.Count} occurrences, " + string.Join("; ", part));
            decline = onLeave.Select(o => o.Req("id")).Concat(fixedHits.Select(h => h.O.Req("id"))).Distinct().Order(PyStr.Order).ToList();
            note = onLeave.Count > 0 && fixedHits.Count == 0 ? OffNote(settings, DateOnly.FromDateTime(Times(onLeave[0]).Start), away, bankOnly) : "";
        }
        else
            (rec, why) = ("accept", "no clash");
        var clashes = new JsonArray();
        foreach (var (_, c) in hits)
        {
            var o = new JsonObject
            {
                ["id"] = c.Id, ["subject"] = c.Subject, ["start"] = PyTime.Iso(c.Start, "minutes"), ["end"] = PyTime.Iso(c.End, "minutes"), ["kind"] = c.Kind,
            };
            if (c.To is { } to)
            {
                o["to"] = PyTime.Iso(to.Start, "minutes");
                o["to_end"] = PyTime.Iso(to.End, "minutes");
            }
            clashes.Add((JsonNode)o);
        }
        // What auto-answering needs to know (1.11.0): only days off stand in the way; the moves touch only your own
        // blocks and travel (which notify no one); it holds no time.
        var leaveOnly = onLeave.Count > 0 && fixedHits.Count == 0 && rec is "decline" or "accept, and decline the clashing ones";
        var ownMoves = rec == "accept and move" && movable.All(h => h.C.Kind is "your block" or "travel");
        var marker = rec == "accept" && hits.Count == 0 && (e.Truthy("isAllDay") || e.Str("showAs") == "free");
        return new Verdict(rec, why + (notes.Count > 0 ? $" ({string.Join("; ", notes)})" : ""), decline, note, clashes, leaveOnly, ownMoves, marker,
            unknownHalf.Count > 0);
    }

    private static string Start16(JsonObject e) => e.Get("start").Req("dateTime") is var s && s.Length > 16 ? s[..16] : e.Get("start").Req("dateTime");
    private static string Cut(string s, int n) => s.Length > n ? s[..n] : s;

    /// <summary>A series is raised once; a one-off once per start time, so a moved meeting comes back.</summary>
    public static string Key(JsonObject e) =>
        e.Truthy("seriesMasterId") ? $"invite:{Py.Str(e.Get("seriesMasterId"))}" : $"invite:{e.Req("id")}@{Start16(e)}";

    /// <summary>Occurrences of a series the organiser changed on their own.</summary>
    public static List<string> Exceptions(List<JsonObject> group) =>
        group.Where(e => e.Truthy("seriesMasterId") && e.Str("type") == "exception").Select(e => e.Req("id")).ToList();

    /// <summary>Only occurrences changed on their own are unanswered: the rest of their series has been answered.</summary>
    public static bool Lone(List<JsonObject> group) =>
        group.Count > 0 && group.All(e => e.Truthy("seriesMasterId") && e.Str("type") == "exception");

    /// <summary>One meeting, stable when its time changes: an occurrence by its series and day, a one-off by its id.</summary>
    public static string SlotKey(JsonObject e) =>
        e.Truthy("seriesMasterId") ? $"{Py.Str(e.Get("seriesMasterId"))}@{Cut(e.Get("start").Req("dateTime"), 10)}" : e.Req("id");

    private static JsonArray Slot(JsonObject e) =>
        J.Array([Cut(e.Get("start").Req("dateTime"), 16), Cut(e.Get("end").Req("dateTime"), 16)]);

    /// <summary>The meetings others organise that you've accepted, and their times: what accept_shortened compares with.</summary>
    public static JsonObject Remember(List<JsonObject> events)
    {
        var memory = new JsonObject();
        foreach (var e in events)
            if (!e.Truthy("isOrganizer") && !e.Truthy("isCancelled") && e.Get("responseStatus").Str("response") == "accepted")
                memory[SlotKey(e)] = Slot(e);
        return memory;
    }

    /// <summary>Why this unanswered invite is a meeting you'd accepted that has only been shortened, or null.</summary>
    public static string? Shortened(List<JsonObject> group, JsonObject accepted)
    {
        var before = new List<((DateTime Start, DateTime End) Was, (DateTime Start, DateTime End) New)>();
        DateTime? last = null;
        foreach (var e in group)
        {
            if (accepted.Get(SlotKey(e)) is not JsonArray old)
                continue;
            var (start, end) = Times(e);
            var was = (PyTime.FromIso(old[0]!.GetValue<string>()), PyTime.FromIso(old[1]!.GetValue<string>()));
            if (start < was.Item1 || end > was.Item2)
                return null;
            before.Add((was, (start, end)));
            last = last is { } l && l > start ? l : start;
        }
        if (before.Count == 0 || !before.Any(b => b.New.End - b.New.Start < b.Was.End - b.Was.Start))
            return null;
        if (group.Any(e => !accepted.ContainsKey(SlotKey(e)) && Times(e).Start < last))
            return null;   // an occurrence you hadn't accepted, among ones you had: more than a shortening
        var (w, n) = before[0];
        return $"already accepted, only shortened: {Hm(w.Start)}–{Hm(w.End)} to {Hm(n.Start)}–{Hm(n.End)}"
               + (before.Count > 1 ? $" ({before.Count} occurrences)" : "");
    }

    /// <summary>(new queue items, the keys of every pending invite seen, skipped count). accepted: what the last run
    /// remembered, replaced in place with this run's. acted: each invite answered without asking. dryRun answers nothing.</summary>
    public static (List<JsonObject> Items, HashSet<string> Seen, int Skipped) Triage(Settings settings, ICalendar calendar, JsonObject raised,
        Action<string> log, DateTime? now = null, JsonObject? accepted = null, List<JsonObject>? acted = null, bool dryRun = false,
        List<JsonObject>? eventsOut = null)
    {
        var invites = settings.Invites!;
        var at = now ?? Clock.Now;
        var events = calendar.Events(DateOnly.FromDateTime(at), invites.Days(at));
        eventsOut?.AddRange(events);
        var view = Leave.View(settings, events);
        var (away, bankOnly) = (view.Away, view.BankOnly);
        var held = Commitments(settings, events);
        var pending = events.Where(e => !e.Truthy("isOrganizer") && !e.Truthy("isCancelled")
                                        && e.Get("responseStatus").Str("response") is { } r && Pending.Contains(r) && Times(e).Start > at).ToList();
        var series = new List<(string Key, List<JsonObject> Group)>();
        foreach (var e in pending)
        {
            var k = Key(e);
            var index = series.FindIndex(s => s.Key == k);
            if (index < 0)
                series.Add((k, [e]));
            else
                series[index].Group.Add(e);
        }
        // Where only occurrences changed on their own are unanswered, each is its own invite, raised once per start time.
        foreach (var (k, group) in series.Where(s => Lone(s.Group)).ToList())
        {
            series.RemoveAll(s => s.Key == k);
            foreach (var e in group)
            {
                var key = $"invite:{e.Req("id")}@{Start16(e)}";
                var index = series.FindIndex(s => s.Key == key);
                if (index < 0)
                    series.Add((key, [e]));
                else
                    series[index] = (key, [e]);
            }
        }
        var items = new List<JsonObject>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var skipped = 0;
        var memory = Remember(events);
        var gate = dryRun ? null : Gate.Current;   // 1.45.0: right-hand's pause before each answer
        foreach (var (k, group) in series)
        {
            var first = group[0];
            var why = accepted is not null && invites.AcceptShortened ? Shortened(group, accepted) : null;
            var (start, end) = Times(first);
            // 1.45.0: after a pause, an invitation that arrived (or changed) during it, or whose answer it held, is queued
            // for you rather than answered on its own. Graph's lastModifiedDateTime is when it last came in.
            string? raise = null;
            if (why is not null && gate is not null)
            {
                if (gate.Paused(Gate.Answer, k))
                    continue;
                raise = gate.RaiseInstead(Gate.Answer, k, first.Str("lastModifiedDateTime"));
            }
            if (why is not null && raise is null)
            {
                var send = !first.Has("responseRequested") || Py.Truthy(first.Get("responseRequested"));
                string? unknown = null;
                if (!dryRun)
                {
                    List<string> targets = Lone(group) ? [first.Req("id")]
                        : [first.Truthy("seriesMasterId") ? Py.Str(first.Get("seriesMasterId")) : first.Req("id"), .. Exceptions(group)];
                    unknown = Unconfirmed.Try(() =>
                    {
                        foreach (var target in targets)
                            calendar.Respond(target, "accept", send: send);
                    });
                }
                foreach (var e in group)
                    memory[SlotKey(e)] = Slot(e);
                raised[k] = PyTime.Iso(Clock.Now, "seconds");
                if (acted is not null)
                {
                    var (oname, oaddress) = Organiser(first);
                    var entry = new JsonObject
                    {
                        ["received"] = PyTime.Iso(start, "minutes"), ["from"] = oname.Length > 0 ? oname : oaddress,
                        ["subject"] = $"{(first.StrOr("subject") is { Length: > 0 } s ? s : "(no subject)")}: {Day(start)}–{Hm(end)}",
                        ["why"] = why,
                    };
                    if (unknown is not null)
                        Unconfirmed.Mark(entry, unknown, "Accepted: already accepted, only shortened");
                    Activity.Mark(entry, "accept", Lone(group) || !first.Truthy("seriesMasterId") ? first.Req("id") : Py.Str(first.Get("seriesMasterId")),
                        Activity.Answer(first.Req("id"), "accept", series: !Lone(group)));
                    acted.Add(entry);
                }
                log(unknown is not null ? $"invite accept may have gone, not resent  [{why}] {Py.Str(first.Get("subject"))}: {unknown}"
                    : $"{(dryRun ? "would accept" : "invite accepted")}  [{why}] {Py.Str(first.Get("subject"))}");
                continue;
            }
            seen.Add(k);
            if (raised.ContainsKey(k) && raise is null)
                continue;
            var rule = invites.Rules.FirstOrDefault(r => Matches(r, first, settings.Email));
            if (rule is not null && rule.Action == "skip")
            {
                skipped++;
                raised[k] = PyTime.Iso(Clock.Now, "seconds");
                log($"invite needs no response  [{rule.Name}] {Py.Str(first.Get("subject"))}");
                continue;
            }
            var whole = first.Truthy("seriesMasterId") && !Lone(group);   // a series, answered as a whole
            var verdict = Assess(settings, first, held, away, whole ? group : [], at, bankOnly, view);
            var (name, address) = Organiser(first);
            var item = new JsonObject
            {
                ["folder"] = "Calendar", ["type"] = "invite",
                ["id"] = whole ? first.Get("seriesMasterId").Copy() : first.Req("id"), ["key"] = k,
                ["series"] = whole ? first.Get("seriesMasterId").Copy() : null, ["occurrence"] = first.Req("id"),
                ["occurrences"] = J.Array(group.Select(e => e.Req("id"))), ["exceptions"] = J.Array(whole ? Exceptions(group) : []),
                ["responseRequested"] = first.Has("responseRequested") ? first.Get("responseRequested").Copy() : true,
                ["received"] = PyTime.Iso(start, "minutes"), ["from"] = name.Length > 0 ? name : address,
                ["subject"] = $"{(first.StrOr("subject") is { Length: > 0 } subj ? subj : "(no subject)")}: {Day(start)}–{Hm(end)}",
                ["preview"] = PyStr.Head(first.StrOr("bodyPreview"), 300), ["rule"] = rule is not null ? rule.Name : "invite",
                ["check"] = $"{verdict.Recommendation.ToUpperInvariant()}: {verdict.Why}" + (verdict.Note.Length > 0 ? $" | note: \"{settings.Redact(verdict.Note)}\"" : ""),   // 1.45.0: a term as its alias
                ["recommendation"] = verdict.Recommendation, ["decline"] = J.Array(verdict.Decline), ["note"] = verdict.Note,
                ["clashes"] = verdict.Clashes, ["webLink"] = first.Get("webLink").Copy(),
            };
            if (raise is null && Auto(settings, first, verdict, rule) is { } answer && gate is not null)
            {
                if (gate.Paused(Gate.Answer, k))
                    continue;
                raise = gate.RaiseInstead(Gate.Answer, k, first.Str("lastModifiedDateTime"));
                if (raise is null && (answer.Action == "decline" || verdict.Decline.Count > 0)
                    && (!first.Has("responseRequested") || Py.Truthy(first.Get("responseRequested"))))
                    raise = gate.NoteHeld(Gate.Decline, verdict.Note, address.Length > 0 ? [address] : null);
            }
            if (raise is not null)
                item["check"] = $"RAISED, not answered on its own: {raise}. {item.Str("check")}";
            else if (Auto(settings, first, verdict, rule) is { } auto)
            {
                var unknown = dryRun ? null : Unconfirmed.Try(() => MailTriage.Triage.Apply(calendar, item, auto.Action, auto.Move, log));
                raised[k] = PyTime.Iso(Clock.Now, "seconds");
                var answered = new JsonObject
                {
                    ["received"] = PyTime.Iso(start, "minutes"), ["from"] = name.Length > 0 ? name : address, ["subject"] = item.GetCopy("subject"),
                    ["why"] = verdict.Why + (verdict.Note.Length > 0 && verdict.Decline.Count > 0 ? $" (declined {verdict.Decline.Count}: \"{verdict.Note}\")" : ""),
                    ["rule"] = auto.Label,
                };
                if (unknown is not null)
                    Unconfirmed.Mark(answered, unknown, auto.Label);
                Activity.Mark(answered, auto.Action, item.Str("id"), Activity.Answer(first.Req("id"), auto.Action, series: whole));
                acted?.Add(answered);
                log(unknown is not null ? $"invite answer may have gone, not resent  [{auto.Label}] {Py.Str(first.Get("subject"))} ({Day(start)}): {unknown}"
                    : $"{(dryRun ? "would answer" : "invite answered")}  [{auto.Label}] {Py.Str(first.Get("subject"))} ({Day(start)})");
                continue;
            }
            items.Add(item);
            raised[k] = PyTime.Iso(Clock.Now, "seconds");
            log($"invite queued  {Py.Str(first.Get("subject"))} ({Day(start)}): {verdict.Recommendation}");
        }
        if (accepted is not null && !dryRun)
        {
            accepted.Clear();
            foreach (var (key, value) in memory.ToList())
                accepted[key] = value!.DeepClone();
        }
        return (items, seen, skipped);
    }

    /// <summary>Whether to answer an invite without asking (1.11.0), and how: (action, move your own blocks, label for the
    /// record of what was done). Null: ask. A rule naming the invite always asks. Days off: declined whoever sent it.
    /// Otherwise auto_accept: no clash, or a marker that holds no time; with auto_move_blocks, clashes only with your own
    /// blocks and travel; with decline_days_off, a series free apart from your days off (those occurrences declined).
    /// Outside organisers, and invites where you're optional or invited through a group, are asked (unless allowed),
    /// except markers.</summary>
    internal static (string Action, bool Move, string Label)? Auto(Settings settings, JsonObject e, Verdict v, InviteRule? rule)
    {
        var invites = settings.Invites!;
        if (rule is not null)
            return null;
        if (v.HalfDayUnknown)
            return null;   // on a half day whose half isn't known: yours to decide (1.17.0)
        if (v.Recommendation == "decline" && v.LeaveOnly && invites.DeclineDaysOff)
            return ("decline", false, "Declined: on your days off");
        if (!invites.AutoAccept)
            return null;
        if (!v.Marker)
        {
            var (_, address) = Organiser(e);
            var outside = settings.Email is { Length: > 0 } email && address.Length > 0 && address.Split('@')[^1] != email.Split('@')[^1];
            if (outside && !invites.AutoAcceptOutside)
                return null;
            if (MyPlace(e, settings.Email) != "required" && !invites.AutoAcceptOptional)
                return null;
        }
        return v.Recommendation switch
        {
            "accept" => ("accept", false, v.Marker ? "Accepted: holds no time" : "Accepted: no clash"),
            "accept and move" when v.OwnMovesOnly && invites.AutoMoveBlocks => ("accept", true, "Accepted: your own blocks moved"),
            "accept, and decline the clashing ones" when v.LeaveOnly && invites.DeclineDaysOff => ("accept", false, "Accepted: declined on your days off"),
            _ => null,
        };
    }


    /// <summary>Decline meetings others organise that fall on your days off (1.11.0), from now to months_ahead: accepted
    /// or tentative, each occurrence once (done records it, so one you accept again is left alone), up to max_declines
    /// a run. A day is off when a leave entry (leave_pattern) or bank holiday covers it; a half day (its title says half,
    /// AM or PM) only for meetings in its hours. Returns what was done, for the record.</summary>
    /// <para>1.45.0: paused, a decline waits; after a pause, one the pause held (or for a meeting that changed during it),
    /// or whose note the outbound guard holds, is raised in <paramref name="raisedItems"/> instead of sent.</para>
    public static List<JsonObject> DeclineDaysOff(Settings settings, ICalendar calendar, List<JsonObject> events, JsonObject done,
        Action<string> log, DateTime at, bool dryRun = false, List<JsonObject>? raisedItems = null)
    {
        var gate = dryRun ? null : Gate.Current;
        var invites = settings.Invites!;
        var view = Leave.View(settings, events);
        var (away, bankOnly) = (view.Away, view.BankOnly);
        var acted = new List<JsonObject>();
        foreach (var key in done.Select(kv => kv.Key).ToList())
            if (PyStr.CompareCodePoints(key[(key.LastIndexOf('@') + 1)..], PyTime.Iso(at.Date, "minutes")) < 0)
                done.Remove(key);   // past occurrences: forgotten
        var count = 0;
        foreach (var m in events.OrderBy(e => Times(e).Start))
        {
            var response = m.Get("responseStatus").Str("response");
            if (m.Truthy("isOrganizer") || m.Truthy("isCancelled") || m.Truthy("isAllDay") || m.Str("showAs") == "free"
                || response is not ("accepted" or "tentativelyAccepted"))
                continue;
            var (start, end) = Times(m);
            if (start <= at)
                continue;
            var day = DateOnly.FromDateTime(start);
            if (view.OffAt(start, end) != true)
                continue;   // a half day whose half isn't known is left alone (`days-off` shows it)
            var key = $"{m.Req("id")}@{Start16(m)}";
            if (done.ContainsKey(key))
                continue;
            if (++count > invites.MaxDeclines)
            {
                log($"days off: more than max_declines ({invites.MaxDeclines}) to decline; the rest next run");
                break;
            }
            var note = OffNote(settings, day, away, bankOnly);
            var send = !m.Has("responseRequested") || Py.Truthy(m.Get("responseRequested"));
            if (gate is not null)
            {
                if (gate.Paused(Gate.Decline, key))
                    continue;
                var (_, organiser) = Organiser(m);
                if ((gate.RaiseInstead(Gate.Decline, key, m.Str("lastModifiedDateTime"))
                     ?? (send ? gate.NoteHeld(Gate.Decline, note, organiser.Length > 0 ? [organiser] : null) : null)) is { } raise)
                {
                    var (oname, oaddress) = Organiser(m);
                    raisedItems?.Add(Gate.HeldItem(key, m.Req("id"), PyTime.Iso(start, "minutes"), oname.Length > 0 ? oname : oaddress,
                        $"{(m.StrOr("subject") is { Length: > 0 } subj ? subj : "(no subject)")}: {Day(start)}–{Hm(end)}",
                        bankOnly.Contains(day) ? "Declined: bank holiday" : "Declined: on leave", raise, $"declined it, on your day off",
                        $"mail-triage respond {m.Req("id")} decline --note \"{gate.NoteForCommand(note)}\"", m.Get("webLink")));
                    done[key] = PyTime.Iso(Clock.Now, "seconds");
                    log($"raised, not declined ({raise})  [days off: {note}] {m.StrOr("subject")} ({Day(start)})");
                    continue;
                }
            }
            string? unknown = null;
            if (!dryRun)
            {
                // The occurrence: the rest of the series is untouched. Done even when the answer was lost: never sent twice.
                unknown = Unconfirmed.Try(() => calendar.Respond(m.Req("id"), "decline", note, send));
                done[key] = PyTime.Iso(Clock.Now, "seconds");
            }
            var (name, address) = Organiser(m);
            var entry = new JsonObject
            {
                ["received"] = PyTime.Iso(start, "minutes"), ["from"] = name.Length > 0 ? name : address,
                ["subject"] = $"{(m.StrOr("subject") is { Length: > 0 } s ? s : "(no subject)")}: {Day(start)}–{Hm(end)}",
                ["why"] = note, ["rule"] = bankOnly.Contains(day) ? "Declined: bank holiday" : "Declined: on leave",
            };
            if (unknown is not null)
                Unconfirmed.Mark(entry, unknown, "Declined");
            Activity.Mark(entry, "decline", m.Req("id"), Activity.Answer(m.Req("id"), "decline"));
            acted.Add(entry);
            log(unknown is not null ? $"decline may have gone, not resent  [days off: {note}] {m.StrOr("subject")} ({Day(start)}): {unknown}"
                : $"{(dryRun ? "would decline" : "declined")}  [days off: {note}] {m.StrOr("subject")} ({Day(start)})");
        }
        return acted;
    }

    /// <summary>What you organise on your days off (1.14.0), from now to months_ahead, each occurrence once (done):
    /// a meeting with one other person cancelled (cancel_days_off; your reports' 1:1s are [one_to_ones]', and with
    /// [catch_ups] your catch-ups are its), your own
    /// blocks deleted (remove_blocks_days_off), a meeting with more people queued for you (raise_group_days_off).
    /// Your leave and bank holiday entries themselves, all-day and free entries are left alone. Returns (queue items,
    /// what was done, keys still to be seen).</summary>
    public static (List<JsonObject> Items, List<JsonObject> Acted, HashSet<string> Seen) OwnDaysOff(Settings settings, ICalendar calendar,
        List<JsonObject> events, JsonObject done, JsonObject raised, Action<string> log, DateTime at, bool dryRun = false)
    {
        var invites = settings.Invites!;
        var view = Leave.View(settings, events);
        var offIds = view.EntryIds;
        var bankOnly = view.BankOnly;
        var reports = (settings.OneToOnes?.Reports ?? []).Select(r => r.Email.ToLowerInvariant()).ToHashSet();
        var myNote = settings.OneToOnes?.MyNote ?? "Cancelling as I'm on leave";
        var bankNote = settings.OneToOnes?.BankHolidayNote ?? "Cancelling for the bank holiday";
        var items = new List<JsonObject>();
        var acted = new List<JsonObject>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var count = 0;
        var gate = dryRun ? null : Gate.Current;   // 1.45.0
        foreach (var m in events.OrderBy(e => Times(e).Start))
        {
            if (!m.Truthy("isOrganizer") || m.Truthy("isCancelled") || m.Truthy("isAllDay") || m.Str("showAs") == "free" || offIds.Contains(m.Req("id")))
                continue;
            var (start, end) = Times(m);
            if (start <= at || view.OffAt(start, end) != true)
                continue;
            if (CatchUpRules.IsCatchUp(settings, m))
                continue;   // 1.26.0: a catch-up is [catch_ups]', which cancels or moves it
            var others = People(m).Select(Address).Where(a => a.Length > 0 && a != settings.Email).Distinct().ToList();
            var key = $"own:{m.Req("id")}@{Start16(m)}";
            var bank = bankOnly.Contains(DateOnly.FromDateTime(start));
            var subject = $"{(m.StrOr("subject") is { Length: > 0 } s ? s : "(no subject)")}: {Day(start)}–{Hm(end)}";
            if (others.Count >= 2)
            {
                if (!invites.RaiseGroupDaysOff)
                    continue;
                seen.Add(key);
                if (raised.ContainsKey(key))
                    continue;
                items.Add(new JsonObject
                {
                    ["folder"] = "Calendar", ["type"] = "own-meeting", ["id"] = key, ["key"] = key,
                    ["received"] = PyTime.Iso(start, "minutes"), ["from"] = "", ["subject"] = $"On your {(bank ? "bank holiday" : "leave")}: {subject} ({others.Count} people)",
                    ["rule"] = "your meeting on a day off", ["recommendation"] = "check",
                    ["check"] = $"CHECK: your meeting with {others.Count} people falls on your {(bank ? "bank holiday" : "leave")}. Cancel it, hand it over, "
                                + "or let it go ahead without you; then `mail-triage keep <n>`.",
                });
                raised[key] = PyTime.Iso(Clock.Now, "seconds");
                log($"{(dryRun ? "would queue" : "queued")}  [your meeting on a day off] {m.StrOr("subject")} ({Day(start)})");
                continue;
            }
            if (others.Count == 1 && (!invites.CancelDaysOff || reports.Contains(others[0])))
                continue;   // your reports' 1:1s: [one_to_ones] cancels or moves them
            if (others.Count == 0 && !invites.RemoveBlocksDaysOff)
                continue;
            if (done.ContainsKey(key))
                continue;
            if (++count > invites.MaxDeclines)
            {
                log($"days off: more than max_declines ({invites.MaxDeclines}) of your own to change; the rest next run");
                break;
            }
            var note = bank ? bankNote : myNote;
            if (gate is not null)
            {
                // 1.45.0: paused, it waits; after a pause, a cancellation (which tells the other person) the pause held, of a
                // meeting changed during it, or whose note the guard holds, is raised; removing your own block tells no one
                if (gate.Paused(others.Count == 1 ? Gate.Cancel : Gate.Remove, key))
                    continue;
                if (others.Count == 1 && (gate.RaiseInstead(Gate.Cancel, key, m.Str("lastModifiedDateTime")) ?? gate.NoteHeld(Gate.Cancel, note, others)) is { } raise)
                {
                    items.Add(Gate.HeldItem(key, m.Req("id"), PyTime.Iso(start, "minutes"), others[0], subject,
                        $"Cancelled: your meeting, {(bank ? "bank holiday" : "on leave")}", raise, "cancelled it, on your day off",
                        $"mail-triage cancel {m.Req("id")} --note \"{gate.NoteForCommand(note)}\"", m.Get("webLink")));
                    done[key] = PyTime.Iso(Clock.Now, "seconds");
                    log($"raised, not cancelled ({raise})  [days off] {m.StrOr("subject")} ({Day(start)})");
                    continue;
                }
            }
            string? unknown = null;
            if (!dryRun)
            {
                unknown = Unconfirmed.Try(() =>
                {
                    if (others.Count == 1)
                        calendar.Cancel(m.Req("id"), note);   // that occurrence: the rest of the series is untouched
                    else
                        calendar.Remove(m.Req("id"));
                });
                done[key] = PyTime.Iso(Clock.Now, "seconds");
            }
            var what = others.Count == 1 ? "Cancelled" : "Removed";
            var entry = new JsonObject
            {
                ["received"] = PyTime.Iso(start, "minutes"), ["from"] = "", ["subject"] = subject,
                ["why"] = others.Count == 1 ? note : "your own block, on a day off",
                ["rule"] = $"{what}: your {(others.Count == 1 ? "meeting" : "block")}, {(bank ? "bank holiday" : "on leave")}",
            };
            if (unknown is not null)
                Unconfirmed.Mark(entry, unknown, what);
            Activity.Mark(entry, others.Count == 1 ? "cancel" : "remove", m.Req("id"));   // told the other person, or your own block: no undo
            acted.Add(entry);
            log(unknown is not null ? $"{what.ToLowerInvariant()} may have gone, not resent  [days off] {m.StrOr("subject")} ({Day(start)}): {unknown}"
                : $"{(dryRun ? (others.Count == 1 ? "would cancel" : "would remove") : what.ToLowerInvariant())}  [days off] {m.StrOr("subject")} ({Day(start)})");
        }
        return (items, acted, seen);
    }

    /// <summary>Meetings that overlap another meeting, or a fixed block, from now to months_ahead (1.11.0), each pair
    /// queued once for you to sort out (nothing is declined: which goes is your call). Your own movable blocks and
    /// travel at either end of the day don't count; nor do days off (declined above).</summary>
    public static (List<JsonObject> Items, HashSet<string> Seen) DoubleBookings(Settings settings, List<JsonObject> events, JsonObject raised,
        Action<string> log, DateTime at)
    {
        var (items, _, seen) = DoubleBookingPlanner.Run(settings, null, events, raised, log, at);
        return (items, seen);
    }

    /// <summary>Each pair of overlapping meetings (or a meeting and a fixed block) from now on, as DoubleBookings finds
    /// them: in start order, and not on days off.</summary>
    public static List<Clash> DoubleBooked(Settings settings, List<JsonObject> events, DateTime at)
    {
        var held = Commitments(settings, events).Where(h => h.Start > at).OrderBy(h => h.Start).ToList();
        var view = Leave.View(settings, events);
        string[] meetings = ["accepted", "tentative", "your meeting", "protected"];
        string[] blocks = ["fixed block", "travel mid-day"];
        var output = new List<Clash>();
        for (var i = 0; i < held.Count; i++)
        {
            for (var j = i + 1; j < held.Count && held[j].Start < held[i].End; j++)
            {
                var (a, b) = (held[i], held[j]);
                if (!(meetings.Contains(a.Kind) || meetings.Contains(b.Kind)) || !(meetings.Concat(blocks).Contains(a.Kind) && meetings.Concat(blocks).Contains(b.Kind)))
                    continue;
                if (view.OffAt(a.Start, a.End) != false || view.OffAt(b.Start, b.End) != false)
                    continue;
                var pair = string.CompareOrdinal(a.Id, b.Id) < 0 ? a.Id + "|" + b.Id : b.Id + "|" + a.Id;
                output.Add(new Clash(a, b, $"double:{pair}@{PyTime.Iso(b.Start, "minutes")}", b.Start > a.Start ? b.Start : a.Start));
            }
        }
        return output;
    }

    /// <summary>The queue item for a double booking; note (1.13.0) says what a double-booking rule made of it.</summary>
    internal static JsonObject DoubleBookingItem(Clash c, string? note = null)
    {
        var (a, b) = (c.A, c.B);
        var item = new JsonObject
        {
            ["folder"] = "Calendar", ["type"] = "double-booking", ["id"] = c.Key, ["key"] = c.Key,
            ["received"] = PyTime.Iso(c.When, "minutes"), ["from"] = "",
            ["subject"] = $"Double-booked: {a.Subject} ({Hm(a.Start)}–{Hm(a.End)}) and {b.Subject} ({Hm(b.Start)}–{Hm(b.End)}): {Day(c.When)}",
            ["rule"] = "double booking", ["recommendation"] = "check",
            ["check"] = $"CHECK: {a.Kind} \"{a.Subject}\" overlaps {b.Kind} \"{b.Subject}\"." + (note is null ? "" : $" {note}.")
                        + " Decide which goes, change it in Outlook, then `mail-triage keep <n>`.",
            ["clashes"] = new JsonArray(new JsonObject { ["id"] = a.Id, ["subject"] = a.Subject, ["kind"] = a.Kind },
                new JsonObject { ["id"] = b.Id, ["subject"] = b.Subject, ["kind"] = b.Kind }),
        };
        return item;
    }

    /// <summary>Meetings others organise that fall in your leave and that you haven't declined, each with its note.</summary>
    public static List<JsonObject> LeaveSweep(Settings settings, ICalendar calendar, DateOnly start, long days)
    {
        var events = calendar.Events(start, days);
        var view = Leave.View(settings, events);
        var (away, bankOnly) = (view.AnyLeave, view.BankOnly);
        var found = events.Where(e => !e.Truthy("isOrganizer") && !e.Truthy("isCancelled") && !e.Truthy("isAllDay")
                                      && view.OffAt(Times(e).Start, Times(e).End) != false
                                      && e.Get("responseStatus").Str("response") != "declined").ToList();
        foreach (var e in found)
            e["note"] = OffNote(settings, DateOnly.FromDateTime(Times(e).Start), away, bankOnly);
        return found;
    }

    /// <summary>One decline `leave --decline` makes: the event (an occurrence from calendarView, or a one-off meeting; never
    /// a series), its time, the note, and whether the organiser gets a response (only where they asked for one).</summary>
    internal sealed record LeaveDecline(JsonObject Event, DateTime Start, DateTime End, string Note, bool Respond);

    /// <summary>The declines `leave --decline` makes, worked out once for both the declines and their preview (1.29.0), so
    /// the preview shows exactly what --yes would do. A given note (--note) replaces each meeting's own.</summary>
    internal static List<LeaveDecline> PlanLeaveDeclines(Settings settings, ICalendar calendar, DateOnly start, long days, string? note) =>
        LeaveSweep(settings, calendar, start, days).Select(e =>
        {
            var (from, to) = Times(e);
            var respond = !e.Has("responseRequested") || Py.Truthy(e.Get("responseRequested"));
            return new LeaveDecline(e, from, to, note is { Length: > 0 } given ? given : e.Req("note"), respond);
        }).ToList();
}
