using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>New times proposed for your meetings, and invitation emails already answered (invites.py).</summary>
public static class Proposals
{
    public static readonly string[] HoldsTime = ["busy", "oof", "tentative"];
    public static readonly string[] Answered = ["accepted", "tentativelyAccepted", "declined"];
    private static readonly string[] MailAndCalendar = ["Mail.ReadWrite", .. Calendar.Scopes];

    /// <summary>A Graph dateTimeTimeZone as an aware time: UTC if it says so, otherwise local. (Any other zone is read
    /// as local: a Python quirk, kept for parity.)</summary>
    public static DateTimeOffset Aware(JsonNode? value, TimeZoneInfo zone)
    {
        var text = value.Req("dateTime");
        var t = PyTime.FromIso(text[..Math.Min(19, text.Length)]);
        var tz = value.Has("timeZone") && value.Get("timeZone") is not null ? Py.Str(value.Get("timeZone")) : "UTC";
        return tz.ToUpperInvariant() is "UTC" or "Z" ? new DateTimeOffset(t, TimeSpan.Zero) : PyTime.At(zone, t);
    }

    /// <summary>What in your calendar would clash with a meeting at a new time: anything that holds time (busy, out of
    /// office, tentative) and you haven't declined, other than the meeting itself. All-day entries count only when asked
    /// (`move`'s preview, 1.28.0, shows leave; a proposal never has).</summary>
    internal static List<JsonObject> Clashes(IEnumerable<JsonObject> events, string meetingId, DateTime start, DateTime end, bool allDay = false) =>
        events.Where(x => x.Str("id") != meetingId && (allDay || !x.Truthy("isAllDay")) && !x.Truthy("isCancelled")
            && x.Str("showAs") is { } showAs && HoldsTime.Contains(showAs) && x.Get("responseStatus").Str("response") != "declined"
            && InviteTriage.Times(x).Start < end && InviteTriage.Times(x).End > start).ToList();

    /// <summary>(accept?, why, the move) for someone's proposed new time for one of your meetings. Accepted only when
    /// it's your meeting, the proposer is the only other person in it, the new time is in the future and in working
    /// hours, and you're free then.</summary>
    public static (bool Ok, string Why, (string Id, DateTime Start, DateTime End)? Plan) Judge(Settings settings, ICalendar calendar,
        JsonObject message, JsonObject full, DateTime now)
    {
        var zone = calendar.Zone();
        DateTime Local(DateTimeOffset t) => PyTime.Local(t, zone);
        var who = message.Get("from").Get("emailAddress");
        var proposer = who.Str("name") is { Length: > 0 } n ? n : who.Str("address") is { Length: > 0 } a ? a : "someone";
        var address = (who.Str("address") ?? "").ToLowerInvariant();
        var proposed = full.Get("proposedNewTime");
        var newTime = (Aware(proposed.Get("start"), zone), Aware(proposed.Get("end"), zone));
        var old = (Aware(full.Get("startDateTime"), zone), Aware(full.Get("endDateTime"), zone));
        var when = $"{InviteTriage.Day(Local(newTime.Item1))}–{InviteTriage.Hm(Local(newTime.Item2))}";
        var asked = $"{proposer} proposes {when} instead of {InviteTriage.Day(Local(old.Item1))}";
        var e = full.Get("event") as JsonObject ?? [];
        if (!e.Truthy("id") || e.Truthy("isCancelled"))
            return (false, $"{asked}, but the meeting is gone or cancelled", null);
        if (!e.Truthy("isOrganizer"))
            return (false, $"{asked}: not your meeting to move", null);
        var eventId = Py.Str(e.Get("id"));
        var meeting = calendar.Between(old.Item1, old.Item2).FirstOrDefault(x =>
            (x.Str("id") == eventId || (x.Has("seriesMasterId") && x.Get("seriesMasterId") is not null && Py.Str(x.Get("seriesMasterId")) == eventId))
            && InviteTriage.Times(x).Start == Local(old.Item1));
        if (meeting is null)
            return (false, $"{asked}, but the meeting isn't at that time any more", null);
        var start = Local(newTime.Item1);
        var end = Local(newTime.Item2);
        if (start <= now)
            return (false, $"{asked}, which has passed", null);
        var others = InviteTriage.People(meeting).Where(x => InviteTriage.Address(x) is var ad && ad != settings.Email && ad != address).ToList();
        if (others.Count > 0)
            return (false, $"{asked}: {others.Count} other attendee(s) would move too", null);
        var hours = settings.Invites!.WorkingHours;
        var first = hours.Start != "24:00" ? PyTime.TimeFromIso(hours.Start) : PyTime.TimeMax;
        var last = hours.End != "24:00" ? PyTime.TimeFromIso(hours.End) : PyTime.TimeMax;
        if (start.TimeOfDay < first || (end.TimeOfDay > last && end.Date == start.Date) || end.Date != start.Date)
            return (false, $"{asked}: outside working hours", null);
        var meetingId = meeting.Req("id");
        var clashes = Clashes(calendar.Between(newTime.Item1, newTime.Item2), meetingId, start, end);
        if (clashes.Count > 0)
            return (false, $"{asked}: clashes with {string.Join(", ", clashes.Select(x => x.StrOr("subject") is { Length: > 0 } s ? s : "(no subject)"))}", null);
        return (true, $"{asked}, and you're free", (meetingId, start, end));
    }

    private static string FromAddress(JsonObject m)
    {
        var from = m.Get("from");
        if (from is not JsonObject f)
            return "";
        return f.Has("emailAddress") ? f.Get("emailAddress").Fmt("address") : "";
    }

    /// <summary>Someone declined (or tentatively accepted) one of your meetings and proposed a new time. With
    /// accept_proposals, one you're free for is accepted: that occurrence moves and the proposal is deleted. The rest
    /// are queued as emails, each once, saying why. (queue items, acted, keys seen).
    /// <para>1.31.0: the proposer's note (the proposal's body, boilerplate gone) goes with each one accepted, for `deleted`
    /// and any [[note_rule]] (notes).</para></summary>
    /// <para>1.42.0: with <paramref name="declines"/>, a "Declined" response to one of your 1:1s or catch-ups (when_declined)
    /// is that handler's, from the same read; and a queued "no rule matched" response is looked at once more for it.</para>
    public static (List<JsonObject> Items, List<JsonObject> Acted, HashSet<string> Seen) Run(Settings settings, Mailbox mailbox, ICalendar calendar,
        JsonObject raised, Action<string> log, bool dryRun = false, DateTime? now = null, NoteTaker? notes = null, Declines? declines = null)
    {
        var at = now ?? Clock.Now;
        var items = new List<JsonObject>();
        var acted = new List<JsonObject>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var gate = dryRun ? null : Gate.Current;   // 1.45.0: right-hand's pause before each accepted proposal
        foreach (var name in settings.Invites!.ProposalsFolders)
        {
            // 1.43.0: from the folder's `since` when it's a triage folder too (the folder pass never reads before it, and nor
            // does this now), and read whole before any of it is acted on.
            var query = SweepQuery(Since(settings, name));
            foreach (var m in mailbox.InFolder(name, id => mailbox.Graph.Pages($"/me/mailFolders/{id}/messages?{query}", Mailbox.Scopes).ToList()))
            {
                if (m.Str("@odata.type") != "#microsoft.graph.eventMessageResponse")
                    continue;
                var k = m.Str("internetMessageId") is { Length: > 0 } key ? key : m.Req("id");
                var requeued = raised.ContainsKey(k);
                if (requeued && declines?.Requeue.Contains(k) != true)
                {
                    seen.Add(k);
                    continue;
                }
                if (!requeued && raised.ContainsKey(ReadBefore + k))
                    continue;   // 1.43.0: read before, and neither a proposal nor a decline: nothing here will ever act on it
                // No $select: Graph reads it against the base message type and refuses proposedNewTime with a
                // 400 (13 Nov 2026, which failed every run for an hour). The whole message carries it.
                (bool Ok, string Why, (string Id, DateTime Start, DateTime End)? Plan) judged;
                JsonObject? full = null;
                try
                {
                    full = declines?.Read(m.Req("id")) ?? ReadResponse(mailbox.Graph, m.Req("id"));
                    if (!full.Truthy("proposedNewTime"))
                    {
                        // 1.42.0: a decline of your 1:1 or catch-up; otherwise an ordinary reply, nothing to decide
                        if (declines?.Take(m, full, k, requeued, items, acted, seen) != true && requeued)
                            seen.Add(k);
                        if (!requeued && !dryRun && Settled(full))
                            raised[ReadBefore + k] = PyTime.Iso(Clock.Now, "seconds");
                        continue;
                    }
                    if (requeued)
                    {
                        seen.Add(k);   // a proposal queued earlier as "no rule matched": left as it is
                        continue;
                    }
                    judged = Judge(settings, calendar, m, full, at);
                }
                catch (M365Graph.GraphRequestException error) when ((int)error.Status is 400 or 404)
                {
                    if (requeued)
                    {
                        seen.Add(k);
                        continue;
                    }
                    judged = (false, $"couldn't read the proposal (Graph said {(int)error.Status}); decide in Outlook", null);
                }
                var (ok, why, plan) = judged;
                string? raise = null;
                if (ok && settings.Invites.AcceptProposals && gate is not null)
                {
                    // 1.45.0: paused, it waits; after a pause, a proposal that arrived during it (or that it held) is queued
                    if (gate.Paused(Gate.Move, k))
                        continue;
                    raise = gate.RaiseInstead(Gate.Move, k, m.Str("receivedDateTime"));
                }
                if (ok && settings.Invites.AcceptProposals && raise is null)
                {
                    string? unknown = null;
                    if (!dryRun)
                    {
                        unknown = Unconfirmed.Try(() => calendar.Move(plan!.Value.Id, plan.Value.Start, plan.Value.End));
                        // 1.40.0: moved by rule, not by you (someone else's proposed time)
                        MoveLedger.Update(settings, l => l.Automatic(plan!.Value.Id, plan.Value.Start, Clock.Now), log);
                        if (unknown is null)
                            mailbox.Delete(m.Req("id"));
                        else
                            raised[k] = PyTime.Iso(Clock.Now, "seconds");   // the move may have gone: never judged or made again
                    }
                    var entry = new JsonObject
                    {
                        ["received"] = m.Get("receivedDateTime").Copy(), ["from"] = FromAddress(m), ["subject"] = m.GetCopy("subject", ""), ["why"] = why,
                    };
                    if (unknown is not null)
                        Unconfirmed.Mark(entry, unknown, "Accepted: new time proposed, and free");
                    else if (!dryRun)
                        entry["key"] = k;   // 1.32.0: deleted, so `restore` can find it in Deleted Items
                    Activity.Mark(entry, "move", plan!.Value.Id);   // your meeting, to the time proposed (attendees told)
                    if (notes is not null)
                    {
                        var proposer = m.Get("from").Get("emailAddress") is var who && who.StrOr("name") is { Length: > 0 } pn ? pn : who.StrOr("address");
                        var meeting = full.Get("event").StrOr("subject") is { Length: > 0 } es ? es : Notes.MeetingSubject(m.StrOr("subject"));
                        var did = $"Accepted {proposer}'s new time for '{meeting}', {InviteTriage.Day(plan!.Value.Start)}–{InviteTriage.Hm(plan.Value.End)}"
                                  + (unknown is not null ? " (Microsoft didn't confirm the move: check the calendar)." : ".");
                        // The proposal's body is the proposer's comment, read already: no second read.
                        notes.Annotate(entry, notes.Take(new NoteTaker.Email(m, name, NoteTaker.Kind.Reply, did, meeting, ("", settings.Email ?? ""),
                            Body: full.Get("body") ?? new JsonObject())));
                    }
                    acted.Add(entry);
                    log(unknown is not null ? $"new time may have gone, not resent; the proposal is left in its folder  [{why}] {Py.Str(m.Get("subject"))}: {unknown}"
                        : $"{(dryRun ? "would accept" : "new time accepted")}  [{why}] {Py.Str(m.Get("subject"))}");
                    continue;
                }
                seen.Add(k);
                var item = new JsonObject
                {
                    ["folder"] = name, ["id"] = m.Req("id"), ["key"] = k, ["received"] = m.Get("receivedDateTime").Copy(), ["from"] = FromAddress(m),
                    ["subject"] = m.GetCopy("subject", ""), ["preview"] = "", ["rule"] = "New time proposed",
                    ["check"] = (raise is null ? "" : $"RAISED, not accepted on its own: {raise}. ") + $"{(ok ? "ACCEPT" : "DECIDE")}: {why}",
                    ["webLink"] = m.Get("webLink").Copy(),
                };
                if (plan is { } p)
                    item["move"] = new JsonObject { ["id"] = p.Id, ["start"] = PyTime.Iso(p.Start, "minutes"), ["end"] = PyTime.Iso(p.End, "minutes") };
                items.Add(item);
                raised[k] = PyTime.Iso(Clock.Now, "seconds");
                log($"{(dryRun ? "would queue" : "queued")}  [new time proposed] {why}");
            }
        }
        return (items, acted, seen);
    }

    /// <summary>Recorded in the raised state (1.43.0) for a meeting response the sweep has read whole and found to be neither
    /// a proposal nor a decline (an acceptance, a tentative without a new time): that never changes, so it isn't read again.
    /// A decline is always read again, as its meeting, the calendar or when_declined can change what's done with it.</summary>
    public const string ReadBefore = "response-read:";

    /// <summary>Whether a response read whole is settled for good (1.43.0): no new time proposed, and not a decline.</summary>
    internal static bool Settled(JsonObject full) =>
        !full.Truthy("proposedNewTime") && full.Str("responseType") != "declined" && full.Str("meetingMessageType") != "meetingDeclined";

    /// <summary>The `since` of a proposals folder that's also a triage folder ([[folder]], any case); null for none.</summary>
    internal static string? Since(Settings settings, string folder) =>
        settings.Folders.FirstOrDefault(f => string.Equals(f.Name, folder, StringComparison.OrdinalIgnoreCase))?.Since;

    /// <summary>The sweep's listing: every message in the folder, or (1.43.0) those received from its `since`.</summary>
    internal static string SweepQuery(string? since)
    {
        const string query = "$top=50&$select=id,internetMessageId,subject,from,receivedDateTime,webLink";
        return since is null ? query : Url.Encode([("$filter", $"receivedDateTime ge {since}T00:00:00Z")]) + "&" + query;
    }

    /// <summary>A meeting response read whole (proposedNewTime and responseType can't be $select-ed: Graph refused the
    /// first with a 400 on 13 Nov 2026), with its meeting: the sweep's read, shared with the decline handler (1.42.0).</summary>
    internal static JsonObject ReadResponse(IGraph graph, string id) =>
        graph.Request($"/me/messages/{id}?$expand=microsoft.graph.eventMessage/event($select=id,isOrganizer,isCancelled,subject)", scopes: MailAndCalendar);

    /// <summary>What's read of a meeting for the note in its email (1.31.0): its subject, organiser and series.</summary>
    private const string NoteFields = "subject,organizer,seriesMasterId";

    /// <summary>Invitation emails in a folder whose meeting is answered, cancelled or gone (a decline removes it).
    /// Outlook deletes the invitation when you respond there; a response through Graph leaves it behind.
    ///
    /// Cancellation notices too (1.2.0): Graph types them eventMessage with meetingMessageType "meetingCancelled", not
    /// eventMessageRequest, so until then they sat in the folder for good. Each is found once its meeting is gone or
    /// cancelled; a cancelled meeting still on your calendar (Outlook's "Canceled:" entry, left until you remove it)
    /// carries its id as "remove", for the caller to take off the calendar before deleting the email.
    /// <para>With deletePast (1.41.0, [invites] delete_past), an unanswered one whose meeting has ended too: invite triage
    /// only looks ahead, so it would otherwise never be answered, raised or tidied (3 Dec 2026: an organiser's change to an
    /// old series sent updates to three of its past weeks and its ended master, which stayed in the folder). Its answer
    /// is <see cref="PastAnswer"/> and "ended" says when (see <see cref="Ended"/>). A meeting with any date still to come,
    /// or whose end can't be told, is left.</para></summary>
    public static List<JsonObject> AnsweredRequests(IGraph graph, string folderId, bool deletePast = false)
    {
        var output = new List<JsonObject>();
        const string query = "$top=50&$select=id,internetMessageId,subject,from,receivedDateTime";   // the key: 1.32.0
        foreach (var m in graph.Pages($"/me/mailFolders/{folderId}/messages?{query}", Mailbox.Scopes))
        {
            if (m.Str("@odata.type") == "#microsoft.graph.eventMessage")
            {
                if (Cancellation(graph, m) is { } c)
                    output.Add(c);
                continue;
            }
            if (m.Str("@odata.type") != "#microsoft.graph.eventMessageRequest")
                continue;
            var full = WithEvent(graph, m.Req("id"), "?$select=id&$expand=microsoft.graph.eventMessage/event($select=id,responseStatus,isCancelled,"
                                                     + "type,start,end,recurrence," + NoteFields + ")", Utc);
            if (full is null)
                continue;   // the email itself has gone (answered or deleted in Outlook since it was listed)
            var e = full.Get("event") as JsonObject ?? [];
            var response = e.Get("responseStatus").Str("response");
            if (!e.Truthy("id") || e.Truthy("isCancelled") || (response is not null && Answered.Contains(response)))
            {
                m["answer"] = !e.Truthy("id") ? "gone" : e.Truthy("isCancelled") ? "cancelled" : response;
                m["event"] = e.DeepClone();   // for its note (1.31.0)
                output.Add(m);
            }
            else if (deletePast && Ended(graph, e) is { } ended)
            {
                m["answer"] = PastAnswer;
                m["ended"] = ended;
                m["event"] = e.DeepClone();
                output.Add(m);
            }
        }
        return output;
    }

    /// <summary>The answer given to an invitation whose meeting has ended (1.41.0).</summary>
    public const string PastAnswer = "past: nothing to answer";

    /// <summary>Times read in UTC, so an event's end compares with now whatever the calendar's zone.</summary>
    private static readonly Dictionary<string, string> Utc = new() { ["Prefer"] = "outlook.timezone=\"UTC\"" };

    /// <summary>When an invitation's meeting ended, in words ("ended Wed 11 Nov 2026", "series ended Thu 05 Nov 2026"),
    /// or null if any of it is still to come or that can't be told (1.41.0). A one-off, occurrence or exception: its end
    /// is before now. A series master: its range ended before today, or (a range with an end) no instance of it, not
    /// cancelled, ends after now. A series with no end always has dates to come. A read that fails leaves it (null): an
    /// error never deletes anything.</summary>
    internal static string? Ended(IGraph graph, JsonObject e)
    {
        var now = Clock.Provider.GetUtcNow().UtcDateTime;
        if (e.Str("type") != "seriesMaster")
            return UtcTime(e.Get("end")) is { } end && end < now
                ? "ended " + PyTime.Strftime(TimeZoneInfo.ConvertTimeFromUtc(end, Clock.Provider.LocalTimeZone), "%a %d %b %Y")
                : null;
        var range = e.Get("recurrence").Get("range");
        if (range is not JsonObject)
            return null;
        DateTime until;
        switch (range.Str("type"))
        {
            case "endDate" when range.Str("endDate") is { Length: >= 10 } text && DateOnly.TryParse(text[..10], out var last):
                if (last < DateOnly.FromDateTime(Clock.Now))
                    return $"series ended {PyTime.Strftime(last, "%a %d %b %Y")}";
                until = last.AddDays(2).ToDateTime(TimeOnly.MinValue);
                break;
            case "numbered" when range.Get("numberOfOccurrences") is { } count && UtcTime(e.Get("start")) is { } first
                                 && StepDays(e.Get("recurrence").Get("pattern")) is { } step:
                // Generous: N steps of the pattern after the first is past the last occurrence however the days fall.
                var interval = e.Get("recurrence").Get("pattern").Get("interval") is { } iv ? Math.Max(1, Py.Int(iv)) : 1;
                until = first.AddDays(Math.Min(Math.Max(1, Py.Int(count)) * step * interval, 36600) + 2);
                break;
            default:
                return null;   // no end (or a range this doesn't know): it has dates to come
        }
        if (until <= now)
            until = now.AddDays(1);
        try
        {
            var query = Url.Encode([("startDateTime", PyTime.Iso(now, "seconds") + "Z"), ("endDateTime", PyTime.Iso(until, "seconds") + "Z"),
                ("$select", "id,start,end,isCancelled"), ("$top", "100")]);
            var toCome = graph.Pages($"/me/events/{e.Req("id")}/instances?{query}", Calendar.Scopes, Utc)
                .Any(i => !i.Truthy("isCancelled") && (UtcTime(i.Get("end")) is not { } end || end > now));
            return toCome ? null : "every date of the series is past";
        }
        catch (M365Graph.GraphRequestException)
        {
            return null;
        }
    }

    /// <summary>The longest a step of a recurrence pattern can be, in days; null for a pattern this doesn't know.</summary>
    private static long? StepDays(JsonNode? pattern) => pattern.Str("type") switch
    {
        "daily" => 1,
        "weekly" => 7,
        "absoluteMonthly" or "relativeMonthly" => 31,
        "absoluteYearly" or "relativeYearly" => 366,
        _ => null,
    };

    /// <summary>A Graph dateTimeTimeZone in UTC: as given when it says UTC (as asked for), else converted from a zone
    /// Windows knows; null when it can't be read.</summary>
    internal static DateTime? UtcTime(JsonNode? value)
    {
        if (value.Str("dateTime") is not { Length: >= 19 } text || !DateTime.TryParse(text[..19], System.Globalization.CultureInfo.InvariantCulture,
                System.Globalization.DateTimeStyles.None, out var t))
            return null;
        var tz = value.Str("timeZone") ?? "UTC";
        if (tz.ToUpperInvariant() is "UTC" or "Z" or "ETC/UTC" or "COORDINATED UNIVERSAL TIME")
            return DateTime.SpecifyKind(t, DateTimeKind.Utc);
        try
        {
            return TimeZoneInfo.ConvertTimeToUtc(DateTime.SpecifyKind(t, DateTimeKind.Unspecified), TimeZoneInfo.FindSystemTimeZoneById(tz));
        }
        catch (Exception error) when (error is TimeZoneNotFoundException or InvalidTimeZoneException or ArgumentException)
        {
            return null;
        }
    }

    /// <summary>A cancellation notice whose meeting is gone, or cancelled and still on your calendar (then "remove" is
    /// its id); null for any other eventMessage, or one whose meeting isn't marked cancelled. Never removes a meeting
    /// you organise. The message is read whole: meetingMessageType can't be $select-ed on the messages collection.</summary>
    private static JsonObject? Cancellation(IGraph graph, JsonObject m)
    {
        var full = WithEvent(graph, m.Req("id"), "?$expand=microsoft.graph.eventMessage/event($select=id,isCancelled,isOrganizer," + NoteFields + ")");
        if (full is null || full.Str("meetingMessageType") != "meetingCancelled")
            return null;
        var e = full.Get("event") as JsonObject ?? [];
        if (!e.Truthy("id"))
            m["answer"] = "cancelled, already off the calendar";
        else if (e.Truthy("isCancelled") && !e.Truthy("isOrganizer"))
        {
            m["answer"] = "cancelled, removed from the calendar";
            m["remove"] = Py.Str(e.Get("id"));
        }
        else
            return null;
        m["event"] = e.DeepClone();   // for its note (1.31.0): the meeting, and the body already read whole
        if (full.Get("body") is { } body)
            m["body"] = body.DeepClone();
        return m;
    }

    /// <summary>Whether a meeting reply proposes a new time. Read whole: proposedNewTime can't be $select-ed. An email
    /// that can't be read isn't treated as one.</summary>
    public static bool IsProposal(IGraph graph, string id)
    {
        try
        {
            return graph.Request($"/me/messages/{id}", scopes: MailAndCalendar).Truthy("proposedNewTime");
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status is 400 or 404)
        {
            return false;
        }
    }

    /// <summary>A meeting email with its meeting expanded; null if the email itself has gone.
    /// <para>When the meeting has already been deleted (a cancelled meeting taken off the calendar), Graph answers the
    /// expanded read with 404 for the whole email, not an email without its event: seven cancellation notices did
    /// this on 17 Nov 2026, and the run stopped at the first. So a 404 is read again without the expansion; the email
    /// then comes back with no event, which the callers treat as a meeting that's gone (1.6.1).</para></summary>
    private static JsonObject? WithEvent(IGraph graph, string id, string expandQuery, IReadOnlyDictionary<string, string>? headers = null)
    {
        try
        {
            return graph.Request($"/me/messages/{id}{expandQuery}", scopes: MailAndCalendar, headers: headers);
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status == 404)
        {
            try
            {
                // Read whole: meetingMessageType can't be $select-ed (400), as on the collection.
                return graph.Request($"/me/messages/{id}", scopes: MailAndCalendar);
            }
            catch (M365Graph.GraphRequestException again) when ((int)again.Status == 404)
            {
                return null;
            }
        }
    }
}
