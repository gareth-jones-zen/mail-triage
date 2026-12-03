using System.Globalization;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using PyCompat;

namespace MailTriage;

/// <summary>One date of a series, as it stands: as the pattern says, moved (an exception at another time), changed (an
/// exception at its own time), or cancelled (in the pattern but no longer in the calendar, or marked cancelled).</summary>
public sealed record SeriesDate(DateOnly Date, DateTime Start, DateTime End, string State, string? Id, DateTime? MovedTo = null, DateTime? MovedToEnd = null)
{
    public bool Cancelled => State == "cancelled";
    public bool Moved => State == "moved";
}

/// <summary>A recurring series, read for `series`, `series-end` and `series-change` (1.38.0): its master event, pattern,
/// times, people, rooms, Teams, and whether you organise it.</summary>
public sealed class SeriesView
{
    public required JsonObject Master { get; init; }
    public required string Id { get; init; }
    public required Recurrence Recurrence { get; init; }

    /// <summary>The first occurrence's start and end, local (the master's own times).</summary>
    public required DateTime FirstStart { get; init; }
    public required DateTime FirstEnd { get; init; }

    public string Subject => Master.StrOr("subject");
    public bool Mine => Master.Truthy("isOrganizer");
    public TimeSpan StartTime => FirstStart.TimeOfDay;
    public TimeSpan Length => FirstEnd - FirstStart;
    public TimeSpan EndTime => StartTime + Length;
    public (string Name, string Address) Organiser => InviteTriage.Organiser(Master);

    /// <summary>The people on it (not rooms), you left out.</summary>
    public List<JsonObject> People(string? owner) =>
        InviteTriage.People(Master).Where(a => InviteTriage.Address(a) is { Length: > 0 } x && x != owner).ToList();

    public List<JsonObject> Rooms => Master.Get("attendees").Objects().Where(a => a.Str("type") == "resource").ToList();

    public bool Online => Master.Truthy("isOnlineMeeting");

    public string? JoinUrl => SendInvites.JoinUrl(Master);

    /// <summary>When an occurrence on this date starts and ends, as the pattern has it.</summary>
    public (DateTime Start, DateTime End) At(DateOnly d) => (d.ToDateTime(TimeOnly.MinValue) + StartTime, d.ToDateTime(TimeOnly.MinValue) + StartTime + Length);

    /// <summary>Whether any occurrence has started yet (the first one is before now).</summary>
    public bool HasHistory(DateTime now) => FirstStart <= now;

    /// <summary>"you organise it" or "organised by Sam Jones".</summary>
    public string Whose => Mine ? "you organise it" : $"organised by {(Organiser.Name.Length > 0 ? Organiser.Name : Organiser.Address)}";
}

/// <summary>Reading series through the calendar: the master (from its own id or an occurrence's), its dates and exceptions,
/// and the series found by subject.</summary>
public static class SeriesRead
{
    public const string MasterFields = Calendar.Fields + ",recurrence,body,location,isOnlineMeeting,onlineMeeting,onlineMeetingProvider,"
                                       + "reminderMinutesBeforeStart,isReminderOn,sensitivity,originalStartTimeZone,allowNewTimeProposals";

    /// <summary>The meeting chat's id from a Teams join link (1.38.1): the `19:meeting_...@thread.v2` after `meetup-join/`,
    /// decoded, for a post in the old chat (teams-post `post --chat`); null when the link has none.</summary>
    public static string? ChatId(string? joinUrl)
    {
        if (joinUrl is null)
            return null;
        var m = Regex.Match(joinUrl, @"/meetup-join/([^/?]+)", RegexOptions.CultureInvariant);
        if (!m.Success)
            return null;
        var id = Uri.UnescapeDataString(m.Groups[1].Value);
        return id.StartsWith("19:", StringComparison.Ordinal) && id.EndsWith("@thread.v2", StringComparison.Ordinal) ? id : null;
    }

    private static Dictionary<string, string> Prefer(Calendar calendar) => new() { ["Prefer"] = $"outlook.timezone=\"{calendar.Timezone}\"" };

    /// <summary>The series an id belongs to: the id itself when it's a series master, its master when it's an occurrence or
    /// exception. Null (with why) when it's a one-off or can't be found.</summary>
    public static (SeriesView? Series, string? Refusal) Find(IGraph graph, Calendar calendar, string id)
    {
        var reader = graph as ReadOnlyGraph ?? new ReadOnlyGraph(graph);
        JsonObject e;
        try
        {
            e = reader.Request($"/me/events/{id}?$select={MasterFields}", scopes: Calendar.Scopes, headers: Prefer(calendar));
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status is 404 or 400 or 410)
        {
            return (null, $"No event with that id in your calendar ({(int)error.Status}).");
        }
        var type = e.Str("type") ?? "singleInstance";
        if (type is "occurrence" or "exception" && e.Str("seriesMasterId") is { Length: > 0 } master)
            return Find(graph, calendar, master);
        if (type != "seriesMaster")
            return (null, $"\"{e.StrOr("subject")}\" is a one-off, not a series: `mail-triage move` moves it, `cancel` cancels it.");
        if (Recurrence.Read(e.Get("recurrence")) is not { } recurrence)
            return (null, $"\"{e.StrOr("subject")}\" says it's a series but has no pattern Graph will show: change it in Outlook.");
        var (start, end) = InviteTriage.Times(e);
        return (new SeriesView { Master = e, Id = e.Req("id"), Recurrence = recurrence, FirstStart = start, FirstEnd = end }, null);
    }

    /// <summary>The series' occurrences from `from` to `to` (exclusive) as Graph lists them: occurrences and exceptions, each
    /// with its originalStart (its place in the pattern) in local time.</summary>
    public static List<(JsonObject Event, DateTime Original)> Instances(IGraph graph, Calendar calendar, string masterId, DateTime from, DateTime to)
    {
        var query = Url.Encode([("startDateTime", PyTime.Strftime(from, "%Y-%m-%dT%H:%M:%S")), ("endDateTime", PyTime.Strftime(to, "%Y-%m-%dT%H:%M:%S")),
            ("$top", "200"), ("$select", "id,subject,start,end,type,originalStart,isCancelled,seriesMasterId")]);
        var zone = calendar.Zone();
        var reader = graph as ReadOnlyGraph ?? new ReadOnlyGraph(graph);
        var found = new List<(JsonObject, DateTime)>();
        foreach (var e in reader.Pages($"/me/events/{masterId}/instances?{query}", Calendar.Scopes, Prefer(calendar)))
        {
            var (start, _) = InviteTriage.Times(e);
            var original = e.Str("originalStart") is { Length: > 0 } o && DateTimeOffset.TryParse(o, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var at)
                ? PyTime.Local(at, zone) : start;
            found.Add((e, original));
        }
        return found;
    }

    /// <summary>Each date of the series from `from` to `to` (exclusive), as it stands: for a weekly or daily pattern every
    /// date the pattern gives, with what happened to it; for another pattern, what Graph lists (a cancelled date can't
    /// be told).</summary>
    public static List<SeriesDate> Dates(IGraph graph, Calendar calendar, SeriesView series, DateOnly from, DateOnly to)
    {
        var listed = Instances(graph, calendar, series.Id, from.ToDateTime(TimeOnly.MinValue).AddDays(-1), to.ToDateTime(TimeOnly.MinValue).AddDays(1));
        var byOriginal = new Dictionary<DateOnly, (JsonObject Event, DateTime Original)>();
        foreach (var x in listed)
            byOriginal.TryAdd(DateOnly.FromDateTime(x.Original), x);
        var dates = new List<SeriesDate>();
        IEnumerable<DateOnly> days = series.Recurrence.Pattern.Expandable
            ? series.Recurrence.Dates(to.AddDays(-1)).Where(d => d >= from)
            : byOriginal.Keys.Where(d => d >= from && d < to).Order();
        foreach (var d in days)
        {
            var (start, end) = series.At(d);
            if (!byOriginal.TryGetValue(d, out var x))
            {
                dates.Add(new SeriesDate(d, start, end, "cancelled", null));
                continue;
            }
            var (s, e) = InviteTriage.Times(x.Event);
            var id = x.Event.Str("id");
            if (x.Event.Truthy("isCancelled"))
                dates.Add(new SeriesDate(d, start, end, "cancelled", id));
            else if (x.Event.Str("type") == "exception" && (s != start || e != end))
                dates.Add(new SeriesDate(d, start, end, "moved", id, s, e));
            else if (x.Event.Str("type") == "exception")
                dates.Add(new SeriesDate(d, start, end, "changed", id));
            else
                dates.Add(new SeriesDate(d, start, end, "as planned", id));
        }
        return dates;
    }

    /// <summary>The series whose subject contains `text` (any case) with an occurrence in the next `days` days, found
    /// through the calendar view: each master once, soonest first.</summary>
    public static List<(SeriesView Series, DateTime Next)> Search(IGraph graph, Calendar calendar, string text, int days)
    {
        var seen = new Dictionary<string, DateTime>(StringComparer.Ordinal);
        foreach (var e in calendar.Events(DateOnly.FromDateTime(Clock.Now), days))
        {
            if (e.Str("seriesMasterId") is not { Length: > 0 } master || e.Truthy("isCancelled")
                || !e.StrOr("subject").Contains(text.Trim(), StringComparison.OrdinalIgnoreCase))
                continue;
            var (start, _) = InviteTriage.Times(e);
            if (start < Clock.Now)
                continue;
            if (!seen.TryGetValue(master, out var next) || start < next)
                seen[master] = start;
        }
        var found = new List<(SeriesView, DateTime)>();
        foreach (var (id, next) in seen.OrderBy(kv => kv.Value))
            if (Find(graph, calendar, id).Series is { } series)
                found.Add((series, next));
        return found;
    }

    /// <summary>The series' next occurrence after now that's still in the calendar (weekly and daily: from the pattern,
    /// skipping cancelled dates; otherwise from Graph's list).</summary>
    public static SeriesDate? Next(IGraph graph, Calendar calendar, SeriesView series, DateTime now) =>
        Dates(graph, calendar, series, DateOnly.FromDateTime(now), DateOnly.FromDateTime(now).AddDays(400))
            .FirstOrDefault(d => !d.Cancelled && (d.MovedTo ?? d.Start) > now);
}

/// <summary>A series' description without its Teams join block (1.38.0), for a new series made from it: a new Teams meeting
/// gets its own block, and the old link must never travel.</summary>
public static class TeamsBlock
{
    private static readonly Regex Rule = new("_{30,}", RegexOptions.CultureInvariant);
    private static readonly Regex JoinLink = new(@"teams\.microsoft\.com/(l/meetup-join|meet/)|aka\.ms/JoinTeamsMeeting|teams\.live\.com/meet",
        RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

    /// <summary>Whether a description still carries a Teams join link.</summary>
    public static bool HasJoinLink(string content) => JoinLink.IsMatch(content);

    /// <summary>The content with the join block taken out: the stretch from the element holding the first long rule of
    /// underscores to the end of the element holding the last, when there's a join link between them (Teams writes its
    /// block between two such rules). Null when the content still carries a join link afterwards (not recognised).</summary>
    public static string? Remove(string content, bool html)
    {
        if (!HasJoinLink(content))
            return content;
        var rules = Rule.Matches(content);
        if (rules.Count >= 2)
        {
            var first = rules[0];
            var last = rules[^1];
            var inner = content[first.Index..(last.Index + last.Length)];
            if (HasJoinLink(inner))
            {
                int start = first.Index, end = last.Index + last.Length;
                if (html)
                {
                    // Out to the outermost element that opens just before the first rule and closes just after the last.
                    var open = content.LastIndexOf("<div", first.Index, StringComparison.OrdinalIgnoreCase);
                    var openP = content.LastIndexOf("<p", first.Index, StringComparison.OrdinalIgnoreCase);
                    open = Math.Max(open, openP);
                    if (open >= 0 && content.IndexOf("</", open, first.Index - open, StringComparison.Ordinal) < 0)
                        start = open;
                    var close = content.IndexOf("</div>", end, StringComparison.OrdinalIgnoreCase);
                    var closeP = content.IndexOf("</p>", end, StringComparison.OrdinalIgnoreCase);
                    var closeAt = close < 0 ? closeP : closeP < 0 ? close : Math.Min(close, closeP);
                    if (closeAt >= 0)
                        end = content.IndexOf('>', closeAt) + 1;
                }
                var cleaned = content[..start] + content[end..];
                if (!HasJoinLink(cleaned))
                    return cleaned;
            }
        }
        return null;
    }
}
