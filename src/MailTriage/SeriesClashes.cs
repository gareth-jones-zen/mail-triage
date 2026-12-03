using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>The clash check for a series' dates (1.38.0: `series-change`, `send-invite --repeat`): for each date, your own
/// calendar (busy, out of office or tentative, not declined, as `move` warns), your leave and bank holidays ([leave]) and
/// each person's free/busy and leave (getSchedule, as the catch-ups read them). Read once over the whole span; the series
/// being changed is left out, in your calendar and in theirs (its own dates and times). Clashes warn; they never
/// refuse.</summary>
public sealed class SeriesClashes
{
    private readonly Settings settings;
    private readonly List<JsonObject> mine;
    private readonly DaysOffView leave;
    private readonly CatchUpRules.Diaries diaries;
    private readonly IReadOnlyList<(string Address, string Name)> people;
    private readonly HashSet<(DateTime, DateTime)> own;
    private readonly DateOnly first;
    private readonly DateOnly last;
    private readonly Dictionary<string, Dictionary<DateOnly, string>?> theirLeave = new(StringComparer.Ordinal);

    /// <param name="ownSlots">The changed series' own occurrences: someone's busy at exactly one of those is that series.</param>
    public SeriesClashes(Settings settings, Calendar calendar, IReadOnlyList<(string Address, string Name)> people, DateOnly first, DateOnly last,
        string? seriesId, IEnumerable<(DateTime Start, DateTime End)> ownSlots)
    {
        this.settings = settings;
        this.people = people;
        this.first = first;
        this.last = last.AddDays(1);
        var events = calendar.Events(first, this.last.DayNumber - first.DayNumber);
        leave = Leave.View(settings, events);
        mine = events.Where(e => seriesId is null || (e.Str("seriesMasterId") != seriesId && e.Str("id") != seriesId))
            .Where(e => !leave.EntryIds.Contains(e.StrOr("id"))).ToList();
        diaries = new CatchUpRules.Diaries(calendar, first, this.last);
        own = ownSlots.ToHashSet();
    }

    private static string Span(DateTime s, DateTime e) => $"{InviteTriage.Hm(s)}-{InviteTriage.Hm(e)}";

    /// <summary>What a date at this time clashes with, in words; empty when it's clear.</summary>
    public List<string> At(DateTime start, DateTime end)
    {
        var found = new List<string>();
        var day = DateOnly.FromDateTime(start);
        switch (leave.OffAt(start, end))
        {
            case true:
                found.Add(leave.BankOnly.Contains(day) ? "a bank holiday" : "you're on leave");
                break;
            case null:
                found.Add("your half day (which half isn't known)");
                break;
        }
        foreach (var c in Proposals.Clashes(mine, "", start, end, allDay: true))
        {
            var (cs, ce) = InviteTriage.Times(c);
            found.Add($"\"{c.StrOr("subject")}\" ({(c.Truthy("isOrganizer") ? "yours" : CalendarWrites.Current(c))}, "
                      + (c.Truthy("isAllDay") ? "all day" : Span(cs, ce)) + ")");
        }
        foreach (var (address, name) in people)
        {
            var who = name.Length > 0 ? name.Split(' ')[0] : address;
            if (!theirLeave.TryGetValue(address, out var away))
                theirLeave[address] = away = CatchUpRules.TheirLeave(settings, diaries, address, first, last, Leave.Midday(settings));
            if (away is null)
            {
                found.Add($"{who}: free/busy can't be read");
                continue;
            }
            if (away.TryGetValue(day, out var half))
            {
                found.Add(half == OneToOnePlanner.Full ? $"{who}: leave" : $"{who}: half day ({half})");
                continue;
            }
            var busy = diaries.Of(address)?.Where(i => i.Start < end && i.End > start && i.Status is "busy" or "oof" or "tentative" && !own.Contains((i.Start, i.End)))
                .ToList() ?? [];
            if (busy.Count > 0)
                found.Add($"{who}: {(busy.Any(i => i.Status == "oof") ? "out of office" : busy.All(i => i.Status == "tentative") ? "tentative" : "busy")} "
                          + (busy[0].Subject is { Length: > 0 } s ? $"(\"{s}\", {Span(busy[0].Start, busy[0].End)})" : $"({Span(busy[0].Start, busy[0].End)}, free/busy)"));
        }
        return found;
    }
}
