using System.Text.Json.Nodes;

namespace MailTriage;

/// <summary>One calendar read for a whole run (1.43.0). The passes of a run (invites, then the 1:1s, then the catch-ups,
/// and a decline's planning) each read the calendar over their own window: three or more reads of 2-3 pages each, most
/// of a quiet run's time. Here the first read inside the run's span reads the whole span, and every read inside it is
/// answered from that, as Graph's calendarView would answer it (the events overlapping the window, in start order, each
/// a copy, so one pass can't change what another sees).
/// <para>A write through this calendar (an answer, a move, a cancellation, a removal) drops what was read, so the next
/// pass reads again and sees it, as it always has. A pass carries on with what it read itself, as before. A read outside
/// the span (a 1:1's history before Monday, a decline planned further out), and every other read (an event, free/busy,
/// what's on at one time), goes to the calendar as it is.</para></summary>
public sealed class RunCalendar : ICalendar
{
    private readonly ICalendar inner;
    private List<JsonObject>? span;

    /// <param name="first">The span's first day.</param>
    /// <param name="last">The day after its last (exclusive), as calendarView's end.</param>
    public RunCalendar(ICalendar inner, DateOnly first, DateOnly last)
    {
        this.inner = inner;
        First = first;
        Last = last;
    }

    public DateOnly First { get; }
    public DateOnly Last { get; }

    /// <summary>Reads of the whole span so far (for tests and the log): 1 for a run that wrote nothing.</summary>
    public int SpanReads { get; private set; }

    /// <summary>The span a run reads: from this week's Monday to the end of the widest window a pass will ask for (the
    /// invites' days ahead from today; the 1:1s' and catch-ups' windows, Monday to a fortnight past their days ahead).</summary>
    public static (DateOnly First, DateOnly Last) Span(Settings settings, DateTime at)
    {
        var today = DateOnly.FromDateTime(at);
        var first = OneToOnePlanner.Monday(today);
        var last = today.AddDays((int)settings.Invites!.Days(at));
        if (settings.OneToOnes is not null && OneToOnePlanner.Window(at, OneToOnePlanner.OneToOneAhead(settings, at)).Last is var o && o > last)
            last = o;
        if (settings.CatchUps is not null && OneToOnePlanner.Window(at, OneToOnePlanner.CatchUpAhead(settings, at)).Last is var c && c > last)
            last = c;
        return (first, last);
    }

    public List<JsonObject> Events(DateOnly start, long days)
    {
        var end = start.AddDays((int)days);
        if (start < First || end > Last || days <= 0)
            return inner.Events(start, days);
        if (span is null)
        {
            span = inner.Events(First, Last.DayNumber - First.DayNumber);
            SpanReads++;
        }
        var zone = inner.Zone();
        // calendarView's startDateTime and endDateTime without an offset are UTC, whatever the Prefer header says.
        var from = new DateTimeOffset(start.ToDateTime(TimeOnly.MinValue), TimeSpan.Zero);
        var to = new DateTimeOffset(end.ToDateTime(TimeOnly.MinValue), TimeSpan.Zero);
        return span.Where(e => Overlaps(e, zone, from, to)).Select(e => (JsonObject)e.DeepClone()).ToList();
    }

    /// <summary>Whether calendarView over [from, to) would return the event: it starts before the window ends and ends
    /// after it starts (an event of no length, at or after its start). An event whose times can't be read is kept: the
    /// passes judge it as they would have.</summary>
    internal static bool Overlaps(JsonObject e, TimeZoneInfo zone, DateTimeOffset from, DateTimeOffset to)
    {
        DateTimeOffset start, end;
        try
        {
            start = Proposals.Aware(e.Get("start"), zone);
            end = Proposals.Aware(e.Get("end"), zone);
        }
        catch (Exception error) when (error is InvalidOperationException or FormatException or ArgumentException or KeyNotFoundException)
        {
            return true;
        }
        return start < to && (end > from || (end == start && start >= from));
    }

    private void Wrote() => span = null;

    public void Respond(string eventId, string action, string note = "", bool send = true)
    {
        Wrote();
        inner.Respond(eventId, action, note, send);
    }

    public void Move(string eventId, DateTime start, DateTime end, string note = "")
    {
        Wrote();
        inner.Move(eventId, start, end, note);
    }

    public void Cancel(string eventId, string comment = "")
    {
        Wrote();
        inner.Cancel(eventId, comment);
    }

    public void Remove(string eventId)
    {
        Wrote();
        inner.Remove(eventId);
    }

    public List<(DateTime Start, DateTime End, string? Status)>? Schedule(string address, DateTime start, DateTime end) =>
        inner.Schedule(address, start, end);

    public List<ScheduleItem>? ScheduleItems(string address, DateTime start, DateTime end) => inner.ScheduleItems(address, start, end);

    public Dictionary<string, List<ScheduleItem>?> ScheduleItemsFor(IReadOnlyList<string> addresses, DateTime start, DateTime end) =>
        inner.ScheduleItemsFor(addresses, start, end);

    public JsonObject Event(string eventId) => inner.Event(eventId);

    public List<JsonObject> Between(DateTimeOffset start, DateTimeOffset end) => inner.Between(start, end);

    public TimeZoneInfo Zone() => inner.Zone();
}
