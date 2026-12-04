using System.Text.Json.Nodes;
using PyCompat;
using static MailTriage.Tests.Make;

namespace MailTriage.Tests;

/// <summary>A calendar that records each calendarView read it's asked for, and answers from a FakeCalendar.</summary>
public sealed class RecordingCalendar(FakeCalendar inner) : ICalendar
{
    public FakeCalendar Inner { get; } = inner;
    public List<(DateOnly Start, long Days)> Reads { get; } = [];

    public List<JsonObject> Events(DateOnly start, long days)
    {
        Reads.Add((start, days));
        return Inner.Events(start, days).Select(e => (JsonObject)e.DeepClone()).ToList();
    }

    public void Respond(string eventId, string action, string note = "", bool send = true) => Inner.Respond(eventId, action, note, send);
    public void Move(string eventId, DateTime start, DateTime end, string note = "") => Inner.Move(eventId, start, end, note);
    public void Cancel(string eventId, string comment = "") => Inner.Cancel(eventId, comment);
    public void Remove(string eventId) => Inner.Remove(eventId);
    public List<(DateTime Start, DateTime End, string? Status)>? Schedule(string address, DateTime start, DateTime end) => Inner.Schedule(address, start, end);
    public List<ScheduleItem>? ScheduleItems(string address, DateTime start, DateTime end) => Inner.ScheduleItems(address, start, end);
    public Dictionary<string, List<ScheduleItem>?> ScheduleItemsFor(IReadOnlyList<string> addresses, DateTime start, DateTime end) =>
        Inner.ScheduleItemsFor(addresses, start, end);
    public JsonObject Event(string eventId) => Inner.Event(eventId);
    public List<JsonObject> Between(DateTimeOffset start, DateTimeOffset end) => Inner.Between(start, end);
    public TimeZoneInfo Zone() => Inner.Zone();
}

/// <summary>1.43.0: a run reads the calendar once for all its passes, and again only after it has written to it.</summary>
public sealed class RunCalendarTests : CatchUpBase
{
    private static readonly DateOnly Monday = new(2026, 11, 9);

    private RecordingCalendar RunWith(List<JsonObject> items)
    {
        var calendar = new RecordingCalendar(new FakeCalendar(items));
        using (Clock.Use(new FixedTime(Now)))
            Triage.Run(Config, new Mailbox(new FakeGraph([]), WriteDoor.Refusing().Mail), calendar, false, Quiet);
        return calendar;
    }

    [Fact]
    public void the_span_covers_every_pass_window()
    {
        // Thu 12 Nov: invites 30 days (to 12 Dec); the 1:1s' and catch-ups' 42 days, Monday 9 Nov to a fortnight past
        // Monday 21 Dec
        Assert.Equal((Monday, new DateOnly(2027, 1, 4)), RunCalendar.Span(Config, Now));
        Config.OneToOnes = null;
        Config.CatchUps = null;
        Assert.Equal((Monday, new DateOnly(2026, 12, 12)), RunCalendar.Span(Config, Now));
    }

    [Fact]
    public void a_run_that_writes_nothing_reads_the_calendar_once()
    {
        var calendar = RunWith(Diary());
        Assert.Equal([(Monday, 56L)], calendar.Reads);
        Assert.Empty(calendar.Inner.Moves);
        Assert.Empty(calendar.Inner.Cancels);
    }

    [Fact]
    public void a_pass_that_writes_makes_the_next_pass_read_again()
    {
        // Your day off on Tue 24 Nov: the 1:1s' pass moves or cancels what it must; the catch-ups' pass then reads again, as
        // it always did, and so sees what the 1:1s' pass did.
        var calendar = RunWith([.. Diary(), OneToOneBase.Away("a", "Annual leave", "2026-11-25", "2026-11-25")]);
        Assert.True(calendar.Inner.Moves.Count + calendar.Inner.Cancels.Count > 0);
        Assert.Equal([(Monday, 56L), (Monday, 56L)], calendar.Reads);
    }

    private static readonly DateOnly First = new(2026, 11, 9);
    private static readonly DateOnly Last = new(2027, 1, 4);

    [Fact]
    public void reads_inside_the_span_are_answered_from_one_read_as_calendarview_would()
    {
        var early = Ev("e", "Early", "2026-11-10", "09:00", "10:00");
        var late = Ev("l", "Late", "2026-12-20", "09:00", "10:00");
        var overnight = Ev("o", "Overnight", "2026-11-30", "23:00", "01:00", endDay: "2026-12-01");
        var inner = new RecordingCalendar(new FakeCalendar([early, overnight, late]));
        var calendar = new RunCalendar(inner, First, Last);
        Assert.Equal(["e", "o", "l"], calendar.Events(First, 56).Select(e => e.Req("id")));
        Assert.Equal(["o"], calendar.Events(new DateOnly(2026, 12, 1), 7).Select(e => e.Req("id")));   // it ends inside the window
        Assert.Equal(["o"], calendar.Events(new DateOnly(2026, 11, 30), 1).Select(e => e.Req("id")));
        Assert.Empty(calendar.Events(new DateOnly(2026, 11, 11), 7));
        Assert.Equal([(First, 56L)], inner.Reads);                                                    // read once
        Assert.Equal(1, calendar.SpanReads);
        // Each answer is a copy: a pass can't change what the next one sees
        calendar.Events(First, 56)[0]["subject"] = "changed";
        Assert.Equal("Early", calendar.Events(First, 56)[0].Req("subject"));
    }

    [Fact]
    public void reads_outside_the_span_go_to_the_calendar()
    {
        var inner = new RecordingCalendar(new FakeCalendar([]));
        var calendar = new RunCalendar(inner, First, Last);
        calendar.Events(First.AddDays(-28), 28);   // a 1:1's history, before Monday
        calendar.Events(First, 70);                // further out than the span
        Assert.Equal([(First.AddDays(-28), 28L), (First, 70L)], inner.Reads);
        Assert.Equal(0, calendar.SpanReads);
    }

    [Fact]
    public void every_kind_of_write_drops_what_was_read()
    {
        var inner = new RecordingCalendar(new FakeCalendar([Ev("e", "Early", "2026-11-10", "09:00", "10:00")]));
        var calendar = new RunCalendar(inner, First, Last);
        calendar.Events(First, 7);
        calendar.Respond("e", "accept");
        calendar.Events(First, 7);
        calendar.Move("e", At("2026-11-11", "09:00"), At("2026-11-11", "10:00"));
        calendar.Events(First, 7);
        calendar.Cancel("e");
        calendar.Events(First, 7);
        calendar.Remove("e");
        calendar.Events(First, 7);
        calendar.Events(First, 7);
        Assert.Equal(5, inner.Reads.Count);
        Assert.Equal(5, calendar.SpanReads);
        // The writes themselves went through, once each
        Assert.Equal([("e", "accept", "", true)], inner.Inner.Answers);
        Assert.Single(inner.Inner.Moves);
        Assert.Single(inner.Inner.Cancels);
        Assert.Equal(["e"], inner.Inner.Removed);
    }

    [Fact]
    public void a_write_whose_answer_is_lost_still_drops_what_was_read()
    {
        var fake = new FakeCalendar([Ev("e", "Early", "2026-11-10", "09:00", "10:00")]);
        fake.Lost.Add("e");
        var inner = new RecordingCalendar(fake);
        var calendar = new RunCalendar(inner, First, Last);
        calendar.Events(First, 7);
        Assert.Throws<M365Graph.GraphDeliveryUnknownException>(() => calendar.Move("e", At("2026-11-11", "09:00"), At("2026-11-11", "10:00")));
        calendar.Events(First, 7);
        Assert.Equal(2, inner.Reads.Count);   // it may have gone: the next pass reads what's there
        Assert.Single(fake.Moves);            // and it was sent once
    }

    [Fact]
    public void a_window_given_without_an_offset_is_utc_as_graph_reads_it()
    {
        // In British Summer Time an all-day entry on Wed 1 Jul runs 23:00 UTC on the 30th to 23:00 on the 1st: calendarView
        // from 30 Jun 00:00 to 1 Jul 00:00 (UTC) returns it, and so does this.
        var zone = PyTime.Zone("GMT Standard Time");
        var allDay = new JsonObject
        {
            ["id"] = "a", ["isAllDay"] = true,
            ["start"] = new JsonObject { ["dateTime"] = "2026-07-01T00:00:00.0000000", ["timeZone"] = "GMT Standard Time" },
            ["end"] = new JsonObject { ["dateTime"] = "2026-07-02T00:00:00.0000000", ["timeZone"] = "GMT Standard Time" },
        };
        DateTimeOffset Utc(int day) => new(2026, 7, day, 0, 0, 0, TimeSpan.Zero);
        Assert.True(RunCalendar.Overlaps(allDay, zone, new DateTimeOffset(2026, 6, 30, 0, 0, 0, TimeSpan.Zero), Utc(1)));
        Assert.False(RunCalendar.Overlaps(allDay, zone, new DateTimeOffset(2026, 6, 29, 0, 0, 0, TimeSpan.Zero), new DateTimeOffset(2026, 6, 30, 0, 0, 0, TimeSpan.Zero)));
        Assert.True(RunCalendar.Overlaps(allDay, zone, Utc(1), Utc(2)));
        Assert.False(RunCalendar.Overlaps(allDay, zone, Utc(2), Utc(3)));                // it ended at 23:00 UTC on the 1st
        var unreadable = new JsonObject { ["id"] = "x" };
        Assert.True(RunCalendar.Overlaps(unreadable, zone, Utc(1), Utc(2)));             // kept: the passes judge it
    }
}
