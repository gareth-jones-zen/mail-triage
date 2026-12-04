using System.Text.Json.Nodes;
using PyCompat;
using static MailTriage.Tests.Make;

namespace MailTriage.Tests;

/// <summary>when_declined (1.42.0): a decline of one occurrence of your 1:1 or catch-up moves it to the nearest time you're
/// both free, with the note, and deletes the response; what can't be settled is queued for you. Jordan's 1:1 is
/// Wednesdays 15:30-16:20, Pat's ([[catch_up]], "Weekly 1-2-1 - Alex") Wednesdays 10:00-10:30. "Now" is Thu 12 Nov 2026,
/// 09:00, unless a test says otherwise.</summary>
public sealed class DeclinesTests : IDisposable
{
    private const string Jordan = "jordan@example.com";
    private const string Pat = "pat@example.com";

    private const string Ones = """

        [one_to_ones]
        act = true
        days_ahead = 42
        when_declined = "move"

        [[one_to_one]]
        name = "Jordan Lee"
        email = "jordan@example.com"

        [[one_to_one]]
        name = "Robin Hall"
        email = "robin@example.com"
        when_declined = "off"

        [catch_ups]
        act = true
        cancel_days = 3

        [[catch_up]]
        subject = '^Weekly 1-2-1 - Alex$'
        email = "pat@example.com"
        when_declined = "move"
        declined_note = "Moved as you can't make it"

        [[folder]]
        name = 'Inbox'

        """;

    private readonly TempDir dir = new();
    private DateTime now = new(2026, 11, 12, 9, 0, 0);
    private readonly NotesGraph graph = new();
    private FakeCalendar calendar = new(OneToOneBase.Diary());
    private readonly List<string> log = [];

    public void Dispose() => dir.Dispose();

    private Settings Config(string ones = Ones, string name = "config.toml") =>
        dir.Settings(InviteSettings.Replace("[invites]", "[invites]\nproposals_folders = ['Inbox']\naccept_proposals = true") + ones, name);

    private static JsonObject Utc(string t) => new() { ["dateTime"] = $"{t}:00.0000000", ["timeZone"] = "UTC" };

    private static JsonObject From(string name, string address) => new() { ["emailAddress"] = new JsonObject { ["name"] = name, ["address"] = address } };

    /// <summary>A meeting response in the Inbox: by default Jordan declining Wed 18 Nov's 1:1.</summary>
    private void Response(string id = "d1", string who = "Jordan Lee", string address = Jordan, string eventId = "jordan-11-18", string subject = "Weekly 1-2-1 - Jordan",
        string start = "2026-11-18T15:30", string end = "2026-11-18T16:20", string answer = "declined", string type = "occurrence", bool organiser = true,
        (string Start, string End)? proposed = null, string received = "2026-11-12T08:00:00Z")
    {
        var full = new JsonObject
        {
            ["id"] = id, ["responseType"] = answer, ["type"] = type, ["startDateTime"] = Utc(start), ["endDateTime"] = Utc(end),
            ["event"] = new JsonObject { ["id"] = eventId, ["isOrganizer"] = organiser, ["isCancelled"] = false, ["subject"] = subject },
        };
        if (proposed is { } p)
            full["proposedNewTime"] = new JsonObject { ["start"] = Utc(p.Start), ["end"] = Utc(p.End) };
        var verb = proposed is not null ? "New Time Proposed" : answer == "declined" ? "Declined" : "Tentative";
        graph.Add("Inbox", new JsonObject
        {
            ["@odata.type"] = "#microsoft.graph.eventMessageResponse", ["id"] = id, ["internetMessageId"] = $"<{id}@example.com>",
            ["subject"] = $"{verb}: {subject}", ["receivedDateTime"] = received, ["from"] = From(who, address), ["bodyPreview"] = "",
            ["webLink"] = $"https://outlook/{id}",
        }, full);
    }

    private RunReport Run(Settings config, bool dryRun = false)
    {
        using (Clock.Use(new FixedTime(now, TimeZoneInfo.Utc)))
            return Triage.Run(config, new Mailbox(graph, WriteDoor.Live(graph).Mail, dryRun), calendar, dryRun, log.Add);
    }

    private static List<JsonObject> Queue(Settings config) => Triage.Queue(config);

    private static List<JsonObject> Deleted(Settings config) =>
        StateFiles.LoadObject(config.DeletedFile, () => []).Get("items").Objects().ToList();

    [Fact]
    public void a_decline_moves_it_with_the_note_and_deletes_the_email()
    {
        var config = Config();
        Response();
        Run(config);
        // The same time on the nearest day both are free (Tue 17 or Thu 19: the later)
        Assert.Equal([("jordan-11-18", At("2026-11-19", "15:30"), At("2026-11-19", "16:20"))], calendar.Moves);
        Assert.Equal("Moved as you can't make it - hope this time works", calendar.MoveNotes["jordan-11-18"]);
        Assert.Equal(["d1"], graph.Moved);                                             // the response deleted
        Assert.Empty(Queue(config));
        var entry = Assert.Single(Deleted(config));
        Assert.Equal("1:1 moved: declined", entry.Req("rule"));
        Assert.Contains("Jordan Lee declined Wed 18 Nov 15:30–16:20; moved to Thu 19 Nov 15:30–16:20", entry.Req("did"));
        Assert.Equal("<d1@example.com>", entry.Req("key"));
        Assert.Contains(log, l => l.StartsWith("moved  [1:1 declined]", StringComparison.Ordinal));
        // mail-triage's own move, in the ledger; and the next run does nothing more
        Assert.Equal("2026-11-19T15:30", ((JsonObject)MoveLedger.Load(config).Data["jordan-11-18"]!).Req("auto"));
        Run(config);
        Assert.Single(calendar.Moves);
    }

    [Fact]
    public void a_decline_of_one_occurrence_that_graph_calls_seriesMaster_still_moves_it()
    {
        // The real shape (4 Dec 2026): a fortnightly catch-up's occurrence declined that morning. Graph's response says
        // type "seriesMaster", startDateTime that occurrence; its event is the occurrence, now an exception of the series.
        now = new DateTime(2026, 11, 18, 9, 30, 0);
        var config = Config();
        var diary = OneToOneBase.Diary();
        diary.First(e => e.Req("id") == "boss-11-18")["type"] = "exception";
        calendar = new FakeCalendar(diary);
        Response(who: "Pat Boss", address: Pat, eventId: "boss-11-18", subject: "Weekly 1-2-1 - Alex", start: "2026-11-18T10:00", end: "2026-11-18T10:30",
            type: "seriesMaster", received: "2026-11-18T08:11:42Z");
        Run(config);
        Assert.Equal([("boss-11-18", At("2026-11-19", "10:00"), At("2026-11-19", "10:30"))], calendar.Moves);
        Assert.Equal(["d1"], graph.Moved);
        Assert.Equal("catch-up moved: declined", Assert.Single(Deleted(config)).Req("rule"));
    }

    [Fact]
    public void a_catch_up_decline_moves_it_with_its_entrys_note()
    {
        var config = Config();
        Response(who: "Pat Boss", address: Pat, eventId: "boss-11-18", subject: "Weekly 1-2-1 - Alex", start: "2026-11-18T10:00", end: "2026-11-18T10:30");
        Run(config);
        Assert.Equal([("boss-11-18", At("2026-11-19", "10:00"), At("2026-11-19", "10:30"))], calendar.Moves);
        Assert.Equal("Moved as you can't make it", calendar.MoveNotes["boss-11-18"]);
        Assert.Equal("catch-up moved: declined", Assert.Single(Deleted(config)).Req("rule"));
    }

    [Fact]
    public void no_slot_queues_it_with_the_reason_and_a_suggestion()
    {
        var config = Config();
        calendar = new FakeCalendar(OneToOneBase.Diary(), new() { [Jordan] = [(At("2026-11-12", "00:00"), At("2026-11-26", "00:00"), "busy")] });
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Empty(graph.Moved);
        var item = Assert.Single(Queue(config));
        Assert.Equal(("one-to-one", "1:1 declined", "jordan-11-18", "<d1@example.com>"), (item.Req("type"), item.Req("rule"), item.Req("id"), item.Req("key")));
        Assert.Contains("DECIDE: Jordan Lee declined Wed 18 Nov 15:30–16:20: no free slot: no time when you're both free", item.Req("check"));
        Assert.Contains("Suggest: ", item.Req("check"));
        // Once: the next run carries it, doesn't queue it again
        Run(config);
        Assert.Single(Queue(config));
    }

    [Fact]
    public void a_slot_too_close_to_the_next_one_is_queued()
    {
        var config = Config(Ones.Replace("when_declined = \"move\"\n\n[[one_to_one]]", "when_declined = \"move\"\ndeclined_raise_within_working_days = 5\n\n[[one_to_one]]"));
        Assert.Equal(5, config.OneToOnes!.HandlingFor(config.OneToOnes.Reports[0]).Declined.RaiseWithin);
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Contains("too close to the next one: nearest free time Thu 19 Nov 15:30 is 4 working days before the next one, Wed 25 Nov: "
                        + "within declined_raise_within_working_days = 5", Assert.Single(Queue(config)).Req("check"));
    }

    [Fact]
    public void the_default_three_working_days_lets_the_nearest_slot_go_but_leave_counts()
    {
        // Default 3: Thu 19 is 4 working days before Wed 25, so it moves. With Fri 20 and Mon 23 Jordan's leave, it's 2.
        var config = Config();
        Assert.Equal(3, config.OneToOnes!.HandlingFor(config.OneToOnes.Reports[0]).Declined.RaiseWithin);
        calendar = new FakeCalendar([.. OneToOneBase.Diary(), OneToOneBase.Away("l", "Jordan Lee annual leave", "2026-11-20", "2026-11-23")]);
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Contains("is 2 working days before the next one, Wed 25 Nov: within declined_raise_within_working_days = 3", Assert.Single(Queue(config)).Req("check"));
    }

    [Fact]
    public void an_occurrence_you_moved_yourself_is_queued()
    {
        var config = Config();
        MoveLedger.Update(config, l => l.Owner("jordan-11-18", At("2026-11-18", "15:30"), now, "move", "Weekly 1-2-1 - Jordan"), now: now);
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        var check = Assert.Single(Queue(config)).Req("check");
        Assert.Contains("held: you moved it on Thu 12 Nov 09:00 (`mail-triage move`), so it's queued for you instead of moved (respect_owner_moves)", check);
        Assert.Contains("Suggest: move it to Thu 19 Nov 15:30–16:20, or leave it where you put it", check);
    }

    [Fact]
    public void a_group_meeting_and_someone_elses_meeting_are_untouched()
    {
        var config = Config();
        (string, string, string)[] two = [("Alex Smith", Me, "required"), ("Jordan Lee", Jordan, "required"), ("Sam Jones", "sam@example.com", "required")];
        calendar = new FakeCalendar([.. OneToOneBase.Diary(),
            Ev("design-11-18", "Design review", "2026-11-18", "13:00", "14:00", organiser: "Alex Smith", orgAddr: Me, attendees: two, type: "occurrence", seriesMasterId: "design"),
            Ev("theirs-11-18", "Sam's catch-up", "2026-11-18", "14:00", "14:30", attendees: [("Alex Smith", Me, "required"), ("Jordan Lee", Jordan, "required")],
               type: "occurrence", seriesMasterId: "theirs")]);
        Response("g1", eventId: "design-11-18", subject: "Design review", start: "2026-11-18T13:00", end: "2026-11-18T14:00");
        Response("o1", eventId: "theirs-11-18", subject: "Sam's catch-up", start: "2026-11-18T14:00", end: "2026-11-18T14:30", organiser: false);
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Empty(graph.Moved);
        Assert.Equal([("g1", "no rule matched"), ("o1", "no rule matched")], Queue(config).Where(i => i.Str("type") is null).Select(i => (i.Req("id"), i.Req("rule"))).OrderBy(x => x.Item1));
    }

    [Fact]
    public void a_proposal_still_goes_to_the_proposal_handler_and_a_tentative_is_ignored()
    {
        var config = Config();
        Response("p1", proposed: ("2026-11-13T12:00", "2026-11-13T12:50"));
        Response("t1", answer: "tentativelyAccepted");
        Run(config);
        Assert.Equal([("jordan-11-18", At("2026-11-13", "12:00"), At("2026-11-13", "12:50"))], calendar.Moves);   // the proposed time
        Assert.Equal(["p1"], graph.Moved);
        Assert.Equal("Accepted: new time proposed, and free", Assert.Single(Deleted(config)).Req("rule"));
        Assert.Equal([("t1", "no rule matched")], Queue(config).Select(i => (i.Req("id"), i.Req("rule"))));
    }

    [Fact]
    public void a_decline_of_the_whole_series_is_queued()
    {
        var config = Config();
        Response(eventId: "jordan-series", type: "seriesMaster", start: "2026-09-02T15:30", end: "2026-09-02T16:20");
        Run(config);
        Assert.Empty(calendar.Moves);
        var item = Assert.Single(Queue(config));
        Assert.Equal("jordan-11-18", item.Req("id"));                                     // its next occurrence, for the link
        Assert.Contains("the whole series, not one occurrence, so yours to decide", item.Req("check"));
    }

    [Fact]
    public void more_than_one_other_person_in_a_1_1_is_queued()
    {
        var config = Config();
        var diary = OneToOneBase.Diary();
        ((JsonArray)diary.First(e => e.Req("id") == "jordan-11-18")["attendees"]!).Add((JsonNode)new JsonObject
        {
            ["type"] = "required", ["emailAddress"] = new JsonObject { ["name"] = "Sam Jones", ["address"] = "sam@example.com" },
        });
        calendar = new FakeCalendar(diary);
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Contains("2 other people are in it, and moving it would move them too", Assert.Single(Queue(config)).Req("check"));
    }

    [Fact]
    public void ask_queues_it_with_the_slot_suggested()
    {
        var config = Config(Ones.Replace("days_ahead = 42\nwhen_declined = \"move\"", "days_ahead = 42\nwhen_declined = \"ask\""));
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Contains("yours to decide (when_declined = \"ask\"). Suggest: move it to Thu 19 Nov 15:30–16:20, or leave it", Assert.Single(Queue(config)).Req("check"));
    }

    [Fact]
    public void an_occurrence_already_started_today_still_moves()
    {
        // The decline came at 15:00; it's now 16:00, the 1:1 (15:30-16:20) under way and nobody there
        now = new DateTime(2026, 11, 18, 16, 0, 0);
        var config = Config();
        Response(received: "2026-11-18T15:00:00Z");
        Run(config);
        Assert.Equal([("jordan-11-18", At("2026-11-19", "15:30"), At("2026-11-19", "16:20"))], calendar.Moves);
        // A decline that came after it ended is left as any other email
        var late = new DeclinesTests();
        late.now = new DateTime(2026, 11, 18, 17, 0, 0);
        var lateConfig = late.Config();
        late.Response(received: "2026-11-18T16:30:00Z");
        late.Run(lateConfig);
        Assert.Empty(late.calendar.Moves);
        Assert.Equal("no rule matched", Assert.Single(Queue(lateConfig)).Req("rule"));
        late.Dispose();
    }

    [Fact]
    public void cancel_if_within_working_days_queues_rather_than_cancels()
    {
        var config = Config(Ones.Replace("when_declined = \"move\"\n\n[[one_to_one]]", "when_declined = \"move\"\ncancel_if_within_working_days = 3\n\n[[one_to_one]]"));
        // The 1:1 before it was moved to Mon 16 Nov: Thu 19 would be 3 working days after it
        var diary = OneToOneBase.Diary();
        diary.Add(OneToOneBase.OneToOne("Jordan", Jordan, "2026-11-16", "15:30", "16:20"));
        diary[^1]["id"] = "jordan-11-11";
        calendar = new FakeCalendar(diary);
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Empty(calendar.Cancels);
        Assert.Contains("so queued for you instead of moved (cancel_if_within_working_days = 3)", Assert.Single(Queue(config)).Req("check"));
    }

    [Fact]
    public void max_moves_per_occurrence_is_respected()
    {
        var config = Config();
        File.WriteAllText(config.StateFile, "{\"one-to-one-clash-moves:jordan-11-18\": 2}");
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Contains("moved by mail-triage 2 time(s) already (max_moves_per_occurrence)", Assert.Single(Queue(config)).Req("check"));
    }

    [Fact]
    public void off_is_the_default_and_nothing_changes()
    {
        var config = Config(Ones.Replace("when_declined = \"move\"\n", "").Replace("when_declined = \"off\"\n", "")
            .Replace("declined_note = \"Moved as you can't make it\"\n", ""));
        Assert.Equal("off", config.OneToOnes!.Declined.When);
        Assert.Equal(("off", DeclinedSettings.DefaultNote, 7L, 3L), (config.CatchUps!.Declined.When, config.CatchUps.Declined.Note,
            config.CatchUps.Declined.Days, config.CatchUps.Declined.RaiseWithin));
        Assert.False(Declines.On(config));
        Response();
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Equal("no rule matched", Assert.Single(Queue(config)).Req("rule"));
    }

    [Fact]
    public void precedence_an_entrys_own_then_its_groups()
    {
        var config = Config();
        var ones = config.OneToOnes!;
        Assert.Equal(["move", "off"], ones.Reports.Select(r => ones.HandlingFor(r).Declined.When));
        var pat = config.CatchUps!.Entries.Single().Handling.Declined;
        Assert.Equal(("move", "Moved as you can't make it", 7L), (pat.When, pat.Note, pat.Days));
        Assert.Equal("off", config.CatchUps.Declined.When);                              // [catch_ups] doesn't take [one_to_ones]'
        // An entry that leaves it out takes [catch_ups]'
        var partial = Config(Ones.Replace("[catch_ups]\nact = true", "[catch_ups]\nact = true\nwhen_declined = \"ask\"\ndeclined_days = 5")
            .Replace("when_declined = \"move\"\ndeclined_note", "declined_note"), "partial.toml");
        Assert.Equal(("ask", 5L, "Moved as you can't make it"), (partial.CatchUps!.Entries.Single().Handling.Declined.When,
            partial.CatchUps.Entries.Single().Handling.Declined.Days, partial.CatchUps.Entries.Single().Handling.Declined.Note));
        // Robin's off: a decline of Robin's 1:1 is left as any other email
        Response("r1", "Robin Hall", "robin@example.com", "robin-11-18", "Weekly 1-2-1 - Robin", "2026-11-18T11:00", "2026-11-18T11:50");
        Run(config);
        Assert.Empty(calendar.Moves);
        Assert.Equal("no rule matched", Assert.Single(Queue(config)).Req("rule"));
        foreach (var (bad, what) in new[] { ("when_declined = \"maybe\"", "when_declined"), ("declined_days = 0", "declined_days"),
                     ("declined_raise_within_working_days = 11", "declined_raise_within_working_days"), ("declined_note = 3", "declined_note") })
        {
            var error = Assert.Throws<SettingsException>(() => Config(Ones.Replace("[catch_ups]\nact = true", $"[catch_ups]\nact = true\n{bad}"), "bad.toml"));
            Assert.Contains($"{what} in [catch_ups]", error.Message);
        }
    }

    [Fact]
    public void a_decline_already_queued_is_picked_up_by_the_next_run()
    {
        // Queued as "no rule matched" by a version without the handler (here: with it off)
        var before = Config(Ones.Replace("when_declined = \"move\"\n", "").Replace("when_declined = \"off\"\n", ""), "before.toml");
        Response();
        Response("t1", answer: "tentativelyAccepted");
        Run(before);
        Assert.Equal(["d1", "t1"], Queue(before).Select(i => i.Req("id")).Order());
        // The same state, now with it on: the queued decline is moved and its email deleted; the tentative stays
        var after = Config(name: "after.toml");   // the same state files
        Run(after);
        Assert.Equal([("jordan-11-18", At("2026-11-19", "15:30"), At("2026-11-19", "16:20"))], calendar.Moves);
        Assert.Equal(["d1"], graph.Moved);
        Assert.Equal(["t1"], Queue(after).Select(i => i.Req("id")));
        Assert.Equal("1:1 moved: declined", Assert.Single(Deleted(after)).Req("rule"));
        // Examined once: the tentative isn't read again as a decline
        var raised = StateFiles.LoadObject(after.StateFile, () => []);
        Assert.True(raised.ContainsKey(Declines.DeclinedChecked + "<t1@example.com>"));
        Assert.Null(Declines.For(after, new Mailbox(graph, WriteDoor.Live(graph).Mail), calendar, raised, Queue(after), Quiet, false)!.Requeue.FirstOrDefault());
    }

    [Fact]
    public void a_dry_run_says_what_it_would_do_and_changes_nothing()
    {
        var config = Config();
        Response();
        Run(config, dryRun: true);
        Assert.Empty(calendar.Moves);
        Assert.Empty(graph.Moved);
        Assert.Contains(log, l => l.StartsWith("would move  [1:1 declined] Jordan Lee declined Wed 18 Nov 15:30–16:20; moved to Thu 19 Nov 15:30–16:20", StringComparison.Ordinal));
        Assert.Empty(Queue(config));
        Assert.Empty(MoveLedger.Load(config).Data);
    }

    [Fact]
    public void the_double_booked_rule_doesnt_move_it_again_for_the_same_decline()
    {
        // Pat's [[catch_up]] also moves for a clash; after the decline move, Pat's answer still reads "declined"
        var config = Config(Ones.Replace("declined_note = \"Moved as you can't make it\"", "declined_note = \"Moved as you can't make it\"\nwhen_double_booked = \"move\""));
        Response(who: "Pat Boss", address: Pat, eventId: "boss-11-18", subject: "Weekly 1-2-1 - Alex", start: "2026-11-18T10:00", end: "2026-11-18T10:30");
        Run(config);
        Assert.Single(calendar.Moves);
        // The next run sees it where it was moved, Pat's answer not yet reset
        var diary = OneToOneBase.Diary();
        var boss = diary.First(e => e.Req("id") == "boss-11-18");
        boss["type"] = "exception";
        boss["start"] = new JsonObject { ["dateTime"] = "2026-11-19T10:00:00.0000000" };
        boss["end"] = new JsonObject { ["dateTime"] = "2026-11-19T10:30:00.0000000" };
        ((JsonObject)((JsonArray)boss["attendees"]!)[1]!)["status"] = new JsonObject { ["response"] = "declined" };
        calendar = new FakeCalendar(diary);
        Run(config);
        Assert.Empty(calendar.Moves);
    }
}
