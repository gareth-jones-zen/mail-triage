using System.Net;
using System.Text.Json.Nodes;

namespace MailTriage.Tests;

/// <summary>1.41.0: an unanswered invitation email whose meeting has ended is deleted by the requests tidy-up as "past:
/// nothing to answer" (delete_past, on by default). Invite triage only looks ahead, so before this such an email stayed in
/// the folder for ever: on 3 Dec 2026 an organiser's change to an old series sent updates to three of its past weeks
/// (exceptions under a second, unanswered copy of the series) and to that copy's master, whose range had ended.</summary>
internal sealed class PastGraph : IGraph
{
    private const string Req = "#microsoft.graph.eventMessageRequest";

    public readonly List<JsonObject> Invites = [];
    public readonly Dictionary<string, JsonObject> Events = new(StringComparer.Ordinal);
    public readonly Dictionary<string, List<JsonObject>> Instances = new(StringComparer.Ordinal);
    public readonly HashSet<string> Unreadable = new(StringComparer.Ordinal);
    public readonly List<(string Method, string Url, string? Prefer)> Calls = [];
    public readonly List<string> Moved = [];

    public static JsonObject Utc(string t) => new() { ["dateTime"] = $"{t}:00.0000000", ["timeZone"] = "UTC" };

    /// <summary>An invitation email (id) about a meeting (eventId; "" for one that's gone), sent by Sam.</summary>
    public void Invite(string id, string received, JsonObject? meeting, string subject = "Regular catch-up")
    {
        Invites.Add(new JsonObject
        {
            ["@odata.type"] = Req, ["id"] = id, ["internetMessageId"] = $"<{id}@example.com>", ["subject"] = subject, ["receivedDateTime"] = received,
            ["from"] = new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Sam Jones", ["address"] = "sam@example.com" } },
        });
        Events[id] = meeting ?? [];
    }

    /// <summary>A meeting as the expanded read gives it: unanswered and tentative unless said.</summary>
    public static JsonObject Meeting(string id, string type, string start, string end, string? master = null, JsonObject? recurrence = null,
        string response = "notResponded") => new()
    {
        ["id"] = id, ["type"] = type, ["seriesMasterId"] = master, ["subject"] = "Regular catch-up", ["isCancelled"] = false,
        ["responseStatus"] = new JsonObject { ["response"] = response }, ["start"] = Utc(start), ["end"] = Utc(end), ["recurrence"] = recurrence,
        ["organizer"] = new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Sam Jones", ["address"] = "sam@example.com" } },
    };

    public static JsonObject Weekly(string range, string? endDate = null, int count = 0, int interval = 1) => new()
    {
        ["pattern"] = new JsonObject { ["type"] = "weekly", ["interval"] = interval, ["daysOfWeek"] = new JsonArray("thursday") },
        ["range"] = new JsonObject { ["type"] = range, ["startDate"] = "2026-07-02", ["endDate"] = endDate ?? "0001-01-01", ["numberOfOccurrences"] = count },
    };

    public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null)
    {
        Calls.Add(("GET", url, headers?.GetValueOrDefault("Prefer")));
        if (url.StartsWith("/me/mailFolders?", StringComparison.Ordinal))
            return [new JsonObject { ["id"] = "Invites", ["displayName"] = "Invites", ["childFolderCount"] = 0 }];
        if (url.StartsWith("/me/events/", StringComparison.Ordinal))
        {
            var id = url.Split('/')[3];
            if (Unreadable.Contains(id))
                throw new M365Graph.GraphRequestException(HttpStatusCode.Forbidden, "GET", url, "");
            return Instances.GetValueOrDefault(id, []).Select(i => (JsonObject)i.DeepClone()).ToList();
        }
        return Invites.Select(m => (JsonObject)m.DeepClone()).ToList();
    }

    public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null)
    {
        Calls.Add((method, url, headers?.GetValueOrDefault("Prefer")));
        var id = url.Split('/')[3].Split('?')[0];
        if (method == "POST" && url.EndsWith("/move", StringComparison.Ordinal))
        {
            Invites.RemoveAll(m => m.Str("id") == id);
            Moved.Add(id);
            return [];
        }
        if (method == "PATCH" && url == $"/me/messages/{id}" && body?["isRead"]?.GetValue<bool>() == true)
            return [];   // marked read on its way to Deleted Items
        if (method != "GET")
            throw new InvalidOperationException($"unexpected {method} {url}");
        if (!Events.TryGetValue(id, out var meeting))
            throw new M365Graph.GraphRequestException(HttpStatusCode.NotFound, method, url, "");
        if (url.Contains("$select=body", StringComparison.Ordinal))
            return new JsonObject { ["body"] = new JsonObject { ["contentType"] = "text", ["content"] = "Agenda" } };
        return new JsonObject { ["id"] = id, ["meetingMessageType"] = "meetingRequest", ["event"] = meeting.DeepClone() };
    }
}

public sealed class PastInvitationTests : IDisposable
{
    private readonly TempDir dir = new();

    /// <summary>Thu 3 Dec 2026, 15:00 (GMT: UTC is local).</summary>
    private static readonly DateTime Now = new(2026, 12, 3, 15, 0, 0);

    public void Dispose() => dir.Dispose();

    private static List<JsonObject> Found(PastGraph graph, bool deletePast = true)
    {
        using (Clock.Use(new FixedTime(Now, TimeZoneInfo.Utc)))
            return Proposals.AnsweredRequests(graph, "Invites", deletePast);
    }

    private static (string Id, string Answer)[] Answers(List<JsonObject> found) => found.Select(m => (m.Req("id"), m.Req("answer"))).ToArray();

    [Fact]
    public void A_past_exception_is_found_as_past()
    {
        var graph = new PastGraph();
        graph.Invite("m1", "2026-12-03T09:07:44Z", PastGraph.Meeting("x1", "exception", "2026-11-11T10:30", "2026-11-11T11:00", master: "S2"));
        var found = Assert.Single(Found(graph));
        Assert.Equal(("m1", Proposals.PastAnswer, "ended Wed 11 Nov 2026"), (found.Req("id"), found.Req("answer"), found.Req("ended")));
        // The meeting's times are asked for in UTC, so they compare with now whatever the calendar's zone.
        Assert.Contains(graph.Calls, c => c.Url.StartsWith("/me/messages/m1?", StringComparison.Ordinal) && c.Prefer == "outlook.timezone=\"UTC\""
                                          && c.Url.Contains("type,start,end,recurrence", StringComparison.Ordinal));
    }

    [Fact]
    public void A_past_single_instance_is_found_and_one_ending_later_today_is_not()
    {
        var graph = new PastGraph();
        graph.Invite("m1", "2026-12-01T08:00:00Z", PastGraph.Meeting("e1", "singleInstance", "2026-12-02T10:00", "2026-12-02T11:00"));
        graph.Invite("m2", "2026-12-01T08:00:00Z", PastGraph.Meeting("e2", "singleInstance", "2026-12-03T14:30", "2026-12-03T15:30"));   // under way
        graph.Invite("m3", "2026-12-01T08:00:00Z", PastGraph.Meeting("e3", "singleInstance", "2026-12-03T14:00", "2026-12-03T14:45"));   // just ended
        Assert.Equal([("m1", Proposals.PastAnswer), ("m3", Proposals.PastAnswer)], Answers(Found(graph)));
        Assert.Equal("ended Wed 02 Dec 2026", Found(graph)[0].Req("ended"));
    }

    [Fact]
    public void An_occurrence_in_the_future_is_kept()
    {
        var graph = new PastGraph();
        graph.Invite("m1", "2026-12-01T08:00:00Z", PastGraph.Meeting("o1", "occurrence", "2026-12-10T10:30", "2026-12-10T11:00", master: "S1"));
        graph.Invite("m2", "2026-12-01T08:00:00Z", PastGraph.Meeting("x2", "exception", "2027-01-14T10:30", "2027-01-14T11:00", master: "S1"));
        Assert.Empty(Found(graph));
    }

    [Fact]
    public void A_series_with_dates_to_come_is_kept()
    {
        var graph = new PastGraph();
        // A range to the end of January, with an occurrence still to come
        graph.Invite("m1", "2026-12-01T08:00:00Z", PastGraph.Meeting("S1", "seriesMaster", "2026-07-02T09:30", "2026-07-02T10:00",
            recurrence: PastGraph.Weekly("endDate", "2027-01-28")));
        graph.Instances["S1"] = [PastGraph.Meeting("o1", "occurrence", "2026-12-10T09:30", "2026-12-10T10:00", master: "S1")];
        // No end at all
        graph.Invite("m2", "2026-12-01T08:00:00Z", PastGraph.Meeting("S2", "seriesMaster", "2026-01-01T09:30", "2026-01-01T10:00",
            recurrence: PastGraph.Weekly("noEnd")));
        Assert.Empty(Found(graph));
        var read = Assert.Single(graph.Calls, c => c.Url.StartsWith("/me/events/S1/instances?", StringComparison.Ordinal));
        Assert.Contains("startDateTime=2026-12-03T15%3A00%3A00Z", read.Url);
        Assert.Contains("endDateTime=2027-01-30T00%3A00%3A00Z", read.Url);   // two days past the range's last date
        Assert.DoesNotContain(graph.Calls, c => c.Url.StartsWith("/me/events/S2/", StringComparison.Ordinal));   // no end: never read
    }

    [Fact]
    public void A_series_whose_range_has_ended_is_found_without_reading_its_instances()
    {
        var graph = new PastGraph();
        graph.Invite("m1", "2026-12-03T09:34:00Z", PastGraph.Meeting("S2", "seriesMaster", "2026-07-02T09:30", "2026-07-02T10:00",
            recurrence: PastGraph.Weekly("endDate", "2026-11-05", interval: 2)));
        var found = Assert.Single(Found(graph));
        Assert.Equal((Proposals.PastAnswer, "series ended Thu 05 Nov 2026"), (found.Req("answer"), found.Req("ended")));
        Assert.DoesNotContain(graph.Calls, c => c.Url.Contains("/instances", StringComparison.Ordinal));
    }

    [Fact]
    public void A_series_every_instance_of_which_is_past_or_cancelled_is_found()
    {
        var graph = new PastGraph();
        // Six weekly occurrences from 5 Nov: the last, 10 Dec, cancelled; the range itself hasn't a date that's ended
        graph.Invite("m1", "2026-11-01T08:00:00Z", PastGraph.Meeting("S3", "seriesMaster", "2026-11-05T09:30", "2026-11-05T10:00",
            recurrence: PastGraph.Weekly("numbered", count: 6)));
        var cancelled = PastGraph.Meeting("o6", "occurrence", "2026-12-10T09:30", "2026-12-10T10:00", master: "S3");
        cancelled["isCancelled"] = true;
        graph.Instances["S3"] = [cancelled];
        // A range ending next week whose remaining dates have all been deleted
        graph.Invite("m2", "2026-11-01T08:00:00Z", PastGraph.Meeting("S4", "seriesMaster", "2026-07-02T09:30", "2026-07-02T10:00",
            recurrence: PastGraph.Weekly("endDate", "2026-12-10")));
        Assert.Equal([("m1", "every date of the series is past"), ("m2", "every date of the series is past")],
            Found(graph).Select(m => (m.Req("id"), m.Req("ended"))));
        var read = Assert.Single(graph.Calls, c => c.Url.StartsWith("/me/events/S3/instances?", StringComparison.Ordinal));
        Assert.Contains("endDateTime=2026-12-19T09%3A30%3A00Z", read.Url);   // six weeks after the first, and two days
        Assert.Equal("outlook.timezone=\"UTC\"", read.Prefer);
    }

    [Fact]
    public void A_series_whose_instances_cant_be_read_is_kept()
    {
        var graph = new PastGraph();
        graph.Invite("m1", "2026-11-01T08:00:00Z", PastGraph.Meeting("S3", "seriesMaster", "2026-11-05T09:30", "2026-11-05T10:00",
            recurrence: PastGraph.Weekly("numbered", count: 6)));
        graph.Unreadable.Add("S3");
        Assert.Empty(Found(graph));
    }

    [Fact]
    public void A_time_that_cant_be_read_is_kept()
    {
        var graph = new PastGraph();
        var meeting = PastGraph.Meeting("e1", "singleInstance", "2026-11-11T10:30", "2026-11-11T11:00");
        meeting["end"]!["timeZone"] = "Nowhere/Unknown";
        graph.Invite("m1", "2026-11-01T08:00:00Z", meeting);
        var noTimes = PastGraph.Meeting("e2", "singleInstance", "2026-11-11T10:30", "2026-11-11T11:00");
        noTimes.Remove("end");
        graph.Invite("m2", "2026-11-01T08:00:00Z", noTimes);
        Assert.Empty(Found(graph));
    }

    [Fact]
    public void Off_a_past_invitation_is_kept_and_answered_or_gone_ones_are_as_before()
    {
        var graph = new PastGraph();
        graph.Invite("m1", "2026-11-01T08:00:00Z", PastGraph.Meeting("x1", "exception", "2026-11-11T10:30", "2026-11-11T11:00", master: "S2"));
        graph.Invite("m2", "2026-11-01T08:00:00Z", PastGraph.Meeting("e2", "singleInstance", "2026-11-11T10:30", "2026-11-11T11:00", response: "accepted"));
        graph.Invite("m3", "2026-11-01T08:00:00Z", null);   // the meeting can't be found: gone, as before
        Assert.Equal([("m2", "accepted"), ("m3", "gone")], Answers(Found(graph, deletePast: false)));
        Assert.Equal([("m1", Proposals.PastAnswer), ("m2", "accepted"), ("m3", "gone")], Answers(Found(graph)));
    }

    /// <summary>The real case's shape (3 Dec 2026): three exceptions of a second, unanswered copy of an old series (13 Aug,
    /// 1 Sep, 11 Nov; type exception, notResponded, tentative), and that copy's master (fortnightly from 2 Jul, range
    /// ended 5 Nov), each with its own invitation email. All four are found; none is answered or removed.</summary>
    private static PastGraph RealCase()
    {
        var graph = new PastGraph();
        var range = PastGraph.Weekly("endDate", "2026-11-05", interval: 2);
        graph.Invite("aug", "2026-12-03T09:07:42Z", PastGraph.Meeting("x-aug", "exception", "2026-08-13T09:30", "2026-08-13T10:00", master: "S2"));
        graph.Invite("sep", "2026-12-03T09:07:43Z", PastGraph.Meeting("x-sep", "exception", "2026-09-01T09:30", "2026-09-01T10:00", master: "S2"));
        graph.Invite("nov", "2026-12-03T09:07:44Z", PastGraph.Meeting("x-nov", "exception", "2026-11-11T10:30", "2026-11-11T11:00", master: "S2"));
        graph.Invite("series", "2026-12-03T09:34:00Z", PastGraph.Meeting("S2", "seriesMaster", "2026-07-02T09:30", "2026-07-02T10:00", recurrence: range));
        foreach (var e in graph.Events.Values)
            e["showAs"] = "tentative";
        graph.Instances["S2"] = [];   // never read: the range has ended
        return graph;
    }

    [Fact]
    public void The_real_case_all_four_are_found()
    {
        var found = Found(RealCase());
        Assert.Equal(["aug", "sep", "nov", "series"], found.Select(m => m.Req("id")));
        Assert.All(found, m => Assert.Equal(Proposals.PastAnswer, m.Req("answer")));
        Assert.All(found, m => Assert.False(m.Has("remove")));
    }

    private Settings Config(string extra = "") => dir.Settings("notes_file = \"notes.json\"\n"
        + Make.InviteSettings.Replace("[invites]", "[invites]\nrequests_folders = ['Invites']" + extra));

    private RunReport Run(Settings config, PastGraph graph, List<string> log, FakeCalendar? calendar = null)
    {
        using (Clock.Use(new FixedTime(Now, TimeZoneInfo.Utc)))
            return Triage.Run(config, new Mailbox(graph, WriteDoor.Live(graph).Mail), calendar ?? new FakeCalendar([]), false, log.Add);
    }

    [Fact]
    public void A_run_deletes_the_real_case_under_its_own_heading_and_leaves_the_calendar_alone()
    {
        var config = Config();
        var graph = RealCase();
        var calendar = new FakeCalendar([]);
        var log = new List<string>();
        var report = Run(config, graph, log, calendar);
        Assert.Equal(4, report.Deleted);
        Assert.Equal(["aug", "sep", "nov", "series"], graph.Moved);   // oldest first, each to Deleted Items
        Assert.Empty(calendar.Answers);
        Assert.Empty(calendar.Removed);
        Assert.Empty(calendar.Cancels);
        Assert.Contains("deleted  [past invitation: nothing to answer, ended Thu 13 Aug 2026] Regular catch-up", log);
        Assert.Contains("deleted  [past invitation: nothing to answer, series ended Thu 05 Nov 2026] Regular catch-up", log);

        var records = Triage.Deleted(config, everything: true);
        Assert.Equal(4, records.Count);
        Assert.All(records, r => Assert.Equal(Triage.PastRule, r.Str("rule")));
        Assert.Equal("ended Wed 11 Nov 2026: only the email deleted, the meeting left as it is", records[2].Str("did"));
        Assert.Equal("<nov@example.com>", records[2].Str("key"));   // so `restore` can find it

        var output = new StringWriter();
        Cli.Run(["--config", config.Path, "deleted", "--all"], new CliHost { Out = output, Err = output });
        Assert.Contains("Past invitations (nothing to answer) (4)", output.ToString());
        Assert.Contains("-> series ended Thu 05 Nov 2026: only the email deleted, the meeting left as it is", output.ToString());

        // The next run finds nothing more to do.
        log.Clear();
        Assert.Equal(0, Run(config, graph, log).Deleted);
    }

    [Fact]
    public void A_run_with_the_setting_off_keeps_them()
    {
        var config = Config("\ndelete_past = false");
        var graph = RealCase();
        var log = new List<string>();
        Assert.Equal(0, Run(config, graph, log).Deleted);
        Assert.Empty(graph.Moved);
        Assert.Equal(4, graph.Invites.Count);
    }

    [Fact]
    public void A_dry_run_only_says_what_it_would_delete()
    {
        var config = Config();
        var graph = RealCase();
        var log = new List<string>();
        using (Clock.Use(new FixedTime(Now, TimeZoneInfo.Utc)))
            Triage.Run(config, new Mailbox(graph, WriteDoor.Live(graph).Mail, dryRun: true), new FakeCalendar([]), true, log.Add);
        Assert.Empty(graph.Moved);
        Assert.Contains("would delete  [past invitation: nothing to answer, ended Tue 01 Sep 2026] Regular catch-up", log);
    }

    [Fact]
    public void The_setting_is_on_by_default_and_read_strictly()
    {
        Assert.True(Config().Invites!.DeletePast);
        Assert.False(Config("\ndelete_past = false").Invites!.DeletePast);
        Assert.True(Config("\ndelete_past = true").Invites!.DeletePast);
        var error = Assert.Throws<SettingsException>(() => Config("\ndelete_past = \"yes\""));
        Assert.Contains("delete_past in [invites]", error.Message);
        Assert.Contains("should be true or false", error.Message);
        Assert.Throws<SettingsException>(() => Config("\ndelete_past = 1"));
    }

    /// <summary>A queued invite for the series S1, as invite triage queues one.</summary>
    private static JsonObject Queued(string subject = "Regular catch-up: Thu 14 Jan 10:30–11:00") => new()
    {
        ["folder"] = "Calendar", ["type"] = "invite", ["id"] = "S1", ["key"] = "invite:S1", ["series"] = "S1", ["occurrence"] = "o1",
        ["occurrences"] = new JsonArray("o1"), ["subject"] = subject, ["rule"] = "invite", ["check"] = "ACCEPT: no clash",
    };

    [Fact]
    public void A_queued_invite_whose_meeting_has_gone_is_dropped_with_a_log_line()
    {
        var config = Config();
        Triage.SaveQueue(config, [Queued()]);
        File.WriteAllText(config.StateFile, "{\"invite:S1\": \"2026-12-03T09:11:49\"}");
        var log = new List<string>();
        Run(config, new PastGraph(), log, new FakeCalendar([]));   // the series no longer has anything to come
        Assert.Empty(Triage.Queue(config));
        Assert.Contains("dropped from the queue  [invite] Regular catch-up: Thu 14 Jan 10:30–11:00: its meeting has ended or no longer exists: nothing to answer", log);
    }

    [Fact]
    public void A_queued_invite_answered_in_Outlook_is_dropped_saying_so_and_a_pending_one_stays()
    {
        var config = Config();
        Triage.SaveQueue(config, [Queued()]);
        File.WriteAllText(config.StateFile, "{\"invite:S1\": \"2026-12-03T09:11:49\"}");
        // Inside the run's window (30 days from 3 Dec): 1.43.0's one calendar read answers each pass as calendarView would,
        // so an occurrence outside it isn't seen, as Graph wouldn't return it (the fake used to return it anyway).
        var accepted = Make.Ev("o1", "Regular catch-up", "2026-12-17", "10:30", "11:00", response: "accepted", type: "occurrence", seriesMasterId: "S1");
        var log = new List<string>();
        Run(config, new PastGraph(), log, new FakeCalendar([accepted]));
        Assert.Empty(Triage.Queue(config));
        Assert.Contains(log, l => l.EndsWith(": answered elsewhere (in Outlook)", StringComparison.Ordinal));

        Triage.SaveQueue(config, [Queued()]);
        var pending = Make.Ev("o1", "Regular catch-up", "2026-12-17", "10:30", "11:00", type: "occurrence", seriesMasterId: "S1");
        log.Clear();
        Run(config, new PastGraph(), log, new FakeCalendar([pending]));
        Assert.Single(Triage.Queue(config));
        Assert.DoesNotContain(log, l => l.Contains("from the queue", StringComparison.Ordinal));
    }
}
