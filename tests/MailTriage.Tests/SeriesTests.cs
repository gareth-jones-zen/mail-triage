using System.Globalization;
using System.Net;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using M365Graph;
using PyCompat;

namespace MailTriage.Tests;

/// <summary>Recurring series (1.38.0): the pattern maths, the Teams block, `series`, `series-end`, `series-change` (a
/// split as two recorded writes, never resent blind; `--whole` only before anything has happened) and `--repeat` on
/// `send-invite` and `hold`.</summary>
public sealed class SeriesTests : IDisposable
{
    private readonly TempDir dir = new();
    private readonly DateTime now = new(2026, 12, 2, 9, 0, 0);   // Wed 2 Dec 2026

    private const string Rooms = """

        [hold]
        rooms = [
            { name = "MTG Room 3.A.1", address = "MTGRoom3.A.1@example.com" },
        ]
        """;

    public SeriesTests() => dir.Settings("sent_invites_file = \"sent-invites.json\"\n" + Make.InviteSettings + Rooms);

    public void Dispose() => dir.Dispose();

    private Settings Loaded => Settings.Load(Path.Combine(dir.Path, "config.toml"));

    private const string TeamsRule = "________________________________________________________________________________";

    private const string TeamsBody = "<html><body><p>Agenda: how it's going</p><div>" + TeamsRule + "</div><div>Microsoft Teams meeting</div>"
                                     + "<div><a href=\"https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc\">Join the meeting now</a></div>"
                                     + "<div>" + TeamsRule + "</div></body></html>";

    private static JsonObject Recurrence(string type, int interval, string day, string start, string rangeType = "noEnd", string? end = null, int? count = null)
    {
        var range = new JsonObject { ["type"] = rangeType, ["startDate"] = start, ["recurrenceTimeZone"] = "GMT Standard Time" };
        if (end is not null)
            range["endDate"] = end;
        if (count is not null)
            range["numberOfOccurrences"] = count;
        return new JsonObject
        {
            ["pattern"] = new JsonObject { ["type"] = type, ["interval"] = interval, ["daysOfWeek"] = new JsonArray(day), ["firstDayOfWeek"] = "monday" },
            ["range"] = range,
        };
    }

    /// <summary>A calendar with one series in it (its master, its occurrences worked out from the pattern, with moved and
    /// cancelled dates), a one-off, free/busy that's always free, the directory, and every write recorded.</summary>
    private sealed class Graph : IGraph
    {
        public JsonObject Master { get; set; } = new()
        {
            ["id"] = "m-1", ["subject"] = "Alex and Dan catch-up", ["type"] = "seriesMaster", ["isOrganizer"] = true,
            ["organizer"] = new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Alex Smith", ["address"] = Make.Me } },
            ["start"] = new JsonObject { ["dateTime"] = "2026-10-15T12:00:00.0000000", ["timeZone"] = "GMT Standard Time" },
            ["end"] = new JsonObject { ["dateTime"] = "2026-10-15T12:50:00.0000000", ["timeZone"] = "GMT Standard Time" },
            ["recurrence"] = Recurrence("weekly", 2, "thursday", "2026-10-15"),
            ["attendees"] = new JsonArray(
                new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Alex Smith", ["address"] = Make.Me }, ["type"] = "required" },
                new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Dan Clark", ["address"] = "dan@example.com" }, ["type"] = "required" }),
            ["isOnlineMeeting"] = true, ["onlineMeetingProvider"] = "teamsForBusiness",
            ["onlineMeeting"] = new JsonObject { ["joinUrl"] = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0?context=%7b%7d" },
            ["body"] = new JsonObject { ["contentType"] = "html", ["content"] = TeamsBody },
            ["showAs"] = "busy", ["sensitivity"] = "normal", ["isReminderOn"] = true, ["reminderMinutesBeforeStart"] = 15,
        };

        /// <summary>Dates taken out of the series (cancelled) and dates moved (to a start and end).</summary>
        public HashSet<DateOnly> Cancelled { get; } = [new(2026, 12, 24)];
        public Dictionary<DateOnly, (DateTime Start, DateTime End)> Moved { get; } = new() { [new(2027, 1, 21)] = (new(2027, 1, 21, 13, 0, 0), new(2027, 1, 21, 13, 50, 0)) };

        /// <summary>Events in the calendar view besides the series (others' meetings, a new series found after a lost answer).</summary>
        public List<JsonObject> Others { get; } = [];

        public List<(string Method, string Url, JsonNode? Body)> Calls { get; } = [];
        public Exception? CreateFails { get; set; }
        public Exception? PatchFails { get; set; }
        public JsonObject? Created { get; private set; }

        /// <summary>The transactionId of the series found after a lost answer.</summary>
        public string? Found { get; set; }
        public Dictionary<string, bool> Directory { get; } = new() { ["dan@example.com"] = true };

        /// <summary>The online meetings (1.39.0), by join link: the old series' with its options set, the new one's at the
        /// defaults (as a new Teams meeting is).</summary>
        public Dictionary<string, JsonObject> Meetings { get; } = new()
        {
            [OldJoin] = Options("om-old", OldJoin, presenters: "organizer", lobby: "organizer", recordAuto: true, history: "all"),
            [NewJoin] = Options("om-new", NewJoin, presenters: "everyone", lobby: "organization", recordAuto: false, history: "none"),
        };

        /// <summary>Thrown on reading an online meeting (a 403 when the permission isn't granted).</summary>
        public Exception? MeetingsRefused { get; set; }

        /// <summary>How many reads find nothing for the new meeting before it appears.</summary>
        public int NewMeetingHidden { get; set; }

        /// <summary>Thrown on a meeting-options PATCH; with MeetingPatchLands, after the options were set (an answer lost).</summary>
        public Exception? MeetingPatchFails { get; set; }
        public bool MeetingPatchLands { get; set; }

        /// <summary>1.41.1: options a meeting-options PATCH doesn't keep (Graph answers 200 but the read shows the old value).</summary>
        public HashSet<string> PatchIgnores { get; } = [];

        /// <summary>1.41.1: what else a meeting-options PATCH changes on the meeting (a reset the PATCH itself causes).</summary>
        public Action<JsonObject>? PatchSideEffect { get; set; }

        /// <summary>1.41.1: thrown on reading an online meeting once a meeting-options PATCH has gone (the read back refused).</summary>
        public Exception? ReadBackRefused { get; set; }

        /// <summary>The headers each online-meeting read was sent with.</summary>
        public List<IReadOnlyDictionary<string, string>?> MeetingReadHeaders { get; } = [];

        private bool meetingPatched;

        public IEnumerable<JsonObject> Writes => Calls.Where(c => c.Method != "GET" && !c.Url.Contains("getSchedule")).Select(c => (JsonObject)c.Body!);

        private static Dictionary<string, string> Query(string url) =>
            url[(url.IndexOf('?') + 1)..].Split('&').Select(p => p.Split('=', 2)).ToDictionary(p => p[0], p => Uri.UnescapeDataString(p.Length > 1 ? p[1] : ""));

        private static JsonObject When(DateTime t) => new() { ["dateTime"] = PyTime.Strftime(t, "%Y-%m-%dT%H:%M:%S.0000000"), ["timeZone"] = "GMT Standard Time" };

        private IEnumerable<JsonObject> Occurrences(DateTime from, DateTime to)
        {
            var r = MailTriage.Recurrence.Read(Master["recurrence"])!;
            var (start, end) = InviteTriage.Times(Master);
            foreach (var d in r.Dates(DateOnly.FromDateTime(to)))
            {
                var s = d.ToDateTime(TimeOnly.MinValue) + start.TimeOfDay;
                if (s < from || s >= to || Cancelled.Contains(d))
                    continue;
                var moved = Moved.TryGetValue(d, out var m);
                yield return new JsonObject
                {
                    ["id"] = $"occ-{PyTime.Iso(d)}", ["subject"] = Master["subject"]!.GetValue<string>(), ["type"] = moved ? "exception" : "occurrence",
                    ["seriesMasterId"] = "m-1", ["isOrganizer"] = true, ["showAs"] = "busy",
                    ["originalStart"] = PyTime.Strftime(s, "%Y-%m-%dT%H:%M:%SZ"),   // GMT in winter
                    ["start"] = When(moved ? m.Start : s), ["end"] = When(moved ? m.End : s + (end - start)),
                };
            }
        }

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add(("GET", url, null));
            var q = Query(url);
            DateTime At(string key) => DateTime.Parse(q[key].TrimEnd('Z'), CultureInfo.InvariantCulture);
            if (url.StartsWith("/me/events/m-1/instances", StringComparison.Ordinal))
                return Occurrences(At("startDateTime"), At("endDateTime")).ToList();
            if (url.StartsWith("/me/events/", StringComparison.Ordinal))
                return [];
            if (url.StartsWith("/me/calendarView", StringComparison.Ordinal))
                return [.. Occurrences(At("startDateTime"), At("endDateTime")), .. Others.Select(o => (JsonObject)o.DeepClone())];
            return [];
        }

        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add((method, url, body?.DeepClone()));
            if (url.Contains("getSchedule"))
            {
                var people = new JsonArray();
                foreach (var a in (JsonArray)body!["schedules"]!)
                    people.Add((JsonNode)new JsonObject { ["scheduleId"] = a!.GetValue<string>(), ["scheduleItems"] = new JsonArray() });
                return new JsonObject { ["value"] = people };
            }
            if (method == "GET" && url.StartsWith("/users/", StringComparison.Ordinal))
            {
                var address = Uri.UnescapeDataString(url["/users/".Length..url.IndexOf('?')]);
                return Directory.TryGetValue(address, out var enabled) ? new JsonObject { ["displayName"] = address, ["accountEnabled"] = enabled }
                    : throw new GraphRequestException(HttpStatusCode.NotFound, method, url, "not found");
            }
            if (url.StartsWith("/me/onlineMeetings", StringComparison.Ordinal))
            {
                if (method == "GET")
                {
                    MeetingReadHeaders.Add(headers);
                    if (MeetingsRefused is { } refused)
                        throw refused;
                    if (meetingPatched && ReadBackRefused is { } backRefused)
                        throw backRefused;
                    var filter = Uri.UnescapeDataString(url[(url.IndexOf("$filter=", StringComparison.Ordinal) + "$filter=".Length)..]);
                    Assert.StartsWith("JoinWebUrl eq '", filter);
                    var join = filter["JoinWebUrl eq '".Length..^1];
                    if (join == NewJoin && NewMeetingHidden-- > 0)
                        return new JsonObject { ["value"] = new JsonArray() };
                    return new JsonObject { ["value"] = Meetings.TryGetValue(join, out var m) ? new JsonArray(m.DeepClone()) : new JsonArray() };
                }
                var meeting = Meetings.Values.Single(m => url == $"/me/onlineMeetings/{m.Str("id")}");
                if (MeetingPatchFails is { } fails && !MeetingPatchLands)
                    throw fails;
                foreach (var (k, v) in (JsonObject)body!)
                    if (!PatchIgnores.Contains(k))
                        meeting[k] = v!.DeepClone();
                PatchSideEffect?.Invoke(meeting);
                meetingPatched = true;
                if (MeetingPatchFails is { } lost)
                    throw lost;
                return (JsonObject)meeting.DeepClone();
            }
            var id = url.StartsWith("/me/events/", StringComparison.Ordinal) ? url["/me/events/".Length..].Split('?', '/')[0] : "";
            if (method == "POST" && url == "/me/events")
            {
                if (CreateFails is { } fail)
                    throw fail;
                Created = (JsonObject)body!.DeepClone();
                Created["id"] = "new-1";
                return new JsonObject { ["id"] = "new-1" };
            }
            if (method == "PATCH")
            {
                if (PatchFails is { } fail)
                    throw fail;
                if (id == "m-1")
                    foreach (var (k, v) in (JsonObject)body!)
                        Master[k] = v!.DeepClone();
                return [];
            }
            if (method != "GET")
                return [];
            if (id == "m-1")
                return (JsonObject)Master.DeepClone();
            if (id == "new-1" && Created is not null)
            {
                var back = (JsonObject)Created.DeepClone();
                back["type"] = "seriesMaster";
                back["isOrganizer"] = true;
                if (back.Truthy("isOnlineMeeting"))
                    back["onlineMeeting"] = new JsonObject { ["joinUrl"] = NewJoin };
                return back;
            }
            if (id.StartsWith("occ-", StringComparison.Ordinal))
                return new JsonObject { ["id"] = id, ["type"] = "occurrence", ["seriesMasterId"] = "m-1", ["subject"] = Master["subject"]!.GetValue<string>() };
            if (id == "one-1")
                return new JsonObject { ["id"] = "one-1", ["type"] = "singleInstance", ["subject"] = "Planning", ["isOrganizer"] = true };
            if (id == "found-1")
                return new JsonObject { ["id"] = "found-1", ["transactionId"] = Found };
            throw new GraphRequestException(HttpStatusCode.NotFound, method, url, "not found");
        }
    }

    private const string OldJoin = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_abc%40thread.v2/0?context=%7b%7d";
    private const string NewJoin = "https://teams.microsoft.com/l/meetup-join/19%3ameeting_new";

    private static JsonObject Options(string id, string join, string presenters, string lobby, bool recordAuto, string history) => new()
    {
        ["id"] = id, ["joinWebUrl"] = join, ["meetingOptionsWebUrl"] = $"https://teams.microsoft.com/meetingOptions/?id={id}",
        ["allowedPresenters"] = presenters,
        ["lobbyBypassSettings"] = new JsonObject { ["scope"] = lobby, ["isDialInBypassEnabled"] = false },
        ["allowedLobbyAdmitters"] = "organizerAndCoOrganizersAndPresenters", ["allowMeetingChat"] = "enabled", ["allowTeamworkReactions"] = true,
        ["allowAttendeeToEnableCamera"] = true, ["allowAttendeeToEnableMic"] = true, ["isEntryExitAnnounced"] = false,
        ["allowRecording"] = true, ["allowTranscription"] = true, ["recordAutomatically"] = recordAuto,
        ["allowCopyingAndSharingMeetingContent"] = true, ["allowLiveShare"] = "enabled", ["allowBreakoutRooms"] = true,
        ["allowPowerPointSharing"] = true, ["allowWhiteboard"] = true,
        ["watermarkProtection"] = new JsonObject { ["isEnabledForContentSharing"] = false, ["isEnabledForVideo"] = false },
        ["shareMeetingChatHistoryDefault"] = history, ["allowParticipantsToChangeName"] = false,
    };

    /// <summary>The settings with [series] copy_teams_options on.</summary>
    private void CopyOn() => dir.Settings("sent_invites_file = \"sent-invites.json\"\n" + Make.InviteSettings + Rooms + "\n\n[series]\ncopy_teams_options = true\n");

    private static List<(string Method, string Url, JsonNode? Body)> MeetingCalls(Graph graph) =>
        graph.Calls.Where(c => c.Url.StartsWith("/me/onlineMeetings", StringComparison.Ordinal)).ToList();

    private (int Code, string Out) Run(Graph graph, params string[] args)
    {
        var output = new StringWriter();
        int code;
        using (Clock.Use(new FixedTime(now)))
            code = Cli.Run(["--config", Path.Combine(dir.Path, "config.toml"), .. args],
                new CliHost { Out = output, Err = output, Echo = false, Graph = (_, _) => graph, Sleep = _ => { } });
        return (code, output.ToString().Replace("\r\n", "\n"));
    }

    private static readonly string[] ToFridays = ["series-change", "m-1", "--day", "Fri", "--start", "13:30", "--end", "14:00", "--from", "2027-01-15",
        "--note", "Moving to Fridays from January, as we discussed."];

    private JsonObject? Record(string key = "series-change:m-1") => UnconfirmedWrites.Load(Loaded)[key] as JsonObject;

    // ---- the pattern maths ---------------------------------------------------------------------------------------------

    [Fact]
    public void a_fortnightly_pattern_keeps_its_phase_and_its_end()
    {
        var r = MailTriage.Recurrence.Read(Recurrence("weekly", 2, "thursday", "2026-10-15", "endDate", "2026-12-24"))!;
        Assert.Equal(["2026-10-15", "2026-10-29", "2026-11-12", "2026-11-26", "2026-12-10", "2026-12-24"], r.Dates().Select(PyTime.Iso));
        Assert.Equal(new DateOnly(2026, 12, 10), r.LastOnOrBefore(new DateOnly(2026, 12, 23)));
        Assert.Equal(new DateOnly(2026, 11, 12), r.FirstOnOrAfter(new DateOnly(2026, 11, 1)));
        Assert.Null(r.FirstOnOrAfter(new DateOnly(2026, 12, 25)));
        Assert.True(r.On(new DateOnly(2026, 11, 26)));
        Assert.False(r.On(new DateOnly(2026, 11, 19)));
        Assert.Equal("every 2 weeks, Thursday 12:00-12:50, from Thu 15 Oct 2026, until Thu 24 Dec 2026",
            r.Words(new TimeSpan(12, 0, 0), new TimeSpan(12, 50, 0)));
        var counted = MailTriage.Recurrence.Read(Recurrence("weekly", 1, "tuesday", "2027-01-12", "numbered", "0001-01-01", 3))!;
        Assert.Equal(["2027-01-12", "2027-01-19", "2027-01-26"], counted.Dates().Select(PyTime.Iso));
        Assert.Equal("from Tue 12 Jan 2027, 3 times", counted.RangeWords());
        // Written back whole, as Graph takes it (no endDate on a numbered range).
        Assert.Equal("""{"pattern":{"type":"weekly","interval":1,"daysOfWeek":["tuesday"],"firstDayOfWeek":"monday"},"range":{"type":"numbered","startDate":"2027-01-12","numberOfOccurrences":3,"recurrenceTimeZone":"GMT Standard Time"}}""",
            counted.ToJson().ToJsonString());
    }

    [Fact]
    public void a_two_day_pattern_lists_both_days_and_the_week_starts_on_its_first_day()
    {
        var r = MailTriage.Recurrence.Read(new JsonObject
        {
            ["pattern"] = new JsonObject { ["type"] = "weekly", ["interval"] = 2, ["daysOfWeek"] = new JsonArray("monday", "wednesday"), ["firstDayOfWeek"] = "sunday" },
            ["range"] = new JsonObject { ["type"] = "noEnd", ["startDate"] = "2026-11-04" },
        })!;
        // Starts mid-week on the Wednesday; the next fortnight's Monday and Wednesday follow.
        Assert.Equal(["2026-11-04", "2026-11-16", "2026-11-18", "2026-11-30"], r.Dates(limit: 4).Select(PyTime.Iso));
        Assert.Equal("every 2 weeks, Monday and Wednesday", r.PatternWords());
    }

    [Fact]
    public void repeat_takes_weekly_fortnightly_or_every_n_weeks_with_an_end()
    {
        var first = new DateOnly(2026, 12, 1);
        Assert.Equal(1, Repeat.Weeks("weekly"));
        Assert.Equal(2, Repeat.Weeks("Fortnightly"));
        Assert.Equal(3, Repeat.Weeks("every 3 weeks"));
        Assert.Null(Repeat.Weeks("monthly"));
        var (r, refusal) = Repeat.Parse("fortnightly", null, "4", first, "GMT Standard Time");
        Assert.Null(refusal);
        Assert.Equal(["2026-12-01", "2026-12-15", "2026-12-29", "2027-01-12"], r!.Dates().Select(PyTime.Iso));
        Assert.Equal("every 2 weeks, Tuesday", r.PatternWords());
        Assert.Contains("one, not both", Repeat.Parse("weekly", "2027-01-01", "3", first, "GMT Standard Time").Refusal);
        Assert.Contains("before the first date", Repeat.Parse("weekly", "2026-11-30", null, first, "GMT Standard Time").Refusal);
        Assert.Contains("go with --repeat", Repeat.Parse(null, null, "3", first, "GMT Standard Time").Refusal);
        Assert.Contains("weekly, fortnightly", Repeat.Parse("daily", null, null, first, "GMT Standard Time").Refusal);
        Assert.Equal("noEnd", Repeat.Parse("weekly", null, null, first, "GMT Standard Time").Recurrence!.Range.Type);
    }

    // ---- the Teams block -------------------------------------------------------------------------------------------------

    [Fact]
    public void the_teams_block_is_taken_out_and_an_unrecognised_link_refuses()
    {
        var cleaned = TeamsBlock.Remove(TeamsBody, html: true)!;
        Assert.Contains("Agenda: how it's going", cleaned);
        Assert.DoesNotContain("teams.microsoft.com", cleaned);
        Assert.DoesNotContain(TeamsRule, cleaned);
        Assert.Equal("No Teams here.", TeamsBlock.Remove("No Teams here.", html: false));
        var plain = "Agenda\n\n" + TeamsRule + "\nMicrosoft Teams meeting\nJoin: https://teams.microsoft.com/l/meetup-join/abc\n" + TeamsRule + "\nAfter";
        var plainCleaned = TeamsBlock.Remove(plain, html: false)!;
        Assert.Contains("Agenda", plainCleaned);
        Assert.Contains("After", plainCleaned);
        Assert.False(TeamsBlock.HasJoinLink(plainCleaned));
        // A link with no block around it can't be left behind safely.
        Assert.Null(TeamsBlock.Remove("<p>Join at https://teams.microsoft.com/l/meetup-join/abc</p>", html: true));
    }

    // ---- series ----------------------------------------------------------------------------------------------------------

    [Fact]
    public void series_shows_the_pattern_and_what_has_moved_or_gone_and_an_occurrence_finds_its_master()
    {
        var graph = new Graph();
        var (code, output) = Run(graph, "series", "occ-2026-12-10");
        Assert.Equal(0, code);
        Assert.Contains("\"Alex and Dan catch-up\" (you organise it)", output);
        Assert.Contains("  Pattern   every 2 weeks, Thursday 12:00-12:50, from Thu 15 Oct 2026, no end", output);
        Assert.Contains("Dan Clark", output);
        Assert.Contains("Thu 24 Dec  CANCELLED", output);
        Assert.Contains("Thu 21 Jan  moved to Thu 21 Jan 13:00-13:50", output);
        Assert.Empty(graph.Writes);

        var (json, jsonOut) = Run(graph, "series", "m-1", "--json");
        Assert.Equal(0, json);
        var parsed = JsonNode.Parse(jsonOut)!;
        Assert.True(parsed["has_history"]!.GetValue<bool>());
        Assert.Equal("19:meeting_abc@thread.v2", parsed["chat_id"]!.GetValue<string>());   // for a post in the old chat
        Assert.StartsWith("https://teams.microsoft.com/l/meetup-join/", parsed["join_url"]!.GetValue<string>());
        Assert.Null(SeriesRead.ChatId("https://teams.microsoft.com/meet/123456?p=abc"));
        Assert.Equal("cancelled", parsed["dates"]!.AsArray().First(d => d!["date"]!.GetValue<string>() == "2026-12-24")!["state"]!.GetValue<string>());
    }

    [Fact]
    public void series_find_lists_matching_series_and_a_one_off_is_refused()
    {
        var graph = new Graph();
        var (code, output) = Run(graph, "series", "--find", "dan");
        Assert.Equal(0, code);
        Assert.Contains("Alex and Dan catch-up", output);
        Assert.Contains("m-1", output);
        var (one, oneOut) = Run(graph, "series-change", "one-1", "--start", "10:00");
        Assert.Equal(2, one);
        Assert.Contains("is a one-off, not a series", oneOut);
        Assert.Empty(graph.Writes);
    }

    // ---- series-change ---------------------------------------------------------------------------------------------------

    [Fact]
    public void the_preview_says_both_writes_what_is_kept_and_lost_and_checks_the_dates_writing_nothing()
    {
        var graph = new Graph();
        var (code, output) = Run(graph, [.. ToFridays, "--end-old-after", "2026-12-10"]);
        Assert.Equal(0, code);
        Assert.Contains("Would change \"Alex and Dan catch-up\" (you organise it; Dan Clark; a Teams meeting)", output);
        Assert.Contains("  Becomes   every 2 weeks, Friday 13:30-14:00, from Fri 15 Jan 2027, no end", output);
        Assert.Contains("1) a new series from Fri 15 Jan: Dan Clark gets an invitation", output);
        Assert.Contains("2) the current series ends after Thu 10 Dec: Dan Clark gets an update; Thu 07 Jan onwards goes", output);
        Assert.Contains("  Kept      everything up to Thu 10 Dec, as it is", output);
        Assert.Contains("Thu 24 Dec (already cancelled: not carried over unless --recancel)", output);
        Assert.Contains("Thu 21 Jan (moved to", output);
        Assert.Contains("a NEW Teams meeting", output);
        Assert.Contains("  Note      at the top of the new invitation: \"Moving to Fridays from January, as we discussed.\"", output);
        Assert.Contains("Fri 15 Jan 13:30  clear", output);
        Assert.Contains("  Instead   from Fri ", output);
        Assert.Contains("Nothing changed. Run again with --yes to make both writes.", output);
        Assert.Empty(graph.Writes);
        Assert.Null(Record());
    }

    [Fact]
    public void yes_creates_the_new_series_first_then_ends_the_old_one_on_its_last_held_date()
    {
        var graph = new Graph();
        // The day before the new start falls in a fortnight whose Thursday (7 Jan) is kept; --end-old-after 24 Dec would
        // land on a cancelled date, so the end goes back to 10 Dec.
        var (code, output) = Run(graph, [.. ToFridays, "--end-old-after", "2026-12-24", "--yes"]);
        Assert.Equal(0, code);
        var writes = graph.Calls.Where(c => c.Method is "POST" or "PATCH" && !c.Url.Contains("getSchedule")).ToList();
        Assert.Equal([("POST", "/me/events"), ("PATCH", "/me/events/m-1")], writes.Select(w => (w.Method, w.Url)));

        var created = graph.Created!;
        Assert.Equal("Alex and Dan catch-up", created.Str("subject"));
        Assert.Equal("2027-01-15T13:30:00", created.Get("start").Str("dateTime"));
        Assert.Equal("2027-01-15T14:00:00", created.Get("end").Str("dateTime"));
        Assert.Equal(["dan@example.com"], created.Get("attendees").Objects().Select(InviteTriage.Address));
        Assert.True(created.Truthy("isOnlineMeeting"));
        Assert.Equal(["friday"], created.Get("recurrence").Get("pattern").Get("daysOfWeek").Strings());
        Assert.Equal(2, created.Get("recurrence").Get("pattern")!["interval"]!.GetValue<int>());
        Assert.Matches("^[0-9a-f-]{36}$", created.Str("transactionId"));
        var content = created.Get("body").Str("content")!;
        Assert.DoesNotContain("meeting_abc", content);
        Assert.True(content.IndexOf("Moving to Fridays", StringComparison.Ordinal) < content.IndexOf("Agenda", StringComparison.Ordinal));

        var patch = (JsonObject)writes[1].Body!;
        Assert.Equal(["recurrence"], patch.Select(kv => kv.Key));
        Assert.Equal("endDate", patch.Get("recurrence").Get("range").Str("type"));
        Assert.Equal("2026-12-10", patch.Get("recurrence").Get("range").Str("endDate"));
        Assert.Equal("2026-10-15", patch.Get("recurrence").Get("range").Str("startDate"));
        Assert.Equal(["thursday"], patch.Get("recurrence").Get("pattern").Get("daysOfWeek").Strings());

        Assert.Contains("1) New series", output);
        Assert.Contains("Teams  a new meeting: https://teams.microsoft.com/l/meetup-join/19%3ameeting_new", output);
        Assert.Contains("2) Old series ended after Thu 10 Dec", output);
        Assert.Null(Record());
        var deleted = File.ReadAllText(Loaded.DeletedFile);
        Assert.Contains("Series changed by hand", deleted);

        // The same command again: the old series ends before the new start, so there's nothing left to change.
        var (again, againOut) = Run(graph, [.. ToFridays, "--end-old-after", "2026-12-24", "--yes"]);
        Assert.Equal(2, again);
        Assert.Contains("already ends Thu 10 Dec 2026", againOut);
        Assert.Single(graph.Calls, c => c.Method == "POST" && c.Url == "/me/events");
    }

    [Fact]
    public void a_lost_step_one_is_never_resent_blind_and_again_reuses_its_transaction_id()
    {
        var graph = new Graph { CreateFails = new GraphDeliveryUnknownException("POST", "/me/events", HttpStatusCode.GatewayTimeout, "lost") };
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(1, code);
        Assert.Contains("MAY HAVE GONE", output);
        Assert.DoesNotContain(graph.Calls, c => c.Method == "PATCH");
        Assert.Equal("unconfirmed", Record().Str("step1"));
        var tx = ((JsonObject)graph.Calls.Single(c => c.Method == "POST" && c.Url == "/me/events").Body!).Str("transactionId");

        // Not found in the calendar: --yes alone sends nothing.
        graph.CreateFails = null;
        var (skip, skipOut) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(1, skip);
        Assert.Contains("--again --yes", skipOut);
        Assert.Single(graph.Calls, c => c.Method == "POST" && c.Url == "/me/events");

        // --again: once more, with the same transactionId, then step 2.
        var (again, _) = Run(graph, [.. ToFridays, "--again", "--yes"]);
        Assert.Equal(0, again);
        var posts = graph.Calls.Where(c => c.Method == "POST" && c.Url == "/me/events").ToList();
        Assert.Equal(2, posts.Count);
        Assert.Equal(tx, ((JsonObject)posts[1].Body!).Str("transactionId"));
        Assert.Single(graph.Calls, c => c.Method == "PATCH");
        Assert.Null(Record());
    }

    [Fact]
    public void a_lost_step_one_found_in_the_calendar_is_taken_as_done_and_only_step_two_goes()
    {
        var graph = new Graph { CreateFails = new GraphDeliveryUnknownException("POST", "/me/events", HttpStatusCode.BadGateway, "lost") };
        Assert.Equal(1, Run(graph, [.. ToFridays, "--yes"]).Code);
        var tx = ((JsonObject)graph.Calls.Single(c => c.Method == "POST").Body!).Str("transactionId");
        graph.CreateFails = null;
        // It went after all: its first occurrence is in the calendar, in another series whose master has the transactionId.
        graph.Others.Add(new JsonObject
        {
            ["id"] = "found-occ", ["subject"] = "Alex and Dan catch-up", ["type"] = "occurrence", ["seriesMasterId"] = "found-1", ["isOrganizer"] = true,
            ["start"] = new JsonObject { ["dateTime"] = "2027-01-15T13:30:00.0000000" }, ["end"] = new JsonObject { ["dateTime"] = "2027-01-15T14:00:00.0000000" },
        });
        graph.Found = tx;
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.Contains("New series already made (found-1)", output);
        Assert.Single(graph.Calls, c => c.Method == "POST" && c.Url == "/me/events");
        Assert.Single(graph.Calls, c => c.Method == "PATCH" && c.Url == "/me/events/m-1");
    }

    [Fact]
    public void a_refused_step_two_leaves_the_overlap_said_and_the_same_command_sends_only_step_two()
    {
        var graph = new Graph { PatchFails = new GraphRequestException(HttpStatusCode.BadRequest, "PATCH", "/me/events/m-1", "bad range") };
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(1, code);
        Assert.Contains("BOTH series are in the calendar", output);
        Assert.StartsWith("refused", Record().Str("step2"));
        Assert.Equal("new-1", Record().Str("new_id"));

        graph.PatchFails = null;
        var (again, againOut) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, again);
        Assert.Contains("New series already made (new-1)", againOut);
        Assert.Single(graph.Calls, c => c.Method == "POST" && c.Url == "/me/events");
        Assert.Equal(2, graph.Calls.Count(c => c.Method == "PATCH"));
        Assert.Null(Record());
    }

    [Fact]
    public void a_series_you_dont_organise_or_one_with_history_changed_whole_is_refused()
    {
        var graph = new Graph();
        Assert.Equal(2, Run(graph, "series-change", "m-1", "--whole", "--start", "13:00").Code);
        graph.Master["isOrganizer"] = false;
        graph.Master["organizer"] = new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Dan Clark", ["address"] = "dan@example.com" } };
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(2, code);
        Assert.Contains("Dan Clark", output);
        var (end, _) = Run(graph, "series-end", "m-1", "--after", "2027-01-31", "--yes");
        Assert.Equal(2, end);
        Assert.Empty(graph.Writes);
    }

    [Fact]
    public void someone_who_has_left_stops_the_change()
    {
        var graph = new Graph();
        graph.Directory.Clear();
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(2, code);
        Assert.Contains("the directory can't find them", output);
        Assert.Empty(graph.Writes);
    }

    [Fact]
    public void whole_changes_a_series_that_has_not_started_in_place_and_says_which_exceptions_reset()
    {
        var graph = new Graph();
        graph.Master["start"] = new JsonObject { ["dateTime"] = "2027-01-12T19:00:00.0000000", ["timeZone"] = "GMT Standard Time" };
        graph.Master["end"] = new JsonObject { ["dateTime"] = "2027-01-12T19:30:00.0000000", ["timeZone"] = "GMT Standard Time" };
        graph.Master["recurrence"] = Recurrence("weekly", 1, "tuesday", "2027-01-12", "numbered", null, 4);
        graph.Cancelled.Clear();
        graph.Cancelled.Add(new DateOnly(2027, 1, 26));
        graph.Moved.Clear();
        var (preview, previewOut) = Run(graph, "series-change", "m-1", "--whole", "--start", "19:30", "--end", "20:00");
        Assert.Equal(0, preview);
        Assert.Contains("  Becomes   every week, Tuesday 19:30-20:00, from Tue 12 Jan 2027, 4 times", previewOut);
        Assert.Contains("Tue 26 Jan (cancelled: COMES BACK)", previewOut);
        Assert.Empty(graph.Writes);

        var (code, _) = Run(graph, "series-change", "m-1", "--whole", "--start", "19:30", "--end", "20:00", "--yes");
        Assert.Equal(0, code);
        var patch = (JsonObject)graph.Calls.Single(c => c.Method == "PATCH").Body!;
        Assert.Equal("2027-01-12T19:30:00", patch.Get("start").Str("dateTime"));
        Assert.Equal(4, patch.Get("recurrence").Get("range")!["numberOfOccurrences"]!.GetValue<int>());
        Assert.DoesNotContain(graph.Calls, c => c.Method == "POST" && c.Url == "/me/events");
    }

    [Fact]
    public void a_journal_run_writes_nothing()
    {
        var graph = new Graph();
        var (code, _) = Run(graph, ["--writes", "journal", .. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.Empty(graph.Writes);
    }

    // ---- the Teams meeting options (1.39.0) ---------------------------------------------------------------------------------

    [Fact]
    public void with_copy_teams_options_on_the_preview_lists_them_and_yes_copies_only_the_differences_between_the_steps()
    {
        CopyOn();
        var graph = new Graph { NewMeetingHidden = 2 };   // the new meeting takes a moment to appear
        var (preview, previewOut) = Run(graph, ToFridays);
        Assert.Equal(0, preview);
        Assert.Contains("Meeting options copied from the old meeting after step 1", previewOut);
        Assert.Contains("who can present: organizer", previewOut);
        Assert.Contains("record automatically: on", previewOut);
        Assert.Contains("Not copyable (Graph can't set them): chat history shared with people added later: all", previewOut);
        Assert.DoesNotContain("start at the defaults", previewOut);
        Assert.Empty(graph.Writes);

        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        var writes = graph.Calls.Where(c => c.Method is "POST" or "PATCH" && !c.Url.Contains("getSchedule")).Select(c => (c.Method, c.Url)).ToList();
        Assert.Equal([("POST", "/me/events"), ("PATCH", "/me/onlineMeetings/om-new"), ("PATCH", "/me/events/m-1")], writes);
        // Only what differs: presenters, the lobby and recording automatically; nothing the new meeting already has.
        var patch = (JsonObject)graph.Calls.Single(c => c.Url == "/me/onlineMeetings/om-new").Body!;
        Assert.Equal(["allowedPresenters", "lobbyBypassSettings", "recordAutomatically"], patch.Select(kv => kv.Key));
        Assert.Equal("organizer", patch.Str("allowedPresenters"));
        Assert.Equal("organizer", patch.Get("lobbyBypassSettings").Str("scope"));
        Assert.True(patch["recordAutomatically"]!.GetValue<bool>());
        // Found by its join link, URL-encoded inside the quotes, after two reads that found nothing; then read back once
        // (1.41.1), as nothing differed.
        Assert.Equal(4, graph.Calls.Count(c => c.Method == "GET" && c.Url.StartsWith("/me/onlineMeetings?$filter=", StringComparison.Ordinal)
            && c.Url.Contains("meeting_new", StringComparison.Ordinal) && !c.Url.Contains(' ', StringComparison.Ordinal)));
        Assert.Contains("Teams options copied from the old meeting: who can present: organizer; who bypasses the lobby: scope organizer, dial-in bypass off; record automatically: on", output);
        Assert.Contains("Not copyable (Graph can't set them): chat history shared with people added later: all", output);
        Assert.Contains("2) Old series ended after", output);
        Assert.Null(Record());
        Assert.Contains("Teams meeting options copied", File.ReadAllText(Loaded.DeletedFile));    }

    [Fact]
    public void a_new_meeting_that_already_has_the_options_gets_no_patch()
    {
        CopyOn();
        var graph = new Graph();
        foreach (var key in new[] { "allowedPresenters", "lobbyBypassSettings", "recordAutomatically", "shareMeetingChatHistoryDefault" })
            graph.Meetings[NewJoin][key] = graph.Meetings[OldJoin][key]!.DeepClone();
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.DoesNotContain(graph.Calls, c => c.Method == "PATCH" && c.Url.StartsWith("/me/onlineMeetings", StringComparison.Ordinal));
        Assert.Contains("the new meeting already has the old one's (nothing to copy)", output);
        Assert.DoesNotContain("Not copyable", output);
        Assert.Null(Record());
    }

    [Fact]
    public void a_refused_permission_still_makes_the_change_and_says_what_to_set_by_hand()
    {
        CopyOn();
        var graph = new Graph { MeetingsRefused = new GraphRequestException(HttpStatusCode.Forbidden, "GET", "/me/onlineMeetings", "Forbidden") };
        var (preview, previewOut) = Run(graph, ToFridays);
        Assert.Equal(0, preview);
        Assert.Contains("Meeting options can't be copied (reading the old meeting: 403", previewOut);
        Assert.Contains("the change still goes ahead", previewOut);

        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.Contains("Teams options NOT copied (reading the old meeting: 403", output);
        Assert.Contains("set them by hand", output);
        Assert.Contains("2) Old series ended after", output);
        Assert.Single(graph.Calls, c => c.Method == "POST" && c.Url == "/me/events");
        Assert.Single(graph.Calls, c => c.Method == "PATCH" && c.Url == "/me/events/m-1");
        Assert.DoesNotContain(graph.Calls, c => c.Method == "PATCH" && c.Url.StartsWith("/me/onlineMeetings", StringComparison.Ordinal));
        Assert.Null(Record());
    }

    [Fact]
    public void a_refused_options_patch_lists_the_old_meetings_options_to_set_by_hand()
    {
        CopyOn();
        var graph = new Graph { MeetingPatchFails = new GraphRequestException(HttpStatusCode.Forbidden, "PATCH", "/me/onlineMeetings/om-new", "Forbidden") };
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.Contains("Teams options NOT copied (Microsoft refused them: 403", output);
        Assert.Contains("https://teams.microsoft.com/meetingOptions/?id=om-new", output);
        Assert.Contains("     record automatically: on", output);
        Assert.Contains("     chat history shared with people added later: all", output);
        Assert.Single(graph.Calls, c => c.Method == "PATCH" && c.Url == "/me/events/m-1");
        Assert.Null(Record());
    }

    [Fact]
    public void with_the_setting_off_or_no_copy_options_or_whole_there_is_no_online_meetings_call()
    {
        var graph = new Graph();
        var (preview, previewOut) = Run(graph, ToFridays);
        Assert.Equal(0, preview);
        Assert.Contains("Meeting options (lobby, recording, transcription) start at the defaults (copy_teams_options is off): set them in Teams", previewOut);
        Assert.Equal(0, Run(graph, [.. ToFridays, "--yes"]).Code);
        Assert.Empty(MeetingCalls(graph));

        CopyOn();
        var flagged = new Graph();
        var (flag, flagOut) = Run(flagged, [.. ToFridays, "--no-copy-options"]);
        Assert.Equal(0, flag);
        Assert.Contains("start at the defaults (--no-copy-options): set them in Teams", flagOut);
        Assert.Equal(0, Run(flagged, [.. ToFridays, "--no-copy-options", "--yes"]).Code);
        Assert.Empty(MeetingCalls(flagged));

        // --whole keeps the same Teams meeting: nothing to copy.
        var whole = new Graph();
        whole.Master["start"] = new JsonObject { ["dateTime"] = "2027-01-12T19:00:00.0000000", ["timeZone"] = "GMT Standard Time" };
        whole.Master["end"] = new JsonObject { ["dateTime"] = "2027-01-12T19:30:00.0000000", ["timeZone"] = "GMT Standard Time" };
        whole.Master["recurrence"] = Recurrence("weekly", 1, "tuesday", "2027-01-12");
        whole.Cancelled.Clear();
        whole.Moved.Clear();
        Assert.Equal(0, Run(whole, "series-change", "m-1", "--whole", "--start", "19:30", "--end", "20:00", "--yes").Code);
        Assert.Empty(MeetingCalls(whole));
    }

    [Fact]
    public void a_lost_options_answer_is_settled_by_reading_the_new_meeting_and_sending_only_what_still_differs()
    {
        CopyOn();
        var graph = new Graph { MeetingPatchFails = new GraphDeliveryUnknownException("PATCH", "/me/onlineMeetings/om-new", HttpStatusCode.GatewayTimeout, "lost") };
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);   // the series change itself went: step 2 isn't held up
        Assert.Contains("Teams options: MAY HAVE GONE", output);
        Assert.Contains("2) Old series ended after", output);
        Assert.Contains("Run the same command again", output);
        Assert.Equal("unconfirmed", Record().Str("options"));
        Assert.Equal("done", Record().Str("step2"));
        Assert.Single(graph.Calls, c => c.Method == "PATCH" && c.Url == "/me/onlineMeetings/om-new");

        // The same command: both steps went; the new meeting is read again and what still differs is shown, not sent.
        graph.MeetingPatchFails = null;
        graph.Meetings[NewJoin]["recordAutomatically"] = true;   // say one of the three landed after all
        var (preview, previewOut) = Run(graph, ToFridays);
        Assert.Equal(0, preview);
        Assert.Contains("The Teams options copy's answer was lost.", previewOut);
        Assert.Contains("Still different: who can present: organizer; who bypasses the lobby: scope organizer, dial-in bypass off.", previewOut);
        Assert.Single(graph.Calls, c => c.Method == "PATCH" && c.Url == "/me/onlineMeetings/om-new");

        // --yes sends only those two, and the record goes.
        var (again, againOut) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, again);
        var patches = graph.Calls.Where(c => c.Method == "PATCH" && c.Url == "/me/onlineMeetings/om-new").ToList();
        Assert.Equal(2, patches.Count);
        Assert.Equal(["allowedPresenters", "lobbyBypassSettings"], ((JsonObject)patches[1].Body!).Select(kv => kv.Key));
        Assert.Contains("Teams options copied from the old meeting", againOut);
        Assert.Single(graph.Calls, c => c.Method == "POST" && c.Url == "/me/events");
        Assert.Single(graph.Calls, c => c.Method == "PATCH" && c.Url == "/me/events/m-1");
        Assert.Null(Record());
    }

    [Fact]
    public void a_lost_options_answer_that_landed_is_cleared_without_sending()
    {
        CopyOn();
        var graph = new Graph
        {
            MeetingPatchFails = new GraphDeliveryUnknownException("PATCH", "/me/onlineMeetings/om-new", HttpStatusCode.BadGateway, "lost"),
            MeetingPatchLands = true,
        };
        Assert.Equal(0, Run(graph, [.. ToFridays, "--yes"]).Code);
        Assert.Equal("unconfirmed", Record().Str("options"));
        graph.MeetingPatchFails = null;
        var (code, output) = Run(graph, ToFridays);
        Assert.Equal(0, code);
        Assert.Contains("It landed", output);
        Assert.Null(Record());
        Assert.Single(graph.Calls, c => c.Method == "PATCH" && c.Url == "/me/onlineMeetings/om-new");
    }

    [Fact]
    public void the_series_setting_is_read_strictly_and_sign_in_asks_for_the_permission_only_when_it_is_on()
    {
        Assert.Empty(Cli.OptionalSignInScopes(Loaded));
        Assert.False(Loaded.Series.CopyTeamsOptions);
        CopyOn();
        Assert.True(Loaded.Series.CopyTeamsOptions);
        Assert.Equal(["OnlineMeetings.ReadWrite"], Cli.OptionalSignInScopes(Loaded).Single());
        var bad = Assert.Throws<SettingsException>(() => dir.Settings(Make.InviteSettings + "\n[series]\ncopy_teams_option = true\n"));
        Assert.Contains("it takes copy_teams_options", bad.Message);
        Assert.Throws<SettingsException>(() => dir.Settings(Make.InviteSettings + "\n[series]\ncopy_teams_options = \"yes\"\n"));
    }

    [Fact]
    public void the_door_patches_only_meeting_options()
    {
        var graph = new Graph();
        var door = WriteDoor.For(WriteMode.Live, graph);
        Assert.Throws<InvalidOperationException>(() => door.Calendar.PatchMeetingOptions("om-new", new JsonObject { ["subject"] = "renamed" }));
        Assert.Throws<InvalidOperationException>(() => door.Calendar.PatchMeetingOptions("om-new", new JsonObject { ["participants"] = new JsonObject() }));
        Assert.Throws<InvalidOperationException>(() => door.Calendar.PatchMeetingOptions("om-new", []));
        Assert.Empty(graph.Writes);
        var journal = WriteDoor.Journaling();
        journal.Calendar.PatchMeetingOptions("om-new", new JsonObject { ["recordAutomatically"] = true });
        Assert.Equal("""PATCH /me/onlineMeetings/om-new {"recordAutomatically": true}""", journal.Journal.Single().Text);
    }

    // ---- the spoken language and the read back (1.41.1) ------------------------------------------------------------------

    /// <summary>The PATCH bodies sent to the new meeting.</summary>
    private static List<JsonObject> MeetingPatches(Graph graph) =>
        graph.Calls.Where(c => c.Method == "PATCH" && c.Url == "/me/onlineMeetings/om-new").Select(c => (JsonObject)c.Body!).ToList();

    private static int ReadsOfTheNewMeeting(Graph graph) =>
        graph.Calls.Count(c => c.Method == "GET" && c.Url.StartsWith("/me/onlineMeetings?$filter=", StringComparison.Ordinal) && c.Url.Contains("meeting_new", StringComparison.Ordinal));

    [Fact]
    public void the_spoken_language_is_copied_and_the_new_meeting_read_back()
    {
        // 3 Dec 2026: the old meeting in English (UK), the new one with no language (Teams shows English (US)).
        CopyOn();
        var graph = new Graph();
        graph.Meetings[OldJoin]["meetingSpokenLanguageTag"] = "en-gb";
        var (preview, previewOut) = Run(graph, ToFridays);
        Assert.Equal(0, preview);
        Assert.Contains("spoken language (for transcription): en-gb", previewOut);

        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        var patch = Assert.Single(MeetingPatches(graph));
        Assert.Equal(["allowedPresenters", "lobbyBypassSettings", "recordAutomatically", "meetingSpokenLanguageTag"], patch.Select(kv => kv.Key));
        Assert.Equal("en-gb", patch.Str("meetingSpokenLanguageTag"));
        Assert.Contains("spoken language (for transcription): en-gb", output);
        Assert.Contains("Read back: the new meeting has the old one's options.", output);
        Assert.DoesNotContain("STILL DIFFERENT", output);
        // Every read asks for the newer enum members, so a lobby of "invited" isn't read as unknownFutureValue.
        Assert.All(graph.MeetingReadHeaders, h => Assert.Equal("include-unknown-enum-members", h!["Prefer"]));
        Assert.Contains("2) Old series ended after", output);
        Assert.Null(Record());
    }

    [Fact]
    public void a_language_differing_only_in_case_is_not_sent()
    {
        CopyOn();
        var graph = new Graph();
        foreach (var key in new[] { "allowedPresenters", "lobbyBypassSettings", "recordAutomatically", "shareMeetingChatHistoryDefault" })
            graph.Meetings[NewJoin][key] = graph.Meetings[OldJoin][key]!.DeepClone();
        graph.Meetings[OldJoin]["meetingSpokenLanguageTag"] = "en-gb";
        graph.Meetings[NewJoin]["meetingSpokenLanguageTag"] = "en-GB";
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.Empty(MeetingPatches(graph));
        Assert.Contains("the new meeting already has the old one's (nothing to copy)", output);
    }

    [Fact]
    public void an_option_the_patch_did_not_keep_is_reported_on_read_back()
    {
        CopyOn();
        var graph = new Graph();
        graph.Meetings[OldJoin]["meetingSpokenLanguageTag"] = "en-gb";
        graph.PatchIgnores.Add("meetingSpokenLanguageTag");   // Graph answers 200, but the language doesn't change
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.Single(MeetingPatches(graph));   // read back, never sent again
        Assert.Contains("Read back: STILL DIFFERENT on the new meeting: set them by hand in its Meeting options in Teams: https://teams.microsoft.com/meetingOptions/?id=om-new", output);
        Assert.Contains("     spoken language (for transcription): en-gb on the old meeting, the new one reads nothing", output);
        Assert.DoesNotContain("     record automatically", output);
        // Found once before the PATCH, then read back twice (a moment apart) as it still differed.
        Assert.Equal(1 + SeriesCommands.ReadBackTries, ReadsOfTheNewMeeting(graph));
        Assert.Contains("2) Old series ended after", output);
        Assert.Null(Record());   // the copy went: nothing to resume
    }

    [Fact]
    public void a_reset_the_patch_itself_causes_is_reported_on_read_back()
    {
        // Both meetings in English (UK), so the language isn't sent; but say setting recording resets it to English (US).
        CopyOn();
        var graph = new Graph { PatchSideEffect = m => m["meetingSpokenLanguageTag"] = "en-us" };
        graph.Meetings[OldJoin]["meetingSpokenLanguageTag"] = "en-gb";
        graph.Meetings[NewJoin]["meetingSpokenLanguageTag"] = "en-gb";
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.DoesNotContain("meetingSpokenLanguageTag", Assert.Single(MeetingPatches(graph)).Select(kv => kv.Key));
        Assert.Contains("     spoken language (for transcription): en-gb on the old meeting, the new one reads en-us", output);
    }

    [Fact]
    public void a_refused_read_back_says_so_and_the_change_stands()
    {
        CopyOn();
        var graph = new Graph { ReadBackRefused = new GraphRequestException(HttpStatusCode.Forbidden, "GET", "/me/onlineMeetings", "Forbidden") };
        var (code, output) = Run(graph, [.. ToFridays, "--yes"]);
        Assert.Equal(0, code);
        Assert.Contains("Teams options copied from the old meeting", output);
        Assert.Contains("Read back: couldn't read the new meeting (403", output);
        Assert.Contains("2) Old series ended after", output);
        Assert.Null(Record());
    }

    [Fact]
    public void a_value_graph_cannot_name_is_never_sent_and_is_listed_by_hand()
    {
        var old = new JsonObject { ["allowedLobbyAdmitters"] = "unknownFutureValue", ["meetingSpokenLanguageTag"] = "en-gb" };
        var now = new JsonObject { ["allowedLobbyAdmitters"] = "organizerAndCoOrganizersAndPresenters" };
        Assert.Equal(["meetingSpokenLanguageTag"], TeamsOptions.Differences(old, now).Select(kv => kv.Key));
        Assert.Contains("who admits from the lobby: a value Graph can't name (unknownFutureValue)", TeamsOptions.ByHand(old, now));
        Assert.Empty(TeamsOptions.StillDifferent(old, new JsonObject { ["allowedLobbyAdmitters"] = "organizerAndCoOrganizers", ["meetingSpokenLanguageTag"] = "EN-GB" }));
    }

    // ---- series-end ------------------------------------------------------------------------------------------------------

    [Fact]
    public void series_end_patches_only_the_range_and_names_its_undo()
    {
        var graph = new Graph();
        var (preview, previewOut) = Run(graph, "series-end", "m-1", "--after", "2027-01-31");
        Assert.Equal(0, preview);
        Assert.Contains("  Becomes   every 2 weeks, Thursday 12:00-12:50, from Thu 15 Oct 2026, until Thu 21 Jan 2027", previewOut);
        Assert.Contains("Dan Clark", previewOut);
        Assert.Empty(graph.Writes);

        var (code, _) = Run(graph, "series-end", "m-1", "--after", "2027-01-31", "--yes");
        Assert.Equal(0, code);
        var patch = (JsonObject)graph.Calls.Single(c => c.Method == "PATCH").Body!;
        Assert.Equal(["recurrence"], patch.Select(kv => kv.Key));
        Assert.Equal("2027-01-21", patch.Get("recurrence").Get("range").Str("endDate"));
        Assert.Contains("Series changed by hand", File.ReadAllText(Loaded.DeletedFile));

        // Later again (the undo of an end): the dates after the old end come back.
        var (later, laterOut) = Run(graph, "series-end", "m-1", "--after", "2027-02-28");
        Assert.Equal(0, later);
        Assert.Contains("  Back      Thu 04 Feb, Thu 18 Feb", laterOut);
    }

    [Fact]
    public void series_end_never_takes_away_what_has_happened_or_lands_on_a_cancelled_date()
    {
        var graph = new Graph();
        var (code, output) = Run(graph, "series-end", "m-1", "--after", "2026-11-01", "--yes");
        Assert.Equal(2, code);
        Assert.Contains("already happened", output);
        // 24 Dec is cancelled: ending "after 24 Dec" ends on 10 Dec.
        var (end, _) = Run(graph, "series-end", "m-1", "--after", "2026-12-30", "--yes");
        Assert.Equal(0, end);
        Assert.Equal("2026-12-10", ((JsonObject)graph.Calls.Single(c => c.Method == "PATCH").Body!).Get("recurrence").Get("range").Str("endDate"));
    }

    [Fact]
    public void a_lost_series_end_is_recorded_and_not_resent_until_checked()
    {
        var graph = new Graph { PatchFails = new GraphDeliveryUnknownException("PATCH", "/me/events/m-1", HttpStatusCode.BadGateway, "lost") };
        Assert.Equal(1, Run(graph, "series-end", "m-1", "--after", "2027-01-31", "--yes").Code);
        Assert.NotNull(Record("series-end:m-1"));
        graph.PatchFails = null;
        var (code, output) = Run(graph, "series-end", "m-1", "--after", "2027-01-31", "--yes");
        Assert.Equal(1, code);
        Assert.Contains("--again --yes", output);
        Assert.Single(graph.Calls, c => c.Method == "PATCH");
        Assert.Equal(0, Run(graph, "series-end", "m-1", "--after", "2027-01-31", "--again", "--yes").Code);
        Assert.Equal(2, graph.Calls.Count(c => c.Method == "PATCH"));
    }

    // ---- the write door ----------------------------------------------------------------------------------------------------

    [Fact]
    public void the_door_creates_only_series_and_patches_only_times_and_recurrence()
    {
        var graph = new Graph();
        var door = WriteDoor.For(WriteMode.Live, graph);
        Assert.Throws<InvalidOperationException>(() => door.Calendar.CreateSeries(new JsonObject { ["subject"] = "x", ["attendees"] = new JsonArray() }, [], []));
        Assert.Throws<InvalidOperationException>(() => door.Calendar.PatchSeries("m-1", new JsonObject { ["subject"] = "renamed", ["recurrence"] = new JsonObject() }));
        Assert.Throws<InvalidOperationException>(() => door.Calendar.PatchSeries("m-1", new JsonObject { ["start"] = new JsonObject() }));
        // People on the body that weren't asked for are refused, as send-invite refuses them.
        Assert.ThrowsAny<Exception>(() => door.Calendar.CreateSeries(new JsonObject
        {
            ["subject"] = "x", ["recurrence"] = new JsonObject(),
            ["attendees"] = new JsonArray(new JsonObject { ["emailAddress"] = new JsonObject { ["address"] = "eve@example.com" }, ["type"] = "required" }),
        }, ["dan@example.com"], []));
        Assert.Empty(graph.Writes);
    }

    // ---- --repeat ----------------------------------------------------------------------------------------------------------

    [Fact]
    public void send_invite_repeat_sends_one_series_with_its_first_dates_checked()
    {
        var graph = new Graph();
        string[] invite = ["send-invite", "2026-12-08T10:00", "10:30", "Design review", "--to", "dan@example.com", "--repeat", "fortnightly", "--count", "4"];
        var (preview, previewOut) = Run(graph, invite);
        Assert.Equal(0, preview);
        Assert.Contains("  Repeats   every 2 weeks, Tuesday, from Tue 08 Dec 2026, 4 times: a series", previewOut);
        Assert.Contains("  First 4   Tue 08 Dec, Tue 22 Dec, Tue 05 Jan, Tue 19 Jan", previewOut);
        Assert.Contains("Next 4", previewOut);
        Assert.Empty(graph.Writes);

        Assert.Equal(0, Run(graph, [.. invite, "--yes"]).Code);
        var range = graph.Created!.Get("recurrence").Get("range");
        Assert.Equal("numbered", range.Str("type"));
        Assert.Equal("2026-12-08", range.Str("startDate"));
        Assert.Equal(["tuesday"], graph.Created!.Get("recurrence").Get("pattern").Get("daysOfWeek").Strings());
        Assert.Equal(2, Run(graph, [.. invite[..^4], "--count", "3"]).Code);   // --count without --repeat
    }

    [Fact]
    public void hold_repeat_makes_a_recurring_block_with_no_people()
    {
        var graph = new Graph();
        var (code, output) = Run(graph, "hold", "2027-01-12T19:00", "19:30", "Gym", "--repeat", "weekly", "--until", "2027-02-09", "--yes");
        Assert.Equal(0, code);
        Assert.Contains("repeating every week, Tuesday, from Tue 12 Jan 2027, until Tue 09 Feb 2027", output);
        Assert.Empty(graph.Created!.Get("attendees").Objects());
        Assert.Equal("endDate", graph.Created!.Get("recurrence").Get("range").Str("type"));
        Assert.Equal(2, Run(graph, "hold", "2027-01-12T23:00", "2027-01-13T01:00", "Late", "--repeat", "weekly").Code);
    }
}
