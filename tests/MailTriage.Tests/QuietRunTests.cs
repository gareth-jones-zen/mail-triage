using System.Text.Json.Nodes;
using PyCompat;
using static MailTriage.Tests.Make;

namespace MailTriage.Tests;

/// <summary>A mailbox for counting what a run reads: folders by name (their ids can change, as a folder deleted and made
/// again would), the messages in each, and each message read whole. Every call is recorded.</summary>
internal sealed class CountingGraph : IGraph, IGraphCalls
{
    public readonly Dictionary<string, List<JsonObject>> Folders = new(StringComparer.Ordinal) { ["Inbox"] = [], ["Replies"] = [] };
    public readonly Dictionary<string, string> Ids = new(StringComparer.Ordinal) { ["Inbox"] = "id-Inbox", ["Replies"] = "id-Replies" };
    public readonly Dictionary<string, JsonObject> Full = new(StringComparer.Ordinal);
    public readonly List<string> Urls = [];

    public long Calls => Urls.Count;

    public void Add(string folder, JsonObject message, JsonObject full)
    {
        if (!Folders.ContainsKey(folder))
        {
            Folders[folder] = [];
            Ids[folder] = $"id-{folder}";
        }
        Folders[folder].Add(message);
        Full[message.Req("id")] = full;
    }

    public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null)
    {
        Urls.Add(url);
        if (url.StartsWith("/me/mailFolders?", StringComparison.Ordinal))
            return Ids.Select(f => new JsonObject { ["id"] = f.Value, ["displayName"] = f.Key, ["childFolderCount"] = 0 }).ToList();
        if (url.StartsWith("/me/calendarView?", StringComparison.Ordinal))
            return [];
        var id = url.Split('/')[3];
        var folder = Ids.FirstOrDefault(f => f.Value == id).Key
                     ?? throw new M365Graph.GraphRequestException(System.Net.HttpStatusCode.NotFound, "GET", url, "{\"error\":{\"code\":\"ErrorItemNotFound\"}}");
        return Folders[folder].Select(m => (JsonObject)m.DeepClone()).ToList();
    }

    public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null)
    {
        Urls.Add($"{method} {url}");
        var id = url.Split('/')[3].Split('?')[0];
        if (method != "GET")
            return [];
        return Full.TryGetValue(id, out var full) ? (JsonObject)full.DeepClone()
            : throw new M365Graph.GraphRequestException(System.Net.HttpStatusCode.NotFound, method, url, "");
    }

    public int Reads(string id) => Urls.Count(u => u.StartsWith($"GET /me/messages/{id}", StringComparison.Ordinal));
}

/// <summary>1.43.0: a quiet run stops reading the same things again (rec 4 of the performance review): the proposals sweep
/// lists a triage folder from its `since`, a response read once and found to be neither a proposal nor a decline isn't read
/// again, folder ids are looked up once for the watcher; and the done line says how long the run took and how many Graph
/// calls it made (rec 1).</summary>
public sealed class QuietRunTests : IDisposable
{
    private readonly TempDir dir = new();
    private readonly DateTime now = new(2026, 11, 20, 9, 0, 0);
    private readonly CountingGraph graph = new();
    private readonly List<string> log = [];

    public void Dispose() => dir.Dispose();

    /// <summary>The Inbox triaged from 16 Nov, leaving what no rule names (so a reply stays where it is), and a second
    /// proposals folder that isn't triaged.</summary>
    private Settings Config(string extra = "") => dir.Settings(InviteSettings.Replace("[invites]", "[invites]\nproposals_folders = ['Inbox', 'Replies']\naccept_proposals = true")
        + extra + "\n[[folder]]\nname = 'Inbox'\nsince = '2026-11-16'\nunmatched = \"leave\"\n");

    private static JsonObject Utc(string t) => new() { ["dateTime"] = $"{t}:00.0000000", ["timeZone"] = "UTC" };

    private void Reply(string id, string answer, string folder = "Inbox")
    {
        graph.Add(folder, new JsonObject
        {
            ["@odata.type"] = "#microsoft.graph.eventMessageResponse", ["id"] = id, ["internetMessageId"] = $"<{id}@example.com>",
            ["subject"] = $"{answer}: Planning", ["receivedDateTime"] = "2026-11-19T08:00:00Z",
            ["from"] = new JsonObject { ["emailAddress"] = new JsonObject { ["name"] = "Sam Jones", ["address"] = "sam@example.com" } },
            ["bodyPreview"] = "", ["webLink"] = $"https://outlook/{id}",
        }, new JsonObject
        {
            ["id"] = id, ["responseType"] = answer, ["startDateTime"] = Utc("2026-11-25T10:00"), ["endDateTime"] = Utc("2026-11-25T11:00"),
            ["event"] = new JsonObject { ["id"] = "ev1", ["isOrganizer"] = false, ["isCancelled"] = false, ["subject"] = "Planning" },
        });
    }

    private RunReport Run(Settings config, bool dryRun = false, FolderIds? folders = null)
    {
        using (Clock.Use(new FixedTime(now, TimeZoneInfo.Utc)))
            return Triage.Run(config, new Mailbox(graph, WriteDoor.Live(graph).Mail, dryRun) { Folders = folders }, new FakeCalendar([]), dryRun, log.Add);
    }

    [Fact]
    public void the_sweep_lists_a_triage_folder_from_its_since_and_any_other_folder_whole()
    {
        Assert.Equal("2026-11-16", Proposals.Since(Config(), "inbox"));
        Assert.Null(Proposals.Since(Config(), "Replies"));
        Reply("a1", "accepted");
        Reply("r1", "accepted", "Replies");
        Run(Config());
        var sweep = graph.Urls.Where(u => u.Contains("&$top=50&$select=id,internetMessageId,subject,from,receivedDateTime,webLink", StringComparison.Ordinal)
                                          || u.EndsWith("messages?$top=50&$select=id,internetMessageId,subject,from,receivedDateTime,webLink", StringComparison.Ordinal)).ToList();
        Assert.Equal(["/me/mailFolders/id-Inbox/messages?%24filter=receivedDateTime+ge+2026-11-16T00%3A00%3A00Z&$top=50&$select=id,internetMessageId,subject,from,receivedDateTime,webLink",
                      "/me/mailFolders/id-Replies/messages?$top=50&$select=id,internetMessageId,subject,from,receivedDateTime,webLink"], sweep);
    }

    [Fact]
    public void a_reply_read_once_and_found_neither_a_proposal_nor_a_decline_isnt_read_again()
    {
        var config = Config();
        Reply("a1", "accepted");
        Reply("t1", "tentativelyAccepted");
        Reply("d1", "declined");     // someone else's meeting: nothing here acts on it, but a decline is always read again
        Run(config);
        Assert.True(graph.Reads("a1") > 0);
        var raised = StateFiles.LoadObject(config.StateFile, () => []);
        Assert.True(raised.ContainsKey(Proposals.ReadBefore + "<a1@example.com>"));
        Assert.True(raised.ContainsKey(Proposals.ReadBefore + "<t1@example.com>"));
        Assert.False(raised.ContainsKey(Proposals.ReadBefore + "<d1@example.com>"));
        Assert.False(raised.ContainsKey("<a1@example.com>"));           // not raised: nothing was queued
        Assert.Empty(Triage.Queue(config));
        graph.Urls.Clear();
        Run(config);
        Assert.Equal(0, graph.Reads("a1"));                               // neither the folder pass nor the sweep reads it
        Assert.Equal(0, graph.Reads("t1"));
        Assert.True(graph.Reads("d1") > 0);
        Assert.Empty(Triage.Queue(config));
    }

    [Fact]
    public void a_dry_run_remembers_nothing()
    {
        var config = Config();
        Reply("a1", "accepted");
        Run(config, dryRun: true);
        Assert.False(File.Exists(config.StateFile) && StateFiles.LoadObject(config.StateFile, () => []).ContainsKey(Proposals.ReadBefore + "<a1@example.com>"));
        graph.Urls.Clear();
        Run(config, dryRun: true);
        Assert.True(graph.Reads("a1") > 0);
    }

    [Fact]
    public void a_proposal_is_still_judged_and_never_remembered_as_settled()
    {
        Assert.True(Proposals.Settled(new JsonObject { ["responseType"] = "accepted" }));
        Assert.True(Proposals.Settled(new JsonObject { ["responseType"] = "tentativelyAccepted", ["meetingMessageType"] = "meetingTenativelyAccepted" }));
        Assert.False(Proposals.Settled(new JsonObject
        {
            ["responseType"] = "tentativelyAccepted", ["proposedNewTime"] = new JsonObject { ["start"] = Utc("2026-11-26T10:00"), ["end"] = Utc("2026-11-26T11:00") },
        }));
        Assert.False(Proposals.Settled(new JsonObject { ["responseType"] = "declined" }));
        Assert.False(Proposals.Settled(new JsonObject { ["meetingMessageType"] = "meetingDeclined" }));
    }

    [Fact]
    public void folder_ids_are_looked_up_once_for_the_watcher_and_again_when_graph_no_longer_knows_one()
    {
        var config = Config();
        Reply("a1", "accepted");
        Reply("r1", "accepted", "Replies");
        var folders = new FolderIds();
        Run(config, folders: folders);
        Assert.Equal(2, folders.Count);
        var lookups = graph.Urls.Count(u => u.StartsWith("/me/mailFolders?", StringComparison.Ordinal));
        Assert.Equal(2, lookups);                                         // Inbox once (the folder pass and the sweep), Replies once
        graph.Urls.Clear();
        Run(config, folders: folders);
        Assert.DoesNotContain(graph.Urls, u => u.StartsWith("/me/mailFolders?", StringComparison.Ordinal));
        // The Inbox deleted and made again: a new id. The old one is 404; it's looked up again, and the run carries on.
        graph.Ids["Inbox"] = "id-Inbox-2";
        graph.Urls.Clear();
        Reply("a2", "accepted");
        Run(config, folders: folders);
        Assert.Equal(1, graph.Urls.Count(u => u.StartsWith("/me/mailFolders?", StringComparison.Ordinal)));
        Assert.Equal("id-Inbox-2", folders.Get("INBOX"));
        Assert.True(graph.Reads("a2") > 0);
    }

    [Fact]
    public void a_folder_that_isnt_there_still_says_so()
    {
        var mailbox = new Mailbox(graph, WriteDoor.Refusing().Mail);
        Assert.Throws<LookupException>(() => mailbox.InFolder("Nowhere", id => id));
    }

    [Fact]
    public void the_done_line_says_how_long_the_run_took_and_its_graph_calls()
    {
        var config = Config();
        Reply("a1", "accepted");
        using (Clock.Use(new FixedTime(now, TimeZoneInfo.Utc)))
            Cli.RunWith(config, graph, WriteDoor.Refusing(), true, log.Add);
        var done = log[^1];
        Assert.StartsWith("done: 0 deleted, 0 new to review, 0 still waiting from earlier runs, 0 seen before and kept; took ", done);
        Assert.EndsWith($", {graph.Calls} Graph calls", done);
        Assert.Single(log, l => l.StartsWith("done:", StringComparison.Ordinal));
        Assert.Equal("; took 6.2s, 1 Graph call", Cli.Took(TimeSpan.FromSeconds(6.24), 1));
        Assert.Equal("; took 0.0s", Cli.Took(TimeSpan.Zero, null));
    }

    [Fact]
    public void the_done_line_is_timed_awake_and_says_when_the_machine_slept_during_the_run()
    {
        // 1.43.2: on 6 Dec 2026 a run frozen by a weekend's sleep logged "took 127908.8s, 15 Graph calls".
        var config = Config();
        using (Clock.Use(new FixedTime(now, TimeZoneInfo.Utc)))
            Cli.RunWith(config, graph, WriteDoor.Refusing(), true, log.Add,
                timer: () => (TimeSpan.FromSeconds(12.4), new TimeSpan(35, 31, 36)));
        Assert.EndsWith($"; took 12.4s, {graph.Calls} Graph calls, plus 35 h 31 min asleep", log[^1]);

        // No sleep: the line is as it was, to the character.
        log.Clear();
        var before = graph.Calls;
        using (Clock.Use(new FixedTime(now, TimeZoneInfo.Utc)))
            Cli.RunWith(config, graph, WriteDoor.Refusing(), true, log.Add, timer: () => (TimeSpan.FromSeconds(6.24), TimeSpan.Zero));
        Assert.EndsWith($"; took 6.2s, {graph.Calls - before} Graph calls", log[^1]);
        Assert.DoesNotContain("asleep", log[^1]);

        Assert.Equal("; took 12.4s, 15 Graph calls, plus 35 h 31 min asleep", Cli.Took(TimeSpan.FromSeconds(12.4), 15, ", plus 35 h 31 min asleep"));
        Assert.Equal("; took 3.0s, plus 40 s asleep", Cli.Took(TimeSpan.FromSeconds(3), null, WinBackground.AwakeClock.AsleepNote(TimeSpan.FromSeconds(40))));
    }
}

/// <summary>1.43.0: the real Graph's calls are counted, a page at a time, and its notices go to the log.</summary>
public sealed class GraphCountingTests
{
    [Fact]
    public void each_request_and_each_page_counts_and_pages_follow_the_next_link()
    {
        var seen = new List<string>();
        var adapter = new M365GraphAdapter((url, method, body, scopes, headers, policy) =>
        {
            seen.Add($"{method.Method} {url} {string.Join(",", headers?.Values ?? [])}");
            return Task.FromResult(url switch
            {
                "/me/calendarView?x" => new JsonObject
                {
                    ["value"] = new JsonArray(new JsonObject { ["id"] = "1" }, JsonValue.Create(5)), ["@odata.nextLink"] = "https://graph.microsoft.com/v1.0/next",
                },
                "https://graph.microsoft.com/v1.0/next" => new JsonObject { ["value"] = new JsonArray(new JsonObject { ["id"] = "2" }) },
                _ => new JsonObject { ["ok"] = true },
            });
        }, null);
        var items = adapter.Pages("/me/calendarView?x", ["Calendars.Read"], new Dictionary<string, string> { ["Prefer"] = "tz" }).ToList();
        Assert.Equal(["1", "2"], items.Select(i => i.Req("id")));     // a value that isn't an object skipped, as before
        Assert.Equal(["GET /me/calendarView?x tz", "GET https://graph.microsoft.com/v1.0/next tz"], seen);
        Assert.Equal(2, adapter.Calls);
        adapter.Request("/me");
        adapter.RequestOnce("/me/events", "POST", new JsonObject());
        Assert.Equal(4, adapter.Calls);
    }

    [Fact]
    public void graph_notices_go_to_the_log_file_and_standard_error()
    {
        using var dir = new TempDir();
        var settings = dir.Settings("log_file = \"run.log\"\n[[folder]]\nname = \"x\"\n");
        var err = new StringWriter();
        M365GraphAdapter.GraphLog(settings, err)("Graph retry 1 in 5s: GET /me/calendarView");
        Assert.EndsWith("  graph: Graph retry 1 in 5s: GET /me/calendarView", File.ReadAllText(settings.LogFile).TrimEnd());
        Assert.Equal("Graph retry 1 in 5s: GET /me/calendarView", err.ToString().TrimEnd());
        Assert.NotNull(M365GraphAdapter.Create(settings, false, M365GraphAdapter.GraphLog(settings)).Options.Log);
    }
}
