using System.Text.Json.Nodes;
using PyCompat;
using WinBackground;

namespace MailTriage.Tests;

/// <summary>1.45.0: right-hand's pause and the outbound guard before a run's own writes. Paused, a run writes nothing
/// and leaves each email for a later run, counting each held write once in the pause/held item; after the pause, the
/// quiet writes (delete, file) are made and a forward is raised in the queue instead of sent, whether the pause held it
/// or the email arrived during the pause. Fictional names and terms only: "Bluebell" is the need-to-know term, "code
/// name A" its alias. "Now" is Tue 10 Nov 2026 09:00 (UTC is local); the emails arrived at 08:00.</summary>
[Collection("Checks.Gh")]   // Triage.Run sets the static Checks.Graph
public sealed class RunGateTests : IDisposable
{
    public const string Term = "Bluebell";
    public const string OwnerTier = "[[term]]\nalias = \"code name A\"\nterm = \"Bluebell\"\nheard = [\"blue bell\"]\nwhy = \"a test term\"\n";

    private const string Gates = "pause_file = \"pause.json\"\njournal_file = \"journal.jsonl\"\norg_domains = [\"example.com\"]\nforwarded_file = \"forwarded.json\"\n";

    private static string Text(string comment = "FYI - for the team.", string to = "team@example.com") =>
        Gates + TriageBase.SettingsText.Replace("[[flow_check]]", $"""
            [[rule]]
            name = "Supplier notices"
            sender = 'maintenance@supplier\.example$'
            action = "forward"
            forward_to = ["{to}"]
            comment = "{comment}"
            to = 'Inbox/Triage'

            [[flow_check]]
            """) + "\n[review]\nfile = \"review.json\"\n";

    private static readonly DateTime Now = new(2026, 11, 10, 9, 0, 0);

    private readonly TempDir dir = new();
    private readonly Settings config;
    private readonly List<string> lines = [];

    public RunGateTests() => config = dir.Settings(Text());

    public void Dispose() => dir.Dispose();

    private static JsonObject Notice(int n, string received = "2026-11-10T08:00:00Z")
    {
        var m = TriageBase.Message(n, "maintenance@supplier.example", "Emergency maintenance");
        m["receivedDateTime"] = received;
        return m;
    }

    private static List<JsonObject> Mail() =>
        [TriageBase.Message(1, "offers@news.example.com"), TriageBase.Message(2, "plans@example.com"), Notice(3)];

    /// <summary>The FakeGraph, plus a message GET by id (a forward reads the email first).</summary>
    private sealed class Graph(FakeGraph inner) : IGraph
    {
        public FakeGraph Inner => inner;

        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            if (method == "GET" && url.StartsWith("/me/messages/", StringComparison.Ordinal) && url.Contains("?$select=id,"))
            {
                var id = url["/me/messages/".Length..url.IndexOf('?')];
                return (JsonObject)inner.Messages.First(m => m.Str("id") == id).DeepClone();
            }
            return inner.Request(url, method, body, scopes, headers);
        }

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null) =>
            inner.Pages(url, scopes, headers);
    }

    /// <summary>One automatic run at <paramref name="at"/>, through the gate as the watcher's run opens it.</summary>
    private RunReport Run(Settings settings, FakeGraph fake, DateTime at)
    {
        var graph = new Graph(fake);
        using (Clock.Use(new FixedTime(at, TimeZoneInfo.Utc)))
        {
            var gate = Gate.Open(settings, Actor.Auto, lines.Add);
            using (Gate.Use(gate))
                return Triage.Run(settings, new Mailbox(graph, WriteDoor.Live(graph, gate).Mail, false), null, false, lines.Add);
        }
    }

    private void Pause(bool hard = false) =>
        PauseFile.Pause(Path.Combine(dir.Path, "pause.json"), null, new DateTimeOffset(Now.AddHours(-2), TimeSpan.Zero),
            until: new DateTimeOffset(Now.AddDays(3), TimeSpan.Zero), reason: "a quiet week", hard: hard);

    private void Resume(DateTime at) => PauseFile.Resume(Path.Combine(dir.Path, "pause.json"), null, new DateTimeOffset(at, TimeSpan.Zero));

    private static List<string> Writes(FakeGraph graph) => graph.Calls.Where(c => c.Method != "GET").Select(c => $"{c.Method} {c.Url}").ToList();

    private string Read(string name) => File.Exists(Path.Combine(dir.Path, name)) ? File.ReadAllText(Path.Combine(dir.Path, name)) : "";

    private JsonArray ReviewItems => Read("review.json") is { Length: > 0 } text ? JsonNode.Parse(text)!["items"]!.AsArray() : [];

    private List<JsonObject> Queue => Triage.Queue(config);

    [Fact]
    public void paused_a_run_writes_nothing_leaves_the_mail_and_counts_each_held_write_once()
    {
        Pause();
        var fake = new FakeGraph(Mail());
        Run(config, fake, Now);
        Run(config, fake, Now.AddMinutes(10));   // the next run sees the same three: still one each
        Assert.Empty(Writes(fake));
        Assert.Equal(3, fake.Messages.Count);
        Assert.False(File.Exists(config.ForwardedFile));
        Assert.Empty(Queue);   // nothing raised for you while paused: the pause/held item says it

        var item = Assert.Single(ReviewItems)!;
        Assert.Equal(("pause", "held", "mail-triage"), ((string?)item["source"], (string?)item["type"], (string?)item["tool"]));
        Assert.Equal((1, 1, 1), ((int?)item["counts"]![Gate.Delete], (int?)item["counts"]![Gate.File], (int?)item["counts"]![Gate.Forward]));
        Assert.Contains(lines, l => l.Contains("held", StringComparison.Ordinal) && l.Contains(Gate.Forward, StringComparison.Ordinal));
    }

    [Fact]
    public void after_the_pause_the_quiet_writes_are_made_and_a_held_forward_is_raised_not_sent()
    {
        Pause();
        var fake = new FakeGraph(Mail());
        Run(config, fake, Now);
        Resume(Now.AddMinutes(30));
        Run(config, fake, Now.AddHours(1));

        var writes = Writes(fake);
        Assert.Contains("POST /me/messages/graph-1/move", writes);   // the newsletter deleted
        Assert.Contains("POST /me/messages/graph-2/move", writes);   // the plans filed
        Assert.DoesNotContain(writes, w => w.Contains("/forward", StringComparison.Ordinal));
        var raised = Assert.Single(Queue, i => i.Str("id") == "graph-3");
        Assert.Contains("held while paused (Tue 10 Nov 07:00 to Tue 10 Nov 09:30: a quiet week): not forwarded on its own", raised.Flat());
    }

    [Fact]
    public void an_email_that_arrived_during_the_pause_is_raised_after_it_and_one_after_is_forwarded()
    {
        Pause();
        Resume(Now);
        var fake = new FakeGraph([Notice(3, "2026-11-10T08:30:00Z"), Notice(4, "2026-11-10T09:15:00Z")]);
        Run(config, fake, Now.AddMinutes(30));

        Assert.Equal(["POST /me/messages/graph-4/forward", "PATCH /me/messages/graph-4", "POST /me/messages/graph-4/move"], Writes(fake));
        var raised = Assert.Single(Queue);
        Assert.Equal("graph-3", raised.Str("id"));
        Assert.Contains("arrived while paused (Tue 10 Nov 07:00 to Tue 10 Nov 09:00: a quiet week)", raised.Flat());
        Assert.Empty(ReviewItems);   // nothing was held: the pause had ended before this run
    }

    [Fact]
    public void another_tools_pause_doesnt_hold_a_run()
    {
        PauseFile.Pause(Path.Combine(dir.Path, "pause.json"), ["teams-post"], new DateTimeOffset(Now.AddHours(-2), TimeSpan.Zero));
        var fake = new FakeGraph(Mail());
        Run(config, fake, Now);
        Assert.Contains("POST /me/messages/graph-3/forward", Writes(fake));
    }

    [Fact]
    public void a_pause_file_that_wont_read_holds_every_write()
    {
        File.WriteAllText(Path.Combine(dir.Path, "pause.json"), "{ not json");
        var fake = new FakeGraph(Mail());
        Run(config, fake, Now);
        Assert.Empty(Writes(fake));
        Assert.Equal(3, fake.Messages.Count);
    }

    [Fact]
    public void a_rules_forward_the_guard_holds_is_queued_not_sent_and_the_term_is_nowhere()
    {
        File.WriteAllText(Path.Combine(dir.Path, "outbound-guard.toml"), OwnerTier);
        var settings = dir.Settings(Text(comment: $"FYI - the {Term} plans, for the team."), "held.toml");
        var fake = new FakeGraph([Notice(3)]);
        Run(settings, fake, Now);

        Assert.DoesNotContain(Writes(fake), w => w.Contains("/forward", StringComparison.Ordinal));
        Assert.False(File.Exists(settings.ForwardedFile));   // nothing recorded as sending
        var raised = Assert.Single(Triage.Queue(settings));
        Assert.Contains("held by the outbound guard", raised.Flat());
        Assert.Contains("code name A", raised.Flat());
        foreach (var text in new[] { string.Join("\n", lines), Read("triage.log"), Read("queue.json"), Read("journal.jsonl"), Read("review.json") })
        {
            Assert.DoesNotContain(Term, text, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("blue bell", text, StringComparison.OrdinalIgnoreCase);
        }
    }

    [Fact]
    public void the_forwarded_emails_own_text_is_read_by_the_guard_only_when_it_goes_outside()
    {
        File.WriteAllText(Path.Combine(dir.Path, "outbound-guard.toml"), OwnerTier);
        var inside = new FakeGraph([TriageBase.Message(3, "maintenance@supplier.example", $"{Term} maintenance")]) { Body = "<p>About blue bell.</p>" };
        Run(dir.Settings(Text(), "inside.toml"), inside, Now);
        Assert.Contains("POST /me/messages/graph-3/forward", Writes(inside));   // a colleague gets it as it came

        var outside = new FakeGraph([TriageBase.Message(5, "maintenance@supplier.example", $"{Term} maintenance")]) { Body = "<p>About blue bell.</p>" };
        var settings = dir.Settings(Text(to: "pat@partner.example"), "outside.toml");
        Run(settings, outside, Now);
        Assert.DoesNotContain(Writes(outside), w => w.Contains("/forward", StringComparison.Ordinal));
        Assert.Contains("held by the outbound guard", Assert.Single(Triage.Queue(settings)).Flat());
    }

    [Fact]
    public void without_the_kit_tier_a_rules_forward_is_held()
    {
        File.Delete(Path.Combine(dir.Path, "outbound-guard-kit.toml"));
        var fake = new FakeGraph([Notice(3)]);
        Run(config, fake, Now);
        Assert.DoesNotContain(Writes(fake), w => w.Contains("/forward", StringComparison.Ordinal));
        Assert.Contains("can't read its settings", Assert.Single(Queue).Flat());
    }

    [Fact]
    public void the_settings_read_the_gates_keys()
    {
        Assert.Equal(Path.Combine(dir.Path, "pause.json"), config.PauseFile);
        Assert.Equal(["example.com"], config.OrgDomains);
        Assert.NotNull(config.Review);
        Assert.Throws<SettingsException>(() => dir.Settings("org_domains = [\"alex@example.com\"]\n" + TriageBase.SettingsText, "bad.toml"));
        Assert.Throws<SettingsException>(() => dir.Settings("pause_file = 3\n" + TriageBase.SettingsText, "bad2.toml"));
    }

    [Fact]
    public void capabilities_lists_pause_and_the_outbound_guard()
    {
        var output = new StringWriter();
        Assert.Equal(0, MailTriage.Cli.Run(["capabilities"], new CliHost { Out = output, Err = output }));
        Assert.Equal(["pause", "outbound-guard"], output.ToString().Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries));
    }
}

internal static class Flattened
{
    /// <summary>An item's string values, one a line, as they read (ToJsonString escapes an apostrophe).</summary>
    public static string Flat(this JsonObject item) => string.Join("\n", item.Select(kv => kv.Value is JsonValue v && v.TryGetValue<string>(out var s) ? s : kv.Value?.ToJsonString()));
}
