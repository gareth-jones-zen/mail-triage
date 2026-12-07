using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage.Tests;

/// <summary>1.43.1: every reference from the command line is read in one place (Refs) before anything is sent: trimmed,
/// then a number or id the command knows, or a string shaped like a Graph id; anything else is refused with exit 2, and
/// one bad reference stops the whole command with nothing changed. Every email here is made up.</summary>
public sealed class RefsTests : IDisposable
{
    private const string SettingsText = """
        email = "alex@example.com"
        queue_file = "queue.json"
        state_file = "raised.json"
        deleted_file = "deleted.json"
        kept_file = "kept.json"
        log_file = "triage.log"

        [[folder]]
        name = "Triage"

        [[rule]]
        name = "Boss"
        sender = 'boss@example\.com'
        action = "review"

        [invites]

        """;

    private readonly TempDir dir = new();
    private readonly Settings config;
    private readonly List<string> lines = [];

    public RefsTests() => config = dir.Settings(SettingsText);

    public void Dispose() => dir.Dispose();

    /// <summary>Every call of any kind, so "nothing was sent" means nothing was even read.</summary>
    private sealed class Recorder : IGraph
    {
        public List<string> Calls { get; } = [];

        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add($"{method} {url}");
            return [];
        }

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add($"GET {url}");
            return [];
        }

        public JsonObject RequestOnce(string url, string method, JsonNode? body, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add($"{method} {url} (once)");
            return [];
        }
    }

    private static List<string> Writes(FakeGraph graph) => graph.Calls.Where(c => c.Method != "GET").Select(c => $"{c.Method} {c.Url}").ToList();

    private static List<string> All(FakeGraph graph) => graph.Calls.Select(c => $"{c.Method} {c.Url}").ToList();

    private Mailbox Live(IGraph graph) => new(graph, WriteDoor.Live(graph).Mail);

    /// <summary>Two queued emails (graph-1, graph-3), as a run leaves them.</summary>
    private FakeGraph Queued()
    {
        var graph = new FakeGraph([TriageBase.Message(1, "boss@example.com", "Budget"), TriageBase.Message(3, "stranger@example.org", "Quick question")]);
        var plain = dir.Settings(SettingsText.Replace("[invites]", ""), "plain.toml");   // the same files, no calendar needed for the run
        Triage.Run(plain, Live(graph), null, false, _ => { });
        Assert.Equal(["graph-1", "graph-3"], Triage.Queue(config).Select(i => i.Req("id")));
        graph.Calls.Clear();
        return graph;
    }

    private (int Code, string Output) Cli(IGraph graph, params string[] args)
    {
        var output = new StringWriter();
        var code = MailTriage.Cli.Run(["--config", config.Path, .. args], new CliHost { Out = output, Err = output, Echo = true, Graph = (_, _) => graph });
        return (code, output.ToString());
    }

    // ---- Refs itself --------------------------------------------------------------------------------------------------

    [Theory]
    [InlineData("abc\r", "abc")]
    [InlineData(" abc ", "abc")]
    [InlineData("abc\r\n", "abc")]
    [InlineData("\t\u00a0abc\u0000", "abc")]
    [InlineData("\ufeffabc", "abc")]          // a byte order mark from the top of a file
    [InlineData("a b\rc", "a b\rc")]          // only the ends: what's inside is left for the shape check to refuse
    [InlineData("\r", "")]
    public void Clean_trims_whitespace_and_control_characters_at_both_ends(string given, string cleaned) =>
        Assert.Equal(cleaned, Refs.Clean(given));

    [Fact]
    public void A_graph_id_is_forty_or_more_url_safe_characters()
    {
        Assert.True(Refs.LooksLikeGraphId(TestIds.Graph(1)));
        Assert.True(Refs.LooksLikeGraphId(new string('A', 40)));
        Assert.False(Refs.LooksLikeGraphId(new string('A', 39)));
        Assert.True(Refs.LooksLikeGraphId("AAMkAG-_=" + new string('z', 40)));
        foreach (var bad in new[] { "/", "+", "%0D", "\r", " ", "?", "'", "é" })
            Assert.False(Refs.LooksLikeGraphId(new string('A', 40) + bad + new string('A', 40)), bad);
        Assert.False(Refs.LooksLikeGraphId(""));
    }

    [Fact]
    public void The_refusal_names_the_reference_shortened_and_says_nothing_was_sent()
    {
        Assert.Equal("'xyz' isn't a number from mail-triage list or a Graph id. Nothing was sent.", Refs.Refused("xyz", Refs.QueueOrGraphId).Message);
        Assert.Equal("'abcdefghijklmnopqrstuvwx…' isn't a number from mail-triage list or a Graph id. Nothing was sent.",
            Refs.Refused("abcdefghijklmnopqrstuvwxyz/and-more", Refs.QueueOrGraphId).Message);
        Assert.Equal("'x y' isn't a number from mail-triage list or a Graph id. Nothing was sent.", Refs.Refused(" x y\r", Refs.QueueOrGraphId).Message);
        Assert.EndsWith("Nothing was sent.", Refs.Refused("\r", Refs.QueueOrGraphId).Message);   // nothing left once trimmed: shown as given
        Assert.DoesNotContain("\r", Refs.Refused("\r", Refs.QueueOrGraphId).Message);
    }

    // ---- delete -------------------------------------------------------------------------------------------------------

    [Theory]
    [InlineData("{0}\r")]
    [InlineData(" {0} ")]
    [InlineData("{0}\r\n")]
    [InlineData("\t{0}\r")]
    public void Delete_by_an_id_with_stray_ends_makes_the_same_calls_as_the_clean_id(string shape)
    {
        var id = TestIds.Graph(7);
        var clean = new FakeGraph([]);
        Assert.Equal(1, Triage.Delete(config, Live(clean), [id], lines.Add));
        var dirty = new FakeGraph([]);
        Assert.Equal(1, Triage.Delete(config, Live(dirty), [string.Format(System.Globalization.CultureInfo.InvariantCulture, shape, id)], lines.Add));
        Assert.Equal(All(clean), All(dirty));
        Assert.Equal([$"PATCH /me/messages/{id}", $"POST /me/messages/{id}/move"], Writes(dirty));
        Assert.All(All(dirty), c => Assert.DoesNotContain("\r", c));
    }

    [Fact]
    public void Delete_with_one_bad_reference_among_good_ones_sends_nothing()
    {
        var graph = new FakeGraph([]);
        var error = Assert.Throws<BadReferenceException>(() =>
            Triage.Delete(config, Live(graph), [TestIds.Graph(1), "nonsense", TestIds.Graph(3)], lines.Add));
        Assert.Equal("'nonsense' isn't a number from mail-triage list or a Graph id. Nothing was sent.", error.Message);
        Assert.Empty(graph.Calls);
        Assert.Empty(lines);
        Assert.False(File.Exists(config.DeletedFile));
    }

    [Fact]
    public void Delete_of_a_queued_number_and_a_bad_reference_leaves_the_queue_and_the_mailbox_alone()
    {
        var graph = Queued();
        var before = File.ReadAllText(config.QueueFile);
        foreach (var bad in new[] { "xyz", "graph-9", TestIds.Graph(1) + "/move", TestIds.Graph(1) + "\rX", "" })
            Assert.Throws<BadReferenceException>(() => Triage.Delete(config, Live(graph), ["1", bad, "2"], lines.Add));
        Assert.Throws<LookupException>(() => Triage.Delete(config, Live(graph), ["1", "7"], lines.Add));   // a number that isn't in the queue: as before
        Assert.Empty(graph.Calls);
        Assert.Equal(before, File.ReadAllText(config.QueueFile));
    }

    [Fact]
    public void Queue_numbers_and_ids_with_stray_ends_resolve()
    {
        var graph = Queued();
        Assert.Equal(2, Triage.Delete(config, Live(graph), ["1\r", " graph-3\r\n"], lines.Add));
        Assert.Equal(["PATCH /me/messages/graph-1", "POST /me/messages/graph-1/move", "PATCH /me/messages/graph-3", "POST /me/messages/graph-3/move"], Writes(graph));
        Assert.Empty(Triage.Queue(config));
    }

    // ---- queue ids of other kinds -------------------------------------------------------------------------------------

    [Fact]
    public void Queue_ids_with_prefixes_and_a_notes_id_still_resolve()
    {
        const string doubleId = "double:AAA=|BBB=@2026-12-09T10:00";
        Triage.SaveQueue(config, [
            new JsonObject { ["id"] = doubleId, ["type"] = "double-booking", ["subject"] = "A and B", ["from"] = "you" },
            new JsonObject { ["id"] = "graph-5", ["type"] = Notes.Type, ["key"] = "note:<5@example.com>", ["subject"] = "Accepted: sync", ["from"] = "pat@example.com" },
            new JsonObject { ["id"] = "graph-6", ["subject"] = "Hello", ["from"] = "sam@example.com" },
        ]);
        Assert.Equal([doubleId, "graph-5", "graph-6"], Triage.Pick(config, [doubleId + "\r", " graph-5", "3\r\n"]).Select(i => i.Req("id")));
        Assert.Contains("your own meeting", Assert.Throws<LookupException>(() => Triage.Delete(config, null, [doubleId], lines.Add)).Message);
        Assert.Equal(2, Triage.Keep(config, [doubleId + "\r", "graph-5\r"], lines.Add));
        Assert.Equal(["graph-6"], Triage.Queue(config).Select(i => i.Req("id")));
    }

    [Fact]
    public void A_queue_only_command_says_a_well_shaped_id_isnt_queued_and_refuses_junk()
    {
        Queued();
        Assert.Contains("Nothing in the queue is", Assert.Throws<LookupException>(() => Triage.Keep(config, [TestIds.Graph(9)], lines.Add)).Message);
        Assert.Throws<BadReferenceException>(() => Triage.Keep(config, ["1", "nonsense"], lines.Add));
        Assert.Equal(2, Triage.Queue(config).Count);
        Assert.False(File.Exists(config.KeptFile));
    }

    // ---- handle -------------------------------------------------------------------------------------------------------

    [Fact]
    public void Handle_reads_the_trimmed_id_and_refuses_junk_before_any_read()
    {
        var graph = new Recorder();
        Assert.Throws<BadReferenceException>(() => Triage.HandleByHand(config, Live(graph), new Handlers(config), "graph-7", null, lines.Add));
        Assert.Empty(graph.Calls);
        // A well-shaped id with a carriage return on it: read by the clean address (then no rule hands it on).
        Assert.Throws<LookupException>(() => Triage.HandleByHand(config, Live(graph), new Handlers(config), TestIds.Graph(7) + "\r", null, lines.Add));
        Assert.StartsWith($"GET /me/messages/{TestIds.Graph(7)}?", Assert.Single(graph.Calls));
    }

    // ---- every command that takes a reference -------------------------------------------------------------------------

    public static TheoryData<string[]> JunkCommands() =>
    [
        new[] { "delete", "xyz" },
        new[] { "delete", "1", "xyz", "2" },
        new[] { "--writes", "refuse", "delete", "xyz" },
        new[] { "resolve", "xyz" },
        new[] { "keep", "xyz" },
        new[] { "keep", "1", "xyz" },
        new[] { "requeue", "xyz" },
        new[] { "file", "1", "xyz", "--to", "Inbox/Triage" },
        new[] { "forward", "xyz" },
        new[] { "forward", "1", "xyz", "--yes" },
        new[] { "handle", "xyz" },
        new[] { "restore", "xyz" },
        new[] { "restore", "xyz", "--yes" },
        new[] { "invite", "accept", "xyz" },
        new[] { "invite", "decline", "1", "xyz", "--yes" },
        new[] { "send-draft", "xyz" },
        new[] { "send-draft", "xyz", "--yes", "--seen", "000000000000" },
    ];

    [Theory]
    [MemberData(nameof(JunkCommands))]
    public void Each_command_refuses_a_junk_reference_with_exit_2_and_no_calls(string[] args)
    {
        Queued();
        string? Text(string path) => File.Exists(path) ? File.ReadAllText(path) : null;
        var before = (Text(config.QueueFile), Text(config.KeptFile), Text(config.DeletedFile), Text(config.StateFile));
        var graph = new Recorder();
        var (code, output) = Cli(graph, args);
        Assert.True(code == 2, output);
        Assert.Contains("'xyz' isn't ", output);
        Assert.EndsWith("Nothing was sent.", output.TrimEnd());
        Assert.Empty(graph.Calls);
        Assert.Equal(before, (Text(config.QueueFile), Text(config.KeptFile), Text(config.DeletedFile), Text(config.StateFile)));   // nothing changed
    }

    [Fact]
    public void Delete_from_the_command_line_takes_an_id_with_a_carriage_return()
    {
        var graph = new Recorder();
        var id = TestIds.Graph(4);
        var (code, output) = Cli(graph, "delete", id + "\r");
        Assert.True(code == 0, output);
        Assert.Equal([$"PATCH /me/messages/{id}", $"POST /me/messages/{id}/move"], graph.Calls.Where(c => !c.StartsWith("GET ", StringComparison.Ordinal)));
        Assert.All(graph.Calls, c => Assert.DoesNotContain("\r", c));
    }

    [Fact]
    public void Keep_and_requeue_take_references_with_stray_ends()
    {
        Queued();
        Assert.Equal(0, Cli(new Recorder(), "keep", "1\r", "graph-3\r\n").Code);
        Assert.Empty(Triage.Queue(config));
        Assert.Equal(0, Cli(new Recorder(), "requeue", " 1 ", "graph-3\r").Code);
        Assert.Equal(["graph-1", "graph-3"], Triage.Queue(config).Select(i => i.Req("id")));
        var (code, output) = Cli(new Recorder(), "requeue", "9");   // a number that isn't there: as before
        Assert.Equal(1, code);
        Assert.Contains("Nothing kept is '9'", output);
    }
}
