using System.Net;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using M365Graph;
using PyCompat;
using WinBackground;

namespace MailTriage.Tests;

/// <summary>1.46.0: `written-since`, the mail each person has sent you since a date (the quiet-threads design's "written to
/// you since", decision 7). Every name and address here is made up.</summary>
public sealed class WrittenSinceTests : IDisposable
{
    private const string Me = "owner@example.com";

    private const string Base = """
        email = "owner@example.com"
        log_file = "log.txt"

        [[folder]]
        name = "Triage"

        """;

    private readonly TempDir dir = new();
    private readonly IDisposable time;

    /// <summary>Saturday 12 December 2026, 09:00, in UTC (so local is UTC).</summary>
    private static readonly DateTime Now = new(2026, 12, 12, 9, 0, 0);

    public WrittenSinceTests() => time = Clock.Use(new FixedTime(Now, TimeZoneInfo.Utc));

    public void Dispose()
    {
        time.Dispose();
        dir.Dispose();
    }

    private Settings Config(string extra = "") => dir.Settings(Base + extra);

    private static readonly (string Name, string Address) Alex = ("Alex Morgan", "alex.morgan@example.com");
    private static readonly (string Name, string Address) Sam = ("Sam Rivers", "sam.rivers@example.com");
    private static readonly (string Name, string Address) Owner = ("Owner Example", Me);

    private static JsonObject Who(string name, string address) =>
        new() { ["emailAddress"] = new JsonObject { ["name"] = name, ["address"] = address } };

    /// <summary>A message as Graph lists it, from someone, to you (to: "to", "cc" or "list").</summary>
    private static JsonObject Msg(string id, string whenUtc, (string Name, string Address) from, string subject = "Bluebell rollout",
        string preview = "The plan is attached.", string to = "to", string? messageClass = null, string? type = null, bool draft = false,
        string conversation = "conv")
    {
        var m = new JsonObject
        {
            ["id"] = id, ["conversationId"] = $"{conversation}-{id}", ["internetMessageId"] = $"<{id}@example.com>", ["webLink"] = $"https://outlook.example/{id}",
            ["from"] = Who(from.Name, from.Address), ["receivedDateTime"] = whenUtc, ["sentDateTime"] = whenUtc, ["isDraft"] = draft,
            ["subject"] = subject, ["bodyPreview"] = preview,
            ["toRecipients"] = new JsonArray(to == "to" ? (JsonNode)Who(Owner.Name, Me) : Who("Team list", "team@example.com")),
            ["ccRecipients"] = new JsonArray([.. to == "cc" ? [(JsonNode)Who(Owner.Name, Me)] : Array.Empty<JsonNode>()]),
        };
        if (type is not null)
            m["@odata.type"] = type;
        if (messageClass is not null)
            m["singleValueExtendedProperties"] = new JsonArray((JsonNode)new JsonObject { ["id"] = "String 0x001A", ["value"] = messageClass });
        return m;
    }

    /// <summary>The mailbox and directory as Graph shows them: each person's mail (newest first, a page of $top with a
    /// nextLink when there's more) and the directory's users (startswith on the display name). Every call is recorded;
    /// anything but a GET throws.</summary>
    private sealed class Mailbox : IGraph
    {
        public Dictionary<string, List<JsonObject>> FromPerson { get; } = new(StringComparer.OrdinalIgnoreCase);
        public List<(string Name, string? Mail, string Upn)> Users { get; } =
        [
            ("Alex Morgan", "alex.morgan@example.com", "alex.morgan@example.com"),
            ("Alex Morganson", "alex.morganson@example.com", "alex.morganson@example.com"),
            ("Sam Rivers", "sam.rivers@example.com", "sam.rivers@example.com"),
            ("Sam Rivers", "sam.rivers2@example.com", "sam.rivers2@example.com"),
            ("Robin Vale", null, "robin.vale@example.com"),
        ];

        public int ThrottleBatches { get; set; }
        public bool? DirectoryGranted { get; set; }
        public HttpStatusCode? DirectoryRefused { get; set; }
        public List<(string Method, string Url)> Calls { get; } = [];
        public List<(List<string> Urls, IReadOnlyList<string>? Scopes)> Batches { get; } = [];

        private static string Decoded(string url) => Uri.UnescapeDataString(url.Replace('+', ' '));

        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add((method, url));
            throw new InvalidOperationException($"unexpected request: {method} {url}");
        }

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add(("GET", url));
            throw new InvalidOperationException($"unexpected read {url}");
        }

        public bool? Granted(IReadOnlyList<string> scopes) => DirectoryGranted;

        public IReadOnlyList<GraphBatchResponse> BatchGet(IReadOnlyList<string> urls, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            Batches.Add(([.. urls], scopes));
            foreach (var u in urls)
                Calls.Add(("GET", u));
            if (ThrottleBatches > 0)
            {
                ThrottleBatches--;
                return [.. urls.Select(u => new GraphBatchResponse(u, HttpStatusCode.TooManyRequests, JsonNode.Parse("""{"error":{"code":"TooManyRequests"}}"""))
                    { RetryAfter = TimeSpan.FromSeconds(30) })];
            }
            return [.. urls.Select(u => Answer(u))];
        }

        private GraphBatchResponse Answer(string url)
        {
            var text = Decoded(url);
            if (Regex.Match(text, @"^/users\?\$filter=startswith\(displayName,'((?:[^']|'')*)'\)") is { Success: true } user)
            {
                if (DirectoryRefused is { } status)
                    return new GraphBatchResponse(url, status, JsonNode.Parse("""{"error":{"code":"Authorization_RequestDenied"}}"""));
                var name = user.Groups[1].Value.Replace("''", "'");
                var found = Users.Where(u => u.Name.StartsWith(name, StringComparison.OrdinalIgnoreCase))
                    .Select(u => (JsonNode)new JsonObject { ["displayName"] = u.Name, ["mail"] = u.Mail, ["userPrincipalName"] = u.Upn });
                return new GraphBatchResponse(url, HttpStatusCode.OK, new JsonObject { ["value"] = new JsonArray([.. found]) });
            }
            if (Regex.Match(text, @"from/emailAddress/address eq '([^']*)' and receivedDateTime ge ([^&\s]+)&.*\$top=(\d+)") is { Success: true } from)
            {
                var top = int.Parse(from.Groups[3].Value, System.Globalization.CultureInfo.InvariantCulture);
                var all = FromPerson.GetValueOrDefault(from.Groups[1].Value, [])
                    .Where(m => string.CompareOrdinal(m.Req("receivedDateTime"), from.Groups[2].Value) >= 0)
                    .OrderByDescending(m => m.Req("receivedDateTime"), StringComparer.Ordinal).ToList();
                var page = new JsonObject { ["value"] = new JsonArray([.. all.Take(top).Select(m => (JsonNode)m.DeepClone())]) };
                if (all.Count > top)
                    page["@odata.nextLink"] = "https://graph.microsoft.com/v1.0/next/more";
                return new GraphBatchResponse(url, HttpStatusCode.OK, page);
            }
            throw new InvalidOperationException($"unexpected batch read {text}");
        }
    }

    private static WhoSince W(string who, string since, string? key = null)
    {
        var at = WrittenSince.ParseSince(since)!.Value;
        return new WhoSince(who, at.Utc, at.Shown, key);
    }

    private static WrittenSinceResult Find(Settings settings, Mailbox graph, params WhoSince[] asked) =>
        WrittenSince.Find(settings, graph, asked, Now, _ => { });

    [Fact]
    public void a_full_name_is_resolved_in_the_directory_and_their_mail_since_listed_newest_first()
    {
        var graph = new Mailbox();
        graph.FromPerson[Alex.Address] =
        [
            Msg("old", "2026-11-19T16:00:00Z", Alex),   // before the date
            Msg("m1", "2026-11-25T09:00:00Z", Alex, subject: "RE: Bluebell rollout", to: "cc"),
            Msg("m2", "2026-12-01T10:30:00Z", Alex, subject: "Figures", preview: "Here are the figures you asked for.", to: "list"),
            Msg("m3", "2026-11-20T00:00:00Z", Alex, subject: "First thing"),   // the start of the day counts
        ];
        var r = Find(Config(), graph, W("Alex Morgan", "2026-11-20"));
        Assert.Equal("checked", r.Directory);
        var p = Assert.Single(r.People);
        Assert.Equal(("resolved", "Alex Morgan", "alex.morgan@example.com"), (p.Status, p.Name, p.Address));
        Assert.Equal(["m2", "m1", "m3"], p.Messages.Select(m => m.Message.Id));
        Assert.Equal(["other", "cc", "to"], p.Messages.Select(m => m.ToYou));
        Assert.Equal("Here are the figures you asked for.", p.Messages[0].Preview);
        Assert.False(p.More);
        Assert.Equal(2, r.BatchRounds);   // the directory, then the mail
        Assert.Equal(2, graph.Batches.Count);
        Assert.Equal(["User.ReadBasic.All"], graph.Batches[0].Scopes);
    }

    [Fact]
    public void automatic_replies_meeting_messages_drafts_and_your_own_are_left_out_and_counted()
    {
        var graph = new Mailbox();
        graph.FromPerson[Alex.Address] =
        [
            Msg("ooo", "2026-12-01T09:00:00Z", Alex, messageClass: "IPM.Note.Rules.OofTemplate.Microsoft"),
            Msg("read", "2026-12-01T09:01:00Z", Alex, messageClass: "REPORT.IPM.Note.IPNRN"),
            Msg("invite", "2026-12-01T09:02:00Z", Alex, type: "#microsoft.graph.eventMessageRequest"),
            Msg("accept", "2026-12-01T09:03:00Z", Alex, messageClass: "IPM.Schedule.Meeting.Resp.Pos"),
            Msg("draft", "2026-12-01T09:04:00Z", Alex, draft: true),
            Msg("real", "2026-12-01T09:05:00Z", Alex),
        ];
        graph.FromPerson[Me] = [Msg("mine", "2026-12-01T09:00:00Z", Owner)];
        var r = Find(Config(), graph, W("alex.morgan@example.com", "2026-11-30"), W(Me, "2026-11-30"));
        var alex = r.People[0];
        Assert.Equal(["real"], alex.Messages.Select(m => m.Message.Id));
        Assert.Equal(new Dictionary<string, int> { ["automated"] = 2, ["meeting"] = 2, ["draft"] = 1 }, alex.Excluded);
        var you = r.People[1];
        Assert.Empty(you.Messages);
        Assert.Equal(1, you.Excluded["own"]);
    }

    [Fact]
    public void an_address_needs_no_directory_and_takes_its_name_from_the_mail()
    {
        var graph = new Mailbox();
        graph.FromPerson["pat@supplier.example"] = [Msg("p1", "2026-12-02T09:00:00Z", ("Pat Example", "pat@supplier.example"))];
        var r = Find(Config(), graph, W("Pat@Supplier.example", "2026-12-01"), W("Sam Rivers <sam.rivers@example.com>", "2026-12-01"),
            W("Nobody <nobody@example.com>", "2026-12-01"));
        Assert.Equal("not needed", r.Directory);
        Assert.Equal(("resolved", "Pat Example", "pat@supplier.example"), (r.People[0].Status, r.People[0].Name, r.People[0].Address));
        Assert.Equal(("resolved", "Sam Rivers", "sam.rivers@example.com"), (r.People[1].Status, r.People[1].Name, r.People[1].Address));
        Assert.Equal(("resolved", "Nobody"), (r.People[2].Status, r.People[2].Name));
        Assert.Empty(r.People[2].Messages);
        Assert.Single(graph.Batches);   // the mail only
        Assert.Equal(1, r.BatchRounds);
    }

    [Fact]
    public void an_exact_name_wins_over_longer_ones_two_of_the_same_name_are_ambiguous_and_none_is_unresolved()
    {
        var graph = new Mailbox();
        var r = Find(Config(), graph, W("alex morgan", "2026-12-01"), W("Sam Rivers", "2026-12-01"), W("Jo Nobody", "2026-12-01"),
            W("Alex Morgans", "2026-12-01"), W("Robin", "2026-12-01"), W("not-an-address@", "2026-12-01"));
        Assert.Equal(("resolved", "alex.morgan@example.com"), (r.People[0].Status, r.People[0].Address));
        Assert.Equal("ambiguous", r.People[1].Status);
        Assert.Equal(["sam.rivers@example.com", "sam.rivers2@example.com"], r.People[1].Candidates.Select(c => c.Address));
        Assert.Null(r.People[1].Address);
        Assert.Equal(("unresolved", "not_found"), (r.People[2].Status, r.People[2].Reason));
        Assert.Equal(("resolved", "Alex Morganson"), (r.People[3].Status, r.People[3].Name));   // the one name starting with it
        Assert.Equal(("resolved", "robin.vale@example.com"), (r.People[4].Status, r.People[4].Address));   // no mail: the sign-in name
        Assert.Equal(("unresolved", "invalid_address"), (r.People[5].Status, r.People[5].Reason));
        Assert.Equal(5, graph.Batches[0].Urls.Count);   // each name once, in one batch
    }

    [Fact]
    public void without_the_directory_names_are_unresolved_and_addresses_still_read()
    {
        foreach (var graph in new[] { new Mailbox { DirectoryGranted = false }, new Mailbox { DirectoryRefused = HttpStatusCode.Forbidden } })
        {
            graph.FromPerson[Sam.Address] = [Msg("s1", "2026-12-02T09:00:00Z", Sam)];
            var r = Find(Config(), graph, W("Alex Morgan", "2026-12-01"), W(Sam.Address, "2026-12-01"));
            Assert.Equal("unavailable", r.Directory);
            Assert.Equal(("unresolved", "directory_unavailable"), (r.People[0].Status, r.People[0].Reason));
            Assert.Single(r.People[1].Messages);
        }
        Assert.Equal("User.Read.All", Config("\n[threads]\nlookup_scope = \"User.Read.All\"\n").Threads.LookupScope);
    }

    [Fact]
    public void one_person_with_two_dates_is_read_once_and_each_date_kept()
    {
        var graph = new Mailbox();
        graph.FromPerson[Alex.Address] = [Msg("a1", "2026-11-25T09:00:00Z", Alex), Msg("a2", "2026-12-03T09:00:00Z", Alex)];
        var r = Find(Config(), graph, W("Alex Morgan", "2026-11-20", "inbox/waiting.md#1"), W(Alex.Address, "2026-12-01", "inbox/waiting.md#4"));
        Assert.Equal(["a2", "a1"], r.People[0].Messages.Select(m => m.Message.Id));
        Assert.Equal(["a2"], r.People[1].Messages.Select(m => m.Message.Id));
        var mail = graph.Batches[^1].Urls;
        Assert.Single(mail);
        Assert.Contains("2026-11-20T00%3A00%3A00Z", mail[0], StringComparison.Ordinal);
    }

    [Fact]
    public void a_sensitive_message_keeps_its_preview_out_and_its_subject()
    {
        var graph = new Mailbox();
        graph.FromPerson[Alex.Address] =
        [
            Msg("r", "2026-12-02T09:00:00Z", Alex, subject: "My mid-year review", preview: "My notes for Thursday."),
            Msg("n", "2026-12-02T10:00:00Z", Alex, subject: "Update", preview: "Bluebell numbers attached."),
            Msg("ok", "2026-12-02T11:00:00Z", Alex, subject: "Lunch", preview: new string('x', 400)),
        ];
        var r = Find(Config("\n[threads]\nnever_terms = [\"Bluebell\"]\n"), graph, W(Alex.Address, "2026-12-01"));
        var json = WrittenSince.Json(r, 1.0, 3);
        var messages = json["people"]![0]!["messages"]!.AsArray().Select(m => m!.AsObject()).ToDictionary(m => m.Req("message_id"));
        Assert.Null(messages["r"]["preview"]);
        Assert.Equal("personnel", messages["r"].Str("sensitive_why"));
        Assert.Equal("My mid-year review", messages["r"].Str("subject"));
        Assert.Null(messages["n"]["preview"]);
        Assert.Equal("never_terms", messages["n"].Str("sensitive_why"));
        Assert.False(messages["ok"]["sensitive"]!.GetValue<bool>());
        Assert.True(messages["ok"].Str("preview")!.Length <= Threads.PreviewMax + 1);
        Assert.DoesNotContain("notes for Thursday", json.ToJsonString());
        Assert.DoesNotContain("numbers attached", json.ToJsonString());
    }

    [Fact]
    public void more_than_a_page_says_more()
    {
        var graph = new Mailbox();
        graph.FromPerson[Alex.Address] = [.. Enumerable.Range(0, WrittenSince.Top + 2).Select(i => Msg($"m{i:00}", $"2026-12-0{1 + (i % 9)}T09:{i:00}:00Z", Alex))];
        var p = Assert.Single(Find(Config(), graph, W(Alex.Address, "2026-12-01")).People);
        Assert.True(p.More);
        Assert.Equal(WrittenSince.Top, p.Messages.Count);
    }

    [Fact]
    public void the_json_carries_what_the_pack_needs()
    {
        var graph = new Mailbox();
        graph.FromPerson[Alex.Address] = [Msg("m1", "2026-12-01T10:30:00Z", Alex, subject: "Figures")];
        var r = Find(Config(), graph, W("Alex Morgan", "2026-11-20", "w3"), W("Sam Rivers", "2026-11-20"));
        var json = WrittenSince.Json(r, 2.34, 2);
        Assert.Equal("mail", json.Str("channel"));
        Assert.Equal("2026-12-12", json.Str("today"));
        Assert.Equal("checked", json.Str("directory"));
        Assert.Equal(2.3, json["took_seconds"]!.GetValue<double>());
        var alex = json["people"]![0]!.AsObject();
        Assert.Equal(("w3", "Alex Morgan", "2026-11-20", "resolved"), (alex.Str("key"), alex.Str("who"), alex.Str("since"), alex.Str("status")));
        Assert.Equal(("Alex Morgan", "alex.morgan@example.com"), (alex.Str("name"), alex.Str("address")));
        Assert.Equal(1, alex["count"]!.GetValue<int>());
        var m = alex["messages"]![0]!.AsObject();
        Assert.Equal("2026-12-01T10:30:00+00:00", m.Str("received"));
        Assert.Equal("Figures", m.Str("subject"));
        Assert.Equal("conv-m1", m.Str("conversation_id"));
        Assert.Equal("<m1@example.com>", m.Str("internet_message_id"));
        Assert.Equal("https://outlook.example/m1", m.Str("web_link"));
        Assert.Equal("to", m.Str("to_you"));
        var sam = json["people"]![1]!.AsObject();
        Assert.Null(sam["key"]);
        Assert.Equal("ambiguous", sam.Str("status"));
        Assert.Equal(2, sam["candidates"]!.AsArray().Count);
        Assert.Null(sam["address"]);
        Assert.Empty(sam["messages"]!.AsArray());
    }

    [Fact]
    public void since_is_a_local_day_or_an_iso_time_with_its_offset()
    {
        var plusOne = TimeZoneInfo.CreateCustomTimeZone("Test +1", TimeSpan.FromHours(1), "Test +1", "Test +1");
        using (Clock.Use(new FixedTime(Now, plusOne)))
        {
            Assert.Equal((new DateTime(2026, 11, 19, 23, 0, 0), "2026-11-20"), WrittenSince.ParseSince("2026-11-20"));
            Assert.Equal(new DateTime(2026, 11, 20, 8, 30, 0), WrittenSince.ParseSince("2026-11-20T09:30:00+01:00")!.Value.Utc);
            Assert.Equal("2026-11-20T09:30:00+01:00", WrittenSince.ParseSince("2026-11-20T08:30:00Z")!.Value.Shown);
        }
        Assert.Null(WrittenSince.ParseSince("20/11/2026"));
        Assert.Null(WrittenSince.ParseSince("2026-11-20T09:30:00"));   // no offset: which zone isn't guessed
        Assert.Null(WrittenSince.ParseSince("last week"));
    }

    private static SettleOptions Settled(DateTime wakeUtc, Func<DateTime> utcNow, Action<TimeSpan> waited) => new()
    {
        Settling = new Settling(new Wakes(wakeUtc), utcNow, TimeSpan.Zero),
        Window = TimeSpan.FromMinutes(5),
        What = "written-since read",
        Delay = (wait, _) =>
        {
            waited(wait);
            return Task.CompletedTask;
        },
    };

    private sealed class Wakes(DateTime? wake) : IWakeSource
    {
        public DateTime? LastWakeUtc() => wake;
        public DateTime? LogonUtc() => null;
    }

    private (int Code, string Out, string Err) Command(Settings settings, Mailbox graph, string[] argv, SettleOptions? settle = null)
    {
        var output = new StringWriter();
        var error = new StringWriter();
        var host = new CliHost { Out = output, Err = error, Echo = false };
        var code = Cli.WrittenSinceCommand(Cli.Parse(["written-since", .. argv]), settings, graph, host, settle);
        return (code, output.ToString(), error.ToString());
    }

    [Fact]
    public void the_command_takes_pairs_one_date_for_all_or_a_file_and_prints_json_alone()
    {
        var graph = new Mailbox();
        graph.FromPerson[Alex.Address] = [Msg("m1", "2026-12-01T10:30:00Z", Alex, subject: "Figures")];
        var settings = Config();

        var (code, output, _) = Command(settings, graph, ["--who", "Alex Morgan", "--since", "2026-11-20", "--who", "jo@example.com", "--since", "2026-12-01", "--json"]);
        Assert.Equal(0, code);
        var people = PyJson.Parse(output)!["people"]!.AsArray();
        Assert.Equal(["2026-11-20", "2026-12-01"], people.Select(p => p.Str("since")));
        Assert.Equal(1, people[0]!["count"]!.GetValue<int>());

        (code, output, _) = Command(settings, graph, ["--who", "Alex Morgan", "--who", "Sam Rivers", "--since", "2026-11-20", "--json"]);
        Assert.Equal(0, code);
        Assert.All(PyJson.Parse(output)!["people"]!.AsArray(), p => Assert.Equal("2026-11-20", p.Str("since")));

        var file = dir.Write("asked.json", """[{"who": "Alex Morgan", "since": "2026-11-20", "key": "waiting#2"}, {"who": "Jo Nobody", "since": "2026-11-20"}]""");
        (code, output, _) = Command(settings, graph, ["--in", file]);
        Assert.Equal(0, code);
        Assert.Contains("Alex Morgan <alex.morgan@example.com> since 2026-11-20: 1 email, newest Tue 01 Dec: Figures", output);
        Assert.Contains("Jo Nobody since 2026-11-20: not resolved: no one of that name in the directory", output);
        Assert.Contains("1 of 2 people have written to you since, 1 not resolved", output);
        (code, output, _) = Command(settings, graph, ["--in", file, "--json"]);
        Assert.Equal("waiting#2", PyJson.Parse(output)!["people"]![0].Str("key"));
        Assert.All(graph.Calls, call => Assert.Equal("GET", call.Method));
        Assert.Contains("written-since: 1 of 2 people", File.ReadAllText(settings.LogFile));
    }

    [Fact]
    public void a_bad_list_is_refused_with_exit_2_and_nothing_read()
    {
        Assert.Throws<UsageException>(() => Cli.Parse(["written-since"]));
        Assert.Throws<UsageException>(() => Cli.Parse(["written-since", "--who", "Alex Morgan"]));
        Assert.Throws<UsageException>(() => Cli.Parse(["written-since", "--who", "A", "--who", "B", "--who", "C", "--since", "2026-12-01", "--since", "2026-12-02"]));
        Assert.Throws<UsageException>(() => Cli.Parse(["written-since", "--who", "Alex Morgan", "--since", "last week"]));
        Assert.Throws<UsageException>(() => Cli.Parse(["written-since", "--who", " ", "--since", "2026-12-01"]));
        Assert.Throws<UsageException>(() => Cli.Parse(["written-since", "--in", "x.json", "--who", "Alex Morgan"]));
        Assert.Throws<UsageException>(() => Cli.Parse(["written-since", "--out", "x.json"]));

        var graph = new Mailbox();
        var settings = Config();
        foreach (var text in new[] { "not json", """{"who": "Alex Morgan"}""", """[{"who": "Alex Morgan"}]""", """[{"who": "Alex Morgan", "since": "2026-12-01", "key": 3}]""",
                     """[{"who": "Alex Morgan", "since": "soon"}]""" })
        {
            var file = dir.Write("bad.json", text);
            var (code, output, error) = Command(settings, graph, ["--in", file]);
            Assert.Equal(2, code);
            Assert.Equal("", output);
            Assert.StartsWith("written-since: --in", error);
        }
        var (missing, _, why) = Command(settings, graph, ["--in", Path.Combine(dir.Path, "none.json")]);
        Assert.Equal(2, missing);
        Assert.Contains("isn't there", why);
        Assert.Empty(graph.Batches);
        Assert.Equal(2, Cli.Run(["--config", dir.Write("c.toml", Base), "written-since"], new CliHost { Out = new StringWriter(), Err = new StringWriter(), Echo = false }));
    }

    [Fact]
    public void a_429_in_the_settling_window_is_tried_again_quietly_and_outside_it_fails_with_exit_1()
    {
        var graph = new Mailbox { ThrottleBatches = 1 };
        graph.FromPerson[Alex.Address] = [Msg("m1", "2026-12-01T10:30:00Z", Alex)];
        var utc = new DateTime(2026, 12, 12, 9, 0, 30, DateTimeKind.Utc);
        var waits = new List<TimeSpan>();
        var settings = Config();
        var (code, output, _) = Command(settings, graph, ["--who", "Alex Morgan", "--since", "2026-11-20", "--json"],
            Settled(utc.AddSeconds(-30), () => utc, w => { waits.Add(w); utc += w; }));
        Assert.Equal(0, code);
        Assert.Single(waits);
        Assert.Equal(1, PyJson.Parse(output)!["people"]![0]!["count"]!.GetValue<int>());
        Assert.Contains("settle: held, not notified: written-since read failed", File.ReadAllText(settings.LogFile));

        var throttled = new Mailbox { ThrottleBatches = 5 };
        var now = new DateTime(2026, 12, 12, 9, 0, 0, DateTimeKind.Utc);
        string error;
        (code, output, error) = Command(Config(), throttled, ["--who", "Alex Morgan", "--since", "2026-11-20", "--json"], Settled(now.AddHours(-2), () => now, _ => { }));
        Assert.Equal(1, code);
        Assert.Equal("", output);
        Assert.Contains("written-since: failed", error);
    }

    [Fact]
    public void it_reads_through_the_read_only_fence()
    {
        var writes = new Writing();
        Assert.Throws<WriteRefusedException>(() => new ReadOnlyGraph(writes).Request("/me/messages/x/move", "POST"));
        var r = WrittenSince.Find(Config(), writes, [W(Alex.Address, "2026-12-01")], Now, _ => { });
        Assert.Empty(r.People[0].Messages);
        Assert.Empty(writes.Sent);
    }

    /// <summary>A Graph that records anything but a GET, and answers every GET with nothing.</summary>
    private sealed class Writing : IGraph
    {
        public List<string> Sent { get; } = [];

        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            if (method != "GET")
                Sent.Add($"{method} {url}");
            return new JsonObject { ["value"] = new JsonArray() };
        }

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null) => [];
    }
}
