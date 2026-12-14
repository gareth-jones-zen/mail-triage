using System.Net;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using M365Graph;
using PyCompat;
using WinBackground;

namespace MailTriage.Tests;

/// <summary>1.44.0: `threads --waiting-on them`, your own asks with no reply (the quiet-threads design's mail half). Every
/// name and address here is made up.</summary>
public sealed class ThreadsTests : IDisposable
{
    private const string Me = "alex@example.com";

    private const string Base = """
        email = "alex@example.com"
        log_file = "log.txt"

        [[folder]]
        name = "Triage"

        [[rule]]
        name = "Supplier notices"
        sender = 'maintenance@supplier\.example$'
        action = "forward"
        forward_to = ["team@example.com"]
        comment = "FYI - supplier notice below."

        [leave]
        subjects = '^annual leave'
        bank_holiday_subjects = '^bank holiday'

        """;

    private readonly TempDir dir = new();
    private readonly IDisposable time;

    /// <summary>Thursday 10 December 2026, 09:00, in UTC (so local is UTC).</summary>
    private static readonly DateTime Now = new(2026, 12, 10, 9, 0, 0);

    public ThreadsTests() => time = Clock.Use(new FixedTime(Now, TimeZoneInfo.Utc));

    public void Dispose()
    {
        time.Dispose();
        dir.Dispose();
    }

    private Settings Config(string extra = "") => dir.Settings(Base + extra);

    private static JsonObject Who(string name, string address) =>
        new() { ["emailAddress"] = new JsonObject { ["name"] = name, ["address"] = address } };

    private static readonly (string, string) Pat = ("Pat Lee", "pat@example.com");
    private static readonly (string, string) Sam = ("Sam Jones", "sam@example.com");
    private static readonly (string, string) Chris = ("Chris Day", "chris@example.com");
    private static readonly (string, string) Robin = ("Robin Hale", "robin@example.com");
    private static readonly (string, string) Vendor = ("Vendor Support", "help@supplier.example");
    private static readonly (string, string) Everyone = ("All Engineering", "engineering-all@example.com");

    /// <summary>A Sent Items message as Graph lists it (uniqueBody as text).</summary>
    private static JsonObject Sent(string id, string conversation, string sentUtc, (string Name, string Address)[] to, string text,
        string subject = "Budget for Q1", (string, string)[]? cc = null, string? type = null, string? messageClass = null)
    {
        var m = new JsonObject
        {
            ["id"] = id, ["conversationId"] = conversation, ["internetMessageId"] = $"<{id}@example.com>",
            ["webLink"] = $"https://outlook.example/{id}", ["sentDateTime"] = sentUtc, ["subject"] = subject,
            ["from"] = Who("Alex Smith", Me), ["sender"] = Who("Alex Smith", Me),
            ["toRecipients"] = new JsonArray([.. to.Select(p => (JsonNode)Who(p.Name, p.Address))]),
            ["ccRecipients"] = new JsonArray([.. (cc ?? []).Select(p => (JsonNode)Who(p.Item1, p.Item2))]),
            ["bodyPreview"] = text.Length > 255 ? text[..255] : text,
            ["uniqueBody"] = new JsonObject { ["contentType"] = "text", ["content"] = text },
        };
        if (type is not null)
            m["@odata.type"] = type;
        if (messageClass is not null)
            m["singleValueExtendedProperties"] = new JsonArray((JsonNode)new JsonObject { ["id"] = "String 0x001A", ["value"] = messageClass });
        return m;
    }

    /// <summary>A message in a conversation, from someone.</summary>
    private static JsonObject Msg(string id, string conversation, string whenUtc, (string Name, string Address) from, string? messageClass = null,
        bool draft = false, string subject = "RE: Budget for Q1", string preview = "Here you go")
    {
        var m = new JsonObject
        {
            ["id"] = id, ["conversationId"] = conversation, ["internetMessageId"] = $"<{id}@example.com>", ["webLink"] = $"https://outlook.example/{id}",
            ["from"] = Who(from.Name, from.Address), ["receivedDateTime"] = whenUtc, ["sentDateTime"] = whenUtc, ["isDraft"] = draft,
            ["subject"] = subject, ["bodyPreview"] = preview,
        };
        if (messageClass is not null)
            m["singleValueExtendedProperties"] = new JsonArray((JsonNode)new JsonObject { ["id"] = "String 0x001A", ["value"] = messageClass });
        return m;
    }

    /// <summary>The mailbox as Graph shows it: the calendar, Sent Items (filtered by its sentDateTime), the conversations
    /// (in pages of PageSize, with nextLinks), each person's mail, and the directory. Every call is recorded; anything
    /// but a GET throws.</summary>
    private sealed class Mailbox : IGraph
    {
        public List<JsonObject> Events { get; } = [];
        public List<JsonObject> SentItems { get; } = [];
        public Dictionary<string, List<JsonObject>> Threads { get; } = new(StringComparer.Ordinal);
        public Dictionary<string, List<JsonObject>> FromPerson { get; } = new(StringComparer.OrdinalIgnoreCase);
        public HashSet<string> People { get; } = new(StringComparer.OrdinalIgnoreCase) { "pat@example.com", "sam@example.com", "chris@example.com", "robin@example.com", "dee@example.com" };
        public int PageSize { get; set; } = 50;
        public int ThrottleBatches { get; set; }
        public bool? DirectoryGranted { get; set; }
        public List<(string Method, string Url)> Calls { get; } = [];
        public List<List<string>> Batches { get; } = [];

        private static string Decoded(string url) => Uri.UnescapeDataString(url.Replace('+', ' '));

        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add((method, url));
            if (method != "GET")
                throw new InvalidOperationException($"a write: {method} {url}");
            return [];
        }

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null)
        {
            Calls.Add(("GET", url));
            if (url.StartsWith("/me/calendarView", StringComparison.Ordinal))
                return Events.Select(e => (JsonObject)e.DeepClone()).ToList();
            if (url.StartsWith("/me/mailFolders/sentitems/messages", StringComparison.Ordinal))
            {
                var since = Regex.Match(Decoded(url), @"sentDateTime ge (\S+)").Groups[1].Value;
                return SentItems.Where(m => string.CompareOrdinal(m.Req("sentDateTime"), since) >= 0)
                    .OrderByDescending(m => m.Req("sentDateTime"), StringComparer.Ordinal).Select(m => (JsonObject)m.DeepClone()).ToList();
            }
            throw new InvalidOperationException($"unexpected read {url}");
        }

        public bool? Granted(IReadOnlyList<string> scopes) => DirectoryGranted;

        public IReadOnlyList<GraphBatchResponse> BatchGet(IReadOnlyList<string> urls, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null)
        {
            Batches.Add([.. urls]);
            if (ThrottleBatches > 0)
            {
                ThrottleBatches--;
                return [.. urls.Select(u => new GraphBatchResponse(u, HttpStatusCode.TooManyRequests, JsonNode.Parse("""{"error":{"code":"TooManyRequests"}}"""))
                    { RetryAfter = TimeSpan.FromSeconds(30) })];
            }
            return [.. urls.Select(u => new GraphBatchResponse(u, HttpStatusCode.OK, Answer(u)))];
        }

        private JsonObject Answer(string url)
        {
            var text = Decoded(url);
            if (text.StartsWith("https://graph.microsoft.com/v1.0/next/", StringComparison.Ordinal))
            {
                var parts = text["https://graph.microsoft.com/v1.0/next/".Length..].Split('/');
                return Page(Threads[parts[0]], int.Parse(parts[1], System.Globalization.CultureInfo.InvariantCulture), parts[0]);
            }
            if (Regex.Match(text, @"conversationId eq '([^']*)'") is { Success: true } conversation)
                return Page(Threads.GetValueOrDefault(conversation.Groups[1].Value, []), 0, conversation.Groups[1].Value);
            if (Regex.Match(text, @"from/emailAddress/address eq '([^']*)' and receivedDateTime ge (\S+)") is { Success: true } from)
                return new JsonObject
                {
                    ["value"] = new JsonArray([.. FromPerson.GetValueOrDefault(from.Groups[1].Value, [])
                        .Where(m => string.CompareOrdinal(m.Req("receivedDateTime"), from.Groups[2].Value) >= 0)
                        .Select(m => (JsonNode)m.DeepClone())]),
                };
            if (Regex.Match(text, @"^/users\?\$filter=mail eq '([^']*)'") is { Success: true } user)
                return new JsonObject
                {
                    ["value"] = People.Contains(user.Groups[1].Value)
                        ? new JsonArray((JsonNode)new JsonObject { ["displayName"] = "Directory " + user.Groups[1].Value, ["mail"] = user.Groups[1].Value })
                        : new JsonArray(),
                };
            throw new InvalidOperationException($"unexpected batch read {text}");
        }

        private JsonObject Page(List<JsonObject> all, int page, string conversation)
        {
            var items = all.Skip(page * PageSize).Take(PageSize).Select(m => (JsonNode)m.DeepClone()).ToArray();
            var o = new JsonObject { ["value"] = new JsonArray(items) };
            if ((page + 1) * PageSize < all.Count)
                o["@odata.nextLink"] = $"https://graph.microsoft.com/v1.0/next/{conversation}/{page + 1}";
            return o;
        }
    }

    private static ThreadsResult Find(Settings settings, Mailbox graph, int min = 3, int max = 15) =>
        Threads.Find(settings, graph, Now, min, max, _ => { });

    private static ThreadCandidate Only(ThreadsResult r) => Assert.Single(r.Candidates);

    /// <summary>Monday 7 December: three working days quiet on Thursday 10th.</summary>
    private const string Monday = "2026-12-07T10:00:00Z";

    private const string Ask = "Hi Pat,\nCould you send me the figures for Q1 by Friday?\nThanks\nAlex";

    [Fact]
    public void an_ask_three_working_days_quiet_is_a_candidate_with_its_people_text_and_signals()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("m1", "c1", Monday, [Pat], Ask, cc: [Sam, Chris]));
        var c = Only(Find(Config(), graph));
        Assert.Equal("m1", c.MessageId);
        Assert.Equal(3, c.QuietWorkingDays);
        Assert.Equal(2, c.CcCount);
        Assert.Equal(["pat@example.com"], c.To.Select(p => p.Address));
        Assert.Equal("person", c.To[0].Directory);
        Assert.Contains("question", c.Signals);
        Assert.Contains("could you", c.Signals);
        Assert.Contains("by friday", c.Signals);
        Assert.DoesNotContain("Alex", c.Text);   // the signature, from your name, is trimmed
        Assert.False(c.Replied);
        Assert.All(graph.Calls, call => Assert.Equal("GET", call.Method));
    }

    [Fact]
    public void two_working_days_is_too_recent()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("m1", "c1", "2026-12-08T10:00:00Z", [Pat], Ask));
        var r = Find(Config(), graph);
        Assert.Empty(r.Candidates);
        Assert.Equal(1, r.Excluded["too_recent"]);
    }

    [Fact]
    public void the_working_days_skip_a_bank_holiday_and_your_leave()
    {
        var friday = Sent("m1", "c1", "2026-12-04T10:00:00Z", [Pat], Ask);
        var plain = new Mailbox();
        plain.SentItems.Add(friday);
        Assert.Equal(4, Only(Find(Config(), plain)).QuietWorkingDays);

        var away = new Mailbox();
        away.SentItems.Add((JsonObject)friday.DeepClone());
        away.Events.Add(Make.Self("bh", "Bank holiday", "2026-12-07", "00:00", "00:00", endDay: "2026-12-08", isAllDay: true, showAs: "free"));
        away.Events.Add(Make.Self("al", "Annual leave", "2026-12-08", "00:00", "00:00", endDay: "2026-12-09", isAllDay: true, showAs: "oof"));
        var r = Find(Config(), away);
        Assert.Empty(r.Candidates);
        Assert.Equal(1, r.Excluded["too_recent"]);
        Assert.True(r.DaysOffRead);
    }

    [Fact]
    public void the_window_reaches_back_max_working_days_counting_days_off()
    {
        var off = new HashSet<DateOnly> { new(2026, 12, 7) };
        var none = new HashSet<DateOnly>();
        var today = new DateOnly(2026, 12, 10);
        Assert.Equal(4, Threads.Quiet(new DateOnly(2026, 12, 4), today, none));   // Mon, Tue, Wed, Thu; the Friday it was sent isn't counted
        Assert.Equal(3, Threads.Quiet(new DateOnly(2026, 12, 4), today, off));    // Monday off
        Assert.Equal(new DateOnly(2026, 12, 4), Threads.WindowStart(today, 3, off));   // Fri 4th is 3 working days back once Monday's off
        Assert.Equal(new DateOnly(2026, 12, 7), Threads.WindowStart(today, 3, none));
        Assert.Equal(new DateOnly(2026, 12, 7), Threads.WindowEnd(today, 3, none));
        Assert.Equal(new DateOnly(2026, 11, 19), Threads.WindowStart(today, 15, none));
    }

    [Fact]
    public void a_message_older_than_the_window_isnt_read_as_a_candidate()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("old", "c1", "2026-11-10T10:00:00Z", [Pat], Ask));   // 22 working days back
        Assert.Empty(Find(Config(), graph).Candidates);
        Assert.Single(Find(Config(), graph, max: 30).Candidates);   // --max-days for a backtest
    }

    [Fact]
    public void meeting_messages_automatic_replies_and_rule_forwards_are_left_out()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("inv", "c1", Monday, [Pat], "Can you make this?", type: "#microsoft.graph.eventMessageRequest"));
        graph.SentItems.Add(Sent("oof", "c2", Monday, [Pat], "I'm away, can you call Sam?", messageClass: "IPM.Note.Rules.OofTemplate.Microsoft"));
        graph.SentItems.Add(Sent("fw", "c3", Monday, [("Team", "team@example.com")], "FYI - supplier notice below. Please read?", subject: "FW: Maintenance"));
        graph.SentItems.Add(Sent("follow", "c4", Monday, [Pat], "Following?", messageClass: "IPM.Schedule.Meeting.Resp.Tent.Follow"));
        var r = Find(Config(), graph);
        Assert.Empty(r.Candidates);
        Assert.Equal(2, r.Excluded["meeting"]);
        Assert.Equal(2, r.Excluded["automated"]);
    }

    [Fact]
    public void a_group_in_to_more_than_max_recipients_or_only_yourself_is_left_out_and_cc_never_counts()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("g", "c1", Monday, [Everyone], Ask));
        graph.SentItems.Add(Sent("four", "c2", Monday, [Pat, Sam, Chris, Robin], Ask));
        graph.SentItems.Add(Sent("me", "c3", Monday, [("Alex Smith", Me)], Ask));
        graph.SentItems.Add(Sent("three", "c4", Monday, [Pat, Sam, Chris], Ask, cc: [Robin, ("Dee Ray", "dee@example.com"), Everyone]));
        var r = Find(Config(), graph);
        Assert.Equal("three", Only(r).MessageId);
        Assert.Equal(1, r.Excluded["group"]);
        Assert.Equal(1, r.Excluded["crowd"]);
        Assert.Equal(1, r.Excluded["to_self"]);
        Assert.Equal("checked", r.Directory);
    }

    [Fact]
    public void max_recipients_is_a_setting()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("four", "c2", Monday, [Pat, Sam, Chris, Robin], Ask));
        Assert.Single(Find(Config("\n[threads]\nmax_recipients = 4\n"), graph).Candidates);
    }

    [Fact]
    public void without_the_directory_nothing_is_dropped_as_a_group_and_it_says_so()
    {
        var graph = new Mailbox { DirectoryGranted = false };
        graph.SentItems.Add(Sent("g", "c1", Monday, [Everyone], Ask));
        var r = Find(Config(), graph);
        Assert.Equal("unavailable", r.Directory);
        Assert.Equal("unknown", Only(r).To[0].Directory);
        Assert.DoesNotContain(graph.Batches, b => b.Any(u => u.StartsWith("/users", StringComparison.Ordinal)));
    }

    [Fact]
    public void external_people_are_left_out_unless_external_is_on()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("x", "c1", Monday, [Vendor], Ask));
        var off = Find(Config(), graph);
        Assert.Empty(off.Candidates);
        Assert.Equal(1, off.Excluded["external"]);
        var on = Only(Find(Config("\n[threads]\nexternal = true\n"), graph));
        Assert.True(on.To[0].External);
        Assert.Equal("unknown", on.To[0].Directory);   // outside: never looked up
    }

    [Fact]
    public void a_question_mark_in_quoted_text_doesnt_count()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("q", "c1", Monday, [Pat], "Noted, I'll pick it up.\n\nOn Fri 4 Dec 2026, Pat Lee wrote:\nCan you look at this?", subject: "RE: Rota"));
        graph.SentItems.Add(Sent("q2", "c2", Monday, [Pat], "Done.\n> Could you check it?", subject: "RE: Access"));
        graph.SentItems.Add(Sent("link", "c3", Monday, [Pat], "Here's the page https://wiki.example/page?id=4 for reference.", subject: "Wiki"));
        var r = Find(Config(), graph);
        Assert.Empty(r.Candidates);
        Assert.Equal(3, r.Excluded["no_signal"]);
    }

    [Fact]
    public void fyis_and_short_thanks_are_left_out()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("fyi", "c1", Monday, [Pat], "Could you have a look when you get a chance?", subject: "RE: FYI new process"));
        graph.SentItems.Add(Sent("np", "c2", Monday, [Pat], "Sharing the notes, please read. No need to reply.", subject: "Notes"));
        graph.SentItems.Add(Sent("ty", "c3", Monday, [Pat], "Thanks Pat, that's great, please go ahead.", subject: "RE: Plan"));
        var r = Find(Config(), graph);
        Assert.Empty(r.Candidates);
        Assert.Equal(3, r.Excluded["fyi"]);
    }

    [Fact]
    public void only_the_newest_message_you_sent_in_a_conversation_counts()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("first", "c1", "2026-12-01T10:00:00Z", [Pat], Ask));
        graph.SentItems.Add(Sent("later", "c1", "2026-12-09T10:00:00Z", [Pat], "Any update on this?"));
        var r = Find(Config(), graph);
        Assert.Empty(r.Candidates);   // the later one replaces it, and is only a day quiet
        Assert.Equal(1, r.Excluded["too_recent"]);

        var older = new Mailbox();
        older.SentItems.Add(Sent("first", "c1", "2026-12-01T10:00:00Z", [Pat], Ask));
        older.SentItems.Add(Sent("later", "c1", Monday, [Pat], "Any update on this?"));
        var c = Only(Find(Config(), older));
        Assert.Equal("later", c.MessageId);
        Assert.Contains("any update", c.Signals);
    }

    [Fact]
    public void a_reply_from_the_person_asked_from_someone_else_and_from_you()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        graph.SentItems.Add(Sent("b", "cb", Monday, [Sam], Ask));
        graph.SentItems.Add(Sent("c", "cc", Monday, [Chris], Ask));
        graph.SentItems.Add(Sent("d", "cd", Monday, [Robin], Ask));
        graph.Threads["ca"] = [Msg("a0", "ca", "2026-12-05T10:00:00Z", Pat), Sent("a", "ca", Monday, [Pat], Ask), Msg("a1", "ca", "2026-12-08T11:00:00Z", Pat)];
        graph.Threads["cb"] = [Sent("b", "cb", Monday, [Sam], Ask), Msg("b1", "cb", "2026-12-08T11:00:00Z", Chris)];
        graph.Threads["cc"] = [Sent("c", "cc", Monday, [Chris], Ask), Msg("c1", "cc", "2026-12-08T11:00:00Z", ("Alex Smith", Me))];   // yours, moved out of Sent Items
        graph.Threads["cd"] = [Sent("d", "cd", Monday, [Robin], Ask), Msg("d1", "cd", "2026-12-08T11:00:00Z", Robin, "IPM.Note.Rules.OofTemplate.Microsoft"),
                               Msg("d2", "cd", "2026-12-08T12:00:00Z", Robin, draft: true)];
        var r = Find(Config(), graph);
        var byId = r.Candidates.ToDictionary(c => c.MessageId);
        Assert.True(byId["a"].Replied);
        Assert.False(byId["a"].RepliedByOther);
        Assert.Equal("a1", byId["a"].Reply!.Id);   // the earlier message from Pat isn't a reply
        Assert.True(byId["a"].ReplyByAsked);
        Assert.False(byId["b"].Replied);
        Assert.True(byId["b"].RepliedByOther);
        Assert.False(byId["b"].ReplyByAsked);
        Assert.False(byId.ContainsKey("c"));   // your own later message isn't a reply: it replaces the ask
        Assert.Equal(1, r.Excluded["replaced"]);
        Assert.False(byId["d"].Replied);   // an automatic reply and a draft aren't replies
        Assert.True(byId["d"].AutoReplied);
    }

    [Fact]
    public void conversations_are_read_in_batches_following_each_page()
    {
        var graph = new Mailbox { PageSize = 2 };
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        graph.SentItems.Add(Sent("b", "cb", Monday, [Sam], Ask));
        graph.Threads["ca"] = [Sent("a", "ca", Monday, [Pat], Ask), Msg("x1", "ca", "2026-12-07T11:00:00Z", ("Alex Smith", Me), draft: true),
                               Msg("x2", "ca", "2026-12-07T12:00:00Z", ("Alex Smith", Me), draft: true), Msg("x3", "ca", "2026-12-08T11:00:00Z", Pat)];
        graph.Threads["cb"] = [Sent("b", "cb", Monday, [Sam], Ask)];
        var r = Find(Config(), graph);
        Assert.True(r.Candidates.Single(c => c.MessageId == "a").Replied);   // the reply was on the second page
        var conversationBatches = graph.Batches.Where(b => b.Any(u => u.Contains("conversationId+eq", StringComparison.Ordinal) || u.Contains("/next/", StringComparison.Ordinal))).ToList();
        Assert.Equal(2, conversationBatches.Count);
        Assert.Equal(2, conversationBatches[0].Count);   // both conversations in one batch
        Assert.Single(conversationBatches[1]);   // then the next page of the long one
        Assert.Equal(3, r.BatchRounds);   // the two conversation rounds, then each person's mail since
        Assert.Equal(5, r.BatchedRequests);
    }

    [Fact]
    public void what_each_person_sent_since_the_ask_elsewhere_is_contact_since()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        graph.FromPerson["pat@example.com"] =
        [
            Msg("p0", "other", "2026-12-04T09:00:00Z", Pat),   // before the ask
            Msg("p1", "other", "2026-12-08T09:00:00Z", Pat, preview: "About the figures: attached."),
            Msg("p2", "ca", "2026-12-08T10:00:00Z", Pat),   // in the ask's own conversation: a reply, not contact
            Msg("p3", "x", "2026-12-08T11:00:00Z", Pat, "IPM.Note.Rules.OofTemplate.Microsoft"),
        ];
        var c = Only(Find(Config(), graph));
        var contact = Assert.Single(c.To[0].ContactSince);
        Assert.Equal("p1", contact.Message.Id);
        Assert.Equal("About the figures: attached.", contact.Preview);
    }

    [Fact]
    public void a_personnel_thread_keeps_its_text_out_of_the_json()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("p", "cp", Monday, [Pat], "Could you send me your notes before the meeting?", subject: "Your mid-year review"));
        graph.SentItems.Add(Sent("n", "cn", Monday, [Sam], "Can you check the Bluebird numbers?", subject: "Numbers"));
        graph.FromPerson["pat@example.com"] = [Msg("p1", "other", "2026-12-08T09:00:00Z", Pat, preview: "Sure, will do")];
        var r = Find(Config("\n[threads]\nnever_terms = [\"Bluebird\"]\n"), graph);
        var json = Threads.Json(r, 1.0, 5);
        var candidates = json["candidates"]!.AsArray().Select(c => c!.AsObject()).ToDictionary(c => c.Req("message_id"));
        Assert.Null(candidates["p"]["text"]);
        Assert.Equal("personnel", candidates["p"].Str("sensitive_why"));
        Assert.Null(candidates["p"]["to"]![0]!["contact_since"]![0]!["preview"]);
        Assert.True(candidates["p"]["to"]![0]!["contact_since"]![0]!["sensitive"]!.GetValue<bool>());
        Assert.Null(candidates["n"]["text"]);
        Assert.Equal("never_terms", candidates["n"].Str("sensitive_why"));
        Assert.Equal("Your mid-year review", candidates["p"].Str("subject"));   // the subject stays, as the queue item's does
        Assert.DoesNotContain("notes before", json.ToJsonString());
    }

    [Fact]
    public void the_json_carries_what_the_pack_needs()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        graph.Threads["ca"] = [Sent("a", "ca", Monday, [Pat], Ask), Msg("a1", "ca", "2026-12-08T11:00:00Z", Sam)];
        graph.FromPerson["pat@example.com"] = [Msg("p1", "other", "2026-12-08T09:00:00Z", Pat, subject: "Figures", preview: "Attached.")];
        var json = Threads.Json(Find(Config(), graph), 2.34, 7);
        Assert.Equal("them", json.Str("waiting_on"));
        Assert.Equal("2026-11-19", json.Get("window").Str("from"));
        Assert.Equal("2026-12-07", json.Get("window").Str("to"));
        Assert.Equal("calendar", json.Get("window").Str("days_off"));
        Assert.Equal(2.3, json["took_seconds"]!.GetValue<double>());
        var c = json["candidates"]![0]!.AsObject();
        Assert.Equal("ca|<a@example.com>", c.Str("key"));
        Assert.Equal("mail", c.Str("channel"));
        Assert.Equal("<a@example.com>", c.Str("internet_message_id"));
        Assert.Equal("https://outlook.example/a", c.Str("web_link"));
        Assert.Equal("2026-12-07T10:00:00+00:00", c.Str("sent"));
        Assert.Equal(3, c["quiet_working_days"]!.GetValue<int>());
        Assert.Equal("Pat Lee", c["to"]![0].Str("name"));
        Assert.True(c["replied_by_other"]!.GetValue<bool>());
        Assert.Equal("sam@example.com", c["reply"].Get("from").Str("address"));
        Assert.False(c["reply"]!["by_asked"]!.GetValue<bool>());
        Assert.NotNull(c["to"]![0]!["contact_since"]);
        // 1.46.0: what the kit's quiet lane needs besides: who asked, the day asked, and each contact's thread and subject.
        Assert.Equal("Alex Smith", c["from"].Str("name"));
        Assert.Equal(Me, c["from"].Str("address"));
        Assert.Equal("2026-12-07", c.Str("asked"));
        var contact = c["to"]![0]!["contact_since"]![0]!.AsObject();
        Assert.Equal(("other", "Figures", "Attached."), (contact.Str("conversation_id"), contact.Str("subject"), contact.Str("preview")));
        Assert.False(contact["sensitive"]!.GetValue<bool>());
    }

    [Fact]
    public void own_sent_lists_your_messages_in_the_conversation_oldest_first_without_drafts()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        graph.SentItems.Add(Sent("b", "cb", Monday, [Sam], Ask));
        graph.Threads["ca"] =
        [
            Sent("a", "ca", Monday, [Pat], Ask),   // Graph doesn't order a conversation: the reader does
            Msg("a0", "ca", "2026-11-26T09:00:00Z", ("Alex Smith", Me), subject: "Budget for Q1"),   // your first, before the window
            Msg("p1", "ca", "2026-11-30T09:00:00Z", Pat),
            Msg("a1", "ca", "2026-12-02T09:00:00Z", ("Alex Smith", Me), draft: true),   // a draft isn't sent
            Msg("a2", "ca", "2026-12-03T09:00:00Z", ("Alex Smith", Me), "IPM.Note.Rules.OofTemplate.Microsoft"),   // nor an automatic reply
        ];
        graph.Threads["cb"] = [Sent("b", "cb", Monday, [Sam], Ask)];
        var r = Find(Config(), graph);
        var byId = r.Candidates.ToDictionary(c => c.MessageId);
        Assert.Equal([new DateTime(2026, 11, 26, 9, 0, 0, DateTimeKind.Utc), new DateTime(2026, 12, 7, 10, 0, 0, DateTimeKind.Utc)],
            byId["a"].OwnSentUtc.Select(d => DateTime.SpecifyKind(d, DateTimeKind.Utc)));
        Assert.Single(byId["b"].OwnSentUtc);   // one message: one date, the ask's

        var json = Threads.Json(r, 1, 1);
        var a = json["candidates"]!.AsArray().Select(c => c!.AsObject()).Single(c => c.Str("message_id") == "a");
        Assert.Equal(["2026-11-26", "2026-12-07"], a["own_sent"]!.AsArray().Select(d => d!.GetValue<string>()));
        var b = json["candidates"]!.AsArray().Select(c => c!.AsObject()).Single(c => c.Str("message_id") == "b");
        Assert.Equal(["2026-12-07"], b["own_sent"]!.AsArray().Select(d => d!.GetValue<string>()));
        Assert.Equal("2026-12-07", b.Str("asked"));   // the rest unchanged
    }

    private static SettleOptions Settled(DateTime wakeUtc, Func<DateTime> utcNow, Action<TimeSpan> waited) => new()
    {
        Settling = new Settling(new Wakes(wakeUtc), utcNow, TimeSpan.Zero),
        Window = TimeSpan.FromMinutes(5),
        What = "threads read",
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
        var code = Cli.ThreadsCommand(Cli.Parse(["threads", .. argv]), settings, graph, host, settle);
        return (code, output.ToString(), error.ToString());
    }

    [Fact]
    public void a_429_in_the_settling_window_is_tried_again_quietly()
    {
        var graph = new Mailbox { ThrottleBatches = 1 };
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        var utc = new DateTime(2026, 12, 10, 9, 0, 30, DateTimeKind.Utc);
        var waits = new List<TimeSpan>();
        var settings = Config();
        var (code, output, _) = Command(settings, graph, ["--waiting-on", "them", "--json"], Settled(utc.AddSeconds(-30), () => utc, w => { waits.Add(w); utc += w; }));
        Assert.Equal(0, code);
        Assert.Single(waits);
        Assert.Single(PyJson.Parse(output)!["candidates"]!.AsArray());
        var log = File.ReadAllText(settings.LogFile);
        Assert.True(log.Contains("settle: held, not notified: threads read failed", StringComparison.Ordinal), log);
        Assert.Contains("throttled", log);
    }

    [Fact]
    public void a_429_outside_the_settling_window_fails_with_exit_1()
    {
        var graph = new Mailbox { ThrottleBatches = 5 };
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        var utc = new DateTime(2026, 12, 10, 9, 0, 0, DateTimeKind.Utc);
        var (code, output, error) = Command(Config(), graph, ["--waiting-on", "them", "--json"], Settled(utc.AddHours(-2), () => utc, _ => { }));
        Assert.Equal(1, code);
        Assert.Equal("", output);
        Assert.Contains("threads: failed", error);
    }

    [Fact]
    public void the_command_prints_json_alone_writes_a_file_and_refuses_waiting_on_me()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("a", "ca", Monday, [Pat], Ask));
        var settings = Config();
        var (code, output, _) = Command(settings, graph, ["--waiting-on", "them", "--json"]);
        Assert.Equal(0, code);
        Assert.Equal("them", PyJson.Parse(output).Str("waiting_on"));

        var file = Path.Combine(dir.Path, "out", "threads.json");
        (code, output, _) = Command(settings, graph, ["--out", file]);
        Assert.Equal(0, code);
        Assert.Contains("1 ask of yours quiet 3-15 working days", output);
        Assert.Single(PyJson.Parse(File.ReadAllText(file))!["candidates"]!.AsArray());

        (code, output, _) = Command(settings, graph, []);
        Assert.Equal(0, code);
        Assert.Contains("Pat Lee: Budget for Q1", output);

        string error;
        (code, _, error) = Command(settings, graph, ["--waiting-on", "me"]);
        Assert.Equal(2, code);
        Assert.Contains("isn't built yet", error);
        (code, _, _) = Command(settings, graph, ["--max-days", "61"]);
        Assert.Equal(2, code);
        Assert.Throws<UsageException>(() => Cli.Parse(["threads", "--waiting-on", "us"]));
        Assert.Throws<UsageException>(() => Cli.Parse(["threads", "--json", "--out", "x.json"]));
        Assert.All(graph.Calls, call => Assert.Equal("GET", call.Method));
    }

    [Fact]
    public void the_settings_have_their_defaults_and_are_read_strictly()
    {
        var t = Config().Threads;
        Assert.Equal((3, 15, 3, false, true, "User.ReadBasic.All"), (t.MinWorkingDays, t.MaxWorkingDays, t.MaxRecipients, t.External, t.RequireSignal, t.LookupScope));
        Assert.Contains(@"^FYI\b", t.SkipSubjects);
        var set = Config("\n[threads]\nmin_working_days = 2\nmax_working_days = 10\nlookup_scope = \"User.Read.All\"\nskip_people = ['^noreply@']\n").Threads;
        Assert.Equal((2, 10, "User.Read.All"), (set.MinWorkingDays, set.MaxWorkingDays, set.LookupScope));
        Assert.Throws<SettingsException>(() => Config("\n[threads]\nmax_working_days = 16\n"));
        Assert.Throws<SettingsException>(() => Config("\n[threads]\nmin_working_days = 5\nmax_working_days = 4\n"));
        Assert.Throws<SettingsException>(() => Config("\n[threads]\nexternal = \"yes\"\n"));
        Assert.Throws<SettingsException>(() => Config("\n[threads]\nskip_subjects = ['(']\n"));
        Assert.Throws<SettingsException>(() => Config("\n[threads]\nwindow = 3\n"));
    }

    [Fact]
    public void skip_people_are_never_counted_as_asked()
    {
        var graph = new Mailbox();
        graph.SentItems.Add(Sent("a", "ca", Monday, [("Service desk", "servicedesk@example.com")], Ask));
        graph.SentItems.Add(Sent("b", "cb", Monday, [("Service desk", "servicedesk@example.com"), Pat], Ask));
        var r = Find(Config("\n[threads]\nskip_people = ['^servicedesk@']\n"), graph);
        Assert.Equal(1, r.Excluded["skip_people"]);
        Assert.Equal(["pat@example.com"], Only(r).To.Select(p => p.Address));
    }

    [Fact]
    public void the_batch_default_reads_each_url_and_keeps_a_refusal_as_its_answer()
    {
        var fake = new Refusing();
        var answers = ((IGraph)fake).BatchGet(["/me/messages/ok", "/me/messages/gone"]);
        Assert.True(answers[0].IsSuccess);
        Assert.Equal(HttpStatusCode.NotFound, answers[1].Status);
        Assert.Throws<GraphRequestException>(() => answers[1].Json());
    }

    private sealed class Refusing : IGraph
    {
        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null) =>
            url.EndsWith("gone", StringComparison.Ordinal)
                ? throw new GraphRequestException(HttpStatusCode.NotFound, "GET", url, """{"error":{"code":"ErrorItemNotFound"}}""")
                : new JsonObject { ["id"] = "ok" };

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null) => [];
    }
}
