using System.Globalization;
using System.Text.Json.Nodes;
using M365Graph;
using PyCompat;

namespace MailTriage;

/// <summary>One person asked about: who as given (a full name, an address, or "Name &lt;address&gt;"), the time from which
/// their mail counts (UTC), and an optional key the caller gets back.</summary>
public sealed record WhoSince(string Who, DateTime SinceUtc, string Since, string? Key);

/// <summary>One message from a person since their date, as `written-since` reports it.</summary>
public sealed record WrittenMessage(ThreadMessage Message, string ToYou, string? Preview, string? SensitiveWhy);

/// <summary>What `written-since` found for one person.</summary>
public sealed class WrittenPerson
{
    public required WhoSince Asked { get; init; }

    /// <summary>"resolved", "unresolved" or "ambiguous".</summary>
    public string Status { get; set; } = "unresolved";

    /// <summary>Why it's unresolved: "not_found", "directory_unavailable" or "invalid_address"; null otherwise.</summary>
    public string? Reason { get; set; }

    public string? Name { get; set; }
    public string? Address { get; set; }
    public List<(string Name, string Address)> Candidates { get; } = [];
    public List<WrittenMessage> Messages { get; } = [];

    /// <summary>Graph had more of their mail since than the page read (<see cref="WrittenSince.Top"/>).</summary>
    public bool More { get; set; }

    public Dictionary<string, int> Excluded { get; } = new(StringComparer.Ordinal);

    public void Exclude(string why) => Excluded[why] = Excluded.GetValueOrDefault(why) + 1;
}

public sealed class WrittenSinceResult
{
    public required DateOnly Today { get; init; }
    public string Directory { get; set; } = "not needed";
    public List<WrittenPerson> People { get; } = [];
    public long BatchedRequests { get; set; }
    public long BatchRounds { get; set; }
}

/// <summary>`mail-triage written-since` (1.46.0): for each person, with a date, the mail they've sent you since then: the
/// quiet-threads design's "written to you since" (decision 7), for every `[Waiting: Name, ...]` item, hand-added ones
/// included. Reads only: a name is looked up in the directory ([threads] lookup_scope) in one /$batch, then each person's
/// mail since, in any folder, in another (the 1.44.0 conversation reader's From read). Automatic replies, meeting
/// messages, drafts and your own messages are left out and counted. A message whose subject or first words match
/// [threads] personnel_patterns or never_terms keeps its preview out. Nothing is written to the mailbox, and nothing is
/// stored.</summary>
public static class WrittenSince
{
    /// <summary>Each person's newest messages read, at most; `more` says when there were others.</summary>
    public const int Top = 25;

    /// <summary>Directory matches listed for an ambiguous name, at most.</summary>
    public const int CandidatesMax = 10;

    public const string Fields = Conversations.Fields + ",toRecipients,ccRecipients";

    private static readonly PyRegex Address = PyRegex.Get(@"^[^@\s<>""',;]+@[^@\s<>""',;]+\.[^@\s<>""',;]+$");
    private static readonly PyRegex Bracketed = PyRegex.Get(@"^(?P<name>[^<>]*)<(?P<address>[^<>]+)>\s*$");

    /// <summary>A since given as a date (YYYY-MM-DD: from the start of that local day) or as an ISO time with its offset;
    /// null when it's neither.</summary>
    public static (DateTime Utc, string Shown)? ParseSince(string text)
    {
        text = text.Trim();
        if (DateOnly.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var day))
        {
            var zone = Clock.Provider.LocalTimeZone;
            var utc = TimeZoneInfo.ConvertTimeToUtc(DateTime.SpecifyKind(day.ToDateTime(TimeOnly.MinValue), DateTimeKind.Unspecified), zone);
            return (utc, PyTime.Iso(day));
        }
        if (text.Length > 10 && text.Contains('T') && (text.EndsWith('Z') || PyRegex.IsMatch(@"[+-]\d{2}:?\d{2}$", text))
            && DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out var when))
            return (when.UtcDateTime, Threads.Local(when.UtcDateTime));
        return null;
    }

    /// <summary>The list given with --in: a JSON array of {"who": "...", "since": "...", "key": "..." (optional)}. Throws
    /// UsageException with what's wrong.</summary>
    public static List<WhoSince> ReadList(string json)
    {
        JsonNode? root;
        try
        {
            root = JsonNode.Parse(json);
        }
        catch (System.Text.Json.JsonException error)
        {
            throw new UsageException($"--in isn't JSON: {error.Message}");
        }
        if (root is not JsonArray items)
            throw new UsageException("--in should be a JSON list of {\"who\": ..., \"since\": ...}");
        var list = new List<WhoSince>();
        for (var i = 0; i < items.Count; i++)
        {
            if (items[i] is not JsonObject o || o.Str("who") is not { } who || o.Str("since") is not { } since)
                throw new UsageException($"--in item {i + 1} should have \"who\" and \"since\" (strings)");
            if (o.Get("key") is { } k && o.Str("key") is null)
                throw new UsageException($"--in item {i + 1}: \"key\" should be a string");
            list.Add(One(who, since, o.Str("key"), $"--in item {i + 1}"));
        }
        return list;
    }

    /// <summary>The pairs given with --who and --since: one --since for every --who, or one --since for all of them.</summary>
    public static List<WhoSince> Pairs(IReadOnlyList<string> who, IReadOnlyList<string> since)
    {
        if (who.Count == 0)
            throw new UsageException("give --who NAME --since DATE (repeatable), or --in FILE");
        if (since.Count != who.Count && since.Count != 1)
            throw new UsageException($"give one --since for each --who ({who.Count}), or one for all of them");
        return [.. who.Select((w, i) => One(w, since.Count == 1 ? since[0] : since[i], null, $"--who {Py.ReprString(w)}"))];
    }

    private static WhoSince One(string who, string since, string? key, string where)
    {
        if (who.Trim().Length == 0)
            throw new UsageException($"{where}: who is empty");
        if (ParseSince(since) is not { } at)
            throw new UsageException($"{where}: since {Py.ReprString(since)} should be a date (YYYY-MM-DD) or an ISO time with its offset");
        return new WhoSince(who.Trim(), at.Utc, at.Shown, key);
    }

    /// <summary>Who as given, split: ("Name", null), (null, "address") or, for "Name &lt;address&gt;", both.</summary>
    public static (string? Name, string? Address) Split(string who)
    {
        if (Bracketed.MatchGroups(who.Trim()) is { } m)
            return (m.Group("name")!.Trim().Trim('"').Trim() is { Length: > 0 } n ? n : null, m.Group("address")!.Trim().ToLowerInvariant());
        return who.Contains('@') ? (null, who.Trim().ToLowerInvariant()) : (who.Trim(), null);
    }

    /// <summary>The read itself (see the class).</summary>
    public static WrittenSinceResult Find(Settings settings, IGraph graph, IReadOnlyList<WhoSince> asked, DateTime now, Action<string> log)
    {
        var config = settings.Threads;
        var reader = new ReadOnlyGraph(graph);
        var result = new WrittenSinceResult { Today = DateOnly.FromDateTime(now) };
        var names = new List<(WrittenPerson Person, string Name)>();
        foreach (var a in asked)
        {
            var person = new WrittenPerson { Asked = a };
            result.People.Add(person);
            var (name, address) = Split(a.Who);
            if (address is not null)
            {
                if (!Address.IsMatch(address))
                {
                    person.Reason = "invalid_address";
                    continue;
                }
                person.Status = "resolved";
                person.Address = address;
                person.Name = name;
            }
            else
                names.Add((person, name!));
        }

        Resolve(settings, reader, names, result, log);
        var conversations = new Conversations(reader);
        var since = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        foreach (var p in result.People.Where(p => p.Status == "resolved"))
            since[p.Address!] = since.TryGetValue(p.Address!, out var was) && was < p.Asked.SinceUtc ? was : p.Asked.SinceUtc;
        if (since.Count > 0)
        {
            var addresses = since.Keys.ToList();
            var more = new bool[addresses.Count];
            var pages = conversations.ReadAll([.. addresses.Select(a => Conversations.FromUrl(a, since[a], Top, Fields))], follow: false, more);
            var own = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (settings.Email is { } me)
                own.Add(me);
            for (var i = 0; i < addresses.Count; i++)
                foreach (var p in result.People.Where(p => p.Status == "resolved" && string.Equals(p.Address, addresses[i], StringComparison.OrdinalIgnoreCase)))
                {
                    var raw = pages[i].Select(m => (Raw: m, Message: Conversations.ToMessage(m))).Where(x => x.Message.Utc >= p.Asked.SinceUtc)
                        .OrderByDescending(x => x.Message.Utc).ToList();
                    p.More = more[i];
                    foreach (var (m, message) in raw)
                    {
                        if (message.IsDraft)
                            p.Exclude("draft");
                        else if (message.IsMeeting)
                            p.Exclude("meeting");
                        else if (message.IsAutomated)
                            p.Exclude("automated");
                        else if (own.Contains(message.FromAddress))
                            p.Exclude("own");
                        else
                        {
                            var why = Threads.SensitiveWhy(message.Subject, message.Preview, config);
                            p.Messages.Add(new WrittenMessage(message, ToYou(m, own), why is null ? Threads.Cut(message.Preview.Trim(), Threads.PreviewMax) : null, why));
                        }
                    }
                    if (p.Name is null)
                        p.Name = p.Messages.Select(x => x.Message.FromName).FirstOrDefault(n => n.Length > 0);
                }
        }
        result.BatchedRequests += conversations.Requests;
        result.BatchRounds += conversations.Rounds;
        return result;
    }

    /// <summary>How the message reached you: "to" (you're in To), "cc" (in CC), or "other" (neither: through a list, or BCC);
    /// "unknown" when your address isn't in the settings.</summary>
    public static string ToYou(JsonObject m, IReadOnlySet<string> own)
    {
        if (own.Count == 0)
            return "unknown";
        bool In(string field) => m.Get(field).Objects().Any(r => own.Contains(r.Get("emailAddress").StrOr("address")));
        return In("toRecipients") ? "to" : In("ccRecipients") ? "cc" : "other";
    }

    /// <summary>Each name looked up in the directory with [threads] lookup_scope, in one /$batch: an exact display name
    /// (ignoring case) wins; else the one name starting with it. None is unresolved (not_found), several ambiguous. When
    /// the directory can't be read (not granted, or refused), every name is unresolved (directory_unavailable).</summary>
    private static void Resolve(Settings settings, IGraph graph, List<(WrittenPerson Person, string Name)> names, WrittenSinceResult result, Action<string> log)
    {
        if (names.Count == 0)
            return;
        var distinct = names.Select(n => n.Name).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        var found = new Dictionary<string, List<(string Name, string Address)>>(StringComparer.OrdinalIgnoreCase);
        try
        {
            string[] scopes = [settings.Threads.LookupScope];
            if (graph.Granted(scopes) == false)
                throw new SignInNeededException($"{scopes[0]} isn't granted");
            var answers = graph.BatchGet([.. distinct.Select(UserUrl)], scopes);
            result.BatchRounds++;
            result.BatchedRequests += distinct.Count;
            for (var i = 0; i < distinct.Count; i++)
                found[distinct[i]] = [.. answers[i].Json().Get("value").Objects()
                    .Select(u => (Name: u.StrOr("displayName"), Address: (u.Str("mail") ?? u.StrOr("userPrincipalName")).ToLowerInvariant()))
                    .Where(u => u.Address.Length > 0)
                    .DistinctBy(u => u.Address)];
            result.Directory = "checked";
        }
        catch (Exception error) when (error is SignInNeededException || error is GraphRequestException { Throttled: false })
        {
            log($"written-since: the directory couldn't be read ({error.GetType().Name}), so names aren't resolved; give addresses");
            result.Directory = "unavailable";
            foreach (var (p, _) in names)
                p.Reason = "directory_unavailable";
            return;
        }
        foreach (var (p, name) in names)
        {
            var all = found.GetValueOrDefault(name, []);
            var exact = all.Where(u => string.Equals(u.Name.Trim(), name, StringComparison.OrdinalIgnoreCase)).ToList();
            var matches = exact.Count > 0 ? exact : all;
            switch (matches.Count)
            {
                case 0:
                    p.Reason = "not_found";
                    break;
                case 1:
                    p.Status = "resolved";
                    (p.Name, p.Address) = matches[0];
                    break;
                default:
                    p.Status = "ambiguous";
                    p.Candidates.AddRange(matches.Take(CandidatesMax));
                    break;
            }
        }
    }

    /// <summary>The directory read for a name: anyone whose display name starts with it (which takes in the exact name).</summary>
    public static string UserUrl(string name) =>
        "/users?" + Url.Encode([
            ("$filter", $"startswith(displayName,'{Conversations.Quote(name)}')"),
            ("$select", "displayName,mail,userPrincipalName"),
            ("$top", (CandidatesMax + 1).ToString(CultureInfo.InvariantCulture)),
        ]);

    /// <summary>The output (see the README for each field).</summary>
    public static JsonObject Json(WrittenSinceResult r, double seconds, long? calls)
    {
        var people = new JsonArray();
        foreach (var p in r.People)
        {
            var messages = new JsonArray();
            foreach (var w in p.Messages)
                messages.Add((JsonNode)new JsonObject
                {
                    ["received"] = Threads.Local(w.Message.Utc),
                    ["subject"] = w.Message.Subject,
                    ["conversation_id"] = w.Message.ConversationId,
                    ["message_id"] = w.Message.Id,
                    ["internet_message_id"] = w.Message.InternetMessageId,
                    ["web_link"] = w.Message.WebLink,
                    ["to_you"] = w.ToYou,
                    ["preview"] = w.Preview,
                    ["sensitive"] = w.SensitiveWhy is not null,
                    ["sensitive_why"] = w.SensitiveWhy,
                });
            var excluded = new JsonObject();
            foreach (var (why, n) in p.Excluded.OrderBy(e => e.Key, StringComparer.Ordinal))
                excluded[why] = n;
            var candidates = new JsonArray();
            foreach (var (name, address) in p.Candidates)
                candidates.Add((JsonNode)new JsonObject { ["name"] = name, ["address"] = address });
            people.Add((JsonNode)new JsonObject
            {
                ["key"] = p.Asked.Key,
                ["who"] = p.Asked.Who,
                ["since"] = p.Asked.Since,
                ["status"] = p.Status,
                ["reason"] = p.Reason,
                ["name"] = p.Name,
                ["address"] = p.Address,
                ["candidates"] = candidates,
                ["count"] = p.Messages.Count,
                ["more"] = p.More,
                ["messages"] = messages,
                ["excluded"] = excluded,
            });
        }
        return new JsonObject
        {
            ["channel"] = "mail",
            ["today"] = PyTime.Iso(r.Today),
            ["directory"] = r.Directory,
            ["read"] = new JsonObject { ["batched_requests"] = r.BatchedRequests, ["batch_rounds"] = r.BatchRounds },
            ["people"] = people,
            ["took_seconds"] = Math.Round(seconds, 1),
            ["graph_calls"] = calls is { } n2 ? JsonValue.Create(n2) : null,
        };
    }
}
