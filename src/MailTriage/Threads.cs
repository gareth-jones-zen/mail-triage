using System.Globalization;
using System.Text.Json.Nodes;
using M365Graph;
using PyCompat;
using Tomlyn.Model;
using WinBackground;

namespace MailTriage;

/// <summary>[threads] (1.44.0): which of your own emails `threads --waiting-on them` counts as an ask still waiting for a
/// reply. All optional; read strictly. Patterns are Python's dialect, matched ignoring case.</summary>
public sealed class ThreadsSettings
{
    public static readonly string[] Keys =
    [
        "min_working_days", "max_working_days", "max_recipients", "external", "require_signal", "skip_people", "skip_subjects",
        "skip_phrases", "ask_phrases", "personnel_patterns", "never_terms", "lookup_scope",
    ];

    /// <summary>The furthest back a window may reach from the settings (GJ, 11 Dec 2026: at most 15 working days, no
    /// backfill once switched on). `--max-days` on the command line may go further, for a one-off backtest.</summary>
    public const int MostWorkingDays = 15;

    /// <summary>`--max-days`' own limit.</summary>
    public const int MostBacktestDays = 60;

    public static readonly IReadOnlyList<string> DefaultSkipSubjects = [@"^FYI\b", @"\bfor info\b", @"\bno action\b"];
    public static readonly IReadOnlyList<string> DefaultSkipPhrases = [@"\bno need to reply\b", @"\bnothing needed\b"];

    public static readonly IReadOnlyList<string> DefaultAskPhrases =
    [
        @"\bcan you\b", @"\bcould you\b", @"\bwould you\b", @"\bplease\b", @"\blet me know\b", @"\bany update",
        @"\bby (?:(?:mon|tues|wednes|thurs|fri|satur|sun)day|tomorrow|tonight|eod|cob|end of (?:the )?(?:day|week|month)|next week|"
        + @"\d{1,2}(?:st|nd|rd|th)?(?: (?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*)?|\d{1,2}/\d{1,2}(?:/\d{2,4})?)\b",
        @"\bwhen can\b",
    ];

    /// <summary>Decision 8 (GJ, 11 Dec 2026): a thread matching these keeps its text out of the output.</summary>
    public static readonly IReadOnlyList<string> DefaultPersonnel =
    [
        @"\breviews?\b", @"\bperformance\b", @"\bsick(?:ness)?\b", @"\babsences?\b", @"\bdisciplinary\b", @"\bgrievances?\b",
        @"\bsalar(?:y|ies)\b", @"\bpay\b", @"\bhealth\b", @"\bfamily\b",
    ];

    /// <summary>N: an ask is proposed once this many working days have passed with no reply (GJ: 3 for mail).</summary>
    public int MinWorkingDays { get; set; } = 3;

    /// <summary>How far back the window reaches, in working days (at most <see cref="MostWorkingDays"/>).</summary>
    public int MaxWorkingDays { get; set; } = MostWorkingDays;

    /// <summary>More people than this in To isn't an ask of anyone in particular. CC never counts as asked.</summary>
    public int MaxRecipients { get; set; } = 3;

    /// <summary>Asks of people outside your domains (GJ: off to start).</summary>
    public bool External { get; set; }

    /// <summary>A message with no ask signal (a `?`, a request phrase) isn't a candidate.</summary>
    public bool RequireSignal { get; set; } = true;

    /// <summary>Addresses never counted as asked (patterns matched against the address).</summary>
    public List<string> SkipPeople { get; set; } = [];

    public List<string> SkipSubjects { get; set; } = [.. DefaultSkipSubjects];
    public List<string> SkipPhrases { get; set; } = [.. DefaultSkipPhrases];
    public List<string> AskPhrases { get; set; } = [.. DefaultAskPhrases];
    public List<string> PersonnelPatterns { get; set; } = [.. DefaultPersonnel];

    /// <summary>Words that keep a thread's text out, as the personnel patterns do: matched as whole words, ignoring case.</summary>
    public List<string> NeverTerms { get; set; } = [];

    /// <summary>The permission the directory is read with, to tell a group in To from a person (calendar-report's and
    /// teams-post's setting of the same name): User.ReadBasic.All by default; User.Read.All where that's what's granted.</summary>
    public string LookupScope { get; set; } = "User.ReadBasic.All";

    internal static ThreadsSettings Read(TomlTable raw, string full)
    {
        var config = new ThreadsSettings();
        if (raw.Get("threads") is not { } value)
            return config;
        var section = value as TomlTable ?? throw new SettingsException($"[threads] in {full} should be a table.");
        foreach (var key in section.Keys)
            if (!Keys.Contains(key))
                throw new SettingsException($"[threads] in {full} has {Py.ReprString(key)}: it takes {string.Join(", ", Keys)}.");
        int Number(string key, int fallback, int least, int most)
        {
            if (section.Get(key) is not { } v)
                return fallback;
            if (v is not long n || n < least || n > most)
                throw new SettingsException($"{key} in [threads] in {full} should be a whole number from {least} to {most}.");
            return (int)n;
        }
        bool Flag(string key, bool fallback) => section.Get(key) switch
        {
            null => fallback,
            bool b => b,
            _ => throw new SettingsException($"{key} in [threads] in {full} should be true or false."),
        };
        List<string> Patterns(string key, IReadOnlyList<string> fallback, bool words = false)
        {
            if (section.Get(key) is not { } v)
                return [.. fallback];
            if (v is not TomlArray list || list.Any(x => x is not string { Length: > 0 }))
                throw new SettingsException($"{key} in [threads] in {full} should be a list of {(words ? "words" : "regular expressions")}.");
            var texts = list.Cast<string>().ToList();
            if (!words)
                foreach (var text in texts)
                    if (PyRegex.Problem(text) is { } why)
                        throw new SettingsException($"{key} in [threads] in {full}: {Py.ReprString(text)} isn't a valid regular expression ({why}).");
            return texts;
        }
        config.MinWorkingDays = Number("min_working_days", config.MinWorkingDays, 1, MostWorkingDays);
        config.MaxWorkingDays = Number("max_working_days", config.MaxWorkingDays, 1, MostWorkingDays);
        if (config.MaxWorkingDays < config.MinWorkingDays)
            throw new SettingsException($"max_working_days ({config.MaxWorkingDays}) in [threads] in {full} is below min_working_days ({config.MinWorkingDays}).");
        config.MaxRecipients = Number("max_recipients", config.MaxRecipients, 1, 50);
        config.External = Flag("external", config.External);
        config.RequireSignal = Flag("require_signal", config.RequireSignal);
        config.SkipPeople = Patterns("skip_people", []);
        config.SkipSubjects = Patterns("skip_subjects", DefaultSkipSubjects);
        config.SkipPhrases = Patterns("skip_phrases", DefaultSkipPhrases);
        config.AskPhrases = Patterns("ask_phrases", DefaultAskPhrases);
        config.PersonnelPatterns = Patterns("personnel_patterns", DefaultPersonnel);
        config.NeverTerms = Patterns("never_terms", [], words: true);
        if (section.Get("lookup_scope") is { } scope)
            config.LookupScope = scope is string { Length: > 0 } text && !text.Contains(' ')
                ? text : throw new SettingsException($"lookup_scope in [threads] in {full} should be one permission, such as \"User.Read.All\".");
        return config;
    }
}

/// <summary>One person in To, as `threads` reports them.</summary>
public sealed record Asked(string Name, string Address, bool External)
{
    /// <summary>"person", "group" (not a person in the directory: a distribution list, or an address it doesn't know) or
    /// "unknown" (outside, or the directory couldn't be read).</summary>
    public string Directory { get; set; } = "unknown";

    /// <summary>Their messages to you since the ask, in other conversations (newest first, at most three).</summary>
    public List<Contact> ContactSince { get; } = [];
}

/// <summary>A message from an asked person since the ask, with its first words (null for a sensitive thread or contact).</summary>
public sealed record Contact(ThreadMessage Message, string? Preview);

/// <summary>An ask of yours still waiting: the newest message you sent in a conversation, quiet long enough.</summary>
public sealed class ThreadCandidate
{
    public required JsonObject Message { get; init; }
    public required List<Asked> To { get; init; }
    public required int CcCount { get; init; }
    public required DateTime SentUtc { get; init; }
    public required int QuietWorkingDays { get; init; }
    public required string Subject { get; init; }
    public required string Text { get; init; }
    public required List<string> Signals { get; init; }
    public string? Sensitive { get; init; }
    public bool Replied { get; set; }
    public bool RepliedByOther { get; set; }
    public bool AutoReplied { get; set; }
    public ThreadMessage? Reply { get; set; }
    public bool ReplyByAsked { get; set; }

    /// <summary>When you sent each of your messages in the conversation (1.47.0), oldest first, this ask included; drafts,
    /// automatic messages and meeting messages left out. From the conversation read already made, so no extra call.</summary>
    public List<DateTime> OwnSentUtc { get; set; } = [];

    public string ConversationId => Message.StrOr("conversationId");
    public string MessageId => Message.Req("id");
    public string? InternetMessageId => Message.Str("internetMessageId");
}

/// <summary>What one `threads` read found, and what it left out and why.</summary>
public sealed class ThreadsResult
{
    public required DateOnly Today { get; init; }
    public required DateOnly From { get; init; }
    public required DateOnly To { get; init; }
    public required int MinDays { get; init; }
    public required int MaxDays { get; init; }
    public bool DaysOffRead { get; set; }
    public string Directory { get; set; } = "not needed";
    public int SentRead { get; set; }
    public int Conversations { get; set; }
    public Dictionary<string, int> Excluded { get; } = new(StringComparer.Ordinal);
    public List<ThreadCandidate> Candidates { get; } = [];
    public long BatchedRequests { get; set; }
    public long BatchRounds { get; set; }

    public void Exclude(string why) => Excluded[why] = Excluded.GetValueOrDefault(why) + 1;
}

/// <summary>`mail-triage threads --waiting-on them` (1.44.0): your own emails with no reply after N working days, for the
/// quiet-threads design (the pack joins them with teams-post's `quiet` and proposes waiting-fors). Reads only: Sent Items,
/// the conversations, your calendar (for days off) and the directory (to tell a group from a person). Nothing is ever
/// written to the mailbox, and nothing is stored.
/// <para>The reads: the calendar once (leave and bank holidays, by [leave]'s shared rules), Sent Items over the window
/// (its new text, Graph's uniqueBody, read in the listing), then for what's left after the mechanical filters, each
/// conversation and each asked person's mail since, in Graph /$batch calls.</para></summary>
public static class Threads
{
    /// <summary>The new text kept for the judgement, at most.</summary>
    public const int TextMax = 1500;

    /// <summary>A message of thanks shorter than this, with no question in it, isn't an ask.</summary>
    public const int ThanksWords = 15;

    /// <summary>contact_since: at most this many per person.</summary>
    public const int ContactMax = 3;

    /// <summary>A contact's preview, at most.</summary>
    public const int PreviewMax = 300;

    public const string SentFields = "id,conversationId,internetMessageId,webLink,sentDateTime,subject,from,sender,toRecipients,ccRecipients,"
                                     + "bodyPreview,uniqueBody";

    private static readonly PyRegex Prefixes = PyRegex.Get(@"^\s*(?:(?:re|fw|fwd|aw|wg)\s*:\s*)+", true);
    private static readonly PyRegex Links = PyRegex.Get(@"https?://\S+|<[^>\s]*>|\bmailto:\S+", true);
    private static readonly PyRegex Thanks = PyRegex.Get(@"\b(?:thanks|thank you|many thanks|cheers|ta)\b", true);
    private static readonly PyRegex Words = PyRegex.Get(@"[\w'’-]+");

    /// <summary>Your working days after <paramref name="sent"/> up to and including today: weekdays that aren't a whole day
    /// off (leave or a bank holiday, by [leave]); the day it was sent isn't counted, a half day is.</summary>
    public static int Quiet(DateOnly sent, DateOnly today, IReadOnlySet<DateOnly> off) => OneToOnePlanner.WorkingDaysAfter(sent, today, off);

    /// <summary>The first day whose messages are at most <paramref name="max"/> working days quiet today.</summary>
    public static DateOnly WindowStart(DateOnly today, int max, IReadOnlySet<DateOnly> off)
    {
        var start = today;
        while (start > today.AddDays(-400) && Quiet(start.AddDays(-1), today, off) <= max)
            start = start.AddDays(-1);
        return start;
    }

    /// <summary>The last day whose messages are at least <paramref name="min"/> working days quiet today.</summary>
    public static DateOnly WindowEnd(DateOnly today, int min, IReadOnlySet<DateOnly> off)
    {
        var end = today;
        while (end > today.AddDays(-400) && Quiet(end, today, off) < min)
            end = end.AddDays(-1);
        return end;
    }

    /// <summary>The domains counted as yours: [send_draft] internal_domains, else your address's.</summary>
    public static IReadOnlyList<string> InternalDomains(Settings settings) =>
        settings.SendDraft.InternalDomains.Count > 0 ? settings.SendDraft.InternalDomains
        : settings.Email?.Split('@') is [_, var domain] ? [domain] : [];

    public static bool IsExternal(Settings settings, string address) =>
        address.Split('@') is not [_, var domain] || !InternalDomains(settings).Contains(domain.ToLowerInvariant());

    /// <summary>A subject without its RE:/FW: prefixes.</summary>
    public static string BareSubject(string subject) => Prefixes.Sub("", subject).Trim();

    /// <summary>The new text of a sent message: Graph's uniqueBody (the message without the quoted history), else its
    /// preview, cleaned as a meeting email's note is (1.31.0: quoted history, the signature from your name, boilerplate),
    /// and cut to <see cref="TextMax"/> characters at a word.</summary>
    public static string NewText(JsonObject message, IReadOnlyList<string> ignore)
    {
        var raw = Notes.Text(message.Get("uniqueBody"));
        if (raw.Trim().Length == 0)
            raw = message.StrOr("bodyPreview");
        var name = message.Get("from").Get("emailAddress").StrOr("name");
        var clean = Notes.Clean(raw, ignore, name);
        return Cut(clean, TextMax);
    }

    internal static string Cut(string text, int max)
    {
        if (text.Length <= max)
            return text;
        var cut = text[..max];
        var space = cut.LastIndexOfAny([' ', '\n']);
        return (space > max * 3 / 5 ? cut[..space] : cut).TrimEnd() + "…";
    }

    /// <summary>The mechanical ask signals: "question" for a `?` outside links (in the subject or the new text; quoted
    /// text is already gone), then each request phrase found, as written (lower case).</summary>
    public static List<string> Signals(string subject, string text, ThreadsSettings config)
    {
        var signals = new List<string>();
        if (Links.Sub(" ", text).Contains('?') || BareSubject(subject).Contains('?'))
            signals.Add("question");
        foreach (var pattern in config.AskPhrases)
            if (PyRegex.Get(pattern, true).Search(text) is { } m && m.Value.Trim().ToLowerInvariant() is { Length: > 0 } said && !signals.Contains(said))
                signals.Add(said);
        return signals;
    }

    /// <summary>Why a message is an FYI rather than an ask, or null: a skip subject, a skip phrase, or thanks in fewer than
    /// <see cref="ThanksWords"/> words with no question.</summary>
    public static string? Fyi(string subject, string text, ThreadsSettings config)
    {
        var bare = BareSubject(subject);
        if (config.SkipSubjects.Any(p => PyRegex.Get(p, true).IsMatch(bare)))
            return "skip_subjects";
        if (config.SkipPhrases.Any(p => PyRegex.Get(p, true).IsMatch(text)))
            return "skip_phrases";
        if (Thanks.IsMatch(text) && Words.FindAll(text).Count < ThanksWords && !Links.Sub(" ", text).Contains('?'))
            return "thanks";
        return null;
    }

    /// <summary>"personnel" or "never_terms" when the subject or text matches those settings (decision 8: its text is kept
    /// out of the output), else null.</summary>
    public static string? SensitiveWhy(string subject, string text, ThreadsSettings config)
    {
        var both = subject + "\n" + text;
        if (config.NeverTerms.Any(t => PyRegex.Get($@"(?<![\w]){PyRegex.Escape(t)}(?![\w])", true).IsMatch(both)))
            return "never_terms";
        if (config.PersonnelPatterns.Any(p => PyRegex.Get(p, true).IsMatch(both)))
            return "personnel";
        return null;
    }

    /// <summary>A Sent Items message that isn't the owner's own writing: a meeting message (Graph's type), an automatic
    /// reply, receipt or recall (its message class), or the Sent Items copy of a forward rule's forward. Null for an
    /// ordinary email (a draft sent with `send-draft` included: it's yours).</summary>
    public static string? NotYours(Settings settings, JsonObject m)
    {
        if (Conversations.IsEventMessage(m) || m.Str("meetingMessageType") is { Length: > 0 } and not "none"
            || (Conversations.MessageClass(m)?.StartsWith("IPM.Schedule.", StringComparison.OrdinalIgnoreCase) ?? false))
            return "meeting";
        if (Conversations.IsAutomated(Conversations.MessageClass(m)))
            return "automated";
        if (IsRuleForward(settings, m))
            return "automated";
        return null;
    }

    /// <summary>A forward a forward rule made (FW:, to exactly the rule's forward_to, opening with its comment when it has one).</summary>
    public static bool IsRuleForward(Settings settings, JsonObject m)
    {
        if (!PyRegex.IsMatch(@"^\s*(fw|fwd)\s*:", m.StrOr("subject"), true))
            return false;
        var to = m.Get("toRecipients").Objects().Select(r => r.Get("emailAddress").StrOr("address").ToLowerInvariant()).Order().ToList();
        var preview = PyStr.Strip(m.StrOr("bodyPreview"));
        return settings.Rules.Any(r => r is { Action: "forward", ForwardTo: not null }
            && r.ForwardTo.Select(a => a.ToLowerInvariant()).Order().SequenceEqual(to)
            && (r.Comment is null || preview.StartsWith(PyStr.Strip(r.Comment), StringComparison.OrdinalIgnoreCase)));
    }

    /// <summary>Sent Items since a local day, newest first, with each message's new text and class.</summary>
    public static List<JsonObject> SentSince(IGraph graph, DateTime sinceUtc) =>
        graph.Pages("/me/mailFolders/sentitems/messages?" + Url.Encode([
            ("$filter", $"sentDateTime ge {Conversations.Utc(sinceUtc)}"),
            ("$select", SentFields),
            ("$expand", Conversations.ClassExpand),
            ("$orderby", "sentDateTime desc"),
            ("$top", "50"),
        ]), Mailbox.ReadOnlyScopes, Notes.TextBody).ToList();

    /// <summary>Whole days off (leave and bank holidays) from the calendar, by [leave]; null when the calendar can't be read
    /// (then only weekends are left out).</summary>
    internal static HashSet<DateOnly>? DaysOff(Settings settings, IGraph graph, DateOnly from, DateOnly today, Action<string> log)
    {
        try
        {
            var events = new Calendar(graph, WriteDoor.Refusing().Calendar).Events(from, today.DayNumber - from.DayNumber + 1);
            return Leave.View(settings, events).Away;
        }
        catch (Exception error) when (error is SignInNeededException || error is GraphRequestException { Throttled: false })
        {
            log($"threads: the calendar couldn't be read ({error.GetType().Name}), so only weekends are left out of the working days");
            return null;
        }
    }

    /// <summary>The read itself (see the class). min and max are working days; now is local time.</summary>
    public static ThreadsResult Find(Settings settings, IGraph graph, DateTime now, int min, int max, Action<string> log)
    {
        var config = settings.Threads;
        var reader = new ReadOnlyGraph(graph);
        var today = DateOnly.FromDateTime(now);
        var off = DaysOff(settings, reader, today.AddDays(-(max * 2 + 42)), today, log);
        var offDays = (IReadOnlySet<DateOnly>?)off ?? new HashSet<DateOnly>();
        var from = WindowStart(today, max, offDays);
        var result = new ThreadsResult
        {
            Today = today, From = from, To = WindowEnd(today, min, offDays), MinDays = min, MaxDays = max, DaysOffRead = off is not null,
        };
        var zone = Clock.Provider.LocalTimeZone;
        var sinceUtc = TimeZoneInfo.ConvertTimeToUtc(DateTime.SpecifyKind(from.ToDateTime(TimeOnly.MinValue), DateTimeKind.Unspecified), zone);
        var sent = SentSince(reader, sinceUtc);
        result.SentRead = sent.Count;

        var own = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (settings.Email is { } me)
            own.Add(me);
        var mine = new List<JsonObject>();
        foreach (var m in sent)
        {
            if (NotYours(settings, m) is { } why)
            {
                result.Exclude(why);
                continue;
            }
            if (m.Get("from").Get("emailAddress").Str("address") is { Length: > 0 } address)
                own.Add(address.ToLowerInvariant());
            mine.Add(m);
        }

        // Only the newest message you sent in each conversation counts: a later one replaces the earlier ask.
        var newest = mine.Where(m => m.Str("conversationId") is { Length: > 0 })
            .GroupBy(m => m.Req("conversationId"), StringComparer.Ordinal)
            .Select(g => g.OrderByDescending(m => m.StrOr("sentDateTime"), StringComparer.Ordinal).First())
            .ToList();
        result.Conversations = newest.Count;
        var ignore = settings.Notes.AllIgnore;
        var skipPeople = config.SkipPeople.Select(p => PyRegex.Get(p, true)).ToList();
        var kept = new List<ThreadCandidate>();
        foreach (var m in newest.OrderBy(m => m.StrOr("sentDateTime"), StringComparer.Ordinal))
        {
            var sentUtc = Conversations.ParseUtc(m.Req("sentDateTime"));
            var sentLocal = DateOnly.FromDateTime(TimeZoneInfo.ConvertTimeFromUtc(sentUtc, zone));
            var quiet = Quiet(sentLocal, today, offDays);
            if (quiet < min)
            {
                result.Exclude("too_recent");
                continue;
            }
            var to = m.Get("toRecipients").Objects().Select(r => r.Get("emailAddress"))
                .Select(e => (Name: e.StrOr("name"), Address: e.StrOr("address").ToLowerInvariant()))
                .Where(p => p.Address.Length > 0).DistinctBy(p => p.Address).ToList();
            var others = to.Where(p => !own.Contains(p.Address)).ToList();
            if (others.Count == 0)
            {
                result.Exclude("to_self");
                continue;
            }
            var asked = others.Where(p => !skipPeople.Any(s => s.IsMatch(p.Address))).ToList();
            if (asked.Count == 0)
            {
                result.Exclude("skip_people");
                continue;
            }
            if (asked.Count > config.MaxRecipients)
            {
                result.Exclude("crowd");
                continue;
            }
            var people = asked.Select(p => new Asked(p.Name.Length > 0 ? p.Name : p.Address, p.Address, IsExternal(settings, p.Address))).ToList();
            if (!config.External && people.Any(p => p.External))
            {
                result.Exclude("external");
                continue;
            }
            var subject = m.StrOr("subject");
            var text = NewText(m, ignore);
            if (Fyi(subject, text, config) is not null)
            {
                result.Exclude("fyi");
                continue;
            }
            var signals = Signals(subject, text, config);
            if (config.RequireSignal && signals.Count == 0)
            {
                result.Exclude("no_signal");
                continue;
            }
            kept.Add(new ThreadCandidate
            {
                Message = m, To = people, CcCount = m.Get("ccRecipients").Objects().Count(), SentUtc = sentUtc, QuietWorkingDays = quiet,
                Subject = subject, Text = text, Signals = signals, Sensitive = SensitiveWhy(subject, text, config),
            });
        }

        kept = Groups(settings, reader, kept, result, log);
        if (kept.Count == 0)
            return result;

        var conversations = new Conversations(reader);
        var threads = conversations.Read([.. kept.Select(c => c.ConversationId)]);
        foreach (var c in kept)
        {
            var later = threads.GetValueOrDefault(c.ConversationId, [])
                .Where(x => x.Utc > c.SentUtc && x.Id != c.MessageId && (c.InternetMessageId is null || x.InternetMessageId != c.InternetMessageId)
                            && !x.IsDraft)
                .ToList();
            if (later.Any(x => own.Contains(x.FromAddress) && !x.IsAutomated && !x.IsMeeting))
            {
                result.Exclude("replaced");
                continue;
            }
            c.OwnSentUtc = [.. threads.GetValueOrDefault(c.ConversationId, [])
                .Where(x => own.Contains(x.FromAddress) && !x.IsDraft && !x.IsAutomated && !x.IsMeeting && x.Utc <= c.SentUtc
                            && x.Id != c.MessageId && (c.InternetMessageId is null || x.InternetMessageId != c.InternetMessageId))
                .Select(x => x.Utc).Append(c.SentUtc).Order()];
            var askedAddresses = c.To.Select(p => p.Address).ToHashSet(StringComparer.OrdinalIgnoreCase);
            c.AutoReplied = later.Any(x => x.IsAutomated && askedAddresses.Contains(x.FromAddress));
            var replies = later.Where(x => !own.Contains(x.FromAddress) && !x.IsAutomated && !x.IsMeeting && x.FromAddress.Length > 0).ToList();
            c.Replied = replies.Any(x => askedAddresses.Contains(x.FromAddress));
            c.RepliedByOther = replies.Any(x => !askedAddresses.Contains(x.FromAddress));
            c.Reply = replies.FirstOrDefault();
            c.ReplyByAsked = c.Reply is { } r && askedAddresses.Contains(r.FromAddress);
            result.Candidates.Add(c);
        }

        // Replied somewhere else: anything each asked person sent you since the ask, in another conversation.
        var since = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        foreach (var c in result.Candidates)
            foreach (var p in c.To)
                since[p.Address] = since.TryGetValue(p.Address, out var was) && was < c.SentUtc ? was : c.SentUtc;
        if (since.Count > 0)
        {
            var heard = conversations.From(since);
            foreach (var c in result.Candidates)
                foreach (var p in c.To)
                    p.ContactSince.AddRange(heard.GetValueOrDefault(p.Address, [])
                        .Where(x => x.Utc > c.SentUtc && x.ConversationId != c.ConversationId && !x.IsAutomated && !x.IsMeeting && !x.IsDraft)
                        .Take(ContactMax)
                        .Select(x => new Contact(x, c.Sensitive is null && SensitiveWhy(x.Subject, x.Preview, config) is null
                            ? Cut(x.Preview.Trim(), PreviewMax) : null)));
        }
        result.BatchedRequests = conversations.Requests;
        result.BatchRounds = conversations.Rounds;
        return result;
    }

    /// <summary>Drops each candidate with a group in To: an address of yours that isn't a person in the directory (a
    /// distribution list), read with [threads] lookup_scope in one /$batch. When that can't be read, nothing is dropped and
    /// the result says the directory was unavailable.</summary>
    private static List<ThreadCandidate> Groups(Settings settings, IGraph graph, List<ThreadCandidate> kept, ThreadsResult result, Action<string> log)
    {
        var internalAddresses = kept.SelectMany(c => c.To).Where(p => !p.External).Select(p => p.Address).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        if (internalAddresses.Count == 0)
            return kept;
        var kinds = new Dictionary<string, (string Kind, string? Name)>(StringComparer.OrdinalIgnoreCase);
        try
        {
            string[] scopes = [settings.Threads.LookupScope];
            if (graph.Granted(scopes) == false)
                throw new SignInNeededException($"{scopes[0]} isn't granted");
            var urls = internalAddresses.Select(a => "/users?" + Url.Encode([
                ("$filter", $"mail eq '{Conversations.Quote(a)}' or userPrincipalName eq '{Conversations.Quote(a)}'"),
                ("$select", "displayName,mail,userPrincipalName"),
                ("$top", "1"),
            ])).ToList();
            var answers = graph.BatchGet(urls, scopes);
            for (var i = 0; i < internalAddresses.Count; i++)
            {
                var user = answers[i].Json().Get("value").Objects().FirstOrDefault();
                kinds[internalAddresses[i]] = user is null ? ("group", null) : ("person", user.Str("displayName"));
            }
            result.Directory = "checked";
        }
        catch (Exception error) when (error is SignInNeededException || error is GraphRequestException { Throttled: false })
        {
            log($"threads: the directory couldn't be read ({error.GetType().Name}), so a group in To isn't told from a person");
            result.Directory = "unavailable";
            return kept;
        }
        var left = new List<ThreadCandidate>();
        foreach (var c in kept)
        {
            foreach (var p in c.To)
                if (kinds.TryGetValue(p.Address, out var kind))
                    p.Directory = kind.Kind;
            if (c.To.Any(p => p.Directory == "group"))
            {
                result.Exclude("group");
                continue;
            }
            left.Add(c);
        }
        // A person's full name from the directory, where To had only the address.
        for (var i = 0; i < left.Count; i++)
            for (var k = 0; k < left[i].To.Count; k++)
            {
                var p = left[i].To[k];
                if (p.Name == p.Address && kinds.TryGetValue(p.Address, out var kind) && kind.Name is { Length: > 0 } name)
                {
                    left[i].To[k] = new Asked(name, p.Address, p.External) { Directory = p.Directory };
                }
            }
        return left;
    }

    /// <summary>A local ISO time with its offset.</summary>
    public static string Local(DateTime utc)
    {
        var zone = Clock.Provider.LocalTimeZone;
        var local = TimeZoneInfo.ConvertTimeFromUtc(DateTime.SpecifyKind(utc, DateTimeKind.Utc), zone);
        return new DateTimeOffset(local, zone.GetUtcOffset(local)).ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);
    }

    private static JsonObject Person(string name, string address) => new() { ["name"] = name, ["address"] = address };

    /// <summary>The output: one candidate per conversation (see the README for each field). A sensitive thread's text is
    /// null, and so are its contacts' previews.</summary>
    public static JsonObject Json(ThreadsResult r, double seconds, long? calls)
    {
        var candidates = new JsonArray();
        foreach (var c in r.Candidates)
        {
            var to = new JsonArray();
            foreach (var p in c.To)
            {
                var contacts = new JsonArray();
                foreach (var (said, preview) in p.ContactSince)
                    contacts.Add((JsonNode)new JsonObject
                    {
                        ["channel"] = "mail", ["when"] = Local(said.Utc), ["link"] = said.WebLink, ["message_id"] = said.InternetMessageId,
                        ["conversation_id"] = said.ConversationId, ["subject"] = said.Subject, ["preview"] = preview, ["sensitive"] = preview is null,
                    });
                to.Add((JsonNode)new JsonObject
                {
                    ["name"] = p.Name, ["address"] = p.Address, ["external"] = p.External, ["directory"] = p.Directory, ["contact_since"] = contacts,
                });
            }
            candidates.Add((JsonNode)new JsonObject
            {
                ["key"] = $"{c.ConversationId}|{c.InternetMessageId ?? c.MessageId}",
                ["channel"] = "mail",
                ["conversation_id"] = c.ConversationId,
                ["message_id"] = c.MessageId,
                ["internet_message_id"] = c.InternetMessageId,
                ["web_link"] = c.Message.Str("webLink"),
                ["from"] = Person(c.Message.Get("from").Get("emailAddress").StrOr("name"), c.Message.Get("from").Get("emailAddress").StrOr("address").ToLowerInvariant()),
                ["sent"] = Local(c.SentUtc),
                ["asked"] = PyTime.Iso(DateOnly.FromDateTime(TimeZoneInfo.ConvertTimeFromUtc(c.SentUtc, Clock.Provider.LocalTimeZone))),
                ["own_sent"] = J.Array(c.OwnSentUtc.Select(u => PyTime.Iso(DateOnly.FromDateTime(TimeZoneInfo.ConvertTimeFromUtc(u, Clock.Provider.LocalTimeZone))))),
                ["quiet_working_days"] = c.QuietWorkingDays,
                ["to"] = to,
                ["cc_count"] = c.CcCount,
                ["external"] = c.To.Any(p => p.External),
                ["subject"] = c.Subject,
                ["text"] = c.Sensitive is null ? c.Text : null,
                ["sensitive"] = c.Sensitive is not null,
                ["sensitive_why"] = c.Sensitive,
                ["signals"] = J.Array(c.Signals),
                ["replied"] = c.Replied,
                ["replied_by_other"] = c.RepliedByOther,
                ["auto_replied"] = c.AutoReplied,
                ["reply"] = c.Reply is { } x ? new JsonObject
                {
                    ["from"] = Person(x.FromName, x.FromAddress), ["when"] = Local(x.Utc), ["link"] = x.WebLink, ["message_id"] = x.InternetMessageId,
                    ["by_asked"] = c.ReplyByAsked,
                } : null,
            });
        }
        var excluded = new JsonObject();
        foreach (var (why, n) in r.Excluded.OrderBy(e => e.Key, StringComparer.Ordinal))
            excluded[why] = n;
        return new JsonObject
        {
            ["waiting_on"] = "them",
            ["channel"] = "mail",
            ["today"] = PyTime.Iso(r.Today),
            ["window"] = new JsonObject
            {
                ["from"] = PyTime.Iso(r.From), ["to"] = PyTime.Iso(r.To), ["min_working_days"] = r.MinDays, ["max_working_days"] = r.MaxDays,
                ["days_off"] = r.DaysOffRead ? "calendar" : "weekends only",
            },
            ["directory"] = r.Directory,
            ["read"] = new JsonObject
            {
                ["sent"] = r.SentRead, ["conversations"] = r.Conversations, ["batched_requests"] = r.BatchedRequests, ["batch_rounds"] = r.BatchRounds,
            },
            ["excluded"] = excluded,
            ["candidates"] = candidates,
            ["took_seconds"] = Math.Round(seconds, 1),
            ["graph_calls"] = calls is { } n2 ? JsonValue.Create(n2) : null,
        };
    }
}
