using System.Globalization;
using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>Who moved each 1:1 and catch-up occurrence, for respect_owner_moves (1.40.0; moves_file). On 3 Dec 2026 a 1:1
/// moved with `mail-triage move` into the other person's busy time was moved again by the next run's double-booked rule,
/// two minutes later, and they were sent the update: the owner's move is now final until the occurrence has happened.
/// <para>By occurrence id: <c>start</c>, where a run last saw it (and <c>seen</c>, when); <c>auto</c>, where one of
/// mail-triage's own runs last moved it (the 1:1 and catch-up pass, a double-booking rule, a proposal accepted by rule);
/// <c>owner</c>, where you last moved it yourself, with <c>owner_at</c> and <c>how</c>: `move` or `invite --move` (each
/// records it as it's sent), or Outlook. A move in Outlook is noticed by a run: the occurrence's start isn't where the last
/// run saw it, nor where mail-triage itself put it, and it's one occurrence moved on its own (an exception) or a one-off;
/// when it happened is Graph's lastModifiedDateTime when that falls since the last run saw it, else the run's time. A
/// changed series moves its plain occurrences, which isn't a move of one occurrence, so they're only noted. An occurrence
/// a run first sees already moved isn't counted: what moved it can't be told. An entry goes once its occurrence has
/// happened.</para></summary>
public sealed class MoveLedger
{
    public const string Outlook = "Outlook";

    private readonly JsonObject data;

    private MoveLedger(JsonObject data) => this.data = data;

    /// <summary>You moved it yourself: when, and how (`move`, `invite --move`, or Outlook).</summary>
    public sealed record Held(DateTime At, string How)
    {
        public string Text => How == Outlook
            ? $"you moved it in Outlook ({InviteTriage.Day(At)})"
            : $"you moved it on {InviteTriage.Day(At)} (`mail-triage {How}`)";
    }

    public static MoveLedger Load(Settings settings) => new(StateFiles.LoadObject(settings.MovesFile, () => []));

    /// <summary>Saved, without the entries whose occurrence has happened.</summary>
    public void Save(Settings settings, DateTime now)
    {
        Prune(now);
        StateFiles.Save(settings.MovesFile, data);
    }

    /// <summary>Load, change, save: one record by a command or a rule (they run under the run lock). Never fails what was
    /// done: a problem is logged.</summary>
    public static void Update(Settings settings, Action<MoveLedger> change, Action<string>? log = null, DateTime? now = null)
    {
        try
        {
            var ledger = Load(settings);
            change(ledger);
            ledger.Save(settings, now ?? Clock.Now);
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException or InvalidDataException or System.Text.Json.JsonException)
        {
            log?.Invoke($"moves: couldn't record a move in {settings.MovesFile}: {error.GetType().Name}: {error.Message}");
        }
    }

    internal static string Stamp(DateTime t) => t.ToString("yyyy-MM-dd'T'HH:mm", CultureInfo.InvariantCulture);

    private JsonObject Entry(string id)
    {
        if (data[id] is not JsonObject entry)
            data[id] = entry = [];
        return entry;
    }

    /// <summary>You moved it (`move`, `invite --move`), to this start.</summary>
    public void Owner(string id, DateTime to, DateTime at, string how, string subject)
    {
        var e = Entry(id);
        e["owner"] = Stamp(to);
        e["owner_at"] = PyTime.Iso(at, "seconds");
        e["how"] = how;
        e["subject"] = subject;
    }

    /// <summary>One of mail-triage's own runs moved it, to this start.</summary>
    public void Automatic(string id, DateTime to, DateTime at)
    {
        var e = Entry(id);
        e["auto"] = Stamp(to);
        e["auto_at"] = PyTime.Iso(at, "seconds");
    }

    /// <summary>A run sees an occurrence: notes where it is (noticing a move in Outlook since it was last seen), and says
    /// whether you moved it to where it is now.</summary>
    public Held? Look(JsonObject meeting, DateTime now, TimeZoneInfo zone)
    {
        var (start, _) = InviteTriage.Times(meeting);
        var at = Stamp(start);
        var e = Entry(meeting.Req("id"));
        if (e.Str("start") is { } last && last != at && at != e.Str("auto") && at != e.Str("owner")
            && meeting.Str("type") is null or "exception" or "singleInstance")
        {
            var when = now;
            if (Modified(meeting, zone) is { } m && m <= now && (e.Str("seen") is not { } seen || m > PyTime.FromIso(seen)))
                when = m;
            e["owner"] = at;
            e["owner_at"] = PyTime.Iso(when, "seconds");
            e["how"] = Outlook;
        }
        e["start"] = at;
        e["seen"] = PyTime.Iso(now, "seconds");
        e["subject"] = meeting.StrOr("subject");
        return HeldAt(e, at);
    }

    /// <summary>Whether you moved this occurrence to this start (reads only).</summary>
    public Held? Of(string id, DateTime start) => data[id] is JsonObject e ? HeldAt(e, Stamp(start)) : null;

    private static Held? HeldAt(JsonObject e, string at) =>
        e.Str("owner") == at && e.Str("owner_at") is { } when ? new Held(PyTime.FromIso(when), e.Str("how") ?? "move") : null;

    /// <summary>Graph's lastModifiedDateTime (UTC), in the calendar's zone; null if it's missing or unreadable.</summary>
    private static DateTime? Modified(JsonObject meeting, TimeZoneInfo zone) =>
        meeting.Str("lastModifiedDateTime") is { Length: > 0 } text
        && DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var t)
            ? TimeZoneInfo.ConvertTime(t, zone).DateTime
            : null;

    /// <summary>Takes out each entry whose occurrence has happened: every start it records is more than a day past.</summary>
    private void Prune(DateTime now)
    {
        var cut = Stamp(now.AddDays(-1));
        foreach (var id in data.Select(kv => kv.Key).ToList())
        {
            var starts = data[id] is JsonObject e ? new[] { e.Str("start"), e.Str("auto"), e.Str("owner") }.OfType<string>().ToList() : [];
            if (starts.Count == 0 || starts.All(s => string.CompareOrdinal(s, cut) < 0))
                data.Remove(id);
        }
    }

    /// <summary>The entries (tests).</summary>
    internal JsonObject Data => data;
}
