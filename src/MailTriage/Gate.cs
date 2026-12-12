using System.Globalization;
using System.Text.Json.Nodes;
using ActivityJournal;
using BackgroundTools.Outbound;
using BackgroundTools.WriteDoor;
using PyCompat;
using WinBackground;
using LibDoor = BackgroundTools.WriteDoor.WriteDoor;

namespace MailTriage;

/// <summary>A write held at the door (1.45.0): paused, or the outbound guard's findings. Nothing was sent. A kind of
/// WriteRefusedException, so every "a refused write was never made" path treats it as one.</summary>
public sealed class WriteHeldException(DoorPass pass, string what)
    : WriteRefusedException($"Held at the write door ({what}): {Gate.Why(pass)}. Nothing sent.", true)
{
    public DoorPass Pass { get; } = pass;
    public string What { get; } = what;
}

/// <summary>
/// <b>mail-triage's gates (1.45.0)</b>: background-tools-lib's write door (right-hand's pause, then the outbound guard)
/// for one command or one run. <see cref="By"/> is who's behind its writes: <see cref="Actor.Hand"/> for a command you
/// ran, <see cref="Actor.Auto"/> for a run's rules (the watcher, `run`, the scheduled task).
/// <list type="bullet">
/// <item>Every write the live writer makes asks the pause first (<see cref="Write"/>, from GraphWrites), so nothing reaches
/// Microsoft while it holds.</item>
/// <item>A send with text (a draft, an invitation, an answer's or a cancellation's note, a forward) is checked by the guard
/// too, by its caller, right before it (<see cref="Send"/>); a preview shows what --yes would meet (<see cref="Preview"/>).</item>
/// <item>A run asks before each automatic write (<see cref="Paused"/>) and leaves the email or meeting for a later run
/// rather than fail. After a pause, a write that tells someone is raised in the queue instead of made when what
/// triggered it arrived during the pause, or the write itself was held by it (<see cref="RaiseInstead"/>); a note from
/// the settings the guard holds is raised the same way (<see cref="NoteHeld"/>).</item>
/// </list>
/// </summary>
public sealed class Gate
{
    public const string Tool = "mail-triage";

    /// <summary>The queue item for an automatic calendar write raised rather than made (a pause, or the guard on its note):
    /// what it would have done and the command that does it by hand. Waits until it's kept or cleared.</summary>
    public const string HeldType = "held-while-paused";

    // The writes, as the pause/held item counts them ("mail-triage: 4 forwards and 2 invite answers held while paused").
    public const string Delete = "delete";
    public const string File = "filing";
    public const string Forward = "forward";
    public const string MarkRead = "mark read";
    public const string Restore = "restore";
    public const string DraftSend = "draft send";
    public const string Answer = "invite answer";
    public const string Decline = "decline";
    public const string Move = "meeting move";
    public const string Cancel = "cancellation";
    public const string Remove = "calendar removal";
    public const string Hold = "hold";
    public const string Invitation = "invitation";
    public const string Series = "series";
    public const string SeriesChange = "series change";
    public const string Options = "meeting options change";
    public const string SentTidy = "Sent Items tidy";

    private static readonly AsyncLocal<Gate?> Ambient = new();

    private readonly Settings settings;
    private readonly LibDoor door;
    private OutboundGuard? redactor;   // the door's guard, once it's open (it logs while it opens)
    private readonly Action<string> log;
    private readonly TextWriter? said;
    private readonly TextWriter? refused;
    private readonly HashSet<string> shown = new(StringComparer.Ordinal);
    private readonly Dictionary<string, string?> notes = new(StringComparer.Ordinal);
    private string? cleared;
    private JsonObject? ledger;

    private Gate(Settings settings, Actor by, Allowances allow, Action<string> log, TextWriter? said, TextWriter? refused, bool guard)
    {
        this.settings = settings;
        this.log = log;
        this.said = said;
        this.refused = refused;
        By = by;
        Allow = allow;
        OrgDomains = settings.OrgDomains.Count > 0 ? settings.OrgDomains
            : settings.SendDraft.InternalDomains.Count > 0 ? settings.SendDraft.InternalDomains
            : Forwarding.Domain(settings) is { } own ? [own] : [];
        var configFolder = settings.ConfigFolder;
        var trimmed = configFolder.TrimEnd('\\', '/');
        var owner = string.Equals(System.IO.Path.GetFileName(trimmed), "config", StringComparison.OrdinalIgnoreCase)
            ? System.IO.Path.GetDirectoryName(trimmed)
            : null;
        door = LibDoor.Open(new DoorOptions
        {
            Tool = Tool,
            PauseFile = settings.PauseFile,
            GuardFolder = guard ? configFolder : null,
            Guard = new GuardOptions { OrgDomains = OrgDomains, OwnerFolder = owner },
            Journal = settings.JournalFile is { } j ? new Journal(j, clock: () => Clock.Provider.GetLocalNow()) : null,
            Queue = settings.Review?.Open(() => Clock.Now),
            RaiseOutboundHeld = false,   // an automatic send the guard holds is raised in mail-triage's own queue
            Log = line => log(Redact(line)),
            Clock = () => Clock.Provider.GetLocalNow(),
            Zone = Clock.Provider.LocalTimeZone,
        });
        redactor = door.Guard;
        if (door.Guard is { } g)
            settings.Redact = g.Redact;
    }

    /// <summary>Opens the gates for one command or run. <paramref name="guard"/>: the outbound guard's tiers are read (once,
    /// from the settings file's folder) for a command or run that sends text; without it only the pause is asked. The pause
    /// file is read afresh at every write. Never throws for either: a pause file that won't read holds every write, a guard
    /// that won't read every send. <paramref name="said"/> is where a by-hand write's lines go (a soft pause it goes through,
    /// overrides); <paramref name="refused"/> where a held one's do. Overrides count only by hand.</summary>
    public static Gate Open(Settings settings, Actor by, Action<string> log, TextWriter? said = null, TextWriter? refused = null,
        Allowances? allow = null, bool guard = true) =>
        new(settings, by, by == Actor.Hand ? allow ?? Allowances.None : Allowances.None, log, said, refused, guard);

    /// <summary>The gate of the automatic run in progress (set by Cli.RunWith), for the passes that write on their own.
    /// Null outside a run (and in tests that run a pass on its own): nothing is held.</summary>
    public static Gate? Current => Ambient.Value;

    /// <summary>Makes <paramref name="gate"/> the run's gate until the result is disposed.</summary>
    public static IDisposable Use(Gate? gate)
    {
        var before = Ambient.Value;
        Ambient.Value = gate;
        return new Undo(() => Ambient.Value = before);
    }

    private sealed class Undo(Action undo) : IDisposable
    {
        public void Dispose() => undo();
    }

    /// <summary>Who is behind this command's or run's writes.</summary>
    public Actor By { get; }

    /// <summary>The owner's overrides for this command (--allow-term, --allow): by hand only.</summary>
    public Allowances Allow { get; }

    /// <summary>The domains the guard counts as inside: org_domains, else [send_draft] internal_domains, else your own.</summary>
    public IReadOnlyList<string> OrgDomains { get; }

    /// <summary>The library's door, for a test or a caller that wants more.</summary>
    public LibDoor Door => door;

    /// <summary>The guard, for Redact; null when it wasn't asked for or its tiers didn't read.</summary>
    public OutboundGuard? Guard => door.Guard;

    /// <summary>Automatic writes held by the pause in this run (each time one was asked), for the run's log.</summary>
    public int HeldThisRun { get; private set; }

    /// <summary>Need-to-know terms as their aliases (the guard's Redact), or the text as it is with no guard.</summary>
    public string Redact(string? text) => redactor?.Redact(text) ?? text ?? "";

    /// <summary>A settings note for a command in a raised item: as it is, or a placeholder when it holds a need-to-know
    /// term (the queue never carries one).</summary>
    public string NoteForCommand(string note) => Redact(note) == note ? note : "<your own note: the one in the settings holds a need-to-know term>";

    private DateTimeOffset Now => Clock.Provider.GetLocalNow();

    /// <summary>Whether any of these addresses is outside the organisation's domains (or none is given): the guard's
    /// External profile. A subdomain of an organisation's domain is inside, as the guard counts it.</summary>
    public bool Outside(IEnumerable<string> addresses)
    {
        var list = addresses.Select(a => a.Trim().ToLowerInvariant()).Where(a => a.Length > 0).ToList();
        if (list.Count == 0)
            return true;
        return list.Any(a => a.LastIndexOf('@') is var at and >= 0 && a[(at + 1)..] is var domain
            ? !OrgDomains.Any(d => domain == d || domain.EndsWith("." + d, StringComparison.Ordinal))
            : true);
    }

    // ---- by hand ----------------------------------------------------------------------------------------------------

    /// <summary>Before a by-hand command writes anything (even its own record of a send about to start): the pass that
    /// refuses it when the pause holds by-hand writes (hard, or a pause file that won't read), else null. The pause is
    /// still asked again at each write.</summary>
    public DoorPass? HeldUpFront(string what)
    {
        var gate = door.ReadPause().For(Tool, Now);
        return gate.Holds(By) ? door.Check(By, what) : null;
    }

    /// <summary>The pause gate before one write (GraphWrites calls it for each): nothing to do for the write
    /// <see cref="Send"/> has just passed. Held: WriteHeldException, nothing sent.</summary>
    internal void Write(string what)
    {
        if (cleared == what)
        {
            cleared = null;
            return;
        }
        cleared = null;
        var pass = door.Check(By, what);
        if (!pass.Go)
        {
            if (By == Actor.Auto)
                HeldThisRun++;
            throw new WriteHeldException(pass, what);
        }
        Say(pass);
    }

    /// <summary>A send with text, right before it: the pause, then the outbound guard on exactly what goes (overrides
    /// count only by hand). When it may go, the write that follows isn't asked again; after it, call the pass's Sent() so
    /// any override is journalled.</summary>
    public DoorPass Send(OutboundMessage message, string what)
    {
        var pass = door.Check(message with { Tool = Tool, By = By }, By == Actor.Hand ? Allow : null, what);
        if (pass.Go)
        {
            cleared = what;
            Say(pass);
        }
        else if (By == Actor.Auto && pass.Reason is HoldReason.Paused or HoldReason.PauseUnreadable)
            HeldThisRun++;
        return pass;
    }

    /// <summary>A held by-hand write: its lines (why, the findings masked, the flag that overrides each) to the error
    /// console; 2, nothing sent.</summary>
    public int Refuse(DoorPass pass)
    {
        foreach (var line in pass.Lines)
            refused?.WriteLine(Redact(line));
        return pass.ExitCode;
    }

    /// <summary>A by-hand write's lines (a soft pause it goes through, overrides), each said once.</summary>
    private void Say(DoorPass pass)
    {
        if (said is null || By != Actor.Hand)
            return;
        foreach (var line in pass.Lines)
            if (shown.Add(line))
                said.WriteLine(Redact(line));
    }

    /// <summary>What a preview adds about the gates for a write --yes would make: the pause it would go through or be
    /// held by, and (for a send with text) the guard's findings, masked, with the flag for each. Empty when it would
    /// simply go. Changes nothing and logs nothing.</summary>
    public List<string> Preview(OutboundMessage? message)
    {
        var lines = new List<string>();
        var now = Now;
        var gate = door.ReadPause().For(Tool, now);
        if ((gate.Paused || gate.Problem is not null) && gate.Note(Actor.Hand, now, Clock.Provider.LocalTimeZone) is { } note)
            lines.Add("With --yes: " + note);
        if (message is not null)
        {
            if (door.GuardProblem is { } problem)
                lines.Add($"With --yes it would be held, nothing sent: {problem}.");
            else if (door.Guard is { } guard)
            {
                var verdict = guard.Check(message with { Tool = Tool, By = Actor.Hand });
                if (!verdict.Clear(Allow))
                    lines.Add("The outbound guard would hold it at --yes (the flag after each finding overrides it, by hand, on the record):");
                if (!verdict.IsClear)
                    lines.AddRange(verdict.PreviewLines(Allow).Select(l => "  " + l));
            }
        }
        return lines.Where(l => l.Trim().Length > 0).Select(Redact).ToList();
    }

    // ---- a run's own writes ---------------------------------------------------------------------------------------------

    /// <summary>Before an automatic write: true when the pause holds it, so the caller leaves the email or meeting for a
    /// later run (nothing raised in the queue, nothing recorded as done). Each (write, key) is counted once per pause in
    /// the pause/held item, however many runs see it, and remembered, so that once the pause ends a write that tells
    /// someone is raised rather than made (<see cref="RaiseInstead"/>).</summary>
    public bool Paused(string what, string key)
    {
        if (By != Actor.Auto)
            return false;
        var now = Now;
        var gate = door.ReadPause().For(Tool, now);
        if (!gate.Holds(Actor.Auto))
            return false;
        HeldThisRun++;
        var pause = gate.Problem is not null ? "unreadable" : gate.Entry is { } e ? Stamp(e.Since) : "";
        var held = Ledger(pause);
        var k = $"{what}|{key}";
        if (held.ContainsKey(k))
            return true;
        door.Check(Actor.Auto, what);   // logged, and counted in pause/held
        held[k] = Stamp(now);
        SaveLedger();
        return true;
    }

    /// <summary>After a pause, before an automatic write that tells someone (a forward, an invite answer, a decline, a
    /// move or cancellation with a note): why it's raised for you instead of made, or null to go ahead. It's raised when
    /// this write was held while paused, or what triggered it (an email's or an invitation's arrival,
    /// <paramref name="received"/>, Graph's time) came in during a pause, even one that has ended: "arrived while paused
    /// (Wed 16 Dec 17:30 to Mon 4 Jan 09:00: leave)".</summary>
    public string? RaiseInstead(string what, string key, string? received)
    {
        if (By != Actor.Auto)
            return null;
        var pause = door.ReadPause();
        ledger ??= StateFiles.LoadObject(settings.HeldFile, () => []);
        if (ledger["held"] is JsonObject held && held[$"{what}|{key}"] is JsonValue v && v.TryGetValue<string>(out var at))
        {
            var window = (Parse(at) is { } t ? pause.WasPaused(Tool, t) : null)
                         ?? (Parse(ledger.Str("pause")) is { } since ? pause.WasPaused(Tool, since) : null);
            return window is null ? "held while paused" : "held while paused " + Window(window);
        }
        if (Parse(received) is { } r && pause.WasPaused(Tool, r) is { } came)
            return "arrived while paused " + Window(came);
        return null;
    }

    /// <summary>Before an automatic write that sends a note from the settings (a decline's, a cancellation's, a move's):
    /// the outbound guard on the note, to the people it goes to (unknown: checked as external). Null when it may go;
    /// otherwise why it's held, by kind and alias only, for the item raised in its place. Each note is checked once a run.
    /// An empty note sends no text.</summary>
    public string? NoteHeld(string what, string? note, IReadOnlyList<string>? to = null)
    {
        if (By != Actor.Auto || note is not { } text || text.Trim().Length == 0)
            return null;
        var cacheKey = text + "\u001f" + (to is null ? "" : string.Join(",", to.Select(a => a.ToLowerInvariant()).Order(StringComparer.Ordinal)));
        if (notes.TryGetValue(cacheKey, out var known))
            return known;
        if (door.GuardProblem is { } problem)
        {
            log($"{what}: held, nothing sent: {problem}");
            return notes[cacheKey] = "held: the outbound guard can't read its settings";
        }
        if (door.Guard is not { } guard)
            return notes[cacheKey] = null;
        string? why;
        try
        {
            var verdict = guard.Check(new OutboundMessage
            {
                Tool = Tool, Channel = "calendar", Destination = what, Recipients = to, Body = text, BodyFormat = TextFormat.Text, By = Actor.Auto,
            });
            foreach (var line in verdict.LogLines(null))
                log(Redact($"{what}: {line}"));
            why = verdict.IsClear ? null : "held by the outbound guard: " + string.Join("; ", verdict.Open().Select(f => f.Label));
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            why = $"held: the outbound guard failed ({error.GetType().Name})";
            log($"{what}: {why}, nothing sent");
        }
        return notes[cacheKey] = why;
    }

    /// <summary>"(Wed 16 Dec 17:30 to Mon 4 Jan 09:00: leave)", or "(since Wed 16 Dec 17:30)" for one still in force.</summary>
    public static string Window(PauseWindow window)
    {
        var zone = Clock.Provider.LocalTimeZone;
        string When(DateTimeOffset t) => TimeZoneInfo.ConvertTime(t, zone).ToString("ddd d MMM HH:mm", CultureInfo.InvariantCulture);
        return (window.To is { } to ? $"({When(window.From)} to {When(to)}" : $"(since {When(window.From)}")
               + (window.Reason is { Length: > 0 } reason ? $": {reason})" : ")");
    }

    /// <summary>A queue item for an automatic calendar write raised rather than made: what it would have done, why it
    /// wasn't, and the command that does it by hand. Kept or cleared like any item.</summary>
    public static JsonObject HeldItem(string key, string id, string received, string from, string subject, string rule, string why, string would,
        string? command, JsonNode? webLink = null) => new()
    {
        ["folder"] = "Calendar", ["type"] = HeldType, ["id"] = id, ["key"] = key, ["received"] = received, ["from"] = from,
        ["subject"] = subject, ["preview"] = "", ["rule"] = rule,
        ["check"] = $"RAISED, not done: {why}. The rule would have {would}."
                    + (command is null ? "" : $" To do it now: `{command}`.") + " Then `mail-triage keep <n>`.",
        ["webLink"] = webLink?.DeepClone(),
    };

    private static string Stamp(DateTimeOffset t) => t.ToString("yyyy-MM-dd'T'HH:mm:sszzz", CultureInfo.InvariantCulture);

    private static DateTimeOffset? Parse(string? text) =>
        text is { Length: > 0 } && DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out var at) ? at : null;

    /// <summary>The writes held in the current pause (mail-triage-held.json beside state_file): emptied when a new pause
    /// starts, kept after one ends so what it held is raised rather than made.</summary>
    private JsonObject Ledger(string pause)
    {
        ledger ??= StateFiles.LoadObject(settings.HeldFile, () => []);
        if (ledger.Str("pause") != pause)
        {
            ledger.Clear();
            ledger["pause"] = pause;
        }
        if (ledger["held"] is not JsonObject held)
            ledger["held"] = held = [];
        return held;
    }

    private void SaveLedger()
    {
        try
        {
            StateFiles.Save(settings.HeldFile, ledger!);
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            log($"pause: couldn't save {settings.HeldFile} ({error.GetType().Name}): a held write may be counted again");
        }
    }

    /// <summary>`mail-triage capabilities`: what this version honours, for right-hand's `pause status`.</summary>
    public static IReadOnlyList<string> Capabilities => LibDoor.Capabilities;

    /// <summary>The safe line for a log or a queued item: what held it, by kind and alias, never the text.</summary>
    public static string Why(DoorPass pass) => pass.Reason switch
    {
        HoldReason.Findings when pass.Verdict is { } v => "held by the outbound guard: " + string.Join("; ", v.Open().Select(f => f.Label)),
        HoldReason.GuardUnreadable => "held: the outbound guard can't read its settings",
        HoldReason.PauseUnreadable => "held: the pause file can't be read",
        HoldReason.Paused => "held while paused",
        _ => "not held",
    };
}
