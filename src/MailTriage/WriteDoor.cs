using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>Every change to mail goes through one of these. Nothing else in the tool can write to a mailbox.</summary>
public interface IMailWriter
{
    /// <summary>Mark read, then move to Deleted Items (recoverable).</summary>
    void Delete(string messageId);

    /// <summary>Move to a folder, left unread.</summary>
    void File(string messageId, string folderId);

    /// <summary>Forward to these addresses with a covering comment (sends mail: never resent, see Forwarding).</summary>
    void Forward(string messageId, IReadOnlyList<string> to, string comment);

    /// <summary>Mark read, and nothing else.</summary>
    void MarkRead(string messageId);

    /// <summary>Move an email back to the Inbox (1.32.0: `restore`), its read state left as it is. Sent once, never resent
    /// (IGraph.RequestOnce). Returns the moved message (Live), or null when the write was only journalled.</summary>
    JsonObject? Restore(string messageId);

    /// <summary>Send a draft as it is (1.36.0: `send-draft`): POST /me/messages/{id}/send with Mail.Send, no body, the
    /// immutable-id header. Sent once, never resent (IGraph.RequestOnce): a lost answer throws
    /// GraphDeliveryUnknownException.</summary>
    void SendDraft(string messageId);
}

/// <summary>Every change to the calendar goes through one of these. Each notifies other people.</summary>
public interface ICalendarWriter
{
    /// <summary>accept, tentative or decline; a comment only when a response is sent.</summary>
    void Respond(string eventId, string action, string note, bool send);

    /// <summary>A new start and end, as local wall-clock times in the calendar's zone; with a body (1.26.0), the occurrence's
    /// description too, in the same update.</summary>
    void Move(string eventId, DateTime start, DateTime end, string timezone, JsonObject? body = null);

    /// <summary>Cancel one of your meetings (an occurrence's id cancels that one only).</summary>
    void Cancel(string eventId, string comment);

    /// <summary>Take a meeting someone else has cancelled off your calendar: Outlook's "Remove from calendar". The
    /// one write here that notifies nobody, as you aren't the organiser (callers check).</summary>
    void Remove(string eventId);

    /// <summary>Create a hold in your own calendar (1.18.0): an event that invites no people, so it notifies nobody. The body is
    /// Holds.Body's; the writer refuses any attendee that isn't a resource in `rooms` (1.23.0). Returns the created event (Live), or null
    /// when the write was only journalled.</summary>
    JsonObject? Hold(JsonObject body, IReadOnlyCollection<string>? rooms = null);

    /// <summary>Send an invitation (1.24.0): create a meeting in your own calendar with these people on it, so Exchange
    /// sends each an invitation. The body is SendInvites.Body's; the writer refuses any person who isn't in `people` (the
    /// addresses the owner approved) and any resource that isn't in `rooms`. Sent once, never resent (IGraph.RequestOnce).
    /// Returns the created event (Live), or null when the write was only journalled.</summary>
    JsonObject? Invite(JsonObject body, IReadOnlyCollection<string> people, IReadOnlyCollection<string> rooms);

    /// <summary>Create a new series (1.38.0: `series-change`'s first step): with people, checked as an invitation is
    /// (only the people approved, rooms from `rooms`); without, as a hold is (rooms only). It must carry a recurrence.
    /// Sent once, never resent (IGraph.RequestOnce). Returns the created event (Live), or null when journalled.</summary>
    JsonObject? CreateSeries(JsonObject body, IReadOnlyCollection<string> people, IReadOnlyCollection<string> rooms);

    /// <summary>Change one of your series (1.38.0): the recurrence alone (`series-end`, a split's second step), or start, end
    /// and recurrence together (`series-change --whole`). Nothing else is sent. Sent once, never resent.</summary>
    void PatchSeries(string eventId, JsonObject patch);

    /// <summary>Set a Teams meeting's options (1.39.0: `series-change` copying the old meeting's to the new one's): PATCH
    /// /me/onlineMeetings/{id} with only the options TeamsOptions copies (OnlineMeetings.ReadWrite). It tells no one.
    /// Sent once, never resent (IGraph.RequestOnce).</summary>
    void PatchMeetingOptions(string meetingId, JsonObject options);
}

/// <summary>How a run may write: Live sends; Journal records what it would send and sends nothing; Refuse throws.
/// Shadow and replay runs never construct Live. A dry run uses Refuse, so a bug that writes fails loudly.</summary>
public enum WriteMode
{
    Live,
    Journal,
    Refuse,
}

/// <summary>One intended Graph write: the same method, path and body Live would send.</summary>
public sealed record WriteCall(string Method, string Url, JsonNode? Body)
{
    public string Text => $"{Method} {Url} {PyJson.Dump(Body, null, false)}";
}

/// <summary>The writers for one mode. Live writers write through the given (unfenced) Graph; the others never touch it.</summary>
public sealed class WriteDoor
{
    private WriteDoor(WriteMode mode, IMailWriter mail, ICalendarWriter calendar, List<WriteCall> journal, Gate? gate = null)
    {
        Mode = mode;
        Mail = mail;
        Calendar = calendar;
        Journal = journal;
        Gate = gate;
    }

    public WriteMode Mode { get; }

    /// <summary>The pause gate and the outbound guard (1.45.0): a Live door's writes each ask it first; a send's caller
    /// checks its text through it, and a preview shows what --yes would meet. Null: no gates (tests, journal and dry runs).</summary>
    public Gate? Gate { get; }
    public IMailWriter Mail { get; }
    public ICalendarWriter Calendar { get; }

    /// <summary>What a Journal door was asked to write, in order (empty otherwise).</summary>
    public List<WriteCall> Journal { get; }

    public static WriteDoor Live(IGraph graph, Gate? gate = null)
    {
        var send = new GraphWrites(graph, gate);
        return new WriteDoor(WriteMode.Live, send, send, [], gate);
    }

    public static WriteDoor Journaling(Action<WriteCall>? also = null)
    {
        var journal = new List<WriteCall>();
        var record = new GraphWrites(call =>
        {
            journal.Add(call);
            also?.Invoke(call);
        });
        return new WriteDoor(WriteMode.Journal, record, record, journal);
    }

    /// <summary>A door that refuses every write: a preview's (with the gates, so it can say what --yes would meet) or a dry run's.</summary>
    public static WriteDoor Refusing(Gate? gate = null)
    {
        var refuse = new GraphWrites(call => throw new WriteRefusedException($"{call.Method} {call.Url}"));
        return new WriteDoor(WriteMode.Refuse, refuse, refuse, [], gate);
    }

    public static WriteDoor For(WriteMode mode, IGraph graph, Action<WriteCall>? journal = null, Gate? gate = null) => mode switch
    {
        WriteMode.Live => Live(graph, gate),
        WriteMode.Journal => Journaling(journal),
        _ => Refusing(),
    };
}

/// <summary>The Graph calls for each write, exactly as the Python made them, sent to a Graph or to a sink.</summary>
internal sealed class GraphWrites : IMailWriter, ICalendarWriter
{
    private static readonly string[] MailScopes = ["Mail.ReadWrite"];
    private static readonly string[] SendScopes = ["Mail.Send"];
    private static readonly string[] CalendarScopes = ["Calendars.ReadWrite"];
    private readonly Func<WriteCall, string[], JsonObject?> send;
    private readonly Func<WriteCall, string[], IReadOnlyDictionary<string, string>?, JsonObject?> sendOnce;

    /// <summary>A draft's send (1.36.0): the immutable id it was read by, and Graph's required Content-Length: 0 for a POST
    /// with no body.</summary>
    internal static readonly IReadOnlyDictionary<string, string> SendDraftHeaders = new Dictionary<string, string>
    {
        ["Prefer"] = SendDrafts.ImmutableId,
        ["Content-Length"] = "0",
    };

    /// <summary>1.45.0: every write asks the gate first (the pause; a send's text was checked by its caller), so nothing
    /// reaches Microsoft while it holds: WriteHeldException, nothing sent.</summary>
    private readonly Gate? gate;

    public GraphWrites(IGraph graph, Gate? gate = null)
    {
        this.gate = gate;
        send = (call, scopes) => graph.Request(call.Url, call.Method, call.Body, scopes);
        sendOnce = (call, scopes, headers) => graph.RequestOnce(call.Url, call.Method, call.Body, scopes, headers);
        Sends = true;
    }

    /// <summary>The gates this writer asks (null: none, as in a journal or a refusing writer).</summary>
    public Gate? Gate => gate;

    private void Ask(string what) => gate?.Write(what);

    public GraphWrites(Action<WriteCall> sink)
    {
        send = (call, _) =>
        {
            sink(call);
            return null;
        };
        sendOnce = (call, scopes, _) => send(call, scopes);
    }

    /// <summary>Whether writes really reach Graph (Live), rather than a journal or a refusal: a forward is only
    /// recorded as sent when it was.</summary>
    public bool Sends { get; }

    public void Delete(string messageId)
    {
        Ask(MailTriage.Gate.Delete);
        send(new WriteCall("PATCH", $"/me/messages/{messageId}", new JsonObject { ["isRead"] = true }), MailScopes);
        send(new WriteCall("POST", $"/me/messages/{messageId}/move", new JsonObject { ["destinationId"] = "deleteditems" }), MailScopes);
    }

    public void File(string messageId, string folderId)
    {
        Ask(MailTriage.Gate.File);
        send(new WriteCall("POST", $"/me/messages/{messageId}/move", new JsonObject { ["destinationId"] = folderId }), MailScopes);
    }

    public void Forward(string messageId, IReadOnlyList<string> to, string comment)
    {
        Ask(MailTriage.Gate.Forward);
        send(new WriteCall("POST", $"/me/messages/{messageId}/forward", new JsonObject
        {
            ["comment"] = comment,
            ["toRecipients"] = new JsonArray(to.Select(a => (JsonNode)new JsonObject { ["emailAddress"] = new JsonObject { ["address"] = a } }).ToArray()),
        }), SendScopes);
    }

    public void MarkRead(string messageId)
    {
        Ask(MailTriage.Gate.MarkRead);
        send(new WriteCall("PATCH", $"/me/messages/{messageId}", new JsonObject { ["isRead"] = true }), MailScopes);
    }

    public JsonObject? Restore(string messageId)
    {
        Ask(MailTriage.Gate.Restore);
        return sendOnce(new WriteCall("POST", $"/me/messages/{messageId}/move", new JsonObject { ["destinationId"] = "inbox" }), MailScopes, null);
    }

    public void SendDraft(string messageId)
    {
        Ask(MailTriage.Gate.DraftSend);
        sendOnce(new WriteCall("POST", $"/me/messages/{messageId}/send", null), SendScopes, SendDraftHeaders);
    }

    public void Respond(string eventId, string action, string note, bool send)
    {
        Ask(action == "decline" ? MailTriage.Gate.Decline : MailTriage.Gate.Answer);
        var verb = action switch
        {
            "accept" => "accept",
            "tentative" => "tentativelyAccept",
            "decline" => "decline",
            _ => throw new KeyNotFoundException(Py.ReprString(action)),
        };
        var body = new JsonObject { ["sendResponse"] = send };
        if (note.Length > 0 && send)
            body["comment"] = note;
        this.send(new WriteCall("POST", $"/me/events/{eventId}/{verb}", body), CalendarScopes);
    }

    public void Move(string eventId, DateTime start, DateTime end, string timezone, JsonObject? body = null)
    {
        JsonObject When(DateTime t) => new() { ["dateTime"] = PyTime.Strftime(t, "%Y-%m-%dT%H:%M:00"), ["timeZone"] = timezone };
        Ask(MailTriage.Gate.Move);
        var patch = new JsonObject { ["start"] = When(start), ["end"] = When(end) };
        if (body is not null)
            patch["body"] = body;
        send(new WriteCall("PATCH", $"/me/events/{eventId}", patch), CalendarScopes);
    }

    public void Cancel(string eventId, string comment)
    {
        Ask(MailTriage.Gate.Cancel);
        send(new WriteCall("POST", $"/me/events/{eventId}/cancel", new JsonObject { ["comment"] = comment }), CalendarScopes);
    }

    public void Remove(string eventId)
    {
        Ask(MailTriage.Gate.Remove);
        send(new WriteCall("DELETE", $"/me/events/{eventId}", null), CalendarScopes);
    }

    public JsonObject? Hold(JsonObject body, IReadOnlyCollection<string>? rooms = null)
    {
        Holds.CheckOnlyRooms(body, rooms);
        Ask(MailTriage.Gate.Hold);
        return send(new WriteCall("POST", "/me/events", body), CalendarScopes);
    }

    public JsonObject? Invite(JsonObject body, IReadOnlyCollection<string> people, IReadOnlyCollection<string> rooms)
    {
        SendInvites.CheckAttendees(body, people, rooms);
        Ask(MailTriage.Gate.Invitation);
        return sendOnce(new WriteCall("POST", "/me/events", body), CalendarScopes, null);
    }

    public JsonObject? CreateSeries(JsonObject body, IReadOnlyCollection<string> people, IReadOnlyCollection<string> rooms)
    {
        if (body["recurrence"] is not JsonObject)
            throw new InvalidOperationException("Refusing to create a series with no recurrence.");
        if (people.Count == 0)
            Holds.CheckOnlyRooms(body, rooms);
        else
            SendInvites.CheckAttendees(body, people, rooms);
        Ask(MailTriage.Gate.Series);
        return sendOnce(new WriteCall("POST", "/me/events", body), CalendarScopes, null);
    }

    public void PatchSeries(string eventId, JsonObject patch)
    {
        foreach (var (key, _) in patch)
            if (key is not ("recurrence" or "start" or "end"))
                throw new InvalidOperationException($"Refusing to change {key} on a series: only its times and recurrence are changed here.");
        if (patch["recurrence"] is not JsonObject)
            throw new InvalidOperationException("Refusing a series change without its recurrence.");
        Ask(MailTriage.Gate.SeriesChange);
        sendOnce(new WriteCall("PATCH", $"/me/events/{eventId}", patch), CalendarScopes, null);
    }

    public void PatchMeetingOptions(string meetingId, JsonObject options)
    {
        if (options.Count == 0)
            throw new InvalidOperationException("Refusing a meeting-options change with nothing in it.");
        foreach (var (key, _) in options)
            if (!TeamsOptions.IsCopyable(key))
                throw new InvalidOperationException($"Refusing to change {key} on a Teams meeting: only its meeting options are changed here.");
        Ask(MailTriage.Gate.Options);
        sendOnce(new WriteCall("PATCH", $"/me/onlineMeetings/{meetingId}", options), TeamsOptions.Scopes, null);
    }
}
