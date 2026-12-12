using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>One message as the conversation reader sees it (1.44.0): who it's from, when, and what kind it is. No body.</summary>
public sealed record ThreadMessage(
    string Id,
    string ConversationId,
    string? InternetMessageId,
    string? WebLink,
    string FromName,
    string FromAddress,
    DateTime Utc,
    bool IsDraft,
    bool IsMeeting,
    bool IsAutomated,
    string Subject,
    string Preview);

/// <summary>Reads conversations across every folder, for `threads` (1.44.0), and built to be read the other way round
/// later (`--waiting-on me`: the owner's own replies in conversations others started). Reads only: every request is a
/// GET in a Graph /$batch (<see cref="IGraph.BatchGet"/>), a page's @odata.nextLink read in the next round, so a long
/// conversation costs a request a page and a hundred conversations a handful of calls. A request still failing after
/// the batch's own retries (a 429 past its Retry-After, a 5xx) is thrown as Graph's error, so a caller's Settle can hold
/// it in the settling window; nothing here is ever sent twice, as nothing here writes.</summary>
public sealed class Conversations(IGraph graph, IReadOnlyList<string>? scopes = null)
{
    /// <summary>What's read of each message: enough to say who and when, never its body.</summary>
    public const string Fields = "id,conversationId,internetMessageId,webLink,from,sender,sentDateTime,receivedDateTime,isDraft,subject,bodyPreview";

    /// <summary>The MAPI message class (PidTagMessageClass) alongside, to tell an automatic reply or a receipt from a reply.</summary>
    public static readonly string ClassExpand = "singleValueExtendedProperties($filter=id eq 'String 0x001A')";

    private readonly IGraph graph = graph as ReadOnlyGraph ?? new ReadOnlyGraph(graph);
    private readonly IReadOnlyList<string> scopes = scopes ?? Mailbox.ReadOnlyScopes;

    /// <summary>Requests made through this reader (each in a batch), and the batch rounds they took.</summary>
    public long Requests { get; private set; }

    public long Rounds { get; private set; }

    /// <summary>Every message in each conversation, in any folder (Sent Items, Deleted Items, the Inbox and the rest),
    /// oldest first; a conversation with none (or one Graph no longer knows) has an empty list.</summary>
    public Dictionary<string, List<ThreadMessage>> Read(IReadOnlyCollection<string> conversationIds)
    {
        var ids = conversationIds.Distinct(StringComparer.Ordinal).ToList();
        var urls = ids.Select(ConversationUrl).ToList();
        var pages = ReadAll(urls, follow: true);
        var found = new Dictionary<string, List<ThreadMessage>>(StringComparer.Ordinal);
        for (var i = 0; i < ids.Count; i++)
            found[ids[i]] = [.. pages[i].Select(ToMessage).OrderBy(m => m.Utc)];
        return found;
    }

    /// <summary>The messages each address sent that reached this mailbox since a time (UTC), any folder, newest first: the
    /// first page only (at most <paramref name="top"/>), which is plenty to say they've been in touch.</summary>
    public Dictionary<string, List<ThreadMessage>> From(IReadOnlyDictionary<string, DateTime> sinceUtc, int top = 25)
    {
        var addresses = sinceUtc.Keys.ToList();
        var urls = addresses.Select(a => FromUrl(a, sinceUtc[a], top)).ToList();
        var pages = ReadAll(urls, follow: false);
        var found = new Dictionary<string, List<ThreadMessage>>(StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < addresses.Count; i++)
            found[addresses[i]] = [.. pages[i].Select(ToMessage).Where(m => m.Utc >= sinceUtc[addresses[i]]).OrderByDescending(m => m.Utc)];
        return found;
    }

    /// <summary>The read of one conversation: Graph won't order a conversationId filter, so it's ordered here.</summary>
    public static string ConversationUrl(string conversationId) =>
        "/me/messages?" + Url.Encode([
            ("$filter", $"conversationId eq '{Quote(conversationId)}'"),
            ("$select", Fields),
            ("$expand", ClassExpand),
            ("$top", "50"),
        ]);

    /// <summary>The read of one person's mail since a time; <paramref name="fields"/> defaults to <see cref="Fields"/>
    /// (1.46.0: `written-since` adds the recipients).</summary>
    public static string FromUrl(string address, DateTime sinceUtc, int top, string? fields = null) =>
        "/me/messages?" + Url.Encode([
            ("$filter", $"from/emailAddress/address eq '{Quote(address)}' and receivedDateTime ge {Utc(sinceUtc)}"),
            ("$select", fields ?? Fields),
            ("$expand", ClassExpand),
            ("$top", top.ToString(System.Globalization.CultureInfo.InvariantCulture)),
        ]);

    /// <summary>A value for an OData string literal: a single quote doubled.</summary>
    public static string Quote(string value) => value.Replace("'", "''");

    public static string Utc(DateTime utc) =>
        utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", System.Globalization.CultureInfo.InvariantCulture);

    /// <summary>Each url's items, in the order of urls: a batch round for every url still open, then (follow) another for
    /// each @odata.nextLink, until none is left. A request that failed after the batch's retries is thrown as its Graph
    /// error (a 429 is GraphRequestException with Throttled, which Settle holds while settling).
    /// <para>more (1.46.0), when given, says for each url whether Graph had a further page it wasn't asked to follow.</para></summary>
    internal List<List<JsonObject>> ReadAll(IReadOnlyList<string> urls, bool follow, bool[]? more = null)
    {
        var items = urls.Select(_ => new List<JsonObject>()).ToList();
        var open = urls.Select((url, i) => (Url: url, Index: i)).ToList();
        while (open.Count > 0)
        {
            Rounds++;
            Requests += open.Count;
            var answers = graph.BatchGet([.. open.Select(o => o.Url)], scopes);
            var next = new List<(string, int)>();
            for (var k = 0; k < open.Count; k++)
            {
                var page = answers[k].Json();
                items[open[k].Index].AddRange(page.Get("value").Objects());
                if (page.Str("@odata.nextLink") is { Length: > 0 } link)
                {
                    if (follow)
                        next.Add((link, open[k].Index));
                    else if (more is not null)
                        more[open[k].Index] = true;
                }
            }
            open = next;
        }
        return items;
    }

    public static ThreadMessage ToMessage(JsonObject m)
    {
        var from = m.Get("from").Get("emailAddress") ?? m.Get("sender").Get("emailAddress");
        var when = m.Str("receivedDateTime") ?? m.Str("sentDateTime");
        var messageClass = MessageClass(m);
        var meeting = IsEventMessage(m) || (messageClass?.StartsWith("IPM.Schedule.", StringComparison.OrdinalIgnoreCase) ?? false);
        return new ThreadMessage(
            m.Req("id"), m.StrOr("conversationId"), m.Str("internetMessageId"), m.Str("webLink"),
            from.StrOr("name"), from.StrOr("address").ToLowerInvariant(),
            when is null ? DateTime.MinValue : ParseUtc(when),
            m.Truthy("isDraft"), meeting, IsAutomated(messageClass), m.StrOr("subject"), m.StrOr("bodyPreview"));
    }

    /// <summary>Graph's ISO time (with Z or an offset) as UTC.</summary>
    public static DateTime ParseUtc(string iso) =>
        DateTimeOffset.Parse(iso, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AssumeUniversal).UtcDateTime;

    /// <summary>A meeting message (a request, update, cancellation or response), by Graph's type, never by subject.</summary>
    public static bool IsEventMessage(JsonObject m) =>
        m.Str("@odata.type") is { } t && t.StartsWith("#microsoft.graph.eventMessage", StringComparison.Ordinal);

    /// <summary>Message classes nobody typed: an automatic reply or a rule's reply (IPM.Note.Rules.*), a delivery or read
    /// report (REPORT.*), a recall. Never told by subject.</summary>
    public static bool IsAutomated(string? messageClass) =>
        messageClass is not null
        && (messageClass.StartsWith("IPM.Note.Rules.", StringComparison.OrdinalIgnoreCase)
            || messageClass.StartsWith("REPORT.", StringComparison.OrdinalIgnoreCase)
            || messageClass.StartsWith("IPM.Outlook.Recall", StringComparison.OrdinalIgnoreCase)
            || messageClass.StartsWith("IPM.Recall", StringComparison.OrdinalIgnoreCase));

    /// <summary>The message class read with <see cref="ClassExpand"/>, or null.</summary>
    public static string? MessageClass(JsonObject m) =>
        m.Get("singleValueExtendedProperties").Objects().Select(p => p.Str("value")).FirstOrDefault(v => v is not null);
}
