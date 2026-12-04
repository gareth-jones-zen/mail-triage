using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>The few Graph calls triage makes. Reads go through a ReadOnlyGraph; writes only through the write door.</summary>
public sealed class Mailbox
{
    public static readonly string[] Scopes = ["Mail.ReadWrite"];
    public static readonly string[] ReadOnlyScopes = ["Mail.Read"];   // a dry run only reads, so it works before Mail.ReadWrite is granted
    public const string Fields = "id,internetMessageId,subject,from,receivedDateTime,isRead,bodyPreview,webLink";

    public Mailbox(IGraph graph, IMailWriter writer, bool dryRun = false)
    {
        Graph = graph as ReadOnlyGraph ?? new ReadOnlyGraph(graph);
        Writer = writer;
        ReadScopes = dryRun ? ReadOnlyScopes : Scopes;
    }

    /// <summary>For reads only.</summary>
    public IGraph Graph { get; }

    public IMailWriter Writer { get; }

    public IReadOnlyList<string> ReadScopes { get; }

    /// <summary>Folder ids already looked up (1.43.0): this run's own unless the watcher gives one that lasts as long as it
    /// does. A null given is a cache of the mailbox's own.</summary>
    public FolderIds? Folders
    {
        get => folders;
        init => folders = value ?? new FolderIds();
    }

    private readonly FolderIds folders = new();

    /// <summary>By display name, searching the whole tree, as triage folders are often nested. 1.43.0: remembered in
    /// <see cref="Folders"/>; <see cref="InFolder{T}"/> looks it up again if Graph no longer knows the id.</summary>
    public string FolderId(string name)
    {
        if (folders.Get(name) is { } known)
            return known;
        var id = LookUpFolder(name);
        folders.Set(name, id);
        return id;
    }

    /// <summary>A read of one folder by its name (1.43.0): through the remembered id, and once more through a fresh
    /// look-up if Graph answers 404 for it (the folder was deleted and made again, or renamed and another given its name).
    /// read must finish its reading before it returns (a list, not a lazy sequence), so a 404 is seen here.</summary>
    public T InFolder<T>(string name, Func<string, T> read)
    {
        var remembered = folders.Get(name) is not null;
        var id = FolderId(name);
        try
        {
            return read(id);
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status == 404 && remembered)
        {
            folders.Forget(name);
            return read(FolderId(name));
        }
    }

    private string LookUpFolder(string name)
    {
        var waiting = new List<string> { "/me/mailFolders?$top=100&includeHiddenFolders=false" };
        while (waiting.Count > 0)
        {
            var url = waiting[^1];
            waiting.RemoveAt(waiting.Count - 1);
            foreach (var folder in Graph.Pages(url, ReadScopes))
            {
                if (folder.Req("displayName").ToLowerInvariant() == name.ToLowerInvariant())
                    return folder.Req("id");
                if (folder.Truthy("childFolderCount"))
                    waiting.Add($"/me/mailFolders/{folder.Req("id")}/childFolders?$top=100");
            }
        }
        throw new LookupException($"No mail folder called {Py.ReprString(name)}");
    }

    /// <summary>A folder by its path from the top, such as "Inbox/Projects" (/ or \ between).</summary>
    public string FolderPath(string path)
    {
        var parts = PyRegex.Get(@"[/\\]").Split(path).Where(p => p.Length > 0).ToList();
        var url = "/me/mailFolders?$top=100";
        string? found = null;
        foreach (var part in parts)
        {
            found = Graph.Pages(url, ReadScopes).Where(f => f.Req("displayName").ToLowerInvariant() == part.ToLowerInvariant())
                .Select(f => f.Req("id")).FirstOrDefault();
            if (found is null)
                throw new LookupException($"No mail folder {Py.ReprString(path)} (no {Py.ReprString(part)})");
            url = $"/me/mailFolders/{found}/childFolders?$top=100";
        }
        return found!;
    }

    public void File(string messageId, string folderId) => Writer.File(messageId, folderId);

    public List<JsonObject> Messages(string folderId, string? since)
    {
        var query = new List<(string, string)>();
        if (since is not null)
            query.Add(("$filter", $"receivedDateTime ge {since}T00:00:00Z"));
        query.Add(("$select", Fields));
        query.Add(("$orderby", "receivedDateTime desc"));
        query.Add(("$top", "50"));
        return Graph.Pages($"/me/mailFolders/{folderId}/messages?{Url.Encode(query)}", ReadScopes).ToList();
    }

    /// <summary>What's read of each Sent Items message (1.19.0); Graph adds @odata.type for meeting messages.</summary>
    public const string SentFields = "id,subject,sentDateTime,hasAttachments,toRecipients,bodyPreview,isRead";

    /// <summary>Sent Items, newest first: all of it, or (since: a UTC time, yyyy-mm-ddTHH:MM:SSZ) what was sent since.</summary>
    public List<JsonObject> SentMessages(string? since)
    {
        var query = new List<(string, string)>();
        if (since is not null)
            query.Add(("$filter", $"sentDateTime ge {since}"));
        query.Add(("$select", SentFields));
        query.Add(("$orderby", "sentDateTime desc"));
        query.Add(("$top", "50"));
        return Graph.Pages($"/me/mailFolders/sentitems/messages?{Url.Encode(query)}", ReadScopes).ToList();
    }

    /// <summary>One message in full (a meeting message's meetingMessageType, startDateTime and endDateTime included).</summary>
    public JsonObject Message(string messageId) => Graph.Request($"/me/messages/{messageId}", scopes: ReadScopes);

    /// <summary>A message's MAPI message class (PidTagMessageClass), or null: Outlook's "Follow" notification is
    /// IPM.Schedule.Meeting.Resp.Tent.Follow, typed by Graph as an eventMessageResponse with no meetingMessageType it names.</summary>
    public string? MessageClass(string messageId)
    {
        var expand = Uri.EscapeDataString("singleValueExtendedProperties($filter=id eq 'String 0x001A')");
        var m = Graph.Request($"/me/messages/{messageId}?$select=id&$expand={expand}", scopes: ReadScopes);
        return m.Get("singleValueExtendedProperties").Objects().Select(p => p.Str("value")).FirstOrDefault(v => v is not null);
    }

    public string Body(string messageId) =>
        Graph.Request($"/me/messages/{messageId}?$select=body", scopes: ReadScopes).Get("body").Req("content");

    public void Delete(string messageId) => Writer.Delete(messageId);

    public void Forward(string messageId, IReadOnlyList<string> to, string comment) => Writer.Forward(messageId, to, comment);

    public void MarkRead(string messageId) => Writer.MarkRead(messageId);
}

/// <summary>Mail folders' ids by display name (any case), as looked up (1.43.0). The watcher keeps one for as long as it
/// runs, so a run doesn't walk the folder tree for each folder it reads; a single run has its own.</summary>
public sealed class FolderIds
{
    private readonly Dictionary<string, string> ids = new(StringComparer.Ordinal);
    private readonly Lock gate = new();

    public string? Get(string name)
    {
        lock (gate)
            return ids.GetValueOrDefault(name.ToLowerInvariant());
    }

    public void Set(string name, string id)
    {
        lock (gate)
            ids[name.ToLowerInvariant()] = id;
    }

    public void Forget(string name)
    {
        lock (gate)
            ids.Remove(name.ToLowerInvariant());
    }

    public int Count
    {
        get
        {
            lock (gate)
                return ids.Count;
        }
    }
}

/// <summary>Not found (Python's LookupError): a folder, a queue number, an id.</summary>
public sealed class LookupException(string message) : Exception(message);

/// <summary>urllib.parse.urlencode, as Python quotes: spaces as "+", and only letters, digits and _.-~ left as they are.</summary>
public static class Url
{
    public static string Encode(IEnumerable<(string Key, string Value)> pairs) =>
        string.Join("&", pairs.Select(p => QuotePlus(p.Key) + "=" + QuotePlus(p.Value)));

    public static string QuotePlus(string text)
    {
        var b = new System.Text.StringBuilder();
        foreach (var by in System.Text.Encoding.UTF8.GetBytes(text))
        {
            var c = (char)by;
            if (char.IsAsciiLetterOrDigit(c) || c is '_' or '.' or '-' or '~')
                b.Append(c);
            else if (c == ' ')
                b.Append('+');
            else
                b.Append('%').Append(by.ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
        }
        return b.ToString();
    }
}
