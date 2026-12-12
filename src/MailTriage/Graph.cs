using System.Text.Json.Nodes;
using M365Graph;

namespace MailTriage;

/// <summary>The Graph calls the tool makes: m365_graph's request() and pages(). Synchronous, as the Python was.</summary>
public interface IGraph
{
    /// <summary>One request; a relative path or an absolute nextLink. Returns the JSON object ({} for an empty reply).</summary>
    JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null);

    /// <summary>Every item across @odata.nextLink pages, the same headers on every page. Lazy, as Python's generator.</summary>
    IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null);

    /// <summary>A write that must never be applied twice, whatever its method (sending an invitation): sent once, and never
    /// again after a 5xx, a timeout or a dropped connection that may have reached Microsoft (only a 429, or a request that
    /// never connected, is retried). A refusal (4xx) throws GraphRequestException; a 5xx or an answer lost after sending
    /// throws GraphDeliveryUnknownException. Request sends a POST or PATCH the same way; this says so at the call. A fake
    /// Graph's Request stands in.</summary>
    JsonObject RequestOnce(string url, string method, JsonNode? body, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null) =>
        Request(url, method, body, scopes, headers);

    /// <summary>Whether a token for these scopes can be had silently (1.36.0: send-draft's Permission line): true, false
    /// (a sign-in would be needed), or null when it can't be told (a fake, or the check itself failed). Never opens a
    /// browser and calls nothing on Graph.</summary>
    bool? Granted(IReadOnlyList<string> scopes) => null;

    /// <summary>Several GETs at once (1.44.0, `threads`): Graph's /$batch through M365Graph's BatchGetAsync, which keeps to
    /// the Outlook cap, splits into calls of up to 20 and retries a 429 or 5xx per request after its Retry-After. One
    /// answer per url, in order; a request still failing after its tries comes back as it came (its status and body),
    /// never thrown here. GET only, so nothing in it can be applied twice. A fake Graph gets this default: each url read
    /// through Request in turn, a GraphRequestException kept as that url's answer.</summary>
    IReadOnlyList<GraphBatchResponse> BatchGet(IReadOnlyList<string> urls, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null)
    {
        var answers = new List<GraphBatchResponse>(urls.Count);
        foreach (var url in urls)
        {
            try
            {
                answers.Add(new GraphBatchResponse(url, System.Net.HttpStatusCode.OK, Request(url, "GET", null, scopes, headers)));
            }
            catch (GraphRequestException error)
            {
                answers.Add(new GraphBatchResponse(url, error.Status, ErrorBody(error.Body)) { RetryAfter = error.RetryAfter });
            }
        }
        return answers;
    }

    /// <summary>A refusal's body as JSON when it is JSON, else as text (null for none).</summary>
    private static JsonNode? ErrorBody(string body)
    {
        if (string.IsNullOrEmpty(body))
            return null;
        try
        {
            return JsonNode.Parse(body);
        }
        catch (System.Text.Json.JsonException)
        {
            return JsonValue.Create(body);
        }
    }
}

/// <summary>How many requests a Graph has sent (1.43.0): each request, and each page of a paged read; a retry isn't
/// counted again (M365Graph logs each). A run's done line says how many it made.</summary>
public interface IGraphCalls
{
    long Calls { get; }
}

/// <summary>A write was asked of a Graph that only reads: a bug, never a decision. Nothing was sent.</summary>
public class WriteRefusedException : Exception
{
    public WriteRefusedException(string what)
        : base($"Refused a write ({what}): this run may only read.")
    {
    }

    /// <summary>For a write refused for another reason (1.45.0: WriteHeldException, held at the write door).</summary>
    protected WriteRefusedException(string message, bool _)
        : base(message)
    {
    }
}

/// <summary>The second fence, under the write door: every read goes through this, which refuses any method but GET,
/// and the one POST that only reads (getSchedule). The mail and calendar code reads only through it.</summary>
public sealed class ReadOnlyGraph(IGraph inner) : IGraph
{
    public const string SchedulePath = "/me/calendar/getSchedule";

    public static bool Allowed(string url, string method) =>
        method == "GET" || (method == "POST" && url == SchedulePath);

    public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null)
    {
        if (!Allowed(url, method))
            throw new WriteRefusedException($"{method} {url}");
        return inner.Request(url, method, body, scopes, headers);
    }

    public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null) =>
        inner.Pages(url, scopes, headers);

    public JsonObject RequestOnce(string url, string method, JsonNode? body, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null) =>
        throw new WriteRefusedException($"{method} {url}");

    public bool? Granted(IReadOnlyList<string> scopes) => inner.Granted(scopes);

    /// <summary>GETs only, so a batch passes the fence as it is.</summary>
    public IReadOnlyList<GraphBatchResponse> BatchGet(IReadOnlyList<string> urls, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null) =>
        inner.BatchGet(urls, scopes, headers);
}

/// <summary>The real Graph, through background-tools-lib's M365Graph (the shared sign-in, timeouts, retries, IPv4
/// first). The calls go through a small transport so the mapping is tested without a network.
/// <para>Retries follow M365Graph's policy by method: a GET or DELETE is retried after a 5xx or a dropped connection; a
/// POST or PATCH is sent once, and an answer lost after sending (a 5xx, a timeout, a reset) throws
/// GraphDeliveryUnknownException, never resent. The one POST that only reads (getSchedule) is retried as a GET is.</para>
/// <para>1.43.0: pages are read here, a GET per @odata.nextLink (as M365Graph's PagesAsync reads them), so every page is
/// counted (<see cref="IGraphCalls"/>).</para></summary>
public sealed class M365GraphAdapter : IGraph, IGraphCalls
{
    private readonly Func<string, HttpMethod, JsonNode?, IReadOnlyList<string>?, IReadOnlyDictionary<string, string>?, GraphRetryPolicy?, Task<JsonObject>> request;
    private readonly Func<string, IReadOnlyList<string>?, IReadOnlyDictionary<string, string>?, IAsyncEnumerable<JsonNode?>>? pages;
    private long calls;

    public M365GraphAdapter(GraphClient client)
        : this((url, method, body, scopes, headers, policy) => client.RequestAsync(url, method, body, scopes, headers, policy: policy), null)
    {
        Client = client;
    }

    /// <summary>pages, when given, stands in for the paged read (a test's, counted as one call); null reads each page
    /// through request.</summary>
    internal M365GraphAdapter(
        Func<string, HttpMethod, JsonNode?, IReadOnlyList<string>?, IReadOnlyDictionary<string, string>?, GraphRetryPolicy?, Task<JsonObject>> request,
        Func<string, IReadOnlyList<string>?, IReadOnlyDictionary<string, string>?, IAsyncEnumerable<JsonNode?>>? pages)
    {
        this.request = request;
        this.pages = pages;
    }

    public GraphClient? Client { get; }

    /// <summary>Requests sent through this adapter so far: each request, and each page of a paged read.</summary>
    public long Calls => Interlocked.Read(ref calls);

    /// <summary>The policy a call gets: retried as a read for getSchedule (a POST that only reads); otherwise M365Graph's
    /// default for the method (null).</summary>
    internal static GraphRetryPolicy? PolicyFor(string url, string method) =>
        method == "POST" && url == ReadOnlyGraph.SchedulePath ? GraphRetryPolicy.Read : null;

    public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null)
    {
        Interlocked.Increment(ref calls);
        return request(url, new HttpMethod(method), body, scopes, headers, PolicyFor(url, method)).GetAwaiter().GetResult();
    }

    public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null)
    {
        if (pages is not null)
        {
            Interlocked.Increment(ref calls);
            foreach (var item in pages(url, scopes, headers).ToBlockingEnumerable())
                if (item is JsonObject o)
                    yield return o;
            yield break;
        }
        // As M365Graph's PagesAsync: a GET per page, the same scopes and headers on each, until there's no nextLink.
        string? next = url;
        while (!string.IsNullOrEmpty(next))
        {
            Interlocked.Increment(ref calls);
            var page = request(next, HttpMethod.Get, null, scopes, headers, null).GetAwaiter().GetResult();
            if (page["value"] is JsonArray items)
                foreach (var item in items)
                    if (item is JsonObject o)
                        yield return o;
            next = page["@odata.nextLink"] is JsonValue link && link.TryGetValue<string>(out var text) ? text : null;
        }
    }

    /// <summary>With M365Graph's Write policy whatever the method: only a 429, or a request that never connected, is sent
    /// again; a 5xx or an answer lost after sending throws GraphDeliveryUnknownException.</summary>
    public JsonObject RequestOnce(string url, string method, JsonNode? body, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null)
    {
        Interlocked.Increment(ref calls);
        return request(url, new HttpMethod(method), body, scopes, headers, GraphRetryPolicy.Write).GetAwaiter().GetResult();
    }

    /// <summary>Through M365Graph's BatchGetAsync (1.44.0): each request in a batch counts as a call. Without a client (the
    /// test transport), each url is read through request in turn.</summary>
    public IReadOnlyList<GraphBatchResponse> BatchGet(IReadOnlyList<string> urls, IReadOnlyList<string>? scopes = null,
        IReadOnlyDictionary<string, string>? headers = null)
    {
        if (urls.Count == 0)
            return [];
        if (Client is null)
            return ((IGraph)new Unbatched(this)).BatchGet(urls, scopes, headers);
        Interlocked.Add(ref calls, urls.Count);
        return Client.BatchGetAsync(urls, scopes, headers).GetAwaiter().GetResult();
    }

    /// <summary>The adapter with IGraph's default BatchGet (a request each).</summary>
    private sealed class Unbatched(M365GraphAdapter inner) : IGraph
    {
        public JsonObject Request(string url, string method = "GET", JsonNode? body = null, IReadOnlyList<string>? scopes = null,
            IReadOnlyDictionary<string, string>? headers = null) => inner.Request(url, method, body, scopes, headers);

        public IEnumerable<JsonObject> Pages(string url, IReadOnlyList<string>? scopes = null, IReadOnlyDictionary<string, string>? headers = null) =>
            inner.Pages(url, scopes, headers);
    }

    /// <summary>A silent token request (interactive false): never a browser; nothing is sent to Graph with it.</summary>
    public bool? Granted(IReadOnlyList<string> scopes)
    {
        if (Client is null)
            return null;
        try
        {
            Client.TokenAsync(scopes, false).GetAwaiter().GetResult();
            return true;
        }
        catch (SignInNeededException)
        {
            return false;
        }
        catch (Exception error) when (error is not OutOfMemoryException)
        {
            return null;
        }
    }

    /// <summary>A client as cli.py's client(): the settings' cache, tenant and login hint, never a browser when
    /// interactive is false. log gets M365Graph's notices (each retry, a call slower than 15 s, a wait for an Outlook
    /// slot); with none they go to standard error, which the windowless watcher loses (1.43.0: the CLI passes
    /// <see cref="GraphLog"/>).</summary>
    public static GraphClient Create(Settings settings, bool? interactive, Action<string>? log = null) =>
        new(new GraphClientOptions
        {
            CachePath = settings.MsalCache ?? M365Graph.Graph.DefaultCachePath,
            Tenant = settings.Tenant,
            LoginHint = settings.LoginHint,
            Scopes = Mailbox.Scopes,
            Interactive = interactive,
            SignInHint = "At a console, run: mail-triage sign-in",
            Log = log,
        });

    /// <summary>Where M365Graph's notices go (1.43.0): the tool's log, each line "graph: ...", and standard error as before
    /// (seen at a console, nowhere in the background exe). Never throws.</summary>
    public static Action<string> GraphLog(Settings settings, TextWriter? echo = null)
    {
        var file = WinBackground.Logger.Create(settings.LogFile);
        var err = echo ?? Console.Error;
        return text =>
        {
            file($"graph: {text}");
            try
            {
                err.WriteLine(text);
                err.Flush();
            }
            catch (Exception error) when (error is IOException or ObjectDisposedException)
            {
                // the log file still has it
            }
        };
    }
}
