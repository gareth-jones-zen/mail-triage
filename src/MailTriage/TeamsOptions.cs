using System.Text.Json;
using System.Text.Json.Nodes;
using M365Graph;
using PyCompat;

namespace MailTriage;

/// <summary>A Teams meeting's options (1.39.0, `[series] copy_teams_options`): what `series-change` copies from the old
/// series' online meeting to the new one's, so a split keeps its lobby, presenters and recording. The options live on the
/// online meeting, not the event, so a new series starts at the defaults; reading and changing them needs
/// OnlineMeetings.ReadWrite (delegated). Each meeting is found by its join link
/// (`GET /me/onlineMeetings?$filter=JoinWebUrl eq '...'`) and changed with one `PATCH /me/onlineMeetings/{id}` of only the
/// options that differ: it sends nothing to anyone and sets fixed values, so a lost answer is settled by reading the
/// meeting again and sending only what still differs.</summary>
public static class TeamsOptions
{
    public static readonly string[] Scopes = ["OnlineMeetings.ReadWrite"];

    /// <summary>The options copied: every one Graph v1.0's onlineMeeting update takes that a meeting's organiser sets in
    /// Teams' Meeting options (checked against learn.microsoft.com, onlinemeeting-update, 3 Dec 2026). With the words the
    /// preview uses. The spoken language (1.41.1) is Teams' meeting language, used for transcription: a new meeting has
    /// none, which Teams shows as English (US).</summary>
    public static readonly IReadOnlyList<(string Key, string Words)> Copyable =
    [
        ("allowedPresenters", "who can present"),
        ("lobbyBypassSettings", "who bypasses the lobby"),
        ("allowedLobbyAdmitters", "who admits from the lobby"),
        ("allowMeetingChat", "meeting chat"),
        ("allowTeamworkReactions", "reactions"),
        ("allowAttendeeToEnableCamera", "attendees' cameras"),
        ("allowAttendeeToEnableMic", "attendees' mics"),
        ("isEntryExitAnnounced", "announce joins and leaves"),
        ("allowRecording", "recording"),
        ("allowTranscription", "transcription"),
        ("recordAutomatically", "record automatically"),
        ("meetingSpokenLanguageTag", "spoken language (for transcription)"),
        ("allowCopyingAndSharingMeetingContent", "copying and sharing content"),
        ("allowLiveShare", "Live Share"),
        ("allowBreakoutRooms", "breakout rooms"),
        ("allowPowerPointSharing", "PowerPoint Live"),
        ("allowWhiteboard", "whiteboard"),
        ("watermarkProtection", "watermark"),
    ];

    /// <summary>Options Graph reads but its update doesn't take: listed for the owner to set by hand.</summary>
    public static readonly IReadOnlyList<(string Key, string Words)> NotCopyable =
    [
        ("shareMeetingChatHistoryDefault", "chat history shared with people added later"),
        ("allowParticipantsToChangeName", "participants can rename themselves"),
    ];

    /// <summary>Asks Graph for the newer members of its evolvable enums (the lobby's invited and
    /// organizationExcludingGuests), so a read shows them rather than unknownFutureValue.</summary>
    public static readonly IReadOnlyDictionary<string, string> PreferAllEnums =
        new Dictionary<string, string> { ["Prefer"] = "include-unknown-enum-members" };

    /// <summary>Graph's name for a value it has no member for: never copied (Graph says not to send it).</summary>
    private const string Unknown = "unknownFutureValue";

    /// <summary>"Specific people" as presenters: Graph takes it only with every attendee's role in the same PATCH, which this
    /// doesn't send (it would rewrite the meeting's people), so it's left for the owner.</summary>
    private const string RoleIsPresenter = "roleIsPresenter";

    public static bool IsCopyable(string key) => Copyable.Any(c => c.Key == key);

    /// <summary>The query that finds a meeting by its join link, the link URL-encoded inside the quotes.</summary>
    public static string FindUrl(string joinUrl) =>
        "/me/onlineMeetings?$filter=" + Uri.EscapeDataString($"JoinWebUrl eq '{joinUrl.Replace("'", "''", StringComparison.Ordinal)}'");

    /// <summary>Your online meeting with this join link, or null when there's none. Reads only.</summary>
    public static JsonObject? Find(IGraph graph, string joinUrl)
    {
        var reader = graph as ReadOnlyGraph ?? new ReadOnlyGraph(graph);
        return reader.Request(FindUrl(joinUrl), scopes: Scopes, headers: PreferAllEnums).Get("value").Objects().FirstOrDefault();
    }

    /// <summary>A value in words: on/off, the text, or an object's parts ("scope organizer, dial-in bypass off").</summary>
    public static string Value(JsonNode? value) => value switch
    {
        null => "not set",
        JsonValue v when v.GetValueKind() == JsonValueKind.True => "on",
        JsonValue v when v.GetValueKind() == JsonValueKind.False => "off",
        JsonValue v when v.GetValueKind() == JsonValueKind.String => v.GetValue<string>(),
        JsonObject o => string.Join(", ", o.Where(kv => !kv.Key.StartsWith('@')).Select(kv => $"{Words(kv.Key)} {Value(kv.Value)}")),
        _ => value.ToJsonString(),
    };

    private static string Words(string key) => key switch
    {
        "scope" => "scope",
        "isDialInBypassEnabled" => "dial-in bypass",
        "isEnabledForContentSharing" => "on shared content",
        "isEnabledForVideo" => "on video",
        _ => key,
    };

    /// <summary>"record automatically: on; recording: on; ...": each copyable option the meeting has set.</summary>
    public static List<string> Listed(JsonObject meeting, IEnumerable<(string Key, string Words)> which) =>
        which.Where(c => meeting.Get(c.Key) is not null).Select(c => $"{c.Words}: {Value(meeting.Get(c.Key))}").ToList();

    /// <summary>What the old meeting has that the new one doesn't, as Graph's update takes it: only copyable options, only
    /// those that differ; "specific people" as presenters left out (see RoleIsPresenter).</summary>
    public static JsonObject Differences(JsonObject old, JsonObject now)
    {
        var patch = new JsonObject();
        foreach (var (key, _) in Copyable)
        {
            if (old.Get(key) is not { } want)
                continue;
            if (key == "allowedPresenters" && want is JsonValue p && p.GetValueKind() == JsonValueKind.String && p.GetValue<string>() == RoleIsPresenter)
                continue;
            if (HasUnknown(want))
                continue;
            if (!Same(key, want, now.Get(key)))
                patch[key] = Clean(want);
        }
        return patch;
    }

    /// <summary>What has to be set by hand: the options Graph can't change that differ (all of them when the new meeting
    /// isn't known), and "specific people" as presenters.</summary>
    public static List<string> ByHand(JsonObject old, JsonObject? now)
    {
        var lines = new List<string>();
        if (old.Str("allowedPresenters") == RoleIsPresenter && now?.Str("allowedPresenters") != RoleIsPresenter)
            lines.Add("who can present: specific people (name them in Teams)");
        foreach (var (key, words) in Copyable)
            if (old.Get(key) is { } want && HasUnknown(want) && (now is null || !Same(key, want, now.Get(key))))
                lines.Add($"{words}: a value Graph can't name ({Value(want)})");
        foreach (var (key, words) in NotCopyable)
            if (old.Get(key) is { } want && (now is null || !Same(key, want, now.Get(key))))
                lines.Add($"{words}: {Value(want)}");
        return lines;
    }

    /// <summary>After the PATCH (1.41.1): each option the new meeting, read back, still doesn't have as the old one does,
    /// "spoken language (for transcription): en-gb on the old meeting, the new one reads nothing". Every copyable option
    /// is compared, not only those sent, so a change the PATCH itself caused shows too. Empty when they match.</summary>
    public static List<string> StillDifferent(JsonObject old, JsonObject back) =>
        Differences(old, back).Select(kv =>
        {
            var words = Copyable.First(c => c.Key == kv.Key).Words;
            var reads = back.Get(kv.Key) is { } now ? Value(now) : "nothing";
            return $"{words}: {Value(kv.Value)} on the old meeting, the new one reads {reads}";
        }).ToList();

    private static bool HasUnknown(JsonNode? value) => value switch
    {
        JsonValue v when v.GetValueKind() == JsonValueKind.String => v.GetValue<string>() == Unknown,
        JsonObject o => o.Any(kv => HasUnknown(kv.Value)),
        _ => false,
    };

    /// <summary>Equal as JSON, an object's own Graph annotations (@odata.type) aside; a language tag ignoring case (Graph
    /// reads "en-gb" for what Teams shows as English (UK)).</summary>
    private static bool Same(string key, JsonNode? a, JsonNode? b) =>
        key == "meetingSpokenLanguageTag" && a is JsonValue x && b is JsonValue y
            && x.GetValueKind() == JsonValueKind.String && y.GetValueKind() == JsonValueKind.String
            ? string.Equals(x.GetValue<string>(), y.GetValue<string>(), StringComparison.OrdinalIgnoreCase)
            : JsonNode.DeepEquals(Clean(a), Clean(b));

    private static JsonNode? Clean(JsonNode? node)
    {
        if (node is not JsonObject o)
            return node?.DeepClone();
        var copy = new JsonObject();
        foreach (var (k, v) in o)
            if (!k.StartsWith('@'))
                copy[k] = Clean(v);
        return copy;
    }

    /// <summary>Why a read or a write failed, in a few words, for the by-hand line.</summary>
    public static string Why(Exception error) => error switch
    {
        GraphRequestException g when (int)g.Status == 403 => "403: OnlineMeetings.ReadWrite isn't granted, or the meeting isn't one Graph lets you change",
        GraphRequestException g when (int)g.Status == 404 => "404: Graph can't find the meeting",
        GraphRequestException g => $"{(int)g.Status}: {PyStr.Head(g.Message, 160)}",
        SignInNeededException => "a sign-in is needed for OnlineMeetings.ReadWrite (`mail-triage sign-in`)",
        _ => PyStr.Head($"{error.GetType().Name}: {error.Message}", 160),
    };
}
