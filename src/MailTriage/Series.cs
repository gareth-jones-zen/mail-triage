using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>A change to a series, worked out (1.38.0): the new pattern and first date, where the old series ends (a split),
/// or the whole series changed in place (`--whole`, only when nothing has happened yet).</summary>
internal sealed record SeriesPlan(SeriesView Old, Recurrence New, DateOnly From, TimeSpan Start, TimeSpan End, DateOnly? OldLast, bool Whole)
{
    public DateTime FirstStart => From.ToDateTime(TimeOnly.MinValue) + Start;
    public DateTime FirstEnd => From.ToDateTime(TimeOnly.MinValue) + End;

    /// <summary>The old series' recurrence once ended after OldLast (a split's second step).</summary>
    public Recurrence Ended => Old.Recurrence with { Range = Old.Recurrence.Range with { Type = "endDate", End = OldLast, Count = null } };

    /// <summary>"every 2 weeks, Friday 13:30-14:00, from Fri 15 Jan 2027, no end".</summary>
    public string NewWords => New.Words(Start, End);
}

/// <summary>`series`, `series-end` and `series-change` (1.38.0, assistant design series-changes, decided 3 Dec 2026): read a
/// recurring series, end it, or change it from a date. Graph has no "this and all following", so a change from a date is a
/// split: **a new series from that date first, then the old one ended before it**, two writes, each sent once and recorded
/// so it's never resent blind. A series you don't organise is never written. Without --yes, a preview; nothing is written.</summary>
public static class SeriesCommands
{
    /// <summary>How long a series-change record is kept after the new series' first date, if it's never settled.</summary>
    private const int KeepRecordDays = 60;

    private static string Day(DateTime t) => PyTime.Strftime(t, "%a %d %b %H:%M");
    private static string Date(DateOnly d) => PyTime.Strftime(d, "%a %d %b");
    private static string When(DateTime s, DateTime e) => $"{Day(s)}-{InviteTriage.Hm(e)}";

    private static string NotYours(SeriesView s) =>
        $"\"{s.Subject}\" is {s.Whose}, not you: a series you don't organise is never changed from here. Propose the new time to "
        + "the organiser instead (the change-a-series skill drafts the email). Nothing changed.";

    private static string Person(JsonObject a) => CalendarWrites.Who(a);

    // ---- series ---------------------------------------------------------------------------------------------------

    internal static int Show(Cli.Args args, Settings settings, IGraph graph, CliHost host)
    {
        void Out(string text) => host.Out.WriteLine(Py.Lines(text));
        void Err(string text) => host.Err.WriteLine(Py.Lines(text));
        var calendar = new Calendar(graph, WriteDoor.Refusing().Calendar);
        var owner = settings.Email?.ToLowerInvariant();
        if (args.Value("--find") is { } text)
        {
            var days = int.Parse(args.Value("--days") ?? "180", CultureInfo.InvariantCulture);
            var found = SeriesRead.Search(graph, calendar, text, days);
            if (args.Flag("--json"))
            {
                Out(PyJson.Dump(new JsonArray(found.Select(f => (JsonNode)Json(f.Series, owner, [], f.Next)).ToArray()), 2, false));
                return 0;
            }
            if (found.Count == 0)
            {
                Out($"No series you're in whose subject contains \"{text}\" has a date in the next {days} days.");
                return 0;
            }
            foreach (var (series, next) in found)
            {
                Out($"{series.Id}");
                Out($"  \"{series.Subject}\": {series.Recurrence.Words(series.StartTime, series.EndTime)}");
                Out($"  {series.Whose}; next {Day(next)}");
            }
            Out("`mail-triage series <id>` shows one in full.");
            return 0;
        }
        if (args.Positional.Count == 0)
        {
            Err("Give a series' event id (an occurrence's will do), or --find TEXT.");
            return 2;
        }
        var (s, refusal) = SeriesRead.Find(graph, calendar, args.Positional[0]);
        if (s is null)
        {
            Err(refusal!);
            return 2;
        }
        var today = DateOnly.FromDateTime(Clock.Now);
        var dates = SeriesRead.Dates(graph, calendar, s, today, today.AddDays(400)).Where(d => (d.MovedTo ?? d.Start) > Clock.Now || d.Cancelled && d.Date >= today).ToList();
        var shown = new List<SeriesDate>();
        foreach (var d in dates)
        {
            shown.Add(d);
            if (shown.Count(x => !x.Cancelled) >= 12)
                break;
        }
        if (args.Flag("--json"))
        {
            Out(PyJson.Dump(Json(s, owner, shown, shown.FirstOrDefault(d => !d.Cancelled) is { } first ? first.MovedTo ?? first.Start : null), 2, false));
            return 0;
        }
        foreach (var line in Describe(s, owner, shown))
            Out(line);
        return 0;
    }

    private static JsonObject Json(SeriesView s, string? owner, List<SeriesDate> dates, DateTime? next) => new()
    {
        ["id"] = s.Id, ["subject"] = s.Subject, ["mine"] = s.Mine, ["organiser"] = s.Organiser.Address,
        ["pattern"] = s.Recurrence.Words(s.StartTime, s.EndTime), ["recurrence"] = s.Recurrence.ToJson(),
        ["start"] = Recurrence.Hm(s.StartTime), ["end"] = Recurrence.Hm(s.EndTime),
        ["people"] = new JsonArray(s.People(owner).Select(a => (JsonNode)new JsonObject
        {
            ["address"] = InviteTriage.Address(a), ["name"] = a.Get("emailAddress").Str("name"), ["type"] = a.Str("type"),
        }).ToArray()),
        ["rooms"] = J.Array(s.Rooms.Select(InviteTriage.Address)), ["online"] = s.Online,
        ["join_url"] = s.JoinUrl, ["chat_id"] = SeriesRead.ChatId(s.JoinUrl), ["has_history"] = s.HasHistory(Clock.Now),
        ["next"] = next is { } n ? PyTime.Strftime(n, "%Y-%m-%dT%H:%M:%S") : null,
        ["dates"] = new JsonArray(dates.Select(d => (JsonNode)new JsonObject
        {
            ["date"] = PyTime.Iso(d.Date), ["start"] = PyTime.Strftime(d.Start, "%Y-%m-%dT%H:%M:%S"), ["state"] = d.State, ["id"] = d.Id,
            ["moved_to"] = d.MovedTo is { } m ? PyTime.Strftime(m, "%Y-%m-%dT%H:%M:%S") : null,
        }).ToArray()),
    };

    private static List<string> Describe(SeriesView s, string? owner, List<SeriesDate> dates)
    {
        var lines = new List<string> { $"\"{s.Subject}\" ({s.Whose})", $"  id        {s.Id}", $"  Pattern   {s.Recurrence.Words(s.StartTime, s.EndTime)}" };
        var people = s.People(owner);
        lines.Add($"  People    {(people.Count == 0 ? "none" : string.Join(", ", people.Select(a => Person(a) + (a.Str("type") == "optional" ? " (optional)" : ""))))}");
        lines.Add($"  Room      {(s.Rooms.Count == 0 ? "none" : string.Join(", ", s.Rooms.Select(Person)))}");
        lines.Add($"  Teams     {(s.Online ? s.JoinUrl is null ? "yes" : "yes (a join link)" : "no")}");
        lines.Add(s.HasHistory(Clock.Now)
            ? $"  Began     {Recurrence.Date(s.Recurrence.Range.Start)}: a change from a date is a split (a new series, then this one ended)"
            : $"  Begins    {Recurrence.Date(s.Recurrence.Range.Start)}: nothing has happened yet, so `series-change --whole` can change all of it");
        if (!s.Recurrence.Pattern.Expandable)
            lines.Add("  (A cancelled date can't be told for this kind of pattern: only what Graph lists is shown.)");
        var first = true;
        foreach (var d in dates)
        {
            var text = d.State switch
            {
                "cancelled" => $"{Date(d.Date)}  CANCELLED",
                "moved" => $"{Date(d.Date)}  moved to {When(d.MovedTo!.Value, d.MovedToEnd!.Value)}",
                "changed" => $"{When(d.Start, d.End)}  (changed: an exception)",
                _ => When(d.Start, d.End),
            };
            lines.Add(first ? $"  Next      {text}" : $"            {text}");
            first = false;
        }
        if (dates.Count == 0)
            lines.Add("  Next      nothing ahead: the series has ended");
        return lines;
    }

    /// <summary>The series' last occurrence on or before `date` that's still in the calendar (a cancelled one is passed over,
    /// so an end never lands on it); the pattern's last date when every one is cancelled.</summary>
    private static DateOnly? LastHeld(IGraph graph, Calendar calendar, SeriesView s, Recurrence unended, DateOnly date)
    {
        if (unended.LastOnOrBefore(date) is not { } last)
            return null;
        if (!s.Recurrence.On(last))
            return last;   // past the series' present end: moving the end out brings it back as planned
        var from = last.AddDays(-400) > s.Recurrence.Range.Start ? last.AddDays(-400) : s.Recurrence.Range.Start;
        return SeriesRead.Dates(graph, calendar, s, from, last.AddDays(1)).LastOrDefault(d => !d.Cancelled)?.Date ?? last;
    }

    // ---- series-end -----------------------------------------------------------------------------------------------

    /// <summary>The record of a series-end whose answer was lost: landed when the range now ends as intended.</summary>
    private static bool Ended(JsonObject? e, JsonObject entry) =>
        e is not null && Recurrence.Read(e.Get("recurrence")) is { } r && r.Range.Type == entry.Str("range_type")
        && (r.Range.End is { } end ? PyTime.Iso(end) : null) == entry.Str("range_end");

    internal static int End(Cli.Args args, Settings settings, IGraph graph, WriteDoor door, Action<string> log, CliHost host)
    {
        void Out(string text) => host.Out.WriteLine(Py.Lines(text));
        void Err(string text) => host.Err.WriteLine(Py.Lines(text));
        var calendar = new Calendar(graph, door.Calendar);
        var (s, refusal) = SeriesRead.Find(graph, calendar, args.Positional[0]);
        if (s is null)
        {
            Err(refusal!);
            return 2;
        }
        if (!s.Mine)
        {
            Err(NotYours(s));
            return 2;
        }
        var now = Clock.Now;
        var today = DateOnly.FromDateTime(now);
        var old = s.Recurrence;
        RecurrenceRange range;
        string change;
        if (args.Flag("--no-end"))
        {
            if (old.Range.Type == "noEnd")
            {
                Out($"\"{s.Subject}\" has no end already. Nothing to do.");
                return 0;
            }
            range = old.Range with { Type = "noEnd", End = null, Count = null };
            change = "no end";
        }
        else
        {
            if (!DateOnly.TryParseExact(args.Value("--after") ?? "", "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var after))
            {
                Err("--after DATE (YYYY-MM-DD): the series ends on its last occurrence on or before that date. Or --no-end.");
                return 2;
            }
            var unended = old with { Range = old.Range with { Type = "noEnd", End = null, Count = null } };
            DateOnly? last = old.Pattern.Expandable ? LastHeld(graph, calendar, s, unended, after)
                : SeriesRead.Instances(graph, calendar, s.Id, old.Range.Start.ToDateTime(TimeOnly.MinValue), after.AddDays(1).ToDateTime(TimeOnly.MinValue))
                    .Select(x => (DateOnly?)DateOnly.FromDateTime(x.Original)).Max();
            if (last is not { } lastDate)
            {
                Err($"\"{s.Subject}\" has no occurrence on or before {Recurrence.Date(after)}: ending it there would leave nothing. "
                    + "To cancel the whole series: `mail-triage cancel <id> --series`. Nothing changed.");
                return 2;
            }
            // Ending must never take away an occurrence that has already happened.
            var nextAfter = old.Pattern.Expandable ? unended.FirstOnOrAfter(lastDate.AddDays(1)) : null;
            if (nextAfter is { } gone && s.At(gone).Start <= now)
            {
                Err($"Ending \"{s.Subject}\" after {Recurrence.Date(lastDate)} would take {Recurrence.Date(gone)}, which has already happened, "
                    + "out of everyone's calendars. Give a date from today on. Nothing changed.");
                return 2;
            }
            if (old.Range.Type == "endDate" && old.Range.End == lastDate)
            {
                Out($"\"{s.Subject}\" already ends on {Recurrence.Date(lastDate)}. Nothing to do.");
                return 0;
            }
            range = old.Range with { Type = "endDate", End = lastDate, Count = null };
            change = $"last occurrence {Recurrence.Date(lastDate)}";
        }
        var recurrence = old with { Range = range };
        // The dates a later end brings back: after the old range's last, up to the new end.
        static IEnumerable<DateOnly> unendedDates(Recurrence was, DateOnly to)
        {
            var oldLast = was.Dates(to).LastOrDefault();
            return (was with { Range = was.Range with { Type = "noEnd", End = null, Count = null } }).Dates(to).Where(d => d > oldLast);
        }
        var undo = old.Range.Type switch
        {
            "endDate" when old.Range.End is { } was => $"mail-triage series-end {s.Id} --after {PyTime.Iso(was)}",
            "noEnd" => $"mail-triage series-end {s.Id} --no-end",
            _ => null,
        };
        var owner = settings.Email?.ToLowerInvariant();
        var people = s.People(owner);
        var key = UnconfirmedWrites.Key("series-end", s.Id);
        var entry = new JsonObject
        {
            ["kind"] = "series-end", ["command"] = "series-end", ["verb"] = "series end", ["event"] = s.Id, ["subject"] = s.Subject,
            ["change"] = change, ["range_type"] = range.Type, ["range_end"] = range.End is { } re ? PyTime.Iso(re) : null,
            ["until"] = PyTime.Strftime(now.AddDays(KeepRecordDays), "%Y-%m-%dT%H:%M:%S"),
        };
        JsonObject? reread = null;
        var earlier = UnconfirmedWrites.Check(settings, key, () => reread = SeriesRead.Find(graph, calendar, s.Id).Series?.Master, Ended, log);
        if (earlier.Seen == UnconfirmedWrites.Seen.Went && Ended(reread, entry))
        {
            Out(earlier.Text);
            Out("Nothing to do: it already ends that way.");
            return 0;
        }
        var pending = earlier.Seen == UnconfirmedWrites.Seen.Pending;
        var again = args.Flag("--again");
        if (!args.Flag("--yes"))
        {
            if (pending)
                Out(earlier.Text);
            Out($"Would change \"{s.Subject}\" ({s.Whose}{(people.Count > 0 ? $"; {people.Count} {(people.Count == 1 ? "person" : "people")}" : "")})");
            Out($"  Now       {old.Words(s.StartTime, s.EndTime)}");
            Out($"  Becomes   {recurrence.Words(s.StartTime, s.EndTime)}");
            if (range.Type == "endDate" && old.Pattern.Expandable && !old.On(range.End!.Value))
                Out($"  Back      {string.Join(", ", unendedDates(old, range.End!.Value).Take(6).Select(Date))}: the dates after the old end, as the pattern has it");
            else if (range.Type == "endDate" && old.Pattern.Expandable)
            {
                var dates = SeriesRead.Dates(graph, calendar, s, range.End!.Value.AddDays(1), range.End!.Value.AddDays(400));
                var goes = dates.FirstOrDefault();
                Out(goes is null ? "  Goes      nothing: there's no occurrence after it anyway"
                    : $"  Goes      {Date(goes.Date)} onwards ({dates.Count(d => !d.Cancelled)} in the next year)"
                      + (dates.Any(d => d.State is "moved" or "changed" or "cancelled") ? "; with them, these exceptions: "
                         + string.Join(", ", dates.Where(d => d.State is "moved" or "changed" or "cancelled").Take(6).Select(d => $"{Date(d.Date)} {d.State}")) : ""));
            }
            else if (range.Type == "noEnd")
                Out("  Comes back every date after the old end, as the pattern has it: an exception the old end took (a moved or cancelled date) doesn't come back.");
            Out(people.Count == 0 ? "  Told      no one: no one else is invited"
                : $"  Told      {(people.Count == 1 ? "this person gets" : $"each of these {people.Count} people gets")} an update: "
                  + string.Join(", ", people.Select(Person)));
            Out("Nothing changed." + (!pending ? " Run again with --yes to do it."
                : again ? " Run again with --again --yes to do it." : " --yes would skip it, as the earlier change may have landed; once you've checked Outlook, --again --yes does it."));
            return 0;
        }
        if (pending && !again)
        {
            log($"unconfirmed: skipped {UnconfirmedWrites.Describe(earlier.Entry!)}: an earlier one may not have landed");
            Err(earlier.Text + " Not sent again: once you've checked, `--again --yes` does it.");
            return 1;
        }
        try
        {
            door.Calendar.PatchSeries(s.Id, new JsonObject { ["recurrence"] = recurrence.ToJson() });
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status is >= 400 and < 500)
        {
            Err($"Microsoft refused the change ({(int)error.Status}): nothing changed. {PyStr.Head(error.Message, 200)}");
            return 1;
        }
        catch (Exception error) when (error is not WriteRefusedException and not InvalidOperationException)
        {
            log($"series-end failed, may have reached Microsoft: {s.Subject}: {error.GetType().Name}: {error.Message}");
            UnconfirmedWrites.Record(settings, key, entry, $"{error.GetType().Name}: {error.Message}", log);
            Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, s.FirstStart, owner ?? "",
                $"MAY HAVE GONE: end ({change}); the answer was lost, not resent", "series-end", s.Id, null, unconfirmed: true);
            Err("The change may or may not have gone through (the call failed after it was sent). Check the series in Outlook before "
                + "doing anything else: it isn't retried. It's recorded: the next `series-end` of it checks whether it landed.");
            return 1;
        }
        if (door.Mode != WriteMode.Live)
        {
            Out($"Journalled, not sent: \"{s.Subject}\" {change}.");
            return 0;
        }
        if (pending)
            UnconfirmedWrites.Clear(settings, key, "sent again with --again, and confirmed", log);
        var back = SeriesRead.Find(graph, calendar, s.Id).Series;
        var now2 = back?.Recurrence.Words(back.StartTime, back.EndTime);
        Out($"Changed: \"{s.Subject}\" {change}." + (people.Count > 0 ? $" {people.Count} {(people.Count == 1 ? "person gets" : "people get")} an update." : ""));
        if (now2 is not null)
            Out($"  now   {now2}");
        var did = $"series {change}" + (people.Count > 0 ? $"; {people.Count} told" : "; no one else invited");
        Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, s.FirstStart, owner ?? "", did, "series-end", s.Id, undo);
        log($"series ended  {s.Subject}: {change}");
        return 0;
    }

    // ---- series-change ------------------------------------------------------------------------------------------

    /// <summary>The change asked for, worked out against the series as it is now: the plan, or why not (exit 2).</summary>
    internal static (SeriesPlan? Plan, string? Refusal) Plan(SeriesView s, Cli.Args args, IGraph graph, Calendar calendar, DateTime now, JsonObject? record)
    {
        var old = s.Recurrence;
        if (!old.Pattern.Weekly)
            return (null, $"\"{s.Subject}\" repeats {old.PatternWords()}: only a weekly series is changed here. Change it in Outlook.");
        if (old.Pattern.Days.Count == 0)
            return (null, $"\"{s.Subject}\" has a weekly pattern with no days: change it in Outlook.");
        var days = old.Pattern.Days.ToList();
        if (args.Value("--day") is { } dayText)
        {
            days = [];
            foreach (var part in dayText.Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                if (Recurrence.ParseDay(part) is not { } d)
                    return (null, $"--day {dayText}: name a weekday (Fri, Friday), or several with commas.");
                if (!days.Contains(d))
                    days.Add(d);
            }
        }
        TimeSpan start = s.StartTime, length = s.Length;
        try
        {
            if (args.Value("--start") is { } st)
                start = PyTime.TimeFromIso(st);
            if (args.Value("--end") is { } en)
                length = PyTime.TimeFromIso(en) - start;
            else if (args.Value("--minutes") is { } mins)
                length = TimeSpan.FromMinutes(int.Parse(mins, CultureInfo.InvariantCulture));
        }
        catch (Exception error) when (error is FormatException or OverflowException or ArgumentException)
        {
            return (null, "--start and --end are HH:MM; --minutes a whole number.");
        }
        if (length <= TimeSpan.Zero || start + length > TimeSpan.FromDays(1))
            return (null, "The new end must be after the new start, on the same day.");
        var interval = old.Pattern.Interval;
        if (args.Flag("--weekly"))
            interval = 1;
        else if (args.Flag("--fortnightly"))
            interval = 2;
        else if (args.Value("--every") is { } every)
        {
            if (!int.TryParse(every, CultureInfo.InvariantCulture, out interval) || interval is < 1 or > 52)
                return (null, $"--every {every}: a number of weeks from 1 to 52.");
        }
        var zone = old.Range.TimeZone is { Length: > 0 } z ? z : calendar.Timezone;
        var pattern = old.Pattern with { Interval = interval, Days = days, FirstDayOfWeek = old.Pattern.FirstDayOfWeek };
        var today = DateOnly.FromDateTime(now);
        var whole = args.Flag("--whole");
        var history = s.HasHistory(now);
        if (whole && history)
            return (null, $"\"{s.Subject}\" began {Recurrence.Date(old.Range.Start)}: changing all of it would rewrite the occurrences that have "
                          + "happened, in everyone's calendar. Give --from (a split) instead. Nothing changed.");

        // From: given (or kept from an unfinished change), or the first date of the new pattern on or after the next occurrence.
        DateOnly from;
        var fromText = args.Value("--from") ?? record.Str("from");
        if (fromText is not null)
        {
            if (!DateOnly.TryParseExact(fromText, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out from))
                return (null, $"--from {fromText}: a date as YYYY-MM-DD.");
        }
        else
        {
            DateOnly anchor;
            if (whole || !history)
                anchor = old.Range.Start;
            else if (SeriesRead.Next(graph, calendar, s, now) is { } next)
                anchor = next.Date;
            else
                return (null, $"\"{s.Subject}\" has no occurrence ahead: there's nothing to change.");
            from = Enumerable.Range(0, 7).Select(anchor.AddDays).First(d => days.Contains(d.DayOfWeek));
        }
        if (!days.Contains(from.DayOfWeek))
            return (null, $"--from {PyTime.Iso(from)} is a {from.DayOfWeek}, not on the new pattern ({string.Join(", ", days)}). Nothing changed.");
        if (from.ToDateTime(TimeOnly.MinValue) + start <= now)
            return (null, $"--from {PyTime.Iso(from)} at {Recurrence.Hm(start)} is in the past. Nothing changed.");

        // The new range: --until or --count; else the old end, if it had one.
        RecurrenceRange range;
        if (args.Value("--until") is { } untilText)
        {
            if (!DateOnly.TryParseExact(untilText, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var until) || until < from)
                return (null, $"--until {untilText}: a date as YYYY-MM-DD, on or after the first date.");
            range = new RecurrenceRange("endDate", from, until, null, zone);
        }
        else if (args.Value("--count") is { } countText)
        {
            if (!int.TryParse(countText, CultureInfo.InvariantCulture, out var count) || count is < 1 or > 999)
                return (null, $"--count {countText}: a number of occurrences from 1 to 999.");
            range = new RecurrenceRange("numbered", from, null, count, zone);
        }
        else if (old.Range.Type == "endDate" && old.Range.End is { } oldEnd)
        {
            if (oldEnd < from)
                return (null, $"\"{s.Subject}\" already ends {Recurrence.Date(oldEnd)}, before {Recurrence.Date(from)}: there's nothing of it to change "
                              + "from then (a change already made?). For a new series, `send-invite --repeat`; to end it later, `series-end`. Nothing changed.");
            range = new RecurrenceRange("endDate", from, oldEnd, null, zone);
        }
        else if (old.Range.Type == "numbered" && whole && old.Range.Count is { } count0)
            range = new RecurrenceRange("numbered", from, null, count0, zone);   // all of it: the same number of times
        else if (old.Range.Type == "numbered")
            return (null, $"\"{s.Subject}\" runs for {old.Range.Count} occurrences: give --until or --count for the new series. Nothing changed.");
        else
            range = RecurrenceRange.NoEnd(from, zone);
        var recurrence = new Recurrence(pattern, range);
        if (recurrence.FirstOnOrAfter(from) != from)
            return (null, $"--from {PyTime.Iso(from)} isn't a date of the new pattern. Nothing changed.");

        if (whole || !history && from <= old.Range.Start)
        {
            if (!whole)
                return (null, $"Nothing of \"{s.Subject}\" has happened yet (it begins {Recurrence.Date(old.Range.Start)}), so there's nothing to "
                              + "keep: add --whole to change all of it in place (one update, the same Teams meeting). Nothing changed.");
            var same = pattern.Days.Order().SequenceEqual(old.Pattern.Days.Order()) && pattern.Interval == old.Pattern.Interval
                       && start == s.StartTime && length == s.Length && from == old.Range.Start && range.Type == old.Range.Type
                       && range.End == old.Range.End && range.Count == old.Range.Count;
            return same ? (null, "That's the series as it is: nothing would change.")
                : (new SeriesPlan(s, recurrence, from, start, start + length, null, true), null);
        }

        // A split: the old series keeps its occurrences up to --end-old-after (default: the day before --from).
        var cut = from.AddDays(-1);
        if ((args.Value("--end-old-after") ?? record.Str("end_old_after")) is { } cutText)
        {
            if (!DateOnly.TryParseExact(cutText, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out cut) || cut >= from)
                return (null, $"--end-old-after {cutText}: a date as YYYY-MM-DD, before --from.");
        }
        var unended = old with { Range = old.Range with { Type = "noEnd", End = null, Count = null } };
        if (old.Range.Type == "endDate" && old.Range.End is { } end && end <= cut)
            return (null, $"\"{s.Subject}\" already ends {Recurrence.Date(end)}: nothing of it is left after {Recurrence.Date(cut)} to change. "
                          + "For a new series, `send-invite --repeat`. Nothing changed.");
        if (LastHeld(graph, calendar, s, unended, cut) is not { } last)
            return (null, $"\"{s.Subject}\" has no occurrence on or before {Recurrence.Date(cut)} to keep. Nothing changed.");
        if (unended.FirstOnOrAfter(last.AddDays(1)) is { } firstGone && s.At(firstGone).Start <= now)
            return (null, $"Ending the old series after {Recurrence.Date(last)} would take {Recurrence.Date(firstGone)}, which has already "
                          + "happened, out of everyone's calendars. Give a later --end-old-after (or --from). Nothing changed.");
        var unchanged = pattern.Days.Order().SequenceEqual(old.Pattern.Days.Order()) && pattern.Interval == old.Pattern.Interval
                        && start == s.StartTime && length == s.Length && unended.On(from) && range.Type == old.Range.Type
                        && range.End == old.Range.End && args.Value("--end-old-after") is null;
        if (unchanged)
            return (null, "That's the series as it is from then: nothing would change.");
        return (new SeriesPlan(s, recurrence, from, start, start + length, last, false), null);
    }

    /// <summary>The key a change is known by (its record, and the transactionId of its new series): the old series, and
    /// everything the new one will be.</summary>
    internal static string Key(SeriesPlan p, string note, string rooms) =>
        Convert.ToHexStringLower(SHA256.HashData(Encoding.UTF8.GetBytes(
            $"{p.Old.Id}|{PyTime.Iso(p.From)}|{(p.OldLast is { } l ? PyTime.Iso(l) : "-")}|{p.Whole}|{PyJson.Dump(p.New.ToJson(), null, false)}|"
            + $"{Recurrence.Hm(p.Start)}|{Recurrence.Hm(p.End)}|{note}|{rooms}")));

    /// <summary>A transactionId from the key: the same change always gets the same one, so Exchange can tell a repeat.</summary>
    internal static string TransactionId(string key) => new Guid(Convert.FromHexString(key[..32])).ToString();

    /// <summary>The new series' event: the old one's subject, people, rooms (from [hold] rooms, or as --room/--no-room say),
    /// location, categories, reminder, show-as, sensitivity, responses requested and body (without its Teams block, with
    /// the note on top); a new Teams meeting if the old one was one; the new times and recurrence; the transactionId.
    /// Null, with why, when the body's Teams block can't be taken out.</summary>
    internal static (JsonObject? Body, string? Refusal) NewEvent(SeriesPlan p, string? owner, List<HoldRoom> rooms, bool roomsChanged, string note,
        string? wholeBody, string timezone, string transactionId)
    {
        var old = p.Old.Master;
        JsonObject When(DateTime t) => new() { ["dateTime"] = PyTime.Strftime(t, "%Y-%m-%dT%H:%M:00"), ["timeZone"] = timezone };
        JsonObject body;
        if (wholeBody is not null)
            body = new JsonObject { ["contentType"] = "html", ["content"] = InviteText.Html(wholeBody) };
        else
        {
            var type = old.Get("body").Str("contentType") ?? "html";
            var html = string.Equals(type, "html", StringComparison.OrdinalIgnoreCase);
            var cleaned = TeamsBlock.Remove(old.Get("body").Str("content") ?? "", html);
            if (cleaned is null)
                return (null, $"The description of \"{p.Old.Subject}\" has a Teams join link that isn't in a block this tool recognises, so it "
                              + "can't be left behind safely. Give the whole new description with --body-file FILE (plain text). Nothing changed.");
            body = new JsonObject { ["contentType"] = html ? "html" : "text", ["content"] = cleaned };
        }
        if (note.Length > 0)
            body = Calendar.WithNote(body.Str("contentType") ?? "html", body.Str("content") ?? "", note);
        var attendees = new JsonArray();
        foreach (var a in p.Old.People(owner))
        {
            var address = new JsonObject { ["address"] = InviteTriage.Address(a) };
            if (a.Get("emailAddress").Str("name") is { Length: > 0 } name)
                address["name"] = name;
            attendees.Add((JsonNode)new JsonObject { ["emailAddress"] = address, ["type"] = a.Str("type") == "optional" ? "optional" : "required" });
        }
        foreach (var room in rooms)
            attendees.Add((JsonNode)new JsonObject { ["emailAddress"] = new JsonObject { ["address"] = room.Address, ["name"] = room.Name }, ["type"] = "resource" });
        var e = new JsonObject
        {
            ["subject"] = p.Old.Subject,
            ["start"] = When(p.FirstStart),
            ["end"] = When(p.FirstEnd),
            ["recurrence"] = p.New.ToJson(),
            ["body"] = body,
            ["attendees"] = attendees,
            ["showAs"] = old.Str("showAs") ?? "busy",
            ["sensitivity"] = old.Str("sensitivity") ?? "normal",
            ["responseRequested"] = old.Get("responseRequested") is JsonValue rr && rr.TryGetValue<bool>(out var requested) ? requested : true,
            ["transactionId"] = transactionId,
        };
        if (old.Get("categories").Strings() is { Count: > 0 } categories)
            e["categories"] = J.Array(categories);
        if (old.Get("isReminderOn") is JsonValue on && on.TryGetValue<bool>(out var reminder))
        {
            e["isReminderOn"] = reminder;
            if (reminder && old.Get("reminderMinutesBeforeStart") is JsonValue m && m.TryGetValue<int>(out var minutes))
                e["reminderMinutesBeforeStart"] = minutes;
        }
        if (old.Get("allowNewTimeProposals") is JsonValue allow && allow.TryGetValue<bool>(out var proposals))
            e["allowNewTimeProposals"] = proposals;
        if (rooms.Count > 0)
            e["location"] = new JsonObject { ["displayName"] = rooms[0].Name, ["locationEmailAddress"] = rooms[0].Address, ["locationType"] = "conferenceRoom" };
        else if (!roomsChanged && old.Get("location").Str("displayName") is { Length: > 0 } place && p.Old.Rooms.Count == 0)
            e["location"] = new JsonObject { ["displayName"] = place };
        if (p.Old.Online)
        {
            e["isOnlineMeeting"] = true;
            e["onlineMeetingProvider"] = old.Str("onlineMeetingProvider") is { Length: > 0 } provider && provider != "unknown" ? provider : "teamsForBusiness";
        }
        else
            e["isOnlineMeeting"] = false;
        return (e, null);
    }

    /// <summary>The new series made by an earlier step whose answer was lost: an occurrence of yours at its first date and
    /// time, with its subject, in another series; its master's transactionId is checked when it has one.</summary>
    internal static string? FindNew(IGraph graph, Calendar calendar, string subject, DateTime start, DateTime end, string oldId, string transactionId)
    {
        var zone = calendar.Zone();
        foreach (var e in calendar.Between(PyTime.At(zone, start), PyTime.At(zone, end)))
        {
            if (!e.Truthy("isOrganizer") || e.Truthy("isCancelled") || e.StrOr("subject").Trim() != subject.Trim() || InviteTriage.Times(e) != (start, end)
                || e.Str("seriesMasterId") is not { Length: > 0 } master || master == oldId)
                continue;
            var reader = graph as ReadOnlyGraph ?? new ReadOnlyGraph(graph);
            try
            {
                var tx = reader.Request($"/me/events/{master}?$select=id,transactionId", scopes: Calendar.Scopes).Str("transactionId");
                if (tx is null || tx == transactionId)
                    return master;
            }
            catch (M365Graph.GraphRequestException)
            {
                return master;
            }
        }
        return null;
    }

    internal static int Change(Cli.Args args, Settings settings, IGraph graph, WriteDoor door, Action<string> log, CliHost host)
    {
        void Out(string text) => host.Out.WriteLine(Py.Lines(text));
        void Err(string text) => host.Err.WriteLine(Py.Lines(text));
        var calendar = new Calendar(graph, door.Calendar);
        var (s, refusal) = SeriesRead.Find(graph, calendar, args.Positional[0]);
        if (s is null)
        {
            Err(refusal!);
            return 2;
        }
        if (!s.Mine)
        {
            Err(NotYours(s));
            return 2;
        }
        var now = Clock.Now;
        var owner = settings.Email?.ToLowerInvariant();
        var key = UnconfirmedWrites.Key("series-change", s.Id);
        var record = UnconfirmedWrites.Load(settings)[key] as JsonObject;

        // An unfinished change whose step 2 went after all (its answer lost, or the run stopped): the old series ends as planned.
        if (record.Str("step1") == "done" && record.Str("end_old_after") is { } endOld && s.Recurrence.Range is { Type: "endDate" } ended
            && ended.End is { } endDate && PyTime.Iso(endDate) == endOld)
        {
            if (record.Str("options") == "unconfirmed" && record.Str("new_id") is { } madeId)
                return FinishOptions(settings, graph, calendar, door, s, madeId, record!, key, CopyMode(settings, args, s, false), args.Flag("--yes"),
                    host.Sleep, log, Out);
            UnconfirmedWrites.Clear(settings, key, "both steps went (the old series ends as planned)", log);
            Out($"An earlier run's change went: \"{s.Subject}\" now ends {Recurrence.Date(endDate)}, and the new series is {record.Str("new_id")}. Nothing to do.");
            return 0;
        }

        (SeriesPlan? plan, refusal) = Plan(s, args, graph, calendar, now, record);
        if (plan is null)
        {
            // An unfinished change whose first step has been made: the old series may already have moved on (its end); say so.
            if (record is not null)
                Err($"An earlier change of this series is unfinished: {UnconfirmedWrites.Describe(record)}. Run the same command again to finish it.");
            Err(refusal!);
            return 2;
        }

        // Rooms: --no-room, --room, or the series' own (only from [hold] rooms).
        var rooms = new List<HoldRoom>();
        var roomsChanged = args.Flag("--no-room") || args.Value("--room") is not null;
        if (args.Value("--room") is { } wanted)
        {
            if (Holds.FindRoom(settings.HoldRooms, wanted) is not { } room)
            {
                Err(Holds.NotARoom(settings.HoldRooms, wanted, "a series").Replace("Nothing written.", "Nothing changed."));
                return 2;
            }
            rooms.Add(room);
        }
        else if (!args.Flag("--no-room"))
        {
            foreach (var r in s.Rooms)
            {
                var address = InviteTriage.Address(r);
                if (settings.HoldRooms.FirstOrDefault(h => string.Equals(h.Address, address, StringComparison.OrdinalIgnoreCase)) is not { } listed)
                {
                    Err($"\"{s.Subject}\" books {Person(r)}, which isn't in [hold] rooms: only a listed room is booked from here. Add it there, "
                        + "or give --room ROOM or --no-room. Nothing changed.");
                    return 2;
                }
                rooms.Add(listed);
            }
        }
        string note;
        string? wholeBody;
        try
        {
            note = (args.Value("--note") ?? (args.Value("--note-file") is { } nf ? PyStr.ReadText(nf) : "")).Trim();
            wholeBody = args.Value("--body-file") is { } bf ? PyStr.ReadText(bf) : null;
        }
        catch (Exception error) when (error is IOException or UnauthorizedAccessException)
        {
            Err($"Can't read the file: {error.Message}");
            return 2;
        }
        var people = s.People(owner);

        // Anyone who's left: an internal address the directory can't find stops the change.
        var domain = owner?.Split('@') is [_, var d] ? d : null;
        var reader = graph as ReadOnlyGraph ?? new ReadOnlyGraph(graph);
        var unchecked_ = new List<string>();
        foreach (var a in people)
        {
            var address = InviteTriage.Address(a);
            if (domain is null || !address.EndsWith("@" + domain, StringComparison.OrdinalIgnoreCase))
                continue;
            try
            {
                var user = reader.Request($"/users/{Uri.EscapeDataString(address)}?$select=displayName,accountEnabled", scopes: Calendar.Scopes);
                if (user.Get("accountEnabled") is JsonValue en && en.TryGetValue<bool>(out var enabled) && !enabled)
                {
                    Err($"{Person(a)} is on \"{s.Subject}\" but their account is disabled (they may have left). Take them off in Outlook first, "
                        + "or ask. Nothing changed.");
                    return 2;
                }
            }
            catch (M365Graph.GraphRequestException error) when ((int)error.Status == 404)
            {
                Err($"{Person(a)} is on \"{s.Subject}\" but the directory can't find them (they may have left). Take them off in Outlook first, "
                    + "or ask. Nothing changed.");
                return 2;
            }
            catch (M365Graph.GraphRequestException)
            {
                unchecked_.Add(address);
            }
        }

        var roomKey = args.Flag("--no-room") ? "no-room" : string.Join(",", rooms.Select(r => r.Address.ToLowerInvariant()));
        var planKey = Key(plan, note, roomKey);
        var tx = record.Str("transaction") ?? TransactionId(planKey);
        if (record is not null && record.Str("plan") != planKey)
        {
            Err($"An earlier change of this series is unfinished ({UnconfirmedWrites.Describe(record)}), and this one is different. Run the same "
                + "command as before to finish it (or check Outlook and ask). Nothing changed.");
            return 2;
        }
        var (newEvent, bodyRefusal) = NewEvent(plan, owner, rooms, roomsChanged, note, wholeBody, calendar.Timezone, tx);
        if (newEvent is null)
        {
            Err(bodyRefusal!);
            return 2;
        }

        // Where an earlier run got to. --whole: one write, checked as `move` checks a lost move.
        var wholeKey = UnconfirmedWrites.Key("series-whole", s.Id);
        var wholePending = false;
        string? earlierText = null;
        if (plan.Whole)
        {
            var look = UnconfirmedWrites.Check(settings, wholeKey, () => SeriesRead.Find(graph, calendar, s.Id).Series?.Master, (e, entry) =>
                e is not null && Recurrence.Read(e.Get("recurrence")) is { } r && InviteTriage.Times(e) is var (st, en)
                && r.Words(st.TimeOfDay, en.TimeOfDay) == entry.Str("words"), log);
            if (look.Seen == UnconfirmedWrites.Seen.Went)
            {
                Out(look.Text);
                Out("Nothing to do.");
                return 0;
            }
            wholePending = look.Seen == UnconfirmedWrites.Seen.Pending;
            if (wholePending)
                earlierText = look.Text;
        }
        var step1 = record.Str("step1");
        var newId = record.Str("new_id");
        var again = args.Flag("--again");
        var step1Lost = step1 is "sending" or "unconfirmed";
        if (step1Lost)
        {
            newId = FindNew(graph, calendar, s.Subject, plan.FirstStart, plan.FirstEnd, s.Id, tx);
            if (newId is not null)
            {
                record!["step1"] = "done";
                record["new_id"] = newId;
                UnconfirmedWrites.Put(settings, key, record);
                step1Lost = false;
                earlierText = $"An earlier run's new series (step 1) went: it's in your calendar ({newId}). Only step 2 is left.";
            }
            else
                earlierText = "An earlier run's new series (step 1) MAY HAVE GONE: its answer was lost and it can't be found. Check Outlook. "
                              + (again ? "--again sends it once more, with the same transactionId." : "Once you've checked, --again --yes sends it once more, with the same transactionId.");
        }
        var step1Done = record.Str("step1") == "done" && newId is not null;
        var step2 = record.Str("step2");
        if (step1Done && step2 == "unconfirmed" && !plan.Whole)
        {
            earlierText = "An earlier run's step 2 (ending the old series) MAY HAVE GONE: its answer was lost, and the old series doesn't show the new end. "
                          + "Check Outlook." + (again ? "" : " Once you've checked, --again --yes sends it once more.");
        }

        var copyMode = CopyMode(settings, args, s, plan.Whole);
        // 1.45.0: what the outbound guard reads of the new series' invitation (a split's step 1): its subject, its description
        // with the note at the top, everyone invited. A change of the whole series, or step 2, sends no text of its own.
        var outbound = plan.Whole || step1Done ? null : new BackgroundTools.Outbound.OutboundMessage
        {
            Tool = Gate.Tool, Channel = "invite", Destination = s.Subject, Recipients = people.Select(InviteTriage.Address).ToList(),
            Subject = newEvent.Str("subject") ?? s.Subject, Body = newEvent.Get("body").Str("content") ?? "",
            BodyFormat = string.Equals(newEvent.Get("body").Str("contentType"), "text", StringComparison.OrdinalIgnoreCase)
                ? BackgroundTools.Outbound.TextFormat.Text : BackgroundTools.Outbound.TextFormat.Html,
        };
        if (!args.Flag("--yes"))
        {
            if (earlierText is not null)
                Out(earlierText);
            var optionLines = OptionsPreview(graph, s, copyMode, step1Done && record.Str("options") == "done");
            foreach (var line in Preview(settings, graph, calendar, plan, people, rooms, note, args, step1Done, unchecked_, optionLines))
                Out(line);
            foreach (var line in door.Gate?.Preview(outbound) ?? [])
                Out(line);
            Out((step1Lost || wholePending) && !again ? "Nothing changed. --yes would skip it, as step 1 may have gone; once you've checked Outlook, --again --yes sends it."
                : step2 == "unconfirmed" && !again ? "Nothing changed. Once you've checked Outlook, --again --yes ends the old series."
                : plan.Whole ? "Nothing changed. Run again with --yes to change it."
                : step1Done ? "Nothing changed. Run again with --yes to end the old series (step 2)."
                : "Nothing changed. Run again with --yes to make both writes.");
            return 0;
        }
        if ((step1Lost || step2 == "unconfirmed" || wholePending) && !again)
        {
            log($"unconfirmed: skipped series-change of \"{s.Subject}\": an earlier step may have gone");
            Err(earlierText + " Not sent again: once you've checked, `--again --yes` sends it.");
            return 1;
        }
        var live = door.Mode == WriteMode.Live;
        var until = PyTime.Strftime(plan.FirstStart.AddDays(KeepRecordDays), "%Y-%m-%dT%H:%M:%S");
        var change = plan.Whole ? $"all of it: {plan.NewWords}" : $"from {Date(plan.From)}: {plan.NewWords}";
        var people2 = people.Select(InviteTriage.Address).ToList();
        var allowedRooms = settings.HoldRooms.Select(r => r.Address).ToList();

        if (plan.Whole)
            return Whole(settings, graph, calendar, door, plan, newEvent, people, change, wholePending, log, Out, Err);

        // Step 1: the new series.
        record ??= new JsonObject
        {
            ["kind"] = "series-change", ["command"] = "series-change", ["verb"] = "series change", ["event"] = s.Id, ["subject"] = s.Subject,
            ["change"] = change, ["plan"] = planKey, ["transaction"] = tx, ["from"] = PyTime.Iso(plan.From),
            ["end_old_after"] = PyTime.Iso(plan.OldLast!.Value), ["until"] = until,
        };
        BackgroundTools.WriteDoor.DoorPass? pass = null;
        if (!step1Done && outbound is not null && door.Gate is { } gate && live)
        {
            // 1.45.0: the pause, then the outbound guard, before anything is recorded or sent
            pass = gate.Send(outbound, Gate.Series);
            if (!pass.Go)
            {
                log($"series-change held  {s.Subject}: {Gate.Why(pass)}");
                return gate.Refuse(pass);
            }
        }
        if (!step1Done)
        {
            if (live)
            {
                record["step1"] = "sending";
                UnconfirmedWrites.Put(settings, key, record);
            }
            JsonObject? created;
            try
            {
                created = door.Calendar.CreateSeries(newEvent, people2, allowedRooms);
            }
            catch (M365Graph.GraphRequestException error) when ((int)error.Status is >= 400 and < 500)
            {
                if (live)
                    UnconfirmedWrites.Clear(settings, key, "step 1 refused, nothing sent", log);
                Err($"Microsoft refused the new series ({(int)error.Status}): nothing was sent and nothing changed. {PyStr.Head(error.Message, 200)}");
                return 1;
            }
            catch (InvalidOperationException error)
            {
                if (live)
                    UnconfirmedWrites.Clear(settings, key, "refused before sending", log);
                Err(error.Message);
                return 1;
            }
            catch (Exception error) when (error is not WriteRefusedException)
            {
                record["step1"] = "unconfirmed";
                record["why"] = PyStr.Head($"{error.GetType().Name}: {error.Message}", 300);
                if (live)
                    UnconfirmedWrites.Put(settings, key, record);
                log($"series-change step 1 failed, may have gone: {s.Subject}: {error.GetType().Name}: {error.Message}");
                Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, plan.FirstStart, owner ?? "",
                    $"MAY HAVE GONE: new series {change}; the answer was lost, not resent; the old series not ended", "series-change", null, null, unconfirmed: true);
                Err("MAY HAVE GONE: the new series may or may not have been created (the call failed after it was sent), so the old one wasn't "
                    + "ended. Check Outlook before doing anything else. It's never sent blind: the same command looks for it first, and "
                    + "`--again --yes` sends it once more, with the same transactionId, only once you've checked.");
                pass?.Sent();   // it may have gone: any override is journalled
                return 1;
            }
            pass?.Sent();
            if (!live)
            {
                Out($"Journalled, not sent: a new series {change}; then the old one ended after {Date(plan.OldLast!.Value)}.");
                door.Calendar.PatchSeries(s.Id, new JsonObject { ["recurrence"] = plan.Ended.ToJson() });
                return 0;
            }
            newId = created?.Str("id");
            if (newId is null)
            {
                record["step1"] = "unconfirmed";
                UnconfirmedWrites.Put(settings, key, record);
                Err("Microsoft accepted the new series but returned no id, so the old one wasn't ended. Check Outlook; the same command looks "
                    + "for it and then ends the old one.");
                return 1;
            }
            record["step1"] = "done";
            record["new_id"] = newId;
            record.Remove("why");
            UnconfirmedWrites.Put(settings, key, record);
            Out($"1) New series: \"{s.Subject}\", {change}.");
            Out($"   id     {newId}");
            ReadBackNew(calendar, newId, rooms, s.Online, host, Out);
            Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, plan.FirstStart, owner ?? "",
                $"new series {change}" + (people.Count > 0 ? $"; {people.Count} invited" : "; no one else invited") + $" ({newId})",
                "series-change", newId, $"mail-triage cancel {newId} --series");
        }
        else
            Out($"1) New series already made ({newId}).");

        // Between the steps (1.39.0): the old Teams meeting's options copied to the new one. Never in the way: whatever
        // happens to it, step 2 goes ahead.
        if (!live)
            return 0;
        if (copyMode == "on" && record.Str("options") != "done")
        {
            record["options"] = CopyOptions(settings, graph, calendar, door, s, newId!, plan.FirstStart, host.Sleep, log, Out);
            UnconfirmedWrites.Put(settings, key, record);
        }

        // Step 2: the old series ended after its last kept occurrence.
        try
        {
            door.Calendar.PatchSeries(s.Id, new JsonObject { ["recurrence"] = plan.Ended.ToJson() });
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status is >= 400 and < 500)
        {
            record["step2"] = $"refused: {PyStr.Head(error.Message, 200)}";
            UnconfirmedWrites.Put(settings, key, record);
            Err($"2) Microsoft refused ending the old series ({(int)error.Status}): nothing changed in it, so BOTH series are in the calendar from "
                + $"{Date(plan.From)}. Run the same command again to end it (only step 2 is sent). {PyStr.Head(error.Message, 200)}");
            return 1;
        }
        catch (Exception error) when (error is not WriteRefusedException and not InvalidOperationException)
        {
            record["step2"] = "unconfirmed";
            record["why"] = PyStr.Head($"{error.GetType().Name}: {error.Message}", 300);
            UnconfirmedWrites.Put(settings, key, record);
            log($"series-change step 2 failed, may have gone: {s.Subject}: {error.GetType().Name}: {error.Message}");
            Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, s.FirstStart, owner ?? "",
                $"MAY HAVE GONE: old series ended after {Date(plan.OldLast!.Value)}; the answer was lost, not resent", "series-change", s.Id, null, unconfirmed: true);
            Err("2) MAY HAVE GONE: ending the old series may or may not have gone through. Check Outlook: the same command reads the old "
                + "series and says; it's never sent blind.");
            return 1;
        }
        if (record.Str("options") == "unconfirmed")
        {
            record["step2"] = "done";
            record.Remove("why");
            UnconfirmedWrites.Put(settings, key, record);
        }
        else
            UnconfirmedWrites.Clear(settings, key, "both steps done", log);
        var back = SeriesRead.Find(graph, calendar, s.Id).Series;
        Out($"2) Old series ended after {Date(plan.OldLast!.Value)}" + (people.Count > 0 ? $": {people.Count} {(people.Count == 1 ? "person gets" : "people get")} an update." : "."));
        if (back is not null)
            Out($"   now   {back.Recurrence.Words(back.StartTime, back.EndTime)}");
        var undo = s.Recurrence.Range.Type switch
        {
            "endDate" when s.Recurrence.Range.End is { } was => $"mail-triage series-end {s.Id} --after {PyTime.Iso(was)}",
            "noEnd" => $"mail-triage series-end {s.Id} --no-end",
            _ => null,
        };
        Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, s.FirstStart, owner ?? "",
            $"old series ended after {Date(plan.OldLast!.Value)}" + (people.Count > 0 ? $"; {people.Count} told" : ""), "series-end", s.Id, undo);
        log($"series changed  {s.Subject}: {change}; old ended after {Date(plan.OldLast!.Value)} (new {newId})");
        if (record.Str("options") == "unconfirmed")
            Out("   Teams options: the copy's answer was lost. Run the same command again: it reads the new meeting and sends only what still differs.");

        if (args.Flag("--recancel"))
            return Recancel(settings, graph, calendar, door, plan, newId!, people.Count > 0, log, Out, Err);
        return 0;
    }

    /// <summary>What the new series shows once made: its attendees, the room's answer, the new Teams link.</summary>
    private static void ReadBackNew(Calendar calendar, string id, List<HoldRoom> rooms, bool online, CliHost host, Action<string> Out)
    {
        try
        {
            var back = Holds.ReadUntil(() => calendar.InviteEvent(id),
                e => rooms.All(r => Holds.RoomAnswer(e, r.Address) is not null) && (!online || SendInvites.JoinUrl(e) is not null), host.Sleep);
            var people = back.Get("attendees").Objects().Where(a => a.Str("type") != "resource").Select(Person).ToList();
            Out($"   people {(people.Count == 0 ? "none" : string.Join(", ", people))}");
            foreach (var r in rooms)
                Out($"   room   {r.Name}: {Holds.RoomAnswer(back, r.Address) switch { "accepted" => "accepted", "declined" => "DECLINED: the series went without it; not retried", "tentativelyAccepted" => "tentative", _ => "no answer yet: check in Outlook" }}");
            if (online)
                Out(SendInvites.JoinUrl(back) is { } join ? $"   Teams  a new meeting: {join}" : "   Teams  no join link yet: check the invitation in Outlook");
            if (back.Str("webLink") is { } link)
                Out($"   open   {link}");
        }
        catch (Exception error) when (error is not WriteRefusedException and not M365Graph.SignInNeededException)
        {
            Out($"   (couldn't read it back: {PyStr.Head(error.Message, 120)}; it was created)");
        }
    }

    /// <summary>`--whole`: the series changed in place, one write, only for a series with nothing held yet.</summary>
    private static int Whole(Settings settings, IGraph graph, Calendar calendar, WriteDoor door, SeriesPlan plan, JsonObject newEvent, List<JsonObject> people,
        string change, bool again, Action<string> log, Action<string> Out, Action<string> Err)
    {
        var s = plan.Old;
        var key = UnconfirmedWrites.Key("series-whole", s.Id);
        if (again)
            log($"unconfirmed: sending series-change of \"{s.Subject}\" again (--again)");
        var patch = new JsonObject { ["start"] = newEvent["start"]!.DeepClone(), ["end"] = newEvent["end"]!.DeepClone(), ["recurrence"] = plan.New.ToJson() };
        try
        {
            door.Calendar.PatchSeries(s.Id, patch);
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status is >= 400 and < 500)
        {
            Err($"Microsoft refused the change ({(int)error.Status}): nothing changed. {PyStr.Head(error.Message, 200)}");
            return 1;
        }
        catch (Exception error) when (error is not WriteRefusedException and not InvalidOperationException)
        {
            UnconfirmedWrites.Record(settings, key, new JsonObject
            {
                ["kind"] = "series-whole", ["command"] = "series-change", ["verb"] = "series change", ["event"] = s.Id, ["subject"] = s.Subject,
                ["change"] = change, ["words"] = plan.NewWords, ["until"] = PyTime.Strftime(plan.FirstStart.AddDays(KeepRecordDays), "%Y-%m-%dT%H:%M:%S"),
            }, $"{error.GetType().Name}: {error.Message}", log);
            Err("MAY HAVE GONE: the change may or may not have gone through (the call failed after it was sent). Check the series in Outlook "
                + "before doing anything else: it isn't retried.");
            return 1;
        }
        if (door.Mode != WriteMode.Live)
        {
            Out($"Journalled, not sent: \"{s.Subject}\" changed, {change}.");
            return 0;
        }
        if (again)
            UnconfirmedWrites.Clear(settings, key, "sent again with --again, and confirmed", log);
        var back = SeriesRead.Find(graph, calendar, s.Id).Series;
        Out($"Changed: \"{s.Subject}\", {change}." + (people.Count > 0 ? $" {people.Count} {(people.Count == 1 ? "person gets" : "people get")} an update." : ""));
        if (back is not null)
            Out($"  now   {back.Recurrence.Words(back.StartTime, back.EndTime)}");
        Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, plan.FirstStart, settings.Email ?? "", $"whole series changed: {change}",
            "series-change", s.Id, null);
        log($"series changed (whole)  {s.Subject}: {change}");
        return 0;
    }

    /// <summary>The old series' cancelled dates after the cut, each matched to the new series' occurrence in the same week.</summary>
    private static List<(SeriesDate Old, DateOnly New)> CancelledAfterCut(IGraph graph, Calendar calendar, SeriesPlan plan, int weeks = 26)
    {
        var dates = SeriesRead.Dates(graph, calendar, plan.Old, plan.OldLast!.Value.AddDays(1), plan.From.AddDays(7 * weeks));
        var news = plan.New.Dates(plan.From.AddDays(7 * weeks)).ToList();
        var found = new List<(SeriesDate, DateOnly)>();
        foreach (var d in dates.Where(x => x.Cancelled))
        {
            var week = plan.New.WeekStart(d.Date);
            if (news.FirstOrDefault(n => plan.New.WeekStart(n) == week) is var match && match != default)
                found.Add((d, match));
        }
        return found;
    }

    /// <summary>`--recancel`: the old series' cancelled dates after the cut, cancelled again on the new series (the occurrence in
    /// the same week), each once and recorded.</summary>
    private static int Recancel(Settings settings, IGraph graph, Calendar calendar, WriteDoor door, SeriesPlan plan, string newId, bool meeting,
        Action<string> log, Action<string> Out, Action<string> Err)
    {
        var failed = 0;
        foreach (var (old, date) in CancelledAfterCut(graph, calendar, plan))
        {
            var (start, end) = (date.ToDateTime(TimeOnly.MinValue) + plan.Start, date.ToDateTime(TimeOnly.MinValue) + plan.End);
            var occurrence = SeriesRead.Instances(graph, calendar, newId, start.AddMinutes(-1), end.AddMinutes(1))
                .FirstOrDefault(x => DateOnly.FromDateTime(x.Original) == date).Event?.Str("id");
            if (occurrence is null)
            {
                Out($"   {Date(date)}: not found on the new series yet; cancel it by hand (`mail-triage cancel <its id>`).");
                continue;
            }
            var lost = Unconfirmed.Try(() =>
            {
                if (meeting)
                    calendar.Cancel(occurrence, "");
                else
                    calendar.Remove(occurrence);
            });
            if (lost is not null)
            {
                failed++;
                UnconfirmedWrites.Record(settings, UnconfirmedWrites.Key("cancel", occurrence),
                    UnconfirmedWrites.CancelEntry(occurrence, null, plan.Old.Subject, meeting, $"{Date(date)}, this occurrence only", end), lost, log);
                Err($"   {Date(date)}: the cancellation MAY HAVE GONE: check Outlook (recorded; `mail-triage cancel {occurrence}` checks it).");
                continue;
            }
            Out($"   {Date(date)} cancelled on the new series (as {Date(old.Date)} was on the old).");
            Triage.RecordCalendarWrite(settings, meeting ? "Cancelled by hand" : "Deleted by hand", plan.Old.Subject, start, settings.Email ?? "",
                $"cancelled {Date(date)} on the new series (--recancel)", meeting ? "cancel" : "remove", occurrence);
        }
        return failed > 0 ? 1 : 0;
    }

    // ---- the Teams meeting options (1.39.0) -----------------------------------------------------------------------------

    /// <summary>How many times, and how far apart, a new series' online meeting is looked for: it may take a few seconds to
    /// appear after the event is made.</summary>
    internal const int FindTries = 5;
    internal static readonly TimeSpan FindWait = TimeSpan.FromSeconds(3);

    /// <summary>Whether this change copies the Teams meeting options: null when there's nothing to copy (not a Teams
    /// meeting, or --whole, which keeps the same meeting); "off" ([series] copy_teams_options isn't on); "flag"
    /// (--no-copy-options); "on".</summary>
    private static string? CopyMode(Settings settings, Cli.Args args, SeriesView s, bool whole) =>
        !s.Online || whole ? null : !settings.Series.CopyTeamsOptions ? "off" : args.Flag("--no-copy-options") ? "flag" : "on";

    /// <summary>The preview's lines under Teams: the options start at the defaults (off), or what will be copied, read from
    /// the old meeting now, so a missing permission shows before anything is written.</summary>
    private static List<string> OptionsPreview(IGraph graph, SeriesView s, string? mode, bool copied)
    {
        const string Defaults = "Meeting options (lobby, recording, transcription) start at the defaults";
        if (mode is "off")
            return [$"{Defaults} (copy_teams_options is off): set them in Teams"];
        if (mode is "flag")
            return [$"{Defaults} (--no-copy-options): set them in Teams"];
        if (mode is null)
            return [];
        if (copied)
            return ["Meeting options: already copied to the new meeting"];
        string CantCopy(string why) =>
            $"Meeting options can't be copied ({why}): the change still goes ahead, and they'd start at the defaults, to set in Teams";
        if (graph.Granted(TeamsOptions.Scopes) == false)
            return [CantCopy("OnlineMeetings.ReadWrite isn't granted to this sign-in: `mail-triage sign-in`; your organisation may need to approve it")];
        if (s.JoinUrl is null)
            return [CantCopy("the old series has no Teams join link")];
        JsonObject? old;
        try
        {
            old = TeamsOptions.Find(graph, s.JoinUrl);
        }
        catch (Exception error) when (error is not WriteRefusedException)
        {
            return [CantCopy($"reading the old meeting: {TeamsOptions.Why(error)}")];
        }
        if (old is null)
            return [CantCopy("the old meeting isn't found by its join link")];
        var lines = new List<string> { "Meeting options copied from the old meeting after step 1 (only those the new one doesn't already have):" };
        var listed = TeamsOptions.Listed(old, TeamsOptions.Copyable);
        if (listed.Count == 0)
            lines.Add("  none set");
        // A few to a line, so the list reads in a console.
        var line = "";
        foreach (var item in listed)
        {
            if (line.Length > 0 && line.Length + item.Length > 100)
            {
                lines.Add("  " + line + ";");
                line = "";
            }
            line = line.Length == 0 ? item : $"{line}; {item}";
        }
        if (line.Length > 0)
            lines.Add("  " + line);
        if (TeamsOptions.ByHand(old, null) is { Count: > 0 } byHand)
            lines.Add($"Not copyable (Graph can't set them): {string.Join("; ", byHand)}: set them in Teams if they matter");
        return lines;
    }

    /// <summary>The copy, between step 1 and step 2: the old meeting and the new one read (by their join links; the new one
    /// looked for a few times, as it may take a moment to appear), then one PATCH of only the options that differ. Returns
    /// the record's state: "done", "failed: why" (it printed what to set by hand) or "unconfirmed" (the answer was lost:
    /// the same command reads the new meeting again and sends only what still differs). Never throws but for a bug.</summary>
    private static string CopyOptions(Settings settings, IGraph graph, Calendar calendar, WriteDoor door, SeriesView s, string newId, DateTime start,
        Action<TimeSpan> sleep, Action<string> log, Action<string> Out)
    {
        JsonObject? old = null, now = null;
        string Failed(string why)
        {
            var where = now?.Str("meetingOptionsWebUrl") is { Length: > 0 } url ? $": {url}" : "";
            Out($"   Teams options NOT copied ({why}). The series change goes ahead: set them by hand in the new meeting's Meeting options in Teams{where}"
                + (old is null ? ", as the old meeting has them." : ":"));
            if (old is not null)
                foreach (var line in TeamsOptions.Listed(old, TeamsOptions.Copyable).Concat(TeamsOptions.ByHand(old, null)))
                    Out($"     {line}");
            log($"series-change: Teams options not copied to {newId}: {why}");
            return PyStr.Head($"failed: {why}", 300);
        }
        if (graph.Granted(TeamsOptions.Scopes) == false)
            return Failed("OnlineMeetings.ReadWrite isn't granted to this sign-in");
        if (s.JoinUrl is null)
            return Failed("the old series has no Teams join link");
        try
        {
            old = TeamsOptions.Find(graph, s.JoinUrl);
        }
        catch (Exception error) when (error is not WriteRefusedException)
        {
            return Failed($"reading the old meeting: {TeamsOptions.Why(error)}");
        }
        if (old is null)
            return Failed("the old meeting isn't found by its join link");
        string? join;
        try
        {
            join = SendInvites.JoinUrl(Holds.ReadUntil(() => calendar.InviteEvent(newId), e => SendInvites.JoinUrl(e) is not null, sleep));
            if (join is not null)
                for (var n = 1; (now = TeamsOptions.Find(graph, join)) is null && n < FindTries; n++)
                    sleep(FindWait);
        }
        catch (Exception error) when (error is not WriteRefusedException)
        {
            return Failed($"reading the new meeting: {TeamsOptions.Why(error)}");
        }
        if (join is null)
            return Failed("the new series has no Teams join link yet");
        if (now?.Str("id") is not { } meetingId)
            return Failed("the new meeting isn't found by its join link yet");
        var patch = TeamsOptions.Differences(old, now);
        var byHand = TeamsOptions.ByHand(old, now);
        void ByHandLine()
        {
            if (byHand.Count > 0)
                Out($"   Not copyable (Graph can't set them): {string.Join("; ", byHand)}: set them in Teams if they matter");
        }
        if (patch.Count == 0)
        {
            Out("   Teams options: the new meeting already has the old one's (nothing to copy).");
            ByHandLine();
            return "done";
        }
        try
        {
            door.Calendar.PatchMeetingOptions(meetingId, patch);
        }
        catch (M365Graph.GraphRequestException error) when ((int)error.Status is >= 400 and < 500)
        {
            return Failed($"Microsoft refused them: {TeamsOptions.Why(error)}");
        }
        catch (Exception error) when (error is InvalidOperationException or M365Graph.SignInNeededException)
        {
            return Failed(TeamsOptions.Why(error));
        }
        catch (Exception error) when (error is not WriteRefusedException)
        {
            log($"series-change: Teams options copy to {newId} may have gone (answer lost): {error.GetType().Name}: {error.Message}");
            Out("   Teams options: MAY HAVE GONE (the answer was lost); nothing more is sent now. The series change goes ahead.");
            return "unconfirmed";
        }
        var words = TeamsOptions.Listed(patch, TeamsOptions.Copyable);
        Out($"   Teams options copied from the old meeting: {string.Join("; ", words)}");
        ByHandLine();
        Triage.RecordCalendarWrite(settings, "Series changed by hand", s.Subject, start, settings.Email ?? "",
            $"Teams meeting options copied to the new series: {string.Join("; ", words)}", "series-change", newId);
        log($"series-change: Teams options copied to {newId}: {string.Join(", ", patch.Select(kv => kv.Key))}");
        ReadBack(graph, old, join, now.Str("meetingOptionsWebUrl"), newId, sleep, log, Out);
        return "done";
    }

    /// <summary>How many times the new meeting is read back after the copy while something still differs (Graph may take
    /// a moment to show a change).</summary>
    internal const int ReadBackTries = 2;

    /// <summary>After the PATCH (1.41.1): the new meeting read back and compared with the old one on every copyable option,
    /// so anything the PATCH didn't set, or that something reset, is reported to set by hand (3 Dec 2026: the spoken
    /// language, not then copied, left the new meeting in English (US)). Reads only; the copy stands whatever it finds.</summary>
    private static void ReadBack(IGraph graph, JsonObject old, string join, string? optionsUrl, string newId, Action<TimeSpan> sleep,
        Action<string> log, Action<string> Out)
    {
        List<string>? still = null;
        try
        {
            for (var n = 1; n <= ReadBackTries; n++)
            {
                if (n > 1)
                    sleep(FindWait);
                still = TeamsOptions.Find(graph, join) is { } back ? TeamsOptions.StillDifferent(old, back) : null;
                if (still is { Count: 0 })
                    break;
            }
        }
        catch (Exception error) when (error is not WriteRefusedException)
        {
            Out($"   Read back: couldn't read the new meeting ({TeamsOptions.Why(error)}): check its Meeting options in Teams.");
            log($"series-change: Teams options read back from {newId} failed: {TeamsOptions.Why(error)}");
            return;
        }
        if (still is null)
        {
            Out("   Read back: the new meeting isn't found by its join link: check its Meeting options in Teams.");
            log($"series-change: Teams options read back from {newId}: not found");
            return;
        }
        if (still.Count == 0)
        {
            Out("   Read back: the new meeting has the old one's options.");
            return;
        }
        Out($"   Read back: STILL DIFFERENT on the new meeting: set them by hand in its Meeting options in Teams{(optionsUrl is { Length: > 0 } ? $": {optionsUrl}" : "")}");
        foreach (var line in still)
            Out($"     {line}");
        log($"series-change: Teams options read back from {newId}, still different: {string.Join("; ", still)}");
    }

    /// <summary>Both steps went, but the options copy's answer was lost: the new meeting is read again and only what still
    /// differs is sent (with --yes; without, what would be). The record goes once it's settled.</summary>
    private static int FinishOptions(Settings settings, IGraph graph, Calendar calendar, WriteDoor door, SeriesView s, string newId, JsonObject record,
        string key, string? mode, bool yes, Action<TimeSpan> sleep, Action<string> log, Action<string> Out)
    {
        Out($"An earlier run's change went: \"{s.Subject}\" ends as planned, and the new series is {newId}. The Teams options copy's answer was lost.");
        if (mode != "on")
        {
            UnconfirmedWrites.Clear(settings, key, "both steps went; the options copy left unchecked", log);
            Out($"Not checked ({(mode == "flag" ? "--no-copy-options" : "copy_teams_options is off")}): look at the new meeting's options in Teams.");
            return 0;
        }
        if (!yes)
        {
            try
            {
                var old = s.JoinUrl is null ? null : TeamsOptions.Find(graph, s.JoinUrl);
                var join = SendInvites.JoinUrl(calendar.InviteEvent(newId));
                var now = join is null ? null : TeamsOptions.Find(graph, join);
                if (old is not null && now is not null)
                {
                    var patch = TeamsOptions.Differences(old, now);
                    if (patch.Count == 0)
                    {
                        UnconfirmedWrites.Clear(settings, key, "both steps went; the options copy landed", log);
                        Out("It landed: the new meeting has the old one's options. Nothing to do.");
                        return 0;
                    }
                    Out($"Still different: {string.Join("; ", TeamsOptions.Listed(patch, TeamsOptions.Copyable))}.");
                    Out("Nothing changed. Run again with --yes to send only those.");
                    return 0;
                }
            }
            catch (Exception error) when (error is not WriteRefusedException)
            {
                Out($"(couldn't read the meetings: {TeamsOptions.Why(error)})");
            }
            Out("Nothing changed. Run again with --yes to read the new meeting and send only what still differs.");
            return 0;
        }
        if (door.Mode != WriteMode.Live)
        {
            Out("A journal run settles nothing: run it without --writes journal.");
            return 0;
        }
        var state = CopyOptions(settings, graph, calendar, door, s, newId, s.FirstStart, sleep, log, Out);
        if (state == "unconfirmed")
        {
            record["options"] = state;
            UnconfirmedWrites.Put(settings, key, record);
            return 1;
        }
        UnconfirmedWrites.Clear(settings, key, $"both steps went; the options copy settled ({state})", log);
        return 0;
    }

    private static List<string> Preview(Settings settings, IGraph graph, Calendar calendar, SeriesPlan p, List<JsonObject> people, List<HoldRoom> rooms, string note,
        Cli.Args args, bool step1Done, List<string> unchecked_, List<string> optionLines)
    {
        var s = p.Old;
        var names = people.Count == 0 ? "no one else" : string.Join(", ", people.Select(a => a.Get("emailAddress").Str("name") is { Length: > 0 } n ? n : InviteTriage.Address(a)));
        var lines = new List<string> { $"Would change \"{s.Subject}\" ({s.Whose}; {names}{(s.Online ? "; a Teams meeting" : "")})" };
        void Field(string name, string value) => lines.Add($"  {name,-9} {value}");
        void More(string value) => lines.Add($"  {"",-9} {value}");
        Field("Now", s.Recurrence.Words(s.StartTime, s.EndTime));
        Field("Becomes", p.NewWords);
        var told = people.Count == 0 ? "no one is told" : people.Count == 1 ? $"{names} gets" : $"each of the {people.Count} people gets";
        if (p.Whole)
        {
            Field("How", $"the whole series changed in place: {(people.Count == 0 ? "no one is told" : told + " one update")}"
                         + (s.Online ? "; the same Teams meeting" : ""));
            // The spike (3 Dec 2026): a time or pattern change resets every exception: a moved date takes the new time, a
            // cancelled one comes back.
            var reset = SeriesRead.Dates(graph, calendar, s, s.Recurrence.Range.Start, s.Recurrence.Range.Start.AddDays(400))
                .Where(d => d.State is "moved" or "changed" or "cancelled").Take(10).ToList();
            if (reset.Count > 0 && p.NewWords != s.Recurrence.Words(s.StartTime, s.EndTime))
                Field("Reset", string.Join("; ", reset.Select(d => d.State == "cancelled" ? $"{Date(d.Date)} (cancelled: COMES BACK)"
                    : $"{Date(d.Date)} ({d.State}: back to the pattern)")) + "; cancel or move them again afterwards");
        }
        else
        {
            var cut = p.OldLast!.Value;
            var after = SeriesRead.Dates(graph, calendar, s, cut.AddDays(1), p.From.AddDays(400));
            var goes = after.FirstOrDefault(d => !d.Cancelled);
            Field("How", step1Done ? $"1) done: the new series from {Date(p.From)} is in the calendar"
                : $"1) a new series from {Date(p.From)}: {(people.Count == 0 ? "no one is told" : told + " an invitation")}");
            More($"2) the current series ends after {Date(cut)}: {(people.Count == 0 ? "no one is told" : told + " an update")}"
                 + (goes is null ? "" : $"; {Date(goes.Date)} onwards goes"));
            Field("Kept", $"everything up to {Date(cut)}, as it is");
            var changed = after.Where(d => d.State is "moved" or "changed" or "cancelled").Take(10).ToList();
            Field("Lost", changed.Count == 0 ? $"no changed occurrence after {Date(cut)}"
                : string.Join("; ", changed.Select(d => d.State switch
                {
                    "cancelled" => $"{Date(d.Date)} (already cancelled{(args.Flag("--recancel") ? ": cancelled again on the new series, --recancel" : ": not carried over unless --recancel")})",
                    "moved" => $"{Date(d.Date)} (moved to {When(d.MovedTo!.Value, d.MovedToEnd!.Value)}: not carried over)",
                    _ => $"{Date(d.Date)} (changed: not carried over)",
                })));
            if (s.Online)
            {
                Field("Teams", "a NEW Teams meeting: new join link and meeting chat; the old chat keeps its history.");
                foreach (var line in optionLines)
                    More(line);
            }
        }
        Field("Room", rooms.Count == 0 ? (s.Rooms.Count > 0 ? "none (--no-room: the old series' room isn't booked)" : "none")
            : string.Join(", ", rooms.Select(r => $"{r.Name} (booked for the whole series: its mailbox accepts or declines all of it)")));
        Field("Note", note.Length == 0 ? "none" : $"at the top of the new invitation: \"{note}\"");
        if (args.Value("--body-file") is not null)
            Field("Body", "replaced by --body-file");
        if (unchecked_.Count > 0)
            Field("Directory", $"couldn't check {string.Join(", ", unchecked_)} (still in the organisation?)");

        // The clash check: the next --check dates (at least three months' worth), and the pattern's other phases.
        var check = int.TryParse(args.Value("--check"), CultureInfo.InvariantCulture, out var c) && c > 0 ? c : 8;
        var horizon = p.From.AddDays(91);
        var dates = p.New.Dates(p.From.AddDays(400)).ToList();
        var count = Math.Min(Math.Max(check, dates.Count(d => d < horizon)), Math.Max(dates.Count, 1));
        var slots = dates.Take(count).Select(d => (d.ToDateTime(TimeOnly.MinValue) + p.Start, d.ToDateTime(TimeOnly.MinValue) + p.End)).ToList();
        if (slots.Count == 0)
            return lines;
        var phases = new List<DateOnly>();
        if (p.New.Pattern.Interval > 1)
        {
            for (var k = 1; k < p.New.Pattern.Interval; k++)
            {
                var earlier = p.From.AddDays(-7 * k);
                var later = p.From.AddDays(7 * (p.New.Pattern.Interval - k));
                var floor = p.OldLast is { } l ? l.AddDays(1) : DateOnly.FromDateTime(Clock.Now);
                phases.Add(earlier > floor && earlier.ToDateTime(TimeOnly.MinValue) + p.Start > Clock.Now ? earlier : later);
            }
        }
        var phaseSlots = phases.ToDictionary(f => f, f => (p.New with { Range = p.New.Range with { Start = f } }).Dates(f.AddDays(400)).Take(count)
            .Select(d => (d.ToDateTime(TimeOnly.MinValue) + p.Start, d.ToDateTime(TimeOnly.MinValue) + p.End)).ToList());
        var all = slots.Concat(phaseSlots.Values.SelectMany(x => x)).ToList();
        var ownSlots = SeriesRead.Dates(graph, calendar, s, DateOnly.FromDateTime(all.Min(x => x.Item1)), DateOnly.FromDateTime(all.Max(x => x.Item2)).AddDays(1))
            .Select(d => d.MovedTo is { } m ? (m, d.MovedToEnd!.Value) : (d.Start, d.End)).ToList();
        SeriesClashes clashes;
        try
        {
            clashes = new SeriesClashes(settings, calendar, people.Select(a => (InviteTriage.Address(a), a.Get("emailAddress").StrOr("name"))).ToList(),
                DateOnly.FromDateTime(all.Min(x => x.Item1)), DateOnly.FromDateTime(all.Max(x => x.Item2)), s.Id, ownSlots);
        }
        catch (Exception error) when (error is not M365Graph.SignInNeededException)
        {
            Field($"Next {count}", $"(couldn't read the calendars, so clashes aren't checked: {PyStr.Head(error.Message, 120)})");
            return lines;
        }
        var first = true;
        foreach (var (start, end) in slots)
        {
            var found = clashes.At(start, end);
            var text = $"{Day(start)}  {(found.Count == 0 ? "clear" : string.Join("; ", found))}";
            if (first)
                Field($"Next {count}", text);
            else
                More(text);
            first = false;
        }
        foreach (var (phase, phaseList) in phaseSlots)
        {
            var hits = phaseList.Select(x => clashes.At(x.Item1, x.Item2)).ToList();
            var n = hits.Count(h => h.Count > 0);
            var common = hits.SelectMany(h => h).GroupBy(x => x).OrderByDescending(g => g.Count()).FirstOrDefault()?.Key;
            Field("Instead", $"from {Date(phase)}: {n} of {phaseList.Count} clash" + (common is null ? "" : $" (most with {common})"));
        }
        return lines;
    }
}
