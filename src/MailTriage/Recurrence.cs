using System.Globalization;
using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>A series' pattern, as Graph's recurrence.pattern has it (1.38.0). Weekly and daily are worked out here date by
/// date; the monthly and yearly kinds are read and described, and their dates taken from Graph's instances.</summary>
public sealed record RecurrencePattern(string Type, int Interval, IReadOnlyList<DayOfWeek> Days, DayOfWeek FirstDayOfWeek,
    int DayOfMonth = 0, string Index = "first", int Month = 0)
{
    public bool Weekly => Type == "weekly";

    /// <summary>Whether its dates can be listed here (weekly and daily), so a cancelled occurrence can be told from the
    /// pattern.</summary>
    public bool Expandable => Type is "weekly" or "daily";
}

/// <summary>A series' range: from its start date, with no end, to an end date (inclusive), or for a number of
/// occurrences.</summary>
public sealed record RecurrenceRange(string Type, DateOnly Start, DateOnly? End, int? Count, string? TimeZone)
{
    public static RecurrenceRange NoEnd(DateOnly start, string? zone) => new("noEnd", start, null, null, zone);
}

/// <summary>Graph's recurrence (pattern and range), read, written whole (Graph takes it only whole), listed and put into
/// words.</summary>
public sealed record Recurrence(RecurrencePattern Pattern, RecurrenceRange Range)
{
    private static readonly string[] DayNames = ["sunday", "monday", "tuesday", "wednesday", "thursday", "friday", "saturday"];

    public static string GraphDay(DayOfWeek day) => DayNames[(int)day];

    public static DayOfWeek? ParseDay(string text)
    {
        var t = text.Trim().ToLowerInvariant();
        if (t.Length < 2)
            return null;
        for (var i = 0; i < 7; i++)
            if (DayNames[i].StartsWith(t, StringComparison.Ordinal) && (t.Length >= 3 || DayNames.Count(n => n.StartsWith(t, StringComparison.Ordinal)) == 1))
                return (DayOfWeek)i;
        return null;
    }

    /// <summary>Graph's recurrence object; null when the event has none.</summary>
    public static Recurrence? Read(JsonNode? node)
    {
        if (node is not JsonObject r || r.Get("pattern") is not JsonObject p || r.Get("range") is not JsonObject g)
            return null;
        var days = p.Get("daysOfWeek").Strings().Select(ParseDay).Where(d => d is not null).Select(d => d!.Value).Distinct().ToList();
        var first = ParseDay(p.Str("firstDayOfWeek") ?? "sunday") ?? DayOfWeek.Sunday;
        int Int(JsonNode? n, string key) => n.Get(key) is JsonValue v && v.TryGetValue<int>(out var i) ? i : 0;
        var pattern = new RecurrencePattern(p.Str("type") ?? "weekly", Math.Max(1, Int(p, "interval")), days, first,
            Int(p, "dayOfMonth"), p.Str("index") ?? "first", Int(p, "month"));
        DateOnly? Date(string key) => g.Str(key) is { Length: >= 10 } s && s != "0001-01-01" ? DateOnly.ParseExact(s[..10], "yyyy-MM-dd", CultureInfo.InvariantCulture) : null;
        var type = g.Str("type") ?? "noEnd";
        var range = new RecurrenceRange(type, Date("startDate") ?? DateOnly.MinValue, type == "endDate" ? Date("endDate") : null,
            type == "numbered" ? Int(g, "numberOfOccurrences") : null, g.Str("recurrenceTimeZone"));
        return new Recurrence(pattern, range);
    }

    public JsonObject ToJson()
    {
        var p = new JsonObject { ["type"] = Pattern.Type, ["interval"] = Pattern.Interval };
        if (Pattern.Type is "weekly" or "relativeMonthly" or "relativeYearly")
        {
            p["daysOfWeek"] = J.Array(Pattern.Days.Select(GraphDay));
            p["firstDayOfWeek"] = GraphDay(Pattern.FirstDayOfWeek);
        }
        if (Pattern.Type is "relativeMonthly" or "relativeYearly")
            p["index"] = Pattern.Index;
        if (Pattern.Type is "absoluteMonthly" or "absoluteYearly")
            p["dayOfMonth"] = Pattern.DayOfMonth;
        if (Pattern.Type is "absoluteYearly" or "relativeYearly")
            p["month"] = Pattern.Month;
        var g = new JsonObject { ["type"] = Range.Type, ["startDate"] = PyTime.Iso(Range.Start) };
        if (Range.Type == "endDate" && Range.End is { } end)
            g["endDate"] = PyTime.Iso(end);
        if (Range.Type == "numbered" && Range.Count is { } count)
            g["numberOfOccurrences"] = count;
        if (Range.TimeZone is { Length: > 0 } zone)
            g["recurrenceTimeZone"] = zone;
        return new JsonObject { ["pattern"] = p, ["range"] = g };
    }

    /// <summary>Every date the pattern gives, in order, from the range's start, within its end or count; at most `limit`
    /// (and never past `until` when given). Only for weekly and daily patterns.</summary>
    public IEnumerable<DateOnly> Dates(DateOnly? until = null, int limit = 2000)
    {
        if (!Pattern.Expandable)
            throw new NotSupportedException($"A {Pattern.Type} pattern's dates aren't worked out here.");
        var produced = 0;
        bool Done(DateOnly d) => produced >= limit || until is { } u && d > u || Range.Type == "endDate" && Range.End is { } e && d > e
                                 || Range.Type == "numbered" && produced >= (Range.Count ?? 0);
        if (Pattern.Type == "daily")
        {
            for (var d = Range.Start; !Done(d); d = d.AddDays(Pattern.Interval))
            {
                produced++;
                yield return d;
            }
            yield break;
        }
        if (Pattern.Days.Count == 0)
            yield break;
        var week = WeekStart(Range.Start);
        for (var guard = 0; guard < 5000; guard++, week = week.AddDays(7 * Pattern.Interval))
        {
            for (var offset = 0; offset < 7; offset++)
            {
                var d = week.AddDays(offset);
                if (d < Range.Start || !Pattern.Days.Contains(d.DayOfWeek))
                    continue;
                if (Done(d))
                    yield break;
                produced++;
                yield return d;
            }
        }
    }

    /// <summary>The first day of the week (by the pattern's firstDayOfWeek) that holds this date.</summary>
    public DateOnly WeekStart(DateOnly d) => d.AddDays(-(((int)d.DayOfWeek - (int)Pattern.FirstDayOfWeek + 7) % 7));

    /// <summary>Whether a date is one the pattern gives (weekly and daily only).</summary>
    public bool On(DateOnly d) => Pattern.Expandable && d >= Range.Start && Dates(d).LastOrDefault() == d;

    /// <summary>The last date on or before `date` (weekly and daily only); null when there's none.</summary>
    public DateOnly? LastOnOrBefore(DateOnly date) => Pattern.Expandable && Dates(date).LastOrDefault() is var d && d != default ? d : null;

    /// <summary>The first date on or after `date` (weekly and daily only); null when the range ends first.</summary>
    public DateOnly? FirstOnOrAfter(DateOnly date)
    {
        foreach (var d in Dates(date.AddDays(7 * Pattern.Interval + 7)))
            if (d >= date)
                return d;
        return null;
    }

    /// <summary>"every 2 weeks, Thursday", "every week, Monday and Wednesday", "every day", "monthly, day 15".</summary>
    public string PatternWords()
    {
        string Every(string unit) => Pattern.Interval == 1 ? $"every {unit}" : $"every {Pattern.Interval} {unit}s";
        var days = Words(Pattern.Days.OrderBy(d => ((int)d - (int)Pattern.FirstDayOfWeek + 7) % 7).Select(d => CultureInfo.InvariantCulture.DateTimeFormat.GetDayName(d)).ToList());
        return Pattern.Type switch
        {
            "daily" => Every("day"),
            "weekly" => $"{Every("week")}, {days}",
            "absoluteMonthly" => $"{Every("month")}, on day {Pattern.DayOfMonth}",
            "relativeMonthly" => $"{Every("month")}, the {Pattern.Index} {days}",
            "absoluteYearly" => $"{Every("year")}, {Pattern.DayOfMonth} {CultureInfo.InvariantCulture.DateTimeFormat.GetMonthName(Math.Clamp(Pattern.Month, 1, 12))}",
            "relativeYearly" => $"{Every("year")}, the {Pattern.Index} {days} of {CultureInfo.InvariantCulture.DateTimeFormat.GetMonthName(Math.Clamp(Pattern.Month, 1, 12))}",
            _ => Pattern.Type,
        };
    }

    /// <summary>"from Thu 15 Oct 2026, no end" / "until Thu 10 Dec 2026" / "10 times".</summary>
    public string RangeWords() =>
        $"from {Date(Range.Start)}, " + Range.Type switch
        {
            "endDate" when Range.End is { } end => $"until {Date(end)}",
            "numbered" => $"{Range.Count} times",
            _ => "no end",
        };

    /// <summary>"every 2 weeks, Thursday 12:00-12:50, from Thu 15 Oct 2026, no end".</summary>
    public string Words(TimeSpan start, TimeSpan end) => $"{PatternWords()} {Hm(start)}-{Hm(end)}, {RangeWords()}";

    public static string Date(DateOnly d) => PyTime.Strftime(d, "%a %d %b %Y");

    public static string Hm(TimeSpan t) => $"{(int)t.TotalHours % 24:00}:{t.Minutes:00}";

    private static string Words(List<string> items) => items.Count switch
    {
        0 => "",
        1 => items[0],
        _ => string.Join(", ", items.Take(items.Count - 1)) + " and " + items[^1],
    };
}

/// <summary>`--repeat weekly | fortnightly | "every N weeks"` with `--until DATE` or `--count N` (1.38.0): a weekly pattern
/// on the start's own weekday.</summary>
public static class Repeat
{
    /// <summary>The interval in weeks, or null when the text isn't one of the forms.</summary>
    public static int? Weeks(string text)
    {
        var t = text.Trim().ToLowerInvariant();
        if (t is "weekly" or "every week")
            return 1;
        if (t is "fortnightly" or "every fortnight")
            return 2;
        var m = System.Text.RegularExpressions.Regex.Match(t, @"^every\s+(\d{1,2})\s+weeks?$", System.Text.RegularExpressions.RegexOptions.CultureInvariant);
        return m.Success && int.TryParse(m.Groups[1].Value, CultureInfo.InvariantCulture, out var n) && n is >= 1 and <= 52 ? n : null;
    }

    /// <summary>The recurrence for a series starting on `first`: every `weeks` weeks on its weekday, ended by `until` or
    /// `count` (or neither).</summary>
    public static Recurrence For(DateOnly first, int weeks, DateOnly? until, int? count, string zone) =>
        new(new RecurrencePattern("weekly", weeks, [first.DayOfWeek], DayOfWeek.Monday),
            until is { } u ? new RecurrenceRange("endDate", first, u, null, zone)
            : count is { } c ? new RecurrenceRange("numbered", first, null, c, zone)
            : RecurrenceRange.NoEnd(first, zone));

    /// <summary>Parses --repeat with --until / --count: the recurrence, or the reason it can't be. Null and null when
    /// there's no --repeat.</summary>
    public static (Recurrence? Recurrence, string? Refusal) Parse(string? repeat, string? until, string? count, DateOnly first, string zone)
    {
        if (repeat is null)
            return (null, until is not null || count is not null ? "--until and --count go with --repeat." : null);
        if (Weeks(repeat) is not { } weeks)
            return (null, $"--repeat {repeat}: say weekly, fortnightly or \"every N weeks\".");
        if (until is not null && count is not null)
            return (null, "--until and --count: give one, not both.");
        DateOnly? end = null;
        if (until is not null)
        {
            if (!DateOnly.TryParseExact(until, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var u))
                return (null, $"--until {until}: give a date as YYYY-MM-DD.");
            if (u < first)
                return (null, $"--until {until} is before the first date ({Recurrence.Date(first)}).");
            end = u;
        }
        int? n = null;
        if (count is not null)
        {
            if (!int.TryParse(count, CultureInfo.InvariantCulture, out var c) || c < 2 || c > 999)
                return (null, $"--count {count}: give a number of occurrences from 2 to 999.");
            n = c;
        }
        return (For(first, weeks, end, n, zone), null);
    }
}
