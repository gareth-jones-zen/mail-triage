using System.Text.Json.Nodes;
using PyCompat;

namespace MailTriage;

/// <summary>What a move of one of your meetings by hand means for the other people in it (1.40.0): `move`'s preview, and
/// each of yours `invite --move` would move. On 3 Dec 2026 a preview checked only your own calendar ("Nothing else in
/// your calendar then") and the new time was in the other person's busy time. For each person (never you, never a room):
/// their leave that day (a [[one_to_one]] report's from your "&lt;Name&gt; annual leave" entries, as the 1:1s read it;
/// anyone else's from their own calendar, as the catch-ups do), and anything busy or out of office of theirs at the new
/// time (tentative and free don't count, as for the double-booked rule; their copy of this meeting, where it is now,
/// isn't a clash). With a clash, yours or theirs, the nearest time that week free for everyone. And, for a 1:1 or
/// catch-up the automation looks after, whether your move stands (respect_owner_moves). It warns; it never refuses.</summary>
internal static class MoveCheck
{
    public sealed record Result(List<string> Clashes, List<string> Unread, string? Free, string? Automation)
    {
        /// <summary>The preview's lines, each indented by <paramref name="pad"/>.</summary>
        public IEnumerable<string> Lines(string pad, int people)
        {
            if (people > 0)
            {
                if (Clashes.Count == 0 && Unread.Count == 0)
                    yield return $"{pad}{(people == 1 ? "They're" : "Everyone else is")} free then.";
                else if (Clashes.Count > 0)
                {
                    yield return $"{pad}Warning: {(people == 1 ? "they're" : $"{Clashes.Count} of them {(Clashes.Count == 1 ? "is" : "are")}")} busy or off then:";
                    foreach (var c in Clashes)
                        yield return $"{pad}  {c}";
                }
                foreach (var u in Unread)
                    yield return $"{pad}  {u}";
            }
            if (Free is not null)
                yield return $"{pad}{Free}";
            if (Automation is not null)
                yield return $"{pad}{Automation}";
        }
    }

    /// <param name="ownClash">Whether your own calendar has something at the new time (the caller's own check).</param>
    public static Result Check(Settings settings, ICalendar calendar, JsonObject e, DateTime start, DateTime end, DateTime now, bool ownClash)
    {
        var me = (settings.Email ?? "").ToLowerInvariant();
        var rooms = settings.HoldRooms.Select(r => r.Address.ToLowerInvariant()).ToHashSet();
        var people = InviteTriage.People(e)
            .Select(a => (Name: a.Get("emailAddress").Str("name") is { Length: > 0 } n ? n : InviteTriage.Address(a), Address: InviteTriage.Address(a)))
            .Where(p => p.Address.Length > 0 && p.Address != me && !rooms.Contains(p.Address)).DistinctBy(p => p.Address).ToList();
        var (oldStart, oldEnd) = InviteTriage.Times(e);
        var subject = e.StrOr("subject");
        var day = DateOnly.FromDateTime(start);
        var monday = OneToOnePlanner.Monday(day);
        var next = monday.AddDays(7);
        var events = calendar.Events(monday, 7);
        var bank = OneToOnePlanner.BankHolidays(settings, events);
        var mine = OneToOnePlanner.MyLeave(settings, events);
        var midday = Leave.Midday(settings);
        var diaries = new CatchUpRules.Diaries(calendar, monday, next);
        var clashes = new List<string>();
        var unread = new List<string>();
        var theirBusy = new List<(DateTime Start, DateTime End)>();
        var offDays = new HashSet<DateOnly>();
        bool Self(ScheduleItem i) => i.Start == oldStart && i.End == oldEnd && (i.Subject.Length == 0 || i.Subject == subject);
        foreach (var (name, address) in people)
        {
            List<ScheduleItem>? items;
            try
            {
                items = diaries.Of(address);
            }
            catch (Exception error) when (error is not M365Graph.SignInNeededException)
            {
                items = null;
            }
            var report = settings.OneToOnes?.Reports.FirstOrDefault(r => r.Email == address && OneToOnePlanner.IsOneToOne(settings, r, e));
            var away = report is not null ? OneToOnePlanner.ReportLeave(settings, report, events)
                : items is not null ? CatchUpRules.LeaveFrom(settings, items, monday, next, midday) : null;
            var said = new List<string>();
            if (away is not null)
            {
                foreach (var d in away.Keys)
                    offDays.Add(d);
                var kind = bank.Contains(day) ? null : away.GetValueOrDefault(day);
                switch (OneToOnePlanner.Hits(kind, start, end, midday.ToTimeSpan()))
                {
                    case true:
                        said.Add($"on leave {PyTime.Strftime(day, "%a %d %b")}" + (kind is OneToOnePlanner.Am or OneToOnePlanner.Pm ? $" ({kind})" : ""));
                        break;
                    case null:
                        said.Add($"a half day {PyTime.Strftime(day, "%a %d %b")} (which half isn't known)");
                        break;
                }
            }
            if (items is null)
            {
                if (said.Count > 0)
                    clashes.Add($"{name}: {string.Join("; ", said)}");
                unread.Add($"{name}: free/busy couldn't be read, so their calendar isn't checked");
                continue;
            }
            var onLeave = said.Count > 0;   // their leave explains the day: its out-of-office entry isn't listed again
            foreach (var i in items.Where(i => i.Start < end && i.End > start && i.Status is "busy" or "oof" && !Self(i)
                                               && !(onLeave && i.Status == "oof" && i.End - i.Start >= TimeSpan.FromHours(20))).OrderBy(i => i.Start))
                said.Add($"{(i.Status == "oof" ? "out of office" : "busy")}{(i.Subject.Length > 0 ? $" \"{i.Subject}\"" : "")} "
                         + (i.End - i.Start >= TimeSpan.FromDays(1) || i.Start.Date != i.End.Date
                             ? $"{PyTime.Strftime(i.Start, "%a %d %b")} to {PyTime.Strftime(i.End, "%a %d %b")}"
                             : $"{InviteTriage.Hm(i.Start)}–{InviteTriage.Hm(i.End)}"));
            if (said.Count > 0)
                clashes.Add($"{name}: {string.Join("; ", said)}");
            theirBusy.AddRange(items.Where(i => i.Status is { } s && Proposals.HoldsTime.Contains(s) && !Self(i)).Select(i => (i.Start, i.End)));
        }
        string? free = null;
        if (clashes.Count > 0 || ownClash)
        {
            var days = Enumerable.Range(0, OneToOnePlanner.Weekdays).Select(monday.AddDays)
                .Where(d => !bank.Contains(d) && !mine.ContainsKey(d) && !offDays.Contains(d)).ToList();
            var options = OneToOnePlanner.FreeStarts(settings, start, end - start, days, [.. OneToOnePlanner.Busy(events, e), .. theirBusy], now);
            free = options.Count == 0
                ? "No time that week is free for " + (people.Count > 0 ? "everyone." : "you.")
                : options.MinBy(t => (Math.Abs((t - start).Ticks), -t.Ticks)) is var best
                    ? $"Nearest time that week free for {(people.Count > 0 ? "everyone" : "you")}: {InviteTriage.Day(best)}–{InviteTriage.Hm(best + (end - start))}"
                      + (unread.Count > 0 ? " (as far as can be read)." : ".")
                    : null;
        }
        return new Result(clashes, unread, free, Automation(settings, e));
    }

    /// <summary>For a 1:1 or catch-up the automation looks after: whether your move stands.</summary>
    private static string? Automation(Settings settings, JsonObject e)
    {
        LeaveHandling? g = null;
        if (settings.OneToOnes is { } one && one.Reports.FirstOrDefault(r => OneToOnePlanner.IsOneToOne(settings, r, e)) is { } report)
            g = one.HandlingFor(report);
        else if (CatchUpRules.Other(settings, e) is { } other)
            g = CatchUpRules.Handling(settings, e, other.Email);
        if (g is null)
            return null;
        return g.RespectOwnerMoves
            ? "Your move will stand: mail-triage won't move it; a clash or leave on that day will be raised for you to decide."
            : "respect_owner_moves is off for it: mail-triage's 1:1 and catch-up rules may still move or cancel it for a clash or leave.";
    }
}
