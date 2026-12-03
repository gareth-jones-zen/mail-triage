using System.Text.Json.Nodes;
using PyCompat;
using static MailTriage.Tests.Make;

namespace MailTriage.Tests;

/// <summary>respect_owner_moves (1.40.0): an occurrence you moved yourself (`move`, `invite --move`, or in Outlook as a run
/// notices) is never moved or cancelled by the 1:1 and catch-up pass on its own until it has happened: it's queued for
/// you, once for each new reason. Pat's 1:1 ("Weekly 1-2-1 - Alex", Wednesdays 10:00) is a [[catch_up]] with
/// when_double_booked = "move". "Now" is Thu 12 Nov 2026, 09:00.</summary>
public sealed class OwnerMoves : ManagerBase
{
    private static ScheduleItem Busy(string subject, string day, string start, string end, string status = "busy") =>
        Theirs(subject, day, start, day, end, status: status);

    private JsonObject raised = [];

    /// <summary>One run of the catch-ups over Alex's diary (with these extra entries), Pat's calendar as given.</summary>
    private (List<JsonObject> Items, List<JsonObject> Acted) RunPat(List<JsonObject>? diary = null, params ScheduleItem[] pats)
    {
        Calendar = new FakeCalendar(diary ?? Diary());
        Calendar.Entries[Pat] = [.. pats];
        var (items, acted, _) = OneToOnePlanner.RunCatchUps(Config, Calendar, raised, Quiet, now: Now);
        return (items.Where(i => i.Req("id") == "boss-11-18").ToList(), acted.Where(a => a.Req("subject").StartsWith("Weekly 1-2-1 - Alex", StringComparison.Ordinal)).ToList());
    }

    /// <summary>Alex moved Wednesday's occurrence (with `mail-triage move`) to where it is in the diary, at 09:30 today.</summary>
    private void YouMovedIt(string id = "boss-11-18", string day = "2026-11-18", string start = "10:00") =>
        MoveLedger.Update(Config, l => l.Owner(id, At(day, start), Now.AddMinutes(30), "move", "Weekly 1-2-1 - Alex"), now: Now);

    [Fact]
    public void after_your_move_a_clash_is_queued_not_moved()
    {
        YouMovedIt();
        var (items, acted) = RunPat(null, Busy("Tasks / Actions", "2026-11-18", "10:00", "10:30"));
        Assert.Empty(Calendar.Moves);
        var item = Assert.Single(items);
        Assert.Equal(("one-to-one", "catch-up and a clash"), (item.Req("type"), item.Req("rule")));
        Assert.Contains("Pat Boss is double-booked (busy \"Tasks / Actions\" 10:00–10:30)", item.Req("check"));
        Assert.Contains("held: you moved it on Thu 12 Nov 09:30 (`mail-triage move`), so it's queued for you instead of moved (respect_owner_moves)",
            item.Req("check"));
        Assert.Contains("Suggest: move it to Thu 19 Nov 10:00–10:30, or leave it where you put it", item.Req("check"));
        // In `deleted`, as what the pass didn't do
        Assert.Equal("catch-up left where you moved it: double-booked", Assert.Single(acted).Req("rule"));
        // Once: the next run doesn't queue it again
        Assert.Empty(RunPat(null, Busy("Tasks / Actions", "2026-11-18", "10:00", "10:30")).Items);
        Assert.Empty(Calendar.Moves);
    }

    [Fact]
    public void a_new_clash_later_is_queued_again_still_not_moved()
    {
        YouMovedIt();
        Assert.Single(RunPat(null, Busy("Tasks / Actions", "2026-11-18", "10:00", "10:30")).Items);
        // A week later (still before it happens) a different clash appears: a new reason, so queued again
        Now = Now.AddDays(5);
        var (items, _) = RunPat(null, Busy("Exec offsite", "2026-11-18", "09:00", "12:00"));
        Assert.Contains("\"Exec offsite\"", Assert.Single(items).Req("check"));
        Assert.Empty(Calendar.Moves);
    }

    [Fact]
    public void leave_added_later_is_queued_not_cancelled()
    {
        YouMovedIt();
        Assert.Empty(RunPat().Items);                                                    // nothing to say yet
        var (items, _) = RunPat(null, AllDay("Annual Leave", "2026-11-16", "2026-11-20"));   // Pat books the week off
        Assert.Empty(Calendar.Cancels);
        var check = Assert.Single(items).Req("check");
        Assert.Contains("Pat Boss is on leave Wed 18 Nov", check);
        Assert.Contains("so it's queued for you instead of cancelled", check);
        Assert.Contains("Suggest: cancel it (note: \"Cancelling as you're on leave - enjoy the time off\"), or leave it where you put it", check);
    }

    [Fact]
    public void your_own_leave_and_a_bank_holiday_are_queued_too()
    {
        YouMovedIt();
        var (items, _) = RunPat([.. Diary(), OneToOneBase.Away("bh", "Founders' Day", "2026-11-18", "2026-11-18", ["Holiday"])]);
        Assert.Contains("the bank holiday Wed 18 Nov", Assert.Single(items).Req("check"));
        Assert.Empty(Calendar.Cancels);
    }

    [Fact]
    public void with_the_switch_off_it_acts_as_before()
    {
        Config = With("max_moves_per_occurrence = 2", "max_moves_per_occurrence = 2\nrespect_owner_moves = false", "off.toml");
        YouMovedIt();
        var (items, acted) = RunPat(null, Busy("Tasks / Actions", "2026-11-18", "10:00", "10:30"));
        Assert.Empty(items);
        Assert.Equal("catch-up moved: double-booked", Assert.Single(acted).Req("rule"));
        Assert.Equal(("boss-11-18", At("2026-11-19", "10:00")), (Calendar.Moves.Single().Id, Calendar.Moves.Single().Start));
    }

    [Fact]
    public void the_switch_by_group_and_by_entry()
    {
        Assert.True(Config.CatchUps!.RespectOwnerMoves);
        Assert.True(Config.CatchUps.Entries.Single().Handling.RespectOwnerMoves);
        Assert.True(Config.OneToOnes!.HandlingFor(Config.OneToOnes.Reports[0]).RespectOwnerMoves);
        // [catch_ups] off, Pat's entry on: the entry wins
        var mixed = Dir.Settings(InviteSettings + OneToOneBase.OneToOnesText
            + CatchUpsText.Replace("cancel_days = 3", "cancel_days = 3\nrespect_owner_moves = false")
            + PatEntry.Replace("max_moves_per_occurrence = 2", "max_moves_per_occurrence = 2\nrespect_owner_moves = true"), "mixed.toml");
        Assert.False(mixed.CatchUps!.RespectOwnerMoves);
        Assert.True(mixed.CatchUps.Entries.Single().Handling.RespectOwnerMoves);
        // An entry that doesn't say takes [catch_ups]'; [catch_ups] doesn't take [one_to_ones]'
        var partial = Dir.Settings(InviteSettings + OneToOneBase.OneToOnesText.Replace("days_ahead = 42", "days_ahead = 42\nrespect_owner_moves = false")
            + CatchUpsText + "\n[[catch_up]]\nemail = \"pat@example.com\"\n", "partial.toml");
        Assert.True(partial.CatchUps!.Entries.Single().Handling.RespectOwnerMoves);
        Assert.False(partial.OneToOnes!.HandlingFor(partial.OneToOnes.Reports[0]).RespectOwnerMoves);
        // A [[one_to_one]] of its own
        var one = Dir.Settings(InviteSettings + OneToOneBase.OneToOnesText.Replace("email = \"jordan@example.com\"",
            "email = \"jordan@example.com\"\nrespect_owner_moves = false"), "one.toml");
        Assert.Equal([false, true], one.OneToOnes!.Reports.Take(2).Select(r => one.OneToOnes.HandlingFor(r).RespectOwnerMoves));
        var error = Assert.Throws<SettingsException>(() => Dir.Settings(InviteSettings + "\n[catch_ups]\nrespect_owner_moves = 24\n", "bad.toml"));
        Assert.Contains("respect_owner_moves in [catch_ups]", error.Message);
    }

    [Fact]
    public void the_1_1s_respect_it_too()
    {
        var config = Dir.Settings(InviteSettings + OneToOneBase.OneToOnesText.Replace("act = true", "act = true\nwhen_double_booked = \"move\""), "ones.toml");
        MoveLedger.Update(config, l => l.Owner("jordan-11-18", At("2026-11-18", "15:30"), Now, "invite --move", "Weekly 1-2-1 - Jordan"), now: Now);
        var calendar = new FakeCalendar(OneToOneBase.Diary());
        calendar.Entries["jordan@example.com"] = [Theirs("Offsite", "2026-11-18", "15:00", "2026-11-18", "17:00", status: "busy")];
        var d = OneToOnePlanner.Plan(config, calendar, Now).Single();
        Assert.Equal("raise", d.Action);
        Assert.Contains("held: you moved it on Thu 12 Nov 09:00 (`mail-triage invite --move`)", OneToOnePlanner.Describe(d));   // `one-to-ones` shows it
        var (items, _, _) = OneToOnePlanner.Run(config, calendar, [], Quiet, now: Now);
        Assert.Equal("1:1 and a clash", Assert.Single(items).Req("rule"));
        Assert.Empty(calendar.Moves);
    }

    [Fact]
    public void a_move_in_outlook_is_noticed_and_respected()
    {
        Assert.Empty(RunPat().Items);                                  // the run sees it at 10:00
        // Alex moves it to 11:00 in Outlook at 09:40; Pat is busy then
        var moved = Diary();
        var boss = moved.First(e => e.Req("id") == "boss-11-18");
        boss["type"] = "exception";
        boss["start"] = new JsonObject { ["dateTime"] = "2026-11-18T11:00:00.0000000" };
        boss["end"] = new JsonObject { ["dateTime"] = "2026-11-18T11:30:00.0000000" };
        boss["lastModifiedDateTime"] = "2026-11-12T09:40:12Z";
        Now = Now.AddHours(1);
        var (items, _) = RunPat(moved, Busy("Board", "2026-11-18", "11:00", "12:00"));
        Assert.Contains("held: you moved it in Outlook (Thu 12 Nov 09:40)", Assert.Single(items).Req("check"));
        Assert.Empty(Calendar.Moves);
        var entry = Assert.IsType<JsonObject>(MoveLedger.Load(Config).Data["boss-11-18"]);
        Assert.Equal(("2026-11-18T11:00", "Outlook"), (entry.Req("owner"), entry.Req("how")));
    }

    [Fact]
    public void its_own_moves_and_a_changed_series_arent_yours()
    {
        // The pass moves it for a clash: the next run finds it where mail-triage put it, which isn't your move
        RunPat(null, Busy("Board", "2026-11-18", "10:00", "11:00"));
        Assert.Single(Calendar.Moves);
        var there = Diary();
        var boss = there.First(e => e.Req("id") == "boss-11-18");
        boss["type"] = "exception";
        boss["start"] = new JsonObject { ["dateTime"] = "2026-11-19T10:00:00.0000000" };
        boss["end"] = new JsonObject { ["dateTime"] = "2026-11-19T10:30:00.0000000" };
        Now = Now.AddDays(1);                                                               // within double_booked_days of Thursday
        var (_, acted) = RunPat(there, Busy("Exec", "2026-11-19", "10:00", "11:00"));
        Assert.Equal("catch-up moved: double-booked", Assert.Single(acted).Req("rule"));   // moved again (max_moves_per_occurrence 2)
        // The whole series moved to 11:00 in Outlook: its occurrences moved with it, not one on its own
        raised = [];
        var series = Diary();
        foreach (var e in series.Where(e => e.Req("id").StartsWith("boss-", StringComparison.Ordinal)))
        {
            var day = e.Get("start").Req("dateTime")[..10];
            e["start"] = new JsonObject { ["dateTime"] = $"{day}T11:00:00.0000000" };
            e["end"] = new JsonObject { ["dateTime"] = $"{day}T11:30:00.0000000" };
        }
        var (_, after) = RunPat(series, Busy("Board", "2026-11-18", "11:00", "12:00"));
        Assert.Equal("catch-up moved: double-booked", Assert.Single(after).Req("rule"));
    }

    [Fact]
    public void an_occurrence_first_seen_already_moved_isnt_counted()
    {
        var moved = Diary();
        moved.First(e => e.Req("id") == "boss-11-18")["type"] = "exception";
        var (_, acted) = RunPat(moved, Busy("Board", "2026-11-18", "10:00", "11:00"));
        Assert.Equal("catch-up moved: double-booked", Assert.Single(acted).Req("rule"));
    }

    [Fact]
    public void records_go_once_the_occurrence_has_happened()
    {
        YouMovedIt();
        MoveLedger.Update(Config, l => l.Owner("old", At("2026-11-10", "10:00"), Now.AddDays(-3), "move", "Last week's"), now: Now);
        Assert.Equal(["boss-11-18"], MoveLedger.Load(Config).Data.Select(kv => kv.Key));
        MoveLedger.Update(Config, _ => { }, now: new DateTime(2026, 11, 19, 12, 0, 0));
        Assert.Empty(MoveLedger.Load(Config).Data);
    }
}
