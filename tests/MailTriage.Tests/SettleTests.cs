using System.Net.Http;
using System.Text.Json.Nodes;
using WinBackground;

namespace MailTriage.Tests;

/// <summary>1.37.0, quieter notifications: settle_minutes, the watcher's retry while settling, and state files replaced
/// through AtomicFile.</summary>
public sealed class SettleSettingsTests : IDisposable
{
    private readonly TempDir dir = new();

    public void Dispose() => dir.Dispose();

    private const string Folder = "\n[[folder]]\nname = \"Triage\"\n";

    [Fact]
    public void settle_minutes_defaults_to_five_and_is_read_from_the_file_or_its_base()
    {
        Assert.Equal(Settling.DefaultMinutes, dir.Settings(Folder, "plain.toml").SettleMinutes);
        Assert.Equal(0, dir.Settings("settle_minutes = 0\n" + Folder, "off.toml").SettleMinutes);
        dir.Write("base-config.toml", "settle_minutes = 8\n");
        Assert.Equal(8, dir.Settings("base = \"base-config.toml\"\n" + Folder, "based.toml").SettleMinutes);
    }

    [Fact]
    public void a_settle_minutes_that_isnt_a_whole_number_up_to_60_is_a_settings_error()
    {
        var error = Assert.Throws<SettingsException>(() => dir.Settings("settle_minutes = 90\n" + Folder, "long.toml"));
        Assert.Contains("settle_minutes", error.Message);
        Assert.Throws<SettingsException>(() => dir.Settings("settle_minutes = \"5\"\n" + Folder, "text.toml"));
    }
}

public sealed class WatcherSettles : TriageBase
{
    private sealed class Wakes(DateTime? wake) : IWakeSource
    {
        public DateTime? LastWakeUtc() => wake;
        public DateTime? LogonUtc() => null;
    }

    /// <summary>A fake clock and wake for Settle; the waits move the clock on and are recorded.</summary>
    private static SettleOptions Settled(DateTime wakeUtc, Func<DateTime> utcNow, Action<TimeSpan> waited) => new()
    {
        Settling = new Settling(new Wakes(wakeUtc), utcNow, TimeSpan.Zero),
        Window = TimeSpan.FromMinutes(5),
        Delay = (wait, _) =>
        {
            waited(wait);
            return Task.CompletedTask;
        },
    };

    private static HttpRequestException NoNetwork() =>
        new(HttpRequestError.NameResolutionError, "No such host is known. (graph.microsoft.com:443)");

    [Fact]
    public void a_network_failure_just_after_waking_is_retried_in_the_loop_and_not_notified()
    {
        var utc = new DateTime(2026, 12, 2, 8, 44, 30, DateTimeKind.Utc);
        var wake = utc.AddSeconds(-30);
        var runs = 0;
        var waits = new List<TimeSpan>();
        var notes = new List<string>();
        var loops = 0;
        Watcher.Watch(Config, (_, _) =>
            {
                if (++runs < 3)
                    throw NoNetwork();
                return new RunReport(0, 0, 0, 0, 0, 0);
            }, (title, _) => notes.Add(title), stop: () => loops++ >= 1, sleep: _ => { },
            now: () => new DateTime(2026, 11, 14, 22, 0, 0),
            settle: Settled(wake, () => utc, wait => { waits.Add(wait); utc += wait; }));
        Assert.Equal(3, runs);
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Empty(notes);
        var log = File.ReadAllText(Config.LogFile);
        Assert.Contains("settle: held, not notified: triage run failed", log);
        Assert.Contains("settle: triage run worked on try 3", log);
        Assert.DoesNotContain("run failed:", log);
    }

    [Fact]
    public void graph_throttling_just_after_waking_is_held_but_a_write_that_may_have_gone_is_not()
    {
        // 1.37.2: every tool runs at once on a wake and Graph throttles the burst (3 Dec 2026). A 429 means nothing
        // was done, so the run is tried again quietly; a write whose answer was lost is never sent again.
        var utc = new DateTime(2026, 12, 3, 8, 44, 30, DateTimeKind.Utc);
        var wake = utc.AddSeconds(-30);
        var runs = 0;
        var waits = new List<TimeSpan>();
        var notes = new List<string>();
        var loops = 0;
        Watcher.Watch(Config, (_, _) =>
            {
                if (++runs < 3)
                    throw new M365Graph.GraphRequestException(System.Net.HttpStatusCode.TooManyRequests, "POST",
                        "/me/messages/abc/move", "{\"error\":{\"code\":\"ApplicationThrottled\"}}");
                return new RunReport(0, 0, 0, 0, 0, 0);
            }, (title, _) => notes.Add(title), stop: () => loops++ >= 1, sleep: _ => { },
            now: () => new DateTime(2026, 11, 14, 22, 0, 0),
            settle: Settled(wake, () => utc, wait => { waits.Add(wait); utc += wait; }));
        Assert.Equal(3, runs);
        Assert.Equal([TimeSpan.FromSeconds(15), TimeSpan.FromSeconds(30)], waits);
        Assert.Empty(notes);
        var log = File.ReadAllText(Config.LogFile);
        Assert.Contains("settle: held, not notified: triage run failed", log);
        Assert.Contains("(throttled:", log);
        Assert.Contains("settle: triage run worked on try 3", log);
        Assert.DoesNotContain("run failed:", log);

        File.Delete(Config.LogFile);
        runs = 0;
        loops = 0;
        waits.Clear();
        utc = new DateTime(2026, 12, 3, 9, 44, 30, DateTimeKind.Utc);
        Watcher.Watch(Config, (_, _) =>
            {
                runs++;
                throw new M365Graph.GraphDeliveryUnknownException("POST", "/me/messages/abc/move", System.Net.HttpStatusCode.ServiceUnavailable, "busy");
            }, (title, _) => notes.Add(title), stop: () => loops++ >= 1, sleep: _ => { },
            now: () => new DateTime(2026, 11, 14, 22, 0, 0),
            settle: Settled(utc.AddSeconds(-30), () => utc, wait => { waits.Add(wait); utc += wait; }));
        Assert.Equal(1, runs);
        Assert.Empty(waits);
        Assert.DoesNotContain("settle: held", File.ReadAllText(Config.LogFile));
    }

    [Fact]
    public void a_failure_still_there_after_the_window_is_logged_with_when_it_started()
    {
        var utc = new DateTime(2026, 12, 2, 8, 44, 30, DateTimeKind.Utc);
        var wake = utc.AddSeconds(-30);
        var runs = 0;
        var loops = 0;
        Watcher.Watch(Config, (_, _) => { runs++; throw NoNetwork(); }, (_, _) => { }, stop: () => loops++ >= 1, sleep: _ => { },
            now: () => new DateTime(2026, 11, 14, 22, 0, 0),
            settle: Settled(wake, () => utc, wait => utc += wait));
        Assert.True(runs > 2);
        var log = File.ReadAllText(Config.LogFile);
        Assert.Contains("run failed: HttpRequestException: No such host is known.", log);
        Assert.Contains("(also failing since ", log);
        Assert.Contains("just after waking)", log);
    }

    [Fact]
    public void a_failure_long_after_waking_is_handled_at_once_as_before()
    {
        var utc = new DateTime(2026, 12, 2, 10, 0, 0, DateTimeKind.Utc);
        var runs = 0;
        var waits = 0;
        var loops = 0;
        Watcher.Watch(Config, (_, _) => { runs++; throw NoNetwork(); }, (_, _) => { }, stop: () => loops++ >= 1, sleep: _ => { },
            now: () => new DateTime(2026, 11, 14, 22, 0, 0),
            settle: Settled(utc.AddHours(-2), () => utc, _ => waits++));
        Assert.Equal(1, runs);
        Assert.Equal(0, waits);
        var log = File.ReadAllText(Config.LogFile);
        Assert.Contains("run failed: HttpRequestException", log);
        Assert.DoesNotContain("also failing since", log);
    }
}

public sealed class StateFileReplace : IDisposable
{
    private readonly TempDir dir = new();

    public void Dispose() => dir.Dispose();

    [Fact]
    public void a_state_file_is_written_as_before_with_no_temporary_file_left()
    {
        var path = System.IO.Path.Combine(dir.Path, "raised.json");
        StateFiles.Save(path, new JsonObject { ["a"] = 1 });
        Assert.Equal("{\r\n  \"a\": 1\r\n}", File.ReadAllText(path));
        Assert.Single(Directory.GetFiles(dir.Path), f => !f.EndsWith("outbound-guard-kit.toml", StringComparison.Ordinal));
    }

    [Fact]
    public void a_replace_another_program_blocks_is_retried_then_names_the_file()
    {
        var path = System.IO.Path.Combine(dir.Path, "kept.json");
        File.WriteAllText(path, "{}");
        var tries = 0;
        using (new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))   // no delete sharing: the move is refused
        {
            var error = Assert.ThrowsAny<Exception>(() => StateFiles.Save(path, new JsonObject(), _ => tries++));
            Assert.True(error is UnauthorizedAccessException or IOException);
            Assert.Contains(path, error.Message);
            Assert.Contains(StateFiles.What, error.Message);
        }
        Assert.Equal(AtomicFile.Tries - 1, tries);
        Assert.Equal("{}", File.ReadAllText(path));
        Assert.Single(Directory.GetFiles(dir.Path), f => !f.EndsWith("outbound-guard-kit.toml", StringComparison.Ordinal));   // the temporary file is cleaned up
    }
}
