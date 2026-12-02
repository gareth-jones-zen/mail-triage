using M365Graph;
using PyCompat;
using WinBackground;

namespace MailTriage;

/// <summary>Watch mode (watch.py): triage at start, then every every_minutes within working hours.
/// - The first run is at start, whatever the time; after that only within hours (and Monday to Friday).
/// - One watcher per settings file: the same mutex name as the Python version, so a second (of either) exits (3).
/// - The settings file is re-read each run. It never opens a browser.
/// - A failure is notified only after three in a row (a sign-in problem at once), and once until a run succeeds.
/// - It logs `alive` once an hour, in the same format (session-start parses these lines).</summary>
public static class Watcher
{
    public const int AlreadyRunning = 3;

    /// <summary>Whether a run is due now: inside [schedule]'s hours and days (the shared IsActive).</summary>
    public static bool Due(Settings settings, DateTime now) => settings.Schedule.IsActive(now);

    public static string RunLock(Settings settings) => $"mail-triage-run-{Locks.Key(settings.Path)}";
    public static string WatchLock(Settings settings) => $"mail-triage-watch-{Locks.Key(settings.Path)}";

    /// <summary>Runs until the process ends. runOnce(settings, log) is one triage run (the CLI gives it Graph and the
    /// write door); stop, for tests, ends the loop when it returns true.
    /// <para>1.37.0: each run goes through the library's Settle: a sign-in, network or file-lock failure in the first
    /// settle_minutes after the laptop wakes (or a logon) is logged as held and tried again inside the loop (after 15 s,
    /// then every 30 s), and only a failure after the window counts or notifies, with "(also failing since ...)".
    /// settle, for tests, gives Settle a fake clock and wake.</para></summary>
    public static int Watch(Settings settings, Func<Settings, Action<string>, RunReport> runOnce, Action<string, IReadOnlyList<string>> notify,
        Func<bool>? stop = null, Action<TimeSpan>? sleep = null, Func<DateTime>? now = null, SettleOptions? settle = null)
    {
        var clock = now ?? (() => DateTime.Now);
        var pause = sleep ?? Thread.Sleep;
        var log = Logger.Create(settings.LogFile);
        using var held = Locks.SingleInstance(WatchLock(settings));   // held until the process ends
        if (held is null)
        {
            log("another watcher is already running for these settings; not starting a second");
            return AlreadyRunning;
        }
        log($"watching {settings.Folders.Count} folder(s) {settings.ScheduleText("min")}, and once now");
        if (settings.ScheduleFromOldKeys)
            log("settings: every_minutes, hours and weekdays at the top level are the old form; move them to [schedule] (README, Settings)");
        if (settings.LeaveOldKeys.Count > 0)
            log($"settings: {string.Join(", ", settings.LeaveOldKeys)} are the old form; move them to [leave] (README, Settings)");
        var nextRun = DateTime.MinValue;
        var beat = clock();
        string? failing = null;
        var first = true;
        var streak = 0;   // failures in a row
        while (stop is null || !stop())
        {
            if (clock() >= nextRun)
            {
                nextRun = clock() + TimeSpan.FromMinutes(settings.EveryMinutes);
                if (first || Due(settings, clock()))
                {
                    first = false;
                    try
                    {
                        // The settings re-read and the run lock are inside, so a held try doesn't keep the lock while it waits.
                        var report = Settle.Run(() =>
                        {
                            settings = Settings.Load(settings.Path);
                            settings.ApplySettling();
                            using (Locks.Exclusive(RunLock(settings), 600, "triage run"))
                                return runOnce(settings, log);
                        }, log, Options(settle, "triage run"));
                        if (report.New > 0 && settings.Notify == "new")
                            notify($"{report.New} email{(report.New > 1 ? "s" : "")} to review", ["mail-triage list"]);
                        if (report.Unconfirmed > 0)
                            notify($"{report.Unconfirmed} calendar change{(report.Unconfirmed > 1 ? "s" : "")} may or may not have gone",
                                ["Microsoft didn't confirm; not sent again. Check the calendar: mail-triage deleted"]);
                        failing = null;
                        streak = 0;
                    }
                    catch (SignInNeededException error)
                    {
                        log($"sign-in needed: {error.Message}{Settle.Note(error)}");
                        if (failing != "sign-in")
                            notify("mail-triage needs a sign-in", [PyStr.Head(error.Message, 300) + Settle.Note(error)]);
                        failing = "sign-in";
                    }
                    catch (Exception error)
                    {
                        log($"run failed: {FailureText.Line(error)}{Settle.Note(error)}");
                        streak++;
                        if (streak == 3)
                            notify("mail-triage couldn't run", [PyStr.Head(FailureText.Line(error), 300) + Settle.Note(error), $"Log: {settings.LogFile}"]);
                        failing = error.GetType().Name;
                    }
                }
            }
            if (clock() - beat >= TimeSpan.FromHours(1))
            {
                beat = clock();
                log("alive");
            }
            pause(TimeSpan.FromSeconds(30));
        }
        return 0;
    }

    /// <summary>The Settle options for a run: the test's own (with What filled in if it left it out), or the machine's.</summary>
    internal static SettleOptions Options(SettleOptions? given, string what) => given is null
        ? new SettleOptions { What = what }
        : new SettleOptions
        {
            Settling = given.Settling, Window = given.Window, FirstRetry = given.FirstRetry, RetryEvery = given.RetryEvery,
            Classify = given.Classify, Delay = given.Delay, What = given.What ?? what,
        };
}

/// <summary>The watcher at logon, through Task Scheduler (autostart.py). The task runs mail-triage-background.exe
/// --config SETTINGS watch. The same task name as the Python version, so switching either way replaces it.</summary>
public static class Autostart
{
    public const string TaskName = "mail-triage watch";
    public const string OldTaskName = "mail-triage run";   // 0.1.0's daily task
    private static readonly Dictionary<string, string> Results = new() { ["3"] = "another watcher was already running" };

    public static ITask Create(string name) => name == TaskName
        ? new ScheduledTask(name, "Applies standing rules to mail folders as mail arrives (mail-triage watch).", Results)
        : new ScheduledTask(name);

    public static (string Exe, List<string> Args) Command(string programDir, string settingsPath) =>
        (Path.Combine(programDir, "mail-triage-background.exe"), ["--config", PyPath.Resolve(settingsPath), "watch"]);
}
