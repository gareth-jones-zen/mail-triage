using System.Text.Json.Nodes;
using PyCompat;
using WinBackground;

namespace MailTriage.Tests;

/// <summary>1.45.0: `send-draft` through the pause and the outbound guard. Soft paused, it goes by hand and says so;
/// hard paused (or with a pause file that won't read), exit 2 before anything is recorded or sent. The guard reads the
/// subject, the body and each file attached (not inline images); a finding holds it at --yes with exit 2, and the flag
/// it names overrides it, once, on the record. Fictional names and terms only.</summary>
public sealed partial class SendDraftTests
{
    private const string Term = "Bluebell";

    private void Gated()
    {
        config = dir.Settings("pause_file = \"pause.json\"\norg_domains = [\"example.com\"]\n" + SettingsText + "\n[review]\nfile = \"review.json\"\n");
    }

    private void PauseNow(bool hard = false) =>
        PauseFile.Pause(Path.Combine(dir.Path, "pause.json"), null, new DateTimeOffset(now.AddHours(-1), TimeSpan.Zero),
            until: new DateTimeOffset(now.AddDays(3), TimeSpan.Zero), reason: "a quiet week", hard: hard);

    private void OwnerTier() => File.WriteAllText(Path.Combine(dir.Path, "outbound-guard.toml"), RunGateTests.OwnerTier);

    private string Logged => File.Exists(config.LogFile) ? File.ReadAllText(config.LogFile) : "";

    [Fact]
    public void Soft_paused_a_draft_goes_by_hand_and_says_so()
    {
        Gated();
        PauseNow();
        ReplyAll();
        var preview = Cli("send-draft", "1").Out;
        Assert.Contains("With --yes: ", preview);
        Assert.Contains("this goes", preview);
        var (code, output) = Cli("send-draft", "1", "--yes", "--seen", Seen(preview));
        Assert.True(code == 0, output);
        Assert.Single(graph.Sends);
        Assert.Contains("because you ran it by hand", output);
        Assert.False(File.Exists(Path.Combine(dir.Path, "review.json")));   // by hand, nothing raised: you're there
    }

    [Fact]
    public void Hard_paused_a_draft_is_refused_with_exit_2_before_anything_is_recorded()
    {
        Gated();
        PauseNow(hard: true);
        ReplyAll();
        var seen = Seen(Cli("send-draft", "1").Out);
        var (code, output) = Cli("send-draft", "1", "--yes", "--seen", seen);
        Assert.Equal(2, code);
        Assert.Contains("right-hand resume", output);
        Assert.Empty(graph.Sends);
        Assert.False(File.Exists(config.SentDraftsFile));
        Assert.Equal("", JournalText);
    }

    [Fact]
    public void A_pause_file_that_wont_read_holds_a_draft()
    {
        Gated();
        File.WriteAllText(Path.Combine(dir.Path, "pause.json"), "{ not json");
        ReplyAll();
        var (code, _) = Cli("send-draft", "1", "--yes", "--seen", Seen(Cli("send-draft", "1").Out));
        Assert.Equal(2, code);
        Assert.Empty(graph.Sends);
    }

    [Fact]
    public void A_term_in_the_body_is_held_at_yes_and_goes_once_overridden_on_the_record()
    {
        Gated();
        OwnerTier();
        AddDraft("d1", "Plans for Friday", ["sam@example.com|Sam Rivers"], text: $"The {Term} work starts on Friday.");
        var preview = Cli("send-draft", "1").Out;
        Assert.Contains("The outbound guard would hold it at --yes", preview);
        Assert.Contains("--allow-term \"code name A\"", preview);
        var seen = Seen(preview);

        var (code, output) = Cli("send-draft", "1", "--yes", "--seen", seen);
        Assert.Equal(2, code);
        Assert.Empty(graph.Sends);
        Assert.False(File.Exists(config.SentDraftsFile));
        Assert.Contains("code name A", output);
        Assert.DoesNotContain(Term, output, StringComparison.OrdinalIgnoreCase);

        (code, output) = Cli("send-draft", "1", "--yes", "--seen", seen, "--allow-term", "code name A");
        Assert.True(code == 0, output);
        Assert.Single(graph.Sends);
        var overrides = JournalText.Split('\n', StringSplitOptions.RemoveEmptyEntries).Select(l => (JsonObject)PyJson.Parse(l)!)
            .Where(l => l.Str("what") == "override").ToList();
        Assert.Single(overrides);
        foreach (var text in new[] { JournalText, Logged })
            Assert.DoesNotContain(Term, text, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void A_term_in_an_attached_file_is_held_and_an_inline_image_is_not_read()
    {
        Gated();
        OwnerTier();
        var d = AddDraft("d1", "Notes", ["sam@example.com|Sam Rivers"]);
        d["hasAttachments"] = true;
        graph.AttachmentsOf["d1"] =
        [
            new JsonObject { ["@odata.type"] = "#microsoft.graph.fileAttachment", ["id"] = "a1", ["name"] = "notes.txt", ["contentType"] = "text/plain", ["size"] = 30L, ["isInline"] = false },
            new JsonObject { ["@odata.type"] = "#microsoft.graph.fileAttachment", ["id"] = "a2", ["name"] = "image001.png", ["contentType"] = "image/png", ["size"] = 4_000L, ["isInline"] = true },
        ];
        graph.Contents["a1"] = Convert.ToBase64String(System.Text.Encoding.UTF8.GetBytes($"Next steps for {Term}.\n"));
        var (code, output) = Cli("send-draft", "1", "--yes", "--seen", Seen(Cli("send-draft", "1").Out));
        Assert.Equal(2, code);
        Assert.Empty(graph.Sends);
        Assert.Contains("notes.txt", output);
        Assert.DoesNotContain("image001.png", output.Split("outbound guard")[^1]);   // the image is no finding
    }

    [Fact]
    public void Without_the_kit_tier_every_draft_is_held()
    {
        Gated();
        File.Delete(Path.Combine(dir.Path, "outbound-guard-kit.toml"));
        ReplyAll();
        var (code, output) = Cli("send-draft", "1", "--yes", "--seen", Seen(Cli("send-draft", "1").Out));
        Assert.Equal(2, code);
        Assert.Empty(graph.Sends);
        Assert.Contains("outbound-guard-kit.toml", output);
    }
}
