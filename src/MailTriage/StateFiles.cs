using System.Text;
using System.Text.Json.Nodes;
using PyCompat;
using WinBackground;

namespace MailTriage;

/// <summary>The JSON files: written exactly as the Python wrote them (json.dumps(indent=2, ensure_ascii=False) in
/// text mode, so CRLF line ends, no BOM), so either version can read the other's, and a rollback just works.</summary>
public static class StateFiles
{
    private static readonly UTF8Encoding Utf8 = new(false);

    /// <summary>triage._load: the parsed file, or the default if there's no file.</summary>
    public static JsonNode? Load(string path, Func<JsonNode?> missing)
    {
        string text;
        try
        {
            text = File.ReadAllText(path, new UTF8Encoding(false, true));
        }
        catch (FileNotFoundException)
        {
            return missing();
        }
        catch (DirectoryNotFoundException)
        {
            return missing();
        }
        return PyJson.Parse(text.Replace("\r\n", "\n").Replace('\r', '\n'));
    }

    public static JsonObject LoadObject(string path, Func<JsonObject> missing) =>
        Load(path, () => missing()) as JsonObject ?? throw new InvalidDataException($"{path} isn't a JSON object.");

    /// <summary>The text Python wrote for this data.</summary>
    public static string Text(JsonNode? data) => PyJson.Dump(data, 2, false).Replace("\n", "\r\n");

    /// <summary>What a state file is, for the message when it can't be replaced.</summary>
    public const string What = "one of mail-triage's state files";

    /// <summary>triage._save: a temporary file beside it, then replaced in one step (1.37.0: through the library's
    /// AtomicFile, so a replace another program blocks for a moment is retried, and one that still fails names the
    /// file; .NET's own "Access to the path is denied." named none on 2 Dec 2026).</summary>
    /// <param name="sleep">The wait between tries; Thread.Sleep when null (tests pass their own).</param>
    public static void Save(string path, JsonNode? data, Action<TimeSpan>? sleep = null) =>
        AtomicFile.Write(path, Utf8.GetBytes(Text(data)), What, sleep);
}
