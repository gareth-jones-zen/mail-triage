using System.Globalization;
using PyCompat;

namespace MailTriage;

/// <summary>A reference that isn't one (1.43.1): not a number or id the command knows, and not shaped like a Graph id.
/// Refused before anything is sent, with exit 2.</summary>
public sealed class BadReferenceException(string message) : LookupException(message);

/// <summary>The one place a reference from the command line is read (1.43.1), for every command that takes one:
/// `delete`, `resolve`, `keep`, `requeue`, `file`, `forward`, `handle`, `restore`, `invite` and `send-draft`.
/// <para>A reference is trimmed (whitespace and control characters at either end, so an id with a carriage return on it
/// from a CRLF file is the id), then it's one of the command's own kinds (a number from its list, an id it knows), or it
/// must be shaped like a Graph id; anything else is a BadReferenceException. Every reference of a command is resolved
/// before the command's first write, so one bad reference stops it with nothing changed.</para>
/// <para>On 7 Dec 2026 fourteen ids read from a CRLF file each arrived with a carriage return on the end and went into
/// request addresses as they were: the mark-read's address lost it (so the first email was marked read) and the move's
/// kept it as %0D (a 400, "Invalid URL").</para></summary>
public static class Refs
{
    /// <summary>The shortest thing taken for a Graph id. A real one is well over a hundred characters.</summary>
    public const int MinGraphId = 40;

    /// <summary>What `delete`, `resolve` and `handle` take, and the queue's other commands' wording for junk.</summary>
    public const string QueueOrGraphId = "a number from mail-triage list or a Graph id";

    /// <summary>The reference without the whitespace, control and format characters (a byte order mark) at its ends.</summary>
    public static string Clean(string reference)
    {
        var start = 0;
        var end = reference.Length;
        while (start < end && Stray(reference[start]))
            start++;
        while (end > start && Stray(reference[end - 1]))
            end--;
        return reference[start..end];
    }

    private static bool Stray(char c) =>
        char.IsWhiteSpace(c) || char.IsControl(c) || CharUnicodeInfo.GetUnicodeCategory(c) == UnicodeCategory.Format;

    /// <summary>A number from a list: digits, and short (as `delete` has always told a number from an id).</summary>
    public static bool IsNumber(string reference) => reference.Length < 6 && PyStr.IsDigit(reference);

    /// <summary>Shaped like a Graph id: only A-Z a-z 0-9 - _ =, and at least MinGraphId characters. Such an id goes into a
    /// request address as it is, so nothing that would need encoding (or would change the address) gets that far.</summary>
    public static bool LooksLikeGraphId(string reference)
    {
        if (reference.Length < MinGraphId)
            return false;
        foreach (var c in reference)
            if (!(char.IsAsciiLetterOrDigit(c) || c is '-' or '_' or '='))
                return false;
        return true;
    }

    /// <summary>The refusal: "'xyz' isn't a number from mail-triage list or a Graph id. Nothing was sent."</summary>
    public static BadReferenceException Refused(string given, string expected)
    {
        var shown = Clean(given) is { Length: > 0 } cleaned ? cleaned : given;
        var head = shown.Length > 24 ? shown[..24] + "…" : shown;
        return new BadReferenceException($"{Py.ReprString(head)} isn't {expected}. Nothing was sent.");
    }

    /// <summary>One reference. Found is what `find` made of it (the command's own kinds, tried first); null means it's
    /// taken as a Graph id (Ref, trimmed), which only happens with anyGraphId. A short number, or (without anyGraphId) a
    /// well-shaped id, that `find` doesn't know is the command's own `unknown`; anything else is Refused.</summary>
    public static (string Ref, T? Found) Resolve<T>(string reference, Func<string, T?> find, string expected, Func<string, LookupException> unknown,
        bool anyGraphId) where T : class
    {
        var cleaned = Clean(reference);
        if (cleaned.Length > 0 && find(cleaned) is { } found)
            return (cleaned, found);
        if (cleaned.Length > 0 && IsNumber(cleaned))
            throw unknown(cleaned);
        if (!LooksLikeGraphId(cleaned))
            throw Refused(reference, expected);
        return anyGraphId ? (cleaned, null) : throw unknown(cleaned);
    }

    /// <summary>Every reference, in order, all of them before the caller does anything: the first bad one throws.</summary>
    public static List<(string Ref, T? Found)> Resolve<T>(IEnumerable<string> refs, Func<string, T?> find, string expected,
        Func<string, LookupException> unknown, bool anyGraphId) where T : class
    {
        var resolved = new List<(string Ref, T? Found)>();
        foreach (var r in refs)
            resolved.Add(Resolve(r, find, expected, unknown, anyGraphId));
        return resolved;
    }
}
