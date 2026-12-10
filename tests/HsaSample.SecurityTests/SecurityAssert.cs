using System.Text.RegularExpressions;

namespace HsaSample.SecurityTests;

static class SecurityAssert
{
    public static void Holds(bool condition, string reason)
    {
        if (!condition)
            throw new Xunit.Sdk.XunitException(reason);
    }

    public static HashSet<string> RequestAssignments(string source)
    {
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (Match match in Regex.Matches(source, @"^\s*(\w+)\s*=\s*.*\bRequest\s*\(", RegexOptions.Multiline))
            names.Add(match.Groups[1].Value);
        return names;
    }
}
