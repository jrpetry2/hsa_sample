using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace HsaSample.SecurityTests;

public class A07AuthenticationFailuresTests
{
    [Fact]
    public void SessionCookiesAreHttpOnly()
    {
        var document = XDocument.Parse(Repo.Read("web.config"));
        var cookies = document.Descendants("httpCookies").FirstOrDefault();
        SecurityAssert.Holds(string.Equals(cookies?.Attribute("httpOnlyCookies")?.Value, "true", StringComparison.OrdinalIgnoreCase),
            "web.config does not mark session cookies HttpOnly.");
    }

    [Fact]
    public void MemberIdIsNotTheCookieValue()
    {
        var source = Repo.Read("records.asp");
        SecurityAssert.Holds(!Regex.IsMatch(source, @"Response\.Cookies\([^\)]*\)\s*=\s*(memberId|claimId)\b"),
            "records.asp stores a member or claim id in a cookie.");
    }
}
