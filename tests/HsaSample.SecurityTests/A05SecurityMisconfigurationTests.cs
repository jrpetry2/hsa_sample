using System.Xml.Linq;

namespace HsaSample.SecurityTests;

public class A05SecurityMisconfigurationTests
{
    [Fact]
    public void WebConfigDoesNotExposeDebugOrDetailedErrors()
    {
        var document = XDocument.Parse(Repo.Read("web.config"));
        var compilation = document.Descendants("compilation").FirstOrDefault();
        var customErrors = document.Descendants("customErrors").FirstOrDefault();
        var trace = document.Descendants("trace").FirstOrDefault();

        SecurityAssert.Holds(!string.Equals(compilation?.Attribute("debug")?.Value, "true", StringComparison.OrdinalIgnoreCase),
            "web.config leaves compilation debug enabled.");
        SecurityAssert.Holds(!string.Equals(customErrors?.Attribute("mode")?.Value, "Off", StringComparison.OrdinalIgnoreCase),
            "web.config leaves customErrors off.");
        SecurityAssert.Holds(!string.Equals(trace?.Attribute("localOnly")?.Value, "false", StringComparison.OrdinalIgnoreCase),
            "web.config enables remote trace.");
    }
}
