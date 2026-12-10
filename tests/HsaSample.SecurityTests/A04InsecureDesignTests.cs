using System.Text.RegularExpressions;

namespace HsaSample.SecurityTests;

public class A04InsecureDesignTests
{
    [Fact]
    public void RecordPageDoesNotStorePhiInTheBrowser()
    {
        var source = Repo.Read("records.asp");
        foreach (Match script in Regex.Matches(source, @"<script>(?<body>.*?)</script>", RegexOptions.Singleline | RegexOptions.IgnoreCase))
        {
            var body = script.Groups["body"].Value;
            var storesInBrowser = body.Contains("localStorage", StringComparison.Ordinal) ||
                                  body.Contains("sessionStorage", StringComparison.Ordinal);
            var storesPhi = body.Contains("ssn", StringComparison.OrdinalIgnoreCase) ||
                            body.Contains("diagnosis", StringComparison.OrdinalIgnoreCase) ||
                            body.Contains("dateOfBirth", StringComparison.OrdinalIgnoreCase);
            SecurityAssert.Holds(!(storesInBrowser && storesPhi),
                "records.asp writes SSN, diagnosis, or date of birth into browser storage.");
        }
    }

    [Fact]
    public void ProfileDoesNotLetEveryMemberResetTheLedger()
    {
        var source = Repo.Read("profile.asp");
        SecurityAssert.Holds(!source.Contains("ResetLedger(", StringComparison.Ordinal),
            "profile.asp lets any signed-in member restore the shared ledger.");
    }
}
