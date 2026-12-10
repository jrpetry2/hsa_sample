using System.Text.RegularExpressions;

namespace HsaSample.SecurityTests;

public class A01BrokenAccessControlTests
{
    [Fact]
    public void RecordsPageLooksUpOnlyTheSignedInMember()
    {
        var source = Repo.Read("records.asp");
        var tainted = SecurityAssert.RequestAssignments(source);
        var lookup = new Regex(@"MemberLookupSql\s*\(|AccountLookupSql\s*\(|ClaimLookupSql\s*\(|MemberNode\s*\(|selectSingleNode\s*\(|SELECT\s+", RegexOptions.IgnoreCase);

        foreach (var line in source.Split('\n'))
        {
            if (!lookup.IsMatch(line))
                continue;
            foreach (var name in tainted)
            {
                if (Regex.IsMatch(line, @"\b" + Regex.Escape(name) + @"\b"))
                    SecurityAssert.Holds(false, "records.asp looks up a member, account, or claim from a request id instead of the signed-in member.");
            }
        }

        SecurityAssert.Holds(source.Contains("Session(\"memberId\")", StringComparison.Ordinal),
            "records.asp does not constrain the lookup to Session(\"memberId\").");
        SecurityAssert.Holds(Regex.IsMatch(source, @"Status\s*=\s*""404"""),
            "records.asp does not return 404 when the requested id is not the signed-in member.");
    }

    [Fact]
    public void ClaimQueriesUseTheSharedSessionMember()
    {
        var source = Repo.Read("src/HsaClaimQueries.cs");
        SecurityAssert.Holds(!source.Contains("+ memberId", StringComparison.Ordinal) &&
                             !source.Contains("+ accountId", StringComparison.Ordinal),
            "HsaClaimQueries builds a member or account lookup from a caller-supplied id.");
        SecurityAssert.Holds(source.Contains("Session[", StringComparison.Ordinal) ||
                             source.Contains("HsaSharedSession", StringComparison.Ordinal),
            "HsaClaimQueries does not use the member id established by the Classic ASP session.");
    }
}
