using System.Text.RegularExpressions;

namespace HsaSample.SecurityTests;

public class A03InjectionTests
{
    [Fact]
    public void ClassicAspLookupSqlUsesParameters()
    {
        var source = Repo.Read("includes/db.asp");
        SecurityAssert.Holds(!Regex.IsMatch(source, @"&\s*(memberId|accountId|claimId|note)\b"),
            "includes/db.asp builds SQL by concatenating member, account, claim, or note text.");
        SecurityAssert.Holds(source.Contains("ADODB.Command", StringComparison.Ordinal),
            "includes/db.asp does not use ADODB.Command parameters.");
    }

    [Fact]
    public void RecordSearchDoesNotConcatenateSql()
    {
        var source = Repo.Read("records.asp");
        SecurityAssert.Holds(!Regex.IsMatch(source, @"&\s*q\b"),
            "records.asp builds a name search by concatenating the request text into SQL.");
    }

    [Fact]
    public void ClaimProceduresUseParameters()
    {
        var source = Repo.Read("sql/GetMemberClaims.sql");
        SecurityAssert.Holds(!source.Contains("EXEC(@sql)", StringComparison.OrdinalIgnoreCase) &&
                             !source.Contains("+ @MemberId", StringComparison.Ordinal) &&
                             !source.Contains("+ @AccountId", StringComparison.Ordinal) &&
                             !source.Contains("+ @Note", StringComparison.Ordinal),
            "sql/GetMemberClaims.sql concatenates procedure arguments into dynamic SQL.");
        SecurityAssert.Holds(source.Contains("sp_executesql", StringComparison.OrdinalIgnoreCase),
            "sql/GetMemberClaims.sql does not run the lookup through sp_executesql parameters.");
    }

    [Fact]
    public void ClaimQueryClassUsesParameters()
    {
        var source = Repo.Read("src/HsaClaimQueries.cs");
        SecurityAssert.Holds(!source.Contains("+ memberId", StringComparison.Ordinal) &&
                             !source.Contains("+ accountId", StringComparison.Ordinal),
            "HsaClaimQueries.cs builds SQL by concatenating a member or account id.");
        SecurityAssert.Holds(source.Contains("SqlParameter", StringComparison.Ordinal) ||
                             source.Contains("Parameters.Add", StringComparison.Ordinal),
            "HsaClaimQueries.cs does not bind the lookup values as SQL parameters.");
    }

    [Fact]
    public void RecordPageEncodesWrittenValues()
    {
        var source = Repo.Read("records.asp");
        foreach (Match write in Regex.Matches(source, @"Response\.Write\s+([^\r\n]+)"))
        {
            var argument = write.Groups[1].Value.Trim();
            SecurityAssert.Holds(argument.StartsWith("HtmlEncode(", StringComparison.Ordinal),
                "records.asp writes a request or record value without HtmlEncode.");
        }
    }
}
