using System.Text.RegularExpressions;

namespace HsaSample.SecurityTests;

public class A09LoggingFailuresTests
{
    [Fact]
    public void RecordReadsWriteAnAuditEntryWithoutTheRecord()
    {
        var source = Repo.Read("records.asp");
        var audit = Regex.Matches(source, @"^.*\b(AuditRead|WriteAudit|LogAccess)\b.*$", RegexOptions.Multiline);
        SecurityAssert.Holds(audit.Count > 0,
            "records.asp does not write an audit entry for member, account, or claim reads.");
        foreach (Match call in audit)
        {
            var line = call.Value;
            SecurityAssert.Holds(!line.Contains("ssn", StringComparison.OrdinalIgnoreCase) &&
                                 !line.Contains("diagnosis", StringComparison.OrdinalIgnoreCase) &&
                                 !line.Contains("dateOfBirth", StringComparison.OrdinalIgnoreCase) &&
                                 !line.Contains("NodeText", StringComparison.Ordinal),
                "records.asp includes the record contents in the read audit entry.");
        }
    }
}
