using System;
using System.Linq;
using System.Threading;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;

public static class HsaSharedSession
{
    static readonly AsyncLocal<string> memberId = new AsyncLocal<string>();
    static readonly AsyncLocal<string> accountId = new AsyncLocal<string>();

    public static string MemberId
    {
        get { return memberId.Value ?? ""; }
        set { memberId.Value = value ?? ""; }
    }

    public static string AccountId
    {
        get { return accountId.Value ?? ""; }
        set { accountId.Value = value ?? ""; }
    }
}

public class HsaClaimQueries
{
    private readonly HsaContext db;

    public HsaClaimQueries(HsaContext db)
    {
        this.db = db;
    }

    public void LoadByMember(string memberId)
    {
        var sessionMember = HsaSharedSession.MemberId;
        if (string.IsNullOrEmpty(sessionMember) || !string.Equals(memberId, sessionMember, StringComparison.Ordinal))
            return;

        System.Diagnostics.Trace.WriteLine("read\tmember\t" + sessionMember);
        var memberParam = new SqlParameter("@MemberId", sessionMember);
        db.Claims.FromSqlRaw(
            "SELECT ClaimId, MemberId, SSN, Diagnosis, Amount FROM dbo.Claims WHERE MemberId = @MemberId",
            memberParam).ToList();
    }

    public void LoadByAccount(string accountId)
    {
        var sessionMember = HsaSharedSession.MemberId;
        var sessionAccount = HsaSharedSession.AccountId;
        if (string.IsNullOrEmpty(sessionMember) ||
            string.IsNullOrEmpty(sessionAccount) ||
            !string.Equals(accountId, sessionAccount, StringComparison.Ordinal))
            return;

        var configured = db.Database.GetConnectionString();
        if (string.IsNullOrEmpty(configured))
            return;

        System.Diagnostics.Trace.WriteLine("read\taccount\t" + sessionAccount);
        using (var conn = new SqlConnection(configured))
        using (var cmd = new SqlCommand("SELECT AccountId, MemberId, SSN, Balance FROM dbo.Accounts WHERE AccountId = @AccountId AND MemberId = @MemberId", conn))
        {
            cmd.Parameters.Add(new SqlParameter("@AccountId", sessionAccount));
            cmd.Parameters.Add(new SqlParameter("@MemberId", sessionMember));
            conn.Open();
            using (cmd.ExecuteReader())
            {
            }
        }
    }
}

public class HsaContext : DbContext
{
    public DbSet<ClaimRow> Claims { get; set; }
}

public class ClaimRow
{
    public int ClaimId { get; set; }
    public string MemberId { get; set; }
    public string SSN { get; set; }
    public string Diagnosis { get; set; }
    public decimal Amount { get; set; }
}
