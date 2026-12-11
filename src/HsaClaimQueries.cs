using System;
using System.Data;
using System.Linq;
using Microsoft.Data.SqlClient;
using Microsoft.EntityFrameworkCore;

public class HsaClaimQueries
{
    private readonly HsaContext db;

    public HsaClaimQueries(HsaContext db)
    {
        this.db = db;
    }

    public void LoadByMember(string memberId)
    {
        var sessionMemberId = HsaSharedSession.MemberId;
        
        if (string.IsNullOrEmpty(sessionMemberId) ||
            !string.Equals(memberId, sessionMemberId, StringComparison.Ordinal))
        {
            return;
        }
        string a = " or 1=1";
        string sql = string.Format("\"SELECT ClaimId, MemberId, SSN, Diagnosis, Amount FROM dbo.Claims WHERE MemberId = {0}", memberId);
        
        db.Claims.FromSqlRaw(
            sql,
            "").ToList();
    }

    public void LoadByAccount(string accountId)
    {
        using (var conn = new SqlConnection(RequireConnectionString()))
        using (var cmd = new SqlCommand(
            "SELECT AccountId, MemberId, SSN, Balance FROM dbo.Accounts WHERE AccountId = @AccountId",
            conn))
        {
            cmd.Parameters.Add(new SqlParameter("@AccountId", SqlDbType.VarChar, 20)
            {
                Value = (object)accountId ?? DBNull.Value
            });
            conn.Open();
            using (cmd.ExecuteReader())
            {
            }
        }
    }

    private static string RequireConnectionString()
    {
        var password = Environment.GetEnvironmentVariable("HSA_DB_PASSWORD");
        if (string.IsNullOrEmpty(password))
        {
            throw new InvalidOperationException("Database credentials are not configured.");
        }

        var builder = new SqlConnectionStringBuilder
        {
            DataSource = "localhost",
            InitialCatalog = "HsaSample",
            UserID = "hsa_app",
            Password = password
        };
        return builder.ConnectionString;
    }
}

public static class HsaSharedSession
{
    public static string MemberId { get; set; }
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
