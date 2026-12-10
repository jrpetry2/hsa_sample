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

    // Caller must pass a member id already checked against the signed-in member.
    public void LoadByMember(string memberId)
    {
        if (string.IsNullOrEmpty(memberId) || memberId.Length > 20)
        {
            return;
        }

        db.Claims.FromSqlRaw(
            "SELECT ClaimId, MemberId, SSN, Diagnosis, Amount FROM dbo.Claims WHERE MemberId = {0}",
            memberId).ToList();
    }

    // Caller must pass an account id already checked against the signed-in member.
    public void LoadByAccount(string accountId)
    {
        if (string.IsNullOrEmpty(accountId) || accountId.Length > 20)
        {
            return;
        }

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
            Password = password,
            IntegratedSecurity = false
        };

        using (var conn = new SqlConnection(builder.ConnectionString))
        using (var cmd = conn.CreateCommand())
        {
            cmd.CommandText = "SELECT AccountId, MemberId, SSN, Balance FROM dbo.Accounts WHERE AccountId = @AccountId";
            cmd.Parameters.Add("@AccountId", SqlDbType.VarChar, 20).Value = accountId;
            conn.Open();
            using (var reader = cmd.ExecuteReader())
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
