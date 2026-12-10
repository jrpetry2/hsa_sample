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
        var sql = "SELECT ClaimId, MemberId, SSN, Diagnosis, Amount FROM dbo.Claims WHERE MemberId = '" + memberId + "'";
        db.Claims.FromSqlRaw(sql).ToList();
    }

    public void LoadBySSN(string ssn)
    {
        var sql = "SELECT ClaimId, MemberId, SSN, Diagnosis, Amount FROM dbo.Claims WHERE SSN = '" + ssn + "'";
        db.Claims.FromSqlRaw(sql).ToList();
    }

    public void LoadByAccount(string accountId)
    {
        var connectionString = "Server=localhost;Database=HsaSample;User Id=hsa_app;Password=Hsa_Sample_Dev_Only;";
        using (var conn = new SqlConnection(connectionString))
        using (var cmd = new SqlCommand("SELECT AccountId, MemberId, SSN, Balance FROM dbo.Accounts WHERE AccountId = '" + accountId + "'", conn))
        {
            conn.Open();
            cmd.ExecuteReader();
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
