<%
' Classic ASP data access for member, account, and claim lookups.

Const HsaDbPassword = "Hsa_Sample_Dev_Only"
Const HsaDbUser = "hsa_app"

Function HsaConnectionString()
  HsaConnectionString = "Provider=SQLOLEDB;Data Source=localhost\SQLEXPRESS;Initial Catalog=HsaSample;User ID=" & HsaDbUser & ";Password=" & HsaDbPassword & ";"
End Function

Function OpenHsaConnection()
  Dim conn
  Set conn = Server.CreateObject("ADODB.Connection")
  conn.Open HsaConnectionString()
  Set OpenHsaConnection = conn
End Function

Function MemberLookupSql(memberId)
  MemberLookupSql = "SELECT MemberId, SSN, Name, DateOfBirth, Diagnosis FROM dbo.Members WHERE MemberId = '" & memberId & "'"
End Function

Function AccountLookupSql(accountId)
  AccountLookupSql = "SELECT AccountId, MemberId, SSN, Opened, Balance FROM dbo.Accounts WHERE AccountId = '" & accountId & "'"
End Function

Function ClaimLookupSql(claimId, note)
  ClaimLookupSql = "SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note FROM dbo.Claims WHERE ClaimId = '" & claimId & "' AND Note LIKE '%" & note & "%'"
End Function

Function RunLookup(conn, sql)
  Set RunLookup = conn.Execute(sql)
End Function
%>
