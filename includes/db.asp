<%
' Classic ASP data access for member, account, and claim lookups.
' The process identity connects. A host can set HSA_DB_CONNECTION; the
' source does not carry a database password.

Function HsaConnectionString()
  Dim configured
  configured = ""
  On Error Resume Next
  configured = "" & CreateObject("WScript.Shell").Environment("PROCESS")("HSA_DB_CONNECTION")
  If Err.Number <> 0 Then
    Err.Clear
    configured = ""
  End If
  On Error GoTo 0
  If Len(configured) > 0 Then
    HsaConnectionString = configured
    Exit Function
  End If
  HsaConnectionString = "Provider=SQLOLEDB;Data Source=localhost\SQLEXPRESS;Initial Catalog=HsaSample;Integrated Security=SSPI;"
End Function

Function OpenHsaConnection()
  Dim conn
  Set conn = Server.CreateObject("ADODB.Connection")
  conn.Open HsaConnectionString()
  Set OpenHsaConnection = conn
End Function

Function MemberLookupSql(memberId)
  MemberLookupSql = "SELECT MemberId, SSN, Name, DateOfBirth, Diagnosis FROM dbo.Members WHERE MemberId = ?"
End Function

Function AccountLookupSql(accountId)
  AccountLookupSql = "SELECT AccountId, MemberId, SSN, Opened, Balance FROM dbo.Accounts WHERE AccountId = ? AND MemberId = ?"
End Function

Function ClaimLookupSql(claimId, note)
  ClaimLookupSql = "SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note FROM dbo.Claims WHERE ClaimId = ? AND MemberId = ? AND Note LIKE ?"
End Function

Function NewCommand(conn, commandText)
  Dim cmd
  Set cmd = Server.CreateObject("ADODB.Command")
  Set cmd.ActiveConnection = conn
  cmd.CommandType = 1
  cmd.CommandText = commandText
  Set NewCommand = cmd
End Function

Sub AddTextParam(cmd, name, value, size)
  Dim text, length
  text = CStr("" & value)
  If size > 0 And Len(text) > size Then text = Left(text, size)
  length = Len(text)
  If length < 1 Then length = 1
  cmd.Parameters.Append cmd.CreateParameter(name, 202, 1, length, text)
End Sub

Function RunLookup(conn, sql)
  Dim cmd
  Set cmd = NewCommand(conn, sql)
  Set RunLookup = cmd.Execute
End Function

Function QueryMember(conn, memberId)
  Dim cmd
  Set cmd = NewCommand(conn, MemberLookupSql(memberId))
  Call AddTextParam(cmd, "@memberId", memberId, 20)
  Set QueryMember = cmd.Execute
End Function

Function QueryAccount(conn, accountId, memberId)
  Dim cmd
  Set cmd = NewCommand(conn, AccountLookupSql(accountId))
  Call AddTextParam(cmd, "@accountId", accountId, 20)
  Call AddTextParam(cmd, "@memberId", memberId, 20)
  Set QueryAccount = cmd.Execute
End Function

Function QueryClaim(conn, claimId, memberId, notePattern)
  Dim cmd
  Set cmd = NewCommand(conn, ClaimLookupSql(claimId, notePattern))
  Call AddTextParam(cmd, "@claimId", claimId, 20)
  Call AddTextParam(cmd, "@memberId", memberId, 20)
  Call AddTextParam(cmd, "@note", notePattern, 220)
  Set QueryClaim = cmd.Execute
End Function

Function AuditField(value)
  Dim text
  text = CStr("" & value)
  text = Replace(text, vbCr, "")
  text = Replace(text, vbLf, "")
  text = Replace(text, vbTab, " ")
  AuditField = text
End Function

Function AuditRead(recordType, recordId)
  Dim fso, stream, path, line
  AuditRead = False
  On Error Resume Next
  Set fso = Server.CreateObject("Scripting.FileSystemObject")
  If Err.Number <> 0 Or fso Is Nothing Then
    Err.Clear
    On Error GoTo 0
    Exit Function
  End If
  path = Server.MapPath("App_Data/read-audit.log")
  Set stream = fso.OpenTextFile(path, 8, True)
  If Err.Number <> 0 Or stream Is Nothing Then
    Err.Clear
    On Error GoTo 0
    Exit Function
  End If
  line = CStr(Now) & vbTab & AuditField(Session("memberId")) & vbTab & AuditField(recordType) & vbTab & AuditField(recordId)
  stream.WriteLine line
  If Err.Number <> 0 Then
    Err.Clear
    stream.Close
    On Error GoTo 0
    Exit Function
  End If
  stream.Close
  On Error GoTo 0
  AuditRead = True
End Function
%>
