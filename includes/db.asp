<%
' Classic ASP data access for member, account, and claim lookups.
' Query values are bound as ADO parameters. They are not concatenated into SQL.

Const adCmdText = 1
Const adVarWChar = 202
Const adParamInput = 1
Const HsaDbUser = "hsa_app"

Function HsaDbPassword()
  HsaDbPassword = "" & Environ("HSA_DB_PASSWORD")
End Function

Function PasswordSafeForConnection(password)
  PasswordSafeForConnection = False
  If password = "" Then Exit Function
  If InStr(password, ";") > 0 Then Exit Function
  If InStr(password, vbCr) > 0 Then Exit Function
  If InStr(password, vbLf) > 0 Then Exit Function
  PasswordSafeForConnection = True
End Function

Function HsaConnectionString()
  Dim password
  password = HsaDbPassword()
  If Not PasswordSafeForConnection(password) Then
    Err.Raise vbObjectError + 1, "HsaConnectionString", "Database credentials are not configured."
    Exit Function
  End If
  HsaConnectionString = "Provider=SQLOLEDB;Data Source=localhost\SQLEXPRESS;Initial Catalog=HsaSample;User ID=" & HsaDbUser & ";Password=" & password & ";"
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

Function MemberSearchSql(namePart)
  MemberSearchSql = "SELECT MemberId, SSN, Name, Diagnosis FROM dbo.Members WHERE MemberId = ? AND Name LIKE ?"
End Function

Function LikeContains(value)
  Dim text
  text = "" & value
  If Len(text) > 380 Then text = Left(text, 380)
  LikeContains = "%" & text & "%"
End Function

Function RunLookup(conn, sqlText, paramValues)
  Dim cmd, i, value, size, upperBound
  Set cmd = Server.CreateObject("ADODB.Command")
  Set cmd.ActiveConnection = conn
  cmd.CommandType = adCmdText
  cmd.CommandText = sqlText
  If IsArray(paramValues) Then
    upperBound = UBound(paramValues)
    For i = 0 To upperBound
      value = "" & paramValues(i)
      If Len(value) > 400 Then value = Left(value, 400)
      size = Len(value)
      If size < 1 Then size = 1
      cmd.Parameters.Append cmd.CreateParameter("p" & CStr(i), adVarWChar, adParamInput, size, value)
    Next
  End If
  Set RunLookup = cmd.Execute
End Function

Function AuditToken(value)
  Dim re
  Set re = New RegExp
  re.Pattern = "^[A-Za-z0-9]+$"
  If re.Test("" & value) Then
    AuditToken = CStr(value)
  Else
    AuditToken = "-"
  End If
End Function

Sub AuditPhiRead(actorId, recordType, recordId, outcome)
  Dim fso, path, stream, actor, kind, id, result
  actor = AuditToken(actorId)
  kind = AuditToken(recordType)
  id = AuditToken(recordId)
  If outcome = "allow" Then
    result = "allow"
  Else
    result = "deny"
  End If
  Application.Lock
  On Error Resume Next
  Set fso = Server.CreateObject("Scripting.FileSystemObject")
  path = Server.MapPath("App_Data/phi-access.log")
  Set stream = fso.OpenTextFile(path, 8, True)
  stream.WriteLine CStr(Now()) & vbTab & actor & vbTab & kind & vbTab & id & vbTab & result
  stream.Close
  Application.Unlock
  Err.Clear
  On Error GoTo 0
End Sub
%>
