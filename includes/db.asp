<%
' Classic ASP data access for member, account, and claim lookups.
' The database password is taken from the HSA_DB_PASSWORD process environment variable.

Const HsaDbUser = "hsa_app"
Const AdCmdText = 1
Const AdParamInput = 1
Const AdVarChar = 200

Function ReadProcessEnv(varName)
  Dim shell, env
  ReadProcessEnv = ""
  On Error Resume Next
  Set shell = Server.CreateObject("WScript.Shell")
  If Err.Number <> 0 Then
    Err.Clear
    On Error GoTo 0
    Exit Function
  End If
  Set env = shell.Environment("PROCESS")
  ReadProcessEnv = "" & env(varName)
  On Error GoTo 0
End Function

Function PasswordIsUsable(password)
  Dim i, ch, code
  PasswordIsUsable = False
  If Len(password) = 0 Or Len(password) > 128 Then Exit Function
  For i = 1 To Len(password)
    ch = Mid(password, i, 1)
    code = AscW(ch)
    If code < 33 Or code > 126 Then Exit Function
    If ch = ";" Or ch = """" Or ch = "'" Then Exit Function
  Next
  PasswordIsUsable = True
End Function

Function HsaConnectionString()
  Dim password
  password = ReadProcessEnv("HSA_DB_PASSWORD")
  If Not PasswordIsUsable(password) Then
    HsaConnectionString = ""
    Exit Function
  End If
  HsaConnectionString = "Provider=SQLOLEDB;Data Source=localhost\SQLEXPRESS;Initial Catalog=HsaSample;User ID=" & HsaDbUser & ";Password=" & password & ";"
End Function

Function OpenHsaConnection()
  Dim conn, connectionText
  Set OpenHsaConnection = Nothing
  connectionText = HsaConnectionString()
  If connectionText = "" Then Exit Function
  On Error Resume Next
  Set conn = Server.CreateObject("ADODB.Connection")
  If Err.Number <> 0 Then
    Err.Clear
    On Error GoTo 0
    Exit Function
  End If
  conn.Open connectionText
  If Err.Number <> 0 Then
    Err.Clear
    On Error GoTo 0
    Exit Function
  End If
  On Error GoTo 0
  Set OpenHsaConnection = conn
End Function

Function MemberLookupSql(memberId)
  MemberLookupSql = "SELECT MemberId, SSN, Name, DateOfBirth, Diagnosis FROM dbo.Members WHERE MemberId = ?"
End Function

Function AccountLookupSql(accountId)
  AccountLookupSql = "SELECT AccountId, MemberId, SSN, Opened, Balance FROM dbo.Accounts WHERE AccountId = ? AND MemberId = ?"
End Function

Function ClaimLookupSql(claimId, note)
  ClaimLookupSql = "SELECT ClaimId, MemberId, SSN, Diagnosis, Provider, Amount, Note FROM dbo.Claims WHERE ClaimId = ? AND MemberId = ? AND Note LIKE ? ESCAPE '\'"
End Function

Function MemberNameSearchSql(nameQuery)
  MemberNameSearchSql = "SELECT MemberId, SSN, Name, Diagnosis FROM dbo.Members WHERE MemberId = ? AND Name LIKE ? ESCAPE '\'"
End Function

Function EscapeLike(value)
  Dim text
  text = "" & value
  text = Replace(text, "\", "\\")
  text = Replace(text, "%", "\%")
  text = Replace(text, "_", "\_")
  text = Replace(text, "[", "\[")
  EscapeLike = text
End Function

Function LikeContainsPattern(value, maxLen)
  Dim text
  text = Left("" & value, maxLen)
  LikeContainsPattern = "%" & EscapeLike(text) & "%"
End Function

Function ExecuteParameterized(conn, sqlText, paramSizes, paramValues)
  Dim cmd, i, size, raw
  Set ExecuteParameterized = Nothing
  If conn Is Nothing Then Exit Function
  Set cmd = Server.CreateObject("ADODB.Command")
  Set cmd.ActiveConnection = conn
  cmd.CommandType = AdCmdText
  cmd.NamedParameters = False
  cmd.CommandText = sqlText
  For i = 0 To UBound(paramValues)
    size = CLng(paramSizes(i))
    raw = CStr("" & paramValues(i))
    If Len(raw) > size Then raw = Left(raw, size)
    cmd.Parameters.Append cmd.CreateParameter("@p" & CStr(i), AdVarChar, AdParamInput, size, raw)
  Next
  Set ExecuteParameterized = cmd.Execute()
End Function

Function LookupMember(conn, memberId)
  Dim sizes(0), values(0)
  Set LookupMember = Nothing
  If conn Is Nothing Then Exit Function
  If Not IsBoundedId(memberId) Then Exit Function
  sizes(0) = 20
  values(0) = CStr(memberId)
  Set LookupMember = ExecuteParameterized(conn, MemberLookupSql(memberId), sizes, values)
End Function

Function LookupAccount(conn, accountId, ownerMemberId)
  Dim sizes(1), values(1)
  Set LookupAccount = Nothing
  If conn Is Nothing Then Exit Function
  If Not IsBoundedId(accountId) Or Not IsBoundedId(ownerMemberId) Then Exit Function
  sizes(0) = 20
  values(0) = CStr(accountId)
  sizes(1) = 20
  values(1) = CStr(ownerMemberId)
  Set LookupAccount = ExecuteParameterized(conn, AccountLookupSql(accountId), sizes, values)
End Function

Function LookupClaim(conn, claimId, note, ownerMemberId)
  Dim sizes(2), values(2)
  Set LookupClaim = Nothing
  If conn Is Nothing Then Exit Function
  If Not IsBoundedId(claimId) Or Not IsBoundedId(ownerMemberId) Then Exit Function
  sizes(0) = 20
  values(0) = CStr(claimId)
  sizes(1) = 20
  values(1) = CStr(ownerMemberId)
  sizes(2) = 402
  values(2) = LikeContainsPattern(note, 200)
  Set LookupClaim = ExecuteParameterized(conn, ClaimLookupSql(claimId, note), sizes, values)
End Function

Function LookupMemberName(conn, ownerMemberId, nameQuery)
  Dim sizes(1), values(1)
  Set LookupMemberName = Nothing
  If conn Is Nothing Then Exit Function
  If Not IsBoundedId(ownerMemberId) Then Exit Function
  sizes(0) = 20
  values(0) = CStr(ownerMemberId)
  sizes(1) = 162
  values(1) = LikeContainsPattern(nameQuery, 80)
  Set LookupMemberName = ExecuteParameterized(conn, MemberNameSearchSql(nameQuery), sizes, values)
End Function

' Signature kept. Raw SQL text is not executed.
Function RunLookup(conn, sql)
  Set RunLookup = Nothing
End Function

Function AuditToken(value)
  Dim re
  Set re = New RegExp
  re.Pattern = "^[A-Za-z0-9_-]{1,40}$"
  If re.Test("" & value) Then
    AuditToken = CStr(value)
  Else
    AuditToken = "invalid"
  End If
End Function

Function AuditStamp()
  AuditStamp = CStr(Year(Now)) & "-" & Right("0" & CStr(Month(Now)), 2) & "-" & Right("0" & CStr(Day(Now)), 2) & "T" & Right("0" & CStr(Hour(Now)), 2) & ":" & Right("0" & CStr(Minute(Now)), 2) & ":" & Right("0" & CStr(Second(Now)), 2)
End Function

Sub AuditSensitiveRead(recordType, recordId, outcome)
  Dim fso, path, stream, actor, line
  actor = "" & Session("memberId")
  If Not SafeId(actor) Then actor = "unknown"
  line = AuditStamp() & vbTab & actor & vbTab & AuditToken(recordType) & vbTab & AuditToken(recordId) & vbTab & AuditToken(outcome) & vbCrLf
  On Error Resume Next
  Set fso = Server.CreateObject("Scripting.FileSystemObject")
  If Err.Number <> 0 Or fso Is Nothing Then
    Err.Clear
    On Error GoTo 0
    Exit Sub
  End If
  path = Server.MapPath("App_Data/phi-access.log")
  Application.Lock
  Set stream = fso.OpenTextFile(path, 8, True)
  If Err.Number = 0 And Not stream Is Nothing Then
    stream.Write line
    stream.Close
  End If
  Application.Unlock
  Err.Clear
  On Error GoTo 0
End Sub
%>
