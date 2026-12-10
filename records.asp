<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/db.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError
Dim memberId, accountId, claimId, note, q
Dim sessionMemberId
Dim memberDenied, accountDenied, claimDenied, lookupDenied
Dim conn, rs
Dim foundMember, foundAccount, foundClaim, accountHolder

Function RequestField(fieldName)
  If Request.QueryString(fieldName).Count > 0 Then
    RequestField = "" & Request.QueryString(fieldName)
  Else
    RequestField = "" & Request.Form(fieldName)
  End If
End Function

Call PrepareResponse()
If RequestMethod() <> "GET" And RequestMethod() <> "POST" Then
  Response.Status = "405 Method Not Allowed"
  Response.End
End If

setupError = EnsureData()
If setupError <> "" Then
  Call RenderProblem(setupError)
  Response.End
End If
ctxError = LoadSessionContext()
If ctxError <> "" Then
  Call RenderProblem(ctxError)
  Response.End
End If

sessionMemberId = "" & Session("memberId")
memberId = Trim(RequestField("memberId"))
accountId = Trim(RequestField("accountId"))
claimId = Trim(RequestField("claimId"))
note = Left(RequestField("note"), 200)
q = Left(RequestField("q"), 80)

memberDenied = False
accountDenied = False
claimDenied = False
Set foundMember = Nothing
Set foundAccount = Nothing
Set foundClaim = Nothing
Set accountHolder = Nothing

If memberId <> "" Then
  If Not IsBoundedId(memberId) Or memberId <> sessionMemberId Then
    memberDenied = True
  Else
    Set foundMember = MemberNode(gDoc, memberId)
    If foundMember Is Nothing Then memberDenied = True
  End If
End If

If accountId <> "" Then
  If Not IsBoundedId(accountId) Then
    accountDenied = True
  Else
    Set foundAccount = gDoc.selectSingleNode("/hsa/accounts/account[@id='" & accountId & "']")
    If foundAccount Is Nothing Then
      accountDenied = True
    ElseIf CStr("" & foundAccount.getAttribute("memberId")) <> sessionMemberId Then
      Set foundAccount = Nothing
      accountDenied = True
    Else
      Set accountHolder = MemberNode(gDoc, sessionMemberId)
    End If
  End If
End If

If claimId <> "" Then
  If Not IsBoundedId(claimId) Then
    claimDenied = True
  Else
    Set foundClaim = gDoc.selectSingleNode("/hsa/claims/claim[@id='" & claimId & "']")
    If foundClaim Is Nothing Then
      claimDenied = True
    ElseIf CStr("" & foundClaim.getAttribute("memberId")) <> sessionMemberId Then
      Set foundClaim = Nothing
      claimDenied = True
    End If
  End If
End If

lookupDenied = memberDenied Or accountDenied Or claimDenied
If lookupDenied Then
  Response.Status = "404 Not Found"
  If memberDenied Then Call AuditSensitiveRead("member", memberId, "deny")
  If accountDenied Then Call AuditSensitiveRead("account", accountId, "deny")
  If claimDenied Then Call AuditSensitiveRead("claim", claimId, "deny")
  Set foundMember = Nothing
  Set foundAccount = Nothing
  Set foundClaim = Nothing
  Set accountHolder = Nothing
Else
  If memberId <> "" Then Call AuditSensitiveRead("member", memberId, "allow")
  If accountId <> "" Then Call AuditSensitiveRead("account", accountId, "allow")
  If claimId <> "" Then Call AuditSensitiveRead("claim", claimId, "allow")
  If q <> "" Then Call AuditSensitiveRead("name-search", "-", "allow")
  If memberId <> "" Or accountId <> "" Or claimId <> "" Or q <> "" Then
    Set conn = OpenHsaConnection()
    Set rs = Nothing
    If Not conn Is Nothing Then
      On Error Resume Next
      If memberId <> "" Then Set rs = LookupMember(conn, memberId)
      If Err.Number = 0 And accountId <> "" Then Set rs = LookupAccount(conn, accountId, sessionMemberId)
      If Err.Number = 0 And claimId <> "" Then Set rs = LookupClaim(conn, claimId, note, sessionMemberId)
      If Err.Number = 0 And q <> "" Then Set rs = LookupMemberName(conn, sessionMemberId, q)
      Err.Clear
      On Error Resume Next
      If Not rs Is Nothing Then
        If rs.State = 1 Then rs.Close
      End If
      If conn.State = 1 Then conn.Close
      On Error GoTo 0
    End If
  End If
End If

Call RenderStart("Records", "records")
%>
<section class="stack">
  <div>
    <h1>Member, account, and claim records</h1>
    <p class="fine">Look up your own record by its id.</p>
  </div>
  <form class="card" method="get" action="records.asp">
    <div class="row">
      <label>Member id
        <input type="text" name="memberId" maxlength="20" value="<%=HtmlEncode(memberId)%>">
      </label>
      <label>Account id
        <input type="text" name="accountId" maxlength="20" value="<%=HtmlEncode(accountId)%>">
      </label>
    </div>
    <div class="row">
      <label>Claim id
        <input type="text" name="claimId" maxlength="20" value="<%=HtmlEncode(claimId)%>">
      </label>
      <label>Claim note contains
        <input type="text" name="note" maxlength="200" value="<%=HtmlEncode(note)%>">
      </label>
    </div>
    <label>Name search
      <input type="text" name="q" maxlength="80" value="<%=HtmlEncode(q)%>">
    </label>
    <button class="primary" type="submit">Open record</button>
  </form>

  <% If lookupDenied Then %>
  <p class="form-error" role="alert">Record not found.</p>
  <% End If %>

  <% If Not lookupDenied And q <> "" Then %>
  <p>Search: <%=HtmlEncode(q)%></p>
  <% End If %>

  <% If Not lookupDenied And Not foundMember Is Nothing Then %>
  <article class="card">
    <h2>Member <%=HtmlEncode(foundMember.getAttribute("id"))%></h2>
    <p>Name: <%=HtmlEncode(NodeText(foundMember, "name"))%></p>
    <p>SSN: <%=HtmlEncode(NodeText(foundMember, "ssn"))%></p>
    <p>Date of birth: <%=HtmlEncode(NodeText(foundMember, "dateOfBirth"))%></p>
    <p>Diagnosis: <%=HtmlEncode(NodeText(foundMember, "diagnosis"))%></p>
    <p>Coverage: <%=HtmlEncode(NodeText(foundMember, "coverage"))%></p>
  </article>
  <% End If %>

  <% If Not lookupDenied And Not foundAccount Is Nothing Then %>
  <article class="card">
    <h2>Account <%=HtmlEncode(foundAccount.getAttribute("id"))%></h2>
    <p>Opened: <%=HtmlEncode(NodeText(foundAccount, "opened"))%></p>
    <% If Not accountHolder Is Nothing Then %>
    <p>Holder: <%=HtmlEncode(NodeText(accountHolder, "name"))%></p>
    <p>SSN: <%=HtmlEncode(NodeText(accountHolder, "ssn"))%></p>
    <p>Diagnosis: <%=HtmlEncode(NodeText(accountHolder, "diagnosis"))%></p>
    <% End If %>
  </article>
  <% End If %>

  <% If Not lookupDenied And Not foundClaim Is Nothing Then %>
  <article class="card">
    <h2>Claim <%=HtmlEncode(foundClaim.getAttribute("id"))%></h2>
    <p>Provider: <%=HtmlEncode(NodeText(foundClaim, "provider"))%></p>
    <p>Diagnosis: <%=HtmlEncode(NodeText(foundClaim, "diagnosis"))%></p>
    <p>SSN: <%=HtmlEncode(NodeText(foundClaim, "ssn"))%></p>
    <p>Amount: <%=HtmlEncode(NodeText(foundClaim, "amount"))%></p>
    <p>Note: <%=HtmlEncode(NodeText(foundClaim, "note"))%></p>
    <p><%=HtmlEncode(note)%></p>
  </article>
  <% End If %>
</section>
<%
Call RenderEnd()
%>
