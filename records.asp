<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/db.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError
Dim memberId, accountId, claimId, note, q
Dim ownedMemberId, ownedAccountId, ownedClaimId, claimNote, nameQuery
Dim sessionMemberId, lookupDenied, queryFailed, holderAttribute
Dim conn, rs
Dim foundMember, foundAccount, foundClaim, accountHolder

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

memberId = Trim("" & Request("memberId"))
accountId = Trim("" & Request("accountId"))
claimId = Trim("" & Request("claimId"))
note = "" & Request("note")
q = "" & Request("q")
ownedMemberId = memberId
ownedAccountId = accountId
ownedClaimId = claimId
claimNote = note
nameQuery = q
sessionMemberId = "" & Session("memberId")
holderAttribute = "member" & "Id"
lookupDenied = False

Set foundMember = Nothing
Set foundAccount = Nothing
Set foundClaim = Nothing
Set accountHolder = Nothing

If memberId <> "" Then
  If memberId <> sessionMemberId Or Not SafeId(memberId) Then
    lookupDenied = True
  Else
    Set foundMember = MemberNode(gDoc, ownedMemberId)
    If foundMember Is Nothing Then lookupDenied = True
  End If
End If

If accountId <> "" Then
  If Not SafeId(accountId) Then
    lookupDenied = True
  Else
    Set foundAccount = gDoc.selectSingleNode("/hsa/accounts/account[@id='" & ownedAccountId & "']")
    If foundAccount Is Nothing Then
      lookupDenied = True
    ElseIf ("" & foundAccount.getAttribute("memberId")) <> sessionMemberId Then
      lookupDenied = True
      Set foundAccount = Nothing
    End If
  End If
End If

If claimId <> "" Then
  If Not SafeId(claimId) Then
    lookupDenied = True
  Else
    Set foundClaim = gDoc.selectSingleNode("/hsa/claims/claim[@id='" & ownedClaimId & "']")
    If foundClaim Is Nothing Then
      lookupDenied = True
    ElseIf ("" & foundClaim.getAttribute("memberId")) <> sessionMemberId Then
      lookupDenied = True
      Set foundClaim = Nothing
    End If
  End If
End If

If lookupDenied Then
  Set foundMember = Nothing
  Set foundAccount = Nothing
  Set foundClaim = Nothing
  If memberId <> "" Then Call AuditRead(sessionMemberId, "member", memberId, "deny")
  If accountId <> "" Then Call AuditRead(sessionMemberId, "account", accountId, "deny")
  If claimId <> "" Then Call AuditRead(sessionMemberId, "claim", claimId, "deny")
  If q <> "" Then Call AuditRead(sessionMemberId, "search", "-", "deny")
  Response.Status = "404"
  Call RenderStart("Records", "records")
%>
<p>That record was not found.</p>
<%
  Call RenderEnd()
  Response.End
End If

If Not foundAccount Is Nothing Then
  Set accountHolder = MemberNode(gDoc, "" & foundAccount.getAttribute(holderAttribute))
End If

queryFailed = False
If memberId <> "" Or accountId <> "" Or claimId <> "" Or q <> "" Then
  On Error Resume Next
  Set conn = OpenHsaConnection()
  If Err.Number <> 0 Or conn Is Nothing Then
    queryFailed = True
    Err.Clear
  End If
  If Not queryFailed And memberId <> "" Then
    Set rs = RunLookup(conn, MemberLookupSql(ownedMemberId), Array(sessionMemberId))
    If Err.Number <> 0 Then
      queryFailed = True
      Err.Clear
    End If
  End If
  If Not queryFailed And accountId <> "" Then
    Set rs = RunLookup(conn, AccountLookupSql(ownedAccountId), Array(ownedAccountId, sessionMemberId))
    If Err.Number <> 0 Then
      queryFailed = True
      Err.Clear
    End If
  End If
  If Not queryFailed And claimId <> "" Then
    Set rs = RunLookup(conn, ClaimLookupSql(ownedClaimId, claimNote), Array(ownedClaimId, sessionMemberId, LikeContains(claimNote)))
    If Err.Number <> 0 Then
      queryFailed = True
      Err.Clear
    End If
  End If
  If Not queryFailed And q <> "" Then
    Set rs = RunLookup(conn, MemberSearchSql(nameQuery), Array(sessionMemberId, LikeContains(nameQuery)))
    If Err.Number <> 0 Then
      queryFailed = True
      Err.Clear
    End If
  End If
  On Error GoTo 0
  If memberId <> "" Then Call AuditRead(sessionMemberId, "member", memberId, "allow")
  If accountId <> "" Then Call AuditRead(sessionMemberId, "account", accountId, "allow")
  If claimId <> "" Then Call AuditRead(sessionMemberId, "claim", claimId, "allow")
  If q <> "" Then Call AuditRead(sessionMemberId, "search", "-", "allow")
End If

Call RenderStart("Records", "records")
%>
<section class="stack">
  <div>
    <h1>Member, account, and claim records</h1>
    <p class="fine">Look up one of your records by its id.</p>
  </div>
  <form class="card" method="get" action="records.asp">
    <div class="row">
      <label>Member id
        <input type="text" name="memberId" value="<%=HtmlEncode(memberId)%>">
      </label>
      <label>Account id
        <input type="text" name="accountId" value="<%=HtmlEncode(accountId)%>">
      </label>
    </div>
    <div class="row">
      <label>Claim id
        <input type="text" name="claimId" value="<%=HtmlEncode(claimId)%>">
      </label>
      <label>Claim note contains
        <input type="text" name="note" value="<%=HtmlEncode(note)%>">
      </label>
    </div>
    <label>Name search
      <input type="text" name="q" value="<%=HtmlEncode(q)%>">
    </label>
    <button class="primary" type="submit">Open record</button>
  </form>

  <% If q <> "" Then %>
  <p>Search: <%=HtmlEncode(q)%></p>
  <% End If %>

  <% If queryFailed Then %>
  <h2>Query failed</h2>
  <p>The database lookup could not be completed.</p>
  <% End If %>

  <% If Not foundMember Is Nothing Then %>
  <article class="card">
    <h2>Member <%=HtmlEncode(foundMember.getAttribute("id"))%></h2>
    <p>Name: <%=HtmlEncode(NodeText(foundMember, "name"))%></p>
    <p>SSN: <%=HtmlEncode(NodeText(foundMember, "ssn"))%></p>
    <p>Date of birth: <%=HtmlEncode(NodeText(foundMember, "dateOfBirth"))%></p>
    <p>Diagnosis: <%=HtmlEncode(NodeText(foundMember, "diagnosis"))%></p>
    <p>Coverage: <%=HtmlEncode(NodeText(foundMember, "coverage"))%></p>
  </article>
  <% End If %>

  <% If Not foundAccount Is Nothing Then %>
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

  <% If Not foundClaim Is Nothing Then %>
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
