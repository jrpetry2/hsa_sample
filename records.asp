<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/db.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError
Dim sessionMemberId, ownedAccountId, ownedClaimId
Dim requestedMember, requestedAccount, requestedClaim, requestedNote, requestedQuery
Dim notePattern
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

sessionMemberId = "" & Session("memberId")
ownedAccountId = ""
ownedClaimId = ""
If Not gAccount Is Nothing Then ownedAccountId = "" & gAccount.getAttribute("id")

requestedMember = Trim("" & Request("memberId"))
requestedAccount = Trim("" & Request("accountId"))
requestedClaim = Trim("" & Request("claimId"))
requestedNote = "" & Request("note")
requestedQuery = "" & Request("q")
notePattern = "%" & requestedNote & "%"

Set foundMember = Nothing
Set foundAccount = Nothing
Set foundClaim = Nothing
Set accountHolder = Nothing

If requestedMember <> "" Then
  If requestedMember <> sessionMemberId Or Not SafeId(sessionMemberId) Then
    Response.Status = "404"
    Response.End
  End If
  Set foundMember = MemberNode(gDoc, sessionMemberId)
  If foundMember Is Nothing Then
    Response.Status = "404"
    Response.End
  End If
  If Not AuditRead("member", sessionMemberId) Then
    Response.Status = "500 Internal Server Error"
    Response.End
  End If
End If

If requestedAccount <> "" Then
  If requestedAccount <> ownedAccountId Or Not SafeId(ownedAccountId) Then
    Response.Status = "404"
    Response.End
  End If
  Set foundAccount = gAccount
  Set accountHolder = gMember
  If Not AuditRead("account", ownedAccountId) Then
    Response.Status = "500 Internal Server Error"
    Response.End
  End If
End If

If requestedClaim <> "" Then
  Set foundClaim = ClaimForMember(gDoc, sessionMemberId, requestedClaim)
  If foundClaim Is Nothing Then
    Response.Status = "404"
    Response.End
  End If
  ownedClaimId = "" & foundClaim.getAttribute("id")
  If Not AuditRead("claim", ownedClaimId) Then
    Response.Status = "500 Internal Server Error"
    Response.End
  End If
  If requestedNote <> "" Then
    If InStr(1, NodeText(foundClaim, "note"), requestedNote, vbTextCompare) = 0 Then
      Set foundClaim = Nothing
    End If
  End If
End If

If requestedQuery <> "" And foundMember Is Nothing Then
  Set foundMember = MemberNode(gDoc, sessionMemberId)
  If foundMember Is Nothing Then
    Response.Status = "404"
    Response.End
  ElseIf InStr(1, NodeText(foundMember, "name"), requestedQuery, vbTextCompare) = 0 Then
    Set foundMember = Nothing
  Else
    If Not AuditRead("member", sessionMemberId) Then
      Response.Status = "500 Internal Server Error"
      Response.End
    End If
  End If
End If

If (Not foundMember Is Nothing) Or (Not foundAccount Is Nothing) Or (Not foundClaim Is Nothing) Then
  On Error Resume Next
  Set conn = OpenHsaConnection()
  If (Err.Number = 0) And (Not foundMember Is Nothing) Then Set rs = QueryMember(conn, sessionMemberId)
  If (Err.Number = 0) And (Not foundAccount Is Nothing) Then Set rs = QueryAccount(conn, ownedAccountId, sessionMemberId)
  If (Err.Number = 0) And (Not foundClaim Is Nothing) Then Set rs = QueryClaim(conn, ownedClaimId, sessionMemberId, notePattern)
  Err.Clear
  On Error GoTo 0
End If

Call RenderStart("Records", "records")
%>
<section class="stack">
  <div>
    <h1>Member, account, and claim records</h1>
    <p class="fine">Look up a record by its id. Sample ids: members m1 and m2, accounts a1 and a2, claims c1 and c2.</p>
  </div>
  <form class="card" method="get" action="records.asp">
    <div class="row">
      <label>Member id
        <input type="text" name="memberId" value="<%=HtmlEncode(requestedMember)%>">
      </label>
      <label>Account id
        <input type="text" name="accountId" value="<%=HtmlEncode(requestedAccount)%>">
      </label>
    </div>
    <div class="row">
      <label>Claim id
        <input type="text" name="claimId" value="<%=HtmlEncode(requestedClaim)%>">
      </label>
      <label>Claim note contains
        <input type="text" name="note" value="<%=HtmlEncode(requestedNote)%>">
      </label>
    </div>
    <label>Name search
      <input type="text" name="q" value="<%=HtmlEncode(requestedQuery)%>">
    </label>
    <button class="primary" type="submit">Open record</button>
  </form>

  <% If requestedQuery <> "" Then %>
  <p>Search: <%=HtmlEncode(requestedQuery)%></p>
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
    <p><%=HtmlEncode(requestedNote)%></p>
  </article>
  <% End If %>
</section>
<%
Call RenderEnd()
%>
