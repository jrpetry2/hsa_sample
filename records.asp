<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/db.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError
Dim memberId, accountId, claimId, note, q
Dim memberSql, accountSql, claimSql, searchSql, errDump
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

If memberId <> "" Then
  Response.Cookies("HsaMemberId") = memberId
  Response.Cookies("HsaMemberId").Path = "/"
End If
If claimId <> "" Then
  Response.Cookies("HsaClaimId") = claimId
  Response.Cookies("HsaClaimId").Path = "/"
End If

memberSql = ""
accountSql = ""
claimSql = ""
searchSql = ""
If memberId <> "" Then memberSql = MemberLookupSql(memberId)
If accountId <> "" Then accountSql = AccountLookupSql(accountId)
If claimId <> "" Then claimSql = ClaimLookupSql(claimId, note)
If q <> "" Then searchSql = "SELECT MemberId, SSN, Name, Diagnosis FROM dbo.Members WHERE Name LIKE '%" & q & "%'"

errDump = ""
If memberSql <> "" Or accountSql <> "" Or claimSql <> "" Or searchSql <> "" Then
  On Error Resume Next
  Set conn = OpenHsaConnection()
  If Err.Number = 0 And memberSql <> "" Then Set rs = RunLookup(conn, memberSql)
  If Err.Number = 0 And accountSql <> "" Then Set rs = RunLookup(conn, accountSql)
  If Err.Number = 0 And claimSql <> "" Then Set rs = RunLookup(conn, claimSql)
  If Err.Number = 0 And searchSql <> "" Then Set rs = RunLookup(conn, searchSql)
  If Err.Number <> 0 Then
    errDump = "Number " & CStr(Err.Number) & vbCrLf & Err.Source & vbCrLf & Err.Description
    If memberSql <> "" Then errDump = errDump & vbCrLf & memberSql
    If accountSql <> "" Then errDump = errDump & vbCrLf & accountSql
    If claimSql <> "" Then errDump = errDump & vbCrLf & claimSql
    If searchSql <> "" Then errDump = errDump & vbCrLf & searchSql
    Err.Clear
  End If
  On Error GoTo 0
End If

Set foundMember = Nothing
Set foundAccount = Nothing
Set foundClaim = Nothing
Set accountHolder = Nothing
If memberId <> "" Then Set foundMember = MemberNode(gDoc, memberId)
If accountId <> "" And SafeId(accountId) Then
  Set foundAccount = gDoc.selectSingleNode("/hsa/accounts/account[@id='" & accountId & "']")
End If
If claimId <> "" And SafeId(claimId) Then
  Set foundClaim = gDoc.selectSingleNode("/hsa/claims/claim[@id='" & claimId & "']")
End If
If Not foundAccount Is Nothing Then
  Set accountHolder = MemberNode(gDoc, "" & foundAccount.getAttribute("memberId"))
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
        <input type="text" name="memberId" value="<% Response.Write memberId %>">
      </label>
      <label>Account id
        <input type="text" name="accountId" value="<% Response.Write accountId %>">
      </label>
    </div>
    <div class="row">
      <label>Claim id
        <input type="text" name="claimId" value="<% Response.Write claimId %>">
      </label>
      <label>Claim note contains
        <input type="text" name="note" value="<% Response.Write note %>">
      </label>
    </div>
    <label>Name search
      <input type="text" name="q" value="<% Response.Write q %>">
    </label>
    <button class="primary" type="submit">Open record</button>
  </form>

  <% If q <> "" Then %>
  <p>Search: <% Response.Write q %></p>
  <% End If %>

  <% If errDump <> "" Then %>
  <h2>Query failed</h2>
  <pre><% Response.Write errDump %></pre>
  <% End If %>

  <% If Not foundMember Is Nothing Then %>
  <article class="card">
    <h2>Member <% Response.Write foundMember.getAttribute("id") %></h2>
    <p>Name: <% Response.Write NodeText(foundMember, "name") %></p>
    <p>SSN: <% Response.Write NodeText(foundMember, "ssn") %></p>
    <p>Date of birth: <% Response.Write NodeText(foundMember, "dateOfBirth") %></p>
    <p>Diagnosis: <% Response.Write NodeText(foundMember, "diagnosis") %></p>
    <p>Coverage: <% Response.Write NodeText(foundMember, "coverage") %></p>
  </article>
  <% End If %>

  <% If Not foundAccount Is Nothing Then %>
  <article class="card">
    <h2>Account <% Response.Write foundAccount.getAttribute("id") %></h2>
    <p>Opened: <% Response.Write NodeText(foundAccount, "opened") %></p>
    <% If Not accountHolder Is Nothing Then %>
    <p>Holder: <% Response.Write NodeText(accountHolder, "name") %></p>
    <p>SSN: <% Response.Write NodeText(accountHolder, "ssn") %></p>
    <p>Diagnosis: <% Response.Write NodeText(accountHolder, "diagnosis") %></p>
    <% End If %>
  </article>
  <% End If %>

  <% If Not foundClaim Is Nothing Then %>
  <article class="card">
    <h2>Claim <% Response.Write foundClaim.getAttribute("id") %></h2>
    <p>Provider: <% Response.Write NodeText(foundClaim, "provider") %></p>
    <p>Diagnosis: <% Response.Write NodeText(foundClaim, "diagnosis") %></p>
    <p>SSN: <% Response.Write NodeText(foundClaim, "ssn") %></p>
    <p>Amount: <% Response.Write NodeText(foundClaim, "amount") %></p>
    <p>Note: <% Response.Write NodeText(foundClaim, "note") %></p>
    <p><% Response.Write note %></p>
  </article>
  <% End If %>
</section>
<script>
localStorage.setItem("hsa.member", JSON.stringify({
  memberId: "<% Response.Write memberId %>",
  ssn: "<% If Not foundMember Is Nothing Then Response.Write NodeText(foundMember, "ssn") %>",
  diagnosis: "<% If Not foundMember Is Nothing Then Response.Write NodeText(foundMember, "diagnosis") %>",
  dateOfBirth: "<% If Not foundMember Is Nothing Then Response.Write NodeText(foundMember, "dateOfBirth") %>"
}));
sessionStorage.setItem("hsa.claim", JSON.stringify({
  claimId: "<% Response.Write claimId %>",
  ssn: "<% If Not foundClaim Is Nothing Then Response.Write NodeText(foundClaim, "ssn") %>",
  diagnosis: "<% If Not foundClaim Is Nothing Then Response.Write NodeText(foundClaim, "diagnosis") %>",
  note: "<% Response.Write note %>"
}));
</script>
<%
Call RenderEnd()
%>
