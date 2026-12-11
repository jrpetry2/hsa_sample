<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, message, username, password, storedPassword, doc, member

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

If RequestMethod() = "GET" And SafeId(Session("memberId")) Then
  Response.Redirect "default.asp"
End If

message = ""
username = ""
If RequestMethod() = "POST" Then
  username = LCase(CleanText(Request.Form("username"), 40))
  password = "" & Request.Form("password")
  If Not ValidCsrf() Then
    message = "The form expired. Refresh the page and try again."
  Else
    Set doc = LoadDoc()
    If doc Is Nothing Then
      message = "The ledger file could not be read."
    ElseIf Len(password) = 0 Or Len(password) > 100 Then
      message = "Those credentials do not match a sample account."
    Else
      Set member = FindMemberByUsername(doc, username)
      If member Is Nothing Then
        message = "Those credentials do not match a sample account."
      Else
        storedPassword = NodeText(member, "password")
        If StrComp(storedPassword, password, vbBinaryCompare) <> 0 Then
          message = "Those credentials do not match a sample account."
        Else
          Session("memberId") = "" & member.getAttribute("id")
          Session("csrf") = ""
          Call EnsureCsrf()
          Response.Redirect "default.asp"
        End If
      End If
    End If
  End If
End If
%>
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Sign in · HSA Sample</title>
  <link rel="icon" href="favicon.svg" type="image/svg+xml">
  <link rel="stylesheet" href="css/site.css">
</head>
<body class="guest">
  <main class="card">
    <p class="eyebrow">HSA Sample</p>
    <h1>Sign in to the sample HSA</h1>
    <p>A local ledger for contributions, qualified distributions, and the annual IRS limit. Nothing here is a bank, a custodian, or tax advice.</p>
    <% If message <> "" Then %><p class="form-error" role="alert"><%=HtmlEncode(message)%></p><% End If %>
    <form method="post" action="login.asp">
      <%=CsrfField()%>
      <label>Username
        <input type="text" name="username" maxlength="40" autocomplete="username" required value="<%=HtmlEncode(username)%>">
      </label>
      <label>Password
        <input type="password" name="password" maxlength="100" autocomplete="current-password" required>
      </label>
      <button class="primary" type="submit">Sign in</button>
    </form>
    <ul class="demos">
      <li>Maria Santos, self-only HDHP<br><code>maria.santos</code> / <code>demo</code></li>
      <li>James Okonkwo, family HDHP, age 55 catch-up<br><code>james.okonkwo</code> / <code>demo</code></li>
    </ul>
  </main>
</body>
</html>
