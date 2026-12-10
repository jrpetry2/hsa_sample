<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim message
Call PrepareResponse()
message = ""
If RequestMethod() = "POST" Then
  If ValidCsrf() Then
    Session.Abandon
    Response.Redirect "login.asp"
  Else
    message = "The form expired. Use the button below to sign out."
  End If
ElseIf RequestMethod() <> "GET" Then
  Response.Status = "405 Method Not Allowed"
  Response.End
End If
%>
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Sign out · HSA Sample</title>
  <link rel="icon" href="favicon.svg" type="image/svg+xml">
  <link rel="stylesheet" href="css/site.css">
</head>
<body class="guest">
  <main class="card">
    <p class="eyebrow">HSA Sample</p>
    <h1>Sign out</h1>
    <% If message <> "" Then %><p class="form-error" role="alert"><%=HtmlEncode(message)%></p><% End If %>
    <p>This ends the sample session on this browser.</p>
    <form method="post" action="logout.asp">
      <%=CsrfField()%>
      <button class="primary" type="submit">Sign out</button>
    </form>
  </main>
</body>
</html>
