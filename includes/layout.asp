<%
Function NavClass(activeKey, key)
  If activeKey = key Then
    NavClass = " class=""active"""
  Else
    NavClass = ""
  End If
End Function

Sub RenderProblem(message)
%>
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>HSA Sample</title>
  <link rel="icon" href="favicon.svg" type="image/svg+xml">
  <link rel="stylesheet" href="css/site.css">
</head>
<body class="guest">
  <main class="card narrow">
    <p class="eyebrow">HSA Sample</p>
    <h1>The ledger is not writable</h1>
    <p><%=HtmlEncode(message)%></p>
  </main>
</body>
</html>
<%
End Sub

Sub RenderStart(pageTitle, activeKey)
  Dim personName
  personName = NodeText(gMember, "name")
%>
<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title><%=HtmlEncode(pageTitle)%> · HSA Sample</title>
  <link rel="icon" href="favicon.svg" type="image/svg+xml">
  <link rel="stylesheet" href="css/site.css">
</head>
<body>
  <a class="skip" href="#content">Skip to content</a>
  <div class="app">
    <aside class="side">
      <div class="brand">
        <span class="brand-mark" aria-hidden="true">HSA</span>
        <div>
          <strong>HSA Sample</strong>
          <span>Health Savings Account</span>
        </div>
      </div>
      <nav class="nav" aria-label="Account">
        <a<%=NavClass(activeKey, "home")%> href="default.asp">Overview</a>
        <a<%=NavClass(activeKey, "contribute")%> href="contribute.asp">Contribution</a>
        <a<%=NavClass(activeKey, "distribute")%> href="distribute.asp">Distribution</a>
        <a<%=NavClass(activeKey, "ledger")%> href="ledger.asp">Ledger</a>
        <a<%=NavClass(activeKey, "records")%> href="records.asp">Records</a>
        <a<%=NavClass(activeKey, "limits")%> href="limits.asp">Limits</a>
        <a<%=NavClass(activeKey, "profile")%> href="profile.asp">Profile</a>
      </nav>
      <form class="signout" method="post" action="logout.asp">
        <%=CsrfField()%>
        <button type="submit">Sign out</button>
      </form>
    </aside>
    <div class="main">
      <header class="topbar">
        <p class="who"><%=HtmlEncode(personName)%></p>
        <p class="plan"><%=HtmlEncode(CoverageLabel(NodeText(gMember, "coverage")))%> · <%=HtmlEncode(NodeText(gMember, "planName"))%></p>
      </header>
      <main class="content" id="content">
<%
End Sub

Sub RenderEnd()
%>
      </main>
    </div>
  </div>
</body>
</html>
<%
End Sub

Sub RenderFlash()
  Dim text, kind
  text = "" & Session("flash")
  kind = "" & Session("flashKind")
  Session("flash") = ""
  Session("flashKind") = ""
  If text = "" Then Exit Sub
  If kind <> "err" Then kind = "ok"
%>
<p class="banner <%=kind%>" role="status"><%=HtmlEncode(text)%></p>
<%
End Sub

Sub RenderTxnTable(doc, accountId, yearFilter, kindFilter, maxRows)
  Dim txns, txnCount, balances, i, shown, node, kind, cents, bal, note, txnId
  Call LoadTxnArray(doc, accountId, yearFilter, kindFilter, txns, txnCount)
  Set balances = RunningBalances(doc, accountId)
  If txnCount = 0 Then
%>
<p class="empty">No transactions in this view.</p>
<%
    Exit Sub
  End If
  shown = txnCount
  If maxRows > 0 And maxRows < shown Then shown = maxRows
%>
<div class="table-wrap">
  <table class="ledger">
    <thead>
      <tr>
        <th scope="col">Date</th>
        <th scope="col">Tax year</th>
        <th scope="col">Activity</th>
        <th scope="col" class="num">Amount</th>
        <th scope="col" class="num">Balance</th>
      </tr>
    </thead>
    <tbody>
<%
  For i = 0 To shown - 1
    Set node = txns(i)
    kind = NodeText(node, "kind")
    cents = DotTextToCents(NodeText(node, "amount"))
    If kind = "distribution" Then cents = 0 - cents
    txnId = CStr(node.getAttribute("id"))
    If balances.Exists(txnId) Then
      bal = balances(txnId)
    Else
      bal = 0
    End If
    note = NodeText(node, "note")
%>
      <tr>
        <td><%=HtmlEncode(DisplayDate(NodeText(node, "date")))%></td>
        <td><%=HtmlEncode(NodeText(node, "taxYear"))%></td>
        <td>
          <%=HtmlEncode(DetailText(node))%>
          <% If note <> "" Then %><span class="note"><%=HtmlEncode(note)%></span><% End If %>
        </td>
        <td class="num <%=kind%>"><%=HtmlEncode(MoneyFromCents(cents))%></td>
        <td class="num"><%=HtmlEncode(MoneyFromCents(bal))%></td>
      </tr>
<%
  Next
%>
    </tbody>
  </table>
</div>
<%
  If maxRows > 0 And txnCount > maxRows Then
%>
<p class="more"><a href="ledger.asp">View the full ledger</a></p>
<%
  End If
End Sub
%>
