<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError, accountId, yearFilter, kindFilter, balanceCents

Call PrepareResponse()
If RequestMethod() <> "GET" Then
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

accountId = "" & gAccount.getAttribute("id")
yearFilter = "" & Request.QueryString("year")
If yearFilter <> "2025" And yearFilter <> "2026" Then yearFilter = "all"
kindFilter = "" & Request.QueryString("kind")
If kindFilter <> "contribution" And kindFilter <> "distribution" Then kindFilter = "all"
balanceCents = CashBalanceCents(gDoc, accountId)

Call RenderStart("Ledger", "ledger")
Call RenderFlash()
%>
<section class="panel">
  <h2>Ledger</h2>
  <p class="fine">Cash balance <%=HtmlEncode(MoneyFromCents(balanceCents))%>. The balance column is the cash after that row, including transactions hidden by the filter.</p>
  <form class="filters" method="get" action="ledger.asp">
    <label>Tax year
      <select name="year">
        <option value="all"<%=SelectedAttr(yearFilter, "all")%>>All years</option>
        <option value="2025"<%=SelectedAttr(yearFilter, "2025")%>>2025</option>
        <option value="2026"<%=SelectedAttr(yearFilter, "2026")%>>2026</option>
      </select>
    </label>
    <label>Type
      <select name="kind">
        <option value="all"<%=SelectedAttr(kindFilter, "all")%>>All activity</option>
        <option value="contribution"<%=SelectedAttr(kindFilter, "contribution")%>>Contributions</option>
        <option value="distribution"<%=SelectedAttr(kindFilter, "distribution")%>>Distributions</option>
      </select>
    </label>
    <button class="primary" type="submit">Apply</button>
  </form>
  <% Call RenderTxnTable(gDoc, accountId, yearFilter, kindFilter, 0) %>
</section>
<%
Call RenderEnd()
%>
