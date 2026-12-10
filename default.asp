<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError, yearVal, accountId, coverage, birthYear
Dim limitCents, usedCents, roomCents, balanceCents, medicalCents
Dim employeeCents, employerCents, pct, opened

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

yearVal = "" & Request.QueryString("year")
If Not IsSupportedYear(yearVal) Then yearVal = DefaultYear()
accountId = "" & gAccount.getAttribute("id")
coverage = NodeText(gMember, "coverage")
birthYear = NodeText(gMember, "birthYear")
limitCents = AnnualLimitCents(coverage, birthYear, yearVal)
usedCents = UsedContributionCents(gDoc, accountId, yearVal)
roomCents = limitCents - usedCents
If roomCents < 0 Then roomCents = 0
balanceCents = CashBalanceCents(gDoc, accountId)
medicalCents = SumCents(gDoc, accountId, yearVal, "distribution", "medical")
employeeCents = SumCents(gDoc, accountId, yearVal, "contribution", "employee")
employerCents = SumCents(gDoc, accountId, yearVal, "contribution", "employer")
pct = PercentOf(usedCents, limitCents)
opened = NodeText(gAccount, "opened")

Call RenderStart("Overview", "home")
Call RenderFlash()
%>
<p class="years">
  <a href="default.asp?year=2025"<% If yearVal = "2025" Then %> class="is-on"<% End If %>>2025</a>
  <a href="default.asp?year=2026"<% If yearVal = "2026" Then %> class="is-on"<% End If %>>2026</a>
</p>
<section class="overview">
  <article class="hero">
    <p class="eyebrow">Cash balance</p>
    <p class="balance"><%=HtmlEncode(MoneyFromCents(balanceCents))%></p>
    <p class="fine">Every year combined. Opened <%=HtmlEncode(DisplayDate(opened))%> at <%=HtmlEncode(NodeText(gMember, "custodian"))%>.</p>
  </article>
  <article class="stat">
    <p class="label">Counted toward <%=HtmlEncode(yearVal)%></p>
    <p class="figure"><%=HtmlEncode(MoneyFromCents(usedCents))%></p>
    <p class="fine">of <%=HtmlEncode(MoneyFromCents(limitCents))%></p>
    <div class="meter<% If usedCents > limitCents Then %> over<% End If %>" role="img" aria-label="<%=pct%> percent of the <%=HtmlEncode(yearVal)%> limit used">
      <span style="width:<%=pct%>%"></span>
    </div>
  </article>
  <article class="stat">
    <p class="label">Room left in <%=HtmlEncode(yearVal)%></p>
    <p class="figure"><%=HtmlEncode(MoneyFromCents(roomCents))%></p>
    <p class="fine">Employee <%=HtmlEncode(MoneyFromCents(employeeCents))%> · Employer <%=HtmlEncode(MoneyFromCents(employerCents))%></p>
    <% If CatchUpApplies(birthYear, yearVal) Then %>
    <p class="fine">Includes the $1,000 catch-up contribution.</p>
    <% Else %>
    <p class="fine">Catch-up starts the year the holder turns 55.</p>
    <% End If %>
  </article>
</section>
<section class="panel">
  <h2>Recent activity</h2>
  <p class="fine">Medical distributions recorded for <%=HtmlEncode(yearVal)%>: <%=HtmlEncode(MoneyFromCents(medicalCents))%>.</p>
  <% Call RenderTxnTable(gDoc, accountId, "all", "all", 5) %>
</section>
<%
Call RenderEnd()
%>
