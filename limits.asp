<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError, coverage, birthYear
Dim limit2025, limit2026, age2025, age2026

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

coverage = NodeText(gMember, "coverage")
birthYear = NodeText(gMember, "birthYear")
limit2025 = AnnualLimitCents(coverage, birthYear, "2025")
limit2026 = AnnualLimitCents(coverage, birthYear, "2026")
age2025 = CLng(2025) - CLng(birthYear)
age2026 = CLng(2026) - CLng(birthYear)

Call RenderStart("Limits", "limits")
%>
<section class="stack wide-copy">
  <div>
    <h1>Annual limits</h1>
    <p>The figures below are the full-year HSA limits from IRS Rev. Proc. 2024-25 (2025) and Rev. Proc. 2025-19 (2026), plus the $1,000 additional contribution when the account holder is 55 or older at year-end. Age at year-end is the tax year minus the birth year.</p>
  </div>
  <div class="split">
    <article>
      <h3>2025</h3>
      <p><%=HtmlEncode(MoneyFromCents(limit2025))%></p>
      <p class="fine"><%=HtmlEncode(CoverageLabel(coverage))%>. Age at year-end: <%=age2025%>.</p>
    </article>
    <article>
      <h3>2026</h3>
      <p><%=HtmlEncode(MoneyFromCents(limit2026))%></p>
      <p class="fine"><%=HtmlEncode(CoverageLabel(coverage))%>. Age at year-end: <%=age2026%>.</p>
    </article>
  </div>
  <div class="card">
    <h2>IRS amounts coded into this sample</h2>
    <table class="limit-table">
      <thead>
        <tr>
          <th scope="col">Year</th>
          <th scope="col">Self-only contribution</th>
          <th scope="col">Family contribution</th>
          <th scope="col">HDHP minimum deductible</th>
          <th scope="col">HDHP out-of-pocket maximum</th>
        </tr>
      </thead>
      <tbody>
        <tr>
          <th scope="row">2025</th>
          <td>$4,300</td>
          <td>$8,550</td>
          <td>$1,650 / $3,300</td>
          <td>$8,300 / $16,600</td>
        </tr>
        <tr>
          <th scope="row">2026</th>
          <td>$4,400</td>
          <td>$8,750</td>
          <td>$1,700 / $3,400</td>
          <td>$8,500 / $17,000</td>
        </tr>
      </tbody>
    </table>
    <p class="fine">The deductible and out-of-pocket columns are the HDHP thresholds for self-only, then family. They describe the health plan. They are not amounts this ledger moves.</p>
    <p class="fine">Sources: <a href="https://www.irs.gov/pub/irs-drop/rp-24-25.pdf">Rev. Proc. 2024-25</a>, <a href="https://www.irs.gov/pub/irs-drop/rp-25-19.pdf">Rev. Proc. 2025-19</a>, and the <a href="https://www.irs.gov/instructions/i8889">Form 8889 instructions</a> for the additional $1,000.</p>
  </div>
  <div class="card">
    <h2>What the ledger enforces</h2>
    <ul>
      <li>Employee, employer, and other-person contributions share one annual limit.</li>
      <li>Rollovers and trustee-to-trustee transfers change the cash balance and do not use that limit.</li>
      <li>Removing an excess contribution gives the room back for the tax year you pick and reduces cash.</li>
      <li>A distribution cannot exceed the cash in the account.</li>
      <li>The $1,000 catch-up applies when age at year-end is 55 or older. It belongs to this account holder, not to a spouse.</li>
    </ul>
    <h2>What a real return still has to handle</h2>
    <div class="callout">
      <p>This sample uses the full annual limit for the coverage saved on the profile. It does not prorate by month, track the last-month rule or its testing period, split a family limit across two spouses, reduce the limit for Medicare months, or compute earnings that must be withdrawn with an excess contribution. Family coverage here assigns the entire family maximum to the signed-in holder.</p>
    </div>
  </div>
</section>
<%
Call RenderEnd()
%>
