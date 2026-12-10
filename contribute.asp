<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError, message, accountId, coverage, birthYear
Dim formDate, formAmount, formYear, formSource, formNote, cents
Dim room2025, room2026, limit2025, limit2026, used, shownRoom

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

accountId = "" & gAccount.getAttribute("id")
coverage = NodeText(gMember, "coverage")
birthYear = NodeText(gMember, "birthYear")
formDate = TodayIso()
formAmount = ""
formYear = DefaultYear()
formSource = "employee"
formNote = ""
message = ""
cents = 0

If RequestMethod() = "POST" Then
  formDate = Trim("" & Request.Form("txnDate"))
  formAmount = Trim("" & Request.Form("amount"))
  formYear = Trim("" & Request.Form("taxYear"))
  formSource = Trim("" & Request.Form("source"))
  formNote = CleanText(Request.Form("note"), 200)
  If Not ValidCsrf() Then
    message = "The form expired. Refresh the page and try again."
  ElseIf Not ParseMoneyCents(formAmount, cents) Then
    message = "Enter an amount greater than zero, up to $100,000.00, with at most two decimal places."
  Else
    message = AddContribution("" & Session("memberId"), formDate, cents, formYear, formSource, formNote)
    If message = "" Then
      Call SetFlash("Contribution of " & MoneyFromCents(cents) & " recorded for " & formYear & ".", "ok")
      Response.Redirect "default.asp?year=" & formYear
    End If
  End If
End If

limit2025 = AnnualLimitCents(coverage, birthYear, "2025")
limit2026 = AnnualLimitCents(coverage, birthYear, "2026")
used = UsedContributionCents(gDoc, accountId, "2025")
room2025 = limit2025 - used
If room2025 < 0 Then room2025 = 0
used = UsedContributionCents(gDoc, accountId, "2026")
room2026 = limit2026 - used
If room2026 < 0 Then room2026 = 0
If formYear = "2025" Then
  shownRoom = room2025
Else
  shownRoom = room2026
End If

Call RenderStart("Contribution", "contribute")
Call RenderFlash()
%>
<section class="stack">
  <div>
    <h1>Record a contribution</h1>
    <p class="fine">Employee, employer, and other-person deposits count toward the annual limit. A rollover or trustee-to-trustee transfer increases the cash balance and does not use that room.</p>
  </div>
  <form class="card" method="post" action="contribute.asp">
    <%=CsrfField()%>
    <% If message <> "" Then %><p class="form-error" role="alert"><%=HtmlEncode(message)%></p><% End If %>
    <div class="row">
      <label>Date
        <input type="date" name="txnDate" required min="2004-01-01" value="<%=HtmlEncode(formDate)%>">
      </label>
      <label>Amount
        <input type="text" name="amount" inputmode="decimal" maxlength="16" required autocomplete="off" placeholder="200.00" value="<%=HtmlEncode(formAmount)%>">
      </label>
    </div>
    <div class="row">
      <label>Tax year
        <select name="taxYear" id="taxYear">
          <option value="2025"<%=SelectedAttr(formYear, "2025")%>>2025</option>
          <option value="2026"<%=SelectedAttr(formYear, "2026")%>>2026</option>
        </select>
      </label>
      <label>Source
        <select name="source">
          <option value="employee"<%=SelectedAttr(formSource, "employee")%>>Employee</option>
          <option value="employer"<%=SelectedAttr(formSource, "employer")%>>Employer</option>
          <option value="other"<%=SelectedAttr(formSource, "other")%>>Other person</option>
          <option value="rollover"<%=SelectedAttr(formSource, "rollover")%>>Rollover</option>
          <option value="transfer"<%=SelectedAttr(formSource, "transfer")%>>Trustee transfer</option>
        </select>
      </label>
    </div>
    <p class="hint" id="room-note">Room left in <span id="room-year"><%=HtmlEncode(formYear)%></span>: <strong id="room-value"><%=HtmlEncode(MoneyFromCents(shownRoom))%></strong>. A prior-year contribution can be recorded until the filing deadline, which is often in the following April.</p>
    <label>Note
      <input type="text" name="note" maxlength="200" value="<%=HtmlEncode(formNote)%>">
    </label>
    <button class="primary" type="submit">Record contribution</button>
  </form>
</section>
<script>
(function () {
  var rooms = {"2025": "<%=MoneyFromCents(room2025)%>", "2026": "<%=MoneyFromCents(room2026)%>"};
  var year = document.getElementById("taxYear");
  var label = document.getElementById("room-year");
  var value = document.getElementById("room-value");
  function sync() {
    label.textContent = year.value;
    value.textContent = rooms[year.value] || "";
  }
  year.addEventListener("change", sync);
})();
</script>
<%
Call RenderEnd()
%>
