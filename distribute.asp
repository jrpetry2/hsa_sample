<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError, message, accountId, balanceCents, cents
Dim formDate, formAmount, formYear, formReason, formCategory, formQualified, formProvider, formNote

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
balanceCents = CashBalanceCents(gDoc, accountId)
formDate = TodayIso()
formAmount = ""
formYear = DefaultYear()
formReason = "medical"
formCategory = "medical"
formQualified = "yes"
formProvider = ""
formNote = ""
message = ""
cents = 0

If RequestMethod() = "POST" Then
  formDate = Trim("" & Request.Form("txnDate"))
  formAmount = Trim("" & Request.Form("amount"))
  formYear = Trim("" & Request.Form("taxYear"))
  formReason = Trim("" & Request.Form("reason"))
  formCategory = Trim("" & Request.Form("category"))
  formQualified = Trim("" & Request.Form("qualified"))
  formProvider = CleanText(Request.Form("provider"), 80)
  formNote = CleanText(Request.Form("note"), 200)
  If Not ValidCsrf() Then
    message = "The form expired. Refresh the page and try again."
  ElseIf Not ParseMoneyCents(formAmount, cents) Then
    message = "Enter an amount greater than zero, up to $100,000.00, with at most two decimal places."
  Else
    message = AddDistribution("" & Session("memberId"), formDate, cents, formYear, formReason, formCategory, formQualified, formProvider, formNote)
    If message = "" Then
      Call SetFlash("Distribution of " & MoneyFromCents(cents) & " recorded.", "ok")
      Response.Redirect "ledger.asp"
    End If
  End If
End If

Call RenderStart("Distribution", "distribute")
Call RenderFlash()
%>
<section class="stack">
  <div>
    <h1>Record a distribution</h1>
    <p class="fine">Cash available: <%=HtmlEncode(MoneyFromCents(balanceCents))%>. A distribution cannot exceed the cash balance. A non-qualified distribution is generally included in income and, before age 65, subject to an extra 20% tax. This sample records that flag and does not file a return.</p>
  </div>
  <form class="card" method="post" action="distribute.asp">
    <%=CsrfField()%>
    <% If message <> "" Then %><p class="form-error" role="alert"><%=HtmlEncode(message)%></p><% End If %>
    <fieldset>
      <legend>Reason</legend>
      <label class="choice"><input type="radio" name="reason" value="medical"<%=CheckedAttr(formReason, "medical")%>> Qualified or non-qualified medical expense</label>
      <label class="choice"><input type="radio" name="reason" value="excess_removal"<%=CheckedAttr(formReason, "excess_removal")%>> Remove an excess contribution</label>
      <label class="choice"><input type="radio" name="reason" value="rollover_out"<%=CheckedAttr(formReason, "rollover_out")%>> Rollover or trustee transfer out</label>
    </fieldset>
    <div class="row">
      <label>Date
        <input type="date" id="txnDate" name="txnDate" required min="2004-01-01" value="<%=HtmlEncode(formDate)%>">
      </label>
      <label>Amount
        <input type="text" name="amount" inputmode="decimal" maxlength="16" required autocomplete="off" placeholder="42.18" value="<%=HtmlEncode(formAmount)%>">
      </label>
    </div>
    <label>Tax year
      <select name="taxYear" id="taxYear">
        <option value="2025"<%=SelectedAttr(formYear, "2025")%>>2025</option>
        <option value="2026"<%=SelectedAttr(formYear, "2026")%>>2026</option>
      </select>
    </label>
    <p class="hint" id="year-help">For a medical expense or a transfer out, use the calendar year of the date. For an excess removal, use the tax year of the contribution being returned.</p>
    <div id="medical-fields">
      <div class="row">
        <label>Category
          <select name="category">
            <option value="medical"<%=SelectedAttr(formCategory, "medical")%>>Medical care</option>
            <option value="dental"<%=SelectedAttr(formCategory, "dental")%>>Dental</option>
            <option value="vision"<%=SelectedAttr(formCategory, "vision")%>>Vision</option>
            <option value="prescription"<%=SelectedAttr(formCategory, "prescription")%>>Prescription</option>
            <option value="otc"<%=SelectedAttr(formCategory, "otc")%>>Over-the-counter</option>
            <option value="premium"<%=SelectedAttr(formCategory, "premium")%>>Qualified premium</option>
            <option value="other"<%=SelectedAttr(formCategory, "other")%>>Other qualified expense</option>
          </select>
        </label>
        <label>Provider or merchant
          <input type="text" name="provider" maxlength="80" value="<%=HtmlEncode(formProvider)%>">
        </label>
      </div>
      <fieldset>
        <legend>Qualified expense</legend>
        <label class="choice"><input type="radio" name="qualified" value="yes"<%=CheckedAttr(formQualified, "yes")%>> Yes</label>
        <label class="choice"><input type="radio" name="qualified" value="no"<%=CheckedAttr(formQualified, "no")%>> No, non-qualified</label>
      </fieldset>
    </div>
    <label>Note
      <input type="text" name="note" maxlength="200" value="<%=HtmlEncode(formNote)%>">
    </label>
    <button class="primary" type="submit">Record distribution</button>
  </form>
</section>
<script>
(function () {
  var radios = document.querySelectorAll('input[name="reason"]');
  var box = document.getElementById("medical-fields");
  var help = document.getElementById("year-help");
  function selected() {
    var i, value = "medical";
    for (i = 0; i < radios.length; i++) if (radios[i].checked) value = radios[i].value;
    return value;
  }
  function sync() {
    var value = selected();
    box.hidden = value !== "medical";
    if (value === "excess_removal") {
      help.textContent = "Pick the tax year of the excess contribution. This sample does not calculate earnings that must leave with an excess contribution.";
    } else {
      help.textContent = "For a medical expense or a transfer out, use the calendar year of the date.";
    }
  }
  var i;
  for (i = 0; i < radios.length; i++) radios[i].addEventListener("change", sync);
  sync();
})();
</script>
<%
Call RenderEnd()
%>
