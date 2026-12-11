<%@ Language=VBScript CodePage=65001 %>
<% Option Explicit %>
<!--#include file="includes/helpers.asp"-->
<!--#include file="includes/store.asp"-->
<!--#include file="includes/layout.asp"-->
<%
Dim setupError, ctxError, message, action
Dim formName, formCoverage, formBirth, formPlan, formCustodian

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

formName = NodeText(gMember, "name")
formCoverage = NodeText(gMember, "coverage")
formBirth = NodeText(gMember, "birthYear")
formPlan = NodeText(gMember, "planName")
formCustodian = NodeText(gMember, "custodian")
message = ""

If RequestMethod() = "POST" Then
  action = "" & Request.Form("action")
  If Not ValidCsrf() Then
    message = "The form expired. Refresh the page and try again."
  ElseIf action = "reset" Then
    message = RestoreSampleLedger()
    If message = "" Then
      Call SetFlash("Sample ledger restored for both accounts.", "ok")
      Response.Redirect "default.asp"
    End If
  Else
    formName = CleanText(Request.Form("holderName"), 80)
    formCoverage = Trim("" & Request.Form("coverage"))
    formBirth = Trim("" & Request.Form("birthYear"))
    formPlan = CleanText(Request.Form("planName"), 80)
    formCustodian = CleanText(Request.Form("custodian"), 80)
    message = UpdateMember("" & Session("memberId"), formName, formCoverage, formBirth, formPlan, formCustodian)
    If message = "" Then
      Call SetFlash("Profile saved. Limits now use this coverage and birth year.", "ok")
      Response.Redirect "profile.asp"
    End If
  End If
End If

Call RenderStart("Profile", "profile")
Call RenderFlash()
%>
<section class="stack">
  <div>
    <h1>Account profile</h1>
    <p class="fine">Signed in as <strong><%=HtmlEncode(NodeText(gMember, "username"))%></strong>. Coverage and birth year change the annual limit on the overview. The birth year is used only to decide the age-55 catch-up.</p>
  </div>
  <form class="card" method="post" action="profile.asp">
    <%=CsrfField()%>
    <input type="hidden" name="action" value="save">
    <% If message <> "" And action <> "reset" Then %><p class="form-error" role="alert"><%=HtmlEncode(message)%></p><% End If %>
    <label>Account holder
      <input type="text" name="holderName" maxlength="80" required value="<%=HtmlEncode(formName)%>">
    </label>
    <label>Coverage
      <select name="coverage">
        <option value="self"<%=SelectedAttr(formCoverage, "self")%>>Self-only HDHP</option>
        <option value="family"<%=SelectedAttr(formCoverage, "family")%>>Family HDHP</option>
      </select>
    </label>
    <div class="row">
      <label>Birth year
        <input type="text" name="birthYear" inputmode="numeric" maxlength="4" required value="<%=HtmlEncode(formBirth)%>">
      </label>
      <label>Account opened
        <input type="text" value="<%=HtmlEncode(DisplayDate(NodeText(gAccount, "opened")))%>" readonly>
      </label>
    </div>
    <label>HDHP name
      <input type="text" name="planName" maxlength="80" required value="<%=HtmlEncode(formPlan)%>">
    </label>
    <label>Custodian
      <input type="text" name="custodian" maxlength="80" required value="<%=HtmlEncode(formCustodian)%>">
    </label>
    <p class="fine">With these settings, 2025 room is based on <%=HtmlEncode(MoneyFromCents(AnnualLimitCents(formCoverage, formBirth, "2025")))%> and 2026 on <%=HtmlEncode(MoneyFromCents(AnnualLimitCents(formCoverage, formBirth, "2026")))%>. An unsaved birth year that is not four digits shows a zero limit until it is valid.</p>
    <button class="primary" type="submit">Save profile</button>
  </form>
  <form class="card" method="post" action="profile.asp">
    <%=CsrfField()%>
    <input type="hidden" name="action" value="reset">
    <h2>Restore sample data</h2>
    <% If message <> "" And action = "reset" Then %><p class="form-error" role="alert"><%=HtmlEncode(message)%></p><% End If %>
    <p class="fine">Copies the original ledger back over this site's working file. Maria Santos and James Okonkwo both return to the seeded transactions.</p>
    <button class="quiet" type="submit">Restore sample ledger</button>
  </form>
</section>
<%
Call RenderEnd()
%>
