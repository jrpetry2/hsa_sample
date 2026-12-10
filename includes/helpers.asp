<%
' Shared helpers. Money is stored and compared in cents so the ledger
' does not depend on the Windows decimal separator.

Dim gDoc, gMember, gAccount

Sub PrepareResponse()
  Response.Buffer = True
  Response.CodePage = 65001
  Response.Charset = "UTF-8"
  Response.ContentType = "text/html"
  Response.CacheControl = "no-cache"
  Response.AddHeader "Pragma", "no-cache"
  Response.Expires = -1
End Sub

Function HtmlEncode(value)
  Dim text
  text = "" & value
  text = Replace(text, "&", "&amp;")
  text = Replace(text, "<", "&lt;")
  text = Replace(text, ">", "&gt;")
  text = Replace(text, """", "&quot;")
  text = Replace(text, "'", "&#39;")
  HtmlEncode = text
End Function

Function IsDigits(value)
  Dim re
  Set re = New RegExp
  re.Pattern = "^[0-9]+$"
  IsDigits = re.Test("" & value)
End Function

Function SafeId(value)
  Dim re
  Set re = New RegExp
  re.Pattern = "^[A-Za-z0-9]+$"
  SafeId = re.Test("" & value)
End Function

Function IsBoundedId(value)
  Dim text
  text = "" & value
  IsBoundedId = (Len(text) > 0 And Len(text) <= 20 And SafeId(text))
End Function

Function CleanText(value, maxLen)
  Dim i, ch, code, out
  out = ""
  For i = 1 To Len("" & value)
    ch = Mid("" & value, i, 1)
    code = AscW(ch)
    If code = 9 Or code = 10 Or code = 13 Then
      out = out & " "
    ElseIf code >= 32 Then
      out = out & ch
    End If
  Next
  out = Trim(out)
  Do While InStr(out, "  ") > 0
    out = Replace(out, "  ", " ")
  Loop
  If Len(out) > maxLen Then out = Left(out, maxLen)
  CleanText = out
End Function

Function NormalizeMoney(raw)
  Dim s, lastComma, lastDot
  s = Trim(Replace(Replace("" & raw, "$", ""), " ", ""))
  lastComma = InStrRev(s, ",")
  lastDot = InStrRev(s, ".")
  If lastComma > 0 And lastDot > 0 Then
    If lastComma > lastDot Then
      s = Replace(s, ".", "")
      s = Replace(s, ",", ".")
    Else
      s = Replace(s, ",", "")
    End If
  ElseIf lastComma > 0 Then
    If Len(s) - lastComma <= 2 And Len(s) - lastComma > 0 Then
      s = Replace(s, ",", ".")
    Else
      s = Replace(s, ",", "")
    End If
  ElseIf lastDot > 0 Then
    If Len(s) - lastDot > 2 Then s = Replace(s, ".", "")
  End If
  NormalizeMoney = s
End Function

Function ParseMoneyCents(raw, ByRef cents)
  Dim s, parts, whole, frac
  ParseMoneyCents = False
  cents = 0
  s = NormalizeMoney(raw)
  If s = "" Or Left(s, 1) = "-" Then Exit Function
  If Left(s, 1) = "+" Then s = Mid(s, 2)
  If InStr(1, s, "e", vbTextCompare) > 0 Then Exit Function
  parts = Split(s, ".")
  If UBound(parts) > 1 Then Exit Function
  If parts(0) = "" Then parts(0) = "0"
  If Not IsDigits(parts(0)) Then Exit Function
  If Len(parts(0)) > 1 And Left(parts(0), 1) = "0" Then Exit Function
  If Len(parts(0)) > 6 Then Exit Function
  whole = CLng(parts(0))
  frac = 0
  If UBound(parts) = 1 Then
    If Len(parts(1)) = 0 Or Len(parts(1)) > 2 Then Exit Function
    If Not IsDigits(parts(1)) Then Exit Function
    frac = CLng(parts(1))
    If Len(parts(1)) = 1 Then frac = frac * 10
  End If
  cents = whole * 100 + frac
  If cents <= 0 Or cents > 10000000 Then Exit Function
  ParseMoneyCents = True
End Function

Function DotTextToCents(text)
  Dim parts, whole, frac
  parts = Split(Trim("" & text), ".")
  If UBound(parts) < 0 Then
    DotTextToCents = 0
    Exit Function
  End If
  If Not IsDigits(parts(0)) Then
    DotTextToCents = 0
    Exit Function
  End If
  whole = CLng(parts(0))
  frac = 0
  If UBound(parts) >= 1 Then
    If Len(parts(1)) = 1 Then
      frac = CLng(parts(1)) * 10
    ElseIf Len(parts(1)) >= 2 And IsDigits(Left(parts(1), 2)) Then
      frac = CLng(Left(parts(1), 2))
    End If
  End If
  DotTextToCents = whole * 100 + frac
End Function

Function PlainFromCents(cents)
  Dim n, whole, frac
  n = CLng(cents)
  If n < 0 Then n = 0
  whole = n \ 100
  frac = n Mod 100
  PlainFromCents = CStr(whole) & "." & Right("0" & CStr(frac), 2)
End Function

Function GroupDigits(whole)
  Dim s, i, out
  s = CStr(whole)
  out = ""
  i = 0
  Do While Len(s) > 0
    If i = 3 Then
      out = "," & out
      i = 0
    End If
    out = Right(s, 1) & out
    s = Left(s, Len(s) - 1)
    i = i + 1
  Loop
  If out = "" Then out = "0"
  GroupDigits = out
End Function

Function MoneyFromCents(cents)
  Dim neg, n, whole, frac
  neg = ""
  n = CDbl(cents)
  If n < 0 Then
    neg = "-"
    n = 0 - n
  End If
  whole = Fix(n / 100)
  frac = CLng(n - (whole * 100))
  If frac < 0 Then frac = 0
  MoneyFromCents = neg & "$" & GroupDigits(CStr(CLng(whole))) & "." & Right("0" & CStr(frac), 2)
End Function

Function TodayIso()
  TodayIso = CStr(Year(Date)) & "-" & Right("0" & CStr(Month(Date)), 2) & "-" & Right("0" & CStr(Day(Date)), 2)
End Function

Function IsIsoDate(value)
  Dim re, y, m, d
  IsIsoDate = False
  Set re = New RegExp
  re.Pattern = "^(19|20)[0-9]{2}-(0[1-9]|1[0-2])-(0[1-9]|[12][0-9]|3[01])$"
  If Not re.Test("" & value) Then Exit Function
  y = CLng(Left(value, 4))
  m = CLng(Mid(value, 6, 2))
  d = CLng(Right(value, 2))
  If m = 2 Then
    If ((y Mod 4 = 0) And (y Mod 100 <> 0)) Or (y Mod 400 = 0) Then
      If d > 29 Then Exit Function
    Else
      If d > 28 Then Exit Function
    End If
  ElseIf m = 4 Or m = 6 Or m = 9 Or m = 11 Then
    If d > 30 Then Exit Function
  End If
  IsIsoDate = True
End Function

Function DateInRange(iso)
  DateInRange = False
  If Not IsIsoDate(iso) Then Exit Function
  If iso < "2004-01-01" Then Exit Function
  If iso > (CStr(Year(Date) + 1) & "-12-31") Then Exit Function
  DateInRange = True
End Function

Function DisplayDate(iso)
  Dim months
  months = Array("", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
  If Not IsIsoDate(iso) Then
    DisplayDate = iso
    Exit Function
  End If
  DisplayDate = months(CLng(Mid(iso, 6, 2))) & " " & CStr(CLng(Mid(iso, 9, 2))) & ", " & Left(iso, 4)
End Function

Function IsSupportedYear(value)
  IsSupportedYear = (CStr(value) = "2025" Or CStr(value) = "2026")
End Function

Function DefaultYear()
  If IsSupportedYear(Year(Date)) Then
    DefaultYear = CStr(Year(Date))
  Else
    DefaultYear = "2026"
  End If
End Function

Function CoverageLabel(code)
  If code = "family" Then
    CoverageLabel = "Family HDHP"
  Else
    CoverageLabel = "Self-only HDHP"
  End If
End Function

Function SourceLabel(code)
  Select Case code
    Case "employee"
      SourceLabel = "Employee"
    Case "employer"
      SourceLabel = "Employer"
    Case "other"
      SourceLabel = "Other person"
    Case "rollover"
      SourceLabel = "Rollover"
    Case "transfer"
      SourceLabel = "Trustee transfer"
    Case Else
      SourceLabel = "Contribution"
  End Select
End Function

Function CategoryLabel(code)
  Select Case code
    Case "medical"
      CategoryLabel = "Medical care"
    Case "dental"
      CategoryLabel = "Dental"
    Case "vision"
      CategoryLabel = "Vision"
    Case "prescription"
      CategoryLabel = "Prescription"
    Case "otc"
      CategoryLabel = "Over-the-counter"
    Case "premium"
      CategoryLabel = "Qualified premium"
    Case "other"
      CategoryLabel = "Other qualified expense"
    Case Else
      CategoryLabel = "Medical expense"
  End Select
End Function

Function IsCategory(code)
  Select Case code
    Case "medical", "dental", "vision", "prescription", "otc", "premium", "other"
      IsCategory = True
    Case Else
      IsCategory = False
  End Select
End Function

Function IsSource(code)
  Select Case code
    Case "employee", "employer", "other", "rollover", "transfer"
      IsSource = True
    Case Else
      IsSource = False
  End Select
End Function

Function CountsTowardLimit(source)
  CountsTowardLimit = (source = "employee" Or source = "employer" Or source = "other")
End Function

Function DetailText(node)
  Dim kind, reason, provider
  kind = NodeText(node, "kind")
  If kind = "contribution" Then
    DetailText = "Contribution · " & SourceLabel(NodeText(node, "source"))
    Exit Function
  End If
  reason = NodeText(node, "reason")
  If reason = "excess_removal" Then
    DetailText = "Excess contribution removed"
  ElseIf reason = "rollover_out" Then
    DetailText = "Rollover or transfer out"
  Else
    DetailText = CategoryLabel(NodeText(node, "category"))
    provider = NodeText(node, "provider")
    If provider <> "" Then DetailText = DetailText & " · " & provider
    If NodeText(node, "qualified") = "no" Then DetailText = DetailText & " · Non-qualified"
  End If
End Function

Function SelectedAttr(currentValue, optionValue)
  If CStr(currentValue) = CStr(optionValue) Then
    SelectedAttr = " selected"
  Else
    SelectedAttr = ""
  End If
End Function

Function CheckedAttr(currentValue, optionValue)
  If CStr(currentValue) = CStr(optionValue) Then
    CheckedAttr = " checked"
  Else
    CheckedAttr = ""
  End If
End Function

Function EnsureCsrf()
  If Len("" & Session("csrf")) < 12 Then
    Randomize
    Session("csrf") = CStr(Session.SessionID) & "-" & Replace(CStr(CLng(Timer * 1000)), "-", "") & "-" & CStr(Int((Rnd * 900000000) + 100000000))
  End If
  EnsureCsrf = "" & Session("csrf")
End Function

Function CsrfField()
  CsrfField = "<input type=""hidden"" name=""csrf"" value=""" & HtmlEncode(EnsureCsrf()) & """>"
End Function

Function ValidCsrf()
  ValidCsrf = (Len("" & Session("csrf")) > 0) And (Request.Form("csrf") = ("" & Session("csrf")))
End Function

Sub SetFlash(text, kind)
  Session("flash") = text
  If kind <> "err" Then kind = "ok"
  Session("flashKind") = kind
End Sub

Function PercentOf(partCents, wholeCents)
  PercentOf = 0
  If CDbl(wholeCents) <= 0 Then Exit Function
  PercentOf = Int((CDbl(partCents) * 100) / CDbl(wholeCents))
  If PercentOf > 100 Then PercentOf = 100
  If PercentOf < 0 Then PercentOf = 0
  If CDbl(partCents) > 0 And PercentOf = 0 Then PercentOf = 1
End Function

Function RequestMethod()
  RequestMethod = UCase("" & Request.ServerVariables("REQUEST_METHOD"))
End Function
%>
