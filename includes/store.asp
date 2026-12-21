<%
' XML ledger. The working copy is App_Data/hsa.xml, created from seed.xml
' on first use. Application.Lock covers a read-modify-write on one IIS worker.

Function DataPath()
  DataPath = Server.MapPath("App_Data/hsa.xml")
End Function

Function SeedPath()
  SeedPath = Server.MapPath("App_Data/seed.xml")
End Function

Function CreateXmlDoc()
  Dim doc
  Set CreateXmlDoc = Nothing
  On Error Resume Next
  Set doc = Server.CreateObject("MSXML2.DOMDocument.6.0")
  If Err.Number <> 0 Or doc Is Nothing Then
    Err.Clear
    Set doc = Server.CreateObject("MSXML2.DOMDocument.3.0")
  End If
  If Err.Number <> 0 Or doc Is Nothing Then
    On Error GoTo 0
    Exit Function
  End If
  On Error GoTo 0
  doc.async = False
  doc.validateOnParse = False
  doc.resolveExternals = False
  On Error Resume Next
  doc.setProperty "ProhibitDTD", True
  doc.setProperty "SelectionLanguage", "XPath"
  On Error GoTo 0
  Set CreateXmlDoc = doc
End Function

Function EnsureData()
  Dim fso, errMsg
  errMsg = ""
  On Error Resume Next
  Set fso = Server.CreateObject("Scripting.FileSystemObject")
  If Err.Number <> 0 Or fso Is Nothing Then
    EnsureData = "Scripting.FileSystemObject is not available on this server."
    On Error GoTo 0
    Exit Function
  End If
  On Error GoTo 0
  If fso.FileExists(DataPath()) Then
    EnsureData = ""
    Exit Function
  End If
  If Not fso.FileExists(SeedPath()) Then
    EnsureData = "App_Data\seed.xml is missing from the site folder."
    Exit Function
  End If
  Application.Lock
  On Error Resume Next
  If Not fso.FileExists(DataPath()) Then
    fso.CopyFile SeedPath(), DataPath(), True
  End If
  If Err.Number <> 0 Then
    errMsg = "Could not create App_Data\hsa.xml. Grant Modify permission on the App_Data folder to the IIS application pool identity (IIS_IUSRS)."
  End If
  Application.Unlock
  On Error GoTo 0
  EnsureData = errMsg
End Function

Function LoadDoc()
  Dim doc
  Set LoadDoc = Nothing
  Set doc = CreateXmlDoc()
  If doc Is Nothing Then Exit Function
  If Not doc.load(DataPath()) Then Exit Function
  If doc.documentElement Is Nothing Then Exit Function
  Set LoadDoc = doc
End Function

Sub SaveDoc(doc)
  Dim fso, tmpPath
  tmpPath = DataPath() & ".tmp"
  doc.save tmpPath
  Set fso = Server.CreateObject("Scripting.FileSystemObject")
  fso.CopyFile tmpPath, DataPath(), True
  On Error Resume Next
  fso.DeleteFile tmpPath, True
  On Error GoTo 0
End Sub

Function NodeText(node, tag)
  Dim child
  NodeText = ""
  If node Is Nothing Then Exit Function
  Set child = node.selectSingleNode(tag)
  If child Is Nothing Then Exit Function
  NodeText = Trim(child.text)
End Function

Sub SetNodeText(doc, parentNode, tag, value)
  Dim child
  Set child = parentNode.selectSingleNode(tag)
  If child Is Nothing Then
    Set child = doc.createElement(tag)
    parentNode.appendChild child
  End If
  child.text = "" & value
End Sub

Sub AppendText(doc, parentNode, tag, value)
  Dim el
  Set el = doc.createElement(tag)
  el.text = "" & value
  parentNode.appendChild el
End Sub

Function BaseLimitCents(coverage, taxYear)
  BaseLimitCents = 0
  If coverage = "family" Then
    If CStr(taxYear) = "2025" Then BaseLimitCents = 855000
    If CStr(taxYear) = "2026" Then BaseLimitCents = 875000
  Else
    If CStr(taxYear) = "2025" Then BaseLimitCents = 430000
    If CStr(taxYear) = "2026" Then BaseLimitCents = 440000
  End If
End Function

Function CatchUpCents(taxYear)
  If IsSupportedYear(taxYear) Then
    CatchUpCents = 100000
  Else
    CatchUpCents = 0
  End If
End Function

Function CatchUpApplies(birthYear, taxYear)
  CatchUpApplies = False
  If Not IsDigits(birthYear) Then Exit Function
  If Not IsSupportedYear(taxYear) Then Exit Function
  CatchUpApplies = ((CLng(taxYear) - CLng(birthYear)) >= 55)
End Function

Function AnnualLimitCents(coverage, birthYear, taxYear)
  Dim total
  total = BaseLimitCents(coverage, taxYear)
  If total = 0 Then
    AnnualLimitCents = 0
    Exit Function
  End If
  If CatchUpApplies(birthYear, taxYear) Then total = total + CatchUpCents(taxYear)
  AnnualLimitCents = total
End Function

Function SumCents(doc, accountId, taxYear, kind, bucket)
  Dim node, total, matchBucket
  total = CDbl(0)
  If Not SafeId(accountId) Then
    SumCents = 0
    Exit Function
  End If
  For Each node In doc.selectNodes("/hsa/transactions/txn[@accountId='" & accountId & "']")
    If taxYear = "*" Or NodeText(node, "taxYear") = CStr(taxYear) Then
      If NodeText(node, "kind") = kind Then
        matchBucket = False
        If bucket = "*" Then
          matchBucket = True
        ElseIf kind = "contribution" And bucket = "counted" Then
          matchBucket = CountsTowardLimit(NodeText(node, "source"))
        ElseIf kind = "contribution" And NodeText(node, "source") = bucket Then
          matchBucket = True
        ElseIf kind = "distribution" And NodeText(node, "reason") = bucket Then
          matchBucket = True
        End If
        If matchBucket Then total = total + DotTextToCents(NodeText(node, "amount"))
      End If
    End If
  Next
  SumCents = total
End Function

Function CashBalanceCents(doc, accountId)
  CashBalanceCents = SumCents(doc, accountId, "*", "contribution", "*") - SumCents(doc, accountId, "*", "distribution", "*")
End Function

Function UsedContributionCents(doc, accountId, taxYear)
  Dim used
  used = SumCents(doc, accountId, taxYear, "contribution", "counted") - SumCents(doc, accountId, taxYear, "distribution", "excess_removal")
  If used < 0 Then used = 0
  UsedContributionCents = used
End Function

Function NextTxnId(doc)
  Dim node, id, num, maxN
  maxN = 0
  For Each node In doc.selectNodes("/hsa/transactions/txn")
    id = "" & node.getAttribute("id")
    If Left(id, 1) = "t" And IsDigits(Mid(id, 2)) Then
      num = CLng(Mid(id, 2))
      If num > maxN Then maxN = num
    End If
  Next
  NextTxnId = "t" & CStr(maxN + 1)
End Function

Sub AppendTxn(doc, accountId, kind, isoDate, cents, taxYear, source, reason, category, qualified, provider, note)
  Dim parent, txn
  Set parent = doc.selectSingleNode("/hsa/transactions")
  If parent Is Nothing Then
    Set parent = doc.createElement("transactions")
    doc.documentElement.appendChild parent
  End If
  Set txn = doc.createElement("txn")
  txn.setAttribute "id", NextTxnId(doc)
  txn.setAttribute "accountId", accountId
  Call AppendText(doc, txn, "kind", kind)
  Call AppendText(doc, txn, "date", isoDate)
  Call AppendText(doc, txn, "amount", PlainFromCents(cents))
  Call AppendText(doc, txn, "taxYear", taxYear)
  Call AppendText(doc, txn, "source", source)
  Call AppendText(doc, txn, "reason", reason)
  Call AppendText(doc, txn, "category", category)
  Call AppendText(doc, txn, "qualified", qualified)
  Call AppendText(doc, txn, "provider", provider)
  Call AppendText(doc, txn, "note", note)
  parent.appendChild txn
End Sub

Function MemberNode(doc, memberId)
  Set MemberNode = Nothing
  If Not SafeId(memberId) Then Exit Function
  Set MemberNode = doc.selectSingleNode("/hsa/members/member[@id='" & memberId & "']")
End Function

Function AccountNode(doc, memberId)
  Set AccountNode = Nothing
  If Not SafeId(memberId) Then Exit Function
  Set AccountNode = doc.selectSingleNode("/hsa/accounts/account[@memberId='" & memberId & "']")
End Function

Function ClaimForMember(doc, memberId, claimId)
  Dim node, id, owner
  Set ClaimForMember = Nothing
  If doc Is Nothing Then Exit Function
  If Not SafeId(memberId) Then Exit Function
  If Not SafeId(claimId) Then Exit Function
  For Each node In doc.selectNodes("/hsa/claims/claim")
    id = "" & node.getAttribute("id")
    owner = "" & node.getAttribute("memberId")
    If id = claimId And owner = memberId Then
      Set ClaimForMember = node
      Exit Function
    End If
  Next
End Function

Function FindMemberByUsername(doc, username)
  Dim node
  Set FindMemberByUsername = Nothing
  For Each node In doc.selectNodes("/hsa/members/member")
    If LCase(NodeText(node, "username")) = LCase(username) Then
      Set FindMemberByUsername = node
      Exit Function
    End If
  Next
End Function

Function LoadSessionContext()
  Dim memberId
  LoadSessionContext = ""
  Set gDoc = Nothing
  Set gMember = Nothing
  Set gAccount = Nothing
  memberId = "" & Session("memberId")
  If Not SafeId(memberId) Then
    Response.Redirect "login.asp"
  End If
  Set gDoc = LoadDoc()
  If gDoc Is Nothing Then
    LoadSessionContext = "The ledger file could not be read."
    Exit Function
  End If
  Set gMember = MemberNode(gDoc, memberId)
  If gMember Is Nothing Then
    Session.Contents.Remove("memberId")
    Response.Redirect "login.asp"
  End If
  Set gAccount = AccountNode(gDoc, memberId)
  If gAccount Is Nothing Then
    LoadSessionContext = "This sign-in has no HSA record in the ledger."
  End If
End Function

Function AddContribution(memberId, isoDate, cents, taxYear, source, note)
  Dim doc, account, member, accountId, coverage, birthYear, limitCents, usedCents, roomCents, errMsg
  errMsg = ""
  Application.Lock
  Set doc = LoadDoc()
  If doc Is Nothing Then errMsg = "The ledger could not be read."
  If errMsg = "" Then
    Set account = AccountNode(doc, memberId)
    If account Is Nothing Then errMsg = "No HSA is on file for this sign-in."
  End If
  If errMsg = "" Then
    If Not DateInRange(isoDate) Then
      errMsg = "Enter a date from January 1, 2004 through the end of next year."
    ElseIf Not IsSource(source) Then
      errMsg = "Choose a contribution source."
    ElseIf Not IsSupportedYear(taxYear) Then
      errMsg = "This sample has contribution limits for 2025 and 2026 only."
    ElseIf cents <= 0 Then
      errMsg = "Enter an amount greater than zero."
    End If
  End If
  If errMsg = "" Then
    accountId = "" & account.getAttribute("id")
    If CountsTowardLimit(source) Then
      Set member = MemberNode(doc, memberId)
      If member Is Nothing Then
        errMsg = "This sign-in is no longer in the ledger."
      Else
        coverage = NodeText(member, "coverage")
        birthYear = NodeText(member, "birthYear")
        limitCents = AnnualLimitCents(coverage, birthYear, taxYear)
        usedCents = UsedContributionCents(doc, accountId, taxYear)
        roomCents = limitCents - usedCents
        If roomCents < 0 Then roomCents = 0
        If cents > roomCents Then
          errMsg = "That amount is over the room left for " & taxYear & ". " & MoneyFromCents(roomCents) & " remains of the " & MoneyFromCents(limitCents) & " limit. Rollovers and trustee transfers do not use this room."
        End If
      End If
    End If
  End If
  If errMsg = "" Then
    Call AppendTxn(doc, accountId, "contribution", isoDate, cents, taxYear, source, "", "", "", "", note)
    On Error Resume Next
    SaveDoc doc
    If Err.Number <> 0 Then errMsg = "The ledger could not be saved. Grant Modify permission on App_Data to the IIS application pool identity."
    On Error GoTo 0
  End If
  Application.Unlock
  AddContribution = errMsg
End Function

Function AddDistribution(memberId, isoDate, cents, taxYear, reason, category, qualified, provider, note)
  Dim doc, account, accountId, balanceCents, usedCents, errMsg, useYear
  errMsg = ""
  Application.Lock
  Set doc = LoadDoc()
  If doc Is Nothing Then errMsg = "The ledger could not be read."
  If errMsg = "" Then
    Set account = AccountNode(doc, memberId)
    If account Is Nothing Then errMsg = "No HSA is on file for this sign-in."
  End If
  If errMsg = "" Then
    accountId = "" & account.getAttribute("id")
    If Not DateInRange(isoDate) Then
      errMsg = "Enter a date from January 1, 2004 through the end of next year."
    ElseIf cents <= 0 Then
      errMsg = "Enter an amount greater than zero."
    ElseIf reason <> "medical" And reason <> "excess_removal" And reason <> "rollover_out" Then
      errMsg = "Choose what this distribution is for."
    End If
  End If
  If errMsg = "" Then
    balanceCents = CashBalanceCents(doc, accountId)
    If cents > balanceCents Then
      errMsg = "The cash balance is " & MoneyFromCents(balanceCents) & ". A distribution cannot be larger than the cash in the account."
    End If
  End If
  If errMsg = "" Then
    useYear = taxYear
    If reason = "medical" Then
      useYear = Left(isoDate, 4)
      If CStr(taxYear) <> useYear Then
        errMsg = "For a medical expense, the tax year has to be the calendar year of the date."
      ElseIf Not IsCategory(category) Then
        errMsg = "Choose an expense category."
      ElseIf qualified <> "yes" And qualified <> "no" Then
        errMsg = "Mark whether the expense is qualified."
      ElseIf provider = "" Then
        errMsg = "Enter the provider or merchant."
      End If
    ElseIf reason = "excess_removal" Then
      If Not IsSupportedYear(taxYear) Then
        errMsg = "Choose 2025 or 2026 as the tax year of the excess contribution."
      Else
        usedCents = UsedContributionCents(doc, accountId, taxYear)
        If cents > usedCents Then
          errMsg = "Only " & MoneyFromCents(usedCents) & " of " & taxYear & " contributions can be removed as excess."
        End If
      End If
    Else
      useYear = Left(isoDate, 4)
      If CStr(taxYear) <> useYear Then errMsg = "For a rollover or transfer out, the tax year has to be the calendar year of the date."
    End If
  End If
  If errMsg = "" Then
    If reason <> "medical" Then
      category = ""
      qualified = ""
      provider = ""
    End If
    Call AppendTxn(doc, accountId, "distribution", isoDate, cents, useYear, "", reason, category, qualified, provider, note)
    On Error Resume Next
    SaveDoc doc
    If Err.Number <> 0 Then errMsg = "The ledger could not be saved. Grant Modify permission on App_Data to the IIS application pool identity."
    On Error GoTo 0
  End If
  Application.Unlock
  AddDistribution = errMsg
End Function

Function UpdateMember(memberId, personName, coverage, birthYear, planName, custodian)
  Dim doc, member, errMsg
  errMsg = ""
  If personName = "" Then
    errMsg = "Enter the account holder's name."
  ElseIf coverage <> "self" And coverage <> "family" Then
    errMsg = "Choose self-only or family coverage."
  ElseIf Not IsDigits(birthYear) Then
    errMsg = "Enter a four-digit birth year."
  ElseIf CLng(birthYear) < 1900 Or CLng(birthYear) > Year(Date) Then
    errMsg = "Enter a birth year from 1900 through this year."
  ElseIf planName = "" Then
    errMsg = "Enter the HDHP name."
  ElseIf custodian = "" Then
    errMsg = "Enter the custodian name."
  End If
  If errMsg <> "" Then
    UpdateMember = errMsg
    Exit Function
  End If
  Application.Lock
  Set doc = LoadDoc()
  If doc Is Nothing Then
    errMsg = "The ledger could not be read."
  Else
    Set member = MemberNode(doc, memberId)
    If member Is Nothing Then
      errMsg = "This sign-in is no longer in the ledger."
    Else
      Call SetNodeText(doc, member, "name", personName)
      Call SetNodeText(doc, member, "coverage", coverage)
      Call SetNodeText(doc, member, "birthYear", CStr(CLng(birthYear)))
      Call SetNodeText(doc, member, "planName", planName)
      Call SetNodeText(doc, member, "custodian", custodian)
      On Error Resume Next
      SaveDoc doc
      If Err.Number <> 0 Then errMsg = "The ledger could not be saved. Grant Modify permission on App_Data to the IIS application pool identity."
      On Error GoTo 0
    End If
  End If
  Application.Unlock
  UpdateMember = errMsg
End Function

Function ResetLedger()
  Dim fso, errMsg
  errMsg = ""
  Application.Lock
  On Error Resume Next
  Set fso = Server.CreateObject("Scripting.FileSystemObject")
  fso.CopyFile SeedPath(), DataPath(), True
  If Err.Number <> 0 Then errMsg = "The sample ledger could not be restored. Check Modify permission on App_Data."
  Application.Unlock
  On Error GoTo 0
  ResetLedger = errMsg
End Function

Function TxnSortKey(node)
  Dim id, num
  id = "" & node.getAttribute("id")
  num = 0
  If Left(id, 1) = "t" And IsDigits(Mid(id, 2)) Then num = CLng(Mid(id, 2))
  TxnSortKey = NodeText(node, "date") & "|" & Right("0000000000" & CStr(num), 10)
End Function

Function TxnVisible(node, yearFilter, kindFilter)
  TxnVisible = True
  If yearFilter <> "all" Then
    If NodeText(node, "taxYear") <> CStr(yearFilter) Then TxnVisible = False
  End If
  If kindFilter <> "all" Then
    If NodeText(node, "kind") <> kindFilter Then TxnVisible = False
  End If
End Function

Sub LoadTxnArray(doc, accountId, yearFilter, kindFilter, ByRef arr, ByRef count)
  Dim node, tmp(), n, started, i, j, hold
  n = 0
  started = False
  If Not SafeId(accountId) Then
    ReDim arr(0)
    count = 0
    Exit Sub
  End If
  For Each node In doc.selectNodes("/hsa/transactions/txn[@accountId='" & accountId & "']")
    If TxnVisible(node, yearFilter, kindFilter) Then
      If Not started Then
        ReDim tmp(0)
        started = True
      Else
        ReDim Preserve tmp(n)
      End If
      Set tmp(n) = node
      n = n + 1
    End If
  Next
  If n > 1 Then
    For i = 0 To n - 2
      For j = 0 To n - 2 - i
        If TxnSortKey(tmp(j)) < TxnSortKey(tmp(j + 1)) Then
          Set hold = tmp(j)
          Set tmp(j) = tmp(j + 1)
          Set tmp(j + 1) = hold
        End If
      Next
    Next
  End If
  If n = 0 Then
    ReDim arr(0)
  Else
    ReDim arr(n - 1)
    For i = 0 To n - 1
      Set arr(i) = tmp(i)
    Next
  End If
  count = n
End Sub

Function RunningBalances(doc, accountId)
  Dim rows, n, i, node, running, dict
  Set dict = Server.CreateObject("Scripting.Dictionary")
  Call LoadTxnArray(doc, accountId, "all", "all", rows, n)
  running = CDbl(0)
  If n > 0 Then
    For i = n - 1 To 0 Step -1
      Set node = rows(i)
      If NodeText(node, "kind") = "contribution" Then
        running = running + DotTextToCents(NodeText(node, "amount"))
      Else
        running = running - DotTextToCents(NodeText(node, "amount"))
      End If
      dict(CStr(node.getAttribute("id"))) = running
    Next
  End If
  Set RunningBalances = dict
End Function
%>
