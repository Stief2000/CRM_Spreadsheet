Option Explicit

Private Const PWD As String = "freelanceflow"

Private Function NextEmptyRow(ws As Worksheet, colIdx As Long, firstRow As Long) As Long
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, colIdx).End(xlUp).Row
    If lastRow < firstRow Then
        NextEmptyRow = firstRow
    ElseIf Len(CStr(ws.Cells(lastRow, colIdx).Value)) = 0 Then
        NextEmptyRow = lastRow
    Else
        NextEmptyRow = lastRow + 1
    End If
End Function

Private Sub Sort2DByFirst(ByRef data As Variant, ByVal n As Long)
    Dim i As Long, j As Long, k As Long
    Dim tmp As Variant
    For i = 1 To n - 1
        For j = i + 1 To n
            If CDbl(data(1, j)) < CDbl(data(1, i)) Then
                For k = 1 To 7
                    tmp = data(k, i)
                    data(k, i) = data(k, j)
                    data(k, j) = tmp
                Next k
            End If
        Next j
    Next i
End Sub

Private Sub ProtectEditableSheet(ByVal ws As Worksheet)
    ws.Protect Password:=PWD, DrawingObjects:=False, Contents:=True, Scenarios:=True
End Sub

Private Sub BumpNextInvoiceCounter(ByVal invoiceId As String)
    On Error GoTo SafeExit
    Dim n As Long, cur As Variant, r As Long
    Dim ws As Worksheet

    If UCase$(Left$(invoiceId, 4)) <> "INV-" Then Exit Sub
    n = CLng(Val(Mid$(invoiceId, 5)))
    If n <= 0 Then Exit Sub

    Set ws = ThisWorkbook.Worksheets("Settings")
    cur = Application.VLookup("NextInvoiceNumber", ws.Range("A2:B200"), 2, False)
    If IsError(cur) Then Exit Sub

    If CLng(cur) <= n Then
        ws.Unprotect PWD
        For r = 2 To 200
            If CStr(ws.Cells(r, 1).Value) = "NextInvoiceNumber" Then
                ws.Cells(r, 2).Value = n + 1
                Exit For
            End If
        Next r
        ProtectEditableSheet ws
    End If
SafeExit:
End Sub

Public Sub LoadInvoicePrint()
    On Error GoTo SafeExit
    Dim wsP As Worksheet, wsL As Worksheet
    Dim invId As String, lastRow As Long, i As Long, n As Long, outRow As Long
    Dim data() As Variant

    Set wsP = ThisWorkbook.Worksheets("Invoice_Print")
    Set wsL = ThisWorkbook.Worksheets("Invoice_Lines")
    invId = Trim$(CStr(wsP.Range("B2").Value))

    wsP.Unprotect PWD
    wsP.Range("A24:G39").ClearContents
    If Len(invId) = 0 Then GoTo ReprotectAndExit

    lastRow = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
    For i = 2 To lastRow
        If Trim$(CStr(wsL.Cells(i, 1).Value)) = invId Then
            n = n + 1
            ReDim Preserve data(1 To 7, 1 To n)
            data(1, n) = CDbl(Val(wsL.Cells(i, 2).Value)) ' SortOrder
            data(2, n) = wsL.Cells(i, 4).Value ' Description
            data(3, n) = wsL.Cells(i, 5).Value ' Qty
            data(4, n) = wsL.Cells(i, 6).Value ' Unit
            data(5, n) = wsL.Cells(i, 7).Value ' Rate
            data(6, n) = wsL.Cells(i, 8).Value ' Discount
            data(7, n) = wsL.Cells(i, 9).Value ' Tax
            ' LineTotal is written directly from column N
        End If
    Next i

    If n > 0 Then
        Dim lineTotal As Variant
        Sort2DByFirst data, n
        outRow = 24
        For i = 1 To n
            If outRow > 39 Then Exit For
            wsP.Cells(outRow, 1).Value = data(2, i)
            wsP.Cells(outRow, 2).Value = data(3, i)
            wsP.Cells(outRow, 3).Value = data(4, i)
            wsP.Cells(outRow, 4).Value = data(5, i)
            wsP.Cells(outRow, 5).Value = data(6, i)
            wsP.Cells(outRow, 6).Value = data(7, i)
            lineTotal = Application.WorksheetFunction.Index(wsL.Range("N2:N2000"), _
                        Application.WorksheetFunction.Match(1, _
                        Evaluate("(Invoice_Lines!A2:A2000=""" & invId & """)*(Invoice_Lines!B2:B2000=" & CDbl(data(1, i)) & ")"), 0))
            wsP.Cells(outRow, 7).Value = lineTotal
            outRow = outRow + 1
        Next i
    End If

ReprotectAndExit:
    ProtectEditableSheet wsP
SafeExit:
End Sub

Public Sub LoadEstimatePrint()
    On Error GoTo SafeExit
    Dim wsP As Worksheet, wsL As Worksheet
    Dim invId As String, lastRow As Long, i As Long, n As Long, outRow As Long
    Dim data() As Variant

    Set wsP = ThisWorkbook.Worksheets("Estimate_Print")
    Set wsL = ThisWorkbook.Worksheets("Invoice_Lines")
    invId = Trim$(CStr(wsP.Range("B2").Value))

    wsP.Unprotect PWD
    wsP.Range("A24:G39").ClearContents
    If Len(invId) = 0 Then GoTo ReprotectAndExit

    lastRow = wsL.Cells(wsL.Rows.Count, 1).End(xlUp).Row
    For i = 2 To lastRow
        If Trim$(CStr(wsL.Cells(i, 1).Value)) = invId Then
            n = n + 1
            ReDim Preserve data(1 To 7, 1 To n)
            data(1, n) = CDbl(Val(wsL.Cells(i, 2).Value))
            data(2, n) = wsL.Cells(i, 4).Value
            data(3, n) = wsL.Cells(i, 5).Value
            data(4, n) = wsL.Cells(i, 6).Value
            data(5, n) = wsL.Cells(i, 7).Value
            data(6, n) = wsL.Cells(i, 8).Value
            data(7, n) = wsL.Cells(i, 9).Value
        End If
    Next i

    If n > 0 Then
        Dim lineTotal As Variant
        Sort2DByFirst data, n
        outRow = 24
        For i = 1 To n
            If outRow > 39 Then Exit For
            wsP.Cells(outRow, 1).Value = data(2, i)
            wsP.Cells(outRow, 2).Value = data(3, i)
            wsP.Cells(outRow, 3).Value = data(4, i)
            wsP.Cells(outRow, 4).Value = data(5, i)
            wsP.Cells(outRow, 5).Value = data(6, i)
            wsP.Cells(outRow, 6).Value = data(7, i)
            lineTotal = Application.WorksheetFunction.Index(wsL.Range("N2:N2000"), _
                        Application.WorksheetFunction.Match(1, _
                        Evaluate("(Invoice_Lines!A2:A2000=""" & invId & """)*(Invoice_Lines!B2:B2000=" & CDbl(data(1, i)) & ")"), 0))
            wsP.Cells(outRow, 7).Value = lineTotal
            outRow = outRow + 1
        Next i
    End If

ReprotectAndExit:
    ProtectEditableSheet wsP
SafeExit:
End Sub

Public Sub RefreshDashboardTables()
    On Error GoTo SafeExit
    Dim wsD As Worksheet, wsI As Worksheet, wsC As Worksheet, wsF As Worksheet, wsP As Worksheet
    Dim i As Long, outRow As Long, lastInv As Long, lastFU As Long, lastPay As Long
    Dim clientId As String, foundName As Variant

    Set wsD = ThisWorkbook.Worksheets("Dashboard")
    Set wsI = ThisWorkbook.Worksheets("Invoices")
    Set wsC = ThisWorkbook.Worksheets("Clients")
    Set wsF = ThisWorkbook.Worksheets("FollowUps")
    Set wsP = ThisWorkbook.Worksheets("Payments")

    wsD.Unprotect PWD
    wsD.Range("A15:E22").ClearContents
    wsD.Range("A26:E33").ClearContents
    wsD.Range("A37:E44").ClearContents

    ' Overdue list
    lastInv = wsI.Cells(wsI.Rows.Count, 1).End(xlUp).Row
    outRow = 15
    For i = 4 To lastInv
        If CStr(wsI.Cells(i, 14).Value) = "Overdue" Then
            If outRow > 22 Then Exit For
            clientId = CStr(wsI.Cells(i, 3).Value)
            foundName = Application.VLookup(clientId, wsC.Range("A2:M1000"), 2, False)
            wsD.Cells(outRow, 1).Value = wsI.Cells(i, 1).Value
            wsD.Cells(outRow, 2).Value = IIf(IsError(foundName), clientId, foundName)
            wsD.Cells(outRow, 3).Value = wsI.Cells(i, 6).Value
            wsD.Cells(outRow, 4).Value = wsI.Cells(i, 13).Value
            wsD.Cells(outRow, 5).Value = wsI.Cells(i, 14).Value
            outRow = outRow + 1
        End If
    Next i

    ' Follow-ups due
    lastFU = wsF.Cells(wsF.Rows.Count, 1).End(xlUp).Row
    outRow = 26
    For i = 2 To lastFU
        If outRow > 33 Then Exit For
        If Len(CStr(wsF.Cells(i, 8).Value)) > 0 Then
            If wsF.Cells(i, 8).Value <= Date And CStr(wsF.Cells(i, 9).Value) <> "Yes" Then
                wsD.Cells(outRow, 1).Value = wsF.Cells(i, 1).Value
                wsD.Cells(outRow, 2).Value = wsF.Cells(i, 2).Value
                wsD.Cells(outRow, 3).Value = wsF.Cells(i, 8).Value
                wsD.Cells(outRow, 4).Value = wsF.Cells(i, 4).Value
                wsD.Cells(outRow, 5).Value = wsF.Cells(i, 7).Value
                outRow = outRow + 1
            End If
        End If
    Next i

    ' Recent payments (last entered rows)
    lastPay = wsP.Cells(wsP.Rows.Count, 1).End(xlUp).Row
    outRow = 37
    For i = lastPay To 2 Step -1
        If outRow > 44 Then Exit For
        wsD.Cells(outRow, 1).Value = wsP.Cells(i, 1).Value
        wsD.Cells(outRow, 2).Value = wsP.Cells(i, 2).Value
        wsD.Cells(outRow, 3).Value = wsP.Cells(i, 3).Value
        wsD.Cells(outRow, 4).Value = wsP.Cells(i, 4).Value
        wsD.Cells(outRow, 5).Value = wsP.Cells(i, 5).Value
        outRow = outRow + 1
    Next i

    ProtectEditableSheet wsD
SafeExit:
End Sub

Public Sub AddClientPopup()
    On Error GoTo SafeExit
    Dim ws As Worksheet, r As Long
    Dim clientId As String, clientName As String, contactName As String, email As String, status As String

    clientId = Trim$(InputBox("ClientID (e.g. CLT-006):", "Add Client"))
    If Len(clientId) = 0 Then Exit Sub
    clientName = Trim$(InputBox("Client name:", "Add Client"))
    If Len(clientName) = 0 Then Exit Sub
    contactName = Trim$(InputBox("Contact name (optional):", "Add Client"))
    email = Trim$(InputBox("Email (optional):", "Add Client"))
    status = Trim$(InputBox("Status (Active/Inactive):", "Add Client", "Active"))
    If Len(status) = 0 Then status = "Active"

    Set ws = ThisWorkbook.Worksheets("Clients")
    ws.Unprotect PWD
    r = NextEmptyRow(ws, 1, 2)
    ws.Cells(r, 1).Value = clientId
    ws.Cells(r, 2).Value = clientName
    ws.Cells(r, 3).Value = contactName
    ws.Cells(r, 4).Value = email
    ws.Cells(r, 13).Value = status
    ProtectEditableSheet ws

    RefreshDashboardTables
    MsgBox "Client added in row " & r & ".", vbInformation
SafeExit:
End Sub

Public Sub AddItemPopup()
    On Error GoTo SafeExit
    Dim ws As Worksheet, r As Long
    Dim itemId As String, itemName As String, descr As String
    Dim rate As String, unitType As String, taxRate As String, status As String

    itemId = Trim$(InputBox("ItemID (e.g. ITM-011):", "Add Item"))
    If Len(itemId) = 0 Then Exit Sub
    itemName = Trim$(InputBox("Item name:", "Add Item"))
    If Len(itemName) = 0 Then Exit Sub
    descr = Trim$(InputBox("Description (optional):", "Add Item"))
    rate = Trim$(InputBox("Default rate:", "Add Item", "0"))
    unitType = Trim$(InputBox("UnitType (Hour/Day/Project/Item/Word/Page/Session/Other):", "Add Item", "Hour"))
    taxRate = Trim$(InputBox("Default tax rate %:", "Add Item", "0"))
    status = Trim$(InputBox("Status (Active/Inactive):", "Add Item", "Active"))
    If Len(status) = 0 Then status = "Active"

    Set ws = ThisWorkbook.Worksheets("Items")
    ws.Unprotect PWD
    r = NextEmptyRow(ws, 1, 2)
    ws.Cells(r, 1).Value = itemId
    ws.Cells(r, 2).Value = itemName
    ws.Cells(r, 3).Value = descr
    ws.Cells(r, 4).Value = CDbl(Val(rate))
    ws.Cells(r, 5).Value = unitType
    ws.Cells(r, 6).Value = CDbl(Val(taxRate))
    ws.Cells(r, 7).Value = status
    ProtectEditableSheet ws

    MsgBox "Item added in row " & r & ".", vbInformation
SafeExit:
End Sub

Public Sub AddInvoicePopup()
    On Error GoTo SafeExit
    Dim ws As Worksheet, r As Long
    Dim invoiceId As String, docType As String, clientId As String, issueDate As String, dueDate As String, terms As String

    invoiceId = Trim$(InputBox("InvoiceID (e.g. INV-008):", "Add Invoice", ThisWorkbook.Worksheets("Invoices").Range("B1").Value))
    If Len(invoiceId) = 0 Then Exit Sub
    docType = Trim$(InputBox("DocType (Invoice/Estimate):", "Add Invoice", "Invoice"))
    If Len(docType) = 0 Then docType = "Invoice"
    clientId = Trim$(InputBox("ClientID (e.g. CLT-001):", "Add Invoice"))
    If Len(clientId) = 0 Then Exit Sub
    issueDate = Trim$(InputBox("Issue date (YYYY-MM-DD):", "Add Invoice", Format(Date, "yyyy-mm-dd")))
    dueDate = Trim$(InputBox("Due date (YYYY-MM-DD, optional):", "Add Invoice"))
    terms = Trim$(InputBox("Payment terms (optional):", "Add Invoice", "Net 30"))

    Set ws = ThisWorkbook.Worksheets("Invoices")
    ws.Unprotect PWD
    r = NextEmptyRow(ws, 1, 4)
    ws.Cells(r, 1).Value = invoiceId
    ws.Cells(r, 2).Value = docType
    ws.Cells(r, 3).Value = clientId
    ws.Cells(r, 4).Value = issueDate
    If Len(dueDate) > 0 Then ws.Cells(r, 6).Value = dueDate
    ws.Cells(r, 7).Value = terms
    ws.Cells(r, 11).Formula = "=SUMIF(Invoice_Lines[InvoiceID],A" & r & ",Invoice_Lines[LineTotal])"
    ws.Cells(r, 12).Formula = "=SUMIF(Payments[InvoiceID],A" & r & ",Payments[Amount])"
    ws.Cells(r, 13).Formula = "=K" & r & "-L" & r
    ws.Cells(r, 14).Formula = "=IF(J" & r & "=""Yes"",""Void"",IF(AND(K" & r & ">0,M" & r & "<=0),""Paid"",IF(AND(L" & r & ">0,M" & r & ">0),""Partial"",IF(AND(B" & r & "=""Invoice"",E" & r & "<>"""",F" & r & "<>"""",F" & r & "<TODAY()),""Overdue"",IF(E" & r & "<>"""",""Sent"",""Draft"")))))"
    ProtectEditableSheet ws
    BumpNextInvoiceCounter invoiceId

    RefreshDashboardTables
    MsgBox "Invoice row added: " & invoiceId, vbInformation
SafeExit:
End Sub

Public Sub AddInvoiceLinePopup()
    On Error GoTo SafeExit
    Dim ws As Worksheet, r As Long
    Dim invoiceId As String, sortOrder As String, itemId As String, descr As String
    Dim qty As String, unitType As String, rate As String, discount As String, tax As String

    invoiceId = Trim$(InputBox("InvoiceID:", "Add Invoice Line"))
    If Len(invoiceId) = 0 Then Exit Sub
    sortOrder = Trim$(InputBox("SortOrder (1,2,3...):", "Add Invoice Line", "1"))
    descr = Trim$(InputBox("Description:", "Add Invoice Line"))
    If Len(descr) = 0 Then Exit Sub
    qty = Trim$(InputBox("Quantity:", "Add Invoice Line", "1"))
    unitType = Trim$(InputBox("UnitType (Hour/Day/Project/Item/Word/Page/Session/Other):", "Add Invoice Line", "Hour"))
    rate = Trim$(InputBox("UnitRate:", "Add Invoice Line", "0"))
    discount = Trim$(InputBox("Discount %:", "Add Invoice Line", "0"))
    tax = Trim$(InputBox("Tax %:", "Add Invoice Line", "0"))
    itemId = Trim$(InputBox("ItemID (optional):", "Add Invoice Line"))

    Set ws = ThisWorkbook.Worksheets("Invoice_Lines")
    ws.Unprotect PWD
    r = NextEmptyRow(ws, 1, 2)
    ws.Cells(r, 1).Value = invoiceId
    ws.Cells(r, 2).Value = Val(sortOrder)
    ws.Cells(r, 3).Value = itemId
    ws.Cells(r, 4).Value = descr
    ws.Cells(r, 5).Value = Val(qty)
    ws.Cells(r, 6).Value = unitType
    ws.Cells(r, 7).Value = CDbl(Val(rate))
    ws.Cells(r, 8).Value = CDbl(Val(discount))
    ws.Cells(r, 9).Value = CDbl(Val(tax))
    ws.Cells(r, 10).Formula = "=E" & r & "*G" & r
    ws.Cells(r, 11).Formula = "=J" & r & "*IF(H" & r & "="""",0,H" & r & ")/100"
    ws.Cells(r, 12).Formula = "=J" & r & "-K" & r
    ws.Cells(r, 13).Formula = "=L" & r & "*IF(I" & r & "="""",0,I" & r & ")/100"
    ws.Cells(r, 14).Formula = "=L" & r & "+M" & r
    ProtectEditableSheet ws

    LoadInvoicePrint
    LoadEstimatePrint
    RefreshDashboardTables
    MsgBox "Invoice line added in row " & r & ".", vbInformation
SafeExit:
End Sub

Public Sub AddPaymentPopup()
    On Error GoTo SafeExit
    Dim ws As Worksheet, r As Long
    Dim paymentId As String, invoiceId As String, pDate As String, amount As String, method As String, refNo As String

    paymentId = Trim$(InputBox("PaymentID (e.g. PAY-005):", "Add Payment"))
    If Len(paymentId) = 0 Then Exit Sub
    invoiceId = Trim$(InputBox("InvoiceID:", "Add Payment"))
    If Len(invoiceId) = 0 Then Exit Sub
    pDate = Trim$(InputBox("Payment date (YYYY-MM-DD):", "Add Payment", Format(Date, "yyyy-mm-dd")))
    amount = Trim$(InputBox("Amount:", "Add Payment", "0"))
    method = Trim$(InputBox("Method (Bank Transfer/Card/PayPal/Stripe/Cash/Check/Venmo/Zelle/Other):", "Add Payment", "Bank Transfer"))
    refNo = Trim$(InputBox("Reference (optional):", "Add Payment"))

    Set ws = ThisWorkbook.Worksheets("Payments")
    ws.Unprotect PWD
    r = NextEmptyRow(ws, 1, 2)
    ws.Cells(r, 1).Value = paymentId
    ws.Cells(r, 2).Value = invoiceId
    ws.Cells(r, 3).Value = pDate
    ws.Cells(r, 4).Value = CDbl(Val(amount))
    ws.Cells(r, 5).Value = method
    ws.Cells(r, 6).Value = refNo
    ProtectEditableSheet ws

    LoadInvoicePrint
    LoadEstimatePrint
    RefreshDashboardTables
    MsgBox "Payment added in row " & r & ".", vbInformation
SafeExit:
End Sub

Public Sub AddFollowUpPopup()
    On Error GoTo SafeExit
    Dim ws As Worksheet, r As Long
    Dim followId As String, invoiceId As String, fuDate As String, channel As String
    Dim contacted As String, notes As String, outcome As String, nextDate As String, resolved As String

    followId = Trim$(InputBox("FollowUpID (e.g. FU-009):", "Add Follow-up"))
    If Len(followId) = 0 Then Exit Sub
    invoiceId = Trim$(InputBox("InvoiceID:", "Add Follow-up"))
    If Len(invoiceId) = 0 Then Exit Sub
    fuDate = Trim$(InputBox("Follow-up date (YYYY-MM-DD):", "Add Follow-up", Format(Date, "yyyy-mm-dd")))
    channel = Trim$(InputBox("Channel (Email/Phone/SMS/Letter/In-Person):", "Add Follow-up", "Email"))
    contacted = Trim$(InputBox("Contacted person (optional):", "Add Follow-up"))
    notes = Trim$(InputBox("Notes (optional):", "Add Follow-up"))
    outcome = Trim$(InputBox("Outcome (No Response/Promise to Pay/Disputed/Payment Received/Arrangement Made/Other):", "Add Follow-up", "No Response"))
    nextDate = Trim$(InputBox("Next follow-up date (YYYY-MM-DD, optional):", "Add Follow-up"))
    resolved = Trim$(InputBox("Resolved? (Yes or blank):", "Add Follow-up", ""))

    Set ws = ThisWorkbook.Worksheets("FollowUps")
    ws.Unprotect PWD
    r = NextEmptyRow(ws, 1, 2)
    ws.Cells(r, 1).Value = followId
    ws.Cells(r, 2).Value = invoiceId
    ws.Cells(r, 3).Value = fuDate
    ws.Cells(r, 4).Value = channel
    ws.Cells(r, 5).Value = contacted
    ws.Cells(r, 6).Value = notes
    ws.Cells(r, 7).Value = outcome
    If Len(nextDate) > 0 Then ws.Cells(r, 8).Value = nextDate
    If UCase$(resolved) = "YES" Then ws.Cells(r, 9).Value = "Yes"
    ProtectEditableSheet ws

    RefreshDashboardTables
    MsgBox "Follow-up added in row " & r & ".", vbInformation
SafeExit:
End Sub

Public Sub RefreshAllViews()
    LoadInvoicePrint
    LoadEstimatePrint
    RefreshDashboardTables
    MsgBox "Views refreshed.", vbInformation
End Sub
