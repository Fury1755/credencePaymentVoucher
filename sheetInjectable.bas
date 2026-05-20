Attribute VB_Name = "sheetInjectable"
Option Explicit

Public frm As New UserForm1 'global userForm, required to hide itself during sheet switches
Public allBillers() As billerInfo 'yeah i dont like making this global
Public enableSheetActivation As Boolean 'dont like polluting namespace pls
Public financeVerifierName As String 'okay i got lazy

Public Type transactionInfo
    companyName As String
    invoiceDate As String
    invoiceNo As String
    expenseDescription As String
    date As String
    voucherNo As String
    bank As String
    currency As String
    chequeNo As String
    amount As Currency
    GST As Currency
    total As Currency
    jobCode As String
    accountNo As Long
    requestorName As String
End Type

Public Type billerInfo
    transactionInfoArray(99) As transactionInfo 'fixed size
    transactionCount As Long ' track how many are used
    'transactionCount will start at 0 upon creation
End Type


Private Sub appendInfo(companyCell As Range, biller As billerInfo) 'doesnt return anything, biller is passed ByRef. adds a transaction to biller
    
    If biller.transactionCount = 99 Then MsgBox "biller transaction full"
    With biller.transactionInfoArray(biller.transactionCount)
        .companyName = companyCell.MergeArea.Cells(1).Value
        .invoiceDate = companyCell.Offset(0, 1).MergeArea.Cells(1).Text
        .invoiceNo = companyCell.Offset(0, 2).MergeArea.Cells(1).Value
        .expenseDescription = companyCell.Offset(0, 3).MergeArea.Cells(1).Value
        .date = companyCell.Offset(0, 4).MergeArea.Cells(1).Value
        .voucherNo = companyCell.Offset(0, 5).MergeArea.Cells(1).Value
        .bank = companyCell.Offset(0, 6).MergeArea.Cells(1).Value
        .currency = companyCell.Offset(0, 7).MergeArea.Cells(1).Text
        .chequeNo = companyCell.Offset(0, 8).MergeArea.Cells(1).Value
        .amount = companyCell.Offset(0, 9).MergeArea.Cells(1).Value
        .GST = companyCell.Offset(0, 10).MergeArea.Cells(1).Value
        .total = .GST + .amount
        .jobCode = companyCell.Offset(0, 12).MergeArea.Cells(1).Value
        .accountNo = companyCell.Offset(0, 13).MergeArea.Cells(1).Value
        .requestorName = companyCell.Offset(0, 14).MergeArea.Cells(1).Value
    End With
    
    biller.transactionCount = biller.transactionCount + 1
    
End Sub

Private Sub getBillerInfo(ByVal voucherNo As String, ByRef biller As billerInfo, ByVal searchRange As Range)
'this subroutine gets all the corresponding information to a voucher no. (i named it getBillerInfo at the start but it's too late to change it
'searchRange is column G corresponding to voucher no
'it appends the information to the transactionInfoArray in biller

    biller.transactionCount = 0
    Dim targetWb As Workbook
    Set targetWb = ActiveWorkbook
    Dim readWs As Worksheet
    Dim iteratorWs As Worksheet
    
    For Each iteratorWs In targetWb.Worksheets
        If iteratorWs.Name Like "source" Then
            ' Debug.Print ("found " & iteratorWs.Name & ". Bringing worksheet to front.")
            Set readWs = iteratorWs
        End If
    Next iteratorWs
    
    Dim usedCells As Range
    Set usedCells = Application.Intersect(readWs.usedRange, readWs.Range("A1", "BB400"))
    ' now we find the company
    Dim nameColumn As Range
    Dim cl As Range
    Set nameColumn = Application.Intersect(usedCells, readWs.Columns(7), searchRange)
    
    For Each cl In nameColumn
        If cl.MergeArea.Cells(1) = voucherNo Then
            'call appendInfo on MergeArea
            Call appendInfo(cl.Offset(0, -5), biller)
        End If
    Next cl
    
'Cleanup:
    Set targetWb = Nothing
    Set readWs = Nothing
    Set iteratorWs = Nothing
    Set usedCells = Nothing
    Set nameColumn = Nothing
    Set cl = Nothing
End Sub

Private Sub printTransaction(txn As transactionInfo)
    With txn
     Debug.Print ("'" & Trim(.companyName) & "' '" & Trim(.invoiceNo) & "' '" & Trim(.voucherNo) & "'")
    End With
End Sub

Private Sub getSheetData(ByVal sheetName As String, ByRef allBillers() As billerInfo)
    Dim wb As Workbook
    Set wb = ActiveWorkbook
    Dim ws As Worksheet
    Dim targetWs As Worksheet
    
    For Each ws In wb.Worksheets
        If InStr(1, ws.Name, CStr(sheetName)) > 0 Then
            Set targetWs = ws
            Exit For
        End If
    Next ws
        
    Dim searchRange As Range
    Dim cl As Range
    
    Dim usedRange As Range
    Set usedRange = Intersect(targetWs.Range("A1:BB600"), targetWs.usedRange)
    Dim searchRangeBegin As Range
    Dim searchRangeEnd As Range
    
    For Each cl In usedRange
        If Trim(CStr(cl.Value)) = "Invoice No" Then
            If Trim((CStr(cl.Offset(0, -2).Value))) = "Biller" Then
                Set searchRangeBegin = cl.Offset(1, 3)
                Exit For
            End If
        End If
    Next cl
    
    For Each cl In usedRange
        If Trim(CStr(cl.Value)) = "Verified by:" Then 'lazy code I know... but how else can I get things to persist without rewriting functions
            financeVerifierName = cl.Offset(0, 1).Value
            Exit For
        End If
    Next cl
    
    If searchRangeBegin Is Nothing Then
        Debug.Print ("searchRangeBegin in worksheet '" & ws.Name & "' is Nothing")
    End If
    
    Set searchRangeEnd = searchRangeBegin.Offset(0, -3).End(xlDown).Offset(0, 3)
    Set searchRange = ws.Range(searchRangeBegin, searchRangeEnd)
    
    'First build a list of unique company names
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary") 'creates an object from the Scripting.Dictionary
    
    For Each cl In searchRange
        Dim voucherNo As String
        voucherNo = cl.MergeArea.Cells(1).Value
        If voucherNo <> "" And Not dict.exists(voucherNo) Then
            dict.Add voucherNo, True 'True is a dummy value because we are not looking for KV pairs, just unique keys
        End If
    Next cl
    
    Dim key As Variant
    For Each key In dict.keys
        Dim biller As billerInfo
        ReDim Preserve allBillers(UBound(allBillers) + 1)
        getBillerInfo CStr(key), biller, searchRange
        allBillers(UBound(allBillers)) = biller
    Next key
    
    Dim i As Long, j As Long 'iterators
    For i = 0 To UBound(allBillers) - 1
        For j = 0 To allBillers(i).transactionCount - 1
            'printTransaction allBillers(i).transactionInfoArray(j)
        Next j
    Next i
    
'Cleanup:
    Set wb = Nothing
    Set ws = Nothing
    Set searchRange = Nothing
    Set usedRange = Nothing
    
    Set cl = Nothing
    Set dict = Nothing
    Set key = Nothing
End Sub

Sub showSearchBox(allBillers() As billerInfo, targetWorksheetName As String)
    Dim wb As Workbook
    Dim ws As Worksheet
    Set wb = ActiveWorkbook
    
    For Each ws In wb.Worksheets
        If Trim(ws.Name) = targetWorksheetName Then
            Exit For
        End If
    Next ws
    
    enableSheetActivation = True
    frm.receiveBillers allBillers
    frm.Show vbModeless
    
'Cleanup:
    Set wb = Nothing
    Set ws = Nothing
End Sub

Private Function expenseParser(imput As String) As String()
    Dim newlineCount As Long
    newlineCount = 0
    Dim idx As Long
    Dim i As Long
    
    For i = 1 To Len(imput)
        If InStr(i, imput, "\n") > 0 Then
            newlineCount = newlineCount + 1
            i = InStr(i, imput, "\n") + 1
            i = i - 1
        End If
    Next i
      
    ' Debug.Print ("found " & newlineCount & " newlines in " & "'" & imput & "'")
    
    Dim output() As String
    ReDim output(newlineCount)
    output = Split(imput, "\n")
    If (Not Not output) = 0 Then
        ReDim output(0)
        output(0) = "Something is wrong - at the time of writing this I don't even know. Rename this manually (what you rename will disappear once you scroll away) and good luck"
    End If
    expenseParser = output
End Function

Private Sub writeToCell(ByVal targetRange As Range, ByVal imput As Variant)
    If IsEmpty(imput) Or IsNull(imput) Or imput = "" Then Exit Sub
    targetRange.Value = CStr(imput)
End Sub

Sub writeToWorksheet(allBillers() As billerInfo, ws As Worksheet, i As Long)
    'we want the transactions of the ith biller in allBillers()
    'first we write the static info
    With allBillers(i).transactionInfoArray(0)
        ws.Range("B6").Value = .companyName
        ws.Range("H5").Value = Trim(.bank)
        ws.Range("H6").Value = CStr("'" & .date)
        ws.Range("H7").Value = .voucherNo
        ws.Range("H8").Value = .chequeNo
        'currency
        If Trim(.currency) = "USD" Then
            ws.Range("H10").Value = "Amount (US$)"
        ElseIf Trim(.currency) = "SGD" Then
            ws.Range("H10").Value = "Amount (S$)"
        End If
        
        If InStr(1, .voucherNo, "PV") > 0 Then
            Range("A6").Value = "Pay to:"
        ElseIf InStr(1, .voucherNo, "DV") > 0 Then
            Range("A6").Value = "Rec'd from"
        Else
            MsgBox "DV or PV not detected in the Voucher No. for this option."
        End If
    End With
    
    'now for the dynamics
    Dim firstCell As Range
    Set firstCell = ws.Range("A13")
    Dim rOff As Long
    rOff = 0
    
    Dim j As Long
    Dim totalAmount As Double
    totalAmount = 0
    
    Dim startRow As Long
    Dim endRow As Long
    startRow = firstCell.Row
    endRow = ws.usedRange.Rows(ws.usedRange.Rows.Count).Row
    If endRow >= startRow Then
        ws.Rows(startRow & ":" & endRow).Clear
    End If
    
    For j = 0 To allBillers(i).transactionCount - 1
    
        With allBillers(i).transactionInfoArray(j)
            writeToCell firstCell.Offset(rOff, 0), CStr("'" & .invoiceDate)
            firstCell.Offset(rOff, 0).HorizontalAlignment = xlCenter
            
            writeToCell firstCell.Offset(rOff, 1), CStr("'" & .invoiceNo)
            firstCell.Offset(rOff, 1).HorizontalAlignment = xlCenter
            
            Dim descArray() As String
            descArray = expenseParser(.expenseDescription)
            Dim k As Long
            For k = LBound(descArray) To UBound(descArray)
                writeToCell firstCell.Offset(rOff + k, 2), descArray(k)
                firstCell.Offset(rOff + k, 2).HorizontalAlignment = xlLeft
            Next k
            firstCell.Offset(rOff, 2).Font.Bold = True
                
            writeToCell firstCell.Offset(rOff, 5), .jobCode
            With firstCell.Offset(rOff, 5)
                .HorizontalAlignment = xlCenter
                .Font.Bold = True
            End With
            writeToCell firstCell.Offset(rOff, 6), .accountNo
            With firstCell.Offset(rOff, 6)
                .HorizontalAlignment = xlCenter
                .Font.Bold = True
            End With
            writeToCell firstCell.Offset(rOff, 7), .amount
            firstCell.Offset(rOff, 7).NumberFormat = "#,###,##0.00"
            totalAmount = totalAmount + .amount
            
            If k = 0 Then k = 1 'if k = 0, the gst below would write gst to the line of the invoice number itself.
            
            If .GST <> 0 Then
                writeToCell firstCell.Offset(rOff + k, 7), .GST
                writeToCell firstCell.Offset(rOff + k, 2), "GST @ 9%"
                firstCell.Offset(rOff + k, 2).Font.Bold = True
                rOff = rOff + 1
            End If
            
            'increment offset by 3
            rOff = rOff + UBound(descArray) + 3
    
        End With
    Next j
    
    'now for the formatting
    
    'resize the expense desc column
    Dim cl As Range
    Dim longestText As Long
    For Each cl In Range(firstCell.Offset(-3, 1), "B300")
        'collect the cell with the highest characters
        If Len(cl.Text) > longestText Then longestText = Len(cl.Text)
    Next cl
    
    ws.Columns("B").ColumnWidth = longestText + 5
    
    'draw borders, font
    With ws.Range(firstCell, firstCell.Offset(rOff, 7))
        .Borders.LineStyle = xlContinuous
        .Font.Name = "Times New Roman"
    End With
    
    'clean vertical borders under expense description
    With ws.Range(firstCell.Offset(0, 2), firstCell.Offset(rOff, 4))
        .Borders.LineStyle = xlNone
        .Borders(xlInsideHorizontal).LineStyle = xlContinuous
        .Borders(xlEdgeTop).LineStyle = xlContinuous
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
    End With
    
    'write TOTAL and format it
    With firstCell.Offset(rOff + 1, 6)
        .Value = "TOTAL"
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .Font.Name = "Times New Roman"
    End With
    With firstCell.Offset(rOff + 1, 7)
        .Value = totalAmount
        .Borders.LineStyle = xlContinuous
        .Font.Name = "Times New Roman"
        .NumberFormat = "#,###,##0.00"
    End With
    
    'write signatures
    With firstCell.Offset(rOff + 5, 0)
        .Value = "Requestor: "
        .Offset(0, 1).Value = allBillers(i).transactionInfoArray(0).requestorName
    End With
        
    Range(firstCell.Offset(rOff + 5, 0), firstCell.Offset(rOff + 5, 2)).Borders(xlEdgeTop).LineStyle = xlContinuous
    
    firstCell.Offset(rOff + 5, 4).Value = "Received by / Date"
    Range(firstCell.Offset(rOff + 5, 4), firstCell.Offset(rOff + 5, 7)).Borders(xlEdgeTop).LineStyle = xlContinuous
    
    firstCell.Offset(rOff + 9, 0).Value = "Partner's Approval/Date"
    Range(firstCell.Offset(rOff + 9, 0), firstCell.Offset(rOff + 9, 2)).Borders(xlEdgeTop).LineStyle = xlContinuous
    
    firstCell.Offset(rOff + 9, 4).Value = "Co-Partner's Approval / Date"
    Range(firstCell.Offset(rOff + 9, 4), firstCell.Offset(rOff + 9, 5)).Borders(xlEdgeTop).LineStyle = xlContinuous
    
    With firstCell.Offset(rOff + 13, 0)
        .Value = "Verified by: "
        .Offset(0, 1).Value = financeVerifierName
    End With
    
    Range(firstCell.Offset(rOff + 13, 0), firstCell.Offset(rOff + 13, 2)).Borders(xlEdgeTop).LineStyle = xlContinuous
    
    With Range(firstCell.Offset(rOff + 5, 0), firstCell.Offset(rOff + 13, 5))
        .Font.Bold = True
        .Font.Name = "Times New Roman"
    End With

'Cleanup:
    Set firstCell = Nothing
    Set cl = Nothing
End Sub
Public Sub paymentVoucherMaster()
    Dim startTime As Double
    startTime = Timer
    ReDim Preserve allBillers(0)
    getSheetData "source", allBillers 'populates allBillers
    showSearchBox allBillers(), "workspace" 'shows the allBillers array in the search box
    'anything after this is triggered by events in UserForm1
    
'Cleanup:
    
End Sub


