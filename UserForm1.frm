VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} UserForm1 
   Caption         =   "Search window"
   ClientHeight    =   4656
   ClientLeft      =   -1152
   ClientTop       =   -4512
   ClientWidth     =   4680
   OleObjectBlob   =   "UserForm1.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "UserForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private allBillers() As billerInfo


Public Sub receiveBillers(ByRef imput() As billerInfo)
    allBillers = imput
    populateList
End Sub

Private Sub populateList()
    Me.ListBox1.Clear
    Me.ListBox1.Font.Size = 13
    Dim nameArray() As String
    ReDim nameArray(LBound(allBillers) To UBound(allBillers))
    
    Dim i As Long
    
    For i = LBound(allBillers) To UBound(allBillers)
        nameArray(i) = allBillers(i).transactionInfoArray(0).voucherNo
        Me.ListBox1.AddItem nameArray(i)
    Next i
    
End Sub

Private Sub updateList(ByVal searchTerm As String)
    Me.ListBox1.Clear
    
    Dim i As Long
    Dim searchLower As String
    searchLower = LCase(Trim(searchTerm))
      
    For i = LBound(allBillers) To UBound(allBillers)
        Dim voucherNo As String
        voucherNo = allBillers(i).transactionInfoArray(0).voucherNo
        If InStr(1, LCase(voucherNo), searchLower) Then
            Me.ListBox1.AddItem voucherNo
        End If
    Next i
End Sub

Private Sub CommandButton1_Click()
    enableSheetActivation = False
    Unload Me
End Sub

Private Sub ListBox1_Click()
    Dim voucherNo As String
    voucherNo = Me.ListBox1.Value
    Dim i As Long
    For i = LBound(allBillers) To UBound(allBillers)
        If voucherNo = allBillers(i).transactionInfoArray(0).voucherNo And Trim(ActiveSheet.Name) = "workspace" Then
        
        sheetInjectable.writeToWorksheet allBillers, ActiveSheet, i
        
            Dim j As Long
            For j = 0 To allBillers(i).transactionCount - 1
                With allBillers(i).transactionInfoArray(j)
                    ' Debug.Print (Trim(.companyName) & " " & .total & " " & .invoiceNo)
                End With
            Next j
        End If
    Next i
        
End Sub

Private Sub TextBox1_Change()
    Me.TextBox1.Font.Size = 13
    updateList Me.TextBox1.Text 'fires updateList on every keystroke
End Sub


Private Sub UserForm_Initialize()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.ActiveSheet
    Me.StartUpPosition = 0
    Dim x As Long, y As Long
    x = Application.Left + Application.Width - Me.Width - 300
    y = Application.Top + 200
    Me.Left = x
    Me.Top = y
        
    Me.Width = 300
    Me.Height = 400
    
    Dim oldBorder As Integer
    oldBorder = frm.BorderStyle
    frm.BorderStyle = fmBorderStyleNone
    DoEvents
    frm.BorderStyle = oldBorder
    DoEvents

'Cleanup:
    Set ws = Nothing
End Sub

Private Sub UserForm_Terminate()
    Set frm = Nothing
End Sub
