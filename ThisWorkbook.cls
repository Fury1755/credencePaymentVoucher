VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Private Sub Workbook_SheetActivate(ByVal ws As Object) 'this unloads the userform when switching to another worksheet
    If enableSheetActivation = False Then Exit Sub 'so it doesnt try to unload frm pointing to nothing which throws errors
    If ws.Name = "workspace" Then
        If Not frm Is Nothing Then
            Unload frm
            Set frm = Nothing
        End If
        Set frm = New UserForm1
        frm.receiveBillers allBillers
        frm.Show vbModeless
        AppActivate Application.Caption
    Else
        Unload frm
        Set frm = Nothing
    End If
End Sub
