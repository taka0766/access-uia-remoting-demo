Option Compare Database
Option Explicit

Private Sub cboColor_KeyPress(KeyAscii As Integer)
    ' Keep navigation and confirmation keys available.
    If KeyAscii >= 32 Or KeyAscii = vbKeyBack Then KeyAscii = 0
End Sub

Private Sub cboColor_NotInList(NewData As String, Response As Integer)
    Response = acDataErrContinue
    Me.cboColor.Undo
End Sub

Private Sub cboColor_AfterUpdate()
    Me.Caption = "Access UI Automation Demo - Selected: " & Nz(Me.cboColor.Value, "")
End Sub

Private Sub cmdOK_Click()
    If IsNull(Me.cboColor.Value) Then
        Me.cboColor.SetFocus
        Exit Sub
    End If
    ' Close the modal form so frmStartup.Form_Load can resume and quit Access.
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub
