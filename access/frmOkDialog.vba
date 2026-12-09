Option Compare Database
Option Explicit

Private Sub cmdOK_Click()
    ' Close the modal form so frmStartup.Form_Load can resume and quit Access.
    DoCmd.Close acForm, Me.Name, acSaveNo
End Sub
