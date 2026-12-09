Option Compare Database
Option Explicit

Private Sub Form_Load()
    ' acDialog pauses this event until frmOkDialog is closed.
    DoCmd.OpenForm "frmOkDialog", , , , , acDialog
    DoCmd.Quit acQuitSaveNone
End Sub
