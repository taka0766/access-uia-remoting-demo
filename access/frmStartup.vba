Option Compare Database
Option Explicit

Private Sub Form_Load()
    MsgBox "The Access UI Automation demo is ready.", _
           vbOKOnly Or vbInformation, _
           "Access UI Automation Demo"

    DoCmd.Quit acQuitSaveNone
End Sub
