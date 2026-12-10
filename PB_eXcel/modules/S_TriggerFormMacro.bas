Option Explicit

Sub TriggerFormMacro()
    ' Check if selection covers more than one row
    If Selection.Rows.Count <= 1 Then
        ' Brings up error popup window with an OK/Close button and exits
        MsgBox "Selection must span multiple rows", vbCritical + vbOKOnly, "Selection Error"
        Exit Sub
    End If
    
    ' If row count checks out, display the main custom popup window
    METincrPopup.Show
End Sub

