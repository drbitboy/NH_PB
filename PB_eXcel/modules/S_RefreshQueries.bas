Option Explicit

' Triggered by button in Worksheet pep_ssf
Sub RefreshQueries()
    
    ' 1. Disable background queries so code waits
    UpdateBackgroundRefresh False
    
    ' 2. Run the refresh (code pauses here until done)
    ActiveWorkbook.RefreshAll
    Application.Calculate
    DoEvents
    
    On Error Resume Next
    
    Dim tWB As Workbook
    Dim pep_ssfWS As Worksheet
    Dim cancelPlaceholder As Boolean
    
    ThisWorkbook.Worksheets("pep_ssf").Worksheet_BeforeRightClick Nothing, cancelPlaceholder
    
    On Error GoTo 0
    
    MsgBox "Refresh complete" _
            & vbCrLf & "Now right-click the yellow Cell B3", vbOKOnly, "Reminder"

    ' 3. Re-enable background queries
    UpdateBackgroundRefresh True

End Sub

Sub UpdateBackgroundRefresh(Optional enable As Boolean = True)
        
    If enable Then
        Application.Calculation = xlCalculationAutomatic
    Else
        Application.Calculation = xlCalculationManual
    End If
    
    Application.ScreenUpdating = enable

    Dim conn As WorkbookConnection
    
    ' Assigne background query so code waits if enable is False, or does not wait if enable isTrue
    For Each conn In ActiveWorkbook.Connections
        If conn.Type = xlConnectionTypeOLEDB Then
            conn.OLEDBConnection.BackgroundQuery = enable
        End If
    Next conn
End Sub
