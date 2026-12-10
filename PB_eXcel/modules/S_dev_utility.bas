' Toggle Start and End METs colors Blue or not using Conditional Formatting
' - If Column Z text starts with S, then Start MET (Column Q) has blue fill
' - If Column Z text endswith "E", then End MET (Column R) has blue fill
' This routine changes the value in Column Z: ""; "S"; "E"; "SE"
Sub ToogleBlue_METs()
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    On Error GoTo blueCleanup

    ' Get the Worksheet
    Dim ws As Worksheet
    Set ws = ActiveSheet
    
    ' Assume no Z-Column cells will be changed, to trigger error message on exit
    Dim blueFailed As Boolean
    blueFailed = True
    
    ' Check selected cells of ActiveSheet
    If Not (TypeName(Selection) = "Range") Then GoTo blueCleanup
    If Selection.Count < 1 Then GoTo blueCleanup
    
    Dim rArea As Range
    Dim rCell As Range
    Dim iRow As Long
    Dim iCol As Long
    Dim psCell As Range
    Dim blueCell As Range
    Dim sBlue As String
    
    ' Loop over areas of selection, and cells of ares
    For Each rArea In Selection.Areas
        For Each rCell In rArea
        
            ' Only consider cells in Columns Q or R
            iCol = rCell.Column
            If eDLDV.COL_STARTMET <> iCol And eDLDV.COL_ENDMET <> iCol Then GoTo nextRCell
            
            ' Only consider rows with "PEP" or "SWA" in Column Y
            iRow = rCell.Row
            Set psCell = ws.Cells(iRow, eDLDV.COL_PEPSWAFLAG)
            If psCell.Text <> "PEP" And psCell.Text <> "SWA" Then GoTo nextRCell
            
            ' Blue flag cell is in column Z
            Set blueCell = ws.Cells(iRow, eDLDV.COL_BLUE)
            sBlue = Trim(blueCell.Text)
            
            ' Either remove S or prepend S ...
            If iCol = eDLDV.COL_STARTMET Then
                If Left(sBlue, 1) = "S" Then
                    sBlue = Replace(sBlue, "S", "")
                Else
                    sBlue = "S" & sBlue
                End If
                
            ' ... Or remove E or append E
            Else
                If Right(sBlue, 1) = "E" Then
                    sBlue = Replace(sBlue, "E", "")
                Else
                    sBlue = sBlue & "E"
                End If
            End If
            
            ' Copy modified text back to Blue cell and indicate at least one success
            blueCell.Value = sBlue
            blueFailed = False
nextRCell:
        Next rCell
    Next rArea
    
blueCleanup:

    ' Restore normal behavior
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    
    ' Show popup on any failure
    If blueFailed Or Err.Number <> 0 Then
        Dim sError As String
        sError = ""
        If Err.Number <> 0 Then
            sError = vbCrLf & "Error[" & Trim(Err.Number) & "]" _
                    & vbCrLf & Err.Description
        End If
        MsgBox "Select Start and/or End METs on row(s)" _
            & vbCrLf & "with PEP or SWA in Column Y" _
            & vbCrLf & "to have their colors toggled" _
            & sError _
            , vbOKOnly
    End If

End Sub

