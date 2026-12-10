Option Explicit

Sub pep_ssf_new_timelines()
    
    On Error GoTo ErrorHandler

    ' Find Worksheet pep_ssf
    Dim pepWs As Worksheet
    Set pepWs = ThisWorkbook.Worksheets("pep_ssf")
    If pepWs Is Nothing Then Exit Sub
    
    ' Find range of METs
    Dim metRng As Range
    Set metRng = pepWs.Range(pepWs.Range("A4").Text)
    If metRng Is Nothing Then Exit Sub
    If metRng.Count < 2 Then Exit Sub

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    ' Delete all timeline worksheets
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name Like "_tl##-###-##-##" Then
            ws.Delete
        End If
    Next ws
    
    Dim cel As Range
    Dim rowRng As Range
    Dim metEnd As Long
    Dim metStart As Long
    For Each cel In metRng
        Set rowRng = pepWs.Range(pepWs.Cells(cel.Row, 1), pepWs.Cells(cel.Row, PEPSSF.COL_OFFSET_END))  ' Arow:Krow
        If Trim(rowRng.Cells(1, PEPSSF.COL_OFFSET_END).Text) <> "1" Then GoTo nextCel                   ' 11=K Offset To End
        metEnd = CLng(rowRng.Cells(1, PEPSSF.COL_MET_END).Value)                                        ' 9=I Met End
        If Trim(rowRng.Cells(1, PEPSSF.COL_OFFSET_ON).Text) = "9" Then                                  ' 10=J Offset fr ON
            ' If Offset fr ON is 9, this is the end of the ON/Macro-10 sequence
            ' - Initialize a new timeline Worksheet
            metStart = CLng(rowRng.Cells(1, PEPSSF.COL_MET_START).Value)                                ' 8=H Met Start
            tl_init metStart, metEnd
        Else
            ' Otherwise, this is a non-ON/Macro-10 sequence
            ' - Append a blank row to a timeline Worksheet
            tl_appendRow metEnd
        End If
nextCel:
    Next cel
    Set ws = Nothing

cleanExit:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Exit Sub

ErrorHandler:
    GoTo cleanExit
End Sub
