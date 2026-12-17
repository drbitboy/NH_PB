Option Explicit

' ==============================================================================
' Module: mod_Timeline
' Description: Dynamic timeline manager for remote acquisition & upload status
' ==============================================================================

' ------------------------------------------------------------------------------
' Interface 1: tl_init
' Purpose: Initializes or resets a timeline worksheet from the blueprint sheet
' ------------------------------------------------------------------------------
Public Sub tl_init(ByVal metStart As Long, ByVal metStop As Long)
    Dim wsName As String
    Dim wsNew As Worksheet
    Dim wsTemplate As Worksheet
    Dim startCellAddr As String
    Dim topRow As Long
    Dim targetCell As Range
    
    On Error GoTo ErrorHandler
    
    ' Disable screen updating & alerts for performance and clean UI
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    ' Generate worksheet name using UDF met2utc format: _tlyy-DOY-HH-MM
    wsName = FormatWorksheetName(metStart)
    
    ' Delete sheet if it already exists (Case 2)
    On Error Resume Next
    Set wsNew = ThisWorkbook.Worksheets(wsName)
    On Error GoTo ErrorHandler
    
    If Not wsNew Is Nothing Then
        wsNew.Delete
    End If
    
    ' Copy blueprint template (Case 1 & 2) and append to end of tab bar
    Set wsTemplate = ThisWorkbook.Worksheets("_tl_template")
    ' wsTemplate.Copy After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    ' Set wsNew = ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count)
    wsTemplate.Copy before:=wsTemplate
    Set wsNew = ActiveSheet
    wsNew.Name = wsName
    
    ' Dynamically resolve start cell address and top row from Cell A1 metadata
    startCellAddr = Trim(wsNew.Range("A1").Text)
    topRow = wsNew.Range(startCellAddr).Row
    
    ' Populate initial values and formulas relative to dynamic topRow
    Set targetCell = wsNew.Cells(topRow, 1)
    targetCell.Value = metStart
    wsNew.Cells(topRow, 2).Value = metStop
    
    ' Add provenance comment on the MET START cell
    If Not targetCell.Comment Is Nothing Then targetCell.Comment.Delete
    targetCell.AddComment "init:  " & Trim(CStr(metStart)) & "," & Trim(CStr(metStop)) & vbCrLf
    targetCell.Comment.Shape.Width = 250
    
    ' Formulated UTC Time columns (Columns C & D)
    wsNew.Cells(topRow, 3).Formula = "=MID(met2utc(" & wsNew.Cells(topRow, 1).Address(False, False) & "),3,15)"
    wsNew.Cells(topRow, 4).Formula = "=MID(met2utc(" & wsNew.Cells(topRow, 2).Address(False, False) & "),3,15)"
    
    ' Duration Column (Column E) - Uses FormatDuration custom UDF
    wsNew.Cells(topRow, 5).Formula = "=FormatDuration(" & wsNew.Cells(topRow, 2).Address(False, False) & "-" & wsNew.Cells(topRow, 1).Address(False, False) & ")"
    
    ' Clear data columns (Columns F through J) for fresh state
    wsNew.Range(wsNew.Cells(topRow, 6), wsNew.Cells(topRow, 10)).ClearContents
    
    ' Clear range D1:K2
    wsNew.Range("D1:K2").ClearContents
    
    ' --- Fix for UDF Evaluation / Background Calculation Errors ---
    ' Yield to Excel engine to allow sheet context and dependency tree to resolve
    DoEvents
    
    ' Force explicit recalculation of UDF formula cells
    wsNew.Cells(topRow, 3).Calculate
    wsNew.Cells(topRow, 4).Calculate
    wsNew.Cells(topRow, 5).Calculate
    
    ' Remove "Timeline Test" button if copied over from blueprint template
    Const BTNNAME As String = "tl_copy"
    Dim shp As Shape
    Dim btn As Object
    For Each shp In wsNew.Shapes
        If shp.Type <> msoFormControl Then GoTo nextShp
        If shp.FormControlType <> xlButtonControl Then GoTo nextShp
        Set btn = shp.OLEFormat.Object
        With btn
            If .Caption = "Timeline Test" Then
                ' .Name = BTNNAME
                .OnAction = BTNNAME
                .Caption = "Copy data"
            End If
        End With
nextShp:
    Next shp
    
    'tl_create_copy_button wsNew

cleanExit:
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    MsgBox "Error in tl_init: " & Err.Description, vbCritical, "Timeline Initialization Error"
    Resume cleanExit
End Sub

' ------------------------------------------------------------------------------
' Interface 2: tl_playback
' Purpose: Loops across ALL timeline sheets (_tl*) and overlays playback status
'          where MET playback intervals overlap worksheet timeline data.
' ------------------------------------------------------------------------------
Public Sub tl_playback(ByVal metStartArg As Variant, ByVal metStopArg As Variant _
                    , ByVal dataTypeRange As Range _
                    )
    Dim metStart As Long
    Dim metStop As Long
    Dim ws As Worksheet
    Dim i As Long
    Dim hasActiveData As Boolean
    
    On Error GoTo ErrorHandler
    
    ' --- Parameter Parsing ---
    metStart = ExtractLongValue(metStartArg)
    metStop = ExtractLongValue(metStopArg)
    
    If TypeName(dataTypeRange) <> "Range" Then
        MsgBox "Non-range data types passed to tl_playback; exiting", vbOKOnly
    End If
    
    If TypeName(dataTypeRange.Worksheet) <> "Worksheet" Then
        MsgBox "Non-worksheet data type range passed to tl_playback; exiting", vbOKOnly
    End If
    
    ' --- Phase 1: Input Validation & Early Exit ---
    ' Check cell count requirement
    If dataTypeRange.Cells.Count < 7 Then Exit Sub
    
    If Trim(CStr(dataTypeRange.Cells(1, 6).Value)) <> "" Or _
        Trim(CStr(dataTypeRange.Cells(1, 7).Value)) <> "" Then
        Exit Sub
    End If
    
    ' Rule 2: Verify if at least one of the first 5 cells is non-blank
    hasActiveData = False
    For i = 1 To 5
        If Trim(CStr(dataTypeRange.Cells(1, i).Value)) <> "" Then
            hasActiveData = True
            Exit For
        End If
    Next i
        
    If Not hasActiveData Then Exit Sub

    Application.ScreenUpdating = False

    ' --- Loop Over All Timeline Worksheets ---
    For Each ws In ThisWorkbook.Worksheets
        ' Target worksheets starting with "_tl" excluding the blueprint template "_tl_template"
        If LCase(Left(ws.Name, 3)) = "_tl" And LCase(ws.Name) <> "_tl_template" Then
            ProcessTimelineSheet ws, metStart, metStop, dataTypeRange
        End If
    Next ws

cleanExit:
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    MsgBox "Error in tl_playback: " & Err.Description, vbCritical, "Timeline Playback Error"
    Resume cleanExit
End Sub

' ------------------------------------------------------------------------------
' Interface 3: tl_appendRow
' Purpose: Appends a new interval row to the appropriate timeline sheet if the
'          new MET falls after that sheet's last stop MET and is greater than
'          any previously identified candidate worksheet's stop MET.
' ------------------------------------------------------------------------------
Public Sub tl_appendRow(ByVal newMETArg As Variant)
    Dim newMET As Long
    Dim ws As Worksheet, targetWs As Worksheet
    Dim startAddr As String, endAddr As String
    Dim tableStartRow As Long, tableEndRow As Long
    Dim candStartMET As Long, candStopMET As Long
    Dim targetWsMetStop As Long
    Dim lastStopMET As Long
    
    On Error GoTo ErrorHandler
    
    newMET = ExtractLongValue(newMETArg)
    
    ' Initialize candidate tracking variable
    targetWsMetStop = 0
    
    ' --- Part 1: Identify Target Worksheet (Single-Pass O(N)) ---
    For Each ws In ThisWorkbook.Worksheets
        ' Guard 1: Must be a timeline sheet, excluding blueprint template
        If LCase(Left(ws.Name, 3)) <> "_tl" Or LCase(ws.Name) = "_tl_template" Then GoTo nextWs
        
        ' Guard 2: Must contain valid pointer metadata
        startAddr = Trim(ws.Range("A1").Text)
        endAddr = Trim(ws.Range("A2").Text)
        If Len(startAddr) = 0 Or Len(endAddr) = 0 Then GoTo nextWs
        
        tableStartRow = ws.Range(startAddr).Row
        tableEndRow = ws.Range(endAddr).Row
        candStartMET = CLng(ws.Cells(tableStartRow, 1).Value)
        candStopMET = CLng(ws.Cells(tableEndRow, 2).Value)
        
        ' Guard 3: Reject candidate if newMET isn't strictly greater than candidate's stop MET
        If newMET <= candStopMET Then
            If newMET > (candStartMET - 20) Then Exit Sub
            GoTo nextWs
        End If
        
        ' Guard 4: Reject candidate if candidate's stop MET isn't strictly greater than current best
        If candStopMET <= targetWsMetStop Then GoTo nextWs
        
        ' Candidate Selection: Meets all conditions, update target sheet and stop MET
        Set targetWs = ws
        targetWsMetStop = candStopMET
        
nextWs:
    Next ws
    
    ' Exit if targetWsMetStop is still 0 (no worksheet satisfied the conditions)
    If targetWsMetStop = 0 Or targetWs Is Nothing Then Exit Sub

    ' --- Part 2: Append Row & Update Sheet ---
    Application.ScreenUpdating = False
    
    tableEndRow = targetWs.Range(Trim(targetWs.Range("A2").Text)).Row
    lastStopMET = CLng(targetWs.Cells(tableEndRow, 2).Value)
    
    ' Call tl_splitRow to duplicate last row formatting/formulas and set start MET
    tl_splitRow targetWs, tableEndRow, lastStopMET
    
    ' Overwrite the STOP MET of the newly inserted row with the newMET argument
    targetWs.Cells(tableEndRow + 1, 2).Value = newMET
    
    ' Add provenance comment on Column A of the newly appended row
    With targetWs.Cells(tableEndRow + 1, 1)
        If Not .Comment Is Nothing Then .Comment.Delete
        .AddComment "append:  " & Trim(CStr(lastStopMET)) & "," & Trim(CStr(newMET)) & vbCrLf
        .Comment.Shape.Width = 250
    End With
    
    ' Force recalculation of formulas on newly inserted row
    targetWs.Cells(tableEndRow + 1, 3).Calculate
    targetWs.Cells(tableEndRow + 1, 4).Calculate
    targetWs.Cells(tableEndRow + 1, 5).Calculate
    
    ' Update metadata pointer in cell A2 to reflect newly inserted row
    tableEndRow = targetWs.Cells(targetWs.Rows.Count, "A").End(xlUp).Row
    targetWs.Range("A2").Value = "J" & tableEndRow

cleanExit:
    Application.ScreenUpdating = True
    Exit Sub

ErrorHandler:
    MsgBox "Error in tl_appendRow: " & Err.Description, vbCritical, "Timeline Append Row Error"
    Resume cleanExit
End Sub

' ------------------------------------------------------------------------------
' Helper Subroutine: ProcessTimelineSheet
' Purpose: Handles interval searching, splitting, and overlay for a single sheet
' ------------------------------------------------------------------------------
Private Sub ProcessTimelineSheet(ByVal ws As Worksheet _
                                , ByVal metStart As Long, ByVal metStop As Long _
                                , ByVal dataTypeRange As Range _
                                )
    Dim startAddr As String, endAddr As String
    Dim tableStartRow As Long, tableEndRow As Long
    Dim searchRange As Range
    Dim iMatch As Variant
    Dim matchedRow As Long
    Dim i As Long
    Dim isFirstPass As Boolean
    Dim pbDataString As String
    
    On Error GoTo ErrorHandler

    ' Parse Master Pointer Metadata
    startAddr = Trim(ws.Range("A1").Text)
    endAddr = Trim(ws.Range("A2").Text)
    
    If Len(startAddr) = 0 Or Len(endAddr) = 0 Then Exit Sub
    
    tableStartRow = ws.Range(startAddr).Row
    tableEndRow = ws.Range(endAddr).Row
    
    Set searchRange = ws.Range(ws.Cells(tableStartRow, 1), ws.Cells(tableEndRow, 1))
    
    ' --- Phase 2: Locating Entry Row ---
    ' Search using Application.Match with type 1
    iMatch = Application.match(metStart + 20, searchRange, 1)
    
    ' Exit if no match found in this sheet
    If IsError(iMatch) Then Exit Sub
    
    matchedRow = tableStartRow + CLng(iMatch) - 1

    ' --- Phase 3: Boundary & Overlap Exit Check ---
    ' If MET STOP time in Column B of matchedRow is less than metStart,
    ' there is no overlap in this sheet -> exit subroutine for this sheet.
    If ws.Cells(matchedRow, 2).Value < metStart Then Exit Sub

    ' Entry Interval Splitting (if metStart cuts into middle of existing interval)
    If metStart > ws.Cells(matchedRow, 1).Value Then
        tl_splitRow ws, matchedRow, metStart
        
        ' Increment row pointer to point to newly created split row
        matchedRow = matchedRow + 1
    End If

    ' --- Phase 4: Slicing & Logical-OR Overlay Loop ---
    isFirstPass = True
    pbDataString = "(" & Application.WorksheetFunction.TextJoin(",", False, dataTypeRange) & ")"

    Do While Not IsEmpty(ws.Cells(matchedRow, 1)) _
       And Trim(CStr(ws.Cells(matchedRow, 1).Value)) <> "" _
       And ws.Cells(matchedRow, 1).Value < metStop
       
        ' Provenance logging on the first pass through the loop
        If isFirstPass Then
            If ws.Cells(matchedRow, 1).Comment Is Nothing Then
                ws.Cells(matchedRow, 1).AddComment ""
                ws.Cells(matchedRow, 1).Comment.Shape.Width = 250
            End If
            ws.Cells(matchedRow, 1).Comment.Text ws.Cells(matchedRow, 1).Comment.Text & _
                "PB:  " & Trim(CStr(metStart)) & "," & Trim(CStr(metStop)) & "," & pbDataString & vbCrLf
            isFirstPass = False
        End If

        ' Exit Interval Split check
        If metStop < ws.Cells(matchedRow, 2).Value Then
            tl_splitRow ws, matchedRow, metStop
        End If
        
        ' Logical OR Overlay across data columns 1-5 (Columns F through J in sheet)
        For i = 1 To 5
            Dim sDT As String
            sDT = Trim(CStr(dataTypeRange.Cells(1, i)))
            If sDT <> "" Then
                ' Overwrite cell value (Column F is col 6, G=7, H=8, I=9, J=10)
                ws.Cells(matchedRow, 5 + i).Value = sDT
            End If
        Next i
        
        ' Increment pointer and continue
        matchedRow = matchedRow + 1
    Loop

    ' --- Phase 5: Completion ---
    ' Update metadata pointer in cell A2 to reflect newly inserted rows
    tableEndRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    ws.Range("A2").Value = "J" & tableEndRow

ErrorHandler:
    ' Continue gracefully if an individual sheet fails
End Sub

' ------------------------------------------------------------------------------
' Helper Subroutine: tl_splitRow
' Purpose: Inserts a row below sourceRow, copies formulas and formats, clears
'          copied comments on Column A of the new row, and writes the boundary
'          split MET value to Column B of sourceRow and Column A of the new row.
' ------------------------------------------------------------------------------
Private Sub tl_splitRow(ByVal ws As Worksheet, ByVal sourceRow As Long, ByVal splitMET As Long)
    ' Insert row below sourceRow
    ws.Rows(sourceRow + 1).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    
    ' Copy formulas and formatting from source row
    ws.Rows(sourceRow).Copy Destination:=ws.Rows(sourceRow + 1)
    
    ' Remove copied comment from Column A cell on the newly inserted row
    ws.Cells(sourceRow + 1, 1).ClearComments
    
    ' Set split boundary MET value
    ws.Cells(sourceRow, 2).Value = splitMET
    ws.Cells(sourceRow + 1, 1).Value = splitMET
End Sub

' ==============================================================================
' Helper Functions & UDFs
' ==============================================================================

' ------------------------------------------------------------------------------
' Function: FormatDuration
' Purpose: Converts a duration given in seconds (Long) to a formatted string
'          days-HH:MM:SS, suppressing any leading zero-valued units and their
'          associated separators ('-' for days, ':' for time components).
' ------------------------------------------------------------------------------
Public Function FormatDuration(ByVal totalSeconds As Long) As String
    Dim days As Long
    Dim hours As Long
    Dim minutes As Long
    Dim seconds As Long
    Dim remSec As Long
    
    If totalSeconds <= 0 Then
        FormatDuration = "00"
        Exit Function
    End If
    
    ' Decomposition
    days = totalSeconds \ 86400
    remSec = totalSeconds Mod 86400
    hours = remSec \ 3600
    remSec = remSec Mod 3600
    minutes = remSec \ 60
    seconds = remSec Mod 60
    
    ' Build formatted string from highest non-zero component down
    If days > 0 Then
        FormatDuration = CStr(days) & "-" & Format(hours, "00") & ":" & Format(minutes, "00") & ":" & Format(seconds, "00")
    ElseIf hours > 0 Then
        FormatDuration = Format(hours, "00") & ":" & Format(minutes, "00") & ":" & Format(seconds, "00")
    ElseIf minutes > 0 Then
        FormatDuration = Format(minutes, "00") & ":" & Format(seconds, "00")
    Else
        FormatDuration = Format(seconds, "00")
    End If
End Function

' Extracts numeric Long integer from either direct value or Cell Range input
Private Function ExtractLongValue(ByVal val As Variant) As Long
    If IsObject(val) Then
        If TypeOf val Is Range Then
            ExtractLongValue = CLng(val.Value)
        Else
            ExtractLongValue = CLng(val)
        End If
    Else
        ExtractLongValue = CLng(val)
    End If
End Function

' Formats worksheet name based on metStart via external met2utc UDF
Private Function FormatWorksheetName(ByVal metStart As Long) As String
    ' UDF met2utc expected to return standard UTC string e.g., "2026-211T12:26:30"
    Dim utcStr As String
    Dim yy As String, doy As String, hh As String, mm As String
    
    On Error Resume Next
    utcStr = Application.Run("met2utc", metStart)
    On Error GoTo 0
    
    ' Fallback formatting parser if UDF returns standard UTC pattern
    If Len(utcStr) >= 16 Then
        ' yy = Mid(utcStr, 3, 2)
        ' doy = Mid(utcStr, 6, 3)
        ' hh = Mid(utcStr, 10, 2)
        ' mm = Mid(utcStr, 13, 2)
        ' FormatWorksheetName = "_tl" & yy & "-" & doy & "-" & hh & "-" & mm
        FormatWorksheetName = "_tl" & Replace(Replace(Mid(utcStr, 3, 12), "/", "-"), ":", "-")
    Else
        ' System fallback safety name if UDF format varies
        FormatWorksheetName = "_tl_MET_" & CStr(metStart)
    End If
End Function

' This is the macro triggered by the button
Sub tl_update_from_pbws()
    Dim pbWs As Worksheet
    Set pbWs = ActiveSheet

    If TypeName(Selection) <> "Range" Then
        MsgBox "Please select a range of data rows on the worksheet before clicking that button.", vbExclamation, "No Rows Selected"
        Exit Sub
    End If
    
    Dim selTopRow As Long
    Dim selBotRow As Long
    Dim selRange As Range
    
    For Each selRange In Selection.Areas
        selTopRow = selRange.Row
        selBotRow = selTopRow + selRange.Rows.Count - 1
        Dim iRow As Long
        For iRow = selTopRow To selBotRow
            Dim theRow As Range
            Set theRow = pbWs.Range(pbWs.Cells(iRow, 1), pbWs.Cells(iRow, WSPB.COL_LAST))
            
            ' Filter rows that are not PEPSSI playbacks
            ' - Any of Start MET or End MET or Calculated Bytes, are not decimal integers
            If theRow(1, WSPB.COL_START).Text Like "*[!0-9]*" Then GoTo nextIRow
            If theRow(1, WSPB.COL_END).Text Like "*[!0-9]*" Then GoTo nextIRow
            If theRow(1, WSPB.COL_CALC).Text Like "*[!0-9]*" Then GoTo nextIRow
            ' - (Either of Track ID or Track start UTC is invalid),
            '   AND (Track ID is not blank OR Track start UTC is blank)
            Dim trkStart As String
            Dim trkID As String
            trkStart = Trim(theRow(1, WSPB.COL_TRK_START).Text)
            trkID = Trim(theRow(1, WSPB.COL_TRACK).Text)
            If Not ((trkStart Like "###/##:##") And (trkID Like "###_#")) Then
                If trkID <> "" Then GoTo nextIRow
                If trkStart = "" Then GoTo nextIRow
            End If
            
            ' - Any PEPSSI data type is invalid
            Dim dataTypes As String   ' concatenate PEPSSI datatype strings
            Dim pepDT As String

            pepDT = theRow(1, WSPB.COL_HSK3).Text
            If pepDT <> "" And pepDT <> "HSK3" Then GoTo nextIRow
            dataTypes = pepDT

            pepDT = theRow(1, WSPB.COL_DT1).Text
            If pepDT <> "" And pepDT <> "DT1" Then GoTo nextIRow
            dataTypes = dataTypes & pepDT

            pepDT = theRow(1, WSPB.COL_DT2).Text
            If pepDT <> "" And pepDT <> "DT2" Then GoTo nextIRow
            dataTypes = dataTypes & pepDT

            pepDT = theRow(1, WSPB.COL_DT3).Text
            If pepDT <> "" And pepDT <> "DT3" Then GoTo nextIRow
            dataTypes = dataTypes & pepDT

            pepDT = theRow(1, WSPB.COL_DT4).Text
            If pepDT <> "" And pepDT <> "DT4" Then GoTo nextIRow
            dataTypes = dataTypes & pepDT

            ' - Any SWAP data type is selected
            pepDT = theRow(1, WSPB.COL_SDT1).Text
            If pepDT <> "" Then GoTo nextIRow

            pepDT = theRow(1, WSPB.COL_HSK4).Text
            If pepDT <> "" Then GoTo nextIRow

            ' - No PEPSSI data types are selected
            If dataTypes = "" Then GoTo nextIRow
            
            ' Range containing all data types
            Dim dataTypeRange As Range
            Set dataTypeRange = theRow.Cells(1, WSPB.COL_HSK3).Resize(1, 1 + WSPB.COL_HSK4 - WSPB.COL_HSK3)

            ' Debug.Print theRow.Row, theRow(1, WSPB.COL_START).Text, theRow(1, WSPB.COL_END).Text, dataTypes
            tl_playback theRow(1, WSPB.COL_START), theRow(1, WSPB.COL_END), dataTypeRange

nextIRow:
        Next iRow
        
    Next selRange

End Sub

Sub tl_create_copy_button(ws As Worksheet)
    Dim btn As Button
    Const BTNNAME As String = "tl_copy"
    ' Remove "Timeline Test" button if copied over from blueprint template
    Dim shp As Shape
    For Each shp In ws.Shapes
        If shp.Type <> msoFormControl Then GoTo nextShp
        If shp.FormControlType <> xlButtonControl Then GoTo nextShp
        Set btn = shp.OLEFormat.Object
        If btn.Caption <> BTNNAME Then GoTo nextShp
        shp.Delete
nextShp:
    Next shp
    
    ' Where we want to place the button
    Dim topLeft As Range
    Dim botRight As Range
    Set topLeft = ws.Cells(TL.ROW_BTN_TOPLEFT, TL.COL_BTN_TOPLEFT)
    Set botRight = ws.Cells(TL.ROW_BTN_BOTRIGHT, TL.ROW_BTN_BOTRIGHT)
    
    ' Create the button perfectly sized to match the target cell boundaries
    Set btn = ws.Buttons.Add(Left:=topLeft.Left, _
                             Top:=topLeft.Top, _
                             Width:=botRight.Width, _
                             Height:=botRight.Height)
                             
    With btn
        .Caption = "Copy TL data"       ' Text displayed on the button
        .OnAction = BTNNAME             ' The name of the macro it will trigger
        .Name = BTNNAME                 ' Internal name to find it later
    End With
End Sub

' This is the separate macro that fires when the physical button is clicked
Public Sub tl_copy()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    If TypeName(Selection) <> "Range" Then Exit Sub
    Dim selRng As Range
    Set selRng = Selection
    Dim topRow As Long
    Dim botRow As Long
    topRow = selRng(1, 1).Row
    botRow = topRow + selRng.Rows.Count - 1
    Dim clipText As String
    Const dblFmt As String = "0.0000"
    clipText = Format(CDbl(ws.Cells(topRow, TL.COL_MET_START)), dblFmt)
    clipText = clipText & vbTab & Format(CDbl(ws.Cells(botRow, TL.COL_MET_END)), dblFmt)
    Dim iCol As Long
    Dim hdrString As String
    Dim hdrLen As Long
    Dim cellLen As Long
    Dim nextCell As String
    For iCol = TL.COL_HSK3 To TL.COL_DT4
        hdrString = ws.Cells(10, iCol).Text
        hdrLen = Len(hdrString)
        If 0 = Len(ws.Cells(topRow, iCol).Text) Then
            nextCell = hdrString
        Else
            nextCell = ""
        End If
        clipText = clipText & vbTab & nextCell
    Next iCol
    
    Dim clipData As Object
    Set clipData = CreateObject("New:{1C3B4210-F441-11CE-B9EA-00AA006B1A69}")
    clipData.SetText clipText
    clipData.PutInClipboard
End Sub

