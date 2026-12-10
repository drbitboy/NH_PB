Option Explicit

Public Const errorRate As Double = 1E+38

' Rate calculation wrapper
Function devrate(ByVal pbdtsRng As Range, ByVal metRng As Range) As Double
    ' Assume failure
    devrate = errorRate
    On Error Resume Next
    Err.Clear
    
    Dim pepDTs As String
    Dim swapDTs As String
    pepDTs = Application.WorksheetFunction.TextJoin("", True, pbdtsRng.Resize(1, 5))
    swapDTs = Trim(pbdtsRng.Cells(1, 6).Text)
    
    ' Try PEPSSI
    If pepDTs <> "" Then
        devrate = peprate(pbdtsRng, metRng)
        Exit Function
    End If
    
    ' Try SWAP
    If swapDTs <> "" Then
        devrate = swaprate(pbdtsRng)
        Exit Function
    End If
    
    Dim callerRange As Range
    Set callerRange = appcaller()
    callerRange.ClearComments
    
End Function

Function swaprate(ByVal pbdtsRng As Range) As Double
    Dim ws As Worksheet
    Set ws = pbdtsRng.Worksheet
    Dim rate9 As Range
    Set rate9 = ws.Range("$T$2:$T$10")
    
    Dim sError As String
    
    On Error Resume Next
    
    ' Locate 1-based table column matching input PB data types
    Dim tableCol As Long
    Dim vtableCol As Variant
    Dim sRateSpec As String
    sRateSpec = pbdtsRng.Cells(1, 7).Text
    vtableCol = Application.match(sRateSpec, rate9, 0)
    
    If IsError(vtableCol) Then
        sError = "Error:  invalid PB SWAP rate type spec:  [" & sRateSpec & "]"
        GoTo swaprateError
    End If
    
    tableCol = CLng(vtableCol)
    swaprate = CDbl(ws.Cells(tableCol + 1, 19).Value)
    Exit Function

swaprateError:

    Dim callerRange As Range
    Set callerRange = appcaller()
    ResizeCmt callerRange, sError
    
    swaprate = errorRate
End Function


' PEPSSI rate calculation, using Worksheet pep_ssf
Function peprate(ByVal pbdtsRng As Range, ByVal metRng As Range) As Double

    On Error Resume Next
    Dim callerRange As Range
    Dim sCaller As String
    Set callerRange = appcaller()
    sCaller = ""
    If Not callerRange Is Nothing Then
        sCaller = vbCrLf & callerRange.Address(False, False) & ":caller"
    End If
    
    Dim rowRateFinal As Double
    rowRateFinal = errorRate

    Err.Clear
    On Error GoTo peprateError

    Dim sError As String
    Dim sDTs As String
    Dim met As Variant
    sError = ""
    
    ' Validate inputs

    ' - One cell with an MET value
    If metRng.Count <> 1 Then
        sError = "Bad MET Cell for PEPSSI PB[" & metRng.Address(False, False) & "]" _
            & vbCrLf & "- MET must be a single Cell"
        GoTo peprateError
    End If
    
    ' - Seven cells (columns E-K) containing blanks or data types HSK3, DT1, ..., SDT1, HSK4
    If pbdtsRng.Cells.Count <> 7 Then
        sError = "Bad Data Type Range for PEPSSI PB [" & pbdtsRng.Address(False, False) & "]" _
            & vbCrLf & "- Data types must be in 7 Cells (E:K)"
        GoTo peprateError
    End If

    ' - Last two cells (SWAP data types) must be blank
    If pbdtsRng.Cells(1, 6).Text <> "" Or pbdtsRng.Cells(1, 7).Text <> "" Then
        sError = "Non-blank SWAP Data Types for PEPSSI PB cells[" & pbdtsRng.Address(False, False) & "]"
        GoTo peprateError
    End If
    
    ' Concatenate present PEPSSI data types, or blanks, by decreasing alphabetic order:
    ' [HSK3][DT4][DT3][DT2][DT1]
    sDTs = pbdtsRng.Cells(1, 1).Text  ' HSK3
    Dim iLoop As Integer
    For iLoop = 5 To 2 Step -1        ' DT4, DT3, DT2, DT1
        sDTs = sDTs + pbdtsRng.Cells(1, iLoop).Text
    Next

    ' - at least one PEPSSI data rate must be chosen
    If sDTs = "" Then
        sError = "No PEPSSI Data Types were chosen for PB in cells[" & pbdtsRng.Address(False, False) & "]"
        GoTo peprateError
    End If
    
    ' Convert MET cell value to Double
    met = CDbl(metRng.Cells(1, 1).Value)
    
    ' Find the PEPSSI Statesim worksheet
    Dim ws As Worksheet
    Dim ratesWS As Worksheet
    Set ws = metRng.Worksheet
    Set ratesWS = ws.Parent.Worksheets("pep_ssf")

    ' Find data table's (i) rows of sorted METs, and (ii) columns of all Data Type combinations headers
    Dim metRows As Range
    Dim dtCols As Range
    Set metRows = ratesWS.Range(ratesWS.Range("A4"))
    Set dtCols = ratesWS.Range(ratesWS.Range("A5"))
    
    ' Ignore input MET arguments more than 20s before first MET in PEPSSI rate Worksheet
    If CDbl(met + 20) < CDbl(metRows(1).Value) Then
        sError = "Base MET is out of range [" _
            & metRng.Address(False, False) _
            & "=" & metRng(1, 1).Text & "]" _
            & vbCrLf & "less than minimum value in sheet pep_ssf[" _
            & metRows(1).Address(False, False) _
            & "=" & metRows(1).Text & "]"
        GoTo peprateError
    End If

    ' Get sheet's row number of "table row 0" (header row) of PEPSSI rate table data
    ' Get sheet's column number of "table column 0" of data type columns
    Dim BaseMETRow As Long
    Dim BaseDTCol As Long
    BaseMETRow = metRows(1, 1).Row - 1
    BaseDTCol = dtCols(1, 1).Column - 1
    
    ' Locate 1-based table column matching input PB data types
    Dim tableCol As Long
    Dim vtableCol As Variant
    vtableCol = Application.match(sDTs, dtCols, 1)
    
    If IsError(vtableCol) Then
        sError = "Error:  invalid PB data type spec (all blanks?):  [" & sDTs & "]"
        GoTo peprateError
    End If
    
    tableCol = CLng(vtableCol)
    If tableCol > dtCols.Count Then
        tableCol = dtCols.Count
    End If
        
    If sDTs <> dtCols(1, tableCol).Text Then
        sError = "Error:  invalid PB data type spec:  [" & sDTs & "]"
        GoTo peprateError
    End If
    
    Dim rateCol As Long
    rateCol = BaseDTCol + tableCol
    
    ' Locate 1-based table row matching input MET
    Dim tableRow As Long
    Dim vtableRow As Variant
    vtableRow = Application.match(met, metRows, 1)
    
    If IsError(vtableRow) Then
        ' If .Match returns error, then MET is within 20s, and less than,
        ' first MET in PEPSSI rate Worksheet => use table row 1
        tableRow = 1
    Else
        ' Else use the table row found
        tableRow = CLng(vtableRow)
    End If
    
    ' Convert table row to sheet row
    Dim rateRow As Long
    rateRow = BaseMETRow + tableRow
    
    ' Check if MET is more than 1h beyond the end MET for constant rate segment:
    ' - If MET is near end MET of matched segment, then
    '   increment row to that end MET (OFF, or Macro 111, or N2)
    Dim metEnd As Double
    metEnd = CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_MET_END).Value)
    If metRows.Count > tableRow And tableRow > 1 And met >= (metEnd + 3600) Then
        rateRow = rateRow + CLng(ratesWS.Cells(rateRow, PEPSSF.COL_OFFSET_END))
        tableRow = rateRow - BaseMETRow
        
        ' If current row is an OFF command, then increment to the next row, which would typically be an ON command
        If metRows.Count > tableRow And ratesWS.Cells(rateRow, PEPSSF.COL_CMDARG).Text = "OFF" Then
            rateRow = rateRow + 1
            tableRow = rateRow - BaseMETRow
        End If
    End If
    
    ' Advance (or retreat) to row where "Offset to End" value is 1
    rateRow = rateRow + CLng(ratesWS.Cells(rateRow, PEPSSF.COL_OFFSET_END).Value) - 1
    tableRow = rateRow - BaseMETRow
    
    ' Advance out of Power-ON/Macro-10 data rows
    If metRows.Count > tableRow And ratesWS.Cells(rateRow, PEPSSF.COL_OFFSET_ON) = 9 Then
        rateRow = rateRow + 1
        tableRow = rateRow - BaseMETRow
        ' Advance (or retreat) to row where "Offset to End" value is 1
        rateRow = rateRow + CLng(ratesWS.Cells(rateRow, PEPSSF.COL_OFFSET_END).Value) - 1
        tableRow = rateRow - BaseMETRow
    End If
    
    ' Add provenance for the case when the input MET is outside the segment range
    Dim outOfRange As String
    Dim metStartFinal As Double
    Dim metEndFinal As Double
    metStartFinal = -1
    
    metStartFinal = CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_MET_START).Value)
    On Error GoTo peprateError
    metEndFinal = CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_MET_END).Value)
    If met < metStartFinal Then
        outOfRange = vbCrLf & Trim(CLng(metStartFinal - met)) & ":early,s"
    ElseIf met > metEndFinal Then
        outOfRange = vbCrLf & Trim(CLng(met - metEndFinal)) & ":Late,s"
    Else
        outOfRange = ""
    End If
    
    ' Get bit/s rate from table (AC14:BG) using validated values for row and column
    Dim rateCell As Range
    Dim sSource As String
    Set rateCell = ratesWS.Cells(rateRow, rateCol)
    sSource = "pep_ssf!" & rateCell.Address(False, False)
    Dim bitspersec As Double
    bitspersec = CDbl(rateCell.Value)
    
    ''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
    ' Per-row calculations, if bytes per compressed packet values are in columns AS:AX
    
    On Error GoTo sixErr
    
    Dim thisrow As Long
    Dim scaleTA, scaleBRD, scaleST, scaleN1, scaleN2, scaleN3 As Double
    Dim rowRateTA, rowRateBRD, rowRateST, rowRateN1, rowRateN2, rowRateN3 As Double
    Dim rowRate As Double
    
    thisrow = pbdtsRng.Row
    
    Dim d As Double

    ' Ratio of per-PB-row compressed packet sizes to default compressed packet sizes; bytes/bytes
    scaleTA = CDbl(Trim(ws.Cells(thisrow, eDLDV.COL_PKSZ_TA).Value)) / CDbl(ws.Cells(3, eDLDV.COL_PKSZ_TA).Value)
    scaleBRD = CDbl(Trim(ws.Cells(thisrow, eDLDV.COL_PKSZ_BRD).Value)) / CDbl(ws.Cells(3, eDLDV.COL_PKSZ_BRD).Value)
    scaleST = CDbl(Trim(ws.Cells(thisrow, eDLDV.COL_PKSZ_ST).Value)) / CDbl(ws.Cells(3, eDLDV.COL_PKSZ_ST).Value)
    scaleN1 = CDbl(Trim(ws.Cells(thisrow, eDLDV.COL_PKSZ_N1).Value)) / CDbl(ws.Cells(3, eDLDV.COL_PKSZ_N1).Value)
    scaleN2 = CDbl(Trim(ws.Cells(thisrow, eDLDV.COL_PKSZ_N2).Value)) / CDbl(ws.Cells(3, eDLDV.COL_PKSZ_N2).Value)
    scaleN3 = CDbl(Trim(ws.Cells(thisrow, eDLDV.COL_PKSZ_N3).Value)) / CDbl(ws.Cells(3, eDLDV.COL_PKSZ_N3).Value)
    
    ' Per-ApID rates from found rateRow of pep_ssh Worksheet, bits/s
    rowRateTA = scaleTA * CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_PKSZ_TA).Value)
    rowRateBRD = scaleBRD * CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_PKSZ_BRD).Value)
    rowRateST = scaleST * CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_PKSZ_ST).Value)
    rowRateN1 = scaleN1 * CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_PKSZ_N1).Value)
    rowRateN2 = scaleN2 * CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_PKSZ_N2_ATT).Value)
    rowRateN3 = scaleN3 * CDbl(ratesWS.Cells(rateRow, PEPSSF.COL_PKSZ_N3).Value)
    
    ' Start adding ApID rates to the rowRate
    rowRate = 0#
    
    Dim sChopDts As String
    sChopDts = Trim(sDTs)
    
    ' PB type HSK3 comprises STATus packets only
    If Left(sChopDts, 4) = "HSK3" Then
        sChopDts = Mid(sChopDts, 5)
        rowRate = rowRate + rowRateST
    End If
    
    ' PB type DT4 comprises Target Assessment packets only
    If Left(sChopDts, 3) = "DT4" Then
        sChopDts = Mid(sChopDts, 4)
        rowRate = rowRate + rowRateTA
    End If
    
    Dim M102Active As Boolean
    M102Active = "" <> Trim(ratesWS.Cells(rateRow, PEPSSF.COL_102_ENABLED))

    ' PB type DT3 comprises N2 packets, plus BRD packets IFF Macro 102 IS NOT active
    If Left(sChopDts, 3) = "DT3" Then
        sChopDts = Mid(sChopDts, 4)
        rowRate = rowRate + rowRateN2
        If Not M102Active Then
            rowRate = rowRate + rowRateBRD
        End If
    End If

    ' PB type DT2 comprises N3 packets, plus BRD packets IFF Macro 102 IS active
    If Left(sChopDts, 3) = "DT2" Then
        sChopDts = Mid(sChopDts, 4)
        rowRate = rowRate + rowRateN3
        If M102Active Then
            rowRate = rowRate + rowRateBRD
        End If
    End If
    
    ' PB type DT1 comprises N1 packets only
    If sChopDts = "DT1" Then
        rowRate = rowRate + rowRateN1
    End If
    
    ' If execution gets to here, then it was successful: update bits/s
    
    bitspersec = rowRate
    sSource = ws.Name & "!" _
        & ws.Range(ws.Cells(thisrow, eDLDV.COL_PKSZ_TA), ws.Cells(thisrow, eDLDV.COL_PKSZ_N3)).Address(False, False)
    Dim sRatesRow As String
    sRatesRow = vbCrLf & Trim(rateRow) & ":pep_ssf!Row"

sixErr:
    
' Normal exit:

    Dim bytespersec As Double
    bytespersec = bitspersec / 8
    
    On Error Resume Next

    ' Add Comment to MET cell
    Dim cmmnt As String
    cmmnt = Trim(bytespersec) & ":byte/s" _
        & vbCrLf & Trim(bitspersec) & ":bit/s" _
        & vbCrLf & sSource & ":Source" _
        & outOfRange _
        & sRatesRow _
        & sCaller _
        & vbCrLf

    ResizeCmt callerRange, cmmnt
    
    ' Reset color of MET
    metRng.Font.ColorIndex = xlColorIndexAutomatic
    Err.Clear
    On Error GoTo 0
    
    peprate = bytespersec
    Exit Function
    
peprateError:

    ' Append any error message to the sError string comment
    If Err.Number <> 0 Then
        If sError <> "" Then
            sError = sError & vbCrLf
        End If
        sError = sError & "Error " & Trim(Err.Number) & " (" & Err.Description & ")"
    End If
    
    On Error Resume Next
    ResizeCmt callerRange, sError & sCaller
    metRng.Font.ColorIndex = ECIDX.Red

    peprate = errorRate
    Exit Function
    
End Function


Sub ResizeCmt(ByVal Cell As Range, ByVal cmmnt As String)
    Dim cmt As Comment
    Const DESIRED_WIDTH As Double = 170
    Const DESIRED_HEIGHT As Double = 75

    If Cell Is Nothing Then
        Exit Sub
    End If
    
    If Cell.Comment Is Nothing Then
        Cell.AddComment ""
    End If
    
    Cell.Comment.Text cmmnt
    
    With Cell.Comment.Shape
        ' Step 1: Temporarily turn on AutoSize to let Excel figure out text boundaries
        .TextFrame.AutoSize = False
        .Width = DESIRED_WIDTH
        .Height = DESIRED_HEIGHT
    End With
End Sub

Function appcaller() As Range
    If TypeName(Application.Caller) = "Range" Then
        Set appcaller = Application.Caller
        Exit Function
    End If
    Set appcaller = Nothing
End Function
