Option Explicit

' ==============================================================================
' SUB: add_dldv
' Purpose: Suitable for assignment to a button. Prompts for a file, identifies
'          the active sheet/selection context, and invokes the parser.
' ==============================================================================
Sub add_dldv()
    Dim fd As Object
    Dim selectedFile As String
    Dim targetCell As Range
    
    ' 1. Open the file selection dialog
    Set fd = Application.FileDialog(3) ' 3 = msoFileDialogFilePicker
    
    With fd
        .Title = "Select SCI DLDV Flat ASCII File to Import"
        .AllowMultiSelect = False
        .Filters.Clear
        
        ' Add the custom wild card pattern filter as the primary choice (Index 1)
        .Filters.Add "SCI DLDV Files (*.sci_dldv)", "*.sci_dldv", 1
        .Filters.Add "Text Files", "*.txt; *.csv; *.asc; *.dat", 2
        .Filters.Add "All Files", "*.*", 3
        
        ' Explicitly default the dialog's filter view to our custom choice
        .FilterIndex = 1
        
        ' If the user clicks "Cancel", exit the macro gracefully
        If .Show = False Then Exit Sub
        
        selectedFile = .SelectedItems(1)
    End With
    
    ' 2. Establish the destination cell from the current selection
    If TypeName(Selection) = "Range" Then
        Set targetCell = Selection.Cells(1)
    Else
        ' Fallback to A1 if a chart or shape is currently selected instead of cells
        Set targetCell = ActiveSheet.Range("A1")
    End If
    
    Dim success As Boolean
    
    ' 3. Turn off screen updating to maximize execution speed
    Err.Clear
    On Error GoTo errorExit
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    
    ' 4. Call the parsing routine with the dynamically gathered arguments
    Call parse_dldv(selectedFile, targetCell, success)
    
    ' 5. Re-enable screen updating and notify the user
cleanExit:
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    On Error GoTo 0
    
    If success Then
        MsgBox "File successfully imported into sheet '" & targetCell.Worksheet.Name & "' starting at " & targetCell.Address(False, False) & ".", vbInformation, "Import Success"
    End If
    Exit Sub

errorExit:
    If Err.Number <> 0 Then
        MsgBox "Unknown error" & vbCrLf & "Error[" & Trim(Err.Number) & "]" & vbCrLf & Err.Description
    End If
    Resume cleanExit
End Sub

' ==============================================================================
' SUB: parse_dldv
' Purpose: Writes the file path to the initial selection cell. Opens a flat
'          ASCII file (vbLf terminated), and streams out lines containing
'          exactly 6 tokens. Validates content pattern structure (i, ii, iii, iv).
'          Loads failed items into a string cache to append at the end under
'          a "Rejected lines follow:" label row.
' Arguments: filePath  - Absolute string path to the target text file.
'            startCell - Range object on the row of the initial placement cell.
' ==============================================================================
Sub parse_dldv(ByVal filePath As String, ByVal startCell As Range, success As Boolean)
    success = False
    Dim fileNum As Long
    Dim entireFileText As String
    Dim fileLines() As String
    Dim dataArray() As String
    Dim cleanLine As String
    Dim cleanToken As String
    Dim lineIdx As Long
    Dim i As Long
    Dim targetRow As Long
    Dim targetCol As Long
    Dim topRow As Long
    Dim bottomRow As Long
    Dim lineCount As Long
    Dim topLeftCell As Range
    Dim currentSheet As Worksheet
    Dim isFirstValidLine As Boolean
    
    ' Validation variables
    Dim doCacheLine As Boolean
    Dim tokenVal As Double
    Dim cacheLines As Collection
    Dim cachedItem As Variant
    
    ' Set up the RegEx engine via late binding
    Dim regEx As Object
    Set regEx = CreateObject("VBScript.RegExp")
    
    ' Target 2 or more spaces, tabs, or whitespace characters
    regEx.Pattern = "\s{2,}"
    regEx.Global = True
    
    ' Initialize our error tracking cache container
    Set cacheLines = New Collection
    
    ' Extract worksheet context
    Set currentSheet = startCell.Worksheet
    
    ' Find the cell where the filepath/name will go
    topRow = startCell.Row
    Set topLeftCell = currentSheet.Cells(topRow, eDLDV.COL_DLDVLEFT)
    
    ' Set the target row for data to start on the row IMMEDIATELY below the file path
    targetRow = topLeftCell.Row + 1
    
    ' Track if we are processing the first valid 6-token line (the header)
    isFirstValidLine = True
    
    ' Open the file and pull the entire body of text into memory
    fileNum = FreeFile
    Open filePath For Input As #fileNum
    entireFileText = Input(LOF(fileNum), fileNum)
    Close #fileNum
    
    ' Split the giant text block into individual lines using vbLf (Line Feed)
    fileLines = Split(entireFileText, vbLf)
    
    ' Count lines with 6 multi-space-separated tokens
    lineCount = 0
    For lineIdx = LBound(fileLines) To UBound(fileLines)
        
        ' Trim outer leading/trailing margin whitespace; replace backslash delimiter with pipe
        cleanLine = Replace(Trim(fileLines(lineIdx)), "\", "|")
        
        ' must be length 16 at least:  6 tokens, 5 double-spaces
        If Len(cleanLine) = 0 Then GoTo skipCount
        
        ' Replace all multi-space gaps with unique delimiter backslash character "\"
        cleanLine = regEx.Replace(cleanLine, "\")
        
        dataArray = Split(cleanLine, "\")
        If (LBound(dataArray) + 5) <> UBound(dataArray) Then GoTo skipCount
        
        lineCount = lineCount + 1

skipCount:
    Next lineIdx
    
    ' Check if all rows to be written to are empty
    bottomRow = topRow + lineCount + 1  ' top row + lines + reject header
    Dim clearRange As Range
    With currentSheet
        Set clearRange = .Range(.Cells(topRow, eDLDV.COL_LEFT), .Cells(bottomRow, eDLDV.COL_RIGHT))
    End With
    Dim s As String
    s = Application.TextJoin(",", True, clearRange)
    If Application.TextJoin(",", True, clearRange) <> "" Then
        MsgBox "Cannot add " & filePath & " to non-empty range[" & clearRange.Address(False, False) & "]"
        Exit Sub
    End If
    
    clearRange.WrapText = False
    
    ' Write the filepath string directly to the initial cell
    topLeftCell.Value = filePath
    
    Dim tmpCell As Range
    Dim iTmp As Long
    Dim pctAddress As String
    
    ' Data type header cells
    For iTmp = eDLDV.COL_HSK3 To eDLDV.COL_SDT1HSK4
        currentSheet.Cells(topRow + 1, iTmp).Formula = "=" + currentSheet.Cells(1, iTmp).Address(True, True)
    Next iTmp
    
    ' ApID-ish header cells
    For iTmp = eDLDV.COL_PKSZ_TA To eDLDV.COL_PKSZ_N3
        currentSheet.Cells(topRow + 1, iTmp).Formula = "=" + currentSheet.Cells(1, iTmp).Address(True, True)
    Next iTmp
    
    
    ' Column AN:  Percentage to add to Mbytes before convertint to Mbits
    Set tmpCell = currentSheet.Cells(topRow, eDLDV.COL_TRKMBITS)
    tmpCell.Value = "% to add:"
    
    Set tmpCell = currentSheet.Cells(topRow + 1, eDLDV.COL_TRKMBITS)
    pctAddress = tmpCell.Address(True, False)
    tmpCell.Value = 5#
            
    ' - Header for Column AA that copies Track Mbit value in Column AN
    Set tmpCell = currentSheet.Cells(topRow + 1, eDLDV.COL_TRKMBIT)
    tmpCell.Interior.Color = RGB(230, 244, 5)   '#E6E905
    tmpCell.Font.Bold = True
    tmpCell.Formula = "=CONCAT(""TRK"",CHAR(10),""Mbit"")"
            
    ' - Sum Mbits to bottom row, so inserted rows will be included
    Set tmpCell = currentSheet.Cells(topRow + 1, eDLDV.COL_PEPADDEND)
    tmpCell.Interior.Color = RGB(230, 244, 5)   '#E6E905
    tmpCell.Font.Bold = True
    tmpCell.Formula = "=CONCAT(""PEP"",CHAR(10),""Mbit"",CHAR(10),TEXT(" _
                    & "SUM(AB" & Trim(topRow + 2) & ":AB" & Trim(bottomRow) & ")" _
                    & ",""0.00""))"
    
    Set tmpCell = currentSheet.Cells(topRow + 1, eDLDV.COL_SWAPADDEND)
    tmpCell.Interior.Color = RGB(230, 244, 5)   '#E6E905
    tmpCell.Font.Bold = True
    tmpCell.Formula = "=CONCAT(""SWA"",CHAR(10),""Mbit"",CHAR(10),TEXT(" _
                    & "SUM(AC" & Trim(topRow + 2) & ":AC" & Trim(bottomRow) & ")" _
                    & ",""0.00""))"

    ' Loop through every line array element extracted from the file
    For lineIdx = LBound(fileLines) To UBound(fileLines)
        
        doCacheLine = False
        
        ' Trim outer leading/trailing margin whitespace; replace backslash delimiter with pipe
        cleanLine = Replace(Trim(fileLines(lineIdx)), "\", "|")
        
        ' Neither process nor cache blank lines
        If Len(cleanLine) = 0 Then GoTo nextLineIdx_cacheCheck
        
            ' Replace all multi-space gaps with unique delimiter backslash character "\"
        cleanLine = regEx.Replace(cleanLine, "\")
        
        ' Split the line using the backslash delimiter
        dataArray = Split(cleanLine, "\")
        
        ' Neither process nor cache a line if it contains other than 6 tokens
        If (UBound(dataArray) - LBound(dataArray)) <> 5 Then GoTo nextLineIdx_cacheCheck
            
        ' If it's the header row, it skips checks (i through iv) automatically
        If isFirstValidLine Then
            
            ' Header Logic: Replace remaining single spaces within the token with a line break
            For i = 0 To UBound(dataArray)
                cleanToken = Replace(dataArray(i), " ", vbCrLf)
                currentSheet.Cells(targetRow, eDLDV.COL_DLDVLEFT + i).Value = cleanToken
            Next i
            
            With currentSheet.Rows(targetRow)
                .WrapText = True
                .AutoFit
            End With
            
            ' Headers for TrackID through difference columns
            For i = eDLDV.COL_TRK_ID To eDLDV.COL_DIFF
                currentSheet.Cells(targetRow, i).Formula = "=" & currentSheet.Cells(1, i).Address(True, False)
            Next i
            
            ' Extract load5 (YYDOY) from SCI DLDV filename (YYDOY_#...sci_dldv)
            Dim load5 As String
            load5 = Left(CreateObject("Scripting.FileSystemObject").GetFileName(filePath), 7)
            If load5 Like "#####_#" Then
                load5 = Left(load5, 5)
            Else
                load5 = "?????"
            End If
            currentSheet.Cells(topLeftCell.Row, eDLDV.COL_TRK_ID).Value = load5
            
            isFirstValidLine = False
            targetRow = targetRow + 1

            GoTo nextLineIdx_cacheCheck
            
        End If ' If isFirstValidLine ... Else
        
        ' To here, this is not the header

        ' Assume line will fail validations and be cached with rejected line display
        doCacheLine = True
        
        ' --- Data Row Multi-Step Validations ---
        
        ' (iii) Check first two tokens match Track ID and Start UTC pattern
        If Not Left(dataArray(0), 9) Like "TRK_###_#" Then GoTo nextLineIdx_cacheCheck
        If Not dataArray(1) Like "####-###T##:##:##" Then GoTo nextLineIdx_cacheCheck
        
        ' (i & ii) Validate last four tokens (indices 2, 3, 4, 5) evaluate to Double and are > 0
        For i = 2 To 5
            If Not IsNumeric(dataArray(i)) Then GoTo nextLineIdx_cacheCheck
            tokenVal = CDbl(dataArray(i))
            If tokenVal <= 0 Then GoTo nextLineIdx_cacheCheck
        Next i
        
        ' --- Output routing depending on validation status ---
        ' Stream verified elements straight into target spreadsheet columns
        For i = 0 To UBound(dataArray)
            currentSheet.Cells(targetRow, eDLDV.COL_DLDVLEFT + i).Value = dataArray(i)
        Next i
        
        ' Add per-row formulas
        
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_SDT1HSK4)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_SWAPRATE)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_STARTUTC)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_ENDUTC)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_TRK_START)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_TRK_ID)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_ENDMET)     ' Assume forward calc
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_SECONDS)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_CALCBYTES)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_PWR_ON)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_TOTCALC)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_AVAIL)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_DIFF)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_PEPSWAFLAG)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_TRKMBIT)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_PEPADDEND)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_SWAPADDEND)
        anCell_dldv currentSheet.Cells(targetRow, eDLDV.COL_TRKMBITS), sTwo:=pctAddress
        
        ' ApID-ish compressed packet sizes
        For targetCol = eDLDV.COL_PKSZ_TA To eDLDV.COL_PKSZ_N3
            anCell_dldv currentSheet.Cells(targetRow, targetCol)
        Next targetCol
        
        targetRow = targetRow + 1
        
        doCacheLine = False   ' Success; skip caching of this line

nextLineIdx_cacheCheck:
        If doCacheLine Then
            cacheLines.Add fileLines(lineIdx)
        End If
    Next lineIdx

    ' --- Post-Process Loop Cache Outputs ---
    ' Check if any bad rows were trapped during parsing
    If cacheLines.Count > 0 Then
        
        ' Place the label string in the current row before printing the array block below it
        currentSheet.Cells(targetRow, eDLDV.COL_DLDVLEFT).Value = "Rejected lines follow:"
        
        ' Advance down past our labeled spacing row
        targetRow = targetRow + 1
        
        ' Dump the cached lines sequentially into the column matching our initial topLeftCell anchor
        For Each cachedItem In cacheLines
            currentSheet.Cells(targetRow, eDLDV.COL_DLDVLEFT).Value = CStr(cachedItem)
            targetRow = targetRow + 1
        Next cachedItem
        
    End If
    success = True
End Sub

' Fill ancillary cell with formula
Private Sub anCell_dldv(ByVal destCell As Range, Optional sTwo As String = "")
    Dim iRow As Long
    Dim iCol As Long
    Dim sRow As String
    Dim sCol As String
    Const fR As String = "\rOW\"
    Const fC As String = "\cOL\"
    Const fT As String = "\tWO\"
    Dim sF As String
    
    iRow = destCell.Row
    sRow = Trim(iRow)
    iCol = destCell.Column
    sCol = Split(destCell.Address(True, True), "$")(1)
    Select Case iCol
    
    Case eDLDV.COL_SDT1HSK4
        ' Turn on SWAP data types (SDT1 or SDT1HSK4) IFF data rate is not blank
        ' Column J:  =IF(LEFT($K18,4)="<=RT",IF(RIGHT($K18,4)="noHK",LEFT(J$1,4),J$1),IF($K18="","","???=>"))
        sF = "=IF(LEFT($K\rOW\,4)=""<=RT"",IF(RIGHT($K\rOW\,4)=""noHK"",LEFT(J$1,4),J$1),IF($K\rOW\="""","""",""???=>""))"
    
    Case eDLDV.COL_SWAPRATE
        ' SWAP data rate, right-clickable, name chosen from T2:T6; start with blank
        ' Column K:  =$T$6
        sF = ""
    
    Case eDLDV.COL_STARTUTC
        ' Convert start MET, if present, to UTC
        ' Column L:  =IF(ISNUMBER(Q18),IF(Q18>400000000,MID(met2utc(Q18),3,12),""),"")
        sF = "=IF(ISNUMBER(Q\rOW\),IF(Q\rOW\>400000000,MID(met2utc(Q\rOW\),3,12),""""),"""")"
    
    Case eDLDV.COL_ENDUTC
        ' Convert end MET, if present, to UTC
        ' Column M:  =IF(ISNUMBER(R18),IF(R18>400000000,MID(met2utc(R18),3,12),""),"")
        sF = "=IF(ISNUMBER(R\rOW\),IF(R\rOW\>400000000,MID(met2utc(R\rOW\),3,12),""""),"""")"
    
    Case eDLDV.COL_TRK_START
        ' Subtract 15 minutes from track start UTC as DOY/HH:MM
        ' Column O:  =MID(deltautc($AI18),6,9)
        sF = "=MID(deltautc($AI\rOW\),6,9)"

    Case eDLDV.COL_TRK_ID
        ' Extract DOY_# from Track ID (TRK_DOY_#)
        ' Column P:  =MID(AH18,5,5)
        sF = "=MID(AH\rOW\,5,5)"
        
    Case eDLDV.COL_STARTMET
        ' Back calculation of start MET from end MET
        ' Column Q:  =R18-W18/devrate(E18:K18,R18)
        sF = "=R\rOW\+W\rOW\/devrate(E\rOW\:K\rOW\,R\rOW\)"
        
    Case eDLDV.COL_ENDMET
        ' Forward calculation of end MET from start MET
        ' Column R:  =Q18+W18/devrate(E18:K18,Q18)
        sF = "=Q\rOW\+W\rOW\/devrate(E\rOW\:K\rOW\,Q\rOW\)"

    Case eDLDV.COL_SECONDS
        ' duration"  end MET - start MET
        ' Column S:  =R18-Q18
        sF = "=R\rOW\-Q\rOW\"

    Case eDLDV.COL_CALCBYTES
        ' Calculate bytes played back:  duration * rate
        ' Column T:  =S18*IF(OR(EXACT($Y18,"PEP"),EXACT($Y18,"SWA")),devrate(E18:K18,$Q18),0)
        sF = "=S\rOW\*IF(OR(EXACT($Y\rOW\,""PEP""),EXACT($Y\rOW\,""SWA"")),devrate(E\rOW\:K\rOW\,$Q\rOW\),0)"

    Case eDLDV.COL_PWR_ON
        ' Assume a power on is not included
        ' Column U:  =0
        sF = "=0"
        
    Case eDLDV.COL_TOTCALC
        ' Add power on bytes to calculated bytes
        ' Column V:  =T18+IF($Y18="PEP",$U18*$U$2,0)
        sF = "=T\rOW\+IF($Y\rOW\=""PEP"",$U\rOW\*$U$2,0)"

    Case eDLDV.COL_AVAIL
        ' Get bytes available from Mbits in SCI DLDV column
        ' Column W:  =AN18*1000000/8
        sF = "=AN\rOW\*1000000/8"

    Case eDLDV.COL_DIFF
        ' Add power on bytes to calculated bytes
        ' Column X:  =W18-V18
        sF = "=W\rOW\-V\rOW\"

    Case eDLDV.COL_PEPSWAFLAG
        ' PEP or SWA flag
        ' Column Y:  =IF($L18<>"",IF($M18<>"",IF(XOR(TEXTJOIN("",TRUE,$E18:$I18)<>"",TEXTJOIN("",TRUE,$J18:$K18)<>""),IF(TEXTJOIN("",TRUE,$J18:$K18)="","PEP","SWA"),""),""),"")
        sF = "=IF($L\rOW\<>"""",IF($M\rOW\<>"""",IF(XOR(TEXTJOIN("""",TRUE,$E\rOW\:$I\rOW\)<>"""",TEXTJOIN("""",TRUE,$J\rOW\:$K\rOW\)<>""""),IF(TEXTJOIN("""",TRUE,$J\rOW\:$K\rOW\)="""",""PEP"",""SWA""),""""),""""),"""")"
        
    Case eDLDV.COL_TRKMBIT
        ' Track Mbit value from column AN
        ' Column AA:  =IF(ISNUMBER($AN18),AN18,"")
        sF = "=IF(ISNUMBER($AN\rOW\),AN\rOW\,"""")"

    Case eDLDV.COL_PEPADDEND
        ' PEPSSI total calculated bytes as Mbits
        ' Column AB:  =IF(AND(ISNUMBER(V18),EXACT(Y18,"PEP")),V18,0)*8/1000000
        sF = "=IF(AND(ISNUMBER(V\rOW\),EXACT(Y\rOW\,""PEP"")),V\rOW\*8/1000000,"""")"

    Case eDLDV.COL_SWAPADDEND
        ' Column AC:  =IF(AND(ISNUMBER(V18),EXACT(Y18,"SWA")),V18,0)*8/1000000
        sF = "=IF(AND(ISNUMBER(V\rOW\),EXACT(Y\rOW\,""SWA"")),V\rOW\*8/1000000,"""")"
    
    Case eDLDV.COL_TRKMBITS
        ' Add fraction to Mbytes, convert to Mbits
        ' Column AN:  =AL18*8*(100+AN$11)/100
        sF = "=AL\rOW\*8*(100+\tWO\)/100"
    
    Case eDLDV.COL_PKSZ_TA, eDLDV.COL_PKSZ_BRD, eDLDV.COL_PKSZ_ST, eDLDV.COL_PKSZ_N1, eDLDV.COL_PKSZ_N2, eDLDV.COL_PKSZ_N3
        ' Duplicate default bytes per compressed packet from Row 3
        ' Column AS:  =AS$3
        sF = "=\cOL\$3"

    Case Else
        Exit Sub

    End Select

    If sTwo <> "" Then
        sF = Replace(sF, fT, sTwo, , , vbBinaryCompare)
    End If
    
    If Left(sF, 1) = "=" Then
        With destCell
            sF = Replace(sF, fC, sCol, , , vbBinaryCompare)
            .Formula = Replace(sF, fR, sRow, , , vbBinaryCompare)
            If eDLDV.COL_STARTUTC <= iRow And iRow <= eDLDV.COL_TRK_ID Then
                .Font.Bold = True
            End If
            .HorizontalAlignment = xlCenter
        End With
    End If
    
End Sub

Public Sub insertRow_dldv()
    Dim ws As Worksheet
    Dim diffCell As Range
    Dim sError As String
    sError = "Unknown error"
    
    On Error GoTo insertRowError
    
    ' Validate the selected cell as a difference cell for a row
    Const SINA As String = "Selection is not a "
    If TypeName(Selection) <> "Range" Then
        sError = SINA & "cell"
    Else
        Set diffCell = Selection
        If diffCell.Count <> 1 Then
            
            sError = SINA & "single cell"
        
        ElseIf diffCell.Column <> eDLDV.COL_DIFF Then
            
            sError = SINA & "single cell in the [difference] column"
        
        ElseIf Not IsNumeric(diffCell) Then
            
            sError = SINA & "cell with a number"
        
        ElseIf diffCell.Value < 1 Then
            
            sError = SINA & "value greater than 0"
        
        End If
    End If
    If Left(sError, Len(SINA)) = SINA Then GoTo insertRowError

    Set ws = diffCell.Worksheet

    Dim upperRow As Long
    Dim targetRow As Long
    upperRow = diffCell.Row
    targetRow = upperRow + 1
    
    ws.Rows(targetRow).EntireRow.Insert
    
    ' Per-row formulas
                                                            ' B:I - leave PEPSSI data types blank
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_SDT1HSK4)     ' J
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_SWAPRATE)     ' K - Does nothing
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_STARTUTC)     ' L
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_ENDUTC)       ' M - skip N; see O below
                                                            '   - skip P track ID and Q start MET
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_ENDMET)       ' R - assume forward calc
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_SECONDS)      ' S
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_CALCBYTES)    ' T
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_PWR_ON)       ' U
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_TOTCALC)      ' V - see W below
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_DIFF)         ' X
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_PEPSWAFLAG)   ' Y
    'anCell_dldv ws.cells(targetRow, eDLDV.COL_TRKMBIT)      ' AA - skip AN copy since there are no DLDV data
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_PEPADDEND)    ' AB
    anCell_dldv ws.Cells(targetRow, eDLDV.COL_SWAPADDEND)   ' AC
                                                            ' - Skip DLDV data
    
    ' Added-row formulas
    
    ws.Cells(targetRow, eDLDV.COL_TRK_START) = "..."        ' O - P track ID left blank above
    
    ws.Cells(targetRow, eDLDV.COL_AVAIL).Formula = _
                    "=" & diffCell.Address(False, False)    ' W - get bytes avail from previous row
    
    Exit Sub
    
insertRowError:
    If Err.Number <> 0 Then
        sError = sError & vbCrLf _
            & Replace(Replace("Error[\nUM\]:  \dESCR\", "\nUM\", Trim(Err.Number)), "\dESCR\", Err.Description)
    End If
    MsgBox "Did not insert a row:  " & sError, vbOKOnly
End Sub


Public Sub dldvtesting()
    Dim ws As Worksheet
    Set ws = ActiveSheet
    Dim r As Range
    Set r = ws.Range(ws.Cells("L17"))
    Debug.Print ws.Name
    Debug.Print r.Address(False, False, xlA1, True, "")
End Sub


' Generate cases in Sub anCell_dldv() from formulae in Worksheet dev
Sub exportFormulas()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("dev")
    Dim Cells As Range
    Const sRow As String = "18"
    Const fRow As String = "\rOW\"
    Dim colName As String
    Dim colVarName As String
    Set Cells = ws.Range(Replace("A\rOW\:AN\rOW\", fRow, sRow))
    Dim sell As Range
    Dim formyula As String
    For Each sell In Cells
        colName = Replace(sell.Address(False, False), sRow, "")
        formyula = sell.Formula
        If Left(formyula, 1) <> "=" Then GoTo nextSell
        Debug.Print vbCrLf & vbTab & vbTab & "' Column " & colName & ":  " & formyula
        Debug.Print vbTab & vbTab & "sF = """;
        Debug.Print Replace(Replace(formyula, sRow, fRow), """", """""") & """"
nextSell:
    Next sell
End Sub

