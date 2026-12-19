'===============================================================================
' S_PlaybacksMacro
'
' Entry point:  ProcessPlaybacks
'
' Validates the active worksheet ("Playbacks") header row, then validates each
' data row.  Every valid row is passed to tl_playback as three Range arguments:
'     1) cell under PbkStartMET
'     2) cell under PbkEndMET
'     3) the seven cells in columns S through Y on that row
' Invalid rows raise a popup:  [Skip this row]  /  [Cancel]
'===============================================================================
Option Explicit
Option Compare Binary          ' case-sensitive comparisons and Like patterns

Private Const SHEET_NAME As String = "Playbacks"

' Indices into the required-header list (see RequiredHeaders)
Private Const H_SOURCE_NAME As Long = 0
Private Const H_GRTUTC As Long = 1
Private Const H_SCUTC As Long = 2
Private Const H_MET As Long = 3
Private Const H_CMDSTR As Long = 4
Private Const H_CMDARG2 As Long = 5
Private Const H_PBKSTART As Long = 6
Private Const H_PBKEND As Long = 7
Private Const H_HSK3 As Long = 8      ' start of contiguous block
Private Const H_LAST As Long = 14     ' SDT1
Private Const oldARG3_COLS As String = "S:Y"   ' tl_playback 3rd argument columns
Private Const ARG3_COLS As String = "I:O"   ' tl_playback 3rd argument columns

'-------------------------------------------------------------------------------
' Win32 hook used to relabel MsgBox buttons as "Skip this row" / "Cancel"
'-------------------------------------------------------------------------------
Private Const WH_CBT As Long = 5
Private Const HCBT_ACTIVATE As Long = 5
Private Const IDOK As Long = 1
Private Const IDCANCEL As Long = 2

#If Mac Then
    ' No Win32 hook on Mac; plain OK/Cancel MsgBox with explanatory text is used.
#ElseIf VBA7 Then
    Private Declare PtrSafe Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" _
        (ByVal idHook As Long, ByVal lpfn As LongPtr, ByVal hmod As LongPtr, _
         ByVal dwThreadId As Long) As LongPtr
    Private Declare PtrSafe Function UnhookWindowsHookEx Lib "user32" _
        (ByVal hHook As LongPtr) As Long
    Private Declare PtrSafe Function CallNextHookEx Lib "user32" _
        (ByVal hHook As LongPtr, ByVal nCode As Long, ByVal wParam As LongPtr, _
         ByVal lParam As LongPtr) As LongPtr
    Private Declare PtrSafe Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare PtrSafe Function SetDlgItemText Lib "user32" Alias "SetDlgItemTextA" _
        (ByVal hDlg As LongPtr, ByVal nIDDlgItem As Long, ByVal lpString As String) As Long
    Private mHook As LongPtr
#Else
    Private Declare Function SetWindowsHookEx Lib "user32" Alias "SetWindowsHookExA" _
        (ByVal idHook As Long, ByVal lpfn As Long, ByVal hmod As Long, _
         ByVal dwThreadId As Long) As Long
    Private Declare Function UnhookWindowsHookEx Lib "user32" _
        (ByVal hHook As Long) As Long
    Private Declare Function CallNextHookEx Lib "user32" _
        (ByVal hHook As Long, ByVal nCode As Long, ByVal wParam As Long, _
         ByVal lParam As Long) As Long
    Private Declare Function GetCurrentThreadId Lib "kernel32" () As Long
    Private Declare Function SetDlgItemText Lib "user32" Alias "SetDlgItemTextA" _
        (ByVal hDlg As Long, ByVal nIDDlgItem As Long, ByVal lpString As String) As Long
    Private mHook As Long
#End If

'===============================================================================
' Main entry point
'===============================================================================
Public Sub ProcessPlaybacks()
    Dim ws As Worksheet
    Dim req As Variant
    Dim cols() As Long
    Dim errMsg As String
    Dim lastRow As Long, r As Long, k As Long, rr As Long
    Dim reasons As String
    Dim nPassed As Long, nSkipped As Long
    Dim cancelled As Boolean
    Dim nData As Long
    Dim oldStatusBar As Variant
    Dim oldScreenUpdating As Boolean, oldEnableEvents As Boolean
    Dim oldCalculation As XlCalculation
    Dim maxCol As Long
    Dim data As Variant

    '--- Active sheet must be a worksheet named "Playbacks" ---------------------
    If TypeName(ActiveSheet) <> "Worksheet" Then
        MsgBox "The active sheet is not a worksheet.", vbCritical, "ProcessPlaybacks"
        Exit Sub
    End If
    Set ws = ActiveSheet
    If ws.Name <> SHEET_NAME Then
        MsgBox "Active worksheet must be named """ & SHEET_NAME & """." & vbLf & _
               "Current worksheet: """ & ws.Name & """", vbCritical, "ProcessPlaybacks"
        Exit Sub
    End If

    '--- Header row ------------------------------------------------------------
    req = RequiredHeaders()
    errMsg = LocateHeaders(ws, req, cols)
    If Len(errMsg) > 0 Then
        MsgBox "Worksheet """ & ws.Name & """ header row is not valid:" & vbLf & vbLf & _
               errMsg, vbCritical, "ProcessPlaybacks"
        Exit Sub
    End If

    '--- Last data row = lowest non-empty cell in any required column ----------
    lastRow = 1
    For k = 0 To H_LAST
        rr = ws.Cells(ws.Rows.Count, cols(k)).End(xlUp).Row
        If rr > lastRow Then lastRow = rr
    Next k
    If lastRow < 2 Then
        MsgBox "No data rows found below the header.", vbInformation, "ProcessPlaybacks"
        Exit Sub
    End If

    '--- Read all data rows into an array with one call ------------------------
    ' Columns 1..maxCol cover every required column.  There are always at least
    ' 14 columns, so .Value always returns a 2-D array (never a single value).
    maxCol = 1
    For k = 0 To H_LAST
        If cols(k) > maxCol Then maxCol = cols(k)
    Next k
    data = ws.Range(ws.Cells(2, 1), ws.Cells(lastRow, maxCol)).Value

    '--- Speed up Excel while processing; settings are restored in CleanUp -----
    oldStatusBar = Application.DisplayStatusBar
    oldScreenUpdating = Application.ScreenUpdating
    oldEnableEvents = Application.EnableEvents
    oldCalculation = Application.Calculation
    On Error GoTo CleanUp           ' always restore Excel settings

    Application.DisplayStatusBar = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    '--- Data rows -------------------------------------------------------------
    nData = lastRow - 1

    For r = 2 To lastRow
        Application.StatusBar = ws.Name & ":  processing row " & (r - 1) & " of " & nData & _
                                "  (sheet row " & r & ")"
        reasons = ValidateRow(data, r - 1, ws, r, req, cols)
        If Len(reasons) = 0 Then
            tl_playback ws.Cells(r, cols(H_PBKSTART)), _
                        ws.Cells(r, cols(H_PBKEND)), _
                        Intersect(ws.Rows(r), ws.Columns(ARG3_COLS))
            nPassed = nPassed + 1
        Else
            If AskSkipOrCancel(ws.Name, r, reasons) Then
                nSkipped = nSkipped + 1
            Else
                cancelled = True
                Exit For
            End If
        End If
        Application.StatusBar = ws.Name & ":  completed row " & (r - 1) & " of " & nData & _
                                "  (sheet row " & r & ")"
        DoEvents                    ' let Excel repaint the status bar
    Next r

    Debug.Print "ProcessPlaybacks: " & nPassed & " row(s) passed to tl_playback, " & _
                nSkipped & " skipped" & IIf(cancelled, ", cancelled at row " & r, "") & "."

CleanUp:
    Application.StatusBar = False   ' hand the status bar back to Excel
    Application.DisplayStatusBar = oldStatusBar
    Application.Calculation = oldCalculation
    Application.EnableEvents = oldEnableEvents
    Application.ScreenUpdating = oldScreenUpdating
    If Err.Number <> 0 Then
        ' Re-raise anything (e.g. from tl_playback) after restoring settings
        Err.Raise Err.Number, Err.Source, Err.Description
    End If
End Sub

'===============================================================================
' Required headers (whitespace-free, case-sensitive).
' Index 0 must be in column A; indices H_HSK3..H_LAST must be contiguous.
'===============================================================================
Private Function RequiredHeaders() As Variant
    RequiredHeaders = Array("Source.Name", "GRTUTC", "S/CUTC", "MET", "CommandStr", "CommandArg2", _
                            "PbkStartMET", "PbkEndMET", _
                            "HSK3", "DT1", "DT2", "DT3", "DT4", _
                            "SDT1", "HSK4")
End Function

'===============================================================================
' Find the column of each required header.  Returns "" on success, otherwise a
' description of every problem found.
'===============================================================================
Private Function LocateHeaders(ByVal ws As Worksheet, ByVal req As Variant, _
                               ByRef cols() As Long) As String
    Dim lastCol As Long, c As Long, k As Long, nFound As Long
    Dim hdr() As String
    Dim errs As String

    ReDim cols(0 To H_LAST)
    lastCol = ws.Cells(1, ws.Columns.Count).End(xlToLeft).Column
    ReDim hdr(1 To lastCol)
    For c = 1 To lastCol
        hdr(c) = StripAllWhitespace(GetCellText(ws.Cells(1, c)))
    Next c

    ' Cell A1 must be GRTUTC
    If hdr(2) <> req(H_GRTUTC) Then
        errs = errs & "- Cell A2 must be """ & req(H_GRTUTC) & """ (found """ & hdr(1) & """)" & vbLf
    End If

    ' Each required header must appear exactly once
    For k = 0 To H_LAST
        nFound = 0
        For c = 1 To lastCol
            If hdr(c) = req(k) Then
                nFound = nFound + 1
                If nFound = 1 Then cols(k) = c
            End If
        Next c
        If nFound = 0 Then
            errs = errs & "- Missing header """ & req(k) & """" & vbLf
        ElseIf nFound > 1 Then
            errs = errs & "- Header """ & req(k) & """ appears " & nFound & " times" & vbLf
        End If
    Next k

    ' HSK3..HSK4 must be contiguous and in order
    If cols(H_HSK3) > 0 Then
        For k = H_HSK3 + 1 To H_LAST
            If cols(k) <> cols(H_HSK3) + (k - H_HSK3) Then
                errs = errs & "- Headers " & req(H_HSK3) & " through " & req(H_LAST) & _
                       " must be contiguous and in order (problem at """ & req(k) & """)" & vbLf
                Exit For
            End If
        Next k
    End If

    LocateHeaders = errs
End Function

'===============================================================================
' Validate one data row.  Returns "" if valid, else one line per failed cell.
'   data:  2-D array of the data block (row 1 of data = sheet row 2)
'   i:     row index into data
'   ws, r: worksheet and sheet row, used only to get display text for errors
'===============================================================================
Private Function ValidateRow(ByRef data As Variant, ByVal i As Long, _
                             ByVal ws As Worksheet, ByVal r As Long, _
                             ByVal req As Variant, ByRef cols() As Long) As String
    Dim k As Long, s As String, ok As Boolean
    Dim errs As String

    For k = 0 To H_LAST
        If IsError(data(i, cols(k))) Then
            s = ws.Cells(r, cols(k)).Text       ' e.g. "#N/A"; rare, so read the cell
        Else
            s = CStr(data(i, cols(k)))
        End If
        s = TrimWhitespace(s)
        Select Case k
            Case H_SOURCE_NAME
                ok = (s Like "*.xls*")
            Case H_GRTUTC, H_SCUTC
                ok = (s Like "### ##:##:##")
            Case H_MET, H_PBKSTART, H_PBKEND
                ok = IsPositiveDecimalInteger(s)
            Case H_CMDSTR
                ok = (s = "SSR_PBACK")
            Case H_CMDARG2
                ' Eight hexadecimal characters
                ok = (s Like "[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]" & _
                             "[0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f][0-9A-Fa-f]")
            Case Else       ' HSK3..HSK4
                If s = "" Then
                    ok = True
                Else
                    ok = (s = CStr(ws.Cells(1, cols(k))))
                End If
        End Select
        If Not ok Then
            If Len(s) > 30 Then s = Left$(s, 27) & "..."
            errs = errs & "  " & req(k) & ":  """ & s & """" & vbLf
        End If
    Next k

    ValidateRow = errs
End Function

'===============================================================================
' Popup for an invalid row.  Returns True = skip this row, False = cancel.
'===============================================================================
Private Function AskSkipOrCancel(ByVal sheetName As String, ByVal rowNum As Long, _
                                 ByVal reasons As String) As Boolean
    Dim msg As String
    Dim ans As VbMsgBoxResult

    msg = "Worksheet:  " & sheetName & vbLf & _
          "Row:  " & rowNum & vbLf & vbLf & _
          "Failed checks:" & vbLf & reasons

#If Mac Then
    msg = msg & vbLf & "OK = Skip this row;  Cancel = stop processing rows"
#Else
    mHook = SetWindowsHookEx(WH_CBT, AddressOf MsgBoxHookProc, 0, GetCurrentThreadId())
    If mHook = 0 Then   ' hook failed; explain the stock buttons instead
        msg = msg & vbLf & "OK = Skip this row;  Cancel = stop processing rows"
    End If
#End If

    ans = MsgBox(msg, vbOKCancel + vbExclamation + vbDefaultButton1, "Invalid Playbacks row")
    AskSkipOrCancel = (ans = vbOK)
End Function

#If Not Mac Then
'-------------------------------------------------------------------------------
' CBT hook: when the MsgBox activates, relabel its buttons, then unhook.
'-------------------------------------------------------------------------------
#If VBA7 Then
Private Function MsgBoxHookProc(ByVal nCode As Long, ByVal wParam As LongPtr, _
                                ByVal lParam As LongPtr) As LongPtr
#Else
Private Function MsgBoxHookProc(ByVal nCode As Long, ByVal wParam As Long, _
                                ByVal lParam As Long) As Long
#End If
    If nCode = HCBT_ACTIVATE Then
        SetDlgItemText wParam, IDOK, "Skip this row"
        SetDlgItemText wParam, IDCANCEL, "Cancel"
        UnhookWindowsHookEx mHook
        mHook = 0
        MsgBoxHookProc = 0
    Else
        MsgBoxHookProc = CallNextHookEx(mHook, nCode, wParam, lParam)
    End If
End Function
#End If

'===============================================================================
' Helpers
'===============================================================================

' Cell value as a string; error values (#N/A etc.) become their display text.
Private Function GetCellText(ByVal Cell As Range) As String
    If IsError(Cell.Value) Then
        GetCellText = Cell.Text
    Else
        GetCellText = CStr(Cell.Value)
    End If
End Function

Private Function IsWhitespaceChar(ByVal ch As String) As Boolean
    Dim code As Long
    code = AscW(ch)
    IsWhitespaceChar = (code <= 32) Or (code = 160)   ' controls, space, NBSP
End Function

' Remove every whitespace character (used for header matching).
Private Function StripAllWhitespace(ByVal s As String) As String
    Dim i As Long, ch As String, out As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If Not IsWhitespaceChar(ch) Then out = out & ch
    Next i
    StripAllWhitespace = out
End Function

' Remove leading and trailing whitespace only (used for data values).
Private Function TrimWhitespace(ByVal s As String) As String
    Dim i As Long, j As Long
    i = 1: j = Len(s)
    Do While i <= j
        If Not IsWhitespaceChar(Mid$(s, i, 1)) Then Exit Do
        i = i + 1
    Loop
    Do While j >= i
        If Not IsWhitespaceChar(Mid$(s, j, 1)) Then Exit Do
        j = j - 1
    Loop
    If j >= i Then TrimWhitespace = Mid$(s, i, j - i + 1) Else TrimWhitespace = ""
End Function

' Digits only, at least one, and not zero.
Private Function IsPositiveDecimalInteger(ByVal s As String) As Boolean
    If Len(s) = 0 Then Exit Function
    If s Like "*[!0-9]*" Then Exit Function
    IsPositiveDecimalInteger = (Len(Replace(s, "0", "")) > 0)
End Function

'===============================================================================
' Placeholder for tl_playback -- uncomment ONLY if you do not already have one.
'===============================================================================
'Public Sub tl_playback(ByVal pbkStart As Range, ByVal pbkEnd As Range, ByVal flags As Range)
'    Debug.Print "tl_playback row " & pbkStart.Row & ": start=" & pbkStart.Value & _
'                " end=" & pbkEnd.Value & " flags=" & flags.Address(False, False)
'End Sub
