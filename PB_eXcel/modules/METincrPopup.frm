Private Sub UserForm_Initialize()
    ' 1. Configure slider ranges correctly with negative bounds
    scrValue.Min = -60
    scrValue.Max = 50
    scrValue.Value = 0
    lblSliderVal.Caption = "0"
    
    ' 2. Set default radio button selections
    ' Note: If optNeg3 was renamed to optNeg20 or OptZero in your visual form properties,
    ' update the line below to match an existing control name to avoid an Error 424 crash.
    optNeg3.Value = True
    OptBLTR.Value = True
End Sub

' Update label and auto-select radio button when slider moves
Private Sub scrValue_Change()
    lblSliderVal.Caption = CStr(scrValue.Value)
    optSlider.Value = True
End Sub

Private Sub scrValue_Scroll()
    scrValue_Change
End Sub

' Cancel Button Logic
Private Sub btnCancel_Click()
    Unload Me
End Sub

' OK Button Logic
Private Sub btnOK_Click()
    Dim selectedValue As Long
    Dim targetCell As Range
    Dim sourceCell As Range
    
    ' 1. Identify which value radio button is picked
    If optNeg20.Value Then selectedValue = -20
    If optNeg5.Value Then selectedValue = -5
    If optNeg3.Value Then selectedValue = -3
    If optNeg1.Value Then selectedValue = -1
    If OptZero.Value Then selectedValue = 0
    If OptPos1.Value Then selectedValue = 1
    If optPos3.Value Then selectedValue = 3
    If optPos5.Value Then selectedValue = 5
    If optPos20.Value Then selectedValue = 20
    If optSlider.Value Then selectedValue = scrValue.Value
    
    ' 2. Process logic based on Selected Direction
    If OptBLTR.Value Then
        ' Target: Bottom-Left cell of selection
        Set targetCell = Selection.Cells(Selection.Rows.Count, 1)
        ' Source: Top-Right cell of selection
        Set sourceCell = Selection.Cells(1, Selection.Columns.Count)

    ElseIf optTLBR.Value Then
        ' Target: Bottom-Right cell of selection
        Set targetCell = Selection.Cells(Selection.Rows.Count, Selection.Columns.Count)
        ' Source: Top-Left cell of selection
        Set sourceCell = Selection.Cells(1, 1)

    End If
    
    ' Safety Check: Only apply formula if target and source were successfully assigned
    If Not targetCell Is Nothing And Not sourceCell Is Nothing Then
        ' Formulates: TargetCell value = Source Cell Value plus Offset
        targetCell.Formula = "=" & sourceCell.Address(RowAbsolute:=False, ColumnAbsolute:=False) & "+(" & CStr(selectedValue) & ")"
    End If
    
    ' 3. Close the form
    Unload Me
End Sub

