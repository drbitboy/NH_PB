Option Explicit

Sub DumpAllCodeGuaranteed()
    Dim vbProj As Object
    Dim vbComp As Object
    Dim exportPath As String
    Dim fileName As String
    Dim codeText As String
    Dim f As Integer
    Dim folderPicker As FileDialog
    Dim lineCount As Long
    
    ' Ask user for a folder
    Set folderPicker = Application.FileDialog(msoFileDialogFolderPicker)
    With folderPicker
        .Title = "Select folder to dump all VBA code"
        If .Show <> -1 Then Exit Sub
        exportPath = .SelectedItems(1)
    End With
    
    If Right$(exportPath, 1) <> "\" Then
        exportPath = exportPath & "\"
    End If
    
    Set vbProj = ThisWorkbook.VBProject
    
    For Each vbComp In vbProj.VBComponents
        
        ' Build filename based on component type
        Select Case vbComp.Type
            Case 1: fileName = vbComp.Name & ".bas"   ' Standard module
            Case 2: fileName = vbComp.Name & ".cls"   ' Class module
            Case 3: fileName = vbComp.Name & ".frm"   ' UserForm (code only)
            Case Else: fileName = vbComp.Name & ".txt" ' Sheet modules + ThisWorkbook
        End Select
        
        ' Safely check for a CodeModule
        On Error Resume Next
        lineCount = vbComp.CodeModule.CountOfLines
        If Err.Number <> 0 Then
            ' Component has no code module
            Err.Clear
            codeText = ""
        Else
            If lineCount > 0 Then
                codeText = vbComp.CodeModule.Lines(1, lineCount)
            Else
                codeText = ""
            End If
        End If
        On Error GoTo 0
        
        ' Write to file
        f = FreeFile
        Open exportPath & fileName For Output As #f
        Print #f, codeText
        Close #f
        
    Next vbComp
    
    MsgBox "All VBA code dumped successfully.", vbInformation
End Sub

