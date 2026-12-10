Option Explicit


Sub ExportRules()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("dev")     ' or = ActiveSheet?
    
    Dim fd As Object
    Dim filePath As String
    ' Create a report sheet to hold the exported rule details
    ' 1. Open the file selection dialog
    filePath = Application.GetSaveAsFilename( _
        InitialFileName:=ws.Name & ".rules" _
        , FileFilter:="Rules Files (*.rules), *.rules" _
        , Title:="Selece Destination and Type File Name" _
        )
    If filePath = "False" Then Exit Sub
    
    Dim fileNum As Integer
    fileNum = FreeFile
    Open filePath For Output As #fileNum
    
    On Error Resume Next ' Avoid errors if a specific rule type lacks a formula property

    Const SEP As String = vbCrLf & vbTab
    
    Dim reportSheet As Worksheet
    Dim rule As FormatCondition
    Dim rowCount As Long
    Dim sRow As String
    Dim s As String
    Print #fileNum, "0" & vbTab & "Worksheet" & vbTab & Trim(ws.Name) & vbTab & Trim(ws.CodeName)
    rowCount = 1

    ' Loop through all conditional formatting rule objects
    For Each rule In ws.Cells.FormatConditions
        sRow = Trim(rowCount)
        Print #fileNum, sRow
        With rule
            
            s = "N/A"
            s = Trim(.AppliesTo.Address)
            Print #fileNum, sRow & vbTab & ".AppliesTo.Address" & vbTab & s
            
            s = "N/A"
            s = Trim(.AppliesTo.Address)
            Print #fileNum, sRow & vbTab & "TypeName(rule)" & vbTab & Trim(TypeName(rule))
            
            s = "N/A"
            s = Trim(.StopIfTrue)
            Print #fileNum, sRow & vbTab & ".StopIfTrue" & vbTab & s
            
            s = "N/A"
            s = Trim(.Formula1)
            Print #fileNum, sRow & vbTab & ".Formula1" & vbTab & s
            
            s = "N/A"
            s = Trim(.Formula2)
            Print #fileNum, sRow & vbTab & ".Formula2" & vbTab & s
            
            If .Interior.ColorIndex <> xlColorIndexNone Then
                s = "N/A"
                s = "&H" & Trim(Hex(.Interior.Color))
                Print #fileNum, sRow & vbTab & ".Interior.Color" & vbTab & s
            End If
            
            If .Font.ColorIndex <> xlColorIndexAutomatic Then
                s = "N/A"
                s = "&H" & Trim(Hex(.Font.Color))
                Print #fileNum, sRow & vbTab & ".Font.Color" & vbTab & s
            End If
            
            If .Font.Strikethrough Then
                s = "N/A"
                s = Trim(.Font.Strikethrough)
                Print #fileNum, sRow & vbTab & ".Font.Strikethrough " & vbTab & s
            End If
            
            If .Font.Bold Then
                s = "N/A"
                s = Trim(.Font.Bold)
                Print #fileNum, sRow & vbTab & ".Font.Bold " & vbTab & s
            End If
            
            Const sTrue As String = "True"
            Dim B As Border
            Set B = .Borders(xlEdgeLeft)
                       
            If .Borders(xlEdgeLeft).ColorIndex <> xlColorIndexNone Then
                Print #fileNum, sRow & vbTab & ".Borders(xlEdgeLeft)" & vbTab & sTrue
            End If
                       
            If .Borders(xlEdgeRight).ColorIndex <> xlColorIndexNone Then
                Print #fileNum, sRow & vbTab & ".Borders(xlEdgeRight)" & vbTab & sTrue
            End If
            
            If .Borders(xlEdgeTop).ColorIndex <> xlColorIndexNone Then
                Print #fileNum, sRow & vbTab & ".Borders(xlEdgeTop)" & vbTab & sTrue
            End If
            
            If .Borders(xlEdgeBottom).ColorIndex <> xlColorIndexNone Then
                Print #fileNum, sRow & vbTab & ".Borders(xlEdgeBottom)" & vbTab & sTrue
            End If
            
            rowCount = rowCount + 1
        End With
    Next rule
    On Error GoTo 0
    
    Close #fileNum
    
End Sub
