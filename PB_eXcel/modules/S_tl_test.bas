Option Explicit

Public Sub tl_test()
    Dim wsTemplate As Worksheet
    Set wsTemplate = ThisWorkbook.Worksheets("_tl_template")
    Dim dataTypes As Range
    Set dataTypes = wsTemplate.Range("F1:L2")
    
    Dim metStart As Long
    Dim metStop As Long
    metStart = 500017917  ' 21-328/00:00:00
    
    tl_init metStart - (86400 * 10), metStart - (86400 * 10) + 3600
    tl_init metStart, metStart + 3600
    tl_init metStart + (86400 * 10), metStart + (86400 * 10) + 3600

    tl_appendRow metStart + 1800       ' should fail
    tl_appendRow metStart + 7200
    tl_appendRow metStart + 7200       ' should fail

    tl_playback metStart + 600, metStart + 3000, dataTypes.Rows(1)  ' 10-50min       DT1     DT3
    tl_playback metStart + 1200, metStart + 2400, dataTypes.Rows(2) ' 20-40min  HSK3     DT2     DT4
    tl_playback metStart + 300, metStart + 900, dataTypes.Rows(2)   '  5-15min  HSK3     DT2     DT4

End Sub


