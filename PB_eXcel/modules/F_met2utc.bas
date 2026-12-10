Option Explicit

Function met2utc(met As Double) As String
    ' Ensures the formula recalculates when sheet data change
    Application.Volatile

    Dim ws As Worksheet
    Dim xRange As Range, yRange As Range, configRange As Range
    Dim idx As Variant
    Dim x1 As Double, x2 As Double
    Dim y1 As Double, y2 As Double
    Dim interpolatedY As Double
    Dim offsetVal As Double
    Dim scaleFactor As Double
    Dim finalYDayRaw As Double
    Dim finalYDate As Date
    Dim doy As Long
    
    ' 1. Set worksheet
    On Error GoTo SheetError
    Set ws = Application.Range("sclk_data!A1").Worksheet
    On Error GoTo 0

    ' 2. Dynamically set ranges based on text definitions in A2, B2, and C2
    On Error GoTo RangeError
    Set xRange = ws.Range(ws.Range("A2").Text)
    Set yRange = ws.Range(ws.Range("B2").Text)
    Set configRange = ws.Range(ws.Range("C2").Text)
    On Error GoTo 0

    ' 3. Retrieve Date/Time Offset and Scale Factor from the evaluated config range
    offsetVal = CDbl(CDate(configRange.Cells(1).Value))
    scaleFactor = configRange.Cells(2).Value

    ' Check for division by zero on the scale factor
    If scaleFactor = 0 Then
        met2utc = "Error: Scale Factor is 0"
        Exit Function
    End If

    ' 4. Find the lower bound index using Excel's MATCH equivalent
    On Error Resume Next
    idx = Application.match(met, xRange, 1)
    On Error GoTo 0

    ' Handle errors or out-of-bounds cases
    If IsError(idx) Then
        met2utc = "Error: Below Range"
        Exit Function
    ElseIf idx >= xRange.Cells.Count Then
        met2utc = "Error: Above Range"
        Exit Function
    End If

    ' 5. Extract bounding points
    x1 = xRange.Cells(idx).Value
    x2 = xRange.Cells(idx + 1).Value
    y1 = yRange.Cells(idx).Value
    y2 = yRange.Cells(idx + 1).Value

    ' Check for division by zero
    If x2 = x1 Then
        met2utc = "Error: Div by 0"
        Exit Function
    End If
    
    ' 6. Perform Piecewise Linear Interpolation
    interpolatedY = y1 + ((met - x1) / (x2 - x1)) * (y2 - y1)
    
    ' 7. DIVIDE by Scale Factor to convert seconds BEFORE adding the Day Offset
    finalYDayRaw = (interpolatedY / scaleFactor) + offsetVal
    finalYDate = CDate(finalYDayRaw)

    ' 8. Calculate Day of Year (DOY)
    doy = Int(finalYDayRaw) - DateSerial(Year(finalYDate), 1, 1) + 1

    ' 9. Isolate fractional seconds to 6 decimal places
    Dim totalSeconds As Double
    Dim wholeSeconds As Double
    Dim fracSeconds As Double
    Dim fracString As String
    
    totalSeconds = (finalYDayRaw - Int(finalYDayRaw)) * 86400#
    wholeSeconds = Int(totalSeconds)
    fracSeconds = totalSeconds - wholeSeconds
    fracString = Format(fracSeconds, ".000000")

    ' 10. Construct the final precise string
    met2utc = Format(finalYDate, "yyyy-") & _
              Format(doy, "000") & _
              Format(wholeSeconds / scaleFactor, "/hh:mm:ss") & _
              fracString

    Exit Function

RangeError:
    met2utc = "Error: Invalid Range Definition"
    Exit Function
    
SheetError:
    ' This forces Excel to pop up the actual error message and highlight the broken line
    MsgBox "Error " & Err.Number & " (" & Err.Description & ")", vbCritical
    met2utc = "#ERR: " & Err.Description
    
    Exit Function
End Function

Function utc2met(utcArg As Variant) As Double
    ' Ensures the formula recalculates when sheet data change
    Application.Volatile

    Dim ws As Worksheet
    Dim xRange As Range, yRange As Range, configRange As Range
    Dim idx As Variant
    Dim x1 As Double, x2 As Double
    Dim y1 As Double, y2 As Double
    Dim interpolatedY As Double
    Dim offsetVal As Double
    Dim scaleFactor As Double

    ' 1. Set worksheet
    On Error GoTo SheetError
    Set ws = Application.Range("sclk_data!A1").Worksheet
    On Error GoTo 0

    ' 2. Dynamically set ranges based on text definitions in A2, B2, and C2
    On Error GoTo RangeError
    Set xRange = ws.Range(ws.Range("B2").Text)      ' s past epoch
    Set yRange = ws.Range(ws.Range("A2").Text)      ' MET
    Set configRange = ws.Range(ws.Range("C2").Text)
    On Error GoTo 0

    ' 3. Retrieve Date/Time Offset and Scale Factor from the evaluated config range
    offsetVal = CDbl(CDate(configRange.Cells(1).Value))
    scaleFactor = configRange.Cells(2).Value

    ' Check for multiplication by zero on the scale factor
    If scaleFactor = 0 Then
        utc2met = "Error: Scale Factor is 0"
        Exit Function
    End If
    
    ' 3.5 Convert input UTC in YYYY-DOY/HH:MM:SS
    Dim sUTC As String
    sUTC = Replace(Trim(utcArg), "T", "/")
    
    If Left(sUTC, 14) Like "####-###/##:##" Then
        ' sUTC = sUTC
    ElseIf Left(sUTC, 12) Like "##-###/##:##" Then
        sUTC = "20" & sUTC
    Else
        utc2met = "Error:  UTC[" & utcArg & "] is not of form [YY]YY-DOY/HH:MM[:SS.decimal]"
        Exit Function
    End If
    
    ' Combine (year, month=January, day-of-year), time
    Dim dayt As Date
    dayt = DateSerial(Left(sUTC, 4), 1, Int(Mid(sUTC, 6, 3))) + TimeValue(Mid(sUTC, 10, 8))
    
    Dim fracSeconds As Double
    Dim ptPos As Long
    ptPos = InStr(sUTC, ".")
    If ptPos > 0 Then
        fracSeconds = CDbl(Right(sUTC, 1 + Len(sUTC) - Int(ptPos)))
    Else
        fracSeconds = 0#
    End If
    
    
    ' Subtract J2000 epoch, convert to seconds
    Dim sPastEpoch As Double
    sPastEpoch = ((CDbl(dayt) - offsetVal) * scaleFactor) + fracSeconds
    
    ' 4. Find the lower bound index using Excel's MATCH equivalent
    On Error Resume Next
    idx = Application.match(sPastEpoch, xRange, 1)
    On Error GoTo 0

    ' Handle errors or out-of-bounds cases
    If IsError(idx) Then
        utc2met = "Error: Below Range"
        Exit Function
    ElseIf idx >= xRange.Cells.Count Then
        utc2met = "Error: Above Range"
        Exit Function
    End If

    ' 5. Extract bounding points
    x1 = xRange.Cells(idx).Value
    x2 = xRange.Cells(idx + 1).Value
    y1 = yRange.Cells(idx).Value
    y2 = yRange.Cells(idx + 1).Value

    ' Check for division by zero
    If x2 = x1 Then
        utc2met = "Error: Div by 0"
        Exit Function
    End If

    ' 6. Perform Piecewise Linear Interpolation
    interpolatedY = y1 + ((sPastEpoch - x1) / (x2 - x1)) * (y2 - y1)
    
    utc2met = Format(interpolatedY, "0")

    Exit Function

RangeError:
    utc2met = "Error: Invalid Range Definition"
    Exit Function
    
SheetError:
    ' This forces Excel to pop up the actual error message and highlight the broken line
    MsgBox "Error " & Err.Number & " (" & Err.Description & ")", vbCritical
    utc2met = "#ERR: " & Err.Description
    
    Exit Function
End Function

' Start with raw UTC string of form yyyy-doyThh:mm...
' - subtract some number of minutes (default -15)
' - Return string of form yyyy-DOY/hh:mm
Public Function deltautc(rawUTC As Variant, Optional rawdt_minutes As Variant = -15) As String
    
    ' Local copies of input arguments
    Dim sUTC As String
    Dim dt As Double
    Dim rtn
    rtn = ""
    On Error GoTo FuncError
    
    ' Convert UTC input to 14-character String
    ' Convert delta time in minutes to days
    sUTC = Left(rawUTC, 14)
    dt = CDbl(rawdt_minutes) / 1440#
    
    ' Check UTC input for format at yyyy-doyThh:mm
    rtn = "Input UTC[" & sUTC & "] is invalid, is not yyyy-doyTmm:mm..."
    If Not sUTC Like "####-###T##:##" Then GoTo FuncError

    ' Combine (year, month=January, day-of-year), time, and offset
    Dim dayt As Date
    dayt = DateSerial(Left(sUTC, 4), 1, Int(Mid(sUTC, 6, 3))) + TimeValue(Right(sUTC, 5)) + dt
    
    ' Reset return string so thrown error will put Err info into return value
    rtn = ""
    
    ' Extract year, month, day
    Dim yyyy As Integer
    Dim mm As Integer
    Dim dd As Integer
    yyyy = Year(dayt)
    mm = Month(dayt)
    dd = Day(dayt)
    
    ' Calculate DOY from YEAR-JAN-00
    Dim doy As Integer
    doy = CInt(DateSerial(yyyy, mm, dd) - DateSerial(yyyy, 1, 0))
    
    ' Build final string yyyy-doy/hh:mm
    Dim tmpRtn As String
    tmpRtn = Format(dayt, "yyyy-mm-dd/hh:mm")
    tmpRtn = Replace(tmpRtn, Mid(tmpRtn, 6, 5), Format(doy, "000"))
    
    ' Load final string and drop through
    rtn = tmpRtn

FuncError:
    
    ' Handle error
    If rtn = "" Then
        rtn = "Error[" & Trim(Err.Number) & "]; Descr[" & Err.Description & "]"
    End If
    
    ' Assign Function value and return
    
    deltautc = rtn
End Function
