Option Explicit

Private mStep As String

Public Sub CreateNextMonthSheet()

    Dim wb As Workbook
    Dim srcWs As Worksheet
    Dim newWs As Worksheet
    Dim srcRange As Range
    Dim dstRange As Range
    Dim rng As Range
    Dim c As Range
    Dim shp As Shape
    Dim newShp As Shape

    Dim srcMonth As Date
    Dim newMonth As Date
    Dim srcName As String
    Dim newName As String
    Dim oldFormulaSheet As String
    Dim newFormulaSheet As String

    Dim d As Date
    Dim lastDay As Long
    Dim r As Long
    Dim col As Long

    On Error GoTo ErrHandler

    Set wb = ThisWorkbook

    mStep = "Find latest monthly sheet"
    Set srcWs = GetLatestMonthlySheet(wb)

    If srcWs Is Nothing Then
        MsgBox "No monthly sheet was found.", vbExclamation
        Exit Sub
    End If

    srcName = srcWs.Name
    srcMonth = SheetNameToDate(srcName)
    newMonth = DateAdd("m", 1, srcMonth)

    newName = MonthNameForSheet(Month(newMonth)) & ",Y" & _
              Right$(CStr(Year(newMonth)), 2)

    If SheetExists(wb, newName) Then
        MsgBox newName & " already exists.", vbInformation
        Exit Sub
    End If

    oldFormulaSheet = MonthNameForSheet(Month(DateAdd("m", -1, srcMonth))) & _
                      ",Y" & Right$(CStr(Year(DateAdd("m", -1, srcMonth))), 2)

    newFormulaSheet = srcName

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.CutCopyMode = False

    mStep = "Create new sheet"
    Set newWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    newWs.Name = newName

    mStep = "Copy cells formulas and formats"
    Set srcRange = srcWs.UsedRange
    Set dstRange = newWs.Range(srcRange.Cells(1, 1).Address)
    srcRange.Copy Destination:=dstRange

    mStep = "Copy column widths"
    For col = 1 To srcRange.Columns.Count
        newWs.Columns(srcRange.Column + col - 1).ColumnWidth = _
            srcWs.Columns(srcRange.Column + col - 1).ColumnWidth
    Next col

    mStep = "Copy row heights"
    For r = 1 To srcRange.Rows.Count
        newWs.Rows(srcRange.Row + r - 1).RowHeight = _
            srcWs.Rows(srcRange.Row + r - 1).RowHeight
    Next r

    mStep = "Copy pictures charts buttons and shapes"

    For Each shp In srcWs.Shapes

        Set newShp = Nothing

        On Error Resume Next
        Err.Clear
        shp.Copy

        If Err.Number = 0 Then
            Err.Clear
            newWs.Paste

            If Err.Number = 0 Then
                Set newShp = newWs.Shapes(newWs.Shapes.Count)

                If Not newShp Is Nothing Then
                    newShp.Left = shp.Left
                    newShp.Top = shp.Top
                    newShp.Width = shp.Width
                    newShp.Height = shp.Height
                    newShp.Placement = shp.Placement
                    newShp.PrintObject = shp.PrintObject
                    newShp.Rotation = shp.Rotation
                End If
            End If
        End If

        Err.Clear
        On Error GoTo ErrHandler

    Next shp

    mStep = "Update formula sheet references"

    ReplaceFormulaSheetReference newWs, _
                                 "'" & oldFormulaSheet & "'!", _
                                 "'" & newFormulaSheet & "'!"

    ReplaceFormulaSheetReference newWs, _
                                 oldFormulaSheet & "!", _
                                 newFormulaSheet & "!"

    mStep = "Update date cells"

    Set rng = Nothing

    On Error Resume Next
    Set rng = newWs.UsedRange.SpecialCells(xlCellTypeConstants, xlNumbers)
    On Error GoTo ErrHandler

    If Not rng Is Nothing Then

        lastDay = Day(DateSerial(Year(newMonth), Month(newMonth) + 1, 0))

        For Each c In rng.Cells

            If LooksLikeDateCell(c) Then

                d = CDate(c.Value)

                If Year(d) = Year(srcMonth) And Month(d) = Month(srcMonth) Then

                    If Day(d) > lastDay Then
                        c.Value = DateSerial(Year(newMonth), Month(newMonth), lastDay)
                    Else
                        c.Value = DateSerial(Year(newMonth), Month(newMonth), Day(d))
                    End If

                End If

            End If

        Next c

    End If

    mStep = "Update column H month values"
    UpdateHColumnMonth newWs, srcMonth, newMonth

    Application.CutCopyMode = False

    mStep = "Save workbook"
    wb.Save

    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Created: " & newName & vbCrLf & _
           "Formula reference: " & oldFormulaSheet & " -> " & newFormulaSheet & vbCrLf & _
           "Column H month values updated.", vbInformation

    Exit Sub

ErrHandler:

    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.CutCopyMode = False

    MsgBox "Monthly sheet creation failed." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description & vbCrLf & _
           "Step: " & mStep, vbCritical

End Sub


Private Sub UpdateHColumnMonth(ByVal ws As Worksheet, _
                               ByVal oldMonth As Date, _
                               ByVal newMonth As Date)

    Dim lastRow As Long
    Dim r As Long
    Dim c As Range
    Dim v As Variant
    Dim s As String
    Dim oldM As Long
    Dim oldY As Long
    Dim newM As Long
    Dim newY As Long

    oldM = Month(oldMonth)
    oldY = Year(oldMonth)
    newM = Month(newMonth)
    newY = Year(newMonth)

    lastRow = ws.Cells(ws.Rows.Count, "H").End(xlUp).Row

    For r = 1 To lastRow

        Set c = ws.Cells(r, "H")

        If Not c.HasFormula Then

            v = c.Value

            If Not IsEmpty(v) Then

                If IsDate(v) Then

                    If Year(CDate(v)) = oldY And Month(CDate(v)) = oldM Then
                        c.Value = DateSerial(newY, newM, _
                            Application.Min(Day(CDate(v)), _
                            Day(DateSerial(newY, newM + 1, 0))))
                    End If

                Else

                    s = CStr(v)
                    c.Value = ReplaceMonthText(s, oldMonth, newMonth)

                End If

            End If

        End If

    Next r

End Sub


Private Function ReplaceMonthText(ByVal s As String, _
                                  ByVal oldMonth As Date, _
                                  ByVal newMonth As Date) As String

    Dim oldM As Long
    Dim oldY As Long
    Dim newM As Long
    Dim newY As Long

    Dim old2 As String
    Dim new2 As String
    Dim old1 As String
    Dim new1 As String

    oldM = Month(oldMonth)
    oldY = Year(oldMonth)
    newM = Month(newMonth)
    newY = Year(newMonth)

    old2 = Format$(oldM, "00")
    new2 = Format$(newM, "00")
    old1 = CStr(oldM)
    new1 = CStr(newM)

    ReplaceMonthText = s

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & "/" & old2, CStr(newY) & "/" & new2, 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & "-" & old2, CStr(newY) & "-" & new2, 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & "." & old2, CStr(newY) & "." & new2, 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & "/" & old1, CStr(newY) & "/" & new1, 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & "-" & old1, CStr(newY) & "-" & new1, 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & "." & old1, CStr(newY) & "." & new1, 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        old2 & "/" & CStr(oldY), new2 & "/" & CStr(newY), 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        old1 & "/" & CStr(oldY), new1 & "/" & CStr(newY), 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & ChrW(24180) & old2 & ChrW(26376), _
        CStr(newY) & ChrW(24180) & new2 & ChrW(26376), 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        CStr(oldY) & ChrW(24180) & old1 & ChrW(26376), _
        CStr(newY) & ChrW(24180) & new1 & ChrW(26376), 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        old2 & ChrW(26376), new2 & ChrW(26376), 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        old1 & ChrW(26376), new1 & ChrW(26376), 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        MonthName(oldM, False), MonthName(newM, False), 1, -1, vbTextCompare)

    ReplaceMonthText = Replace(ReplaceMonthText, _
        Left$(MonthName(oldM, False), 3), _
        Left$(MonthName(newM, False), 3), 1, -1, vbTextCompare)

End Function


Private Sub ReplaceFormulaSheetReference(ByVal ws As Worksheet, _
                                         ByVal searchText As String, _
                                         ByVal replaceText As String)

    Dim formulaCells As Range
    Dim c As Range
    Dim f As String

    On Error Resume Next
    Set formulaCells = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0

    If formulaCells Is Nothing Then Exit Sub

    For Each c In formulaCells.Cells

        f = c.Formula

        If InStr(1, f, searchText, vbTextCompare) > 0 Then

            On Error Resume Next
            Err.Clear

            c.Formula = Replace(f, searchText, replaceText, 1, -1, vbTextCompare)

            Err.Clear
            On Error GoTo 0

        End If

    Next c

End Sub


Private Function GetLatestMonthlySheet(ByVal wb As Workbook) As Worksheet

    Dim ws As Worksheet
    Dim d As Date
    Dim latest As Date

    latest = DateSerial(1900, 1, 1)

    For Each ws In wb.Worksheets

        If IsMonthlySheetName(ws.Name) Then

            d = SheetNameToDate(ws.Name)

            If d > latest Then
                latest = d
                Set GetLatestMonthlySheet = ws
            End If

        End If

    Next ws

End Function


Private Function IsMonthlySheetName(ByVal sheetName As String) As Boolean

    Dim parts() As String

    parts = Split(sheetName, ",Y")

    If UBound(parts) <> 1 Then Exit Function
    If MonthNumber(parts(0)) = 0 Then Exit Function
    If Len(parts(1)) <> 2 Then Exit Function
    If Not IsNumeric(parts(1)) Then Exit Function

    IsMonthlySheetName = True

End Function


Private Function SheetNameToDate(ByVal sheetName As String) As Date

    Dim parts() As String

    parts = Split(sheetName, ",Y")

    SheetNameToDate = DateSerial(2000 + CLng(parts(1)), _
                                 MonthNumber(parts(0)), 1)

End Function


Private Function MonthNumber(ByVal s As String) As Long

    Select Case LCase$(Trim$(s))
        Case "jan": MonthNumber = 1
        Case "feb": MonthNumber = 2
        Case "mar": MonthNumber = 3
        Case "apr": MonthNumber = 4
        Case "may": MonthNumber = 5
        Case "jun": MonthNumber = 6
        Case "june": MonthNumber = 6
        Case "jul": MonthNumber = 7
        Case "july": MonthNumber = 7
        Case "aug": MonthNumber = 8
        Case "sep": MonthNumber = 9
        Case "oct": MonthNumber = 10
        Case "nov": MonthNumber = 11
        Case "dec": MonthNumber = 12
    End Select

End Function


Private Function MonthNameForSheet(ByVal n As Long) As String

    Select Case n
        Case 1: MonthNameForSheet = "Jan"
        Case 2: MonthNameForSheet = "Feb"
        Case 3: MonthNameForSheet = "Mar"
        Case 4: MonthNameForSheet = "Apr"
        Case 5: MonthNameForSheet = "May"
        Case 6: MonthNameForSheet = "June"
        Case 7: MonthNameForSheet = "July"
        Case 8: MonthNameForSheet = "Aug"
        Case 9: MonthNameForSheet = "Sep"
        Case 10: MonthNameForSheet = "Oct"
        Case 11: MonthNameForSheet = "Nov"
        Case 12: MonthNameForSheet = "Dec"
    End Select

End Function


Private Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean

    Dim ws As Worksheet

    For Each ws In wb.Worksheets
        If ws.Name = sheetName Then
            SheetExists = True
            Exit Function
        End If
    Next ws

    SheetExists = False

End Function


Private Function LooksLikeDateCell(ByVal c As Range) As Boolean

    Dim fmt As String

    LooksLikeDateCell = False

    If IsEmpty(c.Value) Then Exit Function
    If Not IsDate(c.Value) Then Exit Function

    fmt = LCase$(c.NumberFormat)

    If InStr(fmt, "yy") > 0 Or _
       InStr(fmt, "dd") > 0 Or _
       InStr(fmt, "mm") > 0 Then

        LooksLikeDateCell = True
    End If

End Function
