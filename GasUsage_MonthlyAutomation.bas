Option Explicit

' ============================================================
' Gas Usage - Monthly Sheet Automation
'
' Main macro:
'   CreateNextMonthSheet
'
' This version:
'   1. Finds the latest Month,Y## sheet.
'   2. Creates the next-month worksheet WITHOUT Worksheet.Copy.
'   3. Copies cells/formulas/formatting.
'   4. Copies column widths and row heights.
'   5. Copies Shapes (charts, pictures, Form buttons, etc.).
'   6. Copies OLEObjects where possible (ActiveX/special objects).
'   7. Changes formulas that refer to the previous month:
'        'June,Y26'!J151 -> 'July,Y26'!J151
'   8. Changes date constants from source month to new month.
'   9. Does not overwrite an existing month.
'  10. Saves the workbook after successful creation.
'
' NOTE:
' Excel itself must be running for VBA to execute.
' Workbook_Open can trigger this automatically when the file is opened.
' ============================================================

Public Sub CreateNextMonthSheet()

    Dim wb As Workbook
    Dim srcWs As Worksheet
    Dim newWs As Worksheet

    Dim srcRange As Range
    Dim dstRange As Range
    Dim rng As Range
    Dim c As Range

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

    Dim shp As Shape
    Dim newShp As Shape

    Dim ole As OLEObject
    Dim pastedOle As OLEObject

    Dim created As Boolean

    On Error GoTo ErrHandler

    Set wb = ThisWorkbook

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
        Exit Sub
    End If

    ' The source month normally refers to the month immediately before it.
    oldFormulaSheet = MonthNameForSheet(Month(DateAdd("m", -1, srcMonth))) & _
                      ",Y" & Right$(CStr(Year(DateAdd("m", -1, srcMonth))), 2)

    ' The new month must refer to the source month.
    newFormulaSheet = srcName

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.CutCopyMode = False

    ' ------------------------------------------------------------
    ' 1. Create new worksheet.
    '    Deliberately NOT using Worksheet.Copy because this workbook
    '    returns Excel error 1004 for Worksheet.Copy.
    ' ------------------------------------------------------------
    Set newWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    newWs.Name = newName

    ' ------------------------------------------------------------
    ' 2. Copy cells, formulas, formatting, merged cells, etc.
    ' ------------------------------------------------------------
    Set srcRange = srcWs.UsedRange
    Set dstRange = newWs.Range(srcRange.Cells(1, 1).Address)

    srcRange.Copy Destination:=dstRange

    ' ------------------------------------------------------------
    ' 3. Copy column widths.
    ' ------------------------------------------------------------
    For col = 1 To srcRange.Columns.Count
        newWs.Columns(srcRange.Column + col - 1).ColumnWidth = _
            srcWs.Columns(srcRange.Column + col - 1).ColumnWidth
    Next col

    ' ------------------------------------------------------------
    ' 4. Copy row heights.
    ' ------------------------------------------------------------
    For r = 1 To srcRange.Rows.Count
        newWs.Rows(srcRange.Row + r - 1).RowHeight = _
            srcWs.Rows(srcRange.Row + r - 1).RowHeight
    Next r

    ' ------------------------------------------------------------
    ' 5. Copy sheet-level view/page settings where available.
    ' ------------------------------------------------------------
    CopySheetSettings srcWs, newWs

    ' ------------------------------------------------------------
    ' 6. Copy drawing Shapes:
    '    charts, pictures, Form Controls, text boxes, etc.
    ' ------------------------------------------------------------
    For Each shp In srcWs.Shapes

        Err.Clear
        shp.Copy
        If Err.Number = 0 Then
            newWs.Paste
            Set newShp = newWs.Shapes(newWs.Shapes.Count)

            newShp.Left = shp.Left
            newShp.Top = shp.Top
            newShp.Width = shp.Width
            newShp.Height = shp.Height

            On Error Resume Next
            newShp.Placement = shp.Placement
            newShp.PrintObject = shp.PrintObject
            newShp.Rotation = shp.Rotation
            On Error GoTo ErrHandler
        End If

    Next shp

    ' ------------------------------------------------------------
    ' 7. Copy OLEObjects where Excel permits it.
    '    This is for ActiveX/special embedded objects.
    ' ------------------------------------------------------------
    For Each ole In srcWs.OLEObjects

        Err.Clear
        ole.Copy

        If Err.Number = 0 Then
            Err.Clear
            newWs.Paste

            If Err.Number = 0 Then
                On Error Resume Next
                Set pastedOle = newWs.OLEObjects(newWs.OLEObjects.Count)

                If Not pastedOle Is Nothing Then
                    pastedOle.Left = ole.Left
                    pastedOle.Top = ole.Top
                    pastedOle.Width = ole.Width
                    pastedOle.Height = ole.Height
                    pastedOle.Placement = ole.Placement
                    pastedOle.PrintObject = ole.PrintObject
                End If

                Set pastedOle = Nothing
                On Error GoTo ErrHandler
            End If
        End If

    Next ole

    ' ------------------------------------------------------------
    ' 8. Change previous-month references in formulas.
    '
    ' Example:
    '   July,Y26!J3 = 'June,Y26'!J151
    ' becomes:
    '   Aug,Y26!J3 = 'July,Y26'!J151
    ' ------------------------------------------------------------
    UpdatePreviousMonthReferences newWs, oldFormulaSheet, newFormulaSheet

    ' ------------------------------------------------------------
    ' 9. Change date constants only.
    '    Formula cells are deliberately excluded.
    ' ------------------------------------------------------------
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

    Application.CutCopyMode = False

    ' ------------------------------------------------------------
    ' 10. Save after successful creation.
    ' ------------------------------------------------------------
    wb.Save
    created = True

CleanExit:

    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.CutCopyMode = False

    If created Then
        MsgBox "Created " & newName & " from " & srcName & ".", vbInformation
    End If

    Exit Sub

ErrHandler:

    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.CutCopyMode = False

    MsgBox "Monthly sheet creation failed." & vbCrLf & _
           "Error " & Err.Number & ": " & Err.Description, vbCritical

End Sub


' ============================================================
' Automatic trigger
' Call this from ThisWorkbook.Workbook_Open.
' It runs only when today is the last day of the month.
' If the next month already exists, nothing happens.
' ============================================================
Public Sub RunMonthlyAutomationIfLastDay()

    If Day(Date) <> Day(DateSerial(Year(Date), Month(Date) + 1, 0)) Then
        Exit Sub
    End If

    CreateNextMonthSheet

End Sub


Private Sub UpdatePreviousMonthReferences(ByVal ws As Worksheet, _
                                          ByVal oldSheetName As String, _
                                          ByVal newSheetName As String)

    Dim rng As Range
    Dim c As Range
    Dim f As String

    On Error Resume Next
    Set rng = ws.UsedRange.SpecialCells(xlCellTypeFormulas)
    On Error GoTo 0

    If rng Is Nothing Then Exit Sub

    For Each c In rng.Cells

        f = c.Formula

        ' Quoted sheet reference:
        f = Replace(f, "'" & oldSheetName & "'!", _
                       "'" & newSheetName & "'!", 1, -1, vbTextCompare)

        ' Unquoted sheet reference:
        f = Replace(f, oldSheetName & "!", _
                       newSheetName & "!", 1, -1, vbTextCompare)

        c.Formula = f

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
    Dim m As Long

    parts = Split(sheetName, ",Y")

    If UBound(parts) <> 1 Then Exit Function

    m = MonthNumber(parts(0))

    If m = 0 Then Exit Function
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

    ' Prefer cells formatted as dates rather than arbitrary numeric cells.
    If InStr(fmt, "yy") > 0 Or _
       InStr(fmt, "dd") > 0 Or _
       InStr(fmt, "mm") > 0 Then

        LooksLikeDateCell = True

    End If

End Function


Private Sub CopySheetSettings(ByVal srcWs As Worksheet, ByVal newWs As Worksheet)

    On Error Resume Next

    With newWs.PageSetup
        .Orientation = srcWs.PageSetup.Orientation
        .PaperSize = srcWs.PageSetup.PaperSize
        .Zoom = srcWs.PageSetup.Zoom
        .FitToPagesWide = srcWs.PageSetup.FitToPagesWide
        .FitToPagesTall = srcWs.PageSetup.FitToPagesTall
        .LeftMargin = srcWs.PageSetup.LeftMargin
        .RightMargin = srcWs.PageSetup.RightMargin
        .TopMargin = srcWs.PageSetup.TopMargin
        .BottomMargin = srcWs.PageSetup.BottomMargin
        .HeaderMargin = srcWs.PageSetup.HeaderMargin
        .FooterMargin = srcWs.PageSetup.FooterMargin
    End With

    newWs.DisplayPageBreaks = srcWs.DisplayPageBreaks

    On Error GoTo 0

End Sub
