Option Explicit

Public Sub CreateNextMonthSheet()

    Dim wb As Workbook
    Dim srcWs As Worksheet
    Dim newWs As Worksheet
    Dim srcRange As Range
    Dim dstRange As Range
    Dim c As Range
    Dim rng As Range
    Dim d As Date
    Dim r As Long
    Dim col As Long
    Dim lastRow As Long
    Dim lastCol As Long

    Set wb = ThisWorkbook
    Set srcWs = wb.Worksheets("July,Y26")

    If SheetExists(wb, "Aug,Y26") Then
        MsgBox "Aug,Y26 already exists.", vbInformation
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False

    ' Create a normal blank worksheet instead of using Worksheet.Copy.
    Set newWs = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    newWs.Name = "Aug,Y26"

    ' Copy the complete used range.
    ' Range.Copy preserves formulas, formats, merged cells and other cell properties.
    Set srcRange = srcWs.UsedRange
    Set dstRange = newWs.Range(srcRange.Cells(1, 1).Address)

    srcRange.Copy Destination:=dstRange

    ' Copy column widths.
    For col = 1 To srcRange.Columns.Count
        newWs.Columns(srcRange.Column + col - 1).ColumnWidth = _
            srcWs.Columns(srcRange.Column + col - 1).ColumnWidth
    Next col

    ' Copy row heights.
    For r = 1 To srcRange.Rows.Count
        newWs.Rows(srcRange.Row + r - 1).RowHeight = _
            srcWs.Rows(srcRange.Row + r - 1).RowHeight
    Next r

    ' Copy page setup.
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
    End With
    On Error GoTo 0

    ' Change date constants only.
    ' Formula cells are deliberately skipped.
    On Error Resume Next
    Set rng = newWs.UsedRange.SpecialCells(xlCellTypeConstants, xlNumbers)
    On Error GoTo 0

    If Not rng Is Nothing Then
        For Each c In rng.Cells
            If IsDate(c.Value) Then
                d = CDate(c.Value)

                If Year(d) = 2026 And Month(d) = 7 Then
                    c.Value = DateSerial(2026, 8, Day(d))
                End If
            End If
        Next c
    End If

    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    MsgBox "Created Aug,Y26 from July,Y26.", vbInformation

End Sub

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
