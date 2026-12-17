Option Explicit
' Reusable reporting helpers. Bounded ranges only (no full-column references).

' Last used row in a column, searching up from a fixed bound
Public Function LastRow(ws As Worksheet, col As Long) As Long
    LastRow = ws.Cells(ws.Rows.Count, col).End(xlUp).Row
End Function

' Convert a data block to a formatted table with header styling
Public Sub FormatAsReport(ws As Worksheet, topLeft As String)
    Dim rng As Range
    Set rng = ws.Range(topLeft).CurrentRegion
    With rng.Rows(1)
        .Font.Bold = True
        .Interior.Color = RGB(18, 78, 102)
        .Font.Color = RGB(255, 255, 255)
    End With
    rng.Borders.LineStyle = xlContinuous
    rng.Borders.Color = RGB(200, 200, 200)
    rng.Columns.AutoFit
End Sub

' Add Manday Deficit and Efficiency % columns next to the sample data
' Expects: D = Planned_Mandays, E = Actual_Mandays, header in row 1
Public Sub AddCapacityKpis(ws As Worksheet)
    Dim lastR As Long
    lastR = LastRow(ws, 4)
    ws.Range("I1").Value = "Manday_Deficit"
    ws.Range("J1").Value = "Efficiency_Pct"
    ws.Range("I2:I" & lastR).Formula = "=D2-E2"
    ws.Range("J2:J" & lastR).Formula = "=IF(D2=0,0,E2/D2)"
    ws.Range("J2:J" & lastR).NumberFormat = "0.0%"
End Sub

' Export the active sheet to PDF next to the workbook
Public Sub ExportSheetToPdf()
    Dim p As String
    p = ThisWorkbook.Path & Application.PathSeparator & ActiveSheet.Name & ".pdf"
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=p, Quality:=xlQualityStandard
End Sub
