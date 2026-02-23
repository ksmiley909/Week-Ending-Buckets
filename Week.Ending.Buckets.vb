Option Explicit

Sub ExpandWeekEndingToDaily()

    Dim ws As Worksheet
    Dim usedRng As Range
    Dim cell As Range
    Dim outputRow As Long
    Dim weekText As String
    Dim dateText As String
    Dim weekEndDate As Date
    Dim startDate As Date
    Dim i As Long

    Set ws = ActiveSheet
    Set usedRng = ws.UsedRange

    ' Clear old output 
    ws.Range("C:D").Clear

    ws.Range("C1").Value = "MD"
    ws.Range("D1").Value = "CD"
    outputRow = 2

    For Each cell In usedRng

        weekText = Trim(cell.Value)

        If InStr(1, weekText, "Week Ending", vbTextCompare) > 0 Then

            ' Remove everything except the date
            dateText = Trim(Replace(weekText, "Week Ending", "", , , vbTextCompare))

            If IsDate(dateText) Then

                 weekEndDate = CDate(dateText)
                 startDate = weekEndDate - 6 ' Get the Monday of that week

                For i = 0 To 6
                    ws.Cells(outputRow, "C").Value = startDate + i
                    ws.Cells(outputRow, "D").Value = weekText
                    outputRow = outputRow + 1
                Next i

            End If

        End If

    Next cell

    ws.Columns("C").NumberFormat = "m/dd/yyyy"

    MsgBox "Finished. Rows Created: " & (outputRow - 2)
    
End Sub
    