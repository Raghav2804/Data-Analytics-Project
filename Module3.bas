Attribute VB_Name = "Module3"
Sub CleanAndAnalyzeData()

    Dim ws As Worksheet
    Set ws = Sheets("Merged-Data")
    
    Dim lastRow As Long
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Dim i As Long

    ' Add header for demand_type
    ws.Cells(1, 19).Value = "demand_type"
    
    For i = 2 To lastRow
        
        ' Fix missing values in cnt (Column P = 16)
        If ws.Cells(i, 16).Value = "" Then
            ws.Cells(i, 16).Value = 0
        End If
        
        ' Fix negative values
        If ws.Cells(i, 16).Value < 0 Then
            ws.Cells(i, 16).Value = 0
        End If
        
        ' Create demand type (Column S = 19)
        If ws.Cells(i, 16).Value > 100 Then
            ws.Cells(i, 19).Value = "High"
        Else
            ws.Cells(i, 19).Value = "Low"
        End If
        
    Next i

    MsgBox "Data Cleaned & Analyzed Successfully!"

End Sub
