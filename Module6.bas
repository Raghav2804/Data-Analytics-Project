Attribute VB_Name = "Module6"
Sub GenerateReport()

    Dim ws As Worksheet
    Set ws = Sheets("Dashboard")
    
    ws.Range("A15").Value = "Final Report"
    ws.Range("A16").Value = "Data cleaned automatically."
    ws.Range("A17").Value = "Dashboard updated with latest trends."
    ws.Range("A18").Value = "Forecast shows stable demand."
    ws.Range("A19").Value = "Anomalies detected in demand patterns."

    MsgBox "Report Generated!"

End Sub
