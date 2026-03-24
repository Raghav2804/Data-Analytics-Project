Attribute VB_Name = "Reporting"
Sub GenerateReport()

    Dim ws As Worksheet
    Set ws = Sheets("Dashboard")
    
    ws.Range("A1").Value = "Bike Demand Analysis Report"
    ws.Range("A2").Value = "Peak demand observed during morning and evening hours."
    ws.Range("A3").Value = "Weekday demand is higher than weekend."
    ws.Range("A4").Value = "Weather conditions significantly impact demand."
    ws.Range("A5").Value = "Forecast indicates stable future demand trends."

    MsgBox "Report Generated!"

End Sub
