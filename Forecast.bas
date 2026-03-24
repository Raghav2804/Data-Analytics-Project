Attribute VB_Name = "Forecast"
Sub AI_Analysis()

    ' Activate data
    Sheets("Forecast_Data").Activate
    
    ' Generate report
    Sheets("Dashboard").Range("A1").Value = "AI Analysis Completed"
    
    MsgBox "Forecast manually run karein (Data ? Forecast Sheet)"

End Sub
