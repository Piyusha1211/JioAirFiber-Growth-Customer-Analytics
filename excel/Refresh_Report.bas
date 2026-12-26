Attribute VB_Name = "RefreshReport"
Option Explicit

Sub Refresh_Report()
    ThisWorkbook.RefreshAll
    Application.CalculateFull
    With ThisWorkbook.Worksheets("Dashboard")
        .Range("A12").Value = "Last refreshed"
        .Range("B12").Value = Now
        .Range("B12").NumberFormat = "dd-mmm-yyyy hh:mm"
    End With
    MsgBox "Report refresh completed.", vbInformation, "JioAirFiber Analytics"
End Sub
