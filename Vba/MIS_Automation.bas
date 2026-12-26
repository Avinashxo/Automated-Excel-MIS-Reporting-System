Attribute VB_Name = "Module1"
Option Explicit

Sub Refresh_Export_MIS()

    Dim ws As Worksheet
    Dim pt As PivotTable
    Dim qt As QueryTable
    Dim Dashboard As Worksheet
    Dim PDFPath As String

    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.StatusBar = "Refreshing MIS Reports..."

    Set Dashboard = ThisWorkbook.Worksheets("Dashboard")

    'Refresh worksheet queries
    For Each ws In ThisWorkbook.Worksheets
        For Each qt In ws.QueryTables
            If Not qt.Refresh(BackgroundQuery:=False) Then
                Err.Raise vbObjectError + 1, , "Query refresh cancelled."
            End If
        Next qt
    Next ws

    Application.CalculateUntilAsyncQueriesDone

    'Refresh Pivot Tables
    For Each ws In ThisWorkbook.Worksheets
        For Each pt In ws.PivotTables
            pt.RefreshTable
        Next pt
    Next ws

    'Recalculate formulas
    Application.CalculateFull

    'Create PDF file name
    PDFPath = ThisWorkbook.Path & "\Sales_MIS_" & _
              Format(Now, "dd-mm-yyyy_hh-nn-ss") & ".pdf"

    'PDF page formatting
    With Dashboard.PageSetup
        .PrintArea = "$B$2:$I$33"
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .CenterHorizontally = True
    End With

    'Export Dashboard as PDF
    Dashboard.ExportAsFixedFormat _
        Type:=xlTypePDF, _
        Filename:=PDFPath, _
        Quality:=xlQualityStandard, _
        IncludeDocProperties:=True, _
        IgnorePrintAreas:=False, _
        OpenAfterPublish:=True

    Application.ScreenUpdating = True
    Application.StatusBar = False

    MsgBox "MIS Refresh and PDF Export Successful!", _
           vbInformation, "MIS Automation"

    Exit Sub

ErrorHandler:

    Application.ScreenUpdating = True
    Application.StatusBar = False

    MsgBox "Error: " & Err.Description, _
           vbCritical, "MIS Automation"

End Sub

