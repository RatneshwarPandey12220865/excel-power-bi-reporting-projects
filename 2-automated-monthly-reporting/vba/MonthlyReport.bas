Attribute VB_Name = "MonthlyReport"
Option Explicit

' Runs from the button on the Dashboard sheet.
Public Sub RefreshAndExport()
    MsgBox RunMonthlyReport(), vbInformation, "Monthly report"
End Sub

' Refreshes the queries and pivot tables, checks each file against its
' control total, then exports the Dashboard sheet to PDF.
Public Function RunMonthlyReport() As String
    Dim cn As WorkbookConnection, pc As PivotCache
    Dim badFiles As Long, outFolder As String, pdfPath As String

    On Error GoTo Failed
    Application.ScreenUpdating = False
    Application.Calculate

    For Each cn In ThisWorkbook.Connections
        If cn.Type = xlConnectionTypeOLEDB Then
            cn.OLEDBConnection.BackgroundQuery = False
            cn.Refresh
        End If
    Next cn
    For Each pc In ThisWorkbook.PivotCaches
        pc.Refresh
    Next pc
    Application.Calculate

    badFiles = Application.WorksheetFunction.CountIf( _
        ThisWorkbook.Worksheets("File Check").ListObjects("FileCheck").ListColumns("Status").DataBodyRange, "Check")
    If badFiles > 0 Then
        RunMonthlyReport = "Refreshed, but " & badFiles & " file(s) do not match their control total. " & _
            "No PDF was made. See the File Check sheet."
        GoTo Done
    End If

    outFolder = ThisWorkbook.Path & "\output\"
    If Dir(outFolder, vbDirectory) = "" Then MkDir outFolder
    pdfPath = outFolder & "Monthly_Sales_Report_" & ThisWorkbook.Worksheets("Dashboard").Range("LatestMonth").Value & ".pdf"
    ThisWorkbook.Worksheets("Dashboard").ExportAsFixedFormat Type:=xlTypePDF, Filename:=pdfPath, OpenAfterPublish:=False
    RunMonthlyReport = "Report refreshed and saved to " & pdfPath

Done:
    Application.ScreenUpdating = True
    Exit Function
Failed:
    RunMonthlyReport = "The report did not finish: " & Err.Description
    Resume Done
End Function
