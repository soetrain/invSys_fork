Attribute VB_Name = "modShippingSurfaceRead"
Option Explicit
Option Private Module

Public Function NamedShippingSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error GoTo Missing
    Set NamedShippingSheet = wb.Worksheets(sheetName)
    Exit Function
Missing:
    If Err.Number <> 9 Then Err.Raise Err.Number, Err.Source, Err.Description
End Function

Public Function WorkbookSheetExistsShipping(ByVal wb As Workbook, ByVal nameOrCode As String) As Worksheet
    Dim ws As Worksheet

    If wb Is Nothing Then Exit Function
    ' The managed workbook identifies sheets by their tab names. Code names are
    ' an alternate lookup for callers that pass an actual VBA sheet alias.
    Set WorkbookSheetExistsShipping = NamedShippingSheet(wb, nameOrCode)
    If Not WorkbookSheetExistsShipping Is Nothing Then Exit Function
    For Each ws In wb.Worksheets
        If StrComp(ws.CodeName, nameOrCode, vbTextCompare) = 0 Then
            Set WorkbookSheetExistsShipping = ws
            Exit Function
        End If
    Next ws
End Function
