Attribute VB_Name = "modShippingFormContext"
Option Explicit

' This local UI binding is independent of optional collection or its storage.
Private Const RPC_E_SERVER_DIED As Long = &H80010007

Public Function LauncherError(ByVal stage As String, ByVal number As Long, ByVal source As String, ByVal description As String) As String
    LauncherError = "SHIPMENTS failed [Stage=" & Trim$(stage) & "; Err.Number=" & CStr(number) & _
                    "; Err.Source=" & modOperationsInit.SanitizeLauncherErrorSource(source) & "]: " & description
End Function

Public Function LauncherSurfaceReady(ByVal original As Workbook, ByVal workbookName As String, ByVal context As String) As Boolean
    Dim current As Workbook, notice As String
    On Error GoTo ReadFailed
    LauncherSurfaceReady = modTS_Shipments.HasLauncherTables(original)
    Exit Function
ReadFailed:
    If Err.Number <> RPC_E_SERVER_DIED Then Err.Raise Err.Number, Err.Source, Err.Description
    Resume Reconnect
Reconnect:
    On Error GoTo 0
    Set current = modOperationsInit.ResolveOpenWorkbookByName(workbookName)
    If Not current Is original Then Err.Raise RPC_E_SERVER_DIED, , "The captured Shipping workbook was closed or replaced. Reopen Shipping."
    If Not IsCurrent(current, context, notice) Then Err.Raise RPC_E_SERVER_DIED, , notice
    ' Repeat only the read. Provisioning, repair and form activation each retain their own boundary.
    LauncherSurfaceReady = modTS_Shipments.HasLauncherTables(current)
End Function

Public Function IsCurrent(ByVal operatorWb As Workbook, ByVal context As String, _
                          Optional ByRef report As String = "") As Boolean
    Dim openBook As Workbook
    On Error GoTo Unavailable
    report = "Session or warehouse changed. Reopen Shipping before continuing."
    If context = "" Or context <> modActivity.CaptureContext() Then Exit Function
    report = "The captured Shipping operator workbook is no longer available. Reopen Shipping."
    If operatorWb Is Nothing Then Exit Function
    For Each openBook In Application.Workbooks
        If openBook Is operatorWb Then
            If openBook.IsAddin Then Exit Function
            IsCurrent = True
            report = ""
            Exit Function
        End If
    Next openBook
Unavailable:
End Function

Public Function CanAct(ByVal operatorWb As Workbook, ByVal context As String, _
                       ByRef report As String, Optional ByVal requireCapability As Boolean = True) As Boolean
    Dim allowed As Boolean
    On Error GoTo Denied
    If Not IsCurrent(operatorWb, context, report) Then Exit Function
    If requireCapability Then
        allowed = modRoleUiAccess.CanCurrentUserPerformCapability("SHIP_POST")
        If Not IsCurrent(operatorWb, context, report) Then Exit Function
        If Not allowed Then GoTo Denied
    End If
    CanAct = True
    Exit Function
Denied:
    If Not IsCurrent(operatorWb, context, report) Then Exit Function
    report = "Shipping permission could not be verified. Review Shipping access before continuing."
End Function

Public Function CanReuse(ByVal form As frmShipmentsTally) As Boolean
    If Not modOperationsFormLifetime.IsLoaded(form) Then Exit Function
    On Error GoTo Unavailable
    CanReuse = form.HasCurrentContext()
    Exit Function
Unavailable:
    If Err.Number <> RPC_E_SERVER_DIED Then Err.Raise Err.Number, Err.Source, Err.Description
    ' A disconnected optional form cannot supply a binding. Recreate it on the captured workbook.
End Function

' Explicit relaunch creates a new binding; it never renews an old form's session.
Public Function CreateBoundForm(ByVal operatorWb As Workbook, _
                                ByVal previous As frmShipmentsTally, _
                                ByVal preserveActiveRows As Boolean) As frmShipmentsTally
    Dim fresh As frmShipmentsTally
    If modOperationsFormLifetime.IsLoaded(previous) Then Unload previous
    Set fresh = New frmShipmentsTally
    fresh.SetOperatorWorkbook operatorWb
    fresh.InitializeFromShipping preserveActiveRows
    Set CreateBoundForm = fresh
End Function
