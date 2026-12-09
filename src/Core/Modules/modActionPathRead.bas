Attribute VB_Name = "modActionPathRead"
Option Explicit

' D18 primitive cross-XLAM read boundary. No UI, writes or workflow dispatch.
Public Function ListPaths(ByVal context As String, ByVal search As String, ByRef rows As String, ByRef notice As String) As Boolean
    Dim target As WarehouseTarget, policy As Object, versions As Object, id As Variant, start As Object, line As String
    Dim latest As Object, sorted As New Collection, item As Variant, index As Long, key As String
    Dim title As String, summary As String, purpose As String, roles As Object, observation As Variant, visible As Object, rule As Variant
    On Error GoTo Invalid
    rows = ""
    If Not modTrainingReadContext.Read(context, target, policy, notice) Then Exit Function
    Set versions = modRecordingReader.Versions(target)
    notice = "Unavailable: the recording library could not be read."
    If versions Is Nothing Then Exit Function
    Set visible = CreateObject("Scripting.Dictionary")
    For Each rule In policy("Controls")
        visible(rule("ControlId")) = CBool(rule("Visible"))
    Next rule
    For Each id In versions.Keys
        Set start = modRecordingJournal.ReadEntry(target, CStr(id), 1)
        Set latest = modRecordingJournal.ReadEntry(target, CStr(id), CLng(versions(id)))
        title = "Recorded sequence": key = "": summary = "Unavailable": purpose = ""
        If Not start Is Nothing Then key = CStr(start("CreatedAtUTC"))
        If Not latest Is Nothing Then
            If latest("Lifecycle") = "Cancelled" Then GoTo NextPath
            If latest("SchemaVersion") >= 3 And latest("Lifecycle") <> "Stopped" Then GoTo NextPath
            Set roles = CreateObject("Scripting.Dictionary")
            For Each observation In latest("Observations")
                If CanShow(observation, visible) Then
                    If observation("SourceRole") <> "Admin" Or policy("AdminViewerEventLoggingEnabled") Then roles(observation("SourceRole")) = True
                End If
            Next observation
            title = latest("Name"): purpose = latest("Instructions")
            summary = key & " | " & latest("ActionCount") & " action(s)"
            If roles.Count > 0 Then
                summary = summary & " | " & Join(roles.Keys, ", ")
                If latest("SchemaVersion") < 3 Then title = Join(roles.Keys, ", ") & " recording"
            End If
            If latest("RecordType") <> "Close" Then summary = summary & " | Interrupted"
            If latest("Lifecycle") = "Incomplete" Then summary = summary & " | Incomplete"
        End If
        line = CStr(id) & vbTab & title & vbTab & summary & vbTab & purpose
        If search = "" Or InStr(1, line, search, vbTextCompare) > 0 Then
            For index = 1 To sorted.Count
                If StrComp(key & id, Left$(CStr(sorted(index)), Len(key & id)), vbBinaryCompare) > 0 Then Exit For
            Next index
            If index > sorted.Count Then sorted.Add key & id & vbTab & line Else sorted.Add key & id & vbTab & line, Before:=index
        End If
NextPath:
    Next id
    For Each item In sorted
        rows = rows & Mid$(CStr(item), InStr(CStr(item), vbTab) + 1) & vbCrLf
    Next item
    If context <> modActivity.CaptureContext() Then GoTo Invalid
    notice = "Select a recording to inspect its saved evidence."
    ListPaths = True
    Exit Function
Invalid:
    rows = "": notice = "Unavailable: the invSys session, policy or recording library changed. Reopen Viewer."
End Function

Public Function ReadPath(ByVal context As String, ByVal pathId As String, ByRef evidence As String, ByRef notice As String) As Boolean
    Dim target As WarehouseTarget, policy As Object, versions As Object, header As Object, records As Collection
    Dim record As Variant, row As Variant, visible As Object, definition As Object, hidden As Long, reference As Variant
    On Error GoTo Invalid
    evidence = ""
    If Not modTrainingReadContext.Read(context, target, policy, notice) Then GoTo Unavailable
    Set versions = modRecordingReader.Versions(target)
    notice = "Incomplete evidence: the selected recording is unavailable."
    If versions Is Nothing Then GoTo Unavailable
    If Not versions.Exists(pathId) Then GoTo Unavailable
    Set records = modRecordingReader.ReadRun(target, pathId, CLng(versions(pathId)), header, notice)
    If records Is Nothing Then GoTo Unavailable
    Set visible = CreateObject("Scripting.Dictionary")
    For Each row In policy("Controls")
        Set definition = modActivityCatalog.Control(CStr(row("ControlId")), CLng(policy("SavedCatalogVersion")))
        If Not definition Is Nothing Then
            visible.Add row("ControlId"), CBool(row("Visible")) And _
                (definition("Role") <> "Admin" Or CBool(policy("AdminViewerEventLoggingEnabled")))
        End If
    Next row
    evidence = CStr(header("Name")) & vbCrLf
    If Len(header("Instructions")) > 0 Then evidence = evidence & "Purpose: " & header("Instructions") & vbCrLf
    If header("RecordType") = "Close" Then evidence = evidence & "Closed: " & header("CreatedAtUTC") & " | " & header("ActionCount") & " action(s)" & vbCrLf
    evidence = evidence & "Action Path: " & pathId & vbCrLf & _
        "Sequence: " & CStr(header("SequenceId")) & vbCrLf & "Saved version: " & CStr(header("Version")) & vbCrLf
    For Each record In records
        If CanShow(record, visible) Then
            evidence = evidence & vbCrLf & CStr(record("Ordinal")) & ". " & CStr(record("Caption")) & _
                " - " & CStr(record("OutcomeCode")) & vbCrLf & CStr(record("ActivityId")) & vbCrLf & _
                CStr(record("OccurredAtUTC")) & vbCrLf
            For Each reference In record("SourceEventRefs")
                evidence = evidence & "Source event: " & CStr(reference("EventId")) & _
                    " (" & CStr(reference("SubmissionState")) & "; application not asserted)" & vbCrLf
            Next reference
        Else
            hidden = hidden + 1
        End If
    Next record
    If hidden > 0 Then notice = "Incomplete evidence: current tracking policy restricts " & CStr(hidden) & " observation(s)."
    If CLng(header("CatalogVersion")) < modActivityCatalog.CATALOG_VERSION Then
        notice = notice & " Older release."
    ElseIf CStr(header("PackageSetVersion")) <> CStr(ThisWorkbook.CustomDocumentProperties("invSysPackageSetVersion").Value) Or _
           CStr(header("BuildIdentity")) <> CStr(ThisWorkbook.CustomDocumentProperties("invSysBuildIdentity").Value) Then
        notice = notice & " Different release/build; relative age unavailable."
    End If
    If context <> modActivity.CaptureContext() Then GoTo Invalid
    modPathExpectation.BindRun context, header
    ReadPath = True
    Exit Function
Invalid:
    evidence = "": notice = "Unavailable: the invSys session, policy or recording library changed. Reopen Viewer."
Unavailable:
    modPathExpectation.ClearContext context
End Function

Public Function ExpectationSummary(ByVal context As String, ByVal pathId As String) As String
    ExpectationSummary = modPathExpectation.Summary(context, pathId)
End Function

Public Sub ClearSelection(ByVal context As String)
    modPathExpectation.ClearContext context
End Sub

Private Function CanShow(ByVal record As Object, ByVal visible As Object) As Boolean
    If visible.Exists(record("ControlId")) Then CanShow = CBool(visible(record("ControlId")))
End Function
