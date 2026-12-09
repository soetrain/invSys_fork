Attribute VB_Name = "modRouteEvaluation"
Option Explicit
Option Private Module

Private Const FIELDS As String = "SchemaVersion|RecordKind|Version|EvaluationId|WarehouseId|EvaluatedByUserId|EvaluatedAtUTC|Guide|Profile|RunId|RunRevision|RunSha256|ActionPathId|SequenceId|JournalVersion|JournalRecordId|JournalSha256|ResultState|ResultCode|StepNumber|Difference"

Private Function StateFor(ByVal code As String) As String
    Select Case code
        Case "ENDPOINT_REACHED": StateFor = "Passed"
        Case "INCOMPLETE": StateFor = "Incomplete"
        Case "STEP_MISSING", "STEP_UNFINISHED", "CONTROL_CHANGED", "CONTROL_MISSING", "EXTRA_STEP": StateFor = "Failed"
    End Select
End Function

Public Function Valid(ByVal model As Object, ByVal warehouseId As String) As Boolean
    Dim field As Variant
    On Error GoTo Invalid
    If Not modEvaluationModel.HasFields(model, FIELDS) Then Exit Function
    For Each field In model.Keys
        Select Case field
            Case "SchemaVersion", "Version", "RunRevision", "JournalVersion", "StepNumber"
                If Not modEvaluationModel.IsInteger(model(field)) Then Exit Function
            Case "Guide", "Profile"
                If TypeName(model(field)) <> "Dictionary" Then Exit Function
            Case Else
                If VarType(model(field)) <> vbString Then Exit Function
        End Select
    Next field
    If model("SchemaVersion") <> 2 Or model("RecordKind") <> "Evaluation" Or model("Version") <> 1 Then Exit Function
    If warehouseId = "" Or model("WarehouseId") <> warehouseId Or model("EvaluatedByUserId") = "" Then Exit Function
    If Not modTrainingWire.ValidUtcTimestamp(CStr(model("EvaluatedAtUTC"))) Then Exit Function
    For Each field In Array("EvaluationId", "RunId", "ActionPathId", "SequenceId", "JournalRecordId")
        If Not modTrainingWire.ValidId(CStr(model(field))) Then Exit Function
    Next field
    If Not modExecutionRunModel.ValidReference(model("Guide"), "ActionPathId") Then Exit Function
    If Not modExecutionRunModel.ValidReference(model("Profile"), "ProfileId") Then Exit Function
    If Not modEvaluationModel.IsHash(CStr(model("RunSha256"))) Or Not modEvaluationModel.IsHash(CStr(model("JournalSha256"))) Then Exit Function
    If model("RunRevision") < 1 Or model("JournalVersion") < 1 Or model("JournalVersion") > 514 Then Exit Function
    If model("ResultState") = "" Or model("ResultState") <> StateFor(CStr(model("ResultCode"))) Then Exit Function
    If model("StepNumber") < 0 Or model("StepNumber") > 257 Then Exit Function
    If (model("ResultState") = "Incomplete") <> (model("StepNumber") = 0) Then Exit Function
    If model("ResultCode") = "CONTROL_CHANGED" Then
        Select Case model("Difference")
            Case "ControlId", "ControlType", "ControlName", "Caption", "Location", "TabOrder", "Interaction"
            Case Else: Exit Function
        End Select
    ElseIf model("Difference") <> "" Then
        Exit Function
    End If
    Valid = True
Invalid:
End Function

Public Function Evaluate(ByVal target As WarehouseTarget, ByVal guide As Object, ByVal run As Object, ByVal header As Object, _
                         ByRef text As String, ByRef notice As String) As Boolean
    Dim result As Object, saved As Object, code As String, stepNumber As Long, difference As String, summary As String, field As Variant
    text = ""
    summary = modAutomaticGuideProof.Compare(guide, run, header, code, stepNumber, difference)
    Set result = CreateObject("Scripting.Dictionary")
    result.Add "SchemaVersion", 2&: result.Add "RecordKind", "Evaluation": result.Add "Version", 1&
    result.Add "EvaluationId", modTrainingWire.NewId(): result.Add "EvaluatedByUserId", modAuth.GetCurrentUserId()
    result.Add "EvaluatedAtUTC", modTrainingWire.UtcTimestamp()
    For Each field In Array("Guide", "Profile", "RunId"): result.Add CStr(field), run(field): Next field
    result.Add "RunRevision", run("Revision"): result.Add "RunSha256", run("ContentSha256")
    For Each field In Array("WarehouseId", "ActionPathId", "SequenceId"): result.Add CStr(field), header(field): Next field
    result.Add "JournalVersion", header("Version"): result.Add "JournalRecordId", header("RecordId")
    result.Add "JournalSha256", header("ContentSha256"): result.Add "ResultState", StateFor(code)
    result.Add "ResultCode", code: result.Add "StepNumber", stepNumber: result.Add "Difference", difference
    If Not modEvaluationStore.Append(target, result, notice) Then Exit Function
    Set saved = modEvaluationStore.Read(target, CStr(result("EvaluationId")))
    notice = "The saved route check could not be verified."
    If saved Is Nothing Then Exit Function
    If modTrainingJson.EncodeObject(saved) <> modTrainingJson.EncodeObject(result) Then Exit Function
    text = summary: notice = "Saved automatic route check " & saved("EvaluationId") & "."
    Evaluate = True
End Function

Public Function ReadSummary(ByVal target As WarehouseTarget, ByVal result As Object, ByVal header As Object, _
                            ByVal visible As Object, ByRef text As String) As Boolean
    Dim run As Object, guide As Object, entry As Object, code As String, stepNumber As Long, difference As String, summary As String
    If header("ContentSha256") <> result("JournalSha256") Or header("RecordId") <> result("JournalRecordId") Then Exit Function
    If header("SequenceId") <> result("SequenceId") Or Not header.Exists("Route") Then Exit Function
    Set run = modExecutionRunStore.ReadVersion(target, CStr(result("RunId")), CLng(result("RunRevision")))
    If run Is Nothing Then Exit Function
    If run("ContentSha256") <> result("RunSha256") Then Exit Function
    If modTrainingJson.EncodeObject(run("Guide")) <> modTrainingJson.EncodeObject(result("Guide")) Then Exit Function
    If modTrainingJson.EncodeObject(run("Profile")) <> modTrainingJson.EncodeObject(result("Profile")) Then Exit Function
    Set guide = modGuideStore.ReadChain(target, CStr(result("Guide")("ActionPathId")), CLng(result("Guide")("Version")))
    If guide Is Nothing Then Exit Function
    If guide("ContentSha256") <> result("Guide")("ContentSha256") Or Not guide.Exists("Route") Then Exit Function
    For Each entry In guide("Route")
        If Not modEvaluationMatches.Permitted(visible, CStr(entry("ControlId"))) Then Exit Function
    Next entry
    For Each entry In header("Route")
        If Not modEvaluationMatches.Permitted(visible, CStr(entry("ControlId"))) Then Exit Function
    Next entry
    summary = modAutomaticGuideProof.Compare(guide, run, header, code, stepNumber, difference)
    If result("ResultCode") <> code Or result("StepNumber") <> stepNumber Or result("Difference") <> difference Then Exit Function
    text = summary: ReadSummary = True
End Function
