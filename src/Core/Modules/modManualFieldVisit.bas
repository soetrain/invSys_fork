Attribute VB_Name = "modManualFieldVisit"
Option Explicit
Option Private Module

Private mId As String
Private mControl As String
Private mContext As String
Private mOutcome As String
Private mDetails As Object
Private mSwitching As Boolean

Public Sub Reset()
    mId = "": mContext = "": mControl = "": mOutcome = ""
    Set mDetails = CreateObject("Scripting.Dictionary")
End Sub

Public Sub Visit(ByVal context As String, ByVal id As String, ByVal name As String, ByVal kind As String, _
                 ByVal caption As String, ByVal location As String, ByVal tabOrder As Long, ByVal interaction As String)
    Dim entry As Object, notice As String, target As WarehouseTarget, version As Long
    Dim collect As Boolean, visible As Boolean, enabled As Boolean, eligible As Boolean
    If mSwitching Or Not modRecordingSession.ManualFor(context) Then Exit Sub
    If interaction <> "VISITED" And interaction <> "EDITED" And interaction <> "SELECTED" Then Exit Sub
    If mId <> "" And mControl = id And mContext = context Then
        If interaction <> "VISITED" Then mOutcome = interaction
        Exit Sub
    End If
    Commit
    If modShippingFieldCodes.Definition(id) Is Nothing Then Exit Sub
    mSwitching = True
    On Error GoTo Done
    Set target = modNasConnection.GetCurrentTarget()
    If target Is Nothing Then GoTo Omitted
    If Not modActivityPolicy.ReadPolicy(target, id, version, collect, visible, notice, Nothing, enabled, eligible) Then GoTo Omitted
    If Not enabled Or Not eligible Or Not visible Then GoTo Omitted
    mId = modActivity.BeginAction(id, context, notice)
    If mId = "" Then GoTo Done
    mControl = id: mContext = context: mOutcome = interaction
    Set entry = CreateObject("Scripting.Dictionary")
    entry.Add "ControlName", name: entry.Add "ControlType", kind
    entry.Add "Caption", caption: entry.Add "Location", location: entry.Add "TabOrder", tabOrder
    mDetails.Add mId, entry
    GoTo Done
Omitted:
    modRecordingSession.OmitFromRoute context
Done:
    mSwitching = False
End Sub

Public Sub ControlPoint(ByVal activityId As String, ByVal name As String, ByVal kind As String, _
                        ByVal caption As String, ByVal location As String, ByVal order As Long)
    Dim entry As Object
    If activityId = "" Or mDetails Is Nothing Then Exit Sub
    If Not modRecordingSession.CapturingRoute() Then Exit Sub
    Set entry = CreateObject("Scripting.Dictionary")
    entry.Add "ControlName", name: entry.Add "ControlType", kind: entry.Add "Caption", caption
    entry.Add "Location", location: entry.Add "TabOrder", order
    Set mDetails(activityId) = entry
End Sub

Public Sub Commit()
    Dim id As String, code As String, notice As String
    If mSwitching Or mId = "" Then Exit Sub
    id = mId: code = mOutcome
    mId = "": mControl = "": mOutcome = ""
    Call modActivity.FinishAction(id, code, notice)
End Sub

Public Function ValidRoute(ByVal route As Collection, ByVal records As Collection) As Boolean
    Dim record As Object, step As Object, index As Long, field As Variant, outcomes As Object
    On Error GoTo Invalid
    Set outcomes = CreateObject("Scripting.Dictionary")
    For Each record In records
        If record("OutcomeCode") <> "REQUESTED" Then outcomes.Add record("ActivityId"), record("OutcomeCode")
    Next record
    For Each record In records
        If record("OutcomeCode") = "REQUESTED" Then
            index = index + 1: Set step = route(index)
            If Not modEvaluationModel.HasFields(step, "ActivityId|ControlId|ControlName|ControlType|Caption|Location|TabOrder|Interaction") Then Exit Function
            For Each field In Array("ActivityId", "ControlId", "ControlName", "ControlType", "Caption", "Location", "Interaction")
                If VarType(step(field)) <> vbString Then Exit Function
                If Len(step(field)) = 0 Or Len(step(field)) > 256 Then Exit Function
            Next field
            If Not modEvaluationModel.IsInteger(step("TabOrder")) Then Exit Function
            If step("TabOrder") < 0 Then Exit Function
            If step("ActivityId") <> record("ActivityId") Or step("ControlId") <> record("ControlId") Then Exit Function
            If Not outcomes.Exists(step("ActivityId")) Then Exit Function
            If step("Interaction") <> outcomes(step("ActivityId")) Then Exit Function
        End If
    Next record
    ValidRoute = (index = route.Count)
Invalid:
End Function

Public Function Route(ByVal records As Collection) As Collection
    Dim result As New Collection, attempts As Object, record As Object, entry As Object, id As String, field As Variant
    Set attempts = CreateObject("Scripting.Dictionary")
    For Each record In records
        id = record("ActivityId")
        If record("OutcomeCode") = "REQUESTED" Then
            Set entry = CreateObject("Scripting.Dictionary")
            entry.Add "ActivityId", id: entry.Add "ControlId", record("ControlId")
            If mDetails.Exists(id) Then
                For Each field In mDetails(id).Keys: entry.Add field, mDetails(id)(field): Next field
            Else
                entry.Add "ControlName", record("ControlId"): entry.Add "ControlType", "Command"
                entry.Add "Caption", record("Caption"): entry.Add "Location", record("Surface"): entry.Add "TabOrder", 0&
            End If
            entry.Add "Interaction", "": attempts.Add id, entry: result.Add entry
        ElseIf attempts.Exists(id) Then
            attempts(id)("Interaction") = record("OutcomeCode")
        End If
    Next record
    Set Route = result
End Function
