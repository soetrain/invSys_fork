Attribute VB_Name = "modActionRecording"
Option Explicit

' D18 public cross-project boundary: primitives only; Core owns no form.
Public Function Control(ByVal context As String, ByVal command As String, ByRef report As String, Optional ByVal title As String = "", Optional ByVal purpose As String = "") As Boolean
    Control = modRecordingSession.ExecuteCommand(context, command, report, title, purpose)
End Function

Public Sub ControlPoint(ByVal activityId As String, ByVal name As String, ByVal kind As String, _
                        ByVal caption As String, ByVal location As String, ByVal order As Long)
    modManualFieldVisit.ControlPoint activityId, name, kind, caption, location, order
End Sub

Public Function ManualActive(ByVal context As String) As Boolean
    ManualActive = modRecordingSession.ManualFor(context)
End Function

Public Sub VisitField(ByVal context As String, ByVal controlId As String, ByVal name As String, ByVal kind As String, _
                      ByVal caption As String, ByVal location As String, ByVal tabOrder As Long, ByVal interaction As String)
    modManualFieldVisit.Visit context, controlId, name, kind, caption, location, tabOrder, interaction
End Sub

Public Sub LeaveField(ByVal context As String)
    If modRecordingSession.ManualFor(context) Then modManualFieldVisit.Commit
End Sub

Public Function NoteTarget(ByVal context As String, ByRef activityId As String, ByRef caption As String, ByRef instruction As String) As Boolean
    NoteTarget = modRecordingSession.NoteTarget(context, activityId, caption, instruction)
End Function

Public Function AttachNote(ByVal context As String, ByVal activityId As String, ByVal instruction As String) As Boolean
    AttachNote = modRecordingSession.AttachNote(context, activityId, instruction)
End Function

Public Function ReviewDetails(ByVal context As String, ByRef title As String, ByRef purpose As String, ByRef summary As String, ByRef pendingCommand As String) As Boolean
    ReviewDetails = modRecordingSession.ReviewDetails(context, title, purpose, summary, pendingCommand)
End Function

Public Function Status(ByVal context As String, ByRef active As Boolean, ByRef canStart As Boolean) As String
    Status = modRecordingSession.ReadStatus(context, active, canStart)
End Function

' Optional observation setup can close capture before an action is registered.
Public Sub ContextClosed(ByVal context As String, Optional ByVal trackingUnavailable As Boolean = False)
    Dim reason As String
    reason = "VIEWER_CLOSED"
    If trackingUnavailable Then reason = "TRACKING_UNAVAILABLE"
    modRecordingSession.InterruptContext context, reason
End Sub

' EXPECTATION1 projection: header marker/draft/sequence/terminal StepId/kind;
' subsequent rows are StepId/control/outcome/retry/caption, tab/CRLF separated.
' These drafts are authored intent only, never activity or workflow commands.
Public Function OpenExpectation(ByVal context As String, ByRef projection As String, ByRef notice As String, _
                                Optional ByVal pathId As String = "", Optional ByVal guideDraftId As String = "") As Boolean
    OpenExpectation = modExpectationDraft.OpenEditor(context, projection, notice, pathId, guideDraftId)
End Function

Public Function ExpectationChoices(ByVal context As String, ByVal draftId As String, ByVal controlId As String) As String
    ExpectationChoices = modExpectationDraft.Choices(context, draftId, controlId)
End Function

Public Function EditExpectation(ByVal context As String, ByVal draftId As String, ByVal command As String, _
                                 ByVal stepId As String, ByVal controlId As String, ByVal outcome As String, _
                                 ByVal retry As Boolean, ByRef projection As String, ByRef notice As String) As Boolean
    EditExpectation = modExpectationDraft.Edit(context, draftId, command, stepId, controlId, outcome, retry, projection, notice)
End Function

Public Function UseExpectation(ByVal context As String, ByVal draftId As String, ByVal terminalStepId As String, _
                                ByVal terminalKind As String, ByRef notice As String) As Boolean
    UseExpectation = modExpectationDraft.UseDraft(context, draftId, terminalStepId, terminalKind, notice)
End Function

Public Sub CloseExpectation(ByVal context As String, ByVal draftId As String)
    modExpectationDraft.CloseContext context, draftId
End Sub
