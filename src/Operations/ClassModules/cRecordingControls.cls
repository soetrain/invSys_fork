VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "cRecordingControls"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private mButtons As Collection
Private mBindings As Collection
Private mStatus As MSForms.Label
Private mContext As String
Private mRendering As Boolean
Private mReview As frmRecordingReview
Private mNote As frmRecordingNote
Private WithEvents mNoteButton As MSForms.CommandButton
Private WithEvents mExpectationButton As MSForms.CommandButton

Public Sub Initialize(ByVal form As Object)
    Dim command As Variant, button As MSForms.CommandButton, binding As cRecordingButton
    Set mButtons = New Collection: Set mBindings = New Collection
    For Each command In Array("Start", "Stop", "Cancel")
        Set button = form.Controls.Add("Forms.CommandButton.1", "btn" & CStr(command) & "Recording", True)
        button.Caption = CStr(command) & " Recording"
        mButtons.Add button, CStr(command)
        Set binding = New cRecordingButton
        binding.Connect button, Me, CStr(command)
        mBindings.Add binding
    Next command
    Set mStatus = form.Controls.Add("Forms.Label.1", "lblRecordingStatus", True)
    mStatus.WordWrap = True
    Set mExpectationButton = form.Controls.Add("Forms.CommandButton.1", "btnRecordingExpectation", True)
    mExpectationButton.Caption = "Expected conclusion"
    Set mNoteButton = form.Controls.Add("Forms.CommandButton.1", "btnOpenActionNote", True)
    mNoteButton.Caption = "Action note"
End Sub

Public Sub BindContext(ByVal context As String)
    If mContext <> "" And mContext <> context Then
        CloseEditor: CloseNote
        If Not mReview Is Nothing Then Unload mReview
        Set mReview = Nothing
        modActionRecording.ContextClosed mContext
    End If
    mContext = context
    Render
End Sub

Public Sub Execute(ByVal command As String)
    Dim report As String, succeeded As Boolean
    Select Case command
        Case "Start"
            succeeded = modActionRecording.Control(mContext, "StartManual", report)
            If succeeded Then Set mNote = New frmRecordingNote: mNote.OpenFor mContext
        Case "Stop", "Cancel"
            succeeded = modActionRecording.Control(mContext, "Viewer" & command, report)
            If succeeded And Left$(report, 17) = "Review recording:" Then
                If Not mNote Is Nothing Then mNote.Hide
                If mReview Is Nothing Then Set mReview = New frmRecordingReview
                mReview.OpenFor Me, mContext, command = "Cancel"
            End If
    End Select
    Render
    If Not succeeded Then mStatus.Caption = report: mStatus.ControlTipText = report
End Sub

Public Sub Render()
    Dim active As Boolean, canStart As Boolean
    If mStatus Is Nothing Or mRendering Then Exit Sub
    On Error GoTo Done
    mRendering = True
    mStatus.Caption = modActionRecording.Status(mContext, active, canStart)
    mStatus.ControlTipText = mStatus.Caption
    mButtons("Start").Enabled = canStart
    mButtons("Stop").Enabled = active Or Left$(mStatus.Caption, 17) = "Review recording:"
    mButtons("Cancel").Enabled = active
    mExpectationButton.Enabled = active
    mNoteButton.Enabled = active And Not mNote Is Nothing
    If canStart Then CloseNote
    If Not active Then CloseEditor
Done:
    mRendering = False
End Sub

Public Sub Arrange(ByVal visible As Boolean, ByVal width As Single)
    Dim button As MSForms.CommandButton, index As Long
    If mButtons Is Nothing Then Exit Sub
    For Each button In mButtons
        button.Visible = visible
        button.Move 12 + index * 124, 184, 116, 26
        index = index + 1
    Next button
    mStatus.Visible = visible
    mExpectationButton.Visible = visible
    mExpectationButton.Move 392, 184, 136, 26
    mNoteButton.Visible = visible
    mNoteButton.Move 536, 184, 90, 26
    mStatus.Move 634, 184, width - 622, 40
End Sub

Public Sub Disconnect()
    Dim binding As cRecordingButton
    If mBindings Is Nothing Then Exit Sub
    CloseEditor
    If Not mReview Is Nothing Then Unload mReview
    Set mReview = Nothing
    modActionRecording.ContextClosed mContext
    For Each binding In mBindings: binding.Disconnect: Next binding
    Set mBindings = Nothing: Set mButtons = Nothing: Set mStatus = Nothing
    mContext = ""
    CloseNote
    Set mExpectationButton = Nothing: Set mNoteButton = Nothing
End Sub

Private Sub CloseNote()
    If Not mNote Is Nothing Then Unload mNote
    Set mNote = Nothing
End Sub

Private Sub mNoteButton_Click()
    If Not mNote Is Nothing Then mNote.OpenFor mContext
End Sub

Public Sub ResumeNote()
    If Not mNote Is Nothing Then mNote.OpenFor mContext
End Sub

Private Sub mExpectationButton_Click()
    modExpectationEditor.OpenForRecording mContext
End Sub

Private Sub CloseEditor()
    modExpectationEditor.CloseRecording mContext
End Sub
