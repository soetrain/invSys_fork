VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRecordingReview
   Caption         =   "Review recording"
   ClientHeight    =   4000
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   6900
   StartUpPosition =   1
End
Attribute VB_Name = "frmRecordingReview"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'@RuntimeStubUserFormCode
Option Explicit

Private mContext As String
Private mOwner As cRecordingControls
Private mLayout As cOperationsAnchorManager
Private mResizeReady As Boolean
Private mLoading As Boolean
Private mConfirm As Boolean
Private mSummary As MSForms.Label
Private mNotice As MSForms.Label
Private WithEvents mTitle As MSForms.TextBox
Private WithEvents mPurpose As MSForms.TextBox
Private WithEvents mSave As MSForms.CommandButton
Private WithEvents mResume As MSForms.CommandButton
Private WithEvents mDiscard As MSForms.CommandButton

Private Function LabelAt(ByVal key As String, ByVal caption As String, ByVal top As Single) As MSForms.Label
    Set LabelAt = Me.Controls.Add("Forms.Label.1", key, True)
    LabelAt.Caption = caption
    LabelAt.Move 12, top, 416, 26
End Function

Private Function ButtonAt(ByVal key As String, ByVal caption As String, ByVal left As Single) As MSForms.CommandButton
    Set ButtonAt = Me.Controls.Add("Forms.CommandButton.1", key, True)
    ButtonAt.Caption = caption
    ButtonAt.Move left, 185, 128, 27
End Function

Private Sub UserForm_Initialize()
    Me.Caption = "Review recording": Me.Width = 454: Me.Height = 250
    Set mLayout = modOperationsLayout.OperationsAnchorManager()
    mLayout.ConfigureForForm Me, 454, 250
    Set mSummary = LabelAt("lblSummary", "", 10)
    LabelAt "lblTitle", "Recording title (required)", 36
    Set mTitle = Me.Controls.Add("Forms.TextBox.1", "txtRecordingTitle", True)
    mTitle.Move 12, 51, 416, 20: mTitle.MaxLength = 100
    LabelAt "lblPurpose", "Purpose (optional) - what does this recording demonstrate?", 81
    Set mPurpose = Me.Controls.Add("Forms.TextBox.1", "txtRecordingPurpose", True)
    mPurpose.Move 12, 97, 416, 22: mPurpose.MaxLength = 500
    Set mNotice = LabelAt("lblReviewNotice", "", 135)
    mNotice.Height = 44
    Set mSave = ButtonAt("btnReviewSave", "Save recording", 12)
    Set mResume = ButtonAt("btnReviewResume", "Resume recording", 154)
    Set mDiscard = ButtonAt("btnReviewDiscard", "Discard...", 300)
    mLayout.RegisterControl mTitle, 7: mLayout.RegisterControl mPurpose, 7
    mLayout.RegisterControl mSummary, 7: mLayout.RegisterControl mNotice, 7
End Sub

Private Sub UserForm_Activate()
    If Not mResizeReady Then
        modUserFormResizeWin.EnableResizableUserForm Me, True, True
        mResizeReady = True
    End If
End Sub

Private Sub UserForm_Layout()
    If Not mLayout Is Nothing Then mLayout.ApplyAnchoredLayout
End Sub

Public Sub OpenFor(ByVal owner As cRecordingControls, ByVal context As String, ByVal confirm As Boolean)
    Dim title As String, purpose As String, summary As String, pendingCommand As String
    If Not modActionRecording.ReviewDetails(context, title, purpose, summary, pendingCommand) Then Exit Sub
    Set mOwner = owner: mContext = context: mLoading = True
    mTitle.Value = title: mPurpose.Value = purpose: mSummary.Caption = summary
    mLoading = False
    mTitle.Locked = False: mPurpose.Locked = False
    mResume.Enabled = True: mDiscard.Enabled = True
    SetConfirmation confirm
    If pendingCommand <> "" Then OnlyRetry pendingCommand
    If Not Me.Visible Then Me.Show vbModeless
    If Not mTitle.Locked Then mTitle.SetFocus
End Sub

Private Sub SetConfirmation(ByVal confirm As Boolean)
    mConfirm = confirm
    mSave.Enabled = Not confirm
    mResume.Caption = IIf(confirm, "Keep draft", "Resume recording")
    mDiscard.Caption = IIf(confirm, "Confirm discard", "Discard...")
    mNotice.Caption = IIf(confirm, "Discard this recording? Its actions will be excluded from saved recordings.", "Capture is paused. This draft is available in this Excel session.")
End Sub

Private Sub RememberText()
    Dim notice As String
    If mLoading Or mContext = "" Then Exit Sub
    modActionRecording.Control mContext, "EditReview", notice, CStr(mTitle.Value), CStr(mPurpose.Value)
End Sub

Private Sub OnlyRetry(ByVal command As String)
    mTitle.Locked = True: mPurpose.Locked = True: mResume.Enabled = False
    mConfirm = (command = "Discard")
    mDiscard.Enabled = mConfirm: mSave.Enabled = Not mConfirm
    mDiscard.Caption = IIf(mConfirm, "Retry discard", "Discard...")
    mNotice.Caption = "Draft retained in this Excel session. Retry " & LCase$(command) & " when storage is available."
End Sub

Private Sub Finish(ByVal command As String)
    Dim notice As String
    If modActionRecording.Control(mContext, command, notice, CStr(mTitle.Value), CStr(mPurpose.Value)) Then
        Me.Hide
        mOwner.Render
        If command = "Resume" Then mOwner.ResumeNote
        Set mOwner = Nothing
    Else
        mNotice.Caption = notice
        If InStr(1, notice, "Retry the closing operation", vbTextCompare) > 0 Then
            OnlyRetry command
        End If
    End If
End Sub

Private Sub mSave_Click()
    Finish "Save"
End Sub

Private Sub mResume_Click()
    If mConfirm Then SetConfirmation False Else Finish "Resume"
End Sub

Private Sub mDiscard_Click()
    If mConfirm Then Finish "Discard" Else SetConfirmation True
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    RememberText
    If CloseMode = vbFormControlMenu Then Cancel = True: Me.Hide
    Set mOwner = Nothing
End Sub
