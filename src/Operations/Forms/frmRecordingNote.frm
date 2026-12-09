VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmRecordingNote
   Caption         =   "Recording note"
   ClientHeight    =   1905
   ClientWidth     =   4980
   StartUpPosition =   0
End
Attribute VB_Name = "frmRecordingNote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'@RuntimeStubUserFormCode
Option Explicit

Private mContext As String
Private mActivityId As String
Private mLoading As Boolean
Private mDirty As Boolean
Private mLayout As cOperationsAnchorManager
Private mResizable As Boolean
Private mLabel As MSForms.Label
Private WithEvents mText As MSForms.TextBox
Private WithEvents mAttach As MSForms.CommandButton

Private Sub UserForm_Initialize()
    Me.Caption = "Recording note": Me.Width = 345: Me.Height = 128
    Me.Left = Application.Left + Application.Width - Me.Width - 12
    Me.Top = Application.Top + 110
    Set mLayout = modOperationsLayout.OperationsAnchorManager()
    mLayout.ConfigureForForm Me, 345, 128
    Set mLabel = Me.Controls.Add("Forms.Label.1", "lblNoteTarget", True)
    mLabel.Move 8, 6, 318, 25
    Set mText = Me.Controls.Add("Forms.TextBox.1", "txtActionNote", True)
    mText.Move 8, 32, 318, 22: mText.MaxLength = 500
    Set mAttach = Me.Controls.Add("Forms.CommandButton.1", "btnAttachNote", True)
    mAttach.Move 210, 61, 116, 24: mAttach.Caption = "Attach note"
    mLayout.RegisterControl mLabel, 7: mLayout.RegisterControl mText, 7
    mLayout.RegisterControl mAttach, 6
End Sub

Public Sub OpenFor(ByVal context As String)
    mContext = context
    If Not mDirty Then RefreshTarget
    If Not Me.Visible Then Me.Show vbModeless
End Sub

Private Sub UserForm_Layout()
    If Not mLayout Is Nothing Then mLayout.ApplyAnchoredLayout
End Sub

Private Sub UserForm_Activate()
    If Not mResizable Then
        modUserFormResizeWin.EnableResizableUserForm Me, True, True
        mResizable = True
    End If
    If Not mDirty Then RefreshTarget
End Sub

Private Sub RefreshTarget()
    Dim caption As String, instruction As String
    mLoading = True
    If modActionRecording.NoteTarget(mContext, mActivityId, caption, instruction) Then
        mLabel.Caption = "Note for " & caption
    Else
        mLabel.Caption = "Perform a recorded action, then add a note."
    End If
    mText.Value = instruction: mLoading = False
End Sub

Private Sub mText_Change()
    Dim caption As String, previous As String
    If mLoading Then Exit Sub
    If mDirty Then
        If Len(mText.Value) = 0 Then mDirty = False
        Exit Sub
    End If
    If modActionRecording.NoteTarget(mContext, mActivityId, caption, previous) Then mLabel.Caption = "Note for " & caption
    mDirty = True
End Sub

Private Sub mAttach_Click()
    If modActionRecording.AttachNote(mContext, mActivityId, CStr(mText.Value)) Then
        mDirty = False: mLabel.Caption = "Note attached."
    Else
        mLabel.Caption = "The recorded action changed. Copy your text, then clear this note to choose the new action."
    End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True: Me.Hide
    End If
End Sub
