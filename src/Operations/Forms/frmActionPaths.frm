VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmActionPaths
   Caption         =   "Action Paths"
   ClientHeight    =   8400
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   12000
   StartUpPosition =   1
End
Attribute VB_Name = "frmActionPaths"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'@RuntimeStubUserFormCode
Option Explicit

Private mContext As String
Private mLoading As Boolean
Private mLoadedRows As String
Private mLoadedNotice As String
Private mSnapshotReady As Boolean
Private mResizeReady As Boolean
Private mLayout As cOperationsAnchorManager
Private WithEvents mSearch As MSForms.TextBox
Private WithEvents mPaths As MSForms.ListBox
Private WithEvents mRefresh As MSForms.CommandButton
Private WithEvents mClose As MSForms.CommandButton
Private mEvidence As MSForms.TextBox
Private mStatus As MSForms.Label
Private mSummary As MSForms.Label
Private WithEvents mExpected As MSForms.CommandButton
Private mSelectedId As String
Private mBinding As String
Private mEvaluationId As String
Private WithEvents mEvaluate As MSForms.CommandButton
Private mEvaluation As MSForms.TextBox
Private mEvaluationStatus As MSForms.Label
Private WithEvents mCreateGuide As MSForms.CommandButton
Private WithEvents mPublishedGuides As MSForms.CommandButton
Private mGuideLibrary As frmActionPathLibrary
Private WithEvents mViewActionPath As MSForms.CommandButton
Private mView As frmActionPathView
Private WithEvents mChooseGuideActions As MSForms.CommandButton
Private mGuideActionPicker As frmGuideActionPicker

Private Sub UserForm_Initialize()
    Dim definition As Variant, control As Object
    Me.Caption = "Action Paths"
    Me.Width = 820: Me.Height = 640
    Set mLayout = modOperationsLayout.OperationsAnchorManager()
    mLayout.ConfigureForForm Me, 720, 520
    For Each definition In Array( _
        Array("Label", "lblPathSearch", "Search recordings", 12, 12, 130, 20, 3), _
        Array("TextBox", "txtPathSearch", "", 148, 10, 550, 24, 7), _
        Array("CommandButton", "btnPathRefresh", "Refresh", 708, 10, 92, 26, 6), _
        Array("Label", "lblPathList", "Saved recordings", 12, 44, 276, 20, 7), _
        Array("CommandButton", "btnChooseGuideActions", "Choose tracked actions", 300, 40, 176, 24, 6), _
        Array("CommandButton", "btnPublishedGuides", "Published guides", 486, 40, 154, 24, 6), _
        Array("CommandButton", "btnCreateGuide", "Create guide", 650, 40, 150, 24, 6), _
        Array("ListBox", "lstActionPaths", "", 12, 68, 788, 130, 7), _
        Array("Label", "lblPathEvidence", "Observed controls / Saved result", 12, 208, 286, 20, 7), _
        Array("CommandButton", "btnViewActionPath", "View guide and run", 310, 204, 212, 26, 6), _
        Array("CommandButton", "btnEvaluatePath", "Evaluate", 532, 204, 90, 26, 6), _
        Array("CommandButton", "btnExpectedConclusion", "Expected conclusion", 630, 204, 170, 26, 6), _
        Array("TextBox", "txtPathEvidence", "", 12, 232, 426, 250, 15), _
        Array("TextBox", "txtPathEvaluation", "", 450, 232, 350, 250, 14), _
        Array("Label", "lblExpectationSummary", "", 12, 490, 788, 24, 13), _
        Array("Label", "lblEvaluationStatus", "", 12, 522, 788, 32, 13), _
        Array("Label", "lblPathStatus", "Select a recording to inspect its evidence.", 12, 560, 680, 40, 13), _
        Array("CommandButton", "btnClose", "Close", 714, 564, 86, 28, 12))
        Set control = Me.Controls.Add("Forms." & definition(0) & ".1", CStr(definition(1)), True)
        control.Move definition(3), definition(4), definition(5), definition(6)
        If definition(0) = "Label" Or definition(0) = "CommandButton" Then control.Caption = definition(2)
        mLayout.RegisterControl control, CLng(definition(7))
    Next definition
    Set mSearch = Me.Controls("txtPathSearch"): Set mRefresh = Me.Controls("btnPathRefresh")
    Set mPaths = Me.Controls("lstActionPaths"): Set mEvidence = Me.Controls("txtPathEvidence")
    Set mStatus = Me.Controls("lblPathStatus"): Set mClose = Me.Controls("btnClose")
    Set mSummary = Me.Controls("lblExpectationSummary"): Set mExpected = Me.Controls("btnExpectedConclusion")
    Set mEvaluate = Me.Controls("btnEvaluatePath"): Set mEvaluation = Me.Controls("txtPathEvaluation")
    Set mEvaluationStatus = Me.Controls("lblEvaluationStatus")
    Set mCreateGuide = Me.Controls("btnCreateGuide"): mCreateGuide.Enabled = False
    Set mPublishedGuides = Me.Controls("btnPublishedGuides")
    Set mChooseGuideActions = Me.Controls("btnChooseGuideActions")
    Set mViewActionPath = Me.Controls("btnViewActionPath"): mViewActionPath.Enabled = False
    mViewActionPath.ControlTipText = "Compare the guide with the selected recording. Opens a read-only view."
    mEvaluate.ControlTipText = "Check this saved recording against an expected conclusion."
    mExpected.ControlTipText = "Add an optional business-outcome check to this recording."
    mEvaluation.MultiLine = True: mEvaluation.WordWrap = True: mEvaluation.Locked = True
    mEvaluation.ScrollBars = fmScrollBarsVertical: mEvaluationStatus.WordWrap = True
    mEvaluate.Enabled = False
    mExpected.Enabled = False: mSummary.WordWrap = True
    mPaths.ColumnCount = 3: mPaths.ColumnWidths = "0 pt;340 pt;300 pt": mPaths.IntegralHeight = False
    mEvidence.MultiLine = True: mEvidence.WordWrap = True: mEvidence.Locked = True
    mEvidence.ScrollBars = fmScrollBarsVertical
    mStatus.WordWrap = True
End Sub

Public Sub BindContext(ByVal context As String)
    If mContext <> context Then ClearContent "Loading recording library."
    mContext = context
    RefreshPaths
End Sub

Private Function ContextValid() As Boolean
    ContextValid = (mContext <> "" And mContext = modActivity.CaptureContext())
    If Not ContextValid Then ClearContent "Unavailable: the invSys session or warehouse changed. Reopen Viewer."
End Function

Private Sub RefreshPaths()
    Dim rows As String, notice As String, selected As String
    On Error GoTo Failed
    If mLoading Then Exit Sub
    If Not ContextValid() Then Exit Sub
    If mPaths.ListIndex >= 0 Then selected = CStr(mPaths.List(mPaths.ListIndex, 0))
    mSnapshotReady = False: mLoadedRows = "": mLoadedNotice = ""
    mLoading = True: mPaths.Clear: mEvidence.Value = "": mLoading = False
    If Not modActionPathRead.ListPaths(mContext, "", rows, notice) Then
        ClearSelectedRecording
        mChooseGuideActions.Enabled = False
        mStatus.Caption = notice
        Exit Sub
    End If
    mLoadedRows = rows: mLoadedNotice = notice: mSnapshotReady = True
    FilterLoadedPaths selected
    mStatus.Caption = notice
    ReadSelection
    Exit Sub
Failed:
    mLoading = False
    ClearContent "Unavailable: the recording library could not be displayed."
End Sub

Private Sub FilterLoadedPaths(ByVal selected As String)
    Dim row As Variant, fields As Variant, index As Long, search As String

    mLoading = True: mPaths.Clear
    If mSnapshotReady Then
        search = CStr(mSearch.Value)
        For Each row In Split(mLoadedRows, vbCrLf)
            If CStr(row) <> "" Then
                If search = "" Or InStr(1, CStr(row), search, vbTextCompare) > 0 Then
                    fields = Split(CStr(row), vbTab)
                    If UBound(fields) < 2 Or UBound(fields) > 3 Then Err.Raise 5, , "Invalid recording header."
                    mPaths.AddItem CStr(fields(0))
                    For index = 1 To 2: mPaths.List(mPaths.ListCount - 1, index) = CStr(fields(index)): Next index
                    If CStr(fields(0)) = selected Then mPaths.ListIndex = mPaths.ListCount - 1
                End If
            End If
        Next row
    End If
    mLoading = False
End Sub

Private Sub ClearSelectedRecording()
    If mSelectedId = "" And mPaths.ListIndex < 0 And CStr(mEvidence.Value) = "" Then Exit Sub
    CloseActionPathView
    ClosePublishedGuides
    ClearEvaluation
    modExpectationEditor.CloseLibrary Me
    modGuideEditor.CloseLibrary Me
    modActionPathRead.ClearSelection mContext
    mSelectedId = "": mBinding = "": mEvidence.Value = "": mSummary.Caption = ""
    mExpected.Enabled = False: mEvaluate.Enabled = False: mCreateGuide.Enabled = False
    mViewActionPath.Enabled = False
End Sub

Private Sub ReadSelection()
    Dim evidence As String, notice As String, succeeded As Boolean, selected As String, binding As String
    If mLoading Then Exit Sub
    mEvidence.Value = ""
    If Not ContextValid() Then Exit Sub
    mChooseGuideActions.Enabled = modGuideActionPicker.CanOpen(mContext, notice)
    mChooseGuideActions.ControlTipText = notice
    If Not mChooseGuideActions.Enabled Then mStatus.Caption = notice
    If mPaths.ListIndex >= 0 Then selected = CStr(mPaths.List(mPaths.ListIndex, 0))
    If mSelectedId <> selected Then
        mBinding = ""
        ClearEvaluation
        modExpectationEditor.CloseLibrary Me
        modGuideEditor.CloseLibrary Me
        modActionPathRead.ClearSelection mContext
    End If
    mSelectedId = selected: mExpected.Enabled = False: mEvaluate.Enabled = False: mSummary.Caption = ""
    mViewActionPath.Enabled = False
    mCreateGuide.Enabled = False
    If selected = "" Then Exit Sub
    succeeded = modActionPathRead.ReadPath(mContext, selected, evidence, notice)
    mStatus.Caption = notice
    If succeeded Then
        binding = modPathEvaluation.SelectedBinding(mContext, selected)
        If mBinding <> binding Then
            ClearEvaluation
            modGuideEditor.CloseLibrary Me
        End If
        mBinding = binding
        mEvidence.Value = evidence: mExpected.Enabled = True: mEvaluate.Enabled = True
        mCreateGuide.Enabled = modActionGuideDraft.CanCreate(mContext, selected)
        RefreshExpectation
        ReadEvaluation
    Else
        mBinding = ""
        modExpectationEditor.CloseLibrary Me
        modGuideEditor.CloseLibrary Me
        ClearEvaluation
    End If
End Sub

Public Sub RefreshExpectation()
    Dim key As String, notice As String
    If Not ContextValid() Or mSelectedId = "" Then Exit Sub
    mSummary.Caption = modActionPathRead.ExpectationSummary(mContext, mSelectedId)
    mViewActionPath.Enabled = (modPathPresentation.Capture(mContext, mSelectedId, key, notice) <> "")
End Sub

Private Sub mCreateGuide_Click()
    Dim originalCaption As String
    originalCaption = Me.Caption
    On Error GoTo Failed
    Me.Caption = originalCaption & " - Opening guide..."
    Me.Repaint
    If ContextValid() And mSelectedId <> "" Then modGuideEditor.OpenForRun mContext, mSelectedId, Me
Finished:
    On Error GoTo 0
    If modOperationsFormLifetime.IsLoaded(Me) Then Me.Caption = originalCaption
    Exit Sub
Failed:
    mStatus.Caption = "Unavailable: the guide could not be opened."
    Resume Finished
End Sub

Private Sub mExpected_Click()
    If Not ContextValid() Or mSelectedId = "" Then Exit Sub
    modExpectationEditor.OpenForRun mContext, mSelectedId, Me
End Sub

Private Sub mEvaluate_Click()
    Dim evaluationId As String, text As String, notice As String, succeeded As Boolean
    Dim context As String, pathId As String, binding As String
    If Not ContextValid() Or mSelectedId = "" Then Exit Sub
    context = mContext: pathId = mSelectedId: binding = mBinding
    If binding = "" Or binding <> modPathEvaluation.SelectedBinding(context, pathId) Then Exit Sub
    mEvaluate.Enabled = False
    succeeded = modPathEvaluation.Evaluate(context, pathId, mEvaluationId, evaluationId, text, notice)
    If Not ContextValid() Then Exit Sub
    If context <> mContext Or pathId <> mSelectedId Or binding <> mBinding Then Exit Sub
    If binding <> modPathEvaluation.SelectedBinding(context, pathId) Then Exit Sub
    mEvaluationId = evaluationId: mEvaluation.Value = text: mEvaluationStatus.Caption = notice
    mEvaluate.Enabled = True
End Sub

Private Sub ReadEvaluation()
    Dim text As String, notice As String, succeeded As Boolean
    Dim binding As String, evaluationId As String
    If mEvaluationId = "" Then Exit Sub
    binding = mBinding: evaluationId = mEvaluationId
    succeeded = modPathEvaluation.ReadSaved(mContext, mSelectedId, mEvaluationId, text, notice)
    If Not ContextValid() Then Exit Sub
    If binding <> mBinding Or evaluationId <> mEvaluationId Then Exit Sub
    mEvaluation.Value = text: mEvaluationStatus.Caption = notice
End Sub

Private Sub ClearEvaluation()
    mEvaluationId = "": mEvaluation.Value = "": mEvaluationStatus.Caption = "": mEvaluate.Enabled = False
End Sub

Public Sub ClearContent(ByVal notice As String)
    CloseGuideActionPicker
    CloseActionPathView
    ClosePublishedGuides
    ClearEvaluation
    modExpectationEditor.CloseLibrary Me
    modGuideEditor.CloseLibrary Me
    modActionPathRead.ClearSelection mContext
    mLoadedRows = "": mLoadedNotice = "": mSnapshotReady = False
    mLoading = True
    mPaths.Clear: mEvidence.Value = "": mStatus.Caption = notice
    mSelectedId = "": mBinding = "": mSummary.Caption = "": mExpected.Enabled = False
    mCreateGuide.Enabled = False
    mChooseGuideActions.Enabled = False
    mViewActionPath.Enabled = False
    mLoading = False
End Sub

Private Sub mPaths_Change()
    ReadSelection
End Sub

Private Sub mSearch_Change()
    On Error GoTo Failed
    If mLoading Then Exit Sub
    If Not ContextValid() Then Exit Sub
    ClearSelectedRecording
    FilterLoadedPaths ""
    If mSnapshotReady Then mStatus.Caption = mLoadedNotice
    Exit Sub
Failed:
    mLoading = False
    ClearContent "Unavailable: the recording library could not be displayed."
End Sub

Private Sub mRefresh_Click()
    RefreshPaths
End Sub

Private Sub mClose_Click()
    CloseGuideActionPicker
    CloseActionPathView
    ClosePublishedGuides
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        CloseGuideActionPicker
        CloseActionPathView
        ClosePublishedGuides
        Cancel = True: Me.Hide
    Else
        ClearContent ""
    End If
End Sub

Private Sub mChooseGuideActions_Click()
    Dim notice As String
    If Not ContextValid() Then Exit Sub
    If Not modGuideActionPicker.CanOpen(mContext, notice) Then mStatus.Caption = notice: Exit Sub
    If Not mGuideActionPicker Is Nothing Then
        If mGuideActionPicker.Visible Then
            If mGuideActionPicker.RefreshChoices() Then Exit Sub
        End If
        CloseGuideActionPicker
    End If
    Set mGuideActionPicker = New frmGuideActionPicker
    If mGuideActionPicker.BindContext(mContext, Me) Then mGuideActionPicker.Show vbModeless Else CloseGuideActionPicker
End Sub

Public Sub CloseGuideActionPicker()
    Dim closing As frmGuideActionPicker
    Set closing = mGuideActionPicker
    Set mGuideActionPicker = Nothing
    If modOperationsFormLifetime.IsLoaded(closing) Then Unload closing
End Sub

Public Sub ForgetClosedGuideActionPicker(ByVal picker As frmGuideActionPicker)
    If mGuideActionPicker Is picker Then Set mGuideActionPicker = Nothing
End Sub

Private Sub mPublishedGuides_Click()
    If Not ContextValid() Then Exit Sub
    If Not mGuideLibrary Is Nothing Then
        If Not mGuideLibrary.Visible Then ClosePublishedGuides
    End If
    If mGuideLibrary Is Nothing Then
        Set mGuideLibrary = New frmActionPathLibrary
        mGuideLibrary.BindContext mContext, Me
    End If
    mGuideLibrary.BindObservedRun mSelectedId, mBinding
    If Not mGuideLibrary.Visible Then mGuideLibrary.Show vbModeless
End Sub

Public Function ObservedRunMatches(ByVal pathId As String, ByVal binding As String) As Boolean
    If Not ContextValid() Then Exit Function
    If pathId = "" Or pathId <> mSelectedId Or binding = "" Or binding <> mBinding Then Exit Function
    ObservedRunMatches = (binding = modPathEvaluation.SelectedBinding(mContext, pathId))
End Function

Public Function UseGuideForRun(ByVal pathId As String, ByVal binding As String, ByVal key As String, _
                               ByRef notice As String) As Boolean
    notice = "The selected recording changed. Reopen Published guides from the intended recording."
    If Not ObservedRunMatches(pathId, binding) Then Exit Function
    If Not modPathEvaluation.UseGuide(mContext, pathId, binding, key, notice) Then Exit Function
    If Not ObservedRunMatches(pathId, binding) Then Exit Function
    modExpectationEditor.CloseLibrary Me
    ClearEvaluation
    mEvaluate.Enabled = True
    RefreshExpectation
    UseGuideForRun = True
End Function

Public Sub ClosePublishedGuides()
    If mGuideLibrary Is Nothing Then Exit Sub
    If modOperationsFormLifetime.IsLoaded(mGuideLibrary) Then
        mGuideLibrary.ReleaseReader
        Unload mGuideLibrary
    End If
    Set mGuideLibrary = Nothing
End Sub

Public Sub ClosePublishedGuidesIfCurrent(ByVal reader As frmActionPathLibrary)
    If mGuideLibrary Is Nothing Then Exit Sub
    If mGuideLibrary Is reader Then ClosePublishedGuides
End Sub

Private Sub mViewActionPath_Click()
    Dim binding As String, key As String, notice As String
    If Not ContextValid() Then Exit Sub
    binding = modPathPresentation.Capture(mContext, mSelectedId, key, notice)
    If binding = "" Then mViewActionPath.Enabled = False: mStatus.Caption = notice: Exit Sub
    If Not mView Is Nothing Then
        If mView.MatchesPair(mContext, mSelectedId, binding) Then
            If mView.RefreshView() Then
                If Not mView.Visible Then mView.Show vbModeless
                Exit Sub
            End If
        End If
        CloseActionPathView
    End If
    Set mView = New frmActionPathView
    If mView.BindPair(Me, mContext, mSelectedId, binding, key) Then mView.Show vbModeless Else CloseActionPathView
End Sub

Public Function ReadViewEvaluation(ByVal pathId As String, ByVal binding As String, ByRef evaluationId As String) As Boolean
    Dim key As String, notice As String
    evaluationId = ""
    If mContext = "" Or mContext <> modActivity.CaptureContext() Or pathId = "" Or pathId <> mSelectedId Then Exit Function
    If binding = "" Or binding <> modPathPresentation.Capture(mContext, pathId, key, notice) Then Exit Function
    evaluationId = mEvaluationId: ReadViewEvaluation = True
End Function

Public Sub CloseActionPathView()
    If mView Is Nothing Then Exit Sub
    If modOperationsFormLifetime.IsLoaded(mView) Then
        mView.ReleaseView
        Unload mView
    End If
    Set mView = Nothing
End Sub

Private Sub UserForm_Activate()
    If Not ContextValid() Then Exit Sub
    If Not mResizeReady Then
        modUserFormResizeWin.EnableResizableUserForm Me, True, True
        mResizeReady = True
    End If
    mLayout.ApplyAnchoredLayout
    ReadSelection
End Sub

Private Sub UserForm_Layout()
    If Not mLayout Is Nothing Then mLayout.ApplyAnchoredLayout
End Sub
