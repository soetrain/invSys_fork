VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmActionPathLibrary
   Caption         =   "Published guides"
   ClientHeight    =   9600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13500
   StartUpPosition =   1
End
Attribute VB_Name = "frmActionPathLibrary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'@RuntimeStubUserFormCode
Option Explicit

Private mContext As String
Private mLoading As Boolean
Private mLoadedRows As String, mLoadedNotice As String
Private mSnapshotReady As Boolean
Private mNativeClosePending As Boolean
Private mResizeReady As Boolean
Private mLayout As cOperationsAnchorManager
Private mOwner As frmActionPaths
Private WithEvents mSearch As MSForms.TextBox
Private WithEvents mGuides As MSForms.ListBox
Private WithEvents mRefresh As MSForms.CommandButton
Private WithEvents mClose As MSForms.CommandButton
Private WithEvents mExport As MSForms.CommandButton
Private WithEvents mImport As MSForms.CommandButton
Private mTransferring As Boolean
Private mTransferStatus As String
Private mInstructions As MSForms.TextBox
Private mObservations As MSForms.TextBox
Private mSource As MSForms.Label
Private mStatus As MSForms.Label
Private mObserved As MSForms.Label
Private WithEvents mUse As MSForms.CommandButton
Private WithEvents mEdit As MSForms.CommandButton
Private WithEvents mConfigure As MSForms.CommandButton
Private mExecution As frmActionPathExecution
Private WithEvents mRunHowTo As MSForms.CommandButton
Private mRunner As frmActionPathRun
Private mRunnerContext As String
Private mRunnerGuide As String
Private mObservedId As String
Private mObservedBinding As String

Private Sub UserForm_Initialize()
    Dim definition As Variant, control As Object
    Me.Caption = "Published guides": Me.Width = 900: Me.Height = 650
    Set mLayout = modOperationsLayout.OperationsAnchorManager()
    mLayout.ConfigureForForm Me, 760, 600
    For Each definition In Array( _
        Array("Label", "lblPublishedSearch", "Search Subject, Title, Tags or ID", 12, 12, 150, 20, 3), _
        Array("TextBox", "txtGuideSearch", "", 170, 10, 384, 24, 7), _
        Array("CommandButton", "btnExportGuide", "Export", 566, 10, 98, 26, 6), _
        Array("CommandButton", "btnImportGuide", "Import", 674, 10, 98, 26, 6), _
        Array("CommandButton", "btnRefreshGuides", "Refresh", 782, 10, 98, 26, 6), _
        Array("Label", "lblPublishedSubject", "Subject", 12, 44, 190, 18, 1), _
        Array("Label", "lblPublishedTitle", "Title", 212, 44, 260, 18, 7), _
        Array("Label", "lblPublishedVersion", "Version", 482, 44, 80, 18, 6), _
        Array("Label", "lblPublishedTags", "Tags", 572, 44, 308, 18, 6), _
        Array("ListBox", "lstPublishedGuides", "", 12, 66, 868, 96, 7), _
        Array("Label", "lblPublishedGuideSource", "", 12, 172, 868, 108, 7), _
        Array("Label", "lblPublishedGuideStatus", "", 12, 284, 868, 24, 7), _
        Array("Label", "lblPublishedAuthored", "Authored instructions - reviewed guide order", 12, 312, 350, 20, 3), _
        Array("Label", "lblPublishedObserved", "Observed controls - original source order", 452, 312, 428, 20, 7), _
        Array("TextBox", "txtPublishedInstructions", "", 12, 340, 426, 190, 11), _
        Array("TextBox", "txtPublishedObservations", "", 452, 340, 428, 190, 15), _
        Array("Label", "lblGuideObservedRun", "", 12, 542, 650, 36, 13), _
        Array("CommandButton", "btnUseGuideForRun", "Use for selected run", 674, 546, 206, 28, 12), _
        Array("CommandButton", "btnEditPublishedGuide", "Edit guide", 614, 588, 150, 26, 12), _
        Array("CommandButton", "btnConfigureExecution", "Configure execution", 12, 588, 190, 26, 9), _
        Array("CommandButton", "btnRunHowTo", "Run How-To", 226, 588, 150, 26, 9), _
        Array("CommandButton", "btnCloseGuides", "Close", 782, 588, 98, 26, 12))
        Set control = Me.Controls.Add("Forms." & definition(0) & ".1", CStr(definition(1)), True)
        control.Move definition(3), definition(4), definition(5), definition(6)
        If definition(0) = "Label" Or definition(0) = "CommandButton" Then control.Caption = definition(2)
        If definition(0) = "Label" Then control.WordWrap = True
        mLayout.RegisterControl control, CLng(definition(7))
    Next definition
    Set mSearch = Me.Controls("txtGuideSearch"): Set mGuides = Me.Controls("lstPublishedGuides")
    Set mRefresh = Me.Controls("btnRefreshGuides"): Set mClose = Me.Controls("btnCloseGuides")
    Set mExport = Me.Controls("btnExportGuide"): Set mImport = Me.Controls("btnImportGuide")
    mExport.Enabled = False: mImport.Enabled = False
    Set mInstructions = Me.Controls("txtPublishedInstructions"): Set mObservations = Me.Controls("txtPublishedObservations")
    Set mSource = Me.Controls("lblPublishedGuideSource"): Set mStatus = Me.Controls("lblPublishedGuideStatus")
    Set mObserved = Me.Controls("lblGuideObservedRun"): Set mUse = Me.Controls("btnUseGuideForRun")
    Set mEdit = Me.Controls("btnEditPublishedGuide")
    Set mConfigure = Me.Controls("btnConfigureExecution"): mConfigure.Enabled = False
    Set mRunHowTo = Me.Controls("btnRunHowTo"): mRunHowTo.Enabled = False
    mRunHowTo.ControlTipText = "Open Training setup for a fresh run. Start Run executes the guide."
    mUse.Enabled = False: mEdit.Enabled = False
    mGuides.ColumnCount = 5: mGuides.BoundColumn = 1
    mGuides.ColumnWidths = "0 pt;170 pt;240 pt;65 pt;220 pt": mGuides.IntegralHeight = False
    For Each definition In Array("txtPublishedInstructions", "txtPublishedObservations")
        Set control = Me.Controls(CStr(definition))
        control.MultiLine = True: control.WordWrap = True: control.Locked = True: control.ScrollBars = fmScrollBarsVertical
    Next definition
End Sub

Public Sub BindObservedRun(ByVal pathId As String, ByVal binding As String)
    mObservedId = "": mObservedBinding = "": mObserved.Caption = "": mUse.Enabled = False
    If Not ContextValid() Then Exit Sub
    mObserved.Caption = modPathEvaluation.SelectedRunCaption(mContext, pathId, binding)
    If mObserved.Caption <> "" Then
        mObservedId = pathId: mObservedBinding = binding
    Else
        mObserved.Caption = "Select a recording in Action Paths, then reopen Published guides to use an expectation."
    End If
    ValidateSelection
End Sub

Public Sub BindContext(ByVal context As String, ByVal owner As frmActionPaths)
    mContext = context: Set mOwner = owner
    RefreshGuides
End Sub

Private Function ContextValid() As Boolean
    ContextValid = (mContext <> "" And mContext = modActivity.CaptureContext())
    If Not ContextValid Then
        mImport.Enabled = False
        mObservedId = "": mObservedBinding = "": mObserved.Caption = ""
        mLoadedRows = "": mLoadedNotice = "": mSnapshotReady = False
        mLoading = True: mGuides.Clear: mLoading = False
        ClearSelection "Unavailable: the invSys session or warehouse changed. Reopen Viewer."
    End If
End Function

Public Sub ValidateSelection(Optional ByRef transferNoticeCurrent As Boolean = False)
    Dim instructions As String, observations As String, provenance As String, notice As String, key As String, editNotice As String
    transferNoticeCurrent = False
    If mLoading Then Exit Sub
    If Not ContextValid() Then Exit Sub
    If mGuides.ListIndex < 0 Then ClearSelection "Select a published guide version.": Exit Sub
    key = CStr(mGuides.Value)
    If Not mRunner Is Nothing Then
        If mRunnerContext <> mContext Or mRunnerGuide <> key Then CloseRunner
    End If
    If Not mExecution Is Nothing Then
        If Not mExecution.Matches(mContext, key) Then CloseExecution
    End If
    modGuideEditor.ValidatePublishedSelection Me, key
    If Not modGuideLibraryRead.ReadGuide(mContext, key, instructions, observations, provenance, notice) Then
        ClearSelection notice
        Exit Sub
    End If
    If Not ContextValid() Then Exit Sub
    If CStr(mGuides.Value) <> key Then Exit Sub
    mInstructions.Value = instructions: mObservations.Value = observations
    mRunHowTo.Enabled = True
    mSource.Caption = provenance: mStatus.Caption = notice
    mEdit.Enabled = modActionGuideDraft.CanEditPublished(mContext, key, editNotice)
    mExport.Enabled = mEdit.Enabled
    mConfigure.Enabled = mEdit.Enabled
    If Not mConfigure.Enabled Then CloseExecution
    If Not mEdit.Enabled Then modGuideEditor.ClosePublishedReader Me
    mUse.Enabled = False
    If Not mOwner Is Nothing And mObservedId <> "" Then
        mUse.Enabled = mOwner.ObservedRunMatches(mObservedId, mObservedBinding)
        If Not mUse.Enabled Then mStatus.Caption = "The selected recording changed. Reopen Published guides from the intended recording."
    End If
    If editNotice <> "" Then mStatus.Caption = mStatus.Caption & vbCrLf & editNotice
    transferNoticeCurrent = mEdit.Enabled And editNotice = ""
    If Not mOwner Is Nothing And mObservedId <> "" Then transferNoticeCurrent = transferNoticeCurrent And mUse.Enabled
End Sub

Private Sub RefreshGuides()
    Dim rows As String, notice As String, selected As String
    On Error GoTo Failed
    If mLoading Then Exit Sub
    If Not ContextValid() Then Exit Sub
    mImport.Enabled = modGuideTransfer.CanImport(mContext, notice)
    If mGuides.ListIndex >= 0 Then selected = CStr(mGuides.Value)
    mLoadedRows = "": mLoadedNotice = "": mSnapshotReady = False
    mLoading = True: mGuides.Clear
    ClearSelection "Loading published guides."
    If Not modGuideLibraryRead.ListGuides(mContext, "", rows, notice) Then GoTo Done
    mLoadedRows = rows: mLoadedNotice = notice: mSnapshotReady = True
    If Not FilterLoadedGuides(selected) Then Exit Sub
Done:
    mLoading = False: mStatus.Caption = notice
    If mGuides.ListIndex >= 0 Then
        ValidateSelection
    Else
        modGuideEditor.ClosePublishedReader Me
        CloseExecution
        CloseRunner
    End If
    Exit Sub
Failed:
    mLoading = False
    mLoadedRows = "": mLoadedNotice = "": mSnapshotReady = False
    mGuides.Clear
    ClearSelection "Unavailable: the published-guide library could not be displayed."
End Sub

Private Function FilterLoadedGuides(ByVal selected As String) As Boolean
    Dim row As Variant, fields As Variant, key As Variant, query As String, index As Long
    On Error GoTo Failed
    If Not mSnapshotReady Or Not ContextValid() Then Exit Function
    query = CStr(mSearch.Value)
    mLoading = True: mGuides.Clear
    For Each row In Split(mLoadedRows, vbCrLf)
        If CStr(row) <> "" Then
            fields = Split(CStr(row), vbTab)
            If UBound(fields) <> 4 Then GoTo Failed
            key = Split(CStr(fields(0)), "|")
            If UBound(key) <> 2 Then GoTo Failed
            If query = "" Or InStr(1, CStr(fields(1)) & " " & CStr(fields(2)) & " " & _
                CStr(fields(4)) & " " & CStr(key(0)), query, vbTextCompare) > 0 Then
                mGuides.AddItem CStr(fields(0))
                For index = 1 To 4: mGuides.List(mGuides.ListCount - 1, index) = CStr(fields(index)): Next index
                If selected <> "" And CStr(fields(0)) = selected Then mGuides.ListIndex = mGuides.ListCount - 1
            End If
        End If
    Next row
    mLoading = False: FilterLoadedGuides = True
    Exit Function
Failed:
    mLoading = False: mGuides.Clear
    mLoadedRows = "": mLoadedNotice = "": mSnapshotReady = False
    ClearSelection "Unavailable: the published-guide library could not be displayed."
End Function

Private Sub ClearSelection(ByVal notice As String)
    mTransferStatus = ""
    mExport.Enabled = False
    If Not mLoading Then CloseRunner
    mRunHowTo.Enabled = False
    If Not mLoading Then CloseExecution
    mConfigure.Enabled = False
    mUse.Enabled = False: mEdit.Enabled = False
    If Not mLoading Then modGuideEditor.ClosePublishedReader Me
    mInstructions.Value = "": mObservations.Value = "": mSource.Caption = "": mStatus.Caption = notice
End Sub

Private Sub mExport_Click()
    TransferGuide True
End Sub

Private Sub mImport_Click()
    TransferGuide False
End Sub

Private Sub TransferGuide(ByVal exporting As Boolean)
    Dim key As String, notice As String, completed As Boolean, index As Long
    Dim activityId As String, controlId As String, outcome As String, tracking As String, finished As String
    On Error GoTo Failed
    If mLoading Or mTransferring Or Not ContextValid() Then Exit Sub
    If exporting Then
        If Not mExport.Enabled Then Exit Sub
        If mGuides.ListIndex < 0 Then Exit Sub
        key = CStr(mGuides.Value)
        controlId = "VIEWER_GUIDE_EXPORT"
    Else
        If Not mImport.Enabled Then Exit Sub
        controlId = "VIEWER_GUIDE_IMPORT"
    End If
    mTransferring = True
    activityId = modActivity.BeginAction(controlId, mContext, tracking)
    If exporting Then
        completed = modGuideTransferUi.Export(mContext, key, notice, outcome)
    Else
        completed = modGuideTransferUi.Import(mContext, key, notice, outcome)
    End If
    If activityId <> "" Then Call modActivity.FinishAction(activityId, outcome, finished)
    activityId = ""
    If finished <> "" Then tracking = finished
    If Not modOperationsFormLifetime.IsLoaded(Me) Then GoTo Done
    If Not ContextValid() Then GoTo Done
    If completed And Not exporting Then
        RefreshGuides
        For index = 0 To mGuides.ListCount - 1
            If CStr(mGuides.List(index, 0)) = key Then mGuides.ListIndex = index: Exit For
        Next index
    End If
    mStatus.Caption = notice
    If tracking <> "" Then mStatus.Caption = mStatus.Caption & vbCrLf & tracking
    mTransferStatus = mStatus.Caption
Done:
    mTransferring = False
    Exit Sub
Failed:
    On Error Resume Next
    If activityId <> "" Then Call modActivity.FinishAction(activityId, "FAILED", tracking)
    If modOperationsFormLifetime.IsLoaded(Me) Then mStatus.Caption = "Unavailable: the guide transfer could not be completed."
    mTransferring = False
End Sub

Public Sub ReleaseReader()
    CloseRunner
    CloseExecution
    modGuideEditor.ClosePublishedReader Me
    mObservedId = "": mObservedBinding = "": mObserved.Caption = ""
    Set mOwner = Nothing: mContext = ""
    mLoadedRows = "": mLoadedNotice = "": mSnapshotReady = False
    mLoading = True: mGuides.Clear: mSearch.Value = "": mLoading = False
    ClearSelection ""
End Sub

Public Sub CloseRunner()
    Dim closing As frmActionPathRun
    If mRunner Is Nothing Then Exit Sub
    If modOperationsFormLifetime.IsLoaded(mRunner) Then
        If Not mRunner.ReleaseRunner() Then Exit Sub
    End If
    Set closing = mRunner: Set mRunner = Nothing
    mRunnerContext = "": mRunnerGuide = ""
    If modOperationsFormLifetime.IsLoaded(closing) Then Unload closing
End Sub

Private Sub mRunHowTo_Click()
    Dim token As String, snapshot As String, guide As String, profile As String, target As String, notice As String
    ValidateSelection
    If Not mRunHowTo.Enabled Or mGuides.ListIndex < 0 Then Exit Sub
    If Not mRunner Is Nothing Then Exit Sub
    If Not modExecutionRun.OpenSetup(mContext, CStr(mGuides.Value), token, snapshot, guide, profile, target, notice) Then
        mStatus.Caption = notice: Exit Sub
    End If
    Set mRunner = New frmActionPathRun
    mRunnerContext = mContext: mRunnerGuide = CStr(mGuides.Value)
    If mRunner.BindSetup(mContext, CStr(mGuides.Value), token, snapshot, guide, profile, target, Me, notice) Then
        mRunner.Show vbModeless
    Else
        CloseRunner: mStatus.Caption = notice
    End If
End Sub

Public Sub CloseExecution()
    Dim closing As frmActionPathExecution
    Set closing = mExecution: Set mExecution = Nothing
    If modOperationsFormLifetime.IsLoaded(closing) Then
        closing.ReleaseDraft
        Unload closing
    End If
End Sub

Private Sub mConfigure_Click()
    Dim notice As String, token As String
    ValidateSelection
    If Not mConfigure.Enabled Or mGuides.ListIndex < 0 Then Exit Sub
    If Not mExecution Is Nothing Then Exit Sub
    If Not modExecutionProfile.OpenDraft(mContext, CStr(mGuides.Value), token, notice) Then
        mStatus.Caption = notice: Exit Sub
    End If
    Set mExecution = New frmActionPathExecution
    If mExecution.BindContext(mContext, CStr(mGuides.Value), token, Me, notice) Then
        mExecution.Show vbModeless
    Else
        CloseExecution: mStatus.Caption = notice
    End If
End Sub

Private Sub mEdit_Click()
    ValidateSelection
    If Not mEdit.Enabled Or mGuides.ListIndex < 0 Then Exit Sub
    modGuideEditor.OpenForPublishedGuide mContext, CStr(mGuides.Value), Me
End Sub

Private Sub mUse_Click()
    Dim key As String, notice As String, applied As Boolean
    If Not ContextValid() Then Exit Sub
    If mOwner Is Nothing Or mGuides.ListIndex < 0 Then Exit Sub
    key = CStr(mGuides.Value)
    applied = mOwner.UseGuideForRun(mObservedId, mObservedBinding, key, notice)
    If Not ContextValid() Then Exit Sub
    mStatus.Caption = notice
End Sub

Private Sub mSearch_Change()
    On Error GoTo Failed
    If mLoading Then Exit Sub
    If Not ContextValid() Then Exit Sub
    ClearSelection "Select a published guide version."
    mObservedId = "": mObservedBinding = "": mObserved.Caption = ""
    If Not FilterLoadedGuides("") Then Exit Sub
    mStatus.Caption = mLoadedNotice
    Exit Sub
Failed:
    mLoading = False: mGuides.Clear
    mLoadedRows = "": mLoadedNotice = "": mSnapshotReady = False
    ClearSelection "Unavailable: the published-guide library could not be displayed."
End Sub

Private Sub mRefresh_Click()
    RefreshGuides
End Sub

Private Sub mGuides_Change()
    ValidateSelection
End Sub

Private Sub mClose_Click()
    If Not mOwner Is Nothing Then mOwner.ClosePublishedGuides
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = 0 Then
        Cancel = True
        If mOwner Is Nothing Then Exit Sub
        If modGuideReaderClose.RequestFlush() Then
            mNativeClosePending = True
            Me.Hide
        Else
            mStatus.Caption = "Unable to close Published guides. Use Close or try again."
        End If
    End If
End Sub

Public Sub FinishNativeClose()
    If Not mNativeClosePending Then Exit Sub
    mNativeClosePending = False
    If Not mOwner Is Nothing Then mOwner.ClosePublishedGuidesIfCurrent Me
End Sub

Private Sub UserForm_Activate()
    Dim priorStatus As String, priorKey As String, transferNoticeCurrent As Boolean
    If Not ContextValid() Then Exit Sub
    priorStatus = mStatus.Caption
    If mGuides.ListIndex >= 0 Then priorKey = CStr(mGuides.Value)
    If Not mResizeReady Then
        modUserFormResizeWin.EnableResizableUserForm Me, True, True
        mResizeReady = True
    End If
    mLayout.ApplyAnchoredLayout
    ValidateSelection transferNoticeCurrent
    ' Retain owner feedback only after current selection and access revalidation.
    If transferNoticeCurrent And priorKey <> "" And priorStatus <> "" And priorStatus = mTransferStatus Then
        If CStr(mGuides.Value) = priorKey Then mStatus.Caption = priorStatus
    End If
End Sub

Private Sub UserForm_Layout()
    If Not mLayout Is Nothing Then mLayout.ApplyAnchoredLayout
End Sub
