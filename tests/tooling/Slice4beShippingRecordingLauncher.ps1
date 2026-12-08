# Exercise the generated Operations ribbon while the Events viewer owns a recording.
function Install-ShippingRecordingLauncherProbe {
    . (Join-Path $PSScriptRoot 'Slice4beGuideDraft.ps1')
    Install-GuideDraftProbe
    . (Join-Path $PSScriptRoot 'Slice4beRecordingReader.ps1')
    Test-Slice4beRecordingReader $null $null $true
    $core=$packages['invSys.Core.xlam'].VBProject
    $journal=$core.VBComponents.Item('modRecordingJournal').CodeModule
    $anchor=@(1..$journal.CountOfLines | Where-Object {$journal.Lines($_,1).Trim() -ceq 'Name pending As path'})
    if($anchor.Count -ne 1){throw 'Cannot locate atomic journal publication in disposable Core'}
    $journal.InsertLines($anchor[0]+1,'    If TestLoseCloseAck And model("RecordType") = "Close" Then TestLoseCloseAck = False: Exit Function')
    $journal.InsertLines($journal.CountOfDeclarationLines+1,'Public TestLoseCloseAck As Boolean')
    $core.VBComponents.Item('modActionRecording').CodeModule.AddFromString("Public Sub TestLoseNextCloseAck()`r`n    modRecordingJournal.TestLoseCloseAck = True`r`nEnd Sub")
    $project=$packages['invSys.Operations.xlam'].VBProject
    $control=$project.VBComponents.Add(2)
    $control.Name='TestShippingRibbonControl'
    $control.CodeModule.AddFromString(@'
Option Explicit
Implements Office.IRibbonControl
Private Property Get IRibbonControl_Id() As String
    IRibbonControl_Id = "btnOperationsShippingForm"
End Property
Private Property Get IRibbonControl_Tag() As String
End Property
Private Property Get IRibbonControl_Context() As Object
    Set IRibbonControl_Context = Application.ActiveWindow
End Property
'@)
    $form=$project.VBComponents.Item('frmShipmentsTally').CodeModule
    $form.AddFromString(@'
Public Function TestLauncherWorkbook() As String
    If Me.Visible Then TestLauncherWorkbook = mOperatorWorkbook.FullName
End Function
'@)
    $module=$project.VBComponents.Item('modTS_Shipments').CodeModule
    $line=$module.ProcStartLine('BtnOpenShipmentsForm',0)
    $last=$line+$module.ProcCountLines('BtnOpenShipmentsForm',0)-1
    $notice='If Trim$(messageText) <> "" Then MsgBox messageText, vbExclamation, "invSys Shipments"'
    $matches=@($line..$last|Where-Object {$module.Lines($_,1).Trim() -ceq $notice})
    if($matches.Count -ne 1){throw 'Shipping launcher presentation anchor unavailable'}
    $module.ReplaceLine($matches[0],'    If Len(messageText) Then TestShippingNotice = launcherStage & "|" & CStr(errorNumber)')
    $module.InsertLines($module.CountOfDeclarationLines+1,"Private TestShippingNotice As String, TestSurfaceFailures As Long, TestDelivered As Long, TestLoseSession As Boolean, TestDecoy As Workbook")
    $module.InsertLines($module.CountOfDeclarationLines+1,'Private TestFreezeAtLaunch As Boolean')
    $stage=@(1..$module.CountOfLines|Where-Object {$module.Lines($_,1).Trim() -ceq 'launcherStage = "resolve or provision Shipping workbook"'})
    if($stage.Count -ne 1){throw 'Shipping navigation stage unavailable'}
    $module.InsertLines($stage[0]+1,'    If TestFreezeAtLaunch Then TestFreezeAtLaunch = False: modInventoryViewer.RecordingControlForTest "Stop Recording", "Click"')
    $module.AddFromString("Public Sub TestFreezeDuringNextLaunch()`r`n    TestFreezeAtLaunch = True`r`nEnd Sub")
    $read=$module.ProcBodyLine('ShipmentsWorksheetForWorkbook',0)
    $module.InsertLines($read+1,'    TestDisconnectSurfaceRead')
    $module.AddFromString(@'
Private Sub TestDisconnectSurfaceRead()
    If TestSurfaceFailures = 0 Then Exit Sub
    TestSurfaceFailures = TestSurfaceFailures - 1
    TestDelivered = TestDelivered + 1
    TestDecoy.Activate
    If TestLoseSession Then modAuth.SignOut
    Err.Raise -2147418105, , "Disconnected read fixture"
End Sub
Public Function TestShippingReadFaultCount() As Long
    TestShippingReadFaultCount = TestDelivered
End Function
Public Function TestShippingRibbonEntry(ByVal failedReads As Long, Optional ByVal loseSession As Boolean = False) As String
    Dim control As Office.IRibbonControl
    Set control = New TestShippingRibbonControl
    Set TestDecoy = Application.ActiveWorkbook
    TestShippingNotice = ""
    TestSurfaceFailures = failedReads
    TestDelivered = 0: TestLoseSession = loseSession
    modRibbonGenerated.RibbonOnActionOperations control
    Set TestDecoy = Nothing
    If TestShippingNotice <> "" Then TestShippingRibbonEntry = TestShippingNotice: Exit Function
    If Not mShipmentsLauncherForm Is Nothing Then TestShippingRibbonEntry = mShipmentsLauncherForm.TestLauncherWorkbook()
End Function
Public Sub TestCloseShippingLauncher()
    If Not mShipmentsLauncherForm Is Nothing Then Unload mShipmentsLauncherForm
    Set mShipmentsLauncherForm = Nothing
End Sub
'@)
}

function Test-ShippingRecordingLauncher($Fixture) {
    . (Join-Path $PSScriptRoot 'Slice4beRecordingFixture.ps1')
    $auth=$excel.Workbooks.Open((Join-Path $Fixture.Root ($Fixture.Warehouse+'.invSys.Auth.xlsb')),0,$false)
    try {
        $caps=Table $auth 'tblCapabilities'
        foreach($capability in 'SHIP_POST','PROD_POST','RECEIVE_POST'){
            $row=$caps.ListRows.Add()
            foreach($field in @{UserId='config-reader';Capability=$capability;WarehouseId=$Fixture.Warehouse;StationId='S1';Status='Active'}.GetEnumerator()){
                $row.Range.Cells.Item(1,$caps.ListColumns.Item($field.Key).Index).Value2=$field.Value
            }
        }
        $auth.Save()
    } finally {$auth.Close($false)}
    SelectTarget $Fixture
    SetRecordingPolicy $true
    SelectTarget $Fixture 'config-reader'
    $hostBook=$excel.Workbooks.Add()
    try {
        OpenRecordingViewer
        if((RecordingControl 'Start Recording' 'Click') -cne 'DELIVERED' -or (RecordingControl 'Stop Recording') -cne 'True|True'){throw 'Active recording prerequisite unavailable'}
        $name=$Fixture.Warehouse+'.Shipping.Operator.xlsm'
        foreach($case in @('Ordinary','Transient','Persistent')){
            $failures=@{Ordinary=0;Transient=1;Persistent=2}[$case]
            $hostBook.Activate()
            $result=[string](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @($failures))
            $op=@($excel.Workbooks|Where-Object Name -ceq $name)
            if($case -eq 'Persistent'){
                Check 'ShippingRecording.PersistentDisconnectReported' ($result -ceq 'resolve Shipping surface|-2147418105')
            }else{
                Check ("ShippingRecording.$case.OpenedCapturedWorkbook") ($op.Count -eq 1 -and $result -ceq $op[0].FullName)
            }
            if($case -ne 'Persistent'){
                [void](Run 'invSys.Operations.xlam' 'modInventoryViewer.GuideDraftControlForTest' @('frmShipmentsTally','btnClose','Click',''))
            }
            Check ("ShippingRecording.$case.ExactReadFailures") ([int](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingReadFaultCount') -eq $failures)
            if($result -match '^([^|]+)\|(-?\d+)$'){Write-Output ($case+' launcher stage and error: '+$result)}
            Check ("ShippingRecording.$case.RecordingStillActive") ((RecordingControl 'Stop Recording') -ceq 'True|True')
            [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestCloseShippingLauncher')
        }
        Check 'ShippingRecording.StopDeliveredAfterOpen' ((RecordingControl 'Stop Recording' 'ReviewClick') -ceq 'DELIVERED')
        $hostBook.Activate()
        $records=@(Get-ChildItem -LiteralPath $journalRoot -Filter '*.json' -File | ForEach-Object { Get-Content -Raw -LiteralPath $_.FullName | ConvertFrom-Json })
        Check 'ManualRecording.ShippingOpenObserved' (@($records | Where-Object { $_.RecordType -eq 'Observation' -and $_.Observations[0].ControlId -eq 'SHIPPING_OPEN' -and $_.Observations[0].OutcomeCode -eq 'OPENED' }).Count -eq 2)
        Check 'ManualRecording.StopHoldsDraftBeforeClose' (@($records | Where-Object RecordType -eq 'Close').Count -eq 0)
        . (Join-Path $PSScriptRoot 'Slice4beManualRecordingReview.ps1')
        Test-ManualRecordingReview $Fixture $records
        $result=[string](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(2,$true))
        Check 'ShippingRecording.ChangedSessionCannotRetryOrShow' ($result -ceq 'resolve Shipping surface|-2147418105' -and [int](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingReadFaultCount') -eq 1)
        Test-ManualRecordingOldPolicy $Fixture
    } finally {
        [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestCloseShippingLauncher')
        CloseRecordingViewer
        $hostBook.Close($false)
    }
}
