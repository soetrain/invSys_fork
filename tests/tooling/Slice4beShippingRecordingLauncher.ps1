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
    if($ManualHowToOnly){
        . (Join-Path $PSScriptRoot 'Slice4beGuideTransfer.ps1')
        Install-GuideTransferPickerProbe
        . (Join-Path $PSScriptRoot 'Slice4beManualHowTo.ps1')
        Install-ManualRouteComparisonProbe $core
        $module=$project.VBComponents.Item('modTS_Shipments').CodeModule
        $module.InsertLines($module.CountOfDeclarationLines+1,'Public TestHowToRename As Boolean')
        $module.AddFromString("Public Sub RenameHowToFieldForTest()`r`n    TestHowToRename = True`r`nEnd Sub")
        $module.InsertLines($module.CountOfDeclarationLines+1,'Public TestRemoveShippingClose As Boolean')
        $module.AddFromString(@'
Public Sub SetMissingShippingButtonForTest(ByVal removeButton As Boolean)
    Dim candidate As Object
    TestHowToRename = False
    TestRemoveShippingClose = removeButton
    For Each candidate In VBA.UserForms
        If TypeOf candidate Is frmShipmentsTally Then Unload candidate: Exit For
    Next candidate
End Sub
Public Function IsShippingCloseAbsentForTest() As Boolean
    Dim candidate As Object, item As Object
    For Each candidate In VBA.UserForms
        If TypeOf candidate Is frmShipmentsTally Then
            If candidate.Visible Then
                For Each item In candidate.Controls
                    If item.Name = "btnClose" Then Exit Function
                Next item
                IsShippingCloseAbsentForTest = True
                Exit Function
            End If
        End If
    Next candidate
End Function
'@)
        $endActivate=$form.ProcBodyLine('UserForm_Activate',0)
        while($form.Lines($endActivate,1).Trim() -cne 'End Sub'){$endActivate++}
        $form.InsertLines($endActivate,'    If modTS_Shipments.TestRemoveShippingClose And Not mBtnClose Is Nothing Then Set mBtnClose = Nothing: Me.Controls.Remove "btnClose"')
        $module.InsertLines($module.CountOfDeclarationLines+1,'Public TestLocalExampleUsed As Boolean')
        $module.AddFromString("Public Function SawBoundExampleForTest() As Boolean`r`n    SawBoundExampleForTest = TestLocalExampleUsed`r`nEnd Function")
        $line=$form.ProcBodyLine('mBtnClose_Click',0)
        $form.InsertLines($line+1,'    If Me.Controls("txtRef").Value = "Destination training example" Then modTS_Shipments.TestLocalExampleUsed = True')
        $line=$form.ProcBodyLine('UserForm_Activate',0)
        $form.InsertLines($line+1,'    If modTS_Shipments.TestHowToRename Then Me.Controls("lblRef").Caption = "Changed shipment reference"')
    }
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
    if($ShippingRecordingReopenOnly){
        $form.InsertLines($form.ProcBodyLine('HasCurrentContext',0)+1,'    If modTS_Shipments.TestDisconnectForm Then Err.Raise -2147418105, , "Disconnected cached form"')
        $module.InsertLines($module.CountOfDeclarationLines+1,'Public TestDisconnectForm As Boolean, TestDisconnectCode As Boolean, TestDisconnectScan As Boolean')
        $scan=$module.ProcBodyLine('FindListObjectByNameShipping',0)
        $module.InsertLines($scan+1,'    If TestDisconnectScan And tableName = TABLE_SHIPMENTS Then Err.Raise -2147418105, , "Disconnected unrelated table collection"')
        $sheetModule=$module
        foreach($component in $project.VBComponents){
            if($component.Name -ceq 'modShippingSurfaceRead'){$sheetModule=$component.CodeModule;break}
        }
        $sheetProc=$sheetModule.ProcStartLine('WorkbookSheetExistsShipping',0)
        $sheetEnd=$sheetProc+$sheetModule.ProcCountLines('WorkbookSheetExistsShipping',0)-1
        $line=@($sheetProc..$sheetEnd|Where-Object {$sheetModule.Lines($_,1) -match 'StrComp\(ws.CodeName,'})
        if($line.Count -ne 1){throw 'Worksheet alias probe anchor unavailable'}
        $sheetModule.ReplaceLine($line[0],$sheetModule.Lines($line[0],1).Replace('StrComp(ws.CodeName,','StrComp(modTS_Shipments.TestSheetAlias(ws, nameOrCode),'))
        $module.AddFromString(@'
Public Function TestSheetAlias(ByVal ws As Worksheet, ByVal requested As String) As String
    If TestDisconnectCode And ws.Name = "ShipmentsTally" And requested = ws.Name Then Err.Raise -2147418105, , "Unavailable worksheet code name"
    TestSheetAlias = ws.CodeName
End Function
Public Sub TestShippingOptionalLookup(ByVal mode As String)
    TestDisconnectCode = (mode = "Alias")
    TestDisconnectForm = (mode = "Form")
    TestDisconnectScan = (mode = "Scan")
End Sub
'@)
    }
    $read=$module.ProcBodyLine('HasLauncherTables',0)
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
        if($ManualHowToOnly){
            $row=$caps.ListRows.Add()
            foreach($field in @{UserId='config-admin';Capability='SHIP_POST';WarehouseId=$Fixture.Warehouse;StationId='S1';Status='Active'}.GetEnumerator()){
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
        if($ManualHowToOnly){
            . (Join-Path $PSScriptRoot 'Slice4beManualHowTo.ps1')
            Test-ManualHowTo $name $Fixture $b
            return
        }
        if($ShippingRecordingReopenOnly){
            . (Join-Path $PSScriptRoot 'Slice4beGuideInputNative.ps1')
            $hostBook.Activate()
            $opened=[string](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0))
            $op=$excel.Workbooks.Item($name)
            if($opened -cne $op.FullName){throw "First recorded Shipping entry unavailable: $opened"}
            $window=Get-OwnedGuideInputWindow 'Shipping Shipments'
            if(![GuideInputNative]::PostMessage($window,0x0010,[IntPtr]::Zero,[IntPtr]::Zero)){throw 'Shipping native close was not delivered'}
            $until=[datetime]::UtcNow.AddSeconds(10)
            while([GuideInputNative]::IsWindow($window) -and [datetime]::UtcNow -lt $until){Start-Sleep -Milliseconds 100}
            if([GuideInputNative]::IsWindow($window)){throw 'Native Shipping close did not return'}
            $hostBook.Activate()
            $reopened=[string](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0))
            if($reopened -match '^([^|]+)\|(-?\d+)$'){Write-Host ("Native reentry stage and HRESULT: "+$reopened)}
            Check 'ShippingRecording.NativeCloseReopensCapturedWorkbook' ($reopened -ceq $op.FullName)
            Check 'ShippingRecording.NativeCloseKeepsRecording' ((RecordingControl 'Stop Recording') -ceq 'True|True')
            foreach($mode in 'Alias','Form','Scan'){
                [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingOptionalLookup' @($mode))
                $result=[string](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0))
                if($result -match '\|-?\d+$'){Write-Host ("Shipping optional "+$mode+" lookup: "+$result)}
                Check ("ShippingRecording.Optional"+$mode+"DisconnectKeepsBoundForm") ($result -ceq $op.FullName)
                [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingOptionalLookup' @(''))
            }
            $expectedPath=$op.FullName
            [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestCloseShippingLauncher')
            $op.Close($false)
            $hostBook.Activate()
            $cold=[string](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0))
            Check 'ShippingRecording.ColdExistingSurfaceOpensFromOtherWorkbook' ($cold -ceq $expectedPath)
            Check 'ShippingRecording.ColdExistingSurfaceKeepsRecording' ((RecordingControl 'Stop Recording') -ceq 'True|True')
            # A legacy operator surface can identify its staging sheet by VBA alias.
            $legacy=$excel.Workbooks.Add(-4167)
            try{
                $sheet=$legacy.Worksheets.Item(1)
                $sheet.Name='Legacy dispatch'
                $component=@($legacy.VBProject.VBComponents|Where-Object {$_.Type -eq 100 -and $_.Name -cne 'ThisWorkbook'})
                if($component.Count -ne 1){throw 'Legacy worksheet code name fixture unavailable'}
                $component[0].Name='ShipmentsTally'
                $sheet.Range('A1').Value2='Key'
                $sheet.Range('D1').Value2='Key'
                $one=$sheet.ListObjects.Add(1,$sheet.Range('A1:A2'),[Type]::Missing,1)
                $one.Name='ShipmentsTally'
                Check 'ShippingRecording.MissingRequiredTableRefused' (!(Run 'invSys.Operations.xlam' 'modTS_Shipments.HasLauncherTables' @($legacy)))
                $two=$sheet.ListObjects.Add(1,$sheet.Range('D1:D2'),[Type]::Missing,1)
                $two.Name='NotShipped'
                Check 'ShippingRecording.LegacySheetAliasResolvesBothTables' ([bool](Run 'invSys.Operations.xlam' 'modTS_Shipments.HasLauncherTables' @($legacy)))
            }finally{$legacy.Close($false)}
            return
        }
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
