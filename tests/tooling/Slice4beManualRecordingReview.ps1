# Reproduce the policy boundary of a station upgraded from catalog 48.
function Test-ManualRecordingOldPolicy($Fixture) {
    CloseRecordingViewer
    $config=$excel.Workbooks.Open($Fixture.Config,0,$false)
    try{
        $versions=Table $config 'tblEventTrackingPolicies'
        $controls=Table $config 'tblEventTrackingControls'
        $row=$versions.ListRows.Item($versions.ListRows.Count)
        $version=$row.Range.Cells.Item(1,$versions.ListColumns.Item('PolicyVersion').Index).Value2
        $row.Range.Cells.Item(1,$versions.ListColumns.Item('CatalogVersion').Index).Value2='48'
        for($i=$controls.ListRows.Count;$i -gt 0;$i--){
            $item=$controls.ListRows.Item($i)
            $policy=$item.Range.Cells.Item(1,$controls.ListColumns.Item('PolicyVersion').Index).Value2
            $control=$item.Range.Cells.Item(1,$controls.ListColumns.Item('ControlId').Index).Value2
            if($policy -eq $version -and ($control -in 'ADMIN_INVENTORY_DELETE','SHIPPING_OPEN','SHIPPING_CLOSE' -or $control -like 'SHIPPING_FIELD_*')){$item.Delete()}
        }
        $config.Save()
    }finally{$config.Close($false)}
    SelectTarget $Fixture 'config-reader'
    OpenRecordingViewer
    [void](RecordingControl 'Start Recording' Click)
    [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0))
    $notice=[string]$excel.StatusBar
    Check 'ManualRecording.OlderPolicyKeepsCaptureAndExplainsShipping' ((RecordingControl 'Stop Recording') -ceq 'True|True' -and $notice -match 'updated policy')
    [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestCloseShippingLauncher')
    [void](RecordingControl 'Stop Recording' ReviewClick)
    . (Join-Path $PSScriptRoot 'Slice4beGuideTestActions.ps1')
    [void](BoundControl 'txtRecordingTitle' Write 'Prior policy' 'frmRecordingReview')
    [void](BoundControl 'btnReviewSave' Click '' 'frmRecordingReview')
    $closes=@(Get-ChildItem -LiteralPath $journalRoot -Filter '*.json' -File|ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName |ConvertFrom-Json}|Where-Object Name -ceq 'Prior policy')
    Check 'ManualRecording.OlderPolicyDidNotGrantCapture' ($closes.Count -eq 1 -and $closes[0].ActionCount -eq 0)
    Check 'ManualRecording.ExcludedNavigationPreventsCompleteRoute' ($closes.Count -eq 1 -and $null -ne $closes[0].PSObject.Properties['RouteComplete'] -and $closes[0].RouteComplete -eq $false)
}

# Native review, role actions and saved-list controls against a disposable warehouse.
function Test-ManualRecordingReview($Fixture,$InitialRecords) {
    . (Join-Path $PSScriptRoot 'Slice4beGuideTestActions.ps1')
    function Review($name,$action,$value=''){BoundControl $name $action $value 'frmRecordingReview'}
    function Journal {Get-ChildItem -LiteralPath $journalRoot -Filter '*.json' -File | ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName | ConvertFrom-Json}}
    function SetTitle($title,$purpose){
        [void](Review 'txtRecordingTitle' Write $title)
        [void](Review 'txtRecordingPurpose' Write $purpose)
    }
    $start=@($InitialRecords|Where-Object RecordType -eq 'Start')[0]
    $id=$start.ActionPathId
    [void](Review 'btnReviewSave' Click)
    Check 'ManualRecording.BlankTitleRejected' ((Review 'lblReviewNotice' Label) -match 'Enter a title' -and @((Journal)|Where-Object RecordType -eq 'Close').Count -eq 0)
    SetTitle 'Shipping walkthrough' 'Find the dispatch window'
    [void](Review 'btnReviewResume' Click)
    Check 'ManualRecording.SameDraftResumed' ((RecordingControl 'Stop Recording') -ceq 'True|True')
    [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0))
    [void](BoundControl 'btnClose' Click '' 'frmShipmentsTally')
    [void](RecordingControl 'Stop Recording' ReviewClick)
    Check 'ManualRecording.ResumeRetainedFields' ((Review 'txtRecordingTitle' Text) -ceq 'Shipping walkthrough' -and (Review 'txtRecordingPurpose' Text) -ceq 'Find the dispatch window')
    $version=@((Journal)|Where-Object ActionPathId -eq $id).Count+1
    # A directory occupying this unique file path makes the actual atomic rename fail.
    $block=Join-Path $journalRoot "$id.$version.json"
    $null=New-Item -ItemType Directory -Path $block -ErrorAction Stop
    try{
        [void](Review 'btnReviewSave' Click)
        Check 'ManualRecording.SaveFailureRetainsDraft' ((Review 'lblReviewNotice' Label) -match 'retained' -and (Review 'txtRecordingTitle' Text) -ceq 'Shipping walkthrough' -and (Review 'txtRecordingPurpose' Text) -ceq 'Find the dispatch window')
    }finally{[IO.Directory]::Delete($block,$false)}
    [void](Run 'invSys.Core.xlam' 'modActionRecording.TestLoseNextCloseAck')
    [void](Review 'btnReviewSave' Click)
    $committed=Get-FileHash -LiteralPath $block
    Check 'ManualRecording.LostAckRetainsExactDraft' ((Review 'lblReviewNotice' Label) -match 'retained' -and (Review 'txtRecordingTitle' Text) -ceq 'Shipping walkthrough')
    [void](Review 'btnReviewSave' Click)
    Check 'ManualRecording.LostAckRetryPreservesBytes' ((Get-FileHash -LiteralPath $block).Hash -ceq $committed.Hash)
    $entries=@((Journal)|Where-Object ActionPathId -eq $id)
    $close=@($entries|Where-Object RecordType -eq 'Close')
    Check 'ManualRecording.SingleDurableRetry' ($close.Count -eq 1 -and $close[0].Lifecycle -ceq 'Stopped' -and $close[0].Name -ceq 'Shipping walkthrough' -and $close[0].Instructions -ceq 'Find the dispatch window')
    $actions=@($close[0].Observations|Where-Object OutcomeCode -ceq 'REQUESTED')
    Check 'ManualRecording.NoDuplicateOrRecorderActions' ($actions.Count -eq 7 -and @($actions.ActivityId|Sort-Object -Unique).Count -eq 7 -and @($actions|Where-Object ControlId -notin 'SHIPPING_OPEN','SHIPPING_CLOSE').Count -eq 0 -and @($entries.SequenceId|Sort-Object -Unique).Count -eq 1)
    [void](RecordingControl 'Start Recording' Click)
    [void](RecordingControl 'Stop Recording' ReviewClick)
    [void](Review 'btnReviewDiscard' Click)
    [void](Review 'btnReviewResume' Click)
    Check 'ManualRecording.DiscardCanBeAbandoned' (@((Journal)|Where-Object Lifecycle -eq 'Cancelled').Count -eq 0)
    [void](Review 'btnReviewDiscard' Click)
    [void](Review 'btnReviewDiscard' Click)
    $cancel=@((Journal)|Where-Object Lifecycle -eq 'Cancelled')
    Check 'ManualRecording.ConfirmedCancellation' ($cancel.Count -eq 1)
    foreach($role in 'Receiving','Production','Admin'){
        if($role -eq 'Admin'){
            CloseRecordingViewer
            SelectTarget $Fixture
            OpenRecordingViewer
        }
        [void](RecordingControl 'Start Recording' Click)
        switch($role){
            'Receiving' {[void](Run 'invSys.Operations.xlam' 'modTS_Received.ShowReceivingForm' @($true))}
            'Production' {
                [void](Run 'invSys.Operations.xlam' 'mProduction.BtnOpenProductionForm')
                [void](BoundControl 'btnProductionClose' Click '' 'frmProduction')
            }
            'Admin' {[void](SaveRecordedSetting '27')}
        }
        [void](RecordingControl 'Stop Recording' ReviewClick)
        SetTitle "$role walkthrough" "Find the $role task"
        [void](Review 'btnReviewSave' Click)
        $saved=@((Journal)|Where-Object {$_.Name -ceq "$role walkthrough" -and $_.Lifecycle -ceq 'Stopped'})
        Check "ManualRecording.$role.DurableActions" ($saved.Count -eq 1 -and @($saved[0].Observations|Where-Object SourceRole -eq $role).Count -ge 2)
    }
    # Build independent legacy zero-action fixtures from this warehouse's own
    # empty Start/Close pair. Neither a business workbook nor an actual run is changed.
    $legacyIds=@()
    foreach($schema in 1,2){
        $legacyId=[guid]::NewGuid().ToString()
        $sequence=[guid]::NewGuid().ToString()
        $previousId='';$previousHash=''
        foreach($entry in @((Journal)|Where-Object ActionPathId -eq $cancel[0].ActionPathId|Sort-Object Version)){
            $entry.PSObject.Properties.Remove('ContentSha256')
            if($schema -eq 1){$entry.PSObject.Properties.Remove('ExpectedConclusion')}
            $entry.SchemaVersion=$schema;$entry.ActionPathId=$legacyId;$entry.SequenceId=$sequence
            $entry.RecordId=[guid]::NewGuid().ToString();$entry.PreviousRecordId=$previousId;$entry.PreviousSha256=$previousHash
            if($entry.RecordType -ceq 'Close'){$entry.Lifecycle='Stopped'}
            $body=ConvertTo-Json -InputObject $entry -Depth 12 -Compress
            $sha=[Security.Cryptography.SHA256]::Create()
            try{$hash=[BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($body))).Replace('-','').ToLowerInvariant()}finally{$sha.Dispose()}
            $json=$body.Substring(0,$body.Length-1)+',"ContentSha256":"'+$hash+'"}'
            [IO.File]::WriteAllText((Join-Path $journalRoot "$legacyId.$($entry.Version).json"),$json,[Text.Encoding]::ASCII)
            $previousId=$entry.RecordId;$previousHash=$hash
        }
        $legacyIds+=$legacyId
    }
    foreach($pass in 'Refresh','Reopen'){
        [void](BoundLibrary Open)
        [void](BoundControl 'btnPathRefresh' Click '' 'frmActionPaths')
        [void](BoundLibrary Search '')
        $titles=(BoundControl 'lstActionPaths' 'Values' '' 'frmActionPaths') -split "`n"
        $admin=@((Journal)|Where-Object Name -ceq 'Admin walkthrough')[0]
        Check "ManualRecording.LatestFirst.$pass" ($titles[0].Trim() -ceq $admin.ActionPathId)
        foreach($schema in 1,2){
            $legacyId=$legacyIds[$schema-1]
            [void](BoundLibrary Search $legacyId)
            Check "ManualRecording.LegacyV$schema.$pass" ((BoundLibrary Select $legacyId) -ceq 'SELECTED' -and (BoundLibrary Evidence) -match 'Recorded sequence')
        }
        foreach($role in 'Receiving','Production','Admin','Shipping'){
            $purpose=if($role -eq 'Shipping'){'dispatch window'}else{"Find the $role task"}
            [void](BoundLibrary Search $purpose)
            Check "ManualRecording.$role.$pass" ((BoundLibrary Select "$role walkthrough") -ceq 'SELECTED' -and (BoundLibrary Evidence) -like "*$purpose*")
        }
        if($cancel.Count){[void](BoundLibrary Search $cancel[0].ActionPathId);Check "ManualRecording.CancelHidden.$pass" ((BoundLibrary Select $cancel[0].ActionPathId) -ceq 'NOT FOUND')}
        [void](BoundLibrary Close)
    }
    CloseRecordingViewer
    SelectTarget $Fixture 'config-reader'
    OpenRecordingViewer
    [void](RecordingControl 'Start Recording' Click)
    [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestFreezeDuringNextLaunch')
    [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0))
    $paused=((Review 'btnReviewSave' State) -ceq 'True|True' -and (RecordingStatus) -match 'Review recording')
    Check 'ManualRecording.StopDuringOwnerReturnOpensReview' $paused
    if(!$paused){[void](RecordingControl 'Stop Recording' ReviewClick)}
    SetTitle 'Return through review' ''
    [void](Review 'btnReviewSave' Click)
    $saved=@((Journal)|Where-Object Name -ceq 'Return through review')
    Check 'ManualRecording.InFlightOwnerOutcomeRetained' ($saved.Count -eq 1 -and $saved[0].ActionCount -eq 1 -and @($saved[0].Observations | Where-Object OutcomeCode -eq 'OPENED').Count -eq 1)
    [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.TestCloseShippingLauncher')
}
