function Install-ManualRouteComparisonProbe($core){
    $proofModule=@($core.VBComponents|Where-Object Name -ceq 'modRouteEvaluation')
    if($proofModule.Count -ne 1){return}
    $core.VBComponents.Item('modActionRecording').CodeModule.AddFromString(@'
Public Function CheckRouteDifferenceForTest(ByVal proofId As String, ByVal scenario As String) As String
    Dim target As WarehouseTarget, proof As Object, guide As Object, attempt As Object, header As Object, ref As Object
    Dim code As String, stepNumber As Long, difference As String, summary As String
    Set target = modNasConnection.GetCurrentTarget()
    Set proof = modEvaluationStore.Read(target, proofId)
    Set ref = proof("Guide")
    Set guide = modGuideStore.ReadChain(target, CStr(ref("ActionPathId")), CLng(ref("Version")))
    Set attempt = modExecutionRunStore.ReadVersion(target, CStr(proof("RunId")), CLng(proof("RunRevision")))
    Set header = modRecordingJournal.ReadEntry(target, CStr(proof("ActionPathId")), CLng(proof("JournalVersion")))
    ' Each call reads fresh immutable records. Only the in-memory test copy is varied.
    Select Case scenario
        Case "Location", "ControlType", "ControlName", "ControlId", "Interaction"
            guide("Route")(2)(scenario) = "Earlier form version"
        Case "TabOrder": guide("Route")(2)(scenario) = CLng(guide("Route")(2)(scenario)) + 1
        Case "Missing": header("Route").Remove header("Route").Count
        Case "Extra": header("Route").Add header("Route")(1)
        Case "StepThrough": attempt("Mode") = "StepThrough"
        Case Else: Exit Function
    End Select
    summary = modAutomaticGuideProof.Compare(guide, attempt, header, code, stepNumber, difference)
    CheckRouteDifferenceForTest = code & "|" & stepNumber & "|" & difference
End Function
'@)
}

# Use actual packaged Shipping, floating recorder and review controls.
function Test-ManualHowTo([string]$workbookName,$Fixture,$Other){
    . (Join-Path $PSScriptRoot 'Slice4beGuideTestActions.ps1')
    $opened=Run 'invSys.Operations.xlam' 'modTS_Shipments.TestShippingRibbonEntry' @(0)
    if($opened -cne $excel.Workbooks.Item($workbookName).FullName){throw 'Shipping form fixture did not open'}
    $noteForm='frmRecordingNote'
    $note='Check the carrier before continuing'
    [void](BoundControl 'txtActionNote' Focus '' $noteForm)
    $entry=BoundControl 'txtActionNote' Write $note $noteForm
    if((BoundControl 'btnOpenActionNote' Click '' 'frmInventoryViewer') -cne 'DELIVERED'){throw 'Viewer note control unavailable'}
    Check 'ManualHowTo.ReopeningRetainsUnattachedText' ((BoundControl 'txtActionNote' Text '' $noteForm) -ceq $note)
    [void](BoundControl 'txtActionNote' Write $note $noteForm)
    $attached=BoundControl 'btnAttachNote' Click '' $noteForm
    Check 'ManualHowTo.NoteAvailableOutsideViewer' ($entry -ceq 'DELIVERED' -and $attached -ceq 'DELIVERED')
    $form='frmShipmentsTally'
    if($VisibleExcelForTest){
        . (Join-Path $PSScriptRoot 'Slice4beGuideInputNative.ps1')
        Click-GuideControlNative $form 'Shipping Shipments' 'txtRef'
        if((BoundControl '' Active '' $form) -cne 'txtRef'){throw 'Native Shipping reference click did not focus its target'}
    }
    if((BoundControl 'txtRef' Focus '' $form) -cne 'FOCUSED'){throw 'Reference input unavailable'}
    if((BoundControl 'txtRef' Type 'private-reference-fixture' $form) -cne 'DELIVERED'){throw 'Reference edit unavailable'}
    if($VisibleExcelForTest){
        $tabTarget=Move-GuideFocusByTabNative $form 'Shipping Shipments' '{TAB}'
        $enterTarget=Move-GuideFocusByTabNative $form 'Shipping Shipments' '{ENTER}'
        if($tabTarget -notmatch '^[A-Za-z][A-Za-z0-9_]{1,64}$' -or $enterTarget -notmatch '^[A-Za-z][A-Za-z0-9_]{1,64}$'){throw 'Native navigation returned an invalid control name'}
        Write-Output "Shipping field reached by Tab=$tabTarget and Enter=$enterTarget"
        Click-GuideControlNative $form 'Shipping Shipments' 'txtQty'
        [void](Move-GuideFocusByTabNative $form 'Shipping Shipments' '{ENTER}')
    }
    if((BoundControl 'txtCarrier' Focus '' $form) -cne 'FOCUSED'){throw 'Carrier selector unavailable'}
    $choices=[int](BoundControl 'txtCarrier' Rows '' $form)
    if($choices -gt 0){[void](BoundControl 'txtCarrier' SelectDirect '0' $form)}
    else{[void](BoundControl 'txtCarrier' Write 'fixture-carrier' $form)}
    if((BoundControl 'txtQty' Focus '' $form) -cne 'FOCUSED'){throw 'Quantity input unavailable'}
    [void](BoundControl 'btnClose' Click '' 'frmShipmentsTally')
    [void](RecordingControl 'Stop Recording' ReviewClick)
    [void](BoundControl 'txtRecordingTitle' Write 'Dispatch guide' 'frmRecordingReview')
    [void](BoundControl 'btnReviewSave' Click '' 'frmRecordingReview')
    $closed=@(Get-ChildItem -LiteralPath $journalRoot -File -Filter '*.json'|ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName|ConvertFrom-Json}|Where-Object { $_.RecordType -ceq 'Close' -and $_.Name -ceq 'Dispatch guide' })
    if($closed.Count -ne 1){throw 'Manual recording did not save'}
    $start=@($closed[0].Observations | Where-Object {$_.ControlId -ceq 'SHIPPING_OPEN' -and $_.OutcomeCode -ceq 'REQUESTED'})
    if($start.Count -ne 1){throw 'Shipping open source observation missing'}
    $notes=@()
    if($closed[0].PSObject.Properties['ActionNotes']){$notes=@($closed[0].ActionNotes)}
    Check 'ManualHowTo.NoteBoundToExactAction' ($notes.Count -eq 1 -and $notes[0].ActivityId -ceq $start[0].ActivityId -and $notes[0].Instruction -ceq $note)
    $route=@()
    if($closed[0].PSObject.Properties['Route']){$route=@($closed[0].Route)}
    $refs=@($route|Where-Object { $_.ControlName -ceq 'txtRef' })
    $carriers=@($route|Where-Object { $_.ControlName -ceq 'txtCarrier' })
    Check 'ManualHowTo.FieldEditCapturedOnce' ($refs.Count -eq 1 -and $refs[0].Interaction -ceq 'EDITED')
    if($choices -eq 0){throw 'Carrier selection fixture has no local choice'}
    Check 'ManualHowTo.DropdownCommitCapturedOnce' ($carriers.Count -eq 1 -and $carriers[0].ControlType -ceq 'ComboBox' -and $carriers[0].Interaction -ceq 'SELECTED')
    if($VisibleExcelForTest){
        Check 'ManualHowTo.TabArrival' (@($route|Where-Object ControlName -ceq $tabTarget).Count -ge 1)
        Check 'ManualHowTo.EnterArrival' (@($route|Where-Object ControlName -ceq $enterTarget).Count -ge 1)
        Check 'ManualHowTo.MouseVisitCommittedOnEnter' (@($route|Where-Object { $_.ControlName -ceq 'txtQty' -and $_.Interaction -ceq 'VISITED' }).Count -ge 1)
    }
    Check 'ManualHowTo.EnteredReferenceExcluded' (!(($closed[0]|ConvertTo-Json -Depth 15).Contains('private-reference-fixture')))
    Check 'ManualHowTo.NoteCreatesNoWorkflowAction' (@($closed[0].Observations | Where-Object { $_.ControlId -like '*NOTE*' }).Count -eq 0 -and @($closed[0].Observations | Where-Object { $_.OutcomeCode -ceq 'REQUESTED' }).Count -eq $closed[0].ActionCount)
    CloseRecordingViewer
    SelectTarget $Fixture 'config-admin'
    OpenRecordingViewer
    if((BoundLibrary Open) -cne 'DELIVERED'){throw 'Recording library unavailable'}
    if((BoundLibrary Select $closed[0].ActionPathId) -cne 'SELECTED'){throw 'Saved recording not selectable'}
    Check 'ManualHowTo.ExplainsReadOnlyComparison' ((BoundControl 'btnViewActionPath' Tip '' 'frmActionPaths') -match 'compare' -and (BoundControl 'btnEvaluatePath' Tip '' 'frmActionPaths') -match 'saved recording')
    if((BoundControl 'btnCreateGuide' Click '' 'frmActionPaths') -cne 'DELIVERED'){throw 'Guide editor unavailable'}
    Check 'ManualHowTo.ExplainsOptionalConclusion' ((BoundControl 'lblGuideExpectationSummary' Label '' 'frmActionPathGuide') -match 'optional')
    [void](BoundControl 'txtGuideSubject' Write 'Dispatch' 'frmActionPathGuide')
    [void](BoundControl 'txtGuideName' Write 'Dispatcher training' 'frmActionPathGuide')
    [void](BoundControl 'btnSaveGuide' Click '' 'frmActionPathGuide')
    $guides=@(Get-ChildItem -LiteralPath (Join-Path $journalRoot 'Guides') -Filter '*.json' -File -EA SilentlyContinue | ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName|ConvertFrom-Json} | Where-Object Name -ceq 'Dispatcher training')
    Check 'ManualHowTo.PublishedWithoutAuthoredConclusion' ($guides.Count -eq 1 -and $guides[0].ExpectedConclusion.TerminalKind -ceq 'None')
    if($guides.Count -eq 1){
        Check 'ManualHowTo.PublishedNoteInInstructions' (@($guides[0].Steps|Where-Object Instruction -ceq $note).Count -eq 1)
        Check 'ManualHowTo.PublishedReferenceRoute' ($null -ne $guides[0].PSObject.Properties['Route'] -and $guides[0].Route.Count -eq $closed[0].ActionCount)
        [void](BoundControl 'btnCancelGuide' Click '' 'frmActionPathGuide')
        BoundOpen
        BoundSelect $guides[0]
        [void](BoundControl 'btnConfigureExecution' Click)
        $profile='frmActionPathExecution'
        $configured=(BoundControl '' Count '' $profile) -ceq '1'
        Check 'ManualHowTo.CanBindWithoutAuthoredConclusion' $configured
        if($configured){
            $refStep=@($guides[0].Steps|Where-Object ControlId -ceq 'SHIPPING_FIELD_REF')[0]
            $ids=@((BoundControl 'lstExecutionSteps' Values '' $profile) -split "`n" | Where-Object {$_ -ne ''})
            $index=[Array]::IndexOf($ids,$refStep.StepId)
            if($index -lt 0){throw 'Reference step missing from local profile'}
            [void](BoundControl 'lstExecutionSteps' Select ([string]$index) $profile)
            [void](BoundControl 'cboExecutionInput' Write 'ExampleText' $profile)
            [void](BoundControl 'cboExecutionBinding' Write 'Literal' $profile)
            [void](BoundControl 'txtExecutionValue' Write 'Destination training example' $profile)
            [void](BoundControl 'btnApplyExecutionInput' Click '' $profile)
            [void](BoundControl 'btnSaveExecutionProfile' Click '' $profile)
            [void](BoundControl 'btnCloseExecution' Click '' $profile)
        }
        $profiles=@(Get-ChildItem -LiteralPath (Join-Path $journalRoot 'ExecutionProfiles') -Filter '*.json' -File -EA SilentlyContinue | ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName|ConvertFrom-Json})
        $editBindings=@($profiles.Steps | Where-Object ControlId -ceq 'SHIPPING_FIELD_REF' | ForEach-Object Inputs)
        $choiceBindings=@($profiles.Steps | Where-Object ControlId -ceq 'SHIPPING_FIELD_CARRIER' | ForEach-Object Inputs)
        Check 'ManualHowTo.LocalTypedEditBinding' ($editBindings.Count -eq 1 -and $editBindings[0].Type -ceq 'RequiredText' -and $editBindings[0].Binding.Value -ceq 'Destination training example')
        Check 'ManualHowTo.LocalCarrierChoiceBinding' ($choiceBindings.Count -eq 1 -and $choiceBindings[0].Binding.Value -ceq 'FIRST_AVAILABLE')
        [void](BoundControl 'btnRunHowTo' Click)
        $runner='frmActionPathRun'
        $started=(BoundControl 'btnStartRun' Click '' $runner) -ceq 'DELIVERED'
        [void](BoundControl 'btnVerifyRun' Click '' $runner)
        $report=BoundControl 'txtRunVerification' Text '' $runner
        Check 'ManualHowTo.AutomaticRunVerifiesRecordedEndpoint' ($started -and $report -match '^Passed' -and $report -match 'endpoint')
        if($started){
            Check 'ManualHowTo.ReplayUsedBoundLocalExample' ((Run 'invSys.Operations.xlam' 'modTS_Shipments.SawBoundExampleForTest') -eq $true)
            [void](BoundControl 'btnVerifyRun' Click '' $runner)
            $proofs=@(Get-ChildItem -LiteralPath (Join-Path $journalRoot 'Evaluations') -File -Filter '*.json' -EA SilentlyContinue | ForEach-Object { Get-Content -Raw -LiteralPath $_.FullName | ConvertFrom-Json })
            Check 'ManualHowTo.SavedRepeatableProof' ($proofs.Count -eq 2 -and $proofs[0].EvaluationId -cne $proofs[1].EvaluationId -and $proofs[0].RunSha256 -ceq $proofs[1].RunSha256 -and $proofs[0].ResultState -ceq 'Passed' -and $proofs[0].Guide.ContentSha256 -ceq $guides[0].ContentSha256 -and $proofs[0].JournalSha256 -match '^[0-9a-fA-F]{64}$' -and $proofs[0].RunSha256 -match '^[0-9a-fA-F]{64}$')

            if($proofs.Count -eq 2){
                foreach($field in 'Location','ControlType','ControlName','ControlId','Interaction','TabOrder'){
                    $result=Run 'invSys.Core.xlam' 'modActionRecording.CheckRouteDifferenceForTest' @($proofs[0].EvaluationId,$field)
                    Check "ManualHowTo.Detects$field" ($result -ceq "CONTROL_CHANGED|2|$field")
                }
                foreach($scenario in 'Missing','Extra','StepThrough'){
                    $expected=@{Missing='STEP_MISSING';Extra='EXTRA_STEP';StepThrough='INCOMPLETE'}[$scenario]
                    $result=Run 'invSys.Core.xlam' 'modActionRecording.CheckRouteDifferenceForTest' @($proofs[0].EvaluationId,$scenario)
                    Check "ManualHowTo.Refuses$scenario" ($result.StartsWith($expected+'|'))
                }
            }
            [void](BoundControl 'btnCloseRun' Click '' $runner)
            [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.RenameHowToFieldForTest')
            [void](BoundControl 'btnRunHowTo' Click)
            [void](BoundControl 'btnStartRun' Click '' $runner)
            [void](BoundControl 'btnVerifyRun' Click '' $runner)
            $drift=BoundControl 'txtRunVerification' Text '' $runner
            Check 'ManualHowTo.RenamedFieldFailsWithFirstDifference' ($drift -match '^Failed at step' -and $drift.Contains('Ref') -and $drift.Contains('Changed shipment reference'))
            $failedProof=@(Get-ChildItem -LiteralPath (Join-Path $journalRoot 'Evaluations') -Filter '*.json' -File -EA SilentlyContinue | ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName | ConvertFrom-Json} | Where-Object ResultState -ceq 'Failed')
            Check 'ManualHowTo.DriftResultRetainsFailingStep' ($failedProof.Count -eq 1 -and $failedProof[0].ResultCode -ceq 'CONTROL_CHANGED' -and $failedProof[0].Difference -ceq 'Caption' -and $failedProof[0].StepNumber -gt 1)
            [void](BoundControl 'btnCloseRun' Click '' $runner)
            $finalStep=$guides[0].Route.Count
            $endpoint=$guides[0].Route[$finalStep-1]
            if($endpoint.ControlName -cne 'btnClose'){throw 'Published guide must end on the real Shipping Close button'}
            $stepPattern="^Failed at step $finalStep\b"
            try{
                [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.SetMissingShippingButtonForTest' @($true))
                [void](BoundControl 'btnRunHowTo' Click)
                [void](BoundControl 'btnStartRun' Click '' $runner)
                Check 'ManualHowTo.RequiredButtonActuallyRemoved' ((Run 'invSys.Operations.xlam' 'modTS_Shipments.IsShippingCloseAbsentForTest') -eq $true)
                $status=BoundControl 'lblRunStatus' Label '' $runner
                [void](BoundControl 'btnVerifyRun' Click '' $runner)
                $verified=BoundControl 'txtRunVerification' Text '' $runner
                if($status -match $stepPattern){Write-Host ("Missing-button runner message: " + $status)}
                foreach($view in @{Run=$status;Verify=$verified}.GetEnumerator()){
                    Check "ManualHowTo.MissingButtonExplainedAt$($view.Key)" ($view.Value -match $stepPattern -and $view.Value.Contains($endpoint.Caption) -and $view.Value -match 'Shipping' -and $view.Value -match '(missing|could not find|no longer available)')
                }
                $missing=@(Get-ChildItem -LiteralPath (Join-Path $journalRoot 'Evaluations') -Filter '*.json' -File | ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName | ConvertFrom-Json} | Where-Object {$_.ResultCode -ceq 'CONTROL_MISSING'})
                Check 'ManualHowTo.MissingButtonSavedAtExactStep' ($missing.Count -eq 1 -and $missing[0].ResultState -ceq 'Failed' -and $missing[0].StepNumber -eq $finalStep -and $missing[0].Guide.ContentSha256 -ceq $guides[0].ContentSha256)
            }finally{
                [void](BoundControl 'btnCloseRun' Click '' $runner)
                [void](Run 'invSys.Operations.xlam' 'modTS_Shipments.SetMissingShippingButtonForTest' @($false))
            }
            [void](BoundControl 'btnRunHowTo' Click)
            [void](BoundControl 'btnStartRun' Click '' $runner)
            [void](BoundControl 'btnVerifyRun' Click '' $runner)
            Check 'ManualHowTo.SameGuidePassesAfterButtonRestored' ((BoundControl 'txtRunVerification' Text '' $runner) -match '^Passed.*endpoint')
        }
        if($null -ne $Other){
            if(-not $guideTransferDialogProbeInstalled){throw 'Disposable file picker unavailable before export'}
            . (Join-Path $PSScriptRoot 'Slice4beGuideTransferWire.ps1')
            [void](BoundControl 'btnCloseRun' Click '' $runner)
            BoundSelect $guides[0]
            $path=Join-Path $runRoot 'shipping-route-transfer.json'
            TransferSetFile $path
            [void](BoundControl 'btnExportGuide' Click)
            $exported=(Test-Path -LiteralPath $path -PathType Leaf)
            Check 'ManualHowTo.ExportConfirmsSelectedPath' ($exported -and (BoundControl 'lblPublishedGuideStatus' Label).Contains($path))
            if($exported){
                TransferOpen $Other
                TransferSetFile $path
                [void](BoundControl 'btnImportGuide' Click)
                $destination=Join-Path $Other.Root ('Training/ActionPaths/'+$Other.Warehouse)
                $imports=@(Get-ChildItem -LiteralPath (Join-Path $destination 'Guides') -Filter '*.json' -File -EA SilentlyContinue | ForEach-Object {Get-Content -Raw -LiteralPath $_.FullName | ConvertFrom-Json})
                Check 'ManualHowTo.ImportRetainsRouteAndNote' ($imports.Count -eq 1 -and $imports[0].ActionPathId -cne $guides[0].ActionPathId -and (TransferJson $imports[0].Route) -ceq (TransferJson $guides[0].Route) -and (TransferJson $imports[0].Steps) -ceq (TransferJson $guides[0].Steps))
                Check 'ManualHowTo.ImportNeedsFreshLocalProof' (!(Test-Path -LiteralPath (Join-Path $destination 'Runs')) -and !(Test-Path -LiteralPath (Join-Path $destination 'Evaluations')))
            }
        }
    }
}
