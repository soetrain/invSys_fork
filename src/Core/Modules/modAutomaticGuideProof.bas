Attribute VB_Name = "modAutomaticGuideProof"
Option Explicit
Option Private Module

Public Function Eligible(ByVal guide As Object, ByRef notice As String) As Boolean
    Dim index As Long, step As Object, point As Object
    notice = "No complete recorded route is available for this guide."
    If Not guide.Exists("Route") Then Exit Function
    notice = "Automatic verification requires a complete reference recording. Check the tracking policy and record the route again."
    If Not guide.Exists("RouteComplete") Then Exit Function
    If Not guide("RouteComplete") Then Exit Function
    If guide("SourceRun")("Lifecycle") <> "Stopped" Or guide("SourceRun")("RestrictedObservationCount") <> 0 Then Exit Function
    If guide("Route").Count = 0 Or guide("Route").Count <> guide("Steps").Count Then Exit Function
    For Each step In guide("Steps")
        index = index + 1: Set point = guide("Route")(index)
        notice = "Guide step " & index & " (" & step("Caption") & ") differs from the recorded route."
        If step("SourceActivityId") <> point("ActivityId") Or step("ControlId") <> point("ControlId") Then Exit Function
        notice = "Step " & index & " (" & step("Caption") & ") requires an operator. Automatic verification is unavailable."
        If step("ControlId") = modOperatorStepEvidence.CONTROL_ID Then Exit Function
        notice = "Step " & index & " (" & step("Caption") & ") has no qualified automatic adapter."
        If Not modExecutionInputs.Supported(CStr(step("ControlId"))) Then Exit Function
        If point("ControlType") = "Command" Then
            notice = "Step " & index & " (" & step("Caption") & ") has no verified control location."
            Exit Function
        End If
    Next step
    notice = "": Eligible = True
End Function

Public Function MissingControlMessage(ByVal stepNumber As Long, ByVal point As Object) As String
    Dim kind As String
    kind = CStr(point("ControlType"))
    If kind = "CommandButton" Then kind = "button"
    MissingControlMessage = "Failed at step " & stepNumber & ". The " & point("Caption") & " " & kind & _
        " is missing from " & point("Location") & "."
End Function

Public Function Compare(ByVal guide As Object, ByVal run As Object, ByVal header As Object, ByRef code As String, _
                        ByRef stepNumber As Long, ByRef difference As String) As String
    Dim index As Long, field As Variant, expected As Object, actual As Object, row As Object
    code = "INCOMPLETE": stepNumber = 0: difference = ""
    Compare = "Incomplete: verification requires a fresh automatic Training run."
    If run("Mode") <> "RunAll" Or Not header.Exists("Route") Then Exit Function
    If Not header.Exists("RouteComplete") Then Exit Function
    If Not header("RouteComplete") Then
        Compare = "Incomplete: the capture policy omitted an interaction from the automatic run.": Exit Function
    End If
    If header("SequenceId") = guide("SourceRun")("SequenceId") Or header("SequenceId") <> run("Recording")("SequenceId") Then Exit Function
    If run("Guide")("ContentSha256") <> guide("ContentSha256") Then Exit Function
    For Each expected In guide("Route")
        index = index + 1
        If index > header("Route").Count Or index > run("Steps").Count Then
            If index = run("Steps").Count And run("State") = "Failed" And run("ReasonCode") = "CONTROL_MISSING" Then
                Set row = run("Steps")(index)
                If row("ReasonCode") = "CONTROL_MISSING" And row("State") = "Failed" And _
                   row("StepId") = guide("Steps")(index)("StepId") And row("ControlId") = expected("ControlId") Then
                    code = "CONTROL_MISSING": stepNumber = index
                    Compare = MissingControlMessage(index, expected): Exit Function
                End If
            End If
            code = "STEP_MISSING": stepNumber = index
            Compare = "Failed at step " & index & ". Expected " & expected("Caption") & ". The automatic run stopped before completing this step."
            Exit Function
        End If
        Set actual = header("Route")(index): Set row = run("Steps")(index)
        If row("State") <> "Completed" Or row("ActivityId") <> actual("ActivityId") Or row("StepId") <> guide("Steps")(index)("StepId") Then
            code = "STEP_UNFINISHED": stepNumber = index
            Compare = "Failed at step " & index & ". The automatic run did not complete " & expected("Caption") & "."
            Exit Function
        End If
        For Each field In Array("ControlId", "ControlType", "ControlName", "Caption", "Location", "TabOrder", "Interaction")
            If StrComp(CStr(expected(field)), CStr(actual(field)), vbBinaryCompare) <> 0 Then
                code = "CONTROL_CHANGED": stepNumber = index: difference = CStr(field)
                Compare = "Failed at step " & index & " (" & expected("Caption") & "). " & field & _
                    " changed from [" & expected(field) & "] to [" & actual(field) & "]."
                Exit Function
            End If
        Next field
    Next expected
    If header("Route").Count <> index Then
        code = "EXTRA_STEP": stepNumber = index + 1
        Compare = "Failed at step " & (index + 1) & ". An additional control followed the recorded endpoint."
    ElseIf run("State") = "Completed" And header("RecordType") = "Close" And header("Lifecycle") = "Stopped" Then
        code = "ENDPOINT_REACHED": stepNumber = index
        Compare = "Passed. The automatic Training run reached the recorded endpoint (" & _
            guide("Route")(index)("Caption") & ") in " & index & " step(s)."
    End If
End Function
