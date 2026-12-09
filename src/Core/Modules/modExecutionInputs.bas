Attribute VB_Name = "modExecutionInputs"
Option Explicit
Option Private Module

' Registered execution inputs. Dispatch stays with the workflow owner.
Public Function Supported(ByVal controlId As String) As Boolean
    Select Case controlId
        Case "SHIPPING_OPEN", "SHIPPING_CLOSE", "SHIPPING_FIELD_REF", "SHIPPING_FIELD_QTY", "SHIPPING_FIELD_CARRIER", _
             "SHIPPING_FIELD_BOX", "SHIPPING_FIELD_VERSION", "SHIPPING_FIELD_UOM", "SHIPPING_FIELD_LOCATION", "SHIPPING_FIELD_SYSTEM_KEY", "SHIPPING_FIELD_SEARCH"
            Supported = True
        Case "RECEIVING_OPEN", "RECEIVING_REFRESH", "RECEIVING_CLEAR", "RECEIVING_SELECT_ITEM", "RECEIVING_ADD_SELECTED", "RECEIVING_CONFIRM_WRITES", "ADMIN_DEMO_SEED", "PRODUCTION_RUN_COMPLETE"
            Supported = True
    End Select
End Function

Public Function RecordedInteraction(ByVal guide As Object, ByVal step As Object) As String
    Dim point As Object
    If Left$(CStr(step("ControlId")), 15) <> "SHIPPING_FIELD_" Or Not guide.Exists("Route") Then Exit Function
    For Each point In guide("Route")
        If point("ActivityId") = step("SourceActivityId") And point("ControlId") = step("ControlId") Then
            RecordedInteraction = CStr(point("Interaction")): Exit Function
        End If
    Next point
End Function

Private Function Names(ByVal controlId As String, ByVal interaction As String) As String
    Select Case controlId
        Case "SHIPPING_FIELD_QTY"
            If interaction = "EDITED" Then Names = "Quantity"
        Case "SHIPPING_FIELD_REF", "SHIPPING_FIELD_SEARCH", "SHIPPING_FIELD_CARRIER"
            If interaction = "EDITED" Then Names = "ExampleText"
            If interaction = "SELECTED" And controlId = "SHIPPING_FIELD_CARRIER" Then Names = "LocalCarrier"
        Case "RECEIVING_SELECT_ITEM": Names = "SourceEntity"
        Case "ADMIN_DEMO_SEED": Names = "DataSet"
        Case "RECEIVING_ADD_SELECTED": Names = "Reference|Quantity|Location|LotNumber|Condition"
    End Select
End Function

Public Function InputType(ByVal name As String) As String
    Select Case name
        Case "SourceEntity": InputType = "InventoryEntity"
        Case "DataSet": InputType = "BuiltInDemoDataSet"
        Case "Quantity": InputType = "PositiveDecimalText"
        Case "Reference", "Location", "ExampleText": InputType = "RequiredText"
        Case "LocalCarrier": InputType = "LocalCarrierChoice"
        Case "LotNumber": InputType = "OptionalText"
        Case "Condition": InputType = "ReceivingCondition"
    End Select
End Function

Public Function Create(ByVal controlId As String, ByVal interaction As String) As Collection
    Dim result As New Collection, name As Variant, item As Object, binding As Object
    If Names(controlId, interaction) <> "" Then
        For Each name In Split(Names(controlId, interaction), "|")
            Set item = CreateObject("Scripting.Dictionary"): Set binding = CreateObject("Scripting.Dictionary")
            item.Add "Name", CStr(name): item.Add "Type", InputType(CStr(name))
            If name = "SourceEntity" Then
                binding.Add "Kind", "Prompt": binding.Add "PromptId", "RECEIVING_SOURCE_ENTITY"
            ElseIf name = "ExampleText" Then
                binding.Add "Kind", "Literal": binding.Add "Value", "Training example"
            ElseIf name = "Quantity" And controlId = "SHIPPING_FIELD_QTY" Then
                binding.Add "Kind", "Literal": binding.Add "Value", "1"
            ElseIf name = "LocalCarrier" Then
                binding.Add "Kind", "Literal": binding.Add "Value", "FIRST_AVAILABLE"
            ElseIf name = "DataSet" Then
                binding.Add "Kind", "Literal": binding.Add "Value", "R1_WORKFLOW_KIT"
            Else
                binding.Add "Kind", "Literal": binding.Add "Value", ""
            End If
            item.Add "Binding", binding: result.Add item
        Next name
    End If
    Set Create = result
End Function

Public Function ValidBinding(ByVal name As String, ByVal binding As Object) As Boolean
    Dim value As String, i As Long, code As Long, parts As Variant
    On Error GoTo Invalid
    If name = "SourceEntity" Then
        If Not modEvaluationModel.HasFields(binding, "Kind|PromptId") Then Exit Function
        If VarType(binding("Kind")) <> vbString Or VarType(binding("PromptId")) <> vbString Then Exit Function
        ValidBinding = (binding("Kind") = "Prompt" And binding("PromptId") = "RECEIVING_SOURCE_ENTITY")
        Exit Function
    End If
    If Not modEvaluationModel.HasFields(binding, "Kind|Value") Then Exit Function
    If VarType(binding("Kind")) <> vbString Or VarType(binding("Value")) <> vbString Then Exit Function
    If binding("Kind") <> "Literal" Then Exit Function
    value = CStr(binding("Value"))
    If Len(value) > 128 Then Exit Function
    For i = 1 To Len(value)
        code = AscW(Mid$(value, i, 1)) And &HFFFF&
        If code < 32 Or code = 127 Then Exit Function
    Next i
    Select Case name
        Case "Reference", "Location", "ExampleText": ValidBinding = (Trim$(value) <> "")
        Case "LocalCarrier": ValidBinding = (value = "FIRST_AVAILABLE")
        Case "DataSet": ValidBinding = (StrComp(value, "R1_WORKFLOW_KIT", vbBinaryCompare) = 0)
        Case "LotNumber": ValidBinding = True
        Case "Condition"
            Select Case value
                Case "GOOD", "BAD", "DAMAGED", "EXPIRED", "REJECTED": ValidBinding = True
            End Select
        Case "Quantity"
            If Len(value) = 0 Or Len(value) > 32 Or value Like "*[!0-9.]*" Then Exit Function
            parts = Split(value, ".")
            If UBound(parts) > 1 Or parts(0) = "" Then Exit Function
            If UBound(parts) = 1 Then
                If parts(1) = "" Then Exit Function
            End If
            ValidBinding = (Val(value) > 0 And Val(value) <= 1000000000000#)
    End Select
Invalid:
End Function

Public Function Validate(ByVal controlId As String, ByVal inputs As Collection, ByVal interaction As String) As Boolean
    Dim namesList As Variant, item As Object, index As Long, expectedCount As Long
    On Error GoTo Invalid
    If Not Supported(controlId) Then Exit Function
    If Left$(controlId, 15) = "SHIPPING_FIELD_" And interaction = "" Then Exit Function
    If Names(controlId, interaction) <> "" Then
        namesList = Split(Names(controlId, interaction), "|"): expectedCount = UBound(namesList) + 1
    End If
    If inputs.Count <> expectedCount Then Exit Function
    For Each item In inputs
        If Not modEvaluationModel.HasFields(item, "Name|Type|Binding") Then Exit Function
        If VarType(item("Name")) <> vbString Or VarType(item("Type")) <> vbString Then Exit Function
        If item("Name") <> CStr(namesList(index)) Or item("Type") <> InputType(CStr(item("Name"))) Then Exit Function
        If Not ValidBinding(CStr(item("Name")), item("Binding")) Then Exit Function
        index = index + 1
    Next item
    Validate = True
Invalid:
End Function
