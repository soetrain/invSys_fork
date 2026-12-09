Attribute VB_Name = "modShippingFieldCodes"
Option Explicit
Option Private Module

Public Function Ids() As Variant
    Ids = Array("SHIPPING_FIELD_REF", "SHIPPING_FIELD_CARRIER", "SHIPPING_FIELD_QTY")
End Function

Public Function Definition(ByVal id As String) As Object
    Dim caption As String, item As Object
    Select Case id
        Case "SHIPPING_FIELD_REF": caption = "Ref"
        Case "SHIPPING_FIELD_CARRIER": caption = "Carrier"
        Case "SHIPPING_FIELD_QTY": caption = "Qty"
        Case Else: Exit Function
    End Select
    Set item = CreateObject("Scripting.Dictionary")
    item.Add "ControlId", id: item.Add "OwnerId", "SHIPPING_FIELDS"
    item.Add "Class", "Navigation": item.Add "Role", "Shipping"
    item.Add "Surface", "Operations > Shipping": item.Add "Caption", caption
    item.Add "Capability", "SHIP_POST": item.Add "CodePrefix", id & "_"
    Set Definition = item
End Function

Public Function Outcome(ByVal id As String, ByVal code As String) As Object
    Dim text As String, result As Object
    Select Case code
        Case "REQUESTED": text = "Field visited."
        Case "VISITED": text = "Left the field."
        Case "EDITED": text = "Edited the field."
        Case "SELECTED": text = "Chose a field option."
        Case Else: Exit Function
    End Select
    Set result = CreateObject("Scripting.Dictionary")
    result.Add "EventCode", id & "_" & code: result.Add "OutcomeCode", code
    result.Add "Severity", "Info": result.Add "DataEffect", "Unchanged"
    result.Add "UserMessage", text: result.Add "NextStep", ""
    Set Outcome = result
End Function
