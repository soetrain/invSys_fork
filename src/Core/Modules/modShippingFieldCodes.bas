Attribute VB_Name = "modShippingFieldCodes"
Option Explicit
Option Private Module

Public Function Ids(ByVal version As Long) As Variant
    If version = 51 Then
        Ids = Array("SHIPPING_FIELD_REF", "SHIPPING_FIELD_CARRIER", "SHIPPING_FIELD_QTY")
    Else
        Ids = Array("SHIPPING_FIELD_BOX", "SHIPPING_FIELD_VERSION", "SHIPPING_FIELD_UOM", _
                    "SHIPPING_FIELD_LOCATION", "SHIPPING_FIELD_SYSTEM_KEY", "SHIPPING_FIELD_SEARCH")
    End If
End Function

Public Function Definition(ByVal id As String, Optional ByVal version As Long = 52) As Object
    Dim caption As String, item As Object
    Select Case id
        Case "SHIPPING_FIELD_REF": caption = "Ref"
        Case "SHIPPING_FIELD_CARRIER": caption = "Carrier"
        Case "SHIPPING_FIELD_QTY": caption = "Qty"
        Case Else
            If version < 52 Then Exit Function
            Select Case id
                Case "SHIPPING_FIELD_BOX": caption = "Box"
                Case "SHIPPING_FIELD_VERSION": caption = "Alternative"
                Case "SHIPPING_FIELD_UOM": caption = "UOM"
                Case "SHIPPING_FIELD_LOCATION": caption = "Location"
                Case "SHIPPING_FIELD_SYSTEM_KEY": caption = "System Key"
                Case "SHIPPING_FIELD_SEARCH": caption = "Search Boxes"
                Case Else: Exit Function
            End Select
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
