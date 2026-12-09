Attribute VB_Name = "modShippingFieldBindings"
Option Explicit
Option Private Module

Public Function ObserveFocus(ByVal form As frmShipmentsTally, ByVal field As MSForms.Control, ByVal context As String) As Boolean
    Dim spec As Variant
    If Not form.CanObserveField(field) Then Exit Function
    For Each spec In Fields()
        If field.Name = CStr(spec(0)) Then
            modActionRecording.VisitField context, CStr(spec(2)), field.Name, TypeName(field), _
                form.Controls(spec(1)).Caption, form.Caption & " / " & CStr(field.Tag), field.TabIndex, "VISITED"
            ObserveFocus = True: Exit Function
        End If
    Next spec
End Function

Private Function Fields() As Variant
    Fields = Array(Array("txtRef", "lblRef", "SHIPPING_FIELD_REF"), Array("txtQty", "lblQty", "SHIPPING_FIELD_QTY"), _
                   Array("txtCarrier", "lblCarrier", "SHIPPING_FIELD_CARRIER"), Array("txtBox", "lblBox", "SHIPPING_FIELD_BOX"), _
                   Array("txtVersion", "lblVersion", "SHIPPING_FIELD_VERSION"), Array("txtUom", "lblUom", "SHIPPING_FIELD_UOM"), _
                   Array("txtLocation", "lblLocation", "SHIPPING_FIELD_LOCATION"), Array("txtSystemKey", "lblSystemKey", "SHIPPING_FIELD_SYSTEM_KEY"), _
                   Array("txtPicker", "lblPicker", "SHIPPING_FIELD_SEARCH"))
End Function

Public Function Bind(ByVal form As frmShipmentsTally, ByVal context As String) As Collection
    Dim bindings As New Collection, field As Variant, binding As cShippingFieldVisit
    For Each field In Fields()
        Set binding = New cShippingFieldVisit
        binding.Bind form.Controls(field(0)), form.Controls(field(1)), CStr(field(2)), context
        bindings.Add binding
    Next field
    Set Bind = bindings
End Function
