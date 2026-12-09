Attribute VB_Name = "modShippingExecution"
Option Explicit
Option Private Module

Public Function Dispatch(ByVal context As String, ByVal controlId As String, ByVal inputs As String, _
                         ByRef captured As Workbook, ByRef notice As String, ByRef controlMissing As Boolean) As Boolean
    Dim instance As Object, form As frmShipmentsTally, book As Workbook, field As Object
    Dim button As MSForms.Control
    On Error GoTo Failed
    controlMissing = False
    notice = "Shipping step could not be completed in the captured Training workbook."
    If context = "" Or context <> modActivity.CaptureContext() Then Exit Function
    If controlId = "SHIPPING_OPEN" Then modTS_Shipments.BtnOpenShipmentsForm
    For Each instance In VBA.UserForms
        If TypeOf instance Is frmShipmentsTally Then
            If instance.Visible Then
                If Not form Is Nothing Then Exit Function
                Set form = instance
            End If
        End If
    Next instance
    If form Is Nothing Or context <> modActivity.CaptureContext() Then Exit Function
    Set book = form.BoundShippingWorkbook
    If book Is Nothing Then Exit Function
    If controlId = "SHIPPING_OPEN" And captured Is Nothing Then Set captured = book
    If Not book Is captured Then Exit Function
    Select Case controlId
        Case "SHIPPING_OPEN"
        Case "SHIPPING_CLOSE"
            For Each button In form.Controls
                If button.Name = "btnClose" Then
                    If Not TypeOf button Is MSForms.CommandButton Then Exit Function
                    form.Controls("btnClose").Value = True
                    notice = "": Dispatch = True: Exit Function
                End If
            Next button
            ' Only a successful search of the bound form establishes absence.
            controlMissing = True: Exit Function
        Case "SHIPPING_FIELD_REF": Set field = form.Controls("txtRef")
        Case "SHIPPING_FIELD_CARRIER": Set field = form.Controls("txtCarrier")
        Case "SHIPPING_FIELD_QTY": Set field = form.Controls("txtQty")
        Case "SHIPPING_FIELD_BOX": Set field = form.Controls("txtBox")
        Case "SHIPPING_FIELD_VERSION": Set field = form.Controls("txtVersion")
        Case "SHIPPING_FIELD_UOM": Set field = form.Controls("txtUom")
        Case "SHIPPING_FIELD_LOCATION": Set field = form.Controls("txtLocation")
        Case "SHIPPING_FIELD_SYSTEM_KEY": Set field = form.Controls("txtSystemKey")
        Case "SHIPPING_FIELD_SEARCH": Set field = form.Controls("txtPicker")
        Case Else: Exit Function
    End Select
    If Not field Is Nothing Then
        Dim parts As Variant, interaction As String
        parts = Split(inputs, vbTab): interaction = CStr(parts(0))
        If Not field.Enabled Or Not field.Visible Then Exit Function
        If field.Locked And interaction <> "VISITED" Then Exit Function
        field.SetFocus
        If Not form.ActiveControl Is field Then Exit Function
        Select Case interaction
            Case "VISITED"
                If UBound(parts) <> 0 Then Exit Function
                If Not modShippingFieldBindings.ObserveFocus(form, field, context) Then Exit Function
            Case "SELECTED"
                If UBound(parts) <> 1 Or TypeName(field) <> "ComboBox" Then Exit Function
                If parts(1) <> "FIRST_AVAILABLE" Then Exit Function
                If field.ListCount = 0 Then Exit Function
                field.ListIndex = -1: field.ListIndex = 0
            Case "EDITED"
                If UBound(parts) <> 1 Then Exit Function
                If CStr(field.Value) = CStr(parts(1)) Then field.Value = ""
                field.Value = CStr(parts(1))
            Case Else: Exit Function
        End Select
        modActionRecording.LeaveField context
    End If
    notice = "": Dispatch = True
Failed:
End Function
