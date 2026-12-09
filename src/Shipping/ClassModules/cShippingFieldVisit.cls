VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "cShippingFieldVisit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private WithEvents mText As MSForms.TextBox
Private WithEvents mCombo As MSForms.ComboBox
Private mControl As MSForms.Control
Private mLabel As MSForms.Label
Private mId As String
Private mContext As String

Public Sub Bind(ByVal control As MSForms.Control, ByVal label As MSForms.Label, ByVal id As String, ByVal context As String)
    Set mControl = control: Set mLabel = label: mId = id: mContext = context
    Select Case TypeName(control)
        Case "TextBox": Set mText = control
        Case "ComboBox": Set mCombo = control
    End Select
End Sub

Private Sub Observe(ByVal interaction As String)
    Dim form As frmShipmentsTally
    If Not modActionRecording.ManualActive(mContext) Then Exit Sub
    On Error GoTo Unavailable
    Set form = mControl.Parent
    If Not form.CanObserveField(mControl) Then Exit Sub
    modActionRecording.VisitField mContext, mId, mControl.Name, TypeName(mControl), mLabel.Caption, _
        form.Caption & " / " & CStr(mControl.Tag), mControl.TabIndex, interaction
Unavailable:
End Sub

Private Sub mText_Enter()
    Observe "VISITED"
End Sub

Private Sub mText_Change()
    Observe "EDITED"
End Sub

Private Sub mText_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Observe "VISITED"
End Sub

Private Sub mText_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Observe "VISITED"
End Sub

Private Sub mCombo_Enter()
    Observe "VISITED"
End Sub

Private Sub mCombo_Change()
    If mCombo.ListIndex >= 0 Then Observe "SELECTED" Else Observe "EDITED"
End Sub

Private Sub mCombo_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Observe "VISITED"
End Sub

Private Sub mCombo_KeyUp(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Observe "VISITED"
End Sub
