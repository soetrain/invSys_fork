Attribute VB_Name = "modActionNotes"
Option Explicit
Option Private Module

Public Function Rows(ByVal notes As Object) As Collection
    Dim key As Variant, row As Object, result As New Collection
    For Each key In notes.Keys
        Set row = CreateObject("Scripting.Dictionary")
        row.Add "ActivityId", CStr(key): row.Add "Instruction", notes(key)
        result.Add row
    Next key
    Set Rows = result
End Function

Public Function Valid(ByVal notes As Collection, ByVal records As Collection) As Boolean
    Dim eligible As Object, record As Object, row As Object, key As String
    Set eligible = CreateObject("Scripting.Dictionary")
    For Each record In records
        If record("OutcomeCode") = "REQUESTED" Then eligible(record("ActivityId")) = True
    Next record
    For Each row In notes
        If Not modEvaluationModel.HasFields(row, "ActivityId|Instruction") Then Exit Function
        If VarType(row("ActivityId")) <> vbString Or VarType(row("Instruction")) <> vbString Then Exit Function
        key = row("ActivityId")
        If Not eligible.Exists(key) Or Len(Trim$(row("Instruction"))) = 0 Then Exit Function
        If Not modRecordingModel.ValidDescription("Note", CStr(row("Instruction"))) Then Exit Function
        eligible.Remove key
    Next row
    Valid = True
End Function

Public Function Instruction(ByVal header As Object, ByVal activityId As String) As String
    Dim row As Object
    If Not header.Exists("ActionNotes") Then Exit Function
    For Each row In header("ActionNotes")
        If row("ActivityId") = activityId Then Instruction = row("Instruction"): Exit Function
    Next row
End Function
