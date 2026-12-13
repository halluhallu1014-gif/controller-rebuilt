Attribute VB_Name = "ChangeEngine"
' Compare two records (header -> cell value).
' Returns a 2D array: header, old value, new value.
' Returns Empty when there are no changes.
Public Function FindChanges( _
    ByVal oldRecord As Object, _
    ByVal newRecord As Object, _
    Optional ByVal fields As Variant) As Variant

    Dim field As Variant
    Dim names As Variant
    Dim Changed As Collection
    Dim result() As Variant
    Dim entry As Variant
    Dim i As Long

    If oldRecord Is Nothing Or newRecord Is Nothing Then
        Err.Raise 5, "FindChanges", "Record is Nothing."
    End If

    If IsMissing(fields) Then
        If oldRecord.count <> newRecord.count Then
            Err.Raise 5, "FindChanges", "Record fields differ."
        End If
        names = oldRecord.keys
    Else
        names = fields
    End If

    Set Changed = New Collection

    For Each field In names
        If Not oldRecord.Exists(field) Or Not newRecord.Exists(field) Then
            Err.Raise 5, "FindChanges", "Unknown field: " & CStr(field)
        End If

        If Not ChangeValuesEqual(oldRecord(field), newRecord(field)) Then
            Changed.Add Array(CStr(field), oldRecord(field), newRecord(field))
        End If
    Next field

    If Changed.count = 0 Then Exit Function

    ReDim result(1 To Changed.count, 1 To 3)

    For Each entry In Changed
        i = i + 1
        result(i, 1) = entry(0)
        result(i, 2) = entry(1)
        result(i, 3) = entry(2)
    Next entry

    FindChanges = result

End Function

Private Function ChangeValuesEqual( _
    ByVal oldValue As Variant, _
    ByVal newValue As Variant) As Boolean

    If IsError(oldValue) Or IsError(newValue) Then
        If IsError(oldValue) And IsError(newValue) Then
            ChangeValuesEqual = (CLng(oldValue) = CLng(newValue))
        End If
        Exit Function
    End If

    If IsNull(oldValue) Or IsNull(newValue) Then
        ChangeValuesEqual = IsNull(oldValue) And IsNull(newValue)
        Exit Function
    End If

    If IsEmpty(oldValue) Then oldValue = ""
    If IsEmpty(newValue) Then newValue = ""

    If VarType(oldValue) = vbString Or VarType(newValue) = vbString Then
        If VarType(oldValue) = vbString And VarType(newValue) = vbString Then
            ChangeValuesEqual = (StrComp(oldValue, newValue, vbBinaryCompare) = 0)
        End If
    ElseIf VarType(oldValue) = vbBoolean Or VarType(newValue) = vbBoolean Then
        If VarType(oldValue) = vbBoolean And VarType(newValue) = vbBoolean Then
            ChangeValuesEqual = (oldValue = newValue)
        End If
    ElseIf (IsNumeric(oldValue) Or VarType(oldValue) = vbDate) And _
           (IsNumeric(newValue) Or VarType(newValue) = vbDate) Then
        ChangeValuesEqual = (CDbl(oldValue) = CDbl(newValue))
    Else
        Err.Raise 5, "FindChanges", "Unsupported cell value."
    End If

End Function


