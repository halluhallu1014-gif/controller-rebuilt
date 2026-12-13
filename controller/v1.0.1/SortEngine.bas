Attribute VB_Name = "SortEngine"
Option Explicit

' sortConditions: Array(Array("Header", "ASC"), ...)
' Optional third item: AUTO (default), TEXT, NUMBER.
' Omitted rowIndexes sorts all data rows; Empty sorts no rows.
Public Function SortRows( _
    ByRef data As Variant, _
    ByVal sortConditions As Variant, _
    Optional ByVal rowIndexes As Variant) As Variant

    Dim rows() As Long
    Dim keys() As Variant
    Dim directions() As Long
    Dim count As Long
    Dim i As Long
    Dim item As Variant

    If IsMissing(rowIndexes) Then
        count = UBound(data, 1) - LBound(data, 1)
        If count = 0 Then Exit Function
        ReDim rows(1 To count)
        For i = 1 To count
            rows(i) = LBound(data, 1) + i
        Next i
    Else
        If IsEmpty(rowIndexes) Then Exit Function
        count = UBound(rowIndexes) - LBound(rowIndexes) + 1
        If count < 1 Then Exit Function
        ReDim rows(1 To count)
        For Each item In rowIndexes
            If Not IsNumeric(item) Then Err.Raise 5, "SortRows", "Invalid row index."
            If CDbl(item) <> Fix(CDbl(item)) Then Err.Raise 5, "SortRows", "Invalid row index."
            If CDbl(item) <= LBound(data, 1) Or CDbl(item) > UBound(data, 1) Then
                Err.Raise 5, "SortRows", "Row index out of range."
            End If
            i = i + 1
            rows(i) = CLng(item)
        Next item
    End If

    PrepareSortKeys data, sortConditions, keys, directions
    MergeSortRows rows, keys, directions
    SortRows = rows

End Function

Private Sub PrepareSortKeys( _
    ByRef data As Variant, _
    ByRef conditions As Variant, _
    ByRef keys() As Variant, _
    ByRef directions() As Long)

    Dim headers As Object
    Dim condition As Variant
    Dim keyCount As Long
    Dim i As Long
    Dim first As Long
    Dim last As Long
    Dim col As Long
    Dim row As Long
    Dim header As String
    Dim mode As String

    Set headers = BuildColumnIndex(data)
    keyCount = UBound(conditions) - LBound(conditions) + 1
    If keyCount < 1 Then Err.Raise 5, "SortRows", "No sort conditions."

    ReDim keys(LBound(data, 1) + 1 To UBound(data, 1), 1 To keyCount)
    ReDim directions(1 To keyCount)

    For Each condition In conditions
        i = i + 1
        If Not IsArray(condition) Then Err.Raise 5, "SortRows", "Invalid sort condition."
        first = LBound(condition)
        last = UBound(condition)
        If last - first < 1 Or last - first > 2 Then
            Err.Raise 5, "SortRows", "Invalid sort condition."
        End If

        header = Trim$(CStr(condition(first)))
        If Not headers.Exists(header) Then Err.Raise 5, "SortRows", "Unknown header: " & header
        col = headers(header)

        Select Case UCase$(Trim$(CStr(condition(first + 1))))
            Case "ASC": directions(i) = 1
            Case "DESC": directions(i) = -1
            Case Else: Err.Raise 5, "SortRows", "Specify ASC or DESC."
        End Select

        mode = "AUTO"
        If last - first = 2 Then mode = UCase$(Trim$(CStr(condition(first + 2))))
        Select Case mode
            Case "AUTO", "TEXT", "NUMBER"
            Case Else: Err.Raise 5, "SortRows", "Unknown sort mode."
        End Select

        For row = LBound(keys, 1) To UBound(keys, 1)
            keys(row, i) = NormalizeSortValue(data(row, col), mode)
        Next row
    Next condition

End Sub

Private Function NormalizeSortValue( _
    ByVal value As Variant, _
    ByVal mode As String) As Variant

    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then Exit Function
    If Len(Trim$(CStr(value))) = 0 Then Exit Function

    Select Case mode
        Case "TEXT"
            NormalizeSortValue = CStr(value)
        Case "NUMBER"
            If IsNumeric(value) Or VarType(value) = vbDate Then
                NormalizeSortValue = CDbl(value)
            End If
        Case Else
            Select Case VarType(value)
                Case vbString, vbBoolean
                    NormalizeSortValue = CStr(value)
                Case Else
                    If IsNumeric(value) Or VarType(value) = vbDate Then
                        NormalizeSortValue = CDbl(value)
                    Else
                        NormalizeSortValue = CStr(value)
                    End If
            End Select
    End Select

End Function

Private Sub MergeSortRows( _
    ByRef rows() As Long, _
    ByRef keys() As Variant, _
    ByRef directions() As Long)

    Dim buffer() As Long
    Dim count As Long
    Dim width As Long
    Dim first As Long
    Dim middle As Long
    Dim last As Long
    Dim left As Long
    Dim right As Long
    Dim i As Long

    count = UBound(rows)
    If count < 2 Then Exit Sub
    ReDim buffer(1 To count)

    width = 1
    Do While width < count
        For first = 1 To count Step 2 * width
            middle = first + width - 1
            last = first + 2 * width - 1
            If middle > count Then middle = count
            If last > count Then last = count

            left = first
            right = middle + 1

            For i = first To last
                If left > middle Then
                    buffer(i) = rows(right)
                    right = right + 1
                ElseIf right > last Then
                    buffer(i) = rows(left)
                    left = left + 1
                ElseIf CompareSortRows(keys, directions, rows(left), rows(right)) <= 0 Then
                    buffer(i) = rows(left)
                    left = left + 1
                Else
                    buffer(i) = rows(right)
                    right = right + 1
                End If
            Next i
        Next first

        For i = 1 To count
            rows(i) = buffer(i)
        Next i

        width = width * 2
    Loop

End Sub

Private Function CompareSortRows( _
    ByRef keys() As Variant, _
    ByRef directions() As Long, _
    ByVal leftRow As Long, _
    ByVal rightRow As Long) As Long

    Dim i As Long
    Dim left As Variant
    Dim right As Variant
    Dim comparison As Long

    For i = LBound(directions) To UBound(directions)
        left = keys(leftRow, i)
        right = keys(rightRow, i)

        If IsEmpty(left) Then
            If Not IsEmpty(right) Then
                CompareSortRows = 1
                Exit Function
            End If
        ElseIf IsEmpty(right) Then
            CompareSortRows = -1
            Exit Function
        Else
            comparison = CompareSortValues(left, right)
            If comparison <> 0 Then
                CompareSortRows = comparison * directions(i)
                Exit Function
            End If
        End If
    Next i

End Function

Private Function CompareSortValues( _
    ByVal left As Variant, _
    ByVal right As Variant) As Long

    If VarType(left) = vbDouble Then
        If VarType(right) <> vbDouble Then
            CompareSortValues = -1
        ElseIf left < right Then
            CompareSortValues = -1
        ElseIf left > right Then
            CompareSortValues = 1
        End If
    ElseIf VarType(right) = vbDouble Then
        CompareSortValues = 1
    Else
        CompareSortValues = StrComp(CStr(left), CStr(right), vbTextCompare)
    End If

End Function


