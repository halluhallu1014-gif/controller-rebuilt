Attribute VB_Name = "SearchEngine"
Option Explicit

' conditions = Array(Array("Header", "EQ", value), ...)
' Returns actual array row indexes, or Empty if none.
Public Function FindRows( _
    ByRef data As Variant, _
    ByVal conditions As Variant, _
    Optional ByVal matchAll As Boolean = True) As Variant

    Dim headers As Object
    Dim condition As Variant
    Dim columns() As Long
    Dim operators() As String
    Dim values() As Variant
    Dim matches() As Long
    Dim conditionCount As Long
    Dim matchCount As Long
    Dim row As Long
    Dim i As Long
    Dim first As Long
    Dim header As String
    Dim isMatch As Boolean

    Set headers = BuildColumnIndex(data)

    conditionCount = UBound(conditions) - LBound(conditions) + 1

    If conditionCount < 1 Then
        Err.Raise 5, "FindRows", "検索条件がありません。"
    End If

    ReDim columns(1 To conditionCount)
    ReDim operators(1 To conditionCount)
    ReDim values(1 To conditionCount)

    For Each condition In conditions

        i = i + 1

        If Not IsArray(condition) Then
            Err.Raise 5, "FindRows", "検索条件の形式が不正です。"
        End If

        first = LBound(condition)

        If UBound(condition) - first <> 2 Then
            Err.Raise 5, "FindRows", "条件は見出し・演算子・値の3項目です。"
        End If

        header = Trim$(CStr(condition(first)))

        If Not headers.Exists(header) Then
            Err.Raise 5, "FindRows", "列見出しがありません: " & header
        End If

        columns(i) = headers(header)
        operators(i) = UCase$(Trim$(CStr(condition(first + 1))))
        values(i) = condition(first + 2)

        Select Case operators(i)
            Case "EQ", "NE", "CONTAINS", "STARTSWITH", "ENDSWITH", _
                 "BLANK", "NOTBLANK"
            Case "GT", "GE", "LT", "LE"
                If Not IsNumeric(values(i)) And VarType(values(i)) <> vbDate Then
                    Err.Raise 5, "FindRows", "大小比較には数値または日付を指定してください。"
                End If
            Case Else
                Err.Raise 5, "FindRows", "未対応の演算子: " & operators(i)
        End Select

        If IsError(values(i)) Or IsNull(values(i)) Then
            Err.Raise 5, "FindRows", "検索条件の値が不正です。"
        End If

    Next condition

    If UBound(data, 1) <= LBound(data, 1) Then Exit Function

    ReDim matches(1 To UBound(data, 1) - LBound(data, 1))

    For row = LBound(data, 1) + 1 To UBound(data, 1)

        isMatch = matchAll

        For i = 1 To conditionCount

            If FindRowsMatches(data(row, columns(i)), _
                               operators(i), values(i)) Then

                If Not matchAll Then
                    isMatch = True
                    Exit For
                End If

            Else

                If matchAll Then
                    isMatch = False
                    Exit For
                End If

            End If

        Next i

        If isMatch Then
            matchCount = matchCount + 1
            matches(matchCount) = row
        End If

    Next row

    If matchCount = 0 Then Exit Function

    ReDim Preserve matches(1 To matchCount)
    FindRows = matches

End Function

Private Function FindRowsMatches( _
    ByVal cellValue As Variant, _
    ByVal operation As String, _
    ByVal searchValue As Variant) As Boolean

    Dim cellText As String
    Dim SearchText As String
    Dim cellNumber As Double
    Dim searchNumber As Double

    If IsError(cellValue) Or IsNull(cellValue) Then Exit Function

    If operation = "GT" Or operation = "GE" Or _
       operation = "LT" Or operation = "LE" Then

        If IsEmpty(cellValue) Then Exit Function

        If Not IsNumeric(cellValue) And VarType(cellValue) <> vbDate Then
            Exit Function
        End If

        cellNumber = CDbl(cellValue)
        searchNumber = CDbl(searchValue)

        Select Case operation
            Case "GT": FindRowsMatches = cellNumber > searchNumber
            Case "GE": FindRowsMatches = cellNumber >= searchNumber
            Case "LT": FindRowsMatches = cellNumber < searchNumber
            Case "LE": FindRowsMatches = cellNumber <= searchNumber
        End Select

        Exit Function

    End If

    cellText = CStr(cellValue)
    SearchText = CStr(searchValue)

    Select Case operation
        Case "EQ"
            FindRowsMatches = StrComp(cellText, SearchText, vbTextCompare) = 0
        Case "NE"
            FindRowsMatches = StrComp(cellText, SearchText, vbTextCompare) <> 0
        Case "CONTAINS"
            FindRowsMatches = InStr(1, cellText, SearchText, vbTextCompare) > 0
        Case "STARTSWITH"
            FindRowsMatches = StrComp(left$(cellText, Len(SearchText)), _
                                       SearchText, vbTextCompare) = 0
        Case "ENDSWITH"
            FindRowsMatches = StrComp(right$(cellText, Len(SearchText)), _
                                       SearchText, vbTextCompare) = 0
        Case "BLANK"
            FindRowsMatches = Len(Trim$(cellText)) = 0
        Case "NOTBLANK"
            FindRowsMatches = Len(Trim$(cellText)) > 0
    End Select

End Function


