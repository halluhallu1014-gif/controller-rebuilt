Attribute VB_Name = "DataEngine"
' Normalize ASCII width and whitespace. Kana is preserved.
Public Function NormalizeText(ByVal value As Variant) As String

    Dim source As String
    Dim result As String
    Dim character As String
    Dim code As Long
    Dim i As Long
    Dim pendingSpace As Boolean

    If IsError(value) Or IsNull(value) Then
        Err.Raise 5, "NormalizeText", "Invalid text."
    End If

    source = CStr(value)

    For i = 1 To Len(source)
        character = Mid$(source, i, 1)
        code = AscW(character) And &HFFFF&

        Select Case code
            Case 9 To 13, 32, 160, &H3000
                If Len(result) > 0 Then pendingSpace = True
            Case Else
                If pendingSpace Then result = result & " "
                pendingSpace = False
                If code >= &HFF01& And code <= &HFF5E& Then
                    character = ChrW(code - &HFEE0&)
                End If
                result = result & character
        End Select
    Next i

    NormalizeText = result

End Function

' Returns Double or Empty. Text uses decimal point and comma grouping.
Public Function NormalizeNumber(ByVal value As Variant) As Variant

    Dim source As String
    Dim sign As String
    Dim parts As Variant
    Dim groups As Variant
    Dim integerPart As String
    Dim fractionPart As String
    Dim i As Long

    If IsError(value) Or IsNull(value) Then GoTo InvalidNumber
    If IsEmpty(value) Then Exit Function

    If VarType(value) <> vbString Then
        If VarType(value) = vbBoolean Or VarType(value) = vbDate Then GoTo InvalidNumber
        If Not IsNumeric(value) Then GoTo InvalidNumber
        NormalizeNumber = CDbl(value)
        Exit Function
    End If

    source = NormalizeText(value)
    If Len(source) = 0 Then Exit Function

    If left$(source, 1) = "-" Or left$(source, 1) = "+" Then
        sign = left$(source, 1)
        source = Mid$(source, 2)
    End If

    parts = Split(source, ".")
    If UBound(parts) > 1 Then GoTo InvalidNumber

    groups = Split(parts(0), ",")

    If UBound(groups) > 0 Then
        If Len(groups(0)) < 1 Or Len(groups(0)) > 3 Then GoTo InvalidNumber
        For i = 1 To UBound(groups)
            If Len(groups(i)) <> 3 Then GoTo InvalidNumber
        Next i
    End If

    integerPart = Join(groups, "")
    If Not NormalizeDigits(integerPart) Then GoTo InvalidNumber

    If UBound(parts) = 1 Then
        fractionPart = parts(1)
        If Not NormalizeDigits(fractionPart) Then GoTo InvalidNumber
        source = sign & integerPart & "." & fractionPart
    Else
        source = sign & integerPart
    End If

    NormalizeNumber = Val(source)
    Exit Function

InvalidNumber:
    Err.Raise 5, "NormalizeNumber", "Invalid number."

End Function

Private Function NormalizeDigits(ByVal value As String) As Boolean

    Dim i As Long
    Dim code As Long

    If Len(value) = 0 Then Exit Function

    For i = 1 To Len(value)
        code = AscW(Mid$(value, i, 1))
        If code < 48 Or code > 57 Then Exit Function
    Next i

    NormalizeDigits = True

End Function

' Returns a whole-day Excel 1900-system serial or Empty.
Public Function NormalizeDate(ByVal value As Variant) As Variant

    Dim source As String
    Dim serial As Double
    Dim dayValue As Date

    If IsError(value) Or IsNull(value) Then GoTo InvalidDate
    If IsEmpty(value) Then Exit Function

    If VarType(value) = vbDate Then
        dayValue = DateSerial(Year(value), Month(value), day(value))
    ElseIf VarType(value) = vbString Then
        source = NormalizeText(value)
        If Len(source) = 0 Then Exit Function

        If NormalizeDigits(source) Then
            If Len(source) = 8 Then
                source = left$(source, 4) & "/" & Mid$(source, 5, 2) & "/" & right$(source, 2)
                dayValue = ParseNormalizedDate(source)
            Else
                NormalizeDate = ValidateDateSerial(Val(source))
                Exit Function
            End If
        Else
            dayValue = ParseNormalizedDate(source)
        End If
    Else
        If VarType(value) = vbBoolean Then GoTo InvalidDate
        If Not IsNumeric(value) Then GoTo InvalidDate
        NormalizeDate = ValidateDateSerial(CDbl(value))
        Exit Function
    End If

    If dayValue < DateSerial(1900, 1, 1) Then GoTo InvalidDate

    serial = CDbl(dayValue)
    If dayValue < DateSerial(1900, 3, 1) Then serial = serial - 1

    NormalizeDate = serial
    Exit Function

InvalidDate:
    Err.Raise 5, "NormalizeDate", "Invalid date."

End Function

Private Function ValidateDateSerial(ByVal value As Double) As Double

    If value < 1 Or value >= 2958466# Then
        Err.Raise 5, "NormalizeDate", "Date serial out of range."
    End If

    value = Fix(value)

    If value = 60 Then
        Err.Raise 5, "NormalizeDate", "Invalid fictitious date: 1900/02/29."
    End If

    ValidateDateSerial = value

End Function

Private Function ParseNormalizedDate(ByVal source As String) As Date

    Dim parts As Variant
    Dim era As String
    Dim eraYear As Long
    Dim yearValue As Long
    Dim monthValue As Long
    Dim dayValue As Long
    Dim result As Date
    Dim eraStart As Date
    Dim eraEnd As Date
    Dim yearOffset As Long

    source = Replace(source, " ", "")
    source = Replace(source, "—ß˜a", "R")
    source = Replace(source, "•½¬", "H")
    source = Replace(source, "º˜a", "S")
    source = Replace(source, "‘å³", "T")
    source = Replace(source, "–¾Ž¡", "M")
    source = Replace(source, "”N", "/")
    source = Replace(source, "ŒŽ", "/")
    If right$(source, 1) = "“ú" Then source = left$(source, Len(source) - 1)
    source = Replace(source, "-", "/")
    source = Replace(source, ".", "/")

    era = UCase$(left$(source, 1))

    Select Case era
        Case "R"
            yearOffset = 2018
            eraStart = DateSerial(2019, 5, 1)
            eraEnd = DateSerial(9999, 12, 31)
        Case "H"
            yearOffset = 1988
            eraStart = DateSerial(1989, 1, 8)
            eraEnd = DateSerial(2019, 4, 30)
        Case "S"
            yearOffset = 1925
            eraStart = DateSerial(1926, 12, 25)
            eraEnd = DateSerial(1989, 1, 7)
        Case "T"
            yearOffset = 1911
            eraStart = DateSerial(1912, 7, 30)
            eraEnd = DateSerial(1926, 12, 24)
        Case "M"
            yearOffset = 1867
            eraStart = DateSerial(1900, 1, 1)
            eraEnd = DateSerial(1912, 7, 29)
        Case Else
            era = ""
    End Select

    If Len(era) > 0 Then
        source = Mid$(source, 2)
        If left$(source, 1) = "Œ³" Then source = "1" & Mid$(source, 2)
    End If

    parts = Split(source, "/")
    If UBound(parts) <> 2 Then GoTo InvalidDate

    If Not NormalizeDigits(parts(0)) Then GoTo InvalidDate
    If Not NormalizeDigits(parts(1)) Then GoTo InvalidDate
    If Not NormalizeDigits(parts(2)) Then GoTo InvalidDate

    If Len(parts(0)) > 4 Or Len(parts(1)) > 2 Or Len(parts(2)) > 2 Then GoTo InvalidDate

    yearValue = CLng(parts(0))
    monthValue = CLng(parts(1))
    dayValue = CLng(parts(2))

    If Len(era) > 0 Then
        eraYear = yearValue
        If eraYear < 1 Then GoTo InvalidDate
        yearValue = yearOffset + eraYear
    Else
        If Len(parts(0)) <> 4 Then GoTo InvalidDate
    End If

    If yearValue < 1900 Or yearValue > 9999 Then GoTo InvalidDate
    If monthValue < 1 Or monthValue > 12 Then GoTo InvalidDate
    If dayValue < 1 Or dayValue > 31 Then GoTo InvalidDate

    result = DateSerial(yearValue, monthValue, dayValue)

    If Year(result) <> yearValue Or Month(result) <> monthValue Or day(result) <> dayValue Then GoTo InvalidDate

    If Len(era) > 0 Then
        If result < eraStart Or result > eraEnd Then GoTo InvalidDate
    End If

    ParseNormalizedDate = result
    Exit Function

InvalidDate:
    Err.Raise 5, "NormalizeDate", "Invalid date: " & source

End Function

' Encodes each scalar as a typed, length-prefixed token.
' Strings are encoded as UTF-16 hex to preserve exact spelling
' even in a case-insensitive Dictionary.
Public Function BuildCompositeKey(ByVal values As Variant) As String

    Dim value As Variant
    Dim token As String
    Dim result As String
    Dim count As Long

    If Not IsArray(values) Then
        Err.Raise 5, "BuildCompositeKey", "Specify an array."
    End If

    For Each value In values
        token = EncodeCompositePart(value)
        result = result & CStr(Len(token)) & ":" & token
        count = count + 1
    Next value

    If count = 0 Then Err.Raise 5, "BuildCompositeKey", "No key fields."

    BuildCompositeKey = result

End Function

Private Function EncodeCompositePart(ByVal value As Variant) As String

    Dim source As String
    Dim result As String
    Dim i As Long

    If IsError(value) Or IsNull(value) Or IsEmpty(value) Then GoTo InvalidKey

    Select Case VarType(value)
        Case vbString
            source = CStr(value)
            If Len(Trim$(source)) = 0 Then GoTo InvalidKey
            result = "S"
            For i = 1 To Len(source)
                result = result & right$("0000" & Hex$(AscW(Mid$(source, i, 1)) And &HFFFF&), 4)
            Next i
        Case vbBoolean
            If value Then
                result = "B1"
            Else
                result = "B0"
            End If
        Case vbDate
            result = "D" & Trim$(Str$(CDbl(value)))
        Case Else
            If Not IsNumeric(value) Then GoTo InvalidKey
            result = "N" & Trim$(Str$(CDbl(value)))
    End Select

    EncodeCompositePart = result
    Exit Function

InvalidKey:
    Err.Raise 5, "BuildCompositeKey", "Invalid or blank key field."

End Function

