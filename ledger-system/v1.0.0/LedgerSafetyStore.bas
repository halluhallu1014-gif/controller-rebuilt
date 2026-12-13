Attribute VB_Name = "LedgerSafetyStore"
Option Explicit

Public Const SAFETY_ERROR As Long = vbObjectError + 760

Public Function OpenSafetyStore(ByVal context As Object, ByVal isReadOnly As Boolean) As Workbook
    Dim id As Variant
    Dim addresses As Object
    Dim name As String
    Dim events As Boolean
    Dim security As MsoAutomationSecurity
    Dim number As Long
    Dim reason As String

    name = WriteText(context, "File")
    If Len(name) = 0 Or Len(WriteText(context, "Folder")) = 0 Then
        Err.Raise SAFETY_ERROR, "OpenSafetyStore", "Configure an existing safety workbook."
    End If
    Select Case LCase$(name)
        Case "controller02.xlsm", "controller03.xlsm"
            Err.Raise SAFETY_ERROR, "OpenSafetyStore", "Use a separate safety workbook."
    End Select
    Set addresses = GetLedgerSettings()("Address")
    For Each id In addresses.keys
        If StrComp(name, WriteText(addresses(id), "ƒtƒ@ƒCƒ‹–¼"), vbTextCompare) = 0 Then
            Err.Raise SAFETY_ERROR, "OpenSafetyStore", "A ledger cannot serve as the safety workbook."
        End If
    Next id
    events = Application.EnableEvents
    security = Application.AutomationSecurity
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set OpenSafetyStore = OpenFile(WriteText(context, "Folder"), name, isReadOnly)
Restore:
    Application.AutomationSecurity = security
    Application.EnableEvents = events
    If number <> 0 Then
        On Error GoTo 0
        Err.Raise number, "OpenSafetyStore", reason
    End If
    Exit Function
Failed:
    number = Err.number
    reason = Err.description
    Resume Restore
End Function

Public Function SafetySheet(ByVal book As Workbook, ByVal context As Object, ByVal kind As String, Optional ByVal backupName As String = "") As Worksheet
    Dim sheet As Worksheet
    Dim name As String
    Dim key As Variant

    name = WriteText(context, kind & "Sheet")
    If kind = "Backup" And Len(backupName) > 0 Then name = backupName
    If Len(name) = 0 Then Err.Raise SAFETY_ERROR, "SafetySheet", "Missing sheet setting: " & kind
    For Each key In Array("Journal", "Operations", "Changes", "Backup")
        If key <> kind Then
            If StrComp(name, WriteText(context, key & "Sheet"), vbTextCompare) = 0 Then
                Err.Raise SAFETY_ERROR, "SafetySheet", "Safety sheets must be distinct."
            End If
        End If
    Next key
    Set sheet = book.Worksheets(name)
    If sheet.AutoFilterMode Then Err.Raise SAFETY_ERROR, "SafetySheet", "Safety storage sheets must be dedicated and unfiltered."
    If Not IsEmpty(sheet.cells(1, 1).Value2) Then
        If sheet.cells(1, 1).Value2 <> "LedgerSafety1 " & kind Then
            Err.Raise SAFETY_ERROR, "SafetySheet", "Unexpected storage schema: " & kind
        End If
    ElseIf Application.CountA(sheet.UsedRange) <> 0 Then
        Err.Raise SAFETY_ERROR, "SafetySheet", "Use an empty dedicated sheet: " & kind
    End If
    Set SafetySheet = sheet
End Function

Public Function SafetyTail(ByVal sheet As Worksheet) As Long
    If Not IsEmpty(sheet.cells(sheet.rows.count, 1).Value2) Then
        SafetyTail = sheet.rows.count
    Else
        SafetyTail = sheet.cells(sheet.rows.count, 1).End(xlUp).row
    End If
End Function

Public Sub AppendSafetyRecords(ByVal context As Object, ByVal sections As Object, _
                               Optional ByVal onlyMissingLogs As Boolean = False)
    Dim book As Workbook
    Dim sheet As Worksheet
    Dim ranges As Object
    Dim kind As Variant
    Dim values As Variant
    Dim actual As Variant
    Dim target As range
    Dim row As Long
    Dim location As Variant
    Dim reason As String

    Set ranges = WriteDictionary()
    On Error GoTo Failed
    Set book = OpenSafetyStore(context, False)
    If book.ReadOnly Then Err.Raise SAFETY_ERROR, "AppendSafetyRecords", "Safety workbook is read-only."
    For Each kind In sections.keys
        values = sections(kind)
        If Not IsEmpty(values) Then
            If kind = "Backup" Then
                Set target = FindBackupWriteRange(book, context, values)
                Set sheet = target.Worksheet
            Else
                Set sheet = SafetySheet(book, context, CStr(kind))
                If kind = "Journal" Then CheckJournalStart book, context, values
                If onlyMissingLogs Then
                    values = MissingLogRows(sheet, CStr(kind), values)
                    If IsEmpty(values) Then GoTo NextSection
                    sections(kind) = values
                End If
                row = SafetyTail(sheet) + 1
                Set target = sheet.cells(row, 1).Resize(UBound(values, 1), UBound(values, 2))
            End If
            If Application.CountA(target) <> 0 Then Err.Raise SAFETY_ERROR, "AppendSafetyRecords", "Storage range is not empty."
            If IsEmpty(sheet.cells(1, 1).Value2) Then sheet.cells(1, 1).Value2 = "LedgerSafety1 " & kind
            actual = SafetyLiterals(values)
            WriteRange target, actual
            ranges.Add kind, Array(sheet.name, target.address)
        End If
NextSection:
    Next kind
    If ranges.count = 0 Then
        CloseFile book
        Exit Sub
    End If
    CloseFile book, True
    Set book = OpenSafetyStore(context, True)
    For Each kind In ranges.keys
        location = ranges(kind)
        Set sheet = SafetySheet(book, context, CStr(kind), CStr(location(0)))
        actual = ReadRange(sheet.range(location(1)))
        values = sections(kind)
        If Not SafetyMatrixMatches(values, actual) Then
            Err.Raise SAFETY_ERROR, "AppendSafetyRecords", "Storage readback differs: " & kind
        End If
    Next kind
    CloseFile book
    Exit Sub
Failed:
    reason = Err.description
    RaiseSafetyFailure book, reason
End Sub

Private Function MissingLogRows(ByVal sheet As Worksheet, ByVal kind As String, ByRef expected As Variant) As Variant
    Dim existing As Variant, indexed As Object, missing As New Collection, values() As Variant
    Dim row As Long, column As Long, width As Long, tail As Long, hit As Long
    Dim key As String, op As String

    Set indexed = WriteDictionary()
    op = CStr(expected(1, 1))
    width = UBound(expected, 2)
    tail = SafetyTail(sheet)
    If tail > 1 Then
        existing = ReadRange(sheet.cells(2, 1).Resize(tail - 1, width))
        For row = 1 To UBound(existing, 1)
            If StrComp(CStr(existing(row, 1)), op, vbTextCompare) = 0 Then
                key = SafetyLogKey(kind, existing, row)
                If indexed.Exists(key) Then Err.Raise SAFETY_ERROR, , "Duplicate original log key: " & op
                indexed.Add key, row
            End If
        Next row
    End If
    For row = 1 To UBound(expected, 1)
        key = SafetyLogKey(kind, expected, row)
        If indexed.Exists(key) Then
            hit = indexed(key)
            If kind = "Changes" Then
                If Not SameLogValues(expected, row, existing, hit) Then _
                    Err.Raise SAFETY_ERROR, , "Original change log values differ: " & op
            End If
        Else
            ReDim values(0 To width - 1)
            For column = 1 To width
                values(column - 1) = expected(row, column)
            Next column
            missing.Add values
        End If
    Next row
    MissingLogRows = SafetyRows(missing, width)
End Function

Private Function SafetyLogKey(ByVal kind As String, ByRef rows As Variant, ByVal row As Long) As String
    If kind = "Operations" Then
        SafetyLogKey = BuildCompositeKey(Array("Kind:" & CStr(rows(row, 4)), "Ledger:" & CStr(rows(row, 5))))
    Else
        SafetyLogKey = BuildCompositeKey(Array(CStr(rows(row, 4)), _
            LedgerCaseKey(rows(row, 5), rows(row, 6)), CStr(rows(row, 7))))
    End If
End Function

Private Function SameLogValues(ByRef expected As Variant, ByVal row As Long, _
                               ByRef existing As Variant, ByVal hit As Long) As Boolean
    Dim wanted(1 To 1, 1 To 2) As Variant, actual(1 To 1, 1 To 2) As Variant
    wanted(1, 1) = expected(row, 8)
    wanted(1, 2) = expected(row, 9)
    actual(1, 1) = existing(hit, 8)
    actual(1, 2) = existing(hit, 9)
    SameLogValues = SafetyMatrixMatches(wanted, actual)
End Function

Public Function SafetyLiterals(ByRef values As Variant) As Variant
    Dim result As Variant
    Dim row As Long
    Dim column As Long

    result = values
    For row = LBound(result, 1) To UBound(result, 1)
        For column = LBound(result, 2) To UBound(result, 2)
            If IsError(result(row, column)) Or IsNull(result(row, column)) Then
                Err.Raise SAFETY_ERROR, "SafetyLiterals", "Unsupported Excel value in safety data."
            End If
            If VarType(result(row, column)) = vbString Then
                If Len(result(row, column)) = 0 Then
                    result(row, column) = Empty
                Else
                    result(row, column) = "'" & result(row, column)
                End If
            End If
        Next column
    Next row
    SafetyLiterals = result
End Function

Public Function SafetyMatrixMatches(ByRef expected As Variant, ByRef actual As Variant) As Boolean
    Dim row As Long
    Dim column As Long
    Dim before As Variant
    Dim after As Variant

    If UBound(expected, 1) <> UBound(actual, 1) Or UBound(expected, 2) <> UBound(actual, 2) Then Exit Function
    For row = 1 To UBound(expected, 1)
        For column = 1 To UBound(expected, 2)
            before = expected(row, column)
            after = actual(row, column)
            If VarType(before) = vbString Or VarType(after) = vbString Then
                If Not IsEmpty(before) And Not IsEmpty(after) Then
                    If VarType(before) <> VarType(after) Then Exit Function
                End If
                If StrComp(CStr(before), CStr(after), vbBinaryCompare) <> 0 Then Exit Function
            ElseIf IsEmpty(before) Or IsEmpty(after) Then
                If Not (IsEmpty(before) And IsEmpty(after)) Then Exit Function
            ElseIf VarType(before) = vbBoolean Or VarType(after) = vbBoolean Then
                If VarType(before) <> VarType(after) Then Exit Function
                If CBool(before) <> CBool(after) Then Exit Function
            Else
                If CDbl(before) <> CDbl(after) Then Exit Function
            End If
        Next column
    Next row
    SafetyMatrixMatches = True
End Function

Public Sub RaiseSafetyFailure(ByRef book As Workbook, ByVal reason As String)
    Err.Clear
    On Error Resume Next
    CloseFile book
    If Err.number <> 0 Then reason = reason & " / Close: " & Err.description
    On Error GoTo 0
    Err.Raise SAFETY_ERROR, "LedgerSafetyStore", reason
End Sub

Public Function SafetyRows(ByVal rows As Collection, ByVal width As Long) As Variant
    Dim buffer() As Variant
    Dim values As Variant
    Dim row As Long
    Dim column As Long

    If rows.count = 0 Then Exit Function
    ReDim buffer(1 To rows.count, 1 To width)
    For Each values In rows
        row = row + 1
        For column = 1 To UBound(values) + 1
            buffer(row, column) = values(column - 1)
        Next column
    Next values
    SafetyRows = buffer
End Function


