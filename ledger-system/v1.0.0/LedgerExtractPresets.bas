Attribute VB_Name = "LedgerExtractPresets"
Option Explicit

Private Const PRESET_ERROR As Long = vbObjectError + 721
Private Const PRESET_WIDTH As Long = 9

Public Function ReadExtractPresets(ByVal sheet As Worksheet) As Object
    Dim data As Variant
    Dim records As Object
    Dim key As Variant
    Dim record As Object

    data = PresetTable(sheet)
    Set records = TableToDictionary(data)
    For Each key In records.keys
        Set record = records(key)
        ValidatePresetRow record
    Next key
    Set ReadExtractPresets = records
End Function

Public Function GetExtractPreset(ByVal sheet As Worksheet, ByVal identifier As String) As Object
    Dim records As Object
    Dim record As Object
    Dim preset As Object
    Dim criteria As Object
    Dim field As Variant

    Set records = ReadExtractPresets(sheet)
    identifier = Trim$(identifier)
    If Not records.Exists(identifier) Then Err.Raise PRESET_ERROR, "GetExtractPreset", "Unknown preset: " & identifier
    Set record = records(identifier)
    Set criteria = CreateObject("Scripting.Dictionary")
    For Each field In Array("DateFieldId", "FromDate", "ToDate", "ElapsedDays", "BaseDate", "Office")
        If Len(CStr(record(field))) > 0 Then criteria.Add field, record(field)
    Next field
    Set preset = CreateObject("Scripting.Dictionary")
    preset.Add "ID", CStr(record("ID"))
    preset.Add "Name", record("Name")
    preset.Add "Criteria", criteria
    preset.Add "Sort", DecodePresetSort(CStr(record("Sort")))
    Set GetExtractPreset = preset
End Function

Public Sub SaveExtractPreset(ByVal sheet As Worksheet, ByVal preset As Object, _
                             Optional ByVal overwrite As Boolean = False)
    Dim existing As Variant
    Dim rowValues As Variant
    Dim records As Object
    Dim record As Object
    Dim before As Variant
    Dim after() As Variant
    Dim id As String
    Dim key As Variant
    Dim targetRow As Long
    Dim row As Long
    Dim column As Long
    Dim count As Long

    existing = PresetTable(sheet)
    Set records = TableToDictionary(existing)
    rowValues = PresetValues(preset)
    id = rowValues(0)
    If records.Exists(id) And Not overwrite Then Err.Raise PRESET_ERROR, "SaveExtractPreset", "Duplicate preset ID."
    For Each key In records.keys
        Set record = records(key)
        If StrComp(key, id, vbTextCompare) <> 0 Then
            If StrComp(record("Name"), rowValues(1), vbTextCompare) = 0 Then
                Err.Raise PRESET_ERROR, "SaveExtractPreset", "Duplicate preset name."
            End If
        End If
    Next key

    count = UBound(existing, 1)
    targetRow = PresetRow(existing, id)
    If targetRow = 0 Then
        count = count + 1
        targetRow = count
    End If
    ReDim after(1 To count, 1 To PRESET_WIDTH)
    For row = 1 To UBound(existing, 1)
        For column = 1 To PRESET_WIDTH
            after(row, column) = existing(row, column)
        Next column
    Next row
    For column = 1 To PRESET_WIDTH
        after(targetRow, column) = rowValues(column - 1)
    Next column
    before = ReadRange(sheet.range("A1").Resize(count, PRESET_WIDTH))
    CommitPresetTable sheet, before, after
End Sub

Public Sub DeleteExtractPreset(ByVal sheet As Worksheet, ByVal identifier As String)
    Dim before As Variant
    Dim after() As Variant
    Dim removed As Long
    Dim row As Long
    Dim targetRow As Long
    Dim column As Long
    Dim remaining As Object

    before = PresetTable(sheet)
    removed = PresetRow(before, Trim$(identifier))
    If removed = 0 Then Err.Raise PRESET_ERROR, "DeleteExtractPreset", "Unknown preset: " & identifier
    ReDim after(1 To UBound(before, 1), 1 To PRESET_WIDTH)
    For row = 1 To UBound(before, 1)
        If row <> removed Then
            targetRow = targetRow + 1
            For column = 1 To PRESET_WIDTH
                after(targetRow, column) = before(row, column)
            Next column
        End If
    Next row
    CommitPresetTable sheet, before, after
    Set remaining = ReadExtractPresets(sheet)
    If remaining.Exists(Trim$(identifier)) Then Err.Raise PRESET_ERROR, "DeleteExtractPreset", "Delete verification failed."
End Sub

Private Function PresetTable(ByVal sheet As Worksheet) As Variant
    Dim data As Variant
    Dim headers As Variant
    Dim row() As Variant
    Dim column As Long

    headers = Array("ID", "Name", "DateFieldId", "FromDate", "ToDate", "ElapsedDays", "BaseDate", "Office", "Sort")
    If Application.CountA(sheet.range("A1:I1")) = 0 Then
        If Application.CountA(sheet.UsedRange) > 0 Then
            Err.Raise PRESET_ERROR, "PresetTable", "Use an empty dedicated preset sheet."
        End If
        ReDim row(1 To 1, 1 To PRESET_WIDTH)
        For column = 1 To PRESET_WIDTH
            row(1, column) = headers(column - 1)
        Next column
        PresetTable = row
        Exit Function
    End If
    data = ReadTable(sheet.parent, sheet.name, "A1")
    If UBound(data, 2) <> PRESET_WIDTH Then Err.Raise PRESET_ERROR, "PresetTable", "Invalid preset columns."
    For column = 1 To PRESET_WIDTH
        If CStr(data(1, column)) <> headers(column - 1) Then
            Err.Raise PRESET_ERROR, "PresetTable", "Invalid preset header: " & headers(column - 1)
        End If
    Next column
    If Application.CountA(sheet.range("A1:I" & sheet.rows.count)) <> Application.CountA(sheet.range("A1").Resize(UBound(data, 1), PRESET_WIDTH)) Then
        Err.Raise PRESET_ERROR, "PresetTable", "Unexpected records outside the contiguous table."
    End If
    PresetTable = data
End Function

Private Function PresetRow(ByRef table As Variant, ByVal identifier As String) As Long
    Dim rows As Variant
    rows = FindRows(table, Array(Array("ID", "EQ", identifier)))
    If Not IsEmpty(rows) Then PresetRow = rows(LBound(rows))
End Function

Private Function PresetValues(ByVal preset As Object) As Variant
    Dim criteria As Object
    Dim id As String
    Dim name As String
    Dim FromDate As Variant
    Dim ToDate As Variant
    Dim baseDate As Variant
    Dim elapsed As Variant
    Dim fieldId As String
    Dim sorts As Variant
    Dim output As Variant

    id = Trim$(CStr(preset("ID")))
    name = Trim$(CStr(preset("Name")))
    If Len(id) = 0 Or Len(name) = 0 Then Err.Raise PRESET_ERROR, "PresetValues", "ID and name are required."
    Set criteria = preset("Criteria")
    ExtractionBounds criteria, FromDate, ToDate, True
    fieldId = Trim$(CStr(PresetValue(criteria, "DateFieldId")))
    If Not IsEmpty(FromDate) Or Not IsEmpty(ToDate) Then
        If Len(fieldId) = 0 Then Err.Raise PRESET_ERROR, "PresetValues", "Date field is required."
    End If
    FromDate = NormalizeDate(PresetValue(criteria, "FromDate"))
    ToDate = NormalizeDate(PresetValue(criteria, "ToDate"))
    baseDate = NormalizeDate(PresetValue(criteria, "BaseDate"))
    elapsed = NormalizeNumber(PresetValue(criteria, "ElapsedDays"))
    sorts = PresetValue(preset, "Sort")
    output = Array(id, name, fieldId, FromDate, ToDate, elapsed, baseDate, _
                   Trim$(CStr(PresetValue(criteria, "Office"))), EncodePresetSort(sorts))
    ValidatePresetText output
    PresetValues = output
End Function

Private Sub ValidatePresetText(ByRef values As Variant)
    Dim value As Variant

    For Each value In values
        If VarType(value) = vbString Then
            If Len(value) > 32767 Or left$(value, 1) = "=" Then
                Err.Raise PRESET_ERROR, "PresetValues", "Preset text cannot start with = or exceed Excel's cell limit."
            End If
        End If
    Next value
End Sub

Private Sub ValidatePresetRow(ByVal record As Object)
    Dim firstDate As Variant
    Dim lastDate As Variant
    Dim sorts As Variant

    If Len(Trim$(CStr(record("Name")))) = 0 Then Err.Raise PRESET_ERROR, "ReadExtractPresets", "Blank preset name."
    ExtractionBounds record, firstDate, lastDate, True
    If Not IsEmpty(firstDate) Or Not IsEmpty(lastDate) Then
        If Len(Trim$(CStr(record("DateFieldId")))) = 0 Then
            Err.Raise PRESET_ERROR, "ReadExtractPresets", "Date field is required."
        End If
    End If
    sorts = DecodePresetSort(CStr(record("Sort")))
End Sub

Private Function PresetValue(ByVal values As Object, ByVal name As String) As Variant
    If values.Exists(name) Then PresetValue = values(name)
End Function

Private Function EncodePresetSort(ByVal conditions As Variant) As String
    Dim condition As Variant
    Dim fieldId As String
    Dim direction As String
    Dim mode As String
    Dim first As Long

    If IsEmpty(conditions) Then Exit Function
    For Each condition In conditions
        first = LBound(condition)
        If UBound(condition) - first < 1 Or UBound(condition) - first > 2 Then
            Err.Raise PRESET_ERROR, "EncodePresetSort", "Invalid sort condition."
        End If
        fieldId = CStr(condition(first))
        direction = UCase$(Trim$(CStr(condition(first + 1))))
        mode = "AUTO"
        If UBound(condition) - first = 2 Then mode = UCase$(Trim$(CStr(condition(first + 2))))
        If Len(fieldId) = 0 Or fieldId Like "*[!A-Za-z0-9_]*" Then Err.Raise PRESET_ERROR, "EncodePresetSort", "Invalid sort field ID."
        If direction <> "ASC" And direction <> "DESC" Then Err.Raise PRESET_ERROR, "EncodePresetSort", "Invalid sort direction."
        If mode <> "AUTO" And mode <> "NUMBER" And mode <> "TEXT" Then Err.Raise PRESET_ERROR, "EncodePresetSort", "Invalid sort mode."
        If Len(EncodePresetSort) > 0 Then EncodePresetSort = EncodePresetSort & "|"
        EncodePresetSort = EncodePresetSort & fieldId & ":" & direction & ":" & mode
    Next condition
End Function

Private Function DecodePresetSort(ByVal value As String) As Variant
    Dim entries As Variant
    Dim conditions() As Variant
    Dim index As Long
    Dim canonical As String

    If Len(value) = 0 Then Exit Function
    entries = Split(value, "|")
    ReDim conditions(0 To UBound(entries))
    For index = 0 To UBound(entries)
        conditions(index) = Split(entries(index), ":")
    Next index
    canonical = EncodePresetSort(conditions)
    DecodePresetSort = conditions
End Function

Private Sub CommitPresetTable(ByVal sheet As Worksheet, ByRef before As Variant, ByRef after As Variant)
    Dim book As Workbook
    Dim target As range
    Dim verified As Object
    Dim written As Variant
    Dim stage As String
    Dim isWriteAttempted As Boolean
    Dim isSaveAttempted As Boolean
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String
    Dim memoryStatus As String
    Dim diskStatus As String

    stage = "Before write"
    On Error GoTo Failed
    Set book = sheet.parent
    Select Case LCase$(book.name)
        Case "controller02.xlsm", "controller03.xlsm"
            Err.Raise PRESET_ERROR, "CommitPresetTable", "Use a dedicated settings workbook."
    End Select
    Select Case LCase$(sheet.name)
        Case "address", "fields", "operations"
            Err.Raise PRESET_ERROR, "CommitPresetTable", "Use a dedicated preset sheet."
    End Select
    If book.ReadOnly Or Len(book.path) = 0 Or Not book.saved Or sheet.ProtectContents Then
        Err.Raise PRESET_ERROR, "CommitPresetTable", "Use a saved writable workbook without pending edits."
    End If
    Set target = sheet.range("A1").Resize(UBound(after, 1), PRESET_WIDTH)
    If IsNull(target.HasFormula) Then
        Err.Raise PRESET_ERROR, "CommitPresetTable", "Preset cells must contain values only."
    ElseIf target.HasFormula Then
        Err.Raise PRESET_ERROR, "CommitPresetTable", "Preset cells must contain values only."
    End If
    written = PresetWriteValues(after)

    stage = "Write"
    isWriteAttempted = True
    WriteRange target, written
    stage = "After write: verification"
    If Not PresetTableMatches(target, after) Then
        Err.Raise PRESET_ERROR, "CommitPresetTable", "Preset values differ from the planned values."
    End If
    Set verified = ReadExtractPresets(sheet)

    stage = "Save"
    isSaveAttempted = True
    book.Save
    If Not book.saved Then Err.Raise PRESET_ERROR, "CommitPresetTable", "Workbook save failed."

    stage = "After save: verification"
    If Not PresetTableMatches(target, after) Then
        Err.Raise PRESET_ERROR, "CommitPresetTable", "Saved preset readback differs from the planned values."
    End If
    If Not book.saved Then Err.Raise PRESET_ERROR, "CommitPresetTable", "Workbook has unsaved edits after saving."
    Exit Sub
Failed:
    errorNumber = Err.number
    errorSource = Err.source
    errorDescription = Err.description
    memoryStatus = "Preset write was not attempted"
    If isWriteAttempted Then memoryStatus = RestorePresetTable(target, before)
    diskStatus = "Save was not attempted"
    If isSaveAttempted Then diskStatus = "On-disk state is unverified; no resave attempted"
    Err.Raise errorNumber, errorSource, stage & ": " & errorDescription & " / " & memoryStatus & " / " & diskStatus
End Sub

Private Function PresetWriteValues(ByRef values As Variant) As Variant
    Dim output As Variant
    Dim row As Long
    Dim column As Long

    output = values
    For row = 1 To UBound(output, 1)
        For column = 1 To PRESET_WIDTH
            If VarType(output(row, column)) = vbString Then
                If Len(output(row, column)) > 0 Then output(row, column) = "'" & output(row, column)
            End If
        Next column
    Next row
    PresetWriteValues = output
End Function

Private Function PresetTableMatches(ByVal target As range, ByRef expected As Variant) As Boolean
    Dim readback As Variant
    Dim expectedRow As Object
    Dim actualRow As Object
    Dim row As Long
    Dim column As Long

    readback = ReadRange(target)
    Set expectedRow = CreateObject("Scripting.Dictionary")
    Set actualRow = CreateObject("Scripting.Dictionary")
    For row = 1 To UBound(expected, 1)
        For column = 1 To PRESET_WIDTH
            expectedRow(column) = expected(row, column)
            actualRow(column) = readback(row, column)
        Next column
        If Not IsEmpty(FindChanges(expectedRow, actualRow)) Then Exit Function
    Next row
    PresetTableMatches = True
End Function

Private Function RestorePresetTable(ByVal target As range, ByRef before As Variant) As String
    Dim written As Variant

    On Error GoTo Failed
    If PresetTableMatches(target, before) Then
        RestorePresetTable = "Previous preset values verified in memory; no rewrite needed"
        Exit Function
    End If

    written = PresetWriteValues(before)
    WriteRange target, written
    If Not PresetTableMatches(target, before) Then
        Err.Raise PRESET_ERROR, "RestorePresetTable", "Restored values differ from the previous values."
    End If
    RestorePresetTable = "Previous preset values restored and verified in memory"
    Exit Function
Failed:
    RestorePresetTable = "Preset restoration failed; in-memory state is unverified: " & Err.description
End Function


