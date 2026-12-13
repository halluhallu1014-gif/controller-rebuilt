Attribute VB_Name = "LedgerSafetyBackup"
Option Explicit

Private Const BACKUP_META As Long = 13

Public Function FindDailySafetyBackup(ByVal context As Object, ByVal id As String) As String
    Dim book As Workbook
    Dim entry As Variant
    Dim meta As Variant
    Dim values As Variant
    Dim reason As String
    Dim address As Object

    On Error GoTo Failed
    Set book = OpenSafetyStore(context, True)
    Set address = GetLedgerSettings()("Address")(id)
    For Each entry In BackupDirectory(book, context)
        meta = entry(2)
        If meta(1, 1) = "Daily" And StrComp(CStr(meta(1, 3)), id, vbTextCompare) = 0 Then
            If Int(CDbl(meta(1, 4))) = CDbl(Date) And _
               meta(1, 5) = address("シート名") And meta(1, 6) = CLng(address("見出し行")) And _
               meta(1, 7) = CLng(address("データ開始行")) And meta(1, 10) = address("フォルダURL") And _
               meta(1, 11) = address("ファイル名") Then
                If Len(FindDailySafetyBackup) > 0 Then Err.Raise SAFETY_ERROR, "FindDailySafetyBackup", "Daily backup is ambiguous."
                values = ReadBackupBlock(book, entry)
                FindDailySafetyBackup = CStr(meta(1, 2))
            End If
        End If
    Next entry
    CloseFile book
    Exit Function
Failed:
    reason = Err.description
    RaiseSafetyFailure book, reason
End Function

Public Sub StoreSafetyBackup(ByVal context As Object, ByVal descriptor As Variant, ByRef data As Variant)
    Dim sections As Object
    Dim address As Object
    Dim values() As Variant
    Dim row As Long
    Dim column As Long
    Dim snapshot As Object
    Dim index As Object
    Dim key As Variant
    Dim hits As Collection
    Dim caseCount As Long

    Set address = descriptor(3)
    ReDim values(1 To UBound(data, 1) + 1, 1 To BACKUP_META + UBound(data, 2))
    values(1, 1) = descriptor(0)
    values(1, 2) = descriptor(1)
    values(1, 3) = descriptor(2)
    values(1, 4) = CDbl(Now)
    values(1, 5) = address("シート名")
    values(1, 6) = CLng(address("見出し行"))
    values(1, 7) = CLng(address("データ開始行"))
    values(1, 8) = UBound(data, 1)
    values(1, 9) = UBound(data, 2)
    values(1, 10) = address("フォルダURL")
    values(1, 11) = address("ファイル名")
    values(1, 12) = BackupDigest(data)
    Set snapshot = BuildLedgerSnapshot(data, address, GetLedgerSettings()("KeyHeaders"))
    Set index = snapshot("RowsByKey")
    For Each key In index.keys
        Set hits = index(key)
        caseCount = caseCount + hits.count
    Next key
    values(1, 13) = caseCount
    For row = 1 To UBound(data, 1)
        values(row + 1, 1) = "Data"
        values(row + 1, 2) = descriptor(1)
        For column = 1 To UBound(data, 2)
            values(row + 1, BACKUP_META + column) = data(row, column)
        Next column
    Next row
    Set sections = WriteDictionary()
    sections.Add "Backup", values
    AppendSafetyRecords context, sections
End Sub

Public Function BackupLedgerDay(ByVal context As Object, ByVal id As String) As String
    Dim existing As String
    Dim address As Object
    Dim data As Variant
    Dim identifier As String

    RequireSafetyActor context
    Set address = GetLedgerSettings()("Address")(id)
    Select Case LCase$(WriteText(address, "ファイルの役割"))
        Case "master", "branch"
        Case Else
            Err.Raise SAFETY_ERROR, "BackupLedgerDay", "Select a Master or Branch ledger."
    End Select
    existing = FindDailySafetyBackup(context, id)
    If Len(existing) > 0 Then
        BackupLedgerDay = existing
    Else
        identifier = WriteText(context, "OperationId") & "/" & id
        data = ReadUpdateSource(address)
        StoreSafetyBackup context, Array("Daily", identifier, id, address), data
        BackupLedgerDay = identifier
    End If
    On Error GoTo LogFailed
    RecordSafetyAction context, Array("Backup", id, "Verified", BackupLedgerDay)
    Exit Function
LogFailed:
    Err.Raise SAFETY_ERROR, "BackupLedgerDay", "Backup verified, but operation log failed: " & Err.description
End Function

Public Function LoadSafetyBackup(ByVal context As Object, ByVal id As String, ByVal BackupId As String) As Object
    Dim book As Workbook
    Dim entry As Variant
    Dim meta As Variant
    Dim selected As Variant
    Dim result As Object
    Dim reason As String

    On Error GoTo Failed
    Set book = OpenSafetyStore(context, True)
    For Each entry In BackupDirectory(book, context)
        meta = entry(2)
        If StrComp(CStr(meta(1, 2)), BackupId, vbTextCompare) = 0 And _
           StrComp(CStr(meta(1, 3)), id, vbTextCompare) = 0 Then
            If Not IsEmpty(selected) Then Err.Raise SAFETY_ERROR, "LoadSafetyBackup", "Ambiguous backup ID."
            selected = entry
        End If
    Next entry
    If IsEmpty(selected) Then Err.Raise SAFETY_ERROR, "LoadSafetyBackup", "Backup does not exist."
    meta = selected(2)
    Set result = WriteDictionary()
    result.Add "Data", ReadBackupBlock(book, selected)
    result.Add "Sheet", meta(1, 5)
    result.Add "HeaderRow", meta(1, 6)
    result.Add "DataStart", meta(1, 7)
    result.Add "Folder", meta(1, 10)
    result.Add "File", meta(1, 11)
    result.Add "CaseCount", CLng(meta(1, 13))
    CloseFile book
    Set LoadSafetyBackup = result
    Exit Function
Failed:
    reason = Err.description
    RaiseSafetyFailure book, reason
End Function

Public Function PruneSafetyBackups(ByVal context As Object, ByVal id As String) As Long
    Dim book As Workbook
    Dim sheet As Worksheet
    Dim catalog As Collection
    Dim days As Object
    Dim expired As New Collection
    Dim entry As Variant
    Dim meta As Variant
    Dim row As Long
    Dim mode As String
    Dim day As Long
    Dim keep As Boolean
    Dim byDate() As Variant
    Dim matches As Variant
    Dim position As Variant
    Dim data As Variant
    Dim reason As String
    Dim confirmedToday As Boolean

    RequireSafetyActor context
    mode = WriteText(context, "RetentionMode")
    If mode <> "Calendar" And mode <> "CaptureDays" Then
        Err.Raise SAFETY_ERROR, "PruneSafetyBackups", "Specify Calendar or CaptureDays explicitly."
    End If
    On Error GoTo Failed
    Set book = OpenSafetyStore(context, False)
    If SafetyLedgerIsPending(book, context, id) Then
        Err.Raise SAFETY_ERROR, "PruneSafetyBackups", "An unresolved operation protects this ledger's backups."
    End If
    Set catalog = BackupDirectory(book, context)
    Set days = WriteDictionary()
    ReDim byDate(1 To catalog.count + 1, 1 To 2)
    byDate(1, 1) = "Date"
    byDate(1, 2) = "Entry"
    For row = 1 To catalog.count
        entry = catalog(row)
        meta = entry(2)
        If meta(1, 1) = "Daily" And StrComp(CStr(meta(1, 3)), id, vbTextCompare) = 0 Then
            byDate(row + 1, 1) = meta(1, 4)
            byDate(row + 1, 2) = row
        End If
    Next row
    matches = FindRows(byDate, Array(Array("Date", "NOTBLANK", Empty)))
    If IsEmpty(matches) Then Err.Raise SAFETY_ERROR, "PruneSafetyBackups", "No daily backups."
    matches = SortRows(byDate, Array(Array("Date", "DESC", "NUMBER")), matches)
    For Each position In matches
        entry = catalog(byDate(position, 2))
        meta = entry(2)
        day = Int(CDbl(meta(1, 4)))
        data = ReadBackupBlock(book, entry)
        If day = CDbl(Date) Then confirmedToday = True
        If mode = "Calendar" Then
            keep = day >= CDbl(Date) - 4
        Else
            keep = days.Exists(CStr(day)) Or days.count < 5
        End If
        If keep Then
            If Not days.Exists(CStr(day)) Then days.Add CStr(day), True
        Else
            expired.Add Array(entry(0), entry(1), UBound(data, 1) + 1, BACKUP_META + UBound(data, 2))
        End If
    Next position
    If Not confirmedToday Then Err.Raise SAFETY_ERROR, "PruneSafetyBackups", "Verify a new daily backup first."
    For Each entry In expired
        Set sheet = book.Worksheets(CStr(entry(0)))
        sheet.cells(entry(1), 1).Resize(entry(2), entry(3)).ClearContents
    Next entry
    If expired.count > 0 Then
        CloseFile book, True
        Set book = OpenSafetyStore(context, True)
        For Each entry In expired
            Set sheet = SafetySheet(book, context, "Backup", CStr(entry(0)))
            If Application.CountA(sheet.cells(entry(1), 1).Resize(entry(2), entry(3))) <> 0 Then
                Err.Raise SAFETY_ERROR, "PruneSafetyBackups", "Expired backup was not cleared on disk."
            End If
        Next entry
    End If
    CloseFile book
    PruneSafetyBackups = expired.count
    On Error GoTo LogFailed
    RecordSafetyAction context, Array("Retention", id, "Verified", CStr(expired.count))
    Exit Function
Failed:
    reason = Err.description
    RaiseSafetyFailure book, reason
    Exit Function
LogFailed:
    Err.Raise SAFETY_ERROR, "PruneSafetyBackups", "Retention change verified, but operation log failed: " & Err.description
End Function

Public Function FindBackupWriteRange(ByVal book As Workbook, ByVal context As Object, _
                                     ByRef proposed As Variant) As range
    Dim names As Collection
    Dim catalog As Collection
    Dim entry As Variant
    Dim meta As Variant
    Dim sheetName As Variant
    Dim sheet As Worksheet
    Dim slot As range
    Dim first As Long
    Dim limit As Long
    Dim count As Long
    Dim width As Long
    Dim requested As Double

    Set names = BackupSheetNames(context)
    Set catalog = BackupDirectory(book, context)
    For Each entry In catalog
        meta = entry(2)
        If StrComp(CStr(meta(1, 2)), CStr(proposed(1, 2)), vbTextCompare) = 0 Then
            Err.Raise SAFETY_ERROR, "FindBackupWriteRange", "Backup ID already exists."
        End If
        If meta(1, 1) = "Daily" And proposed(1, 1) = "Daily" Then
            If StrComp(CStr(meta(1, 3)), CStr(proposed(1, 3)), vbTextCompare) = 0 And _
               Int(CDbl(meta(1, 4))) = Int(CDbl(proposed(1, 4))) And _
               meta(1, 10) = proposed(1, 10) And meta(1, 11) = proposed(1, 11) Then
                Err.Raise SAFETY_ERROR, "FindBackupWriteRange", "A daily backup already exists. Reopen to verify it."
            End If
        End If
    Next entry

    count = UBound(proposed, 1)
    width = UBound(proposed, 2)
    For Each sheetName In names
        Set sheet = SafetySheet(book, context, "Backup", CStr(sheetName))
        limit = sheet.rows.count
        If context.Exists("BackupRowLimit") Then
            requested = CDbl(context("BackupRowLimit"))
            If requested <> Fix(requested) Or requested < 2 Or requested > limit Then
                Err.Raise SAFETY_ERROR, "FindBackupWriteRange", "Invalid backup sheet row limit."
            End If
            limit = CLng(requested)
        End If
        If width <= sheet.columns.count Then
            first = 2
            For Each entry In catalog
                If StrComp(CStr(entry(0)), sheet.name, vbTextCompare) = 0 Then
                    Set slot = EmptyBackupRange(sheet, Array(first, entry(1) - 1, limit), Array(count, width))
                    If Not slot Is Nothing Then Exit For
                    meta = entry(2)
                    first = CLng(entry(1)) + CLng(meta(1, 8)) + 1
                End If
            Next entry
            If slot Is Nothing Then Set slot = EmptyBackupRange(sheet, Array(first, limit, limit), Array(count, width))
            If Not slot Is Nothing Then
                Set FindBackupWriteRange = slot
                Exit Function
            End If
        End If
    Next sheetName
    Err.Raise SAFETY_ERROR, "FindBackupWriteRange", "Backup capacity is insufficient. Configure another empty backup sheet."
End Function

Private Function EmptyBackupRange(ByVal sheet As Worksheet, ByVal bounds As Variant, _
                                  ByVal dimensions As Variant) As range
    Dim target As range

    If CLng(bounds(0)) + CLng(dimensions(0)) - 1 > CLng(bounds(1)) Then Exit Function
    If CLng(bounds(0)) + CLng(dimensions(0)) - 1 > CLng(bounds(2)) Then Exit Function
    Set target = sheet.cells(bounds(0), 1).Resize(dimensions(0), dimensions(1))
    If Application.CountA(target) = 0 Then Set EmptyBackupRange = target
End Function

Private Function BackupSheetNames(ByVal context As Object) As Collection
    Dim names As New Collection
    Dim seen As Object
    Dim name As Variant
    Dim first As String

    first = WriteText(context, "BackupSheet")
    If Len(first) = 0 Then Err.Raise SAFETY_ERROR, "BackupSheetNames", "Configure the primary backup sheet."
    Set seen = WriteDictionary()
    names.Add first
    seen.Add first, True
    If context.Exists("BackupSheets") Then
        For Each name In context("BackupSheets")
            If Len(Trim$(CStr(name))) = 0 Then Err.Raise SAFETY_ERROR, "BackupSheetNames", "Blank additional backup sheet."
            If seen.Exists(Trim$(CStr(name))) Then Err.Raise SAFETY_ERROR, "BackupSheetNames", "Duplicate backup sheet."
            seen.Add Trim$(CStr(name)), True
            names.Add Trim$(CStr(name))
        Next name
    End If
    Set BackupSheetNames = names
End Function

Private Function BackupDirectory(ByVal book As Workbook, ByVal context As Object) As Collection
    Dim catalog As New Collection
    Dim sheet As Worksheet
    Dim sheetName As Variant
    Dim markers As Variant
    Dim meta As Variant
    Dim row As Long
    Dim tail As Long
    Dim count As Long
    Dim width As Long

    For Each sheetName In BackupSheetNames(context)
        Set sheet = SafetySheet(book, context, "Backup", CStr(sheetName))
        ' UsedRange includes manually hidden rows; the marker scan cannot skip an occupied block.
        With sheet.UsedRange
            tail = .row + .rows.count - 1
        End With
        markers = ReadRange(sheet.cells(1, 1).Resize(tail, 1))
        row = 2
        Do While row <= tail
            Select Case markers(row, 1)
                Case "Daily", "BeforeRestore"
                    meta = ReadRange(sheet.cells(row, 1).Resize(1, BACKUP_META))
                    count = CLng(meta(1, 8))
                    width = CLng(meta(1, 9))
                    If count < 1 Or row + count > tail Or width < 1 Or width > sheet.columns.count - BACKUP_META Then
                        Err.Raise SAFETY_ERROR, "BackupDirectory", "Invalid stored backup size."
                    End If
                    catalog.Add Array(sheet.name, row, meta)
                    row = row + count
                Case Empty, ""
                Case Else
                    Err.Raise SAFETY_ERROR, "BackupDirectory", "Unexpected backup marker at " & sheet.name & " row " & row
            End Select
            row = row + 1
        Loop
    Next sheetName
    Set BackupDirectory = catalog
End Function

Private Function ReadBackupBlock(ByVal book As Workbook, ByVal entry As Variant) As Variant
    Dim sheet As Worksheet
    Dim meta As Variant
    Dim markers As Variant
    Dim count As Long
    Dim width As Long
    Dim values As Variant
    Dim row As Long

    Set sheet = book.Worksheets(CStr(entry(0)))
    meta = entry(2)
    count = CLng(meta(1, 8))
    width = CLng(meta(1, 9))
    markers = ReadRange(sheet.cells(CLng(entry(1)) + 1, 1).Resize(count, 2))
    For row = 1 To count
        If markers(row, 1) <> "Data" Or markers(row, 2) <> meta(1, 2) Then
            Err.Raise SAFETY_ERROR, "ReadBackupBlock", "Backup block is incomplete."
        End If
    Next row
    values = ReadRange(sheet.cells(CLng(entry(1)) + 1, BACKUP_META + 1).Resize(count, width))
    If BackupDigest(values) <> CStr(meta(1, 12)) Then Err.Raise SAFETY_ERROR, "ReadBackupBlock", "Backup integrity check failed."
    ReadBackupBlock = values
End Function


Private Function BackupDigest(ByRef values As Variant) As String
    Const MODULUS As Double = 2147483647#
    Dim row As Long
    Dim column As Long
    Dim index As Long
    Dim value As Variant
    Dim token As String
    Dim checksum As Double

    For row = 1 To UBound(values, 1)
        For column = 1 To UBound(values, 2)
            value = values(row, column)
            If IsError(value) Or IsNull(value) Then Err.Raise SAFETY_ERROR, "BackupDigest", "Data contains an unsupported Excel error."
            If VarType(value) = vbString And Len(CStr(value)) = 0 Then value = Empty
            token = CStr(VarType(value)) & ":" & Len(CStr(value)) & ":" & CStr(value)
            For index = 1 To Len(token)
                checksum = checksum * 31# + (AscW(Mid$(token, index, 1)) And &HFFFF&)
                checksum = checksum - Fix(checksum / MODULUS) * MODULUS
            Next index
        Next column
    Next row
    BackupDigest = CStr(checksum)
End Function


