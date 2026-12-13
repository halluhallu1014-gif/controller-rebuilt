Attribute VB_Name = "LedgerUpdateCommit"
Option Explicit

Private Const COMMIT_ERROR As Long = vbObjectError + 731
Private staleLedgers As Object

Public Function ExecuteLedgerPlan(ByVal settingsBook As Workbook, ByVal plan As Object, _
                                  ByVal policy As Object) As Object
    Dim safety As Object
    Dim result As Object

    If Not policy.Exists("Safety") Then
        Err.Raise SAFETY_ERROR, "ExecuteLedgerPlan", "Supply safety settings before writing a ledger."
    End If
    Set safety = policy("Safety")
    If safety Is Nothing Then Err.Raise SAFETY_ERROR, "ExecuteLedgerPlan", "Safety settings are missing."
    RequireSafetyActor safety
    Set result = ExecuteLedgerPlanCore(settingsBook, plan, policy)
    Set ExecuteLedgerPlan = result
    FinalizeSafetyOperation safety, plan, result
End Function

Private Function ExecuteLedgerPlanCore(ByVal settingsBook As Workbook, ByVal plan As Object, _
                                  ByVal policy As Object) As Object
    Dim result As Object
    Dim targets As Object
    Dim target As Object
    Dim current As Object
    Dim id As Variant
    Dim state As Object
    Dim hasSaved As Boolean
    Dim hasUncertain As Boolean
    Dim hasRefreshFailure As Boolean
    Dim safety As Object
    Dim journalError As String
    Dim hasRestore As Boolean

    Set result = WriteDictionary()
    result.Add "State", "PreflightFailed"
    result.Add "Reason", ""
    result.Add "Cases", plan("Cases")
    Set targets = WriteDictionary()
    result.Add "Targets", targets
    Set ExecuteLedgerPlanCore = result

    On Error GoTo Failed
    If plan("Attempted") Then Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Rebuild the plan before any further attempt."
    plan("Attempted") = True
    If StrComp(WriteText(policy, "Role"), "FullTime", vbTextCompare) <> 0 Then
        Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Only explicitly authorized full-time operators can execute a plan."
    End If
    If Not plan.Exists("TransferField") Then Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Drafts cannot be executed."
    If StrComp(WriteText(policy, "TransferDateField"), plan("TransferField"), vbTextCompare) <> 0 Then
        Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Transfer restriction changed after planning."
    End If
    Set current = GetLedgerSettings()
    If Not (current Is plan("Settings")) Then Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Retained settings changed after planning."
    RequireSameSettings plan("Settings"), LoadLedgerSettings(settingsBook)
    hasRestore = plan.Exists("RestoreId") Or plan.Exists("RecoveryRestore")
    Set safety = policy("Safety")
    If hasRestore Then
        RequireRestoreAdministrator policy
        If plan.Exists("RestoreId") Then
            If WriteText(policy, "RestoreConfirmation") <> plan("RestoreId") Then
                Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Confirm the backup ID before restoring."
            End If
        End If
        If policy.Exists("SelectedCases") Then Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Restore must use the complete approved plan."
    End If
    CollectTargets plan, policy, targets
    If targets.count = 0 Then
        result("State") = "NoChanges"
        Exit Function
    End If

    For Each id In targets.keys
        Set target = targets(id)
        target("State") = "PreflightFailed"
        RequireWritableLedger policy, CStr(id)
        Set current = GetLedger(CStr(id))
        RequireFreshLedger CStr(id), current
        Set state = plan("States")(id)
        If Not (current Is state("Snapshot")) Then Err.Raise COMMIT_ERROR, "ExecuteLedgerPlan", "Ledger was reloaded: " & id
        PrepareTarget plan, target, current
        target("State") = "Ready"
    Next id

    For Each id In targets.keys
        Set target = targets(id)
        If target("HasWrites") Then PrepareWriteBackup safety, target, hasRestore
    Next id
    BeginSafetyJournal safety, plan, targets
    result.Add "JournalStarted", True
    For Each id In targets.keys
        Set target = targets(id)
        If target("HasWrites") Then
            target("State") = "WriteStarted"
            journalError = CheckpointSafetyTarget(safety, target)
            If Len(journalError) > 0 Then
                result.Add "SafetyJournal", journalError
                result("Reason") = journalError
                Exit For
            End If
            SaveTarget plan, target
            journalError = CheckpointSafetyTarget(safety, target)
            If Len(journalError) > 0 Then result.Add "SafetyJournal", journalError
            Select Case target("State")
                Case "Verified"
                    hasSaved = True
                Case "SaveStateUnknown", "SavedUnverified", "SavedVerificationFailed"
                    hasUncertain = True
                    result("Reason") = target("Reason")
                    Exit For
                Case Else
                    result("Reason") = target("Reason")
                    Exit For
            End Select
            If Len(journalError) > 0 Then Exit For
        Else
            target("State") = "CheckedWithoutWrite"
        End If
    Next id
    CloseTargets targets

    For Each id In targets.keys
        Set target = targets(id)
        If target("State") = "Verified" Then
            If Not RefreshSavedLedger(settingsBook, target, plan("Settings")("Fields")) Then hasRefreshFailure = True
        End If
    Next id
    If Len(result("Reason")) > 0 Then
        result("State") = "Failed"
        If hasUncertain Then result("State") = "Uncertain"
        If hasSaved Then result("State") = "PartialSuccess"
    ElseIf Len(journalError) > 0 And HasPendingWrites(targets) Then
        result("State") = "PartialSuccess"
    ElseIf hasRefreshFailure Then
        result("State") = "SavedRefreshFailed"
    Else
        result("State") = "Verified"
    End If
    Exit Function
Failed:
    result("Reason") = Err.source & ": " & Err.description
    If Not target Is Nothing Then target("Reason") = result("Reason")
    CloseTargets targets
End Function

Private Function HasPendingWrites(ByVal targets As Object) As Boolean
    Dim target As Variant

    For Each target In targets.Items
        If target("HasWrites") And target("State") <> "Verified" Then
            HasPendingWrites = True
            Exit Function
        End If
    Next target
End Function

Private Sub PrepareWriteBackup(ByVal context As Object, ByVal target As Object, ByVal isRestore As Boolean)
    Dim kind As String
    Dim id As String
    Dim address As Object
    Dim book As Workbook
    Dim data As Variant
    Dim BackupId As String

    id = target("Identifier")
    kind = "Daily"
    BackupId = WriteText(context, "OperationId") & "/" & id
    If isRestore Then
        kind = "BeforeRestore"
        BackupId = BackupId & "/before"
    Else
        target("BackupId") = FindDailySafetyBackup(context, id)
        If Len(target("BackupId")) > 0 Then Exit Sub
    End If
    Set address = target("Address")
    Set book = target("Book")
    data = ReadLedgerSheet(book.Worksheets(CStr(address("シート名"))), address)
    StoreSafetyBackup context, Array(kind, BackupId, id, address), data
    target("BackupId") = BackupId
    target("BackupCreated") = True
End Sub

Private Sub CollectTargets(ByVal plan As Object, ByVal policy As Object, ByVal targets As Object)
    Dim candidate As Object
    Dim job As Object
    Dim target As Object
    Dim jobs As Collection
    Dim id As String
    Dim selected As Object
    Dim index As Long
    Dim hasSelection As Boolean
    Dim key As Variant
    Dim field As Variant

    hasSelection = policy.Exists("SelectedCases")
    If hasSelection Then
        Set selected = policy("SelectedCases")
        For Each key In selected.keys
            If Not IsNumeric(key) Then Err.Raise COMMIT_ERROR, "CollectTargets", "Invalid selection ordinal."
            If CDbl(key) <> Fix(CDbl(key)) Or CDbl(key) < 1 Or CDbl(key) > plan("Cases").count Then
                Err.Raise COMMIT_ERROR, "CollectTargets", "Invalid selection ordinal."
            End If
        Next key
    End If
    For Each candidate In plan("Cases")
        index = index + 1
        If hasSelection Then
            If Not selected.Exists(CStr(index)) Then GoTo ContinueCase
        End If
        Select Case candidate("State")
            Case "Unchanged"
                ' No destination requires writes.
            Case "Planned"
                For Each job In candidate("Jobs")
                    If job.Exists("IsDelete") Then
                        If job("IsDelete") Then
                            If Not plan.Exists("RestoreId") And Not plan.Exists("RecoveryRestore") Then
                                Err.Raise COMMIT_ERROR, "CollectTargets", "Deletion requires an approved restore plan."
                            End If
                        End If
                    End If
                    If plan.Exists("RestoreId") Or plan.Exists("RecoveryRestore") Then
                        For Each field In job("After").keys
                            RequireRestoreField policy, CStr(field)
                        Next field
                    End If
                    id = job("Identifier")
                    If Not targets.Exists(id) Then
                        Set target = WriteDictionary()
                        Set jobs = New Collection
                        target.Add "Identifier", id
                        target.Add "Jobs", jobs
                        target.Add "State", "NotStarted"
                        target.Add "Reason", ""
                        target.Add "Cache", "Unchanged"
                        target.Add "OpenCount", 0&
                        target.Add "CloseCount", 0&
                        target.Add "SaveCount", 0&
                        target.Add "SaveOutcome", "NotAttempted"
                        target.Add "HasWrites", False
                        targets.Add id, target
                    End If
                    Set target = targets(id)
                    target("Jobs").Add job
                    If job("After").count > 0 Then target("HasWrites") = True
                Next job
            Case Else
                Err.Raise COMMIT_ERROR, "CollectTargets", "Resolve or explicitly exclude case " & index & ": " & candidate("Reason")
        End Select
ContinueCase:
    Next candidate
End Sub

Private Sub PrepareTarget(ByVal plan As Object, ByVal target As Object, ByVal previous As Object)
    Dim book As Workbook
    Dim address As Object
    Dim started As Double

    started = Timer
    Set address = plan("Settings")("Address")(target("Identifier"))
    Set book = OpenUpdateLedger(address, Not CBool(target("HasWrites")))
    target.Add "Book", book
    target.Add "Address", address
    target("OpenCount") = target("OpenCount") + 1&
    ValidateOpenTarget plan, target, previous
    target("PreflightSeconds") = UpdateElapsed(started)
End Sub

Private Sub ValidateOpenTarget(ByVal plan As Object, ByVal target As Object, ByVal previous As Object)
    Dim book As Workbook
    Dim sheet As Worksheet
    Dim address As Object
    Dim snapshot As Object
    Dim data As Variant
    Dim job As Object
    Dim patches As Object
    Dim row As Long
    Dim nextRow As Long
    Dim firstDataRow As Long
    Dim count As Long
    Dim removed As Long

    Set book = target("Book")
    Set address = target("Address")
    Set sheet = book.Worksheets(CStr(address("シート名")))
    If target("HasWrites") And (book.ReadOnly Or sheet.ProtectContents) Then
        Err.Raise COMMIT_ERROR, "ValidateOpenTarget", "Destination is read-only or protected."
    End If

    firstDataRow = CLng(address("データ開始行"))
    data = ReadLedgerSheet(sheet, address)
    Set snapshot = BuildLedgerSnapshot(data, address, plan("Settings")("KeyHeaders"))
    If Not RecordMatches(previous("Columns"), snapshot("Columns")) Then
        Err.Raise COMMIT_ERROR, "PrepareTarget", "Destination headers changed after planning."
    End If
    target("InitialCount") = IndexedCaseCount(snapshot)
    nextRow = CLng(snapshot("SheetRowOffset")) + UBound(data, 1) + 1
    If nextRow < firstDataRow Then nextRow = firstDataRow
    Set patches = WriteDictionary()

    For Each job In target("Jobs")
        row = UniqueCaseRow(snapshot, job("Key"))
        If job.Exists("MustBeAbsent") Then
            If row <> 0 Then Err.Raise COMMIT_ERROR, "ValidateOpenTarget", "A recovered deletion reappeared."
            GoTo NextJob
        End If
        If job("IsNew") Then
            If row <> 0 Then Err.Raise COMMIT_ERROR, "PrepareTarget", "Registration key already exists: " & job("Key")
            PlanCellPatches plan("Settings")("Fields"), patches, Array(snapshot("Columns"), job("After"), nextRow)
            nextRow = nextRow + 1
            count = count + 1
        Else
            If row = 0 Then Err.Raise COMMIT_ERROR, "PrepareTarget", "Target case disappeared: " & job("Key")
            ValidateLiveCase plan, job, Array(snapshot("Columns"), row), data
            If job.Exists("IsDelete") Then
                If job("IsDelete") Then removed = removed + 1
            End If
            PlanCellPatches plan("Settings")("Fields"), patches, _
                            Array(snapshot("Columns"), job("After"), row + CLng(snapshot("SheetRowOffset")))
        End If
NextJob:
    Next job
    target("Added") = count
    target("Removed") = removed
    Set target("Patches") = BuildPatchRanges(sheet, patches, firstDataRow)
End Sub

Private Sub ValidateLiveCase(ByVal plan As Object, ByVal job As Object, ByVal location As Variant, ByRef data As Variant)
    Dim fields As Object
    Dim headers As Object
    Dim previous As Object
    Dim live As Object
    Dim id As Variant
    Dim row As Long

    Set fields = plan("Settings")("Fields")
    Set headers = location(0)
    row = location(1)
    CheckTransfer data(row, RequiredColumn(headers, fields, plan("TransferField")))
    If StrComp(NormalizeText(data(row, RequiredColumn(headers, fields, "OfficeName"))), job("Office"), vbTextCompare) <> 0 Then
        Err.Raise COMMIT_ERROR, "ValidateLiveCase", "Office changed before writing."
    End If
    Set previous = job("Before")
    Set live = WriteDictionary()
    For Each id In previous.keys
        live.Add id, NormalizedWriteValue(fields(id), data(row, RequiredColumn(headers, fields, CStr(id))))
    Next id
    If Not IsEmpty(FindChanges(previous, live)) Then
        Err.Raise COMMIT_ERROR, "ValidateLiveCase", "Concurrent change in an intended field: " & job("Key")
    End If
End Sub

Private Sub PlanCellPatches(ByVal fields As Object, ByVal patches As Object, ByVal destination As Variant)
    Dim columns As Object
    Dim values As Object
    Dim cells As Object
    Dim field As Variant
    Dim column As String
    Dim row As String

    Set columns = destination(0)
    Set values = destination(1)
    row = CStr(destination(2))
    For Each field In values.keys
        column = CStr(RequiredColumn(columns, fields, CStr(field)))
        If Not patches.Exists(column) Then patches.Add column, WriteDictionary()
        Set cells = patches(column)
        cells.Add row, values(field)
    Next field
End Sub

Private Function BuildPatchRanges(ByVal sheet As Worksheet, ByVal patches As Object, _
                                    ByVal firstDataRow As Long) As Collection
    Dim result As New Collection
    Dim column As Variant
    Dim cells As Object
    Dim rows As Variant
    Dim index As Long
    Dim start As Long
    Dim finish As Long
    Dim row As Long
    Dim values() As Variant
    Dim target As range
    Dim value As Variant
    Dim state As Variant

    For Each column In patches.keys
        Set cells = patches(column)
        rows = cells.keys
        index = 0
        Do While index <= UBound(rows)
            start = index
            finish = start
            Do While finish < UBound(rows)
                If CLng(rows(finish + 1)) <> CLng(rows(finish)) + 1 Then Exit Do
                finish = finish + 1
            Loop
            row = CLng(rows(start))
            If row < firstDataRow Or CLng(rows(finish)) > sheet.rows.count Then
                Err.Raise COMMIT_ERROR, "BuildPatchRanges", "Write range exceeds the data area."
            End If
            Set target = sheet.cells(row, CLng(column)).Resize(finish - start + 1, 1)
            state = target.MergeCells
            If IsNull(state) Then Err.Raise COMMIT_ERROR, "BuildPatchRanges", "Merged write cells."
            If state Then Err.Raise COMMIT_ERROR, "BuildPatchRanges", "Merged write cells."
            state = target.HasFormula
            If IsNull(state) Then Err.Raise COMMIT_ERROR, "BuildPatchRanges", "Formula in write range."
            If state Then Err.Raise COMMIT_ERROR, "BuildPatchRanges", "Formula in write range."
            ReDim values(1 To finish - start + 1, 1 To 1)
            For index = start To finish
                value = cells(rows(index))
                values(index - start + 1, 1) = value
            Next index
            result.Add Array(target, values)
        Loop
    Next column
    Set BuildPatchRanges = result
End Function

Private Sub SaveTarget(ByVal plan As Object, ByVal target As Object)
    Dim book As Workbook
    Dim patch As Variant
    Dim range As range
    Dim expected As Variant
    Dim values As Variant
    Dim actual As Variant
    Dim row As Long
    Dim started As Double

    Set book = target("Book")
    On Error GoTo Failed
    target("State") = "PreflightFailed"
    started = Timer
    ValidateOpenTarget plan, target, GetLedger(target("Identifier"))
    target("RecheckSeconds") = UpdateElapsed(started)
    target("State") = "WriteFailed"
    started = Timer
    For Each patch In target("Patches")
        Set range = patch(0)
        expected = patch(1)
        values = expected
        For row = 1 To UBound(values, 1)
            values(row, 1) = ExcelWriteLiteral(values(row, 1))
        Next row
        WriteRange range, values
        actual = ReadRange(range)
        For row = 1 To UBound(actual, 1)
            If Not ScalarMatches(expected(row, 1), actual(row, 1)) Then
                Err.Raise COMMIT_ERROR, "SaveTarget", "Value mismatch immediately after writing."
            End If
        Next row
    Next patch
    target("WriteSeconds") = UpdateElapsed(started)

    MarkLedgerStale target("Identifier"), GetLedger(target("Identifier"))
    target("Cache") = "NeedsReload"
    target("State") = "SaveStateUnknown"
    target("SaveCount") = target("SaveCount") + 1&
    started = Timer
    CloseFile book, True
    target("SaveSeconds") = UpdateElapsed(started)
    target("SaveOutcome") = "Saved"
    target("State") = "SavedUnverified"
    RequireFileClosed target("Book")
    Set target("Book") = Nothing
    target("CloseCount") = target("CloseCount") + 1&

    target("State") = "SavedVerificationFailed"
    started = Timer
    VerifySavedTarget plan, target
    target("VerifySeconds") = UpdateElapsed(started)
    target("State") = "Verified"
    Exit Sub
Failed:
    target("Reason") = Err.source & ": " & Err.description
    If target("State") = "SaveStateUnknown" Then target("SaveOutcome") = "FailedOrUnconfirmed"
    CloseTarget target
End Sub

Private Sub VerifySavedTarget(ByVal plan As Object, ByVal target As Object)
    Dim book As Workbook
    Dim sheet As Worksheet
    Dim snapshot As Object
    Dim data As Variant

    Set book = OpenUpdateLedger(target("Address"), True)
    Set target("Book") = book
    target("OpenCount") = target("OpenCount") + 1&
    Set sheet = book.Worksheets(CStr(target("Address")("シート名")))
    data = ReadLedgerSheet(sheet, target("Address"))
    Set snapshot = BuildLedgerSnapshot(data, target("Address"), plan("Settings")("KeyHeaders"))
    VerifySnapshotJobs target, snapshot, plan("Settings")("Fields")
    CloseFile book
    RequireFileClosed target("Book")
    Set target("Book") = Nothing
    target("CloseCount") = target("CloseCount") + 1&
End Sub

Private Sub VerifySnapshotJobs(ByVal target As Object, ByVal snapshot As Object, ByVal fields As Object)
    Dim data As Variant
    Dim job As Object
    Dim id As Variant
    Dim expected As Object
    Dim actual As Object
    Dim row As Long
    Dim count As Long

    count = IndexedCaseCount(snapshot)
    If count <> CLng(target("InitialCount")) + CLng(target("Added")) - CLng(target("Removed")) Then
        Err.Raise COMMIT_ERROR, "VerifySnapshotJobs", "Case count differs. Expected " & _
                  (CLng(target("InitialCount")) + CLng(target("Added")) - CLng(target("Removed"))) & ", found " & count
    End If
    data = snapshot("Data")
    For Each job In target("Jobs")
        row = UniqueCaseRow(snapshot, job("Key"))
        If job.Exists("MustBeAbsent") Then
            If row <> 0 Then Err.Raise COMMIT_ERROR, "VerifySnapshotJobs", "Deleted case reappeared."
            GoTo NextJob
        End If
        If job.Exists("IsDelete") Then
            If job("IsDelete") Then
                If row <> 0 Then Err.Raise COMMIT_ERROR, "VerifySnapshotJobs", "Deleted case still exists."
                GoTo NextJob
            End If
        End If
        If row = 0 Then Err.Raise COMMIT_ERROR, "VerifySnapshotJobs", "Saved case is missing."
        Set expected = job("After")
        Set actual = WriteDictionary()
        For Each id In expected.keys
            actual.Add id, data(row, RequiredColumn(snapshot("Columns"), fields, CStr(id)))
        Next id
        If Not IsEmpty(FindChanges(expected, actual)) Then
            Err.Raise COMMIT_ERROR, "VerifySnapshotJobs", "Saved values differ from the plan."
        End If
NextJob:
    Next job
End Sub



Public Function ReadUpdateSource(ByVal address As Object) As Variant
    Dim book As Workbook
    Dim errorNumber As Long
    Dim errorSource As String
    Dim description As String

    On Error GoTo Failed
    Set book = OpenUpdateLedger(address, True)
    If Not book.ReadOnly Then Err.Raise COMMIT_ERROR, "ReadUpdateSource", "Source did not open read-only."
    ReadUpdateSource = ReadLedgerSheet(book.Worksheets(CStr(address("シート名"))), address)
    CloseFile book
    Exit Function
Failed:
    errorNumber = Err.number
    errorSource = Err.source
    description = Err.description
    Err.Clear
    On Error Resume Next
    CloseFile book
    If Err.number <> 0 Then description = description & " / Close: " & Err.description
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, description
End Function


Private Function OpenUpdateLedger(ByVal address As Object, ByVal isReadOnly As Boolean) As Workbook
    Dim previousEvents As Boolean
    Dim security As MsoAutomationSecurity
    Dim errorNumber As Long
    Dim source As String
    Dim description As String

    If Not isReadOnly Then
        Select Case LCase$(Trim$(CStr(address("ファイル名"))))
            Case "controller02.xlsm", "controller03.xlsm"
                Err.Raise COMMIT_ERROR, "OpenUpdateLedger", "The original settings books cannot be write targets."
        End Select
    End If
    previousEvents = Application.EnableEvents
    security = Application.AutomationSecurity
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set OpenUpdateLedger = OpenFile(CStr(address("フォルダURL")), CStr(address("ファイル名")), isReadOnly)
Restore:
    Application.AutomationSecurity = security
    Application.EnableEvents = previousEvents
    If errorNumber <> 0 Then
        On Error GoTo 0
        Err.Raise errorNumber, source, description
    End If
    Exit Function
Failed:
    errorNumber = Err.number
    source = Err.source
    description = Err.description
    Resume Restore
End Function

Private Sub RequireSameSettings(ByVal before As Object, ByVal current As Object)
    Dim name As Variant
    Dim previousRows As Object
    Dim latestRows As Object
    Dim id As Variant

    For Each name In Array("Address", "Fields", "Operations")
        Set previousRows = before(name)
        Set latestRows = current(name)
        If previousRows.count <> latestRows.count Then GoTo Changed
        For Each id In previousRows.keys
            If Not latestRows.Exists(id) Then GoTo Changed
            If Not RecordMatches(previousRows(id), latestRows(id)) Then GoTo Changed
        Next id
    Next name
    Exit Sub
Changed:
    Err.Raise COMMIT_ERROR, "RequireSameSettings", "Settings changed: " & name
End Sub

Private Function RecordMatches(ByVal before As Object, ByVal after As Object) As Boolean
    Dim id As Variant

    If before.count <> after.count Then Exit Function
    For Each id In before.keys
        If Not after.Exists(id) Then Exit Function
    Next id
    RecordMatches = IsEmpty(FindChanges(before, after))
End Function

Private Function RequiredColumn(ByVal columns As Object, ByVal fields As Object, ByVal id As String) As Long
    Dim header As String
    header = FieldHeader(fields, id)
    If Not columns.Exists(header) Then Err.Raise COMMIT_ERROR, "RequiredColumn", "Missing header: " & header
    RequiredColumn = columns(header)
End Function

Private Function IndexedCaseCount(ByVal snapshot As Object) As Long
    Dim index As Object
    Dim key As Variant
    Dim hits As Collection

    Set index = snapshot("RowsByKey")
    For Each key In index.keys
        Set hits = index(key)
        IndexedCaseCount = IndexedCaseCount + hits.count
    Next key
End Function

Private Function ExcelWriteLiteral(ByVal value As Variant) As Variant
    If VarType(value) = vbString Then
        If Len(value) > 0 Then ExcelWriteLiteral = "'" & value
    Else
        ExcelWriteLiteral = value
    End If
End Function

Private Function ScalarMatches(ByVal expected As Variant, ByVal actual As Variant) As Boolean
    If IsError(expected) Or IsError(actual) Then Exit Function
    If IsEmpty(expected) Then
        ScalarMatches = IsEmpty(actual)
    ElseIf VarType(expected) = vbString Or VarType(expected) = vbBoolean Then
        If VarType(expected) = VarType(actual) Then ScalarMatches = (expected = actual)
    ElseIf IsNumeric(expected) And IsNumeric(actual) Then
        If VarType(actual) <> vbString Then ScalarMatches = (CDbl(expected) = CDbl(actual))
    End If
End Function

Private Sub RequireFileClosed(ByVal closedBook As Workbook)
    Dim openBook As Workbook

    For Each openBook In Application.Workbooks
        If openBook Is closedBook Then Err.Raise COMMIT_ERROR, "RequireFileClosed", "Workbook close was cancelled."
    Next openBook
End Sub

Private Sub CloseTargets(ByVal targets As Object)
    Dim id As Variant
    Dim target As Object

    For Each id In targets.keys
        Set target = targets(id)
        CloseTarget target
        If target.Exists("Patches") Then target.Remove "Patches"
        If target.Exists("Sheet") Then target.Remove "Sheet"
        If target.Exists("Book") Then target.Remove "Book"
        If target("State") = "Ready" Then target("State") = "NotStarted"
    Next id
End Sub

Private Sub CloseTarget(ByVal target As Object)
    Dim book As Workbook

    On Error GoTo Failed
    If Not target.Exists("Book") Then Exit Sub
    Set book = target("Book")
    If book Is Nothing Then Exit Sub
    CloseFile book
    RequireFileClosed target("Book")
    Set target("Book") = Nothing
    target("CloseCount") = target("CloseCount") + 1&
    Exit Sub
Failed:
    target("Reason") = target("Reason") & " / Close: " & Err.description
    If target("State") = "Verified" Or target("State") = "CheckedWithoutWrite" Then target("State") = "CloseFailed"
End Sub

Private Sub MarkLedgerStale(ByVal id As String, ByVal snapshot As Object)
    If staleLedgers Is Nothing Then Set staleLedgers = WriteDictionary()
    If staleLedgers.Exists(id) Then staleLedgers.Remove id
    staleLedgers.Add id, snapshot
End Sub

Private Sub RequireFreshLedger(ByVal id As String, ByVal snapshot As Object)
    Dim stale As Object

    If staleLedgers Is Nothing Then Exit Sub
    If Not staleLedgers.Exists(id) Then Exit Sub
    Set stale = staleLedgers(id)
    If stale Is snapshot Then
        Err.Raise COMMIT_ERROR, "RequireFreshLedger", "Reconcile and reload this ledger before another write: " & id
    End If
    staleLedgers.Remove id
End Sub

Private Function RefreshSavedLedger(ByVal settingsBook As Workbook, ByVal target As Object, ByVal fields As Object) As Boolean
    Dim id As String
    Dim current As Object
    Dim started As Double

    started = Timer
    id = target("Identifier")
    On Error GoTo Failed
    ReloadLedgers settingsBook, id
    target.Add "RefreshOpenCount", 1&
    Set current = GetLedger(id)
    MarkLedgerStale id, current
    VerifySnapshotJobs target, current, fields
    If Not staleLedgers Is Nothing Then
        If staleLedgers.Exists(id) Then staleLedgers.Remove id
    End If
    target("Cache") = "Refreshed"
    target("RefreshSeconds") = UpdateElapsed(started)
    RefreshSavedLedger = True
    Exit Function
Failed:
    target("Cache") = "RefreshFailed"
    target("Reason") = Err.source & ": " & Err.description
End Function

Private Function UpdateElapsed(ByVal started As Double) As Double
    UpdateElapsed = Timer - started
    If UpdateElapsed < 0 Then UpdateElapsed = UpdateElapsed + 86400#
End Function

Public Sub SaveLedgerDraft(ByVal sheet As Worksheet, ByVal submissionId As String, ByVal candidate As Object)
    Dim book As Workbook
    Dim existing As Variant
    Dim source As Object
    Dim field As Variant
    Dim row As Long
    Dim start As Long
    Dim values() As Variant
    Dim target As range
    Dim actual As Object
    Dim hasSaveAttempt As Boolean
    Dim errorNumber As Long
    Dim description As String

    submissionId = Trim$(submissionId)
    If Len(submissionId) = 0 Or candidate("State") <> "Draft" Then
        Err.Raise COMMIT_ERROR, "SaveLedgerDraft", "Supply a validated part-time draft and a submission ID."
    End If
    Set book = sheet.parent
    Select Case LCase$(book.name)
        Case "controller02.xlsm", "controller03.xlsm"
            Err.Raise COMMIT_ERROR, "SaveLedgerDraft", "Use a dedicated operation workbook."
    End Select
    If StrComp(sheet.name, "LedgerDrafts", vbTextCompare) <> 0 Or book.ReadOnly Or _
       Len(book.path) = 0 Or Not book.saved Or sheet.ProtectContents Then
        Err.Raise COMMIT_ERROR, "SaveLedgerDraft", "Use a saved, writable LedgerDrafts sheet in the operation workbook."
    End If
    existing = DraftRows(sheet)
    Set actual = ReadLedgerDraft(sheet, submissionId)
    If actual.count > 0 Then Err.Raise COMMIT_ERROR, "SaveLedgerDraft", "Submission ID already exists."
    Set source = candidate("Values")
    row = 0
    If IsEmpty(existing) Then row = 1
    start = 1
    If Not IsEmpty(existing) Then start = UBound(existing, 1) + 1
    ReDim values(1 To source.count + row, 1 To 3)
    If row = 1 Then
        values(1, 1) = "SubmissionId"
        values(1, 2) = "FieldId"
        values(1, 3) = "Value"
    End If
    For Each field In source.keys
        row = row + 1
        values(row, 1) = ExcelWriteLiteral(submissionId)
        values(row, 2) = ExcelWriteLiteral(CStr(field))
        values(row, 3) = ExcelWriteLiteral(source(field))
    Next field
    Set target = sheet.cells(start, 1).Resize(row, 3)
    If Application.CountA(target) > 0 Then Err.Raise COMMIT_ERROR, "SaveLedgerDraft", "Draft destination is not empty."
    On Error GoTo Failed
    WriteRange target, values
    Set actual = ReadLedgerDraft(sheet, submissionId)
    If Not RecordMatches(source, actual) Then Err.Raise COMMIT_ERROR, "SaveLedgerDraft", "Draft values differ."
    hasSaveAttempt = True
    book.Save
    If Not book.saved Then Err.Raise COMMIT_ERROR, "SaveLedgerDraft", "Draft save was not confirmed."
    Exit Sub
Failed:
    errorNumber = Err.number
    description = Err.description
    If hasSaveAttempt Then description = description & " / On-disk draft state is unverified; no retry attempted."
    On Error Resume Next
    target.ClearContents
    If Err.number <> 0 Then description = description & " / Could not clear uncommitted draft cells: " & Err.description
    On Error GoTo 0
    Err.Raise errorNumber, "SaveLedgerDraft", description
End Sub

Public Function ReadLedgerDraft(ByVal sheet As Worksheet, ByVal submissionId As String) As Object
    Dim result As Object
    Dim entries As Variant
    Dim hits As Variant
    Dim row As Variant

    Set result = WriteDictionary()
    entries = DraftRows(sheet)
    If Not IsEmpty(entries) Then
        hits = FindRows(entries, Array(Array("SubmissionId", "EQ", Trim$(submissionId))))
        If Not IsEmpty(hits) Then
            For Each row In hits
                result.Add CStr(entries(row, 2)), entries(row, 3)
            Next row
        End If
    End If
    Set ReadLedgerDraft = result
End Function

Private Function DraftRows(ByVal sheet As Worksheet) As Variant
    Dim table As Variant

    If Application.CountA(sheet.UsedRange) = 0 Then Exit Function
    table = ReadTable(sheet.parent, sheet.name, "A1")
    If UBound(table, 2) <> 3 Then Err.Raise COMMIT_ERROR, "DraftRows", "Invalid draft columns."
    If table(1, 1) <> "SubmissionId" Or table(1, 2) <> "FieldId" Or table(1, 3) <> "Value" Then
        Err.Raise COMMIT_ERROR, "DraftRows", "Invalid draft headers."
    End If
    DraftRows = table
End Function


