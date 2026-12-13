Attribute VB_Name = "LedgerSafetyRecovery"
Option Explicit

Public Function PlanLedgerRestore(ByVal policy As Object, ByVal id As String, ByVal BackupId As String) As Object
    Dim backup As Object
    Dim plan As Object
    Dim settings As Object
    Dim address As Object
    Dim live As Object
    Dim saved As Object
    Dim currentData As Variant
    Dim savedData As Variant
    Dim mapping As Object
    Dim context As Object
    Dim field As Variant
    Dim key As Variant
    Dim savedKeys As Object
    Dim liveKeys As Object
    Dim row As Long
    Dim position As Long
    Dim before As Object
    Dim after As Object
    Dim job As Object
    Dim changes As Variant

    Set context = policy("Safety")
    RequireRestoreAdministrator policy
    RequireWritableLedger policy, id
    Set plan = NewSafetyPlan(policy, "Restore")
    plan.Add "RestoreId", BackupId
    Set settings = plan("Settings")
    Set address = settings("Address")(id)
    Set backup = LoadSafetyBackup(context, id, BackupId)
    If backup("Sheet") <> address("シート名") Or backup("HeaderRow") <> CLng(address("見出し行")) Or _
        backup("DataStart") <> CLng(address("データ開始行")) Or backup("Folder") <> address("フォルダURL") Or _
        backup("File") <> address("ファイル名") Then
        Err.Raise SAFETY_ERROR, "PlanLedgerRestore", "Backup identity does not match the current ledger."
    End If
    savedData = backup("Data")
    currentData = ReadUpdateSource(address)
    Set live = BuildLedgerSnapshot(currentData, address, settings("KeyHeaders"))
    Set saved = BuildLedgerSnapshot(savedData, address, settings("KeyHeaders"))
    Set mapping = RestoreColumns(plan, live, saved)
    If mapping.count <> UBound(savedData, 2) Or mapping.count <> UBound(currentData, 2) Then
        Err.Raise SAFETY_ERROR, "PlanLedgerRestore", "Unnamed ledger columns require review."
    End If
    Set savedKeys = saved("RowsByKey")
    Set liveKeys = live("RowsByKey")
    If savedKeys.count <> backup("CaseCount") Then
        Err.Raise SAFETY_ERROR, "PlanLedgerRestore", "Backup case count differs or contains duplicate cases."
    End If
    For Each key In savedKeys.keys
        row = UniqueCaseRow(saved, CStr(key))
        position = UniqueCaseRow(live, CStr(key))
        Set after = ValuesAt(savedData, row, mapping, settings("Fields"))
        Set before = WriteDictionary()
        If position > 0 Then Set before = ValuesAt(currentData, position, mapping, settings("Fields"))
        Set job = RestoreJob(plan, Array(id, key, position = 0, False), before, after)
        If Not job Is Nothing Then AddSafetyCase plan, job
    Next key
    For Each key In liveKeys.keys
        If Not savedKeys.Exists(key) Then
            row = UniqueCaseRow(live, CStr(key))
            Set before = ValuesAt(currentData, row, mapping, settings("Fields"))
            Set after = WriteDictionary()
            For Each field In before.keys
                after.Add field, Empty
            Next field
            Set job = RestoreJob(plan, Array(id, key, False, True), before, after)
            AddSafetyCase plan, job
        End If
    Next key
    Set PlanLedgerRestore = plan
End Function

Private Function RestoreColumns(ByVal plan As Object, ByVal live As Object, ByVal saved As Object) As Object
    Dim fields As Object
    Dim mapped As Object
    Dim assigned As Object
    Dim left As Object
    Dim right As Object
    Dim id As Variant
    Dim heading As String

    Set fields = plan("Settings")("Fields")
    Set left = live("Columns")
    Set right = saved("Columns")
    If left.count <> right.count Then Err.Raise SAFETY_ERROR, "RestoreColumns", "Ledger and backup headers differ."
    If Not IsEmpty(FindChanges(left, right)) Then Err.Raise SAFETY_ERROR, "RestoreColumns", "Ledger and backup headers differ."
    Set mapped = WriteDictionary()
    Set assigned = WriteDictionary()
    For Each id In fields.keys
        heading = FieldHeader(fields, CStr(id))
        If left.Exists(heading) Then
            If assigned.Exists(heading) Then Err.Raise SAFETY_ERROR, "RestoreColumns", "Ambiguous restore heading: " & heading
            assigned.Add heading, True
            mapped.Add id, left(heading)
        End If
    Next id
    If mapped.count <> left.count Then Err.Raise SAFETY_ERROR, "RestoreColumns", "Unmapped columns require review."
    If Not mapped.Exists(plan("TransferField")) Or Not mapped.Exists("OfficeName") Then
        Err.Raise SAFETY_ERROR, "RestoreColumns", "Missing update restriction columns."
    End If
    Set RestoreColumns = mapped
End Function

Private Function ValuesAt(ByRef data As Variant, ByVal row As Long, _
                          ByVal columns As Object, ByVal fields As Object) As Object
    Dim id As Variant
    Set ValuesAt = WriteDictionary()
    For Each id In columns.keys
        ValuesAt.Add id, NormalizedWriteValue(fields(id), data(row, columns(id)))
    Next id
End Function

Private Function RestoreJob(ByVal plan As Object, ByVal detail As Variant, _
                            ByVal before As Object, ByVal after As Object) As Object
    Dim previous As Object
    Dim intended As Object
    Dim values As Object
    Dim changes As Variant
    Dim row As Long
    Dim field As Variant
    Dim job As Object
    Dim id As String
    Dim office As String

    Set previous = WriteDictionary()
    Set intended = WriteDictionary()
    If detail(2) Then
        Set values = after
        Set intended = after
        CheckTransfer after(plan("TransferField"))
    Else
        Set values = before
        If detail(3) Then
            Set previous = before
            Set intended = after
        Else
            If StrComp(NormalizeText(before("OfficeName")), NormalizeText(after("OfficeName")), vbTextCompare) <> 0 Then
                Err.Raise SAFETY_ERROR, "RestoreJob", "Office transfer requires separate review."
            End If
            changes = FindChanges(before, after)
            If IsEmpty(changes) Then Exit Function
            For row = 1 To UBound(changes, 1)
                id = changes(row, 1)
                Select Case LCase$(id)
                    Case "commonnumber", "branchnumber"
                        ' Preserve the representation of an existing identity.
                    Case Else
                        previous.Add id, changes(row, 2)
                        intended.Add id, changes(row, 3)
                End Select
            Next row
            If intended.count = 0 Then Exit Function
        End If
    End If
    If Not CBool(detail(2)) Then CheckTransfer before(plan("TransferField"))
    office = NormalizeText(values("OfficeName"))
    If StrComp(plan("Settings")("Address")(detail(0))("ファイルの役割"), "Branch", vbTextCompare) = 0 Then
        If StrComp(LedgerBranchIdentifier(plan("Settings")("Address"), office), detail(0), vbTextCompare) <> 0 Then
            Err.Raise SAFETY_ERROR, "RestoreJob", "Restore data belongs to another branch."
        End If
    End If
    For Each field In intended.keys
        RequireRestoreField plan("Policy"), CStr(field)
    Next field
    Set job = NewSafetyJob(detail, Array(values("CommonNumber"), values("BranchNumber"), office, 0&))
    Set job("Before") = previous
    Set job("After") = intended
    Set RestoreJob = job
End Function

Public Sub RequireRestoreAdministrator(ByVal policy As Object)
    If Not policy.Exists("CanRestore") Then Err.Raise SAFETY_ERROR, "RequireRestoreAdministrator", "Restore approval is required."
    If Not CBool(policy("CanRestore")) Then Err.Raise SAFETY_ERROR, "RequireRestoreAdministrator", "Restore approval is required."
End Sub

Public Sub RequireRestoreField(ByVal policy As Object, ByVal id As String)
    Dim allowed As Object

    Select Case LCase$(id)
        Case "commonnumber", "branchnumber", "officename"
            Exit Sub
    End Select
    If Not policy.Exists("RestoreFields") Then Err.Raise SAFETY_ERROR, "RequireRestoreField", "Approve the restore fields explicitly."
    Set allowed = policy("RestoreFields")
    If Not allowed.Exists(id) Then Err.Raise SAFETY_ERROR, "RequireRestoreField", "Restore field is not approved: " & id
    If Not CBool(allowed(id)) Then Err.Raise SAFETY_ERROR, "RequireRestoreField", "Restore field is not approved: " & id
End Sub

Private Function NewSafetyPlan(ByVal policy As Object, ByVal operation As String) As Object
    Dim result As Object
    Dim cases As New Collection
    Dim settings As Object
    Dim transfer As String

    Set settings = GetLedgerSettings()
    transfer = WriteText(policy, "TransferDateField")
    If Len(transfer) = 0 Then Err.Raise SAFETY_ERROR, "NewSafetyPlan", "Transfer-date setting is required."
    If Not settings("Fields").Exists(transfer) Then Err.Raise SAFETY_ERROR, "NewSafetyPlan", "Unknown transfer-date field."
    If StrComp(WriteText(settings("Fields")(transfer), "データ変換種別"), "Date", vbTextCompare) <> 0 Then
        Err.Raise SAFETY_ERROR, "NewSafetyPlan", "Transfer-date field must have Date conversion."
    End If
    Set result = WriteDictionary()
    result.Add "Cases", cases
    result.Add "States", WriteDictionary()
    result.Add "Policy", policy
    result.Add "Settings", settings
    result.Add "TransferField", transfer
    result.Add "Operation", operation
    result.Add "Attempted", False
    Set NewSafetyPlan = result
End Function

Private Function NewSafetyJob(ByVal detail As Variant, ByVal identity As Variant) As Object
    Dim job As Object

    Set job = WriteDictionary()
    job.Add "Identifier", detail(0)
    job.Add "Key", detail(1)
    job.Add "IsNew", detail(2)
    job.Add "IsDelete", detail(3)
    job.Add "CommonNumber", identity(0)
    job.Add "BranchNumber", identity(1)
    job.Add "Office", identity(2)
    job.Add "SourceRow", identity(3)
    job.Add "Before", WriteDictionary()
    job.Add "After", WriteDictionary()
    If LedgerCaseKey(identity(0), identity(1)) <> detail(1) Then
        Err.Raise SAFETY_ERROR, "NewSafetyJob", "Stored case key does not match its identifiers."
    End If
    Set NewSafetyJob = job
End Function

Private Sub AddSafetyCase(ByVal plan As Object, ByVal job As Object)
    Dim candidate As Object
    Dim state As Object
    Dim jobs As New Collection
    Dim id As String

    id = job("Identifier")
    If Not plan("States").Exists(id) Then
        Set state = WriteDictionary()
        state.Add "Snapshot", GetLedger(id)
        plan("States").Add id, state
    End If
    Set candidate = WriteDictionary()
    candidate.Add "State", "Planned"
    candidate.Add "Reason", ""
    jobs.Add job
    candidate.Add "Jobs", jobs
    plan("Cases").Add candidate
End Sub

Public Function InspectSafetyRecovery(ByVal context As Object, ByVal operationId As String) As Object
    Dim book As Workbook
    Dim records As Variant
    Dim jobs As Object
    Dim sources As Object
    Dim result As Object
    Dim findings As New Collection
    Dim job As Object
    Dim entry As Object
    Dim logInfo As Variant, backupIds As Object, recordedState As String
    Dim planSettings As Object
    Dim reason As String
    Dim row As Long
    Dim operation As String
    Dim transfer As String
    Dim complete As Boolean
    Dim key As Variant

    RequireSafetyActor context
    Set jobs = WriteDictionary()
    Set backupIds = WriteDictionary()
    Set sources = WriteDictionary()
    Set planSettings = GetLedgerSettings()
    On Error GoTo Failed
    Set book = OpenSafetyStore(context, True)
    records = JournalRecords(SafetySheet(book, context, "Journal"))
    CloseFile book
    For row = 2 To UBound(records, 1)
        If StrComp(CStr(records(row, 2)), operationId, vbTextCompare) = 0 Then
            Select Case records(row, 1)
                Case "Begin"
                    operation = records(row, 5)
                    transfer = records(row, 15)
                    logInfo = Array(records(row, 2), records(row, 3), records(row, 4), operation)
                Case "Target"
                    sources.Add records(row, 6), RecoverySource(planSettings, Array(records(row, 6), _
                        records(row, 12), records(row, 13), records(row, 14), records(row, 15), records(row, 16)))
                    sources(records(row, 6))("RecordedState") = CStr(records(row, 17))
                    backupIds.Add CStr(records(row, 6)), CStr(records(row, 19))
                Case "Job"
                    ReadJournalJob jobs, Array(records(row, 6), records(row, 7), records(row, 11), records(row, 16), _
                        records(row, 8), records(row, 9), records(row, 10), records(row, 18), records(row, 12), _
                        records(row, 13), records(row, 14), records(row, 15), records(row, 17), records(row, 19))
                Case "State"
                    If sources.Exists(records(row, 6)) Then _
                        sources(records(row, 6))("RecordedState") = CStr(records(row, 15))
                Case "Done"
                    complete = True
            End Select
        End If
    Next row
    If Len(operation) = 0 Or complete Or jobs.count = 0 Then
        Err.Raise SAFETY_ERROR, "InspectSafetyRecovery", "No recoverable pending operation."
    End If
    For Each key In jobs.keys
        Set job = jobs(key)
        Set entry = WriteDictionary()
        entry.Add "Job", job
        entry.Add "State", RecoveryJobState(job, sources(job("Identifier")), planSettings("Fields"))
        If entry("State") = "Pending" Then
            recordedState = WriteText(sources(job("Identifier")), "RecordedState")
            Select Case recordedState
                Case "Verified": entry("State") = "VerifiedValueChanged"
                Case "NotStarted"
                Case Else: entry("State") = "AwaitingConfirmation"
            End Select
        End If
        findings.Add entry
    Next key
    Set result = WriteDictionary()
    result.Add "Findings", findings
    result.Add "LogInfo", logInfo
    result.Add "BackupIds", backupIds
    result.Add "Operation", operation
    result.Add "TransferField", transfer
    Set InspectSafetyRecovery = result
    Exit Function
Failed:
    reason = Err.description
    RaiseSafetyFailure book, reason
End Function

Private Sub ReadJournalJob(ByVal jobs As Object, ByVal saved As Variant)
    Dim id As String
    Dim job As Object
    Dim headings As Object
    Dim field As String

    id = BuildCompositeKey(Array(CStr(saved(0)), CStr(saved(1))))
    If Not jobs.Exists(id) Then
        Set job = NewSafetyJob(Array(saved(0), saved(1), CBool(saved(2)), CBool(saved(3))), _
                              Array(saved(4), saved(5), saved(6), saved(7)))
        If CBool(saved(12)) Then job.Add "MustBeAbsent", True
        job.Add "Headings", WriteDictionary()
        jobs.Add id, job
    End If
    field = CStr(saved(8))
    If Len(field) > 0 Then
        Set job = jobs(id)
        Set headings = job("Headings")
        headings.Add field, saved(11)
        If Not job("IsNew") Then job("Before").Add field, saved(9)
        If Not CBool(saved(13)) Then job("After").Add field, saved(10)
    End If
End Sub

Private Function RecoverySource(ByVal settings As Object, ByVal saved As Variant) As Object
    Dim result As Object
    Dim address As Object
    Dim data As Variant
    Dim snapshot As Object
    Dim reader As LedgerPlanRows

    Set result = WriteDictionary()
    Set RecoverySource = result
    result.Add "Ready", False
    result.Add "Reason", ""
    On Error GoTo Failed
    Set address = settings("Address")(saved(0))
    If address("フォルダURL") <> saved(1) Or address("ファイル名") <> saved(2) Or _
        address("シート名") <> saved(3) Or CLng(address("見出し行")) <> saved(4) Or _
        CLng(address("データ開始行")) <> saved(5) Then
        Err.Raise SAFETY_ERROR, "RecoverySource", "Ledger settings have changed."
    End If
    data = ReadUpdateSource(address)
    Set snapshot = BuildLedgerSnapshot(data, address, settings("KeyHeaders"))
    Set reader = New LedgerPlanRows
    reader.Bind snapshot
    result.Add "Snapshot", snapshot
    result.Add "Reader", reader
    result("Ready") = True
    Exit Function
Failed:
    result("Reason") = Err.description
End Function

Private Function RecoveryJobState(ByVal job As Object, ByVal source As Object, ByVal fields As Object) As String
    Dim index As Object
    Dim hits As Collection
    Dim found As Long
    Dim reader As LedgerPlanRows
    Dim headers As Object
    Dim current As Object
    Dim normalized As Object
    Dim before As Object
    Dim after As Object
    Dim field As Variant
    Dim heading As String
    Dim value As Variant
    Dim inspected As Object

    RecoveryJobState = "Unknown"
    If Not source("Ready") Then Exit Function
    On Error GoTo Unknown
    Set index = source("Snapshot")("RowsByKey")
    If index.Exists(job("Key")) Then
        Set hits = index(job("Key"))
        If hits.count <> 1 Then
            RecoveryJobState = "Duplicate"
            Exit Function
        End If
        found = hits(1)
    End If
    If found = 0 Then
        Select Case True
            Case job.Exists("MustBeAbsent"), CBool(job("IsDelete"))
                RecoveryJobState = "Applied"
            Case CBool(job("IsNew"))
                RecoveryJobState = "Pending"
            Case Else
                RecoveryJobState = "Conflict"
        End Select
        Exit Function
    End If
    If job.Exists("MustBeAbsent") Then
        RecoveryJobState = "Conflict"
        Exit Function
    End If
    Set headers = source("Snapshot")("Columns")
    Set reader = source("Reader")
    If StrComp(NormalizeText(reader.ValueAt(found, headers(FieldHeader(fields, "OfficeName")))), _
               job("Office"), vbTextCompare) <> 0 Then
        RecoveryJobState = "Conflict"
        Exit Function
    End If
    Set after = job("After")
    Set before = job("Before")
    Set inspected = after
    If after.count = 0 Then Set inspected = before
    Set current = WriteDictionary()
    Set normalized = WriteDictionary()
    For Each field In inspected.keys
        heading = FieldHeader(fields, CStr(field))
        If StrComp(heading, job("Headings")(field), vbBinaryCompare) <> 0 Then Exit Function
        value = reader.ValueAt(found, headers(heading))
        current.Add field, value
        normalized.Add field, NormalizedWriteValue(fields(field), value)
    Next field
    If after.count = 0 Then
        RecoveryJobState = "Conflict"
        If IsEmpty(FindChanges(before, normalized)) Then
            RecoveryJobState = "Guard"
            If job("IsDelete") Then RecoveryJobState = "Pending"
        End If
    ElseIf Not job("IsDelete") And IsEmpty(FindChanges(after, current)) Then
        RecoveryJobState = "Applied"
    Else
        RecoveryJobState = "Conflict"
        If Not job("IsNew") Then
            If IsEmpty(FindChanges(before, normalized)) Then RecoveryJobState = "Pending"
        End If
    End If
    Exit Function
Unknown:
    RecoveryJobState = "Unknown"
End Function

Public Function ResumeSafetyOperation(ByVal settingsBook As Workbook, ByVal policy As Object, _
                                       ByVal operationId As String, _
                                       Optional ByVal verifyOnly As Boolean = False) As Object
    Dim context As Object
    Dim entry As Object
    Dim inspection As Object
    Dim plan As Object
    Dim job As Object
    Dim expected As Object
    Dim hasPending As Boolean
    Dim result As Object
    Dim ends As New Collection
    Dim sections As Object
    Dim pending As Object
    Dim ancestor As String

    Set context = policy("Safety")
    RequireSafetyActor context
    If StrComp(WriteText(policy, "RecoveryConfirmation"), operationId, vbBinaryCompare) <> 0 Or _
       StrComp(WriteText(context, "ResumeOf"), operationId, vbBinaryCompare) <> 0 Or _
       StrComp(WriteText(context, "OperationId"), operationId, vbTextCompare) = 0 Then
        Err.Raise SAFETY_ERROR, "ResumeSafetyOperation", "Confirm the original operation and supply a new operation ID."
    End If
    If policy.Exists("SelectedCases") Then Err.Raise SAFETY_ERROR, "ResumeSafetyOperation", "Recovery selection is defined by inspected pending jobs."
    Set inspection = InspectSafetyRecovery(context, operationId)
    If inspection("TransferField") <> WriteText(policy, "TransferDateField") Then
        Err.Raise SAFETY_ERROR, "ResumeSafetyOperation", "Transfer restriction changed."
    End If
    If inspection("Operation") = "Restore" Then RequireRestoreAdministrator policy
    ReloadLedgers settingsBook
    Set plan = NewSafetyPlan(policy, inspection("Operation"))
    plan.Add "RecoveryOf", operationId
    If inspection("Operation") = "Restore" Then plan.Add "RecoveryRestore", True
    For Each entry In inspection("Findings")
        Set job = entry("Job")
        RequireWritableLedger policy, job("Identifier")
        Select Case entry("State")
            Case "Pending"
                If verifyOnly Then Err.Raise SAFETY_ERROR, "ResumeSafetyOperation", _
                    "保存確認済みの操作と現在値が一致しないため、再書込みを停止しました。"
                If inspection("Operation") = "Restore" Then RequireRestoreAdministrator policy
                RequireReplayFields plan, job
                hasPending = True
            Case "Applied"
                Set expected = job("After")
                If job("IsDelete") Then
                    If Not job.Exists("MustBeAbsent") Then job.Add "MustBeAbsent", True
                    Set expected = WriteDictionary()
                End If
                job("IsNew") = False
                job("IsDelete") = False
                Set job("Before") = expected
                Set job("After") = WriteDictionary()
            Case "Guard"
            Case Else
                Err.Raise SAFETY_ERROR, "ResumeSafetyOperation", "Recovery needs review: " & job("Identifier") & _
                          " / " & job("Key") & " / " & entry("State")
        End Select
        AddSafetyCase plan, job
    Next entry
    If hasPending Then
        Set result = ExecuteProtectedLedgerPlan(settingsBook, plan, policy)
        Set ResumeSafetyOperation = result
        If result("State") <> "Verified" And result("State") <> "SavedRefreshFailed" Then Exit Function
        If Not CBool(result("JournalCompleted")) Then Exit Function
    Else
        Set result = WriteDictionary()
        result.Add "State", "AlreadyApplied"
        result.Add "SafetyJournal", ""
        result.Add "SafetyLog", ""
        Set ResumeSafetyOperation = result
    End If
    On Error GoTo JournalFailed
    Set pending = PendingSafetyOperations(context)
    ancestor = operationId
    Do While Len(ancestor) > 0
        If Not pending.Exists(ancestor) Then Exit Do
        On Error GoTo LogFailed
        Set inspection = InspectSafetyRecovery(context, ancestor)
        result("SafetyLog") = RepairSafetyLogs(context, inspection)
        If Len(result("SafetyLog")) > 0 Then Exit Function
        On Error GoTo JournalFailed
        ends.Add Array("Done", ancestor, CDbl(Now), WriteText(context, "Actor"), "Recovered")
        ancestor = pending(ancestor)("ResumeOf")
    Loop
    On Error GoTo LogFailed
    RecordSafetyAction context, Array("Recovery", "", result("State"), operationId), True
    On Error GoTo JournalFailed
    If ends.count > 0 Then
        Set sections = WriteDictionary()
        sections.Add "Journal", SafetyRows(ends, 19)
        AppendSafetyRecords context, sections
    End If
    result.Add "RecoveryJournalCompleted", True
    Exit Function
JournalFailed:
    result("SafetyJournal") = Err.description
    Exit Function
LogFailed:
    result("SafetyLog") = Err.description
End Function


