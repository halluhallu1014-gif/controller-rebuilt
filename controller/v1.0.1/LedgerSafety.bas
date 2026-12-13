Attribute VB_Name = "LedgerSafety"
Option Explicit

Private Const JOURNAL_WIDTH As Long = 19
Private Const CHANGE_WIDTH As Long = 10

Public Function ExecuteProtectedLedgerPlan(ByVal settingsBook As Workbook, ByVal plan As Object, _
                                             ByVal policy As Object) As Object
    Set ExecuteProtectedLedgerPlan = ExecuteLedgerPlan(settingsBook, plan, policy)
End Function

Public Sub FinalizeSafetyOperation(ByVal context As Object, ByVal plan As Object, ByVal result As Object)
    If Not result.Exists("SafetyJournal") Then result.Add "SafetyJournal", ""
    result.Add "SafetyLog", OperationLogResult(context, plan, result)
    result.Add "JournalCompleted", False
    If result.Exists("JournalStarted") And Len(result("SafetyJournal")) = 0 And Len(result("SafetyLog")) = 0 Then
        If result("State") = "Verified" Or result("State") = "SavedRefreshFailed" Or result("State") = "Failed" Then
            result("SafetyJournal") = FinishSafetyJournal(context, result("State"))
            result("JournalCompleted") = (Len(result("SafetyJournal")) = 0)
        End If
    End If
End Sub

Public Sub RequireSafetyActor(ByVal context As Object)
    If Len(WriteText(context, "Actor")) = 0 Or Len(WriteText(context, "OperationId")) = 0 Then
        Err.Raise SAFETY_ERROR, "RequireSafetyActor", "Supply an authorized operator ID and a unique operation ID."
    End If
End Sub

Public Sub BeginSafetyJournal(ByVal context As Object, ByVal plan As Object, ByVal targets As Object)
    Dim rows As New Collection
    Dim sections As Object
    Dim target As Object
    Dim job As Object
    Dim address As Object
    Dim expected As Object
    Dim before As Object
    Dim field As Variant
    Dim id As Variant
    Dim previous As Variant
    Dim op As String
    Dim created As Double
    Dim actor As String
    Dim parent As String
    Dim BackupId As Variant

    RequireSafetyActor context
    op = WriteText(context, "OperationId")
    actor = WriteText(context, "Actor")
    If plan.Exists("RecoveryOf") Then parent = CStr(plan("RecoveryOf"))
    If parent <> WriteText(context, "ResumeOf") Then Err.Raise SAFETY_ERROR, "BeginSafetyJournal", "Use the recovery entry point."
    created = CDbl(Now)
    rows.Add Array("Begin", op, created, actor, plan("Operation"), "", "", "", "", "", False, _
                   Empty, Empty, Empty, plan("TransferField"), parent, Empty, Empty)
    For Each id In targets.keys
        Set target = targets(id)
        Set address = target("Address")
        BackupId = Empty
        If target.Exists("BackupCreated") Then BackupId = target("BackupId")
        rows.Add Array("Target", op, created, actor, plan("Operation"), id, "", "", "", "", False, _
                       address("フォルダURL"), address("ファイル名"), address("シート名"), _
                       CLng(address("見出し行")), CLng(address("データ開始行")), "NotStarted", Empty, BackupId)
        For Each job In target("Jobs")
            Set expected = job("After")
            Set before = Nothing
            If Not job("IsNew") Then Set before = job("Before")
            If expected.count = 0 Then
                If Not before Is Nothing Then
                    For Each field In before.keys
                        rows.Add JobJournalRow(Array(op, created, actor, plan("Operation")), job, _
                                    Array(field, before(field), Empty, FieldHeader(plan("Settings")("Fields"), CStr(field)), True))
                    Next field
                End If
                If before Is Nothing Then
                    rows.Add JobJournalRow(Array(op, created, actor, plan("Operation")), job, Array(Empty, Empty, Empty, Empty, False))
                ElseIf before.count = 0 Then
                    rows.Add JobJournalRow(Array(op, created, actor, plan("Operation")), job, Array(Empty, Empty, Empty, Empty, False))
                End If
            Else
                For Each field In expected.keys
                    previous = Empty
                    If Not job("IsNew") Then previous = before(field)
                    rows.Add JobJournalRow(Array(op, created, actor, plan("Operation")), job, _
                                         Array(field, previous, expected(field), FieldHeader(plan("Settings")("Fields"), CStr(field)), False))
                Next field
            End If
        Next job
    Next id
    Set sections = WriteDictionary()
    sections.Add "Journal", SafetyRows(rows, JOURNAL_WIDTH)
    AppendSafetyRecords context, sections
End Sub

Private Function JobJournalRow(ByVal operation As Variant, ByVal job As Object, ByVal field As Variant) As Variant
    Dim isDelete As Boolean
    Dim mustBeAbsent As Boolean

    If job.Exists("IsDelete") Then isDelete = CBool(job("IsDelete"))
    If job.Exists("MustBeAbsent") Then mustBeAbsent = CBool(job("MustBeAbsent"))
    JobJournalRow = Array("Job", operation(0), operation(1), operation(2), operation(3), _
        job("Identifier"), job("Key"), job("CommonNumber"), job("BranchNumber"), job("Office"), _
        job("IsNew"), field(0), field(1), field(2), field(3), isDelete, mustBeAbsent, job("SourceRow"), field(4))
End Function

Public Function CheckpointSafetyTarget(ByVal context As Object, ByVal target As Object) As String
    On Error GoTo Failed
    AppendSafetyEvent context, Array("State", WriteText(context, "OperationId"), CDbl(Now), _
                      WriteText(context, "Actor"), "", target("Identifier"), "", "", "", "", False, _
                      Empty, Empty, Empty, target("State"), target("Reason"), Empty, Empty)
    Exit Function
Failed:
    CheckpointSafetyTarget = Err.description
End Function

Private Function FinishSafetyJournal(ByVal context As Object, ByVal state As String) As String
    On Error GoTo Failed
    AppendSafetyEvent context, Array("Done", WriteText(context, "OperationId"), CDbl(Now), _
                      WriteText(context, "Actor"), state, "", "", "", "", "", False, _
                      Empty, Empty, Empty, Empty, Empty, Empty, Empty)
    Exit Function
Failed:
    FinishSafetyJournal = Err.description
End Function

Public Sub AppendSafetyEvent(ByVal context As Object, ByVal entry As Variant)
    Dim rows As New Collection
    Dim sections As Object

    rows.Add entry
    Set sections = WriteDictionary()
    sections.Add "Journal", SafetyRows(rows, JOURNAL_WIDTH)
    AppendSafetyRecords context, sections
End Sub

Public Sub CheckJournalStart(ByVal book As Workbook, ByVal context As Object, ByRef proposed As Variant)
    Dim records As Variant
    Dim pending As Object
    Dim existing As Object
    Dim id As Variant
    Dim row As Long
    Dim operationId As String
    Dim ledgers As Object
    Dim resumeOf As String
    Dim allowedOrigins As Object
    Dim ancestor As String

    If proposed(1, 1) <> "Begin" Then Exit Sub
    records = JournalRecords(SafetySheet(book, context, "Journal"))
    Set pending = PendingFromTable(records)
    operationId = CStr(proposed(1, 2))
    resumeOf = CStr(proposed(1, 16))
    For row = 2 To UBound(records, 1)
        If records(row, 1) = "Begin" Then
            If StrComp(CStr(records(row, 2)), operationId, vbTextCompare) = 0 Then
                Err.Raise SAFETY_ERROR, "CheckJournalStart", "Operation ID already exists."
            End If
        End If
    Next row
    If Len(resumeOf) > 0 Then
        If Not pending.Exists(resumeOf) Then Err.Raise SAFETY_ERROR, "CheckJournalStart", "Recovery origin is not pending."
    End If
    Set allowedOrigins = WriteDictionary()
    ancestor = resumeOf
    Do While Len(ancestor) > 0
        If Not pending.Exists(ancestor) Then Exit Do
        allowedOrigins.Add ancestor, True
        ancestor = pending(ancestor)("ResumeOf")
    Loop
    For row = 2 To UBound(proposed, 1)
        If proposed(row, 1) = "Target" Then
            For Each id In pending.keys
                If Not allowedOrigins.Exists(id) Then
                    Set existing = pending(id)
                    Set ledgers = existing("Targets")
                    If ledgers.Exists(proposed(row, 6)) Then
                        Err.Raise SAFETY_ERROR, "CheckJournalStart", "Resolve pending operation first: " & id
                    End If
                End If
            Next id
        End If
    Next row
End Sub

Public Function JournalRecords(ByVal sheet As Worksheet) As Variant
    JournalRecords = ReadRange(sheet.cells(1, 1).Resize(SafetyTail(sheet), JOURNAL_WIDTH))
End Function

Private Function PendingFromTable(ByRef records As Variant) As Object
    Dim result As Object
    Dim row As Long
    Dim op As String
    Dim entry As Object
    Dim targets As Object

    Set result = WriteDictionary()
    For row = 2 To UBound(records, 1)
        op = CStr(records(row, 2))
        Select Case records(row, 1)
            Case "Begin"
                Set entry = WriteDictionary()
                entry.Add "Kind", records(row, 5)
                entry.Add "Actor", records(row, 4)
                entry.Add "When", records(row, 3)
                entry.Add "ResumeOf", CStr(records(row, 16))
                entry.Add "Targets", WriteDictionary()
                result.Add op, entry
            Case "Target"
                If result.Exists(op) Then
                    Set targets = result(op)("Targets")
                    targets.Add records(row, 6), "NotStarted"
                End If
            Case "State"
                If result.Exists(op) Then
                    Set targets = result(op)("Targets")
                    targets(records(row, 6)) = records(row, 15)
                End If
            Case "Done"
                If result.Exists(op) Then result.Remove op
        End Select
    Next row
    Set PendingFromTable = result
End Function

Public Function PendingSafetyOperations(ByVal context As Object) As Object
    Dim book As Workbook
    Dim records As Variant
    Dim reason As String

    On Error GoTo Failed
    Set book = OpenSafetyStore(context, True)
    records = JournalRecords(SafetySheet(book, context, "Journal"))
    Set PendingSafetyOperations = PendingFromTable(records)
    CloseFile book
    Exit Function
Failed:
    reason = Err.description
    RaiseSafetyFailure book, reason
End Function

Public Function SafetyLedgerIsPending(ByVal book As Workbook, ByVal context As Object, ByVal id As String) As Boolean
    Dim records As Variant
    Dim pending As Object
    Dim operation As Variant
    Dim targets As Object

    records = JournalRecords(SafetySheet(book, context, "Journal"))
    Set pending = PendingFromTable(records)
    For Each operation In pending.keys
        Set targets = pending(operation)("Targets")
        If targets.Exists(id) Then
            SafetyLedgerIsPending = True
            Exit Function
        End If
    Next operation
End Function

Private Function OperationLogResult(ByVal context As Object, ByVal plan As Object, ByVal result As Object, _
                                    Optional ByVal originalInfo As Variant) As String
    Dim sections As Object
    Dim logs As New Collection
    Dim changes As New Collection
    Dim target As Object
    Dim job As Object
    Dim fields As Object
    Dim field As Variant
    Dim targetId As Variant
    Dim expected As Object
    Dim before As Object
    Dim previous As Variant
    Dim count As Long
    Dim successful As Long
    Dim Failed As Long
    Dim total As Long
    Dim totalSuccessful As Long
    Dim totalFailed As Long
    Dim info As Variant
    Dim effectiveState As String
    Dim isDelete As Boolean

    On Error GoTo Failed
    Set sections = WriteDictionary()
    Set fields = result("Targets")
    If IsMissing(originalInfo) Then
        info = Array(WriteText(context, "OperationId"), CDbl(Now), WriteText(context, "Actor"), plan("Operation"))
    Else
        info = originalInfo
    End If
    For Each targetId In fields.keys
        Set target = fields(targetId)
        count = 0
        successful = 0
        effectiveState = target("State")
        For Each job In target("Jobs")
            Set expected = job("After")
            isDelete = False
            If job.Exists("IsDelete") Then isDelete = CBool(job("IsDelete"))
            If isDelete And Not IsMissing(originalInfo) Then Set expected = job("Before")
            If expected.count > 0 Then
                count = count + 1
                If effectiveState = "Verified" Then successful = successful + 1
                If effectiveState = "Verified" Or effectiveState = "SaveStateUnknown" Or _
                    effectiveState = "SavedUnverified" Or effectiveState = "SavedVerificationFailed" Then
                    If Not job("IsNew") Then Set before = job("Before")
                    For Each field In expected.keys
                        previous = Empty
                        If Not job("IsNew") Then previous = before(field)
                        changes.Add Array(info(0), info(1), info(2), targetId, job("CommonNumber"), _
                                          job("BranchNumber"), field, previous, IIf(isDelete And Not IsMissing(originalInfo), Empty, expected(field)), effectiveState)
                    Next field
                End If
            End If
        Next job
        If target.Exists("BackupCreated") Then
            logs.Add Array(info(0), info(1), info(2), "Backup", targetId, 0&, 0&, 0&, "Verified", target("BackupId"))
        End If
        Failed = 0
        If effectiveState = "PreflightFailed" Or effectiveState = "WriteFailed" Then Failed = count
        total = total + count
        totalSuccessful = totalSuccessful + successful
        totalFailed = totalFailed + Failed
        logs.Add Array(info(0), info(1), info(2), info(3), targetId, count, successful, _
                       Failed, effectiveState, target("Reason"))
    Next targetId
    logs.Add Array(info(0), info(1), info(2), info(3), "", total, totalSuccessful, totalFailed, result("State"), result("Reason"))
    sections.Add "Operations", SafetyRows(logs, 10)
    sections.Add "Changes", SafetyRows(changes, CHANGE_WIDTH)
    AppendSafetyRecords context, sections, Not IsMissing(originalInfo)
    Exit Function
Failed:
    OperationLogResult = Err.description
End Function

Public Function RepairSafetyLogs(ByVal context As Object, ByVal inspection As Object) As String
    Dim result As Object, targets As Object, target As Object, job As Object
    Dim finding As Variant, id As String, jobs As Collection

    Set result = WriteDictionary()
    Set targets = WriteDictionary()
    For Each finding In inspection("Findings")
        Set job = finding("Job")
        id = CStr(job("Identifier"))
        If Not targets.Exists(id) Then
            Set target = WriteDictionary()
            Set jobs = New Collection
            target.Add "Jobs", jobs
            target.Add "State", "CheckedWithoutWrite"
            target.Add "Reason", ""
            If Len(WriteText(inspection("BackupIds"), id)) > 0 Then
                target.Add "BackupCreated", True
                target.Add "BackupId", inspection("BackupIds")(id)
            End If
            targets.Add id, target
        End If
        Set target = targets(id)
        If finding("State") = "Applied" Then target("State") = "Verified"
        If finding("State") <> "Applied" And finding("State") <> "Guard" Then
            RepairSafetyLogs = "ログ補完の対象を確認できません。 " & id & " / " & job("Key")
            Exit Function
        End If
        target("Jobs").Add job
    Next finding
    result.Add "Targets", targets
    result.Add "State", "Verified"
    result.Add "Reason", ""
    RepairSafetyLogs = OperationLogResult(context, inspection, result, inspection("LogInfo"))
End Function

Public Sub RecordSafetyAction(ByVal context As Object, ByVal entry As Variant, _
                              Optional ByVal onlyMissing As Boolean = False)
    Dim rows As New Collection
    Dim sections As Object

    RequireSafetyActor context
    rows.Add Array(WriteText(context, "OperationId"), CDbl(Now), WriteText(context, "Actor"), _
                   entry(0), entry(1), 0&, 0&, 0&, entry(2), entry(3))
    Set sections = WriteDictionary()
    sections.Add "Operations", SafetyRows(rows, 10)
    AppendSafetyRecords context, sections, onlyMissing
End Sub

Public Function ReloadProtectedLedgers(ByVal settingsBook As Workbook, ByVal context As Object, _
                                         Optional ByVal id As String = "") As Object
    Dim result As Object

    RequireSafetyActor context
    Set result = WriteDictionary()
    result.Add "State", "Failed"
    result.Add "Reason", ""
    Set ReloadProtectedLedgers = result
    On Error GoTo ReloadFailed
    ReloadLedgers settingsBook, id
    result("State") = "Reloaded"
WriteLog:
    On Error GoTo LogFailed
    RecordSafetyAction context, Array("Reload", id, result("State"), result("Reason"))
    result.Add "SafetyLog", ""
    Exit Function
ReloadFailed:
    result("Reason") = Err.description
    Resume WriteLog
LogFailed:
    result.Add "SafetyLog", Err.description
End Function

Public Function SafetyInputState(ByVal baseline As Object, ByVal inputValues As Object, _
                                  ByVal persistence As String) As String
    Dim field As Variant

    Select Case persistence
        Case "SaveStateUnknown", "SavedVerificationFailed", "SavedUnverified", "PartialSuccess"
            SafetyInputState = "NeedsConfirmation"
            Exit Function
        Case "Draft", "Verified", "Input"
        Case Else
            Err.Raise SAFETY_ERROR, "SafetyInputState", "Supply the actual persistence state."
    End Select
    SafetyInputState = "Unsaved"
    If baseline.count <> inputValues.count Then Exit Function
    For Each field In baseline.keys
        If Not inputValues.Exists(field) Then Exit Function
    Next field
    If IsEmpty(FindChanges(baseline, inputValues)) Then SafetyInputState = persistence
End Function

Public Sub SaveSafetyDraft(ByVal sheet As Worksheet, ByVal id As String, ByVal inputValues As Object)
    Dim draft As Object

    Set draft = WriteDictionary()
    draft.Add "State", "Draft"
    draft.Add "Values", inputValues
    SaveLedgerDraft sheet, id, draft
End Sub

Public Function ReadSafetyLog(ByVal context As Object, ByVal kind As String) As Variant
    Dim book As Workbook
    Dim sheet As Worksheet
    Dim reason As String

    RequireSafetyActor context
    If kind <> "Operations" And kind <> "Changes" Then
        Err.Raise SAFETY_ERROR, "ReadSafetyLog", "Use Operations or Changes."
    End If
    On Error GoTo Failed
    Set book = OpenSafetyStore(context, True)
    Set sheet = SafetySheet(book, context, kind)
    If SafetyTail(sheet) > 1 Then
        ReadSafetyLog = ReadRange(sheet.cells(2, 1).Resize(SafetyTail(sheet) - 1, 10))
    End If
    CloseFile book
    Exit Function
Failed:
    reason = Err.description
    RaiseSafetyFailure book, reason
End Function


