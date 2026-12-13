Attribute VB_Name = "LedgerUpdatePlanning"
Option Explicit

Private Const PLAN_ERROR As Long = vbObjectError + 730
Private Const COMMON_ID As String = "CommonNumber"
Private Const BRANCH_ID As String = "BranchNumber"
Private Const OFFICE_ID As String = "OfficeName"

Public Function PlanLedgerRegistration(ByVal values As Object, ByVal policy As Object) As Object
    Dim rows As New Collection
    rows.Add Array(1&, values)
    Set PlanLedgerRegistration = PlanInputs(rows, policy, "Register")
End Function

Public Function PlanLedgerBatch(ByRef table As Variant, ByVal policy As Object) As Object
    Dim rows As New Collection

    If Not IsEmpty(table) Then
        Set rows = TableInputs(table, Array(LBound(table, 1) + 1, 0&), Nothing)
    End If
    Set PlanLedgerBatch = PlanInputs(rows, policy, "Register")
End Function

Public Function PlanLedgerWeekly(ByVal policy As Object) As Object
    Dim settings As Object
    Dim sourceId As String
    Dim address As Object
    Dim table As Variant
    Dim mapping As Object
    Dim rows As Collection
    Dim firstRow As Long

    Set settings = GetLedgerSettings()
    sourceId = RoleIdentifier(settings("Address"), "Source")
    Set address = settings("Address")(sourceId)
    table = ReadUpdateSource(address)
    Set mapping = WeeklyMapping(settings("Fields"), table)
    firstRow = CLng(address("データ開始行")) - CLng(address("見出し行")) + LBound(table, 1)
    Set rows = TableInputs(table, Array(firstRow, CLng(address("見出し行")) - LBound(table, 1)), mapping)
    Set PlanLedgerWeekly = PlanInputs(rows, policy, "Weekly")
End Function

Public Function PlanLedgerEdit(ByVal detail As Object, ByVal edits As Object, ByVal policy As Object) As Object
    Dim plan As Object
    Dim master As Object
    Dim key As String
    Dim hits As Collection
    Dim original As Object
    Dim columns As Object
    Dim data As Variant
    Dim field As Variant
    Dim values As Object
    Dim rows As New Collection
    Dim header As String

    Set plan = NewWritePlan(policy, "Edit")
    If StrComp(detail("Identifier"), plan("Master"), vbTextCompare) <> 0 Then
        Err.Raise PLAN_ERROR, "PlanLedgerEdit", "Start editing from the master ledger."
    End If
    Set master = GetLedger(plan("Master"))
    key = LedgerCaseKey(detail("CommonNumber"), detail("BranchNumber"))
    If key <> detail("Key") Then Err.Raise PLAN_ERROR, "PlanLedgerEdit", "Invalid detail key."
    Set hits = FindLedgerRows(plan("Master"), detail("CommonNumber"), detail("BranchNumber"))
    If hits.count <> 1 Then Err.Raise PLAN_ERROR, "PlanLedgerEdit", "The selected key is missing or duplicated."
    Set original = detail("Fields")
    Set columns = master("Columns")
    data = master("Data")
    Set values = NormalizeInput(plan("Settings")("Fields"), edits)
    For Each field In values.keys
        RejectIdentityField CStr(field)
        header = FieldHeader(plan("Settings")("Fields"), CStr(field))
        If Not original.Exists(header) Or Not columns.Exists(header) Then
            Err.Raise PLAN_ERROR, "PlanLedgerEdit", "The detail is missing a requested field: " & field
        End If
        If Not IsEmpty(FindChanges(SingleValue(original(header)), SingleValue(data(hits(1), columns(header))))) Then
            Err.Raise PLAN_ERROR, "PlanLedgerEdit", "The detail is stale: " & field
        End If
    Next field
    If Not (detail("Result")("Snapshot") Is master) Then
        Err.Raise PLAN_ERROR, "PlanLedgerEdit", "Refresh the selected detail before editing."
    End If
    values.Add COMMON_ID, detail("CommonNumber")
    values.Add BRANCH_ID, detail("BranchNumber")
    rows.Add Array(detail("SheetRow"), values)
    Set PlanLedgerEdit = PlanInputs(rows, policy, "Edit")
End Function

Public Function PlanLedgerSync(ByVal policy As Object) As Object
    Dim plan As Object
    Dim id As Variant
    Dim address As Object
    Dim snapshot As Object
    Dim data As Variant
    Dim rows As New Collection
    Dim position As Long
    Dim indexes As Object
    Dim ids As Object
    Dim fieldIds As Variant
    Dim values() As Variant
    Dim column As Long
    Dim firstRow As Long
    Dim office As String

    Set plan = NewWritePlan(policy, "Sync")
    Set ids = AllowedFields(plan, "Sync")
    ids.Add COMMON_ID, True
    ids.Add BRANCH_ID, True
    ids.Add OFFICE_ID, True
    If Not ids.Exists(plan("TransferField")) Then ids.Add plan("TransferField"), True
    For Each id In plan("Settings")("Address").keys
        Set address = plan("Settings")("Address")(id)
        If StrComp(address("ファイルの役割"), "Branch", vbTextCompare) = 0 Then
            data = ReadUpdateSource(address)
            Set snapshot = BuildLedgerSnapshot(data, address, plan("Settings")("KeyHeaders"))
            Set indexes = SelectedColumns(snapshot("Columns"), plan("Settings")("Fields"), ids)
            fieldIds = indexes.keys
            ReDim values(0 To indexes.count - 1)
            office = NormalizeText(address("署名"))
            firstRow = CLng(address("データ開始行")) - CLng(snapshot("SheetRowOffset"))
            For position = firstRow To UBound(data, 1)
                If Not IsEmpty(data(position, indexes(COMMON_ID))) Or Not IsEmpty(data(position, indexes(BRANCH_ID))) Then
                    For column = 0 To UBound(values)
                        values(column) = data(position, indexes(fieldIds(column)))
                    Next column
                    rows.Add Array(position + CLng(snapshot("SheetRowOffset")), Array(fieldIds, values), CStr(id), office)
                End If
            Next position
        End If
    Next id
    Set PlanLedgerSync = PlanInputs(rows, policy, "Sync")
End Function

Private Function PlanInputs(ByRef rows As Collection, ByVal policy As Object, ByVal operation As String) As Object
    Dim plan As Object
    Dim raw As Variant
    Dim candidates As New Collection
    Dim candidate As Object
    Dim keys As Object
    Dim key As String
    Dim comparison As Variant

    Set plan = NewWritePlan(policy, operation)
    Set keys = WriteDictionary()
    If rows.count > 0 Then comparison = Array(WriteDictionary(), WriteDictionary())
    For Each raw In rows
        Set candidate = ParseWriteInput(plan, raw)
        candidates.Add candidate
        If candidate.Exists("Key") Then
            key = candidate("Key")
            If Not keys.Exists(key) Then keys.Add key, 0&
            keys(key) = CLng(keys(key)) + 1
        End If
    Next raw
    Set rows = Nothing

    For Each candidate In candidates
        If candidate("State") = "Ready" Then
            If keys(candidate("Key")) > 1 Then
                candidate("State") = "Rejected"
                candidate("Reason") = "Duplicate input or source key."
            ElseIf plan("Operation") = "Register" And IsPartTime(policy) Then
                candidate("State") = "Draft"
            Else
                RouteCandidate plan, candidate, comparison
            End If
        End If
        If candidate("State") <> "Draft" Then
            If candidate.Exists("Values") Then candidate.Remove "Values"
        End If
        plan("Cases").Add candidate
    Next candidate
    For Each raw In plan("States").keys
        plan("States")(raw).Remove "Reader"
    Next raw
    Set PlanInputs = plan
End Function

Private Function NewWritePlan(ByVal policy As Object, ByVal operation As String) As Object
    Dim plan As Object
    Dim settings As Object
    Dim cases As New Collection
    Dim field As Object
    Dim transferId As String
    Dim id As Variant
    Dim weeklyRequired As Object
    Dim keyHeaders As Variant

    Set plan = WriteDictionary()
    Set settings = GetLedgerSettings()
    keyHeaders = settings("KeyHeaders")
    If StrComp(keyHeaders(1), FieldHeader(settings("Fields"), COMMON_ID), vbTextCompare) <> 0 Or _
       StrComp(keyHeaders(2), FieldHeader(settings("Fields"), BRANCH_ID), vbTextCompare) <> 0 Then
        Err.Raise PLAN_ERROR, "NewWritePlan", "Configure CommonNumber and BranchNumber in the required key order."
    End If
    plan.Add "Settings", settings
    plan.Add "Policy", policy
    plan.Add "Operation", operation
    plan.Add "Master", RoleIdentifier(settings("Address"), "Master")
    plan.Add "Cases", cases
    plan.Add "States", WriteDictionary()
    plan.Add "OfficeRoutes", WriteDictionary()
    plan.Add "Attempted", False
    If IsPartTime(policy) Then
        If operation <> "Register" Then Err.Raise PLAN_ERROR, "NewWritePlan", "Part-time input is restricted to drafts."
    Else
        If Not policy.Exists("WritableLedgers") Then Err.Raise PLAN_ERROR, "NewWritePlan", "Provide explicit ledger permissions."
        If Not policy.Exists("TransferDateField") Then Err.Raise PLAN_ERROR, "NewWritePlan", "Configure the transfer-date field."
        transferId = CStr(policy("TransferDateField"))
        Set field = RequireField(settings("Fields"), transferId)
        If StrComp(WriteText(field, "データ変換種別"), "Date", vbTextCompare) <> 0 Then
            Err.Raise PLAN_ERROR, "NewWritePlan", "Configure a valid date field for transfer restrictions."
        End If
        plan.Add "TransferField", transferId
    End If
    If operation = "Register" Or operation = "Weekly" Then
        If Not policy.Exists("RequiredFields") Then Err.Raise PLAN_ERROR, "NewWritePlan", "Provide the confirmed required-field IDs."
        If Not IsArray(policy("RequiredFields")) Then Err.Raise PLAN_ERROR, "NewWritePlan", "RequiredFields must be an array."
    End If
    If operation = "Weekly" Then
        Set weeklyRequired = WriteDictionary()
        For Each id In settings("Fields").keys
            If IsAllowed(settings("Fields")(id), "週次取込必須") Then weeklyRequired.Add id, True
        Next id
        plan.Add "WeeklyRequired", weeklyRequired
    End If
    If operation = "Sync" Or operation = "Weekly" Then plan.Add "Allowed", AllowedFields(plan, operation)
    Set NewWritePlan = plan
End Function

Private Function ParseWriteInput(ByVal plan As Object, ByVal raw As Variant) As Object
    Dim candidate As Object
    Dim values As Object
    Dim field As Variant
    Dim value As Variant

    Set candidate = WriteDictionary()
    candidate.Add "SourceRow", raw(0)
    candidate.Add "Source", ""
    If UBound(raw) >= 2 Then candidate("Source") = raw(2)
    candidate.Add "State", "Ready"
    candidate.Add "Reason", ""
    Set ParseWriteInput = candidate

    On Error GoTo Invalid
    Set values = NormalizeInput(plan("Settings")("Fields"), raw(1), False)
    If plan("Operation") = "Register" Then
        If Not values.Exists(BRANCH_ID) Then values.Add BRANCH_ID, "00001"
        If Len(WriteText(values, BRANCH_ID)) = 0 Then values(BRANCH_ID) = "00001"
    End If
    If Not values.Exists(COMMON_ID) Or Not values.Exists(BRANCH_ID) Then
        Err.Raise PLAN_ERROR, "ParseWriteInput", "Both case numbers are required."
    End If
    candidate.Add "Key", LedgerCaseKey(values(COMMON_ID), values(BRANCH_ID))
    values(COMMON_ID) = StoredKeyPart(values(COMMON_ID), 13)
    values(BRANCH_ID) = StoredKeyPart(values(BRANCH_ID), 5)
    For Each field In values.keys
        If Not IsRoutingField(CStr(field)) Then
            value = NormalizedWriteValue(plan("Settings")("Fields")(field), values(field))
            values(field) = value
        End If
    Next field
    If plan("Operation") = "Register" Or plan("Operation") = "Weekly" Then
        For Each field In plan("Policy")("RequiredFields")
            If Len(WriteText(values, CStr(field))) = 0 Then
                Err.Raise PLAN_ERROR, "ParseWriteInput", "Required field is missing: " & field
            End If
        Next field
    End If
    If plan("Operation") = "Weekly" Then
        For Each field In plan("WeeklyRequired").keys
            If Len(WriteText(values, CStr(field))) = 0 Then
                Err.Raise PLAN_ERROR, "ParseWriteInput", "Required weekly field is missing: " & field
            End If
        Next field
    End If
    If plan("Operation") <> "Edit" And Len(WriteText(values, OFFICE_ID)) = 0 Then
        Err.Raise PLAN_ERROR, "ParseWriteInput", "Office name is required."
    End If
    candidate.Add "Values", values
    If UBound(raw) >= 3 Then candidate.Add "SourceOffice", raw(3)
    Exit Function
Invalid:
    candidate("State") = "Rejected"
    candidate("Reason") = Err.description
End Function

Private Sub RouteCandidate(ByVal plan As Object, ByVal candidate As Object, ByRef comparison As Variant)
    Dim master As Object
    Dim branch As Object
    Dim office As String
    Dim branchId As String
    Dim row As Long
    Dim branchRow As Long
    Dim isNew As Boolean
    Dim values As Object
    Dim operation As String
    Dim candidateJobs As New Collection
    Dim masterJob As Object
    Dim branchJob As Object

    On Error GoTo Invalid
    operation = plan("Operation")
    Set values = candidate("Values")
    Set master = PlanningState(plan, plan("Master"))
    row = UniqueCaseRow(master("Snapshot"), candidate("Key"))
    isNew = row = 0
    If operation = "Register" And Not isNew Then Err.Raise PLAN_ERROR, "RouteCandidate", "Case already exists in master."
    If (operation = "Edit" Or operation = "Sync") And isNew Then
        candidate("State") = "Review"
        candidate("Reason") = "Case does not exist in master."
        Exit Sub
    End If
    If isNew Then
        office = NormalizeText(values(OFFICE_ID))
    Else
        office = NormalizeText(StateValue(master, row, OFFICE_ID))
        If values.Exists(OFFICE_ID) Then
            If StrComp(office, NormalizeText(values(OFFICE_ID)), vbTextCompare) <> 0 Then
                candidate("State") = "Review"
                candidate("Reason") = "Office transfer requires review."
                Exit Sub
            End If
        End If
    End If
    If Not plan("OfficeRoutes").Exists(office) Then
        plan("OfficeRoutes").Add office, LedgerBranchIdentifier(plan("Settings")("Address"), office)
    End If
    branchId = plan("OfficeRoutes")(office)
    If operation = "Sync" Then
        If StrComp(branchId, candidate("Source"), vbTextCompare) <> 0 Or _
           StrComp(office, candidate("SourceOffice"), vbTextCompare) <> 0 Then
            Err.Raise PLAN_ERROR, "RouteCandidate", "Source office does not match the master."
        End If
        CheckTransfer values(plan("TransferField"))
    Else
        Set branch = PlanningState(plan, branchId)
        branchRow = UniqueCaseRow(branch("Snapshot"), candidate("Key"))
        If isNew And branchRow <> 0 Then Err.Raise PLAN_ERROR, "RouteCandidate", "Case already exists in branch."
        If Not isNew And branchRow = 0 Then
            candidate("State") = "Review"
            candidate("Reason") = "Case is missing in branch; reconcile before updating."
            Exit Sub
        End If
    End If
    candidate.Add "Office", office
    Set masterJob = BuildCaseJob(plan, candidate, Array(plan("Master"), row, comparison))
    If operation <> "Sync" Then
        Set branchJob = BuildCaseJob(plan, candidate, Array(branchId, branchRow, comparison))
    End If
    If masterJob Is Nothing And branchJob Is Nothing Then
        candidate("State") = "Unchanged"
        Exit Sub
    End If

    ' The commit phase still validates both ledgers when only one has changes.
    If masterJob Is Nothing Then Set masterJob = CaseJob(candidate, Array(plan("Master"), False), Array(WriteDictionary(), WriteDictionary()))
    candidateJobs.Add masterJob
    If operation <> "Sync" Then
        If branchJob Is Nothing Then Set branchJob = CaseJob(candidate, Array(branchId, False), Array(WriteDictionary(), WriteDictionary()))
        candidateJobs.Add branchJob
    End If
    candidate("State") = "Planned"
    candidate.Add "Jobs", candidateJobs
    Exit Sub
Invalid:
    candidate("State") = "Rejected"
    candidate("Reason") = Err.description
End Sub

Private Function BuildCaseJob(ByVal plan As Object, ByVal candidate As Object, ByVal destination As Variant) As Object
    Dim state As Object
    Dim values As Object
    Dim field As Variant
    Dim oldValues As Object
    Dim nextValues As Object
    Dim before As Object
    Dim after As Object
    Dim id As String
    Dim row As Long
    Dim changes As Variant
    Dim changeRow As Long
    Dim isBranch As Boolean
    Dim comparison As Variant

    id = destination(0)
    row = destination(1)
    Set state = PlanningState(plan, id)
    isBranch = StrComp(id, plan("Master"), vbTextCompare) <> 0
    RequireWritableLedger plan("Policy"), id
    Set values = candidate("Values")
    comparison = destination(2)
    Set oldValues = comparison(0)
    Set nextValues = comparison(1)
    oldValues.RemoveAll
    nextValues.RemoveAll
    If Not state("Columns").Exists(plan("TransferField")) Then Err.Raise PLAN_ERROR, "BuildCaseJob", "Missing transfer-date column."
    If row = 0 And values.Exists(plan("TransferField")) Then CheckTransfer values(plan("TransferField"))
    If row > 0 Then
        CheckTransfer StateValue(state, row, plan("TransferField"))
        If StrComp(NormalizeText(StateValue(state, row, OFFICE_ID)), candidate("Office"), vbTextCompare) <> 0 Then
            Err.Raise PLAN_ERROR, "BuildCaseJob", "The destination office disagrees with the master."
        End If
    End If
    For Each field In values.keys
        If IncludeWriteField(plan, CStr(field), row = 0) Then
            If Not isBranch Or IsRoutingField(CStr(field)) Or _
                IsAllowed(plan("Settings")("Fields")(field), "署への転記可否") Then
                If Not state("Columns").Exists(field) Then Err.Raise PLAN_ERROR, "BuildCaseJob", "Missing destination field: " & field
                If row > 0 Then oldValues.Add field, NormalizedWriteValue(plan("Settings")("Fields")(field), StateValue(state, row, CStr(field)))
                nextValues.Add field, values(field)
            End If
        End If
    Next field
    If row = 0 Then
        Set after = WriteDictionary()
        For Each field In nextValues.keys
            after.Add field, nextValues(field)
        Next field
    Else
        changes = FindChanges(oldValues, nextValues)
        If IsEmpty(changes) Then Exit Function
        Set before = WriteDictionary()
        Set after = WriteDictionary()
        For changeRow = LBound(changes, 1) To UBound(changes, 1)
            before.Add changes(changeRow, 1), changes(changeRow, 2)
            after.Add changes(changeRow, 1), changes(changeRow, 3)
        Next changeRow
    End If
    Set BuildCaseJob = CaseJob(candidate, Array(id, row = 0), Array(before, after))
End Function

Private Function CaseJob(ByVal candidate As Object, ByVal destination As Variant, ByVal values As Variant) As Object
    Dim job As Object
    Dim inputValues As Object

    Set inputValues = candidate("Values")
    Set job = WriteDictionary()
    job.Add "Identifier", destination(0)
    job.Add "Key", candidate("Key")
    job.Add "Office", candidate("Office")
    job.Add "CommonNumber", inputValues(COMMON_ID)
    job.Add "BranchNumber", inputValues(BRANCH_ID)
    job.Add "IsNew", destination(1)
    If Not CBool(destination(1)) Then job.Add "Before", values(0)
    job.Add "After", values(1)
    job.Add "SourceRow", candidate("SourceRow")
    Set CaseJob = job
End Function

Private Function IncludeWriteField(ByVal plan As Object, ByVal id As String, ByVal isNew As Boolean) As Boolean
    If isNew Then
        IncludeWriteField = True
        Exit Function
    End If
    If IsRoutingField(id) Then Exit Function
    Select Case plan("Operation")
        Case "Edit"
            If Not IsAllowed(RequireField(plan("Settings")("Fields"), id), "編集可否") Then
                Err.Raise PLAN_ERROR, "IncludeWriteField", "Editing is not allowed for: " & id
            End If
            IncludeWriteField = True
        Case "Weekly", "Sync"
            IncludeWriteField = plan("Allowed").Exists(id)
    End Select
End Function

Private Function WeeklyMapping(ByVal fields As Object, ByRef table As Variant) As Object
    Dim mapping As Object
    Dim field As Object
    Dim id As Variant
    Dim header As String
    Dim position As String
    Dim match As Long
    Dim column As Long
    Dim first As Long

    Set mapping = WriteDictionary()
    first = LBound(table, 1)
    For Each id In fields.keys
        Set field = fields(id)
        header = WriteText(field, "週次取込元の項目名")
        position = WriteText(field, "週次取込元の列位置")
        match = 0
        If Len(position) > 0 Then
            match = WeeklyColumnNumber(position)
            If match > UBound(table, 2) Or match < LBound(table, 2) Then
                Err.Raise PLAN_ERROR, "WeeklyMapping", "Source column is missing: " & id
            End If
            If Len(header) > 0 Then
                If StrComp(Trim$(CStr(table(first, match))), header, vbTextCompare) <> 0 Then
                    Err.Raise PLAN_ERROR, "WeeklyMapping", "Source position does not match its configured header: " & id
                End If
            End If
        ElseIf Len(header) > 0 Then
            For column = LBound(table, 2) To UBound(table, 2)
                If StrComp(Trim$(CStr(table(first, column))), header, vbTextCompare) = 0 Then
                    If match <> 0 Then Err.Raise PLAN_ERROR, "WeeklyMapping", "Ambiguous source header: " & header
                    match = column
                End If
            Next column
        End If
        If match > 0 Then
            mapping.Add id, match
        ElseIf IsAllowed(field, "週次取込必須") Or IsRoutingField(CStr(id)) Then
            Err.Raise PLAN_ERROR, "WeeklyMapping", "Required source header is missing: " & id
        End If
    Next id
    Set WeeklyMapping = mapping
End Function

Private Function WeeklyColumnNumber(ByVal letters As String) As Long
    Dim index As Long
    Dim digit As Long

    If Len(letters) > 3 Or UCase$(letters) Like "*[!A-Z]*" Then
        Err.Raise PLAN_ERROR, "WeeklyColumnNumber", "Invalid configured column: " & letters
    End If
    For index = 1 To Len(letters)
        digit = Asc(UCase$(Mid$(letters, index, 1))) - Asc("A") + 1
        WeeklyColumnNumber = WeeklyColumnNumber * 26 + digit
    Next index
End Function

Private Function TableInputs(ByRef table As Variant, ByVal rowSpec As Variant, ByVal mapping As Object) As Collection
    Dim result As New Collection
    Dim fields As Object
    Dim row As Long
    Dim column As Long
    Dim fieldIds As Variant
    Dim values() As Variant
    Dim hasValue As Boolean

    If mapping Is Nothing Then
        Set fields = BuildColumnIndex(table)
    Else
        Set fields = mapping
    End If
    If fields.count = 0 Then
        Set TableInputs = result
        Exit Function
    End If
    fieldIds = fields.keys
    ReDim values(0 To fields.count - 1)
    For row = CLng(rowSpec(0)) To UBound(table, 1)
        hasValue = False
        For column = 0 To UBound(values)
            values(column) = table(row, fields(fieldIds(column)))
            If Not IsEmpty(values(column)) Then hasValue = True
        Next column
        If hasValue Then result.Add Array(row + CLng(rowSpec(1)), Array(fieldIds, values))
    Next row
    Set TableInputs = result
End Function

Private Function AllowedFields(ByVal plan As Object, ByVal operation As String) As Object
    Dim fields As Object
    Dim policy As Object
    Dim result As Object
    Dim id As Variant
    Dim optionName As String
    Dim settingName As String
    Dim selected As Variant
    Dim field As Object

    Set fields = plan("Settings")("Fields")
    Set policy = plan("Policy")
    Set result = WriteDictionary()
    If operation = "Sync" Then
        optionName = "SyncFields"
        settingName = "全体への同期可否"
    Else
        optionName = "WeeklyFields"
        settingName = "週次取込時の更新可否"
    End If
    If policy.Exists(optionName) Then
        selected = policy(optionName)
    Else
        selected = fields.keys
    End If
    For Each id In selected
        Set field = RequireField(fields, CStr(id))
        If Not IsRoutingField(CStr(id)) Then
            If IsAllowed(field, settingName) Or policy.Exists(optionName) Then
                If WriteText(field, settingName) = "×" Then
                    Err.Raise PLAN_ERROR, "AllowedFields", "Field explicitly prohibited: " & id
                End If
                result.Add id, True
            End If
        End If
    Next id
    If result.count = 0 Then Err.Raise PLAN_ERROR, "AllowedFields", "Configure allowed fields: " & optionName
    Set AllowedFields = result
End Function

Private Function PlanningState(ByVal plan As Object, ByVal id As String) As Object
    Dim states As Object
    Dim snapshot As Object
    Dim state As Object
    Dim fields As Object
    Dim headers As Object
    Dim columns As Object
    Dim field As Variant
    Dim heading As String
    Dim reader As LedgerPlanRows

    Set states = plan("States")
    If Not states.Exists(id) Then
        Set snapshot = GetLedger(id)
        Set state = WriteDictionary()
        Set fields = plan("Settings")("Fields")
        Set headers = snapshot("Columns")
        Set columns = WriteDictionary()
        For Each field In fields.keys
            heading = FieldHeader(fields, CStr(field))
            If headers.Exists(heading) Then columns.Add field, headers(heading)
        Next field
        state.Add "Snapshot", snapshot
        Set reader = New LedgerPlanRows
        reader.Bind snapshot
        state.Add "Reader", reader
        state.Add "Columns", columns
        states.Add id, state
    End If
    Set PlanningState = states(id)
End Function

Private Function StateValue(ByVal state As Object, ByVal row As Long, ByVal id As String) As Variant
    Dim reader As LedgerPlanRows
    Dim columns As Object

    Set columns = state("Columns")
    If Not columns.Exists(id) Then Err.Raise PLAN_ERROR, "StateValue", "Missing ledger field: " & id
    Set reader = state("Reader")
    StateValue = reader.ValueAt(row, columns(id))
End Function

Private Function NormalizeInput(ByVal fields As Object, ByVal inputValues As Variant, Optional ByVal normalize As Boolean = True) As Object
    Dim values As Object
    Dim name As Variant
    Dim id As String
    Dim field As Object
    Dim fieldIds As Variant
    Dim rawValues As Variant
    Dim column As Long
    Dim inputRecord As Object

    Set values = WriteDictionary()
    If IsArray(inputValues) Then
        fieldIds = inputValues(0)
        rawValues = inputValues(1)
        For column = LBound(fieldIds) To UBound(fieldIds)
            id = ResolveFieldId(fields, CStr(fieldIds(column)))
            values.Add id, rawValues(column)
        Next column
        Set NormalizeInput = values
        Exit Function
    End If

    Set inputRecord = inputValues
    For Each name In inputRecord.keys
        id = ResolveFieldId(fields, CStr(name))
        Set field = fields(id)
        If IsRoutingField(id) Or Not normalize Then
            values.Add id, inputRecord(name)
        Else
            values.Add id, NormalizedWriteValue(field, inputRecord(name))
        End If
    Next name
    Set NormalizeInput = values
End Function

Private Function ResolveFieldId(ByVal fields As Object, ByVal name As String) As String
    Dim id As Variant

    If fields.Exists(name) Then
        ResolveFieldId = CStr(fields(name)("項目識別名"))
        Exit Function
    End If
    For Each id In fields.keys
        If StrComp(FieldHeader(fields, CStr(id)), name, vbTextCompare) = 0 Then
            If Len(ResolveFieldId) > 0 Then Err.Raise PLAN_ERROR, "ResolveFieldId", "Ambiguous input header: " & name
            ResolveFieldId = id
        End If
    Next id
    If Len(ResolveFieldId) = 0 Then Err.Raise PLAN_ERROR, "ResolveFieldId", "Unknown input field: " & name
End Function

Private Function StoredKeyPart(ByVal value As Variant, ByVal width As Long) As String
    If VarType(value) = vbString Then
        StoredKeyPart = NormalizeText(value)
    Else
        StoredKeyPart = Format$(value, String$(width, "0"))
    End If
End Function

Private Function IsRoutingField(ByVal id As String) As Boolean
    IsRoutingField = id = COMMON_ID Or id = BRANCH_ID Or id = OFFICE_ID
End Function

Private Sub RejectIdentityField(ByVal id As String)
    If IsRoutingField(id) Then Err.Raise PLAN_ERROR, "PlanLedgerEdit", "Key and office cannot be changed in an ordinary edit."
End Sub

Private Function RoleIdentifier(ByVal addresses As Object, ByVal role As String) As String
    Dim id As Variant

    For Each id In addresses.keys
        If StrComp(Trim$(CStr(addresses(id)("ファイルの役割"))), role, vbTextCompare) = 0 Then
            If Len(RoleIdentifier) > 0 Then Err.Raise PLAN_ERROR, "RoleIdentifier", "More than one configured " & role
            RoleIdentifier = id
        End If
    Next id
    If Len(RoleIdentifier) = 0 Then Err.Raise PLAN_ERROR, "RoleIdentifier", "Missing ledger role: " & role
End Function

Public Function LedgerBranchIdentifier(ByVal addresses As Object, ByVal office As String) As String
    Dim id As Variant
    Dim entry As Object

    office = NormalizeText(office)
    If Len(office) = 0 Then Err.Raise PLAN_ERROR, "LedgerBranchIdentifier", "Office is empty."
    For Each id In addresses.keys
        Set entry = addresses(id)
        If StrComp(Trim$(CStr(entry("ファイルの役割"))), "Branch", vbTextCompare) = 0 Then
            If StrComp(NormalizeText(WriteText(entry, "署名")), office, vbTextCompare) = 0 Then
                If Len(LedgerBranchIdentifier) > 0 Then Err.Raise PLAN_ERROR, "LedgerBranchIdentifier", "Ambiguous office: " & office
                LedgerBranchIdentifier = id
            End If
        End If
    Next id
    If Len(LedgerBranchIdentifier) = 0 Then Err.Raise PLAN_ERROR, "LedgerBranchIdentifier", "Unknown office: " & office
End Function

Public Function UniqueCaseRow(ByVal snapshot As Object, ByVal key As String) As Long
    Dim index As Object
    Dim hits As Collection

    Set index = snapshot("RowsByKey")
    If index.Exists(key) Then
        Set hits = index(key)
        If hits.count <> 1 Then Err.Raise PLAN_ERROR, "UniqueCaseRow", "Duplicate destination key."
        UniqueCaseRow = hits(1)
    End If
End Function

Public Sub CheckTransfer(ByVal value As Variant)
    If IsError(value) Or IsNull(value) Then Err.Raise PLAN_ERROR, "CheckTransfer", "Transfer date cannot be verified."
    If Len(NormalizeText(value)) > 0 Then Err.Raise PLAN_ERROR, "CheckTransfer", "Transfer date is populated; update prohibited."
End Sub

Public Sub RequireWritableLedger(ByVal policy As Object, ByVal id As String)
    Dim allowed As Object

    If IsPartTime(policy) Then Err.Raise PLAN_ERROR, "RequireWritableLedger", "Part-time input cannot write ledgers."
    If Not policy.Exists("WritableLedgers") Then Err.Raise PLAN_ERROR, "RequireWritableLedger", "No ledger permissions supplied."
    Set allowed = policy("WritableLedgers")
    If Not allowed.Exists(id) Then Err.Raise PLAN_ERROR, "RequireWritableLedger", "Permission denied: " & id
    If Not CBool(allowed(id)) Then Err.Raise PLAN_ERROR, "RequireWritableLedger", "Permission denied: " & id
End Sub

Private Function IsPartTime(ByVal policy As Object) As Boolean
    Select Case LCase$(WriteText(policy, "Role"))
        Case "fulltime"
        Case "parttime"
            IsPartTime = True
        Case Else
            Err.Raise PLAN_ERROR, "IsPartTime", "Configure the operator role explicitly."
    End Select
End Function

Public Function SelectedColumns(ByVal columns As Object, ByVal fields As Object, ByVal ids As Object) As Object
    Dim result As Object
    Dim id As Variant
    Dim header As String

    Set result = WriteDictionary()
    For Each id In ids.keys
        header = FieldHeader(fields, CStr(id))
        If Not columns.Exists(header) Then Err.Raise PLAN_ERROR, "SelectedColumns", "Missing header: " & header
        result.Add id, columns(header)
    Next id
    Set SelectedColumns = result
End Function

Private Function RequireField(ByVal fields As Object, ByVal id As String) As Object
    If Not fields.Exists(id) Then Err.Raise PLAN_ERROR, "RequireField", "Unknown field: " & id
    Set RequireField = fields(id)
End Function

Public Function FieldHeader(ByVal fields As Object, ByVal id As String) As String
    FieldHeader = WriteText(RequireField(fields, id), "項目名")
    If Len(FieldHeader) = 0 Then Err.Raise PLAN_ERROR, "FieldHeader", "Missing field header: " & id
End Function

Public Function NormalizedWriteValue(ByVal field As Object, ByVal value As Variant) As Variant
    If IsError(value) Or IsNull(value) Or IsObject(value) Or IsArray(value) Then
        Err.Raise PLAN_ERROR, "NormalizedWriteValue", "Invalid value for " & field("項目識別名")
    End If
    If IsEmpty(value) Then Exit Function
    If VarType(value) = vbString Then
        If Len(value) = 0 Then Exit Function
    End If
    Select Case LCase$(WriteText(field, "データ変換種別"))
        Case "date"
            NormalizedWriteValue = NormalizeDate(value)
        Case "number"
            NormalizedWriteValue = NormalizeNumber(value)
        Case "text"
            NormalizedWriteValue = NormalizeText(value)
        Case "preserve"
            If VarType(value) = vbDate Then
                NormalizedWriteValue = NormalizeDate(value)
            Else
                NormalizedWriteValue = value
            End If
        Case Else
            Err.Raise PLAN_ERROR, "NormalizedWriteValue", "Unknown conversion: " & field("項目識別名")
    End Select
End Function

Private Function IsAllowed(ByVal record As Object, ByVal field As String) As Boolean
    IsAllowed = WriteText(record, field) = "○"
End Function

Public Function WriteText(ByVal record As Object, ByVal field As String) As String
    If record.Exists(field) Then WriteText = Trim$(CStr(record(field)))
End Function

Public Function WriteDictionary() As Object
    Set WriteDictionary = CreateObject("Scripting.Dictionary")
    WriteDictionary.CompareMode = vbTextCompare
End Function

Private Function SingleValue(ByVal value As Variant) As Object
    Set SingleValue = WriteDictionary()
    SingleValue.Add "Value", value
End Function

Public Sub RequireReplayFields(ByVal plan As Object, ByVal job As Object)
    Dim field As Variant
    Dim address As Object
    Dim isBranch As Boolean

    If plan("Operation") = "Restore" Then Exit Sub
    If plan("Operation") = "Weekly" Or plan("Operation") = "Sync" Then
        If Not plan.Exists("Allowed") Then plan.Add "Allowed", AllowedFields(plan, plan("Operation"))
    End If
    Set address = plan("Settings")("Address")(job("Identifier"))
    isBranch = StrComp(WriteText(address, "ファイルの役割"), "Branch", vbTextCompare) = 0
    For Each field In job("After").keys
        If Not IncludeWriteField(plan, CStr(field), CBool(job("IsNew"))) Then
            Err.Raise PLAN_ERROR, "RequireReplayFields", "Replay field is no longer permitted: " & field
        End If
        If isBranch And Not IsRoutingField(CStr(field)) Then
            If Not IsAllowed(plan("Settings")("Fields")(field), "署への転記可否") Then
                Err.Raise PLAN_ERROR, "RequireReplayFields", "Replay branch field is no longer permitted: " & field
            End If
        End If
    Next field
End Sub


