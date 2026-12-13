Attribute VB_Name = "LedgerProduction"
Option Explicit

Public Sub StartLedgerSystem()
    On Error GoTo Failed
    ShowLedgerSystem ThisWorkbook, ProductionOptions(ThisWorkbook)
    Exit Sub
Failed:
    MsgBox Err.Description, vbExclamation, "管理簿Sys 起動停止"
End Sub

Private Function ProductionOptions(ByVal book As Workbook) As Object
    Dim settings As Object, fields As Object, ops As Object, addresses As Object
    Dim options As Object, display As Object, editable As Object, policy As Object
    Dim id As Variant, dateId As String
    If Len(CStr(book.Worksheets("Address").Cells(2, 1).Value2)) = 0 Then ConfigurationError "Addressの管理簿設定"
    If Len(CStr(book.Worksheets("Fields").Cells(2, 1).Value2)) = 0 Then ConfigurationError "Fieldsの項目定義"
    Set settings = LoadLedgerSettings(book)
    Set fields = settings("Fields")
    Set ops = settings("Operations")
    Set addresses = settings("Address")
    CheckProductionAddresses addresses
    Set policy = ProductionPolicy(book.Worksheets("Operators"), ops, settings)
    Set options = WriteDictionary()
    Set display = WriteDictionary()
    Set editable = WriteDictionary()
    For Each id In fields.Keys
        If WriteText(fields(id), "編集可否") = "○" Then editable.Add id, True
    Next id
    display.Add "FieldIds", ProductionFields(ops, "一覧項目ID", fields)
    display.Add "ColumnWidths", ProductionWidths(ProductionSetting(ops, "一覧列幅"), display("FieldIds"))
    dateId = ProductionSetting(ops, "抽出日付項目ID")
    RequireDateField fields, dateId
    RequireDateField fields, ProductionSetting(ops, "未済の判定に使う完了日項目ID")
    options.Add "Policy", policy
    options.Add "Display", display
    options.Add "EditableFields", editable
    options.Add "DetailFields", ProductionFields(ops, "詳細配置項目ID", fields, True)
    options.Add "RegisterFields", ProductionFields(ops, "登録配置項目ID", fields, True)
    options.Add "ExtractDateField", dateId
    options.Add "PresetSheet", book.Worksheets("ExtractPresets")
    options.Add "DraftSheet", book.Worksheets("LedgerDrafts")
    options.Add "CalendarMacro", ProductionSetting(ops, "カレンダーマクロ", False)
    Randomize
    options.Add "SessionId", policy("Safety")("Actor") & "-" & Format$(Now, "yyyymmddhhnnss") & "-" & _
                            Format$(CLng(Timer * 1000), "00000000") & "-" & Hex$(CLng(Rnd * 2147483646#))
    policy("Safety")("OperationId") = CStr(options("SessionId")) & "-0"
    Set ProductionOptions = options
End Function

Private Function ProductionPolicy(ByVal sheet As Worksheet, ByVal ops As Object, ByVal settings As Object) As Object
    Dim roles As Object, actor As Object, policy As Object, grants As Object
    Dim account As String, domain As String, role As String, id As Variant, ids As String
    Dim operatorTable As Variant
    Dim addresses As Object, fields As Object, flags As Object
    Set addresses = settings("Address")
    Set fields = settings("Fields")
    operatorTable = ReadTable(sheet.Parent, sheet.Name, "A1")
    Set roles = TableToDictionary(operatorTable, "Windowsアカウント")
    account = Trim$(Environ$("USERNAME"))
    domain = Trim$(Environ$("USERDOMAIN"))
    If Len(account) = 0 Or Len(domain) = 0 Then ConfigurationError "Windowsアカウント"
    account = domain & "\" & account
    If Not roles.Exists(account) Then ConfigurationError "OperatorsのWindowsアカウント登録"
    Set actor = roles(account)
    role = WriteText(actor, "職員区分")
    If role <> "FullTime" And role <> "PartTime" Then ConfigurationError "Operatorsの職員区分"
    If Len(WriteText(actor, "操作者ID")) = 0 Then ConfigurationError "Operatorsの操作者ID"
    Set policy = WriteDictionary()
    Set grants = WriteDictionary()
    policy.Add "Role", role
    policy.Add "WritableLedgers", grants
    policy.Add "RequiredFields", ProductionFields(ops, "登録必須項目ID", fields)
    policy.Add "Safety", ProductionSafety(ops, WriteText(actor, "操作者ID"))
    If role = "FullTime" Then
        ids = WriteText(actor, "書込み許可管理簿ID")
        If Len(ids) = 0 Then ConfigurationError "Operatorsの書込み許可管理簿ID"
        For Each id In Split(ids, "|")
            id = Trim$(CStr(id))
            If Not addresses.Exists(id) Then ConfigurationError "書込み許可管理簿ID " & id
            If StrComp(WriteText(addresses(id), "ファイルの役割"), "Source", vbTextCompare) = 0 Then _
                ConfigurationError "取込元への書込み許可 " & id
            grants(id) = True
        Next id
        policy.Add "TransferDateField", ProductionSetting(ops, "署移送日項目ID")
        RequireDateField fields, policy("TransferDateField")
        RequireUpdateFields fields
        If WriteText(actor, "復元許可") = "○" Then
            Set flags = WriteDictionary()
            For Each id In ProductionFields(ops, "復元許可項目ID", fields)
                flags.Add id, True
            Next id
            policy.Add "CanRestore", True
            policy.Add "RestoreFields", flags
        End If
    End If
    Set ProductionPolicy = policy
End Function

Private Sub RequireUpdateFields(ByVal fields As Object)
    Dim id As Variant, hasWeekly As Boolean, hasSync As Boolean
    For Each id In fields.Keys
        If WriteText(fields(id), "週次取込時の更新可否") = "○" Then hasWeekly = True
        If WriteText(fields(id), "全体への同期可否") = "○" Then hasSync = True
    Next id
    If Not hasWeekly Then ConfigurationError "Fieldsの週次取込時の更新可否"
    If Not hasSync Then ConfigurationError "Fieldsの全体への同期可否"
End Sub

Private Function ProductionSafety(ByVal ops As Object, ByVal actor As String) As Object
    Dim context As Object, pair As Variant, name As String, tabs As Object, item As Variant
    Set context = WriteDictionary()
    Set tabs = WriteDictionary()
    context.Add "Actor", actor
    For Each pair In Array(Array("Folder", "安全管理フォルダURL"), Array("File", "安全管理ファイル名"), _
        Array("JournalSheet", "復旧情報シート"), Array("OperationsSheet", "操作ログシート"), _
        Array("ChangesSheet", "変更ログシート"), Array("BackupSheet", "バックアップシート"), _
        Array("RetentionMode", "バックアップ保持方式"))
        name = ProductionSetting(ops, CStr(pair(1)))
        context.Add pair(0), name
        If Right$(CStr(pair(0)), 5) = "Sheet" Then
            If tabs.Exists(name) Then ConfigurationError "安全管理のシート名重複"
            tabs.Add name, True
        End If
    Next pair
    If Left$(LCase$(CStr(context("Folder"))), 8) <> "https://" Then ConfigurationError "安全管理フォルダURL（直接HTTPS）"
    If context("RetentionMode") <> "Calendar" And context("RetentionMode") <> "CaptureDays" Then _
        ConfigurationError "バックアップ保持方式（Calendar または CaptureDays）"
    name = ProductionSetting(ops, "バックアップ追加シート", False)
    If Len(name) > 0 Then
        For Each item In Split(name, "|")
            If Len(Trim$(item)) = 0 Or tabs.Exists(item) Then ConfigurationError "バックアップ追加シート"
            tabs.Add item, True
        Next item
        context.Add "BackupSheets", Split(name, "|")
    End If
    Set ProductionSafety = context
End Function

Private Sub CheckProductionAddresses(ByVal addresses As Object)
    Dim id As Variant, record As Object, masters As Long, sources As Long, branches As Long
    For Each id In addresses.Keys
        Set record = addresses(id)
        If Left$(LCase$(WriteText(record, "フォルダURL")), 8) <> "https://" Then ConfigurationError "Addressの直接HTTPS URL " & id
        If Len(WriteText(record, "ファイル名")) = 0 Or Len(WriteText(record, "シート名")) = 0 Then _
            ConfigurationError "Addressのファイル名・シート名 " & id
        Select Case LCase$(WriteText(record, "ファイルの役割"))
            Case "master": masters = masters + 1
            Case "branch": branches = branches + 1
            Case "source": sources = sources + 1
        End Select
    Next id
    If masters <> 1 Or branches = 0 Or sources <> 1 Then ConfigurationError "Addressの全体・署別・週次取込元の設定"
End Sub

Private Function ProductionSetting(ByVal ops As Object, ByVal key As String, Optional ByVal required As Boolean = True) As String
    If ops.Exists(key) Then ProductionSetting = WriteText(ops(key), "設定値")
    If required And Len(ProductionSetting) = 0 Then ConfigurationError "Operationsの" & key
End Function

Private Function ProductionFields(ByVal ops As Object, ByVal key As String, ByVal fields As Object, _
                                  Optional ByVal allowEmptySlots As Boolean = False) As Variant
    Dim ids As Variant, index As Long, id As String, seen As Object
    ids = Split(ProductionSetting(ops, key), "|")
    Set seen = WriteDictionary()
    For index = LBound(ids) To UBound(ids)
        id = Trim$(ids(index))
        If Len(id) > 0 Or Not allowEmptySlots Then
            If Not fields.Exists(id) Or seen.Exists(id) Then ConfigurationError key & " " & id
            seen.Add id, True
        End If
        ids(index) = id
    Next index
    If allowEmptySlots Then
        If UBound(ids) >= 64 Or seen.Count = 0 Then ConfigurationError key & " の項目数"
    End If
    ProductionFields = ids
End Function

Private Function ProductionWidths(ByVal text As String, ByVal ids As Variant) As String
    Dim sizes As Variant, size As Variant
    sizes = Split(text, ";")
    If UBound(sizes) <> UBound(ids) Then ConfigurationError "一覧列幅の件数"
    For Each size In sizes
        If Not IsNumeric(size) Then ConfigurationError "一覧列幅"
        If CDbl(size) <= 0 Then ConfigurationError "一覧列幅"
    Next size
    ProductionWidths = text
End Function

Private Sub RequireDateField(ByVal fields As Object, ByVal id As String)
    If Not fields.Exists(id) Then ConfigurationError "日付項目ID " & id
    If StrComp(WriteText(fields(id), "データ変換種別"), "Date", vbTextCompare) <> 0 Then ConfigurationError "日付項目ID " & id
End Sub

Private Sub ConfigurationError(ByVal item As String)
    Err.Raise vbObjectError + 860, "StartLedgerSystem", "設定を確認してください。 " & item
End Sub