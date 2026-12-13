Attribute VB_Name = "LedgerGroupOne"
Option Explicit

Private Const LEDGER_ERROR As Long = vbObjectError + 710
Private Const FOLDER_FIELD As String = "フォルダURL"
Private Const FILE_FIELD As String = "ファイル名"
Private Const SHEET_FIELD As String = "シート名"
Private Const ROLE_FIELD As String = "ファイルの役割"
Private Const HEADER_FIELD As String = "見出し行"
Private Const START_FIELD As String = "データ開始行"

Private configuration As Object
Private ledgers As Object

Public Function LoadLedgerSettings(ByVal settingsBook As Workbook) As Object
    Dim result As Object
    Dim addresses As Object
    Dim fields As Object
    Dim operations As Object
    Dim entry As Object
    Dim operationId As Variant
    Dim identifier As Variant
    Dim keyHeaders As Variant

    Set addresses = ReadSettingsTable(settingsBook, "Address", "識別名")
    Set fields = ReadSettingsTable(settingsBook, "Fields", "項目識別名")
    Set operations = ReadSettingsTable(settingsBook, "Operations", "設定")
    If operations.count = 0 Then Err.Raise LEDGER_ERROR, "LoadLedgerSettings", "Operations is empty."
    For Each operationId In operations.keys
        Set entry = operations(operationId)
        Exit For
    Next operationId
    If Not entry.Exists("設定値") Then Err.Raise LEDGER_ERROR, "LoadLedgerSettings", "Missing Operations value column."

    For Each identifier In addresses.keys
        Set entry = addresses(identifier)
        Select Case LCase$(SettingText(entry, ROLE_FIELD))
            Case "master", "branch"
                ValidateLedgerAddress entry
            Case "source"
                ' Address also contains the import source for later groups.
            Case Else
                Err.Raise LEDGER_ERROR, "LoadLedgerSettings", "Invalid file role for " & identifier
        End Select
    Next identifier

    keyHeaders = LedgerKeyHeaders(fields)
    Set result = CreateObject("Scripting.Dictionary")
    result.Add "Address", addresses
    result.Add "Fields", fields
    result.Add "Operations", operations
    result.Add "KeyHeaders", keyHeaders
    Set LoadLedgerSettings = result
End Function

Private Function ReadSettingsTable(ByVal settingsBook As Workbook, ByVal sheetName As String, _
                                   ByVal keyHeader As String) As Object
    Dim values As Variant

    values = ReadTable(settingsBook, sheetName, "A1")
    Set ReadSettingsTable = TableToDictionary(values, keyHeader)
End Function

Private Function SettingText(ByVal entry As Object, ByVal fieldName As String) As String
    If Not entry.Exists(fieldName) Then
        Err.Raise LEDGER_ERROR, "SettingText", "Missing setting: " & fieldName
    End If
    SettingText = Trim$(CStr(entry(fieldName)))
    If Len(SettingText) = 0 Then
        Err.Raise LEDGER_ERROR, "SettingText", "Empty setting: " & fieldName
    End If
End Function

Private Sub ValidateLedgerAddress(ByVal entry As Object)
    Dim folder As String
    Dim fileName As String
    Dim sheetName As String
    Dim headerRow As Long
    Dim firstRow As Long

    folder = SettingText(entry, FOLDER_FIELD)
    fileName = SettingText(entry, FILE_FIELD)
    sheetName = SettingText(entry, SHEET_FIELD)
    If InStr(fileName, "/") > 0 Or InStr(fileName, "\") > 0 Or InStr(fileName, ":") > 0 Then
        Err.Raise LEDGER_ERROR, "ValidateLedgerAddress", "Enter a file name in " & FILE_FIELD
    End If
    headerRow = SettingRow(entry, HEADER_FIELD)
    firstRow = SettingRow(entry, START_FIELD)
    If firstRow <= headerRow Then
        Err.Raise LEDGER_ERROR, "ValidateLedgerAddress", "The first data row must follow the header."
    End If
End Sub

Private Function SettingRow(ByVal entry As Object, ByVal fieldName As String) As Long
    Dim rowText As String

    rowText = SettingText(entry, fieldName)
    If Len(rowText) <= 7 And Not rowText Like "*[!0-9]*" Then
        SettingRow = CLng(rowText)
        If SettingRow >= 1 And SettingRow <= 1048576 Then Exit Function
    End If
    Err.Raise LEDGER_ERROR, "SettingRow", "Invalid worksheet row: " & fieldName
End Function

Private Function LedgerKeyHeaders(ByVal fields As Object) As Variant
    Dim identifier As Variant
    Dim entry As Object
    Dim headers(1 To 2) As String
    Dim orderText As String
    Dim keyOrder As Long

    For Each identifier In fields.keys
        Set entry = fields(identifier)
        If Not entry.Exists("照合キー順序") Then
            Err.Raise LEDGER_ERROR, "LedgerKeyHeaders", "Missing key order column."
        End If
        orderText = Trim$(CStr(entry("照合キー順序")))
        If Len(orderText) > 0 Then
            If orderText <> "1" And orderText <> "2" Then
                Err.Raise LEDGER_ERROR, "LedgerKeyHeaders", "Invalid key order: " & identifier
            End If
            keyOrder = CLng(orderText)
            If Len(headers(keyOrder)) > 0 Then
                Err.Raise LEDGER_ERROR, "LedgerKeyHeaders", "Duplicate key order: " & orderText
            End If
            headers(keyOrder) = SettingText(entry, "項目名")
        End If
    Next identifier
    If Len(headers(1)) = 0 Or Len(headers(2)) = 0 Or StrComp(headers(1), headers(2), vbTextCompare) = 0 Then
        Err.Raise LEDGER_ERROR, "LedgerKeyHeaders", "Specify two distinct key fields."
    End If
    LedgerKeyHeaders = headers
End Function

Public Function ReadLedger(ByVal address As Object) As Variant
    Dim book As Workbook
    Dim sheet As Worksheet
    Dim data As Variant

    On Error GoTo Failed
    Set book = OpenLedgerFile(address, True)
    Set sheet = book.Worksheets(SettingText(address, SHEET_FIELD))
    data = ReadLedgerSheet(sheet, address)
    CloseFile book
    ReadLedger = data
    Exit Function
Failed:
    RethrowFileError book, "ReadLedger"
End Function

Public Function ReadLedgerSheet(ByVal sheet As Worksheet, ByVal address As Object) As Variant
    Dim header As Long
    Dim lastColumn As Long
    Dim firstData As Long
    Dim bottom As Long
    Dim middle As Long
    Dim lower As Long
    Dim upper As Long
    Dim used As range

    header = SettingRow(address, HEADER_FIELD)
    firstData = SettingRow(address, START_FIELD)
    If header < 1 Or header >= firstData Or firstData > sheet.rows.count Then
        Err.Raise LEDGER_ERROR, "ReadLedgerSheet", "Invalid header or first data row."
    End If
    Set used = sheet.UsedRange
    lower = 1
    upper = used.column + used.columns.count - 1
    Do While lower < upper
        middle = lower + (upper - lower + 1) \ 2
        If Application.CountA(sheet.range(sheet.cells(header, middle), sheet.cells(header, upper))) > 0 Then
            lower = middle
        Else
            upper = middle - 1
        End If
    Loop
    lastColumn = lower

    bottom = header
    lower = firstData
    upper = used.row + used.rows.count - 1
    If upper >= lower Then
        If Application.CountA(sheet.range(sheet.cells(lower, 1), sheet.cells(upper, lastColumn))) > 0 Then
            Do While lower < upper
                middle = lower + (upper - lower + 1) \ 2
                If Application.CountA(sheet.range(sheet.cells(middle, 1), sheet.cells(upper, lastColumn))) > 0 Then
                    lower = middle
                Else
                    upper = middle - 1
                End If
            Loop
            bottom = lower
        End If
    End If
    ReadLedgerSheet = ReadRange(sheet.range(sheet.cells(header, 1), sheet.cells(bottom, lastColumn)))
End Function

Private Function OpenLedgerFile(ByVal address As Object, ByVal isReadOnly As Boolean) As Workbook
    Dim previousEvents As Boolean
    Dim previousSecurity As MsoAutomationSecurity
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String

    previousEvents = Application.EnableEvents
    previousSecurity = Application.AutomationSecurity
    On Error GoTo Failed
    Application.EnableEvents = False
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
    Set OpenLedgerFile = OpenFile(SettingText(address, FOLDER_FIELD), _
                                  SettingText(address, FILE_FIELD), isReadOnly)
Restore:
    Application.AutomationSecurity = previousSecurity
    Application.EnableEvents = previousEvents
    If errorNumber <> 0 Then
        On Error GoTo 0
        Err.Raise errorNumber, errorSource, errorDescription
    End If
    Exit Function
Failed:
    errorNumber = Err.number
    errorSource = Err.source
    errorDescription = Err.description
    Resume Restore
End Function

Public Function BuildLedgerSnapshot(ByRef data As Variant, ByVal address As Object, _
                                    ByVal keyHeaders As Variant) As Object
    Dim result As Object
    Dim columns As Object
    Dim rowsByKey As Object
    Dim headerRow As Long
    Dim firstDataIndex As Long

    Set columns = BuildColumnIndex(data)
    If Not columns.Exists(keyHeaders(1)) Or Not columns.Exists(keyHeaders(2)) Then
        Err.Raise LEDGER_ERROR, "BuildLedgerSnapshot", "Missing ledger key column."
    End If
    headerRow = SettingRow(address, HEADER_FIELD)
    firstDataIndex = LBound(data, 1) + SettingRow(address, START_FIELD) - headerRow
    Set rowsByKey = IndexLedgerRows(data, firstDataIndex, Array(columns(keyHeaders(1)), columns(keyHeaders(2))))

    Set result = CreateObject("Scripting.Dictionary")
    result.Add "Data", data
    result.Add "Columns", columns
    result.Add "RowsByKey", rowsByKey
    result.Add "Address", address
    result.Add "SheetRowOffset", headerRow - LBound(data, 1)
    result.Add "Role", SettingText(address, ROLE_FIELD)
    Set BuildLedgerSnapshot = result
End Function

Private Function IndexLedgerRows(ByRef data As Variant, ByVal firstDataIndex As Long, _
                                 ByVal keyColumns As Variant) As Object
    Dim result As Object
    Dim matchingRows As Collection
    Dim row As Long
    Dim commonColumn As Long
    Dim branchColumn As Long
    Dim key As String
    Dim errorDescription As String

    Set result = CreateObject("Scripting.Dictionary")
    commonColumn = keyColumns(0)
    branchColumn = keyColumns(1)
    On Error GoTo InvalidRow
    For row = firstDataIndex To UBound(data, 1)
        If HasLedgerRow(data, row) Then
            key = LedgerCaseKey(data(row, commonColumn), data(row, branchColumn))
            If result.Exists(key) Then
                Set matchingRows = result(key)
            Else
                Set matchingRows = New Collection
                result.Add key, matchingRows
            End If
            matchingRows.Add row
        End If
    Next row
    Set IndexLedgerRows = result
    Exit Function
InvalidRow:
    errorDescription = Err.description
    Err.Raise Err.number, "IndexLedgerRows", "Array row " & row & ": " & errorDescription
End Function

Private Function HasLedgerRow(ByRef data As Variant, ByVal row As Long) As Boolean
    Dim column As Long

    For column = LBound(data, 2) To UBound(data, 2)
        If Not IsEmpty(data(row, column)) Then
            If VarType(data(row, column)) <> vbString Then
                HasLedgerRow = True
                Exit Function
            End If
            If Len(data(row, column)) > 0 Then
                HasLedgerRow = True
                Exit Function
            End If
        End If
    Next column
End Function

Public Function LedgerCaseKey(ByVal commonNumber As Variant, ByVal branchNumber As Variant) As String
    LedgerCaseKey = BuildCompositeKey(Array(LedgerDigits(commonNumber, 13), LedgerDigits(branchNumber, 5)))
End Function

Private Function LedgerDigits(ByVal value As Variant, ByVal width As Long) As String
    Dim digits As String
    Dim number As Double
    Const LONG_LONG_TYPE As Long = 20

    Select Case VarType(value)
        Case vbString
            digits = NormalizeText(value)
        Case vbByte, vbInteger, vbLong, vbDouble, vbSingle, vbCurrency, vbDecimal, LONG_LONG_TYPE
            number = CDbl(value)
            If number < 0 Or number >= 10 ^ width Or number <> Fix(number) Then GoTo InvalidKey
            digits = NormalizeText(Format$(number, String$(width, "0")))
        Case Else
            GoTo InvalidKey
    End Select
    If Len(digits) <> width Or digits Like "*[!0-9]*" Then GoTo InvalidKey
    LedgerDigits = digits
    Exit Function
InvalidKey:
    Err.Raise LEDGER_ERROR, "LedgerDigits", "Expected " & width & " digits."
End Function

Public Sub ReloadLedgers(ByVal settingsBook As Workbook, Optional ByVal identifier As String = "")
    Dim nextSettings As Object
    Dim nextLedgers As Object
    Dim addresses As Object
    Dim address As Object
    Dim ledgerId As Variant
    Dim keyHeaders As Variant
    Dim snapshot As Object
    Dim data As Variant

    Set nextSettings = LoadLedgerSettings(settingsBook)
    Set addresses = nextSettings("Address")
    keyHeaders = nextSettings("KeyHeaders")
    Set nextLedgers = CreateObject("Scripting.Dictionary")
    nextLedgers.CompareMode = vbTextCompare
    identifier = Trim$(identifier)
    If Len(identifier) > 0 Then
        Set address = RequireLedgerAddress(nextSettings, identifier)
        If Not configuration Is Nothing Then
            If HaveLedgerSettingsChanged(configuration, nextSettings) Then identifier = ""
        End If
    End If
    If Len(identifier) > 0 Then
        If Not ledgers Is Nothing Then
            For Each ledgerId In ledgers.keys
                If StrComp(ledgerId, identifier, vbTextCompare) <> 0 Then
                    nextLedgers.Add ledgerId, ledgers(ledgerId)
                End If
            Next ledgerId
        End If
    End If

    For Each ledgerId In addresses.keys
        Set address = addresses(ledgerId)
        If IsLedgerAddress(address) Then
            If Len(identifier) = 0 Or StrComp(ledgerId, identifier, vbTextCompare) = 0 Then
                data = ReadLedger(address)
                Set snapshot = BuildLedgerSnapshot(data, address, keyHeaders)
                nextLedgers.Add ledgerId, snapshot
                data = Empty
            End If
        End If
    Next ledgerId
    Set ledgers = nextLedgers
    Set configuration = nextSettings
End Sub

Private Function HaveLedgerSettingsChanged(ByVal previousSettings As Object, _
                                           ByVal nextSettings As Object) As Boolean
    Dim tableName As Variant
    Dim previousTable As Object
    Dim nextTable As Object
    Dim recordId As Variant
    Dim previousRecord As Object
    Dim nextRecord As Object
    Dim fieldName As Variant

    HaveLedgerSettingsChanged = True
    For Each tableName In Array("Address", "Fields")
        Set previousTable = previousSettings(tableName)
        Set nextTable = nextSettings(tableName)
        If previousTable.count <> nextTable.count Then Exit Function

        For Each recordId In previousTable.keys
            If Not nextTable.Exists(recordId) Then Exit Function
            Set previousRecord = previousTable(recordId)
            Set nextRecord = nextTable(recordId)
            If previousRecord.count <> nextRecord.count Then Exit Function
            For Each fieldName In previousRecord.keys
                If Not nextRecord.Exists(fieldName) Then Exit Function
            Next fieldName
            If Not IsEmpty(FindChanges(previousRecord, nextRecord)) Then Exit Function
        Next recordId
    Next tableName
    HaveLedgerSettingsChanged = False
End Function

Private Function IsLedgerAddress(ByVal address As Object) As Boolean
    Select Case LCase$(SettingText(address, ROLE_FIELD))
        Case "master", "branch"
            IsLedgerAddress = True
    End Select
End Function

Private Function RequireLedgerAddress(ByVal settings As Object, ByVal identifier As String) As Object
    Dim addresses As Object
    Dim address As Object

    Set addresses = settings("Address")
    If addresses.Exists(identifier) Then
        Set address = addresses(identifier)
        If IsLedgerAddress(address) Then
            Set RequireLedgerAddress = address
            Exit Function
        End If
    End If
    Err.Raise LEDGER_ERROR, "RequireLedgerAddress", "Unknown ledger: " & identifier
End Function

Public Function GetLedger(ByVal identifier As String) As Object
    identifier = Trim$(identifier)
    If Not ledgers Is Nothing Then
        If ledgers.Exists(identifier) Then
            Set GetLedger = ledgers(identifier)
            Exit Function
        End If
    End If
    Err.Raise LEDGER_ERROR, "GetLedger", "Ledger is not loaded: " & identifier
End Function

Public Function GetLedgerSettings() As Object
    If configuration Is Nothing Then Err.Raise LEDGER_ERROR, "GetLedgerSettings", "Settings are not loaded."
    Set GetLedgerSettings = configuration
End Function

Public Function FindLedgerRows(ByVal identifier As String, ByVal commonNumber As Variant, _
                               ByVal branchNumber As Variant) As Collection
    Dim snapshot As Object
    Dim rowsByKey As Object
    Dim matchingRows As Collection
    Dim row As Variant
    Dim key As String

    Set snapshot = GetLedger(identifier)
    Set rowsByKey = snapshot("RowsByKey")
    key = LedgerCaseKey(commonNumber, branchNumber)
    Set FindLedgerRows = New Collection
    If rowsByKey.Exists(key) Then
        Set matchingRows = rowsByKey(key)
        For Each row In matchingRows
            FindLedgerRows.Add row
        Next row
    End If
End Function

Public Function LedgerSheetRow(ByVal identifier As String, ByVal arrayRow As Long) As Long
    Dim snapshot As Object

    Set snapshot = GetLedger(identifier)
    LedgerSheetRow = arrayRow + CLng(snapshot("SheetRowOffset"))
End Function

Public Sub SaveLedger(ByVal identifier As String, ByVal startCell As String, ByRef data As Variant)
    Dim book As Workbook
    Dim address As Object
    Dim sheet As Worksheet
    Dim target As range
    Dim previousEvents As Boolean
    Dim shouldRestoreEvents As Boolean

    On Error GoTo Failed
    Set address = RequireLedgerAddress(GetLedgerSettings(), Trim$(identifier))
    Set book = OpenLedgerFile(address, False)
    Set sheet = book.Worksheets(SettingText(address, SHEET_FIELD))
    Set target = LedgerWriteRange(sheet, startCell, data)
    previousEvents = Application.EnableEvents
    shouldRestoreEvents = True
    Application.EnableEvents = False
    WriteRange target, data
    CloseFile book, True
    Application.EnableEvents = previousEvents
    Exit Sub
Failed:
    If shouldRestoreEvents Then Application.EnableEvents = previousEvents
    RethrowFileError book, "SaveLedger"
End Sub

Private Function LedgerWriteRange(ByVal sheet As Worksheet, ByVal startCell As String, _
                                  ByRef data As Variant) As range
    Dim start As range
    Dim target As range
    Dim RowCount As Long
    Dim columnCount As Long
    Dim extraDimension As Long
    Dim dimensionError As Long
    Dim hasMergedCells As Variant

    RowCount = UBound(data, 1) - LBound(data, 1) + 1
    columnCount = UBound(data, 2) - LBound(data, 2) + 1
    On Error Resume Next
    extraDimension = UBound(data, 3)
    dimensionError = Err.number
    On Error GoTo 0
    If dimensionError <> 9 Or RowCount < 1 Or columnCount < 1 Then
        Err.Raise LEDGER_ERROR, "LedgerWriteRange", "Specify a nonempty two-dimensional array."
    End If
    Set start = sheet.range(startCell)
    If start.CountLarge <> 1 Or StrComp(start.address(False, False), _
                                        Replace(Trim$(startCell), "$", ""), vbTextCompare) <> 0 Then
        Err.Raise LEDGER_ERROR, "LedgerWriteRange", "Specify one A1 cell address."
    End If
    Set target = start.Resize(RowCount, columnCount)
    hasMergedCells = target.MergeCells
    If IsNull(hasMergedCells) Then Err.Raise LEDGER_ERROR, "LedgerWriteRange", "Merged target cells."
    If hasMergedCells Then Err.Raise LEDGER_ERROR, "LedgerWriteRange", "Merged target cells."
    Set LedgerWriteRange = target
End Function

Private Sub RethrowFileError(ByRef book As Workbook, ByVal operation As String)
    Dim errorNumber As Long
    Dim errorSource As String
    Dim errorDescription As String
    Dim cleanupDescription As String

    errorNumber = Err.number
    errorSource = Err.source
    errorDescription = Err.description
    Err.Clear
    On Error Resume Next
    CloseFile book
    If Err.number <> 0 Then cleanupDescription = " / CloseFile: " & Err.description
    On Error GoTo 0
    Err.Raise errorNumber, operation & " / " & errorSource, errorDescription & cleanupDescription
End Sub


