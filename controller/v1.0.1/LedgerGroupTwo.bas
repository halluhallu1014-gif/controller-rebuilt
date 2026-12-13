Attribute VB_Name = "LedgerGroupTwo"
Option Explicit

Private Const GROUP_TWO_ERROR As Long = vbObjectError + 720
Private Const PAGE_SIZE As Long = 100
Private Const COMPLETE_FIELD_SETTING As String = "未済の判定に使う完了日項目ID"

Public Function SearchLedger(ByVal query As String, Optional ByVal filters As Object) As Object
    Dim result As Object
    Dim data As Variant
    Dim rowMap As Variant
    Dim projection As Variant
    Dim conditions As Variant
    Dim hits As Variant
    Dim snapshot As Object

    Set result = NewLedgerResult(MasterIdentifier(), "Search")
    result.Add "Query", query
    result.Add "Filters", filters
    Set SearchLedger = result
    query = NormalizeText(query)
    If Len(query) = 0 Then Exit Function

    Set snapshot = result("Snapshot")
    data = snapshot("Data")
    rowMap = CaseRows(snapshot, UBound(data, 1))
    projection = SearchProjection(result, data, rowMap)
    conditions = TextConditions(projection, query)
    hits = FindRows(projection, conditions, False)
    If Not IsEmpty(hits) Then hits = FilterMatches(result, projection, hits)
    SetResultRows result, OriginalRows(hits, rowMap)
End Function

Private Function SearchProjection(ByVal result As Object, ByRef data As Variant, _
                                  ByRef rowMap As Variant) As Variant
    Dim filters As Object
    Dim fieldIds As Variant
    Dim office As String
    Dim completion As String
    Dim fieldId As Variant
    Dim indexes() As Long
    Dim projection() As Variant
    Dim position As Long
    Dim column As Long
    Dim sourceRow As Long
    Dim columnCount As Long

    Set filters = result("Filters")
    fieldIds = Array("PersonName")
    If Not filters Is Nothing Then
        If filters.Exists("NameFieldIds") Then fieldIds = filters("NameFieldIds")
        office = NormalizeText(OptionText(filters, "Office"))
        If filters.Exists("PendingOnly") Then
            If CBool(filters("PendingOnly")) Then completion = CompletionField(result)
        End If
    End If
    If Not IsArray(fieldIds) Then Err.Raise GROUP_TWO_ERROR, "SearchLedger", "Name fields must be an array."
    If UBound(fieldIds) < LBound(fieldIds) Then Err.Raise GROUP_TWO_ERROR, "SearchLedger", "Name fields are empty."

    columnCount = UBound(fieldIds) - LBound(fieldIds) + 1
    If Len(office) > 0 Then columnCount = columnCount + 1
    If Len(completion) > 0 Then columnCount = columnCount + 1
    ReDim projection(1 To RowCount(rowMap) + 1, 1 To columnCount)
    ReDim indexes(1 To UBound(projection, 2))
    For Each fieldId In fieldIds
        column = column + 1
        projection(1, column) = "Name" & column
        indexes(column) = FieldColumn(result, CStr(fieldId))
    Next fieldId
    If Len(office) > 0 Then
        column = column + 1
        projection(1, column) = "Office"
        indexes(column) = FieldColumn(result, "OfficeName")
    End If
    If Len(completion) > 0 Then
        column = column + 1
        projection(1, column) = "Completion"
        indexes(column) = FieldColumn(result, completion)
    End If

    For position = 1 To RowCount(rowMap)
        sourceRow = rowMap(position)
        For column = 1 To UBound(indexes)
            projection(position + 1, column) = NormalizeText(data(sourceRow, indexes(column)))
        Next column
    Next position
    SearchProjection = projection
End Function

Private Function TextConditions(ByRef projection As Variant, ByVal query As String) As Variant
    Dim conditions() As Variant
    Dim column As Long

    ReDim conditions(1 To UBound(projection, 2))
    For column = 1 To UBound(conditions)
        If left$(projection(1, column), 4) <> "Name" Then Exit For
        conditions(column) = Array(projection(1, column), "CONTAINS", query)
    Next column
    ReDim Preserve conditions(1 To column - 1)
    TextConditions = conditions
End Function

Private Function CompletionField(ByVal result As Object) As String
    Dim operations As Object
    Dim fields As Object

    Set operations = result("Settings")("Operations")
    If operations.Exists(COMPLETE_FIELD_SETTING) Then
        CompletionField = NormalizeText(operations(COMPLETE_FIELD_SETTING)("設定値"))
    End If
    If Len(CompletionField) = 0 Then
        Err.Raise GROUP_TWO_ERROR, "SearchLedger", "Configure the completion-date field for pending search."
    End If
    Set fields = result("Settings")("Fields")
    If Not fields.Exists(CompletionField) Then Err.Raise GROUP_TWO_ERROR, "SearchLedger", "Unknown completion-date field."
    If StrComp(OptionText(fields(CompletionField), "データ変換種別"), "Date", vbTextCompare) <> 0 Then
        Err.Raise GROUP_TWO_ERROR, "SearchLedger", "The completion field must be a date."
    End If
End Function

Private Function FilterMatches(ByVal result As Object, ByRef projection As Variant, _
                               ByRef hits As Variant) As Variant
    Dim filters As Object
    Dim criteria As Variant
    Dim office As String
    Dim isPending As Boolean
    Dim matches As Variant
    Dim allowed() As Boolean
    Dim hit As Variant
    Dim output() As Long
    Dim count As Long

    Set filters = result("Filters")
    If Not filters Is Nothing Then
        office = NormalizeText(OptionText(filters, "Office"))
        If filters.Exists("PendingOnly") Then isPending = CBool(filters("PendingOnly"))
    End If
    If Len(office) > 0 Then criteria = Array(Array("Office", "EQ", office))
    If isPending Then
        If IsEmpty(criteria) Then
            criteria = Array(Array("Completion", "BLANK", Empty))
        Else
            criteria = Array(criteria(0), Array("Completion", "BLANK", Empty))
        End If
    End If
    If IsEmpty(criteria) Then
        FilterMatches = hits
        Exit Function
    End If

    matches = FindRows(projection, criteria)
    If IsEmpty(matches) Then Exit Function
    ReDim allowed(1 To UBound(projection, 1))
    For Each hit In matches
        allowed(hit) = True
    Next hit
    ReDim output(1 To RowCount(hits))
    For Each hit In hits
        If allowed(hit) Then
            count = count + 1
            output(count) = hit
        End If
    Next hit
    If count = 0 Then Exit Function
    ReDim Preserve output(1 To count)
    FilterMatches = output
End Function

Public Function ExtractLedger(ByVal criteria As Object) As Object
    Dim result As Object
    Dim data As Variant
    Dim rows As Variant
    Dim projection() As Variant
    Dim conditions As Variant
    Dim badDates As Collection
    Dim firstDate As Variant
    Dim lastDate As Variant
    Dim fieldId As String
    Dim office As String
    Dim dateColumn As Long
    Dim officeColumn As Long
    Dim position As Long
    Dim sourceRow As Long
    Dim dayValue As Variant

    Set result = NewLedgerResult(MasterIdentifier(), "Extract")
    Set ExtractLedger = result
    result.Add "Criteria", criteria
    Set badDates = New Collection
    result.Add "InvalidDates", badDates
    ExtractionBounds criteria, firstDate, lastDate
    fieldId = OptionText(criteria, "DateFieldId")
    office = NormalizeText(OptionText(criteria, "Office"))
    If Not IsEmpty(firstDate) Or Not IsEmpty(lastDate) Then
        dateColumn = DateFieldColumn(result, fieldId)
    End If
    If Len(office) > 0 Then officeColumn = FieldColumn(result, "OfficeName")
    data = result("Snapshot")("Data")
    rows = CaseRows(result("Snapshot"), UBound(data, 1))
    If dateColumn = 0 And officeColumn = 0 Then
        SetResultRows result, rows
        Exit Function
    End If

    ReDim projection(1 To RowCount(rows) + 1, 1 To 2)
    projection(1, 1) = "Day"
    projection(1, 2) = "Office"
    For position = 1 To RowCount(rows)
        sourceRow = rows(position)
        If dateColumn > 0 Then
            dayValue = LedgerDate(data(sourceRow, dateColumn))
            If IsError(dayValue) Then badDates.Add sourceRow
            projection(position + 1, 1) = dayValue
        End If
        If officeColumn > 0 Then projection(position + 1, 2) = NormalizeText(data(sourceRow, officeColumn))
    Next position
    conditions = ExtractionConditions(firstDate, lastDate, office)
    SetResultRows result, OriginalRows(FindRows(projection, conditions), rows)
End Function

Private Function ExtractionConditions(ByVal firstDate As Variant, ByVal lastDate As Variant, _
                                      ByVal office As String) As Variant
    Dim conditions() As Variant
    Dim count As Long

    ReDim conditions(1 To 4)

    If Not IsEmpty(firstDate) Or Not IsEmpty(lastDate) Then
        count = count + 1
        conditions(count) = Array("Day", "NOTBLANK", Empty)
    End If
    If Not IsEmpty(firstDate) Then
        count = count + 1
        conditions(count) = Array("Day", "GE", firstDate)
    End If
    If Not IsEmpty(lastDate) Then
        count = count + 1
        conditions(count) = Array("Day", "LE", lastDate)
    End If
    If Len(office) > 0 Then
        count = count + 1
        conditions(count) = Array("Office", "EQ", office)
    End If
    ReDim Preserve conditions(1 To count)
    ExtractionConditions = conditions
End Function

Public Sub ExtractionBounds(ByVal criteria As Object, ByRef firstDate As Variant, _
                             ByRef lastDate As Variant, Optional ByVal allowCurrentBaseDate As Boolean = False)
    Dim dayCount As Variant
    Dim baseDate As Variant

    firstDate = Empty
    lastDate = Empty
    If criteria.Exists("FromDate") Then firstDate = NormalizeDate(criteria("FromDate"))
    If criteria.Exists("ToDate") Then lastDate = NormalizeDate(criteria("ToDate"))
    If Len(OptionText(criteria, "ElapsedDays")) > 0 Then
        dayCount = NormalizeNumber(criteria("ElapsedDays"))
        If dayCount < 0 Or dayCount <> Fix(dayCount) Then
            Err.Raise GROUP_TWO_ERROR, "ExtractionBounds", "Elapsed days must be a nonnegative integer."
        End If
        If Not IsEmpty(lastDate) Then Err.Raise GROUP_TWO_ERROR, "ExtractionBounds", "Use ToDate or ElapsedDays."
        If criteria.Exists("BaseDate") Then baseDate = NormalizeDate(criteria("BaseDate"))
        If IsEmpty(baseDate) Then
            If Not allowCurrentBaseDate Then Err.Raise GROUP_TWO_ERROR, "ExtractionBounds", "BaseDate is required."
            baseDate = NormalizeDate(Date)
        End If
        lastDate = NormalizeDate(baseDate - dayCount)
    End If
    If Not IsEmpty(firstDate) And Not IsEmpty(lastDate) Then
        If firstDate > lastDate Then Err.Raise GROUP_TWO_ERROR, "ExtractionBounds", "Date range is reversed."
    End If
End Sub

Private Function LedgerDate(ByVal value As Variant) As Variant
    On Error GoTo InvalidDate
    LedgerDate = NormalizeDate(value)
    Exit Function
InvalidDate:
    If Err.number <> 5 And Err.number <> 6 Then
        Err.Raise Err.number, Err.source, Err.description
    End If
    LedgerDate = CVErr(xlErrValue)
End Function

Public Sub SortLedgerResult(ByVal result As Object, ByVal sortConditions As Variant)
    Dim data As Variant
    Dim rows As Variant
    Dim projection As Variant
    Dim conditions As Variant
    Dim sorted As Variant

    RequireCurrent result
    rows = result("Rows")
    If IsEmpty(rows) Or IsEmpty(sortConditions) Then Exit Sub
    data = result("Snapshot")("Data")
    projection = SortProjection(result, sortConditions, data)
    conditions = ProjectedSortConditions(result, sortConditions)
    sorted = SortRows(projection, conditions)
    SetResultRows result, OriginalRows(sorted, rows)
    result("Sort") = sortConditions
End Sub

Private Function SortProjection(ByVal result As Object, ByVal sortConditions As Variant, _
                                ByRef data As Variant) As Variant
    Dim rows As Variant
    Dim projection() As Variant
    Dim condition As Variant
    Dim column As Long
    Dim dataColumn As Long
    Dim position As Long
    Dim isDate As Boolean

    rows = result("Rows")
    ReDim projection(1 To RowCount(rows) + 1, 1 To RowCount(sortConditions))
    For Each condition In sortConditions
        column = column + 1
        dataColumn = FieldColumn(result, CStr(condition(LBound(condition))))
        isDate = IsDateField(result, CStr(condition(LBound(condition))))
        projection(1, column) = "Sort" & column
        For position = 1 To RowCount(rows)
            If isDate Then
                projection(position + 1, column) = LedgerDate(data(rows(position), dataColumn))
            Else
                projection(position + 1, column) = data(rows(position), dataColumn)
            End If
        Next position
    Next condition
    SortProjection = projection
End Function

Private Function ProjectedSortConditions(ByVal result As Object, ByVal sortConditions As Variant) As Variant
    Dim conditions() As Variant
    Dim condition As Variant
    Dim index As Long
    Dim mode As String

    ReDim conditions(1 To RowCount(sortConditions))
    For Each condition In sortConditions
        index = index + 1
        mode = "AUTO"
        If UBound(condition) - LBound(condition) = 2 Then mode = CStr(condition(LBound(condition) + 2))
        If IsDateField(result, CStr(condition(LBound(condition)))) Then mode = "NUMBER"
        conditions(index) = Array("Sort" & index, condition(LBound(condition) + 1), mode)
    Next condition
    ProjectedSortConditions = conditions
End Function

Public Function LedgerPage(ByVal result As Object, Optional ByVal pageNumber As Long = 1, _
                            Optional ByVal options As Object) As Object
    Dim size As Long
    Dim totalPages As Long
    Dim startIndex As Long
    Dim take As Long
    Dim data As Variant
    Dim rows As Variant
    Dim detailRows As Variant
    Dim columns As Variant
    Dim headers As Variant
    Dim selectedRows() As Long
    Dim page As Object
    Dim index As Long
    Dim cellValues As Variant

    RequireCurrent result
    size = PAGE_SIZE
    If Not options Is Nothing Then
        If options.Exists("PageSize") Then size = options("PageSize")
    End If
    If size < 1 Then Err.Raise GROUP_TWO_ERROR, "LedgerPage", "Page size must be positive."
    rows = result("Rows")
    If RowCount(rows) > 0 Then totalPages = (RowCount(rows) - 1) \ size + 1

    Set page = CreateObject("Scripting.Dictionary")
    page.Add "Result", result
    page.Add "Total", RowCount(rows)
    page.Add "Pages", totalPages
    page.Add "PageSize", size
    page.Add "ColumnWidths", OptionText(options, "ColumnWidths")
    columns = DisplayColumns(result, options)
    headers = columns(0)

    If totalPages = 0 Then
        pageNumber = 0
    Else
        If pageNumber < 1 Or pageNumber > totalPages Then
            Err.Raise GROUP_TWO_ERROR, "LedgerPage", "Page is out of range."
        End If
        startIndex = (pageNumber - 1) * size
        take = RowCount(rows) - startIndex
        If take > size Then take = size
        ReDim selectedRows(1 To take)
        For index = 1 To take
            selectedRows(index) = rows(LBound(rows) + startIndex + index - 1)
        Next index
        data = result("Snapshot")("Data")
        detailRows = ExtractRows(data, selectedRows)
        cellValues = ExtractColumns(detailRows, columns(1))
        FormatPageValues result, columns(2), cellValues
    End If

    page.Add "Rows", Empty
    If totalPages > 0 Then page("Rows") = selectedRows
    page.Add "Headers", headers
    page.Add "Data", cellValues
    page.Add "Number", pageNumber
    result("Page") = pageNumber
    Set LedgerPage = page
End Function

Private Function DisplayColumns(ByVal result As Object, ByVal options As Object) As Variant
    Dim fields As Object
    Dim columns As Object
    Dim ids As Variant
    Dim id As Variant
    Dim headings() As Variant
    Dim indexes() As Long
    Dim fieldIds() As String
    Dim count As Long
    Dim heading As String
    Dim isExplicit As Boolean

    Set columns = result("Snapshot")("Columns")
    Set fields = result("Settings")("Fields")
    ids = fields.keys
    If Not options Is Nothing Then
        If options.Exists("FieldIds") Then
            ids = options("FieldIds")
            isExplicit = True
        End If
    End If
    If RowCount(ids) = 0 Then Err.Raise GROUP_TWO_ERROR, "LedgerPage", "No display fields."
    ReDim headings(1 To RowCount(ids))
    ReDim indexes(1 To RowCount(ids))
    ReDim fieldIds(1 To RowCount(ids))
    For Each id In ids
        heading = FieldHeading(result, CStr(id))
        If isExplicit Or columns.Exists(heading) Then
            count = count + 1
            headings(count) = heading
            indexes(count) = FieldColumn(result, CStr(id))
            fieldIds(count) = CStr(id)
        End If
    Next id
    If count = 0 Then Err.Raise GROUP_TWO_ERROR, "LedgerPage", "No display columns."
    ReDim Preserve headings(1 To count)
    ReDim Preserve indexes(1 To count)
    ReDim Preserve fieldIds(1 To count)
    DisplayColumns = Array(headings, indexes, fieldIds)
End Function

Private Sub FormatPageValues(ByVal result As Object, ByVal ids As Variant, ByRef data As Variant)
    Dim fields As Object
    Dim column As Long
    Dim row As Long
    Dim field As Object
    Dim displayFormat As String
    Dim isDate As Boolean
    Dim value As Variant

    Set fields = result("Settings")("Fields")
    For column = LBound(ids) To UBound(ids)
        Set field = fields(ids(column))
        displayFormat = OptionText(field, "表示形式")
        Select Case LCase$(CStr(ids(column)))
            Case "commonnumber": displayFormat = "0000000000000"
            Case "branchnumber": displayFormat = "00000"
        End Select
        If Len(displayFormat) > 0 Then
            isDate = IsDateField(result, ids(column))
            For row = LBound(data, 1) To UBound(data, 1)
                value = data(row, column)
                If isDate Then
                    value = LedgerDate(value)
                    If Not IsEmpty(value) And Not IsError(value) Then
                        If value < 61 Then value = value + 1
                        data(row, column) = Format$(CDate(value), displayFormat)
                    End If
                ElseIf Not IsError(value) And Not IsEmpty(value) Then
                    data(row, column) = Format$(value, displayFormat)
                End If
            Next row
        End If
    Next column
End Sub

Public Sub RenderLedgerPage(ByVal list As ExtendedListBox, ByVal page As Object)
    Dim headers As Variant
    Dim data As Variant

    RequireCurrent page("Result")
    headers = page("Headers")
    data = page("Data")
    list.SortOnHeaderClick = False
    list.columnCount = RowCount(headers)
    list.ColumnHeads = True
    list.SetHeaders headers
    If Len(page("ColumnWidths")) > 0 Then list.ColumnWidths = page("ColumnWidths")
    list.Clear
    If Not IsEmpty(data) Then list.list = data
End Sub

Public Function LedgerDetail(ByVal page As Object, ByVal listIndex As Long) As Object
    Dim result As Object
    Dim rows As Variant
    Dim detail As Object
    Dim snapshot As Object
    Dim allData As Variant
    Dim entry As Variant
    Dim fieldValues As Object
    Dim columns As Object
    Dim header As Variant
    Dim sourceRow As Long
    Dim commonNumber As Variant
    Dim branchNumber As Variant

    Set result = page("Result")
    RequireCurrent result
    rows = page("Rows")
    If listIndex < 0 Or listIndex >= RowCount(rows) Then
        Err.Raise GROUP_TWO_ERROR, "LedgerDetail", "Selection is out of range."
    End If
    sourceRow = rows(LBound(rows) + listIndex)
    Set snapshot = result("Snapshot")
    Set columns = snapshot("Columns")
    allData = snapshot("Data")
    entry = ExtractRows(allData, Array(sourceRow))
    Set fieldValues = CreateObject("Scripting.Dictionary")
    fieldValues.CompareMode = vbTextCompare
    For Each header In columns.keys
        fieldValues.Add header, entry(1, columns(header))
    Next header
    commonNumber = entry(1, FieldColumn(result, "CommonNumber"))
    branchNumber = entry(1, FieldColumn(result, "BranchNumber"))
    Set detail = CreateObject("Scripting.Dictionary")
    detail.Add "Result", result
    detail.Add "Identifier", result("Identifier")
    detail.Add "Row", sourceRow
    detail.Add "SheetRow", LedgerSheetRow(result("Identifier"), sourceRow)
    detail.Add "Fields", fieldValues
    detail.Add "Values", entry
    detail.Add "CommonNumber", commonNumber
    detail.Add "BranchNumber", branchNumber
    detail.Add "Key", LedgerCaseKey(commonNumber, branchNumber)
    result("SelectedRow") = sourceRow
    Set LedgerDetail = detail
End Function

Public Function RelatedLedgerCases(ByVal detail As Object) As Object
    Dim result As Object
    Dim data As Variant
    Dim rowMap As Variant
    Dim commonColumn As Long
    Dim projection() As Variant
    Dim position As Long
    Dim commonKey As Double
    Dim sourceRow As Long

    RequireCurrent detail("Result")
    Set result = NewLedgerResult(detail("Identifier"), "Related")
    result.Add "AnchorRow", detail("Row")
    data = result("Snapshot")("Data")
    rowMap = CaseRows(result("Snapshot"), UBound(data, 1))
    commonColumn = FieldColumn(result, "CommonNumber")
    ReDim projection(1 To RowCount(rowMap) + 1, 1 To 1)
    projection(1, 1) = "Common"
    For position = 1 To RowCount(rowMap)
        sourceRow = rowMap(position)
        If sourceRow <> detail("Row") Then
            If VarType(data(sourceRow, commonColumn)) = vbString Then
                projection(position + 1, 1) = CDbl(NormalizeText(data(sourceRow, commonColumn)))
            Else
                projection(position + 1, 1) = data(sourceRow, commonColumn)
            End If
        End If
    Next position
    commonKey = CDbl(NormalizeText(detail("CommonNumber")))
    SetResultRows result, OriginalRows(FindRows(projection, Array(Array("Common", "EQ", commonKey))), rowMap)
    Set RelatedLedgerCases = result
End Function

Private Function MasterIdentifier() As String
    Dim settings As Object
    Dim addresses As Object
    Dim entry As Object
    Dim id As Variant

    Set settings = GetLedgerSettings()
    Set addresses = settings("Address")
    For Each id In addresses.keys
        Set entry = addresses(id)
        If StrComp(Trim$(CStr(entry("ファイルの役割"))), "Master", vbTextCompare) = 0 Then
            If Len(MasterIdentifier) > 0 Then Err.Raise GROUP_TWO_ERROR, "MasterIdentifier", "Multiple master ledgers."
            MasterIdentifier = id
        End If
    Next id
    If Len(MasterIdentifier) = 0 Then Err.Raise GROUP_TWO_ERROR, "MasterIdentifier", "Master ledger is missing."
End Function

Private Function NewLedgerResult(ByVal identifier As String, ByVal kind As String) As Object
    Dim result As Object
    Set result = CreateObject("Scripting.Dictionary")
    result.Add "Identifier", identifier
    result.Add "Kind", kind
    result.Add "Snapshot", GetLedger(identifier)
    result.Add "Settings", GetLedgerSettings()
    result.Add "Rows", Empty
    result.Add "Total", 0&
    result.Add "Page", 0&
    result.Add "SelectedRow", 0&
    result.Add "Sort", Empty
    Set NewLedgerResult = result
End Function

Private Sub RequireCurrent(ByVal result As Object)
    Dim saved As Object
    Dim current As Object

    Set saved = result("Snapshot")
    Set current = GetLedger(result("Identifier"))
    If Not (saved Is current) Then
        Err.Raise GROUP_TWO_ERROR, "RequireCurrent", "Ledger changed. Run the search or extraction again."
    End If
    Set saved = result("Settings")
    Set current = GetLedgerSettings()
    If Not (saved Is current) Then
        Err.Raise GROUP_TWO_ERROR, "RequireCurrent", "Settings changed. Run the search or extraction again."
    End If
End Sub

Private Sub SetResultRows(ByVal result As Object, ByVal rows As Variant)
    result("Rows") = rows
    result("Total") = RowCount(rows)
    result("Page") = 0&
    If result("Total") > 0 Then result("Page") = 1&
    result("SelectedRow") = 0&
End Sub

Private Function CaseRows(ByVal snapshot As Object, ByVal lastRow As Long) As Variant
    Dim indexed As Object
    Dim group As Collection
    Dim key As Variant
    Dim item As Variant
    Dim valid() As Boolean
    Dim rows() As Long
    Dim row As Long
    Dim count As Long

    Set indexed = snapshot("RowsByKey")
    If indexed.count = 0 Then Exit Function
    ReDim valid(1 To lastRow)
    ReDim rows(1 To lastRow)
    For Each key In indexed.keys
        Set group = indexed(key)
        For Each item In group
            valid(item) = True
        Next item
    Next key
    For row = 1 To lastRow
        If valid(row) Then
            count = count + 1
            rows(count) = row
        End If
    Next row
    ReDim Preserve rows(1 To count)
    CaseRows = rows
End Function

Private Function OriginalRows(ByVal hits As Variant, ByRef rowMap As Variant) As Variant
    Dim rows() As Long
    Dim index As Long

    If IsEmpty(hits) Then Exit Function
    ReDim rows(1 To RowCount(hits))
    For index = 1 To UBound(rows)
        rows(index) = rowMap(hits(LBound(hits) + index - 1) - 1)
    Next index
    OriginalRows = rows
End Function

Private Function RowCount(ByRef rows As Variant) As Long
    If Not IsEmpty(rows) Then RowCount = UBound(rows) - LBound(rows) + 1
End Function

Private Function OptionText(ByVal options As Object, ByVal name As String) As String
    If Not options Is Nothing Then
        If options.Exists(name) Then OptionText = Trim$(CStr(options(name)))
    End If
End Function

Private Function FieldHeading(ByVal result As Object, ByVal fieldId As String) As String
    Dim fields As Object

    Set fields = result("Settings")("Fields")
    If Not fields.Exists(fieldId) Then
        Err.Raise GROUP_TWO_ERROR, "FieldHeading", "Unknown field identifier: " & fieldId
    End If
    FieldHeading = CStr(fields(fieldId)("項目名"))
End Function

Private Function FieldColumn(ByVal result As Object, ByVal fieldId As String) As Long
    Dim heading As String
    Dim columns As Object

    heading = FieldHeading(result, fieldId)
    Set columns = result("Snapshot")("Columns")
    If Not columns.Exists(heading) Then
        Err.Raise GROUP_TWO_ERROR, "FieldColumn", "Missing column: " & heading
    End If
    FieldColumn = columns(heading)
End Function

Private Function IsDateField(ByVal result As Object, ByVal fieldId As String) As Boolean
    Dim fields As Object

    Set fields = result("Settings")("Fields")
    If Not fields.Exists(fieldId) Then Err.Raise GROUP_TWO_ERROR, "IsDateField", "Unknown field: " & fieldId
    IsDateField = StrComp(OptionText(fields(fieldId), "データ変換種別"), "Date", vbTextCompare) = 0
End Function

Private Function DateFieldColumn(ByVal result As Object, ByVal fieldId As String) As Long
    If Not IsDateField(result, fieldId) Then Err.Raise GROUP_TWO_ERROR, "ExtractLedger", "Choose a date field."
    DateFieldColumn = FieldColumn(result, fieldId)
End Function


