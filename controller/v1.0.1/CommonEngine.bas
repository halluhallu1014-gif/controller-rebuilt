Attribute VB_Name = "CommonEngine"
Option Explicit

' 表を二次元配列として取得
Public Function ReadTable( _
    ByVal book As Workbook, _
    ByVal sheetName As String, _
    ByVal startCell As String) As Variant

    Dim target As range
    Dim data(1 To 1, 1 To 1) As Variant

    Set target = book.Worksheets(sheetName) _
                     .range(startCell).CurrentRegion

    If target.CountLarge = 1 Then
        data(1, 1) = target.Value2
        ReadTable = data
    Else
        ReadTable = target.Value2
    End If

End Function

' IDと列見出しをキーにDictionary化
Public Function TableToDictionary( _
    ByRef data As Variant, _
    Optional ByVal keyHeader As String = "ID") As Object

    Dim result As Object
    Dim headers As Object
    Dim record As Object
    Dim header As Variant
    Dim row As Long
    Dim col As Long
    Dim keyColumn As Long
    Dim key As String

    Set result = CreateObject("Scripting.Dictionary")
    Set headers = CreateObject("Scripting.Dictionary")

    result.CompareMode = vbTextCompare
    headers.CompareMode = vbTextCompare

    ' 列見出しを登録
    For col = LBound(data, 2) To UBound(data, 2)

        header = Trim$(CStr(data(LBound(data, 1), col)))

        If Len(header) = 0 Then
            Err.Raise 5, "TableToDictionary", _
                "空欄の列見出しがあります。"
        End If

        headers.Add header, col

    Next col

    If Not headers.Exists(keyHeader) Then
        Err.Raise 5, "TableToDictionary", _
            "キー列がありません: " & keyHeader
    End If

    keyColumn = headers(keyHeader)

    ' レコードを登録
    For row = LBound(data, 1) + 1 To UBound(data, 1)

        key = Trim$(CStr(data(row, keyColumn)))

        If Len(key) = 0 Then
            Err.Raise 5, "TableToDictionary", _
                "空欄のキーがあります。"
        End If

        Set record = CreateObject("Scripting.Dictionary")
        record.CompareMode = vbTextCompare

        For Each header In headers.keys
            record.Add header, data(row, headers(header))
        Next header

        result.Add key, record

    Next row

    Set TableToDictionary = result

End Function

Public Function OpenFile( _
    ByVal folderPath As String, _
    ByVal fileName As String, _
    Optional ByVal isReadOnly As Boolean = True) As Workbook

    Dim address As String
    Dim separator As String
    Dim book As Workbook

    folderPath = Trim$(folderPath)
    fileName = Trim$(fileName)

    If Len(folderPath) = 0 Or Len(fileName) = 0 Then
        Err.Raise 5, "OpenFile", _
            "パスまたはファイル名が空欄です。"
    End If

    If InStr(folderPath, "://") > 0 Then
        separator = "/"
    Else
        separator = "\"
    End If

    If right$(folderPath, 1) <> separator Then
        folderPath = folderPath & separator
    End If

    address = folderPath & fileName

    For Each book In Application.Workbooks
        If StrComp(book.name, fileName, vbTextCompare) = 0 Then
            Err.Raise 5, "OpenFile", _
                "既に開いているファイルです。"
        End If
    Next book

    Set book = Workbooks.Open( _
        fileName:=address, _
        UpdateLinks:=0, _
        ReadOnly:=isReadOnly, _
        AddToMru:=False, _
        Notify:=False, _
        IgnoreReadOnlyRecommended:=True)

    If Not isReadOnly And book.ReadOnly Then
        book.Close SaveChanges:=False
        Err.Raise 5, "OpenFile", _
            "書込み可能な状態で開けませんでした。"
    End If

    Set OpenFile = book

End Function

Public Sub CloseFile( _
    ByRef book As Workbook, _
    Optional ByVal shouldSave As Boolean = False)

    If book Is Nothing Then Exit Sub

    If shouldSave Then
        If book.ReadOnly Then
            Err.Raise 5, "CloseFile", _
                "読み取り専用のため保存できません。"
        End If

        book.Save

        If Not book.saved Then
            Err.Raise 5, "CloseFile", _
                "保存できませんでした。"
        End If
    End If

    book.Close SaveChanges:=False
    Set book = Nothing

End Sub

' 指定範囲を二次元配列として取得
Public Function ReadRange( _
    ByVal target As range) As Variant

    Dim data(1 To 1, 1 To 1) As Variant

    If target.Areas.count <> 1 Then
        Err.Raise 5, "ReadRange", "連続範囲を指定してください。"
    End If

    If target.CountLarge = 1 Then
        data(1, 1) = target.Value2
        ReadRange = data
    Else
        ReadRange = target.Value2
    End If

End Function

' 二次元配列を一括書込み
Public Sub WriteRange( _
    ByVal target As range, _
    ByRef data As Variant)

    Dim RowCount As Long
    Dim columnCount As Long

    RowCount = UBound(data, 1) - LBound(data, 1) + 1
    columnCount = UBound(data, 2) - LBound(data, 2) + 1

    target.cells(1, 1) _
          .Resize(RowCount, columnCount).Value2 = data

End Sub

' 指定された行を指定順に抽出
Public Function ExtractRows( _
    ByRef data As Variant, _
    ByRef rowIndexes As Variant) As Variant

    Dim result() As Variant
    Dim rowIndex As Variant
    Dim row As Long
    Dim col As Long
    Dim columnCount As Long

    If IsEmpty(rowIndexes) Then Exit Function

    columnCount = UBound(data, 2) - LBound(data, 2) + 1

    ReDim result( _
        1 To UBound(rowIndexes) - LBound(rowIndexes) + 1, _
        1 To columnCount)

    For Each rowIndex In rowIndexes

        row = row + 1

        For col = LBound(data, 2) To UBound(data, 2)

            result(row, col - LBound(data, 2) + 1) = _
                data(rowIndex, col)

        Next col

    Next rowIndex

    ExtractRows = result

End Function

' 指定された列を指定順に抽出
Public Function ExtractColumns( _
    ByRef data As Variant, _
    ByRef columnIndexes As Variant) As Variant

    Dim result() As Variant
    Dim columnIndex As Variant
    Dim row As Long
    Dim col As Long
    Dim RowCount As Long

    If IsEmpty(columnIndexes) Then Exit Function

    RowCount = UBound(data, 1) - LBound(data, 1) + 1

    ReDim result( _
        1 To RowCount, _
        1 To UBound(columnIndexes) - LBound(columnIndexes) + 1)

    For Each columnIndex In columnIndexes

        col = col + 1

        For row = LBound(data, 1) To UBound(data, 1)

            result(row - LBound(data, 1) + 1, col) = _
                data(row, columnIndex)

        Next row

    Next columnIndex

    ExtractColumns = result

End Function

' 列見出しと列番号をDictionary化
Public Function BuildColumnIndex( _
    ByRef data As Variant) As Object

    Dim result As Object
    Dim headerRow As Long
    Dim col As Long
    Dim key As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare

    headerRow = LBound(data, 1)

    For col = LBound(data, 2) To UBound(data, 2)

        key = Trim$(CStr(data(headerRow, col)))

        If Len(key) > 0 Then

            If result.Exists(key) Then
                Err.Raise 5, "BuildColumnIndex", _
                    "列見出しが重複しています: " & key
            End If

            result.Add key, col

        End If

    Next col

    Set BuildColumnIndex = result

End Function

' IDと行番号をDictionary化
Public Function BuildRowIndex( _
    ByRef data As Variant, _
    ByVal keyHeader As String) As Object

    Dim result As Object
    Dim columnIndex As Object
    Dim keyColumn As Long
    Dim row As Long
    Dim key As String

    Set result = CreateObject("Scripting.Dictionary")
    result.CompareMode = vbTextCompare

    Set columnIndex = BuildColumnIndex(data)

    If Not columnIndex.Exists(keyHeader) Then
        Err.Raise 5, "BuildRowIndex", _
            "キー列がありません: " & keyHeader
    End If

    keyColumn = columnIndex(keyHeader)

    For row = LBound(data, 1) + 1 To UBound(data, 1)

        key = Trim$(CStr(data(row, keyColumn)))

        If Len(key) > 0 Then

            If result.Exists(key) Then
                Err.Raise 5, "BuildRowIndex", _
                    "キーが重複しています: " & key
            End If

            result.Add key, row

        End If

    Next row

    Set BuildRowIndex = result

End Function


