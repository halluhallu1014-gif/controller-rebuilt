Attribute VB_Name = "LedgerTransfer"
Option Explicit

Private Const TRANSFER_ERROR As Long = vbObjectError + 740

Public Function PrepareLedgerTransfer(ByRef source As Variant, ByRef rowIndexes As Variant, _
                                      ByVal layout As Object) As Object
    Dim result As Object
    Dim blocks As New Collection
    Dim mapping As Object
    Dim fields As Object
    Dim selected As Variant
    Dim data As Variant
    Dim headers As Variant
    Dim columns() As Long
    Dim definitions() As Object
    Dim target As Long
    Dim position As Long
    Dim row As Long
    Dim value As Variant
    Dim firstColumn As Long
    Dim lastColumn As Long
    Dim packed() As Long
    Dim entry As Variant

    Set result = WriteDictionary()
    result.Add "RowCount", 0&
    result.Add "Blocks", blocks
    Set PrepareLedgerTransfer = result

    If IsEmpty(rowIndexes) Then Exit Function
    If UBound(rowIndexes) < LBound(rowIndexes) Then Exit Function
    ValidateTransferRows source, rowIndexes
    Set mapping = TransferMapping(source, layout)
    If mapping.count = 0 Then Exit Function

    Set fields = layout("Fields")
    headers = layout("DestinationHeaders")
    firstColumn = LBound(headers, 2)
    lastColumn = UBound(headers, 2)
    ReDim columns(1 To mapping.count)
    ReDim definitions(1 To mapping.count)

    For target = firstColumn To lastColumn
        If mapping.Exists(target) Then
            position = position + 1
            entry = mapping(target)
            columns(position) = CLng(entry(0)) - LBound(source, 2) + 1
            Set definitions(position) = fields(entry(1))
        End If
    Next target

    selected = ExtractRows(source, rowIndexes)
    data = ExtractColumns(selected, columns)
    selected = Empty
    For position = 1 To UBound(data, 2)
        For row = 1 To UBound(data, 1)
            value = NormalizedWriteValue(definitions(position), data(row, position))
            If VarType(value) = vbString Then value = "'" & value
            data(row, position) = value
        Next row
    Next position

    position = 0
    target = firstColumn
    Do While target <= lastColumn
        If mapping.Exists(target) Then
            row = target
            Do While target < lastColumn
                If Not mapping.Exists(target + 1) Then Exit Do
                target = target + 1
            Loop
            ReDim packed(1 To target - row + 1)
            For firstColumn = 1 To UBound(packed)
                position = position + 1
                packed(firstColumn) = position
            Next firstColumn
            blocks.Add Array(row - LBound(headers, 2) + 1, ExtractColumns(data, packed))
        End If
        target = target + 1
    Loop
    result("RowCount") = UBound(data, 1)
End Function

Private Sub ValidateTransferRows(ByRef source As Variant, ByRef rowIndexes As Variant)
    Dim index As Long
    Dim value As Variant
    Dim rowNumber As Double

    For index = LBound(rowIndexes) To UBound(rowIndexes)
        value = rowIndexes(index)
        If IsError(value) Or IsNull(value) Or IsEmpty(value) Or VarType(value) = vbBoolean Then
            Err.Raise TRANSFER_ERROR, "ValidateTransferRows", "Invalid source row."
        End If
        If Not IsNumeric(value) Then Err.Raise TRANSFER_ERROR, "ValidateTransferRows", "Invalid source row."
        rowNumber = CDbl(value)
        If rowNumber <> Fix(rowNumber) Or rowNumber <= LBound(source, 1) Or rowNumber > UBound(source, 1) Then
            Err.Raise TRANSFER_ERROR, "ValidateTransferRows", "Source row must identify a data row."
        End If
        ' ExtractRows indexes with the underlying value, so numeric strings must be canonicalized by the caller.
        If VarType(value) = vbString Then Err.Raise TRANSFER_ERROR, "ValidateTransferRows", "Source row must be numeric."
    Next index
End Sub

Private Function TransferMapping(ByRef source As Variant, ByVal layout As Object) As Object
    Dim result As Object
    Dim fields As Object
    Dim sourceColumns As Object
    Dim destinationColumns As Object
    Dim headers As Variant
    Dim fieldIds As Variant
    Dim id As Variant
    Dim heading As String
    Dim inputHeading As String
    Dim destinationHeading As String
    Dim column As Long

    Set result = WriteDictionary()
    Set fields = layout("Fields")
    headers = layout("DestinationHeaders")
    fieldIds = layout("FieldIds")
    Set sourceColumns = BuildColumnIndex(source)
    Set destinationColumns = BuildColumnIndex(headers)

    For Each id In fieldIds
        heading = FieldHeader(fields, CStr(id))
        inputHeading = TransferHeading(layout, Array("SourceNames", id, heading))
        destinationHeading = TransferHeading(layout, Array("DestinationNames", id, heading))
        If sourceColumns.Exists(inputHeading) Then
            If Not destinationColumns.Exists(destinationHeading) Then
                Err.Raise TRANSFER_ERROR, "TransferMapping", "Destination heading is missing: " & destinationHeading
            End If
            column = destinationColumns(destinationHeading)
            If result.Exists(column) Then
                Err.Raise TRANSFER_ERROR, "TransferMapping", "More than one field maps to: " & destinationHeading
            End If
            result.Add column, Array(sourceColumns(inputHeading), id)
        ElseIf Not IsOptionalTransferField(layout, CStr(id)) Then
            Err.Raise TRANSFER_ERROR, "TransferMapping", "Required source heading is missing: " & inputHeading
        End If
    Next id
    Set TransferMapping = result
End Function

Private Function TransferHeading(ByVal layout As Object, ByVal field As Variant) As String
    Dim names As Object

    TransferHeading = field(2)
    If Not layout.Exists(field(0)) Then Exit Function
    Set names = layout(field(0))
    If Not names.Exists(field(1)) Then Exit Function
    TransferHeading = WriteText(names, CStr(field(1)))
    If Len(TransferHeading) = 0 Then Err.Raise TRANSFER_ERROR, "TransferHeading", "Mapped heading is empty."
End Function

Private Function IsOptionalTransferField(ByVal layout As Object, ByVal id As String) As Boolean
    Dim optionalFields As Object

    If Not layout.Exists("OptionalFields") Then Exit Function
    Set optionalFields = layout("OptionalFields")
    If optionalFields.Exists(id) Then IsOptionalTransferField = CBool(optionalFields(id))
End Function


