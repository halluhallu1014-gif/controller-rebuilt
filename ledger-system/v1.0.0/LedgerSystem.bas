Attribute VB_Name = "LedgerSystem"
Option Explicit

Private mainForm As LedgerMain

Public Sub ShowLedgerSystem(ByVal settingsBook As Workbook, ByVal options As Object)
    If mainForm Is Nothing Then
        On Error GoTo Failed
        Set mainForm = VBA.UserForms.Add("LedgerMain")
        InitializeLedgerLists mainForm
        mainForm.Configure settingsBook, options
    End If
    ReturnToLedgerSystem
    Exit Sub
Failed:
    Dim message As String
    message = Err.description
    If Not mainForm Is Nothing Then mainForm.CancelStartup
    Set mainForm = Nothing
    MsgBox message, vbExclamation, "管理簿Sys"
End Sub

Public Sub ReturnToLedgerSystem()
    If mainForm Is Nothing Then Exit Sub
    If Not mainForm.Visible Then mainForm.Present
End Sub

Public Sub ReleaseLedgerSystem(ByVal closingForm As LedgerMain)
    If mainForm Is closingForm Then Set mainForm = Nothing
End Sub

Public Sub GoToLedgerOriginal(ByVal detail As Object)
    Dim settings As Object, address As Object, snapshot As Object
    Dim book As Workbook, opened As Workbook, sheet As Worksheet
    Dim data As Variant, folder As String, file As String, path As String
    Dim row As Long, message As String, ownsBook As Boolean

    On Error GoTo Failed
    Set settings = GetLedgerSettings()
    Set address = settings("Address")(detail("Identifier"))
    folder = CStr(address("フォルダURL"))
    file = CStr(address("ファイル名"))
    path = LedgerFilePath(folder, file)
    For Each opened In Application.Workbooks
        If StrComp(Replace(opened.FullName, "\", "/"), path, vbTextCompare) = 0 Then
            Set book = opened
            Exit For
        End If
    Next opened
    If book Is Nothing Then
        Set book = OpenFile(folder, file, True)
        ownsBook = True
    End If
    Set sheet = book.Worksheets(CStr(address("シート名")))
    data = ReadLedgerSheet(sheet, address)
    Set snapshot = BuildLedgerSnapshot(data, address, settings("KeyHeaders"))
    row = UniqueCaseRow(snapshot, LedgerCaseKey(detail("CommonNumber"), detail("BranchNumber")))
    If row = 0 Then Err.Raise vbObjectError + 800, , "元管理簿の事案を一意に特定できません。"
    Application.Goto sheet.cells(row + CLng(snapshot("SheetRowOffset")), 1), True
    Exit Sub
Failed:
    message = Err.description
    If ownsBook And Not book Is Nothing Then CloseFile book
    Err.Raise vbObjectError + 800, "GoToLedgerOriginal", message
End Sub

Private Function LedgerFilePath(ByVal folder As String, ByVal file As String) As String
    folder = Replace(folder, "\", "/")
    If right$(folder, 1) <> "/" Then folder = folder & "/"
    LedgerFilePath = folder & file
End Function

Public Function LedgerResultMessage(ByVal result As Object) As String
    Dim targetId As Variant, target As Object, field As Variant
    Dim message As String
    message = CStr(result("State"))
    For Each field In Array("Reason", "SafetyJournal", "SafetyLog")
        If Len(WriteText(result, CStr(field))) > 0 Then
            message = message & vbCrLf & field & " " & WriteText(result, CStr(field))
        End If
    Next field
    If result.Exists("Targets") Then
        For Each targetId In result("Targets").keys
            Set target = result("Targets")(targetId)
            message = message & vbCrLf & CStr(targetId) & " " & WriteText(target, "State") & " " & WriteText(target, "Reason")
        Next targetId
    End If
    LedgerResultMessage = message
End Function

Private Sub InitializeLedgerLists(ByVal ui As Object)
    Dim hosts(0 To 3) As Object, lists(0 To 3) As Object
    Dim placement As Variant, index As Long
    Dim host As MSForms.Frame, list As ExtendedListBox
    placement = Array(Array(130, 97, 550, 291), Array(130, 293, 550, 94), _
                      Array(130, 48, 550, 74), Array(130, 209, 550, 178))
    For index = 0 To 3
        Set host = ui.Controls.Add("Forms.Frame.1", "LedgerRows" & CStr(index))
        Set list = New ExtendedListBox
        list.Initialize host
        host.Move placement(index)(0), placement(index)(1), placement(index)(2), placement(index)(3)
        Set hosts(index) = host
        Set lists(index) = list
    Next index
    ui.SetLists hosts, lists
End Sub


