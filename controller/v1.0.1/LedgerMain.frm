VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} LedgerMain 
   Caption         =   "Controller"
   ClientHeight    =   9540.001
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   13920
   OleObjectBlob   =   "LedgerMain.frx":0000
   StartUpPosition =   1  'オーナー フォームの中央
End
Attribute VB_Name = "LedgerMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents searchList As ExtendedListBox
Attribute searchList.VB_VarHelpID = -1
Private WithEvents relatedList As ExtendedListBox
Attribute relatedList.VB_VarHelpID = -1
Private WithEvents extractList As ExtendedListBox
Attribute extractList.VB_VarHelpID = -1
Private WithEvents presetList As ExtendedListBox
Attribute presetList.VB_VarHelpID = -1
Private SearchRows As MSForms.Frame, RelatedRows As MSForms.Frame
Private ExtractRowsFrame As MSForms.Frame, PresetRows As MSForms.Frame
Private isConfigured As Boolean
Private settingsBook As Workbook
Private options As Object
Private policy As Object
Private fields As Object
Private masterId As String
Private displayOptions As Object
Private searchResult As Object, searchPage As Object
Private relatedResult As Object, relatedPage As Object
Private extractResult As Object, extractPage As Object
Private detail As Object, ledgerBaseline As Object, draftBaseline As Object
Private activeOperationId As String, recoveryOperationId As String
Private recoveryInputPane As String
Private recoverySaveConfirmed As Boolean
Private presetKeys As Variant
Private extractBaseDate As Variant
Private currentPane As String
Private persistence As String
Private isBusy As Boolean, isRendering As Boolean, isModal As Boolean, isSwitching As Boolean
Private operationCount As Long

Public Sub SetLists(ByVal hosts As Variant, ByVal lists As Variant)
    Set SearchRows = hosts(0)
    Set RelatedRows = hosts(1)
    Set PresetRows = hosts(2)
    Set ExtractRowsFrame = hosts(3)
    Set searchList = lists(0)
    Set relatedList = lists(1)
    Set presetList = lists(2)
    Set extractList = lists(3)
End Sub

Public Sub CancelStartup()
    Unload Me
End Sub

Public Sub Configure(ByVal book As Workbook, ByVal configuration As Object)
    Dim pending As Object, source As Variant, address As Object
    Me.Caption = "Controller"
    LedgerTitleBand.Font.size = 13
    LedgerTitleBand.Font.bold = True
    LedgerTitleBand.caption = vbCrLf & "  Controller"
    Set settingsBook = book
    Set options = configuration
    Set policy = options("Policy")
    ReloadLedgers settingsBook
    Set fields = GetLedgerSettings()("Fields")
    For Each source In GetLedgerSettings()("Address").keys
        Set address = GetLedgerSettings()("Address")(source)
        If LCase$(address("ファイルの役割")) = "master" Then masterId = CStr(source)
        If LCase$(address("ファイルの役割")) <> "source" Then SafetyLedger.AddItem CStr(source)
    Next source
    LogKind.AddItem "Operations"
    LogKind.AddItem "Changes"
    LogKind.listIndex = 0
    Set displayOptions = options("Display")
    searchList.AllowColumnResize = True
    relatedList.AllowColumnResize = True
    extractList.AllowColumnResize = True
    presetList.AllowColumnResize = True
    SortDate.AddItem "昇順"
    SortDate.AddItem "降順"
    ShowPane "SearchPane"
    Set pending = PendingSafetyOperations(policy("Safety"))
    SetStatus "読み込み完了  中断操作 " & pending.count & "件"
    isConfigured = True
End Sub

Public Sub Present()
    Do
        isSwitching = False
        If isModal Then
            Me.Show vbModal
        Else
            Me.Show vbModeless
        End If
    Loop While isSwitching
End Sub

Private Sub ModeMenu_Click()
    If isBusy Then Exit Sub
    isSwitching = isModal
    isModal = Not isModal
    If isModal Then ModeMenu.caption = "モードレスに切替" Else ModeMenu.caption = "モーダルに切替"
    Me.Hide
    If Not isSwitching Then Present
End Sub

Private Sub ShowPane(ByVal pane As String)
    Select Case currentPane
        Case "SearchPane": SearchPane.Visible = False
        Case "DetailPane": DetailPane.Visible = False
        Case "ExtractPane": ExtractPane.Visible = False
        Case "RegisterPane": RegisterPane.Visible = False
        Case "OperationsPane": OperationsPane.Visible = False
    End Select
    SearchRows.Visible = (pane = "SearchPane")
    RelatedRows.Visible = (pane = "DetailPane")
    PresetRows.Visible = (pane = "ExtractPane")
    ExtractRowsFrame.Visible = (pane = "ExtractPane")
    currentPane = pane
    Me.Controls(pane).Visible = True
End Sub

Private Sub SetStatus(ByVal message As String)
    StatusLine.caption = Replace(message, vbCrLf, "  ")
End Sub

Private Sub ReportError()
    Dim message As String
    message = Err.source & " " & Err.description
    If Len(activeOperationId) > 0 Then
        If Len(recoveryOperationId) = 0 Then
            recoveryOperationId = activeOperationId
            recoveryInputPane = currentPane
            recoverySaveConfirmed = False
        End If
        activeOperationId = ""
        message = message & "  入力を保持しました。操作ID " & recoveryOperationId
    End If
    If Len(recoveryOperationId) > 0 Then
        EntryD.Enabled = False
        EntryR.Enabled = False
    End If
    SetStatus message
    isRendering = False
    isBusy = False
    If Not policy Is Nothing Then
        If policy.Exists("SelectedCases") Then policy.Remove "SelectedCases"
        If policy.Exists("RecoveryConfirmation") Then policy.Remove "RecoveryConfirmation"
        If policy.Exists("RestoreConfirmation") Then policy.Remove "RestoreConfirmation"
        If policy.Exists("Safety") Then
            If Not policy("Safety") Is Nothing Then
                If policy("Safety").Exists("ResumeOf") Then policy("Safety").Remove "ResumeOf"
            End If
        End If
    End If
End Sub

Private Sub SearchMenu_Click()
    On Error GoTo Failed
    If CanLeave() Then ShowPane "SearchPane"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub SearchButton_Click()
    Dim filters As Object
    On Error GoTo Failed
    If isBusy Then Exit Sub
    Set filters = WriteDictionary()
    filters.Add "Office", SearchOffice.Text
    filters.Add "PendingOnly", SearchPending.value
    searchList.Clear
    SearchCount.caption = ""
    SearchPrevious.Enabled = False
    SearchNext.Enabled = False
    Set searchResult = SearchLedger(SearchText.Text, filters)
    ShowSearchPage 1
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ShowSearchPage(ByVal number As Long)
    Set searchPage = LedgerPage(searchResult, number, displayOptions)
    RenderLedgerPage searchList, searchPage
    SearchCount.caption = PageText(searchPage)
    SearchPrevious.Enabled = searchPage("Number") > 1
    SearchNext.Enabled = searchPage("Number") < searchPage("Pages")
End Sub

Private Function PageText(ByVal page As Object) As String
    PageText = page("Total") & "件   " & page("Number") & " / " & page("Pages")
End Function

Private Sub SearchPrevious_Click()
    On Error GoTo Failed
    ShowSearchPage CLng(searchPage("Number")) - 1
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub SearchNext_Click()
    On Error GoTo Failed
    ShowSearchPage CLng(searchPage("Number")) + 1
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub searchList_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo Failed
    If searchList.listIndex < 0 Then Exit Sub
    OpenDetail LedgerDetail(searchPage, searchList.listIndex), True
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub relatedList_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo Failed
    If relatedList.listIndex < 0 Then Exit Sub
    If CanLeave() Then OpenDetail LedgerDetail(relatedPage, relatedList.listIndex), False
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub extractList_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo Failed
    If extractList.listIndex < 0 Then Exit Sub
    OpenDetail LedgerDetail(extractPage, extractList.listIndex), True
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub OpenDetail(ByVal selected As Object, ByVal reloadRelated As Boolean)
    Dim hits As Collection
    Set detail = selected
    If reloadRelated Then
        Set relatedResult = RelatedLedgerCases(detail)
        ShowRelatedPage 1
    End If
    PopulateEntry DetailPane, options("DetailFields"), detail("Fields")
    Set hits = FindLedgerRows(detail("Identifier"), detail("CommonNumber"), detail("BranchNumber"))
    UpdateButton.Enabled = hits.count = 1 And StrComp(CStr(policy("Role")), "PartTime", vbTextCompare) <> 0
    ShowPane "DetailPane"
End Sub

Private Sub ShowRelatedPage(ByVal number As Long)
    Set relatedPage = LedgerPage(relatedResult, number, displayOptions)
    RenderLedgerPage relatedList, relatedPage
    RelatedCount.caption = PageText(relatedPage)
    RelatedPrevious.Enabled = relatedPage("Number") > 1
    RelatedNext.Enabled = relatedPage("Number") < relatedPage("Pages")
End Sub

Private Sub RelatedPrevious_Click()
    On Error GoTo Failed
    ShowRelatedPage CLng(relatedPage("Number")) - 1
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub RelatedNext_Click()
    On Error GoTo Failed
    ShowRelatedPage CLng(relatedPage("Number")) + 1
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub PopulateEntry(ByVal pane As MSForms.Frame, ByVal ids As Variant, ByVal values As Object)
    Dim index As Long, id As Variant, slots As Object
    Dim inputBox As MSForms.TextBox, title As MSForms.label, entry As MSForms.Frame
    Dim editable As Object, columns As Object, key As String, heading As String
    Dim isDetail As Boolean, visibleBottom As Single
    Set entry = pane.Controls("Entry" & pane.Tag)
    Set slots = EntrySlots(ids, pane Is DetailPane)
    Set editable = options("EditableFields")
    Set columns = GetLedger(masterId)("Columns")
    isDetail = (pane Is DetailPane)
    If slots.count > entry.Controls.count \ 2 Then
        Err.Raise vbObjectError + 803, , "項目数が画面の入力枠を超えています。"
    End If
    isRendering = True
    For index = 1 To entry.Controls.count \ 2
        Set inputBox = entry.Controls("Value" & pane.Tag & index)
        Set title = entry.Controls("Title" & pane.Tag & index)
        inputBox.value = ""
        inputBox.Tag = ""
        inputBox.Visible = False
        title.Visible = False
    Next index
    index = 0
    For Each id In slots.keys
        index = index + 1
        key = CStr(slots(id))
        If Len(key) > 0 Then
            Set inputBox = entry.Controls("Value" & pane.Tag & index)
            Set title = entry.Controls("Title" & pane.Tag & index)
            heading = key
            If fields.Exists(key) Then
                heading = FieldHeader(fields, key)
            Else
                Select Case key
                    Case "ApprovedDate": heading = "決裁日"
                    Case "ApprovalNumber": heading = "決裁番号"
                    Case "InquiryNumber": heading = "問い合わせ番号"
                    Case "DraftDate": heading = "起案日"
                    Case "CompletedDate": heading = "完了日"
                    Case "Status": heading = "状態"
                End Select
            End If
            title.caption = heading
            title.Visible = True
            inputBox.Visible = True
            inputBox.Locked = True
            If fields.Exists(key) And columns.Exists(heading) Then
                inputBox.Tag = key
                If isDetail Then
                    inputBox.Locked = Not editable.Exists(key) Or WriteText(fields(key), "編集可否") <> "○"
                    If values.Exists(heading) Then inputBox.value = EntryText(key, values(heading))
                Else
                    inputBox.Locked = False
                    If values.Exists(key) Then inputBox.value = EntryText(key, values(key))
                End If
            End If
            If inputBox.Top + inputBox.Height > visibleBottom Then visibleBottom = inputBox.Top + inputBox.Height
            If title.Top + title.Height > visibleBottom Then visibleBottom = title.Top + title.Height
        End If
    Next id
    entry.ScrollTop = 0
    entry.ScrollHeight = visibleBottom + 6
    Set ledgerBaseline = EntryValues(pane)
    Set draftBaseline = ledgerBaseline
    persistence = "Input"
    isRendering = False
End Sub

Private Function EntrySlots(ByVal ids As Variant, ByVal isDetail As Boolean) As Object
    Dim id As Variant, key As String, seen As Object
    Set EntrySlots = WriteDictionary()
    Set seen = WriteDictionary()
    For Each id In ids
        key = CStr(id)
        If Len(key) > 0 Then
            If seen.Exists(key) Then key = ""
        End If
        If Len(key) > 0 Then seen.Add key, True
        EntrySlots.Add EntrySlots.count, key
    Next id
    For Each id In fields.keys
        If Not seen.Exists(id) And LCase$(CStr(id)) <> "furigana" Then
            If isDetail Or WriteText(fields(id), "編集可否") = "○" Then
                EntrySlots.Add EntrySlots.count, id
            End If
        End If
    Next id
End Function

Private Function EntryText(ByVal id As String, ByVal value As Variant) As String
    If IsEmpty(value) Then Exit Function
    If Len(CStr(value)) = 0 Then Exit Function
    Select Case id
        Case "CommonNumber": EntryText = Format$(value, "0000000000000")
        Case "BranchNumber": EntryText = Format$(value, "00000")
        Case Else
            If LCase$(WriteText(fields(id), "データ変換種別")) = "date" Then
                EntryText = DateText(value, DateFormat(id))
            Else
                EntryText = CStr(value)
            End If
    End Select
End Function

Private Function EntryValues(ByVal pane As MSForms.Frame) As Object
    Dim control As MSForms.control
    Set EntryValues = WriteDictionary()
    For Each control In pane.Controls("Entry" & pane.Tag).Controls
        If TypeOf control Is MSForms.TextBox Then
            If Len(control.Tag) > 0 And Not control.Locked Then EntryValues.Add control.Tag, CStr(control.value)
        End If
    Next control
End Function

Private Function DateText(ByVal value As Variant, Optional ByVal displayFormat As String = "yyyy/mm/dd") As String
    Dim normalized As Variant
    normalized = NormalizeDate(value)
    If Len(Trim$(CStr(value))) > 0 And IsEmpty(normalized) Then Err.Raise vbObjectError + 802, , "日付として解釈できません。"
    If Not IsEmpty(normalized) Then DateText = Format$(CDate(normalized), displayFormat)
End Function

Public Sub ApplyLedgerCalendarDate(ByVal target As MSForms.TextBox, ByVal selected As Date)
    If target.Locked Then Exit Sub
    target.value = DateText(selected, DateFormat(target.Tag))
End Sub

Private Sub ConfirmDate(ByVal target As MSForms.TextBox, ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo Failed
    If isRendering Then Exit Sub
    If Len(target.Tag) > 0 Then
        If LCase$(WriteText(fields(target.Tag), "データ変換種別")) <> "date" Then Exit Sub
    End If
    If Len(target.Text) > 0 Then target.Text = DateText(target.Text, DateFormat(target.Tag))
    Exit Sub
Failed:
    Cancel = True
    SetStatus "日付を確認してください。 " & Err.description
End Sub

Private Sub CopyDetail(ByVal id As String)
    Dim clip As New MSForms.DataObject
    Dim value As String
    On Error GoTo Failed
    If fields.Exists(id) Then
        If detail("Fields").Exists(FieldHeader(fields, id)) Then
            value = EntryText(id, detail("Fields")(FieldHeader(fields, id)))
        End If
    End If
    If Len(value) = 0 Then
        SetStatus "コピーできる値がありません。"
        Exit Sub
    End If
    clip.SetText value
    clip.PutInClipboard
    SetStatus "コピーしました。"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub OriginalButton_Click()
    On Error GoTo Failed
    If isBusy Then Exit Sub
    If isModal Then Me.Hide
    GoToLedgerOriginal detail
    If Not isModal Then Me.Hide
    Exit Sub
Failed:
    ReportError
    If isModal Then isSwitching = True
End Sub

Private Sub RegisterMenu_Click()
    Dim defaults As Object
    On Error GoTo Failed
    If currentPane = "RegisterPane" Then Exit Sub
    If Not CanLeave() Then Exit Sub
    Set defaults = WriteDictionary()
    defaults.Add "BranchNumber", "00001"
    PopulateEntry RegisterPane, options("RegisterFields"), defaults
    ShowPane "RegisterPane"
    Exit Sub
Failed:
    ReportError
End Sub

Private Function CanLeave(Optional ByVal isClosing As Boolean = False) As Boolean
    Dim state As String, answer As VbMsgBoxResult
    If isBusy Then Exit Function
    If Len(recoveryOperationId) > 0 Then
        If Not isClosing Then
            SetStatus "中断処理の再開から確認してください。操作ID " & recoveryOperationId
        Else
            CanLeave = ConfirmRecoveryExit()
        End If
        Exit Function
    End If
    CanLeave = True
    If currentPane <> "DetailPane" And currentPane <> "RegisterPane" Then Exit Function
    state = SafetyInputState(draftBaseline, EntryValues(Me.Controls(currentPane)), persistence)
    Select Case state
        Case "Unsaved"
            answer = MsgBox("はい: 一時保存して入力画面に戻る" & vbCrLf & "いいえ: 入力を破棄して移動", vbYesNoCancel + vbQuestion, "Controller")
            CanLeave = (answer = vbNo)
            If answer = vbYes Then SaveCurrentDraft
        Case "NeedsConfirmation"
            CanLeave = False
    End Select
End Function

Private Sub SaveCurrentDraft(Optional ByVal preservationPane As String = "")
    Dim values As Object, draftId As String, pane As String
    pane = currentPane
    If Len(preservationPane) > 0 Then pane = preservationPane
    Set values = EntryValues(Me.Controls(pane))
    If pane = "DetailPane" Then
        values.Add "CommonNumber", EntryText("CommonNumber", detail("CommonNumber"))
        values.Add "BranchNumber", EntryText("BranchNumber", detail("BranchNumber"))
    End If
    draftId = NextOperationId()
    If Len(preservationPane) > 0 Then
        values.Add "RecoveryOperationId", recoveryOperationId
        values.Add "RecoverySaveState", "Unconfirmed"
        draftId = "RecoveryHold-" & draftId
    End If
    SaveSafetyDraft options("DraftSheet"), draftId, values
    If Len(preservationPane) > 0 Then Exit Sub
    Set draftBaseline = EntryValues(Me.Controls(pane))
    persistence = "Draft"
    SetStatus "一時保存済み"
End Sub

Private Function ConfirmRecoveryExit() As Boolean
    Dim message As String, hasInput As Boolean
    hasInput = (recoveryInputPane = "DetailPane" Or recoveryInputPane = "RegisterPane")
    If recoverySaveConfirmed Then
        message = "管理簿は保存確認済みです。ログ・ジャーナルを確認するまで同じ更新を再送しないでください。"
    ElseIf hasInput Then
        message = "保存結果は未確認です。入力を復旧確認用の一時保存に残して終了しますか？"
    Else
        message = "保存結果は未確認です。操作IDで状態を確認するまで同じ処理を再実行しないでください。"
    End If
    If MsgBox(message & vbCrLf & "操作ID " & recoveryOperationId & vbCrLf & "終了しますか？", _
              vbYesNo + vbExclamation + vbDefaultButton2, "Controller") <> vbYes Then Exit Function
    If Not recoverySaveConfirmed And hasInput Then SaveCurrentDraft recoveryInputPane
    ConfirmRecoveryExit = True
End Function

Private Function NextOperationId() As String
    operationCount = operationCount + 1
    NextOperationId = CStr(options("SessionId")) & "-" & CStr(operationCount)
End Function

Private Sub RegistrationButton_Click()
    Dim plan As Object, values As Object, candidate As Variant
    On Error GoTo Failed
    If Not CanSubmit() Then Exit Sub
    Set values = EntryValues(RegisterPane)
    Set plan = PlanLedgerRegistration(values, policy)
    If StrComp(CStr(policy("Role")), "PartTime", vbTextCompare) = 0 Then
        For Each candidate In plan("Cases")
            If candidate("State") = "Draft" Then
                SaveLedgerDraft options("DraftSheet"), NextOperationId(), candidate
                Set draftBaseline = values
                persistence = "Draft"
                SetStatus "一時保存済み"
                Exit Sub
            End If
        Next candidate
    End If
    ConfirmPlan plan
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub UpdateButton_Click()
    Dim plan As Object, edits As Object, values As Object, changes As Variant, index As Long
    On Error GoTo Failed
    If Not CanSubmit() Then Exit Sub
    Set values = EntryValues(DetailPane)
    Set edits = WriteDictionary()
    changes = FindChanges(ledgerBaseline, values)
    If IsEmpty(changes) Then
        SetStatus "変更なし"
        Exit Sub
    End If
    For index = LBound(changes, 1) To UBound(changes, 1)
        edits.Add changes(index, 1), changes(index, 3)
    Next index
    Set plan = PlanLedgerEdit(detail, edits, policy)
    ConfirmPlan plan
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ConfirmPlan(ByVal plan As Object)
    Dim state As Variant, summary As String, result As Object, selected As Object, counts As Object
    Dim ordinal As Long, job As Variant
    Dim candidate As Variant, hasBlocked As Boolean, hasReady As Boolean
    Set selected = WriteDictionary()
    Set counts = WriteDictionary()
    For Each candidate In plan("Cases")
        ordinal = ordinal + 1
        state = CStr(candidate("State"))
        Select Case state
            Case "Planned"
                hasReady = True
                selected.Add CStr(ordinal), True
                state = "更新"
                For Each job In candidate("Jobs")
                    If job("IsNew") Then state = "新規"
                Next job
            Case "Unchanged"
                state = "変更なし"
            Case Else
                hasBlocked = True
                If Len(WriteText(candidate, "Reason")) > 0 And Len(summary) < 650 Then
                    summary = summary & WriteText(candidate, "Reason") & vbCrLf
                End If
        End Select
        If Not counts.Exists(state) Then counts.Add state, 0&
        counts(state) = CLng(counts(state)) + 1
    Next candidate
    For Each state In counts.keys
        summary = state & " " & counts(state) & "件" & vbCrLf & summary
    Next state
    If Len(summary) = 0 Then summary = "対象事案がありません。"
    SetStatus summary
    If Not hasReady Then Exit Sub
    If MsgBox(summary & "実行可能な事案を安全管理経由で保存しますか？", vbYesNo + vbQuestion, "Controller") <> vbYes Then Exit Sub
    If hasBlocked And plan("Operation") = "Restore" Then
        SetStatus "復元計画に確認が必要な事案があります。"
        Exit Sub
    End If
    If hasBlocked Then policy.Add "SelectedCases", selected
    If plan("Operation") = "Restore" Then policy("RestoreConfirmation") = plan("RestoreId")
    policy("Safety")("OperationId") = NextOperationId()
    RequireSafetyActor policy("Safety")
    isBusy = True
    activeOperationId = CStr(policy("Safety")("OperationId"))
    Set result = ExecuteProtectedLedgerPlan(settingsBook, plan, policy)
    ApplyWriteResult result
End Sub

Private Sub ApplyWriteResult(ByVal result As Object)
    Dim state As String, needsRecovery As Boolean
    state = CStr(result("State"))
    recoverySaveConfirmed = (state = "Verified" Or state = "SavedRefreshFailed")
    Select Case state
        Case "Uncertain", "SaveStateUnknown", "SavedVerificationFailed", "SavedUnverified", "PartialSuccess"
            needsRecovery = True
        Case Else
            If result.Exists("JournalStarted") Then needsRecovery = Not CBool(result("JournalCompleted"))
    End Select
    If needsRecovery Then
        recoveryOperationId = activeOperationId
        recoveryInputPane = currentPane
        EntryD.Enabled = False
        EntryR.Enabled = False
    End If
    activeOperationId = ""
    isBusy = False
    If policy.Exists("SelectedCases") Then policy.Remove "SelectedCases"
    If policy.Exists("RestoreConfirmation") Then policy.Remove "RestoreConfirmation"
    If needsRecovery Then
        If recoverySaveConfirmed Then
            SetStatus "管理簿保存確認済み・ジャーナル未完了  " & LedgerResultMessage(result)
        Else
            SetStatus "復旧確認が必要です。操作ID " & recoveryOperationId & "  " & LedgerResultMessage(result)
        End If
    ElseIf recoverySaveConfirmed Then
        ClearResults
        SetStatus LedgerResultMessage(result)
    ElseIf state = "PreflightFailed" Then
        SetStatus "管理簿への書込み前に停止しました。入力は保持されています。 " & LedgerResultMessage(result)
    Else
        SetStatus LedgerResultMessage(result)
    End If
End Sub

Private Sub ClearResults()
    Set fields = GetLedgerSettings()("Fields")
    Set searchResult = Nothing
    Set searchPage = Nothing
    Set detail = Nothing
    Set relatedResult = Nothing
    Set relatedPage = Nothing
    Set extractResult = Nothing
    Set extractPage = Nothing
    searchList.Clear
    relatedList.Clear
    extractList.Clear
    SearchCount.caption = ""
    SearchPrevious.Enabled = False
    SearchNext.Enabled = False
    ExtractPrevious.Enabled = False
    ExtractNext.Enabled = False
    ShowPane "SearchPane"
End Sub

Private Sub CloseButton_Click()
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    On Error GoTo Failed
    If isConfigured Then
        If Not CanLeave(True) Then
            Cancel = True
            Exit Sub
        End If
    End If
    ReleaseLedgerSystem Me
    Exit Sub
Failed:
    Cancel = True
    ReportError
End Sub

Private Sub UserForm_Terminate()
    If Not searchList Is Nothing Then searchList.Dispose
    If Not relatedList Is Nothing Then relatedList.Dispose
    If Not extractList Is Nothing Then extractList.Dispose
    If Not presetList Is Nothing Then presetList.Dispose
End Sub

Private Sub ExtractMenu_Click()
    On Error GoTo Failed
    If CanLeave() Then
        ShowPane "ExtractPane"
        LoadPresets
    End If
    Exit Sub
Failed:
    ReportError
End Sub

Private Function ExtractCriteria(Optional ByVal forPreset As Boolean = False) As Object
    Set ExtractCriteria = WriteDictionary()
    With ExtractCriteria
        .Add "DateFieldId", CStr(options("ExtractDateField"))
        .Add "FromDate", FromDate.Text
        .Add "ToDate", ToDate.Text
        .Add "Office", ExtractOffice.Text
        .Add "ElapsedDays", ElapsedDays.Text
        If Len(ElapsedDays.Text) > 0 Then
            If IsEmpty(extractBaseDate) Then
                If Not forPreset Then .Add "BaseDate", Date
            Else
                .Add "BaseDate", extractBaseDate
            End If
        End If
    End With
End Function

Private Function ExtractSort() As Variant
    Dim direction As String
    If SortDate.listIndex >= 0 Then
        direction = "ASC"
        If SortDate.listIndex = 1 Then direction = "DESC"
        If SortOffice.value Then
            ExtractSort = Array(Array("OfficeName", "ASC"), Array(options("ExtractDateField"), direction, "NUMBER"))
        Else
            ExtractSort = Array(Array(options("ExtractDateField"), direction, "NUMBER"))
        End If
    ElseIf SortOffice.value Then
        ExtractSort = Array(Array("OfficeName", "ASC"))
    End If
End Function

Private Sub ExtractButton_Click()
    On Error GoTo Failed
    extractList.Clear
    ExtractCount.caption = ""
    ExtractPrevious.Enabled = False
    ExtractNext.Enabled = False
    Set extractResult = ExtractLedger(ExtractCriteria())
    SortLedgerResult extractResult, ExtractSort()
    ShowExtractPage 1
    SetStatus "抽出 " & extractResult("Total") & "件  日付不正 " & extractResult("InvalidDates").count & "件"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ShowExtractPage(ByVal number As Long)
    Set extractPage = LedgerPage(extractResult, number, displayOptions)
    RenderLedgerPage extractList, extractPage
    ExtractCount.caption = PageText(extractPage)
    ExtractPrevious.Enabled = extractPage("Number") > 1
    ExtractNext.Enabled = extractPage("Number") < extractPage("Pages")
End Sub

Private Sub ExtractPrevious_Click()
    On Error GoTo Failed
    ShowExtractPage CLng(extractPage("Number")) - 1
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ExtractNext_Click()
    On Error GoTo Failed
    ShowExtractPage CLng(extractPage("Number")) + 1
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub LoadPresets()
    Dim records As Object, values() As Variant, index As Long
    Set records = ReadExtractPresets(options("PresetSheet"))
    presetKeys = records.keys
    presetList.SortOnHeaderClick = False
    presetList.columnCount = 2
    presetList.ColumnHeads = True
    presetList.SetHeaders Array("設定ID", "設定名")
    presetList.ColumnWidths = "90;390"
    presetList.Clear
    If records.count = 0 Then Exit Sub
    ReDim values(0 To records.count - 1, 0 To 1)
    For index = 0 To records.count - 1
        values(index, 0) = presetKeys(index)
        values(index, 1) = records(presetKeys(index))("Name")
    Next index
    presetList.list = values
End Sub

Private Sub presetList_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    LoadPresetButton_Click
End Sub

Private Sub LoadPresetButton_Click()
    Dim preset As Object, criteria As Object, sort As Variant, rule As Variant
    On Error GoTo Failed
    If presetList.listIndex < 0 Then Exit Sub
    Set preset = GetExtractPreset(options("PresetSheet"), CStr(presetKeys(presetList.listIndex)))
    Set criteria = preset("Criteria")
    If WriteText(criteria, "DateFieldId") <> CStr(options("ExtractDateField")) Then
        Err.Raise vbObjectError + 801, , "抽出設定の日付項目が起動設定と一致しません。"
    End If
    PresetId.value = preset("ID")
    PresetName.value = preset("Name")
    FromDate.value = DateText(WriteText(criteria, "FromDate"))
    ToDate.value = DateText(WriteText(criteria, "ToDate"))
    ElapsedDays.value = WriteText(criteria, "ElapsedDays")
    extractBaseDate = Empty
    If criteria.Exists("BaseDate") Then extractBaseDate = criteria("BaseDate")
    ExtractOffice.value = WriteText(criteria, "Office")
    SortDate.listIndex = -1
    SortOffice.value = False
    sort = preset("Sort")
    If IsArray(sort) Then
        For Each rule In sort
            If rule(LBound(rule)) = "OfficeName" Then
                SortOffice.value = True
            Else
                SortDate.listIndex = IIf(UCase$(rule(LBound(rule) + 1)) = "DESC", 1, 0)
            End If
        Next rule
    End If
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub SavePreset(ByVal overwrite As Boolean)
    Dim preset As Object
    On Error GoTo Failed
    Set preset = WriteDictionary()
    preset.Add "ID", PresetId.Text
    preset.Add "Name", PresetName.Text
    preset.Add "Criteria", ExtractCriteria(True)
    preset.Add "Sort", ExtractSort()
    SaveExtractPreset options("PresetSheet"), preset, overwrite
    LoadPresets
    SetStatus "抽出設定を保存しました。"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub NewPresetButton_Click()
    SavePreset False
End Sub

Private Sub OverwritePresetButton_Click()
    If presetList.listIndex < 0 Then Exit Sub
    If StrComp(PresetId.Text, CStr(presetKeys(presetList.listIndex)), vbBinaryCompare) <> 0 Then Exit Sub
    If MsgBox("選択した設定を上書きしますか？", vbYesNo + vbQuestion, "Controller") = vbYes Then SavePreset True
End Sub

Private Sub DeletePresetButton_Click()
    On Error GoTo Failed
    If presetList.listIndex < 0 Then Exit Sub
    If MsgBox("選択した設定を削除しますか？", vbYesNo + vbQuestion, "Controller") <> vbYes Then Exit Sub
    DeleteExtractPreset options("PresetSheet"), CStr(presetKeys(presetList.listIndex))
    LoadPresets
    SetStatus "抽出設定を削除しました。"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ReloadMenu_Click()
    On Error GoTo Failed
    If Not CanLeave() Then Exit Sub
    ShowPane "OperationsPane"
    SetStatus "再読込は最新データの取得、同期は署別管理簿から全体管理簿への反映です。"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ReloadButton_Click()
    Dim result As Object
    On Error GoTo Failed
    If Len(recoveryOperationId) > 0 Then Exit Sub
    If isBusy Then Exit Sub
    isBusy = True
    policy("Safety")("OperationId") = NextOperationId()
    Set result = ReloadProtectedLedgers(settingsBook, policy("Safety"))
    ClearResults
    isBusy = False
    SetStatus LedgerResultMessage(result)
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub SyncButton_Click()
    On Error GoTo Failed
    If Len(recoveryOperationId) > 0 Then Exit Sub
    If Not isBusy Then ConfirmPlan PlanLedgerSync(policy)
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub WeeklyMenu_Click()
    On Error GoTo Failed
    If Not CanLeave() Then Exit Sub
    ShowPane "OperationsPane"
    ConfirmPlan PlanLedgerWeekly(policy)
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub RecoveryMenu_Click()
    Dim pending As Object, id As Variant, targetId As String, childId As String
    Dim controlName As Variant, isProtected As Boolean, isReadingJournal As Boolean
    On Error GoTo Failed
    If isBusy Then Exit Sub
    isProtected = (Len(recoveryOperationId) > 0)
    If Not isProtected Then
        If Not CanLeave() Then Exit Sub
    End If
    RecoveryId.Clear
    isReadingJournal = True
    Set pending = PendingSafetyOperations(policy("Safety"))
    isReadingJournal = False
    If isProtected Then
        targetId = recoveryOperationId
        Do
            childId = ""
            For Each id In pending.keys
                If StrComp(pending(id)("ResumeOf"), targetId, vbBinaryCompare) = 0 Then
                    If Len(childId) > 0 Then Err.Raise vbObjectError + 804, , "再開履歴が分岐しています。"
                    childId = CStr(id)
                End If
            Next id
            If Len(childId) = 0 Then Exit Do
            targetId = childId
        Loop
        If Not pending.Exists(targetId) Then
            SetStatus "未完了ジャーナルが見つかりません。保存結果の判定には使えません。確認または「閉じる」を選んでください。操作ID " & targetId
            Exit Sub
        End If
        RecoveryId.AddItem targetId
        RecoveryId.listIndex = 0
    Else
        For Each id In pending.keys
            RecoveryId.AddItem CStr(id)
        Next id
    End If
    For Each controlName In Array("ReloadButton", "SyncButton", "BackupButton", "PruneButton", "RestoreButton")
        OperationsPane.Controls(controlName).Enabled = Not isProtected
    Next controlName
    ShowPane "OperationsPane"
    If isProtected Then
        SetStatus "入力を保持しています。復旧対象 " & targetId
    Else
        SetStatus "中断操作 " & pending.count & "件"
    End If
    Exit Sub
Failed:
    If isReadingJournal Then
        SetStatus "復旧情報を確認できません。入力を保持しています。 " & Err.description
    Else
        ReportError
    End If
End Sub

Private Sub InspectButton_Click()
    Dim status As Object, finding As Variant, message As String
    On Error GoTo Failed
    If RecoveryId.listIndex < 0 Then Exit Sub
    Set status = InspectSafetyRecovery(policy("Safety"), RecoveryId.value)
    For Each finding In status("Findings")
        message = message & finding("State") & "  "
    Next finding
    SetStatus status("Operation") & "  " & message
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ResumeButton_Click()
    Dim result As Object
    On Error GoTo Failed
    If isBusy Or RecoveryId.listIndex < 0 Then Exit Sub
    If MsgBox("選択した中断操作を状態確認のうえ再開しますか？", vbYesNo + vbQuestion, "Controller") <> vbYes Then Exit Sub
    isBusy = True
    policy("RecoveryConfirmation") = RecoveryId.value
    policy("Safety")("ResumeOf") = RecoveryId.value
    policy("Safety")("OperationId") = NextOperationId()
    activeOperationId = CStr(RecoveryId.value)
    Set result = ResumeSafetyOperation(settingsBook, policy, RecoveryId.value, recoverySaveConfirmed And Len(recoveryOperationId) > 0)
    activeOperationId = ""
    Select Case CStr(result("State"))
        Case "Uncertain", "SaveStateUnknown", "SavedVerificationFailed", "SavedUnverified", "PartialSuccess"
            If Len(recoveryOperationId) = 0 Then recoveryOperationId = CStr(RecoveryId.value)
        Case "Verified", "SavedRefreshFailed", "AlreadyApplied"
            recoverySaveConfirmed = True
            If Not result.Exists("RecoveryJournalCompleted") Then
                If Len(recoveryOperationId) = 0 Then recoveryOperationId = CStr(RecoveryId.value)
            End If
    End Select
    policy.Remove "RecoveryConfirmation"
    policy("Safety").Remove "ResumeOf"
    isBusy = False
    Select Case CStr(result("State"))
        Case "Verified", "SavedRefreshFailed", "AlreadyApplied"
            If result.Exists("RecoveryJournalCompleted") Then
                recoveryOperationId = ""
                recoveryInputPane = ""
                recoverySaveConfirmed = False
                EntryD.Enabled = True
                EntryR.Enabled = True
                ReloadButton.Enabled = True
                SyncButton.Enabled = True
                BackupButton.Enabled = True
                PruneButton.Enabled = True
                RestoreButton.Enabled = True
                ClearResults
            End If
    End Select
    If Len(recoveryOperationId) > 0 Then RecoveryId.Clear
    SetStatus LedgerResultMessage(result)
    Exit Sub
Failed:
    If Len(recoveryOperationId) > 0 Then RecoveryId.Clear
    ReportError
End Sub

Private Sub CopyNameButton_Click()
    CopyDetail "PersonName"
End Sub

Private Sub CopyAddressButton_Click()
    CopyDetail "TaxAddress"
End Sub

Private Sub CopyCommonButton_Click()
    CopyDetail "CommonNumber"
End Sub

Private Sub FromDate_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ConfirmDate FromDate, Cancel
End Sub

Private Sub ToDate_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ConfirmDate ToDate, Cancel
End Sub

Private Sub ValueD1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD1.Tag) = 0 Or ValueD1.Locked Then Exit Sub
    ConfirmDate ValueD1, Cancel
End Sub

Private Sub ValueD2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD2.Tag) = 0 Or ValueD2.Locked Then Exit Sub
    ConfirmDate ValueD2, Cancel
End Sub

Private Sub ValueD3_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD3.Tag) = 0 Or ValueD3.Locked Then Exit Sub
    ConfirmDate ValueD3, Cancel
End Sub

Private Sub ValueD4_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD4.Tag) = 0 Or ValueD4.Locked Then Exit Sub
    ConfirmDate ValueD4, Cancel
End Sub

Private Sub ValueD5_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD5.Tag) = 0 Or ValueD5.Locked Then Exit Sub
    ConfirmDate ValueD5, Cancel
End Sub

Private Sub ValueD6_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD6.Tag) = 0 Or ValueD6.Locked Then Exit Sub
    ConfirmDate ValueD6, Cancel
End Sub

Private Sub ValueD7_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD7.Tag) = 0 Or ValueD7.Locked Then Exit Sub
    ConfirmDate ValueD7, Cancel
End Sub

Private Sub ValueD8_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD8.Tag) = 0 Or ValueD8.Locked Then Exit Sub
    ConfirmDate ValueD8, Cancel
End Sub

Private Sub ValueD9_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD9.Tag) = 0 Or ValueD9.Locked Then Exit Sub
    ConfirmDate ValueD9, Cancel
End Sub

Private Sub ValueD10_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD10.Tag) = 0 Or ValueD10.Locked Then Exit Sub
    ConfirmDate ValueD10, Cancel
End Sub

Private Sub ValueD11_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD11.Tag) = 0 Or ValueD11.Locked Then Exit Sub
    ConfirmDate ValueD11, Cancel
End Sub

Private Sub ValueD12_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD12.Tag) = 0 Or ValueD12.Locked Then Exit Sub
    ConfirmDate ValueD12, Cancel
End Sub

Private Sub ValueD13_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD13.Tag) = 0 Or ValueD13.Locked Then Exit Sub
    ConfirmDate ValueD13, Cancel
End Sub

Private Sub ValueD14_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD14.Tag) = 0 Or ValueD14.Locked Then Exit Sub
    ConfirmDate ValueD14, Cancel
End Sub

Private Sub ValueD15_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD15.Tag) = 0 Or ValueD15.Locked Then Exit Sub
    ConfirmDate ValueD15, Cancel
End Sub

Private Sub ValueD16_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD16.Tag) = 0 Or ValueD16.Locked Then Exit Sub
    ConfirmDate ValueD16, Cancel
End Sub

Private Sub ValueR1_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR1.Tag) = 0 Or ValueR1.Locked Then Exit Sub
    ConfirmDate ValueR1, Cancel
End Sub

Private Sub ValueR2_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR2.Tag) = 0 Or ValueR2.Locked Then Exit Sub
    ConfirmDate ValueR2, Cancel
End Sub

Private Sub ValueR3_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR3.Tag) = 0 Or ValueR3.Locked Then Exit Sub
    ConfirmDate ValueR3, Cancel
End Sub

Private Sub ValueR4_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR4.Tag) = 0 Or ValueR4.Locked Then Exit Sub
    ConfirmDate ValueR4, Cancel
End Sub

Private Sub ValueR5_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR5.Tag) = 0 Or ValueR5.Locked Then Exit Sub
    ConfirmDate ValueR5, Cancel
End Sub

Private Sub ValueR6_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR6.Tag) = 0 Or ValueR6.Locked Then Exit Sub
    ConfirmDate ValueR6, Cancel
End Sub

Private Sub ValueR7_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR7.Tag) = 0 Or ValueR7.Locked Then Exit Sub
    ConfirmDate ValueR7, Cancel
End Sub

Private Sub ValueR8_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR8.Tag) = 0 Or ValueR8.Locked Then Exit Sub
    ConfirmDate ValueR8, Cancel
End Sub

Private Sub ValueR9_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR9.Tag) = 0 Or ValueR9.Locked Then Exit Sub
    ConfirmDate ValueR9, Cancel
End Sub

Private Sub ValueR10_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR10.Tag) = 0 Or ValueR10.Locked Then Exit Sub
    ConfirmDate ValueR10, Cancel
End Sub

Private Sub ValueR11_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR11.Tag) = 0 Or ValueR11.Locked Then Exit Sub
    ConfirmDate ValueR11, Cancel
End Sub

Private Sub ValueR12_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR12.Tag) = 0 Or ValueR12.Locked Then Exit Sub
    ConfirmDate ValueR12, Cancel
End Sub

Private Sub ValueR13_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR13.Tag) = 0 Or ValueR13.Locked Then Exit Sub
    ConfirmDate ValueR13, Cancel
End Sub

Private Sub ValueR14_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR14.Tag) = 0 Or ValueR14.Locked Then Exit Sub
    ConfirmDate ValueR14, Cancel
End Sub

Private Sub ValueR15_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR15.Tag) = 0 Or ValueR15.Locked Then Exit Sub
    ConfirmDate ValueR15, Cancel
End Sub

Private Sub ValueR16_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR16.Tag) = 0 Or ValueR16.Locked Then Exit Sub
    ConfirmDate ValueR16, Cancel
End Sub

Private Function CanSubmit() As Boolean
    If isBusy Or Len(recoveryOperationId) > 0 Then Exit Function
    CanSubmit = (persistence = "Input" Or persistence = "Draft")
    If persistence <> "Draft" Or currentPane <> "RegisterPane" Then Exit Function
    If StrComp(CStr(policy("Role")), "PartTime", vbTextCompare) = 0 Then
        CanSubmit = (SafetyInputState(draftBaseline, EntryValues(RegisterPane), persistence) = "Unsaved")
    End If
End Function

Private Function DateFormat(ByVal id As String) As String
    DateFormat = "yyyy/mm/dd"
    If fields.Exists(id) Then
        If Len(WriteText(fields(id), "表示形式")) > 0 Then DateFormat = WriteText(fields(id), "表示形式")
    End If
End Function

Private Sub OpenCalendar(ByVal target As MSForms.TextBox)
    On Error GoTo Failed
    If target.Locked Or isBusy Then Exit Sub
    If Len(WriteText(options, "CalendarMacro")) = 0 Then
        SetStatus "会社カレンダーの接続設定がありません。日付は手入力できます。"
        Exit Sub
    End If
    Application.Run CStr(options("CalendarMacro")), Me, target
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub FromCalendar_Click()
    OpenCalendar FromDate
End Sub

Private Sub ToCalendar_Click()
    OpenCalendar ToDate
End Sub

Private Sub EntryCalendar(ByVal pane As MSForms.Frame)
    Dim target As MSForms.control
    On Error GoTo Failed
    Set target = pane.Controls("Entry" & pane.Tag).ActiveControl
    If Not TypeOf target Is MSForms.TextBox Then
        SetStatus "日付欄を選択してください。"
        Exit Sub
    End If
    If Len(target.Tag) = 0 Then Exit Sub
    If LCase$(WriteText(fields(target.Tag), "データ変換種別")) <> "date" Then
        SetStatus "日付欄を選択してください。"
        Exit Sub
    End If
    OpenCalendar target
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub DetailCalendar_Click()
    EntryCalendar DetailPane
End Sub

Private Sub RegisterCalendar_Click()
    EntryCalendar RegisterPane
End Sub

Private Sub LogButton_Click()
    Dim data As Variant, row As Long, first As Long, column As Long, message As String
    On Error GoTo Failed
    data = ReadSafetyLog(policy("Safety"), LogKind.value)
    If IsEmpty(data) Then
        SafetyOutput.value = "ログはありません。"
        Exit Sub
    End If
    first = UBound(data, 1) - 29
    If first < LBound(data, 1) Then first = LBound(data, 1)
    For row = first To UBound(data, 1)
        For column = LBound(data, 2) To UBound(data, 2)
            message = message & CStr(data(row, column)) & vbTab
        Next column
        message = message & vbCrLf
    Next row
    SafetyOutput.value = message
    SetStatus LogKind.value & " 全" & UBound(data, 1) & "件  最新30件まで表示"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub BackupButton_Click()
    On Error GoTo Failed
    If Len(recoveryOperationId) > 0 Then Exit Sub
    If isBusy Or SafetyLedger.listIndex < 0 Then Exit Sub
    RequireWritableLedger policy, SafetyLedger.value
    policy("Safety")("OperationId") = NextOperationId()
    BackupId.value = BackupLedgerDay(policy("Safety"), SafetyLedger.value)
    SetStatus "バックアップ確認済み " & BackupId.value
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub PruneButton_Click()
    Dim count As Long
    On Error GoTo Failed
    If Len(recoveryOperationId) > 0 Then Exit Sub
    If isBusy Or SafetyLedger.listIndex < 0 Then Exit Sub
    RequireRestoreAdministrator policy
    RequireWritableLedger policy, SafetyLedger.value
    If MsgBox("指定管理簿の期限切れバックアップを整理しますか？", vbYesNo + vbQuestion, "Controller") <> vbYes Then Exit Sub
    policy("Safety")("OperationId") = NextOperationId()
    count = PruneSafetyBackups(policy("Safety"), SafetyLedger.value)
    SetStatus "保持期限の整理 " & count & "件"
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub RestoreButton_Click()
    On Error GoTo Failed
    If Len(recoveryOperationId) > 0 Then Exit Sub
    If isBusy Or SafetyLedger.listIndex < 0 Or Len(Trim$(BackupId.Text)) = 0 Then Exit Sub
    ConfirmPlan PlanLedgerRestore(policy, SafetyLedger.value, BackupId.Text)
    Exit Sub
Failed:
    ReportError
End Sub

Private Sub ValueD17_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD17.Tag) = 0 Or ValueD17.Locked Then Exit Sub
    ConfirmDate ValueD17, Cancel
End Sub

Private Sub ValueD18_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD18.Tag) = 0 Or ValueD18.Locked Then Exit Sub
    ConfirmDate ValueD18, Cancel
End Sub

Private Sub ValueD19_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD19.Tag) = 0 Or ValueD19.Locked Then Exit Sub
    ConfirmDate ValueD19, Cancel
End Sub

Private Sub ValueD20_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD20.Tag) = 0 Or ValueD20.Locked Then Exit Sub
    ConfirmDate ValueD20, Cancel
End Sub

Private Sub ValueD21_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD21.Tag) = 0 Or ValueD21.Locked Then Exit Sub
    ConfirmDate ValueD21, Cancel
End Sub

Private Sub ValueD22_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD22.Tag) = 0 Or ValueD22.Locked Then Exit Sub
    ConfirmDate ValueD22, Cancel
End Sub

Private Sub ValueD23_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD23.Tag) = 0 Or ValueD23.Locked Then Exit Sub
    ConfirmDate ValueD23, Cancel
End Sub

Private Sub ValueD24_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD24.Tag) = 0 Or ValueD24.Locked Then Exit Sub
    ConfirmDate ValueD24, Cancel
End Sub

Private Sub ValueD25_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD25.Tag) = 0 Or ValueD25.Locked Then Exit Sub
    ConfirmDate ValueD25, Cancel
End Sub

Private Sub ValueD26_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD26.Tag) = 0 Or ValueD26.Locked Then Exit Sub
    ConfirmDate ValueD26, Cancel
End Sub

Private Sub ValueD27_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD27.Tag) = 0 Or ValueD27.Locked Then Exit Sub
    ConfirmDate ValueD27, Cancel
End Sub

Private Sub ValueD28_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD28.Tag) = 0 Or ValueD28.Locked Then Exit Sub
    ConfirmDate ValueD28, Cancel
End Sub

Private Sub ValueD29_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD29.Tag) = 0 Or ValueD29.Locked Then Exit Sub
    ConfirmDate ValueD29, Cancel
End Sub

Private Sub ValueD30_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD30.Tag) = 0 Or ValueD30.Locked Then Exit Sub
    ConfirmDate ValueD30, Cancel
End Sub

Private Sub ValueD31_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD31.Tag) = 0 Or ValueD31.Locked Then Exit Sub
    ConfirmDate ValueD31, Cancel
End Sub

Private Sub ValueD32_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD32.Tag) = 0 Or ValueD32.Locked Then Exit Sub
    ConfirmDate ValueD32, Cancel
End Sub

Private Sub ValueD33_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD33.Tag) = 0 Or ValueD33.Locked Then Exit Sub
    ConfirmDate ValueD33, Cancel
End Sub

Private Sub ValueD34_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD34.Tag) = 0 Or ValueD34.Locked Then Exit Sub
    ConfirmDate ValueD34, Cancel
End Sub

Private Sub ValueD35_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD35.Tag) = 0 Or ValueD35.Locked Then Exit Sub
    ConfirmDate ValueD35, Cancel
End Sub

Private Sub ValueD36_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD36.Tag) = 0 Or ValueD36.Locked Then Exit Sub
    ConfirmDate ValueD36, Cancel
End Sub

Private Sub ValueD37_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD37.Tag) = 0 Or ValueD37.Locked Then Exit Sub
    ConfirmDate ValueD37, Cancel
End Sub

Private Sub ValueD38_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD38.Tag) = 0 Or ValueD38.Locked Then Exit Sub
    ConfirmDate ValueD38, Cancel
End Sub

Private Sub ValueD39_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD39.Tag) = 0 Or ValueD39.Locked Then Exit Sub
    ConfirmDate ValueD39, Cancel
End Sub

Private Sub ValueD40_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD40.Tag) = 0 Or ValueD40.Locked Then Exit Sub
    ConfirmDate ValueD40, Cancel
End Sub

Private Sub ValueD41_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD41.Tag) = 0 Or ValueD41.Locked Then Exit Sub
    ConfirmDate ValueD41, Cancel
End Sub

Private Sub ValueD42_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD42.Tag) = 0 Or ValueD42.Locked Then Exit Sub
    ConfirmDate ValueD42, Cancel
End Sub

Private Sub ValueD43_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD43.Tag) = 0 Or ValueD43.Locked Then Exit Sub
    ConfirmDate ValueD43, Cancel
End Sub

Private Sub ValueD44_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD44.Tag) = 0 Or ValueD44.Locked Then Exit Sub
    ConfirmDate ValueD44, Cancel
End Sub

Private Sub ValueD45_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD45.Tag) = 0 Or ValueD45.Locked Then Exit Sub
    ConfirmDate ValueD45, Cancel
End Sub

Private Sub ValueD46_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD46.Tag) = 0 Or ValueD46.Locked Then Exit Sub
    ConfirmDate ValueD46, Cancel
End Sub

Private Sub ValueD47_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD47.Tag) = 0 Or ValueD47.Locked Then Exit Sub
    ConfirmDate ValueD47, Cancel
End Sub

Private Sub ValueD48_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD48.Tag) = 0 Or ValueD48.Locked Then Exit Sub
    ConfirmDate ValueD48, Cancel
End Sub

Private Sub ValueD49_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD49.Tag) = 0 Or ValueD49.Locked Then Exit Sub
    ConfirmDate ValueD49, Cancel
End Sub

Private Sub ValueD50_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD50.Tag) = 0 Or ValueD50.Locked Then Exit Sub
    ConfirmDate ValueD50, Cancel
End Sub

Private Sub ValueD51_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD51.Tag) = 0 Or ValueD51.Locked Then Exit Sub
    ConfirmDate ValueD51, Cancel
End Sub

Private Sub ValueD52_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD52.Tag) = 0 Or ValueD52.Locked Then Exit Sub
    ConfirmDate ValueD52, Cancel
End Sub

Private Sub ValueD53_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD53.Tag) = 0 Or ValueD53.Locked Then Exit Sub
    ConfirmDate ValueD53, Cancel
End Sub

Private Sub ValueD54_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD54.Tag) = 0 Or ValueD54.Locked Then Exit Sub
    ConfirmDate ValueD54, Cancel
End Sub

Private Sub ValueD55_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD55.Tag) = 0 Or ValueD55.Locked Then Exit Sub
    ConfirmDate ValueD55, Cancel
End Sub

Private Sub ValueD56_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD56.Tag) = 0 Or ValueD56.Locked Then Exit Sub
    ConfirmDate ValueD56, Cancel
End Sub

Private Sub ValueR17_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR17.Tag) = 0 Or ValueR17.Locked Then Exit Sub
    ConfirmDate ValueR17, Cancel
End Sub

Private Sub ValueR18_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR18.Tag) = 0 Or ValueR18.Locked Then Exit Sub
    ConfirmDate ValueR18, Cancel
End Sub

Private Sub ValueR19_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR19.Tag) = 0 Or ValueR19.Locked Then Exit Sub
    ConfirmDate ValueR19, Cancel
End Sub

Private Sub ValueR20_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR20.Tag) = 0 Or ValueR20.Locked Then Exit Sub
    ConfirmDate ValueR20, Cancel
End Sub

Private Sub ValueR21_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR21.Tag) = 0 Or ValueR21.Locked Then Exit Sub
    ConfirmDate ValueR21, Cancel
End Sub

Private Sub ValueR22_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR22.Tag) = 0 Or ValueR22.Locked Then Exit Sub
    ConfirmDate ValueR22, Cancel
End Sub

Private Sub ValueR23_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR23.Tag) = 0 Or ValueR23.Locked Then Exit Sub
    ConfirmDate ValueR23, Cancel
End Sub

Private Sub ValueR24_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR24.Tag) = 0 Or ValueR24.Locked Then Exit Sub
    ConfirmDate ValueR24, Cancel
End Sub

Private Sub ValueR25_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR25.Tag) = 0 Or ValueR25.Locked Then Exit Sub
    ConfirmDate ValueR25, Cancel
End Sub

Private Sub ValueR26_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR26.Tag) = 0 Or ValueR26.Locked Then Exit Sub
    ConfirmDate ValueR26, Cancel
End Sub

Private Sub ValueR27_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR27.Tag) = 0 Or ValueR27.Locked Then Exit Sub
    ConfirmDate ValueR27, Cancel
End Sub

Private Sub ValueR28_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR28.Tag) = 0 Or ValueR28.Locked Then Exit Sub
    ConfirmDate ValueR28, Cancel
End Sub

Private Sub ValueR29_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR29.Tag) = 0 Or ValueR29.Locked Then Exit Sub
    ConfirmDate ValueR29, Cancel
End Sub

Private Sub ValueR30_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR30.Tag) = 0 Or ValueR30.Locked Then Exit Sub
    ConfirmDate ValueR30, Cancel
End Sub

Private Sub ValueR31_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR31.Tag) = 0 Or ValueR31.Locked Then Exit Sub
    ConfirmDate ValueR31, Cancel
End Sub

Private Sub ValueR32_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR32.Tag) = 0 Or ValueR32.Locked Then Exit Sub
    ConfirmDate ValueR32, Cancel
End Sub

Private Sub ValueR33_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR33.Tag) = 0 Or ValueR33.Locked Then Exit Sub
    ConfirmDate ValueR33, Cancel
End Sub

Private Sub ValueR34_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR34.Tag) = 0 Or ValueR34.Locked Then Exit Sub
    ConfirmDate ValueR34, Cancel
End Sub

Private Sub ValueR35_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR35.Tag) = 0 Or ValueR35.Locked Then Exit Sub
    ConfirmDate ValueR35, Cancel
End Sub

Private Sub ValueR36_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR36.Tag) = 0 Or ValueR36.Locked Then Exit Sub
    ConfirmDate ValueR36, Cancel
End Sub

Private Sub ValueR37_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR37.Tag) = 0 Or ValueR37.Locked Then Exit Sub
    ConfirmDate ValueR37, Cancel
End Sub

Private Sub ValueR38_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR38.Tag) = 0 Or ValueR38.Locked Then Exit Sub
    ConfirmDate ValueR38, Cancel
End Sub

Private Sub ValueR39_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR39.Tag) = 0 Or ValueR39.Locked Then Exit Sub
    ConfirmDate ValueR39, Cancel
End Sub

Private Sub ValueR40_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR40.Tag) = 0 Or ValueR40.Locked Then Exit Sub
    ConfirmDate ValueR40, Cancel
End Sub

Private Sub ValueR41_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR41.Tag) = 0 Or ValueR41.Locked Then Exit Sub
    ConfirmDate ValueR41, Cancel
End Sub

Private Sub ValueR42_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR42.Tag) = 0 Or ValueR42.Locked Then Exit Sub
    ConfirmDate ValueR42, Cancel
End Sub

Private Sub ValueR43_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR43.Tag) = 0 Or ValueR43.Locked Then Exit Sub
    ConfirmDate ValueR43, Cancel
End Sub

Private Sub ValueR44_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR44.Tag) = 0 Or ValueR44.Locked Then Exit Sub
    ConfirmDate ValueR44, Cancel
End Sub

Private Sub ValueR45_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR45.Tag) = 0 Or ValueR45.Locked Then Exit Sub
    ConfirmDate ValueR45, Cancel
End Sub

Private Sub ValueR46_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR46.Tag) = 0 Or ValueR46.Locked Then Exit Sub
    ConfirmDate ValueR46, Cancel
End Sub

Private Sub ValueR47_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR47.Tag) = 0 Or ValueR47.Locked Then Exit Sub
    ConfirmDate ValueR47, Cancel
End Sub

Private Sub ValueR48_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR48.Tag) = 0 Or ValueR48.Locked Then Exit Sub
    ConfirmDate ValueR48, Cancel
End Sub

Private Sub ValueR49_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR49.Tag) = 0 Or ValueR49.Locked Then Exit Sub
    ConfirmDate ValueR49, Cancel
End Sub

Private Sub ValueR50_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR50.Tag) = 0 Or ValueR50.Locked Then Exit Sub
    ConfirmDate ValueR50, Cancel
End Sub

Private Sub ValueR51_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR51.Tag) = 0 Or ValueR51.Locked Then Exit Sub
    ConfirmDate ValueR51, Cancel
End Sub

Private Sub ValueR52_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR52.Tag) = 0 Or ValueR52.Locked Then Exit Sub
    ConfirmDate ValueR52, Cancel
End Sub

Private Sub ValueR53_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR53.Tag) = 0 Or ValueR53.Locked Then Exit Sub
    ConfirmDate ValueR53, Cancel
End Sub

Private Sub ValueR54_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR54.Tag) = 0 Or ValueR54.Locked Then Exit Sub
    ConfirmDate ValueR54, Cancel
End Sub

Private Sub ValueR55_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR55.Tag) = 0 Or ValueR55.Locked Then Exit Sub
    ConfirmDate ValueR55, Cancel
End Sub

Private Sub ValueR56_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR56.Tag) = 0 Or ValueR56.Locked Then Exit Sub
    ConfirmDate ValueR56, Cancel
End Sub


Private Sub ValueD57_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD57.Tag) = 0 Or ValueD57.Locked Then Exit Sub
    ConfirmDate ValueD57, Cancel
End Sub

Private Sub ValueD58_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD58.Tag) = 0 Or ValueD58.Locked Then Exit Sub
    ConfirmDate ValueD58, Cancel
End Sub

Private Sub ValueD59_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD59.Tag) = 0 Or ValueD59.Locked Then Exit Sub
    ConfirmDate ValueD59, Cancel
End Sub

Private Sub ValueD60_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD60.Tag) = 0 Or ValueD60.Locked Then Exit Sub
    ConfirmDate ValueD60, Cancel
End Sub

Private Sub ValueD61_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD61.Tag) = 0 Or ValueD61.Locked Then Exit Sub
    ConfirmDate ValueD61, Cancel
End Sub

Private Sub ValueD62_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD62.Tag) = 0 Or ValueD62.Locked Then Exit Sub
    ConfirmDate ValueD62, Cancel
End Sub

Private Sub ValueD63_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD63.Tag) = 0 Or ValueD63.Locked Then Exit Sub
    ConfirmDate ValueD63, Cancel
End Sub

Private Sub ValueD64_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueD64.Tag) = 0 Or ValueD64.Locked Then Exit Sub
    ConfirmDate ValueD64, Cancel
End Sub

Private Sub ValueR57_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR57.Tag) = 0 Or ValueR57.Locked Then Exit Sub
    ConfirmDate ValueR57, Cancel
End Sub

Private Sub ValueR58_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR58.Tag) = 0 Or ValueR58.Locked Then Exit Sub
    ConfirmDate ValueR58, Cancel
End Sub

Private Sub ValueR59_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR59.Tag) = 0 Or ValueR59.Locked Then Exit Sub
    ConfirmDate ValueR59, Cancel
End Sub

Private Sub ValueR60_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR60.Tag) = 0 Or ValueR60.Locked Then Exit Sub
    ConfirmDate ValueR60, Cancel
End Sub

Private Sub ValueR61_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR61.Tag) = 0 Or ValueR61.Locked Then Exit Sub
    ConfirmDate ValueR61, Cancel
End Sub

Private Sub ValueR62_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR62.Tag) = 0 Or ValueR62.Locked Then Exit Sub
    ConfirmDate ValueR62, Cancel
End Sub

Private Sub ValueR63_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR63.Tag) = 0 Or ValueR63.Locked Then Exit Sub
    ConfirmDate ValueR63, Cancel
End Sub

Private Sub ValueR64_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    If Len(ValueR64.Tag) = 0 Or ValueR64.Locked Then Exit Sub
    ConfirmDate ValueR64, Cancel
End Sub


