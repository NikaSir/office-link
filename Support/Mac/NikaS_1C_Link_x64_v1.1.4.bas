Attribute VB_Name = "NikaS_1C_Link_x64"
Option Explicit
Option Compare Binary

' Paste one external 1C link into Word or classic Outlook.
' Import this standard module separately into each host's VBA project.
' Version 1.1.4: Russian dialogs for Word for Mac and Word/classic Outlook x64.
' No added VBA references or external scripts are required.
' All source text is ASCII so VBE import does not depend on a code page.
' Clipboard text and inserted links remain Unicode.

Private Enum NikaS_MessageId
    ntCaption
    ntStage
    ntErrorCode
    ntOfficeApp
    ntInsertionRange
    ntCursorMoved
    ntClipboardStage
    ntParseStage
    ntInsertStage
    ntMoveStage
    ntInsertedCursorFailed
    ntInsertFailed
    ntPlatform
    ntTooLong
    ntEmptyClipboard
    ntControlInText
    ntExternalOnly
    ntMultipleLinks
    ntIncomplete
    ntWhitespace
    ntMarkup
    ntInvalidPercent
    ntUserInfo
    ntMissingServer
    ntTitleSeparator
    ntExtraLines
    ntEmptyTitle
    ntOfficeName
    ntProtectedView
    ntOpenDocument
    ntWordCursor
    ntOutlookWindow
    ntNewOrReply
    ntWindowType
    ntSeparateDraft
    ntInlineDraft
    ntOpenCompose
    ntClickDraft
    ntMailType
    ntMailOnly
    ntMailState
    ntAlreadySent
    ntMailFormat
    ntChooseFormat
    ntSeparateEditor
    ntInlineEditor
    ntNoEditor
    ntHost
    ntClickText
    ntSelectionDoc
    ntWrongEditor
    ntReadOnly
    ntProtectedDocument
    ntSelectionBounds
    ntCollapsedCursor
    ntBodyArea
    ntBodyCursor
    ntOrdinaryText
    ntBeforeCellEnd
    ntNoPosition
    ntFirstWindow
    ntActiveEditorWindow
    ntAppCursor
    ntNoCursor
    ntCheckOwner
    ntOtherDocument
    ntClickAgain
    ntOutlookCursor
    ntCheckReadOnly
    ntCheckProtection
    ntCheckContext
    ntCheckCell
    ntCloseTemp
    ntRestoreCursor
    ntMacRead
    ntClipboardBusy
    ntNoText
    ntWinRead
    ntInvalidBuffer
    ntWinLock
    ntInvalidTermination
End Enum
Private Const NIKAS_SCHEME As String = "e1c://"
Private Const NIKAS_MAX_RAW_CHARS As Long = 32767
Private Const NIKAS_CF_UNICODETEXT As Long = 13

' Numeric Office constants keep the module independent of host references.
Private Const NIKAS_OL_EXPLORER As Long = 34
Private Const NIKAS_OL_INSPECTOR As Long = 35
Private Const NIKAS_OL_MAIL As Long = 43
Private Const NIKAS_OL_HTML As Long = 2
Private Const NIKAS_OL_RTF As Long = 3
Private Const NIKAS_WD_NO_PROTECTION As Long = -1
Private Const NIKAS_WD_INSERTION_POINT As Long = 1
Private Const NIKAS_WD_MAIN_TEXT_STORY As Long = 1
Private Const NIKAS_WD_CHARACTER As Long = 1
Private Const NIKAS_WD_COLLAPSE_END As Long = 0
Private Const NIKAS_WD_AT_ROW_MARKER As Long = 31
Private Const NIKAS_WD_IN_FIELD_CODE As Long = 44
Private Const NIKAS_WD_IN_FIELD_RESULT As Long = 45
Private Const NIKAS_WD_IN_CONTENT_CONTROL As Long = 46

#If Mac Then
    ' Word for Mac reads the clipboard through its own object model.
#ElseIf Win64 Then
    Private Declare PtrSafe Function NikaS_GetActiveWindow Lib "user32" _
        Alias "GetActiveWindow" () As LongPtr
    Private Declare PtrSafe Function NikaS_MessageBoxW Lib "user32" _
        Alias "MessageBoxW" (ByVal ownerHwnd As LongPtr, ByVal messagePtr As LongPtr, _
        ByVal captionPtr As LongPtr, ByVal flags As Long) As Long
    Private Declare PtrSafe Function NikaS_OpenClipboard Lib "user32" _
        Alias "OpenClipboard" (ByVal ownerHwnd As LongPtr) As Long
    Private Declare PtrSafe Function NikaS_CloseClipboard Lib "user32" _
        Alias "CloseClipboard" () As Long
    Private Declare PtrSafe Function NikaS_IsClipboardFormatAvailable _
        Lib "user32" Alias "IsClipboardFormatAvailable" _
        (ByVal clipFormat As Long) As Long
    Private Declare PtrSafe Function NikaS_GetClipboardData Lib "user32" _
        Alias "GetClipboardData" (ByVal clipFormat As Long) As LongPtr
    Private Declare PtrSafe Function NikaS_GlobalLock Lib "kernel32" _
        Alias "GlobalLock" (ByVal memoryHandle As LongPtr) As LongPtr
    Private Declare PtrSafe Function NikaS_GlobalUnlock Lib "kernel32" _
        Alias "GlobalUnlock" (ByVal memoryHandle As LongPtr) As Long
    Private Declare PtrSafe Function NikaS_GlobalSize Lib "kernel32" _
        Alias "GlobalSize" (ByVal memoryHandle As LongPtr) As LongPtr
    Private Declare PtrSafe Sub NikaS_CopyMemory Lib "kernel32" _
        Alias "RtlMoveMemory" (ByVal destination As LongPtr, _
        ByVal source As LongPtr, ByVal byteCount As LongPtr)
#End If

' Word supplies one control object. The command only needs the current insertion point.
Public Sub NikaS_WordInsert1C_113(ByVal control As Object)
    NikaS_Paste1CLink
End Sub

Public Sub NikaS_Paste1CLink()
#If Mac Or Win64 Then
    Dim host As Object
    Dim targetDocument As Object
    Dim targetSelection As Object
    Dim anchor As Object
    Dim insertedLink As Object
    Dim afterLink As Object
    Dim clipboardText As String
    Dim url As String
    Dim displayText As String
    Dim reason As String
    Dim linkWasInserted As Boolean
    Dim stage As String
    Dim failureNumber As Long
    Dim diagnostic As String

    On Error GoTo Failed
    stage = NikaS_Text(ntOfficeApp)
    Set host = Application

    If Not NikaS_GetInsertionTarget(host, targetDocument, _
            targetSelection, reason) Then GoTo Rejected

    ' Capture an independent range BEFORE Mac clipboard reading creates
    ' a temporary document, which may call other installed Word event handlers.
    ' Never reacquire a global Selection afterward.
    stage = NikaS_Text(ntInsertionRange)
    Set anchor = targetSelection.Range.Duplicate
    If Not (anchor.Document Is targetDocument) Or anchor.Start <> anchor.End Then
        reason = NikaS_Text(ntCursorMoved)
        GoTo Rejected
    End If
    stage = NikaS_Text(ntClipboardStage)
    If Not NikaS_ReadClipboardText(clipboardText, reason) Then GoTo Rejected
    stage = NikaS_Text(ntParseStage)
    If Not NikaS_Parse1CLink(clipboardText, url, displayText, reason) Then _
        GoTo Rejected

    ' One document mutation: a hyperlink at an empty insertion point.
    ' Address receives the COMPLETE original URL, including # and its suffix.
    ' Do not split #e1cib/... into SubAddress or URL-encode the address.
    ' Positional arguments are required for late binding in both hosts.
    stage = NikaS_Text(ntInsertStage)
    Set insertedLink = targetDocument.Hyperlinks.Add( _
        anchor, url, vbNullString, vbNullString, displayText)
    linkWasInserted = True

    stage = NikaS_Text(ntMoveStage)
    Set afterLink = insertedLink.Range.Duplicate
    afterLink.Collapse NIKAS_WD_COLLAPSE_END
    afterLink.Select
    Exit Sub

Rejected:
    NikaS_Notify reason
    Exit Sub

Failed:
    failureNumber = Err.Number
    diagnostic = NikaS_Diagnostic(stage, failureNumber)
    If linkWasInserted Then
        NikaS_Notify NikaS_Text(ntInsertedCursorFailed) & vbCrLf & diagnostic
    Else
        NikaS_Notify NikaS_Text(ntInsertFailed) & vbCrLf & diagnostic
    End If
#Else
    NikaS_Notify NikaS_Text(ntPlatform)
#End If
End Sub

' Pure parser: no clipboard, Office, files, network, or UI calls.
' On failure, both output strings are empty and reason is nonempty.
' Allowed input: URL; Title: URL; or one title line followed by the URL.
' Outer ASCII spaces and CR/LF are ignored. The URL itself is not changed.
Public Function NikaS_Parse1CLink(ByVal rawText As String, _
        ByRef url As String, ByRef caption As String, _
        ByRef reason As String) As Boolean
    Dim text As String
    Dim candidate As String
    Dim title As String
    Dim prefix As String
    Dim schemeAt As Long
    Dim lineBreakAt As Long
    Dim authorityEnd As Long
    Dim delimiterAt As Long
    Dim i As Long
    Dim codeUnit As Long
    Dim ch As String

    url = vbNullString
    caption = vbNullString
    reason = vbNullString

    If Len(rawText) > NIKAS_MAX_RAW_CHARS Then
        reason = NikaS_Text(ntTooLong)
        Exit Function
    End If

    text = NikaS_TrimOuterText(rawText)
    If Len(text) = 0 Then
        reason = NikaS_Text(ntEmptyClipboard)
        Exit Function
    End If

    ' Only CR and LF can separate the two lines; reject format characters,
    ' other controls, and malformed UTF-16 in both the title and address.
    For i = 1 To Len(text)
        codeUnit = NikaS_ReadScalar(text, i)
        If NikaS_IsForbiddenTextScalar(codeUnit) Then
            reason = NikaS_Text(ntControlInText)
            Exit Function
        End If
    Next i

    schemeAt = NikaS_FindScheme(text, 1)
    If schemeAt = 0 Then
        reason = NikaS_Text(ntExternalOnly)
        Exit Function
    End If
    If NikaS_FindScheme(text, schemeAt + Len(NIKAS_SCHEME)) > 0 Then
        reason = NikaS_Text(ntMultipleLinks)
        Exit Function
    End If

    candidate = Mid$(text, schemeAt)
    If Len(candidate) <= Len(NIKAS_SCHEME) Then
        reason = NikaS_Text(ntIncomplete)
        Exit Function
    End If

    For i = 1 To Len(candidate)
        ch = Mid$(candidate, i, 1)
        codeUnit = AscW(ch)
        If codeUnit < 0 Then codeUnit = codeUnit + 65536
        If NikaS_IsUrlWhitespaceOrControl(codeUnit) Then
            reason = NikaS_Text(ntWhitespace)
            Exit Function
        End If
        If ch = "<" Or ch = ">" Or ch = Chr$(34) Or ch = "\" Then
            reason = NikaS_Text(ntMarkup)
            Exit Function
        End If
        If ch = "%" Then
            If Not NikaS_IsHexDigit(Mid$(candidate, i + 1, 1)) Or _
                    Not NikaS_IsHexDigit(Mid$(candidate, i + 2, 1)) Then
                reason = NikaS_Text(ntInvalidPercent)
                Exit Function
            End If
        End If
    Next i

    ' Require a nonempty authority between e1c:// and the first /, ? or #.
    authorityEnd = Len(candidate) + 1
    For i = 1 To 3
        ch = Mid$("/?#", i, 1)
        delimiterAt = InStr(Len(NIKAS_SCHEME) + 1, candidate, ch, vbBinaryCompare)
        If delimiterAt > 0 And delimiterAt < authorityEnd Then _
            authorityEnd = delimiterAt
    Next i
    If authorityEnd <= Len(NIKAS_SCHEME) + 1 Then
        reason = NikaS_Text(ntMissingServer)
        Exit Function
    End If
    If InStr(1, Mid$(candidate, Len(NIKAS_SCHEME) + 1, _
            authorityEnd - Len(NIKAS_SCHEME) - 1), "@", vbBinaryCompare) > 0 Then
        reason = NikaS_Text(ntUserInfo)
        Exit Function
    End If

    prefix = Left$(text, schemeAt - 1)
    If Len(prefix) > 0 Then
        prefix = Replace(prefix, vbCrLf, vbLf)
        prefix = Replace(prefix, vbCr, vbLf)
        prefix = Trim$(prefix)
        lineBreakAt = InStr(1, prefix, vbLf, vbBinaryCompare)

        If lineBreakAt = 0 Then
            If Right$(prefix, 1) <> ":" Then
                reason = NikaS_Text(ntTitleSeparator)
                Exit Function
            End If
            title = Trim$(Left$(prefix, Len(prefix) - 1))
        Else
            If lineBreakAt <> Len(prefix) Then
                reason = NikaS_Text(ntExtraLines)
                Exit Function
            End If
            title = Trim$(Left$(prefix, Len(prefix) - 1))
            If Right$(title, 1) = ":" Then _
                title = Trim$(Left$(title, Len(title) - 1))
        End If

        If Len(title) = 0 Then
            reason = NikaS_Text(ntEmptyTitle)
            Exit Function
        End If
    End If

    url = candidate
    If Len(title) > 0 Then
        caption = title
    Else
        caption = candidate
    End If
    NikaS_Parse1CLink = True
End Function

Private Function NikaS_TrimOuterText(ByVal value As String) As String
    Dim first As Long
    Dim last As Long
    Dim ch As String

    first = 1
    last = Len(value)
    Do While first <= last
        ch = Mid$(value, first, 1)
        If ch <> " " And ch <> vbCr And ch <> vbLf Then Exit Do
        first = first + 1
    Loop
    Do While last >= first
        ch = Mid$(value, last, 1)
        If ch <> " " And ch <> vbCr And ch <> vbLf Then Exit Do
        last = last - 1
    Loop
    If last >= first Then _
        NikaS_TrimOuterText = Mid$(value, first, last - first + 1)
End Function

Private Function NikaS_FindScheme(ByVal text As String, ByVal startAt As Long) As Long
    Dim digitAt As Long
    Dim first As String
    Dim third As String

    digitAt = InStr(startAt + 1, text, "1", vbBinaryCompare)
    Do While digitAt > 0
        first = Mid$(text, digitAt - 1, 1)
        third = Mid$(text, digitAt + 1, 1)
        If (first = "e" Or first = "E") And (third = "c" Or third = "C") And _
                Mid$(text, digitAt + 2, 3) = "://" Then
            NikaS_FindScheme = digitAt - 1
            Exit Function
        End If
        digitAt = InStr(digitAt + 1, text, "1", vbBinaryCompare)
    Loop
End Function

Private Function NikaS_ReadScalar(ByVal text As String, ByRef position As Long) As Long
    Dim unit As Long
    Dim low As Long

    unit = AscW(Mid$(text, position, 1)) And &HFFFF&
    Select Case unit
        Case &HD800& To &HDBFF&
            NikaS_ReadScalar = -1
            If position = Len(text) Then Exit Function
            low = AscW(Mid$(text, position + 1, 1)) And &HFFFF&
            If low < &HDC00& Or low > &HDFFF& Then Exit Function
            NikaS_ReadScalar = &H10000 + (unit - &HD800&) * &H400& + (low - &HDC00&)
            position = position + 1
        Case &HDC00& To &HDFFF&
            NikaS_ReadScalar = -1
        Case Else
            NikaS_ReadScalar = unit
    End Select
End Function

' Unicode 15 General_Category=Format, shared with the Windows parsers.
Private Function NikaS_IsForbiddenTextScalar(ByVal value As Long) As Boolean
    Select Case value
        Case -1, 0 To 9, 11 To 12, 14 To 31, 127 To 159, &H2028 To &H2029, _
                &HAD, &H600 To &H605, &H61C, &H6DD, &H70F, &H890 To &H891, _
                &H8E2, &H180E, &H200B To &H200F, &H202A To &H202E, _
                &H2060 To &H2064, &H2066 To &H206F, &HFEFF&, &HFFF9& To &HFFFB&, _
                &H110BD, &H110CD, &H13430 To &H1343F, &H1BCA0 To &H1BCA3, _
                &H1D173 To &H1D17A, &HE0001, &HE0020 To &HE007F
            NikaS_IsForbiddenTextScalar = True
    End Select
End Function

Private Function NikaS_IsUrlWhitespaceOrControl(ByVal codeUnit As Long) As Boolean
    Select Case codeUnit
        Case 0 To 32, 127 To 160, &H1680, &H2000 To &H200A, _
                &H2028 To &H2029, &H202F, &H205F, &H3000
            NikaS_IsUrlWhitespaceOrControl = True
    End Select
End Function

Private Function NikaS_IsHexDigit(ByVal ch As String) As Boolean
    If Len(ch) <> 1 Then Exit Function
    NikaS_IsHexDigit = (InStr(1, "0123456789ABCDEFabcdef", ch, vbBinaryCompare) > 0)
End Function

Private Function NikaS_GetInsertionTarget(ByVal host As Object, _
        ByRef targetDocument As Object, ByRef targetSelection As Object, _
        ByRef reason As String) As Boolean
    Dim hostName As String
    Dim activeWindow As Object
    Dim protectedWindow As Object
    Dim mail As Object
    Dim selectionDocument As Object
    Dim isOutlook As Boolean
    Dim windowClass As Long
    Dim bodyFormat As Long
    Dim errorNumber As Long
    Dim stage As String
    Dim infoKind As Variant

    On Error GoTo CannotResolve
    Set targetDocument = Nothing
    Set targetSelection = Nothing
    reason = vbNullString
    stage = NikaS_Text(ntOfficeName)
    hostName = LCase$(CStr(host.Name))

    Select Case hostName
        Case "microsoft word", "word"
            ' ActiveDocument may otherwise refer to a document behind
            ' the active Protected View window.
            On Error Resume Next
            Set protectedWindow = host.ActiveProtectedViewWindow
            Err.Clear
            On Error GoTo CannotResolve
            If Not protectedWindow Is Nothing Then
                reason = NikaS_Text(ntProtectedView)
                Exit Function
            End If
            If host.Documents.Count = 0 Then
                reason = NikaS_Text(ntOpenDocument)
                Exit Function
            End If
            stage = NikaS_Text(ntWordCursor)
            Set targetDocument = host.ActiveDocument
            Set targetSelection = host.ActiveWindow.Selection

        Case "outlook", "microsoft outlook"
            isOutlook = True
            stage = NikaS_Text(ntOutlookWindow)
            Set activeWindow = host.ActiveWindow
            If activeWindow Is Nothing Then
                reason = NikaS_Text(ntNewOrReply)
                Exit Function
            End If

            ' Do not use ActiveInspector as a fallback: it can identify
            ' another open message while the Explorer is active.
            stage = NikaS_Text(ntWindowType)
            windowClass = CLng(activeWindow.Class)
            Select Case windowClass
                Case NIKAS_OL_INSPECTOR
                    stage = NikaS_Text(ntSeparateDraft)
                    Set mail = activeWindow.CurrentItem
                Case NIKAS_OL_EXPLORER
                    stage = NikaS_Text(ntInlineDraft)
                    Set mail = activeWindow.ActiveInlineResponse
                Case Else
                    reason = NikaS_Text(ntOpenCompose)
                    Exit Function
            End Select

            If mail Is Nothing Then
                reason = NikaS_Text(ntClickDraft)
                Exit Function
            End If
            stage = NikaS_Text(ntMailType)
            If CLng(mail.Class) <> NIKAS_OL_MAIL Then
                reason = NikaS_Text(ntMailOnly)
                Exit Function
            End If
            stage = NikaS_Text(ntMailState)
            If CBool(mail.Sent) Then
                reason = NikaS_Text(ntAlreadySent)
                Exit Function
            End If
            stage = NikaS_Text(ntMailFormat)
            bodyFormat = CLng(mail.BodyFormat)
            If bodyFormat <> NIKAS_OL_HTML And bodyFormat <> NIKAS_OL_RTF Then
                reason = NikaS_Text(ntChooseFormat)
                Exit Function
            End If

            If windowClass = NIKAS_OL_INSPECTOR Then
                stage = NikaS_Text(ntSeparateEditor)
                Set targetDocument = activeWindow.WordEditor
            Else
                stage = NikaS_Text(ntInlineEditor)
                Set targetDocument = activeWindow.ActiveInlineResponseWordEditor
            End If
            If targetDocument Is Nothing Then
                reason = NikaS_Text(ntNoEditor)
                Exit Function
            End If

            Set targetSelection = NikaS_OutlookSelection(targetDocument, reason)
            If targetSelection Is Nothing Then Exit Function

        Case Else
            reason = NikaS_Text(ntHost)
            Exit Function
    End Select

    If targetDocument Is Nothing Or targetSelection Is Nothing Then
        reason = NikaS_Text(ntClickText)
        Exit Function
    End If
    stage = NikaS_Text(ntSelectionDoc)
    Set selectionDocument = targetSelection.Range.Document
    If Not (selectionDocument Is targetDocument) Then
        reason = NikaS_Text(ntWrongEditor)
        Exit Function
    End If
    If NikaS_Restriction(targetDocument, targetSelection, isOutlook, _
            "ReadOnly", 0, stage) Then
        reason = NikaS_Text(ntReadOnly)
        Exit Function
    End If
    If NikaS_Restriction(targetDocument, targetSelection, isOutlook, _
            "ProtectionType", 0, stage) Then
        reason = NikaS_Text(ntProtectedDocument)
        Exit Function
    End If
    stage = NikaS_Text(ntSelectionBounds)
    If CLng(targetSelection.Type) <> NIKAS_WD_INSERTION_POINT Or _
            targetSelection.Start <> targetSelection.End Then
        reason = NikaS_Text(ntCollapsedCursor)
        Exit Function
    End If
    If isOutlook Then
        stage = NikaS_Text(ntBodyArea)
        If CLng(targetSelection.Range.StoryType) <> NIKAS_WD_MAIN_TEXT_STORY Then
            reason = NikaS_Text(ntBodyCursor)
            Exit Function
        End If
    End If
    For Each infoKind In Array(NIKAS_WD_AT_ROW_MARKER, NIKAS_WD_IN_FIELD_CODE, _
            NIKAS_WD_IN_FIELD_RESULT, NIKAS_WD_IN_CONTENT_CONTROL)
        If NikaS_Restriction(targetDocument, targetSelection, isOutlook, _
                "Information", CLng(infoKind), stage) Then
            reason = NikaS_Text(ntOrdinaryText)
            Exit Function
        End If
    Next infoKind
    If NikaS_Restriction(targetDocument, targetSelection, isOutlook, _
            "CellEnd", 0, stage) Then
        reason = NikaS_Text(ntBeforeCellEnd)
        Exit Function
    End If

    NikaS_GetInsertionTarget = True
    Exit Function

CannotResolve:
    errorNumber = Err.Number
    reason = NikaS_Text(ntNoPosition) & vbCrLf & NikaS_Diagnostic(stage, errorNumber)
End Function

' Scope selection lookup to the current message first. Application.Selection
' can point into a different message or Word document: validate every route.
Private Function NikaS_OutlookSelection(ByVal editor As Object, _
        ByRef reason As String) As Object
    Dim method As Variant
    Dim candidate As Object
    Dim owner As Object
    Dim attempts As String
    Dim detail As String
    Dim stepName As String

    For Each method In Array("Windows(1).Selection", "ActiveWindow.Selection", _
            "Application.Selection")
        Set candidate = Nothing
        Set owner = Nothing
        detail = vbNullString
        On Error GoTo Unavailable
        Select Case method
            Case "Windows(1).Selection"
                stepName = NikaS_Text(ntFirstWindow)
                Set candidate = editor.Windows.Item(1).Selection
            Case "ActiveWindow.Selection"
                stepName = NikaS_Text(ntActiveEditorWindow)
                Set candidate = editor.ActiveWindow.Selection
            Case "Application.Selection"
                stepName = NikaS_Text(ntAppCursor)
                Set candidate = editor.Application.Selection
        End Select
        If candidate Is Nothing Then
            detail = NikaS_Text(ntNoCursor)
        Else
            stepName = stepName & NikaS_Text(ntCheckOwner)
            Set owner = candidate.Range.Document
            If owner Is editor Then
                Set NikaS_OutlookSelection = candidate
                Exit Function
            End If
            detail = NikaS_Text(ntOtherDocument)
        End If
NextMethod:
        On Error GoTo 0
        attempts = attempts & vbCrLf & stepName & ": " & detail
    Next method
    reason = NikaS_Text(ntClickAgain) & vbCrLf _
        & NikaS_Text(ntStage) & NikaS_Text(ntOutlookCursor) & attempts
    Exit Function

Unavailable:
    detail = NikaS_ErrorNumber(Err.Number)
    Resume NextMethod
End Function

' Ask each optional Word preflight separately. WordMail may reject a query
' even though its draft body is editable. Only known unsupported-property
' errors are optional in Outlook. Word itself always handles write access.
' The draft, format, cursor identity, selection and body checks are mandatory.
Private Function NikaS_Restriction(ByVal editor As Object, _
        ByVal cursor As Object, ByVal isOutlook As Boolean, _
        ByVal checkName As String, ByVal infoKind As Long, _
        ByRef stage As String) As Boolean
    Dim probe As Object
    Dim number As Long
    On Error GoTo Failed
    Select Case checkName
        Case "ReadOnly"
            stage = NikaS_Text(ntCheckReadOnly)
            NikaS_Restriction = CBool(editor.ReadOnly)
        Case "ProtectionType"
            stage = NikaS_Text(ntCheckProtection)
            NikaS_Restriction = (CLng(editor.ProtectionType) <> NIKAS_WD_NO_PROTECTION)
        Case "Information"
            stage = NikaS_Text(ntCheckContext) & " (" & CStr(infoKind) & ")"
            NikaS_Restriction = CBool(cursor.Information(infoKind))
        Case "CellEnd"
            stage = NikaS_Text(ntCheckCell)
            Set probe = cursor.Range.Duplicate
            probe.MoveEnd NIKAS_WD_CHARACTER, 1
            NikaS_Restriction = (InStr(1, probe.Text, Chr$(7), vbBinaryCompare) > 0)
    End Select
    Exit Function
Failed:
    number = Err.Number
    If isOutlook Then
        Select Case number
            Case 6158, 438, 445
                ' The individual query is unavailable in the embedded editor.
                Exit Function
        End Select
    End If
    Err.Raise number, "NikaS_Restriction"
End Function

#If Mac Then
' Office for Mac cannot use user32/kernel32. Read plain clipboard text
' through Word itself in a separate hidden, unsaved document.
Private Function NikaS_ReadClipboardText(ByRef text As String, _
        ByRef reason As String) As Boolean
    Dim wordHost As Object
    Dim originalWindow As Object
    Dim originalRange As Object
    Dim temporaryDocument As Object
    Dim temporaryRange As Object
    Dim openDocument As Object
    Dim temporaryStillOpen As Boolean
    Dim readSucceeded As Boolean
    Dim failureNumber As Long
    Dim closeFailure As Long
    Dim restoreFailure As Long

    On Error GoTo Failed
    text = vbNullString
    reason = vbNullString
    Set wordHost = Application
    Set originalWindow = wordHost.ActiveWindow
    Set originalRange = originalWindow.Selection.Range.Duplicate

    ' Arguments: Template omitted, NewTemplate=False,
    ' DocumentType=wdNewBlankDocument(0), Visible=False.
    Set temporaryDocument = wordHost.Documents.Add(, False, 0, False)
    Set temporaryRange = temporaryDocument.Content
    ' DataType=wdPasteText(2). Never paste an OLE object or a linked object.
    temporaryRange.PasteSpecial , False, 0, False, 2

    ' Exclude exactly the mandatory final Word paragraph mark.
    ' Check length before materializing a VBA String. Word has already pasted
    ' the clipboard into the temporary document by this point.
    Set temporaryRange = temporaryDocument.Content
    If temporaryRange.End > temporaryRange.Start Then _
        temporaryRange.End = temporaryRange.End - 1
    If temporaryRange.End - temporaryRange.Start > NIKAS_MAX_RAW_CHARS Then
        reason = NikaS_Text(ntTooLong)
        GoTo Cleanup
    End If
    text = temporaryRange.Text
    readSucceeded = True

Cleanup:
    ' Close only the document created above, never ActiveDocument.
    ' Restore the original window and cursor on success and on failure.
    On Error Resume Next
    Err.Clear
    If Not temporaryDocument Is Nothing Then
        temporaryDocument.Close 0
        closeFailure = Err.Number
        Err.Clear
        ' A DocumentBeforeClose handler may cancel closing. Verify the
        ' actual object left the collection before reporting success.
        For Each openDocument In wordHost.Documents
            If openDocument Is temporaryDocument Then
                temporaryStillOpen = True
                Exit For
            End If
        Next openDocument
        If Err.Number <> 0 And closeFailure = 0 Then _
            closeFailure = Err.Number
        If temporaryStillOpen Then
            ' Expose only our temporary document so it can be closed.
            ' Do not suppress handlers or save any document.
            Err.Clear
            temporaryDocument.Windows(1).Visible = True
        End If
        Set temporaryDocument = Nothing
    End If
    Err.Clear
    If Not originalWindow Is Nothing Then
        originalWindow.Activate
        restoreFailure = Err.Number
        If restoreFailure = 0 Then
            If Not originalRange Is Nothing Then
                originalRange.Select
                restoreFailure = Err.Number
            End If
        End If
    End If
    On Error GoTo 0

    If closeFailure <> 0 Or temporaryStillOpen Then
        readSucceeded = False
        text = vbNullString
        reason = NikaS_Text(ntCloseTemp)
        If closeFailure <> 0 Then _
            reason = reason & vbCrLf & NikaS_ErrorNumber(closeFailure)
    ElseIf restoreFailure <> 0 Then
        readSucceeded = False
        text = vbNullString
        reason = NikaS_Text(ntRestoreCursor) & vbCrLf _
            & NikaS_ErrorNumber(restoreFailure)
    End If
    NikaS_ReadClipboardText = readSucceeded
    Exit Function

Failed:
    failureNumber = Err.Number
    readSucceeded = False
    text = vbNullString
    reason = NikaS_Text(ntMacRead) & vbCrLf _
        & NikaS_ErrorNumber(failureNumber)
    Resume Cleanup
End Function
#ElseIf Win64 Then
Private Function NikaS_ReadClipboardText(ByRef text As String, _
        ByRef reason As String) As Boolean
    Dim isOpen As Boolean
    Dim memoryHandle As LongPtr
    Dim memoryPointer As LongPtr
    Dim memoryBytes As LongPtr
    Dim copyBytes As Long
    Dim buffer As String
    Dim terminatorAt As Long

    On Error GoTo Failed
    text = vbNullString
    reason = vbNullString

    If NikaS_OpenClipboard(0) = 0 Then
        reason = NikaS_Text(ntClipboardBusy)
        GoTo Cleanup
    End If
    isOpen = True
    If NikaS_IsClipboardFormatAvailable(NIKAS_CF_UNICODETEXT) = 0 Then
        reason = NikaS_Text(ntNoText)
        GoTo Cleanup
    End If

    memoryHandle = NikaS_GetClipboardData(NIKAS_CF_UNICODETEXT)
    If memoryHandle = 0 Then
        reason = NikaS_Text(ntWinRead)
        GoTo Cleanup
    End If
    memoryBytes = NikaS_GlobalSize(memoryHandle)
    If memoryBytes < 2 Then
        reason = NikaS_Text(ntInvalidBuffer)
        GoTo Cleanup
    End If

    ' GlobalSize can exceed the requested allocation. Read at most
    ' 32767 UTF-16 code units plus the terminating NUL, never an
    ' unbounded lstrlen/lstrcpy scan of memory owned by another app.
    If memoryBytes > (NIKAS_MAX_RAW_CHARS + 1) * 2 Then
        copyBytes = (NIKAS_MAX_RAW_CHARS + 1) * 2
    Else
        copyBytes = CLng(memoryBytes)
        copyBytes = copyBytes - (copyBytes Mod 2)
    End If

    memoryPointer = NikaS_GlobalLock(memoryHandle)
    If memoryPointer = 0 Then
        reason = NikaS_Text(ntWinLock)
        GoTo Cleanup
    End If
    buffer = String$(copyBytes \ 2, vbNullChar)
    NikaS_CopyMemory StrPtr(buffer), memoryPointer, CLngPtr(copyBytes)
    terminatorAt = InStr(1, buffer, vbNullChar, vbBinaryCompare)
    If terminatorAt = 0 Then
        reason = NikaS_Text(ntInvalidTermination)
        GoTo Cleanup
    End If

    text = Left$(buffer, terminatorAt - 1)
    NikaS_ReadClipboardText = True

Cleanup:
    ' Clipboard owns the handle: unlock it, but never free it.
    ' GlobalUnlock returning zero normally means the lock count is zero.
    On Error Resume Next
    If memoryPointer <> 0 Then NikaS_GlobalUnlock memoryHandle
    If isOpen Then NikaS_CloseClipboard
    Exit Function

Failed:
    reason = NikaS_Text(ntWinRead)
    NikaS_ReadClipboardText = False
    text = vbNullString
    Resume Cleanup
End Function
#End If

Private Sub NikaS_Notify(ByVal message As String)
    Dim caption As String
    caption = NikaS_Text(ntCaption)
#If Mac Then
    MsgBox message, vbExclamation, caption
#ElseIf Win64 Then
    ' Bypass legacy ANSI conversion in the Windows VBA MsgBox.
    NikaS_MessageBoxW NikaS_GetActiveWindow(), StrPtr(message), StrPtr(caption), vbExclamation
#Else
    MsgBox message, vbExclamation, caption
#End If
End Sub

Private Function NikaS_ErrorNumber(ByVal number As Long) As String
    NikaS_ErrorNumber = NikaS_Text(ntErrorCode) & CStr(number)
End Function

Private Function NikaS_Diagnostic(ByVal stage As String, ByVal number As Long) As String
    NikaS_Diagnostic = NikaS_Text(ntStage) & stage & vbCrLf & NikaS_ErrorNumber(number)
End Function

' ASCII storage of Unicode code units keeps the same text on import in any VBE locale.
Private Function NikaS_Text(ByVal id As NikaS_MessageId) As String
    Dim units As String
    Select Case id
        Case ntCaption
            units = "0412044104420430043204380442044C002004410441044B043B043A0443002000310421002000B700200031" _
                & "002E0031002E0034"
        Case ntStage
            units = "042D04420430043F003A0020"
        Case ntErrorCode
            units = "041A043E04340020043E044804380431043A04380020004F00660066006900630065003A0020"
        Case ntOfficeApp
            units = "041E043F0440043504340435043B0435043D043804350020043F04400438043B043E04360435043D0438044F" _
                & "0020004F00660066006900630065"
        Case ntInsertionRange
            units = "041E043F0440043504340435043B0435043D043804350020043C043504410442043000200432044104420430" _
                & "0432043A0438"
        Case ntCursorMoved
            units = "041A044304400441043E04400020043F043504400435043C0435044104420438043B0441044F002E00200429" _
                & "0451043B043A043D043804420435002004320020043D04430436043D043E043C0020043C0435044104420435" _
                & "002004420435043A0441044204300020043800200441043D043E043204300020043D04300436043C04380442" _
                & "04350020043A043D043E043F043A0443002E"
        Case ntClipboardStage
            units = "042704420435043D0438043500200431044304440435044004300020043E0431043C0435043D0430"
        Case ntParseStage
            units = "041F0440043E043204350440043A0430002004410441044B043B043A0438002000310421"
        Case ntInsertStage
            units = "04120441044204300432043A0430002004330438043F0435044004410441044B043B043A0438"
        Case ntMoveStage
            units = "041F043504400435043C043504490435043D043804350020043A044304400441043E04400430002004370430" _
                & "002004410441044B043B043A0443"
        Case ntInsertedCursorFailed
            units = "04210441044B043B043A0430002004320441044204300432043B0435043D0430002E002004290451043B043A" _
                & "043D0438044204350020043F043E0441043B04350020043D04350451002C002004470442043E0431044B0020" _
                & "043F0440043E0434043E043B043604380442044C002004320432043E0434002E002004150441043B04380020" _
                & "0445043E0442043804420435002004430431044004300442044C002004410441044B043B043A0443002C0020" _
                & "043D04300436043C043804420435002000AB041E0442043C0435043D04380442044C00BB002E"
        Case ntInsertFailed
            units = "004F006600660069006300650020043D04350020044304340430043B043E0441044C00200437043004320435" _
                & "0440044804380442044C002004320441044204300432043A0443002004410441044B043B043A0438002E0020" _
                & "041F0440043E043204350440044C04420435002C0020043C043E0436043D043E0020043B0438002004400435" _
                & "04340430043A044204380440043E043204300442044C002004420435043A04410442002C0020043800200449" _
                & "0451043B043A043D043804420435002004320020043D04430436043D043E043C0020043C0435044104420435" _
                & "002E002004150441043B043800200447043004410442044C002004420435043A044104420430002004430436" _
                & "0435002004320441044204300432043B0435043D0430002C0020043F04350440043504340020043F043E0432" _
                & "0442043E0440043E043C0020043D04300436043C043804420435002000AB041E0442043C0435043D04380442" _
                & "044C00BB002E"
        Case ntPlatform
            units = "0414043B044F002004370430043F04430441043A04300020043C0430043A0440043E04410430002004320020" _
                & "00570069006E0064006F00770073002004420440043504310443043504420441044F002000360034002D0440" _
                & "043004370440044F0434043D0430044F002004320435044004410438044F0020004D006900630072006F0073" _
                & "006F006600740020004F00660066006900630065002E00200420043004370440044F0434043D043E04410442" _
                & "044C0020004F0066006600690063006500200443043A043004370430043D0430002004320020044104320435" _
                & "04340435043D0438044F04450020043E0020043F0440043E043304400430043C043C0435002E"
        Case ntTooLong
            units = "0421043A043E043F04380440043E04320430043D00200441043B04380448043A043E043C00200434043B0438" _
                & "043D043D044B0439002004420435043A04410442002E00200421043A043E043F043804400443043904420435" _
                & "00200442043E043B044C043A043E0020043E0434043D0443002004410441044B043B043A0443002000310421" _
                & "002E"
        Case ntEmptyClipboard
            units = "041104430444043504400020043E0431043C0435043D04300020043F044304410442002E00200421043A043E" _
                & "043F0438044004430439044204350020043200200031042100200432043D04350448043D044E044E00200441" _
                & "0441044B043B043A04430020043800200441043D043E043204300020043D04300436043C0438044204350020" _
                & "043A043D043E043F043A0443002E"
        Case ntControlInText
            units = "041200200441043A043E043F04380440043E04320430043D043D043E043C002004420435043A044104420435" _
                & "0020043504410442044C00200441043B0443043604350431043D044B0439002C00200441043A0440044B0442" _
                & "044B043900200438043B04380020043F043E043204400435043604340451043D043D044B0439002004410438" _
                & "043C0432043E043B002E00200421043A043E043F04380440044304390442043500200432043D04350448043D" _
                & "044E044E002004410441044B043B043A04430020043804370020003104210020043504490451002004400430" _
                & "0437002E"
        Case ntExternalOnly
            units = "0421043A043E043F043804400443043904420435002004320020003104210020043F043E043B043D0443044E" _
                & "00200432043D04350448043D044E044E002004410441044B043B043A0443002C0020043A043E0442043E0440" _
                & "0430044F0020043D043004470438043D0430043504420441044F002004410020006500310063003A002F002F" _
                & "002E00200412043D0443044204400435043D043D0435043C04430020043F0443044204380020006500310063" _
                & "00690062002F0020043D044304360435043D0020043F043E043B043D044B0439002004300434044004350441" _
                & "0020043104300437044B002E0020041E0431044B0447043D0443044E0020043204350431002D04410441044B" _
                & "043B043A04430020043C043E0436043D043E00200432044104420430043204380442044C0020043F0440044F" _
                & "043C043E00200432002004420435043A04410442002E"
        Case ntMultipleLinks
            units = "041200200431044304440435044004350020043E0431043C0435043D04300020043D04350441043A043E043B" _
                & "044C043A043E002004410441044B043B043E043A002000310421002E00200421043A043E043F043804400443" _
                & "0439044204350020043E0434043D0443002004410441044B043B043A0443002E"
        Case ntIncomplete
            units = "04210441044B043B043A04300020003104210020043E04310440044B04320430043504420441044F002E0020" _
                & "0421043A043E043F04380440044304390442043500200432043D04350448043D043804390020043004340440" _
                & "04350441002004460435043B0438043A043E043C002E"
        Case ntWhitespace
            units = "041200200430043404400435044104350020043504410442044C0020043F0440043E04310435043B002C0020" _
                & "043F043504400435043D043E04410020044104420440043E043A0438002C00200441043A0440044B0442044B" _
                & "0439002004410438043C0432043E043B00200438043B04380020043B04380448043D04380439002004420435" _
                & "043A044104420020043F043E0441043B0435002004410441044B043B043A0438002E00200421043A043E043F" _
                & "043804400443043904420435002004300434044004350441002004460435043B0438043A043E043C00200431" _
                & "043504370020043F043E0434043F043804410438002E0020041F0440043E04310435043B0020043200200430" _
                & "043404400435044104350020043C043E04360435044200200431044B0442044C002004370430043F04380441" _
                & "0430043D0020043A0430043A0020002500320030002E"
        Case ntMarkup
            units = "0421043A043E043F04380440044304390442043500200430043404400435044100200431043504370020043E" _
                & "0431044004300442043D044B04450020043A043E0441044B044500200447043504400442002C002004430433" _
                & "043B043E0432044B044500200441043A043E0431043E043A002C0020043A04300432044B04470435043A0020" _
                & "04380020044004300437043C04350442043A0438002E"
        Case ntInvalidPercent
            units = "041200200430043404400435044104350020043F043E0441043B043500200437043D0430043A04300020043F" _
                & "0440043E04460435043D0442043000200434043E043B0436043D044B002004410442043E044F0442044C0020" _
                & "04340432043500200448043504410442043D043004340446043004420435044004380447043D044B04350020" _
                & "0446043804440440044B002E00200421043A043E043F04380440044304390442043500200432043D04350448" _
                & "043D044E044E002004410441044B043B043A0443002004380437002000310421002004350449045100200440" _
                & "04300437002E"
        Case ntUserInfo
            units = "0427043004410442044C00200430043404400435044104300020044100200438043C0435043D0435043C0020" _
                & "044104350440043204350440043000200438043B04380020043104300437044B00200441043E043404350440" _
                & "04360438044200200437043D0430043A00200040002E00200421043A043E043F043804400443043904420435" _
                & "00200432043D04350448043D044E044E002004410441044B043B043A0443002004310435043700200438043C" _
                & "0435043D04380020043F043E043B044C0437043E0432043004420435043B044F002E"
        Case ntMissingServer
            units = "041F043E0441043B04350020006500310063003A002F002F0020043E04420441044304420441044204320443" _
                & "043504420020043004340440043504410020044104350440043204350440043000200438043B043800200431" _
                & "04300437044B002E00200421043A043E043F0438044004430439044204350020043F043E043B043D0443044E" _
                & "00200432043D04350448043D044E044E002004410441044B043B043A0443002E"
        Case ntTitleSeparator
            units = "041F043E0441044204300432044C04420435002004340432043E04350442043E0447043804350020043C0435" _
                & "0436043404430020043D0430043704320430043D04380435043C00200438002004410441044B043B043A043E" _
                & "0439002C0020043D0430043F04400438043C04350440002000AB041704300434043004470430003A00200065" _
                & "00310063003A002F002F202600BB002E0020041C043E0436043D043E00200441043A043E043F04380440043E" _
                & "043204300442044C00200442043E043B044C043A043E002004300434044004350441002E"
        Case ntExtraLines
            units = "041F043E043C0435044104420438044204350020043D0430043704320430043D043804350020043D04300020" _
                & "043E0434043D043E04390020044104420440043E043A0435002C00200430002004410441044B043B043A0443" _
                & "002020140020043D043000200441043B043504340443044E044904350439002E0020041C043E0436043D043E" _
                & "00200441043A043E043F04380440043E043204300442044C00200442043E043B044C043A043E002004300434" _
                & "044004350441002E"
        Case ntEmptyTitle
            units = "041F0435044004350434002004410441044B043B043A043E043900200443043A043004370430043D043E0020" _
                & "043F044304410442043E04350020043D0430043704320430043D04380435002E00200421043A043E043F0438" _
                & "0440044304390442043500200442043E043B044C043A043E002004300434044004350441002E"
        Case ntOfficeName
            units = "041E043F0440043504340435043B0435043D0438043500200438043C0435043D04380020043F04400438043B" _
                & "043E04360435043D0438044F0020004F00660066006900630065"
        Case ntProtectedView
            units = "0414043E043A0443043C0435043D04420020043E0442043A0440044B04420020043200200440043504360438" _
                & "043C04350020043704300449043804490451043D043D043E0433043E0020043F0440043E0441043C043E0442" _
                & "04400430002E0020041E0442043A0440043E04390442043500200434043E043A0443043C0435043D0442002C" _
                & "002004320020043A043E0442043E0440043E043C00200440043004370440043504480435043D043E00200440" _
                & "043504340430043A044204380440043E04320430043D04380435002E"
        Case ntOpenDocument
            units = "041E0442043A0440043E04390442043500200434043E043A0443043C0435043D044200200057006F00720064" _
                & "002C002004320020043A043E0442043E0440043E043C0020043C043E0436043D043E00200440043504340430" _
                & "043A044204380440043E043204300442044C002004420435043A04410442002E"
        Case ntWordCursor
            units = "041E043F0440043504340435043B0435043D0438043500200434043E043A0443043C0435043D044204300020" _
                & "0057006F00720064002004380020043F043E043B043E04360435043D0438044F0020043A044304400441043E" _
                & "04400430"
        Case ntOutlookWindow
            units = "041E043F0440043504340435043B0435043D0438043500200430043A044204380432043D043E0433043E0020" _
                & "043E043A043D04300020004F00750074006C006F006F006B"
        Case ntNewOrReply
            units = "0421043E0437043404300439044204350020043F04380441044C043C043E00200438043B04380020043E0442" _
                & "043A0440043E0439044204350020043E0442043204350442002004320020043A043B04300441044104380447" _
                & "04350441043A043E043C0020004F00750074006C006F006F006B002E"
        Case ntWindowType
            units = "041F0440043E043204350440043A0430002004420438043F04300020043E043A043D04300020004F00750074" _
                & "006C006F006F006B"
        Case ntSeparateDraft
            units = "041F043E043B044304470435043D043804350020043F04380441044C043C0430002004320020043E04420434" _
                & "0435043B044C043D043E043C0020043E043A043D0435"
        Case ntInlineDraft
            units = "041F043E043B044304470435043D043804350020043E04420432043504420430002004320020043E0431043B" _
                & "04300441044204380020044704420435043D0438044F"
        Case ntOpenCompose
            units = "041E0442043A0440043E0439044204350020043E043A043D043E00200440043504340430043A044204380440" _
                & "043E04320430043D0438044F0020043F04380441044C043C0430002004320020043A043B0430044104410438" _
                & "044704350441043A043E043C0020004F00750074006C006F006F006B002E"
        Case ntClickDraft
            units = "0421043E0437043404300439044204350020043F04380441044C043C043E00200438043B04380020043D0430" _
                & "0447043D0438044204350020043E044204320435044200200438002004490451043B043A043D043804420435" _
                & "00200432002004420435043A044104420435002E002004150441043B043800200432044B0020043E04420432" _
                & "043504470430043504420435002004320020043E0431043B04300441044204380020044704420435043D0438" _
                & "044F002004380020043F043E043B0435002004320432043E043404300020043D04350434043E044104420443" _
                & "043F043D043E002C0020043E0442043A0440043E0439044204350020043E0442043204350442002004320020" _
                & "043E044204340435043B044C043D043E043C0020043E043A043D0435002E"
        Case ntMailType
            units = "041F0440043E043204350440043A0430002004420438043F04300020044D043B0435043C0435043D04420430" _
                & "0020004F00750074006C006F006F006B"
        Case ntMailOnly
            units = "042D044204300020043A043D043E043F043A0430002004320441044204300432043B044F0435044200200441" _
                & "0441044B043B043A0438002004320020044D043B0435043A04420440043E043D043D044B04350020043F0438" _
                & "0441044C043C0430002E0020041E0442043A0440043E0439044204350020044704350440043D043E04320438" _
                & "043A0020043F04380441044C043C0430002E"
        Case ntMailState
            units = "041F0440043E043204350440043A043000200441043E04410442043E044F043D0438044F0020043F04380441" _
                & "044C043C0430"
        Case ntAlreadySent
            units = "042D0442043E0020043F04380441044C043C043E00200443043604350020043E0442043F044004300432043B" _
                & "0435043D043E00200438043B04380020043F043E043B044304470435043D043E002E00200421043E04370434" _
                & "04300439044204350020043D043E0432043E04350020043F04380441044C043C043E00200438043B04380020" _
                & "043E0442043204350442002E"
        Case ntMailFormat
            units = "041F0440043E043204350440043A043000200444043E0440043C0430044204300020043F04380441044C043C" _
                & "0430"
        Case ntChooseFormat
            units = "041D043000200432043A043B04300434043A0435002000AB0424043E0440043C04300442002004420435043A" _
                & "04410442043000BB00200432044B043104350440043804420435002000480054004D004C00200438043B0438" _
                & "00200052005400460020043800200441043D043E043204300020043D04300436043C0438044204350020043A" _
                & "043D043E043F043A0443002E"
        Case ntSeparateEditor
            units = "041F043E043B044304470435043D0438043500200440043504340430043A0442043E044004300020043F0438" _
                & "0441044C043C0430002004320020043E044204340435043B044C043D043E043C0020043E043A043D0435"
        Case ntInlineEditor
            units = "041F043E043B044304470435043D0438043500200440043504340430043A0442043E044004300020043E0442" _
                & "0432043504420430002004320020043E0431043B04300441044204380020044704420435043D0438044F"
        Case ntNoEditor
            units = "04220435043A044104420020043F04380441044C043C04300020043D04350434043E044104420443043F0435" _
                & "043D00200434043B044F00200440043504340430043A044204380440043E04320430043D0438044F002E0020" _
                & "041E0442043A0440043E0439044204350020044704350440043D043E04320438043A002004320020043E0442" _
                & "04340435043B044C043D043E043C0020043E043A043D0435002C002004490451043B043A043D043804420435" _
                & "00200432002004420435043A0441044204350020043800200441043D043E043204300020043D04300436043C" _
                & "0438044204350020043A043D043E043F043A0443002E"
        Case ntHost
            units = "04170430043F0443044104420438044204350020043C0430043A0440043E04410020043200200057006F0072" _
                & "006400200438043B04380020043A043B0430044104410438044704350441043A043E043C0020004F00750074" _
                & "006C006F006F006B002E"
        Case ntClickText
            units = "04290451043B043A043D0438044204350020043200200442043E043C0020043C043504410442043500200442" _
                & "0435043A044104420430002C0020043A04430434043000200445043E04420438044204350020043204410442" _
                & "0430043204380442044C002004410441044B043B043A0443002E"
        Case ntSelectionDoc
            units = "041E043F0440043504340435043B0435043D0438043500200434043E043A0443043C0435043D04420430002C" _
                & "002004320020043A043E0442043E0440043E043C002004410442043E043804420020043A044304400441043E" _
                & "0440"
        Case ntWrongEditor
            units = "041A044304400441043E04400020043D04300445043E0434043804420441044F002004320020043404400443" _
                & "0433043E043C0020043E043A043D0435002E002004290451043B043A043D0438044204350020043200200442" _
                & "0435043A0441044204350020043D04430436043D043E0433043E00200434043E043A0443043C0435043D0442" _
                & "043000200438043B04380020043F04380441044C043C0430002E"
        Case ntReadOnly
            units = "0414043E043A0443043C0435043D044200200438043B04380020043F04380441044C043C043E0020043E0442" _
                & "043A0440044B0442043E00200442043E043B044C043A043E00200434043B044F0020044704420435043D0438" _
                & "044F002E"
        Case ntProtectedDocument
            units = "0420043504340430043A044204380440043E04320430043D0438043500200434043E043A0443043C0435043D" _
                & "044204300020043E043304400430043D043804470435043D043E002E00200412044B04310435044004380442" _
                & "043500200434043E043A0443043C0435043D044200200438043B04380020043E0431043B043004410442044C" _
                & "002C00200433043404350020043C043E0436043D043E002004320432043E043404380442044C002004420435" _
                & "043A04410442002E"
        Case ntSelectionBounds
            units = "041F0440043E043204350440043A043000200432044B04340435043B0435043D0438044F002004380020043F" _
                & "043E043B043E04360435043D0438044F0020043A044304400441043E04400430"
        Case ntCollapsedCursor
            units = "04290451043B043A043D0438044204350020043E04340438043D0020044004300437002004320020043C0435" _
                & "044104420435002004320441044204300432043A0438002C002004470442043E0431044B00200441043D044F" _
                & "0442044C00200432044B04340435043B0435043D0438043500200441002004420435043A0441044204300020" _
                & "0438043B04380020043E0431044A0435043A04420430002E"
        Case ntBodyArea
            units = "041F0440043E043204350440043A04300020043E0431043B04300441044204380020043F04380441044C043C" _
                & "0430"
        Case ntBodyCursor
            units = "041F043E0441044204300432044C044204350020043A044304400441043E0440002004320020043E0441043D" _
                & "043E0432043D043E0439002004420435043A044104420020043F04380441044C043C0430002E"
        Case ntOrdinaryText
            units = "041F043E0441044204300432044C044204350020043A044304400441043E0440002004320020043E0431044B" _
                & "0447043D044B0439002004420435043A04410442002C00200432043D04350020043F043E043B044F002C0020" _
                & "04330438043F0435044004410441044B043B043A0438002C0020044D043B0435043C0435043D044204300020" _
                & "0443043F044004300432043B0435043D0438044F00200438043B043800200437043D0430043A04300020043A" _
                & "043E043D044604300020044104420440043E043A04380020044204300431043B04380446044B002E"
        Case ntBeforeCellEnd
            units = "041F043E0441044204300432044C044204350020043A044304400441043E044000200432043D044304420440" _
                & "04380020044F044704350439043A04380020044204300431043B04380446044B0020043F0435044004350434" _
                & "00200437043D0430043A043E043C0020043504510020043A043E043D04460430002E"
        Case ntNoPosition
            units = "004F006600660069006300650020043D04350020044304340430043B043E0441044C0020043E043F04400435" _
                & "04340435043B04380442044C0020043C043504410442043E002004320441044204300432043A043800200441" _
                & "0441044B043B043A0438002E"
        Case ntFirstWindow
            units = "041F043504400432043E04350020043E043A043D043E00200440043504340430043A0442043E04400430"
        Case ntActiveEditorWindow
            units = "0410043A044204380432043D043E04350020043E043A043D043E00200440043504340430043A0442043E0440" _
                & "0430"
        Case ntAppCursor
            units = "0410043A044204380432043D043E04350020043E043A043D043E0020043F04400438043B043E04360435043D" _
                & "0438044F"
        Case ntNoCursor
            units = "043A044304400441043E04400020043D04350434043E044104420443043F0435043D"
        Case ntCheckOwner
            units = "00200028043F0440043E043204350440043A043000200434043E043A0443043C0435043D044204300029"
        Case ntOtherDocument
            units = "043A044304400441043E04400020043D04300445043E0434043804420441044F002004320020043404400443" _
                & "0433043E043C00200434043E043A0443043C0435043D04420435"
        Case ntClickAgain
            units = "04290451043B043A043D04380442043500200432002004420435043A0441044204350020043F04380441044C" _
                & "043C04300020043800200441043D043E043204300020043D04300436043C0438044204350020043A043D043E" _
                & "043F043A0443002E"
        Case ntOutlookCursor
            units = "041E043F0440043504340435043B0435043D043804350020043F043E043B043E04360435043D0438044F0020" _
                & "043A044304400441043E04400430002004320020043F04380441044C043C04350020004F00750074006C006F" _
                & "006F006B"
        Case ntCheckReadOnly
            units = "041F0440043E043204350440043A043000200440043504360438043C04300020044704420435043D0438044F"
        Case ntCheckProtection
            units = "041F0440043E043204350440043A0430002004370430044904380442044B00200434043E043A0443043C0435" _
                & "043D04420430"
        Case ntCheckContext
            units = "041F0440043E043204350440043A04300020043F043E043B043E04360435043D0438044F0020043A04430440" _
                & "0441043E04400430"
        Case ntCheckCell
            units = "041F0440043E043204350440043A04300020043F043E043B043E04360435043D0438044F0020043A04430440" _
                & "0441043E04400430002004320020044F044704350439043A0435"
        Case ntCloseTemp
            units = "0057006F007200640020043D04350020044304340430043B043E0441044C0020043F043E0434044204320435" _
                & "0440043404380442044C002004370430043A0440044B0442043804350020043204400435043C0435043D043D" _
                & "043E0433043E00200434043E043A0443043C0435043D04420430002E002004210441044B043B043A04300020" _
                & "043D0435002004320441044204300432043B0435043D0430002E002004150441043B04380020043204400435" _
                & "043C0435043D043D044B043900200434043E043A0443043C0435043D044200200435044904510020043E0442" _
                & "043A0440044B0442002C002004370430043A0440043E043904420435002004350433043E0020043104350437" _
                & "00200441043E044504400430043D0435043D0438044F002004380020043F043E04320442043E044004380442" _
                & "0435002004320441044204300432043A0443002E"
        Case ntRestoreCursor
            units = "0057006F007200640020043D04350020044304340430043B043E0441044C00200432043E0441044104420430" _
                & "043D043E043204380442044C0020043F043E043B043E04360435043D043804350020043A044304400441043E" _
                & "04400430002E002004210441044B043B043A04300020043D0435002004320441044204300432043B0435043D" _
                & "0430002E002004290451043B043A043D043804420435002004320020043D04430436043D043E043C0020043C" _
                & "043504410442043500200434043E043A0443043C0435043D044204300020043800200441043D043E04320430" _
                & "0020043D04300436043C0438044204350020043A043D043E043F043A0443002E"
        Case ntMacRead
            units = "0057006F0072006400200434043B044F0020004D006100630020043D04350020044304340430043B043E0441" _
                & "044C0020043F0440043E04470438044204300442044C002004420435043A0441044200200438043700200431" _
                & "044304440435044004300020043E0431043C0435043D0430002E00200421043A043E043F0438044004430439" _
                & "0442043500200432043D04350448043D044E044E002004410441044B043B043A044300200432002000310421" _
                & "0020043800200441043D043E043204300020043D04300436043C0438044204350020043A043D043E043F043A" _
                & "0443002E"
        Case ntClipboardBusy
            units = "041104430444043504400020043E0431043C0435043D0430002004370430043D044F0442002E0020041F043E" _
                & "0434043E043604340438044204350020043D04350441043A043E043B044C043A043E002004410435043A0443" _
                & "043D0434002004380020043F043E04320442043E0440043804420435002004320441044204300432043A0443" _
                & "002E"
        Case ntNoText
            units = "041200200431044304440435044004350020043E0431043C0435043D04300020043D04350442002004420435" _
                & "043A044104420430002E00200421043A043E043F04380440044304390442043500200432043D04350448043D" _
                & "044E044E002004410441044B043B043A044300200432002000310421002E"
        Case ntWinRead
            units = "00570069006E0064006F007700730020043D04350020044304340430043B043E0441044C0020043F0440043E" _
                & "04470438044204300442044C002004420435043A044104420020043804370020043104430444043504400430" _
                & "0020043E0431043C0435043D0430002E00200421043A043E043F043804400443043904420435002004410441" _
                & "044B043B043A04430020043200200031042100200435044904510020044004300437002E"
        Case ntInvalidBuffer
            units = "041104430444043504400020043E0431043C0435043D04300020043F04430441044200200438043B04380020" _
                & "0441043E0434043504400436043804420020043F043E043204400435043604340451043D043D044B04390020" _
                & "04420435043A04410442002E00200421043A043E043F043804400443043904420435002004410441044B043B" _
                & "043A04430020043200200031042100200435044904510020044004300437002E"
        Case ntWinLock
            units = "00570069006E0064006F007700730020043D04350020044304340430043B043E0441044C0020043F043E043B" _
                & "0443044704380442044C00200434043E044104420443043F0020043A002004420435043A0441044204430020" _
                & "043200200431044304440435044004350020043E0431043C0435043D0430002E00200421043A043E043F0438" _
                & "04400443043904420435002004410441044B043B043A044300200435044904510020044004300437002E"
        Case ntInvalidTermination
            units = "0421043A043E043F04380440043E04320430043D043D044B0439002004420435043A0441044200200441043B" _
                & "04380448043A043E043C00200434043B0438043D043D044B043900200438043B04380020043F043E04320440" _
                & "0435043604340451043D002E00200421043A043E043F04380440044304390442043500200442043E043B044C" _
                & "043A043E0020043E0434043D044300200432043D04350448043D044E044E002004410441044B043B043A0443" _
                & "002000310421002E"
    End Select
    Dim i As Long
    Dim value As String
    For i = 1 To Len(units) Step 4
        value = value & ChrW$(CLng("&H" & Mid$(units, i, 4)))
    Next i
    NikaS_Text = value
End Function
